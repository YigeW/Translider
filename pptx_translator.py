"""
pptx_translator.py

Traverses all text-bearing shapes in a PowerPoint file and translates
their text while preserving formatting (fonts, colors, bold, italic, size).

Translation strategies:
  - opencc path (Chinese <-> Chinese): run-by-run replacement.
    Character-level conversion is safe within a single run's formatting.
  - API path (all other pairs): paragraph-level replacement.
    All runs in a paragraph are joined, translated as one string, then
    assigned to the first run; remaining runs are blanked.
    Trade-off: per-run mixed formatting within a paragraph may not survive,
    but overall paragraph and shape formatting is preserved.
"""

from __future__ import annotations

import copy
from collections.abc import Generator
from typing import Callable

from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE_TYPE

from translation_engine import TranslationEngine, is_chinese_pair


# ---------------------------------------------------------------------------
# Shape traversal
# ---------------------------------------------------------------------------

def _iter_text_frames(shape) -> Generator:
    """Recursively yield every text frame found inside a shape."""
    shape_type = shape.shape_type

    if shape_type == MSO_SHAPE_TYPE.GROUP:
        for child in shape.shapes:
            yield from _iter_text_frames(child)
        return

    if shape_type == MSO_SHAPE_TYPE.TABLE:
        table = shape.table
        for row in table.rows:
            for cell in row.cells:
                if cell.text_frame:
                    yield cell.text_frame
        return

    # Charts and SmartArt: not supported — caller logs a warning.
    if shape_type in (
        MSO_SHAPE_TYPE.CHART,
        MSO_SHAPE_TYPE.CANVAS,
        MSO_SHAPE_TYPE.DIAGRAM,
    ):
        return

    # Regular shape / text box / placeholder with a text frame
    if shape.has_text_frame:
        yield shape.text_frame


# ---------------------------------------------------------------------------
# Text replacement helpers
# ---------------------------------------------------------------------------

def _translate_run_by_run(text_frame, engine: TranslationEngine) -> None:
    """Translate each run individually (safe for character-level conversion)."""
    for para in text_frame.paragraphs:
        for run in para.runs:
            if run.text and run.text.strip():
                run.text = engine.translate(run.text)


def _translate_paragraph_level(text_frame, engine: TranslationEngine) -> None:
    """
    Translate whole paragraphs. Joins all run texts, translates the result,
    assigns it to the first run, and blanks the rest.
    """
    for para in text_frame.paragraphs:
        runs = para.runs
        if not runs:
            continue

        # Collect the full paragraph text from runs
        full_text = "".join(r.text for r in runs)
        if not full_text.strip():
            continue

        translated = engine.translate(full_text)

        # Assign translated text to the first run, clear the others
        runs[0].text = translated
        for run in runs[1:]:
            run.text = ""


# ---------------------------------------------------------------------------
# Public entry point
# ---------------------------------------------------------------------------

def translate_pptx(
    src_path: str,
    tgt_path: str,
    src_lang: str,
    tgt_lang: str,
    progress_callback: Callable[[str], None] | None = None,
) -> None:
    """
    Translate all slide text in src_path from src_lang to tgt_lang and save
    the result to tgt_path.

    progress_callback(message: str) is called with status updates so callers
    (e.g. the GUI) can display per-slide progress and warnings.
    """

    def log(msg: str) -> None:
        if progress_callback:
            progress_callback(msg)

    engine = TranslationEngine(src_lang, tgt_lang)
    use_run_by_run = is_chinese_pair(src_lang, tgt_lang)

    prs = Presentation(src_path)
    total = len(prs.slides)

    for idx, slide in enumerate(prs.slides, start=1):
        log(f"Translating slide {idx}/{total}…")

        for shape in slide.shapes:
            _process_shape(shape, engine, use_run_by_run, log)

    prs.save(tgt_path)
    log(f"Done. Saved to: {tgt_path}")


def _process_shape(shape, engine: TranslationEngine, use_run_by_run: bool, log: Callable) -> None:
    """Process a single shape, recursing into groups."""
    shape_type = shape.shape_type

    if shape_type == MSO_SHAPE_TYPE.GROUP:
        for child in shape.shapes:
            _process_shape(child, engine, use_run_by_run, log)
        return

    if shape_type == MSO_SHAPE_TYPE.TABLE:
        table = shape.table
        for row in table.rows:
            for cell in row.cells:
                tf = cell.text_frame
                if tf:
                    _apply_translation(tf, engine, use_run_by_run)
        return

    if shape_type in (
        MSO_SHAPE_TYPE.CHART,
        MSO_SHAPE_TYPE.CANVAS,
        MSO_SHAPE_TYPE.DIAGRAM,
    ):
        shape_name = getattr(shape, "name", "<unnamed>")
        log(f"  WARNING: Skipped unsupported shape type ({shape_type}) '{shape_name}' — "
            "Charts and SmartArt cannot be translated automatically.")
        return

    if shape.has_text_frame:
        _apply_translation(shape.text_frame, engine, use_run_by_run)


def _apply_translation(text_frame, engine: TranslationEngine, use_run_by_run: bool) -> None:
    if use_run_by_run:
        _translate_run_by_run(text_frame, engine)
    else:
        _translate_paragraph_level(text_frame, engine)
