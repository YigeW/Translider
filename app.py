"""
app.py

Translider — PowerPoint slide translator desktop GUI.

Launch with:
    .venv/Scripts/python app.py
"""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk


# ---------------------------------------------------------------------------
# Language list and combobox
# ---------------------------------------------------------------------------

# (display_label, language_code) — code is what gets passed to the engine.
# Flag emoji + full name makes the choice self-explanatory.
LANGUAGES: list[tuple[str, str]] = [
    ("🇨🇳  Chinese, Simplified",           "zh-CN"),
    ("🇹🇼  Chinese, Traditional (Taiwan)",  "zh-TW"),
    ("🇭🇰  Chinese, Traditional (HK)",      "zh-HK"),
    ("🇬🇧  English",                         "en"),
    ("🇩🇪  German",                          "de"),
    ("🇫🇷  French",                          "fr"),
    ("🇪🇸  Spanish",                         "es"),
    ("🇮🇹  Italian",                         "it"),
    ("🇯🇵  Japanese",                        "ja"),
    ("🇰🇷  Korean",                          "ko"),
    ("🇵🇹  Portuguese",                      "pt"),
    ("🇷🇺  Russian",                         "ru"),
    ("🇳🇱  Dutch",                           "nl"),
    ("🇵🇱  Polish",                          "pl"),
    ("🇸🇦  Arabic",                          "ar"),
]

_LABEL_TO_CODE: dict[str, str] = {label: code for label, code in LANGUAGES}
_CODE_TO_LABEL: dict[str, str] = {code: label for label, code in LANGUAGES}


class _LanguageCombobox(ttk.Combobox):
    """Read-only combobox showing flag + language name; returns the language code."""

    def __init__(self, master, **kwargs):
        labels = [label for label, _ in LANGUAGES]
        super().__init__(master, values=labels, state="readonly", **kwargs)

    def get_code(self) -> str:
        """Return the language code for the selected entry, or '' if nothing selected."""
        return _LABEL_TO_CODE.get(self.get(), "")


# ---------------------------------------------------------------------------
# Main Application
# ---------------------------------------------------------------------------

class TransliderApp:
    _WINDOW_TITLE = "Translider — PowerPoint Translator"
    _WINDOW_SIZE = "680x560"
    _PAD = {"padx": 10, "pady": 5}

    def __init__(self, root: tk.Tk):
        self.root = root
        root.title(self._WINDOW_TITLE)
        root.geometry(self._WINDOW_SIZE)
        root.resizable(True, True)

        self._status_queue: queue.Queue[str] = queue.Queue()
        self._running = False

        self._build_ui()
        self._poll_queue()

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------

    def _build_ui(self):
        root = self.root

        # ---- Input file ----
        frm_input = tk.LabelFrame(root, text="Input PPTX File", padx=8, pady=5)
        frm_input.pack(fill=tk.X, **self._PAD)

        self._input_var = tk.StringVar()
        tk.Entry(frm_input, textvariable=self._input_var, state="readonly").pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        tk.Button(frm_input, text="Browse…", command=self._browse_input).pack(side=tk.LEFT, padx=(5, 0))

        # ---- Output file ----
        frm_output = tk.LabelFrame(root, text="Output PPTX File", padx=8, pady=5)
        frm_output.pack(fill=tk.X, **self._PAD)

        self._output_var = tk.StringVar()
        tk.Entry(frm_output, textvariable=self._output_var).pack(
            side=tk.LEFT, fill=tk.X, expand=True
        )
        tk.Button(frm_output, text="Save As…", command=self._browse_output).pack(side=tk.LEFT, padx=(5, 0))

        # ---- Language settings ----
        frm_lang = tk.LabelFrame(root, text="Language Settings", padx=8, pady=5)
        frm_lang.pack(fill=tk.X, **self._PAD)

        tk.Label(frm_lang, text="Source Language:", width=16, anchor="e").grid(
            row=0, column=0, sticky=tk.E, pady=4
        )
        self._src_combo = _LanguageCombobox(frm_lang, width=38)
        self._src_combo.grid(row=0, column=1, sticky=tk.W, padx=(5, 0), pady=4)

        tk.Label(frm_lang, text="Target Language:", width=16, anchor="e").grid(
            row=1, column=0, sticky=tk.E, pady=4
        )
        self._tgt_combo = _LanguageCombobox(frm_lang, width=38)
        self._tgt_combo.grid(row=1, column=1, sticky=tk.W, padx=(5, 0), pady=4)

        tk.Label(
            frm_lang,
            text="Tip: Chinese Simplified ↔ Traditional uses offline conversion (no API key needed).",
            fg="grey",
            font=("TkDefaultFont", 8),
        ).grid(row=2, column=0, columnspan=2, sticky=tk.W, padx=(5, 0), pady=(0, 4))

        # ---- Translate button + progress ----
        frm_action = tk.Frame(root)
        frm_action.pack(fill=tk.X, **self._PAD)

        self._translate_btn = tk.Button(
            frm_action,
            text="Translate",
            width=14,
            state=tk.DISABLED,
            command=self._start_translation,
            bg="#0078D4",
            fg="white",
            activebackground="#005A9E",
            activeforeground="white",
            relief=tk.FLAT,
            padx=8,
            pady=4,
        )
        self._translate_btn.pack(side=tk.LEFT)

        self._open_btn = tk.Button(
            frm_action,
            text="Open Output File",
            width=16,
            state=tk.DISABLED,
            command=self._open_output,
            relief=tk.FLAT,
            padx=8,
            pady=4,
        )
        self._open_btn.pack(side=tk.LEFT, padx=(8, 0))

        self._progress = ttk.Progressbar(frm_action, mode="indeterminate", length=180)
        self._progress.pack(side=tk.RIGHT, padx=(8, 0))

        # ---- Status log ----
        frm_log = tk.LabelFrame(root, text="Progress", padx=8, pady=5)
        frm_log.pack(fill=tk.BOTH, expand=True, **self._PAD)

        self._log = scrolledtext.ScrolledText(
            frm_log, state=tk.DISABLED, height=12, font=("Consolas", 9)
        )
        self._log.pack(fill=tk.BOTH, expand=True)

        # Watch inputs to toggle Translate button state
        self._input_var.trace_add("write", lambda *_: self._check_ready())
        self._output_var.trace_add("write", lambda *_: self._check_ready())
        self._src_combo.bind("<<ComboboxSelected>>", lambda _: self._check_ready())
        self._tgt_combo.bind("<<ComboboxSelected>>", lambda _: self._on_tgt_selected())

    # ------------------------------------------------------------------
    # File pickers
    # ------------------------------------------------------------------

    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select PowerPoint file",
            filetypes=[("PowerPoint files", "*.pptx"), ("All files", "*.*")],
        )
        if not path:
            return
        self._input_var.set(path)
        # Auto-fill output path
        if not self._output_var.get():
            self._auto_fill_output(path)

    def _browse_output(self):
        initial = self._output_var.get() or os.path.dirname(self._input_var.get())
        path = filedialog.asksaveasfilename(
            title="Save translated file as",
            defaultextension=".pptx",
            filetypes=[("PowerPoint files", "*.pptx"), ("All files", "*.*")],
            initialdir=initial if os.path.isdir(initial) else os.path.dirname(initial),
        )
        if path:
            self._output_var.set(path)

    def _auto_fill_output(self, input_path: str):
        tgt_code = self._tgt_combo.get_code()
        suffix = f"_{tgt_code}" if tgt_code else "_translated"
        base, ext = os.path.splitext(input_path)
        self._output_var.set(f"{base}{suffix}{ext}")

    def _on_tgt_selected(self):
        """Re-auto-fill output filename when target language changes (if input is set)."""
        self._check_ready()
        input_path = self._input_var.get()
        if input_path:
            self._auto_fill_output(input_path)

    # ------------------------------------------------------------------
    # Button state
    # ------------------------------------------------------------------

    def _check_ready(self):
        src = self._src_combo.get_code()
        tgt = self._tgt_combo.get_code()
        has_input = bool(self._input_var.get())
        has_output = bool(self._output_var.get())
        valid = has_input and has_output and bool(src) and bool(tgt) and src != tgt
        state = tk.NORMAL if (valid and not self._running) else tk.DISABLED
        self._translate_btn.config(state=state)

    # ------------------------------------------------------------------
    # Translation
    # ------------------------------------------------------------------

    def _start_translation(self):
        input_path = self._input_var.get()
        output_path = self._output_var.get()
        src_lang = self._src_combo.get_code()
        tgt_lang = self._tgt_combo.get_code()
        src_label = self._src_combo.get()
        tgt_label = self._tgt_combo.get()

        self._running = True
        self._translate_btn.config(state=tk.DISABLED)
        self._open_btn.config(state=tk.DISABLED)
        self._progress.start(12)
        self._clear_log()
        self._log_line(f"Starting translation: {src_label}  →  {tgt_label}")
        self._log_line(f"Input : {input_path}")
        self._log_line(f"Output: {output_path}")
        self._log_line("-" * 60)

        thread = threading.Thread(
            target=self._run_translation,
            args=(input_path, output_path, src_lang, tgt_lang),
            daemon=True,
        )
        thread.start()

    def _run_translation(self, input_path, output_path, src_lang, tgt_lang):
        try:
            from pptx_translator import translate_pptx
            translate_pptx(
                input_path,
                output_path,
                src_lang,
                tgt_lang,
                progress_callback=lambda msg: self._status_queue.put(msg),
            )
            self._status_queue.put("__SUCCESS__")
        except Exception as exc:  # noqa: BLE001
            self._status_queue.put(f"__ERROR__{exc}")

    # ------------------------------------------------------------------
    # Log helpers
    # ------------------------------------------------------------------

    def _log_line(self, text: str):
        self._log.config(state=tk.NORMAL)
        self._log.insert(tk.END, text + "\n")
        self._log.see(tk.END)
        self._log.config(state=tk.DISABLED)

    def _clear_log(self):
        self._log.config(state=tk.NORMAL)
        self._log.delete("1.0", tk.END)
        self._log.config(state=tk.DISABLED)

    # ------------------------------------------------------------------
    # Queue polling (keeps GUI responsive while background thread runs)
    # ------------------------------------------------------------------

    def _poll_queue(self):
        try:
            while True:
                msg = self._status_queue.get_nowait()
                if msg == "__SUCCESS__":
                    self._on_success()
                elif msg.startswith("__ERROR__"):
                    self._on_error(msg[len("__ERROR__"):])
                else:
                    self._log_line(msg)
        except queue.Empty:
            pass
        finally:
            self.root.after(100, self._poll_queue)

    def _on_success(self):
        self._progress.stop()
        self._running = False
        self._check_ready()
        self._open_btn.config(state=tk.NORMAL)
        messagebox.showinfo("Done", "Translation complete!\nOutput file is ready.")

    def _on_error(self, error_msg: str):
        self._progress.stop()
        self._running = False
        self._check_ready()
        self._log_line(f"\nERROR: {error_msg}")
        messagebox.showerror("Translation Error", str(error_msg))

    # ------------------------------------------------------------------
    # Open output file
    # ------------------------------------------------------------------

    def _open_output(self):
        path = self._output_var.get()
        if not path or not os.path.exists(path):
            messagebox.showwarning("File not found", "Output file does not exist yet.")
            return
        # Use the OS default application (PowerPoint on Windows)
        os.startfile(path)  # noqa: S606


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

def main():
    root = tk.Tk()
    app = TransliderApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
