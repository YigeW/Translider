"""
translation_engine.py

Dispatches translation requests to the appropriate engine:
- Chinese <-> Chinese pairs (zh-CN, zh-TW, zh-HK):  opencc (offline, free)
- All other pairs:  API engine configured in config.yaml
"""

from __future__ import annotations

import os
import yaml

# ---------------------------------------------------------------------------
# Language code normalisation helpers
# ---------------------------------------------------------------------------

_CHINESE_CODES = {"zh-cn", "zh-tw", "zh-hk", "zh-sg", "zh-mo"}


def _norm(lang: str) -> str:
    return lang.strip().lower()


def is_chinese_pair(src: str, tgt: str) -> bool:
    return _norm(src) in _CHINESE_CODES and _norm(tgt) in _CHINESE_CODES


# ---------------------------------------------------------------------------
# opencc profile selection
# ---------------------------------------------------------------------------

def _opencc_profile(src: str, tgt: str) -> str:
    s, t = _norm(src), _norm(tgt)
    if s == "zh-cn":
        if t == "zh-hk":
            return "s2hk"
        # zh-TW, zh-SG, zh-MO → use Taiwan variant with phrase-level substitutions
        return "s2twp"
    if s in ("zh-tw", "zh-hk", "zh-sg", "zh-mo") and t == "zh-cn":
        return "t2s"
    # Generic Traditional <-> Traditional (e.g. zh-TW -> zh-HK)
    if s == "zh-tw" and t == "zh-hk":
        return "tw2hk"
    if s == "zh-hk" and t == "zh-tw":
        return "hk2t"
    # Fallback
    return "s2t"


class OpenCCEngine:
    def __init__(self, src: str, tgt: str):
        try:
            import opencc  # opencc-python-reimplemented
            profile = _opencc_profile(src, tgt)
            self._converter = opencc.OpenCC(profile)
        except ImportError as exc:
            raise RuntimeError(
                "opencc-python-reimplemented is not installed. "
                "Run setup.bat to install dependencies."
            ) from exc

    def translate(self, text: str) -> str:
        if not text or not text.strip():
            return text
        return self._converter.convert(text)


# ---------------------------------------------------------------------------
# API engine backends
# ---------------------------------------------------------------------------

class _DeepLBackend:
    def __init__(self, cfg: dict):
        try:
            import deepl
        except ImportError as exc:
            raise RuntimeError("deepl package is not installed.") from exc
        api_key = cfg.get("api_key", "")
        if not api_key or "YOUR_" in api_key:
            raise ValueError("DeepL API key is not configured in config.yaml.")
        self._translator = deepl.Translator(api_key)

    def translate(self, text: str, src: str, tgt: str) -> str:
        if not text or not text.strip():
            return text
        src_code = _to_deepl_source(src)
        tgt_code = _to_deepl_target(tgt)
        result = self._translator.translate_text(text, source_lang=src_code, target_lang=tgt_code)
        return result.text


class _GoogleBackend:
    def __init__(self, cfg: dict):
        try:
            from google.cloud import translate_v2 as google_translate
        except ImportError as exc:
            raise RuntimeError("google-cloud-translate package is not installed.") from exc
        api_key = cfg.get("api_key", "")
        if not api_key or "YOUR_" in api_key:
            raise ValueError("Google API key is not configured in config.yaml.")
        self._client = google_translate.Client(client_options={"api_key": api_key})

    def translate(self, text: str, src: str, tgt: str) -> str:
        if not text or not text.strip():
            return text
        result = self._client.translate(text, source_language=src, target_language=tgt)
        return result["translatedText"]


class _AzureBackend:
    def __init__(self, cfg: dict):
        try:
            from azure.ai.translation.text import TextTranslationClient
            from azure.core.credentials import AzureKeyCredential
        except ImportError as exc:
            raise RuntimeError("azure-ai-translation-text package is not installed.") from exc
        api_key = cfg.get("api_key", "")
        region = cfg.get("region", "")
        if not api_key or "YOUR_" in api_key:
            raise ValueError("Azure Translator API key is not configured in config.yaml.")
        self._client = TextTranslationClient(
            credential=AzureKeyCredential(api_key),
            region=region,
        )

    def translate(self, text: str, src: str, tgt: str) -> str:
        if not text or not text.strip():
            return text
        from azure.ai.translation.text.models import InputTextItem
        items = [InputTextItem(text=text)]
        response = self._client.translate(body=items, from_language=src, to_language=[tgt])
        return response[0].translations[0].text


class _OpenAIBackend:
    def __init__(self, cfg: dict):
        try:
            from openai import OpenAI
        except ImportError as exc:
            raise RuntimeError("openai package is not installed.") from exc
        api_key = cfg.get("api_key", "")
        if not api_key or "YOUR_" in api_key:
            raise ValueError("OpenAI API key is not configured in config.yaml.")
        self._client = OpenAI(api_key=api_key)
        self._model = cfg.get("model", "gpt-4o")

    def translate(self, text: str, src: str, tgt: str) -> str:
        if not text or not text.strip():
            return text
        prompt = (
            f"Translate the following text from {src} to {tgt}. "
            "Output only the translated text, no explanations or extra content.\n\n"
            f"{text}"
        )
        response = self._client.chat.completions.create(
            model=self._model,
            messages=[{"role": "user", "content": prompt}],
            temperature=0.1,
        )
        return response.choices[0].message.content.strip()


# ---------------------------------------------------------------------------
# Language code converters for DeepL
#
# DeepL has SEPARATE rules for source_lang and target_lang:
#   source_lang: no regional variants (EN, DE, ZH, FR, ...)
#   target_lang: regional variants required/preferred (EN-US, EN-GB, ZH-HANS, PT-PT, ...)
# ---------------------------------------------------------------------------

# source_lang codes (no region suffix)
_DEEPL_SOURCE_MAP = {
    "zh-cn": "ZH",
    "zh-tw": "ZH",
    "zh-hk": "ZH",
    "en": "EN",
    "de": "DE",
    "fr": "FR",
    "es": "ES",
    "it": "IT",
    "ja": "JA",
    "ko": "KO",
    "pt": "PT",
    "ru": "RU",
    "nl": "NL",
    "pl": "PL",
    "ar": "AR",
}

# target_lang codes (regional variants)
_DEEPL_TARGET_MAP = {
    "zh-cn": "ZH-HANS",
    "zh-tw": "ZH-HANT",
    "zh-hk": "ZH-HANT",
    "en": "EN-US",
    "de": "DE",
    "fr": "FR",
    "es": "ES",
    "it": "IT",
    "ja": "JA",
    "ko": "KO",
    "pt": "PT-PT",
    "ru": "RU",
    "nl": "NL",
    "pl": "PL",
    "ar": "AR",
}


def _to_deepl_source(lang: str) -> str:
    return _DEEPL_SOURCE_MAP.get(_norm(lang), _norm(lang).split("-")[0].upper())


def _to_deepl_target(lang: str) -> str:
    return _DEEPL_TARGET_MAP.get(_norm(lang), lang.upper())


# ---------------------------------------------------------------------------
# Config loader
# ---------------------------------------------------------------------------

def _load_config() -> dict:
    config_path = os.path.join(os.path.dirname(__file__), "config.yaml")
    if not os.path.exists(config_path):
        return {}
    with open(config_path, "r", encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


# ---------------------------------------------------------------------------
# Public TranslationEngine class
# ---------------------------------------------------------------------------

class TranslationEngine:
    """
    Unified translation engine. Instantiate once per translation job
    (src/tgt language pair).
    """

    def __init__(self, src_lang: str, tgt_lang: str):
        self.src_lang = src_lang.strip()
        self.tgt_lang = tgt_lang.strip()
        self._opencc: OpenCCEngine | None = None
        self._api_backend = None

        if is_chinese_pair(self.src_lang, self.tgt_lang):
            self._opencc = OpenCCEngine(self.src_lang, self.tgt_lang)
        else:
            cfg = _load_config()
            service = cfg.get("active_service", "deepl").lower()
            service_cfg = cfg.get(service, {})
            if service == "deepl":
                self._api_backend = _DeepLBackend(service_cfg)
            elif service == "google":
                self._api_backend = _GoogleBackend(service_cfg)
            elif service == "azure":
                self._api_backend = _AzureBackend(service_cfg)
            elif service == "openai":
                self._api_backend = _OpenAIBackend(service_cfg)
            else:
                raise ValueError(f"Unknown active_service '{service}' in config.yaml. "
                                 "Choose: deepl, google, azure, openai.")

    def translate(self, text: str) -> str:
        """Translate text from src_lang to tgt_lang, preserving whitespace-only strings."""
        if not text or not text.strip():
            return text
        if self._opencc:
            return self._opencc.translate(text)
        return self._api_backend.translate(text, self.src_lang, self.tgt_lang)
