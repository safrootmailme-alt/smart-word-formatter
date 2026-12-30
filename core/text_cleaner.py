"""Arabic/English text cleaning and automatic direction (RTL/LTR) detection."""

from __future__ import annotations

import re
from .config import CleanerSpec

# Arabic Unicode ranges (letters, presentation forms, supplement)
_ARABIC_RE = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")
_LATIN_RE = re.compile(r"[A-Za-z]")
_ZERO_WIDTH_RE = re.compile(r"[\u200B\u200C\u200D\u200E\u200F\uFEFF\u2060]")
_MULTI_SPACE_RE = re.compile(r"[ \t\u00A0]+")
_TATWEEL_RE = re.compile(r"\u0640+")

# Punctuation spacing rules
_SPACE_BEFORE_PUNCT_RE = re.compile(r"\s+([,،.؛;!?؟:])")
_MISSING_SPACE_AFTER_AR_PUNCT_RE = re.compile(r"([،؛؟!])(?=[^\s\d»”\"\)\]])")
_MISSING_SPACE_AFTER_EN_PUNCT_RE = re.compile(r"([,;?!])(?=[A-Za-z\u0600-\u06FF])")
_SPACE_AFTER_OPEN_BRACKET_RE = re.compile(r"([\(\[«])\s+")
_SPACE_BEFORE_CLOSE_BRACKET_RE = re.compile(r"\s+([\)\]»])")
# Avoid breaking decimal numbers like 3.14 or URLs
_MISSING_SPACE_AFTER_DOT_RE = re.compile(r"(?<!\d)\.([A-Z\u0600-\u06FF])")


def detect_text_direction(text: str, default_rtl: bool = True) -> bool:
    """Return True if text should be RTL (Arabic), False for LTR (Latin)."""
    if not text:
        return default_rtl
    ar_count = len(_ARABIC_RE.findall(text))
    lat_count = len(_LATIN_RE.findall(text))
    if ar_count == 0 and lat_count == 0:
        return default_rtl
    # If Arabic letters exist and are at least 35% of alphabetic characters, prefer RTL
    total = ar_count + lat_count
    if ar_count / total >= 0.35:
        return True
    return False


def detect_document_rtl(paragraphs_text: list[str], default_language: str = "ar") -> bool:
    """Detect overall document direction from combined sample paragraphs."""
    combined = " ".join(p for p in paragraphs_text[:150] if p and p.strip())
    if not combined:
        return default_language != "en"
    ar_count = len(_ARABIC_RE.findall(combined))
    lat_count = len(_LATIN_RE.findall(combined))
    if ar_count == 0 and lat_count == 0:
        return default_language != "en"
    return ar_count >= lat_count * 0.4


def clean_text(text: str, spec: CleanerSpec, is_rtl: bool = True) -> str:
    """Clean pasted text while preserving meaningful content and structure."""
    if not text or not spec.enabled:
        return text

    result = text

    if spec.remove_zero_width_chars:
        result = _ZERO_WIDTH_RE.sub("", result)

    if spec.remove_tatweel:
        result = _TATWEEL_RE.sub("", result)

    # Normalize non-breaking spaces and tabs inside normal prose
    if spec.remove_extra_spaces:
        result = result.replace("\u00A0", " ")
        result = _MULTI_SPACE_RE.sub(" ", result)

    if spec.normalize_arabic_quotes:
        # Convert straight quotes paired around Arabic phrases cleanly? Keep gentle:
        # normalize double repeated quotes / weird curly mismatches
        result = result.replace("‘‘", "“").replace("’’", "”")
        result = result.replace("``", "“").replace("''", "”")

    if spec.fix_punctuation_spacing:
        # Fix common wrong punctuation when text is clearly Arabic
        if is_rtl:
            # Convert English comma/question/semicolon between Arabic words to Arabic punctuation
            result = re.sub(
                r"(?<=[\u0600-\u06FF\s]),(?=\s*[\u0600-\u06FF])", "،", result
            )
            result = re.sub(
                r"(?<=[\u0600-\u06FF]);(?=\s|$)", "؛", result
            )
            result = re.sub(
                r"(?<=[\u0600-\u06FF\s])\?(?=\s|$|[\u0600-\u06FF])", "؟", result
            )
        result = _SPACE_BEFORE_PUNCT_RE.sub(r"\1", result)
        result = _SPACE_AFTER_OPEN_BRACKET_RE.sub(r"\1", result)
        result = _SPACE_BEFORE_CLOSE_BRACKET_RE.sub(r"\1", result)
        result = _MISSING_SPACE_AFTER_AR_PUNCT_RE.sub(r"\1 ", result)
        result = _MISSING_SPACE_AFTER_EN_PUNCT_RE.sub(r"\1 ", result)
        # Careful with dots (don't touch URLs like www.example.com)
        if "http://" not in result and "https://" not in result and "www." not in result:
            result = _MISSING_SPACE_AFTER_DOT_RE.sub(r". \1", result)

    if spec.remove_extra_spaces:
        result = _MULTI_SPACE_RE.sub(" ", result)

    if spec.trim_paragraph_edges:
        result = result.strip()

    return result
