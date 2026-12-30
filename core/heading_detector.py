"""Smart heading detection and hierarchical numbering for Arabic & English documents."""

from __future__ import annotations

import re
from typing import Optional

# Explicit existing numbering prefixes to strip before re-numbering
_EXISTING_NUMBER_RE = re.compile(
    r"^\s*(?:"
    r"(?:\d+(?:\.\d+){1,3}|[\u0660-\u0669]+(?:\.[\u0660-\u0669]+){1,3})\s*[\.\-\)\:\–—]?\s+"
    r"|(?:\d+|[\u0660-\u0669]+)\s*[\.\-\)\:\–—]\s*"
    r")"
)

# Arabic/English strong H1 patterns
_H1_PATTERNS = [
    re.compile(r"^(?:الفصل|الباب|القسم|الوحدة|الجزء)\s+(?:الأول|الثاني|الثالث|الرابع|الخامس|السادس|السابع|الثامن|التاسع|العاشر|\d+)"),
    re.compile(r"^(?:المقدمة|الخاتمة|الخلاصة|المراجع|المصادر|الفهرس|الملخص|التوصيات|النتائج|الملاحق)\s*[:：\-]?$"),
    re.compile(r"^(?:chapter|section|part)\s+(?:\d+|[IVXLC]+)\b", re.IGNORECASE),
    re.compile(r"^(?:introduction|conclusion|abstract|summary|references|bibliography|appendix|table of contents)\s*:?$", re.IGNORECASE),
    re.compile(r"^\d+\s*[\.\-\)]\s+\S"),
]

# H2 patterns
_H2_PATTERNS = [
    re.compile(r"^(?:المبحث|المحور|الفرع|المطلب)\s+(?:الأول|الثاني|الثالث|الرابع|الخامس|\d+)"),
    re.compile(r"^(?:أولاً|أولا|ثانياً|ثانيا|ثالثاً|ثالثا|رابعاً|رابعا|خامساً|خامسا|سادساً|سادسا|سابعاً|سابعا|ثامناً|تاسعاً|عاشراً)\s*[:：\-]"),
    re.compile(r"^\d+\.\d+\s*[\.\-\)]?\s+\S"),
]

# H3 patterns
_H3_PATTERNS = [
    re.compile(r"^\d+\.\d+\.\d+\s*[\.\-\)]?\s+\S"),
]

# Caption prefixes (do not treat these as headings!)
_CAPTION_RE = re.compile(
    r"^(?:شكل|الشكل|صورة|الصورة|رسم|جدول|الجدول|fig(?:ure)?\.?|table|chart)\s*(?:\d+|[\u0660-\u0669]+)?\s*[:：\-\.]",
    re.IGNORECASE,
)


def is_caption_text(text: str) -> bool:
    t = (text or "").strip()
    if not t:
        return False
    return bool(_CAPTION_RE.match(t))


def get_existing_heading_level(paragraph) -> Optional[int]:
    """Return 1..3 if the paragraph already has a Word Heading style."""
    style_name = (paragraph.style.name if paragraph.style else "") or ""
    low = style_name.lower().strip()
    if low in ("title", "عنوان"):
        return 1
    m = re.match(r"^(?:heading|عنوان)\s*(\d+)$", low)
    if m:
        lvl = int(m.group(1))
        return max(1, min(3, lvl))
    return None


def detect_heading_level(
    paragraph,
    body_size_pt: float = 12.0,
    smart_detect: bool = True,
) -> Optional[int]:
    """Detect whether a paragraph is Heading 1, 2, or 3."""
    existing = get_existing_heading_level(paragraph)
    if existing is not None:
        return existing

    if not smart_detect:
        return None

    text = (paragraph.text or "").strip()
    if not text or len(text) > 110:
        return None
    if is_caption_text(text):
        return None
    # Skip sentences that clearly look like body prose ending with a period
    if text.endswith(".") or text.endswith("،") or text.endswith(","):
        if len(text.split()) > 6:
            return None
    # Skip bullet/list-like entries ending with semicolon
    if text.endswith("؛") or text.endswith(";"):
        return None

    # Check explicit numbering/keyword patterns
    for pat in _H3_PATTERNS:
        if pat.match(text):
            return 3
    for pat in _H2_PATTERNS:
        if pat.match(text):
            return 2
    for pat in _H1_PATTERNS:
        if pat.match(text):
            return 1

    # Check visual clues: significantly larger font size or short fully-bold line
    runs = [r for r in paragraph.runs if r.text and r.text.strip()]
    if not runs:
        return None

    sizes = [r.font.size.pt for r in runs if r.font.size is not None]
    avg_size = sum(sizes) / len(sizes) if sizes else None
    all_bold = all(bool(r.bold) for r in runs)

    word_count = len(text.split())
    if avg_size is not None and avg_size >= body_size_pt + 4.5 and word_count <= 14:
        return 1
    if avg_size is not None and avg_size >= body_size_pt + 2.0 and word_count <= 14:
        return 2
    if all_bold and word_count <= 10 and not text.endswith((".", "،", ",")):
        # Short standalone bold line
        return 2 if text.endswith((":", "：")) else 2

    return None


def strip_existing_heading_number(text: str) -> str:
    """Remove leading numeric prefix like '1.2 ' or '1) ' when re-numbering."""
    return _EXISTING_NUMBER_RE.sub("", text).strip()


def should_skip_numbering(text: str) -> bool:
    """Don't number standalone structural sections like Intro/Conclusion/References/TOC."""
    low = (text or "").strip().lower().rstrip(":：")
    skip_words = {
        "فهرس المحتويات",
        "الفهرس",
        "المراجع",
        "المصادر",
        "table of contents",
        "references",
        "bibliography",
        "abstract",
        "الملخص",
    }
    return low in skip_words


class HeadingNumberer:
    """Generates clean hierarchical numbers: 1., 1.1., 1.1.1."""

    def __init__(self) -> None:
        self.counts = [0, 0, 0]

    def next_number(self, level: int) -> str:
        lvl = max(1, min(3, level)) - 1
        self.counts[lvl] += 1
        for i in range(lvl + 1, 3):
            self.counts[i] = 0
        if lvl == 0:
            return f"{self.counts[0]}."
        if lvl == 1:
            return f"{self.counts[0]}.{self.counts[1]}"
        return f"{self.counts[0]}.{self.counts[1]}.{self.counts[2]}"
