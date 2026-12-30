"""Exam & study-booklet auto-formatter (banner header/footer, yellow question bars,
red circled choice badges, choice matrix tables, diamond dividers, chemical subscripts).
"""

from __future__ import annotations

from functools import lru_cache
import io
from pathlib import Path
import re
from typing import Optional

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from docx.table import Table
from docx.text.paragraph import Paragraph
from PIL import Image, ImageDraw, ImageFont

from .config import ExamBookletSpec, FormatConfig
from .ooxml import (
    append_field,
    clean_hex,
    clear_paragraph_content,
    get_or_add,
    paragraph_has_image,
    set_cell_margins,
    set_cell_shading,
    set_row_cant_split,
    set_row_repeat_header,
    set_run_fonts_and_style,
    set_section_bidi,
    set_table_borders,
    set_table_rtl,
    set_table_width_full,
    set_update_fields_on_open,
    set_paragraph_alignment,
    set_paragraph_rtl,
)
from .text_cleaner import clean_text, detect_text_direction

# ---------------- Digit & Regex helpers ----------------

_AR_DIGITS = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
_EN_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")

# Question start: "48) ...", "٤٨) ...", "48- ...", "س 1:", "سؤال ٥ :"
_QUESTION_START_RE = re.compile(
    r"^\s*(?:(?:سؤال|س)\s*)?([\d\u0660-\u0669]+)\s*[\)\.\-\:\–—]\s*(.+?)\s*$"
)

# Known exam/book source tags in parentheses (Arabic or English)
_SOURCE_TAG_RE = re.compile(
    r"(\(\s*(?:دور\s*(?:أول|اول|ثان|ثاني)|كتاب\s+[^)]{2,25}|أزهر[^)]{0,15}|ازهر[^)]{0,15}|"
    r"ثانوية\s+عامة[^)]{0,15}|امتحان[^)]{0,20}|تجريبي[^)]{0,15}|وزارة[^)]{0,15}|"
    r"مصر\s*[\d\u0660-\u0669]{2,4}|[\d\u0660-\u0669]{4}|"
    r"[^)]{0,20}(?:٢٠|20)[\d\u0660-\u0669]{2})\s*\))"
)

# Single choice line: "أ) ...", "(ب) ...", "ج- ...", "د. ...", "A) ..."
_SINGLE_CHOICE_RE = re.compile(
    r"^\s*\(?\s*([أإآبجدهA-Da-d])\s*[\)\.\-\:\–—]?\s*\)?\s+(.+?)\s*$"
)
# Stricter single choice requiring at least a paren/punct delimiter (avoid matching normal Arabic words starting with أ)
_STRICT_SINGLE_CHOICE_RE = re.compile(
    r"^\s*(?:\(\s*([أإآبجدهA-Da-d])\s*\)|([أإآبجدهA-Da-d])\s*[\)\-\:\–—\.])\s*(.+?)\s*$"
)

# Inline multiple choices on one line, e.g.: "(أ) ...  (ب) ..." or "أ) ... ب) ..."
_INLINE_CHOICE_SPLIT_RE = re.compile(
    r"(?:^|\s+)(?:\(\s*([أإآبجدهA-Da-d])\s*\)|([أإآبجدهA-Da-d])\s*[\)\-\:])\s*"
)

# Chemical formula tokenizer:
# Matches chemical tokens like Fe2O3, Fe(OH)3, Fe2(SO4)3, (COO)2Fe, CO2, H2SO4, Ca(OH)2, N2, Cl2, O2
# Excludes standalone numbers, temperatures (850°C), and words like "A", "B", "API", "PDF".
_CHEM_TOKEN_RE = re.compile(
    r"(?<![A-Za-z0-9])"
    r"("
    r"(?:\([A-Z][a-z]?\d*(?:[A-Z][a-z]?\d*)*\)\d+)(?:[A-Z][a-z]?\d*)*"
    r"|(?:[A-Z][a-z]?\d*|\([A-Z][a-z]?\d*(?:[A-Z][a-z]?\d*)*\)\d*){2,}"
    r"|[A-Z][a-z]?\d+"
    r")"
    r"(?![A-Za-z0-9°])"
)

_CHOICE_LABEL_NORMALIZE = {
    "إ": "أ",
    "آ": "أ",
    "ا": "أ",
    "a": "A",
    "b": "B",
    "c": "C",
    "d": "D",
}

_FONT_CANDIDATES = [
    # Windows 11 Arabic-capable bold fonts
    r"C:\Windows\Fonts\arialbd.ttf",
    r"C:\Windows\Fonts\tahomabd.ttf",
    r"C:\Windows\Fonts\segoeuib.ttf",
    r"C:\Windows\Fonts\arial.ttf",
    r"C:\Windows\Fonts\tahoma.ttf",
    # Linux fallback fonts (for testing / cross-platform)
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/freefont/FreeSansBold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
]


def _normalize_choice_letter(ch: str) -> str:
    c = ch.strip()
    return _CHOICE_LABEL_NORMALIZE.get(c, c)


def _to_display_digits(text: str, use_arabic_indic: bool) -> str:
    return text.translate(_AR_DIGITS) if use_arabic_indic else text.translate(_EN_DIGITS)


def _hex_to_rgba(color_hex: str, alpha: int = 255) -> tuple[int, int, int, int]:
    c = clean_hex(color_hex, "C81E1E")
    return (int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16), alpha)


def _load_badge_font(size: int):
    for fp in _FONT_CANDIDATES:
        if Path(fp).exists():
            try:
                return ImageFont.truetype(fp, size)
            except Exception:
                continue
    return ImageFont.load_default()


@lru_cache(maxsize=32)
def make_circled_badge_png(letter: str, color_hex: str = "C81E1E", px: int = 160) -> bytes:
    """Render a crisp anti-aliased transparent PNG red circle with a single choice letter."""
    img = Image.new("RGBA", (px, px), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    color = _hex_to_rgba(color_hex, 255)
    stroke = max(6, px // 18)
    pad = stroke // 2 + 6
    draw.ellipse((pad, pad, px - pad, px - pad), outline=color, width=stroke, fill=(255, 255, 255, 225))

    font = _load_badge_font(int(px * 0.56))
    bbox = draw.textbbox((0, 0), letter, font=font)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    tx = (px - tw) / 2 - bbox[0]
    ty = (px - th) / 2 - bbox[1] - px * 0.03
    draw.text((tx, ty), letter, fill=color, font=font)

    # Downsample for extra-smooth edges inside Word
    final = img.resize((88, 88), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    final.save(buf, format="PNG")
    return buf.getvalue()


@lru_cache(maxsize=16)
def make_diamond_divider_png(color_hex: str = "4B6B94", width_px: int = 1800, height_px: int = 36) -> bytes:
    """Render a crisp dashed slate-blue horizontal line with diamond endpoints (◆ - - - - ◆)."""
    img = Image.new("RGBA", (width_px, height_px), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    color = _hex_to_rgba(color_hex, 255)
    cy = height_px // 2
    d_r = height_px // 3  # diamond radius
    margin = 20

    # Left & right diamonds
    left_cx = margin + d_r
    right_cx = width_px - margin - d_r
    draw.polygon(
        [(left_cx, cy - d_r), (left_cx + d_r, cy), (left_cx, cy + d_r), (left_cx - d_r, cy)],
        fill=color,
    )
    draw.polygon(
        [(right_cx, cy - d_r), (right_cx + d_r, cy), (right_cx, cy + d_r), (right_cx - d_r, cy)],
        fill=color,
    )

    # Dashed line between diamonds
    dash = 22
    gap = 14
    x = left_cx + d_r + 14
    end_x = right_cx - d_r - 14
    line_half = 3
    while x < end_x:
        x2 = min(end_x, x + dash)
        draw.rectangle((x, cy - line_half, x2, cy + line_half), fill=color)
        x += dash + gap

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _set_cell_no_borders(cell) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcBorders"))
    if existing is not None:
        tcPr.remove(existing)
    tcBorders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "none")
        tcBorders.append(b)
    tcPr.append(tcBorders)


def _set_table_no_borders(table) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "none")
        borders.append(b)
    tblPr.append(borders)


def _set_cell_width_pct(cell, pct_5000: int) -> None:
    """Set table cell width in 1/50th of a percent (5000 = 100%)."""
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = get_or_add(tcPr, "w:tcW")
    tcW.set(qn("w:w"), str(int(pct_5000)))
    tcW.set(qn("w:type"), "pct")


# Chemical formula tokenizer (includes optional state symbols (s), (l), (ℓ), (g), (aq))
_CHEM_STATE_RE = re.compile(r"\((?:aq|s|l|ℓ|g)\)")

# Lesson-mode structural patterns (Photo 2)
_LESSON_NOTES_HDR_RE = re.compile(
    r"^\s*(ملاحظات\s+هامة\s*(?:جداً|جدا)?|ملاحظات\s+مهمة|ملاحظات)\s*[:：\/\-]?\s*(.*)$"
)
_LESSON_TERM_RE = re.compile(
    r"^\s*(مصطلح|تعريف|مفهوم|قانون)\s*[/:\-：]\s*(.+?)\s*$"
)
_LESSON_SIDE_NOTE_RE = re.compile(
    r"^\s*(ملحوظة\s+هامة|ملحوظة\s+مهمة|ملحوظة|ملاحظة|تذكر)\s*[/:\-：]?\s*(.*)$"
)
_LESSON_WARNING_RE = re.compile(
    r"^\s*(و?خلي\s+بالك|انتبه|تنبيه|تحذير|هام\s+جداً|هام\s+جدا)\s*[/:\-：]?\s*(.*)$"
)
_LESSON_PILL_TITLE_RE = re.compile(
    r"^\s*(علاقات\s+هامة|قواعد\s+هامة|قوانين\s+هامة|ملخص|مقارنة|أمثلة\s+هامة|أمثلة|مراجعة\s+سريعة|الخلاصة)\s*[:：\/\-]?\s*$"
)
_LESSON_SUB_BADGE_RE = re.compile(
    r"^\s*(لاحظ\s+(?:أنه|انه|أن|ان)[^:\.\n]{0,40}|مثلاً|مثلا|مثال)\s*[:：]?\s*(.*)$"
)
_BULLET_PREFIX_RE = re.compile(r"^\s*(?:[\-\•\*\▸\◄\➤\←\→]+)\s*(.+?)\s*$")
_CHEM_EQ_ARROW_RE = re.compile(r"(?:-->|->|<->|<=>|⟶|→|⇌|⇄|⇒)")
_CHEM_FORMULA_HINT_RE = re.compile(r"[A-Z][a-z]?\d*|\((?:aq|s|l|ℓ|g)\)")


def _normalize_chem_arrows(text: str) -> str:
    return (
        text.replace("<->", " ⇌ ")
        .replace("<=>", " ⇌ ")
        .replace("-->", " ⟶ ")
        .replace("->", " ⟶ ")
        .replace("  ⟶  ", " ⟶ ")
        .replace("  ⇌  ", " ⇌ ")
    )


def _is_chemical_equation(text: str) -> bool:
    t = (text or "").strip()
    if not t or len(t) > 160:
        return False
    if _CHEM_EQ_ARROW_RE.search(t) and _CHEM_FORMULA_HINT_RE.search(t):
        return True
    return False


def _set_run_subscript(run) -> None:
    rPr = run._r.get_or_add_rPr()
    va = get_or_add(rPr, "w:vertAlign")
    va.set(qn("w:val"), "subscript")


def _add_formatted_text_with_subscripts(
    paragraph,
    text: str,
    font_arabic: str,
    font_latin: str,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    color_hex: str = "111827",
    is_rtl: bool = True,
    format_chem: bool = True,
    format_states: bool = True,
) -> None:
    """Add text to paragraph, automatically subscripting digits inside chemical formulas and (s)/(l)/(g)/(aq)."""
    if not text:
        return
    if not format_chem or (not any(ch.isdigit() for ch in text) and not _CHEM_STATE_RE.search(text)):
        r = paragraph.add_run(text)
        set_run_fonts_and_style(r, font_arabic, font_latin, size_pt, bold=bold, italic=italic, color_hex=color_hex, is_rtl=is_rtl)
        return

    # Combined pass over chemical tokens and state symbols
    combined_pat = re.compile(
        r"(" + _CHEM_STATE_RE.pattern + r")|" + _CHEM_TOKEN_RE.pattern
    ) if format_states else _CHEM_TOKEN_RE

    pos = 0
    for m in combined_pat.finditer(text):
        state_tok = m.group(1) if format_states else None
        chem_tok = m.group(2) if format_states else m.group(1)

        if state_tok:
            if m.start() > pos:
                r_plain = paragraph.add_run(text[pos:m.start()])
                set_run_fonts_and_style(r_plain, font_arabic, font_latin, size_pt, bold=bold, italic=italic, color_hex=color_hex, is_rtl=is_rtl)
            r_st = paragraph.add_run(state_tok)
            set_run_fonts_and_style(r_st, font_arabic, font_latin, max(8.0, size_pt - 1.0), bold=bold, italic=False, color_hex=color_hex, is_rtl=False)
            _set_run_subscript(r_st)
            pos = m.end()
            continue

        if not chem_tok or not (any(c.isalpha() for c in chem_tok) and any(c.isdigit() for c in chem_tok)):
            continue
        if m.start() > pos:
            r_plain = paragraph.add_run(text[pos:m.start()])
            set_run_fonts_and_style(r_plain, font_arabic, font_latin, size_pt, bold=bold, italic=italic, color_hex=color_hex, is_rtl=is_rtl)

        for part in re.findall(r"[A-Za-z\(\)]+|\d+", chem_tok):
            r_part = paragraph.add_run(part)
            set_run_fonts_and_style(r_part, font_arabic, font_latin, size_pt, bold=bold, italic=italic, color_hex=color_hex, is_rtl=False)
            if part.isdigit():
                _set_run_subscript(r_part)
        pos = m.end()

    if pos < len(text):
        r_tail = paragraph.add_run(text[pos:])
        set_run_fonts_and_style(r_tail, font_arabic, font_latin, size_pt, bold=bold, italic=italic, color_hex=color_hex, is_rtl=is_rtl)


def _iter_block_items(doc: Document):
    """Yield Paragraph and Table objects in exact document body order."""
    parent = doc.element.body
    for child in parent.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def _extract_image_blobs_from_paragraph(paragraph: Paragraph) -> list[bytes]:
    """Extract raw image bytes referenced by inline/anchored drawings inside a paragraph."""
    blobs: list[bytes] = []
    part = paragraph.part
    for el in paragraph._p.iter():
        for attr in (qn("r:embed"), qn("r:id")):
            rid = el.get(attr)
            if not rid:
                continue
            rel = part.rels.get(rid)
            if rel is not None and not rel.is_external and "image" in rel.reltype:
                try:
                    blobs.append(rel.target_part.blob)
                except Exception:
                    continue
    return blobs


def _extract_source_tag(text: str) -> tuple[str, str]:
    """Split optional exam/book source tag like '(دور ثان ٢٢)' or '(كتاب الوافي)' from question text."""
    matches = list(_SOURCE_TAG_RE.finditer(text))
    if matches:
        last = matches[-1]
        tag = last.group(1).strip()
        cleaned = (text[:last.start()] + text[last.end():]).strip()
        return cleaned, tag
    return text.strip(), ""


def _parse_inline_choices(text: str) -> Optional[list[tuple[str, str]]]:
    """Parse multiple choices placed on a single line like 'أ) ... ب) ...'."""
    matches = list(_INLINE_CHOICE_SPLIT_RE.finditer(text))
    if len(matches) < 2:
        return None
    items: list[tuple[str, str]] = []
    for idx, m in enumerate(matches):
        letter = _normalize_choice_letter(m.group(1) or m.group(2))
        start = m.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        body = text[start:end].strip().strip("•|")
        if body:
            items.append((letter, body))
    return items if len(items) >= 2 else None


def _parse_single_choice(text: str) -> Optional[tuple[str, str]]:
    m = _STRICT_SINGLE_CHOICE_RE.match(text)
    if not m:
        return None
    letter = _normalize_choice_letter(m.group(1) or m.group(2))
    body = m.group(3).strip()
    if not body:
        return None
    return (letter, body)


def _is_choice_matrix_table(table: Table) -> bool:
    """Detect tables like Q49/Q50 with 'الاختيارات' column or أ/ب/ج/د choice rows."""
    if len(table.rows) < 2 or len(table.columns) < 2:
        return False
    hdr_text = " ".join(c.text.strip() for c in table.rows[0].cells)
    if "اختيار" in hdr_text or "الاختيارات" in hdr_text or "الإختيارات" in hdr_text:
        return True
    col_vals = []
    for r in table.rows[1:]:
        vals = [c.text.strip() for c in r.cells]
        if vals:
            col_vals.append(_normalize_choice_letter(vals[0].strip("() ")))
    if len(set(col_vals) & {"أ", "ب", "ج", "د"}) >= 3:
        return True
    return False


def _add_header_footer_banners(doc: Document, spec: ExamBookletSpec, unit_title: str) -> None:
    """Create crisp sage-green header & footer banners matching the sample exam booklet style."""
    sec = doc.sections[0]
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False
    banner_hex = clean_hex(spec.banner_color_hex, "D7E3BE")

    # Clear default empty header paragraph
    hp0 = sec.header.paragraphs[0]
    clear_paragraph_content(hp0)
    hp0.paragraph_format.space_before = Pt(0)
    hp0.paragraph_format.space_after = Pt(0)
    # Minimal height paragraph spacer before header table -> replace directly via table
    h_tbl = sec.header.add_table(rows=1, cols=3, width=Cm(19.0))
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(h_tbl)
    set_table_rtl(h_tbl, True)
    _set_table_no_borders(h_tbl)

    # Col 0 (Right in RTL): Subject label | Col 1 (Center): Unit title | Col 2 (Left): Logo
    c_right, c_center, c_left = h_tbl.rows[0].cells
    _set_cell_width_pct(c_right, 1500)   # 30%
    _set_cell_width_pct(c_center, 2500)  # 50%
    _set_cell_width_pct(c_left, 1000)    # 20%
    for cell in (c_right, c_center, c_left):
        set_cell_shading(cell, banner_hex)
        set_cell_margins(cell, top_pt=5.0, bottom_pt=5.0, left_pt=8.0, right_pt=8.0)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    p_r = c_right.paragraphs[0]
    set_paragraph_rtl(p_r, True)
    set_paragraph_alignment(p_r, "start", True)
    p_r.paragraph_format.space_after = Pt(0)
    if spec.subject_label:
        lbl = _to_display_digits(spec.subject_label, spec.use_arabic_indic_digits)
        rr = p_r.add_run(lbl)
        set_run_fonts_and_style(rr, spec.font_arabic, spec.font_latin, 10.5, bold=True, color_hex="1F2937", is_rtl=True)

    p_c = c_center.paragraphs[0]
    set_paragraph_rtl(p_c, True)
    set_paragraph_alignment(p_c, "center", True)
    p_c.paragraph_format.space_after = Pt(0)
    title_txt = unit_title or spec.unit_title or ""
    if title_txt:
        rc = p_c.add_run(title_txt)
        set_run_fonts_and_style(
            rc, spec.font_arabic, spec.font_latin, 17.0, bold=True,
            color_hex=spec.title_color_hex, is_rtl=True,
        )

    p_l = c_left.paragraphs[0]
    set_paragraph_alignment(p_l, "end", True)
    p_l.paragraph_format.space_after = Pt(0)
    if spec.logo_path and Path(spec.logo_path).exists():
        try:
            p_l.add_run().add_picture(spec.logo_path, height=Cm(1.15))
        except Exception:
            pass

    # Clear default footer paragraph and add sage-green banner with white pills + black PAGE circle
    fp0 = sec.footer.paragraphs[0]
    clear_paragraph_content(fp0)
    fp0.paragraph_format.space_before = Pt(0)
    fp0.paragraph_format.space_after = Pt(0)

    f_tbl = sec.footer.add_table(rows=1, cols=5, width=Cm(19.0))
    f_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(f_tbl)
    set_table_rtl(f_tbl, True)
    _set_table_no_borders(f_tbl)

    # RTL cells: [Teacher pill] [spacer] [Black Page Circle] [spacer] [Phone pill]
    c_teacher, c_sp1, c_page, c_sp2, c_phone = f_tbl.rows[0].cells
    _set_cell_width_pct(c_teacher, 1800)  # 36%
    _set_cell_width_pct(c_sp1, 350)       # 7%
    _set_cell_width_pct(c_page, 700)      # 14%
    _set_cell_width_pct(c_sp2, 350)       # 7%
    _set_cell_width_pct(c_phone, 1800)    # 36%

    for cell in (c_teacher, c_sp1, c_page, c_sp2, c_phone):
        set_cell_margins(cell, top_pt=4.0, bottom_pt=4.0, left_pt=6.0, right_pt=6.0)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_shading(cell, banner_hex)

    # Teacher white pill box
    set_cell_shading(c_teacher, "FFFFFF")
    pt_el = c_teacher.paragraphs[0]
    set_paragraph_rtl(pt_el, True)
    set_paragraph_alignment(pt_el, "center", True)
    pt_el.paragraph_format.space_after = Pt(0)
    if spec.teacher_name:
        rt = pt_el.add_run(spec.teacher_name)
        set_run_fonts_and_style(rt, spec.font_arabic, spec.font_latin, 11.5, bold=True, color_hex="111827", is_rtl=True)

    # Black page number cell with gold dynamic PAGE field
    set_cell_shading(c_page, spec.page_circle_bg_hex)
    pp = c_page.paragraphs[0]
    set_paragraph_alignment(pp, "center", False)
    pp.paragraph_format.space_after = Pt(0)
    append_field(
        pp,
        instruction="PAGE",
        placeholder="1",
        font_arabic=spec.font_arabic,
        font_latin=spec.font_latin,
        size_pt=13.0,
        color_hex=spec.page_circle_text_hex,
        is_rtl=False,
    )
    # Bold the dynamic page number runs
    for r in pp.runs:
        r.bold = True

    # Phone white pill box
    set_cell_shading(c_phone, "FFFFFF")
    pph = c_phone.paragraphs[0]
    set_paragraph_rtl(pph, False)
    set_paragraph_alignment(pph, "center", False)
    pph.paragraph_format.space_after = Pt(0)
    if spec.phone_number:
        rph = pph.add_run(spec.phone_number)
        set_run_fonts_and_style(rph, spec.font_arabic, spec.font_latin, 11.5, bold=True, color_hex="111827", is_rtl=False)

    # Remove leading blank line height inside header/footer
    hp0.paragraph_format.line_spacing = Pt(1)
    fp0.paragraph_format.line_spacing = Pt(1)


def _add_question_bar(
    out_doc: Document,
    spec: ExamBookletSpec,
    q_num: str,
    q_text: str,
    source_tag: str = "",
) -> None:
    """Render a soft-yellow question bar with question stem on right & source tag on left."""
    tbl = out_doc.add_table(rows=1, cols=2 if source_tag else 1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(tbl)
    set_table_rtl(tbl, True)
    _set_table_no_borders(tbl)
    set_row_cant_split(tbl.rows[0])

    c_main = tbl.rows[0].cells[0]
    set_cell_shading(c_main, spec.question_bg_hex)
    set_cell_margins(c_main, top_pt=3.5, bottom_pt=3.5, left_pt=8.0, right_pt=8.0)
    c_main.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p_main = c_main.paragraphs[0]
    set_paragraph_rtl(p_main, True)
    set_paragraph_alignment(p_main, "start", True)
    p_main.paragraph_format.space_after = Pt(0)
    p_main.paragraph_format.line_spacing = 1.2
    p_main.paragraph_format.keep_with_next = True

    if q_num:
        num_disp = _to_display_digits(q_num, spec.use_arabic_indic_digits)
        rn = p_main.add_run(f"{num_disp}) ")
        set_run_fonts_and_style(rn, spec.font_arabic, spec.font_latin, 11.5, bold=True, color_hex="111827", is_rtl=True)

    _add_formatted_text_with_subscripts(
        p_main, q_text, spec.font_arabic, spec.font_latin, 11.5,
        bold=True, color_hex="111827", is_rtl=True,
        format_chem=spec.format_chemical_subscripts,
    )

    if source_tag:
        _set_cell_width_pct(c_main, 3900)  # 78%
        c_tag = tbl.rows[0].cells[1]
        _set_cell_width_pct(c_tag, 1100)  # 22%
        set_cell_shading(c_tag, spec.question_bg_hex)
        set_cell_margins(c_tag, top_pt=3.5, bottom_pt=3.5, left_pt=6.0, right_pt=6.0)
        c_tag.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        p_tag = c_tag.paragraphs[0]
        set_paragraph_rtl(p_tag, True)
        set_paragraph_alignment(p_tag, "end", True)
        p_tag.paragraph_format.space_after = Pt(0)
        p_tag.paragraph_format.keep_with_next = True
        rt = p_tag.add_run(source_tag)
        set_run_fonts_and_style(
            rt, spec.font_arabic, spec.font_latin, 9.5,
            bold=True, italic=True, color_hex=spec.source_tag_color_hex, is_rtl=True,
        )
    else:
        _set_cell_width_pct(c_main, 5000)


def _add_choices_block(
    out_doc: Document,
    spec: ExamBookletSpec,
    choices: list[tuple[str, str]],
) -> None:
    """Render choices with red circled badges in either a 2x2 RTL grid or a 1-column list."""
    if not choices:
        return

    max_len = max(len(body) for _, body in choices)
    use_grid = (
        spec.choice_layout == "grid_2x2"
        or (spec.choice_layout == "auto" and len(choices) == 4 and max_len <= 42)
    )

    if use_grid:
        rows_count = (len(choices) + 1) // 2
        tbl = out_doc.add_table(rows=rows_count, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_width_full(tbl)
        set_table_rtl(tbl, True)
        _set_table_no_borders(tbl)

        for idx, (letter, body) in enumerate(choices):
            r_idx = idx // 2
            c_idx = idx % 2
            set_row_cant_split(tbl.rows[r_idx])
            cell = tbl.rows[r_idx].cells[c_idx]
            _set_cell_width_pct(cell, 2500)
            set_cell_margins(cell, top_pt=2.5, bottom_pt=2.5, left_pt=6.0, right_pt=6.0)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            p = cell.paragraphs[0]
            set_paragraph_rtl(p, True)
            set_paragraph_alignment(p, "start", True)
            p.paragraph_format.space_after = Pt(0)
            badge_bytes = make_circled_badge_png(letter, spec.choice_badge_color_hex)
            p.add_run().add_picture(io.BytesIO(badge_bytes), width=Cm(0.55))
            sp = p.add_run("  ")
            set_run_fonts_and_style(sp, spec.font_arabic, spec.font_latin, 11.0, is_rtl=True)
            body_rtl = detect_text_direction(body, default_rtl=True)
            _add_formatted_text_with_subscripts(
                p, body, spec.font_arabic, spec.font_latin, 11.0,
                bold=False, color_hex="111827", is_rtl=body_rtl,
                format_chem=spec.format_chemical_subscripts,
            )
    else:
        for letter, body in choices:
            p = out_doc.add_paragraph()
            set_paragraph_rtl(p, True)
            set_paragraph_alignment(p, "start", True)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.0)
            p.paragraph_format.left_indent = Cm(0.4)
            p.paragraph_format.right_indent = Cm(0.4)
            p.paragraph_format.line_spacing = 1.18
            badge_bytes = make_circled_badge_png(letter, spec.choice_badge_color_hex)
            p.add_run().add_picture(io.BytesIO(badge_bytes), width=Cm(0.55))
            sp = p.add_run("  ")
            set_run_fonts_and_style(sp, spec.font_arabic, spec.font_latin, 11.0, is_rtl=True)
            body_rtl = detect_text_direction(body, default_rtl=True)
            _add_formatted_text_with_subscripts(
                p, body, spec.font_arabic, spec.font_latin, 11.0,
                bold=False, color_hex="111827", is_rtl=body_rtl,
                format_chem=spec.format_chemical_subscripts,
            )


def _add_styled_table(
    out_doc: Document,
    src_table: Table,
    spec: ExamBookletSpec,
    cfg: FormatConfig,
) -> None:
    """Copy a table into out_doc with sage-green headers, red circled choice badges, and chemical subscripts."""
    n_rows = len(src_table.rows)
    n_cols = len(src_table.columns)
    if n_rows == 0 or n_cols == 0:
        return

    is_matrix = _is_choice_matrix_table(src_table)
    dst_tbl = out_doc.add_table(rows=n_rows, cols=n_cols)
    dst_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(dst_tbl)
    set_table_rtl(dst_tbl, True)
    set_table_borders(
        dst_tbl,
        color_hex=cfg.tables.border_color_hex,
        size_eighth_pt=cfg.tables.border_size_eighth_pt,
        header_bottom_color_hex=cfg.tables.border_color_hex,
    )

    for r_idx, src_row in enumerate(src_table.rows):
        dst_row = dst_tbl.rows[r_idx]
        set_row_cant_split(dst_row)
        is_header = r_idx == 0
        if is_header:
            set_row_repeat_header(dst_row, True)

        for c_idx in range(n_cols):
            val = src_row.cells[c_idx].text.strip()
            cell = dst_row.cells[c_idx]
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell, top_pt=3.0, bottom_pt=3.0, left_pt=5.0, right_pt=5.0)

            if is_header:
                set_cell_shading(cell, spec.table_header_bg_hex)
            elif is_matrix and c_idx == 0:
                set_cell_shading(cell, "EEF3E5")
            elif cfg.tables.use_zebra_striping and r_idx % 2 == 0:
                set_cell_shading(cell, cfg.tables.zebra_bg_hex)

            p = cell.paragraphs[0]
            set_paragraph_alignment(p, "center", True)
            p.paragraph_format.space_before = Pt(1.0)
            p.paragraph_format.space_after = Pt(1.0)

            norm_letter = _normalize_choice_letter(val.strip("()-. "))
            if is_matrix and not is_header and c_idx == 0 and norm_letter in ("أ", "ب", "ج", "د", "A", "B", "C", "D"):
                badge_bytes = make_circled_badge_png(norm_letter, spec.choice_badge_color_hex)
                p.add_run().add_picture(io.BytesIO(badge_bytes), width=Cm(0.55))
            else:
                cell_rtl = detect_text_direction(val, default_rtl=True)
                set_paragraph_rtl(p, cell_rtl)
                _add_formatted_text_with_subscripts(
                    p, val, spec.font_arabic, spec.font_latin,
                    cfg.tables.size_pt,
                    bold=is_header,
                    color_hex="111827",
                    is_rtl=cell_rtl,
                    format_chem=spec.format_chemical_subscripts,
                )


def _add_diamond_divider(out_doc: Document, spec: ExamBookletSpec, width_cm: float) -> None:
    if not spec.show_dividers:
        return
    p = out_doc.add_paragraph()
    set_paragraph_alignment(p, "center", True)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = 1.0
    div_bytes = make_diamond_divider_png(spec.divider_color_hex)
    p.add_run().add_picture(io.BytesIO(div_bytes), width=Cm(max(10.0, width_cm - 0.6)))


def _add_image_bytes(out_doc: Document, blob: bytes, max_width_cm: float) -> None:
    p = out_doc.add_paragraph()
    set_paragraph_alignment(p, "center", True)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    try:
        with Image.open(io.BytesIO(blob)) as im:
            w_px, h_px = im.size
        # Keep reasonable default physical width (around 96 dpi), clamped to max_width_cm
        natural_cm = (w_px / 96.0) * 2.54
        target_cm = min(max_width_cm, max(3.5, natural_cm))
        p.add_run().add_picture(io.BytesIO(blob), width=Cm(target_cm))
    except Exception:
        try:
            p.add_run().add_picture(io.BytesIO(blob), width=Cm(min(12.0, max_width_cm)))
        except Exception:
            pass


# ---------------- Lesson Notes Booklet (Photo 2) ----------------

def _set_page_frame_border(section, color_hex: str = "D7E5C0", size_eighth_pt: int = 36) -> None:
    """Apply a soft colored page border frame matching the booklet lesson style."""
    sectPr = section._sectPr
    existing = sectPr.find(qn("w:pgBorders"))
    if existing is not None:
        sectPr.remove(existing)
    pgBorders = OxmlElement("w:pgBorders")
    pgBorders.set(qn("w:offsetFrom"), "page")
    c = clean_hex(color_hex, "D7E5C0")
    for side in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), str(size_eighth_pt))
        b.set(qn("w:space"), "6")
        b.set(qn("w:color"), c)
        pgBorders.append(b)
    sectPr.append(pgBorders)


def _set_cell_border_box(cell, color_hex: str, size_eighth_pt: int = 8) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcBorders"))
    if existing is not None:
        tcPr.remove(existing)
    tcBorders = OxmlElement("w:tcBorders")
    c = clean_hex(color_hex)
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), str(size_eighth_pt))
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), c)
        tcBorders.append(b)
    tcPr.append(tcBorders)


def _add_lesson_header_footer(doc: Document, spec: ExamBookletSpec, unit_title: str) -> None:
    """Create Photo 2 header (red lecture label right, white unit-title pill left) & footer."""
    sec = doc.sections[0]
    sec.header.is_linked_to_previous = False
    sec.footer.is_linked_to_previous = False
    banner_hex = clean_hex(spec.banner_color_hex, "D7E5C0")

    hp0 = sec.header.paragraphs[0]
    clear_paragraph_content(hp0)
    hp0.paragraph_format.space_before = Pt(0)
    hp0.paragraph_format.space_after = Pt(0)
    hp0.paragraph_format.line_spacing = Pt(1)

    h_tbl = sec.header.add_table(rows=1, cols=3, width=Cm(19.0))
    h_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(h_tbl)
    set_table_rtl(h_tbl, True)
    _set_table_no_borders(h_tbl)

    c_right, c_mid, c_left = h_tbl.rows[0].cells
    _set_cell_width_pct(c_right, 1600)
    _set_cell_width_pct(c_mid, 1400)
    _set_cell_width_pct(c_left, 2000)

    for cell in (c_right, c_mid):
        set_cell_shading(cell, banner_hex)
        set_cell_margins(cell, top_pt=5.0, bottom_pt=5.0, left_pt=8.0, right_pt=8.0)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    # White pill unit title cell on left
    set_cell_shading(c_left, "FFFFFF")
    set_cell_margins(c_left, top_pt=4.0, bottom_pt=4.0, left_pt=10.0, right_pt=10.0)
    _set_cell_border_box(c_left, banner_hex, size_eighth_pt=12)
    c_left.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    p_r = c_right.paragraphs[0]
    set_paragraph_rtl(p_r, True)
    set_paragraph_alignment(p_r, "start", True)
    p_r.paragraph_format.space_after = Pt(0)
    if spec.subject_label:
        rl = p_r.add_run(_to_display_digits(spec.subject_label, spec.use_arabic_indic_digits))
        set_run_fonts_and_style(rl, spec.font_arabic, spec.font_latin, 13.0, bold=True, color_hex="C81E1E", is_rtl=True)

    p_l = c_left.paragraphs[0]
    set_paragraph_rtl(p_l, True)
    set_paragraph_alignment(p_l, "center", True)
    p_l.paragraph_format.space_after = Pt(0)
    if unit_title:
        ru = p_l.add_run(unit_title)
        set_run_fonts_and_style(ru, spec.font_arabic, spec.font_latin, 14.5, bold=True, color_hex="111827", is_rtl=True)

    # Footer matching Photo 2: red teacher name right, black circle page num center, white phone pill left
    fp0 = sec.footer.paragraphs[0]
    clear_paragraph_content(fp0)
    fp0.paragraph_format.space_before = Pt(0)
    fp0.paragraph_format.space_after = Pt(0)
    fp0.paragraph_format.line_spacing = Pt(1)

    f_tbl = sec.footer.add_table(rows=1, cols=5, width=Cm(19.0))
    f_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(f_tbl)
    set_table_rtl(f_tbl, True)
    _set_table_no_borders(f_tbl)

    c_teacher, c_sp1, c_page, c_sp2, c_phone = f_tbl.rows[0].cells
    _set_cell_width_pct(c_teacher, 1800)
    _set_cell_width_pct(c_sp1, 350)
    _set_cell_width_pct(c_page, 700)
    _set_cell_width_pct(c_sp2, 350)
    _set_cell_width_pct(c_phone, 1800)

    for cell in (c_teacher, c_sp1, c_page, c_sp2, c_phone):
        set_cell_margins(cell, top_pt=4.0, bottom_pt=4.0, left_pt=6.0, right_pt=6.0)
        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        set_cell_shading(cell, banner_hex)

    pt_el = c_teacher.paragraphs[0]
    set_paragraph_rtl(pt_el, True)
    set_paragraph_alignment(pt_el, "center", True)
    pt_el.paragraph_format.space_after = Pt(0)
    if spec.teacher_name:
        rt = pt_el.add_run(spec.teacher_name)
        set_run_fonts_and_style(rt, spec.font_arabic, spec.font_latin, 12.5, bold=True, color_hex="C81E1E", is_rtl=True)

    set_cell_shading(c_page, spec.page_circle_bg_hex)
    pp = c_page.paragraphs[0]
    set_paragraph_alignment(pp, "center", False)
    pp.paragraph_format.space_after = Pt(0)
    append_field(
        pp, instruction="PAGE", placeholder="1",
        font_arabic=spec.font_arabic, font_latin=spec.font_latin,
        size_pt=13.0, color_hex=spec.page_circle_text_hex, is_rtl=False,
    )
    for r in pp.runs:
        r.bold = True

    set_cell_shading(c_phone, "FFFFFF")
    pph = c_phone.paragraphs[0]
    set_paragraph_rtl(pph, False)
    set_paragraph_alignment(pph, "center", False)
    pph.paragraph_format.space_after = Pt(0)
    if spec.phone_number:
        rph = pph.add_run(spec.phone_number)
        set_run_fonts_and_style(rph, spec.font_arabic, spec.font_latin, 12.0, bold=True, color_hex="111827", is_rtl=False)


def _add_pill_banner(
    out_doc: Document,
    spec: ExamBookletSpec,
    text: str,
    align: str = "center",
    bg_hex: Optional[str] = None,
    fg_hex: Optional[str] = None,
    keep_with_next: bool = True,
) -> None:
    """Centered or right-aligned dark maroon pill heading with bold yellow text."""
    bg = clean_hex(bg_hex or spec.accent_dark_hex, "4B1E1E")
    fg = clean_hex(fg_hex or spec.accent_highlight_hex, "FACC15")

    tbl = out_doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER if align == "center" else WD_TABLE_ALIGNMENT.RIGHT
    tbl.autofit = False
    set_table_rtl(tbl, True)
    _set_table_no_borders(tbl)
    tblPr = tbl._tbl.tblPr
    tblW = get_or_add(tblPr, "w:tblW")
    tblW.set(qn("w:w"), "2200" if align == "center" else "2600")
    tblW.set(qn("w:type"), "pct")
    set_row_cant_split(tbl.rows[0])

    cell = tbl.rows[0].cells[0]
    set_cell_shading(cell, bg)
    set_cell_margins(cell, top_pt=3.0, bottom_pt=3.0, left_pt=10.0, right_pt=10.0)
    p = cell.paragraphs[0]
    set_paragraph_rtl(p, True)
    set_paragraph_alignment(p, "center", True)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.keep_with_next = keep_with_next
    r = p.add_run(text)
    set_run_fonts_and_style(r, spec.font_arabic, spec.font_latin, 12.0, bold=True, color_hex=fg, is_rtl=True)


def _add_equation_box(out_doc: Document, spec: ExamBookletSpec, text: str) -> None:
    """Render a chemical equation centered inside a crisp red-bordered box."""
    eq_text = _normalize_chem_arrows(text)
    tbl = out_doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_rtl(tbl, False)
    _set_table_no_borders(tbl)
    tblPr = tbl._tbl.tblPr
    tblW = get_or_add(tblPr, "w:tblW")
    tblW.set(qn("w:w"), "4100")  # ~82% width
    tblW.set(qn("w:type"), "pct")
    set_row_cant_split(tbl.rows[0])

    cell = tbl.rows[0].cells[0]
    set_cell_shading(cell, "FFFFFF")
    _set_cell_border_box(cell, spec.equation_border_hex, size_eighth_pt=8)
    set_cell_margins(cell, top_pt=4.0, bottom_pt=4.0, left_pt=10.0, right_pt=10.0)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

    p = cell.paragraphs[0]
    eq_rtl = detect_text_direction(eq_text, default_rtl=False)
    set_paragraph_rtl(p, eq_rtl)
    set_paragraph_alignment(p, "center", eq_rtl)
    p.paragraph_format.space_after = Pt(0)
    _add_formatted_text_with_subscripts(
        p, eq_text, spec.font_arabic, spec.font_latin,
        12.0, bold=True, color_hex="111827", is_rtl=eq_rtl,
        format_chem=spec.format_chemical_subscripts,
        format_states=spec.format_state_subscripts,
    )

    sp = out_doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(3)
    sp.paragraph_format.line_spacing = Pt(2)


def _add_term_strip(out_doc: Document, spec: ExamBookletSpec, label: str, body: str) -> None:
    """Render 'مصطلح / ...' strip with dark maroon badge on right & soft peach bar beside it."""
    tbl = out_doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(tbl)
    set_table_rtl(tbl, True)
    _set_table_no_borders(tbl)
    set_row_cant_split(tbl.rows[0])

    c_lbl, c_body = tbl.rows[0].cells
    _set_cell_width_pct(c_lbl, 850)   # 17%
    _set_cell_width_pct(c_body, 4150) # 83%

    set_cell_shading(c_lbl, spec.accent_dark_hex)
    set_cell_margins(c_lbl, top_pt=4.0, bottom_pt=4.0, left_pt=6.0, right_pt=6.0)
    c_lbl.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    pl = c_lbl.paragraphs[0]
    set_paragraph_rtl(pl, True)
    set_paragraph_alignment(pl, "center", True)
    pl.paragraph_format.space_after = Pt(0)
    rl = pl.add_run(f"{label} /")
    set_run_fonts_and_style(rl, spec.font_arabic, spec.font_latin, 12.0, bold=True, color_hex="FFFFFF", is_rtl=True)

    set_cell_shading(c_body, spec.term_bg_hex)
    set_cell_margins(c_body, top_pt=4.0, bottom_pt=4.0, left_pt=8.0, right_pt=8.0)
    c_body.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    pb = c_body.paragraphs[0]
    set_paragraph_rtl(pb, True)
    set_paragraph_alignment(pb, "start", True)
    pb.paragraph_format.space_after = Pt(0)
    _add_formatted_text_with_subscripts(
        pb, body, spec.font_arabic, spec.font_latin, 11.5,
        bold=True, color_hex="111827", is_rtl=True,
        format_chem=spec.format_chemical_subscripts,
        format_states=spec.format_state_subscripts,
    )

    sp = out_doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3)
    sp.paragraph_format.line_spacing = Pt(2)


def _add_callout_box(
    out_doc: Document,
    spec: ExamBookletSpec,
    title: str,
    body_lines: list[str],
    bg_hex: str,
    title_color_hex: str,
    body_color_hex: str = "FFFFFF",
    with_pill_header: bool = False,
) -> None:
    """Render either the deep-navy 'ملحوظة هامة' box or the deep-green 'وخلي بالك' box."""
    if with_pill_header and title:
        _add_pill_banner(out_doc, spec, title, align="start", keep_with_next=True)

    tbl = out_doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(tbl)
    set_table_rtl(tbl, True)
    _set_table_no_borders(tbl)
    set_row_cant_split(tbl.rows[0])

    cell = tbl.rows[0].cells[0]
    set_cell_shading(cell, bg_hex)
    set_cell_margins(cell, top_pt=6.0, bottom_pt=6.0, left_pt=12.0, right_pt=12.0)

    p0 = cell.paragraphs[0]
    set_paragraph_rtl(p0, True)
    set_paragraph_alignment(p0, "center" if not with_pill_header else "start", True)
    p0.paragraph_format.space_after = Pt(2.0)
    p0.paragraph_format.line_spacing = 1.25

    if not with_pill_header and title:
        rt = p0.add_run(title)
        set_run_fonts_and_style(rt, spec.font_arabic, spec.font_latin, 11.5, bold=True, color_hex=title_color_hex, is_rtl=True)
        for line in body_lines:
            p = cell.add_paragraph()
            set_paragraph_rtl(p, True)
            set_paragraph_alignment(p, "start", True)
            p.paragraph_format.space_after = Pt(2.0)
            p.paragraph_format.line_spacing = 1.25
            _add_formatted_text_with_subscripts(
                p, line, spec.font_arabic, spec.font_latin, 11.0,
                bold=True, color_hex=body_color_hex, is_rtl=True,
                format_chem=spec.format_chemical_subscripts,
                format_states=spec.format_state_subscripts,
            )
    else:
        for i, line in enumerate(body_lines):
            p = p0 if i == 0 else cell.add_paragraph()
            set_paragraph_rtl(p, True)
            set_paragraph_alignment(p, "start", True)
            p.paragraph_format.space_after = Pt(2.0)
            p.paragraph_format.line_spacing = 1.25
            _add_formatted_text_with_subscripts(
                p, line, spec.font_arabic, spec.font_latin, 11.0,
                bold=True, color_hex=body_color_hex, is_rtl=True,
                format_chem=spec.format_chemical_subscripts,
                format_states=spec.format_state_subscripts,
            )

    sp = out_doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = Pt(2)


def _add_lesson_table(
    out_doc: Document,
    src_table: Table,
    spec: ExamBookletSpec,
    cfg: FormatConfig,
) -> None:
    """Style comparison/graph tables with dark plum header row & first label column (Photo 2)."""
    n_rows = len(src_table.rows)
    n_cols = len(src_table.columns)
    if n_rows == 0 or n_cols == 0:
        return

    dst_tbl = out_doc.add_table(rows=n_rows, cols=n_cols)
    dst_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(dst_tbl)
    set_table_rtl(dst_tbl, True)
    set_table_borders(
        dst_tbl,
        color_hex=spec.table_dark_header_hex,
        size_eighth_pt=8,
        header_bottom_color_hex=spec.table_dark_header_hex,
    )

    for r_idx, src_row in enumerate(src_table.rows):
        dst_row = dst_tbl.rows[r_idx]
        set_row_cant_split(dst_row)
        is_header = r_idx == 0
        if is_header:
            set_row_repeat_header(dst_row, True)

        for c_idx in range(n_cols):
            src_cell = src_row.cells[c_idx]
            val = src_cell.text.strip()
            cell = dst_row.cells[c_idx]
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            set_cell_margins(cell, top_pt=4.0, bottom_pt=4.0, left_pt=5.0, right_pt=5.0)

            is_side_label = (not is_header and c_idx == 0 and any(k in val for k in ("الشكل", "الرسم", "البياني", "وجه", "العلاقة")))
            if is_header or is_side_label:
                set_cell_shading(cell, spec.table_dark_header_hex)
            else:
                set_cell_shading(cell, "FFFFFF")

            p = cell.paragraphs[0]
            set_paragraph_alignment(p, "center", True)
            p.paragraph_format.space_before = Pt(1.0)
            p.paragraph_format.space_after = Pt(1.0)

            # Copy any embedded graph images inside this cell
            cell_blobs = []
            for sp in src_cell.paragraphs:
                cell_blobs.extend(_extract_image_blobs_from_paragraph(sp))

            if val:
                txt_color = "FFFFFF" if (is_header or is_side_label) else "111827"
                cell_rtl = detect_text_direction(val, default_rtl=True)
                set_paragraph_rtl(p, cell_rtl)
                _add_formatted_text_with_subscripts(
                    p, val, spec.font_arabic, spec.font_latin,
                    cfg.tables.size_pt, bold=(is_header or is_side_label),
                    color_hex=txt_color, is_rtl=cell_rtl,
                    format_chem=spec.format_chemical_subscripts,
                    format_states=spec.format_state_subscripts,
                )

            for b in cell_blobs:
                img_p = cell.add_paragraph() if val else p
                set_paragraph_alignment(img_p, "center", True)
                img_p.paragraph_format.space_after = Pt(0)
                try:
                    img_p.add_run().add_picture(io.BytesIO(b), width=Cm(min(4.8, 16.0 / max(2, n_cols))))
                except Exception:
                    pass


def _add_dashed_green_divider(out_doc: Document) -> None:
    p = out_doc.add_paragraph()
    set_paragraph_alignment(p, "center", True)
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(5)
    p.paragraph_format.line_spacing = Pt(2)
    div_bytes = make_diamond_divider_png("16A34A")
    p.add_run().add_picture(io.BytesIO(div_bytes), width=Cm(16.0))


def _format_document_as_lesson_booklet(
    src_doc: Document,
    cfg: FormatConfig,
    report,
) -> Document:
    """Build a lecture-notes styled Word Document matching Photo 2."""
    spec = cfg.exam_booklet
    out_doc = Document()

    sec = out_doc.sections[0]
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width = Cm(min(cfg.page.width_cm, cfg.page.height_cm))
    sec.page_height = Cm(max(cfg.page.width_cm, cfg.page.height_cm))
    sec.top_margin = Cm(max(0.8, cfg.page.margin_top_cm))
    sec.bottom_margin = Cm(max(0.8, cfg.page.margin_bottom_cm))
    sec.left_margin = Cm(max(0.8, cfg.page.margin_left_cm))
    sec.right_margin = Cm(max(0.8, cfg.page.margin_right_cm))
    sec.header_distance = Cm(0.25)
    sec.footer_distance = Cm(0.25)
    set_section_bidi(sec, True)
    _set_page_frame_border(sec, spec.lesson_frame_color_hex, size_eighth_pt=32)

    usable_width_cm = max(10.0, (sec.page_width / 360000.0) - (sec.left_margin / 360000.0) - (sec.right_margin / 360000.0))
    img_max_w = min(cfg.images.max_width_cm, usable_width_cm - 0.8)

    items = list(_iter_block_items(src_doc))
    unit_title = spec.unit_title.strip()
    consumed_title_idx: Optional[int] = None
    if not unit_title:
        for idx, item in enumerate(items):
            if isinstance(item, Paragraph):
                t = item.text.strip()
                if not t:
                    continue
                if (_LESSON_NOTES_HDR_RE.match(t) or _LESSON_TERM_RE.match(t)
                        or _LESSON_SIDE_NOTE_RE.match(t) or _LESSON_WARNING_RE.match(t)):
                    break
                if len(t.split()) <= 6:
                    unit_title = t
                    consumed_title_idx = idx
                    break

    _add_lesson_header_footer(out_doc, spec, unit_title)
    set_update_fields_on_open(out_doc, True)

    i = 0
    n = len(items)
    while i < n:
        if i == consumed_title_idx:
            i += 1
            continue
        item = items[i]

        if isinstance(item, Table):
            _add_lesson_table(out_doc, item, spec, cfg)
            report.formatted_tables += 1
            i += 1
            continue

        blobs = _extract_image_blobs_from_paragraph(item)
        text = clean_text(item.text or "", cfg.cleaner, is_rtl=True) if cfg.cleaner.enabled else (item.text or "").strip()

        if not text and not blobs:
            report.removed_empty_paragraphs += 1
            i += 1
            continue

        # 1. Notes card header ("ملاحظات هامة جداً")
        m_notes = _LESSON_NOTES_HDR_RE.match(text)
        if m_notes:
            _add_pill_banner(out_doc, spec, m_notes.group(1), align="start", keep_with_next=True)
            report.formatted_headings += 1
            # Add bordered white container for subsequent lines until next major section
            card = out_doc.add_table(rows=1, cols=1)
            card.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_width_full(card)
            set_table_rtl(card, True)
            _set_table_no_borders(card)
            cell = card.rows[0].cells[0]
            set_cell_shading(cell, "FFFFFF")
            _set_cell_border_box(cell, "1E3A5F", size_eighth_pt=8)
            set_cell_margins(cell, top_pt=6.0, bottom_pt=6.0, left_pt=10.0, right_pt=10.0)
            first_used = False
            if m_notes.group(2).strip():
                p_in = cell.paragraphs[0]
                first_used = True
                set_paragraph_rtl(p_in, True)
                _add_formatted_text_with_subscripts(
                    p_in, m_notes.group(2).strip(), spec.font_arabic, spec.font_latin,
                    11.0, bold=True, color_hex="0369A1", is_rtl=True,
                    format_chem=spec.format_chemical_subscripts,
                    format_states=spec.format_state_subscripts,
                )

            i += 1
            while i < n:
                nxt = items[i]
                if isinstance(nxt, Table):
                    break
                nt = (nxt.text or "").strip()
                if not nt:
                    i += 1
                    continue
                if (_LESSON_TERM_RE.match(nt) or _LESSON_SIDE_NOTE_RE.match(nt)
                        or _LESSON_WARNING_RE.match(nt) or _LESSON_PILL_TITLE_RE.match(nt)
                        or _LESSON_NOTES_HDR_RE.match(nt)):
                    break
                p_in = cell.paragraphs[0] if not first_used else cell.add_paragraph()
                first_used = True
                if spec.box_equations and _is_chemical_equation(nt):
                    eq_t = _normalize_chem_arrows(nt)
                    set_paragraph_rtl(p_in, False)
                    set_paragraph_alignment(p_in, "center", False)
                    p_in.paragraph_format.space_before = Pt(3)
                    p_in.paragraph_format.space_after = Pt(4)
                    # Red border around equation paragraph inside the card
                    pPr = p_in._p.get_or_add_pPr()
                    pBdr = get_or_add(pPr, "w:pBdr")
                    for edge in ("top", "left", "bottom", "right"):
                        b = OxmlElement(f"w:{edge}")
                        b.set(qn("w:val"), "single")
                        b.set(qn("w:sz"), "8")
                        b.set(qn("w:space"), "4")
                        b.set(qn("w:color"), clean_hex(spec.equation_border_hex))
                        pBdr.append(b)
                    _add_formatted_text_with_subscripts(
                        p_in, eq_t, spec.font_arabic, spec.font_latin, 11.5,
                        bold=True, color_hex="111827", is_rtl=False,
                        format_chem=spec.format_chemical_subscripts,
                        format_states=spec.format_state_subscripts,
                    )
                elif _LESSON_SUB_BADGE_RE.match(nt):
                    set_paragraph_rtl(p_in, True)
                    set_paragraph_alignment(p_in, "start", True)
                    p_in.paragraph_format.space_before = Pt(3)
                    p_in.paragraph_format.space_after = Pt(2)
                    pPr = p_in._p.get_or_add_pPr()
                    shd = get_or_add(pPr, "w:shd")
                    shd.set(qn("w:val"), "clear")
                    shd.set(qn("w:fill"), "E5E7EB")
                    r = p_in.add_run(nt)
                    set_run_fonts_and_style(r, spec.font_arabic, spec.font_latin, 10.5, bold=True, color_hex="111827", is_rtl=True)
                else:
                    bm = _BULLET_PREFIX_RE.match(nt)
                    line_txt = f"◄ {bm.group(1)}" if bm else nt
                    set_paragraph_rtl(p_in, True)
                    set_paragraph_alignment(p_in, "start", True)
                    p_in.paragraph_format.space_after = Pt(3)
                    _add_formatted_text_with_subscripts(
                        p_in, line_txt, spec.font_arabic, spec.font_latin, 11.0,
                        bold=True, color_hex="0369A1" if bm else "111827", is_rtl=True,
                        format_chem=spec.format_chemical_subscripts,
                        format_states=spec.format_state_subscripts,
                    )
                report.formatted_paragraphs += 1
                i += 1
            sp = out_doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(4)
            sp.paragraph_format.line_spacing = Pt(2)
            continue

        # 2. Term / Definition strip ("مصطلح / ...")
        m_term = _LESSON_TERM_RE.match(text)
        if m_term:
            _add_term_strip(out_doc, spec, m_term.group(1), m_term.group(2))
            report.formatted_headings += 1
            i += 1
            continue

        # 3. Side Note Box ("ملحوظة هامة / ...")
        m_note = _LESSON_SIDE_NOTE_RE.match(text)
        if m_note:
            body_lines = [m_note.group(2).strip()] if m_note.group(2).strip() else []
            i += 1
            while i < n and not isinstance(items[i], Table):
                nt = (items[i].text or "").strip()
                if not nt:
                    i += 1
                    continue
                if (_LESSON_WARNING_RE.match(nt) or _LESSON_PILL_TITLE_RE.match(nt)
                        or _LESSON_TERM_RE.match(nt) or _LESSON_NOTES_HDR_RE.match(nt)
                        or _is_chemical_equation(nt)):
                    break
                body_lines.append(nt)
                i += 1
            _add_callout_box(
                out_doc, spec, f"{m_note.group(1)} /", body_lines,
                bg_hex=spec.callout_navy_hex,
                title_color_hex=spec.accent_highlight_hex,
                body_color_hex="FFFFFF",
                with_pill_header=False,
            )
            report.formatted_headings += 1
            continue

        # 4. Warning / Takeaway Green Box ("وخلي بالك : ...")
        m_warn = _LESSON_WARNING_RE.match(text)
        if m_warn:
            if spec.show_dividers:
                _add_dashed_green_divider(out_doc)
            title_lbl = m_warn.group(1)
            rest = m_warn.group(2).strip()
            body_lines = []
            if rest and len(rest) <= 55 and not rest.endswith("."):
                title_lbl = f"{title_lbl} : {rest}"
            elif rest:
                body_lines.append(rest)
            i += 1
            while i < n and not isinstance(items[i], Table):
                nt = (items[i].text or "").strip()
                if not nt:
                    i += 1
                    continue
                if (_LESSON_PILL_TITLE_RE.match(nt) or _LESSON_TERM_RE.match(nt)
                        or _LESSON_NOTES_HDR_RE.match(nt) or _LESSON_SIDE_NOTE_RE.match(nt)
                        or _LESSON_WARNING_RE.match(nt)):
                    break
                body_lines.append(nt)
                i += 1
            _add_callout_box(
                out_doc, spec, title_lbl, body_lines,
                bg_hex=spec.callout_green_hex,
                title_color_hex=spec.accent_highlight_hex,
                body_color_hex="FFFFFF",
                with_pill_header=True,
            )
            report.formatted_headings += 1
            continue

        # 5. Centered Pill Section Title ("علاقات هامة")
        if _LESSON_PILL_TITLE_RE.match(text):
            _add_pill_banner(out_doc, spec, text, align="center", keep_with_next=True)
            report.formatted_headings += 1
            i += 1
            continue

        # 6. Chemical equation box
        if spec.box_equations and _is_chemical_equation(text):
            _add_equation_box(out_doc, spec, text)
            report.formatted_paragraphs += 1
            i += 1
            continue

        # 7. Standalone image(s)
        if blobs and not text:
            for b in blobs:
                _add_image_bytes(out_doc, b, img_max_w)
                report.formatted_images += 1
            i += 1
            continue

        # 8. Regular paragraph / bullet
        p = out_doc.add_paragraph()
        p_rtl = detect_text_direction(text, default_rtl=True)
        set_paragraph_rtl(p, p_rtl)
        set_paragraph_alignment(p, "start", p_rtl)
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.2
        bm = _BULLET_PREFIX_RE.match(text)
        out_txt = f"◄ {bm.group(1)}" if bm else text
        _add_formatted_text_with_subscripts(
            p, out_txt, spec.font_arabic, spec.font_latin,
            cfg.body.size_pt, bold=bool(bm), color_hex="0369A1" if bm else "111827", is_rtl=p_rtl,
            format_chem=spec.format_chemical_subscripts,
            format_states=spec.format_state_subscripts,
        )
        report.formatted_paragraphs += 1
        for b in blobs:
            _add_image_bytes(out_doc, b, img_max_w)
            report.formatted_images += 1
        i += 1

    report.detected_direction = "rtl"
    return out_doc


# ---------------- Solved Examples & Problems Booklet (Photo 3) ----------------

_EXAMPLE_START_RE = re.compile(
    r"^\s*(مثال|مسألة|مساله|تدريب|تطبيق)\s*([\d\u0660-\u0669]+)?\s*[:：\-\)\.]?\s*(.+?)\s*$"
)
_ANSWER_HDR_RE = re.compile(r"^\s*(الإجابة|الاجابة|الحل|طريقة\s+الحل)\s*[:：]?\s*$")
_DONT_FORGET_RE = re.compile(
    r"^\s*(أوعى\s+تنسى|اوعى\s+تنسى|لا\s+تنسى|تذكر\s+دائماً|تذكر\s+دائما)\s*[/:\-：]?\s*(.*)$"
)
_KEEP_IN_MIND_RE = re.compile(
    r"^\s*(و?خل[يى]\s+بالك|انتبه|تنبيه|ملحوظة\s+مهمة)\s*[/:\-：]?\s*(.*)$"
)
_DARK_BANNER_RE = re.compile(
    r"^\s*(ملاحظات\s+تم\s+شرحها.*|ملاحظات\s+هامة\s+جداً.*|تنبيهات\s+هامة.*|ملخص\s+القوانين.*)\s*$"
)
_SUP_EXPR_RE = re.compile(r"(\^[+\-]?\d+)")


@lru_cache(maxsize=32)
def make_solid_number_circle_png(num_text: str, bg_hex: str = "18181B", fg_hex: str = "FFFFFF", px: int = 160) -> bytes:
    """Render a crisp black circle with white number inside (e.g. ❶, ❷)."""
    img = Image.new("RGBA", (px, px), (0, 0, 0, 0))
    draw = ImageDraw.Draw(img)
    bg = _hex_to_rgba(bg_hex, 255)
    fg = _hex_to_rgba(fg_hex, 255)
    pad = 8
    draw.ellipse((pad, pad, px - pad, px - pad), fill=bg)
    font = _load_badge_font(int(px * (0.58 if len(num_text) == 1 else 0.44)))
    bbox = draw.textbbox((0, 0), num_text, font=font)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    tx = (px - tw) / 2 - bbox[0]
    ty = (px - th) / 2 - bbox[1] - px * 0.02
    draw.text((tx, ty), num_text, fill=fg, font=font)
    final = img.resize((88, 88), Image.Resampling.LANCZOS)
    buf = io.BytesIO()
    final.save(buf, format="PNG")
    return buf.getvalue()


def _set_run_superscript(run) -> None:
    rPr = run._r.get_or_add_rPr()
    va = get_or_add(rPr, "w:vertAlign")
    va.set(qn("w:val"), "superscript")


def _add_chem_and_math_text(
    paragraph,
    text: str,
    font_arabic: str,
    font_latin: str,
    size_pt: float,
    bold: bool = False,
    color_hex: str = "111827",
    is_rtl: bool = True,
    format_chem: bool = True,
    format_states: bool = True,
) -> None:
    """Support both chemical subscripts (Fe₂O₃, (aq)) and scientific exponents (10^-3 -> 10⁻³)."""
    if "^" not in text:
        _add_formatted_text_with_subscripts(
            paragraph, text, font_arabic, font_latin, size_pt,
            bold=bold, color_hex=color_hex, is_rtl=is_rtl,
            format_chem=format_chem, format_states=format_states,
        )
        return
    pos = 0
    for m in _SUP_EXPR_RE.finditer(text):
        if m.start() > pos:
            _add_formatted_text_with_subscripts(
                paragraph, text[pos:m.start()], font_arabic, font_latin, size_pt,
                bold=bold, color_hex=color_hex, is_rtl=is_rtl,
                format_chem=format_chem, format_states=format_states,
            )
        exp_val = m.group(1)[1:]  # strip '^'
        r_exp = paragraph.add_run(exp_val)
        set_run_fonts_and_style(r_exp, font_arabic, font_latin, max(8.0, size_pt - 1.0), bold=bold, color_hex=color_hex, is_rtl=False)
        _set_run_superscript(r_exp)
        pos = m.end()
    if pos < len(text):
        _add_formatted_text_with_subscripts(
            paragraph, text[pos:], font_arabic, font_latin, size_pt,
            bold=bold, color_hex=color_hex, is_rtl=is_rtl,
            format_chem=format_chem, format_states=format_states,
        )


def _set_cell_dashed_border_box(cell, color_hex: str = "DC2626", size_eighth_pt: int = 8) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcBorders"))
    if existing is not None:
        tcPr.remove(existing)
    tcBorders = OxmlElement("w:tcBorders")
    c = clean_hex(color_hex, "DC2626")
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "dashed")
        b.set(qn("w:sz"), str(size_eighth_pt))
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), c)
        tcBorders.append(b)
    tcPr.append(tcBorders)


def _is_math_step_line(text: str) -> bool:
    t = (text or "").strip()
    if not t:
        return False
    # Must contain '=' and mostly Latin/digits/math symbols
    if "=" in t:
        has_calc = any(k in t.lower() for k in ("mol", "n(", "mb", "ma", "va", "vb", "x", "×", "/", "^", "0."))
        if has_calc:
            return not detect_text_direction(t, default_rtl=False) or len(re.findall(r"[\u0600-\u06FF]", t)) <= 2
    return False


def _add_example_header_bar(
    out_doc: Document,
    spec: ExamBookletSpec,
    label: str,
    num_str: str,
    body_text: str,
) -> None:
    """Render soft-yellow example bar with dark badge ('مثال') + black circle number (❶)."""
    tbl = out_doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(tbl)
    set_table_rtl(tbl, True)
    _set_table_no_borders(tbl)
    set_row_cant_split(tbl.rows[0])

    c_badge, c_body = tbl.rows[0].cells
    _set_cell_width_pct(c_badge, 800)   # 16%
    _set_cell_width_pct(c_body, 4200)   # 84%

    set_cell_shading(c_badge, spec.question_bg_hex)
    set_cell_margins(c_badge, top_pt=3.5, bottom_pt=3.5, left_pt=4.0, right_pt=6.0)
    c_badge.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    pb = c_badge.paragraphs[0]
    set_paragraph_rtl(pb, True)
    set_paragraph_alignment(pb, "center", True)
    pb.paragraph_format.space_after = Pt(0)
    pb.paragraph_format.keep_with_next = True

    rl = pb.add_run(f" {label} ")
    set_run_fonts_and_style(rl, spec.font_arabic, spec.font_latin, 10.5, bold=True, color_hex="FFFFFF", is_rtl=True)
    # Shade just the run text dark like the pill badge in Photo 3
    rPr = rl._r.get_or_add_rPr()
    shd = get_or_add(rPr, "w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "4B1E1E")
    if num_str:
        pb.add_run(" ")
        num_disp = _to_display_digits(num_str, spec.use_arabic_indic_digits)
        circle_bytes = make_solid_number_circle_png(num_disp, bg_hex="18181B", fg_hex="FFFFFF")
        pb.add_run().add_picture(io.BytesIO(circle_bytes), width=Cm(0.55))

    set_cell_shading(c_body, spec.question_bg_hex)
    set_cell_margins(c_body, top_pt=3.5, bottom_pt=3.5, left_pt=8.0, right_pt=6.0)
    c_body.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    pt_el = c_body.paragraphs[0]
    set_paragraph_rtl(pt_el, True)
    set_paragraph_alignment(pt_el, "start", True)
    pt_el.paragraph_format.space_after = Pt(0)
    pt_el.paragraph_format.line_spacing = 1.22
    pt_el.paragraph_format.keep_with_next = True
    _add_chem_and_math_text(
        pt_el, body_text, spec.font_arabic, spec.font_latin, 11.2,
        bold=True, color_hex="111827", is_rtl=True,
        format_chem=spec.format_chemical_subscripts,
        format_states=spec.format_state_subscripts,
    )


def _add_answer_badge(out_doc: Document, spec: ExamBookletSpec, text: str = "الإجابة") -> None:
    """Centered royal-blue pill button for 'الإجابة' / 'الحل'."""
    _add_pill_banner(
        out_doc, spec, text, align="center",
        bg_hex="1D63B8", fg_hex="FFFFFF", keep_with_next=True,
    )


def _add_dashed_red_reminder_box(
    out_doc: Document,
    spec: ExamBookletSpec,
    label: str,
    lines: list[str],
) -> None:
    """Render 'أوعى تنسى / ...' soft-yellow box with dashed red border (Photo 3)."""
    tbl = out_doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(tbl)
    set_table_rtl(tbl, True)
    _set_table_no_borders(tbl)
    set_row_cant_split(tbl.rows[0])

    cell = tbl.rows[0].cells[0]
    set_cell_shading(cell, "FEF9C3")
    _set_cell_dashed_border_box(cell, "DC2626", size_eighth_pt=8)
    set_cell_margins(cell, top_pt=5.0, bottom_pt=5.0, left_pt=10.0, right_pt=10.0)

    p0 = cell.paragraphs[0]
    set_paragraph_rtl(p0, True)
    set_paragraph_alignment(p0, "start", True)
    p0.paragraph_format.space_after = Pt(2.0)
    rl = p0.add_run(f"{label} /  ")
    set_run_fonts_and_style(rl, spec.font_arabic, spec.font_latin, 11.5, bold=True, color_hex="15803D", is_rtl=True)
    if lines:
        _add_chem_and_math_text(
            p0, lines[0], spec.font_arabic, spec.font_latin, 11.0,
            bold=True, color_hex="111827", is_rtl=True,
            format_chem=spec.format_chemical_subscripts,
            format_states=spec.format_state_subscripts,
        )
        for ln in lines[1:]:
            p = cell.add_paragraph()
            set_paragraph_rtl(p, True)
            set_paragraph_alignment(p, "start", True)
            p.paragraph_format.space_after = Pt(1.5)
            _add_chem_and_math_text(
                p, ln, spec.font_arabic, spec.font_latin, 11.0,
                bold=True, color_hex="111827", is_rtl=True,
                format_chem=spec.format_chemical_subscripts,
                format_states=spec.format_state_subscripts,
            )

    sp = out_doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3)
    sp.paragraph_format.line_spacing = Pt(2)


def _add_peach_warning_strip(
    out_doc: Document,
    spec: ExamBookletSpec,
    label: str,
    text: str,
) -> None:
    """Render soft-peach 'خلي بالك / ...' warning strip (Photo 3)."""
    tbl = out_doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_width_full(tbl)
    set_table_rtl(tbl, True)
    _set_table_no_borders(tbl)
    set_row_cant_split(tbl.rows[0])

    cell = tbl.rows[0].cells[0]
    set_cell_shading(cell, spec.term_bg_hex or "FDEEE2")
    set_cell_margins(cell, top_pt=5.0, bottom_pt=5.0, left_pt=10.0, right_pt=10.0)
    p = cell.paragraphs[0]
    set_paragraph_rtl(p, True)
    set_paragraph_alignment(p, "start", True)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.25
    rl = p.add_run(f"{label} /  ")
    set_run_fonts_and_style(rl, spec.font_arabic, spec.font_latin, 11.5, bold=True, color_hex="15803D", is_rtl=True)
    _add_chem_and_math_text(
        p, text, spec.font_arabic, spec.font_latin, 11.0,
        bold=True, color_hex="111827", is_rtl=True,
        format_chem=spec.format_chemical_subscripts,
        format_states=spec.format_state_subscripts,
    )

    sp = out_doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3)
    sp.paragraph_format.line_spacing = Pt(2)


def _format_document_as_examples_booklet(
    src_doc: Document,
    cfg: FormatConfig,
    report,
) -> Document:
    """Build a solved-examples booklet Word Document matching Photo 3."""
    spec = cfg.exam_booklet
    out_doc = Document()

    sec = out_doc.sections[0]
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.page_width = Cm(min(cfg.page.width_cm, cfg.page.height_cm))
    sec.page_height = Cm(max(cfg.page.width_cm, cfg.page.height_cm))
    sec.top_margin = Cm(max(0.8, cfg.page.margin_top_cm))
    sec.bottom_margin = Cm(max(0.8, cfg.page.margin_bottom_cm))
    sec.left_margin = Cm(max(0.8, cfg.page.margin_left_cm))
    sec.right_margin = Cm(max(0.8, cfg.page.margin_right_cm))
    sec.header_distance = Cm(0.25)
    sec.footer_distance = Cm(0.25)
    set_section_bidi(sec, True)
    _set_page_frame_border(sec, spec.lesson_frame_color_hex, size_eighth_pt=32)

    usable_width_cm = max(10.0, (sec.page_width / 360000.0) - (sec.left_margin / 360000.0) - (sec.right_margin / 360000.0))
    img_max_w = min(cfg.images.max_width_cm, usable_width_cm - 0.8)

    items = list(_iter_block_items(src_doc))
    unit_title = spec.unit_title.strip()
    consumed_title_idx: Optional[int] = None
    if not unit_title:
        for idx, item in enumerate(items):
            if isinstance(item, Paragraph):
                t = item.text.strip()
                if not t:
                    continue
                if _EXAMPLE_START_RE.match(t) or _DARK_BANNER_RE.match(t):
                    break
                if len(t.split()) <= 6:
                    unit_title = t
                    consumed_title_idx = idx
                    break

    _add_lesson_header_footer(out_doc, spec, unit_title)
    set_update_fields_on_open(out_doc, True)

    examples_seen = 0
    i = 0
    n = len(items)
    while i < n:
        if i == consumed_title_idx:
            i += 1
            continue
        item = items[i]

        if isinstance(item, Table):
            _add_styled_table(out_doc, item, spec, cfg)
            report.formatted_tables += 1
            i += 1
            continue

        blobs = _extract_image_blobs_from_paragraph(item)
        text = clean_text(item.text or "", cfg.cleaner, is_rtl=True) if cfg.cleaner.enabled else (item.text or "").strip()

        if not text and not blobs:
            report.removed_empty_paragraphs += 1
            i += 1
            continue

        # 1. Example / Problem header bar ("مثال 1 ...")
        me = _EXAMPLE_START_RE.match(text)
        if me:
            if examples_seen > 0 and spec.show_dividers:
                _add_diamond_divider(out_doc, spec, usable_width_cm)
            label = me.group(1)
            num_str = me.group(2) or str(examples_seen + 1)
            body = me.group(3)
            _add_example_header_bar(out_doc, spec, label, num_str, body)
            examples_seen += 1
            report.formatted_headings += 1
            for b in blobs:
                _add_image_bytes(out_doc, b, img_max_w)
                report.formatted_images += 1
            i += 1
            continue

        # 2. Answer badge ("الإجابة" / "الحل")
        ma = _ANSWER_HDR_RE.match(text)
        if ma:
            _add_answer_badge(out_doc, spec, ma.group(1))
            report.formatted_headings += 1
            i += 1
            continue

        # 3. Full-width dark banner heading ("ملاحظات تم شرحها ...")
        if _DARK_BANNER_RE.match(text):
            if examples_seen > 0 and spec.show_dividers:
                _add_diamond_divider(out_doc, spec, usable_width_cm)
            tbl = out_doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_width_full(tbl)
            set_table_rtl(tbl, True)
            _set_table_no_borders(tbl)
            cell = tbl.rows[0].cells[0]
            set_cell_shading(cell, spec.accent_dark_hex or "18181B")
            set_cell_margins(cell, top_pt=4.0, bottom_pt=4.0, left_pt=8.0, right_pt=8.0)
            p = cell.paragraphs[0]
            set_paragraph_rtl(p, True)
            set_paragraph_alignment(p, "center", True)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(text)
            set_run_fonts_and_style(r, spec.font_arabic, spec.font_latin, 12.0, bold=True, color_hex=spec.accent_highlight_hex, is_rtl=True)
            sp = out_doc.add_paragraph()
            sp.paragraph_format.space_after = Pt(3)
            sp.paragraph_format.line_spacing = Pt(2)
            report.formatted_headings += 1
            i += 1
            continue

        # 4. Dashed-red yellow reminder box ("أوعى تنسى / ...")
        mdf = _DONT_FORGET_RE.match(text)
        if mdf:
            lines = [mdf.group(2).strip()] if mdf.group(2).strip() else []
            i += 1
            while i < n and not isinstance(items[i], Table):
                nt = (items[i].text or "").strip()
                if not nt:
                    i += 1
                    continue
                if _KEEP_IN_MIND_RE.match(nt) or _EXAMPLE_START_RE.match(nt) or _DARK_BANNER_RE.match(nt):
                    break
                lines.append(nt)
                i += 1
            _add_dashed_red_reminder_box(out_doc, spec, mdf.group(1), lines)
            report.formatted_headings += 1
            continue

        # 5. Soft-peach warning strip ("خلي بالك / ...")
        mk = _KEEP_IN_MIND_RE.match(text)
        if mk:
            _add_peach_warning_strip(out_doc, spec, mk.group(1), mk.group(2).strip())
            report.formatted_headings += 1
            i += 1
            continue

        # 6. Chemical equation (centered crimson bold, unboxed in Photo 3)
        if _is_chemical_equation(text):
            eq_t = _normalize_chem_arrows(text)
            p = out_doc.add_paragraph()
            set_paragraph_rtl(p, False)
            set_paragraph_alignment(p, "center", False)
            p.paragraph_format.space_before = Pt(3.0)
            p.paragraph_format.space_after = Pt(3.0)
            _add_chem_and_math_text(
                p, eq_t, spec.font_arabic, spec.font_latin, 12.0,
                bold=True, color_hex=spec.equation_border_hex or "991B1B",
                is_rtl=False, format_chem=spec.format_chemical_subscripts,
                format_states=spec.format_state_subscripts,
            )
            report.formatted_paragraphs += 1
            i += 1
            continue

        # 7. Math calculation step line (centered/LTR dark navy with superscripts)
        if _is_math_step_line(text):
            p = out_doc.add_paragraph()
            set_paragraph_rtl(p, False)
            set_paragraph_alignment(p, "center", False)
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(2.0)
            _add_chem_and_math_text(
                p, text, spec.font_arabic, spec.font_latin, 11.2,
                bold=True, color_hex="1E3A5F",
                is_rtl=False, format_chem=spec.format_chemical_subscripts,
                format_states=spec.format_state_subscripts,
            )
            report.formatted_paragraphs += 1
            i += 1
            continue

        # 8. Standalone image(s)
        if blobs and not text:
            for b in blobs:
                _add_image_bytes(out_doc, b, img_max_w)
                report.formatted_images += 1
            i += 1
            continue

        # 9. Conclusion / regular line (handles "◄", "∴", bold summary)
        p = out_doc.add_paragraph()
        p_rtl = detect_text_direction(text, default_rtl=True)
        set_paragraph_rtl(p, p_rtl)
        set_paragraph_alignment(p, "start", p_rtl)
        p.paragraph_format.space_before = Pt(1.5)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.line_spacing = 1.25

        bm = _BULLET_PREFIX_RE.match(text)
        out_txt = f"◄ {bm.group(1)}" if bm else text
        is_conclusion = any(kw in text for kw in ("يتضح أن", "∴", "إذن", "وبالتالي"))
        _add_chem_and_math_text(
            p, out_txt, spec.font_arabic, spec.font_latin, cfg.body.size_pt,
            bold=(is_conclusion or bool(bm)),
            color_hex="111827",
            is_rtl=p_rtl,
            format_chem=spec.format_chemical_subscripts,
            format_states=spec.format_state_subscripts,
        )
        report.formatted_paragraphs += 1
        for b in blobs:
            _add_image_bytes(out_doc, b, img_max_w)
            report.formatted_images += 1
        i += 1

    report.detected_direction = "rtl"
    return out_doc


def format_document_as_exam_booklet(
    src_doc: Document,
    cfg: FormatConfig,
    report,
) -> Document:
    """Build a newly styled Word Document in 'questions' (Photo 1), 'lesson' (Photo 2), or 'examples' (Photo 3) mode."""
    spec = cfg.exam_booklet
    if spec.style_variant == "lesson":
        return _format_document_as_lesson_booklet(src_doc, cfg, report)
    if spec.style_variant == "examples":
        return _format_document_as_examples_booklet(src_doc, cfg, report)

    out_doc = Document()

    # Configure page setup (compact margins for dense exam booklet pages)
    sec = out_doc.sections[0]
    if cfg.page.orientation == "landscape":
        sec.orientation = WD_ORIENT.LANDSCAPE
        sec.page_width = Cm(max(cfg.page.width_cm, cfg.page.height_cm))
        sec.page_height = Cm(min(cfg.page.width_cm, cfg.page.height_cm))
    else:
        sec.orientation = WD_ORIENT.PORTRAIT
        sec.page_width = Cm(min(cfg.page.width_cm, cfg.page.height_cm))
        sec.page_height = Cm(max(cfg.page.width_cm, cfg.page.height_cm))

    sec.top_margin = Cm(max(0.7, cfg.page.margin_top_cm))
    sec.bottom_margin = Cm(max(0.7, cfg.page.margin_bottom_cm))
    sec.left_margin = Cm(max(0.7, cfg.page.margin_left_cm))
    sec.right_margin = Cm(max(0.7, cfg.page.margin_right_cm))
    sec.header_distance = Cm(0.25)
    sec.footer_distance = Cm(0.25)
    set_section_bidi(sec, True)

    usable_width_cm = max(10.0, (sec.page_width / 360000.0) - (sec.left_margin / 360000.0) - (sec.right_margin / 360000.0))
    img_max_w = min(cfg.images.max_width_cm, usable_width_cm - 0.8)

    # First pass: determine unit title if not provided
    unit_title = spec.unit_title.strip()
    consumed_title_para_idx: Optional[int] = None

    items = list(_iter_block_items(src_doc))
    if not unit_title:
        for idx, item in enumerate(items):
            if isinstance(item, Paragraph):
                t = item.text.strip()
                if not t:
                    continue
                if _QUESTION_START_RE.match(t):
                    break
                st = (item.style.name if item.style else "").lower()
                if st in ("title", "heading 1", "عنوان", "عنوان 1") or (len(t.split()) <= 6 and not t.endswith((".", "؟", ":"))):
                    unit_title = t
                    consumed_title_para_idx = idx
                    break

    _add_header_footer_banners(out_doc, spec, unit_title)
    set_update_fields_on_open(out_doc, True)

    pending_choices: list[tuple[str, str]] = []
    questions_seen = 0
    in_question = False

    def flush_choices() -> None:
        nonlocal pending_choices
        if pending_choices:
            _add_choices_block(out_doc, spec, pending_choices)
            pending_choices = []

    for idx, item in enumerate(items):
        if idx == consumed_title_para_idx:
            continue

        if isinstance(item, Table):
            flush_choices()
            _add_styled_table(out_doc, item, spec, cfg)
            report.formatted_tables += 1
            continue

        # Paragraph
        blobs = _extract_image_blobs_from_paragraph(item)
        raw_text = item.text or ""
        text = clean_text(raw_text, cfg.cleaner, is_rtl=True) if cfg.cleaner.enabled else raw_text.strip()

        if not text and not blobs:
            report.removed_empty_paragraphs += 1
            continue

        # 1. Question start line?
        qm = _QUESTION_START_RE.match(text) if text else None
        if qm:
            flush_choices()
            if questions_seen > 0:
                _add_diamond_divider(out_doc, spec, usable_width_cm)
            q_num = qm.group(1)
            q_body_raw = qm.group(2)
            q_stem, src_tag = _extract_source_tag(q_body_raw)
            _add_question_bar(out_doc, spec, q_num, q_stem, source_tag=src_tag)
            questions_seen += 1
            report.formatted_headings += 1
            in_question = True
            for b in blobs:
                _add_image_bytes(out_doc, b, img_max_w)
                report.formatted_images += 1
            continue

        # 2. Inline multiple choices on one line?
        inline_ch = _parse_inline_choices(text) if text else None
        if inline_ch:
            pending_choices.extend(inline_ch)
            for b in blobs:
                flush_choices()
                _add_image_bytes(out_doc, b, img_max_w)
                report.formatted_images += 1
            continue

        # 3. Single choice line?
        single_ch = _parse_single_choice(text) if text else None
        if single_ch:
            pending_choices.append(single_ch)
            for b in blobs:
                flush_choices()
                _add_image_bytes(out_doc, b, img_max_w)
                report.formatted_images += 1
            continue

        # Flush accumulated choices before emitting a new non-choice paragraph
        flush_choices()

        # 4. Standalone image(s)
        if blobs and not text:
            for b in blobs:
                _add_image_bytes(out_doc, b, img_max_w)
                report.formatted_images += 1
            continue

        # 5. Continuation prompt inside a question (like "ما هي المواد A, B, C, D ؟" or "إذا علمت أن ...")
        is_prompt_continuation = in_question and (
            text.endswith(("؟", "?", "....", "..."))
            or any(kw in text for kw in ("الاختيار الذي يعبر", "أي الاختيارات", "أى الاختيارات", "ما هي", "ما هى", "إذا علمت أن"))
        )
        if is_prompt_continuation:
            _add_question_bar(out_doc, spec, "", text, source_tag="")
            report.formatted_paragraphs += 1
        else:
            p = out_doc.add_paragraph()
            p_rtl = detect_text_direction(text, default_rtl=True)
            set_paragraph_rtl(p, p_rtl)
            set_paragraph_alignment(p, "start", p_rtl)
            p.paragraph_format.space_before = Pt(2.0)
            p.paragraph_format.space_after = Pt(3.0)
            p.paragraph_format.line_spacing = 1.2
            _add_formatted_text_with_subscripts(
                p, text, spec.font_arabic, spec.font_latin,
                cfg.body.size_pt, bold=False, color_hex="111827", is_rtl=p_rtl,
                format_chem=spec.format_chemical_subscripts,
            )
            report.formatted_paragraphs += 1

        for b in blobs:
            _add_image_bytes(out_doc, b, img_max_w)
            report.formatted_images += 1

    flush_choices()
    if questions_seen > 0:
        _add_diamond_divider(out_doc, spec, usable_width_cm)

    report.detected_direction = "rtl"
    return out_doc
