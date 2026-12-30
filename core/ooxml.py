"""Low-level OOXML helpers for RTL/LTR BiDi, fonts, tables, borders, fields, and TOC."""

from __future__ import annotations

from copy import deepcopy
from typing import Optional
import zipfile

from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH


def clean_hex(color: Optional[str], fallback: str = "000000") -> str:
    """Normalize a hex color string to uppercase 6-char RGB without '#'."""
    if not color:
        return fallback
    val = str(color).strip().lstrip("#").upper()
    if len(val) == 3:
        val = "".join(ch * 2 for ch in val)
    if len(val) != 6 or any(ch not in "0123456789ABCDEF" for ch in val):
        return fallback
    return val


def hex_to_rgb(color: str) -> RGBColor:
    c = clean_hex(color)
    return RGBColor(int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))


def get_or_add(parent, tag: str):
    el = parent.find(qn(tag))
    if el is None:
        el = OxmlElement(tag)
        parent.append(el)
    return el


def set_paragraph_rtl(paragraph, is_rtl: bool) -> None:
    """Explicitly set w:bidi on paragraph properties so LTR overrides RTL base styles."""
    pPr = paragraph._p.get_or_add_pPr()
    existing = pPr.find(qn("w:bidi"))
    if existing is None:
        existing = OxmlElement("w:bidi")
        pPr.append(existing)
    existing.set(qn("w:val"), "1" if is_rtl else "0")


def set_paragraph_alignment(paragraph, align: str, is_rtl: bool) -> None:
    """Apply logical start/end/center/justify alignment respecting RTL/LTR."""
    align_norm = (align or "start").lower()
    if align_norm == "center":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align_norm == "justify":
        # w:both renders clean justification for both Arabic and English in Word
        paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    elif align_norm == "end":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT if is_rtl else WD_ALIGN_PARAGRAPH.RIGHT
    elif align_norm == "left":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
    elif align_norm == "right":
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:  # "start"
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT


def set_run_fonts_and_style(
    run,
    font_arabic: str,
    font_latin: str,
    size_pt: Optional[float] = None,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_hex: Optional[str] = None,
    is_rtl: Optional[bool] = None,
) -> None:
    """Configure both Latin and Complex Script (Arabic) font attributes cleanly."""
    rPr = run._r.get_or_add_rPr()
    rFonts = get_or_add(rPr, "w:rFonts")
    rFonts.set(qn("w:ascii"), font_latin)
    rFonts.set(qn("w:hAnsi"), font_latin)
    rFonts.set(qn("w:eastAsia"), font_latin)
    rFonts.set(qn("w:cs"), font_arabic)
    # Remove theme font overrides so chosen fonts actually take effect
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if qn(attr) in rFonts.attrib:
            del rFonts.attrib[qn(attr)]

    if size_pt is not None:
        half_pt = str(int(round(size_pt * 2)))
        sz = get_or_add(rPr, "w:sz")
        sz.set(qn("w:val"), half_pt)
        szCs = get_or_add(rPr, "w:szCs")
        szCs.set(qn("w:val"), half_pt)

    if bold is not None:
        run.bold = bold
        bCs = rPr.find(qn("w:bCs"))
        if bold:
            if bCs is None:
                bCs = OxmlElement("w:bCs")
                rPr.append(bCs)
            if qn("w:val") in bCs.attrib:
                del bCs.attrib[qn("w:val")]
        elif bCs is not None:
            bCs.set(qn("w:val"), "0")

    if italic is not None:
        run.italic = italic
        iCs = rPr.find(qn("w:iCs"))
        if italic:
            if iCs is None:
                iCs = OxmlElement("w:iCs")
                rPr.append(iCs)
            if qn("w:val") in iCs.attrib:
                del iCs.attrib[qn("w:val")]
        elif iCs is not None:
            iCs.set(qn("w:val"), "0")

    if color_hex:
        color = get_or_add(rPr, "w:color")
        color.set(qn("w:val"), clean_hex(color_hex))
        for attr in ("w:themeColor", "w:themeTint", "w:themeShade"):
            if qn(attr) in color.attrib:
                del color.attrib[qn(attr)]

    if is_rtl is not None:
        rtl_el = rPr.find(qn("w:rtl"))
        if is_rtl:
            if rtl_el is None:
                rtl_el = OxmlElement("w:rtl")
                rPr.append(rtl_el)
            rtl_el.set(qn("w:val"), "1")
        else:
            if rtl_el is not None:
                rtl_el.set(qn("w:val"), "0")

        # Mark proofing language hints appropriately
        lang = get_or_add(rPr, "w:lang")
        lang.set(qn("w:bidi"), "ar-EG")
        if not lang.get(qn("w:val")):
            lang.set(qn("w:val"), "en-US")


def set_style_fonts_and_props(
    style,
    font_arabic: str,
    font_latin: str,
    size_pt: float,
    bold: bool = False,
    italic: bool = False,
    color_hex: str = "000000",
    line_spacing: Optional[float] = None,
    space_before_pt: Optional[float] = None,
    space_after_pt: Optional[float] = None,
    keep_with_next: Optional[bool] = None,
    is_rtl: bool = True,
) -> None:
    """Update a Word Style element so both Latin and Arabic defaults match."""
    s_el = style.element
    rPr = get_or_add(s_el, "w:rPr")
    rFonts = get_or_add(rPr, "w:rFonts")
    rFonts.set(qn("w:ascii"), font_latin)
    rFonts.set(qn("w:hAnsi"), font_latin)
    rFonts.set(qn("w:eastAsia"), font_latin)
    rFonts.set(qn("w:cs"), font_arabic)
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
        if qn(attr) in rFonts.attrib:
            del rFonts.attrib[qn(attr)]

    half_pt = str(int(round(size_pt * 2)))
    get_or_add(rPr, "w:sz").set(qn("w:val"), half_pt)
    get_or_add(rPr, "w:szCs").set(qn("w:val"), half_pt)

    color = get_or_add(rPr, "w:color")
    color.set(qn("w:val"), clean_hex(color_hex))
    for attr in ("w:themeColor", "w:themeTint", "w:themeShade"):
        if qn(attr) in color.attrib:
            del color.attrib[qn(attr)]

    for tag, flag in (("w:b", bold), ("w:bCs", bold), ("w:i", italic), ("w:iCs", italic)):
        el = rPr.find(qn(tag))
        if flag:
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            if qn("w:val") in el.attrib:
                del el.attrib[qn("w:val")]
        elif el is not None:
            rPr.remove(el)

    pPr = get_or_add(s_el, "w:pPr")
    bidi = get_or_add(pPr, "w:bidi")
    bidi.set(qn("w:val"), "1" if is_rtl else "0")

    pf = style.paragraph_format
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if space_before_pt is not None:
        pf.space_before = Pt(space_before_pt)
    if space_after_pt is not None:
        pf.space_after = Pt(space_after_pt)
    if keep_with_next is not None:
        pf.keep_with_next = keep_with_next


def set_paragraph_border(
    paragraph,
    edge: str = "bottom",
    color_hex: str = "1E3A8A",
    size_eighth_pt: int = 8,
    space_pt: int = 4,
) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = get_or_add(pPr, "w:pBdr")
    existing = pBdr.find(qn(f"w:{edge}"))
    if existing is not None:
        pBdr.remove(existing)
    b = OxmlElement(f"w:{edge}")
    b.set(qn("w:val"), "single")
    b.set(qn("w:sz"), str(size_eighth_pt))
    b.set(qn("w:space"), str(space_pt))
    b.set(qn("w:color"), clean_hex(color_hex))
    pBdr.append(b)


def clear_paragraph_borders(paragraph) -> None:
    pPr = paragraph._p.find(qn("w:pPr"))
    if pPr is None:
        return
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is not None:
        pPr.remove(pBdr)


def set_paragraph_shading(paragraph, fill_hex: Optional[str]) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    existing = pPr.find(qn("w:shd"))
    if not fill_hex:
        if existing is not None:
            pPr.remove(existing)
        return
    if existing is None:
        existing = OxmlElement("w:shd")
        pPr.append(existing)
    existing.set(qn("w:val"), "clear")
    existing.set(qn("w:color"), "auto")
    existing.set(qn("w:fill"), clean_hex(fill_hex))


def set_cell_shading(cell, fill_hex: Optional[str]) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:shd"))
    if not fill_hex:
        if existing is not None:
            tcPr.remove(existing)
        return
    if existing is None:
        existing = OxmlElement("w:shd")
        tcPr.append(existing)
    existing.set(qn("w:val"), "clear")
    existing.set(qn("w:color"), "auto")
    existing.set(qn("w:fill"), clean_hex(fill_hex))


def set_cell_margins(
    cell,
    top_pt: float = 4.0,
    bottom_pt: float = 4.0,
    left_pt: float = 6.0,
    right_pt: float = 6.0,
) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    existing = tcPr.find(qn("w:tcMar"))
    if existing is not None:
        tcPr.remove(existing)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (
        ("top", top_pt),
        ("bottom", bottom_pt),
        ("left", left_pt),
        ("right", right_pt),
    ):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:w"), str(int(round(val * 20))))  # twips
        el.set(qn("w:type"), "dxa")
        tcMar.append(el)
    tcPr.append(tcMar)


def set_table_borders(
    table,
    color_hex: str = "CBD5E1",
    size_eighth_pt: int = 6,
    header_bottom_color_hex: Optional[str] = None,
) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblBorders"))
    if existing is not None:
        tblPr.remove(existing)
    borders = OxmlElement("w:tblBorders")
    c = clean_hex(color_hex)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), str(size_eighth_pt))
        b.set(qn("w:space"), "0")
        b.set(qn("w:color"), header_bottom_color_hex if (edge == "top" and header_bottom_color_hex) else c)
        borders.append(b)
    tblPr.append(borders)


def set_table_rtl(table, is_rtl: bool) -> None:
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:bidiVisual"))
    if is_rtl:
        if existing is None:
            existing = OxmlElement("w:bidiVisual")
            tblPr.append(existing)
        existing.set(qn("w:val"), "1")
    else:
        if existing is not None:
            tblPr.remove(existing)


def set_table_width_full(table) -> None:
    """Set table width to 100% (5000 pct) so it fills the page margins cleanly."""
    tblPr = table._tbl.tblPr
    tblW = get_or_add(tblPr, "w:tblW")
    tblW.set(qn("w:w"), "5000")
    tblW.set(qn("w:type"), "pct")


def set_row_repeat_header(row, enabled: bool = True) -> None:
    trPr = row._tr.get_or_add_trPr()
    existing = trPr.find(qn("w:tblHeader"))
    if enabled:
        if existing is None:
            existing = OxmlElement("w:tblHeader")
            trPr.append(existing)
    elif existing is not None:
        trPr.remove(existing)


def set_row_cant_split(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def set_section_bidi(section, is_rtl: bool) -> None:
    sectPr = section._sectPr
    existing = sectPr.find(qn("w:bidi"))
    if is_rtl:
        if existing is None:
            existing = OxmlElement("w:bidi")
            sectPr.append(existing)
        existing.set(qn("w:val"), "1")
    else:
        if existing is not None:
            sectPr.remove(existing)


def set_update_fields_on_open(doc, enabled: bool = True) -> None:
    """Add <w:updateFields w:val='true'/> to word/settings.xml so Word updates TOC & PAGE fields."""
    settings_el = doc.settings.element
    existing = settings_el.find(qn("w:updateFields"))
    if enabled:
        if existing is None:
            existing = OxmlElement("w:updateFields")
            settings_el.append(existing)
        existing.set(qn("w:val"), "true")
    elif existing is not None:
        settings_el.remove(existing)


def append_field(
    paragraph,
    instruction: str,
    placeholder: str = "",
    font_arabic: str = "Cairo",
    font_latin: str = "Calibri",
    size_pt: float = 9.5,
    color_hex: str = "64748B",
    is_rtl: bool = True,
) -> None:
    """Insert a proper Word XML field (e.g. PAGE, NUMPAGES, TOC)."""
    r_begin = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    fld_begin.set(qn("w:dirty"), "true")
    r_begin._r.append(fld_begin)
    set_run_fonts_and_style(r_begin, font_arabic, font_latin, size_pt, color_hex=color_hex, is_rtl=is_rtl)

    r_instr = paragraph.add_run()
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    r_instr._r.append(instr)
    set_run_fonts_and_style(r_instr, font_arabic, font_latin, size_pt, color_hex=color_hex, is_rtl=is_rtl)

    r_sep = paragraph.add_run()
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)
    set_run_fonts_and_style(r_sep, font_arabic, font_latin, size_pt, color_hex=color_hex, is_rtl=is_rtl)

    r_val = paragraph.add_run(placeholder)
    set_run_fonts_and_style(r_val, font_arabic, font_latin, size_pt, color_hex=color_hex, is_rtl=is_rtl)

    r_end = paragraph.add_run()
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)
    set_run_fonts_and_style(r_end, font_arabic, font_latin, size_pt, color_hex=color_hex, is_rtl=is_rtl)


def paragraph_has_image(paragraph) -> bool:
    """Return True if the paragraph contains an inline/anchored drawing or pict."""
    xml = paragraph._p
    return (
        xml.find(".//" + qn("w:drawing")) is not None
        or xml.find(".//" + qn("w:pict")) is not None
        or xml.find(".//{urn:schemas-microsoft-com:vml}imagedata") is not None
    )


def paragraph_has_page_break(paragraph) -> bool:
    for br in paragraph._p.findall(".//" + qn("w:br")):
        if br.get(qn("w:type")) == "page":
            return True
    return False


def document_has_toc(doc) -> bool:
    for instr in doc.element.body.findall(".//" + qn("w:instrText")):
        if instr.text and "TOC" in instr.text.upper():
            return True
    return False


def copy_theme_from_template(template_path: str, target_doc) -> bool:
    """Copy word/theme/theme1.xml from a template .docx into target_doc package if present."""
    try:
        with zipfile.ZipFile(template_path, "r") as zf:
            if "word/theme/theme1.xml" not in zf.namelist():
                return False
            theme_bytes = zf.read("word/theme/theme1.xml")
        for part in target_doc.part.package.iter_parts():
            if str(part.partname).endswith("theme1.xml"):
                part._blob = theme_bytes
                return True
    except Exception:
        return False
    return False


def copy_style_xml_from_template(template_doc, target_doc, style_names: tuple[str, ...]) -> int:
    """Clone exact XML style definitions from template_doc into target_doc."""
    copied = 0
    target_styles_el = target_doc.styles.element
    for name in style_names:
        try:
            src_style = template_doc.styles[name]
        except KeyError:
            continue
        src_id = src_style.style_id
        # Remove matching target style by styleId if present
        existing = None
        for st in target_styles_el.findall(qn("w:style")):
            if st.get(qn("w:styleId")) == src_id:
                existing = st
                break
        new_el = deepcopy(src_style.element)
        if existing is not None:
            target_styles_el.replace(existing, new_el)
        else:
            target_styles_el.append(new_el)
        copied += 1
    return copied


def set_heading_outline_level(paragraph, level: int) -> None:
    """Set w:outlineLvl (0-based) so Word's Navigation Pane & TOC pick up the heading."""
    pPr = paragraph._p.get_or_add_pPr()
    existing = pPr.find(qn("w:outlineLvl"))
    if existing is None:
        existing = OxmlElement("w:outlineLvl")
        pPr.append(existing)
    existing.set(qn("w:val"), str(max(0, min(8, level - 1))))


def clear_paragraph_content(paragraph) -> None:
    """Remove all runs/children from a paragraph while keeping pPr."""
    p = paragraph._p
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)


def clone_header_footer_from_template(src_hf, dst_hf, dst_doc) -> bool:
    """Copy header or footer paragraphs and simple embedded images from template to destination."""
    if src_hf is None or dst_hf is None:
        return False
    # Clear existing destination elements
    dst_el = dst_hf._element
    for child in list(dst_el):
        dst_el.remove(child)

    # Copy children and remap image relationship IDs if any
    src_part = src_hf.part
    dst_part = dst_hf.part
    rid_map: dict[str, str] = {}

    for child in src_hf._element:
        cloned = deepcopy(child)
        # Remap any r:embed or r:id pointing to image parts
        for el in cloned.iter():
            for attr_name in (qn("r:embed"), qn("r:id")):
                old_rid = el.get(attr_name)
                if not old_rid:
                    continue
                if old_rid in rid_map:
                    el.set(attr_name, rid_map[old_rid])
                    continue
                rel = src_part.rels.get(old_rid)
                if rel is not None and not rel.is_external and "image" in rel.reltype:
                    try:
                        import io
                        from docx.opc.constants import RELATIONSHIP_TYPE as RT
                        img_bytes = rel.target_part.blob
                        image_part = dst_part.package.image_parts.get_or_add_image_part(io.BytesIO(img_bytes))
                        new_rid = dst_part.relate_to(image_part, RT.IMAGE)
                        rid_map[old_rid] = new_rid
                        el.set(attr_name, new_rid)
                    except Exception:
                        pass
        dst_el.append(cloned)
    return True
