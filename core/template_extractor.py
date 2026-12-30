"""Extract formatting rules from a reference/sample .docx template."""

from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Optional

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

from .config import (
    FormatConfig,
    HeadingSpec,
    HeaderFooterSpec,
    ImageSpec,
    PageSpec,
    TableSpec,
    TextStyleSpec,
    TocSpec,
)
from .ooxml import clean_hex, document_has_toc, paragraph_has_image
from .text_cleaner import detect_document_rtl


def _emu_to_cm(val) -> Optional[float]:
    if val is None:
        return None
    try:
        return round(float(val) / 360000.0, 2)
    except Exception:
        return None


def _pt_from_val(val) -> Optional[float]:
    if val is None:
        return None
    try:
        return round(float(val.pt), 1)
    except Exception:
        return None


def _extract_rpr_props(rPr) -> dict:
    """Extract font_arabic, font_latin, size_pt, bold, italic, color_hex from an XML w:rPr element."""
    out: dict = {}
    if rPr is None:
        return out

    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is not None:
        cs = rFonts.get(qn("w:cs"))
        latin = rFonts.get(qn("w:ascii")) or rFonts.get(qn("w:hAnsi"))
        if cs:
            out["font_arabic"] = cs
        if latin:
            out["font_latin"] = latin

    szCs = rPr.find(qn("w:szCs"))
    sz = rPr.find(qn("w:sz"))
    size_el = szCs if szCs is not None else sz
    if size_el is not None and size_el.get(qn("w:val")):
        try:
            out["size_pt"] = round(int(size_el.get(qn("w:val"))) / 2.0, 1)
        except ValueError:
            pass

    b = rPr.find(qn("w:b"))
    bCs = rPr.find(qn("w:bCs"))
    if b is not None or bCs is not None:
        el = bCs if bCs is not None else b
        val = el.get(qn("w:val"))
        out["bold"] = val not in ("0", "false", "False")

    i = rPr.find(qn("w:i"))
    iCs = rPr.find(qn("w:iCs"))
    if i is not None or iCs is not None:
        el = iCs if iCs is not None else i
        val = el.get(qn("w:val"))
        out["italic"] = val not in ("0", "false", "False")

    color = rPr.find(qn("w:color"))
    if color is not None:
        val = color.get(qn("w:val"))
        if val and val.lower() != "auto":
            out["color_hex"] = clean_hex(val)

    return out


def _extract_ppr_border_bottom(pPr) -> Optional[str]:
    if pPr is None:
        return None
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        return None
    bottom = pBdr.find(qn("w:bottom"))
    if bottom is None:
        return None
    color = bottom.get(qn("w:color"))
    if color and color.lower() != "auto":
        return clean_hex(color)
    return None


def _extract_ppr_shading(pPr) -> Optional[str]:
    if pPr is None:
        return None
    shd = pPr.find(qn("w:shd"))
    if shd is None:
        return None
    fill = shd.get(qn("w:fill"))
    if fill and fill.lower() not in ("auto", "ffffff"):
        return clean_hex(fill)
    return None


def _map_alignment(align, is_rtl: bool) -> str:
    if align == WD_ALIGN_PARAGRAPH.CENTER:
        return "center"
    if align == WD_ALIGN_PARAGRAPH.JUSTIFY:
        return "justify"
    if align == WD_ALIGN_PARAGRAPH.RIGHT:
        return "start" if is_rtl else "end"
    if align == WD_ALIGN_PARAGRAPH.LEFT:
        return "end" if is_rtl else "start"
    return "justify"


def _extract_style_spec(
    doc: Document,
    style_names: tuple[str, ...],
    fallback: TextStyleSpec,
    is_rtl: bool,
    sample_paragraphs: list = None,
) -> TextStyleSpec:
    spec = TextStyleSpec(**fallback.__dict__)

    # 1. Read from style XML definition
    for name in style_names:
        try:
            st = doc.styles[name]
        except KeyError:
            continue
        rPr = st.element.find(qn("w:rPr"))
        props = _extract_rpr_props(rPr)
        for k, v in props.items():
            setattr(spec, k, v)
        pPr = st.element.find(qn("w:pPr"))
        bdr = _extract_ppr_border_bottom(pPr)
        if bdr:
            spec.bottom_border_hex = bdr
        shd = _extract_ppr_shading(pPr)
        if shd:
            spec.shading_hex = shd
        pf = st.paragraph_format
        if pf.alignment is not None:
            spec.alignment = _map_alignment(pf.alignment, is_rtl)
        if isinstance(pf.line_spacing, (int, float)) and 0.8 <= pf.line_spacing <= 3.0:
            spec.line_spacing = round(float(pf.line_spacing), 2)
        if pf.space_before is not None:
            sb = _pt_from_val(pf.space_before)
            if sb is not None:
                spec.space_before_pt = sb
        if pf.space_after is not None:
            sa = _pt_from_val(pf.space_after)
            if sa is not None:
                spec.space_after_pt = sa
        if pf.first_line_indent is not None:
            fi = _emu_to_cm(pf.first_line_indent)
            if fi is not None and fi >= 0:
                spec.first_line_indent_cm = fi
        break

    # 2. Override with dominant direct formatting found in actual paragraphs of this role
    if sample_paragraphs:
        ar_fonts = Counter()
        en_fonts = Counter()
        sizes = Counter()
        colors = Counter()
        bolds = Counter()
        italics = Counter()
        aligns = Counter()
        line_spacings = Counter()
        space_befores = Counter()
        space_afters = Counter()
        borders = Counter()
        shadings = Counter()

        for p in sample_paragraphs:
            if p.alignment is not None:
                aligns[_map_alignment(p.alignment, is_rtl)] += 1
            pf = p.paragraph_format
            if isinstance(pf.line_spacing, (int, float)) and 0.8 <= pf.line_spacing <= 3.0:
                line_spacings[round(float(pf.line_spacing), 2)] += 1
            if pf.space_before is not None:
                sb = _pt_from_val(pf.space_before)
                if sb is not None:
                    space_befores[sb] += 1
            if pf.space_after is not None:
                sa = _pt_from_val(pf.space_after)
                if sa is not None:
                    space_afters[sa] += 1
            pPr = p._p.find(qn("w:pPr"))
            bdr = _extract_ppr_border_bottom(pPr)
            if bdr:
                borders[bdr] += 1
            shd = _extract_ppr_shading(pPr)
            if shd:
                shadings[shd] += 1

            for r in p.runs:
                if not r.text or not r.text.strip():
                    continue
                weight = max(1, len(r.text.strip()))
                rPr = r._r.find(qn("w:rPr"))
                props = _extract_rpr_props(rPr)
                if "font_arabic" in props:
                    ar_fonts[props["font_arabic"]] += weight
                if "font_latin" in props:
                    en_fonts[props["font_latin"]] += weight
                if "size_pt" in props:
                    sizes[props["size_pt"]] += weight
                if "color_hex" in props:
                    colors[props["color_hex"]] += weight
                if "bold" in props:
                    bolds[props["bold"]] += weight
                if "italic" in props:
                    italics[props["italic"]] += weight

        if ar_fonts:
            spec.font_arabic = ar_fonts.most_common(1)[0][0]
        if en_fonts:
            spec.font_latin = en_fonts.most_common(1)[0][0]
        if sizes:
            spec.size_pt = sizes.most_common(1)[0][0]
        if colors:
            spec.color_hex = colors.most_common(1)[0][0]
        if bolds:
            spec.bold = bolds.most_common(1)[0][0]
        if italics:
            spec.italic = italics.most_common(1)[0][0]
        if aligns:
            spec.alignment = aligns.most_common(1)[0][0]
        if line_spacings:
            spec.line_spacing = line_spacings.most_common(1)[0][0]
        if space_befores:
            spec.space_before_pt = space_befores.most_common(1)[0][0]
        if space_afters:
            spec.space_after_pt = space_afters.most_common(1)[0][0]
        if borders:
            spec.bottom_border_hex = borders.most_common(1)[0][0]
        if shadings:
            spec.shading_hex = shadings.most_common(1)[0][0]

    return spec


def _extract_table_spec(doc: Document, fallback: TableSpec, body_font_ar: str, body_font_en: str) -> TableSpec:
    spec = TableSpec(**fallback.__dict__)
    spec.font_arabic = body_font_ar
    spec.font_latin = body_font_en

    if not doc.tables:
        return spec

    tbl = doc.tables[0]
    tblPr = tbl._tbl.tblPr
    spec.apply_direction = True

    # Borders
    tblBorders = tblPr.find(qn("w:tblBorders"))
    if tblBorders is not None:
        for edge in ("top", "insideH", "bottom", "left", "right"):
            b = tblBorders.find(qn(f"w:{edge}"))
            if b is not None:
                c = b.get(qn("w:color"))
                if c and c.lower() != "auto":
                    spec.border_color_hex = clean_hex(c)
                sz = b.get(qn("w:sz"))
                if sz and sz.isdigit():
                    spec.border_size_eighth_pt = max(2, min(24, int(sz)))
                break

    # Header row shading & text
    if tbl.rows:
        hdr_row = tbl.rows[0]
        for cell in hdr_row.cells:
            tcPr = cell._tc.find(qn("w:tcPr"))
            if tcPr is not None:
                shd = tcPr.find(qn("w:shd"))
                if shd is not None:
                    fill = shd.get(qn("w:fill"))
                    if fill and fill.lower() not in ("auto", "clear"):
                        spec.header_bg_hex = clean_hex(fill)
                        break
        for cell in hdr_row.cells:
            for p in cell.paragraphs:
                for r in p.runs:
                    if r.text and r.text.strip():
                        props = _extract_rpr_props(r._r.find(qn("w:rPr")))
                        if "color_hex" in props:
                            spec.header_text_hex = props["color_hex"]
                        if "bold" in props:
                            spec.header_bold = props["bold"]
                        if "font_arabic" in props:
                            spec.font_arabic = props["font_arabic"]
                        if "font_latin" in props:
                            spec.font_latin = props["font_latin"]
                        if "size_pt" in props:
                            spec.size_pt = props["size_pt"]
                        break
                else:
                    continue
                break
            else:
                continue
            break

    # Zebra row shading (inspect row 2 / index 2 if available, else row 1)
    if len(tbl.rows) >= 3:
        r2_fill = _cell_fill(tbl.rows[2].cells[0]) if tbl.rows[2].cells else None
        r1_fill = _cell_fill(tbl.rows[1].cells[0]) if tbl.rows[1].cells else None
        if r2_fill and r2_fill != r1_fill and r2_fill.lower() != "ffffff":
            spec.use_zebra_striping = True
            spec.zebra_bg_hex = r2_fill
        elif r1_fill and r1_fill != r2_fill and r1_fill.lower() != "ffffff":
            spec.use_zebra_striping = True
            spec.zebra_bg_hex = r1_fill
        else:
            spec.use_zebra_striping = False

    return spec


def _cell_fill(cell) -> Optional[str]:
    tcPr = cell._tc.find(qn("w:tcPr"))
    if tcPr is None:
        return None
    shd = tcPr.find(qn("w:shd"))
    if shd is None:
        return None
    fill = shd.get(qn("w:fill"))
    if fill and fill.lower() not in ("auto", "clear"):
        return clean_hex(fill)
    return None


def _extract_header_footer_spec(
    doc: Document,
    body_font_ar: str,
    body_font_en: str,
    is_rtl: bool,
) -> HeaderFooterSpec:
    spec = HeaderFooterSpec(
        enabled=True,
        font_arabic=body_font_ar,
        font_latin=body_font_en,
        copy_from_template=True,
    )
    if not doc.sections:
        return spec

    sec = doc.sections[0]
    spec.different_first_page = bool(sec.different_first_page_header_footer)

    hdr_text = "\n".join(p.text.strip() for p in sec.header.paragraphs if p.text.strip())
    ftr_text = "\n".join(p.text.strip() for p in sec.footer.paragraphs if p.text.strip())
    hdr_has_img = any(paragraph_has_image(p) for p in sec.header.paragraphs)
    ftr_has_img = any(paragraph_has_image(p) for p in sec.footer.paragraphs)

    spec.header_text = hdr_text
    spec.footer_text = ftr_text

    # Detect PAGE / NUMPAGES fields in footer
    ftr_xml = sec.footer._element.xml
    has_page = "PAGE" in ftr_xml.upper()
    has_numpages = "NUMPAGES" in ftr_xml.upper()
    spec.show_page_numbers = has_page
    if has_page and has_numpages:
        spec.page_number_format = "x_of_y"
    elif has_page:
        spec.page_number_format = "x_only"

    # Detect header/footer font size & color
    for hf in (sec.header, sec.footer):
        for p in hf.paragraphs:
            for r in p.runs:
                if r.text and r.text.strip():
                    props = _extract_rpr_props(r._r.find(qn("w:rPr")))
                    if "size_pt" in props:
                        spec.size_pt = props["size_pt"]
                    if "color_hex" in props:
                        spec.color_hex = props["color_hex"]
                    if "font_arabic" in props:
                        spec.font_arabic = props["font_arabic"]
                    if "font_latin" in props:
                        spec.font_latin = props["font_latin"]
                    break
            else:
                continue
            break

    spec.enabled = bool(hdr_text or ftr_text or has_page or hdr_has_img or ftr_has_img)
    return spec


def extract_config_from_template(template_path: str | Path) -> FormatConfig:
    """Inspect a sample/reference .docx and build a matching FormatConfig."""
    path = Path(template_path).resolve()
    doc = Document(str(path))

    # Detect overall language direction
    all_texts = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
    is_rtl = detect_document_rtl(all_texts)

    # Check explicit section bidi in template
    if doc.sections:
        sect_bidi = doc.sections[0]._sectPr.find(qn("w:bidi"))
        if sect_bidi is not None:
            val = sect_bidi.get(qn("w:val"))
            is_rtl = val not in ("0", "false", "False")

    # Page layout
    page = PageSpec()
    if doc.sections:
        sec = doc.sections[0]
        page.width_cm = _emu_to_cm(sec.page_width) or 21.0
        page.height_cm = _emu_to_cm(sec.page_height) or 29.7
        page.orientation = "landscape" if sec.orientation == WD_ORIENT.LANDSCAPE else "portrait"
        page.margin_top_cm = _emu_to_cm(sec.top_margin) or 2.0
        page.margin_bottom_cm = _emu_to_cm(sec.bottom_margin) or 2.0
        page.margin_left_cm = _emu_to_cm(sec.left_margin) or 2.2
        page.margin_right_cm = _emu_to_cm(sec.right_margin) or 2.2
        page.header_distance_cm = _emu_to_cm(sec.header_distance) or 1.1
        page.footer_distance_cm = _emu_to_cm(sec.footer_distance) or 1.1
    page.direction = "rtl" if is_rtl else "ltr"

    # Bucket sample paragraphs by style role
    body_paras, h1_paras, h2_paras, h3_paras = [], [], [], []
    for p in doc.paragraphs:
        t = (p.text or "").strip()
        if not t:
            continue
        st_name = (p.style.name if p.style else "").lower().strip()
        if st_name in ("heading 1", "title", "عنوان 1", "عنوان"):
            h1_paras.append(p)
        elif st_name in ("heading 2", "عنوان 2"):
            h2_paras.append(p)
        elif st_name in ("heading 3", "عنوان 3"):
            h3_paras.append(p)
        elif st_name in ("normal", "عادي", "body text", ""):
            body_paras.append(p)

    default_cfg = FormatConfig()
    body_spec = _extract_style_spec(
        doc,
        ("Normal", "عادي"),
        default_cfg.body,
        is_rtl,
        sample_paragraphs=body_paras,
    )
    h1_spec = _extract_style_spec(
        doc,
        ("Heading 1", "عنوان 1", "Title"),
        TextStyleSpec(
            font_arabic=body_spec.font_arabic,
            font_latin=body_spec.font_latin,
            size_pt=round(body_spec.size_pt + 6.0, 1),
            bold=True,
            color_hex=default_cfg.headings.h1.color_hex,
            alignment="start",
            line_spacing=1.2,
            space_before_pt=14.0,
            space_after_pt=6.0,
            keep_with_next=True,
        ),
        is_rtl,
        sample_paragraphs=h1_paras,
    )
    h2_spec = _extract_style_spec(
        doc,
        ("Heading 2", "عنوان 2"),
        TextStyleSpec(
            font_arabic=body_spec.font_arabic,
            font_latin=body_spec.font_latin,
            size_pt=round(body_spec.size_pt + 3.0, 1),
            bold=True,
            color_hex=default_cfg.headings.h2.color_hex,
            alignment="start",
            line_spacing=1.2,
            space_before_pt=10.0,
            space_after_pt=4.0,
            keep_with_next=True,
        ),
        is_rtl,
        sample_paragraphs=h2_paras,
    )
    h3_spec = _extract_style_spec(
        doc,
        ("Heading 3", "عنوان 3"),
        TextStyleSpec(
            font_arabic=body_spec.font_arabic,
            font_latin=body_spec.font_latin,
            size_pt=round(body_spec.size_pt + 1.0, 1),
            bold=True,
            color_hex=default_cfg.headings.h3.color_hex,
            alignment="start",
            line_spacing=1.2,
            space_before_pt=8.0,
            space_after_pt=3.0,
            keep_with_next=True,
        ),
        is_rtl,
        sample_paragraphs=h3_paras,
    )

    headings = HeadingSpec(
        enabled=True,
        detect_smart_headings=True,
        auto_number=False,  # Respect template's style without forcing unexpected numbers
        h1=h1_spec,
        h2=h2_spec,
        h3=h3_spec,
    )

    table_spec = _extract_table_spec(doc, default_cfg.tables, body_spec.font_arabic, body_spec.font_latin)
    hf_spec = _extract_header_footer_spec(doc, body_spec.font_arabic, body_spec.font_latin, is_rtl)

    has_toc = document_has_toc(doc)
    toc_spec = TocSpec(
        enabled=has_toc,
        title="فهرس المحتويات" if is_rtl else "Table of Contents",
    )

    # Calculate safe max image width inside template margins
    usable_width = max(8.0, round(page.width_cm - page.margin_left_cm - page.margin_right_cm - 0.5, 1))
    image_spec = ImageSpec(enabled=True, center_images=True, max_width_cm=usable_width)

    return FormatConfig(
        name=f"مطابق للنموذج: {path.name}",
        description=f"إعدادات مستخرجة تلقائياً من الملف النموذجي {path.name}",
        template_path=str(path),
        clone_template_theme=True,
        default_language="ar" if is_rtl else "en",
        auto_detect_direction=True,
        page=page,
        body=body_spec,
        headings=headings,
        toc=toc_spec,
        tables=table_spec,
        images=image_spec,
        header_footer=hf_spec,
    )


def summarize_config(cfg: FormatConfig) -> str:
    """Return a clean Arabic summary of the active formatting rules."""
    dir_label = {"rtl": "من اليمين لليسار (RTL)", "ltr": "من اليسار لليمين (LTR)", "auto": "تلقائي حسب لغة الفقرة"}.get(
        cfg.page.direction, cfg.page.direction
    )
    orient_label = "أفقي" if cfg.page.orientation == "landscape" else "عمودي"
    lines = [
        f"• الصفحة: {cfg.page.width_cm} × {cfg.page.height_cm} سم ({orient_label}) — الاتجاه: {dir_label}",
        f"• الهوامش: أعلى {cfg.page.margin_top_cm} / أسفل {cfg.page.margin_bottom_cm} / يمين {cfg.page.margin_right_cm} / يسار {cfg.page.margin_left_cm} سم",
        f"• خط المتن: عربي [{cfg.body.font_arabic}] | إنجليزي [{cfg.body.font_latin}] — حجم {cfg.body.size_pt}pt — لون #{cfg.body.color_hex} — تباعد {cfg.body.line_spacing}",
        f"• العناوين: H1={cfg.headings.h1.size_pt}pt (#{cfg.headings.h1.color_hex}) | H2={cfg.headings.h2.size_pt}pt (#{cfg.headings.h2.color_hex}) | H3={cfg.headings.h3.size_pt}pt (#{cfg.headings.h3.color_hex})",
        f"• الجداول: رأس #{cfg.tables.header_bg_hex} / نص #{cfg.tables.header_text_hex} / حدود #{cfg.tables.border_color_hex} / حجم {cfg.tables.size_pt}pt",
        f"• الفهرس التلقائي (TOC): {'مفعّل' if cfg.toc.enabled else 'غير مفعّل'}",
        f"• الرأس والتذييل وأرقام الصفحات: {'مفعّل' if cfg.header_footer.enabled else 'غير مفعّل'}",
    ]
    if cfg.exam_booklet.enabled:
        variant_lbl = {
            "lesson": "مذكرة شرح وكبسولات",
            "examples": "أمثلة محلولة ومسائل",
        }.get(cfg.exam_booklet.style_variant, "بنك أسئلة امتحانات")
        lines.append(
            f"• نمط المذكرة التلقائي: [{variant_lbl}] | البانر #{cfg.exam_booklet.banner_color_hex} | "
            f"المعادلات السفلية: {'مفعّل' if cfg.exam_booklet.format_chemical_subscripts else 'لا'}"
        )
    if cfg.template_path:
        lines.insert(0, f"• الملف النموذجي: {Path(cfg.template_path).name}")
    return "\n".join(lines)
