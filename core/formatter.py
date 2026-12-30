"""Main Word auto-formatting engine."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
import sys
from typing import Callable, Optional

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from .config import FormatConfig, TextStyleSpec
from .heading_detector import (
    HeadingNumberer,
    detect_heading_level,
    is_caption_text,
    should_skip_numbering,
    strip_existing_heading_number,
)
from .ooxml import (
    append_field,
    clean_hex,
    clear_paragraph_borders,
    clear_paragraph_content,
    clone_header_footer_from_template,
    copy_style_xml_from_template,
    copy_theme_from_template,
    document_has_toc,
    paragraph_has_image,
    paragraph_has_page_break,
    set_cell_margins,
    set_cell_shading,
    set_heading_outline_level,
    set_paragraph_alignment,
    set_paragraph_border,
    set_paragraph_rtl,
    set_paragraph_shading,
    set_row_cant_split,
    set_row_repeat_header,
    set_run_fonts_and_style,
    set_section_bidi,
    set_style_fonts_and_props,
    set_table_borders,
    set_table_rtl,
    set_table_width_full,
    set_update_fields_on_open,
)
from .text_cleaner import clean_text, detect_document_rtl, detect_text_direction


@dataclass
class FormattingReport:
    """Summary of what the formatter changed in a single document."""

    input_path: str
    output_path: str = ""
    success: bool = True
    error: str = ""
    removed_empty_paragraphs: int = 0
    cleaned_paragraphs: int = 0
    formatted_headings: int = 0
    formatted_paragraphs: int = 0
    formatted_tables: int = 0
    formatted_images: int = 0
    formatted_captions: int = 0
    added_toc: bool = False
    detected_direction: str = "rtl"
    template_used: str = ""
    warnings: list[str] = field(default_factory=list)


def _apply_page_setup(doc: Document, cfg: FormatConfig, doc_is_rtl: bool) -> None:
    for sec in doc.sections:
        if cfg.page.orientation == "landscape":
            sec.orientation = WD_ORIENT.LANDSCAPE
            sec.page_width = Cm(max(cfg.page.width_cm, cfg.page.height_cm))
            sec.page_height = Cm(min(cfg.page.width_cm, cfg.page.height_cm))
        else:
            sec.orientation = WD_ORIENT.PORTRAIT
            sec.page_width = Cm(min(cfg.page.width_cm, cfg.page.height_cm))
            sec.page_height = Cm(max(cfg.page.width_cm, cfg.page.height_cm))

        sec.top_margin = Cm(cfg.page.margin_top_cm)
        sec.bottom_margin = Cm(cfg.page.margin_bottom_cm)
        sec.left_margin = Cm(cfg.page.margin_left_cm)
        sec.right_margin = Cm(cfg.page.margin_right_cm)
        sec.header_distance = Cm(cfg.page.header_distance_cm)
        sec.footer_distance = Cm(cfg.page.footer_distance_cm)
        sec.different_first_page_header_footer = cfg.header_footer.different_first_page
        set_section_bidi(sec, doc_is_rtl)


def _apply_document_styles(doc: Document, cfg: FormatConfig, doc_is_rtl: bool) -> None:
    role_map = [
        ("Normal", cfg.body),
        ("Heading 1", cfg.headings.h1),
        ("Heading 2", cfg.headings.h2),
        ("Heading 3", cfg.headings.h3),
    ]
    for style_name, spec in role_map:
        try:
            style = doc.styles[style_name]
        except KeyError:
            continue
        set_style_fonts_and_props(
            style,
            font_arabic=spec.font_arabic,
            font_latin=spec.font_latin,
            size_pt=spec.size_pt,
            bold=spec.bold,
            italic=spec.italic,
            color_hex=spec.color_hex,
            line_spacing=spec.line_spacing,
            space_before_pt=spec.space_before_pt,
            space_after_pt=spec.space_after_pt,
            keep_with_next=spec.keep_with_next,
            is_rtl=doc_is_rtl,
        )


def _remove_paragraph(paragraph) -> None:
    p = paragraph._element
    parent = p.getparent()
    if parent is not None:
        parent.remove(p)


def _paragraph_has_complex_xml(paragraph) -> bool:
    """Detect fields, hyperlinks, or inline objects whose run structure shouldn't be flattened."""
    el = paragraph._p
    return (
        paragraph_has_image(paragraph)
        or paragraph_has_page_break(paragraph)
        or el.find(".//" + qn("w:fldChar")) is not None
        or el.find(".//" + qn("w:hyperlink")) is not None
        or el.find(".//" + qn("w:bookmarkStart")) is not None
        or el.find(".//{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath") is not None
    )


def _apply_text_style_to_paragraph(
    paragraph,
    spec: TextStyleSpec,
    is_rtl: bool,
    preserve_inline_bi: bool = True,
    force_bold: Optional[bool] = None,
    force_italic: Optional[bool] = None,
) -> None:
    pf = paragraph.paragraph_format
    pf.line_spacing = spec.line_spacing
    pf.space_before = Pt(spec.space_before_pt)
    pf.space_after = Pt(spec.space_after_pt)
    pf.keep_with_next = spec.keep_with_next
    pf.first_line_indent = Cm(spec.first_line_indent_cm) if spec.first_line_indent_cm > 0 else Cm(0)

    set_paragraph_rtl(paragraph, is_rtl)
    set_paragraph_alignment(paragraph, spec.alignment, is_rtl)

    if spec.bottom_border_hex:
        set_paragraph_border(paragraph, "bottom", spec.bottom_border_hex, size_eighth_pt=10, space_pt=4)
    else:
        clear_paragraph_borders(paragraph)

    set_paragraph_shading(paragraph, spec.shading_hex)

    for r in paragraph.runs:
        if force_bold is not None:
            run_bold = force_bold
        elif preserve_inline_bi and r.bold is not None:
            run_bold = bool(r.bold)
        else:
            run_bold = spec.bold

        if force_italic is not None:
            run_italic = force_italic
        elif preserve_inline_bi and r.italic is not None:
            run_italic = bool(r.italic)
        else:
            run_italic = spec.italic

        set_run_fonts_and_style(
            r,
            font_arabic=spec.font_arabic,
            font_latin=spec.font_latin,
            size_pt=spec.size_pt,
            bold=run_bold,
            italic=run_italic,
            color_hex=spec.color_hex,
            is_rtl=is_rtl,
        )


def _clean_paragraph_runs(paragraph, cfg: FormatConfig, is_rtl: bool) -> bool:
    """Clean text inside a paragraph while preserving inline bold/italic runs when safe."""
    if not cfg.cleaner.enabled:
        return False
    original_full = paragraph.text
    if not original_full:
        return False

    changed = False
    if _paragraph_has_complex_xml(paragraph):
        # Clean individual text nodes gently without destroying fields/hyperlinks/drawings
        for r in paragraph.runs:
            if not r.text:
                continue
            new_t = clean_text(r.text, cfg.cleaner, is_rtl=is_rtl)
            if r.text.startswith(" ") and not new_t.startswith(" "):
                new_t = " " + new_t
            if r.text.endswith(" ") and not new_t.endswith(" "):
                new_t = new_t + " "
            if new_t != r.text:
                r.text = new_t
                changed = True
        return changed

    runs = paragraph.runs
    if not runs:
        return False

    # Preserve run formatting only if multiple runs have mixed bold/italic
    distinct_bi = {(bool(r.bold), bool(r.italic)) for r in runs if r.text and r.text.strip()}
    if len(distinct_bi) <= 1 or not cfg.preserve_inline_bold_italic:
        cleaned = clean_text(original_full, cfg.cleaner, is_rtl=is_rtl)
        if cleaned != original_full:
            base_bold = runs[0].bold if cfg.preserve_inline_bold_italic else None
            base_italic = runs[0].italic if cfg.preserve_inline_bold_italic else None
            clear_paragraph_content(paragraph)
            new_run = paragraph.add_run(cleaned)
            if base_bold is not None:
                new_run.bold = base_bold
            if base_italic is not None:
                new_run.italic = base_italic
            changed = True
    else:
        for idx, r in enumerate(runs):
            if not r.text:
                continue
            t = r.text
            if cfg.cleaner.remove_zero_width_chars:
                t = clean_text(t, cfg.cleaner, is_rtl=is_rtl)
            # Re-add boundary space between adjacent styled runs if originally present
            if idx > 0 and r.text.startswith(" ") and not t.startswith(" "):
                t = " " + t
            if idx < len(runs) - 1 and r.text.endswith(" ") and not t.endswith(" "):
                t = t + " "
            if t != r.text:
                r.text = t
                changed = True
    return changed


def _constrain_and_align_images(doc: Document, cfg: FormatConfig, doc_is_rtl: bool) -> int:
    """Center inline images and scale oversized ones to fit within page margins."""
    if not cfg.images.enabled:
        return 0

    count = 0
    usable_width_cm = max(
        6.0,
        cfg.page.width_cm - cfg.page.margin_left_cm - cfg.page.margin_right_cm - 0.2,
    )
    max_w_cm = min(cfg.images.max_width_cm, usable_width_cm)
    max_w_emu = int(round(max_w_cm * 360000))

    # Scale inline shapes stored in document.inline_shapes
    if cfg.images.constrain_width:
        for shape in doc.inline_shapes:
            try:
                if shape.width and shape.width > max_w_emu:
                    ratio = max_w_emu / float(shape.width)
                    shape.width = max_w_emu
                    if shape.height:
                        shape.height = int(round(float(shape.height) * ratio))
            except Exception:
                continue

    # Align image paragraphs and optionally add captions
    paragraphs = list(doc.paragraphs)
    img_idx = 0
    for i, p in enumerate(paragraphs):
        if not paragraph_has_image(p):
            continue
        count += 1
        img_idx += 1
        if cfg.images.center_images:
            set_paragraph_alignment(p, "center", doc_is_rtl)
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(4)
            p.paragraph_format.keep_with_next = True

        # Check if next paragraph is already a caption
        next_p = paragraphs[i + 1] if i + 1 < len(paragraphs) else None
        has_caption = next_p is not None and is_caption_text(next_p.text)

        if cfg.images.add_missing_captions and not has_caption:
            prefix = cfg.images.caption_prefix_ar if doc_is_rtl else cfg.images.caption_prefix_en
            cap_text = f"{prefix} ({img_idx})" if doc_is_rtl else f"{prefix} {img_idx}"
            cap_p = _insert_paragraph_after(p, cap_text)
            _style_caption_paragraph(cap_p, cfg, doc_is_rtl)

    return count


def _insert_paragraph_after(paragraph, text: str = ""):
    new_p = OxmlElement("w:p")
    paragraph._p.addnext(new_p)
    from docx.text.paragraph import Paragraph
    p_obj = Paragraph(new_p, paragraph._parent)
    if text:
        p_obj.add_run(text)
    return p_obj


def _insert_paragraph_before(paragraph, text: str = ""):
    p_obj = paragraph.insert_paragraph_before(text)
    return p_obj


def _style_caption_paragraph(paragraph, cfg: FormatConfig, is_rtl: bool) -> None:
    spec = TextStyleSpec(
        font_arabic=cfg.body.font_arabic,
        font_latin=cfg.body.font_latin,
        size_pt=cfg.images.caption_size_pt,
        bold=False,
        italic=cfg.images.caption_italic,
        color_hex=cfg.images.caption_color_hex,
        alignment="center",
        line_spacing=1.15,
        space_before_pt=2.0,
        space_after_pt=10.0,
        keep_with_next=False,
    )
    _apply_text_style_to_paragraph(
        paragraph,
        spec,
        is_rtl=is_rtl,
        preserve_inline_bi=True,
        force_italic=cfg.images.caption_italic,
    )


def _format_tables(doc: Document, cfg: FormatConfig, doc_is_rtl: bool) -> int:
    if not cfg.tables.enabled or not doc.tables:
        return 0

    tcfg = cfg.tables
    count = 0
    for table in doc.tables:
        count += 1
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = True

        if tcfg.autofit_to_window:
            set_table_width_full(table)

        set_table_borders(
            table,
            color_hex=tcfg.border_color_hex,
            size_eighth_pt=tcfg.border_size_eighth_pt,
            header_bottom_color_hex=tcfg.header_bg_hex,
        )

        # Detect table direction from its own text if auto
        table_text = " ".join(c.text for r in table.rows[:4] for c in r.cells)
        table_is_rtl = (
            detect_text_direction(table_text, default_rtl=doc_is_rtl)
            if cfg.auto_detect_direction
            else doc_is_rtl
        )
        if tcfg.apply_direction:
            set_table_rtl(table, table_is_rtl)

        for r_idx, row in enumerate(table.rows):
            set_row_cant_split(row)
            is_header = r_idx == 0
            if is_header and tcfg.repeat_header_row:
                set_row_repeat_header(row, True)

            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
                set_cell_margins(
                    cell,
                    top_pt=tcfg.cell_padding_top_pt,
                    bottom_pt=tcfg.cell_padding_bottom_pt,
                    left_pt=tcfg.cell_padding_left_pt,
                    right_pt=tcfg.cell_padding_right_pt,
                )

                if is_header:
                    set_cell_shading(cell, tcfg.header_bg_hex)
                elif tcfg.use_zebra_striping and r_idx % 2 == 0:
                    set_cell_shading(cell, tcfg.zebra_bg_hex)
                else:
                    set_cell_shading(cell, None)

                for p in cell.paragraphs:
                    if cfg.cleaner.enabled and p.text:
                        _clean_paragraph_runs(p, cfg, table_is_rtl)
                    cell_rtl = (
                        detect_text_direction(p.text, default_rtl=table_is_rtl)
                        if cfg.auto_detect_direction and p.text.strip()
                        else table_is_rtl
                    )
                    pf = p.paragraph_format
                    pf.space_before = Pt(1.5)
                    pf.space_after = Pt(1.5)
                    pf.line_spacing = 1.15
                    set_paragraph_rtl(p, cell_rtl)
                    set_paragraph_alignment(p, tcfg.alignment, cell_rtl)

                    for r in p.runs:
                        set_run_fonts_and_style(
                            r,
                            font_arabic=tcfg.font_arabic,
                            font_latin=tcfg.font_latin,
                            size_pt=tcfg.size_pt,
                            bold=tcfg.header_bold if is_header else bool(r.bold),
                            color_hex=tcfg.header_text_hex if is_header else cfg.body.color_hex,
                            is_rtl=cell_rtl,
                        )

    return count


def _insert_toc(
    doc: Document,
    cfg: FormatConfig,
    headings_found: list[tuple[int, str]],
    doc_is_rtl: bool,
) -> bool:
    """Insert an automatic Word TOC field at the start of the document (after optional title)."""
    if not cfg.toc.enabled:
        return False
    if document_has_toc(doc):
        if cfg.toc.update_fields_on_open:
            set_update_fields_on_open(doc, True)
        return False
    if not doc.paragraphs:
        return False

    # Place TOC after the first paragraph if it looks like a standalone cover title, else at very top
    anchor = doc.paragraphs[0]
    first_style = (anchor.style.name if anchor.style else "").lower()
    place_after_first = first_style in ("title", "عنوان")

    if place_after_first:
        title_p = _insert_paragraph_after(anchor, "")
    else:
        title_p = _insert_paragraph_before(anchor, "")

    toc_title = cfg.toc.title if doc_is_rtl else cfg.toc.title_en
    r_title = title_p.add_run(toc_title)
    set_run_fonts_and_style(
        r_title,
        font_arabic=cfg.headings.h1.font_arabic,
        font_latin=cfg.headings.h1.font_latin,
        size_pt=cfg.headings.h1.size_pt,
        bold=True,
        color_hex=cfg.headings.h1.color_hex,
        is_rtl=doc_is_rtl,
    )
    set_paragraph_rtl(title_p, doc_is_rtl)
    set_paragraph_alignment(title_p, "center", doc_is_rtl)
    title_p.paragraph_format.space_before = Pt(6)
    title_p.paragraph_format.space_after = Pt(10)
    if cfg.headings.h1.bottom_border_hex:
        set_paragraph_border(title_p, "bottom", cfg.headings.h1.bottom_border_hex, size_eighth_pt=10, space_pt=4)

    toc_p = _insert_paragraph_after(title_p, "")
    set_paragraph_rtl(toc_p, doc_is_rtl)
    set_paragraph_alignment(toc_p, "start", doc_is_rtl)
    toc_p.paragraph_format.line_spacing = 1.4
    toc_p.paragraph_format.space_after = Pt(8)

    # Build cached preview text so viewers show headings immediately before Word refreshes page numbers
    if cfg.toc.include_placeholder_entries and headings_found:
        preview_lines = []
        for lvl, text in headings_found:
            if lvl <= cfg.toc.max_level:
                indent = "    " * (lvl - 1)
                preview_lines.append(f"{indent}• {text}")
        placeholder = "\n".join(preview_lines) if preview_lines else (
            "اضغط كليك يمين واختر Update Field لتحديث الفهرس" if doc_is_rtl else "Right-click and choose Update Field to refresh"
        )
    else:
        placeholder = (
            "اضغط كليك يمين واختر Update Field لتحديث الفهرس" if doc_is_rtl else "Right-click and choose Update Field to refresh"
        )

    append_field(
        toc_p,
        instruction=f'TOC \\o "1-{cfg.toc.max_level}" \\h \\z \\u',
        placeholder=placeholder,
        font_arabic=cfg.body.font_arabic,
        font_latin=cfg.body.font_latin,
        size_pt=max(10.0, cfg.body.size_pt - 0.5),
        color_hex=cfg.body.color_hex,
        is_rtl=doc_is_rtl,
    )

    # Hint note for Word users
    hint_p = _insert_paragraph_after(toc_p, "")
    hint_text = (
        "ملاحظة: عند فتح الملف في Microsoft Word اضغط (نعم) أو F9 لتحديث أرقام الصفحات تلقائياً."
        if doc_is_rtl
        else "Note: Press Yes or F9 in Microsoft Word to update page numbers automatically."
    )
    r_hint = hint_p.add_run(hint_text)
    set_run_fonts_and_style(
        r_hint,
        font_arabic=cfg.body.font_arabic,
        font_latin=cfg.body.font_latin,
        size_pt=8.5,
        italic=True,
        color_hex="64748B",
        is_rtl=doc_is_rtl,
    )
    set_paragraph_rtl(hint_p, doc_is_rtl)
    set_paragraph_alignment(hint_p, "center", doc_is_rtl)
    hint_p.paragraph_format.space_after = Pt(6)

    if cfg.toc.insert_page_break_after:
        brk_p = _insert_paragraph_after(hint_p, "")
        r_brk = brk_p.add_run()
        br = OxmlElement("w:br")
        br.set(qn("w:type"), "page")
        r_brk._r.append(br)

    if cfg.toc.update_fields_on_open:
        set_update_fields_on_open(doc, True)
    return True


def _resolve_placeholders(text: str, input_path: Path, doc_title: str) -> str:
    if not text:
        return ""
    return (
        text.replace("{title}", doc_title or input_path.stem)
        .replace("{filename}", input_path.stem)
        .replace("{date}", datetime.now().strftime("%Y-%m-%d"))
    )


def _apply_header_footer(
    doc: Document,
    cfg: FormatConfig,
    input_path: Path,
    doc_title: str,
    doc_is_rtl: bool,
    template_doc: Optional[Document] = None,
) -> None:
    hf = cfg.header_footer
    if not hf.enabled:
        return

    # If cloning header/footer directly from template sample
    if template_doc is not None and hf.copy_from_template and template_doc.sections:
        src_sec = template_doc.sections[0]
        src_has_hdr = any(p.text.strip() or paragraph_has_image(p) for p in src_sec.header.paragraphs)
        src_has_ftr = any(p.text.strip() or paragraph_has_image(p) for p in src_sec.footer.paragraphs) or (
            "PAGE" in src_sec.footer._element.xml.upper()
        )
        for sec in doc.sections:
            sec.header.is_linked_to_previous = False
            sec.footer.is_linked_to_previous = False
            if src_has_hdr:
                clone_header_footer_from_template(src_sec.header, sec.header, doc)
            if src_has_ftr:
                clone_header_footer_from_template(src_sec.footer, sec.footer, doc)
        return

    header_resolved = _resolve_placeholders(hf.header_text, input_path, doc_title)
    footer_resolved = _resolve_placeholders(hf.footer_text, input_path, doc_title)

    for sec in doc.sections:
        sec.header.is_linked_to_previous = False
        sec.footer.is_linked_to_previous = False

        # Header
        hp = sec.header.paragraphs[0]
        clear_paragraph_content(hp)
        if header_resolved:
            r = hp.add_run(header_resolved)
            set_run_fonts_and_style(
                r,
                font_arabic=hf.font_arabic,
                font_latin=hf.font_latin,
                size_pt=hf.size_pt,
                color_hex=hf.color_hex,
                is_rtl=doc_is_rtl,
            )
            set_paragraph_rtl(hp, doc_is_rtl)
            set_paragraph_alignment(hp, "start", doc_is_rtl)
            if hf.header_border_bottom:
                set_paragraph_border(hp, "bottom", hf.border_color_hex, size_eighth_pt=4, space_pt=3)
            else:
                clear_paragraph_borders(hp)
        else:
            clear_paragraph_borders(hp)

        # Footer
        fp = sec.footer.paragraphs[0]
        clear_paragraph_content(fp)
        set_paragraph_rtl(fp, doc_is_rtl)
        set_paragraph_alignment(fp, hf.page_number_position, doc_is_rtl)

        if hf.footer_border_top and (footer_resolved or hf.show_page_numbers):
            set_paragraph_border(fp, "top", hf.border_color_hex, size_eighth_pt=4, space_pt=3)
        else:
            clear_paragraph_borders(fp)

        if footer_resolved:
            rf = fp.add_run(footer_resolved + ("  |  " if hf.show_page_numbers else ""))
            set_run_fonts_and_style(
                rf,
                font_arabic=hf.font_arabic,
                font_latin=hf.font_latin,
                size_pt=hf.size_pt,
                color_hex=hf.color_hex,
                is_rtl=doc_is_rtl,
            )

        if hf.show_page_numbers:
            if hf.page_number_format == "x_of_y":
                prefix = "صفحة " if doc_is_rtl else "Page "
                sep = " من " if doc_is_rtl else " of "
                r_pre = fp.add_run(prefix)
                set_run_fonts_and_style(r_pre, hf.font_arabic, hf.font_latin, hf.size_pt, color_hex=hf.color_hex, is_rtl=doc_is_rtl)
                append_field(fp, "PAGE", "1", hf.font_arabic, hf.font_latin, hf.size_pt, hf.color_hex, doc_is_rtl)
                r_sep = fp.add_run(sep)
                set_run_fonts_and_style(r_sep, hf.font_arabic, hf.font_latin, hf.size_pt, color_hex=hf.color_hex, is_rtl=doc_is_rtl)
                append_field(fp, "NUMPAGES", "1", hf.font_arabic, hf.font_latin, hf.size_pt, hf.color_hex, doc_is_rtl)
            else:
                append_field(fp, "PAGE", "1", hf.font_arabic, hf.font_latin, hf.size_pt, hf.color_hex, doc_is_rtl)


def _try_update_fields_with_word_com(docx_path: Path) -> bool:
    """On Windows with Microsoft Word installed, silently update TOC & page number fields."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # type: ignore
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            doc = word.Documents.Open(str(docx_path.resolve()))
            doc.Fields.Update()
            for toc in doc.TablesOfContents:
                toc.Update()
            doc.Save()
            doc.Close(False)
        finally:
            word.Quit()
        return True
    except Exception:
        return False


def format_document(
    input_path: str | Path,
    cfg: FormatConfig,
    output_path: Optional[str | Path] = None,
) -> FormattingReport:
    """Format a single .docx file according to cfg and return a detailed report."""
    in_path = Path(input_path).resolve()
    report = FormattingReport(input_path=str(in_path))

    if not in_path.exists():
        report.success = False
        report.error = f"الملف غير موجود: {in_path}"
        return report

    if in_path.suffix.lower() != ".docx":
        report.success = False
        report.error = "الأداة تدعم ملفات Word بصيغة .docx فقط."
        return report

    if output_path is not None:
        out_path = Path(output_path).resolve()
    elif cfg.overwrite_original:
        out_path = in_path
    else:
        out_path = in_path.with_name(f"{in_path.stem}{cfg.output_suffix}.docx")

    out_path.parent.mkdir(parents=True, exist_ok=True)
    report.output_path = str(out_path)

    try:
        doc = Document(str(in_path))

        # Dedicated Egyptian exam / lecture-notes booklet mode
        if cfg.exam_booklet.enabled:
            from .exam_formatter import format_document_as_exam_booklet
            out_doc = format_document_as_exam_booklet(doc, cfg, report)
            out_doc.save(str(out_path))
            if cfg.update_fields_via_word_com:
                ok = _try_update_fields_with_word_com(out_path)
                if not ok and sys.platform == "win32":
                    report.warnings.append(
                        "تعذر تحديث أرقام الصفحات تلقائياً عبر Word (يمكنك الضغط على F9 عند فتح الملف)."
                    )
            return report

        template_doc: Optional[Document] = None

        # Clone theme & styles from template .docx if provided
        if cfg.template_path and Path(cfg.template_path).exists():
            report.template_used = Path(cfg.template_path).name
            template_doc = Document(cfg.template_path)
            if cfg.clone_template_theme:
                copy_theme_from_template(cfg.template_path, doc)
                copy_style_xml_from_template(
                    template_doc,
                    doc,
                    ("Normal", "Heading 1", "Heading 2", "Heading 3", "Title"),
                )

        # Detect overall document direction
        sample_texts = [p.text for p in doc.paragraphs if p.text and p.text.strip()]
        if cfg.page.direction == "rtl":
            doc_is_rtl = True
        elif cfg.page.direction == "ltr":
            doc_is_rtl = False
        else:
            doc_is_rtl = detect_document_rtl(sample_texts, default_language=cfg.default_language)
        report.detected_direction = "rtl" if doc_is_rtl else "ltr"

        # 1. Page layout & margins
        _apply_page_setup(doc, cfg, doc_is_rtl)

        # 2. Apply base Word styles (Normal, Heading 1-3)
        _apply_document_styles(doc, cfg, doc_is_rtl)

        # 3. Clean empty paragraphs (preserving breaks & images)
        if cfg.cleaner.enabled and cfg.cleaner.remove_empty_paragraphs:
            for p in list(doc.paragraphs):
                if not p.text.strip() and not paragraph_has_image(p) and not paragraph_has_page_break(p):
                    if p._p.find(".//" + qn("w:fldChar")) is None:
                        _remove_paragraph(p)
                        report.removed_empty_paragraphs += 1

        # 4. Walk through paragraphs: clean text, detect headings, apply styles & RTL/LTR
        numberer = HeadingNumberer()
        headings_found: list[tuple[int, str]] = []
        doc_title = ""

        for p in list(doc.paragraphs):
            has_img = paragraph_has_image(p)
            text = (p.text or "").strip()

            if not text:
                if has_img:
                    continue
                continue

            para_is_rtl = (
                detect_text_direction(text, default_rtl=doc_is_rtl)
                if cfg.auto_detect_direction
                else doc_is_rtl
            )

            # Check captions first so we don't turn them into headings
            if cfg.images.enabled and cfg.images.format_existing_captions and is_caption_text(text):
                if _clean_paragraph_runs(p, cfg, para_is_rtl):
                    report.cleaned_paragraphs += 1
                _style_caption_paragraph(p, cfg, para_is_rtl)
                report.formatted_captions += 1
                continue

            # Detect heading level
            h_level = (
                detect_heading_level(
                    p,
                    body_size_pt=cfg.body.size_pt,
                    smart_detect=cfg.headings.detect_smart_headings,
                )
                if cfg.headings.enabled
                else None
            )

            if _clean_paragraph_runs(p, cfg, para_is_rtl):
                report.cleaned_paragraphs += 1

            cleaned_text = (p.text or "").strip()

            if h_level is not None and not has_img:
                if not doc_title and h_level == 1:
                    doc_title = strip_existing_heading_number(cleaned_text)

                if cfg.headings.auto_number and not should_skip_numbering(cleaned_text):
                    stripped = strip_existing_heading_number(cleaned_text)
                    num_prefix = numberer.next_number(h_level)
                    numbered = f"{num_prefix}{cfg.headings.numbering_separator}{stripped}"
                    clear_paragraph_content(p)
                    p.add_run(numbered)
                    cleaned_text = numbered

                # Assign proper Word Heading style so Navigation Pane & TOC work
                target_style_name = f"Heading {h_level}"
                try:
                    p.style = doc.styles[target_style_name]
                except KeyError:
                    pass
                set_heading_outline_level(p, h_level)

                h_spec = {1: cfg.headings.h1, 2: cfg.headings.h2, 3: cfg.headings.h3}[h_level]
                _apply_text_style_to_paragraph(
                    p,
                    h_spec,
                    is_rtl=para_is_rtl,
                    preserve_inline_bi=False,
                    force_bold=h_spec.bold,
                    force_italic=h_spec.italic,
                )
                headings_found.append((h_level, cleaned_text))
                report.formatted_headings += 1
            elif cfg.unify_body_style and not has_img:
                # Apply body formatting
                _apply_text_style_to_paragraph(
                    p,
                    cfg.body,
                    is_rtl=para_is_rtl,
                    preserve_inline_bi=cfg.preserve_inline_bold_italic,
                )
                report.formatted_paragraphs += 1

        # 5. Format tables
        report.formatted_tables = _format_tables(doc, cfg, doc_is_rtl)

        # 6. Format & align images (+ optional captions)
        report.formatted_images = _constrain_and_align_images(doc, cfg, doc_is_rtl)

        # 7. Automatic Table of Contents
        if cfg.toc.enabled:
            report.added_toc = _insert_toc(doc, cfg, headings_found, doc_is_rtl)

        # 8. Header, footer, page numbers
        _apply_header_footer(
            doc,
            cfg,
            input_path=in_path,
            doc_title=doc_title or in_path.stem,
            doc_is_rtl=doc_is_rtl,
            template_doc=template_doc,
        )

        # 9. Always mark fields dirty if page numbers or TOC were added
        if cfg.toc.enabled or (cfg.header_footer.enabled and cfg.header_footer.show_page_numbers):
            set_update_fields_on_open(doc, True)

        doc.save(str(out_path))

        # 10. Optional silent Word COM refresh on Windows 11
        if cfg.update_fields_via_word_com:
            ok = _try_update_fields_with_word_com(out_path)
            if not ok and sys.platform == "win32":
                report.warnings.append("تعذر تحديث الفهرس تلقائياً عبر Word (يمكنك الضغط على F9 عند فتح الملف).")

    except Exception as exc:
        report.success = False
        report.error = str(exc)

    return report


def format_batch(
    files: list[str | Path],
    cfg: FormatConfig,
    output_dir: Optional[str | Path] = None,
    progress_callback: Optional[Callable[[int, int, FormattingReport], None]] = None,
) -> list[FormattingReport]:
    """Format multiple .docx files in sequence and emit progress updates."""
    reports: list[FormattingReport] = []
    out_dir_path = Path(output_dir).resolve() if output_dir else None
    if out_dir_path:
        out_dir_path.mkdir(parents=True, exist_ok=True)

    total = len(files)
    for idx, f in enumerate(files, start=1):
        in_p = Path(f).resolve()
        if out_dir_path is not None:
            out_name = in_p.name if cfg.overwrite_original else f"{in_p.stem}{cfg.output_suffix}.docx"
            out_p = out_dir_path / out_name
        else:
            out_p = None
        rep = format_document(in_p, cfg, output_path=out_p)
        reports.append(rep)
        if progress_callback:
            progress_callback(idx, total, rep)
    return reports
