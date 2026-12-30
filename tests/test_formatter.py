"""Comprehensive test suite for Smart Word Auto Formatter."""

from __future__ import annotations

import io
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image
import pytest

from core import (
    FormatConfig,
    extract_config_from_template,
    format_batch,
    format_document,
    get_preset,
    summarize_config,
)
from core.config import CleanerSpec
from core.heading_detector import (
    HeadingNumberer,
    detect_heading_level,
    is_caption_text,
    strip_existing_heading_number,
)
from core.ooxml import (
    document_has_toc,
    set_cell_shading,
    set_run_fonts_and_style,
    set_section_bidi,
    set_table_borders,
)
from core.text_cleaner import clean_text, detect_document_rtl, detect_text_direction
from cli import run_cli


def _make_png_bytes(width: int = 1200, height: int = 600, color=(30, 58, 138)) -> io.BytesIO:
    buf = io.BytesIO()
    img = Image.new("RGB", (width, height), color)
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _make_messy_mixed_docx(path: Path) -> Path:
    doc = Document()

    # Messy headings & empty paragraphs
    doc.add_paragraph("   ")
    p_intro = doc.add_paragraph("الفصل الأول: نظرة عامة")
    p_intro.runs[0].bold = True

    doc.add_paragraph("")
    doc.add_paragraph("")

    p_body1 = doc.add_paragraph(
        "هذا   نص\u200b عربي  منسوخ ,فيه مسافات   زائدة   وعلامات ترقيم مش مظبوطة ؟وكمان جملة  ثانية."
    )
    p_body1.add_run(" كلمة مهمة ").bold = True
    p_body1.add_run("مع باقي الكلام .")

    p_sub = doc.add_paragraph("أولاً: الأهداف الرئيسية")
    p_sub.runs[0].bold = True

    doc.add_paragraph("This is an English paragraph inside a mixed Arabic document,with extra   spaces !")

    p_h3 = doc.add_paragraph("1.1.1 تفصيل فرعي")
    p_h3.runs[0].bold = True
    doc.add_paragraph("شرح التفصيل الفرعي هنا مع رابط https://example.com/a.b بدون تخريب.")

    # Oversized inline image (wider than A4 margins)
    img_p = doc.add_paragraph()
    img_p.add_run().add_picture(_make_png_bytes(1600, 800), width=Cm(20))

    doc.add_paragraph("شكل 1: رسم توضيحي للتجربة")

    # Unstyled table
    tbl = doc.add_table(rows=3, cols=3)
    headers = ["البند", "القيمة", "الملاحظات"]
    rows_data = [
        ["الأول", "100", "ممتاز"],
        ["الثاني", "200", "جيد جداً"],
    ]
    for c_idx, h in enumerate(headers):
        tbl.rows[0].cells[c_idx].text = h
    for r_idx, row_vals in enumerate(rows_data, start=1):
        for c_idx, v in enumerate(row_vals):
            tbl.rows[r_idx].cells[c_idx].text = v

    doc.add_paragraph("")
    doc.add_paragraph("المراجع")
    doc.add_paragraph("مرجع أول لاختبار الفهرس.")

    doc.save(str(path))
    return path


def _make_sample_template_docx(path: Path) -> Path:
    doc = Document()
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.PORTRAIT
    sec.top_margin = Cm(2.8)
    sec.bottom_margin = Cm(2.6)
    sec.left_margin = Cm(1.9)
    sec.right_margin = Cm(2.9)
    set_section_bidi(sec, True)

    # Custom header with logo & title
    hp = sec.header.paragraphs[0]
    r_logo = hp.add_run()
    r_logo.add_picture(_make_png_bytes(200, 80, (15, 118, 110)), width=Cm(2.5))
    r_hdr = hp.add_run("  شركة النور — قالب التقارير الرسمي")
    set_run_fonts_and_style(r_hdr, "Tajawal", "Georgia", 9.0, color_hex="0F766E", is_rtl=True)

    # Custom footer with PAGE field
    fp = sec.footer.paragraphs[0]
    r_f = fp.add_run("صفحة ")
    set_run_fonts_and_style(r_f, "Tajawal", "Georgia", 9.0, color_hex="334155", is_rtl=True)
    r_fld = fp.add_run()
    instr = OxmlElement("w:instrText")
    instr.text = " PAGE "
    r_fld._r.append(instr)

    # Sample Heading 1
    h1 = doc.add_paragraph("عنوان رئيسي تجريبي", style="Heading 1")
    set_run_fonts_and_style(h1.runs[0], "Tajawal", "Georgia", 20.0, bold=True, color_hex="6D28D9", is_rtl=True)

    # Sample Body
    b = doc.add_paragraph("هذا نموذج لفقرة عربية بالتنسيق المطلوب تطبيقه على باقي المستندات.")
    b.paragraph_format.line_spacing = 1.6
    b.paragraph_format.space_after = Pt(10)
    set_run_fonts_and_style(b.runs[0], "Tajawal", "Georgia", 13.0, color_hex="065F46", is_rtl=True)

    # Sample Table (orange header, green zebra)
    tbl = doc.add_table(rows=3, cols=2)
    set_table_borders(tbl, color_hex="D97706", size_eighth_pt=8)
    for ci, txt in enumerate(("العمود الأول", "العمود الثاني")):
        cell = tbl.rows[0].cells[ci]
        set_cell_shading(cell, "B45309")
        r = cell.paragraphs[0].add_run(txt)
        set_run_fonts_and_style(r, "Tajawal", "Georgia", 11.0, bold=True, color_hex="FFFFFF", is_rtl=True)
    tbl.rows[1].cells[0].text = "أ"
    tbl.rows[1].cells[1].text = "1"
    for ci in range(2):
        set_cell_shading(tbl.rows[2].cells[ci], "FEF3C7")
        tbl.rows[2].cells[ci].text = "ب" if ci == 0 else "2"

    doc.save(str(path))
    return path


def test_text_cleaner_arabic_and_english():
    spec = CleanerSpec(enabled=True, remove_tatweel=True)
    raw = "مرحــــبا   بكم\u200b ,كيف   حالكم ؟  ( جيد جدا ) "
    cleaned = clean_text(raw, spec, is_rtl=True)
    assert "ـــ" not in cleaned
    assert "\u200b" not in cleaned
    assert "  " not in cleaned
    assert "، كيف" in cleaned
    assert "(جيد جدا)" in cleaned

    url_line = "زوروا الموقع https://example.com/test.html الآن."
    assert "https://example.com/test.html" in clean_text(url_line, spec, is_rtl=True)


def test_direction_detection():
    assert detect_text_direction("هذا نص عربي واضح مع كلمة API") is True
    assert detect_text_direction("This is an English paragraph with one كلمة") is False
    assert detect_document_rtl(["فقرة عربية أولى", "فقرة ثانية", "Hello"]) is True
    assert detect_document_rtl(["First English sentence", "Second English sentence"]) is False


def test_heading_detection_and_numbering():
    doc = Document()
    p1 = doc.add_paragraph("الفصل الأول: المقدمة")
    p2 = doc.add_paragraph("أولاً: الخلفية")
    p3 = doc.add_paragraph("شكل 1: مخطط")
    p4 = doc.add_paragraph("هذه جملة عادية طويلة تنتهي بنقطة ولا يجب اعتبارها عنواناً بأي حال من الأحوال.")

    assert detect_heading_level(p1) == 1
    assert detect_heading_level(p2) == 2
    assert is_caption_text(p3.text) is True
    assert detect_heading_level(p3) is None
    assert detect_heading_level(p4) is None

    assert strip_existing_heading_number("1.2 نظرة عامة") == "نظرة عامة"
    num = HeadingNumberer()
    assert num.next_number(1) == "1."
    assert num.next_number(2) == "1.1"
    assert num.next_number(3) == "1.1.1"
    assert num.next_number(2) == "1.2"
    assert num.next_number(1) == "2."


def test_full_format_document_mixed_arabic_english(tmp_path: Path):
    src = _make_messy_mixed_docx(tmp_path / "messy.docx")
    out = tmp_path / "messy_formatted.docx"

    cfg = get_preset("تقرير عربي احترافي")
    cfg.page.direction = "auto"
    cfg.auto_detect_direction = True
    cfg.toc.enabled = True
    cfg.images.add_missing_captions = False

    rep = format_document(src, cfg, output_path=out)
    assert rep.success, rep.error
    assert out.exists()
    assert rep.removed_empty_paragraphs >= 2
    assert rep.formatted_headings >= 3
    assert rep.formatted_tables == 1
    assert rep.formatted_images == 1
    assert rep.formatted_captions == 1
    assert rep.added_toc is True

    result = Document(str(out))
    assert document_has_toc(result) is True
    assert result.settings.element.find(qn("w:updateFields")) is not None

    # Verify Arabic paragraph has RTL bidi & Cairo CS font
    found_ar_bidi = False
    found_en_ltr = False
    for p in result.paragraphs:
        if "هذا نص عربي" in p.text:
            bidi = p._p.find("./" + qn("w:pPr") + "/" + qn("w:bidi"))
            assert bidi is not None and bidi.get(qn("w:val")) == "1"
            rFonts = p.runs[0]._r.find("./" + qn("w:rPr") + "/" + qn("w:rFonts"))
            assert rFonts.get(qn("w:cs")) == "Cairo"
            found_ar_bidi = True
        if "This is an English paragraph" in p.text:
            bidi = p._p.find("./" + qn("w:pPr") + "/" + qn("w:bidi"))
            assert bidi is not None and bidi.get(qn("w:val")) == "0"
            found_en_ltr = True
    assert found_ar_bidi
    assert found_en_ltr

    # Verify inline image width was constrained inside A4 margins
    max_emu = int(round(cfg.images.max_width_cm * 360000))
    assert result.inline_shapes[0].width <= max_emu + 5000

    # Verify table RTL, shading, borders, header repeat
    tbl = result.tables[0]
    tblPr = tbl._tbl.tblPr
    assert tblPr.find(qn("w:bidiVisual")) is not None
    assert tblPr.find(qn("w:tblBorders")) is not None
    hdr_shd = tbl.rows[0].cells[0]._tc.find("./" + qn("w:tcPr") + "/" + qn("w:shd"))
    assert hdr_shd.get(qn("w:fill")) == "1E3A8A"
    assert tbl.rows[0]._tr.find("./" + qn("w:trPr") + "/" + qn("w:tblHeader")) is not None

    # Verify footer has PAGE & NUMPAGES fields
    ftr_xml = result.sections[0].footer._element.xml
    assert "PAGE" in ftr_xml and "NUMPAGES" in ftr_xml


def test_template_extraction_and_matching(tmp_path: Path):
    tpl = _make_sample_template_docx(tmp_path / "sample_template.docx")
    src = _make_messy_mixed_docx(tmp_path / "target.docx")
    out = tmp_path / "target_matched.docx"

    extracted = extract_config_from_template(tpl)
    summary = summarize_config(extracted)
    assert "sample_template.docx" in summary
    assert extracted.body.font_arabic == "Tajawal"
    assert extracted.body.font_latin == "Georgia"
    assert extracted.body.size_pt == 13.0
    assert extracted.body.color_hex == "065F46"
    assert extracted.headings.h1.color_hex == "6D28D9"
    assert extracted.tables.header_bg_hex == "B45309"
    assert extracted.tables.use_zebra_striping is True
    assert extracted.tables.zebra_bg_hex == "FEF3C7"
    assert round(extracted.page.margin_top_cm, 1) == 2.8

    rep = format_document(src, extracted, output_path=out)
    assert rep.success, rep.error
    assert rep.template_used == "sample_template.docx"

    matched = Document(str(out))
    sec = matched.sections[0]
    assert round(sec.top_margin / 360000.0, 1) == 2.8
    assert round(sec.right_margin / 360000.0, 1) == 2.9

    # Header text & cloned logo image should be present
    hdr_text = "".join(p.text for p in sec.header.paragraphs)
    assert "شركة النور" in hdr_text
    assert "drawing" in sec.header._element.xml

    # Table header matches orange template color
    hdr_shd = matched.tables[0].rows[0].cells[0]._tc.find("./" + qn("w:tcPr") + "/" + qn("w:shd"))
    assert hdr_shd.get(qn("w:fill")) == "B45309"

    # Body paragraph matches Tajawal 13pt green
    found_body = False
    for p in matched.paragraphs:
        if "هذا نص عربي" in p.text:
            rPr = p.runs[0]._r.find(qn("w:rPr"))
            assert rPr.find(qn("w:rFonts")).get(qn("w:cs")) == "Tajawal"
            assert rPr.find(qn("w:szCs")).get(qn("w:val")) == "26"
            assert rPr.find(qn("w:color")).get(qn("w:val")) == "065F46"
            found_body = True
    assert found_body


def test_config_json_roundtrip(tmp_path: Path):
    cfg = get_preset("بحث / رسالة علمية")
    cfg.toc.title = "فهرس الرسالة"
    json_path = tmp_path / "profile.json"
    cfg.save_json(json_path)

    loaded = FormatConfig.load_json(json_path)
    assert loaded.name == cfg.name
    assert loaded.body.font_arabic == "Traditional Arabic"
    assert loaded.headings.h1.size_pt == cfg.headings.h1.size_pt
    assert loaded.toc.title == "فهرس الرسالة"


def test_batch_and_cli_with_template(tmp_path: Path):
    tpl = _make_sample_template_docx(tmp_path / "template.docx")
    f1 = _make_messy_mixed_docx(tmp_path / "doc1.docx")
    f2 = _make_messy_mixed_docx(tmp_path / "doc2.docx")
    out_dir = tmp_path / "out"

    cfg = extract_config_from_template(tpl)
    reports = format_batch([f1, f2], cfg, output_dir=out_dir)
    assert len(reports) == 2
    assert all(r.success for r in reports)
    assert (out_dir / "doc1_formatted.docx").exists()
    assert (out_dir / "doc2_formatted.docx").exists()

    cli_out = tmp_path / "cli_out"
    code = run_cli([str(tmp_path), "-t", str(tpl), "-o", str(cli_out)])
    assert code == 0
    assert (cli_out / "doc1_formatted.docx").exists()
    assert not (cli_out / "template_formatted.docx").exists()
