"""Tests for the 3 automatic teacher booklet styles (Questions Bank, Lesson Notes, Solved Examples)."""

from __future__ import annotations

import io
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image

from core import format_document, get_preset
from core.exam_formatter import (
    make_circled_badge_png,
    make_diamond_divider_png,
    make_solid_number_circle_png,
)
from cli import run_cli


def _make_diagram_png(w: int = 400, h: int = 200, color=(30, 58, 138)) -> io.BytesIO:
    buf = io.BytesIO()
    Image.new("RGB", (w, h), color).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _has_vert_align(doc: Document, val: str) -> bool:
    for va in doc.element.body.findall(".//" + qn("w:vertAlign")):
        if va.get(qn("w:val")) == val:
            return True
    return False


def _all_shading_fills(doc: Document) -> set[str]:
    fills: set[str] = set()
    for shd in doc.element.body.findall(".//" + qn("w:shd")):
        f = shd.get(qn("w:fill"))
        if f:
            fills.add(f.upper())
    return fills


def test_png_badge_and_divider_generators():
    badge = make_circled_badge_png("أ", "C81E1E")
    assert badge.startswith(b"\x89PNG")
    divider = make_diamond_divider_png("4B6B94")
    assert divider.startswith(b"\x89PNG")
    num_circle = make_solid_number_circle_png("1")
    assert num_circle.startswith(b"\x89PNG")


def test_photo1_questions_bank_booklet(tmp_path: Path):
    src = tmp_path / "chem_questions.docx"
    out = tmp_path / "chem_questions_out.docx"
    logo = tmp_path / "logo.png"
    logo.write_bytes(_make_diagram_png(120, 120, (15, 118, 110)).getvalue())

    d = Document()
    d.add_paragraph("العناصر الانتقالية", style="Heading 1")

    # Q48 with inline short choices + diagram + source tag
    d.add_paragraph("48) من المخطط التالي : (دور ثان ٢٢)")
    d.add_paragraph().add_run().add_picture(_make_diagram_png(500, 180), width=Cm(8))
    d.add_paragraph("إذا علمت أن (A) , (B) من مركبات الحديد، فإن الاختيار الذي يعبر عن كل من (B) , (A) هو .......")
    d.add_paragraph("أ) FeO (B) , Fe2O3 (A)   ب) Fe2(SO4)3 (B) , FeSO4 (A)   ج) FeO (B) , Fe3O4 (A)   د) FeSO4 (B) , (COO)2Fe (A)")

    # Q49 with choice matrix table + source tag
    d.add_paragraph("49) من المخطط التالي : (كتاب الوافي)")
    d.add_paragraph("ما هي المواد A , B , C , D ؟")
    tbl = d.add_table(rows=5, cols=5)
    for ci, h in enumerate(["الاختيارات", "A", "B", "C", "D"]):
        tbl.rows[0].cells[ci].text = h
    matrix = [
        ["أ", "Fe3O4", "FeCl3", "Fe(OH)3", "Fe2O3"],
        ["ب", "FeO", "FeCl2", "FeO", "Fe"],
        ["ج", "Fe", "FeCl3", "Fe(OH)3", "Fe2O3"],
        ["د", "Fe", "FeCl2", "Fe(OH)2", "Fe2O3"],
    ]
    for ri, row in enumerate(matrix, start=1):
        for ci, val in enumerate(row):
            tbl.rows[ri].cells[ci].text = val

    # Q51 with long vertical choices
    d.add_paragraph("51) المخطط المقابل يوضح بعض التفاعلات (كتاب التفوق)")
    d.add_paragraph("أ) عند تسخين المركب D في الهواء يصبح لونه أسود.")
    d.add_paragraph("ب) عند تسخين المركب D في الهواء ينتج المركب A.")
    d.add_paragraph("ج) عند تفاعل B مع HCl مخفف ينتج كلوريد الحديد III.")
    d.add_paragraph("د) عند تفاعل A مع HCl مخفف ينتج كلوريد الحديد III.")
    d.save(str(src))

    cfg = get_preset("مذكرة / بنك أسئلة امتحانات (ملوّن)")
    cfg.exam_booklet.subject_label = "كيمياء - ٣ ث - المحاضرة ٦"
    cfg.exam_booklet.teacher_name = "أ/ اسم المدرس"
    cfg.exam_booklet.phone_number = "01000000000"
    cfg.exam_booklet.logo_path = str(logo)

    rep = format_document(src, cfg, output_path=out)
    assert rep.success, rep.error
    assert rep.formatted_headings >= 3
    assert rep.formatted_tables == 1
    assert rep.formatted_images == 1

    res = Document(str(out))
    fills = _all_shading_fills(res)
    assert "FBF8CC" in fills  # Soft yellow question highlight bar
    assert "E2EAD3" in fills  # Sage-green choice matrix header
    assert _has_vert_align(res, "subscript")  # Fe2O3 / FeCl3 subscripts!

    hdr_xml = res.sections[0].header._element.xml
    assert "العناصر الانتقالية" in hdr_xml
    assert "كيمياء" in hdr_xml
    assert "drawing" in hdr_xml  # logo embedded

    ftr_xml = res.sections[0].footer._element.xml
    assert "أ/ اسم المدرس" in ftr_xml
    assert "01000000000" in ftr_xml
    assert "PAGE" in ftr_xml


def test_photo2_lesson_notes_booklet(tmp_path: Path):
    src = tmp_path / "chem_lesson.docx"
    out = tmp_path / "chem_lesson_out.docx"

    d = Document()
    d.add_paragraph("التحليل الكيميائي")
    d.add_paragraph("ملاحظات هامة جداً")
    d.add_paragraph("- يمكن لحمض من أحماض المجموعة الثانية أن يطرد حمض من المجموعة الأولى.")
    d.add_paragraph("Na2S(s) + 2HCl(aq) -> 2NaCl(aq) + H2S(g)")
    d.add_paragraph("لاحظ أنه لا يحدث العكس")
    d.add_paragraph("Na2SO4(s) + HCl(aq) -> لا يحدث تفاعل")
    d.add_paragraph("مصطلح / أحماض سهلة التطاير أو الانحلال هي الأحماض غير الثابتة.")
    d.add_paragraph("ملحوظة هامة / حمض الهيدروكلوريك أقوى من الكبريتيك إلا أن الكبريتيك أكثر ثباتاً.")
    d.add_paragraph("وخلي بالك : هنا إحنا بنتكلم عن الثبات مش القوة")
    d.add_paragraph("في التجربة الأساسية الكشف لازم يكون الحمض الأكثر ثباتاً مع الملح الصلب.")
    d.add_paragraph("علاقات هامة")

    gtbl = d.add_table(rows=2, cols=3)
    gtbl.rows[0].cells[0].text = ""
    gtbl.rows[0].cells[1].text = "ثبات الحمض والغليان"
    gtbl.rows[0].cells[2].text = "ثبات الحمض والتطاير"
    gtbl.rows[1].cells[0].text = "الشكل البياني"
    gtbl.rows[1].cells[1].paragraphs[0].add_run().add_picture(_make_diagram_png(220, 160), width=Cm(3.5))
    gtbl.rows[1].cells[2].paragraphs[0].add_run().add_picture(_make_diagram_png(220, 160, (16, 185, 129)), width=Cm(3.5))
    d.save(str(src))

    cfg = get_preset("مذكرة شرح ودروس (بوكسات وكبسولات)")
    cfg.exam_booklet.subject_label = "المحاضرة الأولى"
    cfg.exam_booklet.teacher_name = "أ/ اسم المدرس"
    cfg.exam_booklet.phone_number = "01000000000"

    rep = format_document(src, cfg, output_path=out)
    assert rep.success, rep.error
    assert rep.formatted_tables == 1

    res = Document(str(out))
    fills = _all_shading_fills(res)
    assert "4B1E1E" in fills  # Maroon pill headers
    assert "FDEEE2" in fills  # Peach term strip
    assert "0B2A5B" in fills  # Navy side note box
    assert "166534" in fills  # Deep green "وخلي بالك" box
    assert "3B2645" in fills  # Dark plum comparison table header
    assert _has_vert_align(res, "subscript")  # Chemical + state subscripts
    assert res.sections[0]._sectPr.find(qn("w:pgBorders")) is not None
    # Embedded graph images inside the comparison table preserved
    body_xml = res.element.body.xml
    assert body_xml.count("<w:drawing") >= 2


def test_photo3_examples_booklet_and_cli(tmp_path: Path):
    src = tmp_path / "chem_examples.docx"
    out = tmp_path / "chem_examples_out.docx"

    d = Document()
    d.add_paragraph("التحليل الكيميائي")
    d.add_paragraph("مثال 1 أضيف 25 mL من محلول كربونات الصوديوم تركيزه 0.3 M إلى 25 mL من HCl تركيزه 0.4 M")
    d.add_paragraph("الإجابة")
    d.add_paragraph("Na2CO3(aq) + 2HCl(aq) -> 2NaCl(aq) + H2O(l) + CO2(g)")
    d.add_paragraph("n(Na2CO3) = 0.3 x 0.025 = 0.0075 mol")
    d.add_paragraph("يتضح أن المادة الزائدة هي القاعدة.")
    d.add_paragraph("مثال 2 استنتج لون خليط التفاعل الناتج عن خلط 50 mL من H2SO4 مع 100 mL من NaOH")
    d.add_paragraph("الإجابة")
    d.add_paragraph("2NaOH(aq) + H2SO4(aq) -> Na2SO4(aq) + 2H2O(l)")
    d.add_paragraph("n(NaOH) = 5 x 10^-3 mol")
    d.add_paragraph("∴ يتغير لون دليل عباد الشمس إلى اللون الأحمر.")
    d.add_paragraph("ملاحظات تم شرحها لكن يتم التأكيد عليها مرة ثانية")
    d.add_paragraph("أوعى تنسى / أن عدد المولات قبل التخفيف = عدد المولات بعد التخفيف")
    d.add_paragraph("خلي بالك / التركيزات لا تجمع بس عدد المولات والحجوم تجمع.")
    d.save(str(src))

    cli_out = tmp_path / "cli_examples"
    code = run_cli([
        str(src),
        "--examples-mode",
        "--subject", "المحاضرة الرابعة",
        "--teacher", "أ/ اسم المدرس",
        "--phone", "01000000000",
        "-o", str(cli_out),
    ])
    assert code == 0
    out_file = cli_out / "chem_examples_formatted.docx"
    assert out_file.exists()

    res = Document(str(out_file))
    fills = _all_shading_fills(res)
    assert "FBF8CC" in fills  # Soft yellow example bar
    assert "1D63B8" in fills  # Royal blue "الإجابة" badge
    assert "18181B" in fills  # Dark banner heading
    assert "FEF9C3" in fills  # Dashed red reminder box fill
    assert "FDEEE2" in fills  # Peach "خلي بالك" strip
    assert _has_vert_align(res, "subscript")   # Chemical formulas
    assert _has_vert_align(res, "superscript") # 10^-3 exponent!
