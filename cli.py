"""Command-line interface for Smart Word Auto Formatter."""

from __future__ import annotations

import argparse
from pathlib import Path
import sys
from typing import Iterable

from core.config import FormatConfig
from core.formatter import format_batch
from core.presets import get_preset, get_presets
from core.template_extractor import extract_config_from_template, summarize_config


def collect_docx_files(inputs: Iterable[str], recursive: bool = False) -> list[Path]:
    files: list[Path] = []
    seen: set[Path] = set()
    for raw in inputs:
        p = Path(raw).resolve()
        if not p.exists():
            print(f"[تحذير] المسار غير موجود: {p}", file=sys.stderr)
            continue
        if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"):
            if p not in seen:
                seen.add(p)
                files.append(p)
        elif p.is_dir():
            pattern = "**/*.docx" if recursive else "*.docx"
            for child in sorted(p.glob(pattern)):
                if child.is_file() and not child.name.startswith("~$") and child not in seen:
                    seen.add(child)
                    files.append(child)
    return files


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="منسق وورد الذكي — تنسيق تلقائي لملفات Word (.docx) على ويندوز 11"
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help="ملف أو أكثر بصيغة .docx أو مجلدات تحتوي على ملفات Word",
    )
    parser.add_argument(
        "-o", "--output-dir",
        help="مجلد حفظ الملفات المنسقة (افتراضياً بجانب كل ملف)",
    )
    parser.add_argument(
        "-t", "--template",
        help="ملف نموذج (.docx) لاستخراج التنسيق وتطبيقه على باقي الملفات",
    )
    parser.add_argument(
        "-p", "--preset",
        choices=list(get_presets().keys()),
        help="اسم القالب الجاهز",
    )
    parser.add_argument(
        "-c", "--config",
        help="مسار ملف إعدادات JSON مخصص",
    )
    parser.add_argument(
        "--overwrite",
        action="store_true",
        help="استبدال الملفات الأصلية مباشرة بدلاً من إنشاء نسخة _formatted",
    )
    parser.add_argument(
        "--suffix",
        default="_formatted",
        help="اللاحقة المضافة لاسم الملف الناتج (الافتراضي: _formatted)",
    )
    parser.add_argument(
        "-r", "--recursive",
        action="store_true",
        help="البحث داخل المجلدات الفرعية أيضاً",
    )
    parser.add_argument(
        "--toc",
        action="store_true",
        help="تفعيل إضافة جدول محتويات (فهرس) تلقائي",
    )
    parser.add_argument(
        "--no-toc",
        action="store_true",
        help="إيقاف إضافة جدول المحتويات",
    )
    parser.add_argument(
        "--word-update",
        action="store_true",
        help="تحديث الفهرس وأرقام الصفحات تلقائياً عبر Microsoft Word (ويندوز فقط)",
    )
    parser.add_argument(
        "--exam-mode",
        action="store_true",
        help="تفعيل نمط بنك أسئلة / امتحانات (شريط سؤال أصفر ودوائر حمراء)",
    )
    parser.add_argument(
        "--lesson-mode",
        action="store_true",
        help="تفعيل نمط مذكرة شرح ودروس (كبسولات ومعادلات بإطار أحمر)",
    )
    parser.add_argument(
        "--examples-mode",
        action="store_true",
        help="تفعيل نمط أمثلة محلولة ومسائل (شريط مثال، زر الإجابة، أوعى تنسى)",
    )
    parser.add_argument("--subject", help="عنوان المادة أو المحاضرة في الرأس")
    parser.add_argument("--unit-title", help="عنوان الدرس أو الفصل في الرأس")
    parser.add_argument("--teacher", help="اسم المدرس في التذييل")
    parser.add_argument("--phone", help="رقم الهاتف أو واتساب في التذييل")
    parser.add_argument("--logo", help="مسار صورة لوجو اختياري")
    return parser


def run_cli(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    if args.config:
        cfg = FormatConfig.load_json(args.config)
    elif args.template:
        cfg = extract_config_from_template(args.template)
        print("تم استخراج الإعدادات من الملف النموذجي:")
        print(summarize_config(cfg))
        print("-" * 50)
    elif args.preset:
        cfg = get_preset(args.preset)
    elif args.lesson_mode:
        cfg = get_preset("مذكرة شرح ودروس (بوكسات وكبسولات)")
    elif args.examples_mode:
        cfg = get_preset("أمثلة محلولة ومسائل (خطوات وإجابات)")
    elif args.exam_mode:
        cfg = get_preset("مذكرة / بنك أسئلة امتحانات (ملوّن)")
    else:
        cfg = get_preset("تقرير عربي احترافي")

    if args.exam_mode:
        cfg.exam_booklet.enabled = True
        cfg.exam_booklet.style_variant = "questions"
    elif args.lesson_mode:
        cfg.exam_booklet.enabled = True
        cfg.exam_booklet.style_variant = "lesson"
    elif args.examples_mode:
        cfg.exam_booklet.enabled = True
        cfg.exam_booklet.style_variant = "examples"

    if args.subject is not None:
        cfg.exam_booklet.subject_label = args.subject
    if args.unit_title is not None:
        cfg.exam_booklet.unit_title = args.unit_title
    if args.teacher is not None:
        cfg.exam_booklet.teacher_name = args.teacher
    if args.phone is not None:
        cfg.exam_booklet.phone_number = args.phone
    if args.logo is not None:
        cfg.exam_booklet.logo_path = args.logo

    if args.overwrite:
        cfg.overwrite_original = True
    if args.suffix:
        cfg.output_suffix = args.suffix
    if args.toc:
        cfg.toc.enabled = True
    if args.no_toc:
        cfg.toc.enabled = False
    if args.word_update:
        cfg.update_fields_via_word_com = True

    files = collect_docx_files(args.inputs, recursive=args.recursive)
    if args.template:
        tpl_resolved = Path(args.template).resolve()
        files = [f for f in files if f != tpl_resolved]

    if not files:
        print("لم يتم العثور على ملفات .docx صالحة.", file=sys.stderr)
        return 1

    print(f"جاري تنسيق {len(files)} ملف...")

    def on_progress(idx: int, total: int, rep) -> None:
        if rep.success:
            print(
                f"[{idx}/{total}] تم: {Path(rep.input_path).name} -> {Path(rep.output_path).name} "
                f"(عناوين: {rep.formatted_headings}, فقرات: {rep.formatted_paragraphs}, جداول: {rep.formatted_tables}, صور: {rep.formatted_images})"
            )
        else:
            print(f"[{idx}/{total}] فشل: {Path(rep.input_path).name} — {rep.error}", file=sys.stderr)

    reports = format_batch(files, cfg, output_dir=args.output_dir, progress_callback=on_progress)
    ok_count = sum(1 for r in reports if r.success)
    fail_count = len(reports) - ok_count
    print(f"\nانتهى التنفيذ: نجح {ok_count} | فشل {fail_count}")
    return 0 if fail_count == 0 else 2


if __name__ == "__main__":
    raise SystemExit(run_cli())
