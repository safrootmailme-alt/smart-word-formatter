"""Modern Windows 11 CustomTkinter GUI for Smart Word Auto Formatter."""

from __future__ import annotations

import os
from pathlib import Path
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox
from typing import Optional

from core.config import FormatConfig
from core.formatter import FormattingReport, format_batch
from core.presets import get_preset, get_presets
from core.template_extractor import extract_config_from_template, summarize_config
from .arabic_utils import ar

try:
    import customtkinter as ctk  # type: ignore
except ImportError as exc:  # pragma: no cover
    raise SystemExit(
        "مكتبة customtkinter غير مثبتة. شغّل: pip install -r requirements.txt"
    ) from exc

try:  # Optional drag-and-drop support
    from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore
    _HAS_DND = True
except Exception:
    _HAS_DND = False
    DND_FILES = None
    TkinterDnD = None


ARABIC_FONTS = [
    "Cairo",
    "Tajawal",
    "IBM Plex Sans Arabic",
    "Amiri",
    "Traditional Arabic",
    "Simplified Arabic",
    "Arial",
    "Segoe UI",
    "Sakkal Majalla",
    "Tahoma",
    "Calibri",
]

LATIN_FONTS = [
    "Calibri",
    "Segoe UI",
    "Times New Roman",
    "Arial",
    "Georgia",
    "Cambria",
    "Verdana",
    "Tahoma",
]

ALIGN_MAP_TO_UI = {
    "justify": "ضبط (Justify)",
    "start": "بداية السطر (يمين للعربي / يسار للإنجليزي)",
    "center": "توسيط (Center)",
    "end": "نهاية السطر",
}
ALIGN_MAP_FROM_UI = {v: k for k, v in ALIGN_MAP_TO_UI.items()}

DIR_MAP_TO_UI = {
    "auto": "تلقائي (حسب لغة الفقرة)",
    "rtl": "عربي — من اليمين لليسار (RTL)",
    "ltr": "إنجليزي — من اليسار لليمين (LTR)",
}
DIR_MAP_FROM_UI = {v: k for k, v in DIR_MAP_TO_UI.items()}

ORIENT_MAP_TO_UI = {
    "portrait": "عمودي (Portrait)",
    "landscape": "أفقي (Landscape)",
}
ORIENT_MAP_FROM_UI = {v: k for k, v in ORIENT_MAP_TO_UI.items()}

PAGE_NUM_FMT_TO_UI = {
    "x_of_y": "صفحة 1 من 10",
    "x_only": "1",
}
PAGE_NUM_FMT_FROM_UI = {v: k for k, v in PAGE_NUM_FMT_TO_UI.items()}

PAGE_POS_TO_UI = {
    "center": "الوسط",
    "start": "بداية السطر",
    "end": "نهاية السطر",
}
PAGE_POS_FROM_UI = {v: k for k, v in PAGE_POS_TO_UI.items()}

BOOKLET_VARIANT_TO_UI = {
    "questions": "بنك أسئلة / امتحانات (شريط أصفر ودوائر حمراء)",
    "lesson": "مذكرة شرح ودروس (بوكسات وكبسولات ومعادلات)",
    "examples": "أمثلة محلولة ومسائل (خطوات وإجابات)",
}
BOOKLET_VARIANT_FROM_UI = {v: k for k, v in BOOKLET_VARIANT_TO_UI.items()}

CHOICE_LAYOUT_TO_UI = {
    "auto": "تلقائي (2×2 للقصير / قائمة للطويل)",
    "grid_2x2": "شبكة 2×2 دائماً",
    "list_1col": "قائمة عمودية دائماً",
}
CHOICE_LAYOUT_FROM_UI = {v: k for k, v in CHOICE_LAYOUT_TO_UI.items()}


def _open_folder(path: Path) -> None:
    if not path.exists():
        return
    if sys.platform == "win32":
        os.startfile(str(path))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(path)])
    else:
        subprocess.Popen(["xdg-open", str(path)])


def _safe_float(val: str, fallback: float) -> float:
    try:
        return float(str(val).strip().replace(",", "."))
    except Exception:
        return fallback


if _HAS_DND:
    class _BaseWindow(ctk.CTk, TkinterDnD.DnDWrapper):  # type: ignore[misc]
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.TkdndVersion = TkinterDnD._require(self)
else:
    class _BaseWindow(ctk.CTk):
        pass


class WordFormatterApp(_BaseWindow):
    def __init__(self, initial_files: Optional[list[str]] = None) -> None:
        super().__init__()

        ctk.set_appearance_mode("System")
        ctk.set_default_color_theme("blue")

        self.title(ar("منسق وورد الذكي — Windows 11"))
        self.geometry("1120x780")
        self.minsize(980, 700)

        self.ui_font = "Segoe UI" if sys.platform == "win32" else "DejaVu Sans"
        self.presets = get_presets()
        self.cfg: FormatConfig = get_preset("تقرير عربي احترافي")
        self.files: list[Path] = []
        self.output_dir: Optional[Path] = None
        self.last_output_dir: Optional[Path] = None
        self._running = False

        self._build_layout()
        self._load_config_into_ui(self.cfg)

        if initial_files:
            self._add_paths([Path(p) for p in initial_files])

        if _HAS_DND:
            try:
                self.drop_target_register(DND_FILES)
                self.dnd_bind("<<Drop>>", self._on_drop_files)
            except Exception:
                pass

    # ---------------- UI Construction ----------------

    def _build_layout(self) -> None:
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1)

        # Header
        header = ctk.CTkFrame(self, corner_radius=12)
        header.grid(row=0, column=0, padx=14, pady=(12, 6), sticky="ew")
        header.grid_columnconfigure(1, weight=1)

        left_btns = ctk.CTkFrame(header, fg_color="transparent")
        left_btns.grid(row=0, column=0, padx=12, pady=10, sticky="w")

        self.theme_btn = ctk.CTkButton(
            left_btns, text=ar("الوضع الفاتح / الداكن"), width=140,
            font=(self.ui_font, 12), command=self._toggle_theme,
        )
        self.theme_btn.pack(side="left", padx=4)

        ctk.CTkButton(
            left_btns, text=ar("تحميل إعدادات JSON"), width=135,
            fg_color="transparent", border_width=1,
            text_color=("gray10", "gray90"),
            font=(self.ui_font, 12), command=self._load_json_profile,
        ).pack(side="left", padx=4)

        ctk.CTkButton(
            left_btns, text=ar("حفظ إعدادات JSON"), width=130,
            fg_color="transparent", border_width=1,
            text_color=("gray10", "gray90"),
            font=(self.ui_font, 12), command=self._save_json_profile,
        ).pack(side="left", padx=4)

        title_box = ctk.CTkFrame(header, fg_color="transparent")
        title_box.grid(row=0, column=1, padx=14, pady=8, sticky="e")

        ctk.CTkLabel(
            title_box,
            text=ar("منسّق وورد الذكي (Word Auto Formatter)"),
            font=(self.ui_font, 20, "bold"),
            anchor="e",
        ).pack(anchor="e")
        ctk.CTkLabel(
            title_box,
            text=ar("تنسيق تلقائي شامل للعربية والإنجليزية • فهرس وجداول وصور • مطابقة ملف نموذجي"),
            font=(self.ui_font, 12),
            text_color=("gray35", "gray70"),
            anchor="e",
        ).pack(anchor="e")

        # Top Mode Bar: Preset + Sample Template Matching
        mode_bar = ctk.CTkFrame(self, corner_radius=12)
        mode_bar.grid(row=1, column=0, padx=14, pady=6, sticky="ew")
        mode_bar.grid_columnconfigure(1, weight=1)

        # Template matcher block
        tpl_row = ctk.CTkFrame(mode_bar, fg_color="transparent")
        tpl_row.grid(row=0, column=0, columnspan=2, padx=12, pady=(10, 4), sticky="ew")
        tpl_row.grid_columnconfigure(2, weight=1)

        ctk.CTkButton(
            tpl_row, text=ar("مسح النموذج"), width=95,
            fg_color="#64748B", hover_color="#475569",
            font=(self.ui_font, 12), command=self._clear_template,
        ).grid(row=0, column=0, padx=(0, 6))

        ctk.CTkButton(
            tpl_row, text=ar("اختيار ملف نموذج (.docx)"), width=175,
            fg_color="#0F766E", hover_color="#115E59",
            font=(self.ui_font, 12, "bold"), command=self._pick_template,
        ).grid(row=0, column=1, padx=4)

        self.template_label = ctk.CTkLabel(
            tpl_row,
            text=ar("لم يتم اختيار ملف نموذج — يتم استخدام القالب الجاهز"),
            font=(self.ui_font, 12),
            text_color=("gray30", "gray75"),
            anchor="e",
        )
        self.template_label.grid(row=0, column=2, padx=10, sticky="ew")

        preset_row = ctk.CTkFrame(mode_bar, fg_color="transparent")
        preset_row.grid(row=1, column=0, columnspan=2, padx=12, pady=(4, 10), sticky="ew")
        preset_row.grid_columnconfigure(1, weight=1)

        self.clone_hf_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            preset_row,
            text=ar("نسخ الرأس والتذييل والثيم من النموذج"),
            variable=self.clone_hf_var,
            font=(self.ui_font, 12),
        ).grid(row=0, column=0, padx=(0, 12), sticky="w")

        right_preset = ctk.CTkFrame(preset_row, fg_color="transparent")
        right_preset.grid(row=0, column=1, sticky="e")

        self.preset_var = tk.StringVar(value=list(self.presets.keys())[0])
        self.preset_menu = ctk.CTkOptionMenu(
            right_preset,
            values=[ar(k) for k in self.presets.keys()],
            variable=self.preset_var,
            width=260,
            font=(self.ui_font, 12),
            command=self._on_preset_changed,
        )
        self.preset_menu.pack(side="left", padx=8)
        ctk.CTkLabel(
            right_preset, text=ar(":قالب جاهز"), font=(self.ui_font, 12, "bold")
        ).pack(side="left")

        # Main split area: Options tabs (left) + Files panel (right)
        content = ctk.CTkFrame(self, fg_color="transparent")
        content.grid(row=2, column=0, padx=14, pady=6, sticky="nsew")
        content.grid_columnconfigure(0, weight=3)
        content.grid_columnconfigure(1, weight=2)
        content.grid_rowconfigure(0, weight=1)

        # Options Tabview
        self.tabs = ctk.CTkTabview(content, corner_radius=12)
        self.tabs.grid(row=0, column=0, padx=(0, 8), sticky="nsew")

        tab_basic = self.tabs.add(ar("الأساسية والخطوط"))
        tab_headings = self.tabs.add(ar("العناوين والفهرس"))
        tab_tables = self.tabs.add(ar("الجداول والصور"))
        tab_page = self.tabs.add(ar("الصفحة والرأس والتذييل"))
        tab_clean = self.tabs.add(ar("التنظيف والحفظ"))

        self._build_basic_tab(tab_basic)
        self._build_headings_tab(tab_headings)
        self._build_tables_tab(tab_tables)
        self._build_page_tab(tab_page)
        self._build_clean_tab(tab_clean)

        # Files Queue Panel
        files_panel = ctk.CTkFrame(content, corner_radius=12)
        files_panel.grid(row=0, column=1, padx=(8, 0), sticky="nsew")
        files_panel.grid_columnconfigure(0, weight=1)
        files_panel.grid_rowconfigure(2, weight=1)
        files_panel.grid_rowconfigure(4, weight=0)

        ctk.CTkLabel(
            files_panel,
            text=ar("الملفات المطلوب تنسيقها (.docx)"),
            font=(self.ui_font, 14, "bold"),
            anchor="e",
        ).grid(row=0, column=0, padx=12, pady=(12, 4), sticky="ew")

        fbtns = ctk.CTkFrame(files_panel, fg_color="transparent")
        fbtns.grid(row=1, column=0, padx=10, pady=4, sticky="ew")
        fbtns.grid_columnconfigure((0, 1, 2), weight=1)

        ctk.CTkButton(
            fbtns, text=ar("مسح الكل"), height=32,
            fg_color="#64748B", hover_color="#475569",
            font=(self.ui_font, 12), command=self._clear_files,
        ).grid(row=0, column=0, padx=3, sticky="ew")

        ctk.CTkButton(
            fbtns, text=ar("إضافة مجلد"), height=32,
            font=(self.ui_font, 12), command=self._add_folder,
        ).grid(row=0, column=1, padx=3, sticky="ew")

        ctk.CTkButton(
            fbtns, text=ar("إضافة ملفات"), height=32,
            font=(self.ui_font, 12, "bold"), command=self._add_files_dialog,
        ).grid(row=0, column=2, padx=3, sticky="ew")

        self.files_textbox = ctk.CTkTextbox(files_panel, font=(self.ui_font, 11.5), wrap="none")
        self.files_textbox.grid(row=2, column=0, padx=12, pady=6, sticky="nsew")
        self.files_textbox.configure(state="disabled")

        dnd_hint = (
            "يمكنك سحب وإفلات ملفات .docx داخل النافذة مباشرة"
            if _HAS_DND
            else "نصيحة: يمكنك أيضاً سحب الملفات فوق أيقونة البرنامج لفتحها مباشرة"
        )
        ctk.CTkLabel(
            files_panel,
            text=ar(dnd_hint),
            font=(self.ui_font, 10.5),
            text_color=("gray40", "gray65"),
            anchor="e",
        ).grid(row=3, column=0, padx=12, pady=(0, 6), sticky="ew")

        # Extracted rules preview box
        ctk.CTkLabel(
            files_panel,
            text=ar("ملخص القواعد المفعّلة حالياً"),
            font=(self.ui_font, 12, "bold"),
            anchor="e",
        ).grid(row=4, column=0, padx=12, pady=(4, 2), sticky="ew")

        self.summary_box = ctk.CTkTextbox(files_panel, height=130, font=(self.ui_font, 10.5))
        self.summary_box.grid(row=5, column=0, padx=12, pady=(2, 12), sticky="ew")
        self.summary_box.configure(state="disabled")

        # Bottom action + progress + log
        bottom = ctk.CTkFrame(self, corner_radius=12)
        bottom.grid(row=3, column=0, padx=14, pady=(6, 12), sticky="ew")
        bottom.grid_columnconfigure(1, weight=1)

        self.open_out_btn = ctk.CTkButton(
            bottom, text=ar("فتح مجلد المخرجات"), width=155, height=40,
            fg_color="transparent", border_width=1,
            text_color=("gray10", "gray90"),
            font=(self.ui_font, 12), command=self._open_output_dir,
        )
        self.open_out_btn.grid(row=0, column=0, padx=12, pady=10)

        mid_prog = ctk.CTkFrame(bottom, fg_color="transparent")
        mid_prog.grid(row=0, column=1, padx=8, pady=8, sticky="ew")
        mid_prog.grid_columnconfigure(0, weight=1)

        self.status_label = ctk.CTkLabel(
            mid_prog, text=ar("جاهز للعمل — أضف ملفات Word ثم اضغط ابدأ"),
            font=(self.ui_font, 12), anchor="e",
        )
        self.status_label.grid(row=0, column=0, sticky="ew")

        self.progress = ctk.CTkProgressBar(mid_prog, height=10)
        self.progress.grid(row=1, column=0, pady=(4, 0), sticky="ew")
        self.progress.set(0)

        self.start_btn = ctk.CTkButton(
            bottom, text=ar("ابدأ تنسيق الملفات"), width=190, height=42,
            fg_color="#1D4ED8", hover_color="#1E40AF",
            font=(self.ui_font, 14, "bold"), command=self._start_formatting,
        )
        self.start_btn.grid(row=0, column=2, padx=12, pady=10)

        self.log_box = ctk.CTkTextbox(bottom, height=78, font=(self.ui_font, 10.5))
        self.log_box.grid(row=1, column=0, columnspan=3, padx=12, pady=(0, 10), sticky="ew")
        self.log_box.configure(state="disabled")

    def _add_labeled_row(self, parent, row: int, label_text: str, widget) -> None:
        widget.grid(row=row, column=0, padx=(12, 8), pady=6, sticky="ew")
        ctk.CTkLabel(parent, text=ar(label_text), font=(self.ui_font, 12), anchor="e").grid(
            row=row, column=1, padx=(8, 12), pady=6, sticky="e"
        )

    def _build_basic_tab(self, parent) -> None:
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        scroll.grid_columnconfigure(0, weight=1)

        self.body_font_ar = ctk.CTkComboBox(scroll, values=ARABIC_FONTS, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 0, "خط النصوص العربية:", self.body_font_ar)

        self.body_font_en = ctk.CTkComboBox(scroll, values=LATIN_FONTS, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 1, "خط النصوص الإنجليزية:", self.body_font_en)

        self.body_size_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 2, "حجم خط المتن (pt):", self.body_size_entry)

        self.body_color_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 3, "لون خط المتن (Hex):", self.body_color_entry)

        self.body_line_spacing = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 4, "تباعد الأسطر (مثال 1.35):", self.body_line_spacing)

        self.body_space_after = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 5, "المسافة بعد الفقرة (pt):", self.body_space_after)

        self.body_indent = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 6, "إزاحة أول سطر (سم):", self.body_indent)

        self.body_align_menu = ctk.CTkOptionMenu(
            scroll, values=[ar(v) for v in ALIGN_MAP_TO_UI.values()], font=(self.ui_font, 12)
        )
        self._add_labeled_row(scroll, 7, "محاذاة الفقرات:", self.body_align_menu)

        self.doc_dir_menu = ctk.CTkOptionMenu(
            scroll, values=[ar(v) for v in DIR_MAP_TO_UI.values()], font=(self.ui_font, 12)
        )
        self._add_labeled_row(scroll, 8, "اتجاه المستند:", self.doc_dir_menu)

        self.auto_dir_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("ضبط اتجاه كل فقرة تلقائياً (مفيد للنصوص المختلطة عربي/إنجليزي)"),
            variable=self.auto_dir_var, font=(self.ui_font, 12),
        ).grid(row=9, column=0, columnspan=2, padx=12, pady=6, sticky="e")

        self.preserve_bi_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("الحفاظ على الكلمات العريضة والمائلة داخل الفقرات"),
            variable=self.preserve_bi_var, font=(self.ui_font, 12),
        ).grid(row=10, column=0, columnspan=2, padx=12, pady=6, sticky="e")

        self.unify_body_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("توحيد تنسيق جميع فقرات المتن"),
            variable=self.unify_body_var, font=(self.ui_font, 12),
        ).grid(row=11, column=0, columnspan=2, padx=12, pady=6, sticky="e")

    def _build_headings_tab(self, parent) -> None:
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        scroll.grid_columnconfigure(0, weight=1)

        self.headings_enabled_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تنسيق العناوين تلقائياً (Heading 1 / 2 / 3)"),
            variable=self.headings_enabled_var, font=(self.ui_font, 12, "bold"),
        ).grid(row=0, column=0, columnspan=2, padx=12, pady=6, sticky="e")

        self.smart_headings_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("اكتشاف العناوين بذكاء (مثل: الفصل الأول، المقدمة، أولاً، العناوين العريضة القصيرة)"),
            variable=self.smart_headings_var, font=(self.ui_font, 12),
        ).grid(row=1, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.auto_number_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("ترقيم العناوين هرمياً تلقائياً (1. / 1.1 / 1.1.1)"),
            variable=self.auto_number_var, font=(self.ui_font, 12),
        ).grid(row=2, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.h1_size = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 3, "حجم العنوان الرئيسي H1 (pt):", self.h1_size)
        self.h1_color = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 4, "لون العنوان H1 (Hex):", self.h1_color)

        self.h2_size = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 5, "حجم العنوان الفرعي H2 (pt):", self.h2_size)
        self.h2_color = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 6, "لون العنوان H2 (Hex):", self.h2_color)

        self.h3_size = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 7, "حجم العنوان H3 (pt):", self.h3_size)
        self.h3_color = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 8, "لون العنوان H3 (Hex):", self.h3_color)

        self.toc_enabled_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("إضافة جدول محتويات (فهرس) تلقائي في بداية المستند"),
            variable=self.toc_enabled_var, font=(self.ui_font, 12, "bold"),
        ).grid(row=9, column=0, columnspan=2, padx=12, pady=(12, 4), sticky="e")

        self.toc_title_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 10, "عنوان الفهرس (عربي):", self.toc_title_entry)

        self.toc_break_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("إضافة فاصل صفحة بعد الفهرس"),
            variable=self.toc_break_var, font=(self.ui_font, 12),
        ).grid(row=11, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.word_com_var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            scroll, text=ar("تحديث الفهرس وأرقام الصفحات عبر Microsoft Word تلقائياً (يتطلب Word مثبت)"),
            variable=self.word_com_var, font=(self.ui_font, 11.5),
        ).grid(row=12, column=0, columnspan=2, padx=12, pady=4, sticky="e")

    def _build_tables_tab(self, parent) -> None:
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        scroll.grid_columnconfigure(0, weight=1)

        self.tables_enabled_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تنسيق الجداول تلقائياً (حدود + ألوان + اتجاه + هوامش داخلية)"),
            variable=self.tables_enabled_var, font=(self.ui_font, 12, "bold"),
        ).grid(row=0, column=0, columnspan=2, padx=12, pady=6, sticky="e")

        self.tbl_size = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 1, "حجم خط الجداول (pt):", self.tbl_size)

        self.tbl_hdr_bg = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 2, "لون خلفية صف العنوان (Hex):", self.tbl_hdr_bg)

        self.tbl_hdr_fg = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 3, "لون نص صف العنوان (Hex):", self.tbl_hdr_fg)

        self.tbl_zebra_bg = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 4, "لون الصفوف المتناوبة (Hex):", self.tbl_zebra_bg)

        self.tbl_border_color = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 5, "لون حدود الجدول (Hex):", self.tbl_border_color)

        self.tbl_zebra_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تلوين الصفوف بشكل متناوب (Zebra Striping)"),
            variable=self.tbl_zebra_var, font=(self.ui_font, 12),
        ).grid(row=6, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.tbl_repeat_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تكرار صف العنوان إذا امتد الجدول لأكثر من صفحة"),
            variable=self.tbl_repeat_var, font=(self.ui_font, 12),
        ).grid(row=7, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.images_enabled_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تنسيق الصور والتسميات التوضيحية تلقائياً"),
            variable=self.images_enabled_var, font=(self.ui_font, 12, "bold"),
        ).grid(row=8, column=0, columnspan=2, padx=12, pady=(12, 4), sticky="e")

        self.img_max_width = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 9, "أقصى عرض للصورة (سم):", self.img_max_width)

        self.img_center_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("توسيط جميع الصور"),
            variable=self.img_center_var, font=(self.ui_font, 12),
        ).grid(row=10, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.img_fmt_caps_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تنسيق التسميات التوضيحية الموجودة (شكل 1 / جدول 1 / Figure)"),
            variable=self.img_fmt_caps_var, font=(self.ui_font, 12),
        ).grid(row=11, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.img_add_caps_var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            scroll, text=ar("إضافة تسمية تلقائية (شكل 1، شكل 2...) للصور التي بدون تسمية"),
            variable=self.img_add_caps_var, font=(self.ui_font, 12),
        ).grid(row=12, column=0, columnspan=2, padx=12, pady=4, sticky="e")

    def _build_page_tab(self, parent) -> None:
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        scroll.grid_columnconfigure(0, weight=1)

        self.orient_menu = ctk.CTkOptionMenu(
            scroll, values=[ar(v) for v in ORIENT_MAP_TO_UI.values()], font=(self.ui_font, 12)
        )
        self._add_labeled_row(scroll, 0, "اتجاه الصفحة:", self.orient_menu)

        self.m_top = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 1, "الهامش العلوي (سم):", self.m_top)
        self.m_bottom = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 2, "الهامش السفلي (سم):", self.m_bottom)
        self.m_right = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 3, "الهامش الأيمن (سم):", self.m_right)
        self.m_left = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 4, "الهامش الأيسر (سم):", self.m_left)

        self.hf_enabled_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تفعيل الرأس والتذييل وأرقام الصفحات"),
            variable=self.hf_enabled_var, font=(self.ui_font, 12, "bold"),
        ).grid(row=5, column=0, columnspan=2, padx=12, pady=(12, 4), sticky="e")

        self.hf_header_text = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 6, "نص الرأس ({title} / {filename} / {date}):", self.hf_header_text)

        self.hf_footer_text = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 7, "نص التذييل (اختياري):", self.hf_footer_text)

        self.hf_page_nums_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("إظهار أرقام الصفحات في التذييل"),
            variable=self.hf_page_nums_var, font=(self.ui_font, 12),
        ).grid(row=8, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.hf_num_fmt_menu = ctk.CTkOptionMenu(
            scroll, values=[ar(v) for v in PAGE_NUM_FMT_TO_UI.values()], font=(self.ui_font, 12)
        )
        self._add_labeled_row(scroll, 9, "شكل ترقيم الصفحات:", self.hf_num_fmt_menu)

        self.hf_num_pos_menu = ctk.CTkOptionMenu(
            scroll, values=[ar(v) for v in PAGE_POS_TO_UI.values()], font=(self.ui_font, 12)
        )
        self._add_labeled_row(scroll, 10, "موضع رقم الصفحة:", self.hf_num_pos_menu)

        self.hf_diff_first_var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            scroll, text=ar("إخفاء الرأس والتذييل عن الصفحة الأولى (الغلاف)"),
            variable=self.hf_diff_first_var, font=(self.ui_font, 12),
        ).grid(row=11, column=0, columnspan=2, padx=12, pady=4, sticky="e")

    def _build_clean_tab(self, parent) -> None:
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        scroll.grid_columnconfigure(0, weight=1)

        self.clean_enabled_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تفعيل تنظيف النصوص المنسوخة تلقائياً"),
            variable=self.clean_enabled_var, font=(self.ui_font, 12, "bold"),
        ).grid(row=0, column=0, columnspan=2, padx=12, pady=6, sticky="e")

        self.clean_spaces_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("إزالة المسافات المكررة والغريبة بين الكلمات"),
            variable=self.clean_spaces_var, font=(self.ui_font, 12),
        ).grid(row=1, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.clean_empty_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("حذف الأسطر والفقرات الفارغة الزائدة (مع الحفاظ على الصور وفواصل الصفحات)"),
            variable=self.clean_empty_var, font=(self.ui_font, 12),
        ).grid(row=2, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.clean_punct_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تصحيح علامات الترقيم والمسافات حولها والأقواس (، ؛ ؟)"),
            variable=self.clean_punct_var, font=(self.ui_font, 12),
        ).grid(row=3, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.clean_tatweel_var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            scroll, text=ar("إزالة الكشيدة/التطويل (ـــ) من الكلمات العربية"),
            variable=self.clean_tatweel_var, font=(self.ui_font, 12),
        ).grid(row=4, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.clean_zw_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("إزالة الرموز المخفية (Zero-Width Characters)"),
            variable=self.clean_zw_var, font=(self.ui_font, 12),
        ).grid(row=5, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        ctk.CTkLabel(
            scroll, text=ar("خيارات الحفظ والمخرجات"), font=(self.ui_font, 13, "bold"), anchor="e"
        ).grid(row=6, column=0, columnspan=2, padx=12, pady=(14, 4), sticky="e")

        out_row = ctk.CTkFrame(scroll, fg_color="transparent")
        out_row.grid(row=7, column=0, columnspan=2, padx=12, pady=4, sticky="ew")
        out_row.grid_columnconfigure(1, weight=1)

        ctk.CTkButton(
            out_row, text=ar("اختيار مجلد حفظ"), width=130, font=(self.ui_font, 12),
            command=self._choose_output_dir,
        ).grid(row=0, column=0, padx=(0, 8))
        self.out_dir_label = ctk.CTkLabel(
            out_row, text=ar("افتراضي: حفظ نسخة بجانب كل ملف أصلي"),
            font=(self.ui_font, 11.5), anchor="e",
        )
        self.out_dir_label.grid(row=0, column=1, sticky="ew")

        self.suffix_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 8, "لاحقة اسم الملف الناتج:", self.suffix_entry)

        self.overwrite_var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            scroll, text=ar("استبدال الملفات الأصلية مباشرة (انتبه: لا يمكن التراجع!)"),
            variable=self.overwrite_var, font=(self.ui_font, 12),
            text_color=("#B91C1C", "#FCA5A5"),
        ).grid(row=9, column=0, columnspan=2, padx=12, pady=6, sticky="e")

    def _build_booklet_tab(self, parent) -> None:
        scroll = ctk.CTkScrollableFrame(parent, fg_color="transparent")
        scroll.pack(fill="both", expand=True)
        scroll.grid_columnconfigure(0, weight=1)

        self.bk_enabled_var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            scroll,
            text=ar("تفعيل تنسيق المذكرات التلقائي (بدل التنسيق العادي)"),
            variable=self.bk_enabled_var,
            font=(self.ui_font, 12.5, "bold"),
            text_color=("#0F766E", "#5EEAD4"),
        ).grid(row=0, column=0, columnspan=2, padx=12, pady=(8, 6), sticky="e")

        self.bk_variant_menu = ctk.CTkOptionMenu(
            scroll, values=[ar(v) for v in BOOKLET_VARIANT_TO_UI.values()], font=(self.ui_font, 12)
        )
        self._add_labeled_row(scroll, 1, "نوع تنسيق المذكرة:", self.bk_variant_menu)

        self.bk_subject_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 2, "عنوان المادة / المحاضرة (يمين الرأس):", self.bk_subject_entry)

        self.bk_unit_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 3, "عنوان الدرس / الفصل (اتركه فارغاً للاكتشاف تلقائياً):", self.bk_unit_entry)

        self.bk_teacher_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 4, "اسم المدرس (التذييل):", self.bk_teacher_entry)

        self.bk_phone_entry = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 5, "رقم الهاتف / واتساب (التذييل):", self.bk_phone_entry)

        logo_row = ctk.CTkFrame(scroll, fg_color="transparent")
        logo_row.grid(row=6, column=0, columnspan=2, padx=12, pady=5, sticky="ew")
        logo_row.grid_columnconfigure(1, weight=1)
        ctk.CTkButton(
            logo_row, text=ar("اختيار لوجو"), width=110, font=(self.ui_font, 11.5),
            command=self._pick_booklet_logo,
        ).grid(row=0, column=0, padx=(0, 6))
        self.bk_logo_label = ctk.CTkLabel(
            logo_row, text=ar("بدون لوجو (اختياري)"), font=(self.ui_font, 11), anchor="e"
        )
        self.bk_logo_label.grid(row=0, column=1, sticky="ew")

        self.bk_choice_layout_menu = ctk.CTkOptionMenu(
            scroll, values=[ar(v) for v in CHOICE_LAYOUT_TO_UI.values()], font=(self.ui_font, 12)
        )
        self._add_labeled_row(scroll, 7, "توزيع الاختيارات (بنك الأسئلة):", self.bk_choice_layout_menu)

        self.bk_banner_color = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 8, "لون بانر الرأس والتذييل (Hex):", self.bk_banner_color)

        self.bk_question_bg = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 9, "لون شريط السؤال الأصفر (Hex):", self.bk_question_bg)

        self.bk_badge_color = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 10, "لون دوائر الاختيارات / إطار المعادلات (Hex):", self.bk_badge_color)

        self.bk_accent_dark = ctk.CTkEntry(scroll, font=(self.ui_font, 12))
        self._add_labeled_row(scroll, 11, "لون الكبسولات الداكنة (شرح):", self.bk_accent_dark)

        self.bk_ar_digits_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("استخدام الأرقام العربية الهندية (١، ٢، ٣، ٤٨)"),
            variable=self.bk_ar_digits_var, font=(self.ui_font, 12),
        ).grid(row=12, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.bk_chem_sub_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("تصغير أرقام الصيغ الكيميائية والحالات تلقائياً (Fe₂O₃ / H₂SO₄ / (aq))"),
            variable=self.bk_chem_sub_var, font=(self.ui_font, 12),
        ).grid(row=13, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.bk_box_eq_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("وضع المعادلات الكيميائية داخل إطار أحمر أنيق (وضع الشرح)"),
            variable=self.bk_box_eq_var, font=(self.ui_font, 12),
        ).grid(row=14, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self.bk_dividers_var = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(
            scroll, text=ar("إضافة فواصل ماسية منقطة بين الأسئلة والأقسام"),
            variable=self.bk_dividers_var, font=(self.ui_font, 12),
        ).grid(row=15, column=0, columnspan=2, padx=12, pady=4, sticky="e")

        self._bk_logo_path: Optional[str] = None

    def _pick_booklet_logo(self) -> None:
        path = filedialog.askopenfilename(
            title="اختر صورة اللوجو",
            filetypes=[("Images", "*.png *.jpg *.jpeg *.webp")],
        )
        if path:
            self._bk_logo_path = path
            self.bk_logo_label.configure(text=ar(Path(path).name))

    # ---------------- Config Sync ----------------

    def _set_entry(self, entry: ctk.CTkEntry, value) -> None:
        entry.delete(0, "end")
        entry.insert(0, str(value))

    def _load_config_into_ui(self, cfg: FormatConfig) -> None:
        self.cfg = cfg

        self.body_font_ar.set(cfg.body.font_arabic)
        self.body_font_en.set(cfg.body.font_latin)
        self._set_entry(self.body_size_entry, cfg.body.size_pt)
        self._set_entry(self.body_color_entry, cfg.body.color_hex)
        self._set_entry(self.body_line_spacing, cfg.body.line_spacing)
        self._set_entry(self.body_space_after, cfg.body.space_after_pt)
        self._set_entry(self.body_indent, cfg.body.first_line_indent_cm)
        self.body_align_menu.set(ar(ALIGN_MAP_TO_UI.get(cfg.body.alignment, ALIGN_MAP_TO_UI["justify"])))
        self.doc_dir_menu.set(ar(DIR_MAP_TO_UI.get(cfg.page.direction, DIR_MAP_TO_UI["auto"])))
        self.auto_dir_var.set(cfg.auto_detect_direction)
        self.preserve_bi_var.set(cfg.preserve_inline_bold_italic)
        self.unify_body_var.set(cfg.unify_body_style)

        self.headings_enabled_var.set(cfg.headings.enabled)
        self.smart_headings_var.set(cfg.headings.detect_smart_headings)
        self.auto_number_var.set(cfg.headings.auto_number)
        self._set_entry(self.h1_size, cfg.headings.h1.size_pt)
        self._set_entry(self.h1_color, cfg.headings.h1.color_hex)
        self._set_entry(self.h2_size, cfg.headings.h2.size_pt)
        self._set_entry(self.h2_color, cfg.headings.h2.color_hex)
        self._set_entry(self.h3_size, cfg.headings.h3.size_pt)
        self._set_entry(self.h3_color, cfg.headings.h3.color_hex)
        self.toc_enabled_var.set(cfg.toc.enabled)
        self._set_entry(self.toc_title_entry, cfg.toc.title)
        self.toc_break_var.set(cfg.toc.insert_page_break_after)
        self.word_com_var.set(cfg.update_fields_via_word_com)

        self.tables_enabled_var.set(cfg.tables.enabled)
        self._set_entry(self.tbl_size, cfg.tables.size_pt)
        self._set_entry(self.tbl_hdr_bg, cfg.tables.header_bg_hex)
        self._set_entry(self.tbl_hdr_fg, cfg.tables.header_text_hex)
        self._set_entry(self.tbl_zebra_bg, cfg.tables.zebra_bg_hex)
        self._set_entry(self.tbl_border_color, cfg.tables.border_color_hex)
        self.tbl_zebra_var.set(cfg.tables.use_zebra_striping)
        self.tbl_repeat_var.set(cfg.tables.repeat_header_row)

        self.images_enabled_var.set(cfg.images.enabled)
        self._set_entry(self.img_max_width, cfg.images.max_width_cm)
        self.img_center_var.set(cfg.images.center_images)
        self.img_fmt_caps_var.set(cfg.images.format_existing_captions)
        self.img_add_caps_var.set(cfg.images.add_missing_captions)

        self.orient_menu.set(ar(ORIENT_MAP_TO_UI.get(cfg.page.orientation, ORIENT_MAP_TO_UI["portrait"])))
        self._set_entry(self.m_top, cfg.page.margin_top_cm)
        self._set_entry(self.m_bottom, cfg.page.margin_bottom_cm)
        self._set_entry(self.m_right, cfg.page.margin_right_cm)
        self._set_entry(self.m_left, cfg.page.margin_left_cm)

        self.hf_enabled_var.set(cfg.header_footer.enabled)
        self._set_entry(self.hf_header_text, cfg.header_footer.header_text)
        self._set_entry(self.hf_footer_text, cfg.header_footer.footer_text)
        self.hf_page_nums_var.set(cfg.header_footer.show_page_numbers)
        self.hf_num_fmt_menu.set(
            ar(PAGE_NUM_FMT_TO_UI.get(cfg.header_footer.page_number_format, PAGE_NUM_FMT_TO_UI["x_of_y"]))
        )
        self.hf_num_pos_menu.set(
            ar(PAGE_POS_TO_UI.get(cfg.header_footer.page_number_position, PAGE_POS_TO_UI["center"]))
        )
        self.hf_diff_first_var.set(cfg.header_footer.different_first_page)
        self.clone_hf_var.set(cfg.clone_template_theme)

        self.clean_enabled_var.set(cfg.cleaner.enabled)
        self.clean_spaces_var.set(cfg.cleaner.remove_extra_spaces)
        self.clean_empty_var.set(cfg.cleaner.remove_empty_paragraphs)
        self.clean_punct_var.set(cfg.cleaner.fix_punctuation_spacing)
        self.clean_tatweel_var.set(cfg.cleaner.remove_tatweel)
        self.clean_zw_var.set(cfg.cleaner.remove_zero_width_chars)
        self._set_entry(self.suffix_entry, cfg.output_suffix)
        self.overwrite_var.set(cfg.overwrite_original)

        bk = cfg.exam_booklet
        self.bk_enabled_var.set(bk.enabled)
        self.bk_variant_menu.set(
            ar(BOOKLET_VARIANT_TO_UI.get(bk.style_variant, BOOKLET_VARIANT_TO_UI["questions"]))
        )
        self._set_entry(self.bk_subject_entry, bk.subject_label)
        self._set_entry(self.bk_unit_entry, bk.unit_title)
        self._set_entry(self.bk_teacher_entry, bk.teacher_name)
        self._set_entry(self.bk_phone_entry, bk.phone_number)
        self._bk_logo_path = bk.logo_path
        if bk.logo_path:
            self.bk_logo_label.configure(text=ar(Path(bk.logo_path).name))
        else:
            self.bk_logo_label.configure(text=ar("بدون لوجو (اختياري)"))
        self.bk_choice_layout_menu.set(
            ar(CHOICE_LAYOUT_TO_UI.get(bk.choice_layout, CHOICE_LAYOUT_TO_UI["auto"]))
        )
        self._set_entry(self.bk_banner_color, bk.banner_color_hex)
        self._set_entry(self.bk_question_bg, bk.question_bg_hex)
        self._set_entry(self.bk_badge_color, bk.choice_badge_color_hex)
        self._set_entry(self.bk_accent_dark, bk.accent_dark_hex)
        self.bk_ar_digits_var.set(bk.use_arabic_indic_digits)
        self.bk_chem_sub_var.set(bk.format_chemical_subscripts)
        self.bk_box_eq_var.set(bk.box_equations)
        self.bk_dividers_var.set(bk.show_dividers)

        if cfg.template_path:
            self.template_label.configure(text=ar(f"النموذج النشط: {Path(cfg.template_path).name}"))
        else:
            self.template_label.configure(text=ar("لم يتم اختيار ملف نموذج — يتم استخدام القالب الجاهز"))

        self._refresh_summary()

    def _collect_config_from_ui(self) -> FormatConfig:
        cfg = self.cfg

        cfg.body.font_arabic = self.body_font_ar.get().strip() or "Cairo"
        cfg.body.font_latin = self.body_font_en.get().strip() or "Calibri"
        cfg.body.size_pt = _safe_float(self.body_size_entry.get(), 11.5)
        cfg.body.color_hex = self.body_color_entry.get().strip().lstrip("#") or "1F2937"
        cfg.body.line_spacing = _safe_float(self.body_line_spacing.get(), 1.35)
        cfg.body.space_after_pt = _safe_float(self.body_space_after.get(), 6.0)
        cfg.body.first_line_indent_cm = _safe_float(self.body_indent.get(), 0.0)
        cfg.body.alignment = _reverse_lookup(self.body_align_menu.get(), ALIGN_MAP_FROM_UI, "justify")
        cfg.page.direction = _reverse_lookup(self.doc_dir_menu.get(), DIR_MAP_FROM_UI, "auto")
        cfg.auto_detect_direction = self.auto_dir_var.get()
        cfg.preserve_inline_bold_italic = self.preserve_bi_var.get()
        cfg.unify_body_style = self.unify_body_var.get()

        cfg.headings.enabled = self.headings_enabled_var.get()
        cfg.headings.detect_smart_headings = self.smart_headings_var.get()
        cfg.headings.auto_number = self.auto_number_var.get()
        for h_spec, sz_e, c_e in (
            (cfg.headings.h1, self.h1_size, self.h1_color),
            (cfg.headings.h2, self.h2_size, self.h2_color),
            (cfg.headings.h3, self.h3_size, self.h3_color),
        ):
            h_spec.font_arabic = cfg.body.font_arabic
            h_spec.font_latin = cfg.body.font_latin
            h_spec.size_pt = _safe_float(sz_e.get(), h_spec.size_pt)
            h_spec.color_hex = c_e.get().strip().lstrip("#") or h_spec.color_hex

        cfg.toc.enabled = self.toc_enabled_var.get()
        cfg.toc.title = self.toc_title_entry.get().strip() or "فهرس المحتويات"
        cfg.toc.insert_page_break_after = self.toc_break_var.get()
        cfg.update_fields_via_word_com = self.word_com_var.get()

        cfg.tables.enabled = self.tables_enabled_var.get()
        cfg.tables.font_arabic = cfg.body.font_arabic
        cfg.tables.font_latin = cfg.body.font_latin
        cfg.tables.size_pt = _safe_float(self.tbl_size.get(), 10.0)
        cfg.tables.header_bg_hex = self.tbl_hdr_bg.get().strip().lstrip("#") or "1E3A8A"
        cfg.tables.header_text_hex = self.tbl_hdr_fg.get().strip().lstrip("#") or "FFFFFF"
        cfg.tables.zebra_bg_hex = self.tbl_zebra_bg.get().strip().lstrip("#") or "F1F5F9"
        cfg.tables.border_color_hex = self.tbl_border_color.get().strip().lstrip("#") or "CBD5E1"
        cfg.tables.use_zebra_striping = self.tbl_zebra_var.get()
        cfg.tables.repeat_header_row = self.tbl_repeat_var.get()

        cfg.images.enabled = self.images_enabled_var.get()
        cfg.images.max_width_cm = _safe_float(self.img_max_width.get(), 15.5)
        cfg.images.center_images = self.img_center_var.get()
        cfg.images.format_existing_captions = self.img_fmt_caps_var.get()
        cfg.images.add_missing_captions = self.img_add_caps_var.get()

        cfg.page.orientation = _reverse_lookup(self.orient_menu.get(), ORIENT_MAP_FROM_UI, "portrait")
        cfg.page.margin_top_cm = _safe_float(self.m_top.get(), 2.0)
        cfg.page.margin_bottom_cm = _safe_float(self.m_bottom.get(), 2.0)
        cfg.page.margin_right_cm = _safe_float(self.m_right.get(), 2.2)
        cfg.page.margin_left_cm = _safe_float(self.m_left.get(), 2.2)

        cfg.header_footer.enabled = self.hf_enabled_var.get()
        cfg.header_footer.font_arabic = cfg.body.font_arabic
        cfg.header_footer.font_latin = cfg.body.font_latin
        cfg.header_footer.header_text = self.hf_header_text.get().strip()
        cfg.header_footer.footer_text = self.hf_footer_text.get().strip()
        cfg.header_footer.show_page_numbers = self.hf_page_nums_var.get()
        cfg.header_footer.page_number_format = _reverse_lookup(
            self.hf_num_fmt_menu.get(), PAGE_NUM_FMT_FROM_UI, "x_of_y"
        )
        cfg.header_footer.page_number_position = _reverse_lookup(
            self.hf_num_pos_menu.get(), PAGE_POS_FROM_UI, "center"
        )
        cfg.header_footer.different_first_page = self.hf_diff_first_var.get()
        cfg.header_footer.copy_from_template = self.clone_hf_var.get()
        cfg.clone_template_theme = self.clone_hf_var.get()

        cfg.cleaner.enabled = self.clean_enabled_var.get()
        cfg.cleaner.remove_extra_spaces = self.clean_spaces_var.get()
        cfg.cleaner.remove_empty_paragraphs = self.clean_empty_var.get()
        cfg.cleaner.fix_punctuation_spacing = self.clean_punct_var.get()
        cfg.cleaner.remove_tatweel = self.clean_tatweel_var.get()
        cfg.cleaner.remove_zero_width_chars = self.clean_zw_var.get()

        cfg.output_suffix = self.suffix_entry.get().strip() or "_formatted"
        cfg.overwrite_original = self.overwrite_var.get()

        bk = cfg.exam_booklet
        bk.enabled = self.bk_enabled_var.get()
        bk.style_variant = _reverse_lookup(
            self.bk_variant_menu.get(), BOOKLET_VARIANT_FROM_UI, "questions"
        )
        bk.subject_label = self.bk_subject_entry.get().strip()
        bk.unit_title = self.bk_unit_entry.get().strip()
        bk.teacher_name = self.bk_teacher_entry.get().strip()
        bk.phone_number = self.bk_phone_entry.get().strip()
        bk.logo_path = self._bk_logo_path
        bk.choice_layout = _reverse_lookup(
            self.bk_choice_layout_menu.get(), CHOICE_LAYOUT_FROM_UI, "auto"
        )
        bk.banner_color_hex = self.bk_banner_color.get().strip().lstrip("#") or "D7E3BE"
        bk.lesson_frame_color_hex = bk.banner_color_hex
        bk.question_bg_hex = self.bk_question_bg.get().strip().lstrip("#") or "FBF8CC"
        bk.choice_badge_color_hex = self.bk_badge_color.get().strip().lstrip("#") or "C81E1E"
        bk.equation_border_hex = bk.choice_badge_color_hex
        bk.accent_dark_hex = self.bk_accent_dark.get().strip().lstrip("#") or "4B1E1E"
        bk.use_arabic_indic_digits = self.bk_ar_digits_var.get()
        bk.format_chemical_subscripts = self.bk_chem_sub_var.get()
        bk.format_state_subscripts = self.bk_chem_sub_var.get()
        bk.box_equations = self.bk_box_eq_var.get()
        bk.show_dividers = self.bk_dividers_var.get()
        bk.font_arabic = cfg.body.font_arabic
        bk.font_latin = cfg.body.font_latin
        return cfg

    # ---------------- Event Handlers ----------------

    def _toggle_theme(self) -> None:
        current = ctk.get_appearance_mode()
        ctk.set_appearance_mode("Light" if current == "Dark" else "Dark")

    def _on_preset_changed(self, chosen_display: str) -> None:
        for key in self.presets:
            if ar(key) == chosen_display or key == chosen_display:
                self._load_config_into_ui(get_preset(key))
                self._log(f"تم تطبيق القالب الجاهز: {key}")
                break

    def _pick_template(self) -> None:
        path = filedialog.askopenfilename(
            title="اختر ملف Word النموذجي",
            filetypes=[("Word Documents", "*.docx")],
        )
        if not path:
            return
        try:
            extracted = extract_config_from_template(path)
            self._load_config_into_ui(extracted)
            self._log(f"تم استخراج قواعد التنسيق من الملف النموذجي: {Path(path).name}")
        except Exception as exc:
            messagebox.showerror("خطأ", f"تعذر قراءة الملف النموذجي:\n{exc}")

    def _clear_template(self) -> None:
        key = list(self.presets.keys())[0]
        self.preset_menu.set(ar(key))
        self._load_config_into_ui(get_preset(key))
        self._log("تم إلغاء الملف النموذجي والعودة للقالب الجاهز.")

    def _save_json_profile(self) -> None:
        cfg = self._collect_config_from_ui()
        path = filedialog.asksaveasfilename(
            title="حفظ إعدادات التنسيق",
            defaultextension=".json",
            filetypes=[("JSON Profile", "*.json")],
        )
        if not path:
            return
        cfg.save_json(path)
        self._log(f"تم حفظ ملف الإعدادات: {Path(path).name}")

    def _load_json_profile(self) -> None:
        path = filedialog.askopenfilename(
            title="تحميل إعدادات تنسيق محفوظة",
            filetypes=[("JSON Profile", "*.json")],
        )
        if not path:
            return
        try:
            cfg = FormatConfig.load_json(path)
            self._load_config_into_ui(cfg)
            self._log(f"تم تحميل الإعدادات من: {Path(path).name}")
        except Exception as exc:
            messagebox.showerror("خطأ", f"تعذر قراءة ملف الإعدادات:\n{exc}")

    def _add_files_dialog(self) -> None:
        selected = filedialog.askopenfilenames(
            title="اختر ملفات Word",
            filetypes=[("Word Documents", "*.docx")],
        )
        if selected:
            self._add_paths([Path(p) for p in selected])

    def _add_folder(self) -> None:
        folder = filedialog.askdirectory(title="اختر مجلداً يحتوي على ملفات Word")
        if folder:
            self._add_paths([Path(folder)])

    def _on_drop_files(self, event) -> None:
        raw_paths = self.tk.splitlist(event.data)
        self._add_paths([Path(p) for p in raw_paths])

    def _add_paths(self, paths: list[Path]) -> None:
        added = 0
        existing_set = set(self.files)
        for p in paths:
            p = p.resolve()
            if p.is_file() and p.suffix.lower() == ".docx" and not p.name.startswith("~$"):
                if p not in existing_set:
                    self.files.append(p)
                    existing_set.add(p)
                    added += 1
            elif p.is_dir():
                for child in sorted(p.rglob("*.docx")):
                    if child.is_file() and not child.name.startswith("~$") and child not in existing_set:
                        self.files.append(child)
                        existing_set.add(child)
                        added += 1
        self._refresh_files_box()
        if added:
            self._log(f"تمت إضافة {added} ملف إلى القائمة (الإجمالي: {len(self.files)}).")

    def _clear_files(self) -> None:
        self.files.clear()
        self._refresh_files_box()
        self.progress.set(0)
        self.status_label.configure(text=ar("تم مسح القائمة — أضف ملفات Word للبدء"))

    def _choose_output_dir(self) -> None:
        folder = filedialog.askdirectory(title="اختر مجلد حفظ الملفات المنسقة")
        if folder:
            self.output_dir = Path(folder).resolve()
            self.out_dir_label.configure(text=ar(str(self.output_dir)))
        else:
            self.output_dir = None
            self.out_dir_label.configure(text=ar("افتراضي: حفظ نسخة بجانب كل ملف أصلي"))

    def _open_output_dir(self) -> None:
        target = self.last_output_dir or self.output_dir or (self.files[0].parent if self.files else None)
        if target and target.exists():
            _open_folder(target)
        else:
            messagebox.showinfo("تنبيه", "لا يوجد مجلد مخرجات بعد.")

    def _refresh_files_box(self) -> None:
        self.files_textbox.configure(state="normal")
        self.files_textbox.delete("1.0", "end")
        if not self.files:
            self.files_textbox.insert("end", ar("القائمة فارغة — اضغط 'إضافة ملفات' أو 'إضافة مجلد'"))
        else:
            for i, p in enumerate(self.files, start=1):
                self.files_textbox.insert("end", f"{i}. {p.name}\n")
        self.files_textbox.configure(state="disabled")

    def _refresh_summary(self) -> None:
        text = summarize_config(self.cfg)
        self.summary_box.configure(state="normal")
        self.summary_box.delete("1.0", "end")
        self.summary_box.insert("end", ar(text))
        self.summary_box.configure(state="disabled")

    def _log(self, msg: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.insert("end", ar(msg) + "\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def _start_formatting(self) -> None:
        if self._running:
            return
        if not self.files:
            messagebox.showwarning("تنبيه", "من فضلك أضف ملف Word واحد على الأقل.")
            return

        cfg = self._collect_config_from_ui()
        self._refresh_summary()

        # Skip template file itself if user accidentally added it to the batch
        tpl_resolved = Path(cfg.template_path).resolve() if cfg.template_path else None
        targets = [f for f in self.files if f != tpl_resolved]
        if not targets:
            messagebox.showwarning("تنبيه", "القائمة تحتوي على الملف النموذجي فقط.")
            return

        if cfg.overwrite_original:
            ok = messagebox.askyesno(
                "تأكيد الاستبدال",
                "اخترت استبدال الملفات الأصلية مباشرة.\nهل أنت متأكد أنك تريد المتابعة؟",
            )
            if not ok:
                return

        self._running = True
        self.start_btn.configure(state="disabled", text=ar("جاري التنسيق..."))
        self.progress.set(0)
        self.status_label.configure(text=ar(f"جاري معالجة {len(targets)} ملف..."))

        def worker() -> None:
            def on_prog(idx: int, total: int, rep: FormattingReport) -> None:
                self.after(0, self._on_file_done, idx, total, rep)

            reports = format_batch(
                targets,
                cfg,
                output_dir=self.output_dir,
                progress_callback=on_prog,
            )
            self.after(0, self._on_batch_complete, reports)

        threading.Thread(target=worker, daemon=True).start()

    def _on_file_done(self, idx: int, total: int, rep: FormattingReport) -> None:
        self.progress.set(idx / max(1, total))
        name = Path(rep.input_path).name
        if rep.success:
            out_path = Path(rep.output_path)
            self.last_output_dir = out_path.parent
            self._log(
                f"✓ [{idx}/{total}] {name} → {out_path.name} "
                f"(عناوين: {rep.formatted_headings} | فقرات: {rep.formatted_paragraphs} | "
                f"جداول: {rep.formatted_tables} | صور: {rep.formatted_images} | محذوف: {rep.removed_empty_paragraphs})"
            )
            for w in rep.warnings:
                self._log(f"  ⚠ {w}")
        else:
            self._log(f"✗ [{idx}/{total}] {name} — خطأ: {rep.error}")
        self.status_label.configure(text=ar(f"تم إنجاز {idx} من {total} ملف"))

    def _on_batch_complete(self, reports: list[FormattingReport]) -> None:
        self._running = False
        self.start_btn.configure(state="normal", text=ar("ابدأ تنسيق الملفات"))
        ok_count = sum(1 for r in reports if r.success)
        fail_count = len(reports) - ok_count
        msg = f"اكتمل التنسيق! نجح: {ok_count} | فشل: {fail_count}"
        self.status_label.configure(text=ar(msg))
        self._log("—" * 45)
        self._log(msg)
        if ok_count > 0:
            messagebox.showinfo("تم الانتهاء", f"تم تنسيق {ok_count} ملف بنجاح!\nيمكنك فتح مجلد المخرجات الآن.")


def _reverse_lookup(display_val: str, mapping: dict[str, str], default: str) -> str:
    if display_val in mapping:
        return mapping[display_val]
    for raw_k, code_v in mapping.items():
        if ar(raw_k) == display_val:
            return code_v
    return default


def launch_gui(initial_files: Optional[list[str]] = None) -> None:
    app = WordFormatterApp(initial_files=initial_files)
    app.mainloop()
