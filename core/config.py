"""Configuration dataclasses and JSON serialization for Word Auto Formatter."""

from __future__ import annotations

from dataclasses import dataclass, field, asdict
import json
from pathlib import Path
from typing import Optional


@dataclass
class TextStyleSpec:
    """Typography and paragraph formatting settings."""

    font_arabic: str = "Cairo"
    font_latin: str = "Calibri"
    size_pt: float = 12.0
    bold: bool = False
    italic: bool = False
    color_hex: str = "1F2937"  # Dark slate
    alignment: str = "justify"  # start, end, center, justify
    line_spacing: float = 1.35
    space_before_pt: float = 0.0
    space_after_pt: float = 6.0
    first_line_indent_cm: float = 0.0
    keep_with_next: bool = False
    bottom_border_hex: Optional[str] = None
    shading_hex: Optional[str] = None


@dataclass
class PageSpec:
    """Page layout settings."""

    width_cm: float = 21.0  # A4
    height_cm: float = 29.7
    orientation: str = "portrait"  # portrait | landscape
    margin_top_cm: float = 2.0
    margin_bottom_cm: float = 2.0
    margin_left_cm: float = 2.2
    margin_right_cm: float = 2.2
    header_distance_cm: float = 1.1
    footer_distance_cm: float = 1.1
    direction: str = "auto"  # auto | rtl | ltr


@dataclass
class HeadingSpec:
    """Heading formatting and automatic numbering settings."""

    enabled: bool = True
    detect_smart_headings: bool = True
    auto_number: bool = True
    numbering_separator: str = " "
    h1: TextStyleSpec = field(
        default_factory=lambda: TextStyleSpec(
            font_arabic="Cairo",
            font_latin="Calibri",
            size_pt=18.0,
            bold=True,
            color_hex="1E3A8A",
            alignment="start",
            line_spacing=1.2,
            space_before_pt=14.0,
            space_after_pt=6.0,
            keep_with_next=True,
            bottom_border_hex="1E3A8A",
        )
    )
    h2: TextStyleSpec = field(
        default_factory=lambda: TextStyleSpec(
            font_arabic="Cairo",
            font_latin="Calibri",
            size_pt=15.0,
            bold=True,
            color_hex="1D4ED8",
            alignment="start",
            line_spacing=1.2,
            space_before_pt=10.0,
            space_after_pt=4.0,
            keep_with_next=True,
        )
    )
    h3: TextStyleSpec = field(
        default_factory=lambda: TextStyleSpec(
            font_arabic="Cairo",
            font_latin="Calibri",
            size_pt=13.0,
            bold=True,
            color_hex="334155",
            alignment="start",
            line_spacing=1.2,
            space_before_pt=8.0,
            space_after_pt=3.0,
            keep_with_next=True,
        )
    )


@dataclass
class TocSpec:
    """Table of contents settings."""

    enabled: bool = True
    title: str = "فهرس المحتويات"
    title_en: str = "Table of Contents"
    max_level: int = 3
    insert_page_break_after: bool = True
    update_fields_on_open: bool = True
    include_placeholder_entries: bool = True


@dataclass
class TableSpec:
    """Table styling settings."""

    enabled: bool = True
    font_arabic: str = "Cairo"
    font_latin: str = "Calibri"
    size_pt: float = 10.5
    header_bg_hex: str = "1E3A8A"
    header_text_hex: str = "FFFFFF"
    header_bold: bool = True
    zebra_bg_hex: str = "F1F5F9"
    use_zebra_striping: bool = True
    border_color_hex: str = "CBD5E1"
    border_size_eighth_pt: int = 6  # 0.75pt
    cell_padding_top_pt: float = 4.0
    cell_padding_bottom_pt: float = 4.0
    cell_padding_left_pt: float = 6.0
    cell_padding_right_pt: float = 6.0
    alignment: str = "center"  # start, center, end
    autofit_to_window: bool = True
    repeat_header_row: bool = True
    apply_direction: bool = True


@dataclass
class ImageSpec:
    """Image and caption formatting settings."""

    enabled: bool = True
    center_images: bool = True
    max_width_cm: float = 15.5
    constrain_width: bool = True
    add_missing_captions: bool = False
    format_existing_captions: bool = True
    caption_prefix_ar: str = "شكل"
    caption_prefix_en: str = "Figure"
    table_caption_prefix_ar: str = "جدول"
    table_caption_prefix_en: str = "Table"
    caption_size_pt: float = 10.0
    caption_color_hex: str = "475569"
    caption_italic: bool = False


@dataclass
class HeaderFooterSpec:
    """Header, footer, and page numbering settings."""

    enabled: bool = True
    header_text: str = ""  # Supports {title}, {filename}, {date}
    footer_text: str = ""
    show_page_numbers: bool = True
    page_number_format: str = "x_of_y"  # x_only | x_of_y
    page_number_position: str = "center"  # start | center | end
    different_first_page: bool = False
    font_arabic: str = "Cairo"
    font_latin: str = "Calibri"
    size_pt: float = 9.5
    color_hex: str = "64748B"
    header_border_bottom: bool = True
    footer_border_top: bool = True
    border_color_hex: str = "CBD5E1"
    copy_from_template: bool = True


@dataclass
class CleanerSpec:
    """Text cleanup options for pasted/messy documents."""

    enabled: bool = True
    remove_extra_spaces: bool = True
    remove_empty_paragraphs: bool = True
    fix_punctuation_spacing: bool = True
    remove_tatweel: bool = False
    normalize_arabic_quotes: bool = True
    remove_zero_width_chars: bool = True
    trim_paragraph_edges: bool = True


@dataclass
class ExamBookletSpec:
    """Automatic exam / study-booklet styling:
    - style_variant='questions': Exam/question bank (yellow question bars, red circled choices, matrix tables, diamond dividers)
    - style_variant='lesson': Lecture notes (maroon pill headings, red-boxed chemical equations, navy note box, green warning box, term strip, dark-plum tables)
    """

    enabled: bool = False
    style_variant: str = "questions"  # questions | lesson
    subject_label: str = ""  # e.g. "كيمياء - ٣ ث - المحاضرة ٦" or "المحاضرة الأولى"
    unit_title: str = ""  # Auto-detected from first heading if empty
    teacher_name: str = ""  # e.g. "أ/ اسم المدرس"
    phone_number: str = ""  # e.g. "01000000000"
    logo_path: Optional[str] = None
    banner_color_hex: str = "D7E3BE"  # Soft sage green header/footer banner
    title_color_hex: str = "0F2942"  # Dark navy chapter title
    question_bg_hex: str = "FBF8CC"  # Soft cream-yellow question highlight bar
    source_tag_color_hex: str = "9C4A1A"  # Reddish-brown exam/book source tag
    choice_badge_color_hex: str = "C81E1E"  # Red circled choice badge
    divider_color_hex: str = "4B6B94"  # Dashed slate-blue diamond divider
    table_header_bg_hex: str = "E2EAD3"  # Soft sage-green choice matrix header
    page_circle_bg_hex: str = "0F172A"  # Black circle for footer page number
    page_circle_text_hex: str = "FACC15"  # Gold/yellow page number
    # Lesson booklet palette (Photo 2)
    accent_dark_hex: str = "4B1E1E"  # Dark maroon pill header
    accent_highlight_hex: str = "FACC15"  # Yellow text inside dark pills
    equation_border_hex: str = "C81E1E"  # Red border around chemical equations
    callout_navy_hex: str = "0B2A5B"  # Deep navy side note card
    callout_green_hex: str = "166534"  # Deep green "وخلي بالك" card
    term_bg_hex: str = "FDEEE2"  # Soft peach "مصطلح /" bar
    table_dark_header_hex: str = "3B2645"  # Dark plum header for lesson tables
    lesson_frame_color_hex: str = "D7E5C0"  # Soft sage page frame in lesson mode
    choice_layout: str = "auto"  # auto | grid_2x2 | list_1col
    use_arabic_indic_digits: bool = True
    format_chemical_subscripts: bool = True
    format_state_subscripts: bool = True
    box_equations: bool = True
    show_dividers: bool = True
    font_arabic: str = "Cairo"
    font_latin: str = "Calibri"


@dataclass
class FormatConfig:
    """Complete formatting configuration."""

    name: str = "تقرير عربي احترافي"
    description: str = "تنسيق متوازن للتقارير والمستندات العربية والإنجليزية"
    template_path: Optional[str] = None
    clone_template_theme: bool = True
    unify_body_style: bool = True
    preserve_inline_bold_italic: bool = True
    auto_detect_direction: bool = True
    default_language: str = "ar"  # ar | en | auto
    update_fields_via_word_com: bool = False
    output_suffix: str = "_formatted"
    overwrite_original: bool = False

    page: PageSpec = field(default_factory=PageSpec)
    body: TextStyleSpec = field(default_factory=TextStyleSpec)
    headings: HeadingSpec = field(default_factory=HeadingSpec)
    toc: TocSpec = field(default_factory=TocSpec)
    tables: TableSpec = field(default_factory=TableSpec)
    images: ImageSpec = field(default_factory=ImageSpec)
    header_footer: HeaderFooterSpec = field(default_factory=HeaderFooterSpec)
    cleaner: CleanerSpec = field(default_factory=CleanerSpec)
    exam_booklet: ExamBookletSpec = field(default_factory=ExamBookletSpec)

    def to_dict(self) -> dict:
        return asdict(self)

    def save_json(self, path: str | Path) -> Path:
        target = Path(path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(
            json.dumps(self.to_dict(), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        return target

    @classmethod
    def from_dict(cls, data: dict) -> "FormatConfig":
        headings_raw = dict(data.get("headings", {}))
        for key in ("h1", "h2", "h3"):
            if key in headings_raw and isinstance(headings_raw[key], dict):
                headings_raw[key] = TextStyleSpec(**_filter_fields(TextStyleSpec, headings_raw[key]))

        kwargs = _filter_fields(cls, data)
        if "page" in data and isinstance(data["page"], dict):
            kwargs["page"] = PageSpec(**_filter_fields(PageSpec, data["page"]))
        if "body" in data and isinstance(data["body"], dict):
            kwargs["body"] = TextStyleSpec(**_filter_fields(TextStyleSpec, data["body"]))
        if headings_raw:
            kwargs["headings"] = HeadingSpec(**_filter_fields(HeadingSpec, headings_raw))
        if "toc" in data and isinstance(data["toc"], dict):
            kwargs["toc"] = TocSpec(**_filter_fields(TocSpec, data["toc"]))
        if "tables" in data and isinstance(data["tables"], dict):
            kwargs["tables"] = TableSpec(**_filter_fields(TableSpec, data["tables"]))
        if "images" in data and isinstance(data["images"], dict):
            kwargs["images"] = ImageSpec(**_filter_fields(ImageSpec, data["images"]))
        if "header_footer" in data and isinstance(data["header_footer"], dict):
            kwargs["header_footer"] = HeaderFooterSpec(
                **_filter_fields(HeaderFooterSpec, data["header_footer"])
            )
        if "cleaner" in data and isinstance(data["cleaner"], dict):
            kwargs["cleaner"] = CleanerSpec(**_filter_fields(CleanerSpec, data["cleaner"]))
        if "exam_booklet" in data and isinstance(data["exam_booklet"], dict):
            kwargs["exam_booklet"] = ExamBookletSpec(
                **_filter_fields(ExamBookletSpec, data["exam_booklet"])
            )
        return cls(**kwargs)

    @classmethod
    def load_json(cls, path: str | Path) -> "FormatConfig":
        data = json.loads(Path(path).read_text(encoding="utf-8"))
        return cls.from_dict(data)


def _filter_fields(dc_type, raw: dict) -> dict:
    valid = set(dc_type.__dataclass_fields__.keys())
    return {k: v for k, v in raw.items() if k in valid}
