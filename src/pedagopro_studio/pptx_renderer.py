from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Cm, Pt

from .models import Course


PALETTE = {
    "red": RGBColor(214, 40, 40),
    "blue": RGBColor(0, 119, 204),
    "green": RGBColor(42, 157, 143),
    "orange": RGBColor(244, 162, 97),
    "purple": RGBColor(123, 44, 191),
}

FONT = "Verdana"
PAGE_WIDTH_CM = 21
PAGE_HEIGHT_CM = 29.7
MARGIN_CM = 1
GAP_CM = 0.55


def _add_textbox(slide, x, y, w, h, text, size, *, bold=False, color=RGBColor(35, 35, 35), align=PP_ALIGN.LEFT):
    box = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    frame = box.text_frame
    frame.clear()
    frame.margin_left = Cm(0.15)
    frame.margin_right = Cm(0.15)
    frame.margin_top = Cm(0.08)
    frame.margin_bottom = Cm(0.08)
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    return box


def _add_section(slide, x, y, w, h, section, number):
    color = PALETTE.get(section.color.lower(), PALETTE["blue"])

    card = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Cm(x), Cm(y), Cm(w), Cm(h),
    )
    card.fill.solid()
    card.fill.fore_color.rgb = RGBColor(248, 249, 251)
    card.line.color.rgb = RGBColor(215, 220, 226)
    card.line.width = Pt(1)

    header_h = 1.05
    header = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Cm(x), Cm(y), Cm(w), Cm(header_h),
    )
    header.fill.solid()
    header.fill.fore_color.rgb = color
    header.line.color.rgb = color

    _add_textbox(
        slide, x + 0.25, y + 0.12, w - 0.5, 0.7,
        f"{number} — {section.title}", 16,
        bold=True, color=RGBColor(255, 255, 255),
    )

    body = slide.shapes.add_textbox(
        Cm(x + 0.35), Cm(y + header_h + 0.25),
        Cm(w - 0.7), Cm(h - header_h - 0.45),
    )
    frame = body.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0

    for index, line in enumerate(section.text):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.text = line
        paragraph.level = 0
        paragraph.space_after = Pt(7)
        paragraph.font.name = FONT
        paragraph.font.size = Pt(13)
        paragraph.font.color.rgb = RGBColor(40, 40, 40)
        paragraph.text = f"• {line}"


def render_course(course: Course, output_path: str | Path) -> Path:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    presentation = Presentation()
    presentation.slide_width = Cm(PAGE_WIDTH_CM)
    presentation.slide_height = Cm(PAGE_HEIGHT_CM)
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])

    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = RGBColor(255, 255, 255)

    _add_textbox(
        slide, MARGIN_CM, 0.55, PAGE_WIDTH_CM - 2 * MARGIN_CM, 1.1,
        course.title.upper(), 27,
        bold=True, color=PALETTE["red"], align=PP_ALIGN.CENTER,
    )
    if course.subtitle:
        _add_textbox(
            slide, MARGIN_CM, 1.55, PAGE_WIDTH_CM - 2 * MARGIN_CM, 0.55,
            course.subtitle, 11,
            color=RGBColor(95, 95, 95), align=PP_ALIGN.CENTER,
        )

    top = 2.45
    available_h = PAGE_HEIGHT_CM - top - MARGIN_CM
    section_count = max(1, len(course.sections))
    card_h = (available_h - GAP_CM * (section_count - 1)) / section_count

    for index, section in enumerate(course.sections, start=1):
        y = top + (index - 1) * (card_h + GAP_CM)
        _add_section(
            slide,
            MARGIN_CM,
            y,
            PAGE_WIDTH_CM - 2 * MARGIN_CM,
            card_h,
            section,
            index,
        )

    presentation.save(output)
    return output
