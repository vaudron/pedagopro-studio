from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.util import Cm

from .components import add_page_title, add_section_card
from .layout import A4Layout, PAGE_HEIGHT_CM, PAGE_WIDTH_CM, estimate_section_weight
from .models import Course
from .theme import DEFAULT_THEME


def render_course(course: Course, output_path: str | Path) -> Path:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    presentation = Presentation()
    presentation.slide_width = Cm(PAGE_WIDTH_CM)
    presentation.slide_height = Cm(PAGE_HEIGHT_CM)
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])

    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = DEFAULT_THEME.white

    add_page_title(slide, course.title, course.subtitle)

    layout = A4Layout()
    weights = [estimate_section_weight(section.title, section.text) for section in course.sections]
    rects = layout.section_rects(weights)

    for index, (section, rect) in enumerate(zip(course.sections, rects), start=1):
        add_section_card(
            slide,
            rect,
            index,
            section.title,
            section.color,
            section.text,
        )

    presentation.save(output)
    return output
