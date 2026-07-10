from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.util import Cm

from .components import add_page_title, add_section_card
from .layout import A4Layout, PAGE_HEIGHT_CM, PAGE_WIDTH_CM, estimate_section_height
from .models import Course
from .theme import DEFAULT_THEME


def _new_slide(presentation: Presentation):
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    background = slide.background.fill
    background.solid()
    background.fore_color.rgb = DEFAULT_THEME.white
    return slide


def render_course(course: Course, output_path: str | Path) -> Path:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    presentation = Presentation()
    presentation.slide_width = Cm(PAGE_WIDTH_CM)
    presentation.slide_height = Cm(PAGE_HEIGHT_CM)

    layout = A4Layout()
    heights = [estimate_section_height(section.title, section.text, section.kind)
               for section in course.sections]
    pages = layout.flow_pages(heights)

    section_index = 0
    for page_number, rects in enumerate(pages, start=1):
        slide = _new_slide(presentation)
        add_page_title(slide, course.title, course.subtitle, page_number)
        for rect in rects:
            section = course.sections[section_index]
            add_section_card(
                slide,
                rect,
                section_index + 1,
                section.title,
                section.color,
                section.text,
                section.kind,
            )
            section_index += 1

    presentation.save(output)
    return output
