from __future__ import annotations

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Cm, Pt

from .layout import Rect
from .theme import DEFAULT_THEME, Theme


def add_textbox(slide, rect: Rect, text: str, size: float, *, bold: bool = False,
                color: RGBColor | None = None, align=PP_ALIGN.LEFT,
                theme: Theme = DEFAULT_THEME):
    box = slide.shapes.add_textbox(Cm(rect.x), Cm(rect.y), Cm(rect.w), Cm(rect.h))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = Cm(0.08)
    frame.margin_right = Cm(0.08)
    frame.margin_top = Cm(0.03)
    frame.margin_bottom = Cm(0.03)
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = theme.font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color or theme.text
    return box


def add_page_title(slide, title: str, subtitle: str, theme: Theme = DEFAULT_THEME) -> None:
    add_textbox(slide, Rect(0.8, 0.42, 19.4, 0.82), title.upper(), 25,
                bold=True, color=theme.red, align=PP_ALIGN.CENTER, theme=theme)
    if subtitle:
        add_textbox(slide, Rect(0.8, 1.22, 19.4, 0.48), subtitle, 9.5,
                    color=theme.muted, align=PP_ALIGN.CENTER, theme=theme)
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(6.8), Cm(1.82), Cm(7.4), Cm(0.06))
    line.fill.solid(); line.fill.fore_color.rgb = theme.red
    line.line.fill.background()


def add_section_card(slide, rect: Rect, number: int, title: str, color_name: str,
                     lines: list[str], theme: Theme = DEFAULT_THEME) -> None:
    color = theme.color(color_name)
    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                                  Cm(rect.x), Cm(rect.y), Cm(rect.w), Cm(rect.h))
    card.fill.solid(); card.fill.fore_color.rgb = theme.surface
    card.line.color.rgb = theme.border; card.line.width = Pt(0.9)

    header_h = 0.86
    header = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                                    Cm(rect.x), Cm(rect.y), Cm(rect.w), Cm(header_h))
    header.fill.solid(); header.fill.fore_color.rgb = color
    header.line.color.rgb = color
    add_textbox(slide, Rect(rect.x + 0.26, rect.y + 0.11, rect.w - 0.52, 0.55),
                f"{number} — {title}", 14.5, bold=True, color=theme.white, theme=theme)

    body = slide.shapes.add_textbox(Cm(rect.x + 0.38), Cm(rect.y + 1.08),
                                    Cm(rect.w - 0.76), Cm(max(0.8, rect.h - 1.32)))
    frame = body.text_frame
    frame.clear(); frame.word_wrap = True; frame.vertical_anchor = MSO_ANCHOR.TOP
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    font_size = 12.5 if len(lines) <= 5 else 11.5
    for index, line in enumerate(lines):
        p = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        p.text = line
        p.font.name = theme.font
        p.font.size = Pt(font_size)
        p.font.color.rgb = theme.text
        p.space_after = Pt(5)
        p.level = 0
        p.text = f"• {line}"
