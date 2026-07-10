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
    frame.margin_left = Cm(0.05)
    frame.margin_right = Cm(0.05)
    frame.margin_top = Cm(0.02)
    frame.margin_bottom = Cm(0.02)
    paragraph = frame.paragraphs[0]
    paragraph.alignment = align
    run = paragraph.add_run()
    run.text = text
    run.font.name = theme.font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color or theme.text
    return box


def _add_atom_icon(slide, x: float, y: float, theme: Theme) -> None:
    for rotation in (0, 60, 120):
        orbit = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Cm(x), Cm(y), Cm(1.05), Cm(0.48))
        orbit.fill.background()
        orbit.line.color.rgb = theme.blue
        orbit.line.width = Pt(0.8)
        orbit.rotation = rotation
    nucleus = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Cm(x + 0.43), Cm(y + 0.16), Cm(0.19), Cm(0.19))
    nucleus.fill.solid(); nucleus.fill.fore_color.rgb = theme.red
    nucleus.line.color.rgb = theme.red


def add_page_title(slide, title: str, subtitle: str, page_number: int = 1,
                   theme: Theme = DEFAULT_THEME) -> None:
    _add_atom_icon(slide, 1.05, 0.58, theme)
    add_textbox(slide, Rect(2.2, 0.40, 16.6, 0.78), title.upper(), 24,
                bold=True, color=theme.red, align=PP_ALIGN.CENTER, theme=theme)
    if subtitle:
        add_textbox(slide, Rect(2.2, 1.15, 16.6, 0.44), subtitle, 9.3,
                    color=theme.muted, align=PP_ALIGN.CENTER, theme=theme)
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Cm(5.8), Cm(1.78), Cm(9.4), Cm(0.055))
    line.fill.solid(); line.fill.fore_color.rgb = theme.red
    line.line.fill.background()
    if page_number > 1:
        add_textbox(slide, Rect(18.7, 0.58, 1.1, 0.38), str(page_number), 9,
                    bold=True, color=theme.muted, align=PP_ALIGN.RIGHT, theme=theme)


def add_section_card(slide, rect: Rect, number: int, title: str, color_name: str,
                     lines: list[str], kind: str = "text", theme: Theme = DEFAULT_THEME) -> None:
    color = theme.color(color_name)

    card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                                  Cm(rect.x), Cm(rect.y), Cm(rect.w), Cm(rect.h))
    card.fill.solid(); card.fill.fore_color.rgb = theme.surface
    card.line.color.rgb = theme.border; card.line.width = Pt(0.8)
    card.adjustments[0] = 0.06

    header_h = 0.82
    header = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
                                    Cm(rect.x), Cm(rect.y), Cm(rect.w), Cm(header_h))
    header.fill.solid(); header.fill.fore_color.rgb = color
    header.line.color.rgb = color
    header.adjustments[0] = 0.06
    add_textbox(slide, Rect(rect.x + 0.28, rect.y + 0.11, rect.w - 0.56, 0.52),
                f"{number} — {title}", 14.2, bold=True, color=theme.white, theme=theme)

    diagram_h = 3.25 if kind in {"atom_to_ion", "nacl_lattice"} else 0.0
    body_y = rect.y + 1.05
    body_h = max(0.75, rect.h - 1.25 - diagram_h)
    body = slide.shapes.add_textbox(Cm(rect.x + 0.46), Cm(body_y),
                                    Cm(rect.w - 0.92), Cm(body_h))
    frame = body.text_frame
    frame.clear(); frame.word_wrap = True; frame.vertical_anchor = MSO_ANCHOR.TOP
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
    font_size = 11.8 if len(lines) <= 5 else 10.8

    for index, line in enumerate(lines):
        p = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        p.text = line
        p.font.name = theme.font
        p.font.size = Pt(font_size)
        p.font.color.rgb = theme.text
        p.space_after = Pt(4)
        p.level = 0
        p.margin_left = Cm(0.30)
        p.first_line_indent = Cm(-0.30)
        p.text = f"●  {line}"
        if p.runs:
            p.runs[0].font.color.rgb = color

    if kind == "atom_to_ion":
        from .diagrams import add_atom_to_ion_diagram
        add_atom_to_ion_diagram(slide, Rect(rect.x + 0.55, rect.y + rect.h - 3.45,
                                             rect.w - 1.10, 2.95), theme)
    elif kind == "nacl_lattice":
        from .diagrams import add_nacl_lattice
        add_nacl_lattice(slide, Rect(rect.x + 0.55, rect.y + rect.h - 3.35,
                                      rect.w - 1.10, 2.75), theme)
