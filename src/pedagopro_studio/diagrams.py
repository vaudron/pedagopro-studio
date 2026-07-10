from __future__ import annotations

import math

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_CONNECTOR
from pptx.util import Cm, Pt

from .layout import Rect
from .theme import DEFAULT_THEME, Theme


def _circle(slide, x: float, y: float, d: float, fill: RGBColor, line: RGBColor | None = None):
    shape = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Cm(x), Cm(y), Cm(d), Cm(d))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line or fill
    return shape


def add_atom_to_ion_diagram(slide, rect: Rect, theme: Theme = DEFAULT_THEME) -> None:
    """Schéma vectoriel simplifié : atome neutre -> cation et anion."""
    cy = rect.y + rect.h / 2
    centers = [rect.x + 2.0, rect.x + rect.w / 2, rect.x + rect.w - 2.0]
    labels = ["Atome neutre", "Cation", "Anion"]
    charges = ["", "+", "−"]
    colors = [theme.blue, theme.red, theme.green]

    for idx, cx in enumerate(centers):
        nucleus = _circle(slide, cx - 0.36, cy - 0.36, 0.72, theme.orange, theme.red)
        orbit = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, Cm(cx - 0.9), Cm(cy - 0.9), Cm(1.8), Cm(1.8))
        orbit.fill.background()
        orbit.line.color.rgb = colors[idx]
        orbit.line.width = Pt(1)
        count = 4 if idx == 0 else (3 if idx == 1 else 5)
        for e in range(count):
            angle = 2 * math.pi * e / count
            ex = cx + 0.78 * math.cos(angle) - 0.09
            ey = cy + 0.78 * math.sin(angle) - 0.09
            _circle(slide, ex, ey, 0.18, theme.blue)

        from .components import add_textbox
        add_textbox(slide, Rect(cx - 1.25, rect.y + rect.h - 0.58, 2.5, 0.42), labels[idx], 9.5,
                    bold=True, color=colors[idx], align=1, theme=theme)
        if charges[idx]:
            add_textbox(slide, Rect(cx + 0.65, cy - 1.1, 0.4, 0.4), charges[idx], 15,
                        bold=True, color=colors[idx], align=1, theme=theme)

    for start, end, color, caption in [
        (centers[0] + 1.0, centers[1] - 1.0, theme.red, "perte d’e−"),
        (centers[1] + 1.0, centers[2] - 1.0, theme.green, "gain d’e−"),
    ]:
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Cm(start), Cm(cy), Cm(end), Cm(cy))
        line.line.color.rgb = color
        line.line.width = Pt(1.6)
        line.line.end_arrowhead = True
        from .components import add_textbox
        add_textbox(slide, Rect((start + end) / 2 - 0.75, cy - 0.62, 1.5, 0.4), caption, 8.5,
                    bold=True, color=color, align=1, theme=theme)


def add_nacl_lattice(slide, rect: Rect, theme: Theme = DEFAULT_THEME) -> None:
    """Petit réseau ionique NaCl entièrement éditable."""
    cols, rows = 6, 4
    dx = rect.w / (cols + 0.5)
    dy = rect.h / (rows + 0.6)
    diameter = min(0.42, dx * 0.58, dy * 0.58)
    for row in range(rows):
        for col in range(cols):
            x = rect.x + 0.35 + col * dx
            y = rect.y + 0.25 + row * dy
            sodium = (row + col) % 2 == 0
            fill = theme.purple if sodium else theme.green
            _circle(slide, x, y, diameter, fill)

    from .components import add_textbox
    add_textbox(slide, Rect(rect.x + rect.w - 4.0, rect.y + 0.25, 3.6, 0.45), "Na⁺     Cl⁻", 10.5,
                bold=True, color=theme.text, align=1, theme=theme)
