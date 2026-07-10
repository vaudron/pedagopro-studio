from __future__ import annotations

from dataclasses import dataclass

from pptx.dml.color import RGBColor


@dataclass(frozen=True, slots=True)
class Theme:
    font: str = "Verdana"
    red: RGBColor = RGBColor(214, 40, 40)
    blue: RGBColor = RGBColor(0, 119, 204)
    green: RGBColor = RGBColor(42, 157, 143)
    orange: RGBColor = RGBColor(244, 162, 97)
    purple: RGBColor = RGBColor(123, 44, 191)
    text: RGBColor = RGBColor(38, 42, 48)
    muted: RGBColor = RGBColor(96, 103, 112)
    surface: RGBColor = RGBColor(248, 250, 252)
    border: RGBColor = RGBColor(210, 217, 225)
    white: RGBColor = RGBColor(255, 255, 255)

    def color(self, name: str) -> RGBColor:
        return {
            "red": self.red,
            "blue": self.blue,
            "green": self.green,
            "orange": self.orange,
            "purple": self.purple,
        }.get(name.lower(), self.blue)


DEFAULT_THEME = Theme()
