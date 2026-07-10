from __future__ import annotations

from dataclasses import dataclass


PAGE_WIDTH_CM = 21.0
PAGE_HEIGHT_CM = 29.7


@dataclass(frozen=True, slots=True)
class Rect:
    x: float
    y: float
    w: float
    h: float


@dataclass(frozen=True, slots=True)
class A4Layout:
    margin: float = 0.8
    title_top: float = 0.45
    title_height: float = 1.65
    content_top: float = 2.35
    gap: float = 0.38

    @property
    def content_width(self) -> float:
        return PAGE_WIDTH_CM - 2 * self.margin

    @property
    def content_height(self) -> float:
        return PAGE_HEIGHT_CM - self.content_top - self.margin

    def section_rects(self, weights: list[float]) -> list[Rect]:
        if not weights:
            return []
        normalized = [max(0.6, value) for value in weights]
        usable = self.content_height - self.gap * (len(weights) - 1)
        total = sum(normalized)
        y = self.content_top
        rects: list[Rect] = []
        for weight in normalized:
            height = usable * weight / total
            rects.append(Rect(self.margin, y, self.content_width, height))
            y += height + self.gap
        return rects


def estimate_section_weight(title: str, lines: list[str]) -> float:
    characters = sum(len(line) for line in lines)
    wrapped_lines = sum(max(1, (len(line) + 78) // 79) for line in lines)
    return 1.15 + 0.30 * len(lines) + 0.15 * wrapped_lines + characters / 850
