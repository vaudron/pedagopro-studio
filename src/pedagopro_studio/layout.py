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
    content_top: float = 2.35
    gap: float = 0.42

    @property
    def content_width(self) -> float:
        return PAGE_WIDTH_CM - 2 * self.margin

    @property
    def content_height(self) -> float:
        return PAGE_HEIGHT_CM - self.content_top - self.margin

    def flow_pages(self, heights: list[float]) -> list[list[Rect]]:
        """Place des cartes à leur hauteur naturelle et crée une nouvelle page si nécessaire."""
        pages: list[list[Rect]] = [[]]
        y = self.content_top
        bottom = PAGE_HEIGHT_CM - self.margin

        for height in heights:
            height = min(max(height, 2.6), self.content_height)
            if pages[-1] and y + height > bottom:
                pages.append([])
                y = self.content_top
            pages[-1].append(Rect(self.margin, y, self.content_width, height))
            y += height + self.gap
        return pages


def estimate_section_height(title: str, lines: list[str], kind: str = "text") -> float:
    """Approximation volontairement compacte pour une fiche imprimable."""
    wrapped = sum(max(1, (len(line) + 88) // 89) for line in lines)
    body = 0.52 * wrapped + 0.16 * max(0, len(lines) - 1)
    diagram = 3.45 if kind in {"atom_to_ion", "nacl_lattice"} else 0.0
    return 1.15 + body + diagram + 0.72
