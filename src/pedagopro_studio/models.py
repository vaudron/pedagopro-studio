from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import yaml


def _normalize_line(value: Any) -> str:
    if isinstance(value, dict):
        if len(value) == 1:
            key, content = next(iter(value.items()))
            return f"{key} : {content}".strip()
        return " ; ".join(f"{key} : {content}" for key, content in value.items())
    return str(value).strip()


@dataclass(slots=True)
class Section:
    title: str
    color: str = "blue"
    text: list[str] = field(default_factory=list)
    kind: str = "text"


@dataclass(slots=True)
class Course:
    title: str
    subtitle: str = ""
    sections: list[Section] = field(default_factory=list)

    @classmethod
    def from_yaml(cls, path: str | Path) -> "Course":
        source = Path(path)
        if not source.is_file():
            raise FileNotFoundError(f"Fichier YAML introuvable : {source}")

        with source.open("r", encoding="utf-8") as stream:
            data: dict[str, Any] = yaml.safe_load(stream) or {}

        title = str(data.get("title", "")).strip()
        if not title:
            raise ValueError("Le champ 'title' est obligatoire.")

        sections: list[Section] = []
        for index, raw in enumerate(data.get("sections", []), start=1):
            if not isinstance(raw, dict):
                raise ValueError(f"La section {index} doit être un objet YAML.")
            section_title = str(raw.get("title", "")).strip()
            if not section_title:
                raise ValueError(f"Le titre de la section {index} est obligatoire.")

            raw_text = raw.get("text", [])
            if isinstance(raw_text, str):
                values: list[Any] = [line for line in raw_text.splitlines() if line.strip()]
            elif isinstance(raw_text, list):
                values = raw_text
            else:
                values = [raw_text]
            text = [line for value in values if (line := _normalize_line(value))]

            sections.append(Section(
                title=section_title,
                color=str(raw.get("color", "blue")),
                text=text,
                kind=str(raw.get("kind", "text")).strip().lower(),
            ))

        return cls(
            title=title,
            subtitle=str(data.get("subtitle", "")).strip(),
            sections=sections,
        )
