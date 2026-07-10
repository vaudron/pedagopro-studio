from __future__ import annotations

from pathlib import Path

import typer

from .models import Course
from .pptx_renderer import render_course

app = typer.Typer(
    help="Générateur d'infographies PedagoPro.",
    no_args_is_help=True,
)


@app.callback()
def main() -> None:
    """Commande principale de PedagoPro Studio."""


@app.command()
def build(
    source: Path = typer.Argument(..., exists=True, readable=True, help="Fichier YAML du cours."),
    output: Path = typer.Option(
        Path("output/infographie.pptx"),
        "--output",
        "-o",
        help="Fichier PowerPoint généré.",
    ),
) -> None:
    """Génère une infographie PowerPoint A4 éditable."""
    try:
        course = Course.from_yaml(source)
        result = render_course(course, output)
    except (OSError, ValueError) as exc:
        typer.secho(f"Erreur : {exc}", fg=typer.colors.RED, err=True)
        raise typer.Exit(code=1) from exc

    typer.secho(f"Fichier généré : {result}", fg=typer.colors.GREEN)


if __name__ == "__main__":
    app()
