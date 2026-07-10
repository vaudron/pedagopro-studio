# PedagoPro Studio

Générateur d’infographies pédagogiques éditables à partir de fichiers YAML.

## Objectif v0.1

Générer un fichier PowerPoint A4 portrait entièrement éditable :

```bash
pedagopro build examples/ions.yaml
```

## Installation

```bash
python -m venv .venv
source .venv/bin/activate
pip install -e .
```

## Utilisation

```bash
pedagopro build examples/ions.yaml --output output/ions.pptx
```

Le moteur utilise la police Verdana et la charte graphique PedagoPro.
