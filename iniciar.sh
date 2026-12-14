#!/usr/bin/env bash
set -e
cd "$(dirname "$0")"
[ -d .venv ] || { python3 -m venv .venv; .venv/bin/pip install -r requirements.txt; }
[ -f dados/planner.db ] || .venv/bin/python importar_planilha.py --json dados/dados_iniciais.json
.venv/bin/python app.py "$@"
