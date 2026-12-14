@echo off
cd /d "%~dp0"
if not exist .venv (
  python -m venv .venv
  .venv\Scripts\pip install -r requirements.txt
)
if not exist dados\planner.db .venv\Scripts\python importar_planilha.py --json dados\dados_iniciais.json
start "" http://localhost:5000
.venv\Scripts\python app.py
