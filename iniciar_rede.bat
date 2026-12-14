@echo off
cd /d "%~dp0"
if not exist .venv (
  python -m venv .venv
  .venv\Scripts\pip install -r requirements.txt
)
if not exist dados\planner.db .venv\Scripts\python importar_planilha.py --json dados\dados_iniciais.json
echo.
echo Planner liberado na rede. Nas outras maquinas, abra:
echo     http://%COMPUTERNAME%:5000
for /f "tokens=2 delims=:" %%a in ('ipconfig ^| findstr /c:"IPv4"') do for /f "tokens=*" %%b in ("%%a") do echo     http://%%b:5000
echo.
echo Deixe esta janela aberta enquanto o planner estiver em uso.
echo.
start "" http://localhost:5000
.venv\Scripts\python app.py --host 0.0.0.0
