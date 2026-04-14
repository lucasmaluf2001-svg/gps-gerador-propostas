@echo off
setlocal
cd /d "%~dp0"

rem força UTF-8 p/ evitar problemas com acentos
set PYTHONUTF8=1
set PYTHONIOENCODING=utf-8

rem cria e/ou ativa o venv
if not exist ".venv\Scripts\python.exe" (
  echo [info] Ambiente virtual nao encontrado. Criando .venv...
  python -m venv .venv || goto :err
)

call ".venv\Scripts\activate" || goto :err

rem atualiza pip e instala deps se houver requirements.txt
python -m pip install --upgrade pip >nul
if exist "requirements.txt" (
  echo [info] Instalando dependencias de requirements.txt...
  pip install -r requirements.txt || goto :err
)

rem configura Flask
set FLASK_APP=main.py
set FLASK_ENV=development
set FLASK_RUN_HOST=127.0.0.1
set FLASK_RUN_PORT=5001

echo [ok] Iniciando Flask em http://%FLASK_RUN_HOST%:%FLASK_RUN_PORT%
python -m flask run
goto :eof

:err
echo.
echo [ERRO] O servidor nao iniciou. Verifique as mensagens acima.
pause
endlocal
