@echo off
setlocal
cd /d "%~dp0"
where python >nul 2>nul
if errorlevel 1 (
  echo Python 3 nao encontrado. Instale Python 3.10 ou superior e marque Add Python to PATH.
  pause
  exit /b 1
)
if not exist ".env" (
  copy ".env.example" ".env" >nul
  echo.
  echo Arquivo .env criado. Antes do primeiro processamento, edite-o com os dados da Tess.
)
if not exist ".venv\Scripts\python.exe" python -m venv .venv
call .venv\Scripts\python.exe -m pip install --upgrade pip
if errorlevel 1 goto erro
call .venv\Scripts\python.exe -m pip install -r requirements-web.txt
if errorlevel 1 goto erro
echo.
echo Painel local: http://127.0.0.1:5000
start "" http://127.0.0.1:5000
call .venv\Scripts\python.exe local_web.py
exit /b %errorlevel%
:erro
echo.
echo Nao foi possivel instalar as dependencias. Verifique sua conexao e tente novamente.
pause
exit /b 1
