@echo off
setlocal
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  echo Execute iniciar.bat uma vez primeiro para instalar as dependencias.
  pause
  exit /b 1
)
set HOST=0.0.0.0
echo Modo celular ativo apenas na sua rede local.
echo No PC, execute ipconfig e procure o endereco IPv4 da rede Wi-Fi.
echo Abra no navegador do computador: http://IP-DO-PC:5000
 echo Escaneie o QR code com o celular conectado ao mesmo Wi-Fi.
echo Para parar o servidor, pressione Ctrl+C.
.venv\Scripts\python.exe local_web.py
