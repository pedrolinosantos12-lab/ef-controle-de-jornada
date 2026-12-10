@echo off
chcp 65001 >nul
title EF - Ligar sincronizacao automatica
cd /d "%~dp0"
set PYW=
for /f "delims=" %%i in ('where pyw 2^>nul') do if not defined PYW set "PYW=%%i"
if not defined PYW (
  echo  Nao achei o pyw.exe. Rode o 1-instalar.bat primeiro.
  pause
  exit /b
)
echo  Criando tarefa que inicia junto com o Windows...
schtasks /Create /TN "EF Dashboard - Sincronizar planilha" /SC ONLOGON /TR "\"%PYW%\" -3 \"%~dp0sincronizar.py\"" /RL LIMITED /F
echo.
echo  Iniciando agora (fica rodando em segundo plano, sem janela)...
start "" "%PYW%" -3 "%~dp0sincronizar.py"
echo.
echo  Pronto! Sempre que a planilha for salva, o dashboard atualiza em ate 1-2 minutos.
echo  O historico fica no arquivo sincronizar.log nesta pasta.
pause
