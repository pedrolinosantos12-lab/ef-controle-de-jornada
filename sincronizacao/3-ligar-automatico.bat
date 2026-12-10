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
echo  Colocando a sincronizacao para iniciar junto com o Windows (pasta Inicializar)...
powershell -NoProfile -ExecutionPolicy Bypass -Command "$s=(New-Object -ComObject WScript.Shell).CreateShortcut([Environment]::GetFolderPath('Startup')+'\EF Dashboard - Sincronizar.lnk');$s.TargetPath='%PYW%';$s.Arguments='-3 \"%~dp0sincronizar.py\"';$s.WorkingDirectory='%~dp0';$s.WindowStyle=7;$s.Description='EF Dashboard - envia a planilha Controle de jornada';$s.Save()"
if errorlevel 1 (
  echo  Nao consegui criar o atalho de inicializacao.
) else (
  echo  OK: atalho criado na pasta Inicializar do Windows.
)
echo.
echo  Iniciando agora (fica rodando em segundo plano, sem janela)...
start "" "%PYW%" -3 "%~dp0sincronizar.py"
echo.
echo  Pronto! Sempre que a planilha for salva, o dashboard atualiza em ate 1-2 minutos.
echo  O historico fica no arquivo sincronizar.log nesta pasta.
pause
