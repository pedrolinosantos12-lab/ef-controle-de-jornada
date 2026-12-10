@echo off
chcp 65001 >nul
title EF - Desligar sincronizacao
del "%APPDATA%\Microsoft\Windows\Start Menu\Programs\Startup\EF Dashboard - Sincronizar.lnk" 2>nul
schtasks /Delete /TN "EF Dashboard - Sincronizar planilha" /F >nul 2>&1
powershell -NoProfile -Command "Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*sincronizar.py*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"
echo  Sincronizacao automatica desligada.
pause
