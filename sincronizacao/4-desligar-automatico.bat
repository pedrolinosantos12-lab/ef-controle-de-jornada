@echo off
chcp 65001 >nul
title EF - Desligar sincronizacao
schtasks /Delete /TN "EF Dashboard - Sincronizar planilha" /F
powershell -NoProfile -Command "Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -like '*sincronizar.py*' } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force }"
echo  Sincronizacao automatica desligada.
pause
