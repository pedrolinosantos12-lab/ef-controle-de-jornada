@echo off
chcp 65001 >nul
title EF - Testar envio
pushd "%~dp0"
echo.
echo  Lendo a planilha e enviando para o dashboard...
echo.
py -3 "%~dp0sincronizar.py" --agora
echo.
echo  Se apareceu "Enviado: ... lancamentos", deu certo. Abra o dashboard para conferir.
echo  Se deu erro, me mande o que apareceu acima (ou o arquivo sincronizar.log).
pause
