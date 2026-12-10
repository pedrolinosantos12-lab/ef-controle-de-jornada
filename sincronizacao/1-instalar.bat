@echo off
chcp 65001 >nul
title EF - Instalar sincronizacao
cd /d "%~dp0"
echo.
echo  Verificando o Python...
py -3 --version >nul 2>&1
if errorlevel 1 (
  echo.
  echo  O Python nao esta instalado neste PC.
  echo  1. Abra https://www.python.org/downloads/ e baixe o Python 3.
  echo  2. Na instalacao, MARQUE a opcao "Add python.exe to PATH".
  echo  3. Depois rode este arquivo de novo.
  echo.
  start https://www.python.org/downloads/
  pause
  exit /b
)
echo  Instalando o leitor de planilhas (openpyxl)...
py -3 -m pip install --user --upgrade openpyxl
echo.
echo  Pronto! Agora rode o 2-testar-envio.bat
pause
