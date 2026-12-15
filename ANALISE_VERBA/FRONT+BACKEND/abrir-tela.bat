@echo off
chcp 65001 >nul
title Analise de PRs - abrindo a tela
cd /d "%~dp0"

where python >nul 2>nul
if errorlevel 1 (
  echo Python nao encontrado. Instale o Python 3 ^(python.org^) marcando
  echo "Add python.exe to PATH" e rode este arquivo de novo.
  pause
  exit /b 1
)

rem So instala pacotes se estiver faltando algum (a primeira vez).
python -c "import tkinter, pandas, openpyxl, win32com.client" >nul 2>nul
if errorlevel 1 (
  echo Instalando os pacotes que faltam ^(so na primeira vez^)...
  python -m pip install --disable-pip-version-check -q -r requirements-tela.txt
  if errorlevel 1 (
    echo.
    echo Nao consegui instalar os pacotes. Se a VPN bloquear, tente fora dela
    echo ou peca a TI para instalar: pandas, openpyxl e pywin32.
    pause
    exit /b 1
  )
)

start "" pythonw tela.py
