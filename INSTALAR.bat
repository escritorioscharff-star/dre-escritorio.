@echo off
chcp 65001 >nul
title Instalar - DRE do Escritorio
cd /d "%~dp0"
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0instalar.ps1"
if errorlevel 1 (
  echo.
  echo Algo deu errado. Tire um print desta janela e mande para o suporte.
)
echo.
pause
