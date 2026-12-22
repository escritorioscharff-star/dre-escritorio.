@echo off
chcp 65001 >nul
title Instalar - DRE do Escritorio
echo Baixando a versao mais nova do DRE do Escritorio (GitHub)...
set "DRE_TMP=%TEMP%\DRE-Escritorio-instalador"
if exist "%DRE_TMP%" rmdir /s /q "%DRE_TMP%"
mkdir "%DRE_TMP%"
powershell -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $ProgressPreference='SilentlyContinue'; [Net.ServicePointManager]::SecurityProtocol=[Net.SecurityProtocolType]::Tls12; $t=$env:DRE_TMP; Invoke-WebRequest -UseBasicParsing -Uri 'https://codeload.github.com/escritorioscharff-star/dre-escritorio./zip/refs/heads/main' -OutFile (Join-Path $t 'app.zip'); Expand-Archive -LiteralPath (Join-Path $t 'app.zip') -DestinationPath $t -Force; $d=Get-ChildItem $t -Directory | Where-Object { Test-Path (Join-Path $_.FullName 'instalar.ps1') } | Select-Object -First 1; if (-not $d) { throw 'Pacote baixado sem o instalador.' }; & (Join-Path $d.FullName 'instalar.ps1')"
if errorlevel 1 (
  echo.
  echo Algo deu errado. Confira a internet e tire um print desta janela.
)
rmdir /s /q "%DRE_TMP%" >nul 2>&1
echo.
pause
