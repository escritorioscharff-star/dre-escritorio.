# Instalador do DRE do Escritório – instala TUDO o que o app precisa (Python incluído).
# Roda pelo INSTALAR.bat. Não pede senha de administrador: instala só para o usuário do Windows.
param([switch]$PausarNoErro, [switch]$NaoAbrir, [string]$Log)
$ErrorActionPreference = "Stop"
# O instalador .exe chama com -NaoAbrir -Log <arquivo> (janela escondida): o andamento vai para o arquivo
# e o .exe mostra o erro numa mensagem se o código de saída não for 0.
if ($Log) { Start-Transcript -Path $Log -Force | Out-Null }
trap {
    Write-Host ""; Write-Host "ERRO: $_" -ForegroundColor Red
    if ($Log) { try { Stop-Transcript | Out-Null } catch {} }
    if ($PausarNoErro) { Read-Host "Algo deu errado. Tire um print desta janela e aperte Enter" }
    exit 1
}
$ProgressPreference = "SilentlyContinue"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$Origem  = Split-Path -Parent $MyInvocation.MyCommand.Path
$Destino = Join-Path $env:LOCALAPPDATA "Programs\DRE-Escritorio"
$Nome    = "DRE do Escritório"
$Versao  = ((Get-Content (Join-Path $Origem "versao.py") -Raw) -replace '(?s).*VERSAO\s*=\s*"([^"]+)".*', '$1')

function Passo($t) { Write-Host ""; Write-Host "==> $t" -ForegroundColor Yellow }
function Ok($t)    { Write-Host "    $t" -ForegroundColor Green }

Write-Host "==============================================" -ForegroundColor DarkYellow
Write-Host "  $Nome  –  instalação (versão $Versao)"
Write-Host "  Ricardo Scharff Assessoria Contábil"
Write-Host "==============================================" -ForegroundColor DarkYellow

# ---------------------------------------------------------------- 1) Python
function Achar-Python {
    $cands = @()
    foreach ($v in "3.13", "3.12", "3.11", "3.10") {
        $p = Join-Path $env:LOCALAPPDATA ("Programs\Python\Python" + $v.Replace(".", "") + "\python.exe")
        if (Test-Path $p) { $cands += $p }
    }
    try { $r = & py -3 -c "import sys;print(sys.executable)" 2>$null; if ($LASTEXITCODE -eq 0 -and $r) { $cands += $r.Trim() } } catch {}
    try { $r = & python -c "import sys;print(sys.executable)" 2>$null; if ($LASTEXITCODE -eq 0 -and $r) { $cands += $r.Trim() } } catch {}
    foreach ($c in $cands) {
        if ($c -like "*WindowsApps*") { continue }      # atalho da Microsoft Store não serve
        try {
            $ok = & $c -c "import sys, tkinter; print(1 if sys.version_info >= (3, 10) else 0)" 2>$null
            if ($ok -and $ok.Trim() -eq "1") { return $c }
        } catch {}
    }
    return $null
}

Passo "Conferindo o Python"
$py = Achar-Python
if ($py) {
    Ok "Python encontrado: $py"
} else {
    Write-Host "    Python não encontrado. Instalando o Python 3.12 (pode levar alguns minutos)..."
    $instalado = $false
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        try {
            winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements | Out-Null
            $py = Achar-Python
            if ($py) { $instalado = $true }
        } catch {}
    }
    if (-not $instalado) {
        $url = "https://www.python.org/ftp/python/3.12.8/python-3.12.8-amd64.exe"
        $exe = Join-Path $env:TEMP "python-3.12.8-amd64.exe"
        Write-Host "    Baixando do python.org..."
        Invoke-WebRequest -Uri $url -OutFile $exe -UseBasicParsing
        Write-Host "    Instalando..."
        $p = Start-Process -FilePath $exe -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_launcher=1 Include_tcltk=1 Include_pip=1 Include_test=0" -Wait -PassThru
        if ($p.ExitCode -ne 0) { throw "O instalador do Python terminou com erro ($($p.ExitCode))." }
        $py = Achar-Python
    }
    if (-not $py) { throw "Não consegui instalar o Python. Instale pelo site python.org (marcando 'Add python.exe to PATH') e rode o INSTALAR.bat de novo." }
    Ok "Python instalado: $py"
}

# ---------------------------------------------------------------- 2) arquivos do app
if ((Resolve-Path $Origem).Path.TrimEnd('\') -ieq $Destino.TrimEnd('\')) {
    Ok "Arquivos do app já estão em $Destino"            # instalador .exe já copiou os arquivos
} else {
    Passo "Copiando o app para $Destino"
    Get-Process pythonw, DRE-Escritorio -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$Destino*" } | Stop-Process -Force -ErrorAction SilentlyContinue
    New-Item -ItemType Directory -Force -Path $Destino | Out-Null
    robocopy "$Origem" "$Destino" /E /XD .venv .git .github .anterior dist build saida __pycache__ /XF INSTALAR.bat instalar.ps1 Instalar-DRE-do-Escritorio.bat /NFL /NDL /NJH /NJS /NP | Out-Null
    if ($LASTEXITCODE -ge 8) { throw "Falha ao copiar os arquivos (robocopy $LASTEXITCODE)." }
    Ok "Arquivos copiados"
}

# ---------------------------------------------------------------- 3) ambiente e bibliotecas
Passo "Instalando as bibliotecas do app (pdfplumber, reportlab, openpyxl, pillow...)"
$venv = Join-Path $Destino ".venv"
if (-not (Test-Path (Join-Path $venv "Scripts\python.exe"))) { & $py -m venv $venv }
$vpy  = Join-Path $venv "Scripts\python.exe"
$vpyw = Join-Path $venv "Scripts\pythonw.exe"
& $vpy -m pip install --upgrade pip --quiet --disable-pip-version-check
$reqs = Get-Content (Join-Path $Destino "requirements.txt") | Where-Object { $_ -and $_ -notmatch "^\s*#" -and $_ -notmatch "pyinstaller" }
& $vpy -m pip install --quiet --disable-pip-version-check @reqs
if ($LASTEXITCODE -ne 0) { throw "Falha ao instalar as bibliotecas. Confira a internet e rode de novo." }
& $vpy -c "import pdfplumber, reportlab, openpyxl, PIL, tkinter, sqlite3"
if ($LASTEXITCODE -ne 0) { throw "As bibliotecas não ficaram completas. Rode o INSTALAR.bat de novo." }
Ok "Bibliotecas prontas"

# ---------------------------------------------------------------- 4) atalhos
Passo "Criando os atalhos"
$app   = Join-Path $Destino "app.py"
$icone = Join-Path $Destino "assets\icone.ico"
$sh = New-Object -ComObject WScript.Shell
$menu = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs"
$mesa = [Environment]::GetFolderPath("Desktop")
$atalhos = @((Join-Path $menu "$Nome.lnk"), (Join-Path $mesa "$Nome.lnk"))
foreach ($lnk in $atalhos) {
    $s = $sh.CreateShortcut($lnk)
    $s.TargetPath = $vpyw
    $s.Arguments = '"' + $app + '"'
    $s.WorkingDirectory = $Destino
    $s.IconLocation = $icone
    $s.Description = $Nome
    $s.Save()
}
Ok "Atalhos na Área de Trabalho e no Menu Iniciar"

# ---------------------------------------------------------------- 5) desinstalação
$des = Join-Path $Destino "Desinstalar.bat"
$linhas = @(
    "@echo off",
    "echo Desinstalando o DRE do Escritorio... (seus dados e backups NAO serao apagados)",
    "taskkill /im pythonw.exe /fi ""WINDOWTITLE eq DRE*"" /f >nul 2>&1",
    "del /f /q ""$($atalhos[0])"" >nul 2>&1",
    "del /f /q ""$($atalhos[1])"" >nul 2>&1",
    "reg delete ""HKCU\Software\Microsoft\Windows\CurrentVersion\Uninstall\DRE-Escritorio"" /f >nul 2>&1",
    "echo Pronto. Pode fechar esta janela.",
    "cd /d ""%TEMP%""",
    "(goto) 2>nul & rmdir /s /q ""$Destino"""
)
[IO.File]::WriteAllLines($des, $linhas, [Text.Encoding]::Default)
$k = "HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\DRE-Escritorio"
New-Item -Path $k -Force | Out-Null
Set-ItemProperty -Path $k -Name DisplayName -Value $Nome
Set-ItemProperty -Path $k -Name DisplayVersion -Value $Versao
Set-ItemProperty -Path $k -Name Publisher -Value "Ricardo Scharff Assessoria Contábil"
Set-ItemProperty -Path $k -Name DisplayIcon -Value $icone
Set-ItemProperty -Path $k -Name InstallLocation -Value $Destino
Set-ItemProperty -Path $k -Name UninstallString -Value ('"' + $des + '"')
New-ItemProperty -Path $k -Name NoModify -Value 1 -PropertyType DWord -Force | Out-Null
New-ItemProperty -Path $k -Name NoRepair -Value 1 -PropertyType DWord -Force | Out-Null

Write-Host ""
Write-Host "==============================================" -ForegroundColor DarkYellow
Write-Host "  Pronto! $Nome $Versao instalado." -ForegroundColor Green
Write-Host "  Abra pelo atalho na Área de Trabalho."
Write-Host "  Seus dados e backups continuam onde estavam."
Write-Host "==============================================" -ForegroundColor DarkYellow
if (-not $NaoAbrir) { Start-Process -FilePath $vpyw -ArgumentList ('"' + $app + '"') -WorkingDirectory $Destino }
if ($Log) { Stop-Transcript | Out-Null }
exit 0
