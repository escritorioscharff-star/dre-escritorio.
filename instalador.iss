; Instalador .exe do DRE do Escritório (montado pelo GitHub Actions, ver .github/workflows/instalador.yml)
#ifndef Versao
  #define Versao "0.0.0"
#endif

[Setup]
AppId={{EEDD70DA-9EFD-403A-9F20-2231E7956C84}
AppName=DRE do Escritório
AppVersion={#Versao}
AppVerName=DRE do Escritório {#Versao}
AppPublisher=Ricardo Scharff Assessoria Contábil
DefaultDirName={localappdata}\Programs\DRE-Escritorio
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
Uninstallable=no
OutputDir=saida
OutputBaseFilename=DRE-Escritorio-Instalador-{#Versao}
SetupIconFile=assets\icone.ico
WizardStyle=modern
Compression=lzma2
SolidCompression=yes
CloseApplications=yes
ShowLanguageDialog=no

[Languages]
Name: "pt"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Messages]
pt.WelcomeLabel2=Este assistente vai instalar o DRE do Escritório {#Versao} neste computador.%n%nSe o Python não estiver instalado, ele é instalado junto (precisa de internet). Seus dados, logins e backups não são apagados.

[Files]
Source: "*"; DestDir: "{app}"; Excludes: ".git\*,.github\*,.venv\*,__pycache__\*,saida\*,dist\*,build\*,*.pyc,Instalar-DRE-do-Escritorio.bat,INSTALAR.bat,instalador.iss"; Flags: recursesubdirs ignoreversion

[Run]
Filename: "powershell.exe"; Parameters: "-NoProfile -ExecutionPolicy Bypass -Command ""try {{ & '{app}\instalar.ps1' }} catch {{ Write-Host $_ -ForegroundColor Red; Read-Host 'Algo deu errado. Tire um print desta janela e aperte Enter'; exit 1 }"""; StatusMsg: "Instalando o Python e as bibliotecas do app (pode levar alguns minutos)..."; Flags: waituntilterminated
