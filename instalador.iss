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
pt.FinishedLabel=O DRE do Escritório foi instalado. Ele fica na Área de Trabalho e no Menu Iniciar, e se atualiza sozinho quando sair versão nova.

[Files]
Source: "*"; DestDir: "{app}"; Excludes: ".git\*,.github\*,.venv\*,__pycache__\*,saida\*,dist\*,build\*,*.pyc,Instalar-DRE-do-Escritorio.bat,INSTALAR.bat,instalador.iss"; Flags: recursesubdirs ignoreversion

[Run]
Filename: "{app}\.venv\Scripts\pythonw.exe"; Parameters: """{app}\app.py"""; WorkingDir: "{app}"; Description: "Abrir o DRE do Escritório"; Flags: postinstall nowait skipifsilent

[Code]
// Depois de copiar os arquivos, instala o Python (se faltar), as bibliotecas e os atalhos
// com a janela do PowerShell escondida; o andamento aparece na própria tela do instalador.
procedure CurStepChanged(CurStep: TSetupStep);
var
  ResultCode: Integer;
  Log: String;
begin
  if CurStep = ssPostInstall then
  begin
    Log := ExpandConstant('{app}\instalacao.log');
    WizardForm.StatusLabel.Caption := 'Instalando o Python e as bibliotecas do app. Pode levar alguns minutos, não feche esta janela...';
    WizardForm.FilenameLabel.Caption := '';
    WizardForm.ProgressGauge.Style := npbstMarquee;
    if not Exec('powershell.exe',
        '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' + ExpandConstant('{app}\instalar.ps1') + '" -NaoAbrir -Log "' + Log + '"',
        ExpandConstant('{app}'), SW_HIDE, ewWaitUntilTerminated, ResultCode) or (ResultCode <> 0) then
      MsgBox('Não foi possível concluir a instalação do Python e das bibliotecas do app.' + #13#10#13#10 +
             'Confira a internet e rode o instalador de novo. Se continuar, mande para o suporte o arquivo:' + #13#10 + Log,
             mbError, MB_OK);
    WizardForm.ProgressGauge.Style := npbstNormal;
  end;
end;
