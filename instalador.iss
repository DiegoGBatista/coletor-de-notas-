; Instalador do Coletor de Notas Fiscais — compile com o Inno Setup 6
#define MyAppName "Coletor de Notas Fiscais"
#define MyAppVersion "3.7"
#define MyAppExeName "Coletor de Notas Fiscais.exe"

[Setup]
; Mesmo AppId das versões 3.0/3.4 para atualizar a instalação existente sem duplicar.
AppId={{C8E3A4B2-1234-4567-89AB-CDEF12345678}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher=Automação 2000
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
OutputDir=Output
OutputBaseFilename=Coletor_de_Notas_Fiscais_Setup
SetupIconFile=icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
ArchitecturesInstallIn64BitMode=x64compatible
; o programa cria este mutex ao abrir; assim o instalador percebe que ele está aberto
AppMutex=ColetorNotasFiscaisMutex
CloseApplications=yes

[Languages]
Name: "brazilianportuguese"; MessagesFile: "compiler:Languages\BrazilianPortuguese.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"

[InstallDelete]
Type: files; Name: "{app}\Coletor_de_Notas_Fiscais.exe"

[Files]
Source: "dist\Coletor de Notas Fiscais\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#MyAppName}}"; Flags: nowait postinstall skipifsilent
