; Скрипт инсталлятора Windows (Inno Setup 6) для GostGUAP Report
; Сборка из build_exe.ps1:
;   ISCC.exe /DMyAppVersion=<версия> installer\GostGUAP_Report.iss
;
; Важно:
; - Установка выполняется без прав администратора (PrivilegesRequired=lowest)
;   в {autopf}\GostGUAP Report (%LOCALAPPDATA%\Programs\GostGUAP Report),
;   чтобы подпапка data\ рядом с GostGUAP_Report.exe оставалась доступной для записи.
; - Деинсталлятор удаляет только файлы, установленные инсталлятором: пользовательская
;   папка data\ (пресеты, профили, кэш) сохраняется при обновлении и удалении.

#ifndef MyAppVersion
  #define MyAppVersion "2.1.0"
#endif

#define MyAppName "GostGUAP Report"
#define MyAppPublisher "GostGUAP Report"
#define MyAppURL "https://github.com/wanglean17/GostGUAP_Report"
#define MyAppExeName "GostGUAP_Report.exe"
#define MyAppAssocExt ".gostrep"
#define MyAppAssocKey "GostGUAPReport.Project"
#define MyAppAssocName "Проект GostGUAP Report"

[Setup]
AppId={{B4E7A91C-5E2D-4C8B-9A31-7F6D2E4B8A10}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}/issues
AppUpdatesURL={#MyAppURL}/releases
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible
ChangesAssociations=yes
OutputDir=..\dist
OutputBaseFilename=GostGUAP_Report-v{#MyAppVersion}-win64-Setup
SetupIconFile=..\assets\icons\app_icon.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
Compression=lzma2/max
SolidCompression=yes
WizardStyle=modern
CloseApplications=yes

[Languages]
Name: "russian"; MessagesFile: "compiler:Languages\Russian.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked
Name: "associate"; Description: "{cm:AssocFileExtension,{#MyAppName},{#MyAppAssocExt}}"; GroupDescription: "{cm:AdditionalIcons}"

[Files]
Source: "..\dist\GostGUAP_Report\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "..\assets\icons\gostrep_file.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; WorkingDir: "{app}"; Tasks: desktopicon

[Registry]
; Ассоциация файлов .gostrep в ветке текущего пользователя (без прав администратора)
Root: HKCU; Subkey: "Software\Classes\{#MyAppAssocExt}"; ValueType: string; ValueName: ""; ValueData: "{#MyAppAssocKey}"; Flags: uninsdeletevalue; Tasks: associate
Root: HKCU; Subkey: "Software\Classes\{#MyAppAssocExt}\OpenWithProgids"; ValueType: string; ValueName: "{#MyAppAssocKey}"; ValueData: ""; Flags: uninsdeletevalue; Tasks: associate
Root: HKCU; Subkey: "Software\Classes\{#MyAppAssocKey}"; ValueType: string; ValueName: ""; ValueData: "{#MyAppAssocName}"; Flags: uninsdeletekey; Tasks: associate
Root: HKCU; Subkey: "Software\Classes\{#MyAppAssocKey}\DefaultIcon"; ValueType: string; ValueName: ""; ValueData: "{app}\gostrep_file.ico,0"; Tasks: associate
Root: HKCU; Subkey: "Software\Classes\{#MyAppAssocKey}\shell\open\command"; ValueType: string; ValueName: ""; ValueData: """{app}\{#MyAppExeName}"" ""%1"""; Tasks: associate

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
