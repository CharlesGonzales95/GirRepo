; ============================================================
; ЭлектрикСмета — скрипт установщика Inno Setup
; Собирается в Inno Setup 6.3+ (jrsoftware.org/isdl.php)
; Структура папки перед сборкой:
;   app.py, requirements.txt, start.bat, electric_smeta.ico
;   redist\python-3.13.13-amd64.exe   (установщик Python с python.org)
; ============================================================

[Setup]
AppId={{6B2F1A9E-4C3D-4E8F-9A1B-7D5C0E2F8A46}
AppName=ЭлектрикСмета
AppVersion=1.0
AppPublisher=OOO Soda
AppCopyright=© 2026 OOO Soda
DefaultDirName={localappdata}\Programs\ElectrikSmeta
DisableProgramGroupPage=yes
OutputDir=Output
OutputBaseFilename=ElectrikSmeta_Setup_V1.0
SetupIconFile=electric_smeta.ico
UninstallDisplayIcon={app}\electric_smeta.ico
Compression=lzma2
SolidCompression=yes
PrivilegesRequired=lowest
WizardStyle=modern

[Tasks]
Name: "desktopicon"; Description: "Создать ярлык на рабочем столе"; \
    GroupDescription: "Дополнительные значки:"

[Files]
; Установщик Python кладётся во временную папку и запускается офлайн
Source: "redist\python-3.13.13-amd64.exe"; DestDir: "{tmp}"; Flags: deleteafterinstall
Source: "app.py"; DestDir: "{app}"; Flags: ignoreversion
Source: "requirements.txt"; DestDir: "{app}"; Flags: ignoreversion
Source: "start.bat"; DestDir: "{app}"; Flags: ignoreversion
Source: "electric_smeta.ico"; DestDir: "{app}"; Flags: ignoreversion

[Icons]
Name: "{autoprograms}\ЭлектрикСмета"; Filename: "{app}\start.bat"; \
    IconFilename: "{app}\electric_smeta.ico"
Name: "{autodesktop}\ЭлектрикСмета"; Filename: "{app}\start.bat"; \
    IconFilename: "{app}\electric_smeta.ico"; Tasks: desktopicon

[Run]
; Python 3.13.13 ставится тихо и без прав администратора.
; /passive показывает окно с прогрессом — установщик не выглядит зависшим.
Filename: "{tmp}\python-3.13.13-amd64.exe"; \
    Parameters: "/passive InstallAllUsers=0 PrependPath=1 Include_test=0 Shortcuts=0"; \
    Check: not Python313Installed; Flags: waituntilterminated
Filename: "{app}\start.bat"; Description: "Запустить ЭлектрикСмета"; \
    Flags: postinstall nowait skipifsilent

[UninstallDelete]
Type: filesandordirs; Name: "{app}"

[Code]
// Проверяет, установлен ли уже Python 3.13 (per-user или общесистемный)
function Python313Installed: Boolean;
var Path: string;
begin
    Result :=
      RegQueryStringValue(HKCU, 'Software\Python\PythonCore\3.13\InstallPath', '', Path) or
      RegQueryStringValue(HKLM, 'Software\Python\PythonCore\3.13\InstallPath', '', Path) or
      RegQueryStringValue(HKLM64, 'Software\Python\PythonCore\3.13\InstallPath', '', Path);
end;
