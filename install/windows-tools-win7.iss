; WindowsTools Win7 安装包脚本（32 位程序，兼容 Win7 SP1+）
; 用 Inno Setup 6 编译（Inno 7 已不支持 Win7）：
;   install\windows-tools-win7.iss

#define MyAppName "WindowsTools"
#define MyAppVersion "0.1.1"
#define MyAppExeName "WindowsTools.exe"

[Setup]
AppId={{8F2C4A1E-6B3D-4E9A-9C7B-1D5A0F8E2C31}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion} (Win7)
DefaultDirName={autopf}\{#MyAppName}
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputDir=..\release
OutputBaseFilename=WindowsTools-Win7-{#MyAppVersion}-setup
Compression=lzma2/max
SolidCompression=yes
WizardStyle=classic
UninstallDisplayIcon={app}\{#MyAppExeName}
SetupIconFile=..\build\app.ico

[Languages]
Name: "chinesesimplified"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
Source: "..\dist-win7\WindowsTools\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#MyAppName}}"; Flags: nowait postinstall skipifsilent
