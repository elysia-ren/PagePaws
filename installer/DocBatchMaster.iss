; 全能文档批处理工具箱 Inno Setup 脚本（M5.1）
; 先运行 tools\Publish.ps1 生成 publish\app，再编译本脚本。

#define MyAppName "全能文档批处理工具箱"
#define MyAppVersion "0.1.0"
#define MyAppPublisher "DocBatchMaster"
#define MyAppExeName "DocBatchMaster.UI.exe"
#define SourceDir "..\publish\app"

[Setup]
AppId={{D6B5A0F4-4F7E-4D0A-9C3B-2A1E5B7C9D10}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\DocBatchMaster
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputBaseFilename=DocBatchMaster-Setup-{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest
UninstallDisplayIcon={app}\{#MyAppExeName}
WizardStyle=modern

[Languages]
Name: "english"; MessagesFile: "compiler:Default.isl"

[Tasks]
Name: "desktopicon"; Description: "创建桌面快捷方式"; GroupDescription: "附加任务:"

[Files]
Source: "{#SourceDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\使用说明"; Filename: "{app}\使用说明.md"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "启动 {#MyAppName}"; Flags: nowait postinstall skipifsilent

[UninstallDelete]
; 卸载时清理日志与设置（输出目录里的处理结果不动）
Type: filesandordirs; Name: "{localappdata}\DocBatchMaster"
