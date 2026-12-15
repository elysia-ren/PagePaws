; 稿纸猫（PagePaws）Inno Setup 脚本（M5.1）
; 先运行 tools\Publish.ps1 生成 publish\app，再编译本脚本。
;
; 安装包本身保持精简（框架依赖）；目标机器缺少 .NET 10 Desktop Runtime 时，
; 安装程序会联网下载微软官方 Windows Desktop Runtime 安装包（校验 SHA256），
; 再以管理员授权静默安装运行时，之后继续安装本程序。

#define MyAppName "稿纸猫"
#define MyAppVersion "0.1.0"
#define MyAppPublisher "PagePaws"
#define MyAppExeName "PagePaws.exe"
#define SourceDir "..\publish\app"

; 更新运行时版本时同步修改以下三行（及 tools\README / 发布说明中的记录）。当前为 .NET 10.0.16。
#define DotNetVersion "10.0.16"
#define DotNetUrl "https://builds.dotnet.microsoft.com/dotnet/WindowsDesktop/10.0.16/windowsdesktop-runtime-10.0.16-win-x64.exe"
#define DotNetSha256 "cb64d47d25e65b95d9a33acacabc8742bf432db2cc687e0642765566fc3a3fd3"
#define DotNetFileName "windowsdesktop-runtime-10.0.16-win-x64.exe"

[Setup]
AppId={{D6B5A0F4-4F7E-4D0A-9C3B-2A1E5B7C9D10}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppPublisher={#MyAppPublisher}
DefaultDirName={autopf}\DocBatchMaster
DefaultGroupName={#MyAppName}
DisableProgramGroupPage=yes
OutputBaseFilename=PagePaws-Setup-{#MyAppVersion}
Compression=lzma2
SolidCompression=yes
ArchitecturesInstallIn64BitMode=x64compatible
PrivilegesRequired=lowest
SetupIconFile=..\src\DocBatchMaster.UI\Resources\app.ico
UninstallDisplayIcon={app}\{#MyAppExeName}
WizardStyle=modern dynamic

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
Type: filesandordirs; Name: "{localappdata}\PagePaws"

[Code]
var
  DownloadPage: TDownloadWizardPage;
  DotNetNeedsRestart: Boolean;

// 检测本机是否已安装 .NET 10 Desktop Runtime（WindowsDesktop.App 10.x）。
// Inno Setup 是 32 位进程，HKLM\SOFTWARE 会被系统重定向到 WOW6432Node，
// 官方 .NET 安装器把版本写在 32 位视图；同时检查 HKCU 以覆盖按用户安装的情况。
function IsDotNet10DesktopInstalled: Boolean;
var
  Names: TArrayOfString;
  I: Integer;
  Key: String;
begin
  Result := False;
#ifdef DBM_FORCE_DOWNLOAD
  // 仅用于构建测试：强制走“缺少运行时”分支
  Exit;
#endif
  Key := 'SOFTWARE\dotnet\Setup\InstalledVersions\x64\sharedfx\Microsoft.WindowsDesktop.App';
  // 安装器启用 64 位安装模式后，HKLM/HKCU 的默认视图不一定是 32 位视图，
  // 官方 .NET 安装器通常把 x64 运行时版本写在 32 位视图（WOW6432Node）。
  // 这里显式检查 32 位/64 位视图下的 HKLM 与 HKCU。
  if RegGetValueNames(HKLM32, Key, Names) then
  begin
    for I := 0 to GetArrayLength(Names) - 1 do
    begin
      if Pos('10.', Names[I]) = 1 then
      begin
        Result := True;
        Exit;
      end;
    end;
  end;
  if RegGetValueNames(HKLM64, Key, Names) then
  begin
    for I := 0 to GetArrayLength(Names) - 1 do
    begin
      if Pos('10.', Names[I]) = 1 then
      begin
        Result := True;
        Exit;
      end;
    end;
  end;
  if RegGetValueNames(HKCU32, Key, Names) then
  begin
    for I := 0 to GetArrayLength(Names) - 1 do
    begin
      if Pos('10.', Names[I]) = 1 then
      begin
        Result := True;
        Exit;
      end;
    end;
  end;
  if RegGetValueNames(HKCU64, Key, Names) then
  begin
    for I := 0 to GetArrayLength(Names) - 1 do
    begin
      if Pos('10.', Names[I]) = 1 then
      begin
        Result := True;
        Exit;
      end;
    end;
  end;
end;

procedure InitializeWizard;
begin
  DownloadPage := CreateDownloadPage(
    '缺少 .NET 10 Desktop Runtime',
    '本程序需要 Microsoft .NET 10 Desktop Runtime（x64）。安装程序将自动联网下载并安装（约 58 MB），安装运行时会出现管理员授权提示。',
    nil);
  DownloadPage.ShowBaseNameInsteadOfUrl := True;
end;

function NextButtonClick(CurPageID: Integer): Boolean;
var
  RuntimeInstaller: String;
  ResultCode: Integer;
  Error: String;
begin
  Result := True;
  if CurPageID <> wpReady then Exit;

  if IsDotNet10DesktopInstalled then
  begin
    Log('已检测到 .NET 10 Desktop Runtime 10.x，无需下载。');
    Exit;
  end;

  Log('未检测到 .NET 10 Desktop Runtime，开始下载 ' + '{#DotNetUrl}');
  RuntimeInstaller := ExpandConstant('{tmp}\{#DotNetFileName}');
  DownloadPage.Clear;
  DownloadPage.Add('{#DotNetUrl}', '{#DotNetFileName}', '{#DotNetSha256}');
  DownloadPage.Show;
  try
    try
      DownloadPage.Download;
    except
      if DownloadPage.AbortedByUser then
        Log('用户取消下载 .NET 10 Desktop Runtime。')
      else
      begin
        Error := Format('%s: %s', [DownloadPage.LastBaseNameOrUrl, GetExceptionMessage]);
        Log('下载 .NET 10 Desktop Runtime 失败：' + Error);
        SuppressibleMsgBox(
          '下载 .NET 10 Desktop Runtime 失败：' + Error + #13#10#13#10 +
          '请检查网络后重试，或手动安装：' + #13#10 + '{#DotNetUrl}',
          mbCriticalError, MB_OK, IDOK);
      end;
      Result := False;
      Exit;
    end;
  finally
    DownloadPage.Hide;
  end;
  Log('已下载 .NET 10 Desktop Runtime：' + RuntimeInstaller);

#ifdef DBM_SKIP_RUNTIME_INSTALL
  // 仅用于构建测试：验证下载/校验路径，不实际启动运行时安装程序
  Log('测试模式：跳过实际运行 .NET 10 Desktop Runtime 安装程序。');
#else
  Log('启动 .NET 10 Desktop Runtime 安装程序（需要管理员授权）。');
  if not ShellExec('runas', RuntimeInstaller, '/install /quiet /norestart', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    Log('无法启动 .NET 10 Desktop Runtime 安装程序，退出码：' + IntToStr(ResultCode));
    SuppressibleMsgBox(
      '无法启动 .NET 10 Desktop Runtime 安装程序（可能取消了管理员授权）。' + #13#10 +
      '请以管理员身份重新运行本安装包，或手动安装：' + #13#10 + '{#DotNetUrl}',
      mbCriticalError, MB_OK, IDOK);
    Result := False;
    Exit;
  end;
  Log(' .NET 10 Desktop Runtime 安装程序退出码：' + IntToStr(ResultCode));
  if (ResultCode <> 0) and (ResultCode <> 1638) and (ResultCode <> 1641) and (ResultCode <> 3010) then
  begin
    SuppressibleMsgBox(
      '安装 .NET 10 Desktop Runtime 失败（退出码 ' + IntToStr(ResultCode) + '）。' + #13#10 +
      '请手动安装后再运行本安装包：' + #13#10 + '{#DotNetUrl}',
      mbCriticalError, MB_OK, IDOK);
    Result := False;
    Exit;
  end;
  if (ResultCode = 3010) or (ResultCode = 1641) then
    DotNetNeedsRestart := True;

  if not IsDotNet10DesktopInstalled then
  begin
    Log(' .NET 10 Desktop Runtime 安装后仍未检测到 10.x。');
    SuppressibleMsgBox(
      '安装程序未能检测到 .NET 10 Desktop Runtime 10.x。' + #13#10 +
      '如果提示需要重启，请重启电脑后再运行本安装包；否则请手动安装：' + #13#10 + '{#DotNetUrl}',
      mbCriticalError, MB_OK, IDOK);
    Result := False;
    Exit;
  end;
  Log('已检测到 .NET 10 Desktop Runtime 10.x，继续安装本程序。');
#endif
end;

function NeedRestart(): Boolean;
begin
  Result := DotNetNeedsRestart;
end;
