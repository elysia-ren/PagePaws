; 稿纸猫（PagePaws）Inno Setup 脚本（M5.1）
; 先运行 tools\Publish.ps1 生成 publish\app，再编译本脚本。
;
; 安装包本身保持精简（框架依赖）；目标机器缺少 .NET 10 Desktop Runtime 时，
; 安装程序会按顺序尝试多个下载源（校验 SHA256）；某个源失败或速度过低会自动切换，
; 再用管理员授权静默安装运行时，之后继续安装本程序。

#define MyAppName "稿纸猫"
#define MyAppVersion "0.3.8"
#define MyAppPublisher "PagePaws"
#define MyAppExeName "PagePaws.exe"
#define SourceDir "..\publish\app"

; 更新运行时版本时同步修改（及 tools\README / 发布说明中的记录）。当前为 .NET 10.0.16。
; 两个位数都要：界面（PagePaws.exe）与 EngineHost.x64.exe 是 64 位，调用 Microsoft Word；
; EngineHost.x86.exe 是 32 位，调用 WPS Writer 的 32 位 COM 接口。缺哪个位数就装哪个。
#define DotNetVersion "10.0.16"
#define DotNetSha256X64 "cb64d47d25e65b95d9a33acacabc8742bf432db2cc687e0642765566fc3a3fd3"
#define DotNetSha256X86 "4c2f5f103cabe571433fd5dea6e8bea2bb7a9128580d4f379cd1cbe5c4e7c1a6"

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
  SpeedCheckEnabled: Boolean;
  SlowAbort: Boolean;
  UserAborted: Boolean;
  DownloadStartTick: DWORD;
  LastSampleTick: DWORD;
  LastSampleBytes: Int64;
  MinSpeedKbps: Integer;

function GetTickCount: DWORD; external 'GetTickCount@kernel32.dll stdcall';

// 检测某一位数的 .NET 10 Desktop Runtime（WindowsDesktop.App 10.x）是否已安装。
// Arch 取 'x64' 或 'x86'：界面与 EngineHost.x64 需要 x64，EngineHost.x86 需要 x86。
// Inno Setup 是 32 位进程，HKLM\SOFTWARE 会被系统重定向到 WOW6432Node，
// 官方 .NET 安装器把版本写在 32 位视图；这里仍然四个视图都查，同时覆盖 HKCU 的免管理员安装。
function IsDotNet10DesktopInstalled(Arch: String): Boolean;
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
  Key := 'SOFTWARE\dotnet\Setup\InstalledVersions\' + Arch + '\sharedfx\Microsoft.WindowsDesktop.App';
  if RegGetValueNames(HKLM32, Key, Names) or RegGetValueNames(HKLM64, Key, Names)
     or RegGetValueNames(HKCU32, Key, Names) or RegGetValueNames(HKCU64, Key, Names) then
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

// 还缺哪个位数的运行时（'x64'、'x86'，都缺时是 'x64 x86'；都装了是空串）。
function MissingArchs: String;
begin
  Result := '';
  if not IsDotNet10DesktopInstalled('x64') then Result := Result + 'x64 ';
  if not IsDotNet10DesktopInstalled('x86') then Result := Result + 'x86 ';
end;

// 缺的位数在界面上怎么说。
function MissingArchsText: String;
var
  Missing: String;
begin
  Missing := MissingArchs;
  if Missing = 'x64 ' then Result := 'x64'
  else if Missing = 'x86 ' then Result := 'x86'
  else if Missing = 'x64 x86 ' then Result := 'x64 与 x86'
  else Result := '';
end;

function SourceCount: Integer;
begin
  Result := 5;
end;

// 每个位数的下载地址：同一组镜像源，只换文件名里的位数。
function SourceUrl(Arch: String; Index: Integer): String;
begin
  case Index of
    0:
#ifdef DBM_TEST_SLOW_SOURCE
      // 仅用于构建测试：第一个源指向本机慢速测试服务器，验证速度过低时的自动切换
      Result := 'http://127.0.0.1:8799/slow-runtime-' + Arch + '.exe';
#else
      Result := 'http://x.newlifex.com/dotNet/{#DotNetVersion}/windowsdesktop-runtime-{#DotNetVersion}-win-' + Arch + '.exe';
#endif
    1: Result := 'https://builds.dotnet.microsoft.com/dotnet/WindowsDesktop/{#DotNetVersion}/windowsdesktop-runtime-{#DotNetVersion}-win-' + Arch + '.exe';
    2: Result := 'https://dotnetcli.azureedge.net/dotnet/WindowsDesktop/{#DotNetVersion}/windowsdesktop-runtime-{#DotNetVersion}-win-' + Arch + '.exe';
    3: Result := 'https://dotnetcli.blob.core.windows.net/dotnet/WindowsDesktop/{#DotNetVersion}/windowsdesktop-runtime-{#DotNetVersion}-win-' + Arch + '.exe';
    4: Result := 'https://github.com/elysia-ren/PagePaws/releases/download/v{#MyAppVersion}/windowsdesktop-runtime-{#DotNetVersion}-win-' + Arch + '.exe';
  else
    Result := '';
  end;
end;

function SourceSha256(Arch: String): String;
begin
  if Arch = 'x86' then Result := '{#DotNetSha256X86}' else Result := '{#DotNetSha256X64}';
end;

function RuntimeFileName(Arch: String): String;
begin
  Result := 'windowsdesktop-runtime-{#DotNetVersion}-win-' + Arch + '.exe';
end;

// 手动安装时给用户看的链接（每个缺的位数一行）。
function ManualInstallHint: String;
var
  Archs: TStringList;
  I: Integer;
begin
  Result := '';
  Archs := TStringList.Create;
  try
    if Pos('x64', MissingArchs) > 0 then Archs.Add(SourceUrl('x64', 1));
    if Pos('x86', MissingArchs) > 0 then Archs.Add(SourceUrl('x86', 1));
    for I := 0 to Archs.Count - 1 do Result := Result + Archs[I] + #13#10;
  finally
    Archs.Free;
  end;
end;

function SourceLabel(Index: Integer): String;
begin
  case Index of
    0: Result := 'NewLife 国内镜像';
    1: Result := 'Microsoft 官方主源';
    2: Result := 'Microsoft Azure CDN';
    3: Result := 'Microsoft Azure Blob';
    4: Result := 'GitHub Release 备用源';
  else
    Result := '';
  end;
end;

// 下载进度回调：每 3 秒计算一次速度，低于阈值时返回 False 中止当前源下载。
function OnDownloadProgress(const Url, FileName: String; const Progress, ProgressMax: Int64): Boolean;
var
  NowTick: DWORD;
  ElapsedMs: Int64;
  BytesInWindow: Int64;
  SpeedKbps: Integer;
begin
  Result := True;
  if not SpeedCheckEnabled then Exit;
  NowTick := GetTickCount;

  if LastSampleTick = 0 then
  begin
    ElapsedMs := NowTick - DownloadStartTick;
    if (Progress > 0) and (ElapsedMs >= 8000) then
    begin
      SpeedKbps := Integer((Progress div 1024) * 1000 div ElapsedMs);
      if SpeedKbps < MinSpeedKbps then
      begin
        SlowAbort := True;
        Log(Format('初始下载速度过低：%d KB/s（低于 %d KB/s），放弃当前下载源并切换。', [SpeedKbps, MinSpeedKbps]));
        Result := False;
        Exit;
      end;
    end;
    LastSampleTick := NowTick;
    LastSampleBytes := Progress;
    Exit;
  end;

  if (NowTick < LastSampleTick) or (Progress < LastSampleBytes) then
  begin
    LastSampleTick := NowTick;
    LastSampleBytes := Progress;
    Exit;
  end;

  ElapsedMs := NowTick - LastSampleTick;
  if ElapsedMs < 3000 then Exit;

  BytesInWindow := Progress - LastSampleBytes;
  SpeedKbps := Integer((BytesInWindow div 1024) * 1000 div ElapsedMs);
  LastSampleTick := NowTick;
  LastSampleBytes := Progress;
  if SpeedKbps < MinSpeedKbps then
  begin
    SlowAbort := True;
    Log(Format('下载速度过低：%d KB/s（低于 %d KB/s），放弃当前下载源并切换。', [SpeedKbps, MinSpeedKbps]));
    Result := False;
  end;
end;

// 从第 Index 个源下载一次。返回 True 表示下载成功（已校验 SHA256）。
function TryDownloadFrom(Arch: String; Index: Integer; EnforceSpeed: Boolean): Boolean;
var
  RuntimeInstaller: String;
  Url: String;
  SourceName: String;
begin
  Result := False;
  Url := SourceUrl(Arch, Index);
  SourceName := SourceLabel(Index) + '（' + Arch + '）';
  RuntimeInstaller := ExpandConstant('{tmp}\') + RuntimeFileName(Arch);
  DeleteFile(RuntimeInstaller);

  DownloadPage.Clear;
  DownloadPage.Add(Url, RuntimeFileName(Arch), SourceSha256(Arch));
  SpeedCheckEnabled := EnforceSpeed;
  SlowAbort := False;
  LastSampleTick := 0;
  LastSampleBytes := 0;
  DownloadStartTick := GetTickCount;
  Log('尝试下载源 [' + SourceName + ']：' + Url);

  DownloadPage.Show;
  try
    try
      DownloadPage.Download;
      Result := True;
      Log('下载成功 [' + SourceName + ']。');
    except
      if DownloadPage.AbortedByUser then
      begin
        UserAborted := True;
        Log('下载被取消。');
      end
      else if SlowAbort then
        Log('已放弃下载源 [' + SourceName + ']：速度过低。')
      else
        Log('下载源 [' + SourceName + '] 失败：' + GetExceptionMessage);
    end;
  finally
    SpeedCheckEnabled := False;
    DownloadPage.Hide;
  end;
end;

procedure InitializeWizard;
begin
  MinSpeedKbps := 80;
  DownloadPage := CreateDownloadPage(
    '缺少 .NET 10 Desktop Runtime',
    '本程序需要 Microsoft .NET 10 Desktop Runtime（x64 用于界面与 Word 引擎宿主，x86 用于 WPS 引擎宿主）。安装程序会按需自动从多个下载源依次尝试（下载慢或失败会自动切换），安装运行时时会出现管理员授权提示。',
    @OnDownloadProgress);
  DownloadPage.ShowBaseNameInsteadOfUrl := True;
end;

// 下载并安装某一个位数的运行时。返回 True 表示该位数现在可用（已装或刚装好）。
function EnsureRuntime(Arch: String): Boolean;
var
  RuntimeInstaller: String;
  ResultCode: Integer;
  Error: String;
  I: Integer;
  Downloaded: Boolean;
begin
  Result := False;
  if IsDotNet10DesktopInstalled(Arch) then
  begin
    Log('已检测到 .NET 10 Desktop Runtime 10.x（' + Arch + '），无需下载。');
    Result := True;
    Exit;
  end;

  Log('未检测到 .NET 10 Desktop Runtime（' + Arch + '），开始按顺序尝试多个下载源。');
  UserAborted := False;
  Downloaded := False;
  for I := 0 to SourceCount - 1 do
  begin
    if TryDownloadFrom(Arch, I, True) then
    begin
      Downloaded := True;
      Break;
    end;
    if UserAborted then Break;
  end;
  if (not Downloaded) and (not UserAborted) then
  begin
    Log('带速度检查的下载均未成功，开始不限速重试全部下载源（' + Arch + '）。');
    for I := 0 to SourceCount - 1 do
    begin
      if TryDownloadFrom(Arch, I, False) then
      begin
        Downloaded := True;
        Break;
      end;
      if UserAborted then Break;
    end;
  end;

  if UserAborted then Exit;
  if not Downloaded then
  begin
    Error := '无法下载 .NET 10 Desktop Runtime（' + Arch + '），以下下载源都失败了：' + #13#10 + #13#10;
    for I := 0 to SourceCount - 1 do
      Error := Error + '  ' + SourceUrl(Arch, I) + #13#10;
    Error := Error + #13#10 + '请检查网络后重试，或手动下载运行时安装包后安装，再重新运行本安装包：' + #13#10 + ManualInstallHint;
    SuppressibleMsgBox(Error, mbCriticalError, MB_OK, IDOK);
    Exit;
  end;

  RuntimeInstaller := ExpandConstant('{tmp}\') + RuntimeFileName(Arch);
  Log('已下载 .NET 10 Desktop Runtime（' + Arch + '）：' + RuntimeInstaller);

#ifdef DBM_SKIP_RUNTIME_INSTALL
  // 仅用于构建测试：验证下载/校验路径，不实际启动运行时安装程序
  Log('测试模式：跳过实际运行 .NET 10 Desktop Runtime 安装程序（' + Arch + '）。');
  Result := True;
#else
  Log('启动 .NET 10 Desktop Runtime 安装程序（' + Arch + '，需要管理员授权）。');
  if not ShellExec('runas', RuntimeInstaller, '/install /quiet /norestart', '', SW_HIDE, ewWaitUntilTerminated, ResultCode) then
  begin
    Log('无法启动 .NET 10 Desktop Runtime 安装程序（' + Arch + '），退出码：' + IntToStr(ResultCode));
    SuppressibleMsgBox(
      '无法启动 .NET 10 Desktop Runtime 安装程序（' + Arch + '，可能取消了管理员授权）。' + #13#10 +
      '请以管理员身份重新运行本安装包，或手动安装：' + #13#10 + ManualInstallHint,
      mbCriticalError, MB_OK, IDOK);
    Exit;
  end;
  Log(' .NET 10 Desktop Runtime 安装程序（' + Arch + '）退出码：' + IntToStr(ResultCode));
  if (ResultCode <> 0) and (ResultCode <> 1638) and (ResultCode <> 1641) and (ResultCode <> 3010) then
  begin
    SuppressibleMsgBox(
      '安装 .NET 10 Desktop Runtime（' + Arch + '）失败（退出码 ' + IntToStr(ResultCode) + '）。' + #13#10 +
      '请手动安装后再运行本安装包：' + #13#10 + ManualInstallHint,
      mbCriticalError, MB_OK, IDOK);
    Exit;
  end;
  if (ResultCode = 3010) or (ResultCode = 1641) then
    DotNetNeedsRestart := True;

  if not IsDotNet10DesktopInstalled(Arch) then
  begin
    Log(' .NET 10 Desktop Runtime（' + Arch + '）安装后仍未检测到 10.x。');
    SuppressibleMsgBox(
      '安装程序未能检测到 .NET 10 Desktop Runtime 10.x（' + Arch + '）。' + #13#10 +
      '如果提示需要重启，请重启电脑后再运行本安装包；否则请手动安装：' + #13#10 + ManualInstallHint,
      mbCriticalError, MB_OK, IDOK);
    Exit;
  end;
  Log('已检测到 .NET 10 Desktop Runtime 10.x（' + Arch + '）。');
  Result := True;
#endif
end;

function NextButtonClick(CurPageID: Integer): Boolean;
begin
  Result := True;
  if CurPageID <> wpReady then Exit;

  // 界面和 Word 引擎宿主是 64 位，WPS 引擎宿主是 32 位：两个位数各自检查、各自安装。
  if not EnsureRuntime('x64') then
  begin
    Result := False;
    Exit;
  end;
  if not EnsureRuntime('x86') then
  begin
    Result := False;
    Exit;
  end;
  Log('x64 与 x86 运行时均已就绪，继续安装本程序。');
end;

function NeedRestart(): Boolean;
begin
  Result := DotNetNeedsRestart;
end;
