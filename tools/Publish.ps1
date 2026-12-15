param(
    [string]$Configuration = 'Release',
    [string]$OutputRoot = '',
    [switch]$SkipInstaller
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutputRoot)) { $OutputRoot = Join-Path $root 'publish' }
$rootFull = [IO.Path]::GetFullPath($root).TrimEnd('\', '/')
$outputFull = [IO.Path]::GetFullPath($OutputRoot).TrimEnd('\', '/')
$outputRootOfDrive = [IO.Path]::GetPathRoot($outputFull).TrimEnd('\', '/')
if ($outputFull -ieq $outputRootOfDrive) { throw "发布输出目录不能是磁盘根目录：$OutputRoot" }
if ($outputFull -ieq $rootFull -or $rootFull.StartsWith($outputFull + [IO.Path]::DirectorySeparatorChar, [StringComparison]::OrdinalIgnoreCase)) {
    throw "发布输出目录不能是仓库根目录或它的父目录：$OutputRoot"
}
$appDir = Join-Path $outputFull 'app'
$appFull = [IO.Path]::GetFullPath($appDir)
if ($appFull -ieq [IO.Path]::GetPathRoot($appFull).TrimEnd('\', '/') -or $appFull -ieq $rootFull) {
    throw "拒绝清理不安全的发布目录：$appFull"
}
if (Test-Path $appFull) { Remove-Item -Recurse -Force $appFull }
New-Item -ItemType Directory -Force -Path $appDir,
    (Join-Path $appDir 'hosts\x64'), (Join-Path $appDir 'hosts\x86') | Out-Null

Write-Host '==> 发布界面（x64，框架依赖，缺少 .NET 时由安装包自动下载运行时）'
dotnet publish (Join-Path $root 'src\DocBatchMaster.UI\DocBatchMaster.UI.csproj') `
    -c $Configuration -r win-x64 --self-contained false -o $appDir --nologo
if ($LASTEXITCODE -ne 0) { throw '界面发布失败' }

Write-Host '==> 发布 x64 引擎宿主（→ Microsoft Word）'
dotnet publish (Join-Path $root 'src\DocBatchMaster.EngineHost\EngineHost.X64\EngineHost.X64.csproj') `
    -c $Configuration --self-contained false -o (Join-Path $appDir 'hosts\x64') --nologo
if ($LASTEXITCODE -ne 0) { throw 'EngineHost.x64 发布失败' }

Write-Host '==> 发布 x86 引擎宿主（→ WPS Writer）'
dotnet publish (Join-Path $root 'src\DocBatchMaster.EngineHost\EngineHost.X86\EngineHost.X86.csproj') `
    -c $Configuration --self-contained false -o (Join-Path $appDir 'hosts\x86') --nologo
if ($LASTEXITCODE -ne 0) { throw 'EngineHost.x86 发布失败' }

# 发布包不携带调试符号
Get-ChildItem $appDir -Recurse -Filter '*.pdb' -File | Remove-Item -Force
Copy-Item (Join-Path $root 'docs\使用说明.md') $appDir -Force
Copy-Item (Join-Path $root 'README.md') $appDir -Force
Write-Host "==> 发布目录：$appDir"

if ($SkipInstaller) { return }

$iscc = @(
    'C:\Program Files (x86)\Inno Setup 6\ISCC.exe',
    'C:\Program Files\Inno Setup 6\ISCC.exe',
    (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe'),
    (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 7\ISCC.exe'),
    (Get-Command iscc -ErrorAction SilentlyContinue).Source
) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1

if (-not $iscc) {
    Write-Warning '未找到 Inno Setup（ISCC.exe），跳过安装包生成；仅生成 publish\app。安装 Inno Setup 6 后重新运行本脚本即可。'
    return
}

$dist = Join-Path $root 'dist'
New-Item -ItemType Directory -Force -Path $dist | Out-Null
Write-Host "==> 用 Inno Setup 生成安装包：$iscc"
& $iscc "/O$dist" (Join-Path $root 'installer\DocBatchMaster.iss')
if ($LASTEXITCODE -ne 0) { throw 'Inno Setup 编译失败' }
Write-Host "==> 安装包输出：$dist"
