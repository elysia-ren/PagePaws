# 从本机已安装软件的类型库生成互操作程序集。
#
# 用法（在仓库根目录）：
#   powershell -ExecutionPolicy Bypass -File tools\New-Interop.ps1
#       从 WPS 的类型库生成，输出到 lib\interop\。这是项目实际引用的那一套。
#       适用场景：WPS 大版本更新之后（《开发方案》风险 R9），或者换了一台开发机。
#
#   powershell -ExecutionPolicy Bypass -File tools\New-Interop.ps1 -Source MicrosoftWord -OutputDir <某个临时目录>
#       从微软 Word 的类型库生成，只用来做兼容性比对（配合 tools\SigDiff），项目不引用它。
#
# 前提：本机装有对应的软件（WPS 需要已启用 COM 兼容）和 Visual Studio 2022 / 2026。
# 说明：dotnet build 自带的 MSBuild 不能解析 COM 引用（MSB4803），所以这里必须调用 Visual Studio 自带的 MSBuild。
[CmdletBinding()]
param(
    [ValidateSet('Wps', 'MicrosoftWord')]
    [string] $Source = 'Wps',

    [string] $OutputDir
)

$ErrorActionPreference = 'Stop'

# 两套类型库的 GUID。WPS 的 "Word" 类型库与微软 Word 的接口 ID 一致，而且是微软 Word 2013 对象模型的超集。
$typeLibs = @{
    Wps = '00020905-0000-4b30-a977-d214852036ff'          # office6\wpsapi.dll
    MicrosoftWord = '00020905-0000-0000-c000-000000000046' # Microsoft Word x.0 Object Library
}

if (-not $OutputDir) {
    if ($Source -ne 'Wps') { throw '从微软 Word 生成时请用 -OutputDir 指定一个临时目录；项目只引用从 WPS 生成的那一套。' }
    $OutputDir = Join-Path $PSScriptRoot '..\lib\interop'
}

# --- 读类型库已注册的最高版本号 ---
$libId = $typeLibs[$Source]
$baseKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::ClassesRoot, [Microsoft.Win32.RegistryView]::Registry64)
$libKey = $baseKey.OpenSubKey("TYPELIB\{$libId}")
if (-not $libKey) { throw "类型库 {$libId} 没有注册。请确认已安装 $Source。" }
$version = $libKey.GetSubKeyNames() |
    Where-Object { $_ -match '^\d+\.\d+$' } |
    ForEach-Object { [version]$_ } |
    Sort-Object -Descending |
    Select-Object -First 1
$libKey.Close(); $baseKey.Close()
$major, $minor = $version.Major, $version.Minor
Write-Host "类型库: $Source {$libId} 版本 $major.$minor"

# --- 找 Visual Studio 自带的 MSBuild（优先最新版本、64 位） ---
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
if (-not (Test-Path $vswhere)) { throw '找不到 vswhere.exe，请确认已安装 Visual Studio。' }
$vsPath = & $vswhere -latest -products * -requires Microsoft.Component.MSBuild -property installationPath | Select-Object -First 1
if (-not $vsPath) { throw '找不到带 MSBuild 的 Visual Studio。' }
$msbuild = Join-Path $vsPath 'MSBuild\Current\Bin\amd64\MSBuild.exe'
if (-not (Test-Path $msbuild)) { $msbuild = Join-Path $vsPath 'MSBuild\Current\Bin\MSBuild.exe' }
if (-not (Test-Path $msbuild)) { throw "在 $vsPath 下找不到 MSBuild.exe。" }
Write-Host "MSBuild: $msbuild"

# --- 在临时目录里放一个只含 COM 引用的项目 ---
$work = Join-Path ([IO.Path]::GetTempPath()) ("dbm-interop-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
try {
    $project = @"
<Project Sdk="Microsoft.NET.Sdk">
  <PropertyGroup>
    <TargetFramework>net10.0-windows</TargetFramework>
    <AssemblyName>InteropGenerator</AssemblyName>
    <!-- MSB3305：类型库里有几个返回类型不规范的属性，导入器已自动降级成方法，可以忽略 -->
    <MSBuildWarningsAsMessages>MSB3305</MSBuildWarningsAsMessages>
  </PropertyGroup>
  <ItemGroup>
    <COMReference Include="Source">
      <Guid>$libId</Guid>
      <VersionMajor>$major</VersionMajor>
      <VersionMinor>$minor</VersionMinor>
      <Lcid>0</Lcid>
      <WrapperTool>tlbimp</WrapperTool>
      <Isolated>false</Isolated>
      <EmbedInteropTypes>false</EmbedInteropTypes>
    </COMReference>
  </ItemGroup>
</Project>
"@
    Set-Content -Path (Join-Path $work 'InteropGenerator.csproj') -Value $project -Encoding UTF8

    & $msbuild (Join-Path $work 'InteropGenerator.csproj') -restore -nologo -v:minimal
    if ($LASTEXITCODE -ne 0) { throw "MSBuild 失败，退出码 $LASTEXITCODE。" }

    $obj = Join-Path $work 'obj\Debug\net10.0-windows'
    $produced = Get-ChildItem -Path $obj -Filter '*.dll' | Where-Object { $_.Name -ne 'InteropGenerator.dll' }
    if (-not $produced) { throw "在 $obj 下没有生成互操作程序集。" }

    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    foreach ($dll in $produced) {
        Copy-Item $dll.FullName -Destination (Join-Path $OutputDir $dll.Name) -Force
        Write-Host ("已输出 {0}  ({1:N0} 字节)" -f $dll.Name, $dll.Length)
    }
}
finally {
    Remove-Item -Path $work -Recurse -Force -ErrorAction SilentlyContinue
}
