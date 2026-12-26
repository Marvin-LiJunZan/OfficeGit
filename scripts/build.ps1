param([string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
if (-not (Test-Path -LiteralPath $framework)) {
    $framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
}
$csc = Join-Path $framework 'csc.exe'
if (-not (Test-Path -LiteralPath $csc)) {
    throw '未找到 .NET Framework 4.8 编译器 (csc.exe)。'
}

$binDir = if ($OutputDirectory) { $OutputDirectory } else { Join-Path $repoRoot 'bin' }
New-Item -ItemType Directory -Path $binDir -Force | Out-Null

$refs = @(
    'System.dll',
    'System.Core.dll',
    'System.Drawing.dll',
    'System.Windows.Forms.dll',
    'System.IO.Compression.dll',
    'System.IO.Compression.FileSystem.dll',
    'System.Xml.dll',
    'System.Xml.Linq.dll',
    'Microsoft.CSharp.dll'
) | ForEach-Object { "/reference:$_" }

$commonOpts = @('/nologo', '/codepage:65001', '/langversion:5', '/optimize+') + $refs

$dllSources = @(
    'ComInterop.cs',
    'OpenXmlDiffEngine.cs',
    'GitEngine.cs',
    'HostAdapters.cs',
    'WarmPaperUi.cs',
    'AddInConnect.cs'
) | ForEach-Object { Join-Path $repoRoot ("src\" + $_) }

$dllOut = Join-Path $binDir 'OfficeGit.dll'
& $csc @commonOpts /target:library "/out:$dllOut" @dllSources
if ($LASTEXITCODE -ne 0) { throw 'OfficeGit.dll 编译失败。' }

$cliSources = @(
    'ComInterop.cs',
    'OpenXmlDiffEngine.cs',
    'GitEngine.cs',
    'CliTool.cs'
) | ForEach-Object { Join-Path $repoRoot ("src\" + $_) }

$cliOut = Join-Path $binDir 'officegit-cli.exe'
& $csc @commonOpts /target:exe "/out:$cliOut" @cliSources
if ($LASTEXITCODE -ne 0) { throw 'officegit-cli.exe 编译失败。' }

Write-Host "BUILD_OK: $dllOut"
Write-Host "BUILD_OK: $cliOut"
