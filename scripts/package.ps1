$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)

$repoRoot = Split-Path -Parent $PSScriptRoot
$version = '1.0.0'

# 1. Build core DLL and CLI
$binDir = Join-Path $repoRoot 'bin\release'
& (Join-Path $PSScriptRoot 'build.ps1') -OutputDirectory $binDir
foreach ($line in Get-Content (Join-Path $repoRoot 'third_party\WordGit\SHA256SUMS.txt')) {
    $hash, $name = $line -split '\s+', 2
    $path = Join-Path $repoRoot "third_party\WordGit\$name"
    if ((Get-FileHash -LiteralPath $path).Hash -ne $hash) { throw "WordGit checksum mismatch: $name" }
}
$distDir = Join-Path $repoRoot 'dist'
New-Item -ItemType Directory -Path $distDir -Force | Out-Null

$framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319'
if (-not (Test-Path -LiteralPath $framework)) {
    $framework = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319'
}
$csc = Join-Path $framework 'csc.exe'

# 2. Build standalone graphical OfficeGit-1.0.0-Setup.exe with embedded resources
$setupExe = Join-Path $distDir "OfficeGit-$version-Setup.exe"
$dllPath = Join-Path $binDir 'OfficeGit.dll'
$cliPath = Join-Path $binDir 'officegit-cli.exe'
$installScript = Join-Path $PSScriptRoot 'install.ps1'
$iconFile = Join-Path $repoRoot 'docs\assets\officegit-logo.ico'

$setupOpts = @(
    '/nologo',
    '/codepage:65001',
    '/langversion:5',
    '/optimize+',
    '/target:winexe',
    '/reference:System.dll',
    '/reference:System.Drawing.dll',
    '/reference:System.Windows.Forms.dll',
    "/resource:$dllPath,OfficeGit.Payload.OfficeGit.dll",
    "/resource:$cliPath,OfficeGit.Payload.officegit-cli.exe",
    "/resource:$installScript,OfficeGit.Payload.install.ps1",
    "/out:$setupExe"
)
if (Test-Path -LiteralPath $iconFile) {
    $setupOpts += "/win32icon:$iconFile"
}

& $csc @setupOpts (Join-Path $repoRoot 'src\SetupInstaller.cs')
if ($LASTEXITCODE -ne 0) { throw 'OfficeGit-Setup.exe 编译失败。' }

# Verify embedded payload
$verify = Start-Process -FilePath $setupExe -ArgumentList '/verify' -Wait -PassThru -WindowStyle Hidden
if ($verify.ExitCode -ne 0) { throw 'OfficeGit-Setup.exe 自检失败。' }

# 3. Build portable ZIP package (OfficeGit-1.0.0-windows.zip)
$stageZipDir = Join-Path $distDir 'zip_stage'
if (Test-Path -LiteralPath $stageZipDir) { Remove-Item -LiteralPath $stageZipDir -Recurse -Force }
New-Item -ItemType Directory -Path (Join-Path $stageZipDir 'bin') -Force | Out-Null
New-Item -ItemType Directory -Path (Join-Path $stageZipDir 'scripts') -Force | Out-Null

Copy-Item -LiteralPath $dllPath -Destination (Join-Path $stageZipDir 'bin\OfficeGit.dll') -Force
Copy-Item -LiteralPath $cliPath -Destination (Join-Path $stageZipDir 'bin\officegit-cli.exe') -Force
Copy-Item -LiteralPath $installScript -Destination (Join-Path $stageZipDir 'scripts\install.ps1') -Force
Copy-Item -LiteralPath $setupExe -Destination (Join-Path $stageZipDir 'OfficeGit.Setup.exe') -Force
Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'install-wordgit.ps1') -Destination (Join-Path $stageZipDir 'scripts\install-wordgit.ps1') -Force
Copy-Item -LiteralPath (Join-Path $repoRoot 'third_party') -Destination (Join-Path $stageZipDir 'third_party') -Recurse -Force
if (Test-Path -LiteralPath (Join-Path $repoRoot 'INSTALL_PROMPT.md')) {
    Copy-Item -LiteralPath (Join-Path $repoRoot 'INSTALL_PROMPT.md') -Destination (Join-Path $stageZipDir 'INSTALL_PROMPT.md') -Force
}
if (Test-Path -LiteralPath (Join-Path $repoRoot 'README.md')) {
    Copy-Item -LiteralPath (Join-Path $repoRoot 'README.md') -Destination (Join-Path $stageZipDir 'README.md') -Force
}
if (Test-Path -LiteralPath (Join-Path $repoRoot 'LICENSE')) {
    Copy-Item -LiteralPath (Join-Path $repoRoot 'LICENSE') -Destination (Join-Path $stageZipDir 'LICENSE') -Force
}

Copy-Item -LiteralPath (Join-Path $PSScriptRoot 'suite.ps1') -Destination (Join-Path $stageZipDir 'scripts')
foreach ($doc in 'README.en.md','CONTRIBUTING.md') {
    Copy-Item -LiteralPath (Join-Path $repoRoot $doc) -Destination $stageZipDir
}
$assetDir = New-Item -ItemType Directory -Path (Join-Path $stageZipDir 'docs\assets') -Force
Get-ChildItem -Path (Join-Path $repoRoot 'docs\assets\real-*.png') | Copy-Item -Destination $assetDir.FullName
# Keep both language versions usable offline.
$videoDir = New-Item -ItemType Directory -Path (Join-Path $stageZipDir 'promo') -Force
Copy-Item -LiteralPath (Join-Path $repoRoot 'promo\OfficeGit-Bilibili-Promo-1080p.mp4') -Destination $videoDir.FullName
foreach ($action in 'Install','Uninstall') {
    $option = if ($action -eq 'Uninstall') { ' -Uninstall' } else { '' }
    $cmd = @(
        '@echo off'
        ('powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0scripts\suite.ps1"' + $option)
        'set "result=%errorlevel%"'
        'pause'
        'exit /b %result%'
    )
    Set-Content -LiteralPath (Join-Path $stageZipDir "$action.cmd") -Value $cmd -Encoding ASCII
}

$zipOut = Join-Path $distDir "OfficeGit-$version-windows.zip"
if (Test-Path -LiteralPath $zipOut) { Remove-Item -LiteralPath $zipOut -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stageZipDir, $zipOut)
Remove-Item -LiteralPath $stageZipDir -Recurse -Force

# 4. Generate SHA256SUMS.txt
$sums = @()
foreach ($file in @($setupExe, $zipOut)) {
    $h = (Get-FileHash -LiteralPath $file -Algorithm SHA256).Hash.ToLowerInvariant()
    $sums += "$h  $(Split-Path -Leaf $file)"
}
$sumsPath = Join-Path $distDir 'SHA256SUMS.txt'
[System.IO.File]::WriteAllLines($sumsPath, $sums, (New-Object Text.UTF8Encoding($false)))

Write-Host "PACKAGE_OK: $setupExe"
Write-Host "PACKAGE_OK: $zipOut"
Write-Host "PACKAGE_OK: $sumsPath"
