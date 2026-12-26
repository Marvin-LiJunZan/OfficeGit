[CmdletBinding()]
param([switch]$Uninstall, [switch]$CheckOnly)
if ($Uninstall -and $CheckOnly) { throw "请选择检查或卸载。" }
# 静默部署仓库内置的原版 WordGit 0.15.2（QTH1225/WordGit, GPL-3.0-only）。
# 做法：校验 SHA-256 → 从官方安装包内嵌清单解出载荷 → 运行其自带 install.ps1（与图形安装程序等价，仅写当前用户 HKCU）。
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)

$root = Split-Path -Parent $PSScriptRoot
$candidates = @(
    (Join-Path $root 'third_party\WordGit\WordGit-0.15.2-Setup.exe'),
    (Join-Path $PSScriptRoot '..\third_party\WordGit\WordGit-0.15.2-Setup.exe')
)
$setup = $candidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if (-not $setup) { throw '未找到 third_party\WordGit\WordGit-0.15.2-Setup.exe' }
$setup = (Resolve-Path -LiteralPath $setup).Path

$sumFile = Join-Path (Split-Path -Parent $setup) 'SHA256SUMS.txt'
$expected = ((Get-Content -LiteralPath $sumFile -TotalCount 1) -split '\s+')[0].ToLowerInvariant()
$actual = (Get-FileHash -LiteralPath $setup -Algorithm SHA256).Hash.ToLowerInvariant()
if ($expected -ne $actual) { throw "WordGit 安装包 SHA-256 校验失败：期望 $expected，实际 $actual" }
Write-Host "SHA-256 校验通过：$actual"

if (Get-Process WINWORD -ErrorAction SilentlyContinue) {
    Write-Warning '检测到 Word 正在运行：请保存并关闭 Word 后再安装，否则新插件要重启 Word 才会载入。'
}

$stage = Join-Path $env:TEMP ('wordgit-payload-' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $stage -Force | Out-Null
try {
    $asm = [System.Reflection.Assembly]::LoadFile($setup)
    $sr = New-Object IO.StreamReader($asm.GetManifestResourceStream('WordGit.Manifest'))
    $manifest = $sr.ReadToEnd() | ConvertFrom-Json
    $sr.Dispose()
    foreach ($f in $manifest.Files) {
        $dest = Join-Path $stage ($f.Path -replace '/', '\')
        New-Item -ItemType Directory -Path (Split-Path -Parent $dest) -Force | Out-Null
        $in = $asm.GetManifestResourceStream($f.Resource)
        $out = [IO.File]::Create($dest)
        $in.CopyTo($out); $out.Dispose(); $in.Dispose()
    }
    $script = Join-Path $stage 'install.ps1'
    if ($CheckOnly) { & powershell -NoProfile -ExecutionPolicy Bypass -File $script -CheckOnly }
    elseif ($Uninstall) { & powershell -NoProfile -ExecutionPolicy Bypass -File $script -Uninstall }
    else            { & powershell -NoProfile -ExecutionPolicy Bypass -File $script }
    if ($LASTEXITCODE -ne 0) { throw "WordGit 安装脚本返回 $LASTEXITCODE" }
} finally {
    Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue
}
if ($CheckOnly) { return }
Write-Host ($(if ($Uninstall) { 'WordGit 已卸载（历史数据保留）。' } else { 'WordGit 0.15.2 安装完成：重新打开 Word，顶部出现 WordGit 选项卡。' }))
