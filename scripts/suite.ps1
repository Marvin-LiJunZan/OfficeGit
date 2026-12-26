[CmdletBinding()]
param([switch]$Uninstall, [switch]$CheckOnly)
$ErrorActionPreference = 'Stop'
if ($CheckOnly -and $Uninstall) { throw '检查和卸载不能同时进行。' }
function Invoke-SuiteScript([string]$File, [string[]]$Options) {
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot $File) @Options
    if ($LASTEXITCODE -ne 0) { throw "$File 返回 $LASTEXITCODE，已停止。请检查上面的输出。" }
}
if (!$Uninstall) {
    if (!(Get-Command git.exe -ErrorAction SilentlyContinue)) { throw '请先安装 Git for Windows。' }
    Invoke-SuiteScript 'install-wordgit.ps1' @('-CheckOnly')
    if ($CheckOnly) { return }
}
$busy = Get-Process -Name POWERPNT,EXCEL,VISIO,WINWORD,wps -ErrorAction SilentlyContinue |
    Where-Object { $_.ProcessName -ne 'wps' -or $_.MainWindowHandle -ne 0 }
if ($busy) { throw "请保存工作并关闭以下应用后重试 $($busy.ProcessName -join ', ')" }
$options = @()
if ($Uninstall) { $options = @('-Uninstall') }
Invoke-SuiteScript 'install.ps1' $options
Invoke-SuiteScript 'install-wordgit.ps1' $options
if (!$Uninstall) {
    foreach ($key in 'PowerPoint\Addins\PPTGit.Connect','Excel\Addins\ExcelGit.Connect','Visio\Addins\VisioGit.Connect','Word\Addins\WordGit.Connect') {
        $registered = foreach ($view in 'Registry32','Registry64') {
            $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser',$view)
            $entry = $base.OpenSubKey("Software\Microsoft\Office\$key")
            try { if ($entry -and $entry.GetValue('LoadBehavior') -eq 3) { $true } }
            finally { if ($entry) { $entry.Dispose() }; $base.Dispose() }
        }
        if (!$registered) { throw "未找到加载项注册信息 $key" }
        Write-Host "PASS $key"
    }
}
