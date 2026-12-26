[CmdletBinding()]
param(
    [switch]$Uninstall,
    [switch]$SkipGitTextconv
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)

$repoRoot = Split-Path -Parent $PSScriptRoot
$binDir = Join-Path $repoRoot 'bin'
$installDir = Join-Path $env:LOCALAPPDATA 'OfficeGit\app'

$ComClasses = @(
    @{ Clsid = '{A19C4E11-6B42-4D9A-9A11-3F8E52C40101}'; ProgId = 'PPTGit.Connect';     ClrClass = 'OfficeGit.PptGitConnect';           Threading = 'Both';      IsControl = $false },
    @{ Clsid = '{A19C4E11-6B42-4D9A-9A11-3F8E52C40102}'; ProgId = 'PPTGit.HistoryPane'; ClrClass = 'OfficeGit.PptHistoryPaneControl';   Threading = 'Apartment'; IsControl = $true  },
    @{ Clsid = '{A19C4E11-6B42-4D9A-9A11-3F8E52C40201}'; ProgId = 'ExcelGit.Connect';     ClrClass = 'OfficeGit.ExcelGitConnect';         Threading = 'Both';      IsControl = $false },
    @{ Clsid = '{A19C4E11-6B42-4D9A-9A11-3F8E52C40202}'; ProgId = 'ExcelGit.HistoryPane'; ClrClass = 'OfficeGit.ExcelHistoryPaneControl'; Threading = 'Apartment'; IsControl = $true  },
    @{ Clsid = '{A19C4E11-6B42-4D9A-9A11-3F8E52C40301}'; ProgId = 'VisioGit.Connect';     ClrClass = 'OfficeGit.VisioGitConnect';         Threading = 'Both';      IsControl = $false },
    @{ Clsid = '{A19C4E11-6B42-4D9A-9A11-3F8E52C40302}'; ProgId = 'VisioGit.HistoryPane'; ClrClass = 'OfficeGit.VisioHistoryPaneControl'; Threading = 'Apartment'; IsControl = $true  }
)

$OfficeAddinTargets = @(
    @{ RegPath = 'Software\Microsoft\Office\PowerPoint\Addins\PPTGit.Connect'; Friendly = 'PPTGit';   Desc = 'PowerPoint 本地 Git 版本控制与逐页语义对比' },
    @{ RegPath = 'Software\Microsoft\Office\Excel\Addins\ExcelGit.Connect';    Friendly = 'ExcelGit'; Desc = 'Excel 本地 Git 版本控制与单元格/公式语义对比' },
    @{ RegPath = 'Software\Microsoft\Visio\Addins\VisioGit.Connect';           Friendly = 'VisioGit'; Desc = 'Visio 本地 Git 版本控制与节点/连线拓扑对比' },
    @{ RegPath = 'Software\Microsoft\Office\Visio\Addins\VisioGit.Connect';    Friendly = 'VisioGit'; Desc = 'Visio 本地 Git 版本控制与节点/连线拓扑对比' }
)

function Get-RegistryViews {
    if ([Environment]::Is64BitOperatingSystem) { [Microsoft.Win32.RegistryView]::Registry64 }
    [Microsoft.Win32.RegistryView]::Registry32
}

function Set-RegVal($Base, [string]$Path, [string]$Name, $Value, [Microsoft.Win32.RegistryValueKind]$Kind = 'String') {
    $key = $Base.CreateSubKey($Path)
    try { $key.SetValue($Name, $Value, $Kind) } finally { $key.Dispose() }
}

function ConvertTo-RawCodeBase([string]$Path) {
    $full = [IO.Path]::GetFullPath($Path)
    if ($full.StartsWith('\\', [StringComparison]::Ordinal)) {
        'file://' + $full.Substring(2).Replace('\', '/')
    } else {
        'file:///' + $full.Replace('\', '/')
    }
}

if ($Uninstall) {
    foreach ($view in (Get-RegistryViews)) {
        $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
        try {
            foreach ($t in $OfficeAddinTargets) { $hkcu.DeleteSubKeyTree($t.RegPath, $false) }
            foreach ($c in $ComClasses) {
                $hkcu.DeleteSubKeyTree("Software\Classes\CLSID\$($c.Clsid)", $false)
                $hkcu.DeleteSubKeyTree("Software\Classes\$($c.ProgId)", $false)
            }
        } finally { $hkcu.Dispose() }
    }
    Write-Host "UNINSTALLED: 已卸载 PPTGit / ExcelGit / VisioGit 注册表项。"
    exit 0
}

# A source checkout can contain stale binaries from an earlier release.
if (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'build.ps1')) {
    & (Join-Path $PSScriptRoot 'build.ps1')
}

New-Item -ItemType Directory -Path $installDir -Force | Out-Null
$dllDest = Join-Path $installDir 'OfficeGit.dll'
$cliDest = Join-Path $installDir 'officegit-cli.exe'
Copy-Item -LiteralPath (Join-Path $binDir 'OfficeGit.dll') -Destination $dllDest -Force
Copy-Item -LiteralPath (Join-Path $binDir 'officegit-cli.exe') -Destination $cliDest -Force

$asmName = [System.Reflection.AssemblyName]::GetAssemblyName($dllDest)
$fullAsmName = $asmName.FullName
$asmVer = $asmName.Version.ToString()
$codeBase = ConvertTo-RawCodeBase $dllDest

foreach ($view in (Get-RegistryViews)) {
    $hkcu = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
    try {
        foreach ($c in $ComClasses) {
            $clsidPath = "Software\Classes\CLSID\$($c.Clsid)"
            $inproc = "$clsidPath\InprocServer32"
            Set-RegVal $hkcu $clsidPath '' $c.ProgId
            Set-RegVal $hkcu "$clsidPath\ProgId" '' $c.ProgId
            Set-RegVal $hkcu "Software\Classes\$($c.ProgId)" '' $c.ProgId
            Set-RegVal $hkcu "Software\Classes\$($c.ProgId)\CLSID" '' $c.Clsid
            Set-RegVal $hkcu $inproc '' 'mscoree.dll'
            Set-RegVal $hkcu $inproc 'ThreadingModel' $c.Threading
            foreach ($p in @($inproc, "$inproc\$asmVer")) {
                Set-RegVal $hkcu $p 'Class' $c.ClrClass
                Set-RegVal $hkcu $p 'Assembly' $fullAsmName
                Set-RegVal $hkcu $p 'RuntimeVersion' 'v4.0.30319'
                Set-RegVal $hkcu $p 'CodeBase' $codeBase
            }
            if ($c.IsControl) {
                $ctrlKey = $hkcu.CreateSubKey("$clsidPath\Control")
                $ctrlKey.Dispose()
            }
        }

        foreach ($t in $OfficeAddinTargets) {
            Set-RegVal $hkcu $t.RegPath 'FriendlyName' $t.Friendly
            Set-RegVal $hkcu $t.RegPath 'Description' $t.Desc
            Set-RegVal $hkcu $t.RegPath 'LoadBehavior' 3 'DWord'
        }
    } finally {
        $hkcu.Dispose()
    }
}

# Configure global Git textconv for .pptx / .xlsx / .vsdx so `git diff` in terminal shows readable semantic diffs too!
if (-not $SkipGitTextconv) {
    $gitCmd = Get-Command git.exe -ErrorAction SilentlyContinue
    if ($gitCmd) {
        $cliForward = $cliDest.Replace('\', '/')
        & $gitCmd.Source config --global diff.officegit.textconv "`"$cliForward`" textconv"
        & $gitCmd.Source config --global diff.officegit.cachetextconv true

        $gitConfigDir = Join-Path $env:USERPROFILE '.config\git'
        New-Item -ItemType Directory -Path $gitConfigDir -Force | Out-Null
        $attrFile = Join-Path $gitConfigDir 'attributes'
        $existing = if (Test-Path -LiteralPath $attrFile) { Get-Content -LiteralPath $attrFile -Raw } else { '' }
        $rules = @(
            '*.docx diff=officegit',
            '*.docm diff=officegit',
            '*.pptx diff=officegit',
            '*.pptm diff=officegit',
            '*.xlsx diff=officegit',
            '*.xlsm diff=officegit',
            '*.vsdx diff=officegit',
            '*.vsdm diff=officegit'
        )
        $appended = $false
        foreach ($r in $rules) {
            if ($existing -notmatch [Regex]::Escape($r)) {
                Add-Content -LiteralPath $attrFile -Value $r -Encoding UTF8
                $appended = $true
            }
        }
    }
}

Write-Host "INSTALLED_OK: $installDir"
Write-Host "  + PPTGit   -> PowerPoint Ribbon & CustomTaskPane"
Write-Host "  + ExcelGit -> Excel Ribbon & CustomTaskPane"
Write-Host "  + VisioGit -> Visio Ribbon & Sidebar"
Write-Host "  + Git diff textconv -> *.pptx, *.xlsx, *.vsdx"
