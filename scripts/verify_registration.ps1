# Check the actual user registration without relying on the host having Office installed.
$ErrorActionPreference = 'Stop'
$dll = Join-Path $env:LOCALAPPDATA 'OfficeGit\app\OfficeGit.dll'
$identity = [Reflection.AssemblyName]::GetAssemblyName($dll)
$principal = [Security.Principal.WindowsPrincipal]::new([Security.Principal.WindowsIdentity]::GetCurrent())
$elevated = $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
$hosts = @{ 'PPTGit' = 'PowerPoint'; 'ExcelGit' = 'Excel'; 'VisioGit' = 'Visio' }

foreach ($brand in $hosts.Keys) {
    $progId = "$brand.Connect"
    $t = [Type]::GetTypeFromProgID($progId, $true)
    $id = $t.GUID.ToString('B')
    $key = Get-ItemProperty -LiteralPath "HKCU:\Software\Classes\CLSID\$id\InprocServer32"
    $target = Get-ItemProperty -LiteralPath "HKCU:\Software\Microsoft\Office\$($hosts[$brand])\Addins\$progId"
    if ($target.LoadBehavior -ne 3 -or $key.'(default)' -ne 'mscoree.dll' -or
        $key.Assembly -ne $identity.FullName -or ([uri]$key.CodeBase).LocalPath -ne $dll) {
        throw "Invalid registration for $progId at $($key.CodeBase)"
    }
    try {
        $instance = [Activator]::CreateInstance($t)
        Write-Host "COM activation passed for $progId"
    } catch {
        # Elevated hosted agents can resolve a ProgID but fail to load a per-user COM server.
        # Keep the actual activation mandatory on normal user desktops.
        if (!$elevated -or $env:RUNNER_ENVIRONMENT -ne 'github-hosted' -or
            $_.Exception.GetBaseException().HResult -ne -2147024894) { throw }
        Write-Warning "$progId activation returned 0x80070002 on elevated runner. Testing the registered DLL and COM interface directly."
        $asm = [Reflection.Assembly]::LoadFrom($dll)
        $class = $asm.GetType($key.Class, $true)
        if ($class.GUID -ne $t.GUID) { throw "CLSID mismatch for $progId" }
        $instance = [Activator]::CreateInstance($class)
        $dispatch = [Runtime.InteropServices.Marshal]::GetIDispatchForObject($instance)
        if ($dispatch -eq [IntPtr]::Zero) { throw "Missing IDispatch for $progId" }
        [void][Runtime.InteropServices.Marshal]::Release($dispatch)
    }
    [xml]$ribbon = $instance.GetCustomUI('Default')
    $tab = $ribbon.customUI.ribbon.tabs.tab
    if ($tab.id -ne 'OfficeGitTab' -or $tab.label -ne $brand) {
        throw "Invalid Ribbon XML for $progId"
    }
    foreach ($action in 'OnPreviewVersion','OnSemanticDiff','OnRestoreVersion','OnUndoRestore','OnExportVersion') {
        if (!$ribbon.SelectSingleNode("//*[@onAction='$action']")) { throw "Missing $action in $progId" }
    }
    Write-Host "Registration and ribbon verified for $progId"
}
