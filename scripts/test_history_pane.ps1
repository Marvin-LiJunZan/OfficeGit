param([string]$Screenshot)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms,System.Drawing,System.IO.Compression.FileSystem
$lib = Join-Path (Split-Path $PSScriptRoot -Parent) 'bin\release\OfficeGit.dll'
[void][Reflection.Assembly]::LoadFrom($lib)
# Exercise the real Excel adapter and WinForms pane without touching a running Office instance.
Add-Type -TypeDefinition @"
public sealed class HistoryPaneTestHost {
    public HistoryPaneTestHost ActiveWorkbook { get { return this; } }
    public string FullName { get; set; }
    public string Name { get { return System.IO.Path.GetFileName(FullName); } }
    public string Path { get { return System.IO.Path.GetDirectoryName(FullName); } }
    public bool ReadOnly { get; set; }
    public bool Saved { get; set; }
    public int SaveCount;
    public void Save() { SaveCount++; } // Simulate a cancelled save.
}
"@
$root = Join-Path ([IO.Path]::GetTempPath()) ('officegit-ui-' + [guid]::NewGuid().ToString('N'))
$previous = $env:OFFICEGIT_HOME
$env:OFFICEGIT_HOME = Join-Path $root 'home'
$pane = $null
try {
    $repo = Join-Path $root 'repo'
    $xml = Join-Path $root 'data'
    New-Item -ItemType Directory -Path $repo,"$xml\xl\worksheets","$xml\xl\_rels" | Out-Null
    git -C $repo init -q -b main
    git -C $repo config user.name 'OfficeGit Demo'
    git -C $repo config user.email 'officegit@example.invalid'
    $file = Join-Path $repo '实验台账.xlsx'
    Set-Content "$xml\xl\workbook.xml" '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="统计" r:id="rId1"/></sheets></workbook>' -Encoding UTF8
    Set-Content "$xml\xl\_rels\workbook.xml.rels" '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>' -Encoding UTF8
    foreach ($step in @(@('原始测量记录','92.1','AVERAGE'),@('复核第九行测量值','93.6','AVERAGE'),@('改用中位数统计','93.6','MEDIAN'))) {
        Set-Content "$xml\xl\worksheets\sheet1.xml" "<worksheet><sheetData><row r='9'><c r='D9'><v>$($step[1])</v></c></row><row r='11'><c r='D11'><f>$($step[2])(D2:D9)</f></c></row></sheetData></worksheet>" -Encoding UTF8
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file }
        [IO.Compression.ZipFile]::CreateFromDirectory($xml,$file)
        git -C $repo add -- '实验台账.xlsx'
        git -C $repo commit -q -m $step[0]
        if ($LASTEXITCODE) { throw 'Fixture commit failed' }
    }
    [OfficeGit.GitEngine]::SetPreferredMode($file,[OfficeGit.RepoTrackingMode]::ProjectRepo)
    $app = New-Object HistoryPaneTestHost
    $app.FullName = $file
    $adapter = [OfficeGit.ExcelHostAdapter]::new($app)
    $pane = [OfficeGit.HistorySidebarControl]::new()
    $pane.Size = [Drawing.Size]::new(460,840)
    $pane.CreateControl()
    $pane.BindHost($adapter,$null,$true)
    function Get-PaneField([string]$key) { $pane.GetType().GetField($key,'Instance,NonPublic').GetValue($pane) }
    $list = Get-PaneField commitsList
    if ($list.Items.Count -ne 3 -or $list.SelectionMode -ne 'MultiExtended') { throw 'History unavailable' }
    $list.SetSelected(2,$true)
    $pane.RefreshState()
    if (($list.SelectedIndices -join ',') -ne '0,2' -or (Get-PaneField restoreBtn).Enabled -or
        !(Get-PaneField diffBtn).Enabled -or (Get-PaneField liveDiffList).Items.Count -ne 2 -or $app.SaveCount -ne 0) {
        throw "Pair selection or comparison failed: $((Get-PaneField diffHeaderLbl).Text)"
    }
    if ($Screenshot) {
        $bmp = [Drawing.Bitmap]::new($pane.Width,$pane.Height)
        try {
            $pane.DrawToBitmap($bmp,$pane.ClientRectangle)
            $bmp.Save($Screenshot,[Drawing.Imaging.ImageFormat]::Png)
        } finally { $bmp.Dispose() }
    }
    $list.SetSelected(0,$false)
    $pane.RefreshState()
    if ($list.SelectedIndex -ne 2 -or !(Get-PaneField restoreBtn).Enabled -or !(Get-PaneField previewBtn).Enabled) {
        throw 'Selecting the old version failed'
    }
    $blocked = $false
    try { $adapter.ReplaceActiveDocumentSafely({ throw 'Unexpected mutation' }) }
    catch { $blocked = $_.Exception.Message -match '未保存成功' }
    if (!$blocked -or $app.SaveCount -ne 1) { throw 'Cancelled save was ignored' }
    Write-Host 'PASS history pane, non-adjacent selection, refresh and cancelled save'
} finally {
    if ($pane) { $pane.Dispose() }
    $env:OFFICEGIT_HOME = $previous
    if (Test-Path -LiteralPath $root) { Remove-Item -LiteralPath $root -Recurse -Force }
}
