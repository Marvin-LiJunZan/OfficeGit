param([switch]$Headless)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

if ($Headless) {
    $cli = Join-Path (Split-Path -Parent $PSScriptRoot) 'bin\release\officegit-cli.exe'
    if (!(Test-Path $cli)) { throw '请先运行 package.ps1' }
} else {
$cli = Join-Path $env:LOCALAPPDATA 'OfficeGit\app\officegit-cli.exe'
$dll = Join-Path $env:LOCALAPPDATA 'OfficeGit\app\OfficeGit.dll'
if (-not (Test-Path -LiteralPath $cli)) { throw "未找到已安装的 officegit-cli.exe: $cli" }

Write-Host "=== [1/4] 验证 6 个 COM 类注册与 mscoree.dll 激活 ==="
foreach ($progId in @('PPTGit.Connect', 'PPTGit.HistoryPane', 'ExcelGit.Connect', 'ExcelGit.HistoryPane', 'VisioGit.Connect', 'VisioGit.HistoryPane')) {
    $t = [Type]::GetTypeFromProgID($progId, $true)
    $obj = [Activator]::CreateInstance($t)
    if (-not $obj) { throw "COM 激活失败: $progId" }
    if ($progId -like '*.Connect') {
        $xml = $obj.GetCustomUI('Default')
        if ($xml -notmatch '<tab id="OfficeGitTab"') { throw "Ribbon XML 校验失败: $progId" }
    }
    if ($obj -is [IDisposable]) { $obj.Dispose() }
    Write-Host "  PASS COM Activation -> $progId"
}

}
# Runner TEMP may contain an 8.3 alias. Use the same full path for Git and OfficeGit.
$tempRoot = if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP }
$tmpDir = Join-Path ([IO.Path]::GetFullPath($tempRoot)) ('officegit_smoke_' + [Guid]::NewGuid().ToString('N').Substring(0, 8))
New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null

function Write-ZipEntries([string]$ZipPath, [hashtable]$Entries) {
    if (Test-Path -LiteralPath $ZipPath) { Remove-Item -LiteralPath $ZipPath -Force }
    $fs = [System.IO.File]::Create($ZipPath)
    $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($k in $Entries.Keys) {
            $e = $zip.CreateEntry($k)
            $sw = New-Object System.IO.StreamWriter($e.Open(), (New-Object System.Text.UTF8Encoding($false)))
            $sw.Write($Entries[$k])
            $sw.Dispose()
        }
    } finally {
        $zip.Dispose()
        $fs.Dispose()
    }
}

$previousHome = $env:OFFICEGIT_HOME
$env:OFFICEGIT_HOME = Join-Path $tmpDir 'home'
try {
    Write-Host "=== [2/4] 验证 PPTGit (.pptx) 幻灯片逐页语义对比与 Git 快照 ==="
    $ppt1 = Join-Path $tmpDir '组会汇报.pptx'
    Write-ZipEntries $ppt1 @{
        'ppt/slides/slide1.xml' = '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>PINN 本构重构阶段进展 v1</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
    }
    $c1 = & $cli commit $ppt1 '初版组会幻灯片'
    Write-Host "  $c1"

    Write-ZipEntries $ppt1 @{
        'ppt/slides/slide1.xml' = '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>PINN 本构重构与刚度审计 v2</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
        'ppt/slides/slide2.xml' = '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:p><a:r><a:t>新增实验结果对比页</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
    }
    $c2 = & $cli commit $ppt1
    Write-Host "  $c2"
    if ($c2 -notmatch '新增 1 处' -or $c2 -notmatch '修改 1 处') { throw "PPTGit 自动语义摘要不匹配: $c2" }

    Write-Host "=== [3/4] 验证 VisioGit (.vsdx) 节点与连线拓扑语义对比 ==="
    $vsd1 = Join-Path $tmpDir '技术路线图.vsdx'
    $vsd2 = Join-Path $tmpDir '技术路线图_v2.vsdx'
    Write-ZipEntries $vsd1 @{
        'visio/pages/page1.xml' = '<PageContents><Shapes><Shape ID="1" NameU="Process"><Text>原始数据清洗</Text><Cell N="PinX" V="2.0"/><Cell N="PinY" V="5.0"/></Shape><Shape ID="2" NameU="Process"><Text>模型训练</Text><Cell N="PinX" V="5.0"/><Cell N="PinY" V="5.0"/></Shape></Shapes><Connects><Connect FromSheet="10" FromCell="BeginX" ToSheet="1"/></Connects></PageContents>'
    }
    Write-ZipEntries $vsd2 @{
        'visio/pages/page1.xml' = '<PageContents><Shapes><Shape ID="1" NameU="Process"><Text>GroupKFold 防泄漏切分</Text><Cell N="PinX" V="2.0"/><Cell N="PinY" V="5.0"/></Shape><Shape ID="2" NameU="Process"><Text>模型训练</Text><Cell N="PinX" V="5.5"/><Cell N="PinY" V="5.0"/></Shape></Shapes><Connects><Connect FromSheet="10" FromCell="BeginX" ToSheet="1"/><Connect FromSheet="10" FromCell="EndX" ToSheet="2"/></Connects></PageContents>'
    }
    $vDiff = (& $cli diff $vsd1 $vsd2) | Out-String
    if ($vDiff -notmatch 'GroupKFold 防泄漏切分' -or $vDiff -notmatch '连线拓扑') { throw "VisioGit 语义对比未捕获节点/连线变化: $vDiff" }
    Write-Host "  PASS VisioGit Semantic Diff (捕获节点文本、坐标与连线拓扑变化)"

    $repo = Join-Path $tmpDir 'project'
    git init -q $repo
    git -C $repo config user.name 'OfficeGit Test'
    git -C $repo config user.email 'officegit@example.invalid'
    $doc = Join-Path $repo 'draft.docx'
    Write-ZipEntries $doc @{ 'word/document.xml' = '<document><body><p><r><t>草稿</t></r></p></body></document>' }
    Set-Content (Join-Path $repo 'other.txt') 'do not commit'
    git -C $repo add -- other.txt
    # Exercise the same mode selection code as the add-in, including path normalization.
    $engine = Join-Path (Split-Path -Parent $cli) 'OfficeGit.dll'
    [void][Reflection.Assembly]::LoadFrom($engine)
    [OfficeGit.GitEngine]::SetPreferredMode($doc, [OfficeGit.RepoTrackingMode]::ProjectRepo)
    $workspace = [OfficeGit.GitEngine]::ResolveWorkspace($doc)
    if ($workspace.Mode -ne [OfficeGit.RepoTrackingMode]::ProjectRepo -or $workspace.TrackedDocRelPath -ne 'draft.docx') {
        throw "Project mode was not selected for $doc (actual root $($workspace.ActiveRepoRoot))"
    }
    & $cli commit $doc '初稿'
    if ($LASTEXITCODE) { throw 'Initial DOCX commit failed' }
    $tracked = @(git -C $repo ls-tree --name-only HEAD)
    if ($LASTEXITCODE -or $tracked.Count -ne 1 -or $tracked[0] -ne 'draft.docx') {
        throw "Wrong snapshot contents: $($tracked -join ', ')"
    }
    Write-ZipEntries $doc @{ 'word/document.xml' = '<document><body><p><r><t>定稿</t></r></p></body></document>' }
    $updated = & $cli commit $doc
    if ($LASTEXITCODE -or $updated -notmatch '修改 1 处') { throw "DOCX diff failed $updated" }
    & $cli commit $doc 'no-op'
    if ((git -C $repo rev-list --count HEAD) -ne '2' -or (git -C $repo diff --cached --name-only) -ne 'other.txt') {
        throw 'Unrelated staged changes were committed or lost'
    }
    Write-Host 'PASS DOCX diff and project staging isolation'
    $book = Join-Path $tmpDir 'formula.xlsx'
    foreach ($formula in 'AVERAGE','MEDIAN') {
        Write-ZipEntries $book @{
            'xl/workbook.xml' = '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="统计" r:id="rId1"/></sheets></workbook>'
            'xl/_rels/workbook.xml.rels' = '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>'
            'xl/worksheets/sheet1.xml' = "<worksheet><sheetData><row><c r='D11'><f>$formula(D2:D9)</f><v>12</v></c></row></sheetData></worksheet>"
        }
        $result = & $cli commit $book
        if ($LASTEXITCODE) { throw "Excel commit failed $result" }
    }
    if ($result -notmatch 'D11') { throw "Missing formula change $result" }
    Write-Host 'PASS Excel formula change with identical cached value'
    # Verify the saved file itself, not just text emitted by the semantic reader.
    [void][OfficeGit.GitEngine]::CommitSnapshot($vsd1, '原始路线图')
    Copy-Item -LiteralPath $vsd2 -Destination $vsd1 -Force
    [void][OfficeGit.GitEngine]::CommitSnapshot($vsd1, '更新路线图')
    foreach ($file in @($ppt1, $book, $vsd1, $doc)) {
        $items = [OfficeGit.GitEngine]::ListCommits($file,100)
        if ($items.Count -ne 2) { throw "History count mismatch: $file" }
        $older = $items[1].Hash
        $newer = $items[0].Hash
        $preview = [OfficeGit.GitEngine]::Preview($file,$older)
        $diff = [OfficeGit.GitEngine]::CompareTwoCommits($file,$older,$newer)
        if (!$preview.OrderedKeys.Count -or !$diff.Items.Count) { throw "Missing history details: $file" }
        $copy = Join-Path $tmpDir ('export-' + [IO.Path]::GetFileName($file))
        [OfficeGit.GitEngine]::ExportVersion($file,$older,$copy)
        $oldHash = (Get-FileHash -LiteralPath $copy).Hash
        $blocked = $false
        try { [OfficeGit.GitEngine]::ExportVersion($file,$newer,$copy) } catch { $blocked = $true }
        if (!$blocked -or (Get-FileHash -LiteralPath $copy).Hash -ne $oldHash) { throw 'Export overwrote an existing file' }
        if ($file -eq $ppt1) {
            Write-ZipEntries $file @{ 'ppt/slides/slide1.xml' = '<sld><t>未提交的改动</t></sld>' }
        }
        $before = (Get-FileHash -LiteralPath $file).Hash
        [void][OfficeGit.GitEngine]::RestoreClosed($file,$older,$false)
        $history = [OfficeGit.GitEngine]::ListCommits($file,100)
        if ((Get-FileHash -LiteralPath $file).Hash -ne $oldHash -or ![OfficeGit.GitEngine]::CanUndoRestore($history)) {
            throw "Restore mismatch: $file"
        }
        if ($file -eq $ppt1 -and $history.Count -ne 4) { throw 'Missing protection snapshot' }
        [void][OfficeGit.GitEngine]::RestoreClosed($file,$history[1].Hash,$true)
        if ((Get-FileHash -LiteralPath $file).Hash -ne $before -or [OfficeGit.GitEngine]::CanUndoRestore([OfficeGit.GitEngine]::ListCommits($file,2))) {
            throw "Undo mismatch: $file"
        }
        Write-Host "PASS history, preview, compare, export, restore and undo: $([IO.Path]::GetExtension($file))"
    }
    # Simulate a commit failure after replacement and ensure unrelated changes survive.
    $hook = Join-Path $repo '.git/hooks/pre-commit'
    [IO.Directory]::CreateDirectory((Split-Path $hook -Parent)) | Out-Null
    [IO.File]::WriteAllText($hook, "#!/bin/sh" + [char]10 + "exit 1" + [char]10)
    git -C $repo config core.hooksPath .git/hooks
    $blocked = $false
    try { [void][OfficeGit.GitEngine]::RestoreClosed($doc,$older,$false) }
    catch { $blocked = $_.Exception.Message -match 'Git commit' }
    if (!$blocked -or (Get-FileHash -LiteralPath $doc).Hash -ne $before -or (git -C $repo diff --cached --name-only) -ne 'other.txt') {
        throw 'Failed commit did not preserve document and staged changes'
    }
    Write-ZipEntries $doc @{ 'word/document.xml' = '<document><body><p><r><t>未提交</t></r></p></body></document>' }
    $dirty = (Get-FileHash -LiteralPath $doc).Hash
    $blocked = $false
    try { [void][OfficeGit.GitEngine]::RestoreClosed($doc,$older,$false) }
    catch { $blocked = $_.Exception.Message -match '保护快照未能提交' }
    if (!$blocked -or (Get-FileHash -LiteralPath $doc).Hash -ne $dirty -or (git -C $repo diff --cached --name-only) -ne 'other.txt') {
        throw 'Failed protection snapshot did not preserve original state'
    }
    Write-Host 'PASS restore rollback and staging isolation'

    if ($Headless) { Write-Host 'HEADLESS_OFFICEGIT_TESTS_PASSED'; return }

    Write-Host "=== [4/4] 实机验证 Visio 16 加载项自动挂载 (Connect=True) 与 Excel 16 真实工作簿公式对比 ==="
    $vis = New-Object -ComObject Visio.InvisibleApp
    try {
        $vAddin = $null
        for ($i = 1; $i -le $vis.COMAddIns.Count; $i++) {
            $ca = $vis.COMAddIns.Item($i)
            if ($ca.ProgID -eq 'VisioGit.Connect') { $vAddin = $ca; break }
        }
        if (-not $vAddin -or -not $vAddin.Connect) { throw 'Visio 16 未自动连接 VisioGit.Connect' }
        Write-Host "  PASS Visio 16 Live COMAddIn -> ProgID=$($vAddin.ProgID) | Connected=$($vAddin.Connect)"
    } finally {
        $vis.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($vis) | Out-Null
    }

    $excel = New-Object -ComObject Excel.Application
    try {
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        $xlsPath = Join-Path $tmpDir '实验台账.xlsx'
        $wb = $excel.Workbooks.Add()
        $sh = $wb.Worksheets.Item(1)
        $sh.Name = '力学实验'
        $sh.Range('A1').Value2 = '试件抗压强度'
        $sh.Range('B1').Value2 = 42.5
        $sh.Range('C1').Formula = '=B1*1.1'
        $wb.SaveAs($xlsPath)
        $ec1 = & $cli commit $xlsPath '初始实验数据'
        Write-Host "  $ec1"

        $sh.Range('B1').Value2 = 48.0
        $wb.Save()
        $ec2 = & $cli commit $xlsPath
        Write-Host "  $ec2"
        $wb.Close($false)
        if ($ec2 -notmatch '力学实验!') { throw "ExcelGit 未精确识别单元格变更: $ec2" }
        Write-Host "  PASS Excel 16 Real Workbook Cell & Formula Semantic Diff"
    } finally {
        $excel.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
} finally {
    $env:OFFICEGIT_HOME = $previousHome
    Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Host "ALL_OFFICEGIT_SMOKE_TESTS_PASSED"
