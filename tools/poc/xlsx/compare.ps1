# PoC: 同じブックを、今の取り込み（Excel のテキスト保存 → formatTsv）と自前の読み（ZIP → 書式の再現 → TSV）で
# 本文にし、シートごと・セルごとに突き合わせる。結果を -Out のフォルダに result.json と diff.tsv で書く。
#
#   .\tools\poc\xlsx\compare.ps1 -Path tests\testdata\office\Excel -Out <出力のフォルダ>
#
# Excel はこのスクリプトが起動した 1 本だけを使い、終わりに PID で止める（利用者の Excel には触らない）。
# -Calculation Manual で、開くときの再計算を止めた Excel の結果とも比べられる。
param (
    [Parameter(Mandatory)] [string[]]$Path,
    [Parameter(Mandatory)] [string]$Out,
    [ValidateSet("Default", "Manual")] [string]$Calculation = "Default",
    [int]$MaxDiffPerSheet = 50,
    [ValidateSet("PowerShell", "CSharp")] [string]$Engine = "PowerShell"
)

$ErrorActionPreference = "Stop"
$repo = (Resolve-Path "$PSScriptRoot\..\..\..").Path
. "$repo\scripts\shared\core\text.ps1"
. "$PSScriptRoot\xlsx_cells.ps1"
. "$PSScriptRoot\number_format.ps1"
. "$PSScriptRoot\xlsx_tsv.ps1"
if ($Engine -eq "CSharp" -and -not ("PocXlsx.Reader" -as [type])) {
    Add-Type -Path "$PSScriptRoot\XlsxFast.cs", "$PSScriptRoot\XlsxScan.cs" -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
}
# 製品の copyDataRangeToTempSheet（使用範囲の縮め）をそのまま使う。依存する 2 つだけ足す
. "$repo\scripts\tebunko\indexer\extract_office.ps1"
function releaseComObject($o) { if ($null -ne $o) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) } }
function writeIndexerLog([string]$m, [string]$c) { Write-Warning $m }

if (-not ("PocWin32" -as [type])) {
    Add-Type -Namespace "" -Name PocWin32 -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
}

New-Item -ItemType Directory -Force $Out | Out-Null
$work = Join-Path $Out "work"
New-Item -ItemType Directory -Force $work | Out-Null

$files = New-Object System.Collections.Generic.List[string]
foreach ($p in $Path) {
    $item = Get-Item -LiteralPath $p
    if ($item.PSIsContainer) {
        Get-ChildItem -LiteralPath $item.FullName -Recurse -File | Where-Object { $_.Extension -match '^\.(xlsx|xlsm)$' } | ForEach-Object { $files.Add($_.FullName) }
    } else { $files.Add($item.FullName) }
}

function exportWithExcel($xl, [string]$copyPath) {
    # 製品の extractWorkbook と同じ手順（使用範囲の縮めは省く）。シート名 → formatTsv 後の文字
    $result = [ordered]@{}
    $tmpFiles = New-Object System.Collections.Generic.List[object]
    $wb = $xl.Workbooks.Open($copyPath, 0, $true, [Type]::Missing, "dummy", "dummy", $true)
    try {
        foreach ($ws in @($wb.Worksheets)) {
            if ($ws.Visible -ne -1) { continue }
            # テキスト保存はシートの名前をファイル名に変えるため、先に控える
            $sheetName = $ws.Name
            $tmp = Join-Path $work ("sheet{0}.tmp" -f $ws.Index)
            $temp = copyDataRangeToTempSheet $wb $ws
            $target = if ($temp) { $temp } else { $ws }
            try {
                $used = $target.UsedRange
                $firstRow = $used.Row; $firstColumn = $used.Column
                [void]$target.Activate()
                [void]$target.SaveAs($tmp, 42)
            } finally {
                if ($temp) { [void]$temp.Delete() }
            }
            $tmpFiles.Add(@($sheetName, $tmp, $firstRow, $firstColumn))
        }
    } finally {
        $wb.Close($false)
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
    }
    foreach ($t in $tmpFiles) {
        $result[$t[0]] = formatTsv ([System.IO.File]::ReadAllText($t[1])) $t[2] $t[3]
        Remove-Item -LiteralPath $t[1] -Force
    }
    return $result
}

function exportOwnCSharp([string]$copyPath, [hashtable]$cellMaps, [hashtable]$unsupported) {
    # C# 版（XlsxFast.cs）。セルごとの書式の情報は持たない（違いの表の書式の列は空になる）
    $result = [ordered]@{}
    foreach ($sheet in [PocXlsx.Reader]::ExportBook($copyPath)) {
        $result[$sheet.Name] = $sheet.Text
        $cellMaps[$sheet.Name] = @{ Map = @{} }
        if ($sheet.UnsupportedParts.Count -gt 0) { $unsupported[$sheet.Name] = (($sheet.UnsupportedParts | Group-Object | ForEach-Object { "$($_.Name)×$($_.Count)" }) -join ", ") }
    }
    return $result
}

function exportOwn([string]$copyPath, [hashtable]$cellMaps, [hashtable]$unsupported) {
    if ($Engine -eq "CSharp") {
        try { return (exportOwnCSharp $copyPath $cellMaps $unsupported) }
        catch { if ($_.Exception.InnerException -is [PocXlsx.Unsupported]) { throw [PocUnsupported]::new($_.Exception.InnerException.Part, $_.Exception.InnerException.Message) }; throw }
    }
    $result = [ordered]@{}
    $wb = pocReadWorkbook $copyPath
    try {
        if ($wb.Strict) { throw [PocUnsupported]::new("strict", "Strict OOXML") }
        foreach ($s in $wb.Sheets) {
            if ($s.State -eq "hidden" -or $s.State -eq "veryHidden") { continue }
            if ($s.Type -notlike "*/worksheet") { continue }
            $info = pocReadSheetCells $wb.Zip $s.Part
            $map = @{}
            $unsup = New-Object System.Collections.Generic.List[object]
            $cellMaps[$s.Name] = @{ Map = $map; Info = $info }
            $result[$s.Name] = formatTsv (pocBuildSheetTsv $wb $info $map $unsup) 1 1
            if ($unsup.Count -gt 0) {
                $unsupported[$s.Name] = (($unsup | Group-Object { $_.Part } | ForEach-Object { "$($_.Name)×$($_.Count)" }) -join ", ")
            }
        }
        return $result
    } finally { $wb.Zip.Dispose() }
}

function compareSheet([string]$excelText, [string]$ownText, $cellInfo, [hashtable]$wbInfo) {
    $diffs = New-Object System.Collections.Generic.List[object]
    $a = $excelText -split "`r`n"; $b = $ownText -split "`r`n"
    $n = [math]::Max($a.Count, $b.Count)
    for ($r = 0; $r -lt $n; $r++) {
        $la = if ($r -lt $a.Count) { $a[$r] } else { "" }
        $lb = if ($r -lt $b.Count) { $b[$r] } else { "" }
        if ($la -ceq $lb) { continue }
        $ca = splitTsvCells $la; $cb = splitTsvCells $lb
        $m = [math]::Max($ca.Count, $cb.Count)
        for ($c = 0; $c -lt $m; $c++) {
            $xa = if ($c -lt $ca.Count) { $ca[$c] } else { "" }
            $xb = if ($c -lt $cb.Count) { $cb[$c] } else { "" }
            if ($xa -ceq $xb) { continue }
            $cell = $cellInfo.Map["$($r + 1),$($c + 1)"]
            $code = $null
            if ($cell) { try { $code = pocGetFormatCode $wbInfo.Styles $cell.S } catch { $code = "?" } }
            $diffs.Add([ordered]@{
                Ref = (toColumnName ($c + 1)) + ($r + 1); Excel = $xa; Own = $xb
                Type = $(if ($cell) { $cell.T } else { $null }); Raw = $(if ($cell) { $cell.V } else { $null }); Format = $code
            })
        }
    }
    return , $diffs  # 1 件のとき配列が開かれて辞書のキーの数を数えないように
}

$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][PocWin32]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
Write-Output "Excel PID $xlPid / 版 $($xl.Version) / 言語 $($xl.LanguageSettings.LanguageID(2))"
$report = [ordered]@{ ExcelVersion = $xl.Version; Language = $xl.LanguageSettings.LanguageID(2); Calculation = $Calculation; Files = (New-Object System.Collections.Generic.List[object]) }
$diffLines = New-Object System.Collections.Generic.List[string]
$diffLines.Add("種類`tファイル`tシート`tセル`tExcel`t自前`t型`t生の値`t書式")
try {
    $xl.DisplayAlerts = $false
    $xl.Visible = $false
    $xl.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
    $xl.EnableEvents = $false
    if ($Calculation -eq "Manual") {
        $blank = $xl.Workbooks.Add()
        $xl.Calculation = -4135  # xlCalculationManual
        $xl.CalculateBeforeSave = $false
    }
    $i = 0
    foreach ($f in $files) {
        $i++
        $rel = $f
        if ($f.StartsWith($repo)) { $rel = $f.Substring($repo.Length + 1) }
        Write-Output "[$i/$($files.Count)] $rel"
        $entry = [ordered]@{ File = $rel; Status = ""; Sheets = (New-Object System.Collections.Generic.List[object]) }
        $copyDir = Join-Path $work "copy"
        if (Test-Path $copyDir) { Remove-Item -LiteralPath $copyDir -Recurse -Force }
        New-Item -ItemType Directory $copyDir | Out-Null
        $copy = Join-Path $copyDir ([System.IO.Path]::GetFileName($f))
        Copy-Item -LiteralPath $f -Destination $copy
        $excel = $null; $own = $null
        $cellMaps = @{}; $unsupported = @{}
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        try { $excel = exportWithExcel $xl $copy } catch { $entry.Status = "Excel で失敗: $($_.Exception.Message)" }
        $entry.ExcelMs = $sw.ElapsedMilliseconds
        $sw.Restart()
        try { $own = exportOwn $copy $cellMaps $unsupported } catch [PocUnsupported] { $entry.Status = "自前は対象外: $($_.Exception.Part): $($_.Exception.Message)" } catch { $entry.Status = "自前で失敗: $($_.Exception.Message)" }
        $entry.OwnMs = $sw.ElapsedMilliseconds
        if ($excel -and $own) {
            $wbInfo = pocReadWorkbook $copy; $wbInfo.Zip.Dispose()
            $names = New-Object System.Collections.Generic.List[string]
            foreach ($k in $excel.Keys) { $names.Add($k) }
            foreach ($k in $own.Keys) { if (-not $names.Contains($k)) { $names.Add($k) } }
            $allSame = $true
            foreach ($name in $names) {
                $sheet = [ordered]@{ Name = $name; Status = "" ; Diffs = 0 }
                if (-not $excel.Contains($name)) { $sheet.Status = "自前だけにある"; $allSame = $false }
                elseif (-not $own.Contains($name)) { $sheet.Status = "Excel だけにある"; $allSame = $false }
                elseif ($excel[$name] -ceq $own[$name]) { $sheet.Status = "同じ" }
                else {
                    $diffs = compareSheet $excel[$name] $own[$name] $cellMaps[$name] $wbInfo
                    $unsupCount = @($diffs | Where-Object { $_.Own.StartsWith("«未対応") }).Count
                    $sheet.Status = "違う"; $sheet.Diffs = $diffs.Count - $unsupCount; $sheet.Unsupported = $unsupCount; $allSame = $false
                    if ($unsupported.ContainsKey($name)) { $sheet.UnsupportedParts = $unsupported[$name] }
                    if ($diffs.Count -eq 0) { $sheet.Status = "違う（セルは同じ。行の数か空白）" }
                    $k = 0
                    foreach ($d in $diffs) {
                        if ($k++ -ge $MaxDiffPerSheet) { break }
                        $kind = if ($d.Own.StartsWith("«未対応")) { "未対応" } else { "不一致" }
                        $diffLines.Add((@($kind, $rel, $name, $d.Ref, $d.Excel, $d.Own, $d.Type, $d.Raw, $d.Format) | ForEach-Object { ("" + $_) -replace "[\t\r\n]", " " }) -join "`t")
                    }
                }
                $entry.Sheets.Add($sheet)
            }
            $entry.Status = if ($allSame) { "同じ" } else { "違いあり" }
            # 両方の本文を残す（調べるため）。ファイル名は「ブック__シート.excel.tsv / .own.tsv」
            $keep = Join-Path $Out "text"
            New-Item -ItemType Directory -Force $keep | Out-Null
            $utf8 = New-Object System.Text.UTF8Encoding($true)
            foreach ($name in $names) {
                $safe = ([System.IO.Path]::GetFileName($f) + "__" + $name)
                foreach ($ch in ([System.IO.Path]::GetInvalidFileNameChars() + [char[]]'[]')) { $safe = $safe.Replace([string]$ch, "_") }
                $base = Join-Path $keep $safe
                if ($excel.Contains($name)) { [System.IO.File]::WriteAllText("$base.excel.tsv", [string]$excel[$name], $utf8) }
                if ($own.Contains($name)) { [System.IO.File]::WriteAllText("$base.own.tsv", [string]$own[$name], $utf8) }
            }
        }
        $report.Files.Add($entry)
        Write-Output "    $($entry.Status)  Excel $($entry.ExcelMs) ms / 自前 $($entry.OwnMs) ms"
    }
} finally {
    if ($Calculation -eq "Manual" -and $blank) { $blank.Close($false); [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($blank) }
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $proc = Get-Process -Id $xlPid -ErrorAction SilentlyContinue
    if ($proc) { if (-not $proc.WaitForExit(10000)) { Stop-Process -Id $xlPid -Force } }
}

$report | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $Out "result.json") -Encoding UTF8
[System.IO.File]::WriteAllLines((Join-Path $Out "diff.tsv"), $diffLines, (New-Object System.Text.UTF8Encoding($true)))
$same = @($report.Files | Where-Object { $_.Status -eq "同じ" }).Count
Write-Output "同じ $same / $($report.Files.Count) 冊。結果: $Out"
