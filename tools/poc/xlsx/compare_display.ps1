# PoC: C# 版の「画面の表示」の型（[PocXlsx.Format]::Display = $true）の本文を、Excel の画面の表示（Range.Text）とセルごとに比べる。
# Excel 側は、列幅で表示が変わらないよう使用範囲の列を自動調整してから読む（ブックは保存しない）。
# Range.Text はセル 1 つずつ COM で読むため遅い。-MaxCells を超えるシートは読まない。
#   .\tools\poc\xlsx\compare_display.ps1 -Path <ブックかフォルダ> -Out <結果のフォルダ>
param (
    [Parameter(Mandatory)] [string]$Path,
    [Parameter(Mandatory)] [string]$Out,
    [int]$MaxCells = 20000
)

$ErrorActionPreference = "Stop"
$repo = (Resolve-Path "$PSScriptRoot\..\..\..").Path
. "$repo\scripts\shared\core\text.ps1"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
if (-not ("PocXlsx.Reader" -as [type])) {
    Add-Type -Path "$PSScriptRoot\XlsxFast.cs", "$PSScriptRoot\XlsxScan.cs" -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
}
if (-not ("PocWin32c" -as [type])) {
    Add-Type -Namespace "" -Name PocWin32c -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
}
New-Item -ItemType Directory -Force $Out | Out-Null
$work = Join-Path $Out "work"
New-Item -ItemType Directory -Force $work | Out-Null
$item = Get-Item -LiteralPath $Path
$files = if ($item.PSIsContainer) { @(Get-ChildItem -LiteralPath $item.FullName -Recurse -File | Where-Object { $_.Extension -match '^\.(xlsx|xlsm)$' } | ForEach-Object { $_.FullName }) } else { @($item.FullName) }
$newLine = [string][char]0x2028

function ownCells([string]$copy) {
    # シート名 → @{ "行,列" = 文字 }
    [PocXlsx.Format]::Display = $true
    $result = @{}
    foreach ($sheet in [PocXlsx.Reader]::ExportBook($copy)) {
        $map = @{}
        $lines = $sheet.Text -split "`r`n"
        for ($r = 0; $r -lt $lines.Count; $r++) {
            $cells = splitTsvCells $lines[$r]
            for ($c = 0; $c -lt $cells.Count; $c++) { if ($cells[$c] -ne "") { $map["$($r + 1),$($c + 1)"] = $cells[$c] } }
        }
        $result[$sheet.Name] = $map
    }
    return $result
}

$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][PocWin32c]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
$diffLines = New-Object System.Collections.Generic.List[string]
$diffLines.Add("種類`tファイル`tシート`tセル`tExcel`t自前")
$summary = New-Object System.Collections.Generic.List[string]
try {
    $xl.DisplayAlerts = $false
    $xl.Visible = $false
    $xl.AutomationSecurity = 3
    $xl.EnableEvents = $false
    foreach ($f in $files) {
        $name = [System.IO.Path]::GetFileName($f)
        $copyDir = Join-Path $work "copy"
        if (Test-Path $copyDir) { Remove-Item -LiteralPath $copyDir -Recurse -Force }
        New-Item -ItemType Directory $copyDir | Out-Null
        $copy = Join-Path $copyDir $name
        Copy-Item -LiteralPath $f -Destination $copy
        try { $own = ownCells $copy } catch { $summary.Add("$name : 自前で失敗"); continue }
        $wb = $xl.Workbooks.Open($copy, 0, $true, [Type]::Missing, "dummy", "dummy", $true)
        try {
            foreach ($ws in @($wb.Worksheets)) {
                if ($ws.Visible -ne -1) { continue }
                $sheetName = $ws.Name
                $used = $ws.UsedRange
                $rows = $used.Rows.Count; $cols = $used.Columns.Count
                if ($rows * $cols -gt $MaxCells) { $summary.Add("$name / $sheetName : 大きいので読まない（$($rows * $cols) セル）"); continue }
                [void]$used.EntireColumn.AutoFit()
                $r0 = $used.Row; $c0 = $used.Column
                $map = $own[$sheetName]
                if ($null -eq $map) { $map = @{} }
                $same = 0; $diff = 0; $unsup = 0; $hash = 0; $fill = 0
                $seen = @{}
                for ($r = 0; $r -lt $rows; $r++) {
                    for ($c = 0; $c -lt $cols; $c++) {
                        $cell = $used.Cells.Item($r + 1, $c + 1)
                        $e = ([string]$cell.Text).Replace("`r`n", $newLine).Replace("`n", $newLine)
                        $key = "$($r0 + $r),$($c0 + $c)"
                        $seen[$key] = $true
                        $o = if ($map.ContainsKey($key)) { $map[$key] } else { "" }
                        if ($e -ceq $o) { if ($e -ne "") { $same++ }; continue }
                        $kind = "不一致"
                        if ($o.StartsWith("«未対応")) { $kind = "未対応"; $unsup++ }
                        elseif ($e -match '^#+$') { $kind = "####"; $hash++ }
                        elseif ($e.Trim() -ceq $o.Trim() -and ([string]$cell.NumberFormat).Contains("*")) { $kind = "埋め"; $fill++ }
                        else { $diff++ }
                        $diffLines.Add((@($kind, $name, $sheetName, ((toColumnName ($c0 + $c)) + ($r0 + $r)), $e, $o) | ForEach-Object { ("" + $_) -replace "[\t\r\n]", " " }) -join "`t")
                    }
                }
                $summary.Add("$name / $sheetName : 同じ $same / 不一致 $diff / 未対応 $unsup / #### $hash / 埋め $fill")
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($used)
            }
        } finally {
            $wb.Close($false)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb)
        }
    }
} finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $p = Get-Process -Id $xlPid -ErrorAction SilentlyContinue
    if ($p -and -not $p.WaitForExit(10000)) { Stop-Process -Id $xlPid -Force }
}
[System.IO.File]::WriteAllLines((Join-Path $Out "diff.tsv"), $diffLines, (New-Object System.Text.UTF8Encoding($true)))
[System.IO.File]::WriteAllLines((Join-Path $Out "summary.txt"), $summary, (New-Object System.Text.UTF8Encoding($true)))
$summary
