# PoC: Excel 自身が保存したブックで、開いたときに数式が計算し直されるかを確かめるための試験ブックを作る。
#   excel_saved.xlsx        … Excel が保存したまま（キャッシュ値は正しい）
#   excel_tampered.xlsx     … 上の D1（=A1*2）のキャッシュ値だけを 999 に書き換えたもの（計算し直すなら 4、しないなら 999）
#   excel_manual_saved.xlsx … 計算を手動にして保存し、その後に A1 を変えた（D1 が古い値のまま保存される）
# Excel はこのスクリプトが起動した 1 本だけを使い、終わりに PID で止める。
param ([Parameter(Mandatory)] [string]$Out)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
if (-not ("PocWin32b" -as [type])) {
    Add-Type -Namespace "" -Name PocWin32b -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
}
New-Item -ItemType Directory -Force $Out | Out-Null
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][PocWin32b]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Range("A1").Value2 = 2
    $ws.Range("B1").Formula = "=RAND()"
    $ws.Range("C1").Formula = "=NOW()"
    $ws.Range("D1").Formula = "=A1*2"
    $ws.Range("E1").Formula = '="x"&A1'
    $ws.Range("F1").Formula = "=INDIRECT(""A1"")"
    $ws.Range("G1").Formula = "=OFFSET(A1,0,0)"
    $ws.Range("H1").Formula = "=CELL(""filename"")"
    $ws.Range("I1").Formula = "=TODAY()"
    $ws.Range("C1").NumberFormat = "yyyy/mm/dd hh:mm:ss"
    $ws.Range("I1").NumberFormat = "yyyy/mm/dd"
    $saved = Join-Path $Out "excel_saved.xlsx"
    if (Test-Path $saved) { Remove-Item $saved -Force }
    $wb.SaveAs($saved, 51)
    # 手動の計算で保存: A1 を 10 にしても D1 は 4 のまま
    $xl.Calculation = -4135
    $ws.Range("A1").Value2 = 10
    $manual = Join-Path $Out "excel_manual_saved.xlsx"
    if (Test-Path $manual) { Remove-Item $manual -Force }
    $xl.CalculateBeforeSave = $false
    $wb.SaveAs($manual, 51)
    $xl.Calculation = -4105
    $wb.Close($false)
} finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $p = Get-Process -Id $xlPid -ErrorAction SilentlyContinue
    if ($p -and -not $p.WaitForExit(10000)) { Stop-Process -Id $xlPid -Force }
}

# D1 のキャッシュ値だけを書き換える
$tampered = Join-Path $Out "excel_tampered.xlsx"
Copy-Item -LiteralPath $saved -Destination $tampered -Force
$fs = [IO.File]::Open($tampered, "Open", "ReadWrite")
$zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Update)
$entry = $zip.GetEntry("xl/worksheets/sheet1.xml")
$reader = New-Object IO.StreamReader($entry.Open())
$xml = $reader.ReadToEnd(); $reader.Dispose()
$new = [regex]::Replace($xml, '(<c r="D1"[^>]*><f>[^<]*</f><v>)[^<]*(</v>)', '${1}999${2}')
if ($new -eq $xml) { throw "D1 を書き換えられなかった" }
$entry.Delete()
$e2 = $zip.CreateEntry("xl/worksheets/sheet1.xml")
$w = New-Object IO.StreamWriter($e2.Open(), (New-Object Text.UTF8Encoding($false)))
$w.Write($new); $w.Dispose()
$zip.Dispose(); $fs.Dispose()
Write-Output "作成: $Out"
