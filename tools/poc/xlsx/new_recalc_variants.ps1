# PoC: Excel が開くときに数式を全部計算し直す条件を絞るため、excel_tampered.xlsx（D1 のキャッシュ値だけ 999）から
# 部品を 1 つずつ変えたブックを作る。D1 が 4 なら計算し直した、999 ならしていない。
#   no_calcchain.xlsx … xl/calcChain.xml を消す
#   no_app.xlsx       … docProps/app.xml を消す
#   app_other.xlsx    … docProps/app.xml の Application を別のアプリの名前にする
#   calcid_old.xlsx   … calcPr の calcId を古い値（124519）にする
#   calcid_none.xlsx  … calcPr の calcId を消す
#   fullcalc.xlsx     … calcPr に fullCalcOnLoad="1" を足す
param ([Parameter(Mandatory)] [string]$Source, [Parameter(Mandatory)] [string]$Out)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
New-Item -ItemType Directory -Force $Out | Out-Null
$utf8 = New-Object Text.UTF8Encoding($false)

function editZip([string]$path, [scriptblock]$edit) {
    $fs = [IO.File]::Open($path, "Open", "ReadWrite")
    $zip = New-Object IO.Compression.ZipArchive($fs, [IO.Compression.ZipArchiveMode]::Update)
    try { & $edit $zip } finally { $zip.Dispose(); $fs.Dispose() }
}
function readEntry($zip, [string]$name) { $e = $zip.GetEntry($name); $r = New-Object IO.StreamReader($e.Open()); try { $r.ReadToEnd() } finally { $r.Dispose() } }
function writeEntry($zip, [string]$name, [string]$text) {
    $old = $zip.GetEntry($name); if ($old) { $old.Delete() }
    $w = New-Object IO.StreamWriter($zip.CreateEntry($name).Open(), $utf8); $w.Write($text); $w.Dispose()
}
function variant([string]$name, [scriptblock]$edit) {
    $path = Join-Path $Out $name
    Copy-Item -LiteralPath $Source -Destination $path -Force
    editZip $path $edit
}

variant "no_calcchain.xlsx" {
    param($zip)
    $zip.GetEntry("xl/calcChain.xml").Delete()
    writeEntry $zip "xl/_rels/workbook.xml.rels" ((readEntry $zip "xl/_rels/workbook.xml.rels") -replace '<Relationship [^>]*calcChain[^>]*/>', '')
    writeEntry $zip "[Content_Types].xml" ((readEntry $zip "[Content_Types].xml") -replace '<Override [^>]*calcChain[^>]*/>', '')
}
variant "no_app.xlsx" {
    param($zip)
    $zip.GetEntry("docProps/app.xml").Delete()
    writeEntry $zip "_rels/.rels" ((readEntry $zip "_rels/.rels") -replace '<Relationship [^>]*app\.xml[^>]*/>', '')
    writeEntry $zip "[Content_Types].xml" ((readEntry $zip "[Content_Types].xml") -replace '<Override [^>]*app\.xml[^>]*/>', '')
}
variant "app_other.xlsx" {
    param($zip)
    writeEntry $zip "docProps/app.xml" ((readEntry $zip "docProps/app.xml") -replace '<Application>[^<]*</Application>', '<Application>OtherApp</Application>')
}
variant "calcid_old.xlsx" {
    param($zip)
    writeEntry $zip "xl/workbook.xml" ((readEntry $zip "xl/workbook.xml") -replace 'calcId="\d+"', 'calcId="124519"')
}
variant "calcid_none.xlsx" {
    param($zip)
    writeEntry $zip "xl/workbook.xml" ((readEntry $zip "xl/workbook.xml") -replace ' calcId="\d+"', '')
}
variant "fullcalc.xlsx" {
    param($zip)
    writeEntry $zip "xl/workbook.xml" ((readEntry $zip "xl/workbook.xml") -replace '<calcPr ', '<calcPr fullCalcOnLoad="1" ')
}
Write-Output "作成: $Out"
