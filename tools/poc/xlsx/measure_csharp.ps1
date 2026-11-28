# PoC: セルの読み取り（共有文字列とシートの流れ読み）を C#（Add-Type。実行時に .NET Framework の csc でコンパイル）で
# 書いたときの速さを測る。書式の再現は含まない（PowerShell 版の読みとの比較の目安）。
#   .\tools\poc\xlsx\measure_csharp.ps1 -Path tests\testdata\office\Excel\大量データ.xlsx
param ([Parameter(Mandatory)] [string]$Path, [int]$Repeat = 3)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
$source = @'
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

public static class PocXlsxFast {
    public static string[] ReadSharedStrings(ZipArchive zip, string name) {
        var list = new List<string>();
        var entry = zip.GetEntry(name);
        if (entry == null) return list.ToArray();
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit };
        using (var stream = entry.Open())
        using (var r = XmlReader.Create(stream, settings)) {
            var sb = new StringBuilder();
            bool inT = false, inPh = false;
            while (r.Read()) {
                switch (r.NodeType) {
                    case XmlNodeType.Element:
                        if (r.LocalName == "si") { sb.Clear(); if (r.IsEmptyElement) list.Add(""); }
                        else if (r.LocalName == "rPh") inPh = !r.IsEmptyElement;
                        else if (r.LocalName == "t") inT = !r.IsEmptyElement;
                        break;
                    case XmlNodeType.EndElement:
                        if (r.LocalName == "si") list.Add(sb.ToString());
                        else if (r.LocalName == "rPh") inPh = false;
                        else if (r.LocalName == "t") inT = false;
                        break;
                    case XmlNodeType.Text: case XmlNodeType.SignificantWhitespace: case XmlNodeType.Whitespace: case XmlNodeType.CDATA:
                        if (inT && !inPh) sb.Append(r.Value);
                        break;
                }
            }
        }
        return list.ToArray();
    }

    // セル数を返す。各セルの (行, 列, 型, スタイル, 値) を読み、文字のセルは共有文字列を引き、数値は double にする
    public static int ReadSheet(ZipArchive zip, string name, string[] sst, out long chars) {
        chars = 0;
        int count = 0;
        var entry = zip.GetEntry(name);
        var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit };
        using (var stream = entry.Open())
        using (var r = XmlReader.Create(stream, settings)) {
            string t = null; int s = 0; bool inV = false; var vb = new StringBuilder();
            while (r.Read()) {
                if (r.NodeType == XmlNodeType.Element) {
                    string n = r.LocalName;
                    if (n == "c") { t = r.GetAttribute("t"); var sa = r.GetAttribute("s"); s = sa == null ? 0 : int.Parse(sa); r.GetAttribute("r"); vb.Clear(); if (r.IsEmptyElement) count++; }
                    else if (n == "v") inV = !r.IsEmptyElement;
                } else if (r.NodeType == XmlNodeType.EndElement) {
                    string n = r.LocalName;
                    if (n == "v") inV = false;
                    else if (n == "c") {
                        count++;
                        string v = vb.ToString();
                        if (t == "s") chars += sst[int.Parse(v)].Length;
                        else if (t == null || t == "n") { if (v.Length > 0) { double d = double.Parse(v, System.Globalization.CultureInfo.InvariantCulture); chars += d.ToString("R").Length; } }
                        else chars += v.Length;
                    }
                } else if (inV && (r.NodeType == XmlNodeType.Text)) vb.Append(r.Value);
            }
        }
        return count;
    }
}
'@
if (-not ("PocXlsxFast" -as [type])) {
    Add-Type -TypeDefinition $source -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
}
. "$PSScriptRoot\xlsx_cells.ps1"
$full = (Resolve-Path $Path).Path
$wbInfo = pocReadWorkbook $full
$parts = @($wbInfo.Sheets | Where-Object { $_.Type -like "*/worksheet" } | ForEach-Object { $_.Part })
$wbInfo.Zip.Dispose()
for ($i = 0; $i -lt $Repeat; $i++) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $stream = [IO.File]::OpenRead($full)
    $zip = New-Object IO.Compression.ZipArchive($stream, [IO.Compression.ZipArchiveMode]::Read, $false)
    $sst = [PocXlsxFast]::ReadSharedStrings($zip, "xl/sharedStrings.xml")
    $t1 = $sw.ElapsedMilliseconds
    $cells = 0; $chars = 0L
    foreach ($p in $parts) { $c = 0L; $cells += [PocXlsxFast]::ReadSheet($zip, $p, $sst, [ref]$c); $chars += $c }
    $zip.Dispose()
    "回 $($i + 1): 共有文字列 $($sst.Count) 件 $t1 ms / 合計 $($sw.ElapsedMilliseconds) ms / セル $cells / 文字 $chars"
}
