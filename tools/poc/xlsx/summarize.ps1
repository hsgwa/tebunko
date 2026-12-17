# PoC: compare.ps1 の diff.tsv を、書式ごと（-By Format）かファイルごと（-By File）にまとめて出す
param (
    [Parameter(Mandatory)] [string]$Out,
    [ValidateSet("Format", "File")] [string]$By = "Format",
    [string]$FileLike = "*",
    [int]$Examples = 4
)
$rows = Get-Content -LiteralPath (Join-Path $Out "diff.tsv") -Encoding UTF8 | Select-Object -Skip 1 | ForEach-Object {
    $f = $_ -split "`t"
    [pscustomobject]@{ K = $f[0]; File = $f[1].Split('\')[-1]; Sheet = $f[2]; Ref = $f[3]; E = $f[4]; O = $f[5]; T = $f[6]; Raw = $f[7]; Fmt = $f[8] }
} | Where-Object { $_.File -like $FileLike }
$key = if ($By -eq "Format") { { "$($_.K) [$($_.Fmt)]" } } else { { "$($_.K) $($_.File) / $($_.Sheet)" } }
$rows | Group-Object $key | Sort-Object Count -Descending | ForEach-Object {
    "{0}  ×{1}" -f $_.Name, $_.Count
    $_.Group | Select-Object -First $Examples | ForEach-Object {
        $e = if ($_.E.Length -gt 70) { $_.E.Substring(0, 70) + "…($($_.E.Length))" } else { $_.E }
        $o = if ($_.O.Length -gt 70) { $_.O.Substring(0, 70) + "…($($_.O.Length))" } else { $_.O }
        "    {0} raw={1} t={2} fmt=[{3}]  E=[{4}]  O=[{5}]" -f $_.Ref, $_.Raw, $_.T, $_.Fmt, $e, $o
    }
}
