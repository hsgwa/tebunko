# PoC: 制限言語モードで、DLL を読み込む関数の形が例外を出さないかを確かめ、clm.json に書く（製品のコードではない）。
# 新しい powershell.exe で clm_child.ps1 を 3 通りに動かす:
#   full    … そのまま（FullLanguage。形が読み込めることの対照）
#   process … プロセスの環境変数 __PSLockdownPolicy=4
#   machine … マシンの環境変数 __PSLockdownPolicy=4（CI の実行機の上だけ。終わったら必ず消す）
#   .\tools\poc\native-load\check_clm.ps1 -Dll <DLL> -Out <結果のフォルダ>
param (
    [Parameter(Mandatory = $true)][string]$Dll,
    [Parameter(Mandatory = $true)][string]$Out
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\defender.ps1".Replace('`', '``')))
[void][System.IO.Directory]::CreateDirectory($Out)
$child = Join-Path $PSScriptRoot "clm_child.ps1"

function invokeClmChild([hashtable]$environment) {
    # 子を動かし、標準出力の行・標準エラー・終了コードと、行から読んだ結果を返す
    $psi = New-Object System.Diagnostics.ProcessStartInfo
    $psi.FileName = Join-Path $env:WINDIR "System32\WindowsPowerShell\v1.0\powershell.exe"
    $psi.Arguments = ('-NoProfile -ExecutionPolicy Bypass -File "{0}" -Dll "{1}"' -f $child, $Dll)
    $psi.UseShellExecute = $false
    $psi.RedirectStandardOutput = $true
    $psi.RedirectStandardError = $true
    $psi.StandardOutputEncoding = [System.Text.Encoding]::UTF8
    foreach ($key in $environment.Keys) { $psi.EnvironmentVariables[$key] = $environment[$key] }
    $p = [System.Diagnostics.Process]::Start($psi)
    $stderrTask = $p.StandardError.ReadToEndAsync()
    $stdout = $p.StandardOutput.ReadToEnd()
    $p.WaitForExit()
    $lines = @($stdout -split "`r?`n" | Where-Object { $_ -ne "" })
    $r = [ordered]@{ ExitCode = $p.ExitCode; Mode = $null; Loaded = $false; Good = $null; Bad = $null; Traps = @(); End = $false; Stdout = $lines; Stderr = $stderrTask.Result.Trim() }
    $traps = New-Object System.Collections.Generic.List[string]
    foreach ($line in $lines) {
        $f = $line -split "`t"
        switch ($f[0]) {
            "MODE" { $r.Mode = $f[1] }
            "LOADED" { $r.Loaded = $true }
            "GOOD" { $r.Good = [ordered]@{ ReturnedNull = ($f[1] -eq "True"); NewErrors = [int]$f[2]; Value = $f[3] } }
            "BAD" { $r.Bad = [ordered]@{ ReturnedNull = ($f[1] -eq "True"); NewErrors = [int]$f[2]; Value = $f[3] } }
            "TRAP" { $traps.Add(($f[1..($f.Count - 1)] -join " | ")) }
            "END" { $r.End = $true }
        }
    }
    $r.Traps = $traps.ToArray()
    return $r
}

$result = [ordered]@{}
$result.full = invokeClmChild @{}
$result.process = invokeClmChild @{ "__PSLockdownPolicy" = "4" }
if (isCiRunner) {
    try {
        [Environment]::SetEnvironmentVariable("__PSLockdownPolicy", "4", "Machine")
        $result.machine = invokeClmChild @{}
    } finally {
        [Environment]::SetEnvironmentVariable("__PSLockdownPolicy", $null, "Machine")
    }
    $result.machineRemoved = ($null -eq [Environment]::GetEnvironmentVariable("__PSLockdownPolicy", "Machine"))
}
# 制限言語モードで動いた回のうち、言語モードを先に見る形が、例外も新しいエラーも出さずに $null を返したか
$clm = @($result.Values | Where-Object { $_ -is [System.Collections.IDictionary] -and $_.Mode -eq "ConstrainedLanguage" })
$result.ConstrainedRuns = $clm.Count
$result.GoodShapeOk = ($clm.Count -gt 0 -and @($clm | Where-Object { !($_.Good -and $_.Good.ReturnedNull -and $_.Good.NewErrors -eq 0 -and $_.End) }).Count -eq 0)
$result.FullShapeOk = ($result.full.Mode -eq "FullLanguage" -and $result.full.Good -and !$result.full.Good.ReturnedNull -and $result.full.Good.Value.Length -eq 64)
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "clm.json"), ($result | ConvertTo-Json -Depth 5), $utf8)
foreach ($k in @("full", "process", "machine")) {
    if (!$result.Contains($k)) { continue }
    $r = $result[$k]
    Write-Information ("{0}: mode {1} / good {2} / bad {3} / traps {4} / end {5}" -f $k, $r.Mode, ($r.Good | ConvertTo-Json -Compress), ($r.Bad | ConvertTo-Json -Compress), ($r.Traps -join " ; "), $r.End) -InformationAction Continue
}
if (!$result.GoodShapeOk -or !$result.FullShapeOk) { throw "言語モードの確かめが通りませんでした（clm.json を見る）。" }
