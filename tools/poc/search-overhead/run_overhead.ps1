# PoC（製品には入れない）: 語ごと・直しごとに measure_overhead.ps1 を別のプロセスで起こし、同じ run の中で直しの前後を交互に測る。
#   -Variants … 直しの並び（; 区切り）。1 つは measure_overhead.ps1 の -Fix の値（none は直しなし）。先頭に W: を付けると -WaitReady（用意を待ってから要求を送る）
#   -Rounds   … 組の数。組 0 は捨てる（warmup-*.json）。組 1 から overhead-*.json。奇数の組は直しの順を逆にする
#   -Check    … 当たりの確かめ: 全部の語を止めずに（Stop none）、温まった状態で 2 回ずつ（2 回目は開いたままの区画などを使う）、-CheckVariants の直しで測る（check-*.json）
# 語ごとの止め方（tools\poc\search-overhead の内訳で見る所）: 索引で絞れない語・上限近くに散らばる語は 1 画面分、最初の当たりが頭の 1 文字は最初の 1 件で止める。
# 索引で絞れる語は表がそろうまで（上限を超えたと分かった時刻か、終わり）。最初の当たりが後ろだけの語（目標の外）と、本文を読む時間が大半の散らばる組は、-Check だけで測る。
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string]$Index,
    [Parameter(Mandatory = $true)][string]$Words,
    [Parameter(Mandatory = $true)][string]$Raw,
    [int]$Rounds = 5,
    [string]$Variants = "none;enum;warm;segcache;enum,reuse,warm,segcache;W:none;W:enum,reuse,warm,segcache,prewarm",
    [string]$CheckVariants = "none;all",
    [switch]$ColdCache,
    [switch]$Check
)

$ErrorActionPreference = "Stop"
$utf8 = New-Object System.Text.UTF8Encoding($false)
[void][System.IO.Directory]::CreateDirectory($Raw)
$stopOf = @{
    "大量" = "page"; "正規表現" = "page"; "上限近くに散らばる" = "page"
    "1 文字（頭に近い）" = "first"; "1 文字（後ろだけ）" = "skip"; "散らばる組" = "skip"; "散らばる組（4 文字）" = "skip"
}
$rows = @([System.IO.File]::ReadAllLines((Resolve-Path -LiteralPath $Words).ProviderPath, [System.Text.Encoding]::UTF8) | Select-Object -Skip 1 | Where-Object { $_ })
$wordFiles = New-Object System.Collections.Generic.List[object]
for ($i = 0; $i -lt $rows.Count; $i++) {
    $cols = $rows[$i].Split("`t")
    $file = Join-Path $Raw "word-$i.json"
    [System.IO.File]::WriteAllText($file, ([pscustomobject]@{ Name = $cols[0]; Word = $cols[1]; Regex = ($cols[2] -eq "true") } | ConvertTo-Json), $utf8)
    $stop = if ($stopOf.ContainsKey($cols[0])) { $stopOf[$cols[0]] } else { "shown" }
    $wordFiles.Add(@{ Index = $i; Name = $cols[0]; File = $file; Stop = $stop })
}
$script = Join-Path $PSScriptRoot "measure_overhead.ps1"

function invokeMeasure($word, [string]$variant, [string]$stop, [int]$count, [bool]$cold, [string]$out) {
    $wait = $variant.StartsWith("W:")
    $fix = if ($wait) { $variant.Substring(2) } else { $variant }
    if ($fix -eq "none") { $fix = "" }
    $arguments = @("-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $script, "-Tool", $Tool, "-Index", $Index, "-WordFile", $word.File, "-Count", $count, "-Stop", $stop, "-Out", $out)
    if ($fix) { $arguments += @("-Fix", $fix) }
    if ($cold) { $arguments += "-ColdCache" }
    if ($wait) { $arguments += "-WaitReady" }
    & powershell.exe @arguments
    if ($LASTEXITCODE) { throw "measure_overhead.ps1 が失敗しました（$($word.Name) / $variant）" }
}

if ($Check) {
    foreach ($word in $wordFiles) {
        foreach ($variant in $CheckVariants.Split(";")) {
            $tag = $variant.Replace(":", "_").Replace(",", "+")
            invokeMeasure $word $variant "none" 2 $false (Join-Path $Raw ("check-{0:D2}-{1}.json" -f $word.Index, $tag))
        }
    }
    return
}

$list = @($Variants.Split(";"))
for ($round = 0; $round -le $Rounds; $round++) {
    $order = if ($round % 2 -eq 1) { [array]::Reverse($list); $list.Clone(); [array]::Reverse($list) } else { $list }
    foreach ($word in $wordFiles) {
        if ($word.Stop -eq "skip") { continue }
        foreach ($variant in $order) {
            $tag = $variant.Replace(":", "_").Replace(",", "+")
            $prefix = if ($round -eq 0) { "warmup" } else { "overhead" }
            invokeMeasure $word $variant $word.Stop 2 ([bool]$ColdCache) (Join-Path $Raw ("{0}-{1:D2}-{2}-{3}.json" -f $prefix, $word.Index, $tag, $round))
        }
    }
}
