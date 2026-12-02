# perf.yml の入力 share が 1 のとき、計測の前に 1 回だけ呼ぶ。CI の実行機の上だけで、作業フォルダ（-Path）を SMB の共有（-Name）にし、
# ホスト名の UNC（\\<ホスト名>\<共有>）で届くことを確かめる。IP アドレスの UNC と \\localhost は使わない（ゾーンが変わる・ローカルのパスとして探されるため）。
# 共有の根の UNC を -RootFile に書き（計測の段が読む。結果のフォルダには書かない）、Summary に足す節を -Out の share.md に、状態を share.json に書く（パスとホスト名は書かない）。
# 共有は同じ実行機の中にあるので、ネットワークの遅れと帯域は入らない（SMB とリダイレクターを通る分だけが入る）。そのことを Summary に書く。
#
#   .\tools\perf\new_share.ps1 -Path <共有にするフォルダ> -Out <結果のフォルダ> -RootFile <UNC を書くファイル>
param (
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)][string]$Out,
    [Parameter(Mandatory = $true)][string]$RootFile,
    [string]$Name = "tebunko-perf"
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\defender.ps1".Replace('`', '``')))
# 手元の PC に共有を作らない
if (!(isCiRunner)) { throw "共有を作るのは、GitHub のホストのランナーの上だけです（手元の PC に共有を作らない）。" }

$Path = (Resolve-Path -LiteralPath $Path).ProviderPath.TrimEnd("\")
[void][System.IO.Directory]::CreateDirectory($Out)
# 共有を出すサービス（Server）が止まっていれば始める
if ((Get-Service LanmanServer).Status -ne "Running") { Start-Service LanmanServer }
$user = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
if (Get-SmbShare -Name $Name -ErrorAction SilentlyContinue) { Remove-SmbShare -Name $Name -Force }
[void](New-SmbShare -Name $Name -Path $Path -FullAccess $user)
$root = "\\$($env:COMPUTERNAME)\$Name"
# 共有の側から見えること（中身の一覧が同じこと）を確かめる。ここで SMB の接続ができる
$local = @([System.IO.Directory]::GetFileSystemEntries($Path) | ForEach-Object { [System.IO.Path]::GetFileName($_) } | Sort-Object)
$remote = @([System.IO.Directory]::GetFileSystemEntries($root) | ForEach-Object { [System.IO.Path]::GetFileName($_) } | Sort-Object)
if (($local -join "|") -ne ($remote -join "|")) { throw "共有の側から見た中身が、元のフォルダと違います。" }
$connection = @(Get-SmbConnection -ServerName $env:COMPUTERNAME -ErrorAction SilentlyContinue | Where-Object { $_.ShareName -eq $Name }) | Select-Object -First 1
$dialect = $(if ($connection) { [string]$connection.Dialect } else { "不明" })
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText($RootFile, $root, $utf8)
$state = [ordered]@{ Host = "ホスト名"; Dialect = $dialect; Entries = $local.Count }
[System.IO.File]::WriteAllText((Join-Path $Out "share.json"), ($state | ConvertTo-Json), $utf8)
$md = New-Object System.Collections.Generic.List[string]
$md.Add("## 共有フォルダの条件")
$md.Add("")
$md.Add("作業フォルダ（本文インデックスと gram 索引の置き場）を SMB の共有にし、ホスト名の UNC（\\<ホスト名>\<共有>）で測った（入力 share = 1。実行機の上だけ）。SMB の版: $dialect。")
$md.Add("共有は同じ実行機の中にあるので、ネットワークの遅れと帯域は入らない（SMB とリダイレクターを通る分だけが入る）。本物のファイルサーバーより速く出る側の数字。")
$md.Add("")
[System.IO.File]::WriteAllText((Join-Path $Out "share.md"), (($md -join "`n") + "`n"), $utf8)
Write-Information "共有を作りました（SMB $dialect）。" -InformationAction Continue
