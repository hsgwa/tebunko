# PoC: 新しい powershell.exe の中で DLL を LoadFrom し、かかった時間を 1 行の JSON で返す（製品のコードではない。measure_load.ps1 が起こす）。
#   LoadMs … [Reflection.Assembly]::LoadFrom だけ
#   CallMs … LoadFrom から、型を引いてメソッドを 1 回呼ぶまで（JIT を含む）
#   VolumeReadBytes … LoadFrom とメソッドの呼び出しの間にボリュームが物理的に読んだ量（冷えていたかの目安。Defender の読みも入る）
param (
    [Parameter(Mandatory = $true)][string]$Dll,
    [string]$Volume = ""
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\..\..\perf\volume_io.ps1".Replace('`', '``')))
# WMI の最初の呼び出しは重いので、計測の外で済ませる
[void](getVolumeReadBytes $Volume)
$before = getVolumeReadBytes $Volume
$watch = [System.Diagnostics.Stopwatch]::StartNew()
$assembly = [System.Reflection.Assembly]::LoadFrom($Dll)
$loadMs = $watch.Elapsed.TotalMilliseconds
$type = $assembly.GetType("TebunkoPoc.NativeCore", $true)
$version = [string]$type.GetMethod("Version").Invoke($null, @())
$callMs = $watch.Elapsed.TotalMilliseconds
$after = getVolumeReadBytes $Volume
$read = $(if ($null -ne $before -and $null -ne $after) { [double]($after - $before) } else { $null })
[ordered]@{ LoadMs = [Math]::Round($loadMs, 2); CallMs = [Math]::Round($callMs, 2); VolumeReadBytes = $read; Version = $version } | ConvertTo-Json -Compress
