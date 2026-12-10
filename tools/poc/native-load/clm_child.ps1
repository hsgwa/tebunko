# PoC: 言語モードを確かめる子（製品のコードではない。check_clm.ps1 が新しい powershell.exe で起こす）。
# 制限言語モードでは .NET のメソッドを呼べないので、結果はタブ区切りの行で標準出力に返す（MODE・GOOD・BAD・TRAP・END）。
param ([Parameter(Mandatory = $true)][string]$Dll)

# 外へ出た例外は TRAP の行にして、続ける
trap { Write-Output ("TRAP`t" + $_.FullyQualifiedErrorId + "`t" + $_.Exception.Message); continue }

Write-Output ("MODE`t" + $ExecutionContext.SessionState.LanguageMode)
. (Join-Path $PSScriptRoot "native_shape.ps1")
Write-Output "LOADED"

$errors = $Error.Count
$good = getNativeCore $Dll
Write-Output ("GOOD`t" + [string]($null -eq $good) + "`t" + [string]($Error.Count - $errors) + "`t" + [string]$good)

$errors = $Error.Count
$bad = getNativeCoreNoCheck $Dll
Write-Output ("BAD`t" + [string]($null -eq $bad) + "`t" + [string]($Error.Count - $errors) + "`t" + [string]$bad)

Write-Output "END"
