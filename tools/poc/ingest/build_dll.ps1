# PoC: 取り込みの PoC が使う C#（tools\poc\xlsx の読み手・まとめと、PocIngest.cs）を 1 つの DLL にする。
# 取り込みのワーカーごとにコンパイルし直さないよう、先に 1 回だけ作り、overlay.ps1 が LoadFrom で読む。
#   .\build_dll.ps1 -Out <DLL のパス>
param (
    [Parameter(Mandatory = $true)][string]$Out
)

$ErrorActionPreference = "Stop"
$xlsx = Join-Path $PSScriptRoot "..\xlsx"
$sources = @("XlsxFast.cs", "XlsxScan.cs", "XlsxIngest.cs", "XlsxObjects.cs" | ForEach-Object { (Resolve-Path -LiteralPath (Join-Path $xlsx $_)).ProviderPath })
$sources += (Resolve-Path -LiteralPath (Join-Path $PSScriptRoot "PocIngest.cs")).ProviderPath
$dir = [System.IO.Path]::GetDirectoryName([System.IO.Path]::GetFullPath($Out))
[void][System.IO.Directory]::CreateDirectory($dir)
Add-Type -Path $sources -OutputAssembly $Out -OutputType Library -ReferencedAssemblies System.IO.Compression, System.IO.Compression.FileSystem, System.Xml
Write-Output "PoC の DLL を作りました: $Out"
