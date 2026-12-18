# PoC: 実行機の情報と、ビルドが通ることを確かめて build.json に書く（製品のコードではない）。
#   .\tools\poc\native-load\build_check.ps1 -Work <作業フォルダ> -Out <結果のフォルダ>
param (
    [Parameter(Mandatory = $true)][string]$Work,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$PadMethods = 800
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\build.ps1".Replace('`', '``')))
[void][System.IO.Directory]::CreateDirectory($Work)
[void][System.IO.Directory]::CreateDirectory($Out)

$cpu = @(Get-CimInstance Win32_Processor)
$os = Get-CimInstance Win32_OperatingSystem
$release = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full").Release
$cscs = [ordered]@{}
foreach ($name in @("Framework", "Framework64", "FrameworkArm64")) {
    $path = Join-Path $env:WINDIR "Microsoft.NET\$name\v4.0.30319\csc.exe"
    $cscs[$name] = $(if (Test-Path -LiteralPath $path) { (Get-Item -LiteralPath $path).VersionInfo.FileVersion } else { $null })
}

$build = buildNativeDll (Join-Path $Work "build\core.dll") "build-check" $PadMethods
$warning = buildWarningDll (Join-Path $Work "warn\warn.dll")
$ok = ($build.ExitCode -eq 0 -and $build.Output -eq "" -and $build.ProductVersion -eq $build.Hash -and $build.FileVersion -eq "0.1.0.0" -and $warning.ExitCode -ne 0)

$result = [ordered]@{
    Cpu = ($cpu | Select-Object -First 1).Name.Trim()
    Is7763 = [bool](($cpu | Select-Object -First 1).Name -match "7763")
    LogicalProcessors = ($cpu | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum
    Os = "$($os.Caption) $($os.Version)"
    Architecture = $env:PROCESSOR_ARCHITECTURE
    Is64BitProcess = [Environment]::Is64BitProcess
    PowerShell = $PSVersionTable.PSVersion.ToString()
    NetRelease = $release
    CscUsed = (getCscPath)
    CscVersions = $cscs
    Build = $build
    Warning = $warning
    Ok = $ok
}
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "build.json"), ($result | ConvertTo-Json -Depth 5), $utf8)
Write-Information ("CPU: {0} / build exit {1} / {2:N0} ms / {3:N0} bytes / ProductVersion = hash: {4} / warnaserror stops a warning: {5}" -f $result.Cpu, $build.ExitCode, $build.Ms, $build.Bytes, ($build.ProductVersion -eq $build.Hash), ($warning.ExitCode -ne 0)) -InformationAction Continue
if (!$ok) { throw "ビルドの確かめが通りませんでした（build.json を見る）。" }
# 最後に呼んだ csc.exe（警告で止まる確かめ）の終了コードを、この段の結果にしない
exit 0
