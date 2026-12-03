# インストーラー（tebunko-setup-<版>.exe）を作る（GitHub Actions の .github\workflows\release.yml が使う。手元でも実行できる）。
#
#   .\tools\new_installer.ps1 -Version v1.0.0                       公式のインストーラー。work\release\ に tebunko-setup-v1.0.0.exe を作る
#   .\tools\new_installer.ps1 -Version v1.0.0 -Iscc <ISCC.exe のパス>
#   .\tools\new_installer.ps1 -PackageDir <DLL を置いた配布物のフォルダ>  社内の管理者が、速くする部品（DLL）入りのインストーラーを作る
#
# 2 つの作り方:
#   公式（-Version だけ）: git のチェックアウトで動かす。scripts\ は git で追跡しているものだけを入れ（zip と同じ。手元でビルドした
#     DLL などは入れない）、VERSION.txt は git の SHA から作る（tools\new_version_text.ps1）。
#   管理者（-PackageDir）: git は要らない。公式の zip を展開して scripts\native\build.ps1 で DLL をビルドしたフォルダを渡すと、
#     その scripts\（DLL を含む）・LICENSE・VERSION.txt をそのまま入れる。DLL が無い・今のソースと版の印が合わないときは止める。
#     このスクリプトと installer\ は、同じタグの「Source code (zip)」を展開したものを使う（docs\guide\native.md「インストーラー版を作る」）。
#
# 手順:
#   1. 起動口 tebunko.exe（installer\tebunko.cs）を、Windows 標準の .NET Framework の csc.exe でビルドする
#   2. tebunko.exe・scripts\・LICENSE・VERSION.txt を work\release\installer\stage\ に並べる
#   3. Inno Setup 7 のコンパイラ（ISCC.exe）で installer\tebunko.iss をビルドする（-StageOnly なら、ここをせずに止める）
#
# Inno Setup は -Iscc で指定するか、既定の場所（Program Files (x86)・%LOCALAPPDATA%\Programs の Inno Setup 7）に入れておく。
param (
    [string]$Version,
    [string]$OutDir,
    [string]$Iscc,
    # 管理者が DLL を置いた配布物のフォルダ（tebunko.bat・scripts\・LICENSE・VERSION.txt があるフォルダ）
    [string]$PackageDir,
    # 並べるところまでで止める（Inno Setup が要らない。中身の確かめ用）
    [switch]$StageOnly
)

$ErrorActionPreference = "Stop"

$rootDir = Split-Path $PSScriptRoot -Parent
if (!$OutDir) {
    $OutDir = Join-Path $rootDir "work\release"
}
# 相対パスは、PowerShell の今のフォルダから解く（.NET の今のフォルダは PowerShell と違うことがあるため）
$OutDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutDir)

# DLL の版の印を確かめる関数（getNativeSourceHash・readNativeMark）と、DLL の名前（$script:nativeDllName）
. ([WildcardPattern]::Escape((Join-Path $rootDir "scripts\tebunko\core\native.ps1").Replace('`', '``')))

function readPackageVersion {
    # 配布物のフォルダの VERSION.txt（1 行目: タグ名・2 行目: コミットの SHA）を読み、@{ Tag; Bytes } を返す。形が違えば止める
    param (
        [string]$dir
    )

    $path = Join-Path $dir "VERSION.txt"
    if (!(Test-Path -LiteralPath $path -PathType Leaf)) {
        throw "VERSION.txt がありません。公式の zip（tebunko-<版>.zip）を展開したフォルダを -PackageDir に指定してください: $dir"
    }
    $lines = [System.IO.File]::ReadAllLines($path)
    if ($lines.Count -ne 2 -or $lines[0] -notmatch '^[A-Za-z0-9._-]+$' -or $lines[1] -notmatch '^[0-9a-f]{40}$') {
        throw "VERSION.txt の形が違います（1 行目にタグ名、2 行目にコミットの SHA）。公式の zip を展開し直してください: $path"
    }
    return @{ Tag = $lines[0]; Bytes = [System.IO.File]::ReadAllBytes($path) }
}

function assertPackageNative {
    # 配布物のフォルダに DLL が置いてあり、版の印が今のソースと合うことを確かめる。合わなければ、ビルドし直すよう言って止める
    param (
        [string]$dir
    )

    $nativeDir = Join-Path $dir "scripts\native"
    $dll = Join-Path $nativeDir $script:nativeDllName
    $build = "powershell -NoProfile -ExecutionPolicy RemoteSigned -File `"$(Join-Path $nativeDir "build.ps1")`""
    if (!(Test-Path -LiteralPath $dll -PathType Leaf)) {
        throw "速くする部品（$($script:nativeDllName)）がありません。先にビルドしてください: $build"
    }
    $hash = getNativeSourceHash $nativeDir
    if (!$hash) {
        throw "C# のソース（scripts\native\*.cs）がありません。公式の zip を展開し直してください: $nativeDir"
    }
    if ((readNativeMark $dll) -ne $hash) {
        throw "速くする部品（$($script:nativeDllName)）が、このフォルダのソースからビルドしたものではありません（版の印が違います）。ビルドし直してください: $build"
    }
}

function copyTrackedScripts {
    # scripts\ のうち git で追跡しているものだけを stageDir\scripts\ に写す（zip と同じ。手元でビルドした DLL などを入れない）
    param (
        [string]$stageDir
    )

    $files = @(& git -C $rootDir -c core.quotepath=false ls-files scripts)
    if ($LASTEXITCODE -ne 0 -or $files.Count -eq 0) {
        throw "scripts のファイルの一覧を取得できませんでした（git ls-files scripts）。git のリポジトリで実行するか、-PackageDir を指定してください。"
    }
    foreach ($file in $files) {
        $relative = $file.Replace("/", "\")
        $target = Join-Path $stageDir $relative
        [void][System.IO.Directory]::CreateDirectory((Split-Path $target -Parent))
        [System.IO.File]::Copy((Join-Path $rootDir $relative), $target, $true)
    }
}

function getNumericVersion {
    # exe の版の情報に書く数字だけの版（v1.2.3 → 1.2.3.0）。数字の版でないとき（手元での試し）は 0.0.0.0
    param (
        [string]$version
    )

    if ($version -match '^v?(\d+)\.(\d+)\.(\d+)$') {
        return "$($Matches[1]).$($Matches[2]).$($Matches[3]).0"
    }
    return "0.0.0.0"
}

function findIscc {
    param (
        [string]$path
    )

    if ($path) {
        if (!(Test-Path -LiteralPath $path)) {
            throw "ISCC.exe が見つかりません: $path"
        }
        return $path
    }
    $candidates = @(
        (Join-Path ${env:ProgramFiles(x86)} "Inno Setup 7\ISCC.exe"),
        (Join-Path $env:ProgramFiles "Inno Setup 7\ISCC.exe"),
        (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 7\ISCC.exe")
    )
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate) {
            return $candidate
        }
    }
    throw "Inno Setup 7 の ISCC.exe が見つかりません。Inno Setup 7 を入れるか、-Iscc で指定してください。"
}

# 版と VERSION.txt の中身を先に決める（取れないときは、ここで止めてビルドを始めない）
if ($PackageDir) {
    $PackageDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($PackageDir)
    if (!(Test-Path -LiteralPath (Join-Path $PackageDir "scripts") -PathType Container)) {
        throw "scripts フォルダがありません。公式の zip を展開したフォルダ（tebunko.bat があるフォルダ）を -PackageDir に指定してください: $PackageDir"
    }
    $package = readPackageVersion $PackageDir
    if ($Version -and $Version -ne $package.Tag) {
        throw "-Version（$Version）と、配布物の VERSION.txt の版（$($package.Tag)）が違います。-Version を省くか、同じ版にしてください。"
    }
    $Version = $package.Tag
    $versionBytes = $package.Bytes
    assertPackageNative $PackageDir
} else {
    if (!$Version) {
        throw "-Version（公式のインストーラー）か -PackageDir（速くする部品入りのインストーラー）を指定してください。"
    }
    if ($Version -notmatch '^[A-Za-z0-9._-]+$') {
        throw "バージョンに使えない文字が含まれています: $Version"
    }
    # git の SHA が取れないときは、ここで止まる
    $versionBytes = & ([WildcardPattern]::Escape((Join-Path $PSScriptRoot "new_version_text.ps1").Replace('`', '``'))) -Version $Version
}

$appVersion = $Version -replace '^v', ''
$numericVersion = getNumericVersion $Version
$isccPath = if ($StageOnly) { "" } else { findIscc $Iscc }

$buildDir = Join-Path $OutDir "installer"
$stageDir = Join-Path $buildDir "stage"
if (Test-Path -LiteralPath $buildDir) {
    Remove-Item -LiteralPath $buildDir -Recurse -Force
}
[System.IO.Directory]::CreateDirectory($stageDir) | Out-Null

# 1. tebunko.exe をビルドする。版の情報は別のファイルにして足す（tebunko.cs には書かない）
$csc = Join-Path ([System.Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()) "csc.exe"
$versionFile = Join-Path $buildDir "version.cs"
$versionSource = @(
    "[assembly: System.Reflection.AssemblyTitle(`"tebunko`")]"
    "[assembly: System.Reflection.AssemblyProduct(`"tebunko`")]"
    "[assembly: System.Reflection.AssemblyVersion(`"$numericVersion`")]"
    "[assembly: System.Reflection.AssemblyFileVersion(`"$numericVersion`")]"
    "[assembly: System.Reflection.AssemblyInformationalVersion(`"$appVersion`")]"
) -join "`r`n"
[System.IO.File]::WriteAllText($versionFile, $versionSource, (New-Object System.Text.UTF8Encoding($true)))
$icon = Join-Path $rootDir "scripts\tebunko\tebunko.ico"
$exe = Join-Path $stageDir "tebunko.exe"
& $csc -nologo -codepage:65001 -target:winexe -optimize+ -warnaserror+ "-win32icon:$icon" "-out:$exe" `
    (Join-Path $rootDir "installer\tebunko.cs") $versionFile
if ($LASTEXITCODE -ne 0) {
    throw "tebunko.exe のビルドに失敗しました（csc.exe の終了コード $LASTEXITCODE）"
}

# 2. 入れるファイルを並べる（zip と同じく work\・setting.config は入れない）
if ($PackageDir) {
    # 管理者が DLL を置いた scripts\ を、そのまま入れる
    Copy-Item -LiteralPath (Join-Path $PackageDir "scripts") -Destination $stageDir -Recurse
    Copy-Item -LiteralPath (Join-Path $PackageDir "LICENSE") -Destination $stageDir
} else {
    copyTrackedScripts $stageDir
    Copy-Item -LiteralPath (Join-Path $rootDir "LICENSE") -Destination $stageDir
}
[System.IO.File]::WriteAllBytes((Join-Path $stageDir "VERSION.txt"), $versionBytes)

if ($StageOnly) {
    Write-Output "並べました（インストーラーは作っていません）: $stageDir"
    return
}

# 3. インストーラーをビルドする
& $isccPath /Q "/O$OutDir" "/DAppVersion=$appVersion" "/DSetupVersion=$Version" "/DNumericVersion=$numericVersion" "/DStageDir=$stageDir" "/DIconFile=$icon" `
    (Join-Path $rootDir "installer\tebunko.iss")
if ($LASTEXITCODE -ne 0) {
    throw "インストーラーのビルドに失敗しました（ISCC.exe の終了コード $LASTEXITCODE）"
}

$setupPath = Join-Path $OutDir "tebunko-setup-$Version.exe"
$hash = (Get-FileHash -LiteralPath $setupPath -Algorithm SHA256).Hash
Write-Host "インストーラー: $setupPath"
Write-Host "SHA256: $hash"
