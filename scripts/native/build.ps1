# C# の部品（scripts\native\*.cs）を、Windows に入っている .NET Framework の csc.exe で tebunko.core.dll にビルドする。
# 社内の管理者が、導入のときに 1 回動かす（利用者は何もしない）。tebunko を閉じてから実行する（動作中は DLL がロックされる）。
#
#   powershell -NoProfile -ExecutionPolicy RemoteSigned -File .\scripts\native\build.ps1
#   powershell -NoProfile -ExecutionPolicy RemoteSigned -File .\scripts\native\build.ps1 -OutDir <置き場>   （テスト・確かめ用）
#
# 作るもの: <OutDir>\tebunko.core.dll（既定の OutDir は、このスクリプトのフォルダ。tebunko はここだけを見る）。
# 版の印: ソース全部の SHA-256（scripts\tebunko\core\native.ps1 の getNativeSourceHash）を AssemblyInformationalVersion に書く。
#   AssemblyFileVersion は数字の形（<口の版>.0.0.0）で書く。tebunko は読み込む前に印を読み、今のソースと同じときだけ使う。
#   印は「古い DLL と組み合わさらない」ための印で、改ざんの確かめではない。
# 使う道具は csc.exe だけ（Visual Studio・.NET SDK・NuGet は使わない）。参照は .NET Framework の標準のアセンブリだけ。
# 版の印を書くファイルは <OutDir>\obj\ に一時的に作り、終わったら消す（ソースのフォルダの *.cs に混ぜない）。
param (
    [string]$OutDir = $PSScriptRoot
)

$ErrorActionPreference = "Stop"

. ([WildcardPattern]::Escape("$PSScriptRoot\..\tebunko\core\native.ps1".Replace('`', '``')))

function assertNativeDllUnlocked {
    # 前の DLL を tebunko が使っている（読み込んでいる）と上書きできないので、ビルドを始める前に確かめて止める。
    # 排他で開けるかを見るだけで、中身は書かない
    param (
        [string]$path
    )

    if (!(Test-Path -LiteralPath $path)) {
        return
    }
    try {
        $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite, [System.IO.FileShare]::None)
        $stream.Dispose()
    } catch [System.UnauthorizedAccessException] {
        throw "$([System.IO.Path]::GetFileName($path)) に書き込めません（読み取り専用か、書き込む権限がありません）。書き込める置き場で実行してください: $path"
    } catch {
        throw "$([System.IO.Path]::GetFileName($path)) を使っている tebunko があります（読み込みを断られた DLL も、tebunko を閉じるまで使われたままになります）。tebunko をすべて閉じてから、もう一度実行してください: $path"
    }
}

function newNativeWritableDir {
    # ビルドの置き場（と作業用の obj\）を作る。書けないときは、権限の例外のままにせず、書き込める置き場で実行するよう言って止める
    param (
        [string]$path
    )

    try {
        [void][System.IO.Directory]::CreateDirectory($path)
    } catch [System.UnauthorizedAccessException] {
        throw "$path に書き込めません（読み取り専用か、書き込む権限がありません）。書き込める置き場で実行してください。"
    }
}

function getNativeMarkSource {
    # 版の情報を書く C# のソース（ソースのフォルダの *.cs には置かない。置くとハッシュが変わるため）
    param (
        [string]$hash
    )

    $version = "$($script:nativeContract).0.0.0"
    $lines = @(
        "using System.Reflection;"
        "[assembly: AssemblyTitle(`"tebunko.core`")]"
        "[assembly: AssemblyProduct(`"tebunko`")]"
        "[assembly: AssemblyVersion(`"$version`")]"
        "[assembly: AssemblyFileVersion(`"$version`")]"
        "[assembly: AssemblyInformationalVersion(`"$hash`")]"
    )
    return ($lines -join "`r`n") + "`r`n"
}

function invokeNativeBuild {
    # sourceDir の *.cs を outDir\tebunko.core.dll にビルドし、DLL のパスを返す。失敗したら例外
    param (
        [string]$sourceDir,
        [string]$outDir
    )

    $sources = getNativeSourceFiles $sourceDir
    if ($sources.Count -eq 0) {
        throw "C# のソース（*.cs）がありません。公式の zip を展開し直してから実行してください: $sourceDir"
    }
    $hash = getNativeSourceHash $sourceDir

    $csc = Join-Path ([System.Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()) "csc.exe"
    if (!(Test-Path -LiteralPath $csc -PathType Leaf)) {
        throw "csc.exe が見つかりません（.NET Framework 4 の csc.exe を使います）。この PC ではビルドできないので、別の Windows の PC でビルドしてください（DLL が無くても tebunko は動きます）: $csc"
    }

    # 相対パスは、PowerShell の今のフォルダから解く（.NET の今のフォルダは PowerShell と違うことがあるため）
    $outDir = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($outDir)
    newNativeWritableDir $outDir
    $out = Join-Path $outDir $script:nativeDllName
    assertNativeDllUnlocked $out

    # 版の印を書くファイルは <outDir>\obj\ に一時的に作り、終わったら消す
    $objDir = Join-Path $outDir "obj"
    newNativeWritableDir $objDir
    $markFile = Join-Path $objDir "AssemblyMark.cs"
    try {
        try {
            [System.IO.File]::WriteAllText($markFile, (getNativeMarkSource $hash), (New-Object System.Text.UTF8Encoding($true)))
        } catch [System.UnauthorizedAccessException] {
            throw "$objDir に書き込めません（読み取り専用か、書き込む権限がありません）。書き込める置き場で実行してください。"
        }
        $arguments = @(
            "-nologo", "-noconfig", "-target:library", "-optimize+", "-warnaserror+", "-codepage:65001", "-langversion:5",
            # System.Xml.dll・System.IO.Compression.dll は、Word・PowerPoint の文書の読み手（OfficeReader.cs。ZIP と XML）のため
            "-r:System.dll", "-r:System.Core.dll", "-r:System.Xml.dll", "-r:System.IO.Compression.dll",
            "-out:$out"
        ) + $sources + @($markFile)
        # csc.exe が標準エラーに書いても、Stop のままだとその 1 行で止まり、終了コードと全体のログを出せない。
        # この呼び出しの間だけ Continue にして、ログを全部集めてから終了コードで判定する
        $ErrorActionPreference = "Continue"
        $log = & $csc @arguments 2>&1 | Out-String
        $ErrorActionPreference = "Stop"
        if ($LASTEXITCODE -ne 0) {
            # ソースは公式の配布物のままならビルドが通る（CI で確かめている）。通らないのは、書き換え・欠け・別の版の混ざりが多い
            throw ("ビルドに失敗しました（csc.exe の終了コード $LASTEXITCODE）。scripts\native\ の *.cs を書き換えていないか確かめ、" +
                "公式の zip を新しいフォルダに展開し直してから実行してください。それでも失敗するときは、この出力を添えて報告してください。`r`n$($log.Trim())")
        }
    } finally {
        if (Test-Path -LiteralPath $markFile) {
            Remove-Item -LiteralPath $markFile -Force
        }
        if ((Test-Path -LiteralPath $objDir) -and @(Get-ChildItem -LiteralPath $objDir -Force).Count -eq 0) {
            Remove-Item -LiteralPath $objDir -Force
        }
    }

    $mark = readNativeMark $out
    if ($mark -ne $hash) {
        throw "作った DLL の版の印が、ソースのハッシュと一致しません（印: $mark / ソース: $hash）: $out"
    }
    return $out
}

$built = invokeNativeBuild $PSScriptRoot $OutDir
Write-Output "作りました: $built"
Write-Output "版の印（ソースの SHA-256）: $(getNativeSourceHash $PSScriptRoot)"
# 社内で配った DLL が、ここで作ったものと同じかを後で確かめられるよう、DLL そのもののハッシュも出す（控えておく）
Write-Output "DLL の SHA-256: $((Get-FileHash -LiteralPath $built -Algorithm SHA256).Hash)"
Write-Output "tebunko を起動し直すと使われます。ステータスバーに「速くする部品（DLL）を使えません」と出たら、管理者向けの手順を見てください: https://hsgwa.github.io/tebunko/guide/native/"