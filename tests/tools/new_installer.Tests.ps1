# インストーラーのステージ（tools\new_installer.ps1 の -StageOnly）のテスト。Inno Setup（ISCC.exe）は使わない（release.yml が作る）。
# 公式（git で追跡している scripts\ と、そこからビルドした高速化モジュールの DLL を入れる）と、管理者が自分でビルドした DLL を入れる形（-PackageDir。git が要らない）を確かめる
BeforeAll {
    $rootDir = (Resolve-Path "$PSScriptRoot\..\..").Path
    $newInstaller = "$rootDir\tools\new_installer.ps1"
    . "$rootDir\scripts\tebunko\core\native.ps1"

    function script:newPackageDir {
        # 公式の zip を展開したフォルダの代わり。このソースの scripts\ を（置いてある DLL を除いて）写す
        #   versionText: VERSION.txt の中身（$null なら置かない）
        param (
            [string]$name,
            $versionText = "v9.9.9`r`n$('a' * 40)`r`n"
        )

        $dir = Join-Path $TestDrive $name
        $sourceScripts = "$rootDir\scripts"
        foreach ($file in @(Get-ChildItem -LiteralPath $sourceScripts -Recurse -File -Force)) {
            $relative = $file.FullName.Substring($sourceScripts.Length + 1)
            if ($relative -eq "native\tebunko.core.dll") {
                continue
            }
            $target = Join-Path "$dir\scripts" $relative
            [void][System.IO.Directory]::CreateDirectory((Split-Path $target -Parent))
            [System.IO.File]::Copy($file.FullName, $target)
        }
        [System.IO.File]::Copy("$rootDir\LICENSE", (Join-Path $dir "LICENSE"))
        if ($null -ne $versionText) {
            [System.IO.File]::WriteAllText((Join-Path $dir "VERSION.txt"), $versionText, (New-Object System.Text.UTF8Encoding($true)))
        }
        return $dir
    }

    function script:buildPackageDll([string]$dir) {
        & (Join-Path $dir "scripts\native\build.ps1") *> $null
    }
}

Describe "new_installer.ps1 -PackageDir（管理者がビルドした DLL を入れる）" -Tag Io {
    It "DLL を置いた配布物の scripts\・LICENSE・VERSION.txt をそのまま並べ、版は VERSION.txt から取る" {
        $package = newPackageDir "ok"
        buildPackageDll $package
        $out = Join-Path $TestDrive "out-ok"
        & $newInstaller -PackageDir $package -OutDir $out -StageOnly *> $null
        $stage = Join-Path $out "installer\stage"
        Test-Path -LiteralPath (Join-Path $stage "scripts\native\tebunko.core.dll") | Should -Be $true
        Test-Path -LiteralPath (Join-Path $stage "tebunko.exe") | Should -Be $true
        [System.IO.File]::ReadAllBytes((Join-Path $stage "VERSION.txt")) | Should -Be ([System.IO.File]::ReadAllBytes((Join-Path $package "VERSION.txt")))
        [System.Diagnostics.FileVersionInfo]::GetVersionInfo((Join-Path $stage "tebunko.exe")).ProductVersion | Should -Be "9.9.9"
    }

    It "DLL が無ければ、ビルドするよう言って止める" {
        $package = newPackageDir "nodll"
        { & $newInstaller -PackageDir $package -OutDir (Join-Path $TestDrive "out-nodll") -StageOnly *> $null } |
            Should -Throw "*tebunko.core.dll）がありません。先にビルドしてください*build.ps1*"
    }

    It "ソースが変わった後の DLL（版の印が違う）なら、ビルドし直すよう言って止める" {
        $package = newPackageDir "stale"
        buildPackageDll $package
        [System.IO.File]::AppendAllText((Join-Path $package "scripts\native\NativeInfo.cs"), "// changed`r`n")
        { & $newInstaller -PackageDir $package -OutDir (Join-Path $TestDrive "out-stale") -StageOnly *> $null } |
            Should -Throw "*版の印が違います）。ビルドし直してください*"
    }

    It "VERSION.txt が <case> なら止める" -TestCases @(
        @{ case = "無い"; text = $null; message = "*VERSION.txt がありません*" }
        @{ case = "形が違う"; text = "v9.9.9`r`n"; message = "*VERSION.txt の形が違います*" }
    ) {
        param ($case, $text, $message)
        $package = newPackageDir "version-$([Guid]::NewGuid().ToString('N'))" $text
        { & $newInstaller -PackageDir $package -OutDir (Join-Path $TestDrive "out-version") -StageOnly *> $null } | Should -Throw $message
    }

    It "-Version が VERSION.txt の版と違えば止める" {
        $package = newPackageDir "mismatch"
        { & $newInstaller -PackageDir $package -Version "v1.0.0" -OutDir (Join-Path $TestDrive "out-mismatch") -StageOnly *> $null } |
            Should -Throw "*-Version（v1.0.0）と、配布物の VERSION.txt の版（v9.9.9）が違います*"
    }

    It "配布物の scripts\ がソースと <case> なら止める" -TestCases @(
        @{ case = "中身が違う"; change = { param ($dir) [System.IO.File]::AppendAllText("$dir\scripts\tebunko\lib.ps1", "# changed`r`n") }; message = "*中身が違う: scripts\tebunko\lib.ps1*" }
        @{ case = "ファイルが足りない"; change = { param ($dir) Remove-Item -LiteralPath "$dir\scripts\tebunko\lib.ps1" -Force }; message = "*無い: scripts\tebunko\lib.ps1*" }
        @{ case = "DLL のほかに余分なファイルがある"; change = { param ($dir) [System.IO.File]::WriteAllText("$dir\scripts\native\extra.txt", "x") }; message = "*余分: scripts\native\extra.txt*" }
    ) {
        param ($case, $change, $message)
        $package = newPackageDir "source-$([Guid]::NewGuid().ToString('N'))"
        buildPackageDll $package
        & $change $package
        { & $newInstaller -PackageDir $package -OutDir (Join-Path $TestDrive "out-source") -StageOnly *> $null } |
            Should -Throw "*このソースの scripts\ と合いません*"
        { & $newInstaller -PackageDir $package -OutDir (Join-Path $TestDrive "out-source") -StageOnly *> $null } | Should -Throw $message
    }

    It "<case>なら止める" -TestCases @(
        @{ case = "改行の決まりの無いテキストに、行の途中の単独の CR を入れた"; path = "shared\licenses\LICENSE-Lucide.txt"; change = { param ($text) $text.Replace("ISC", "IS`rC") } }
        @{ case = "改行の決まりのあるファイル（.ps1）の CRLF を LF にした"; path = "tebunko\lib.ps1"; change = { param ($text) $text.Replace("`r`n", "`n") } }
    ) {
        param ($case, $path, $change)
        $package = newPackageDir "cr-$([Guid]::NewGuid().ToString('N'))"
        buildPackageDll $package
        $target = "$package\scripts\$path"
        $latin1 = [System.Text.Encoding]::GetEncoding(28591)
        [System.IO.File]::WriteAllBytes($target, $latin1.GetBytes((& $change $latin1.GetString([System.IO.File]::ReadAllBytes($target)))))
        { & $newInstaller -PackageDir $package -OutDir (Join-Path $TestDrive "out-cr") -StageOnly *> $null } | Should -Throw "*中身が違う: scripts\$path*"
    }

    It "改行の決まりの無いテキストの CRLF と LF の違いは、同じ中身とみなす" {
        $package = newPackageDir "newline"
        buildPackageDll $package
        $path = "$package\scripts\shared\licenses\LICENSE-Lucide.txt"
        [System.IO.File]::WriteAllText($path, [System.IO.File]::ReadAllText($path).Replace("`r`n", "`n"))
        $out = Join-Path $TestDrive "out-newline"
        & $newInstaller -PackageDir $package -OutDir $out -StageOnly *> $null
        Test-Path -LiteralPath (Join-Path $out "installer\stage\scripts\native\tebunko.core.dll") | Should -Be $true
    }

    It "LICENSE が無ければ止める" {
        $package = newPackageDir "nolicense"
        Remove-Item -LiteralPath "$package\LICENSE" -Force
        { & $newInstaller -PackageDir $package -OutDir (Join-Path $TestDrive "out-nolicense") -StageOnly *> $null } | Should -Throw "*LICENSE がありません*"
    }

    It "scripts フォルダの無いフォルダなら止める" {
        $dir = Join-Path $TestDrive "empty"
        [void][System.IO.Directory]::CreateDirectory($dir)
        { & $newInstaller -PackageDir $dir -OutDir (Join-Path $TestDrive "out-empty") -StageOnly *> $null } | Should -Throw "*scripts フォルダがありません*"
    }
}

Describe "new_installer.ps1 -Version（公式）" -Tag Io {
    It "-OutDir にソースのフォルダそのものを指定すると、何も消さずに止める" {
        # 止める処理が壊れても手元の installer\ を消さないよう、ソースの写しで試す
        $copy = Join-Path $TestDrive "source-copy"
        [void][System.IO.Directory]::CreateDirectory($copy)
        foreach ($name in @("tools", "installer", "scripts")) {
            Copy-Item -LiteralPath "$rootDir\$name" -Destination "$copy\$name" -Recurse
        }
        { & "$copy\tools\new_installer.ps1" -Version "v9.9.9" -OutDir $copy -StageOnly *> $null } | Should -Throw "*ソースのフォルダ*そのものは指定できません*"
        Test-Path -LiteralPath "$copy\installer\tebunko.iss" | Should -Be $true
    }

    It "-Version も -PackageDir も無ければ止める" {
        { & $newInstaller -OutDir (Join-Path $TestDrive "out-none") -StageOnly *> $null } | Should -Throw "*-Version*-PackageDir*を指定してください*"
    }

    It "scripts\ は git で追跡しているものと、そのソースからビルドした高速化モジュールの DLL だけを並べる" {
        $out = Join-Path $TestDrive "out-official"
        & $newInstaller -Version "v9.9.9" -OutDir $out -StageOnly *> $null
        $stage = Join-Path $out "installer\stage"
        $tracked = @(& git -C $rootDir -c core.quotepath=false ls-files scripts | ForEach-Object { $_.Replace("/", "\") })
        $staged = @(Get-ChildItem -LiteralPath (Join-Path $stage "scripts") -Recurse -File -Force | ForEach-Object { $_.FullName.Substring($stage.Length + 1) })
        [string[]]$expected = @($tracked) + "scripts\native\tebunko.core.dll"
        [string[]]$actual = $staged
        [System.Array]::Sort($expected, [System.StringComparer]::OrdinalIgnoreCase)
        [System.Array]::Sort($actual, [System.StringComparer]::OrdinalIgnoreCase)
        $actual | Should -Be $expected
        Test-Path -LiteralPath (Join-Path $stage "VERSION.txt") | Should -Be $true
        # DLL は、zip に入れるものと同じく、ソースから build.ps1 で作ったものとバイト単位で同じ
        $built = Join-Path $TestDrive "built"
        & "$rootDir\scripts\native\build.ps1" -OutDir $built *> $null
        (Get-FileHash -LiteralPath (Join-Path $stage "scripts\native\tebunko.core.dll") -Algorithm SHA256).Hash |
            Should -Be (Get-FileHash -LiteralPath (Join-Path $built "tebunko.core.dll") -Algorithm SHA256).Hash
    }
}
