# インストーラーのステージ（tools\new_installer.ps1 の -StageOnly）のテスト。Inno Setup（ISCC.exe）は使わない（release.yml が作る）。
# 公式（git で追跡している scripts\ だけを入れる）と、管理者の速くする部品（DLL）入り（-PackageDir。git が要らない）を確かめる
BeforeAll {
    $rootDir = (Resolve-Path "$PSScriptRoot\..\..").Path
    $newInstaller = "$rootDir\tools\new_installer.ps1"
    . "$rootDir\scripts\tebunko\core\native.ps1"

    function script:newPackageDir {
        # 公式の zip を展開したフォルダの代わり。DLL のビルドと確かめに要るものだけを並べる
        #   versionText: VERSION.txt の中身（$null なら置かない）
        param (
            [string]$name,
            $versionText = "v9.9.9`r`n$('a' * 40)`r`n"
        )

        $dir = Join-Path $TestDrive $name
        $native = Join-Path $dir "scripts\native"
        [void][System.IO.Directory]::CreateDirectory($native)
        $sources = getNativeSourceFiles "$rootDir\scripts\native"
        foreach ($file in @($sources) + @("$rootDir\scripts\native\build.ps1")) {
            [System.IO.File]::Copy($file, (Join-Path $native ([System.IO.Path]::GetFileName($file))))
        }
        $core = Join-Path $dir "scripts\tebunko\core"
        [void][System.IO.Directory]::CreateDirectory($core)
        [System.IO.File]::Copy("$rootDir\scripts\tebunko\core\native.ps1", (Join-Path $core "native.ps1"))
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

Describe "new_installer.ps1 -PackageDir（速くする部品入り）" -Tag Io {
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

    It "scripts フォルダの無いフォルダなら止める" {
        $dir = Join-Path $TestDrive "empty"
        [void][System.IO.Directory]::CreateDirectory($dir)
        { & $newInstaller -PackageDir $dir -OutDir (Join-Path $TestDrive "out-empty") -StageOnly *> $null } | Should -Throw "*scripts フォルダがありません*"
    }
}

Describe "new_installer.ps1 -Version（公式）" -Tag Io {
    It "-Version も -PackageDir も無ければ止める" {
        { & $newInstaller -OutDir (Join-Path $TestDrive "out-none") -StageOnly *> $null } | Should -Throw "*-Version*-PackageDir*を指定してください*"
    }

    It "scripts\ は git で追跡しているものだけを並べる（手元でビルドした DLL を入れない）" {
        $out = Join-Path $TestDrive "out-official"
        & $newInstaller -Version "v9.9.9" -OutDir $out -StageOnly *> $null
        $stage = Join-Path $out "installer\stage"
        $tracked = @(& git -C $rootDir -c core.quotepath=false ls-files scripts | ForEach-Object { $_.Replace("/", "\") })
        $staged = @(Get-ChildItem -LiteralPath (Join-Path $stage "scripts") -Recurse -File -Force | ForEach-Object { $_.FullName.Substring($stage.Length + 1) })
        [string[]]$expected = $tracked
        [string[]]$actual = $staged
        [System.Array]::Sort($expected, [System.StringComparer]::OrdinalIgnoreCase)
        [System.Array]::Sort($actual, [System.StringComparer]::OrdinalIgnoreCase)
        $actual | Should -Be $expected
        Test-Path -LiteralPath (Join-Path $stage "VERSION.txt") | Should -Be $true
    }
}
