# C# の部品（DLL）を使うかを決める所（tebunko\core\native.ps1）のテスト。
# DLL を作って読み込む確かめは、このプロセスに DLL を読み込まないよう、別の powershell.exe で行う
# （一度読み込んだ DLL は外せず、同じ名前の DLL を読み込むと前のものが返るため。「DLL なし」の CI の run を汚さない）。
# scripts\native\ に DLL を置いた run（CI の「DLL あり」）だけ、本物の置き場の DLL をこのプロセスで読み込んで確かめる。
BeforeDiscovery {
    # 置き場（scripts\native）に DLL を置いた run か（CI の「DLL あり」）
    $dllPlaced = Test-Path -LiteralPath (Join-Path $PSScriptRoot "..\..\..\scripts\native\tebunko.core.dll")
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    $script:nativeDir = (Resolve-Path "${scriptsDir}\native").Path
    $script:productDll = Join-Path $script:nativeDir "tebunko.core.dll"

    function script:newSourceDir([hashtable]$files) {
        $dir = Join-Path $TestDrive ([Guid]::NewGuid().ToString("N"))
        [void][System.IO.Directory]::CreateDirectory($dir)
        foreach ($name in $files.Keys) {
            [System.IO.File]::WriteAllText((Join-Path $dir $name), $files[$name])
        }
        return $dir
    }

    # ランスペースで覚えた結果と切り替えを、テストの前に控え、後で戻す（ほかのテストに持ち越さない）
    function script:saveNativeCoreState {
        $script:savedNativeCoreState = $script:nativeCoreState
        $script:savedNativeCoreDisabled = $script:nativeCoreDisabled
    }
    function script:restoreNativeCoreState {
        $script:nativeCoreState = $script:savedNativeCoreState
        $script:nativeCoreDisabled = $script:savedNativeCoreDisabled
    }
}

Describe "getNativeSourceHash" -Tag Io {
    It "同じ中身なら同じ値（16 進の小文字 64 文字）で、作った順に依らない" {
        $a = newSourceDir @{ "A.cs" = "class A {}"; "B.cs" = "class B {}" }
        $b = newSourceDir ([ordered]@{ "B.cs" = "class B {}"; "A.cs" = "class A {}" })
        $hash = getNativeSourceHash $a
        $hash | Should -Match '^[0-9a-f]{64}$'
        getNativeSourceHash $b | Should -Be $hash
    }

    It "<label>と値が変わる" -TestCases @(
        @{ label = "中身を変える"; files = @{ "A.cs" = "class A { }"; "B.cs" = "class B {}" } }
        @{ label = "名前を変える"; files = @{ "C.cs" = "class A {}"; "B.cs" = "class B {}" } }
        @{ label = "ファイルを足す"; files = @{ "A.cs" = "class A {}"; "B.cs" = "class B {}"; "C.cs" = "" } }
        @{ label = "中身を隣のファイルへ寄せる"; files = @{ "A.cs" = "class A {}class B {}"; "B.cs" = "" } }
    ) {
        param ($files)
        $base = getNativeSourceHash (newSourceDir @{ "A.cs" = "class A {}"; "B.cs" = "class B {}" })
        getNativeSourceHash (newSourceDir $files) | Should -Not -Be $base
    }

    It "直下の *.cs だけを見る（ほかの拡張子・下のフォルダは値を変えない）" {
        $dir = newSourceDir @{ "A.cs" = "class A {}" }
        $base = getNativeSourceHash $dir
        [System.IO.File]::WriteAllText((Join-Path $dir "build.ps1"), "x")
        [System.IO.File]::WriteAllText((Join-Path $dir "A.csx"), "x")
        [void][System.IO.Directory]::CreateDirectory((Join-Path $dir "obj"))
        [System.IO.File]::WriteAllText((Join-Path $dir "obj\AssemblyMark.cs"), "x")
        getNativeSourceHash $dir | Should -Be $base
    }

    It "ソースが無い・フォルダが無いときは空文字" {
        getNativeSourceHash (newSourceDir @{ "a.txt" = "x" }) | Should -Be ""
        getNativeSourceHash (Join-Path $TestDrive "none") | Should -Be ""
    }

    It "製品のソース（scripts\native）からも求められる" {
        getNativeSourceHash $script:nativeDir | Should -Match '^[0-9a-f]{64}$'
    }
}

Describe "resolveNativeCore（DLL を読み込む前に決まる理由）" -Tag Io {
    BeforeAll {
        $script:sourceDir = newSourceDir @{ "A.cs" = "class A {}" }
    }

    It "<label>は <reason>（DLL を読み込まない）" -TestCases @(
        @{ label = "PowerShell の道に倒す切り替え"; reason = "disabled"; mode = "FullLanguage"; single = $false; disabled = $true; dll = "fake" }
        @{ label = "制限言語モード"; reason = "language-mode"; mode = "ConstrainedLanguage"; single = $false; disabled = $false; dll = "fake" }
        @{ label = "単一 .ps1 版"; reason = "single-script"; mode = "FullLanguage"; single = $true; disabled = $false; dll = "fake" }
        @{ label = "DLL が無い"; reason = "no-dll"; mode = "FullLanguage"; single = $false; disabled = $false; dll = "" }
        @{ label = "版の印が無い（DLL でないファイル）"; reason = "stale"; mode = "FullLanguage"; single = $false; disabled = $false; dll = "fake" }
    ) {
        param ($label, $reason, $mode, $single, $disabled, $dll)
        $path = Join-Path $script:sourceDir "tebunko.core.dll"
        if ($dll) { [System.IO.File]::WriteAllText($path, "not a dll") } elseif (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path }
        $state = resolveNativeCore -dllPath $path -sourceDir $script:sourceDir -languageMode $mode -singleScript $single -disabled $disabled
        $state.Reason | Should -Be $reason -Because "$label のとき、DLL を読み込む前に PowerShell の道に決まる"
        $state.Core | Should -BeNullOrEmpty
    }

    It "ソースを読めない（ほかがロックしている）と source-unreadable で、例外を外へ出さない" {
        $dir = newSourceDir @{ "A.cs" = "class A {}"; "tebunko.core.dll" = "not a dll" }
        $lock = [System.IO.File]::Open((Join-Path $dir "A.cs"), [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::None)
        try {
            $state = resolveNativeCore -dllPath (Join-Path $dir "tebunko.core.dll") -sourceDir $dir -languageMode "FullLanguage" -singleScript $false -disabled $false
        } finally {
            $lock.Dispose()
        }
        $state.Reason | Should -Be "source-unreadable"
        $state.Detail | Should -Not -BeNullOrEmpty
        $state.Core | Should -BeNullOrEmpty
    }

    It "ソースの一覧を取れない（権限など）と source-unreadable で、黙って no-source にしない" {
        $dir = newSourceDir @{ "A.cs" = "class A {}"; "tebunko.core.dll" = "not a dll" }
        Mock Get-ChildItem { throw (New-Object System.UnauthorizedAccessException "denied") } -ParameterFilter { $Filter -eq "*.cs" }
        $state = resolveNativeCore -dllPath (Join-Path $dir "tebunko.core.dll") -sourceDir $dir -languageMode "FullLanguage" -singleScript $false -disabled $false
        $state.Reason | Should -Be "source-unreadable"
        $state.Detail | Should -Match "denied"
    }

    It "ソースが無いと no-source" {
        $dir = newSourceDir @{ "tebunko.core.dll" = "not a dll" }
        (resolveNativeCore -dllPath (Join-Path $dir "tebunko.core.dll") -sourceDir $dir -singleScript $false -disabled $false).Reason | Should -Be "no-source"
    }

    It "単一 .ps1 版かは、埋め込んだ版の文字列（bundledVersion）で見分ける" {
        $bundledVersion = @{ Tag = "v1.0.0"; Sha = ("0" * 40) }
        (resolveNativeCore -dllPath (Join-Path $TestDrive "none.dll") -disabled $false).Reason | Should -Be "single-script"
    }
}

Describe "getNativeLoadFailureReason" -Tag Unit {
    It "読み込みの失敗の理由（<case>）" -TestCases @(
        # 0x80131515（ネットワーク上の場所から来たアセンブリ）= -2146233067、0x800711C7（WDAC の方針）= -2147020345
        @{ case = "0x80131515 が外の例外"; hresult = -2146233067; shape = "outer"; expected = "blocked" }
        @{ case = "0x80131515 が内側の例外"; hresult = -2146233067; shape = "inner"; expected = "blocked" }
        @{ case = "0x800711C7 が外の例外"; hresult = -2147020345; shape = "outer"; expected = "policy-blocked" }
        @{ case = "0x800711C7 が内側の例外"; hresult = -2147020345; shape = "inner"; expected = "policy-blocked" }
        # PowerShell からメソッドを呼んだときの形: MethodInvocationException → TargetInvocationException → FileLoadException
        @{ case = "0x800711C7 が 3 段の鎖の奥"; hresult = -2147020345; shape = "chain"; expected = "policy-blocked" }
        @{ case = "そのほかの HRESULT"; hresult = -2147024894; shape = "inner"; expected = "load-failed" }
    ) {
        param ($case, $hresult, $shape, $expected)
        switch ($shape) {
            "outer" { $exception = New-Object System.Runtime.InteropServices.COMException "x", $hresult }
            "inner" {
                $exception = New-Object System.IO.FileLoadException "outer", (New-Object System.Runtime.InteropServices.COMException "x", $hresult)
            }
            "chain" {
                $load = New-Object System.IO.FileLoadException "load"
                # HResult の setter は protected なので、リフレクションで決める
                [System.Exception].GetProperty("HResult").GetSetMethod($true).Invoke($load, @($hresult))
                $target = New-Object System.Reflection.TargetInvocationException $load
                $exception = New-Object System.Management.Automation.MethodInvocationException "invoke", $target
            }
        }
        getNativeLoadFailureReason $exception | Should -Be $expected
    }

    It "そのほかの例外・例外が無いときは load-failed" {
        getNativeLoadFailureReason (New-Object System.IO.FileNotFoundException "x") | Should -Be "load-failed"
        getNativeLoadFailureReason $null | Should -Be "load-failed"
    }
}

Describe "getNativeCore・getNativeCoreStatus・setNativeCoreEnabled" -Tag Io {
    BeforeEach { saveNativeCoreState }
    AfterEach { restoreNativeCoreState }

    It "決めた結果をプロセスで覚え、2 回目は決め直さない" {
        $script:nativeCoreState = @{ Core = $null; Reason = "no-dll"; Detail = "" }
        $script:nativeCoreDisabled = $false
        getNativeCore | Should -BeNullOrEmpty
        $status = getNativeCoreStatus
        $status.Used | Should -Be $false
        $status.Reason | Should -Be "no-dll"
        $status.Placed | Should -Be $false
        $status.Mark | Should -Be ""
    }

    It "置いてあるのに使えない理由（<reason>）は Placed が真" -TestCases @(
        @{ reason = "stale" }
        @{ reason = "blocked" }
        @{ reason = "policy-blocked" }
        @{ reason = "load-failed" }
        @{ reason = "contract" }
        @{ reason = "no-source" }
        @{ reason = "source-unreadable" }
    ) {
        param ($reason)
        $script:nativeCoreState = @{ Core = $null; Reason = $reason; Detail = "x" }
        $script:nativeCoreDisabled = $false
        $status = getNativeCoreStatus
        $status.Placed | Should -Be $true
        $status.Used | Should -Be $false
        $status.Detail | Should -Be "x"
    }

    It "切り替えで PowerShell の道に倒すと、使える DLL があっても `$null を返し、戻すとまた返す" {
        $core = [pscustomobject]@{ Contract = 1; Mark = "0123456789abcdef" }
        $script:nativeCoreState = @{ Core = $core; Reason = "loaded"; Detail = "" }
        setNativeCoreEnabled $false
        getNativeCore | Should -BeNullOrEmpty
        (getNativeCoreStatus).Reason | Should -Be "disabled"
        (getNativeCoreStatus).Placed | Should -Be $true
        (getNativeCoreStatus).Mark | Should -Be ""
        setNativeCoreEnabled $true
        getNativeCore | Should -Be $core
        (getNativeCoreStatus).Used | Should -Be $true
        # 使っているときは、読み込んだ DLL の版の印を返す（バージョン情報に出す）
        (getNativeCoreStatus).Mark | Should -Be "0123456789abcdef"
    }

    It "まだ決めていなければ、置き場の DLL を見て決める（DLL を置いていない run は no-dll）" -Skip:$dllPlaced {
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        getNativeCore | Should -BeNullOrEmpty
        (getNativeCoreStatus).Reason | Should -Be "no-dll"
    }
}

# DLL を作って、別の powershell.exe で読み込む（このプロセスには読み込まない）
Describe "ビルドした DLL を、別のプロセスで読み込む" -Tag Io {
    BeforeAll {
        $script:buildDir = Join-Path $TestDrive "build"
        & "${scriptsDir}\native\build.ps1" -OutDir $script:buildDir *> $null
        $script:builtDll = Join-Path $script:buildDir "tebunko.core.dll"
        $script:probe = Join-Path $TestDrive "probe.ps1"
        # 読み込みの理由と、使えるときは照合の口を呼んだ結果を 1 行ずつ出す
        $probeText = @'
param ([string]$native, [string]$dll, [string]$sources, [string]$mode)
if ($mode -eq "ConstrainedLanguage") { $ExecutionContext.SessionState.LanguageMode = "ConstrainedLanguage" }
. $native
$state = resolveNativeCore -dllPath $dll -sourceDir $sources -singleScript $false -disabled $false
$state.Reason
if ($state.Core) {
    $request = New-Object Tebunko.Native.MatchRequest
    $request.Contract = $state.Core.Contract
    try { $state.Core.Matcher::Run($request) } catch { $_.Exception.InnerException.GetType().Name }
}
'@
        [System.IO.File]::WriteAllText($script:probe, $probeText, (New-Object System.Text.UTF8Encoding($true)))

        function script:invokeProbe([string]$dll, [string]$mode = "FullLanguage", [string]$sources = $script:nativeDir) {
            $exe = Join-Path ([System.Environment]::SystemDirectory) "WindowsPowerShell\v1.0\powershell.exe"
            return , @(& $exe -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File $script:probe "${scriptsDir}\tebunko\core\native.ps1" $dll $sources $mode)
        }
    }

    It "build.ps1 が DLL を作り、版の印（ProductVersion）がソースのハッシュ、ファイルの版が数字の形になる" {
        Test-Path -LiteralPath $script:builtDll | Should -Be $true
        readNativeMark $script:builtDll | Should -Be (getNativeSourceHash $script:nativeDir)
        [System.Diagnostics.FileVersionInfo]::GetVersionInfo($script:builtDll).FileVersion | Should -Be "$($script:nativeContract).0.0.0"
        Test-Path -LiteralPath (Join-Path $script:buildDir "obj") | Should -Be $false
    }

    It "同じソースから 2 回ビルドすると、バイト単位で同じ DLL になる" {
        # ビルドの日時は秒の単位で入るので、1 秒以上空けて、偶然そろうことを避ける
        Start-Sleep -Milliseconds 1100
        $again = Join-Path $TestDrive "build-again"
        & "${scriptsDir}\native\build.ps1" -OutDir $again *> $null
        (Get-FileHash -LiteralPath (Join-Path $again "tebunko.core.dll") -Algorithm SHA256).Hash |
            Should -Be (Get-FileHash -LiteralPath $script:builtDll -Algorithm SHA256).Hash
    }

    It "モジュールの GUID の場所を決められないときは、失敗にして、置き場の前の DLL を変えない" {
        # 配列の初期値が無いソースからは、GUID を名前に含む型ができない
        $root = Join-Path $TestDrive "no-guid"
        [void][System.IO.Directory]::CreateDirectory("$root\scripts\native")
        [void][System.IO.Directory]::CreateDirectory("$root\scripts\tebunko\core")
        [System.IO.File]::Copy("${scriptsDir}\native\build.ps1", "$root\scripts\native\build.ps1")
        [System.IO.File]::Copy("${scriptsDir}\tebunko\core\native.ps1", "$root\scripts\tebunko\core\native.ps1")
        [System.IO.File]::WriteAllText("$root\scripts\native\Tiny.cs", "namespace Tebunko.Native { public static class Tiny { public const int Contract = 1; } }")
        $out = Join-Path $root "out"
        [void][System.IO.Directory]::CreateDirectory($out)
        [System.IO.File]::WriteAllText("$out\tebunko.core.dll", "前の DLL")

        { & "$root\scripts\native\build.ps1" -OutDir $out *> $null } | Should -Throw "*GUID の場所を決められません（名前に GUID を含む型が 0 件）*"
        [System.IO.File]::ReadAllText("$out\tebunko.core.dll") | Should -Be "前の DLL"
        Test-Path -LiteralPath "$out\obj" | Should -Be $false
    }

    It "DLL の決まった値への書き換えは、<label> なら、書き換えずに例外にする" -TestCases @(
        @{ label = "GUID を名前に含む型が 2 つ"; names = 2; values = 1; pe = $true; message = "*名前に GUID を含む型が 2 件*" }
        @{ label = "GUID の値が見つからない"; names = 1; values = 0; pe = $true; message = "*GUID の値が 1 か所に決まらない*" }
        @{ label = "GUID の値が 2 か所にある"; names = 1; values = 2; pe = $true; message = "*GUID の値が 1 か所に決まらない*" }
        @{ label = "PE の見出しが無い"; names = 1; values = 1; pe = $false; message = "*PE の見出しがありません*" }
    ) {
        param ($label, $names, $values, $pe, $message)
        # build.ps1 はビルドまで動くので、関数の定義だけを取り出す
        $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\native\build.ps1", [ref]$null, [ref]$null)
        $function = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq "setNativeFixedIds" }, $true)
        . ([scriptblock]::Create($function.Extent.Text))

        $id = [Guid]"01234567-89ab-cdef-0123-456789abcdef"
        $bytes = New-Object System.Collections.Generic.List[byte]
        $bytes.AddRange([byte[]](New-Object byte[] 0x3C))
        $bytes.AddRange([BitConverter]::GetBytes([int]0x40))
        $bytes.AddRange([System.Text.Encoding]::ASCII.GetBytes($(if ($pe) { "PE`0`0" } else { "XX`0`0" })))
        $bytes.AddRange([byte[]](New-Object byte[] 8))
        for ($i = 0; $i -lt $names; $i++) { $bytes.AddRange([System.Text.Encoding]::ASCII.GetBytes("<PrivateImplementationDetails>" + $id.ToString("B").ToUpperInvariant() + "`0")) }
        for ($i = 0; $i -lt $values; $i++) { $bytes.AddRange($id.ToByteArray()); $bytes.Add(0) }
        $file = Join-Path $TestDrive "ids.dll"
        [System.IO.File]::WriteAllBytes($file, $bytes.ToArray())

        { setNativeFixedIds $file ("ab" * 32) } | Should -Throw $message
        [Convert]::ToBase64String([System.IO.File]::ReadAllBytes($file)) | Should -Be ([Convert]::ToBase64String($bytes.ToArray()))
    }

    It "今のソースと同じ印の DLL は読み込み、照合の口を呼べる（中身の無い頼みは断る）" {
        $lines = invokeProbe $script:builtDll
        $lines[0] | Should -Be "loaded"
        $lines[1] | Should -Be "ArgumentException"
    }

    It "ソースが変わった後の DLL（版の印が違う）は読み込まない" {
        $changed = newSourceDir @{ "NativeInfo.cs" = "// changed" }
        (invokeProbe $script:builtDll "FullLanguage" $changed)[0] | Should -Be "stale"
    }

    It "制限言語モードでは DLL を読み込まない" {
        (invokeProbe $script:builtDll "ConstrainedLanguage")[0] | Should -Be "language-mode"
    }

    It "Mark-of-the-Web が付いた DLL は、ブロックされたと分かる" {
        # 断られた DLL も、そのプロセスが終わるまでロックされる（TestDrive を消せなくなる）ので、別のプロセスで確かめる
        $blocked = Join-Path $TestDrive "blocked"
        [void][System.IO.Directory]::CreateDirectory($blocked)
        $dll = Join-Path $blocked "tebunko.core.dll"
        [System.IO.File]::Copy($script:builtDll, $dll)
        Set-Content -LiteralPath $dll -Stream "Zone.Identifier" -Value "[ZoneTransfer]`r`nZoneId=3"
        (invokeProbe $dll)[0] | Should -Be "blocked"
    }
    It "DLL でないファイルに今の印は付かないので、壊れた DLL は読み込まない" {
        $broken = Join-Path $TestDrive "broken"
        [void][System.IO.Directory]::CreateDirectory($broken)
        $dll = Join-Path $broken "tebunko.core.dll"
        [System.IO.File]::WriteAllText($dll, "MZ not a dll")
        (invokeProbe $dll)[0] | Should -Be "stale"
    }
}

# 置き場に DLL を置いた run（CI の「DLL あり」・手元でビルドしたとき）だけ。このプロセスに読み込む
Describe "置き場の DLL を読み込む（DLL あり）" -Tag Io -Skip:(!$dllPlaced) {
    BeforeEach { saveNativeCoreState }
    AfterEach { restoreNativeCoreState }

    It "今のソースからビルドした DLL を使い、口の版が合う" {
        $script:nativeCoreState = $null
        $script:nativeCoreDisabled = $false
        $core = getNativeCore
        (getNativeCoreStatus).Reason | Should -Be "loaded"
        (getNativeCoreStatus).Mark | Should -Be (getNativeSourceHash (getNativeDir))
        $core.Contract | Should -Be $script:nativeContract
        $request = New-Object ($core.Matcher.Assembly.GetType("Tebunko.Native.MatchRequest"))
        $request.Contract = $core.Contract
        { $core.Matcher::Run($request) } | Should -Throw "*本文・照合の条件・規則のどれかがありません*"
    }
}
