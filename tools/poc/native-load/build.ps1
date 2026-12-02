# PoC: C# の DLL を .NET Framework 4 の csc.exe でビルドする部品（製品のコードではない。dot source して使う）。
# ソースは NativeCore.cs と、大きさをそろえるためのメソッドのソース（生成。marker で中身を変えられる）。
# 版の印は、両方のソースの SHA-256（SHA256CryptoServiceProvider）を AssemblyInformationalVersion に書く。AssemblyFileVersion は数字の形で書く。
# ビルドの引数: -noconfig -target:library -optimize+ -warnaserror+ -codepage:65001 -langversion:5・標準の参照 5 つ。

$pocReferences = @("System.dll", "System.Core.dll", "System.Xml.dll", "System.Data.dll", "Microsoft.CSharp.dll")

function getCscPath {
    # 今のプロセスの .NET Framework の csc.exe（64 ビットのプロセスなら Framework64 の下）
    return (Join-Path ([System.Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()) "csc.exe")
}

function getSourceHash([string[]]$texts) {
    # ソースの文字列（UTF-8）をつないだものの SHA-256（16 進の小文字）
    $sha = New-Object System.Security.Cryptography.SHA256CryptoServiceProvider
    try {
        $bytes = [System.Text.Encoding]::UTF8.GetBytes(($texts -join "`n"))
        return (($sha.ComputeHash($bytes) | ForEach-Object { $_.ToString("x2") }) -join "")
    } finally { $sha.Dispose() }
}

function newPadSource([string]$marker, [int]$methods) {
    # 大きさをそろえるためのメソッド（methods 個）。marker を定数に入れるので、marker が違えば中身（とハッシュ）が違う
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("namespace TebunkoPoc {")
    [void]$sb.AppendLine("    public static class NativePad {")
    [void]$sb.AppendLine(("        public const string Marker = ""{0}"";" -f $marker))
    for ($i = 0; $i -lt $methods; $i++) {
        [void]$sb.AppendLine(("        public static int Pad{0}(int[] values) {{ int sum = {0}; for (int i = 0; i < values.Length; i++) {{ sum += values[i] * {1} + (values[i] >> 3); if (sum > 1000000) sum -= 999983; }} return sum; }}" -f $i, ($i % 97 + 3)))
    }
    [void]$sb.AppendLine("    }")
    [void]$sb.AppendLine("}")
    return $sb.ToString()
}

function invokeCsc([string]$csc, [string]$out, [string[]]$sources) {
    # csc.exe を呼び、終了コード・出力・かかった ms を返す
    $arguments = @("-nologo", "-noconfig", "-target:library", "-optimize+", "-warnaserror+", "-codepage:65001", "-langversion:5", ("-out:" + $out))
    foreach ($r in $pocReferences) { $arguments += ("-reference:" + $r) }
    $arguments += $sources
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $output = & $csc @arguments 2>&1
    $code = $LASTEXITCODE
    $ms = $watch.Elapsed.TotalMilliseconds
    return [ordered]@{ ExitCode = $code; Ms = [Math]::Round($ms, 1); Output = ((@($output) | ForEach-Object { [string]$_ }) -join "`n").Trim() }
}

function buildNativeDll {
    # DLL を out に作る。ソースは out と同じフォルダの src に置く。結果（終了コード・ms・ハッシュ・読み込まずに読んだ版・大きさ）を返す
    param ([string]$out, [string]$marker = "base", [int]$padMethods = 800)
    $dir = Split-Path -Parent $out
    $src = Join-Path $dir "src"
    [void][System.IO.Directory]::CreateDirectory($src)
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $body = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot "NativeCore.cs"), [System.Text.Encoding]::UTF8)
    $pad = newPadSource $marker $padMethods
    $hash = getSourceHash @($body, $pad)
    $info = "using System.Reflection;`r`n[assembly: AssemblyInformationalVersion(""$hash"")]`r`n[assembly: AssemblyFileVersion(""0.1.0.0"")]`r`n[assembly: AssemblyVersion(""0.1.0.0"")]`r`n"
    $files = @((Join-Path $src "NativeCore.cs"), (Join-Path $src "NativePad.cs"), (Join-Path $src "AssemblyInfo.cs"))
    [System.IO.File]::WriteAllText($files[0], $body, $utf8Bom)
    [System.IO.File]::WriteAllText($files[1], $pad, $utf8Bom)
    [System.IO.File]::WriteAllText($files[2], $info, $utf8Bom)
    $result = invokeCsc (getCscPath) $out $files
    $result.Hash = $hash
    $result.ProductVersion = $null; $result.FileVersion = $null; $result.Bytes = $null
    if ($result.ExitCode -eq 0 -and (Test-Path -LiteralPath $out)) {
        $fvi = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($out)
        $result.ProductVersion = $fvi.ProductVersion
        $result.FileVersion = $fvi.FileVersion
        $result.Bytes = (Get-Item -LiteralPath $out).Length
    }
    return $result
}

function buildWarningDll([string]$out) {
    # 警告が出るソース（使わない変数 CS0168）を同じ引数でビルドする。-warnaserror+ が効いていれば失敗する
    $dir = Split-Path -Parent $out
    [void][System.IO.Directory]::CreateDirectory($dir)
    $file = Join-Path $dir "Warning.cs"
    [System.IO.File]::WriteAllText($file, "namespace TebunkoPoc { public static class Warn { public static void F() { int unused; } } }`r`n", (New-Object System.Text.UTF8Encoding($true)))
    return invokeCsc (getCscPath) $out @($file)
}
