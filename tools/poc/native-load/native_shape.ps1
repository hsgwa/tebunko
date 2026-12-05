# PoC: DLL を読み込む関数の 2 つの形（製品のコードではない。clm_child.ps1 が dot source する）。
#   getNativeCore        … 最初に言語モードを見て、FullLanguage でなければメソッドを呼ばずに $null を返す形
#   getNativeCoreNoCheck … 言語モードを見ずに try/catch の中で LoadFrom とメソッドを呼ぶ形（比べのため）
# どちらも、読み込めたら DLL の版の印（AssemblyInformationalVersion）を返す。型名は関数の中にだけ書く。

function getNativeCore([string]$dll) {
    if ($ExecutionContext.SessionState.LanguageMode -ne "FullLanguage") { return $null }
    try {
        [void][System.Reflection.Assembly]::LoadFrom($dll)
        return [TebunkoPoc.NativeCore]::Version()
    } catch { return $null }
}

function getNativeCoreNoCheck([string]$dll) {
    try {
        [void][System.Reflection.Assembly]::LoadFrom($dll)
        return [TebunkoPoc.NativeCore]::Version()
    } catch { return $null }
}
