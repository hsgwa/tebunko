# 制限のある環境の確かめ（.github\workflows\restricted.yml）で、tebunko を置いたフォルダの中から 1 回だけ動かす小さな確かめ。
# C# の部品（DLL）を使うかを製品と同じ関数（getNativeCoreStatus）で決め、ステータスバーに出す文（getNativeStatusView）と、
# 使うときは照合の口（Matcher.Run）を 1 回呼べたかを、JSON にして -Out に書く。
# 制限言語モードでも最後まで動くよう、決めた後はコマンドレットだけで書く（.NET のメソッドは FullLanguage のときだけ呼ぶ）。
# 置いたフォルダの許可で言語モードが決まるので、このファイルは tebunko と同じフォルダ（tools\）から -File で起動する（tools\restricted_run.ps1）。
param (
    [Parameter(Mandatory = $true)]
    [string]$Out
)

$rootDir = Split-Path $PSScriptRoot -Parent
$result = @{
    LanguageMode = "$($ExecutionContext.SessionState.LanguageMode)"
    PSVersion = "$($PSVersionTable.PSVersion)"
    Root = $rootDir
}

try {
    . "$rootDir\scripts\tebunko\core\native.ps1"
    . "$rootDir\scripts\tebunko\ui\native_view.ps1"
    . "$rootDir\scripts\tebunko\ui\shell\status_bar_view.ps1"
    $status = getNativeCoreStatus
    $view = getNativeStatusView $status
    $result.Used = $status.Used
    $result.Reason = $status.Reason
    $result.Detail = $status.Detail
    $result.Placed = $status.Placed
    $result.ViewShow = $view.Show
    $result.ViewText = $view.Text
    $result.ViewToolTip = $view.ToolTip
} catch {
    $result.Error = "$_"
}

# 照合の口を 1 回呼ぶ。今の照合はまだ C# に入っていないので、DLL の中の NotSupportedException が返れば、C# のメソッドまで届いている
if ($result.Used -eq $true) {
    try {
        $core = getNativeCore
        $request = $core.Matcher.Assembly.CreateInstance("Tebunko.Native.MatchRequest")
        $request.Contract = $core.Contract
        [void]($core.Matcher)::Run($request)
        $result.Matcher = "returned"
    } catch {
        $inner = $_.Exception
        while ($null -ne $inner.InnerException) {
            $inner = $inner.InnerException
        }
        $result.Matcher = "$($inner.GetType().FullName): $($inner.Message)"
    }
}

$result | ConvertTo-Json | Set-Content -LiteralPath $Out -Encoding UTF8
