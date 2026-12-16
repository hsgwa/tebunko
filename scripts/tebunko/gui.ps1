# 画面（WPF）の起動口。
#
# ［インデックス管理］［検索］［設定］の 3 タブ。画面の定義は xaml\tebunko.xaml。
# インデックス作成は indexer.ps1 をウィンドウを出さずに起動して進み具合を表示し、検索は画面内で行う。
#
# このファイルは起動口。画面の中身は ui\gui_main.ps1（startGui）と、そこから読み込む ui\ 配下・..\shared\ui\ 配下に分けてある。
# 起動そのものに失敗したとき（Add-Type・読み込み・画面の組み立てで例外）は、ui\startup_error.ps1 の reportStartupFailure が知らせる。

# 読み込みの行は、相手のパスを [WildcardPattern]::Escape に通す（フォルダ名の [ ] がパターンとして読まれないように）。Escape はバッククォートをエスケープしないので、先に二重にする。
# これは Windows PowerShell 5.1 だけを対象にした書き方（PowerShell 7 以降の Escape はバッククォートも扱うので、二重になる）
# 起動の失敗の記録（startup_error.txt）はツールのフォルダ（${rootDir}）に書く。その前に、どこで失敗しても書けるよう、先にパスの定義だけを読み込む
. ([WildcardPattern]::Escape("$PSScriptRoot\..\shared\core\paths.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\ui\startup_error_view.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\ui\startup_error.ps1".Replace('`', '``')))

try {
    # 処理の記録（shared/core/trace.ps1）。環境変数 TEBUNKO_TRACE（区分名をカンマで並べる。* で全部。無ければ記録しない）を読むのはここだけ。
    # 経過の起点は、このプロセスの起動時刻（記録を入れるときだけ調べる）
    . ([WildcardPattern]::Escape("$PSScriptRoot\..\shared\core\trace.ps1".Replace('`', '``')))
    $script:traceSpec = $env:TEBUNKO_TRACE
    initTrace $script:traceSpec $(if ($script:traceSpec) { [System.Diagnostics.Process]::GetCurrentProcess().StartTime.ToUniversalTime().Ticks } else { 0 })
    markTrace "startup" "01 PowerShell の起動"
    Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Windows.Forms
    # ツールチップの表示時間の既定を有限にする。部品を作る前（起動中の表示より前）に呼ぶ（docs/design/gui/responsiveness.md「ツールチップの表示時間」）
    . ([WildcardPattern]::Escape("$PSScriptRoot\..\shared\ui\tooltip_duration.ps1".Replace('`', '``')))
    $toolTipShowDurationFailure = setToolTipShowDurationDefault

    # ---- 起動中の表示 ----
    # スクリプトの読み込みに数秒かかるため、先に小さなウィンドウ（xaml\splash.xaml）を出して、起動していることを知らせる。
    # 画面（$window）を描き終わったら閉じる（ContentRendered）。多重起動の判定より前に出すため、2 つ目の起動でも一瞬出る
    . ([WildcardPattern]::Escape("$PSScriptRoot\ui\splash.ps1".Replace('`', '``')))
    $script:splash = showSplash "$PSScriptRoot\xaml\splash.xaml" "$PSScriptRoot\xaml\app_icon.xaml"
    stepSplash 5

    # zip 展開で付く Mark-of-the-Web（外部由来の印）を、scripts 配下から消す。印が残っていると
    # RemoteSigned でスクリプトの読み込みがブロックされるため。通常は tebunko.bat が起動前に消すが、
    # ショートカットから直接起動したときや、あとでファイルを差し替えたときのために、ここでも消しておく。
    # （この gui.ps1 自身が印付きだと、この行に来る前にブロックされる。その場合は tebunko.bat から起動する）
    # 単一 .ps1 版（${bundledScriptPath} あり）ではしない。動き始めた後に自分の印を消しても起動には効かず、
    # EDR からは防御の回避に見えるため
    if ($null -eq (Get-Variable -Name bundledScriptPath -ErrorAction SilentlyContinue)) {
        try {
            Get-ChildItem -LiteralPath (Split-Path $PSScriptRoot -Parent) -Recurse -File -ErrorAction SilentlyContinue | Unblock-File -ErrorAction SilentlyContinue
        } catch { }
    }

    . ([WildcardPattern]::Escape("$PSScriptRoot\..\shared\shared.ps1".Replace('`', '``')))
    . ([WildcardPattern]::Escape("$PSScriptRoot\core\settings.ps1".Replace('`', '``')))
    . ([WildcardPattern]::Escape("$PSScriptRoot\lib.ps1".Replace('`', '``')))
    stepSplash 40

    . ([WildcardPattern]::Escape("$PSScriptRoot\..\shared\ui\types.ps1".Replace('`', '``')))
    . ([WildcardPattern]::Escape("$PSScriptRoot\ui\search\result_types.ps1".Replace('`', '``')))
    . ([WildcardPattern]::Escape("$PSScriptRoot\ui\search\target_types.ps1".Replace('`', '``')))
    . ([WildcardPattern]::Escape("$PSScriptRoot\ui\index\index_types.ps1".Replace('`', '``')))
    . ([WildcardPattern]::Escape("$PSScriptRoot\..\shared\ui\app_host.ps1".Replace('`', '``')))
    setGuiErrorLogSource { getToolGuiErrorLogFile } { getToolGuiErrorLogHeader }
    if ($toolTipShowDurationFailure) {
        writeErrorLog "ツールチップの表示時間の既定を変えられませんでした" $null @($toolTipShowDurationFailure) -kind 注意
    }
    . ([WildcardPattern]::Escape("$PSScriptRoot\..\shared\ui\trimmed_tooltip.ps1".Replace('`', '``')))
    stepSplash 50

    . ([WildcardPattern]::Escape("$PSScriptRoot\ui\gui_main.ps1".Replace('`', '``')))
    startGui -TebunkoDir $PSScriptRoot
} catch {
    exit (reportStartupFailure $_)
}
