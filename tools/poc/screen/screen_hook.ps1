# PoC（画面の分の計測）: 写したツールの screens.ps1 から、search_session.ps1 の直後に読み込む（measure_screen.ps1 が写しにだけ足す。製品のコードは変えない）。
# pumpSearch（100 ms ごとのタイマーで、Queue のヒットを表に移す）を包み、画面のスレッドが使った時間と、表に出た時刻を、処理の記録の区分 poc に書く。
#   画面: 最初の行の描画 … 最初の行を表に入れたあと、配置と描画の段（Render）が済んだ時（Dispatcher の Loaded の優先度で積んだ仕事が動いた時）
#   画面: 総数の描画     … 最後のヒットを表に入れ終えた（finishSearch）あと、同じく描画の段が済んだ時
#   司令: 最初のヒットを Queue へ・司令: 最後のヒットを Queue へ … 写しの search_run.ps1 に足した時刻（Shared.PocFirstTicks・PocLastTicks）
#   画面の分 … pumpSearch の回数・時間の合計・最長（名前に入れる。measure_screen.ps1 が読み分ける）

$script:pocScreen = $null
Set-Item -Path function:pocOriginalPumpSearch -Value ${function:pumpSearch}

function pumpSearch {
    $s = $script:search
    if ($null -ne $s -and ($null -eq $script:pocScreen -or -not [object]::ReferenceEquals($script:pocScreen.Search, $s))) {
        $script:pocScreen = @{ Search = $s; Count = 0; TotalMs = 0.0; MaxMs = 0.0; First = $false }
    }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    pocOriginalPumpSearch
    $ms = $watch.Elapsed.TotalMilliseconds
    if ($null -eq $s) {
        return
    }
    $state = $script:pocScreen
    $state.Count++
    $state.TotalMs += $ms
    $state.MaxMs = [Math]::Max($state.MaxMs, $ms)
    if (-not $state.First -and $script:hitCount -gt 0) {
        $state.First = $true
        if ($s.Shared.PocFirstTicks) {
            markTrace "poc" "司令: 最初のヒットを Queue へ" -AtTicks ([long]$s.Shared.PocFirstTicks)
        }
        markTrace "poc" "画面: 最初の行を表へ"
        [void]$ui.ResultGrid.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Loaded, [Action]{
            markTrace "poc" "画面: 最初の行の描画"
        })
    }
    if ($null -eq $script:search) {
        # finishSearch まで済んだ（この回で終わった）
        if ($s.Shared.PocLastTicks) {
            markTrace "poc" "司令: 最後のヒットを Queue へ" -AtTicks ([long]$s.Shared.PocLastTicks)
        }
        markTrace "poc" "画面: 総数"
        $text = "画面の分 回数={0} 合計ms={1} 最長ms={2} 件数={3} 見出し={4} 表の行={5}" -f $state.Count,
            $state.TotalMs.ToString("0.0", [System.Globalization.CultureInfo]::InvariantCulture),
            $state.MaxMs.ToString("0.0", [System.Globalization.CultureInfo]::InvariantCulture),
            $script:hitCount, $script:groupList.Count, $script:resultItems.Count
        markTrace "poc" $text
        [void]$ui.ResultGrid.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Loaded, [Action]{
            markTrace "poc" "画面: 総数の描画"
            writeTrace "poc" $workspace.TraceDir
        })
    }
}
