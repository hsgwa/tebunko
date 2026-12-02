# PoC（画面の分の計測）: 写したツールの screens.ps1 から、search_session.ps1 の直後に読み込む（measure_screen.ps1 が写しにだけ足す。製品のコードは変えない）。
# pumpSearch（100 ms ごとのタイマーで、Queue のヒットを表に移す）を包み、画面のスレッドが使った時間と、表に出た時刻を、処理の記録の区分 poc に書く。
#   画面: 最初の行の描画 … 最初の行を表に入れたあと、配置と描画の段（Render）が済んだ時（Dispatcher の Loaded の優先度で積んだ仕事が動いた時）
#   画面: 総数の描画     … 最後のヒットを表に入れ終えた（finishSearch）あと、同じく描画の段が済んだ時
#   司令: 最初のヒットを Queue へ・司令: 最後のヒットを Queue へ … 写しの search_run.ps1 に足した時刻（Shared.PocFirstTicks・PocLastTicks）
#   画面の分 … pumpSearch の回数・時間の合計・最長（名前に入れる。measure_screen.ps1 が読み分ける）

$script:pocScreen = $null
# 画面のスレッドの内訳（Dispatcher の優先度ごとの仕事の時間と、何もしていない時間）。probe.cs
if (-not ("PocDispatcherProbe" -as [type])) {
    Add-Type -TypeDefinition ([System.IO.File]::ReadAllText("$PSScriptRoot\poc_probe.cs")) -ReferencedAssemblies ([System.Windows.Threading.Dispatcher].Assembly.Location)
}
Set-Item -Path function:pocOriginalPumpSearch -Value ${function:pumpSearch}
Set-Item -Path function:pocOriginalFlushResults -Value ${function:flushResults}
Set-Item -Path function:pocOriginalFinishResults -Value ${function:finishResults}

# 内訳: 表に移す分（flushResults。見出しを ObservableCollection に足す・プレビューの高さ）と、終わりの整え（finishResults）
function flushResults {
    param ([switch]$SkipPaneHeight)
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    pocOriginalFlushResults -SkipPaneHeight:$SkipPaneHeight
    if ($null -ne $script:pocScreen) { $script:pocScreen.FlushMs += $watch.Elapsed.TotalMilliseconds }
}

function finishResults {
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    pocOriginalFinishResults
    if ($null -ne $script:pocScreen) { $script:pocScreen.FinishMs += $watch.Elapsed.TotalMilliseconds }
}

function pumpSearch {
    $s = $script:search
    if ($null -ne $s -and ($null -eq $script:pocScreen -or -not [object]::ReferenceEquals($script:pocScreen.Search, $s))) {
        $script:pocScreen = @{ Search = $s; Count = 0; TotalMs = 0.0; MaxMs = 0.0; First = $false; FlushMs = 0.0; FinishMs = 0.0; FirstStart = 0L; LastStart = 0L }
        [PocDispatcherProbe]::Start($ui.ResultGrid.Dispatcher)
    }
    if ($null -ne $s) {
        $now = [System.Diagnostics.Stopwatch]::GetTimestamp()
        if ($script:pocScreen.FirstStart -eq 0) { $script:pocScreen.FirstStart = $now }
        $script:pocScreen.LastStart = $now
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
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $gap = $(if ($state.Count -gt 1) { ($state.LastStart - $state.FirstStart) * 1000.0 / [System.Diagnostics.Stopwatch]::Frequency / ($state.Count - 1) } else { 0.0 })
        $text = "画面の分 回数={0} 合計ms={1} 最長ms={2} 件数={3} 見出し={4} 表の行={5} 表に移すms={6} 終わりの整えms={7} 間隔平均ms={8}" -f $state.Count,
            $state.TotalMs.ToString("0.0", $inv), $state.MaxMs.ToString("0.0", $inv),
            $script:hitCount, $script:groupList.Count, $script:resultItems.Count,
            $state.FlushMs.ToString("0.0", $inv), $state.FinishMs.ToString("0.0", $inv), $gap.ToString("0.0", $inv)
        markTrace "poc" $text
        [void]$ui.ResultGrid.Dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Loaded, [Action]{
            markTrace "poc" "画面: 総数の描画"
            [PocDispatcherProbe]::Stop()
            markTrace "poc" ("画面の内訳 " + [PocDispatcherProbe]::Report() + " 形=" + $script:pocVariant)
            writeTrace "poc" $workspace.TraceDir
        })
    }
}
