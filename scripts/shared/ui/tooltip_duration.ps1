# ツールチップを出しておく時間（ToolTipService.ShowDuration）の既定を、アプリ全体で有限にする。
# .NET Framework 4.8.1 以降は既定が Int32.MaxValue。ツールチップが開くと WPF はこの間隔の DispatcherTimer を作り、
# 期限（TickCount + 間隔）が桁あふれする。ほかのタイマーが期限を過ぎて残っていると、ディスパッチャーはこのタイマーを
# いちばん早いと選び、画面の DispatcherTimer が全部止まる（docs/design/gui/responsiveness.md「ツールチップの表示時間」）。
# 起動のはじめ（部品を作る前）に gui.ps1 が呼ぶ。

function getToolTipShowDurationMilliseconds {
    # ツール全体のツールチップの表示時間（1 時間）。期限どうしの差が 2^31 に届かないよう、2^30 ms より十分に小さくする
    return 3600000
}

function testToolTipShowDurationOverride {
    # 今の既定（ミリ秒）から、上書きするかを決める。2^30 ms を超えるとき（4.8.1 以降の Int32.MaxValue）だけ上書きする。
    # 4.8 の既定（5 秒）と、上書き済みの値は変えない
    param ([int]$current)

    return $current -gt 1073741824
}

function setToolTipShowDurationDefault {
    # FrameworkElement と FrameworkContentElement のツールチップの表示時間の既定を上書きする。明示した値はそのまま効く。
    # 何度呼んでもよい（同じ型への 2 回目の OverrideMetadata は例外になるので、今の既定を見て、要るときだけ上書きする）。
    # 上書きできなかったときは、例外の文を返す（起動は続ける。画面のタイマーの見張りが安全網として残る）。できたら $null
    $property = [System.Windows.Controls.ToolTipService]::ShowDurationProperty
    try {
        foreach ($type in @([System.Windows.FrameworkElement], [System.Windows.FrameworkContentElement])) {
            if (testToolTipShowDurationOverride $property.GetMetadata($type).DefaultValue) {
                $property.OverrideMetadata($type, (New-Object System.Windows.FrameworkPropertyMetadata([int](getToolTipShowDurationMilliseconds))))
            }
        }
    } catch {
        return $_.Exception.Message
    }
    return $null
}
