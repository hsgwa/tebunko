# 画面をまたぐ仕事の旗の入れ物（枠の領域）。$script:appFlags に触るのはこのファイルだけ。
# shell\services.ps1 が読み込み、直後に initAppFlagsState を呼ぶ（画面のファイルより先に作る）。
# 押せる・押せないは、判断層の getJobGates（index\index_edit_view.ps1）で決める。旗を上げ下げしても、画面の更新は呼ばない。

function initAppFlagsState {
    # 入れ物を作る。旗はどれも [bool] にする（getIndexJobBlocker に [bool] で渡すため、$null のままにしない）
    $script:appFlags = @{
        Jobs = @{
            Preparing  = $false  # インデックス作成を始める前に、ネットワークのワークスペースを裏で確かめている間（startIndexing）
            IndexStore = $false  # 前のインデックスの削除・名前の変更中（別スレッド）
            Archive    = $false  # エクスポート・インポート中（別スレッド）
            Naming     = $false  # ネットワークのワークスペースで、一覧のインデックス名を裏で決めている間（loadTargets）。この間は一覧が空で、追加・削除・インデックス作成の開始・ワークスペースの変更をしない
            Moving     = $false  # ワークスペースの中身を移している間（別スレッド。settings\settings.ps1 の startWorkspaceMove）。IndexStore とは分ける。閉じるのは移し終わるまで待つ
        }
        # 閉じる流れ（docs/design/structure/closing.md「閉じるときの順番」）。読み書きは getCloseState・setCloseState と、待ちの関数を通す
        Close = @{
            Waiting             = $false  # インデックス作成が止まるのを待っている（shell\closing.ps1 の enterIndexingStopFlow）
            Ready               = $false  # 待ち終えた（もう聞かずに閉じる。Closing はそのまま通す）
            Deadline            = $null   # これを過ぎたら、インデックス作成が起動した Office を止める
            Killed              = $false  # Office を止めた
            AskedDuringIndexJob = $false  # インデックスの削除・名前の変更の途中で閉じようとして、終わるのを待った
            AfterIndexJob       = $false  # 削除・名前の変更が終わったら閉じる（待たずに閉じると決めたら戻す）
            Confirming          = $false  # 待たずに閉じるかの確認を出している間（この間は仕事が終わっても閉じず、確認から戻ったときに閉じる）
            AfterWorkspaceMove  = $false  # ワークスペースを移している間に閉じようとした（移し終わったら閉じる）
        }
    }
}

function setJobFlag {
    # 仕事の旗 1 つを上げ下げする。知らない名前は投げる（書き間違いを黙って通さない）
    param (
        [string]$name,
        [bool]$on
    )

    $jobs = $script:appFlags.Jobs
    if (-not $jobs.ContainsKey($name)) {
        throw "仕事の旗の名前が不明です: $name"
    }
    $jobs[$name] = $on
}

function getJobFlags {
    # 仕事の旗の写し（判断層の getJobGates に渡す）。写しを変えても、旗は変わらない
    return $script:appFlags.Jobs.Clone()
}

function testJobFlag {
    # 仕事の旗 1 つを読む。知らない名前は投げる
    param (
        [string]$name
    )

    $jobs = $script:appFlags.Jobs
    if (-not $jobs.ContainsKey($name)) {
        throw "仕事の旗の名前が不明です: $name"
    }
    return [bool]$jobs[$name]
}

function getCurrentJobGates {
    # いまの仕事の旗とインデックス作成中かを集めて、操作の可否（判断層の getJobGates）を返す。
    # 値は途中で変わり得るので、要るたびに呼ぶ（ハンドラの頭で 1 回取って使い回さない）
    #   extraIndexing: ほかに「インデックス作成中」とみなすもの（画面を使わずに起動したインデクサなど）
    #   indexerUnchecked: ほかのインデックス作成が動いていないかを確かめられなかった（testIndexerRunning の Error）
    param (
        [bool]$extraIndexing = $false,
        [bool]$indexerUnchecked = $false
    )

    return (getJobGates (getJobFlags) ([bool](isIndexing)) $extraIndexing $indexerUnchecked)
}

function getCloseState {
    # 閉じる状態の写し。値は途中で変わり得る（確認のモーダルの間に仕事の終わりが来る）ので、要るたびに呼ぶ
    return $script:appFlags.Close.Clone()
}

function setCloseState {
    # 閉じる状態をまとめて書く（@{ Ready = $true } など）。知らない鍵は投げる（書き間違いを黙って通さない）
    param (
        [hashtable]$changes
    )

    $close = $script:appFlags.Close
    foreach ($key in @($changes.Keys)) {
        if (-not $close.ContainsKey($key)) {
            throw "閉じる状態の名前が不明です: $key"
        }
    }
    foreach ($key in @($changes.Keys)) {
        $close[$key] = $changes[$key]
    }
}

function testWindowClosing {
    # 閉じる途中か（インデックス作成が止まるのを待っている・待ち終えて閉じる）
    $close = $script:appFlags.Close
    return [bool]$close.Waiting -or [bool]$close.Ready
}

function holdCloseForJob {
    # Closing が、仕事の終わりまで閉じるのを待つと決めたとき（getIndexJobCloseAction の "wait"・"waitMove"）。kind は indexStore・workspaceMove
    param (
        [string]$kind
    )

    switch ($kind) {
        "indexStore" { setCloseState @{ AskedDuringIndexJob = $true; AfterIndexJob = $true } }
        "workspaceMove" { setCloseState @{ AfterWorkspaceMove = $true } }
        default { throw "閉じるのを待つ仕事の種類が不明です: $kind" }
    }
}

function testCloseHeld {
    # 仕事の終わりを待って閉じるところか（読むだけ。確認中かは見ない。確認中に削除が終わっても、結果のダイアログを確認の上に出さないため）
    param (
        [string]$kind
    )

    switch ($kind) {
        "indexStore" { return [bool]$script:appFlags.Close.AfterIndexJob }
        "workspaceMove" { return [bool]$script:appFlags.Close.AfterWorkspaceMove }
        default { throw "閉じるのを待つ仕事の種類が不明です: $kind" }
    }
}

function takeCloseHold {
    # 仕事が終わったとき。待っていたか（いま閉じてよいか）を返して、待ちを下ろす。下ろし方は判断層の getCloseHoldTake が決める
    param (
        [string]$kind
    )

    $take = getCloseHoldTake $kind (getCloseState)
    setCloseState $take.Changes
    return [bool]$take.Held
}

function requestWindowClose {
    # 窓を閉じる。$window.Close() を書くのはここだけ。
    #   Ready: 先に Ready を立てる（Closing を聞かずに通す）。立てないと、Closing がもう一度ふつうの道を通る
    #   Now: その場で閉じる（closeTimer）。無ければ、画面のスレッドの次の順番で閉じる（同じ周期で動く残りの仕事の結果が、閉じた窓に届かないよう）
    param (
        [switch]$Ready,
        [switch]$Now
    )

    if ($Ready) {
        setCloseState @{ Ready = $true }
    }
    if ($Now) {
        $window.Close()
        return
    }
    $window.Dispatcher.BeginInvoke([action]{ $window.Close() }) | Out-Null
}
