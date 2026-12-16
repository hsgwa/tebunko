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
