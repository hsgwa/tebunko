# gram 索引を作る裏の仕事（ui/gram_build.ps1）を、いつ始めるかの判断（判断層。画面にもファイルにも触らない）。
# 頼む時機（reason）: "open"（画面を開いた・ワークスペースを切り替えた）・"import"（zip で取り込んだ直後）・
# "indexing"（インデックス作成が回の終わりの gram 索引の段まで進まずに終わった。始める前に止めた裏の仕事の分）・
# "stale"（検索で、目録が無いインデックスを照合した）。

# 目録が無いと分かって作った後、同じ知らせで作り直すまで空ける秒数（作れないインデックスがあるとき、検索のたびに作り直さないため）
${gramBuildStaleCooldownSeconds} = 60

function getGramBuildAction {
    # 裏の仕事をどうするかを返す: "start"（今始める）・"queue"（今の仕事が終わったら、もう 1 回始める）・"skip"（始めない）。
    #   reason      : 上の 4 つ
    #   onNetwork   : ワークスペースがネットワークの場所か（getWorkspaceJobQueue と同じ判定）。ネットワークでは作らない
    #                 （本文インデックス全部をネットワーク越しに読むことになり、届かない共有では OS の呼び出しが戻らず止められない。
    #                 インデックス作成の回の終わりには、今までどおり作る）
    #   indexing    : インデックス作成が動いている・始めるところか（回の終わりにインデクサが作るので、裏では作らない）
    #   moving      : ワークスペースを移している途中か
    #   running     : 裏の仕事が動いているか
    #   sinceFinish : 前の裏の仕事が終わってからの秒数（まだ 1 回も終えていなければ $null）
    param (
        [string]$reason,
        [bool]$onNetwork,
        [bool]$indexing,
        [bool]$moving,
        [bool]$running,
        $sinceFinish = $null
    )

    if ($onNetwork -or $indexing -or $moving) {
        return "skip"
    }
    if ($reason -eq "stale") {
        # 検索で分かった古さは、動いている仕事が片付ける。終えた直後なら、作れなかったものとして待つ
        if ($running -or ($null -ne $sinceFinish -and [double]$sinceFinish -lt ${gramBuildStaleCooldownSeconds})) {
            return "skip"
        }
        return "start"
    }
    if ($running) {
        # 開いた・取り込んだ・インデックス作成の後の分は、今の仕事が始めた後に変わったかもしれないので、終わったらもう 1 回合わせる
        return "queue"
    }
    return "start"
}

function testGramBuildMissingOnly {
    # 頼んだ時機（reason）で、目録が無い・読めないインデックスだけを作るか（invokeGramBuild の missingOnly）。
    # 開いた・検索で分かったときは、目録を読むだけで済ませる（画面を開くたびに本文インデックスのファイルを全部数え直さない）。
    # 取り込んだ・インデックス作成が途中で終わったときは、目録があっても中身が古いので、全部を今の状態に合わせる
    param (
        [string]$reason
    )

    return ($reason -eq "open" -or $reason -eq "stale")
}

function selectGramBuildPending {
    # 動いている間に続けて頼まれたとき、終わった後に始める 1 回の時機を選ぶ（pending は前に控えた時機。無ければ $null）。
    # 全部を合わせる時機（testGramBuildMissingOnly が偽）を、目録だけを見る時機より優先する
    param (
        $pending,
        [string]$reason
    )

    if ($null -eq $pending -or ((testGramBuildMissingOnly ([string]$pending)) -and !(testGramBuildMissingOnly $reason))) {
        return $reason
    }
    return [string]$pending
}

function getGramBuildErrorLines {
    # 裏の仕事の結果（invokeGramBuild の戻り値）と例外の文面から、画面エラーの記録に残す行を返す（残すものが無ければ空の配列）。
    # 例外で終わったときは残さない（裏の仕事の列が、型・場所・スタックつきで記録に残すため）
    param (
        $result,
        [string]$errorText
    )

    if ($errorText) {
        return , @()
    }
    $lines = New-Object System.Collections.Generic.List[string]
    if ($null -ne $result) {
        foreach ($failed in @($result.Failed)) {
            if ($null -ne $failed) {
                $lines.Add("gram 索引を作れませんでした（$($failed.Name)。次の機会に作り直します）: $($failed.Reason)")
            }
        }
        # C# の部品で作れず、PowerShell の道で作ったインデックス
        foreach ($failed in @($result.NativeFailed)) {
            if ($null -ne $failed) {
                $lines.Add((getGramNativeFailedText $failed.Name $failed.Reason))
            }
        }
    }
    return , $lines.ToArray()
}
