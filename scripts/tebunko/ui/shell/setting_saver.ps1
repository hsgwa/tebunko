# 設定の保存を、画面のスレッドを待たせずに裏のスレッドで行う（画面層・枠の領域。関数だけ）。
# 設定ファイルの読み書きは、ほかの処理の排他・ディスク・ウイルス対策ソフトで待たされることがあり、画面のスレッドで行うとその間は画面が止まる。
# 設計は docs/design/structure/settings-file.md「裏での保存」。

function initSettingSaverState {
    # 頼んだ保存の、名前ごとの最後の番号。裏のスレッドも読むので、同期する表にする
    $script:settingSaveLatest = [hashtable]::Synchronized(@{})
    $script:settingSaveNumber = 0
    # 終わりをまだ受け取っていない保存（名前 → @{ Number; FunctionName; Arguments; Path; FailedText }）。名前ごとに最後の 1 件だけ
    $script:settingSavesPending = @{}
}

function saveSettingLater {
    # 設定の保存を裏のスレッドに頼む。同じ名前の保存を続けて頼んだら、最後の 1 件だけが書く（前の分は、始まるのが後になっても書かない）
    param (
        [string]$slot,            # 保存の名前（書く項目ごとに 1 つ。同じ名前どうしで、最後の 1 件だけが書く）
        [string]$functionName,    # 書く関数（lib.ps1 にあるもの）。設定ファイルの排他の中で呼ばれる
        [object[]]$arguments,     # 書く関数に渡す値。頼んだ後に書き換えないもの
        [string]$path,            # 設定ファイル（排他と、裏の列を選ぶのに使う）
        [string]$failedText       # 保存できなかったときにステータスに出す文
    )

    $script:settingSaveNumber++
    $number = $script:settingSaveNumber
    $script:settingSaveLatest[$slot] = $number
    $pending = $script:settingSavesPending
    $pending[$slot] = @{ Number = $number; FunctionName = $functionName; Arguments = $arguments; Path = $path; FailedText = $failedText }
    $showStatus = ${function:setStatus}   # クロージャからは関数の名前を引けないため、変数に取って呼ぶ
    startJob {
        param ($latest, $saveSlot, $saveNumber, $settingsPath, $functionName, $arguments)
        invokeSettingsLocked -path $settingsPath -action {
            # 排他を取ってから確かめる（待っている間に新しい保存が書かれていれば、古い値で上書きしない）
            if ($latest[$saveSlot] -eq $saveNumber) {
                & $functionName @arguments
            }
        }
    } @($script:settingSaveLatest, $slot, $number, $path, $functionName, $arguments) {
        param ($output, $errorText)
        if (!$pending.ContainsKey($slot) -or $pending[$slot].Number -ne $number) {
            return   # 後の保存に替わったか、completeSettingSaves が書いた
        }
        $pending.Remove($slot)
        if ($errorText) {
            & $showStatus $failedText
        }
    }.GetNewClosure() (getWorkspaceJobQueue @($path))
}

function completeSettingSaves {
    # 頼んだ保存のうち終わりを受け取っていないものを、その場で書き切る。設定ファイルを読む・書き換える仕事と、画面を閉じる前に呼ぶ。
    # 番号を進めるので、裏に残った同じ保存は書かない（後から始まって、書き換えた設定を古い値に戻すことは無い）。
    # 残っていなければ何もしない。書けなくても例外にせず、ステータスに出す（続きの操作・閉じる処理を止めない）
    foreach ($slot in @($script:settingSavesPending.Keys)) {
        $save = $script:settingSavesPending[$slot]
        $script:settingSavesPending.Remove($slot)
        $script:settingSaveNumber++
        $script:settingSaveLatest[$slot] = $script:settingSaveNumber
        $functionName = $save.FunctionName
        $saveArguments = $save.Arguments
        try {
            invokeSettingsLocked -path $save.Path -action { & $functionName @saveArguments }
        } catch {
            reportBackgroundFailure "設定の保存" $_
            setStatus $save.FailedText
        }
    }
}
