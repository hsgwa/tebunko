# 画面の共通部品（状態表示・メッセージ・確認ダイアログ・タイマー・別スレッド）。
# メッセージ（showMessage）・確認（showConfirm）・エラーの知らせ（showErrorDialog）は、同じ窓（dialog_confirm.xaml）で出す。

# メッセージ・確認ダイアログの標題に使うツールの表示名。読み込み口が setShellTitle で 1 回渡す
# （渡さなければ空。shell.ps1 は関数の中で読み込まれるため、$script: を付けて読み込み口の変数と同じスコープに置く）
$script:shellTitle = ""

function setShellTitle {
    param (
        [string]$title
    )

    $script:shellTitle = $title
}

# ステータスの文の出し先。呼ぶ側（ツールの画面の読み込み）が setStatusSink で 1 回渡す（渡すまでは、文は捨てる）
$script:statusSink = $null

function setStatusSink {
    # ステータスの文を出す処理を登録する。受け取った文字列 1 つを画面に出す
    param (
        [scriptblock]$sink
    )

    $script:statusSink = $sink
}

function setStatus {
    param (
        [string]$text
    )

    if ($null -ne $script:statusSink) {
        & $script:statusSink $text
    }
}

function showMessage {
    # お知らせ・警告・誤り・確認のメッセージ。確認（showConfirm）・エラー（showErrorDialog）と同じ自前の画面で出す
    # （枠・題・余白・ボタンの形・種類ごとのアイコンと色は同じ。種類とボタンの決め方は message_view.ps1）。
    #   buttons: OK・OKCancel・YesNo・YesNoCancel ／ icon: Information・Warning・Error・Question・None ／ default: 最初に Enter で押すボタンの戻り値の名前
    # 戻り値は [System.Windows.MessageBoxResult]（OK・Yes・No・Cancel）。OS 標準の MessageBox.Show と同じ
    param (
        [string]$message,
        [string]$buttons = "OK",
        [string]$icon = "Information",
        [string]$default = "None",
        [System.Windows.Window]$owner = $window  # ダイアログを開いているときは、そのダイアログを親にする
    )

    # 自前の画面を出せないとき（別のスレッドから呼ばれた・親の窓が閉じかけている・画面の定義が読めない等）も、知らせること自体は止めない。
    # ここで例外が出ると、元のエラーが別のエラーに化けて分からなくなるため、記録だけ残して OS 標準のメッセージボックスで出す
    try {
        return showMessageDialog $message $buttons $icon $default $owner
    } catch {
        writeErrorLog "メッセージを自前の画面で表示できませんでした" $_ -kind 注意
    }
    if ($null -ne $owner) {
        try {
            return [System.Windows.MessageBox]::Show($owner, $message, $script:shellTitle, $buttons, $icon, $default)
        } catch {
            writeErrorLog "メッセージを親付きで表示できませんでした" $_ -kind 注意
        }
    }
    return [System.Windows.MessageBox]::Show($message, $script:shellTitle, $buttons, $icon, $default)
}

function setDialogLook {
    # メッセージの画面の見出しの左のアイコン。種類（getMessageLook）のアイコンと色にする。アイコンが無い種類は隠す
    param (
        $dialog,
        [hashtable]$look
    )

    $mark = $dialog.FindName("HeadingIcon")
    $host_ = $dialog.FindName("HeadingIconHost")
    if ($look.Icon -eq "") {
        $host_.Visibility = "Collapsed"
        return
    }
    $mark.Data = $dialog.FindResource($look.Icon)
    [System.Windows.Automation.AutomationProperties]::SetName($host_, $look.Label)  # 読み上げの名前（お知らせ・警告・エラー・確認）
    $mark.Stroke = $dialog.FindResource($look.Brush)
    $host_.Visibility = "Visible"
}

function showMessageDialog {
    param (
        [string]$message,
        [string]$buttons,
        [string]$icon,
        [string]$default,
        [System.Windows.Window]$owner
    )

    $dialog = loadWindow "${sharedXamlDir}\dialog_confirm.xaml"
    $dialog.Title = $script:shellTitle
    $dialog.Width = getConfirmWidth "normal"
    if ($null -ne $owner) {
        $dialog.Owner = $owner
    } else {
        $dialog.WindowStartupLocation = "CenterScreen"
    }
    setDialogLook $dialog (getMessageLook $icon)
    $parts = getMessageParts $message
    $dialog.FindName("HeadingText").Text = $parts.Heading
    if ($parts.Hint -ne "") {
        $hint = $dialog.FindName("HintText")
        $hint.Text = $parts.Hint
        $hint.Visibility = "Visible"
    }
    if ($parts.Detail -ne "") {
        $dialog.FindName("DetailText").Text = $parts.Detail
        $dialog.FindName("DetailBox").Visibility = "Visible"
    }
    $panel = $dialog.FindName("ButtonPanel")
    $chosen = @{ Value = getMessageCloseResult $buttons }  # ボタンの Click から書き換えるため、入れ物ごとクロージャに渡す
    # 閉じ込めのハンドラの中からは関数が見えないため、守り（safe）の実体を変数に取って & で呼ぶ
    $safeCall = ${function:safe}
    $onClick = {
        param ($sender, $e)
        & $safeCall {
            $chosen.Value = $sender.Tag
            $dialog.DialogResult = $true
        }
    }.GetNewClosure()
    $focusTarget = $null
    foreach ($spec in (getMessageButtons $buttons $default)) {
        $button = New-Object System.Windows.Controls.Button
        $button.Content = $spec.Text
        $button.Tag = $spec.Result
        $button.IsDefault = $spec.IsDefault
        $button.IsCancel = $spec.IsCancel
        if ($spec.Primary) {
            $button.Style = $dialog.FindResource("Primary")
            $focusTarget = $button
        }
        $button.Add_Click($onClick)
        $panel.Children.Add($button) | Out-Null
    }
    $dialog.Add_ContentRendered({ & $safeCall { if ($null -ne $focusTarget) { $focusTarget.Focus() | Out-Null } } }.GetNewClosure())
    $null = showOwnedDialog $dialog
    return [System.Windows.MessageBoxResult]$chosen.Value
}

# 確認ダイアログに並べる「実行するとこうなります」の 1 行を作る
function factKept { param ([string]$title, [string]$detail = "") [ConfirmFact]@{ Mark = "Kept"; MarkBrush = ${okBrush};   Title = $title; Detail = $detail } }

function factGone { param ([string]$title, [string]$detail = "") [ConfirmFact]@{ Mark = "Gone"; MarkBrush = ${ngBrush};   Title = $title; Detail = $detail } }

function factNext { param ([string]$title, [string]$detail = "") [ConfirmFact]@{ Mark = "Next"; MarkBrush = ${infoBrush}; Title = $title; Detail = $detail } }

function factWarn { param ([string]$title, [string]$detail = "") [ConfirmFact]@{ Mark = "!"; MarkBrush = ${warnBrush}; Title = $title; Detail = $detail } }

# 確認ダイアログの形。呼び出し側が form を指定しなければ、選択肢から決める
#   choice: 選択肢が 2 つ以上（［キャンセル］の右に選択肢のボタンを横に並べる）、danger: 1 つで Danger、normal: それ以外
function getConfirmForm {
    param (
        [object[]]$choices,
        [string]$form = ""
    )

    if ($form -ne "") {
        return $form
    }
    if (@($choices).Count -gt 1) {
        return "choice"
    }
    if (@($choices).Count -eq 1 -and [bool]@($choices)[0].Danger) {
        return "danger"
    }
    return "normal"
}

# 形ごとの窓の幅。選択肢のボタンを並べる choice は広く、ほかは 520
function getConfirmWidth {
    param (
        [string]$form
    )

    switch ($form) {
        "choice" { return 620 }
        default  { return 520 }
    }
}

# 暗幕にする部品（窓いっぱいに掛ける Border）。shared/ はツールの部品の名前を知らないので、起動側が渡す
$script:dialogScrim = $null
$script:dialogDepth = 0  # いま開いているダイアログ（showOwnedDialog）の数

function setDialogScrim {
    param (
        $scrim
    )

    $script:dialogScrim = $scrim
}

function showOwnedDialog {
    # 本体の窓を親にするダイアログを出す。出している間は、本体の上に暗幕を掛ける（閉じる・例外のときも外す）。
    # 戻り値は ShowDialog の戻り値（DialogResult）
    param (
        $dialog
    )

    # ダイアログの上にさらにダイアログ（メッセージなど）を重ねるときは、中のほうが閉じても暗幕は外さない（外側のダイアログがまだ開いている）
    enterDialogScrim
    try {
        return $dialog.ShowDialog()
    } finally {
        leaveDialogScrim
    }
}

function enterDialogScrim {
    # ダイアログを 1 つ開くときに、暗幕を掛ける（開いている数を 1 つ増やす）。showOwnedDialog と showWaitDialog が使う
    $script:dialogDepth++
    if ($null -ne $script:dialogScrim) {
        $script:dialogScrim.Visibility = "Visible"
    }
}

function leaveDialogScrim {
    # ダイアログを 1 つ閉じるときに、数を 1 つ減らす。開いているものが無くなったときだけ暗幕を外す
    $script:dialogDepth--
    if ($null -ne $script:dialogScrim -and $script:dialogDepth -le 0) {
        $script:dialogScrim.Visibility = "Collapsed"
    }
}

function showWaitDialog {
    # 待つ間のダイアログ（進み具合の棒・秒読みつき）を、閉じずに出す。showOwnedDialog と同じく本体の窓を親にして暗幕を掛けるが、
    # ShowDialog でなく Show で出すので、呼び出し側の処理は止まらない。利用者は閉じられず、呼び出し側が closeWaitDialog で閉じる。
    # 戻り値の入れ物を updateWaitDialog・closeWaitDialog に渡す。
    #   buttonText: 押せないボタンの文字。空なら出さない
    #   indeterminate: 件数が分からない（流れる棒）。false なら value（0 から 1）で出す
    param (
        [string]$heading,
        [string]$description = "",
        [string]$countdown = "",
        [string]$buttonText = "",
        [bool]$indeterminate = $true,
        [double]$value = 0,
        [string]$title = "",
        [System.Windows.Window]$owner = $window
    )

    $dialog = loadWindow "${sharedXamlDir}\dialog_wait.xaml"
    if ($title -ne "") {
        $dialog.Title = $title
    }
    $dialog.Owner = $owner
    $handle = @{ Dialog = $dialog; Open = $true }
    foreach ($name in @("HeadingText", "DescriptionText", "WaitBar", "CountdownText", "WaitButton")) {
        $handle[$name] = $dialog.FindName($name)
    }
    $handle.HeadingText.Text = $heading
    $safeCall = ${function:safe}  # 閉じ込めのハンドラの中からは関数が見えないため、実体を変数に取って & で呼ぶ
    $dialog.Add_Closing({
        param ($sender, $e)
        & $safeCall {
            if ($handle.Open) {
                $e.Cancel = $true  # 待つ間は閉じさせない（Alt+F4 でも）
            }
        }
    }.GetNewClosure())
    updateWaitDialog $handle @{ Description = $description; Countdown = $countdown; ButtonText = $buttonText; Indeterminate = $indeterminate; Value = $value }
    enterDialogScrim
    try {
        $dialog.Show()
    } catch {
        $handle.Open = $false
        leaveDialogScrim
        throw
    }
    return $handle
}

function updateWaitDialog {
    # 待つ間のダイアログの中身を書き換える。content に入れたキー（Heading・Description・Countdown・ButtonText・Indeterminate・Value）だけ変える。
    # 説明・秒読み・ボタンは、空の文字にすると隠す
    param (
        $handle,
        [hashtable]$content
    )

    if ($null -eq $handle -or !$handle.Open) {
        return
    }
    if ($content.ContainsKey("Heading")) {
        $handle.HeadingText.Text = [string]$content.Heading
    }
    if ($content.ContainsKey("Description")) {
        $handle.DescriptionText.Text = [string]$content.Description
        $handle.DescriptionText.Visibility = if ([string]$content.Description -ne "") { "Visible" } else { "Collapsed" }
    }
    if ($content.ContainsKey("Countdown")) {
        $handle.CountdownText.Text = [string]$content.Countdown
        $handle.CountdownText.Visibility = if ([string]$content.Countdown -ne "") { "Visible" } else { "Collapsed" }
    }
    if ($content.ContainsKey("ButtonText")) {
        $handle.WaitButton.Content = [string]$content.ButtonText
        $handle.WaitButton.Visibility = if ([string]$content.ButtonText -ne "") { "Visible" } else { "Collapsed" }
    }
    if ($content.ContainsKey("Indeterminate")) {
        $handle.WaitBar.IsIndeterminate = [bool]$content.Indeterminate
    }
    if ($content.ContainsKey("Value")) {
        $handle.WaitBar.Value = [double]$content.Value
    }
}

function closeWaitDialog {
    # 待つ間のダイアログを閉じ、暗幕を外す（開いているものが残っていれば、外側が閉じるまで残す）。
    # 本体の窓を閉じるときは、これを先に呼ぶ（待つ間のダイアログ → 暗幕 → 本体の窓の順）。もう閉じていれば何もしない
    param (
        $handle
    )

    if ($null -eq $handle -or !$handle.Open) {
        return
    }
    $handle.Open = $false
    try {
        $handle.Dialog.Close()
    } finally {
        leaveDialogScrim
    }
}

function showConfirm {
    # 確認ダイアログ。「見出し（何をするか）」「こうなります（何が消えて何が残るか）」「選択肢のボタン」で、
    # 文章を読まなくても押す前に結果が分かるようにする。選んだ Value を返す（キャンセル・閉じるは $null）。
    #   choices: @{ Text = "削除する"; Value = "delete"; Danger = $true; Careful = $true } の配列
    #            ［キャンセル］の右に横に並べる。最後の 1 つが主なボタン（Danger は赤）。ほかは枠だけのボタン
    #            Danger・Careful は、うっかり Enter で進まないようキャンセルを既定にする
    #   facts:   factGone / factKept / factNext で作った行
    #   hint:    読まなくても操作できる補足（別のやり方の案内など。見出しの下に淡く出す）
    #   detail:  詳しい内容（エラーの文面など）。枠の中に、選べる文字で出す
    #   title:   窓の題（OS のタイトルバー）。既定はアプリ名
    #   form:    normal・danger・choice。省略すると選択肢から決める（getConfirmForm）。幅と、danger の赤い印・赤い実行ボタンが変わる
    param (
        [string]$heading,
        [object[]]$choices,
        [object[]]$facts = @(),
        [string]$hint = "",
        [string]$detail = "",
        [string]$cancelText = "キャンセル",
        [string]$title = "",
        [string]$form = "",
        [System.Windows.Window]$owner = $window
    )

    $form = getConfirmForm $choices $form
    $dialog = loadWindow "${sharedXamlDir}\dialog_confirm.xaml"
    $dialog.Title = if ($title -ne "") { $title } else { $script:shellTitle }
    $dialog.Width = getConfirmWidth $form
    $dialog.Owner = $owner
    $ctrl = @{}
    foreach ($name in @("HeadingIcon", "HeadingText", "FactsPanel", "FactsList", "DetailBox", "DetailText", "HintText", "ButtonPanel")) {
        $ctrl[$name] = $dialog.FindName($name)
    }
    $chosen = @{ Value = $null }  # ボタンの Click から書き換えるため、入れ物ごとクロージャに渡す

    $ctrl.HeadingText.Text = $heading
    # 見出しの左のアイコン。取り消せない操作（danger）は誤りと同じ赤い「!」、ほかの確認は「?」（種類は message_view.ps1）
    setDialogLook $dialog (getMessageLook $(if ($form -eq "danger") { "Error" } else { "Question" }))
    if ($facts.Count -gt 0) {
        $ctrl.FactsList.ItemsSource = $facts
        $ctrl.FactsPanel.Visibility = "Visible"
    }
    if ($detail -ne "") {
        $ctrl.DetailText.Text = $detail
        $ctrl.DetailBox.Visibility = "Visible"
    }
    if ($hint -ne "") {
        $ctrl.HintText.Text = $hint
        $ctrl.HintText.Visibility = "Visible"
    }

    $safeCall = ${function:safe}  # 閉じ込めのハンドラの中からは関数が見えないため、実体を変数に取って & で呼ぶ
    $onChoice = {
        param ($sender, $e)
        & $safeCall { $chosen.Value = $sender.Tag; $dialog.DialogResult = $true }
    }.GetNewClosure()
    $focusTarget = $null
    $cautious = $false
    $cancel = New-Object System.Windows.Controls.Button
    $cancel.Content = $cancelText
    $cancel.IsCancel = $true
    $ctrl.ButtonPanel.Children.Add($cancel) | Out-Null  # ［キャンセル］は選択肢のボタンの左
    for ($i = 0; $i -lt @($choices).Count; $i++) {
        $choice = @($choices)[$i]
        $button = New-Object System.Windows.Controls.Button
        $button.Tag = $choice.Value
        $button.Add_Click($onChoice)
        $button.Content = $choice.Text
        $isMain = ($i -eq @($choices).Count - 1)
        if ($isMain) {
            $button.Style = $dialog.FindResource($(if ($choice.Danger) { "Danger.Filled" } else { "Primary" }))
            $cautious = [bool]$choice.Danger -or [bool]$choice.Careful
            $button.IsDefault = !$cautious -and @($choices).Count -eq 1
        }
        $ctrl.ButtonPanel.Children.Add($button) | Out-Null
        if ($null -eq $focusTarget) {
            $focusTarget = $button
        }
    }
    if ($cautious -or @($choices).Count -gt 1) {
        # 消す操作・選択肢が複数の操作は、うっかり Enter で進まないようキャンセルを既定にする
        $cancel.IsDefault = $true
        $focusTarget = $cancel
    }

    $dialog.Add_ContentRendered({ & $safeCall { $focusTarget.Focus() | Out-Null } }.GetNewClosure())
    $null = showOwnedDialog $dialog
    return $chosen.Value
}

function showErrorDialog {
    # エラーの知らせ。見出し・エラーの文面・［内容をコピー］［ログを開く］［閉じる］。
    # logFile を渡さないときは［ログを開く］を出さない（開く先が無いため）
    param (
        [string]$heading,
        [string]$detail,
        [string]$logFile = "",
        [System.Windows.Window]$owner = $window
    )

    $dialog = loadWindow "${sharedXamlDir}\dialog_confirm.xaml"
    $dialog.Title = "エラー"
    $dialog.Width = getConfirmWidth "error"
    if ($null -ne $owner) {
        $dialog.Owner = $owner
    }
    setDialogLook $dialog (getMessageLook "Error")
    $dialog.FindName("HeadingText").Text = $heading
    $dialog.FindName("DetailText").Text = $detail
    $dialog.FindName("DetailBox").Visibility = "Visible"
    $panel = $dialog.FindName("ButtonPanel")

    $copy = New-Object System.Windows.Controls.Button
    $copy.Content = "内容をコピー"
    $copy.Add_Click({
        try {
            [System.Windows.Clipboard]::SetText($detail)
        } catch {
            # クリップボードを他が使っているときは、あきらめる（もう一度押せる）
        }
    }.GetNewClosure())
    $panel.Children.Add($copy) | Out-Null
    if ($logFile -ne "") {
        $open = New-Object System.Windows.Controls.Button
        $open.Content = "ログを開く"
        # 閉じ込めのハンドラの中からは関数が見えないため、守り（safe）の実体を変数に取って & で呼ぶ。
        # 閉じ込めの中は $ErrorActionPreference が Continue のままなので、命令の失敗を守りで受けるよう -ErrorAction Stop を付ける
        $safeCall = ${function:safe}
        $open.Add_Click({
            & $safeCall {
                if (Test-Path -LiteralPath $logFile) {
                    Start-Process -FilePath "$env:SystemRoot\System32\notepad.exe" -ArgumentList "`"$logFile`"" -ErrorAction Stop
                }
            }
        }.GetNewClosure())
        $panel.Children.Add($open) | Out-Null
    }
    $close = New-Object System.Windows.Controls.Button
    $close.Content = "閉じる"
    $close.Style = $dialog.FindResource("Primary")
    $close.IsDefault = $true
    $close.IsCancel = $true
    $panel.Children.Add($close) | Out-Null
    $null = showOwnedDialog $dialog
}

# 予期しない例外を繰り返し知らせないための、同じ例外の見分け（型・メッセージ・発生場所）と抑え方の状態。
# reportUnexpectedError を -quiet で呼ぶ所（safeQuiet・registerUnhandledErrorHandler）だけが使う
$script:repeatedErrorTable = [ordered]@{}
${maxRepeatedErrorKeys} = 100  # メッセージにパスなどが入ると際限なく増えるため、古いものから消す
# 予期しないエラーのダイアログを出している間 $true（どの道から来た失敗でも、重ねて出さない）
$script:unexpectedDialogShowing = $false
# 時刻の取得はここから行う（テストで差し替えて、60 秒の判定を進められるようにする）
$script:reportUnexpectedErrorNow = { Get-Date }

function reportUnexpectedError {
    # 予期しない例外を記録・ステータス・ダイアログで知らせる。
    # ダイアログは 1 つだけ出す。出している間に来た別の失敗は、記録とステータスだけにする（タイマーやイベントは、ダイアログの間も動く）。
    # ステータス・ダイアログを出せなかったときは、そのことを記録して終わる（例外を外へ出さない。Tick の外へ出ると、そのタイマーが止まる）。
    # -quiet は、繰り返し起きる所のための抑え。同じ例外（型・メッセージ・発生場所が同じ）について、
    #   ダイアログ：画面を開いている間に 1 回だけ出す
    #   記録とステータス：60 秒に 1 回まで。飛ばした間の回数を、次に記録するときに添える
    param (
        [string]$context,
        [System.Management.Automation.ErrorRecord]$record,
        [switch]$quiet
    )

    $message = $record.Exception.Message
    $logContext = $context
    $repeated = $false
    $entry = $null

    if ($quiet) {
        $entry = getRepeatedErrorEntry $record
        $skipped = enterRepeatedErrorLog $entry
        if ($skipped -lt 0) {
            $repeated = $true
        } else {
            $logContext = getRepeatedErrorContext $context $skipped
        }
    }

    if (!$repeated) {
        writeErrorLog $logContext $record
        try {
            setStatus "エラーが発生しました：$message"
        } catch {
            writeErrorLog "エラーをステータスに出せませんでした" $_
        }
    }
    if ($script:unexpectedDialogShowing -or ($null -ne $entry -and $entry.DialogShown)) {
        return
    }
    if ($null -ne $entry) {
        $entry.DialogShown = $true
    }
    $script:unexpectedDialogShowing = $true
    try {
        showErrorDialog "予期しないエラーが起きました。" "$($record.Exception.GetType().FullName): $message" (getGuiErrorLogFile)
    } catch {
        writeErrorLog "エラーのダイアログを出せませんでした" $_
    } finally {
        $script:unexpectedDialogShowing = $false
    }
}

function getRepeatedErrorEntry {
    # 同じ例外（型・メッセージ・発生場所が同じ）の抑え方の状態を返す。初めての例外なら作る。
    # table は抑え方の状態の表（既定は画面側の -quiet の表。裏の仕事の失敗は別の表を渡す）
    param (
        [System.Management.Automation.ErrorRecord]$record,
        [System.Collections.Specialized.OrderedDictionary]$table = $script:repeatedErrorTable
    )

    $key = "$($record.Exception.GetType().FullName)|$($record.Exception.Message)|$($record.InvocationInfo.PositionMessage)"
    if (!$table.Contains($key)) {
        if ($table.Count -ge ${maxRepeatedErrorKeys}) {
            $table.Remove(@($table.Keys)[0])
        }
        $table[$key] = @{ DialogShown = $false; LastLogged = $null; Skipped = 0 }
    }
    return $table[$key]
}

function enterRepeatedErrorLog {
    # 同じ例外の記録を 60 秒に 1 回までにする（entry は getRepeatedErrorEntry の状態）。
    # 記録するなら、前の記録の後に飛ばした回数（0 以上）を返す。60 秒たっていなければ飛ばした回数を数え、-1 を返す
    param (
        [hashtable]$entry
    )

    $now = & $script:reportUnexpectedErrorNow
    if ($null -ne $entry.LastLogged -and ($now - $entry.LastLogged).TotalSeconds -lt 60) {
        $entry.Skipped++
        return -1
    }
    $skipped = [int]$entry.Skipped
    $entry.LastLogged = $now
    $entry.Skipped = 0
    return $skipped
}

function getRepeatedErrorContext {
    # 記録の文脈に、前の記録の後に飛ばした回数を添える（飛ばしていなければそのまま）
    param (
        [string]$context,
        [int]$skipped
    )

    if ($skipped -gt 0) {
        return "${context}（前の記録の後に同じ例外が${skipped}回起きました）"
    }
    return $context
}

# 裏の仕事の失敗の抑え方の状態（画面側の -quiet の表とは分けて持つ。裏の記録が、画面側の同じ例外の記録を抑えないため）
$script:repeatedBackgroundFailureTable = [ordered]@{}

function reportBackgroundFailure {
    # 裏の仕事（BackgroundQueue の仕事・検索の司令のスレッド）の失敗を、型・場所・スタックつきで記録にだけ残す（種類は [裏の仕事]）。
    # ステータスもダイアログも出さない（利用者への知らせは、その仕事の終わりの処理が持つ）。同じ例外は 60 秒に 1 回まで。
    # source は記録の文脈（頼んだ所の「ファイル名:行」・検索の司令など）
    param (
        [string]$source,
        [System.Management.Automation.ErrorRecord]$record
    )

    if ($null -eq $record) {
        return
    }
    $skipped = enterRepeatedErrorLog (getRepeatedErrorEntry $record $script:repeatedBackgroundFailureTable)
    if ($skipped -lt 0) {
        return
    }
    writeErrorLog (getRepeatedErrorContext $source $skipped) $record -kind 裏の仕事
}

function registerUnhandledErrorHandler {
    # 画面のスレッドの Dispatcher で捕まえていない例外を受け、画面を落とさず reportUnexpectedError で知らせる。
    # 登録した処理（デリゲート）を返す（テストで Remove_UnhandledException するため）
    param (
        [System.Windows.Threading.Dispatcher]$dispatcher
    )

    $handler = {
        param ($sender, $e)
        $e.Handled = $true
        try {
            $exception = $e.Exception
            # WPF がハンドラーを Delegate.DynamicInvoke で呼ぶ経路では、これに包まれて届く
            while ($exception -is [System.Reflection.TargetInvocationException] -and $exception.InnerException) {
                $exception = $exception.InnerException
            }
            if ($exception -is [System.Management.Automation.IContainsErrorRecord]) {
                # PowerShell のスクリプトブロックが投げた例外は、元の ErrorRecord をそのまま使う
                $record = $exception.ErrorRecord
                if ($record.Exception -is [System.Management.Automation.ParentContainsErrorRecordException]) {
                    # 例外が持つ ErrorRecord は、中の例外が代わりの型になっていることがある。元の例外に入れ直し、
                    # 同じ失敗を safe・safeQuiet が受けたときと、記録の型と見分けの鍵をそろえる
                    $record = New-Object System.Management.Automation.ErrorRecord($record, $exception)
                }
            } else {
                # WPF が投げた .NET の例外には ErrorRecord が無いため、記録に残せるよう作る
                $record = New-Object System.Management.Automation.ErrorRecord(
                    $exception, $exception.GetType().FullName, ([System.Management.Automation.ErrorCategory]::NotSpecified), $null)
            }
            reportUnexpectedError "画面の操作中" $record -quiet
        } catch {
            # 知らせる処理そのものが失敗しても、画面は落とさない
        }
    }
    $dispatcher.Add_UnhandledException($handler)
    return $handler
}

function safe {
    # イベント処理で例外が起きても画面を落とさず、内容を表示する。利用者が押して始まる操作に使う（起きるたびに知らせる）
    param (
        [scriptblock]$block
    )

    try {
        & $block
    } catch {
        reportUnexpectedError "画面の操作中" $_
    }
}

function safeQuiet {
    # 止めるまで来続けるタイマーの Tick の守り。同じ例外は 1 回だけ知らせる（reportUnexpectedError の -quiet）。
    # 利用者の操作の続き（1 回で止まる待ちのタイマー・裏の仕事の onDone）には使わない。2 回目の操作の失敗が黙るため
    param (
        [scriptblock]$block
    )

    try {
        & $block
    } catch {
        reportUnexpectedError "画面の操作中" $_ -quiet
    }
}

function newTimer {
    param (
        [int]$milliseconds,
        [scriptblock]$onTick
    )

    # 画面のタイマーは、ここだけで作る（tests/meta/timers.Tests.ps1）。優先度や調べの手（止まりの見張りなど）を 1 か所で入れられるように
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromMilliseconds($milliseconds)
    $timer.Add_Tick($onTick)
    return $timer
}

# ---- 画面のタイマーの見張り（心拍） ----
#
# 確かめたこと（docs/design/gui/responsiveness.md「タイマーが止まったときの見張り」）:
#   ・CI の S13 D（検索中に UI オートメーションの問い合わせを出す）で、画面の DispatcherTimer が全部止まり、そのまま戻らないことがある
#     （main で 15 回中 4 回、#337 の直しを入れて 15 回中 6 回）。
#   ・確かめの仕事を 1 秒ごとに積むだけ（心拍のタイマーを始め直さない形）では、止まった 1 回は 120 秒戻らなかった（積んだ仕事は毎秒動いていた）。
#   ・確かめの仕事が心拍のタイマーを止めて始め直す今の形では、15 回の 3 組で止まりは 0 回。
# 推定: WPF は同じ Dispatcher の DispatcherTimer を 1 つの Win32 のタイマーで動かし、その張り方が狂うと全部が止まる。
#   どれか 1 つのタイマーを始め直すと、いちばん早い期限が変わって Win32 のタイマーが張り直される。
#   （手元で Win32 のタイマーを消す実験では、逆に仕事を 1 つ積むだけで戻り、始め直しでは戻らなかった。CI の止まりはこれと形が違う）
# そこで心拍のタイマーを 1 つ置き、最後に Tick した時刻を控える。画面の外のスレッド（タイマーの見張り）が 1 秒ごとに、
# 画面のスレッドへ確かめの仕事を積む（Dispatcher.BeginInvoke。前の仕事が終わるまで次を積まない）。確かめの仕事は時刻を比べ、
# limit ミリ秒来ていなければ心拍のタイマーを止めて始め直し、onLost に記録の 1 行を渡す（上限あり。testTimerLogAllowed）。
# 確かめの仕事そのものが遅れたとき（画面のスレッドが別の仕事で塞がっていた）は、止まったのではないと見なす（getTimerHeartbeatAction）。
# Dispatcher.Hooks.DispatcherInactive で確かめる形は、UI オートメーションの問い合わせ 1 つごとに呼ばれて画面を遅くしたため使わない$script:timerHeartbeat = $null

function startTimerHeartbeat {
    param (
        [System.Windows.Threading.Dispatcher]$dispatcher,
        # 止まりに気づいたときに呼ぶ（引数は記録の 1 行。getTimerLostLogText）。GetNewClosure したブロックから呼ぶので、関数の実体か閉じ込めたブロックを渡す
        [scriptblock]$onLost = $null,
        [int]$intervalMilliseconds = 1000,
        [int]$limitMilliseconds = 3000
    )

    # 時刻は Stopwatch のミリ秒（時計の時刻を合わせ直しても狂わない）
    $state = @{ Clock = [System.Diagnostics.Stopwatch]::StartNew(); LastTick = 0L; LastCheck = -1L; Gaps = (New-Object System.Collections.Generic.List[long])
        Lost = 0; Logged = 0; LastLog = -1L; Timer = $null; Stop = (New-Object System.Threading.ManualResetEvent($false)); Shell = $null; Async = $null }
    # GetNewClosure したブロックの中では関数を名前で探せないため、実体を変数に入れて & で呼ぶ
    $safeQuietCall = ${function:safeQuiet}
    $state.Timer = newTimer $intervalMilliseconds { & $safeQuietCall { $state.LastTick = $state.Clock.ElapsedMilliseconds } }.GetNewClosure()
    $decide = ${function:getTimerHeartbeatAction}
    $allowLog = ${function:testTimerLogAllowed}
    $getText = ${function:getTimerLostLogText}
    $interval = $intervalMilliseconds
    $limit = $limitMilliseconds
    $notify = $onLost
    # 確かめの仕事。画面のランスペースで作り、外のスレッドは積むだけ（実行は画面のスレッド）
    $check = [System.Action]{
        $now = $state.Clock.ElapsedMilliseconds
        $action = & $decide $state.LastTick $state.LastCheck $now $interval $limit
        if ($state.LastCheck -ge 0) {
            $state.Gaps.Add($now - $state.LastCheck)
            if ($state.Gaps.Count -gt 2) { $state.Gaps.RemoveAt(0) }
        }
        $state.LastCheck = $now
        if ($action -eq "Blocked") {
            # 画面のスレッドが塞がっていて遅れただけ。心拍の待ちを今から数え直す
            $state.LastTick = $now
            return
        }
        if ($action -ne "Lost") { return }
        $line = & $getText $state.LastTick $now ([DateTime]::Now) $state.Gaps.ToArray()
        # 続けて数えないよう、気づいた時刻を最後の心拍とみなす
        $state.LastTick = $now
        $state.Lost++
        $state.Timer.Stop()
        $state.Timer.Start()
        if ($null -ne $notify -and (& $allowLog $state.Logged $state.LastLog $now)) {
            $state.Logged++
            $state.LastLog = $now
            try { & $notify $line } catch { Write-Verbose "止まりの記録を書けませんでした" }
        }
    }.GetNewClosure()
    $runspace = [runspacefactory]::CreateRunspace([System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault2())
    $runspace.Open()
    $state.Shell = [powershell]::Create()
    $state.Shell.Runspace = $runspace
    [void]$state.Shell.AddScript({
            param ($dispatcher, $check, $stop, $interval)
            $pending = $null
            while (-not $stop.WaitOne($interval)) {
                if ($null -eq $pending -or "$($pending.Status)" -eq "Completed" -or "$($pending.Status)" -eq "Aborted") {
                    $pending = $dispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Normal, $check)
                }
            }
        }).AddArgument($dispatcher).AddArgument($check).AddArgument($state.Stop).AddArgument($intervalMilliseconds)
    $state.Timer.Start()
    $state.Async = $state.Shell.BeginInvoke()
    $script:timerHeartbeat = $state
}

function stopTimerHeartbeat {
    # 窓を閉じた後に、見張りのスレッドと心拍のタイマーを止める。スレッドは止めの合図ですぐ抜けるので、待つのは 2 秒まで
    $state = $script:timerHeartbeat
    if ($null -eq $state) {
        return
    }
    $script:timerHeartbeat = $null
    $state.Timer.Stop()
    [void]$state.Stop.Set()
    if ($state.Async.AsyncWaitHandle.WaitOne(2000)) {
        $runspace = $state.Shell.Runspace
        $state.Shell.Dispose()
        $runspace.Dispose()
        $state.Stop.Dispose()
    }
}

# ---- 別スレッドの処理（インデックスの件数など） ----

# 仕事を受けるスレッド（BackgroundQueue）は、読み込み口が setBackgroundQueue で渡す。
# 仕事のスクリプトでは、そのツールの関数をそのまま使える（スレッドを始めたときに 1 回だけ読み込む）
$script:backgroundQueue = $null

function setBackgroundQueue {
    # 既定の仕事の列を登録する（読み込み口が起動時に 1 回呼ぶ）
    param ($queue)
    $script:backgroundQueue = $queue
}

# ネットワークのパスだけを調べる専用の列。届かない共有で止まっても、プレビュー・状態の読み直し（$script:backgroundQueue）が
# 待たされないようにする。初めて使うときにだけ作る（ネットワークのパスが無い利用者には、スレッドも関数の読み込みも増えない）。
# 列を作る式（BackgroundQueue の生成）はツール側が持ち、setNetworkQueueFactory で渡す
# （shared/ がツール側の変数に直接頼らないようにするため）。
$script:networkQueue = $null
$script:networkQueueFactory = $null

function setNetworkQueueFactory {
    # ネットワークを調べる列を作る式を登録する（読み込み口が起動時に 1 回呼ぶ）
    param ([scriptblock]$factory)
    $script:networkQueueFactory = $factory
}

function ensureNetworkQueue {
    # ネットワークを調べる列を、初めて使うときだけ作って返す。両方のスレッドを空の仕事で温める
    # （1 回目の［開く］が冷えたスレッドに当たって関数の読み込みを待たないようにする）
    if ($null -ne $script:networkQueue) {
        return $script:networkQueue
    }
    if ($null -eq $script:networkQueueFactory) {
        throw "ensureNetworkQueue: setNetworkQueueFactory が呼ばれていない"
    }
    $script:networkQueue = & $script:networkQueueFactory
    # 温める回数は、作った列自身のスレッドの数から取る（ツール側のスレッド数の変数に頼らない。
    # 無いと 0 回になって黙って温めないままになるため）
    for ($i = 0; $i -lt $script:networkQueue.Pool.Size; $i++) {
        $script:networkQueue.Post('$null', @(), $null)
    }
    $script:jobTimer.Start()
    return $script:networkQueue
}

function startJob {
    # scriptBlock を別スレッドで実行し、終わったら画面のスレッドで onDone { param($output, $errorText) } を呼ぶ。
    #   queue: "default"（既定。今までの列）・"network"（届かない共有を調べる専用の列。無ければここで作る）
    #   expectedFailure: 失敗は想定内（届かない場所など、失敗を throw で返して onDone が知らせる仕事）。失敗を記録に残さない
    # 仕事の失敗（例外・止めない誤り）は、onDone の前に、型・場所・スタックつきで記録に残す（pollBackgroundQueue）。
    # 記録の文脈は、scriptBlock を書いた所（ファイル名:行）
    param (
        [scriptblock]$scriptBlock,
        [object[]]$arguments,
        [scriptblock]$onDone,
        [string]$queue = "default",
        [switch]$expectedFailure
    )

    $source = if ($scriptBlock.File) { "$(Split-Path -Leaf $scriptBlock.File):$($scriptBlock.StartPosition.StartLine)" } else { "" }
    $target = if ($queue -eq "network") { ensureNetworkQueue } else { $script:backgroundQueue }
    $target.Post($scriptBlock.ToString(), $arguments, $onDone, [bool]$expectedFailure, $source)
    $script:jobTimer.Start()
}

# 終わった仕事を受け取る間隔。プレビューの読み込みも通るため短くする（両方の列に仕事が無ければ止める）
function pollBackgroundQueue {
    # 終わった仕事の onDone を呼び、まだ終わっていない仕事の数を返す（タイマーの Tick から呼ぶ）。
    # onDone は、利用者が始めた操作の続き。失敗は 1 件ずつ、起きるたびに知らせる（Tick の守りの safeQuiet に落とすと、2 回目から黙る）。
    # 仕事そのものの失敗は、onDone の前に記録にだけ残す（reportBackgroundFailure。文脈は頼んだ所。分からなければ「裏の仕事」）
    param ($queue)

    return $queue.Poll(
        { param ($record) reportUnexpectedError "画面の操作中" $record },
        { param ($record, $source) reportBackgroundFailure $(if ($source) { $source } else { "裏の仕事" }) $record })
}

$script:jobTimer = newTimer 50 {
    safeQuiet {
        $pending = pollBackgroundQueue $script:backgroundQueue
        if ($null -ne $script:networkQueue) {
            $pending += pollBackgroundQueue $script:networkQueue
        }
        if ($pending -eq 0) {
            $script:jobTimer.Stop()
        }
    }
}

# ---- 画面のスレッドの分割（件数ぶん回す処理） ----

# 件数に比例する仕事を画面のスレッドで一気に回すと、終わるまで画面が固まる。startUiWork に渡すと、
# 1 回に予算（時間）ぶんだけ回し、残りは次のタイマーに回す（pumpSearch と同じ考え）。仕事は名前ごとに 1 つ。
$script:uiWorks = @{}

function getUiWorkMilliseconds {
    # 予算を測る時計（ミリ秒）。テストはこの関数を差し替えて、「n 件で予算切れ」を作る
    return ([System.Diagnostics.Stopwatch]::GetTimestamp() * 1000.0 / [System.Diagnostics.Stopwatch]::Frequency)
}

function stopUiWork {
    # 名前の仕事を捨てる（OnDone・OnStop は呼ばない。控えた呼び出しも捨てる）
    param ([string]$Name)

    if (!$script:uiWorks.ContainsKey($Name)) {
        return
    }
    $work = $script:uiWorks[$Name]
    $script:uiWorks.Remove($Name)
    if ($null -ne $work.Timer) {
        $work.Timer.Stop()
    }
}

function stopAllUiWork {
    foreach ($name in @($script:uiWorks.Keys)) {
        stopUiWork $name
    }
}

function testUiWorkRunning {
    param ([string]$Name)
    return $script:uiWorks.ContainsKey($Name)
}

function failUiWork {
    # OnBegin・OnItem・OnDone が例外を投げた。知らせて、仕事を止め（タイマーも控えも残さない）、OnStop を呼ぶ
    param ($Work, $ErrorRecord)

    if ($script:uiWorks.ContainsKey($Work.Name) -and [object]::ReferenceEquals($script:uiWorks[$Work.Name], $Work)) {
        stopUiWork $Work.Name
    }
    try {
        reportUnexpectedError "画面の反映中" $ErrorRecord
    } catch { Write-Debug "$_" }
    if ($null -ne $Work.OnStop) {
        try {
            & $Work.OnStop $Work.State
        } catch {
            try { reportUnexpectedError "画面の反映中" $_ } catch { Write-Debug "$_" }
        }
    }
}

function stepUiWork {
    # 名前の仕事を予算ぶん回す。全件を回し終えたら、OnDone を呼び、控えがあればそれを回し始める。unlimited は残りを全部回す
    param ([string]$Name, [switch]$Unlimited)

    if (!$script:uiWorks.ContainsKey($Name)) {
        return
    }
    $work = $script:uiWorks[$Name]
    $started = getUiWorkMilliseconds
    try {
        while ($work.Index -lt $work.Items.Count) {
            $item = $work.Items[$work.Index]
            $work.Index++   # 先に進める（例外のあとに同じ項目をやり直さない）
            & $work.OnItem $item $work.State
            # OnItem の中で捨てられた（stopUiWork・Restart）ら、捨てた仕事の項目をこれ以上回さない
            if (!$script:uiWorks.ContainsKey($Name) -or ![object]::ReferenceEquals($script:uiWorks[$Name], $work)) {
                return
            }
            if (!$Unlimited -and ((getUiWorkMilliseconds) - $started) -ge $work.Budget) {
                break
            }
        }
    } catch {
        failUiWork $work $_
        return
    }
    if ($work.Index -lt $work.Items.Count) {
        return
    }
    # 終わった。OnDone の中で同じ名前の仕事を始められるよう、先に外す
    stopUiWork $Name
    try {
        & $work.OnDone $work.State
    } catch {
        failUiWork $work $_
        return
    }
    if ($null -ne $work.Pending) {
        $next = $work.Pending
        startUiWork @next
    }
}

function startUiWork {
    # items の 1 件ずつに onItem { param($item, $state) } を、画面のスレッドで予算（ミリ秒）ぶんずつ回し、
    # 全部回したら onDone { param($state) } を呼ぶ。件数が少なければ、呼んだその場で終わる。
    #   state: onBegin・onItem・onDone・onStop に渡す値（ハッシュテーブル。呼び元の値はここで渡す）
    #   onBegin { param($state) }: 1 回分を回し始める直前に 1 回だけ呼ぶ
    #   onStop { param($state) }: 例外で止まったときに呼ぶ（stopUiWork で捨てたときは呼ばない）
    #   whenBusy: 同じ名前の仕事が回っている間に呼ばれたとき。Restart = 前の分を捨てて最初から。
    #             Requeue = 今の分を回し切り、呼ばれた分は最後の 1 つだけ控えて、そのあと 1 回だけ回す
    param (
        [Parameter(Mandatory)][string]$Name,
        [object[]]$Items = @(),
        [Parameter(Mandatory)][scriptblock]$OnItem,
        [scriptblock]$OnDone = {},
        $State = $null,
        [scriptblock]$OnBegin = $null,
        [scriptblock]$OnStop = $null,
        [ValidateSet("Restart", "Requeue")][string]$WhenBusy = "Restart",
        [int]$BudgetMilliseconds = 60,
        [int]$IntervalMilliseconds = 100
    )

    if ($null -eq $State) {
        $State = @{}
    }
    if ($null -eq $Items) {
        $Items = @()
    }
    if ($script:uiWorks.ContainsKey($Name)) {
        if ($WhenBusy -eq "Requeue") {
            $script:uiWorks[$Name].Pending = @{
                Name = $Name; Items = $Items; OnItem = $OnItem; OnDone = $OnDone; State = $State; OnBegin = $OnBegin
                OnStop = $OnStop; WhenBusy = $WhenBusy; BudgetMilliseconds = $BudgetMilliseconds; IntervalMilliseconds = $IntervalMilliseconds
            }
            return
        }
        stopUiWork $Name
    }

    # 呼び元があとで一覧を変えても回す中身が変わらないよう、写し取る
    $copy = [object[]]@($Items).Clone()
    $work = @{
        Name = $Name; Items = $copy; Index = 0; OnItem = $OnItem; OnDone = $OnDone; OnStop = $OnStop; State = $State
        Budget = $BudgetMilliseconds; Timer = $null; Pending = $null
    }
    $script:uiWorks[$Name] = $work
    if ($null -ne $OnBegin) {
        try {
            & $OnBegin $State
        } catch {
            failUiWork $work $_
            return
        }
    }
    stepUiWork $Name
    if ($script:uiWorks.ContainsKey($Name) -and [object]::ReferenceEquals($script:uiWorks[$Name], $work)) {
        $timer = newTimer $IntervalMilliseconds {
            param ($sender, $e)
            # stepUiWork は OnItem・OnDone の失敗を自分で受ける。その外の失敗でも、タイマーを止めない
            safeQuiet { stepUiWork ([string]$sender.Tag) }
        }
        $timer.Tag = $Name
        $work.Timer = $timer
        $timer.Start()
    }
}

function completeUiWork {
    # 名前の仕事の残りと控えを、その場で全部回して OnDone まで呼ぶ（テストと、結果をすぐ読みたいとき）
    param ([string]$Name)

    while ($script:uiWorks.ContainsKey($Name)) {
        stepUiWork $Name -Unlimited
    }
}
