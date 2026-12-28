# 画面のスモークテストの共通の関数（tests\gui\*.Tests.ps1 の BeforeAll が読み込む）。
#
# 本物の画面（scripts\tebunko\gui.ps1）を別のプロセスで起動し、UI オートメーションで操作する。
#   ・ツールは scripts\ を $TestDrive に写して起動し、設定ファイル・ワークスペースも写した先に置く（利用者の環境に触らない）
#   ・部品は AutomationId（= x:Name）で探す。名前の無い部品（確認ダイアログの選択肢・メッセージボックスのボタン）は表示の文字（Name）で探す
#   ・操作はパターン（Invoke・Value・SelectionItem・Toggle・Window）で行い、マウス・キーボードの合成は使わない
#   ・待ちは 100ms ごとに条件を調べる。上限を超えるか、予定していないエラーの窓が出たら、すぐ失敗にする
#   ・失敗したら、画面の画像とログを work\test\gui\<場面>\ に残す（CI は成果物に上げる）
# 詳細は docs\design\testing\gui-smoke.md「画面のスモークテスト」。

. "$PSScriptRoot\..\helpers\process.ps1"
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing, System.Windows.Forms

# 既定のワークスペースを求める・前後を比べる関数（tools\run_isolated.ps1・tests\run.ps1 と同じもの）
. "$PSScriptRoot\..\..\tools\isolation\isolation_common.ps1"

# ---- 待ちの上限（秒） ----
${guiStartTimeout}  = 90    # 起動して本体の窓が出るまで
${guiIndexTimeout}  = 120   # インデックスの取り込みが終わるまで
${guiDefaultTimeout} = 30   # ほかの待ち

# 予定していない窓（本体が出す異常の窓）の文言。同じプロセスにこれらが出たら、待たずにその文言で失敗にする
${guiErrorPatterns} = @("予期しないエラー", "エラーが発生しました", "すでに開いています", "起動できません", "移せませんでした")

function getGuiRepoRoot {
    return (Resolve-Path "$PSScriptRoot\..\..").Path
}

# ---- 利用者の環境を変えていないことの確かめ ----

function getGuiEnvSnapshot {
    # 流す前後で比べる。作業ツリーの setting.config・work\content_index、%LOCALAPPDATA%\tebunko、利用者の既定のワークスペース、Office のプロセスの数。
    # 既定のワークスペースは、いつも調べる（S6 も差し替えた既定で流すので、利用者の既定のワークスペースには触れない）
    $root = getGuiRepoRoot
    $list = {
        param ([string]$path)
        $map = getIsolationSnapshot $path
        return (@($map.Keys | Sort-Object | ForEach-Object { "${_}:$($map[$_])" }) -join "`n")
    }
    $snapshot = [ordered]@{
        "作業ツリーの setting.config" = (& $list "$root\setting.config")
        "作業ツリーの work\content_index" = (& $list "$root\work\content_index")
        "作業ツリーの work\store" = (& $list "$root\work\store")
        "LOCALAPPDATA\tebunko"       = (& $list (Join-Path ([Environment]::GetFolderPath("LocalApplicationData")) "tebunko"))
        "Office のプロセスの数"       = @(Get-Process -Name EXCEL, WINWORD, POWERPNT -ErrorAction SilentlyContinue).Count
    }
    $snapshot["既定のワークスペース"] = (& $list (getRealDefaultWorkspace))
    return $snapshot
}

function compareGuiEnvSnapshot {
    # 前後の違いの一覧（無ければ空）。
    # Office のプロセスの数は、流す前に Office が動いていたら比べない（手元で利用者や、ほかのテストが Office を使っていることがあり、数が変わるため。
    # CI・Office の無い機械では、増えていないことを確かめる）
    param ($Before, $After)
    return @($Before.Keys | Where-Object {
        if ($_ -eq "Office のプロセスの数" -and [int]$Before[$_] -gt 0) { return $false }
        [string]$Before[$_] -ne [string]$After[$_]
    })
}

# ---- 起動する ----

function newGuiTool {
    # scripts\ を $Dir\tool\scripts に写し、設定ファイル（ワークスペースは写した先の work）を書く。
    #   settings: 設定ファイルに足す項目（既定のワークスペースを使う場面は workspaceFolder に "" を渡す）
    param (
        [string]$Dir,
        [hashtable]$Settings = @{}
    )

    # 環境変数 TEBUNKO_GUI_SINGLE=1 のときは、すべての画面のテストを単一 .ps1 版で流す（通しの確かめ用）
    if ($env:TEBUNKO_GUI_SINGLE -eq "1") {
        return newGuiSingleScriptTool $Dir $Settings
    }
    $tool = Join-Path $Dir "tool"
    if (!(Test-Path -LiteralPath "$tool\scripts")) {
        [void][IO.Directory]::CreateDirectory($tool)
        Copy-Item -LiteralPath "$(getGuiRepoRoot)\scripts" -Destination "$tool\scripts" -Recurse
    }
    $work = Join-Path $tool "work"
    [void][IO.Directory]::CreateDirectory($work)
    $config = [ordered]@{ workspaceFolder = $work }
    foreach ($key in $Settings.Keys) { $config[$key] = $Settings[$key] }
    writeGuiConfig $tool $config
    return @{ Dir = $tool; Work = $work; Config = "$tool\setting.config"; Gui = "$tool\scripts\tebunko\gui.ps1"; DefaultWorkspace = (newGuiDefaultWorkspace $Dir) }
}

function newGuiSingleScriptTool {
    # 展開せずに動く単一 .ps1 版（試験版）を $Dir\tool に組み立て、同じフォルダに設定ファイル（ワークスペースは
    # 同じフォルダの work）を書く。scripts\ の写しは使わず、tools\new_single_script.ps1 でその場で作る
    # （${rootDir} が .ps1 自身の置き場所になるため、setting.config・work もそこにできる。shared/core/paths.ps1）。
    #   settings: 設定ファイルに足す項目
    param (
        [string]$Dir,
        [hashtable]$Settings = @{}
    )

    $tool = Join-Path $Dir "tool"
    [void][IO.Directory]::CreateDirectory($tool)
    $scriptPath = Join-Path $tool "tebunko-test.ps1"
    if (!(Test-Path -LiteralPath $scriptPath)) {
        & "$(getGuiRepoRoot)\tools\new_single_script.ps1" -Version "v0.0.0-test" -OutFile $scriptPath | Out-Null
    }
    $work = Join-Path $tool "work"
    [void][IO.Directory]::CreateDirectory($work)
    $config = [ordered]@{ workspaceFolder = $work }
    foreach ($key in $Settings.Keys) { $config[$key] = $Settings[$key] }
    writeGuiConfig $tool $config
    return @{ Dir = $tool; Work = $work; Config = "$tool\setting.config"; Gui = $scriptPath; DefaultWorkspace = (newGuiDefaultWorkspace $Dir) }
}

function newGuiDefaultWorkspace {
    # 起動する画面の既定のワークスペース（環境変数 TEBUNKO_DEFAULT_WORKSPACE に渡す）。$Dir の中に作る（利用者の既定のワークスペースにしない）
    param ([string]$Dir)
    $path = Join-Path $Dir "default_workspace"
    [void][IO.Directory]::CreateDirectory($path)
    return $path
}

function setGuiToolReadOnly {
    # ツールのフォルダに、今の利用者がファイル・フォルダを作れないようにする（Program Files に置いたときと同じく書き込めない状態）。
    # 付けたときは、外すときの規則を返す。外すときは -Restore にその規則を渡す（外し忘れると $TestDrive が消せないので、AfterAll で必ず外す）
    param (
        [string]$Dir,
        $Restore = $null
    )

    $acl = Get-Acl -LiteralPath $Dir
    if ($Restore) {
        [void]$acl.RemoveAccessRule($Restore)
        Set-Acl -LiteralPath $Dir -AclObject $acl
        return
    }
    $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
        [System.Security.Principal.WindowsIdentity]::GetCurrent().User, "CreateFiles, CreateDirectories", "Deny")
    $acl.AddAccessRule($rule)
    Set-Acl -LiteralPath $Dir -AclObject $acl
    return $rule
}

function writeGuiConfig {
    param ([string]$Tool, $Config)
    [IO.File]::WriteAllText("$Tool\setting.config", (ConvertTo-Json -InputObject $Config -Depth 5), (New-Object Text.UTF8Encoding($false)))
}

function readGuiConfig {
    param ($Tool)
    return (Get-Content -LiteralPath $Tool.Config -Raw -Encoding UTF8 | ConvertFrom-Json)
}

function startGuiProcess {
    # tebunko.bat と同じ、呼び出し演算子 & での起動にする（-File で直接起動すると、実物の tebunko.bat
    # （powershell -Command "...; & 'gui.ps1'"）より入れ子が 1 段浅くなり、その 1 段の違いで
    # .GetNewClosure() したスクリプトブロックが関数を名前で解決できなくなる不具合（#149 で見つかった）を
    # このテストがすり抜けてしまうため）
    #   Trace: 処理の記録の区分（環境変数 TEBUNKO_TRACE に渡す。shared\core\trace.ps1）。空なら、このプロセスの環境変数をそのまま引き継ぐ
    param ($Tool, [string]$Trace = "")
    $command = "& '$($Tool.Gui.Replace("'", "''"))'"
    # 既定のワークスペースを、$TestDrive の中に差し替えて起動する（起動した子のプロセスに引き継がれる。外れた値は例外にして起動しない）
    assertNotRealWorkspace $Tool.DefaultWorkspace
    $previousWorkspace = $env:TEBUNKO_DEFAULT_WORKSPACE
    $env:TEBUNKO_DEFAULT_WORKSPACE = $Tool.DefaultWorkspace
    # 閉じる処理の記録（本体の gui_main.ps1 が、段ごとに 1 行ずつ足す）を、場面ごとの作業フォルダに置く。失敗の材料に写す（saveGuiEvidence）
    $previousCloseTrace = $env:TEBUNKO_CLOSE_TRACE
    $env:TEBUNKO_CLOSE_TRACE = Join-Path $Tool.Work "close_trace.txt"
    $previousTrace = $env:TEBUNKO_TRACE
    if ($Trace) { $env:TEBUNKO_TRACE = $Trace }
    try {
        $p = Start-Process powershell.exe -ArgumentList @("-NoProfile", "-STA", "-ExecutionPolicy", "RemoteSigned", "-Command", $command) -PassThru -WindowStyle Hidden
    } finally {
        $env:TEBUNKO_DEFAULT_WORKSPACE = $previousWorkspace
        $env:TEBUNKO_CLOSE_TRACE = $previousCloseTrace
        $env:TEBUNKO_TRACE = $previousTrace
    }
    $null = $p.Handle   # ExitCode を取るため、起動の直後にハンドルを持つ
    return $p
}

function startGui {
    # 画面を起動する。プロセスを起こしたら、待たずにすぐ $S を返す（以降の操作の「場面」）。
    # 本体の窓（NavList を持つ窓）を待つのは invokeGuiScene の中で行う。起動そのものが失敗しても
    # （XAML の読み込み例外など）、そこで失敗の材料を残してからプロセスを止められるようにするため
    param (
        $Tool,
        [string]$Scene,
        # 処理の記録の区分（startGuiProcess の Trace）。記録はワークスペースの trace\ に書かれる（getGuiTraceCount で読む）
        [string]$Trace = ""
    )

    $pool = [runspacefactory]::CreateRunspacePool(1, 4)
    $pool.Open()
    $S = @{ Tool = $Tool; Scene = $Scene; Step = "起動"; Async = New-Object System.Collections.ArrayList; Pool = $pool; Window = $null; Timing = [ordered]@{}; Extra = @() }
    # 同じワークスペースを使う前の場面の止まりを数えないよう、起動前の記録の行数を控える（writeGuiTimerRearms）
    $S.RearmsBefore = @(getGuiTimerRearms $S).Count
    $S.Process = startGuiProcess $Tool $Trace
    return $S
}

function waitGuiStarted {
    # 本体の窓（NavList を持つ窓）が出るまで待つ。invokeGuiScene が Body の前に呼ぶ
    param ($S)

    if ($S.Window) {
        return
    }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $S.Window = waitGui $S "本体の窓（NavList）" ${guiStartTimeout} {
        foreach ($w in @(getGuiTopWindows $S)) {
            if (findGui $w -Id "NavList") { return $w }
        }
    }
    $S.Timing["起動"] = [Math]::Round($sw.Elapsed.TotalSeconds, 1)
}

function stopGui {
    # 画面が残っていれば止め、裏の呼び出しを片づける（終了コードは、閉じる操作の側で確かめる）
    param ($S)

    # 止められずに投げられても、あとの片づけを飛ばさない（例外は控えて、片づけを終えてから最初の 1 件を投げ直す）
    $stopErrors = New-Object System.Collections.Generic.List[object]
    foreach ($target in @(@($S.Extra) + @($S.Process))) {
        if (-not $target) { continue }
        try { stopStartedProcess $target } catch { $stopErrors.Add($_) }
    }
    foreach ($item in @($S.Async)) {
        try {
            if ($item.Result.IsCompleted) { $item.Shell.Dispose() } else { [void]$item.Shell.BeginStop($null, $null) }
        } catch { }
    }
    try { $S.Pool.Close() } catch { }
    if ($stopErrors.Count -gt 0) { throw $stopErrors[0] }
}

function closeGui {
    # 本体を閉じて、終了コード 0 で終わるまで確かめる
    param ($S, [int]$Timeout = ${guiDefaultTimeout})

    setGuiStep $S "閉じる"
    $processId = $S.Process.Id
    writeGuiCloseState $S $S.Window "閉じる（本体）"
    $pattern = $S.Window.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern)
    $pattern.Close()
    try {
        # 閉じたあとに予定していない窓（確認・待つ間のダイアログなど）が出たら、30 秒の待ちが切れるのを待たずに、その見出しで落とす。
        # 確認が出ることを確かめるテストは、closeGui でなく closeGuiWindowAsync を使う
        waitGui $S "画面が終了する" $Timeout -AllowExited {
            if ($S.Process.HasExited) { return $true }
            $others = @()
            try { $others = @(getGuiOtherWindows $S) } catch { $others = @() }   # 閉じ途中で窓を読めないときは、窓なしとして次の問い合わせで見直す
            foreach ($w in $others) {
                $texts = @(getGuiTexts $w)
                if ($texts.Count -gt 0) { throw "閉じたら確認が出た: $($texts -join ' / ')" }
            }
        } | Out-Null
    } catch {
        # 閉じても終わらない。止める前に、生きているプロセスの各スレッドの状態とイベントログを材料に残す（saveGuiEvidence が閉じない.txt に写す）
        $S.StuckInfo = @(getGuiThreadInfo $processId) + @(getGuiCrashInfo $processId)
        throw
    }
    if ($S.Process.ExitCode -ne 0) {
        # reportStartupFailure（gui.ps1）を通らない終了（native の障害など）は原因が分からないため、Windows のイベントログを材料に残す
        $S.CrashInfo = getGuiCrashInfo $processId
        throw "画面の終了コードが 0 ではない（$($S.Process.ExitCode)）"
    }
}

function writeGuiCloseState {
    # 窓を閉じる操作（WindowPattern.Close）の直前の窓の状態を、閉じる処理の記録（close_trace.txt）に 1 行足す。
    # UI オートメーションの Close は WM_SYSCOMMAND の SC_CLOSE を送る形で、窓が無効（EnableWindow で止まっている）間に
    # 届くと黙って捨てられ、Closing が来ない（docs/design/testing/gui-smoke.md）。閉じても終わらなかったときに、
    # 閉じる指示が届かなかったのか、届いた後で止まったのかを、本体が足す段の行と時刻で並べて読めるようにする。
    # 送り直しはしない（本体の不具合を隠さないため）。記録に失敗しても、閉じる操作は続ける
    param ($S, $Window, [string]$What)

    try {
        $hwnd = [IntPtr][int]$Window.Current.NativeWindowHandle
        $interaction = try { [string]$Window.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Current.WindowInteractionState } catch { "読めない" }
        $foreground = [TebunkoGuiNative]::GetForegroundWindow()
        [uint32]$foregroundPid = 0
        [void][TebunkoGuiNative]::GetWindowThreadProcessId($foreground, [ref]$foregroundPid)
        $front = if ($foreground -eq $hwnd) { "この窓" } elseif ($foregroundPid -eq $S.Process.Id) { "同じプロセスの別の窓" } else { "ほかのプロセス（PID $foregroundPid）" }
        $text = "テスト: {0} の直前 IsEnabled={1} 窓が有効={2} 前面={3} 操作の状態={4} 本体以外の窓={5}" -f `
            $What, $Window.Current.IsEnabled, [TebunkoGuiNative]::IsWindowEnabled($hwnd), $front, $interaction, @(getGuiOtherWindows $S).Count
        $line = "{0:yyyy-MM-dd HH:mm:ss.fff} {1}`r`n" -f (Get-Date), $text
        [IO.File]::AppendAllText((Join-Path $S.Tool.Work "close_trace.txt"), $line, (New-Object Text.UTF8Encoding($false)))
    } catch {
        Write-Verbose "閉じる直前の状態を記録できなかった: $($_.Exception.Message)"
    }
}

function getGuiThreadInfo {
    # 生きているプロセスの各スレッドの ThreadState と WaitReason（待ちのときだけ取れる）。閉じても終わらない原因を追う材料にする
    param ([int]$ProcessId)

    try {
        $process = Get-Process -Id $ProcessId -ErrorAction Stop
        return @($process.Threads | ForEach-Object {
            $reason = ""
            try { if ($_.ThreadState -eq "Wait") { $reason = [string]$_.WaitReason } } catch { }
            "スレッド $($_.Id): ThreadState=$($_.ThreadState) WaitReason=$reason"
        })
    } catch {
        return @("スレッドの状態を読めなかった: $($_.Exception.Message)")
    }
}

function getGuiCrashPatterns {
    # イベントログの本文からプロセス ID を探す文字列。本文には 10 進でも 16 進（0x 付き・無し）でも書かれるため、3 通り返す
    # （-like は大文字と小文字を区別しないので、16 進の大小は問わない）
    param ([int]$ProcessId)
    return @("$ProcessId", ("0x{0:x}" -f $ProcessId), ("{0:x}" -f $ProcessId))
}

function getGuiCrashInfo {
    # 終了コードが 0 でないとき（reportStartupFailure が返す 1 の exit も含む）、Windows のイベントログ（Application）からその
    # プロセス ID に関する直近の記録を探す。原因不明の終了（アクセス違反・COM の例外など）を追う材料にする
    param ([int]$ProcessId)

    try {
        $patterns = @(getGuiCrashPatterns $ProcessId)
        $events = Get-WinEvent -FilterHashtable @{ LogName = "Application"; StartTime = (Get-Date).AddMinutes(-5) } -ErrorAction SilentlyContinue |
            Where-Object { $message = $_.Message; @($patterns | Where-Object { $message -like "*$_*" }).Count -gt 0 } | Select-Object -First 5
        return @($events | ForEach-Object { "[$($_.TimeCreated)] $($_.ProviderName)（ID $($_.Id)）: $($_.Message)" })
    } catch {
        return @("イベントログを読めなかった: $($_.Exception.Message)")
    }
}

# ---- 待つ ----

function setGuiStep {
    param ($S, [string]$Step)
    $S.Step = $Step
}

function waitGui {
    # Condition が $null・$false 以外を返すまで、100ms ごとに調べる。返した値を返す。
    # 待つ間に、画面のプロセスが終わったとき（AllowExited でなければ）と、予定していないエラーの窓が出たときは、すぐ失敗にする
    param (
        $S,
        [string]$What,
        [int]$Timeout,
        [scriptblock]$Condition,
        [switch]$AllowExited
    )

    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $result = & $Condition
        if ($result) { return $result }
        if (!$AllowExited -and $S.Process.HasExited) {
            throw "画面が終了した（終了コード $($S.Process.ExitCode)）。待っていたもの: $What"
        }
        if (!$AllowExited) {
            $bad = getGuiErrorWindowText $S
            if ($bad) { throw "予定していない窓が出た: 「$bad」。待っていたもの: $What" }
        }
        if ($sw.Elapsed.TotalSeconds -gt $Timeout) {
            throw "$What が $Timeout 秒以内に見つからなかった"
        }
        Start-Sleep -Milliseconds 100
    }
}

function getGuiErrorWindowText {
    # 本体以外の窓に、異常の文言（guiErrorPatterns）があれば、その文字を返す。
    # 本体の窓がまだ見つかっていない（起動を待っている間）は、そのプロセスのすべての窓（起動中の表示は除く）を調べる。
    # そうしないと、起動時の XAML の読み込み例外などで reportStartupFailure が出すメッセージボックスに気づけず、90 秒待ってから
    # 「本体の窓が見つからない」というだけの失敗になり、材料も残らない
    param ($S)

    $windows = if ($S.Window) { @(getGuiOtherWindows $S) } else { @(getGuiTopWindows $S | Where-Object { !(findGui $_ -Id "SplashProgress") }) }
    foreach ($w in $windows) {
        foreach ($text in @(getGuiTexts $w)) {
            foreach ($pattern in ${guiErrorPatterns}) {
                if ($text -like "*$pattern*") { return $text }
            }
        }
    }
    return $null
}

# ---- 部品を探す ----

function getGuiKey {
    param ($Element)
    try { return ($Element.GetRuntimeId() -join ",") } catch { return "" }
}

function newGuiCondition {
    param ([string]$Id, [string]$Name, [string]$Type)

    $ae = [Windows.Automation.AutomationElement]
    $list = New-Object System.Collections.ArrayList
    if ($Id) { [void]$list.Add((New-Object Windows.Automation.PropertyCondition($ae::AutomationIdProperty, $Id))) }
    if ($Name) { [void]$list.Add((New-Object Windows.Automation.PropertyCondition($ae::NameProperty, $Name))) }
    if ($Type) { [void]$list.Add((New-Object Windows.Automation.PropertyCondition($ae::ControlTypeProperty, [Windows.Automation.ControlType]::$Type))) }
    if ($list.Count -eq 0) { return [Windows.Automation.Condition]::TrueCondition }
    if ($list.Count -eq 1) { return $list[0] }
    return New-Object Windows.Automation.AndCondition([Windows.Automation.Condition[]]$list.ToArray())
}

function findGui {
    # Root の下（子孫）から、AutomationId・Name・種類（ControlType 名。Button など）に合う最初の部品。無ければ $null
    param ($Root, [string]$Id, [string]$Name, [string]$Type)
    try {
        return $Root.FindFirst("Descendants", (newGuiCondition -Id $Id -Name $Name -Type $Type))
    } catch {
        return $null
    }
}

function findAllGui {
    param ($Root, [string]$Id, [string]$Name, [string]$Type)
    try {
        return @($Root.FindAll("Descendants", (newGuiCondition -Id $Id -Name $Name -Type $Type)) | ForEach-Object { $_ })
    } catch {
        return @()
    }
}

function getGuiPreviewTexts {
    # プレビューの表のセルの Text（Id CellText）。結果の表など、プレビューの外の Text は含めない。
    # プレビューの行は ItemsControl のテンプレートの中のスクロール（PreviewScroll）に入り、窓から子孫として探しても
    # PreviewScroll 自体は見つからない（ItemsControl の UI オートメーションの部品は、子にアイテムしか出さないため）。
    # そのため、セルの Text を窓から探し、親をたどって Id が PreviewScroll の部品に着くものだけをプレビューのセルとする
    param ($Window)
    $walker = [Windows.Automation.TreeWalker]::RawViewWalker
    $result = New-Object System.Collections.ArrayList
    foreach ($text in @(findAllGui $Window -Id "CellText" -Type Text)) {
        try {
            $parent = $walker.GetParent($text)
            while ($parent -and $parent.Current.AutomationId -ne "PreviewScroll" -and $parent.Current.ControlType -ne [Windows.Automation.ControlType]::Window) {
                $parent = $walker.GetParent($parent)
            }
            if ($parent -and $parent.Current.AutomationId -eq "PreviewScroll") {
                [void]$result.Add([pscustomobject]@{ Text = $text; Scroll = $parent })
            }
        } catch {
            # 親をたどる間に部品が消えたものは数えない
        }
    }
    return @($result)
}

function waitGuiPreviewScroll {
    # プレビューのスクロール（Id PreviewScroll）の部品が出るまで待って返す。プレビューのセルが 1 つも出ない・親をたどって
    # 着かないときは、その理由の文で落とす
    param ($S)
    $found = waitGui $S "プレビューのセル（親をたどると PreviewScroll に着く CellText）" ${guiDefaultTimeout} {
        $cells = @(getGuiPreviewTexts $S.Window)
        if ($cells.Count -gt 0) { , $cells }
    }
    return $found[0].Scroll
}

function getGuiTopWindows {
    # 画面のプロセスの、いちばん上の窓（本体・ダイアログ・メッセージボックス・メニュー・OS のフォルダ選択）。
    # ツールヒント（結果の見出し行などの ToolTip="{Binding ...}"）は、マウスを動かさなくても、UI オートメーションで
    # 部品を選ぶ・フォーカスするだけで出ることがある（WPF の既定 ShowsToolTipOnKeyboardFocus）。
    # クラス名が Popup の窓（WPF の Popup の入れ物。ControlType は Window で、ToolTip では出ない）を対象から外す
    param ($S)
    $ae = [Windows.Automation.AutomationElement]
    $condition = New-Object Windows.Automation.AndCondition(
        (New-Object Windows.Automation.PropertyCondition($ae::ProcessIdProperty, $S.Process.Id)),
        (New-Object Windows.Automation.NotCondition((New-Object Windows.Automation.PropertyCondition($ae::ClassNameProperty, "Popup")))))
    try {
        return @($ae::RootElement.FindAll("Children", $condition) | ForEach-Object { $_ })
    } catch {
        return @()
    }
}

function getGuiOtherWindows {
    # 本体以外の窓（ダイアログ・確認・メッセージボックス・メニュー・OS のフォルダ選択）。
    # 親（Owner）のある窓は UI オートメーションの木では親の窓の子として出るため、窓の子の窓を順にたどる
    param ($S)
    $mainKey = getGuiKey $S.Window
    $found = New-Object System.Collections.ArrayList
    $queue = New-Object System.Collections.Queue
    foreach ($w in @(getGuiTopWindows $S)) { $queue.Enqueue($w) }
    while ($queue.Count -gt 0) {
        $w = $queue.Dequeue()
        if ((getGuiKey $w) -ne $mainKey) { [void]$found.Add($w) }
        try {
            foreach ($child in $w.FindAll("Children", (New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::Window)))) {
                $queue.Enqueue($child)
            }
        } catch { }
    }
    return @($found.ToArray())
}

function getGuiTexts {
    # 窓の中の文字の一覧。WPF の文言は ControlType.Text、OS 標準のメッセージボックスの文言・ボタンは
    # ControlType.Pane（パターンを持たない Win32 の Static・Button）で出るため、両方から拾う
    param ($Window)
    try {
        $found = @(findAllGui $Window -Type Text) + @(findAllGui $Window -Type Pane)
        return @($found | ForEach-Object { $_.Current.Name } | Where-Object { $_ })
    } catch {
        return @()
    }
}

function waitGuiById {
    # 部品が出るまで待つ（Root は本体の窓、またはダイアログ）
    param ($S, $Root, [string]$Id, [int]$Timeout = ${guiDefaultTimeout})
    return waitGui $S "部品 $Id" $Timeout { findGui $Root -Id $Id }
}

function waitGuiByName {
    param ($S, $Root, [string]$Name, [string]$Type = "", [int]$Timeout = ${guiDefaultTimeout})
    return waitGui $S "部品「$Name」" $Timeout { findGui $Root -Name $Name -Type $Type }
}

function waitGuiWindow {
    # 本体以外の窓が出るまで待つ。Id を渡すと、その AutomationId の部品を持つ窓（Text があれば、その文字を含むものだけ）。
    # Id が無ければ、Text を含む文字のある窓（メッセージボックス・確認ダイアログ）。
    # Guard を渡すと、待つたびに呼ぶ（時間に頼る場面で、先に終わってしまったことにすぐ気づいて分かりやすい文言で
    # 失敗させるため。例: 取り込みが終わってしまい、確認ダイアログが二度と出ない場合）
    param ($S, [string]$What, [string]$Id = "", [string]$Text = "", [int]$Timeout = ${guiDefaultTimeout}, [scriptblock]$Guard = $null)

    return waitGui $S $What $Timeout {
        if ($Guard) { & $Guard }
        foreach ($w in @(getGuiOtherWindows $S)) {
            if ($Id) {
                $e = findGui $w -Id $Id
                if ($e -and (!$Text -or $e.Current.Name -like "*$Text*")) { return $w }
            } else {
                foreach ($t in @(getGuiTexts $w)) {
                    if ($t -like "*$Text*") { return $w }
                }
            }
        }
    }
}

function waitGuiWindowClosed {
    param ($S, $Window, [string]$What, [int]$Timeout = ${guiDefaultTimeout})
    $key = getGuiKey $Window
    waitGui $S "$What が閉じる" $Timeout { @(getGuiOtherWindows $S | Where-Object { (getGuiKey $_) -eq $key }).Count -eq 0 } | Out-Null
}

# ---- 操作する（パターンで行う） ----

function waitGuiEnabled {
    param ($S, $Element, [string]$What, [int]$Timeout = ${guiDefaultTimeout})
    waitGui $S "$What が押せる（有効になる）" $Timeout { try { $Element.Current.IsEnabled } catch { $false } } | Out-Null
}

function invokeGuiPatternAsync {
    # UI オートメーションのパターンの操作（Invoke・Close など）を、別のスレッド（ランスペース）から呼ぶ。
    # ダイアログ・メッセージボックスなどのモーダルを開く操作は、戻らないことがあるので、2 秒待って戻らなければ
    # 「モーダルが開いた」とみなして先へ進む（呼び出し自体の失敗はここで例外にする。$ErrorPrefix は「〇〇を押せなかった」など）。
    # invokeGui（InvokePattern）・closeGuiWindowAsync（WindowPattern.Close）が使う共通の土台
    param ($S, $Element, [string]$ErrorPrefix, [scriptblock]$Action)

    $shell = [powershell]::Create()
    $shell.RunspacePool = $S.Pool
    [void]$shell.AddScript($Action).AddArgument($Element)
    $result = $shell.BeginInvoke()
    [void]$S.Async.Add(@{ Shell = $shell; Result = $result })
    if ($result.AsyncWaitHandle.WaitOne(2000)) {
        try {
            [void]$shell.EndInvoke($result)
        } catch {
            throw "${ErrorPrefix}: $($_.Exception.InnerException.Message)"
        }
    }
}

function invokeGui {
    # ［ボタン］などを押す（InvokePattern）
    param ($S, $Element, [string]$What, [switch]$NoWait)

    if (!$NoWait) { waitGuiEnabled $S $Element $What }
    invokeGuiPatternAsync $S $Element "$What を押せなかった" {
        param ($element)
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        $element.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
    }
}

function clickGui {
    # AutomationId の部品を探して押す（有効になるまで待つ）
    param ($S, $Root, [string]$Id, [string]$What = "")
    if (!$What) { $What = "［$Id］" }
    $e = waitGuiById $S $Root $Id
    invokeGui $S $e $What
}

function checkGuiRow {
    # 行のチェックを付ける（初めは付いていない。付いていれば何もしない）。［アクション ▾］の項目は、チェックを付けた行に対して動く
    param ($S, $Row)
    $check = findGui $Row -Type CheckBox
    if ((getGuiToggleState $check) -ne "On") {
        toggleGui $check
    }
    waitGui $S "行のチェックが付く" ${guiDefaultTimeout} { (getGuiToggleState (findGui $Row -Type CheckBox)) -eq "On" } | Out-Null
}

function clickGuiAction {
    # インデックス一覧の見出しの［アクション ▾］を押して開くメニューから、項目（AutomationId）を押す。
    # ［更新］［エクスポート…］［削除…］は、チェックを付けた行に対して動く（先に checkGuiRow で付ける）。
    # メニューは別の窓（ポップアップ）で開くので、本体の外から探す
    param ($S, [string]$Id, [string]$What = "")
    if (!$What) { $What = "［$Id］" }
    $button = waitGuiById $S $S.Window "ActionsButton"
    invokeGui $S $button "［アクション ▾］"
    $menu = waitGuiWindow $S "アクションのメニュー" -Id $Id
    $item = waitGuiById $S $menu $Id
    invokeGui $S $item $What
}

function clickGuiByName {
    # 名前の無い部品（確認ダイアログの選択肢・メッセージボックスのボタン）を、表示の文字で探して押す
    param ($S, $Root, [string]$Name, [string]$Type = "Button")
    $e = waitGuiByName $S $Root $Name $Type
    invokeGui $S $e "［$Name］"
}

function setGuiText {
    # 文字を入れる欄（TextBox。ValuePattern）
    param ($S, $Element, [string]$Text)
    $Element.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern).SetValue($Text)
}

function getGuiValue {
    # 欄の文字（ValuePattern）。無ければ Name。部品が無い（$null）ときは $null（getGuiText と同じ。画面を作り直している間は
    # 探しても一時的に見つからないことがあり、waitGui の条件の中で例外にせず、次の調べで見直せるようにする）
    param ($Element)
    if ($null -eq $Element) { return $null }
    $pattern = $null
    if ($Element.TryGetCurrentPattern([Windows.Automation.ValuePattern]::Pattern, [ref]$pattern)) { return $pattern.Current.Value }
    return $Element.Current.Name
}

function selectGui {
    # タブ・一覧の行を選ぶ（SelectionItemPattern）
    param ($Element)
    $Element.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
}

function isGuiSelected {
    param ($Element)
    return $Element.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Current.IsSelected
}

function toggleGui {
    param ($Element)
    $Element.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Toggle()
}

function getGuiToggleState {
    param ($Element)
    return [string]$Element.GetCurrentPattern([Windows.Automation.TogglePattern]::Pattern).Current.ToggleState
}

function selectGuiTab {
    # タブを選び、選ばれるまで待つ。Id は TabItem の AutomationId（IndexTab・SearchTab・SettingsTab）
    param ($S, [string]$Id, [string]$ContentId = "")

    $tab = waitGuiById $S $S.Window $Id
    selectGui $tab
    waitGui $S "タブ $Id が選ばれる" ${guiDefaultTimeout} { isGuiSelected $tab } | Out-Null
    if ($ContentId) { [void](waitGuiById $S $S.Window $ContentId) }
}

function getGuiSelectedTab {
    # いま選ばれているタブの AutomationId
    param ($S)
    foreach ($id in "IndexTab", "SearchTab", "SettingsTab") {
        $tab = findGui $S.Window -Id $id
        if ($tab -and (isGuiSelected $tab)) { return $id }
    }
    return ""
}

function getGuiText {
    # 部品（TextBlock など）に出ている文字
    param ($Element)
    return $Element.Current.Name
}

# ---- 失敗の材料 ----

function saveGuiEvidence {
    # 失敗したときの画面の画像と、写した先のログを、作業ツリーの work\test\gui\<場面>\ に置く
    param ($S)

    try {
        $dest = Join-Path (getGuiRepoRoot) "work\test\gui\$($S.Scene)"
        [void][IO.Directory]::CreateDirectory($dest)
        try {
            $bounds = [Windows.Forms.Screen]::PrimaryScreen.Bounds
            $bitmap = New-Object Drawing.Bitmap($bounds.Width, $bounds.Height)
            $graphics = [Drawing.Graphics]::FromImage($bitmap)
            $graphics.CopyFromScreen($bounds.Location, [Drawing.Point]::Empty, $bounds.Size)
            $bitmap.Save("$dest\画面.png", [Drawing.Imaging.ImageFormat]::Png)
            $graphics.Dispose(); $bitmap.Dispose()
        } catch {
            "画像を撮れなかった: $($_.Exception.Message)" | Set-Content -LiteralPath "$dest\画像なし.txt" -Encoding UTF8
        }
        foreach ($name in "gui_error_log.txt", "indexing_log.txt", "close_trace.txt") {
            $file = Join-Path $S.Tool.Work $name
            if (Test-Path -LiteralPath $file) { Copy-Item -LiteralPath $file -Destination $dest -Force }
        }
        if ($S.CrashInfo) {
            $S.CrashInfo | Set-Content -LiteralPath "$dest\クラッシュ情報.txt" -Encoding UTF8
        }
        if ($S.StuckInfo) {
            $S.StuckInfo | Set-Content -LiteralPath "$dest\閉じない.txt" -Encoding UTF8
        }
        $tree = New-Object System.Collections.ArrayList
        foreach ($w in @(getGuiTopWindows $S)) {
            [void]$tree.Add("[窓] $($w.Current.Name) | class=$($w.Current.ClassName) | type=$($w.Current.ControlType.ProgrammaticName) | offscreen=$($w.Current.IsOffscreen)")
            foreach ($t in @(getGuiTexts $w)) { [void]$tree.Add("    $t") }
        }
        $tree | Set-Content -LiteralPath "$dest\窓の一覧.txt" -Encoding UTF8
    } catch { }
}

function invokeGuiScene {
    # 場面 1 つ分の操作（Body）を実行する。まず本体の窓を待ち（waitGuiStarted）、それから Body を実行する。
    # 失敗したら、どの手順で止まったかを文言に足し、失敗の材料を残して例外にする（起動そのものの失敗も含む）。
    # 終わったら（失敗しても）画面を止める
    param ($S, [scriptblock]$Body, [switch]$NoWait)

    try {
        if (!$NoWait) { waitGuiStarted $S }
        & $Body
    } catch {
        $message = "[$($S.Scene)・手順: $($S.Step)] $($_.Exception.Message)"
        saveGuiEvidence $S
        throw $message
    } finally {
        stopGui $S
        writeGuiTimerRearms $S
    }
}

function getGuiTimerRearms {
    # 画面のタイマーの止まりに気づいた記録（gui_error_log.txt の「画面のタイマーの心拍が … 来ていなかった」の行）を返す
    param ($S)

    if (!$S.Tool -or !$S.Tool.Work) { return @() }
    $log = Join-Path $S.Tool.Work "gui_error_log.txt"
    if (!(Test-Path -LiteralPath $log)) { return @() }
    return @(Get-Content -LiteralPath $log -Encoding UTF8 | Where-Object { $_ -like "*画面のタイマーの心拍が*来ていなかった*" })
}

function writeGuiTimerRearms {
    # 場面の中で画面のタイマーの止まりに気づいていたら、その行を出力に出す（CI の繰り返しで、成功した回の止まりも数えられるように。
    # docs/design/gui/responsiveness.md「タイマーが止まったときの見張り」）
    param ($S)

    try {
        foreach ($line in @(getGuiTimerRearms $S | Select-Object -Skip ([int]$S.RearmsBefore))) { Write-Host "[$($S.Scene)] 画面のタイマーの止まり: $line" }
    } catch { Write-Verbose "止まりの記録を読めなかった: $($_.Exception.Message)" }
}

# ---- OS のフォルダ選択（Win32 のダイアログ。ボタンと欄は UI オートメーションのパターンを持たないため、窓のメッセージで操作する） ----

if (-not ('TebunkoGuiNative' -as [type])) {
    # RECT の構造体と P/Invoke の宣言を 1 つの Add-Type にまとめる（別々の Add-Type にすると、
    # -MemberDefinition の側から前に定義した構造体の型が見えない）
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public struct TebunkoGuiRect {
    public int Left;
    public int Top;
    public int Right;
    public int Bottom;
}
public delegate bool TebunkoEnumWindowsProc(IntPtr hWnd, IntPtr lParam);
public static class TebunkoGuiNative {
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr SendMessage(IntPtr hWnd, uint msg, IntPtr wParam, string lParam);
    [DllImport("user32.dll")]
    public static extern bool PostMessage(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")]
    public static extern IntPtr SendMessageTimeout(IntPtr hWnd, uint msg, IntPtr wParam, IntPtr lParam, uint flags, uint timeout, out IntPtr result);
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool GetWindowRect(IntPtr hWnd, out TebunkoGuiRect rect);
    [DllImport("user32.dll")]
    public static extern bool EnumWindows(TebunkoEnumWindowsProc lpEnumFunc, IntPtr lParam);
    [DllImport("user32.dll")]
    public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);
    [DllImport("user32.dll")]
    public static extern bool IsWindowVisible(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool IsWindowEnabled(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern IntPtr GetForegroundWindow();
    [DllImport("dwmapi.dll")]
    public static extern int DwmGetWindowAttribute(IntPtr hwnd, uint dwAttribute, out TebunkoGuiRect pvAttribute, int cbAttribute);
    [DllImport("user32.dll")]
    public static extern bool RedrawWindow(IntPtr hWnd, IntPtr lprcUpdate, IntPtr hrgnUpdate, uint flags);
}
'@
}

# DWMWA_EXTENDED_FRAME_BOUNDS。GetWindowRect は、見えない大きさ調整用の枠（DWM の影）を含めて少し大きく返すことがあり、
# そのまま撮ると窓の外側が数ピクセル写り込む。DwmGetWindowAttribute のこの属性は、実際に見えている枠を返す
${dwmwaExtendedFrameBounds} = 9

# ---- 写真を撮る道具（tools\capture_screens.ps1）が使う、窓を動かす関数 ----

function getGuiRect {
    # 部品の画面上の範囲（BoundingRectangle）を System.Drawing.Rectangle にして返す。
    # 塗りつぶす部品（本体・ダイアログの中の部品）に使う
    param ($Element)
    $r = $Element.Current.BoundingRectangle
    return New-Object Drawing.Rectangle([int][Math]::Round($r.X), [int][Math]::Round($r.Y), [int][Math]::Round($r.Width), [int][Math]::Round($r.Height))
}

function getGuiWindowRect {
    # 窓（本体・ダイアログ・メニュー・起動中の表示）の画面上の範囲を、ネイティブの呼び出しで返す。
    # UI オートメーションの BoundingRectangle は、窓がまだ IsOffscreen（描画が済んでいない）の間 0 x 0 になることがあり、
    # 起動中の表示（一瞬で消える）はそのまま消えてしまうことがあるため、窓そのものの範囲はこちらを使う。
    # DwmGetWindowAttribute（見えている枠）を優先し、失敗したら GetWindowRect（見えない調整用の枠を含むことがある）
    param ($Element)
    $handle = [IntPtr]$Element.Current.NativeWindowHandle
    if ($handle -eq [IntPtr]::Zero) {
        return New-Object Drawing.Rectangle(0, 0, 0, 0)
    }
    $rect = New-Object TebunkoGuiRect
    if ([TebunkoGuiNative]::DwmGetWindowAttribute($handle, ${dwmwaExtendedFrameBounds}, [ref]$rect, 16) -eq 0) {
        return New-Object Drawing.Rectangle($rect.Left, $rect.Top, ($rect.Right - $rect.Left), ($rect.Bottom - $rect.Top))
    }
    if (!([TebunkoGuiNative]::GetWindowRect($handle, [ref]$rect))) {
        return New-Object Drawing.Rectangle(0, 0, 0, 0)
    }
    return New-Object Drawing.Rectangle($rect.Left, $rect.Top, ($rect.Right - $rect.Left), ($rect.Bottom - $rect.Top))
}

function redrawGuiWindow {
    # 窓を、子の部品も含めて強制的に描き直す（RedrawWindow。RDW_INVALIDATE・RDW_ERASE・RDW_FRAME・
    # RDW_ALLCHILDREN・RDW_UPDATENOW = 0x585）。確認が続けて出るときなど、前の窓の絵の一部が残って
    # 見えることがあるため、撮る直前に呼ぶ
    param ($Window)
    $handle = [IntPtr]$Window.Current.NativeWindowHandle
    if ($handle -ne [IntPtr]::Zero) {
        [void][TebunkoGuiNative]::RedrawWindow($handle, [IntPtr]::Zero, [IntPtr]::Zero, 0x585)
    }
}

function getGuiNativeProcessWindows {
    # プロセスの、目に見える窓のハンドルと範囲の一覧（Win32 の EnumWindows・GetWindowRect・IsWindowVisible だけで調べる）。
    # 起動中の表示（SplashProgress）は、出てから一瞬で閉じる一方、UI オートメーションの provider がまだこの窓を
    # 認識していないことがあり、AutomationElement 経由（getGuiTopWindows・BoundingRectangle）では見つからない・
    # 大きさが 0 x 0 のままのことがある。ネイティブの Win32 の呼び出しだけなら、窓ができた直後から正しい範囲が取れる
    param ([int]$ProcessId)

    $found = New-Object System.Collections.Generic.List[PSObject]
    $callback = [TebunkoEnumWindowsProc] {
        param ($hWnd, $lParam)
        $pid2 = 0
        [void][TebunkoGuiNative]::GetWindowThreadProcessId($hWnd, [ref]$pid2)
        if ($pid2 -eq $ProcessId -and [TebunkoGuiNative]::IsWindowVisible($hWnd)) {
            $rect = New-Object TebunkoGuiRect
            if ([TebunkoGuiNative]::GetWindowRect($hWnd, [ref]$rect)) {
                $w = $rect.Right - $rect.Left
                $h = $rect.Bottom - $rect.Top
                if ($w -gt 0 -and $h -gt 0) {
                    $found.Add([PSCustomObject]@{ Handle = $hWnd; Rect = (New-Object Drawing.Rectangle($rect.Left, $rect.Top, $w, $h)) })
                }
            }
        }
        return $true
    }
    [void][TebunkoGuiNative]::EnumWindows($callback, [IntPtr]::Zero)
    return @($found.ToArray())
}

function activateGuiWindow {
    # 窓を前に出す（撮る前に呼ぶ。Window を渡さなければ本体の窓。SetForegroundWindow はネイティブの窓、
    # SetFocus は UI オートメーションの部品に効く。起動中の表示（$S.Window がまだ無い）にも使えるよう Window を渡せる）
    param ($S, $Window = $null)
    if (!$Window) { $Window = $S.Window }
    $handle = [IntPtr]$Window.Current.NativeWindowHandle
    [void][TebunkoGuiNative]::SetForegroundWindow($handle)
    try { $Window.SetFocus() } catch { }
    Start-Sleep -Milliseconds 200
}

function pressGuiEnterKey {
    # 窓に Enter キー（既定のボタンを押す）を、WM_KEYDOWN・WM_KEYUP（VK_RETURN = 13）のメッセージだけで送る
    # （マウス・キーボードの合成はしない。SendInput・keybd_event は使わない）。
    # OS 標準のメッセージボックスの一部は、ボタンへの BM_CLICK（clickGuiNativeButton）では閉じないことがあるため、
    # そのときはこちらを使う（起動時にごく早く出るメッセージボックスなど）
    param ($Window)
    $handle = [IntPtr]$Window.Current.NativeWindowHandle
    [void][TebunkoGuiNative]::PostMessage($handle, 0x0100, [IntPtr]13, [IntPtr]::Zero)
    [void][TebunkoGuiNative]::PostMessage($handle, 0x0101, [IntPtr]13, [IntPtr]::Zero)
}

function pressGuiKey {
    # 窓に、修飾キーなしのキー（VK_F5 = 0x74 など）を、WM_KEYDOWN・WM_KEYUP のメッセージだけで送る（SendInput・keybd_event は使わない）。
    # Ctrl・Shift を押した形は送れない（ハンドラは本物のキーボードの状態を読むため）
    param ($Window, [int]$VirtualKey)
    $handle = [IntPtr]$Window.Current.NativeWindowHandle
    [void][TebunkoGuiNative]::PostMessage($handle, 0x0100, [IntPtr]$VirtualKey, [IntPtr]::Zero)
    [void][TebunkoGuiNative]::PostMessage($handle, 0x0101, [IntPtr]$VirtualKey, [IntPtr]::Zero)
}

function pressGuiMessageOk {
    # メッセージの画面（自前の画面。OS 標準のメッセージボックスにも使える）の［OK］を押す。
    # 自前の画面のボタンは Invoke パターンで押し、パターンを持たない OS 標準のボタンは BM_CLICK で押す。Enter キーも合わせて送る
    param ($Window)
    $ok = findGui $Window -Name "OK"
    if ($ok) {
        $pattern = $null
        if ($ok.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern, [ref]$pattern)) { $pattern.Invoke() } else { clickGuiNativeButton $ok }
    }
    pressGuiEnterKey $Window
}

function closeGuiNativeMessage {
    # OK だけのメッセージの画面を、確実に閉じるまで閉じ続ける（もとは OS 標準のメッセージボックス用）。
    # ボタンへの BM_CLICK（clickGuiNativeButton）だけでは閉じないことがあるため、Enter キー（pressGuiEnterKey）も
    # 合わせて送り、閉じるまで両方を送り直す（写真を撮る道具が、実機で BM_CLICK だけでは閉じなかった場面があったため）
    param ($S, $Window, [string]$What, [int]$Timeout = ${guiDefaultTimeout})
    $key = getGuiKey $Window
    waitGui $S "$What が閉じる" $Timeout {
        try {
            pressGuiMessageOk $Window
        } catch { }
        Start-Sleep -Milliseconds 300
        !(@(getGuiOtherWindows $S) | Where-Object { (getGuiKey $_) -eq $key })
    } | Out-Null
}

function resizeGuiWindow {
    # 本体の窓の大きさを変える（TransformPattern.Resize）
    param ($S, [int]$Width, [int]$Height)
    $pattern = $S.Window.GetCurrentPattern([Windows.Automation.TransformPattern]::Pattern)
    $pattern.Resize($Width, $Height)
}

function clickGuiNativeButton {
    # パターンを持たない Win32 のボタンを、BM_CLICK で押す
    param ($Element)
    $handle = [IntPtr]$Element.Current.NativeWindowHandle
    if ($handle -eq [IntPtr]::Zero) { throw "ボタンの窓のハンドルが取れない（$($Element.Current.Name)）" }
    [void][TebunkoGuiNative]::PostMessage($handle, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero)
}

function setGuiNativeText {
    # パターンを持たない Win32 の欄の文字を、WM_SETTEXT で入れる
    param ($Element, [string]$Text)
    $handle = [IntPtr]$Element.Current.NativeWindowHandle
    if ($handle -eq [IntPtr]::Zero) { throw "欄の窓のハンドルが取れない" }
    [void][TebunkoGuiNative]::SendMessage($handle, 0x000C, [IntPtr]::Zero, $Text)
}

function findGuiFolderPicker {
    # OS のフォルダ選択の窓（クラス #32770 で、フォルダ名の欄 1152 を持つ。予備のダイアログは 1148）
    param ($S)
    foreach ($w in @(getGuiOtherWindows $S)) {
        if ($w.Current.ClassName -ne "#32770") { continue }
        if ((findGui $w -Id "1152") -or (findGui $w -Id "1148")) { return $w }
    }
    return $null
}

function useGuiFolderPicker {
    # OS のフォルダ選択を、開いて閉じるまで本物で動かす。Path を渡すとその欄に入れて［フォルダーの選択］（ボタン ID 1）、
    # 渡さないと［キャンセル］（ボタン ID 2）。ボタンと欄は言語に依らない ID で探す（ランナーは英語、手元は日本語）
    param ($S, [string]$Path = "")

    $picker = waitGui $S "OS のフォルダ選択" ${guiDefaultTimeout} { findGuiFolderPicker $S }
    if ($Path) {
        $edit = waitGui $S "フォルダ名の欄" ${guiDefaultTimeout} { $e = findGui $picker -Id "1152"; if (!$e) { $e = findGui $picker -Id "1148" }; $e }
        setGuiNativeText $edit $Path
        $button = findGui $picker -Id "1" -Type Pane
    } else {
        $button = findGui $picker -Id "2" -Type Pane
    }
    if (!$button) { throw "フォルダ選択のボタンが見つからない" }
    clickGuiNativeButton $button
    waitGuiWindowClosed $S $picker "OS のフォルダ選択"
}

function useGuiFileOpenPicker {
    # OS のファイルを開くダイアログ（OpenFileDialog。selectZipFile）を、開いて閉じるまで本物で動かす。
    # フォルダ選択と同じクラス（#32770）・ファイル名の欄（1148）・［開く］ボタン（1）を使う
    param ($S, [string]$Path)

    $picker = waitGui $S "OS のファイルを開くダイアログ" ${guiDefaultTimeout} { findGuiFolderPicker $S }
    $edit = waitGui $S "ファイル名の欄" ${guiDefaultTimeout} { findGui $picker -Id "1148" }
    setGuiNativeText $edit $Path
    $button = findGui $picker -Id "1" -Type Pane
    if (!$button) { throw "［開く］ボタンが見つからない" }
    clickGuiNativeButton $button
    waitGuiWindowClosed $S $picker "OS のファイルを開くダイアログ"
}

# ---- テストデータ ----

function newGuiSampleIndex {
    # 検索できるインデックス（本文インデックスのファイル）を、写した先のワークスペースに作る。Root は TSV の置き場所。
    # 元のファイル（見積.xlsx・議事録.docx）は実在しない（元のファイルが無い行の確かめに使う）。
    # 呼び出す側で tests\helpers\load.ps1 を読み込んでおく（newTsv・newContentIndexFiles・toIndexFileName）
    param ($Tool, [string]$Root, [string]$Name = "営業")

    $tsvRoot = Join-Path $Root "tsv_$Name"
    newTsv "$tsvRoot\$Name\見積.xlsx\$(toIndexFileName "見積")" @("品名`t数量`t単価", "", "りんご`t10`t100", "ABC`tabc")
    newTsv "$tsvRoot\$Name\議事録.docx\$(toIndexFileName "ページ001")" @("見積の方針", "単価は据え置き")
    [void](newContentIndexFiles $tsvRoot "$($Tool.Work)\store\content")
}

function findGuiAnywhere {
    # 本体・本体以外の窓（メニューを含む）のどこかにある部品
    param ($S, [string]$Id, [string]$Name, [string]$Type)

    $found = findGui $S.Window -Id $Id -Name $Name -Type $Type
    if ($found) { return $found }
    foreach ($w in @(getGuiOtherWindows $S)) {
        $found = findGui $w -Id $Id -Name $Name -Type $Type
        if ($found) { return $found }
    }
    return $null
}

function newGuiSourceFolder {
    # 元のフォルダ（取り込むファイル）。tests\testdata\office\ の .docx・.pptx（Office を使わずに直接読める）を、Copies 組ずつ写す。
    # .xlsx は Excel が要るので使わない。Broken を付けると、ZIP としては開けるが XML が壊れている .docx（Office を起動せずに失敗になる）も 1 つ置く。
    # ZIP でないファイル（旧形式・パスワード付きなど）は、Word・PowerPoint に回し直されて Office が動くので使わない
    param ([string]$Path, [int]$Copies = 1, [switch]$Broken)

    [void][IO.Directory]::CreateDirectory($Path)
    $office = Join-Path (getGuiRepoRoot) "tests\testdata\office"
    $files = @("$office\Word\基本.docx", "$office\Word\表.docx", "$office\PowerPoint\基本.pptx")
    for ($i = 1; $i -le $Copies; $i++) {
        foreach ($file in $files) {
            $suffix = if ($Copies -gt 1) { "_$i" } else { "" }
            $name = [IO.Path]::GetFileNameWithoutExtension($file) + $suffix + [IO.Path]::GetExtension($file)
            Copy-Item -LiteralPath $file -Destination (Join-Path $Path $name)
        }
    }
    if ($Broken) { newGuiBrokenDocx (Join-Path $Path "壊れた文書.docx") }
}

function newGuiBrokenDocx {
    # ZIP としては開けるが、本文の XML（word\document.xml）が壊れている .docx
    param ([string]$Path)

    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $entries = [ordered]@{
            "[Content_Types].xml" = '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
            "_rels/.rels"         = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
            "word/document.xml"   = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>途中で壊れた'
        }
        foreach ($name in $entries.Keys) {
            $entry = $zip.CreateEntry($name)
            $writer = New-Object IO.StreamWriter($entry.Open(), (New-Object Text.UTF8Encoding($false)))
            $writer.Write($entries[$name])
            $writer.Dispose()
        }
    } finally {
        $zip.Dispose()
    }
}

function getGuiGridRows {
    # 表（DataGrid）の行（DataItem）。列見出しは含めない
    param ($Grid)
    return @(findAllGui $Grid -Type DataItem)
}

function getGuiHitRows {
    # 検索結果の表（ResultGrid）の、ヒットの行（ファイルごとの見出しの行を除く）。
    # 見出しの行は AutomationProperties.Name をファイル名にし、セルの Text を持たない（FileHeaderRow のテンプレート）ため、
    # 中に Text が 1 つ以上ある行をヒットの行とする（読み上げの名前が場所の表示に変わっても壊れないようにする）
    param ($Grid)
    return @(getGuiGridRows $Grid | Where-Object { @(findAllGui $_ -Type Text).Count -gt 0 })
}

function getGuiRowTexts {
    # 行の中の文字（セルの Text）
    param ($Row)
    return @(findAllGui $Row -Type Text | ForEach-Object { $_.Current.Name })
}

function waitGuiButtonLike {
    # 表示の文字（1 行目の動作）がパターンに合うボタンが出るまで待つ。選択肢が 2 つ以上の確認ダイアログのボタンは、
    # 動作と補足を子の TextBlock 2 つに分けて持ち、ボタン自身の Name は空になる（newChoiceContent）。
    # そのため、ボタンの Name だけでなく、子の文字（1 行目）でも探す
    param ($S, $Root, [string]$Pattern, [int]$Timeout = ${guiDefaultTimeout})
    return waitGui $S "ボタン「$Pattern」" $Timeout {
        findAllGui $Root -Type Button | Where-Object {
            $_.Current.Name -like $Pattern -or ((@(findAllGui $_ -Type Text) | Select-Object -First 1).Current.Name -like $Pattern)
        } | Select-Object -First 1
    }
}

function clickGuiByNameLike {
    param ($S, $Root, [string]$Pattern)
    $button = waitGuiButtonLike $S $Root $Pattern
    invokeGui $S $button "［$Pattern］"
}

function answerGuiConfirm {
    # 確認ダイアログ（見出しの文字で探す）が出るのを待ち、選択肢を押して、閉じるまで待つ。
    # 「押す → 確認を待つ → 選択肢を押す → 閉じるのを待つ」の繰り返しをまとめたもの（トリガーの操作は呼び出し側で行う）。
    #   Like を付けると、選択肢は clickGuiByNameLike（1 行目の前方一致）で押す。押した後にダイアログが閉じない場合は使わない
    #   Guard は waitGuiWindow に渡す（時間に頼る場面で、先に終わってしまったことに早く気づかせるため）
    param ($S, [string]$What, [string]$Heading, [string]$Choice, [switch]$Like, [int]$Timeout = ${guiDefaultTimeout}, [scriptblock]$Guard = $null)

    $confirm = waitGuiWindow $S $What -Id "HeadingText" -Text $Heading -Timeout $Timeout -Guard $Guard
    if ($Like) { clickGuiByNameLike $S $confirm $Choice } else { clickGuiByName $S $confirm $Choice }
    waitGuiWindowClosed $S $confirm $What
}

function closeGuiMessage {
    # メッセージの画面（Text に文言が出ている窓）を待って、その文言を返し、［OK］で閉じる。
    # 自前の画面の［OK］は Invoke パターンで押す（OS 標準のメッセージボックスのときは、パターンが無いのでネイティブのクリックで押す）
    # Kind は、見出しの左のアイコンの名前（お知らせ・警告・エラー・確認）。ボタンは［OK］だけで、メッセージの画面の枠（見出しの部品）であることも確かめる
    param ($S, [string]$Text, [string]$What, [string]$Kind = "警告")
    $window = waitGuiWindow $S $What -Text $Text
    $found = @(getGuiTexts $window) -join " "
    # 窓の標題は、起動の経路（services.ps1 の setShellTitle）で渡されたツールの表示名
    if ($window.Current.Name -ne "tebunko") { throw "${What}: 窓の標題が「tebunko」でない（$($window.Current.Name)）" }
    $mark = findGui $window -Id "HeadingIcon"
    if (!$mark -or $mark.Current.Name -ne $Kind) { throw "${What}: 見出しのアイコンが「$Kind」でない（$(if ($mark) { $mark.Current.Name } else { 'アイコンなし' })）" }
    $buttonNames = @(findAllGui $window -Type Button | ForEach-Object { $_.Current.Name })
    if (($buttonNames -join ",") -ne "OK") { throw "${What}: ボタンが［OK］だけでない（$($buttonNames -join ',')）" }
    $button = waitGuiByName $S $window "OK"
    $pattern = $null
    if ($button.TryGetCurrentPattern([Windows.Automation.InvokePattern]::Pattern, [ref]$pattern)) { $pattern.Invoke() } else { clickGuiNativeButton $button }
    waitGuiWindowClosed $S $window $What
    return $found
}

function closeGuiWindowAsync {
    # 窓を閉じる操作（WindowPattern.Close）。閉じるときに確認のダイアログが出て戻らないことがあるので、別のスレッドから呼ぶ
    param ($S, $Window, [string]$What = "窓を閉じる")

    writeGuiCloseState $S $Window $What
    invokeGuiPatternAsync $S $Window "$What ができなかった" {
        param ($element)
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        $element.GetCurrentPattern([Windows.Automation.WindowPattern]::Pattern).Close()
    }
}

function startGuiIndexing {
    # ［インデックス管理］の［すべて更新］を押し、確認のダイアログで［更新を開始］を押して、取り込みを始める
    param ($S)

    clickGui $S $S.Window "IndexingButton" "［すべて更新］"
    $confirm = waitGuiWindow $S "取り込みの確認のダイアログ" -Id "StartButton" -Timeout ${guiIndexTimeout}
    clickGui $S $confirm "StartButton" "確認の［更新を開始］"
    waitGuiWindowClosed $S $confirm "取り込みの確認"
}

function testGuiVisible {
    # 部品が見えているか（隠れた部品も UI Automation が返すことがあるため、IsOffscreen まで見る）
    param ($Element)
    return [bool]($Element -and !$Element.Current.IsOffscreen)
}

function getGuiIndexingBannerText {
    # 更新の帯（IndexingProgressText）の文字。帯が隠れているときは空文字列（隠れた部品も返すことがあるので、見えているかは testGuiVisible で見る）
    param ($S)
    $e = findGui $S.Window -Id "IndexingProgressText"
    if ($e) { return [string]$e.Current.Name }
    return ""
}

function testGuiIndexing {
    # 取り込みの最中か（［更新中…］のボタンが出ている）
    param ($S)
    $button = findGui $S.Window -Id "IndexingButton"
    return ($button -and $button.Current.Name -eq "更新中…")
}

function invokeGuiStallQuery {
    # 止まりの測定の 1 回分の問い合わせ（measureGuiStall・measureGuiActionStall が使う）。画面の窓を探して Done を調べ、かかった秒を返す。
    # 画面のスレッドが仕事で塞がっていると、この UI オートメーションの問い合わせは返らずに待たされるため、かかった秒がそのまま止まって見えた時間になる。
    # 窓が見つかったら $S.Window に入れる。Seen は、画面の窓（起動中の表示を含む）が 1 つでも見えたか
    param ($S, [scriptblock]$Done, [object[]]$DoneArguments = @())

    $query = [Diagnostics.Stopwatch]::StartNew()
    $tops = @(getGuiTopWindows $S)
    $finished = $false
    if (!$S.Window) {
        foreach ($w in $tops) {
            if (findGui $w -Id "NavList") { $S.Window = $w; break }
        }
    }
    if ($S.Window) { $finished = [bool](& $Done @DoneArguments) }
    $query.Stop()
    return @{ Seconds = $query.Elapsed.TotalSeconds; Finished = $finished; Seen = ($tops.Count -gt 0) }
}

function measureGuiStall {
    # 画面を起動してから Done が真を返すまでの間に、画面が応答しなかった一番長い時間（秒）を測って返す（invokeGuiScene -NoWait の中で呼ぶ）。
    # 100ms ごとに、画面の窓を探して Done を調べる（問い合わせの中身は invokeGuiStallQuery）。
    # 数えるのは、窓が最初に出た問い合わせの次の回から（窓が出るまでの待ちと、その回の用意は起動の時間で、止まりではない）。
    # 全体は $Timeout 秒で打ち切り、例外にする。窓が見つかったら $S.Window に入れる
    param ($S, [scriptblock]$Done, [int]$Timeout = 120)

    $longest = 0.0
    $seen = $false
    $count = 0
    $total = [Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        if ($S.Process.HasExited) { throw "画面が終了した（終了コード $($S.Process.ExitCode)）。止まりの測定の途中" }
        $counted = $seen   # 窓が出た回の次の回から数える（窓が出た回は、起動と窓の用意の待ちを含むため）
        $result = invokeGuiStallQuery $S $Done
        if ($result.Seen) { $seen = $true }
        if ($counted) {
            $longest = [Math]::Max($longest, $result.Seconds)
            $count++
        }
        if ($result.Finished) { break }
        if ($total.Elapsed.TotalSeconds -gt $Timeout) { throw "止まりの測定の終わりの条件が $Timeout 秒以内に整わなかった" }
        Start-Sleep -Milliseconds 100
    }
    return @{ Longest = [Math]::Round($longest, 2); Total = [Math]::Round($total.Elapsed.TotalSeconds, 1); Queries = $count }
}

function startGuiPumpProbe {
    # 画面のスレッドが窓のメッセージに応えるまでの時間を、別のスレッドで 50ms ごとに測り続ける（何もしないメッセージ WM_NULL を送る）。
    # UI オートメーションの問い合わせは、測る側やほかの窓の都合でも待たされる。こちらは画面のスレッドが塞がったときだけ延びるので、
    # 問い合わせの待ちが画面の止まりかを見分けられる。戻り値を stopGuiPumpProbe に渡すと止めて、一番長い待ち（秒）を返す
    param ($S)

    $state = [hashtable]::Synchronized(@{ Stop = $false; Longest = 0.0; LongestAt = 0.0; Count = 0 })
    $shell = [powershell]::Create()
    [void]$shell.AddScript({
        param ($handle, $state)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $answer = [IntPtr]::Zero
        while (!$state.Stop) {
            $sent = $clock.Elapsed.TotalSeconds
            # 0x0000 = WM_NULL、0 = SMTO_NORMAL。60 秒で打ち切る
            [void][TebunkoGuiNative]::SendMessageTimeout([IntPtr]$handle, 0, [IntPtr]::Zero, [IntPtr]::Zero, 0, 60000, [ref]$answer)
            $seconds = $clock.Elapsed.TotalSeconds - $sent
            $state.Count++
            if ($seconds -gt $state.Longest) { $state.Longest = $seconds; $state.LongestAt = $sent }
            Start-Sleep -Milliseconds 50
        }
    }).AddArgument([int]$S.Window.Current.NativeWindowHandle).AddArgument($state)
    return @{ Shell = $shell; Result = $shell.BeginInvoke(); State = $state }
}

function stopGuiPumpProbe {
    # startGuiPumpProbe を止め、一番長い待ち（Longest 秒）・それを送った時刻（LongestAt 秒）・送った回数（Count）を返す
    param ($Probe)

    $Probe.State.Stop = $true
    try { [void]$Probe.Shell.EndInvoke($Probe.Result) } finally { $Probe.Shell.Dispose() }
    return @{ Longest = [Math]::Round($Probe.State.Longest, 2); LongestAt = [Math]::Round($Probe.State.LongestAt, 1); Count = $Probe.State.Count }
}

function measureGuiActionStall {
    # 起動済みの画面（$S.Window がある）への操作 1 回のあとの、画面が応答しなかった一番長い時間（秒）を測って返す（invokeGuiScene の中で呼ぶ）。
    # Action は別のスレッド（ランスペース）から出す（画面のスレッドが塞がっても、測る側が待たされないため。closeGuiWindowAsync と同じ形）。
    # Action には $Argument（UI オートメーションの部品など）が 1 つ渡る。Action の中は、その場で Add-Type 済みの UIAutomationClient の型だけを使い、
    # このファイルの関数は使えない。$null なら操作は出さず、Done が真になるまでの止まりを測る。
    # Done は、操作が戻ったか（真偽）を引数に取れる。真を返したあとも $Settle 秒は問い合わせを続け、遅れて走る処理の止まりも拾う。
    # 数え方は measureGuiStall と同じ（1 回の問い合わせの時間 = 止まって見えた時間。戻り値 Longest・Total・Queries）。$Timeout 秒で打ち切り、例外にする。
    # LongestAt は一番長い問い合わせを始めた時刻（秒）、Pump は窓のメッセージの待ち（stopGuiPumpProbe の値）
    param ($S, [scriptblock]$Action, [scriptblock]$Done, $Argument = $null, [double]$Settle = 0, [int]$Timeout = 120)

    $shell = $null
    $longest = 0.0
    $longestAt = 0.0
    $count = 0
    $settleStart = $null
    # 窓のメッセージの見張りは、操作を出す前に始めて動き出すのを待つ。操作のあとに用意すると、用意の間に操作が終わり、止まりを測り落とす
    $probe = startGuiPumpProbe $S
    try {
        $ready = [Diagnostics.Stopwatch]::StartNew()
        while ($probe.State.Count -eq 0 -and $ready.Elapsed.TotalSeconds -lt 10) { Start-Sleep -Milliseconds 10 }
        $total = [Diagnostics.Stopwatch]::StartNew()
        if ($Action) {
            $shell = [powershell]::Create()
            $shell.RunspacePool = $S.Pool
            $wrapper = 'param ($element, $body) Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes; & ([scriptblock]::Create($body)) $element'
            [void]$shell.AddScript($wrapper).AddArgument($Argument).AddArgument($Action.ToString())
            $handle = $shell.BeginInvoke()
            [void]$S.Async.Add(@{ Shell = $shell; Result = $handle })
        }
        while ($true) {
            if ($S.Process.HasExited) { throw "画面が終了した（終了コード $($S.Process.ExitCode)）。止まりの測定の途中" }
            $actionDone = (!$shell -or $handle.IsCompleted)
            if ($shell -and $handle.IsCompleted -and $shell.HadErrors) { break }   # 操作が例外で終わった。下の EndInvoke で原因の文言で落とす（終わりの条件を待たない）
            $asked = $total.Elapsed.TotalSeconds
            $result = invokeGuiStallQuery $S $Done @($actionDone)
            if ($result.Seconds -gt $longest) { $longest = $result.Seconds; $longestAt = $asked }
            $count++
            if ($result.Finished -and $null -eq $settleStart) { $settleStart = [Diagnostics.Stopwatch]::StartNew() }
            if ($null -ne $settleStart -and $settleStart.Elapsed.TotalSeconds -ge $Settle) { break }
            if ($total.Elapsed.TotalSeconds -gt $Timeout) { throw "止まりの測定の終わりの条件が $Timeout 秒以内に整わなかった" }
            Start-Sleep -Milliseconds 100
        }
    } finally {
        $pump = stopGuiPumpProbe $probe
    }
    if ($shell -and $handle.IsCompleted) {
        try { [void]$shell.EndInvoke($handle) } catch { throw "操作が出せなかった: $($_.Exception.InnerException.Message)" }
        if ($shell.HadErrors) { throw "操作が出せなかった: $($shell.Streams.Error | Select-Object -First 1)" }
    }
    return @{ Longest = [Math]::Round($longest, 2); Total = [Math]::Round($total.Elapsed.TotalSeconds, 1); Queries = $count; LongestAt = [Math]::Round($longestAt, 1); Pump = $pump }
}

function getGuiTraceCount {
    # 起動した画面（startGui の Trace で記録を入れたもの）が書いた処理の記録（ワークスペースの trace\<起点>_<PID>_<スレッド>.tsv）のうち、
    # 区分が Category で、名前が Text で始まる行の数。記録は操作の終わりにまとめて書かれるので、操作が終わったかを、表の行をたどらずに見分けられる
    # （measureGuiActionStall の Done から呼ぶ）。書いている最中でも読めるよう、共有を許して開く。読めないファイルは数えない
    param ($S, [string]$Category, [string]$Text)

    $dir = Join-Path $S.Tool.Work "trace"
    if (!(Test-Path -LiteralPath $dir)) { return 0 }
    $count = 0
    foreach ($file in @(Get-ChildItem -LiteralPath $dir -Filter "*_$($S.Process.Id)_*.tsv" -File)) {
        try {
            $stream = New-Object IO.FileStream($file.FullName, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::ReadWrite)
            # 変数の名前は大文字・小文字を区別しないので、引数の $Text と別の名前にする
            try { $content = (New-Object IO.StreamReader($stream, [Text.Encoding]::UTF8)).ReadToEnd() } finally { $stream.Dispose() }
        } catch {
            Write-Verbose "処理の記録を読めなかった（次の問い合わせで読み直す）: $($_.Exception.Message)"
            continue
        }
        foreach ($line in ($content -split "\r?\n")) {
            $cells = $line -split "`t"
            if ($cells.Count -ge 5 -and $cells[2] -eq $Category -and $cells[3].StartsWith($Text)) { $count++ }
        }
    }
    return $count
}

function findGuiResultHeader {
    # 結果の表（ResultGrid）の、ファイルの見出しの行（AutomationProperties.Name がファイル名）を探す。
    # 表は仮想化され、画面に出ていない行は UI オートメーションの木に無い（ランナーの画面は 1024×768 前後で、出る行が少ない）。
    # 見つからなければ、表を上から 10% ずつスクロールしながら探す
    param ($S, [string]$Name)

    $grid = findGui $S.Window -Id "ResultGrid"
    $row = findGui $grid -Name $Name -Type DataItem
    if ($row) { return $row }
    $scroll = $grid.GetCurrentPattern([Windows.Automation.ScrollPattern]::Pattern)
    foreach ($percent in 0..10) {
        $scroll.SetScrollPercent([Windows.Automation.ScrollPattern]::NoScroll, $percent * 10)
        Start-Sleep -Milliseconds 300   # スクロールしたあと、行が作られて木に出るのを少し待つ
        $row = findGui $grid -Name $Name -Type DataItem
        if ($row) { return $row }
    }
    throw "結果の表に見出し「$Name」が無い"
}
