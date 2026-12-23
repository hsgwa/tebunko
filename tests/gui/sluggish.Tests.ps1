# 画面のもっさりの場面（nightly の計測）: ヒットのあるファイルが多い形・1 ファイルのヒットが多い形で、操作 1 回の画面の止まりと、処理の記録の内訳を測る。
# タグは GuiPerf だけ（Gui を付けない。両方付けると -Tag GuiPerf で Gui の除外が勝って 0 件になる。gui-smoke の 30 分にも収まらない）。
# 流すのは gui.yml の gui-perf（5 本並べる）。合否の上限は置かず、値を JSON に残すだけ（落ちるのは、待ち切れ・画面の終了などの機能の失敗だけ）。
# 1 場面 = 1 回の起動で、検索は 1 回。止まりは measureGuiActionStall（UI オートメーションの問い合わせが待たされた時間）、
# 終わりの見分けは、要約欄を 1 回だけ探して読むか、処理の記録（TEBUNKO_TRACE）の終わりの区切りで行い、表の行はたどらない。
# 内訳は閉じたあとに記録から作る（tools\perf\summarize_gui_perf.ps1 の getGuiPerfBreakdown）。詳細は docs\design\testing\gui-smoke.md「画面のもっさりの場面」。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$PSScriptRoot\gui_helpers.ps1"
    . "$PSScriptRoot\..\..\tools\perf\read_trace.ps1"
    . "$PSScriptRoot\..\..\tools\perf\summarize_gui_perf.ps1"

    # 記録に入れる区分（結果の表・検索の流し込み・書き出し・全選択）
    $script:perfTrace = "search,result,export,target"
    $script:perfWord = "試験の語"
    # 結果の JSON の置き場と、回の番号（gui.yml の matrix）
    $script:perfOut = $(if ($env:TEBUNKO_GUI_PERF_OUT) { $env:TEBUNKO_GUI_PERF_OUT } else { Join-Path (getGuiRepoRoot) "work\test\gui-perf" })
    $script:perfRun = $(if ($env:TEBUNKO_GUI_PERF_RUN) { $env:TEBUNKO_GUI_PERF_RUN } else { "local" })

    function startGuiPerf {
        param ($Tool, [int]$Order)
        return (startGui $Tool ("GuiPerf{0:00}" -f $Order) -Trace $script:perfTrace)
    }

    function openGuiPerfSearch {
        # ［検索］のタブで語を入れ、［検索］が押せるまで待つ（押さない）。測る間に読む部品（ボタン・要約欄）を 1 回だけ探して返す
        param ($S)
        selectGuiTab $S "SearchTab" "WordBox"
        setGuiText $S (findGui $S.Window -Id "WordBox") $script:perfWord
        $button = findGui $S.Window -Id "SearchButton"
        waitGuiEnabled $S $button "検索"
        return @{ Button = $button; Summary = (findGui $S.Window -Id "SummaryText") }
    }

    function waitGuiPerfSearchDone {
        # 要約欄が終わりの文（Done。-like の形）になるまで待つ。120 秒動かないか、300 秒で終わらなければ止まったとみなす（S13 D と同じ）
        param ($S, $Summary, [string]$Done)
        $clock = [Diagnostics.Stopwatch]::StartNew()
        $lastText = ""
        $lastChange = [Diagnostics.Stopwatch]::StartNew()
        while ($true) {
            if ($S.Process.HasExited) { throw "検索の途中で画面が終了した（終了コード $($S.Process.ExitCode)）" }
            $text = getGuiText $Summary
            if ($text -like $Done) { return }
            if ($text -ne $lastText) { $lastText = $text; $lastChange.Restart() }
            if ($lastChange.Elapsed.TotalSeconds -ge 120 -or $clock.Elapsed.TotalSeconds -ge 300) {
                throw ("検索が終わらなかった（{0} 秒。要約欄は {1} 秒動かず、最後の文: 「{2}」）" -f [Math]::Round($clock.Elapsed.TotalSeconds), [Math]::Round($lastChange.Elapsed.TotalSeconds), $text)
            }
            Start-Sleep -Milliseconds 500
        }
    }

    function invokeGuiPerfSearch {
        # 検索して終わるまで待つ（測らない）。要約欄の部品を返す
        param ($S, [string]$Done)
        setGuiStep $S "検索して終わるまで待つ"
        $search = openGuiPerfSearch $S
        invokeGui $S $search.Button "［検索］"
        waitGuiPerfSearchDone $S $search.Summary $Done
        return $search.Summary
    }

    function measureGuiPerfInvoke {
        # 部品を Invoke パターンで押し、Done が真になるまでの止まりを測る
        param ($S, $Element, [scriptblock]$Done, [double]$Settle = 0)
        return (measureGuiActionStall $S -Argument $Element -Timeout 300 -Settle $Settle -Action {
            param ($element)
            $element.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
        } -Done $Done)
    }

    function measureGuiPerfKey {
        # 窓に修飾キーなしのキーを送り（WM_KEYDOWN・WM_KEYUP）、Done が真になるまでの止まりを測る。キーはフォーカスのある部品に届く
        param ($S, [int]$VirtualKey, [scriptblock]$Done)
        $target = @{ Handle = [int]$S.Window.Current.NativeWindowHandle; Key = $VirtualKey }
        return (measureGuiActionStall $S -Argument $target -Timeout 300 -Action {
            param ($target)
            [void][TebunkoGuiNative]::PostMessage([IntPtr]$target.Handle, 0x0100, [IntPtr]$target.Key, [IntPtr]0)
            [void][TebunkoGuiNative]::PostMessage([IntPtr]$target.Handle, 0x0101, [IntPtr]$target.Key, [IntPtr]0)
        } -Done $Done)
    }

    function getGuiPerfCpu {
        try { return ([string](Get-CimInstance Win32_Processor -ErrorAction Stop | Select-Object -First 1).Name).Trim() } catch { return "不明（$($_.Exception.Message)）" }
    }

    function saveGuiPerfScene {
        # 場面 1 つ分の結果（止まり・そろうまで・記録の内訳・CPU の型）を JSON に書き、出力にも 1 行出す。記録は閉じたあとに読む
        param ($S, [hashtable]$Scene, $Stall, [hashtable]$Extra = @{})
        $rows = @(readTraceRows (Join-Path $S.Tool.Work "trace") "" $S.Process.Id)
        $breakdown = @()
        if ($Scene.Start) { $breakdown = @(getGuiPerfBreakdown $rows $Scene.Start $(if ($Scene.Occurrence) { $Scene.Occurrence } else { 1 })) }
        $record = [ordered]@{ Run = $script:perfRun; Cpu = (getGuiPerfCpu); Order = $Scene.Order; Scene = $Scene.Name; Kind = [string]$Scene.Kind
            Longest = $Stall.Longest; Total = $Stall.Total; Queries = $Stall.Queries; LongestAt = $Stall.LongestAt; Pump = $Stall.Pump; Breakdown = $breakdown }
        foreach ($key in $Extra.Keys) { $record[$key] = $Extra[$key] }
        [void][IO.Directory]::CreateDirectory($script:perfOut)
        $path = Join-Path $script:perfOut ("{0}_{1:00}.json" -f $script:perfRun, $Scene.Order)
        [IO.File]::WriteAllText($path, (ConvertTo-Json -InputObject $record -Depth 6), (New-Object Text.UTF8Encoding($false)))
        Write-Host ("{0:00} {1}: 最長停止 {2} 秒・そろうまで {3} 秒（問い合わせ {4} 回・内訳の区切り {5}）" -f $Scene.Order, $Scene.Name, $Stall.Longest, $Stall.Total, $Stall.Queries, $breakdown.Count)
        return $rows
    }

    function invokeGuiPerfDuringSearch {
        # 検索を押し、要約欄に検索中の件数が出たら（流し込みの途中で）、FindTarget が返す部品（列見出し・［すべて開く］）を押す。
        # 検索を押してから検索の終わり（要約欄の終わりの文と、表の作り直しの終わりの記録。要約の文は表より先に出る）までの止まりを測る。押した区切り（MarkStart）が総数より前だったかも JSON に残す
        param ([hashtable]$Scene, [scriptblock]$FindTarget, [string]$MarkStart)
        $S = startGuiPerf $script:tool $Scene.Order
        invokeGuiScene $S {
            $search = openGuiPerfSearch $S
            $target = @{ Search = $search.Button; Summary = $search.Summary; Target = (& $FindTarget $S) }
            setGuiStep $S "検索 → 流し込みの途中で押す → 検索の終わりまでの止まりを測る"
            $stall = measureGuiActionStall $S -Argument $target -Timeout 300 -Action {
                param ($e)
                $e.Search.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
                $clock = [Diagnostics.Stopwatch]::StartNew()
                while ($e.Summary.Current.Name -notmatch '^検索中…\s*該当 [1-9]') {
                    if ($clock.Elapsed.TotalSeconds -gt 240) { throw "検索中の件数が出なかった（最後の文: $($e.Summary.Current.Name)）" }
                    Start-Sleep -Milliseconds 100
                }
                $e.Target.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
            } -Done { param ($actionDone) $actionDone -and ((getGuiText $search.Summary) -like $script:doneText) -and (getGuiTraceCount $S "result" "表の描画: 手が空いた（検索の終わり") -ge 1 }
            closeGui $S
            $rows = @(readTraceRows (Join-Path $S.Tool.Work "trace") "" $S.Process.Id)
            $pressed = @($rows | Where-Object { $_.Name.StartsWith($MarkStart) } | Sort-Object ElapsedMs | Select-Object -First 1)
            $finished = @($rows | Where-Object { $_.Name.StartsWith("画面: 総数") } | Select-Object -First 1)
            $during = ($pressed.Count -gt 0 -and $finished.Count -gt 0 -and $pressed[0].ElapsedMs -lt $finished[0].ElapsedMs)
            if (!$during) { Write-Host "注意: 押した操作が検索の途中に入らなかった（検索が先に終わった、または押した区切りが記録に無い）" }
            [void](saveGuiPerfScene $S $Scene $stall @{ DuringSearch = $during })
        }
    }

    function invokeGuiPerfSortCopy {
        # 18 の操作（measureGuiActionStall の Action。別のランスペースで動き、このファイルの関数は使えない）。
        # 列見出しで並べ替え（戻るのは並べ替えの後）→ 直後にヒットの行（中に Text がある行）を選ぶ → メニューキーで右クリックのメニューを開く →［選んだ行をコピー］
        param ($e)
        $ae = [Windows.Automation.AutomationElement]
        $typeOf = { param ($name) New-Object Windows.Automation.PropertyCondition($ae::ControlTypeProperty, [Windows.Automation.ControlType]::$name) }
        $e.Header.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
        $row = $null
        foreach ($candidate in $e.Grid.FindAll("Descendants", (& $typeOf "DataItem"))) {
            if ($candidate.FindFirst("Descendants", (& $typeOf "Text"))) { $row = $candidate; break }
        }
        if (!$row) { throw "並べ替えのあと、結果の表にヒットの行が無かった" }
        $row.GetCurrentPattern([Windows.Automation.SelectionItemPattern]::Pattern).Select()
        $e.Grid.SetFocus()   # 行（DataGridRow）はフォーカスを受けない。表に移せば、キーは選んだ行に効く
        [void][TebunkoGuiNative]::PostMessage([IntPtr]$e.Handle, 0x0100, [IntPtr]0x5D, [IntPtr]0)
        [void][TebunkoGuiNative]::PostMessage([IntPtr]$e.Handle, 0x0101, [IntPtr]0x5D, [IntPtr]0)
        $menuItem = New-Object Windows.Automation.AndCondition((& $typeOf "MenuItem"), (New-Object Windows.Automation.PropertyCondition($ae::NameProperty, "選んだ行をコピー")))
        $clock = [Diagnostics.Stopwatch]::StartNew()
        while ($true) {
            foreach ($window in $ae::RootElement.FindAll("Children", (New-Object Windows.Automation.PropertyCondition($ae::ProcessIdProperty, $e.Pid)))) {
                $item = $window.FindFirst("Descendants", $menuItem)
                if ($item) { $item.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke(); return }
            }
            if ($clock.Elapsed.TotalSeconds -gt 60) { throw "右クリックのメニューに［選んだ行をコピー］が出なかった" }
            Start-Sleep -Milliseconds 100
        }
    }

    function newGuiPerfTool {
        # ワークスペースの本文インデックスを、TSV（Files: @{ Index; File; Lines }）から作り、インデックスを設定に並べる。設定（検索の上限なし）を返す
        param ([string]$Dir, [object[]]$Files)
        $tool = newGuiTool $Dir
        $tsvRoot = Join-Path $Dir "tsv"
        foreach ($f in $Files) {
            $lines = @("品名`t数") + @(1..$f.Lines | ForEach-Object { "$($script:perfWord)`t$_" })
            newTsv "$tsvRoot\$($f.Index)\$($f.File)\$(toIndexFileName "Sheet1")" $lines
        }
        [void](newContentIndexFiles $tsvRoot "$($tool.Work)\store\content")
        $folders = @($Files | ForEach-Object { $_.Index } | Select-Object -Unique | ForEach-Object {
            @{ name = $_; path = (Join-Path $Dir "元のフォルダ\$_"); enabled = $true } })
        $config = readGuiConfig $tool
        $config | Add-Member -NotePropertyName targetFolders -NotePropertyValue $folders -Force
        $config | Add-Member -NotePropertyName searchLimit -NotePropertyValue 0 -Force
        return @{ Tool = $tool; Config = $config }
    }
}

# ファイルが多い形（S13 と同じ作り方）。インデックス 500 件 × 同じ語を 1 行だけ含むファイル 19 件 = 9,500 ファイル。
# 手元で動きだけを確かめるときは TEBUNKO_GUI_PERF_INDEXES で件数を減らす（値を比べるのは CI の既定の件数だけ）
Describe "画面のもっさりの場面: ヒットのあるファイルが多い" -Tag GuiPerf {
    BeforeAll {
        $script:envBefore = getGuiEnvSnapshot
        $indexCount = $(if ($env:TEBUNKO_GUI_PERF_INDEXES) { [int]$env:TEBUNKO_GUI_PERF_INDEXES } else { 500 })
        $script:files = $indexCount * 19
        $list = foreach ($i in 1..$indexCount) {
            foreach ($j in 1..19) { @{ Index = ("インデックス{0:000}" -f $i); File = ("見積{0:000}{1:000}.xlsx" -f $i, $j); Lines = 1 } }
        }
        $data = newGuiPerfTool (Join-Path $TestDrive "files") @($list)
        $script:tool = $data.Tool
        $script:baseConfig = $data.Config
        $script:indexCount = $indexCount
        $n = $script:files.ToString("N0")
        $script:doneText = "一致 $n 件（$n ファイル）*"
    }

    BeforeEach {
        # 検索対象の外し方などが設定に残らないよう、場面ごとに最初の設定に戻す
        writeGuiConfig $script:tool.Dir $script:baseConfig
    }

    It "01 検索（流し込み）" {
        $scene = @{ Order = 1; Name = "ファイルが多い: 検索（流し込み）"; Kind = "流し込み"; Start = "画面: 送り" }
        $S = startGuiPerf $script:tool $scene.Order
        invokeGuiScene $S {
            $search = openGuiPerfSearch $S
            setGuiStep $S "検索の止まりを測る"
            $stall = measureGuiPerfInvoke $S $search.Button { (getGuiText $search.Summary) -like $script:doneText }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "02 並べ替え（［場所］の列見出し）" {
        $scene = @{ Order = 2; Name = "ファイルが多い: 並べ替え（［場所］の列見出し）"; Kind = "並べ替え"; Start = "並べ替え: 始め" }
        $S = startGuiPerf $script:tool $scene.Order
        invokeGuiScene $S {
            [void](invokeGuiPerfSearch $S $script:doneText)
            $header = findGui (findGui $S.Window -Id "ResultGrid") -Name "場所" -Type HeaderItem
            setGuiStep $S "並べ替えの止まりを測る"
            $stall = measureGuiPerfInvoke $S $header { (getGuiTraceCount $S "result" "並べ替え: 終わり") -ge 1 }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "03 ［すべて開く］・04 ［すべて折りたたむ］" {
        $open = @{ Order = 3; Name = "ファイルが多い: ［すべて開く］"; Kind = "すべて開く"; Start = "すべて開く・折りたたむ: 始め" }
        $close = @{ Order = 4; Name = "ファイルが多い: ［すべて折りたたむ］（開いたあと）"; Start = "すべて開く・折りたたむ: 始め"; Occurrence = 2 }
        $S = startGuiPerf $script:tool $open.Order
        invokeGuiScene $S {
            [void](invokeGuiPerfSearch $S $script:doneText)
            # 2 つのボタンは開く前に探しておく（9,500 件を開いた後に窓から探すと、表の要素までたどって探せないことがある）
            $expandButton = findGui $S.Window -Id "ExpandAllButton"
            $collapseButton = findGui $S.Window -Id "CollapseAllButton"
            setGuiStep $S "［すべて開く］の止まりを測る"
            $stallOpen = measureGuiPerfInvoke $S $expandButton { (getGuiTraceCount $S "result" "表の描画: 手が空いた（すべて開く") -ge 1 }
            # 記録は操作の終わりに書かれているので、閉じる前でも読める（後ろの操作が落ちても、開く分の値は残す）
            [void](saveGuiPerfScene $S $open $stallOpen)
            setGuiStep $S "［すべて折りたたむ］の止まりを測る"
            $stallClose = measureGuiPerfInvoke $S $collapseButton { (getGuiTraceCount $S "result" "表の描画: 手が空いた（すべて開く") -ge 2 }
            closeGui $S
            [void](saveGuiPerfScene $S $close $stallClose)
        }
    }

    It "05 絞り込みに 1 文字・06 絞り込みを空にする" {
        $type = @{ Order = 5; Name = "ファイルが多い: 絞り込みに 1 文字" }
        $clear = @{ Order = 6; Name = "ファイルが多い: 絞り込みを空にする（0 件から全部へ）" }
        $S = startGuiPerf $script:tool $type.Order
        invokeGuiScene $S {
            $summary = invokeGuiPerfSearch $S $script:doneText
            $box = findGui $S.Window -Id "FilterBox"
            $n = $script:files.ToString("N0")
            setGuiStep $S "絞り込みに 1 文字打つ止まりを測る"
            $stallType = measureGuiActionStall $S -Argument $box -Timeout 300 -Action {
                param ($element)
                $element.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern).SetValue("＃")
            } -Done { (getGuiText $summary) -eq "一致 $n 件中 0 件を表示" }
            setGuiStep $S "絞り込み欄を空にする止まりを測る"
            $stallClear = measureGuiActionStall $S -Argument $box -Timeout 300 -Action {
                param ($element)
                $element.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern).SetValue("")
            } -Done { (getGuiText $summary) -like $script:doneText }
            closeGui $S
            [void](saveGuiPerfScene $S $type $stallType)
            [void](saveGuiPerfScene $S $clear $stallClear)
        }
    }

    It "07 出力（CSV）" {
        $scene = @{ Order = 7; Name = "ファイルが多い: 出力（CSV）"; Kind = "出力"; Start = "出力の準備: 始め" }
        $S = startGuiPerf $script:tool $scene.Order
        invokeGuiScene $S {
            [void](invokeGuiPerfSearch $S $script:doneText)
            setGuiStep $S "［出力］の［▾］で CSV の項目を出す"
            clickGui $S $S.Window "ExportMenuButton" "［出力］の［▾］"
            $item = waitGui $S "メニューの CSV の項目" ${guiDefaultTimeout} {
                @(getGuiOtherWindows $S | ForEach-Object { findGui $_ -Name "CSV (.csv)" -Type MenuItem }) | Select-Object -First 1
            }
            # 出力が終わると、画面がメモ帳で開く。止めるのは、押す前に無かったプロセスのうち、窓の題名が出力のファイル名のものだけ
            $pidsBefore = @(Get-Process -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
            setGuiStep $S "出力の止まりを測る"
            $stall = measureGuiPerfInvoke $S $item { (getGuiTraceCount $S "export" "司令: 終わり") -ge 1 } -Settle 1.5
            setGuiStep $S "出力のファイルを開いたメモ帳を探す"
            $clock = [Diagnostics.Stopwatch]::StartNew()
            while ($clock.Elapsed.TotalSeconds -lt 10) {
                $opened = @(Get-Process -ErrorAction SilentlyContinue | Where-Object { ($pidsBefore -notcontains $_.Id) -and ($_.MainWindowTitle -like "*検索結果_*") })
                if ($opened.Count -gt 0) { foreach ($p in $opened) { $S.Extra += $p }; break }
                Start-Sleep -Milliseconds 200
            }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "16 並べ替えてから検索（検索の途中で並べ替える）" {
        $scene = @{ Order = 16; Name = "ファイルが多い: 並べ替えてから検索（流し込みの途中で並べ替え、終わりまで）"; Start = "画面: 送り" }
        invokeGuiPerfDuringSearch $scene { param ($S) findGui (findGui $S.Window -Id "ResultGrid") -Name "場所" -Type HeaderItem } "並べ替え: 始め"
    }

    It "17 ［すべて開く］を押してから検索（検索の途中で押す）" {
        $scene = @{ Order = 17; Name = "ファイルが多い: ［すべて開く］を押してから検索（流し込みの途中で押し、終わりまで）"; Start = "画面: 送り" }
        invokeGuiPerfDuringSearch $scene { param ($S) findGui $S.Window -Id "ExpandAllButton" } "すべて開く・折りたたむ: 始め"
    }

    It "18 並べ替えの直後に行を選んでコピーする" {
        $scene = @{ Order = 18; Name = "ファイルが多い: 並べ替えの直後に行を選んでコピー（右クリックのメニュー）"; Start = "並べ替え: 始め" }
        $S = startGuiPerf $script:tool $scene.Order
        invokeGuiScene $S {
            [void](invokeGuiPerfSearch $S $script:doneText)
            setGuiStep $S "先頭の見出しを開く（ヒットの行を表に出す）"
            $grid = findGui $S.Window -Id "ResultGrid"
            $first = @(getGuiGridRows $grid)[0]
            selectGui $first
            $grid.SetFocus()   # 行はフォーカスを受けないので、表に移す（Enter は表の PreviewKeyDown が選んだ行に効かせる）
            pressGuiKey $S.Window 0x0D
            waitGui $S "見出しが開く" ${guiDefaultTimeout} { (getGuiTraceCount $S "result" "見出しの開閉: 終わり") -ge 1 } | Out-Null
            $target = @{ Header = (findGui $grid -Name "場所" -Type HeaderItem); Grid = $grid; Pid = $S.Process.Id; Handle = [int]$S.Window.Current.NativeWindowHandle }
            setGuiStep $S "並べ替え → 行を選ぶ → メニューのコピーの止まりを測る"
            $stall = measureGuiActionStall $S -Argument $target -Timeout 300 -Action ${function:invokeGuiPerfSortCopy} -Done { (getGuiTraceCount $S "result" "コピー: 終わり") -ge 1 }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "08 検索対象のツリーの［解除］" {
        $scene = @{ Order = 8; Name = "ファイルが多い: 検索対象のツリーの［解除］"; Start = "ツリーの全選択: 始め" }
        $S = startGuiPerf $script:tool $scene.Order
        invokeGuiScene $S {
            selectGuiTab $S "SearchTab" "IndexTree"
            waitGui $S "検索対象の数" ${guiDefaultTimeout} {
                (getGuiText (findGui $S.Window -Id "TargetCountText")) -eq "検索対象 $($script:indexCount) / $($script:indexCount)"
            } | Out-Null
            setGuiStep $S "［解除］の止まりを測る"
            $stall = measureGuiPerfInvoke $S (findGui $S.Window -Id "UncheckAllIndexButton") { (getGuiTraceCount $S "target" "ツリーの全選択: 終わり") -ge 1 }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "09 インデックス一覧の見出しの全選択" {
        $scene = @{ Order = 9; Name = "ファイルが多い: インデックス一覧の見出しの全選択"; Start = "一覧の全選択: 始め" }
        $S = startGuiPerf $script:tool $scene.Order
        invokeGuiScene $S {
            selectGuiTab $S "IndexTab" "IndexGrid"
            waitGui $S "登録のフォルダ数" ${guiDefaultTimeout} { (getGuiText (findGui $S.Window -Id "IndexFooterFolders")) -like "*$($script:indexCount)*" } | Out-Null
            # 部品の TogglePattern は Click を起こさないので、フォーカスを移して Space を送る（S13 A と同じ）
            (findGui $S.Window -Id "SelectAllCheckBox").SetFocus()
            setGuiStep $S "全選択の止まりを測る"
            $stall = measureGuiPerfKey $S 0x20 { (getGuiTraceCount $S "target" "一覧の全選択: 終わり") -ge 1 }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "利用者の環境に触っていない（Office のプロセスの数も変わらない）" {
        compareGuiEnvSnapshot $script:envBefore (getGuiEnvSnapshot) | Should -BeNullOrEmpty
    }
}

# 1 ファイルのヒットが多い形。インデックス 20 件 × 1 ファイル × 500 行に、999・1,000・1,001・2,500 行のファイルを 1 つずつ（別のインデックス）足す。
# 1 ファイルの行の上限（groupRowLimit 1,000）の前後で、「続き」の行の有無が分かれる
Describe "画面のもっさりの場面: 1 ファイルのヒットが多い" -Tag GuiPerf {
    BeforeAll {
        $script:envBefore = getGuiEnvSnapshot
        # 開く見出しが表の上のほうに並ぶよう、行の数の違うファイルのインデックスを先（01〜04）に置く（表は仮想化され、ランナーの画面では出る行が少ない）
        $list = @()
        $i = 1
        foreach ($lines in 999, 1000, 1001, 2500) {
            $list += @{ Index = ("インデックス{0:00}" -f $i); File = ("行{0:0000}.xlsx" -f $lines); Lines = $lines }
            $i++
        }
        foreach ($j in 1..20) { $list += @{ Index = ("インデックス{0:00}" -f ($j + 4)); File = ("行0500_{0:00}.xlsx" -f $j); Lines = 500 } }
        $data = newGuiPerfTool (Join-Path $TestDrive "hits") $list
        $script:tool = $data.Tool
        writeGuiConfig $script:tool.Dir $data.Config
        $hits = (($list | ForEach-Object { $_.Lines }) | Measure-Object -Sum).Sum
        $script:doneText = "一致 $(([int]$hits).ToString('N0')) 件（$($list.Count) ファイル）*"
    }

    It "10 検索（流し込み）" {
        $scene = @{ Order = 10; Name = "ヒットが多い: 検索（流し込み）"; Kind = "流し込み"; Start = "画面: 送り" }
        $S = startGuiPerf $script:tool $scene.Order
        invokeGuiScene $S {
            $search = openGuiPerfSearch $S
            setGuiStep $S "検索の止まりを測る"
            $stall = measureGuiPerfInvoke $S $search.Button { (getGuiText $search.Summary) -like $script:doneText }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "<order> 見出しを開く（<lines> 行）" -TestCases @(
        @{ Order = 11; Lines = "500"; File = "行0500_01.xlsx" }
        @{ Order = 12; Lines = "999"; File = "行0999.xlsx" }
        @{ Order = 13; Lines = "1,000"; File = "行1000.xlsx" }
        @{ Order = 14; Lines = "1,001"; File = "行1001.xlsx" }
        @{ Order = 15; Lines = "2,500"; File = "行2500.xlsx" }
    ) {
        $scene = @{ Order = $Order; Name = "ヒットが多い: 見出しを開く（$Lines 行）"; Kind = "見出しを開く"; Start = "見出しの開閉: 始め" }
        $S = startGuiPerf $script:tool $Order
        invokeGuiScene $S {
            [void](invokeGuiPerfSearch $S $script:doneText)
            setGuiStep $S "見出し「$File」を選ぶ"
            $row = findGuiResultHeader $S $File
            selectGui $row
            (findGui $S.Window -Id "ResultGrid").SetFocus()   # 行はフォーカスを受けないので、表に移す
            # 見出しを選ぶとプレビューが先頭の行を読む。その分を開く操作の止まりに混ぜないよう、少し置く
            Start-Sleep -Seconds 2
            setGuiStep $S "見出しを開く（Enter）止まりを測る"
            $stall = measureGuiPerfKey $S 0x0D { (getGuiTraceCount $S "result" "見出しの開閉: 終わり") -ge 1 }
            closeGui $S
            [void](saveGuiPerfScene $S $scene $stall)
        }
    }

    It "利用者の環境に触っていない（Office のプロセスの数も変わらない）" {
        compareGuiEnvSnapshot $script:envBefore (getGuiEnvSnapshot) | Should -BeNullOrEmpty
    }
}
