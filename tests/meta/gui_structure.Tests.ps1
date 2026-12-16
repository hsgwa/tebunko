# 画面層の作りの決まり（docs\design\gui\implementation.md「画面層の決まり」）を、構文木で確かめるテスト。
# 名前の一覧は持たず、tools\gui_structure.ps1 が数えた数を基準の数と比べる。
#
# 基準の数は「今ある分」。増えたら決まりを破っているので、コードを直す。
# 減ったときも落とす。そのときは、下の基準の数を今の数に下げる（下げ忘れると、後で増えても気付けない）。
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
    . "$here\..\tools\gui_structure.ps1"

    # 全ファイルの解析は 1 回だけ作って使い回す
    function getStructure {
        if (-not $script:guiStructure) { $script:guiStructure = newGuiStructure ${scriptsDir} }
        return $script:guiStructure
    }

    # 基準の数と食い違ったときに出す文
    function getBaselineReason {
        param (
            [string]$rule,
            [string[]]$current
        )

        return "$rule。増えたときは、決まりに沿ってコードを直す。減ったときは、このテストの基準の数を今の数に下げる。今ある分: $($current -join '、')"
    }
}

Describe "画面層のファイルは、関数の定義だけにする" -Tag Meta {
    It "いちばん外側に、関数とクラスの定義でない文がある画面層のファイルを増やさない" {
        $files = @(findGuiTopLevelStatements (getStructure))
        $files.Count | Should -Be 26 -Because (getBaselineReason "画面層のファイルは、状態の初期化・イベントの登録・タイマーの開始を関数に分け、読み込む側が呼ぶ" $files)
    }

    It "組み立てのファイル（起動口と、startGui の本体が直接読むファイル）に、関数の定義・`$script: の代入・イベントの登録を増やさない" {
        $left = @(findGuiAssemblyLeftovers (getStructure))
        $current = @($left | ForEach-Object { "$($_.Path)（関数 $($_.Functions)・状態 $($_.States)・登録 $($_.Events)）" })
        $total = ($left | ForEach-Object { $_.Functions + $_.States + $_.Events } | Measure-Object -Sum).Sum
        $total | Should -Be 60 -Because (getBaselineReason "組み立てのファイルは、読み込みと呼び出しの順だけを持つ" $current)
    }

    It "関数とハンドラは、ほかの関数のローカル変数を読まない" {
        $reads = @(findGuiUnresolvedReads (getStructure))
        ($reads -join "、") | Should -Be "" -Because "ほかの関数（init…State・register…Events など）の中で作った変数は、後から呼ばれる関数・ハンドラからは見えず、黙って空になる。`$script: に置くか、引数・`$sender・Tag で受け取る"
    }
}

Describe "状態（`$script:）は、持ち主のファイルだけが触る" -Tag Meta {
    It "持ち主でないファイルが状態を参照する所を増やさない" {
        $refs = @(findGuiNonOwnerStateRefs (getStructure))
        $byName = @($refs | Group-Object { $_.Name } | ForEach-Object { "$($_.Name)=$(($_.Group | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum)" })
        $total = ($refs | ForEach-Object { $_.Count } | Measure-Object -Sum).Sum
        $total | Should -Be 254 -Because (getBaselineReason "状態は、作ったファイル（持ち主）の関数を通して読み書きする" $byName)
    }

    It "持ち主のファイルが 2 つ以上ある状態が無い" {
        (@(findGuiMultiOwnerStates (getStructure)) -join "、") | Should -Be "" -Because "状態を作るファイル（いちばん外側か init…State）は 1 つにする"
    }

    It "関数の中で初めて作る状態を増やさない" {
        $states = @(findGuiFunctionCreatedStates (getStructure))
        $states.Count | Should -Be 42 -Because (getBaselineReason "状態は、持ち主のファイルのいちばん外側か init…State で作る" $states)
    }
}

Describe "画面どうしは、直接呼び合わない" -Tag Meta {
    It "ui の直下のファイルは、領域の表（tools\gui_structure.ps1 の getGuiRootFileAreas）にある" {
        (@(findGuiRootFileAreaProblems (getStructure)) -join "、") | Should -Be "" -Because "ui の直下に足したファイルは、領域の表に足す（表にあるのに無いファイルは、表から消す）"
    }

    It "画面どうし（検索・インデックス管理・設定の領域の間）の関数の呼び出しを増やさない" {
        $calls = @(findGuiScreenToScreenCalls (getStructure))
        $current = @($calls | ForEach-Object { "$($_.From):$($_.Line) $($_.Function)（$($_.FromArea) → $($_.ToArea)）" })
        $calls.Count | Should -Be 22 -Because (getBaselineReason "画面どうしは、相手の公開の関数か、枠の知らせで関わる" $current)
    }
}

Describe "`$ui の名前" -Tag Meta {
    It "コードが使う `$ui.<名前> は、`$ui に入れる所がある" {
        (@(findGuiUnknownUiNames (getStructure)) -join "、") | Should -Be "" -Because "`$ui は hashtable なので、名前を打ち間違えると黙って `$null になる。領域の表（shell\regions.ps1）か、コードで `$ui に入れた名前を使う"
    }

    It "FindName で `$ui に入れる名前は、XAML に x:Name がある" {
        (@(findGuiUiNamesNotInXaml (getStructure)) -join "、") | Should -Be ""
    }
}

Describe "失敗の扱い" -Tag Meta {
    It "閉じ込め（GetNewClosure）のブロックの中で、scripts の関数を名前で呼ばない" {
        (@(findGuiClosureFunctionCalls (getStructure)) -join "、") | Should -Be "" -Because "閉じ込めの中からは関数が見えず、止めない誤りになって、黙って何もしない。実体を変数に取って（`${function:名前}）& で呼ぶ"
    }

    It "守りなしのタイマーを増やさない" {
        $timers = @(findGuiUnguardedTimers (getStructure))
        $timers.Count | Should -Be 0 -Because (getBaselineReason "Tick が例外を投げると、そのタイマーは二度と来なくなる。本体を safeQuiet で包む" $timers)
    }

    It "守りなしの、閉じ込めのハンドラを増やさない" {
        $handlers = @(findGuiUnguardedClosureHandlers (getStructure))
        $handlers.Count | Should -Be 18 -Because (getBaselineReason "閉じ込めのハンドラの中の失敗は、何も知らせずに次の文へ進む。実体を変数に取った safe で包む" $handlers)
    }

    It "守りなしの、閉じ込めでないハンドラを増やさない" {
        $handlers = @(findGuiUnguardedPlainHandlers (getStructure))
        $handlers.Count | Should -Be 15 -Because (getBaselineReason "ハンドラの本体は safe で包む" $handlers)
    }

    It "守りの外にも文があるハンドラを増やさない" {
        $handlers = @(findGuiPartlyGuardedHandlers (getStructure))
        $handlers.Count | Should -Be 23 -Because (getBaselineReason "ハンドラの本体は、全部の文を safe の中に書く" $handlers)
    }

    It "何も残さない catch を増やさない" {
        $catches = @(findGuiSilentCatches (getStructure))
        $catches.Count | Should -Be 48 -Because (getBaselineReason "catch は、投げ直す・知らせる・理由を値で返す、のどれかにする（Write-Verbose・Write-Debug はどこにも出ない）" $catches)
    }

    It "-ErrorAction SilentlyContinue・Ignore を増やさない" {
        $commands = @(findGuiSilencedErrorActions (getStructure))
        $commands.Count | Should -Be 8 -Because (getBaselineReason "失敗を黙って捨てる書き方は、理由のある所だけにする" $commands)
    }

    It "reportUnexpectedError の外で showErrorDialog を呼ばない" {
        (@(findGuiDirectErrorDialogs (getStructure)) -join "、") | Should -Be "" -Because "予期しないエラーの記録・ステータス・ダイアログは、reportUnexpectedError が 1 か所で出す"
    }
}
