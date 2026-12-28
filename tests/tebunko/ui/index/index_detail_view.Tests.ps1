# ［インデックス管理］の詳細欄の判断（tebunko\ui\index\index_detail_view.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_list_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_edit_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\text_ext_view.ps1"
    . "${scriptsDir}\tebunko\ui\index\index_detail_view.ps1"

    function newItem {
        param ([string]$name, [string]$path)
        return [pscustomobject]@{ Name = $name; Path = $path }
    }
}

Describe "getIndexDetailItem（詳細に出す行・右クリックのメニューなどの対象）" -Tag Unit {
    BeforeAll {
        $script:a = [pscustomobject]@{ Name = "A" }
        $script:b = [pscustomobject]@{ Name = "B" }
    }
    It "<label>" -TestCases @(
        @{ label = "押した行があればそれ（チェックより先）"; sel = "a"; checked = @("b"); expected = "a" }
        @{ label = "押した行が無く、チェックが 1 件だけならその行"; sel = ""; checked = @("b"); expected = "b" }
        @{ label = "押した行もチェックも無ければ無し"; sel = ""; checked = @(); expected = "" }
        @{ label = "押した行が無く、チェックが 2 件なら無し（詳細は件数の表示）"; sel = ""; checked = @("a", "b"); expected = "" }
        @{ label = "押した行があり、チェックが 2 件でも押した行（［アクション ▾］の可否は getIndexActionsEnabled が別に決める）"; sel = "a"; checked = @("a", "b"); expected = "a" }
    ) {
        param ($label, $sel, $checked, $expected)
        $pick = { param ($k) if ($k -eq "") { $null } else { Get-Variable -Scope Script -Name $k -ValueOnly } }
        $item = getIndexDetailItem (& $pick $sel) @($checked | ForEach-Object { & $pick $_ })
        if ($expected -eq "") { $item | Should -BeNullOrEmpty } else { $item.Name | Should -Be (& $pick $expected).Name }
    }
}

Describe "getIndexDetailMultiCount" -Tag Unit {
    It "2 件以上チェックしているときだけ、その件数（0・1 件は 0 で、詳細欄は押した行のまま）" -TestCases @(
        @{ checked = 0; expected = 0 }, @{ checked = 1; expected = 0 }, @{ checked = 2; expected = 2 }, @{ checked = 4; expected = 4 }
    ) {
        param ($checked, $expected)
        getIndexDetailMultiCount $checked | Should -Be $expected
    }
}

Describe "getIndexDetailRowPlan" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "初めて・空: 畳む"; was = $null; empty = $true; expected = "Hide" }
        @{ name = "初めて・空でない: 出す"; was = $null; empty = $false; expected = "Show" }
        @{ name = "空でないまま（別の行を選んだ）: 動かさない"; was = $false; empty = $false; expected = "Keep" }
        @{ name = "空のまま: 動かさない"; was = $true; empty = $true; expected = "Keep" }
        @{ name = "空でなくなった: 出す"; was = $true; empty = $false; expected = "Show" }
        @{ name = "空になった: 畳む"; was = $false; empty = $true; expected = "Hide" }
    ) {
        getIndexDetailRowPlan $was $empty | Should -Be $expected
    }
}

Describe "getIndexDetailView（インデックスの詳細）" -Tag Unit {
    BeforeAll {
        function newDetailItem {
            param ($name = "営業", $enabled = $true, $fileCount = "1,234", $folderStatus = "フォルダがあります", $failed = 2, $pending = 3)
            return @{
                Name = $name; Path = "C:\共有\営業部"; Enabled = $enabled; FolderStatus = $folderStatus
                IndexText = "最新"; IndexLevel = "Ok"; IndexSub = ""; FileCountText = $fileCount; FailedCount = $failed; PendingCount = $pending
            }
        }
    }

    It "選んだ行の Subfolders（<label>）を返す。何も選んでいない・複数のときは既定の true" -TestCases @(
        @{ label = "false"; value = $false; expected = $false }
        @{ label = "true"; value = $true; expected = $true }
        @{ label = "未設定は含める"; value = $null; expected = $true }
    ) {
        param ($label, $value, $expected)
        $item = newDetailItem
        if ($null -ne $value) { $item.Subfolders = $value }
        (getIndexDetailView @($item)).Subfolders | Should -Be $expected
        (getIndexDetailView @()).Subfolders | Should -BeTrue
        (getIndexDetailView @($item, $item) 2).Subfolders | Should -BeTrue
    }

    It "<label>: 中身を出さず、見出しだけを出す" -TestCases @(
        @{ label = "何も選んでいない（空）"; items = @() }
        @{ label = "何も選んでいない（null）"; items = @($null) }
        @{ label = "複数を選んでいる"; items = @(@{ Name = "営業"; Path = "C:\共有\営業部" }, @{ Name = "経理"; Path = "C:\共有\経理部" }) }
    ) {
        param ($label, $items)
        $view = getIndexDetailView $items
        $view.Title | Should -Be "インデックスの状態"
        $view.Selected | Should -BeFalse
        @($view.Rows).Count | Should -Be 0
    }

    It "元のフォルダが無いとき（FolderMissing）は、バッジを「エラー」にして理由と直し方を出す。更新中は出さない" -TestCases @(
        @{ missing = $true; level = "Ok"; badge = "エラー"; badgeLevel = "Ng"; error = "フォルダが見つかりません。" }
        @{ missing = $false; level = "Ok"; badge = "最新"; badgeLevel = "Ok"; error = "" }
        @{ missing = $true; level = "Run"; badge = "最新"; badgeLevel = "Run"; error = "" }
    ) {
        param ($missing, $level, $badge, $badgeLevel, $error)
        $item = newDetailItem
        $item.FolderMissing = $missing
        $item.IndexLevel = $level
        $view = getIndexDetailView @($item)
        $view.Badge.Text | Should -Be $badge
        $view.Badge.Level | Should -Be $badgeLevel
        $view.Error | Should -Be $error
        if ($error) {
            $view.ErrorHint | Should -Be "フォルダが移動・削除されたか、ネットワークにつながっていない可能性があります。`nパスの［変更…］でフォルダを選び直してください。"
        } else {
            $view.ErrorHint | Should -Be ""
        }
    }

    It "最新のときだけ、インデックスの箱を隠す（<text>・元のフォルダが無い: <missing>）" -TestCases @(
        @{ text = "最新"; level = "Ok"; missing = $false; expected = $false }
        @{ text = "最新"; level = "Ok"; missing = $true; expected = $true }
        @{ text = "要更新"; level = "Wait"; missing = $false; expected = $true }
        @{ text = "警告"; level = "Warn"; missing = $false; expected = $true }
        @{ text = "未作成"; level = "None"; missing = $false; expected = $true }
        @{ text = "新しい版"; level = "Ng"; missing = $false; expected = $true }
        @{ text = "更新中"; level = "Run"; missing = $false; expected = $true }
    ) {
        param ($text, $level, $missing, $expected)
        $item = newDetailItem
        $item.IndexText = $text
        $item.IndexLevel = $level
        $item.FolderMissing = $missing
        (getIndexDetailView @($item)).ShowState | Should -Be $expected
    }

    It "フォルダの状態の文の色: <name> は <brush>" -TestCases @(
        @{ name = "ある"; missing = $false; checked = $true; brush = "Ok" }
        @{ name = "無い"; missing = $true; checked = $true; brush = "Danger.Text" }
        @{ name = "確認中"; missing = $false; checked = $false; brush = "Ink.Muted" }
        @{ name = "更新中でも無ければ赤"; missing = $true; checked = $true; brush = "Danger.Text"; level = "Run" }
    ) {
        param ($missing, $checked, $brush, $level = "Ok")
        $item = newDetailItem
        $item.FolderMissing = $missing
        $item.FolderChecked = $checked
        $item.IndexLevel = $level
        (getIndexDetailView @($item)).FolderBrush | Should -Be $brush
    }

    It "フォルダの状態のアイコン（FolderIcon）: <name> は <icon>" -TestCases @(
        @{ name = "ある"; missing = $false; checked = $true; status = "フォルダがあります"; icon = "Check" }
        @{ name = "無い"; missing = $true; checked = $true; status = "フォルダが見つかりません"; icon = "Close" }
        @{ name = "確認中"; missing = $false; checked = $false; status = "… フォルダを確認しています"; icon = "" }
        @{ name = "文が空（出す文が無い）"; missing = $false; checked = $true; status = ""; icon = "" }
        @{ name = "更新中でも無ければ Close"; missing = $true; checked = $true; status = "フォルダが見つかりません"; icon = "Close"; level = "Run" }
    ) {
        param ($missing, $checked, $status, $icon, $level = "Ok")
        $item = newDetailItem -folderStatus $status
        $item.FolderMissing = $missing
        $item.FolderChecked = $checked
        $item.IndexLevel = $level
        (getIndexDetailView @($item)).FolderIcon | Should -Be $icon
    }

    It "何も選んでいないとき・複数を選んでいるときは、フォルダの状態のアイコンを出さない。調べ終えたかを省くと調べ終えたものとして Check にする" {
        (getIndexDetailView @()).FolderIcon | Should -Be ""
        (getIndexDetailView @() 2).FolderIcon | Should -Be ""
        (getIndexDetailView @(newDetailItem)).FolderIcon | Should -Be "Check"
    }

    It "何も選んでいないときのフォルダの状態の色は灰、調べ終えたかを省くと調べ終えたものとして扱う" {
        (getIndexDetailView @()).FolderBrush | Should -Be "Ink.Muted"
        (getIndexDetailView @(newDetailItem)).FolderBrush | Should -Be "Ok"
    }

    It "2 件以上を選んでいる（multiCount）と、題に件数を出し、詳細の代わりに案内を出す" {
        $view = getIndexDetailView @() 2
        $view.Title | Should -Be "2 件を選択中"
        $view.Multi | Should -BeTrue
        $view.Selected | Should -BeFalse
        $view.Hint | Should -Be "1 件だけ選ぶと、ここに詳細を表示します。"
    }

    It "案内（Hint）: <label>" -TestCases @(
        @{ label = "何も選んでいない（選んだ行 0 件・multiCount 0）"; items = @(); multi = 0; hint = "一覧で 1 件選ぶと、ここに詳細を表示します。"; isMulti = $false }
        @{ label = "2 件を選んでいる（multiCount 2）"; items = @(); multi = 2; hint = "1 件だけ選ぶと、ここに詳細を表示します。"; isMulti = $true }
        @{ label = "1 件選んでいる"; items = @(1); multi = 0; hint = ""; isMulti = $false }
    ) {
        param ($label, $items, $multi, $hint, $isMulti)
        $rows = @($items | ForEach-Object { newDetailItem })
        $view = getIndexDetailView $rows $multi
        $view.Hint | Should -Be $hint
        $view.Multi | Should -Be $isMulti
        $view.Title | Should -Be $(if ($items.Count -eq 1) { "営業 - 詳細" } elseif ($multi -ge 2) { "2 件を選択中" } else { "インデックスの状態" })
    }

    It "更新中の行は、棒の長さ・件数と残り時間・読み取り中のファイルを返す" {
        $item = newDetailItem
        $item.IndexLevel = "Run"; $item.IndexText = "更新中"
        $running = @{ Ratio = 0.45; Processed = 205; Total = 455; Failed = 1; Eta = "残り約 3 分"; Current = "見積もり\A社\A社_見積書_改訂.xlsx" }
        $view = getIndexDetailView @($item) 0 $running
        $view.Run.Shown | Should -BeTrue
        $view.Run.Value | Should -Be 0.45
        $view.Run.CountText | Should -Be "205 / 455 件（失敗 1 件）・残り約 3 分"
        $view.Run.FileText | Should -Be "読み取り中のファイル：見積もり\A社\A社_見積書_改訂.xlsx"
    }

    It "更新中の行の件数は、無いものを出さない（失敗 0 件・残り時間なし・まだ件数が分からない）" -TestCases @(
        @{ running = @{ Ratio = 0.5; Processed = 10; Total = 20; Failed = 0; Eta = ""; Current = "" }; count = "10 / 20 件"; file = "" }
        @{ running = @{ Ratio = 1.5; Processed = 0; Total = 0; Failed = 0; Eta = "残り 1 分未満"; Current = "a.xlsx" }; count = "残り 1 分未満"; file = "読み取り中のファイル：a.xlsx" }
        @{ running = $null; count = ""; file = "" }
    ) {
        param ($running, $count, $file)
        $item = newDetailItem
        $item.IndexLevel = "Run"
        $view = getIndexDetailView @($item) 0 $running
        $view.Run.Shown | Should -BeTrue
        $view.Run.CountText | Should -Be $count
        $view.Run.FileText | Should -Be $file
        $view.Run.Value | Should -BeLessOrEqual 1.0
    }

    It "更新中でない行には、更新中の表示を出さない" {
        (getIndexDetailView @(newDetailItem) 0 @{ Ratio = 0.5; Processed = 1; Total = 2; Failed = 0; Eta = ""; Current = "" }).Run.Shown | Should -BeFalse
    }

    It "1 つ選ぶと、題に名前を入れ、左の基本設定と右の情報の表を作る" {
        $view = getIndexDetailView @(newDetailItem)
        $view.Title | Should -Be "営業 - 詳細"
        $view.Selected | Should -BeTrue
        $view.Name | Should -Be "営業"
        $view.Path | Should -Be "C:\共有\営業部"
        $view.Badge.Text | Should -Be "最新"
        $view.Badge.Level | Should -Be "Ok"
        ($view.Rows | ForEach-Object { $_.Label }) -join "," | Should -Be "対象,失敗,未取り込み"
        $view.Rows[0].Value | Should -Be "1,234"
        $view.Rows[1].Value | Should -Be "2"
        $view.Rows[2].Value | Should -Be "3"
    }

    It "箱に、一覧の状態の理由を出す: <label>" -TestCases @(
        @{ label = "失敗がある"; stat = @{ Total = 2000; Done = 500; Pending = 0; Failed = 1500 }; text = "警告"; reason = "1,500 件のファイルを読み取れませんでした。"; link = $true }
        @{ label = "途中で止まった（失敗もある）"; stat = @{ Total = 2000; Done = 749; Pending = 1250; Failed = 1 }; text = "要更新"; reason = "1,250 件をまだ読み取っていません。［更新］で続けられます。"; link = $false }
        @{ label = "設定が変わった（残りもある）"; stat = @{ Total = 10; Done = 8; Pending = 2; Failed = 0 }; subfolders = $true; text = "要更新"; reason = "設定が変わりました。［更新］で反映します。"; link = $false }
        @{ label = "未作成"; stat = $null; text = "未作成"; reason = "まだ更新していません"; link = $false }
        @{ label = "最新"; stat = @{ Total = 10; Done = 10; Pending = 0; Failed = 0 }; text = "最新"; reason = ""; link = $false }
        @{ label = "更新中（前回の失敗がある）"; stat = @{ Total = 10; Done = 9; Pending = 0; Failed = 1 }; indexing = $true; text = "更新中"; reason = ""; link = $false }
        @{ label = "エクスポート中"; stat = @{ Total = 10; Done = 9; Pending = 0; Failed = 1 }; exporting = $true; text = "エクスポート中"; reason = ""; link = $false }
        @{ label = "古い形式（［すべて更新］の対象外の案内は付けない）"; stat = $null; enabled = $false; state = "Old"; text = "古い形式"; reason = "古い形式です。作り直してください"; link = $false }
        @{ label = "作り直し中"; stat = $null; state = "Rebuilding"; text = "作り直し中"; reason = "作り直しの途中です。［更新］で続きを作ってください"; link = $false }
        @{ label = "新しい版"; stat = $null; state = "Newer"; text = "新しい版"; reason = "新しい版の tebunko で作られています"; link = $false }
        @{ label = "元のフォルダが無い（失敗もある）"; stat = @{ Total = 10; Done = 9; Pending = 0; Failed = 1 }; missing = $true; text = "エラー"; reason = ""; link = $false }
    ) {
        param ($stat, $text, $reason, $link, $subfolders = $false, $indexing = $false, $exporting = $false, $enabled = $true, $state = "", $missing = $false)
        $format = switch ($state) {
            "Old" { @{ State = ${indexStateOld}; Message = ${indexRebuildMessage} } }
            "Rebuilding" { @{ State = ${indexStateRebuilding}; Message = ${indexRebuildingMessage} } }
            "Newer" { @{ State = ${indexStateNewer}; Message = ${indexNewerMessage} } }
        }
        # 一覧の行の文言（getIndexRowView）をそのまま渡し、状態の名前がずれたら気付けるようにする
        $row = getIndexRowView $stat $indexing $enabled -1.0 $true $exporting $format $subfolders
        $item = newDetailItem -failed $(if ($stat) { $stat.Failed } else { 0 }) -pending $(if ($stat) { $stat.Pending } else { 0 })
        $item.IndexText = $row.Text; $item.IndexLevel = $row.Level; $item.IndexSub = $row.Sub; $item.IndexToolTip = $row.ToolTip
        $item.FolderMissing = $missing
        $view = getIndexDetailView @($item)
        $view.Badge.Text | Should -Be $text
        $view.Reason | Should -Be $reason
        $view.ShowFailed | Should -Be $link
    }

    It "<label>: 行の鍵（RowsKey）" -TestCases @(
        @{ label = "値が変わると変わる"; changed = @{ fileCount = "99" } }
        @{ label = "フォルダの状態が変わると変わる"; changed = @{ folderStatus = "" } }
        @{ label = "失敗の件数が変わると変わる"; changed = @{ failed = 5 } }
        @{ label = "未取り込みの件数が変わると変わる"; changed = @{ pending = 9 } }
    ) {
        param ($label, $changed)
        $base = (getIndexDetailView @(newDetailItem)).RowsKey
        (getIndexDetailView @(newDetailItem @changed)).RowsKey | Should -Not -Be $base
    }

    It "何も選んでいないときの行の鍵は空" {
        (getIndexDetailView @()).RowsKey | Should -Be ""
    }
}

Describe "getIndexDetailView（取り込む拡張子の行）" -Tag Unit {
    It "何も選んでいなければ空で、［変更…］は押せない" {
        $view = getIndexDetailView @() 0 $null
        $view.TextExt.Summary | Should -Be ""
        $view.TextExt.Stale | Should -BeFalse
        $view.TextExt.ChangeEnabled | Should -BeFalse
    }

    It "<name>" -TestCases @(
        @{ name = "既定（全部取り込む・控え無し）"; excludes = @(); ingested = @(); entry = $null; editable = $true
           summary = "すべて"; caption = ""; stale = $false; enabled = $true; source = "none" }
        @{ name = "前回の控えあり"; excludes = @(); ingested = @(); entry = @{ Time = "2024/10/14 15:30"; Counts = @{ ".txt" = 3 } }; editable = $true
           summary = "すべて"; caption = ""; stale = $false; enabled = $true; source = "previous" }
        @{ name = "外して、前回は全部取り込んだ（キー無し）→ 差あり"; excludes = @(".log"); ingested = $null; entry = $null; editable = $true
           summary = "対象外あり"; caption = ""; stale = $true; enabled = $true; source = "none" }
        @{ name = "前回と同じ外し方なら差なし"; excludes = @(".log"); ingested = @(".LOG"); entry = $null; editable = $true
           summary = "対象外あり"; caption = ""; stale = $false; enabled = $true; source = "none" }
        @{ name = "更新中は［変更…］を押せない"; excludes = @(); ingested = @(); entry = $null; editable = $false
           summary = "すべて"; caption = ""; stale = $false; enabled = $false; source = "none" }
    ) {
        param ($name, $excludes, $ingested, $entry, $editable, $summary, $caption, $stale, $enabled, $source)
        $item = @{ Name = "営業"; Path = "C:\共有\営業部"; TextExcludes = $excludes; TextExcludesIngested = $ingested; TextCountsEntry = $entry; TextExtEditable = $editable }
        $view = getIndexDetailView @($item) 0 $null
        $view.TextExt.Summary | Should -Be $summary
        $view.TextExt.Caption | Should -Be $caption
        $view.TextExt.Stale | Should -Be $stale
        $view.TextExt.ChangeEnabled | Should -Be $enabled
        $view.TextExt.CountsSource | Should -Be $source
    }
}

Describe "getIndexDetailEditDecision（詳細の名前・パスの欄の確定）" -Tag Unit {
    BeforeAll {
        $script:items = @((newItem "売上" "C:\data\売上"), (newItem "見積" "C:\data\見積"))
        $script:item = $script:items[0]
    }

    It "<label>" -TestCases @(
        @{ label = "変わっていなければ何もしない"; name = "売上"; path = "C:\data\売上"; action = "None"; newName = "売上"; newPath = "C:\data\売上"; message = "" }
        @{ label = "前後の空白と末尾の \ だけの違いは変わっていない扱い"; name = " 売上 "; path = "C:\data\売上\"; action = "None"; newName = "売上"; newPath = "C:\data\売上"; message = "" }
        @{ label = "名前を変えると反映する"; name = "資料"; path = "C:\data\売上"; action = "Apply"; newName = "資料"; newPath = "C:\data\売上"; message = "" }
        @{ label = "大文字・小文字だけの名前の違いも反映する"; name = "ABC"; path = "C:\data\売上"; action = "Apply"; newName = "ABC"; newPath = "C:\data\売上"; message = ""; item = "abc" }
        @{ label = "フォルダを変えると反映する"; name = "売上"; path = "C:\data\新規"; action = "Apply"; newName = "売上"; newPath = "C:\data\新規"; message = "" }
        @{ label = "ソフトハイフンだけの名前の違いも反映する"; name = "売$([char]0xAD)上"; path = "C:\data\売上"; action = "Apply"; newName = "売$([char]0xAD)上"; newPath = "C:\data\売上"; message = "" }
        @{ label = "ソフトハイフンだけのフォルダの違いも反映する"; name = "売上"; path = "C:\data\売$([char]0xAD)上"; action = "Apply"; newName = "売上"; newPath = "C:\data\売$([char]0xAD)上"; message = "" }
        @{ label = "名前が空なら断る"; name = "  "; path = "C:\data\売上"; action = "Invalid"; newName = "売上"; newPath = "C:\data\売上"; message = "?*" }
        @{ label = "使えない文字の名前は断る"; name = "a\b"; path = "C:\data\売上"; action = "Invalid"; newName = "売上"; newPath = "C:\data\売上"; message = "?*" }
        @{ label = "ほかのインデックスと同じ名前は断る"; name = "見積"; path = "C:\data\売上"; action = "Invalid"; newName = "売上"; newPath = "C:\data\売上"; message = "「見積」は、ほかのインデックスが使っています。*" }
        @{ label = "フォルダが空なら断る"; name = "売上"; path = ""; action = "Invalid"; newName = "売上"; newPath = "C:\data\売上"; message = "元のフォルダを指定してください。" }
        @{ label = "ほかのインデックスのフォルダの中は断る"; name = "売上"; path = "C:\data\見積\2024"; action = "Invalid"; newName = "売上"; newPath = "C:\data\売上"; message = "*の中のフォルダです*" }
    ) {
        param ($label, $name, $path, $action, $newName, $newPath, $message, $item = $null)
        $target = $script:item
        $list = $script:items
        if ($item) {
            $target = newItem $item "C:\data\売上"
            $list = @($target, $script:items[1])
        }
        $result = getIndexDetailEditDecision $name $path $target $list
        $result.Action | Should -Be $action
        $result.Name | Should -Be $newName
        $result.Path | Should -Be $newPath
        $result.Message | Should -BeLike $message
    }

    It "<label>" -TestCases @(
        @{ label = "売上 → 売上2 に直したあと、同じフォルダの「売上」に戻せる"; folder = "C:\data\売上"; action = "Apply"; message = "" }
        @{ label = "別のフォルダの「売上」には付けられない（設定から外したインデックスが残っている）"; folder = "C:\data\別"; action = "Invalid"; message = "*設定から外したインデックスが残っているため*" }
    ) {
        param ($label, $folder, $action, $message)
        $renamed = newItem "売上2" "C:\data\売上"
        $list = @($renamed, (newItem "見積" "C:\data\見積"))
        $leftovers = @([pscustomobject]@{ Name = "売上"; Path = "C:\data\売上" })
        $target = $renamed
        if ($folder -ne "C:\data\売上") {
            $target = newItem "売上2" $folder
            $list = @($target, $list[1])
        }
        $result = getIndexDetailEditDecision "売上" $folder $target $list $leftovers
        $result.Action | Should -Be $action
        $result.Message | Should -BeLike $message
    }
}

Describe "getIndexFileStateLabels / getIndexFilesHeading（取り込んだファイルの一覧）" -Tag Unit {
    It "状態の文言は 3 つの種類にそろっている" {
        $labels = getIndexFileStateLabels
        $labels.Done | Should -Be "取り込み済"
        $labels.Failed | Should -Be "失敗"
        $labels.Pending | Should -Be "未取り込み"
    }

    It "<label>" -TestCases @(
        @{ label = "0 件"; total = 0; failed = 0; pending = 0; expected = "まだ取り込んだファイルはありません" }
        @{ label = "失敗・未取り込みなし"; total = 1234; failed = 0; pending = 0; expected = "ファイル 1,234 件" }
        @{ label = "失敗あり"; total = 1234; failed = 5; pending = 0; expected = "ファイル 1,234 件（うち失敗 5 件）" }
        @{ label = "未取り込みあり"; total = 1234; failed = 0; pending = 7; expected = "ファイル 1,234 件（うち未取り込み 7 件）" }
        @{ label = "失敗も未取り込みもあり"; total = 1234; failed = 5; pending = 7; expected = "ファイル 1,234 件（うち失敗 5 件・未取り込み 7 件）" }
    ) {
        param ($label, $total, $failed, $pending, $expected)
        getIndexFilesHeading $total $failed $pending | Should -Be $expected
    }
}

Describe "getIndexFilesDialogTitle / getIndexFilesLoadingText（ファイルの一覧のダイアログの文言）" -Tag Unit {
    It "題は「<インデックス名> のファイル」" {
        getIndexFilesDialogTitle "営業" | Should -Be "営業 のファイル"
    }

    It "読み込み中・読み込めなかったときの見出し" {
        getIndexFilesLoadingText | Should -Be "ファイルの一覧を読み込んでいます…"
        getIndexFilesLoadFailedText | Should -Be "ファイルの一覧を読み込めませんでした"
    }
}

Describe "getIndexDetailInfoRows（ファイルの欄の行）" -Tag Unit {
    It "ファイルの欄は、対象・失敗・未取り込みだけを出す（<label>）" -TestCases @(
        @{ label = "取り込んだ件数がある"; has = $true; expected = "対象=1,234/失敗=1/未取り込み=1,000" }
        @{ label = "まだ取り込んでいなければ、対象だけ"; has = $false; expected = "対象=－" }
    ) {
        param ($label, $has, $expected)
        $item = @{ FileCountText = "1,234"; LastIngestedText = "09/30 10:00"; FailedCount = 1; PendingCount = 1000 }
        $rows = getIndexDetailInfoRows $item $has
        ($rows | ForEach-Object { "$($_.Label)=$($_.Value)" }) -join "/" | Should -Be $expected
    }
}

Describe "selectIndexFileRows / getIndexFilesOpenFilter（失敗の絞り込みと開く絞り込み）" -Tag Unit {
    BeforeAll {
        $script:rows = @(
            [pscustomobject]@{ RelPath = "a.docx"; Kind = "Failed" }
            [pscustomobject]@{ RelPath = "b.xlsx"; Kind = "Done" }
            [pscustomobject]@{ RelPath = "c.pptx"; Kind = "Pending" }
            [pscustomobject]@{ RelPath = "d.ppt"; Kind = "Failed" }
        )
    }

    It "<label>" -TestCases @(
        @{ label = "すべては全部を元の順で返す"; filter = "All"; expected = "a.docx,b.xlsx,c.pptx,d.ppt" }
        @{ label = "失敗のみは失敗の行だけを元の順で返す"; filter = "Failed"; expected = "a.docx,d.ppt" }
        @{ label = "分からない名前はすべて扱い"; filter = ""; expected = "a.docx,b.xlsx,c.pptx,d.ppt" }
    ) {
        param ($label, $filter, $expected)
        (@(selectIndexFileRows $rows $filter | ForEach-Object { $_.RelPath })) -join "," | Should -Be $expected
    }

    It "<label>" -TestCases @(
        @{ label = "失敗のみで 0 件なら案内を出す"; filter = "Failed"; count = 0; expected = "失敗したファイルはありません。" }
        @{ label = "失敗のみで 1 件以上なら出さない"; filter = "Failed"; count = 2; expected = "" }
        @{ label = "すべてで 0 件でも出さない（見出しの要約が「まだ取り込んだファイルはありません」を言う）"; filter = "All"; count = 0; expected = "" }
    ) {
        param ($label, $filter, $count, $expected)
        getIndexFilesEmptyNotice $filter $count | Should -Be $expected
    }

    It "3 万行でも、絞り込みの行の数と順が合う" {
        $big = @(1..30000 | ForEach-Object { [pscustomobject]@{ RelPath = "f$_.docx"; Kind = $(if ($_ % 100 -eq 0) { "Failed" } else { "Done" }) } })
        foreach ($filter in "All", "Failed") {
            $shown = @(selectIndexFileRows $big $filter)
            $shown.Count | Should -Be $(if ($filter -eq "Failed") { 300 } else { 30000 })
            $shown[0].RelPath | Should -Be $(if ($filter -eq "Failed") { "f100.docx" } else { "f1.docx" })
        }
    }

    It "行が無い・null でも空を返す" {
        @(selectIndexFileRows @() "Failed").Count | Should -Be 0
        @(selectIndexFileRows $null "All").Count | Should -Be 0
    }

    It "［ファイルの一覧］は、<label>" -TestCases @(
        @{ label = "失敗が 0 件ならすべてで開く"; count = 0; expected = "All" }
        @{ label = "失敗が 1 件なら失敗のみで開く"; count = 1; expected = "Failed" }
        @{ label = "失敗が多くても失敗のみで開く"; count = 1234; expected = "Failed" }
    ) {
        param ($label, $count, $expected)
        getIndexFilesOpenFilter $count | Should -Be $expected
    }
}
