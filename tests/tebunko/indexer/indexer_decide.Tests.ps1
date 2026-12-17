# 取り込むかどうかの判断（tebunko\indexer\indexer_decide.ps1）のテスト。
BeforeDiscovery {
    # -TestCases の表が使う一覧の状態（$stateDone など）
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"

    function newRow {
        param ([string]$state, [string]$updated = "2026/01/01 10:00:00", [string]$size = "1000", [string]$version = "2", [string]$relPath = "売上\a.xlsx")
        return [pscustomobject]@{ 相対パス = $relPath; 更新日時 = $updated; サイズ = $size; 状態 = $state; TSV数 = "3"; 抽出版 = $version }
    }
}

Describe "getExtractVersion" -Tag Unit {
    It "Excel は 5、Word の新形式と .doc は 4、PowerPoint は 5、ほかは 1（大文字の拡張子も同じ）" {
        # Excel は、セルの字を画面の表示にする版で 5（旧形式・バイナリ形式も Excel の道の字が変わるため上げる）
        foreach ($ext in @(".xlsx", ".XLSM", ".xls", ".xlsb")) {
            getExtractVersion "売上\a$ext" | Should -Be 5
        }
        # Word の新形式は、埋め込みの中の文字を読む版で 4。.doc も Word が新形式に変換した後に埋め込みが残るため 4
        foreach ($ext in @(".docx", ".docm", ".doc")) {
            getExtractVersion "売上\a$ext" | Should -Be 4
        }
        # PowerPoint は、スライドマスター・ノートマスターを読む版で 5（.ppt も .pptx に変換して読むため上げる）
        foreach ($ext in @(".pptx", ".PPTM", ".ppt", ".PPT")) {
            getExtractVersion "売上\a$ext" | Should -Be 5
        }
        getExtractVersion "売上\a.txt" | Should -Be 1
    }
}

Describe "getXlsxNativeCultureName" -Tag Unit {
    It "日本語（ja-JP）の既定の形なら ja-JP、ほかの地域の設定なら、その名前" {
        getXlsxNativeCultureName ([System.Globalization.CultureInfo]::new("ja-JP", $false)) | Should -BeExactly "ja-JP"
        getXlsxNativeCultureName ([System.Globalization.CultureInfo]::new("en-US", $false)) | Should -BeExactly "en-US"
        getXlsxNativeCultureName ([System.Globalization.CultureInfo]::new("ja", $false)) | Should -BeExactly "ja"
    }

    It "ja-JP でも、利用者が <part> を変えていれば ja-JP:custom（C# は読まずに Excel に回す）" -TestCases @(
        @{ part = "短い日付の形"; change = { param ($c) $c.DateTimeFormat.ShortDatePattern = "yyyy-MM-dd" } }
        @{ part = "短い時刻の形"; change = { param ($c) $c.DateTimeFormat.ShortTimePattern = "tt h:mm" } }
        @{ part = "日付の区切り"; change = { param ($c) $c.DateTimeFormat.DateSeparator = "-" } }
        @{ part = "午前の字"; change = { param ($c) $c.DateTimeFormat.AMDesignator = "AM" } }
        @{ part = "暦"; change = { param ($c) $c.DateTimeFormat.Calendar = [System.Globalization.JapaneseCalendar]::new() } }
        @{ part = "通貨記号"; change = { param ($c) $c.NumberFormat.CurrencySymbol = "円" } }
        @{ part = "小数点"; change = { param ($c) $c.NumberFormat.NumberDecimalSeparator = "," } }
        @{ part = "負の数の形"; change = { param ($c) $c.NumberFormat.NumberNegativePattern = 0 } }
        @{ part = "桁の区切りの数"; change = { param ($c) $c.NumberFormat.NumberGroupSizes = [int[]]@(4) } }
    ) {
        param ($part, $change)
        $culture = [System.Globalization.CultureInfo]::new("ja-JP", $false).Clone()
        & $change $culture
        getXlsxNativeCultureName $culture | Should -BeExactly "ja-JP:custom"
    }

    It "長い日付・時刻の形だけを変えたなら ja-JP（C# が受け取ってシステムの長い日付・時刻に使う）" {
        $culture = [System.Globalization.CultureInfo]::new("ja-JP", $false).Clone()
        $culture.DateTimeFormat.LongDatePattern = "yyyy'年'M'月'd'日' dddd"
        $culture.DateTimeFormat.LongTimePattern = "tt h:mm:ss"
        getXlsxNativeCultureName $culture | Should -BeExactly "ja-JP"
    }
}

Describe "getIngestDecision（抽出版）" -Tag Unit {
    It "抽出版が空は 1 とみなす" {
        (getIngestDecision (newRow ${stateDone} -version "") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
        (getIngestDecision (newRow ${stateDone} -version "" -relPath "売上\a.docx") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
        # 版が上がっていない形式（PDF）は、抽出版が空でも取り込み直さない
        (getIngestDecision (newRow ${stateDone} -version "" -relPath "売上\a.pdf") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "done"
    }

    It "ヘッダー・フッター・埋め込みをまだ読まなかった版（抽出版 3）の .xlsx・.xlsm・.docx は取り込み直す" {
        (getIngestDecision (newRow ${stateDone} -version "3") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
        (getIngestDecision (newRow ${stateDone} -version "3" -relPath "売上\a.xlsm") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
        (getIngestDecision (newRow ${stateDone} -version "3" -relPath "報告\a.docx") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
        (getIngestDecision (newRow ${stateDone} -version "4" -relPath "報告\a.docx") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "done"
    }

    It "スライドマスター・ノートマスターをまだ読まなかった版の .pptx・.pptm・.ppt は取り込み直し、Excel・Word は取り込み直さない" {
        foreach ($case in @(@("a.pptx", "4"), @("a.pptm", "3"), @("a.ppt", "2"), @("a.pptx", ""))) {
            (getIngestDecision (newRow ${stateDone} -version $case[1] -relPath "報告\$($case[0])") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
        }
        foreach ($name in @("a.pptx", "a.pptm", "a.ppt")) {
            (getIngestDecision (newRow ${stateDone} -version "5" -relPath "報告\$name") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "done"
        }
        (getIngestDecision (newRow ${stateDone} -version "5" -relPath "報告\a.xlsx") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "done"
        (getIngestDecision (newRow ${stateDone} -version "4" -relPath "報告\a.docx") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "done"
    }

    It "セルの字を画面の表示にする前の版（抽出版 4 以前）の Excel のブック（<name>）は、旧形式・バイナリ形式も取り込み直す" -TestCases @(
        @{ name = "a.xlsx" }
        @{ name = "a.xlsm" }
        @{ name = "a.xls" }
        @{ name = "a.XLSB" }
    ) {
        param ($name)
        foreach ($version in @("4", "")) {
            (getIngestDecision (newRow ${stateDone} -version $version -relPath "売上\$name") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated" -Because "抽出版「$version」"
        }
        (getIngestDecision (newRow ${stateDone} -version "5" -relPath "売上\$name") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "done"
    }

    It "グラフの項目名をまだ読まなかった版（抽出版 2）の .xlsx・.docx は取り込み直す（outdated）" {
        (getIngestDecision (newRow ${stateDone} -version "2") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
        (getIngestDecision (newRow ${stateDone} -version "2" -relPath "報告\a.docx") "2026/01/01 10:00:00" "1000" $true).Reason | Should -Be "outdated"
    }
}

Describe "getIngestDecision" -Tag Unit {
    # 一覧の行（状態・抽出版。更新日時 2026/01/01 10:00:00・サイズ 1000）と、今のファイル（更新日時・サイズ）・インデックスの有無 → 取り込むか・理由。
    # state が $null の行は、一覧に無いファイル
    It "<name>" -TestCases @(
        @{ name = "一覧に無ければ取り込む（new）"; state = $null; version = "5"; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $true; ingest = $true; reason = "new" }
        @{ name = "更新日時が変わっていれば取り込む（updated）"; state = $stateDone; version = "5"; updated = "2026/02/02 09:00:00"; size = "1000"; indexed = $true; ingest = $true; reason = "updated" }
        @{ name = "サイズが変わっていれば取り込む（updated）"; state = $stateDone; version = "5"; updated = "2026/01/01 10:00:00"; size = "2000"; indexed = $true; ingest = $true; reason = "updated" }
        @{ name = "取り込み済みで更新も無ければ取り込まない（done）"; state = $stateDone; version = "5"; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $true; ingest = $false; reason = "done" }
        @{ name = "取り込み済みでもインデックスが無ければ取り込み直す（lost）"; state = $stateDone; version = "5"; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $false; ingest = $true; reason = "lost" }
        @{ name = "前の抽出版で取り込んだ「済」は、更新が無くても取り込み直す（outdated）"; state = $stateDone; version = "1"; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $true; ingest = $true; reason = "outdated" }
        @{ name = "前回失敗し、更新も無ければ取り込まない（failed。再取り込みするかは呼び出し元が決める）"; state = $stateFailed; version = "5"; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $true; ingest = $false; reason = "failed" }
        @{ name = "前回失敗でも、更新されていれば取り込む（updated）"; state = $stateFailed; version = "5"; updated = "2026/03/03 08:00:00"; size = "1000"; indexed = $true; ingest = $true; reason = "updated" }
        @{ name = "前回失敗は、インデックスの有無を見ない（failed のまま）"; state = $stateFailed; version = "5"; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $false; ingest = $false; reason = "failed" }
        @{ name = "前回失敗は、抽出版が古くても failed のまま（再取り込みするかは呼び出し元が決める）"; state = $stateFailed; version = ""; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $true; ingest = $false; reason = "failed" }
        @{ name = "前回「未取り込み」で終わっていれば取り込む（pending）"; state = $stateNew; version = "5"; updated = "2026/01/01 10:00:00"; size = "1000"; indexed = $true; ingest = $true; reason = "pending" }
    ) {
        param ($name, $state, $version, $updated, $size, $indexed, $ingest, $reason)
        $row = if ($null -eq $state) { $null } else { newRow $state -version $version }
        $d = getIngestDecision $row $updated $size $indexed
        $d.Ingest | Should -Be $ingest
        $d.Reason | Should -Be $reason
    }
}

Describe "getIngestDecision（利用者のPowerPointのために取り込めなかった行）" -Tag Unit {
    It "「未取り込み」でエラー（理由）が書いてある行は、更新が無くても取り込む（pending）。「失敗」と違って、再取り込みを選ばなくてよい" {
        $row = newStatusRow "報告\a.ppt" "2026/01/01 10:00:00" "1000" $stateNew "" "" ${postponedReasonRunning}
        $d = getIngestDecision $row "2026/01/01 10:00:00" "1000" $true
        $d.Ingest | Should -Be $true
        $d.Reason | Should -Be "pending"
    }
}

Describe "getIngestApp・getRerouteApp" -Tag Unit {
    It "Excel はすべて Excel、旧形式の Word・PowerPoint はそのアプリ、新形式・テキスト・PDF は Office が要らない（空）" {
        $expected = @(
            @("営業\a.xlsx", "Excel"), @("a.xlsm", "Excel"), @("a.xls", "Excel"), @("a.xlsb", "Excel"), @("A.XLSX", "Excel"),
            @("a.doc", "Word"), @("B.DOC", "Word"),
            @("a.ppt", "PowerPoint"), @("B.PPT", "PowerPoint"),
            @("a.docx", ""), @("a.docm", ""), @("a.pptx", ""), @("a.pptm", ""), @("大文字.DOCX", ""),
            # テキストの拡張子は、どの分岐にも当たらないため Office が要らない
            @("a.txt", ""), @("a.log", ""),
            # PDF も Office を使わずに読む
            @("a.pdf", ""), @("営業\B.PDF", ""),
            # 表（取り込みの対象の拡張子）に無い拡張子は Office とみなさない
            @("a.xlsxyz", ""), @("a.xlsa", ""), @("a.docz", ""), @("a.pptz", ""), @("a.xlsx.bak", ""), @("", "")
        )
        foreach ($case in $expected) {
            getIngestApp $case[0] | Should -Be $case[1]
        }
    }

    It "C# の部品でブックを読めるときは、新形式の .xlsx・.xlsm だけ Office が要らない（<relPath> → '<expected>'）" -TestCases @(
        @{ relPath = "営業\a.xlsx"; expected = "" }
        @{ relPath = "A.XLSX"; expected = "" }
        @{ relPath = "a.xlsm"; expected = "" }
        @{ relPath = "a.Xlsm"; expected = "" }
        # 旧形式・バイナリ形式は C# の読み手の外なので、今までどおり Excel
        @{ relPath = "a.xls"; expected = "Excel" }
        @{ relPath = "a.xlsb"; expected = "Excel" }
        # Excel でない種類は変わらない
        @{ relPath = "a.doc"; expected = "Word" }
        @{ relPath = "a.docx"; expected = "" }
        @{ relPath = "a.xlsx.bak"; expected = "" }
    ) {
        param ($relPath, $expected)
        getIngestApp $relPath $true | Should -Be $expected
    }

    It "Office を使わずに読めなかったファイルの回し直し先は、PowerPoint のファイルは PowerPoint、Excel のブックは Excel、それ以外は Word" {
        getRerouteApp "a.pptx" | Should -Be "PowerPoint"
        getRerouteApp "A.PPTM" | Should -Be "PowerPoint"
        getRerouteApp "a.ppt" | Should -Be "PowerPoint"
        getRerouteApp "営業\a.xlsx" | Should -Be "Excel"
        getRerouteApp "A.XLSM" | Should -Be "Excel"
        # 表に無い拡張子は PowerPoint でも Excel でもないため、Word
        getRerouteApp "a.pptz" | Should -Be "Word"
        getRerouteApp "a.xlsxyz" | Should -Be "Word"
        getRerouteApp "a.docx" | Should -Be "Word"
        getRerouteApp "a.docm" | Should -Be "Word"
    }
}

Describe "testNativeXlsxExtension" -Tag Unit {
    It "<relPath> → <expected>" -TestCases @(
        @{ relPath = "a.xlsx"; expected = $true }
        @{ relPath = "営業\B.XLSM"; expected = $true }
        @{ relPath = "a.xls"; expected = $false }
        @{ relPath = "a.xlsb"; expected = $false }
        @{ relPath = "a.xlsx.bak"; expected = $false }
        @{ relPath = "a<b|.xlsx"; expected = $true }
        @{ relPath = ""; expected = $false }
    ) {
        param ($relPath, $expected)
        testNativeXlsxExtension $relPath | Should -Be $expected
    }
}

Describe "getXlsxNativeRoute" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "読んだブックで印が無ければ C#（空）"; read = @{ Done = $true; Reason = ""; VolatileCells = 0; ForeignCalc = $false; ConditionalNumberFormat = $false }; marks = @(); expected = "" }
        @{ name = "読まなかったブックは理由の種類（: より前）"; read = @{ Done = $false; Reason = "unsupported-format: [DBNum1]" }; marks = @(); expected = "unsupported-format" }
        @{ name = "大きさの上限は size"; read = @{ Done = $false; Reason = "size: part" }; marks = @(); expected = "size" }
        @{ name = "読んだ字の量の上限も size"; read = @{ Done = $false; Reason = "size: text" }; marks = @(); expected = "size" }
        @{ name = "例外の文言は型の名前だけ"; read = @{ Done = $false; Reason = "XmlException: 予期しない <シート名> の文字" }; marks = @(); expected = "XmlException" }
        @{ name = ": の無い理由はそのまま"; read = @{ Done = $false; Reason = "not-zip" }; marks = @(); expected = "not-zip" }
        @{ name = "理由が空でも Excel に回す"; read = @{ Done = $false; Reason = "" }; marks = @(); expected = "unknown" }
        # 印は、今の範囲（xlsxExcelMarks が空）では C# の字で取り込む（揮発性の関数・Excel 以外の道具は保存された値で読む決まり）
        @{ name = "印があっても、回す印に無ければ C#"; read = @{ Done = $true; VolatileCells = 3; ForeignCalc = $true; ConditionalNumberFormat = $true }; marks = @(); expected = "" }
        # 回す範囲を広げたとき（xlsxExcelMarks に足したとき）
        @{ name = "揮発性の関数を回す"; read = @{ Done = $true; VolatileCells = 1; ForeignCalc = $false; ConditionalNumberFormat = $false }; marks = @("volatile"); expected = "volatile" }
        @{ name = "揮発性の関数を回すが、セルが無ければ C#"; read = @{ Done = $true; VolatileCells = 0; ForeignCalc = $true; ConditionalNumberFormat = $false }; marks = @("volatile"); expected = "" }
        @{ name = "Excel 以外の道具を回す"; read = @{ Done = $true; VolatileCells = 0; ForeignCalc = $true; ConditionalNumberFormat = $false }; marks = @("foreign-calc"); expected = "foreign-calc" }
        @{ name = "条件付き書式の表示形式を回す"; read = @{ Done = $true; VolatileCells = 0; ForeignCalc = $false; ConditionalNumberFormat = $true }; marks = @("foreign-calc", "conditional-number-format"); expected = "conditional-number-format" }
        @{ name = "印が 2 つ当たれば、決まった順の先（揮発性の関数）"; read = @{ Done = $true; VolatileCells = 2; ForeignCalc = $true; ConditionalNumberFormat = $false }; marks = @("foreign-calc", "volatile"); expected = "volatile" }
    ) {
        param ($name, $read, $marks, $expected)
        getXlsxNativeRoute $read $marks | Should -Be $expected
    }

    It "既定の回す印（xlsxExcelMarks）は空（今の C# の読み手の範囲をそのまま使う）" {
        @(${xlsxExcelMarks}).Count | Should -Be 0
        getXlsxNativeRoute @{ Done = $true; VolatileCells = 5; ForeignCalc = $true; ConditionalNumberFormat = $true } | Should -Be ""
    }
}

Describe "selectIngestWorker" -Tag Unit {
    BeforeDiscovery {
        function newWorker([int]$busy = 0, [string[]]$owns = @(), [bool]$abandoned = $false) {
            return @{ Busy = $busy; Owns = $owns; Abandoned = $abandoned }
        }
    }

    It "<name>" -TestCases @(
        @{ name = "Office のファイルは、そのアプリの持ち主へ（ほかが空いていても）"
           workers = @((newWorker 0), (newWorker 1 @("Excel")), (newWorker 0)); app = "Excel"; kind = "Worker"; index = 1 }
        @{ name = "持ち主が満杯なら、ほかが空いていても待つ（そのアプリは持ち主だけが扱う）"
           workers = @((newWorker 0), (newWorker 2 @("Excel"))); app = "Excel"; kind = "Wait"; index = -1 }
        @{ name = "持ち主がいなければ、Office を持たないワーカーのうち一番空いているものが持ち主になる"
           workers = @((newWorker 1 @("Word")), (newWorker 1), (newWorker 0)); app = "Excel"; kind = "Worker"; index = 2 }
        @{ name = "持ち主がいなければ、Office を持たないワーカーが全部満杯なら待つ"
           workers = @((newWorker 0 @("Word")), (newWorker 2), (newWorker 2)); app = "Excel"; kind = "Wait"; index = -1 }
        @{ name = "Office を持たないワーカーが 1 つも無いときだけ、空いているワーカーが 2 つ目のアプリを持つ"
           workers = @((newWorker 2 @("Word")), (newWorker 1 @("Excel"))); app = "PowerPoint"; kind = "Worker"; index = 1 }
        @{ name = "Office が要らないファイルは、Office を持たないワーカーを先に（持ち主が空いていても）"
           workers = @((newWorker 0 @("Excel")), (newWorker 1), (newWorker 0)); app = ""; kind = "Worker"; index = 2 }
        @{ name = "Office が要らないファイルは、Office を持たないワーカーが満杯なら、空いている持ち主へ"
           workers = @((newWorker 2), (newWorker 1 @("Excel")), (newWorker 2 @("Word"))); app = ""; kind = "Worker"; index = 1 }
        @{ name = "全部が満杯なら待つ（Office が要らないファイル）"
           workers = @((newWorker 2), (newWorker 2 @("Excel"))); app = ""; kind = "Wait"; index = -1 }
        @{ name = "持ち主が諦めたワーカーなら、そのアプリのファイルは後回し"
           workers = @((newWorker 0 @("PowerPoint") $true), (newWorker 0)); app = "PowerPoint"; kind = "Abandoned"; index = 0 }
        @{ name = "諦めたワーカーには、Office が要らないファイルも渡さない"
           workers = @((newWorker 0 @("PowerPoint") $true), (newWorker 1)); app = ""; kind = "Worker"; index = 1 }
        @{ name = "諦めていないアプリのファイルは、諦めたワーカーがいても持ち主へ"
           workers = @((newWorker 0 @("PowerPoint") $true), (newWorker 1 @("Excel"))); app = "Excel"; kind = "Worker"; index = 1 }
        @{ name = "ワーカーが全部諦めたなら、後回し"
           workers = @((newWorker 0 @("PowerPoint") $true)); app = ""; kind = "Abandoned"; index = -1 }
        @{ name = "ワーカーが全部諦めたなら、持ち主のいるアプリのファイルも番号なしで後回し"
           workers = @((newWorker 0 @("PowerPoint") $true), (newWorker 0 @() $true)); app = "PowerPoint"; kind = "Abandoned"; index = -1 }
        @{ name = "空き具合が同じなら、番号の小さいワーカーへ"
           workers = @((newWorker 1 @("Excel")), (newWorker 1), (newWorker 1)); app = ""; kind = "Worker"; index = 1 }
        @{ name = "Office を持たないワーカーが満杯なら、空き具合が同じ持ち主のうち番号の小さいものへ（Office が要らないファイル）"
           workers = @((newWorker 2), (newWorker 1 @("Excel")), (newWorker 1 @("Word"))); app = ""; kind = "Worker"; index = 1 }
        @{ name = "Office を持たないワーカーが全部諦めていれば、持ち主のいないアプリは空いている持ち主が 2 つ目として持つ"
           workers = @((newWorker 0 @() $true), (newWorker 1 @("Excel"))); app = "Word"; kind = "Worker"; index = 1 }
        @{ name = "回し直し（容量を大きくして呼ぶ）は、持ち主が満杯でも渡す"
           workers = @((newWorker 5 @("Word")), (newWorker 0)); app = "Word"; kind = "Worker"; index = 0; capacity = 1000 }
    ) {
        $cap = if ($capacity) { $capacity } else { 2 }
        $pick = selectIngestWorker $workers $app $cap
        $pick.Kind | Should -Be $kind
        $pick.Index | Should -Be $index
    }
}

Describe "splitCloudItems" -Tag Unit {
    # items: 取り込み対象（Failed が $false）と、前回失敗（Failed が $true）が 1 件ずつ
    It "<name>" -TestCases @(
        @{ name = "ダウンロードしないなら、すべて残す"; retry = $false; include = $false; included = @(); skipped = @("新規.xlsx", "失敗.xlsx") }
        @{ name = "ダウンロードしないなら、失敗分を再取り込みにしても残す"; retry = $true; include = $false; included = @(); skipped = @("新規.xlsx", "失敗.xlsx") }
        @{ name = "ダウンロードするなら、取り込み対象だけ取り込む（失敗分は再取り込みを選んでいなければ残す）"; retry = $false; include = $true; included = @("新規.xlsx"); skipped = @("失敗.xlsx") }
        @{ name = "ダウンロードして、失敗分も再取り込みするなら、すべて取り込む"; retry = $true; include = $true; included = @("新規.xlsx", "失敗.xlsx"); skipped = @() }
    ) {
        param ($name, $retry, $include, $included, $skipped)
        $items = @(
            @{ RelPath = "新規.xlsx"; Failed = $false }
            @{ RelPath = "失敗.xlsx"; Failed = $true }
        )
        $result = splitCloudItems $items $retry $include
        @($result.Included | ForEach-Object { $_.RelPath }) | Should -Be $included
        @($result.Skipped | ForEach-Object { $_.RelPath }) | Should -Be $skipped
    }

    It "空の一覧と `$null でも、空の結果を返す" {
        (splitCloudItems @() $true $true).Included.Count | Should -Be 0
        (splitCloudItems $null $true $true).Skipped.Count | Should -Be 0
    }

    It "要素の無い List[object]（createTargetList が返す形）でも、空の結果を返す" {
        $list = New-Object System.Collections.Generic.List[object]
        $result = splitCloudItems $list $true $true
        $result.Included.Count | Should -Be 0
        $result.Skipped.Count | Should -Be 0
    }
}

Describe "getCloudSkippedCounts" -Tag Unit {
    It "インデックス名ごとに出てきた順で数え、大文字と小文字だけ違う名前はまとめ、<case>だけ違う名前は分ける" -TestCases @(
        @{ case = "ソフトハイフン"; other = "a$([char]0xAD)b" },
        @{ case = "ゼロ幅接合子"; other = "a$([char]0x200D)b" }
    ) {
        param ($case, $other)
        $items = @(
            @{ RelPath = "ab\1.xlsx" }, @{ RelPath = "$other\2.xlsx" }, @{ RelPath = "AB\sub\3.xlsx" }, @{ RelPath = "$other\4.xlsx" }, @{ RelPath = "$other\5.xlsx" }
        )

        $counts = getCloudSkippedCounts $items

        convertToCharCodes @($counts.Keys) | Should -Be (convertToCharCodes @("ab", $other))
        @($counts.Values) | Should -Be @(2, 3)
    }

    It "空なら空" {
        (getCloudSkippedCounts @()).Count | Should -Be 0
    }
}

Describe "convertToPendingRemoveLines / convertFromPendingRemoveLines" -Tag Unit {
    It "記録の行は、組み立てて読み戻すと同じ（重なりは 1 行にまとめ、空の項目は書かない）" {
        $lines = convertToPendingRemoveLines @(
            @{ Folder = "営業\2024"; Name = "A社.xlsx" },
            @{ Folder = "営業\2024"; Name = "A社.xlsx" },
            @{ Folder = "経理"; Name = "b.docx" },
            @{ Folder = ""; Name = "x.xlsx" },
            @{ Folder = "経理"; Name = "" },
            $null
        )

        @($lines).Count | Should -Be 2
        $back = @(convertFromPendingRemoveLines $lines)
        $back.Count | Should -Be 2
        ($back | Where-Object { $_.Folder -eq "営業\2024" }).Name | Should -Be "A社.xlsx"
        ($back | Where-Object { $_.Folder -eq "経理" }).Name | Should -Be "b.docx"
    }

    It "壊れた行（<name>）は飛ばす" -TestCases @(
        @{ name = "タブが無い"; line = "営業A社.xlsx" },
        @{ name = "項目が 3 つ"; line = "営業`tA社.xlsx`t余り" },
        @{ name = "フォルダが空"; line = "`tA社.xlsx" },
        @{ name = "名前が空"; line = "営業`t" },
        @{ name = "空の行"; line = "" }
    ) {
        param ($line)
        @(convertFromPendingRemoveLines @($line, "営業`tok.xlsx")).Count | Should -Be 1
    }

    It "フォルダ・名前が<case>だけ違う行は別の行のまま残し、大文字と小文字だけ違う行は 1 行にまとめる" -TestCases @(
        @{ case = "ソフトハイフン"; other = "a$([char]0xAD)b" },
        @{ case = "ゼロ幅接合子"; other = "a$([char]0x200D)b" }
    ) {
        param ($case, $other)
        $lines = convertToPendingRemoveLines @(
            @{ Folder = "ab"; Name = "x.xlsx" },
            @{ Folder = $other; Name = "x.xlsx" },
            @{ Folder = "営業"; Name = "ab.xlsx" },
            @{ Folder = "営業"; Name = "$other.xlsx" },
            @{ Folder = "AB"; Name = "X.xlsx" }
        )

        # -Be・-Contain はカルチャの比べなので、文字コードの並びで比べる
        $codes = @($lines | ForEach-Object { convertToCharCodes @($_) })
        $codes.Count | Should -Be 4
        foreach ($expected in @("ab`tx.xlsx", "$other`tx.xlsx", "営業`tab.xlsx", "営業`t$other.xlsx")) {
            $codes -ccontains (convertToCharCodes @($expected)) | Should -BeTrue
        }
    }

    It "行が無ければ空" {
        @(convertToPendingRemoveLines @()).Count | Should -Be 0
        @(convertFromPendingRemoveLines @()).Count | Should -Be 0
    }
}

Describe "getFullyIngestedIndexNames" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "名前の有効なフォルダをすべて回した名前だけ返す"; ran = @("C:\a", "C:\b", "C:\c"); folders = @(
            [pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true }, [pscustomobject]@{ Name = "営業"; Path = "C:\b"; Enabled = $true },
            [pscustomobject]@{ Name = "経理"; Path = "C:\c"; Enabled = $true }); expected = @("営業", "経理") }
        @{ name = "同じ名前のフォルダの 1 つだけを回した名前は返さない"; ran = @("C:\a"); folders = @(
            [pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true }, [pscustomobject]@{ Name = "営業"; Path = "C:\b"; Enabled = $true }); expected = @() }
        @{ name = "チェックなしのフォルダは数えない（有効なものをすべて回せばよい）。有効なフォルダが無い名前は返さない"; ran = @("C:\a"); folders = @(
            [pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true }, [pscustomobject]@{ Name = "営業"; Path = "C:\b"; Enabled = $false },
            [pscustomobject]@{ Name = "総務"; Path = "C:\z"; Enabled = $false }); expected = @("営業") }
        @{ name = "パスの大文字・小文字は区別しない"; ran = @("c:\A"); folders = @(
            [pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true }); expected = @("営業") }
        @{ name = "回したフォルダが無ければ空"; ran = @(); folders = @([pscustomobject]@{ Name = "営業"; Path = "C:\a"; Enabled = $true }); expected = @() }
        @{ name = "パスがソフトハイフンだけ違うフォルダは、回していなければ回したとみなさない"; ran = @("C:\ab"); folders = @(
            [pscustomobject]@{ Name = "営業"; Path = "C:\ab"; Enabled = $true }, [pscustomobject]@{ Name = "営業"; Path = "C:\a$([char]0xAD)b"; Enabled = $true }); expected = @() }
        @{ name = "名前がソフトハイフンだけ違うインデックスは、別の名前として数える"; ran = @("C:\a"); folders = @(
            [pscustomobject]@{ Name = "ab"; Path = "C:\a"; Enabled = $true }, [pscustomobject]@{ Name = "a$([char]0xAD)b"; Path = "C:\b"; Enabled = $true }); expected = @("ab") }
    ) {
        param ($name, $ran, $folders, $expected)
        # -Be はカルチャの比べなので、文字コードの並びで比べる
        convertToCharCodes @(getFullyIngestedIndexNames $ran $folders) | Should -Be (convertToCharCodes $expected)
    }
}

Describe "getIndexSelectableExtensions・getIndexTargetExtensions・getTargetExtensionCounts" -Tag Unit {
    It "選べる拡張子は Office 10 個・PDF・テキスト 75 個の 86 個で、重ならず、すべて小文字" {
        $all = @(getIndexSelectableExtensions)
        $all.Count | Should -Be 86
        @($all | Select-Object -Unique).Count | Should -Be 86
        @($all | Where-Object { $_ -cne $_.ToLowerInvariant() }).Count | Should -Be 0
        foreach ($ext in @(${officeExtensions}) + @(${pdfExtensions}) + @(${textExtensions})) { $all | Should -Contain $ext }
    }

    It "<name>" -TestCases @(
        @{ name = "除かなければ 86 個すべて"; excluded = @(); notContain = @(); count = 86 }
        @{ name = "引数を渡さなくても 86 個すべて"; excluded = $null; notContain = @(); count = 86 }
        @{ name = "Office の .xlsx を除く"; excluded = @(".xlsx"); notContain = @(".xlsx"); count = 85 }
        @{ name = "PDF を除く"; excluded = @(".pdf"); notContain = @(".pdf"); count = 85 }
        @{ name = "テキストの .log を除く"; excluded = @(".log"); notContain = @(".log"); count = 85 }
        @{ name = "大文字でも除く"; excluded = @(".XLSX", ".Pdf", ".LOG"); notContain = @(".xlsx", ".pdf", ".log"); count = 83 }
        @{ name = "86 個に無い .exe・.zip を渡しても増えず、減りもしない"; excluded = @(".exe", ".zip"); notContain = @(".exe", ".zip"); count = 86 }
        @{ name = "Office 10 個をすべて除くと PDF とテキストの 76 個"; excluded = @(${officeExtensions}); notContain = @(${officeExtensions}); count = 76 }
    ) {
        param ($name, $excluded, $notContain, $count)
        $result = @(getIndexTargetExtensions $excluded)
        $result.Count | Should -Be $count
        foreach ($extension in $notContain) { $result | Should -Not -Contain $extension }
        # 86 個の外は、渡し方にかかわらず入らない
        $selectable = @(getIndexSelectableExtensions)
        @($result | Where-Object { $selectable -notcontains $_ }).Count | Should -Be 0
    }

    It "選べる並びの順を保つ" {
        $result = @(getIndexTargetExtensions @(".pdf", ".csv"))
        ($result -join ",") | Should -Be ((@(getIndexSelectableExtensions) | Where-Object { $_ -notin @(".pdf", ".csv") }) -join ",")
    }

    It "<name>" -TestCases @(
        @{ name = "空・引数なしは空"; names = @(); expected = "" }
        @{ name = "Office・PDF・テキストを拡張子ごとに数える（大文字・小文字は同じ）"; names = @("a.xlsx", "b.XLSX", "c.pdf", "d.PDF", "e.pdf", "f.txt", "g.docx"); expected = ".docx=1,.pdf=3,.txt=1,.xlsx=2" }
        @{ name = "パスでも拡張子だけを見る"; names = @("C:\data\営業\a.xlsx", "b\c.d\e.csv"); expected = ".csv=1,.xlsx=1" }
        @{ name = "86 個に無い拡張子（.exe・.zip・拡張子なし）は数えない"; names = @("a.exe", "b.zip", "README", "c.pdf"); expected = ".pdf=1" }
    ) {
        param ($name, $names, $expected)
        $counts = getTargetExtensionCounts $names
        (($counts.Keys | Sort-Object | ForEach-Object { "$_=$($counts[$_])" }) -join ",") | Should -Be $expected
    }

    It "引数なしでも例外にならず、空のハッシュテーブルを返す" {
        (getTargetExtensionCounts).Count | Should -Be 0
    }
}
