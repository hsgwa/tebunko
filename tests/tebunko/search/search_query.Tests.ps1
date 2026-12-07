# 検索条件の組み立て（tebunko\search\search_query.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
}

Describe "newSearchRegex" -Tag Unit {
    It "文字どおりなら記号をそのまま探し、既定は大文字と小文字を区別しない" {
        $regex = (newSearchRegex "C++ (株)").Regex
        $regex.IsMatch("c++ (株)") | Should -Be $true
        $regex.IsMatch("C (株)") | Should -Be $false
    }

    It "正規表現として不正なワードは文字どおりにする" {
        $result = newSearchRegex "(" $false
        $result.SimpleMatch | Should -Be $true
        $result.Regex.IsMatch("a(b") | Should -Be $true
    }

    It "大文字と小文字を区別できる" {
        (newSearchRegex "ID" $true $true).Regex.IsMatch("社員id") | Should -Be $false
        (newSearchRegex "ID" $true $true).Regex.IsMatch("社員ID") | Should -Be $true
    }
}

Describe "getRegexScanMode" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "改行に一致しえず、行の外を見ない正規表現は lines"; patterns = @([regex]::Escape("C++ (株) a`tb"), "見積.*確定", "^abc$", "[a-z0-9]+", "\d{3}-\w+", "(?:a|b)(?<n>c)\k<n>", "\bID\b", "[]a]"); expected = "lines" }
        @{ name = "改行に一致しうる・行の外を見る正規表現は filter"; patterns = @("見積\s確定", "[^,]+", "\W", "\x0A", "\p{L}", "a(?=b)", "(?<=a)b", "[\t-z]", "(a)\1"); expected = "filter" }
        @{ name = "全文では 1 行と結果が変わりうる正規表現は scan"; patterns = @("\Aabc", "abc\z", "abc\Z", "\Gabc", "a(?!b)", "(?<!a)b", "(?i)abc", "(?s)a.b", "(?(a)b|c)"); expected = "scan" }
        @{ name = "文字どおりのワードの改行は lines にしない"; patterns = @([regex]::Escape("a`nb")); expected = "filter" }
        @{ name = "改行・タブの文字をそのまま含む正規表現は filter"; patterns = @("a`tb", "[`n]"); expected = "filter" }
        @{ name = "末尾が \ だけで終わる（書きかけの）正規表現は scan（安全側）"; patterns = @("abc\"); expected = "scan" }
        @{ name = "アトミックグループ・' で囲む名前付きグループ・改行に一致しない \S は lines"; patterns = @("(?>ab+)c", "(?'n'a)\k'n'", "\S+", "[\]\-]"); expected = "lines" }
        @{ name = "コメント・インラインのオプションは scan"; patterns = @("a(?#コメント)b", "(?m)^a", "(?x) a b"); expected = "scan" }
        @{ name = "空の正規表現は lines（どの行にも一致する）"; patterns = @(""); expected = "lines" }
    ) {
        param ($name, $patterns, $expected)
        foreach ($pattern in $patterns) {
            getRegexScanMode $pattern | Should -Be $expected
        }
    }
}

Describe "newPlaceExclude" -Tag Unit {
    It "どちらも検索するなら `$null" {
        newPlaceExclude $true $true | Should -Be $null
    }

    It "外す種類の場所（名前の末尾）だけに一致する" {
        $shapes = newPlaceExclude $false $true
        $shapes.IsMatch("売上[図形]") | Should -Be $true
        $shapes.IsMatch("売上[コメント]") | Should -Be $false
        $shapes.IsMatch("売上") | Should -Be $false
        $both = newPlaceExclude $false $false
        $both.IsMatch("売上[図形]") | Should -Be $true
        $both.IsMatch("売上[コメント]") | Should -Be $true
        $both.IsMatch("ページ001") | Should -Be $false
    }

    It "埋め込みの場所は、図形を外すときに外れ、コメントだけを外すときは外れない" {
        $noShape = newPlaceExclude $false $true
        $noShape.IsMatch("ページ001[埋め込み1]") | Should -Be $true
        $noShape.IsMatch("ページ001[埋め込み]") | Should -Be $false
        (newPlaceExclude $true $false).IsMatch("ページ001[埋め込み1]") | Should -Be $false
    }
}

Describe "newFileKindFilter" -Tag Unit {
    # kinds: 選んだ種類、matches / misses: 作った条件に当たる・当たらない名前
    It "<name>" -TestCases @(
        @{ name = "すべての種類なら絞り込まない"; kinds = @("excel", "word", "powerpoint", "text", "pdf"); matches = @(); misses = @(); empty = $true }
        @{ name = "空なら絞り込まない"; kinds = @(); matches = @(); misses = @(); empty = $true }
        @{ name = "知らない種類だけなら絞り込まない"; kinds = @("zip"); matches = @(); misses = @(); empty = $true }
        @{ name = "pdf は .pdf だけ"; kinds = @("pdf"); empty = $false
           matches = @("a.pdf", "a.PDF"); misses = @("a.xlsx", "a.docx", "a.txt", "a.pdf.bak") }
        @{ name = "excel は Excel の拡張子だけ"; kinds = @("excel"); empty = $false
           matches = @("a.xlsx", "a.XLSM", "a.xls", "a.xlsb"); misses = @("a.docx", "a.pptx", "a.txt", "a.xlsx.bak") }
        @{ name = "word は Word の拡張子だけ"; kinds = @("word"); empty = $false
           matches = @("a.docx", "a.docm", "a.doc"); misses = @("a.xlsx", "a.ppt", "a.md") }
        @{ name = "powerpoint は PowerPoint の拡張子だけ"; kinds = @("powerpoint"); empty = $false
           matches = @("a.pptx", "a.pptm", "a.ppt"); misses = @("a.docx", "a.xls", "a.csv") }
        @{ name = "text は拡張子の一覧のもの"; kinds = @("text"); empty = $false
           matches = @("a.txt", "a.CSV", "a.ps1"); misses = @("a.xlsx", "a.docx", "a.pptx", "a.pdf") }
        @{ name = "複数の種類は和集合"; kinds = @("excel", "text"); empty = $false
           matches = @("a.xlsx", "a.txt"); misses = @("a.docx", "a.ppt") }
    ) {
        param ($name, $kinds, $matches, $misses, $empty)
        $text = newFileKindFilter $kinds
        if ($empty) {
            $text | Should -Be ""
            return
        }
        $filter = newFileFilter $text
        $filter.Exclude | Should -Be $null
        foreach ($file in $matches) {
            $filter.Include.IsMatch($file) | Should -Be $true -Because $file
        }
        foreach ($file in $misses) {
            $filter.Include.IsMatch($file) | Should -Be $false -Because $file
        }
    }
}

Describe "newFileFilter" -Tag Unit {
    It "; で区切ったワイルドカードで含め、! で始まるもので除く" {
        $filter = newFileFilter "*.xlsx；見積 ; !*old*"
        $filter.Include.IsMatch("A社.XLSX") | Should -Be $true
        $filter.Include.IsMatch("2024見積書.docx") | Should -Be $true
        $filter.Include.IsMatch("報告書.docx") | Should -Be $false
        $filter.Exclude.IsMatch("A社_old.xlsx") | Should -Be $true
    }

    It "空なら条件なし" {
        $filter = newFileFilter "  "
        $filter.Include | Should -Be $null
        $filter.Exclude | Should -Be $null
    }

    It "? は任意の1文字、ほかの記号は文字どおり" {
        $filter = newFileFilter "v?.[確定].xlsx"
        $filter.Include.IsMatch("v1.[確定].xlsx") | Should -Be $true
        $filter.Include.IsMatch("v1x[確定].xlsx") | Should -Be $false
    }

    It "除外だけなら Include は `$null（除外に当たらないものはすべて対象）" {
        $filter = newFileFilter "！*old*"
        $filter.Include | Should -Be $null
        $filter.Exclude.IsMatch("A社_OLD.xlsx") | Should -Be $true
    }

    It "! や ; だけ・空の項目は無視する" {
        $filter = newFileFilter "!;;； ; ! "
        $filter.Include | Should -Be $null
        $filter.Exclude | Should -Be $null
    }

    It "ワイルドカードは名前全体に一致させる（*.xlsx は .xlsx.bak に当たらない）" {
        $filter = newFileFilter "*.xlsx"
        $filter.Include.IsMatch("a.xlsx") | Should -Be $true
        $filter.Include.IsMatch("a.xlsx.bak") | Should -Be $false
    }

    It "正規表現の記号（( ) + ^ $ など）を含む名前も文字どおりに部分一致させる" {
        $filter = newFileFilter "(1)+`$^"
        $filter.Include.IsMatch("見積(1)+`$^版.xlsx") | Should -Be $true
        $filter.Include.IsMatch("見積1.xlsx") | Should -Be $false
    }
}

Describe "truncateHitLine" -Tag Unit {
    BeforeAll {
        # 一致の位置を testIndex 文字目とする、長さ 3000 の行（先頭からの通し番号を並べて作り、切った範囲が分かるようにする）
        $longLine = (0..2999 | ForEach-Object { [string]([char](0x30 + ($_ % 10))) }) -join ""
    }

    It "hitLineMaxChars（1000文字）以下ならそのまま返す" {
        $line = "a" * 1000
        truncateHitLine $line 500 | Should -Be $line
        (truncateHitLine $line -1) | Should -Be $line
    }

    It "一致の位置が分からない（-1）ときは先頭から1000文字取り、末尾に … を付ける" {
        $result = truncateHitLine $longLine -1
        $result.Length | Should -Be 1001
        $result.Substring(0, 1000) | Should -Be $longLine.Substring(0, 1000)
        $result.Substring(1000) | Should -Be "…"
    }

    It "一致の位置が先頭付近なら、先頭から1000文字（先頭に … は付かず、末尾に付く）" {
        $result = truncateHitLine $longLine 10
        $result.Substring(0, 1000) | Should -Be $longLine.Substring(0, 1000)
        $result.EndsWith("…") | Should -Be $true
        $result.StartsWith("…") | Should -Be $false
    }

    It "一致の位置が中ほどなら、200文字前から1000文字取り、両端に … を付ける" {
        $result = truncateHitLine $longLine 1500
        $result.Length | Should -Be 1002
        $result.Substring(0, 1) | Should -Be "…"
        $result.Substring(1, 1000) | Should -Be $longLine.Substring(1300, 1000)
        $result.Substring(1001, 1) | Should -Be "…"
    }

    It "一致の位置が末尾付近なら、切り取った範囲が行の末尾に届き、末尾には … が付かない（届いた範囲は1000文字に満たないことがある）" {
        $result = truncateHitLine $longLine 2990
        $start = 2990 - 200  # 2790（200文字前）
        $expectedCore = $longLine.Substring($start, $longLine.Length - $start)  # 末尾まで（210文字）
        $result | Should -Be ("…" + $expectedCore)
    }
}

Describe "testHitFilter" -Tag Unit {
    It "<Name>" -ForEach @(
        @{ Name = "絞り込みが空なら、すべて合う"; Book = "見積.xlsx"; Filter = ""; Expected = $true }
        @{ Name = "ファイル名の一部に合う"; Book = "見積.xlsx"; Filter = "見積"; Expected = $true }
        @{ Name = "大文字・小文字を区別しない"; Book = "Report.XLSX"; Filter = "report"; Expected = $true }
        @{ Name = "合わなければ除く"; Book = "見積.xlsx"; Filter = "請求"; Expected = $false }
        @{ Name = "ファイル名が空でも、絞り込みがあれば合わない"; Book = ""; Filter = "a"; Expected = $false }
    ) {
        testHitFilter $Book $Filter | Should -Be $Expected
    }
}

Describe "getNarrowSearchReason" -Tag Unit {
    BeforeAll {
        function newNarrowBase([hashtable]$over = @{}) {
            $base = @{
                Word = "見積"; SimpleMatch = $true; CaseSensitive = $false; FileFilter = ""; IncludeShapes = $true; IncludeComments = $true
                Folders = @(@{ Root = "C:\idx"; RelPath = ""; Recurse = $true }); WorkDir = "C:\ws"; Limit = 10000
            }
            foreach ($key in $over.Keys) { $base[$key] = $over[$key] }
            return $base
        }
    }

    It "<name>" -TestCases @(
        @{ name = "文字どおりの語が長くなる"; prev = @{}; next = @{ Word = "見積書" }; expected = "Narrow" }
        @{ name = "前に足す"; prev = @{ Word = "積書" }; next = @{ Word = "見積書" }; expected = "Narrow" }
        @{ name = "空白も文字"; prev = @{}; next = @{ Word = "見積 書類" }; expected = "Narrow" }
        @{ name = "区別しない（大文字・小文字）"; prev = @{ Word = "abc" }; next = @{ Word = "ABCD" }; expected = "Narrow" }
        @{ name = "区別する（同じ大文字・小文字）"; prev = @{ Word = "abc"; CaseSensitive = $true }; next = @{ Word = "abcd"; CaseSensitive = $true }; expected = "Narrow" }
        @{ name = "区別するとき大文字・小文字が違えば含まない"; prev = @{ Word = "abc"; CaseSensitive = $true }; next = @{ Word = "ABCD"; CaseSensitive = $true }; expected = "NotContained" }
        @{ name = "全角は含まない"; prev = @{ Word = "abc" }; next = @{ Word = "ＡＢＣＤ" }; expected = "NotContained" }
        @{ name = "同じ語は絞らない"; prev = @{}; next = @{ Word = "見積" }; expected = "NotLonger" }
        @{ name = "短い語は絞らない"; prev = @{ Word = "見積書" }; next = @{ Word = "見積" }; expected = "NotLonger" }
        @{ name = "含まない語"; prev = @{}; next = @{ Word = "見本あ" }; expected = "NotContained" }
        @{ name = "正規表現オンでも記号が無ければ絞る"; prev = @{ SimpleMatch = $false }; next = @{ Word = "見積書"; SimpleMatch = $false }; expected = "Narrow" }
        @{ name = "不正な正規表現は文字どおり"; prev = @{ Word = "見積("; SimpleMatch = $false }; next = @{ Word = "見積(書"; SimpleMatch = $false }; expected = "Narrow" }
        @{ name = "新しい語が正規表現"; prev = @{ SimpleMatch = $false }; next = @{ Word = "見積.書"; SimpleMatch = $false }; expected = "Regex" }
        @{ name = "正規表現オンで空白を含む語"; prev = @{ SimpleMatch = $false }; next = @{ Word = "見積 書"; SimpleMatch = $false }; expected = "Regex" }
        @{ name = "OR の正規表現"; prev = @{ Word = "見積|請求"; SimpleMatch = $false }; next = @{ Word = "見積|請求書"; SimpleMatch = $false }; expected = "Regex" }
        @{ name = "正規表現の前の語"; prev = @{ Word = "見積."; SimpleMatch = $false }; next = @{ Word = "見積.書"; SimpleMatch = $false }; expected = "Regex" }
        @{ name = "区別を変えた"; prev = @{}; next = @{ Word = "見積書"; CaseSensitive = $true }; expected = "Condition" }
        @{ name = "対象ファイルの種類を足した"; prev = @{ FileFilter = "*.xlsx" }; next = @{ Word = "見積書"; FileFilter = "*.xlsx;*.docx" }; expected = "Condition" }
        @{ name = "図形を外した"; prev = @{}; next = @{ Word = "見積書"; IncludeShapes = $false }; expected = "Condition" }
        @{ name = "コメントを外した"; prev = @{}; next = @{ Word = "見積書"; IncludeComments = $false }; expected = "Condition" }
        @{ name = "ファイル名を足した"; prev = @{}; next = @{ Word = "見積書"; IncludeFileNames = $true }; expected = "Condition" }
        @{ name = "ファイル名も検索したまま"; prev = @{ IncludeFileNames = $true }; next = @{ Word = "見積書"; IncludeFileNames = $true }; expected = "Narrow" }
        @{ name = "フォルダ名も照合するかが違う"; prev = @{ IncludeFileNames = $true }; next = @{ Word = "見積書"; IncludeFileNames = $true; IncludeFolderNames = $true }; expected = "Condition" }
        @{ name = "検索対象を足した"; prev = @{}; next = @{ Word = "見積書"; Folders = @(@{ Root = "C:\idx"; RelPath = ""; Recurse = $true }, @{ Root = "C:\other"; RelPath = ""; Recurse = $true }) }; expected = "Condition" }
        @{ name = "検索対象の Recurse が違う"; prev = @{}; next = @{ Word = "見積書"; Folders = @(@{ Root = "C:\idx"; RelPath = ""; Recurse = $false }) }; expected = "Condition" }
        @{ name = "ワークスペースが違う"; prev = @{}; next = @{ Word = "見積書"; WorkDir = "C:\ws2" }; expected = "Condition" }
        @{ name = "上限が違う"; prev = @{}; next = @{ Word = "見積書"; Limit = 100 }; expected = "Condition" }
        @{ name = "検索対象の文字列とハッシュは同じ"; prev = @{ Folders = @("C:\IDX") }; next = @{ Word = "見積書" }; expected = "Narrow" }
        @{ name = "上限なし"; prev = @{ Limit = 0 }; next = @{ Word = "見積書"; Limit = 0 }; expected = "NoLimit" }
    ) {
        $previous = newNarrowBase $prev
        $request = newNarrowBase $next
        getNarrowSearchReason $previous $request | Should -Be $expected
    }

    It "前の記録が無ければ NoRecord" {
        getNarrowSearchReason $null (newNarrowBase @{ Word = "見積書" }) | Should -Be "NoRecord"
    }
}

Describe "検索語・検索対象の比べ（前の結果の使い回し）" -Tag Unit {
    It "testLiteralSearchWord: <word>（正規表現 <regex>）は <expected>" -TestCases @(
        @{ word = "見積"; regex = $false; expected = $true }
        @{ word = "見積"; regex = $true; expected = $true }
        @{ word = "見積.書"; regex = $true; expected = $false }
        @{ word = "見積 書"; regex = $true; expected = $false }
        @{ word = "見積("; regex = $true; expected = $true }
    ) {
        testLiteralSearchWord $word (!$regex) | Should -Be $expected
    }

    It "toSearchFolderKeys: 文字列とハッシュは同じ形になる" {
        $a = @(toSearchFolderKeys @("C:\IDX"))
        $b = @(toSearchFolderKeys @(@{ Root = "c:\idx"; RelPath = "\"; Recurse = $true }))
        $a | Should -Be $b
    }
}

Describe "selectFileNameTargets" -Tag Unit {
    BeforeAll {
        $script:relPaths = [string[]]@("営業\2024\見積\A社.xlsx", "営業\B社.docx", "営業\2024\c.txt", "Z\規程.pdf", "名前だけ")
    }

    It "<name>" -TestCases @(
        @{ name = "根を選ぶと全部（インデックス名だけの行は外す）"; folders = @("C:\ws\store\content"); expected = @("Z\規程.pdf", "営業\2024\c.txt", "営業\2024\見積\A社.xlsx", "営業\B社.docx") }
        @{ name = "インデックスを選ぶ"; folders = @(@{ Root = "C:\ws\store\content"; RelPath = "営業"; Recurse = $true }); expected = @("営業\2024\c.txt", "営業\2024\見積\A社.xlsx", "営業\B社.docx") }
        @{ name = "直下だけ"; folders = @(@{ Root = "C:\ws\store\content\"; RelPath = "\営業\2024"; Recurse = $false }); expected = @("営業\2024\c.txt") }
        @{ name = "大文字と小文字・名前の途中で切らない"; folders = @(@{ Root = "c:\WS\store\content"; RelPath = "営業\202"; Recurse = $true }); expected = @() }
        @{ name = "根の違う検索対象は使わない"; folders = @(@{ Root = "C:\other"; RelPath = "営業"; Recurse = $true }); expected = @() }
        @{ name = "重なった検索対象でも 1 回"; folders = @(@{ Root = "C:\ws\store\content"; RelPath = "営業"; Recurse = $true }, @{ Root = "C:\ws\store\content"; RelPath = "営業\2024"; Recurse = $false }); expected = @("営業\2024\c.txt", "営業\2024\見積\A社.xlsx", "営業\B社.docx") }
    ) {
        $targets = selectFileNameTargets $script:relPaths $folders "C:\ws\store\content"
        @($targets | ForEach-Object { "$($_.RelDir)\$($_.Book)" }) | Should -Be $expected
    }

    It "照合する文字はインデックス名を外した相対パス" {
        $targets = selectFileNameTargets @("営業\2024\見積\A社.xlsx") @("C:\ws\store\content") "C:\ws\store\content"
        $targets[0].Text | Should -Be "2024\見積\A社.xlsx"
        $targets[0].Book | Should -Be "A社.xlsx"
        $targets[0].RelDir | Should -Be "営業\2024\見積"
        $targets[0].Failed | Should -Be $false
        $targets[0].Error | Should -Be ""
    }

    It "失敗の行は、取り込み一覧の「エラー」の列を理由に持つ（相対パスの大文字と小文字は区別しない）" {
        $errors = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $errors["営業\B社.DOCX"] = "読み取りパスワードが設定されているため開けません"
        $targets = selectFileNameTargets $script:relPaths @("C:\ws\store\content") "C:\ws\store\content" $errors
        $failed = @($targets | Where-Object { $_.Failed })
        $failed.Count | Should -Be 1
        $failed[0].Book | Should -Be "B社.docx"
        $failed[0].Error | Should -Be "読み取りパスワードが設定されているため開けません"
    }
}

Describe "matchFileNames" -Tag Unit {
    BeforeAll {
        $script:targets = selectFileNameTargets ([string[]]@("営業\見積\A社見積.xlsx", "営業\見積\B社.docx", "営業\請求\見積メモ.txt", "営業\請求\C社.xlsx")) @("C:\c") "C:\c"
    }

    It "<name>" -TestCases @(
        @{ name = "フォルダ名にも一致し、1 ファイル 1 件"; folders = $true; word = "見積"; simple = $true; case = $false; filter = ""; limit = 0; books = @("A社見積.xlsx", "B社.docx", "見積メモ.txt"); count = 3 }
        @{ name = "名前だけなら、フォルダ名には一致しない"; folders = $false; word = "見積"; simple = $true; case = $false; filter = ""; limit = 0; books = @("A社見積.xlsx", "見積メモ.txt"); count = 2 }
        @{ name = "インデックス名には一致しない"; folders = $true; word = "営業"; simple = $true; case = $false; filter = ""; limit = 0; books = @(); count = 0 }
        @{ name = "種類のチップ（元のファイル名で判定）"; folders = $true; word = "見積"; simple = $true; case = $false; filter = "*.xlsx"; limit = 0; books = @("A社見積.xlsx"); count = 1 }
        @{ name = "正規表現"; folders = $true; word = "^請求\\.+社"; simple = $false; case = $false; filter = ""; limit = 0; books = @("C社.xlsx"); count = 1 }
        @{ name = "名前だけなら、フォルダからの正規表現は一致しない"; folders = $false; word = "^請求\\.+社"; simple = $false; case = $false; filter = ""; limit = 0; books = @(); count = 0 }
        @{ name = "大文字と小文字の区別"; folders = $true; word = "XLSX"; simple = $true; case = $true; filter = ""; limit = 0; books = @(); count = 0 }
        @{ name = "区別しなければ一致"; folders = $true; word = "XLSX"; simple = $true; case = $false; filter = ""; limit = 0; books = @("A社見積.xlsx", "C社.xlsx"); count = 2 }
        @{ name = "上限を超えた分は数えるだけ"; folders = $true; word = "見積"; simple = $true; case = $false; filter = ""; limit = 2; books = @("A社見積.xlsx", "B社.docx"); count = 3 }
    ) {
        $found = matchFileNames $script:targets (newSearchRegex $word $simple $case) (newFileFilter $filter) "C:\c" $limit -folderNames $folders
        @($found.Hits | ForEach-Object { $_.Book }) | Should -Be $books
        $found.Count | Should -Be $count
        $found.Cancelled | Should -Be $false
    }

    It "ヒットは本文と同じ項目で、場所は空・行番号は 0・該当行は照合した文字（<name>）" -TestCases @(
        @{ name = "名前だけ"; folders = $false; line = "B社.docx" }
        @{ name = "フォルダ名も含む"; folders = $true; line = "見積\B社.docx" }
    ) {
        $hit = (matchFileNames $script:targets (newSearchRegex "B社") (newFileFilter "") "C:\c" -folderNames $folders).Hits[0]
        $hit.Root | Should -Be "C:\c"
        $hit.RelPath | Should -Be ""
        $hit.RelDir | Should -Be "営業\見積"
        $hit.FileName | Should -Be "B社.docx"
        $hit.Book | Should -Be "B社.docx"
        $hit.Location | Should -Be ""
        $hit.LineNumber | Should -Be 0
        $hit.Line | Should -Be $line
        $hit.FolderMatch | Should -Be $false
        $hit.IngestFailed | Should -Be $false
        $hit.IngestError | Should -Be ""
    }

    It "FolderMatch: フォルダ名だけに一致したヒットだけが立つ" {
        $found = matchFileNames $script:targets (newSearchRegex "見積") (newFileFilter "") "C:\c" -folderNames $true
        @($found.Hits | ForEach-Object { "$($_.Book)=$($_.FolderMatch)" }) | Should -Be @("A社見積.xlsx=False", "B社.docx=True", "見積メモ.txt=False")
    }

    It "取り込みに失敗したファイルのヒットは、失敗と理由を持つ" {
        $errors = @{ "営業\請求\C社.xlsx" = "開けません" }
        $targets = selectFileNameTargets ([string[]]@("営業\請求\C社.xlsx")) @("C:\c") "C:\c" $errors
        $hit = (matchFileNames $targets (newSearchRegex "C社") (newFileFilter "") "C:\c").Hits[0]
        $hit.IngestFailed | Should -Be $true
        $hit.IngestError | Should -Be "開けません"
    }

    It "止める印が立っていれば照合せずに Cancelled" {
        $found = matchFileNames $script:targets (newSearchRegex "見積") (newFileFilter "") "C:\c" 0 @{ Stop = $true }
        $found.Cancelled | Should -Be $true
        $found.Hits.Count | Should -Be 0
    }
}
