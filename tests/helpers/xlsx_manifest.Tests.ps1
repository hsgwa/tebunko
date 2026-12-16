# 試験ブックの期待の表を読む関数（tests\helpers\xlsx_manifest.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\xlsx_manifest.ps1"
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $head = "book`texpect`tflags`tanswers`texcept`tfindmiss`tmaker`tspec`tdims`tnote"

    function writeManifest([string[]]$rows) {
        $dir = Join-Path $TestDrive ("m_" + [guid]::NewGuid().ToString("N").Substring(0, 6))
        [void][System.IO.Directory]::CreateDirectory($dir)
        [System.IO.File]::WriteAllText((Join-Path $dir "manifest.tsv"), ((@($head) + $rows) -join "`r`n") + "`r`n", $utf8Bom)
        return $dir
    }
}

Describe "readXlsxManifest" -Tag Unit {
    It "行ごとに、期待・理由・並びの欄を分けて返す（- は空の並び）" {
        $dir = writeManifest @(
            "books/a.xlsx`tread`tforeign,objects`tsave,local`tS!B1`t-`tlegacy`t-`tnf.x,val.y`t説明",
            "reroute/b.xlsx`treroute: FormatException: *`t-`t-`t-`t*`tlegacy`t-`t-`t-")
        $rows = readXlsxManifest $dir
        $rows.Count | Should -Be 2
        $rows[0].Name | Should -Be "a"
        $rows[0].Expect | Should -Be "read"
        ($rows[0].Flags -join "|") | Should -Be "foreign|objects"
        ($rows[0].Answers -join "|") | Should -Be "save|local"
        ($rows[0].Except -join "|") | Should -Be "S!B1"
        @($rows[0].FindMiss).Count | Should -Be 0
        ($rows[0].Dims -join "|") | Should -Be "nf.x|val.y"
        $rows[1].Expect | Should -Be "reroute"
        $rows[1].Reason | Should -Be "FormatException: *"
        ($rows[1].FindMiss -join "|") | Should -Be "*"
    }

    It "同じ book の行が 2 つあれば、行の番号を添えて例外にする" {
        $dir = writeManifest @("books/a.xlsx`tread`t-`t-`t-`t-`tlegacy`t-`t-`t-", "books/a.xlsx`tread`t-`t-`t-`t-`tlegacy`t-`t-`t-")
        { readXlsxManifest $dir } | Should -Throw "*3 行目*books/a.xlsx*2 行目*"
    }

    It "expect が <value> なら、行の番号と値を添えて例外にする" -TestCases @(
        @{ value = "Read" }
        @{ value = "reroute" }
        @{ value = "reroute: " }
        @{ value = "skip" }
    ) {
        $dir = writeManifest @("books/a.xlsx`t$value`t-`t-`t-`t-`tlegacy`t-`t-`t-")
        { readXlsxManifest $dir } | Should -Throw "*2 行目*expect「$value」*"
    }
}

Describe "testXlsxReason" -Tag Unit {
    It "<label>" -TestCases @(
        @{ label = "同じ理由は合う"; actual = "unsupported-format: condat"; expected = "unsupported-format: condat"; result = $true }
        @{ label = "大文字と小文字が違えば合わない"; actual = "unsupported-format: CONDAT"; expected = "unsupported-format: condat"; result = $false }
        @{ label = "末尾の * は前方一致"; actual = "FormatException: 入力文字列の形式が正しくありません。"; expected = "FormatException: *"; result = $true }
        @{ label = "前方が違えば合わない"; actual = "XmlException: x"; expected = "FormatException: *"; result = $false }
    ) {
        testXlsxReason $actual $expected | Should -Be $result
    }
}
