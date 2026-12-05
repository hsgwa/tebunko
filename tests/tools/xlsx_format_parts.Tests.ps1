# .xlsx の書式を件数で数える道具が共有する部品（tools\xlsx_format_parts.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\tools\xlsx_format_parts.ps1"
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
}

Describe "getFormatParts" -Tag Unit {
    It "書式コード <code> は、部品の種類 <parts> に分ける（中身は返さない）" -TestCases @(
        @{ code = '0.00'; parts = @("数値だけ") }
        @{ code = 'yyyy"年"m"月"d"日"'; parts = @("文字の部品", "日付") }
        @{ code = '[$-F800]dddd, mmmm dd, yyyy'; parts = @("システムの日付時刻", "曜日・月名", "日付") }
        @{ code = '[DBNum1]General'; parts = @("漢数字", "標準") }
        @{ code = '[Red][<0]#,##0;#,##0'; parts = @("条件", "色", "区切り") }
        @{ code = 'h:mm AM/PM'; parts = @("時刻") }
        @{ code = '[h]:mm:ss'; parts = @("経過時間", "時刻") }
        @{ code = '# ?/?'; parts = @("分数") }
        @{ code = '0.0%'; parts = @("パーセント") }
        @{ code = '#,##0,'; parts = @("千単位で割る") }
        @{ code = '¥#,##0_);@'; parts = @("空白(_)", "通貨の記号", "区切り", "文字(@)") }
        @{ code = 'ggge"年"'; parts = @("文字の部品", "和暦") }
        @{ code = '0.00E+00'; parts = @("指数") }
    ) {
        param ($code, $parts)
        @(getFormatParts $code | ForEach-Object { $_ }) | Sort-Object | Should -Be ($parts | Sort-Object)
    }

    It '文字の部品（"…" と \x）の中の字は、日付などの部品として読まない' {
        @(getFormatParts '"yyyy"0\d' | ForEach-Object { $_ }) | Should -Be @("文字の部品")
    }

    It "揮発性の関数を見分ける: <formula> → <expected>" -TestCases @(
        @{ formula = "TODAY()+1"; expected = $true }
        @{ formula = "rand() * 2"; expected = $true }
        @{ formula = "INDIRECT(A1)"; expected = $true }
        @{ formula = "SUM(A1:A3)"; expected = $false }
        @{ formula = "MYTODAY(1)"; expected = $false }
    ) {
        param ($formula, $expected)
        ($formula -match ${volatileFunctionPattern}) | Should -Be $expected
    }
}

Describe "readEntryXml" -Tag Io {
    It "ZIP の部品を XML で読み、無ければ `$null を返す" {
        $path = Join-Path $TestDrive "a.zip"
        $stream = [System.IO.File]::Create($path)
        $zip = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Create)
        $writer = New-Object System.IO.StreamWriter($zip.CreateEntry("xl/workbook.xml").Open())
        $writer.Write("<workbook><sheets/></workbook>")
        $writer.Dispose()
        $zip.Dispose()
        $stream.Dispose()
        $read = [System.IO.Compression.ZipFile]::OpenRead($path)
        try {
            (readEntryXml $read "xl/workbook.xml").DocumentElement.LocalName | Should -Be "workbook"
            readEntryXml $read "xl/styles.xml" | Should -BeNullOrEmpty
        } finally {
            $read.Dispose()
        }
    }
}
