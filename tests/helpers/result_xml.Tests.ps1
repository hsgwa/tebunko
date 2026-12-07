# protectXmlText・protectResultForXml（tests\helpers\result_xml.ps1）のテスト。
BeforeAll {
    . "$PSScriptRoot\result_xml.ps1"
}

Describe "protectXmlText" -Tag Unit {
    # 入力は ScriptBlock で渡す（制御文字を -TestCases の値に置くと、この表自体が XML で使えない値を持つため）
    It "XML で使えない文字を \uXXXX にし、使える文字はそのまま: <case>" -TestCases @(
        @{ case = "RS（U+001E）"; text = { "a$([char]0x1E)b" }; expected = { 'a\u001Eb' } }
        @{ case = "NUL と U+001F"; text = { "$([char]0)x$([char]0x1F)" }; expected = { '\u0000x\u001F' } }
        @{ case = "上位だけのサロゲート"; text = { "前$([char]0xD800)後" }; expected = { '前\uD800後' } }
        @{ case = "下位だけのサロゲート"; text = { "$([char]0xDC00)" }; expected = { '\uDC00' } }
        @{ case = "U+FFFE"; text = { "$([char]0xFFFE)" }; expected = { '\uFFFE' } }
        @{ case = "タブ・改行・CR・日本語"; text = { "あ`tい`r`nう" }; expected = { "あ`tい`r`nう" } }
        @{ case = "対になったサロゲート（絵文字）"; text = { "$([char]0xD83D)$([char]0xDE00)" }; expected = { "$([char]0xD83D)$([char]0xDE00)" } }
        @{ case = "空"; text = { "" }; expected = { "" } }
    ) {
        param ($case, $text, $expected)
        protectXmlText (& $text) | Should -BeExactly (& $expected)
    }

    It "置き換えが要らないときは、同じ文字列を返す" {
        $text = "見積書"
        [object]::ReferenceEquals((protectXmlText $text), $text) | Should -BeTrue
    }
}

Describe "protectResultItemForXml" -Tag Unit {
    It "名前・-TestCases の値・失敗の文言と場所を置き換え、使える値と文字列でない値はそのまま残す" {
        $record = New-Object System.Management.Automation.ErrorRecord ((New-Object System.Exception "x")), "id", "NotSpecified", $null
        $record | Add-Member -NotePropertyName DisplayErrorMessage -NotePropertyValue "期待 a$([char]0x1E)b"
        $record | Add-Member -NotePropertyName DisplayStackTrace -NotePropertyValue "at $([char]0x1F)"
        $item = [pscustomobject]@{
            Name = "<name>"; ExpandedName = "名前$([char]0x1E)"; ExpandedPath = "外.名前$([char]0x1E)"
            Data = @{ text = "本文$([char]0x1E)"; count = 3; words = @("a", "b$([char]0x1C)"); plain = "普通" }
            ErrorRecord = @($record)
        }
        protectResultItemForXml $item
        $item.Name | Should -BeExactly "<name>"
        $item.ExpandedName | Should -BeExactly '名前\u001E'
        $item.ExpandedPath | Should -BeExactly '外.名前\u001E'
        $item.Data.text | Should -BeExactly '本文\u001E'
        $item.Data.count | Should -Be 3
        $item.Data.count | Should -BeOfType [int]
        $item.Data.words | Should -BeExactly 'a b\u001C'
        $item.Data.plain | Should -BeExactly "普通"
        $record.DisplayErrorMessage | Should -BeExactly '期待 a\u001Eb'
        $record.DisplayStackTrace | Should -BeExactly 'at \u001F'
    }
}

Describe "protectResultForXml" -Tag Unit {
    It "入れ子のブロックとその中のテストを、すべて置き換える" {
        $test = [pscustomobject]@{ Name = "t"; ExpandedName = "t$([char]0x1E)"; ExpandedPath = "p"; Data = $null; ErrorRecord = @() }
        $inner = [pscustomobject]@{ Name = "内"; ExpandedName = "内$([char]0x1E)"; ExpandedPath = "外.内"; ErrorRecord = @(); Tests = @($test); Blocks = @() }
        $outer = [pscustomobject]@{ Name = "外"; ExpandedName = "外"; ExpandedPath = "外"; ErrorRecord = @(); Tests = @(); Blocks = @($inner) }
        protectResultForXml ([pscustomobject]@{ Containers = @([pscustomobject]@{ Blocks = @($outer) }) })
        $inner.ExpandedName | Should -BeExactly '内\u001E'
        $test.ExpandedName | Should -BeExactly 't\u001E'
    }
}
