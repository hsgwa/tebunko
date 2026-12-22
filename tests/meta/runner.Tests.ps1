# テストの実行口（tests\run.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\helpers\load.ps1"
}

Describe "テストの実行口" -Tag Meta {
    BeforeAll {
        # pre-commit フックと同じく powershell.exe -File で呼ぶ。-File ではカンマ区切りのタグが 1 つの文字列で渡る。
        # 子のプロセスでは、$TestDrive に置いた 1 件だけのテストを動かす（本物のテストを全部読み込むと遅いため）
        $runner = "$here\run.ps1"
        $sample = "$TestDrive\sample.Tests.ps1"
        Set-Content -LiteralPath $sample -Encoding UTF8 -Value @(
            'Describe "見本" -Tag Unit {'
            '    It "通る" { 1 | Should -Be 1 }'
            '}'
        )
        function invokeRunner([string]$tag) {
            & powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $runner -Path $sample -Tag $tag -Quiet | Out-Null
            $LASTEXITCODE
        }

        # Gui（本物の画面を開くテスト）の見本。既定では流さず、-Tag Gui と -All で流す
        $guiSample = "$TestDrive\gui_sample.Tests.ps1"
        Set-Content -LiteralPath $guiSample -Encoding UTF8 -Value @(
            'Describe "画面の見本" -Tag Gui {'
            '    It "通る" { 1 | Should -Be 1 }'
            '}'
        )
        function invokeGuiRunner([string[]]$arguments) {
            & powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $runner -Path $guiSample @arguments -Quiet | Out-Null
            $LASTEXITCODE
        }

        # GuiPerf（画面のもっさりの場面の計測）の見本。既定でも -All でも -Tag Gui でも流さず、-Tag GuiPerf でだけ流す
        $perfSample = "$TestDrive\gui_perf_sample.Tests.ps1"
        Set-Content -LiteralPath $perfSample -Encoding UTF8 -Value @(
            'Describe "計測の見本" -Tag GuiPerf {'
            '    It "通る" { 1 | Should -Be 1 }'
            '}'
        )
        function invokePerfRunner([string[]]$arguments) {
            & powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $runner -Path $perfSample @arguments -Quiet | Out-Null
            $LASTEXITCODE
        }
    }

    It "GuiPerf のテストは <case>（0 件で失敗なら 1）" -TestCases @(
        @{ Case = "既定では流さない"; Arguments = @(); Expected = 1 }
        @{ Case = "-All でも流さない"; Arguments = @("-All"); Expected = 1 }
        @{ Case = "-Tag Gui では流さない"; Arguments = @("-Tag", "Gui"); Expected = 1 }
        @{ Case = "-Tag GuiPerf で流す"; Arguments = @("-Tag", "GuiPerf"); Expected = 0 }
    ) {
        invokePerfRunner $Arguments | Should -Be $Expected
    }

    It "実行したテストが 0 件なら失敗にする" {
        invokeRunner "NoSuchTag" | Should -Be 1
    }

    It "-File で渡したカンマ区切りのタグを分けて受け取る" {
        invokeRunner "NoSuchTag,Unit" | Should -Be 0
    }

    It "Gui のテストは既定では流さない（0 件で失敗）" {
        invokeGuiRunner @() | Should -Be 1
    }

    It "-Tag に明示した Gui は、既定で外すタグでも流す" {
        invokeGuiRunner @("-Tag", "Gui") | Should -Be 0
    }

    It "-All は Gui も流す" {
        invokeGuiRunner @("-All") | Should -Be 0
    }

    It "名前・-TestCases の値・失敗の文言に XML で使えない文字があっても、結果の XML を書き、失敗の数を終了コードにする" {
        # 制御文字（RS）と対になっていないサロゲートを、名前に出る値・出ない値・失敗の文言に置く
        $controlSample = "$TestDrive\control_sample.Tests.ps1"
        Set-Content -LiteralPath $controlSample -Encoding UTF8 -Value @(
            'Describe "制御文字の見本" -Tag Unit {'
            '    It "名前に出る <name>" -TestCases @(@{ name = "a$([char]0x1E)b" }) { param ($name) 1 | Should -Be 1 }'
            '    It "名前に出ない" -TestCases @(@{ text = "前$([char]0xD800)後" }, @{ text = "c$([char]0x1E)" }) { param ($text) 1 | Should -Be 1 }'
            '    It "失敗の文言に出る" { "x$([char]0x1E)y" | Should -Be "x" }'
            '}'
        )
        $xmlPath = "$TestDrive\control_results.xml"
        & powershell.exe -NoProfile -ExecutionPolicy RemoteSigned -File $runner -Path $controlSample -ResultFile $xmlPath -Quiet | Out-Null
        $LASTEXITCODE | Should -Be 1
        $xml = New-Object System.Xml.XmlDocument
        $xml.Load($xmlPath)
        @($xml.SelectNodes("//test-case")).Count | Should -Be 4
        @($xml.SelectNodes("//test-case[@result='Failure']")).Count | Should -Be 1
        $xml.SelectSingleNode("//test-case[@result='Failure']/failure/message").InnerText | Should -Match ([regex]::Escape('\u001E'))
    }
}
