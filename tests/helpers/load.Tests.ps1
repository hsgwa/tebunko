# テストの共通の準備（tests\helpers\load.ps1）のテスト。
Describe "load.ps1" -Tag Io {
    # 1 つのプロセスで多くのテストのファイルを流すと、スクリプトの解析結果の置き場が溢れて捨てられ、クラスのファイルだけが解析し直されることがある。
    # そのあと次のテストのファイルで読み込んでも、クラスとそれを使うファイルの型がそろうこと。
    # 置き場はプロセスで 1 つなので、このプロセスを汚さないよう子プロセスで確かめる
    It "解析結果の置き場が途中で捨てられても、次のファイルでクラスとそれを使う関数の型がそろう" {
        $probe = Join-Path $TestDrive "probe.ps1"
        Set-Content -LiteralPath $probe -Encoding UTF8 -Value @(
            'param([string]$tests)'
            '$ErrorActionPreference = "Stop"'
            'Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase'
            '$clear = [scriptblock].GetMethod("ClearScriptBlockCache", [System.Reflection.BindingFlags]"NonPublic, Static")'
            'foreach ($round in 1, 2) {'
            '    & {'
            '        . "$tests\helpers\load.ps1"'
            '        . "${scriptsDir}\shared\ui\types.ps1"'
            '        . "${scriptsDir}\tebunko\ui\search\result_types.ps1"'
            '        # 1 つ目のファイルの途中で、置き場が溢れて捨てられたのと同じにする（クラスのファイルは置き場から消え、使う側だけが置き場に残る）'
            '        if ($round -eq 1) { [void]$clear.Invoke($null, @()) }'
            '        . "${scriptsDir}\tebunko\ui\search\result_list_view.ps1"'
            '        "$round " + ((Get-Command prepareHitRow).Parameters["row"].ParameterType -eq [HitRow])'
            '    }'
            '}'
        )
        $output = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $probe -tests (Resolve-Path "$PSScriptRoot\..").Path 2>&1
        ($output -join "|") | Should -Be "1 True|2 True"
    }

    # load.ps1 は、置き場を空にする処理が見つからない版では何もしない。テストを流す版（Windows PowerShell 5.1）で見つからなくなったら、
    # 何も言わずに元の落ち方に戻るため、ここで気づく
    It "置き場を空にする処理（ScriptBlock.ClearScriptBlockCache）が、load.ps1 と同じ探し方で見つかる" {
        [scriptblock].GetMethod("ClearScriptBlockCache", [System.Reflection.BindingFlags]"NonPublic, Static") | Should -Not -BeNullOrEmpty
    }
}
