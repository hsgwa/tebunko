# テキストの開き方を選ぶ画面の文言と判断（tebunko\ui\settings\text_open_view.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\settings\text_open_view.ps1"
}

Describe "getTextOpenRows / getTextOpenOptions" -Tag Unit {
    It "固定の一覧と同じ 75 行を同じ順で返し、既定ではエディタで開くのは実行・登録になる拡張子だけ" {
        $rows = @(getTextOpenRows)
        $rows.Count | Should -Be 75
        (($rows | ForEach-Object { $_.Extension }) -join ",") | Should -Be (${textExtensions} -join ",")
        (@($rows | Where-Object { $_.Way -eq "editor" } | ForEach-Object { $_.Extension }) -join ",") | Should -Be (${textNotepadExtensions} -join ",")
    }

    It "実行・登録になる拡張子は選べる開き方が「エディタで開く」だけ、そのほかは 2 つ" {
        foreach ($row in @(getTextOpenRows)) {
            $values = @($row.Options | ForEach-Object { $_.Value })
            if (${textNotepadExtensions} -contains $row.Extension) {
                ($values -join ",") | Should -Be "editor" -Because $row.Extension
            } else {
                ($values -join ",") | Should -Be "default,editor" -Because $row.Extension
            }
            @($row.Options | Where-Object { $_.Text -eq "" }).Count | Should -Be 0
        }
    }

    It "<name>" -TestCases @(
        @{ name = "設定でエディタにした行はエディタ"; notepad = @(".html"); ext = ".html"; way = "editor" }
        @{ name = "設定に無い行は既定のアプリ"; notepad = @(".html"); ext = ".txt"; way = "default" }
        @{ name = "設定が大文字でも当てはまる"; notepad = @(".HTML"); ext = ".html"; way = "editor" }
        @{ name = "実行・登録になる拡張子は設定が空でもエディタ"; notepad = @(); ext = ".bat"; way = "editor" }
    ) {
        param ($name, $notepad, $ext, $way)
        $row = @(getTextOpenRows $notepad) | Where-Object { $_.Extension -eq $ext }
        $row.Way | Should -Be $way
    }
}

Describe "getTextOpenDefaultWay" -Tag Unit {
    It "<extension> の既定は <expected>" -TestCases @(
        @{ extension = ".txt"; expected = "default" }
        @{ extension = ".html"; expected = "default" }
        @{ extension = ".bat"; expected = "editor" }
        @{ extension = ".py"; expected = "editor" }
        @{ extension = ".psd1"; expected = "editor" }
        @{ extension = ".exe"; expected = "default" }
    ) {
        param ($extension, $expected)
        getTextOpenDefaultWay $extension | Should -Be $expected
    }
}


Describe "convertTextOpenRows" -Tag Unit {
    It "選んだ行から、設定に書く配列を作る。実行・登録になる拡張子（常にエディタ）は書かない" {
        $rows = @(
            @{ Extension = ".html"; Way = "editor" }
            @{ Extension = ".txt"; Way = "default" }
            @{ Extension = ".bat"; Way = "editor" }
            @{ Extension = ".css"; Way = "editor" }
        )
        (@(convertTextOpenRows $rows) -join ",") | Should -Be ".html,.css"
    }

    It "固定の一覧に無い拡張子・知らない開き方は捨てる" {
        @(convertTextOpenRows @(@{ Extension = ".exe"; Way = "editor" }, @{ Extension = ".txt"; Way = "ほか" })).Count | Should -Be 0
    }

    It "何も選ばなければ空" {
        @(convertTextOpenRows @()).Count | Should -Be 0
    }

    It "行を作って戻すと、設定の値と同じになる（往復）" {
        (@(convertTextOpenRows @(getTextOpenRows @(".html", ".css"))) -join ",") | Should -Be ".html,.css"
    }
}

Describe "getTextOpenSummary / getTextOpenChangeSummary" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "既定のまま"; notepad = @(); expected = "すべて既定のままです（エディタで開くのは、実行・登録になる 15 個）" }
        @{ name = "2 つをエディタにする"; notepad = @(".html", ".css"); expected = "変更したもの 2 個（エディタで開く）" }
        @{ name = "実行・登録になる拡張子を書いても変えたものに数えない"; notepad = @(".bat"); expected = "すべて既定のままです（エディタで開くのは、実行・登録になる 15 個）" }
    ) {
        param ($name, $notepad, $expected)
        getTextOpenSummary $notepad | Should -Be $expected
    }
}

Describe "getTextOpenListView" -Tag Unit {
    BeforeAll {
        # .csv・.html をエディタにした状態
        $script:rows = @(getTextOpenRows @(".csv", ".html"))
    }

    It "<name>" -TestCases @(
        @{ name = "絞らなければ 75 個すべてと、変更したものの要約"; filter = ""; changedOnly = $false; count = 75; summary = "変更したもの 2 個（エディタで開く）"; empty = $false; header = $true }
        @{ name = "［変更したものだけ］は変えた 2 個だけ"; filter = ""; changedOnly = $true; count = 2; summary = "変更したもの 2 個を表示"; empty = $false; header = $false }
        @{ name = "文字で絞る（先頭の . は有っても無くてもよい。大文字も同じ）"; filter = ".CS"; changedOnly = $false; count = 4; summary = "75 個中 4 個を表示"; empty = $false; header = $false }
        @{ name = "点なしでも同じ"; filter = "html"; changedOnly = $false; count = 1; summary = "75 個中 1 個を表示"; empty = $false; header = $false }
        @{ name = "合うものが無ければ 0 件で一致なし"; filter = "zzz"; changedOnly = $false; count = 0; summary = "75 個中 0 個を表示"; empty = $true; header = $false }
        @{ name = "実行・登録になる形式が見えるときは見出しを出す"; filter = "bat"; changedOnly = $false; count = 1; summary = "75 個中 1 個を表示"; empty = $false; header = $true }
        @{ name = "前後の空白は無視する"; filter = "  html  "; changedOnly = $false; count = 1; summary = "75 個中 1 個を表示"; empty = $false; header = $false }
    ) {
        param ($name, $filter, $changedOnly, $count, $summary, $empty, $header)
        $view = getTextOpenListView $script:rows $filter $changedOnly
        @($view.Visible).Count | Should -Be $count
        $view.Summary | Should -Be $summary
        $view.Empty | Should -Be $empty
        $view.ShowRestrictedHeader | Should -Be $header
    }

    It "見せる拡張子は固定の一覧の順" {
        $view = getTextOpenListView $script:rows "" $false
        ($view.Visible -join ",") | Should -Be (${textExtensions} -join ",")
    }
}

Describe "testTextEditorPath" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "ふつうの .exe"; path = "C:\Program Files\Notepad++\notepad++.exe"; expected = $true }
        @{ name = "拡張子の大文字"; path = "D:\tools\Editor.EXE"; expected = $true }
        @{ name = "空"; path = ""; expected = $false }
        @{ name = "null"; path = $null; expected = $false }
        @{ name = "文字列でない"; path = 5; expected = $false }
        @{ name = "相対パス"; path = "notepad.exe"; expected = $false }
        @{ name = "ドライブ文字だけ"; path = "C:\"; expected = $false }
        @{ name = "UNC"; path = "\\server\share\editor.exe"; expected = $false }
        @{ name = "環境変数"; path = "%SystemRoot%\System32\notepad.exe"; expected = $false }
        @{ name = "引数付き"; path = "C:\tools\editor.exe -n"; expected = $false }
        @{ name = "引用符つき"; path = '"C:\tools\editor.exe"'; expected = $false }
        @{ name = "引用符が途中にある"; path = 'C:\tools\"x".exe'; expected = $false }
        @{ name = "[ ] を含む（Start-Process がワイルドカードとして扱う）"; path = "C:\tools[1]\editor.exe"; expected = $false }
        @{ name = "* を含む"; path = "C:\tools\ed*.exe"; expected = $false }
        @{ name = "? を含む"; path = "C:\tools\ed?.exe"; expected = $false }
        @{ name = ".. を含む"; path = "C:\tools\..\editor.exe"; expected = $false }
        @{ name = ".exe でない"; path = "C:\tools\editor.bat"; expected = $false }
        @{ name = ".exe でない（.com）"; path = "C:\tools\editor.com"; expected = $false }
        @{ name = ".exe で終わらない"; path = "C:\tools\editor.exe.txt"; expected = $false }
        @{ name = "スクリプトを動かすプログラム（powershell.exe）"; path = "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"; expected = $false }
        @{ name = "スクリプトを動かすプログラム（大文字の PWSH.EXE）"; path = "C:\Program Files\PowerShell\7\PWSH.EXE"; expected = $false }
        @{ name = "スクリプトを動かすプログラム（python.exe）"; path = "C:\Python\python.exe"; expected = $false }
        @{ name = "8.3 の短い名前（POWERS~1.EXE。表に当たらずに powershell.exe を指せる）"; path = "C:\Windows\System32\WINDOW~1\v1.0\POWERS~1.EXE"; expected = $false }
        @{ name = "8.3 の短い名前（フォルダだけ短い）"; path = "C:\PROGRA~1\Editor\editor.exe"; expected = $false }
        @{ name = "別のデータストリーム（a.exe:powershell.exe）"; path = "C:\x\a.exe:powershell.exe"; expected = $false }
        @{ name = "別のデータストリーム（フォルダの途中の :）"; path = "C:\x:y\editor.exe"; expected = $false }
        @{ name = "conhost.exe"; path = "C:\Windows\System32\conhost.exe"; expected = $false }
        @{ name = "wt.exe（Windows Terminal）"; path = "C:\Users\test\AppData\Local\Microsoft\WindowsApps\wt.exe"; expected = $false }
        @{ name = "名前が似ているだけのエディタは通る（pythonista.exe・cmdr.exe）"; path = "C:\tools\cmdr.exe"; expected = $true }
    ) {
        param ($name, $path, $expected)
        testTextEditorPath $path | Should -Be $expected
    }
}

Describe "testTextEditorDenied" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "powershell.exe"; path = "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"; expected = $true }
        @{ name = "pwsh.exe（大文字）"; path = "D:\PWSH.EXE"; expected = $true }
        @{ name = "powershell_ise.exe"; path = "C:\x\powershell_ise.exe"; expected = $true }
        @{ name = "wscript.exe"; path = "C:\x\wscript.exe"; expected = $true }
        @{ name = "cscript.exe"; path = "C:\x\cscript.exe"; expected = $true }
        @{ name = "mshta.exe"; path = "C:\x\mshta.exe"; expected = $true }
        @{ name = "cmd.exe"; path = "C:\x\cmd.exe"; expected = $true }
        @{ name = "conhost.exe"; path = "C:\x\conhost.exe"; expected = $true }
        @{ name = "wt.exe"; path = "C:\x\wt.exe"; expected = $true }
        @{ name = "python.exe"; path = "C:\x\python.exe"; expected = $true }
        @{ name = "pythonw.exe"; path = "C:\x\pythonw.exe"; expected = $true }
        @{ name = "node.exe"; path = "C:\x\node.exe"; expected = $true }
        @{ name = "regedit.exe"; path = "C:\Windows\regedit.exe"; expected = $true }
        @{ name = "rundll32.exe"; path = "C:\Windows\System32\rundll32.exe"; expected = $true }
        @{ name = "msbuild.exe"; path = "C:\x\msbuild.exe"; expected = $true }
        @{ name = "explorer.exe"; path = "C:\Windows\explorer.exe"; expected = $true }
        @{ name = "フォルダ区切りが / でも同じ"; path = "C:/x/powershell.exe"; expected = $true }
        @{ name = "拡張子が無くても同じ（名前だけ）"; path = "C:\x\Powershell"; expected = $true }
        @{ name = "末尾の . や空白は Windows が無視するので同じ"; path = "C:\x\powershell.exe. "; expected = $true }
        @{ name = "ふつうのエディタ（notepad++.exe）は拒まない"; path = "C:\Program Files\Notepad++\notepad++.exe"; expected = $false }
        @{ name = "名前が似ているだけ（cmdr.exe・pythonista.exe）は拒まない"; path = "C:\x\pythonista.exe"; expected = $false }
        @{ name = "フォルダ名が powershell でもファイル名が違えば拒まない"; path = "C:\powershell\editor.exe"; expected = $false }
        @{ name = "空"; path = ""; expected = $false }
        @{ name = "null"; path = $null; expected = $false }
    ) {
        param ($name, $path, $expected)
        testTextEditorDenied $path | Should -Be $expected
    }

    It "拒む表の名前は、すべて小文字で拡張子が付かない" {
        @(${textEditorDenyNames} | Where-Object { $_ -cne $_.ToLowerInvariant() -or $_.EndsWith(".exe") }).Count | Should -Be 0
    }
}

Describe "getTextEditorDenyKey" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "大文字・前後の空白・末尾の . を整える"; value = " PowerShell.EXE. "; expected = "powershell" }
        @{ name = ".mui を 1 回、そのあと .exe を 1 回外す"; value = "Cmd.Exe.MUI"; expected = "cmd" }
        @{ name = ".dll も外す"; value = "pwsh.dll"; expected = "pwsh" }
        @{ name = "繰り返しては外さない"; value = "a.exe.exe"; expected = "a.exe" }
    ) {
        param ($name, $value, $expected)
        getTextEditorDenyKey $value | Should -Be $expected
    }
}

Describe "testTextEditorDeniedByVersion" -Tag Unit {
    It "<name>" -TestCases @(
        @{ name = "PowerShell.EXE.MUI"; original = "PowerShell.EXE.MUI"; internal = ""; expected = $true }
        @{ name = "拡張子なしの内部名 POWERSHELL"; original = ""; internal = "POWERSHELL"; expected = $true }
        @{ name = "Cmd.Exe.MUI"; original = "Cmd.Exe.MUI"; internal = ""; expected = $true }
        @{ name = "pwsh.dll"; original = "pwsh.dll"; internal = ""; expected = $true }
        @{ name = "python.exe"; original = "python.exe"; internal = ""; expected = $true }
        @{ name = "wscript.exe"; original = "wscript.exe"; internal = ""; expected = $true }
        @{ name = "内部名だけが当たっても拒む"; original = "editor.exe"; internal = "cmd"; expected = $true }
        @{ name = "ふつうのエディタ（notepad++.exe）は拒まない"; original = "notepad++.exe"; internal = "notepad++"; expected = $false }
        @{ name = "NOTEPAD.EXE.MUI は拒まない"; original = "NOTEPAD.EXE.MUI"; internal = "Notepad"; expected = $false }
        @{ name = "外すのは .mui を 1 回、そのあと .exe か .dll を 1 回だけ（繰り返さない）"; original = "powershell.exe.exe"; internal = ""; expected = $false }
        @{ name = "どちらも空"; original = ""; internal = ""; expected = $false }
        @{ name = "どちらも null"; original = $null; internal = $null; expected = $false }
    ) {
        param ($name, $original, $internal, $expected)
        testTextEditorDeniedByVersion $original $internal | Should -Be $expected
    }
}

Describe "getTextEditorChoice / getTextEditorLabel / addTextEditorNotice" -Tag Unit {
    BeforeAll {
        $script:notepad = "C:\Windows\System32\notepad.exe"
    }

    It "<name>" -TestCases @(
        @{ name = "空はメモ帳（知らせなし）"; configured = ""; exists = $false; path = "C:\Windows\System32\notepad.exe"; notice = $false }
        @{ name = "null もメモ帳"; configured = $null; exists = $false; path = "C:\Windows\System32\notepad.exe"; notice = $false }
        @{ name = "形が正しく、ファイルがあれば、そのプログラム"; configured = "D:\tools\editor.exe"; exists = $true; path = "D:\tools\editor.exe"; notice = $false }
        @{ name = "ファイルが無ければメモ帳（知らせる）"; configured = "D:\tools\editor.exe"; exists = $false; path = "C:\Windows\System32\notepad.exe"; notice = $true }
        @{ name = "形が正しくなければ、ファイルがあってもメモ帳（知らせる）"; configured = "D:\tools\editor.bat"; exists = $true; path = "C:\Windows\System32\notepad.exe"; notice = $true }
        @{ name = "引数付きはメモ帳（知らせる）"; configured = "D:\tools\editor.exe /a"; exists = $true; path = "C:\Windows\System32\notepad.exe"; notice = $true }
    ) {
        param ($name, $configured, $exists, $path, $notice)
        $choice = getTextEditorChoice $configured $exists $script:notepad
        $choice.Path | Should -Be $path
        ($choice.Notice -ne "") | Should -Be $notice
        if ($notice) {
            $choice.Notice | Should -Be "設定のエディタ（textEditorPath）が使えないため、メモ帳で開きます。"
        }
    }

    It "スクリプトを動かすプログラムは、ファイルがあってもメモ帳で開き、それ専用の知らせを出す（保存済みの設定に書いてあっても）" -TestCases @(
        @{ configured = "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe" }
        @{ configured = "C:\Python\PYTHON.EXE" }
        @{ configured = "C:\Windows\System32\cmd.exe" }
    ) {
        param ($configured)
        $choice = getTextEditorChoice $configured $true $script:notepad
        $choice.Path | Should -Be $script:notepad
        $choice.Notice | Should -Be "設定のエディタ（textEditorPath）は、スクリプトを動かすプログラムのため使えません。メモ帳で開きます。"
    }

    It "名前は通っても、版の情報（<name>）で決まる" -TestCases @(
        @{ name = "元の名前がスクリプトを動かすプログラム"; names = @{ Ok = $true; OriginalFilename = "PowerShell.EXE.MUI"; InternalName = "POWERSHELL" }; denied = $true; notice = "設定のエディタ（textEditorPath）は、スクリプトを動かすプログラムのため使えません。メモ帳で開きます。" }
        @{ name = "読み取りに失敗（Ok が false）"; names = @{ Ok = $false; OriginalFilename = ""; InternalName = "" }; denied = $true; notice = "設定のエディタ（textEditorPath）が使えないため、メモ帳で開きます。" }
        @{ name = "版の情報が空"; names = @{ Ok = $true; OriginalFilename = ""; InternalName = "" }; denied = $false; notice = "" }
        @{ name = "ふつうのエディタ"; names = @{ Ok = $true; OriginalFilename = "NOTEPAD.EXE.MUI"; InternalName = "Notepad" }; denied = $false; notice = "" }
        @{ name = "hashtable でない値は読めなかった扱い"; names = ([pscustomobject]@{ Ok = $true; OriginalFilename = ""; InternalName = "" }); denied = $true; notice = "設定のエディタ（textEditorPath）が使えないため、メモ帳で開きます。" }
        @{ name = "省略（読んでいない）"; names = $null; denied = $false; notice = "" }
    ) {
        param ($name, $names, $denied, $notice)
        $choice = getTextEditorChoice "D:\tools\editor.exe" $true $script:notepad $names
        $choice.Path | Should -Be $(if ($denied) { $script:notepad } else { "D:\tools\editor.exe" })
        $choice.Notice | Should -Be $notice
    }

    It "エディタの名前は、設定が空・使えない値なら「メモ帳（既定）」、使える値ならファイル名" -TestCases @(
        @{ configured = "C:\Windows\System32\cmd.exe"; expected = "メモ帳（既定）" }
        @{ configured = ""; expected = "メモ帳（既定）" }
        @{ configured = "D:\tools\editor.bat"; expected = "メモ帳（既定）" }
        @{ configured = "D:\tools\MyEditor.exe"; expected = "MyEditor" }
    ) {
        param ($name, $configured, $expected)
        getTextEditorLabel $configured | Should -Be $expected
    }

    It "ステータスの文に、知らせがあれば後ろに足す" {
        addTextEditorNotice "エディタで開きました：a.bat" "" | Should -Be "エディタで開きました：a.bat"
        addTextEditorNotice "エディタで開きました：a.bat" "使えません。" | Should -Be "エディタで開きました：a.bat 使えません。"
    }
}

Describe "getTextOpenWayText / getTextOpenDialogTexts" -Tag Unit {
    It "<way> の文言" -TestCases @(
        @{ way = "default"; expected = "既定のアプリで開く" }
        @{ way = "editor"; expected = "エディタで開く" }
        @{ way = "ほか"; expected = "" }
    ) {
        param ($way, $expected)
        getTextOpenWayText $way | Should -Be $expected
    }

    It "エディタの説明にエディタの名前が入る" {
        ((getTextOpenDialogTexts).EditorSettingsHint -f (getTextEditorLabel "")) | Should -Be "「エディタで開く」に使うアプリです。今はメモ帳（既定）です。"
        ((getTextOpenDialogTexts).EditorSettingsHint -f (getTextEditorLabel "C:\Tools\sakura.exe")) | Should -Be "「エディタで開く」に使うアプリです。今はsakuraです。"
    }

    It "ダイアログの説明は、エディタが選べること（既定はメモ帳）を言う" {
        (getTextOpenDialogTexts).Note | Should -BeLike "*「エディタで開く」は、下の「エディタ」のアプリ（既定はメモ帳）で開きます。*"
    }

    It "ダイアログの文言がそろっている" {
        $texts = getTextOpenDialogTexts
        foreach ($key in @("Title", "Note", "Extension", "Way", "Reset", "Ok", "Cancel", "ChangedOnly", "FilterPlaceholder", "Empty", "RestrictedHeader", "RestrictedNote", "EditorTitle", "EditorHint", "Change", "SettingsHint", "EditorSettingsHint", "ResetEditor", "EditorPickTitle", "EditorDenied", "EditorInvalid")) {
            $texts[$key] | Should -Not -BeNullOrEmpty -Because $key
        }
    }
}

Describe "getTextEditorPickResult / getTextEditorPathText / testTextEditorResetEnabled" -Tag Unit {
    BeforeAll {
        $script:denied = (getTextOpenDialogTexts).EditorDenied
        $script:invalid = (getTextOpenDialogTexts).EditorInvalid
        $script:okNames = @{ Ok = $true; OriginalFilename = "sakura.exe"; InternalName = "sakura" }
    }

    It "<name>" -TestCases @(
        @{ name = "通る（ファイルあり）"; path = "C:\Tools\sakura.exe"; exists = $true; names = @{ Ok = $true; OriginalFilename = "sakura.exe"; InternalName = "sakura" }; ok = $true; message = "" }
        @{ name = "版の情報の元の名前が空なら通る"; path = "C:\Tools\sakura.exe"; exists = $true; names = @{ Ok = $true; OriginalFilename = ""; InternalName = "" }; ok = $true; message = "" }
        @{ name = "拒む表の名前（powershell.exe）は 1 つ目の文言"; path = "C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"; exists = $true; names = @{ Ok = $true; OriginalFilename = "PowerShell.EXE.MUI"; InternalName = "" }; ok = $false; message = "denied" }
        @{ name = "名前だけ見て拒む（ファイルが無くても 1 つ目）"; path = "powershell.exe"; exists = $false; names = $null; ok = $false; message = "denied" }
        @{ name = "名前は通るが元の名前が PowerShell.EXE.MUI なら 1 つ目の文言"; path = "C:\Tools\myedit.exe"; exists = $true; names = @{ Ok = $true; OriginalFilename = "PowerShell.EXE.MUI"; InternalName = "" }; ok = $false; message = "denied" }
        @{ name = "内部名が拒む表に当たれば 1 つ目の文言"; path = "C:\Tools\myedit.exe"; exists = $true; names = @{ Ok = $true; OriginalFilename = ""; InternalName = "cmd" }; ok = $false; message = "denied" }
        @{ name = "UNC は 2 つ目の文言"; path = "\\srv\a.exe"; exists = $true; names = @{ Ok = $true; OriginalFilename = ""; InternalName = "" }; ok = $false; message = "invalid" }
        @{ name = "相対パスは 2 つ目の文言"; path = "sakura.exe"; exists = $true; names = @{ Ok = $true; OriginalFilename = ""; InternalName = "" }; ok = $false; message = "invalid" }
        @{ name = ".exe でないものは 2 つ目の文言"; path = "C:\Tools\a.bat"; exists = $true; names = @{ Ok = $true; OriginalFilename = ""; InternalName = "" }; ok = $false; message = "invalid" }
        @{ name = "ファイルが無ければ 2 つ目の文言"; path = "C:\Tools\sakura.exe"; exists = $false; names = $null; ok = $false; message = "invalid" }
        @{ name = "版の情報の読み取りに失敗（Ok が false）なら 2 つ目の文言"; path = "C:\Tools\sakura.exe"; exists = $true; names = @{ Ok = $false; OriginalFilename = ""; InternalName = "" }; ok = $false; message = "invalid" }
        @{ name = "版の情報を渡さなければ 2 つ目の文言"; path = "C:\Tools\sakura.exe"; exists = $true; names = $null; ok = $false; message = "invalid" }
    ) {
        param ($name, $path, $exists, $names, $ok, $message)
        $result = getTextEditorPickResult $path $exists $names
        $result.Ok | Should -Be $ok
        $expected = switch ($message) { "denied" { $script:denied } "invalid" { $script:invalid } default { "" } }
        $result.Message | Should -Be $expected
    }

    It "文言は、拒む表は「スクリプトを動かせるため」、ほかは「ドライブから始まる場所にある .exe」" {
        $script:denied | Should -Be "このプログラムはスクリプトを動かせるため、エディタにできません。"
        $script:invalid | Should -Be "このファイルはエディタに指定できません。ドライブから始まる場所にある .exe を選んでください。"
    }

    It "getTextEditorPathText: <name>" -TestCases @(
        @{ name = "選んだエディタ"; configured = "C:\Tools\sakura.exe"; expected = "C:\Tools\sakura.exe" }
        @{ name = "空（メモ帳）"; configured = ""; expected = "" }
        @{ name = "使えない形の値"; configured = "powershell.exe"; expected = "" }
        @{ name = "文字列でない値"; configured = $null; expected = "" }
    ) {
        param ($name, $configured, $expected)
        getTextEditorPathText $configured | Should -Be $expected
    }

    It "testTextEditorResetEnabled: <name>" -TestCases @(
        @{ name = "選んだエディタ"; configured = "C:\Tools\sakura.exe"; expected = $true }
        @{ name = "使えない形の値も戻せる"; configured = "powershell.exe"; expected = $true }
        @{ name = "空"; configured = ""; expected = $false }
        @{ name = "文字列でない値"; configured = $null; expected = $false }
    ) {
        param ($name, $configured, $expected)
        testTextEditorResetEnabled $configured | Should -Be $expected
    }
}
