# 名前（ファイル名・フォルダのパス・インデックス名・シート名など）を、カルチャの比べで比べる形が scripts/ に新しく入らないことを確かめる。
# PowerShell の -eq・-ne・-contains・-in・@{}・[ordered]@{}・Sort-Object -Unique・Select-Object -Unique はカルチャの比べで、
# ソフトハイフンなどの文字だけが違う名前を同じとみなし、別のものを取り違える。名前は序数の比べ（scripts/shared/core/text.ps1 の
# testSameName・testSameNameExactly・testNameInList・newNameTable・newOrderedNameTable・getUniqueNames・getSortedNames）で比べる。
#
# 見分け方（AST で読むだけ。本体は読み込まない）:
#   Unique  : Sort-Object・Select-Object の -Unique、Get-Unique（名前かどうかは見分けない。名前でなければ一覧に載せる）
#             （Group-Object は、ソフトハイフンだけ違う名前を別のまとまりにする（Windows PowerShell 5.1 で確かめた）ので見ない）
#   Compare : -eq・-ne・-contains・-notcontains・-in・-notin（-i・-c 付きも）で、両辺が決まった値（文字列・数・$null・$true・$false・
#             ${名前} の定数・文字列だけの配列・[int] などの型の変換・.Count・.Length・比べの結果）でなく、どちらかの辺の書き方が名前らしいもの
#   Table   : 空の @{}・[ordered]@{} を入れた変数を、名前らしい書き方の鍵で引く（[鍵]・ContainsKey・Contains・Remove）もの
# 名前らしい書き方: Name・Path・Folder・Dir・Location・Place・Sheet・Book・RelPath・FullName（複数形・…Name のような語の終わりも）と、
# 相対パス・インデックス名・元のフォルダ・名前。型の書き方（[System.IO.Path] など）は見ない。
# 名前でないもの（XAML の部品の名前・プロセス名・決まった語の一覧など）は、許可の一覧に理由つきで載せる。
BeforeAll {
    ${scriptsRoot} = (Resolve-Path "$PSScriptRoot\..\..\scripts").Path

    ${compareOperators} = @("Ieq", "Ine", "Ceq", "Cne", "Icontains", "Inotcontains", "Ccontains", "Cnotcontains", "Iin", "Inotin", "Cin", "Cnotin")
    ${nameWordPattern} = '(?i:(?<![a-z])(?:names?|paths?|folders?|dirs?|locations?|places?|sheets?|books?|relpath|fullname)(?![a-z]))|[a-z0-9](?:Names?|Paths?|Folders?|Dirs?|Locations?|Places?|Sheets?|Books?)(?![a-z])|相対パス|インデックス名|元のフォルダ|名前'

    # 許可の一覧: Rule（Unique・Compare・Table）・File（scripts/ からの相対パス）・Code（見つかった書き方の先頭。空白は 1 つにまとめ、
    # 先頭が同じものをすべて許す）・Reason。名前（利用者のファイル・フォルダ・インデックス・シートの名前）でないものだけを載せる
    ${compareAllowed} = @(
        @{ Rule = "Compare"; File = "shared\core\version.ps1"; Code = '$tags[$name] -eq $sha'; Reason = "配布物を作る道具の git のタグ名（利用者の名前でない）" }
        @{ Rule = "Table"; File = "shared\core\version.ps1"; Code = '$tags['; Reason = "配布物を作る道具の git のタグ名（利用者の名前でない）" }
        @{ Rule = "Compare"; File = "shared\office\office_app.ps1"; Code = '$process.ProcessName -'; Reason = "Office のプロセス名（EXCEL など。決まった名前）" }
        @{ Rule = "Compare"; File = "shared\office\office_app.ps1"; Code = '$started.ProcessName -eq $info.Process'; Reason = "Office のプロセス名（EXCEL など。決まった名前）" }
        @{ Rule = "Compare"; File = "shared\office\office_app.ps1"; Code = '$processNames -contains $process.ProcessName'; Reason = "Office のプロセス名（EXCEL など。決まった名前）" }
        @{ Rule = "Compare"; File = "shared\office\office_app.ps1"; Code = '$functionNames -notcontains'; Reason = "このツールの関数名（決まった名前）" }
        @{ Rule = "Table"; File = "shared\office\office_app.ps1"; Code = '$script:apps'; Reason = "Office のアプリの名前（Excel・Word・PowerPoint。決まった名前）" }
        @{ Rule = "Compare"; File = "shared\office\office_process.ps1"; Code = '$process.ProcessName -'; Reason = "Office のプロセス名（EXCEL など。決まった名前）" }
        @{ Rule = "Compare"; File = "shared\office\office_process.ps1"; Code = '$record.ProcessName -eq $process.ProcessName'; Reason = "Office のプロセス名（EXCEL など。決まった名前）" }
        @{ Rule = "Compare"; File = "shared\office\office_reader.ps1"; Code = '$_.NamespaceURI -eq $nsSheetDrawing'; Reason = "XML の名前空間（決まった URI）" }
        @{ Rule = "Compare"; File = "shared\office\office_reader.ps1"; Code = '$reader.NamespaceURI -eq $nsSheet'; Reason = "XML の名前空間（決まった URI）" }
        @{ Rule = "Compare"; File = "shared\office\office_reader.ps1"; Code = '$sub.NamespaceURI -eq $nsSheet'; Reason = "XML の名前空間（決まった URI）" }
        @{ Rule = "Table"; File = "shared\office\office_reader.ps1"; Code = '$texts'; Reason = "ヘッダー・フッターの XML の要素名（oddHeader など。決まった名前）" }
        @{ Rule = "Table"; File = "shared\ui\shell.ps1"; Code = '$ctrl[$name]'; Reason = "画面の部品の名前（XAML の x:Name。決まった名前）" }
        @{ Rule = "Table"; File = "shared\ui\shell.ps1"; Code = '$script:uiWorks'; Reason = "画面の裏の仕事の名前（コードが付ける決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\core\settings.ps1"; Code = '$name -ne $traceName'; Reason = "処理の記録の種類の名前（決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\core\settings.ps1"; Code = '$knownNames -contains $_'; Reason = "処理の記録の種類の名前（決まった名前）" }
        @{ Rule = "Table"; File = "tebunko\core\settings.ps1"; Code = '$option'; Reason = "検索の設定の項目名（決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\index\index_name.ps1"; Code = '$_.Value -eq $kindName'; Reason = "場所の種類のファイル名（shape など。決まった名前）" }
        @{ Rule = "Table"; File = "tebunko\indexer\ingest_timing.ps1"; Code = '$this.Stages'; Reason = "取り込みの段の名前（決まった名前）" }
        @{ Rule = "Table"; File = "tebunko\indexer\ingest_timing.ps1"; Code = '$stageTable[$name]'; Reason = "取り込みの段の名前（決まった名前）" }
        @{ Rule = "Table"; File = "tebunko\ui\about_dialog.ps1"; Code = '$ctrl[$name]'; Reason = "画面の部品の名前（XAML の x:Name。決まった名前）" }
        @{ Rule = "Table"; File = "tebunko\ui\indexing_tab.ps1"; Code = '$ctrl[$name]'; Reason = "画面の部品の名前（XAML の x:Name。決まった名前）" }
        @{ Rule = "Table"; File = "tebunko\ui\leftover_dialog.ps1"; Code = '$ctrl[$name]'; Reason = "画面の部品の名前（XAML の x:Name。決まった名前）" }
        @{ Rule = "Table"; File = "tebunko\ui\index\index_archive.ps1"; Code = '$ctrl[$name]'; Reason = "画面の部品の名前（XAML の x:Name。決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\ui\leftover_view.ps1"; Code = '$_.ProcessName -eq $name'; Reason = "Office のプロセス名（EXCEL など。決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\ui\open_source.ps1"; Code = '$sheet.Name -eq $location'; Reason = "Excel もソフトハイフンだけ違うシート名を同じ名前とみなし、1 つのブックに並べられない（findExcelSheet）" }
        @{ Rule = "Compare"; File = "tebunko\ui\open_source.ps1"; Code = '(toSafeFileName $sheet.Name) -eq $location'; Reason = "Excel もソフトハイフンだけ違うシート名を同じ名前とみなし、1 つのブックに並べられない（findExcelSheet）" }
        @{ Rule = "Compare"; File = "tebunko\ui\result_list.ps1"; Code = '$_.SortMemberPath -eq $script:resultSort.Property'; Reason = "表の列の項目名（決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\ui\shell\nav.ps1"; Code = '$script:currentScreen -eq $name'; Reason = "画面の名前（SearchTab など。決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\ui\shell\nav.ps1"; Code = '$ui.NavList.SelectedItem -ne $ui[$name]'; Reason = "画面の名前（SearchTab など。決まった名前）" }
        @{ Rule = "Compare"; File = "tebunko\ui\shell\nav_view.ps1"; Code = '@(getScreenOrder) -contains $name'; Reason = "画面の名前（SearchTab など。決まった名前）" }
    )

    function testNameLike([string]$text) {
        # 書き方が名前らしいか（型の書き方は除いて見る）
        $stripped = [regex]::Replace($text, '\[[A-Za-z_.]+(\[\])?\]', '')
        return [regex]::IsMatch($stripped, ${nameWordPattern})
    }

    function testFixedValue($ast) {
        # 決まった値（名前と比べても、名前どうしの比べにならないもの）か
        if ($ast -is [System.Management.Automation.Language.ConstantExpressionAst]) { return $true }        # 文字列・数
        if ($ast -is [System.Management.Automation.Language.ExpandableStringExpressionAst]) { return $true }
        if ($ast -is [System.Management.Automation.Language.VariableExpressionAst]) {
            $path = $ast.VariablePath
            if ($path.UserPath -in @("null", "true", "false")) { return $true }
            # ${名前} の定数（スコープの付かない、{} で囲んだ変数。このリポジトリでは決まった値に使う）
            if ($ast.Extent.Text.StartsWith('${') -and $path.UserPath -notmatch ':') { return $true }
            return $false
        }
        if ($ast -is [System.Management.Automation.Language.ConvertExpressionAst]) {
            # [string] 以外への変換（[int]・[bool] など）は、名前の比べでない
            return ($ast.Type.TypeName.FullName -notmatch '^(string|System\.String)$')
        }
        if ($ast -is [System.Management.Automation.Language.MemberExpressionAst] -and $ast.Member.Extent.Text -in @("Count", "Length")) { return $true }  # 数
        if ($ast -is [System.Management.Automation.Language.BinaryExpressionAst]) { return $true }            # 比べの結果（真偽）
        if ($ast -is [System.Management.Automation.Language.UnaryExpressionAst]) { return $true }
        if ($ast -is [System.Management.Automation.Language.ArrayLiteralAst]) {
            return (@($ast.Elements | Where-Object { -not (testFixedValue $_) }).Count -eq 0)
        }
        if ($ast -is [System.Management.Automation.Language.ArrayExpressionAst] -or $ast -is [System.Management.Automation.Language.ParenExpressionAst]) {
            # 変数も関数の呼び出しも無い、@(...)・(...)（決まった値だけの並び）
            return (@($ast.FindAll({ param ($n)
                            $n -is [System.Management.Automation.Language.VariableExpressionAst] -or $n -is [System.Management.Automation.Language.CommandAst] }, $true)).Count -eq 0)
        }
        return $false
    }

    function getTableScopeKey($node, [string]$variable) {
        # 表の変数の鍵（入れた関数の始まりの位置と変数の書き方。$script: の変数・クラスの $this. の項目は関数によらない）
        if ($variable -like '$script:*' -or $variable -like '$this.*') { return "file|$variable" }
        $scope = $node.Parent
        while ($null -ne $scope -and $scope -isnot [System.Management.Automation.Language.FunctionDefinitionAst] -and
            $scope -isnot [System.Management.Automation.Language.FunctionMemberAst]) {
            $scope = $scope.Parent
        }
        $start = if ($null -eq $scope) { -1 } else { $scope.Extent.StartOffset }
        return "$start|$variable"
    }

    function findNameCompares([string]$relPath, $ast) {
        # 1 つのファイルの AST から、見つかったもの（@{ Rule; File; Code; Line }）を返す
        $found = New-Object System.Collections.Generic.List[object]
        foreach ($cmd in $ast.FindAll({ param ($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $name = $cmd.GetCommandName()
            $isUnique = ($name -in @("Sort-Object", "Select-Object") -and @($cmd.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -eq "Unique" }).Count -gt 0)
            if ($isUnique -or $name -eq "Get-Unique") {
                $found.Add(@{ Rule = "Unique"; File = $relPath; Code = $cmd.Extent.Text; Line = $cmd.Extent.StartLineNumber })
            }
        }
        foreach ($bin in $ast.FindAll({ param ($n) $n -is [System.Management.Automation.Language.BinaryExpressionAst] }, $true)) {
            if (${compareOperators} -notcontains [string]$bin.Operator) { continue }
            if ((testFixedValue $bin.Left) -or (testFixedValue $bin.Right)) { continue }
            if ((testNameLike $bin.Left.Extent.Text) -or (testNameLike $bin.Right.Extent.Text)) {
                $found.Add(@{ Rule = "Compare"; File = $relPath; Code = $bin.Extent.Text; Line = $bin.Extent.StartLineNumber })
            }
        }
        # 表の変数は、入れた関数の中で見る（$script: の変数・クラスの $this. の項目はファイルの中で見る）
        $tables = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($assign in $ast.FindAll({ param ($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)) {
            if ($assign.Right.Extent.Text.Trim() -match '^(\[ordered\])?@\{\s*\}$') {
                [void]$tables.Add((getTableScopeKey $assign $assign.Left.Extent.Text))
            }
        }
        foreach ($use in $ast.FindAll({ param ($n)
                    $n -is [System.Management.Automation.Language.IndexExpressionAst] -or
                    ($n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Extent.Text -in @("ContainsKey", "Contains", "Remove")) }, $true)) {
            if ($use -is [System.Management.Automation.Language.IndexExpressionAst]) {
                $target = $use.Target.Extent.Text
                $key = $use.Index.Extent.Text
            } else {
                $target = $use.Expression.Extent.Text
                $key = (@($use.Arguments) | ForEach-Object { $_.Extent.Text }) -join ", "
            }
            if ($tables.Contains((getTableScopeKey $use $target)) -and (testNameLike $key)) {
                $found.Add(@{ Rule = "Table"; File = $relPath; Code = $use.Extent.Text; Line = $use.Extent.StartLineNumber })
            }
        }
        return $found.ToArray()
    }

    function normalizeCode([string]$code) {
        return ([regex]::Replace($code, '\s+', ' ')).Trim()
    }

    function getEntryKey($entry) {
        return "$($entry.Rule)|$($entry.File)|$(normalizeCode $entry.Code)"
    }

    function findAllNameCompares() {
        $all = New-Object System.Collections.Generic.List[object]
        foreach ($f in (Get-ChildItem ${scriptsRoot} -Filter "*.ps1" -Recurse)) {
            $tokens = $null; $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$tokens, [ref]$errors)
            $relPath = $f.FullName.Substring(${scriptsRoot}.Length + 1)
            foreach ($item in (findNameCompares $relPath $ast)) { $all.Add($item) }
        }
        return $all.ToArray()
    }

    function findSource([string]$source) {
        $tokens = $null; $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$errors)
        return @(findNameCompares "test.ps1" $ast)
    }

    function testAllowedBy($entry, $item) {
        # 許可の項目が、見つかったものを許すか（Rule・File が同じで、書き方が Code で始まる）
        return ($entry.Rule -eq $item.Rule -and [string]::Equals($entry.File, $item.File, [System.StringComparison]::OrdinalIgnoreCase) -and
            (normalizeCode $item.Code).StartsWith((normalizeCode $entry.Code), [System.StringComparison]::Ordinal))
    }

    ${foundAll} = @(findAllNameCompares)
}

Describe "名前のカルチャの比べ" -Tag Meta {
    It "scripts/ に、名前をカルチャの比べで比べる形が無いか、許可の一覧にある（直し方は text.ps1 の序数の比べの関数）" {
        $bad = @(${foundAll} | Where-Object {
                $item = $_
                @(${compareAllowed} | Where-Object { testAllowedBy $_ $item }).Count -eq 0
            } | ForEach-Object { "$($_.File):$($_.Line) [$($_.Rule)] $(normalizeCode $_.Code)" })
        ($bad -join "`n") | Should -Be ""
    }

    It "許可の一覧に、今のコードに無い項目が残っていない（一覧から消す）" {
        $stale = @(${compareAllowed} | Where-Object {
                $entry = $_
                @(${foundAll} | Where-Object { testAllowedBy $entry $_ }).Count -eq 0
            } | ForEach-Object { getEntryKey $_ })
        ($stale -join "`n") | Should -Be ""
    }

    It "許可の一覧の項目に、理由がある" {
        $noReason = @(${compareAllowed} | Where-Object { [string]::IsNullOrWhiteSpace($_.Reason) } | ForEach-Object { getEntryKey $_ })
        ($noReason -join "`n") | Should -Be ""
    }
}

Describe "名前のカルチャの比べの見分け方（小さな例のスクリプト）" -Tag Meta {
    It "<label>を見つける" -TestCases @(
        @{ label = "名前どうしの -eq"; source = 'if ($item.Name -eq $name) { }'; rule = "Compare" }
        @{ label = "パスどうしの -ine"; source = 'if ($fullFolder -ine $fullRoot) { }'; rule = "Compare" }
        @{ label = "名前の一覧の -contains"; source = '$names -contains $item.インデックス名'; rule = "Compare" }
        @{ label = "-ceq（大文字と小文字だけを区別しても、カルチャの比べ）"; source = '$oldName -ceq $newName'; rule = "Compare" }
        @{ label = "名前を鍵にした @{}"; source = '$byPath = @{}; $byPath[$folder.Path] = 1'; rule = "Table" }
        @{ label = "名前を鍵にした [ordered]@{} の ContainsKey"; source = '$rows = [ordered]@{}; $rows.Contains($name)'; rule = "Table" }
        @{ label = "Sort-Object -Unique"; source = '$x = @($names | Sort-Object -Unique)'; rule = "Unique" }
        @{ label = "Select-Object -Unique"; source = '$x = @($paths | Select-Object -Unique)'; rule = "Unique" }
    ) {
        param ($label, $source, $rule)
        @(findSource $source | Where-Object { $_.Rule -eq $rule }).Count | Should -Be 1
    }

    It "<label>は見つけない" -TestCases @(
        @{ label = "決まった文字列との比べ"; source = 'if ($name -eq "本文") { }' }
        @{ label = "空・`$null との比べ"; source = 'if ($name -eq "" -or $path -ne $null) { }' }
        @{ label = "{} で囲んだ定数との比べ"; source = 'if ($row.区分 -eq ${planKindIngest}) { }' }
        @{ label = "数・真偽への変換どうしの比べ"; source = 'if ([int]$_.Name -ne $PID -or [bool]$a.Subfolders -ne [bool]$b.Subfolders) { }' }
        @{ label = "名前らしくないものどうしの比べ"; source = 'if ($state.State -eq $expected) { }' }
        @{ label = "決まった文字列の配列との -in"; source = 'if ($node.LocalName -in @("a", "b")) { }' }
        @{ label = "型の書き方だけが名前らしい"; source = 'if ([System.IO.Path]::GetExtension($x) -eq $ext) { }' }
        @{ label = "語の途中にある名前らしい語"; source = 'if ($subfolders -ne $placeholders) { }' }
        @{ label = "序数の比べの表を名前で引く"; source = '$byPath = newNameTable; $byPath[$folder.Path] = 1' }
        @{ label = "名前らしくない鍵で @{} を引く"; source = '$counts = @{}; $counts[$extension] = 1' }
        @{ label = "別の関数で @{} を入れた同じ名前の変数"; source = 'function a { $t = @{} }; function b { $t = newNameTable; $t[$name] = 1 }' }
    ) {
        param ($label, $source)
        @(findSource $source).Count | Should -Be 0
    }
}
