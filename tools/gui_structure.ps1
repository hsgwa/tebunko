# 画面層の作りの決まり（docs/design/gui/implementation.md「画面層の決まり」）を、構文木で数える部品。
# tests/meta/gui_structure.Tests.ps1 が読み、数を基準の数と比べる。ファイルは読み込まず（実行せず）、構文木だけを見る。
#
# 画面層 = <ツール>/ui の下と shared/ui の .ps1 のうち、判断層（*_view.ps1）と型（*_types.ps1・types.ps1）でないもの。
# 組み立てのファイル = 起動口（<ツール>/gui.ps1）と、startGui の本体が直接 dot-source するファイル。
# 領域 = <ツール>/ui の下のフォルダの名前（search・index・settings・shell）。ui の直下のファイルは getGuiRootFileAreas の表で決め、shared/ui は shell（枠）。
#
# 数えるもの:
# - findGuiTopLevelStatements     いちばん外側に、関数とクラスの定義でない文がある画面層のファイル（組み立てのファイルを除く）
# - findGuiAssemblyLeftovers      組み立てのファイルに残る、関数の定義・$script: の代入・イベントの登録
# - findGuiUnresolvedReads        関数とハンドラが読む修飾なしの変数のうち、見える所で作られていないもの
# - findGuiNonOwnerStateRefs      $script: の状態を、持ち主でないファイルが参照する所
# - findGuiMultiOwnerStates       持ち主のファイルが 2 つ以上ある $script: の状態
# - findGuiFunctionCreatedStates  関数の中で初めて作る $script: の状態
# - findGuiCrossAreaCalls         領域をまたぐ関数の呼び出し
# - findGuiUnknownUiNames         $ui.<名前> のうち、$ui に入れる所が無い名前
# - findGuiUiNamesNotInXaml       FindName で $ui に入れる名前のうち、XAML に x:Name が無いもの
#
# 見つからないもの（限界）: Set-Variable・[ref]・-OutVariable で作る変数、名前を文字列で組み立てる呼び出し、
# 変数の鍵で $ui に入れる名前（foreach の名前の並びと領域の表の Names だけを読む）、クラスのメソッドの呼び出し。
#
# 使い方:
#   $structure = newGuiStructure $scriptsDir          # 全ファイルの解析（1 回だけ作って使い回す）
#   findGuiTopLevelStatements $structure              # "<パス>（<文の数> 文）" の並び
#
# PowerShell 5.1 で動く書き方にする（7 だけの API・?.・?? は使わない）。

# ui の直下のファイルの領域（フォルダで決まらない分）。直下にファイルを足したら、ここに足す
function getGuiRootFileAreas {
    return @{
        "result_list.ps1" = "search"; "preview.ps1" = "search"; "open_source.ps1" = "search"; "index_tree.ps1" = "search"
        "indexing_tab.ps1" = "index"; "gram_build.ps1" = "index"; "leftover_dialog.ps1" = "index"; "workspace_jobs.ps1" = "index"
        "gui_main.ps1" = "shell"; "splash.ps1" = "shell"; "startup_error.ps1" = "shell"; "about_dialog.ps1" = "shell"
    }
}

# 修飾なしで読めるのが当たり前の変数（自動変数など）。名前は小文字
function getGuiAutomaticNames {
    return @("_", "args", "this", "input", "true", "false", "null", "psitem", "psscriptroot", "pscommandpath", "host",
        "erroractionpreference", "psboundparameters", "myinvocation", "pscmdlet", "error", "lastexitcode", "matches", "pid",
        "executioncontext", "psversiontable", "verbosepreference", "pwd", "foreach", "switch", "home", "pshome", "ofs")
}

# 構文木の型の名前から、「節がその型か」を答える述語を返す（1 回作ったら覚える）。
# スクリプトブロックの述語は節ごとに PowerShell を呼ぶので遅い。Type.IsInstanceOfType を .NET のデリゲートにして渡す
function getGuiNodePredicate {
    param ([string]$typeName)

    if ($null -eq $script:guiNodePredicates) { $script:guiNodePredicates = @{} }
    if (-not $script:guiNodePredicates.ContainsKey($typeName)) {
        $type = [System.Management.Automation.Language.Ast].Assembly.GetType("System.Management.Automation.Language.$typeName", $true)
        $script:guiNodePredicates[$typeName] = [System.Delegate]::CreateDelegate(
            [System.Func[System.Management.Automation.Language.Ast, bool]], $type, [type].GetMethod("IsInstanceOfType"))
    }
    return $script:guiNodePredicates[$typeName]
}

# 構文木から、決めた型の節を全部返す（型ごとに、出てくる順）。nested が $false なら、中のスクリプトブロック（関数・ハンドラ）には入らない。
# 継いだ型（MemberExpressionAst に対する InvokeMemberExpressionAst など）は返さない
function findGuiNodes {
    param (
        $ast,
        [string[]]$typeNames,
        [bool]$nested = $true
    )

    $found = New-Object System.Collections.Generic.List[object]
    if ($null -eq $ast) { return $found.ToArray() }
    foreach ($typeName in $typeNames) {
        foreach ($node in $ast.FindAll((getGuiNodePredicate $typeName), $nested)) {
            if ($node.GetType().Name -eq $typeName) { $found.Add($node) }
        }
    }
    return $found.ToArray()
}

# 代入の左辺で作られる変数（VariablePath）。$a = ・[int]$a = ・$a, $b = の形。$a.b = ・$a[0] = は作らないので返さない
function getGuiAssignedPaths {
    param ($left)

    while ($left.GetType().Name -in @("ConvertExpressionAst", "AttributedExpressionAst")) { $left = $left.Child }
    if ($left.GetType().Name -eq "VariableExpressionAst") { return @($left.VariablePath) }
    if ($left.GetType().Name -eq "ArrayLiteralAst") {
        return @($left.Elements | ForEach-Object { getGuiAssignedPaths $_ })
    }
    return @()
}

# $script:名前 の名前（小文字）。$script: でなければ空
function getGuiScriptName {
    param ($variablePath)

    if (-not $variablePath.IsScript) { return "" }
    return ($variablePath.UserPath -replace '^(?i)script:', '').ToLowerInvariant()
}

# いちばん外側の文のうち、関数とクラスの定義でないもの
function getGuiTopLevelStatements {
    param ($ast)

    if ($null -eq $ast.EndBlock) { return @() }
    return @($ast.EndBlock.Statements | Where-Object { $_.GetType().Name -notin @("FunctionDefinitionAst", "TypeDefinitionAst") })
}

# いちばん外側の関数の定義
function getGuiTopLevelFunctions {
    param ($ast)

    if ($null -eq $ast.EndBlock) { return @() }
    return @($ast.EndBlock.Statements | Where-Object { $_.GetType().Name -eq "FunctionDefinitionAst" })
}

# ファイルの領域。画面層でなければ空。ui の直下で表に無いファイルは "?"
function getGuiFileArea {
    param (
        [string]$path,
        [string]$toolDir,
        [hashtable]$rootFileAreas
    )

    if ($path -like "shared/ui/*") { return "shell" }
    if ($path -notlike "$toolDir/ui/*") { return "" }
    $parts = @($path.Substring("$toolDir/ui/".Length) -split "/")
    if ($parts.Count -ge 2) { return $parts[0] }
    if ($rootFileAreas.ContainsKey($parts[0])) { return $rootFileAreas[$parts[0]] }
    return "?"
}

# dot-source の行が読むファイルのパス（scripts からの相対。区切りは /）。"$変数\ui\shell\x.ps1" の変数はツールのフォルダとして読む
function resolveGuiDotSourcePath {
    param (
        [string]$text,
        [string]$toolDir
    )

    $match = [regex]::Match($text, '\$\w+[\\/]((?:[\w.]+[\\/])*[\w.]+\.ps1)')
    if (-not $match.Success) { return "" }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($part in @($toolDir) + @($match.Groups[1].Value -split '[\\/]')) {
        if ($part -eq ".." -and $parts.Count -gt 0) { $parts.RemoveAt($parts.Count - 1); continue }
        $parts.Add($part)
    }
    return ($parts -join "/")
}

# startGui の本体が直接 dot-source するファイルのパス
function getGuiStartGuiFragments {
    param (
        $files,
        [string]$toolDir
    )

    $found = New-Object System.Collections.Generic.List[string]
    foreach ($file in $files) {
        foreach ($function in @(getGuiTopLevelFunctions $file.Ast | Where-Object { $_.Name -eq "startGui" })) {
            foreach ($command in @(findGuiNodes $function.Body @("CommandAst") $false)) {
                if ("$($command.InvocationOperator)" -ne "Dot") { continue }
                $path = resolveGuiDotSourcePath $command.Extent.Text $toolDir
                if ($path) { $found.Add($path) }
            }
        }
    }
    return $found.ToArray()
}

# scripts の下の全部の .ps1 を解析する。Files の 1 件は Path（scripts からの相対。区切りは /）・Name・Ast・
# InScreenLayer（画面層か）・IsAssembly（組み立てのファイルか）・Area（領域）
function newGuiStructure {
    param (
        [string]$scriptsDir,
        [string]$toolDir = "tebunko",
        [hashtable]$rootFileAreas = (getGuiRootFileAreas)
    )

    $root = [System.IO.Path]::GetFullPath($scriptsDir).TrimEnd("\")
    $files = New-Object System.Collections.Generic.List[object]
    foreach ($item in @(Get-ChildItem -LiteralPath $root -Recurse -Filter *.ps1 | Sort-Object FullName)) {
        $tokens = $null
        $errors = $null
        $ast = [System.Management.Automation.Language.Parser]::ParseFile($item.FullName, [ref]$tokens, [ref]$errors)
        $path = $item.FullName.Substring($root.Length + 1).Replace("\", "/")
        # クラスのファイルは、別のファイルの型（親のクラスなど）が解析のときに見つからない。その知らせは構文エラーに数えない
        if (@($errors | Where-Object { $_.ErrorId -ne "TypeNotFound" }).Count -gt 0) { throw "構文エラーのため解析できない: $path" }
        $inUi = ($path -like "$toolDir/ui/*" -or $path -like "shared/ui/*")
        $isJudge = ($item.Name -like "*_view.ps1" -or $item.Name -like "*_types.ps1" -or $item.Name -eq "types.ps1")
        $files.Add(@{
                Path = $path; Name = $item.Name; Ast = $ast
                InScreenLayer = ($inUi -and -not $isJudge); IsAssembly = ($path -eq "$toolDir/gui.ps1")
                Area = (getGuiFileArea $path $toolDir $rootFileAreas)
            })
    }
    $fragments = @(getGuiStartGuiFragments $files $toolDir)
    foreach ($file in $files) {
        if ($fragments -contains $file.Path) { $file.IsAssembly = $true }
    }
    return @{ Root = $root; ToolDir = $toolDir; Files = $files.ToArray(); RootFileAreas = $rootFileAreas }
}

# 画面層のファイル（組み立てのファイルも含む）
function getGuiScreenFiles {
    param ($structure)

    return @($structure.Files | Where-Object { $_.InScreenLayer })
}

# ui の直下のファイルと領域の表の食い違い（表に無いファイル・ファイルの無い表の行）
function findGuiRootFileAreaProblems {
    param ($structure)

    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($file in @(getGuiScreenFiles $structure | Where-Object { $_.Area -eq "?" })) {
        $problems.Add("$($file.Path)（領域の表に無い）")
    }
    $prefix = "$($structure.ToolDir)/ui/"
    $rootNames = @(getGuiScreenFiles $structure | Where-Object { $_.Path -eq "$prefix$($_.Name)" } | ForEach-Object { $_.Name })
    foreach ($name in @($structure.RootFileAreas.Keys | Sort-Object)) {
        if ($rootNames -notcontains $name) { $problems.Add("$name（表にあるが、ui の直下に無い）") }
    }
    return $problems.ToArray()
}

# いちばん外側に、関数とクラスの定義でない文がある画面層のファイル。"<パス>（<文の数> 文）" の並び。組み立てのファイルは数えない
function findGuiTopLevelStatements {
    param ($structure)

    $found = New-Object System.Collections.Generic.List[string]
    foreach ($file in @(getGuiScreenFiles $structure | Where-Object { -not $_.IsAssembly })) {
        $count = @(getGuiTopLevelStatements $file.Ast).Count
        if ($count -gt 0) { $found.Add("$($file.Path)（$count 文）") }
    }
    return $found.ToArray()
}

# 節が、イベントの登録（.Add_名前( ・.AddHandler( ）か
function testGuiEventRegistration {
    param ($node)

    if ($node.GetType().Name -ne "InvokeMemberExpressionAst") { return $false }
    $member = "$($node.Member.Extent.Text)"
    return ($member -like "Add_*" -or $member -eq "AddHandler")
}

# 組み立てのファイルに残る、関数の定義・$script: の代入・イベントの登録。Path・Functions・States・Events の並び（どれも 0 のファイルは返さない）
function findGuiAssemblyLeftovers {
    param ($structure)

    $found = New-Object System.Collections.Generic.List[object]
    foreach ($file in @($structure.Files | Where-Object { $_.IsAssembly })) {
        $functions = @(findGuiNodes $file.Ast @("FunctionDefinitionAst")).Count
        $states = 0
        foreach ($assignment in @(findGuiNodes $file.Ast @("AssignmentStatementAst"))) {
            $states += @(getGuiAssignedPaths $assignment.Left | Where-Object { $_.IsScript }).Count
        }
        $events = @(findGuiNodes $file.Ast @("InvokeMemberExpressionAst") | Where-Object { testGuiEventRegistration $_ }).Count
        if ($functions + $states + $events -gt 0) {
            $found.Add(@{ Path = $file.Path; Functions = $functions; States = $states; Events = $events })
        }
    }
    return $found.ToArray()
}

# 節の中で作る修飾なしの変数の名前（代入・foreach の変数・引数）を、集合に足す
function addGuiLocalNames {
    param (
        $node,
        $set,
        [bool]$nested
    )

    foreach ($found in @(findGuiNodes $node @("AssignmentStatementAst", "ForEachStatementAst", "ParameterAst") $nested)) {
        $paths = switch ($found.GetType().Name) {
            "AssignmentStatementAst" { @(getGuiAssignedPaths $found.Left) }
            "ForEachStatementAst" { @($found.Variable.VariablePath) }
            "ParameterAst" { @($found.Name.VariablePath) }
        }
        foreach ($path in @($paths)) {
            if ($path.IsUnqualified) { [void]$set.Add($path.UserPath.ToLowerInvariant()) }
        }
    }
}

# どの関数・ハンドラからも修飾なしで読める名前の集合（小文字）。
# 自動変数、$script: で作る名前、どれかのファイルのいちばん外側で作る名前（スクリプトの引数を含む）、startGui の本体で作る名前
function getGuiSharedNames {
    param ($structure)

    $set = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($name in @(getGuiAutomaticNames)) { [void]$set.Add($name) }
    foreach ($file in $structure.Files) {
        foreach ($assignment in @(findGuiNodes $file.Ast @("AssignmentStatementAst"))) {
            foreach ($path in @(getGuiAssignedPaths $assignment.Left)) {
                $name = getGuiScriptName $path
                if ($name) { [void]$set.Add($name) }
            }
        }
        if ($null -ne $file.Ast.ParamBlock) {
            foreach ($parameter in $file.Ast.ParamBlock.Parameters) { [void]$set.Add($parameter.Name.VariablePath.UserPath.ToLowerInvariant()) }
        }
        foreach ($statement in @(getGuiTopLevelStatements $file.Ast)) { addGuiLocalNames $statement $set $false }
        foreach ($function in @(getGuiTopLevelFunctions $file.Ast | Where-Object { $_.Name -eq "startGui" })) {
            addGuiLocalNames $function.Body $set $false
        }
    }
    return , $set
}

# ファイルの中の、変数の読みを調べる単位（いちばん外側の関数と、いちばん外側の文に書いたハンドラ）。Name・Node の並び。startGui は入れない
function getGuiReadUnits {
    param ($file)

    $units = New-Object System.Collections.Generic.List[object]
    foreach ($function in @(getGuiTopLevelFunctions $file.Ast | Where-Object { $_.Name -ne "startGui" })) {
        $units.Add(@{ Name = $function.Name; Node = $function })
    }
    foreach ($statement in @(getGuiTopLevelStatements $file.Ast)) {
        foreach ($block in @(findGuiNodes $statement @("ScriptBlockExpressionAst") $false)) {
            $units.Add(@{ Name = "ハンドラ（$($block.Extent.StartLineNumber) 行目）"; Node = $block })
        }
    }
    return $units.ToArray()
}

# 画面層の関数とハンドラが読む修飾なしの変数のうち、見える所で作られていないもの。"<パス>:<関数> $<名前>" の並び。
# 見える所 = 同じ関数・ハンドラの中（代入・foreach・引数）と、getGuiSharedNames の集合。
# ほかの関数（init…State・register…Events など）のローカルを読む誤りは、動かすと黙って空になる。それを止める
function findGuiUnresolvedReads {
    param ($structure)

    $shared = getGuiSharedNames $structure
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($file in @(getGuiScreenFiles $structure)) {
        foreach ($unit in @(getGuiReadUnits $file)) {
            $own = New-Object 'System.Collections.Generic.HashSet[string]'
            addGuiLocalNames $unit.Node $own $true
            foreach ($variable in @(findGuiNodes $unit.Node @("VariableExpressionAst"))) {
                if (-not $variable.VariablePath.IsUnqualified) { continue }
                $name = $variable.VariablePath.UserPath.ToLowerInvariant()
                if ($own.Contains($name) -or $shared.Contains($name)) { continue }
                $found.Add("$($file.Path):$($unit.Name) `$$name")
            }
        }
    }
    return @($found | Sort-Object -Unique)
}

# 代入が、状態を作る所（いちばん外側か、init<名前>State の関数の中）か。ハンドラ・ほかの関数・クラスのメソッドの中は作る所でない
function testGuiStateCreation {
    param ($assignment)

    $parent = $assignment.Parent
    while ($null -ne $parent) {
        $type = $parent.GetType().Name
        if ($type -eq "FunctionDefinitionAst") { return ($parent.Name -match '^init.+State$') }
        if ($type -in @("ScriptBlockExpressionAst", "FunctionMemberAst")) { return $false }
        $parent = $parent.Parent
    }
    return $true
}

# 名前ごとのファイルの表に、ファイルを足す（重ねない）
function addGuiNamePath {
    param (
        [hashtable]$table,
        [string]$name,
        [string]$path
    )

    if (-not $table.ContainsKey($name)) { $table[$name] = New-Object System.Collections.Generic.List[string] }
    if (-not $table[$name].Contains($path)) { $table[$name].Add($path) }
}

# 画面層の $script: の状態の事実。Owners = 名前 → 作るファイル、InFunction = 名前 → 関数の中で代入するファイル、
# Refs = 参照（Name・Path）の並び、OutsideOwners = 画面層でないファイルがいちばん外側で作る名前の集合。1 回数えたら $structure に覚える
function getGuiStateFacts {
    param ($structure)

    if ($structure.ContainsKey("StateFacts")) { return $structure.StateFacts }
    $facts = @{ Owners = @{}; InFunction = @{}; Refs = (New-Object System.Collections.Generic.List[object]); OutsideOwners = @{} }
    foreach ($file in $structure.Files) {
        foreach ($assignment in @(findGuiNodes $file.Ast @("AssignmentStatementAst"))) {
            if ("$($assignment.Operator)" -ne "Equals") { continue }
            $creates = testGuiStateCreation $assignment
            foreach ($path in @(getGuiAssignedPaths $assignment.Left)) {
                $name = getGuiScriptName $path
                if (-not $name) { continue }
                if (-not $file.InScreenLayer) { if ($creates) { $facts.OutsideOwners[$name] = $true }; continue }
                $table = if ($creates) { $facts.Owners } else { $facts.InFunction }
                addGuiNamePath $table $name $file.Path
            }
        }
        if (-not $file.InScreenLayer) { continue }
        foreach ($variable in @(findGuiNodes $file.Ast @("VariableExpressionAst"))) {
            $name = getGuiScriptName $variable.VariablePath
            if ($name) { $facts.Refs.Add(@{ Name = $name; Path = $file.Path }) }
        }
    }
    $structure.StateFacts = $facts
    return $facts
}

# $script: の状態を、持ち主でないファイルが参照する所（読むのも書くのも）。Name・Owner・Path・Count の並び。
# 持ち主 = その状態を、いちばん外側か init<名前>State で作る画面層のファイル。持ち主が 1 つに決まる状態だけを数える
function findGuiNonOwnerStateRefs {
    param ($structure)

    $facts = getGuiStateFacts $structure
    $counts = @{}
    foreach ($ref in $facts.Refs) {
        if (-not $facts.Owners.ContainsKey($ref.Name) -or $facts.Owners[$ref.Name].Count -ne 1) { continue }
        if ($facts.Owners[$ref.Name][0] -eq $ref.Path) { continue }
        $key = "$($ref.Name)|$($ref.Path)"
        $counts[$key] = 1 + [int]$counts[$key]
    }
    $found = New-Object System.Collections.Generic.List[object]
    foreach ($key in @($counts.Keys | Sort-Object)) {
        $name, $path = $key -split '\|', 2
        $found.Add(@{ Name = $name; Owner = $facts.Owners[$name][0]; Path = $path; Count = $counts[$key] })
    }
    return $found.ToArray()
}

# 持ち主のファイルが 2 つ以上ある $script: の状態。"<名前>（<ファイル>・<ファイル>）" の並び
function findGuiMultiOwnerStates {
    param ($structure)

    $facts = getGuiStateFacts $structure
    return @($facts.Owners.Keys | Sort-Object | Where-Object { $facts.Owners[$_].Count -ge 2 } |
            ForEach-Object { "$_（$($facts.Owners[$_] -join '・')）" })
}

# 関数の中で初めて作る $script: の状態（画面層の関数・ハンドラが代入し、どのファイルもいちばん外側・init<名前>State で作らない名前）。
# "<名前>（<代入するファイル>）" の並び
function findGuiFunctionCreatedStates {
    param ($structure)

    $facts = getGuiStateFacts $structure
    return @($facts.InFunction.Keys | Sort-Object |
            Where-Object { -not $facts.Owners.ContainsKey($_) -and -not $facts.OutsideOwners.ContainsKey($_) } |
            ForEach-Object { "$_（$($facts.InFunction[$_] -join '・')）" })
}

# 領域をまたぐ関数の呼び出し。From・To・Function・FromArea・ToArea・Line の並び。
# 呼ぶ側・呼ばれる側とも画面層のファイルだけを見る（判断層の関数を呼ぶのは数えない）。同じ名前の関数が自分のファイルにもあれば数えない
function findGuiCrossAreaCalls {
    param ($structure)

    $screenFiles = @(getGuiScreenFiles $structure)
    $definitions = @{}
    foreach ($file in $screenFiles) {
        foreach ($function in @(findGuiNodes $file.Ast @("FunctionDefinitionAst"))) {
            if ($function.Parent.GetType().Name -eq "FunctionMemberAst") { continue }
            $name = $function.Name.ToLowerInvariant()
            if (-not $definitions.ContainsKey($name)) { $definitions[$name] = New-Object System.Collections.Generic.List[object] }
            $definitions[$name].Add($file)
        }
    }
    $found = New-Object System.Collections.Generic.List[object]
    foreach ($file in $screenFiles) {
        foreach ($command in @(findGuiNodes $file.Ast @("CommandAst"))) {
            $name = "$($command.GetCommandName())".ToLowerInvariant()
            if (-not $name -or -not $definitions.ContainsKey($name)) { continue }
            $targets = $definitions[$name]
            if (@($targets | Where-Object { $_.Path -eq $file.Path }).Count -gt 0) { continue }
            if ($targets[0].Area -eq $file.Area) { continue }
            $found.Add(@{
                    From = $file.Path; To = $targets[0].Path; Function = $command.GetCommandName()
                    FromArea = $file.Area; ToArea = $targets[0].Area; Line = $command.Extent.StartLineNumber
                })
        }
    }
    return $found.ToArray()
}

# 画面どうし（枠 shell でない領域どうし）の呼び出しだけを返す
function findGuiScreenToScreenCalls {
    param ($structure)

    return @(findGuiCrossAreaCalls $structure | Where-Object { $_.FromArea -ne "shell" -and $_.ToArea -ne "shell" })
}

# 節が $ui か
function testGuiUiVariable {
    param ($node)

    return ($null -ne $node -and $node.GetType().Name -eq "VariableExpressionAst" -and $node.VariablePath.UserPath -eq "ui")
}

# 節の中の文字列の定数の値。持ち物・メソッドの名前（$a.名前 の名前）は入れない
function getGuiStringConstants {
    param ($node)

    return @(findGuiNodes $node @("StringConstantExpressionAst") |
            Where-Object { $_.Parent.GetType().Name -notin @("MemberExpressionAst", "InvokeMemberExpressionAst") -or $_.Parent.Member -ne $_ } |
            ForEach-Object { $_.Value })
}

# 領域の表（File と Names の鍵を持つ hashtable）が $ui に入れる名前。Names = $変数 のときは、同じファイルのその変数の代入を読む。Prefix があれば前に付ける
function getGuiRegionNames {
    param ($file)

    $found = New-Object System.Collections.Generic.List[object]
    foreach ($table in @(findGuiNodes $file.Ast @("HashtableAst"))) {
        $pairs = @{}
        foreach ($pair in $table.KeyValuePairs) { $pairs["$($pair.Item1.Extent.Text)"] = $pair.Item2 }
        if (-not $pairs.ContainsKey("Names") -or -not $pairs.ContainsKey("File")) { continue }
        $value = $pairs["Names"]
        $variables = @(findGuiNodes $value @("VariableExpressionAst"))
        if (@(getGuiStringConstants $value).Count -eq 0 -and $variables.Count -eq 1) {
            $wanted = $variables[0].VariablePath.UserPath
            $value = @(findGuiNodes $file.Ast @("AssignmentStatementAst") |
                    Where-Object { @(getGuiAssignedPaths $_.Left | Where-Object { $_.UserPath -eq $wanted }).Count -gt 0 } |
                    Select-Object -First 1)[0].Right
        }
        $prefix = if ($pairs.ContainsKey("Prefix")) { @(getGuiStringConstants $pairs["Prefix"])[0] } else { "" }
        foreach ($name in @(getGuiStringConstants $value)) { $found.Add(@{ Name = "$prefix$name"; XamlName = $name }) }
    }
    return $found.ToArray()
}

# foreach ($名前 in @("A", "B")) { $ui[$名前] = … } の形で $ui に入れる名前
function getGuiForEachUiNames {
    param ($file)

    $found = New-Object System.Collections.Generic.List[object]
    foreach ($loop in @(findGuiNodes $file.Ast @("ForEachStatementAst"))) {
        $variable = $loop.Variable.VariablePath.UserPath
        $adds = @(findGuiNodes $loop.Body @("AssignmentStatementAst") | Where-Object {
                $_.Left.GetType().Name -eq "IndexExpressionAst" -and (testGuiUiVariable $_.Left.Target) -and
                $_.Left.Index.GetType().Name -eq "VariableExpressionAst" -and $_.Left.Index.VariablePath.UserPath -eq $variable
            })
        if ($adds.Count -eq 0) { continue }
        foreach ($name in @(getGuiStringConstants $loop.Condition)) { $found.Add(@{ Name = $name; XamlName = $name }) }
    }
    return $found.ToArray()
}

# $ui に入れる名前。Lookup = FindName で取る名前（Name・XamlName の並び。XAML に x:Name が要る）、Direct = $ui.名前 = … ・$ui["名前"] = … で入れる名前
function getGuiRegisteredUiNames {
    param ($structure)

    $lookup = New-Object System.Collections.Generic.List[object]
    $direct = New-Object System.Collections.Generic.List[string]
    foreach ($file in @(getGuiScreenFiles $structure)) {
        foreach ($entry in @(getGuiRegionNames $file) + @(getGuiForEachUiNames $file)) { $lookup.Add($entry) }
        foreach ($assignment in @(findGuiNodes $file.Ast @("AssignmentStatementAst"))) {
            $left = $assignment.Left
            if ($left.GetType().Name -eq "MemberExpressionAst" -and (testGuiUiVariable $left.Expression)) { $direct.Add("$($left.Member.Extent.Text)") }
            if ($left.GetType().Name -eq "IndexExpressionAst" -and (testGuiUiVariable $left.Target) -and $left.Index.GetType().Name -eq "StringConstantExpressionAst") {
                $direct.Add($left.Index.Value)
            }
        }
    }
    return @{ Lookup = $lookup.ToArray(); Direct = $direct.ToArray() }
}

# コードが使う $ui.<名前>。Name・Path の並び。hashtable の持ち物（Keys・Values・Count）とメソッドの呼び出しは入れない
function getGuiUsedUiNames {
    param ($structure)

    $found = New-Object System.Collections.Generic.List[object]
    foreach ($file in @($structure.Files | Where-Object { $_.InScreenLayer -or $_.IsAssembly })) {
        foreach ($member in @(findGuiNodes $file.Ast @("MemberExpressionAst"))) {
            if (-not (testGuiUiVariable $member.Expression) -or $member.Member.GetType().Name -ne "StringConstantExpressionAst") { continue }
            if ($member.Member.Value -in @("Keys", "Values", "Count")) { continue }
            $found.Add(@{ Name = $member.Member.Value; Path = $file.Path })
        }
    }
    return $found.ToArray()
}

# $ui.<名前> のうち、$ui に入れる所が無い名前（打ち間違いは、動かすと黙って $null になる）。"<名前>（<パス>）" の並び
function findGuiUnknownUiNames {
    param ($structure)

    $registered = getGuiRegisteredUiNames $structure
    $known = @($registered.Lookup | ForEach-Object { $_.Name }) + @($registered.Direct)
    return @(getGuiUsedUiNames $structure | Where-Object { $known -cnotcontains $_.Name } |
            ForEach-Object { "$($_.Name)（$($_.Path)）" } | Sort-Object -Unique)
}

# FindName で $ui に入れる名前のうち、どの XAML にも x:Name が無いもの
function findGuiUiNamesNotInXaml {
    param ($structure)

    $xamlNames = New-Object 'System.Collections.Generic.HashSet[string]'
    foreach ($xaml in @(Get-ChildItem -LiteralPath $structure.Root -Recurse -Filter *.xaml)) {
        foreach ($match in [regex]::Matches([System.IO.File]::ReadAllText($xaml.FullName), 'x:Name="(\w+)"')) { [void]$xamlNames.Add($match.Groups[1].Value) }
    }
    $registered = getGuiRegisteredUiNames $structure
    return @($registered.Lookup | Where-Object { -not $xamlNames.Contains($_.XamlName) } | ForEach-Object { $_.Name } | Sort-Object -Unique)
}
