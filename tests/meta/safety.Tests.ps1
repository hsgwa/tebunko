# 安全性説明書（docs/safety/index.md）の主張を機械的に検査するテスト。
# 「危険な処理・ライブラリを使っていない」ことを、将来の変更で崩れたら失敗する形で固定する。
# スクリプトを読むだけなので、Office もテストデータも要らない。
BeforeAll {
    $here = (Resolve-Path "$PSScriptRoot\..").Path
    $rootDir = (Resolve-Path "$here\..").Path
    $scriptsDir = "$rootDir\scripts"
    $launcher = "$rootDir\tebunko.bat"
    # 禁止の語の一覧は tools\script_rules.ps1 と共有する（check_release_package.ps1・new_single_script.ps1 も同じ一覧を見る）
    . "$rootDir\tools\script_rules.ps1"

    function getCodeLines {
        # 検査対象のコード行を @{ File; Line; Text } で返す。
        # 説明のコメント（「以前は Add-Type でコンパイルしていた」等）を検査対象に含めないよう、コメントを取り除く
        param (
            [string[]]$paths
        )

        $result = New-Object System.Collections.Generic.List[object]
        foreach ($path in $paths) {
            $number = 0
            foreach ($text in [System.IO.File]::ReadAllLines($path)) {
                $number++
                # コメントの落とし方は tools\script_rules.ps1 の stripLineComment と共有する
                $code = stripLineComment $text
                if ($code.Trim() -eq "") {
                    continue
                }
                $result.Add([pscustomobject]@{
                    File = [System.IO.Path]::GetFileName($path)
                    Path = $path
                    Line = $number
                    Text = $code
                })
            }
        }
        return $result.ToArray()
    }

    function findPattern {
        # 指定した正規表現に当たったコード行を "ファイル:行番号" の一覧（文字列）で返す。
        # 1 件も無ければ空文字列。Pester の失敗メッセージに場所が出るよう文字列で返す
        param (
            [object[]]$lines,
            [string]$pattern
        )

        return (@($lines | Where-Object { $_.Text -match $pattern } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ")
    }

    function testSameBranch {
        # 止める呼び出しが、compareOfficeProcess の結果が "Same" のときの枝（if の `-eq "Same"` の本体・switch の "Same" の枝。switch は対象が compareOfficeProcess の呼び出しのとき）の中にあるか。
        # `-ne "Same"` の枝・結果を比べない呼び出し・枝の外は認めない
        param ($kill, $owner)

        if (-not $owner) { return $false }
        $isSame = { param ($n) $n -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $n.Value -eq "Same" }
        $unwrap = {
            # 外側の括弧と、1 つだけの式のパイプラインを外す
            param ($n)
            while ($true) {
                if ($n -is [System.Management.Automation.Language.PipelineAst] -and $n.PipelineElements.Count -eq 1) {
                    $element = $n.PipelineElements[0]
                    if ($element -is [System.Management.Automation.Language.CommandExpressionAst]) { $n = $element.Expression } else { $n = $element; break }
                } elseif ($n -is [System.Management.Automation.Language.ParenExpressionAst]) { $n = $n.Pipeline } else { break }
            }
            return $n
        }
        $inside = { param ($body) $kill.Extent.StartOffset -ge $body.Extent.StartOffset -and $kill.Extent.EndOffset -le $body.Extent.EndOffset }
        foreach ($node in @($owner.FindAll({ param ($n) $n -is [System.Management.Automation.Language.IfStatementAst] -or $n -is [System.Management.Automation.Language.SwitchStatementAst] }, $true))) {
            if ($node -is [System.Management.Automation.Language.IfStatementAst]) {
                foreach ($clause in $node.Clauses) {
                    # 条件の一番上（外側の括弧を外したもの）が `-eq` の二項式そのもので、片方が "Same"、もう片方が compareOfficeProcess の呼び出しのときだけ認める。
                    # -not や -or・-and で包んだ形は、Same 以外でも入りうる（または読みにくい）ので認めない
                    $top = & $unwrap $clause.Item1
                    if ($top -is [System.Management.Automation.Language.BinaryExpressionAst] -and $top.Operator -eq [System.Management.Automation.Language.TokenKind]::Ieq) {
                        $sides = @($top.Left, $top.Right)
                        $hasSame = @($sides | Where-Object { & $isSame $_ }).Count -eq 1
                        $hasCompare = @($sides | Where-Object { $c = & $unwrap $_; $c -is [System.Management.Automation.Language.CommandAst] -and $c.GetCommandName() -eq "compareOfficeProcess" }).Count -eq 1
                        if ($hasSame -and $hasCompare -and (& $inside $clause.Item2)) { return $true }
                    }
                }
            } else {
                # switch は、対象が compareOfficeProcess の呼び出しそのもの（外側の括弧を外したもの）のときだけ、"Same" の枝を認める
                $subject = & $unwrap $node.Condition
                if ($subject -is [System.Management.Automation.Language.CommandAst] -and $subject.GetCommandName() -eq "compareOfficeProcess") {
                    foreach ($clause in $node.Clauses) {
                        if ((& $isSame $clause.Item1) -and (& $inside $clause.Item2)) { return $true }
                    }
                }
            }
        }
        return $false
    }

    function getKillViolations {
        # スクリプトの文字列から、プロセスを止める呼び出しを探し、"関数（メソッド）名" の一覧と、
        # その関数の中で、止める呼び出しより前に isSameOfficeProcess を呼んでいない、または compareOfficeProcess の結果が "Same" の枝の中にないものの一覧を返す。
        # kind が Kill ならメンバー名 Kill の呼び出し（.Kill()）、StopProcess なら Stop-Process コマンド。
        # コードを文字列で渡せるので、通ってはいけない形で落ちることをテストで確かめられる
        param (
            [string]$code,
            [ValidateSet("Kill", "StopProcess")][string]$kind = "Kill"
        )

        $ast = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref]$null, [ref]$null)
        $kills = $ast.FindAll({
            param ($node)
            if ($kind -eq "Kill") {
                $node -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                $node.Member -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $node.Member.Value -eq "Kill"
            } else {
                $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq "Stop-Process"
            }
        }, $true)
        $places = New-Object System.Collections.Generic.List[string]
        $unchecked = New-Object System.Collections.Generic.List[string]
        foreach ($kill in $kills) {
            $owner = $kill.Parent
            while ($owner -and $owner -isnot [System.Management.Automation.Language.FunctionDefinitionAst] -and $owner -isnot [System.Management.Automation.Language.FunctionMemberAst]) {
                $owner = $owner.Parent
            }
            $name = $(if ($owner) { $owner.Name } else { "(関数の外)" })
            $places.Add($name)
            $calls = $(if ($owner) {
                @($owner.FindAll({ param ($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq "isSameOfficeProcess" -and $node.Extent.StartOffset -lt $kill.Extent.StartOffset }, $true))
            } else { @() })
            if ($calls.Count -eq 0 -and -not (testSameBranch $kill $owner)) { $unchecked.Add($name) }
        }
        return @{ Places = $places.ToArray(); Unchecked = $unchecked.ToArray() }
    }

    function getEditorWriteViolations {
        # スクリプトの文字列から、writeTextEditorPath を空でない値で呼ぶ所を探し、"関数名" の一覧と、
        # その関数の中で、呼ぶより前に getTextEditorPickResult を呼んでいない（または結果の Ok を見ていない）ものの一覧を返す。
        # 空の文字列（""・''）で呼ぶのは［メモ帳に戻す］（既定に戻すだけ）なので数えない。コードを文字列で渡せるので、通ってはいけない形で落ちることをテストで確かめられる
        param (
            [string]$code
        )

        $ast = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref]$null, [ref]$null)
        $calls = $ast.FindAll({ param ($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq "writeTextEditorPath" }, $true)
        $places = New-Object System.Collections.Generic.List[string]
        $unchecked = New-Object System.Collections.Generic.List[string]
        foreach ($call in $calls) {
            $first = $(if ($call.CommandElements.Count -gt 1) { $call.CommandElements[1] } else { $null })
            if ($first -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $first.Value -eq "") {
                continue
            }
            $owner = $call.Parent
            while ($owner -and $owner -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) {
                $owner = $owner.Parent
            }
            $name = $(if ($owner) { $owner.Name } else { "(関数の外)" })
            $places.Add($name)
            $gates = $(if ($owner) {
                @($owner.FindAll({ param ($node) $node -is [System.Management.Automation.Language.CommandAst] -and $node.GetCommandName() -eq "getTextEditorPickResult" -and $node.Extent.StartOffset -lt $call.Extent.StartOffset }, $true))
            } else { @() })
            # 確かめた結果を入れた変数（getTextEditorPickResult の呼び出しを右辺にする代入の左辺）の .Ok を、書く前に見ているか
            $readsOk = $false
            if ($owner) {
                $assigns = @($owner.FindAll({ param ($node) $node -is [System.Management.Automation.Language.AssignmentStatementAst] -and $node.Left -is [System.Management.Automation.Language.VariableExpressionAst] -and
                    @($node.Right.FindAll({ param ($inner) $inner -is [System.Management.Automation.Language.CommandAst] -and $inner.GetCommandName() -eq "getTextEditorPickResult" }, $true)).Count -gt 0 -and
                    $node.Extent.StartOffset -lt $call.Extent.StartOffset }, $true))
                foreach ($assign in $assigns) {
                    $variable = $assign.Left.VariablePath.UserPath
                    $reads = @($owner.FindAll({ param ($node) $node -is [System.Management.Automation.Language.MemberExpressionAst] -and $node.Member.Value -eq "Ok" -and
                        $node.Expression -is [System.Management.Automation.Language.VariableExpressionAst] -and $node.Expression.VariablePath.UserPath -eq $variable -and
                        $node.Extent.StartOffset -gt $assign.Extent.StartOffset -and $node.Extent.StartOffset -lt $call.Extent.StartOffset }, $true))
                    if ($reads.Count -gt 0) { $readsOk = $true }
                }
            }
            if ($gates.Count -eq 0 -or -not $readsOk) { $unchecked.Add($name) }
        }
        return @{ Places = $places.ToArray(); Unchecked = $unchecked.ToArray() }
    }

    function getSourcePathViolations {
        # 取り込みの入口の関数の中で、元のパス（変数 sourcePath）の渡し先が許した処理だけかを調べる。
        # 返す: Found = 見つけた入口の名前、Violations = 許さない渡し先の行（"関数名:行"）。コードを文字列で渡せるので、通ってはいけない形で落ちることをテストで確かめられる。
        # 許す: copyFileShared・invokeWithSourceCopy（コピー。1 番目の引数のときだけ）・getAppName・testTextExtension・testNativeXlsxExtension（拡張子の判定）・入口どうしの受け渡し・
        #       [System.IO.Path]::GetExtension / GetFileName・[System.IO.FileInfo]::new(toLongPath ...)（大きさをメタデータで見る。元は開かない）
        param (
            [string]$code,
            [string[]]$entries
        )

        $allowedCommands = @("copyFileShared", "getAppName", "testTextExtension", "testPdfExtension", "testNativeXlsxExtension", "extractTextFile", "extractPdfFile", "ingestWorkbook", "readWorkbookWithNative", "extractWorkbook", "extractDocument")
        $tree = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref]$null, [ref]$null)
        $functions = @($tree.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | Where-Object { $entries -contains $_.Name })
        $violations = New-Object System.Collections.Generic.List[string]
        foreach ($function in $functions) {
            $uses = $function.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.VariableExpressionAst] -and $n.VariablePath.UserPath -eq "sourcePath" }, $true)
            foreach ($use in $uses) {
                if ($use.Parent -is [System.Management.Automation.Language.ParameterAst]) {
                    continue
                }
                $parent = $use.Parent
                while ($null -ne $parent -and $parent -isnot [System.Management.Automation.Language.CommandAst] -and $parent -isnot [System.Management.Automation.Language.InvokeMemberExpressionAst]) {
                    $parent = $parent.Parent
                }
                $ok = $false
                if ($parent -is [System.Management.Automation.Language.CommandAst]) {
                    $commandName = $parent.GetCommandName()
                    if ($commandName -eq "copyFileShared" -or $commandName -eq "invokeWithSourceCopy") {
                        # 元（コピー元）になる 1 番目の引数のときだけ。2 番目（コピー先）に元を渡すと上書きする
                        $ok = [object]::ReferenceEquals($parent.CommandElements[1], $use)
                    } elseif ($allowedCommands -contains $commandName) {
                        $ok = $true
                    } elseif ($commandName -eq "toLongPath") {
                        # 外側が FileInfo の new のときだけ（OpenRead・ReadAllBytes などに渡すのは不可）
                        $outer = $parent.Parent
                        while ($null -ne $outer -and $outer -isnot [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $outer -isnot [System.Management.Automation.Language.CommandAst]) {
                            $outer = $outer.Parent
                        }
                        $ok = ($outer -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $outer.Static -and $outer.Expression.Extent.Text -eq "[System.IO.FileInfo]" -and $outer.Member.Extent.Text -eq "new")
                        if ($ok) {
                            # new(...).Length（メンバーの読み取り）だけ。.OpenRead()・.Delete() などの呼び出しは不可
                            $access = $outer.Parent
                            $ok = ($access -is [System.Management.Automation.Language.MemberExpressionAst] -and $access -isnot [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $access.Member.Extent.Text -eq "Length")
                        }
                    }
                } elseif ($parent -is [System.Management.Automation.Language.InvokeMemberExpressionAst]) {
                    $ok = ($parent.Static -and $parent.Expression.Extent.Text -eq "[System.IO.Path]" -and @("GetExtension", "GetFileName") -contains $parent.Member.Extent.Text)
                }
                if (!$ok) {
                    $violations.Add("$($function.Name):$($use.Extent.StartLineNumber)")
                }
            }
        }
        return [pscustomobject]@{ Found = @($functions | ForEach-Object { $_.Name }); Violations = $violations.ToArray() }
    }

    function getWritePlaceViolations {
        # 書き込み先を環境から得る書き方が、許すものの一覧に収まっているかを調べ、外れたものを文字列の一覧で返す（無ければ空）。
        # $codeLines は getCodeLines の形（コメントを除いた行）、$batText は tebunko.bat の全文。
        # 違反を入れた文字列で判定が落ちることを確かめるため、ファイルを読まずに文字列だけで動くようにしてある。
        # 返す文字列の先頭（最初の ":" まで）は決まりの名前。違反のテストはこの名前で、どの決まりで落ちたかを確かめる。
        # 許す一覧（下の $allowed*）に足すときは、足す理由を行のコメントに書き、docs/safety/file-access.md の書き込む場所も合わせて直す
        param (
            [object[]]$codeLines,
            [string]$batText
        )

        $problems = New-Object System.Collections.Generic.List[string]
        # %LOCALAPPDATA%・%TEMP% を指す文字そのものを書かない
        $forbidden = '(?i)APPDATA|%TEMP%|%TMP%|env:TEMP\b|env:TMP\b'
        foreach ($line in @($codeLines | Where-Object { $_.Text -match $forbidden })) {
            $problems.Add("禁止の語: $($line.File):$($line.Line)")
        }
        if ($batText -match $forbidden) {
            $problems.Add("禁止の語: tebunko.bat")
        }
        # 特別なフォルダを得るのは settings.ps1 の UserProfile（既定のワークスペース）の 1 か所だけ
        $allowedFolderPath = 'settings.ps1|[string]$profileDir = [System.Environment]::GetFolderPath("UserProfile")'
        $folderPath = @($codeLines | Where-Object { $_.Text -match '(?i)GetFolderPath\s*\(' } | ForEach-Object { "$($_.File)|$($_.Text.Trim())" })
        foreach ($entry in @($folderPath | Where-Object { $_ -ne $allowedFolderPath })) {
            $problems.Add("GetFolderPath: $entry")
        }
        # 環境変数は SystemRoot（メモ帳を開く）と、画面のテストが差し込む TEBUNKO_GUI_LEFTOVER_FILE だけ
        $allowedEnv = @("systemroot", "tebunko_gui_leftover_file")
        # 加えて、既定のワークスペースを差し替える TEBUNKO_DEFAULT_WORKSPACE は、settings.ps1 が 1 回だけ読む（テストや実機の確かめが既定のワークスペースに書かないための口）
        $workspaceEnvCount = 0
        foreach ($line in $codeLines) {
            foreach ($match in [regex]::Matches($line.Text, '(?i)\$\{?env:(\w+)')) {
                $name = $match.Groups[1].Value.ToLowerInvariant()
                if ($name -eq "tebunko_default_workspace" -and $line.File -eq "settings.ps1") {
                    $workspaceEnvCount++
                } elseif ($name -eq "tebunko_close_trace" -and $line.File -eq "gui_main.ps1") {
                    # 閉じる処理の記録先（画面のスモークテストが差し込む）。読むのは gui_main.ps1 の起動時の 1 か所
                } elseif ($name -eq "tebunko_trace" -and $line.File -eq "gui.ps1") {
                    # 処理の記録の指定（診断用。どの区分を記録するか）。読むのは gui.ps1 の起動時の 1 か所（shared/core/trace.ps1）
                } elseif ($allowedEnv -notcontains $name) {
                    $problems.Add("環境変数: $($line.File):$($line.Line) $($match.Value)")
                }
            }
        }
        if ($workspaceEnvCount -gt 1) {
            $problems.Add("環境変数: TEBUNKO_DEFAULT_WORKSPACE を読む行が $workspaceEnvCount 回")
        }
        foreach ($line in @($codeLines | Where-Object { $_.Text -match '(?i)GetEnvironmentVariable' })) {
            $problems.Add("GetEnvironmentVariable: $($line.File):$($line.Line)")
        }
        # %…% を展開するのは、利用者が入れたフォルダの文字列を扱う 2 か所（normalizeFolderPath・getWorkDir）で、各 1 回だけ
        $allowedExpand = @(
            'folder.ps1|$path = [System.Environment]::ExpandEnvironmentVariables($path).Trim()'
            'settings.ps1|$folder = [System.Environment]::ExpandEnvironmentVariables($folder)'
        )
        $expand = @($codeLines | Where-Object { $_.Text -match '(?i)ExpandEnvironmentVariables' } | ForEach-Object { "$($_.File)|$($_.Text.Trim())" })
        foreach ($entry in @($expand | Where-Object { $allowedExpand -notcontains $_ })) {
            $problems.Add("ExpandEnvironmentVariables: $entry")
        }
        # 許す行も、各 1 回だけ（同じ行が増えても通さない）
        foreach ($entry in $allowedExpand) {
            $count = @($expand | Where-Object { $_ -eq $entry }).Count
            if ($count -gt 1) {
                $problems.Add("ExpandEnvironmentVariables: 許した行が $count 回: $entry")
            }
        }
        # tebunko.bat が使う %…% は、起動に使う変数と SystemRoot だけ
        $allowedBat = @("ps1", "pscmd", "systemroot")
        foreach ($match in [regex]::Matches($batText, '%(\w+)%')) {
            if ($allowedBat -notcontains $match.Groups[1].Value.ToLowerInvariant()) {
                $problems.Add("bat の変数: $($match.Value)")
            }
        }
        # 環境変数は、ツールのフォルダを渡す TEBUNKO_ROOT を読むだけ（場所は得ない。パスを -Command の文字列に埋め込まないための受け渡し）
        foreach ($match in [regex]::Matches($batText, '(?i)\$\{?env:(\w+)')) {
            if ($match.Groups[1].Value -ne "TEBUNKO_ROOT") {
                $problems.Add("bat の環境変数")
            }
        }
        # tebunko.bat の中の PowerShell も、特別なフォルダ・環境変数・一時フォルダを得る API を使わない（許す数は 0）
        foreach ($match in [regex]::Matches($batText, '(?i)GetFolderPath|GetEnvironmentVariable|ExpandEnvironmentVariables|GetTempPath|GetTempFileName|New-TemporaryFile')) {
            $problems.Add("bat の API: $($match.Value)")
        }
        return @($problems)
    }

    function getCSharpCodeLines {
        # C# のソースを行ごとに、コメント（// と /* */）と、文字列・文字の中身を空白にした形で返す（行の数は元と同じ）。
        # 文字列（"…"・@"…"）と文字（'…'）の中の // や /* はコメントとして扱わない（引用符は残し、中身だけを空白にする。
        # "Process は使えません" のような文言で止めないため）。PowerShell 用の stripLineComment は使わない
        param (
            [string]$source
        )

        $out = New-Object System.Text.StringBuilder
        $mode = "code"
        $i = 0
        while ($i -lt $source.Length) {
            $c = $source[$i]
            $next = if ($i + 1 -lt $source.Length) { $source[$i + 1] } else { [char]0 }
            switch ($mode) {
                "code" {
                    if ($c -eq '/' -and $next -eq '/') { $mode = "line"; $i += 2; continue }
                    if ($c -eq '/' -and $next -eq '*') { $mode = "block"; [void]$out.Append("  "); $i += 2; continue }
                    if ($c -eq '@' -and $next -eq '"') { $mode = "verbatim"; [void]$out.Append('@"'); $i += 2; continue }
                    if ($c -eq '"') { $mode = "string" } elseif ($c -eq "'") { $mode = "char" }
                    [void]$out.Append($c)
                }
                "line" {
                    if ($c -eq "`n") { $mode = "code"; [void]$out.Append($c) }
                }
                "block" {
                    if ($c -eq '*' -and $next -eq '/') { $mode = "code"; [void]$out.Append("  "); $i += 2; continue }
                    [void]$out.Append($(if ($c -eq "`n") { $c } else { ' ' }))
                }
                "string" {
                    if ($c -eq '\') { [void]$out.Append("  "); $i += 2; continue }
                    if ($c -eq '"') { $mode = "code"; [void]$out.Append($c) } else { [void]$out.Append($(if ($c -eq "`n") { $c } else { ' ' })) }
                }
                "verbatim" {
                    if ($c -eq '"' -and $next -eq '"') { [void]$out.Append("  "); $i += 2; continue }
                    if ($c -eq '"') { $mode = "code"; [void]$out.Append($c) } else { [void]$out.Append($(if ($c -eq "`n") { $c } else { ' ' })) }
                }
                "char" {
                    if ($c -eq '\') { [void]$out.Append("  "); $i += 2; continue }
                    if ($c -eq "'") { $mode = "code"; [void]$out.Append($c) } else { [void]$out.Append(' ') }
                }
            }
            $i++
        }
        return ($out.ToString() -split "`r?`n")
    }

    # System.Threading の公開型のうち、Volatile のほかの名前（ジェネリックの `1 などは外す）と lock を当てる正規表現（findCSharpProblems の Threading）。
    # C# の部品が参照するアセンブリ（mscorlib・System.dll・System.Core.dll。scripts\native\build.ps1）から集める。
    # テストを流す機械の .NET から作るので、Timeout・Interlocked のような、スレッドに見えない名前も止まる（使うときは、ここで外す理由を書く）
    $threadingNames = @(@([object].Assembly, [System.Uri].Assembly, [System.Linq.Enumerable].Assembly) |
        ForEach-Object { $_.GetExportedTypes() } | Where-Object { $_.Namespace -eq "System.Threading" -and !$_.IsNested } |
        ForEach-Object { $_.Name -replace '`\d+$', '' } | Where-Object { $_ -ne "Volatile" } | Sort-Object -Unique)
    $script:threadingTypeCount = $threadingNames.Count
    $script:threadingTypePattern = '\b(' + (($threadingNames | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')\b|\block\s*\('

    function findCSharpProblems {
        # C# のソース（全体）から、決まりに反する所を "名前: 当たった文字列" の一覧で返す。コメントと文字列の中身は先に空白にする。
        # 型は必ず許した using を通して書く（完全修飾名 System.・Microsoft.・global:: を禁じる）。名前空間の拒否リストは持たない。
        # using を足すときは、計算だけに使うことをレビューで確かめて、ここに足す。
        # System.Threading は、照合の件数の合図（int の配列。ほかの作業のスレッドが書く）を読み書きする Volatile だけのために許す。
        # 同じ名前空間の Volatile のほかの公開型（スレッド・待ち合わせ・タイマーなど。.NET Framework の mscorlib・System・System.Core から
        # リフレクションで集める。threadingTypePattern）と lock は、下の Threading で止める
        param (
            [string]$source
        )

        # System.Xml は、Word・PowerPoint の文書の読み手（OfficeReader.cs）が XML を読むため（XmlReader・XmlDocument。DTD は禁じ、外の資源は読まない）
        # System.Collections・System.Collections.Concurrent・System.ComponentModel は、結果の表の見出し分け（ResultGroups.cs）が、ヒットのまとまり（Hashtable）と
        # 受け渡しの列（ConcurrentQueue）を読み、見出しの変更を知らせる（INotifyPropertyChanged）ため。BackgroundWorker は下の Dynamic で止める
        $allowedUsing = @("System", "System.Collections", "System.Collections.Concurrent", "System.Collections.Generic", "System.ComponentModel", "System.Globalization", "System.IO", "System.IO.Compression", "System.Linq", "System.Text", "System.Text.RegularExpressions", "System.Threading", "System.Xml")
        $problems = New-Object System.Collections.Generic.List[string]
        $lines = @(getCSharpCodeLines $source)
        $body = New-Object System.Collections.Generic.List[string]
        foreach ($line in $lines) {
            $code = $line.Trim()
            if ($code -match '^using\s+(?:static\s+)?([\w.]+)\s*;') {
                if ($allowedUsing -notcontains $Matches[1]) { $problems.Add("using: $($Matches[1])") }
                continue
            }
            $body.Add($code)
        }
        # 行をまたぐ書き方（型と名前が 2 行に分かれた static のフィールドなど）も見つけるよう、1 行につないで調べる
        $text = ($body -join " ")
        foreach ($name in $script:bannedCodePatterns.Keys) {
            foreach ($match in [regex]::Matches($text, $script:bannedCodePatterns[$name], [System.Text.RegularExpressions.RegexOptions]::IgnoreCase)) {
                $problems.Add("${name}: $($match.Value)")
            }
        }
        # 大文字と小文字を区別する（変数の task・process などで止めない）
        $banned = [ordered]@{
            Qualified = '\b(System|Microsoft)\.[A-Z]|\bglobal::'
            Unsafe = '\b(extern|unsafe|stackalloc)\b|\bfixed\s*\('
            Dynamic = '\b(Activator|BackgroundWorker|AppDomain|dynamic|Parallel|ParallelEnumerable|AsParallel|Process|Marshal|Environment|ThreadPool|ThreadStatic|Thread|Task|FileSystemWatcher)\b'
            Threading = $script:threadingTypePattern
            Reflection = '\.(GetMethod|GetConstructor|InvokeMember|Invoke|DynamicInvoke)\s*\(|\.Assembly\b'
            UnicodeEscape = '\\u[0-9A-Fa-f]{4}'
            StaticField = '\bstatic\s+(?!class\b|readonly\b|extern\b|const\b)(?:volatile\s+)?[\w<>\[\],.?]+(?:\s+[\w<>\[\],.?]+)*?\s+\w+\s*(=[^>=]|;)'
            StaticAutoProperty = '\bstatic\b[^(;{]*\{[^}]*\b(get|set)\s*;'
            StaticReadonly = '\bstatic\s+readonly\s+(?!(string|int|long|bool|char|double|byte|short)\s)\S'
        }
        foreach ($name in $banned.Keys) {
            foreach ($match in [regex]::Matches($text, $banned[$name])) {
                $problems.Add("${name}: $($match.Value)")
            }
        }
        # XML は、外の資源を読む・DTD を処理する書き方を使わない（XmlReader は必ず XmlReaderSettings で DTD を禁じ、外の資源を読まない形で作る）
        foreach ($match in [regex]::Matches($text, '\bXmlTextReader\b|\bXmlUrlResolver\b|\bXmlSecureResolver\b|\.LoadXml\s*\(|DtdProcessing\.(Parse|Ignore)\b|\bXmlSchema\w*')) {
            $problems.Add("XmlUnsafe: $($match.Value)")
        }
        $settings = [regex]::Matches($text, '\bnew\s+XmlReaderSettings\s*\(').Count
        if ($settings -ne [regex]::Matches($text, 'DtdProcessing\s*=\s*DtdProcessing\.Prohibit\b').Count -or $settings -ne [regex]::Matches($text, 'XmlResolver\s*=\s*null\b').Count) {
            $problems.Add("XmlSettings: new XmlReaderSettings $settings 個と、DtdProcessing.Prohibit・XmlResolver = null の数が合わない")
        }
        # XmlDocument を作るのは、DTD を禁じた XmlReader から読む 1 か所（OfficeXml.Load）だけ
        foreach ($match in [regex]::Matches($text, '\bnew\s+XmlDocument\s*\(')) {
            $head = $text.Substring(0, $match.Index)
            $owner = [regex]::Matches($head, '\b(?:public|private|internal|protected)\s+static\s+[\w<>\[\],]+\s+(\w+)\s*\(')
            $ownerName = if ($owner.Count -gt 0) { $owner[$owner.Count - 1].Groups[1].Value } else { "" }
            if ($ownerName -ne "Load") {
                $problems.Add("XmlDocument: Load の外の new XmlDocument（$ownerName）")
            }
        }
        return $problems.ToArray()
    }

    function findCSharpFileWrites {
        # C# のソース（全体）から、ファイル・フォルダを書く・作る・消す・移す書き方を "当たった文字列" の一覧で返す（コメントと文字列の中身は先に空白にする）
        param (
            [string]$source
        )

        $text = (@(getCSharpCodeLines $source) | ForEach-Object { $_.Trim() }) -join " "
        $pattern = '\b(File|Directory)\.(Write\w*|Append\w*|Delete|Move|Copy|Replace|Create\w*|Set\w*|Encrypt|Decrypt|OpenWrite)\s*\(|\bFileMode\.(Create\w*|Append|OpenOrCreate|Truncate)\b|\bFileAccess\.(Write|ReadWrite)\b|\bFileOptions\.DeleteOnClose\b|\bnew\s+(StreamWriter|XmlTextWriter)\b|(?<!\bXmlReader)\.(Delete|MoveTo|ExtractToFile|ExtractToDirectory|CreateFromDirectory|Save|Create\w*|OpenWrite|AppendText)\s*\(|\bZipArchiveMode\.(Create|Update)\b'
        $found = New-Object System.Collections.Generic.List[string]
        foreach ($match in [regex]::Matches($text, $pattern)) { $found.Add($match.Value) }
        # ファイルを開くとき（new FileStream・File.Open）は、読むだけ（FileAccess.Read）を書いて開く（既定の開き方は書ける形を含むため）
        foreach ($match in [regex]::Matches($text, '\b(new\s+FileStream|File\.Open)\s*\([^;]*')) {
            if ($match.Value -notmatch '\bFileAccess\.Read\b(?!Write)') { $found.Add($match.Value) }
        }
        return $found.ToArray()
    }

    # アセンブリを読み込む書き方（本物の検査と、検査が見つけることを確かめる表で同じものを使う）
    $script:assemblyLoadPattern = '(?i)Assembly\]::(Load|LoadFrom|LoadFile|UnsafeLoadFrom|LoadWithPartialName|ReflectionOnlyLoad\w*)\b|\.Load(From|File)?\(\s*\[byte|AppDomain\b[^#]*\.(Load|CreateInstance\w*|ExecuteAssembly\w*)\(|\.CreateInstanceFrom\w*\(|Activator\]::CreateInstanceFrom|Add-Type\b[^#]*-(Path|LiteralPath)\b'

    $scriptFiles = @(Get-ChildItem -LiteralPath $scriptsDir -Recurse -Filter *.ps1 | ForEach-Object { $_.FullName })
    $code = getCodeLines $scriptFiles
}

Describe "危険な処理を使っていないこと（docs/safety/checks.md「検査項目と結果」）" -Tag Meta {
    It "scripts 配下のスクリプトがすべて検査対象になっている" {
        # 検査の取りこぼし（対象 0 件で全項目が通る）を防ぐ
        ($scriptFiles.Count -ge 30) | Should -Be $true
        ($code.Count -gt 3000) | Should -Be $true
    }

    It "文字列を式として実行しない（Invoke-Expression・iex・ScriptBlock の生成）" {
        (findPattern $code $script:bannedCodePatterns.InvokeExpression) | Should -Be ""
    }

    It "規則が、文字列を式として実行する形を止める: <name>" -TestCases @(
        @{ name = "行頭の iex"; text = "iex `$text" }
        @{ name = "iex の直後が変数"; text = "`$x | iex`$y" }
        @{ name = "NewScriptBlock"; text = "`$ExecutionContext.InvokeCommand.NewScriptBlock(`$s)" }
        @{ name = "InvokeScript"; text = "`$ExecutionContext.InvokeCommand.InvokeScript(`$s)" }
        @{ name = "型を変数に入れた Create"; text = "`$t = [scriptblock]`r`n`$t::Create(`$s)" }
        @{ name = "波括弧の変数に入れた Create"; text = "`${t}::Create(`$s)" }
        @{ name = "ScriptBlock と :: の間に空白"; text = "[ScriptBlock] :: Create(`$s)" }
        @{ name = "ブロックコメントの終わりの後ろ（行頭）"; text = "<#`r`n説明`r`n#> iex `$s" }
        @{ name = "ブロックコメントの終わりの後ろ（同じ行）"; text = "<# 説明 #> Invoke-Expression `$s" }
        @{ name = "文字列の中の #> の直後に # があり、同じ行の後ろに iex"; text = "`$a = `"#>#`"; iex `$s" }
        @{ name = "文字列の中の #> と # の間に文字があり、同じ行の後ろに iex"; text = "`$a = `"#>x#`"; iex `$s" }
        @{ name = "文字列の中の #> の後ろに空白と # があり、同じ行の後ろに iex"; text = "`$a = `"#> # `"; iex `$s" }
        @{ name = "同じ行に #> が 2 つあるとき、間のコード"; text = "<# a #> iex `$s <# b #>" }
        @{ name = "スコープ付きの変数に入れた Create"; text = "`$script:t::Create(`$s)" }
        @{ name = "大文字の IEX"; text = "IEX `$s" }
        @{ name = "小文字の invoke-expression"; text = "invoke-expression `$s" }
        @{ name = "小文字の create"; text = "[scriptblock]::create(`$s)" }
    ) {
        param ($name, $text)
        (findBannedCode $text) | Should -BeLike "InvokeExpression: *"
    }

    It "規則が、説明の言及と別の語は止めない: <name>" -TestCases @(
        @{ name = "コメントの中の iex"; text = "# iex は使わない" }
        @{ name = "行末のコメントの中の iex"; text = "`$a = 1 # iex は使わない" }
        @{ name = "名前の一部（-iex・diex・iexp）"; text = "Get-Item -iex`r`n`$diex = 1`r`n`$iexp = 2" }
        @{ name = "型名が直書きの Create"; text = "`$f = [System.IO.File]::Create(`$p)" }
        @{ name = "ブロックコメントの終わりだけの行"; text = "<#`r`n説明`r`n#>" }
        @{ name = "1 行で閉じるブロックコメントの中の iex"; text = "<# iex は使わない #>" }
    ) {
        param ($name, $text)
        (findBannedCode $text) | Should -Be ""
    }

    It "難読化したコマンドを実行しない（Base64・EncodedCommand）" {
        (findPattern $code $script:bannedCodePatterns.EncodedCommand) | Should -Be ""
    }

    It "ネットワーク通信を行わない" {
        (findPattern $code $script:bannedCodePatterns.Network) | Should -Be ""
    }

    It "Windows API を直接呼び出さない（P/Invoke）" {
        (findPattern $code $script:bannedCodePatterns.PInvoke) | Should -Be ""
    }

    It "内部の型（NonPublic）をリフレクションで呼ぶのは、フォルダ選択の 1 か所だけ" {
        # Windows 標準のフォルダ選択を、実行時コンパイルなしで開くため（docs/safety/checks.md「検査項目と結果」）
        (@($code | Where-Object { $_.Text -match 'NonPublic|Reflection\.BindingFlags' -and $_.File -ne "folder_dialog.ps1" } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        (@($code | Where-Object { $_.File -eq "folder_dialog.ps1" -and $_.Text -match 'NonPublic' }).Count) | Should -Be 1
    }

    It "実行時にコードをコンパイルしない（Add-Type は標準アセンブリの読み込みだけ）" {
        $addType = @($code | Where-Object { $_.Text -match 'Add-Type' })
        # Add-Type がある行は、すべて -AssemblyName（アセンブリの読み込み）であること
        (@($addType | Where-Object { $_.Text -notmatch '-AssemblyName' } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        ($addType.Count -gt 0) | Should -Be $true
    }

    It "コンパイラ（csc.exe など）を呼ぶのは、DLL をビルドする scripts\native\build.ps1 だけ（起動のたびにはコンパイルしない）" {
        # 実行時コンパイル（Add-Type -TypeDefinition）は上の検査で止める。ここでは、コンパイラ・アセンブリを作る道具を名前で呼ぶ所を 1 ファイルに限る
        $pattern = '(?i)\b(csc|vbc|jsc|msbuild|ilasm)(\.exe)?\b|CSharpCodeProvider|VBCodeProvider|CodeDom|CompileAssemblyFrom|Microsoft\.CSharp|Microsoft\.VisualBasic'
        # エディタに使わせないプログラムの名前の一覧（text_open_view.ps1 の ${textEditorDenyNames}。msbuild などを拒むために名前を並べる）は、呼ぶ所ではないので外す
        $compilers = @($code | Where-Object { $_.Text -match $pattern -and !($_.File -eq "text_open_view.ps1" -and $_.Text -match '^\s*"conhost", "wt", ') })
        (@($compilers | Where-Object { $_.Path -ne "$scriptsDir\native\build.ps1" } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        $compilers.Count | Should -BeGreaterThan 0 -Because "検査が効いていること（build.ps1 の csc.exe を見つける）"
    }

    It "アセンブリをファイルから読み込むのは、tebunko\core\native.ps1 の LoadFrom の 1 か所だけ（バイト列からは読み込まない）" {
        $loads = @($code | Where-Object { $_.Text -match $script:assemblyLoadPattern })
        (@($loads | ForEach-Object { "$($_.File)|$($_.Text.Trim())" }) -join ", ") | Should -Be 'native.ps1|[void][System.Reflection.Assembly]::LoadFrom($dllPath)'
    }

    It "Import-Module を使わない（DLL のモジュールを読み込まない）" {
        (@($code | Where-Object { $_.Text -match '(?i)\bImport-Module\b|\bipmo\b' } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
    }

    It "読み込みの検査は <label> を見つける" -TestCases @(
        @{ label = "AppDomain の Load"; line = '[AppDomain]::CurrentDomain.Load($bytes)' }
        @{ label = "CreateInstanceFrom"; line = '[AppDomain]::CurrentDomain.CreateInstanceFrom($p, "T")' }
        @{ label = "Add-Type -Path"; line = 'Add-Type -Path .\x.dll' }
        @{ label = "Add-Type -LiteralPath"; line = 'Add-Type -LiteralPath $p' }
        @{ label = "Assembly の Load(byte[])"; line = '[System.Reflection.Assembly]::Load([byte[]]$b)' }
    ) {
        param ($label, $line)
        $line | Should -Match $script:assemblyLoadPattern
    }

    It "C# の部品の型名（Tebunko.Native）を書くのは tebunko\core\native.ps1 だけ" {
        (@($code | Where-Object { $_.Text -match 'Tebunko\.Native' -and $_.File -ne "native.ps1" } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        @($code | Where-Object { $_.Text -match 'Tebunko\.Native' -and $_.File -eq "native.ps1" }).Count | Should -BeGreaterThan 0 -Because "検査が効いていること"
    }

    It "取り込みの作業スレッドは、C# の部品を使うかを司令から受け取る（設定に Native を入れ、スレッドの始めに受け取る）" {
        # 作業スレッドのプールには、名前を挙げた関数と変数しか入らない。受け取らないと、スレッドごとに決め直してしまう（docs/design/structure/native.md）
        $source = [System.IO.File]::ReadAllText("$scriptsDir\tebunko\indexer\indexer_run.ps1")
        $ast = [System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$null, [ref]$null)
        $worker = $ast.Find({ param ($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '${ingestWorkerScript}' }, $true)
        $worker | Should -Not -BeNullOrEmpty
        $worker.Right.Extent.Text | Should -Match 'importNativeCoreState \$settings\.Native'
        $starts = @($ast.FindAll({ param ($n) $n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Member.Extent.Text -eq "Start" -and $n.Expression.Extent.Text -eq '$dispatcher' }, $true))
        $starts.Count | Should -BeGreaterThan 0
        foreach ($start in $starts) {
            $start.Extent.Text | Should -Match 'Native = \(exportNativeCoreState\)'
        }
    }

    It "C# のソース（scripts\native\*.cs）は、許した using だけを使い、完全修飾名・禁止の語・プロセス・リフレクション・スレッド・静的な状態が無い" {
        # C# の部品は計算だけを受け持つ（docs/design/structure/native.md「C# に置くもの」）。コメントと文字列の中身は C# の書き方で落とす
        $sources = @(Get-ChildItem -LiteralPath "$scriptsDir\native" -Filter "*.cs" -File)
        $sources.Count | Should -BeGreaterThan 0
        $hits = New-Object System.Collections.Generic.List[string]
        $documents = 0
        foreach ($file in $sources) {
            $source = [System.IO.File]::ReadAllText($file.FullName)
            foreach ($problem in @(findCSharpProblems $source)) { $hits.Add("$($file.Name): $problem") }
            $documents += [regex]::Matches((@(getCSharpCodeLines $source) -join " "), '\bnew\s+XmlDocument\s*\(').Count
        }
        ($hits -join ", ") | Should -Be ""
        # XmlDocument を作るのは、全部のソースで OfficeXml.Load の 1 か所だけ
        $documents | Should -Be 1
    }

    It "C# のソース（scripts\native\*.cs）は、ファイルを書かない・消さない（書く・消すのは PowerShell。docs/design/structure/native.md「C# に置くもの」）" {
        # 一時ファイルに書く部品を足すときは、ファイルと理由をこの一覧に足す（PowerShell が開いて渡した書き手（TextWriter・ストリーム）への書き込みだけを許す。.xlsx は <出力先>.new に書き、置き換えと後始末は PowerShell が行う）
        $allowed = @()
        $hits = New-Object System.Collections.Generic.List[string]
        foreach ($file in @(Get-ChildItem -LiteralPath "$scriptsDir\native" -Filter "*.cs" -File)) {
            if ($allowed -contains $file.Name) { continue }
            foreach ($problem in @(findCSharpFileWrites ([System.IO.File]::ReadAllText($file.FullName)))) { $hits.Add("$($file.Name): $problem") }
        }
        ($hits -join ", ") | Should -Be ""
    }

    It "C# の書く・消すの検査は <label> を見つける" -TestCases @(
        @{ label = "File.WriteAllText"; source = "File.WriteAllText(p, s);" }
        @{ label = "File.Delete"; source = "File.Delete(p);" }
        @{ label = "Directory.Delete"; source = "Directory.Delete(d, true);" }
        @{ label = "File.Replace"; source = "File.Replace(a, b, null);" }
        @{ label = "Directory.CreateDirectory"; source = "Directory.CreateDirectory(d);" }
        @{ label = "FileMode.Create"; source = "var s = new FileStream(p, FileMode.Create);" }
        @{ label = "FileAccess.Write"; source = "var s = new FileStream(p, FileMode.Open, FileAccess.Write);" }
        @{ label = "StreamWriter"; source = "var w = new StreamWriter(p);" }
        @{ label = "FileInfo の Delete"; source = "info.Delete();" }
        @{ label = "ZIP の展開"; source = "entry.ExtractToFile(p);" }
        @{ label = "File.OpenWrite"; source = "var s = File.OpenWrite(p);" }
        @{ label = "FileInfo の Create・AppendText・OpenWrite"; source = "info.Create(); info.AppendText(); info.OpenWrite();" }
        @{ label = "閉じると消すファイル"; source = "var s = new FileStream(p, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, FileOptions.DeleteOnClose);" }
        @{ label = "開き方を書かない FileStream"; source = "var s = new FileStream(p, FileMode.Open);" }
        @{ label = "開き方を書かない File.Open"; source = "var s = File.Open(p, FileMode.Open);" }
        @{ label = "XmlWriter.Create(パス)"; source = "using (var w = XmlWriter.Create(p)) { }" }
        @{ label = "new XmlTextWriter(パス, 文字コード)"; source = "var w = new XmlTextWriter(p, Encoding.UTF8);" }
        @{ label = "XmlDocument の Save(パス)"; source = "doc.Save(p);" }
        @{ label = "名前の末尾が XmlReader の型の Create"; source = "var r = myXmlReader.Create(p);" }
    ) {
        param ($label, $source)
        @(findCSharpFileWrites $source).Count | Should -BeGreaterThan 0
    }

    It "C# の書く・消すの検査は <label> を止めない" -TestCases @(
        @{ label = "読むだけのストリーム"; source = "var s = new FileStream(p, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);" }
        @{ label = "File.ReadAllText と列挙"; source = "var t = File.ReadAllText(p); var d = Directory.GetFiles(x, `"*.tsv`");" }
        @{ label = "共有モードの Delete"; source = "FileShare.Delete" }
        @{ label = "文字列の Replace と List の Remove"; source = "var b = s.Replace(`"a`", `"b`"); list.RemoveAt(0);" }
        @{ label = "コメントの中の語"; source = "// File.Delete はしない" }
        @{ label = "読むだけの File.Open と File.OpenRead"; source = "var s = File.Open(p, FileMode.Open, FileAccess.Read); var r = File.OpenRead(p);" }
        @{ label = "ストリームの CopyTo"; source = "input.CopyTo(output);" }
        @{ label = "文字列から読む XmlReader.Create"; source = "using (XmlReader reader = XmlReader.Create(new StringReader(xml), settings)) { }" }
        @{ label = "設定を付けて読む XmlReader.Create"; source = "var r = XmlReader.Create(p, settings);" }
        @{ label = "PowerShell が開いて渡した XmlWriter への書き込み"; source = "void F(XmlWriter w) { w.WriteStartElement(`"a`"); w.WriteEndElement(); }" }
    ) {
        param ($label, $source)
        @(findCSharpFileWrites $source) -join ", " | Should -Be ""
    }

    It "C# の検査は <label> を見つける" -TestCases @(
        @{ label = "許していない using"; source = "using System.Net;" }
        @{ label = "許していない using（Timers）"; source = "using System.Timers;" }
        @{ label = "完全修飾のプロセス"; source = "var p = System.Diagnostics.Process.Start(x);" }
        @{ label = "完全修飾のリフレクション"; source = "var t = System.Reflection.Assembly.GetExecutingAssembly();" }
        @{ label = "完全修飾のスレッド"; source = "new System.Threading.Thread(f);" }
        @{ label = "完全修飾の InteropServices"; source = "System.Runtime.InteropServices.Marshal.Copy(a, b, 0, 1);" }
        @{ label = "完全修飾のコンパイラ"; source = "var c = new Microsoft.CSharp.CSharpCodeProvider();" }
        @{ label = "完全修飾の CodeDom"; source = "var u = new System.CodeDom.CodeCompileUnit();" }
        @{ label = "完全修飾のタイマー"; source = "var t = new System.Timers.Timer(1);" }
        @{ label = "完全修飾のパイプ"; source = "var p = new System.IO.Pipes.NamedPipeClientStream(n);" }
        @{ label = "完全修飾の BackgroundWorker"; source = "var w = new System.ComponentModel.BackgroundWorker();" }
        @{ label = "global::"; source = "var t = global::System.Environment.MachineName;" }
        @{ label = "Activator"; source = "var o = Activator.CreateInstance(t);" }
        @{ label = "AppDomain"; source = "var d = AppDomain.CurrentDomain;" }
        @{ label = "dynamic"; source = "dynamic x = y;" }
        @{ label = "Parallel"; source = "Parallel.For(0, 9, f);" }
        @{ label = "AsParallel"; source = "var q = items.AsParallel();" }
        @{ label = "FileSystemWatcher"; source = "var w = new FileSystemWatcher(d);" }
        @{ label = "GetMethod と Assembly"; source = "var m = typeof(string).Assembly.GetType(n).GetMethod(`"x`");" }
        @{ label = "Invoke"; source = "m.Invoke(null, null);" }
        @{ label = "識別子の \u エスケープ"; source = "var x = Process.GetCurrentProcess();" }
        @{ label = "unsafe"; source = "unsafe void F() { }" }
        @{ label = "DllImport"; source = "[DllImport(`"k`")] static extern int F();" }
        @{ label = "静的なフィールド"; source = "private static int count;" }
        @{ label = "静的なフィールド（初期値あり）"; source = "public static int Count = 0;" }
        @{ label = "静的なフィールド（型と名前が 2 行）"; source = "private static int`r`n    count;" }
        @{ label = "静的な自動プロパティ"; source = "public static int Count { get; set; }" }
        @{ label = "静的な自動プロパティ（set が先）"; source = "static int Count { private set; get; }" }
        @{ label = "static readonly のコレクション"; source = "static readonly List<string> Cache = new List<string>();" }
        @{ label = "ThreadStatic"; source = "[ThreadStatic] int x;" }
        @{ label = "文字列の後ろの、本物のコード"; source = "var s = `"a//b`"; var n = System.Net.Dns.GetHostName();" }
        @{ label = "System.Threading の Monitor"; source = "using System.Threading;`r`nMonitor.Enter(o);" }
        @{ label = "System.Threading のタイマー"; source = "using System.Threading;`r`nvar t = new Timer(f);" }
        @{ label = "System.Threading の待ち合わせ"; source = "using System.Threading;`r`nvar e = new ManualResetEventSlim();" }
        @{ label = "lock"; source = "lock (o) { x++; }" }
        @{ label = "System.Threading の Interlocked"; source = "using System.Threading;`r`nInterlocked.Increment(ref x);" }
        @{ label = "System.Threading の ThreadLocal"; source = "using System.Threading;`r`nvar t = new ThreadLocal<int>();" }
        @{ label = "XmlTextReader"; source = "var r = new XmlTextReader(s);" }
        @{ label = "XmlUrlResolver"; source = "s.XmlResolver = new XmlUrlResolver();" }
        @{ label = "LoadXml"; source = "doc.LoadXml(xml);" }
        @{ label = "DTD を処理する"; source = "s.DtdProcessing = DtdProcessing.Parse;" }
        @{ label = "XmlSchema"; source = "var x = new XmlSchemaSet();" }
        @{ label = "DTD を禁じない XmlReaderSettings"; source = "XmlReaderSettings s = new XmlReaderSettings(); s.XmlResolver = null;" }
        @{ label = "外の資源を止めない XmlReaderSettings"; source = "XmlReaderSettings s = new XmlReaderSettings(); s.DtdProcessing = DtdProcessing.Prohibit;" }
        @{ label = "Load の外の XmlDocument"; source = "public static XmlDocument Parse(string x) { XmlDocument d = new XmlDocument(); return d; }" }
    ) {
        param ($label, $source)
        @(findCSharpProblems $source).Count | Should -BeGreaterThan 0
    }

    It "System.Threading の公開型を集めて止め、Volatile だけを外す" {
        $script:threadingTypeCount | Should -BeGreaterThan 20
        $script:threadingTypePattern | Should -Match '\|Monitor\|'
        $script:threadingTypePattern | Should -Not -Match '\bVolatile\b'
    }

    It "C# の検査は <label> を止めない" -TestCases @(
        @{ label = "許した using"; source = "using System.Collections.Generic;" }
        @{ label = "照合の合図の Volatile"; source = "using System.Threading;`r`nint v = Volatile.Read(ref gate[0]);" }
        @{ label = "静的なメソッド"; source = "public static MatchResult Run(MatchRequest request) { return null; }" }
        @{ label = "静的なクラス"; source = "public static class Matcher { }" }
        @{ label = "定数"; source = "private const int Max = 3;" }
        @{ label = "static readonly の文字列"; source = "private static readonly string Mark = `"x`";" }
        @{ label = "get だけの静的なプロパティ（値を返す）"; source = "public static int Contract`r`n{`r`n    get { return 1; }`r`n}" }
        @{ label = "コメントの中の語"; source = "// System.Net を使わない" }
        @{ label = "ブロックコメントの中の語"; source = "/* Process.Start */ int x = 1;" }
        @{ label = "文字列の中の //"; source = "var s = `"http://x`";" }
        @{ label = "文字列の中の語"; source = "throw new NotSupportedException(`"Process は使えません`");" }
        @{ label = "小文字の変数名"; source = "var task = 1; var process = 2; var thread = 3; var environment = 4;" }
        @{ label = "DTD を禁じ外の資源を読まない XmlReaderSettings と、Load の中の XmlDocument"; source = "public static XmlDocument Load(string x) { XmlReaderSettings s = new XmlReaderSettings(); s.DtdProcessing = DtdProcessing.Prohibit; s.XmlResolver = null; XmlDocument d = new XmlDocument(); return d; }" }
    ) {
        param ($label, $source)
        @(findCSharpProblems $source) -join ", " | Should -Be ""
    }

    It "Windows Search を使わない（OleDb・CommandText・NotContentIndexed がどこにも無い）" {
        # 検索は自前の gram 索引で候補を絞る。Windows Search への問い合わせと、インデックスの対象から外す属性の書き込みはしない
        (@($code | Where-Object { $_.Text -match 'OleDb|CommandText|NotContentIndexed|CollatorDSO' } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
    }

    It "レジストリを読み書きしない" {
        (findPattern $code $script:bannedCodePatterns.Registry) | Should -Be ""
    }

    It "レジストリの検査は <label> を見つける" -TestCases @(
        @{ label = ".NET の Registry の OpenSubKey"; line = "[Microsoft.Win32.Registry]::CurrentUser.OpenSubKey('Software\x')" }
        @{ label = ".NET の RegistryKey の OpenBaseKey"; line = "`$k = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', 'Default')" }
        @{ label = "using namespace の後の [Registry]"; line = "[Registry]::LocalMachine" }
        @{ label = "Registry:: プロバイダー"; line = "Get-ChildItem 'Registry::HKEY_CURRENT_USER\Software'" }
        @{ label = "New-PSDrive -PSProvider Registry"; line = "New-PSDrive -Name R -PSProvider Registry -Root x" }
        @{ label = "HKCR ドライブ"; line = "Get-Item HKCR:\.txt" }
        @{ label = "Remove-ItemProperty"; line = "Remove-ItemProperty -Path `$p -Name x" }
        @{ label = "WScript.Shell の RegRead"; line = "(New-Object -ComObject WScript.Shell).RegRead(`$p)" }
        @{ label = "WMI の StdRegProv"; line = "Invoke-CimMethod -ClassName StdRegProv -MethodName GetStringValue" }
        @{ label = "reg.exe query"; line = "& reg.exe query x" }
        @{ label = "reg add"; line = "reg add x /v y" }
        @{ label = "CreateSubKey"; line = "`$k.CreateSubKey('x')" }
        @{ label = "小文字の型名"; line = "[microsoft.win32.registry]::currentuser" }
    ) {
        param ($label, $line)
        $file = Join-Path $TestDrive "registry_hit.ps1"
        [System.IO.File]::WriteAllText($file, $line + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
        (findPattern (getCodeLines @($file)) $script:bannedCodePatterns.Registry) | Should -Not -Be ""
    }

    It "レジストリの検査は <label> を見つけない" -TestCases @(
        @{ label = "コメント行"; line = "# [Microsoft.Win32.Registry] は使わない" }
        @{ label = "行末のコメント"; line = "`$a = 1 # OpenSubKey は使わない" }
        @{ label = "registered を含む変数名"; line = "`$registered = `$true" }
        @{ label = "regex"; line = "`$regex = [regex]'a'" }
        @{ label = "リフレクションの GetValue"; line = "`$field.GetValue(`$obj)" }
        @{ label = "Get-CimInstance"; line = "Get-CimInstance -ClassName Win32_LogicalDisk" }
        @{ label = "Get-ItemProperty"; line = "Get-ItemProperty -LiteralPath `$file" }
        @{ label = "SaveFileDialog"; line = "[Microsoft.Win32.SaveFileDialog]::new()" }
        @{ label = "using namespace Microsoft.Win32"; line = "using namespace Microsoft.Win32" }
    ) {
        param ($label, $line)
        $file = Join-Path $TestDrive "registry_miss.ps1"
        [System.IO.File]::WriteAllText($file, $line + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
        (findPattern (getCodeLines @($file)) $script:bannedCodePatterns.Registry) | Should -Be ""
    }

    It "権限・サービス・自動起動を変更しない" {
        (findPattern $code $script:bannedCodePatterns.PrivilegeService) | Should -Be ""
    }

    It "実行ポリシーを恒久変更せず、Bypass も使わない" {
        (findPattern $code $script:bannedCodePatterns.ExecutionPolicySet) | Should -Be ""
        (findPattern $code $script:bannedCodePatterns.ExecutionPolicyBypass) | Should -Be ""
        # 起動用 .bat も同じ（RemoteSigned で起動する）
        $bat = [System.IO.File]::ReadAllText($launcher)
        ($bat -match 'Bypass') | Should -Be $false
        ($bat -match 'ExecutionPolicy RemoteSigned') | Should -Be $true
    }

    It "ダウンロードの印（Mark-of-the-Web）を、scripts・起動用の bat・起動口の exe のどれも外さない" {
        (findPattern $code $script:bannedCodePatterns.MarkOfTheWeb) | Should -Be ""
        [System.IO.File]::ReadAllText($launcher) | Should -Not -Match $script:bannedCodePatterns.MarkOfTheWeb
        [System.IO.File]::ReadAllText("$rootDir\installer\tebunko.cs") | Should -Not -Match $script:bannedCodePatterns.MarkOfTheWeb
    }

    It "ダウンロードの印の検査は <label> を見つける" -TestCases @(
        @{ label = "Unblock-File"; line = "Get-ChildItem `$dir -Recurse | Unblock-File" }
        @{ label = "ストリームの名前"; line = "Remove-Item -LiteralPath `"`${file}:Zone.Identifier`"" }
        @{ label = "すべてのストリームの削除"; line = "Remove-Item -LiteralPath `$file -Stream *" }
        @{ label = "ストリームの中身を空にする"; line = "Clear-Content -LiteralPath `$file -Stream `$name" }
    ) {
        param ($label, $line)
        $file = Join-Path $TestDrive "motw_hit.ps1"
        [System.IO.File]::WriteAllText($file, $line + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
        (findPattern (getCodeLines @($file)) $script:bannedCodePatterns.MarkOfTheWeb) | Should -Not -Be ""
    }

    It "ダウンロードの印の検査は <label> を見つけない" -TestCases @(
        @{ label = "コメント行"; line = "# Unblock-File は使わない" }
        @{ label = "ストリームの変数と型"; line = "`$zipStream = New-Object System.IO.MemoryStream" }
        @{ label = "-Stream で始まる別の名前"; line = "writeRows -StreamWriter `$writer" }
    ) {
        param ($label, $line)
        $file = Join-Path $TestDrive "motw_miss.ps1"
        [System.IO.File]::WriteAllText($file, $line + "`r`n", (New-Object System.Text.UTF8Encoding($true)))
        (findPattern (getCodeLines @($file)) $script:bannedCodePatterns.MarkOfTheWeb) | Should -Be ""
    }

    It "資格情報を入力要求・保存しない" {
        (findPattern $code $script:bannedCodePatterns.Credential) | Should -Be ""
    }

    It "壊れたハッシュ（MD5・SHA-1）と、FIPS 準拠でないハッシュの実装を使わない" {
        # FIPS モードの Windows では、FIPS 準拠でない実装（MD5・*Managed）を作ると例外になり起動できなくなる
        (findPattern $code $script:bannedCodePatterns.WeakHash) | Should -Be ""
    }

    It "リモート実行を行わない" {
        (findPattern $code $script:bannedCodePatterns.Remote) | Should -Be ""
    }

    It "外部プロセスの起動は explorer.exe・固定のメモ帳（エラー記録）と、openWithEditor が getTextEditorChoice で選んだエディタ（固定のメモ帳か、testTextEditorPath を通ったもの）だけ" {
        # エディタは、利用者が自分の設定ファイル（setting.config の textEditorPath）に書いたものだけ。既定はメモ帳の固定のパス（$env:SystemRoot\System32\notepad.exe。既定のアプリの登録に頼らない）
        $starts = @($code | Where-Object { $_.Text -match 'Start-Process' })
        (@($starts | Where-Object { $_.Text -notmatch 'explorer\.exe' -and $_.Text -notmatch 'SystemRoot.*System32\\notepad\.exe' -and $_.Text -notmatch 'Start-Process -FilePath \$choice\.Path ' } |
            ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        # エディタの起動は 1 か所（openWithEditor。選ぶ処理を通ることは、下の「openWithEditor は …」で確かめる）
        @($starts | Where-Object { $_.Text -match '\$choice\.Path' }).Count | Should -Be 1
    }

    It "ProcessStartInfo・[System.Diagnostics.Process]::Start を使うのは open_source.ps1 の openWithShell だけ（1 か所）" {
        $starts = @($code | Where-Object { $_.Text -match 'ProcessStartInfo|\[System\.Diagnostics\.Process\]::Start\(' })
        $starts.Count | Should -Be 2
        (@($starts | Where-Object { $_.File -ne "open_source.ps1" } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
    }

    It "tebunko.bat が起動する外部のプログラムは conhost.exe・powershell.exe・notepad.exe だけ（起動に失敗したときだけ notepad.exe を開く）" {
        $bat = [System.IO.File]::ReadAllText($launcher)
        $names = @([regex]::Matches($bat, '\b[A-Za-z0-9_]+\.exe\b') | ForEach-Object { $_.Value.ToLowerInvariant() } | Sort-Object -Unique)
        (@($names | Where-Object { $_ -notin @("conhost.exe", "powershell.exe", "notepad.exe") }) -join ", ") | Should -Be ""
        ($names -contains "notepad.exe") | Should -Be $true
    }

    It "プロセスの強制終了は office_process.ps1 の 1 か所だけ（起動時の前回残った Office の確認。止める対象は記録のあるものだけ）" {
        $stops = @($code | Where-Object { $_.Text -match 'Stop-Process' })
        $stops.Count | Should -Be 1
        $stops[0].File | Should -Be "office_process.ps1"
    }

    It "Stop-Process は、office_process.ps1 の stopOfficeProcesses の中の 1 か所で、止める前に isSameOfficeProcess で名前と起動時刻を照らす" {
        $result = getKillViolations ([System.IO.File]::ReadAllText("$scriptsDir\shared\office\office_process.ps1")) "StopProcess"
        (@($result.Places) -join ",") | Should -Be "stopOfficeProcesses"
        (@($result.Unchecked) -join ",") | Should -Be ""
    }

    It "getKillViolations（Stop-Process）: <name>" -TestCases @(
        @{ name = "照合のあとの Stop-Process"; code = 'function a { if (isSameOfficeProcess $p "X" 1) { Stop-Process -Id 1 -Force } }'; places = "a"; unchecked = "" }
        @{ name = "照合の前の Stop-Process"; code = 'function a { Stop-Process -Id 1 -Force; isSameOfficeProcess $p "X" 1 }'; places = "a"; unchecked = "a" }
        @{ name = "照合なしの Stop-Process"; code = 'function a { Stop-Process -Id 1 -Force }'; places = "a"; unchecked = "a" }
    ) {
        param ($name, $code, $places, $unchecked)
        $result = getKillViolations $code "StopProcess"
        ($result.Places -join ",") | Should -Be $places
        ($result.Unchecked -join ",") | Should -Be $unchecked
    }

    It "writeTextEditorPath を空でない値で呼ぶのは pickAndSaveTextEditor の 1 か所だけで、その前に getTextEditorPickResult の Ok を確かめている" {
        $all = New-Object System.Collections.Generic.List[string]
        foreach ($file in (Get-ChildItem -LiteralPath "$scriptsDir" -Recurse -Filter *.ps1)) {
            $result = getEditorWriteViolations ([System.IO.File]::ReadAllText($file.FullName))
            foreach ($place in $result.Places) { $all.Add("$place") }
            foreach ($place in $result.Unchecked) { $all.Add("確かめなし:$place") }
        }
        ($all.ToArray() -join ",") | Should -Be "pickAndSaveTextEditor"
    }

    It "getEditorWriteViolations: <name>" -TestCases @(
        @{ name = "確かめたあとの保存"; code = 'function a { $result = getTextEditorPickResult $p $e $v; if (-not $result.Ok) { return }; writeTextEditorPath $p }'; places = "a"; unchecked = "" }
        @{ name = "確かめない保存"; code = 'function a { writeTextEditorPath $p }'; places = "a"; unchecked = "a" }
        @{ name = "確かめる前の保存"; code = 'function a { writeTextEditorPath $p; $result = getTextEditorPickResult $p $e $v; $result.Ok }'; places = "a"; unchecked = "a" }
        @{ name = "書いたあとで Ok を見る"; code = 'function a { $result = getTextEditorPickResult $p $e $v; writeTextEditorPath $p; if ($result.Ok) { 1 } }'; places = "a"; unchecked = "a" }
        @{ name = "別の変数の Ok を見る"; code = 'function a { $r = getTextEditorPickResult $p $e $v; $x = @{ Ok = $true }; if (-not $x.Ok) { return }; writeTextEditorPath $p }'; places = "a"; unchecked = "a" }
        @{ name = "結果の Ok を見ない"; code = 'function a { $r = getTextEditorPickResult $p $e $v; writeTextEditorPath $p }'; places = "a"; unchecked = "a" }
        @{ name = "空の保存（メモ帳に戻す）は数えない"; code = 'function a { writeTextEditorPath "" }'; places = ""; unchecked = "" }
    ) {
        param ($name, $code, $places, $unchecked)
        $result = getEditorWriteViolations $code
        ($result.Places -join ",") | Should -Be $places
        ($result.Unchecked -join ",") | Should -Be $unchecked
    }

    It "別の止め方（taskkill・CloseMainWindow・WMI の Terminate・spps・kill コマンド）は使わない（0 件）" {
        findPattern $code '\btaskkill\b|\bCloseMainWindow\b|\bTerminate\b|\bspps\b|(^|[;|&({\s])kill\s+-?\w' | Should -Be ""
    }

    It "プロセスを止める .Kill() は、決まった 3 か所（quitApp・OfficeWatchdog の Start・IndexingSession の KillOffice）だけで、どれも同じ関数の中で、止める前に照合（isSameOfficeProcess、または compareOfficeProcess の結果が Same の枝）を通す" {
        $found = New-Object System.Collections.Generic.List[string]
        $unchecked = New-Object System.Collections.Generic.List[string]
        foreach ($file in $scriptFiles) {
            $result = getKillViolations ([System.IO.File]::ReadAllText($file))
            $fileName = [System.IO.Path]::GetFileName($file)
            foreach ($place in $result.Places) { $found.Add("${fileName}:$place") }
            foreach ($place in $result.Unchecked) { $unchecked.Add("${fileName}:$place") }
        }
        (@($found | Sort-Object) -join ", ") | Should -Be "indexing_session.ps1:KillOffice, office_app.ps1:quitApp, office_app.ps1:Start"
        (@($unchecked) -join ", ") | Should -Be ""
    }

    It "getKillViolations: <name>" -TestCases @(
        @{ name = "照合のある .Kill()"; code = 'function a { $p = Get-Process; if (isSameOfficeProcess $p "X" 1) { $p.Kill() } }'; places = "a"; unchecked = "" }
        @{ name = ".Kill() のあとにある照合は数えない"; code = 'function a { $p = Get-Process; $p.Kill(); isSameOfficeProcess $p "X" 1 }'; places = "a"; unchecked = "a" }
        @{ name = "照合の無い .Kill()"; code = 'function a { $p = Get-Process; $p.Kill() }'; places = "a"; unchecked = "a" }
        @{ name = "クラスのメソッドの中の .Kill()"; code = 'class C { [void] M($p) { $p.Kill() } }'; places = "M"; unchecked = "M" }
        @{ name = "別の関数にある照合は数えない"; code = 'function a { isSameOfficeProcess 1 2 3 } function b { $p.Kill() }'; places = "b"; unchecked = "b" }
        @{ name = "関数の外の .Kill()"; code = '$p.Kill()'; places = "(関数の外)"; unchecked = "(関数の外)" }
        @{ name = "switch の Same の枝の .Kill()"; code = 'function a { switch (compareOfficeProcess $p "X" 1) { "Same" { $p.Kill() } default { } } }'; places = "a"; unchecked = "" }
        @{ name = "-eq Same の枝の .Kill()"; code = 'function a { if ((compareOfficeProcess $p "X" 1) -eq "Same") { $p.Kill() } }'; places = "a"; unchecked = "" }
        @{ name = "switch の Same でない枝の .Kill()"; code = 'function a { switch (compareOfficeProcess $p "X" 1) { "Same" { } default { $p.Kill() } } }'; places = "a"; unchecked = "a" }
        @{ name = "-ne Same の枝の .Kill()"; code = 'function a { if ((compareOfficeProcess $p "X" 1) -ne "Same") { $p.Kill() } }'; places = "a"; unchecked = "a" }
        @{ name = "compareOfficeProcess を呼ぶだけで Same と比べない .Kill()"; code = 'function a { $r = compareOfficeProcess $p "X" 1; $p.Kill() }'; places = "a"; unchecked = "a" }
        @{ name = "compareOfficeProcess の結果を .Kill() のあとで比べる"; code = 'function a { $p.Kill(); if ((compareOfficeProcess $p "X" 1) -eq "Same") { } }'; places = "a"; unchecked = "a" }
        @{ name = "compareOfficeProcess でない比べの Same の枝の .Kill()"; code = 'function a { if ($r -eq "Same") { $p.Kill() } }'; places = "a"; unchecked = "a" }
        @{ name = "-not で打ち消した Same の枝の .Kill()"; code = 'function a { if (-not ((compareOfficeProcess $p "X" 1) -eq "Same")) { $p.Kill() } }'; places = "a"; unchecked = "a" }
        @{ name = "switch の対象が compareOfficeProcess の呼び出しそのものでない（配列に混ぜた）Same の枝の .Kill()"; code = 'function a { switch ((compareOfficeProcess $p "X" 1), "Same") { "Same" { $p.Kill() } } }'; places = "a"; unchecked = "a" }
        @{ name = "左右を入れ替えた Same -eq compareOfficeProcess の枝の .Kill()"; code = 'function a { if ("Same" -eq (compareOfficeProcess $p "X" 1)) { $p.Kill() } }'; places = "a"; unchecked = "" }
        @{ name = "-or で Same でない場合も入る枝の .Kill()"; code = 'function a { if ((compareOfficeProcess $p "X" 1) -eq "Different" -or $x -eq "Same") { $p.Kill() } }'; places = "a"; unchecked = "a" }
    ) {
        param ($name, $code, $places, $unchecked)
        $result = getKillViolations $code
        ($result.Places -join ",") | Should -Be $places
        ($result.Unchecked -join ",") | Should -Be $unchecked
    }
}

Describe "Office ファイルを安全に開くこと（docs/safety/checks.md「Office ファイルを開くときの設定」）" -Tag Meta {
    BeforeAll {
        $app = @($code | Where-Object { $_.File -eq "office_app.ps1" })
        $extract = @($code | Where-Object { $_.File -eq "extract_office.ps1" })
    }

    It "マクロを強制的に無効にしてから開く（AutomationSecurity = 3）" {
        (findPattern $app 'AutomationSecurity\s*=\s*3') | Should -Not -Be ""
    }

    It "イベントマクロを発火させない（EnableEvents = false）" {
        (findPattern $app 'EnableEvents\s*=\s*\$false') | Should -Not -Be ""
    }

    It "外部リンクを更新しない（AskToUpdateLinks = false・Open の UpdateLinks = 0）" {
        (findPattern $app 'AskToUpdateLinks\s*=\s*\$false') | Should -Not -Be ""
        # Excel の Workbooks.Open（第 2 引数 UpdateLinks = 0・第 3 引数 ReadOnly = $true）。3.2 の「原本は読み取り専用で開く」も兼ねる
        (findPattern $extract '\.Open\(\$openPath,\s*0,\s*\$true') | Should -Not -Be ""
    }

    It "インデクサの Office は画面に出さない（Visible = false）" {
        (findPattern $app 'Visible\s*=\s*\$false') | Should -Not -Be ""
        # 可視にするのは、画面から元のファイルを開くとき（ui/open_source.ps1）と、利用者のファイルが入った Excel・Word・PowerPoint を利用者に渡すとき（office_app.ps1 の restoreHandedOverApp。handOverApp と retryKeptApps が呼ぶ）だけ
        $visible = @($code | Where-Object { $_.Text -match 'Visible["'']?\s*[=,]\s*\$true' })
        (@($visible | Where-Object { $_.File -ne "open_source.ps1" -and $_.File -ne "office_app.ps1" } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        # office_app.ps1 では、restoreHandedOverApp の定義の中に 1 か所だけ（Visible を真にする設定は、表の行 `@("Visible", $true)` の形）
        $inApp = @($visible | Where-Object { $_.File -eq "office_app.ps1" })
        $inApp.Count | Should -Be 1
        $lines = [System.IO.File]::ReadAllLines($inApp[0].Path)
        $start = @(0..($lines.Count - 1) | Where-Object { $lines[$_] -match '^function restoreHandedOverApp\b' })[0]
        $end = @(($start + 1)..($lines.Count - 1) | Where-Object { $lines[$_] -match '^function ' })[0]
        ($inApp[0].Line - 1) | Should -BeGreaterThan $start
        ($inApp[0].Line - 1) | Should -BeLessThan $end
    }

    It "Office の文書を COM で開く呼び出しを書いたファイルは、Excel などの設定に従わせる（AutomationSecurity = 2）。インデックス作成の 2 ファイルは = 3 で守る" {
        # 画面から開く Excel は、プログラムから開くと既定でマクロが有効になる。どこに開く処理を足しても、ここで止まるよう scripts/ 全体を見る。
        # 除くのはインデックス作成（マクロを強制的に無効にする。上の「AutomationSecurity = 3」の It が守る）
        $opens = @($code | Where-Object { $_.Text -match '\b(Workbooks\.(Open|Add)|Documents\.Open|Presentations\.Open)\(' -and $_.Path -notlike "*\scripts\shared\office\office_app.ps1" -and $_.Path -notlike "*\scripts\tebunko\indexer\extract_office.ps1" })
        $missing = New-Object System.Collections.Generic.List[string]
        foreach ($path in @($opens | ForEach-Object { $_.Path } | Select-Object -Unique)) {
            if (@($code | Where-Object { $_.Path -eq $path -and $_.Text -match 'AutomationSecurity\s*=\s*2|setExcelAutomationSecurity\s+\$\w+\s+2' }).Count -eq 0) {
                $missing.Add($path)
            }
        }
        $missing | Should -BeNullOrEmpty
    }
}

Describe "細工したOfficeファイル（.docx・.pptx・.xlsx）から身を守ること（docs/safety/checks.md「Office ファイルを開くときの設定」）" -Tag Meta {
    It "XmlDocument への読み込みは newXmlDocument 関数だけで行う（LoadXml を直接呼ばない）" {
        # shared/ui/app_host.ps1 だけは、このツール自身の XAML（利用者の Office ファイルではない）を読むので対象外
        (findPattern @($code | Where-Object { $_.Path -notlike "*\shared\ui\app_host.ps1" }) '\.LoadXml\(') | Should -Be ""
    }

    It "XmlDocument は newXmlDocument 経由でだけ作る（New-Object System.Xml.XmlDocument は office_reader.ps1 の中だけ）" {
        $news = @($code | Where-Object { $_.Text -match 'New-Object\s+System\.Xml\.XmlDocument' })
        (@($news | Where-Object { $_.File -ne "office_reader.ps1" -and $_.Path -notlike "*\shared\ui\app_host.ps1" } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
    }

    It "[xml] への型変換で XML を読み込まない（DTD 無効化を回避できてしまうため）" {
        (findPattern $code '\[xml\]') | Should -Be ""
    }

    It "XmlReaderSettings を作るところは、すべて DTD の処理を禁止する（DtdProcessing = Prohibit）" {
        # 作る数と、Prohibit を入れる数を比べる（ファイルに 1 か所あれば足りる、という見逃しを防ぐ）
        $creations = @($code | Where-Object { $_.Text -match 'New-Object\s+System\.Xml\.XmlReaderSettings' })
        $prohibits = @($code | Where-Object { $_.Text -match 'DtdProcessing\s*=\s*\[System\.Xml\.DtdProcessing\]::Prohibit' })
        ($creations.Count -gt 0) | Should -Be $true
        $prohibits.Count | Should -Be $creations.Count -Because "XmlReaderSettings を作った数だけ Prohibit が要る（作った場所: $(findPattern $creations '.')）"
    }

    It "ZIP の部品・1ファイルの合計のサイズに上限があり、読むのは readZipEntry だけ" {
        (findPattern $code 'zipPartMaxBytes') | Should -Not -Be ""
        (findPattern $code 'zipTotalMaxBytes') | Should -Not -Be ""
        $reads = @($code | Where-Object { $_.Text -match 'function readZipEntry' } | ForEach-Object { $_.File } | Sort-Object -Unique)
        ($reads -join ", ") | Should -Be "office_reader.ps1"
    }

    It "ZIP の部品の中身を実際に読む（entry.Open()・ReadToEnd）のは readZipEntry 関数と、上限を付けたシートの流れ読みだけ" {
        # 上限の判定（zipPartMaxBytes・zipTotalMaxBytes）を迂回して、office_reader.ps1 のほかの関数が
        # 直接 ZIP の中身を読んでしまわないことを、関数の行範囲で確かめる
        $officeReaderLines = @($code | Where-Object { $_.File -eq "office_reader.ps1" })
        $funcStarts = @($officeReaderLines | Where-Object { $_.Text -match '^\s*function\s+\w+' } | Sort-Object Line)
        # readZipEntry のほかに、シートのヘッダー・フッターを流れで読む readXlsxSheetHeaderFooter だけは、
        # 1ファイルの合計の上限（zipSheetStreamMaxBytes。実際に読んだ量を LimitedReadStream で数えて打ち切る）を付けて entry.Open() してよい
        # readZipEntryBytes（埋め込んだファイルをバイト列で読む）は、readZipEntry と同じ上限の数え方（checkZipEntrySize）を通し、
        # 申告の大きさだけ確保して読む。埋め込みの Excel のシートも readZipEntryBytes で読む（office_embedded.ps1 では
        # entry.Open() を使わない）。出す文字数は addEmbeddedOutputChars で数えて上限を付ける
        $ranges = @()
        foreach ($fn in @("readZipEntry", "readXlsxSheetHeaderFooter", "readZipEntryBytes")) {
            $start = ($funcStarts | Where-Object { $_.Text -match "function\s+$fn\b" }).Line
            $start | Should -Not -BeNullOrEmpty
            $end = ($funcStarts | Where-Object { $_.Line -gt $start } | Sort-Object Line | Select-Object -First 1).Line
            if (-not $end) { $end = [int]::MaxValue }
            $ranges += , @($start, $end)
        }
        $streamed = @($officeReaderLines | Where-Object { $_.Line -ge $ranges[1][0] -and $_.Line -lt $ranges[1][1] })
        # 流れ読みは、1ファイルの残り（zipSheetStreamMaxBytes − zipSheetStreamReadBytes）で止める包み（LimitedReadStream）を通す
        (findPattern $streamed 'LimitedReadStream\]::new\(\$inner,\s*\$remaining\)') | Should -Not -Be ""
        (findPattern $streamed '\$script:zipSheetStreamReadBytes\s*\+=') | Should -Not -Be ""

        $embeddedLines = @($code | Where-Object { $_.File -eq "office_embedded.ps1" })
        $embeddedStarts = @($embeddedLines | Where-Object { $_.Text -match '^\s*function\s+\w+' } | Sort-Object Line)
        function getEmbeddedFunctionLines([string]$name) {
            $start = ($embeddedStarts | Where-Object { $_.Text -match "function\s+$name\b" }).Line
            $start | Should -Not -BeNullOrEmpty
            $end = ($embeddedStarts | Where-Object { $_.Line -gt $start } | Sort-Object Line | Select-Object -First 1).Line
            if (-not $end) { $end = [int]::MaxValue }
            return @($embeddedLines | Where-Object { $_.Line -ge $start -and $_.Line -lt $end })
        }
        # シートは readZipEntryBytes で読む（偽りの申告は部品ごとの上限で止まり、読んだ大きさは合計に数わる）
        (findPattern (getEmbeddedFunctionLines "readXlsxCellLines") 'readZipEntryBytes\s+\$zip') | Should -Not -Be ""
        # シートの XML の文字数にも上限を付け、文字のセルごとに出す文字数を数える
        $sheetLines = getEmbeddedFunctionLines "readXlsxSheetCellLines"
        (findPattern $sheetLines 'MaxCharactersInDocument\s*=\s*\$script:zipPartMaxBytes') | Should -Not -Be ""
        (findPattern $sheetLines 'addEmbeddedOutputChars\s+\$state') | Should -Not -Be ""
        (findPattern (getEmbeddedFunctionLines "addEmbeddedOutputChars") '-gt\s+\$script:embeddedOutputMaxChars') | Should -Not -Be ""

        # 対象は Office の読み取りと取り込みの全ファイル。ExtractToFile・CopyTo も同じく上限を迂回して中身を出せる
        $readerFiles = @($code | Where-Object { $_.Path -like "*\scripts\shared\office\*" -or $_.Path -like "*\scripts\tebunko\indexer\*" })
        # ZIP と関係のない既存の使い方（runspace を開く・状態ファイルを読む）は対象から外す
        $notZip = '^\s*(\$runspace|\$this\.Runspace)\.Open\(\)\s*$|^\s*\$(lines|text)\s*=\s*\$reader\.ReadToEnd\(\)'
        $targets = @($readerFiles | Where-Object { $_.Text -match '\.Open\(\)|ReadToEnd\(\)|ExtractToFile|ExtractToDirectory|Expand-Archive|\.CopyTo\(' -and $_.Text -notmatch $notZip })
        $outside = @($targets | Where-Object {
            $t = $_
            if ($t.File -eq "office_embedded.ps1") {
                return $true  # 埋め込みを読むファイルは、部品を直接開かない（readZipEntry・readZipEntryBytes を通す）
            }
            if ($t.File -eq "xlsx_writer.ps1") {
                # 検索結果を書き出す側（書き込み専用の entry.Open()）。読む側ではない。外すのは書き込みの関数 2 つの中だけ
                $ast = [System.Management.Automation.Language.Parser]::ParseFile($t.Path, [ref]$null, [ref]$null)
                $writers = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -in @("addXlsxEntry", "newXlsxWriter") }, $true))
                return @($writers | Where-Object { $t.Line -ge $_.Extent.StartLineNumber -and $t.Line -le $_.Extent.EndLineNumber }).Count -eq 0
            }
            $t.File -ne "office_reader.ps1" -or @($ranges | Where-Object { $t.Line -ge $_[0] -and $t.Line -lt $_[1] }).Count -eq 0
        })
        (@($outside | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        ($targets.Count -gt 0) | Should -Be $true  # 検査の取りこぼし（対象0件で通る）を防ぐ
    }

    It "1ファイルで読む量の合計（readZipEntry の zipTotalReadBytes と、シートの流れ読みの zipSheetStreamReadBytes）は、readXlsxObjectUnits の始めで0にし、流れ読みは数えて止める包みを通す" {
        $officeReaderLines = @($code | Where-Object { $_.File -eq "office_reader.ps1" })
        $funcStarts = @($officeReaderLines | Where-Object { $_.Text -match '^\s*function\s+\w+' } | Sort-Object Line)
        function getReaderFunctionLines([string]$name) {
            $start = ($funcStarts | Where-Object { $_.Text -match "function\s+$name\b" }).Line
            $start | Should -Not -BeNullOrEmpty
            $end = ($funcStarts | Where-Object { $_.Line -gt $start } | Sort-Object Line | Select-Object -First 1).Line
            if (-not $end) { $end = [int]::MaxValue }
            return @($officeReaderLines | Where-Object { $_.Line -ge $start -and $_.Line -lt $end })
        }
        # 合計を数え直さないと、2つ目以降のファイルが前のファイルの続きの量で打ち切られる（または上限が効かなくなる）
        $units = getReaderFunctionLines "readXlsxObjectUnits"
        (findPattern $units '\$script:zipTotalReadBytes\s*=\s*0') | Should -Not -Be ""
        (findPattern $units '\$script:zipSheetStreamReadBytes\s*=\s*0') | Should -Not -Be ""
        # ヘッダー・フッターの流れ読みは、同じ部品を指す <sheet> が複数あっても1回だけ（結果を使い回す）
        (findPattern $units 'ContainsKey\(\$rel\.Target\)') | Should -Not -Be ""

        # entry.Open() の結果は、数えて止める包みに入れて XmlReader に渡す（包みを通さない読み方が増えたら落ちる）
        $header = getReaderFunctionLines "readXlsxSheetHeaderFooter"
        $opens = @($header | Where-Object { $_.Text -match '\.Open\(\)' })
        $opens.Count | Should -Be 1
        $opens[0].Text | Should -Match '\$inner\s*=\s*\$entry\.Open\(\)'
        (findPattern $header 'XmlReader\]::Create\(\$stream,') | Should -Not -Be ""
        (findPattern $header 'XmlReader\]::Create\(\$inner') | Should -Be ""

        # 包みは、読んだ量が上限を超えたら止める
        $classStart = ($officeReaderLines | Where-Object { $_.Text -match '^class\s+LimitedReadStream\b' }).Line
        $classStart | Should -Not -BeNullOrEmpty
        $classLines = @($officeReaderLines | Where-Object { $_.Line -ge $classStart -and $_.Line -lt ($classStart + 30) })
        (findPattern $classLines '\$this\.ReadBytes\s*\+=') | Should -Not -Be ""
        (findPattern $classLines '\$this\.ReadBytes\s+-gt\s+\$this\.Limit') | Should -Not -Be ""
    }

    It "受け取る zip（index_archive.ps1）のエントリーを開く（.Open()）のは、書き込みの 2 つと上限付きの読み取りの 2 つの関数だけで、ReadToEnd は使わない" {
        # 申告の大きさ（送り手が書ける）に頼らず、実際に読んだ大きさを数えて打ち切る関数（readArchiveEntryBytesLimited・extractArchiveEntryToFile）を通さずに
        # 中身を全量読む処理が足されないよう、関数の行範囲で確かめる
        # 画面層にも同じ名前のファイル（ui\index\index_archive.ps1）があるので、状態層の index\index_archive.ps1 だけに絞る
        $archiveLines = @($code | Where-Object { $_.File -eq "index_archive.ps1" -and $_.Path -notmatch "[\\/]ui[\\/]" })
        $funcStarts = @($archiveLines | Where-Object { $_.Text -match '^\s*function\s+\w+' } | Sort-Object Line)
        $ranges = @()
        foreach ($fn in @("writeArchiveBytes", "writeArchiveFile", "readArchiveEntryBytesLimited", "extractArchiveEntryToFile")) {
            $startRow = @($funcStarts | Where-Object { $_.Text -match "function\s+$fn\b" })[0]
            $startRow | Should -Not -BeNullOrEmpty
            $start = $startRow.Line
            $end = ($funcStarts | Where-Object { $_.Path -eq $startRow.Path -and $_.Line -gt $start } | Sort-Object Line | Select-Object -First 1).Line
            if (-not $end) { $end = [int]::MaxValue }
            $ranges += , @($start, $end, $startRow.Path)
        }
        $opens = @($archiveLines | Where-Object { $_.Text -match '\.Open\(\)' })
        ($opens.Count -gt 0) | Should -Be $true  # 対象 0 件で通ってしまうのを防ぐ
        $outside = @($opens | Where-Object { $o = $_; @($ranges | Where-Object { $o.Path -eq $_[2] -and $o.Line -ge $_[0] -and $o.Line -lt $_[1] }).Count -eq 0 })
        (@($outside | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        (findPattern $archiveLines 'ReadToEnd') | Should -Be ""
    }

    It "readZipEntry の StringBuilder に容量を渡さない（申告の大きさぶんのメモリを先に確保しないため）" {
        $officeReaderLines = @($code | Where-Object { $_.File -eq "office_reader.ps1" })
        $funcStarts = @($officeReaderLines | Where-Object { $_.Text -match '^\s*function\s+\w+' } | Sort-Object Line)
        $start = ($funcStarts | Where-Object { $_.Text -match 'function\s+readZipEntry\b' }).Line
        $start | Should -Not -BeNullOrEmpty
        $end = ($funcStarts | Where-Object { $_.Line -gt $start } | Sort-Object Line | Select-Object -First 1).Line
        if (-not $end) { $end = [int]::MaxValue }
        $inside = @($officeReaderLines | Where-Object { $_.Line -ge $start -and $_.Line -lt $end })
        $builders = @($inside | Where-Object { $_.Text -match 'System\.Text\.StringBuilder' })
        ($builders.Count -gt 0) | Should -Be $true
        # 引数なし（行末が StringBuilder）であること。容量を渡す書き方（括弧・数字）は、どれも当たらない
        (@($builders | Where-Object { $_.Text -notmatch 'System\.Text\.StringBuilder\s*$' } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
    }

    It "XmlDocument を作る（New-Object System.Xml.XmlDocument）のは newXmlDocument 関数の中だけ" {
        # ファイル単位の確かめ（上の「newXmlDocument 経由でだけ作る」）に加え、office_reader.ps1 の
        # ほかの関数が newXmlDocument を経由せずに直接 XmlDocument を作っていないことを、関数の行範囲で確かめる
        $officeReaderLines = @($code | Where-Object { $_.File -eq "office_reader.ps1" })
        $funcStarts = @($officeReaderLines | Where-Object { $_.Text -match '^\s*function\s+\w+' } | Sort-Object Line)
        $start = ($funcStarts | Where-Object { $_.Text -match 'function\s+newXmlDocument\b' }).Line
        $start | Should -Not -BeNullOrEmpty
        $end = ($funcStarts | Where-Object { $_.Line -gt $start } | Sort-Object Line | Select-Object -First 1).Line
        if (-not $end) { $end = [int]::MaxValue }

        $targets = @($officeReaderLines | Where-Object { $_.Text -match 'New-Object\s+System\.Xml\.XmlDocument' })
        $outside = @($targets | Where-Object { $_.Line -lt $start -or $_.Line -ge $end })
        (@($outside | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        ($targets.Count -gt 0) | Should -Be $true
    }
}

Describe "取り込み対象のファイルを書き換えないこと（docs/safety/file-access.md「取り込み対象のファイルは書き換えない」）" -Tag Meta {
    # 書き込み・削除の API に元のパスを渡さないことは、変数の名前でなく書く API そのものを見る
    # tests/meta/source_write.Tests.ps1（書く API の許可リスト）と remove_entry.Tests.ps1（消す入口）が守る

    It "検索結果の出力先（OutputPath）は、作業フォルダの一時の置き場の名前（newExportTarget の Path）からだけ作る" {
        $requests = @($code | Where-Object { $_.Text -match 'newExportRequest\s+\$' })
        ($requests.Count -gt 0) | Should -Be $true
        (@($requests | Where-Object { $_.File -ne "open_source.ps1" -or $_.Text -notmatch 'newExportRequest\s+\$snapshot\.Shared\s+\$target\.Path\s' } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        # $target は newExportTarget の結果だけ（出力先を利用者の入力や元のファイルのパスから作らない）
        $targets = @($code | Where-Object { $_.Text -match 'newExportTarget\s+\$format' })
        $targets.Count | Should -Be 1
        $targets[0].File | Should -Be "open_source.ps1"
        # ほかの所で OutputPath に値を入れない（要求の作り方は newExportRequest の 1 か所）
        (@($code | Where-Object { $_.Text -match '\.OutputPath\s*=[^=]' } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
    }

    It "原本を読むのはコピーを作る処理（copyFileShared）だけ" {
        # copyFileShared は読み取りだけで開き、コピー先（作業フォルダ）へ書く
        (findPattern $code 'function copyFileShared') | Should -Not -Be ""
        $fs = @($code | Where-Object { $_.File -eq "fs.ps1" -and $_.Text -match '\$sourcePath' })
        (@($fs | Where-Object {
            $_.Text -match 'Remove-Item|WriteAllText|WriteAllLines|StreamWriter|Move-Item|\[System\.IO\.(File|Directory)\]::(Move|Delete|WriteAll)'
        } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
        (findPattern $fs '\[System\.IO\.FileAccess\]::Read') | Should -Not -Be ""
    }

    It "取り込みの入口（ingestFile・extractTextFile・extractPdfFile・extractWorkbook・extractDocument）が元のパス（sourcePath 変数）を渡してよいのは、許した処理だけ" {
        # 元を直接読む処理に sourcePath を渡すと落ちる。読むのは、作業領域のコピー（copyFileShared の先）だけ。許す処理は getSourcePathViolations のコメントにある
        $entries = @("ingestFile", "extractTextFile", "extractPdfFile", "ingestWorkbook", "readWorkbookWithNative", "extractWorkbook", "extractDocument")
        $found = New-Object System.Collections.Generic.List[string]
        $bad = New-Object System.Collections.Generic.List[string]
        foreach ($file in @("extract_text.ps1", "extract_pdf.ps1", "extract_office.ps1")) {
            $result = getSourcePathViolations ([System.IO.File]::ReadAllText("$scriptsDir\tebunko\indexer\$file")) $entries
            foreach ($name in $result.Found) { $found.Add($name) }
            foreach ($violation in $result.Violations) { $bad.Add("${file}:$violation") }
        }
        (($found | Sort-Object) -join ",") | Should -Be (($entries | Sort-Object) -join ",")
        ($bad -join ", ") | Should -Be ""
    }

    It "元のパスの検査は、<name> を見逃さない" -TestCases @(
        @{ name = "toLongPath 越しの OpenRead"; code = 'function ingestFile { param([string]$sourcePath) [System.IO.File]::OpenRead((toLongPath $sourcePath)) }'; ok = $false }
        @{ name = "toLongPath 越しの ReadAllBytes"; code = 'function ingestFile { param([string]$sourcePath) [System.IO.File]::ReadAllBytes((toLongPath $sourcePath)) }'; ok = $false }
        @{ name = "readTextFile への直接の引数"; code = 'function ingestFile { param([string]$sourcePath) readTextFile $sourcePath 10 }'; ok = $false }
        @{ name = "FileInfo の OpenRead"; code = 'function ingestFile { param([string]$sourcePath) [System.IO.FileInfo]::new((toLongPath $sourcePath)).OpenRead() }'; ok = $false }
        @{ name = "FileInfo の Delete"; code = 'function ingestFile { param([string]$sourcePath) [System.IO.FileInfo]::new((toLongPath $sourcePath)).Delete() }'; ok = $false }
        @{ name = "元をコピー先にした copyFileShared"; code = 'function ingestFile { param([string]$sourcePath) copyFileShared "x" $sourcePath }'; ok = $false }
        @{ name = "GetFullPath"; code = 'function ingestFile { param([string]$sourcePath) [System.IO.Path]::GetFullPath($sourcePath) }'; ok = $false }
        @{ name = "FileInfo の大きさ（許す）"; code = 'function ingestFile { param([string]$sourcePath) [System.IO.FileInfo]::new((toLongPath $sourcePath)).Length }'; ok = $true }
        @{ name = "元をコピー先にした invokeWithSourceCopy"; code = 'function ingestFile { param([string]$sourcePath) invokeWithSourceCopy "x" $sourcePath { } }'; ok = $false }
        @{ name = "invokeWithSourceCopy の元（許す）"; code = 'function ingestFile { param([string]$sourcePath) invokeWithSourceCopy $sourcePath "x" { } }'; ok = $true }
        @{ name = "copyFileShared と GetExtension（許す）"; code = 'function ingestFile { param([string]$sourcePath) copyFileShared $sourcePath "x"; [System.IO.Path]::GetExtension($sourcePath) }'; ok = $true }
    ) {
        $result = getSourcePathViolations $code @("ingestFile")
        $result.Found.Count | Should -Be 1
        ($result.Violations.Count -eq 0) | Should -Be $ok
    }

    It "Office の SaveAs の保存先は作業フォルダのパスだけ" {
        $saves = @($code | Where-Object { $_.Text -match '\.SaveAs' })
        $saves.Count | Should -Be 3
        (@($saves | Where-Object { $_.Text -notmatch 'SaveAs2?\(\$(tmpPath|destPath)' } | ForEach-Object { "$($_.File):$($_.Line)" }) -join ", ") | Should -Be ""
    }

    It "原本は読み取り専用で開く（Excel・Word・PowerPoint）" {
        $extract = @($code | Where-Object { $_.File -eq "extract_office.ps1" })
        # Word: 第 3 引数 ReadOnly = $true / PowerPoint: 第 2 引数 ReadOnly = -1
        # Excel（Open の第 3 引数 ReadOnly = $true）は、2.2 の「外部リンクを更新しない」で UpdateLinks と一緒に確かめる
        (findPattern $extract '\$documents\.Open\(\$sourcePath,\s*\$false,\s*\$true') | Should -Not -Be ""
        (findPattern $extract '\$presentations\.Open\("\$\{sourcePath\}::dummy::",\s*-1') | Should -Not -Be ""
    }
}

Describe "取り込み対象の拡張子が固定であること（docs/safety/checks.md「検査項目と結果」）" -Tag Meta {
    BeforeAll {
        . "$here\helpers\load.ps1"
    }

    It "テキストの拡張子がちょうど 75（既定のアプリで開く 60＋メモ帳で開く 15）で、Office と合わせて 85 ちょうどである" {
        # 足したら必ずここが落ち、docs/safety/checks.md の見直し（開くと実行される種類を含まないか）を促す
        @(${textExtensions}).Count | Should -Be 75
        @(${textOpenExtensions}).Count | Should -Be 60
        @(${textNotepadExtensions}).Count | Should -Be 15
        $expectedNotepad = @(".bat", ".cmd", ".ps1", ".vbs", ".js", ".reg", ".sh", ".py", ".rb", ".pl", ".php", ".lua", ".mjs", ".psm1", ".psd1")
        (@(${textNotepadExtensions}) | Sort-Object) -join "," | Should -Be (($expectedNotepad | Sort-Object) -join ",")
        # メモ帳で開く拡張子はテキストの拡張子に含まれ、既定のアプリで開く拡張子とは重ならない
        (@(${textNotepadExtensions}) | Where-Object { ${textExtensions} -notcontains $_ }) | Should -BeNullOrEmpty
        (@(${textNotepadExtensions}) | Where-Object { ${textOpenExtensions} -contains $_ }) | Should -BeNullOrEmpty

        # PDF の拡張子は .pdf だけで、Office・テキストと合わせて 86 ちょうどである
        (@(${pdfExtensions}) -join ",") | Should -Be ".pdf"
        @(${officeExtensions} + ${textExtensions} + ${pdfExtensions}).Count | Should -Be 86

        # 開くと実行・登録になる、または安全性の理由で対象外にした拡張子は、どちらの一覧にも含まれない
        $forbidden = @(
            ".exe", ".com", ".scr", ".hta", ".wsf", ".wsh", ".jse", ".vbe",
            ".lnk", ".url", ".msi", ".cpl", ".inf", ".ts"
        )
        foreach ($ext in $forbidden) {
            (${officeExtensions} -contains $ext) | Should -Be $false
            (${textExtensions} -contains $ext) | Should -Be $false
            (${pdfExtensions} -contains $ext) | Should -Be $false
        }
    }

    It "実行されうるテキストの拡張子は既定のアプリで開かない" {
        foreach ($ext in @(${textNotepadExtensions})) {
            (testTextOpenWithNotepad "a${ext}") | Should -Be $true -Because "拡張子 ${ext} はメモ帳で開く一覧のはず"
        }
        (@(${textNotepadExtensions}) | Where-Object { ${textOpenExtensions} -contains $_ }) | Should -BeNullOrEmpty
    }

    It "設定で取り込む・開き方を変えても、固定の一覧の外を取り込まず、実行されうる拡張子を既定のアプリで開かない" {
        # 設定ファイルに危険な拡張子や、実行されうる拡張子を含む指定を書いても、設定を読む関数と一覧を作る関数を通すと固定の一覧の外に出ない
        $config = Join-Path $TestDrive "safety_text_ext.config"
        $dangerous = @(".exe", ".com", ".scr", ".hta", ".lnk", ".msi", ".ts")
        $json = ConvertTo-Json -Depth 4 @{ indexExtensionExcludes = @{ "営業" = $dangerous }; notepadTextExtensions = @($dangerous + ${textNotepadExtensions}) }
        [System.IO.File]::WriteAllText($config, $json, (New-Object System.Text.UTF8Encoding($false)))
        $read = readTextExtensionSettings $config
        # 読む側は形を整えるだけで 75 個の外も持つ（書き戻しで消さないため）。75 個に絞るのは使う側
        @($read.IndexExcludes["営業"]).Count | Should -Be $dangerous.Count
        @(getTextTargetExtensions $read.IndexExcludes["営業"] | Where-Object { ${textExtensions} -notcontains $_ }).Count | Should -Be 0 -Because "固定の一覧に無い拡張子は、取り込む一覧に入らない"

        # 取り込む一覧は、固定の一覧の部分集合（どんな設定でも増えない）
        foreach ($excluded in @(@(), $dangerous, @(".txt", ".log"), @(${textExtensions}))) {
            $targets = @(getTextTargetExtensions $excluded)
            @($targets | Where-Object { ${textExtensions} -notcontains $_ }).Count | Should -Be 0
            foreach ($ext in $dangerous) {
                $targets | Should -Not -Contain $ext
            }
        }

        # 実行・登録になる拡張子は、設定が空でも、すべての拡張子を追加にしても、メモ帳で開く（"default" にならない）
        foreach ($extra in @(@(), @(${textOpenExtensions}), @(${textExtensions}), $dangerous)) {
            foreach ($ext in @(${textNotepadExtensions})) {
                (getTextOpenWay "a${ext}" $extra) | Should -Be "notepad" -Because "拡張子 ${ext} は追加の指定にかかわらずメモ帳のはず"
            }
        }
        # 固定の一覧の外（.exe など）は、追加にしてもメモ帳の対象にならない
        foreach ($ext in $dangerous) {
            (getTextOpenWay "a${ext}" @($dangerous)) | Should -Be "default"
        }
    }
}

Describe "書き込み先が限られていること（docs/safety/file-access.md「書き込み・削除する場所」）" -Tag Meta {
    It "書き込みに使うフォルダの定義は、設定ファイルの置き場所（ツールのフォルダか既定のワークスペース）と前の版の片付け先（TEMP）だけ" {
        $paths = @($code | Where-Object { $_.File -in @("paths.ps1", "workspace.ps1", "data_dir.ps1", "settings.ps1") })
        # 設定ファイルの置き場所は、ツールのフォルダか、書き込めないときの既定のワークスペースだけ
        (findPattern $paths 'return Join-Path \(getDataDir \$root \$defaultWorkDir\) "setting\.config"') | Should -Not -Be ""
        (findPattern $paths '\$\{settingsFile\}\s*=\s*getSettingsFilePath\s+\$\{rootDir\}\s+\(getDefaultWorkDir\)') | Should -Not -Be ""
        (findPattern $paths 'return \$fallbackDir') | Should -Not -Be ""
        # ワークスペースは設定から決め、中の場所はワークスペースのフォルダから組み立てる
        (findPattern $paths '\$\{script:workspace\}\s*=\s*\[Workspace\]::new\(\(getWorkDir\)\)') | Should -Not -Be ""
        (findPattern $paths '\$this\.IndexDir\s*=\s*"\$dir\\store\\content"') | Should -Not -Be ""
        (findPattern $paths '\$\{legacyTmpParent\}\s*=\s*Join-Path\s*\(\[System\.IO\.Path\]::GetTempPath\(\)\)\s*"tebunko"') | Should -Not -Be ""
        (findPattern $paths '\$this\.TmpRoot\s*=\s*"\$dir\\tmp"') | Should -Not -Be ""
        (findPattern $paths '\$this\.OfficePidRoot\s*=\s*"\$dir\\office_pids"') | Should -Not -Be ""
        (findPattern $paths '\$this\.PublishDir\s*=\s*"\$dir\\') | Should -Not -Be ""
    }

    It "起動に失敗したときの記録の置き場所は、ツールのフォルダだけ（startup_error.ps1・tebunko.bat）" {
        $guiCode = @($code | Where-Object { $_.File -eq "startup_error.ps1" })
        (findPattern $guiCode 'Join-Path\s+\$toolDir\s+"startup_error\.txt"') | Should -Not -Be ""
        $bat = [System.IO.File]::ReadAllText($launcher)
        ($bat -match "Join-Path\s+\`$root\s+'startup_error\.txt'") | Should -Be $true
    }

    It "%LOCALAPPDATA%・%TEMP% に書かない（場所を環境から得る書き方が、許すものの一覧に収まっている。前の版の片付け先の GetTempPath は別の It で確かめる）" {
        $bat = [System.IO.File]::ReadAllText($launcher)
        (getWritePlaceViolations $code $bat) -join ", " | Should -Be ""
    }

    It "書き込み先の検査は、違反を 1 つ入れると期待する決まりで落ちる: <Case>" -TestCases @(
        # Rules = 落ちる決まりの名前（getWritePlaceViolations が返す文字列の先頭）。ちょうどこの集まりで落ちること
        @{ Case = '$env:LOCALAPPDATA'; File = "x.ps1"; Text = '$d = Join-Path $env:LOCALAPPDATA "tebunko"'; Bat = ""; Rules = @("環境変数", "禁止の語") }
        @{ Case = '$Env:LocalAppData（大文字小文字違い）'; File = "x.ps1"; Text = '$d = $Env:LocalAppData'; Bat = ""; Rules = @("環境変数", "禁止の語") }
        @{ Case = '${env:TEMP}'; File = "x.ps1"; Text = '$d = "${env:TEMP}\a"'; Bat = ""; Rules = @("環境変数", "禁止の語") }
        @{ Case = 'env:TEMP'; File = "x.ps1"; Text = '$t = $env:TEMP'; Bat = ""; Rules = @("環境変数", "禁止の語") }
        @{ Case = '環境変数 env:USERPROFILE'; File = "x.ps1"; Text = '$t = $env:USERPROFILE'; Bat = ""; Rules = @("環境変数") }
        @{ Case = 'TEBUNKO_DEFAULT_WORKSPACE を別のファイルで読む'; File = "x.ps1"; Text = '$d = $env:TEBUNKO_DEFAULT_WORKSPACE'; Bat = ""; Rules = @("環境変数") }
        @{ Case = '禁止の語だけ: パスの AppData'; File = "x.ps1"; Text = '$d = "$base\AppData\Local\tebunko"'; Bat = ""; Rules = @("禁止の語") }
        @{ Case = '禁止の語だけ: コードの中の %TEMP%'; File = "x.ps1"; Text = 'cmd /c "echo %TEMP%"'; Bat = ""; Rules = @("禁止の語") }
        @{ Case = 'LocalApplicationData'; File = "x.ps1"; Text = '$d = [System.Environment]::GetFolderPath("LocalApplicationData")'; Bat = ""; Rules = @("GetFolderPath") }
        @{ Case = 'GetFolderPath を別の所で使う'; File = "x.ps1"; Text = '$x = [System.Environment]::GetFolderPath("UserProfile")'; Bat = ""; Rules = @("GetFolderPath") }
        @{ Case = 'GetFolderPath("ApplicationData")'; File = "settings.ps1"; Text = '[string]$profileDir = [System.Environment]::GetFolderPath("ApplicationData")'; Bat = ""; Rules = @("GetFolderPath") }
        @{ Case = 'ExpandEnvironmentVariables("%LOCALAPPDATA%\tebunko")'; File = "settings.ps1"; Text = '$x = [System.Environment]::ExpandEnvironmentVariables("%LOCALAPPDATA%\tebunko")'; Bat = ""; Rules = @("ExpandEnvironmentVariables", "禁止の語") }
        @{ Case = 'ExpandEnvironmentVariables を別の所で使う'; File = "x.ps1"; Text = '$x = [System.Environment]::ExpandEnvironmentVariables($y)'; Bat = ""; Rules = @("ExpandEnvironmentVariables") }
        @{ Case = 'GetEnvironmentVariable'; File = "x.ps1"; Text = '$x = [System.Environment]::GetEnvironmentVariable("TEMP")'; Bat = ""; Rules = @("GetEnvironmentVariable") }
        @{ Case = 'bat の %TEMP%'; File = ""; Text = ""; Bat = 'set "OUT=%TEMP%\a.txt"'; Rules = @("bat の変数", "禁止の語") }
        @{ Case = 'bat の %LOCALAPPDATA%'; File = ""; Text = ""; Bat = 'set "OUT=%LOCALAPPDATA%\a.txt"'; Rules = @("bat の変数", "禁止の語") }
        @{ Case = 'bat の %USERPROFILE%'; File = ""; Text = ""; Bat = 'set "OUT=%USERPROFILE%\a.txt"'; Rules = @("bat の変数") }
        @{ Case = 'bat の $env:TEMP'; File = ""; Text = ""; Bat = 'set "PSCMD=%PSCMD%$p = $env:TEMP"'; Rules = @("bat の環境変数", "禁止の語") }
        @{ Case = 'bat の GetTempPath'; File = ""; Text = ""; Bat = 'set "PSCMD=%PSCMD%$p = [System.IO.Path]::GetTempPath()"'; Rules = @("bat の API") }
        @{ Case = 'bat の GetFolderPath'; File = ""; Text = ""; Bat = 'set "PSCMD=%PSCMD%$p = [Environment]::GetFolderPath(''LocalApplicationData'')"'; Rules = @("bat の API") }
        @{ Case = 'bat の New-TemporaryFile'; File = ""; Text = ""; Bat = 'set "PSCMD=%PSCMD%$p = New-TemporaryFile"'; Rules = @("bat の API") }
        @{ Case = 'bat の GetEnvironmentVariable'; File = ""; Text = ""; Bat = 'set "PSCMD=%PSCMD%$p = [Environment]::GetEnvironmentVariable(''TEMP'')"'; Rules = @("bat の API") }
        @{ Case = 'bat の ExpandEnvironmentVariables'; File = ""; Text = ""; Bat = 'set "PSCMD=%PSCMD%$p = [Environment]::ExpandEnvironmentVariables(''x'')"'; Rules = @("bat の API") }
    ) {
        $lines = @()
        if ($Text -ne "") {
            $lines = @([pscustomobject]@{ File = $File; Line = 1; Text = $Text })
        }
        $found = @(getWritePlaceViolations $lines $Bat | ForEach-Object { ($_ -split ':')[0] } | Sort-Object -Unique)
        ($found -join ",") | Should -Be ((@($Rules) | Sort-Object) -join ",")
    }

    It "書き込み先の検査は、許した ExpandEnvironmentVariables の行が 2 回あると落ちる" {
        $line = '        $path = [System.Environment]::ExpandEnvironmentVariables($path).Trim()'
        $lines = @(
            [pscustomobject]@{ File = "folder.ps1"; Line = 1; Text = $line }
            [pscustomobject]@{ File = "folder.ps1"; Line = 2; Text = $line }
        )
        $found = @(getWritePlaceViolations $lines "" | ForEach-Object { ($_ -split ':')[0] } | Sort-Object -Unique)
        ($found -join ",") | Should -Be "ExpandEnvironmentVariables"
    }

    It "書き込み先の検査は、許すものだけなら通る" {
        $lines = @(
            [pscustomobject]@{ File = "settings.ps1"; Line = 1; Text = '        [string]$profileDir = [System.Environment]::GetFolderPath("UserProfile")' }
            [pscustomobject]@{ File = "folder.ps1"; Line = 2; Text = '        $path = [System.Environment]::ExpandEnvironmentVariables($path).Trim()' }
            [pscustomobject]@{ File = "settings.ps1"; Line = 3; Text = '    $folder = [System.Environment]::ExpandEnvironmentVariables($folder)' }
            [pscustomobject]@{ File = "shell.ps1"; Line = 4; Text = 'Start-Process -FilePath "$env:SystemRoot\System32\notepad.exe"' }
            [pscustomobject]@{ File = "x.ps1"; Line = 5; Text = '$x = $env:TEBUNKO_GUI_LEFTOVER_FILE' }
            [pscustomobject]@{ File = "settings.ps1"; Line = 6; Text = '    $override = $env:TEBUNKO_DEFAULT_WORKSPACE' }
        )
        @(getWritePlaceViolations $lines 'set "PS1=%SystemRoot%\System32\a.exe"
set "PSCMD=$root=$env:TEBUNKO_ROOT;x"').Count | Should -Be 0
    }

    It "書き込み先の検査は、TEBUNKO_DEFAULT_WORKSPACE を settings.ps1 が 2 回読むと落ちる" {
        $lines = @(
            [pscustomobject]@{ File = "settings.ps1"; Line = 1; Text = '$a = $env:TEBUNKO_DEFAULT_WORKSPACE' }
            [pscustomobject]@{ File = "settings.ps1"; Line = 2; Text = '$b = $env:TEBUNKO_DEFAULT_WORKSPACE' }
        )
        $found = @(getWritePlaceViolations $lines "" | ForEach-Object { ($_ -split ':')[0] } | Sort-Object -Unique)
        ($found -join ",") | Should -Be "環境変数"
    }

    It "ドライブ直下・システムフォルダを直接指す書き込み先が無い" {
        (findPattern $code '"[A-Za-z]:\\(Windows|Program Files|Users)') | Should -Be ""
        (findPattern $code 'GetFolderPath\("?(System|Windows|ProgramFiles|Startup)') | Should -Be ""
    }

    It "%TEMP% を指す書き方は決めた所だけ（取り込みの作業フォルダはワークスペースの tmp\\の下を使う）" {
        # %TEMP% を直接指すのは、前の版の片付けだけに使う場所（${legacyTmpParent}。paths.ps1）だけ
        $tempRefs = @($code | Where-Object { $_.Text -match 'GetTempPath|env:TEMP\b|env:TMP\b|New-TemporaryFile|GetTempFileName' })
        $tempFiles = @($tempRefs | ForEach-Object { $_.File } | Sort-Object -Unique)
        ($tempFiles -join ", ") | Should -Be "paths.ps1"
        (@($tempRefs | Where-Object { $_.File -eq "paths.ps1" }).Count) | Should -Be 1
    }

    It "異常終了で残った作業フォルダを次回起動時に回収する" {
        # %TEMP%\tebunko\<PID>（前の版が残した作業フォルダ）に原本のコピーが残り続けないこと（docs/safety/disclosure.md「原本の一時コピーと、その回収」）
        (findPattern $code 'function removeStaleTmpDirs') | Should -Not -Be ""
        # インデックス作成の始め（invokeIndexer の本体）で呼ぶ
        (findPattern $code '^\s+removeStaleTmpDirs$') | Should -Not -Be ""
    }

    It "エクスポートは利用者が選んだ保存先と、その .tmp だけに書き込む" {
        # ［結果をファイルに出力］（利用者が指定した出力先）と同じ扱い
        $archive = @($code | Where-Object { $_.File -eq "index_archive.ps1" })
        (findPattern $archive '\$tmpPath\s*=\s*"\$\{destPath\}\.tmp"') | Should -Not -Be ""
        (findPattern $archive '\[System\.IO\.Compression\.ZipFile\]::Open\(\$tmpPath') | Should -Not -Be ""
        (findPattern $archive '\[System\.IO\.File\]::Move\(\(toLongPath \$tmpPath\), \(toLongPath \$destPath\)\)') | Should -Not -Be ""
    }
}

Describe "サードパーティの静的解析（docs/safety/scans.md「静的解析: PSScriptAnalyzer（Microsoft）」）" -Tag Meta {
    # PSScriptAnalyzer（Microsoft 提供）で検査する。未導入の環境では飛ばす:
    #   Install-Module PSScriptAnalyzer -Scope CurrentUser
    # -Skip は探索のときに決まるため、導入の有無は Describe の本体で調べる
    $hasAnalyzer = (@(Get-Module -ListAvailable PSScriptAnalyzer).Count -gt 0)

    BeforeAll {
        if (@(Get-Module -ListAvailable PSScriptAnalyzer).Count -gt 0) {
            # CI は PSSA_VERSION で版を固定している（.github\workflows\test.yml）。無ければ入っている版
            if ($env:PSSA_VERSION) {
                Import-Module PSScriptAnalyzer -RequiredVersion $env:PSSA_VERSION -ErrorAction SilentlyContinue
            } else {
                Import-Module PSScriptAnalyzer -ErrorAction SilentlyContinue
            }
        }
        $securitySettings = "$PSScriptRoot\PSScriptAnalyzer.security.psd1"

        # 継承元の型が別ファイルにある場合の TypeNotFound は除く（読み込む順で解決する。
        # tests\meta\structure.Tests.ps1 の「スクリプトの構文」と同じ扱い）
        function formatFindings {
            param ($found)
            return (@($found | Where-Object { $_.RuleName -ne "TypeNotFound" } | ForEach-Object { "$($_.RuleName) $($_.ScriptName):$($_.Line)" }) -join ", ")
        }
    }

    It "安全性にかかわるルールの指摘が 0 件" -Skip:(-not $hasAnalyzer) {
        (formatFindings (Invoke-ScriptAnalyzer -Path $scriptsDir -Recurse -Settings $securitySettings)) | Should -Be ""
    }

    It "Error 重大度の指摘が 0 件（全ルール）" -Skip:(-not $hasAnalyzer) {
        (formatFindings (Invoke-ScriptAnalyzer -Path $scriptsDir -Recurse -Severity Error)) | Should -Be ""
    }

    It "制限言語モード（Constrained Language Mode）で使えない書き方が無い" -Skip:(-not $hasAnalyzer) {
        # AppLocker・WDAC で制限言語モードを強制している環境向け（docs/safety/scans.md「実行環境の制約との適合」）
        (formatFindings (Invoke-ScriptAnalyzer -Path $scriptsDir -Recurse -IncludeRule PSUseConstrainedLanguageMode)) | Should -Be ""
    }

    It "安全性のルール設定に、検査すべきルールが含まれている" {
        # 設定ファイルからルールを消して指摘 0 件にする、という抜け道を防ぐ
        $settings = Import-LocalizedData -BaseDirectory $PSScriptRoot -FileName "PSScriptAnalyzer.security.psd1"
        @($settings.IncludeRules).Count | Should -Be 14
        ($settings.IncludeRules -contains "PSAvoidUsingInvokeExpression") | Should -Be $true
        ($settings.IncludeRules -contains "PSAvoidUsingPlainTextForPassword") | Should -Be $true
        ($settings.IncludeRules -contains "PSAvoidUsingConvertToSecureStringWithPlainText") | Should -Be $true
    }
}

Describe "第三者が検証するための資料がそろっていること（docs/safety/scans.md「配布物の完全性（カタログ・ハッシュ一覧・来歴の署名）」・docs/safety/supply-chain.md「供給網（サプライチェーン）とライセンス」）" -Tag Meta {
    It "<name>" -TestCases @(
        @{ name = "安全性説明書がある"; file = "docs\safety\index.md" }
        @{ name = "脆弱性の連絡先（.github\SECURITY.md）がある"; file = ".github\SECURITY.md" }
        @{ name = "配布物の完全性を確かめる手順（tools\new_release_files.ps1）がある"; file = "tools\new_release_files.ps1" }
    ) {
        param ($name, $file)
        (Test-Path -LiteralPath "$rootDir\$file") | Should -Be $true
    }

    It "release.yml がカタログ・ハッシュ一覧・部品表の来歴に署名する" {
        $yml = [System.IO.File]::ReadAllText("$rootDir\.github\workflows\release.yml")
        $yml -match "(?s)attest-build-provenance@[^\r\n]+\r?\n\s+with:\r?\n\s+subject-path: \|\r?\n(\s+work/release/[^\r\n]+\r?\n)+" | Should -Be $true
        $step = $Matches[0]
        foreach ($f in "work/release/tebunko.cat", "work/release/SHA256SUMS.txt", "work/release/sbom.cdx.json") {
            $step.Contains($f) | Should -Be $true
        }
    }

    It "署名のステップが、SHA256SUMS.txt への追記より後ろにある" {
        $yml = [System.IO.File]::ReadAllText("$rootDir\.github\workflows\release.yml")
        $yml -match "(?s)Add-Content -LiteralPath ""work\\release\\SHA256SUMS\.txt"".*id: attest-release-files" | Should -Be $true
    }

    It "公開の資産とリリースの説明に release-files の bundle と --signer-workflow・--source-ref が入る" {
        $yml = [System.IO.File]::ReadAllText("$rootDir\.github\workflows\release.yml")
        $yml.Contains("release-files.sigstore.json") | Should -Be $true
        $yml.Contains("--signer-workflow") | Should -Be $true
        $yml.Contains("--source-ref refs/tags/") | Should -Be $true
        $yml -match 'gh release create[^\r\n]*\$filesBundle' | Should -Be $true
    }

    It "scans.md と supply-chain.md が確かめ方と、レビューが必須でないことを書いている" {
        [System.IO.File]::ReadAllText("$rootDir\docs\safety\scans.md").Contains("--signer-workflow") | Should -Be $true
        [System.IO.File]::ReadAllText("$rootDir\docs\safety\supply-chain.md").Contains("レビューは必須でない") | Should -Be $true
    }

    It "ライセンス（LICENSE）があり、MIT の条文と著作権表示を含む" {
        $licensePath = "$rootDir\LICENSE"
        (Test-Path -LiteralPath $licensePath) | Should -Be $true
        $license = [System.IO.File]::ReadAllText($licensePath)
        # 表題・著作権表示・許諾条項・無保証条項がそろっていること（MIT の全文）
        ($license -like "MIT License*") | Should -Be $true
        ($license -match "Copyright \(c\) \d{4} \S+") | Should -Be $true
        ($license -like "*Permission is hereby granted, free of charge*") | Should -Be $true
        ($license -like "*WITHOUT WARRANTY OF ANY KIND*") | Should -Be $true
        # 実名を含めない（AGENTS.md「個人情報を書かない」）。著作権者はアカウント名で表記する
        ($license -like "*hsgwa*") | Should -Be $true
    }

    It "部品表の雛形（sbom.cdx.json）があり、本体の説明・ライセンス・前提ソフトウェアを持ち、部品は持たない" {
        $sbomPath = "$rootDir\sbom.cdx.json"
        (Test-Path -LiteralPath $sbomPath) | Should -Be $true
        $sbom = [System.IO.File]::ReadAllText($sbomPath) | ConvertFrom-Json
        $sbom.bomFormat | Should -Be "CycloneDX"
        $sbom.specVersion | Should -Be "1.6"
        # 本ツール自身のライセンスは SPDX の識別子で記載する（LICENSE と一致させる）
        $sbom.metadata.component.licenses[0].license.id | Should -Be "MIT"
        # ファイルごとの一覧とハッシュは、配布物を作るときに tools\new_sbom.ps1 が zip の中身から作る。雛形には書かない
        $sbom.PSObject.Properties.Name -contains "components" | Should -Be $false
        $sbom.PSObject.Properties.Name -contains "dependencies" | Should -Be $false
        # 前提ソフトウェア（同梱しないもの）は metadata.properties に記載する
        @($sbom.metadata.properties | Where-Object { $_.name -eq "tebunko:prerequisite" }).Count -gt 0 | Should -Be $true
    }
}

Describe "検索結果から開くとき、シェルで開く処理が決まった所にだけあること（docs/safety/checks.md「外部プロセスの起動」）" -Tag Meta {
    BeforeAll {
        $rootDir = (Resolve-Path "$PSScriptRoot\..\..").Path

        function getShellOpenUses {
            # コード（文字列）の中で、プロセス・シェルで開く API を書いている所を "関数名|API" の一覧で返す。
            # API: Invoke-Item（ii）・Start-Process（start・saps）・ProcessStartInfo・[Diagnostics.Process]::Start・UseShellExecute。
            # 関数の外（ファイルの直下）は "(外)" とする。別名・型名の書き方違いも見る
            param (
                [string]$code
            )

            $tokens = $null
            $errors = $null
            $ast = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref]$tokens, [ref]$errors)
            $commandNames = @{ "invoke-item" = "Invoke-Item"; "ii" = "Invoke-Item"; "start-process" = "Start-Process"; "start" = "Start-Process"; "saps" = "Start-Process" }
            $uses = New-Object System.Collections.Generic.List[string]
            $nodes = $ast.FindAll({ param ($n) $true }, $true)
            foreach ($node in $nodes) {
                $api = $null
                if ($node -is [System.Management.Automation.Language.CommandAst]) {
                    $first = $node.CommandElements[0]
                    if ($first -is [System.Management.Automation.Language.StringConstantExpressionAst]) {
                        $api = $commandNames[$first.Value.ToLowerInvariant()]
                    }
                } elseif ($node -is [System.Management.Automation.Language.TypeExpressionAst]) {
                    if ($node.TypeName.FullName -match '(^|\.)ProcessStartInfo$') { $api = "ProcessStartInfo" }
                } elseif ($node -is [System.Management.Automation.Language.StringConstantExpressionAst]) {
                    # New-Object System.Diagnostics.ProcessStartInfo(...) の型名
                    if ($node.Value -match '(^|\.)ProcessStartInfo$') { $api = "ProcessStartInfo" }
                } elseif ($node -is [System.Management.Automation.Language.InvokeMemberExpressionAst]) {
                    if ($node.Static -and $node.Member.Value -eq "Start" -and $node.Expression.ToString() -match 'Process\]?$') { $api = "Process::Start" }
                } elseif ($node -is [System.Management.Automation.Language.MemberExpressionAst]) {
                    if ($node.Member -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $node.Member.Value -eq "UseShellExecute") { $api = "UseShellExecute" }
                }
                if (-not $api) { continue }
                $owner = $node.Parent
                while ($owner -and $owner -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $owner = $owner.Parent }
                $name = if ($owner) { $owner.Name } else { "(外)" }
                $uses.Add("${name}|${api}")
            }
            return , @($uses | Sort-Object)
        }

        function getFunctionText {
            param ([string]$name)
            foreach ($file in (Get-ChildItem -LiteralPath "$rootDir\scripts" -Recurse -Filter *.ps1)) {
                $tokens = $null; $errors = $null
                $ast = [System.Management.Automation.Language.Parser]::ParseFile($file.FullName, [ref]$tokens, [ref]$errors)
                $found = $ast.Find({ param ($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq $name }, $true)
                if ($found) { return $found.Extent.Text }
            }
            return ""
        }

        # 関数 × API の表（docs/safety/checks.md「外部プロセスの起動」）。足すときは、表と守り（下の It）を同じ PR で直す
        $allowedUses = @(
            "applyFailedFileState|Start-Process",
            "applyIndexLocationState|Start-Process",
            "applyIndexSourceFolderState|Start-Process",
            "openAboutLink|Start-Process",
            "openWithEditor|Start-Process",
            "openExportedFile|Invoke-Item",
            "openWithShell|Invoke-Item", "openWithShell|Process::Start", "openWithShell|ProcessStartInfo", "openWithShell|UseShellExecute",
            "showErrorDialog|Start-Process",
            "showInExplorer|Start-Process"
        ) | Sort-Object
    }

    It "見本: 別名・型名の書き方違い・関数の外の書き方も見つける" {
        $sample = @'
function evil1 { ii $x; saps "a"; start "b" }
function evil2 { $i = New-Object System.Diagnostics.ProcessStartInfo($p); $i.UseShellExecute = $true; [System.Diagnostics.Process]::Start($i) }
function evil3 { $i = [System.Diagnostics.ProcessStartInfo]::new($p) }
function fine { Get-Item $x }
Invoke-Item $y
'@
        $uses = getShellOpenUses $sample
        ($uses -join ",") | Should -Be ((@(
            "(外)|Invoke-Item", "evil1|Invoke-Item", "evil1|Start-Process", "evil1|Start-Process",
            "evil2|Process::Start", "evil2|ProcessStartInfo", "evil2|UseShellExecute", "evil3|ProcessStartInfo"
        ) | Sort-Object) -join ",")
    }

    It "scripts の中でシェルで開く API を書いているのは、表に載せた関数・API だけである" {
        $all = New-Object System.Collections.Generic.List[string]
        foreach ($file in (Get-ChildItem -LiteralPath "$rootDir\scripts" -Recurse -Filter *.ps1)) {
            $code = [System.IO.File]::ReadAllText($file.FullName)
            foreach ($use in (getShellOpenUses $code)) { $all.Add("$use") }
        }
        ($all | Sort-Object) -join "`n" | Should -Be ($allowedUses -join "`n")
    }

    It "openWithShell は、開く前に testSourceBookName で名前を確かめる" {
        # コメントや文字列に出てくる名前に惑わされないよう、構文木で「呼び出し」の位置を比べる
        $tree = [System.Management.Automation.Language.Parser]::ParseInput((getFunctionText "openWithShell"), [ref]$null, [ref]$null)
        $gate = @($tree.FindAll({ param ($n) $n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -eq "testSourceBookName" }, $true))
        $gate.Count | Should -BeGreaterThan 0
        $apis = @($tree.FindAll({ param ($n)
            ($n -is [System.Management.Automation.Language.CommandAst] -and $n.GetCommandName() -in @("New-Object", "Invoke-Item", "Start-Process")) -or
            ($n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Extent.Text -match 'Process\]::Start')
        }, $true))
        $apis.Count | Should -BeGreaterThan 0
        # 確かめは、どの API よりも前にある
        foreach ($api in $apis) {
            $gate[0].Extent.StartOffset | Should -BeLessThan $api.Extent.StartOffset
        }
    }

    It "openSource は、元のファイルを探す前に testSourceBookName で名前を確かめる" {
        $text = getFunctionText "openSource"
        $text.IndexOf("testSourceBookName") | Should -BeGreaterThan -1
        $text.IndexOf("testSourceBookName") | Should -BeLessThan $text.IndexOf("findSourceFile")
    }

    It "フォルダを開く所は、フォルダとして確かめてから explorer.exe に渡す" {
        # ファイルをフォルダとして渡すと、そのファイルが既定のアプリで実行される
        (getFunctionText "applyIndexSourceFolderState") | Should -Match 'getIndexSourceFolderKind'
        (getFunctionText "applyIndexLocationState") | Should -Match 'getIndexSourceFolderKind'
        (getFunctionText "getIndexSourceFolderKind") | Should -Match 'IsDirectory'
        (getFunctionText "applyFailedFileState") | Should -Match 'dirState\.IsDirectory'
    }

    It "openWithEditor は、getTextEditorChoice が選んだエディタ（既定は固定の notepad.exe。設定の値は testTextEditorPath を通り、ファイルがあるものだけ）を起動する" {
        $editor = getFunctionText "openWithEditor"
        $editor | Should -Match 'System32\\notepad\.exe'
        $editor | Should -Match 'getTextEditorChoice'
        $editor | Should -Match 'testTextEditorPath'
        $editor | Should -Match 'Test-Path -LiteralPath \$configured -PathType Leaf'
        # 選ぶ処理は、形を確かめた値だけを使い、通らなければメモ帳に戻す（既定のアプリには戻さない）
        $choice = getFunctionText "getTextEditorChoice"
        $choice | Should -Match 'testTextEditorPath'
        $choice | Should -Not -Match 'Invoke-Item|openWithShell'
        # 別の名前にコピーしたスクリプトを動かすプログラムは、版の情報の元の名前で拒む（読んでから起動する）
        $editor | Should -Match 'getTextEditorVersionNames'
        $choice | Should -Match 'testTextEditorDeniedByVersion'
    }
}
