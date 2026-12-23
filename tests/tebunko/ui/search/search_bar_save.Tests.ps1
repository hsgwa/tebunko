# 検索条件・種類のチップの保存（tebunko\ui\search\search_bar.ps1 の saveSearchOption・saveFileKinds）のテスト。
# 関数だけをファイルから取り出す（ファイルは画面を作る処理を含むため、そのままは読み込まない）。
BeforeAll {
    . "$PSScriptRoot\..\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\search\search_bar_view.ps1"
    . "${scriptsDir}\tebunko\ui\shell\setting_saver.ps1"

    $tokens = $null
    $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile("${scriptsDir}\tebunko\ui\search\search_bar.ps1", [ref]$tokens, [ref]$errors)
    foreach ($name in "saveSearchOption", "saveFileKinds") {
        $definition = $ast.Find({ param ($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq $name }, $true)
        . ([scriptblock]::Create($definition.Extent.Text))
    }

    function startJob {
        # 裏の列には出さず、依頼を取っておく（テストが runJobs で流して、終わったことにする）
        param ([scriptblock]$scriptBlock, [object[]]$arguments, [scriptblock]$onDone, [string]$queue = "default")
        $script:jobs.Add(@{ ScriptBlock = $scriptBlock; Arguments = $arguments; OnDone = $onDone })
    }
    function runJobs {
        foreach ($job in $script:jobs.ToArray()) {
            $jobArguments = $job.Arguments
            $errorText = ""
            try { & $job.ScriptBlock @jobArguments } catch { $errorText = $_.Exception.Message }
            & $job.OnDone @() $errorText
        }
        $script:jobs.Clear()
    }
    function setStatus { param ([string]$text) $script:statuses.Add($text) }
    function newOption {
        param ([hashtable]$changes)
        $option = @{
            UseRegex = $false; CaseSensitive = $false; FileKinds = @("excel")
            IncludeShapes = $true; IncludeComments = $true; IncludeFileNames = $false; IncludeFolderNames = $false
        }
        foreach ($key in $changes.Keys) { $option[$key] = $changes[$key] }
        return $option
    }
}

Describe "検索条件と種類のチップの保存" -Tag Io {
    BeforeEach {
        $settingsFile = "$TestDrive\$([guid]::NewGuid().ToString('N')).config"
        $script:jobs = New-Object System.Collections.Generic.List[object]
        $script:statuses = New-Object System.Collections.Generic.List[string]
        initSettingSaverState
    }

    It "頼んだだけでは書かず、裏の仕事が書く" {
        saveSearchOption (newOption @{ UseRegex = $true })
        saveFileKinds @("word")
        Test-Path -LiteralPath $settingsFile | Should -Be $false

        runJobs

        (readSearchOption $settingsFile).UseRegex | Should -Be $true
        (@(readFileKinds $settingsFile) -join ",") | Should -Be "word"
        $script:statuses.Count | Should -Be 0
    }

    It "書く前に別の項目を変えても、前に変えた項目が残る" {
        saveSearchOption (newOption @{ UseRegex = $true })
        saveSearchOption (newOption @{ UseRegex = $true; IncludeFolderNames = $true })

        runJobs

        $option = readSearchOption $settingsFile
        $option.UseRegex | Should -Be $true
        $option.IncludeFolderNames | Should -Be $true
    }

    It "種類をすべて外しても、まだ書いていない前の選択を保存する" {
        saveFileKinds @("word", "pdf")
        saveFileKinds @("pdf")
        saveFileKinds @()

        runJobs

        (@(readFileKinds $settingsFile) -join ",") | Should -Be "pdf"
    }

    It "保存できなければ、ステータスに知らせる" {
        Mock writeSearchOption { throw "書けない" }
        saveSearchOption (newOption @{})

        runJobs

        ($script:statuses -join "|") | Should -Be (getSearchOptionSaveFailedText)
    }
}
