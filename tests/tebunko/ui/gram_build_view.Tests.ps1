# gram 索引を作る裏の仕事を、いつ始めるかの判断（tebunko\ui\gram_build_view.ps1）のテスト
BeforeAll {
    . "$PSScriptRoot\..\..\helpers\load.ps1"
    . "${scriptsDir}\tebunko\ui\gram_build_view.ps1"
}

Describe "getGramBuildAction" -Tag Unit {
    It "<label>" -TestCases @(
        @{ label = "開いた: 動いていなければ始める"; reason = "open"; network = $false; indexing = $false; moving = $false; running = $false; since = $null; expected = "start" }
        @{ label = "取り込んだ: 動いていなければ始める（直前に終えていても）"; reason = "import"; network = $false; indexing = $false; moving = $false; running = $false; since = 1; expected = "start" }
        @{ label = "開いた: 動いていれば、終わった後にもう 1 回"; reason = "open"; network = $false; indexing = $false; moving = $false; running = $true; since = $null; expected = "queue" }
        @{ label = "取り込んだ: 動いていれば、終わった後にもう 1 回"; reason = "import"; network = $false; indexing = $false; moving = $false; running = $true; since = $null; expected = "queue" }
        @{ label = "インデックス作成が途中で終わった: 終えた直後でも始める"; reason = "indexing"; network = $false; indexing = $false; moving = $false; running = $false; since = 1; expected = "start" }
        @{ label = "ネットワークのワークスペースでは作らない"; reason = "import"; network = $true; indexing = $false; moving = $false; running = $false; since = $null; expected = "skip" }
        @{ label = "インデックス作成中は作らない（回の終わりにインデクサが作る）"; reason = "open"; network = $false; indexing = $true; moving = $false; running = $false; since = $null; expected = "skip" }
        @{ label = "ワークスペースを移している間は作らない"; reason = "open"; network = $false; indexing = $false; moving = $true; running = $false; since = $null; expected = "skip" }
        @{ label = "検索で分かった: まだ作っていなければ始める"; reason = "stale"; network = $false; indexing = $false; moving = $false; running = $false; since = $null; expected = "start" }
        @{ label = "検索で分かった: 間を空けた後なら始める"; reason = "stale"; network = $false; indexing = $false; moving = $false; running = $false; since = 60; expected = "start" }
        @{ label = "検索で分かった: 終えた直後は作り直さない（作れないインデックスで繰り返さない）"; reason = "stale"; network = $false; indexing = $false; moving = $false; running = $false; since = 59.9; expected = "skip" }
        @{ label = "検索で分かった: 動いている仕事に任せる"; reason = "stale"; network = $false; indexing = $false; moving = $false; running = $true; since = $null; expected = "skip" }
        @{ label = "検索で分かった: インデックス作成中は作らない"; reason = "stale"; network = $false; indexing = $true; moving = $false; running = $false; since = $null; expected = "skip" }
    ) {
        getGramBuildAction $reason $network $indexing $moving $running $since | Should -Be $expected
    }
}

Describe "testGramBuildMissingOnly・selectGramBuildPending" -Tag Unit {
    It "目録が無いインデックスだけを作るのは、開いた・検索で分かったとき（<reason> → <expected>）" -TestCases @(
        @{ reason = "open"; expected = $true }
        @{ reason = "stale"; expected = $true }
        @{ reason = "import"; expected = $false }
        @{ reason = "indexing"; expected = $false }
    ) {
        testGramBuildMissingOnly $reason | Should -Be $expected
    }

    It "続けて頼まれたら、全部を合わせる時機を優先する（<pending> と <reason> → <expected>）" -TestCases @(
        @{ pending = $null; reason = "open"; expected = "open" }
        @{ pending = $null; reason = "import"; expected = "import" }
        @{ pending = "open"; reason = "import"; expected = "import" }
        @{ pending = "import"; reason = "open"; expected = "import" }
        @{ pending = "indexing"; reason = "import"; expected = "indexing" }
        @{ pending = "open"; reason = "open"; expected = "open" }
    ) {
        selectGramBuildPending $pending $reason | Should -Be $expected
    }
}

Describe "getGramBuildErrorLines" -Tag Unit {
    It "<label>" -TestCases @(
        @{ label = "例外の文面があれば、それだけを残す"; result = @{ Failed = @(@{ Name = "営業"; Reason = "x" }) }; errorText = "読めません"; expected = "gram 索引を作れませんでした（次の機会に作り直します）: 読めません" }
        @{ label = "作れなかったインデックスごとに 1 行"; result = @{ Failed = @(@{ Name = "営業"; Reason = "壊れています" }, @{ Name = "経理"; Reason = "読めません" }) }; errorText = ""; expected = "gram 索引を作れませんでした（営業。次の機会に作り直します）: 壊れています|gram 索引を作れませんでした（経理。次の機会に作り直します）: 読めません" }
        @{ label = "C# の部品で作れなかったインデックスごとに 1 行"; result = @{ Failed = @(); NativeFailed = @(@{ Name = "営業"; Reason = "x" }) }; errorText = ""; expected = "高速化モジュールで gram 索引を作れなかったため、高速化モジュールを使わずに作りました（営業。高速化モジュールを入れ直すまで、このインデックスは作り直しません）: x" }
        @{ label = "作れたなら残さない"; result = @{ Failed = @() }; errorText = ""; expected = "" }
        @{ label = "結果が無い（受け取れなかった）なら残さない"; result = $null; errorText = ""; expected = "" }
    ) {
        $lines = getGramBuildErrorLines $result $errorText
        ($lines -join "|") | Should -Be $expected
    }
}
