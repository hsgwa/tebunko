# gram 索引（gram_index.ps1・gram_index_store.ps1）を作る時機と、作る側どうしの排他（状態層）。
# 索引を書くのは 2 か所: インデックス作成の回の終わり（インデクサの司令）と、画面の裏の仕事（gram 索引を作る裏の仕事。
# 画面を開いたとき・zip で取り込んだ直後・検索で目録が無いと分かったとき）。同じ索引を 2 か所で同時に書かないよう、
# 書く間は gram 索引の鍵（ミューテックス "gram" とワークスペースの鍵のファイル gram.lock）を持つ。
# 鍵はインデックス作成の鍵（enterIndexerLock）とは別にする（裏の仕事が持っている間に、インデックス作成が断られないため）。
# 索引は本文インデックスだけから作るので、元のフォルダに届かないインデックス（取り込んだもの・検索だけのもの）でも作れる。
# 書いている間も、検索は前の目録のまま読める（区画も目録も、一時ファイルに書き終えてから置き換える）。

# 画面の裏の仕事が 2-gram を数えるスレッドの数。画面と同じプロセスで動くので、インデックス作成の回の終わり（最大 4）より減らし、
# 自分のスレッドだけで数える（プールを作らない）。画面・検索と CPU を取り合って、画面が止まらないため
${gramBuildWorkers} = 1

# 検索の司令が、読めた gram 索引の目録のフォルダを覚えておく入れ物（testGramTocMissing。スレッドごとに lib.ps1 を読み込むので、司令のスレッドだけが使う）
${gramTocKnown} = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)

function enterGramLock {
    # gram 索引の鍵を取る: @{ Mutex; Stream; Acquired }。取れなければ Acquired は $false（どちらも持たない）。
    # 取り方はインデックス作成の鍵（enterIndexerLock）と同じ: ミューテックス（同じセッションの重なり）を先に取り、
    # 次にワークスペースの鍵のファイル（別のセッション・PC・パスの書き方の重なり）を開く。待たずに返す。放すのは closeAppLock
    #   attempts: 鍵のファイルを開く回数
    param (
        [string]$dir = $workspace.Dir,
        [int]$attempts = 1
    )

    $mutex = newAppMutex "gram" $dir ${appId}
    if (!$mutex.Acquired) {
        $mutex.Mutex.Dispose()
        return @{ Mutex = $null; Stream = $null; Acquired = $false }
    }
    $stream = $null
    try {
        $stream = openLockFile ([Workspace]::new($dir).GramLockFile) $attempts
    } catch {
        $mutex.Mutex.ReleaseMutex()
        $mutex.Mutex.Dispose()
        throw
    }
    if ($null -eq $stream) {
        $mutex.Mutex.ReleaseMutex()
        $mutex.Mutex.Dispose()
        return @{ Mutex = $null; Stream = $null; Acquired = $false }
    }
    return @{ Mutex = $mutex.Mutex; Stream = $stream; Acquired = $true }
}

function waitGramLock {
    # gram 索引の鍵が空くまで待って取る（enterGramLock を間を置いて繰り返す）。取れたら鍵（closeAppLock で放す）を返す。
    # shouldStop が $true を返したとき・timeoutMilliseconds（0 以下は待ち続ける）を過ぎたときは $null
    param (
        [string]$dir,
        [scriptblock]$shouldStop = $null,
        [int]$timeoutMilliseconds = 0,
        [int]$pollMilliseconds = 500
    )

    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    while ($true) {
        $lock = enterGramLock $dir 1
        if ($lock.Acquired) {
            return $lock
        }
        if (($shouldStop -and (& $shouldStop)) -or ($timeoutMilliseconds -gt 0 -and $watch.ElapsedMilliseconds -ge $timeoutMilliseconds)) {
            return $null
        }
        Start-Sleep -Milliseconds $pollMilliseconds
    }
}

function updateGramIndexesUnderLock {
    # インデックス作成の回の終わりに、gram 索引の鍵が空くのを（中止を見ながら）待ってから、索引を本文インデックスに合わせる（updateGramIndexes）。
    # 画面の裏の仕事が書いている間は、それが止まるか終わるまで待つ。中止されたら、何も書かずに Stopped を返す
    param (
        [string]$dir,
        [scriptblock]$shouldStop = $null,
        [int]$pollMilliseconds = 500
    )

    $lock = waitGramLock $dir $shouldStop 0 $pollMilliseconds
    if ($null -eq $lock) {
        return @{ Added = 0; Files = 0; Failed = @(); Stopped = $true }
    }
    try {
        $ws = [Workspace]::new($dir)
        return (updateGramIndexes $ws.IndexDir $ws.GramDir $shouldStop)
    } finally {
        closeAppLock $lock
    }
}

function invokeGramBuild {
    # 画面の裏の仕事（gram 索引を作る裏の仕事）の本体。ワークスペース dir の gram 索引を、本文インデックスの今の状態に合わせる。
    # 鍵を待たない: ほかが書いている（インデックス作成の回の終わり・ほかの画面）なら、その書き手に任せて何もしない。
    # signal.Stop が立ったら、切りのよい所（ファイルのまとまりごと・インデックスごと）で目録を書かずに止める（書いた区画は次の回に消える）。
    # missingOnly なら、目録が無い・読めない（前の版の形を含む）インデックスだけを作る（updateGramIndexes の missingOnly）。
    # @{ Built（合わせたか）; Locked（ほかが書いていた）; Stopped; Added; Files; Failed（@{ Name; Reason } の配列） } を返す
    param (
        [string]$dir,
        $signal,
        [bool]$missingOnly = $false,
        [int]$workers = ${gramBuildWorkers}
    )

    $result = @{ Built = $false; Locked = $false; Stopped = $false; Added = 0; Files = 0; Failed = @() }
    $ws = [Workspace]::new($dir)
    # インデックスがまだ無いワークスペース（作ったばかり）では、鍵のファイルも作らない
    if (![System.IO.Directory]::Exists((toLongPath $ws.IndexDir))) {
        return $result
    }
    $lock = enterGramLock $dir 1
    if (!$lock.Acquired) {
        $result.Locked = $true
        return $result
    }
    try {
        $shouldStop = { [bool]$signal.Stop }.GetNewClosure()
        $summary = updateGramIndexes $ws.IndexDir $ws.GramDir $shouldStop $workers $missingOnly
        $result.Built = $true
        $result.Stopped = [bool]$signal.Stop
        $result.Added = $summary.Added
        $result.Files = $summary.Files
        $result.Failed = @($summary.Failed)
    } finally {
        closeAppLock $lock
    }
    return $result
}

function testGramTocMissing {
    # 照合する本文インデックスのファイル（files。getContentIndexFiles の ContentIndexFiles の形 @{ Root; RelPath }）のうち、
    # ワークスペースのインデックス（indexRoot の直下）で、gram 索引の目録が無い・読めない（前の版の形を含む）ものが 1 つでもあるか。
    # 検索の司令が列挙の後に呼び、$true なら画面が裏で索引を作る。
    # 読めた目録のフォルダは known に覚え、次の検索からは読まない（インデックスが多いと、検索のたびに目録を全部開くことになるため。
    # 覚えた後に目録が無くなったインデックス（消した・名前を変えた）は、別の名前になるか一覧から消えるので、覚えたままでも見落とさない）
    param (
        [object[]]$files,
        [string]$indexRoot,
        [string]$gramRoot,
        $known = ${gramTocKnown}
    )

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in $files) {
        $name = getGramIndexNameOfFile $item $indexRoot
        if ($name -eq "" -or !$seen.Add($name)) {
            continue
        }
        $dir = "$($gramRoot.TrimEnd('\'))\$name"
        if ($known.Contains($dir)) {
            continue
        }
        if ($null -eq (readGramToc $dir)) {
            return $true
        }
        [void]$known.Add($dir)
    }
    return $false
}
