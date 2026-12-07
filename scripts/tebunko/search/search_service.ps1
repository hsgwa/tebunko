# 検索の司令のスレッド（SearchService）。画面を開いている間 1 つだけ動かし、検索の要求（newSearchRequest）を順に実行する。
# lib.ps1 の読み込みと照合のプールの用意は、スレッドを始めたときに 1 回だけ行う（検索のたびに行わない）。
# 用意の終わりに、本文を読まない空の検索を 1 回通しておく（invokeSearchPrewarm。画面を開いてから利用者が語を打つ間に済ませる）。
# 設計は docs/design/structure/threads.md「スレッドの一覧」「寿命」。
#
# SearchService は画面のスレッドだけから呼ぶ（PowerShell 5.1 のクラスのメソッドは、定義したランスペースで動くため）。
# スレッドをまたいで使う要求は、Synchronized の hashtable（newSearchRequest）にする。

# 司令のスレッドで動かすスクリプト。要求の列が閉じられる（Close）まで、要求を 1 つずつ実行する。
# lib の部品（Prelude）は SearchService.Start が、この param ブロックのあとにつなぐ（joinWorkerScript）
${searchServiceScript} = {
    param ($requests, $cache, $workers, $traceInfo = $null, $prewarm = $null)
    # 読み込めなければスレッドを終える（画面は IsRunning・GetFailure で知り、次の要求で作り直す）
    $ErrorActionPreference = "Stop"
    initWorkspace
    $ErrorActionPreference = "Continue"
    # 前の検索の結果（最後まで検索し終えた要求の記録。語が長くなったとき、前のヒットだけを照合し直すのに使う）
    $narrowState = @{ Record = $null }
    $pool = if ($workers -gt 1) { newContentIndexWorkerPool $workers } else { $null }
    # 開いた gram 索引の区画の読んだ中身（ファイルのハンドルは持たない）。用意の空の検索と、本当の検索で使い回す
    $segmentCache = newGramSegmentCache
    # 処理の記録（shared/core/trace.ps1）を、画面と同じ指定・同じ起点で入れる。用意が済んだ時刻（空の検索の後）は画面のスレッドが読む（GetReadyTicks）
    if ($null -ne $traceInfo) {
        initTrace $traceInfo.Spec $traceInfo.OriginTicks
    }
    # 溢れを書いた（かもしれない）tmp の根。ワークスペースを切り替えると、要求の WorkDir が変わるため、起動時の $workspace とは限らない
    $overflowRoots = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    # 用意の空の検索で列挙した結果を、1 回目の検索で使い回す入れ物（newContentIndexListing。置き場が変わっていないと確かめられるときだけ使う）。
    # 1 回目の検索の後と、画面が SearchService.Cancel を呼んだとき（ワークスペースを移す・閉じる）に閉じる
    $listing = $null
    try {
        # 用意の空の検索。要求が来たとき・閉じるとき（SearchService.Cancel が Stop を立てる）は、切れ目で止めて要求を先にする。
        # try の中で行い、閉じるときに止められても（PowerShell.Stop）、下の finally で照合のプールを閉じる。
        # ネットワークの場所のワークスペースでは行わない（届かない共有で、用意が長く待たされないため。getWorkspaceJobQueue と同じ判定）
        if ($null -ne $prewarm) {
            # 探すのは、用意を頼んだワークスペース（無ければ読み込んだときのワークスペース）
            $prewarmOwn = if ($prewarm.Dir) { [Workspace]::new($prewarm.Dir) } else { $workspace }
            if (testAnyNetworkPath @($prewarmOwn.Dir)) {
                $prewarm.Skipped = "network"
            } elseif (!$prewarm.Stop) {
                $listing = newContentIndexListing $prewarmOwn.IndexDir
                # 画面が Release を立てた後なら、すぐ閉じる（立てる前なら、画面が Listing を閉じる）
                $prewarm.Listing = $listing
                if ($prewarm.Release) { closeContentIndexListing $listing }
                $prewarm.Completed = invokeSearchPrewarm $prewarmOwn $pool $segmentCache $prewarm $listing
            }
            $prewarm.Ready = $true
        }
        if ($null -ne $traceInfo) {
            $traceInfo.ReadyTicks = [DateTime]::UtcNow.Ticks
        }
        foreach ($request in $requests.GetConsumingEnumerable()) {
            if ($request.Kind -eq "Export") {
                # 結果の書き出し。溢れ（検索の続きの置き場所）には触らず、キャッシュも縮めない
                invokeSearchExport $request
                continue
            }
            $requestRoot = try { [Workspace]::new($request.WorkDir).TmpRoot } catch { $null }
            # 前の検索で使った別のワークスペースの溢れは、この検索の始めに消す（今の要求の根は invokeSearchRequest が消す）
            foreach ($root in @($overflowRoots)) {
                if (!(testSameName $root $requestRoot)) {
                    try { [void](removeSearchOverflow (getSearchOverflowPidDir $root) $root) } catch { }
                    [void]$overflowRoots.Remove($root)
                }
            }
            if ($requestRoot) { [void]$overflowRoots.Add($requestRoot) }
            invokeSearchRequest $request $pool $cache $narrowState $segmentCache $listing
            # 使い回すのは 1 回目の検索だけ。見張りは置き場のフォルダを開いたままにするので、すぐ閉じる
            closeContentIndexListing $listing
            $listing = $null
            # 絞った要求は何も読まないので、整理しない（直前の全体の検索で使った内容を追い出さないため）
            if ($cache -and !$request.Narrowed) {
                [void](trimTsvTextCache $cache)
            }
        }
    } finally {
        closeContentIndexListing $listing
        if ($pool) {
            $pool.Close()
        }
        # この画面の検索の溢れ（search_overflow\<PID>）を、使った根のすべてと起動時の根で消す（照合のプールを閉じた後なので、書き手はいない。画面のスレッドでは消さない）
        [void]$overflowRoots.Add($workspace.TmpRoot)
        foreach ($root in @($overflowRoots)) {
            try { [void](removeSearchOverflow (getSearchOverflowPidDir $root) $root) } catch { }
        }
    }
}

# 閉じるときに、実行中の検索が止まるのを待つ時間（ミリ秒）。過ぎたらスレッドを止める
${searchServiceCloseMilliseconds} = 5000

class SearchService {
    # 照合のプールのスレッドの数
    [int]$Workers
    hidden [string]$Script
    hidden [hashtable]$LibLoad
    hidden $Cache
    hidden [int]$CloseMilliseconds
    hidden [System.Collections.Concurrent.BlockingCollection[hashtable]]$Requests
    hidden [System.Management.Automation.Runspaces.Runspace]$Runspace
    hidden [powershell]$PowerShell
    hidden [System.IAsyncResult]$Handle
    # 用意の空の検索の合図（Synchronized。画面が Stop・Release を立て、司令が Ready・Completed・Listing を書く）
    hidden [hashtable]$Prewarm
    # 用意の空の検索で探すワークスペース（空なら司令のスレッドが読み込んだときのワークスペース）
    hidden [string]$PrewarmDir
    # いま実行している（最後に渡した）要求
    hidden [hashtable]$Current
    # いま実行している（最後に渡した）書き出しの要求
    hidden [hashtable]$CurrentExport

    SearchService([string]$script, [hashtable]$libLoad, $cache, [int]$workers, [int]$closeMilliseconds) {
        $this.Init($script, $libLoad, $cache, $workers, $closeMilliseconds, "")
    }

    SearchService([string]$script, [hashtable]$libLoad, $cache, [int]$workers, [int]$closeMilliseconds, [string]$prewarmDir) {
        $this.Init($script, $libLoad, $cache, $workers, $closeMilliseconds, $prewarmDir)
    }

    hidden [void] Init([string]$script, [hashtable]$libLoad, $cache, [int]$workers, [int]$closeMilliseconds, [string]$prewarmDir) {
        $this.PrewarmDir = $prewarmDir
        $this.Script = $script
        $this.LibLoad = $libLoad
        $this.Cache = $cache
        $this.Workers = [Math]::Max(1, $workers)
        $this.CloseMilliseconds = $closeMilliseconds
        $this.Start()
    }

    hidden [void] Start() {
        $this.Requests = New-Object 'System.Collections.Concurrent.BlockingCollection[hashtable]'
        $this.Prewarm = [hashtable]::Synchronized(@{ Stop = $false; Ready = $false; Completed = $false; Skipped = ""; Dir = $this.PrewarmDir; Listing = $null; Release = $false })
        $rs = [runspacefactory]::CreateRunspace($this.LibLoad.State)
        $rs.Open()
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        $joined = if ($this.LibLoad.Prelude) { joinWorkerScript $this.LibLoad.Prelude $this.Script } else { $this.Script }
        [void]$ps.AddScript($joined).AddArgument($this.Requests).AddArgument($this.Cache).AddArgument($this.Workers).AddArgument($this.LibLoad.Trace).AddArgument($this.Prewarm)
        $this.Runspace = $rs
        $this.PowerShell = $ps
        $this.Handle = $ps.BeginInvoke()
    }

    [bool] IsRunning() {
        # 司令のスレッドが動いているか（lib.ps1 を読み込めなかった等で止まっていれば $false）
        return $null -ne $this.PowerShell -and !$this.Handle.IsCompleted
    }

    [bool] IsReady() {
        # 司令のスレッドの用意（lib.ps1 の読み込み・照合のプール・用意の空の検索）が済んで、要求を待っているか。
        # 空の検索を要求で止めたときも、止めた後は $true
        return $null -ne $this.Prewarm -and [bool]$this.Prewarm.Ready
    }

    [long] GetReadyTicks() {
        # 司令のスレッドの用意（lib.ps1 の読み込み・照合のプール・用意の空の検索）が済んだ時刻（UTC の Ticks）。処理の記録が入っていない・まだ済んでいなければ 0
        $info = $this.LibLoad.Trace
        if ($null -eq $info) {
            return 0
        }
        return [long]$info.ReadyTicks
    }

    [string] GetFailure() {
        # 司令のスレッドが止まっていれば、その理由（無ければ空）
        if ($null -eq $this.PowerShell -or !$this.Handle.IsCompleted) {
            return ""
        }
        if ($this.PowerShell.Streams.Error.Count -gt 0) {
            return $this.PowerShell.Streams.Error[0].ToString()
        }
        return "検索のスレッドが止まりました。"
    }

    [hashtable] Request([hashtable]$request) {
        # 要求を渡す。実行中の要求は取り消す（次の要求が先に始まる）。司令のスレッドが止まっていれば作り直す。
        # 列挙の使い回しの見張りは閉じない（この要求が、用意の空の検索で列挙した結果を使い回す）
        $this.StopRunning()
        if (!$this.IsRunning()) {
            $this.Shutdown()
            $this.Start()
        }
        # 用意の空の検索がまだ動いていれば、切れ目で止めて、この要求を先にする（作り直したスレッドの空の検索も）
        $this.Prewarm.Stop = $true
        $this.Current = $request
        $this.Requests.Add($request)
        return $request
    }

    [hashtable] Export([hashtable]$request) {
        # 結果の書き出しの要求（newExportRequest）を渡す。実行中の検索は取り消さない（溢れは検索の続きの置き場所なので残す）。
        # 司令のスレッドが止まっていれば作り直す（溢れは前のスレッドの終わりに消えているので、書き出しは表の分だけになる）
        if (!$this.IsRunning()) {
            $this.Shutdown()
            $this.Start()
        }
        $this.Prewarm.Stop = $true
        $this.CurrentExport = $request
        $this.Requests.Add($request)
        return $request
    }

    [void] Cancel() {
        # 実行中の要求（検索・書き出し）と、用意の空の検索を取り消す（照合の作業の切れ目で止まる）。
        # 用意の空の検索の列挙を使い回すための見張り（newContentIndexListing）も閉じる。見張りはインデックスの置き場のフォルダを開いたままにし、
        # その上のフォルダ（ワークスペース）を移せなくするため（ワークスペースを移す startWorkspaceMove と、閉じる Close がここを通る）
        $this.StopRunning()
        if ($this.Prewarm) {
            $this.Prewarm.Release = $true
            $listing = $this.Prewarm.Listing
            if ($null -ne $listing) {
                # closeContentIndexListing と同じ（クラスのメソッドから、画面のランスペースの関数を呼ばない）
                $listing.Closed = $true
                $listing.Watcher.Dispose()
            }
        }
    }

    hidden [void] StopRunning() {
        # 実行中の要求（検索・書き出し）と、用意の空の検索を取り消す（照合の作業の切れ目で止まる）
        if ($this.Prewarm) {
            $this.Prewarm.Stop = $true
        }
        if ($this.Current) {
            $this.Current.Stop = $true
        }
        if ($this.CurrentExport) {
            $this.CurrentExport.Stop = $true
        }
    }

    [void] Close() {
        # 検索を取り消し、司令のスレッドと照合のプールを片づける。何度呼んでもよい
        $this.Cancel()
        $this.Shutdown()
        $this.Current = $null
        $this.CurrentExport = $null
    }

    hidden [void] Shutdown() {
        if ($this.Requests) {
            $this.Requests.CompleteAdding()
        }
        if ($this.PowerShell) {
            if (!$this.Handle.AsyncWaitHandle.WaitOne($this.CloseMilliseconds)) {
                try {
                    $this.PowerShell.Stop()
                } catch {
                }
            }
            $this.PowerShell.Dispose()
            $this.PowerShell = $null
        }
        if ($this.Runspace) {
            $this.Runspace.Dispose()
            $this.Runspace = $null
        }
        if ($this.Requests) {
            $this.Requests.Dispose()
            $this.Requests = $null
        }
    }
}

function newSearchService {
    # 検索の司令のスレッドを始める（画面を開いたときに 1 回）。閉じるときは Close を呼ぶ
    #   prewarmDir: 用意の空の検索で探すワークスペース（既定は今のワークスペース）
    param (
        $cache = $null,
        [int]$workers = (getWorkerCount),
        [string]$prewarmDir = $workspace.Dir
    )

    $libLoad = getPartLoad lib
    # 処理の記録を入れているときだけ、司令のスレッドへ指定と起点を渡す
    if (testTraceActive) {
        $libLoad.Trace = [hashtable]::Synchronized(@{ Spec = (getTraceSpec).Spec; OriginTicks = (getTraceSpec).OriginTicks; ReadyTicks = [long]0 })
    }
    return [SearchService]::new(${searchServiceScript}.ToString(), $libLoad, $cache, $workers, ${searchServiceCloseMilliseconds}, $prewarmDir)
}
