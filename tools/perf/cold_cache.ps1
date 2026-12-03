# 冷えた 1 回目を測るための部品。perf.yml の入力 cold が 1 のとき、measure_perf.ps1 が検索の語ごとのプロセスを起こす前に OS のファイルキャッシュを空にし、
# measure_search.ps1 が検索 1 回ごとに「ボリュームが物理的に読んだ量」と「プロセスが読んだ量」を記録する。
#   ・空にする（clearFileCache）… システムのファイルキャッシュの作業セットを空にし（SetSystemFileCacheSize）、変更された一覧を書き出し（MemoryFlushModifiedList）、
#     スタンバイの一覧を捨てる（MemoryPurgeStandbyList）。Windows の API（kernel32・advapi32・ntdll）だけを使い、外の道具は使わない。
#     PC 全体のキャッシュを捨てるので、CI の実行機（GitHub のホストのランナー。管理者で動く）の上だけで行う。手元の PC では止める
#   ・ボリュームが読んだ量 … tools\perf\volume_io.ps1（Win32_PerfRawData_PerfDisk_LogicalDisk の DiskReadBytesPersec の累計）。キャッシュから返した読みは入らない
#   ・プロセスが読んだ量 … Win32_Process の ReadTransferCount（キャッシュから返した分も入る）
#   冷えていたことの指標は「その検索の間にボリュームが読んだ量 ÷ プロセスが読んだ量」。冷えていれば 1 に近く（Defender やほかのプロセスの読みで 1 を超えることもある）、温まっていれば 0 に近い。
#   プロセスが読んだ量が 1 MB 未満の回は、ほかの読みだけで割合が跳ねるので「見分けられない」とし、冷えていたかの根拠にしない
#   呼ぶ側（measure_search.ps1）は、型の用意（initFileCacheClearer）と WMI の空読みを司令のスレッドを作る前に済ませ、
#   司令のスレッドを作る直前に空にする（lib.ps1 の読み込みを含めて、1 回目の検索が冷えた状態から始まる）
# 決まりとの関係: Add-Type -TypeDefinition・DllImport は製品（scripts\）では使わない決まり（docs/safety/checks.md の 5 番。範囲は scripts\）。
# tools\ で使うのはこのファイルだけ（tests/meta/tools_native.Tests.ps1 が確かめる）で、CI の実行機の上でしか型を作らない

$coldMinProcessBytes = 1MB

function initFileCacheClearer {
    # キャッシュを空にする型を用意する（Add-Type のコンパイルを計測の外で 1 回だけ済ませる）。CI の実行機の上でなければ、型を作る前に止める
    if (!(isCiRunner)) { throw "OS のファイルキャッシュを空にするのは、GitHub のホストのランナーの上だけです（手元の PC のキャッシュは捨てない）。" }
    if (!("TebunkoPerfColdCache" -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class TebunkoPerfColdCache {
    [StructLayout(LayoutKind.Sequential, Pack = 4)]
    struct TokenPrivilege { public int Count; public long Luid; public int Attributes; }
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool OpenProcessToken(IntPtr process, uint access, out IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool LookupPrivilegeValue(string system, string name, out long luid);
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool AdjustTokenPrivileges(IntPtr token, bool disableAll, ref TokenPrivilege state, int length, IntPtr previous, IntPtr returned);
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool CloseHandle(IntPtr handle);
    [DllImport("kernel32.dll")]
    static extern IntPtr GetCurrentProcess();
    [DllImport("kernel32.dll", SetLastError = true)]
    static extern bool SetSystemFileCacheSize(IntPtr minimum, IntPtr maximum, int flags);
    [DllImport("ntdll.dll")]
    static extern int NtSetSystemInformation(int infoClass, ref int info, int length);

    static void EnablePrivilege(string name) {
        IntPtr token;
        if (!OpenProcessToken(GetCurrentProcess(), 0x0028, out token)) throw new Exception("OpenProcessToken: " + Marshal.GetLastWin32Error());
        try {
            TokenPrivilege tp = new TokenPrivilege { Count = 1, Attributes = 2 };
            if (!LookupPrivilegeValue(null, name, out tp.Luid)) throw new Exception("LookupPrivilegeValue " + name + ": " + Marshal.GetLastWin32Error());
            if (!AdjustTokenPrivileges(token, false, ref tp, 0, IntPtr.Zero, IntPtr.Zero)) throw new Exception("AdjustTokenPrivileges " + name + ": " + Marshal.GetLastWin32Error());
            int error = Marshal.GetLastWin32Error();
            if (error != 0) throw new Exception("特権 " + name + " を持っていません（" + error + "）。管理者で動かしてください");
        } finally { CloseHandle(token); }
    }

    static void SetMemoryList(int command, string name) {
        // SystemMemoryListInformation = 80
        int status = NtSetSystemInformation(80, ref command, 4);
        if (status != 0) throw new Exception(name + ": NTSTATUS 0x" + status.ToString("X8"));
    }

    public static void Clear() {
        EnablePrivilege("SeIncreaseQuotaPrivilege");
        // システムのファイルキャッシュの作業セットを空にする（ページはスタンバイか変更された一覧に移る）
        if (!SetSystemFileCacheSize(new IntPtr(-1), new IntPtr(-1), 0)) throw new Exception("SetSystemFileCacheSize: " + Marshal.GetLastWin32Error());
        EnablePrivilege("SeProfileSingleProcessPrivilege");
        SetMemoryList(3, "MemoryFlushModifiedList");
        SetMemoryList(4, "MemoryPurgeStandbyList");
    }
}
'@
    }
}

function clearFileCache {
    # OS のファイルキャッシュ（システムの作業セットと、変更された一覧・スタンバイの一覧）を空にする。かかった秒を返す
    initFileCacheClearer
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    [TebunkoPerfColdCache]::Clear()
    return [Math]::Round($watch.Elapsed.TotalSeconds, 2)
}

function getReadCounters([string]$volume) {
    # ボリュームが物理的に読んだ累計と、このプロセスが読んだ累計（バイト）。読めなければその項目は $null
    $volumeBytes = getVolumeReadBytes $volume
    $processBytes = $null
    try { $processBytes = [double](Get-CimInstance Win32_Process -Filter "ProcessId=$PID" -ErrorAction Stop).ReadTransferCount } catch { $processBytes = $null }
    return @{ Volume = $volumeBytes; Process = $processBytes }
}

function getColdRatio($before, $after) {
    # 前後の累計から、ボリュームが読んだ量・プロセスが読んだ量（バイト）と割合を返す。プロセスが読んでいなければ割合は $null
    $volumeBytes = $null; $processBytes = $null; $ratio = $null
    if ($null -ne $before.Volume -and $null -ne $after.Volume) { $volumeBytes = [double]($after.Volume - $before.Volume) }
    if ($null -ne $before.Process -and $null -ne $after.Process) { $processBytes = [double]($after.Process - $before.Process) }
    if ($null -ne $volumeBytes -and $null -ne $processBytes -and $processBytes -gt 0) { $ratio = [Math]::Round($volumeBytes / $processBytes, 3) }
    return @{ VolumeReadBytes = $volumeBytes; ProcessReadBytes = $processBytes; ColdRatio = $ratio }
}

function formatReadBytes($bytes) {
    # 読んだ量を表に出す形（1 MB 未満は KB）
    if ($null -eq $bytes) { return "–" }
    if ([double]$bytes -lt 1MB) { return ("{0:N1} KB" -f ([double]$bytes / 1KB)) }
    return ("{0:N1} MB" -f ([double]$bytes / 1MB))
}

function newColdResult($first, $warmRows, [double]$minRatio) {
    # 冷えた 1 回目の記録（検索 1 回目の行）と、温まった回（呼ぶ側が決める。-ColdCache では 3 回目以降）の割合の中央値から、結果の Search[].Cold を作る。
    # Ok: 割合が線（minRatio）以上なら $true・下回る（か測れない）なら $false。プロセスが読んだ量が 1 MB 未満なら $null（見分けられない。根拠にしない）
    $warm = [double[]]@(@($warmRows) | ForEach-Object { $_.ColdRatio } | Where-Object { $null -ne $_ })
    $warmStats = getStats $warm
    $ratio = $first.ColdRatio
    $distinguishable = ($null -ne $first.ProcessReadBytes -and [double]$first.ProcessReadBytes -ge $coldMinProcessBytes)
    $ok = $(if (!$distinguishable) { $null } else { ($null -ne $ratio -and [double]$ratio -ge $minRatio) })
    return [ordered]@{
        TotalMs = $first.TotalMs; ShownMs = $first.ShownMs
        # 列挙が終わるまで（ListMs）と、司令のスレッドの用意が済むまで（ReadyMs。待たない版は $null）。形式の版 10 で足した
        ListMs = $first.ListMs; ReadyMs = $first.ReadyMs
        VolumeReadBytes = $first.VolumeReadBytes; ProcessReadBytes = $first.ProcessReadBytes; ColdRatio = $ratio
        WarmRatioMedian = $(if ($warmStats) { $warmStats.Median } else { $null })
        MinRatio = $minRatio; Distinguishable = $distinguishable; Ok = $ok
    }
}

function formatColdStatus($cold) {
    # 「冷えていたか」の列
    if ($null -eq $cold.Ok) { return "見分けられない（読みが 1 MB 未満）" }
    if ($cold.Ok) { return "はい" }
    return "**いいえ**"
}

function getColdProblems($search) {
    # 冷えていなかった（見分けられる語で、割合が線を下回る・測れない）語の一覧。見分けられない語は挙げない
    $problems = New-Object System.Collections.Generic.List[string]
    foreach ($s in $search) {
        if ($null -eq $s -or $null -eq $s.Cold -or $s.Cold.Ok -ne $false) { continue }
        $value = $(if ($null -ne $s.Cold.ColdRatio) { [string]$s.Cold.ColdRatio } else { "測れない" })
        $problems.Add("$($s.Name)（割合 $value・線 $($s.Cold.MinRatio)）")
    }
    # 呼ぶ側は @() で受ける（空なら 0 件）
    return $problems.ToArray()
}

function getColdWarning($search) {
    # 冷えた 1 回目を測ったのに、見分けられる語（1 回目に 1 MB 以上を読む語）が 1 つも無ければ、その説明（失敗にはしない）。あれば空
    $cold = @($search | Where-Object { $null -ne $_ -and $null -ne $_.Cold })
    if ($cold.Count -eq 0) { return "" }
    if (@($cold | Where-Object { $_.Cold.Distinguishable }).Count -gt 0) { return "" }
    return "冷えていたかを見分けられる語（1 回目に 1 MB 以上を読む語）がありません。この起動の冷えた 1 回目は、冷えていたことを確かめられていません。"
}
