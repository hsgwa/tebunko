# C# の部品（tebunko.core.dll）を使うかを決めて読み込む、ただ 1 つの場所（状態層）。
#
# DLL は、管理者が scripts\native\build.ps1 でビルドして scripts\native\ に置く（公式の zip・インストーラー・単一 .ps1 版には入っていない）。
# 使うかはランスペース（スレッド）ごとに 1 回だけ決め（getNativeCore）、使えないときは $null を返す。
# 決めた結果は $script: に持つので、作業スレッドは自分で決め直さず、司令が決めた結果を受け取って使う（照合は searchContentIndex が決めて、照合のプールへ引数で渡す）。呼ぶ側は $null なら PowerShell の道で動く（結果は同じ）。
# C# の型名を書くのはこのファイルだけ。アセンブリを読み込むのも、このファイルの 1 か所（LoadFrom）だけ
# （tests\meta\safety.Tests.ps1 が確かめる）。読めないときに中身（バイト列）から読み直すことはしない。
#
# 使わない（PowerShell の道にする）条件と、そのときの理由（getNativeCoreStatus の Reason）:
#   disabled       PowerShell の道に倒す切り替え（setNativeCoreEnabled $false。テストと調べ物のため。読み込んだ DLL は外せないため）
#   language-mode  制限言語モード（FullLanguage でない）。DLL のメソッドを 1 つも呼ばずに決める（catch に頼らない）
#   single-script  単一 .ps1 版（DLL を置く場所が無い）
#   no-dll         DLL が置いていない（ふつうの利用者。画面には出さない）
#   no-source      C# のソースが無い（版の印を比べられない）
#   source-unreadable  C# のソースを読めない（ロック・権限。版の印を比べられない）
#   stale          DLL の版の印が、今のソースのハッシュと違う（版を上げた後にビルドし直していない）
#   blocked        読み込みを断られた。.NET Framework が「ネットワーク上の場所から来たアセンブリ」として断るときの HRESULT 0x80131515
#                  （COR_E_NOTSUPPORTED。Mark-of-the-Web が付いた DLL・IP アドレスの UNC など。docs/design/structure/native.md）。
#                  同じ HRESULT はほかの「使えない操作」でも出うるが、LoadFrom の失敗としては置き場の理由として扱う
#   policy-blocked WDAC（App Control for Business）の方針に読み込みを止められた。HRESULT 0x800711C7
#                  （ERROR_SYSTEM_INTEGRITY_POLICY。CodeIntegrity のイベント 3077・3033 が残る）。画面の短い文は blocked と同じ
#   load-failed    そのほかの理由で読み込めなかった
#   contract       DLL の口の版が、このスクリプトと違う
#   loaded         使う
# 版の印は「古い DLL と組み合わさらない」ための印で、DLL が改ざんされていないことの確かめではない。

# 口の版（scripts\native\NativeInfo.cs の Contract と同じ値にする）
$script:nativeContract = 10
# DLL の名前（固定。scripts\native\build.ps1 もこの名前で作る）
$script:nativeDllName = "tebunko.core.dll"

# ランスペースで 1 回だけ決めた結果と、PowerShell の道に倒す切り替え。2 回読み込まれても消さない
if ($null -eq (Get-Variable -Name nativeCoreState -Scope Script -ErrorAction SilentlyContinue)) {
    $script:nativeCoreState = $null
    $script:nativeCoreDisabled = $false
}

function getNativeDir {
    # C# のソースと DLL を置くフォルダ（scripts\native。根フォルダ ${rootDir} は shared\core\paths.ps1 が決める）
    return Join-Path ${rootDir} "scripts\native"
}

function getNativeSourceFiles {
    # 版の印の元にするソース（フォルダの直下の *.cs。名前の序数の順）。下のフォルダ（ビルドの作業用の obj\ など）は見ない
    param (
        [string]$dir
    )

    if (!(Test-Path -LiteralPath $dir -PathType Container)) {
        return , @()
    }
    # 一覧を取れないとき（権限など）は、黙って空にせず例外にする（resolveNativeCore が source-unreadable にする）
    $names = [string[]]@(Get-ChildItem -LiteralPath $dir -Filter "*.cs" -File -ErrorAction Stop | Where-Object { $_.Extension -eq ".cs" } | ForEach-Object { $_.Name })
    [System.Array]::Sort($names, [System.StringComparer]::Ordinal)
    return , @($names | ForEach-Object { Join-Path $dir $_ })
}

function getNativeSourceHash {
    # ソースの SHA-256（16 進の小文字 64 文字）。ソースが無ければ空文字。
    # 名前の序数の順に「名前（UTF-8）・0x00・中身のバイト列・0x00」をつないでハッシュする（名前の付け替えでも変わる）。
    # build.ps1 が DLL に書く版の印と、getNativeCore が比べる値は、どちらもこの関数で求める。
    # FIPS 準拠の実装（SHA256CryptoServiceProvider）を使う（scripts\shared\core\fs.ps1 の getFolderKey と同じ理由）。
    # build.ps1 の中身（csc.exe のオプション・版の情報の書き方）は印に含めない。含めるかは、ビルドのしかたを変えるときに決める。
    # ソースを読めないとき（ロック・権限）は例外を出す（resolveNativeCore が source-unreadable にする）
    param (
        [string]$dir
    )

    $files = getNativeSourceFiles $dir
    if ($files.Count -eq 0) {
        return ""
    }
    $stream = New-Object System.IO.MemoryStream
    $sha = New-Object System.Security.Cryptography.SHA256CryptoServiceProvider
    try {
        foreach ($file in $files) {
            $name = [System.Text.Encoding]::UTF8.GetBytes([System.IO.Path]::GetFileName($file))
            $stream.Write($name, 0, $name.Length)
            $stream.WriteByte(0)
            $body = [System.IO.File]::ReadAllBytes($file)
            $stream.Write($body, 0, $body.Length)
            $stream.WriteByte(0)
        }
        return [BitConverter]::ToString($sha.ComputeHash($stream.ToArray())).Replace("-", "").ToLowerInvariant()
    } finally {
        $sha.Dispose()
        $stream.Dispose()
    }
}

function readNativeMark {
    # DLL の版の印（ファイルの版の情報の ProductVersion = AssemblyInformationalVersion）。DLL を読み込まずに読む。読めなければ空文字
    param (
        [string]$path
    )

    try {
        $mark = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($path).ProductVersion
    } catch {
        return ""
    }
    if ($null -eq $mark) {
        return ""
    }
    return [string]$mark
}

function getNativeLoadFailureReason {
    # 読み込みの失敗の例外から理由を決める（blocked・policy-blocked・load-failed）。PowerShell が包んだ例外の内側まで見る
    param (
        [System.Exception]$exception
    )

    $current = $exception
    while ($null -ne $current) {
        switch ($current.HResult) {
            # 0x80131515（COR_E_NOTSUPPORTED）: ネットワーク上の場所から来たアセンブリとして断られた
            -2146233067 { return "blocked" }
            # 0x800711C7（ERROR_SYSTEM_INTEGRITY_POLICY）: WDAC（App Control for Business）の方針に止められた
            -2147020345 { return "policy-blocked" }
        }
        $current = $current.InnerException
    }
    return "load-failed"
}

function newNativeCoreState {
    param (
        [string]$reason,
        [string]$detail = "",
        $core = $null
    )

    return @{ Core = $core; Reason = $reason; Detail = $detail }
}

function resolveNativeCore {
    # DLL を使うかを決め、@{ Core; Reason; Detail } を返す（Core は使わないとき $null）。結果を覚えない（覚えるのは getNativeCore）。
    #   dllPath・sourceDir: DLL とソースの場所（既定は scripts\native）。テストは別の場所を渡す
    #   languageMode: 今の言語モード（テストは別の値を渡す）
    #   singleScript: 単一 .ps1 版か（既定は ${bundledVersion} の有無で決める。scripts\shared\core\version.ps1 と同じ見分け方）
    param (
        [string]$dllPath = "",
        [string]$sourceDir = "",
        [string]$languageMode = [string]$ExecutionContext.SessionState.LanguageMode,
        $singleScript = $null,
        [bool]$disabled = $script:nativeCoreDisabled
    )

    if ($disabled) {
        return newNativeCoreState "disabled"
    }
    # 制限言語モードでは .NET のメソッドを呼ぶだけで例外になりうる（catch の中でも呼んだ側へ出る）ため、最初に見て何も呼ばない
    if ($languageMode -ne "FullLanguage") {
        return newNativeCoreState "language-mode" $languageMode
    }
    if ($null -eq $singleScript) {
        $singleScript = $null -ne (Get-Variable -Name bundledVersion -ErrorAction SilentlyContinue)
    }
    if ($singleScript) {
        return newNativeCoreState "single-script"
    }
    if (!$dllPath) {
        $dllPath = Join-Path (getNativeDir) $script:nativeDllName
    }
    if (!$sourceDir) {
        $sourceDir = Split-Path $dllPath -Parent
    }
    if (!(Test-Path -LiteralPath $dllPath -PathType Leaf)) {
        return newNativeCoreState "no-dll"
    }
    try {
        $hash = getNativeSourceHash $sourceDir
    } catch {
        return newNativeCoreState "source-unreadable" $_.Exception.Message
    }
    if (!$hash) {
        return newNativeCoreState "no-source"
    }
    $mark = readNativeMark $dllPath
    if ($mark -ne $hash) {
        return newNativeCoreState "stale" $mark
    }
    try {
        [void][System.Reflection.Assembly]::LoadFrom($dllPath)
        $contract = [int][Tebunko.Native.NativeInfo]::Contract
    } catch {
        return newNativeCoreState (getNativeLoadFailureReason $_.Exception) $_.Exception.Message
    }
    if ($contract -ne $script:nativeContract) {
        return newNativeCoreState "contract" "$contract"
    }
    return newNativeCoreState "loaded" "" (newNativeCore $contract $hash)
}

function newNativeCore {
    # 読み込んだ DLL の口ごとの型をまとめる（呼ぶ側は、型名を書かずにここから作る。例 $core.MatchRequest::new()）。
    # 型を足すときは 1 行足す（resolveNativeCore を長くしないため、型の並びはここに置く）
    param (
        [int]$contract,
        [string]$hash
    )

    return [pscustomobject]@{
        Contract = $contract
        # 読み込んだ DLL の版の印（ソースの SHA-256。バージョン情報に出す）
        Mark = $hash
        Matcher = [Tebunko.Native.Matcher]
        MatchRequest = [Tebunko.Native.MatchRequest]
        MatchSpec = [Tebunko.Native.MatchSpec]
        ContentRules = [Tebunko.Native.ContentRules]
        Hit = [Tebunko.Native.Hit]
        ExportWriter = [Tebunko.Native.ExportWriter]
        ExportSink = [Tebunko.Native.ExportSink]
        ExportWriteRequest = [Tebunko.Native.ExportWriteRequest]
        ExportRun = [Tebunko.Native.ExportRun]
        ExportExpandRequest = [Tebunko.Native.ExportExpandRequest]
        ContentIndexBuilder = [Tebunko.Native.ContentIndexBuilder]
        OfficeReader = [Tebunko.Native.OfficeReader]
        # .xlsx のセルの書式の再現（scripts\native\XlsxFormat.cs）。製品はブックの読み手（XlsxReader）の中から使う。この口は試験ブックと Excel の答えの表のテストだけが呼ぶ
        XlsxFormatter = [Tebunko.Native.XlsxFormatter]
        GramBuilder = [Tebunko.Native.GramBuilder]
        GramQuery = [Tebunko.Native.GramQuery]
        # .xlsx のブックの読み手（scripts\native\XlsxReader.cs。readNativeXlsx。取り込みの readWorkbookWithNative が呼ぶ）
        XlsxReader = [Tebunko.Native.XlsxReader]
        # 結果の表の見出し分け（scripts\native\ResultGroups.cs。newNativeResultGrouping・groupNativeHits）。FileGroup は、表の見出しの型
        ResultGrouper = [Tebunko.Native.ResultGrouper]
        FileGroup = [Tebunko.Native.FileGroup]
    }
}

function buildNativeContentIndex {
    # C# の部品で、置き場のフォルダ 1 つ（直下の <元のファイル名>\<場所>.tsv）と前の本文インデックスのファイルから、
    # 本文インデックスのファイルの中身を組み立てる（scripts\native\ContentIndexBuilder.cs。ファイルは書かない・消さない）。
    #   core  : getNativeCore の結果
    #   fields: 頼み（ContentIndexRequest）の項目の名前 → 値（Contract を除く。フォルダ・形式の定数など。
    #           作るのは呼ぶ側の newContentIndexRequestFields（scripts\tebunko\index\content_index_store.ps1））
    # @{ Done = $true; Parts（@{ Name; Empty; Changed; Text } の並び）; BookDirs; Books; Tsv } を返す。C# が組み立てなかったとき
    # （塊に分ける大きな元のファイル・上限を超える前のファイル・版の違いなど）と、C# が例外を出したときは @{ Done = $false; Reason } を返し、
    # 呼ぶ側（convertFolderToContentIndex）が PowerShell の道でやり直す（例外の文言・取り込み直しは PowerShell の道が作る）
    param (
        $core,
        [hashtable]$fields
    )

    $request = New-Object Tebunko.Native.ContentIndexRequest
    $request.Contract = $core.Contract
    foreach ($name in $fields.Keys) {
        $request.$name = $fields[$name]
    }
    $builder = $core.ContentIndexBuilder
    try {
        $result = $builder::Build($request)
    } catch {
        return @{ Done = $false; Reason = "例外: $($_.Exception.GetBaseException().Message)" }
    }
    if (!$result.Done) {
        return @{ Done = $false; Reason = [string]$result.Reason }
    }
    return @{ Done = $true; Parts = $result.Parts; BookDirs = $result.BookDirs; Books = $result.Books; Tsv = $result.Tsv }
}

function scanNativeGramFiles {
    # C# の部品で、本文インデックスのファイルの並びの 2-gram を数える（scripts\native\GramBuilder.cs の Scan。gram 索引の 記録まで の区画の材料）。
    # 記録の番号の並びは、呼ぶ側が開いて渡したストリーム run（一時ファイル）に足す。C# は読むだけで、ほかのファイルを書かない。
    #   core: getNativeCore の結果。paths・ticks・sizes: ファイル（長いパスの形）と、数えたときの更新日時・大きさ。
    #   maxBytes: 読むファイルの大きさの上限。mark: メタ情報の行の頭の印。placeKeys: 場所を始めるキー。interval: 記録の表の点の間隔
    #   （どれも判断層の値を渡す）
    # C# の答え（GramScanResult。Done・Grams・Counts・Records・RunOffsets・RunLengths・Points・Places・PlaceTexts。どれも paths と同じ並び）を返す
    param (
        $core,
        [string[]]$paths,
        [long[]]$ticks,
        [long[]]$sizes,
        [long]$maxBytes,
        [string]$mark,
        [string[]]$placeKeys,
        [int]$interval,
        [System.IO.Stream]$run
    )

    $request = New-Object Tebunko.Native.GramScanRequest
    $request.Contract = $core.Contract
    $request.Paths = $paths
    $request.Ticks = $ticks
    $request.Sizes = $sizes
    $request.MaxBytes = $maxBytes
    $request.Mark = $mark
    $request.PlaceKeys = $placeKeys
    $request.Interval = $interval
    $request.Run = $run
    $builder = $core.GramBuilder
    return $builder::Scan($request)
}

function writeNativeGramParts {
    # C# の部品で、gram 索引の 記録まで の区画の、文書の表・辞書・文書の一覧・記録の一覧・記録の表・場所の表を、呼ぶ側が開いて渡したストリーム output
    # （区画の一時ファイル。今の位置から）に書く（scripts\native\GramBuilder.cs の Write）。見出しと末尾の印は呼ぶ側が書く。
    #   core  : getNativeCore の結果
    #   fields: 頼み（GramWriteRequest）の項目の名前 → 値（Contract・Output を除く。作るのは呼ぶ側の writeNativeGramSegment）
    # C# の答え（GramWriteResult。GramCount・PostingCount・部分ごとの長さ・Frequent）を返す
    param (
        $core,
        [System.IO.Stream]$output,
        [hashtable]$fields
    )

    $request = New-Object Tebunko.Native.GramWriteRequest
    $request.Contract = $core.Contract
    $request.Output = $output
    foreach ($name in $fields.Keys) {
        $request.$name = $fields[$name]
    }
    $builder = $core.GramBuilder
    return $builder::Write($request)
}

function queryNativeGramSegment {
    # C# の部品で、gram 索引の 記録まで の区画 1 つを引き、同じ記録（行）が絞りの条件の全部の節を満たす文書と、その記録の番号を求める
    # （scripts\native\GramQuery.cs の Query。T4 索引の問い合わせ）。C# は、呼ぶ側が開いて渡したストリーム stream を読むだけ。
    #   core    : getNativeCore の結果
    #   layout  : 区画の中の部分の場所（gram_index.ps1 の getGramRecordQueryLayout の結果）
    #   clauses : 節ごとの 2-gram（uint32[] の並び）
    #   checkStarts: 記録の一覧の塊の始まりを全部確かめるか（区画を初めて引くとき）
    # C# の答え（GramQueryResult。Done・Reason・Documents・Records・RecordCount）を返す
    param (
        $core,
        [System.IO.Stream]$stream,
        [hashtable]$layout,
        [object[]]$clauses,
        [bool]$checkStarts
    )

    $request = New-Object Tebunko.Native.GramQueryRequest
    $request.Contract = $core.Contract
    $request.Segment = $stream
    foreach ($name in $layout.Keys) {
        $request.$name = $layout[$name]
    }
    $grams = New-Object 'uint32[][]' $clauses.Count
    for ($i = 0; $i -lt $clauses.Count; $i++) {
        $grams[$i] = [uint32[]]$clauses[$i]
    }
    $request.Clauses = $grams
    $request.CheckStarts = $checkStarts
    $query = $core.GramQuery
    return $query::Query($request)
}

function getNativeCore {
    # C# の部品（Contract と、口ごとの型を持つオブジェクト）を返す。使えないときは $null（PowerShell の道で動く）。
    # 使うかはランスペースで 1 回だけ決める（DLL は読み込んだら外せず、途中で置いても起動し直すまで使わない）。
    # PowerShell の道に倒す切り替え（setNativeCoreEnabled $false）の間は $null を返す。ただし切り替えの間でも、初めて呼んだときは
    # 置き場の DLL を見て決め、使えるなら読み込む（切り替えを戻したときに、そのまま使えるようにするため）
    if ($null -eq $script:nativeCoreState) {
        $script:nativeCoreState = resolveNativeCore -disabled $false
    }
    if ($script:nativeCoreDisabled) {
        return $null
    }
    return $script:nativeCoreState.Core
}

function getDecidedNativeCore {
    # もう決めてある C# の部品を返す。まだ決めていなければ、決めずに $null を返す。
    # 画面のスレッドはこれを使う（ソースのハッシュ・DLL の読み込みを画面のスレッドでしない。決めるのは起動時の裏の仕事
    # （ui/shell/status_bar.ps1 の startNativeStatusCheck）で、結果を importNativeCoreState で受け取る）
    if ($null -eq $script:nativeCoreState -or $script:nativeCoreDisabled) {
        return $null
    }
    return $script:nativeCoreState.Core
}

function exportNativeCoreState {
    # 司令が決めた結果を、作業スレッドへ渡す形にする（作業スレッドは importNativeCoreState で受け取り、決め直さない）。まだ決めていなければ、ここで決める
    [void](getNativeCore)
    return @{ State = $script:nativeCoreState; Disabled = $script:nativeCoreDisabled }
}

function importNativeCoreState {
    # 司令が決めた結果（exportNativeCoreState）を、このランスペースの結果にする。$null なら何もしない（このランスペースで決める）
    param (
        [hashtable]$exported
    )

    if ($null -eq $exported -or $null -eq $exported.State) {
        return
    }
    $script:nativeCoreState = $exported.State
    $script:nativeCoreDisabled = [bool]$exported.Disabled
}

function readNativeOfficeUnits {
    # C# の部品で Word・PowerPoint の文書（Excel のブックは図形・コメント・ヘッダー/フッター）を読み、readDocxUnits・readPptxUnits・readXlsxObjectUnits
    # （scripts\shared\office\office_reader.ps1）と同じユニット
    # （場所の名前 → 行の並びの順序付き辞書）を @{ Units; Reason } の Units で返す。C# が読まなかったとき（埋め込みがある・壊れている・
    # 大きさの上限を超えたなど。scripts\native\OfficeReader.cs）は Units が $null で、Reason に理由の種類が入る。
    # 呼ぶ側は PowerShell の読み手で読み直す（例外とログは PowerShell の読み手が作る）。
    #   core: getNativeCore の結果。kind: "docx"・"pptx"・"xlsx"。partMaxBytes・totalMaxBytes: 読む量の上限、xmlMaxDepth: XML の入れ子の上限、
    #   sheetStreamMaxBytes: シートの流れ読みの上限（"xlsx" のときは必ず渡す。1 以上）（どれも office_reader.ps1 の値を渡す）
    param (
        $core,
        [string]$path,
        [string]$kind,
        [long]$partMaxBytes,
        [long]$totalMaxBytes,
        [int]$xmlMaxDepth,
        [long]$sheetStreamMaxBytes = 0
    )

    if ($kind -eq "xlsx" -and $sheetStreamMaxBytes -le 0) {
        # C# は引数の誤りにする（渡し忘れで、DLL が使われないまま気付けないのを防ぐ）
        throw [System.ArgumentException]::new("xlsx を読むときは、シートの流れ読みの上限（sheetStreamMaxBytes）を渡してください。")
    }

    $request = New-Object Tebunko.Native.OfficeReadRequest
    $request.Contract = $core.Contract
    $request.Path = $path
    $request.Kind = $kind
    $request.PartMaxBytes = $partMaxBytes
    $request.TotalMaxBytes = $totalMaxBytes
    $request.XmlMaxDepth = $xmlMaxDepth
    $request.SheetStreamMaxBytes = $sheetStreamMaxBytes
    $reader = $core.OfficeReader
    $result = $reader::Read($request)
    if (!$result.Done) {
        # 読み直しの理由の種類（C# の理由の ":" より前。例 embed・size・XmlException）
        return @{ Units = $null; Reason = ([string]$result.Reason -split ":")[0].Trim() }
    }
    $units = New-Object System.Collections.Specialized.OrderedDictionary
    for ($i = 0; $i -lt $result.Places.Length; $i++) {
        $units[$result.Places[$i]] = $result.Lines[$i]
    }
    return @{ Units = $units; Reason = "" }
}

function readNativeXlsx {
    # C# の部品で .xlsx・.xlsm のブックを読み、取り込みの Excel の道（Excel のテキスト保存 → formatTsv）と同じ字のシートの TSV の中身を返す
    # （scripts\native\XlsxReader.cs。ファイルは書かない）。取り込み（extract_office.ps1 の readWorkbookWithNative）と影の運転の道具（tools\compare_xlsx_paths.ps1）が呼ぶ。
    #   core: getNativeCore の結果。partMaxBytes・totalMaxBytes: 読む量の上限、xmlMaxDepth: XML の入れ子の上限（どれも office_reader.ps1 の値を渡す）
    #   textMaxChars: 1 冊の読んだ字（シートの TSV の中身の字の数の合計）の上限。超えたら Reason は size: text。0 以下は上限なし（取り込みは getXlsxNativeReadLimits の値）
    #   dateFormat: システムの長い日付（[$-F800]）・時刻（[$-F400]）の形の元（既定は今のカルチャ = PC の地域の設定）。.NET の形のまま渡し、
    #               Excel の書式コードへの直しは C# が行う（書式の規則は C# にだけ置く。docs/design/structure/native.md）
    #   display: 画面の表示の字の型（Excel のテキスト保存に Local:=True を付けた字）で読む。取り込み（readWorkbookWithNative）は付ける。
    #            付けないと今までの字の型（Local を付けないテキスト保存の字。英語（米国）の規則）で読む
    #   cultureName: PC の地域の設定の名前（既定は今のカルチャ）。display のときに ja-JP でなければ読まない（Reason は locale: <名前>。
    #               中立の ja・ja-JP_ で始まる並べ替えの違う名前も回す）。製品は cultureName と dateFormat を同じカルチャから作る
    #               （どちらも既定のまま渡す。テストだけが別々に渡す）
    # 返すもの: @{ Done; Reason; Sheets（@{ Name; Text } の並び。空のシートは入らない）; NeedsObjectReader; Cells; VolatileCells; ForeignCalc;
    # ConditionalNumberFormat }。Done が $false のとき（今の字と同じになると確かめていないブック）は Reason に理由が入り、呼ぶ側はそのブックを Excel に回す。
    # 揮発性の関数のセル（VolatileCells）・Excel 以外の道具が作ったブック（ForeignCalc）は、保存された値で読んで Done が $true で返る
    # （今の字と違いうる例外）。呼ぶ側は Done だけで決めず、必ずこの印を見て扱いを決める（数える・Excel に回すかを決める）
    param (
        $core,
        [string]$path,
        [long]$partMaxBytes,
        [long]$totalMaxBytes,
        [int]$xmlMaxDepth,
        [System.Globalization.DateTimeFormatInfo]$dateFormat = [System.Globalization.CultureInfo]::CurrentCulture.DateTimeFormat,
        [switch]$display,
        [string]$cultureName = [System.Globalization.CultureInfo]::CurrentCulture.Name,
        [long]$textMaxChars = 0
    )

    $request = New-Object Tebunko.Native.XlsxReadRequest
    $request.Display = [bool]$display
    $request.CultureName = $cultureName
    $request.Contract = $core.Contract
    $request.Path = $path
    $request.PartMaxBytes = $partMaxBytes
    $request.TotalMaxBytes = $totalMaxBytes
    $request.TextMaxChars = $textMaxChars
    $request.XmlMaxDepth = $xmlMaxDepth
    $request.LongDatePattern = $dateFormat.LongDatePattern
    $request.LongTimePattern = $dateFormat.LongTimePattern
    $reader = $core.XlsxReader
    $result = $reader::Read($request)
    $sheets = New-Object System.Collections.Generic.List[object]
    for ($i = 0; $i -lt $result.SheetNames.Length; $i++) {
        $sheets.Add(@{ Name = $result.SheetNames[$i]; Text = $result.SheetTexts[$i] })
    }
    return @{
        Done = $result.Done; Reason = [string]$result.Reason; Sheets = $sheets.ToArray(); NeedsObjectReader = $result.NeedsObjectReader
        Cells = $result.Cells; VolatileCells = $result.VolatileCells; ForeignCalc = $result.ForeignCalc; ConditionalNumberFormat = $result.ConditionalNumberFormat
    }
}

function newNativeResultGrouping {
    # C# の部品でヒットを見出しに分ける頼み（scripts\native\ResultGroups.cs）を作る。検索ごとに 1 つ作り、groupNativeHits に続けて渡す。
    #   core  : getNativeCore の結果
    #   fields: 頼み（ResultGroupRequest）の項目の名前 → 値（Contract・Queue・Limit・ExpandNew・ExpandRowLimit を除く。作るのは呼ぶ側の newResultGrouping）
    param (
        $core,
        [hashtable]$fields
    )

    $request = New-Object Tebunko.Native.ResultGroupRequest
    $request.Contract = $core.Contract
    foreach ($name in $fields.Keys) {
        $request.$name = $fields[$name]
    }
    return @{ Grouper = $core.ResultGrouper; NewGroup = $core.FileGroup; Request = $request }
}

function groupNativeHits {
    # 受け渡しの列 queue の先頭から、ヒットを limit 件まで取り出して見出しに足す。C# の答え（ResultGroupAnswer。Taken・NeedsScript・Expanded と、
    # 覚えに無い拡張子・場所の UnknownKind・UnknownPlace）を返す。呼ぶ側は、覚え（grouping の Request の Kinds・Places）に足してもう一度呼ぶ
    #   grouping: newNativeResultGrouping の結果。expandNew・expandRowLimit: 新しい見出しを開いておくかと、そのときの行の上限
    param (
        [hashtable]$grouping,
        $queue,
        [int]$limit,
        [bool]$expandNew,
        [int]$expandRowLimit
    )

    $request = $grouping.Request
    $request.Queue = $queue
    $request.Limit = $limit
    $request.ExpandNew = $expandNew
    $request.ExpandRowLimit = $expandRowLimit
    $grouper = $grouping.Grouper
    return $grouper::Group($request)
}

function getNativeCoreStatus {
    # どの道を通るかと、その理由（ログ・perf の結果・バージョン情報に出す）。@{ Used; Reason; Detail; Placed; Mark }。
    # Placed は DLL が置いてあるか（置いてあるのに使えないときだけ利用者に知らせるため）。
    # Mark は使っている DLL の版の印（ソースの SHA-256。使っていないときは空）
    [void](getNativeCore)
    $state = $script:nativeCoreState
    $placed = testNativePlaced $state.Reason
    if ($script:nativeCoreDisabled) {
        return @{ Used = $false; Reason = "disabled"; Detail = ""; Placed = $placed; Mark = "" }
    }
    $mark = if ($null -ne $state.Core -and $null -ne $state.Core.PSObject.Properties["Mark"]) { [string]$state.Core.Mark } else { "" }
    return @{ Used = $null -ne $state.Core; Reason = $state.Reason; Detail = $state.Detail; Placed = $placed; Mark = $mark }
}

function testNativePlaced {
    # 決めた理由から、DLL が置いてあると言えるか（置いてあるのに使えないときだけ利用者に知らせるため）。
    # 置いていない・置き場を見ずに決めた理由（制限言語モード・単一 .ps1 版・切り替え）は $false
    param (
        [string]$reason
    )

    return @("no-dll", "language-mode", "single-script", "disabled") -notcontains $reason
}

function setNativeCoreEnabled {
    # PowerShell の道に倒す切り替え（$false で倒す。$true で戻す）。同じプロセスで DLL を外せないため、「DLL あり → なし」を試すのに使う
    param (
        [bool]$enabled
    )

    $script:nativeCoreDisabled = !$enabled
}
