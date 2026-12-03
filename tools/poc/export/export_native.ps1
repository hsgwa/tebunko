# 全件の出力の PoC の、PowerShell の側（状態層に当たる所）。ExportNative.cs の照合（Matcher）と書き手（ExportWriter）を、
# 今の製品の関数（newSearchRegex・newFileFilter・newPlaceExclude・splitContentIndexTasks・WorkerPool）と定数から作った要求で呼ぶ。
# 製品のコードではない。測る tebunko の lib.ps1 を読み込んだ後に読み込む。

function importPocExportNative {
    # ExportNative.cs を読み込み、かかった時間（ミリ秒）を返す（同じプロセスで 2 回目は読み込まない）
    if ('TebunkoPoc.Matcher' -as [type]) { return 0 }
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $source = [System.IO.File]::ReadAllText((Join-Path $PSScriptRoot "ExportNative.cs"), [System.Text.Encoding]::UTF8)
    Add-Type -TypeDefinition $source -ReferencedAssemblies @("System.IO.Compression", "System.IO.Compression.FileSystem") -Language CSharp
    return $watch.Elapsed.TotalMilliseconds
}

function newPocRules {
    # 判断層の定数から、C# に渡す ContentRules を作る（C# は定数を持たない）
    $rules = New-Object TebunkoPoc.ContentRules
    $rules.Mark = [string]${contentIndexMark}
    $rules.Versions = [string[]]@([string]${contentIndexVersion}, [string]${contentIndexSplitVersion})
    $rules.PlaceKeys = [string[]]@(${contentIndexPlaceKeys})
    $rules.OfficeExtensions = [string[]]@(${officeFileKinds}.Keys)
    $rules.OfficeKinds = [string[]]@(${officeFileKinds}.Values)
    $rules.TextExtensions = [string[]]@(${textExtensions})
    $rules.PdfExtensions = [string[]]@(${pdfExtensions})
    $rules.DisplayControlChars = [string]${displayControlChars}
    $rules.ShapeKind = ${placeKindShape}
    $rules.CommentKind = ${placeKindComment}
    $rules.HeaderFooterKind = ${placeKindHeaderFooter}
    $rules.EmbedKind = ${placeKindEmbed}
    $rules.ObjectPlacePattern = ${objectPlacePattern}
    $rules.HitLineMaxChars = ${hitLineMaxChars}
    $rules.HitLineBeforeMatchChars = ${hitLineBeforeMatchChars}
    $rules.MaxBytes = ${contentIndexSearchMaxBytes}
    $rules.CellNewLine = ${cellNewLine}
    return $rules
}

function newPocMatchSpec {
    # 検索の条件（語・文字どおりか・大文字小文字・対象ファイル・図形とコメント）から、C# に渡す MatchSpec を作る。
    # 正規表現を作る・照合のしかたを決めるのは今の判断層（newSearchRegex など）。C# にはパターンとオプションで渡す
    param (
        [string]$word,
        [bool]$simpleMatch,
        [bool]$caseSensitive = $false,
        [string]$fileFilter = "",
        [bool]$includeShapes = $true,
        [bool]$includeComments = $true
    )

    $search = newSearchRegex $word $simpleMatch $caseSensitive
    $filter = newFileFilter $fileFilter
    $excludePlace = newPlaceExclude $includeShapes $includeComments
    $spec = New-Object TebunkoPoc.MatchSpec
    $spec.Pattern = $search.Regex.ToString()
    $spec.Options = [int]$search.Regex.Options
    $spec.TextOptions = [int]$search.TextRegex.Options
    $spec.ScanMode = [string]$search.ScanMode
    $spec.TimeoutMs = [int]$search.Regex.MatchTimeout.TotalMilliseconds
    if ($filter.Include) { $spec.IncludePattern = $filter.Include.ToString(); $spec.IncludeOptions = [int]$filter.Include.Options }
    if ($filter.Exclude) { $spec.ExcludePattern = $filter.Exclude.ToString(); $spec.ExcludeOptions = [int]$filter.Exclude.Options }
    if ($excludePlace) { $spec.ExcludePlacePattern = $excludePlace.ToString(); $spec.ExcludePlaceOptions = [int]$excludePlace.Options }
    # 序数の IndexOf で探してよい語（判断層の判定の試作）: 文字どおりに探す・lines の照合・空でない・大文字と小文字で形の変わる文字を含まない（区別するときは何でもよい）
    $literal = $null
    if ($search.SimpleMatch -and $search.ScanMode -eq "lines" -and $word.Length -gt 0 -and
        ($caseSensitive -or ($word.ToUpperInvariant() -ceq $word -and $word.ToLowerInvariant() -ceq $word))) {
        $literal = $word
    }
    return @{ Spec = $spec; Search = $search; Filter = $filter; ExcludePlace = $excludePlace; Literal = $literal }
}

function newPocFileArrays {
    # 本文インデックスのファイルの一覧（findContentIndexFiles の hashtable）を、要求に載せる配列にする（1 回だけ作り、要求ごとに参照を渡す）
    param (
        $contentIndexFiles
    )

    $n = $contentIndexFiles.Count
    $paths = [string[]]::new($n); $roots = [string[]]::new($n); $relPaths = [string[]]::new($n); $relDirs = [string[]]::new($n); $sizes = [long[]]::new($n)
    for ($i = 0; $i -lt $n; $i++) {
        $f = $contentIndexFiles[$i]
        $paths[$i] = $f.Path; $roots[$i] = $f.Root; $relPaths[$i] = $f.RelPath; $relDirs[$i] = $f.RelDir; $sizes[$i] = [long]$f.Size
    }
    return @{ Paths = $paths; Roots = $roots; RelPaths = $relPaths; RelDirs = $relDirs; Sizes = $sizes; Files = $contentIndexFiles }
}

function newPocMatchRequest {
    param (
        [hashtable]$arrays,
        [int]$start,
        [int]$count,
        $spec,
        $rules,
        [int]$limit = -1,
        [int[]]$stop = $null
    )

    $request = New-Object TebunkoPoc.MatchRequest
    $request.Contract = [TebunkoPoc.Contract]::Version
    $request.Paths = $arrays.Paths; $request.Roots = $arrays.Roots; $request.RelPaths = $arrays.RelPaths; $request.RelDirs = $arrays.RelDirs; $request.Sizes = $arrays.Sizes
    $request.Start = $start; $request.Count = $count; $request.Spec = $spec; $request.Rules = $rules; $request.Limit = $limit; $request.Stop = $stop
    return $request
}

function newPocMatcherPool {
    # 照合のプール（今の WorkerPool。各スレッドは C# の Matcher.Run を 1 回呼ぶだけなので、関数も値も読み込まない）
    param (
        [int]$workers = (getWorkerCount)
    )

    return [WorkerPool]::new($workers, (newWorkerState @() @()), $Host, "Normal")
}

${pocMatcherScript} = 'param ($request) [TebunkoPoc.Matcher]::Run($request)'
# 照合して、その作業の行まで組み立てる（pool-build）。照合の結果（Hits を外したもの）と組み立てた行を返す
${pocMatchBuildScript} = 'param ($request, $build) $found = [TebunkoPoc.Matcher]::Run($request); if (!$found.Timeout) { $build.Hits = $found.Hits; $built = [TebunkoPoc.ExportWriter]::Build($build); $found.Hits = $null } else { $built = $null }; $found; $built'

function invokePocExport {
    # 全件の出力を C# で行う（表の分 → 溢れを照合し直して書く。今の invokeSearchExport と同じ順・同じ中身）。
    #   shown: 表の分（Hit の配列）。skip: 照合し直した結果の先頭から飛ばす件数（表の件数の上限）
    #   pool: 照合のプール（$null なら、この司令のスレッドで順に照合する）
    # 時間（全体と内訳）と件数を返す。出力先は .new に書いて置き換える
    param (
        [hashtable]$arrays,
        $tasks,
        $spec,
        $rules,
        [TebunkoPoc.Hit[]]$shown,
        [int]$skip,
        [string]$format,
        [string]$outputPath,
        [string]$bodyPath,
        $pool = $null,
        [int]$compression = 1,
        [string]$filterText = "",
        [switch]$buildInWorkers
    )

    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $stop = [int[]]::new(1)
    $newPath = "$outputPath.new"
    [void](testSearchExportIndexChanged $arrays.Files)
    $open = New-Object TebunkoPoc.ExportOpenRequest
    $open.Contract = [TebunkoPoc.Contract]::Version
    $open.Format = $format; $open.BodyPath = $bodyPath; $open.NewPath = $newPath
    $open.XlsxHeaders = [string[]]${searchExportXlsxHeaders}; $open.XlsxCompression = $compression; $open.XlsxSheetName = $script:XlsxSheetName
    $open.ObjectPlacePattern = ${objectPlacePattern}; $open.Rules = $rules
    $sink = [TebunkoPoc.ExportWriter]::Open($open)
    $matchTicks = @{ Read = 0L; Places = 0L; Regex = 0L; Total = 0L; Chars = 0L }
    $waitMs = 0.0
    $buildTicks = 0L
    try {
        $write = New-Object TebunkoPoc.ExportWriteRequest
        $write.Contract = [TebunkoPoc.Contract]::Version
        $write.Sink = $sink; $write.Stop = $stop; $write.FilterText = ""
        $write.Hits = $shown; $write.Skip = 0
        [void][TebunkoPoc.ExportWriter]::Write($write)
        $write.FilterText = $filterText
        $skipLeft = $skip
        $pending = New-Object System.Collections.Generic.Queue[hashtable]
        $next = 0
        while ($next -lt $tasks.Count -or $pending.Count -gt 0) {
            if ($pool) {
                while ($pending.Count -lt $pool.Size * 2 -and $next -lt $tasks.Count) {
                    $task = $tasks[$next]
                    $matchRequest = newPocMatchRequest $arrays $task.Start $task.Count $spec $rules -1 $stop
                    if ($buildInWorkers) {
                        $build = New-Object TebunkoPoc.ExportBuildRequest
                        $build.Contract = [TebunkoPoc.Contract]::Version
                        $build.Format = $format; $build.FilterText = $filterText; $build.ObjectPlacePattern = ${objectPlacePattern}; $build.Rules = $rules
                        $pending.Enqueue($pool.Submit(${pocMatchBuildScript}, @($matchRequest, $build)))
                    } else {
                        $pending.Enqueue($pool.Submit(${pocMatcherScript}, @($matchRequest)))
                    }
                    $next++
                }
                $w0 = $watch.Elapsed.TotalMilliseconds
                $output = @($pool.Receive($pending.Dequeue()))
                $waitMs += $watch.Elapsed.TotalMilliseconds - $w0
                $found = $output[0]
                $built = $(if ($buildInWorkers) { $output[1] } else { $null })
            } else {
                $task = $tasks[$next]
                $next++
                $found = [TebunkoPoc.Matcher]::Run((newPocMatchRequest $arrays $task.Start $task.Count $spec $rules -1 $stop))
            }
            if ($found.Timeout) { throw "照合が時間切れになりました（PoC は表の分だけで書き直す処理を持たない）" }
            $matchTicks.Read += $found.ReadTicks; $matchTicks.Places += $found.PlacesTicks; $matchTicks.Regex += $found.RegexTicks; $matchTicks.Total += $found.TotalTicks; $matchTicks.Chars += $found.ReadChars
            if ($built) {
                $writeBuilt = New-Object TebunkoPoc.ExportWriteBuiltRequest
                $writeBuilt.Contract = [TebunkoPoc.Contract]::Version
                $writeBuilt.Sink = $sink; $writeBuilt.Built = $built; $writeBuilt.Skip = $skipLeft; $writeBuilt.Stop = $stop
                $written = [TebunkoPoc.ExportWriter]::WriteBuilt($writeBuilt)
                $buildTicks += $built.BuildTicks
            } else {
                $write.Hits = $found.Hits
                $write.Skip = $skipLeft
                $written = [TebunkoPoc.ExportWriter]::Write($write)
            }
            $skipLeft -= $written.SkipUsed
        }
        $closed = [TebunkoPoc.ExportWriter]::Close($sink)
        $c0 = $watch.Elapsed.TotalMilliseconds
        if ([System.IO.File]::Exists($outputPath)) { [System.IO.File]::Replace($newPath, $outputPath, [NullString]::Value) } else { [System.IO.File]::Move($newPath, $outputPath) }
        $replaceMs = $watch.Elapsed.TotalMilliseconds - $c0
    } catch {
        [TebunkoPoc.ExportWriter]::Abort($sink)
        foreach ($p in @($newPath, $bodyPath)) { if ($p -and [System.IO.File]::Exists($p)) { [System.IO.File]::Delete($p) } }
        throw
    } finally {
        if ($bodyPath -and [System.IO.File]::Exists($bodyPath)) { [System.IO.File]::Delete($bodyPath) }
    }
    $ms = $watch.Elapsed.TotalMilliseconds
    $f = [System.Diagnostics.Stopwatch]::Frequency / 1000.0
    return [ordered]@{
        Ms = [Math]::Round($ms, 1); Written = $closed.Count; Columns = $closed.Columns; TruncatedCells = $closed.TruncatedCells; DroppedRows = $closed.DroppedRows
        # 照合の内訳は、作業ごとの時間の合計（プールのときは並べて動いた分の合計なので、全体の時間より大きくなりうる）
        MatchReadMs = [Math]::Round($matchTicks.Read / $f, 1); MatchPlacesMs = [Math]::Round($matchTicks.Places / $f, 1); MatchRegexMs = [Math]::Round($matchTicks.Regex / $f, 1)
        MatchHitMs = [Math]::Round(($matchTicks.Total - $matchTicks.Read - $matchTicks.Places - $matchTicks.Regex) / $f, 1); MatchTotalMs = [Math]::Round($matchTicks.Total / $f, 1)
        ReadMChars = [Math]::Round($matchTicks.Chars / 1e6, 1)
        BuildMs = [Math]::Round(($sink.BuildTicks + $buildTicks) / $f, 1); WriteMs = [Math]::Round($sink.WriteTicks / $f, 1); CloseMs = [Math]::Round($sink.CloseTicks / $f, 1); ReplaceMs = [Math]::Round($replaceMs, 1)
        WaitMs = [Math]::Round($waitMs, 1)
    }
}
