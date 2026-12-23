# 本物のブックの標本（tools\perf\new_book_sample.ps1 で作った <標本>\xlsx・<標本>\docx）の .xlsx を、C# の部品のブックの読み手（readNativeXlsx）で
# 1 冊ずつ読み、1 冊あたりの時間・Excel に回すブックの割合（理由ごと）・図形などの読み手が要るブックの割合を測る（perf.yml の入力 xlsx_books）。
# 図形などの読み手が要るブックは、取り込みと同じ読み手（readWorkbookObjectUnits。無い版は readXlsxObjectUnits）でも読み、その時間を足す。
# 同じ中身の .docx（<標本>\docx の同じ相対パス）があれば、C# の部品の文書の読み手（readNativeOfficeUnits）でも読み、.xlsx と .docx の時間の比を出す
# （.docx の取り込みの計測を .xlsx に置き換える見積もりに使う）。
# 読むのは 1 本のスレッドで、読み手の時間だけ（コピー・置き場への移し・まとめは入らない）。測る前に 1 冊を読んで温める（測った値には入れない）。
# 読み手が地域の設定の名前（readNativeXlsx の cultureName）を受け取る版は、取り込みと同じく画面の表示の字の型と地域の設定の名前
# （getXlsxNativeCultureName。無い版は今のカルチャの名前）で読む（字の型を選べる版は -display を付ける）。受け取らない前の版は、その版の字の型で読む。
# PC の地域の設定が日本語の既定の形でなければ全部が理由 locale で Excel に回り、測っても意味が無いので止める。字の型と地域の設定の名前は xlsx_books.json に書く。
#
#   .\tools\perf\measure_xlsx_books.ps1 -Tool <測る tebunko> -Samples <標本のフォルダ>,... -Out <結果のフォルダ>
#   -Samples … 標本のフォルダ（中に xlsx\ と、あれば docx\）。, で区切った 1 つの文字列でも渡せる（powershell.exe -File から呼ぶため）
#   -Culture … 読む間の PC の地域の設定（カルチャの名前。例 ja-JP。利用者の上書きの無い既定の形）。空なら今のまま（perf.yml は、実行機の地域の設定を ja-JP にしてから呼ぶ）
#
# C# の部品が使えない（DLL が無い・読み込めない）ときは止める。ファイルは読むだけで、標本には書かない。
# 書くもの: <Out>\xlsx_books.md（Summary の節）・<Out>\xlsx_books.json（標本ごとのまとめ。ブックの名前・中身は書かない）
param (
    [Parameter(Mandatory = $true)][string]$Tool,
    [Parameter(Mandatory = $true)][string[]]$Samples,
    [Parameter(Mandatory = $true)][string]$Out,
    [int]$Population = 54000,
    [string]$Culture = ""
)

$ErrorActionPreference = "Stop"
if ($Culture) { [System.Threading.Thread]::CurrentThread.CurrentCulture = [System.Globalization.CultureInfo]::new($Culture, $false) }
. ([WildcardPattern]::Escape("$PSScriptRoot\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\ingest_common.ps1".Replace('`', '``')))
# 読み手は、インデックス作成の読み込み口（indexer\indexer_lib.ps1。lib.ps1 も読み込む）が読み込む
$Tool = (Resolve-Path -LiteralPath $Tool).ProviderPath.TrimEnd("\")
$indexerLib = Join-Path (Split-Path -Parent (resolveTebunkoLib $Tool)) "indexer\indexer_lib.ps1"
if (!(Test-Path -LiteralPath $indexerLib)) { throw "測る tebunko に indexer\indexer_lib.ps1 がありません。" }
. ([WildcardPattern]::Escape($indexerLib.Replace('`', '``')))
assertTebunkoFunctions @("getNativeCore", "getNativeCoreStatus", "readNativeXlsx", "readNativeOfficeUnits")
$objectReader = resolveTebunkoFunction @("readWorkbookObjectUnits", "readXlsxObjectUnits")
$core = getNativeCore
if ($null -eq $core) { throw "C# の部品が使えません（$((getNativeCoreStatus).Reason)）。perf.yml の入力 native を 1 にして流してください。" }
# 取り込みと同じ字の型で読む（getXlsxReadOptions。地域の設定の名前を受け取らない前の版は、その版の字の型で読む）。
# 地域の設定の名前は、判断層の getXlsxNativeCultureName があればその名前、無い版は今のカルチャの名前
$cultureName = [System.Globalization.CultureInfo]::CurrentCulture.Name
if (Get-Command getXlsxNativeCultureName -ErrorAction SilentlyContinue) { $cultureName = getXlsxNativeCultureName ([System.Globalization.CultureInfo]::CurrentCulture) }
$readType = getXlsxReadOptions @((Get-Command readNativeXlsx).Parameters.Keys) $cultureName
$display = $readType.Display
$xlsxReadOptions = $readType.Options

function measureXlsxBook {
    # 1 冊を読み、getXlsxBookReadSummary の 1 行を返す。docx: 同じ中身の .docx のパス（無ければ空）
    param ([string]$xlsx, [string]$docx)

    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $read = readNativeXlsx $core $xlsx $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth @xlsxReadOptions
    $xlsxMs = $watch.Elapsed.TotalMilliseconds
    $objectMs = $null
    if ($read.Done -and $read.NeedsObjectReader) {
        $failures = New-Object System.Collections.Generic.List[string]
        $sizeFailures = New-Object System.Collections.Generic.List[object]
        $watch.Restart()
        [void](& $objectReader $xlsx $failures $sizeFailures)
        $objectMs = $watch.Elapsed.TotalMilliseconds
    }
    $docxMs = $null
    if ($docx -ne "" -and [System.IO.File]::Exists($docx)) {
        $watch.Restart()
        [void](readNativeOfficeUnits $core $docx "docx" $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth)
        $docxMs = $watch.Elapsed.TotalMilliseconds
    }
    return @{ XlsxMs = $xlsxMs; Done = [bool]$read.Done; Reason = [string]$read.Reason; NeedsObjectReader = [bool]$read.NeedsObjectReader
        ObjectMs = $objectMs; DocxMs = $docxMs; Cells = [long]$read.Cells }
}

$sampleDirs = @($Samples | ForEach-Object { $_.Split(",") } | Where-Object { $_.Trim() -ne "" } | ForEach-Object { (Resolve-Path -LiteralPath $_.Trim()).ProviderPath.TrimEnd("\") })
$summaries = New-Object System.Collections.Generic.List[object]
foreach ($dir in $sampleDirs) {
    $xlsxDir = Join-Path $dir "xlsx"
    $docxDir = Join-Path $dir "docx"
    if (![System.IO.Directory]::Exists($xlsxDir)) { throw "標本に xlsx のフォルダがありません: $dir" }
    $books = [string[]]@([System.IO.Directory]::GetFiles($xlsxDir, "*.xlsx", "AllDirectories") | Sort-Object)
    if ($books.Count -eq 0) { throw "標本に .xlsx がありません: $dir" }
    $docxFor = { param($path) [System.IO.Path]::ChangeExtension((Join-Path $docxDir $path.Substring($xlsxDir.Length + 1)), ".docx") }
    # 温める（DLL・読み手の初めての呼び出しの分を測った値に入れない）
    [void](measureXlsxBook $books[0] (& $docxFor $books[0]))
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($book in $books) { $rows.Add((measureXlsxBook $book (& $docxFor $book))) }
    $summary = getXlsxBookReadSummary $rows.ToArray()
    if ($display -and $summary.Done -eq 0 -and @($rows | Where-Object { $_.Reason -like "locale:*" }).Count -eq $rows.Count) {
        throw "地域の設定（$cultureName）では、C# の読み手が全部の .xlsx を Excel に回すので測れません。-Culture ja-JP を付けるか、PC の地域の設定を ja-JP にしてください。"
    }
    Write-Information -InformationAction Continue ("  {0:N0} 冊: C# で読めた {1:N0}・Excel に回す {2:N0}・図形などの読み手 {3:N0}・1 冊あたり {4:N2} ms" -f $summary.Books, $summary.Done, $summary.Rerouted, $summary.ObjectReaderBooks, $summary.PerBookMs)
    $summaries.Add($summary)
}

[void][System.IO.Directory]::CreateDirectory($Out)
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $Out "xlsx_books.md"), (formatXlsxBookReadMarkdown $summaries.ToArray() $Population), $utf8)
$json = [ordered]@{ Population = $Population; ObjectReader = $objectReader; Native = [string](getNativeCoreStatus).Reason
    Display = $display; Culture = $cultureName; Samples = $summaries.ToArray() }
[System.IO.File]::WriteAllText((Join-Path $Out "xlsx_books.json"), ($json | ConvertTo-Json -Depth 5), $utf8)
