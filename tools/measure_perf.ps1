# Office からの取り込み、Excel のブックの流れ読み、インデックス作成（pack の作成）、検索の速さ、およびその間のリソース（メモリ・CPU・スレッド・ハンドル・GC）を測る。
# GitHub Actions の perf.yml からも、手元からも使う。結果には数字だけを書き、パスやファイル名は書かない（そのまま共有できるようにするため）。
#
#   .\tools\measure_perf.ps1 -Index <TSV のインデックス> -Work <作業フォルダ> -Words <words.tsv>
#   .\tools\measure_perf.ps1 -Office <Office ファイルのフォルダ> -Work <作業フォルダ>
#   -Index・-Office・-Xlsx・-Export は、少なくとも 1 つを指定する（いくつでもよい）。指定しなかった側は測らず、result.json の Index・Search・Ingest は null になる
#   -Office   … Office からの取り込みを測る。取り込む Office ファイルのフォルダ（tools\perf\new_ingest_data.ps1 で作る）。
#                測る tebunko の scripts を写して取り込むので、利用者の設定・既定のワークスペースには触らない。Excel・Word・PowerPoint の実機が要る種類は、データにあるときだけ使う
#   -Xlsx     … Excel のブックを Office を使わずに ZIP から読む部分（readXlsxObjectUnits。シートの流れ読み）を測る、普通のブックを読む回数（既定 0 は測らない）。
#                ブックはその場で作る（tools\perf\xlsx_data.ps1）。普通のブック（シート 1 枚）を -Xlsx 回、同じシートの部品を指す <sheet> を並べたブックを 1 回読む
#   -XlsxRows・-XlsxManyRows … -Xlsx で作るブックの行の数（普通のブック／<sheet> を並べたブック）。指定しないと measure_xlsx.ps1 の既定（200000／50000）。小さくして動きの確かめに使える
#   -Export   … 検索結果をファイルに書き出す部分（invokeSearchExport。Excel ブック・CSV・TSV）を測る、形式ごとの書き出しの回数（既定 0 は測らない）。
#                測る元は、その場で作る合成のヒット（Excel・Word・複数行・タブを含むセルを混ぜる）。tools\perf\measure_export.ps1 を起動する
#   -ExportHits … -Export で書き出すヒットの件数（既定 10000）
#   -FullExport … 全件の出力（表に入らなかった分の照合し直しを含む。温まった状態）を測る、形式（Excel ブック・CSV・TSV）ごとの出力の回数（既定 0 は測らない）。-Index と一緒に指定する。
#                測る語は -FullExportWord。tools\perf\measure_full_export.ps1 を起動する
#   -FullExportWord … -FullExport で測る語の、語の表（-Words）の名前（既定「多い（行の 5%）」。perfdata の「約 100 万件当たる語」）。-WordNames の絞り込みに入っていなくてよい
#   -ShareIndex … -Index と同じ本文インデックスを、ネットワークの共有のパス（\\<ホスト名>\<共有>\store\content\<名前>。perf.yml の入力 share）で指したもの。-Index と一緒に指定する。
#                インデックス作成はローカルだけで行い、検索（語ごと）と全件の出力を、同じ引数で共有の側でも測って、ローカルとの比を result.json の Share に出す（tools\perf\share.ps1）。
#                答え（ヒット件数・全件の出力の総数）がローカルと違えば、結果を書いた後に失敗にする。速さは合否にしない
#   -Threads  … 取り込みの、Office を使わずに読むファイル（.docx・.pptx）の読み取りのスレッドの数（既定 2）
#   -Repeat   … 取り込みを測る回数（既定 3）。1 回ごとに新しいプロセス・空のワークスペースで流す（Office の起動を含む、初めての取り込みの時間）
#   -Index    … 場所ごとの TSV（取り込みの一時置き場の形。tebunko-perfdata の new_index.ps1 で作る）。
#                TSV は pack に変換され、元の TSV は削除されるので、毎回作り直したものを渡す。pack しか無いときは、作成は測らず検索だけを測る
#   -Tool     … 測る tebunko のフォルダ。既定はこのスクリプトのリポジトリ
#   -Words    … 検索する語の表（名前・語・正規表現・件数。tebunko-perfdata の words.tsv）。省略すると、ヒットしない語 1 つだけを検索する
#   -WordNames     … 測る語を、語の表の「名前」で絞る（, で区切る。例 "0 件,まれ"）。空なら全部。表に無い名前は止める
#   -WordNamesFile … -WordNames と同じ絞り込みを、名前の JSON 配列のファイルで渡す（powershell.exe -File の引数は日本語が崩れうるため、子のプロセスにはこちらで渡す）
#   -PackReused    … 本文インデックス（pack）を別の版から写して使ったことを、result.json の Run.PackReused に書く（この道具は何も判定しない。呼ぶ側が明示して渡す）
#   -Count    … 語ごとに、同じプロセスで続けて検索する回数
#   -PageHits … 「表の最初の 1 画面分」の件数（既定 50）。検索 1 回ごとに、最初の 1 件までと、この件数までの時間を測る（G1。measure_search.ps1 -PageHits）
#   -SearchLimit … 検索結果の件数の上限（既定 10000。0 は制限なし。設定 searchLimit と同じ。上限を超えた分も数える版の、全件の時間を測るときに 0 にする）
#   -Typing   … 入力しながらの検索を測る、語ごとの入力の繰り返し回数（既定 0 は測らない。1 は受け付けない）
#   -TypingIntervalMs … 入力しながらの検索の、要求の間隔（ミリ秒。既定 150。画面の入力しながらの検索の待ち時間と同じ）
#   -TypingMinLength  … 入力しながらの検索で最初に送る語の長さ（既定 3。画面と同じ。合否はこの既定で決める）
#   -Preview  … 選択行のプレビューを測る、語ごとのプレビューの数（既定 0 は測らない）。検索のヒットの先頭から順に、キャッシュ無しとキャッシュありで 1 回ずつ読む
#   -Render   … -Preview のとき、プレビューの表を画面の部品に入れて Measure・Arrange する時間も測る（画面は出さない）
#   -ReadMore … -Preview のとき、セルの数が最大だった行の表に、下へ 200 行ずつ 5 回読み足す時間も測る（Preview.Words[].ReadMore）
#   -PreviewFullRead … -Preview のとき、前の読み方（場所の一覧の控えを捨て、毎回ファイルの全体を読む）でも別のプロセスで測り、Preview.Words[].FullRead に並べる
#   -SampleMs … リソースを記録する間隔（ミリ秒）
#   -ColdCache … 検索の語ごとのプロセスで、司令のスレッドを作る直前に OS のファイルキャッシュを空にする（CI の実行機の上だけ。tools\perf\cold_cache.ps1）。
#                1 回目を「冷えた 1 回目」（Search[].Cold）、3 回目以降を「温まった 3 回目以降」（Search[].TotalMs など）に分けて出す
#                （2 回目は、1 回目に読まなかった部分がまだ冷えていることがあるので、どちらにも入れない）。-Count は 3 以上
#   -ColdMinRatio … 冷えていたと見なす線。冷えた 1 回目の「ボリュームが物理的に読んだ量 ÷ プロセスが読んだ量」がこれを下回る（か測れない）語があれば、結果を書いた後に失敗にする。
#                1 回目にプロセスが読んだ量が 1 MB 未満の語は「見分けられない」として、この判定に使わない（見分けられる語が 1 つも無ければ警告を出す）
#   -MaxGramRatio … 索引の大きさの上限（gram 索引の合計 ÷ 本文インデックスの合計。既定 1.0。設計の前提「索引は本文インデックスより大きくしない」）。0 以下は判定しない
#   -MaxIndexPeakMB・-MaxSearchPeakMB … インデックス作成のプロセス・検索のプロセス（語ごとのうち最大）のワーキングセットのピークの上限（MB）。0 以下は判定しない。
#                上限を超えた項目があれば、結果（result.json の Limits・Summary の「大きさとメモリの上限」）を書いた後に失敗にする（tools\perf\perf_limits.ps1）
#   -Label   … 結果の見出しに出す名前
#   -RunId・-Ref・-Sha・-Scale・-DataSeconds … 実行の情報（result.json と metrics.csv に書く。-DataSeconds はデータの生成にかかった秒数）
#   -PerfdataSha … データを作った tebunko-perfdata のコミット（result.json の Run.PerfdataSha に書く）
#   -Out      … 結果を書くフォルダ。既定は <Work>\result
#
# 流れ（それぞれ別のプロセスで動かし、リソースが混ざらないようにする）:
#   0. Excel の流れ読み … -Xlsx が 0 でないときだけ。tools\perf\measure_xlsx.ps1 を起動する
#   0b. 書き出し       … -Export が 0 でないときだけ。tools\perf\measure_export.ps1 を起動する
#   1. 取り込み        … tools\perf\measure_ingest.ps1（起動口の indexer.ps1 で Office ファイルを取り込む。-Repeat 回）
#   2. インデックス作成 … tools\perf\measure_index.ps1（インデクサと同じ publishIndexFolders。Office からの取り込みは含まない）
#   3. 検索            … 語ごとに tools\perf\measure_search.ps1 を起動し、同じプロセスで -Count 回続けて検索する
#   3b. 全件の出力     … -FullExport が 0 でないときだけ。tools\perf\measure_full_export.ps1 を起動する（検索の後なので、本文インデックスは温まっている）
#   3c. 共有フォルダ   … -ShareIndex のときだけ。3 と 3b を、-ShareIndex を検索先にしてもう一度行う（-ColdCache も同じに効く）
#   4. 入力しながらの検索 … -Typing が 0 でないときだけ。語ごとに tools\perf\measure_typing.ps1 を起動する
#   5. プレビュー      … -Preview が 0 でないときだけ。語ごとに tools\perf\measure_preview.ps1 を起動する
# OS のファイルキャッシュは、-ColdCache のときだけ空にする（空にしなければ、pack は作成の直後なので OS のキャッシュに載っている）。
#
# 書くもの:
#   summary.md          … 表と Mermaid のグラフ（GitHub Actions のジョブの Summary に出す）
#   result.json         … すべての数字（形式の版 Schema と実行の情報つき）
#   metrics.csv         … 1 行 1 指標の縦長の形（run_id, date, ref, sha, scale, metric, word, stat, value, unit）。後で Grafana などに入れるため
#   searches.csv        … 検索 1 回ごとの時間・ヒット件数・メモリ
#   share-searches.csv  … 共有の側の検索 1 回ごとの、searches.csv と同じ列（-ShareIndex のときだけ）
#   typing.csv          … 入力しながらの検索の、1 回の入力ごとの時間・ヒット件数・メモリ（-Typing のときだけ）
#   resource-xlsx.csv   … Excel の流れ読みのリソースの記録（-Xlsx のときだけ）
#   resource-export.csv … 書き出しのリソースの記録（-Export のときだけ）
#   resource-full-export.csv … 全件の出力のリソースの記録（-FullExport のときだけ）
#   preview.csv         … プレビュー 1 回ごとの読み込み・表を作る時間・セルの数・メモリ（-Preview のときだけ）
#   resource-ingest.csv・resource-index.csv・resource-search.csv・resource-typing.csv … リソースの記録（-SampleMs ごと。取り込みは段階が変わるたびにも記録する）
param (
    [string]$Index,
    [string]$Office,
    [int]$Xlsx = 0,
    [int]$XlsxRows,
    [int]$XlsxManyRows,
    [int]$Export = 0,
    [int]$ExportHits = 10000,
    [int]$FullExport = 0,
    [string]$FullExportWord = "多い（行の 5%）",
    [string]$ShareIndex,
    [Parameter(Mandatory = $true)][string]$Work,
    [string]$Tool = (Split-Path $PSScriptRoot -Parent),
    [string]$Words,
    [string]$WordNames = "",
    [string]$WordNamesFile = "",
    [switch]$PackReused,
    [int]$Count = 20,
    [int]$SearchLimit = 10000,
    [int]$PageHits = 50,
    [int]$Threads = 2,
    [int]$Repeat = 3,
    [int]$Typing = 0,
    [int]$TypingIntervalMs = 150,
    [int]$TypingMinLength = 3,
    [int]$Preview = 0,
    [switch]$Render,
    [switch]$ReadMore,
    [switch]$PreviewFullRead,
    [int]$SampleMs = 200,
    [switch]$ColdCache,
    [double]$ColdMinRatio = 0.5,
    [double]$MaxGramRatio = 1.0,
    [double]$MaxIndexPeakMB = 0,
    [double]$MaxSearchPeakMB = 0,
    [string]$Label = "",
    [string]$RunId = "",
    [string]$Ref = "",
    [string]$Sha = "",
    [string]$Scale = "",
    [double]$DataSeconds = -1,
    [string]$PerfdataSha = "",
    [string]$Out
)

$ErrorActionPreference = "Stop"
. ([WildcardPattern]::Escape("$PSScriptRoot\isolation\isolation_common.ps1".Replace('`', '``')))
# 書き込み先が利用者の既定のワークスペースの中なら、書く前に止める
assertToolPathsNotRealWorkspace @{ Work = $Work; Out = $Out }
# 動かす間は、使い捨ての既定のワークスペースに差し替える（子のプロセス・Runspace にも引き継がれる）。終わったら元に戻し、既定のワークスペースの前後を比べる
$workspaceGuard = startWorkspaceGuard -Prefix "tebunko-tool-ws"
try {
. ([WildcardPattern]::Escape("$PSScriptRoot\perf\perf_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\perf\ingest_common.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\perf\defender.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\perf\volume_io.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\perf\cold_cache.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\perf\perf_limits.ps1".Replace('`', '``')))
. ([WildcardPattern]::Escape("$PSScriptRoot\perf\share.ps1".Replace('`', '``')))
if (!$Index -and !$Office -and $Xlsx -le 0 -and $Export -le 0) { throw "-Index・-Office・-Xlsx・-Export の少なくとも 1 つを指定してください。" }
if ($Export -gt 0 -and $ExportHits -le 0) { throw "-ExportHits は 1 以上にしてください。" }
if ($PageHits -lt 1) { throw "-PageHits は 1 以上にしてください。" }
if ($FullExport -gt 0 -and !$Index) { throw "-FullExport は -Index と一緒に指定してください。" }
if ($ShareIndex -and !$Index) { throw "-ShareIndex は -Index と一緒に指定してください。" }
if ($Typing -eq 1) { throw "-Typing は 0 か 2 以上にしてください。" }
if ($ColdCache -and $Count -lt 3) { throw "-ColdCache は、-Count を 3 以上にしてください（1 回目が冷えた 1 回目、3 回目以降が温まった値）。" }
if ($Preview -lt 0) { throw "-Preview は 0 以上にしてください。" }
if ($Render -and $Preview -le 0) { throw "-Render は -Preview と一緒に指定してください。" }
if ($ReadMore -and $Preview -le 0) { throw "-ReadMore は -Preview と一緒に指定してください。" }
if ($PreviewFullRead -and $Preview -le 0) { throw "-PreviewFullRead は -Preview と一緒に指定してください。" }
$Tool = (Resolve-Path -LiteralPath $Tool).ProviderPath
[void](resolveTebunkoLib $Tool)
if ($Index) { $Index = (Resolve-Path -LiteralPath $Index).ProviderPath.TrimEnd("\") }
if ($Office) { $Office = (Resolve-Path -LiteralPath $Office).ProviderPath.TrimEnd("\") }
if ($ShareIndex) { $ShareIndex = (Resolve-Path -LiteralPath $ShareIndex).ProviderPath.TrimEnd("\") }
[void][System.IO.Directory]::CreateDirectory($Work)
$Work = (Resolve-Path -LiteralPath $Work).ProviderPath.TrimEnd("\")
if (!$Out) { $Out = Join-Path $Work "result" }
[void][System.IO.Directory]::CreateDirectory($Out)
$raw = Join-Path $Work "raw"
[void][System.IO.Directory]::CreateDirectory($raw)
$utf8 = New-Object System.Text.UTF8Encoding($false)
$utf8Bom = New-Object System.Text.UTF8Encoding($true)
$cores = [Environment]::ProcessorCount

# 検索する語（words.tsv の 1 行目は見出し）
$wordList = New-Object System.Collections.Generic.List[hashtable]
if (!$Index) {
    # 検索は測らない
} elseif ($Words) {
    $lines = [System.IO.File]::ReadAllLines((Resolve-Path -LiteralPath $Words).ProviderPath, [System.Text.Encoding]::UTF8)
    foreach ($line in @($lines | Select-Object -Skip 1)) {
        $f = $line.Split("`t")
        if ($f.Count -lt 3 -or $f[1] -eq "") { continue }
        # 4 列目は期待する件数（数、または "10000+" = 上限で打ち切り）。無ければ比べない
        $wordList.Add(@{ Name = $f[0]; Word = $f[1]; Regex = ($f[2] -eq "true"); Expected = $(if ($f.Count -ge 4) { $f[3].Trim() } else { "" }) })
    }
} else {
    $wordList.Add(@{ Name = "0 件"; Word = "tebunko計測用の存在しない語"; Regex = $false; Expected = "0" })
}
# 全件の出力で測る語（-WordNames の絞り込みの前の表から選ぶ）
$fullExportSpec = $null
if ($FullExport -gt 0) {
    $fullExportSpec = @($wordList | Where-Object { $_.Name -eq $FullExportWord }) | Select-Object -First 1
    if (!$fullExportSpec) { throw "全件の出力で測る語が、語の表にありません: $FullExportWord（ある名前: $(@($wordList | ForEach-Object { $_.Name }) -join ', ')）" }
}
# 測る語を名前で絞る（-WordNames か -WordNamesFile。空なら全部）
$selectedNames = @(getSelectedWordNames $WordNames $WordNamesFile)
if ($Index -and $selectedNames.Count -gt 0) {
    $known = @($wordList | ForEach-Object { $_.Name })
    $unknown = @($selectedNames | Where-Object { $known -notcontains $_ })
    if ($unknown.Count -gt 0) { throw "語の表に無い名前です: $($unknown -join ', ')（ある名前: $($known -join ', ')）" }
    $kept = @($wordList | Where-Object { $selectedNames -contains $_.Name })
    $wordList.Clear()
    foreach ($k in $kept) { $wordList.Add($k) }
}

# 子のプロセスを起動する（失敗したら止める）
function invokeChild([string]$script, [string[]]$arguments) {
    # 失敗したときは、子の出力の全部を結果の置き場（artifact に入る）に残す
    invokeChildScript (Join-Path "$PSScriptRoot\perf" $script) $arguments -failureLog (Join-Path $Out "child-failure-$([System.IO.Path]::GetFileNameWithoutExtension($script)).log")
}
function readJson([string]$path) { [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json }

# 実行の情報
$run = [ordered]@{
    RunId = $RunId; Date = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ", [System.Globalization.CultureInfo]::InvariantCulture); Ref = $Ref; Sha = $Sha; Scale = $Scale; Label = $Label
    PowerShell = $PSVersionTable.PSVersion.ToString(); OS = [Environment]::OSVersion.VersionString; Cores = $cores
    Count = $Count; PageHits = $(if ($Index) { $PageHits } else { $null }); Threads = $(if ($Office) { $Threads } else { $null }); Repeat = $(if ($Office) { $Repeat } else { $null }); DataSeconds = $(if ($DataSeconds -ge 0) { [Math]::Round($DataSeconds, 1) } else { $null })
    WordNames = $(if ($selectedNames.Count -gt 0) { $selectedNames } else { $null }); PackReused = [bool]$PackReused
    ColdCache = [bool]$ColdCache; ColdMinRatio = $(if ($ColdCache) { $ColdMinRatio } else { $null }); Share = [bool]$ShareIndex
}
$run.Office = getOfficeVersions
try { $run.Cpu = (@(Get-CimInstance Win32_Processor)[0].Name).Trim() } catch { $run.Cpu = "不明" }
try { $run.MemoryGB = [Math]::Round((Get-CimInstance Win32_ComputerSystem).TotalPhysicalMemory / 1GB, 1) } catch { $run.MemoryGB = $null }
if ($PerfdataSha) { $run.PerfdataSha = $PerfdataSha.Trim() }
try { $run.DefenderRealtime = [string](Get-MpComputerStatus -ErrorAction Stop).RealTimeProtectionEnabled } catch { $run.DefenderRealtime = "不明" }
# 作業フォルダが Defender の除外に入っているか（除外の一覧を読むのは CI の実行機の上だけ。手元では null）
# 利用者の PC の既定に近いか（リアルタイム保護・IOAV・振る舞いの監視・スクリプトの検査が有効）も、CI の実行機の上だけで読む
$defenderState = $(if (isCiRunner) { getDefenderState } else { $null })
$run.DefenderWorkExcluded = $(if ($defenderState) { testWorkExcluded $defenderState $Work } else { $null })
$run.DefenderLikeDefault = $(if ($defenderState -and $defenderState.Contains("RealTimeProtectionEnabled")) { testDefenderLikeDefault $defenderState } else { $null })

# 0. Excel の流れ読み（別のプロセス）。-Xlsx が 0 のときは測らない
$xlsxResult = $null
$xlsxRaw = $null
if ($Xlsx -gt 0) {
    Write-Host "Excel の流れ読みを測ります。"
    $xlsxJson = Join-Path $raw "xlsx.json"
    $xlsxArgs = @("-Tool", $Tool, "-Work", $Work, "-Out", $xlsxJson, "-Repeat", $Xlsx, "-SampleMs", $SampleMs)
    # 行の数の既定値は measure_xlsx.ps1 に置く。指定されたときだけ渡す
    if ($PSBoundParameters.ContainsKey("XlsxRows")) { $xlsxArgs += @("-Rows", $XlsxRows) }
    if ($PSBoundParameters.ContainsKey("XlsxManyRows")) { $xlsxArgs += @("-ManyRows", $XlsxManyRows) }
    invokeChild "measure_xlsx.ps1" $xlsxArgs
    $xlsxRaw = readJson $xlsxJson
    $normalMs = [double[]]@(@($xlsxRaw.Normal) | ForEach-Object { $_.Ms })
    $xlsxResult = [ordered]@{
        Repeat = $Xlsx; Rows = $xlsxRaw.Rows; NormalMB = $xlsxRaw.NormalMB; ManySheets = $xlsxRaw.ManySheets; ManyRows = $xlsxRaw.ManyRows; ManyMB = $xlsxRaw.ManyMB
        NormalMs = getStats $normalMs; NormalUnits = $xlsxRaw.Normal[0].Units; NormalLines = $xlsxRaw.Normal[0].Lines
        NormalFailures = (@($xlsxRaw.Normal | ForEach-Object { $_.Failures }) | Measure-Object -Maximum).Maximum
        ManyMs = [double]$xlsxRaw.Many.Ms; ManyUnits = $xlsxRaw.Many.Units; ManyLines = $xlsxRaw.Many.Lines; ManyFailures = $xlsxRaw.Many.Failures
        Resources = (getPhaseResources @($xlsxRaw.Samples) $cores); PeakWorkingSetMB = $xlsxRaw.PeakWorkingSetMB
    }
}

# 0b. 検索結果の書き出し（別のプロセス）。-Export が 0 のときは測らない
$exportResult = $null
$exportRaw = $null
if ($Export -gt 0) {
    Write-Information "検索結果の書き出しを測ります。" -InformationAction Continue
    $exportJson = Join-Path $raw "export.json"
    invokeChild "measure_export.ps1" @("-Tool", $Tool, "-Work", $Work, "-Out", $exportJson, "-Repeat", $Export, "-Hits", $ExportHits, "-SampleMs", $SampleMs)
    $exportRaw = readJson $exportJson
    $exportFormats = New-Object System.Collections.Generic.List[object]
    foreach ($f in @($exportRaw.Formats)) {
        $exportFormats.Add([ordered]@{
            Format = [string]$f.Format; SizeMB = $f.SizeMB
            Ms = getStats ([double[]]@(@($f.Runs) | ForEach-Object { $_.Ms }))
            Written = $f.Runs[0].Written
            Failures = @(@($f.Runs) | Where-Object { $_.Outcome -ne "Done" }).Count
        })
    }
    $exportResult = [ordered]@{
        Repeat = $Export; Hits = $exportRaw.Hits; Formats = $exportFormats.ToArray()
        Resources = (getPhaseResources @($exportRaw.Samples) $cores); PeakWorkingSetMB = $exportRaw.PeakWorkingSetMB
    }
}

# 1. Office からの取り込み（1 回ごとに別のプロセス）
$ingestResult = $null
$ingestRuns = New-Object System.Collections.Generic.List[object]
if ($Office) {
    for ($i = 1; $i -le $Repeat; $i++) {
        Write-Host "取り込みを測ります（$i / $Repeat 回目）。"
        $ingestJson = Join-Path $raw "ingest-$i.json"
        invokeChild "measure_ingest.ps1" @("-Tool", $Tool, "-Data", $Office, "-Work", $Work, "-Out", $ingestJson, "-Threads", $Threads, "-SampleMs", $SampleMs)
        $ingestRuns.Add((readJson $ingestJson))
    }
    $ingestResult = newIngestResult $ingestRuns.ToArray()
}

# 2. インデックス作成
$indexResult = $null
$indexSamples = @()
if ($Index) {
    Write-Host "インデックス作成を測ります。"
    $indexJson = Join-Path $raw "index.json"
    invokeChild "measure_index.ps1" @("-Tool", $Tool, "-Index", $Index, "-Work", $Work, "-Out", $indexJson, "-SampleMs", $SampleMs)
    $indexRaw = readJson $indexJson
    $indexSamples = @($indexRaw.Samples)
    $indexResult = [ordered]@{ Pack = $indexRaw.Pack; Gram = $indexRaw.Gram; ContentMB = $indexRaw.ContentMB; ContentBytes = $indexRaw.ContentBytes; Resources = (getPhaseResources $indexSamples $cores); PeakWorkingSetMB = $indexRaw.PeakWorkingSetMB }
    # 冷えた 1 回目を測るときは、インデックス作成の書き出しの後始末や Defender の走査が検索の読みに混ざらないよう、置き場のボリュームの読みが落ち着くまで待つ
    if ($ColdCache) { $run.IndexSettle = waitVolumeQuiet (getVolumeName $Index) }
}

# 3. 検索（語ごとに別のプロセス）
# 値の無い（$null の）記録は除く。service の流れでは、lib.ps1 の読み込みの時間を検索ごとには測れない
function valuesOf($rows, [string]$key) {
    return , [double[]]@($rows | ForEach-Object { $_.$key } | Where-Object { $null -ne $_ })
}
$search = New-Object System.Collections.Generic.List[object]
$searchRaw = New-Object System.Collections.Generic.List[object]
for ($w = 0; $w -lt $wordList.Count; $w++) {
    $spec = $wordList[$w]
    Write-Host "検索を測ります（$($spec.Name)）。"
    $wordFile = Join-Path $raw "word-$w.json"
    [System.IO.File]::WriteAllText($wordFile, ([pscustomobject]$spec | ConvertTo-Json), $utf8)
    $searchJson = Join-Path $raw "search-$w.json"
    $searchArgs = @("-Tool", $Tool, "-Index", $Index, "-WordFile", $wordFile, "-Count", $Count, "-Limit", $SearchLimit, "-PageHits", $PageHits, "-Out", $searchJson, "-SampleMs", $SampleMs)
    if ($ColdCache) { $searchArgs += "-ColdCache" }
    invokeChild "measure_search.ps1" $searchArgs
    $r = readJson $searchJson
    $searchRaw.Add($r)
    $rows = @($r.Searches)
    # 冷えた 1 回目を測るときは、時間の統計を温まった 3 回目以降だけで作り、1 回目は Cold に分ける
    $statRows = $rows
    $cold = $null
    if ($ColdCache) {
        # 温まった値は 3 回目以降から作る（2 回目は、1 回目に読まなかった部分がまだ冷えていることがある）
        $statRows = @($rows | Select-Object -Skip 2)
        $cold = newColdResult $rows[0] $statRows $ColdMinRatio
    }
    $n = [double[]]@($rows | ForEach-Object { $_.N })
    $ws = [double[]]@($rows | ForEach-Object { $_.WorkingSetMB })
    $slope = getSlope $n $ws
    $res = @(getPhaseResources @($r.Samples) $cores | Where-Object { $_.Phase -eq "検索" })
    $search.Add([ordered]@{
        Name = $r.Name; Regex = [bool]$r.Regex; Mode = [string]$r.Mode; Hits = $rows[0].Hits; Truncated = [bool]$rows[0].Truncated
        Route = [string]$rows[0].Route; RouteCounts = (getRouteCounts $rows); Native = [string]$r.Native; PacksBeforeNarrow = $rows[0].PacksBeforeNarrow; PacksAfterNarrow = $rows[0].PacksAfterNarrow; HitPacks = $rows[0].HitPacks; GramRecords = $rows[0].GramRecords
        FirstProcessReadBytes = $rows[0].ProcessReadBytes; ProcessReadBytes = getStats (valuesOf $statRows "ProcessReadBytes")
        Expected = [string]$spec.Expected; ExpectationProblems = @(getSearchExpectationProblems ([string]$r.Name) ([string]$spec.Expected) $rows $SearchLimit)
        ExpectationWarnings = @(getSearchExpectationWarnings ([string]$r.Name) $rows ([string]$spec.Expected)); NarrowRatio = (getSearchNarrowRatio $rows[0])
        Runs = $rows.Count; FirstShownMs = $rows[0].ShownMs; FirstVolumeReadBytes = $rows[0].VolumeReadBytes
        TotalMs = getStats (valuesOf $statRows "TotalMs")
        ShownMs = getStats (valuesOf $statRows "ShownMs")
        FirstHitMs = getStats (valuesOf $statRows "FirstHitMs"); PageMs = getStats (valuesOf $statRows "PageMs")
        FirstFirstHitMs = $rows[0].FirstHitMs; FirstPageMs = $rows[0].PageMs; FirstTotalMs = $rows[0].TotalMs
        HitTotal = $rows[0].HitTotal
        LoadMs = getStats (valuesOf $statRows "LoadMs")
        ListMs = getStats (valuesOf $statRows "ListMs")
        MatchMs = getStats (valuesOf $statRows "MatchMs")
        Cold = $cold
        WorkingSetFirstMB = $ws[0]; WorkingSetLastMB = $ws[$ws.Count - 1]; WorkingSetMaxMB = ($ws | Measure-Object -Maximum).Maximum
        WorkingSetPer10MB = $(if ($null -ne $slope) { [Math]::Round($slope * 10, 2) } else { $null })
        HandlesFirst = $rows[0].Handles; HandlesLast = $rows[$rows.Count - 1].Handles
        ThreadsMax = ($rows | Measure-Object Threads -Maximum).Maximum
        CpuSeconds = $(if ($res.Count) { $res[0].CpuSeconds } else { $null })
        Gc0 = $(if ($res.Count) { $res[0].Gc0 } else { $null }); Gc1 = $(if ($res.Count) { $res[0].Gc1 } else { $null }); Gc2 = $(if ($res.Count) { $res[0].Gc2 } else { $null })
        PeakWorkingSetMB = $r.PeakWorkingSetMB
    })
}

# 3b. 全件の出力（別のプロセス）。-FullExport が 0 のときは測らない
$fullExportResult = $null
$fullExportRaw = $null
$fullExportProblems = @()
if ($fullExportSpec) {
    Write-Information "全件の出力を測ります（$($fullExportSpec.Name)）。" -InformationAction Continue
    $fullWordFile = Join-Path $raw "full-export-word.json"
    [System.IO.File]::WriteAllText($fullWordFile, ([pscustomobject]$fullExportSpec | ConvertTo-Json), $utf8)
    $fullExportJson = Join-Path $raw "full-export.json"
    invokeChild "measure_full_export.ps1" @("-Tool", $Tool, "-Index", $Index, "-WordFile", $fullWordFile, "-Work", $Work, "-Out", $fullExportJson, "-Repeat", $FullExport, "-Limit", $SearchLimit, "-SampleMs", $SampleMs)
    $fullExportRaw = readJson $fullExportJson
    $fullExportResult = newFullExportResult $fullExportRaw
    $fullExportResult.Resources = getPhaseResources @($fullExportRaw.Samples) $cores
    $fullExportProblems = @(getFullExportProblems $fullExportRaw)
    $fullExportResult.Problems = $fullExportProblems
}

# 3c. 共有フォルダ（語ごと・全件の出力とも別のプロセス）。-ShareIndex が無いときは測らない
$shareResult = $null
$shareSearchRaw = New-Object System.Collections.Generic.List[object]
if ($ShareIndex) {
    $shareWords = New-Object System.Collections.Generic.List[object]
    for ($w = 0; $w -lt $wordList.Count; $w++) {
        Write-Information "共有フォルダの検索を測ります（$($wordList[$w].Name)）。" -InformationAction Continue
        $shareJson = Join-Path $raw "share-search-$w.json"
        $shareArgs = @("-Tool", $Tool, "-Index", $ShareIndex, "-WordFile", (Join-Path $raw "word-$w.json"), "-Count", $Count, "-Limit", $SearchLimit, "-PageHits", $PageHits, "-Out", $shareJson, "-SampleMs", $SampleMs)
        if ($ColdCache) { $shareArgs += "-ColdCache" }
        invokeChild "measure_search.ps1" $shareArgs
        $r = readJson $shareJson
        $shareSearchRaw.Add($r)
        $shareWords.Add((newShareSearchResult $searchRaw[$w] $r ([bool]$ColdCache) $ColdMinRatio))
    }
    $shareFullExport = $null
    $shareFullExportProblems = @()
    if ($fullExportSpec) {
        Write-Information "共有フォルダの全件の出力を測ります（$($fullExportSpec.Name)）。" -InformationAction Continue
        $shareFullJson = Join-Path $raw "share-full-export.json"
        invokeChild "measure_full_export.ps1" @("-Tool", $Tool, "-Index", $ShareIndex, "-WordFile", $fullWordFile, "-Work", $Work, "-Out", $shareFullJson, "-Repeat", $FullExport, "-Limit", $SearchLimit, "-SampleMs", $SampleMs)
        $shareFullRaw = readJson $shareFullJson
        $shareFullExport = newShareFullExportResult $fullExportResult (newFullExportResult $shareFullRaw)
        $shareFullExportProblems = @(getFullExportProblems $shareFullRaw)
    }
    $shareResult = [ordered]@{ Words = $shareWords.ToArray(); FullExport = $shareFullExport }
    $shareResult.Problems = @(getShareProblems $shareResult.Words $shareFullExport $shareFullExportProblems)
}

# 4. 入力しながらの検索（語ごとに別のプロセス）。-Index が無い・-Typing が 0 のときは測らない
$typingWords = New-Object System.Collections.Generic.List[object]
$typingRaw = New-Object System.Collections.Generic.List[object]
if ($Index -and $Typing -gt 0) {
    for ($w = 0; $w -lt $wordList.Count; $w++) {
        $spec = $wordList[$w]
        Write-Host "入力しながらの検索を測ります（$($spec.Name)）。"
        $wordFile = Join-Path $raw "typing-word-$w.json"
        [System.IO.File]::WriteAllText($wordFile, ([pscustomobject]$spec | ConvertTo-Json), $utf8)
        $typingJson = Join-Path $raw "typing-$w.json"
        $typingArgs = @("-Tool", $Tool, "-Index", $Index, "-WordFile", $wordFile, "-Count", $Typing, "-IntervalMs", $TypingIntervalMs,
            "-MinLength", $TypingMinLength, "-Work", $Work, "-Out", $typingJson, "-SampleMs", $SampleMs)
        invokeChild "measure_typing.ps1" $typingArgs
        $r = readJson $typingJson
        $typingRaw.Add($r)
        $res = @(getPhaseResources @($r.Samples) $cores | Where-Object { $_.Phase -eq "入力しながらの検索" })
        $entry = newTypingWordResult -name $r.Name -regex ([bool]$r.Regex) -steps ([int]$r.Steps) -attempts @($r.Attempts) -skipped $r.Skipped `
            -workingSetMaxMB $(if ($r.Attempts.Count) { ($r.Attempts | Measure-Object WorkingSetMB -Maximum).Maximum } else { $null }) `
            -cpuSeconds $(if ($res.Count) { $res[0].CpuSeconds } else { $null }) -gc0 $(if ($res.Count) { $res[0].Gc0 } else { $null }) `
            -gc1 $(if ($res.Count) { $res[0].Gc1 } else { $null }) -gc2 $(if ($res.Count) { $res[0].Gc2 } else { $null }) -peakWorkingSetMB $r.PeakWorkingSetMB
        $typingWords.Add($entry)
    }
}

# 5. プレビュー（語ごとに別のプロセス）。-Index が無い・-Preview が 0 のときは測らない。検索でヒットが無かった語は測れないので飛ばす
$previewWords = New-Object System.Collections.Generic.List[object]
$previewSkipped = New-Object System.Collections.Generic.List[string]
$previewRaw = New-Object System.Collections.Generic.List[object]
if ($Index -and $Preview -gt 0) {
    for ($w = 0; $w -lt $wordList.Count; $w++) {
        $spec = $wordList[$w]
        if ([int]$search[$w].Hits -le 0) { $previewSkipped.Add([string]$spec.Name); continue }
        Write-Host "プレビューを測ります（$($spec.Name)）。"
        $wordFile = Join-Path $raw "preview-word-$w.json"
        [System.IO.File]::WriteAllText($wordFile, ([pscustomobject]$spec | ConvertTo-Json), $utf8)
        $previewJson = Join-Path $raw "preview-$w.json"
        $previewArgs = @("-Tool", $Tool, "-Index", $Index, "-WordFile", $wordFile, "-Count", $Preview, "-Out", $previewJson, "-SampleMs", $SampleMs)
        if ($Render) { $previewArgs += "-Render" }
        if ($ReadMore) { $previewArgs += "-ReadMore" }
        invokeChild "measure_preview.ps1" $previewArgs
        $r = readJson $previewJson
        $previewRaw.Add($r)
        $entry = newPreviewResult $r
        if ($PreviewFullRead) {
            # 前の読み方（毎回ファイルの全体を読む）でも、同じ選択を別のプロセスで測る
            Write-Host "プレビューを前の読み方（全部読む）でも測ります（$($spec.Name)）。"
            $fullJson = Join-Path $raw "preview-full-$w.json"
            $fullArgs = @("-Tool", $Tool, "-Index", $Index, "-WordFile", $wordFile, "-Count", $Preview, "-Out", $fullJson, "-SampleMs", $SampleMs, "-FullRead")
            invokeChild "measure_preview.ps1" $fullArgs
            $entry["FullRead"] = newPreviewResult (readJson $fullJson)
        }
        $previewWords.Add($entry)
    }
}

# result.json（形式の版 9。版 9 で Search[].GramRecords（行まで引いた候補の記録の数）と、FullExport・Share（共有フォルダ）・Run.Share と、Run.PageHits・Search[] の FirstHitMs・PageMs・FirstFirstHitMs・FirstPageMs・FirstTotalMs（最初の 1 件・最初の 1 画面分）と、Limits（大きさとメモリの上限）・Index.ContentBytes・Index.ContentMB・Index.Gram.Bytes を足した。版 8 で Search[] の Packs・AllPacks・GramUsed を PacksAfterNarrow・PacksBeforeNarrow・Route・RouteCounts に改め、HitPacks・ProcessReadBytes・FirstProcessReadBytes・Expected・ExpectationProblems・ExpectationWarnings・NarrowRatio を足した。版 7 で Search[].Cold・FirstVolumeReadBytes を足し、-ColdCache のときは Search[] の時間の統計を 3 回目以降だけで作るようにした。版 6 で Index.Gram と Search[].AllPacks・GramUsed・Runs・FirstShownMs を足し、版 2 で Preview を足し、版 3 で Preview.Words[].FullRead・ReadTextCallsUncached を足し、版 4 で Preview.Words[].BuildFirstMs・BuildRestMs と Render.FirstMs・RestMs を足し、版 5 で Preview.Words[].CreatedCells・ReadMore と Render.Elements・ScrollMs・RenderRetainedMB を足した。版 5 までの Search は gram 索引なしの数字）
$run.SearchMode = (@($search | ForEach-Object { $_.Mode } | Select-Object -Unique) -join ",")
# 大きさとメモリのピークを上限と比べる（-Index が無いときは測っていないので出さない）
$limits = $(if ($Index) { getPerfLimitResult $indexResult $search.ToArray() $MaxGramRatio $MaxIndexPeakMB $MaxSearchPeakMB } else { $null })
$result = [ordered]@{ Schema = 10; Run = $run; Index = $indexResult; Search = $(if ($Index) { $search.ToArray() } else { $null }); Ingest = $ingestResult; Xlsx = $xlsxResult; Export = $exportResult; FullExport = $fullExportResult; Limits = $limits; Share = $shareResult
    Preview = $(if ($Index -and $Preview -gt 0) { [ordered]@{ Count = $Preview; Render = [bool]$Render; Words = $previewWords.ToArray(); Skipped = $previewSkipped.ToArray() } } else { $null })
    Typing = $(if ($Index -and $Typing -gt 0) { [ordered]@{
        Mode = [string]$typingRaw[0].Mode; Count = $Typing; IntervalMs = $TypingIntervalMs; MinLength = $TypingMinLength
        Words = $typingWords.ToArray()
    } } else { $null })
}
[System.IO.File]::WriteAllText((Join-Path $Out "result.json"), ($result | ConvertTo-Json -Depth 6), $utf8)

# metrics.csv（1 行 1 指標）
$metrics = New-Object System.Collections.Generic.List[object]
function addMetric([string]$metric, [string]$word, [string]$stat, $value, [string]$unit) {
    if ($null -eq $value) { return }
    $metrics.Add([pscustomobject][ordered]@{ run_id = $RunId; date = $run.Date; ref = $Ref; sha = $Sha; scale = $Scale
        metric = $metric; word = $word; stat = $stat; value = (formatPerfNumber ([double]$value)); unit = $unit })
}
addMetric "data_seconds" "" "value" $run.DataSeconds "s"
if ($xlsxResult) {
    foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric "xlsx_normal_ms" "" $stat.ToLower() $xlsxResult.NormalMs[$stat] "ms" }
    addMetric "xlsx_normal_units" "" "value" $xlsxResult.NormalUnits "count"
    addMetric "xlsx_many_ms" "" "value" $xlsxResult.ManyMs "ms"
    addMetric "xlsx_many_units" "" "value" $xlsxResult.ManyUnits "count"
    addMetric "xlsx_normal_failures" "" "max" $xlsxResult.NormalFailures "count"
    addMetric "xlsx_many_failures" "" "value" $xlsxResult.ManyFailures "count"
    $xlsxPhases = @($xlsxResult.Resources | Where-Object { $_.Phase -eq "同じ部品を指すブック" })
    if ($xlsxPhases.Count) { addMetric "xlsx_many_working_set_mb" "" "max" $xlsxPhases[0].WorkingSetMaxMB "MB" }
    addMetric "xlsx_peak_working_set_mb" "" "max" $xlsxResult.PeakWorkingSetMB "MB"
}
if ($exportResult) {
    foreach ($f in $exportResult.Formats) {
        foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric "export_$($f.Format)_ms" "" $stat.ToLower() $f.Ms[$stat] "ms" }
        addMetric "export_$($f.Format)_written" "" "value" $f.Written "count"
        addMetric "export_$($f.Format)_failures" "" "max" $f.Failures "count"
        addMetric "export_$($f.Format)_size_mb" "" "value" $f.SizeMB "MB"
    }
    addMetric "export_peak_working_set_mb" "" "max" $exportResult.PeakWorkingSetMB "MB"
}
if ($fullExportResult) {
    foreach ($f in $fullExportResult.Formats) {
        foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric "full_export_$($f.Format)_ms" $fullExportResult.Name $stat.ToLower() $f.Ms[$stat] "ms" }
        addMetric "full_export_$($f.Format)_ms" $fullExportResult.Name "first" $f.FirstMs "ms"
        addMetric "full_export_$($f.Format)_written" $fullExportResult.Name "value" $f.Written "count"
        addMetric "full_export_$($f.Format)_failures" $fullExportResult.Name "max" $f.Failures "count"
        addMetric "full_export_$($f.Format)_size_mb" $fullExportResult.Name "value" $f.SizeMB "MB"
    }
    addMetric "full_export_hit_total" $fullExportResult.Name "value" $fullExportResult.HitTotal "count"
    addMetric "full_export_problems" $fullExportResult.Name "value" @($fullExportResult.Problems).Count "count"
    addMetric "full_export_peak_working_set_mb" $fullExportResult.Name "max" $fullExportResult.PeakWorkingSetMB "MB"
}
if ($shareResult) {
    # 共有の側の値と、共有 ÷ ローカルの比（ローカルの値は search_*・full_export_* にある）
    foreach ($sw in $shareResult.Words) {
        foreach ($part in @(@("shown", $sw.FirstShownMs, $sw.SecondShownMs), @("total", $sw.FirstTotalMs, $sw.SecondTotalMs))) {
            addMetric "share_search_$($part[0])_ms" $sw.Name "first" $part[1].Share "ms"
            addMetric "share_search_$($part[0])_ms" $sw.Name "second" $part[2].Share "ms"
            addMetric "share_search_$($part[0])_ratio" $sw.Name "first" $part[1].Ratio "ratio"
            addMetric "share_search_$($part[0])_ratio" $sw.Name "second" $part[2].Ratio "ratio"
        }
        addMetric "share_search_hits" $sw.Name "value" $sw.ShareHits "count"
        if ($sw.ShareCold) { addMetric "share_search_cold_ratio" $sw.Name "value" $sw.ShareCold.ColdRatio "ratio" }
    }
    if ($shareResult.FullExport) {
        foreach ($f in $shareResult.FullExport.Formats) {
            addMetric "share_full_export_$($f.Format)_ms" $shareResult.FullExport.Name "median" $f.Ms.Share "ms"
            addMetric "share_full_export_$($f.Format)_ms" $shareResult.FullExport.Name "first" $f.FirstMs.Share "ms"
            addMetric "share_full_export_$($f.Format)_ratio" $shareResult.FullExport.Name "median" $f.Ms.Ratio "ratio"
            addMetric "share_full_export_$($f.Format)_ratio" $shareResult.FullExport.Name "first" $f.FirstMs.Ratio "ratio"
        }
    }
    addMetric "share_problems" "" "value" @($shareResult.Problems).Count "count"
}
if ($ingestResult) {
    addMetric "ingest_files" "" "value" $ingestResult.Total "count"
    addMetric "ingest_failed" "" "max" $ingestResult.Failed "count"
    foreach ($stat in @("Min", "Median", "Mean", "Max")) {
        addMetric "ingest_seconds" "" $stat.ToLower() $ingestResult.Seconds[$stat] "s"
        addMetric "ingest_per_file_ms" "" $stat.ToLower() $ingestResult.PerFileMs[$stat] "ms"
        foreach ($ph in $ingestResult.PhaseSeconds) { addMetric "ingest_phase_seconds" $ph.Phase $stat.ToLower() $ph.Stats[$stat] "s" }
    }
    # メモリ: プロセスのワーキングセットのピーク（全回の最大）と、全体の時間が中央値の回の段階ごとの最大（取り込みの段階の値が読み手の分）
    addMetric "ingest_peak_working_set_mb" "" "max" $ingestResult.PeakWorkingSetMB "MB"
    foreach ($p in @($ingestResult.Resources)) { addMetric "ingest_phase_working_set_max_mb" $p.Phase "max" $p.WorkingSetMaxMB "MB" }
}
if ($indexResult -and $indexResult.Pack) {
    addMetric "index_seconds" "" "value" $indexResult.Pack.Seconds "s"
    addMetric "index_books" "" "value" $indexResult.Pack.Books "count"
    addMetric "index_tsv_mb" "" "value" $indexResult.Pack.TsvMB "MB"
    addMetric "index_pack_mb" "" "value" $indexResult.Pack.PackMB "MB"
}
if ($indexResult -and $indexResult.Gram -and !$indexResult.Gram.Skipped) {
    addMetric "gram_seconds" "" "value" $indexResult.Gram.Seconds "s"
    addMetric "gram_files" "" "value" $indexResult.Gram.Files "count"
    addMetric "gram_mb" "" "value" $indexResult.Gram.MB "MB"
    addMetric "gram_failed" "" "max" $indexResult.Gram.Failed "count"
    if ($null -ne $indexResult.Gram.PeakWorkingSetMB) {
        addMetric "gram_peak_working_set_mb" "" "max" $indexResult.Gram.PeakWorkingSetMB "MB"
    }
}
if ($limits) {
    addMetric "content_index_mb" "" "value" $limits.ContentMB "MB"
    addMetric "gram_content_ratio" "" "value" $limits.GramRatio "ratio"
    addMetric "index_peak_working_set_mb" "" "max" $limits.IndexPeakWorkingSetMB "MB"
    addMetric "search_peak_working_set_mb" "" "max" $limits.SearchPeakWorkingSetMB "MB"
    addMetric "limit_problems" "" "value" @($limits.Problems).Count "count"
}
$packPhase = @($(if ($indexResult) { $indexResult.Resources }) | Where-Object { $_.Phase -eq "pack の作成" })
if ($packPhase.Count) {
    addMetric "index_cpu_seconds" "" "value" $packPhase[0].CpuSeconds "s"
    addMetric "index_cpu_percent" "" "value" $packPhase[0].CpuPercent "%"
    addMetric "index_working_set_mb" "" "max" $packPhase[0].WorkingSetMaxMB "MB"
    addMetric "index_managed_mb" "" "max" $packPhase[0].ManagedMaxMB "MB"
    addMetric "index_gc2" "" "value" $packPhase[0].Gc2 "count"
}
foreach ($s in $search) {
    foreach ($part in @(@("search_total_ms", $s.TotalMs), @("search_load_ms", $s.LoadMs), @("search_list_ms", $s.ListMs), @("search_match_ms", $s.MatchMs))) {
        if ($null -eq $part[1]) { continue }
        foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric $part[0] $s.Name $stat.ToLower() $part[1][$stat] "ms" }
    }
    addMetric "search_hits" $s.Name "value" $s.Hits "count"
    if ($s.Cold) {
        addMetric "search_cold_total_ms" $s.Name "value" $s.Cold.TotalMs "ms"
        addMetric "search_cold_shown_ms" $s.Name "value" $s.Cold.ShownMs "ms"
        addMetric "search_cold_volume_read_bytes" $s.Name "value" $s.Cold.VolumeReadBytes "bytes"
        addMetric "search_cold_process_read_bytes" $s.Name "value" $s.Cold.ProcessReadBytes "bytes"
        addMetric "search_cold_ratio" $s.Name "value" $s.Cold.ColdRatio "ratio"
        addMetric "search_warm_ratio" $s.Name "median" $s.Cold.WarmRatioMedian "ratio"
    }
    addMetric "search_packs_before_narrow" $s.Name "value" $s.PacksBeforeNarrow "count"
    addMetric "search_packs_after_narrow" $s.Name "value" $s.PacksAfterNarrow "count"
    addMetric "search_hit_packs" $s.Name "value" $s.HitPacks "count"
    foreach ($route in $s.RouteCounts.Keys) { addMetric "search_route_$route" $s.Name "value" $s.RouteCounts[$route] "count" }
    addMetric "search_process_read_bytes" $s.Name "first" $s.FirstProcessReadBytes "bytes"
    if ($s.ProcessReadBytes) { addMetric "search_process_read_bytes" $s.Name "median" $s.ProcessReadBytes.Median "bytes" }
    addMetric "search_expectation_problems" $s.Name "value" @($s.ExpectationProblems).Count "count"
    addMetric "search_expectation_warnings" $s.Name "value" @($s.ExpectationWarnings).Count "count"
    addMetric "search_narrow_ratio" $s.Name "value" $s.NarrowRatio "ratio"
    addMetric "search_first_shown_ms" $s.Name "value" $s.FirstShownMs "ms"
    foreach ($part in @(@("search_first_hit_ms", $s.FirstHitMs, $s.FirstFirstHitMs), @("search_page_ms", $s.PageMs, $s.FirstPageMs))) {
        addMetric $part[0] $s.Name "first" $part[2] "ms"
        if ($null -eq $part[1]) { continue }
        foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric $part[0] $s.Name $stat.ToLower() $part[1][$stat] "ms" }
    }
    addMetric "search_working_set_mb" $s.Name "max" $s.WorkingSetMaxMB "MB"
    addMetric "search_working_set_per10_mb" $s.Name "value" $s.WorkingSetPer10MB "MB"
    addMetric "search_handles" $s.Name "last" $s.HandlesLast "count"
    addMetric "search_cpu_seconds" $s.Name "value" $s.CpuSeconds "s"
    addMetric "search_gc2" $s.Name "value" $s.Gc2 "count"
}
foreach ($t in $typingWords) {
    if ($t.Skipped) { continue }
    foreach ($part in @(@("typing_first_hit_ms", $t.FirstHitMs), @("typing_finish_ms", $t.FinishMs), @("typing_wait_prev_ms", $t.WaitPrevMs),
        @("typing_interval_ms", $t.IntervalMs), @("typing_lag_ms", $t.LagMs), @("typing_request_ms", $t.RequestMs))) {
        if ($null -eq $part[1]) { continue }
        foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric $part[0] $t.Name $stat.ToLower() $part[1][$stat] "ms" }
    }
    addMetric "typing_hits" $t.Name "value" $t.Hits "count"
}
foreach ($p in $previewWords) {
    foreach ($part in @(@("preview_read_uncached_ms", $p.ReadUncachedMs), @("preview_read_cached_ms", $p.ReadCachedMs), @("preview_build_ms", $p.BuildMs))) {
        if ($null -eq $part[1]) { continue }
        foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric $part[0] $p.Name $stat.ToLower() $part[1][$stat] "ms" }
    }
    addMetric "preview_build_first_ms" $p.Name "value" $p.BuildFirstMs "ms"
    if ($null -ne $p.BuildRestMs) { foreach ($stat in @("Median", "Max")) { addMetric "preview_build_rest_ms" $p.Name $stat.ToLower() $p.BuildRestMs[$stat] "ms" } }
    if ($null -ne $p.Cells) { addMetric "preview_cells" $p.Name "max" $p.Cells["Max"] "count" }
    if ($null -ne $p.CreatedCells) { addMetric "preview_created_cells" $p.Name "max" $p.CreatedCells["Max"] "count" }
    if ($null -ne $p.ReadMore) {
        foreach ($stat in @("Median", "Max")) { addMetric "preview_read_more_ms" $p.Name $stat.ToLower() $p.ReadMore.ReadMs[$stat] "ms" }
        foreach ($stat in @("Median", "Max")) { addMetric "preview_read_more_cells_ms" $p.Name $stat.ToLower() $p.ReadMore.CellsMs[$stat] "ms" }
    }
    addMetric "preview_file_mb" $p.Name "max" $p.FileMBMax "MB"
    addMetric "preview_retained_per_preview_mb" $p.Name "value" $p.RetainedPerPreviewMB "MB"
    addMetric "preview_working_set_after_gc_mb" $p.Name "value" $p.WorkingSetAfterGcMB "MB"
    addMetric "preview_cache_drop_mb" $p.Name "value" $p.CacheDropMB "MB"
    addMetric "preview_retained_mb" $p.Name "value" $p.RetainedManagedMB "MB"
    if ($null -ne $p.FullRead) {
        foreach ($stat in @("Min", "Median", "Mean", "Max")) { addMetric "preview_full_read_uncached_ms" $p.Name $stat.ToLower() $p.FullRead.ReadUncachedMs[$stat] "ms" }
        addMetric "preview_full_read_retained_mb" $p.Name "value" $p.FullRead.RetainedManagedMB "MB"
        addMetric "preview_full_read_working_set_after_preview_mb" $p.Name "value" $p.FullRead.WorkingSetAfterPreviewMB "MB"
    }
    if ($null -ne $p.Render) {
        addMetric "preview_render_first_ms" $p.Name "value" $p.Render.FirstMs "ms"
        if ($null -ne $p.Render.RestMs) { foreach ($stat in @("Median", "Max")) { addMetric "preview_render_rest_ms" $p.Name $stat.ToLower() $p.Render.RestMs[$stat] "ms" } }
        addMetric "preview_render_cells" $p.Name "value" $p.Render.Cells "count"
        addMetric "preview_render_rows" $p.Name "value" $p.Render.Rows "count"
        addMetric "preview_render_elements" $p.Name "value" $p.Render.Elements "count"
        addMetric "preview_render_scroll_ms" $p.Name "value" $p.Render.ScrollMs "ms"
        addMetric "preview_render_hscroll_ms" $p.Name "value" $p.Render.HScrollMs "ms"
        addMetric "preview_render_hscroll_changes" $p.Name "value" $p.Render.HScrollChanges "count"
        addMetric "preview_render_retained_mb" $p.Name "value" $p.Render.RenderRetainedMB "MB"
    }
}
[System.IO.File]::WriteAllLines((Join-Path $Out "metrics.csv"), [string[]]@($metrics | ConvertTo-Csv -NoTypeInformation), $utf8Bom)

# searches.csv・resource-*.csv
if ($xlsxRaw) {
    [System.IO.File]::WriteAllLines((Join-Path $Out "resource-xlsx.csv"), [string[]]@(@($xlsxRaw.Samples) | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}
if ($fullExportRaw) {
    [System.IO.File]::WriteAllLines((Join-Path $Out "resource-full-export.csv"), [string[]]@(@($fullExportRaw.Samples) | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}
if ($exportRaw) {
    [System.IO.File]::WriteAllLines((Join-Path $Out "resource-export.csv"), [string[]]@(@($exportRaw.Samples) | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}
if ($ingestRuns.Count) {
    $ingestSampleRows = for ($i = 0; $i -lt $ingestRuns.Count; $i++) { foreach ($sm in @($ingestRuns[$i].Samples)) { $o = [ordered]@{ Run = $i + 1 }; foreach ($p in $sm.PSObject.Properties) { $o[$p.Name] = $p.Value }; [pscustomobject]$o } }
    [System.IO.File]::WriteAllLines((Join-Path $Out "resource-ingest.csv"), [string[]]@($ingestSampleRows | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}
if ($Index) {
$searchRows = foreach ($r in $searchRaw) { foreach ($row in @($r.Searches)) { $o = [ordered]@{ Word = $r.Name }; foreach ($p in $row.PSObject.Properties) { $o[$p.Name] = $p.Value }; [pscustomobject]$o } }
[System.IO.File]::WriteAllLines((Join-Path $Out "searches.csv"), [string[]]@($searchRows | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
[System.IO.File]::WriteAllLines((Join-Path $Out "resource-index.csv"), [string[]]@($indexSamples | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
$searchSamples = foreach ($r in $searchRaw) { foreach ($sm in @($r.Samples)) { $o = [ordered]@{ Word = $r.Name }; foreach ($p in $sm.PSObject.Properties) { $o[$p.Name] = $p.Value }; [pscustomobject]$o } }
[System.IO.File]::WriteAllLines((Join-Path $Out "resource-search.csv"), [string[]]@($searchSamples | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}
if ($shareSearchRaw.Count) {
    $shareRows = foreach ($r in $shareSearchRaw) { foreach ($row in @($r.Searches)) { $o = [ordered]@{ Word = $r.Name }; foreach ($p in $row.PSObject.Properties) { $o[$p.Name] = $p.Value }; [pscustomobject]$o } }
    [System.IO.File]::WriteAllLines((Join-Path $Out "share-searches.csv"), [string[]]@($shareRows | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}
if ($Index -and $Typing -gt 0) {
    function arrMax($values) { if (!$values -or @($values).Count -eq 0) { return $null }; return (@($values) | Measure-Object -Maximum).Maximum }
    $typingRows = foreach ($r in $typingRaw) {
        foreach ($a in @($r.Attempts)) {
            [pscustomobject][ordered]@{
                Word = $r.Name; N = $a.N; Steps = $a.Steps; FirstHitMs = $a.FirstHitMs; FinishMs = $a.FinishMs; WaitPrevMs = $a.WaitPrevMs
                IntervalMaxMs = (arrMax $a.IntervalMs); LagMaxMs = (arrMax $a.LagMs); RequestMaxMs = (arrMax $a.RequestMs)
                Hits = $a.Hits; Truncated = $a.Truncated; Packs = $a.Packs; GramUsed = $a.GramUsed; Narrowed = $a.Narrowed; CancelledSteps = $a.CancelledSteps
                WorkingSetMB = $a.WorkingSetMB; ManagedMB = $a.ManagedMB; Handles = $a.Handles; Threads = $a.Threads
            }
        }
    }
    [System.IO.File]::WriteAllLines((Join-Path $Out "typing.csv"), [string[]]@($typingRows | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
    $typingSamples = foreach ($r in $typingRaw) { foreach ($sm in @($r.Samples)) { $o = [ordered]@{ Word = $r.Name }; foreach ($p in $sm.PSObject.Properties) { $o[$p.Name] = $p.Value }; [pscustomobject]$o } }
    [System.IO.File]::WriteAllLines((Join-Path $Out "resource-typing.csv"), [string[]]@($typingSamples | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}
if ($Index -and $Preview -gt 0) {
    $previewRows = foreach ($r in $previewRaw) { foreach ($row in @($r.Previews)) { $o = [ordered]@{ Word = $r.Name }; foreach ($prop in $row.PSObject.Properties) { $o[$prop.Name] = $prop.Value }; [pscustomobject]$o } }
    [System.IO.File]::WriteAllLines((Join-Path $Out "preview.csv"), [string[]]@($previewRows | ConvertTo-Csv -NoTypeInformation), $utf8Bom)
}

# summary.md
$palette = @("#e41a1c", "#377eb8", "#4daf4a", "#984ea3", "#ff7f00", "#a65628")
$colorNames = @("赤", "青", "緑", "紫", "橙", "茶")
$md = New-Object System.Collections.Generic.List[string]
function add([string]$text = "") { $md.Add($text) }
function ms($stats, [string]$key) { if ($null -eq $stats) { return "–" }; return ("{0:N0}" -f $stats[$key]) }
function msDecimal($stats, [string]$key) { if ($null -eq $stats) { return "–" }; return ("{0:N1}" -f $stats[$key]) }
add "# tebunko の性能$(if ($Label) { "（$Label）" })"
add
add "計測日時: $($run.Date)。結果には数字だけを書き、パスやファイル名は書かない。"
add
add "## 環境"
add
add "| PowerShell | OS | CPU | 論理コア | メモリ | Defender のリアルタイム保護 | OS のファイルキャッシュ | Office のビルド（Excel／Word／PowerPoint） |"
add "|---|---|---|---|---|---|---|---|"
add "| $($run.PowerShell) | $($run.OS) | $($run.Cpu) | $($run.Cores) | $($run.MemoryGB) GB | $(formatDefenderCondition $run.DefenderRealtime $run.DefenderWorkExcluded $run.DefenderLikeDefault) | $(if ($ColdCache) { "語ごとに 1 回目の直前に空にした" } else { "空にしていない" }) | $($run.Office.Excel)／$($run.Office.Word)／$($run.Office.PowerPoint) |"
$goalNote = getGoalCpuNote ([string]$run.Cpu)
if ($goalNote) { add; add "**$goalNote**" }
if ($selectedNames.Count -gt 0) {
    add
    add "測る語を絞った: $($selectedNames -join '・')"
}
if ($PackReused) {
    add
    add "本文インデックス（pack）は別の版から写して使った（pack の作成の時間は、この版では測っていない。gram 索引はこの版で作った）。"
}
if ($null -ne $run.DataSeconds) {
    add
    add ("データ（TSV）の生成に {0:N1} 秒かかった（tebunko-perfdata の new_index.ps1 による。tebunko の処理時間には含まない）。" -f $run.DataSeconds)
}

if ($xlsxResult) {
    $xr = $xlsxResult
    add
    add "## Excel の流れ読み"
    add
    add "Excel のブックを、Office を使わずに ZIP から直接読む部分（readXlsxObjectUnits。図形・コメント・ヘッダー／フッター。シートの流れ読みを含む）の時間。ブックはその場で作った（Office は使わない）。普通のブック（シート 1 枚・$($xr.Rows) 行・$($xr.NormalMB) MB）を $($xr.Repeat) 回、同じシートの部品を指す <sheet> を $($xr.ManySheets) 個並べたブック（$($xr.ManyRows) 行・$($xr.ManyMB) MB）を 1 回読んだ。同じ ref の数字どうし、または測る版どうしで比べる。"
    add
    add "| ブック | 読んだ場所の数 | 読んだ行の数 | 読めなかった部品 | 最小 | 中央値 | 平均 | 最大 |"
    add "|---|---|---|---|---|---|---|---|"
    add ("| 普通のブック（{0} 回） | {1} | {2} | {3} | {4:N0} ms | {5:N0} ms | {6:N0} ms | {7:N0} ms |" -f $xr.Repeat, $xr.NormalUnits, $xr.NormalLines, $xr.NormalFailures, $xr.NormalMs.Min, $xr.NormalMs.Median, $xr.NormalMs.Mean, $xr.NormalMs.Max)
    add ("| 同じ部品を指すブック（1 回） | {0} | {1} | {2} | – | {3:N0} ms | – | – |" -f $xr.ManyUnits, $xr.ManyLines, $xr.ManyFailures, $xr.ManyMs)
    add
    add "ワーキングセットのピークは $($xr.PeakWorkingSetMB) MB。"
    add
    add "| 段階 | 時間 | CPU 時間 | CPU | ワーキングセット | マネージドヒープ | GC 回数（0/1/2 世代） |"
    add "|---|---|---|---|---|---|---|"
    foreach ($p in $xr.Resources) {
        add ("| {0} | {1:N1} 秒 | {2:N1} 秒 | {3}% | {4:N0} MB | {5:N0} MB | {6}/{7}/{8} |" -f $p.Phase, $p.Seconds, $p.CpuSeconds, $p.CpuPercent, $p.WorkingSetMaxMB, $p.ManagedMaxMB, $p.Gc0, $p.Gc1, $p.Gc2)
    }
}
if ($exportResult) {
    $er = $exportResult
    add
    add "## 検索結果の書き出し"
    add
    add "検索結果をファイルに書き出す部分（invokeSearchExport）の時間。元は、その場で作った合成のヒット $($er.Hits) 件（Excel・Word・複数行・タブを含むセルを混ぜた。表に出ている分だけで、上限を超えた分は無い）。形式ごとに $($er.Repeat) 回書いた。同じ ref の数字どうし、または測る版どうしで比べる。"
    add
    add "| 形式 | 書いた件数 | 書けなかった回数 | ファイルの大きさ | 最小 | 中央値 | 平均 | 最大 |"
    add "|---|---|---|---|---|---|---|---|"
    foreach ($f in $er.Formats) {
        add ("| {0} | {1} | {2} | {3} MB | {4:N0} ms | {5:N0} ms | {6:N0} ms | {7:N0} ms |" -f $f.Format, $f.Written, $f.Failures, $f.SizeMB, $f.Ms.Min, $f.Ms.Median, $f.Ms.Mean, $f.Ms.Max)
    }
    add
    add "ワーキングセットのピークは $($er.PeakWorkingSetMB) MB。"
    add
    add "| 段階 | 時間 | CPU 時間 | CPU | ワーキングセット | マネージドヒープ | GC 回数（0/1/2 世代） |"
    add "|---|---|---|---|---|---|---|"
    foreach ($p in $er.Resources) {
        add ("| {0} | {1:N1} 秒 | {2:N1} 秒 | {3}% | {4:N0} MB | {5:N0} MB | {6}/{7}/{8} |" -f $p.Phase, $p.Seconds, $p.CpuSeconds, $p.CpuPercent, $p.WorkingSetMaxMB, $p.ManagedMaxMB, $p.Gc0, $p.Gc1, $p.Gc2)
    }
}
if ($ingestResult) {
    $ig = $ingestResult
    add
    add "## Office からの取り込み"
    add
    add "起動口（indexer.ps1）で Office ファイルを取り込み、段階（クロール・確認・取り込み・仕上げ）ごとの時間を測った。測る tebunko の scripts を写して使い、$Repeat 回、1 回ごとに新しいプロセス・空のワークスペースで流した（Office の起動を含む、初めての取り込みの時間）。1 ファイルあたりの時間は、取り込みの段階の秒 ÷ ファイル数。"
    add
    add "| xlsx | docx | pptx | doc | ppt | 合計 | 成功 | 失敗 | 読み取りのスレッド | 使った Office のレーン | 回数 |"
    add "|---|---|---|---|---|---|---|---|---|---|---|"
    add ("| {0:N0} | {1:N0} | {2:N0} | {3:N0} | {4:N0} | {5:N0} | {6:N0} | {7:N0} | {8} | {9} | {10} |" -f $ig.Files.xlsx, $ig.Files.docx, $ig.Files.pptx, $ig.Files.doc, $ig.Files.ppt, $ig.Total, $ig.Done, $ig.Failed, $ig.Threads, $ig.Lanes, $ig.Repeat)
    if ($ig.Native) {
        # どの経路で読んだか（C# の部品の情報の無い版の結果では出さない）
        add
        add (formatNativeReads $ig.Native $ig.NativeReads $ig.NativeXlsxReads)
    }
    if ($ig.Failed -gt 0) {
        add
        add "**取り込みに失敗したファイルがある（最大 $($ig.Failed) 件）。時間は失敗を含む。**"
    }
    add
    add "| 項目 | 最小 | 中央値 | 平均 | 最大 |"
    add "|---|---|---|---|---|"
    add ("| 全体（秒） | {0:N1} | {1:N1} | {2:N1} | {3:N1} |" -f $ig.Seconds.Min, $ig.Seconds.Median, $ig.Seconds.Mean, $ig.Seconds.Max)
    foreach ($ph in $ig.PhaseSeconds) {
        add ("| {0}（秒） | {1:N1} | {2:N1} | {3:N1} | {4:N1} |" -f $ph.Phase, $ph.Stats.Min, $ph.Stats.Median, $ph.Stats.Mean, $ph.Stats.Max)
    }
    add ("| 1 ファイルあたり（ms） | {0:N0} | {1:N0} | {2:N0} | {3:N0} |" -f $ig.PerFileMs.Min, $ig.PerFileMs.Median, $ig.PerFileMs.Mean, $ig.PerFileMs.Max)
    add
    add "### 取り込みのリソース"
    add
    add "全体の時間が中央値の回（$($ig.ResourceRun) 回目）の、段階ごとの値。ワーキングセットのピークは $($ig.PeakWorkingSetMB) MB（全回の最大）。測ったのは計測の PowerShell のプロセスだけで、EXCEL・WINWORD・POWERPNT のプロセスは含まない（「PC の CPU」には含む）。"
    add
    add "| 段階 | 時間 | CPU 時間 | CPU | PC の CPU | ワーキングセット | プライベート | マネージドヒープ | スレッド数 | ハンドル数 | GC 回数（0/1/2 世代） |"
    add "|---|---|---|---|---|---|---|---|---|---|---|"
    foreach ($p in $ig.Resources) {
        add ("| {0} | {1:N1} 秒 | {2:N1} 秒 | {3}% | {4} | {5:N0} MB | {6:N0} MB | {7:N0} MB | {8} | {9} | {10}/{11}/{12} |" -f $p.Phase, $p.Seconds, $p.CpuSeconds, $p.CpuPercent, $(if ($null -ne $p.PcCpuPercent) { "$($p.PcCpuPercent)%" } else { "–" }), $p.WorkingSetMaxMB, $p.PrivateMaxMB, $p.ManagedMaxMB, $p.ThreadsMax, $p.HandlesMax, $p.Gc0, $p.Gc1, $p.Gc2)
    }
}
if ($indexResult) {
add
add "## インデックス作成"
add
if ($indexResult.Pack) {
    $pk = $indexResult.Pack
    add "インデックス作成のうち、Office からの取り込みを除いた後半の処理（pack の書き出し、TSV の削除）。インデクサと同じ関数を、別のプロセスで動かして測った。"
    add
    add "| フォルダ | ブック | TSV | TSV の合計 | 時間 | pack | pack の合計 |"
    add "|---|---|---|---|---|---|---|"
    add ("| {0:N0} | {1:N0} | {2:N0} | {3:N1} MB | {4:N1} 秒 | {5:N0} | {6:N1} MB |" -f $pk.Folders, $pk.Books, $pk.Tsv, $pk.TsvMB, $pk.Seconds, $pk.Packs, $pk.PackMB)
} else {
    add "渡したインデックスに TSV が無いため、測っていない。"
}
$gramLines = @(getPerfGramLines $indexResult.Gram)
if ($gramLines.Count -gt 0) {
    add
    foreach ($l in $gramLines) { add $l }
}
add
add "「CPU」はこのプロセスの使用率（全コアを使い切ると 100%）、「PC の CPU」は PC 全体の使用率の平均。ワーキングセットのピークは $($indexResult.PeakWorkingSetMB) MB。"
add
add "| 段階 | 時間 | CPU 時間 | CPU | PC の CPU | ワーキングセット | プライベート | マネージドヒープ | スレッド数 | ハンドル数 | GC 回数（0/1/2 世代） |"
add "|---|---|---|---|---|---|---|---|---|---|---|"
foreach ($p in $indexResult.Resources) {
    add ("| {0} | {1:N1} 秒 | {2:N1} 秒 | {3}% | {4} | {5:N0} MB | {6:N0} MB | {7:N0} MB | {8} | {9} | {10}/{11}/{12} |" -f $p.Phase, $p.Seconds, $p.CpuSeconds, $p.CpuPercent, $(if ($null -ne $p.PcCpuPercent) { "$($p.PcCpuPercent)%" } else { "–" }), $p.WorkingSetMaxMB, $p.PrivateMaxMB, $p.ManagedMaxMB, $p.ThreadsMax, $p.HandlesMax, $p.Gc0, $p.Gc1, $p.Gc2)
}
if ($indexSamples.Count -ge 2) {
    # 記録はほぼ等間隔なので、横軸は秒の範囲にして目盛りは Mermaid に任せる
    $points = thinOut $indexSamples 100
    $lastSecond = [Math]::Ceiling($points[$points.Count - 1].Ms / 1000)
    $cpu = New-Object System.Collections.Generic.List[double]
    for ($i = 0; $i -lt $points.Count; $i++) {
        if ($i -eq 0) { $cpu.Add(0); continue }
        $dt = [Math]::Max(1, $points[$i].Ms - $points[$i - 1].Ms)
        $cpu.Add([Math]::Round(($points[$i].CpuMs - $points[$i - 1].CpuMs) * 100 / $dt / $cores, 0))
    }
    add
    add ("各段階の開始時刻（秒）: " + ((@($indexSamples | Group-Object Phase | Where-Object { $_.Name }) | ForEach-Object { "{0} {1:N1}" -f $_.Name, ($_.Group[0].Ms / 1000) }) -join "、"))
    add
    add "赤の線がワーキングセット、青の線がマネージドヒープ。"
    add
    foreach ($l in (newLineChart "インデックス作成のメモリ" "秒" "0 --> $lastSecond" "MB" @(@($points | ForEach-Object { $_.WorkingSetMB }), @($points | ForEach-Object { $_.ManagedMB })) $palette[0..1])) { add $l }
    add
    foreach ($l in (newLineChart "インデックス作成の CPU 使用率（このプロセス）" "秒" "0 --> $lastSecond" "%" @(, $cpu.ToArray()) $palette[0..0])) { add $l }
}
}

if ($Index) {
add
add "## 検索"
add
if ($run.SearchMode -eq "service") {
    add "語ごとに新しいプロセスを起動し、同じプロセスで $Count 回続けて検索した。画面と同じく、検索の司令のスレッド（SearchService）を 1 つ作り、要求を順に送った（上限 1 万件）。lib.ps1 の読み込みと照合のスレッドの用意は、司令のスレッドが始めに 1 回だけ行うので、1 回目の時間に含まれる。1 回目は画面を開き直した直後の検索に当たり、たいてい最大の値になる。"
    add
    add "列挙と照合の境目は、待ちながら見た時刻なので、約 15 ms の誤差がある。lib.ps1 の読み込みは検索ごとには分けられないので「–」にした。"
} else {
    add "語ごとに新しいプロセスを起動し、同じプロセスで $Count 回続けて検索した。測った版には検索の司令のスレッド（SearchService）が無いので、その版の画面と同じく、検索のたびに新しいスレッドで lib.ps1 を読み込み、集約ファイルを列挙して照合した（上限 1 万件）。1 回目は画面を開き直した直後の検索に当たり、たいてい最大の値になる。"
}
add
if ($ColdCache) {
    add "### 冷えた 1 回目"
    add
    add "語ごとのプロセスで、司令のスレッドを作る直前に OS のファイルキャッシュ（システムの作業セット・変更された一覧・スタンバイの一覧）を空にして測った（WMI の空読みと、空にする型のコンパイルは、その前に済ませた）。「割合」は、空にした後から 1 回目の検索が終わるまでに置き場のボリュームが物理的に読んだ量 ÷ プロセスが読んだ量（冷えていれば 1 に近く、Defender やほかのプロセスの読みで 1 を超えることもある。温まっていれば 0 に近い）。割合が線（$ColdMinRatio）を下回る語は、冷えていなかったとして計測を失敗にする。プロセスが読んだ量が 1 MB 未満の語は、ほかの読みだけで割合が跳ねるので「見分けられない」とし、判定に使わない。「温まった割合」は 3 回目以降の割合の中央値（比べの目安）。"
    add
    add "| 語 | ヒット件数 | 表がそろうまで（ShownMs） | 数え終わるまで（TotalMs） | ボリュームが読んだ量 | プロセスが読んだ量 | 割合 | 温まった割合 | 冷えていたか |"
    add "|---|---|---|---|---|---|---|---|---|"
    foreach ($s in $search) {
        $c = $s.Cold
        add ("| {0} | {1}{2} | {3} | {4} | {5} | {6} | {7} | {8} | {9} |" -f $s.Name, $s.Hits, $(if ($s.Truncated) { "+" } else { "" }),
            $(if ($null -ne $c.ShownMs) { "{0:N0} ms" -f $c.ShownMs } else { "–" }), $(if ($null -ne $c.TotalMs) { "{0:N0} ms" -f $c.TotalMs } else { "–" }),
            (formatReadBytes $c.VolumeReadBytes), (formatReadBytes $c.ProcessReadBytes),
            $(if ($null -ne $c.ColdRatio) { "{0:N2}" -f $c.ColdRatio } else { "–" }), $(if ($null -ne $c.WarmRatioMedian) { "{0:N2}" -f $c.WarmRatioMedian } else { "–" }), (formatColdStatus $c))
    }
    $coldWarning = getColdWarning $search.ToArray()
    if ($coldWarning) { add; add "**警告: $coldWarning**" }
    $settle = $run.IndexSettle
    if ($settle) {
        add
        if ($null -eq $settle.Settled) { add ("インデックス作成の後、ボリュームの読みの数えが読めなかったので {0:N0} 秒待ってから測った。" -f $settle.Seconds) }
        elseif ($settle.Settled) { add ("インデックス作成の後、ボリュームの読みが落ち着くまで {0:N0} 秒待ってから測った。" -f $settle.Seconds) }
        else { add ("インデックス作成の後、上限の {0:N0} 秒待っても、ボリュームの読みが落ち着かなかった（1 語目の割合に、ほかの読みが混ざりうる）。" -f $settle.Seconds) }
    }
    add
    add "### 温まった 3 回目以降"
    add
    add "下の表の時間の統計（最小・中央値・平均・最大と内訳）は、3 回目以降だけから作った（$($Count - 2) 回。2 回目は、1 回目に読まなかった部分がまだ冷えていることがあるので入れない）。「1 回目」の列は、冷えた 1 回目の ShownMs。"
    add
}
add "「列挙」は、gram 索引で絞る時間を含む。「経路」は、検索の回ごとの経路と回数（gram = gram 索引で pack を絞って照合した・all = 絞らずに全部を照合した・narrow = 前の検索のヒットだけを照合し直した）。「1 回目」は、語ごとの新しいプロセスの 1 回目（画面を開いた直後に当たる）の ShownMs、「数え終わるまで」は TotalMs。経路が gram の回の無い語は、gram 索引なしの数字なので、比べるときは区別する。"
add
add "| 語 | ヒット件数 | 総数（HitTotal） | 最小 | 中央値 | 平均 | 最大 | 表がそろうまで（ShownMs。中央値／最大） | lib.ps1 の読み込み（中央値／最大） | 列挙（中央値／最大） | 照合（中央値／最大） | 1 回目（ShownMs。N=1） | 数え終わるまで（TotalMs。中央値／最大） | 経路（回数） |"
add "|---|---|---|---|---|---|---|---|---|---|---|---|---|---|"
foreach ($s in $search) {
    add ("| {0} | {1}{2} | {12} | {3} ms | {4} ms | {5} ms | {6} ms | {13}／{14} ms | {7} | {8}／{9} ms | {10}／{11} ms | {15} | {16}／{17} ms | {18} |" -f $s.Name, $s.Hits, $(if ($s.Truncated) { "+" } else { "" }),
        (ms $s.TotalMs "Min"), (ms $s.TotalMs "Median"), (ms $s.TotalMs "Mean"), (ms $s.TotalMs "Max"),
        $(if ($s.LoadMs) { "{0}／{1} ms" -f (ms $s.LoadMs "Median"), (ms $s.LoadMs "Max") } else { "–" }), (ms $s.ListMs "Median"), (ms $s.ListMs "Max"), (ms $s.MatchMs "Median"), (ms $s.MatchMs "Max"), $(if ($null -ne $s.HitTotal) { "{0:N0}" -f [int]$s.HitTotal } else { "–" }), (ms $s.ShownMs "Median"), (ms $s.ShownMs "Max"),
        $(if ($null -ne $s.FirstShownMs) { "{0:N0} ms" -f $s.FirstShownMs } else { "–" }), (ms $s.TotalMs "Median"), (ms $s.TotalMs "Max"),
        (formatPerfRoutes $s.RouteCounts))
}
add
add "### 最初の 1 件・最初の 1 画面分（G1）"
add
add ("G1 の、索引で絞れない語・当たりが上限近くに散らばる語は表の最初の 1 画面分（{0} 件）が出るまで、当たりが少なく 1 画面分がそろわない語は最初の 1 件が出るまでで測る。時間は、要求を送ってから、ヒットが司令のスレッドから画面への受け渡しに入るまで（画面がヒットを取り込む間隔の最大約 100 ms と、表を描く時間は含まない。待つ間隔の分、約 15 ms の誤差がある）。「1 回目」は語ごとの新しいプロセスの 1 回目（画面を開いた直後に当たる{1}）、「中央値」は{2}の中央値。そこまで届かなかった（ヒットが 1 画面分より少ない）ときは「–」。" -f $PageHits, $(if ($ColdCache) { "。OS のファイルキャッシュを空にした冷えた 1 回目" } else { "" }), $(if ($ColdCache) { "温まった 3 回目以降" } else { "全部の回" }))
add
add "| 語 | ヒット件数 | 最初の 1 件まで（1 回目／中央値） | 最初の 1 画面分まで（1 回目／中央値） | 表がそろうまで（1 回目／中央値） | 数え終わるまで（1 回目／中央値） |"
add "|---|---|---|---|---|---|"
function msOrDash($value) { if ($null -eq $value) { return "–" }; return ("{0:N0}" -f [double]$value) }
foreach ($s in $search) {
    add ("| {0} | {1}{2} | {3}／{4} ms | {5}／{6} ms | {7}／{8} ms | {9}／{10} ms |" -f $s.Name, $s.Hits, $(if ($s.Truncated) { "+" } else { "" }),
        (msOrDash $s.FirstFirstHitMs), $(if ($s.FirstHitMs) { msOrDash $s.FirstHitMs.Median } else { "–" }),
        (msOrDash $s.FirstPageMs), $(if ($s.PageMs) { msOrDash $s.PageMs.Median } else { "–" }),
        (msOrDash $s.FirstShownMs), (ms $s.ShownMs "Median"), (msOrDash $s.FirstTotalMs), (ms $s.TotalMs "Median"))
}
add
add "### 経路ごとの数え方と、期待する値との比べ"
add
add "1 回目の検索の値。「pack（絞る前）」は置き場の全部の pack の数、「照合した pack（絞った後）」は gram 索引で絞った後に照合した数（経路が all なら全部と同じ。gram 索引を C# の部品で行まで引いた回は、経路に候補の記録（行）の数を添える）、「ヒットのあった pack」はヒットの Root・RelPath の重なりを除いた数（上限で打ち切った回は打ち切るまでの数）、「読んだ量」はその検索の間にプロセスが読んだ量（キャッシュから返した分も入る）。「絞れた比」は 照合した pack ÷ ヒットのあった pack（上限で打ち切った語は出さない。1 なら語のある pack だけを照合した。索引の効き目の測りで、合否にしない）。「期待」は語の表（words.tsv）の 4 列目の件数。期待との比べ（正しさ。外れた語があれば、結果を書いた後に計測を失敗にする）は、(1) 件数が期待どおりか（N+ は上限で打ち切ること）、(2) 結果が欠けないか（どの回も 照合した pack ≥ ヒットのあった pack）。「警告」は合否にしない、どこまで絞れたかの手がかりで、索引で絞った回に照合した pack がヒットのあった pack より多いとき（今のファイル単位の索引では、語の 2 文字の組が多くのファイルにある語は正しい動きでも出る。まれな語で出れば索引の不具合の手がかり）と、0 件の語で索引が使えた回に照合した pack が 0 でないとき。"
add
add "| 語 | 経路（1 回目） | pack（絞る前） | 照合した pack（絞った後） | ヒットのあった pack | 絞れた比 | 読んだ量（1 回目／中央値） | 期待 | 期待との比べ | 警告 |"
add "|---|---|---|---|---|---|---|---|---|---|"
foreach ($s in $search) {
    $problemsText = $(if (@($s.ExpectationProblems).Count) { "**" + (@($s.ExpectationProblems) -join "／") + "**" } elseif ($s.Expected) { "合う" } else { "–" })
    $warningsText = $(if (@($s.ExpectationWarnings).Count) { "警告: " + (@($s.ExpectationWarnings) -join "／") } else { "–" })
    add ("| {0} | {1} | {2} | {3} | {4} | {5} | {6}／{7} | {8} | {9} | {10} |" -f $s.Name, (formatPerfRoute $s), (formatPerfCount $s.PacksBeforeNarrow), (formatPerfCount $s.PacksAfterNarrow), (formatPerfCount $s.HitPacks),
        $(if ($null -ne $s.NarrowRatio) { "{0:N2}" -f $s.NarrowRatio } else { "–" }),
        (formatReadBytes $s.FirstProcessReadBytes), $(if ($s.ProcessReadBytes) { formatReadBytes $s.ProcessReadBytes.Median } else { "–" }), $(if ($s.Expected) { $s.Expected } else { "–" }), $problemsText, $warningsText)
}
add
add "### 検索のリソース"
add
add "語ごとのプロセスの値。「10 回あたりの増え方」は、検索 1 回ごとのワーキングセットを最小二乗法で直線に当てはめた傾き。検索のキャッシュは上限（約 128MB）まで増えて止まるのが正しい動きで、それを超えて増え続けるときはリークを疑う。"
add
add "| 語 | ワーキングセット（最初／最後／最大） | 10 回あたりの増え方 | ハンドル数（最初／最後） | スレッド数の最大 | CPU 時間 | GC 回数（0/1/2 世代） |"
add "|---|---|---|---|---|---|---|"
foreach ($s in $search) {
    add ("| {0} | {1:N0}／{2:N0}／{3:N0} MB | {4} MB | {5}／{6} | {7} | {8} 秒 | {9}/{10}/{11} |" -f $s.Name, $s.WorkingSetFirstMB, $s.WorkingSetLastMB, $s.WorkingSetMaxMB,
        $(if ($null -ne $s.WorkingSetPer10MB) { "{0:N1}" -f $s.WorkingSetPer10MB } else { "–" }), $s.HandlesFirst, $s.HandlesLast, $s.ThreadsMax, $s.CpuSeconds, $s.Gc0, $s.Gc1, $s.Gc2)
}
if ($Count -ge 2) {
    $legend = (0..($search.Count - 1) | ForEach-Object { "$($colorNames[$_ % $colorNames.Count]): $($search[$_].Name)" }) -join "、"
    $xs = "[" + ((1..$Count) -join ", ") + "]"
    $colors = @(0..($search.Count - 1) | ForEach-Object { $palette[$_ % $palette.Count] })
    add
    add "線の色: $legend。横軸は検索の回数。"
    add
    foreach ($l in (newLineChart "検索 1 回ごとの時間" "回" $xs "ms" @($searchRaw | ForEach-Object { , @(@($_.Searches) | ForEach-Object { $_.TotalMs }) }) $colors)) { add $l }
    add
    foreach ($l in (newLineChart "検索 1 回ごとのワーキングセット" "回" $xs "MB" @($searchRaw | ForEach-Object { , @(@($_.Searches) | ForEach-Object { $_.WorkingSetMB }) }) $colors)) { add $l }
}
}

if ($fullExportResult) {
    $fr = $fullExportResult
    add
    add "## 全件の出力"
    add
    add ("検索結果の全件を、画面と同じ流れでファイルに出力した時間（G2）。語「{0}」を、検索の司令のスレッドで 1 回検索し（上限 {1:N0} 件。{2:N0} ms。総数を数えるので本文インデックスを全部読み、温まった状態になる）、その結果を元に出力の要求を同じスレッドへ渡した（表の {3:N0} 件と、表に入らなかった分を照合し直して書く）。時間は、要求を渡してからファイルができるまで（前の検索と総数を数え終わるまでの時間、出力の後にファイルを開く時間は含まない）。形式ごとに {4} 回出力した。形式は .xlsx・CSV・TSV の順に同じプロセスで測ったので、順の影響（後の形式ほど温まる・GC の残り）は 1 回の run では切り分けられない。" -f $fr.Name, $fr.Limit, $fr.SearchMs, $fr.Shown, $fr.Repeat)
    add
    add "| 形式 | 総数（HitTotal） | 書いた件数 | 行の上限で落とした件数 | 書いたもの | 書けなかった回数 | ファイルの大きさ | 1 回目 | 最小 | 中央値 | 平均 | 最大 |"
    add "|---|---|---|---|---|---|---|---|---|---|---|---|"
    foreach ($f in $fr.Formats) {
        add ("| {0} | {1:N0} | {2:N0} | {3:N0} | {4} | {5} | {6} MB | {7:N0} ms | {8:N0} ms | {9:N0} ms | {10:N0} ms | {11:N0} ms |" -f $f.Format, $fr.HitTotal, $f.Written, $f.DroppedRows,
            $(if ($f.HeadOnlyReason) { "$($f.Scope)（$($f.HeadOnlyReason)）" } else { $f.Scope }), $f.Failures, $f.SizeMB, $f.FirstMs, $f.Ms.Min, $f.Ms.Median, $f.Ms.Mean, $f.Ms.Max)
    }
    add
    add "「書いたもの」は All（上限を超えなかった）・Overflow（表の分と、照合し直した溢れ）・HeadOnly（表の分だけ）。全件を書けなかった回（書けなかった・書けたのにファイルが無い・先頭だけになった・書いた件数が総数と合わない・総数を数え終えなかった）があれば、結果を書いた後に計測を失敗にする。ワーキングセットのピークは $($fr.PeakWorkingSetMB) MB。"
    if (!$fr.Truncated) { add; add $(if ($fr.Limit -le 0) { "**上限なしで検索したので、照合し直しを含まない（全件の出力の測りにならない）。**" } else { "**語が上限（$($fr.Limit) 件）を超えなかったので、照合し直しを含まない（全件の出力の測りにならない）。**" }) }
    if (@($fr.Problems).Count) { add; add ("**" + (@($fr.Problems) -join "／") + "**") }
    add
    add "| 段階 | 時間 | CPU 時間 | CPU | ワーキングセット | マネージドヒープ | GC 回数（0/1/2 世代） |"
    add "|---|---|---|---|---|---|---|"
    foreach ($p in $fr.Resources) {
        add ("| {0} | {1:N1} 秒 | {2:N1} 秒 | {3}% | {4:N0} MB | {5:N0} MB | {6}/{7}/{8} |" -f $p.Phase, $p.Seconds, $p.CpuSeconds, $p.CpuPercent, $p.WorkingSetMaxMB, $p.ManagedMaxMB, $p.Gc0, $p.Gc1, $p.Gc2)
    }
}

if ($shareResult) {
    add
    foreach ($l in (getShareLines $shareResult ([bool]$ColdCache))) { add $l }
}

if ($Index -and $Typing -gt 0) {
function msOf($stats, [string]$key) { if ($null -eq $stats) { return "–" }; return ("{0:N0}" -f $stats[$key]) }
add
add "## 入力しながらの検索"
add
$typingMode = [string]$typingRaw[0].Mode
if ($typingMode -ne "service") {
    add "測った版には検索の司令のスレッド（SearchService）が無いため、入力しながらの検索は測っていない。"
} else {
    add "語を $TypingMinLength 文字目から 1 文字ずつ、$TypingIntervalMs ms おきに、画面と同じ検索の司令のスレッド（SearchService）へ要求した（新しい要求は前の要求を取り消す）。これを 1 回の入力として $Typing 回繰り返した。時間は最後の要求を渡した時点（要求を渡す時間を含む）から数え、画面に描くまでは含まない。統計は 2 回目以降（読んだ内容が残った状態）で取り、1 回目は画面を開き直した直後の入力に当たる。時刻は Windows のタイマーの細かさの分、大きく出る側に最大で約 16 ms の誤差がある。画面はヒットを 100 ms ごとに取り込むため、画面に出るまでは最大で約 100 ms 長くなる。"
    $skippedWords = @($typingWords | Where-Object { $_.Skipped })
    add
    add "| 語 | 送った語の数 | ヒット件数 | 最初のヒットまで（中央値／最大） | 終わるまで（中央値／最大） | 前の検索が止まるまで（中央値／最大） | 1 回目（最初のヒット／終わり） | 照合した pack | gram 索引（使った回数／回数） | 前の結果から絞った回数／回数 |"
    add "|---|---|---|---|---|---|---|---|---|---|"
    foreach ($t in $typingWords) {
        if ($t.Skipped) {
            add ("| {0} | – | – | – | – | – | – | – | – | – |" -f $t.Name)
            continue
        }
        add ("| {0} | {1} | {2}{3} | {4}／{5} ms | {6}／{7} ms | {8}／{9} ms | {10}／{11} ms | {12} | {13}／{14} | {15}／{14} |" -f $t.Name, $t.Steps, $t.Hits, $(if ($t.Truncated) { "+" } else { "" }),
            (msOf $t.FirstHitMs "Median"), (msOf $t.FirstHitMs "Max"), (msOf $t.FinishMs "Median"), (msOf $t.FinishMs "Max"), (msOf $t.WaitPrevMs "Median"), (msOf $t.WaitPrevMs "Max"),
            $(if ($null -ne $t.First.FirstHitMs) { "{0:N0}" -f $t.First.FirstHitMs } else { "–" }), $(if ($null -ne $t.First.FinishMs) { "{0:N0}" -f $t.First.FinishMs } else { "–" }),
            $t.Packs, $t.GramUsed, $Typing, $t.Narrowed)
    }
    add
    add "### 入力しながらの検索のリソース"
    add
    add "語ごとのプロセスの値。「予定からの遅れ」は、要求の間隔が待ちの細かさで指定より短くなることがあるため、指定どおりかは遅れの小ささで見る。"
    add
    add "| 語 | 要求の間隔（中央値／最大） | 予定からの遅れ（中央値／最大） | 要求を渡す時間（中央値／最大） | 取り消された前の要求 | ワーキングセットの最大 | CPU 時間 | GC 回数（0/1/2 世代） |"
    add "|---|---|---|---|---|---|---|---|"
    foreach ($t in $typingWords) {
        if ($t.Skipped) {
            add ("| {0} | – | – | – | – | – | – | – |" -f $t.Name)
            continue
        }
        add ("| {0} | {1}／{2} ms | {3}／{4} ms | {5}／{6} ms | {7} | {8:N0} MB | {9} 秒 | {10}/{11}/{12} |" -f $t.Name, (msOf $t.IntervalMs "Median"), (msOf $t.IntervalMs "Max"),
            (msOf $t.LagMs "Median"), (msOf $t.LagMs "Max"), (msOf $t.RequestMs "Median"), (msOf $t.RequestMs "Max"), $t.CancelledSteps, $t.WorkingSetMaxMB, $t.CpuSeconds, $t.Gc0, $t.Gc1, $t.Gc2)
    }
    if ($skippedWords.Count -gt 0) {
        add
        add "測っていない語（送る語が無い）: $((@($skippedWords | ForEach-Object { "$($_.Name)（$($_.Skipped)）" })) -join "、")"
    }
}
}
if ($Index -and $Preview -gt 0) {
add
add "## プレビュー"
add
add "検索のヒットの先頭から順に、語ごとに最大 $Preview 件を選んだものとして、前後 50 行ずつ（画面の上限と同じ）を読んで表にした。キャッシュ無しは、検索のキャッシュを渡さない選択（検索に入らなかったファイル・キャッシュを捨てたあと）、キャッシュありは検索の直後の選択に当たる。キャッシュ無しを先に、続けてキャッシュありを測る。「読み込み」は画面の最初の読みと同じ呼び方（前に読んだファイルの控えを次に渡す）、「表を作る」は HitRow.BuildPreview の時間。画面の部品に入れる時間は含まない（-Render のときは下に別に出す）。"
if ($previewSkipped.Count -gt 0) {
    add
    add "測っていない語（ヒットが無い）: $($previewSkipped -join "、")"
}
add
add "| 語 | プレビューの数 | 読み込み・キャッシュ無し（中央値／最大） | 読み込み・キャッシュあり（中央値／最大） | 表を作る（中央値／最大） | 表を作る 1 回目 | 表を作る 2 回目以降（中央値／最大） | セルの数（中央値／最大） | 本文インデックスの最大 | 作ったセルの数（最大） |"
add "|---|---|---|---|---|---|---|---|---|---|"
foreach ($p in $previewWords) {
    add ("| {0} | {1} | {2}／{3} ms | {4}／{5} ms | {6}／{7} ms | {8} ms | {9}／{10} ms | {11}／{12} | {13:N1} MB | {14} |" -f $p.Name, $p.Previews,
        (msDecimal $p.ReadUncachedMs "Median"), (msDecimal $p.ReadUncachedMs "Max"), (msDecimal $p.ReadCachedMs "Median"), (msDecimal $p.ReadCachedMs "Max"),
        (msDecimal $p.BuildMs "Median"), (msDecimal $p.BuildMs "Max"), ("{0:N1}" -f $p.BuildFirstMs), (msDecimal $p.BuildRestMs "Median"), (msDecimal $p.BuildRestMs "Max"),
        (ms $p.Cells "Median"), (ms $p.Cells "Max"), $p.FileMBMax, $(if ($null -ne $p.CreatedCells) { ms $p.CreatedCells "Max" } else { "-" }))
}
add
add "「表を作る 1 回目」は、その語を測るプロセスで最初に作った表の時間（初期化が入る）。「2 回目以降」はそれ以外の表。「セルの数」は表の全部のセル（行 × 全部の列）、「作ったセルの数」は、画面が最初に出す範囲を作ったあと、表の行が持っているセルの数。"
add
add "### プレビューのメモリ"
add
add "ワーキングセットは、検索の直後・プレビューのあと・GC のあと・検索のキャッシュを捨てて GC したあとの値。「残った増え」は、プレビューの前後で GC のあとに残ったマネージドヒープの増え。「キャッシュの減り」は、キャッシュを捨てて GC したときのワーキングセットの減り。"
add
add "| 語 | ワーキングセット（検索の直後／プレビューのあと／GC のあと／キャッシュを捨てたあと） | 残った増え（合計／1 回あたり） | キャッシュの減り | キャッシュの文字数 |"
add "|---|---|---|---|---|"
foreach ($p in $previewWords) {
    add ("| {0} | {1:N0}／{2:N0}／{3:N0}／{4:N0} MB | {5:N1} MB／{6:N3} MB | {7:N0} MB | {8:N0} |" -f $p.Name, $p.WorkingSetAfterSearchMB, $p.WorkingSetAfterPreviewMB, $p.WorkingSetAfterGcMB,
        $p.WorkingSetAfterCacheDropMB, $p.RetainedManagedMB, $p.RetainedPerPreviewMB, $p.CacheDropMB, $p.CacheChars)
}
$fullReadWords = @($previewWords | Where-Object { $null -ne $_.FullRead })
if ($fullReadWords.Count -gt 0) {
    add
    add "### 前の読み方（毎回ファイルの全体を読む）との比べ"
    add
    add "同じ選択を、場所の一覧の控えを捨てて毎回ファイルの全体を読む経路でも、別のプロセスで測った。「全体を読んだ回数」は、キャッシュ無しの選択で readContentIndexText が呼ばれた回数の合計（全部読む経路を通ったことの確かめ）。"
    add
    add "| 語 | 読み込み・キャッシュ無し 中央値（今／全部読む） | 最大（今／全部読む） | 残った増え 合計（今／全部読む） | プレビューのあとのワーキングセット（今／全部読む） | 全体を読んだ回数（今／全部読む） |"
    add "|---|---|---|---|---|---|"
    foreach ($p in $fullReadWords) {
        add ("| {0} | {1}／{2} ms | {3}／{4} ms | {5:N1}／{6:N1} MB | {7:N0}／{8:N0} MB | {9}／{10} |" -f $p.Name,
            (msDecimal $p.ReadUncachedMs "Median"), (msDecimal $p.FullRead.ReadUncachedMs "Median"), (msDecimal $p.ReadUncachedMs "Max"), (msDecimal $p.FullRead.ReadUncachedMs "Max"),
            $p.RetainedManagedMB, $p.FullRead.RetainedManagedMB, $p.WorkingSetAfterPreviewMB, $p.FullRead.WorkingSetAfterPreviewMB, $p.ReadTextCallsUncached, $p.FullRead.ReadTextCallsUncached)
    }
}
$readMoreWords = @($previewWords | Where-Object { $null -ne $_.ReadMore })
if ($readMoreWords.Count -gt 0) {
    add
    add "### 読み足し"
    add
    add "セルの数が最大だった行の表へ、下に 200 行ずつ $($readMoreWords[0].ReadMore.Runs) 回まで読み足した時間。「読む」は readContentIndexLines、「行を作る」は行を作って足すまで、「セルを作る」は見える範囲のセルを作る時間。値は出すだけで、上限と比べない。"
    add
    add "| 語 | 回数 | 読む（中央値／最大） | 行を作る（中央値／最大） | セルを作る（中央値／最大） | 最後の行数 | 列 | 作ったセルの数 |"
    add "|---|---|---|---|---|---|---|---|"
    foreach ($p in $readMoreWords) {
        add ("| {0} | {1} | {2}／{3} ms | {4}／{5} ms | {6}／{7} ms | {8} | {9} | {10:N0} |" -f $p.Name, $p.ReadMore.Runs,
            (msDecimal $p.ReadMore.ReadMs "Median"), (msDecimal $p.ReadMore.ReadMs "Max"), (msDecimal $p.ReadMore.BuildMs "Median"), (msDecimal $p.ReadMore.BuildMs "Max"),
            (msDecimal $p.ReadMore.CellsMs "Median"), (msDecimal $p.ReadMore.CellsMs "Max"), $p.ReadMore.TableRows, $p.ReadMore.Columns, $p.ReadMore.CreatedCells)
    }
    foreach ($p in @($readMoreWords | Where-Object { $_.ReadMore.Complete -eq $false })) {
        add
        add "注意: $($p.Name) は場所の終わりで止まり、読み足しが 5 回に届かなかった（$($p.ReadMore.Runs) 回分の値）。"
    }
}
$renderWords = @($previewWords | Where-Object { $null -ne $_.Render })
if ($renderWords.Count -gt 0) {
    add
    add "### プレビューの描画"
    add
    add "セルの数が最大だったプレビューの表を、画面を出さずに preview.xaml の部品へ入れ、Measure・Arrange・UpdateLayout までにかかった時間（$(@($renderWords[0].Render.RenderMs).Count) 回。値は出すだけで、上限と比べない）。表の行と列は、見えている範囲だけ部品ができる。1 回目は部品の初期化が入るので、2 回目以降と分けて出す。「部品の数」は部品の木にある部品の数、「スクロール」は下と右の端へ 4 段階で動かして見える範囲を作り直した合計、「横スクロール」は左端から 30 px 刻みで続けて 1 画面ぶん右へ動かした合計（括弧は、その間に見えている列の範囲を決め直した回数）、「残った増え」（RenderRetainedMB）は、表を持ったまま描画を繰り返し、GC をしたあとのマネージドヒープの、描画の前からの増え（表と部品を保持している間の値。手放したあとの値ではない）。"
    add
    add "| 語 | 行 | 列 | セルの数 | 描画 1 回目 | 描画 2 回目以降（中央値／最大） | ワーキングセット（前／後） | 部品の数 | スクロール | 横スクロール | 残った増え |"
    add "|---|---|---|---|---|---|---|---|---|---|---|"
    foreach ($p in $renderWords) {
        add ("| {0} | {1} | {2} | {3:N0} | {4:N1} ms | {5}／{6} ms | {7:N0}／{8:N0} MB | {9} | {10} | {11} | {12} |" -f $p.Name, $p.Render.Rows, $p.Render.Columns, $p.Render.Cells, $p.Render.FirstMs,
            (msDecimal $p.Render.RestMs "Median"), (msDecimal $p.Render.RestMs "Max"), $p.Render.WorkingSetBeforeMB, $p.Render.WorkingSetAfterMB,
            $(if ($null -ne $p.Render.Elements) { "{0:N0}" -f $p.Render.Elements } else { "-" }),
            $(if ($null -ne $p.Render.ScrollMs) { "{0:N1} ms" -f $p.Render.ScrollMs } else { "-" }),
            $(if ($null -ne $p.Render.HScrollMs) { "{0:N1} ms（{1} 回）" -f $p.Render.HScrollMs, $p.Render.HScrollChanges } else { "-" }),
            $(if ($null -ne $p.Render.RenderRetainedMB) { "{0:N1} MB" -f $p.Render.RenderRetainedMB } else { "-" }))
    }
}
}
if ($limits) {
    add
    foreach ($l in (getPerfLimitLines $limits)) { add $l }
}
[System.IO.File]::WriteAllLines((Join-Path $Out "summary.md"), [string[]]$md, $utf8)
Write-Host "結果を書きました: summary.md・result.json・metrics.csv（と searches.csv・resource-*.csv）"

# 冷えた 1 回目を測ったのに冷えていなかった語・期待する値から外れた語があれば、結果を書いた後に失敗にする
$failures = New-Object System.Collections.Generic.List[string]
$coldProblems = @(getColdProblems $search.ToArray())
if ($shareResult) { $coldProblems += @(getShareColdProblems $shareResult.Words) }
if ($coldProblems.Count -gt 0) { $failures.Add("冷えていなかった計測があります（ボリュームが読んだ量 ÷ プロセスが読んだ量が線を下回る）: $($coldProblems -join '、')") }
# 理由の文は「検索 <語>: …」で始まるので、語の名前は重ねない
$expectationProblems = @($search | ForEach-Object { @($_.ExpectationProblems) })
if ($expectationProblems.Count -gt 0) { $failures.Add("期待する値から外れた検索があります: $($expectationProblems -join '、')") }
if ($fullExportProblems.Count -gt 0) { $failures.Add("全件を書けなかった出力があります: $($fullExportProblems -join '、')") }
if ($shareResult -and @($shareResult.Problems).Count -gt 0) { $failures.Add("共有フォルダの結果がローカルと合いません: $(@($shareResult.Problems) -join '、')") }
if ($limits -and @($limits.Problems).Count -gt 0) { $failures.Add("大きさかメモリのピークが上限を超えました: $(@($limits.Problems) -join '、')") }
if ($failures.Count -gt 0) { throw ($failures -join " ") }
} finally {
    $guardReport = finishWorkspaceGuard $workspaceGuard
}
if ($guardReport.ExitCode -ne 0) {
    throw ($guardReport.Lines -join "`n")
}
