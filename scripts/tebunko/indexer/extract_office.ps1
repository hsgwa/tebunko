# 1ファイルから文字を抽出して TSV に書き出す（Excel のセルは C# の部品か COM、Excel の図形・コメントと Word・PowerPoint はファイルを直接読む）。
# $excelMaxPath（Excelで開けるパスの長さの目安）は paths.ps1 で定義する（selectTmpDir でも使うため）

$excelExtraCells = 1000000  # 使用範囲がデータの範囲よりこのセル数以上広いシートは、データの範囲だけを一時シートにコピーしてから書き出す

# ----------------------------------------------------------------------------
# 暗号化されたファイルの扱い（office_protection.ps1・office_protection_view.ps1）
# ----------------------------------------------------------------------------

# 「形式の分からないバイナリ」（透過暗号化の製品の暗号文の見込み）をOfficeで開く予備を、アプリごとに使うかどうか。
# 実機で数秒以内に例外にならない・ダイアログが出るアプリは $false にする（docs/design/indexing/known-issues.md）
${officeFallbackEnabled} = @{ Word = $true; Excel = $true; PowerPoint = $true }

function testOfficeFallbackEnabled {
    param (
        [string]$appName
    )

    return [bool]${officeFallbackEnabled}[$appName]
}

function throwProtectionFailure {
    # 暗号化の判定で、Officeにまだ一度も触れていない状態の失敗にする。
    # invokeIngestTask（indexer_run.ps1）が、この印（Data の OfficeUntouched）を見て stopApp を呼ばずに済ませる
    # （IRM・パスワード付きのファイルが並んでも、そのたびにOfficeを起動し直さないため）
    param (
        [string]$message
    )

    $exception = New-Object System.Management.Automation.RuntimeException($message)
    $exception.Data["OfficeUntouched"] = $true
    throw $exception
}

function isOfficeRequiredException {
    # invokeIngestTask（indexer_run.ps1）と見分け方をそろえる（重複させない）
    param (
        [System.Exception]$exception
    )

    $base = $exception.GetBaseException()
    return ($base -is [System.OperationCanceledException] -and $base.Message -eq ${officeRequiredMessage})
}

function isOfficeAppInUseException {
    # invokeIngestTask（indexer_run.ps1）と見分け方をそろえる（重複させない）
    param (
        [System.Exception]$exception
    )

    $base = $exception.GetBaseException()
    return ($base -is [System.InvalidOperationException] -and $base.Message.EndsWith(${officeAppInUseMessage}))
}

function isPassthroughIngestException {
    # 見張りの時間切れ・「Officeが要る」・「利用者のOfficeが使用中」の例外は、暗号化の失敗として包み直さずそのまま通す
    param (
        [System.Exception]$exception
    )

    if ($script:officeWatchdog.State.TimedOut) {
        return $true
    }
    if (isOfficeRequiredException $exception) {
        return $true
    }
    if (isOfficeAppInUseException $exception) {
        return $true
    }
    return $false
}

function logProtectionKind {
    # 暗号化の判定の結果をインデックス作成ログに書く（Password・Rights・Unknownだけ。旧形式・ふつうのテキストは書かない）
    param (
        [string]$kind
    )

    if ($kind -eq "Password" -or $kind -eq "Rights" -or $kind -eq "Unknown") {
        writeIndexerLog "    暗号化の判定: $kind" "Yellow"
    }
}

# ----------------------------------------------------------------------------
# 抽出
# ----------------------------------------------------------------------------

function writeUnits {
    # ユニットごとに "<場所>.tsv" を出力し、出力したファイル数を返す（空のユニットは出力しない）。
    # 元のファイル名は、出力先のフォルダ名（インデクサが作業フォルダから移すときのフォルダ）になる
    param (
        [System.Collections.Specialized.OrderedDictionary]$units,
        [string]$outDir
    )

    $count = 0
    foreach ($unitName in $units.Keys) {
        $lines = New-Object System.Collections.Generic.List[string]
        foreach ($line in $units[$unitName]) {
            $line = $line.TrimEnd()
            if ($line -ne "") {
                $lines.Add($line)
            }
        }
        if ($lines.Count -eq 0) {
            continue
        }

        $path = Join-Path $outDir (toIndexFileName $unitName)
        writeIngestTsv $path (([string]::Join("`r`n", $lines.ToArray())) + "`r`n")
        $count++
    }
    return $count
}

function writeIngestTsv {
    # 取り込みで作る場所 1 つの TSV（中身 text。改行は CRLF・最後の行も CRLF で終わる）を、BOM 付きの UTF-8 で path に書く。
    # 取り込みのワーカーが本文をメモリで集めている間（$script:ingestTsvSink。invokeIngestTask）は、作業フォルダ（${tmpDir}）の直下の TSV を書かずに、
    # ファイル名 → 中身（ファイルを ReadAllText で読んだときと同じ文字列。BOM を除く）として集める（司令にメモリで渡す。docs/design/index-data/publish.md）。
    # 同じ名前は後から書いたもので上書きする（ファイルに書いたときと同じ）
    param (
        [string]$path,
        [string]$text
    )

    $sink = $script:ingestTsvSink
    if ($null -ne $sink -and (testIngestTmpDir ([System.IO.Path]::GetDirectoryName($path)))) {
        $sink[[System.IO.Path]::GetFileName($path)] = $text
        return
    }
    [System.IO.File]::WriteAllText((toLongPath $path), $text, ${utf8Bom})
}

function testIngestTmpDir {
    # フォルダ dir が作業フォルダ（${tmpDir}）か。どちらも完全なパスにそろえてから比べる（\\?\ の有無・. や .. ・区切りの違いで外さないため）
    param (
        [string]$dir
    )

    if (!${tmpDir} -or !$dir) {
        return $false
    }
    $full = { param ($path) [System.IO.Path]::GetFullPath((fromLongPath $path)).TrimEnd("\") }
    return (testSameName (& $full $dir) (& $full ${tmpDir}))
}

function writeExcelSheetTsv {
    # Excel が保存したシートの TSV（UTF-16。inputPath）を整え（formatTsvFile。prettyTsv と同じ）、取り込みの TSV（outputPath）として書く（writeIngestTsv）。
    # 中身が空なら書かずに $false を返す
    param (
        [string]$inputPath,
        [string]$outputPath,
        [int]$firstRow,
        [int]$firstColumn
    )

    $content = formatTsvFile $inputPath $firstRow $firstColumn
    if ($content -eq "") {
        return $false
    }
    writeIngestTsv $outputPath "${content}`r`n"
    return $true
}

function copyDataRangeToTempSheet {
    # 使用範囲（UsedRange）が実際のデータよりずっと広いシートのために、データのある範囲だけを
    # 同じブックの一時シートへ同じ位置でコピーし、その一時シートを返す。縮める必要が無い・できない場合は $null を返す。
    #
    # 最終行・右端のセルに書式だけが残っていると使用範囲がシート全体になり、Excelのテキスト保存が
    # 空セルのタブだけで数GBを書き出して制限時間も超える（実測: 10分で6GB、終わらない）。
    # 元のシートの行・列は削除しない（そこを参照する数式が #REF! になり、ほかのシートの表示値まで変わるため）。
    param (
        $workbook,
        $worksheet
    )

    $usedRange = $worksheet.UsedRange
    try {
        $firstRow = $usedRange.Row
        $firstColumn = $usedRange.Column
        $usedLastRow = $firstRow + $usedRange.Rows.Count - 1
        $usedLastColumn = $firstColumn + $usedRange.Columns.Count - 1
    } finally {
        releaseComObject $usedRange
    }

    # 使用範囲そのものが縮める基準より狭ければ、データの範囲を探すまでもない（ほとんどのシート）。
    # 大きいシートでは Find に時間がかかるため、シートごとに呼ばないようにする
    $usedCells = [double]($usedLastRow - $firstRow + 1) * ($usedLastColumn - $firstColumn + 1)
    if ($usedCells -lt $excelExtraCells) {
        return $null
    }

    # 値・数式のある最後の行・列を探す（書式だけのセルには当たらない）。
    # 引数: What, After, LookIn（-4123 = xlFormulas）, LookAt, SearchOrder（1 = xlByRows / 2 = xlByColumns）, SearchDirection（2 = xlPrevious）
    $topLeft = $worksheet.Range("A1")
    $cells = $worksheet.Cells
    try {
        $found = $cells.Find("*", $topLeft, -4123, [Type]::Missing, 1, 2)
        $dataLastRow = if ($found) { $found.Row } else { 0 }
        $found = $cells.Find("*", $topLeft, -4123, [Type]::Missing, 2, 2)
        $dataLastColumn = if ($found) { $found.Column } else { 0 }
    } finally {
        releaseComObject $cells
        releaseComObject $topLeft
    }

    # 値のあるセルが無い（書式だけのシート）場合は、そのまま書き出して空のTSVとして扱う
    if ($dataLastRow -lt $firstRow -or $dataLastColumn -lt $firstColumn) {
        return $null
    }

    # セル数は int を超えるため double で数える（シート全体は約 172 億セル）
    $dataCells = [double]($dataLastRow - $firstRow + 1) * ($dataLastColumn - $firstColumn + 1)
    if (($usedCells - $dataCells) -lt $excelExtraCells) {
        return $null
    }

    # 数式の参照先がずれないよう、コピー先は元と同じ位置（行・列）にする
    $temp = $null
    try {
        $temp = $workbook.Worksheets.Add()
        $source = $worksheet.Range($worksheet.Cells.Item($firstRow, $firstColumn), $worksheet.Cells.Item($dataLastRow, $dataLastColumn))
        try {
            [void]$source.Copy($temp.Cells.Item($firstRow, $firstColumn))
        } finally {
            releaseComObject $source
        }
        return $temp
    } catch {
        # ブックの構成が保護されている場合など。元のシートをそのまま書き出す（時間切れで失敗することがある）
        writeIndexerLog "    $($worksheet.Name) の使用範囲を縮められませんでした: $($_.Exception.Message)" "Yellow"
        if ($temp) {
            [void]$temp.Delete()
            releaseComObject $temp
        }
        return $null
    }
}

function extractWorkbook {
    # Excelファイルをシートごとに作業フォルダへTSV出力し、出力したシート数を返す。timing はコピーの時間を足す入れ物（invokeWithSourceCopy）
    param (
        [string]$sourcePath, [hashtable]$timing = $null
    )

    $bookName = [System.IO.Path]::GetFileName($sourcePath)

    # 元のファイルに影響を出さないよう、作業フォルダにコピーしてからコピーを開く
    # （Excelで開いている間、元のファイルを利用者が上書き保存・移動できなくなるのを防ぐ。長いパスのファイルも開ける）。
    # ファイル名を参照する数式（CELL("filename") 等）の表示値が変わらないよう、コピーは元と同じファイル名にする。
    # 作業フォルダ＋ファイル名が長すぎてExcelで開けない場合だけ、短い名前にする。
    # コピーはブックを閉じた後に削除する（invokeWithSourceCopy。開けずに例外になった場合もその場で消しに行く）
    $copyPath = Join-Path $tmpDir $bookName
    if ($copyPath.Length -ge $excelMaxPath) {
        $copyPath = Join-Path $tmpDir ("source" + [System.IO.Path]::GetExtension($sourcePath))
    }
    $read = invokeWithSourceCopy $sourcePath $copyPath {
        $openPath = $copyPath

        # 図形・コメントの文字は、テキスト保存には出ないため、新形式（ZIP）のブックを直接読む（Excel より速い）。
        # 旧形式（.xls）・パスワード付きのブックは ZIP ではないため読まない。
        # 読めなくてもセルの値は取り込めるため、インデックス作成ログに記録して続ける
        $objectUnits = $null
        $protection = $null
        if (isZipFile $copyPath) {
            $objectUnits = readWorkbookObjects $copyPath
        } else {
            # IRM・秘密度ラベルの暗号化は、Excelを起動せずに失敗にする（サインイン画面を防ぐ）。
            # パスワード付き（既定のパスワードで暗号化されたブックを含む）は、今までどおりExcelに任せる。
            # 「形式の分からないバイナリ」（透過暗号化の製品の暗号文の見込み）は、アプリごとの切り替えが $false なら
            # Excelを起動せずに失敗にする
            $protection = getOfficeFileProtection $copyPath
            logProtectionKind $protection
            if ($protection -eq "Rights") {
                throwProtectionFailure (getProtectionFailureText "Rights")
            }
            if ($protection -eq "Unknown" -and !(testOfficeFallbackEnabled "Excel")) {
                throwProtectionFailure (getProtectionFailureText "Unknown")
            }
        }

        # 読み取り専用・リンク更新なしで開く。
        # パスワード付きのファイルは、ダイアログを出さずにエラーとするためダミーのパスワードを渡す。
        # 「形式の分からないバイナリ」で開けなかったときは、元の例外をログに書いて文言を言い換える
        # （見張りの時間切れ・「Officeが要る」・「利用者のOfficeが使用中」の例外はそのまま通す）
        $workbooks = (getApp "Excel").Workbooks
        try {
            try {
                $wb = $workbooks.Open($openPath, 0, $true, [Type]::Missing, "dummy", "dummy", $true)
            } catch {
                if ($protection -ne "Unknown" -or (isPassthroughIngestException $_.Exception)) {
                    throw
                }
                writeIndexerLog "    予備の読み取りに失敗しました: $(describeIngestError $_.Exception)" "Yellow"
                throw (getProtectionFailureText "Unknown")
            }
        } finally {
            releaseComObject $workbooks
        }

        # 「形式の分からないバイナリ」は、開けた後のブックの形式（テキスト・HTML・CSVでない）も確かめる。
        # ほかの種類（HTML の .xls など）には当てない（本来読めているものまで失敗にしないため）
        if ($protection -eq "Unknown" -and !(testWorkbookFormat $wb.FileFormat)) {
            $wb.Close($false)
            releaseComObject $wb
            throw (getProtectionFailureText "Unknown")
        }

        $sheets = New-Object System.Collections.Generic.List[object]
        try {
            $worksheets = $wb.Worksheets
            foreach ($ws in @($worksheets)) {
                try {
                    # 非表示シートは除外（-1 = xlSheetVisible。0 = 非表示、2 = 完全に非表示）
                    if ($ws.Visible -ne -1) {
                        continue
                    }

                    # Excelは [ ] を含むパスに保存できないため、一時ファイル名で保存し、整形時にリネームする
                    $tmpPath = Join-Path $tmpDir ("sheet{0}.tmp" -f $ws.Index)
                    $tsvPath = Join-Path $tmpDir (toIndexFileName $ws.Name)

                    # 使用範囲が実際のデータよりずっと広いシートは、データの範囲だけを一時シートにコピーしてから書き出す
                    $temp = copyDataRangeToTempSheet $wb $ws
                    $target = if ($temp) { $temp } else { $ws }
                    try {
                        # Excelは使用範囲（UsedRange）の左上のセルから出力するため、整形時にA1からの位置に戻せるよう控えておく。
                        # 一時シートは書式だけのセルが無く、元のシートより使用範囲が狭いことがあるため、書き出すシートから取る
                        $usedRange = $target.UsedRange
                        try {
                            $firstRow = $usedRange.Row
                            $firstColumn = $usedRange.Column
                        } finally {
                            releaseComObject $usedRange
                        }

                        [void]$target.Activate()
                        # 42 = xlUnicodeText。10 番目の引数 Local を True にして、日付・通貨などを画面の表示と同じ地域の設定の規則で書かせる
                        # （付けないと英語（米国）の規則で書く。C# の部品の読み手の画面の表示の字の型と同じ字。Excel の答え tests\testdata\xlsx_answers の local\）
                        $missing = [Type]::Missing
                        [void]$target.SaveAs($tmpPath, 42, $missing, $missing, $missing, $missing, $missing, $missing, $missing, $true)
                    } finally {
                        if ($temp) {
                            # 一時シートは、次のシートの Index がずれないようすぐ削除する（ブックは保存せずに閉じる）
                            [void]$temp.Delete()
                            releaseComObject $temp
                        }
                    }
                    $sheets.Add(@($tmpPath, $tsvPath, $firstRow, $firstColumn))
                } finally {
                    releaseComObject $ws
                }
            }
            releaseComObject $worksheets
        } finally {
            # 保存したファイルはブックを閉じるまでロックされている
            $wb.Close($false)
            releaseComObject $wb
        }
        @{ Sheets = $sheets; ObjectUnits = $objectUnits }
    } $null $timing
    $sheets = $read.Sheets
    $objectUnits = $read.ObjectUnits

    $count = 0
    foreach ($sheet in $sheets) {
        # 透過暗号化の製品が、Excelの保存したこの一時ファイルまで暗号化していないかを確かめる。
        # ブックを閉じた後（このループ）でないと、保存したファイルはExcelがロックしていて読めない
        if (!(testOfficeOutput (readFileHead $sheet[0]) "UnicodeText")) {
            throw ${officeOutputEncryptedMessage}
        }
        if (writeExcelSheetTsv $sheet[0] $sheet[1] $sheet[2] $sheet[3]) {
            $count++
        }
        Remove-Item -LiteralPath $sheet[0] -Force
    }
    if ($null -ne $objectUnits) {
        $count += writeUnits $objectUnits $tmpDir
    }
    return $count
}

function readWorkbookObjects {
    # 新形式（ZIP）のブック（作業フォルダのコピー）の図形・コメント・ヘッダー/フッターを読み（readWorkbookObjectUnits）、ユニットを返す。
    # 読めなくてもセルの値は取り込めるため、インデックス作成ログに記録して $null を返す（例外にしない）
    param (
        [string]$copyPath
    )

    $objectUnits = $null
    $chartFailures = New-Object System.Collections.Generic.List[string]
    $chartSizeFailures = New-Object System.Collections.Generic.List[object]
    try {
        $objectUnits = readWorkbookObjectUnits $copyPath $chartFailures $chartSizeFailures
    } catch {
        # サイズの上限を超えたとき（ZipSizeLimitException）は、原因を調べられるよう部品名・大きさ・
        # 部品ごとか合計かをインデックス作成のログに書く。画面には出さない（悪用のヒントになるため）
        writeZipSizeLimitLog $_.Exception
        writeIndexerLog "    図形・コメントを読み取れませんでした: $($_.Exception.Message)" "Yellow"
    }
    # 1つのグラフ・SmartArt・シートのヘッダー/フッターが読めなくても、そこだけを空にしてほかは読む（readWorkbookObjectUnits）。
    # shared/ はツールを知らないため、読めなかった部品の名前・サイズの上限の詳細をここでログに書く
    foreach ($sizeFailure in $chartSizeFailures) {
        writeZipSizeLimitLog $sizeFailure
    }
    foreach ($failure in $chartFailures) {
        writeIndexerLog "    一部を読み取れませんでした: $failure" "Yellow"
    }
    return $objectUnits
}

function ingestWorkbook {
    # Excel のブックを取り込み、作業フォルダに出力した TSV の数を返す。timing はコピーの時間を足す入れ物（invokeWithSourceCopy）。
    # 新形式のブック（.xlsx・.xlsm）は、C# の部品（getNativeCore）があれば、先に C# の読み手で読む（readWorkbookWithNative）。
    # C# が読まなかったブック（今の字と同じになると確かめていない作り。getXlsxNativeRoute）・C# の部品が無いときは、
    # Office を持たないワーカーなら「Office が要る」の例外にして Excel の持ち主に回し、Excel を使えるなら今までどおり Excel で読む（extractWorkbook）。
    # Excel の持ち主に回されたブック・Office が要ると決めて渡されたブック（$script:officeAssigned）は、C# で読み直さずに Excel で読む
    param (
        [string]$sourcePath, [hashtable]$timing = $null
    )

    $core = $null
    if (!$script:officeAssigned -and (testNativeXlsxExtension $sourcePath)) {
        $core = getNativeCore
    }
    if ($null -ne $core) {
        $count = readWorkbookWithNative $core $sourcePath $timing
        if ($count -ge 0) {
            return $count
        }
    }
    if ($script:officeUnavailable) {
        throw (New-Object System.OperationCanceledException ${officeRequiredMessage})
    }
    return (extractWorkbook $sourcePath -timing $timing)
}

# C# の部品のブックの読み手（readNativeXlsx）に渡す、部品 1 つと 1 冊の合計の展開後の大きさの上限（バイト）と、1 冊の読んだ字の量の上限（字）。
# 読み手はシートを流して読むが、読んだ字（TSV）は 1 冊ぶん持つので、取り込みのワーカーが並んでもメモリが膨らみすぎないよう、
# 部品と合計は図形などの読み手の上限（office_reader.ps1 の zipPartMaxBytes・zipTotalMaxBytes）より小さくし、字の量にも上限を置く
# （共有文字列を繰り返し指すと、部品の大きさによらず字が膨らむ）。超えたブックは理由 size で Excel に回す
$script:xlsxNativePartMaxBytes = 32MB
$script:xlsxNativeTotalMaxBytes = 96MB
$script:xlsxNativeTextMaxChars = 16000000

function getXlsxNativeReadLimits {
    # C# の部品のブックの読み手に渡す上限 @{ PartMaxBytes; TotalMaxBytes; TextMaxChars }（部品と合計は、上の値と図形などの読み手の上限の小さい方）
    return @{
        PartMaxBytes = [Math]::Min([long]$script:xlsxNativePartMaxBytes, [long]$script:zipPartMaxBytes)
        TotalMaxBytes = [Math]::Min([long]$script:xlsxNativeTotalMaxBytes, [long]$script:zipTotalMaxBytes)
        TextMaxChars = [long]$script:xlsxNativeTextMaxChars
    }
}

function readWorkbookWithNative {
    # 新形式のブックを C# の部品のブックの読み手（readNativeXlsx）の画面の表示の字の型で読み、シートの TSV（Excel の道の Local を付けたテキスト保存 →
    # formatTsv と同じ字。PC の地域の設定が日本語（ja-JP）でなければ、C# は読まずに理由 locale で Excel に回す）と、
    # 図形・コメント・ヘッダー/フッターの TSV（要るときだけ readWorkbookObjects）を作業フォルダに出力して、出力した数を返す。
    # Excel に回すと決めたブック（getXlsxNativeRoute）は何も出力せずに -1 を返す。
    # timing を渡すと、C# で読んだか（"C#"）・Excel に回した理由の名前を timing['NativeXlsx'] に入れる（司令が IngestTiming で数え、取り込みの終わりのログに書く）
    param (
        $core,
        [string]$sourcePath,
        [hashtable]$timing = $null
    )

    # 元のファイルに影響を出さないよう、作業フォルダにコピーしてからコピーを読む（Word・PowerPoint と同じ。名前は字に効かないので決まった名前にする）
    $copyPath = Join-Path $tmpDir ("source" + [System.IO.Path]::GetExtension($sourcePath))
    $read = invokeWithSourceCopy $sourcePath $copyPath {
        $limits = getXlsxNativeReadLimits
        $native = readNativeXlsx $core (toLongPath $copyPath) $limits.PartMaxBytes $limits.TotalMaxBytes $script:xmlMaxDepth -display -textMaxChars $limits.TextMaxChars
        $route = getXlsxNativeRoute $native
        $objectUnits = $null
        if (!$route -and $native.NeedsObjectReader) {
            $objectUnits = readWorkbookObjects $copyPath
        }
        @{ Route = $route; Detail = [string]$native.Reason; Sheets = $native.Sheets; ObjectUnits = $objectUnits }
    } $null $timing
    if ($null -ne $timing) {
        $timing['NativeXlsx'] = $(if ($read.Route) { $read.Route } else { "C#" })
    }
    if ($read.Route) {
        # どの作り・書式で回したかを、ファイルごとに 1 行残す（影の運転の結果で Excel に回す条件を直すときの手がかり）
        writeIndexerLog "    Excel で読みます（高速化モジュールで読めない作り: $(if ($read.Detail) { $read.Detail } else { $read.Route })）"
        return -1
    }

    $count = 0
    foreach ($sheet in $read.Sheets) {
        # C# の中身は Excel の道の formatTsv の後と同じ字（末尾の改行なし。空のシートは入らない）。Excel の道（writeExcelSheetTsv）と同じく、CRLF を足して
        # 取り込みの TSV として書く（取り込みのワーカーではメモリに集めて司令に渡す。writeIngestTsv）
        writeIngestTsv (Join-Path $tmpDir (toIndexFileName $sheet.Name)) "$($sheet.Text)`r`n"
        # 書いたシートの字はすぐ手放す（大きいブックで、C# の答えの字と取り込みの TSV の字を両方持ち続けないため）
        $sheet.Text = $null
        $count++
    }
    if ($null -ne $read.ObjectUnits) {
        $count += writeUnits $read.ObjectUnits $tmpDir
    }
    return $count
}

function extractWithWord {
    # Wordで開き、.docx 形式で保存する（旧形式 .doc 等を読めるようにするため）。
    # $format を渡すと、自動判定に任せずその形式で開く（「形式の分からないバイナリ」を開くときだけ使う。
    # 文字コードを選ぶダイアログや、暗号文をテキストとして読むことを防ぐ）
    param (
        [string]$sourcePath,
        [string]$destPath,
        $format = [Type]::Missing
    )

    # 読み取り専用で開く。パスワード付きのファイルは、ダイアログを出さずにエラーとするためダミーのパスワードを渡す
    #   引数: FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument, PasswordTemplate,
    #         Revert, WritePasswordDocument, WritePasswordTemplate, Format, Encoding, Visible
    $documents = (getApp "Word").Documents
    try {
        $doc = $documents.Open($sourcePath, $false, $true, $false, "dummy", "dummy", $false, "dummy", "dummy", $format, [Type]::Missing, $false)
    } finally {
        releaseComObject $documents
    }

    try {
        # 保存時のページ区切り（ページ番号の目安）を正しく記録させるため、ページ割りを確定させてから保存する
        $doc.Repaginate()
        [void]$doc.SaveAs2($destPath, 12)  # 12 = wdFormatXMLDocument（.docx）
    } finally {
        $doc.Close(0)
        releaseComObject $doc
    }
}

function extractWithPowerPoint {
    # PowerPointで開き、.pptx 形式で保存する（旧形式 .ppt 等を読めるようにするため）
    param (
        [string]$sourcePath,
        [string]$destPath
    )

    # 読み取り専用・ウィンドウ無しで開く。
    # ファイル名の後ろに "::<パスワード>::" を付けると、パスワード付きのファイルはダイアログを出さずにエラーになる
    $presentations = (getApp "PowerPoint").Presentations
    try {
        $pres = $presentations.Open("${sourcePath}::dummy::", -1, 0, 0)  # ReadOnly, Untitled = False, WithWindow = False
    } finally {
        releaseComObject $presentations
    }

    try {
        [void]$pres.SaveAs($destPath, 24)  # 24 = ppSaveAsOpenXMLPresentation（.pptx）
    } finally {
        $pres.Close()
        releaseComObject $pres
    }
}

# 読み取りのスレッド（Office を持たない）なら $true。Office が要るファイルは「Office が要る」の例外にする
$script:officeUnavailable = $false
# 取り込みのワーカーが、Office を使うと決めて渡されたファイル（司令の getIngestApp・回し直し）を取り込んでいる間は $true。
# Excel のブックを C# の部品で読み直さずに Excel で読む（ingestWorkbook）。司令のスレッドで取り込むとき（ワーカーの数が 0）は $false のまま
$script:officeAssigned = $false
# Office が要るときの例外の文言（invokeIngestTask が見分けて、司令に回し直しを頼む）
${officeRequiredMessage} = "このファイルの更新には Excel・Word・PowerPoint が要ります。"

function setIngestOfficeMode {
    # 取り込みのワーカーに渡されたファイル 1 つ（task）が Office を使うか（task.Office）で、Office を持たない読み方にするかを決める（invokeIngestTask）。
    # Office を使わないファイルは Office を使わずに読み、読めなければ Office が要ると返す（Reroute）。task.Office が無い（司令のスレッドで取り込む）ときは変えない
    param (
        [hashtable]$task
    )

    if ($task.ContainsKey("Office")) {
        $script:officeUnavailable = !$task.Office
        $script:officeAssigned = [bool]$task.Office
    }
}

function extractWithOffice {
    # Word・PowerPointどちらかで新形式に変換する（呼び分けをまとめる）。
    # $wordFormat を渡すと、Wordはその形式に固定して開く（「形式の分からないバイナリ」のときだけ渡す）
    param (
        [bool]$isWord,
        [string]$copyPath,
        [string]$readPath,
        $wordFormat = [Type]::Missing
    )

    if ($isWord) {
        extractWithWord $copyPath $readPath $wordFormat
    } else {
        extractWithPowerPoint $copyPath $readPath
    }
}

function verifyOfficeOutputIsZip {
    # Officeが保存した出力（$readPath）の先頭がZIPかを確かめる。
    # 透過暗号化の製品がこの一時ファイルまで暗号化していないか（ふつうのファイルでも起こりうる）
    param (
        [string]$readPath
    )

    if (!(testOfficeOutput (readFileHead $readPath) "Zip")) {
        throw ${officeOutputEncryptedMessage}
    }
}

function extractDocument {
    # Word・PowerPointのファイルを場所（ページ・スライド）ごとに作業フォルダへTSV出力し、出力した数を返す。timing はコピーの時間を足す入れ物（invokeWithSourceCopy）
    param (
        [string]$sourcePath, [hashtable]$timing = $null
    )

    $isWord = ((getAppName $sourcePath) -eq "Word")
    $appName = $(if ($isWord) { "Word" } else { "PowerPoint" })

    # 元のファイルに影響を出さないよう、作業フォルダにコピーしてからコピーを読む（読んでいる間も、利用者が上書き保存・移動できる）。
    # 新形式（ZIP）はコピーをそのまま読む。
    # 旧形式・パスワード付き・拡張子と中身が異なるファイルは、Word・PowerPointで新形式に変換してから読む。
    # コピーと、読む処理の途中で作る作業ファイル（付け替えたコピー・変換後のファイル）は、invokeWithSourceCopy が最後に消す
    $copyPath = Join-Path $tmpDir ("source" + [System.IO.Path]::GetExtension($sourcePath))
    $readPath = $copyPath
    $workFiles = New-Object System.Collections.Generic.List[string]
    $units = invokeWithSourceCopy $sourcePath $copyPath {
        if (!(isZipFile $copyPath)) {
            $protection = getOfficeFileProtection $copyPath
            logProtectionKind $protection

            # パスワード付き（新形式）・IRM・秘密度ラベルの暗号化は、Office を使わずに失敗にする
            # （Word・PowerPointはサインイン画面が出ないようにするため。Excelは別処理で今のまま）
            if ($protection -eq "Password" -or $protection -eq "Rights") {
                throwProtectionFailure (getProtectionFailureText $protection)
            }

            if ($protection -eq "Unknown") {
                # 「形式の分からないバイナリ」（透過暗号化の製品の暗号文の見込み）。
                # アプリごとの切り替えが $false なら、Officeを使わずに失敗にする
                if (!(testOfficeFallbackEnabled $appName)) {
                    throwProtectionFailure (getProtectionFailureText "Unknown")
                }
                # 読み取りのスレッド（Office を持たない）では、Office の持ち主のワーカーに回す
                if ($script:officeUnavailable) {
                    throw (New-Object System.OperationCanceledException ${officeRequiredMessage})
                }

                # 拡張子は元のまま変えない（付け替えると、Wordが文字コードを尋ねる・PowerPointがアウトラインとして
                # 開くことがあるため）。Wordは形式を拡張子に合わせて固定し、自動判定に任せない
                $readPath = Join-Path $tmpDir $(if ($isWord) { "converted.docx" } else { "converted.pptx" })
                $workFiles.Add($readPath)
                $wordFormat = getWordOpenFormat ([System.IO.Path]::GetExtension($copyPath))
                try {
                    extractWithOffice $isWord $copyPath $readPath $wordFormat
                } catch {
                    if (isPassthroughIngestException $_.Exception) {
                        throw
                    }
                    writeIndexerLog "    予備の読み取りに失敗しました: $(describeIngestError $_.Exception)" "Yellow"
                    throw (getProtectionFailureText "Unknown")
                }
                verifyOfficeOutputIsZip $readPath
            } else {
                # Legacy（旧形式・権限保護と分からないCFB）・Text（空・RTF・HTML・UTF-8・UTF-16等）は今と同じ

                # PowerPointは、プレゼンテーションではないファイル（中身がテキスト等）もアウトラインとして開き、
                # 文字化けした内容になるため、旧形式（複合ドキュメント形式）でなければ取り込まない。
                # Wordはテキスト・HTML・RTFも正しく読めるため、そのまま Word で開く
                if (!$isWord -and !(isCompoundFile $copyPath)) {
                    throw "ファイルが壊れているか、PowerPointのファイルではありません（新形式（ZIP）でも旧形式でもない内容です）。"
                }

                # 読み取りのスレッド（Office を持たない）では、Office の持ち主のワーカーに回す（indexer_run.ps1 の runIngestWorker・invokeIngestTask）
                if ($script:officeUnavailable) {
                    throw (New-Object System.OperationCanceledException ${officeRequiredMessage})
                }

                # Word・PowerPointは拡張子と中身が異なるファイル（中身が .doc の .docx 等）を開けないため、
                # コピーに旧形式の拡張子を付け直してから開く
                if ($isWord) {
                    $legacyPath = Join-Path $tmpDir "source.doc"
                    $readPath = Join-Path $tmpDir "converted.docx"
                } else {
                    $legacyPath = Join-Path $tmpDir "source.ppt"
                    $readPath = Join-Path $tmpDir "converted.pptx"
                }
                if (!(testSameName $legacyPath $copyPath)) {
                    [System.IO.File]::Move($copyPath, $legacyPath)
                    $copyPath = $legacyPath
                    $workFiles.Add($copyPath)
                }
                $workFiles.Add($readPath)

                extractWithOffice $isWord $copyPath $readPath
                verifyOfficeOutputIsZip $readPath
            }
        }

        # 埋め込んだファイルが読めなくても、その埋め込みだけを読まずに続ける（readDocxUnits・readPptxUnits）。
        # shared/ はツールを知らないため、読めなかった部品の名前・サイズの上限の詳細をここでログに書く
        $embedFailures = New-Object System.Collections.Generic.List[string]
        $embedSizeFailures = New-Object System.Collections.Generic.List[object]
        $units = readDocumentUnits $isWord $readPath $embedFailures $embedSizeFailures $timing
        foreach ($sizeFailure in $embedSizeFailures) {
            writeZipSizeLimitLog $sizeFailure
        }
        foreach ($failure in $embedFailures) {
            writeIndexerLog "    埋め込みを読み取れませんでした: $failure" "Yellow"
        }
        $units
    } $workFiles $timing
    return (writeUnits $units $tmpDir)
}

function readDocumentUnits {
    # Word・PowerPoint の新形式（ZIP）の文書を読み、場所ごとの行（ユニット）を返す。
    # C# の部品（getNativeCore）が使えれば C# の読み手で読み、使えない・C# が読まなかった（埋め込みがある・壊れている・大きさの上限を超えたなど）ときは、
    # 今の PowerShell の読み手（readDocxUnits・readPptxUnits）で読む。どちらで読んでも結果は同じ（tests\tebunko\core\native_office.Tests.ps1）。
    # timing（hashtable。既定 $null）を渡すと、C# の部品を使えたときに、C# で読んだか（"C#"）・読み直しの理由の種類を timing['Native'] に入れる
    # （司令が IngestTiming で数え、取り込みの終わりのログに書く）
    param (
        [bool]$isWord,
        [string]$readPath,
        [System.Collections.Generic.List[string]]$failures,
        [System.Collections.Generic.List[object]]$sizeFailures,
        [hashtable]$timing = $null
    )

    $core = getNativeCore
    if ($null -ne $core) {
        $native = readNativeOfficeUnits $core (toLongPath $readPath) $(if ($isWord) { "docx" } else { "pptx" }) $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth
        if ($null -ne $timing) {
            $timing['Native'] = $(if ($null -ne $native.Units) { "C#" } else { $native.Reason })
        }
        if ($null -ne $native.Units) {
            return $native.Units
        }
    }
    if ($isWord) {
        return (readDocxUnits $readPath $failures $sizeFailures)
    }
    return (readPptxUnits $readPath $failures $sizeFailures)
}

function readWorkbookObjectUnits {
    # Excel の新形式（ZIP）のブックの図形・コメント・ヘッダー/フッターを読み、場所ごとの行（ユニット）を返す（セルの値は読まない）。
    # C# の部品（getNativeCore）が使えれば C# の読み手で読み、使えない・C# が読まなかった（読めない部品がある・上限を超えた・壊れているなど）ときは、
    # 今の PowerShell の読み手（readXlsxObjectUnits）で読む。読めなかった部品の記録（failures・sizeFailures）と例外は、PowerShell の読み手が作る。
    # どちらで読んでも結果は同じ（tests/tebunko/core/native_xlsx_objects.Tests.ps1）
    param (
        [string]$path,
        [System.Collections.Generic.List[string]]$failures,
        [System.Collections.Generic.List[object]]$sizeFailures
    )

    $core = getNativeCore
    if ($null -ne $core) {
        $native = readNativeOfficeUnits $core (toLongPath $path) "xlsx" $script:zipPartMaxBytes $script:zipTotalMaxBytes $script:xmlMaxDepth $script:zipSheetStreamMaxBytes
        if ($null -ne $native.Units) {
            return $native.Units
        }
    }
    return (readXlsxObjectUnits $path $failures $sizeFailures)
}

function ingestFile {
    # 1ファイルを取り込み、作成したTSVの数を返す。timing（hashtable。既定 $null）は、コピーの時間の合計を timing['CopyMs'] に足す入れ物で、各入口から invokeWithSourceCopy へそのまま渡す。
    # テキストの拡張子（textExtensions）・PDF の拡張子（pdfExtensions）は Office を使わずに読んで取り込む（extract_text.ps1・extract_pdf.ps1）
    param (
        [string]$sourcePath,
        [hashtable]$timing = $null
    )

    if (testTextExtension $sourcePath) {
        return (extractTextFile $sourcePath $tmpDir -timing $timing)
    }
    if (testPdfExtension $sourcePath) {
        return (extractPdfFile $sourcePath $tmpDir -timing $timing)
    }
    if ((getAppName $sourcePath) -eq "Excel") {
        return (ingestWorkbook $sourcePath -timing $timing)
    }
    return (extractDocument $sourcePath -timing $timing)
}
