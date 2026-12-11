# .xlsx の合成の試験ブックのうち、Excel（COM）で作るものの仕様（xlsx_corpus_spec.ps1 が読む）。
# Build は param ($app, $path) の scriptblock で、ブックを作って $path に保存する（開いたブックは呼ぶ側が閉じる）。
# 作った後に scrub_personal.ps1 が作成者名などを取り除く。手順の文が仕様の印になるので、変えたブックだけが作り直される。
# 開くたびに値が変わる揮発性の関数は、答えを作らないブック（book_xl_volatile）にだけ入れる。

function getExcelLayoutSpecs {
    # Excel で作るブックのうち、作りの軸（結合・テーブル・ピボット・コメント）
    $read = @("save", "local")
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($name, $expect, $answers, $flags, $dims, $note, $build, $ext = ".xlsx") $specs.Add(@{ Name = $name; Ext = $ext; Maker = "excel"; Expect = $expect; Answers = $answers; Flags = $flags; Dims = $dims; Note = $note; Build = $build }) }

    & $add "book_xl_layout" "read" $read @() @("struct.merged", "struct.hidden.rowcol", "struct.outline", "struct.autofilter", "struct.names") "Excel で作る: 結合・非表示の行と列・アウトライン（畳む）・フィルタで隠れた行・名前" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "作り"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" (getCorpusSalesRows)
        [void]$ws.Range("H1:I2").Merge()
        setCorpusValue $ws.Range("H1") "結合の左上"
        $ws.Rows.Item(4).Hidden = $true
        $ws.Columns.Item(3).Hidden = $true
        [void]$ws.Rows.Item("6:7").Group()
        [void]$ws.Outline.ShowLevels(1)
        [void]$ws.Range("A1:F9").AutoFilter(2, "営業")
        [void]$wb.Names.Add("税率", "=0.1")
        $ws.Range("H4").Formula = "=SUM(F2:F9)*税率"
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_table" "read" $read @("cf-numfmt") @("struct.table", "struct.table.totals", "cell.formula.structured") "Excel で作る: テーブル（集計行・計算列・構造化参照）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "表"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" (getCorpusSalesRows)
        $table = $ws.ListObjects.Add(1, $ws.Range("A1:F9"), [Type]::Missing, 1)
        $table.Name = "売上"
        $column = $table.ListColumns.Add()
        $column.Name = "税込"
        $column.DataBodyRange.Formula = "=[@金額]*1.1"
        $table.ShowTotals = $true
        $table.ListColumns.Item(6).TotalsCalculation = 1
        $table.ListColumns.Item(4).TotalsCalculation = 2
        $ws.Range("A1:A9").NumberFormat = "yyyy/m/d"
        $ws.Range("I2").Formula = "=SUM(売上[金額])"
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_pivot" "read" $read @() @("struct.pivot") "Excel で作る: ピボットテーブル" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "元"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" (getCorpusSalesRows)
        $pivotSheet = $wb.Worksheets.Add([Type]::Missing, $ws)
        $pivotSheet.Name = "集計"
        $cache = $wb.PivotCaches().Create(1, "元!R1C1:R9C6")
        $pivot = $cache.CreatePivotTable("集計!R3C1", "PT1")
        $pivot.PivotFields("区分").Orientation = 1
        [void]$pivot.AddDataField($pivot.PivotFields("金額"), "合計 / 金額", -4157)
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_comments" "read" $read @("objects") @("struct.comments", "struct.threaded") "Excel で作る: メモとスレッドのコメント（作成者は取り除く）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "コメント"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@("項目", "値"), @("東", 100), @("西", 200))
        [void]$ws.Range("B2").AddComment("メモの 1 行目`n2 行目")
        $thread = $ws.Range("B3").AddCommentThreaded("スレッドの最初")
        [void]$thread.AddReply("返信")
        $wb.SaveAs($path, 51)
    }
    return $specs.ToArray()
}

function getExcelObjectSpecs {
    # Excel で作るブックのうち、作りの軸（入力規則とリンク・画像と図形・ヘッダー/フッター・保護）
    $read = @("save", "local")
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($name, $expect, $answers, $flags, $dims, $note, $build, $ext = ".xlsx") $specs.Add(@{ Name = $name; Ext = $ext; Maker = "excel"; Expect = $expect; Answers = $answers; Flags = $flags; Dims = $dims; Note = $note; Build = $build }) }

    & $add "book_xl_validation_links" "read" $read @() @("struct.validation", "struct.hyperlink") "Excel で作る: 入力規則（リスト・メッセージ）とハイパーリンク（URL・メール・シートの中・HYPERLINK 関数）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "規則"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValue $ws.Range("A1") "東"
        $validation = $ws.Range("A1:A5").Validation
        $validation.Add(3, 1, 1, "東,西,南,北")
        $validation.InputMessage = "方角を選ぶ"
        setCorpusValue $ws.Range("B1") 5
        $ws.Range("B1").Validation.Add(1, 1, 1, "1", "10")
        [void]$ws.Hyperlinks.Add($ws.Range("C1"), "https://example.com/", [Type]::Missing, "ヒント", "例のサイト")
        [void]$ws.Hyperlinks.Add($ws.Range("C2"), "mailto:test@example.com", [Type]::Missing, [Type]::Missing, "メール")
        [void]$ws.Hyperlinks.Add($ws.Range("C3"), "", "規則!A1", [Type]::Missing, "シートの中")
        $ws.Range("C4").Formula = '=HYPERLINK("https://example.com/a","関数のリンク")'
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_images_shapes" "read" $read @("objects") @("struct.images", "struct.shapes", "struct.chart") "Excel で作る: 画像・図形・テキストボックス・グラフ" {
        param ($app, $path)
        Add-Type -AssemblyName System.Drawing
        $png = Join-Path ([System.IO.Path]::GetDirectoryName($path)) "picture.png"
        $bitmap = New-Object System.Drawing.Bitmap 8, 8
        try { for ($i = 0; $i -lt 8; $i++) { $bitmap.SetPixel($i, $i, [System.Drawing.Color]::Red) }; $bitmap.Save($png, [System.Drawing.Imaging.ImageFormat]::Png) } finally { $bitmap.Dispose() }
        $wb = newCorpusExcelBook $app "図"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@("項目", "売上"), @("東", 100), @("西", 80), @("南", 60))
        $picture = $ws.Shapes.AddPicture($png, 0, -1, 200, 10, 24, 24)
        $picture.AlternativeText = ""
        $box = $ws.Shapes.AddTextbox(1, 200, 60, 120, 40)
        $box.TextFrame2.TextRange.Text = "図形の文字"
        [void]$ws.Shapes.AddShape(1, 200, 120, 60, 30)
        $chart = $ws.ChartObjects().Add(10, 100, 180, 120).Chart
        $chart.SetSourceData($ws.Range("A1:B4"))
        $wb.SaveAs($path, 51)
        Remove-Item -LiteralPath $png -Force
    }
    & $add "book_xl_headerfooter" "read" $read @("objects") @("struct.headerfooter") "Excel で作る: ヘッダー/フッター" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "頭"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValue $ws.Range("A1") "本文"
        $ws.PageSetup.CenterHeader = "見出し &P / &N"
        $ws.PageSetup.LeftFooter = "フッター"
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_protection" "read" $read @() @("struct.protection") "Excel で作る: シートとブックの保護（数式を表示しない・ロック）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "保護"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@("値", 10), @("式", $null))
        $ws.Range("B2").Formula = "=B1*3"
        $ws.Range("B2").FormulaHidden = $true
        $ws.Range("B1").Locked = $false
        $ws.Protect("pw")
        $wb.Protect("pw", $true)
        $wb.SaveAs($path, 51)
    }
    return $specs.ToArray()
}

function getExcelSheetFeatureSpecs {
    # Excel で作るブックのうち、作りの軸（条件付き書式・スパークライン・ユーザー設定の XML・手動計算・右から左と 1904 年起点）
    $read = @("save", "local")
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($name, $expect, $answers, $flags, $dims, $note, $build, $ext = ".xlsx") $specs.Add(@{ Name = $name; Ext = $ext; Maker = "excel"; Expect = $expect; Answers = $answers; Flags = $flags; Dims = $dims; Note = $note; Build = $build }) }

    & $add "book_xl_condfmt" "read" $read @("cf-numfmt") @("struct.condfmt", "struct.condfmt.numfmt", "struct.condfmt.icononly") "Excel で作る: 条件付き書式（カラースケール・データバー・アイコンだけ・表示形式を変える）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "条件"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@(1, 10, 100, 1000), @(2, 20, 200, 2000), @(3, 30, 300, 3000))
        [void]$ws.Range("A1:A3").FormatConditions.AddColorScale(3)
        [void]$ws.Range("B1:B3").FormatConditions.AddDatabar()
        $icons = $ws.Range("C1:C3").FormatConditions.AddIconSetCondition()
        $icons.ShowIconOnly = $true
        $numberFormat = $ws.Range("D1:D3").FormatConditions.Add(1, 5, "=1500")
        $numberFormat.NumberFormat = '"大"0.0'
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_sparklines" "read" $read @() @("struct.sparklines") "Excel で作る: スパークライン" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "小さいグラフ"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@(1, 3, 2, 5), @(4, 1, 6, 2))
        [void]$ws.Range("E1:E2").SparklineGroups.Add(1, "小さいグラフ!A1:D2")
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_customxml" "read" $read @() @("struct.customxml") "Excel で作る: ユーザー設定の XML の部品" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "XML"
        setCorpusValue $wb.Worksheets.Item(1).Range("A1") "本文"
        [void]$wb.CustomXMLParts.Add('<root xmlns="urn:example"><v>データ</v></root>')
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_manualcalc" "read" $read @() @("book.calc.manual") "Excel で作る: 手動計算で、保存値が古いまま（Excel も計算し直さない）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "手動"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValue $ws.Range("A1") 1
        $ws.Range("B1").Formula = "=A1*2"
        $app.Calculation = -4135
        $app.CalculateBeforeSave = $false
        setCorpusValue $ws.Range("A1") 5
        $wb.SaveAs($path, 51)
        $app.CalculateBeforeSave = $true
    }
    & $add "book_xl_rtl_1904" "read" $read @() @("struct.rtl", "val.date.1904") "Excel で作る: 右から左のシートと 1904 年起点の日付" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "右から左"
        $wb.Date1904 = $true
        $ws = $wb.Worksheets.Item(1)
        $ws.Activate()
        $app.ActiveWindow.DisplayRightToLeft = $true
        setCorpusValues $ws "A1" @(@("مرحبا", 44197, -1, 0.5))
        $ws.Range("B1:D1").NumberFormat = "yyyy/m/d h:mm"
        $wb.SaveAs($path, 51)
    }
    return $specs.ToArray()
}

function getExcelFormulaSpecs {
    # Excel で作るブックのうち、数式の結果・エラーと、Excel が書く書式コード
    $read = @("save", "local")
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($name, $expect, $answers, $flags, $dims, $note, $build, $ext = ".xlsx") $specs.Add(@{ Name = $name; Ext = $ext; Maker = "excel"; Expect = $expect; Answers = $answers; Flags = $flags; Dims = $dims; Note = $note; Build = $build }) }

    & $add "book_xl_formulas" "read" $read @() @("cell.formula", "cell.formula.shared", "cell.formula.array", "cell.formula.dynamic", "cell.formula.datatable") "Excel で作る: 数式（共有・配列・動的配列のこぼれ・データテーブル・空の文字・エラー）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "数式"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@(1), @(2), @(3), @(4), @(5))
        $ws.Range("B1").Formula = "=A1*2"
        [void]$ws.Range("B1:B5").FillDown()
        $ws.Range("C1:C3").FormulaArray = "=A1:A3*10"
        $ws.Range("D1").Formula2 = "=SEQUENCE(3,2,45658,1)"
        $ws.Range("D1:E3").NumberFormat = "yyyy/m/d"
        $ws.Range("I1").Formula = '=""'

        $ws.Range("I2").Formula = "=1/0"
        $ws.Range("I3").Formula = "=NA()"
        $ws.Range("I4").Formula = "=1=1"
        $ws.Range("I5").Formula = '="文字"&A1'
        setCorpusValue $ws.Range("J1") 2
        $ws.Range("K1").Formula = "=J1*10"
        setCorpusValues $ws "L2" @(@(1), @(2), @(3))
        $ws.Range("M1").Formula = "=K1"
        [void]$ws.Range("L1:M4").Table([Type]::Missing, $ws.Range("J1"))
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_spill_errors" "reroute: rich-value" $read @() @("val.error.spill", "val.error.calc") "Excel で作る: #SPILL!・#CALC!（保存値は #VALUE! で、本当のエラーは値のメタデータ（vm）にあるので回す）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "こぼれ"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@(1), @(2), @(3))
        $ws.Range("C1").Formula2 = "=FILTER(A1:A3,A1:A3>100)"
        setCorpusValue $ws.Range("D2") "邪魔"
        $ws.Range("D1").Formula2 = "=SEQUENCE(3)"
        $ws.Range("E1").Formula2 = "=SEQUENCE(2)"
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_local_formats" "read" $read @() @("nf.local.excel", "nf.excel.normalized") "Excel で作る: 地域の設定の書式コード（NumberFormatLocal の G/標準・[赤]・ggge）を Excel が書く形" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "地域"
        $ws = $wb.Worksheets.Item(1)
        # 元年の書式（[$-ja-JP-x-gannen]）は、Excel が formatCode16 に書き、読み手は回すので rr_xl_gannen
        $codes = @('G/標準', '#,##0;[赤]-#,##0', '#,##0;[赤]\-#,##0', 'G/標準"個"', '[青]0;[赤]-0', 'yyyy"年"m"月"d"日"', 'ggge"年"m"月"d"日"', '[緑]G/標準', '[DBNum1]G/標準', '0.00_ ;[赤]\-0.00\ ', '[$-ja-JP]ggge"年"', '[色10]0.0', '¥#,##0;¥-#,##0', 'm"月"d"日"(aaa)', 'h:mm AM/PM', '[$-ja-JP]yyyy/m/d')
        $values = @(0, 1234.5678, -1234.5678, 45658.75, 32516, 43586)
        for ($i = 0; $i -lt $codes.Count; $i++) {
            $ws.Cells.Item($i + 1, 1).NumberFormat = "@"
            setCorpusValue $ws.Cells.Item($i + 1, 1) $codes[$i]
            for ($j = 0; $j -lt $values.Count; $j++) { setCorpusValue $ws.Cells.Item($i + 1, $j + 2) $values[$j] }
            $ws.Range($ws.Cells.Item($i + 1, 2), $ws.Cells.Item($i + 1, $values.Count + 1)).NumberFormatLocal = $codes[$i]
        }
        $wb.SaveAs($path, 51)
    }
    & $add "rr_xl_gannen" "reroute: unsupported-format: gannen" $read @() @("nf.gannen") "Excel で作る: 元年の書式（Excel の既定の和暦の書式は formatCode16 に [`$-ja-JP-x-gannen] を書く）× 元年の日付とほかの年の日付" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "元年"
        $ws = $wb.Worksheets.Item(1)
        $codes = @('[$-ja-JP-x-gannen]ggge"年"m"月"d"日";@', '[$-ja-JP-x-gannen]ggge"年"m"月"d"日"', '[$-ja-JP-x-gannen]ggge"年"', '[$-ja-JP-x-gannen]gge"年"m"月"d"日"')
        # 大正・昭和・平成・令和の元年の初日と末日、前の元号の最後の日、2 年目の初日、令和 7 年
        $values = @(4595, 9856, 9862, 32516, 32873, 43586, 43830, 32515, 43585, 32874, 43831, 45658)
        for ($i = 0; $i -lt $codes.Count; $i++) {
            $ws.Cells.Item($i + 1, 1).NumberFormat = "@"
            setCorpusValue $ws.Cells.Item($i + 1, 1) $codes[$i]
            for ($j = 0; $j -lt $values.Count; $j++) { setCorpusValue $ws.Cells.Item($i + 1, $j + 2) $values[$j] }
            $ws.Range($ws.Cells.Item($i + 1, 2), $ws.Cells.Item($i + 1, $values.Count + 1)).NumberFormatLocal = $codes[$i]
        }
        $wb.SaveAs($path, 51)
    }
    return $specs.ToArray()
}

function getExcelSheetSpecs {
    # Excel で作るブックのうち、シートの種類と揮発性の関数
    $read = @("save", "local")
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($name, $expect, $answers, $flags, $dims, $note, $build, $ext = ".xlsx") $specs.Add(@{ Name = $name; Ext = $ext; Maker = "excel"; Expect = $expect; Answers = $answers; Flags = $flags; Dims = $dims; Note = $note; Build = $build }) }

    & $add "book_xl_chartsheet" "read" $read @("objects") @("struct.chartsheet", "struct.chart") "Excel で作る: グラフシート（出さない）と埋め込みのグラフ" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "データ"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValues $ws "A1" @(@("月", "数"), @("1 月", 10), @("2 月", 20))
        $chart = $wb.Charts.Add()
        $chart.SetSourceData($ws.Range("A1:B3"))
        $chart.Name = "グラフ"
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_hidden_sheets" "read" $read @() @("struct.hidden.sheet", "struct.veryhidden") "Excel で作る: 非表示・完全に非表示のシート" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "見える"
        setCorpusValue $wb.Worksheets.Item(1).Range("A1") "見える"
        $hidden = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item(1))
        $hidden.Name = "隠し"
        setCorpusValue $hidden.Range("A1") "隠し"
        $hidden.Visible = 0
        $very = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item(2))
        $very.Name = "とても隠し"
        setCorpusValue $very.Range("A1") "とても隠し"
        $very.Visible = 2
        $wb.SaveAs($path, 51)
    }
    & $add "book_xl_volatile" "read" @() @("volatile") @("cell.formula.volatile") "Excel で作る: 揮発性の関数（開くたびに値が変わるので答えは作らない。保存値で読み、数える）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "揮発"
        $ws = $wb.Worksheets.Item(1)
        $ws.Range("A1").Formula = "=NOW()"
        $ws.Range("A2").Formula = "=RAND()"
        $ws.Range("A3").Formula = "=OFFSET(B1,0,0)"
        setCorpusValue $ws.Range("B1") 7
        $wb.SaveAs($path, 51)
    }
    return $specs.ToArray()
}

function getExcelFormSpecs {
    # Excel で作るブックのうち、保存の形
    $read = @("save", "local")
    $specs = New-Object System.Collections.Generic.List[object]
    $add = { param ($name, $expect, $answers, $flags, $dims, $note, $build, $ext = ".xlsx") $specs.Add(@{ Name = $name; Ext = $ext; Maker = "excel"; Expect = $expect; Answers = $answers; Flags = $flags; Dims = $dims; Note = $note; Build = $build }) }

    & $add "form_xlsm" "read" $read @() @("form.xlsm") "Excel で作る: マクロ有効ブック（.xlsm。マクロの部品は無い）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "マクロ有効"
        setCorpusValues $wb.Worksheets.Item(1) "A1" @(@("文字", 1.5, 45658))
        $wb.SaveAs($path, 52)
    } ".xlsm"
    & $add "form_xlsm_macrosheet" "reroute: sheet-type: xlMacrosheet" @() @() @("form.xlsm", "struct.macrosheet") "Excel で作る: Excel 4.0 のマクロのシート（.xlsm）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "S"
        setCorpusValue $wb.Worksheets.Item(1).Range("A1") 1
        $macro = $wb.Excel4MacroSheets.Add()
        $macro.Name = "マクロ"
        $wb.SaveAs($path, 52)
    } ".xlsm"
    & $add "form_xlsm_dialogsheet" "reroute: sheet-type: dialogsheet" @() @() @("form.xlsm", "struct.dialogsheet") "Excel で作る: Excel 5.0 のダイアログのシート（.xlsm）" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "S"
        setCorpusValue $wb.Worksheets.Item(1).Range("A1") 1
        $dialog = $wb.DialogSheets.Add()
        $dialog.Name = "ダイアログ"
        $wb.SaveAs($path, 52)
    } ".xlsm"
    & $add "form_strict" "reroute: strict" $read @() @("form.strict") "Excel で作る: Strict Open XML で保存" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "厳格"
        setCorpusValues $wb.Worksheets.Item(1) "A1" @(@("文字", 1.5, 45658))
        $wb.Worksheets.Item(1).Range("C1").NumberFormat = "yyyy/m/d"
        $wb.SaveAs($path, 61)
    }
    & $add "form_from_xls" "read" $read @() @("form.compat") "Excel で作る: .xls（互換モード）で保存したブックを開いて .xlsx に保存し直す" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "互換"
        setCorpusValues $wb.Worksheets.Item(1) "A1" (getCorpusSalesRows)
        $wb.Worksheets.Item(1).Range("A2:A9").NumberFormat = "yyyy/m/d"
        # この PC の Excel（日本語）は、NumberFormat も地域の設定の書き方（[赤]・G/標準）で受け取る
        $wb.Worksheets.Item(1).Range("E2:F9").NumberFormatLocal = '"¥"#,##0;[赤]"¥"\-#,##0'
        $xls = [System.IO.Path]::ChangeExtension($path, ".xls")
        $wb.SaveAs($xls, 56)
        $wb.Close($false)
        $old = $app.Workbooks.Open($xls)
        $old.SaveAs($path, 51)
        $old.Close($false)
        Remove-Item -LiteralPath $xls -Force
    }
    & $add "form_showformulas" "reroute: show-formulas" $read @() @("struct.showformulas") "Excel で作る: 数式を表示するシート" {
        param ($app, $path)
        $wb = newCorpusExcelBook $app "数式表示"
        $ws = $wb.Worksheets.Item(1)
        setCorpusValue $ws.Range("A1") 2
        $ws.Range("B1").Formula = "=A1*3"
        $ws.Activate()
        $app.ActiveWindow.DisplayFormulas = $true
        $wb.SaveAs($path, 51)
    }
    return $specs.ToArray()
}

function getExcelBookSpecs {
    $read = @("save", "local")
    $specs = New-Object System.Collections.Generic.List[object]
    foreach ($spec in @(getExcelLayoutSpecs) + @(getExcelObjectSpecs) + @(getExcelSheetFeatureSpecs) + @(getExcelFormulaSpecs) + @(getExcelSheetSpecs) + @(getExcelFormSpecs)) { $specs.Add($spec) }
    foreach ($source in @("nf_num_0", "nf_date_none", "nf_time", "nf_builtin", "nf_literal", "nf_text", "cell_strings", "nf_era")) {
        $specs.Add(@{ Name = "rt_$source"; Ext = ".xlsx"; Maker = "roundtrip"; Source = $source; Expect = "read"; Answers = $read; Flags = @("foreign"); Dims = @("form.excel.resave"); Note = "Excel で作る: $source を Excel で開いて保存し直した形（Excel が書く書式コード・スタイル・共有文字列。計算していないので calcId は 0 で、読み手は foreign の印を付ける）" })
    }
    # local の字で Range.Find をしても当たらないと分かっているセル。アイコンだけを出す条件付き書式（C 列。画面は値を出さない）・
    # 表示形式を変える条件付き書式（D 列の 1500 を超える値。テキスト保存は効かせない）・#SPILL!・#CALC!（Local:=True のテキスト保存は
    # 「#スピル!」のように日本語の名前で書く）・数式を表示するシート（テキスト保存は式を書き、Range.Find は値で探す）
    $findMiss = @{
        book_xl_condfmt = @("条件!C1", "条件!C2", "条件!C3", "条件!D2", "条件!D3")
        book_xl_spill_errors = @("こぼれ!C1", "こぼれ!D1")
        form_showformulas = @("数式表示!B1")
    }
    foreach ($spec in $specs) { if ($findMiss.ContainsKey($spec.Name)) { $spec.FindMiss = $findMiss[$spec.Name] } }
    return $specs.ToArray()
}
