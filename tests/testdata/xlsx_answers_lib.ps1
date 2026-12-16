# Excel の答え（tests\testdata\xlsx_answers\ と、tebunko-perfdata に置く合成の山の save\・local\・display\）を作る道具。答えを作るスクリプト（make_xlsx_answers.ps1・make_xlsx_corpus.ps1）が dot-source する。
# Excel はここの startExcel で自分で起こしたものだけを使い、stopExcel でその Process を止める（名前では止めない）。
#   save\    … 今の製品の経路の字。Excel のテキスト保存（SaveAs の 42 = xlUnicodeText）を formatTsv で整えたもの
#   local\   … 画面の表示に切り替えた後の字。テキスト保存に Local:=True を付けたもの（地域の設定の規則で書かれる）を formatTsv で整えたもの
#   display\ … 画面の表示の字。Range.Text（列は表示してから自動調整）を、テキスト保存と同じ囲みの規則で TSV にし、formatTsv で整えたもの
# 答えのファイルは、製品が書く TSV と同じ形（BOM 付き UTF-8、行末 CRLF）。空のシート・表示していないシートは書かない。
# ファイル名は、シート名を製品のインデックスのファイル名と同じ決まり（encodeIndexPlace。ファイル名に使えない文字と _・% を %XX）で
# 符号化して .tsv を付けたもの（"a_b" は "a%5Fb.tsv"）。符号化する文字の無いシート名は、そのままの名前になる。

$xlsxAnswersRepo = (Resolve-Path "$PSScriptRoot\..\..").Path
. "$xlsxAnswersRepo\scripts\shared\core\text.ps1"
. "$xlsxAnswersRepo\tests\helpers\process.ps1"
# Excel を起こす実行は、起こす前に setTestOfficeUser、Excel を止めた後の finally で restoreOfficeUser を呼ぶ
# （作る間だけ Office のユーザー名を test にする。office_user.ps1。make_testdata.ps1 と同じ）。
# Application.UserName には書かない（書くとレジストリの UserInfo に残り、利用者の Office のユーザー名が test のままになる）
. "$PSScriptRoot\office_user.ps1"
$officeUserKey = "HKCU:\Software\Microsoft\Office\Common\UserInfo"
$officeUserBackup = Join-Path ([System.IO.Path]::GetTempPath()) "tebunko_xlsx_answers_office_user.json"
if (-not ("TebunkoXlsxAnswersNative" -as [type])) {
    Add-Type -Namespace "" -Name TebunkoXlsxAnswersNative -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
}
$xlsxAnswersUtf8Bom = New-Object System.Text.UTF8Encoding($true)

function startExcel {
    # 自分で Excel を起こし、COM と Process を返す（Process は起こした直後に PID から取り、ハンドルを持っておく）
    $app = New-Object -ComObject Excel.Application
    $processId = [uint32]0
    [void][TebunkoXlsxAnswersNative]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$processId)
    $process = [System.Diagnostics.Process]::GetProcessById([int]$processId)
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.ScreenUpdating = $false
    $app.EnableEvents = $false
    $app.AutomationSecurity = 3   # msoAutomationSecurityForceDisable（マクロを動かさない）
    return @{ App = $app; Process = $process }
}

function stopExcel {
    param ($excel)
    try {
        $excel.App.Quit()
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel.App)
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
        if (-not $excel.Process.WaitForExit(15000)) {
            stopStartedProcess $excel.Process
        }
    }
}

function releaseCom($object) {
    if ($null -ne $object) { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($object) }
}

function quoteTsvCell {
    # テキスト保存と同じ囲みの規則: , " タブ 改行 を含むセルだけ " で囲み、中の " は "" にする
    param ([string]$text)
    if ($text -match '[,"\t\r\n]') { return '"' + $text.Replace('"', '""') + '"' }
    return $text
}

function getAnswerFileName {
    # シート名から答えのファイル名（製品のインデックスのファイル名 toIndexFileName と同じ符号化 + .tsv。符号化は index_name.ps1 の
    # encodeIndexPlace と同じ規則。同じになることは tests\tebunko\indexer\xlsx_answers.Tests.ps1 が確かめる）
    param ([string]$sheetName)
    return [regex]::Replace($sheetName, '[\x00-\x1F"%*/:<>?\\_|]', { param($m) '%{0:X2}' -f [int][char]$m.Value }) + ".tsv"
}

function writeAnswer {
    # 製品の prettyTsv と同じ形（BOM 付き UTF-8・末尾に CRLF）で書く。空なら書かない
    param ([string]$dir, [string]$sheetName, [string]$content)
    if ($content -eq "") { return }
    [System.IO.Directory]::CreateDirectory($dir) | Out-Null
    [System.IO.File]::WriteAllText((Join-Path $dir (getAnswerFileName $sheetName)), "${content}`r`n", $xlsxAnswersUtf8Bom)
}

function openBook {
    param ($app, [string]$path)
    # 読み取り専用・リンク更新なし（製品の extractWorkbook と同じ開き方）
    return $app.Workbooks.Open($path, 0, $true, [Type]::Missing, "dummy", "dummy", $true)
}

function writeSaveAnswers {
    # 今の製品の経路: 表示しているシートごとに SaveAs(42) し、使用範囲の左上を formatTsv に渡して A1 からの位置に戻す。
    # $local を付けると SaveAs の Local（10 番目の引数）を True にする（local\ の答え。日付・通貨などが地域の設定の規則で書かれる）
    param ($app, [string]$bookPath, [string]$outDir, [string]$tmpDir, [bool]$local = $false)

    $sheets = New-Object System.Collections.Generic.List[object]
    $wb = openBook $app $bookPath
    try {
        $worksheets = $wb.Worksheets
        foreach ($ws in @($worksheets)) {
            try {
                if ($ws.Visible -ne -1) { continue }
                $used = $ws.UsedRange
                $first = @($used.Row, $used.Column)
                releaseCom $used
                # SaveAs はシートの名前を保存先のファイル名に変えるため、名前は先に控える
                $sheetName = $ws.Name
                $tmpPath = Join-Path $tmpDir ("sheet{0}.tmp" -f $ws.Index)
                [void]$ws.Activate()
                if ($local) {
                    $missing = [Type]::Missing
                    [void]$ws.SaveAs($tmpPath, 42, $missing, $missing, $missing, $missing, $missing, $missing, $missing, $true)
                } else {
                    [void]$ws.SaveAs($tmpPath, 42)
                }
                $sheets.Add(@($sheetName, $tmpPath, $first[0], $first[1]))
            } finally {
                releaseCom $ws
            }
        }
        releaseCom $worksheets
    } finally {
        $wb.Close($false)
        releaseCom $wb
    }
    foreach ($sheet in $sheets) {
        $content = formatTsv ([System.IO.File]::ReadAllText($sheet[1])) $sheet[2] $sheet[3]
        writeAnswer $outDir $sheet[0] $content
        Remove-Item -LiteralPath $sheet[1] -Force
    }
}

function writeDisplayAnswers {
    # 画面の表示: 使用範囲の行・列を表示し、列を自動調整してから（列幅で字が変わらないように）、セルごとに Range.Text を読む。ブックは保存しない
    param ($app, [string]$bookPath, [string]$outDir)

    $wb = openBook $app $bookPath
    try {
        $worksheets = $wb.Worksheets
        foreach ($ws in @($worksheets)) {
            try {
                if ($ws.Visible -ne -1) { continue }
                $used = $ws.UsedRange
                try {
                    $columns = $used.EntireColumn
                    $columns.Hidden = $false
                    [void]$columns.AutoFit()
                    releaseCom $columns
                    $rowCount = $used.Rows.Count
                    $columnCount = $used.Columns.Count
                    $lines = New-Object System.Collections.Generic.List[string]
                    for ($r = 1; $r -le $rowCount; $r++) {
                        $cells = New-Object System.Collections.Generic.List[string]
                        for ($c = 1; $c -le $columnCount; $c++) {
                            $cell = $used.Cells.Item($r, $c)
                            $cells.Add((quoteTsvCell ([string]$cell.Text)))
                            releaseCom $cell
                        }
                        $lines.Add(($cells -join "`t"))
                    }
                    writeAnswer $outDir $ws.Name (formatTsv ($lines -join "`r`n") $used.Row $used.Column)
                } finally {
                    releaseCom $used
                }
            } finally {
                releaseCom $ws
            }
        }
        releaseCom $worksheets
    } finally {
        $wb.Close($false)
        releaseCom $wb
    }
}
