# 起動そのものに失敗したとき（Add-Type・読み込み・画面の組み立てで例外）の知らせ方。
# gui.ps1 が try で囲み、失敗したら reportStartupFailure を呼んで終了コードを受け取る。
# app_host.ps1 を読み込む前（writeErrorLog がまだ使えない）に起きた失敗にも対応するため、
# 文言は startup_error_view.ps1（gui.ps1 が先に読み込む）。gui.ps1 の読み込みの一番最初（Add-Type より前）に、startup_error_view.ps1 に続けてここを読み込む。

${appTitle} = "tebunko"

# 画面で起きた予期しないエラーの記録先（gui.ps1 が setGuiErrorLogSource で登録し、app_host.ps1 の writeErrorLog が使う）。今のワークスペースの中に置く。
# startGui を抜けた後（gui.ps1 の外側の catch）でも使えるよう、スクリプト直下に置く。ワークスペースが決まる前は $null を返す
function getToolGuiErrorLogFile {
    if ($null -eq $script:workspace) {
        return $null
    }
    return $script:workspace.GuiErrorLogFile
}

# gui_error_log.txt の先頭（プロセスごとの最初の記録の前）に書く版と環境の見出し（行の配列）。gui.ps1 が登録し、app_host.ps1 の writeErrorLog が使う
function getToolGuiErrorLogHeader {
    return getToolDiagnosticHeader
}

# 実際に書けた記録のファイルだけを返す（writeErrorLog は書けなくても例外を出さないため）
function getExistingRecordFile {
    param (
        [string]$path
    )

    if ($path -and (Test-Path -LiteralPath $path)) {
        return $path
    }
    return $null
}

# writeErrorLog がまだ使えない（app_host.ps1 を読み込む前）ときに起きた失敗を、ツールのフォルダの startup_error.txt に追記する
# （置き場所は tebunko.bat と同じ。docs/safety/disclosure.md「起動に失敗したときの知らせ（tebunko.bat）」）。
# 制限言語モードでも動くよう、コマンドレットだけで書く（.NET のメソッドを呼ばない）。
# 置き場所はツールのフォルダの直下だけ。書けなければ記録を残さず $null を返す（そのときはメッセージボックスにファイル名を添えない）
function writeStartupErrorFile {
    param (
        [string]$text,
        [string]$toolDir = ${rootDir}   # ツールのフォルダ（gui.ps1 が先に paths.ps1 を読み込む）。テストで差し替える
    )


    $candidate = $null
    try {
        $candidate = Join-Path $toolDir "startup_error.txt"
        try {
            # 1 MB 以上なら前回の分に回す（溜まり続けないように）。移せなくても記録は書く
            if ((Get-Item -LiteralPath $candidate -ErrorAction Stop).Length -ge 1MB) {
                # 元を先に別の名前へ移す（元を移せないとき、-Force が前回の分を先に消すため）。移せたら前回の分に重ねる。重ねられなければ元の名前に戻す
                $moving = Join-Path $toolDir "startup_error_moving.txt"
                Move-Item -LiteralPath $candidate -Destination $moving -Force -ErrorAction Stop
                try {
                    Move-Item -LiteralPath $moving -Destination (Join-Path $toolDir "startup_error_previous.txt") -Force -ErrorAction Stop
                } catch {
                    Move-Item -LiteralPath $moving -Destination $candidate -ErrorAction SilentlyContinue
                }
            }
        } catch {
        }
        Add-Content -LiteralPath $candidate -Value $text -Encoding UTF8 -ErrorAction Stop
        return $candidate
    } catch {
        return $null
    }
}

# 起動そのものに失敗したときの知らせ。画面を閉じ（起動中の表示が残っていれば）、記録してメッセージボックスで知らせる。
# 戻り値は終了コード（gui.ps1 が exit に渡す）。メッセージボックスも出せない（制限言語モード・WPF が読めない）ときは、
# 元の例外を投げ直す（tebunko.bat の catch か、tebunko.exe のエラー出力が受けて知らせる）
function reportStartupFailure {
    param (
        $err
    )

    $recordFile = $null
    # 記録できる状態（app_host.ps1 の読み込み後で、writeErrorLog が使える）なら今までどおり gui_error_log.txt に、無ければツールのフォルダの startup_error.txt に記録する（書き込めなければ記録は残らない）
    if (Get-Command writeErrorLog -ErrorAction SilentlyContinue) {
        writeErrorLog "起動・実行中" $err
        $recordFile = getGuiErrorLogFile
        $recordFile = getExistingRecordFile $recordFile
    } else {
        $detail = getStartupErrorDetail $err ([string]$ExecutionContext.SessionState.LanguageMode) (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        $recordFile = writeStartupErrorFile $detail
    }
    if (Get-Command closeSplash -ErrorAction SilentlyContinue) {
        closeSplash
    }
    try {
        [System.Windows.MessageBox]::Show((getStartupErrorMessage $err.Exception.Message $recordFile (isScriptBlockedError $err)), ${appTitle}, "OK", "Error") | Out-Null
        return 1
    } catch {
        throw $err
    }
}
