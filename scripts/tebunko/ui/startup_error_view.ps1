# 起動そのものに失敗したときの知らせの文言（判断層。画面・WPF に触らない）。
# 記録に書く内容と、メッセージボックスに出す文を決める。出す・書くのは startup_error.ps1。
# 制限言語モードでも読み込めるよう、.NET のメソッドを呼ばない。

# ツールのフォルダの startup_error.txt に書く記録の 1 件分（app_host.ps1 を読み込む前の失敗用）
function getStartupErrorDetail {
    param (
        $err,
        [string]$languageMode,
        [string]$timestamp
    )

    return "==== $timestamp 起動・実行中 ====`r`nLanguageMode: $languageMode`r`n$($err.Exception.Message)`r`n$($err.InvocationInfo.PositionMessage)`r`n`r`n"
}

# 実行ポリシーがスクリプトの読み込みを止めた失敗か（ダウンロードの印が残っている・署名が要るなど）。
# FullyQualifiedErrorId だけでは、ファイルへの書き込みを断られたとき（UnauthorizedAccessException）と見分けられないので、分類も見る
function isScriptBlockedError {
    param (
        $err
    )

    return ([string]$err.CategoryInfo.Category -eq "SecurityError") -and ([string]$err.FullyQualifiedErrorId -like "UnauthorizedAccess*")
}

# メッセージボックスの本文。記録できたファイルがあれば、そのファイル名を添える。
# 実行ポリシーで止まったときは、直し方を添える（gui.ps1 には印が無く、あとから足したファイルだけに印が付いている場面。全部に付いているときは tebunko.bat が案内する）
function getStartupErrorMessage {
    param (
        [string]$message,
        [string]$recordFile,
        [bool]$scriptBlocked
    )

    $suffix = if ($recordFile) { "`n`n詳しい内容は $(Split-Path -Leaf $recordFile) に残しています。" } else { "" }
    if ($scriptBlocked) {
        return "スクリプトの実行が制限されているため、tebunko を起動できませんでした。`n${message}`n`n一部のファイルに、ダウンロードの印が残っています。zip ファイルのプロパティで［ブロックの解除］（Windows 11 では［許可する］）にチェックを入れてから、展開し直してください。${suffix}"
    }
    return "予期しないエラーが発生しました。`n${message}${suffix}"
}