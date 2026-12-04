# テストの共通の準備。各テストの先頭で dot-source する。
#   . "$PSScriptRoot\..\..\helpers\load.ps1"
#
# $here は tests フォルダを指す（テストの置き場所の深さに関わらず同じ）。

# スクリプトを読み込む前に、PowerShell が持つスクリプトの解析結果の置き場（ファイルのパスと中身ごとに、解析した結果を取っておく）を空にする。
# 置き場の解析結果は、中の型の名前（[HitRow] など）を一度解決すると、その型を持ち続ける。クラスを定義するファイルは、解析し直すと
# 同じ名前の別の型を作る。置き場は 1024 件を超えると全部捨てられるため、1 つのプロセスで多くのテストのファイルを流すと、
# クラスのファイル（result_types.ps1）だけが解析し直されて新しい型になり、それを使うファイル（result_list_view.ps1 の [HitRow]$row）は
# 置き場に残った古い型のままになって「Cannot convert "HitRow" to "HitRow"」で落ちる（どこで捨てられるかはテストの数で変わる）。
# テストのファイルごとに空にすれば、そのファイルで読み込むものはすべて解析し直され、同じ型にそろう（製品は 1 つのプロセスで 1 回だけ読み込むので起きない）。
# 空にする処理は公開されていないため、見つからない版の PowerShell では何もしない
$clearScriptCache = [scriptblock].GetMethod("ClearScriptBlockCache", [System.Reflection.BindingFlags]"NonPublic, Static")
if ($null -ne $clearScriptCache) { [void]$clearScriptCache.Invoke($null, @()) }

$here          = (Resolve-Path "$PSScriptRoot\..").Path
${scriptsDir}  = (Resolve-Path "$here\..\scripts").Path
${testDataDir} = "$here\testdata"

# 既定のワークスペースを、利用者の既定のワークスペース（%USERPROFILE%\Documents\tebunko_ws）にしない。lib.ps1 を読んだ時点で ${settingsFile} が
# 既定のワークスペースから決まるため、その前に環境変数 TEBUNKO_DEFAULT_WORKSPACE を入れる。tests\run.ps1 を通したときは入っている。
# 通さずに Invoke-Pester を直接流したときは、このプロセスだけの使い捨てを入れる
. "$here\..\tools\isolation\isolation_common.ps1"
if ([string]::IsNullOrWhiteSpace($env:TEBUNKO_DEFAULT_WORKSPACE)) {
    $env:TEBUNKO_DEFAULT_WORKSPACE = newIsolatedFolder "tebunko-test-ws"
    # 使い捨てのフォルダは、このプロセスが終わるときに消す（run.ps1 を通したときは run.ps1 が消す）
    $global:tebunkoTestIsolatedFolder = $env:TEBUNKO_DEFAULT_WORKSPACE
    [void](Register-EngineEvent -SourceIdentifier PowerShell.Exiting -Action {
        Remove-Item -LiteralPath $global:tebunkoTestIsolatedFolder -Recurse -Force -ErrorAction SilentlyContinue
    })
}

. "${scriptsDir}\tebunko\lib.ps1"
# ワークスペースは起動口（startGui・invokeIndexerMain）が initWorkspace を呼んで決める。
# テストも、既定のワークスペース（setting.config の workspaceFolder）に揃えるため、ここで呼ぶ
# （テストごとに変えるときは newTestWorkspace で $workspace を差し替える）
initWorkspace
# 決まったワークスペースが利用者の既定のワークスペースを指していたら、テストを始めずに止める（設定ファイルの workspaceFolder が利用者の既定のワークスペースを指す場合など）
assertNotRealWorkspace $workspace.Dir
# 使い捨ての外（設定ファイルの workspaceFolder が本物の別の場所を指す場合）も、書き込む前に止める
assertWorkspaceIsolated $workspace.Dir
. "$PSScriptRoot\tsv.ps1"
. "$PSScriptRoot\workspace.ps1"
. "$PSScriptRoot\cfb.ps1"
. "$PSScriptRoot\process.ps1"
