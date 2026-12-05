# PoC: 図形・コメント・ヘッダー/フッターの読み手を確かめる試験ブックを、Excel で作る（Excel が保存した本物の XML にするため）。
#   objects.xlsx … テキストボックス（複数の段落・改行・タブ・" ・空の段落）、グループ、ワードアート、グラフ（タイトル・軸・系列名・セル参照）、
#                  SmartArt、メモ（古いコメント）、スレッドのコメント（返信つき）、ヘッダー/フッターの書式コード、
#                  先頭ページ・奇数/偶数ページの違い、グラフシート、非表示のシートの図形、同じ位置の図形
# Excel はこのスクリプトが起動した 1 本だけを使い、終わりに PID で止める。
param ([Parameter(Mandatory)] [string]$Out)

$ErrorActionPreference = "Stop"
if (-not ("PocWin32d" -as [type])) {
    Add-Type -Namespace "" -Name PocWin32d -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hWnd, out uint pid);'
}
New-Item -ItemType Directory -Force $Out | Out-Null
$path = Join-Path $Out "objects.xlsx"
if (Test-Path $path) { Remove-Item $path -Force }
$xl = New-Object -ComObject Excel.Application
$xlPid = [uint32]0
[void][PocWin32d]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$xlPid)
try {
    $xl.DisplayAlerts = $false
    $xl.UserName = "test"
    $wb = $xl.Workbooks.Add()
    $ws = $wb.Worksheets.Item(1)
    $ws.Name = "図形"
    $ws.Range("A1:C4").Value2 = 1
    $ws.Range("A1").Value2 = "項目"; $ws.Range("B1").Value2 = "売上"; $ws.Range("C1").Value2 = "利益"
    $ws.Range("A2").Value2 = "東"; $ws.Range("B2").Value2 = 100; $ws.Range("C2").Value2 = 30
    $ws.Range("A3").Value2 = "西"; $ws.Range("B3").Value2 = 80; $ws.Range("C3").Value2 = 20
    $ws.Range("A4").Value2 = "南"; $ws.Range("B4").Value2 = 60; $ws.Range("C4").Value2 = 10
    # テキストボックス（1 = msoTextOrientationHorizontal）
    $tb = $ws.Shapes.AddTextbox(1, 200, 20, 150, 60)
    $tb.TextFrame2.TextRange.Text = "1 行目の段落`r2 行目　""引用""`r`rタブ`tの後`v改行の後"
    $tb2 = $ws.Shapes.AddTextbox(1, 200, 20, 100, 30)   # 同じ位置
    $tb2.TextFrame2.TextRange.Text = "同じ位置の 2 つ目"
    # グループ
    $g1 = $ws.Shapes.AddShape(1, 400, 100, 80, 40); $g1.TextFrame2.TextRange.Text = "グループの左"
    $g2 = $ws.Shapes.AddShape(1, 490, 100, 80, 40); $g2.TextFrame2.TextRange.Text = "グループの右"
    $grp = $ws.Shapes.Range([object[]]@($g1.Name, $g2.Name)).Group()
    # ワードアート（msoTextEffect1 = 0）
    [void]$ws.Shapes.AddTextEffect(0, "ワードアートの文字", "Arial", 24, 0, 0, 50, 300)
    # グラフ（51 = xlColumnClustered）
    $co = $ws.ChartObjects().Add(50, 400, 300, 200)
    $ch = $co.Chart
    $ch.SetSourceData($ws.Range("A1:C4"))
    $ch.ChartType = 51
    $ch.HasTitle = $true; $ch.ChartTitle.Text = "地域別の売上"
    $ax = $ch.Axes(2); $ax.HasTitle = $true; $ax.AxisTitle.Text = "金額（万円）"
    # SmartArt（基本の手順）
    try {
        $layout = $xl.SmartArtLayouts.Item(1)
        $sa = $ws.Shapes.AddSmartArt($layout, 400, 300, 300, 150)
        $nodes = $sa.SmartArt.AllNodes
        for ($i = 1; $i -le $nodes.Count; $i++) { $nodes.Item($i).TextFrame2.TextRange.Text = "段階$i" }
    } catch { Write-Warning "SmartArt を作れませんでした: $($_.Exception.Message)" }
    # メモ（古いコメント）
    [void]$ws.Range("B2").AddComment("メモの 1 行目`n2 行目 ""引用""")
    [void]$ws.Range("C3").AddComment("C3 のメモ")
    [void]$ws.Range("A10").AddComment("下の行のメモ")
    # スレッドのコメント（返信つき）
    try {
        $t = $ws.Range("A4").AddCommentThreaded("スレッドの最初")
        [void]$t.AddReply("返信の文字")
    } catch { Write-Warning "スレッドのコメントを作れませんでした: $($_.Exception.Message)" }
    # ヘッダー/フッター
    $ps = $ws.PageSetup
    $ps.LeftHeader = "社外秘&&部外秘"
    $ps.CenterHeader = '&"ＭＳ ゴシック,太字"&12見出し&K00FF00色'
    $ps.RightHeader = "&P / &N ページ &D &T"
    $ps.LeftFooter = "&F &A &Z"
    $ps.CenterFooter = "1 行目`n2 行目"
    $ps.DifferentFirstPageHeaderFooter = $true
    $ps.FirstPage.CenterHeader.Text = "先頭ページのヘッダー"
    $ps.OddAndEvenPagesHeaderFooter = $true
    $ps.EvenPage.CenterFooter.Text = "偶数ページのフッター"

    # 2 枚目: 図形とコメントだけ・非表示
    $ws2 = $wb.Worksheets.Add([Type]::Missing, $ws)
    $ws2.Name = "隠し"
    $h = $ws2.Shapes.AddTextbox(1, 10, 10, 100, 30); $h.TextFrame2.TextRange.Text = "非表示のシートの図形"
    $ws2.Visible = 0
    # 3 枚目: ヘッダーだけ
    $ws3 = $wb.Worksheets.Add([Type]::Missing, $ws2)
    $ws3.Name = "ヘッダーだけ"
    $ws3.Range("A1").Value2 = "本文"
    $ws3.PageSetup.CenterHeader = "&L左だけ&R右だけ"
    # グラフシート
    $cs = $wb.Charts.Add()
    $cs.SetSourceData($ws.Range("A1:B4"))
    $cs.HasTitle = $true; $cs.ChartTitle.Text = "グラフシートの題"
    $cs.Name = "グラフ1"
    $cs.PageSetup.CenterFooter = "グラフシートのフッター"

    $wb.SaveAs($path, 51)
    $wb.Close($false)
} finally {
    $xl.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
    $p = Get-Process -Id $xlPid -ErrorAction SilentlyContinue
    if ($p -and -not $p.WaitForExit(10000)) { Stop-Process -Id $xlPid -Force }
}
Write-Output "作成: $path"
