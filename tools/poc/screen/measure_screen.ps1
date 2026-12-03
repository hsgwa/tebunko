# PoC: 検索の「画面の分」を、今の製品の本物の画面で測る（司令までの数字に足す分）。
#
# 測るもの（形ごとに、起動し直した 1 回目の検索を -Count 回。最初の 1 回は温めとして別に出す）
#   - 1 万件の表: 司令が最後のヒットを Queue に入れてから、表に全部が入って描画が済むまで（画面の後ろの尾）と、送りから総数の描画まで
#   - 1 画面分: 司令が最初のヒットを Queue に入れてから、表に最初の行が入って描画が済むまで（タイマーは 100 ms ごと）
#   - 画面のスレッドが pumpSearch に使った時間の合計・最長・回数
# 時刻は、写したツールにだけ足す計測の口（screen_hook.ps1・search_run.ps1 の 2 行）から、処理の記録（区分 poc）で取る。製品のコードは変えない。
# -Rows を付けると、検索の後に結果の表で見えている行を UI オートメーションで数え、窓の写真（PNG）を -OutDir に置く（1 画面分の件数の確かめ）。
# 起こしたプロセスの PID だけを閉じる・止める（名前で探して止めない）。検索の間は UI オートメーションで問い合わせない（タイマーが止まるため）。
#   .\tools\poc\screen\measure_screen.ps1 -Shapes "10000x1","100x100" -Count 5 -OutDir <置き場>
#   .\tools\poc\screen\measure_screen.ps1 -Shapes "200x1" -Count 1 -Rows -OutDir <置き場>

param (
    # 形 "<ファイルの数>x<1 ファイルのヒットの数>"（表の見出しはファイルごと 1 行）
    [string[]]$Shapes = @("10000x1", "1000x10", "100x100"),
    [int]$Count = 5,
    [string]$Word = "単価",
    [int]$TimeoutSeconds = 300,
    [string]$OutDir,
    [switch]$Rows,
    # 移し方の形（variant_hook.ps1）。同じインデックスで、形を回ごとに順を変えて交互に測る
    [string[]]$Forms = @("base")
)

$ErrorActionPreference = "Stop"
$repo = (Resolve-Path "$PSScriptRoot\..\..\..").ProviderPath
if (-not $OutDir) { $OutDir = Join-Path ([System.IO.Path]::GetTempPath()) "tebunko-poc-screen" }
[void][System.IO.Directory]::CreateDirectory($OutDir)
$OutDir = (Resolve-Path -LiteralPath $OutDir).ProviderPath
$Shapes = @($Shapes | ForEach-Object { $_ -split "," } | ForEach-Object { $_.Trim() } | Where-Object { $_ })
$Forms = @($Forms | ForEach-Object { $_ -split "," } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# 本文インデックスのファイルを作る道具（テストの helpers。使い捨ての既定のワークスペースを使う）
. "$repo\tests\helpers\load.ps1"
. "$repo\tools\perf\read_trace.ps1"
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes, System.Drawing, System.Windows.Forms
Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class PocScreenNative {
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr hwnd, IntPtr hdc, uint flags);
    [DllImport("user32.dll")] public static extern uint GetDpiForWindow(IntPtr hwnd);
}
"@

function copyPocTool {
    # scripts\ を写し、写しにだけ計測の口と、移し方を変える形の口（variant_hook.ps1）を足す。
    #   Fast: 写しの FileGroup を C# の型（fast_types.cs）にする（形 cs・fast はこの写しで動かす）
    #   Work: インデックスを置くワークスペース（別の写しと同じものを使うとき）
    param ([string]$Dir, [switch]$Fast, [string]$Work)

    $tool = Join-Path $Dir "tool"
    [void][System.IO.Directory]::CreateDirectory($tool)
    Copy-Item -LiteralPath "$repo\scripts" -Destination "$tool\scripts" -Recurse
    Copy-Item -LiteralPath "$PSScriptRoot\screen_hook.ps1" -Destination "$tool\scripts\tebunko\ui\search\poc_screen_hook.ps1"
    Copy-Item -LiteralPath "$PSScriptRoot\variant_hook.ps1" -Destination "$tool\scripts\tebunko\ui\search\poc_variant_hook.ps1"
    Copy-Item -LiteralPath "$PSScriptRoot\probe.cs" -Destination "$tool\scripts\tebunko\ui\search\poc_probe.cs"
    $utf8Bom = New-Object System.Text.UTF8Encoding($true)
    $screens = "$tool\scripts\tebunko\ui\shell\screens.ps1"
    $text = [System.IO.File]::ReadAllText($screens)
    $anchor = '    . ([WildcardPattern]::Escape("$TebunkoDir\ui\search\search_session.ps1".Replace(''`'', ''``'')))'
    if (-not $text.Contains($anchor)) { throw "screens.ps1 に search_session.ps1 の読み込みの行が無い" }
    $hook = $anchor + "`r`n" + '    . ([WildcardPattern]::Escape("$TebunkoDir\ui\search\poc_variant_hook.ps1".Replace(''`'', ''``'')))' +
        "`r`n" + '    . ([WildcardPattern]::Escape("$TebunkoDir\ui\search\poc_screen_hook.ps1".Replace(''`'', ''``'')))'
    [System.IO.File]::WriteAllText($screens, $text.Replace($anchor, $hook), $utf8Bom)
    $run = "$tool\scripts\tebunko\search\search_run.ps1"
    $text = [System.IO.File]::ReadAllText($run)
    $anchor = "            `$request.Total = `$total`r`n            `$request.Done = `$done"
    if (-not $text.Contains($anchor)) { throw "search_run.ps1 に onProgress の行が無い" }
    $mark = "            if (@(`$newHits).Count -gt 0) { `$pocNow = [DateTime]::UtcNow.Ticks; if (-not `$request.PocFirstTicks) { `$request.PocFirstTicks = `$pocNow }; `$request.PocLastTicks = `$pocNow }`r`n"
    [System.IO.File]::WriteAllText($run, $text.Replace($anchor, $mark + $anchor), $utf8Bom)
    if ($Fast) {
        # PowerShell の class FileGroup を外し、result_types.ps1 の前に C# の FileGroup を読み込む
        Copy-Item -LiteralPath "$PSScriptRoot\fast_types.cs" -Destination "$tool\scripts\tebunko\ui\search\poc_fast_types.cs"
        $types = "$tool\scripts\tebunko\ui\search\result_types.ps1"
        $text = [System.IO.File]::ReadAllText($types)
        $start = $text.IndexOf("class FileGroup : NotifyBase {")
        $end = $text.IndexOf("`r`n}`r`n", [Math]::Max($start, 0))
        if ($start -lt 0 -or $end -lt 0) { throw "result_types.ps1 に class FileGroup が無い" }
        [System.IO.File]::WriteAllText($types, $text.Remove($start, $end + 5 - $start), $utf8Bom)
        $gui = "$tool\scripts\tebunko\gui.ps1"
        $text = [System.IO.File]::ReadAllText($gui)
        $anchor = '    . ([WildcardPattern]::Escape("$PSScriptRoot\ui\search\result_types.ps1".Replace(''`'', ''``'')))'
        if (-not $text.Contains($anchor)) { throw "gui.ps1 に result_types.ps1 の読み込みの行が無い" }
        $load = '    Add-Type -TypeDefinition ([System.IO.File]::ReadAllText("$PSScriptRoot\ui\search\poc_fast_types.cs"))' + "`r`n"
        [System.IO.File]::WriteAllText($gui, $text.Replace($anchor, $load + $anchor), $utf8Bom)
    }
    $work = $(if ($Work) { $Work } else { Join-Path $tool "work" })
    [void][System.IO.Directory]::CreateDirectory($work)
    $config = [ordered]@{ workspaceFolder = $work }
    [System.IO.File]::WriteAllText("$tool\setting.config", (ConvertTo-Json -InputObject $config), (New-Object System.Text.UTF8Encoding($false)))
    $default = Join-Path $Dir "default_workspace"
    [void][System.IO.Directory]::CreateDirectory($default)
    return @{ Dir = $tool; Work = $work; Gui = "$tool\scripts\tebunko\gui.ps1"; DefaultWorkspace = $default; TraceDir = (Join-Path $work "trace") }
}

function newPocIndex {
    # ファイル files 個・1 ファイルに hits 行のヒット（どの行にも検索語がある）の本文インデックス。1,000 ファイルずつ部署のフォルダに分ける
    param ($Tool, [string]$Dir, [int]$Files, [int]$Hits)

    $tsvRoot = Join-Path $Dir "tsv"
    $sheet = toIndexFileName "Sheet1"
    for ($i = 1; $i -le $Files; $i++) {
        $dept = "部署{0:D2}" -f [int][Math]::Floor(($i - 1) / 1000)
        $lines = New-Object System.Collections.Generic.List[string]
        $lines.Add("品名`t数量`t備考")
        for ($j = 1; $j -le $Hits; $j++) {
            $lines.Add("見積の${Word}の確認 $i-$j`t$j`t据え置き")
        }
        newTsv ("$tsvRoot\営業\$dept\見積_{0:D5}.xlsx\$sheet" -f $i) $lines.ToArray()
    }
    [void](newContentIndexFiles $tsvRoot "$($Tool.Work)\store\content")
}

function findPocElement {
    param ($Root, [string]$Id)
    return $Root.FindFirst("Descendants", (New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::AutomationIdProperty, $Id)))
}

function getPocVisibleRows {
    # 結果の表（ResultGrid）で、全部が見えている行と、一部でも見えている行の数。行の高さ・表の高さも返す
    param ($Window)

    $grid = findPocElement $Window "ResultGrid"
    $gridRect = $grid.Current.BoundingRectangle
    $rowCondition = New-Object Windows.Automation.PropertyCondition([Windows.Automation.AutomationElement]::ControlTypeProperty, [Windows.Automation.ControlType]::DataItem)
    $rows = @($grid.FindAll("Children", $rowCondition) | ForEach-Object { $_ })
    $full = 0
    $part = 0
    $heights = New-Object System.Collections.Generic.List[double]
    $top = [double]::MaxValue
    foreach ($row in $rows) {
        if ($row.Current.IsOffscreen) { continue }
        $r = $row.Current.BoundingRectangle
        if ($r.IsEmpty -or $r.Height -le 0) { continue }
        $visibleTop = [Math]::Max($r.Top, $gridRect.Top)
        $visibleBottom = [Math]::Min($r.Bottom, $gridRect.Bottom)
        if ($visibleBottom -le $visibleTop) { continue }
        $part++
        if ($r.Top -ge $gridRect.Top - 0.5 -and $r.Bottom -le $gridRect.Bottom + 0.5) { $full++ }
        $heights.Add($r.Height)
        $top = [Math]::Min($top, $r.Top)
    }
    $hwnd = [IntPtr]$Window.Current.NativeWindowHandle
    $dpi = [PocScreenNative]::GetDpiForWindow($hwnd)
    $scale = $(if ($dpi -gt 0) { $dpi / 96.0 } else { 1.0 })
    $winRect = $Window.Current.BoundingRectangle
    $preview = findPocElement $Window "PreviewScroll"
    return [ordered]@{
        Full = $full; Partial = $part; Realized = $rows.Count
        RowHeightPx = $(if ($heights.Count) { $heights[0] } else { 0 })
        RowHeightDip = $(if ($heights.Count) { [Math]::Round($heights[0] / $scale, 1) } else { 0 })
        GridHeightDip = [Math]::Round($gridRect.Height / $scale, 1)
        RowsAreaDip = $(if ($top -lt [double]::MaxValue) { [Math]::Round(($gridRect.Bottom - $top) / $scale, 1) } else { 0 })
        WindowDip = "$([Math]::Round($winRect.Width / $scale)) x $([Math]::Round($winRect.Height / $scale))"
        PreviewHeightDip = $(if ($preview) { [Math]::Round($preview.Current.BoundingRectangle.Height / $scale, 1) } else { $null })
        Dpi = $dpi
        Screen = "$([System.Windows.Forms.Screen]::PrimaryScreen.Bounds.Width) x $([System.Windows.Forms.Screen]::PrimaryScreen.Bounds.Height)"
    }
}

function savePocWindowImage {
    # 窓の写真（PrintWindow。ほかの窓に隠れていても撮れる）
    param ($Window, [string]$Path)

    $hwnd = [IntPtr]$Window.Current.NativeWindowHandle
    $r = $Window.Current.BoundingRectangle
    $bitmap = New-Object System.Drawing.Bitmap([int]$r.Width, [int]$r.Height)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $hdc = $graphics.GetHdc()
    try {
        [void][PocScreenNative]::PrintWindow($hwnd, $hdc, 2)
    } finally {
        $graphics.ReleaseHdc($hdc)
        $graphics.Dispose()
    }
    $bitmap.Save($Path, [System.Drawing.Imaging.ImageFormat]::Png)
    $bitmap.Dispose()
}

function invokePocScreenRun {
    # 画面を 1 回起動して検索し、区分 poc・search・startup の記録を読む。戻り値は経過（ミリ秒。同じ起点）
    param ($Tool, [string]$Label, [string]$Variant = "base", [switch]$CountRows)

    $ae = [Windows.Automation.AutomationElement]
    $command = "& '$($Tool.Gui.Replace("'", "''"))'"
    $saved = @($env:TEBUNKO_TRACE, $env:TEBUNKO_DEFAULT_WORKSPACE, $env:TEBUNKO_POC_VARIANT)
    $env:TEBUNKO_TRACE = "startup,search,poc"
    $env:TEBUNKO_POC_VARIANT = $Variant
    $env:TEBUNKO_DEFAULT_WORKSPACE = $Tool.DefaultWorkspace
    try {
        $process = Start-Process powershell.exe -ArgumentList @("-NoProfile", "-STA", "-ExecutionPolicy", "RemoteSigned", "-Command", $command) -PassThru -WindowStyle Hidden
    } finally {
        $env:TEBUNKO_TRACE = $saved[0]
        $env:TEBUNKO_DEFAULT_WORKSPACE = $saved[1]
        $env:TEBUNKO_POC_VARIANT = $saved[2]
    }
    $null = $process.Handle
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $result = [ordered]@{ Label = $Label; Pid = $process.Id; Failed = $true }
    try {
        $window = $null; $wordBox = $null; $button = $null; $sent = $false; $rows = @()
        while ($watch.Elapsed.TotalSeconds -lt $TimeoutSeconds -and -not $process.HasExited) {
            if ($null -eq $window) {
                $condition = New-Object Windows.Automation.PropertyCondition($ae::ProcessIdProperty, $process.Id)
                foreach ($top in @($ae::RootElement.FindAll("Children", $condition) | ForEach-Object { $_ })) {
                    if (findPocElement $top "NavList") { $window = $top }
                }
            } elseif (-not $sent) {
                if ($null -eq $wordBox) {
                    $wordBox = findPocElement $window "WordBox"
                    $button = findPocElement $window "SearchButton"
                }
                if ($wordBox -and $button) {
                    $value = $wordBox.GetCurrentPattern([Windows.Automation.ValuePattern]::Pattern)
                    if ($value.Current.Value -ne $Word) { $value.SetValue($Word) }
                    if ($button.Current.IsEnabled) {
                        $button.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
                        $sent = $true
                    }
                }
            } else {
                # 検索の間は UI オートメーションに触らず、記録のファイルだけを見る
                $rows = @(readTraceRows $Tool.TraceDir "poc" $process.Id)
                if (@($rows | Where-Object { $_.Name -eq "画面: 総数の描画" }).Count -gt 0) { break }
                Start-Sleep -Milliseconds 100
                continue
            }
            Start-Sleep -Milliseconds 50
        }
        Start-Sleep -Milliseconds 500
        try {
            $process.Refresh()
            $result.PeakMB = [Math]::Round($process.PeakWorkingSet64 / 1MB)
            $result.FreeMB = [Math]::Round((Get-CimInstance Win32_OperatingSystem).FreePhysicalMemory / 1KB)
        } catch { $null = $_ }
        $search = @(readTraceRows $Tool.TraceDir "search" $process.Id)
        foreach ($row in @($rows) + @($search)) {
            if ($row.Name -like "画面の分 *" -or $row.Name -like "画面の内訳 *") {
                $prefix = $(if ($row.Name -like "画面の分 *") { "pump:" } else { "ui:" })
                foreach ($pair in ($row.Name -split " " | Select-Object -Skip 1)) {
                    $kv = $pair -split "=", 2
                    $number = 0.0
                    if ([double]::TryParse($kv[1], [System.Globalization.NumberStyles]::Float, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$number)) {
                        $result[$prefix + $kv[0]] = $number
                    } else {
                        $result[$prefix + $kv[0]] = $kv[1]
                    }
                }
            } elseif (-not $result.Contains($row.Name)) {
                $result[$row.Name] = [double]$row.ElapsedMs
            }
        }
        $result.Failed = -not $result.Contains("画面: 総数の描画")
        if ($CountRows -and -not $result.Failed) {
            $result.Rows = getPocVisibleRows $window
            $image = Join-Path $OutDir ("rows_{0}.png" -f $Label)
            savePocWindowImage $window $image
            $result.Image = $image
            # ［すべて開く］の後（見出しの下にヒットの行が並ぶ）も数える
            $expand = findPocElement $window "ExpandAllButton"
            if ($expand) {
                $expand.GetCurrentPattern([Windows.Automation.InvokePattern]::Pattern).Invoke()
                Start-Sleep -Milliseconds 2000
                $result.RowsExpanded = getPocVisibleRows $window
                $image = Join-Path $OutDir ("rows_{0}_expanded.png" -f $Label)
                savePocWindowImage $window $image
                $result.ImageExpanded = $image
            }
        }
    } finally {
        if (-not $process.HasExited) {
            [void]$process.CloseMainWindow()
            if (-not $process.WaitForExit(20000)) {
                $process.Kill()
                [void]$process.WaitForExit(10000)
            }
        }
        $pidText = "_$($process.Id)_"
        if ([System.IO.Directory]::Exists($Tool.TraceDir)) {
            foreach ($path in @([System.IO.Directory]::GetFiles($Tool.TraceDir, "*.tsv") | Where-Object { [System.IO.Path]::GetFileName($_).Contains($pidText) })) {
                try { [System.IO.File]::Delete($path) } catch { $null = $_ }
            }
        }
    }
    return $result
}

function getPocDerived {
    # 1 回分の経過から、比べる長さを出す（ミリ秒）
    param ($r)
    $d = [ordered]@{}
    $get = { param ($k) if ($r.Contains($k)) { $r[$k] } else { $null } }
    $pairs = @(
        @("1 画面分: Queue → 表に最初の行（描画まで）", "司令: 最初のヒットを Queue へ", "画面: 最初の行の描画"),
        @("1 画面分: Queue → 表に最初の行（表に入れるまで）", "司令: 最初のヒットを Queue へ", "画面: 最初の行を表へ"),
        @("全件: 最後のヒットの Queue → 総数の描画", "司令: 最後のヒットを Queue へ", "画面: 総数の描画"),
        @("全件: 司令の終わり → 総数の描画", "司令: searchContentIndex の終わり", "画面: 総数の描画"),
        @("全件: 送り → 総数の描画", "画面: 送り", "画面: 総数の描画"),
        @("全件: 送り → 司令の終わり（参考）", "画面: 送り", "司令: searchContentIndex の終わり"),
        @("全件: 最初のヒットの Queue → 総数の描画", "司令: 最初のヒットを Queue へ", "画面: 総数の描画")
    )
    foreach ($p in $pairs) {
        $a = & $get $p[1]; $b = & $get $p[2]
        $d[$p[0]] = $(if ($null -ne $a -and $null -ne $b) { $b - $a } else { $null })
    }
    $d["画面のスレッドの pumpSearch 合計"] = & $get "pump:合計ms"
    $d["pumpSearch 1 回の最長"] = & $get "pump:最長ms"
    $d["pumpSearch の回数"] = & $get "pump:回数"
    $d["うち表に移す（flushResults）"] = & $get "pump:表に移すms"
    $d["うち終わりの整え（finishResults）"] = & $get "pump:終わりの整えms"
    $d["pumpSearch の始まりの間隔の平均"] = & $get "pump:間隔平均ms"
    $d["画面のスレッド: 壁（1 回目の移し → 総数の描画）"] = & $get "ui:壁ms"
    $d["　仕事の合計"] = & $get "ui:仕事ms"
    $d["　何もしていない（タイマーの待ちなど）"] = & $get "ui:待ちms"
    $d["　Background（タイマー・移し）"] = & $get "ui:背景ms"
    $d["　Render（配置と描画）"] = & $get "ui:描画ms"
    $d["　Input"] = & $get "ui:入力ms"
    $d["　そのほかの優先度"] = & $get "ui:そのほかms"
    $d["　Render の回数"] = & $get "ui:描画回数"
    $d["件数"] = & $get "pump:件数"
    $d["表の行（見出し）"] = & $get "pump:表の行"
    return $d
}

$report = New-Object System.Collections.Generic.List[string]
$all = [ordered]@{}
$report.Add("# 画面の分（移し方の形ごと。$(Get-Date -Format 'yyyy-MM-dd HH:mm')）")
$cpu = (Get-CimInstance Win32_Processor | Select-Object -First 1).Name.Trim()
$report.Add("")
$report.Add("CPU: $cpu ・ 論理コア $([Environment]::ProcessorCount) ・ 画面 $([System.Windows.Forms.Screen]::PrimaryScreen.Bounds.Width) x $([System.Windows.Forms.Screen]::PrimaryScreen.Bounds.Height) ・ run $env:GITHUB_RUN_ID")
foreach ($shape in $Shapes) {
    $parts = $shape -split "x"
    $files = [int]$parts[0]; $hits = [int]$parts[1]
    $dir = Join-Path ([System.IO.Path]::GetTempPath()) ("tebunko-poc-screen-" + [guid]::NewGuid().ToString("N"))
    try {
        # 形 base・chain は今の型の写し、cs・fast は C# の FileGroup の写し。インデックスは 1 つを両方で使う
        $tool = copyPocTool (Join-Path $dir "base")
        $tools = @{ base = $tool; chain = $tool }
        if (@($Forms | Where-Object { $_ -in @("cs", "fast") }).Count -gt 0) {
            $fastTool = copyPocTool (Join-Path $dir "fast") -Fast -Work $tool.Work
            $tools.cs = $fastTool
            $tools.fast = $fastTool
        }
        $build = [System.Diagnostics.Stopwatch]::StartNew()
        newPocIndex $tool $dir $files $hits
        [Console]::Out.WriteLine("形 $shape のインデックスを作った（$([Math]::Round($build.Elapsed.TotalSeconds, 1)) 秒）")
        $warm = @{}
        foreach ($form in $Forms) {
            $warm[$form] = invokePocScreenRun $tools[$form] "${shape}_${form}_warm" -Variant $form -CountRows:$Rows
            [Console]::Out.WriteLine(("  {0}: {1}" -f $warm[$form].Label, $(if ($warm[$form].Failed) { "失敗" } else { "温め" })))
        }
        $runs = @{}
        foreach ($form in $Forms) { $runs[$form] = New-Object System.Collections.Generic.List[object] }
        for ($i = 1; $i -le $Count; $i++) {
            # 回ごとに形の順をずらす（同じ形が続けて先頭にならないように）
            for ($k = 0; $k -lt $Forms.Count; $k++) {
                $form = $Forms[($k + $i - 1) % $Forms.Count]
                $r = invokePocScreenRun $tools[$form] "${shape}_${form}_$i" -Variant $form -CountRows:$Rows
                [Console]::Out.WriteLine(("  {0}: {1}（画面のプロセスの最大 {2} MB・空きメモリ {3} MB）" -f $r.Label, $(if ($r.Failed) { "失敗" } else { "送り→総数の描画 {0:N0} ms" -f ($r["画面: 総数の描画"] - $r["画面: 送り"]) }), $r.PeakMB, $r.FreeMB))
                $runs[$form].Add($r)
            }
        }
        $all[$shape] = @{ Warm = $warm; Runs = $runs }
        $report.Add("")
        $report.Add("## 形 $shape（ファイル $files・1 ファイル $hits 件。形ごとに $Count 回の中央値（ms）。温め 1 回を除く）")
        $report.Add("")
        $derivedByForm = @{}
        $header = "| 長さ |"
        $rule = "|---|"
        foreach ($form in $Forms) {
            $ok = @($runs[$form] | Where-Object { -not $_.Failed })
            $derivedByForm[$form] = @($ok | ForEach-Object { getPocDerived $_ })
            $header += " $form（成功 $($ok.Count)） |"
            $rule += "---:|"
        }
        $report.Add($header)
        $report.Add($rule)
        $keys = (getPocDerived ([ordered]@{})).Keys
        foreach ($key in $keys) {
            $line = "| $key |"
            foreach ($form in $Forms) {
                $values = [double[]]@($derivedByForm[$form] | ForEach-Object { $_[$key] } | Where-Object { $null -ne $_ })
                if ($values.Count -eq 0) { $line += " - |"; continue }
                $sorted = $values | Sort-Object
                $median = if ($sorted.Count % 2) { $sorted[[int][Math]::Floor($sorted.Count / 2)] } else { ($sorted[$sorted.Count / 2 - 1] + $sorted[$sorted.Count / 2]) / 2 }
                $line += (" {0:N1} |" -f $median)
            }
            $report.Add($line)
        }
        if ($Rows) {
            foreach ($form in $Forms) {
                $withWarm = New-Object System.Collections.Generic.List[object]
                $withWarm.Add($warm[$form])
                $withWarm.AddRange($runs[$form])
                foreach ($r in $withWarm) {
                    if ($r.Rows) {
                        $report.Add("")
                        $report.Add("見えている行（$($r.Label)）: 全部見える $($r.Rows.Full) 行・一部でも見える $($r.Rows.Partial) 行・行の高さ $($r.Rows.RowHeightDip) DIP・表の高さ $($r.Rows.GridHeightDip) DIP・プレビュー $($r.Rows.PreviewHeightDip) DIP・窓 $($r.Rows.WindowDip) DIP・DPI $($r.Rows.Dpi)・写真 $($r.Image)")
                    }
                    if ($r.RowsExpanded) {
                        $x = $r.RowsExpanded
                        $report.Add("")
                        $report.Add("［すべて開く］の後（$($r.Label)）: 全部見える $($x.Full) 行・一部でも見える $($x.Partial) 行・表の高さ $($x.GridHeightDip) DIP・写真 $($r.ImageExpanded)")
                    }
                }
            }
        }
    } finally {
        try { [System.IO.Directory]::Delete($dir, $true) } catch { [Console]::Out.WriteLine("片付けられなかった: $dir") }
    }
}
$text = $report -join "`r`n"
[System.IO.File]::WriteAllText((Join-Path $OutDir "screen.md"), $text, (New-Object System.Text.UTF8Encoding($true)))
$all | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $OutDir "screen.json") -Encoding UTF8
$text
