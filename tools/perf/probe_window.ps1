# temporary probe: the time to load the window's xaml, the present way and with one shared theme
param ([string]$Root, [ValidateSet("now", "shared")][string]$Way)
$ErrorActionPreference = "Stop"
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. "$Root\scripts\shared\ui\app_host.ps1"
$xaml = "$Root\scripts\tebunko\xaml"
$themeFile = "$Root\scripts\shared\xaml\theme.xaml"
$files = @("tebunko.xaml", "shell\nav.xaml", "shell\status_bar.xaml", "index\index.xaml", "index\index_list.xaml", "index\index_detail.xaml", "search\search.xaml",
    "shell\notice_banner.xaml", "shell\notice_banner.xaml", "shell\notice_banner.xaml", "search\search_bar.xaml", "search\target_tree.xaml", "search\result_list.xaml", "search\preview.xaml", "settings\settings.xaml")
$all = [Diagnostics.Stopwatch]::StartNew()
$rows = @()
if ($Way -eq "shared") {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $app = New-Object System.Windows.Application
    $app.ShutdownMode = "OnExplicitShutdown"
    $app.Resources = loadXaml $themeFile
    $rows += "theme`t0`t$($sw.ElapsedMilliseconds)"
}
$roots = @()
foreach ($file in $files) {
    $path = Join-Path $xaml $file
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $xml = New-Object System.Xml.XmlDocument
    $xml.LoadXml((getXamlText $path))
    if ($Way -eq "now") { inlineMergedDictionaries $xml $path }
    else { foreach ($n in @($xml.SelectNodes("//*[local-name()='ResourceDictionary' and @Source]"))) { [void]$n.ParentNode.RemoveChild($n) } }
    $stream = New-Object System.IO.MemoryStream
    $xml.Save($stream); $stream.Position = 0
    $merge = $sw.ElapsedMilliseconds
    $roots += [System.Windows.Markup.XamlReader]::Load($stream)
    $rows += "$file`t$merge`t$($sw.ElapsedMilliseconds - $merge)"
}
if ($Way -eq "now") { $sw = [Diagnostics.Stopwatch]::StartNew(); [void](loadTheme); $rows += "theme`t0`t$($sw.ElapsedMilliseconds)" }
"$Way total`t$($all.ElapsedMilliseconds)"
$rows
