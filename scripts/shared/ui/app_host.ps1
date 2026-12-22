# 画面の土台（XAML の読み込み・見た目の共通定義・エラーの記録）。
# 使う側が themeFile・iconXamlFile を定義し、エラーの記録先を返す式と、記録の先頭に書く見出しの行を返す式を
# setGuiErrorLogSource で登録しておくこと（見出しが無くても記録は書く）。

# 見た目の共通定義を読み込む（画面自体は XAML の MergedDictionaries で読み込む）
function loadTheme {
    if ($null -eq ${script:theme}) {
        ${script:theme} = loadXaml ${themeFile}
    }
    return ${script:theme}
}

# XAML の中身を文字列で返す。単一 .ps1 版（展開せずに動く試験版。結合の道具 tools/new_single_script.ps1 が
# xaml の中身を ${bundledXaml}[<このファイルを指す絶対パス>] に埋め込む）はそこから返し、
# 無ければ（zip 版）ファイルから読む。
# 探す前に GetFullPath で正規化する（".." を含む書き方でも、結合の道具が埋めた鍵と一致させるため。
# ファイルが実在しなくても使える＝単一 .ps1 版で theme.xaml が無くても引ける）
function getXamlText {
    param (
        [string]$path
    )

    $bundled = Get-Variable -Name bundledXaml -ErrorAction SilentlyContinue
    if ($null -ne $bundled -and $bundled.Value) {
        $full = [System.IO.Path]::GetFullPath($path)
        if ($bundled.Value.ContainsKey($full)) {
            return $bundled.Value[$full]
        }
    }
    return [System.IO.File]::ReadAllText($path, (New-Object System.Text.UTF8Encoding($true)))
}

# <ResourceDictionary Source="..." /> を、そのファイルの中身（ResourceDictionary の子要素）に差し替える。
# XamlReader に渡す前に XML としてテキストで組み立て直すことで、BaseUri（System.Windows.Application が無いと
# 相対パスを解決できない）に頼らずに済む。単一 .ps1 版で xaml がファイルとして存在しなくても働く
function inlineMergedDictionaries {
    param (
        [System.Xml.XmlDocument]$xml,
        [string]$basePath
    )

    foreach ($node in @($xml.SelectNodes("//*[local-name()='ResourceDictionary' and @Source]"))) {
        # GetFullPath は実在しないファイルでも正規化できる（Resolve-Path と違い、単一 .ps1 版で theme.xaml が
        # 実在しなくても働く）
        $refPath = [System.IO.Path]::GetFullPath((Join-Path (Split-Path -Parent $basePath) $node.Attributes["Source"].Value))
        $refXml = New-Object System.Xml.XmlDocument
        $refXml.LoadXml((getXamlText $refPath))
        inlineMergedDictionaries $refXml $refPath
        $replacement = $xml.CreateElement($node.LocalName, $node.NamespaceURI)
        foreach ($attribute in @($refXml.DocumentElement.Attributes)) {
            if ($attribute.Prefix -eq "xmlns" -or $attribute.Name -eq "xmlns") {
                continue
            }
            [void]$replacement.SetAttribute($attribute.Name, $attribute.NamespaceURI, $attribute.Value)
        }
        foreach ($child in @($refXml.DocumentElement.ChildNodes)) {
            [void]$replacement.AppendChild($xml.ImportNode($child, $true))
        }
        [void]$node.ParentNode.ReplaceChild($replacement, $node)
    }
}

# XAML を読み込む（Window・タブ・ダイアログの中身）。theme.xaml への参照は、読み込む前にテキストで差し替える
function loadXaml {
    param (
        [string]$path
    )

    $xml = New-Object System.Xml.XmlDocument
    $xml.LoadXml((getXamlText $path))
    inlineMergedDictionaries $xml $path

    $stream = New-Object System.IO.MemoryStream
    $xml.Save($stream)
    $stream.Position = 0
    try {
        $loaded = [System.Windows.Markup.XamlReader]::Load($stream)
    } finally {
        $stream.Dispose()
    }

    # 画面の既定のフォント（Font.Body）。XAML のルートが FontFamily="{DynamicResource Font.Body}" で使う。
    # フォントはコードで 1 か所（newAppFontFamily）から入れる。展開した版でも単一 .ps1 版でも同じ値になる
    if ($loaded -is [System.Windows.FrameworkElement]) {
        # 型を明示する（PowerShell のラッパーのまま入れると、DynamicResource が文字列として解決して失敗する）
        $loaded.Resources["Font.Body"] = [System.Windows.Media.FontFamily](newAppFontFamily)
    }
    return $loaded
}

# 画面の既定のフォント。欧文は Segoe UI、日本語など足りない文字は Yu Gothic UI（無ければ Meiryo UI）で表す。
# どれも Windows に入っているので、展開した版も単一 .ps1 版も同じになる（フォントは同梱しない）
function newAppFontFamily {
    return New-Object System.Windows.Media.FontFamily -ArgumentList "Segoe UI, Yu Gothic UI, Meiryo UI"
}

function loadWindow {
    param (
        [string]$path
    )

    $loaded = loadXaml $path

    # 窓のアイコン（タイトルバー・タスクバー）は、ベクターの絵（loadAppIcon）を渡す。
    # WPF が窓のアイコンの大きさ（倍率に応じた大きさ）に描き直す。アイコンが読めなくても画面は開けるようにする。
    $icon = loadAppIcon
    if ($null -ne $icon) {
        $loaded.Icon = $icon
    }

    return $loaded
}

# 画面のアイコン（ベクターの絵。xaml\app_icon.xaml。元データは docs\images\logo.svg）を読み込む。読めなければ $null。
# 窓（loadWindow）・バージョン情報など、アイコンを出す所が同じ 1 つを使う（凍結して共有する）
function loadAppIcon {
    if ($null -eq ${script:appIcon}) {
        try {
            $icon = loadXaml ${iconXamlFile}
            $icon.Freeze()
            ${script:appIcon} = $icon
        } catch {
            return $null
        }
    }
    return ${script:appIcon}
}

# 表のセルなど、コードから色を付ける箇所。色は theme.xaml のトークンから取り、画面と食い違わないようにする
function themeBrush {
    param (
        [string]$key
    )

    return (loadTheme)[$key]
}

# 画面エラーの記録の上限（これ以上になったら前回の分に回す）
${guiErrorLogMaxBytes} = 1MB
# 見出しを最後に書いた記録先（writeErrorLog が、最初の記録・記録先の変更で見出しを書くために覚える）
${script:errorLogHeaderPath} = $null
# 使う側が登録する、記録先を返す式と見出しの行を返す式（setGuiErrorLogSource）
${script:errorLogFileSource} = $null
${script:errorLogHeaderSource} = $null

function setGuiErrorLogSource {
    # 記録先（file）と記録の先頭の見出し（header。行の配列）を返す式を登録する（gui.ps1 が app_host.ps1 を読み込んだ直後に呼ぶ）
    param (
        [scriptblock]$file,
        [scriptblock]$header
    )

    ${script:errorLogFileSource} = $file
    ${script:errorLogHeaderSource} = $header
}

# エラーの記録先。登録が無い（まだ決まっていない）ときは $null を返す
function getGuiErrorLogFile {
    if ($null -eq ${script:errorLogFileSource}) {
        return $null
    }
    return (& ${script:errorLogFileSource})
}

# 記録の先頭に書く見出しの行。登録が無いときは例外を投げる（writeErrorLog は、見出しを作れなくても記録は書く）
function getGuiErrorLogHeader {
    if ($null -eq ${script:errorLogHeaderSource}) {
        throw "getGuiErrorLogHeader: setGuiErrorLogSource で登録されていない"
    }
    return (& ${script:errorLogHeaderSource})
}

# 予期しないエラーを getGuiErrorLogFile のファイルに残す。画面に出したメッセージだけでは、
# どこで起きたのかが後から分からないため（利用者に見せるのは従来どおりメッセージだけ）。
# 例外ではない異常（画面のタイマーの止まりに気づいたなど）は、record を $null にして lines に文を渡す。
# kind は見出しの行に付ける種類の印（docs/design/gui/implementation.md「記録の口」）。
# エラー = 想定外の例外、注意 = 落ちずに動き続ける場面の知らせ、裏の仕事 = 裏の仕事の失敗
function writeErrorLog {
    param (
        [string]$context,
        [System.Management.Automation.ErrorRecord]$record,
        [string[]]$lines = @(),
        [ValidateSet("エラー", "注意", "裏の仕事")]
        [string]$kind = "エラー"
    )

    try {
        $path = getGuiErrorLogFile
        $dir = Split-Path -Parent $path
        if (-not (Test-Path -LiteralPath $dir)) {
            [void][System.IO.Directory]::CreateDirectory($dir)
        }
        # 1 MB 以上なら前回の分（gui_error_log_previous.txt）に回す。合わせておよそ 2 MB で止まる
        try { [void](rotateLogFile $path ${guiErrorLogMaxBytes}) } catch {}
        # 見出し（版と環境）は、このプロセスで最初の記録・記録先が変わった（ワークスペースの切り替え）・ファイルが無かった（回した直後）ときに書く。
        # 見出しを作れなくても記録は書く（起動中は getGuiErrorLogHeader がまだ読み込まれていないことがある）
        $headerText = ""
        # パスは序数の比べで見る（testSameName と同じ比べ。この部品は text.ps1 を読み込まずに使われる（起動の失敗を知らせる道）ため、関数を呼ばない）
        if (![string]::Equals([string]${script:errorLogHeaderPath}, $path, [System.StringComparison]::OrdinalIgnoreCase) -or -not [System.IO.File]::Exists($path)) {
            try {
                $headerText = (@(getGuiErrorLogHeader) -join "`r`n") + "`r`n`r`n"
                ${script:errorLogHeaderPath} = $path
            } catch {
                $headerText = ""
            }
        }
        $detail = if ($null -eq $record) {
            @($lines)
        } else {
            @(
                "$($record.Exception.GetType().FullName): $($record.Exception.Message)"
                "$($record.InvocationInfo.PositionMessage)"
                "$($record.ScriptStackTrace)"
                if ($record.Exception.InnerException) { "内側: $($record.Exception.InnerException)" }
            )
        }
        $body = (@("==== $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss') [${kind}] ${context} ====") + $detail + @("")) -join "`r`n"
        $text = $headerText + $body
        [System.IO.File]::AppendAllText($path, $text, (New-Object System.Text.UTF8Encoding($true)))
    } catch {
        # 記録できなくても、画面の動作は止めない
    }
}
