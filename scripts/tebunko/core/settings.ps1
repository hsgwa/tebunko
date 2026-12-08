# setting.config の読み書き（tebunko の設定）。

# ツールの ID（多重起動の防止・ミューテックスの名前に使う）。
# 起動口（gui.ps1・indexer.ps1）が lib.ps1 より先に、このファイルだけを読み込んで設定を確かめる（repairBrokenSettings）ため、ここで決める
${appId} = "tebunko"

function getDefaultWorkDir {
    # 既定のワークスペース（%USERPROFILE%\Documents\tebunko_ws）。
    # OneDrive にリダイレクトされた「ドキュメント」ではなく、プロファイルの直下の Documents を使う（インデックスが同期でクラウドに上がらないように）
    # 環境変数 TEBUNKO_DEFAULT_WORKSPACE に絶対パスが入っていれば、それを既定のワークスペースにする（開発・確かめ用。
    # テストや実機の確かめが、利用者の既定のワークスペースに触れないようにするための差し替えの口）。入っているのに絶対パスでなければ、
    # 黙って既定のワークスペースに戻らないよう例外にする。引数 profileDir を渡したときは、環境変数を見ない
    param (
        [string]$profileDir = [System.Environment]::GetFolderPath("UserProfile")
    )

    $override = $env:TEBUNKO_DEFAULT_WORKSPACE
    if (!$PSBoundParameters.ContainsKey("profileDir") -and ![string]::IsNullOrWhiteSpace($override)) {
        $override = $override.Trim()
        # ドライブ直下だけ（C:\）やサーバー名だけ（\\server\）は、末尾の区切りを削ると別の意味になるため受け付けない
        if ($override -notmatch '^([A-Za-z]:[\\/]+[^\\/]|\\\\[^\\/]+[\\/]+[^\\/])') {
            throw "TEBUNKO_DEFAULT_WORKSPACE はフォルダまで含めた絶対パスで指定してください: $override"
        }
        return $override.TrimEnd("\", "/")
    }

    return Join-Path $profileDir "Documents\tebunko_ws"
}

function getSettingsFilePath {
    # 設定ファイルのパス。ツールのフォルダに書き込めればそこ、書き込めないとき（Program Files・読み取り専用の共有フォルダ）は
    # 既定のワークスペースの直下に置く（shared\core\data_dir.ps1 の getDataDir）。設定はワークスペースの場所を読む前に見つかる必要があるため、
    # ワークスペースを別の場所に移しても、設定は既定のワークスペースに残る
    param (
        [string]$root,
        [string]$defaultWorkDir
    )

    return Join-Path (getDataDir $root $defaultWorkDir) "setting.config"
}

# 設定ファイル（画面が読み書きする。インデクサはクロール対象フォルダと work の置き場所を読む）。内容は JSON。
# ツールのフォルダに書き込めないときは、既定のワークスペースの直下に置く
${settingsFile} = getSettingsFilePath ${rootDir} (getDefaultWorkDir)

function testSettingsFileName {
    # 設定ファイルと、それに付いてできるファイルの名前か（setting.config・保存の途中で止まると残る setting.config.tmp・
    # 壊れた設定の退避 setting.config.broken-<日時>（同じ名前があれば -2・-3… が付く））。
    # 既定のワークスペースの空の判定では、これらを tebunko のファイルとして数えない
    param (
        [string]$name
    )

    $base = [regex]::Escape([System.IO.Path]::GetFileName(${settingsFile}))
    return [bool]($name -imatch "^${base}(\.tmp|\.broken-\d{8}-\d{6}(-\d+)?)?$")
}

# 検索結果から元のファイルを開くときの開き方（設定 openMode の値）
${openModeNormal}   = "normal"    # そのまま開く（編集する）
${openModeReadOnly} = "readOnly"  # 読み取り専用で開く（誤って上書きしない）
${openModeNew}      = "new"       # 新規（元のファイルを基にした無題の文書）で開く。元のファイルを占有しない
${openModes}        = @(${openModeNormal}, ${openModeReadOnly}, ${openModeNew})

# インデックス作成で、クラウドにだけあるファイル（OneDrive・SharePoint のオンデマンド）をどうするか（設定 cloudFiles の値）
${cloudFilesAsk}      = "ask"       # ダウンロードせずに残す（確認の画面で、ダウンロードして取り込むかを選べる）
${cloudFilesDownload} = "download"  # 確認なしでダウンロードして取り込む
${cloudFilesModes}    = @(${cloudFilesAsk}, ${cloudFilesDownload})

# 検索結果の件数の上限（設定 searchLimit。この件数に達したら照合をやめる）
${searchLimitDefault} = 10000
${searchLimitMin}     = 1000
${searchLimitMax}     = 100000
${searchLimitNone}    = 0  # 制限なし（searchContentIndex の limit の 0 と同じ）

# 検索の対象にするファイルの種類（検索バーのチップ。設定ファイルの fileKinds の値）
${fileKindNames} = @("excel", "word", "powerpoint", "text", "pdf")

function newSettings {
    # 設定の既定値。設定ファイル（JSON）のキーと同じ
    return [ordered]@{
        targetFolders      = @()      # クロール対象フォルダ: @{ name（インデックス名）; path（今フォルダが置かれている場所）; enabled }（記載順。enabled が false は登録のみで取り込まない）
        indexSources       = @()      # 取り込まないインデックスの元のフォルダ: @{ name; path }（別のPC・場所で作ったインデックスを検索するとき）
        searchExcludes     = @()      # 画面の検索対象ツリーでチェックを外したフォルダ: @{ path（フルパス）; subfolders（false はフォルダ直下のファイルだけ） }
        fileKinds          = @()      # 検索の対象にするファイルの種類（excel・word・powerpoint・text の配列。キーが無い・空ならすべて。readFileKinds）
        useRegex           = $false   # 検索ワードを正規表現として扱う
        caseSensitive      = $false   # 英字の大文字と小文字を区別する
        includeShapes      = $true    # 図形（テキストボックス等）の文字も検索する（場所 "<元の場所>[図形]"。index_name.ps1 の objectPlacePattern）
        includeComments    = $true    # コメントも検索する（場所 "<元の場所>[コメント]"）
        includeFileNames   = $false   # ファイル名も検索する（取り込み一覧で「済」と「失敗」のファイル。matchFileNames）
        includeFolderNames = $false   # ファイル名の検索で、フォルダ名（クロール対象フォルダからの相対パス）も照合する。false はファイルの名前だけ
        openMode           = ${openModeNormal}  # 検索結果の元のファイルの開き方: 通常（編集する）/ 読み取り専用 / 新規（元のファイルを基にした無題の文書。占有しない）
        workspaceFolder    = ""       # ワークスペース（インデックス・取り込み一覧・ログを置くフォルダ）。空なら既定（%USERPROFILE%\Documents\tebunko_ws。getDefaultWorkDir）
        cloudFiles         = ${cloudFilesAsk}  # クラウドにだけあるファイルの扱い: ask（ダウンロードせずに残す。確認の画面で選べる）/ download（ダウンロードして取り込む）。知らない値は ask（readCloudFiles）
        searchLimit        = ${searchLimitDefault}  # 検索結果の件数の上限（${searchLimitMin}～${searchLimitMax}。0 は制限なし、範囲の外は近い端、数値にできない・負の数は既定。getSearchLimit）
        indexExtensionExcludes      = [ordered]@{}  # インデックスごとの、取り込まない（対象外にした）拡張子: インデックス名 → 拡張子の配列（Office・PDF・テキストの 86 個の中。getIndexSelectableExtensions。既定は空＝全部取り込む。readTextExtensionSettings）
        indexExtensionExcludesIngested = [ordered]@{}  # 前回取り込んだときの indexExtensionExcludes（インデクサだけが書く。インデックス名 → 取り込まなかった拡張子の配列。名前の項目が無ければ前回は全部取り込んだ。［要更新］の差の元）
        notepadTextExtensions  = @()  # 既定のアプリの代わりにエディタで開くテキストの拡張子（${textOpenExtensions} の中から。既定は空。readTextExtensionSettings）
        textEditorPath         = ""   # 「エディタで開く」に使うプログラムのパス（空はメモ帳。［設定］の［変更…］で選ぶ（writeTextEditorPath）か、設定ファイルを手で直す。testTextEditorPath を通ったものだけ使う）
        ingestThreads      = 0        # Office を使わずに読むファイル（.docx・.pptx など）の読み取りのスレッドの数（1～8。0 はコアの数より 1 少ない数から決める（1～8）。getIngestWorkerCount）。Excel・Word・PowerPoint は種類ごとに 1 つ
    }
}

function readSettings {
    # 設定を newSettings と同じ形で返す。記載の無い項目は既定値。設定ファイルが無ければ既定値
    param (
        [string]$path = ${settingsFile}
    )

    $settings = newSettings
    if (!(Test-Path -LiteralPath $path)) {
        return $settings
    }

    # ロック・共有違反などの読み込みの失敗（IOException）は、壊れているのではないため、そのまま例外にする
    $json = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
    if ($json.Trim() -eq "") {
        return $settings
    }
    try {
        $data = ConvertFrom-Json $json
    } catch {
        # JSON として読めない（壊れている）ときは FormatException にする。ファイルは動かさない（退避は repairBrokenSettings が行う）
        throw (New-Object System.FormatException("$([System.IO.Path]::GetFileName($path)) を読み込めません。（$($_.Exception.Message)）"))
    }
    # 中身が null だけなら、空のファイルと同じく既定値（配列・数値だけのときと同じ扱い）
    if ($null -eq $data) {
        return $settings
    }
    foreach ($key in @($settings.Keys)) {
        $property = $data.PSObject.Properties[$key]
        if ($null -eq $property -or $null -eq $property.Value) {
            continue
        }
        if ($settings[$key] -is [System.Collections.IDictionary]) {
            # オブジェクトのキー（indexExtensionExcludes・indexExtensionExcludesIngested）は、読んだ値をそのまま持つ（整えるのは normalizeIndexTextExcludes）
            $settings[$key] = $property.Value
        } elseif ($settings[$key] -is [array]) {
            $settings[$key] = @($property.Value | Where-Object { $null -ne $_ })
        } elseif ($settings[$key] -is [string]) {
            $settings[$key] = [string]$property.Value
        } elseif ($settings[$key] -is [int]) {
            # 数値。手で書き換えて数値にできないときは既定値
            $number = 0
            if ([int]::TryParse([string]$property.Value, [ref]$number)) {
                $settings[$key] = $number
            }
        } else {
            $settings[$key] = toSettingBool $property.Value $settings[$key]
        }
    }
    return $settings
}

function repairBrokenSettings {
    # 設定ファイルが JSON として読めないとき（ConvertFrom-Json の失敗だけ。空・null だけのファイルは今までどおり既定値で読むため対象外）、
    # 元の中身のまま setting.config.broken-<yyyyMMdd-HHmmss> に移し（同じ名前があれば -2・-3… を付けて、前の退避を上書きしない）、移したパスを返す。
    # 移すと設定ファイルが無くなり、既定値で起動できる。壊れていない・無いときは何もせず空文字を返す。
    # 移せなかったときは例外にする（壊れたファイルを残したまま既定値で上書きしないため）。
    # readSettings はファイルを動かさない。起動口（gui.ps1・indexer.ps1）が、起動の時に 1 回だけ呼ぶ
    param (
        [string]$path = ${settingsFile}
    )

    return invokeSettingsLocked -path $path -action {
        if (!(Test-Path -LiteralPath $path)) {
            return ""
        }
        $json = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8)
        if ($json.Trim() -eq "") {
            return ""
        }
        try {
            $null = ConvertFrom-Json $json
            return ""
        } catch {
            # 壊れている。下で退避する
        }

        $brokenBase = "${path}.broken-" + (Get-Date).ToString("yyyyMMdd-HHmmss")
        $brokenPath = $brokenBase
        $serial = 2
        while (Test-Path -LiteralPath $brokenPath) {
            $brokenPath = "${brokenBase}-${serial}"
            $serial++
        }
        try {
            [System.IO.File]::Move($path, $brokenPath)
        } catch {
            throw "$([System.IO.Path]::GetFileName($path)) が壊れているため退避しようとしましたが、移せませんでした。tebunko を使っているほかのプログラム（ウイルス対策ソフトなど）を確かめてください。（$($_.Exception.Message)）"
        }
        return $brokenPath
    }
}

function getSettingsRecoveryMessage {
    # 壊れた設定ファイルを退避して既定の設定で起動したときの知らせの文言（画面の起動時・画面なしのインデクサで共通）。
    # brokenPath は repairBrokenSettings が返した、退避したファイルのパス
    param (
        [string]$brokenPath
    )

    return "設定ファイルが壊れていたため、既定の設定で起動しました。ワークスペースの場所・登録したフォルダなども既定に戻っています。`n元に戻すには、tebunko を閉じてから、退避したファイル（${brokenPath}）を直して setting.config に置き換え、開き直してください。"
}

function toSettingBool {
    # 設定ファイルの真偽値を読む。手で書き換えた "false" などの文字列は [bool] にすると $true になるため、
    # 文字列は true / false として読み、読めなければ既定値（default）にする
    param (
        $value,
        [bool]$default
    )

    if ($value -is [string]) {
        $parsed = $false
        if ([bool]::TryParse($value.Trim(), [ref]$parsed)) {
            return $parsed
        }
        return $default
    }
    return [bool]$value
}

function writeSettings {
    param (
        $settings,
        [string]$path = ${settingsFile}
    )

    # 書き込みの途中で止まっても設定ファイルが壊れないよう、一時ファイルに書いてから置き換える（BOM なし UTF-8）
    writeTextLinesAtomic $path @((ConvertTo-Json -InputObject $settings -Depth 5)) (New-Object System.Text.UTF8Encoding($false))
}

function invokeSettingsLocked {
    # 設定ファイルの「読む → 変える → 書く」の一続きを、ほかの画面・インデクサ（別のプロセスも）と同時に行わないよう、
    # 設定ファイルごとの名前付きミューテックスの中で action を実行する（同じスレッドの入れ子は通す）。
    # action の出力を返す。5 秒待っても取れなければ例外（invokeWithNamedMutex）
    param (
        [string]$path,
        [scriptblock]$action,
        [int]$timeoutMilliseconds = 5000
    )

    $lockKey = getFolderKey ([System.IO.Path]::GetFullPath($path))
    return invokeWithNamedMutex "Local\${appId}_settings_${lockKey}" $timeoutMilliseconds $action
}

function updateSettings {
    # 設定ファイルを読み直して key の値だけを変えて保存する（ほかの項目は、ほかの画面・処理が保存した内容を保つ）
    param (
        [string]$key,
        $value,
        [string]$path = ${settingsFile}
    )

    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $settings[$key] = $value
        writeSettings $settings $path
    }
}

function getTargetFolders {
    # クロール対象フォルダの一覧（記載順）を返す: @{ Name; Path; Enabled; Subfolders; IngestedSubfolders }。
    #   Name   : インデックス名（work\index 直下のフォルダ名）。インデックスの「名前」で、フォルダの置き場所（Path）とは分けて持つ。
    #            Path を書き換えても Name が同じなら同じインデックスとして扱う（取り込み直さない）。空なら取り込み時に割り当てる（assignIndexNames）
    #   Path   : そのフォルダが今置かれている場所
    #   Enabled: false はチェックなし（登録のみで取り込まない）
    #   Subfolders: false は直下のファイルだけを取り込む（キーが無ければ true = サブフォルダも含める）
    #   IngestedSubfolders: 前回取り込んだときの Subfolders（インデクサだけが書く。キーが無ければ true = 前回は再帰で取り込んだとみなす）。
    #            今の Subfolders との差で、画面の［要更新］を求める
    # 同じフォルダ・同じ名前は最初のものだけ使う（名前の重複は、2 つ目以降を空にして割り当て直す）。
    # フォルダ名として使えない名前（.. ・最後が . ・使えない文字など）も空にして割り当て直す（予約名の aux.backup・CON.txt は、既にある名前なのでそのまま使う）。
    # 書き方が違うだけで同じフォルダを指す場合（ネットワークドライブと UNC パスなど）も同じフォルダとみなす
    # （書き方が違う別名があるのはネットワークのパスだけなので、ネットワークのパスどうしだけを testSameFolder で比べる。
    # 全部の組を比べると、インデックスの数の 2 乗の回数だけ呼んで、数百件で画面が止まって見えるため）
    param (
        [string]$path = ${settingsFile}
    )

    $folders = New-Object System.Collections.Generic.List[object]
    $networkFolders = New-Object System.Collections.Generic.List[string]
    $seenPath = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $seenName = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @((readSettings $path).targetFolders)) {
        $folder = normalizeFolderPath ([string]$item.path)
        if ($folder -eq "" -or -not $seenPath.Add($folder)) {
            continue
        }
        if (testNetworkPath $folder) {
            if (@($networkFolders | Where-Object { testSameFolder $_ $folder }).Count -gt 0) {
                continue
            }
            $networkFolders.Add($folder)
        }
        $name = toSafeFileName ([string]$item.name).Trim()
        # 既にある名前は、予約名（aux.backup など）でもそのまま使い続ける（空にして付け直すと、別の名前のフォルダになり取り込み直しになる）
        if ($name -ne "" -and (getFolderNameProblemText $name $true) -ne "") {
            $name = ""
        }
        if ($name -ne "" -and -not $seenName.Add($name)) {
            $name = ""
        }
        $folders.Add([pscustomobject]@{ Name = $name; Path = $folder; Enabled = ($item.enabled -ne $false); Subfolders = ($item.subfolders -ne $false); IngestedSubfolders = ($item.ingestedSubfolders -ne $false) })
    }
    return $folders.ToArray()
}

function writeTargetFolders {
    # クロール対象フォルダの一覧（@{ Name; Path; Enabled; Subfolders } の配列）を保存する。
    # 前回取り込んだときの設定（ingestedSubfolders）は、渡された項目に IngestedSubfolders があればその値、無ければファイルにある値をパスで引いて保つ
    # （画面は IngestedSubfolders を持たずに渡すので、インデクサが書いた値を画面の古い値で上書きしない。ファイルにも無ければ書かない）
    param (
        [object[]]$folders,
        [string]$path = ${settingsFile}
    )

    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $ingested = newNameTable
        foreach ($old in @($settings.targetFolders)) {
            if ($null -ne $old.ingestedSubfolders) { $ingested[(normalizeFolderPath ([string]$old.path))] = [bool]$old.ingestedSubfolders }
        }
        $settings["targetFolders"] = [object[]]@($folders | Where-Object { $_ } | ForEach-Object {
            $entry = [ordered]@{ name = [string]$_.Name; path = $_.Path; enabled = [bool]$_.Enabled; subfolders = ($_.Subfolders -ne $false) }
            $key = normalizeFolderPath ([string]$_.Path)
            if ($null -ne $_.PSObject.Properties["IngestedSubfolders"]) {
                $entry["ingestedSubfolders"] = ($_.IngestedSubfolders -ne $false)
            } elseif ($ingested.ContainsKey($key)) {
                $entry["ingestedSubfolders"] = $ingested[$key]
            }
            [pscustomobject]$entry
        })
        writeSettings $settings $path
    }
}

function setIngestedSubfolders {
    # インデクサが取り込み終えたフォルダの、そのとき使った subfolders（前回取り込んだときの設定）を書く。
    # values: パス → bool の表（渡したパスの項目の ingestedSubfolders だけを書き、ほかの項目と値は変えない）。
    # 設定を読み直して書く（読む → 書くを排他の中で行う。画面での変更を消さない）
    param (
        [hashtable]$values,
        [string]$path = ${settingsFile}
    )

    $byPath = newNameTable
    foreach ($key in $values.Keys) { $byPath[(normalizeFolderPath ([string]$key))] = [bool]$values[$key] }
    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $items = @($settings.targetFolders)
        foreach ($item in $items) {
            $key = normalizeFolderPath ([string]$item.path)
            if ($byPath.ContainsKey($key)) { $item | Add-Member -NotePropertyName ingestedSubfolders -NotePropertyValue $byPath[$key] -Force }
        }
        $settings["targetFolders"] = [object[]]$items
        writeSettings $settings $path
    }
}

function mergeAssignedIndexNames {
    # 今の設定のクロール対象フォルダ（current。getTargetFolders の形）に、インデクサ・画面が割り当てたインデックス名（assigned。
    # assignIndexNames の結果）を反映した一覧を返す。インデクサが始めに読んだ一覧を丸ごと書き戻すと、その間の画面での変更を消すため、
    # 書き戻す直前に読み直した一覧へ、割り当てた名前だけを足す。
    # 突き合わせる鍵はパス（大文字と小文字は区別しない）。名前は、今の一覧で名前が空の項目にだけ付ける。
    # 同じ名前をほかの項目が使っていれば付けない（空のまま。次の機会に割り当て直す）
    param (
        [object[]]$current,
        [object[]]$assigned
    )

    $assignedNames = New-Object 'System.Collections.Generic.Dictionary[string,string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @($assigned | Where-Object { $_ -and $_.Name })) {
        $assignedNames[[string]$item.Path] = [string]$item.Name
    }
    $used = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @($current | Where-Object { $_ -and $_.Name })) {
        [void]$used.Add([string]$item.Name)
    }

    $result = New-Object System.Collections.Generic.List[object]
    foreach ($item in @($current | Where-Object { $_ })) {
        $name = [string]$item.Name
        if ($name -eq "" -and $assignedNames.ContainsKey([string]$item.Path) -and $used.Add($assignedNames[[string]$item.Path])) {
            $name = $assignedNames[[string]$item.Path]
        }
        $result.Add([pscustomobject]@{ Name = $name; Path = $item.Path; Enabled = $item.Enabled; Subfolders = $item.Subfolders; IngestedSubfolders = $item.IngestedSubfolders })
    }
    return $result.ToArray()
}

function saveAssignedIndexNames {
    # 割り当てたインデックス名（assigned。assignIndexNames の結果）を設定に保存し、保存した一覧（@{ Name; Path; Enabled }）を返す。
    # 設定を読み直し（ほかの画面・インデクサの変更を保つ）、mergeAssignedIndexNames で名前だけを足して書く（読む → 書くを排他の中で行う）。
    # 名前を付けられなかった項目（同じ名前をほかの項目が使っている・ほかが先に名前を付けた）は、返す一覧でも設定のとおり（空か、先に付いた名前）
    param (
        [object[]]$assigned,
        [string]$path = ${settingsFile}
    )

    return invokeSettingsLocked -path $path -action {
        $merged = @(mergeAssignedIndexNames @(getTargetFolders $path) $assigned)
        writeTargetFolders $merged $path
        return $merged
    }
}

function readIndexSources {
    # 取り込まないインデックスの元のフォルダ（indexSources）を @{ Name; Path } の配列で返す。
    # 別の PC・場所で作ったインデックスを検索するとき、そのインデックス名の元のフォルダを覚えておくために使う
    param (
        [string]$path = ${settingsFile}
    )

    $items = New-Object System.Collections.Generic.List[object]
    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($item in @((readSettings $path).indexSources)) {
        $name = ([string]$item.name).Trim()
        $folder = normalizeFolderPath ([string]$item.path)
        if ($name -eq "" -or $folder -eq "" -or -not $seen.Add($name)) {
            continue
        }
        $items.Add([pscustomobject]@{ Name = $name; Path = $folder })
    }
    return $items.ToArray()
}

function writeIndexSources {
    param (
        [object[]]$sources,
        [string]$path = ${settingsFile}
    )

    updateSettings "indexSources" ([object[]]@($sources | Where-Object { $_ } | ForEach-Object {
        [pscustomobject]@{ name = $_.Name; path = $_.Path }
    })) $path
}

function setIndexSourceFolder {
    # インデックス名に対する元のフォルダ（今そのフォルダが置かれている場所）を設定に記録する。
    # クロール対象フォルダにある名前ならそのパスを書き換え、無ければ indexSources に記録する。
    # 「名前」と「置き場所」を分けて持つため、フォルダを移した場合もこの 1 か所を書き換えるだけで済む
    param (
        [string]$name,
        [string]$folder,
        [string]$path = ${settingsFile}
    )

    # 名前は文字の並びそのもの（大文字・小文字だけ区別しない）で比べる。-eq はカルチャに従い、ソフトハイフンなどを無視して
    # 別の名前（利用者自身の対象フォルダ）に一致してしまう。前後の空白（全角空白を含む）がある名前は、読み込み（readIndexSources）で
    # 前後を削るため同じ名前として読み戻せない。記録しない（確認の判定と食い違わせない）
    $name = [string]$name
    $folder = normalizeFolderPath $folder
    if (!(testSourceNameRecordable $name) -or $folder -eq "") {
        return
    }

    invokeSettingsLocked -path $path -action {
        $same = { param ($other) [string]::Equals([string]$other, $name, [System.StringComparison]::OrdinalIgnoreCase) }
        $targets = @(getTargetFolders $path)
        if (@($targets | Where-Object { & $same $_.Name }).Count -gt 0) {
            writeTargetFolders @($targets | ForEach-Object {
                if (& $same $_.Name) { [pscustomobject]@{ Name = $_.Name; Path = $folder; Enabled = $_.Enabled; Subfolders = $_.Subfolders; IngestedSubfolders = $_.IngestedSubfolders } } else { $_ }
            }) $path
            return
        }

        $sources = @(@(readIndexSources $path | Where-Object { !(& $same $_.Name) }) + @([pscustomobject]@{ Name = $name; Path = $folder }))
        writeIndexSources $sources $path
    }
}

${searchOptionKeys} = [ordered]@{
    UseRegex = "useRegex"; CaseSensitive = "caseSensitive"
    IncludeShapes = "includeShapes"; IncludeComments = "includeComments"; IncludeFileNames = "includeFileNames"
    IncludeFolderNames = "includeFolderNames"
}


function readSearchOption {
    # 画面の検索オプションを @{ UseRegex; CaseSensitive; IncludeShapes; IncludeComments; IncludeFileNames; IncludeFolderNames } で返す。
    # 設定が無ければ、文字どおり・大文字と小文字を区別しない・図形とコメントも検索する・ファイル名は検索しない・ファイル名の検索はファイルの名前だけ
    # （検索するファイルの種類は readFileKinds）
    param (
        [string]$path = ${settingsFile}
    )

    $settings = readSettings $path
    $option = @{}
    foreach ($name in ${searchOptionKeys}.Keys) {
        $option[$name] = $settings[${searchOptionKeys}[$name]]
    }
    return $option
}

function writeSearchOption {
    # 画面の検索オプションを保存する。option（readSearchOption と同じ形）にある項目だけを変える
    param (
        [hashtable]$option,
        [string]$path = ${settingsFile}
    )

    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        foreach ($name in ${searchOptionKeys}.Keys) {
            if ($option.ContainsKey($name)) {
                $settings[${searchOptionKeys}[$name]] = $option[$name]
            }
        }
        writeSettings $settings $path
    }
}

function readFileKinds {
    # 検索の対象にするファイルの種類（${fileKindNames} の値）を、${fileKindNames} の順の配列で返す。
    # キーが無い・空・知らない値だけのときは、すべての種類（絞り込まない）
    param (
        [string]$path = ${settingsFile}
    )

    $chosen = @(@((readSettings $path).fileKinds) | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() })
    $kinds = @(${fileKindNames} | Where-Object { $chosen -contains $_ })
    if ($kinds.Count -eq 0) {
        return @(${fileKindNames})
    }
    return $kinds
}

function writeFileKinds {
    # 検索の対象にするファイルの種類を保存する。知らない値は捨てる（すべての種類を選んでいるときは空で保存する）。
    # 1 つも選んでいないときは保存しない（空は「すべて」の意味で保存の形を変えないため、前に保存した種類のまま）
    param (
        [object[]]$kinds,
        [string]$path = ${settingsFile}
    )

    $chosen = @(${fileKindNames} | Where-Object { @($kinds) -contains $_ })
    if ($chosen.Count -eq 0) {
        return
    }
    if ($chosen.Count -eq ${fileKindNames}.Count) {
        $chosen = @()
    }
    updateSettings "fileKinds" ([object[]]$chosen) $path
}

function normalizeTextExtensions {
    # 設定から読んだテキストの拡張子の値の形を整えて返す。文字列でないもの・`.` で始まらないもの・空白や \ / * ? を含むもの・重複は捨て、小文字にそろえる。
    # ${textExtensions}（75 個）に無い拡張子も捨てない（後の版で選べる拡張子が増えても、書き戻しで消さないため）。
    # 75 個に絞るのは使う側（getTextTargetExtensions・getTextOpenWay）
    param (
        $values
    )

    $result = New-Object System.Collections.Generic.List[string]
    foreach ($value in @($values)) {
        if ($value -isnot [string]) {
            continue
        }
        $extension = $value.Trim().ToLowerInvariant()
        if ($extension -match '^\.[^\s\\/*?]+$' -and -not $result.Contains($extension)) {
            $result.Add($extension)
        }
    }
    return @($result.ToArray())
}

function normalizeIndexTextExcludes {
    # 設定から読んだ indexExtensionExcludes（インデックス名 → 取り込まない拡張子の配列のオブジェクト）を、名前 → 配列の Hashtable にして返す。
    # オブジェクトでない値・配列が読めない名前・空の配列になる名前は、既定（全部取り込む）として項目を作らない
    param (
        $value
    )

    # 名前は序数の比べの表で持つ（@{} はソフトハイフンだけ違うインデックス名を 1 つにまとめ、片方の設定を失う）
    $result = newNameTable
    $isObject = ($value -is [System.Collections.IDictionary]) -or ($value -is [System.Management.Automation.PSCustomObject])
    if (-not $isObject) {
        return $result
    }
    $pairs = $(if ($value -is [System.Collections.IDictionary]) { @($value.Keys | ForEach-Object { @{ Name = [string]$_; Value = $value[$_] } }) } else { @($value.PSObject.Properties | ForEach-Object { @{ Name = [string]$_.Name; Value = $_.Value } }) })
    foreach ($pair in $pairs) {
        $excluded = @(normalizeTextExtensions $pair.Value)
        if ($pair.Name -ne "" -and $excluded.Count -gt 0) {
            $result[$pair.Name] = $excluded
        }
    }
    return $result
}

function readTextExtensionSettings {
    # テキストの拡張子の設定を @{ IndexExcludes（インデックス名 → 取り込まない拡張子の配列）; IndexExcludesIngested（前回取り込んだときの IndexExcludes。名前の項目が無ければ前回は全部取り込んだ）; Notepad（エディタで開く拡張子）; EditorPath（エディタのパス。空はメモ帳） } で返す。
    # 拡張子は形だけ整えたもの（75 個の外も持つ。キーが無ければ空）
    param (
        [string]$path = ${settingsFile}
    )

    $settings = readSettings $path
    return @{
        IndexExcludes = (normalizeIndexTextExcludes $settings.indexExtensionExcludes)
        IndexExcludesIngested = (normalizeIndexTextExcludes $settings.indexExtensionExcludesIngested)
        Notepad       = @(normalizeTextExtensions $settings.notepadTextExtensions)
        EditorPath    = [string]$settings.textEditorPath
    }
}

function getTextEditorVersionNames {
    # エディタに指定された実行ファイルの版の情報の「元の名前（OriginalFilename）」と「内部名（InternalName）」を読む（ファイルを読むだけ。プロセスは起動しない）。
    # 返す値: @{ Ok（読めたか。例外なら $false）; OriginalFilename; InternalName }。版の情報が無ければ Ok は $true で、名前は空
    param (
        [string]$path
    )

    try {
        $info = [System.Diagnostics.FileVersionInfo]::GetVersionInfo($path)
        return @{ Ok = $true; OriginalFilename = [string]$info.OriginalFilename; InternalName = [string]$info.InternalName }
    } catch {
        return @{ Ok = $false; OriginalFilename = ""; InternalName = "" }
    }
}

function writeIndexTextExcludes {
    # そのインデックス（名前）の、取り込まない拡張子を保存する。ほかのインデックス・ほかのキーは保つ（読む → 書くを 1 回の鍵の中で行う）。空なら項目を消す
    param (
        [string]$name,
        [object[]]$excluded,
        [string]$path = ${settingsFile}
    )

    $excludedValue = @(normalizeTextExtensions $excluded)
    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $all = normalizeIndexTextExcludes $settings.indexExtensionExcludes
        if ($excludedValue.Count -eq 0) {
            $all.Remove($name)
        } else {
            $all[$name] = $excludedValue
        }
        setIndexTextExcludesTable $settings "indexExtensionExcludes" $all
        writeSettings $settings $path
    }
}

function setIndexTextExcludesTable {
    # 設定の表（indexExtensionExcludes・indexExtensionExcludesIngested。名前 → 配列の Hashtable）を、名前の順に並べたオブジェクトにして設定へ入れる
    param (
        $settings,
        [string]$key,
        [hashtable]$table
    )

    # [ordered]@{} はカルチャの比べで、ソフトハイフンだけ違う名前を 1 つにまとめるため、序数の比べの順序付きの表にする
    $ordered = newOrderedNameTable
    foreach ($name in (getSortedNames @($table.Keys))) {
        $ordered[$name] = @($table[$name])
    }
    $settings[$key] = $ordered
}

function renameIndexTextExcludes {
    # インデックスの名前を変えたとき、取り込まない拡張子の項目（今の設定と、前回取り込んだときの設定）のキーを付け替える
    # （新しい名前の項目があれば古い名前のものに置き換える）。古い名前の項目が無ければ何もしない
    param (
        [string]$oldName,
        [string]$newName,
        [string]$path = ${settingsFile}
    )

    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $changed = $false
        foreach ($key in @("indexExtensionExcludes", "indexExtensionExcludesIngested")) {
            $all = normalizeIndexTextExcludes $settings[$key]
            if (-not $all.ContainsKey($oldName)) {
                continue
            }
            # 大文字・小文字だけの改名（abc → ABC）では、Hashtable がキーの大文字・小文字を区別しないので、先に古い値を控えて消してから、新しい名前で入れる
            $moved = $all[$oldName]
            $all.Remove($oldName)
            $all[$newName] = $moved
            setIndexTextExcludesTable $settings $key $all
            $changed = $true
        }
        if ($changed) {
            writeSettings $settings $path
        }
    }
}

function removeIndexTextExcludes {
    # インデックスを削除したとき、そのインデックスの取り込まない拡張子の項目（今の設定と、前回取り込んだときの設定）を消す。項目が無ければ何もしない
    param (
        [string]$name,
        [string]$path = ${settingsFile}
    )

    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $changed = $false
        foreach ($key in @("indexExtensionExcludes", "indexExtensionExcludesIngested")) {
            $all = normalizeIndexTextExcludes $settings[$key]
            if ($all.ContainsKey($name)) {
                $all.Remove($name)
                setIndexTextExcludesTable $settings $key $all
                $changed = $true
            }
        }
        if ($changed) {
            writeSettings $settings $path
        }
    }
}

function setIngestedTextExcludes {
    # インデクサが取り込み終えたインデックスの、そのとき使った取り込まない拡張子（前回取り込んだときの設定）を書く。
    # values: インデックス名 → 取り込まなかった拡張子の配列の表（渡した名前の項目だけを書き、空なら項目を消す。ほかの名前は変えない）。
    # 設定を読み直して書く（読む → 書くを排他の中で行う。画面での変更を消さない）
    param (
        [hashtable]$values,
        [string]$path = ${settingsFile}
    )

    $normalized = newNameTable
    foreach ($name in @($values.Keys)) { $normalized[[string]$name] = @(normalizeTextExtensions $values[$name]) }
    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $all = normalizeIndexTextExcludes $settings.indexExtensionExcludesIngested
        foreach ($name in @($normalized.Keys)) {
            if ($normalized[$name].Count -eq 0) {
                $all.Remove($name)
            } else {
                $all[$name] = $normalized[$name]
            }
        }
        setIndexTextExcludesTable $settings "indexExtensionExcludesIngested" $all
        writeSettings $settings $path
    }
}

function writeTextOpenSettings {
    # エディタで開く拡張子（実行・登録になる拡張子は書かない。既定からの差だけ）を保存する。ほかのキーは保つ
    param (
        [object[]]$notepad,
        [string]$path = ${settingsFile}
    )

    $notepadValue = @(normalizeTextExtensions $notepad | Where-Object { ${textNotepadExtensions} -notcontains $_ })
    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $settings.notepadTextExtensions = $notepadValue
        writeSettings $settings $path
    }
}

function writeTextEditorPath {
    # 「エディタで開く」に使うプログラムのパス（textEditorPath）だけを保存する。ほかのキーは保つ。空はメモ帳（既定）に戻す。
    # 値は検査しない（状態層から画面の判断層は呼べないため）。空でない値を書くのは、選んだものを getTextEditorPickResult で確かめた後だけにする（tests/meta/safety.Tests.ps1 が確かめる）
    param (
        [string]$editorPath,
        [string]$path = ${settingsFile}
    )

    invokeSettingsLocked -path $path -action {
        $settings = readSettings $path
        $settings.textEditorPath = $editorPath
        writeSettings $settings $path
    }
}

function readOpenMode {
    # 元のファイルの開き方（${openModes} のいずれか）を返す。設定が無い・知らない値なら「通常」
    param (
        [string]$path = ${settingsFile}
    )

    $mode = (readSettings $path).openMode
    if (${openModes} -contains $mode) {
        return $mode
    }
    return ${openModeNormal}
}

function writeOpenMode {
    param (
        [string]$mode,
        [string]$path = ${settingsFile}
    )

    updateSettings "openMode" $mode $path
}

function readCloudFiles {
    # クラウドにだけあるファイルの扱い（${cloudFilesModes} のいずれか）を返す。設定が無い・知らない値なら ask
    param (
        [string]$path = ${settingsFile}
    )

    $mode = (readSettings $path).cloudFiles
    if (${cloudFilesModes} -contains $mode) {
        return $mode
    }
    return ${cloudFilesAsk}
}

function getSearchLimit {
    # 検索結果の件数の上限として使う値を返す。0 は制限なし、数値にできない・負の数は既定、範囲の外は近い端に寄せる
    param (
        $value
    )

    $number = 0
    if (!([int]::TryParse([string]$value, [ref]$number)) -or $number -lt 0) {
        return ${searchLimitDefault}
    }
    if ($number -eq ${searchLimitNone}) {
        return ${searchLimitNone}
    }
    return [Math]::Min([Math]::Max($number, ${searchLimitMin}), ${searchLimitMax})
}

function readSearchLimit {
    # 検索結果の件数の上限を返す（getSearchLimit で寄せる）。設定が無ければ既定
    param (
        [string]$path = ${settingsFile}
    )

    return getSearchLimit (readSettings $path).searchLimit
}

function writeSearchLimit {
    # 検索結果の件数の上限を保存する。0（制限なし）か範囲の中だけ書く。それ以外は例外にして、設定は変えない
    param (
        [int]$value,
        [string]$path = ${settingsFile}
    )

    if ($value -ne ${searchLimitNone} -and ($value -lt ${searchLimitMin} -or $value -gt ${searchLimitMax})) {
        throw "検索結果の件数の上限は、0（制限なし）か ${searchLimitMin}～${searchLimitMax} で指定してください: $value"
    }
    updateSettings "searchLimit" $value $path
}

function writeCloudFiles {
    param (
        [string]$mode,
        [string]$path = ${settingsFile}
    )

    updateSettings "cloudFiles" $mode $path
}

# 既定のワークスペースが空でないときの文言（画面の［既定に戻す］・起動時、インデクサで共通）
function getDefaultWorkspaceError {
    param (
        [string]$folder
    )

    return "「${folder}」は空のフォルダではありません。ワークスペースには別の空のフォルダを選んでください（［設定］の［変更…］）。"
}

function testDefaultWorkspace {
    # 既定のワークスペースを使えるか: @{ Usable; Folder; Message }。
    # 使える: 無い（使うときに作る）・空（設定ファイルと、それに付いてできるファイルだけの場合を含む）・前から使っているワークスペース（store・前の版の content_index・index・ingest_status.tsv がある）。
    # それ以外（ほかのファイルが置いてある）は、インデックスのファイルと混ざるため使わせない
    param (
        [string]$folder = (getDefaultWorkDir)
    )

    $result = @{ Usable = $true; Folder = $folder; Message = "" }
    # 既定の場所がネットワークにある（プロファイルが共有にある・環境変数 TEBUNKO_DEFAULT_WORKSPACE が UNC のパス）ときは、
    # 画面のスレッドで中身を数えない（届かないと止まる）。確かめず、使えるものとして扱う
    if (testNetworkPath $folder) {
        return $result
    }
    if (![System.IO.Directory]::Exists($folder)) {
        return $result
    }
    # 設定ファイルと、それに付いてできるファイルは数えない（既定のワークスペースは、書き込めないときの設定ファイルの置き場所でもある）。
    # 処理の記録（trace。環境変数 TEBUNKO_TRACE を付けたときだけできる診断用のフォルダ）も数えない
    $known = [Workspace]::new($folder)
    $traceName = [System.IO.Path]::GetFileName($known.TraceDir)
    $names = @(foreach ($entry in (selectFirstEntries ([System.IO.Directory]::EnumerateFileSystemEntries($folder)) 1000)) {
        $name = [System.IO.Path]::GetFileName($entry)
        if (-not (testSettingsFileName $name) -and $name -ne $traceName) { $name }
    })
    $knownNames = @($known.StoreDir, $known.OldIndexDir, $known.LegacyIndexDir, $known.OldStatusFile) | ForEach-Object { [System.IO.Path]::GetFileName($_) }
    if ($names.Count -eq 0 -or @($names | Where-Object { $knownNames -contains $_ }).Count -gt 0) {
        return $result
    }
    $result.Usable = $false
    $result.Message = getDefaultWorkspaceError $folder
    return $result
}

function getWorkspaceBlockMessage {
    # 今のワークスペースが既定の場所で、そこにほかのファイルが置いてあるなら、その文言（使えるなら空）。
    # インデックスのファイルと混ざるため、インデックス作成を始めず、［設定］で別のフォルダを選んでもらう
    param (
        [string]$current = $workspace.Dir,
        [string]$defaultDir = (getDefaultWorkDir)
    )

    if (!(testSameFolder $current $defaultDir)) {
        return ""
    }
    return (testDefaultWorkspace $defaultDir).Message
}

function getWorkDir {
    # work の置き場所を返す。設定 workspaceFolder が空なら既定（getDefaultWorkDir）。
    # 手で書いた相対パスは、設定ファイルのフォルダからとみなす
    param (
        [string]$path = ${settingsFile}
    )

    $folder = ([string](readSettings $path).workspaceFolder).Trim()
    if ($folder -eq "") {
        return getDefaultWorkDir
    }
    $folder = [System.Environment]::ExpandEnvironmentVariables($folder)
    return [System.IO.Path]::GetFullPath([System.IO.Path]::Combine([System.IO.Path]::GetDirectoryName($path), $folder)).TrimEnd("\")
}

function writeWorkspaceFolder {
    # work の置き場所を保存する。既定の場所なら空にする（ツールのフォルダを移しても既定のまま付いてくるように）
    param (
        [string]$folder,
        [string]$path = ${settingsFile}
    )

    $folder = ([string]$folder).Trim().TrimEnd("\")
    if ($folder -ne "" -and (testSameFolder $folder (getDefaultWorkDir))) {
        $folder = ""
    }
    updateSettings "workspaceFolder" $folder $path
}
