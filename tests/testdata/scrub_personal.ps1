# 生成したテストデータから、実行した人の情報を取り除く（make_testdata.ps1 が最後に呼ぶ）。
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File tests\testdata\scrub_personal.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File tests\testdata\scrub_personal.ps1 -Names "山田 太郎"
#
# リポジトリは公開しているため、Office が埋め込む作成者名・保存先の絶対パス・アカウント ID をコミットできない。
# 埋め込まれる場所の一覧は README.md の「生成」にある。
#
# 名前は決め打ちにせず、次から集めて test に置き換える（実行する人ごとに違うため）。
#   - Windows のユーザー名（$env:USERNAME）と、プロファイルのフォルダ名（C:\Users\<名前>）
#   - Office のユーザー名・頭文字（レジストリの HKCU\Software\Microsoft\Office\Common\UserInfo）
#   - -Names で渡した名前
#   - ファイルの中の、作成者名（docProps/core.xml）とコメントの作成者の表示名（Microsoft アカウントの表示名。xl/persons の displayName、
#     word/people.xml の w15:author、w:author、ppt の authors.xml・commentAuthors.xml の name）
#
# あわせて、名前を知らなくても消せるものは形で消す。
#   - docProps/core.xml の作成者・最終更新者、ODF の meta.xml の作成者 … test
#   - docProps/app.xml の会社名・管理者・ハイパーリンクの基点 … 空。ODF の最後に印刷した人（meta:printed-by）… test
#   - コメント・変更履歴に付く Microsoft アカウント ID（userId 属性）… 同じ長さの 0
#   - コメントの作成者の表示名（上の属性）… test
#   - 保存先の絶対パス（xl/workbook.xml の x15ac:absPath。包んでいる mc:AlternateContent ごと）… 取り除く
#   - プリンターの設定（xl/printerSettings/*.bin・word/printerSettings/*.bin。プリンター名を持つ）… 部品・関係・pageSetup の r:id・w:printerSettings・種類の登録を取り除く
#     （シートがバイナリの .xlsb は、関係を消せないため残す。プリンター名は tools/check_commit.ps1 が確かめる）
#
# 形式によって置き換え方が違う。
#   - ZIP（OOXML・ODF）: 中の XML を書き換える。書き換えが要らないエントリは元の圧縮データのまま残す
#     （ODF の mimetype は無圧縮で先頭に置く決まりがあるため、開かずにそのまま残す）
#   - 旧形式（複合ドキュメント）・PDF・ZIP の中のバイナリ（.xlsb の xl/workbook.bin など）:
#     レコード長やオフセットが崩れるため、バイト長を変えずに置き換える（test_ のように _ で長さを揃える）
#   - テキスト（.txt など）: そのまま test に置き換える
param (
    [string[]]$Path = @("$PSScriptRoot\office", "$PSScriptRoot\設定例", "$PSScriptRoot\manual"),
    [string[]]$Names = @(),
    [switch]$NoAutoNames   # 自動で名前を集めない（テスト用）
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$replacement = "test"
$textExtensions = @(".txt", ".csv", ".tsv", ".xml", ".md", ".json", ".config", ".ini")
$zipXmlPattern = '(?i)\.(xml|rels|vml)$'

$encodings = @(
    [System.Text.Encoding]::GetEncoding(932),
    (New-Object System.Text.UTF8Encoding($false)),
    [System.Text.Encoding]::Unicode
)

# 置き換える名前を集める
function getNames {
    $found = New-Object System.Collections.Generic.List[string]
    foreach ($name in $Names) { $found.Add($name) }
    if (!$NoAutoNames) {
        $found.Add($env:USERNAME)
        $found.Add((Split-Path $env:USERPROFILE -Leaf))
        $userInfo = "HKCU:\Software\Microsoft\Office\Common\UserInfo"
        if (Test-Path $userInfo) {
            $info = Get-ItemProperty $userInfo
            $found.Add([string]$info.UserName)
            $found.Add([string]$info.UserInitials)
        }
    }
    # ファイルの中のコメントの作成者の表示名（Microsoft アカウントの表示名。-NoAutoNames でも集める。ファイルから決まり、実行する人に依らないため）
    foreach ($root in $Path) {
        if (!(Test-Path -LiteralPath $root)) { continue }
        foreach ($item in @(Get-ChildItem -LiteralPath $root -Recurse -File -Force)) {
            if ($item.Length -eq 0 -or !(isZip $item.FullName)) { continue }
            try { foreach ($author in (collectAuthorNames ([System.IO.File]::ReadAllBytes($item.FullName)))) { $found.Add($author) } } catch { Write-Verbose "ZIP として開けない: $($item.FullName)" }
        }
    }
    # 短すぎる名前・ありふれた語は関係ない文字列まで置き換えてしまうため除く（user だと C:\Users まで変わる）。test 自体も除く
    $common = '^(?i)(test[_0-9]*|users?|admin(istrator)?|owner|guest|default|public|windows|microsoft|office|pc)$'
    $result = @($found | ForEach-Object { if ($_) { $_.Trim() } } |
        Where-Object { $_ -and $_.Length -ge 2 -and $_ -notmatch $common } |
        Sort-Object Length -Descending | Select-Object -Unique)
    # 1 文字の差で別の単語と重なりやすい 2 文字の名前は、日本語（頭文字ではない）のときだけ使う
    return @($result | Where-Object { $_.Length -ge 3 -or $_ -match '[^\x00-\x7F]' })
}

# 同じバイト長の置き換え文字列（test_ のように _ で埋める。長い名前より短ければ切る）
function sameLengthBytes([System.Text.Encoding]$encoding, [int]$byteLength) {
    $unit = $encoding.GetByteCount("a")
    $chars = [Math]::Floor($byteLength / $unit)
    $text = ($replacement + ("_" * $chars)).Substring(0, $chars)
    return $encoding.GetBytes($text)
}

# ASCII の英字は大文字・小文字を区別しない（パスの中の名前は先頭が大文字のこともある）
function foldByte([byte]$value) {
    if ($value -ge 0x41 -and $value -le 0x5A) { return [byte]($value + 0x20) }
    return $value
}

# $pattern は小文字にしたもの（foldByte 済み）を渡す
function indexOfBytes([byte[]]$data, [byte[]]$pattern, [int]$start) {
    $lower = $pattern[0]
    $upper = if ($lower -ge 0x61 -and $lower -le 0x7A) { [byte]($lower - 0x20) } else { $lower }
    $last = $data.Length - $pattern.Length
    $i = $start
    while ($i -le $last) {
        # 先頭のバイトの候補を IndexOf で探し（速い）、残りを 1 バイトずつ比べる
        $a = [Array]::IndexOf($data, $lower, $i, $last - $i + 1)
        $b = if ($upper -ne $lower) { [Array]::IndexOf($data, $upper, $i, $last - $i + 1) } else { -1 }
        if ($a -lt 0) { $i = $b } elseif ($b -lt 0) { $i = $a } else { $i = [Math]::Min($a, $b) }
        if ($i -lt 0) { return -1 }
        $match = $true
        for ($k = 1; $k -lt $pattern.Length; $k++) {
            if ((foldByte $data[$i + $k]) -ne $pattern[$k]) { $match = $false; break }
        }
        if ($match) { return $i }
        $i++
    }
    return -1
}

# バイト長を変えずに名前を置き換える。置き換えた数を返す
function scrubBytesInPlace([byte[]]$data, [string[]]$names) {
    $count = 0
    foreach ($name in $names) {
        foreach ($encoding in $encodings) {
            # 大文字・小文字の違いは ASCII の英字だけ見る（indexOfBytes）
            $pattern = [byte[]]@($encoding.GetBytes($name) | ForEach-Object { foldByte $_ })
            if ($pattern.Length -eq 0) { continue }
            $fill = sameLengthBytes $encoding $pattern.Length
            $position = indexOfBytes $data $pattern 0
            while ($position -ge 0) {
                [Array]::Copy($fill, 0, $data, $position, $fill.Length)
                # 半端なバイト（UTF-16 で奇数長になる場合など）は _ で埋める
                for ($k = $fill.Length; $k -lt $pattern.Length; $k++) { $data[$position + $k] = 0x5F }
                $count++
                $position = indexOfBytes $data $pattern ($position + $pattern.Length)
            }
        }
    }
    return $count
}

# XML（ZIP の中）の文字列を置き換える。長さは変わってよい
function scrubXml([string]$text, [string[]]$names) {
    foreach ($name in $names) {
        $text = [regex]::Replace($text, [regex]::Escape($name), $replacement, "IgnoreCase")
    }
    $text = [regex]::Replace($text, '<(dc:creator|cp:lastModifiedBy|meta:initial-creator|meta:printed-by)>[^<]*</\1>', "<`$1>$replacement</`$1>")
    $text = [regex]::Replace($text, '<((?:\w+:)?(?:Company|Manager|HyperlinkBase))>[^<]*</\1>', '<$1></$1>')
    $text = [regex]::Replace($text, '(?i)\b((?:w15:)?userId=")([^"]*)(")', {
            param($match)
            $match.Groups[1].Value + ("0" * $match.Groups[2].Value.Length) + $match.Groups[3].Value
        })
    # コメントの作成者の表示名（名前を集め損ねても残さない。集めた名前は getNames が先に置き換える）
    foreach ($pattern in $authorNamePatterns) {
        $text = [regex]::Replace($text, $pattern, {
                param($match)
                $value = $match.Groups[2]
                $match.Value.Substring(0, $value.Index - $match.Index) + $replacement + $match.Value.Substring($value.Index - $match.Index + $value.Length)
            })
    }
    # 作成者の頭文字（2 文字の英字の頭文字は名前として集めないため、形で消す）
    $text = [regex]::Replace($text, '((?:<(?:p188:author|p:cmAuthor)\b[^>]*?\binitials=")|\bw:initials=")[^"]*"', "`${1}t`"")
    # 秘密度ラベルの組織の ID（docMetadata/LabelInfo.xml の siteId）… 0 の GUID
    $text = [regex]::Replace($text, '(\bsiteId="\{?)[0-9A-Fa-f-]+(\}?")', '${1}00000000-0000-0000-0000-000000000000$2')
    # 保存先の絶対パス（Excel が mc:AlternateContent に包んで書く）
    $text = [regex]::Replace($text, '<mc:AlternateContent\b[^>]*>(?:(?!</mc:AlternateContent>).)*?absPath\b(?:(?!</mc:AlternateContent>).)*</mc:AlternateContent>', '')
    $text = [regex]::Replace($text, '<x15ac:absPath\b[^>]*/>', '')
    if ($removePrinterSettings) {
        # プリンターの設定の部品（エントリは scrubZip が消す）への関係と、それを指す pageSetup の r:id、部品の種類の登録
        $text = [regex]::Replace($text, '<Relationship\b[^>]*relationships/printerSettings"[^>]*/>', '')
        $text = [regex]::Replace($text, '(<pageSetup\b[^>]*?)\s+r:id="[^"]*"', '$1')
        # Word は word/settings.xml の w:printerSettings が関係を指す
        $text = [regex]::Replace($text, '<w:printerSettings\b[^>]*/>', '')
        $text = [regex]::Replace($text, '<Override\b[^>]*ContentType="[^"]*printerSettings"[^>]*/>', '')
        if (!$keepBinDefault) { $text = [regex]::Replace($text, '<Default\b[^>]*ContentType="[^"]*printerSettings"[^>]*/>', '') }
    }
    return $text
}

# 作成者・利用者の名前が入る属性（Excel の xl/persons・変更の記録（revisions）・ピボットの更新者・ブックの保護、Word の people.xml・コメント・
# 変更履歴・編集の許可（w:ed）、PowerPoint の authors.xml・commentAuthors.xml・共同編集の記録（changesInfos））。グループ 2 が名前。
# 外部データの接続（xl/connections.xml）とユーザー設定のプロパティ（docProps/custom.xml）は、壊さずに消せないため取り除かず、tools/check_commit.ps1 が止める
$authorNamePatterns = @(
    '(<[\w:]*person\b[^>]*?\b(?:\w+:)?displayName=")([^"]*)"',
    '(<[\w:]*chgData\b[^>]*?\bname=")([^"]*)"',
    '(<[\w:]*header\b[^>]*?\buserName=")([^"]*)"',
    '(<[\w:]*userInfo\b[^>]*?\bname=")([^"]*)"',
    '(<[\w:]*pivotCacheDefinition\b[^>]*?\brefreshedBy=")([^"]*)"',
    '(<[\w:]*fileSharing\b[^>]*?\buserName=")([^"]*)"',
    '(\bw:ed=")([^"]*)"',
    '(\bw15:author=")([^"]*)"',
    '(\bw:author=")([^"]*)"',
    '(<(?:p188:author|p:cmAuthor)\b[^>]*?\bname=")([^"]*)"'
)
# プリンターの設定の部品（プリンター名を持つ）。XML の部品から関係をたどる .xlsx などでだけ消す（.xlsb はシートがバイナリで、関係を消せない）
$printerSettingsPattern = '(?i)(^|/)printerSettings/[^/]+\.bin$'
$removePrinterSettings = $false
$keepBinDefault = $false

# ZIP の中の部品から、作成者名（docProps/core.xml）とコメントの作成者の表示名を集める（Microsoft アカウントの表示名は、レジストリにも環境変数にも無いため。
# 集めた名前は、ほかの場所（本文・コメント・変更履歴）の同じ名前の置き換えに使う）。中の ZIP は名前の拡張子でなく中身で見分ける（.bin の名前の埋め込みもある）
function collectAuthorNames([byte[]]$bytes, [int]$depth = 1) {
    $found = New-Object System.Collections.Generic.List[string]
    $archive = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, $bytes)), [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        foreach ($entry in $archive.Entries) {
            if ($entry.FullName.EndsWith("/")) { continue }
            $data = readEntry $entry
            if ($depth -lt $maxZipDepth -and (isZipBytes $data)) {
                try { foreach ($name in (collectAuthorNames $data ($depth + 1))) { $found.Add($name) } } catch { Write-Verbose "ZIP として開けない: $($entry.FullName)" }
                continue
            }
            if ($entry.FullName -notmatch $zipXmlPattern) { continue }
            $text = (New-Object System.Text.UTF8Encoding($false)).GetString($data)
            # アカウント ID（16 桁の 16 進）は名前として集めない（userId と同じく 0 で埋める側で消える）
            foreach ($match in [regex]::Matches($text, '<(dc:creator|cp:lastModifiedBy|meta:initial-creator)>([^<]*)</\1>')) {
                if ($match.Groups[2].Value -notmatch '^[0-9A-Fa-f]{16}$') { $found.Add([System.Net.WebUtility]::HtmlDecode($match.Groups[2].Value)) }
            }
            # xl/comments の作成者（スレッドのコメントの tc={…} は名前ではない）
            foreach ($match in [regex]::Matches($text, '<author>([^<]*)</author>')) { if ($match.Groups[1].Value -notmatch '^tc=') { $found.Add([System.Net.WebUtility]::HtmlDecode($match.Groups[1].Value)) } }
            foreach ($pattern in $authorNamePatterns) {
                foreach ($match in [regex]::Matches($text, $pattern)) { $found.Add([System.Net.WebUtility]::HtmlDecode($match.Groups[2].Value)) }
            }
        }
    } finally {
        $archive.Dispose()
    }
    return $found
}

# ZIP の中の ZIP（グラフに埋め込まれたブックなど）を開く段数の上限。壊れたデータで終わらなくならないよう置く
$maxZipDepth = 3

# ZIP のエントリ 1 つ分の中身を置き換えた結果を返す。変わらなければ $null。
# 中身が ZIP（埋め込みブックなど）なら、開いて中の XML も同じ決まりで書き換える（$depth は今の段数）
function scrubEntry([string]$entryName, [byte[]]$bytes, [string[]]$names, [int]$depth = 1) {
    if ($entryName -match $zipXmlPattern) {
        $utf8 = New-Object System.Text.UTF8Encoding($false)
        $hasBom = $bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF
        $offset = if ($hasBom) { 3 } else { 0 }
        $text = $utf8.GetString($bytes, $offset, $bytes.Length - $offset)
        $new = scrubXml $text $names
        if ($new -ceq $text) { return $null }
        $body = $utf8.GetBytes($new)
        if (!$hasBom) { return ,$body }
        return ,([byte[]](@(0xEF, 0xBB, 0xBF) + $body))
    }
    if ($depth -lt $maxZipDepth -and (isZipBytes $bytes)) {
        try {
            $inner = scrubZipBytes $bytes $names ($depth + 1)
            if ($null -eq $inner) { return $null }
            return ,$inner
        } catch {
            # 壊れた ZIP はバイト列として扱う
            Write-Verbose "ZIP として開けない: $entryName"
        }
    }
    $copy = [byte[]]$bytes.Clone()
    if ((scrubBytesInPlace $copy $names) -eq 0) { return $null }
    return ,$copy
}

function readEntry($entry) {
    $buffer = New-Object System.IO.MemoryStream
    $stream = $entry.Open()
    try { $stream.CopyTo($buffer) } finally { $stream.Dispose() }
    return ,$buffer.ToArray()
}

# 書き換えが要るエントリだけを選ぶ（読み取り。名前 → 新しい中身）
function collectZipChanges($archive, [string[]]$names, [int]$depth) {
    $changes = @{}
    # プリンターの設定は、シートが XML の形（.xlsx・.xlsm）のときだけ消す（中の ZIP を調べる間も、この ZIP の判定を保つ）
    $saved = @($script:removePrinterSettings, $script:keepBinDefault)
    $script:removePrinterSettings = $null -eq $archive.GetEntry("xl/workbook.bin")
    # printerSettings のほかに .bin の部品があれば、.bin の既定の種類（Default）は残す（その部品が頼っているかもしれないため）
    $script:keepBinDefault = @($archive.Entries | Where-Object { $_.FullName -match '(?i)\.bin$' -and $_.FullName -notmatch $printerSettingsPattern }).Count -gt 0
    try {
        foreach ($entry in $archive.Entries) {
            if ($entry.FullName.EndsWith("/")) { continue }
            if ($script:removePrinterSettings -and $entry.FullName -match $printerSettingsPattern) {
                $changes[$entry.FullName] = $deleteEntry
                continue
            }
            $new = scrubEntry $entry.FullName (readEntry $entry) $names $depth
            if ($null -ne $new) { $changes[$entry.FullName] = $new }
        }
    } finally {
        $script:removePrinterSettings, $script:keepBinDefault = $saved
    }
    return $changes
}

# 消すエントリの印（collectZipChanges が付け、writeZipChanges が消す）
$deleteEntry = "delete"

# 更新モードで、選んだエントリだけを書き換える（開かなかったエントリは元の圧縮データのまま書き戻される）
function writeZipChanges([System.IO.Stream]$stream, $changes) {
    $archive = New-Object System.IO.Compression.ZipArchive($stream, [System.IO.Compression.ZipArchiveMode]::Update, $true)
    try {
        foreach ($entry in @($archive.Entries)) {
            if (!$changes.ContainsKey($entry.FullName)) { continue }
            $content = $changes[$entry.FullName]
            if ($content -is [string]) {
                $entry.Delete()
                continue
            }
            $writer = $entry.Open()
            try {
                $writer.SetLength(0)
                $writer.Write($content, 0, $content.Length)
            } finally {
                $writer.Dispose()
            }
        }
    } finally {
        $archive.Dispose()
    }
}

# ZIP を書き換える。置き換えたエントリの数を返す
function scrubZip([string]$file, [string[]]$names) {
    $archive = [System.IO.Compression.ZipFile]::OpenRead($file)
    try {
        $changes = collectZipChanges $archive $names 1
    } finally {
        $archive.Dispose()
    }
    if ($changes.Count -eq 0) { return 0 }

    $stream = [System.IO.File]::Open($file, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
    try {
        writeZipChanges $stream $changes
    } finally {
        $stream.Dispose()
    }
    return $changes.Count
}

# バイト列の ZIP（ZIP の中の ZIP）を書き換えた新しいバイト列を返す。変わらなければ $null。
# 開けなければ例外（呼び出し元がバイト列として扱う）
function scrubZipBytes([byte[]]$bytes, [string[]]$names, [int]$depth = 2) {
    $source = New-Object System.IO.MemoryStream(, $bytes)
    $archive = New-Object System.IO.Compression.ZipArchive($source, [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        $changes = collectZipChanges $archive $names $depth
    } finally {
        $archive.Dispose()
        $source.Dispose()
    }
    if ($changes.Count -eq 0) { return $null }

    $target = New-Object System.IO.MemoryStream
    try {
        $target.Write($bytes, 0, $bytes.Length)
        writeZipChanges $target $changes
        return ,$target.ToArray()
    } finally {
        $target.Dispose()
    }
}

function isZipBytes([byte[]]$bytes) {
    return $bytes.Length -ge 4 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B -and $bytes[2] -eq 0x03 -and $bytes[3] -eq 0x04
}

function isZip([string]$file) {
    $stream = [System.IO.File]::OpenRead($file)
    try {
        $head = New-Object byte[] 4
        $read = $stream.Read($head, 0, 4)
        return $read -eq 4 -and $head[0] -eq 0x50 -and $head[1] -eq 0x4B -and $head[2] -eq 0x03 -and $head[3] -eq 0x04
    } finally {
        $stream.Dispose()
    }
}

# テキストは長さを変えて置き換える。ASCII 以外を含む名前は、元の文字コードのまま置き換えるためバイト長を保つ
function scrubText([byte[]]$data, [string[]]$names) {
    $asciiNames = @($names | Where-Object { $_ -notmatch '[^\x00-\x7F]' })
    $otherNames = @($names | Where-Object { $_ -match '[^\x00-\x7F]' })
    $count = 0
    if ($otherNames.Count -gt 0) { $count += scrubBytesInPlace $data $otherNames }
    if ($asciiNames.Count -eq 0) { return @{ Count = $count; Data = $data } }
    # ASCII の名前は Latin1 で読んで置き換えればどの文字コードでも壊れない（1 バイト＝1 文字で往復できる）
    $latin1 = [System.Text.Encoding]::GetEncoding(28591)
    $text = $latin1.GetString($data)
    foreach ($name in $asciiNames) {
        $count += [regex]::Matches($text, [regex]::Escape($name), "IgnoreCase").Count
        $text = [regex]::Replace($text, [regex]::Escape($name), $replacement, "IgnoreCase")
    }
    return @{ Count = $count; Data = $latin1.GetBytes($text) }
}

$names = getNames
if ($names.Count -eq 0) {
    Write-Host "置き換える名前が見つかりません（形で消せるものだけを消します）。" -ForegroundColor Yellow
} else {
    Write-Host "置き換える名前: $($names.Count) 件（画面には出しません）"
}

$changed = 0
foreach ($root in $Path) {
    if (!(Test-Path -LiteralPath $root)) { continue }
    foreach ($item in @(Get-ChildItem -LiteralPath $root -Recurse -File -Force)) {
        $file = $item.FullName
        # 読み取り専用のテストデータもあるため、一時的に外して書き戻す
        $readOnly = $item.IsReadOnly
        try {
            if ($item.Length -eq 0) { continue }
            if (isZip $file) {
                try {
                    if ($readOnly) { $item.IsReadOnly = $false }
                    $count = scrubZip $file $names
                } catch {
                    # 壊れた ZIP（異常系のテストデータ）はバイト列として扱う
                    $count = -1
                }
                if ($count -ge 0) {
                    if ($count -gt 0) { $changed++; Write-Host "  $file（$count か所）" }
                    continue
                }
            }
            $data = [System.IO.File]::ReadAllBytes($file)
            if ($textExtensions -contains $item.Extension.ToLowerInvariant()) {
                $result = scrubText $data $names
                $count = $result.Count
                $data = $result.Data
            } else {
                $count = scrubBytesInPlace $data $names
            }
            if ($count -gt 0) {
                if ($readOnly) { $item.IsReadOnly = $false }
                # WriteAllBytes は隠し属性のファイルに書けない（作り直そうとする）ため、開いて書き直す
                $stream = [System.IO.File]::Open($file, [System.IO.FileMode]::Open, [System.IO.FileAccess]::ReadWrite)
                try {
                    $stream.SetLength(0)
                    $stream.Write($data, 0, $data.Length)
                } finally {
                    $stream.Dispose()
                }
                $changed++
                Write-Host "  $file（$count か所）"
            }
        } finally {
            if ($readOnly) { $item.IsReadOnly = $true }
        }
    }
}
Write-Host "個人情報を取り除きました（$changed ファイル）。"
