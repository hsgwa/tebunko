# 公開してよい内容かを確かめる（AGENTS.md「個人情報を書かない」と、スクリプトの文字コードの決まり）。
#
#   .\tools\check_commit.ps1           追跡しているファイル全部と、HEAD までのコミットの作者を調べる（CI）
#   .\tools\check_commit.ps1 -Staged   ステージしたファイルと、これから作るコミットの作者を調べる（pre-commit フック）
#
# 調べること:
#   - 利用者名を含む絶対パス（C:\Users\<名前>。test などの例示用の名前は除く）
#   - メールアドレス（example.com などの例示用のドメインと、GitHub の noreply は除く）
#   - Office ファイルの作成者・最終更新者（test か空であること）と、コメント等に付く Microsoft アカウント ID
#     （Office ファイルは ZIP を展開して中の XML も調べる。旧形式・PDF はバイト列をそのまま調べる）
#   - Office ファイルの中の、作成者・利用者の名前と頭文字・会社と管理者・ユーザー設定のプロパティ・秘密度ラベルの組織の ID・
#     外部データの接続・保存先の絶対パス（absPath）・外部を指す関係・プリンター名（findInOfficeEntry）
#   - 暗号化されていて中を調べられないファイル（パスワード付きの Office・ODF・PDF、壊れて読めない複合ドキュメント。findEncryptionProblems）。
#     確かめたものだけを blob の SHA-1 で通す。ZIP の中に入ったものは、確かめようが無いため止める
#   - 手元で実行したときは、Windows のユーザー名そのもの
#   - .ps1・.xaml が BOM 付き UTF-8・CRLF であること
#   - scripts/ の .ps1・.xaml・.txt が CP932（Shift_JIS）で表せる文字だけであること（findCp932Problems。判定は tools/cp932.ps1）
#   - テキストのファイルに、タブ・CR・LF 以外の制御文字と LF の無い CR が無いこと（エスケープの化け。findControlCharProblems）
#   - ファイル名・フォルダ名が UTF-8 で 255 バイト以下であること（Linux で取り出せないと OpenSSF Scorecard などが動かない）
#   - コミットの作者・コミッターのメールアドレスが GitHub の noreply であること
#
# ファイルの中身は作業ツリーではなく git に記録される内容（インデックス。-Staged のときはステージした分だけ）を読む
# （改行だけは作業ツリーで調べる。findEncodingProblems）。
# 見つかったら一覧を出して終了コード 1 で終わる。
param (
    [switch]$Staged
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression

$rootDir = Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot "cp932.ps1")

# 例示用として書いてよい名前（C:\Users\<名前> と Office の作成者名）
$allowedNames = @("", "test", "a", "public", "default")
# 例示用として書いてよいメールアドレスのドメイン
$allowedMailDomain = '(?i)(^|\.)(example\.(com|org|net|jp|co\.jp)|users\.noreply\.github\.com)$'
# コミットの作者として認めるメールアドレス（GitHub 上でマージしたときのコミッターは noreply@github.com になる）
$allowedCommitMail = '(?i)(@users\.noreply\.github\.com|^noreply@github\.com)$'

$utf8 = New-Object System.Text.UTF8Encoding($false)

# git を実行し、標準出力をバイト列で返す（-z の出力や、バイナリの中身をそのまま受け取るため）
function invokeGit([string]$arguments, [byte[]]$stdin) {
    $info = New-Object System.Diagnostics.ProcessStartInfo "git", $arguments
    $info.WorkingDirectory = $rootDir
    $info.UseShellExecute = $false
    $info.RedirectStandardOutput = $true
    $info.RedirectStandardInput = $true
    $info.RedirectStandardError = $true
    $process = [System.Diagnostics.Process]::Start($info)
    $buffer = New-Object System.IO.MemoryStream
    # 標準出力を並行して読む（読まずに標準入力を書き続けると、パイプが詰まって止まる）
    $copy = $process.StandardOutput.BaseStream.CopyToAsync($buffer)
    $errors = $process.StandardError.ReadToEndAsync()
    if ($stdin) {
        $process.StandardInput.BaseStream.Write($stdin, 0, $stdin.Length)
    }
    $process.StandardInput.Close()
    $copy.Wait()
    $process.WaitForExit()
    if ($process.ExitCode -ne 0) {
        throw "git $arguments が失敗しました: $($errors.Result)"
    }
    return ,$buffer.ToArray()
}

function gitText([string]$arguments) {
    return $utf8.GetString((invokeGit $arguments $null))
}

# 調べるファイルの一覧（パスと blob の SHA）
function getTargets {
    $targets = New-Object System.Collections.Generic.List[object]
    if ($Staged) {
        # 追加・変更したファイルだけ。削除したファイルは調べない
        $fields = (gitText "-c core.quotepath=off diff --cached --raw -z --no-renames --no-abbrev --diff-filter=ACMRT").Split([char]0)
        for ($i = 0; $i + 1 -lt $fields.Length; $i += 2) {
            $meta = $fields[$i].Split(" ")
            # サブモジュール（160000）は中身を持たない
            if ($meta[1] -eq "160000") { continue }
            $targets.Add([pscustomobject]@{ Path = $fields[$i + 1]; Sha = $meta[3] })
        }
    } else {
        foreach ($record in (gitText "-c core.quotepath=off ls-files -s -z").Split([char]0)) {
            if (!$record) { continue }
            $meta, $path = $record.Split("`t", 2)
            $parts = $meta.Split(" ")
            if ($parts[0] -eq "160000") { continue }
            $targets.Add([pscustomobject]@{ Path = $path; Sha = $parts[1] })
        }
    }
    return $targets
}

# blob の中身をまとめて読む（git cat-file --batch。1 回の起動で済ませる）
function readBlobs($targets) {
    $contents = @{}
    if ($targets.Count -eq 0) { return $contents }
    # 先頭に空行を 1 つ送る。.NET Framework は標準入力の先頭に BOM を書いてしまうため、その行は missing として読み捨てる
    $request = $utf8.GetBytes("`n" + (($targets | ForEach-Object { $_.Sha }) -join "`n") + "`n")
    $bytes = invokeGit "cat-file --batch" $request
    $position = 0
    while ($position -lt $bytes.Length) {
        $lineEnd = [Array]::IndexOf($bytes, [byte]10, $position)
        $header = [System.Text.Encoding]::ASCII.GetString($bytes, $position, $lineEnd - $position).Split(" ")
        if ($header[-1] -eq "missing") {
            $position = $lineEnd + 1
            continue
        }
        $size = [int]$header[2]
        $content = New-Object byte[] $size
        [Array]::Copy($bytes, $lineEnd + 1, $content, 0, $size)
        $contents[$header[0]] = $content
        $position = $lineEnd + 1 + $size + 1
    }
    return $contents
}

function isAllowedName([string]$name) {
    $name = $name.Trim()
    # %USERNAME% や <利用者名> のような置き換え用の表記
    if ($name -match '^[%<$]') { return $true }
    # test に置き換えた名前（バイナリ内では元の長さに揃えて test_ のようにしてある）と、0 で埋めたアカウント ID
    if ($name -match '^(?i)test[_0-9]*$' -or $name -match '^0+$') { return $true }
    return $allowedNames -contains $name.ToLowerInvariant()
}

# 文字列から公開してはいけないものを探す。見つけたものの説明を返す
function findInText([string]$text) {
    $found = New-Object System.Collections.Generic.List[string]

    foreach ($match in [regex]::Matches($text, '(?i)\b[A-Z]:[\\/]{1,2}Users[\\/]{1,2}([^\\/"''<>|\s:*?]+)')) {
        if (!(isAllowedName $match.Groups[1].Value)) {
            $found.Add("利用者名を含むパス: $($match.Value)")
        }
    }
    foreach ($match in [regex]::Matches($text, '[A-Za-z0-9._%+-]+@([A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,})')) {
        if ($match.Groups[1].Value -notmatch $allowedMailDomain -and $match.Value -notmatch $allowedCommitMail) {
            $found.Add("メールアドレス: $($match.Value)")
        }
    }
    # Office の作成者・最終更新者（OOXML の docProps/core.xml、ODF の meta.xml、PDF の /Author）
    $authorPattern = '<(dc:creator|cp:lastModifiedBy|meta:initial-creator)>([^<]*)</\1>|/Author\s*\(([^)]*)\)'
    foreach ($match in [regex]::Matches($text, $authorPattern)) {
        $name = if ($match.Groups[1].Success) { $match.Groups[2].Value } else { $match.Groups[3].Value }
        if (!(isAllowedName $name)) {
            $found.Add("作成者名: $($match.Value)")
        }
    }
    # コメント・変更履歴の作成者に付く Microsoft アカウント ID（word/people.xml・ppt/authors.xml など）
    foreach ($match in [regex]::Matches($text, '(?i)\b(w15:)?userId="([^"<>()\[\]]*)"')) {
        if (!(isAllowedName $match.Groups[2].Value)) {
            $found.Add("アカウント ID: $($match.Value)")
        }
    }
    # 手元で実行したときは、Windows のユーザー名そのものも探す（CI のランナーのユーザー名は意味が無い）
    if ($env:GITHUB_ACTIONS -ne "true" -and $env:USERNAME.Length -ge 3 -and !(isAllowedName $env:USERNAME)) {
        if ($text.IndexOf($env:USERNAME, [StringComparison]::OrdinalIgnoreCase) -ge 0) {
            $found.Add("Windows のユーザー名: $env:USERNAME")
        }
    }
    return $found
}

# バイト列を調べる。UTF-8 として読み、NUL を含む（バイナリ・UTF-16 の）ものは UTF-16LE としても読む
function findInBytes([byte[]]$bytes) {
    $found = @(findInText $utf8.GetString($bytes))
    if ([Array]::IndexOf($bytes, [byte]0) -ge 0) {
        $found += @(findInText ([System.Text.Encoding]::Unicode.GetString($bytes)))
    }
    return $found
}

# プリンターの設定（xl/printerSettings/*.bin の DEVMODE）に入っていてよいプリンター名（どの PC にもある名前）
$allowedPrinters = @("Microsoft Print to PDF", "Microsoft XPS Document Writer", "OneNote", "OneNote for Windows 10", "Fax")

# 属性の値を取る正規表現（"…" と '…' のどちらの囲みも、= の前後の空白も受ける）。値は名前付きのグループ v
function attributePattern([string]$element, [string]$attribute) {
    return "<$element\b(?:[^>`"']|`"[^`"]*`"|'[^']*')*?\b$attribute\s*=\s*(?<q>[`"'])(?<v>.*?)\k<q>"
}

# 要素の開始タグ 1 つ分（属性の値の中の > で切らない）
function elementPattern([string]$element) {
    return "<$element\b(?:[^>`"']|`"[^`"]*`"|'[^']*')*>"
}

# XML の部品を文字列にする（UTF-16 の BOM があれば UTF-16 で、無ければ UTF-8 で読む）
function decodeXmlPart([byte[]]$bytes) {
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFF -and $bytes[1] -eq 0xFE) { return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2) }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0xFE -and $bytes[1] -eq 0xFF) { return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes, 2, $bytes.Length - 2) }
    # BOM が無い UTF-16（先頭が < と NUL）
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0x3C -and $bytes[1] -eq 0) { return [System.Text.Encoding]::Unicode.GetString($bytes) }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 0 -and $bytes[1] -eq 0x3C) { return [System.Text.Encoding]::BigEndianUnicode.GetString($bytes) }
    return $utf8.GetString($bytes)
}

# 外部を指す関係の先として認めるスキーム（ほかのスキームは、何を指すか分からないため止める）
$allowedExternalSchemes = @("http", "https", "mailto", "file")

# Office ファイルの中の部品だけを調べる（ZIP の中のエントリの名前で決まるもの。ソースの文字列には当てない）。
# 名前は test（isAllowedName）、頭文字は t か空、ほかは空でなければ止める:
#   - コメント・変更履歴・共同編集の作成者（xl/persons の displayName、w15:author・w:author、ppt の authors.xml・
#     commentAuthors.xml の name、ppt/changesInfos の chgData の name、xl/comments の <author>、xl/revisions の userName・
#     userInfo の name）、ピボットの refreshedBy、ブックの保護の fileSharing の userName、編集の許可の w:ed … 名前
#   - docProps/app.xml の Company・Manager・HyperlinkBase、秘密度ラベルの siteId（組織の ID）… 空。ODF の meta:printed-by … 名前
#   - xl/connections.xml の接続、docProps/custom.xml のプロパティ … 1 つでもあれば止める
#   - 保存先の絶対パス（x15ac:absPath）… 無いか C:\Users\test\ で始まること
#   - 外部を指す関係（TargetMode="External"）… 例示用のドメインの URL、相対パス、C:\Users\test と /Users/test の下だけ
#   - プリンターの設定（printerSettings の関係が指す部品か、名前が printerSettings*.bin のもの）… プリンター名が $allowedPrinters のどれか
function findInOfficeEntry([string]$entryName, [byte[]]$bytes, $printerParts = @()) {
    $found = New-Object System.Collections.Generic.List[string]
    if ($entryName -match '(?i)(^|/)printerSettings[^/]*\.bin$' -or $printerParts -contains $entryName) {
        $device = [System.Text.Encoding]::Unicode.GetString($bytes, 0, [Math]::Min(64, $bytes.Length)).Split([char]0)[0]
        if ($allowedPrinters -notcontains $device) {
            $found.Add("プリンター名（printerSettings）: $device（tests/testdata/scrub_personal.ps1 で取り除く。.xlsb は取り除けないため、Excel でページ設定のプリンターを Microsoft Print to PDF にして保存し直す）")
        }
        return $found
    }
    if ($entryName -notmatch '(?i)\.(xml|rels|vml)$') { return $found }
    $text = decodeXmlPart $bytes
    $decode = { param ([string]$value) [System.Net.WebUtility]::HtmlDecode($value) }
    # 名前が入る属性（要素の名前は接頭辞を問わない）
    $nameAttributes = @(
        @("[\w:]*person", "(?:\w+:)?displayName"),
        @("[\w:]+", "(?:w15|w):author"),
        @("[\w:]*(?:author|cmAuthor)", "name"),
        @("[\w:]*chgData", "name"),
        @("[\w:]*header", "userName"),
        @("[\w:]*userInfo", "name"),
        @("[\w:]*pivotCacheDefinition", "refreshedBy"),
        @("[\w:]*fileSharing", "userName"),
        @("[\w:]+", "w:ed")
    )
    foreach ($pair in $nameAttributes) {
        foreach ($match in [regex]::Matches($text, (attributePattern $pair[0] $pair[1]))) {
            $value = & $decode $match.Groups["v"].Value
            if (!(isAllowedName $value)) { $found.Add("作成者・利用者の名前: $($match.Value)") }
        }
    }
    # xl/comments の作成者（スレッドのコメントは tc={…} の形）
    if ($entryName -match '(?i)(^|/)comments\d*\.xml$') {
        foreach ($match in [regex]::Matches($text, '<(?:\w+:)?author>([^<]*)</(?:\w+:)?author>')) {
            $value = & $decode $match.Groups[1].Value
            if (!(isAllowedName $value) -and $value -notmatch '^tc=\{[0-9A-Fa-f-]+\}$') { $found.Add("コメントの作成者: $($match.Value)") }
        }
    }
    # 作成者の頭文字（scrub_personal.ps1 は t にする）
    foreach ($element in @("[\w:]*(?:author|cmAuthor)", "[\w:]+")) {
        $attribute = if ($element -eq "[\w:]+") { "w:initials" } else { "initials" }
        foreach ($match in [regex]::Matches($text, (attributePattern $element $attribute))) {
            $value = $match.Groups["v"].Value
            if ($value -notin @("", "t") -and !(isAllowedName $value)) { $found.Add("作成者の頭文字: $($match.Value)") }
        }
    }
    # 空でなければ止めるもの
    if ($entryName -match '(?i)^docProps/app\.xml$') {
        foreach ($match in [regex]::Matches($text, '<((?:\w+:)?(?:Company|Manager|HyperlinkBase))>([^<]+)</\1>')) { $found.Add("会社・管理者・ハイパーリンクの基点: $($match.Value)") }
    }
    if ($entryName -match '(?i)^docProps/custom\.xml$') {
        # 名前（name 属性）にも値にも中身が入りうるため、プロパティが 1 つでもあれば止める
        foreach ($match in [regex]::Matches($text, (elementPattern "(?:\w+:)?property"))) { $found.Add("ユーザー設定のプロパティ: $($match.Value)") }
    }
    foreach ($match in [regex]::Matches($text, (attributePattern "[\w:]*label" "siteId"))) {
        if ($match.Groups["v"].Value -notmatch '^\{?0{8}-0{4}-0{4}-0{4}-0{12}\}?$' -and $match.Groups["v"].Value -ne "") { $found.Add("秘密度ラベルの組織の ID（siteId）: $($match.Value)") }
    }
    # 外部データの接続は、サーバー名・利用者・ファイルの場所のどれが入るか決めきれず、壊さずに消せないため、1 つでもあれば止める
    if ($entryName -match '(?i)(^|/)connections\.xml$') {
        foreach ($match in [regex]::Matches($text, (elementPattern "(?:\w+:)?connection"))) { $found.Add("外部データの接続: $($match.Value)") }
    }
    # ODF の最後に印刷した人
    foreach ($match in [regex]::Matches($text, '<meta:printed-by>([^<]*)</meta:printed-by>')) {
        if (!(isAllowedName (& $decode $match.Groups[1].Value))) { $found.Add("最後に印刷した人: $($match.Value)") }
    }
    foreach ($match in [regex]::Matches($text, (attributePattern "x15ac:absPath" "url"))) {
        if (!$match.Groups["v"].Value.StartsWith("C:\Users\test\", [StringComparison]::OrdinalIgnoreCase)) {
            $found.Add("保存先の絶対パス: $($match.Value)")
        }
    }
    if ($entryName -match '(?i)\.rels$') {
        foreach ($match in [regex]::Matches($text, (elementPattern "(?:\w+:)?Relationship"))) {
            if ($match.Value -notmatch "\bTargetMode\s*=\s*([`"'])External\1") { continue }
            $target = & $decode ([regex]::Match($match.Value, "\bTarget\s*=\s*(?<q>[`"'])(?<v>.*?)\k<q>").Groups["v"].Value)
            if (!(isAllowedExternalTarget $target)) {
                $found.Add("外部を指す関係: $target")
            }
        }
    }
    return $found
}

# ZIP の中の .rels から、プリンターの設定の関係が指す部品の名前を集める（部品の名前を問わずに調べるため）
function getPrinterSettingsParts($archive) {
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($entry in $archive.Entries) {
        if ($entry.FullName -notmatch '(?i)(^|/)_rels/([^/]*)\.rels$') { continue }
        $reader = New-Object System.IO.StreamReader($entry.Open(), $utf8)
        try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
        $sourceDir = ($entry.FullName -replace '(?i)_rels/[^/]*$', '')
        foreach ($match in [regex]::Matches($text, (elementPattern "(?:\w+:)?Relationship"))) {
            if ($match.Value -notmatch 'relationships/printerSettings') { continue }
            $target = [regex]::Match($match.Value, "\bTarget\s*=\s*(?<q>[`"'])(?<v>.*?)\k<q>").Groups["v"].Value
            $path = if ($target.StartsWith("/")) { $target.TrimStart("/") } else { $sourceDir + $target }
            # ../ をたどる
            $segments = New-Object System.Collections.Generic.List[string]
            foreach ($segment in $path.Split("/")) {
                if ($segment -eq "..") { if ($segments.Count -gt 0) { $segments.RemoveAt($segments.Count - 1) } } elseif ($segment -ne "." -and $segment -ne "") { $segments.Add($segment) }
            }
            $parts.Add(($segments -join "/"))
        }
    }
    return , $parts.ToArray()
}

# 外部を指す関係の先として認めるもの: 例示用のドメインの URL・メール、相対パス、test の利用者フォルダの下。
# スキームは $allowedExternalSchemes だけ（ドライブ名の C: はスキームとみなさない）
function isAllowedExternalTarget([string]$target) {
    if ($target -match '^([A-Za-z][A-Za-z0-9+.-]+):' -and $allowedExternalSchemes -notcontains $Matches[1].ToLowerInvariant()) { return $false }
    if ($target -match '^(?i)(https?)://([^/:?#]+)') { return $Matches[2] -match $allowedMailDomain }
    if ($target -match '^(?i)mailto:') { return $target -match '^(?i)mailto:[^@?]*@([^?]+)' -and $Matches[1] -match $allowedMailDomain }
    $path = $target -replace '^(?i)file:/*', '' -replace '\\', '/'
    if ($path -match '^(?i)([A-Z]:/|/)?Users/test/') { return $true }
    # \\サーバー\共有・ドライブ・/ で始まる絶対パスは、組織や人の情報を含みうる
    if ($target -match '^(?i)(file:|\\\\|//|[A-Z]:|/)') { return $false }
    # 相対パスは、利用者のフォルダを指していなければよい（..\..\Users\<名前> のようなもの）
    return $path -notmatch '(?i)(^|/)Users/(?!test/)'
}

# ---- 暗号化されたファイル（中を調べられない）
# パスワード付きの Office ファイルは、作成者名などが暗号化の中にあり、上の検査では見えない。そのため止める。
# 中身を確かめた（パスワードを外して開き、作成者名などが無いと見た）ものだけを、blob の SHA-1 で通す。
$verifiedEncryptedBlobs = @{
    # "<blob の SHA-1>" = "<パス>: 何を確かめたか"
    "3aff3a95333ee63d29622c88a9010fa5b201cdb7" = "tests/testdata/office/Excel/異常系/読み取りパスワード付き.xlsx: 復号し、作成者・最終更新者・会社・管理者が空、コメント・変更履歴の作成者と本文に test 以外の名前・利用者フォルダが無いことを確かめた"
    "441e078c17a0a7ab7fc8a2dbd69341ad786e82d3" = "tests/testdata/office/PowerPoint/異常系/読み取りパスワード付き.pptx: 復号し、作成者・最終更新者・会社・管理者が空、コメント・変更履歴の作成者と本文に test 以外の名前・利用者フォルダが無いことを確かめた"
    "0d12e38af5a96143e94643e9efa94e862af4b7b8" = "tests/testdata/office/PowerPoint/異常系/読み取りパスワード付き旧形式.ppt: 復号し、作成者・最終更新者・会社・管理者が空、コメント・変更履歴の作成者と本文に test 以外の名前・利用者フォルダが無いことを確かめた"
    "092a29f6baaa80783e4f6e62ec2e7e34378d5f88" = "tests/testdata/office/Word/異常系/読み取りパスワード付き.docx: 復号し、作成者・最終更新者・会社・管理者が空、コメント・変更履歴の作成者と本文に test 以外の名前・利用者フォルダが無いことを確かめた"
    "9a59bc3cbb0ef9686976d166c7dd5fb9ba9f117c" = "tests/testdata/office/Word/異常系/読み取りパスワード付き旧形式.doc: 復号し、作成者・最終更新者・会社・管理者が空、コメント・変更履歴の作成者と本文に test 以外の名前・利用者フォルダが無いことを確かめた"
}

# 複合ドキュメント（CFB。[MS-CFB]）を読み、エントリ名の一覧とストリームを読むための表を返す（readCompoundStream に渡す）。
# CFB でない・壊れていれば $null。壊れたファイルで止まらないよう、鎖をたどる数に上限を置く
${cfbChainLimit} = 100000

function readCfbSector($compound, [uint32]$id) {
    $size = $compound.SectorSize
    $offset = [int64]$size * ([int64]$id + 1)
    if ($offset + $size -gt $compound.Bytes.Length) { return $null }
    $sector = New-Object byte[] $size
    [Array]::Copy($compound.Bytes, $offset, $sector, 0, $size)
    return , $sector
}

# 鎖をたどって、つないだバイト列（最大 $maxBytes）を返す。$mini なら $table はミニ FAT で、ミニストリームから読む
function readCfbChain($compound, [uint32]$start, $table, [int]$maxBytes, [bool]$mini) {
    $buffer = New-Object System.IO.MemoryStream
    $unit = if ($mini) { $compound.MiniSize } else { $compound.SectorSize }
    $id = $start
    $count = 0
    while ($id -lt 0xFFFFFFFAL -and $count++ -lt ${cfbChainLimit} -and $buffer.Length -lt $maxBytes) {
        if ($mini) {
            $offset = [int64]$id * $unit
            if ($offset + $unit -gt $compound.MiniStream.Length) { break }
            $buffer.Write($compound.MiniStream, [int]$offset, $unit)
        } else {
            $sector = readCfbSector $compound $id
            if ($null -eq $sector) { break }
            $buffer.Write($sector, 0, $unit)
        }
        if ($id -ge $table.Count) { break }
        $id = $table[[int]$id]
    }
    return , $buffer.ToArray()
}

function readCompound([byte[]]$bytes) {
    $signature = [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1)
    if ($bytes.Length -lt 512) { return $null }
    for ($i = 0; $i -lt 8; $i++) { if ($bytes[$i] -ne $signature[$i]) { return $null } }
    $shift = [BitConverter]::ToUInt16($bytes, 30)
    if ($shift -ne 9 -and $shift -ne 12) { return $null }
    $compound = @{ Bytes = $bytes; SectorSize = (1 -shl $shift); MiniSize = (1 -shl [BitConverter]::ToUInt16($bytes, 32)); Cutoff = [BitConverter]::ToUInt32($bytes, 56) }
    $size = $compound.SectorSize
    # FAT のセクター（ヘッダーの 109 個と DIFAT の鎖）
    $fatIds = New-Object 'System.Collections.Generic.List[uint32]'
    for ($i = 0; $i -lt 109; $i++) {
        $value = [BitConverter]::ToUInt32($bytes, 76 + $i * 4)
        if ($value -lt 0xFFFFFFFAL) { $fatIds.Add($value) }
    }
    $difat = [BitConverter]::ToUInt32($bytes, 68)
    $steps = 0
    while ($difat -lt 0xFFFFFFFAL -and $steps++ -lt ${cfbChainLimit}) {
        $sector = readCfbSector $compound $difat
        if ($null -eq $sector) { break }
        for ($i = 0; $i -lt ($size / 4) - 1; $i++) {
            $value = [BitConverter]::ToUInt32($sector, $i * 4)
            if ($value -lt 0xFFFFFFFAL) { $fatIds.Add($value) }
        }
        $difat = [BitConverter]::ToUInt32($sector, $size - 4)
    }
    $fat = New-Object 'System.Collections.Generic.List[uint32]'
    foreach ($id in $fatIds) {
        $sector = readCfbSector $compound $id
        if ($null -eq $sector) { break }
        for ($i = 0; $i -lt $size / 4; $i++) { $fat.Add([BitConverter]::ToUInt32($sector, $i * 4)) }
    }
    $compound.Fat = $fat
    $directory = readCfbChain $compound ([BitConverter]::ToUInt32($bytes, 48)) $fat ([int]::MaxValue) $false
    $entries = @{}
    $names = New-Object System.Collections.Generic.List[string]
    $root = $null
    for ($offset = 0; $offset + 128 -le $directory.Length; $offset += 128) {
        $nameLength = [BitConverter]::ToUInt16($directory, $offset + 64)
        if ($nameLength -lt 2 -or $nameLength -gt 64) { continue }
        $name = [System.Text.Encoding]::Unicode.GetString($directory, $offset, $nameLength - 2)
        $entry = @{ Type = $directory[$offset + 66]; Start = [BitConverter]::ToUInt32($directory, $offset + 116); Size = [BitConverter]::ToUInt32($directory, $offset + 120) }
        if ($offset -eq 0) { $root = $entry; continue }
        $names.Add($name)
        if (!$entries.ContainsKey($name)) { $entries[$name] = $entry }
    }
    if ($null -eq $root) { return $null }
    $compound.Root = $root
    $compound.Entries = $entries
    $compound.Names = $names
    return $compound
}

# ストリームの先頭（最大 $maxBytes）を返す。無ければ $null
function readCompoundStream($compound, [string]$name, [int]$maxBytes) {
    $entry = $compound.Entries[$name]
    if ($null -eq $entry -or $entry.Type -ne 2) { return $null }
    $want = [int][Math]::Min([int64]$maxBytes, [int64]$entry.Size)
    if ($entry.Size -lt $compound.Cutoff) {
        if (!$compound.ContainsKey("MiniStream")) {
            $compound.MiniStream = readCfbChain $compound $compound.Root.Start $compound.Fat ([int]::MaxValue) $false
            $miniFatBytes = readCfbChain $compound ([BitConverter]::ToUInt32($compound.Bytes, 60)) $compound.Fat ([int]::MaxValue) $false
            $miniFat = New-Object 'System.Collections.Generic.List[uint32]'
            for ($i = 0; $i + 4 -le $miniFatBytes.Length; $i += 4) { $miniFat.Add([BitConverter]::ToUInt32($miniFatBytes, $i)) }
            $compound.MiniFat = $miniFat
        }
        $data = readCfbChain $compound $entry.Start $compound.MiniFat $want $true
    } else {
        $data = readCfbChain $compound $entry.Start $compound.Fat $want $false
    }
    if ($data.Length -le $want) { return , $data }
    $head = New-Object byte[] $want
    [Array]::Copy($data, $head, $want)
    return , $head
}

# 暗号化された Office ファイルなら、その種類を返す（違えば $null）。
#   新形式のパスワード付き … CFB の EncryptedPackage・EncryptionInfo
#   旧形式 … .doc は WordDocument の FIB の fEncrypted、.xls は Workbook の FILEPASS（0x002F）レコード、
#            .ppt は Current User の headerToken（0xF3D1C4DF）、プロパティを暗号化したものは EncryptedSummary
function getEncryptionKind([byte[]]$bytes) {
    # ODF の暗号化（META-INF/manifest.xml の encryption-data）
    if (isZip $bytes) {
        try {
            $archive = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, $bytes)), [System.IO.Compression.ZipArchiveMode]::Read)
            try {
                $manifest = $archive.GetEntry("META-INF/manifest.xml")
                if ($null -ne $manifest) {
                    $reader = New-Object System.IO.StreamReader($manifest.Open(), $utf8)
                    try { $text = $reader.ReadToEnd() } finally { $reader.Dispose() }
                    if ($text -match '<manifest:encryption-data\b') { return "暗号化された ODF（encryption-data）" }
                }
            } finally {
                $archive.Dispose()
            }
        } catch {
            return $null
        }
        return $null
    }
    $signature = [byte[]](0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1)
    $isCompound = $bytes.Length -ge 8
    for ($i = 0; $isCompound -and $i -lt 8; $i++) { if ($bytes[$i] -ne $signature[$i]) { $isCompound = $false } }
    if (!$isCompound) {
        # PDF の暗号化（トレーラーの /Encrypt）。ZIP でも複合ドキュメントでもないときだけ見る。
        # 先頭の 1024 バイトの中で、先頭から空白・NUL・BOM だけを挟んだ %PDF- か、CR か LF の直後の %PDF-<版> があれば PDF とみなす
        # （前にほかのデータが付いたものもある）。改行の無いごみの直後の %PDF- は、テキストの中の文字と見分けられないため見ない
        if ($bytes.Length -lt 5) { return $null }
        $head = [System.Text.Encoding]::GetEncoding(28591).GetString($bytes, 0, [Math]::Min(1024, $bytes.Length))
        if (![regex]::IsMatch($head, '\A[\s\x00\xEF\xBB\xBF]*%PDF-|(?<=[\r\n])%PDF-\d\.\d')) { return $null }
        if ([regex]::IsMatch([System.Text.Encoding]::GetEncoding(28591).GetString($bytes), '/Encrypt(?![A-Za-z])')) { return "暗号化された PDF（/Encrypt）" }
        return $null
    }
    # ここからは複合ドキュメント。壊れていて読めないものは、暗号化かどうかを確かめられないため止める
    try {
        $compound = readCompound $bytes
    } catch {
        $compound = $null
    }
    if ($null -eq $compound -or $compound.Names.Count -eq 0) { return "壊れていて読めない複合ドキュメント" }
    $names = $compound.Names
    if ($names -contains "EncryptedPackage" -or $names -contains "EncryptionInfo") { return "パスワード付きの新形式（EncryptedPackage）" }
    if ($names -contains "EncryptedSummary") { return "プロパティを暗号化した旧形式（EncryptedSummary）" }
    $word = readCompoundStream $compound "WordDocument" 16
    if ($null -ne $word -and $word.Length -ge 12 -and [BitConverter]::ToUInt16($word, 0) -eq 0xA5EC -and ([BitConverter]::ToUInt16($word, 10) -band 0x0100)) {
        return "パスワード付きの旧形式の Word（fEncrypted）"
    }
    foreach ($streamName in @("Workbook", "Book")) {
        $book = readCompoundStream $compound $streamName 4096
        if ($null -eq $book) { continue }
        $position = 0
        for ($k = 0; $k -lt 64 -and $position + 4 -le $book.Length; $k++) {
            $type = [BitConverter]::ToUInt16($book, $position)
            if ($type -eq 0x002F) { return "パスワード付きの旧形式の Excel（FILEPASS）" }
            $position += 4 + [BitConverter]::ToUInt16($book, $position + 2)
        }
    }
    $user = readCompoundStream $compound "Current User" 16
    if ($null -ne $user -and $user.Length -ge 16 -and [BitConverter]::ToUInt32($user, 12) -eq 0xF3D1C4DFL) {
        return "パスワード付きの旧形式の PowerPoint（Current User）"
    }
    return $null
}

# 暗号化されたファイルを止めるかを決め、止めるなら説明を返す
function findEncryptionProblems([string]$sha, [byte[]]$bytes) {
    $kind = getEncryptionKind $bytes
    if ($null -eq $kind) { return @() }
    if ($verifiedEncryptedBlobs.ContainsKey($sha)) { return @() }
    return @("${kind}は中を調べられない（パスワードを外して保存し直して中を調べさせるか、中身を確かめて tools/check_commit.ps1 の `$verifiedEncryptedBlobs に blob の SHA-1 を足す）")
}

function isZip([byte[]]$bytes) {
    return $bytes.Length -ge 4 -and $bytes[0] -eq 0x50 -and $bytes[1] -eq 0x4B -and $bytes[2] -eq 0x03 -and $bytes[3] -eq 0x04
}

# ZIP（Office の新形式・ODF）は展開して、中のファイルを 1 つずつ調べる。
# 中のファイルが ZIP（グラフに埋め込まれたブックなど）なら、さらに開く（3 段まで。$depth は今の段数）
function findInZip([byte[]]$bytes, [int]$depth = 1) {
    $found = New-Object System.Collections.Generic.List[string]
    $archive = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, $bytes)), [System.IO.Compression.ZipArchiveMode]::Read)
    try {
        $printerParts = getPrinterSettingsParts $archive
        foreach ($entry in $archive.Entries) {
            $buffer = New-Object System.IO.MemoryStream
            $stream = $entry.Open()
            try { $stream.CopyTo($buffer) } finally { $stream.Dispose() }
            $data = $buffer.ToArray()
            $items = $null
            if ($depth -ge 3 -and (isZip $data)) {
                # これより深い ZIP は開かない。中を調べられないため止める
                $items = @("ZIP の入れ子が深すぎて中を調べられない（3 段まで）")
            } elseif ($depth -lt 3 -and (isZip $data)) {
                try {
                    $items = @(findInZip $data ($depth + 1))
                } catch {
                    # 開けない ZIP は、下のとおりバイト列として調べる
                    $items = $null
                }
            }
            if ($null -eq $items) { $items = @(findInBytes $data) + @(findInOfficeEntry $entry.FullName $data $printerParts) }
            # 中に入った暗号化されたファイル（埋め込みのパスワード付きの文書など）は、blob で確かめられないため止める
            $kind = getEncryptionKind $data
            if ($null -ne $kind) { $items += "${kind}は中を調べられない（埋め込む前にパスワードを外す）" }
            foreach ($item in $items) {
                $found.Add("$($entry.FullName) の $item")
            }
        }
    } finally {
        $archive.Dispose()
    }
    return $found
}

# .ps1・.xaml と、C# の部品のソース（scripts/native/*.cs）は BOM 付き UTF-8・CRLF（PowerShell 5.1 は BOM が無いと CP932 で読むため。
# C# のソースは日本語のコメント・文言を含み、csc.exe と版の印のハッシュがバイト列で読むため）。
# git は改行を LF にして記録する（core.autocrlf）ため、BOM は記録された内容で、改行は作業ツリーのファイルで調べる
function findEncodingProblems([string]$path, [byte[]]$bytes) {
    if ($path -notmatch '(?i)\.(ps1|xaml)$' -and $path -notmatch '(?i)^scripts/native/[^/]+\.cs$') { return @() }
    $problems = @()
    if (!($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF)) {
        $problems += "BOM 付き UTF-8 ではない"
    }
    $workingFile = Join-Path $rootDir $path
    if ((Test-Path -LiteralPath $workingFile) -and
        [regex]::IsMatch([System.IO.File]::ReadAllText($workingFile), "(?<!`r)`n")) {
        $problems += "改行が CRLF ではない"
    }
    return $problems
}

# scripts/ の .ps1・.xaml・.txt は CP932（Shift_JIS）で表せる文字だけ。単一 .ps1 を Shift_JIS で保存し直しても、
# 字が落ちたり別の字に化けたりしないため（docs/design/gui/common.md）。best-fit を使わないので「〜」（U+301C）も止まる。
# 同じ判定を tests/meta/encoding.Tests.ps1 も使うが、そちらは変えたファイルに応じて選ぶテストに入らないことがあるため、
# 変えたファイルを必ず調べるここでも止める
function findCp932Problems([string]$path, [byte[]]$bytes) {
    if ($path -notmatch '(?i)^scripts/.+\.(ps1|xaml|txt)$') { return @() }
    $offset = if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) { 3 } else { 0 }
    $lines = $utf8.GetString($bytes, $offset, $bytes.Length - $offset) -split "`r?`n"
    # findNonCp932Chars は配列を 1 つの値として返す（@() で包むと、配列を 1 つ持つ配列になる）
    [string[]]$found = findNonCp932Chars $lines
    if ($found.Count -eq 0) { return @() }
    # 一覧の 1 つは "<行番号>: <文字> (U+XXXX)"
    $first = if ($found[0] -match '^(\d+): (.+) \((U\+[0-9A-F]+)\)$') { "$($Matches[1]) 行目の $($Matches[2])（$($Matches[3])）" } else { $found[0] }
    # U+FFFD は、UTF-8 として読めないバイトを読んだときに入る字（ファイルが UTF-8 でない）
    if ($found[0] -match '\(U\+FFFD\)$') {
        $first = "$($found[0].Split(':')[0]) 行目に UTF-8 として読めないバイトがある（U+FFFD）。BOM 付き UTF-8 で保存し直す"
    }
    return @("CP932（Shift_JIS）で表せない文字が $($found.Count) 個ある（最初は $first。CP932 にある字に書き換える。例: U+301C の波ダッシュは U+FF5E の全角チルダ）")
}

# テキストのファイル（下のバイナリの拡張子と ZIP 以外の全部）は、タブ・CR・LF 以外の制御文字（0x00-0x1F・0x7F）と、
# 後ろに LF の無い CR を含まない。文字列のエスケープを解釈する書き方でファイルを書くと、パスの \a \b \f \v \0 \e \r が
# 制御文字に化けて入るため止める。UTF-16 のファイルも（NUL を含むため）ここで止まる。
# 見つけられない化け: \t \n がタブ・LF になったもの、\U による大文字化、囲み（`）の消失。
# tests/testdata/ のテストの材料（取り込み結果の見本の区切り 0x1E・ISO-2022-JP・NUL を含む異常系など）はわざと入れているので、
# その中では .ps1・.md だけを調べる
$binaryFilePattern = '(?i)\.(png|jpe?g|gif|bmp|ico|webp|pdf|zip|7z|gz|exe|dll|xlsx|xlsm|xlsb|xltx|xls|docx|docm|doc|pptx|pptm|ppsx|potx|ppt|pps|odt|ods|odp|rtf|ttf|otf|woff2?)$'
function findControlCharProblems([string]$path, [byte[]]$bytes) {
    if ($path -match $binaryFilePattern -or (isZip $bytes)) { return @() }
    if ($path -match '^tests/testdata/' -and $path -notmatch '(?i)\.(ps1|md)$') { return @() }
    # UTF-8 の複数バイトの文字は 0x80 以上のバイトだけでできているため、1 バイトずつの文字として探してよい
    $text = [System.Text.Encoding]::GetEncoding(28591).GetString($bytes)
    $found = [regex]::Matches($text, '[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]|\r(?!\n)')
    if ($found.Count -eq 0) { return @() }
    $first = $found[0]
    $line = ([regex]::Matches($text.Substring(0, $first.Index), "`n")).Count + 1
    $code = "0x{0:X2}" -f [int][char]$first.Value
    return @("制御文字（タブ・CR・LF 以外か、LF の無い CR）が $($found.Count) 個ある（最初は $line 行目の $code。エスケープを解釈する書き方でパスなどを書くと化ける。UTF-16 のファイルもここで止まる）")
}

# Linux のファイル名の上限は 1 つの名前につき 255 バイト。日本語は UTF-8 で 1 字 3 バイトのため、85 字を超えると取り出せない
# （Windows の上限は 255 字のため、Windows だけで作ると気付かない）
function findNameProblems([string]$path) {
    $problems = @()
    foreach ($name in $path.Split("/")) {
        $length = $utf8.GetByteCount($name)
        if ($length -gt 255) {
            $problems += "名前が UTF-8 で $length バイトあり、Linux の上限（255 バイト）を超える: $name"
        }
    }
    return $problems
}

$problems = New-Object System.Collections.Generic.List[string]

$targets = @(getTargets)
$contents = readBlobs $targets
foreach ($target in $targets) {
    $bytes = $contents[$target.Sha]
    $items = @()
    if (isZip $bytes) {
        try {
            $items += @(findInZip $bytes)
        } catch {
            # 壊れた ZIP（テストデータの異常系など）はバイト列として調べる
            $items += @(findInBytes $bytes)
        }
    } else {
        $items += @(findInBytes $bytes)
    }
    $items += @(findEncryptionProblems $target.Sha $bytes)
    $items += @(findEncodingProblems $target.Path $bytes)
    $items += @(findCp932Problems $target.Path $bytes)
    $items += @(findControlCharProblems $target.Path $bytes)
    $items += @(findNameProblems $target.Path)
    foreach ($item in ($items | Select-Object -Unique)) {
        $problems.Add("$($target.Path): $item")
    }
}

# コミットの作者・コミッター
if ($Staged) {
    $identities = @("GIT_AUTHOR_IDENT", "GIT_COMMITTER_IDENT" | ForEach-Object { gitText "var $_" })
    $mails = @($identities | ForEach-Object { if ($_ -match '<([^>]*)>') { $Matches[1] } })
    $label = "これから作るコミット"
} else {
    $mails = @((gitText "log --format=%ae%n%ce HEAD").Split("`n") | Where-Object { $_ })
    $label = "HEAD までのコミット"
}
foreach ($mail in ($mails | Select-Object -Unique)) {
    if ($mail -notmatch $allowedCommitMail) {
        $problems.Add("${label}の作者・コミッター: $mail（git config user.email <ID>+<アカウント名>@users.noreply.github.com にする）")
    }
}

if ($problems.Count -gt 0) {
    Write-Host "公開してはいけない内容が見つかりました（$($problems.Count) 件）。" -ForegroundColor Red
    $problems | ForEach-Object { Write-Host "  $_" }
    exit 1
}
Write-Host "個人情報・文字コードの検査: 問題なし（$($targets.Count) ファイル）"
