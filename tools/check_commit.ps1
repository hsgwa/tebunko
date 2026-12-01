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
#   - Office ファイルの中の、コメントの作成者の表示名と頭文字・保存先の絶対パス（absPath）・外部を指す関係・プリンター名（findInOfficeEntry）
#   - 暗号化されていて中を調べられない Office ファイル（パスワード付き。findEncryptionProblems）。確かめたものだけを blob の SHA-1 で通す
#   - 手元で実行したときは、Windows のユーザー名そのもの
#   - .ps1・.xaml が BOM 付き UTF-8・CRLF であること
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

# Office ファイルの中の部品だけを調べる（ZIP の中のエントリの名前で決まるもの。ソースの文字列には当てない）:
#   - スレッドのコメント・コメントの作成者の表示名（xl/persons の displayName、word/people.xml の w15:author、
#     コメント・変更履歴の w:author、ppt/authors.xml・commentAuthors.xml の name）… Microsoft アカウントの表示名が入る。頭文字は t か空
#   - 保存先の絶対パス（x15ac:absPath）… 無いか C:\Users\test\ で始まること
#   - 外部を指す関係（TargetMode="External"）… 例示用のドメインの URL、相対パス、C:\Users\test と /Users/test の下だけ
#   - プリンターの設定（printerSettings の .bin）… プリンター名が $allowedPrinters のどれか
function findInOfficeEntry([string]$entryName, [byte[]]$bytes) {
    $found = New-Object System.Collections.Generic.List[string]
    if ($entryName -match '(?i)(^|/)printerSettings[^/]*\.bin$') {
        $device = [System.Text.Encoding]::Unicode.GetString($bytes, 0, [Math]::Min(64, $bytes.Length)).Split([char]0)[0]
        if ($allowedPrinters -notcontains $device) {
            $found.Add("プリンター名（printerSettings）: $device（tests/testdata/scrub_personal.ps1 で取り除く。.xlsb は取り除けないため、Excel でページ設定のプリンターを Microsoft Print to PDF にして保存し直す）")
        }
        return $found
    }
    if ($entryName -notmatch '(?i)\.(xml|rels|vml)$') { return $found }
    $text = $utf8.GetString($bytes)
    $namePatterns = @(
        '<person\b[^>]*?\bdisplayName="([^"]*)"',
        '\bw15:author="([^"]*)"',
        '\bw:author="([^"]*)"',
        '<(?:p188:author|p:cmAuthor)\b[^>]*?\bname="([^"]*)"'
    )
    foreach ($pattern in $namePatterns) {
        foreach ($match in [regex]::Matches($text, $pattern)) {
            $name = [System.Net.WebUtility]::HtmlDecode($match.Groups[1].Value)
            if (!(isAllowedName $name)) {
                $found.Add("コメントの作成者の表示名: $($match.Value)")
            }
        }
    }
    # 作成者の頭文字（scrub_personal.ps1 は t にする）
    foreach ($match in [regex]::Matches($text, '(?:<(?:p188:author|p:cmAuthor)\b[^>]*?\binitials=|\bw:initials=)"([^"]*)"')) {
        if ($match.Groups[1].Value -notin @("", "t") -and !(isAllowedName $match.Groups[1].Value)) {
            $found.Add("作成者の頭文字: $($match.Value)")
        }
    }
    foreach ($match in [regex]::Matches($text, '<x15ac:absPath\b[^>]*?\burl="([^"]*)"')) {
        if (!$match.Groups[1].Value.StartsWith("C:\Users\test\", [StringComparison]::OrdinalIgnoreCase)) {
            $found.Add("保存先の絶対パス: $($match.Value)")
        }
    }
    if ($entryName -match '(?i)\.rels$') {
        foreach ($match in [regex]::Matches($text, '<Relationship\b[^>]*\bTargetMode="External"[^>]*>')) {
            $target = [System.Net.WebUtility]::HtmlDecode([regex]::Match($match.Value, '\bTarget="([^"]*)"').Groups[1].Value)
            if (!(isAllowedExternalTarget $target)) {
                $found.Add("外部を指す関係: $target")
            }
        }
    }
    return $found
}

# 外部を指す関係の先として認めるもの: 例示用のドメインの URL・メール、相対パス、test の利用者フォルダの下
function isAllowedExternalTarget([string]$target) {
    if ($target -match '^(?i)(https?|ftp)://([^/:?#]+)') { return $Matches[2] -match $allowedMailDomain }
    if ($target -match '^(?i)mailto:[^@]*@([^?]+)') { return $Matches[1] -match $allowedMailDomain }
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
# 扱いをメンテナが決めるまで、全部を調べる検査（CI）では通し、コミットの前の検査（-Staged）では止めるもの。
# 中身を変えずに名前だけを変える・写すコミットも止まる（同じ blob でも -Staged では通さない）
$pendingEncryptedBlobs = @{
    # "<blob の SHA-1>" = "<パス>"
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
    try {
        $compound = readCompound $bytes
    } catch {
        return $null
    }
    if ($null -eq $compound) { return $null }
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
    if (!$Staged -and $pendingEncryptedBlobs.ContainsKey($sha)) {
        Write-Warning "扱いを決めるまで、全部を調べる検査では通す（暗号化されていて中を調べられない）: $($pendingEncryptedBlobs[$sha])"
        return @()
    }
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
        foreach ($entry in $archive.Entries) {
            $buffer = New-Object System.IO.MemoryStream
            $stream = $entry.Open()
            try { $stream.CopyTo($buffer) } finally { $stream.Dispose() }
            $data = $buffer.ToArray()
            $items = $null
            if ($depth -lt 3 -and (isZip $data)) {
                try {
                    $items = @(findInZip $data ($depth + 1))
                } catch {
                    # 開けない ZIP は、下のとおりバイト列として調べる
                    $items = $null
                }
            }
            if ($null -eq $items) { $items = @(findInBytes $data) + @(findInOfficeEntry $entry.FullName $data) }
            foreach ($item in $items) {
                $found.Add("$($entry.FullName) の $item")
            }
        }
    } finally {
        $archive.Dispose()
    }
    return $found
}

# .ps1・.xaml は BOM 付き UTF-8・CRLF（PowerShell 5.1 は BOM が無いと CP932 で読むため）。
# git は改行を LF にして記録する（core.autocrlf）ため、BOM は記録された内容で、改行は作業ツリーのファイルで調べる
function findEncodingProblems([string]$path, [byte[]]$bytes) {
    if ($path -notmatch '(?i)\.(ps1|xaml)$') { return @() }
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
        $items += @(findEncryptionProblems $target.Sha $bytes)
    }
    $items += @(findEncodingProblems $target.Path $bytes)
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
