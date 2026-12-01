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
            $found.Add("プリンター名（printerSettings）: $device")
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
    foreach ($match in [regex]::Matches($text, '\babsPath\s+url="([^"]*)"')) {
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
