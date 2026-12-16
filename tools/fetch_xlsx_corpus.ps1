# 合成の .xlsx の試験ブックの山（tebunko-perfdata の xlsx_answers/）を、tests\testdata\xlsx_corpus.pin に書いたコミットで、
# 作業ツリーの work\xlsx_corpus に取ってくる（手元と CI の test.yml）。git で xlsx_answers/ だけを取り出す（sparse-checkout）。
# 作業ツリーの外には書かない。
#
#   .\tools\fetch_xlsx_corpus.ps1
#
#   - work\xlsx_corpus は、tebunko-perfdata のコミットを直に取り出した git の作業ツリーになる。もう一度流すと pin のコミットに
#     合わせ直す（同じなら取りに行かない）。中のファイルを変えてあると、上書きせずに止まる（要らなければフォルダを消して流し直す）。
#   - 取り出すときに改行を変えない（core.autocrlf を false にする。答えは BOM 付き UTF-8・CRLF の TSV のバイト列のまま）。
#   - git を動かす前に、取ってくる先が作業ツリーの中で、それ自身が git の作業ツリーの根であることを確かめる
#     （tebunko のリポジトリそのものに git の操作をしないため）。
#   - 試験ブックのテストと作る道具（tests\testdata\make_xlsx_corpus.ps1）は、環境変数 TEBUNKO_XLSX_CORPUS（tebunko-perfdata を
#     取り出したフォルダ）があればその xlsx_answers\ を、無ければここに取ってきた xlsx_answers\ を読む（getXlsxCorpusDir）。
# 詳しくは docs\design\testing\xlsx-corpus.md の「取ってくる」。
# dot-source すると関数だけを読み込む（tests\helpers\xlsx_manifest.ps1・make_xlsx_corpus.ps1・テストが使う）。
param ()

function getXlsxCorpusPinPath {
    # pin のファイル（tests\testdata\xlsx_corpus.pin）
    return [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\tests\testdata\xlsx_corpus.pin"))
}

function getXlsxCorpusFetchDir {
    # 取ってくる先（work\xlsx_corpus。git の管理外）
    return [System.IO.Path]::GetFullPath((Join-Path $PSScriptRoot "..\work\xlsx_corpus"))
}

function getXlsxCorpusDir {
    # 試験ブックのテストと作る道具が読む、合成の山のフォルダ（xlsx_answers）。環境変数 TEBUNKO_XLSX_CORPUS があればその下
    $root = $env:TEBUNKO_XLSX_CORPUS
    if (-not $root) { $root = getXlsxCorpusFetchDir }
    return [System.IO.Path]::GetFullPath((Join-Path $root "xlsx_answers"))
}

function readXlsxCorpusPin([string]$path) {
    # pin を読み、@{ Repository; Commit } を返す。# で始まる行と空の行は飛ばし、ほかは「名前 値」の行（repository と commit）
    $values = @{}
    foreach ($line in [System.IO.File]::ReadAllLines($path, [System.Text.Encoding]::UTF8)) {
        $text = $line.Trim()
        if ($text -eq "" -or $text.StartsWith("#")) { continue }
        if ($text -notmatch '^(\S+)\s+(\S+)$') { throw "pin の行が「名前 値」の形ではありません（$path）: $text" }
        $values[$Matches[1]] = $Matches[2]
    }
    if (-not $values.ContainsKey("repository")) { throw "pin に repository の行がありません（$path）" }
    if (-not $values.ContainsKey("commit") -or $values["commit"] -cnotmatch '^[0-9a-f]{40}$') {
        throw "pin の commit は、40 桁の小文字の 16 進数で書きます（$path）"
    }
    return @{ Repository = $values["repository"]; Commit = $values["commit"] }
}

function getXlsxCorpusHead([string]$dir) {
    # 取ってきたフォルダが取り出しているコミット。.git\HEAD が 40 桁のコミットのときだけ返し、ほかは空文字
    $head = Join-Path $dir ".git\HEAD"
    if (-not (Test-Path -LiteralPath $head -PathType Leaf)) { return "" }
    $text = ([System.IO.File]::ReadAllText($head)).Trim()
    if ($text -cmatch '^[0-9a-f]{40}$') { return $text }
    return ""
}

function invokeXlsxCorpusGit([string]$dir, [string[]]$arguments) {
    # git -C <dir> を動かし、標準出力の行を返す。終了コードが 0 でなければ止める。
    # 標準エラーの行は例外にしない（Windows PowerShell 5.1 は、出力を受け取ると標準エラーの行をエラーにするため。成否は終了コードで見る）
    $ErrorActionPreference = "Continue"
    $output = @(& git -C $dir @arguments)
    if ($LASTEXITCODE -ne 0) { throw "git $($arguments -join ' ') が失敗しました（終了コード $LASTEXITCODE）: $dir" }
    return $output
}

function initXlsxCorpusRepo([string]$dest, [string]$root) {
    # 取ってくる先を git の作業ツリーにする（無ければ作る）。作業ツリー（$root）の外・git の作業ツリーでないフォルダは止める
    $base = [System.IO.Path]::GetFullPath($root).TrimEnd("\")
    if (-not $dest.StartsWith($base + "\", [StringComparison]::OrdinalIgnoreCase)) { throw "取ってくる先が作業ツリーの外です: $dest" }
    $gitDir = Join-Path $dest ".git"
    if (-not (Test-Path -LiteralPath $dest)) {
        [void](invokeXlsxCorpusGit $base @("init", "-q", $dest))
    } elseif (-not (Test-Path -LiteralPath $gitDir -PathType Container)) {
        throw "取ってくる先が git の作業ツリーではありません。フォルダを消してから流してください: $dest"
    }
    # 取ってくる先そのものが作業ツリーの根であること（.git が壊れていると、git は親のリポジトリの .git を探して使うため）
    $found = ((invokeXlsxCorpusGit $dest @("rev-parse", "--git-dir")) -join "").Trim()
    if ($found -ne ".git") { throw "取ってくる先が git の作業ツリーの根ではありません。フォルダを消してから流してください: $dest" }
}

function setXlsxCorpusRepo([string]$dest, [string]$repository) {
    # 改行を変えない・xlsx_answers/ だけを取り出す・取ってくるリポジトリ（origin）を設定する
    [void](invokeXlsxCorpusGit $dest @("config", "core.autocrlf", "false"))
    [void](invokeXlsxCorpusGit $dest @("config", "core.sparseCheckout", "true"))
    [void](invokeXlsxCorpusGit $dest @("config", "core.sparseCheckoutCone", "false"))
    $info = Join-Path $dest ".git\info"
    [void][System.IO.Directory]::CreateDirectory($info)
    [System.IO.File]::WriteAllText((Join-Path $info "sparse-checkout"), "/xlsx_answers/`n", (New-Object System.Text.UTF8Encoding($false)))
    $remotes = @(invokeXlsxCorpusGit $dest @("remote"))
    $verb = $(if ($remotes -contains "origin") { "set-url" } else { "add" })
    [void](invokeXlsxCorpusGit $dest @("remote", $verb, "origin", $repository))
}

function fetchXlsxCorpusCommit([string]$dest, [string]$commit, [int]$attempts) {
    # コミットを 1 つだけ取ってくる（履歴は取らない）。取れなければ、待ってやり直す（回数は $attempts）
    for ($try = 1; ; $try++) {
        try {
            [void](invokeXlsxCorpusGit $dest @("fetch", "-q", "--depth", "1", "--no-tags", "origin", $commit))
            return
        } catch {
            if ($try -ge $attempts) { throw "tebunko-perfdata のコミット $commit を取ってこられませんでした: $($_.Exception.Message)" }
            Write-Warning "取ってこられませんでした。$($try * 5) 秒待ってやり直します（$try/$attempts）"
            Start-Sleep -Seconds ($try * 5)
        }
    }
}

function syncXlsxCorpus([string]$dest, [string]$repository, [string]$commit, [string]$root, [int]$attempts = 3) {
    # 取ってくる先に、コミットの xlsx_answers/ を取り出す。取り出したら $true、もう取り出してあれば $false を返す
    $dest = [System.IO.Path]::GetFullPath($dest)
    initXlsxCorpusRepo $dest $root
    $changed = @(invokeXlsxCorpusGit $dest @("status", "--porcelain", "--untracked-files=all"))
    if ($changed.Count -gt 0) {
        throw "取ってきたフォルダのファイルが変わっているので、上書きしません。要らなければフォルダを消して流し直してください: $dest"
    }
    if ((getXlsxCorpusHead $dest) -ceq $commit) { return $false }
    setXlsxCorpusRepo $dest $repository
    fetchXlsxCorpusCommit $dest $commit $attempts
    [void](invokeXlsxCorpusGit $dest @("-c", "advice.detachedHead=false", "checkout", "-q", "--detach", $commit))
    if ((getXlsxCorpusHead $dest) -cne $commit) { throw "コミット $commit を取り出せませんでした: $dest" }
    if (-not (Test-Path -LiteralPath (Join-Path $dest "xlsx_answers\corpus") -PathType Container)) {
        throw "コミット $commit に xlsx_answers/corpus/ がありません（pin のコミットを確かめてください）"
    }
    return $true
}

if ($MyInvocation.InvocationName -eq ".") { return }

$ErrorActionPreference = "Stop"
$rootDir = [System.IO.Path]::GetFullPath("$PSScriptRoot\..")
$pin = readXlsxCorpusPin (getXlsxCorpusPinPath)
$dest = getXlsxCorpusFetchDir
$shown = $dest.Substring($rootDir.TrimEnd("\").Length + 1)
if (syncXlsxCorpus $dest $pin.Repository $pin.Commit $rootDir) {
    Write-Output "合成の .xlsx の試験ブックの山（tebunko-perfdata $($pin.Commit.Substring(0, 12))）を $shown\xlsx_answers に取ってきました"
} else {
    Write-Output "合成の .xlsx の試験ブックの山（tebunko-perfdata $($pin.Commit.Substring(0, 12))）は $shown\xlsx_answers に取ってあります"
}
