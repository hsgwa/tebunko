# コミット前に動く検査

扱うこと: pre-commit・commit-msg フックの内容、変更したファイルから流すテストの選び方、公開してはいけない内容の検査（個人情報・文字コード）。先に読むページ: [CI](ci.md)。

```mermaid
flowchart TD
    C["git commit"] --> P1["pre-commit 1: check_commit.ps1 -Staged"]
    P1 --> P2["pre-commit 2: run_commit_tests.ps1（.ps1 の静的解析と、対応するテスト）"]
    P2 --> M1["commit-msg 1: check_commit_message.ps1"]
    M1 --> M2["commit-msg 2: check_signoff.ps1"]
    M2 --> OK["コミット成立"]
```

## コミット前の検査（pre-commit フック）

clone したら 1 回だけ次を実行する。`core.hooksPath` を `tools/hooks` にし、コミットのたびに `tools/hooks/pre-commit` と `tools/hooks/commit-msg` が動く（git worktree で作ったツリーでも、そのツリーのフックが動く）。

```
.\tools\install_hooks.ps1              有効にする
.\tools\install_hooks.ps1 -Uninstall   やめる
```

| フック | 順 | 内容 | 所要時間の目安 |
|---|---|---|---|
| `pre-commit` | 1 | `tools/check_commit.ps1 -Staged`：ステージした内容と、これから作るコミットの作者を検査する | 数秒 |
| `pre-commit` | 2 | `tools/run_commit_tests.ps1`：先に、ステージした `scripts/`・`tools/`・`tests/` の `.ps1` だけに PSScriptAnalyzer をかけ（`tools/check_analyzer.ps1 -Path`。下の「静的解析」）、指摘がベースラインより増えたら失敗にする。そのあと、ステージした変更に対応するテストだけを、既定のタグ（`Unit`・`Io`・`Meta`）で流す。失敗したテストだけを表示する。選び方は下の表。全テストと全体の静的解析は CI で行う | 変更による（文書だけなら 20 秒ほど、全部流すと 1 分半ほど） |
| `commit-msg` | 1 | `tools/check_commit_message.ps1 -Path <メッセージのファイル>`：1 行目が Conventional Commits の形（`feat: ...` など。AGENTS.md「GitHub の運用」）か。`#` で始まる行と空行は飛ばし、git が自動で作るメッセージ（`Merge ...` `Revert "..."` `fixup! ...` など）は調べない | – |
| `commit-msg` | 2 | `tools/check_signoff.ps1 -Path <メッセージのファイル>`：作者（`git var GIT_AUTHOR_IDENT`）のメールアドレスの `Signed-off-by:` 行があり、作者と違うメールアドレスの `Signed-off-by:` 行が無いか（`git commit -s` で付く。大文字・小文字は区別しない）。`#` で始まる行と、`git commit -v` の切り取り線より後ろ（差分）は数えない。マージコミット（1 行目が `Merge `）と bot の作者は調べない | – |

`run_commit_tests.ps1` は、ステージした変更（名前の変更は、消したファイルと足したファイルに分ける）から流すテストを選ぶ。`-List -Files <パス>` で、選んだテストを流さずに出せる。

| 変更したファイル | 流すテスト |
|---|---|
| `scripts/<パス>.ps1` | `tests/<パス>.Tests.ps1` と `meta/structure`・`meta/layers`・`meta/error_messages`・`meta/function_size`（`scripts/tebunko/indexer.ps1` は `tests/tebunko/indexer/indexer.Tests.ps1`） |
| `scripts/` の `.xaml` | `meta/structure`・`meta/table_border`（表に外枠を付けない）・`meta/settings_file_text`（設定ファイルの場所の欄の見た目）・`meta/gui_structure`（`$ui` の名前が XAML にあるか） |
| 画面層の `.ps1`（`scripts/tebunko/ui/`・`scripts/shared/ui/`・`scripts/tebunko/gui.ps1`） | 上の `scripts/<パス>.ps1` のテストに加えて、`meta/gui_structure`（[画面層の決まり](../gui/implementation.md#画面層の決まり)） |
| 結果の表の見出し分け（`scripts/native/ResultGroups.cs`・`scripts/tebunko/ui/result_list.ps1`・`ui/search/` の `result_types.ps1`・`search_session.ps1`） | 上のテストに加えて、2 つの道が同じ見出しを作る表（`tests/tebunko/ui/search/native_result_groups`） |
| `tests/` の `*.Tests.ps1` | そのテスト |
| `tools/<名前>.ps1` | `tests/tools/<名前>.Tests.ps1`（無ければ流さない）。`check_markdown_links.ps1` は `meta/links` も。`gui_structure.ps1`（画面層の作りを数える部品）は `meta/gui_structure` も。`cp932.ps1`（CP932 で表せるかの判定）は、それを使う `tools/check_commit`・`meta/encoding`・`tools/new_single_script`。`single_script_guard.ps1`・`single_script_license.ps1` は `tools/new_single_script` も |
| `tests/testdata/scrub_personal.ps1` | `tests/testdata/scrub_personal.Tests.ps1` |
| `tests/testdata/xlsx_corpus.pin`（合成の .xlsx の試験ブックの山のコミットの固定。[.xlsx の試験ブックの山](xlsx-corpus.md)） | 山を読むテスト（`tests/tebunko/core/native_xlsx`・`tests/tebunko/indexer/xlsx_answers`・`tests/tebunko/indexer/extract_office`・`tests/tools/compare_xlsx_paths`・`tests/testdata/make_xlsx_corpus` の `.Tests.ps1`） |
| `docs/design/indexing/` の `errors*.md`・`log-warnings*.md`、`docs/design/gui/` の `messages*.md` | `meta/error_messages`（利用者に出す文言が一覧にあるか）と `meta/links` |
| `.md`・`docs/` の中 | `meta/links` |
| `tests/gui/` の中（画面のスモークテスト） | 流さない（毎日の CI の `gui.yml` と、手元の `-Tag Gui` で流す） |
| 対応するテストが無い・消した `scripts/` の `.ps1`、`tests/` のほかのファイル（`run.ps1`・`helpers/`・`testdata/` など） | 速いテスト（`Unit`・`Meta`）を全部 |
| それ以外（`.github/`・画像・設定など） | 流さない |

CI の PR（`-Base`。[CI](ci.md) の「test.yml」）では、上の表より広く選ぶ。上の表に無いつながりで、PR が通って毎日の nightly で初めて落ちることを防ぐため。コミット前のフックは速さのため上の表だけにする（`-Wide` を付けると、CI の PR と同じに選んだものを `-List` で出せる）。

- 変えたファイルのパス（`/` 区切りと `\` 区切り）か、リポジトリに 1 つしかない（か消した）ファイル名が書いてあるテストを足す（`.github/workflows/` の設定を読むテスト、`tools/perf/` の道具を呼ぶテストなど）。区切りの無い名前は、ほかの名前の一部（`xlsx_perf.yml` の中の `perf.yml` など）には当てない。
- 文書（`.md`・`docs/` の中）でないものを変えたら、`tests/meta/` の全部（リポジトリ全体を調べる決まりの検査）を足す。
- DLL ありの回（`-Native`）は、C# に切り替えた道具のいつも流すテスト（`run_commit_tests.ps1` の `alwaysNativeTests`）に、選んだテスト（全部なら全テスト）のうち DLL の有無で道が変わるもの（DLL を置いたときだけ流す `$dllPlaced`・道の切り替え `setNativeCoreEnabled` などが書いてあるもの）を足す。DLL が無いと飛ばすテストは、1 回目（DLL なし）では確かめられないため。

文字コード（BOM・CRLF・`scripts/` が CP932 で表せること）は `check_commit.ps1 -Staged` が確かめるため、`meta/encoding` はフックでは流さない。`meta/encoding` はリポジトリ全体を調べるテストで、上の表のとおり変えたファイルからは選ばれないことがある（`scripts/` の `.ps1` を変えても選ばない）。選ぶ方に頼ると、`scripts/` に CP932 で表せない字が入っても PR の CI もフックも止めない穴ができたため、止めるのは変えたファイルを必ず調べる `check_commit.ps1` にまとめている。

### 静的解析

`run_commit_tests.ps1` は、テストの前に、ステージした `scripts/`・`tools/`・`tests/` の `.ps1` だけに `tools/check_analyzer.ps1 -Path <相対パス>` をかける（`-ListAnalyzer -Files <パス>` で対象だけ出せる）。テストより先に流すのは、`scripts/`・`tools/` の設定の解析が 2 GB 近いメモリを使い、テストの後に流すと、テスト（フックのプロセスで流す）が持ったままのメモリと重なるため。どちらかが落ちても両方を流し、テストの終了コードを先に返す。

- そのファイルの（ファイル・規則）の件数だけを `tests/meta/PSScriptAnalyzer.baseline.tsv` と比べ、増えても減っても失敗にする（直して減らしたら、ベースラインも同じコミットで直す）。ほかのファイルの増減は見ない。
- 検査するのは作業ツリーのファイルで、部分ステージの中身ではない。消した・名前を変えて元が無い `.ps1` は飛ばす。
- 一部のファイルだけでベースラインを書き直すとほかのファイルの行が消えるため、`-Path` と `-UpdateBaseline` は一緒に使えない（終了コード 2）。
- ベースラインは CI が固定した版（`.github/workflows/test.yml` の `PSSA_VERSION`）の件数なので、フックもその版を読み、`PSSA_VERSION` に入れて `check_analyzer.ps1` に渡す。その版が手元に入っていないときは、注意を出して飛ばす（版が違うと件数がずれ、コードを変えなくても失敗するため）。
- PSScriptAnalyzer が入っていない手元と、Windows PowerShell 以外（pwsh）で動いたときは、注意を出して飛ばす（失敗にしない。全体は CI が検査する）。フックは `powershell.exe` で動く。最初のファイルの解析に 30 秒ほどかかるが（`Invoke-ScriptAnalyzer` の初回。1 回だけ。`Import-Module` は 0.5 秒ほど）、あとのファイルは 1 つ 1～2 秒ほど。
- 「ブランチを最新にする」で main を取り込むときはフックを通らないため、main の更新で新しく当たる指摘は CI で見つかる。

引っかかったら内容を直す。`git commit --no-verify` で飛ばしても、CI で同じ検査が走る（コミットメッセージは、squash merge で main のコミットになる PR のタイトルを CI が確かめる）。フックは git for Windows の sh が読むため LF で保存する（`.gitattributes` で固定）。

## 公開してはいけない内容の検査（`tools/check_commit.ps1`）

リポジトリは公開しているため、履歴に一度でも入れたら公開されたのと同じになる（AGENTS.md「個人情報を書かない」）。これを機械的に止める。手元では `-Staged` でステージした内容を、CI では追跡している全ファイルと全コミットを調べる。

| 対象 | 見つけたら失敗にするもの | 例示用として通すもの |
|---|---|---|
| 絶対パス | `C:\Users\<名前>`（`/` 区切り・`\\` のエスケープも） | `test`（`test_` のように長さを揃えたものも）・`a`・`Public`・`Default`・`%USERNAME%` `<利用者名>` のような置き換え用の表記 |
| メールアドレス | すべて | `example.com` などの例示用のドメイン、GitHub の noreply |
| Office ファイル | 作成者・最終更新者（`docProps/core.xml`・ODF の `meta.xml`・PDF の `/Author`）、コメント・変更履歴の作成者に付くアカウント ID（`userId`） | `test`、空、`0` だけの ID |
| Office ファイルの中の部品 | 作成者・利用者の名前（`xl/persons` の `displayName`（接頭辞を問わない）・`w15:author`・`w:author`・`ppt` の `authors.xml`・`commentAuthors.xml` の `name`・`ppt/changesInfos` の `chgData` の `name`・`xl/comments` の `<author>`・`xl/revisions` の `userName`・`userInfo` の `name`・ピボットの `refreshedBy`・ブックの保護の `fileSharing` の `userName`・編集の許可の `w:ed`）と頭文字（接頭辞付きの `<x:author>` も）、ODF の最後に印刷した人（`meta:printed-by`）、`docProps/app.xml` の会社・管理者・ハイパーリンクの基点（接頭辞付きも）、秘密度ラベルの `siteId`、`docProps/custom.xml` のプロパティと `xl/connections.xml` の接続（1 つでもあれば止める）、`x15ac:absPath` が `C:\Users\test\` で始まらないもの、プリンターの設定（関係が指す部品と `printerSettings*.bin`）のプリンター名、外部を指す関係（`TargetMode="External"`）の先。属性は一重引用符・`=` の前後の空白・値の中の `>` も読み、部品は UTF-16 でも読む | 名前は `test`（スレッドのコメントの `tc={…}` も）、頭文字は `t` か空、会社・管理者・ハイパーリンクの基点は空、`siteId` は 0 の GUID、プリンター名は `Microsoft Print to PDF` などどの PC にもある名前、外部の先は `http`・`https`・`mailto`（`@` のあるもの）・`file` のうち、例示用のドメインの URL・相対パス・文書の中の場所（`#…`）・`test` の利用者フォルダの下 |
| 暗号化されたファイル | パスワード付き（新形式の `EncryptedPackage`、旧形式の `.doc` の `fEncrypted`・`.xls` の `FILEPASS`・`.ppt` の `Current User`・`EncryptedSummary`、ODF の `encryption-data`、PDF の `/Encrypt`）と、壊れて読めない複合ドキュメント。中を調べられないため。ZIP の中に入ったもの（埋め込み）も止める。ZIP の入れ子が 3 段より深いものも、中を調べられないため止める | 中身を確かめて `tools/check_commit.ps1` の `verifiedEncryptedBlobs` に blob の SHA-1 を足したもの（埋め込みは通さない） |
| 手元で実行したとき | Windows のユーザー名そのもの（CI では調べない） | — |
| `.ps1`・`.xaml` | BOM 付き UTF-8 でない、改行が CRLF でない | — |
| `scripts/` の `.ps1`・`.xaml`・`.txt` | CP932（Shift_JIS）で表せない文字（「〜」U+301C・記号の文字・CP932 に無い漢字など）。単一 .ps1 を Shift_JIS で保存し直しても、字が落ちたり別の字に化けたりしないため（[画面の共通の決まり](../gui/common.md)）。近い字への置き換え（best-fit）を使わずに判定するので、別の字に化けるだけの「〜」も止まる。判定は `tools/cp932.ps1`（`meta/encoding`・`tools/new_single_script` のテストと同じ） | — |
| テキストのファイル（画像・PDF・Office ファイルなどのバイナリの拡張子と ZIP 以外の全部。拡張子の無い `LICENSE`・`tools/hooks/` のフックも） | タブ・CR・LF 以外の制御文字（0x00-0x1F・0x7F）と、後ろに LF の無い CR。エスケープを解釈する書き方でファイルを書くと、パスの `\a` `\b` `\f` `\v` `\0` `\e` `\r` が制御文字に化けて入るため。UTF-16 のファイルも（NUL を含むため）ここで止まる。`\t` `\n` がタブ・LF になった化け、`\U` による大文字化、囲み（`` ` ``）の消失は見つけられない | `tests/testdata/` の中の `.ps1`・`.md` 以外（取り込み結果の見本の区切りなど、わざと入れたテストの材料） |
| ファイル名・フォルダ名 | UTF-8 で 255 バイトを超えるもの（上の Scorecard の制約） | — |
| コミットの作者・コミッター | GitHub の noreply 以外のメールアドレス | `noreply@github.com`（GitHub 上でマージしたときのコミッター） |

Office ファイル（ZIP）は展開して中の XML・バイナリを 1 つずつ調べる。中のファイルがさらに ZIP（Word・PowerPoint のグラフが埋め込むブックなど）なら、それも開いて調べる（3 段まで。中の ZIP は圧縮されたバイト列で、そのままでは作成者名が見えない）。旧形式（`.doc` `.xls` `.ppt`）・PDF などはバイト列を UTF-8 と UTF-16LE の両方で読んで調べる。中身は作業ツリーではなく git に記録される内容を読む（改行だけは、git が LF にして記録するため作業ツリーのファイルで調べる）。例示用として通す名前・ドメインを増やすときは `tools/check_commit.ps1` の先頭で行う。

この検査で見つけられないもの（取り除くのは `tests/testdata/scrub_personal.ps1` と、作った人の目）:

| 見つけられないもの | 理由 | 補い |
|---|---|---|
| 本文・コメントに書いた実名・社名 | 名前の一覧を持たない（例示用の名前と区別できない） | テストデータは架空の名前で作る（AGENTS.md「個人情報を書かない」）。`scrub_personal.ps1` が、作成者名・表示名と同じ文字列をほかの場所でも置き換える |
| 上の表に無い部品・属性に入った名前（カスタム XML の部品・マクロ（VBA）の中・知らない拡張の属性など） | 名前を探す場所を決め打ちにしている | 新しい種類の Office ファイルをテストデータに足すときは、作った人が中を見る。見つけた場所は表に足す |
| 確かめて通した暗号化されたファイルの中 | 鍵が無く、blob の SHA-1 で通すため、確かめたのは人 | 作り直したら SHA-1 が変わって止まるので、`tests/testdata/README.md` の手順で確かめ直す |
| 画像の中の情報（撮影場所・作成者などのメタデータ） | 画像の形式を読まない | テストデータの画像はスクリプトで作る（撮った写真を入れない） |
| 暗号化された PDF のうち、`%PDF-` が先頭の 1024 バイトより後にあるもの・改行の無いごみの直後にあるもの（`junk%PDF-`）・`PK` で始まるごみの後にあるもの | PDF とみなすのは、ZIP（先頭が `PK`）でも複合ドキュメントでもないファイルの先頭 1024 バイトの中で、先頭から空白・NUL・BOM だけを挟んだ `%PDF-` か、CR か LF の直後の `%PDF-<版>` だけ（テキストの中の `%PDF-` と見分けるため） | ほかのデータの後ろに PDF を付けたファイルをテストデータにしない。スクリプトや文書の先頭 1024 バイトに、行頭の `%PDF-1.x` を書いた例を置かない（暗号化された PDF と見て止まる） |
| 旧形式・PDF の中の、圧縮された部分 | 展開しない（バイト列のまま UTF-8・UTF-16LE で読む） | `scrub_personal.ps1` が同じ名前をバイト列で置き換える |
