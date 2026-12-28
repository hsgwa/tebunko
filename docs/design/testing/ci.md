# CI

扱うこと: GitHub Actions のワークフロー一覧（test・title・label・docs・codeql・scorecard・gui・nightly・perf-check・release・restricted）と、それぞれの必須チェックの内容。扱わないこと: 性能の計測（[性能とリソースの計測のしかた](perf.md)）、速さの回帰テスト（[速さの回帰テストと上限の決め方](perf-check.md)）、コミット前のフック（[コミット前に動く検査](pre-commit.md)）。先に読むページ: [テストの実行](run.md)。

```mermaid
flowchart TD
    C["コミット・PR"] --> T["test.yml<br>test → pr-comment"]
    C --> TI["title.yml<br>pr-title・issue-title → pr-comment"]
    C --> L["label.yml<br>label"]
    C --> D["docs.yml<br>changes・build → pr-comment（ほか publish）"]
    C --> CQ["codeql.yml<br>analyze → pr-comment"]
    C --> PCK["perf-check.yml<br>search・ingest → pr-comment"]
    M["main への push"] --> SC["scorecard.yml<br>analysis"]
    TAG["v* タグの push"] --> R["release.yml<br>guard → test → release"]
    N["毎日 3:00（日本時間）"] --> NI["nightly.yml<br>check → test・gui → notify"]
```

GitHub Actions のワークフローは次のとおり。使うアクションは、どのワークフローでもコミットのハッシュで固定する（版はハッシュの後ろのコメントに書き、Dependabot が更新する）。

| ワークフロー | ジョブ（チェック名） | 動く時 | 内容 | main の必須チェック |
|---|---|---|---|---|
| `test.yml` | `test`（ほか `pr-comment`） | PR、`nightly.yml`・`release.yml` からの呼び出し | 個人情報・文字コードの検査、`Signed-off-by` の検査（PR のみ）、合成の .xlsx の試験ブックの山の取得。PR では変えたファイルに対応するテストと、変えた `.ps1` の静的解析。呼び出しでは全部のテスト（`run.ps1 -Ci`）、Codecov への送信、全体の PSScriptAnalyzer。テストはどちらも「DLL なし」と「DLL あり」（`scripts/native/build.ps1` で C# の部品をビルドして置く）の 2 通りで流す | ○ |
| `title.yml` | `pr-title`・`issue-title`（ほか `pr-comment`） | PR・Issue の作成と編集（PR は push でも） | タイトルが Conventional Commits の形か | ○（`pr-title`） |
| `label.yml` | `label` | PR の作成・タイトルの編集・reopen（フォークの PR では動かさない） | タイトルの型から、リリースノートの分類のラベルを付け外しする | – |
| `docs.yml` | `docs`（ほかに `changes`・`publish`・`pr-comment`） | PR、main で設計書が変わったとき | 設計書のサイトを作り、GitHub Pages に公開する | ○ |
| `codeql.yml` | `analyze`（ほか `pr-comment`） | PR、main への push、毎週 1 回 | ワークフローの静的解析 | ○ |
| `scorecard.yml` | `analysis` | main への push、ブランチ保護の変更、毎週 1 回 | OpenSSF Scorecard の採点 | – |
| `release.yml` | `guard`・`test`・`release` | `v` で始まるタグの push、手動（`workflow_dispatch`。タグを打たずに配布物を作る手順だけ試す） | テストのうえ、配布 zip とインストーラーを GitHub Release に載せる | – |
| `gui.yml` | `gui-smoke`・`gui-perf`・`gui-perf-summary`（ほか手動の `gui-repeat`） | `nightly.yml` からの呼び出し、手動 | 本物の画面を windows ランナーで開き、画面遷移（[画面のスモークテスト](gui-smoke.md)）を UI オートメーションで確かめる。画面のもっさりの場面（[画面のもっさりの場面](gui-smoke.md#画面のもっさりの場面)）を 5 回測り、Summary に表を書く | – |
| `nightly.yml` | `check`・`test`・`gui`・`notify` | 毎日 1 回（日本時間の 3:00）、手動 | main で `test.yml`（全部のテスト）と `gui.yml` を呼び、失敗したら Discord に知らせる | – |
| `perf.yml` | `perf` | 手動（`workflow_dispatch`） | Office からの取り込み（.docx・.pptx）・本文インデックスの作成・検索の速さとリソースの推移を測る | – |
| `restricted.yml` | `restricted`（実行機の OS と場面の matrix） | 手動（`workflow_dispatch`） | AppLocker・WDAC の方針を実行機に入れ、C# の部品（DLL）の読み込みと倒れ方、`tebunko.bat` の起動を確かめる | – |
| `gram.yml` | `gram`（perfdata・zipf の 2 つ） | 手動（`workflow_dispatch`） | 2-gram 索引の形ごとの大きさ・作成と検索の時間・最大メモリを測る（`tools/measure_gram.ps1`） | – |
| `perf-check.yml` | `search`・`ingest`（ほか `pr-comment`） | PR にラベル `perf-check` を付けたとき（付けたあとの push でも）、main への push（速さに効くファイルが変わったとき）、手動 | 検索・本文インデックスの作成・取り込み（.docx・.pptx）の速さを上限と比べる（回帰テスト） | –（流した PR で落ちていればマージしない） |

`pr-comment` は 5 つのワークフロー（test・title・docs・codeql・perf-check）それぞれが持つ、自分の結果を PR のコメントに書くジョブ（下の「結果を PR のコメントに書く（`pr-comment` ジョブ）」）。これらの結果を 1 つにまとめる集約ワークフローは無い。

**`test.yml`**

windows ランナーで実行する。流し方は 2 つある。

- **PR（`pull_request`）では、PR で変えたファイルに対応するテストだけを流す。** `tools/run_commit_tests.ps1 -Base HEAD^1` が、PR をマージした形のコミットの 1 つ目の親（main）から HEAD までの変更で、コミット前のフックと同じ選び方（[コミット前に動く検査](pre-commit.md)）でテストを選ぶ。選び方はフックより広く、変えたファイルを書いてあるテストと、文書でない変更なら `tests/meta/` の全部を足す（[コミット前に動く検査](pre-commit.md)。PR が通って nightly で初めて落ちることを防ぐため）。変えた `scripts/`・`tools/`・`tests/` の `.ps1` だけに静的解析をかける。どこに効くか分からない変更のときは、既定のテスト（`Unit`・`Io`・`Meta`）を全部流す。カバレッジは測らず、Codecov にも送らない。必須チェックなので、文書だけの PR でも動く（テストを選ばなければ数十秒で終わる）
- **呼び出し（`workflow_call`）では、全部を流す。** `nightly.yml`（毎日 1 回、main）と `release.yml`（タグの push）から呼ぶ。全部のテスト（`run.ps1 -Ci`。カバレッジの下限を含む）、Codecov への送信、全体の静的解析を行う
- **C# の部品（DLL）について 2 通りで流す。** 1 つのジョブ（必須チェック `test`）の中で、先に「DLL なし」（DLL を消して配った形・単一 .ps1 版と同じ道）、次に `scripts/native/build.ps1` で DLL をビルドして置いた「DLL あり」（公式の zip・インストーラーと同じ）の順に流す（ジョブを分けると、必須チェックの名前が増えるため）。呼び出しでは全部のテストを 2 回流し（時間は約 2 倍。「DLL なし」の結果は `work/test/results-nodll.xml`）、カバレッジは「DLL あり」の run で測る（下の [まだ決めていないこと](#まだ決めていないこと)）。2 つの実装がある部品は、同じ入力の表を両方に流し、出力が同じことを確かめる。C# の単体テストの枠組みは足さず（NuGet が要るため）、Pester から DLL を呼ぶ（[C# の部品（DLL）](../structure/native.md#2-つの実装が同じ結果を出すことの確かめ方)）。PR の 2 回目（`run_commit_tests.ps1 -Base HEAD^1 -Native`）は、DLL の読み込みのテスト（`tests/tebunko/core/native.Tests.ps1`）と `safety.Tests.ps1` と、C# に切り替えた道具のテスト（いつも流す。一覧は `run_commit_tests.ps1` の `alwaysNativeTests`）に、1 回目で選んだテストのうち DLL の有無で道が変わるもの（DLL を置いたときだけ流すものなど。全部を流すと決めた変更なら全テストのうちのそれ）を足す。DLL が無いと飛ぶテストは 1 回目では確かめられないため。道具ごとに流すテストは次のとおり。Word・PowerPoint の読み手は、2 つの読み手が同じ結果を出す表（`tests/tebunko/core/native_office.Tests.ps1`）と 1 ファイルの抽出（`tests/tebunko/indexer/extract_office.Tests.ps1`）を流す。Excel の図形・コメント・ヘッダー/フッターの読み手は、2 つの読み手が同じ結果を出す表（`tests/tebunko/core/native_xlsx_objects.Tests.ps1`）を流す。本文の組み立て（T2）は、2 つの道が同じ本文インデックスを作る表（`tests/tebunko/index/content_index_native.Tests.ps1`）とまとめのテスト（`tests/tebunko/index/content_index_store.Tests.ps1`）を流す（取り込みの通しの `indexer.Tests.ps1` は時間がかかるので流さず、呼び出しの全部のテストで見る）。gram 索引の作成（T3）は、2 つの道が同じ区画（文書まで の部分）を作り、記録の一覧が答えと同じになる表（`tests/tebunko/index/gram_native.Tests.ps1`）と、作る時機・中止・作り直しのテスト（`tests/tebunko/index/gram_index_store.Tests.ps1`・`gram_build.Tests.ps1`）を流す。検索の照合と全件の出力は、検索のテスト（`tests/tebunko/search`。2 つの道を比べる `native_match.Tests.ps1`・`native_export.Tests.ps1`・`gram_query_native.Tests.ps1` を含む）を流す。結果の表の見出し分け（T7）は、2 つの道が同じ見出しを作る表（`tests/tebunko/ui/search/native_result_groups.Tests.ps1`）と、表の操作のテスト（`tests/tebunko/ui/result_list.Tests.ps1`）を流す。.xlsx の書式の再現とブックの読み手（C# にだけある部品）は、試験ブックと Excel の答えの表（`tests/tebunko/core/native_xlsx_format.Tests.ps1`）と、ブックを読むか Excel に回すかの表（`tests/tebunko/core/native_xlsx.Tests.ps1`）を流す。取り込みの道（試験ブックを取り込んで答えとバイト単位で比べる）は、上の 1 ファイルの抽出のテストで流す（どれも「DLL なし」では飛ぶ）。ほかのテストは DLL の有無で通る道が変わらないため。道具を C# に切り替えたら、その道具のテストを `alwaysNativeTests` に足す（[C# の部品（DLL）](../structure/native.md)）
- main への push・作業ブランチへの push では動かさない。main は毎日の `nightly.yml` が確かめる。PR を出す前に CI で確かめたいときは、下書き（draft）の PR を出す
- PR で選ばれなかったテストの失敗とカバレッジの下限割れは、次の日の `nightly.yml` で見つかる。見つかったら、テストか実装を直す PR を出す

- Windows PowerShell 5.1 はランナーに最初から入っている（`shell: powershell` を明示する。`pwsh`（PowerShell 7）では COM と文字コードの扱いが変わる）
- **どのワークフローも、`shell: powershell` の `run` は ASCII だけで書く。** Actions は `run` の内容を BOM の無い UTF-8 の一時スクリプトにして渡すが、Windows PowerShell 5.1 はこれを ANSI として読むため、日本語などの ASCII 以外の文字があると文字化けして構文エラーになる。メッセージなどで日本語が要るときは `tools/` の BOM 付き UTF-8 のスクリプトに移して呼び出す（`shell: pwsh` はこの制限を受けない）。`tests/meta/encoding.Tests.ps1` の「shell: powershell の run は ASCII だけ」が確かめる
- ランナーには Windows に最初から入っている Pester 3.4 もある。`tests/run.ps1` は `Import-Module Pester -RequiredVersion 5.9.0` で版を指定し、CI は 5.9.0 が無ければ入れる（版は `test.yml` の `PESTER_VERSION` と `tests/run.ps1` の 2 か所で同じにする）
- スクリプトの改行はランナーの `core.autocrlf` に左右されないよう、`.gitattributes` で `.ps1`・`.xaml`・`.bat` を CRLF に固定している
- ランナーに Office は入っていないため、タグ `Office` のテストは既定で外れる。COM を使うインデックス作成の確認は手元で行う（[結合テスト（手動）](index.md#結合テスト手動)）。元のファイルが変わらないことの通しのテスト（`tests/tebunko/indexer/source_unchanged.Tests.ps1`）のうち Excel・旧形式の PowerPoint を含む分もタグ `Office` で、CI では流れない。Office の入った Windows の機械で、リリースを出す前に `.\tests\run.ps1 -Tag Office` を流して失敗 0 を確かめる（Word・PowerPoint の新形式・PDF・ジャンクションの分は `Io` で CI の `test` が流す）。CI の必須チェックにはしない（ランナーに Office が無く、常に失敗するため）
- 呼び出しのときは、あわせて `tools/check_analyzer.ps1` で PSScriptAnalyzer の全規則と、5.1 に無い構文・コマンドを検査する（指摘は `tests/meta/PSScriptAnalyzer.baseline.tsv` の件数より増えても減っても失敗。Windows PowerShell 5.1 でだけ動く。コミット前のフックは、ステージした `.ps1` だけを `-Path` で同じように検査する。[コミット前に動く検査](pre-commit.md)）。PSScriptAnalyzer の版は `test.yml` で固定する（Dependabot の対象外のため、上げるときは版を書き換えた PR で `-UpdateBaseline` してベースラインを直す）。安全性の検査（`tests/meta/safety.Tests.ps1`）はタグ `Meta` のため既定で実行される
- テストの前に `tools/fetch_xlsx_corpus.ps1` で、合成の .xlsx の試験ブックの山（tebunko-perfdata の `xlsx_answers/`。コミットは `tests/testdata/xlsx_corpus.pin`）を `work/xlsx_corpus/` に取ってくる（[.xlsx の試験ブックの山](xlsx-corpus.md) の「取ってくる」）。PR でも呼び出しでも、「DLL なし」と「DLL あり」の前に 1 回だけ取る。山を読むテスト（`native_xlsx`・`xlsx_answers`・`extract_office`・`compare_xlsx_paths`・`make_xlsx_corpus`）は、CI で山が無いと失敗にする。pin を変えた PR では、`run_commit_tests.ps1` がこれらのテストを選ぶ（[コミット前に動く検査](pre-commit.md)）
- テストの前に `tools/check_commit.ps1` で、追跡している全ファイルと全コミットの作者を検査する（下の「公開してはいけない内容の検査」）。作者を全履歴で調べるため `fetch-depth: 0` で取得する。PR では変えたファイルに対応するテストだけを流し、全体を調べる `tests/meta/encoding.Tests.ps1` は選ばれないことがあるため、文字コード（BOM・CRLF・`scripts/` が CP932 で表せること）はこの検査で止める
- PR では、PR のコミットに作者の `Signed-off-by` があり、作者と違うアドレスの行が無いかを `tools/check_signoff.ps1 -Range HEAD^1..HEAD^2` で確かめる。pull_request では PR をマージした形のコミットを取り出すため、1 つ目の親が main、2 つ目の親が PR の先頭になる。その間だけを調べるので、main から取り込んだコミットと、決まりを作る前の履歴（`Signed-off-by` が無い）は調べない。マージコミットと bot（作者が `...[bot]@users.noreply.github.com`）のコミットも調べない
- 同じブランチに続けて push したときは、古い実行を取り消す（`concurrency`）
- 呼び出しのときは、テスト結果（`work/test/`）を成否にかかわらず成果物として保存する
- 呼び出しのときは、テストのあと、`work\test\coverage.xml` を [Codecov](https://codecov.io/gh/hsgwa/tebunko) に送る（`codecov/codecov-action`）。README のバッジ、PR へのコメント（ファイルごとの増減）、行ごとの表示は Codecov が出す
  - 送るのは相対パスと行ごとの実行回数だけで、ソースは送らない（Codecov はソースを GitHub から読む）
  - トークンはリポジトリの Secrets の `CODECOV_TOKEN` に置く。fork からの PR ではトークンが無くても送れる
  - 送れなくても CI は失敗にしない。Codecov の判定（`.github/codecov.yml`）も参考表示だけにする。下限の確認は `tests/coverage.baseline` が受け持つ
  - `.github/codecov.yml` には ASCII の文字だけを書き、コメントも書かない。Windows で動く Codecov の CLI がこのファイルを cp1252 として読み、日本語があると `UnicodeDecodeError` で止まるため。`tests/meta/encoding.Tests.ps1` が確かめる
  - PR（カバレッジを測らない）とタグの push（`release.yml` から呼ばれたとき）では送らない。Codecov の比較元になる main のカバレッジは、`nightly.yml` が送る

**`title.yml`**

PR と Issue のタイトルを `tools/check_commit_message.ps1 -Title` で確かめる。squash merge では PR のタイトルが main のコミットのタイトルになるため、main の履歴の形はここで決まる。

- PR（ジョブ `pr-title`）… 形が違えば失敗にする。ブランチ保護の必須のチェックにしてあり、失敗するとマージできない。必須のチェックは head のコミットごとに要るため、タイトルの編集だけでなく push でも動かす
- `pr-title` は `tools/check_compat_golden.ps1` も呼び、前の版との互換の見本（`tests/testdata/compat/`。[前の版との互換](../index-data/format.md#前の版との互換)）を `!` 無しで変える・消す PR を落とす
- Issue（ジョブ `issue-title`）… 作成は止められないため、形が違えば `.github/title_comment.md` の直し方を 1 回だけコメントする（1 行目の目印が付いたコメントが既にあれば書かない）
- タイトルは誰でも書ける信頼できない入力のため、式で `run` に埋め込まず環境変数で渡す
- 起動の速い ubuntu のランナーで `pwsh`（PowerShell 7）を使う。そのため `tools/check_commit_message.ps1` は 5.1 と 7 の両方で動くように書く
- Dependabot の PR も同じ形にする（`.github/dependabot.yml` の `commit-message`。`ci(deps): bump ...` `build(deps): bump ...`）

**`label.yml`（PR のラベルを自動で付ける）**

PR のタイトルの型から、リリースノートの分類（`.github/release.yml`）のラベルを `tools/apply_pr_labels.ps1` で付け外しする。型とラベルの対応は `tools/commit_message_rules.ps1` の `$typeRules` の 1 か所だけに書き、`check_commit_message.ps1` が出す型の一覧の説明もこの表から作る。

| 型 | ラベル |
|---|---|
| `feat`・`perf` | `enhancement` |
| `fix` | `bug` |
| `docs` | `documentation` |
| `refactor`・`test`・`style`・`build`・`ci`・`chore` | `internal` |
| `revert` | 自動では付けない（取り消した PR と同じラベルをメンテナが付ける） |
| `!` 付き（どの型でも） | 上に加えて `breaking` |

- **触るのは `enhancement`・`bug`・`documentation`・`internal`・`breaking` だけ。** ほかのラベル（`dependencies`・`perf-check`・`windows-*` など）は付けも外しもしない。型を変えたら古い型のラベルを外し、`!` を外したら `breaking` を外す。`revert` では型のラベルに触らず、`breaking` だけを決める
- **タイトルの形が違う・git が自動で作るタイトル（GitHub の取り消しの PR の `Revert "..."` など）では何もしない。** 形は `title.yml` の `pr-title` が止める
- **間違っていればメンテナが直す。** 動くのは PR の作成・reopen と、タイトルを変えたときだけ（`edited` のうち `github.event.changes.title` があるとき）。本文の編集では動かないので、直したラベルを戻さない。reopen ではタイトルの型どおりに付け直すため、メンテナが直したラベルが戻ることがある（そのときはもう一度直す）
- **付け外しの直前に、PR の今のラベルを読み直す**（`GET /repos/{owner}/{repo}/issues/{番号}/labels`）。イベントに載っているラベルはイベントの時点のもので、前の実行が付けたラベルを含まないため（たとえば `feat` で作ってすぐ `fix` に変えると、前の実行が付けた `enhancement` を見落として `bug` と両方が残る）
- **大文字・小文字を区別せずに比べる。** GitHub のラベルの名前は大文字・小文字を区別しないため。外すときは付いている名前のまま外す
- **外すラベルが既に無い（404）ときは、注意を出して続ける。** ほかの実行・メンテナが先に外したとき。それ以外の失敗は、ジョブを失敗にする
- **Dependabot の PR は外す。** Dependabot が `dependencies` を付ける（`build(deps)`・`ci(deps)` に `internal` を足さない）
- **必須チェックにしない。** ラベルはマージの可否に関係しない
- **`pull_request` で動かす。** `pull_request_target` は使わない。公開リポジトリでは GitHub が既定で止めるため、起動に失敗し、ラベルが付かない。許すにはリポジトリの設定（Actions の方針）を緩めることになる。どのワークフローも `pull_request_target` で動かさないことを、`tests/tools/apply_pr_labels.Tests.ps1` で確かめる
- **フォークの PR には付けない。** トークンが読み取りだけになり、ラベルを付けられないため、ジョブを飛ばす。フォークの PR のラベルはメンテナが付ける
- `label` ジョブは書き込みの権限を持つので、次を守る
  - PR のコードは取り出さず、動かさない。既定のブランチ（`github.event.repository.default_branch`）から `tools/apply_pr_labels.ps1`・`tools/commit_message_rules.ps1`・`tools/pr_labels_gh.ps1` だけを取り出す（`sparse-checkout`・`persist-credentials: false`）
  - タイトルは信頼できない入力のため、式で `run` に埋め込まず環境変数で渡す
  - ワークフロー全体の権限は `contents: read` だけにし、`pull-requests: write` は `label` ジョブだけに付ける
  - 読み書きは `gh api` で REST の issues のラベルの口（`GET`・`POST /repos/{owner}/{repo}/issues/{番号}/labels`・`DELETE .../labels/{名前}`）を呼ぶ（`tools/pr_labels_gh.ps1`）。トークンは `GITHUB_TOKEN`
- **道具（3 つのスクリプト）を変える PR では、その PR の実行で動くのは既定のブランチ（main）の版になる。** 道具は既定のブランチから取り出すため。変えた道具が効くのは main に入ってから。ワークフロー（`label.yml`）は PR の版で動く
- PR ごとに 1 本だけ動かす（`concurrency`。グループは `label-<番号>`）。動いている実行は取り消さず（`cancel-in-progress: false`）、終わってから次を動かす。待っている実行は、GitHub の決まりで最新の 1 本だけが残る。取り消すと、ラベルを付け終えたところで止まった実行の分が残るため（今のラベルを読み直すので、残っても次の実行が外すが、途中で止めないほうが分かりやすい）
- `GITHUB_TOKEN` で付けたラベルは、ほかのワークフローを起動しない（GitHub の決まり）。`perf-check.yml` の `labeled` も動かない
- 起動の速い ubuntu のランナーで `pwsh` を使う。そのため `tools/apply_pr_labels.ps1` も 5.1 と 7 の両方で動くように書く

**`gui.yml`（画面のスモークテスト）**

本物の画面（WPF）を windows ランナーで別のプロセスとして開き、UI オートメーションで、起動・タブ・検索・インデックスの追加から作成・ワークスペースの変更・閉じるまでを動かす（`tests/gui/*.Tests.ps1`、タグ `Gui`。何を動かすかは [画面のスモークテスト](gui-smoke.md)）。画面遷移を確かめるジョブは `gui-smoke` 1 つで、`.\tests\run.ps1 -Tag Gui` を流す。

- **`test.yml` には入れない。** `test.yml` は `release.yml` から呼ばれ、release は test を待つため、画面のテストが不安定なときにリリースまで止まる。別のワークフローにすれば `test` と並んで動き、`test` の時間も延びない
- **PR・main への push では動かさない。** 1 回に 12〜16 分かかるため、毎日 1 回 `nightly.yml` から呼ぶ（`workflow_call`）。PR で確かめたいときは、PR のブランチを選んで手で動かす（`workflow_dispatch`。`gui-repeat` も一緒に動くので、`repeat` を小さくする）
- **必須チェックにしない。** PR では動かないため
- 手で呼ぶときに入力 `native` を 1 にすると、`gui-smoke` と `gui-perf` の前に `scripts/native/build.ps1` で DLL をビルドして置き、「DLL あり」の画面（照合を C# の部品で行う）を流す。毎日の呼び出しは DLL なし
- `tests\run.ps1 -Ci` は使わない。カバレッジの下限を確かめるが、画面は別のプロセスで動くので計測できず、`Gui` だけを流すと下限を割るため
- 1 回に 16〜17 分ほどかかる（多くは S13 の場面。場面ごとの秒数は各場面の出力に出る）。`timeout-minutes` は 30。同じブランチに続けて push したときは、古い実行を取り消す（`concurrency`）
- 落ちたときの材料（画面の画像・写した先の `gui_error_log.txt`・`indexing_log.txt`・窓の一覧）は、成否にかかわらず成果物 `gui-smoke-results`（`work/test/gui/<場面>/`）として保存する
- **稀な落ち方の率は `gui-repeat` で測る。** `gui.yml` の `gui-repeat` は、画面を閉じる場面と起動失敗の記録のテスト（入力 `paths` の既定の 4 ファイル）を `repeat` 回（既定 50、上限 50）、5 本の matrix（`shard`）に分けて流す。1 本は `repeat / 5` 回で、`timeout-minutes` は 90。途中で落ちても続け、回ごとに「成功・終了コード 5・閉じない・記録の待ち切れ・そのほか」を数え、集計の job（`gui-repeat-summary`）が Summary に表で書く。落ちた回の材料は成果物 `gui-repeat-<shard>` に残る。手動（`workflow_dispatch`）のときだけ動き、毎日の `gui-smoke` は変えない（手動で呼ぶと `gui-smoke` も一緒に動く）。測っている間に push すると `concurrency` で取り消されるので、push しない
- **落ちたときの再実行は 1 回まで。** 2 回続けて同じ段階で落ちたら、偶然ではなく直すものとして扱う（画面の文言を変えたときは、探している文言のテストを直す）
- **画面のもっさりの場面は `gui-perf` で測る。** `.\tests\run.ps1 -Tag GuiPerf`（`tests/gui/sluggish.Tests.ps1`）を、5 本の matrix（`run`）で並べて流す（1 ジョブで 5 回は時間の上限を超えるため）。1 本の `timeout-minutes` は 60。合否の上限は置かず、場面ごとの JSON を成果物 `gui-perf-<回>` に残すだけで、落ちるのは機能の失敗だけ。集計の job（`gui-perf-summary`。ubuntu の `pwsh`）が `tools/perf/summarize_gui_perf.ps1` で、場面ごとの 5 回の最小〜最大と、5 つの操作の内訳の表を Summary に書く。毎日の呼び出しと手動の両方で動く。手動で入力 `perf_only` を 1 にすると、`gui-smoke`・`gui-repeat` を動かさずに計測だけを流す（直す PR は、そのブランチでこれを 1 回流す）
- **S6 も手元で流す。** 既定のワークスペースは環境変数 `TEBUNKO_DEFAULT_WORKSPACE` で差し替えた場所で画面を起動するため、利用者の既定のワークスペースには触れない
- ツールは `scripts/` を `$TestDrive` に写して起動し、設定ファイルもワークスペースも写した先に置く。作業ツリーの `setting.config`・`work\index`、`%LOCALAPPDATA%\tebunko`、`Documents\tebunko_ws` が、流す前後で変わらないことも各場面で確かめる

**`nightly.yml`（毎日 1 回のテスト）**

毎日 1 回（日本時間の 3:00。GitHub の混み具合で遅れることがある）と手動で、main で全部を流す。PR では変えたファイルに対応するテストしか流さないため、ほかのテストの失敗とカバレッジの下限割れをここで見つける。

- `check` … 前に成功した `nightly.yml` の実行のコミットと main が同じなら、流さない（Summary に書く）。手動のときは必ず流す
- `test` … `test.yml` を呼ぶ（全部のテスト・カバレッジの下限・Codecov への送信・全体の静的解析）。`test.yml` の `pr-comment` ジョブが `pull-requests: write` を求めるため、呼ぶ側でも許可する（`release.yml` と同じ）。秘密の値（`CODECOV_TOKEN`）は `secrets: inherit` で渡す
- `gui` … `gui.yml` を呼ぶ（画面のスモークテストと、画面のもっさりの場面の計測）。`test` と並んで動く。計測（`gui-perf`）は上限と比べないが、機能の失敗は `gui` の失敗になる
- `notify` … `test`・`gui` のどちらかが失敗したら、Discord に、どれが失敗したかと実行へのリンクを知らせる。Webhook の URL はリポジトリの Secrets の `DISCORD_WEBHOOK_URL` に置き、式で `run` に埋め込まず環境変数で渡す。無ければ知らせずに Summary に書く
- 同じ時に 2 つは動かさない（`concurrency`。取り消さずに待つ）

**`restricted.yml`（制限のある環境）**

AppLocker・WDAC の方針を入れた実行機で、C# の部品（DLL）を使うかの決め方（`resolveNativeCore` の理由）・照合の口を 1 回呼べるか・ステータスバーに出す文と、`tebunko.bat` の起動を確かめる（`tools/restricted_run.ps1`。確かめそのものは tebunko のフォルダから動かす `tools/restricted_probe.ps1`。AppLocker の方針の形は `tools/restricted_policy.ps1`）。結果は [高速化モジュールの導入](../../guide/native.md#制限のある環境applockerwdac) に書いた。

- **手で動かすだけ。必須チェックにしない。** 実行機の PC の方針を書き換えて戻さない。GitHub が用意する実行機はジョブごとに新しい VM で、終われば捨てられるので、後片付けは要らない。手元の PC では動かさない（作った利用者・AppLocker の強制・WDAC の方針が残るため。`tools/restricted_run.ps1`・`tools/restricted_mdm.ps1` は、`GITHUB_ACTIONS` が `true` でなければ止まる）
- **場面ごとに 1 ジョブ**（`matrix` の `scenario`）。AppLocker の場面（DLL の規則で止める・スクリプトの規則で制限言語モード・パスで許可・ハッシュで許可）は Windows Server 2022 と 2025 の両方、WDAC の場面（DLL のフォルダを拒む・tebunko を拒まない）は 2025 だけで流す（再起動せずに方針を入れる `CiTool.exe` が 2025 から）
- **方針の外は全部許す。** 確かめに使う置き場（`C:\restricted`）と、スクリプトでは利用者のフォルダ（`C:\Users`。`%TEMP%` を含む）だけを許可から外す。実行機そのもの（エージェント・手順のスクリプト）を止めないため。`%TEMP%` を外すので、`-Command` で起動した PowerShell はふつうの PC と同じく制限言語モードになる
- **AppLocker は MDM の WMI ブリッジからも入れる。** `Set-AppLockerPolicy` だけでは、実行機で方針が強制されなかった（Application Identity サービスと AppLocker のフィルタを起こしても、変換された方針のファイルが `System32\AppLocker` にできない）。同じ方針を AppLocker CSP の WMI ブリッジ（`root\cimv2\mdm\dmmap`）から SYSTEM のタスクで入れると強制された（`tools/restricted_mdm.ps1`）
- **確かめは新しい利用者で動かす。** 方針を入れた後に、作った利用者（Administrators に入れるが、タスクは昇格しない）のタスクとして、新しいログオンで動かす。手順は `shell: cmd` から `-File` で起動する（`shell: powershell` は run を `-Command` で読み込むので、制限言語モードで止まる）
- **効いたかを先に確かめる。** `-Command` の PowerShell が制限言語モードになるか、許可していない置き場に写した Windows の DLL を `rundll32.exe` が読めないか（イベント 8004・3077）を見てから、場面の見込みと比べる。見込みと違えば失敗にする
- 確かめの PowerShell は `-Command` の `&` で呼ぶ。`-Command` の PowerShell が制限言語モードのとき、`-File` で許可したスクリプトを起動すると「別の言語モードで定義された」として止まるため
- 結果は Summary と成果物 `restricted-<OS>-<場面>`（`result.md`・確かめの JSON・入れた方針・`CiTool` の一覧）に残す

**結果を PR のコメントに書く（`pr-comment` ジョブ）**

test・title・docs・codeql・perf-check の 5 つのワークフローは、どれも自分の確認のジョブに続けて `pr-comment` ジョブを持つ。共有の複合アクション `.github/actions/pr-comment`（中身は `tools/pr_checks_comment.ps1` を呼ぶだけ）を使い、**そのワークフロー自身の結果**（成功・失敗・取り消し・スキップ）と実行へのリンクを PR のコメントに書く・書き換える。結果を 1 つのコメントにまとめる集約ワークフローは無い。個別のワークフローをやり直しても、そのワークフロー自身のコメントだけが書き換わる。

- **`pull_request_target` は使わない。** `pr-comment` ジョブは、ほかのジョブと同じ `pull_request` のワークフロー実行の中にある。PR のコードを動かすジョブ（`test`・`build` など）とは分け、複合アクションを呼ぶ前に、既定のブランチ（`github.event.repository.default_branch`）の内容で `tools/pr_checks_comment.ps1` と `.github/actions/pr-comment/` だけを改めて checkout する。ローカルの複合アクションは、呼ぶ時点で作業ツリーに置かれている内容で動くため、PR のブランチの内容のままにしておくと、PR で書き換えた道具・アクションが `pull-requests: write` の権限で動いてしまう。これを避けるための守りで、効く範囲は限られる（フォークの PR のトークンはそもそも読み取りだけで、同じリポジトリのブランチからの PR はワークフローの YAML 自体を書き換えられるため）。権限をジョブ単位に絞ることなどと重ねた多重の守りの 1 つ
- **この道具・複合アクションを変える PR では、その PR の CI で動くのは既定のブランチ（main）の版になる。** 新しく作った PR では main にまだ無いため `pr-comment` ジョブが「Can't find 'action.yml'」で失敗する（必須チェックではないのでマージは止まらない）。入力を足したときも、main に入るまでその PR の CI では効かない
- **`pull-requests: write` は `pr-comment` ジョブだけに付ける。** ワークフロー全体には広げず、ほかのジョブ・ステップは今までどおり読み取りだけにする
- **フォークの PR では書けないことがある。** `pull_request` イベントはフォークからの PR では読み取り専用のトークンになり、コメントの作成・書き換えが 403 になる。`tools/pr_checks_comment.ps1` はこれを例外にせず、警告を出すだけでジョブを失敗にしない。結果は常に（書けたかどうかに関わらず）Actions の Summary に書くため、フォークの PR でも結果は見える
- **PR の番号は `github.event.pull_request.number` からそのまま取る。** `pull_request` イベントの中で動くため、`workflow_run` のときのように head の SHA から開いている PR を探し直す必要が無い
- **書き換えるコメントは、作者が `github-actions[bot]` で、1 行目がそのワークフロー専用の目印（`<!-- pr-check:<id> -->`。`id` は `test`・`title`・`docs`・`codeql`・`perf-check`）のものだけ。** 無ければ新しく書く。目印がワークフローごとに違うため、ほかのワークフローが書いたコメントは書き換えない
- **perf-check は `search`・`ingest` の 2 つのジョブの結果をまとめる。** カンマ区切りで両方の結果を渡し、悪いほうの結果（`failure` > `cancelled` > `skipped` > `success`）を 1 件のコメントにする。数字（検索・pack の作成・取り込みの速さ）はここに書き写さず、ジョブの Summary で見る
- **perf-check は、`search`・`ingest` の両方がスキップのとき（`perf-check` のラベルが無いとき・`perf-check` 以外のラベルを付けて起動した実行）は書かない。** 書くのは、どちらかが動いたときだけ。書くと前の結果（失敗など）が「スキップ」に書き換わるため。ラベルを外したあとは、前の結果のコメントが残る（対象のコミットで見分ける）
- **`pr-comment` ジョブの条件は `!cancelled()`。** 取り消された実行はコメントを書き換えない（古い実行が新しい結果を消さないため）。前段のジョブが失敗・スキップのときは書く（perf-check の両方スキップを除く）
- **`title.yml` は PR・Issue ごとに 1 本だけ動かす（`concurrency`。グループは `title-<番号>`）。** PR は `cancel-in-progress: true` で、続けて編集・push すると、動いている古い実行を取り消して最新の実行がすぐ動く（古い実行の `pr-comment` の終わりまで待たない。取り消された実行はコメントを書かない。head に「取り消し」の `pr-title` が一時的に見えることがある）。Issue は `cancel-in-progress: false` で、`opened` と `edited` が同時に動いてコメントが 2 件できるのを防ぐ（実行中のものは取り消さず、待ちに入れるのは 1 本だけ）
- **コメントには、PR の head のコミットを短い形で添える。** 遅れて終わった古い実行が新しい結果を上書きしたときに見分けるため
- **Dependabot の PR にはコメントしない。** PR の作者（`github.event.pull_request.user.login`）が `dependabot[bot]` の実行は対象から外す
- `release.yml` は `test.yml` を `workflow_call` で呼ぶ。呼ばれる側の `pr-comment` ジョブが `pull-requests: write` を求めるため、呼ぶ側の `test` ジョブにも同じ許可を付けてある（足りないと、ワークフローが不正として起動せず、タグを打っても release が動かない）。タグの push では `pr-comment` 自体はスキップされる
- 手元・CI 上からの確かめ方は `-DryRun`（`gh` を呼ばず、組み立てたコメントの本文だけを標準出力に出す）

**`codeql.yml`・`scorecard.yml`（サプライチェーンの安全性）**

CodeQL（`analyze`）は main の必須チェックで、指摘があるとマージできない。Scorecard は採点するだけで、マージは止めない。

- `codeql.yml` … GitHub Actions のワークフローを CodeQL で解析し、Security タブ（Code scanning）に載せる。信頼できない入力を `run` に埋め込む書き方などを見つける。PowerShell は CodeQL の対象外のため、スクリプトは上の PSScriptAnalyzer が受け持つ
- `scorecard.yml` … [OpenSSF Scorecard](https://scorecard.dev/viewer/?uri=github.com/hsgwa/tebunko) で採点し、結果を Code scanning と README のバッジに載せる
  - Scorecard はリポジトリを Linux で展開する。名前が UTF-8 で 255 バイト（日本語で 85 字）を超えるファイルがあると展開できず、ほとんどの項目が採点できなくなる。そのため `tools/check_commit.ps1` がこの長さを超える名前を止める

**`release.yml`（配布物の公開）**

```mermaid
sequenceDiagram
    actor M as メンテナ
    participant GH as GitHub
    participant W as release.yml

    M->>GH: git push origin v<タグ>
    GH->>W: guard: check_release_tag.ps1
    W->>W: test.yml と同じ検査・テスト
    W->>W: new_release_package.ps1（zip）・new_installer.ps1（インストーラー）
    W->>W: check_release_package.ps1 で中身を確認
    W->>W: Sigstore で来歴に署名
    W->>GH: GitHub Release に zip・インストーラー・カタログ・SBOM・署名を載せる
```

`v` で始まるタグを push すると動く。最初の `guard` が `tools/check_release_tag.ps1` で、タグが `v<メジャー>.<マイナー>.<パッチ>` の形（大文字の `V`・全角の数字・0 始まり・`-rc1` などの接尾辞は不可）で、指すコミットが `origin/main` の履歴にあることを確かめる（満たさないタグからは、テストにも公開にも進まない）。続けて `test.yml` と同じ検査・テストを通したうえで、`tools/new_release_package.ps1` で配布 zip（`tebunko-<タグ>.zip`）を、`tools/new_installer.ps1` でインストーラー（`tebunko-setup-<タグ>.exe`）を作って GitHub Release に載せる。

- zip にはツール本体（`tebunko.bat`・`scripts/`。`scripts/` には、入れるソースからビルドした高速化モジュールの DLL を足す）と `README.md`・`LICENSE`・`VERSION.txt`（版とコミットの記録）だけを入れる。README の相対リンクと画像は、その版の GitHub の URL に書き換える。カタログ（`tebunko.cat`）・ハッシュ一覧（`SHA256SUMS.txt`）・部品表（`sbom.cdx.json`。配布物を作るたびに zip の中身から作る）は zip と並べてリリースに載せ（[安全性の要約](../../safety/index.md) の [配布物の完全性（カタログ・ハッシュ一覧・来歴の署名）](../../safety/scans.md#配布物の完全性カタログハッシュ一覧来歴の署名)）、SECURITY は README とリリースの説明からリンクする。zip 自体の SHA256 はリリースの説明に書く（同 [複数エンジンでの検査: VirusTotal（外部へファイルを送信する）](../../safety/scans.md#複数エンジンでの検査-virustotal外部へファイルを送信する) の VirusTotal での照会用）
- 配布物を作った後、来歴に署名する前に、`tools/check_release_package.ps1` が zip の中身（ファイルの過不足・dot-source の先・構文・カタログ・ハッシュ一覧・部品表・`VERSION.txt`・高速化モジュールの DLL）を確かめる。DLL は、zip のソースからビルドし直してバイト単位で比べる。インストーラーに入れる `scripts\` も、zip と同じかを比べる。通らなければ、署名も公開も行わない。公開する zip は変更の無い作業ツリーで作る（CI の checkout はそうなっている）
- インストーラーは Inno Setup 7 で作る（6.7.1 は、Program Files に入れたものを消すとアンインストーラーが残ったため 7.1.0 にした）。Inno Setup は版を固定して公式のリリースから取り、SHA256 を確かめてから、持ち運び版（レジストリに書かない）でランナーの一時フォルダに入れる（`tools/install_inno_setup.ps1`。日本語のメッセージが要るため、`shell: powershell` の `run` から呼ぶ tools の側に置く。上の「ASCII だけで書く」）。版を上げるときは `release.yml` の URL と SHA256 を一緒に直す（Dependabot の対象外）。インストーラーの SHA256 もリリースの説明に書く
- zip とインストーラーのビルドの来歴を Sigstore で署名して GitHub に登録し、署名の bundle（`tebunko-<タグ>.zip.sigstore.json`・`tebunko-setup-<タグ>.exe.sigstore.json`）もリリースに載せる。カタログ・ハッシュ一覧・部品表の来歴も 1 つの bundle（`tebunko-<タグ>.release-files.sigstore.json`）にして載せる（同 [配布物の完全性（カタログ・ハッシュ一覧・来歴の署名）](../../safety/scans.md#配布物の完全性カタログハッシュ一覧来歴の署名)）
- リリースノートは GitHub が PR から作り、`.github/release.yml` で PR のラベルごとに分ける
- 版の付け方とリリースの時機は AGENTS.md の「リリース」に従う。タグは main のコミットに付ける
- **タグを打たずに手動（`workflow_dispatch`）でも起動できる。** 配布物を作る・検査するところまでは同じに動かすが、`guard` のタグの形の確認と、来歴への署名・GitHub Release への公開は行わない（起動したブランチの名は版の形にならないため）。代わりに、作った zip・インストーラー・カタログ・ハッシュ一覧・部品表を artifact `release-dry-run-<実行の番号>`（保存期間 14 日）に置く。`new_release_package.ps1`・`new_installer.ps1` は `-Version`（ここではブランチ名）を `^[A-Za-z0-9._-]+$` で確かめるため、`/` を含むブランチ（`dependabot/...` など）からは起動できない

  ```
  gh workflow run release.yml --ref <試すブランチ（/ を含まないもの）>
  ```

```
git tag v0.1.0 origin/main
git push origin v0.1.0
```

**`docs.yml`（設計書のサイト）**

設計書（`docs/`）は [MkDocs](https://www.mkdocs.org/)（テーマは Material for MkDocs）で Web サイトにし、main で `docs/`・`tools/mkdocs/` が変わるたびに [GitHub Pages](https://hsgwa.github.io/tebunko/) に公開する。

- 設定は `tools/mkdocs/mkdocs.yml`。サイトはどれもリポジトリの直下で `mkdocs build --strict -f tools/mkdocs/mkdocs.yml` を実行して作る。リンク先のファイルや見出し（アンカー）が無いと失敗する。`docs/` の外の Markdown と、`docs/` から外へのリンクはここでは調べないため、`tests/meta/` の `links`（[テストの実行](run.md)）が調べる
- サイトを作るジョブ（チェックの名前は `docs`）は main の必須チェックにしている。必須のチェックはワークフローが動かないと待ったままになるため、PR では変えたファイルで絞らず、どの PR でもサイトを作る
- GitHub Pages は `gh-pages` ブランチの内容をそのまま公開する。main のサイトはその直下に置く
- `docs/`・`tools/mkdocs/` を変えた PR では（変えたかどうかは `changes` のジョブが PR のファイルの一覧で調べる）、サイトのプレビューを `gh-pages` の `pr-preview/pr-<PR の番号>/` に置き、URL を PR にコメントする（`rossjrw/pr-preview-action`）。push のたびに更新し、PR を閉じたら消す。fork からの PR ではプレビューを作らず、サイトを作れることだけを確かめる
- サイトを作るジョブは PR のコード（`tools/mkdocs/hooks.py`）を動かすため、読み取りの権限だけで動かす。`gh-pages` への書き込みと PR へのコメントは、作ったサイトを受け取るだけの別のジョブ（`publish`）で行う
- アンカーは GitHub と同じ形（日本語を残し、記号を除き、英字を小文字にする）で作る（`tools/mkdocs/mkdocs.yml` の `toc.slugify`）。`docs/` の中のリンクは GitHub で読めるように書けば、サイトでもそのまま飛べる
- GitHub で読むときとの違いは `tools/mkdocs/hooks.py` で埋める。先頭ページは `docs/index.md`（`tools/mkdocs/overrides/home.html` で組み立てる）。`docs/` の外（`../.github/SECURITY.md` など）へのリンクは GitHub 上のファイルへのリンクに書き換える
- 使うパッケージは `tools/mkdocs/requirements.txt` に版とハッシュで固定し、`pip install --require-hashes` で入れる。更新は Dependabot が PR を出す。サイトを作るときだけに使い、配布物には含めない
- サイトを見る人のブラウザーが第三者のサーバーへ通信しないようにする。フォントは Google Fonts を使わず OS のもので表示する（`theme.font: false`）。Mermaid は Material テーマが既定では unpkg から読み込むため、`extra_javascript` で版を固定して先に読み込ませ、`privacy` プラグインがビルドのときに取り込んでサイトに同梱する（取り込んだファイルは `work/cache/privacy/` に置く）。Mermaid の版は、Material テーマが読み込む版（`mermaid@11`）に合わせる
- 手元で見るときは次のとおり（生成物は `work/site/`）

```
.\tools\setup_dev.ps1    # work/mkdocs-venv を作り、requirements.txt を入れる（1 回）
work\mkdocs-venv\Scripts\mkdocs serve -f tools/mkdocs/mkdocs.yml
```

`tools/setup_dev.ps1` は上の `pip install --require-hashes -r tools/mkdocs/requirements.txt` を `work/mkdocs-venv` の中で行う。

## まだ決めていないこと

カバレッジ（下限 90.0・判断層 95%）は、「DLL あり」の run だけで測っている（`run.ps1 -Ci`）。「DLL なし」だけで数えると、DLL があるときだけ通る PowerShell のコード（要求のオブジェクトを作る所・`native.ps1` の読み込みの分岐）が数えられず、下限を押し下げる。DLL を使わないときの PowerShell の道は、同じ run の中で、切り替え（`setNativeCoreEnabled $false`）と DLL を使わない条件のテストで通す。C# のコードはカバレッジに数えられない。

| 決めること | 選択肢と良し悪し |
|---|---|
| カバレッジを 2 つの run（DLL あり・なし）で合わせる方法 | 今の形: 「DLL あり」の run だけで測る（道具が増えない。PowerShell の道は同じ run の切り替えで通す）。ほかの案: 2 つの run の行ごとの実行回数を合わせて下限を見る（合わせる道具とジョブが増える） |
