# テストの実行

扱うこと: テストの置き場所、タグ（`Unit`・`Io`・`Meta`・`Office`・`Slow`・`Manual`）と実行のしかた、カバレッジの下限。扱わないこと: CI のワークフローそのもの（[CI](ci.md)）。先に読むページ: [テスト](index.md)。

```mermaid
flowchart LR
    tag["タグ<br>Unit・Io・Meta・Office・Slow・Manual"] --> local["手元<br>.\tests\run.ps1"]
    tag --> hook["pre-commit フック<br>run_commit_tests.ps1（対応するテストだけ）"]
    tag --> ci["CI（test.yml）<br>run.ps1 -Ci（既定 + カバレッジ）"]
```

テストは `scripts/` と同じ構成に並べる。どのモジュールのテストがどこにあるか、たどらなくても分かるようにするため。

| フォルダ | 内容 |
|---|---|
| `tests/helpers/` | 共通の準備（`load.ps1`。`$here`・`${scriptsDir}`・`${testDataDir}` を決めて `tebunko/lib.ps1` を読み込む）とテスト用の TSV 作成（`tsv.ps1`）・一時の git リポジトリの作成とその守り（`git_repo.ps1`） |
| `tests/shared/core/` | `fs`・`text`・`folder`・`worker_pool`・`data_dir` |
| `tests/shared/office/` | `office_process`・`office_reader`・`office_embedded`・`office_app` |
| `tests/shared/ui/` | 画面の型（`types`） |
| `tests/tebunko/core/` | `settings`（`setting.config`）・`workspace`・`status_file`・`source_name` |
| `tests/tebunko/index/` | `index_name`・`index_store`・`content_index_format`・`gram_index`・`gram_index_store` |
| `tests/tebunko/indexer/` | `indexer_state`・`indexer_decide`・`indexer_plan`・`extract_office`・`index_migrate`・`indexing_session`、起動口の通しのテスト（`indexer`） |
| `tests/tebunko/search/` | `search_query`・`search_run`・`content_index_search`・`search_service`・`source_map`・2-gram の索引で絞る（`search_gram`・`gram_search`） |
| `tests/tebunko/ui/` | 画面の判断層（`index\index_*_view`・`indexing_view`・`search\*_view`・`preview_view`・`settings\settings_view`）と、`$ui` を偽物にした画面の部品（`result_list`・`open_source`・`preview`・`index_tree`）・型（`search\result_types`・`search\target_types`・`index\index_types`） |
| `tests/gui/` | 画面のスモークテスト（`gui_helpers`＝共通の関数、`smoke`・`index`・`search`・`settings`・`leftover`・`leftover_real`＝場面。タグ `Gui`。[画面のスモークテスト](gui-smoke.md)）。`sluggish` は画面のもっさりの場面の計測（タグ `GuiPerf`。[画面のもっさりの場面](gui-smoke.md#画面のもっさりの場面)） |
| `tests/tools/` | 開発用の道具（`run_isolated`・`check_commit_message`・`apply_pr_labels`・`check_signoff`・`check_release_tag`・`check_markdown_links`・`measure_perf`・`run_commit_tests`・`pr_checks_comment`・`git_repo`） |
| `tests/meta/` | 構成を守るテスト（`structure`・`encoding`・`layers`・`links`・`runner`・`classes`・`test_isolation`）と設計の決まりの検査（`function_size`・`error_messages`・`gui_structure`）と安全性の検査（`safety`・`installer`） |
| `tests/testdata/` | 手動の結合テスト用のデータ（[結合テスト（手動）](index.md#結合テスト手動)）と、その生成（`make_testdata.ps1`）・個人情報の除去（`scrub_personal`） |

## 既定のワークスペースを守る

テストと実機の確かめは、利用者の既定のワークスペース（`%USERPROFILE%\Documents\tebunko_ws`）に書かない。既定のワークスペースは環境変数 `TEBUNKO_DEFAULT_WORKSPACE` で差し替えられる（`getDefaultWorkDir`。絶対パスだけ。引数の `profileDir` を明示したときは使わない）。この変数は子のプロセス（画面・`indexer.ps1`・単一 .ps1 版）にも引き継がれる。

| 守り | 内容 |
|---|---|
| `tests/run.ps1` | Pester の前に使い捨てのフォルダを作って変数に入れる。入れた場所が既定のワークスペースの場所と同じかその下なら、流さずに止まる。流す前後で既定のワークスペースの名前・大きさ・更新時刻（中身は読まない）を比べ、違えば失敗にする（どのタグでも） |
| `tests/helpers/load.ps1` | `lib.ps1` を読む前に、変数が空なら使い捨てを入れる（`Invoke-Pester` を直接流したとき）。`initWorkspace` のあとで、決まったワークスペースが利用者の既定のワークスペースでないことと、使い捨ての中であること（`assertWorkspaceIsolated`。設定ファイルの `workspaceFolder` が外を指すと止まる）を確かめる |
| `tests/gui/gui_helpers.ps1` | 画面の起動の前に、差し替えた既定の場所が利用者の既定のワークスペースでないことを確かめ、画面のプロセスにだけ変数を渡す。前後の写しに既定のワークスペースを含める |
| `runIndexer`（`tests/helpers/indexer.ps1`） | `indexer.ps1` を動かす前に、取り込みの出力先が使い捨ての中であることを確かめる |
| `tools/capture_screens.ps1` | 撮る前に使い捨てを入れ、撮り終えたあとで既定のワークスペースの前後を比べる |
| `tools/measure_perf.ps1`・`tools/perf/measure_ingest.ps1`・`tools/perf/measure_search.ps1`・`tools/convert_to_content_index.ps1` | `lib.ps1` を読む前に使い捨てを入れ、終わりに既定のワークスペースの前後を比べて、違いがあれば失敗にする。書き込み先の引数（`-Work`・`-Out`・`-Dest`）が既定のワークスペースの中か上なら、書く前に止める（`assertToolPathsNotRealWorkspace`） |
| `tools/make_index_golden.ps1` | `lib.ps1` を読まないので差し替えは入れず、`-WorkspaceDir`・`-ExportZip`・`-SampleDir` が既定のワークスペースの中か上なら、書く前に止める |
| `tests/meta/test_isolation.Tests.ps1` | 上の仕組みが残っていること（性能・変換・見本作りの道具の守りの順を含む）、`initWorkspace` や `workspaceFolder = ""` を差し替えずに使う書き方が決まったファイルの外に無いことを確かめる |

実機で画面や取り込みを確かめるときは `tools/run_isolated.ps1` を通す。`%TEMP%` の下の新しいフォルダに `scripts\` と `tebunko.bat` の写し・`setting.config`（`-Settings` で指定）・使い捨てのワークスペースを作り、起動の前に設定ファイルの場所と `work` の場所が使い捨ての中であることを確かめてから起動する（外を指していれば起動しない）。画面を自動で確かめるときは `-WaitSeconds <秒>` で待つ秒数を指定する（過ぎても生きていれば、起動した PID とその子だけを止める。待つ前に 0 以外で終わると終了コード 1）。終わったら、既定のワークスペースと、リポジトリの `setting.config`・`work\` の前後を比べる（リポジトリの `work\test\` は、テストが正規に書く場所なので前後の比べから除く。`work\testing\` など別名は除かない。見張る `work` の場所はテスト用の `-RealWorkRoot` で差し替えられる）。違いがあれば一覧を出して終了コード 1 にする。共通の関数は `tools/isolation/isolation_common.ps1`。

前後の比べは、このプロセスの外が既定のワークスペースに書いた場合（利用者自身の操作・別の作業ツリーのテスト）も失敗にする。失敗したときは、一覧（名前・大きさ・更新時刻）の更新時刻を手がかりに、何が書いたかを確かめる。

守りの限界: 既定のワークスペースの場所との同じ・下かどうかは、パスの文字で比べる。8.3 形式の短い名前・ジャンクション・`subst` で既定のワークスペースを指す場所は、事前の確かめでは見つけられない（流したあとの前後の比べが、書かれたことを見つける）。前後の比べはフォルダの更新時刻を比べないので、比べの間に作られて消えたもの（跡が残らないもの）は見つけられない。また `tools/perf/` のうち上の表に無い道具（`measure_index`・`measure_typing`・`measure_preview`・`measure_export`・`measure_xlsx` など）は、単独で動かしたときの守りが無い（`measure_perf.ps1` の子として動くときは、親が入れた差し替えを引き継ぐ）。`lib.ps1` を読む `tools/` の道具は、守りを持つ一覧か除外の一覧（理由つき）のどちらかに載せる（`tests/meta/test_isolation.Tests.ps1` が、載っていない道具を見つけて落ちる）。

入力と期待値だけが違うテストは、`-TestCases` の 1 つの `It` にまとめる（例: `tests/tebunko/ui/search/result_types.Tests.ps1` の `HitRow.MatchesFileName`）。表は `It` の中にそのまま書き、計算で作らない。キーには `input`・`args`・`_`・`Matches` など PowerShell の自動変数の名前を使わない。各行に `name` を持たせ、`It "<name>"` で失敗した行が分かるようにする。表の中で変数（`$stateDone` など）を使うときは、`BeforeDiscovery` で用意する（表はテストを探す段階で作られ、`BeforeAll` より先に評価されるため）。

Pester 5 はテストを「探す段階」と「流す段階」に分けて動かす。探す段階では `Describe` の中身がそのまま実行され、`BeforeAll` の中身は流す段階まで実行されない。そのため次のように書く。

- ファイルの先頭の読み込み（`. "$PSScriptRoot\..\helpers\load.ps1"`・`Add-Type`）と、テスト用の関数・偽物のオブジェクトは、いちばん外の `BeforeAll { }` に書く。
- スクリプト（クラスの型のファイルを含む）は `load.ps1` の後に読み込む。クラスのオブジェクトは `load.ps1` の呼び出しをまたいで持ち越さない（`BeforeDiscovery` で作ったクラスのオブジェクトを `-TestCases` で型付きの引数に渡す・クラスのオブジェクトを作った後で同じファイルで `load.ps1` をもう一度呼ぶ、はしない）。理由は下の「[解析結果の置き場](#解析結果の置き場)」。
- `Describe` の準備（`$TestDrive` へのファイル作成・変数・`Mock`）は、その `Describe` の `BeforeAll` / `BeforeEach` に書く。探す段階では `$TestDrive` が空のため、`Describe` の中に直接書くとドライブ直下を指してしまう。
- `Mock` はそれを書いたブロック（`It`・`Describe`）の中だけで効く。呼ばれたかは `Should -Invoke` で確かめる。
- テストが自分で起こしたプロセスの後始末は、`tests/helpers/process.ps1` の `stopStartedProcess`（止める）・`waitProcessIdExit`（待つだけ）を使う。`HasExited` を見てから `Stop-Process`・`.Kill()` を呼ぶ書き方は、自分で終わるプロセスと競合して揺れる。ここ以外の `Stop-Process`・`Wait-Process`・`.Kill()`・名前で止める形は `tests/meta/test_process_cleanup.Tests.ps1` が落とす。

`tests/meta/` は、直し忘れると気づきにくい決まりごとを機械的に確かめる。

| テスト | 確かめること |
|---|---|
| `structure` | `$rootDir` などのパス定義、全 `.ps1` の構文、`ui/` のスクリプトで `$PSScriptRoot` を使わない、`gui.ps1` が指すインデクサのファイルがある、XAML が XML として読める・`gui.ps1` が使う `x:Name` がある、型を読み込む順で継承が解決できる |
| `encoding` | 全 `.ps1`・`.xaml` が BOM 付き UTF-8 で、改行が CRLF。`scripts/` の `.ps1`・`.xaml`・`.txt` が CP932 で表せる（PR とコミット前は `tools/check_commit.ps1` が止める）。`.github/codecov.yml` が ASCII の文字だけ |
| `layers` | `shared/` にツールの名前が出てこない、ツール同士が互いを読み込まない、起動口からたどれない `.ps1` が無い、判断層（`text.ps1`・`index_name.ps1`・`source_name.ps1`・`search_query.ps1`・`indexer_decide.ps1`・`*_view.ps1`）に画面への依存が無い |
| `links` | git で管理している全 `.md` の相対リンク（画像・参照リンクの定義・HTML の `href`/`src` を含む）の先のファイルがあり（大文字・小文字も区別する）、`.md` のアンカーの見出しがある（`tools/check_markdown_links.ps1`。外部の URL は調べない） |
| `function_size` | `scripts/` の関数・メソッドが 80 行・入れ子 4 段以内か、許可の一覧（理由つき）にあること。許可の一覧の上限を超えて長くしていないこと（[設計の決まりの検査](unit-checks.md#設計の決まりの検査)） |
| `error_messages` | 利用者に出すエラー・警告の文言（`throw`・`writeIndexerLog` の Yellow・Red・`describeIngestError`）が、設計書の一覧（エラーメッセージ一覧・ログの警告・お知らせ一覧・置き場の安全確認のエラー・画面に出すメッセージの一覧）にあるか、除外の一覧（理由つき）にあること（[設計の決まりの検査](unit-checks.md#設計の決まりの検査)） |
| `runner` | `tests/run.ps1` が、実行したテストが 0 件なら失敗にすること、`powershell.exe -File` で渡したカンマ区切りのタグを分けて受け取ること、`Gui` を既定では流さず `-Tag Gui` と `-All` では流すこと、`GuiPerf` を既定・`-All`・`-Tag Gui` では流さず `-Tag GuiPerf` でだけ流すこと |
| `safety` | 危険な処理を使っていない、Office をマクロ無効・読み取り専用で開く、原本を書き換えない、書き込み先が `work` 配下だけ（`%TEMP%` は前の版が残した作業フォルダの片付けだけ。`%LOCALAPPDATA%\tebunko` には書かない）、PSScriptAnalyzer の指摘が 0 件、審査用の資料がそろっている（[単体テスト（検査と道具）](unit-checks.md)、[安全性の要約](../../safety/index.md)） |
| `test_process_cleanup` | `tests/` の中の `Stop-Process`・`Wait-Process`・`.Kill()`・名前で止める形が、`tests/helpers/process.ps1` の外に無い（例外は `run_isolated` の木ごと止める `taskkill /PID … /T` の 1 件） |

## 解析結果の置き場

Windows PowerShell 5.1 は、読み込んだスクリプトの解析結果を、ファイルのパスと中身ごとに置き場に取っておく。置き場の解析結果は、中の型の名前（`[HitRow]` など）を一度解決すると、その型を持ち続ける。クラスを定義するファイルは、解析し直すと同じ名前の別の型を作る。

置き場は 1024 件を超えると全部捨てられる。1 つのプロセスで全部を流すと、クラスのファイル（`result_types.ps1`）だけが解析し直されて別の型になり、置き場に残った使う側（`result_list_view.ps1` の `[HitRow]$row`）と食い違って `Cannot convert "HitRow" to "HitRow"` で落ちることがある。どこで捨てられるかはテストの数と順で変わる。

そのため `tests/helpers/load.ps1` は、最初に置き場を空にし、そのテストのファイルで読み込むものをすべて解析し直させる（公開されていない `ScriptBlock.ClearScriptBlockCache` をリフレクションで呼ぶ。見つかることは `tests/helpers/load.Tests.ps1` が確かめる）。`load.ps1` を使わずにクラスのファイルを読むテスト（`measure_perf`・`xlsx_perf_data`・`shell`・`splash`）は、置き場が溢れなくなることで守られている。製品は型のファイルを 1 回だけ読み込むので、この問題は起きない。

| 制約・負担 | 内容 |
|---|---|
| クラスのオブジェクトを持ち越さない | `load.ps1` を呼ぶたびに型が作り直され、前の呼び出しで作ったオブジェクトは別の型になる。`BeforeDiscovery` で作ったクラスのオブジェクトを `-TestCases` で型付きの引数に渡す・クラスのオブジェクトを作った後で同じファイルで `load.ps1` をもう一度呼ぶ、はしない |
| 読み込みの時間 | 呼ぶたびに全部を解析し直すので、1 回あたり 0.47 秒が 1.1〜1.3 秒ほどになる。全部を流すと 2〜3 分増の見込み（CI の時間は、揺れの中で差が見えない） |
| メモリ | 作り直した型の動的アセンブリはプロセスに残る。180 回で 12 個が 745 個、プライベートメモリは 139MB が 597MB ほどになる |

## タグと実行

`Describe` にタグを付け、実行するものを選べるようにする。

| タグ | 内容 | 外部ソフト | 既定で実行 |
|---|---|---|---|
| `Unit` | ファイルに触らないもの（判断層、画面の部品を偽物にしたもの） | 不要 | する |
| `Io` | ファイルの読み書き（`$TestDrive` の中で完結する）。合成の .xlsx の試験ブックの山を読むものは、`tools/fetch_xlsx_corpus.ps1` で取ってきた山を読む（無い手元ではその分を飛ばす。[.xlsx の試験ブックの山](xlsx-corpus.md)） | 不要 | する |
| `Meta` | 構成を守るテスト・安全性の検査 | 不要（PSScriptAnalyzer があれば静的解析も行う） | する |
| `Office` | Excel・Word・PowerPoint の COM を実際に動かすもの（`indexer.Tests.ps1` の「利用者のPowerPointが起動している場合」と、`indexer_office.Tests.ps1` の `indexer.ps1` の通し・本文インデックスの全文の比べ、`xlsx_answers.Tests.ps1` の試験ブックと Excel の答えの比べ。ほかは `Mock` で確かめる。`.\tests\run.ps1 -Tag Office -Path tests\tebunko\indexer\indexer_office.Tests.ps1`） | 必要 | しない（`-All` で実行） |
| `Gui` | 本物の画面（`scripts/tebunko/gui.ps1`）を別のプロセスで開いて UI オートメーションで操作するもの（`tests/gui/`。[画面のスモークテスト](gui-smoke.md)） | 不要（Windows の画面が要る。ランナーの Windows で動く） | しない（`-Tag Gui`・`-All` で実行。CI は `gui.yml`） |
| `GuiPerf` | 画面のもっさりの場面の計測（`tests/gui/sluggish.Tests.ps1`。[画面のもっさりの場面](gui-smoke.md#画面のもっさりの場面)）。合否の上限は置かず、値を残すだけ | 不要（Windows の画面が要る） | しない（`-All` でも実行しない。CI の `gui.yml` の `gui-perf` が `-Tag GuiPerf` で流す） |
| `Slow` | 時間のかかるもの（検索・本文インデックスの作成・取り込みの速さの回帰テスト。`tests/tools/perf_*.Tests.ps1`。[`perf-check.yml`](perf-check.md)） | 検索の側は tebunko-perfdata（データを作るスクリプトのリポジトリ）が要る | しない（`-All` または `-Tag Slow` で実行） |
| `Manual` | 手で確かめるもの（今は該当するテストが無い） | – | しない（`-All` でも実行しない） |

実行は `tests/run.ps1` から行う。

```
.\tests\run.ps1              既定（Unit・Io・Meta。Office・Slow・Gui・GuiPerf・Manual は外す）
.\tests\run.ps1 -Tag Unit    速い確認だけ
.\tests\run.ps1 -All         Office・Slow・Gui も含める（Office と、tebunko-perfdata が必要。Gui は画面を開くので、操作しないで待つ）
.\tests\run.ps1 -Tag Slow    Slow だけ（手元で 3〜4 分ずつ。下の「`perf-check.yml`」）
.\tests\run.ps1 -Tag Gui     画面のスモークテストだけ（約 4 分。流している間はマウス・キーボードに触らない）
.\tests\run.ps1 -Tag Gui -Path .\tests\gui\search.Tests.ps1   1 つの場面だけ
.\tests\run.ps1 -Ci          結果の XML（work\test\results.xml）とカバレッジ（work\test\coverage.xml）を出し、カバレッジの下限を確かめる
.\tests\run.ps1 -Path .\tests\shared\core   指定したフォルダ・ファイルのテストだけ
.\tests\run.ps1 -Quiet       失敗したテストだけを表示する
```

いずれも失敗したテストの数を終了コードにする（フックと CI が見る）。1 件も実行しなかったときも失敗にする（終了コード 1）。タグの打ち間違いで、何も確かめないまま通るのを防ぐため。

結果の XML（`-Ci`・`-ResultFile`）は、Pester に書かせず、流し終えてから `run.ps1` が書く（`Export-NUnitReport`）。書く前に、テストの名前・`-TestCases` の値・失敗の文言と場所のうち、XML 1.0 で使えない文字（RS などの制御文字・対になっていないサロゲート）を `\uXXXX` の形に置き換える（`tests/helpers/result_xml.ps1` の `protectResultForXml`）。Pester はこれらをそのまま XML に書くので、1 文字でもあると書く途中で例外になり、テストが全部通っても実行が失敗になるため。置き換えるのは XML に書く文字列だけで、合否と件数は変えない。`-TestCases` の値に制御文字を置いてよい（本文インデックスの区切りを確かめるテストなど）。

テストは StrictMode（`Set-StrictMode -Version 2`）で流す（`run.ps1` が `Invoke-Pester` の前に掛ける）。未定義の変数・無いプロパティを読むと例外になるので、打ち間違いが `$null` で素通りしてテストが緑になることはない。`Latest` にしないのは、将来の版で厳しくなって急に落ちるのを避けるため。直せないテストファイルだけ、最上位の `BeforeAll` の先頭に `Set-StrictMode -Off` を書き、`tests/helpers/strict_mode_exceptions.ps1` の `getStrictModeExceptions`（パスと理由の表）に載せる。`tests/meta/strict_mode.Tests.ps1` が、一覧と `Set-StrictMode -Off` を書いたファイルの一致と、全部に理由があることを確かめる。増やさない（まず本番かテストを直す）。

### snapshot の作り直し

抽出した結果（本文インデックスのファイルの全文）を期待値のファイルと比べるテストがある（`tests/tebunko/indexer/indexer_office.Tests.ps1`。比べる関数は `tests/helpers/snapshot.ps1` の `assertSnapshot`）。期待値は `tests/testdata/snapshot/`（Office が要る形式は `office/`、要らない形式は `io/`。UTF-8（BOM なし）・LF）。違えば最初に違う行を出して落ちる。

本文インデックスの形式の版を上げる、取り出しの中身を変えるなど、期待値が変わるのが正しい変更のときは、環境変数 `TEBUNKO_UPDATE_SNAPSHOT=1` を付けて流すと、比べずに期待値を書き直す。Office が要る形式（`office/`）は Office の入った機械で `-Tag Office` を付けて流す。書き直した差分を PR に載せ、変わった行が意図どおりかを確かめる。書き直したときは、書き直したファイルを `Write-Warning` に出す。CI（環境変数 `CI` が `true`）で `TEBUNKO_UPDATE_SNAPSHOT=1` が立っていたら、書き直さずに例外にする（期待値を黙って上書きして通らないように）。

Pester 5 は除外（`ExcludeTag`）をタグ（`Tag`）より優先するため、`-Tag` に明示したタグは既定の除外から取り除く（`-Tag Slow`・`-Tag Gui` が 0 件にならない）。`-ExcludeTag` を渡すと既定の除外が丸ごと置き換わる（`-Tag Slow -ExcludeTag Manual` は今までどおり動く）。

`-Tag`・`-ExcludeTag` はカンマ区切りの文字列でも受け取る。`powershell.exe -File` で呼ぶと `-Tag Unit,Meta` は配列にならず 1 つの文字列で渡るため（pre-commit フックがこの呼び方）。

**カバレッジ**

- 対象は `scripts/` の `.ps1` のうち、画面層の `gui.ps1`・`gui_main.ps1`・`shell.ps1`・`app_host.ps1`・`splash.ps1`・`*_tab.ps1`・`*_dialog.ps1`、画面ごとのフォルダ（`tebunko/ui/search/`・`tebunko/ui/index/`・`tebunko/ui/settings/`）の中で同じ名前のテスト（`tests/tebunko/ui/search/<名前>.Tests.ps1` など）が無い画面層のファイルと、`startGui` の入口の部品（`tebunko/ui/shell/` の `regions`・`screens`・`services`・`settings_recovery`・`window_events`・`closing`・`startup`・`activate_watch` の 8 ファイル。名前で除く）を除いたもの。`ui/` の下でも、判断や状態をテストしているファイル（`result_list.ps1`・`preview.ps1`・`*_view.ps1`・`ui/shell/nav.ps1` など）は対象に残す（`tests/helpers/coverage_targets.ps1` の `getCoverageTargets`。`tests/run.ps1` が使う）。除いたものは自動テストの対象外で、手で確かめる。画面層のファイルを足したら、この条件から外れているか（分母に入っていないか）を確かめる。
- 値は Pester のコマンド単位（実行されたコマンドの数 ÷ 全コマンドの数。小数点以下 1 桁）。
- **下限は `tests/coverage.baseline`（90.0）。** `-Ci` はこれを下回ると失敗する。CI では毎日の `nightly.yml` とリリースのとき（`release.yml`）に確かめる（PR の `test` はカバレッジを測らない）。下回ったらテストを足して戻し、下限は下げない。実測が上がっても下限は上げない（変えるのはメンテナだけ）。
- 全体の目標値は決めない。判断層は 95% 以上を保ち、数字を上げるためだけのテスト（結果を確かめないもの）は書かない（AGENTS.md「テストカバレッジの方針」）。
- カバレッジはブレークポイントを使わない計測（Pester の Profiler。`CodeCoverage.UseBreakpoints = $false`）で取る。ブレークポイントを使う計測より速い。
- `-Ci` はカバレッジを Cobertura 形式の XML（`work\test\coverage.xml`）にも書き出す。Pester が書き出す XML には利用者名を含む絶対パスが入るため使わず、`tests/run.ps1` が結果（コマンド単位）から行単位に組み立てる。1 行に実行されたコマンドが 1 つでもあれば、その行は通ったものとする。そのため、行単位の値（Codecov の表示）はコマンド単位の値と少し違う。ファイル名はリポジトリからの相対パスで書き、利用者名を含む絶対パスは入れない。

## これからの形（検討中）

ここは、メンテナが 2026-11-30〜12-01 に決めたが、まだコードに入っていない形である（検討中。まだコードに無い）。入れる PR で上の節へ移し、この節を消す。入ると、上の「タグと実行」のカバレッジの下限の見方が変わる。

- `.\tests\run.ps1` は、C# の部品の DLL がある環境ではそれを使い、無い環境では PowerShell の経路で流れる。同じプロセスでは DLL を外せないので、「DLL あり → なし」を手元で試すときは、`getNativeCore` に「使わない」と言わせる切り替えを使う（[C# の部品（DLL）](../structure/native.md#読み込みと経路の切り替え)）。CI は 2 通りで流す（[CI の「これからの形」](ci.md#これからの形検討中)）。
- カバレッジの下限（`tests/coverage.baseline`）は 2 つの run を合わせた数で見る（合わせ方は [CI の「これからの形」](ci.md#これからの形検討中) の未決）。
