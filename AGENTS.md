# AGENTS.md

## 言語

利用者への返答・報告は日本語で書く（コードのコメント・ドキュメント・コミットメッセージも日本語）。

ただし `.github/` の CONTRIBUTING・SECURITY・SUPPORT・CODE_OF_CONDUCT は、英語版（`<名前>.md`）を正とし、日本語版（`<名前>.ja.md`）を並べて置く。GitHub が案内に使うのは英語版の名前のファイルのため。内容を変えるときは、両方を同じ PR で直す。日本語の文書（README・`docs/` など）からは日本語版へリンクする。README は日本語を正とし、英語版（`README.en.md`）は概要・Quick start・Safety だけの要約を置く。日本語の README の該当の節を変えたら、同じ PR で英語版の該当の所も確かめる。

## GitHub の運用

変更は **ブランチ → PR → main** の順で入れる。GitHub の操作は `gh` で行う。貢献の始め方（Issue の立て方・開発の準備）は [.github/CONTRIBUTING.ja.md](.github/CONTRIBUTING.ja.md) にある。

**マージ・リリースはメンテナが行う。** エージェントはこれらを試みない。

**リリースノートの分類のラベルは、CI が PR のタイトルの型から自動で付ける**（`label.yml`。`feat` → `enhancement` など、`!` があれば `breaking` も。対応は `tools/commit_message_rules.ps1` の表）。間違っていればメンテナが直す。フォークからの PR には自動で付かないので、メンテナが付ける。ほかのラベル（`perf-check`・`windows-*` など）もメンテナが付ける。エージェントはラベルを付け外ししない。

- **main へは PR 経由でだけ入れる。** main への直接 push はブランチ保護（ruleset）で禁止し、必須チェック（`test.yml` の `test`・`title.yml` の `pr-title`・`docs.yml` の `docs`・`codeql.yml` の `analyze`）が通らないとマージできない。PR のブランチが最新の main を取り込んでいないときもマージできない。
- **1 つの PR には 1 つの目的だけを入れる。** 目的と関係のない修正は別の PR にする。
- **PR 本文は `.github/pull_request_template.md` に沿って書く。** Issue があれば `Closes #<番号>` でつなぐ（マージすると Issue が自動で閉じる）。無ければ「目的・解決策」に目的を書く。
- **前の版と互換が無くなる PR は、タイトルの型に `!` を付ける**（下の Conventional Commits）。設定ファイル（`setting.config`）・インデックスの形式、起動の仕方、配布物のファイル構成が変わり、前の版のものがそのまま使えなくなるときがこれに当たる。PR 本文に移行の手順を書く。本文インデックス・gram 索引・取り込み一覧・エクスポートの zip・設定ファイル（`setting.config`）の形やファイル名を変える PR は、見本（`tests/testdata/compat/`）を足す。既にある見本を変える・消すなら `!`（CI の `pr-title` が確かめる）。
- **PR を出す前に最新の main を取り込む。** 取り込みは merge で行い、push 済みのブランチを rebase して force push しない。

  ```
  git fetch origin
  git merge origin/main
  ```

- **マージは squash merge で行う**（GitHub の設定で squash だけを許している）。PR 1 つが main のコミット 1 つになり、**PR のタイトルがそのコミットのタイトルになる。** タイトルは、コミットメッセージと同じく変更の内容が分かる日本語の 1 行にする。
- **コミットメッセージの 1 行目・PR のタイトル・Issue のタイトルは Conventional Commits の形 `<型>(<範囲>)!: <説明>` にする。** 型は英語、説明は日本語で書く（例 `feat: Excel の図形の文字を検索できるようにする`）。範囲と `!`（前の版と互換が無くなる変更）は省略できる。

  | 型 | 使うとき |
  |---|---|
  | `feat` | 機能の追加・変更 |
  | `fix` | 不具合の修正 |
  | `docs` | 文書だけの変更 |
  | `refactor` | 動きを変えない書き直し |
  | `perf` | 速さの改善 |
  | `test` | テストだけの追加・修正 |
  | `style` | 書式だけの変更（空白・改行など） |
  | `build` | 配布物の作り方・依存の更新 |
  | `ci` | CI・git のフック・開発用の道具 |
  | `chore` | 上のどれにも当たらないもの |
  | `revert` | 前の変更の取り消し |

  機械的に確かめる: コミットは `commit-msg` フック、PR のタイトルは CI（`.github/workflows/title.yml` の `pr-title`。失敗するとマージできない）、Issue のタイトルは同じワークフローが形の違うものに直し方をコメントする。判定は `tools/check_commit_message.ps1` にまとめてある。git が自動で作るメッセージ（`Merge ...` `Revert "..."` `fixup! ...`）は調べない。
- **コミットには `git commit -s` で `Signed-off-by: <名前> <メールアドレス>` を付ける。** [DCO](https://developercertificate.org/)（その変更を出す権利があること）に同意したことを表す。メールアドレスはコミットの作者のもの（下の「個人情報を書かない」の noreply）と同じにし、作者と違うアドレスの `Signed-off-by` の行は入れない（squash マージで、PR のコミットの行がそのまま main のコミットに入るため）。

  機械的に確かめる: コミットは `commit-msg` フック、PR のコミットは CI（`test.yml` の `test`。失敗するとマージできない）。判定は `tools/check_signoff.ps1`。マージコミットと bot（Dependabot など）のコミットは調べない。決まりを作る前（#53 より前）のコミットには付いていないが、書き換えない。付け忘れたまま PR のブランチに push したときに限り、`git rebase --signoff origin/main` で付け直して `git push --force-with-lease` してよい。作者と違うアドレスの `Signed-off-by` の行を push したときも、PR のブランチに限り force push してよい。`git rebase --signoff` は行を足すだけで消さないので使わず、対話なし（`git rebase -i` は使わない）の次の手順で、`Signed-off-by` を全部消してから作者（`user.email` を直した後）の 1 行だけを付け直す。`-x` の式は git が持つ sh で動くので、PowerShell でも同じに書ける（PowerShell の中に `grep` は無い）。まだ push していないコミットだけなら、`git push` は要らない。`-s` が付けるのはコミッターの `user.email` の行なので、コミットの作者が今の `user.email` と違うときは `--amend -s` の後ろに `--reset-author` を付ける。

  ```
  git fetch origin
  git rebase origin/main -x "git log -1 --format=%B | grep -vi '^Signed-off-by:' | git commit --amend -s -F -"
  git push --force-with-lease
  ```

## 除外設定（読ませない・検索させない）

Claude Code に `.claudeignore` は無い。除外は次の 2 か所で行う。

- **`.gitignore`** … ファイル検索（Glob・Grep）はここを見る。リポジトリに入れないものと、検索でも見せたくないものをここに書く。
  - `work/`（生成されるインデックス・ログ）、`sample*/`（手元の動作確認用データ）、`.claude/worktrees/`（作業用ツリー。別ツリーの同じコードが検索に二重に出るのを防ぐ）、`setting.config`（利用者ごとの設定）、`scripts/native/*.dll`・`scripts/native/obj/`（ビルドした DLL とその作業用のフォルダ）
- **`.claude/settings.json` の `permissions`** … ファイルを開くこと自体を止める。`Read(<パターン>)` は gitignore と同じ書き方で、`deny` は読み書きとも不可、`ask` は読む前に確認する。
  - `deny`: `sample*/`（大きいバイナリ）、`.env` / `*.pem` / `id_rsa*`（秘密情報の保険）
  - `ask`: `work/index/`（前の版の生成された大量の TSV）・`work/content_index/`（生成された大量の TSV。調べるときだけ読む）
  - 個人だけの設定は `.claude/settings.local.json`（git 管理外）に書く。

## 個人情報を書かない

本リポジトリは GitHub で公開する。次のものをコミットに含めない。作業ツリーだけでなく、**履歴に一度でも入れたら公開されたのと同じ**なので、コミットする前に確かめる。

- **実名・メールアドレス・アカウント ID。** テストデータの人名は `山田` `佐藤` などの架空名、メールアドレスは `example.com` のドメイン、ファイルの作成者名は `test` を使う。
- **利用者名を含む絶対パス**（`C:\Users\<利用者名>\...`）。スクリプトでは絶対パスを直接書かず `$PSScriptRoot` などから組み立てる。設定例のように書かざるを得ない場合は `C:\Users\test\...` とする。
- **実在の組織が分かる文字列**（社名・顧客名・サーバー名）。設計書や画面図の例は `(株)山田商事` `C:\共有\営業部` のような架空のものにする。

コミットの作者は GitHub の noreply アドレスにする。

```
git config user.email <ID>+<アカウント名>@users.noreply.github.com
```

**Office ファイルは、中身を見ただけでは分からない場所に作成者名・保存先の絶対パス・Microsoft アカウント ID が埋め込まれる。** `make_testdata.ps1` で作り直したテストデータをコミットする前に必ず取り除く。埋め込まれる場所の一覧は [tests/testdata/README.md](tests/testdata/README.md) の「生成」にある。

## ドキュメントの図

`docs/` 配下の設計書などに図を描くときは、以下のどちらかを使う。罫線文字や記号による AA（アスキーアート）の図は使わない。

- **Mermaid（基本）**: フロー図・シーケンス図・状態遷移図など、Mermaid で表せる図は Markdown 内に ```` ```mermaid ```` ブロックで書く。
  - ラベル内の `<` `>` は `#lt;` `#gt;` で書く。改行は `<br>`。
- **draw.io（`.drawio.png`）**: レイアウトの自由度が必要など Mermaid で表しにくい図は、図データを埋め込んだ PNG（`<図名>.drawio.png`）として `docs/images/` に置き、Markdown から相対パスで参照する。
  - 例: `![全体構成](images/全体構成.drawio.png)`
  - draw.io で再編集できるよう、「図のコピーを含める」を有効にして書き出す。

画面の写真（スクリーンショット）は図ではない。`docs/images/screens/` に置き、`tools/capture_screens.ps1` で撮る。

入出力の書式例・メッセージ例・ファイル名規則などの**図ではないテキスト**は、従来どおりコードブロックで書いてよい。

`docs/` は MkDocs で Web サイトにして GitHub Pages に公開する（`tools/mkdocs/mkdocs.yml`・`.github/workflows/docs.yml`）。設計書を足したら `tools/mkdocs/mkdocs.yml` の `nav` にも足す。リンク先のファイルや見出しが無いと CI（`docs`）が失敗するので、見出しを変えたらリンクも直す。`docs/` の外（`README.md`・`AGENTS.md`・`.github/` など）を含む全 Markdown のリンクは `tests/meta/links.Tests.ps1`（`tools/check_markdown_links.ps1`）が確かめ、切れているとコミット前のフックと CI（`test`）が失敗する。

## ソースの分け方

`scripts/` は **文脈**（`shared/` = どのツールからも使う、`tebunko/` = このツール固有）と **層**（判断層・状態層・画面層）で分ける。詳細は [docs/design/structure/source.md「ソースの分け方」](docs/design/structure/source.md)（フォルダの分け方・読み込み口を含む）。

守ること（`tests/meta/` が機械的に確かめる）:

- `shared/` はツールを知らない。ツール同士も互いを読み込まない。
- 判断層（`*_view.ps1`・`index_name.ps1`・`source_name.ps1`・`content_index_format.ps1`・`search_query.ps1`・`search_gram.ps1`・`gram_index.ps1`・`indexer_decide.ps1`・`text.ps1`）は `$ui` / `$window` / WPF の型に触らない。判断層のファイルは、判断層でない状態層（ファイル・COM を読み書きする層）にも依存しない（今ある依存は `tests/meta/layers.Tests.ps1` の例外の一覧に理由つきで載せ、増やさない）。画面に出す文言や可否の判定はここに置き、テストを書く。
- 状態層（`tebunko/` の `core/`・`index/`・`indexer/`・`search/`、`shared/` の `core/`・`office/`）は画面に触らない（`$ui` / `$window` / `System.Windows` を書かない）。画面以外の読み込み口（`shared/shared.ps1`・`tebunko/lib.ps1`・`indexer.ps1`・`tebunko/indexer/indexer_lib.ps1`）から `ui/` のファイルを読み込まない。
- 画面層（`tebunko/ui/`・`shared/ui/` の、判断層・型でないファイル）は、[画面層の決まり](docs/design/gui/implementation.md#画面層の決まり)の形で書く。ファイルのいちばん外側は関数の定義だけにする（初期化・イベントの登録・スレッドとタイマーの開始は `init<名前>State`・`register<名前>Events`・`start<名前>Services` に分け、読み込む側が呼ぶ）。`$script:` の状態は、作ったファイルの関数を通して読み書きする。画面どうし（検索・インデックス管理・設定）は直接呼び合わない。`$ui.<名前>` は、`$ui` に入れた名前だけを使う。失敗は、想定外（`reportUnexpectedError`）・想定内（判断層の文で知らせる）・無視してよい（理由を注釈に書く）に分け、ハンドラの本体は `safe { }` の中に書き、閉じ込め（`GetNewClosure`）の中では関数を名前で呼ばない。記録は、決まった口にだけ書く。今ある分は `tests/meta/gui_structure.Tests.ps1` の基準の数で持ち、増やさない（減らしたら、同じ PR で基準の数を下げる）。
- 関数・メソッドは 80 行・入れ子 4 段以内にする。超えているものは `tests/meta/function_size.Tests.ps1` の許可の一覧に理由つきで載せ、増やさず、長くしない。
- 利用者に出すエラー・警告の文言（`throw`・`writeIndexerLog` の Yellow・Red など）を足したら、同じ PR で設計書の一覧（`docs/design/indexing/errors*.md`・`log-warnings*.md`・`docs/design/gui/messages*.md`）に全文を載せる。利用者に届かない文言は `tests/meta/error_messages.Tests.ps1` の除外の一覧に理由つきで足す。
- 足したファイルは、必ず読み込み口（`shared/shared.ps1`・`tebunko/lib.ps1`・`gui.ps1`・`indexer.ps1`・`tebunko/indexer/indexer_lib.ps1`）から読み込む。
- スクリプト・XAML は BOM 付き UTF-8・CRLF で保存する。

テストは `.\tests\run.ps1`（タグ `Unit` / `Io` / `Meta` / `Office` / `Slow` / `Gui`。`Gui` は本物の画面を開くので、既定では流さず、CI の `gui.yml` と `-Tag Gui` で流す）。コミット前に通す。

## C# の部品（DLL）

件数ぶん回る計算（照合・出力など）だけを C# の DLL にする。DLL が無い・使えないときは PowerShell の道で動き、結果は同じ。詳細は [docs/design/structure/native.md](docs/design/structure/native.md)。

守ること（`tests/meta/safety.Tests.ps1` などが機械的に確かめる）:

- ソースは `scripts/native/*.cs`。C# 5 の範囲で書き、BOM 付き UTF-8・CRLF で保存する。参照は .NET Framework の標準のアセンブリだけ（NuGet・第三者のライブラリを使わない）。
- C# は計算だけを受け持つ。触ってよいのは引数の値・読むだけのファイル・引数で渡された一時ファイルと PowerShell が開いて渡した書き手（TextWriter・ストリーム）への書き込みだけ。本物のファイルへの置き換えと後始末は PowerShell が行う。取り込み一覧・ジャーナル・ログ・設定・画面・レジストリ・ネットワーク・プロセス・Windows API に触らない。静的な変数に状態を持たず、スレッドを作らない。
- 形式と定数の正本は PowerShell（判断層）。C# は引数で受け取り、写しを持たない。
- 公開の口は、道具ごとに「頼みの入れ物」を 1 つ受け取り「答えの入れ物」を 1 つ返す形にする。口を前と互換の無い形に変えたら、`NativeInfo.Contract` と `scripts/tebunko/core/native.ps1` の `$script:nativeContract` を同じ PR で上げる。
- DLL を使うかを決めるのは `native.ps1` の `getNativeCore` だけ。C# の型名を書く・アセンブリを読み込む（`LoadFrom`）のはこのファイルだけ。コンパイラ（`csc.exe`）を呼ぶのは `scripts/native/build.ps1` だけで、実行時にはコンパイルしない（`Add-Type -TypeDefinition` を使わない）。
- C# にした道具は、同じ入力を両方の道に流して同じ結果になることをテストで確かめる。同じプロセスで PowerShell の道を通すときは `setNativeCoreEnabled $false` で切り替える。
- ビルドした DLL はコミットしない（`.gitignore`）。公式の zip とインストーラーには、配布物を作るときに、入れるソースからビルドして入れる（`tools/new_release_package.ps1`・`tools/new_installer.ps1`）。これ以外の `.dll`・`.exe` が zip にあると、`tools/check_release_package.ps1` が止める。単一 .ps1 版には入れない。手元で「DLL あり」を試すときは `.\scripts\native\build.ps1` を実行してから `.\tests\run.ps1` を流す。CI の `test` は「DLL なし」と「DLL あり」の 2 通りで流す。

## テストカバレッジの方針

全体の目標値は決めない。**下限を割らないこと**と、**テストが効く層を厚くすること**を守る。数値の見方は [docs/design/testing/run.md](docs/design/testing/run.md) の「タグと実行」、CI での扱いは [docs/design/testing/ci.md](docs/design/testing/ci.md) の「CI」にある。

- **下限は `tests/coverage.baseline`（90.0）。** `.\tests\run.ps1 -Ci` がこれを下回ると失敗する。CI では毎日の `nightly.yml` とリリースで確かめ、下回ると Discord に知らせが来てリリースもできない（PR の `test` はカバレッジを測らない）。
  - 下回ったら、テストを足して戻す。下限の値を下げて通さない。
  - 実測が上がっても下限は上げない。重なったテストや数字のためだけのテストを消せる余地を残すため。下限を変えるのはメンテナだけ。
- **判断層は 95% 以上を保つ。** 画面に出す文言や可否の判定を足したら、同じ PR でテストを書く。
- **状態層・I/O もテストを書く。** 特にインデックスや設定ファイルの読み書きのように、壊れると利用者のデータが使えなくなる処理は、層にかかわらずテストを書く。
- **単体で確かめられることは単体テストで確かめる。** 起動口を通しで動かすテスト（`indexer.Tests.ps1` など）は、代表的な場面（基本の流れ・中止と再開・強制終了からの復旧・制限時間・元のファイルが無くなる）だけにする。
- **似たテストは表にまとめる。** 入力と期待値だけが違う `It` は、`-TestCases` の 1 つの `It` にする。
- **画面層は計測の対象外にする。** 対象外のファイルは `tests/run.ps1` の `CodeCoverage` の条件で外す。画面層のファイルを足したら、この条件から外れているか（分母に入っていないか）を確かめる。
- **数字を上げるためだけのテストは書かない。** 実行するだけで結果を確かめないテストや、実装の細部に依存して壊れやすいテストは足さない。

## コミット前の検査と CI

clone したら `.\tools\install_hooks.ps1` を 1 回実行する（`core.hooksPath` を `tools/hooks` にする）。以後コミットのたびに次が動く。

- `tools/check_commit.ps1 -Staged` … 上の「個人情報を書かない」と文字コードの決まりを、ステージした内容で機械的に確かめる。
- `tools/run_commit_tests.ps1` … ステージした変更に対応するテストだけを流す（`scripts/<パス>.ps1` なら `tests/<パス>.Tests.ps1` と構成のテスト、`.md` ならリンクの検査）。どこに効くか分からない変更（`tests/run.ps1`・`tests/helpers/`・対応するテストが無いスクリプトなど）のときは速いテスト（`Unit`・`Meta`）を全部流す。あわせて、ステージした `scripts/`・`tools/`・`tests/` の `.ps1` だけに PSScriptAnalyzer をかけ（`tools/check_analyzer.ps1 -Path`）、ベースラインより指摘が増えたら止める（PSScriptAnalyzer が無い手元では注意を出して飛ばす）。全テストと全体の静的解析は CI が流す。
- `tools/check_commit_message.ps1`（`commit-msg` フック）… コミットメッセージの 1 行目が上の「GitHub の運用」の形であること。
- `tools/check_signoff.ps1`（`commit-msg` フック）… 作者の `Signed-off-by` が付いていること。

CI（`.github/workflows/test.yml`）は全ファイル・全履歴の検査を行い、PR では変えたファイルに対応するテストと、変えた `.ps1` の PSScriptAnalyzer だけを流す。既定のテスト全部・カバレッジの下限・全体の PSScriptAnalyzer・画面のスモークテストは、毎日 1 回 `nightly.yml` が main で流し（カバレッジは Codecov に送る）、失敗すると Discord に知らせる。`v` で始まるタグを push すると `release.yml` が配布 zip を作って GitHub Release に載せる。詳細は [docs/design/testing/ci.md](docs/design/testing/ci.md) の「CI」。

検査に引っかかったら、`--no-verify` で飛ばさずに内容を直す。例示用として通す名前・ドメインを増やすときは `tools/check_commit.ps1` の先頭で行う。
