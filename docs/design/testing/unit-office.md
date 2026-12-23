# 単体テスト（Office）

扱うこと: Office ファイルの読み取り（ZIP を直接読む）・COM を使う処理の単体テストが何を確かめるか。.xlsx の 2 つの読み手を手元のブックで突き合わせる道具（影の運転）。扱わないこと: インデックス作成の流れそのもののテスト（[単体テスト（インデックス作成）](unit-indexer.md)）。先に読むページ: [単体テスト（インデックスと検索）](unit-index.md)。

```mermaid
flowchart LR
    src["scripts/shared/office/office_reader.ps1"] --> test["tests/shared/office/office_reader.Tests.ps1"]
    src2["scripts/tebunko/indexer/extract_office.ps1<br>scripts/shared/office/office_app.ps1"] --> test2["tests/tebunko/indexer/extract_office.Tests.ps1<br>tests/shared/office/office_app.Tests.ps1"]
    src3["scripts/shared/office/office_protection_view.ps1<br>scripts/shared/office/office_protection.ps1"] --> test3["tests/shared/office/office_protection_view.Tests.ps1<br>tests/shared/office/office_protection.Tests.ps1"]
```

**Office ファイルの読み取り（`tests/shared/office/office_reader`）**

Word・PowerPoint・Excel は使わず、最小限の `.docx` `.pptx` `.xlsx`（ZIP）をテスト内で作成する。

| 対象 | 主な確認内容 |
|---|---|
| `isZipFile` / `isCompoundFile` | ZIP / 複合ドキュメント形式（旧形式・パスワード付き）/ 空ファイル・テキスト |
| `resolveZipPath` | リレーションシップの相対パス・`/` 始まりのパス |
| `readDocxUnits` | 段落・表の行（タブ区切り、セル内の複数段落、末尾の空セル、入れ子の表）、変更履歴の削除・フィールドコードを読まない、保存時のページ区切り・手動の改ページ（直後の保存時のページ区切りの有無）・セクション区切り・段落前で改ページ、ヘッダー/フッターの重複除去、脚注、テキストボックスは本文から分けてそのページの図形にする、SmartArt・グラフの文字は図形にする、コメントと返信は付けた所のページに入れる |
| `readPptxUnits` | 表示順（`sldIdLst`）、非表示スライド、グループ内の図形・表、スライド番号・日付のプレースホルダーを読まない、スライドマスター・レイアウト・ノートマスターのプレースホルダー以外の文字（使うレイアウトだけ・重複を除く・壊れた部品を飛ばす）、ノートとスライドの対応、SmartArt・グラフの文字はスライドの図形にする、旧形式・新形式のコメントと返信 |
| `readXlsxObjectUnits` / `getCellPosition` | 表示シートの図形・コメントだけをシートごとの場所にする、図形は左上のセル番地の順、グループ化した図形は 1 つ、互換用の代替表示は読まない、スレッド形式のコメント（返信を含む）、ふりがなは読まない、Excel のブックでない ZIP は何も返さない、グラフ・SmartArt の文字を読む（数値は読まない）、テキストボックスの段落 → グラフ・SmartArt の順に 1 つの図形にする、参照先・リレーションシップ（図形の部品自身のものを含む）が無い・部品が壊れたグラフは空にしてほかの図形・コメントは出す（読めなかった部品を `$failures` に返す）、グラフ・SmartArt の部品がサイズの上限を超えたときは、その `ZipSizeLimitException` を `$sizeFailures` に返す（部品名・大きさ・部品ごとか合計かを呼び出し元がログに書けるように）、表示のグラフシートは `A1` で読み非表示のグラフシートは読まない |
| `getHeaderFooterLines` / `readXlsxSheetHeaderFooter` / `readXlsxHeaderFooterLines`（`readXlsxObjectUnits` 経由） | ヘッダー・フッターの書式コード（`&L` `&C` `&R`・`&&`・ページ番号などの差し込み・フォント・大きさ・色・書式の除去。知らない `&x` は残す）、改行で行に分ける・タブは空白・前後を削る・空行を出さない、`"` を含む行は囲む、先頭ページ・偶数ページは設定（`differentFirst` `differentOddEven`）があるときだけ読む、順（ヘッダー → フッター・先頭 → 奇数 → 偶数・左 → 中央 → 右）、同じ文字の行は 1 つ、グラフシート、接頭辞付きの XML、壊れた XML はそのシートだけ読まず `$failures` に足す、DTD は拒否、`sheetData` が大きくても読める |
| `readObjectText` / `readChartText` | 参照先が無ければ空、グラフはタイトル・軸ラベル・系列名を読み（セル参照・直値のどちらでも読む）、項目名（多段の `multiLvlStrCache` を含む）・数値は読まない、項目の点数が多くても速く終わる |
| `readDocxUnits` / `readPptxUnits`（壊れた ZIP） | 本文・プレゼンテーション情報が無ければ、分かるメッセージで例外にする |
| `readZipEntry`（サイズの上限） / `newXmlDocument`（DTD） | 部品 1 つの展開後の大きさ・1 ファイルで読む合計が、それぞれの上限を超えると簡潔なメッセージ（`ZipSizeLimitException`。`PartName`・`MeasuredBytes`・`LimitKind`（`Part` / `Total`）を持つ）で例外にする、ヘッダーの大きさを偽って小さく見せた部品も検知する（型は `GetType().Name` が `ZipSizeLimitException` であること、部品名・大きさ・種類はプロパティで確かめる。上限ちょうどは読め、1 バイト超えると例外になる境界、空の部品、Deflate 圧縮の部品の偽りのヘッダー、申告が大きくても中身が小さければ中身を返すことも確かめる）。Excel のヘッダー・フッターの流れ読みの上限（`zipSheetStreamMaxBytes`）は、申告が上限を超えるシートを開かないこと、部品の上限（100MB）を超えるシートは読めること、申告を小さく偽ったシート（無圧縮・Deflate）を読む途中で止めること、1 つずつは上限内の複数のシートでも実際に読んだ合計が上限を超えた後のシートは読まないこと、同じ部品を指す複数の `<sheet>` でも流れ読みは 1 回だけなこと、呼ぶたびに合計を数え直すことを確かめる（上限を小さい値に差し替える）、`readDocxUnits` / `readPptxUnits` / `readXlsxObjectUnits` が呼ぶたびに合計を数え直す、DTD（`<!DOCTYPE>`）宣言を含む XML は例外にする（実体参照を入れ子にして膨張させる攻撃を防ぐ）、既存の BOM 判定・文字コードの扱いは変わらない |
| `readZipEntryBytes` | 中身をバイト列で返す、部品の上限・偽りのヘッダーは `ZipSizeLimitException`（Part） |

**埋め込みの読み取り（`tests/shared/office/office_embedded`）**

Word・PowerPoint は使わず、埋め込みのあるファイルをテスト内で作る。

| 対象 | 主な確認内容 |
|---|---|
| `readXlsxCellLines` | 表示のシートの文字のセルを行ごとにタブでつなぐ、数値・非表示のシート・読み仮名は読まない、流れ読みの上限 |
| `readEmbeddedObjectLines`（`readDocxUnits` / `readPptxUnits` 経由） | Excel・Word・PowerPoint の埋め込みを `[埋め込みN]` に入れる、入れ子は読まない、同じ部品は 1 回、ZIP でない・形式の分からないものは読み飛ばす、壊れた XML と部品の上限はその埋め込みだけ失敗、合計の上限は全体の失敗 |

**暗号化されたファイルの判定（`tests/shared/office/office_protection_view`・`office_protection`）**

判断層（`office_protection_view.ps1`）はファイル・COM に触らないため、先頭バイト列とCFBのエントリ名の組だけで種類（`Zip`・`Password`・`Rights`・`Legacy`・`Text`・`Unknown`）を確かめる。状態層（`office_protection.ps1`）は、テストの中で組み立てた最小限のCFB（`tests/helpers/cfb.ps1` の `newCompoundFile`）と、既存のテストデータ（パスワード付き・旧形式・HTML/RTFの `Text`）で確かめる。

| 対象 | 主な確認内容 |
|---|---|
| `getOfficeProtectionKind` | ZIP・空/null・CFBのエントリ名の組み合わせ（新旧形式の権限保護・データスペースはあるが名前を取りこぼした安全側の判定・パスワード・権限保護と分からないCFB）・UTF-16(BOM)/RTF/UTF-8のテキスト・NULを含むバイナリ |
| `getProtectionFailureText` / `testOfficeOutput` / `testWorkbookFormat` / `getWordOpenFormat` | 種類ごとの文言の有無、Zip/UnicodeTextの出力の確かめ、ブックの形式（テキスト・HTML・CSV）の判定、拡張子ごとの`WdOpenFormat`の値 |
| `readFileHead` / `readCompoundEntryNames` / `getOfficeFileProtection` | ファイルの先頭の読み取り（無い・短いファイルでも例外にしない）、CFBのディレクトリのエントリ名の読み取り（複数セクターの鎖をたどる、FATの鎖が輪になる・範囲外のセクター・ディレクトリが途中で切れても例外を出さず速く戻る）、既存のテストデータ（パスワード付き・旧形式・HTML/RTFの `Text`）の判定が変わらない |

**COM を使う処理（`tests/tebunko/indexer/extract_office`・`tests/shared/office/office_app`）**

Excel・Word・PowerPoint の COM を呼ぶ処理は、Office を使わずに流れを検証する。COM の入口は `getApp`（アプリの取得）と `New-Object -ComObject` だけなので、ここを Pester の `Mock` で差し替え、本物と同じ呼び方ができる偽のオブジェクト（呼ばれたメソッドと引数を記録し、保存では本物と同じ形式のファイルを書く）を返す。実機での動作は [結合テスト（手動）](index.md#結合テスト手動) の手動の結合テストで確かめる。

| テスト | 主な確認内容 |
|---|---|
| `tests/tebunko/indexer/extract_office.Tests.ps1` | 表示しているシートだけを書き出す、作業フォルダのコピーを読み取り専用・ダミーのパスワードで開いて保存せずに閉じる、使用範囲の左上を A1 からの位置に戻す、使用範囲が膨らんだシートは一時シートにコピーして書き出して消す（構成が保護されていれば元のシートのまま）、新形式のブックの図形・コメントを別の場所の TSV にする（読めなくてもセルの値は取り込む）、グラフ・SmartArt の部品が壊れていてもそのグラフだけを空にしてインデックス作成ログに記録し、ほかの図形・セルの値は取り込む、新形式の Word は Word を使わずに読む、旧形式の Word・PowerPoint を新形式に保存してから読む、壊れた `.pptx` を PowerPoint に渡さない、読み取りのスレッドでは中身が旧形式の `.docx` を Office を使わずに「Office が要る」の例外にし（`getApp` を呼ばない）、壊れた `.pptx` は回し直さずに失敗にする、失敗しても文書を閉じて作業ファイルを消す。**暗号化されたファイル**: パスワード付き（新形式）・IRMはWord・PowerPointを起動せずに失敗にする（Excelのパスワード付きは今までどおり`Open`を呼ぶ）、読み取りのスレッドではパスワード付き・IRMは回さずその場で失敗にし「形式の分からないバイナリ」だけ回し直す、「形式の分からないバイナリ」は拡張子を変えず（Wordは`Format`も固定して）予備で開く・予備が無効なアプリは開かずに失敗にする・予備が失敗したら元の例外をログに書いて言い換える、変換結果・Excelのテキスト保存の出力がZIP/UnicodeTextでなければ「一時ファイルを暗号化した」に失敗にする、ExcelのFileFormatの確かめは「形式の分からないバイナリ」のときだけで`Text`の種類（HTMLの`.xls`等）には当てない、Excel の取り込みの入口（`ingestWorkbook`）が C# の部品で読む・Excel で読む・Excel の持ち主に回すを選ぶ（Mock。DLL の有無によらない）、DLL のある run では、試験ブックの期待の表（`tests\testdata\xlsx_answers\manifest.tsv`。[.xlsx の試験ブックの山](xlsx-corpus.md)）の `read` で `save` の答えのある全部のブックを取り込んで、書いたシートの TSV が Excel の答え（`save\`）とバイト単位で同じ（`except` のセルは除く）、`reroute` の全部のブックは何も書かずに表の理由で Excel の持ち主に回る |
| `tests/shared/office/office_app.Tests.ps1` | 起動時の設定（非表示・警告なし・イベントなし・リンクを更新しない・マクロ無効。PowerPoint は `Visible` を変えない）、起動済みのアプリを使い回す、自分で起動したアプリだけを制限時間の強制終了の対象にする、Quit して終わらなければ強制終了する（Excel は 1 秒、Word・PowerPoint は 5 秒待つ）、止める前に控えた名前・起動時刻と照らし、起動時刻が違う（PID が使い回された）・読めないものは待たず止めない（Quit の直後に自分で終わったものは終わったとして扱う）、見張りも起動時刻が違うものを止めない、利用者の Excel・Word・利用者が文書を開いたアプリは終了させない、ほかのセッションのプロセスを自分のものと取り違えない、制限時間の監視（利用者が使い始めた PowerPoint は、制限時間を過ぎても止めずにワーカーを諦める。窓が消えても印は残る。境目で利用者のファイルが 0 件と分かれば印を消し、そのあと固まれば止める。印の起動時刻が違えば止める。窓の判定は `testOfficeProcessHasWindow` の表で確かめる）、起動した Office の優先度は変えない。**PowerPoint**: 自分のセッションに既に起動していれば `New-Object` を呼ばずに例外にする、起動後に新しいプロセスが増えなければ設定を変える前に解放して例外にする、ほかのセッションにだけ起動していれば接続せず新しく起動する |

## .xlsx の 2 つの読み手の突き合わせ（影の運転）

C# の部品のブックの読み手（`readNativeXlsx`。取り込みと同じ地域の設定の名前で読む）が、取り込みの Excel の道（`extractWorkbook`。`Local:=True` を付けた Excel のテキスト保存 → `formatTsv`）と同じ字を出すかを、メンテナの手元のブックで確かめる道具が `tools\compare_xlsx_paths.ps1`。試験ブック（`tests\testdata\xlsx_answers` と、tebunko-perfdata に置く合成の山。[.xlsx の試験ブックの山](xlsx-corpus.md)）に無い書式・ブックの作りを見つけることと、C# が読まずに Excel に回すブックの割合を測ることが目的。製品の動きは変えない。

**回し方**（Excel と C# の部品のある Windows で）

```
.\scripts\native\build.ps1
.\tools\compare_xlsx_paths.ps1 -Path D:\共有\営業部 -Out C:\Users\test\shadow.tsv
```

- `-Path` はフォルダかブック（いくつでも）。下のフォルダの `.xlsx`・`.xlsm` を全部回す（`~$` で始まる Office の一時ファイルは除く）。
- ブックは `%TEMP%` の下の作業フォルダにコピーしてから読み、元のファイルには触らない。
- Excel は道具が自分で 1 本だけ起動し、終わりにそれだけを止める（`office_app.ps1` の `getApp`・`stopAllApps`。利用者が開いている Excel は止めない）。1 冊の制限時間は取り込みと同じで、過ぎたら自分の Excel を止めて次のブックに進む。
- C# が Excel に回すと決めたブックは、今の道では読まずに理由だけを数える。両方で読めたブックは、シートごと・セルごとに字を比べる。
- 速さの目安: 試験ブック全部（合成の山を含む）で約 1 分。Excel で読むブックは 1 冊 1〜2 秒ほど。大きいフォルダは数時間かかる。

**止めて続ける**

- 記録は 1 冊ごとに書き直す。Ctrl+C や PC の再起動で止まっても、同じ `-Path`・`-Out` でもう一度流せば、続きのブックから回る（ブックのフルパスを序数の順に並べた何冊目まで済んだかで続ける）。
- `-MaxBooks <冊数>` を付けると、その冊数を回したところで止まる（分けて回すとき）。
- 対象のブックの数が前の記録と違うと止まる（フォルダのブックが増えた・減ったとき）。`-Restart` で始め直す。
- 別のフォルダは別の `-Out` で回す。記録の数は足し合わせられる（`進み:` の行を除く）。

**出す記録と、出さないもの**

記録（`-Out`）は 4 列の TSV（項目・ブック・セル・ミリ秒）で、件数だけを書く。

| 出す | 出さない |
|---|---|
| ブックの数・C# で読んだ数・Excel に回す数（理由ごと） | ファイル名・フォルダ名・パス |
| 比べたセル・一致したセル・不一致のセルの数 | セルの値（どちらの道の字も） |
| 不一致の内訳: セルの型・数式か・組み込みの書式の番号・ユーザー定義の書式の部品の種類（`tools\xlsx_format_parts.ps1` の `getFormatParts`） | シート名・定義された名前 |
| 例外の数（揮発性の関数・Excel 以外の道具が作ったブックの数式）と、C# の道が返した印の数 | 書式コードの中身（ユーザー定義の書式の `"…"` に中身が入りうる） |
| 1 冊の時間の分布（区切りごとのブックの数と時間の合計） | セルの位置・ハッシュ |

Excel に回す理由は、C# の部品の決まった語（[C# の部品](../structure/native.md)）と英数字の短い語だけを書き、例外の文言は型の名前だけにする（文言にブックの中身が入りうるため）。画面に出す途中の経過も冊数だけ。

**記録の見方**

| 項目 | 見ること |
|---|---|
| `全体:不一致のセル` | 0 であること（例外を除く）。0 でなければ、`不一致:型:`・`不一致:組み込み:`・`不一致:ユーザー定義:` の内訳から試験ブックを作り、C# の読み手を直すか、そのブックを Excel に回す形に寄せる |
| `全体:Excel に回すブック` ÷ `全体:ブック` | Excel に回る割合。目安は 3% 以下（インデックスを一から作る時間の見込みの線）。超えたら、`Excel に回す:<理由>` の多い理由から読める範囲を広げる |
| `例外:<名前>` | 同じにできないと決めている違い（揮発性の関数・Excel 以外の道具が作ったブックの数式）。不一致には入れない。多ければ、そのブックを Excel に回すかを見直す |
| `今の道:読めない:<型>`・`C# の道:例外:<型>`・`比べられない:<型>` | どちらかの道で読めなかったブック（比べていない） |
| `時間:<道>:<区切り>` | 1 冊の時間の分布。中央値は、ブックの数を区切りの順に足して半分を超える区切り |

**テスト**（`tests\tools\compare_xlsx_paths.Tests.ps1`）

| タグ | 主な確認内容 |
|---|---|
| `Unit` | 理由・時間の項目の作り方（ブックから来る語を英数字の短い語と型の名前に限る）、セルごとの比べ方、記録の書き読み |
| `Io`（C# の部品のある run） | 今の道を答え（`local\`）に差し替えて試験ブックで回し（合成の山が無い手元では、前からある試験ブックだけ）、字の不一致が 0・Excel に回す数と理由が、試験ブックの期待の表（`manifest.tsv`。[.xlsx の試験ブックの山](xlsx-corpus.md)）から数えたものと同じ（冊数をテストに書き写さない）。字が違うセルを型と書式の種類で数え、例外を別に数える。途中で止めて続けても同じ数になる。字を全部違えても、記録に試験ブックのファイル名・シート名・セルの字・書式コード・パスが入らず、項目は決まった形だけ |
| `Office`（Excel と C# の部品のある機械） | 本物の Excel で試験ブックを回し、字の不一致が 0・今の道で読めないブックが 0・Excel に回す数と理由が同じ。自分で起動した Excel だけを止める |
