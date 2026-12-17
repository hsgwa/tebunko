# .xlsx の試験ブックの山

扱うこと: C# の部品の .xlsx の読み手（`scripts/native/XlsxReader.cs`・`XlsxFormat.cs`）が Excel と同じ字を作るかを確かめる、合成の試験ブックの山の仕様。置き場（tebunko-perfdata）と取ってき方、変える軸と値の一覧、どのブックがどの値を持つか、期待の表（`manifest.tsv`）、作り直し方。扱わないこと: 読み手そのものの規則（[C# の部品（DLL）](../structure/native.md)）、影の運転の道具の使い方（[単体テスト（Office）](unit-office.md)）。先に読むページ: [単体テスト（Office）](unit-office.md)。

## ねらい

読み手は、`Local:=True` を付けた Excel のテキスト保存の字（画面の表示の字の型。取り込みの字。答えは `local/`）と、`Local` を付けない字（前の字の型。答えは `save/`）をまねる。どちらも Excel（日本語の Excel 16）が出した字を正とし、読み手が同じ字を作れないブックは、理由を付けて Excel に回す。試験ブックの山は、この 2 つのことを Excel の答えで確かめるための入力で、読み手の品質の保証になる。

- 書式 × 値の組は、読み手が読む見込みのものを表のブック（`nf_*`）にまとめる。1 つでも読めない組があるとブック全部が Excel に回るので、回す見込みの組は理由ごとの小さいブック（`rr_*`・`nf_locale_*`）に分ける。
- 食い違いが見つかった書式の族は、族ごとに 1 冊にする。読み手を直すか Excel に回すかが族ごとに決まり、ほかのブックの期待が動かない。
- ブックの作り・セルの持ち方・保存の形・ZIP の書き方・ほかの道具の形は、1 つの軸に 1 冊の小さいブックにする。

## 置き場と作り方

合成のブックとその答えは、tebunko に置くと大きい（約 6 MB）ので、別のリポジトリ [tebunko-perfdata](https://github.com/hsgwa/tebunko-perfdata) の `xlsx_answers/` に置く。tebunko は使うコミットを `tests/testdata/xlsx_corpus.pin` に固定し、手元と CI は `tools/fetch_xlsx_corpus.ps1` でそのコミットを取ってくる。期待の表・作る道具・仕様の表・テストは tebunko に置く（期待は読み手と一緒に変わるため）。前からある試験ブック（`books/`・`reroute/`）とその答えも tebunko に置く。

```mermaid
flowchart LR
    spec["xlsx_corpus_spec.ps1<br>xlsx_corpus_excel_spec.ps1<br>（仕様の表）"] --> gen["make_xlsx_corpus.ps1"]
    gen --> corpus["tebunko-perfdata の corpus/<br>（合成のブック）"]
    gen --> manifest["manifest.tsv<br>（全部のブックの期待）"]
    corpus --> excel["Excel（COM）"]
    excel --> answers["tebunko-perfdata の save/・local/<br>（Excel の答え）"]
    pin["xlsx_corpus.pin<br>（コミットの固定）"] --> fetch["fetch_xlsx_corpus.ps1"]
    corpus --> fetch
    answers --> fetch
    fetch --> work["work/xlsx_corpus/xlsx_answers/<br>（取ってきた山）"]
    work --> tests["読み手のテスト・答えのテスト・影の運転の道具のテスト"]
    manifest --> tests
```

| 場所 | 中身 |
|---|---|
| tebunko の `tests/testdata/xlsx_answers/books/`・`reroute/` | 前からある試験ブック（`make_xlsx_answers.ps1` が作る。期待の表の行は手で書く） |
| tebunko の `tests/testdata/xlsx_answers/save/<ブック>/`・`local/<ブック>/`・`display/<ブック>/` | 前からある試験ブックの Excel の答え |
| tebunko の `tests/testdata/xlsx_answers/manifest.tsv` | 全部の試験ブックの期待の表（下の「期待の表」） |
| tebunko の `tests/testdata/xlsx_corpus.pin` | 合成の山を置いた tebunko-perfdata のコミット（40 桁。`repository <URL>` と `commit <コミット>` の 2 行） |
| tebunko-perfdata の `xlsx_answers/corpus/` | 合成の試験ブック（`make_xlsx_corpus.ps1` が作る。ZIP を直に書くもの・Excel で作るもの・ほかの道具で作ったもの） |
| tebunko-perfdata の `xlsx_answers/save/<ブック>/`・`local/<ブック>/` | 合成の試験ブックの Excel の答え（シートごとの TSV。ファイル名はシート名を製品のインデックスのファイル名と同じ決まりで符号化したもの。中身のあるシートが無いブックはフォルダも無い） |
| tebunko の `work/xlsx_corpus/` | 取ってきた tebunko-perfdata（`xlsx_answers/` だけ。git の管理外） |
| `tests/testdata/make_xlsx_corpus.ps1` | 合成の試験ブックと、その答え・期待の表の行を作る |
| `tests/testdata/xlsx_corpus_spec.ps1`・`xlsx_corpus_excel_spec.ps1` | 仕様の表（値の並び・書式の文法・ブックの定義。Excel で作るブックの手順） |
| `tests/testdata/xlsx_answers_lib.ps1` | 答えを作る道具（`make_xlsx_answers.ps1` と共通） |
| `tools/fetch_xlsx_corpus.ps1` | 合成の山を取ってくる（下の「取ってくる」） |

### 取ってくる

```powershell
.\tools\fetch_xlsx_corpus.ps1
```

- `tests/testdata/xlsx_corpus.pin` に書いたコミットの `xlsx_answers/` だけを、git で `work/xlsx_corpus/` に取り出す（sparse-checkout。履歴は取らない）。作業ツリーの外には書かない。取り出すときに改行を変えない（`core.autocrlf` を `false` にする。tebunko-perfdata の側も `.gitattributes` で `xlsx_answers/**` を `-text` にしてある）。
- もう一度流すと、pin のコミットに合わせ直す（同じなら取りに行かない）。取ってきたファイルを変えてあると、上書きせずに止まる。
- テストと作る道具は、環境変数 `TEBUNKO_XLSX_CORPUS`（tebunko-perfdata を取り出したフォルダ）があればその `xlsx_answers/` を、無ければ `work/xlsx_corpus/xlsx_answers/` を読む。
- 山が無いとき、手元のテストは `corpus/` のブックを飛ばし、取ってくる方法を知らせる（山を読むテストのファイルごとに 1 行）。前からある試験ブックは確かめる。CI（環境変数 `GITHUB_ACTIONS` が `true`）では、山を読むテストのファイルごとの「山を取ってある」が失敗する。`test.yml` はテストの前にこの道具を流す（[CI](ci.md)）。
- 取ってきた山のコミットが pin と違うとき（pin を上げた main を取り込んだ後など）は、「山を取ってある」が失敗し、流し直しを促す（`TEBUNKO_XLSX_CORPUS` で置き場を変えたときは比べない）。
- ブックのファイルと期待の表の行、答えのフォルダと表の `answers` が 1 対 1 であることは、置き場（tebunko と合成の山）ごとに確かめる。

### 作り直し

Excel の入った PC で、tebunko-perfdata の作業ツリーに書き、2 つのリポジトリに PR を出す。

1. tebunko-perfdata で、main からブランチを作る。
2. tebunko で次を流す。期待の表（`tests/testdata/xlsx_answers/manifest.tsv`）も書き直される。

   ```powershell
   powershell -NoProfile -ExecutionPolicy Bypass -File tests\testdata\make_xlsx_corpus.ps1 -OutDir <tebunko-perfdata>\xlsx_answers
   ```

3. tebunko のテストを、環境変数 `TEBUNKO_XLSX_CORPUS` に tebunko-perfdata の作業ツリーを入れて流す（下の「足し方」の 3）。
4. tebunko-perfdata に PR を出す。マージはマージコミットで行う（PR の最後のコミットを main の履歴に残し、tebunko が固定したコミットをいつでも取れるようにするため）。
5. tebunko で、`tests/testdata/xlsx_corpus.pin` をその PR の最後のコミットに上げ、`manifest.tsv` の変更と一緒に PR を出す。CI はそのコミットを取ってきて確かめる（tebunko-perfdata の PR がマージされる前でも、PR のブランチから取れる）。

作る道具（`make_xlsx_corpus.ps1`）の決まり:

- `-OutDir` は山と答えを置くフォルダ（`corpus/`・`save/`・`local/` の親）。既定はテストが読む山（`TEBUNKO_XLSX_CORPUS` の `xlsx_answers/` か `work/xlsx_corpus/xlsx_answers/`）。`corpus/` の無いフォルダには書かない（ほかの道具で作ったブックは作れず、途中までの山ができるため）。
- ブックごとに「仕様の印」（ZIP を直に書くブックは書くバイト列、Excel で作るブックは作る手順の文、ほかの道具のブックはファイル）の SHA-256 を `manifest.tsv` に書く。前と印が同じブックは作り直さない（バイナリの差分を出さない）。印が変わったブックだけ、答えも作り直す。
- `-Only <名前>`（ワイルドカード・`,` で複数）は名前に合うブックだけ、`-Force` は印が同じでも作り直す、`-NoExcel` は ZIP を直に書くブックと期待の表だけ、`-ManifestOnly` は期待の表だけを書き直す。作り終えていないブック（Excel を使わなかったなど）は、期待の表の印を前のまま（無ければ `pending`）にし、次に作り直す。
- ZIP を直に書くブックは、時刻を固定し、乱数は種を決めたもの（同じ仕様なら同じバイト列）。`docProps\core.xml` を書かないので、作成者名は入らない。
- Excel で作るブックは一時フォルダで作り、`scrub_personal.ps1` で作成者名・保存先のパス・プリンターの設定・コメントの作成者の表示名を取り除いてから置く（[tests/testdata/README.md](../../../tests/testdata/README.md) の「生成」）。
- Excel を起こす間だけ Office のユーザー名を `test` にし、Excel を止めた後に元に戻す（`office_user.ps1`。`make_testdata.ps1` と同じやり方。控えは `make_xlsx_answers.ps1` と同じ `%TEMP%\tebunko_xlsx_answers_office_user.json`）。`Application.UserName` には書かない（書くとレジストリに残り、使う人の Office のユーザー名が変わったままになる）。
- Excel は自分で起こした 1 本だけを使い、終わりにその Process だけを止める（名前では止めない）。空きメモリが 1 GB を切ったら止まる。
- Excel が開けないブック（仕様の誤り）は、答えを作らずに警告を出して続ける。書式コードは Excel が受け付けるものだけにする（受け付けない書式が 1 つでもあると、Excel はブックを開かない）。
- この PC の Excel（日本語）は、COM の `Range.NumberFormat` も地域の設定の書き方（`G/標準`・`[赤]`）で受け渡しする。Excel で作るブックで書式を付けるときは `NumberFormatLocal` を使う。`Value2` は、前に渡した値の型に引きずられて落ちることがあるので、1 つの値は IDispatch で直に置く（`setCorpusValue`）。

### ほかの道具で作ったブック

`corpus/tool_openpyxl*.xlsx` は openpyxl 3.1.5（Python 3.15）で作った固定の入力で、生成器は作らずに印だけを数える。作り直すときは次のスクリプトを流し、できたファイルを tebunko-perfdata の `xlsx_answers/corpus/` に置いて `make_xlsx_corpus.ps1` を流す（作成者は `test`。上の「作り直し」）。xlsxwriter・LibreOffice・Google スプレッドシートの形は、`docProps/app.xml`・`calcPr`・式の保存値などの特徴を ZIP を直に書いてまねる（`tool_*_like`）。

```python
# python make_openpyxl.py <出力フォルダ>
import datetime, sys, openpyxl
FIXED = datetime.datetime(2026, 1, 1)

def new_book():
    wb = openpyxl.Workbook()
    wb.properties.creator = wb.properties.lastModifiedBy = "test"
    wb.properties.created = wb.properties.modified = FIXED
    return wb

def values_book(path):          # 値と書式（文字・整数・小数・真偽・0.00・#,##0・0%・"約"0・0.00E+00・日付・時刻・和暦・@・# ?/?）
    wb = new_book(); ws = wb.active; ws.title = "openpyxl"
    for row in [("文字", "abc", "全角ＡＢＣ", " 前後 ", "改行\nあり"), ("整数", 0, 1, -1, 1234567890123),
                ("小数", 0.5, 1234.5678, -0.0004, 1e-10), ("真偽", True, False, None, None)]:
        ws.append(row)
    formats = [("0.00", 1234.5678), ("#,##0", -1234.5678), ("0%", 0.125), ('"約"0', 99.5), ("0.00E+00", 12345.678),
               ("yyyy/mm/dd", datetime.datetime(2025, 1, 1)), ("h:mm:ss", datetime.time(18, 30, 15)),
               ("yyyy/m/d h:mm", datetime.datetime(2025, 1, 1, 18, 0)), ('[$-411]ggge"年"m"月"d"日"', datetime.date(2019, 5, 1)),
               ("@", 123), ("# ?/?", 1.25)]
    r = ws.max_row + 1
    for i, (fmt, value) in enumerate(formats):
        ws.cell(row=r + i, column=1, value=fmt)
        ws.cell(row=r + i, column=2, value=value).number_format = fmt
    wb.save(path)

def formula_book(path):         # 式（openpyxl は保存値を書かない: <f>A1*2</f><v/>）
    wb = new_book(); ws = wb.active; ws.title = "式"
    ws["A1"], ws["A2"], ws["B1"], ws["B2"], ws["C1"] = 1, 2, "=A1*2", "=SUM(A1:A2)", '="x"&A1'
    wb.save(path)

def isodate_book(path):         # iso_dates（t="d" のセル）
    wb = new_book(); wb.iso_dates = True; ws = wb.active; ws.title = "日付"
    ws["A1"] = "日付"; ws["B1"] = datetime.datetime(2025, 1, 1, 12, 30); ws["B1"].number_format = "yyyy/m/d h:mm"
    wb.save(path)

out = sys.argv[1]
values_book(out + "/tool_openpyxl.xlsx"); formula_book(out + "/tool_openpyxl_formula.xlsx"); isodate_book(out + "/tool_openpyxl_isodate.xlsx")
```

## 期待の表（`manifest.tsv`）

BOM 付き UTF-8・CRLF の TSV。1 行が 1 冊（前からある試験ブックも含む）。テストは冊数・理由・印をここから取り、テストに書き写さない。前からある試験ブック（`books/`・`reroute/`）の行は手で書き（ブックを足したら行も足す）、`make_xlsx_corpus.ps1` はそのまま写す。合成の山（`corpus/`）の行は `make_xlsx_corpus.ps1` が仕様の表から書く。中身のあるシートが無いブック（Excel が答えを書かない）と、Excel が開かない書式のブックは、`answers` を `-` にする。

| 列 | 意味 |
|---|---|
| `book` | 置き場からの相対パス（`corpus/` で始まるものは tebunko-perfdata の `xlsx_answers/`、ほかは tebunko の `tests/testdata/xlsx_answers/`） |
| `expect` | `read`（C# の読み手が読み、答えと同じ字）か `reroute: <理由>`（読まずに Excel に回す。末尾の `*` は前方一致） |
| `flags` | 読み手の印（`foreign` = Excel 以外の道具のブック・`volatile` = 揮発性の関数・`cf-numfmt` = 表示形式を変える条件付き書式・`objects` = 図形などの読み手が要る）。`pclocale` は PC の地域の設定で結果が変わるブック（テストの冊数に入れない） |
| `answers` | ある答え（`save`・`local`・`display`） |
| `except` | 同じにできないと決めたセル（`<シート>!<セル>`）。テストは除いて比べ、違うままであることも確かめる |
| `findmiss` | `local` の字で Excel の検索（`Range.Find`）をしても当たらないと分かっているセル。`*` はブック全部を確かめない（`Local:=True` のテキスト保存と画面の表示が、暦（ヒジュラ暦・仏暦）やタイ語の名前でわざと違うブック） |
| `maker` | 作り方（`legacy`・`zip`・`excel`・`roundtrip`・`fixed`） |
| `spec` | 仕様の印 |
| `dims` | 持っている軸の値の ID（下の表） |
| `note` | 説明 |

使うテスト:

- `tests/tebunko/core/native_xlsx.Tests.ps1` … 答えのあるブックを前の字の型と画面の表示の字の型で読み、`save/`・`local/` と比べる。期待・理由・印を確かめる。ファイルと表の行が置き場ごとに 1 対 1 であることも確かめる。
- `tests/tebunko/indexer/extract_office.Tests.ps1` … 取り込みの道（`ingestWorkbook`。Office を持たないワーカー）で、`read` で `local` の答えのあるブックを全部取り込み、書いたシートの TSV が `local/` とバイト単位で同じ（`except` のセルは除く）。`reroute` のブックは何も書かずに Excel の持ち主に回り、ログの理由が `expect` と同じ（DLL のある run だけ）。
- `tests/tebunko/indexer/xlsx_answers.Tests.ps1` … 答えがそろっていること・個人の情報が残っていないこと（`Io`）。製品の Excel の道で読んで `local/` と同じ字・`local/` の字で `Range.Find` が当たること（`Office`）。`Range.Find` はブックごとに Excel を起こし直すので、既定では前からある試験ブックと、合成のブックは軸の群（`dims` の先頭の語）ごとに `manifest.tsv` の順で最初の 1 冊だけを確かめる。全部（約 2 時間）は環境変数 `TEBUNKO_XLSX_FIND_ALL=1` を付けて流す。
- `tests/tools/compare_xlsx_paths.Tests.ps1` … 影の運転の道具の冊数・Excel に回す理由の数を、表から数えたものと比べる。
- `tests/testdata/make_xlsx_corpus.Tests.ps1` … ZIP を直に書くブックを作り直すと、置いてあるブックとバイト単位で同じ。仕様の印と `corpus/` の行が、仕様の表から作るものと同じ（Excel は使わない）。

どれも、山が無い手元では `corpus/` のブックを飛ばし、CI では失敗にする（上の「取ってくる」）。

## 軸と値の一覧

`dims` の ID ごとに、その値を持つブック。`books/`・`reroute/` は前からある試験ブック、ほかは `corpus/`。`manifest.tsv` の `dims` の ID は、全部この一覧に載せる（`tests/meta/xlsx_corpus_dims.Tests.ps1` が確かめる）。

### 書式

| 軸 | 値 | ブック（`dims`） |
|---|---|---|
| 組み込みの番号 | 0〜22・27〜58（C# の表にあるもの。東アジアの 27〜36・50〜58 を含む）× 数値と日付、1904 年起点 | `nf_builtin`・`nf_builtin_1904`（`nf.builtin`） |
| | 書式コードの無い 23〜26・59〜163（東アジアの 59〜81 を含む） | `nf_builtin_unknown`（`nf.builtin.unknown`） |
| | 組み込みの番号に書式コードも書いたもの | `builtin_override`・`nf_builtin_override`（`nf.builtin.override`） |
| | 組み込みの 41〜44 番（会計）に `\` の無い書式コードを書いたもの（日本語の形・英語の形） | `nf_builtin_4144_ja`・`nf_builtin_4144_us`（`nf.builtin.override.acct`） |
| 書式の総当たり | 組み込みとユーザー定義の書式 × 数値（範囲の外の書式もわざと含むので回る） | `matrix_number`・`matrix_number_1904`（`nf.builtin`・`nf.custom`） |
| | 影の運転で食い違った書式と値 | `format_cases`・`format_cases_1904`（`nf.cases`） |
| ユーザー定義の文法 | 1〜4 区切り・色・接頭と接尾の文字・整数と小数の桁（`0` `#` `?`）・千単位の `,` と割る `,`・`%`・`_x`・`*x`（種を決めて 400 個） | `nf_num_0`〜`nf_num_3`（`nf.num.grammar`・`nf.sections`・`nf.color`・`nf.literal`・`nf.scale`・`nf.percent`・`nf.fill`・`nf.pad`） |
| | 整数の桁の無い書式（`.00`・`.0,`・`.##`・`.0%`） | `nf_no_int_digits`（`nf.noint`） |
| 指数 | `E+` `E-` `e+` `e-`・仮数と指数の桁 | `nf_exponent`（`nf.exponent`） |
| | 指数の区切りの千単位で割る `,`（`0.,E+0`・`0,E+0`） | `nf_exponent_scale`（`nf.exponent.scale`） |
| 分数 | `?/?`・`??/??`・`#/8`・`/100`・整数の部分の有無 | `nf_fraction`（`nf.fraction`） |
| | 整数の部分に 2 桁以上の `0`・`?`（`00 ?/?`・`0,000 ?/?`） | `nf_fraction_intdigits`（`nf.fraction.intdigits`） |
| | 分子か分母の桁に `0` のある分数（`# 0/00`）・分子の大きい仮分数・分母を決めた分数で分子が半分の近く（回す） | `fraction_zero`（`nf.fraction.zero`）・`rr_fraction_zero_num`（`nf.reroute.fractionzero`）・`fraction_large`（`nf.fraction.large`）・`rr_fraction_large_int`（`nf.reroute.fractionlarge`）・`fraction_half`（`nf.fraction.half`） |
| `%`・`‰`・割る `,` | `0%`・`0‰`（文字）・`#,##0,,` | `nf_percent_scale`・`nf_percent_large`（`nf.percent`・`nf.permille`・`nf.scale`・`nf.percent.large`） |
| 条件 | `[>=100]`・`[<0]`・`[=1]`・`[<>0]`・色と条件の順 | `nf_condition`（`nf.condition`） |
| | どの条件にも合わない値（回す） | `rr_condnone`（`nf.reroute.condnone`） |
| | 条件と `@` の区切り（`[<0]0;@`・`[=0]"zero";@`） | `nf_condition_at`・`cond_at`（`nf.condition.at`） |
| | 条件の無い区切りが 2 つ以上（`[=-1]"マイナス一";0;0`） | `rr_condrest`（`nf.condition.rest`） |
| | 2 区切りで、境目が 0 以下の条件と負号（`[>0]0;-0`・`[>0]0;"▲"0`・`[<-5]0;0`・`[<=-1]"a";"b"`・1904 年起点の `[>0]h:mm;-h:mm`） | `nf_cond2_sign`・`nf_cond2_sign1904`（`nf.condition.sign`） |
| | 負の区切りで 0 に丸まる負の値（`[<=0]"▲"0;0`・`[>=0]"a"0;[<-10]"b"0;"c"0`。条件の区切り 1 つだけの `[<=0]0` は、絶対値で選び直すとどの条件にも合わないので回す） | `nf_cond_round_zero`・`rr_cond_round_zero_single`（`nf.condition.roundzero`） |
| | 境目の値が 15 桁を超える（`[>1.0000000000000002]`・`[<12345678901234567]`） | `nf_condition_digits`（`nf.condition.digits`） |
| 色 | `[Red]`・`[Color10]`・大文字と小文字 | `nf_color`（`nf.color`） |
| 通貨と言語（数値の区切り） | `[$¥-411]`・`[$€-407]`・`[$₩-412]`・会計 | `nf_currency`（`nf.currency`・`nf.locale.num`） |
| 言語の指定（数値の区切り） | 字に効かないもの（`[$-1000000]`・`[$-1010409]`・`[$-ja-JP]`・`[$-en-US]`） | `nf_numeral`（`nf.locale.numeral`） |
| | 数字の形を変えるもの（`[$-2000000]`・`[$-2010000]`・`[$-3000000]`・`[$-D07041E]`）・システムの日付と時刻（`[$-x-sysdate]0`・`[$-x-systime]0`） | `rr_numeral_shape`・`rr_sysdate_number`（`nf.locale.numeral.shape`・`nf.locale.numeral.system`） |
| 文字の部品 | `\` の文字・`"…"`・`_x`・`*x`・`!` | `nf_literal`（`nf.literal`・`nf.escape`・`nf.pad`・`nf.fill`） |
| 標準 | `General` の大文字と小文字・文字を付けたもの | `nf_general`（`nf.general`） |
| 区切り | 空の区切り・`;;;`・文字の区切り | `nf_sections`（`nf.sections`） |
| 文字（`@`） | `@` と文字・数値・真偽・エラー | `nf_text`・`matrix_text`（`nf.text`） |
| | 結果が 255 文字を超える | `nf_text_long`（`nf.text.long`） |
| | 日本語の既定の書式で `;@` で終わるもの × 文字と真偽（最後の `@` の区切りで読む） | `nf_at_default`（`nf.at.default`） |
| | 2・3 つの区切りの最後に `@`（`0;@`・`0;-0;@`・`0;@,`・`0;@"0"`）× 文字・真偽・数 | `nf_at_last`（`nf.at.last`） |
| | `@` が最後でない区切りにある書式・文字の区切りに数の部品（`0`・`#`・`?`・`.`・`%`・`/`）がある書式の文字（`0;0@`・`0;@%`。Excel はこの書式のブックを開かないので答えは無い） | `at_not_last`・`rr_textpart`（`nf.at.notlast`・`nf.at.textpart`） |
| 漢数字 | `[DBNum1]`〜`[DBNum3]` の数値・`[$-411]` との順 | `nf_dbnum`（`nf.dbnum`） |
| | 1 京以上の値（標準は回す） | `nf_dbnum_large`・`dbnum_large`（`nf.dbnum.large`） |
| | 標準の小さい値（桁を並べた字が 255 文字まで・超えるもの） | `nf_dbnum_general_small`・`rr_dbnum_general_tiny`（`nf.dbnum.small`） |
| | 411 でない言語の指定（`804`・`409`・`412`・`1010411`）の数値の区切り（中国語の漢数字・算用数字のままなどになるので回す） | `rr_dbnum_locale_num`（`nf.dbnum.locale.num`） |
| | `[DBNum3]` の日付・時刻 | `nf_dbnum_date`（`nf.dbnum.date3`） |
| | `[DBNum1]`・`[DBNum2]` の日付（回す） | `dbnum_date`（`nf.dbnum.date`）・`rr_dbnum2_date`（`nf.reroute.dbnumdate`） |
| | `[DBNum3]` と `[$-411]` の名前・日本語の月名、`[DBNum3]` と `[$-409]` の日付、`[DBNum1]`・`[DBNum2]` と `[$-411]` の日付 | `nf_dbnum3_locale_date`・`rr_dbnum3_monthname`・`rr_dbnum3_409_date`・`rr_dbnum12_locale_date`（`nf.dbnum.locale.date`） |
| 日付 | `y`・`yy`・`yyyy`・`m`〜`mmmmm`・`d`〜`dddd`・`aaa`・`aaaa` × 言語なし・`[$-411]`・`[$-409]` × 1900 年起点と 1904 年起点 | `nf_date_none`・`nf_date_411`・`nf_date_409`（と `1904`。`nf.date`・`nf.locale.none`・`nf.locale.411`・`nf.locale.409`） |
| | 仏暦の年 `b`・`bb`・`bbbb` | `nf_buddhist`（`nf.buddhist`） |
| | 暦の指定 `B1`・`B2`（回す） | `rr_calendar_b1`（`nf.reroute.calendar`）・`hijri_calendar`（`nf.calendar`） |
| | 9999 年 12 月 31 日を超えて丸め上がる値 | `nf_date_roundup`・`nf_date_roundup1904`（`nf.date.roundup`） |
| 時刻 | `h`・`hh`・`m`・`mm`・`s`・`ss`・`AM/PM`・`A/P`・`[$-411]` の午前/午後・秒の小数 | `nf_time`・`nf_time1904`（`nf.time`・`nf.ampm`・`nf.subsecond`） |
| 経過時間 | `[h]`・`[m]`・`[s]`・秒の小数・負の値 | `nf_elapsed`・`nf_elapsed1904`（`nf.elapsed`） |
| | 大きい値（1E+28 秒以上は回す） | `nf_elapsed_large`・`elapsed_large`（`nf.elapsed.large`） |
| 和暦 | `g`・`gg`・`ggg`・`e`・`ee`・`r`・`rr` | `nf_era`・`nf_era1904`（`nf.era`） |
| | `[$-409]` の区切りの `g`・`e`・`r` × 元号の境目 | `nf_era_409`（`nf.era.409`） |
| | 元年（Excel の既定の和暦の書式。`formatCode` は `[$]…`、`x16r2:formatCode16` に `[$-ja-JP-x-gannen]…`）× 元年の日付とほかの年の日付（和暦の年が 1 の値があると回す。元年でない `formatCode16` は読む） | `rr_xl_gannen`・`gannen_format16`・`gannen_years`・`book_views`（`nf.gannen`・`nf.formatcode16`） |
| 言語の指定（日付の区切り） | `[$-411]`・`[$-409]`（読む） | `locale_names`・`nf_date_411`・`nf_date_409`（`nf.locale.411`・`nf.locale.409`） |
| | 1 つ目の区切りだけに `[$-409]`（`[$-409]aaa;aaa`・`[$-409]h:mm A/P;h:mm A/P`）× 1900 年起点と 1904 年起点（読む） | `nf_locale_first_section`・`nf_locale_first_section1904`（`nf.locale.firstsection`） |
| | 読まない言語（言語ごとに 1 冊。Excel に回す）: `804`・`404`・`412`・`407`・`40C`・`809`・`41E`・`ja-JP`・`en-US`・`ja-JP-x-gannen`・`1010409`・`2000000`・`1000000`・`1060401`・`D07041E`・`x-sysdate` | `nf_locale_<言語>`（`nf_locale_804` など 16 冊。`nf.locale.804`・`nf.locale.404`・`nf.locale.412`・`nf.locale.407`・`nf.locale.40c`・`nf.locale.809`・`nf.locale.41e`・`nf.locale.ja-jp`・`nf.locale.en-us`・`nf.locale.ja-jp-x-gannen`・`nf.locale.1010409`・`nf.locale.2000000`・`nf.locale.1000000`・`nf.locale.1060401`・`nf.locale.d07041e`・`nf.locale.x-sysdate`） |
| システムの日付・時刻 | `[$-F800]`・`[$-F400]` | `system_date`（`nf.system`） |
| Excel が書く形 | 地域の設定の書式コード（`G/標準`・`[赤]`）と、ZIP を直に書いた書式を Excel が保存し直した形 | `book_xl_local_formats`（`nf.local.excel`・`nf.excel.normalized`）・`rt_*`（`form.excel.resave`） |

### 値

| 軸 | 値 | ブック | `dims` |
|---|---|---|---|
| 0 と -0 | `0`・`-0`（`<v>-0</v>`） | 数値の表のブック全部・`val_lexical` | `val.zero` |
| とても小さい値・大きい値 | `1E-300`・`2.2250738585072014E-308`・非正規化数・`1E+300`・`9.99999999999999E+307`・double の最大 | 数値の表のブック・`nf_value_edges`・`val_double_max`・`val_lexical` | `val.tiny`・`val.huge` |
| 15〜17 桁 | `123456789012345`〜`12345678901234567`・`0.30000000000000004`・30 桁の数 | 数値の表のブック・`val_lexical` | `val.digits` |
| 丸めの境目 | `.5`・`.005`・`2.675`・`1.005`・`99.995` | 数値の表のブック・`precision` | `val.round` |
| 日付 | 0・1・59・60・61（1900 年のうるう年の誤り）・2958465 と超える値・負の値・和暦の境目 | 日付の表のブック | `val.date.1900` |
| 1904 年起点 | 日付・時刻・経過時間・組み込み | `*1904`・`book_xl_rtl_1904` | `val.date.1904` |
| 1 に近い時刻 | `0.999988425925926`・`0.99999999`・秒の半分 | `nf_time` | `nf.time` |
| `<v>` の書き方 | `1.0`・`1e2`・`.5`・`5.`・`0001`・`1e-400`（`+1` は Excel が開かないので入れない） | `val_lexical` | `val.lexical` |
| 真偽 | `1`・`0`・`true`・`false` × 書式 | `val_bool`・`nf_text` | `val.bool` |
| | `1`・`0`・`true`・`false` のどれでもない（回す） | `bool_value` | `val.bool.malformed` |
| エラー | `#NULL!`〜`#N/A`・`#GETTING_DATA`・`#BUSY!` | `val_errors`・`nf_text` | `val.error` |
| | `#SPILL!`・`#CALC!`（保存値は `#VALUE!` で、本当のエラーは値のメタデータ） | `book_xl_spill_errors` | `val.error.spill`・`val.error.calc` |

### セルの持ち方

| 軸 | 値 | ブック | `dims` |
|---|---|---|---|
| 共有文字列と inlineStr | 同じ文字を両方で | `cell_strings` | `cell.sst`・`cell.inline` |
| リッチテキスト・ふりがな | `<r>`・`<rPh>`・共有文字列の `xml:space` の有無 | `cell_rich_phonetic` | `cell.rich`・`cell.phonetic`・`cell.sst.space` |
| 先頭の `'` | `quotePrefix` | `cell_quoteprefix` | `cell.quoteprefix` |
| 特殊な文字 | 制御文字（`_x0001_`）・`_x005F_`・サロゲートペア・絵文字・結合文字・右から左・ゼロ幅・CR・LF・タブ・NBSP・前後の空白 | `cell_strings`・`probe_layout` | `cell.text.escape`・`cell.text.surrogate`・`cell.text.combining`・`cell.text.rtl`・`cell.text.zerowidth`・`cell.text.crlf`・`cell.text.special` |
| 長い文字 | 32,767 文字（上限ちょうど・サロゲートで終わる・共有文字列） | `cell_long` | `cell.text.32767` |
| 数式 | 保存値（数値・文字・真偽・エラー・空の文字）・共有・配列・動的配列・データテーブル・構造化参照 | `cell_formulas`・`book_xl_formulas`・`book_xl_table` | `cell.formula`・`cell.formula.types`・`cell.formula.shared`・`cell.formula.array`・`cell.formula.dynamic`・`cell.formula.datatable`・`cell.formula.structured` |
| | 保存値の無い式・空の保存値（`<v/>`。openpyxl など） | `no_cached_value`・`empty_cached_value`・`tool_openpyxl_formula` | `cell.formula.nocache`・`cell.formula.emptycache` |
| | Excel 以外の道具のブックの、文字の式の空の保存値（`t="str"` の `<v></v>`。回す。Excel が保存したブックの空の文字の結果は読む） | `empty_cached_text`・`tool_xlsxwriter_like` | `cell.formula.emptycache.text` |
| | 揮発性の関数（答えは作らない） | `book_xl_volatile` | `cell.formula.volatile` |
| 日付の型 | `t="d"` | `date_cell`・`rr_date_cell_iso`・`tool_openpyxl_isodate` | `cell.datecell` |
| 値の無いセル | スタイルだけのセル・空の `<v>` | `cell_empty_styled` | `cell.empty.styled` |
| 値のメタデータ・知らない型 | `vm`・`t="x"` | `rich_value`・`unknown_cell_type` | `cell.richvalue`・`cell.unknowntype` |

### ブックとシートの作り

| 軸 | ブック | `dims` |
|---|---|---|
| 多いシート（120 枚）・変わったシート名（記号・空白・ファイル名に使えない字・`_x0041_`・31 文字） | `book_many_sheets`・`book_sheet_names` | `struct.sheets.many`・`struct.sheetnames` |
| 非表示・完全に非表示のシート・空のシート・作業中のシートが非表示（`bookViews` の無いブックの先頭のシート）か見える（非表示の 1 枚目と作業中の 2 枚目） | `book_hidden_sheets`・`book_xl_hidden_sheets`・`book_empty`・`book_views`・`hidden_active_sheet`・`rr_hidden_active_sheet` | `struct.hidden.sheet`・`struct.veryhidden`・`struct.sheets.empty`・`struct.hidden.active` |
| グラフシートと埋め込みのグラフ・ダイアログのシート・マクロのシート | `book_xl_chartsheet`・`objects`・`rr_dialog_sheet`・`form_xlsm_dialogsheet`・`macro_sheet`・`rr_intl_macro_sheet`・`form_xlsm_macrosheet` | `struct.chartsheet`・`struct.chart`・`struct.dialogsheet`・`struct.macrosheet` |
| 離れたセル（`XFD1`・`C20000`） | `book_sparse` | `struct.sparse` |
| 結合・非表示の行と列・アウトライン・フィルタ・名前 | `book_hidden_rowcol`・`book_xl_layout`・`book_defined_names`・`probe_layout` | `struct.merged`・`struct.hidden.rowcol`・`struct.hidden`・`struct.outline`・`struct.autofilter`・`struct.names` |
| テーブル（集計行）・外部リンク・ピボット | `book_xl_table`・`book_external_link`・`book_xl_pivot` | `struct.table`・`struct.table.totals`・`struct.externallink`・`struct.pivot` |
| コメント・スレッドのコメント・入力規則・ハイパーリンク・画像と図形・ヘッダー/フッター | `book_xl_comments`・`book_xl_validation_links`・`book_xl_images_shapes`・`book_xl_headerfooter`・`objects` | `struct.comments`・`struct.threaded`・`struct.validation`・`struct.hyperlink`・`struct.images`・`struct.shapes`・`struct.headerfooter` |
| 保護・条件付き書式（表示形式を変えるもの・アイコンだけ）・スパークライン・ユーザー設定の XML | `book_xl_protection`・`book_xl_condfmt`・`cond_format`・`book_xl_sparklines`・`book_xl_customxml`・`zip_unknown_parts` | `struct.protection`・`struct.condfmt`・`struct.condfmt.numfmt`・`struct.condfmt.icononly`・`struct.sparklines`・`struct.customxml` |
| 計算（わざと違う保存値・手動計算で古いままの保存値） | `calc_*`・`book_xl_manualcalc` | `book.calc`・`book.calc.manual` |
| 数式を表示するシート・右から左・ゼロを表示しない（3 つ以上の区切りのある条件つきの書式を含む） | `form_showformulas`・`show_formulas`・`book_rtl`・`book_xl_rtl_1904`・`book_zero_hidden`・`book_zero_hidden_cond`・`probe_layout` | `struct.showformulas`・`struct.rtl`・`struct.zeros`・`struct.zeros.cond` |
| パスワードで暗号化したブック（ZIP ではないので `not-zip` で回す） | `tests/testdata/office/Excel/異常系/読み取りパスワード付き.xlsx`（読み手のテストが確かめる） | （無い） |

### 保存の形と ZIP の書き方

| 軸 | ブック | `dims` |
|---|---|---|
| `.xlsx`・`.xlsm`・Strict Open XML・`.xls`（互換モード）から保存し直したもの・ZIP を直に書いたブックを Excel が保存し直したもの | ほとんど全部・`form_xlsm*`・`form_strict`・`strict`・`form_from_xls`・`rt_*` | `form.xlsm`・`form.strict`・`form.compat`・`form.excel.resave` |
| 無圧縮・データ記述子（印の有無）・ZIP64・UTF-8 の印と追加の欄とコメント・部品の順とディレクトリの項目 | `zip_stored`・`zip_descriptor`・`zip_descriptor_nosig`・`zip_zip64`・`zip_utf8_extra`・`zip_order` | `zip.stored`・`zip.descriptor`・`zip.zip64`・`zip.extra`・`zip.order` |
| 部品の名前と場所・`/` で始まる Target・styles.xml の無いもの・共有文字列と docProps の無いもの・知らない部品 | `zip_part_names`・`zip_absolute_target`・`zip_no_styles`・`zip_no_sst_docprops`・`zip_unknown_parts` | `zip.partnames`・`zip.nostyles`・`zip.nosst`・`zip.nodocprops`・`zip.unknownparts` |
| XML の書き方（CDATA・文字参照・コメント・BOM・`mc:Ignorable`・接頭辞・UTF-16・位置の無いセル）・壊れた XML | `xml_variants`・`xml_prefixed`・`xml_utf16`・`zip_no_refs`・`broken_xml` | `xml.cdata`・`xml.charref`・`xml.comment`・`xml.bom`・`xml.ignorable`・`xml.prefix`・`xml.utf16`・`xml.norefs`・`zip.broken` |
| ほかの道具（openpyxl・xlsxwriter・LibreOffice・Google スプレッドシートの形） | `tool_*` | `tool.openpyxl`・`tool.xlsxwriter`・`tool.libreoffice`・`tool.gsheets` |

### 範囲の外

| もの | 理由 |
|---|---|
| 日本語（ja-JP）以外の地域の設定・Excel の表示の言語 | 答えはメンテナの PC（日本語の Excel 16）で作る。地域の設定を変えられないので、ほかの設定の字は確かめられない（読み手は画面の表示の字の型で、ja-JP でなければ Excel に回す） |
| `.xlsb`・`.xls`・`.ods`・テンプレート（`.xltx`） | 読み手の範囲の外（影の運転の道具も `.xlsx`・`.xlsm` だけを数える） |
| `XFD1048576` までのセルの答え | 答えが 100 万行になり大きすぎる。上限ちょうどの位置は読み手のテストが ZIP を作って確かめる |
| Windows の予約名（`CON` など）のシート名 | 答えのファイルを置けない |
| マクロ（VBA）の部品の中身 | Excel の設定（VBA のプロジェクトへのアクセス）を変えないと作れない。`.xlsm` の形だけを持つ |
| データの型・`IMAGE` 関数・外部のデータの接続 | ネットワークが要り、開くたびに値が変わりうる |
| ユーザー設定のプロパティ（`docProps/custom.xml`） | 公開してはいけない内容の検査（`tools/check_commit.ps1`）が、試験ブックに置くのを止める |

## Excel に回す理由ごとのブック

`expect` が `reroute: <理由>` のブック。答えも作れるものは作り、読み手が読めるようになったら `read` に変えて比べる。

| 理由 | ブック |
|---|---|
| `unsupported-format: builtin:<番号>` | `nf_builtin_unknown` |
| `unsupported-format: locale:<言語>` | `nf_locale_<言語>`（`nf_locale_804` など 16 冊。`nf_locale_first_section`・`nf_locale_first_section1904` は読む）・`rr_numeral_shape`・`rr_sysdate_number` |
| `unsupported-format: atsection`・`textpart`（答えは無い） | `at_not_last`・`rr_textpart` |
| `unsupported-format: dbnumlocale` | `rr_dbnum_locale_num` |
| `unsupported-format: dbnumdate` | `dbnum_date`・`rr_dbnum2_date`・`rr_dbnum12_locale_date`・`rr_dbnum3_monthname`・`rr_dbnum3_409_date` |
| `unsupported-format: condat`・`condrest`・`condnone` | `cond_at`・`nf_condition_at`・`rr_condrest`・`rr_condnone`・`rr_cond_round_zero_single` |
| `unsupported-format: calendar`・`gannen` | `rr_calendar_b1`・`hijri_calendar`・`nf_buddhist`・`gannen_format16`・`rr_xl_gannen` |
| `unsupported-format: fractionzero`・`fractionlarge`・`fractionhalf`・`dbnumlarge`・`dbnumexp`・`elapsedlarge` | `rr_fraction_zero_num`・`fraction_zero`・`rr_fraction_large_int`・`fraction_large`・`matrix_number`・`matrix_number_1904`・`precision`・`fraction_half`・`dbnum_large`・`rr_dbnum_general_tiny`・`elapsed_large` |
| `hidden-active-sheet` | `hidden_active_sheet`・`rr_hidden_active_sheet` |
| `malformed: bool` | `bool_value` |
| `rich-value` | `rich_value`・`book_xl_spill_errors` |
| `no-cached-value` | `no_cached_value`・`empty_cached_value`・`empty_cached_text`・`tool_openpyxl_formula`・`tool_xlsxwriter_like` |
| `date-cell` | `date_cell`・`rr_date_cell_iso`・`tool_openpyxl_isodate` |
| `sheet-type: <種類>` | `macro_sheet`・`rr_intl_macro_sheet`・`rr_dialog_sheet`・`form_xlsm_macrosheet`・`form_xlsm_dialogsheet` |
| `strict`・`show-formulas`・`cell-type: x`・`FormatException`・`XmlException` | `strict`・`form_strict`・`show_formulas`・`form_showformulas`・`unknown_cell_type`・`bad_number`・`broken_xml` |

## 足し方

1. 軸の値を足すときは、仕様の表（`xlsx_corpus_spec.ps1`）の値の並び・書式の並びに足すか、族ごとの小さいブックを足す。Excel で作る形は `xlsx_corpus_excel_spec.ps1` に手順を足す。`dims` に軸の値の ID を書き、この一覧にも足す（載っていない ID は `tests/meta/xlsx_corpus_dims.Tests.ps1` が見つける）。
2. 上の「作り直し」のとおり、`make_xlsx_corpus.ps1 -OutDir <tebunko-perfdata>\xlsx_answers` を流す（印の変わったブックだけが作り直される）。Excel が開かないブックは警告が出るので、書式や値を直す。
3. 環境変数 `TEBUNKO_XLSX_CORPUS` に tebunko-perfdata の作業ツリーを入れ、読み手のテスト（`.\tests\run.ps1 -Tag Io -Path tests\tebunko\core\native_xlsx.Tests.ps1`。DLL を作ってから）で食い違いを見る。直すなら読み手を直し、Excel に回すなら `expect` を `reroute: <理由>` にし、同じにできないと決めたセルは `except` に書く。
4. 足したブックと答えの差分は tebunko-perfdata の PR に、期待の表の差分と pin は tebunko の PR に載せ、変わった字が意図どおりかを確かめる。
