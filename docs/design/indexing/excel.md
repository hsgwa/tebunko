# Excel

扱うこと: Excel ブックのセルの表示値の抽出（C# の部品の読み手か COM）、TSV への整形仕様、図形・コメント・ヘッダー・フッターの文字の読み取り（ファイルを直接読む）。扱わないこと: Word・PowerPoint の抽出（[Word・PowerPoint の共通処理と Office アプリの管理](office-apps.md)・[Word](word.md)・[PowerPoint](powerpoint.md)）。先に読むページ: [インデックス作成](index.md)。

Excel ブックから、セルの表示値（C# の部品の読み手で読むか、Excel の COM で書き出す）と図形・コメント・ヘッダー・フッターの文字（ファイルを直接読む）を抽出して TSV にする処理（[Excel の取り込みの入口](#excel-の取り込みの入口ingestworkbook)・[Excel の抽出処理](#excel-の抽出処理extractworkbook)・[Excel の図形・コメントの読み取り](#excel-の図形コメントの読み取りreadxlsxobjectunits)）と、Excel が書き出したテキストの整形仕様（[TSV 整形仕様](#tsv-整形仕様prettytsv--formattsv)）を扱う。

## Excel の取り込みの入口（`ingestWorkbook`）

Excel のブックの取り込みは `ingestWorkbook`（`extract_office.ps1`）から入る。新形式のブック（`.xlsx`・`.xlsm`）は、C# の部品（DLL）があれば、先に C# の読み手（[C# の部品（DLL）の「.xlsx のブックの読み手」](../structure/native.md#xlsx-のブックの読み手t1-抽出の一部)）で読む。C# が読むのは、今の索引の字（Excel のテキスト保存 → `formatTsv`）と同じ字になるとテストで確かめた範囲だけ（下の [字の食い違い](#字の食い違い)）。範囲の外のブック・旧形式とバイナリ形式（`.xls`・`.xlsb`）・DLL が無いときは、今までどおり Excel で読む（[Excel の抽出処理](#excel-の抽出処理extractworkbook)）。本文インデックスの形・抽出版は、どちらの道でも同じ。

```mermaid
flowchart TD
    A["ingestWorkbook"] --> B{".xlsx・.xlsm で、C# の部品がある？<br>（Excel の持ち主に回されたブックは見ない）"}
    B -- はい --> C["readWorkbookWithNative<br>作業フォルダにコピー → readNativeXlsx"]
    C --> D{"getXlsxNativeRoute<br>C# の字で取り込む？"}
    D -- はい --> E["シートの TSV を書く<br>図形などがあれば readWorkbookObjects"]
    D -- "いいえ（理由の名前）" --> F{"Excel を使える？"}
    B -- いいえ --> F
    F -- "はい（Excel の持ち主・司令のスレッド）" --> G["extractWorkbook（Excel）"]
    F -- "いいえ（Office を持たないワーカー）" --> H["「Office が要る」の例外<br>→ 司令が Excel の持ち主に回し直す"]
```

- **渡し先:** 司令は、C# の部品を使えるか（`getNativeCore`）を 1 回だけ決め、`getIngestApp` に渡す（`getIngestApps`）。使えるなら `.xlsx`・`.xlsm` は Office を持たないワーカーに渡し、使えないなら今までどおり Excel の持ち主に渡す（[取り込みの並列化](parallel.md)）。取り込みのワーカーは司令の結果を受け取る（決め直さない）。
- **Excel に回すかの決め方:** C# の読み手が読まなかった（`Done` が偽）ブックは、理由の種類（`Reason` の `:` より前。例 `not-zip`・`strict`・`unsupported-format`・`show-formulas`・`size`・`XmlException`）を名前にして回す。読んだブックの印（揮発性の関数のセル・Excel 以外の道具が作ったブック・表示形式を変える条件付き書式）は、今は回さず C# の字で取り込む（揮発性の関数と Excel 以外の道具は、保存された値で読むと決まっている）。回す範囲は判断層の `getXlsxNativeRoute` と、回す印の一覧 `$xlsxExcelMarks`（`indexer_decide.ps1`。今は空）で決める。印のあるブックも回すときは、印の名前（`volatile`・`foreign-calc`・`conditional-number-format`）を一覧に足す。C# で読む範囲を広げるときは、先に試験ブックと答えを足してから C# の読み手の見分けを直す。
- **回し方:** Office を持たないワーカーは「Office が要る」の例外（`${officeRequiredMessage}`）にし、司令が同じファイルを Excel の持ち主（`getRerouteApp`）に渡し直す（Word・PowerPoint の回し直しと同じ仕組み）。Excel の持ち主は、回されたブックを C# で読み直さずに Excel で読む（`Task.Office` が真のファイル。`$script:officeAssigned`）。司令のスレッドで取り込むとき（ワーカーの数が 0）は、その場で Excel で読む。Office の無い PC では、回したブックは今までと同じ文言で失敗になる。
- **書くもの:** シートの TSV は、C# が返した中身（`formatTsv` の後と同じ字）の末尾に CRLF を足し、シート名（`toIndexFileName`）の取り込みの TSV として書く（`writeIngestTsv`。Excel の道の `writeExcelSheetTsv` と同じ中身。取り込みのワーカーでは作業フォルダに書かずメモリに集めて司令に渡す。[入れ替えと書き出し](../index-data/publish.md#取り込んだ本文をメモリで司令に渡す)）。空のシートは書かない。図形・コメント・ヘッダー/フッターは、C# の読み手が要ると返したとき（`NeedsObjectReader`）だけ、今の道と同じ読み手（`readWorkbookObjects` → `readWorkbookObjectUnits`）で読んで書く。作業フォルダのコピーは、読んだ後に消す（`invokeWithSourceCopy`）。
- **ログ:** 取り込みの始めの 1 行は、DLL を使うとき `Word・PowerPoint の文書と Excel のブック（.xlsx・.xlsm）は、C# の部品（DLL）で読みます。`。Excel に回したブックは、ファイルごとに `    Excel で読みます（高速化モジュールで読めない作り: <理由>）` を 1 行書く（理由は C# の読み手の理由の全文か印の名前。Excel の持ち主に回したときは、回し直し先の結果のログの頭に付ける。[警告・お知らせ](log-warnings.md)）。取り込みの終わりに、C# で読んだ件数と Excel に回した件数（理由の名前ごと）を 1 行書く（`Excel のブック: C# の部品で読んだ <数> 件 / Excel に回した <数> 件（<理由> <数>・…）`。`IngestTiming` の `AddNativeXlsx`）。受け渡しの口の `StageTimings.NativeXlsx` と perf の取り込みの結果（`NativeXlsxReads`）にも同じ件数を出す。
- **確かめ:** `tests/tebunko/indexer/extract_office.Tests.ps1`（道の選び方は Mock で DLL の有無によらず。DLL のある run では、試験ブック（`tests/testdata/xlsx_answers`）を取り込んで、書いた TSV が Excel の答え（`save/`）とバイト単位で同じか、決めた理由で Excel の持ち主に回るか）と、`tests/tebunko/indexer/indexer.Tests.ps1`（DLL のある run で、起動口から .xlsx・.xlsm を Excel なしで取り込む。取り込みのスレッドの有無で本文インデックスが同じ）。

**課題:**

- 回す範囲は、試験ブックで確かめた範囲だけで決めている。メンテナの手元のブックでの突き合わせ（影の運転。下の [字の食い違い](#字の食い違い)）の結果を見て、Excel に回す条件を直す。
- 前に「Excel が無い」などで失敗した `.xlsx` は、ほかの失敗と同じく、再取り込みを選んだときに読み直す（自動では読み直さない）。
- C# の読み手はシートの部品を丸ごと文字列にして読むので、取り込みは小さい上限（部品 32 MB・合計 96 MB。`getXlsxNativeReadLimits`）を渡し、超えたブックは Excel に回す。大きいブック 1 冊のメモリのピークは、まだ perf で測っていない。
- 回すブックは、C# の道と Excel の道で元のファイルを 2 回コピーする（Excel の持ち主に回すときも、司令のスレッドでその場で Excel で読むときも）。
- 1 件の時間の上限（中止の印）は C# の読み手にはまだ無い（Word・PowerPoint の C# の読み手と同じ）。Excel の見張り（制限時間）は Office を使うファイルの間だけ働く。

### 字の食い違い

同じセルを、2 つの別の作り（C# の読み手と Excel）が文字にする。その文字が違うこと。

| セル | 画面の表示 | 今の索引（Excel のテキスト保存。英語（米国）の規則） | C# の読み手 |
|---|---|---|---|
| 組み込みの日付の書式 | `2025/1/1` | `1/1/2025` | どちらにも作れる |
| 組み込みの通貨の書式 | `¥-1` | `($1)` | どちらにも作れる |
| `=TODAY()` | 今日の日付（開くと計算し直す） | 今日の日付 | 最後に保存したときの日付 |
| 列の幅が足りないセル | `####` や指数の表示 | 幅に関係ない値 | 幅に関係ない値 |
| 表示形式を変える条件付き書式 | 条件に合う書式 | 元の書式 | 元の書式（テキスト保存と同じ。Excel に回さない。印だけ付ける） |

- 困ること: 索引の文字が違うと、同じ語で探しても当たる・当たらないが変わる。DLL のある PC では `2025/1/1` で当たり、無い PC では当たらない、ということが起きることがある。
- 今の製品にも、もう食い違いがある: 画面は `2025/1/1`、索引は `1/1/2025`。[これからの形](#これからの形検討中) の「画面の表示」への切り替えは、これを直すための決定。
- C# の読み手は、試作で今の索引の文字と 1 文字も違わない所まで作れた（試した範囲: 202 の書式 × 24 の数値など）。

**方針（メンテナの決定）: 2 つの経路の文字は、可能な限り同じにする。同じであることはテストで担保する。**

- **C# が読むのは、テストで Excel と同じ字になると確かめた範囲だけ。** 範囲は「書式・関数・ブックの作り」の一覧として持ち、ブックの中身から見分ける。範囲の外のブックは、DLL があっても Excel に回す。どちらの環境でも Excel が読むので、字は同じになる。
- **テストの形:** 試験ブックと、Excel が出した答えをリポジトリに置く。CI（Office なし）で、C# の読み手の出力を答えと毎回比べる。Office のある PC では、同じ試験ブックを Excel の経路でも流し、答えと合うことを確かめる（答えの作り直しもここで行う）。範囲を広げるときは、先に試験ブックと答えを足す。
- **現場での確かめ（影の運転）:** メンテナの手元のブックで、同じブックを両方で読み、不一致の件数と「どの書式でずれたか」だけを見る（決定）。試験ブックに無い書式を見つけるため。C# で読めずに Excel に回る割合も、ここで測る。道具は `tools\compare_xlsx_paths.ps1`（回し方と記録の見方は [単体テスト（Office）の「影の運転」](../testing/unit-office.md#xlsx-の-2-つの読み手の突き合わせ影の運転)）。
- **同じにできないと分かっているもの（例外として書く）:**
  - 揮発性の関数（`TODAY` など）: C# は保存された値、Excel は開いたときの値。保存された値でよいと決まっている。
  - Excel 以外の部品が作ったブック: 同じ。
  - 元のフォルダに届かないインデックス（zip で取り込んだもの・検索だけのもの）と、前の版の zip を後から取り込んだもの: 「画面の表示」の切り替えで取り込み直せないので、前の字のまま残る。同じワークスペースで日付などの字が混ざることがあることを受け入れ、リリースの案内に書く。

| 課題 | 起きると | 対策 |
|---|---|---|
| .xlsx の字が C# と Excel で食い違う | DLL の有無で索引の文字が変わる | C# が読む範囲をテストで確かめた所に限る |

## Excel の抽出処理（`extractWorkbook`）

```mermaid
sequenceDiagram
    autonumber
    participant S as tebunko/indexer.ps1
    participant X as Excel.Application
    participant WB as ブック（作業領域のコピー。読み取り専用）
    participant T as 作業領域（work/tmp/#lt;PC の鍵#gt;/#lt;PID#gt;）
    participant I as work/store/content
    participant L as 取り込み一覧（work/store/ingest_status.tsv）

    S->>T: 作業領域を空にする
    S->>T: 元ブックを同じファイル名（長すぎれば source.#lt;拡張子#gt;）でコピー<br>（copyFileShared。ほかのアプリの読み書きを妨げない共有モードで読む）
    opt コピーが新形式（ZIP）
        S->>T: 図形・コメント・ヘッダー・フッターの文字を ZIP から直接読む（readWorkbookObjectUnits。DLL があれば C#、無ければ readXlsxObjectUnits）
    end
    opt コピーが新形式（ZIP）でない
        S->>S: 暗号化の種類を判定する（getOfficeFileProtection）
        alt IRM・秘密度ラベルの暗号化（Rights）
            S->>L: Excelを起動せずに失敗（throwProtectionFailure）
        else 形式の分からないバイナリ（Unknown）で予備が無効
            S->>L: Excelを起動せずに失敗
        end
    end
    S->>X: Workbooks.Open(コピーのパス, UpdateLinks=0, ReadOnly=True, Password="dummy", ...)
    X-->>S: ブック（コピー）
    opt Unknown（形式の分からないバイナリ）で予備が有効
        S->>S: Workbook.FileFormat がテキスト・HTML・CSV等でないことを確かめる（testWorkbookFormat）
    end
    loop Visible = -1（表示）の各ワークシート
        S->>WB: 使用範囲と、値・数式のある最後の行・列を調べる<br>（copyDataRangeToTempSheet）
        alt 余分なセルが $excelExtraCells（100 万）以上
            S->>WB: 一時シートを追加し、データの範囲だけを<br>同じ位置（行・列）にコピーする
        end
        S->>WB: 書き出すシートの UsedRange.Row / UsedRange.Column を控える
        S->>WB: Worksheet.Activate() / SaveAs(sheet#lt;N#gt;.tmp, 42 = xlUnicodeText)
        WB->>T: UTF-16LE タブ区切りテキスト（セルの表示値。UsedRange の左上から）
        S->>WB: 一時シートを削除する（次のシートの Index を保つ）
    end
    S->>WB: Close(SaveChanges=False)
    loop 保存した各シート
        S->>T: formatTsvFile(UsedRange の行・列) → #lt;場所#gt;.tsv の本文をメモリに集める（writeExcelSheetTsv・writeIngestTsv。内容が空なら集めない）
    end
    S->>T: 図形・コメント・ヘッダー・フッター → #lt;シート名#gt;[shape].tsv・#lt;シート名#gt;[comment].tsv・#lt;シート名#gt;[header_footer].tsv の本文をメモリに集める
    S->>I: 集めた本文を司令にメモリで渡す（collectIngestBook）<br>本文インデックスへは、フォルダの取り込みが終わってから入れる（publishIndexFolders）
    S->>L: 当該ファイルの行（状態 = 済、TSV数、抽出版）を追記
    alt 途中で例外が発生
        S->>L: 当該ファイルの行（状態 = 失敗、エラー）を追記
        S->>X: Excel を終了（次のファイルで起動し直す）
        Note over S: 『取り込みに失敗しました: #lt;理由#gt;』を赤字表示
    end
```

補足:

- Excel は `Visible` / `DisplayAlerts` / `EnableEvents` / `ScreenUpdating` / `AskToUpdateLinks` を無効にし、`AutomationSecurity = 3`（マクロ無効）で起動する。
- **暗号化されたファイルの判定**（[暗号化されたファイルの判定](office-apps.md#暗号化されたファイルの判定office_protectionps1office_protection_viewps1)）: コピーが ZIP でないとき、開く前に種類を判定する。IRM・秘密度ラベルの暗号化（`Rights`）は Excel を起動せずに失敗にする（サインイン画面を防ぐ）。パスワード付き（`Password`。既定のパスワード（`VelvetSweatshop`）で暗号化されたブックを含む）は、今までどおりダミーのパスワードで `Workbooks.Open` に任せる（Word・PowerPointと違い、Excelは開かせずに失敗にしない。既定のパスワードのブックを開けなくしないため）。「形式の分からないバイナリ」（`Unknown`）は、アプリごとの予備の切り替え（`${officeFallbackEnabled}`）が無効なら Excel を起動せずに失敗にし、有効なら開いた後の `Workbook.FileFormat` がテキスト・HTML・CSV等でないことを確かめる（`testWorkbookFormat`。中身がHTMLの `.xls` 等、`Text` の種類には当てない）。パスワード付きブックはダミーのパスワードを渡して開くため、ダイアログを出さずに例外となり、取り込み一覧に「失敗」と記録される。
- **元のファイルに影響を出さない**: 元のブックは開かず、常に作業領域へコピーしてからコピーを開く（インデックスを作る全てのファイルに共通の方針。[取り込みの流れ](index.md)）。効果として、Excel で開いている間（大きなブックでは数分）も、元のファイルを利用者が上書き保存・移動・削除できる。コピーは `copyFileShared`（`scripts/shared/core/fs.ps1`）で行い、元のファイルを読み取りだけ・共有モード `ReadWrite | Delete` で開く。`File.Copy` と違い、コピー中もほかのアプリ・利用者の書き込みを妨げず、利用者が編集中（書き込みで開いている）のファイルもコピーできる。コピーは通常の属性（読み取り専用を付けない）で作り、ブックを閉じた後に削除する。
- コピーのファイル名は、ファイル名を参照する数式（`CELL("filename")` 等）の表示値が変わらないよう元のブック名と同じにする。Excel は長いパスのファイルを開けない（Microsoft 365 で約 256 文字以上、古い版は 218 文字以上。`\\?\` 付きのパスも不可。いずれも実測では「Workbooks クラスの Open プロパティを取得できません」）ため、作業領域＋ブック名が `$excelMaxPath`（218）文字以上になるときだけ `source.<拡張子>` とする。元のパスが長いファイルも、コピーは短いパスになるため開ける。TSV のファイル名は元のブック名で作る。
- 取り込み中に元のファイルが更新された場合も、抽出はコピー時点の内容で行う。取り込み一覧の更新日時はクロール時点の値を記録するため、次回の取り込みで更新ありとして取り込み直す。
- 対象は `Worksheets`（グラフシートは含まない）のうち `Visible = -1`（`xlSheetVisible`）のシート。`0`（非表示）と `2`（完全に非表示）は除外する。
- Excel は `[` `]` を含むパスに保存できないため、いったん `sheet<シート番号>.tmp` で保存し、`prettyTsv` で最終的なファイル名に書き出す。保存したファイルはブックを閉じるまで Excel がロックするため、整形はブックを閉じた後に行う。
- Excel のテキスト保存は、セルの値そのものではなく **画面に表示されている形（表示値）** を出力する。文字列のセルは入力した文字がそのまま出る（1 セルの上限 32,767 文字まで欠けない。セル内改行・`"` を含むセルも保持される）が、**数値のセルは表示形式に従った文字になる**。列幅が狭く `####` と表示されるセルは、`####` ではなく値が出る。
  - 表示形式が「標準」の数値は 11 文字までで表され、12 桁以上の数値は指数表記になる（`4901234567894` → `4.90123E+12`、`123456789.123` → `123456789.1`）。JAN コード・伝票番号などを数値として入力したセルは、**その番号では検索できない**（[検索](../search/index.md#検索仕様)、[共通](known-issues.md#共通) No.18）。
  - 「0」「#,##0」などの表示形式を設定したセルや、文字列として入力したセルは、見たとおりの文字で出る（`#,##0` なら桁区切り付きで `1,234,568`）。
- **使用範囲が膨らんだシートは、データの範囲だけを一時シートへコピーしてから書き出す**（`copyDataRangeToTempSheet`）。最終行（1,048,576 行目）や右端（XFD 列）のセルに書式だけが残っていると使用範囲がシート全体になり、Excel のテキスト保存が空セルのタブだけを延々と書き出す（実測: 10 分で 6GB を書き出し、終わらない → 制限時間で「失敗」）。
  - 値・数式のある最後の行・列を `Cells.Find("*", A1, xlFormulas, , xlByRows/xlByColumns, xlPrevious)` で調べ、使用範囲がそれより `$excelExtraCells`（100 万）セル以上広いときだけ縮める（普通のシートはそのまま書き出す）。
  - **元のシートの行・列は削除しない**。削除すると、その範囲だけを参照する数式が `#REF!` になり、ほかのシートの表示値まで変わるため。同じブックに一時シートを追加し、**同じ位置（行・列）に**コピーするので、数式の参照先はずれない（実測: `=COUNTA(A200:A300)` は `0` のまま、別シート参照・表示形式も保たれる）。
  - ブックの構成が保護されているなど、一時シートを作れない場合は元のシートをそのまま書き出し、`    <シート名> の使用範囲を縮められませんでした: <メッセージ>` をインデックス作成ログに記録する（[エラーメッセージ一覧](errors.md) [警告・お知らせ（インデックス作成ログ）](log-warnings.md)）。
  - 一時シートは書き出した直後に削除する（次のシートの `Index` がずれないようにするため。ブックは保存せずに閉じる）。
- Excel のテキスト保存は A1 からではなく **使用範囲（`UsedRange`）の左上のセルから** 出力する（例: 使用範囲が C3 から始まるシートは、1 行目の 1 列目が C3 になる）。TSV の行・列をシートの行・列と一致させるため、保存前に `UsedRange.Row` / `UsedRange.Column` を控えて `prettyTsv` に渡す（[TSV 整形仕様](#tsv-整形仕様prettytsv--formattsv)）。
- **保存した一時ファイルの先頭（UTF-16LEのBOM `FF FE`）も確かめる**（`testOfficeOutput`。[暗号化されたファイルの判定](office-apps.md#暗号化されたファイルの判定office_protectionps1office_protection_viewps1)）。透過暗号化の製品が、この一時ファイルまで暗号化することがあるため、シートの種類によらずすべての保存で確かめる。合わなければ `ファイルを暗号化する製品が一時ファイルを暗号化したため取り込めません。` にする。**この確かめはブックを閉じた後（`prettyTsv` の直前）に行う**。保存した一時ファイルはブックを閉じるまで Excel がロックしており、閉じる前に読もうとすると（開いているだけの正常なファイルでも）読めずに失敗するため（◎ 実機で確認済み）。
- インデックスはファイルごとのフォルダを丸ごと入れ替えるため、シートの削除・名前変更がインデックスに反映される（Word・PowerPoint も同じ）。
- テキスト保存はセルの値しか出さないため、**図形・コメント・ヘッダー・フッターの文字は、コピーを ZIP として直接読む**（[Excel の図形・コメントの読み取り](#excel-の図形コメントの読み取りreadxlsxobjectunits)）。Excel で開く前に読む。旧形式（`.xls`）・パスワード付き・`.xlsb` は読まない（セルの値だけになる）。読み取りに失敗しても（ZIP が壊れている等）セルの値は取り込み、`    図形・コメントを読み取れませんでした: <メッセージ>` をインデックス作成ログに記録する（このときはヘッダー・フッターも読めない）。

## TSV 整形仕様（`prettyTsv` / `formatTsv`）

```mermaid
flowchart LR
    A["sheet#lt;N#gt;.tmp<br>UTF-16LE"] --> B["File.ReadAllText"]
    B --> C["① セル内改行の置き換え<br>replaceCellNewLine"]
    C --> D["② 先頭に空行・空セルを補う<br>（UsedRange の左上 → A1）"]
    D --> E["③ 行末の空セル（タブ）と<br>末尾の空行を削除"]
    E --> G{"空白以外の文字が無い？"}
    G -- はい --> N["出力しない（$false）"]
    G -- いいえ --> F["CRLF で連結し<br>File.WriteAllText（UTF-8 BOM 付き）"]
```

1. **セル内改行の置き換え**: Excel はセル内改行・`"` を含むセルを `"` で囲んで出力する。正規表現 `"[^"]*"` にマッチする範囲の改行（CRLF・CR・LF。いずれも 1 つの改行として扱う）を **U+2028（LINE SEPARATOR。`$cellNewLine`）** に置き換え、1 セルを 1 行に収める。`Select-String` は U+2028 を行区切りとしないため、1 行 = Excel の 1 行が保たれる。検索結果の出力時に LF へ戻す（[1 行の組み立て](../search/output.md#1-行の組み立て)）。
2. **先頭の空行・空セルの補完**: 引数 `firstRow` / `firstColumn`（使用範囲の左上の行・列番号。既定 1）に合わせて、先頭に `firstRow - 1` 行の空行を加え、各行の先頭に `firstColumn - 1` 個のタブを加える。
3. **行末の空セル・末尾の空行の削除**: 各行の末尾のタブ（空セル）だけを削除する（セル値の末尾の空白は残す）。途中の空行・空白だけの行は、行番号を保つため**残す**。末尾の空白だけの行は削除する。

整形後の TSV は「**N 行目 = シートの N 行目、k 列目 = シートの k 列目**、セルはタブ区切り、セル内改行は U+2028、改行 CRLF」となる。検索では `Select-String` の行番号がそのままシートの行番号になる。

入出力例（`\t` = タブ、`\r\n` = CRLF、`<LS>` = U+2028。使用範囲の左上が B2 の場合）:

```
入力:  a\tb\t\t\r\n\t\t\r\n\r\n"x\ny"\tz\r\n\t\r\n
出力:  \r\n\ta\tb\r\n\r\n\r\n\t"x<LS>y"\tz\r\n
```

## Excel の図形・コメントの読み取り（`readXlsxObjectUnits`）

`.xlsx` `.xlsm` を ZIP として開き（`scripts/shared/office/office_reader.ps1`）、表示シート・表示のグラフシートの図形・コメント・ヘッダー・フッターの文字を、シートとは別の場所（TSV）にする。Excel は使わない。

取り込み（`extract_office.ps1` の `readWorkbookObjectUnits`）は、C# の部品（DLL）があれば C# の読み手（`scripts/native/XlsxObjects.cs`）で読み、DLL が無い・C# が読まなかった（読めない部品がある・上限を超えたなど）ときは、ここに書いた PowerShell の読み手（`readXlsxObjectUnits`）で読む。規則と結果（TSV・ログ）はどちらも同じ（[C# の部品 の「Excel の図形・コメント・ヘッダー/フッターの読み手」](../structure/native.md#excel-の図形コメントヘッダーフッターの読み手t1-抽出の一部)）。

| 場所 | 読み取り元 | 1 行 |
|---|---|---|
| `<シート名>[図形]` | シートのリレーションシップ（種類 `drawing`）が指す `xl/drawings/drawingN.xml` の図形（`xdr:twoCellAnchor` `oneCellAnchor` `absoluteAnchor`）ごとのテキスト（`a:p`。[Word・PowerPoint のテキスト読み取り](office-apps.md#wordpowerpoint-のテキスト読み取りscriptssharedofficeoffice_readerps1)の `readXmlLines`）と、グラフ（`xdr:graphicFrame` の中の `c:chart`）・SmartArt（`dgm:relIds`）の参照先の文字（`readObjectText`。下の「グラフ・SmartArt の読み取り」） | 図形 1 つ。`<左上のセル番地><TAB><文字>` |
| `<グラフシート名>[図形]` | ブックのリレーションシップの型が `*/chartsheet` の表示シート自身の `drawing` が指す図形の部品（グラフを `absoluteAnchor` で置いたもの） | 図形 1 つ。`A1<TAB><文字>`（位置をセルで持たないため） |
| `<シート名>[コメント]` | 種類 `comments` の `xl/commentsN.xml`（メモ）と、種類 `threadedComment` の `xl/threadedComments/*.xml`（スレッド形式のコメント） | セル 1 つ。`<セル番地><TAB><文字>` |
| `<シート名>[ヘッダー・フッター]`（グラフシートも同じ） | シート（ワークシート・グラフシート）の XML の `headerFooter`（下の「ヘッダー・フッターの読み取り」） | 文字の 1 行。`<文字>`（セル番地は付けない） |

- **場所の名前**: シート名には `[` `]` を使えないため、`売上[図形]` は実在のシートと必ず区別できる（[インデックスのファイルの形](../index-data/format.md#配置命名規則)「図形・コメントの場所」）。
- **文字の形**: 段落・改行はセル内改行（U+2028）にし、改行・`"`・タブを含むときは `"` で囲む（中の `"` は `""`）。Excel のテキスト保存のセルと同じ形なので、検索結果の出力・画面のセルの分け方はセルと同じ処理で扱える。
- **並び順**: 上の行から（同じ行は左から）。図形は左上のセル、コメントはそのセルの位置で並べる。
- **セル番地**: 検索結果の「場所」（`[シート]売上!D5`）に出し、元のファイルを開くときにそのセルを選ぶ（[元のファイルを開く](../gui/open-file.md)）。位置をセルで持たない図形（`absoluteAnchor`）は `A1` とする。検索では、セル番地には一致しない（行の最初のタブより後の文字だけを照合する。[検索仕様](../search/index.md)）。
- グループ化した図形は、まとめて 1 つの図形（1 行）とする。グループの中にテキストボックスとグラフ・SmartArt があれば、テキストボックスの段落 → グラフ・SmartArt の文字（XML の順）の順に並べる。互換用の代替表示（`mc:Fallback`）は読まない。文字の無い図形（画像など）は出さない。
- スレッド形式のコメントがあるセルは、その文字（返信を含む）を使い、同じセルのメモは読まない（古い版の Excel 向けの案内文とコメントが重複して入っているため）。
- コメントのふりがな（`rPh`）と作成者名（`authors`）は読まない（メモに Excel が付けた「作成者名:」は本文の一部として読む）。
- 非表示・完全に非表示のシート（`state` が `hidden` `veryHidden`）は、グラフシートも含めてセルと同じく読まない。
- 読まないもの: グラフの項目名（横軸に並ぶ文字。セルの値としては検索できる）・数値、新しい種類のグラフ（じょうご・ツリーマップ・滝など。`cx:chart`）、グラフの中のテキストボックス（`c:userShapes`）、フォームコントロール・ActiveX コントロールの文字、ヘッダー・フッターの画像（`&G`）、ハイパーリンクの URL、入力規則のメッセージ。

TSV の例（シート `見積` の F2 に左上があるテキストボックスと、C2 のコメント）:

```
work/store/content/営業/見積.xlsx/見積.tsv            … セルの値
work/store/content/営業/見積.xlsx/見積[shape].tsv     … F2<TAB>納期は別途ご相談
work/store/content/営業/見積.xlsx/見積[comment].tsv   … C2<TAB>"test:<U+2028>税抜の金額"
work/store/content/営業/見積.xlsx/見積[header_footer].tsv … 社外秘
```

### ヘッダー・フッターの読み取り

`readXlsxSheetHeaderFooter` が、シート（ワークシート・グラフシート）の XML にある `headerFooter` の文字を読む（`readXlsxHeaderFooterLines`・`getHeaderFooterLines`。`scripts/shared/office/office_reader.ps1`）。

- **読み方**: `XmlReader`（DTD は禁止）でシートの XML を先頭から読み、`sheetData`（セルの値。大きい）は `Skip()` で飛ばし、`headerFooter` を読んだところで止める（`sheetData` を文字列にも DOM にも読み込まない）。グラフシートは、すでに読み込んだ文字列から読む。要素は名前とスプレッドシートの名前空間で見るため、接頭辞付き（`x:headerFooter`）でも読める。
- **読む要素と順**: ヘッダー → フッターの順に、それぞれ 先頭ページ（`firstHeader` / `firstFooter`。`differentFirst` が `1`・`true` のときだけ）→ 奇数ページ（`oddHeader` / `oddFooter`）→ 偶数ページ（`evenHeader` / `evenFooter`。`differentOddEven` が `1`・`true` のときだけ）。使われない設定の文字（`differentFirst` が無いのに書かれた `firstHeader` など）は、画面にも印刷にも出ないため読まない。それぞれの中は 左 → 中央 → 右。
- **書式コード**: `&L` `&C` `&R` は左・中央・右の切り替え、`&&` は `&` 1 文字。`&P`（`+`・`-` と数字が続くもの）・`&N` `&D` `&T` `&Z` `&F` `&A` `&G`（ページ番号・日付・ファイル名・シート名・画像などの差し込み。文字ではない）、`&"フォント,スタイル"`、`&` + 1〜3 桁の数字（文字の大きさ）、`&K` + 16 進 6 桁・`&K` + 2 桁 + `+`/`-` + 3 桁（色）、`&B` `&I` `&U` `&E` `&S` `&X` `&Y` `&O` `&H`（太字などの書式）は取り除く。ほかの `&` + 文字は、そのまま残す。
- **1 行の作り方**: 部分（左・中央・右）ごとに改行で分け、タブは空白 1 つにし、前後の空白を削り、空の行は出さない。同じシートで同じ文字の行は 1 つにする（先頭ページと奇数ページで同じ文字を出す設定が多いため）。文字は「文字の形」（`toObjectCellText`。改行・`"`・タブを含むときは `"` で囲む）で 1 行にする。
- **場所とセル番地**: 場所は `<シート名>[ヘッダー・フッター]`、種別は「ヘッダー・フッター」。行にセル番地を持たないため、検索結果の「場所」は `[シート]売上`（番地なし）で、元のファイルを開くときはそのシートを開くだけでセルは選ばない（グラフシートと同じ）。［図形も検索］［コメントも検索］の選択肢は作らず、いつも検索する。
- **読めなかったとき**: そのシートのヘッダー・フッターだけを読まずに続ける（ほかの図形・コメント・セルの値は出す）。読めなかった部品の名前は `readXlsxObjectUnits` の戻り値（`$failures`）に足し、ほかの部品と同じく `    一部を読み取れませんでした: <部品名>` をインデックス作成ログに記録する。
- **読む量の上限（流れ読み）**: シートの XML は `sheetData` が大きいため、`readZipEntry`（部品 100MB・合計 300MB の上限）を通さず、`XmlReader` で流れとして読む。代わりに、1 ファイルで流れ読みが実際に読んだバイト数の合計（`$script:zipSheetStreamReadBytes`。`readXlsxObjectUnits` が呼ぶたびに 0 から数え直す）に上限 `$script:zipSheetStreamMaxBytes`（1000MB）を付ける。展開後の大きさの申告（中央ディレクトリ）が残り（上限 − 既に読んだ合計）を超える部品は開かない。申告を偽った部品は、読んだバイト数を数えて残りを超えたら止める流れの包み（`LimitedReadStream`）で、読む途中に打ち切る。`readZipEntry` の合計（300MB）には数えない。`workbook.xml` の複数の `<sheet>` が同じシートの部品を指すときは、流れ読みを最初の 1 回だけにして、結果（読めなかったなら空）を使い回す。流れ読みはメモリを使わず時間だけがかかるので、実在の大きなシートを読めるよう部品の上限より大きくした。超えたシート（申告の大きさが上限を超えるものを含む）は、そのシートのヘッダー・フッターだけを読めなかった扱いにし、`$failures` に `<部品名>（流れ読みの上限 1000MB を超えています）` を足して、理由をログに残す。
- **名前の重なり**: Word・PowerPoint の場所の名前 `ヘッダー・フッター` は、種類ではなく場所の名前（`[` `]` で囲まない）で、Excel の種類とは区別できる（[インデックスのファイルの形](../index-data/format.md#配置命名規則)）。
- **抽出版**: この読み取りの分、`.xlsx` `.xlsm` の抽出版は 4 である（[取り込み一覧](ingest-list.md)）。

### グラフ・SmartArt の読み取り

図形の部品（`xl/drawings/drawingN.xml`）の中で、グラフ（`xdr:graphicFrame` の中の `a:graphic`/`a:graphicData` の `c:chart`）・SmartArt（`dgm:relIds`）を見つけたら、その `r:id`（グラフ）・`r:dm`（SmartArt）を、図形の部品自身のリレーションシップ（`xl/drawings/_rels/drawingN.xml.rels`）でたどり、`xl/charts/chartN.xml`・`xl/diagrams/dataN.xml` の文字を `readObjectText`・`readChartText`・`readDiagramText`（Word・PowerPoint と共通。[Word・PowerPoint のテキスト読み取り](office-apps.md#wordpowerpoint-のテキスト読み取りscriptssharedofficeoffice_readerps1)）で読む。

- **グラフはタイトル・軸ラベル・系列名だけを読む**（Word・PowerPoint と共通の決まり。2026-09-28 にメンテナが見直した）。項目名（横軸に並ぶ文字。点の数だけある）と数値は読まない。項目名はセルの値としては検索できるが、グラフだけにある項目名（グラフの元データが無い・非表示シートにある等）は検索できない。系列名はふつう同じブックのセルを参照するため、セルの行と重なって出ることがある（重なりが邪魔なら［図形も検索］を外せば消える）。
- **リレーションシップは、参照が 1 つ以上あるときだけ読む**（グラフ・SmartArt の無い図形の部品では読まない）。
- **1 つのグラフ・SmartArt が読めなくても、ほかは捨てない**: 参照の先・リレーションシップが無い、部品が読めない（XML が壊れている、部品 1 つにつき 100MB・1 ファイルの合計 300MB の「サイズの上限」を超えるなど。[Office ファイルを開くときの設定](../../safety/checks.md#office-ファイルを開くときの設定)）ときは、そのグラフ・SmartArt だけを空にして続ける（同じ図形の中のほかの文字、同じシートのほかの図形・コメント・セルの値は出す）。`shared/` はツールを知らないため、読めなかった部品の名前は `readXlsxObjectUnits` の戻り値（`$failures`）で呼び出し元（`extract_office.ps1`）に返し、そこでインデックス作成ログに黄色で記録する（`    一部を読み取れませんでした: <部品名>`）。
- **グラフシート**: グラフ自体を `absoluteAnchor` で置いた図形の部品を、通常のシートと同じ形で読む。検索結果から開くときは、`Worksheets` にグラフシートが無いため `Charts` から同じ名前のものを探して表示する（セルは選ばない。[元のファイルを開く](../gui/open-file.md)）。

## これからの形（検討中）

ここは、メンテナが決めたが、まだコードに入っていない形である（検討中。まだコードに無い）。入れる PR で上の節へ移し、この節を消す。索引の文字の正を「画面の表示」にする切り替え（下）で、日付・通貨などの字が変わる。

### 索引の正を「画面の表示」にする

**決定:** .xlsx の索引の文字の正は「画面の表示」にする（前の版と互換が無くなる変更。`feat!`）。取り込み直しの扱いは [取り込み対象の決定 の「これからの形」](target-decision.md#これからの形検討中)。

- **切り替えでは、Excel の経路も同じ形に直す。** C# だけを画面の表示にすると、2 つの経路の字が違ってしまう。Excel の経路は、テキスト保存の指定を `SaveAs(…, 42, …, Local:=True)` にして直す（2026-12-01 に試したところ）。
  - 字: 試験ブック（12 冊・14,544 セル）で、Range.Text とも C# の「画面の表示」の型とも、説明のつかない差は 0 件だった。今の指定（42 だけ）では 1,169 件（日付・通貨・会計が英語の規則で書かれる）。
  - 残る差は、見分けられる形だけ: 列幅が足りないときの `####`・`*` の埋め・保存値と違う数式の計算し直し（テキスト保存は計算し直した字、Range.Text は保存値のまま）・条件付き書式・Range.Text の 8,221 字での切り捨て・C# がまだ読めない形。
  - 時間: 1 冊あたり約 1.08 倍（シートの多いブックで約 1.17 倍）。DLL が無い環境で許す幅（G4。[性能の目標](../structure/performance.md#g4-dll-が無い環境)）に対し、余裕が小さい。
  - 注意: `Local:=True` は Excel の言語と地域の設定に従うので、日本語以外の設定の PC では字が変わることがある。
  - CSV UTF-8（62）は、長いセル（32,000 字）が空になるので使わない。
  - この字は、試験ブックと Excel の答え（`tests/testdata/xlsx_answers/`。`tests/tebunko/indexer/xlsx_answers.Tests.ps1`）で確かめる。
  - C# の読み手の画面の表示の字の型も入った。まだ製品からは呼ばない（[C# の部品（DLL）の「.xlsx の書式の再現」](../structure/native.md#xlsx-の書式の再現t1-抽出の一部)）。CI（DLL あり）で、試験ブックを `local/` と毎回比べている。
  - 答えは入った。`local/` が切り替えた後の字の正（`SaveAs(…, 42, …, Local:=True)` を `formatTsv` で整えたもの）。`display/`（Range.Text）は、差が出たときに理由を確かめる資料として残す。
  - `Range.Find` との突き合わせも入った（`Office` タグ）。`local/` の空でないセルの字で、同じ行を Excel の検索（値で探す・セル全体の一致・大文字と小文字と全角と半角を区別する）で探し、そのセルに当たることを確かめる。比べる前に、フィルタを外し、行と列を表示して列幅を自動調整する（Range.Find は画面に見えている字で探し、隠れたセルには当たらないため）。当たらないのは、表示できない値（`#` だけ）・`*` の埋め・わざと違う保存値・条件付き書式・セルの中の CR・結合で隠れたセルの値だけで、テストの表に理由つきで載せる。
  - 日本語以外の地域の設定の PC では、C# は読まずに Excel に回す（C# の表は日本語の規則だけを持つため。OS の地域の名前を頼みで渡す）。条件付き書式で表示形式が変わるブックは、Excel に回さない（`Local:=True` のテキスト保存も条件付き書式を効かせないので、回しても字は変わらない）。
