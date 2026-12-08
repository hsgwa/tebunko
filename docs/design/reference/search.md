# 部品ごとの関数（検索・スレッド・元のファイル・画面）

扱うこと: 検索（`search_query.ps1`・`content_index_search.ps1`・`search_overflow.ps1`・`search_export.ps1`・`search_run.ps1`）、スレッドとプール（`worker_pool.ps1`・`search_service.ps1`・`indexing_session.ps1`）、元のファイルの特定（`source_map.ps1`）、画面が使う集計・設定・Office プロセスの関数一覧。扱わないこと: TSV・本文インデックスそのものの関数（[部品ごとの関数（TSV と本文インデックス）](tsv.md)）。先に読むページ: [部品から関数一覧を引く](index.md)。

## 検索（`tebunko/search/search_query.ps1`・`content_index_search.ps1`・`search_run.ps1`・`search_narrow.ps1`）

```mermaid
flowchart LR
    A["getContentIndexFiles<br>本文インデックスのファイルを列挙"] --> B["searchContentIndex"]
    B --> C["newSearchRegex / newFileFilter / newPlaceExclude<br>条件を正規表現に"]
    B --> T["splitContentIndexTasks<br>約 16MB ずつの作業に分ける"]
    T --> E["searchContentIndexFiles<br>読み込みと照合（作業が 2 つ以上なら並列）"]
    E --> P["readContentIndexPlaces<br>一致の位置から元のファイル・場所・行"]
    E --> F["Hits"]
    F --> G["toSearchResultLines<br>コピー用の行"]
```

| 関数 | 入力 | 出力 | 概要 | 詳細 | 使用元 |
|---|---|---|---|---|---|
| `isValidRegex` | pattern | bool | 正規表現として正しいか | – | 検索・画面 |
| `newSearchRegex` | word, simpleMatch, caseSensitive | `@{Regex; SimpleMatch; TextRegex; ScanMode}` | 検索条件から照合用の正規表現を作る（文字どおりならエスケープ、大文字と小文字を区別しないなら IgnoreCase、正規表現として不正なら文字どおりにする）。1 行の照合は 5 秒で時間切れ。TextRegex は本文インデックスの全文にかける正規表現（Multiline）、ScanMode はそれを全文にかけてよいか（`getRegexScanMode`） | [検索](../search/index.md#検索条件サクラエディタの-grep-にならう) | 検索・画面（一致箇所の強調） |
| `getRegexScanMode` | pattern | string（`lines` / `filter` / `scan`） | 正規表現を全文にかけて、1 行ずつの照合と同じ結果になるかを判定する。`lines` は全文での一致の位置から行が分かる、`filter` は全文で一致しない本文インデックスのファイルを読み飛ばせる、`scan` は 1 行ずつ照合する。分からない書き方は安全側（`filter` か `scan`）に倒す | [検索を速くする仕組み](../search/speed.md) | newSearchRegex |
| `newFileKindFilter` | kinds | string | 選んだ種類（`readFileKinds` の値）から、対象ファイルの条件（`*.xlsx;*.xls` の形）を作る。すべて選んでいる・空なら空 | [検索](../search/index.md) | newSearchRequest |
| `newFileFilter` | filter | `@{Include; Exclude}` | 対象ファイルの指定（`*.xlsx;見積;!*old*`）を、元のファイル名に対する正規表現にする（無い側は `$null`） | [検索](../search/index.md#検索条件サクラエディタの-grep-にならう) | `searchContentIndex` |
| `newPlaceExclude` | includeShapes, includeComments | regex / `$null` | 検索から外す図形・コメントの場所（名前の末尾 `[図形]` `[コメント]`）の正規表現。どちらも検索するなら `$null` | 同上 | `searchContentIndex` |
| `truncateHitLine` | line, matchIndex（既定 -1） | string | 長い行（テキストのヒットの行・プレビューの前後の行）を、一致の位置（`matchIndex`。分からなければ -1 で先頭から）から前後 `hitLineMaxChars`（1,000 文字）に切る。切った側に `…` を付ける。`hitLineMaxChars` 以下ならそのまま | [長い行を切る](../search/output.md#長い行を切る) | searchContentIndexFiles, readContentIndexLines |
| `getContentIndexFiles` | folders（既定 `$workspace.IndexDir`。フォルダの文字列、または `@{Root; RelPath; Recurse}`（画面のツリーで選んだ範囲。`Recurse` が `$false` なら直下だけ）の配列）, onProgress（フォルダを 1 つ数えるたびに `{ param($count) }` を呼ぶ）, stopSignal（`Stop` を持つもの。フォルダ 1 つごとに見て、立っていれば残りを列挙しない）, listing（`newContentIndexListing`。`$null` は使い回さない） | `@{Folders; ContentIndexFiles}` | 検索対象の本文インデックスのファイルを列挙する（`findContentIndexFiles`。listing を渡すと `findListedContentIndexFiles` が、置き場が変わっていなければ同じ検索対象を前に列挙した結果を使う）。結果の相対パスは `Root` から求める。Folders はフォルダごとの `@{Path; Root; Exists; Count}`、ContentIndexFiles は `findContentIndexFiles` の要素をつないだもの（フォルダの順・名前の順、重複なし） | [検索を速くする仕組み](../search/speed.md) | 検索・画面、getGramContentIndexFiles |
| `newContentIndexListing` / `closeContentIndexListing` | indexDir / listing | 入れ物（`@{Root; Watcher; Changes; Closed; Found}`。置き場が無い・見張れなければ `$null`）/ なし | 列挙の結果を、置き場が変わっていないと確かめられる間だけ使い回す入れ物を作る・閉じる。置き場の下を `FileSystemWatcher` で見張り、変化の知らせが 1 つでも来たら（`testContentIndexListingFresh` が偽）使わない | [用意の空の検索](../search/speed.md#用意の空の検索) | 検索の司令（`SearchService`） |
| `testIndexExists` | folders | bool | 本文インデックスのファイルが 1 件でもあるか（最初の 1 件で打ち切る） | – | 画面 |
| `getIndexSummary` | folders | `@{Count; LastWrite; Missing}` | 本文インデックスのファイルの件数・最新の更新日時・存在しないフォルダ | – | 画面 |
| `splitContentIndexTasks` | contentIndexFiles, taskBytes（既定 16MB）, headBytes（先頭の作業の大きさ。0 は使わない） | `@{Start; Count}` の並び | 本文インデックスのファイルの並びを、大きさの合計がおよそ taskBytes になるまでまとめて、1 つのスレッドに渡す作業に分ける。headBytes があれば、先頭の作業をその大きさにして、作業ごとに 2 倍にして taskBytes まで大きくする（上限があるとき、表に入る先頭の分を早く返すため。`searchContentIndex` は taskBytes の 1/64 を渡す） | 同上 | searchContentIndex |
| `searchContentIndexFiles` | contentIndexFiles, start, count, regex, max, textRegex, scanMode, cache, include, exclude, excludePlace, stopSignal（`Stop` を持つもの。ファイル 1 件ごとに見て、立っていればここまでのヒットを返す）, gate（照合の合図。`$null` は上限で打ち切る今までの動き）, slot（gate の自分の番号）, checkEvery（gate を見るヒットの間隔） | `@{Hits; Skipped; Count; Timeout}` | contentIndexFiles の start から count 件を読み、regex に一致する行を `Hits` に返す（1 行に複数一致しても 1 件）。読めない・形が崩れている・`contentIndexSearchMaxBytes`（64MB）より大きい本文インデックスのファイルは、そのファイルだけ飛ばしてパスを `Skipped` に入れる（時間切れだけは飛ばさず、そのまま伝える）。`ScanMode` に応じて全文に 1 回照合し、一致しない本文インデックスのファイルは飛ばす。gate があると、表に入る上限を超えた時点（自分の `max` 件を超えたとき、または自分より前の作業の件数の和 + 自分の件数が上限を超えたとき）から、行を作らずに件数だけを数える（戻らない。`Count` に入れる。lines の照合では、本文インデックスのファイル 1 件の残りを `countContentIndexLineHits` で数える。[上限を超えた分](../search/index.md#上限を超えた分の数え上げと書き溜め)）。照合の時間切れは、gate があれば投げずに `Timeout` で返す。一致の位置から場所・行を求める（`readContentIndexPlaces`）。Excel の図形・コメントの行（`CellPrefixed`）は、区切りのタブより後から始まる一致だけをヒットにする（`testCellPrefixedHit`。セル番地だけの一致は件数・上限に数えない）。元のファイルがテキストの拡張子（`getContentIndexFileKind`）なら、ヒットの行を `truncateHitLine` で切る（Excel・Word・PowerPoint は切らない）。インデックス作成中の本文インデックスのファイルも読めるよう共有して開き、読めないものは飛ばす | 同上 | searchContentIndex（並列検索のスレッドでも動く） |
| `testCellPrefixedHit` | regex, line | bool | セル番地 + 区切りのタブ + 文字の行（Excel の図形・コメント）で、最初のタブより後から始まる一致があるか（開始位置つきの `IsMatch`。タブが無い行は `$false`） | 同上 | searchContentIndexFiles（並列検索のスレッドでも動く） |
| `testContentIndexCountable` | places, text, include, exclude, excludePlace | bool | lines の照合で、本文インデックスのファイル 1 件を .NET の中で数えてよいか（元のファイル名の条件・除く場所・セル番地の行が無く、場所の外（最初の場所より前・場所の間・最後の場所より後ろ）がメタ情報の行だけ） | [上限を超えた分](../search/index.md#上限を超えた分の数え上げと書き溜め) | `searchContentIndexFiles` |
| `newContentIndexCountRegex` | textRegex | regex | 一致する行を 1 行 1 件で数える正規表現（一致のあと、その行の残りと改行までを食べる） | 同上 | `searchContentIndexFiles` |
| `countContentIndexLineHits` | text, startAt, textRegex, countRegex | int | startAt から後ろの、一致のある行の数（メタ情報の行・文字列の終わりの空の一致は数えない）。時間切れは例外で伝える | 同上 | `searchContentIndexFiles` |
| `searchContentIndex` | word, contentIndexFiles, simpleMatch, limit, stopSignal（検索の要求など `Stop` を持つもの。ファイル 1 件ごとに見て、作業スレッドにも渡す。`$null` は止めない）, caseSensitive, fileFilter, workerCount（並列のスレッド数。0 は自動で最大 4）, cache（`newTsvTextCache`）, includeShapes, includeComments（図形・コメントの場所も検索するか。`newPlaceExclude`）, taskBytes, onProgress（`{ param($done, $total, $newHits, $hitTotal) }`。done・total は本文インデックスのファイルの数、hitTotal は今までの件数）, pool（照合のプール `newContentIndexWorkerPool`。`$null` なら並列にするときだけ作って最後に閉じる）, checkEvery（作業が合図を見るヒットの間隔）, keepHits（偽なら Hits に溜めず、onProgress だけで受け取る。出力の照合し直し用）, headCount（先に照合したファイル名のヒットの数。表に入る数をその分減らし、`HitTotal` に足す） | `@{Hits; SimpleMatch; Total; Truncated; HitTotal; CountTimeout; Cancelled; Skipped}`（`Truncated` は上限を超えたこと、`HitTotal` は上限を超えた分も含む件数で、中止・総数の時間切れは -1。`Skipped` は飛ばした本文インデックスのファイルのパスの一覧） | 本文インデックスを検索する（照合は `searchContentIndexFiles`＝.NET の `StreamReader`＋`[regex]`）。Hits は PSCustomObject（Root・RelPath（本文インデックスのファイル）・RelDir・FileName・Book・Location・LineNumber・Line）。Total は本文インデックスのファイルの数。作業（約 16MB）ごとに進捗を知らせ、中止に対応する。件数の上限（`limit`）を超えても打ち切らず、表（Hits）には上限までを入れ、超えた分は数え続けて `HitTotal` にする（表に入らない分は書かない。出力のときに照合し直す）。作業が 2 つ以上なら複数スレッドで並行して検索する（結果の順は変わらない）。照合が時間切れになれば例外にする | [検索](../search/index.md) | 検索・画面 |
| `selectFileNameTargets` | relPaths（取り込み一覧の `済`・`失敗` の相対パス）, folders（検索対象）, indexDir（取り込み一覧の相対パスの基準）, errors（`失敗` の行の相対パス → 取り込み一覧の「エラー」の列。`$null` は失敗の行なし） | `@{RelDir; Book; Text; Failed; Error}` の配列 | ファイル名検索の対象を、検索対象の中のファイルだけ、相対パスの順に選ぶ。Text はインデックス名を外した相対パス。Failed は取り込みに失敗したファイルか、Error はその理由（失敗していなければ空）。判断層 | [検索 の「ファイル名検索」](../search/index.md#ファイル名検索) | `searchRequestFileNames` |
| `testFileNameInScope` | relDir, scopes（`@{RelPath; Recurse}` の並び） | bool | フォルダ relDir のファイルが、検索対象のどれかに入るか。判断層 | 同上 | `selectFileNameTargets` |
| `matchFileNames` | targets, search（`newSearchRegex`）, filter（`newFileFilter`）, root, limit, stopSignal, folderNames | `@{Hits; Count; Cancelled}` | ファイル名検索の対象を照合する（1 ファイル 1 件）。folderNames が `$false` ならファイルの名前（Book）だけ、`$true` なら相対パス（Text）を照合する。Hits は本文のヒットと同じ項目で、Location は空・LineNumber は 0・Line は照合した文字。ほかに FolderMatch（フォルダ名だけに一致した。`testFileNameFolderMatch`）・IngestFailed・IngestError（取り込みに失敗したファイルか・その理由）を持つ。上限を超えた分は Count にだけ数える。1,024 件ごとに中止を見る。判断層 | 同上 | `searchFileNames` |
| `testFileNameFolderMatch` | regex, book | bool | ファイル名検索のヒットが、フォルダ名だけに一致したか（ファイルの名前 book には一致しない）。結果の表の「場所」の列を決める。判断層 | 同上 | `matchFileNames`・`selectNarrowHits` |
| `searchFileNames` | targets, word, simpleMatch, caseSensitive, fileFilter, root, limit, stopSignal, folderNames | `@{Hits; Count; Cancelled}` | 検索条件から正規表現と対象ファイルの条件を作って `matchFileNames` を呼ぶ。照合の時間切れは本文と同じ文言の例外にする | 同上 | `searchRequestFileNames`・`writeSearchExportOverflow` |
| `newTsvTextCache` | maxChars（既定 6,400 万文字） | `@{Texts; Chars; MaxChars; Generation}` | 検索で読んだ本文インデックスのファイルの内容と場所の一覧を次の検索・プレビューで使い回す入れ物（パス → 更新日時・サイズ・内容・場所の一覧・最後に使った世代）。更新日時・サイズが変わった本文インデックスのファイルは読み直す。追い出しは `trimTsvTextCache` | [検索を速くする仕組み](../search/speed.md) | 画面 |
| `newContentIndexWorkerPool` | workers（既定 `getWorkerCount`） | `WorkerPool` | 本文インデックスの照合のプールを作る（各スレッドには照合に要る関数と値だけを読み込む。`searchContentIndexFiles`・`testCellPrefixedHit`・`readContentIndexPlaces`・`testContentIndexCellPrefixed`・`testCellPrefixedPlace`・`convertContentIndexMetaToPlace`・`decodeContentIndexValue`・`getContentIndexFileKind`・`testTextExtension`・`testSourceBookName`・`truncateHitLine` と、`textExtensions`・`officeExtensions`・`displayControlChars`・`hitLineMaxChars`・`hitLineBeforeMatchChars` などの定数。優先度は Normal） | [プロセスとスレッド](../structure/threads.md#寿命) | 検索の司令（`SearchService`）、searchContentIndex |
| `trimTsvTextCache` | cache, keepRatio（既定 0.9） | 追い出した数 | 検索 1 回の後に呼ぶ。上限の keepRatio を超えていたら、今の世代で使わなかったものを古い世代から追い出し、世代を 1 つ進める | [閉じるときの順番と GC](../structure/closing.md#gc-とメモリ) | 検索の司令 |
| `newSearchRequest` | word, simpleMatch, folders, limit, option, workDir（既定 `$workspace.Dir`） | 検索の要求（`[hashtable]::Synchronized`） | 検索 1 回分の要求を作る。画面が条件（option の `IncludeFileNames`・`IncludeFolderNames` を含む）と `Stop`（取り消し）を書き、検索の司令がヒット（`Queue`）・進み具合・`Finished`・`Narrowed`（前の結果から絞って答えたか）・`NarrowReason`（絞るかの判定の符号）・`FileNames`・`FileNamesStamp`（ファイル名検索で照合した対象と取り込み一覧の印）を書く | [プロセスとスレッド](../structure/threads.md#寿命) | 画面 |
| `getFileNameStamp` | path | string | 取り込み一覧が変わったかを比べる印（更新日時の Ticks と大きさ）。無い・読めないときは空 | [検索 の「ファイル名検索」](../search/index.md#ファイル名検索) | `readIngestedRelPaths`・`invokeNarrowSearch`・`writeSearchExportOverflow` |
| `readIngestedRelPaths` | path | `@{RelPaths; Errors; Stamp}` | 取り込み一覧の状態が `済` と `失敗` の行の相対パスを返す。Errors は `失敗` の行の相対パス → 取り込み一覧の「エラー」の列（大文字・小文字を区別しない）。印が同じあいだは、検索の司令のスレッドが前に読んだものを使い回す。読めないときは空 | 同上 | `searchRequestFileNames` |
| `searchRequestFileNames` | request, folders, own, collected | int | 要求の `IncludeFileNames` がオンなら、ファイル名を（`IncludeFolderNames` がオンならフォルダ名も）照合して表に入る分のヒットを `Queue` に入れ、`FileNames`・`FileNamesStamp`・`HitTotal`・`Truncated` を書く。ヒットの数（上限を超えた分を含む）を返す。オフ・中止のときは 0 | 同上 | `invokeSearchRequestBody` |
| `testLiteralSearchWord` | word, simpleMatch | bool | 検索語が照合の式として文字どおりの 1 つの文字列か（正規表現を使う指定でも、語に正規表現の記号が無ければ真） | [速さ](../search/speed.md) | `getNarrowSearchReason` |
| `toSearchFolderKeys` | folders | string[] | 検索対象（文字列か `@{ Root; RelPath; Recurse }`）を比べるための文字列の並びにする | 同上 | `getNarrowSearchReason` |
| `getNarrowSearchReason` | previous, request | string | 前の検索の記録と新しい要求から、前のヒットだけを照合し直してよいか（`Narrow`）か、絞らない理由の符号を返す。判断層 | 同上 | `tryNarrowSearch` |
| `testRecordableHitLines` | hits | bool | ヒットの行が元の行そのままか（テキストの長い行を切った可能性があれば偽） | 同上 | `newSearchRecord` |
| `newSearchRecord` | request, folders, files, hits | hashtable | 最後まで検索し終えた要求の記録（条件・一覧・ヒット）を作る。記録できないときは `$null` | 同上 | `updateSearchRecord` |
| `testSearchRecordFiles` | record, files | bool | 今の本文インデックスのファイルの一覧が記録と同じか | 同上 | `invokeNarrowSearch` |
| `selectNarrowHits` | record, word, caseSensitive | List | 記録のヒットのうち新しい語に一致する行を、順番を保って返す。ファイル名のヒットは、FolderMatch を新しい語で決め直した写しにする（記録のヒットは変えない） | 同上 | `invokeNarrowSearch` |
| `invokeNarrowSearch` | request, state | bool | 絞った検索を実行する。一覧が変わっていれば（ファイル名も検索したときは、取り込み一覧の印が変わっていても）`$false`（全体の検索に進む） | 同上 | `tryNarrowSearch` |
| `tryNarrowSearch` | request, state | bool | 判定して、絞れるなら絞った検索を実行する | 同上 | `invokeSearchRequest` |
| `updateSearchRecord` | request, state, folders, files, hits | – | 最後まで終えた要求なら記録を置き換える | 同上 | `invokeSearchRequest` |
| `initSearchOverflow` | own | – | 前の検索のあとに残った一時ファイル（出力の本文など）を消す | 同上 | `invokeSearchRequest` |
| `invokeSearchRequest` | request, pool, cache, narrowState（前の結果の入れ物。省略すると使い回さない） | – | 検索の要求を実行し、ヒットと進み具合を要求に少しずつ入れる。例外は投げずに `Error` に入れる。始める前に取り消されていたら何もせずに `Cancelled` にする。gram 索引・列挙・照合には要求そのものを `-stopSignal` として渡し、gram 索引・列挙の後に `Stop` を見て、立っていれば先の段に進まず `Cancelled` にする | 同上 | 検索の司令 |
| `toResultLine` | book, location, lineNumber, line | string | `ファイル名<TAB>場所<TAB>種別<TAB>行番号<TAB>該当行` を返す（場所・種別は `describePlace` の表記）。Excel はセル内改行を LF に戻し、Word・PowerPoint は `"` で始まるセルを `"` で囲む。場所のタブ・改行（Excel のシート名に付けられる）はスペースにする | [検索結果ファイル](../search/output.md#1-行の組み立て) | 検索 |
| `toResultHeader` | columnCount | string | 見出し行 `ファイル名<TAB>場所<TAB>種別<TAB>行<TAB>A<TAB>B…` を返す | [検索結果ファイル](../search/output.md#出力フォーマットexcel-ブックcsvtsv) | 検索 |
| `getSearchResultLine` | relDir, book, location, lineNumber, line | string | 結果の 1 行（相対フォルダ付き `toResultLine`）。コピーで使う | 同上 | `toSearchResultLines` |
| `getSearchResultColumnCount` | line | int | 1 行の見出しに要る列の数（ファイル名・場所・種別・行番号の 4 列を除いたセルの数） | 同上 | `toSearchResultLines` |
| `toSearchResultLines` | hits | `@{Header; Lines}` | コピー用の見出し行と各行（`getSearchResultLine`、最大セル数の `toResultHeader`） | 同上 | 画面（コピー） |
| `newExportRequest` | source, outputPath, shownHits, filterText, word, format（既定 `xlsx`）, tmpRoot（既定は空） | hashtable（Synchronized） | 書き出しの要求（`Kind = "Export"`）。表の分（`shownHits`。表の順に、1 件ずつの値か、ファイルごとのまとまり `@{ Runs; Order }`〈`getExportHits`。書くときに `expandHitRuns` で広げる〉）・絞り込みの文字列・書く形式（xlsx / csv / tsv）・元の検索の要求を持つ。`Outcome`（Done / Cancelled / Locked / Denied / Failed）・`Written`・`Scope`・`HeadOnlyReason`・`TruncatedCells`・`DroppedRows`・`Error`・`Finished` を司令が書く | [結果をファイルに出力](../gui/search-tab.md#結果をファイルに出力) | `startExport`（画面）・`SearchService.Export` |
| `getSearchOverflowRoot` | tmpRoot | string | 溢れを置く根（`tmpRoot\<PC の鍵>\search_overflow`）を組み立てる（ファイルには触らない） | [上限を超えた分の数え上げと書き溜め](../search/index.md#上限を超えた分の数え上げと書き溜め) | `getSearchOverflowPidDir`・`removeStaleSearchOverflow` |
| `getSearchOverflowPidDir` | tmpRoot | string | このプロセスの溢れのフォルダ（根`\<PID>`）。次の検索の始めと閉じるときに中ごと消す | [上限を超えた分の数え上げと書き溜め](../search/index.md#上限を超えた分の数え上げと書き溜め) | `invokeSearchRequest`・検索のスレッド |
| `testSearchOverflowRoot` | root, tmpRoot | bool | 溢れの根として使ってよいか（絶対パス・`..` を含まない・`tmpRoot\<PC の鍵>\search_overflow` と一致・途中がリンクでない）。作る・消すはこれが真のときだけ | [上限を超えた分の数え上げと書き溜め](../search/index.md#上限を超えた分の数え上げと書き溜め) | `removeSearchOverflow`・`removeStaleSearchOverflow` |
| `removeSearchOverflow` | path, tmpRoot | bool | 溢れの根の下のフォルダ（`<PID>`・`<要求の番号>`）を中ごと消す。根・途中の確かめが偽なら何も消さず `$false`。消せなくても例外は投げない（残りは次の検索・起動時に消える） | [上限を超えた分の数え上げと書き溜め](../search/index.md#上限を超えた分の数え上げと書き溜め) | `invokeSearchRequest`・検索のスレッド |
| `invokeSearchExport` | request（`newExportRequest` の要求） | なし | ［出力 ▾］の書き出し。xlsx は `.new` にストリームで直接書き、csv・tsv は本文を一時ファイルに書いてから `.new` に見出し付きで組み、出力先と置き換える。`tmpRoot` があれば、出力先の置き場（`open_copy`）がリンクでないことを書く前に確かめる（`testOpenCopyDir`）。結果は要求の `Outcome`・`Written`・`Scope` に残す | [結果をファイルに出力](../gui/search-tab.md#結果をファイルに出力) | 検索の司令（`SearchService`） |
| `writeSearchExportOverflow` | request, state | bool | 上限を超えて表に入らなかった分を、上限なしに照合し直して書く（先頭から `Source.Limit` 件は表の分なので飛ばす。作業ごとに受け取って書き、溜めない）。ファイル名も検索した検索では、`Source.FileNames` を先に照合し直して書く。照合の時間切れは `state.TimedOut` を立てて `$true`、中止は `$false`。照合し直す前に `IndexChanged`（取り込み一覧の印の違いを含む）を決める | [上限を超えた分](../search/index.md#上限を超えた分の数え上げと書き溜め) | `writeSearchExportBody` |
| `writeSearchExportHitList` | request, state, ctx, hits | bool | 照合し直して受け取った 1 作業ぶんのヒットを書く（先頭の `ctx.Skip` 件は表の分なので飛ばす）。中止されたら `$false`。全件の出力は 1 件ごとにここを通り、PowerShell の関数の呼び出しは 1 回が重いので、1 件ごとの中止・件数・絞り込み・書き込みは直に書き、1 件ごとの呼び出しは `toResultCsvLine`（csv・tsv）だけにする | [上限を超えた分の数え上げと書き溜め](../search/index.md#上限を超えた分の数え上げと書き溜め) | `writeSearchExportOverflow` |
| `addSearchExportHit` | state, hit | なし | 検索結果 1 件を形式に合わせて書き手に渡す（csv・tsv は列の配列を作らず `toResultCsvLine` の 1 行、xlsx は `toResultCells` の列）。表の分（件数が上限まで）に使う | 同上 | `writeSearchExportShown` |
| `toResultCsvLine` | relDir, book, location, lineNumber, line, delimiter, hitCellCount（`[ref]`） | string | `toResultCells`（csv・tsv）の列を `toCsvLine` と同じ決まりで 1 行にする（結果は同じ。`search_run.Tests.ps1` で突き合わせる）。元のファイル名・場所の組ごとの表記・種別・Excel か（`getResultCellsPlaceInfo`）は入れ物に持ち、1 件ごとに `describePlace` を呼び直さない | 同上 | `writeSearchExportHitList`・`addSearchExportHit` |
| `testSearchExportIndexChanged` | contentIndexFiles | bool | 元の検索で照合した本文インデックスのファイルの一覧（`Path`・`Ticks`・`Size`）が今のファイルと違うか（無くなった場合も真） | 同上 | `writeSearchExportOverflow` |
| `restartSearchExportHeadOnly` | request, state, bodyPath, newPath | state または `$null` | 照合し直す間の時間切れで、書いた分を捨てて表の分だけで書き直す（理由 `ExportTimeout`）。中止は `$null` | 同上 | `invokeSearchExport` |
| `getSearchExportScope` | source（検索の要求） | `@{Scope; Reason}` | 何を書くかを決める（All / Overflow / HeadOnly と、HeadOnly の理由） | [結果をファイルに出力](../gui/search-tab.md#結果をファイルに出力) | `invokeSearchExport` |
| `testHitFilter` | book, filterText | bool | 元のファイル名が絞り込みに合うか（空は全部合う。大文字・小文字を区別しない部分一致） | [結果の絞り込み](../gui/search-tab.md#絞り込み) | `HitRow.MatchesFileName`・`invokeSearchExport` |
| `removeStaleSearchOverflow` | tmpRoot, isAlive | int | 強制終了などで残った溢れを、起動時に消す。動いていないプロセスの `<PID>` だけ消し、消した数を返す | [上限を超えた分の数え上げと書き溜め](../search/index.md#上限を超えた分の数え上げと書き溜め) | 起動（`startup.ps1` のバックグラウンドの処理） |

## gram 索引で絞る（`tebunko/search/gram_search.ps1`・`search_gram.ps1`）

詳細は [2-gram の索引](../index-data/gram-index.md)。

| 関数 | 入力 | 出力 | 概要 | 使用元 |
|---|---|---|---|---|
| `getSearchGramValues` | word | 値の配列 | 検索語から、照合に使う 2-gram の値を作る（空白で区切った部分の隣り合う 2 文字。小文字にそろえ、多いときは 16 個に均等に間引く） | newSearchFilter |
| `getRegexRequiredText` | pattern | 文字列（空白区切り。取り出せなければ空） | 正規表現から、一致するなら必ず含まれる文字を取り出す（いちばん外側の連接だけ。式を 1 回だけ前から読む。`\|` を外側に持つ式・`(?` の後ろが `:` 以外・読めない式は空） | getGramSearchText |
| `getGramSearchText` | word, simpleMatch | 文字列 | gram 索引で絞る 2-gram の元の文字列。文字どおり・不正な正規表現は語そのまま、正規表現は `getRegexRequiredText` | newSearchFilter |
| `newSearchFilter` | word, simpleMatch | `@{Field（今は content）; Fold（今は lower-invariant-v1）; Clauses（節 @{Grams（uint32[]。値は N4・順は N6 の初めて出た順・間引いた後）; Need（整数）} の配列）}` | 検索語から、索引への問い合わせ「[絞りの条件](../index-data/gram-index.md#絞りの条件)」を作る。今は、語（正規表現なら必ず含まれる文字）の 2-gram を全部要る節 1 つ。2-gram が作れない語は節なし（全部の文書が候補。すべて照合する） | getGramContentIndexFiles |
| `testGramFilterUsable` | filter | bool | 絞りの条件で今の gram 索引が絞れるか（欄が本文・そろえ方が `lower-invariant-v1`・節があり、どの節も「集まりを全部含む」）。`tebunko/index/gram_index.ps1` | getGramContentIndexFiles |
| `getGramContentIndexFiles` | word, simpleMatch, folders, indexRoot, gramRoot, onProgress, stopSignal（`Stop` を持つもの。列挙とインデックス名ごとに見て、立っていれば `$null`） | `@{Folders; ContentIndexFiles; Gram（@{Total; Candidates}）; All（絞る前のすべての本文インデックスのファイル）}` / `$null` | 絞りの条件（`newSearchFilter`）のすべての節を満たすと分かったファイルだけに、照合する本文インデックスのファイルを絞る。今の索引で絞れない条件（2-gram が作れない語など。`testGramFilterUsable`）・索引の置き場が無い・1 つも外せなかったときは `$null`（呼ぶ側が `getContentIndexFiles` ですべてを集める） | 検索（`search_run.ps1`） |
| `testGramTocMissing` | files, indexRoot, gramRoot, known（既定は検索の司令のスレッドの入れ物 `${gramTocKnown}`） | bool | 照合するファイルのうち、ワークスペースのインデックスで gram 索引の目録のファイルが無いものがあるか（目録は開かずにあるかだけを見る。あった目録のフォルダは known に覚えて次から見ない）。`tebunko/index/gram_build.ps1` | 検索（`search_run.ps1`。gram 索引で絞れなかった検索だけ。結果は要求の `GramStale`） |
| `invokeGramBuild` | dir, signal（`Stop` を持つもの）, missingOnly, workers（既定 1） | `@{Built; Locked; Stopped; Added; Files; Failed}` | 画面の裏の仕事の本体。gram 索引の鍵を待たずに取り、取れたら `updateGramIndexes` で合わせる（missingOnly なら目録が無い・読めないインデックスだけ）。`tebunko/index/gram_build.ps1` | 画面（`ui/gram_build.ps1` の `requestGramBuild`） |
| `enterGramLock`・`waitGramLock` | dir, attempts／dir, shouldStop, timeoutMilliseconds, pollMilliseconds | `@{Mutex; Stream; Acquired}`／鍵か `$null` | gram 索引の鍵（ミューテックス `"gram"` と鍵のファイル `gram.lock`）を取る。待つほうは、止める印か時間切れで `$null`。放すのは `closeAppLock` | `invokeGramBuild`・`updateGramIndexesUnderLock`・ワークスペースの移動 |
| `updateGramIndexesUnderLock` | dir, shouldStop, pollMilliseconds | `updateGramIndexes` の戻り値（中止なら `Stopped`） | インデックス作成の回の終わりの段。gram 索引の鍵が空くのを中止を見ながら待ってから合わせる | インデクサ |

## スレッドとプール（`shared/core/worker_pool.ps1`・`tebunko/search/search_service.ps1`・`tebunko/indexer/indexing_session.ps1`）

設計は [プロセスとスレッド](../structure/threads.md)。クラスは作ったランスペースのスレッドだけから呼ぶ（`SearchService`・`BackgroundQueue`・`IndexingSession` は画面のスレッドで作る。`WorkerPool` はプールを持つ側のスレッドで作る。`Workspace` は各スレッドで作り直す）（[クラスと関数の使い分け](../structure/classes.md)）。

| 関数・クラス | 入力 | 出力 | 概要 | 使用元 |
|---|---|---|---|---|
| `newWorkerState` | functions, variables | `InitialSessionState` | プールの各スレッドに読み込む関数・値だけを入れた状態を作る（lib.ps1 全体を読み込むと、スレッドを用意するだけで時間がかかるため） | newContentIndexWorkerPool |
| `getWorkerCount` | max（既定 4）, processors | int | プールのスレッドの数の既定（コア数 − 1。1〜max） | 検索・インデックス作成 |
| `WorkerPool` | size, state, host, priority | – | ランスペースと PowerShell のインスタンスを使い回すプール。`Submit`（仕事を始める）・`Receive`（終わりを待って出力を返す）・`Cancel`・`Close`。`Priority` は仕事を始めるたびにスレッドに設定する。`Prelude` は各スレッドで最初の仕事の前に 1 回だけ実行する | 照合のプール・BackgroundQueue |
| `BackgroundQueue` | size, prelude, host | – | 画面から頼まれる短い仕事のスレッド（画面は 2 つで作る）。`Post`（仕事を始める）・`Poll`（終わった仕事の onDone を画面のスレッドで呼び、残りの数を返す）・`Close` | startJob（`shell.ps1`） |
| `newSearchService` / `SearchService` | libPath, cache, workers | `SearchService` | 検索の司令のスレッド（画面を開いている間 1 つ）。`Request`（前の要求を取り消して新しい要求を渡す。スレッドが止まっていれば作り直す）・`Export`（書き出しの要求を渡す。実行中の検索は取り消さない。作り直したときも、要求が持つ条件と本文インデックスのファイルの一覧で上限を超えた分を照合し直せる）・`Cancel`・`IsRunning`・`GetFailure`・`Close`（5 秒待って止まらなければスレッドを止める） | 画面 |
| `newIndexingSession` / `IndexingSession` | indexerPath, channel | `IndexingSession` | インデックス作成 1 回分のスレッド（MTA・BelowNormal）を作り、`indexer.ps1 -Channel <channel>` を実行する。`IsRunning`・`Stop`・`Wait`・`GetExitCode`（終了コードが無ければ 1）・`GetError`・`GetCloudSkipped`（クラウドにだけあるため残した件数。無ければ 0）・`KillOffice`（`OfficePids` に記録した Office だけを、プロセス名と起動時刻を確かめて止める）・`Close` | 画面 |

### 元のファイルの特定・画面

## 元のファイルの特定（`tebunko/search/source_map.ps1`）

| 関数 | 入力 | 出力 | 概要 | 詳細 | 使用元 |
|---|---|---|---|---|---|
| `writeSourceFolderFile` | folders（`@{Path; Name}` の配列）, dir（既定 `$workspace.IndexDir`） | – | 各インデックスのフォルダ（`dir\<インデックス名>`）に元のフォルダの記録（`インデックス名<TAB>クロール対象フォルダ`）を書き出す | [取り込み一覧](../indexing/ingest-list.md) | インデックス作成 |
| `readSourceFolderFile` | dir | Dictionary（インデックス名 → フォルダパス） | `dir` 直下の元のフォルダの記録を読む。無ければ空（`dir` の下は探さない。インデックスのフォルダの下は元のファイル 1 つにつき 1 フォルダになるため） | 同上 | getSourceFolderMap |
| `getSourceFolderMap` | dir, statusPath（既定 `$workspace.StatusFile`）, settingsPath（既定 `$settingsFile`） | Dictionary（インデックス名 → 元のフォルダ） | インデックス名に対する元のフォルダ。`dir` 直下の元のフォルダの記録 → （既定のインデックスなら）取り込み一覧 → **設定（`targetFolders` / `indexSources`）** の順に上書きするため、設定の「今の置き場所」が最も優先される | [元のファイルを開く](../gui/open-file.md#元のフォルダの特定インデックスを別の-pc場所で使う場合) | getSourceLocation |
| `getSourceLocation` | hit, maps（フォルダ → 対応 のキャッシュ） | `@{Name; Folder; Rest; Known}` | 検索結果のインデックス名・元のフォルダ・その下の相対フォルダ。検索対象フォルダの対応 → その下の `<インデックス名>` のフォルダのもの → 検索対象フォルダ自身・その親のもの（インデックス名のフォルダを直接指定した場合）の順に使う。分からなければ Known = `$false`・Folder = 空（Name は返すため、フォルダを選んでもらえば設定に記録できる） | 同上 | resolveSourcePath, 画面 |
| `getConfirmedSourceNames` | settingsPath（既定 `$settingsFile`） | `@{Confirmed; Crawled}`（名前の配列） | 設定を読み直し、`Crawled`（`targetFolders` の名前）と `Confirmed`（`Crawled` に `indexSources` の名前を足したもの）を返す。`Confirmed` に無い名前は、もらったインデックスとして元のフォルダを確かめる | [もらったインデックスの元のフォルダを確かめる](../gui/open-file.md#もらったインデックスの元のフォルダを確かめる) | 画面（元のファイルを開く） |
| `readSourceLocation` | hit, maps, statusPath, settingsPath, indexDir | `@{Location; Maps}` | `getSourceLocation` の、裏のスレッドから呼ぶ版。場所を引数で受け、maps を書き換えず複製に足して返す | [ワークスペースがネットワークにあるとき](../gui/network.md#ワークスペースがネットワークにあるとき) | 画面（元のファイルを開く） |
| `findMovedSource` | picked, rest, book | `@{Path; Root}` / `$null` | 選んだフォルダの中から元のファイルを探す。選んだフォルダを元のフォルダ、その下のフォルダ…の順に当てはめて試し、見つかったファイルと、元のフォルダに当たるフォルダ（Root）を返す | [元のファイルを開く](../gui/open-file.md#元のファイルが見つからないとき元のフォルダを設定する) | 画面 |
| `resolveSourcePath` | hit, maps | string / `$null` | 検索結果の元のファイルのパス（ファイルがあるかは確かめない）。元のフォルダが分からなければ `$null` | [元のファイルを開く](../gui/open-file.md#元のフォルダの特定インデックスを別の-pc場所で使う場合) | 画面 |

## 画面が使う集計・設定・Office プロセス

| 関数 | 入力 | 出力 | 概要 | 詳細 | 使用元 |
|---|---|---|---|---|---|
| `readSearchOption` / `writeSearchOption` | path（既定 `$settingsFile`） / option（`@{UseRegex; CaseSensitive; IncludeShapes; IncludeComments; IncludeFileNames; IncludeFolderNames}` のうち変える項目）, path | `@{UseRegex; CaseSensitive; IncludeShapes; IncludeComments; IncludeFileNames; IncludeFolderNames}` / – | 画面の検索条件（`setting.config` の `useRegex` / `caseSensitive` / `fileFilter` / `includeShapes` / `includeComments` / `includeFileNames` / `includeFolderNames`。無ければオフ・空、図形とコメントはオン、ファイル名はオフ、ファイル名の照合は名前だけ）。保存は option にある項目だけを変える | [設定ファイル（setting.config）](../structure/settings-file.md) | 画面 |
| `getIndexingState` | since, path | `@{Exists; Folders; Total; Pending; Failed; Done; IngestedSince; Updated; IndexStats}` | 取り込み一覧の状態ごとの件数、since 以降に取り込んだ件数、失敗の件数（`未取り込み` でエラーの列に理由がある行も入る。`testStatusRowFailed`）、インデックス名ごとの集計（IndexStats。`getIndexStats`。取り込み一覧を読み直さずに済むよう同じ読み込みから作る） | [状態と操作の流れ](../gui/state-flow.md) | 画面 |
| `getOfficeProcesses` | recordDir, selfId, selfStartTicks | `@{Id; ProcessName; AppName; StartTime; HasWindow; Owned; Owner}` の配列 | 実行中の Excel・Word・PowerPoint。記録（`office_pids`）と照らして `Owned`（記録と同じプロセスか）・`Owner`（Self／Other／Gone）を付ける。`HasWindow` は `MainWindowHandle` が 0 でないこと | [前回残った Office の確認](../gui/leftover-office.md) | 画面 |
| `stopOfficeProcesses` | targets, recordDir | `@{Id; Stopped; Status; Reason}` の配列 | 止める直前に PID が記録と同じプロセスか照らし直し、同じものだけ `Stop-Process -Force` で終了する。`Status` は Stopped／Changed／Gone／Failed | 同上 | 画面 |
| `compareOfficeProcess` | process, processName, startTicks | `Same`／`Different`／`Unknown` | 控えた名前・起動時刻との比べ方。ハンドルを先に開く。開けない・控えが無い・起動時刻が読めないときは `Unknown`、名前か起動時刻が違えば `Different` | 同上 | `isSameOfficeProcess`・`quitApp` |
| `isSameOfficeProcess` | process, processName, startTicks | bool | 止める前の照合。ハンドルを先に開き、名前と起動時刻（UTC の Ticks）が控えたものと同じときだけ `$true`。開けない・読めない・控えが無いときは `$false` | 同上 | `OfficeWatchdog`・`KillOffice`・`stopOfficeProcesses` |
| `testOfficeProcessHasWindow` | process | bool | プロセスが窓を持っているか。`Refresh` したあと `MainWindowHandle` が 0 でないときだけ `$true`。読めないときは `$false`（COM・P/Invoke は使わない） | [Office アプリの管理](../indexing/office-apps.md#office-アプリexcelwordpowerpointの管理) | `getOfficeProcesses`・`OfficeWatchdog`・`KillOffice` |
| `getWatchdogVerdict` | entry, hasWindow, users, due | string | 見張りが、控えたプロセスを止めるか決める。`Skip`（何もしない）・`Spare`（期限を過ぎたが、利用者が使った印があるので止めない）・`Kill`（期限を過ぎたので止める）。窓を見張るプロセスで窓が見えたら印を入れる。印は起動時刻が同じものだけを有効とする | [Office アプリの管理](../indexing/office-apps.md#office-アプリexcelwordpowerpointの管理) | `OfficeWatchdog` |
| `testWorkerAbandoned` / `IngestDispatcher.TakeAbandonedWorker` | – / – | bool / 後回しの値（`@{ Kind = "Postponed"; Entry; Reason }`）の並び（無ければ空） | 取り込みのスレッドが自分のワーカーが諦められたか見る / 司令がまだ後回しにしていない、諦められたワーカー全部の、取り込み中だったファイルを、取り込み中から外して後回しの値で返す。諦められたワーカーのファイルは取り込まず、理由付きの失敗にする（状態は「未取り込み」のまま） | [取り込み一覧](../indexing/ingest-list.md) | `invokeIngestTask`・`IngestDispatcher`・`invokeIndexerBody` |
| `getSearchCountingText` | limit, counted | string | 上限を超えたあと、総数を数えている間の要約欄の文（`検索中…　該当 10,000 件以上（総数を数えています：K 件）`） | [画面のメッセージ](../gui/messages.md) | 検索タブ（画面層） |
| `getSearchFinishSummaryText` | hits, files, seconds, truncated, hitTotal, fileNameHits | string | 検索が終わったときの要約欄の文。上限を超えたときは、数え終えていれば総数を添え（`全 N 件中 M 件を表示`）、数えている間に止まった（`hitTotal` が -1）ときは総数を数えていないと伝える。上限以下は `getSearchSummaryText`。ファイルの数の内訳は `getSummaryFilesText` |
| `getSummaryFilesText` | files, fileNameHits | string | 要約欄の件数の後ろに付ける内訳。fileNameHits（表に出したうちのファイル名のヒットの数）が 1 以上なら `（F ファイル・うちファイル名 M 件）`、0 なら `（F ファイル）` | [画面のメッセージ](../gui/messages.md) | `getSearchSummaryText`・`getSearchFinishSummaryText` |
| `getFileNamePlaceText` | folderMatch | string | ファイル名検索の行の「場所」の列。フォルダ名だけに一致したら `フォルダ名`、そうでなければ `名前` | [［検索］タブ の「結果の表」](../gui/search-tab.md#結果の表) | `ensureRows` | [画面のメッセージ](../gui/messages.md) | 検索タブ（画面層） |
| `getSearchFinishStatusText` | word, hits, optionText, truncated, hitTotal, countTimeout, cancelled | string | 検索が終わった（中止・上限を超えたを含む）ときのステータスバーの文。上限以下は `getSearchStatusText`。数えている間の中止・時間切れ・数え終えたの別に文を変える | [画面のメッセージ](../gui/messages.md) | 検索タブ（画面層） |
