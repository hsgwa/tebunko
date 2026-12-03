# 画面を固まらせない待たせ方

扱うこと: 画面のスレッドで重い処理をしない方針、繰り返し読むものを小さくする・無言の時間を作らない・止められるようにする・終わったことを知らせる具体策、実測、別スレッドとタイマーの扱い。扱わないこと: 画面の実装構成そのもの（[画面の実装構成](implementation.md)）。先に読むページ: [画面の実装構成](implementation.md)。


**画面が「応答なし」になることは、処理が長いこと自体よりも利用者を不安にさせる**（壊れたと思って強制終了され、インデックス作成が中断して Office のプロセスが残る）。そのため、次を守る。

| 方針 | 具体 |
|---|---|
| **画面のスレッドで 0.2 秒を超える可能性のある処理をしない** | ファイル数・行数に比例する処理（検索、取り込み一覧の集計、インデックスの削除、TSV の数え上げ）は別のスレッド（検索の司令・画面の裏の仕事。[スレッドの一覧](../structure/threads.md#スレッドの一覧)）で行い、終わったら画面のスレッドで結果を反映する。終わるまでは、その操作のボタンを無効にして何をしているかをステータスに出す |
| **窓を前面に戻したとき（`Activated`）は、変わったものだけを読み直す** | 設定ファイル（`setting.config`）と取り込み一覧は `FileSystemWatcher`（`shared/core/file_watch.ps1`）で見張り、合図が来たときだけ更新の印（更新日時と長さ。`getFileStamp`）を比べ、印が違うときだけ読み直す。合図を取りこぼしても気づけるよう、見張りが無いとき（ネットワークの場所・作れなかったとき）と、前に保険で比べてから 60 秒たったときも比べる（60 秒の起点は、保険で比べたときだけ進める。合図や見張りが無いことで比べたときに進めると、見張りの無いネットワークの設定ファイルが、前面復帰を繰り返す間いつまでも調べられないため）。取り込み一覧の印は裏の仕事の中で取り（`getIndexingStateIfChanged`）、印が同じなら集計しない。印が同じなら `getTargetFolders` も呼ばない（呼ぶとネットワークのフォルダの判定まで走る）。ほかの呼び元（起動・タブの切り替え・更新の終わり）は、印にかかわらず集計する |
| **繰り返し読むものは小さくする** | 1 秒ごとに読むものは、受け渡しの口の進み具合（`readIndexingProgress`。メモリ上の値）にする。数万行の取り込み一覧を毎秒読み直すと、その間ずっと画面が止まる（5 万行で 1 回約 1.4 秒）。書く側（インデクサ）が数えて進み具合に入れる |
| **無言の時間を作らない** | 待ちが数秒を超えうる場所では「何をしているか」を必ず出す（`クロールしています…` ＋ 今見ているフォルダ、`インデックス作成を終えています…` ＋ 今の後片付け、`検索対象のファイルを確認しています…（N 件）`、`インデックス […] の TSV を削除しています…`）。件数が増えるのが見えれば、止まっていないと分かる |
| **長い処理は止められるようにする** | インデックス作成は［中止］（ファイルの切れ目で止まる・続きから再開できる）、検索は［中止］（それまでの結果は残す） |
| **終わったことを知らせる** | インデックス作成が終わったときは、帯で知らせる（タスクバーのボタンを光らせる `FlashWindowEx` は P/Invoke が要るため使わない。[実行時コンパイル（csc.exe）を使わない](implementation.md#実行時コンパイルcscexeを使わない)） |

数万件規模での実測（この方針の根拠。Windows PowerShell 5.1・ローカルディスク。1 万 = 元ファイル 1 万件（取り込み一覧 1 万行・TSV 2 万件）、5 万 = 取り込み一覧 5 万行）:

| 処理 | 1 万 | 5 万 | 扱い |
|---|---|---|---|
| 取り込み一覧の読み込み（`readStatusFile`） | 0.32 秒 | 1.4 秒 | 1 行ごとに関数を呼ばない。毎秒は読まず、受け渡しの口の進み具合を読む |
| 取り込み一覧の書き出し（`writeStatusFile`） | 0.08 秒 | 0.22 秒 | 1 行ごとに関数・パイプラインを使わない（インデックス作成の開始・終了時の待ちに効く） |
| 状態の集計（`getIndexingState`） | 0.91 秒 | 5.3 秒 | 別スレッドで行う（`refreshIndexingState`）。日時の解析は必要なときだけ行う |
| 検索対象の数え上げ（本文インデックスに入れる前の TSV の列挙） | 2.2 秒（TSV 2 万件） | – | .NET で列挙する。検索スレッドで行い、途中の件数を表示する。今は本文インデックスのファイル（フォルダ・拡張子ごとに 1 つ）だけを列挙する（`getContentIndexFiles`） |
| インデックスの削除 | 6.7 秒（1 万フォルダ） | – | 別スレッドで行う（名前の変更も同じ。削除・名前の変更中は操作を止めてステータスに出す） |
| ワークスペースの中身の移動（`WorkspaceMover.ChangeWorkspace`） | 中身の量・ドライブによる（別のドライブへは写してから消す） | – | 別スレッドで行い（`startWorkspaceMove`）、待つ間のダイアログで本体の操作を止める。移している間は、ワークスペースの再変更・インデックスの作成と更新・追加・削除・エクスポート・インポートを受け付けず（`getIndexJobBlocker` の `ワークスペースの移動中`）、窓を閉じるのは移し終わるまで待つ。待つ間のダイアログは本体の窓を無効にしないため、入口は 1 か所で止める。移している間は、ナビ（`NavHost`）と中身（`ContentHost`）を無効にし（`updateMainContentOperable`。マウスも Tab・Space も届かない。始められなかったとき・終わったときに必ず戻す）、窓のキー（Ctrl+Tab・F5・Ctrl+F など）は窓の `PreviewKeyDown` で受けない（Alt を使うキーは通すので、窓は閉じられる）。可否は判断層の `testMainContentOperable`。検索の開始・窓を前に出したときの読み直しは、そのうえで `testIndexReadAllowed` も確かめる |

> PowerShell 5.1 では**関数呼び出しが 1 回あたり約 50 マイクロ秒**かかる。5 万行で 1 行 1 回呼ぶと、それだけで約 2.7 秒になる。数万件を回すところでは、関数呼び出し・パイプライン（`ForEach-Object` / `Where-Object`）・`$obj.$名前` の動的アクセスを避ける（普通の場所では読みやすさを優先してよい）。

```mermaid
sequenceDiagram
    actor U as 利用者
    participant G as 画面のスレッド
    participant B as 画面の裏の仕事<br>（BackgroundQueue / startJob）

    U->>G: 操作（削除・集計など）
    G->>G: 該当のボタンを無効化、ステータスに「〜しています…」
    G->>B: 仕事を渡す
    Note over B: 重い処理（別スレッド）
    B-->>G: 結果
    G->>G: DispatcherTimer で完了を確認し、表示を反映
    G->>U: 結果を表示、ボタンを戻す
```

別スレッドとタイマーの扱い：

- スレッドの分け方・寿命・閉じる順番は [プロセスとスレッド](../structure/threads.md) にまとめる。画面のプロセスの中で、画面・検索・画面の裏の仕事・インデックス作成が別々のスレッドで動く。
- 検索は検索の司令のスレッド（`SearchService`。画面を開いている間 1 つ）が、要求（`newSearchRequest`）を 1 つずつ実行する。lib.ps1 の読み込みと照合のプールの用意は、スレッドを始めたときに 1 回だけ行い、続けて本文を読まない空の検索を 1 回通す（画面を開いてから語を打つ間に済ませる。要求が来たら止めて要求を先にする。[用意の空の検索](../search/speed.md#用意の空の検索)）。結果は要求の中のキュー（`ConcurrentQueue`）に入れ、画面の `DispatcherTimer`（0.1 秒間隔）で取り出して表に加える（`pumpSearch`）。1 回に取り出す量は件数ではなく時間で区切る（件数で区切ると、ヒットが多いときに画面が止まる）。中止は要求の `Stop` で伝える（検索の司令（gram 索引・列挙）と照合の作業スレッドが、同じ要求の `Stop` を本文インデックスのファイル 1 件・フォルダ 1 つ・インデックス名 1 つの切れ目で見て止まる）。新しい要求を渡すと、前の要求の `Stop` を立てる。
- 本文インデックスのファイルの件数取得・取り込み一覧の集計・インデックスの削除・選択行のプレビューの読み込み・起動時の残った Office の記録の読み取りは `startJob`（`shell.ps1`）で実行する。`startJob` は画面の裏の仕事のスレッド（`BackgroundQueue`。2 つ。長い仕事の間もプレビューが待たないため）に渡す。各スレッドは最初の仕事の前に lib.ps1 を 1 回だけ読み込む。終わったかは `DispatcherTimer`（`jobTimer`。仕事がある間だけ 0.05 秒間隔）で確かめ、画面のスレッドで `onDone` を呼ぶ。同じ集計が重ならないよう、実行中なら「もう一度」の印だけを立てて、終わってからやり直す。
- **`startJob` の 4 つ目の引数 `queue` で列を選ぶ**（既定は `"default"`。上の `BackgroundQueue`）。届かないネットワークのフォルダ（元のフォルダ・元のファイル。[元のファイルを開く](open-file.md)）に触る仕事は `"network"` を渡す。ネットワークを調べる専用の列は `ensureNetworkQueue` が初めて使うときに作り（`BackgroundQueue` をもう 1 つ）、両方のスレッドを空の仕事で温める。ネットワークのパスの無い利用者には、この列も lib.ps1 の追加の読み込みも増えない（[スレッドの一覧](../structure/threads.md#スレッドの一覧)）。
- **画面のスレッドで件数ぶん回す処理は `startUiWork`（`shell.ps1`）を通す。** インデックスの数・ヒットしたファイルの数など、件数に比例する反映を 1 つのイベント処理の中で全件回すと、終わるまで画面が固まる（`startJob` は裏のスレッドに出すが、画面の部品に触る反映は画面のスレッドでしかできない）。`startUiWork -Name <名前> -Items <配列> -OnItem { param($item, $state) } -OnDone { param($state) }` は、1 回に予算（既定 60 ミリ秒。`pumpSearch` と同じ）ぶんだけ回し、残りは間隔（既定 100 ミリ秒）の `DispatcherTimer` で次の回に回す。件数が少なければ、呼んだその場で `OnDone` まで終わる。
  - `-State`（ハッシュテーブル）で呼び元の値を渡し、`OnBegin`・`OnItem`・`OnDone`・`OnStop` が受ける（`GetNewClosure` は使わない）。`-OnBegin` は 1 回分を回し始める直前に 1 回だけ呼ぶ（設定の読み直しなど、1 回だけ求める値はここ）。渡した配列は写し取るので、呼び元があとで一覧を変えても回す中身は変わらない。
  - 同じ名前の仕事が回っている間に呼ばれたときは `-WhenBusy` で選ぶ。`Restart`（既定）は前の分を捨てて最初から（読み直しのたびに結果が変わるもの。`indexTree`）。`Requeue` は今の分を最後まで回し、呼ばれた分は最後の 1 つだけ控えて、そのあとに 1 回だけ回し直す（呼び続けられても終わるもの。`indexStats`）。
  - `OnBegin`・`OnItem`・`OnDone` が例外を投げたら、`reportUnexpectedError` で知らせて仕事を止め（タイマーも控えも残さない）、`OnStop` を呼ぶ。`stopUiWork <名前>` で捨てたときは `OnStop` も `OnDone` も呼ばない。`completeUiWork <名前>` は控えも含めて残りをその場で全部回す（テスト用。結果をすぐ読みたいとき）。
  - 窓が閉じたとき（`Add_Closed`）に `stopAllUiWork` で全部止める。`Add_Closing` には置かない（閉じるのを取りやめたとき、反映だけが止まるため）。ワークスペースの切り替えは、行を作り直す `fillTargetItems`（`stopUiWork indexStats`）と `loadIndexTree`（`stopUiWork indexTree`）が前の分を捨てる。
  - 今 `startUiWork` を通すのは、インデックス一覧の集計の反映（`applyIndexStats`。名前 `indexStats`）と、検索対象ツリーの反映（`applyIndexTreeData`。名前 `indexTree`。終わるまで `indexTreeLoading` は真のまま）と、結果の絞り込み（`applyResultFilter` → `startResultTableWork`。名前 `resultTable`。`Restart`。1 回の `OnItem` で見出しを 200 件ずつ回す。[結果の表](preview.md)）。後から足す処理も同じ部品を通す。
- **起動と切り替えの読み込みは、ローカルでも画面のスレッドでしない。** 窓が開いたあとのインデックスのツリー（`loadIndexTree`）・検索対象の名前の決定（`loadTargets`。名前を決めて取り込み一覧に保存する）・前の版のインデックスの確認（`refreshLegacyIndexMessage`）は、ワークスペースがローカルでも `startJob` で裏の列に出す（`getWorkspaceJobQueue` が列を選ぶだけで、行き先を分けない）。これらは件数（インデックスの数）に比例して重くなり、数百件では画面が数十秒止まって見えた。「ローカルなら画面のスレッドでよい」という例外は、件数に比例しない軽い確かめ（1 つのパスの有無など）にだけ使う。登録のフォルダの重なりの確かめ（`getTargetFolders`）も、件数の 2 乗で増やさないよう、別名があり得るネットワークのパスどうしだけを比べる。`tests/meta/ui_thread_io.Tests.ps1` が、画面のスレッドからこれらの読み書きを呼ぶことを止める。窓が開いてから一覧・ツリーがそろうまでの止まりと、起動後の操作（一覧の行の選択・ツリーのチェック・前面復帰・絞り込みの 1 文字・更新中の毎秒の反映）ごとの止まりは、`tests/gui/index_many.Tests.ps1` が 500 件で測る。
- **ネットワークのパス（UNC・ネットワークドライブ）は `testNetworkPath`（`shared/core/folder.ps1`）で、共有に接続せずに見分ける。** `\\server\share\…`・`\\?\UNC\…` は UNC。`\\?\C:\…`（`toLongPath` の形）・`\\.\…` はドライブ文字として扱い、`[System.IO.DriveInfo]` の `DriveType` を見る（`GetDriveType` は共有に接続しない）。ローカルとするのは `Fixed`・`Removable`・`CDRom`・`Ram` だけで、`Network` と、切断したドライブがそう見えることのある `NoRootDirectory`・`Unknown` は安全な側に倒してネットワークとする。ローカルのパスは今までどおり画面のスレッドでその場で確かめ、ネットワークのパスだけを `"network"` の列に出す。ワークスペースがネットワークにあるときの、ワークスペースの中に触る仕事は `getWorkspaceJobQueue` で列を選ぶ（[ワークスペースがネットワークにあるとき](network.md#ワークスペースがネットワークにあるとき)）。「見つからない」と「接続できない」は `Test-Path` では区別できない（届かない共有でも例外を出さず `$false` を返すことがある）ため、例外を投げる呼び出し（`[System.IO.File]::GetAttributes`）で調べる `getPathState`（`shared/core/fs.ps1`）を使う。
- インデックス作成は `newIndexingSession` で画面のプロセスの中のスレッド（MTA・BelowNormal）で実行し、`DispatcherTimer`（1 秒間隔）で `IsRunning` と受け渡しの口の進み具合（`readIndexingProgress`）を確認する（[インデックス作成の進み具合](indexing-run.md#更新の進み具合)）。終わったら受け渡しの口の終了コード（`GetExitCode`）で表示を分け（[中止・終了・ログ](indexing-run.md#中止終了ログ)）、`Close` でスレッドを片づける。
- 進み具合の段階が `確認` になったら、インデックス作成の確認ダイアログを開く（[インデックス作成の確認ダイアログ](indexing-run.md#インデックス更新の確認ダイアログ)）。**ダイアログを開いている間も `DispatcherTimer` は動く**（`ShowDialog` は入れ子のメッセージループのため）。開く前に「開いた」ことにして、二重に開かないようにする。
- 多重起動は、ツールの配置フォルダごとの名前付き Mutex で防ぐ。2 つ目のプロセスは、同じくフォルダごとの名前付きイベント（`Local\tebunko_gui_activate_<フォルダのハッシュ>`）を合図して終了し、すでに開いている画面が `DispatcherTimer`（0.3 秒間隔）でそれを確認して `Window.Activate()`（＋最小化なら復帰）で前面に出す。別アプリが前面のときはフォーカスを奪えないことがある（OS の制限。P/Invoke の `SetForegroundWindow` は使わない。[実行時コンパイル（csc.exe）を使わない](implementation.md#実行時コンパイルcscexeを使わない)）。

注意（PowerShell 5.1）：`[System.IO.Directory]::EnumerateFiles` などの列挙を `foreach` で回し、`break`・`return`・`throw` で途中で抜けると、列挙子が Dispose されず、GC されるまで調べていたフォルダを掴んだまま残る。その間、そのフォルダと上のフォルダを移動・削除できない（`Directory.Move` がアクセス拒否になる）。途中でやめる列挙は `testAnyEntry`・`selectFirstEntries`（`shared/core/fs.ps1`）を通すか、配列で受ける `GetFiles`・`GetDirectories` にする。`tests/meta/enumeration.Tests.ps1` が機械的に確かめる。

注意（PowerShell 5.1）：`System.Collections.Generic.List[object]` を `@()` で配列にする・`[object[]]` 引数に渡すと例外（Argument types do not match）になる。結果のリストは `List[psobject]` にするか `.ToArray()` で返す。また PS class のメソッド内では、クラスのプロパティと同じ名前（大文字小文字を区別しない）のローカル変数は使えない（`$this.` の付け忘れとみなされる）ため、別名にする。**`GetNewClosure()` したスクリプトブロックの中では、関数を名前で呼ばず、`$script:` の変数も読まない**（`$script:` の変数は、ツールの変数ではなく閉じ込めた側の空の変数を指し、いつも空になる。閉じ込めの外のブロック `$isX = { $script:x }` で読んで `&` で呼ぶ。`tests/meta/closure_script_scope.Tests.ps1` が見張る）（`${function:関数名}` で先に関数の実体を変数に取り込み、`& $その変数` で呼ぶ）。`tebunko.bat` の起動（`powershell -Command "...; & gui.ps1"`）のように呼び出しが入れ子になっている実機では、閉じ込めたスクリプトブロックから名前で関数を解決できないため（`continueImportIndex` で見つかった不具合が一例。`scripts\tebunko\ui\open_source.ps1`・`scripts\tebunko\ui\index\index_archive.ps1` に例がある）。

## 画面のタイマー

画面の定期の仕事は、全部 `DispatcherTimer`（画面のスレッドの Dispatcher。優先度 Background）で動かす。**タイマーは `newTimer`（`shared/ui/shell.ps1`）だけで作る**（`New-Object System.Windows.Threading.DispatcherTimer` を直接書かない。`tests/meta/timers.Tests.ps1` が確かめる）。優先度や調べの手（下の見張りなど）を 1 か所で入れられるようにするため。

| タイマー | 間隔 | ファイル | 役目 |
|---|---|---|---|
| `searchTimer` | 0.1 秒 | `tebunko/ui/search/search_session.ps1` | 検索の結果を取り出して表に加える（`pumpSearch`） |
| `jobTimer` | 0.05 秒 | `shared/ui/shell.ps1` | 裏の仕事（`startJob`）の終わりを確かめ、`onDone` を呼ぶ |
| `startUiWork` の仕事ごとのタイマー | 0.1 秒（既定） | `shared/ui/shell.ps1` | 件数ぶん回す反映の続き |
| `detailTimer` | 0.12 秒 | `tebunko/ui/preview.ps1` | 選択行のプレビューを、続けて選択が変わったら最後の 1 回だけ読む |
| `exportTimer` | 0.2 秒 | `tebunko/ui/open_source.ps1` | エクスポートの進み具合 |
| `importProgressTimer` | 0.2 秒 | `tebunko/ui/index/index_archive.ps1` | インポートの進み具合 |
| `filterTimer` | 0.3 秒 | `tebunko/ui/search/result_filter.ps1` | 結果の絞り込みを、打ち終わってから 1 回だけ行う |
| 始め直しを待つタイマー | 0.3 秒 | `tebunko/ui/indexing_tab.ps1`（`waitAndRestartIndexing`） | 一覧の読み込みが終わるのを待って、インデックス作成を始め直す |
| `activateTimer` | 0.3 秒 | `tebunko/ui/shell/activate_watch.ps1` | 多重起動の合図を見て、窓を前面に出す |
| `closeTimer` | 0.5 秒 | `tebunko/ui/shell/closing.ps1` | 閉じるときの待ち |
| `indexingTimer` | 1 秒 | `tebunko/ui/indexing_tab.ps1` | インデックス作成の進み具合 |
| `statusLineTimer` | 1 秒 | `tebunko/ui/shell/status_bar.ps1` | 下の欄のインデックス作成の 1 行 |
| `indexingBannerTimer` | 8 秒 | `tebunko/ui/index/index_events.ps1` | インデックス作成の帯を閉じる |
| 心拍（`startTimerHeartbeat`） | 1 秒 | `shared/ui/shell.ps1` | 下の見張りのための心拍 |

### タイマーが止まったときの見張り

UI オートメーションの問い合わせ（画面のテストの道具・画面読み上げ・RPA など）が続くと、画面の `DispatcherTimer` が**全部止まり、問い合わせが止んでも止まったままになる**ことがある（検索の結果が途中の件数のまま増えない・進み具合が動かない）。これを見張りで戻す（`startTimerHeartbeat`。`tebunko/ui/shell/services.ps1` が起動のときに始め、窓が閉じたとき（`tebunko/ui/shell/closing.ps1` の `Add_Closed`）に `stopTimerHeartbeat` で止める）。

- 心拍のタイマー（`newTimer`。1 秒）が、最後に Tick した時刻を控える。時刻は `Stopwatch` のミリ秒で持つ（時計を合わせ直しても狂わない）。
- 画面の外のスレッド（タイマーの見張り。[スレッドの一覧](../structure/threads.md#スレッドの一覧)）が 1 秒ごとに、画面のスレッドへ確かめの仕事を積む（`Dispatcher.BeginInvoke`。優先度 Normal。前の仕事が終わるまで次を積まない）。確かめの仕事は画面のスレッドで動く。
- 確かめの仕事そのものが前の回から 2 秒より遅れたときは、画面のスレッドが別の仕事で塞がっていて心拍も遅れただけと見なし、心拍の待ちを数え直す（眠りから戻ったときも、確かめが遅れるのでこれに当たる）。
- 確かめは間に合っているのに心拍が 3 秒来ていなければ（判定は判断層の `getTimerHeartbeatAction`。`shared/ui/timer_heartbeat_view.ps1`）、**心拍のタイマーを止めて始め直す**。続けて数えないよう、その時刻を最後の心拍とみなす。
- そのとき、ワークスペースの `gui_error_log.txt` に 1 件残す（`==== <日時> 画面のタイマー ====` と、`<時:分:秒.ミリ秒> 画面のタイマーの心拍が <秒> 秒来ていなかったため、心拍のタイマーを始め直しました（直前の確かめの間隔: <秒>・<秒>）`。文は `getTimerLostLogText`）。記録は 1 回の起動で 5 件まで、前の記録から 1 分あける（`testTimerLogAllowed`。問い合わせが続く使い方で増え続けないように）。始め直しは上限にかかわらず行う。
- 画面のテスト（`tests/gui/gui_helpers.ps1` の `invokeGuiScene`）は、場面の終わりに、その場面の記録の行を出力に出す（CI の繰り返しで、成功した回の記録も数えるため）。

確かめたこと（CI の `gui.yml` の繰り返し。S13 D は検索中に要約欄を読み続ける場面。どれも 15 回）:

| 形 | S13 D の止まり |
|---|---|
| main（見張りなし） | 4 回 |
| #337 の問い合わせを減らす直し（見張りなし） | 6 回・2 回（別々の 2 回の実行） |
| 確かめの仕事を積むだけ（心拍のタイマーを始め直さない） | 1 回（120 秒戻らなかった。その間、確かめの仕事は毎秒動き、3 秒ごとに止まりを数えていた） |
| 今の形（始め直す） | 0 回（3 回の実行で、合わせて 45 回） |

- 今の形の記録は、15 回あたり 3〜4 件（どれも「3.0〜3.9 秒来ていなかった」が 1 件ずつ）。記録のあと、検索は最後まで進んだ。
- はじめは外のスレッドを使わず、Dispatcher が手元の仕事を終えて空くたび（`Dispatcher.Hooks.DispatcherInactive`）に確かめる形にした。止まりは 0 回になったが、UI オートメーションの問い合わせは要素 1 つごとに画面のスレッドの仕事になるので、そのたびに PowerShell のスクリプトブロックが呼ばれて問い合わせが遅くなった（CI の S13 E の止まりが 0.4〜1.9 秒から 3.2〜5.5 秒に延びた）。そのためこの形は使わない。

推定（確かめていない）:

- WPF は、同じ Dispatcher の `DispatcherTimer` を全部 1 つの Win32 のタイマーで動かす。その張り方が狂うと全部が止まり、どれか 1 つのタイマーを始め直すと（いちばん早い期限が変わって）張り直される、と見ている。
- ただし手元で Win32 のタイマーを消す実験（P/Invoke を使う、レビューのための台本）では、逆に仕事を 1 つ積むだけで全部が戻り、始め直しでは戻らなかった。CI の止まりはこれとは形が違う。どちらの形でも戻せるよう、今の形は「積む」と「始め直す」の両方を行う。
- 今の形の記録が、本当に止まりを戻したときのものか、心拍が 3 秒を少し超えて遅れただけのものかは、記録からは分からない。

限界:

- **問い合わせが続いている間は救えない。** 戻しても、問い合わせがまた止めれば止まる。画面読み上げ・RPA が問い合わせを出し続ける使い方では、止まったままになりうる。
- 確かめの仕事は優先度 Normal で積む。それより高い優先度の仕事（問い合わせなど）が続く間は動かない。
