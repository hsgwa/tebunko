# 画面の実装構成

扱うこと: 画面のファイル構成（XAML・スクリプト・型）、実行時コンパイル（csc.exe）を使わない設計、画面層の中の作りの決まり、今後の検討・決めたこと・既知の制約。扱わないこと: 画面を固まらせない待たせ方そのもの（[画面を固まらせない待たせ方](responsiveness.md)）。先に読むページ: [画面](index.md)。

## 実装構成

```mermaid
flowchart TD
    BAT["tebunko.bat"] --> GUI["gui.ps1"]
    GUI --> XAML["xaml/*.xaml"]
    GUI --> UI["ui/*.ps1（画面層）"]
    UI --> VIEW["ui/*_view.ps1（判断層）"]
    GUI --> LIB["tebunko/lib.ps1"] --> SHARED["shared/*"]
```

| ファイル | 内容 |
|---|---|
| `tebunko.bat` | 起動用バッチ。PowerShell は PATH からではなく `%SystemRoot%\System32\WindowsPowerShell\v1.0\powershell.exe` を指す（無ければ Notepad で理由を示して終わる）。`conhost.exe` を通して `-NoProfile -STA -ExecutionPolicy RemoteSigned -WindowStyle Hidden -Command "..."` を `start` で起動する。`-Command` の中で、`try`/`catch` で包んだ `scripts\tebunko\gui.ps1` で画面を開く。ツールのフォルダは環境変数 `TEBUNKO_ROOT` で渡す。PowerShell の起動は 1 回。`conhost.exe` を通すのは、既定のターミナルが Windows Terminal でも窓を隠すため。画面が開く前に失敗したときは、`scripts\tebunko\startup\*.txt` の文言を Notepad で示し、記録を残す。ASCII・CRLF で書き、説明コメントは英語にする（cmd はコードページ・改行に敏感なため）。詳細は [画面の共通仕様](common.md#配布と実行ポリシーmark-of-the-web)・安全性の[起動に失敗したときの知らせ](../../safety/disclosure.md#起動に失敗したときの知らせtebunkobat) |
| `scripts/tebunko/gui.ps1` | 画面の起動口。起動中の表示（`splash.xaml`。スクリプトを読み込む前に出し、区切りごとに `stepSplash` で描画を進め、画面の `ContentRendered` で閉じる）、多重起動の防止（[画面を固まらせない待たせ方](responsiveness.md)）、ウィンドウとタブの読み込みと `x:Name` の対応表（`$ui`）の作成、各部品の読み込み（**順に意味がある**）、ウィンドウ全体のイベント、`ShowDialog`、描き終わってからの一覧の読み込み（`loadStartupData`。済むまで `Activated`・タブの切り替えでは読み直さない）。画面を開いている間使うスレッド（検索の司令 `SearchService`・画面の裏の仕事 `BackgroundQueue`）の用意と、閉じるときの順番（インデックス作成を止めてから閉じる。[閉じる](state-flow.md#閉じる)）。起動時に `GCSettings.LatencyMode` を `SustainedLowLatency` にする。判定・検索ロジックは持たない |
| `scripts/tebunko/xaml/tebunko.xaml` | 画面の枠（ウィンドウ）。左の欄（`NavHost`。幅を変えられる）・中身（`ContentHost`）・下端のステータスバー（`StatusBarHost`）の 3 つの口だけを持つ。口に入れる中身は別ファイルにし、`ui/gui_main.ps1`（`startGui`）が `ui/shell/` の下のファイルを順に読み込んで入れる。`startGui` は 150 行以下にし（`tests/meta/structure.Tests.ps1` が確かめる）、二重起動の防止は、終了の呼び出しを起動口に置く決まりがあるため `startGui` に残し、そのほかの中身は `shell/` の `settings_recovery.ps1`（設定ファイルの退避とワークスペースの決定）・`regions.ps1`（領域の表）・`services.ps1`（共通の部品と裏の仕事の列・仕事の旗の入れ物 `app_flags.ps1` の読み込み）・`screens.ps1`（画面ごとの読み込みの表）・`window_events.ps1`・`closing.ps1`・`startup.ps1`・`activate_watch.ps1` に分ける。画面を足すときは、`regions.ps1` と `screens.ps1` に行を足す |
| `scripts/tebunko/xaml/shell/nav.xaml`<br>`shell/status_bar.xaml`<br>`shell/notice_banner.xaml`<br>`shell/empty_state.xaml` | 窓の枠の部品。`nav.xaml` は左の欄（画面の一覧の `NavList`・注意の印 `IndexTabBadge`・下の［バージョン情報］`AboutLink`）、`status_bar.xaml` は下端のステータスバー（いつもの文の `StatusText`・更新中の 1 行の `IndexingStatusText`・右の端の高速化モジュールの知らせ `NativeStatusText`）、`notice_banner.xaml` は画面の上の知らせの帯 1 つ分（検索・インデックス管理・窓の上の 3 か所に差す）。`xaml/` の下のフォルダの XAML も、単一 .ps1 の作成（`tools/new_single_script.ps1`）が埋め込む。`empty_state.xaml` は、フォルダの登録が無いときの空の画面（検索と［インデックス管理］の 2 か所に差す） |
| `scripts/tebunko/xaml/splash.xaml` | 起動中の表示（[ウィンドウ](index.md#ウィンドウ)）。早く出すため `theme.xaml` を読み込まず、色は `theme.xaml` と同じ値を直接書く |
| `scripts/tebunko/xaml/settings/settings.xaml` | 各画面の中身（設定の画面は領域のフォルダ `settings\` に置く）。イベントは書かず、`x:Name` だけを付ける。ルート要素には `StaticResource` を使う属性を置かない（自分の `Resources` より先に解決されるため）。`x:Name` が `gui.ps1` の一覧と食い違っていないことは `tests/meta/structure.Tests.ps1` で確かめる |
| `scripts/tebunko/xaml/search/search.xaml`<br>`search_bar.xaml`<br>`target_tree.xaml`<br>`result_list.xaml`<br>`preview.xaml` | ［検索］の領域ごとの XAML。`search.xaml` は枠（検索バー・結果の一覧・プレビューを入れる場所）、`target_tree.xaml` は左の欄の下（検索対象のツリー）に入る。ルート要素の決まりと `x:Name` の確かめは、上の各画面の中身と同じ |
| `scripts/tebunko/xaml/index/index.xaml`<br>`index_list.xaml`<br>`index_detail.xaml` | ［インデックス管理］の領域ごとの XAML。`index.xaml` は枠（上に一覧、下に詳細を入れる場所と、間の境目）、`index_list.xaml` は一覧（見出し・［すべて更新］［アクション ▾］［＋ フォルダを追加］・表。［アクション ▾］のメニュー `ActionsMenu` に［更新］［エクスポート…］［インポート…］［削除…］、行の右クリックのメニュー `IndexRowMenu` に［更新］［元のフォルダを開く］［エクスポート…］［削除…］、行の右端には［更新］［中止］）、`index_detail.xaml` は詳細（インデックスの情報・更新の進み具合・ファイルの一覧への入口）。ルート要素の決まりと `x:Name` の確かめは検索の領域と同じ |
| `scripts/tebunko/xaml/dialog_export.xaml`<br>`dialog_import.xaml` | インデックスのエクスポート・インポートのダイアログ（[エクスポート・インポート](index-tab.md#エクスポートインポート)）。`ui/index/index_archive.ps1` が開く |
| `scripts/tebunko/xaml/dialog_indexing_confirm.xaml` | インデックス作成の確認ダイアログ（[インデックス作成の確認ダイアログ](indexing-run.md#インデックス更新の確認ダイアログ)）。インデックスごとの更新の対象の件数（受け渡しの口の `Plan`）を一覧にする。`ui/indexing_tab.ps1` が開く |
| `scripts/tebunko/xaml/dialog_about.xaml` | 「バージョン情報」ダイアログ（左の欄の下の［バージョン情報］。[画面構成](index.md#画面構成)）。アプリのアイコン・版・コミット・高速化モジュールの状態・ライセンスを表示するだけで、入力も確認も無い。`ui/about_dialog.ps1` が開く |
| `scripts/shared/xaml/dialog_confirm.xaml` | 確認ダイアログ（[確認ダイアログ](common.md#確認ダイアログshowconfirm)）。見出し・結果の一覧（`ItemsControl` に `ConfirmFact` をバインド）・補足だけを定義し、ボタンは場面ごとに違うため `shared/ui/shell.ps1` の `showConfirm` が組み立てて `ButtonPanel` / `ChoicePanel` に入れる |
| `scripts/shared/xaml/theme.xaml` | 画面の見た目（色・文字・コントロールの形）の共通定義。右クリックのメニューは、ContextMenu・MenuItem・Separator のキー無しの Style（幅 216・項目の高さ 31）で効く（素のまま書けばよい。入力欄の標準のメニューは変わらない）。削除のように赤にする項目は `Style="{StaticResource MenuItemDanger}"` を付ける。入力欄で選んだ文字の地は、`Select.Text` を 40%（`SelectionOpacity`）で重ねる（`TextBox.Base`） |
| `scripts/shared/ui/types.ps1`<br>`scripts/tebunko/ui/search/result_types.ps1`（`Preview*` と `HitRow` が互いを参照するため、同じファイルに置く）<br>`search/target_types.ps1`<br>`index/index_types.ps1` | 画面で使う型（PowerShell class。[実行時コンパイル（csc.exe）を使わない](#実行時コンパイルcscexeを使わない)）。継承元（`NotifyBase`）と共通の型（`ConfirmFact`）は shared に置き、先に読み込む（型の解決は読み込む順に依存するため、`tests/meta/structure.Tests.ps1` で確かめる）。主な型は次のとおり。<br>・`FileGroup`：結果の表の、元のファイル 1 つ分の見出し（[ファイルごとにまとめた表示](preview.md#ファイルごとにまとめた表示)）。ヒットは場所ごとのまとまりのまま `Runs`（行の数は `HitCount`）に持ち、表の行は開いたとき・絞り込み・並べ替え・出力のときに作る<br>・`HitRow`：結果の 1 行。件数が多いので**生成時は生データのみ**を持ち、表示用（強調セグメント・DisplayLine・セル番地・一致したセルの数）と「場所」列の表記（`SetPlaceDisplay`。`prepareHitRow` が `describeHitPlace` で作る）は**画面に出た行だけ** `Prepare()` で作る（`ResultGrid` の `LoadingRow` から呼び、`INotifyPropertyChanged` で反映）。選択行のプレビュー（[選択行のプレビュー](preview.md)）の表は `BuildPreview`（`readContentIndexLines` で読んだ行から `PreviewTable` を作る）で組み立てる<br>・`PreviewColumn`：列の幅。列見出しと各行のセルで共有し、見出しの `Thumb` のドラッグで `SetWidth` を呼ぶと列全体に反映する<br>・`IndexNode`：検索対象のツリー（[検索対象のツリー](search-tree.md)）。展開時のフォルダ読み込み・3 状態のチェック・検索範囲 `SearchTarget`／除外 `SearchExclude` の組み立てを持つ。チェックは OneWay バインドとし、クリック（`Toggle`）・展開（`LoadChildren`）はイベントで駆動する（PS class はプロパティのセッターにロジックを書けないため） |
| `scripts/shared/ui/app_host.ps1` | 画面の土台。XAML の読み込み（`loadXaml`。`ParserContext.BaseUri` にそのファイルの場所を渡し、`theme.xaml` への相対参照を解決する）、ウィンドウの読み込みとアイコン（`loadWindow`）、色の取得（`themeBrush`）、予期しないエラーの記録（`writeErrorLog`）。記録先と見出しは、ツール側が起動のときに `setGuiErrorLogSource` で登録する（`getGuiErrorLogFile`・`getGuiErrorLogHeader` が、登録された先を返す。登録が無いと記録先は `$null`） |
| `scripts/shared/ui/tooltip_duration.ps1` | ツールチップを出しておく時間の既定を、アプリ全体で 1 時間にする（`setToolTipShowDurationDefault`。[ツールチップの表示時間](responsiveness.md#ツールチップの表示時間)）。`gui.ps1` が、WPF の型を読み込んだ直後・起動中の表示より前に読み込んで呼ぶ |
| `scripts/shared/ui/trimmed_tooltip.ps1` | 省略（…）で切れているときだけ全文を出すツールチップ（画面層。`addTrimmedToolTip` は TextBlock の `ToolTipOpening` で幅を測り、`testTextTrimmed`（`shared/core/text.ps1`）が $false なら開かない。行の中の TextBlock は、`addTrimmedToolTipToRows`（行の `Loaded` から、印の `Tag` が付いた TextBlock に付ける。行ごとに 1 回だけ呼ぶ）で付ける）。`gui.ps1` から読み込む |
| `scripts/shared/ui/data_grid.ps1` | DataGrid の共通の部品（画面層）。`getDataGridRowAt` は、マウスの下の要素から親をたどって行（`DataGridRow`）を返す（列見出し・スクロールバー・行の外では `$null`）。結果の一覧のダブルクリック・右クリックと、［インデックス管理］の一覧の右クリックが使う。 |
| `scripts/shared/xaml/dialog_wait.xaml` | 待つ間のダイアログ（[待つ間のダイアログ](common.md#待つ間のダイアログshowwaitdialog)）。見出し・説明・進み具合の棒・秒読みの 1 行・押せないボタンを並べるだけで、文言と値は呼び出し側（判断層の `wait_view.ps1`）が決める |
| `scripts/shared/ui/shell.ps1` | 画面の共通部品。待つ間のダイアログ（`showWaitDialog`・`updateWaitDialog`・`closeWaitDialog`）、ステータス表示（`setStatus`。出し先は `setStatusSink` で渡された処理で、`tebunko/ui/shell/services.ps1` が下の欄への書き込みを登録する）、メッセージ・確認の窓の標題に使うツールの表示名を受け取る口（`setShellTitle`。`tebunko/ui/shell/services.ps1` が読み込みの直後に渡す）、メッセージ（`showMessage`。`dialog_confirm.xaml` を使う自前の画面）、確認ダイアログ（`showConfirm`。結果の行は `factGone` / `factKept` / `factNext` で `ConfirmFact` を作り、選択肢のボタンは `newChoiceContent` で 2 行のボタンにする。ボタンの `Click` と `ContentRendered` は `GetNewClosure()` で値を取り込んだスクリプトブロックにし、スクリプトスコープの変数に置かない）、例外を拾う `safe`・`safeQuiet`、予期しないエラーを知らせる `reportUnexpectedError`（`safe`・`safeQuiet` の catch と、画面のスレッドの `Dispatcher` で捕まえていない例外から呼ぶ。`safeQuiet` と後者からの呼び出しは、同じ例外（型・メッセージ・発生場所）の繰り返しを抑える。[失敗の扱い](#失敗の扱い)）と、それを `Dispatcher.UnhandledException` に登録する `registerUnhandledErrorHandler`（`gui.ps1` が起動時に呼ぶ）、タイマー（`newTimer`）、画面の裏の仕事（`startJob`。`gui.ps1` が用意する `BackgroundQueue` に渡す。[画面を固まらせない待たせ方](responsiveness.md)）。画面のスレッドで件数ぶん回す処理の分割（`startUiWork`・`stopUiWork`・`stopAllUiWork`・`completeUiWork`・`testUiWorkRunning`。[応答性](responsiveness.md)） |
| `scripts/shared/ui/message_view.ps1` | メッセージの画面の判断（判断層）。種類ごとのアイコンと色（`getMessageLook`）、ボタンの組と既定（`getMessageButtons`）、閉じたときの戻り値（`getMessageCloseResult`）、見出しと補足の分け方（`getMessageParts`）。[メッセージの画面](common.md#メッセージの画面showmessage) |
| `scripts/shared/ui/folder_dialog.ps1` | Windows 標準のフォルダ選択（`selectFolder`。[フォルダ選択ダイアログ（［参照…］）](common.md#フォルダ選択ダイアログ参照)）。WinForms 内部の `IFileDialog` をリフレクションで呼んで開き、開けなければ `OpenFileDialog` でフォルダの中に入って選んでもらう（[実行時コンパイル（csc.exe）を使わない](#実行時コンパイルcscexeを使わない)）。フォルダのドラッグ＆ドロップの判定（`getDroppedFolders`・`onFolderDragOver`）も置く |
| `scripts/tebunko/ui/index/index_list.ps1`<br>`index_store.ps1`<br>`index_archive.ps1`<br>`index_detail.ps1`<br>`index_events.ps1`<br>`indexing_tab.ps1` | ［インデックス管理］タブ（[［インデックス管理］タブ](index-tab.md)）。インデックスの一覧・追加・名前とフォルダの変更・削除と、インデックス作成の開始（`IndexingSession`）・中止・進み具合の表示。インデックス一覧のほかでの変更は、`getTargetsKey`（保存されている一覧を比べるための文字列）をウィンドウがアクティブになったときに比べて検出する（[画面での読み書き](../structure/settings-file.md#画面での読み書き)） |
| `scripts/tebunko/ui/search/search_bar.ps1`<br>`search_session.ps1`<br>`result_filter.ps1`<br>`result_list.ps1`<br>`preview.ps1`<br>`open_source.ps1`<br>`index_tree.ps1` | ［検索］タブ（[検索タブ](search-tab.md)）。検索バーとチップ（`search_bar.ps1`）、検索の実行（`search_session.ps1`）、結果の絞り込み（`result_filter.ps1`）、結果の表（ファイルごとの見出しと行・絞り込み・並べ替え。`result_list.ps1`）、選択行のプレビュー（`preview.ps1`）、元のファイルを開く処理（Excel COM。[元のファイルを開く](open-file.md)。`open_source.ps1`）、検索対象インデックスのツリー（`index_tree.ps1`） |
| `scripts/tebunko/ui/settings/settings.ps1` | 設定の画面（[［設定］タブ](settings-tab.md)）。ワークスペースを変えたら、その場で切り替える |
| `scripts/tebunko/ui/leftover_view.ps1` | 起動時の残った Office の確認の文言・出すタイミング・対象の選び方（判断層。[前回残った Office の確認](leftover-office.md)） |
| `scripts/tebunko/xaml/dialog_leftover.xaml` | 前回残った Office の確認ダイアログ（[前回残った Office の確認](leftover-office.md#確認ダイアログ)）。見出し・説明（✓）・［詳細を表示］の開け閉め・詳細の表（アプリ・PID・起動した時刻。5 行を超えたら縦にスクロール）・補足・2 つのボタン。`ui/leftover_dialog.ps1` が開く |
| `scripts/tebunko/ui/leftover_dialog.ps1` | 起動時の「前回残った Office」の確認の画面側（[前回残った Office の確認](leftover-office.md#画面の実装)）。記録の読み取りを裏の仕事で行い、出すかどうかは `getLeftoverPromptTiming` で決め、［終了する］のときだけ確認に出した PID を `stopOfficeProcesses` で終了して、結果をステータスに出す。ダイアログは `showOwnedDialog` で開く |
| `scripts/tebunko/ui/about_dialog.ps1` | 左の欄の下の［バージョン情報］（`shell/nav.xaml` の `AboutLink`）と「バージョン情報」ダイアログ（`dialog_about.xaml`）。`AboutLink` の `Click` でダイアログを開く。版・コミットの文字列（`about_view.ps1` の `getAboutView`）は `gui.ps1` が起動時に 1 回だけ組み立て、ダイアログを開くたびには読み直さない。高速化モジュールの状態は、起動時にステータスバーの `startNativeStatusCheck`（`shell/status_bar.ps1`）が裏の仕事で決めた結果を `setAboutNativeStatus` で受け取って覚え（ここでは決めない）、ダイアログは文（`native_view.ps1` の `getAboutNativeText`）にして出すだけにする。ダイアログには GitHub とリリースのリンク（`getAboutLinks`）とライセンスの文（`getAboutLicenses`）を出し、リンクは `explorer.exe` に渡して既定のブラウザで開く。開くのは `getAboutLinks` の 2 つのアドレスと一字一句同じもの（`testAboutLinkUrl`）だけ |
| `scripts/tebunko/ui/shell/nav.ps1` | 左の欄と画面の切り替え（画面層）。窓の中身は領域の表（`ui/shell/regions.ps1` の `$regions`。File・Slot・Screen・Names）で読み込み、各領域の `x:Name` を `$ui` に集める。画面の中身（`Screen` の付いた領域）は起動のときに読み込んで `$script:screenContents` に持ち、`selectScreen`（画面の名前 → `ContentHost` に差す）が切り替える。ナビのクリック・Ctrl+Tab・ほかの画面からの切り替えは、すべて `selectScreen` を通す。起動時の読み込み（`loadStartupData`）が済むまでは、切り替えても読み直さない |
| `scripts/tebunko/ui/shell/app_flags.ps1` | 画面をまたぐ仕事の旗の入れ物（画面層・枠の領域。関数だけ）。旗はインデックス作成の前の確かめ中（`Preparing`）・削除と名前の変更中（`IndexStore`）・エクスポートとインポート中（`Archive`）・インデックス名の決定中（`Naming`）・ワークスペースの移動中（`Moving`）の 5 つで、`$script:appFlags.Jobs` に持つ。`$script:appFlags` に触るのはこのファイルだけで、ほかのファイルは `setJobFlag`（上げ下げ）・`testJobFlag`（1 つを読む）・`getJobFlags`（写し）で読み書きする（知らない名前は投げる）。押せる・押せないは、`getCurrentJobGates` が旗とインデックス作成中か（`isIndexing`）を集めて判断層の `getJobGates`（`index/index_edit_view.ps1`）に聞く。値は途中で変わり得るので、要るたびに呼ぶ。閉じる状態（`$script:appFlags.Close`）と、窓を閉じる唯一の関数 `requestWindowClose` もここに置く（[閉じるときの順番](../structure/closing.md#閉じるときの順番)）。`shell/services.ps1` が読み込み、直後に `initAppFlagsState` を呼ぶ |
| `scripts/tebunko/ui/shell/setting_saver.ps1` | 設定の保存を裏のスレッドで行う部品（画面層・枠の領域。関数だけ）。頼む `saveSettingLater` と、残りをその場で書き切る `completeSettingSaves`（[裏での保存](../structure/settings-file.md#裏での保存)）。`shell/services.ps1` が読み込み、直後に `initSettingSaverState` を呼ぶ |
| `scripts/tebunko/ui/shell/status_bar.ps1`<br>`status_bar_view.ps1` | 下端のステータスバーの更新中の 1 行。`status_bar.ps1`（画面層）が 1 秒ごとに `updateIndexingStatusLine` で、更新中なら `IndexingStatusText` を出していつもの文（`StatusText`）を隠す。件数は更新全体の進み（`getIndexingProgress`）、残り時間は［インデックス管理］の進み表示の文言、名前は更新中の最初の行から取り、文言は判断層の `getIndexingStatusLine`、どちらを出すかは `getStatusBarView` で決める。幅に収まらず切れた文は、全文をツールチップで見せる（`addTrimmedToolTip`。[帯とステータスバー](indexing-run.md#帯とステータスバー)）。右の端の `NativeStatusText` は、起動時の読み込みの終わりに `startNativeStatusCheck` が裏の仕事で `getNativeCoreStatus` を呼び、DLL が置いてあるのに使えないときだけ出して `gui_error_log.txt` に理由を書く。結果は「バージョン情報」にも渡す（`about_dialog.ps1` の `setAboutNativeStatus`。決めるのはこの 1 か所だけ）（出すかと文言は判断層の `getNativeStatusView`。文言（短い理由・原因・ステータスバーの文）は、バージョン情報と共通の判断層 `ui/native_view.ps1`（`getNativeShortReason`・`getNativeCauseText` ほか）から引く。[C# の部品（DLL）](../structure/native.md#読み込みと経路の切り替え)） |
| `scripts/tebunko/ui/shell/notice_banner.ps1`<br>`notice_banner_view.ps1` | 更新以外の知らせの帯（検索結果の保存の失敗・インデックスの操作の失敗・作業フォルダが使えない）。`notice_banner.ps1`（画面層）が `showNoticeBanner`・`hideNoticeBanner`・`updateWorkspaceBanner` で帯を出し入れし、文言・色・閉じられるかは判断層の `getNoticeBannerView` が決める（[帯とステータスバー](indexing-run.md#帯とステータスバー)） |
| `scripts/tebunko/ui/shell/empty_state.ps1` | 検索できるものが無いときの空の画面（画面層・枠の領域。関数だけ）。`updateEmptyState` が、登録の数・検索できるものの数（`getIndexCounts`）とツリーの読み込みの状態（`getIndexTreeState`）を集め、判断層の `getSearchEmptyState` の答えで検索の画面の空の画面を出し入れし、その間は検索バーと検索対象の欄を隠す。空の画面のボタンのイベントもここで登録する（検索の画面からは、［インデックス管理］に切り替えてから始める） |
| `scripts/tebunko/ui/index/index_list_view.ps1`<br>`index_edit_view.ps1`<br>`index_detail_view.ps1`<br>`index_archive_view.ps1`<br>`indexing_view.ps1`<br>`wait_view.ps1`<br>`search\search_bar_view.ps1`<br>`result_list_view.ps1`<br>`open_source_view.ps1`<br>`preview_view.ps1`<br>`settings\settings_view.ps1`<br>`about_view.ps1`<br>`shell/nav_view.ps1` | 画面の**判断層**。「何を出すか」を決める部分を `$ui` に触らない関数として切り出したもの（入力は素の値、出力は素の値）。色は意味（`info` / `ok` / `warn` / `ng` / `gray`）で返し、実際の色はタブ側で対応表から引く。`shell/nav_view.ps1` は、ナビの画面の並び（`getScreenOrder`・`isScreenName`・`getNextScreen`）と、キー操作の判定（`getShortcutAction`。Ctrl+Tab・Ctrl+Shift+Tab・Ctrl+F・F5・Esc をどの操作にするか）を決める。`about_view.ps1` の `getAboutView` は、版の記録（`scripts/shared/core/version.ps1` の `readVersionFile`）から画面に出す版・コミットの文字列を決める。Pester でテストする（[画面のテストと確認](../testing/gui-tests.md#画面の単体テスト)） |
| `scripts/tebunko/lib.ps1` | 画面とインデックス作成（`tebunko/indexer.ps1`）で使う部品の読み込み口（下表の関数。実体は `core/`・`index/`・`indexer/`・`search/` と `shared/`）。検索の司令・画面の裏の仕事のスレッドも、始めたときに 1 回だけこれを読み込む |

`tebunko/lib.ps1` の関数のうち、画面が使うものは次のとおり（引数・戻り値・内容は [部品から関数一覧を引く](../reference/index.md) の関数一覧にある）：`isValidRegex`・`getContentIndexFiles`・`testIndexExists`・`getIndexSummary`・`newSearchRegex`・`searchContentIndex`・`toSearchResultLines`・`newExportRequest`・`readContentIndexLines`・`getSourceLocation`・`resolveSourcePath`・`findMovedSource`・`setIndexSourceFolder`・`getTargetFolders`・`writeTargetFolders`・`normalizeFolderPath`・`readSearchOption`・`writeSearchOption`・`readOpenMode`・`writeOpenMode`・`getSearchIndexes`・`newSearchService`・`newSearchRequest`・`newIndexingSession`・`newIndexerChannel`・`readIndexingProgress`・`requestIndexingStop`・`answerIndexingPlan`・`testIndexerRunning`・`readSearchExcludes`・`writeSearchExcludes`・`getIndexingState`・`getOfficeProcesses`・`stopOfficeProcesses`・`readVersionFile`。
### 実行時コンパイル（csc.exe）を使わない

資産管理・EDR は「`powershell.exe` が `csc.exe` を起動して `%TEMP%` の一時 DLL を読み込む」動き（実行時コンパイル。MITRE ATT&CK T1027.004）を、良性でも拾うことがある。tebunko は起動のたび・実行のたびにはコンパイルしない（`tests/meta/safety.Tests.ps1` の「実行時にコードをコンパイルしない」が確かめる。[危険とされる処理の検査結果](../../safety/checks.md#検査項目と結果)）。

方針として、件数ぶん回る計算（照合・出力・索引・抽出）だけは、**配布物を作るときに** Windows の `csc.exe` でビルドした DLL（`tebunko.core.dll`）を、同じプロセスで読み込んで使う（[C# の部品（DLL）](../structure/native.md)）。`%TEMP%` に一時 DLL を作らず、読み込むのは `native.ps1` の 1 か所だけで、DLL が無ければ PowerShell だけで同じ結果を出す。画面は、この先も C# を使わず、下の形のまま作る。

- **画面で使う型は PowerShell class**（`HitRow`・`FileGroup`・`Segment`・`PreviewColumn`／`PreviewCell`／`PreviewRow`／`PreviewTable`・`FolderItem`・`SearchTarget`・`SearchExclude`・`IndexNode`・`ConfirmFact`）。PS class はエンジンがメモリ内で用意し、`csc.exe`・一時 DLL を出さない。`INotifyPropertyChanged` は `NotifyBase` を継承して実装する。
- **検索・本文インデックスの読み取りは .NET を直接呼ぶ**（`searchContentIndexFiles`／`readContentIndexPlaces`／`readContentIndexLines`。`StreamReader`＋`[regex]`）。
- **Win32 API（P/Invoke）と、インターフェース定義が要る COM を使わない**。代わりに次を使う。

  | 目的 | 使うもの | 使わないもの（実行時コンパイルが要る） |
  |---|---|---|
  | フォルダ選択 | Windows 標準のエクスプローラー形式のダイアログ（`IFileOpenDialog`）。インターフェースの定義は WinForms が内部に持つもの（`FileDialogNative+IFileDialog`）をリフレクションで使う（[フォルダ選択ダイアログ（［参照…］）](common.md#フォルダ選択ダイアログ参照)） | `IFileOpenDialog` のインターフェースを自分で定義すること |
  | ドライブの列挙・ネットワークドライブの割り当て先 | `System.IO.DriveInfo`・CIM（`Win32_LogicalDisk`） | `QueryDosDevice` |
  | 多重起動時の前面化 | `Window.Activate` | `SetForegroundWindow`／`AttachThreadInput` |
  | 完了の通知 | 進み具合とステータスの表示 | `FlashWindowEx` |
  | タスクバー・タイトルバーのアイコン | `Window.Icon` | `SetCurrentProcessExplicitAppUserModelID` |

- 結果、起動〜検索を通じて `Add-Type`（実行時コンパイル）は 0 回、`csc.exe` の起動・一時 DLL の生成も 0（実起動で確認）。画面が読み込むのは Microsoft 署名済みの GAC アセンブリ（WPF・WinForms）だけ。計算の部品の `tebunko.core.dll`（配布物に入っている。署名は無い）は、`native.ps1` が読み込む。
- 代償と対処：PS class はメソッド呼び出しが C# より遅い（実測: 検索コアは C# の約 2.6 倍だが 50 万行で約 0.6 秒。結果行 `HitRow` の一括生成は 1 万件で約 10 秒と遅いため、**可視行だけ作る遅延描画**（`HitRow.Prepare`＋`LoadingRow`。軽量生成は 1 万件で約 0.56 秒）で回避する）。PS class はプロパティのセッターにロジックを書けないため、列幅・チェック・選択は `Set*` メソッドやイベントで変える。`subst` ドライブは実体のパスに解決しない。タスクバーのボタンは PowerShell と同じグループにまとめられる（アイコン自体は tebunko のものが出る。[表示・アクセシビリティ](common.md#表示アクセシビリティ)）。

## 画面層の決まり

画面層（`tebunko/ui/` と `shared/ui/` の `.ps1` のうち、判断層 `*_view.ps1` と型 `*_types.ps1`・`types.ps1` でないもの）の中の作りの決まり。骨組みは「判断と文言は判断層に置き、画面層は `$ui` を動的スコープで見て部品に当てる」で、下の決まりは、その画面層を、直しを入れやすく、画面を開かずに確かめやすい形に保つためにある。

決まりは構文木で数え、`tests/meta/gui_structure.Tests.ps1` が確かめる（数える部品は `tools/gui_structure.ps1`）。名前の一覧は持たない。今のコードが満たしていない決まりは、「今ある分」を基準の数で持ち、増やさない。足す・触るコードは決まりの形で書き、直して減らしたら、同じ PR で基準の数を下げる（減ったままだとテストが落ちる）。

### ファイルは関数の定義だけにする

画面層のファイルのいちばん外側には、関数とクラスの定義だけを書く。読み込んだだけでは、状態も、イベントの登録も、スレッド・タイマーも作らない。こうすると、テストがファイルをそのまま読み込め（構文木から関数を名前で取り出さなくてよい）、1 つの画面だけを本物の登録で組める。

- 読み込みの後にすることは、3 つの関数に分ける。

  | 関数 | すること |
  |---|---|
  | `init<名前>State` | 状態（`$script:`）を作る。`$ui` に名前を足す |
  | `register<名前>Events` | イベントを配線する。1 行ずつの配線だけを書き、複数行のハンドラは名前のある関数にする（`onWindowActivated` の形。テストから名前で呼べる） |
  | `start<名前>Services` | スレッド・タイマーを動かす |

- 呼ぶのは、そのファイルを読み込んだ側。`shell/screens.ps1` が読むファイルは、全部を読み込んだ後に、init → register → start の順に呼ぶ。`shell/services.ps1` が読む `shared/ui/shell.ps1`・`ui/shell/app_flags.ps1`・`ui/shell/setting_saver.ps1` と、起動口 `gui.ps1` が読む `app_host.ps1`・`splash.ps1` は、読み込みの直後に init を呼ぶ（`shell.ps1` は、その後で `setStatusSink` などを入れる）。`try` より前に読む `startup_error.ps1` は init を持たず、定数は値を返す関数にする。
- ハンドラが使う値は、`$script:` に置くか、`$sender`・`Tag` から取る。init・register の関数のローカル変数は、後から呼ばれる関数・ハンドラからは見えず、黙って空になる。定数も `$script:` か、値を返す関数にする。
- 登録の関数の中で `GetNewClosure` しない。閉じ込めたハンドラからは、`$ui` も、関数も、`$script:` も見えなくなる。
- **組み立てのファイル**（起動口 `gui.ps1` と、`startGui` の本体が直接読む `shell/` のファイル。`settings_recovery.ps1`・`regions.ps1`・`services.ps1`・`screens.ps1`・`window_events.ps1`・`closing.ps1`・`startup.ps1`・`activate_watch.ps1`）は、いちばん外側に文を書いてよい。その代わり、読み込みと呼び出しの順だけを持ち、関数の定義・`$script:` の代入・イベントの登録は持たない（関数だけのファイルに置く）。

### 状態は、持ち主のファイルだけが触る

- `$script:` の状態は、作るファイル（持ち主）を 1 つに決める。作る所は、持ち主のいちばん外側か `init<名前>State`。関数の中で初めて作らない。
- ほかのファイルは、持ち主の関数で読み、持ち主の関数で変える。`$script:` を直接読み書きしない。
- 関わりの深い状態は、持ち主のファイルの中で 1 つの入れ物（hashtable）にまとめる。
- 画面をまたぐ旗（ワークスペースの移動中・閉じている途中・インデックスの仕事中）は、枠に置く 1 つの入れ物と、上げ下げの関数にまとめる。押せる・押せないは、判断層の表だけで決める。部品（`IsEnabled`・文字）から状態を読まない。
- 件数ぶん回るループ（検索のヒットの取り込みなど）は、1 件ごとに持ち主の関数を呼ばず、ループごと持ち主のファイルに置く（関数の呼び出しは 1 回約 40μs かかる。[クラスと関数の使い分け](../structure/classes.md#クラスと関数の使い分け)）。

### 画面どうしは、直接呼び合わない

領域は、検索（`search/`）・インデックス管理（`index/`）・設定（`settings/`）・枠（`shell/` と `shared/ui/`）の 4 つ。`ui/` の直下のファイルの領域は、`tools/gui_structure.ps1` の表（`getGuiRootFileAreas`）で決める。直下にファイルを足したら、表に足す。

- 枠から画面の関数は呼んでよい。画面から枠の道具（`setStatus`・`showNoticeBanner`・`selectScreen` など）も呼んでよい。ほかの領域の判断層の関数も呼んでよい。
- 画面どうし（検索・インデックス管理・設定の間）は、相手の領域の「公開の関数」か、枠に置く「知らせ」だけで関わる。
  - 公開の関数は、領域ごとに 1 つのファイルに集める。公開のファイルは状態に触らず、持ち主の関数を呼ぶだけにする。
  - 知らせは、登録された関数を、順に同期で呼ぶ表。何でも通す仕組みにはせず、種類ごとにこのページに載せる（流れを追えるように）。
- 窓を閉じたいときは、`$window.Close()` を呼ばず、枠の関数 `requestWindowClose`（`shell/app_flags.ps1`）に頼む。
- 1 つの部品のイベントは、1 つのファイルが登録する。

### 画面の関数は「集める → 判断層に聞く → 当てる」だけにする

画面の関数は、部品と状態から値を集め、判断層の関数（`*_view.ps1`）に渡して「何を出すか」の答えを受け取り、部品に当てる。判断と文言は画面の関数に書かない（手本は `index_detail.ps1` の `updateIndexDetailPanel`）。画面の関数を触る直しのときに、その関数の判断と文言を判断層へ移す。

### `$ui` の名前

コードが使う `$ui.<名前>` は、領域の表（`shell/regions.ps1` の `Names`）か、コードで `$ui` に入れた名前だけにする。`$ui` は hashtable なので、名前を打ち間違えると、エラーにならずに `$null` になる。

### 失敗の扱い

失敗は 3 種類に分け、行き先を 1 つずつに決める。

| 種類 | 例 | 行き先 |
|---|---|---|
| 想定外 | コードの誤り・WPF の例外 | `reportUnexpectedError`（記録・ステータス・ダイアログ）。`safe`・`failUiWork`・起動の失敗（`reportStartupFailure`）もここに行き着く。画面層のコードは、`reportUnexpectedError` の外で `showErrorDialog` を呼ばない |
| 想定内 | 届かない共有フォルダ・開いたままのファイル・クリップボードがふさがっている | 判断層が返す文で、ステータス・帯・ダイアログに出す（文言は[メッセージの一覧](messages.md)に載せる） |
| 無視してよい | 片付けの失敗・見た目だけの失敗 | 続ける。無視してよい理由を注釈に書く |

裏の仕事（`startJob` で別のスレッドに出した仕事・検索の司令のスレッド）の失敗は、次のようにする。

- 仕事が例外を投げた・止めない誤りを書いて終わったときは、`BackgroundQueue.Poll` が型・文・場所・スタックの付いた記録（`ScriptStackTrace` が空でない、例外の鎖の最も内側の記録。止めない誤りは最初の記録）を取り出し、`onDone` より前に `reportBackgroundFailure` へ渡す。記録は `gui_error_log.txt` に `[裏の仕事]` の見出しで残し、ステータスもダイアログも出さない（利用者への知らせは、その仕事の `onDone` が持つ）。文脈は、仕事のスクリプトブロックを書いた所（`<ファイル名>:<行>`）。
- 同じ例外（型・文・場所が同じ）は、60 秒に 1 回まで記録する。抑えの状態は、画面側の `safeQuiet` のものと分けて持つ（裏の記録が、画面側の同じ例外の記録を抑えないため）。
- `onDone` に渡す `$errorText` の文面は変えない（止めない誤りは最初の記録の文、例外は鎖の最も内側の例外の文）。
- 受け口（記録）が失敗しても、`onDone` は呼ぶ。受け口を守る `try` は状態層の `Poll` に置き、画面層に空の `catch` を足さない。
- 失敗を `throw` で返して `onDone` が知らせる仕事（届かない場所・書けないファイルなど）は、`startJob` に `-expectedFailure` を付けて記録から外す。印を付けた仕事では、コードの誤りで起きた例外も記録に残らない。印を付けるのは、想定内の失敗を `throw` で返す仕事だけにする。
- `onDone` で同じ例外をもう一度記録しない（`$errorText` から `ErrorRecord` を作り直すと、場所とスタックの無い記録が二重に残る）。
- 検索の司令のスレッドが止まったときは、呼ぶ所（検索・書き出しの受け取り）が `SearchService.GetFailureRecord()` を `reportBackgroundFailure "検索の司令"` に 1 回渡す。

- `catch` は、次のどれかにする。投げ直す／想定外として知らせる／想定内として知らせる／理由を値（`$null` か理由の文）で返して、呼び出し側が知らせる／理由を注釈に書いて無視する。`Write-Verbose`・`Write-Debug` は記録にならない（どの起動口も出す設定にしないので、どこにも出ない）。記録のつもりで書かない。
- 例外を捕まえるのは、「集める → 判断層に聞く → 当てる」の「集める」の段にする。失敗は値にして判断層に渡し、判断層が「何を・どこに・どの文で出すか」を返す。必ず最後まで進める後始末（閉じる処理・ワークスペースの移動の終わり）は別で、1 行ずつ握ってよい。
- ハンドラ（イベント・タイマー）の本体は、全部の文を `safe { }` か `safeQuiet { }` の中に書く。守りの無いハンドラの失敗は、書き方によって動きが違う。タイマーの Tick は、例外を 1 回投げると二度と来なくなる。閉じ込め（`GetNewClosure`）のハンドラは、何も知らせずに次の文へ進む。
    - `safe` は、利用者が始めた操作と、その続きに使う。起きるたびに知らせる。続きは、1 回で止まる待ちのタイマー（プレビューの待ち・絞り込みの待ち）と、裏の仕事の終わりの処理（`onDone`。`pollBackgroundQueue` が 1 件ずつ受ける）。
    - `safeQuiet` は、止めるまで来続けるタイマーの Tick に使う。同じ例外（型・文・起きた場所が同じ）は、ダイアログを画面を開いている間に 1 回、記録とステータスを 60 秒に 1 回にする。記録には、飛ばした回数を添える。
- 予期しないエラーのダイアログは、1 つだけ出す。出している間に来た別の失敗は、記録とステータスだけにする（タイマーとイベントは、ダイアログの間も動く）。
- `reportUnexpectedError` は、ステータスとダイアログを出せなくても、例外を外へ出さない。出せなかったことを記録して終わる。
- 捕まえていない例外の道（`registerUnhandledErrorHandler`）は、書き忘れと WPF の中の例外の受け皿として残す。抑え方と記録の型は `safeQuiet` と同じにする。
- 閉じ込めのブロックの中では、`scripts/` の関数を名前で呼ばない。閉じ込めの中からは関数が見えず、止めない誤りになって、黙って何もしない（`safe` も同じ）。実体を変数に取って（`${function:safe}`）、`&` で呼ぶ。
    - 閉じ込めの中は `$ErrorActionPreference` が Continue のまま。cmdlet の失敗を守りで受けるには `-ErrorAction Stop` を付ける。
- `init<名前>State`・`register<名前>Events`・`start<名前>Services` の失敗は、起動の失敗にする。読み込む側は 1 つずつ握らない（半分だけ用意できた画面を開かない）。起動口 `gui.ps1` の `catch` が受けて、`reportStartupFailure` で知らせる。
- 閉じる処理は、知らせる処理が失敗しても、閉じ方の分岐へ必ず進む（[閉じるときの順番](../structure/closing.md#閉じるときの順番)）。

### 記録の口

画面の記録の口は、次の 4 つだけにする。新しい記録は、どれかの口に書く。口を足すときは、この表と、[増え方と片付け](../structure/io-files.md#増え方と片付け)・[ログに書く版と環境の情報](../../safety/disclosure.md#ログに書く版と環境の情報)を同じ PR で直す。

| 書くもの | 口 | 入り切り |
|---|---|---|
| 想定外の例外と、いつも残したい注意（高速化モジュールが使えない・タイマーの始め直しなど）と、裏の仕事の失敗（`reportBackgroundFailure`） | ワークスペースの `gui_error_log.txt`（`writeErrorLog`） | いつも |
| 時間の計測 | ワークスペースの `trace\`（`markTrace`・`writeTrace`） | 環境変数 `TEBUNKO_TRACE` を付けたときだけ |
| 閉じる処理の段 | 環境変数 `TEBUNKO_CLOSE_TRACE` のパス（`writeCloseTrace`） | その環境変数を付けたときだけ |
| 画面が出る前の失敗 | ツールのフォルダの `startup_error.txt`（`writeStartupErrorFile`） | いつも |

- 記録に、検索の語と文書の本文を意図しては書かない。例外の文には、パスや検索の語（正規表現の誤り）が入ることがある。
- 記録は、本来の処理を止めない。記録の関数は、例外を外に出さない（`writeErrorLog` の `-kind` に決まっていない値を渡す書き誤りだけは、呼ぶ所で例外になる）。

`gui_error_log.txt` の 1 件ごとの見出しの行は `==== <日時> [<種類>] <文脈> ====` にする。読む人が、想定外の失敗を注意の記録と分けて探せるようにするため。種類は次の 3 つだけ（`writeErrorLog` の `-kind`。省くと `エラー`）。

| 種類 | 使う場面 | 例 |
|---|---|---|
| `エラー` | 想定外の例外。`reportUnexpectedError` の道と、起動・実行中の失敗 | 守り（`safe`）で受けた例外・知らせのダイアログを出せなかった |
| `注意` | 落ちずに、代わりの道や前のままの形で動き続ける場面の知らせ | 画面のタイマーの始め直し・高速化モジュールが使えない・前の版のファイルを消せない・標準のフォルダ選択の代わりにファイルを開くダイアログを使う・自前のメッセージの画面の代わりに OS 標準のメッセージボックスを使う・ツールチップの表示時間を変えられない・エクスプローラーやファイルを開けない |
| `裏の仕事` | 画面の外のスレッドで動かした仕事の失敗（上の[失敗の扱い](#失敗の扱い)の裏の仕事） | 裏の仕事が投げた例外・書いた止めない誤り（`reportBackgroundFailure`）・検索の司令のスレッドが止まった・gram 索引を作れなかったインデックス |

### 確かめ方

| 決まり | `gui_structure.Tests.ps1` が確かめること | 今の扱い |
|---|---|---|
| ファイルは関数の定義だけ | いちばん外側に、関数とクラスの定義でない文がある画面層のファイルの数 | 基準の数 |
| 〃 | 組み立てのファイルに残る、関数の定義・`$script:` の代入・イベントの登録の数 | 基準の数 |
| 〃 | 関数とハンドラが、ほかの関数のローカル変数を読まない | 0 |
| 状態は持ち主だけ | 持ち主でないファイルが `$script:` の状態を参照する所の数（読むのも書くのも） | 基準の数 |
| 〃 | 持ち主のファイルが 2 つ以上ある状態が無い | 0 |
| 〃 | 関数の中で初めて作る `$script:` の状態の数 | 基準の数 |
| 画面どうしは直接呼ばない | 検索・インデックス管理・設定の間の、関数の呼び出しの数 | 基準の数 |
| 〃 | `ui/` の直下のファイルが、領域の表にある | 0 |
| `$ui` の名前 | `$ui.<名前>` に、`$ui` に入れる所がある。`FindName` で入れる名前は、XAML に `x:Name` がある | 0 |
| 失敗の扱い | 閉じ込め（`GetNewClosure`）のブロックの中で、`scripts/` の関数を名前で呼ぶ所 | 0 |
| 〃 | 守りなしのタイマー | 0 |
| 〃 | 守りなしの、閉じ込めのハンドラ | 0 |
| 〃 | 守りなしの、閉じ込めでないハンドラの数 | 基準の数 |
| 〃 | 守り（`safe`・`try`）の外にも文があるハンドラの数 | 基準の数 |
| 〃 | 何も残さない `catch`（本体が空か、`Write-Verbose`・`Write-Debug` だけ）の数 | 基準の数 |
| 〃 | `-ErrorAction SilentlyContinue`・`Ignore` を付けた命令の数 | 基準の数 |
| 〃 | `reportUnexpectedError` の外で `showErrorDialog` を呼ぶ所 | 0 |

構文木から決まらない書き方は数えない（`Set-Variable`・`[ref]` で作る変数、名前を文字列で組み立てる呼び出し、変数の鍵で `$ui` に入れる名前）。

失敗の扱いは、画面層と組み立てのファイルを数える。ハンドラの守り方は、登録にスクリプトブロックをそのまま書いた形（`{ }`・`[型]{ }`・`{ }.GetNewClosure()`）だけを読む。変数や関数の実体を渡す登録は数えない。

### 採らない形

| 形 | 採らない理由 |
|---|---|
| 画面の全部を MVVM（バインドと ViewModel）にする | PowerShell のクラスは、プロパティに値を入れたときの処理を書けない。メソッドは、修飾なしの外の変数を読めず（`$ui` を動的スコープで見る形と合わない）、メソッドの中から呼ぶ関数は `Mock` で差し替えられるとは限らない（[クラスと関数の使い分け](../structure/classes.md#クラスと関数の使い分け)）。`NotifyBase` を使う部分的なバインドは使う |
| `$ui` を全部の関数に引数で渡す | 変える所が多い割に、テストは今も偽の `$ui` を置ける |
| モジュール（`.psm1`）に分ける | `startGui` の中で読み込んで動的スコープで見せる呼び方と、単一 .ps1 の結合を、両方変えることになる |
| 何でも通す知らせの仕組み | 流れが追えなくなる |
| 利用者の操作を全部残す記録（操作ログ） | 検索の語とパスが残る |
| 握った失敗を全部残す仕組み | 握る所は、後始末と見た目だけの失敗。`trace` に乗せる形は、まとめて書く時機が無い所（閉じる処理）の分が残らない |
| 想定内の失敗を全部 `gui_error_log.txt` に書く | 届かない共有フォルダでは、確かめのたびに同じ記録が並び、想定外が埋もれる |
| 記録の段（Debug・Info・Warn・Error）と、段を選ぶ設定 | 口ごとに入り切りが決まっていて、段を選ぶ場面が無い |
| `trace` と閉じる処理の記録を 1 つにする | 書く時機が違う（まとめて書く／プロセスが止まる直前まで 1 行ずつ書く） |
| `safe` を無くして、捕まえていない例外の道（`registerUnhandledErrorHandler`）に全部を任せる | その道に落ちない書き方がある（閉じ込めのハンドラ・タイマー・スクリプトが部品を書き換えて同期で呼ばれるハンドラ） |

## 今後の検討

- Word・PowerPoint の該当ページ・スライドへの移動（今は Excel だけ該当セルを選んで開く。Word・PowerPoint の COM 操作を足す必要がある）

## 決めたこと

画面を作ったときに、選択肢から決めたこと。

| # | 事項 | 選択肢 | 決定 |
|---|---|---|---|
| U1 | 入口の名前 | `0_設定.bat` / `tebunko.bat` など | **`tebunko.bat`**。画面がすべての操作の入口で `.bat` もこれ 1 本だけのため、番号を付けず、ツールの名前にする |
| U2 | 正規表現の既定 | オン / オフ（文字どおり） | **オフ** |
| U3 | 検索結果の件数の上限 | 1,000 / 10,000 / 上限なし | **10,000 件**（既定。設定画面（［設定］タブの「検索結果」）と設定 `searchLimit` で、1,000〜100,000 件か制限なし（0）に変えられる。上限を超えても最後まで検索し、表に出すのは先頭の上限の件数、総数は要約欄に出す） |
| U4 | インデックス作成中の検索 | 許可（注意を表示） / 禁止 | **許可**（注意を表示） |
| U5 | 複数ワードの一括検索 | 設ける / 設けない | **設けない** |
| U6 | 元のファイルを開くときの Excel | 起動中の Excel を使う / 常に新しく起動する / 既定のアプリで開くだけ | **起動中の Excel を使う**（無ければ起動）。該当セルを選択できる |
| U7 | ファイル出力の対象 | 絞り込み後の表示分 / 全件 | **絞り込み後の表示分** |

## 既知の制約

確度: ◎ = 動作確認済み、○ = コード上明らか、△ = 推定。

| # | 内容 | 確度 |
|---|---|---|
| 1 | 元のファイルのパスは、更新時に記録したクロール対象フォルダから組み立てる。更新後に元のフォルダを移動・名前変更した場合は、開くときにフォルダを選び直す必要がある（選んだフォルダは置き換えとして記録し、同じフォルダの下は次から聞かない。[元のファイルが見つからないとき（元のフォルダを設定する）](open-file.md#元のファイルが見つからないとき元のフォルダを設定する)） | ○ |
| 2 | 元のフォルダの記録（`source_folder.txt`）の無いインデックス（インデックス作成を 1 回実行すると作られる）を別の場所にコピーした場合は、元の場所が分からないため、開くときにフォルダを選ぶ必要がある | ○ |
| 3 | 窓を持たないかの判定は `MainWindowHandle` による。画面に表示中でも、すべてのウィンドウを閉じた直後などは窓が無いと判定される。ただし記録の無い Office は対象にならない（[止めてよいものの条件](leftover-office.md#止めてよいものの条件)） | △ |
| 4 | フォルダ選択は Windows 標準のダイアログのため、フォルダの中のファイル（対象のファイルがあるか）は一覧に出ない（[フォルダ選択ダイアログ（［参照…］）](common.md#フォルダ選択ダイアログ参照)）。WinForms の内部の型を使うため、Windows PowerShell 5.1（.NET Framework）が前提。内部の型が使えないときは、`OpenFileDialog` でフォルダの中に入って［開く］を押す形になる | ○ |
| 5 | 本文インデックスのファイルが非常に多い場合、件数を数え終わるまで状態表示が `確認中…` になる | △ |

