# C# の部品（DLL）

扱うこと: 件数ぶん回る計算を C# の DLL で速くするときの決まり。C# に置くもの・置かないもの、計算の部品（T1〜T7）と部品の間のインターフェース、ビルド・版の印・読み込み・DLL が無いときの経路の切り替え、2 つの実装が同じ結果を出すことの確かめ方。扱わないこと: 各部品が呼ばれる処理そのもの（照合は [検索を速くする仕組み](../search/speed.md)、索引は [gram 索引](../index-data/gram-index.md)、出力は [検索結果ファイル](../search/output.md)、結果の表の見出し分けは [画面を固まらせない待たせ方](../gui/responsiveness.md#ヒットを見出しに分ける処理は-c-で行う)、抽出は [取り込みの並列化](../indexing/parallel.md)・[Excel](../indexing/excel.md)）、スレッドの構成（[プロセスとスレッド](threads.md)）、単一 .ps1 版の扱い（[単一 PowerShell のビルド](single-script.md#制約)）。先に読むページ: [ソースの分け方](source.md)、[画面の実装](../gui/implementation.md#実行時コンパイルcscexeを使わない)。

| 知りたいこと | 節 |
|---|---|
| 今の形 | [今の形](#今の形) |
| 採らなかった案 | [採らなかった案](#採らなかった案) |
| C# に置くもの・層と部品 | [層と部品](#層と部品)・[C# に置くもの](#c-に置くもの) |
| ビルドと読み込み | [ビルドと版の印](#ビルドと版の印)・[読み込みと経路の切り替え](#読み込みと経路の切り替え) |
| 部品の間で受け渡すもの | [インターフェース](#インターフェース) |
| 2 つの実装の確かめ方 | [2 つの実装が同じ結果を出すことの確かめ方](#2-つの実装が同じ結果を出すことの確かめ方) |
| 決まっていないこと | [未決](#未決) |

## 今の形

C# の部品に切り替えたのは、検索の照合（下の [照合（T5）](#照合t5)）と、インデックス作成の Word・PowerPoint の文書の読み手（T1 抽出のうち .docx・.pptx。下の [Word・PowerPoint の読み手](#wordpowerpoint-の読み手t1-抽出の一部)）と、Excel のブックの図形・コメント・ヘッダー/フッターの読み手（T1 抽出のうち .xlsx のセル以外。下の [Excel の図形・コメント・ヘッダー/フッターの読み手](#excel-の図形コメントヘッダーフッターの読み手t1-抽出の一部)）と、.xlsx・.xlsm のセルの読み手（T1 抽出のうち .xlsx のセル。下の [.xlsx のブックの読み手](#xlsx-のブックの読み手t1-抽出の一部)・[.xlsx の書式の再現](#xlsx-の書式の再現t1-抽出の一部)。読めると確かめた範囲の外のブックは Excel に回す）と、本文の組み立て（T2。下の [本文の組み立て（T2）](#本文の組み立てt2)）と、gram 索引の作成（T3。下の [索引の作成（T3）](#索引の作成t3)）と、検索結果の出力（T6。下の [出力（T6）](#出力t6)）だけ（どれも DLL があるときだけ）。画面の処理は、まだ C# を使わない。本文インデックスの読み取りは PowerShell から .NET を直接呼び、画面の型は PowerShell class で書く（[画面の実装](../gui/implementation.md#実行時コンパイルcscexeを使わない)）。C# は、ほかにインストーラー版の起動口 `tebunko.exe`（`installer/tebunko.cs`。リリースのときに `tools/new_installer.ps1` がビルドする）で使う。

遅さの元は、件数ぶん回る PowerShell のループ（関数の呼び出し 1 回・オブジェクトの作成 1 個が重い）である（[検索を速くする仕組み](../search/speed.md)・[取り込みの並列化](../indexing/parallel.md)）。これを部品ごとに C# にするための土台（C# に置くものの決まり・ビルドと版の印・読み込みと経路の切り替え）と、照合（T5）・出力（T6）などの部品が入っている。

### C# に置くもの

**決定:** C# に置くのは、入力と出力が素の値で閉じる計算だけ。DLL は PowerShell のプロセスの中に読み込み、静的メソッドとして呼ぶ。

**意図:**

- 壊れると利用者のデータが使えなくなる処理（取り込み一覧・ジャーナル・復旧・ファイルの入れ替え）を、2 つの言語に分けない。復旧の仕組みは細かい約束の積み重ねでできていて、片方の言語だけを直すと欠ける。
- C# を計算だけに限れば、DLL が無いときの境界が部品 1 つごとに決まる。
- 同じプロセスなら、数 MB の文字列も参照を渡すだけで済む。

**具体的な形:**

- C# が触ってよいもの: 引数で受け取った値、読むだけのファイル、PowerShell が開いて渡した書き手（TextWriter・ストリーム。gram 索引の作成では一時ファイルのストリーム）への書き込み。.xlsx は `<出力先>.new` に書き、本物のファイルへの置き換えと後始末は PowerShell（`invokeSearchExport`）が行う。
- C# が触らないもの: 取り込み一覧・ジャーナル・ログ・設定・本物のファイルの入れ替え・画面・レジストリ・ネットワーク。
- 例外: T7 の見出しの型（`FileGroup`）は、画面の表が表示に使う（バインドする）データの型として C# で定義する。WPF のバインドはプロパティしか読まないので、下の「受け渡しの型の決まり」の公開フィールドだけのクラスの例外として、プロパティと変更の通知（`INotifyPropertyChanged`。PowerShell の見出しの型と同じ）を持つ。C# は WPF の部品（`$ui`・`$window`・コントロール）には触らない。
- C# は状態を持たない（静的な変数に書かない）。例外は、呼ぶ側が持つ「開いた索引」のオブジェクト（[gram 索引 の「これからの形」](../index-data/gram-index.md#これからの形検討中)）。
- C# の中でスレッドを作らない。どの公開メソッドも複数のスレッドから同時に呼べる。1 回の呼び出しで使うメモリに上限を置く（読む量・溜めるヒットの数）。正規表現の時間切れ（今は 5 秒）は、.NET の `Regex` の時間切れで守る。

**良い点:** 呼び出しの重さがほぼ無い。中止・時間切れ・進み具合は、今の PowerShell の仕組みのまま使える。テストは「入力と出力の表」で書ける。

**課題:**

- C# がスタックオーバーフローやメモリ不足で落ちると、画面ごと落ちる。対策は上限と中止（[プロセスとスレッド の「これからの形」](threads.md#これからの形検討中)）。
- 一度読み込んだ DLL は、プロセスが終わるまで外せない。プロセスの途中で DLL を入れても、起動し直すまで使われない。
- アプリケーション制御や EDR から見ると「powershell.exe が署名の無い DLL を読み込む」形になる。

### ビルドと版の印

中身は、口の版を返す `NativeInfo.Contract`（11）、照合 `Matcher.Run`（`Matcher.cs`・`MatchRange.cs`・`ContentPlaces.cs`。[照合（T5）](#照合t5)）、Word・PowerPoint の読み手と Excel の図形・コメント・ヘッダー/フッターの読み手 `OfficeReader.Read`（`OfficeReader.cs`。Excel は種類 `xlsx` で `XlsxObjects.cs`）、検索結果の出力 `ExportWriter`（`ExportWriter.cs`。[出力（T6）](#出力t6)）、本文の組み立て `ContentIndexBuilder.Build`（`ContentIndexBuilder.cs`。下の [本文の組み立て（T2）](#本文の組み立てt2)）、.xlsx のセルの書式の再現 `XlsxFormatter.Format`（`XlsxFormat.cs`。ブックの読み手が使う。下の [.xlsx の書式の再現](#xlsx-の書式の再現t1-抽出の一部)）、.xlsx のブックの読み手 `XlsxReader.Read`（`XlsxReader.cs`。下の [.xlsx のブックの読み手](#xlsx-のブックの読み手t1-抽出の一部)）、結果の表の見出し分け `ResultGrouper.Group`（`ResultGroups.cs`。下の [結果の表の見出し分け（T7）](#結果の表の見出し分けt7)）。

**決定:** ソースと、配布物を作るときにそのソースから `build.ps1` でビルドした DLL を、公式の zip とインストーラーに入れる。DLL はリポジトリに置かない。DLL には、ソースのハッシュを版の情報として書き込む。読み込む前にその印を読み、今のソースと同じときだけ読み込む。

**意図:** 下の「これからの形」の [前提](#前提)（Windows だけでビルドする・署名が無いことを隠さない・起動のたびにはコンパイルしない）を満たす。版を上げた後に、古い DLL と新しいスクリプトが組み合わさると、2 つの経路の結果が食い違うことがある。読み込んだ後では外せないので、読み込む前に確かめる。

**具体的な形:**

- ソース: `scripts/native/*.cs`（配布物に入る）。C# 5 の範囲で書く。
- ビルド: `scripts/native/build.ps1` が、.NET Framework 4 の `csc.exe`（`RuntimeEnvironment.GetRuntimeDirectory()` の下）を `-noconfig -target:library -optimize+ -warnaserror+ -codepage:65001 -langversion:5` で呼ぶ。参照は .NET Framework の標準のアセンブリ（`System.dll`・`System.Core.dll`・`System.Xml.dll`・`System.IO.Compression.dll`。後の 2 つは Word・PowerPoint の読み手が ZIP と XML を読むため）だけ。版の印を書く一時のソース（`AssemblyMark.cs`）と、できたばかりの DLL は置き場の `obj\` に作って消す（ソースのフォルダの `*.cs` に混ぜない）。DLL は、印を読み直して確かめてから置き場に写す（失敗したときは、置き場の前の DLL を変えない）。前例は `tools/new_installer.ps1`（同じ `csc.exe` で起動口の exe を作る）。
- 版の印: `build.ps1` が、ソース全部の SHA-256 を `AssemblyInformationalVersion` として書き込む。ソースは `scripts/native/` の直下の `*.cs` で、名前の序数の順に「名前・0x00・中身・0x00」をつないでハッシュする（`native.ps1` の `getNativeSourceHash`。ビルドと読み込みで同じ関数を使う）。`AssemblyFileVersion` は数字の形（`<口の版>.0.0.0`）で書く（書かないと 0.0.0.0 になる）。`getNativeCore` は `FileVersionInfo` の ProductVersion でこれを読み、今のソースの値と比べる。ProductVersion は DLL を読み込まずに読める（UNC の置き場でも）。
  - 数字の形でない `AssemblyInformationalVersion` を書いても、警告 CS1607 は出ない（出るのは `AssemblyFileVersion` が数字の形でないときだけ。試作で確かめた）。`-warnaserror+` のままビルドできる。
  - ハッシュは、禁止の語（`tools/script_rules.ps1` の WeakHash。SHA256Managed を禁じる）に当たらない方法で求める（今の決まりどおり CryptoServiceProvider）。
  - 版の印は「古い DLL と組み合わさらない」ための印で、「改ざんされていない」ことの確かめにはならない。文書でそう書かない。
- 同じバイト列: この `csc.exe` には `/deterministic` が無く、ビルドのたびに変わる値を 3 か所に書く（PE の見出しの日時・モジュールの GUID（MVID）・その GUID を名前に含む型 `<PrivateImplementationDetails>{…}`）。`build.ps1` の `setNativeFixedIds` が、ビルドした後に、日時を固定の値、GUID をソースのハッシュの先頭 16 バイトに書き換える。同じソース・同じ版の `csc.exe` なら、バイト単位で同じ DLL になる（`tests/tebunko/core/native.Tests.ps1`）。配った DLL を、ソースからビルドし直して確かめられるようにするため。場所を 1 つに決められないときは、書き換えずに止まる。`csc.exe` の版が違うときに同じになるとは言えない。
- DLL の名前は固定（`tebunko.core.dll`）で、置き場は `scripts\native\`（`.gitignore` でコミットしない）。tebunko の動作中は DLL がロックされるので、`build.ps1` は「tebunko を閉じてから実行する」と言って止まる。読み込みを断られた DLL（MOTW 付きなど）も、プロセスが終わるまでロックされる（試作で確かめた）。読み込み中の DLL は上書き・削除できない（`build.ps1` は、始める前に確かめて止まる）が、名前の変更はできる。使っている人がいても入れ替えたいときは、名前を変えてから作る形も取れる（古い名前の片付けが要る）。

**導入（決まったこと）:**

- **公式の zip とインストーラーに DLL を入れる。** 利用者も管理者も、入れるだけで速い経路になる。リポジトリには置かず、配布物を作るたびに、入れるソースからビルドする（`release.yml`）。署名は無い。そのことを開示し、来歴の署名・ハッシュの一覧と、ソースからビルドし直して比べる方法で確かめられるようにする。
  - 採らなかった案: DLL を公式の配布物に入れず、使う会社の管理者がビルドする（管理者のいない利用者には、速い経路が届かないため）。
- **DLL を認めない環境では、消して配れる。** 消せば DLL の無い経路で動き、ステータスバーにも出ない。自分でビルドした DLL に替えて配ることもできる。
- **zip 版:** `tools/new_release_package.ps1` が、zip に入れるソース（git で追跡しているもの）だけを一時フォルダに写して `build.ps1` を動かし、できた DLL を `scripts/native/` に入れる（追跡していない `*.cs` や、手元に置いた DLL を混ぜない）。DLL はカタログ・ハッシュの一覧・部品表にも載る。公開の前に `tools/check_release_package.ps1` が、zip にある `.dll`・`.exe` がこれだけで、zip のソースからビルドし直したものとバイト単位で同じことを確かめる。`getNativeCore` は `scripts\native\` だけを見る。単一 .ps1 版は DLL を含まない。
- **インストーラー版:** 公式のインストーラー（`tools/new_installer.ps1 -Version`。`release.yml`）は、`scripts\` のうち git で追跡しているものだけを並べ（手元に置いた DLL を入れない）、並べたソースから DLL をビルドして足す。zip の DLL と同じバイト列になる。更新のときは前の `scripts\` を消してから入れる（[開示事項](../../safety/disclosure.md)）ので、DLL も新しい版のものに替わる。
  - **`tools/new_installer.ps1 -PackageDir <フォルダ>`（自分でビルドした DLL を入れる形。git が要らない）。** 管理者は、公式の zip を展開して `build.ps1` で DLL をビルドしたフォルダを渡す。手順は [高速化モジュールの導入](../../guide/native.md)。`new_installer.ps1` は、そのフォルダの `scripts\`（DLL を含む）・`LICENSE`・`VERSION.txt` をそのまま入れ、版は `VERSION.txt` から取る。DLL が無い・版の印がそのフォルダのソースと合わないときは止まる。`new_installer.ps1` と `installer\` は、同じタグの「Source code (zip)」（GitHub がリリースに付けるソースの zip）を展開したものを使う。ソースの zip はカタログ・来歴の署名の対象の外なので、配布物の `scripts\` とソースの `scripts\` が同じ中身か（改行の決まりの無いテキストだけ、CRLF と LF の違いは見ない。そのファイルの改行が 2 つの zip で違いうるため。行の途中の単独の CR は違いとみなす。ほかはバイト単位で比べる）、DLL のほかに余分なファイルが無いかを比べ、違えば止まる。`-OutDir` にソースの根を指すと止まる（出力先の `installer\` を消して作り直すため）。
  - 「管理者はタグを clone する」形は採らない。決定は「ビルドの道具は Windows の `csc.exe` だけ（インストーラーには Inno Setup も）」で、社内の PC に git を入れることを前提にできないため。また、zip 版のためにビルドした同じフォルダから作れるので、1 回のビルドで zip 版とインストーラー版の両方を配れ、`VERSION.txt`（タグとコミットの SHA）も公式の zip のものがそのまま入る。
- **安全性の説明は「DLL ありを標準」として書き直す。** 「C# のソースと、それを Windows の `csc.exe` でビルドした署名の無い DLL を含む。DLL が無ければ PowerShell だけで動く。起動のたびにはコンパイルしない」と書く。
- 既定の実行ポリシーの PC では `build.ps1` を直接動かせない。自分でビルドするのは管理者なので、手順書で起動の仕方（`powershell -NoProfile -ExecutionPolicy RemoteSigned -File .\scripts\native\build.ps1`。zip は展開する前にブロックを解除する）を示す。ビルドの失敗の文言は、直し方（展開し直す・閉じてから・書き込める場所で）を添える。手順書に、失敗ごとの直し方の表を置く。
- `build.ps1` は、版の印（ソースの SHA-256）に加えて、DLL そのものの SHA-256 を出す。社内で配った DLL が、そのとき作ったものと同じかを確かめるため（カタログの扱いが決まるまでの代わり）。
- カタログ（`tebunko.cat`）とハッシュの一覧には、公式の DLL も入る。DLL を消した・自分でビルドした DLL に替えたフォルダは、カタログと合わなくなることがある。
  - **決定:** 公式の zip は、手を加える前に、展開したフォルダをカタログで確かめる。自分でビルドした DLL は、`build.ps1` が出す DLL の SHA-256 で確かめる。カタログ・ハッシュの一覧は作り直さない。
  - 採らなかった案: 管理者がビルドした後にカタログとハッシュの一覧を作り直す（管理者の手順が増え、作り直したカタログは公式のものでなくなるため）。
- **共有に置いたとき（決定。2026-12-04）: DLL は写さずに、共有から直接読む。** 読めない置き場（IP アドレスの UNC・MOTW 付きなど）では PowerShell の経路で動き、ステータスバーに出す。制限のある環境・本物の別の PC の共有での確かめの結果で見直す。
  - 採らなかった案: 中身を手元に写してから読む（`Copy-Item` では MOTW ごと写るので読めず、中身だけ（`ReadAllBytes`・`WriteAllBytes`）を写すと読めるが、MOTW を外して署名の無い DLL を読む形になり、利用者のフォルダに書く先も増えるため）。

**課題:**

- `csc.exe` の版が違うと、同じソースからでも DLL のバイト列が違いうる。tebunko が「今のソースの DLL か」を見るのは、バイト列ではなくソースのハッシュ（版の印）である。
- C# 5 までなので、新しい書き方が使えない。`Span` も無い。
- 版を上げるたびにビルドし直す必要がある。し直すまでは PowerShell の経路で動く（DLL が置いてあるのに古いことを、ステータスバーに出す）。
- 決まりの確かめ: `tests/meta/safety.Tests.ps1` が、コンパイラ（`csc.exe`）を呼ぶのは `scripts/` の中では `build.ps1` だけ（`tools/new_installer.ps1` は配布物の外）、アセンブリを読み込むのは `native.ps1` の `LoadFrom` の 1 か所だけ、C# のソースに禁止の語が無いことを確かめる。`build.ps1` は、起動口からたどれる検査と単一 .ps1 化の決まりの対象の外（管理者が直接動かす台本のため）。公式の zip に、高速化モジュールの DLL のほかの `.dll`・`.exe` があると、`tools/check_release_package.ps1` が止める。

### 読み込みと経路の切り替え

**決定:** 「C# か PowerShell か」の分岐は状態層の関数の中に置く。DLL を使うかは、ランスペース（スレッド）ごとに 1 回だけ決める（`scripts/tebunko/core/native.ps1` の `getNativeCore`。結果は `$script:` に持つ。作業スレッドは決め直さず、司令が決めた結果を受け取る）。判断層は DLL を知らない。

**意図:** 呼び出し側・perf の計測の口・層の決まり（`tests/meta/layers.Tests.ps1`）を変えない。分岐が散らばると、どの環境でどの経路を通るかを追えなくなる。

**具体的な形:**

- C# の型名を書くのは `native.ps1` だけ。ほかのファイルは `getNativeCore` が返す値で呼ぶ。
- 読み込み: `[Reflection.Assembly]::LoadFrom`。`native.ps1` の 1 か所だけ。読めないときに `Assembly.Load(byte[])` で読み直さない（AMSI と EDR に咎められる形のため）。
- `getNativeCore` は、最初に言語モード（`$ExecutionContext.SessionState.LanguageMode`）を見て、FullLanguage でなければ、DLL のメソッドを 1 つも呼ばずに「使わない」と決める。catch に頼らない。制限言語モードでは `LoadFrom` が失敗し、`try`/`catch` の中でもメソッドを呼ぶと例外が呼んだ側へ出るため（試作で確かめた）。
- 「DLL なし」の経路に切り替える条件と、そのときの理由（`getNativeCoreStatus` の `Reason`）: PowerShell の経路に倒す切り替え（`disabled`）・制限言語モード（`language-mode`）・単一 .ps1 版（`single-script`）・DLL が無い（`no-dll`）・ソースが無い（`no-source`）・ソースを読めない（`source-unreadable`。ロック・権限）・版の印が違う（`stale`）・ブロックされている（`blocked`。0x80131515）・WDAC（App Control for Business）の方針に止められた（`policy-blocked`。0x800711C7。画面の短い理由は `blocked` と同じ）・そのほかの読み込みの失敗（`load-failed`）・口の版が違う（`contract`）。使えるときは `loaded`。`Placed` は DLL が置いてあるか（置いてあるのに使えないときだけ利用者に知らせるため）。DLL が置いてあるのに使えないときは、画面の起動のときに理由を `gui_error_log.txt` に書く（下のステータスバーと同じ時機）。
- 作業スレッドには `getNativeCore` の結果を必ず渡す（プールには名前を挙げた関数と変数しか入らない）。司令が `exportNativeCoreState` で渡す形にし、取り込みのワーカーはスレッドの始めに `importNativeCoreState` で受け取る（決め直さない。PowerShell の経路に倒す切り替えも一緒に渡る）。`tests/meta/safety.Tests.ps1` が、取り込みのワーカーに渡していることを確かめる。本文の組み立て（T2）はインデクサの司令のスレッドが自分で `getNativeCore` を呼ぶので、渡すものは無い。照合のプールには、検索の司令が `searchContentIndex` で決めた結果を引数で渡す（照合のプールが `getNativeCore` を読み込まないことは、`tests/tebunko/search/native_match.Tests.ps1`（タグ `Meta`）が確かめる）。
- どの経路を通ったかを、ログと perf の結果に出す。インデックス作成のログには、取り込みの始めに 1 行（C# の部品で読むか、使わないときは理由）を書く。perf の取り込みの結果（`tools/perf/measure_ingest.ps1` の JSON の `Native`）には理由を出す。本文の組み立て（T2）は、C# が組み立てずに PowerShell の道でやり直したフォルダを、理由つきでインデックス作成のログに 1 行（色なし。`高速化モジュールを使わずにまとめました（<フォルダ>）: <理由>`。1 回の作成で同じフォルダ・理由は 1 行）出す（`publishIndexFolders`）。フォルダごとの経路は `convertFolderToContentIndex` の戻り値の `Native`（`built`・`fallback`・空）と `NativeReason`。perf の検索の結果（result.json の検索の `Native`）にも理由を出す。perf の入力 `native` が 1（`both` は前の ref にも置く）のときは、置いた DLL を別のプロセスで読み込めること（`loaded`）を確かめてから測る（読み込めなければ失敗にする）。
- **PowerShell の経路に切り替える仕組み**（`setNativeCoreEnabled $false`）を持つ（テストと調べ物のため）。同じプロセスでは DLL を外せないので、「DLL あり → なし」を試すには、この切り替えで `getNativeCore` に「使わない」と言わせる。
- **ステータスバーに出すのは、DLL が置いてあるのに使えないときだけ**（理由つき: ビルドが古い・ブロックされている（0x80131515）・方針に止められた（0x800711C7）・読み込めない。ログにも同じ理由を書く）。DLL を置いていないとき（消して配ったとき・単一 .ps1 版）には出さない。バージョン情報には、どちらの場合も出す。
  - 画面の起動のとき（`loadStartupData` の終わり）に、裏の仕事で `getNativeCoreStatus` を 1 回だけ呼んで決める（`ui/shell/status_bar.ps1` の `startNativeStatusCheck`。ソースのハッシュと DLL の読み込みを画面のスレッドでしない。ツールのフォルダが共有にあれば、ネットワークを調べる列で行う）。結果は、ステータスバーとバージョン情報の両方へ渡す。出すかと文言は判断層の `getNativeStatusView`（`ui/shell/status_bar_view.ps1`）、出す先はステータスバーの右の `NativeStatusText`（`ui/shell/status_bar.ps1` の `showNativeStatus`）。プロセスで 1 回だけ決めるので、出したら閉じるまで出したまま。使えない理由の短い文は、ステータスバーとバージョン情報で同じ関数（`getNativeShortReason`）から取る。理由ごとの文言は [画面に出すメッセージの一覧](../gui/messages.md#画面全体)、利用者と管理者向けの説明は [高速化モジュールの導入](../../guide/native.md#ステータスバーの知らせ)。
  - 出さない理由: 使っている（`loaded`）・DLL が無い（`no-dll`）・制限言語モード（`language-mode`）・単一 .ps1 版（`single-script`）・PowerShell の道に倒す切り替え（`disabled`）。
  - **バージョン情報**の「高速化モジュール：」の行には、いつも出す。使っている（版 = ソースの SHA-256 の先頭 12 文字。`getNativeCoreStatus` の `Mark`）・置いていない・使えない（理由つき。制限言語モード・単一 .ps1 版も理由として出す）。ダイアログは、上の裏の仕事の結果（`ui/about_dialog.ps1` の `setAboutNativeStatus` で覚えたもの）を文にして出すだけ。文は判断層の `getAboutNativeText`（`ui/about_view.ps1`）。

置き場ごとの読み込み（試作で確かめた。2026-12-01。新しい `powershell.exe` から `LoadFrom`）:

| 置き場 | ゾーン | 結果 |
|---|---|---|
| ローカル | MyComputer | 読める |
| ローカル＋MOTW（ZoneId=3） | Internet | 読めない（0x80131515。loadFromRemoteSources） |
| 上に `Unblock-File` をかけたもの | MyComputer | 読める |
| ホスト名だけの UNC（`\\<ホスト名>\共有`） | Intranet | 読める |
| IP アドレスの UNC | Internet | 読めない（0x80131515） |
| `\\localhost\共有` | — | 読めない（0x80070002。ローカルのパスとして探される） |
| 読み取り専用・MOTW なし | MyComputer | 読める |
| 読み取り専用＋MOTW に `Unblock-File` | — | `Unblock-File` はエラー無しで返るが印が残り、読めない |
| WDAC（App Control for Business）でフォルダを拒む方針（2026-12-05。GitHub Actions の Windows Server 2025 の実行機。#393 の run 47385632909） | — | 読めない（0x800711C7。CodeIntegrity のイベント 3077・3033 が残る） |

- 起動のときに `scripts\` 全体へ `Unblock-File` をかけている（`gui.ps1`・`tebunko.bat`）。DLL も含まれるので、EDR からは「Mark-of-the-Web を外して、署名の無い DLL を読み込む」形に見える（[開示事項](../../safety/disclosure.md#c-の部品dll)）。
- 書けない置き場では起動時の `Unblock-File` が黙って効かないので、読み込みの失敗の理由（ブロックされている）をステータスバーとログに出す。
- 共有に置くと、使っている全員のプロセスが DLL をロックするので、だれかが使っている間は同じ名前でビルドし直せない。
- 冷えた状態の `LoadFrom` は平均 30 ms（13〜53 ms。2 回目 20 ms）。ARM64 の VM（Defender 以外のウイルス対策）で測った値。
- x64・Defender ありでも、冷えた `LoadFrom` は約 20 ms（保護なし 20.0 ms・保護あり 20.2 ms・DLL のフォルダを除外 19.8 ms。温まった 2 回目は 8.2〜8.7 ms）で、保護の有無で差は無かった。型を引いてメソッドを 1 回呼ぶまでで約 33 ms、ビルドは約 250 ms（PoC #368。run 46910673433。Xeon 8370C・4 論理コア。EPYC 7763 ではないので時間は参考）。検索の 1 回目の時間には効かない。Defender が `LoadFrom` の時点で検査したか（書き込みの時点で済んでいたか）は見分けられない。
- 制限言語モード（マシンの環境変数 `__PSLockdownPolicy=4` で再現。プロセスの環境変数では効かない）で、言語モードを先に見る形は `$null` を返し、例外もエラーも出なかった（PoC #368）。
- AppLocker・WDAC の方針の下では、AppLocker で強制した制限言語モードは `language-mode`、AppLocker の DLL の規則の下は `loaded`、WDAC で DLL を拒むと 0x800711C7 で `policy-blocked`（画面の短い理由は `blocked` と同じ「Windows がブロック」）になる（理由と確かめた範囲は [制限のある環境](../../guide/native.md#制限のある環境applockerwdac)）。
- 未確認: FQDN の UNC（Internet のゾーンの見込み）・本物の別の PC の共有・WDAC で強制された制限言語モード。

### 本文の組み立て（T2）

**決定:** インデックス作成の司令が、置き場のフォルダ 1 つを本文インデックスにまとめるとき（`convertFolderToContentIndex`。[入れ替えと書き出し](../index-data/publish.md#本文インデックスへの書き出しpublishindexfolders)）、DLL があれば中身の組み立てを C# の部品（`scripts/native/ContentIndexBuilder.cs`）で行う。読むのは置き場の TSV・頼みでメモリで渡された本文・前の本文インデックスのファイルだけで、C# はファイルを書かない・消さない。書く・消す（一時ファイルからの置き換え・元のファイルが無くなったファイルの削除・TSV のフォルダの削除・リンクの確かめ）は、DLL の有無にかかわらず PowerShell（`saveBuiltContentIndex`）が行う。

**意図:** まとめは司令の 1 本の線に乗る（[取り込みの並列化 の「これからの形」](../indexing/parallel.md#インデックスを一から作る目標から出る2-つの線)）。PowerShell では、場所 1 つごとの関数の呼び出し（メタ情報の行・名前の符号化）と並べ替えが重い。

**具体的な形:**

| 項目 | 中身 |
|---|---|
| 呼ぶ所 | `convertFolderToContentIndex`（状態層）→ `invokeNativeContentIndex` が `getNativeCore` を見て、頼みの項目（`newContentIndexRequestFields`）を作り、`buildNativeContentIndex`（`native.ps1`。型名を書くのはここだけ）を呼び、組み立てたら `saveBuiltContentIndex` で書く・消す |
| 頼み・答え | `ContentIndexRequest`（フォルダ・前の本文インデックスのフォルダ・外す元のファイル名・大きさの上限・形式の定数・メモリで渡す本文（元のファイル名の並びと、場所ごとの元のファイルの番号・場所・TSV のファイルの中身の並び。[入れ替えと書き出し](../index-data/publish.md#本文インデックスへの書き出しpublishindexfolders) の「メモリで渡す本文」））→ `ContentIndexResult`（ファイルごとの名前・消すか・書き直すか・中身、TSV のフォルダ、元のファイルの数、TSV の数） |
| 形式の定数 | 区切りの印・版・ファイル名のパターン・元のファイルのフォルダのパターン・場所の種類・拡張子と種類は、判断層（`content_index_format.ps1`・`index_name.ps1` など）の値を頼みで渡す。2 つの実装（C# と PowerShell）にあるのは計算の規則: メタ情報のキー（ファイル名・種類・シート・ページ・スライド・部分・対象・非表示・埋め込み）と「本文」「ノート」「はい」の値、決まった場所の固定名（`page_`・`slide_` など）とページ・スライドの番号の形、値と場所の名前の符号化（`%XX`）、本文の改行と区切りの文字のそろえ方、並べ方 |
| DLL が無いとき | 今の PowerShell の道（`getIndexFolderBooks` から `planContentIndexParts`・`writeContentIndexPart`） |
| C# が組み立てないとき | 新しく入れる元のファイルが 1 つで検索の上限を超える・TSV の合計が上限の半分を超える（塊に分けるかもしれない・入れずに取り込み直しにする）・前の本文インデックスのファイルが検索の上限を超える・版が違う・形が崩れている・同じ番号のファイルが 2 つある・場所の番号が整数にできない・ファイルの番号が整数の上限に届いている・並べ替えの鍵が序数の比べでも同じになる（並べ方の安定さで順が決まる）・メモリで渡す本文の頼みの形が崩れている（並びの長さが違う・元のファイルの番号が範囲の外・名前が空）か同じ名前が 2 つある（PowerShell の道も例外にする）・C# が例外を出した。どれも PowerShell の道でやり直す（例外の文言・取り込み直し・外した上限超えのファイルは、PowerShell の道が作る） |
| 並べ方 | PowerShell と同じ（`sortByCultureThenOrdinal`）。現在のカルチャ・大文字と小文字を区別しない比べで並べ、それで同じになる鍵（ソフトハイフン・ß と ss・NFC と NFD など）は序数の比べで並べる。元のファイルはフォルダごとに分けてから、中の場所は鍵の順、元のファイルは最初の場所の鍵の順に並べる（`getIndexFolderBooks`）。新しく足す元のファイルは元のファイル名の順（`planContentIndexParts`）、前のファイルにもうある元のファイルは前のファイルの中の順のまま。名前の比べ・名前を鍵にする表は、大文字と小文字だけを区別しない序数の比べ（`testSameName`・`newNameTable` と同じ） |
| 同じ結果の確かめ | `tests/tebunko/index/content_index_native.Tests.ps1`（DLL のある run だけ）。同じ置き場を 2 つ写して両方の道でまとめ、本文インデックスと TSV のフォルダをバイト単位で、戻り値を項目ごとに比べる（文字列は序数で比べる）。種類ごと・場所の名前ごとの表（全角と半角・かなだけが違う名前、無視される文字で終わる中身を含む）、前の本文インデックスとまぜる・外す・版 3 の入れ替え、組み立てないときの表（版の違い・上限超え・番号の桁あふれ・同じ番号が 2 つ・形の崩れ・番号の上限・序数でも同じになる並べ替えの鍵（同じ元のファイルに、同じ場所に戻る TSV が 2 つ）・読めない TSV）、名前がハイフン・ソフトハイフン・全角半角・かな・アクセント・ß と ss・NFD と NFC だけ違う 2 つの元のファイル（作りたてと、前のファイルへの入れ替え・足す）、地域の設定（en-US・tr-TR・de-DE・sv-SE）、足す・入れ替える・外すを乱数で 8 回続ける表（種 3 つ）、メモリで渡す本文（置き場の TSV を読んでメモリにし、C# と PowerShell の道が同じで、置き場の TSV のときとも同じか。作りたて・前の本文インデックスとまぜる・名前がハイフンだけ違う・上限に近くて組み立てない・同じ名前の前の回の残りのフォルダと場所の無い本文・同じ名前を 2 つ渡すと両方の道で同じ例外・頼みの形が崩れていると組み立てない）。PR の CI は「DLL あり」の 2 回目で、この表とまとめのテスト（`content_index_store.Tests.ps1`）を流す。呼び出しの CI（毎日・リリース）は、既定のテスト全部が「DLL あり」で C# の道を通る |

### 結果の表の見出し分け（T7）

**決定:** 検索の結果を表に移すとき（`pumpSearch`。[画面を固まらせない待たせ方](../gui/responsiveness.md#ヒットを見出しに分ける処理は-c-で行う)）、DLL があれば、照合の部品（T5）が返したヒットを元のファイルの見出しに分ける繰り返しを C# で行う。見出しの型（`FileGroup`）も C# で持つ。

**意図:** ヒットのあるファイルが多い検索で、照合が終わってから表がそろうまでの待ちを短くする。PowerShell では、見出しを 1 つ作るたびにかかる時間が、ファイルの数だけ積み上がる。

**具体的な形:**

| 項目 | 中身 |
|---|---|
| 呼ぶ所 | `pumpSearch` → `groupQueuedHits`（画面層。画面のスレッド）→ `groupNativeHits`（`native.ps1`）→ `ResultGrouper.Group`（`ResultGroups.cs`） |
| 頼み・答え | 頼み `ResultGroupRequest`（受け渡しの列・画面が持つ見出しの一覧・1 回に取り出す数・開いておくか・置き換える文字の正規表現・要約の形・種類と場所の表記の覚え）は検索ごとに 1 つ作って続けて渡す。答え `ResultGroupAnswer` は、取り出した数・受け持たない形が来たか・覚えに無い拡張子か場所・開いている見出しに足したか |
| 決まりの正本 | ファイルの種類（`getContentIndexFileKind`）と場所の表記（`describePlace`）は PowerShell。覚えに無い拡張子・場所が来たら、C# は取り出さずに答えで返し、PowerShell が求めて覚えに足してからもう一度呼ぶ（C# から呼び返さない）。求められないヒットは、例外を出してその 1 件を捨てる（残すと検索が終わらない）。置き換える文字・要約の形（`fileLocationsFormat`）も頼みで受け取る |
| 部品を使うかの決め方 | 起動時の裏の仕事（`startNativeStatusCheck`）が決めた結果を、画面のスレッドが `importNativeCoreState` で受け取る。画面は `getDecidedNativeCore` で読むだけで、決めに行かない |
| 受け持たないもの | 照合の部品のヒット（`Hit`）でないもの（ファイル名検索のヒット・PowerShell の道の照合のヒット）・表への反映（`flushResults`）・行を作る処理・開く/閉じる・並べ替え・絞り込み |
| 見出しの型が 2 つあること | 見出しを受け取る PowerShell の関数は型を書かない。見出しかは `IsFileHeader` で見分ける。項目とメソッドが同じことをテストで確かめる |
| 同じ結果の確かめ | `tests/tebunko/ui/search/native_result_groups.Tests.ps1`（DLL のある run だけ）。同じヒットの列を両方の道に流し、見出しの全部の項目・並び・まとまり・表の項目を比べる。製品の検索の結果を C# が全部受け持つことも確かめる。表の操作（開閉・並べ替え・絞り込みなど）は、`result_list.Tests.ps1` を DLL のある run で C# の見出しの型でも流す |

### 索引の作成（T3）

**決定:** gram 索引を本文インデックスに合わせるとき（`updateGramIndexOf`。[gram 索引 の「作り方」](../index-data/gram-index.md#作り方)）、DLL があれば、2-gram を数えるのと区画を書くのを C# の部品（`scripts/native/GramBuilder.cs`）で行い、行まで絞れる 記録まで の区画（[gram 索引 の「記録まで の区画の部分」](../index-data/gram-index.md#記録まで-の区画の部分)）を作る。DLL が無いときは、今の PowerShell の道で 文書まで の区画を作る。検索で記録の一覧を引いて行まで絞るのは、下の [索引の問い合わせ（T4）](#索引の問い合わせt4)。

**意図:** 記録まで の区画は、PowerShell で作ると遅すぎる（全部の行の 2-gram を数えて並べる）。DLL が無い環境は今の 文書まで の区画のままにし、遅くしない。

**具体的な形:**

| 項目 | 中身 |
|---|---|
| 呼ぶ所 | `updateGramIndexOf`（状態層）→ `newGramSegmentsOf` が `getNativeCore` を見て、数える作業（`countGramTask`。最大 4 スレッド）と区画の書き出し（`writeNativeGramSegment`）を C# の道で行う。型名を書くのは `native.ps1` の `scanNativeGramFiles`・`writeNativeGramParts` だけ |
| 頼み・答え | 数える: `GramScanRequest`（ファイルの並び・数えたときの更新日時と大きさ・大きさの上限・メタ情報の行の印・場所を始めるキー・記録の表の点の間隔・記録の番号の並びを書くストリーム）→ `GramScanResult`（ファイルごとの数えたか・2-gram・2-gram ごとの記録の数・記録の数・ストリームの中の場所と長さ・記録の表の点・場所の表の材料）。書く: `GramWriteRequest`（区画の一時ファイルのストリーム・文書の表の値・数えた答え・一時ファイルのパス・よく出る 2-gram の千分率・記録の表の点の間隔と点・場所の表の材料）→ `GramWriteResult`（2-gram の数・組の数・部分ごとの長さ・よく出る 2-gram の数） |
| C# が書くもの | PowerShell が開いて渡したストリームだけ（記録の番号の並びの一時ファイル `gram-run.<作業の番号>.tmp` と、区画の一時ファイル）。一時ファイルを作る・消す・区画に名前を付ける・目録を書くのは PowerShell |
| 形式の定数 | 区画の見出し・部分の種類・細かさ・文字のそろえ方の名前は、PowerShell（`gram_index.ps1`）が見出しを書く。C# は見出しの後ろの部分だけを書き、PowerShell が部分の長さを自分の計算と比べる（`testGramPartsWritten`）。よく出る 2-gram の千分率（`gramFrequentPermille`）・記録の表の点の間隔（`gramRecordPointInterval`）・メタ情報の行の印（`contentIndexMark`）・場所を始めるキー（`contentIndexPlaceKeys`）・読むファイルの大きさの上限（`contentIndexSearchMaxBytes`）は頼みで渡す。2 つの実装にあるのは計算の規則: 場所の区切り方（照合と同じ `ContentPlaces.cs`。`readContentIndexPlaces` の写し）・文字のそろえ方（`lower-invariant-v1`。読み方は `readContentIndexText` と同じ `StreamReader`）・メタ情報の行の除き方・辞書と文書の一覧の並べ方（同じ `Array.Sort`） |
| メモリ | 記録の番号の並びは作業ごとに一時ファイルへ書き、区画を書くときに 2-gram の順に読みながら記録の一覧の塊を 1 つずつ書く。区画 1 つ分の記録の一覧をメモリに持たない（作るときのメモリのピークは 800 MB 以下にする。メンテナの決定 2026-12-05。perf の `gram_peak_working_set_mb`） |
| C# が例外を出したとき | 書きかけの区画と一時ファイルを消し、PowerShell の道で 文書まで の区画を作る |
| 同じ結果の確かめ | `tests/tebunko/index/gram_native.Tests.ps1`（DLL のある run だけ）。同じ本文インデックスのファイルから両方の道で区画を作り、見出しの数・文書の表（記録の数を除く）・辞書・文書の一覧をバイト単位で比べる。記録の一覧は、テストの中の PowerShell の読み手で戻し、本文を 1 行ずつ数えた答えと比べる（よく出る 2-gram は塊が空で K 個ちょうど）。記録の表は、点の文字の位置へ飛んで読んだ行が頭から数えた同じ記録の行と同じことを、場所の表は、開いてよい名前でない元のファイルの場所も含めて `readContentIndexPlaces` が開いた順と記録の範囲が同じで、場所の文字だけから同じ場所の名前・セル番地の行か・開始行が求まることを確かめる。表は文字のそろえ方（大文字・トルコ語の İ・デザレット文字など）・区切り（タブ・U+2028・行頭でない RS・CR・空の行・最後に改行が無い）・不正なサロゲート（2 つ目の点より前にあるものも）・BOM が無い・頭が `FF FE 00 00`（UTF-16LE として読み、表を作る）・場所の中の行の途中の RS（表なし）・奇数の長さ・同じ 2-gram を多くの文書が持つ（並べ替えで文書の順が入れ替わる）・区画が複数・大きすぎる・読めないファイル。PR の CI は「DLL あり」の 2 回目で、この表と gram 索引のテスト（`gram_index_store.Tests.ps1`・`gram_build.Tests.ps1`）を流す |

### 索引の問い合わせ（T4）

**決定:** 検索で gram 索引を引くとき（`getGramContentIndexFiles`。[gram 索引 の「使う条件と順序」](../index-data/gram-index.md#使う条件と順序)）、DLL があり、区画が 記録まで のときは、C# の部品（`scripts/native/GramQuery.cs`）で記録の一覧を引き、同じ記録（行）が絞りの条件の全部の節を満たす文書だけを候補にする。記録の表と場所の表があれば、候補の文書ごとに、候補の行だけを本文の途中から読む道しるべも返し、照合（T5）が候補の行だけを読む（[検索を速くする仕組み の「候補の行だけを読む」](../search/speed.md#候補の行だけを読むdll-があるとき)）。DLL が無い・区画が 文書まで・記録の一覧が読めないときは、今の PowerShell の道で文書の一覧だけで絞る（ファイルまで）。

**意図:** 語の 2-gram を全部含むが、同じ行には含まない文書（散らばる語）を、本文を読む前に外す。照合する本文の量が減り、冷えた 1 回目の時間が候補の大きさに比例して延びるのを抑える。当たりは 1 行に収まるので、結果は文書まで で絞ったときと同じ。

**具体的な形:**

| 項目 | 中身 |
|---|---|
| 呼ぶ所 | `getGramContentIndexFiles`（状態層）→ インデックスごとに `dropGramIndexFiles` が区画を開き、区画ごとに `getGramQueryCandidates`（`gram_index_store.ps1`）が `getNativeCore` と `getGramRecordQueryLayout`（判断層。行まで引ける区画か）を見て、`queryNativeGramSegment`（`native.ps1`。型名を書くのはここだけ）を呼ぶ |
| 頼み・答え | `GramQueryRequest`（区画のストリーム・文書の数・2-gram の数・部分の場所・節ごとの 2-gram・塊の始まりを全部確かめるか）・記録の表と場所の表の場所（無ければ -1）→ `GramQueryResult`（読めたか・理由・候補の文書の番号・文書ごとの候補の記録の番号（全部の記録のときは null）・候補の記録の数・文書ごとの道しるべ `RecordRange`（候補の記録（どの場所にも入らないものを除く）・記録の表の点の間隔と点・候補の記録を含む場所の記録の範囲と場所の文字。表なし・全部の記録が候補・表が決まりに合わない文書は null）・表が読めなかったか） |
| C# が読むもの | PowerShell が開いて渡した区画のストリームだけ（読むだけ。閉じるのも PowerShell。ハンドルは検索ごとに閉じる今の決まりのまま）。読むのは、辞書の二分探索・引く 2-gram の文書の一覧の行・記録の一覧の頭と塊の始まりと塊・文書の表の記録の数と、候補の文書の記録の表の点と場所の表の場所（区画を初めて引くときは、2 つの表の文書ごとの始まりの表全部も読んで確かめる） |
| 形式の定数 | 部分の場所は、PowerShell（`gram_index.ps1`）が見出しから求めて頼みで渡す。2 つの実装（C# の読み手と、テストの中の PowerShell の読み手）にあるのは記録の一覧の読み方（[gram 索引 の「記録の一覧（RECL）」](../index-data/gram-index.md#記録の一覧recl)）: 塊の縮め方・可変長の符号・記録の番号の差分 |
| 記録の一覧が決まりに合わないとき | C# は `Done = false` を返し、PowerShell がその区画を文書の一覧だけで引く。読めなかった区画は、開いた区画の入れ物に覚えて次の検索でも C# に渡さない。塊の始まりの表全部の確かめ（0 から減らない・長さ 0 の塊の数が K）は、区画を初めて引くときだけ行い、通った区画を覚える |
| C# が例外を出したとき | その検索は、その区画を文書の一覧だけで引く（覚えない） |
| 返すもの | 検索の結果に足すのは、候補の記録の数（`Gram.Records`。検索の要求の `GramRecords`。計測が読む）と、候補の行だけを読むファイルの数（`Gram.Ranged`）。道しるべは、`getGramContentIndexFiles` が照合するファイル（列挙した要素の写し）の `Range` に入れ、照合（T5）に渡す。記録の表か場所の表が読めなかった区画（`TablesUnreadable`）は、開いた区画の入れ物に覚えて次から表を渡さない |
| 同じ結果の確かめ | `tests/tebunko/search/gram_query_native.Tests.ps1`（C# を使う表は DLL のある run だけ）。語の種類（1 節・空白で区切った語・英字の大小・全角と半角・数字・タブをまたぐ語・よく出る 2-gram を含む語・よく出る 2-gram だけの語・行をまたぐ語・0 件・取り出せる正規表現・取り出せない正規表現・1 文字）ごとに、行まで絞った結果・文書まで絞った結果（`setNativeCoreEnabled $false`）・全部を照合した結果の、ファイル名・場所・行番号が同じ。候補の記録が、本文を 1 行ずつ見た答え（語を含む行）を必ず含む。複数の節・記録の一覧が壊れた区画・C# が使えない・例外の表。DLL のある run では `gram_index_store.Tests.ps1` の絞り込みの表も行まで引く道を通る |

### 照合（T5）

**決定:** 本文インデックスのファイル 1 つの中の照合（全文への照合・場所の一覧の読み・行ごとの照合・ヒットの作成・数えるだけの照合）を C# にする（`scripts/native/Matcher.cs`・`ContentPlaces.cs`）。DLL が無い・使えないときは、今までの PowerShell の照合（`searchContentIndexFiles` の中）が動き、結果は同じ。

**意図:** 遅さの元の、ヒット 1 件ごとの PowerShell のループ（行番号の数え・行の切り出し・`pscustomobject` の作成）を除く。中止・上限・時間切れ・読んだ内容の使い回しを 2 つの言語に分けないよう、ファイルを読む所とファイルとファイルの間の扱いは PowerShell に残す。

**具体的な形:**

- 呼ぶ所: `searchContentIndexFiles`（照合のプールの作業 1 つ分。1 スレッドのときは検索の司令）が、ファイルを 1 つ読むごとに `Matcher.Run` を 1 回呼ぶ（`matchNativeContentIndexFile`）。DLL を使うかは検索の司令が `searchContentIndex` で `getNativeCore` を呼んで決め、照合のプールには結果を引数で渡す（作業のスレッドは決め直さない）。
- PowerShell に残すもの: ファイルを読む（`readContentIndexSearchText`）・読んだ内容の使い回し（`newTsvTextCache`）・飛ばしたファイル（`Skipped`）・ファイル 1 件ごとの中止（要求の `Stop`）と、件数の合図（`gate`）の欄への書き込み・上限を超えた分の扱い（`searchContentIndex`）。
- 頼み（`MatchRequest`）: 口の版・本文（ファイル 1 つ分の文字列）・ヒットに入れる名前（`Root`・`RelPath`・`RelDir`）・照合の条件（`MatchSpec`）・規則の定数（`ContentRules`）・上限（`Max`）と前のファイルまでのヒットの数・数えるだけに切り替えたか・前のファイルまでの件数・件数の合図（`Gate`。`int[]` をそのまま渡す）・合図を見る間隔。頼みは作業 1 つで 1 つ作り（`newNativeMatchRequest`）、ファイルごとに中身と件数を入れ直す。
- 照合の条件（`MatchSpec`）: しかたの名前（`Method`。今は `regex` だけ）・行用と全文用の正規表現のパターン・オプション・時間切れ・照合の流し方（`lines`・`filter`・`scan`）・元のファイル名の条件（含む・除く）・除く場所。どれも判断層（`newSearchRegex`・`newFileFilter`・`newPlaceExclude`・`getRegexScanMode`）が作った正規表現から、パターンとオプションで渡す（C# の中で `Regex` を作る）。数えるだけの正規表現は、C# が全文用のものから `newContentIndexCountRegex` と同じ形で作る。序数の `IndexOf` のしかたは足さない（全件の出力の目標は CSV・TSV だけに当て、正規表現のままで届くため。[検索結果ファイル の「採らなかった案」](../search/output.md#採らなかった案)）。
- 規則の定数（`ContentRules`）: メタ情報の行の印・読める版・場所を始めるキー・Office・テキスト・PDF の拡張子と種類・開いてよい名前に使えない文字・場所の種類の名前・テキストの長い行を切る長さ。どれも PowerShell の値を渡す（正本は PowerShell）。
- 答え（`MatchResult`）: ヒット（`Hit[]`）・全文に一致したか・照合の後の件数と、数えるだけに切り替えたか・止める印を見て止めたか・上限で止めたか・1 行ずつの照合の時間切れ。PowerShell は、ヒットを今と同じ `List[psobject]` に入れ（`[psobject[]]` で包む。`List[object]` は `@()` に渡すと 5.1 で落ちる）、時間切れは今と同じ例外（`RegexMatchTimeoutException`）にして、今の catch で扱う。
- C# に写した規則: `readContentIndexPlaces`（場所の名前の組み立て `convertContentIndexMetaToPlace`・値の戻し `decodeContentIndexValue`・開いてよい名前 `testSourceBookName`・種類 `getContentIndexFileKind`・セル番地の行 `testCellPrefixedPlace`・開始行）・`testCellPrefixedHit`・`truncateHitLine`・`testContentIndexCountable`・`countContentIndexLineHits`。文字列の比べは PowerShell に合わせる: `-eq`・`-contains` は InvariantCulture の、`[ordered]`・hashtable のキー（Office の拡張子の表・メタ情報のキー）は CurrentCulture の、大文字と小文字を区別しない比べ（どちらもソフトハイフンのような無視される文字を無視する。序数の比べにすると、こうした文字を含む名前で結果が変わる）。
- 中止: C# は、ファイルの途中では件数の合図の止める印（`Gate[0]`）だけを見る。見る所は PowerShell の道と同じで、ヒット（数えるだけの間は数えた 1 件）が合図を見る間隔（`checkEvery`）に達するごとと、数えるだけの 1 行ずつの照合（`filter`・`scan`）の 1,024 行ごと。数えるだけの `lines` の照合でファイルの残りをまとめて数える所（`countContentIndexLineHits`）は、途中で見ない。PowerShell の道はこれらの所で要求の `Stop` も見るが、C# の道は要求の `Stop` をファイル 1 件ごとにだけ見る（ファイルを読む前。PowerShell の道と同じ所）。合図は上限のある検索にだけあるので、上限の無い検索（全件の出力の照合し直しなど）は、C# の道ではファイル 1 つの照合の途中で止まらない（ファイル 1 つは C# なら数十ミリ秒）。
- 読んだ内容の使い回し: C# の道は、キャッシュに中身と、C# が読んだ場所の一覧（`ContentPlace[]`。`readContentIndexPlaces` の要素と同じ項目の名前）を入れる（入れる前に、一致しなくても場所の一覧を読んで形を確かめる。崩れたファイルは今と同じく飛ばし、キャッシュに入れない）。PowerShell の道と前後の行の読み（`readContentIndexLines`）は、同じ項目の名前で読んで使い回す。場所の一覧が無いもの（キャッシュにあって一致しなかったもの）は、使うときに読んで入れる（`getCachedContentIndexPlaces`）。
- 候補の行だけを途中から読む: gram 索引を行まで引けたファイル（照合するファイルの要素の `Range`。[索引の問い合わせ（T4）](#索引の問い合わせt4)）は、PowerShell がファイルを読まずに `matchNativeContentIndexRange` で頼みに道しるべ（`Range`）・読むファイル（`Path`）・索引に載っていた更新日時と大きさ（`Ticks`・`Size`）を入れて `Matcher.Run` を呼ぶ（本文 `Text` は渡さない）。C# は読むだけでファイルを開き、候補の行の手前の点へ Seek して候補の行だけを照合する（`scripts/native/MatchRange.cs`。飛ぶ先が読んだ中にあればそこから渡す。遠くへ飛ぶときは 8 KB、近くへ飛ぶときは間の長さに合わせて、続けて読むときは倍ずつ、64 KB まで読む）。途中から読めないとき（読む間に置き換わった・BOM が UTF-16LE でない・1 行目が読める版の行でない・点が行の頭を指さない）は、読んだ分を捨てて `RangeFailed` を返し、PowerShell が今の道（全体を読んで照合）でやり直す。途中から読んだ中身はキャッシュに入れない。全体がキャッシュにあるファイル・大きすぎるファイルは、途中から読まずに今の道で照合する。細部は [検索を速くする仕組み の「候補の行だけを読む」](../search/speed.md#候補の行だけを読むdll-があるとき)。
- 口の版（`NativeInfo.Contract`・`$script:nativeContract`）は 11（照合の口の項目を決めたときに 2、Word・PowerPoint の読み手の頼みに XML の入れ子の上限 `XmlMaxDepth` を足したときに 3、gram 索引を数える頼み `GramScanRequest` に場所を始めるキー `PlaceKeys` と記録の表の点の間隔 `Interval` を足したとき（無いと例外にする）に 4、照合の頼み `MatchRequest` に候補の行だけを読む道しるべ `Range`（と `Path`・`Ticks`・`Size`。`Range` があるときは本文 `Text` が無くてよい）を、索引の問い合わせの頼みと答えに記録の表と場所の表を足したときに 5、Word・PowerPoint の読み手の頼みに種類 `xlsx` とシートの流れ読みの上限 `SheetStreamMaxBytes`（`xlsx` のときは 1 以上でないと例外にする）を足したときに 6、本文の組み立ての頼み `ContentIndexRequest` にメモリで渡す本文（`MemoryBookNames` など。前の DLL は読まずに置き場の TSV だけでまとめてしまう）を足したときに 7、検索結果の出力の頼み `ExportWriteRequest` にファイル名検索のヒットの種別 `FileNameKind` を足したときに 8、.xlsx の書式の再現とブックの読み手の頼みに画面の表示の字の型 `Display`（と地域の設定の名前 `CultureName`）を足したときに 9、.xlsx のブックの読み手の頼みに 1 冊の読んだ字の量の上限 `TextMaxChars` を足したときに 10、.xlsx の書式の再現とブックの読み手の頼みから字の型 `Display` を消した（いつも画面の表示の字で作る）ときに 11。土台の空の形は 1）。
- C# の部品の誤り（形の崩れ `InvalidDataException` のほかの例外）は、ファイルを飛ばして隠さず、検索の失敗にする（`matchNativeContentIndexFile` が例外に印を付け、`searchContentIndexFiles` の catch が投げ直す）。形の崩れ・読めない・大きすぎるファイルは、PowerShell の道と同じく飛ばして `Skipped` に入れる。

**ヒットの型:** C# の道のヒットは `Tebunko.Native.Hit`（`Root`・`RelPath`・`RelDir`・`FileName`・`Book`・`Location`・`LineNumber`・`Line`）。PowerShell の道は今の `pscustomobject` のまま。

- 項目は、今の `pscustomobject` と同じ名前・同じ順で宣言する（プロパティの並びを比べるテストがある。画面・出力・コピーは項目の名前で読む）。
- 受け渡しの型の決まり（公開フィールドだけのクラス）の例外として、プロパティ（`get`・`set`）にする。PowerShell の書式・`Select-Object`・`PSObject.Properties` から、`pscustomobject` と同じに見せるため。
- `Should -BeOfType [pscustomobject]` は、PSObject に包まれるので通る。試作（PoC #364）で、画面のテスト（gui-smoke と gui-repeat）も通った。

**確かめ方:** `tests/tebunko/search/native_match.Tests.ps1` が、同じ本文インデックスと条件で、PowerShell の道（`setNativeCoreEnabled $false`）と C# の道の結果（ヒットの 8 項目の値と並び・総数・打ち切り・時間切れ・中止・飛ばしたファイル）を比べる。語 25 個（文字どおり・正規表現の `lines`・`filter`・`scan`・大文字小文字・メタ情報の行に当たる語・不正な正規表現）× 上限（なし・1・3・1,000）× 並列の有無・対象ファイル・図形とコメントの切り替えと、場所の名前の端（数でないページ・開始行・非表示・ノート・埋め込み・符号化した名前・開いてよくない名前）・拡張子にソフトハイフン（比べで無視される文字）がある名前・サロゲートペアと結合文字を含む長い行・分けた塊（版 3）・壊れたファイル・キャッシュを 2 つの道でまたぐ場合・上限ちょうどと ±1・中止・時間切れ（全文だけの時間切れで 1 行ずつに切り替わる場合と、上限を超えた後の時間切れ）。C# の部品を直に呼んで、止める印を見る所（合図を見る間隔ごと・1,024 行ごと）と、部品の誤りを飛ばさずに伝えることも確かめる。CI の「DLL あり」は、PR でも検索のテスト（`tests/tebunko/search`）を流す（[CI](../testing/ci.md)）。

**速さ:** perf.yml（scale 1・Defender あり・比べる相手と同じジョブで交互に 4 組測る。値は組ごとの 3 回の検索の中央値の、組の間の中央値。件数はどれも相手と同じ）。

DLL あり（入力 `native` 1）と main の比べ（run 47124206453。測ったのは 9a8b1a9。AMD EPYC 7763）:

| 語（perfdata） | main | DLL あり | 比 |
|---|---:|---:|---:|
| 0 件 | 178 ms | 181 ms | 1.02 |
| まれ | 203 ms | 249 ms | 1.23 |
| 正規表現（文字あり） | 224 ms | 259 ms | 1.16 |
| 散らばる組 | 28,887 ms | 2,120 ms | 0.07 |
| 多い（行の 5%。全件の出力の前の検索） | 90,754 ms | 6,278 ms | 0.07 |
| 上限近くに散らばる | 92,613 ms | 5,907 ms | 0.06 |
| 1 文字（頭に近い） | 93,142 ms | 9,518 ms | 0.10 |
| 大量 | 110,614 ms | 18,321 ms | 0.17 |
| 正規表現 | 111,967 ms | 19,720 ms | 0.18 |

- 当たりの少ない語（まれ・正規表現（文字あり））が 40〜50 ms 遅いのは、語ごとのプロセスの 3 回目の検索の列挙と索引の絞り（照合の前）が約 60 ms 延びたため（周期的な GC の当たり方の違い。受け入れた）。2 回目の検索は main と同じ（まれ 191〜207 ms・main 192〜209 ms）で、照合の時間（約 50 ms）も同じ。語ごとのプロセスの 1 回目の検索は DLL ありの方が速い（まれ 1.6 秒・main 2.3 秒）。

DLL なしと、G4（[性能の目標](performance.md)）の基準 0a647f62 の比べ（run 47226993067。測ったのは c02b09d。語を 6 つに絞った。実行機の CPU が Intel Xeon 6973P-C で判定の正とする EPYC 7763 ではなく、温まった状態（入力 cold 0）で測ったので、参考の値。正式な判定は、リリースの前にまとめて EPYC 7763・冷えた状態（cold 1）で行う）:

| 語（perfdata） | 0a647f62 | DLL なし | 比 |
|---|---:|---:|---:|
| 0 件 | 80 ms | 73 ms | 0.92 |
| まれ | 127 ms | 126 ms | 1.00 |
| 正規表現（文字あり） | 142 ms | 140 ms | 0.99 |
| 散らばる組 | 14,184 ms | 14,847 ms | 1.05 |
| 多い（行の 5%。全件の出力の前の検索） | 45,334 ms | 44,662 ms | 0.99 |
| 大量 | 71,963 ms | 73,408 ms | 1.02 |

- どの語も G4 の幅（+10%）の中。通った道は計測の結果（result.json の検索の `Native`）に残る（DLL なしは `no-dll`）。
- DLL なしと main の比べ（run 47124191561。9a8b1a9・EPYC 7763。6 時間の上限で止まり、main 3 組・この版 2 組の値）でも、全部の語で main の ±2% の中だった。

### Word・PowerPoint の読み手（T1 抽出の一部）

**決定:** 新形式（ZIP）の Word・PowerPoint の文書（`.docx`・`.docm`・`.pptx`・`.pptm`）は、DLL があれば C# の読み手（`scripts/native/OfficeReader.cs` の `OfficeReader.Read`）で読む。図形（テキストボックス・SmartArt・グラフ）・コメント・ヘッダー/フッター・脚注・ノート・スライドマスターも含めて、PowerShell の読み手（`readDocxUnits`・`readPptxUnits`。[Word](../indexing/word.md)・[PowerPoint](../indexing/powerpoint.md)）と同じユニット（場所の名前 → 行の並び）を返し、その先（TSV を書く `writeUnits`）は同じ。

**意図:** 抽出は取り込みのワーカーの 1 件の時間の大半で、PowerShell の読み手では 1 件 0.8〜1.3 秒かかっていた。C# にすると、ワーカーの 1 件あたりの時間は約 1.3 秒から約 0.1 秒（−93%）になり、DLL なしは前の版と同じ（+1.0%）だった（perf.yml の .docx の標本を同じ実行機で 6 組交互に取り込んだ中央値。AMD EPYC 7763・Defender あり。[取り込みの並列化 の「今の数字と実測」](../indexing/parallel.md#今の数字と実測)）。読み方の規則は変えないので、本文インデックスの中身は変わらず、取り込み直しも要らない。

**具体的な形:**

- 切り替えの口は 1 つ: `extract_office.ps1` の `readDocumentUnits` が `getNativeCore` を見て、使えれば `native.ps1` の `readNativeOfficeUnits` を呼ぶ。C# が読まなかったとき・DLL が使えないときは、今の PowerShell の読み手で読む。
- 規則の正本は PowerShell の読み手で、C# はその写し（例外は `.xlsx` のセルだけ。[形式と定数の正本](#形式と定数の正本)）。文字列の比べは PowerShell と同じにする: `-eq`・`-in` は InvariantCulture で大文字と小文字を区別しない比べ（ソフトハイフンのように比べで無視される文字も同じに扱う）、hashtable（`@{}`）のキーは CurrentCultureIgnoreCase、`-match` は正規表現の IgnoreCase、HashSet は序数。`-like`（リレーションシップの種類の末尾）は ASCII のときだけ C# で比べる。
- C# が読まずに返し（`Done` が偽）、PowerShell の読み手で読み直すとき: 埋め込み（`office_embedded.ps1` が読む）がある・大きさの上限か XML の入れ子の上限を超えた・壊れた入力（ZIP・XML。例外の文言とログは PowerShell の読み手が作る）・PowerShell の hashtable や `Sort-Object` の並びで結果が決まる形（1 つのスライドに同じ種類のリレーションシップが 2 つ以上ある・本文から参照の無いコメントの番号が重なる・ヘッダー/フッターの部品の名前の比べが同じになる）・ASCII でないリレーションシップの種類。理由の種類ごとの件数は、取り込みの終わりのログ（段階ごとの時間の後）と perf の結果に出す。どれも PowerShell の読み手が、今と同じユニットか例外にする。
- 読む量の上限は PowerShell の読み手と同じ値（部品 100 MB・1 ファイルの合計 300 MB。`office_reader.ps1` の値を頼みで渡す）を、同じ順で数える。申告の大きさを偽った部品も、申告より 1 バイト多く読んだ所で止める（申告の大きさぶんを先に確保せず、32 KB ずつ読む）。本文などの大きな部品は `XmlReader` で流して読み（再帰しない）、DTD は禁じ、外の資源は読まない（`tests/meta/safety.Tests.ps1` が、DTD を処理する・外の資源を読む書き方を禁じ、`XmlDocument` を作るのは DTD を禁じた読み手から読む 1 か所だけであることを確かめる）。要素の入れ子の上限（256 段。`office_reader.ps1` の `xmlMaxDepth` を頼みの `XmlMaxDepth` で渡す）を超えた部品があれば読まずに返し、要素の文字は `InnerText`・`OuterXml` を使わずに流して読む（[入れ子の深い XML](../indexing/office-apps.md#入れ子の深い-xml)）。正規表現は 5 秒で時間切れにする。
- 2 つの読み手が同じ結果を出すことは、`tests/tebunko/core/native_office.Tests.ps1` の表で守る（`tests/testdata` の Word・PowerPoint の文書すべてと、細かい形を並べた文書で、ユニットと TSV のバイト列を比べる。「DLL あり」の run だけ流れる）。

**課題:**

- 2 つの読み手に同じ規則がある。PowerShell の読み手を直したら、C# も同じ PR で直す（表のテストが落ちて気づく。`tools/run_commit_tests.ps1` は、どちらを変えても表を流す）。
- 1 件の時間の上限（中止の印）は、まだ無い（PowerShell の読み手と同じ）。

### Excel の図形・コメント・ヘッダー/フッターの読み手（T1 抽出の一部）

**決定:** 新形式（ZIP）の Excel のブック（`.xlsx`・`.xlsm`）の図形（テキストボックス・グループ・グラフ・SmartArt・グラフシート）・コメント（メモとスレッド形式）・ヘッダー/フッターは、DLL があれば C# の読み手（`scripts/native/XlsxObjects.cs`。口は Word・PowerPoint と同じ `OfficeReader.Read` で、種類 `xlsx`）で読む。PowerShell の読み手（`readXlsxObjectUnits`。[Excel の図形・コメントの読み取り](../indexing/excel.md#excel-の図形コメントの読み取りreadxlsxobjectunits)）と同じユニット（`<シート名>[図形]` など → 行の並び）を返し、その先（TSV を書く `writeUnits`）は同じ。セルの値は今までどおり Excel で読む。

**意図:** Excel の取り込みは、セルを Excel で読む前に、ブックごとにこの読み手を通る。PowerShell の読み手は、シートごと・図形ごとの関数の呼び出しと、ヘッダー/フッターの書式コードの 1 文字ずつの読みが重い。C# の読み手にしても読み方の規則は変えないので、本文インデックスの中身は変わらず、取り込み直しも要らない。

**具体的な形:**

- 切り替えの口は 1 つ: `extract_office.ps1` の `readWorkbookObjectUnits` が `getNativeCore` を見て、使えれば `native.ps1` の `readNativeOfficeUnits`（種類 `xlsx`）を呼ぶ。C# が読まなかったとき・DLL が使えないときは、今の PowerShell の読み手で読む。
- 規則の正本は PowerShell の読み手で、C# はその写し。文字列の比べは [Word・PowerPoint の読み手](#wordpowerpoint-の読み手t1-抽出の一部) と同じ（`[ordered]` のキー（コメントのセル番地）も CurrentCultureIgnoreCase）。ヘッダー/フッターの書式コードの `"` の検索は、PowerShell と同じく CurrentCulture の `IndexOf`。
- C# が読まずに返し（`Done` が偽）、PowerShell の読み手で読み直すとき: PowerShell の読み手が読めなかった部品を記録する・例外にする入力（壊れた ZIP・XML、DTD、部品・合計・流れ読み・入れ子の上限を超えた、グラフ・SmartArt・ヘッダー/フッターの一部が読めない。記録（`    一部を読み取れませんでした: <部品名>` など）と例外の文言は PowerShell の読み手が作る）・PowerShell の hashtable や `Sort-Object` の並びで結果が決まる形（1 つのシートに同じ種類（図形・コメント・スレッド形式のコメント）のリレーションシップが 2 つ以上ある・コメントのセル番地の位置が重なる）・ASCII でないリレーションシップの種類・数の書き方が PowerShell の `[int]` の変換に左右される形（図形の位置が ASCII の数字だけで書かれていない・セル番地の列が 7 文字以上か行が 10 桁以上）。どれも PowerShell の読み手が、今と同じユニット・記録か例外にする。
- 読む量の上限は PowerShell の読み手と同じ値（部品 100 MB・1 ファイルの合計 300 MB・入れ子 256 段に加え、シートの流れ読みの合計 1000 MB。`office_reader.ps1` の値を頼みで渡す。流れ読みの上限は頼みの `SheetStreamMaxBytes`）を、同じ部品の組で数える。シートの部品は文字列にせず `XmlReader` で流して読み、`sheetData` は飛ばす。申告の大きさが流れ読みの残りを超える部品は開かず、申告を偽った部品は読んだ量が残りを超えた所で止める。
- 口の版（`NativeInfo.Contract`・`$script:nativeContract`）は 6 に上げた（頼みに種類 `xlsx` と `SheetStreamMaxBytes` を足し、`xlsx` のときに上限が 1 以上でなければ引数の誤りにするため。`XmlMaxDepth` を足したときと同じ扱い）。上限を 0 のままにすると、シートのある全部のブックを読まずに返し、DLL を使っていないことに気付けない。PowerShell の `readNativeOfficeUnits` も、`xlsx` で上限を渡さなければ止める。
- 2 つの読み手が同じ結果を出すことは、`tests/tebunko/core/native_xlsx_objects.Tests.ps1` の表で守る（`tests/testdata` の Excel の新形式のブックすべてと、細かい形を並べたブックで、ユニット・読めなかった部品と TSV のバイト列を比べる。読まずに返す形は、切り替えを通した結果（ユニット・記録・例外）が PowerShell の読み手と同じこと。巨大な入力（図形 3,000 個・数 MB の `sheetData`・長い書式コード・20 万段の入れ子）・壊れた ZIP でも落ちないこと。「DLL あり」の run だけ流れる）。

**速さ:** perf.yml の入力 `xlsx`（Office を使わずに組み立てたブック。20 万行のシート 1 枚を 5 回読んだ中央値と、同じ部品を指す `<sheet>` 200 個のブックを 1 回）。

| 読み手（run・CPU） | 普通のブック | `<sheet>` 200 個 |
|---|---:|---:|
| 前の版（8a0a9f4。run 47853183028・EPYC 7763） | 264 ms | 704 ms |
| DLL なし（run 47853165925・EPYC 7763） | 259 ms | 708 ms |
| DLL あり（run 47853146169・47855599375。どちらも EPYC 9V74 で、判定の正の 7763 ではない参考の値） | 142・145 ms | 39・37 ms |

- DLL なしは前の版と同じ（比 0.98・1.01）。DLL ありは、シートを流して読む時間が残る普通のブックで約半分、シートごとの手間が効く `<sheet>` の多いブックで約 1/18。

**課題:**

- 2 つの読み手に同じ規則がある。PowerShell の読み手を直したら、C# も同じ PR で直す（`tools/run_commit_tests.ps1` は、どちらを変えても表を流す）。
- C# で読んだか・読み直しの理由の件数は、まだ取り込みの終わりのログに出さない（Word・PowerPoint の件数だけ）。
- 1 件の時間の上限（中止の印）は、まだ無い（PowerShell の読み手と同じ）。

### .xlsx の書式の再現（T1 抽出の一部）

**決定:** .xlsx のセルの生の値と書式から、取り込みの Excel の道と同じ字を作る計算を、C# の部品（`scripts/native/XlsxFormat.cs` の `XlsxFormatter.Format`）に置く。取り込みの Excel の道は、Excel のテキスト保存（`SaveAs` の `xlUnicodeText`）に `Local:=True` を付けた「画面の表示」の字で書く（日本語の Excel では、組み込みの 14 番は `yyyy/m/d`、5〜8 番は `"¥"#,##0;"¥"\-#,##0` など。[Excel の「索引の字は画面の表示に合わせる」](../indexing/excel.md#索引の字は画面の表示に合わせる)）。C# はこの字を作る。製品は、下の [.xlsx のブックの読み手](#xlsx-のブックの読み手t1-抽出の一部) の中から使う。

**意図:** .xlsx を Excel なしで読むための土台。書式の規則はいちばん細かく、Excel の答えと突き合わせる表が大きいので、ブックの読み手（ZIP・シート・テキスト保存の囲みの規則）と分けて入れ、表のテストで先に固める。

**具体的な形:**

| 項目 | 中身 |
|---|---|
| 頼み・答え | `XlsxFormatRequest`（口の版・1904 年起点か・システムの長い日付と時刻の形・セルごとの生の値・文字のセルか・`numFmtId`・`formatCode`）→ `XlsxFormatResult`（セルごとの字と、読めない理由）。セルは並びでまとめて渡す（1 セルごとに呼ばない） |
| 規則の正本 | C# だけ（[形式と定数の正本](#形式と定数の正本) の例外）。DLL が無いときの代わりは Excel（COM）。規則は Excel の答えから決めた（ほかの道具のコードは写していない） |
| 字の規則 | 組み込みの書式は日本語の Excel の定義（`BuiltinCode`。日本語の Excel が組み込みの書式を `numFmts` に書くときの書式コードと同じ）で読み、ユーザー定義の書式は書いてあるまま読む・組み込みの番号（164 未満）に `formatCode` も書いてあれば、書いてある方を使う（Excel と同じ。試験ブック `builtin_override`）・`[$-411]` の区切りの月名と曜日は日本語の名前（`mmm` は `1`、`mmmm` と 6 文字以上は `1月`、`mmmmm` は月名の 1 文字目（`12月` の `1`）、`ddd` は `水`、`dddd` は `水曜日`。試験ブック `locale_names`）・`[$-409]` の区切りの `aaa`・`aaaa` は英語の曜日（`Wed`・`Wednesday`）、午前午後はどれも `AM`・`PM`（`A/P`・`am/pm` も）・和暦の年 `r` は 2 桁の年（`07`）、`rr` 以上は元号と 2 桁の年（`令和07`）。`[$-409]` の区切りでは `r`・`e` は西暦の 4 桁で、元号 `g` は出さない（`[$-409]ggge` は `2019`）。日付の区切りの言語は 1 つ目の区切りの指定で決まり、後ろの区切りの指定は使わない（1904 年起点の `[$-409]aaa;aaa` の負の値は `Fri`、`aaa;[$-409]aaa` は `土`）・`"` で囲んだ `\` 1 文字（`"\"`）は `¥` で出す（`"¥"` もそのまま `¥`）・有効数字 15 桁の丸め・標準（General）の 11 文字の規則・分数（連分数の近似）・条件付きの書式（`[<0]` など。条件は丸める前の値で比べ（`1.0000000000000002` は `[=1]` に合わない）、境目は有効数字 16 桁目から切り捨てる（`[>123456789012345678]` は `123456789012345000`）。負号は、負の値だけに合う区切り（`[<0]`・`[<=-1]`）では付けず、0 以上にも合う区切り（`[<=0]`・`[<1]`・`[>-1]`）では付ける。条件の無い区切りは、2 つ目なら 1 つ目の条件が `=` でなく境目が 0 以下のとき付けず（`[>0]0;-0` の `-1` は `-1`、`[<-5]0;0` の `-1` は `1`）、ほかは付け（`[>5]`・`[=1]`）、3 つ目なら付ける。負号を付ける区切りで絶対値が丸めて 0 と同じ字になる負の値は、絶対値で区切りを選び直して負号を付けない（`[<=0]"▲"0;0` の `-0.4` は `0`））・数字の部品の無い区切り（`"文字"`）の負の値は、負号を付ける（`-文字`）・小数点の後ろの `,` も千で割る（`0.,` の `1234567` は `1235.`。指数の形では `,` で割らない: `0,E+0` は `1E+6`）・整数の桁の無い書式も整数の部分を出す（`.00` の `1234.567` は `1234.57`、`0.5` は `.50`。`.00E+00` は仮数を 1 未満にして `.12E+04`）・日付と時刻（1900 年 2 月 29 日・1904 年起点・和暦・曜日・月名・午前午後・経過時間）・漢数字（`[DBNum1]`〜`[DBNum3]`）・文字の書式（文字の区切りは、区切りが 4 つ以上なら 4 つ目、3 つまでなら `@` のある最後の区切り。日本語の日付と時刻の既定の書式 `yyyy/m/d;@`・`[$-409]h:mm AM/PM;@` の文字と真偽は `abc`・`TRUE` のまま、`0;"<"@">"` は `<abc>`）・`[$-411]` の区切りの午前午後は `午前`・`午後`（`AM/PM`・`am/pm`・`A/P` のどれも。`[DBNum3]` の日付でも同じで、`[DBNum3][$-411]h:mm AM/PM` は `６:００ 午後`）・`@` のある区切りは、2 つ目・3 つ目にあっても数には使わない（`yyyy/m/d;@` の負の値は 1 つ目の区切りで `#`、`0;@` の負の値は `-1`）・文字の書式（`@` だけの区切り 1 つ）の数は標準の字で、負号は 11 文字の幅の外（`-84322.36781`）・指数は `E` と `e` を書いたまま出し、整数の桁が 2 つ以上なら指数をその桁の数の倍数にし（`00.00E+000` で `03.14E+000`）、仮数の丸めで桁があふれたら指数を上げる（`999.5` を `0.00E+00` で `1.00E+03`）・経過時間だけの区切り（`[h]`・`[s]` など）の負の値は、丸めて 0 でも負号を付ける（`-0`）。秒の小数のある区切り（`[ss].00`）は、1900 年起点なら `#`。1904 年起点の負の区切り（2 つ目）の日付と時刻は、区切りに書いた `-` だけ（`[h]:mm;[Red]-[h]:mm` で `-12:00`）・分数の整数の部分は、数の書式の整数の部分と同じに埋めて桁区切りも付ける（`00 ?/?` で `05 1/2`、`0,000 ?/?` で `0,005 1/2`、`?? ?/?` で ` 5 1/2`。値が 0 で分数を出さないときは `0` を 1 桁、`# ?/?` で `0`）。`?` の桁が無い分数は、出さない部分を空白で埋めず（`# #/#` の 0 は `0`）、整数が何も出さず分子に `?` が無ければ区切りも出さない（`# #/#` の 0.5 は `1/2`）・日付にできない値（1900 年起点の負の値と、秒（秒の小数があればその桁）に丸めた日が 9999 年 12 月 31 日を超える値。1904 年起点では 2957003 日を超える値。`yyyy/m/d h:mm` の `2958465.999995` も。経過時間だけの区切りは、秒の小数のある区切りだけ）と、255 文字を超える字（数の字と、文字の区切りを通した字。負号も数える。文字の区切りが `@` だけなら超えてもそのまま、色の付いた `[Red]@` は `#`）は `#` を 255 個（百分率で double を超えた値も）。漢数字の標準は、とても小さい値も桁を並べ（`1E-100` は `〇.〇…一`）、負号は 255 文字に数えない。非正規化数（`2.2250738585072014E-308` より 0 に近い値）は 0。double の最大（`1.7976931348623157E+308`）は有効数字 15 桁に丸めずに出す（`1.7977E+308`） |
| 読めないもの | 確かめていない部品（知らない `[]` の部品・表に無い組み込みの番号・`[DBNum1]`・`[DBNum2]` の日付・分子の大きい仮分数（分母を決めた分数は分子が 2 万を超えるもの、決めない分数は 10 万以上）・分子か分母の桁に `0` のある分数（`# 0/00`。Excel は分母を前に 0 で埋める）・分母を決めた分数で、分子が半分の近くだがちょうど半分ではない値（`2.675` を `# ??/100`。Excel の丸めの向きが値によって違う）・1E+28 を超える値の分数・暦の指定（`B1`・`B2`）と仏暦の年（`b`。テキスト保存は西暦、画面の表示はその暦）・条件と `@` のある区切りが混ざる書式の数と文字（`[<0]0;@`。数は区切りの選び方が変わり、文字は確かめていない）・`@` が最後でない区切りにある書式の文字（`"x"@;0`・`0;"<"@">";0`。Excel はこの形の書式のブックを開かない）・文字の区切りに数の部品（`0`・`#`・`?`・`.`・`%`・`/`）のある書式の文字（`0;0@`・`0;@%`。`textpart`。Excel はこの形の書式のブックも開かない。`,` と、`"` で囲むか `\` を付けた数字は文字のまま読む）・`[DBNum3]` の日本語の月名（`[DBNum3][$-411]mmm` の月は全角の数字にならない）・1 京（1E+16）以上の漢数字の標準と、桁を並べると 255 文字を超える漢数字の標準（Excel は `1E-254` の形で出す）・条件付きの書式で、条件の無い区切りが 2 つ以上か、条件の区切りより前にあるもの（`[=-1]"x";"neg"0;"other"0`。Excel は 2 つ目を負の値、3 つ目をそのほかに使い分けたり、2 つ目だけを使ったりする）・`[DBNum3]` と 411 でない言語の日付（`[DBNum3][$-409]mmm d ddd` は全角の数字にならない）・漢数字（`[DBNum1]`〜`[DBNum3]`）の数の区切りで、言語の指定が 411・ja-JP・指定なしでないもの（`[DBNum2][$-804]` は中国語の漢数字、`[DBNum1][$-409]0`・`[DBNum1][$-1010411]0` は算用数字のまま）・数の区切りの数字の形の指定（LCID の上の 1 バイトが 2 以上。`[$-2000000]0` はアラビア・インドの数字。上の 1 バイトが 1 の `[$-1010409]0` や、`[$-ja-JP]0` は読む）と、数の区切りのシステムの日付・時刻（`[$-x-sysdate]0` は数を長い日付で出す）・大きすぎる経過時間（1E+28 秒以上）・日付の書式の `[$-xxx]` の言語が日本語（411）・英語（米国）（409）・指定なし以外・頼みにシステムの長い日付と時刻の形が無いなど）に当たったセルは、字を作らずに読めないにする（ほかのセルは続けて読む）。読めない理由（`Reasons`）は 2 種類: 確かめていない部品は `unsupported-format: <部品の名前>`（例 `unsupported-format: locale:407`。部品の名前は `builtin:<番号>`・`bracket`・`locale:<LCID>`・`system:<F800 か F400>`・`calendar`・`fraction`・`fractionlarge`・`fractionzero`・`fractionhalf`・`dbnum`・`dbnumdate`・`dbnummix`・`dbnumlarge`・`elapsedlarge`・`condnone`・`condat`・`condrest`・`dbnumexp`・`dbnumlocale`・`atsection`・`textpart`・`exp`・`era`・`grouplit` と、日付の書式の中の数の部品 `datedigit`・`dategeneral`・`dateat`・`dateexp`・`generalmix`・`datemix`）、計算の中の例外（数でない値など）は `<例外の型名>: <文言>`（例 `FormatException: …`）。どちらでも、呼ぶ側はそのブックを Excel に回す |
| 地域の設定 | OS の地域の設定は読まない。現在のカルチャにも依らない（大文字と小文字を区別しない比べは `CultureInvariant`）。システムの長い日付（`[$-F800]`）と時刻（`[$-F400]`）は、Excel の書式コードの形で頼みに入れて渡す（ブックの読み手は、PC の地域の設定の .NET の形を受け取り、C# が Excel の書式コードに直してから使う。下の [.xlsx のブックの読み手](#xlsx-のブックの読み手t1-抽出の一部)） |
| 状態 | 解析した書式コードは、呼び出しごとに作る覚えにだけ持つ（静的な変数に書かない） |
| 口の版 | 頼みは字の型を選ぶ項目を持たない（いつも画面の表示の字）。字の型を頼みで選ぶ前の形の DLL とは、口の版（11）で組み合わさらない |
| 同じ結果の確かめ | `tests/tebunko/core/native_xlsx_format.Tests.ps1`（DLL のある run だけ）。試験ブックの ZIP（`tests/testdata/xlsx_answers/books/` の `matrix_number`・`matrix_number_1904`・`matrix_text`・`precision`）からセルの生の値と書式を読み、Excel の答え（`local/`）の同じ位置の字と比べる。書式の総当たり（組み込み 55・ユーザー定義 147）× 数値 24（1900 年起点と 1904 年起点）・文字 5、丸めの境目 375 値 × 書式 9 で、字の不一致は 0。読めないを返してよいのは、テストの表に挙げた範囲の外の書式と値だけで、その数も表で決める（読む範囲が黙って広がらない）。地域の設定（en-US・tr-TR・de-DE）を変えても同じ字。PR の CI は「DLL あり」の 2 回目で、この表を流す |

**課題:**

- 試験ブックに無い書式は確かめていない。現場のブックでの突き合わせ（影の運転）で見つけ、試験ブックと答えを足してから範囲を広げる（[Excel の「字の食い違い」](../indexing/excel.md#字の食い違い)）。
- 答えは日本語の Excel 16 の結果（ほかの言語の Excel の答えは無い）。字の規則は日本語のものだけを持つので、ブックの読み手は地域の設定が日本語でない PC では読まずに Excel に回す（下の `locale: <名前>`）。

### .xlsx のブックの読み手（T1 抽出の一部）

**決定:** .xlsx・.xlsm のブック（作業フォルダのコピー）を C# の部品（`scripts/native/XlsxReader.cs` の `XlsxReader.Read`。PowerShell からは `native.ps1` の `readNativeXlsx`）で読み、取り込みの Excel の道（`Local:=True` を付けた Excel のテキスト保存 → `formatTsv`）と同じ字の、シートごとの TSV の中身を返す。セルの字は上の [.xlsx の書式の再現](#xlsx-の書式の再現t1-抽出の一部) で作る。Excel の道と同じ字になると確かめていないブックは読まずに返し（`Done` が偽と理由）、呼ぶ側がそのブックを Excel に回す。取り込みは `extract_office.ps1` の `readWorkbookWithNative` から呼ぶ（Excel に回すかの決め方と回し方は [Excel の取り込みの入口](../indexing/excel.md#excel-の取り込みの入口ingestworkbook)）。

**意図:** .xlsx を Excel なしで取り込むための読み手。Excel に回す見分けを「安全な側」に倒し、起きうる失敗を「回しすぎて速くならない」だけにする。見分けは、回す理由ごとの試験ブックで 1 つずつ確かめる。

**具体的な形:**

| 項目 | 中身 |
|---|---|
| 頼み・答え | `XlsxReadRequest`（口の版・読むファイル・部品と合計の大きさの上限・1 冊の読んだ字の量の上限 `TextMaxChars`・XML の入れ子の上限・システムの長い日付と時刻の形・PC の地域の設定の名前 `CultureName`）→ `XlsxReadResult`（読んだか・理由・中身のあるシートの名前と TSV の中身・図形などの読み手が要るか・字にしたセルの数・揮発性の関数のセルの数・Excel 以外の道具が作ったブックか・表示形式を変える条件付き書式があるか）。ファイルは書かない（TSV を書くのは PowerShell） |
| テキスト保存の規則 | 表示しているワークシートだけを出す（非表示のシート・グラフシートは出さない）。非表示の行と列・フィルタで隠れた行・結合で隠れたセルの値も出す。ゼロを表示しないシートの 0 は空（非正規化数も 0。区切りが 3 つ以上の書式は、その書式で出す: `0.00;-0.00;"ゼロ"` は `ゼロ`、条件付きの `[=0]"z";[>0]0;-0` は `z`。ただし条件の無い書式で 3 つ目の区切りに `@` があれば空）。`,`・`"`・タブ・改行を含むセルは `"` で囲む。セル内の改行は U+2028。行末の空のセルと末尾の空行は落とす。`_xHHHH_` は文字に戻す。`xml:space="preserve"` の無い `<t>` は前後の空白を落とす。ふりがなは出さない。真偽のセルは、文字のセルと同じく文字の区切りの書式で出す（`"["@"]"` で `[TRUE]`・`;;;` で空・会計の書式で前後に空白。文字の区切りが無ければ `TRUE`・`FALSE`。値は `1`・`0` と XML の書き方の `true`・`false`） |
| Excel に回す理由（`Reason`） | `not-zip`（ZIP として開けない）・`strict`（Strict OOXML）・`malformed: <部品>`（ブックの部品が無い・形が違う。セルの行が 1〜1,048,576・列が 1〜16,384 の外、スタイルの番号が `cellXfs` の外、真偽のセルの値が `1`・`0`・`true`・`false` のどれでもない（`malformed: bool`）、セルより後ろで字の出し方（ゼロの表示・数式の表示）を変える `sheetView`（スキーマの順と違う。前に読んだセルに効かせられない）など）・`size: part`・`size: total`・`xml depth`（上限を超えた。Word・PowerPoint の読み手と同じ数え方）・`size: text`（1 冊の読んだ字（シートの TSV の中身の字の数の合計）が `TextMaxChars` を超えた。読みながら数え、行末のタブ・末尾の空白だけの行・上書きされる重複のセルなど、最後に落ちる字も入るので、TSV が上限に収まるのに早めに回ることがある）・`sheet-type: <種類>`（ワークシートでもグラフシートでもない表示中のシート）・`hidden-active-sheet`（作業中のシート（`bookViews` の `activeTab`。無ければ 1 枚目）が非表示。ほかの道具が作ったブックで、Excel のテキスト保存は非表示のシートも出す）・`show-formulas`（数式を表示するシート）・`no-cached-value`（数式の結果が保存されていないセル。保存値が空の `<v/>`・`<v></v>` も。文字の数式の空の保存値は、Excel が保存したブックでは空の文字の結果なので読み、Excel 以外の道具が作ったブックでは回す）・`rich-value`（値のメタデータのあるセル。データ型・セル内の画像）・`date-cell`（日付の型のセル）・`cell-type: <型>`（知らない型のセル）・`unsupported-format: <部品>`（書式の再現が確かめていない部品。`styles.xml` の `formatCode16` に元年（`x-gannen`）のある書式で、和暦の年（`e`・`r`）が 1 になる値は `unsupported-format: gannen`。Excel は `元年` と出し、`formatCode` には書かれない。年が 1 でない値は `formatCode` と同じ字なので読む）・`locale: <名前>`（PC の地域の設定が日本語 `ja-JP` でない。字の規則は日本語のものだけを持ち、Excel の `Local:=True` は地域の設定に従うので、Excel に回して 2 つの道の字をそろえる。`readNativeXlsx` の既定は今のカルチャの名前で、取り込みは判断層の `getXlsxNativeCultureName` の名前（日本語でも利用者が日付・時刻・数・通貨の形を変えた PC は `ja-JP:custom`）を渡す。比べは名前が `ja-JP` と同じか（大文字と小文字は区別しない）だけで、中立の `ja` や、並べ替えの違う名前（`ja-JP_` で始まるもの）も Excel に回す。システムの長い日付と時刻の形（`-dateFormat`）は既定の今のカルチャのまま渡す）・`<例外の型名>: <文言>`（壊れた XML・数でない値など）。非表示のシートは見ない（回す形があっても回さない） |
| 保存された値で読むもの | 揮発性の関数（`RAND`・`NOW`・`TODAY`・`OFFSET`・`INDIRECT` など）のセルと、Excel 以外の道具が作ったブック（`docProps/app.xml` の作ったアプリが Excel でない・`calcPr` が無い・`calcId` が無いか Excel 16 より古い・`fullCalcOnLoad`。Excel は開くと全部の数式を計算し直す）は、決まりどおり保存された値で読み、数と印だけを返す（Excel の道の字と違いうる例外。影の運転と性能の計測で別に数える）。この印のあるブックも `Done` が真で返るので、呼ぶ側（取り込みの `getXlsxNativeRoute`）は `Done` だけで決めず、必ず印（`VolatileCells`・`ForeignCalc`）を見て扱いを決める。表示形式を変える条件付き書式（`dxf` の `numFmt`）はテキスト保存に効かないので読み、印だけを返す |
| システムの長い日付・時刻 | `[$-F800]`・`[$-F400]` の字は PC の地域の設定で変わる。PowerShell（`readNativeXlsx`）は今のカルチャの `LongDatePattern`・`LongTimePattern`（.NET の形）をそのまま頼みに入れ、C# が Excel の書式コードに直す（`XlsxNumberFormat.SystemCode`）。直すのは、年（`yy`・`yyyy`）・月（`M`・`MM`）・日（`d`・`dd`）・24 時間の時（`H`・`HH`）・分（`m`・`mm`）・秒（`s`・`ss`）と、`'…'`・`"…"`・`\` で書いた文字・英字でない記号だけ。曜日・月名・午前午後・12 時間の時・年号などがあれば直さず、その書式のセルのあるブックは Excel に回す（`unsupported-format: system:F800` など）。Excel の `m` は前後の部品で月か分かが決まるので、直した形を同じ決め方で読み、元の形と違えば回す。C# は OS の地域の設定を読まない |
| 図形などの読み手が要るか | 表示しているシートに図形・コメント・スレッドのコメントのリレーションシップ、ヘッダー/フッターの文字があるか、表示しているグラフシートがあれば真（取り込みは、真のときだけ図形などの読み手 `readWorkbookObjectUnits` を呼ぶ。上の [Excel の図形・コメント・ヘッダー/フッターの読み手](#excel-の図形コメントヘッダーフッターの読み手t1-抽出の一部)） |
| 上限 | Word・PowerPoint の読み手と同じ（部品 100 MB・合計 300 MB・入れ子 256 段を頼みで受け取る。申告の大きさを偽った部品も、申告より 1 バイト多く読んだ所で止める。DTD を禁じ、外の資源を読まない。シートと共有文字列は、ZIP の部品から前から流して `XmlReader` で読む（部品を丸ごとの文字列にせず、要素の木も作らない）。シートのセルは読んだ順に TSV の行にし（`XlsxTsvWriter`。全部のセルを持たない）、行・列の順が乱れたシートだけ、同じ部品を読み直して全部のセルの字を持って並べ直す（`XlsxRows`）。持つのは 1 冊の読んだ字と共有文字列の表なので、取り込みは図形などの読み手より小さい上限（部品 32 MB・合計 96 MB・読んだ字 1,600 万字。`extract_office.ps1` の `getXlsxNativeReadLimits`）を渡し、超えたブックは `size` で Excel に回す。読んだ字の量の上限は、共有文字列を繰り返し指すと部品の大きさによらず字が膨らむため。`TextMaxChars` が 0 以下なら上限なし） |
| 口の版 | 頼みは `CultureName` と `TextMaxChars` を持ち、字の型を選ぶ項目を持たない。前の形の頼みの DLL とは、口の版（11）で組み合わさらない |
| 確かめ | `tests/tebunko/core/native_xlsx.Tests.ps1`（DLL のある run だけ。PR の CI は「DLL あり」の 2 回目）。どの試験ブックをどう確かめるか（読むか・どの理由で回すか・印・同じにできないと決めたセル）は、期待の表 `tests/testdata/xlsx_answers/manifest.tsv` から取る。合成の試験ブックの山（`corpus/`。書式・値・セルの持ち方・ブックの作り・保存の形・ZIP の書き方・ほかの道具の形を軸ごとに変えたもの）は tebunko-perfdata に置き、テストは `tools/fetch_xlsx_corpus.ps1` で取ってきたものを読む。置き場・取ってき方・軸と値の一覧は [.xlsx の試験ブックの山](../testing/xlsx-corpus.md) に置く。試験ブック（`tests/testdata/xlsx_answers/books/`）は、読んだシートが Excel の答え（`local/`）と 1 文字も違わないか、決めた理由で回る（書式の総当たりと丸めの境目のブックは、範囲の外の書式をわざと含むので回る。そのセルを外した写しでも読み、残りの全部のセルが答えと同じ）。Excel 以外の道具を模したブック（`calc_*`）は保存された値で読み、印が付く。影の運転で食い違った書式と値（午前・午後、文字の区切りのある日付の負の値、指数の丸め、文字の書式の負の数、真偽の文字の区切り、経過時間の負の値、分数の桁区切り、255 文字を超える字、1904 年起点の日付の上限、`[$-409]` の午前午後と曜日、和暦の年 `r`、小数点の後ろの `,`、`"` で囲んだ `\`、条件付きの書式の負号と比べ方、分数の `#` の桁、漢数字の標準の小さい値、非正規化数、double の最大）は、試験ブック `format_cases`・`format_cases_1904` で確かめる（`#` だけのセルのシートも消えずに出る。ゼロを表示しないシートと、真偽の `true`・`false` のシートも持つ）。非表示の 1 枚目と作業中の 2 枚目のあるブック・元年でない `formatCode16` の書式は読む（試験ブック `book_views`）。元年の書式でも、和暦の年が 1 でない値は読む（試験ブック `gannen_years`）。回す理由ごとの試験ブック（`tests/testdata/xlsx_answers/reroute/`）は、決めた理由が返る。ほかに、ZIP でないもの・上限・偽りの大きさ・入れ子の深さ・システムの長い日付と時刻の形・地域の設定が日本語でないときに回ること・同時に複数のスレッドから読んでも同じ結果。`Office` タグでは、`tests/testdata/office/Excel` のブックを製品の Excel の道と比べる（Excel の入った機械で流す） |

**課題:**

- 試験ブックに無いブックの作り・書式は確かめていない。現場のブックでの突き合わせ（影の運転）で、読めた割合・回った割合（理由ごと）・不一致を数え、その結果で Excel に回す条件（C# の読み手の見分けと、取り込みの回す印 `$xlsxExcelMarks`）を直す。
- システムの長い日付・時刻の形で Excel の答えと突き合わせたのは、日本語の地域の設定の形（`yyyy'年'M'月'd'日'`・`H:mm:ss`）だけ。
- マクロのシート・ダイアログのシートが Excel のテキスト保存に出るかは確かめていない（メンテナの決定で、Excel に回す）。動的配列・配列数式・共有の数式は、保存された値を読む（メンテナの決定。試験ブックでは確かめていない）。どちらも影の運転の数で見直す。

### 出力（T6）

**決定:** 検索結果の出力（CSV・TSV・.xlsx）の、ヒット 1 件ごとの行の組み立てと書き込みを C# にする（`scripts/native/ExportWriter.cs`）。照合（T5）から来たヒット（`Hit`）を、変換せずにそのまま書く。DLL が無い・使えないときは、今までの PowerShell の書き方（`search_export.ps1`）が動き、書いたファイルは同じ。

**意図:** 全件の出力（上限を超えた分の照合し直しを含む）の、ヒット 1 件ごとの PowerShell のループ（行の組み立て・.xlsx の行の XML）を除く（[検索結果ファイル の「全件の出力の速さ」](../search/output.md#全件の出力の速さ)）。ファイルを開く・見出しを書く・閉じる・置き換える・中止と失敗の後始末は、今の PowerShell の流れ（`invokeSearchExport`）に残す。

**具体的な形:**

- 書き手（`ExportSink`）: PowerShell の `newSearchExportSink` が開いた書き手（CSV・TSV の本文の `StreamWriter`、.xlsx のシートの `StreamWriter`）と、件数（`Count`・`Columns`・`Seen`・`RowCount`・`TruncatedCells`・`DroppedRows`）を持つ。出力 1 回ごとに 1 つ作り（`newSearchExportNative`）、呼ぶ側が持つ。場所の表記を覚えておく入れ物も、この中に置く（静的な変数には置かない）。件数は、C# で書く前に PowerShell の state から渡し、書いた後に state へ戻す（読めない形のヒットを PowerShell の道で書いても、数え方が同じになるように）。
- 頼み（`ExportWriteRequest`）と答え（`ExportWriteResult`）: 口の版・形式・規則の定数（`ContentRules`。照合と同じ `newNativeContentRules` が作る）・場所を分ける正規表現（`objectPlacePattern`）・セル内改行の文字・ファイル名検索のヒットの種別（`fileNameHitKind`）・書いた件数を出す間隔・書き手・ヒット（`Hit[]`）・書き始める番号・絞り込み。答えは、次に書く番号と、そこまでに出すべき書いた件数（`WrittenMark`）。1 回の `ExportWriter.Write` は、見た件数が書いた件数を出す間隔（1,000 件）の倍数になる所まで書く。
- 中止と書いた件数: PowerShell が `Write` を呼ぶ合間に、要求の `Stop` を見て、書いた件数（`Written`）を出す。PowerShell の道は 1 件ごとに `Stop` を見るが、C# の道は 1,000 件ごと（数ミリ秒）に見る。書いた件数を出す所と値は、PowerShell の道と同じ（見た件数が 1,000 の倍数になった所の、その行を書く前の件数）。
- ヒットの受け取り: 照合（T5）のヒットは、画面の検索では PowerShell の一覧（`List[psobject]`）に包まれて届く。照合の作業は、同じヒットを包まずに C# の型の一覧（`List<Hit>`）にも入れて返し（`searchContentIndexFiles` の `NativeHits`。`searchContentIndex` の `onProgress` の 5 つ目）、出力はそれを配列にして渡す。出力のための照合し直し（`searchContentIndex` の `keepHits` が偽）では、作業はヒットを包まず、`Hits` も `NativeHits` と同じ一覧にする（`searchContentIndexFiles` の `wrapHits`。1 件ずつ `PSObject` に包む手間を省く。画面の検索の道は変えない）。包まれた一覧を `-as`（ヒットの配列の型）で `Hit[]` にすると、1 件ごとに包みを外すので 100 万件で約 2 秒かかるため。`NativeHits` が無いとき（表の分・PowerShell の道で作ったヒット）は `-as` で変える。C# の部品は PowerShell の型（`PSObject`）を知らない。`-as` は、同じ名前の項目だけを持つ `pscustomobject`・hashtable のヒットも `Hit` に変える（値は PowerShell の道で書くときと同じ）。変えられない要素（まとまり・ほかの項目を持つもの）があれば、その一覧を今の PowerShell の書き方で書く。表に出ている分のまとまり（`@{ Runs; Order }`）は、まとまりごとに `ExportRun` に写し、`ExportWriter.Expand` で 1 件ずつの `Hit` に広げてから書く（`expandHitRuns` と同じ順）。
- C# に写した規則: `toResultCsvLine`・`toResultCells`・`getResultCellsPlaceInfo`（`describePlace`・`splitObjectPlace` を含む）・ファイル名検索のヒットの判定（`testFileNameHit`。場所が空・行番号が 0 なら、場所と行番号を空、種別を `fileNameHitKind` にする）・`splitTsvCells`・CSV の囲み（`toCsvLine`）・.xlsx の行の XML（`writeXlsxRowXml`・`limitXlsxCellText`・`escapeXlsxText`）・行の上限で落とす数え方（`addXlsxRow`）・絞り込み（`testHitFilter`）。種類の判定は照合と同じ `ContentNames` を使う。
- 1 行の書き方: 場所の表記（ファイル名・場所・種別）は、前の行と同じ場所（相対フォルダ・元のファイル名・場所が同じ）なら、鍵をつながず辞書も引かずに前の行のものを使う（同じ場所の行は続いて来る）。CSV・TSV の行の頭（ファイル名・場所・種別を囲んで区切りでつないだもの）は場所ごとに 1 回だけ作る。行は文字列にまとめずに、セルごとに書き手へ直に書く（行のセルも切り出さずに書く）。書くバイト列は、行を文字列にしていた形と同じ。
- .xlsx のシートの書き手は、書き手の溜めを 64K 文字にした（PowerShell の道も同じ。書く中身は変わらない）。

**確かめ方:** `tests/tebunko/search/native_export.Tests.ps1` が、同じ本文インデックスと表の分で、PowerShell の道（`setNativeCoreEnabled $false`）と C# の道の出力（CSV・TSV はファイルのバイト列、.xlsx は ZIP の部品ごとのバイト列と、要求に返す `Outcome`・`Written`・`Scope`・`TruncatedCells`・`DroppedRows`）を比べる。溢れを含む全件（形式・上限・表の分の渡し方（1 件ずつ・まとまり・並べ替えた順）・絞り込み）と、表の分のいろいろな値（Excel の囲み・セル内改行・CR と LF・XML に入れられない文字・孤立したサロゲート・セルの文字数の上限・図形・コメント・埋め込み・Word のページ・PowerPoint のスライドとノート・PDF・テキスト・種類の分からないファイル・制御文字を含む名前）を、ヒットの形（C# のヒット・hashtable・`pscustomobject`・空の要素・混ざった一覧）ごとに流す。.xlsx の行の上限と、書いた件数を出す所・中止も比べる。

**速さ:** perf.yml の前と後の比べ（入力 `full_export`・`native` both。run 47392219422。scale 1・Defender あり・「多い（行の 5%）」1,008,765 件・温まった状態・同じジョブの中で前と後を交互に 2 組。値は組の値の中央値）。前は照合だけを C# の部品にした版（9466f8a）、後はこの版（39e1cf6）で、どちらも DLL あり。書いた件数はどれも前と同じ。

| 形式 | 前（行は PowerShell） | 後（行も C#） | 比 |
|---|---:|---:|---:|
| CSV | 211,872 ms | 8,290 ms | 0.039 |
| TSV | 221,290 ms | 8,385 ms | 0.038 |
| .xlsx | 1,225,685 ms | 10,720 ms | 0.009 |

- 実行機の CPU は AMD EPYC 9V74 で、目標（G2）の判定の正とする EPYC 7763 ではない（前と後の比べには使える）。
- EPYC 7763 での後だけの値（run 47434932929。cc24eb3。Defender あり・形式ごとに 3 回の中央値）: CSV 10,479 ms・TSV 10,465 ms・.xlsx 13,032 ms。G2（CSV・TSV を 10 秒以内）には約 0.5 秒届いていない。照合し直したヒットを `-as` で変えていた版（run 47420253819）は CSV 10,841 ms・TSV 10,855 ms・.xlsx 13,544 ms だった。試作（PoC #365）の 8.7 秒との差は、まだ切り分けていない。
- 1 行の書き方を軽くし（上の「1 行の書き方」）、出力のための照合し直しでヒットを包まないようにした版の、前と後の比べ（run 47517483557。EPYC 7763・`native` both・scale 1・Defender あり・同じジョブの中で前と後を交互に 4 組。値は組ごとの中央値の中央値。書いた件数は前と同じ 1,008,765 件）: CSV 10,504 ms → 9,588 ms（0.913）・TSV 10,573 ms → 9,526 ms（0.901）・.xlsx 13,137 ms → 12,122 ms（0.923）。G2（CSV・TSV を 10 秒以内）に届いた。

## 採らなかった案

| 案 | 採らない理由 |
|---|---|
| DLL の名前にソースのハッシュを入れる（例 `tebunko.core.<ハッシュ>.dll`） | 中身のハッシュをファイル名に入れる形は、Web の配信物（キャッシュを切り替えるため）やビルドのキャッシュではよく使うが、DLL ではあまり使わない。DLL で一般的なのは、版の情報をファイルの中に持つ形と、版ごとにフォルダを分ける形。名前に入れる目的だった「読み込む前に確かめる」は版の情報で足り、「動作中でもビルドできる」は「閉じてからビルドする」で足りる（インストーラーでも普通の形）。名前に入れると古い DLL が溜まり、片付けの仕組みが要る |
| C# を形式と定数の正本にする | DLL が無いときも PowerShell が同じ定数で動くよう、PowerShell を正本にすると決めた |
| 今の関数（`searchContentIndexFiles` など）の引数を、そのまま C# のメソッドの引数にする | 今の引数は、今の作り（正規表現 2 つ・`lines`/`filter`/`scan`）を写したもので、当たり方を足すと引数が増え、全部の呼び出しを直すことになる |

## これからの形（検討中）

ここから下は、メンテナが 2026-11-30〜12-03 に決めたが、まだコードに入っていない形である（検討中。まだコードに無い）。部品ごとに試作（PoC #362〜#374）で数字を確かめた。コードに入れる PR で本文へ移し、この見出しを外す。C# に置くもの・ビルドと版の印・読み込みと経路の切り替えは、土台として上の「今の形」に移した。部品のうち T1 抽出の .docx・.pptx は上の [Word・PowerPoint の読み手](#wordpowerpoint-の読み手t1-抽出の一部) に、T2（本文の組み立て）は上の [本文の組み立て（T2）](#本文の組み立てt2) に、照合（T5）とヒットの型は上の [照合（T5）](#照合t5) に、T3（索引の作成）は上の [索引の作成（T3）](#索引の作成t3) に、T6（出力）は上の [出力（T6）](#出力t6) に移した。ほかの部品を C# にするのは、これから。

### 前提

- C# は要所だけに使う。核は PowerShell のまま。
- DLL は Windows だけでビルドできること（Windows に入っている .NET Framework 4 の `csc.exe`。Visual Studio・.NET SDK・NuGet を使わない）。インストーラーを作るには、Inno Setup も要る。
- 配る DLL に署名は無い。公開のソースからビルドしたものだと、受け取った側で確かめられること。
- 起動のたびにはコンパイルしない。
- DLL が無い・使えないときは PowerShell の経路で動き、結果は同じ（速さは違ってよい）。DLL が無い環境の速さは G4（[性能の目標](performance.md#g4-dll-が無い環境)）で決める。
- C# の中身を作り直しても、インターフェースを変えずに済むこと。

### 層と部品

| 層 | 言語 | 持つもの |
|---|---|---|
| 画面層 | PowerShell・WPF | 画面・タイマー |
| 状態層 | PowerShell | 司令・並列・中止・時間切れ・ジャーナル・ファイルの入れ替え。計算の部品を呼ぶ |
| 判断層 | PowerShell | 形式と定数の正本・検索の語から「絞りの条件」を作る計算・文言 |
| 計算の部品 | C#（DLL）か PowerShell | 件数ぶん回るループの中身。7 つの部品に分ける（下） |
| ディスク | — | 本文インデックス・2-gram の索引（gram 索引）・置き場・取り込み一覧・ジャーナル |

画面層・状態層・判断層は、今の [ソースの分け方](source.md) の層と同じ。計算の部品は 7 つ。どれも「入力を受け取り、出力を返すだけ」で、互いを呼ばない。T3 と T4 は、同じ索引の「書く側」と「読む側」。

| 部品 | すること | 呼ぶ場所（状態層） | DLL が無いとき | 同じ結果の確かめ方 |
|---|---|---|---|---|
| T1 抽出（.docx・.pptx・図形など） | 元のファイル 1 つ → 場所ごとの行（TSV） | `ingestFile` の中 | 今の PowerShell の読み手 | TSV がバイト単位で同じ。.docx・.pptx と .xlsx の図形・コメント・ヘッダー/フッターは C# の読み手に切り替えた（上の [Word・PowerPoint の読み手](#wordpowerpoint-の読み手t1-抽出の一部)・[Excel の図形・コメント・ヘッダー/フッターの読み手](#excel-の図形コメントヘッダーフッターの読み手t1-抽出の一部)） |
| T1 抽出（.xlsx のセル） | 元のファイル 1 つ → TSV、または「Excel に回す」 | `ingestWorkbook`（`extractWorkbook` の手前。入った。[Excel の取り込みの入口](../indexing/excel.md#excel-の取り込みの入口ingestworkbook)） | Excel（COM）。形式と定数の正本の例外（下） | 試験ブックと Excel の答え（[Excel の「字の食い違い」](../indexing/excel.md#字の食い違い)。上の [.xlsx の書式の再現](#xlsx-の書式の再現t1-抽出の一部)・[.xlsx のブックの読み手](#xlsx-のブックの読み手t1-抽出の一部)） |
| T2 本文の組み立て | 場所ごとの行・前の本文 → 本文インデックスのファイルの中身 | `convertFolderToContentIndex` | 今の実装 | 本文インデックスがバイト単位で同じ（入った。上の [本文の組み立て（T2）](#本文の組み立てt2)） |
| T3 索引の作成 | 本文インデックスの並び → 索引の区画 | `updateGramIndexOf`（入った。上の [索引の作成（T3）](#索引の作成t3)。記録の表と場所の表も作る） | PowerShell が「文書まで」の区画を作る | 文書の一覧が同じ |
| T4 索引の問い合わせ | 絞りの条件 → 候補（ファイルと記録の範囲） | `getGramContentIndexFiles`（入った。上の [索引の問い合わせ（T4）](#索引の問い合わせt4)。候補の記録と道しるべを照合に渡す） | PowerShell が文書まで絞る | 最後は照合を通るので結果は同じ（`gram_query_native.Tests.ps1`） |
| T5 照合 | 本文・候補・照合の条件 → ヒットの並び | `searchContentIndexFiles` のファイル 1 つ分（入った。[照合（T5）](#照合t5)。候補の行だけを途中から読む道も入った） | 今の実装 | ヒットの並びが同じ（`native_match.Tests.ps1`） |
| T6 出力 | ヒットの並び → CSV・TSV・.xlsx の行 | `writeSearchExportShown`・`writeSearchExportHitList`（入った。[出力（T6）](#出力t6)） | 今の実装 | 出力したファイルの中身が同じ（CSV・TSV はバイト単位。.xlsx は ZIP を開いた後の中身。`native_export.Tests.ps1`） |
| T7 結果の表の見出し分け | ヒットの並び → ファイルごとの見出し（見出しの型 `FileGroup`） | `pumpSearch` の繰り返し（画面層。入った。上の [結果の表の見出し分け（T7）](#結果の表の見出し分けt7)） | 今の PowerShell の見出しの型と分け方 | 見出しの中身と並びが同じ（`native_result_groups.Tests.ps1`） |

部品の入出力のファイル:

| 部品 | 読むファイル | 書くファイル |
|---|---|---|
| T1 抽出 | 元のファイルのコピー | 作業のフォルダの TSV（今と同じ形） |
| T2 本文の組み立て | 置き場の TSV・前の本文インデックス | 無し（中身を返す。書くのは PowerShell。入った） |
| T3 索引の作成 | 本文インデックス | 渡された一時のパスの区画 |
| T4 索引の問い合わせ | 区画 | 無し |
| T5 照合 | 本文インデックス | 無し |
| T6 出力 | 無し | 渡された書き手（一時ファイル） |
| T7 結果の表の見出し分け | 無し | 無し |

```mermaid
flowchart LR
    subgraph 作成["インデックス作成"]
        SRC["元のファイル"] --> T1["T1 抽出"] --> STG["置き場"] --> T2["T2 本文の組み立て"] --> BODY["本文インデックス"]
        BODY --> T3["T3 索引の作成"] --> GIDX["2-gram の索引"]
    end
    subgraph 検索["検索・出力"]
        Q["語と条件"] --> PLAN["絞りの条件を作る<br>（判断層）"] --> T4["T4 索引の問い合わせ"]
        GIDX --> T4
        T4 --> T5["T5 照合"]
        BODY --> T5
        T5 --> HIT["ヒット"] --> T6["T6 出力"]
        HIT --> T7["T7 結果の表の見出し分け"] --> UI["画面の表"]
    end
```

- 矢印の間の受け渡し（何を渡すか）が「インターフェース」になる（[インターフェース](#インターフェース)）。
- 司令（状態層）が部品を順に呼ぶ。部品は司令を知らない。どのスレッドが呼ぶかは [プロセスとスレッド の「これからの形」](threads.md#これからの形検討中)。

### 形式と定数の正本

**決定:** 本文インデックスと索引の形の定数は、今の判断層を正本のままにする。C# は定数を自分で持たず、引数で受け取る。

**意図:** DLL が無いときも PowerShell は同じ定数で動く。C# に写しを持つと、片方だけ直す事故が起きる。

**例外（決定）:** .xlsx のセルの読み（書式の再現）。書式の規則は C# にしかない。DLL が無いときの代わりは Excel（COM）。2 つの経路の字は、テストで同じことを担保する（[Excel の「字の食い違い」](../indexing/excel.md#字の食い違い)）。

**課題:** 計算の規則（文字のそろえ方・場所の名前の組み立て・並べ方）は 2 つの実装に残る。下の表のテストで守る。

### インターフェース

#### 変わりにくい物で切る

**決定:** 部品の間で受け渡す物を、次の 6 つに決める。部品の中の作りは、これらに出てこない。

| 受け渡す物 | 中身 | なぜ変わりにくいか |
|---|---|---|
| 抽出の結果 | 場所の名前 → 行の並び | 「どのシートのどの行に何が書いてあるか」は、読み方が変わっても同じ |
| 記録 | 欄・文書・記録の番号・文字 | 「何を検索の単位にするか」だけを表す（[gram 索引 の「これからの形」](../index-data/gram-index.md#これからの形検討中)） |
| 絞りの条件 | 欄・文字のそろえ方の名前・2-gram の集まりと「いくつ当たれば候補か」の並び | 語の当たり方を、索引の言葉だけで表す（[gram 索引 の「絞りの条件」](../index-data/gram-index.md#絞りの条件)。PowerShell の側は入っている） |
| 候補 | 文書と、記録の番号の範囲 | 索引が何であっても「ここを見ればよい」は同じ形 |
| 照合の条件 | 照合のしかた・パターン・文字のそろえ方・上限 | 検索の約束そのもの（[検索を速くする仕組み の「これからの形」](../search/speed.md#これからの形検討中)） |
| ヒット | ファイル・場所・行番号・行 | 画面と出力が今読んでいる形 |

T7（結果の表の見出し分け）は、ヒットを受け取り、画面の見出しの型（`FileGroup`）を返す。見出しの型は画面の表と一緒に変わる物なので、上の 6 つには入れない。

**意図:**

- C# の中の作り（索引の区画のバイトの並び・符号のしかた・読み方）を変えても、PowerShell の側は変わらない。
- PowerShell の実装と C# の実装が、同じ受け渡しの物を扱う。表のテストは、この物を入力と出力にして書ける。
- ファイル名検索は、「絞りの条件」の欄を変えるだけで入る。部品の数とインターフェースの数は変わらない。

#### 要求のオブジェクトを 1 つ受け取り、結果のオブジェクトを 1 つ返す

**決定:** C# の公開メソッドは、部品ごとに少数にする。引数は「要求のオブジェクト」1 つ、戻り値は「結果のオブジェクト」1 つ。

```csharp
public static class Matcher {
    public static MatchResult Run(MatchRequest request);
}
public sealed class MatchRequest {
    public int Contract;            // インターフェースの版
    public string Text;             // 本文インデックスのファイル 1 つ分の中身（読むのは PowerShell）
    public MatchSpec Spec;          // 照合の条件
    public ContentRules Rules;      // 規則の定数（正本は PowerShell）
    public int Max;                 // 上限（と、前のファイルまでのヒットの数・件数）
    public int[] Gate;              // 件数の合図（[0] が止める印）
    // 候補（Candidates）は、行まで絞る索引を入れるときに足す
}
```

**意図:**

- 項目を足しても、メソッドの形が変わらない。知らない項目は既定の値で動く。PowerShell の側の呼び出しを全部直さずに済む。
- オブジェクトに「インターフェースの版」を持たせる。PowerShell と DLL で版が違えば、DLL を使わない（版の印と二重の確かめ）。

**受け渡しの型の決まり:**

- 使ってよい型: `string`・`int`・`long`・`bool`・それらの配列・`byte[]`・`uint[]`・C# で定義したクラス（公開フィールドだけの単純なクラス）。
- 例外は、結果の表の見出し分け（T7）の受け渡しの列（`ConcurrentQueue`）・見出しの一覧と、見出しに貯めるまとまり（`hashtable`）。画面・出力・コピーが読む今の形のまま足すため。
- 使わない型: `hashtable`・`pscustomobject`・スクリプトブロック・PowerShell の `class`・`Regex` のオブジェクト（パターンとオプションで渡し、C# の中で作る。照合のしかたを替えやすくするため）。
- 呼び出しの単位は「ファイル 1 つ分・作業 1 つ分」。1 行ごとに呼ばない。結果を PowerShell のループで作り直さない。
- 中止は `int[]` の印（照合の合図（`gate`）の `[0]`）。C# には `gate` だけを渡し、C# の側は、切りのよい所（合図を見る間隔ごと・一定の行ごと）で `Volatile.Read` で読む（無いと、ループの中で読み直さないことがある）。要求の `Stop`（Synchronized の hashtable）は、状態層がファイル 1 件ごとに見る（照合（T5）で入れた形）。
- 進み具合は C# から呼び返さず、PowerShell が呼び出し 1 回ごとに数える。エラーは例外。

**課題:**

- オブジェクトを作る分、PowerShell の側のコードが増える。
- ヒットの型が、C# のクラスと今の `pscustomobject` の 2 種類になる（[照合（T5）](#照合t5) の「ヒットの型」）。

### 2 つの実装が同じ結果を出すことの確かめ方

**決定:** 2 つの実装が同じことは、表のテストと 2 通りの CI で守る。

- 2 つの実装がある部品は、同じ入力の表を両方に流し、出力が同じことを確かめる。比べるのは中身（索引の一覧の塊を縮めるなら戻した後。縮めたバイト列は .NET の版で変わることがある）。
- CI は「DLL あり」と「DLL なし」の 2 通りで既定のテストを流す。カバレッジの数え方は [CI の「これからの形」](../testing/ci.md#これからの形検討中)。
- C# の単体テストの枠組みは足さない（NuGet が要るため）。Pester から DLL を呼ぶ。
- C# にする部品は、perf で数字を出してから入れる。数字が出ない部品は C# にしない。

**課題:** 表に無い入力での食い違いは見つからない。C# のコードはカバレッジに数えられない。CI の時間が約 2 倍になる。効き目が出なければ、2 つの実装の重さだけが残る（perf の数字で入れるかを決めるのは、このため）。

| 課題 | 起きると | 対策 |
|---|---|---|
| 2 つの実装の計算が食い違う | DLL の有無で結果が変わる | 表のテスト・2 通りの CI |
| 版を上げた後、ビルドし直さない | 遅い経路のまま使い続ける | DLL が置いてあるのに使えないので、ステータスバーに出る |
| DLL の読み込みが止められる（MOTW・IP アドレスの UNC・アプリケーション制御） | 遅い経路になる。警告が出る | DLL なしの経路に切り替える。理由（ブロックされている）を出す。文書に書く |
| C# が落ちる・固まる | 画面ごと落ちる | 上限と中止。別のプロセスには出さない（[プロセスとスレッド の「採らなかった案」](threads.md#採らなかった案-抽出を別のプロセスに出す)） |

### 未決

今は無い。
