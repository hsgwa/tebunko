# 速くする部品（DLL）の導入

社内で tebunko を配る管理者向けの手順です。利用者は何もする必要がありません。

tebunko は、件数ぶん回る計算を C# の部品（`tebunko.core.dll`。以下 DLL）で速くできます。DLL は公式の配布物に入っていません。配布物に入っている C# のソースを、管理者が Windows に入っている `csc.exe` で 1 回ビルドし、DLL を入れた形で社内に配ります（[安全性の要約](../safety/index.md)・[開示事項](../safety/disclosure.md#c-の部品dll)）。

!!! note "今の版では速くなりません"
    今の版では、まだどの計算も DLL に切り替えていません。DLL を置いても速くはなりませんが、手順と知らせ（下の「ステータスバーの知らせ」）は今の版から使えます。切り替えた版を出したときは、リリースノートで知らせます。

DLL が無い・使えないときは、PowerShell だけで動きます。検索の結果は同じで、遅くなるだけです。

## 用意するもの

| もの | 要るとき | 入手先 |
|---|---|---|
| Windows 10 / 11 の PC（Windows PowerShell 5.1・.NET Framework 4） | いつも | Windows に入っています。DLL のビルドには `csc.exe`（.NET Framework 4 の `Framework64\v4.0.30319\` など）を使います |
| 公式の zip（`tebunko-<バージョン>.zip`）と、改ざんの確認用の `tebunko.cat`・`SHA256SUMS.txt` | いつも | [Releases](https://github.com/hsgwa/tebunko/releases/latest) |
| 同じバージョンの「Source code (zip)」 | インストーラー版を作るとき | 同じリリースのページの下（GitHub が自動で付けるソースの zip） |
| Inno Setup 7 | インストーラー版を作るとき | [Inno Setup](https://jrsoftware.org/isinfo.php) |

Visual Studio・.NET SDK・git・管理者権限は要りません。

## 1. 公式の zip を確かめて展開する

確かめ方の詳しい説明は [配布物の完全性](../safety/scans.md#配布物の完全性カタログハッシュ一覧来歴の署名) にあります。

1. **zip そのものを確かめます。** zip の SHA256（`Get-FileHash .\tebunko-<バージョン>.zip -Algorithm SHA256`）が、リリースの説明に書いた値と同じかを見ます。GitHub CLI（`gh`）が使えるなら、来歴の署名も確かめます。

   ```powershell
   gh attestation verify .\tebunko-<バージョン>.zip -R hsgwa/tebunko --signer-workflow hsgwa/tebunko/.github/workflows/release.yml --source-ref refs/tags/<バージョン>
   ```

2. **ブロックを解除して展開します。** zip のプロパティで［ブロックの解除］（Windows 11 では［許可する］）にチェックを入れてから、書き込めるフォルダに展開します（例 `C:\tebunko-build\tebunko`）。解除せずに展開すると、中のファイルすべてにダウンロードしたことを示す印（Mark-of-the-Web）が付き、`build.ps1` を `RemoteSigned` で動かせません。
3. **展開したフォルダをカタログで確かめます。** 展開したフォルダで次を実行し、`Status` が `Valid` になることを確かめます。

   ```powershell
   Test-FileCatalog -Path .\scripts, .\tebunko.bat -CatalogFilePath <ダウンロードした tebunko.cat> -Detailed
   ```

   **DLL をビルドした後は、この確かめが通らなくなります**（カタログに無い DLL が加わるため）。必ずビルドの前に行ってください。

## 2. DLL をビルドする

tebunko をすべて閉じてから、展開したフォルダで次を実行します。

```powershell
powershell -NoProfile -ExecutionPolicy RemoteSigned -File .\scripts\native\build.ps1
```

`scripts\native\tebunko.core.dll` ができ、次を出して終わります。`DLL の SHA-256` は、社内に配った DLL がこのとき作ったものと同じかを後で確かめるのに使えるので、控えておきます（下の「配った DLL を確かめる」）。

```
作りました: C:\tebunko-build\tebunko\scripts\native\tebunko.core.dll
版の印（ソースの SHA-256）: <64 文字>
DLL の SHA-256: <64 文字>
```

同じソースからビルドしても、DLL のバイト列は毎回少し違います（この `csc.exe` には、同じバイト列を作る指定が無いため）。DLL には、ソースのハッシュを版の印として書き込みます。tebunko は読み込む前にこの印を読み、今のソースと同じときだけ使います。印は「古い DLL と組み合わさらない」ための印で、改ざんの確かめではありません。

ビルドしたら、起動して確かめます。起動すると、そのフォルダに設定ファイル（`setting.config`）などが作られるので、確かめはフォルダの写しで行います（写しを別のフォルダに作り、その `tebunko.bat` で起動する）。ステータスバーの右に知らせが出なければ、DLL を読み込めています（制限言語モードの PC では、DLL を使わず、知らせも出ません）。

## 3. zip 版として配る

DLL を置いたフォルダ（`tebunko.bat`・`scripts\`・`README.md`・`LICENSE`・`VERSION.txt`）を、そのまま社内に配ります。zip にまとめて配るか、共有フォルダに置きます。

配る前に、フォルダに `setting.config`・`startup_error.txt`・`startup_error_previous.txt`・`startup_error_moving.txt` が無いことを確かめます。このフォルダで tebunko を起動するとできるファイルで、管理者の設定や記録が利用者に渡ってしまいます。

- **zip にまとめて配るとき**: 受け取った利用者が展開する前に［ブロックの解除］をするよう、公式の zip と同じ案内をしてください（[zip による配置](index.md#zip-による配置)）。社内のファイルサーバーから写した zip にも、印が付くことがあります。
- **共有フォルダに置くとき**: 下の「共有フォルダに置くとき」を確かめてください。

## 4. インストーラー版を作る

DLL を入れたインストーラーは、DLL をビルドしたフォルダから作ります。公式のインストーラーには DLL が入っていません。

1. Inno Setup 7 を入れます。
2. 同じバージョンの「Source code (zip)」を、［ブロックの解除］をしてから、上のフォルダとは別のフォルダに展開します（例 `C:\tebunko-build\src`）。展開すると、中に `tebunko-<バージョン>` のようなフォルダが 1 段できます。そのフォルダ（`tools\`・`installer\`・`scripts\` があるフォルダ）が、ソースのフォルダです。
   - ソースの zip には、カタログも来歴の署名もありません（確かめの対象の外です）。`new_installer.ps1` は、ソースの `scripts\` が、確かめた配布物の `scripts\` と同じ中身か（CRLF と LF の違いは見ない）を比べ、違えば止まります。
3. ソースのフォルダで、次を実行します。`-PackageDir` には、手順 2 で DLL をビルドしたフォルダを指定します。

   ```powershell
   powershell -NoProfile -ExecutionPolicy RemoteSigned -File .\tools\new_installer.ps1 -PackageDir C:\tebunko-build\tebunko
   ```

   Inno Setup を既定の場所（`Program Files (x86)`・`Program Files`・`%LOCALAPPDATA%\Programs` の `Inno Setup 7`）以外に入れたときは、`-Iscc <ISCC.exe のパス>` を足します。

4. ソースのフォルダの `work\release\tebunko-setup-<バージョン>.exe` ができます。これを社内に配ります。
   - **名前は公式のインストーラーと同じです。** 終わりに出る `SHA256:` の値を控えておき、管理者が作ったものかはその値で見分けます（`Get-FileHash .\tebunko-setup-<バージョン>.exe -Algorithm SHA256`）。

`new_installer.ps1` は、`-PackageDir` のフォルダの `scripts\`（DLL を含む）・`LICENSE`・`VERSION.txt` をそのまま入れます。版は `VERSION.txt` から取るので、git は要りません。次のときは、作らずに止まります。

- DLL が無い・ソースと版の印が合わない（ビルドした後にソースが変わった）
- `LICENSE`・`VERSION.txt` が無い、`VERSION.txt` の形が違う
- 配布物の `scripts\` が、ソースの `scripts\` と中身が違う・ファイルが足りない・DLL のほかに余分なファイルがある（別の版の組み合わせ・書き換え・置き忘れ）
- `-OutDir` に、ソースのフォルダそのものを指定した

!!! warning "公式のインストーラーで上書きすると DLL が消えます"
    インストーラーは、更新のときに前の版の `scripts\` を消してから入れます。DLL 入りのインストーラーで入れた PC に、公式のインストーラー（DLL なし）を実行すると、DLL が消えて PowerShell だけで動きます。DLL が無い形なので、ステータスバーにも知らせは出ません。社内では、管理者が作ったインストーラーだけを配ってください。

## 版を上げるとき

DLL は、その版のソースからビルドしたものしか使いません。新しい版を配るときは、手順 1 から作り直します。

- **zip 版**: 新しい zip を別のフォルダに展開し、ビルドし直して配ります（[更新とアンインストール](update-uninstall.md#zip-版)）。前の版の DLL を新しいフォルダに写しても、版の印が合わないので使われません。
- **インストーラー版**: 新しい版で DLL 入りのインストーラーを作り直して配ります。
- ビルドし直す前に新しい版を配ると、DLL が置いてあるのに古いので、ステータスバーに「ビルドし直しが要ります」と出ます（PowerShell だけで動きます）。

## 配った DLL を確かめる

社内に配った DLL が、管理者がビルドしたものと同じかは、ビルドのときに控えた `DLL の SHA-256` と比べて確かめます。たとえば、インストーラー版で入れた PC（既定のインストール先）では次のようにします。

```powershell
(Get-FileHash "$env:LOCALAPPDATA\Programs\tebunko\scripts\native\tebunko.core.dll" -Algorithm SHA256).Hash
```

出た値が、控えた値と同じなら同じ DLL です。zip 版・共有フォルダでは、そのフォルダの `scripts\native\tebunko.core.dll` で同じように比べます。

## ステータスバーの知らせ

DLL が置いてあるのに使えないときだけ、ステータスバーの右に `速くする部品（DLL）を使えません: <理由>` と出ます。マウスを当てると、原因と直し方が出ます。同じ理由を、ワークスペースの `gui_error_log.txt` に「速くする部品（DLL）を使えません（起動時）」の見出しで書きます。DLL を置いていない利用者（公式の zip・インストーラー・単一 .ps1 版のまま使う人）には出しません。

| 出る文 | 原因（記録の「理由」） | 直し方 |
|---|---|---|
| `ビルドし直しが要ります` | 版を上げた後に、DLL をビルドし直していない（`stale`）。DLL の口の版がツールと合わない（`contract`） | tebunko をすべて閉じて、`build.ps1` でビルドし直します |
| `読み込みを止められています` | Windows が読み込みを断った（`blocked`。0x80131515）。DLL にダウンロードしたことを示す印が付いている、または IP アドレスで指した共有フォルダ（`\\192.0.2.1\共有` など）に置いている | 下の「共有フォルダに置くとき」と「注意」を見てください |
| `読み込めません` | そのほかの理由で読み込めない（`load-failed`）。DLL が壊れている、`\\localhost\共有` に置いている、WDAC が DLL を止めた（記録の「詳しく」に `An Application Control policy has blocked this file`・`0x800711C7`）、など | WDAC で止められたときは、下の「制限のある環境」を見てください。そのほかはビルドし直します。直らなければ、記録の「詳しく」を添えて報告してください |
| `ソースがありません` | 版を確かめる C# のソース（`scripts\native\*.cs`）が無い（`no-source`） | 配布物を展開し直してからビルドします |
| `ソースを読めません` | ソースを読めない（`source-unreadable`。権限・ロック） | フォルダの読み取りの権限を確かめます |

制限言語モード（AppLocker・WDAC が強制する場合）では、DLL を使わずに PowerShell だけで動きます。このときは知らせを出しません（AppLocker で確かめた。下の「制限のある環境」）。DLL を使えるかを決める処理そのものが失敗したときも知らせは出さず、`gui_error_log.txt` に「速くする部品（DLL）を使えるかを決められませんでした（起動時）」の見出しで書きます。

## ビルドに失敗したとき

| `build.ps1` が出す文 | 原因 | 直し方 |
|---|---|---|
| `… はデジタル署名されていません` `このシステムではスクリプトの実行が無効になっている` などの PowerShell のエラー（`build.ps1` が始まらない） | ファイルにダウンロードしたことを示す印が付いていて、`RemoteSigned` で止められた。実行ポリシーが `AllSigned`・`Restricted` に固定されている | zip の［ブロックの解除］をしてから展開し直します。ポリシーが固定されているときは、情報システム部門に相談してください |
| `tebunko.core.dll を使っている tebunko があります` | tebunko（読み込みを断られた DLL も含む）が DLL を使っている | 共有に置いたものなら、使っている全員の tebunko を閉じてから、もう一度実行します |
| `tebunko.core.dll に書き込めません`・`<フォルダ> に書き込めません` | 読み取り専用の置き場・書く権限が無い | 書き込めるフォルダに展開してビルドし、できたフォルダを置き場へ写します |
| `csc.exe が見つかりません` | この PC の .NET Framework 4 に `csc.exe` が無い | 別の Windows の PC でビルドします |
| `C# のソース（*.cs）がありません` | `scripts\native\` のソースが欠けている | 公式の zip を展開し直します |
| `ビルドに失敗しました（csc.exe の終了コード …）` と、`csc.exe` の出力 | ソースの書き換え・欠け・別の版のファイルの混ざり | 公式の zip を新しいフォルダに展開し直してから実行します。それでも失敗するときは、出力を添えて [報告](https://github.com/hsgwa/tebunko/issues) してください |
| `作った DLL の版の印が、ソースのハッシュと一致しません` | ビルドの途中でソースが変わった | もう一度実行します |

## 共有フォルダに置くとき

ツールを共有フォルダに置いて、複数の人が同じフォルダから起動する形でも、DLL は使えます。ただし置き場によって読み込めないことがあります（試作で確かめた結果。[C# の部品（DLL）](../design/structure/native.md#読み込みと経路の切り替え)）。

| 置き場 | DLL |
|---|---|
| ホスト名で指した共有（`\\<ホスト名>\共有`） | 使える |
| IP アドレスで指した共有（`\\192.0.2.1\共有`） | 使えない（Windows がインターネットの場所として扱い、読み込みを断る） |
| `\\localhost\共有` | 使えない（ステータスバーに「読み込めません」と出る） |
| FQDN で指した共有（`\\<ホスト名>.example.com\共有`） | 確かめていない（インターネットの場所として扱われる見込み） |

この表は、1 台の PC の中の共有で確かめた結果です。別の PC の共有と、共有をドライブ文字に割り当てた形（`Z:\` など）は、まだ確かめていません。

- 利用者には、ホスト名で指したパスから起動するよう案内してください。
- 使っている全員の tebunko が DLL をロックするので、だれかが使っている間はビルドし直せません。版を上げるときは、新しい版を別のフォルダに置いて切り替えるのが確実です。
- tebunko は、共有に置いた DLL を手元に写さずに、共有から直接読みます。読めない置き場では PowerShell だけで動き、ステータスバーに知らせが出ます。別の PC の共有や制限のある環境で確かめた結果によっては、この扱いを見直します。

## 注意

- **ダウンロードしたことを示す印（Mark-of-the-Web）が付いた DLL は、読み込めません。** 印が付いたまま置くと、ステータスバーに「読み込みを止められています」と出ます。DLL はその PC でビルドするので、ふつうは印が付きませんが、ビルドした DLL をメールやブラウザで受け渡すと付きます。フォルダごと zip にまとめて、受け取った側が［ブロックの解除］をしてから展開してください。
- **書き込めない置き場では、印の解除が黙って失敗します。** tebunko は起動のたびに `scripts\` の印を外しますが（`Unblock-File`）、読み取り専用の共有などでは、エラーを出さずに印が残り、DLL を読み込めません。印は、書き込める場所で外してから置いてください。
- **読み込みを断られた DLL も、tebunko を閉じるまでロックされます。** 消す・置き換えるときは、その DLL を読もうとした tebunko をすべて閉じてください。
- アプリケーション制御（AppLocker・WDAC）や EDR からは、「`powershell.exe` が署名の無い DLL を読み込む」形に見えます。DLL には署名がありません（[開示事項](../safety/disclosure.md#c-の部品dll)）。AppLocker・WDAC での動きは、下の「制限のある環境」にあります。EDR での動きは確かめていません。

## 制限のある環境（AppLocker・WDAC）

GitHub Actions の実行機に方針を入れ、方針を入れた後にログオンした利用者で確かめた結果です（2026-12-05・run 47385632909。`.github/workflows/restricted.yml`。ワークフローの説明は [CI](../design/testing/ci.md)）。確かめた範囲は、Windows Server 2022・2025（WDAC は 2025 だけ）・.NET Framework 4.8・Windows PowerShell 5.1 です。「起動します」は、`tebunko.bat` で起動して、起動の失敗の記録が無く、60 秒後に画面の PowerShell が動いていることを確かめたものです。

| 方針 | tebunko の起動 | DLL |
|---|---|---|
| AppLocker のスクリプトの規則で、tebunko のフォルダを許可していない | **起動しません。** スクリプトの規則は `.bat` も対象なので、`tebunko.bat` そのものが止められます（コマンド プロンプトからは `This program is blocked by group policy.`）。tebunko からの知らせ（メモ帳）も、起動の失敗の記録（`startup_error.txt`）も出ません。イベントログ（AppLocker）にだけ残ります。エクスプローラーから開いたときに Windows が出す表示は確かめていません | – |
| 上と同じで、`tebunko.bat` だけを許可している（`.ps1` は許可していない） | 制限言語モードで起動に失敗し、起動の失敗の記録に理由（制限言語モード）が書かれます（記録の中身までを確かめた。メモ帳が開くことは確かめていない） | 使わない（知らせも出さない） |
| AppLocker のスクリプトの規則で、tebunko のフォルダを許可した（DLL の規則は、許可・ハッシュでの許可・不許可のどれでも） | 起動します（`tebunko.bat` の PowerShell は制限言語モードのままでも、許可した `gui.ps1` は FullLanguage で動く） | 使う |
| WDAC（App Control for Business）の、すべてを許す方針に DLL のフォルダを拒むパスの規則を 1 つ足した形 | 起動します | 使わない（PowerShell だけで動く）。ステータスバーに `読み込めません` と出ます（記録の「詳しく」に `0x800711C7`） |
| WDAC の、すべてを許す方針に別の置き場を拒む規則を足した形（tebunko は拒まない） | 起動します | 使う |

- **AppLocker では、DLL の許可の規則は要りません（評価されません）。** AppLocker の DLL の規則は、.NET のアセンブリの読み込み（PowerShell の `LoadFrom`）を見ません。許可の規則（パス・ハッシュ）を入れても、入れずに不許可にしても、DLL のイベントは 1 件も残らず、DLL は読まれます（同じ置き場に置いた Windows の DLL は止まる）。tebunko が回避しているのではなく、AppLocker の DLL の規則の範囲の外です。FullLanguage で許可したスクリプトは任意の .NET のコードを読み込めるので、DLL を使うかどうかは、スクリプトの許可の規則（tebunko のフォルダが FullLanguage で動くか）で決まります。
- **DLL を止めたいときは、WDAC を使うか、DLL を置かずに配ります。** AppLocker の DLL の規則では止まりません。
- WDAC で許可の方針（許可した物だけを通す方針）を使うときは、DLL をパスかハッシュの規則で許可します（DLL には署名が無いので、発行元の規則は使えません。ハッシュの規則は、ビルドし直すたびに作り直しが要ります。同じソースからでも DLL のバイト列は毎回違うため）。この形は確かめていません。そのような方針では、許可していないスクリプトを PowerShell が制限言語モードで動かすので、tebunko のスクリプトも許可が要ります。
- 確かめていないもの: WDAC の許可した物だけを通す方針（実行機そのものを止めるため入れられない）と、WDAC で強制した制限言語モード（すべてを許す方針に足したパスの拒否の規則は、スクリプトには効かなかった）、Windows 10・11 の PC、ドメインのグループポリシーで配った方針、EDR。

## カタログとハッシュの一覧の扱い

DLL は、カタログ（`tebunko.cat`）とハッシュの一覧（`SHA256SUMS.txt`）の確かめの対象の外です。カタログとハッシュの一覧は公式の配布物の中身から作るので、DLL を置いた後は `Test-FileCatalog` が通りません。作り直しはしません。

- 公式の zip は、ビルドの前に、展開したフォルダをカタログで確かめます（手順 1）。
- DLL は、`build.ps1` が出す `DLL の SHA-256` で確かめます（「配った DLL を確かめる」）。
