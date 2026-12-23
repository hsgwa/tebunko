# 性能とリソースの計測のしかた

扱うこと: perf.yml による手動計測（取り込み・インデックス作成・検索・入力しながらの検索の速さとリソース）、手元の Windows での取り込み・入力しながらの検索の計測、取り込みの計測が頼る「計測の口」、性能の目標（G1〜G4）を perf.yml でどう測るか。扱わないこと: 速さの回帰テスト（[速さの回帰テストと上限の決め方](perf-check.md)）、性能の目標そのものと測る条件（[性能の目標](../structure/performance.md)）。先に読むページ: [CI](ci.md)。

## perf.yml（性能とリソースの計測）

```mermaid
flowchart LR
    W["gh workflow run perf.yml<br>ref・scale・count・ingest・books・typing・full_export<br>base_ref・rounds・words・reuse_pack・scattered・defender・cold・share・native・gram_steps・cold_parts"] --> DATA["tebunko-perfdata の new_index.ps1<br>でデータを生成"]
    DATA --> DEF["Defender のリアルタイム保護を有効にする<br>（defender = 1 のときだけ）"]
    DEF -.-> CMP & SEARCH
    W --> SCAT["散らばる語のデータを生成<br>（scattered = 1 のときだけ）"]
    DATA & SCAT --> CMP["前と後の比べ measure_compare.ps1<br>（base_ref があるとき。rounds 組、偶数の組は前後を入れ替える）"]
    W --> HIT["PSCustomObject 1 万件を作る時間<br>（scattered = 1 のときだけ）"]
    CMP & HIT --> OUT
    DATA --> ING["Office からの取り込み<br>（ingest ≠ 0 のときだけ）"]
    W --> BOOKS["本物のブックの標本を作る<br>new_index.ps1（scale 1）→ new_book_sample.ps1<br>（books ≠ 0 のときだけ）"]
    BOOKS --> BING["標本の .docx・.xlsx の取り込み<br>（それぞれ 1 回）"]
    BING --> RES
    DATA --> IDX["インデックス作成<br>publishIndexFolders と gram 索引"]
    DATA --> SEARCH["検索<br>語ごとに新しいプロセス"]
    DATA --> FULL["全件の出力<br>（full_export ≠ 0 のときだけ）"]
    SEARCH & FULL -.-> SHARE["共有フォルダで検索と全件の出力をもう一度<br>（share = 1 のときだけ。ホスト名の UNC）"]
    DATA --> TYPING["入力しながらの検索<br>（typing ≠ 0 のときだけ。語ごとに新しいプロセス）"]
    ING & IDX & SEARCH & FULL & SHARE & TYPING --> RES["リソースの記録<br>（0.2 秒ごと）"]
    RES --> OUT["Summary（表・Mermaid）<br>result.json・metrics.csv"]
```

手動で起動し、決まった量のデータで、Office からの取り込み、インデックス作成、検索の速さ、およびその間のリソース（メモリ・CPU・スレッド・ハンドル・GC）を測る。大きな変更の前後で数字を比べるときなどに使う。必須のチェックではない。

```
gh workflow run perf.yml -f ref=<測る ref> -f scale=0.1 -f ingest=200
```

- 入力: `ref`（測る ref。作業中のブランチも測れる。コミットを渡すときは 40 桁で書く（短い番号は `actions/checkout` で取れず、チェックアウトの段で止まる）。ブランチ・タグはそのまま書ける）、`scale`（データの量。`0.04` はブック約 2,100・TSV 約 6,400（入力しながらの検索の 7,000 件規模）、`1` でブック 5.4 万・TSV 16 万・約 1GB）、`count`（語ごとに続けて検索する回数。既定 20）、`ingest`（取り込みを測る .docx・.pptx のそれぞれの数。`0` `200` `1000`。既定 `0` は取り込みを測らない。検索だけを測る起動が長くならないようにする）、`books`（本物のブックの取り込みを測る標本のおよその冊数。`0` `500` `2000` `500,1000,2000`。既定 `0` は測らない。下の「本物のブックの取り込み」）、`xlsx`（Excel のブックを ZIP から読む部分を測る、普通のブックを読む回数。`0` `5`。既定 `0` は測らない）、`full_export`（全件の出力を測る、形式ごとの出力の回数。`0` `1` `3`。既定 `0` は測らない。下の「測るもの」の全件の出力）、`typing`（入力しながらの検索を測る、語ごとの入力の繰り返し回数。`0` `10` `20`。既定 `0` は測らない）、`typing_min_length`（入力しながらの検索で最初に送る語の長さ。`3`（既定。画面と同じで合否を決める）・`1`（短い語の取り消しを多く含む厳しめの参考値））、`base_ref`（比べる前の ref。既定は空で、空なら今までどおり `ref` だけを測る。コミットは `ref` と同じく 40 桁で書く。指定すると `ingest`・`xlsx`・`export`・`full_export`・`typing` は測らず、0 以外なら比べの段が警告を出す）、`rounds`（`base_ref` があるとき、前と後を交互に測る組の数。`2` `4` `6`。既定 `4`。奇数の組は 前 → 後、偶数の組は 後 → 前 の順に測り、両方の順を同じ数にする）、`scattered`（`0` `1`。既定 `0`。`1` なら場所ごとに 1 件ずつ散らばる語のデータも作って測り、PSCustomObject 1 万件を作る時間も測る）、`defender`（`0` `1`。既定 `0`。`1` なら Defender ありの条件で測る。下の「Defender ありの条件」）、`cold`（`0` `1`。既定 `0`。`1` なら冷えた 1 回目を測る。下の「冷えた 1 回目」）、`share`（`0` `1`。既定 `0`。`1` なら共有フォルダでも測る。下の「共有フォルダの条件」）、`native`（`0` `1`。既定 `0`。`1` なら、測る ref の `scripts/native/build.ps1` で C# の部品（DLL）をビルドしてから測る（tebunko は DLL があれば使う。`build.ps1` の無い ref では止まる。`base_ref` の側はビルドしない）。取り込みの結果（`ingest-<n>.json`）の `Native` に、DLL が使える状態か（取り込みの後に計測のプロセスで求めた `getNativeCoreStatus` の理由。`loaded` なら使える状態。フォルダごとに C# で組み立てたかは、インデックス作成のログの「PowerShell で組み立てました」の行で見る）が出る）、`threads`（`2` `3`。既定 `2`。取り込み（`ingest`・`books`）の読み取りのスレッドの数。製品の既定は「コア数 − 1」で、実行機の 4 コアなら `3`）、`xlsx_books`（`0` `1`。既定 `0`。`1` なら、`books` の標本ごとに同じフォルダの .xlsx も作り、C# の部品のブックの読み手で 1 冊ずつ読む（下の「.xlsx の C# の読み手」）。`native` が `1` か `both` のときだけ使え、ほかは標本を作る段で止まる）、`xlsx_big`（`0` `1`。既定 `0`。`1` なら、C# の部品のブックの読み手の上限に近い大きい .xlsx を作って取り込み、メモリのピークを測る（下の「大きい .xlsx の取り込み」）。`native` が `1` か `both` のときだけ使え、ほかは作る段で止まる）
- Defender ありの条件（`defender` が `1` のとき）… 実行機の初期設定は、Defender のリアルタイム保護が無効で、`C:\`・`D:\` を除外している（利用者の PC と違い、ファイルを初めて開くときの検査が入らない）。データを作った後・測る前に 1 回だけ、`tools/perf/enable_defender.ps1` が Defender を利用者の PC の既定に近づける。リアルタイム保護・ダウンロードしたファイルの検査（IOAV）・振る舞いの監視・スクリプトの検査をすべて有効にし（`Set-MpPreference` の `DisableRealtimeMonitoring`・`DisableIOAVProtection`・`DisableBehaviorMonitoring`・`DisableScriptScanning` を `$false` に。1 つずつ変える）、作業フォルダ（`<RUNNER_TEMP>\perf`）を含む除外を外す。保護を強める方向にだけ変え、弱める方向の変更はしない。有効にした後は、Defender の最初の走査などでボリュームの読みが続くので、作業フォルダのボリュームの 1 秒ごとの読みが 1 MB 未満の秒が 5 秒続くまで待つ（上限 120 秒。`tools/perf/volume_io.ps1` の `waitVolumeQuiet`。上限までに落ち着かなければ失敗にせず、Summary にそう書く。読みの数えが読めなければ 5 秒だけ待つ）。CI の実行機（`GITHUB_ACTIONS` が `true` で `RUNNER_ENVIRONMENT` が `github-hosted`）の上でなければ、設定に触らずに止める（手元の PC の設定は変えない）。後の状態で 4 つの設定のどれかが有効でない、IOAV か振る舞いの監視が実際に動いていない（`Get-MpComputerStatus` の `IoavProtectionEnabled`・`BehaviorMonitorEnabled`）、または作業フォルダがまだ除外に入っているときは、Defender なしの数字を Defender ありとして残さないよう、ジョブを失敗にする。前後の状態（4 つの設定・除外の一覧・外した除外・待った秒）は artifact の `defender.json` に、要点は Summary の「Defender の条件」の節（`defender.md`）に出る。`gram.yml` の同じ段（`measure_gram.ps1 -Stage defenderon`）と、部品（`tools/perf/defender.ps1`）を共有する（`gram.yml` も 4 つを有効にするようになったので、この変更より前の `gram.yml` の数字とは Defender の条件が違う）。`base_ref` があるときも効き、前と後の両方が同じ条件で測られる（前と後で Defender の状態が違えば、`measure_compare.ps1` が結果を書いた後に失敗にする）
- 地域の設定 … 実行機の地域の設定は英語（米国）。データを作った後・測る前に、利用者の PC と同じ日本語（`ja-JP`）にする（`Set-Culture`。後の手順で起こすプロセスから効くので、新しいプロセスで確かめ、違えば止める）。.xlsx の C# の部品の読み手は、地域の設定が日本語のときだけ読み、ほかは Excel に回すため（[Excel の「索引の字は画面の表示に合わせる」](../indexing/excel.md#索引の字は画面の表示に合わせる)）。データの中身は変えない。地域の設定は計測の条件の一つ（製品には、今のカルチャで並べる・比べる処理がある）なので、地域の設定の違う run どうしは比べない。
- 前と後の比べ（`base_ref` を渡したとき）は、直す前と後を同じ機械・同じデータで測るためのもの（ランナーの VM は実行ごとに CPU の型や Defender の状態が違いうるので、別々の実行どうしの差には機械の違いが入る）。`base_ref` を `base` のフォルダにもチェックアウトし、今の「計測する」の段の代わりに `tools/perf/measure_compare.ps1` を流す。取り込み・Excel・書き出し・入力しながらの検索・プレビュー・共有フォルダ（`share`）は測らない
  - 前と後のそれぞれに、データ（perfdata の TSV と、`scattered` が `1` なら散らばる語の TSV）の写しを、ref ごと・データごとの置き場 `<作業>\<base|target>\<perfdata|scattered>` に作る（置き場の中は、測る版のワークスペースの本文インデックスの置き場の形。gram 索引も作る）。`measure_perf.ps1` は TSV を pack に変えて消すので、写しを ref ごとに分ける
  - 組ごとに、前の perfdata → 前の散らばる語 → 後の perfdata → 後の散らばる語 の順に `measure_perf.ps1` を起動する（`scattered` が `0` なら 前 → 後 の 2 回）。偶数の組は前と後を入れ替え、後 → 前 の順に起動する（先に測る側が、ほかの起動の後始末や温まりの影響を受けやすいため、両方の順を同じ数にして打ち消す）。perfdata の語と散らばる語は、置き場と語の表を分けて別々に起動する（1 つにまとめると、どちらの語もほかのデータまで照合し、今の計測と別の数字になるため）。組 1 の前に、前 → 後 の順に「捨ての起動」を 1 回ずつ入れ、インデックス作成（pack と gram 索引）はここで行う（値は使わない。インデックス作成の直後の起動は、書き出しの後始末や Defender の走査でボリュームの読みが続き、組 1 だけが外れることがあったため）。捨ての起動の後は、作業フォルダのボリュームの読みが落ち着くまで待ってから組 1 を始める（`waitVolumeQuiet`。`compare.json` の `WarmupWait`）。捨ての起動で冷えていなかった語があっても、値は使わないので失敗にせず、警告にする（`WarmupWarnings`）。組 1 からは pack だけの置き場で検索だけを測る。前と後を比べるときは、組の数を偶数にする（奇数なら測る前に止める）。起動ごとの結果は artifact の `compare\<組>\<base|target>\<perfdata|scattered>` に置く
  - 比べる値: 語ごと・ref ごとに、組ごとの「数え終わるまで」（`TotalMs`）の中央値を `rounds` 個並べ、その中央値を「その ref の値」にする。揺れは前の `rounds` 個の (最大 − 最小) ÷ 中央値、比は 後 ÷ 前。件数（前と後・組をまたいで同じか）と GC 回数（組ごとの値の中央値）も並べる。結果は Summary の「前と後の比べ」の節と、artifact の `compare.md`・`compare.json`。上限・合否は置かない（数字を並べるだけ。ただし前と後で CPU の型が違えば、下の「CPU の型」のとおり失敗にする）。`cold` が `1` なら、上の値は温まった 3 回目以降の中央値になり、冷えた 1 回目（語ごとの起動の 1 回目の `TotalMs`）の組ごとの値・中央値・比を「冷えた 1 回目」の表（`compare.json` の `BaseColdMs`・`TargetColdMs`・`ColdMsRatio`（後 ÷ 前の時間の比。冷えていたかの割合とは別）・`BaseColdRounds`・`TargetColdRounds`）に並べる。その下に、冷えた 1 回目の「列挙が終わるまで」（`ListMs`）と、司令のスレッドの用意が済むまで（`ReadyMs`）の組ごとの値の中央値を並べる（`compare.json` の `BaseColdListMs`・`TargetColdListMs`・`BaseColdReadyMs`・`TargetColdReadyMs`）。組ごとの値のうち、1 回目の検索の間のボリュームの読みが同じ ref のほかの組の中央値の 3 倍を超えた（1 MB 以上の）組は、冷えた 1 回目の表で「（外れ）」と付ける（1 回目の読みで決めるので、温まった値の表には付けない。`compare.json` の `BaseVolumeOutliers`・`TargetVolumeOutliers`。値は使う）
  - 同じ ref を `base_ref` と `ref` に渡すと、比は 1 に近くなる（同じ機械の中の揺れの目安になる）。下の「同じ ref どうしの比べの幅」
  - 判断に使う比べは `rounds` 4 以上で流す（2 は動きの確かめだけ）
  - 比べを軽くする入力は 2 つ。既定は今までどおり（全部の語を測り、前と後がそれぞれ pack を作る）。`reuse_pack` は `base_ref` があるときだけ効き、`words` は `base_ref` が空の今の計測の段にも効く
    - `words` … 測る語を、perfdata の語の表（`words.tsv`）の 1 列目の名前（例 `0 件`・`まれ`・`大量`。使える名前は `PERFDATA_SHA` のコミットの表による）で絞る。`,` で並べる（例 `0 件,まれ`）。空なら全部。表に無い名前は計測の最初に止める。絞るのは `measure_perf.ps1`（`-WordNames`。`measure_compare.ps1` は名前の JSON のファイルを `-WordNamesFile` で子に渡す。`powershell.exe -File` の引数は日本語が崩れうるため）。入力 `scattered` で作る散らばる語のデータ（語の表は別）は絞らない。`base_ref` が空の今の計測の段にも効く。絞った名前は `result.json` の `Run.WordNames`・`compare.json` の `WordNames`・Summary に書く
    - `reuse_pack` … `1` で、本文インデックス（pack）を前と後で使い回す。1 組目に前が作った pack を後の置き場に写し（後の置き場には TSV を写さない）、後は pack を作らず gram 索引だけを自分の版で作る。pack の作成（scale 1 で前後それぞれ約 17 分）が 1 回で済む。**pack の形が前と後で違うと結果が誤る**ので、本文インデックスの形式を変える変更の比べには使わない（流す人が、前と後で pack の形が同じと分かっているときだけ `1` にする）。歯止めとして、前と後の `scripts/tebunko/index/content_index_format.ps1` の `${indexFormatVersion}` が違う（か読めない）ときは、`measure_compare.ps1` が測る前に止める（版を上げずに形を変えた変更は見分けられない）。使い回したことは `result.json` の `Run.PackReused`（後の起動）・`compare.json` の `ReusePack`・Summary に書く。後の「pack の作成」の時間は測っていない（前の値を見る）
- 比べの進め方（実行時間を抑えるための決まり）
  - ふだんの比べは `scale` 0.1（ブック約 5,400）か 0.3 で流す。`scale` 1（約 1GB・約 2.5 時間。`count` 3・`rounds` 4 でも、大量・正規表現の語の検索が 1 回約 108 秒かかり、前後で約 65 分、pack の作成が前後それぞれ約 17 分）は、数万ブックでの目標の確かめと、メモリ・大きさがデータ量に比例して膨らまないかの確かめだけに使う
  - 本文インデックスの形を変える比べは `reuse_pack=0` で流す
  - 経路が変わらない語（大量・正規表現）は、`words` で外す。直す変更の経路に当たる語（`0 件`・`まれ` など）だけを測る。前後で pack の形が同じなら `reuse_pack` も付ける（例 `-f scale=0.1 -f count=3 -f rounds=4 -f words="0 件,まれ" -f reuse_pack=1`）
  - 別の run どうしは比べない。ランナーの CPU の型が run ごとに違いうる（EPYC 9V74 と 7763 で約 2 倍違った）ため。比べるのは、同じ run の中の前と後だけ
  - CPU の型 … 結果の「環境」と `result.json` の `Run.Cpu` に出る。前と後の比べでは、起動ごとの `Run.Cpu` を ref ごとに集めて `compare.json` の `Cpu`（`base`・`target`）と「前と後の比べ」の節に出し、前と後で違えば（同じジョブの中なら同じはず）、結果を書いた後に失敗にする（`CpuMatch` が偽）。CPU の型が AMD EPYC 7763 でない run は、Summary の「環境」の下と「前と後の比べ」の節に「目標の判定には使わない」と出る（前と後の比べには使える）。上限で打ち切った語の総数（`HitTotal`）が前と後・組をまたいで違うときも（同じデータを数えるので、同じはず）、結果を書いた後に失敗にする（`compare.json` の `Words[].HitTotalMatch`）。別のジョブで測った数字どうしをやむを得ず並べるときも、`Run.Cpu` が違えば比べない。目標の判定に使う CPU の型は [性能の目標 の「測る条件」](../structure/performance.md#測る条件)
- 散らばる語（`scattered` が `1` のとき）は、`tools/perf/new_scattered_data.ps1` で、場所ごとに 1 件ずつ散らばる語のデータ（19 ファイル × 500 場所 × 1 行。ヒット 9,500 件で、検索の上限 1 万件より少なくする）を、ほかの計測のデータと混ざらない別の置き場に作る。TSV は Word のページ（`ページ001` など）の形で、1 つの TSV の 3 行のうち真ん中の 1 行だけに語を含める。語の表も同じスクリプトが書く。`base_ref` が空なら、散らばる語は `ref` だけを 1 回測る（Summary の「散らばる語の検索」の節）
  - 同じ実行の中で、`tools/perf/measure_hit_objects.ps1` が、検索のヒットと同じ 8 項目（Root・RelPath・RelDir・FileName・Book・Location・LineNumber・Line）の PSCustomObject を 1 万件、`List[psobject]` に作る時間を、新しいプロセスで `count` 回測る（tebunko の版によらないので、ref ごとには測らない）。結果は Summary の「PSCustomObject 1 万件を作る時間」の節と、artifact の `hit_objects.md`・`hit_objects.json`
- 計測スクリプト（`tools/measure_perf.ps1` と `tools/perf/`）はワークフローの ref から、計測対象のコードは入力の ref からチェックアウトする。計測スクリプトが呼ぶ関数（`publishIndexFolders`・`getContentIndexFiles`・`searchContentIndex`。名前を改める前の版の `getIndexPackFiles`・`searchPackIndex` でもよい）が無い ref（本文インデックスの形式より前の版）では、エラーメッセージを出して止まる
- データは [tebunko-perfdata](https://github.com/hsgwa/tebunko-perfdata) の `new_index.ps1` で毎回生成する（取り込みの一時置き場と同じ形の TSV）。置き場は `<作業フォルダ>\store\content\perfdata`（ワークスペースの本文インデックスの置き場と同じ形。`<作業フォルダ>` がワークスペースになり、gram 索引は `<作業フォルダ>\store\gram` に作る）。使う版は `perf.yml` の `PERFDATA_SHA` でコミットに固定する（perfdata の PR のコミットを試すときは、入力 `perfdata_ref` に 40 桁で書くと上書きできる）。使ったコミットは Summary の先頭と `result.json` の `Run.PerfdataSha`（前と後の比べでは `compare.json` の `PerfdataSha` も）に出る。検索する語は同じリポジトリの `words.tsv`（今の `PERFDATA_SHA`（[tebunko-perfdata#4](https://github.com/hsgwa/tebunko-perfdata/pull/4) のあと）では 0 件・まれ（3 件）・大量・正規表現・正規表現（文字あり）・散らばる組（`契約書`。3 件）・散らばる組（4 文字）（`請求明細`。3 件）・多い（行の 5%）（`注文`。1 万件で打ち切り）・上限近くに散らばる（`納品`。9,500 件）・1 文字（頭に近い）（`ゑ`。5 件）・1 文字（後ろだけ）（`ゐ`。5 件）。散らばる組は、2 文字の組は多くのフォルダに現れるが、語そのものは 3 冊だけの語で、入力 `scattered` の散らばる語とは別物。tebunko-perfdata#4 で語と長い段落を足し、本文は scale 0.1 で約 4% 大きくなった（前の計測と時間を比べるときは、この分を見込む）。名前の決め打ちは無く、表の行をそのまま測る）
- ジョブの制限時間（`timeout-minutes`）は 360 分（GitHub のホストのランナーの上限）。`scale` が大きいと、データの生成・pack の作成・gram 索引の作成・検索（大量の語・正規表現は gram 索引で絞れず、1 回が長い）の合計が 120 分を超える。段ごとの時間は Summary の「インデックス作成」と「検索」の表と、`data_seconds` で分かる
- 測るもの（それぞれ別のプロセスで動かし、リソースが混ざらないようにする）
  - Office からの取り込み … `ingest` が `0` でないときだけ。`tools/perf/new_ingest_data.ps1` でテストデータ（`tests/testdata/office`）の複製を作り（.docx・.pptx を `ingest` 個ずつ。50 ファイルごとにフォルダを分ける）、`measure_perf.ps1 -Office` で測る。ランナーには Office が無いので、Office を使わずに読むファイル（.docx・.pptx。読み取りのスレッド）だけを測り、Excel・Word・PowerPoint を使う取り込み（.xlsx・.doc・.ppt）は手元の Windows で測る（下の「取り込みの計測」）
  - 本物のブックの取り込み … `books` が `0` でなく、`base_ref` が空のときだけ。perfdata の `new_index.ps1` で `scale` によらず scale 1（ブック 53,603 冊と大きいブック 1 冊）の TSV を検索のデータとは別の置き場に作り、`tools/perf/new_book_sample.ps1` が標本を選んで、perfdata の `new_books.ps1` で本物の .xlsx と同じ中身の .docx（`-Format docx`。シートごとに 1 つの表、シートの間に改ページ）にする。標本は、ブックのフォルダの親（perfdata では 部署 × 年度。1 フォルダに約 100 冊）をまるごと取る（まとめの重さは 1 フォルダの冊数で変わるので、フォルダをまたいで薄く取ると、司令の分を軽く見積もるため）。名前の順に並べたフォルダの中から等間隔に、冊数の合計が `books` 以上になる最小の数を選ぶ（`ingest_common.ps1` の `selectBookSampleFolders`。同じ入力からは同じフォルダ）。大きいブックのフォルダは入れない（5.4 万冊の中の 1 冊なので）。.xlsx は、作れることと今の製品では読めないことを確かめるためだけなので、標本とは別に 1 フォルダ（約 100 冊）だけ作る（`-Books 1 -Formats xlsx`）。.docx → .xlsx の順に、`measure_perf.ps1 -Office -Repeat 1` で 1 回ずつ取り込む。結果は Summary の後ろに、「取り込みの標本から全体への見積もり」の節（artifact の `books.md`。下の「標本から全体への見積もり」）、標本ごとの「Office からの取り込み」の節（見出しの名前に `books-<冊数>-docx`）、.xlsx の節（`books-xlsx`）の順に並ぶ。artifact は `books-<冊数>-docx`・`books-xlsx`（`result.json` など）・`books-<冊数>-docx-sample.json`・`books-xlsx-sample.json`（選んだフォルダと、その冊数・シートの数・TSV のバイト数、全体の同じ値、作るのにかかった秒）・`books.md`・`books.json`。`books` の冊数が 1 つ（例 `2000`）でも同じ形になる（見積もりの節は 1 行で、揺れは出ない）。`metrics.csv` の指標の名前は、テストデータの複製の取り込み（入力 `ingest`）とも、冊数の違う標本どうしとも混ざらないよう、`ingest_` を `books_<冊数>_docx_ingest_`・`books_xlsx_ingest_` に改める（`scale` の列は、標本を取った元のデータの `1`）。.xlsx は、DLL を置かない run（`native` が `0`）・取り込みが .xlsx を C# の部品で読む前の版では Excel で読むので、Office の無いランナーでは全部が失敗になる（作れることと、Excel なしでは読めないことを確かめる。時間は目標の判定に使わない。DLL なしの .xlsx の基準は Office のある PC で測る）。DLL を置いた run では、C# の部品の読み手で読めるブックは Excel なしで取り込み、結果に C# で読んだ件数と Excel に回した理由ごとの件数（`measure_ingest.ps1` の `NativeXlsxReads`）が出る
    - 冊数を `,` で並べると（`500,1000,2000`）、冊数ごとに別の標本を作り（フォルダの選び方は同じ。標本どうしでフォルダが重なることがある）、.docx を 1 回ずつ取り込む。.xlsx の 1 フォルダは冊数によらず 1 回だけ取り込む。Summary の標本ごとの節は冊数の順に並ぶ
    - .xlsx の C# の読み手（`xlsx_books` が `1` のとき）… 標本ごとに、.docx と同じフォルダの .xlsx も作り（`new_book_sample.ps1 -Formats docx,xlsx`）、.docx の取り込みの後に `tools/perf/measure_xlsx_books.ps1` を別のプロセスで起動して、標本の .xlsx を C# の部品のブックの読み手（`readNativeXlsx`）で 1 冊ずつ、1 本のスレッドで読む（取り込みと同じ画面の表示の字の型と地域の設定の名前（`getXlsxNativeCultureName`）で読む。地域の設定の名前を受け取らない前の版は、その版の字の型で読む。画面の表示の字の型で読んだかと地域の設定の名前は `xlsx_books.json` の `Display`・`Culture` に書く。地域の設定が日本語の既定の形でなく全部の冊が Excel に回るときは、測らずに止める。`-Culture` で読む間の地域の設定を選べる）（読み手の時間だけ。コピー・置き場への移し・まとめは入らない。測る前に 1 冊読んで温める）。C# の読み手が読めないと返したブック（Excel に回すブック）を理由の種類ごとに数え、図形などの読み手が要るブックは取り込みと同じ読み手（`readWorkbookObjectUnits`。無い版は `readXlsxObjectUnits`）でも読んで時間を足す。同じ中身の .docx を C# の部品の文書の読み手（`readNativeOfficeUnits`）でも読み、.xlsx ÷ .docx の時間の比を出す（.docx の取り込みの計測を .xlsx に置き換えて 5.4 万冊を見積もるため）。結果は Summary の「.xlsx の C# の読み手（本物のブックの標本）」の節と、artifact の `xlsx_books.md`・`xlsx_books.json`（標本ごとの冊数・Excel に回す冊数と理由・図形などの読み手が要る冊数・時間の統計。ブックの名前・中身は書かない）。合否・線は置かない。あわせて、標本ごとの .xlsx を、.docx と同じく `measure_perf.ps1 -Office -Repeat 1` で 1 回ずつ取り込む（見出しの名前・artifact は `books-<冊数>-xlsx`、`metrics.csv` の指標の名前は `books_<冊数>_xlsx_ingest_`。.docx の見積もりには入れない）。取り込みが .xlsx を C# の部品で読む版では、同じフォルダの .docx の取り込みと 1 件あたりの時間を比べられる
    - 標本から全体への見積もり … `tools/perf/book_estimate.ps1` が、標本ごとの .docx の取り込みの JSON（`measure_ingest.ps1` の 1 回分）から、1 件あたりの値（どれも ÷ 取り込んだファイルの数）を出し、全体の時間を 54,000 件に伸ばす（1 件あたりの全体の時間 × 54,000）。1 件あたりの値は、全体（起動口を呼んでから戻るまで）・取り込みの段階・計測のプロセスの CPU（段階ごとの CPU 時間の合計。ワーカー・司令・GC を含むコア秒）・ワーカー（`StageTimings` の種類ごとの抽出・コピー・置き場への移しの合計）・まとめ（`StageTimings` の起動・取り込み・仕上げの中のまとめの合計。司令の 1 本の線に乗る）・置き場への移し（ワーカーの分。ワーカーの内訳）・司令（`StageTimings` の取り込みから結果待ち `IngestWait` を引いた時間。司令は 1 本なので、1 件あたりの直列の線と比べる。`IngestWait` の無い版では空）・司令のスレッドの CPU（`measure_ingest.ps1` の `CommanderCpuSeconds`。起動口を呼んだスレッドの CPU 時間を前後で測った差で、起動・クロール・仕上げの分も入る。結果を待つ間は CPU を使わないので、司令の分を壁時計でなく CPU で見る。無い版では空）。直線に伸ばしてよいかを見るため、`StageTimings` のクロール・仕上げのまとめ・gram 索引の 1 件あたりの値と、ワーキングセットのピーク（MB）も並べる（件数とともに 1 件あたりの値やピークが増えるなら、直線の見積もりは甘い）。標本ごとに 1 冊あたりの中身の量が違うので、標本の TSV の大きさ（`sample.json` の `TsvBytes`）で割った 1 MB あたりの全体・CPU の秒も並べる（1 件あたりの値の揺れのうち、中身の違いの分を見分ける）。1 件あたり 10 ms 未満の値は小数 2 桁で出す。標本の冊数が sample.json と取り込んだ数で合わないとき・失敗した .docx があるときは止める。標本が 2 つ以上あれば、値ごとに標本の冊数による揺れ（(最大 − 最小) ÷ 中央値）を並べる。クロール・仕上げのまとめ・gram 索引は件数によらない固定の分が乗り、標本が小さいほど 1 件あたりが大きく出るので、揺れは出さない。結果は Summary の「取り込みの標本から全体への見積もり」の節と、artifact の `books.md`・`books.json`。合否・線は置かない（数字を並べるだけ）。節の頭の断り書きには、測った条件（入力 defender が 1 なら Defender あり・0 なら Defender なし。どちらも取り込みの前に OS のファイルキャッシュを空にしないので「冷えていない」）を書く（`book_estimate.ps1 -Defender`）。標本は 1 回ずつしか測らないので、揺れには run の中の揺れも入る
    - 標本で測るのは、54,000 件をそのまま取り込むとジョブの上限（360 分）に入らないため。今の製品の .docx は、読み取りのスレッド 2 で、EPYC 7763 では 1 件約 0.6 秒（54,000 件で約 9 時間）、EPYC 9V45 では約 0.23 秒（約 3.5 時間）だった（Defender なし・1 回ずつ）。伸ばした値は、1 件あたりの値が件数によらない（まとめ・取り込み一覧の追記などが件数とともに重くならない）と見なした見積もり
    - 伸ばした値は G3（[性能の目標](../structure/performance.md#g3-インデックスを一から作る)）の判定の数字ではない（Defender なし・冷えていない・.xlsx でなく .docx）
  - 大きい .xlsx の取り込み … `xlsx_big` が `1` で、`base_ref` が空のときだけ。C# の部品のブックの読み手はシートの部品を丸ごと文字列にして読むので、取り込みは小さい上限（部品 1 つと 1 冊の合計の展開後の大きさ。`getXlsxNativeReadLimits`）を渡し、超えたブックを Excel に回す（[Excel の取り込み](../indexing/excel.md)）。その上限に近いブックを読み取りのスレッドが同時に読んだときの、取り込みのプロセスのメモリのピークを測る
    - `tools/perf/new_xlsx_big_data.ps1` が、測る ref の上限の 9 割に近いブックを ZIP から組み立てる（Office は使わない）。シートの数は 合計の上限 ÷ 部品の上限 の切り捨てで、どのシートの部品も 部品の上限 × 0.9 を超えない所まで行を足す（残りの小さな部品を足しても合計の上限を超えない）。上限に 1 冊の読んだ字の量（`TextMaxChars`）がある版では、行ごとの字の量の上の見積もりで、1 冊の読んだ字もその 0.9 倍を超えない所までにする（共有文字列を繰り返し指す形は、XML の大きさより先にこちらで決まる）。どちらの形も Excel が保存したブックと同じ作り（セルの番地・スタイル・calcPr・作ったアプリ）で、C# の読み手が Excel に回さない形だけを使う
      - numbers … どのセルも数値（1 行 10 セル。表示形式なし・桁区切り・小数 2 桁・百分率）
      - strings … どのセルも共有文字列を指す（1 行 8 セル。1,000 種類の文字列を順に繰り返し指すので、読んだ字がシートの部品より大きくなる）
    - 形ごとに 6 冊（1 冊目の写し。読み取りのスレッドの数より多くし、全部のスレッドが同時に大きいブックを読むようにする）を、`measure_perf.ps1 -Office -Repeat 1` で 1 回取り込む（見出しの名前・artifact は `xlsx-big-<形>`、`metrics.csv` の指標の名前は `xlsx_big_<形>_ingest_`）。メモリのピークは、その節の「取り込みのリソース」（計測のプロセスのワーキングセットのピークと、段階ごとの最大）と、`metrics.csv` の `xlsx_big_<形>_ingest_peak_working_set_mb`（プロセスのピーク）・`xlsx_big_<形>_ingest_phase_working_set_max_mb`（段階ごとの最大。語の列に段階の名前。取り込みの段階の値が読み手の分）にある（ほかの取り込みの計測でも、名前の頭を除いて同じ指標が出る）。形ごとに全部を測り終えてから、C# の部品で読まなかったブックがあれば（上限が変わって Excel に回ったなど）、失敗にする
    - 作ったブックの作り（シート・行・セルの数、展開後とファイルの大きさ）は Summary の「大きい .xlsx の取り込み」の節と、artifact の `xlsx_big.md`・`xlsx_big.json`。合否・線は置かない
  - Excel の流れ読み … `xlsx` が `0` でないときだけ。`tools/perf/measure_xlsx.ps1` を起動し、ブックをその場で ZIP から組み立てて（`tools/perf/xlsx_data.ps1`。Office は使わず、テストデータにも置かない）、`readXlsxObjectUnits`（図形・コメント・ヘッダー／フッターを読む。シートの流れ読みを含む）の時間を測る。取り込みの読む所の切り替え `readWorkbookObjectUnits` がある版はそれを通して測る（DLL を置いた run（`native` 1）は C# の読み手の時間になる。どちらで読んだかは結果の `Reader` に出す）。シート 1 枚の普通のブックを `xlsx` 回読んだ時間（最小・中央値・平均・最大）と、同じシートの部品を指す `<sheet>` を 200 個並べたブックを 1 回読んだ時間を出す。直す前と後の ref を、それぞれ同じ形で測って比べる（`metrics.csv` の `xlsx_normal_ms`・`xlsx_many_ms`）
  - 検索結果の書き出し … `export` が `0` でないときだけ。`tools/perf/measure_export.ps1` を起動し、合成のヒット 1 万件（Excel・Word・複数行・タブを含むセルを混ぜる）を `invokeSearchExport`（検索の司令のスレッドが使う書き手）で Excel ブック・CSV・TSV に書き出す時間を、形式ごとに `export` 回測る（最小・中央値・平均・最大）。書いた件数・書けなかった回数・ファイルの大きさ・ワーキングセットも出す。直す前と後の ref を、それぞれ同じ形で測って比べる（`metrics.csv` の `export_<形式>_ms`）
  - 全件の出力（G2）… `full_export` が `0` でないときだけ。検索の計測の後に、`tools/perf/measure_full_export.ps1` を新しいプロセスで起動する。語は語の表の「多い（行の 5%）」（perfdata の「約 100 万件当たる語」`注文`。scale 1 で約 101 万件。`measure_perf.ps1 -FullExportWord` で変えられる。`words` の絞り込みに入っていなくてよい）。画面と同じく、検索の司令のスレッド（`newSearchService`）にその語の検索を 1 回送り（上限 1 万件。総数を数えるので本文インデックスを全部読み、温まった状態になる）、その要求を元にした出力の要求（`newExportRequest`。表の分は検索で受け取ったヒットを見つかった順のまま渡す）を同じスレッドへ渡す（`SearchService.Export`。表に入らなかった分は `invokeSearchExport` が照合し直して書く）。時間は、要求を渡してからファイルができるまで（前の検索と、その総数を数え終わるまでを待つ時間（`SearchMs`。結果に別に出す）と、出力の後にファイルを開く時間は含まない）。Excel ブック・CSV・TSV の形式ごとに `full_export` 回測り、1 回目と最小・中央値・平均・最大、総数（`HitTotal`）・書いた件数・.xlsx の行の上限で落とした件数・書いたもの（`Scope`）・ファイルの大きさ・リソースを出す（`result.json` の `FullExport`、`metrics.csv` の `full_export_<形式>_ms` など、Summary の「全件の出力」の節、`resource-full-export.csv`）。全件を書けなかった回（書けなかった・書けたのにファイルが無い・表の分だけになった・書いた件数と .xlsx で落とした件数の和が総数と合わない・総数を数え終えなかった）があれば、結果を書いた後に計測を失敗にする。語が上限を超えなかったとき（照合し直しが無い）は失敗にせず、Summary に太字でそう出す。形式は .xlsx・CSV・TSV の順に同じプロセスで測るので、順の影響（後の形式ほど温まる・GC の残り）は 1 回の run では切り分けられない。G2 の判定は scale 1・Defender ありの run で行う（`gh workflow run perf.yml -f ref=<ref> -f scale=1 -f count=3 -f words="多い（行の 5%）" -f full_export=1 -f defender=1`）。上の「検索結果の書き出し」（合成のヒット 1 万件・溢れなし）とは別の計測
  - インデックス作成 … インデクサと同じ `publishIndexFolders`（本文インデックスを書く・TSV を消す）。Office からの取り込みは、下の取り込みの計測で別に測る。画面ではインデックス作成のスレッドの優先度を下げている（BelowNormal）が、計測ではほかに動くものが無いので、優先度は下げずに測る。pack の作成のあとに、検索が使う gram 索引を `updateGramIndexes` で作り、秒・ファイル数・大きさ（`Index.Gram`。`metrics.csv` の `gram_seconds`・`gram_files`・`gram_mb`）と、区画の細かさ（`Index.Gram.Granularity`。C# の部品で作った 記録まで の区画は `record`）・作成の後に読んだプロセスのワーキングセットのピーク（`Index.Gram.PeakWorkingSetMB`。`gram_peak_working_set_mb`。pack を作った回は、その分を含む）を出す。置き場が `<W>\store\content\<名前>` の形でないときと、測る版に `updateGramIndexes` が無いとき（#235 より前）は作らず、`Index.Gram.Skipped` に理由を書く（失敗にしない）。この PR より前の結果は gram 索引なしの数字なので、比べるときは区別する
  - インデックス作成を重ねたときの gram 索引の作成 … `gram_steps` が `0` でないときだけ（`tools/perf/measure_gram_steps.ps1`）。perfdata の本文インデックスの写し（`<作業>\gramsteps\store\content\perfdata`。TSV なら始めの ref が pack にする。測らない）で gram 索引を作り（回 0）、そのあと `gram_steps` 回、回ごとに 20 個のファイルの更新日時だけを決まった値に変えて（中身は同じ。前の回の続きのファイルを選ぶ）`updateGramIndexes` を重ね、回ごとの秒・数えたファイルの数・まとめ直した区画から数え直したファイルの数（測る版が出したときだけ）・区画の数を出す（`gram_steps.md` と、ref・組ごとの JSON）。更新日時は測るたびに元に戻すので、どの ref も同じ書き換えを受ける。ref・組ごとに別の置き場に作り、`base_ref` があれば 前 → 後 → 後 → 前 の 2 組で、組の平均と、重ねた回の合計の比（後 ÷ 前）を出す。まとめ直しを段階的にした効き（区画が増えても全部を数え直さない）を見るためのもの
  - 検索 … 語ごとに新しいプロセスを起動し、同じプロセスで `count` 回続けて検索する（上限 1 万件）。画面と同じく、検索の司令のスレッド（`newSearchService`）を 1 つ作り、要求（`newSearchRequest`）を順に送る。`lib.ps1` の読み込み・照合のスレッドの用意・用意の空の検索（[検索を速くする仕組み](../search/speed.md)の「用意の空の検索」）は、司令のスレッドが始めに 1 回だけ行う。画面を開いてから利用者が語を打つ間に済む前提で、用意が済むのを待ってから 1 回目を送る（`SearchService.IsReady`。用意の空の検索には、測るワークスペースを探させる（`newSearchService -prewarmDir`））。用意の時間は 1 回目に含めず、1 回目の行の `ReadyMs`（司令のスレッドを作り始めてから用意が済むまで）に出す。`IsReady` の無い版は、処理の記録の区分 `startup` を入れて `GetReadyTicks`（lib.ps1 の読み込みと照合のプールが済んだ時刻）で待ち、どちらも無い版は待たない（用意の時間が 1 回目に入る）。検索のキャッシュも画面と同じくプロセスで 1 つを持ち続ける。語ごとに、検索時間の最小・中央値・平均・最大と、その内訳（列挙・照合）を出す。1 回目は画面を開き直した直後の検索に当たり、たいてい最大の値になる。置き場が `<W>\store\content\<名前>` の形で、要求に `workDir` を渡せる版では、検索先を画面と同じ形（`Root` = `<W>\store\content`・`RelPath` = `<名前>`）で渡し、`workDir` も渡すので、検索は gram 索引で pack を絞る（そうでない版・置き場は今までどおり文字列で渡し、絞らない）。「1 回目」は 1 回目の `ShownMs`、「数え終わるまで」は `TotalMs`。列挙の時間は、gram 索引で絞る時間を含む
    - 経路ごとの数え方の名前（検索 1 回ごと。`searches.csv` の列と、`result.json` の `Search[]` の 1 回目の値。形式の版 8 で、前の `Packs`・`AllPacks`・`GramUsed` から改めた）
      - `Route`（経路）… `gram`（gram 索引で pack を絞って照合した）・`all`（絞らずに全部を照合した）・`narrow`（前の検索のヒットだけを照合し直した）。`Search[].RouteCounts` は経路ごとの回数（表の「経路（回数）」）
      - `PacksBeforeNarrow`（絞る前）… 置き場の全部の pack の数（ループの前に 1 回数える。前の `AllPacks`）
      - `PacksAfterNarrow`（絞った後）… 照合した pack の数（経路が `all` なら全部と同じ。前の `Packs`）
      - `GramRecords` … 経路が `gram` で、C# の部品が 記録まで の区画を行まで引いた回の、候補の記録（行）の数（[gram 索引 の「使う条件と順序」](../index-data/gram-index.md#使う条件と順序)）。行まで引かなかった回は空。表の経路の列に「gram（行まで N 行）」と添える
      - `HitPacks` … ヒットのあった pack の数（ヒットの `Root`・`RelPath` の重なりを除いた数。上限で打ち切った回は打ち切るまでの数）
      - `ProcessReadBytes`・`VolumeReadBytes` … その検索の間にプロセスが読んだバイト数（キャッシュから返した分も入る）・置き場のボリュームが物理的に読んだバイト数。`Search[].FirstProcessReadBytes` が 1 回目、`Search[].ProcessReadBytes` が統計
      - 入力しながらの検索（`typing.csv`）の `Packs`・`GramUsed` は、今の名前のまま（検索の計測だけを改めた）
    - 最初の 1 件・最初の 1 画面分（G1）… 検索 1 回ごとに、要求を送ってから、ヒットが司令のスレッドから画面への受け渡し（要求の `Queue`）に 1 件入るまで（`FirstHitMs`）と、1 画面分の件数入るまで（`PageMs`）を記録する（`searches.csv` の列。待つ間に見えずに終わったときは、終わった時刻にする。そこまで届かなかった回は空）。表がそろうまで（`ShownMs`）と並べて、G1 の語の種類ごとの測る所（[性能の目標](../structure/performance.md#g1-検索の-1-回目)）をそろえる: 索引で絞れない語（perfdata の `大量`・`正規表現`）と当たりが上限近くに散らばる語（`上限近くに散らばる`）は 1 画面分、`1 文字（頭に近い）`・`1 文字（後ろだけ）` は目標の外で、最初の 1 件（`FirstHitMs`）は今の版より遅くしないことの比べに使う。1 画面分の件数は `measure_perf.ps1 -PageHits`（既定 50。1 画面分は 12 行と決めた。既定を直すのは下の「これからの形」）。この時刻は受け渡しの `Queue` に入った時点なので、画面に出るまでより、画面がヒットを取り込む間隔（最大約 100 ms）と、表の行を作って描く時間のぶん短く出る。語ごとに、1 回目（語ごとの新しいプロセスの 1 回目。`cold` が `1` なら冷えた 1 回目）と中央値（`cold` が `1` なら温まった 3 回目以降）を `result.json` の `Search[].FirstFirstHitMs`・`FirstPageMs`・`FirstTotalMs`・`FirstHitMs`・`PageMs`（統計）、`Run.PageHits`、`metrics.csv` の `search_first_hit_ms`・`search_page_ms`（`first` と統計）、Summary の「最初の 1 件・最初の 1 画面分（G1）」の表に出す。司令のスレッドが無い版（#102 より前）は、ヒットが検索の終わりにまとめて返るので出さない
    - 期待する値との比べ … 語の表（`words.tsv`）の 4 列目（件数。数か、上限で打ち切る `10000+`）を期待とし、語ごとに比べる。失敗にするのは結果の「正しさ」だけで、「どこまで絞れたか」は合否にせず数字で出す
      - 失敗にするもの（`Search[].ExpectationProblems`。`metrics.csv` の `search_expectation_problems`）: (1) 件数が期待どおり（`10000+` は上限ちょうどで打ち切り、総数が上限より大きく回ごとに同じ。期待の件数が上限より多いときも、上限で打ち切ること）。(2) 結果が欠けない: どの回も、照合した pack（`PacksAfterNarrow`）≥ ヒットのあった pack（`HitPacks`）（絞った後の候補が、ヒットのあるファイルを全部含む）。外れた語があれば、結果を書いた後に計測を失敗にする（前と後の比べでは、外れた起動があっても残りの組を測り続け、`compare.json` の `ChildFailures` と「前と後の比べ」の節に書いてから失敗にする。冷えていなかった起動も同じ）。件数の判定は `perf-check.yml` の回帰テスト（`getSearchPerfProblems`）と同じ部品（`getHitCountProblems`）を使う
      - 数字で出すもの（合否にしない）: 絞れた比 = 1 回目の 照合した pack ÷ ヒットのあった pack（`Search[].NarrowRatio`・`metrics.csv` の `search_narrow_ratio`。1 なら語のある pack だけを照合した。上限で打ち切った回はヒットのあった pack が打ち切るまでの数になるので出さない）。索引の効き目の測りとして、前と後の比べに使う
      - 警告（合否にしない。`Search[].ExpectationWarnings`・`metrics.csv` の `search_expectation_warnings`）: 経路が `gram` で上限で打ち切らなかった回に、ヒットのある語の照合した pack がヒットのあった pack より多いとき。今の索引（ファイル単位）では、語の 2 文字の組が多くのファイルにある語（perfdata の散らばる組など）は、正しい動きでも警告になる（行の単位で絞るのは段 5 の目的）。まれな語など今の索引で絞れている語で出れば、索引の不具合の手がかりになる。また、0 件の語で、索引が使えた回（経路が `gram`）に照合した pack が 0 でないときも警告にする（語の 2 文字の組がどれかのファイルにそろっていれば、正しい動きでも出る。正しさではなく絞れ方）
      - 結果は Summary の「経路ごとの数え方と、期待する値との比べ」の表（絞れた比・期待との比べ・警告の列）
    - 司令のスレッドが無い版（#102 より前）は、その版の画面と同じく、検索のたびに新しい Runspace で `lib.ps1` を読み込んで測る（内訳に読み込みの時間も出す）。どちらで測ったかは結果の `SearchMode`（`service` / `runspace`）に出るので、#102 の前後を同じワークフローで比べられる
  - 入力しながらの検索 … `typing` が `0` でないときだけ。語ごとに新しいプロセス（`tools/perf/measure_typing.ps1`）を起動し、語を `typing_min_length` 文字目から 1 文字ずつ伸ばした語（画面のインクリメンタルサーチと同じ）を、150 ms おきに検索の司令のスレッド（`newSearchService`）へ送る（新しい要求は前の要求を取り消す）。これを 1 回の入力として `typing` 回繰り返す。測るのは、最後の要求を渡した時点（渡す時間を含む）から、前の要求がすべて終わるまで・最初のヒットまで・検索が終わるまでの時間。1 回目は画面を開き直した直後の入力に当たるため、統計（最小・中央値・平均・最大）は 2 回目以降から作る。時刻は Windows のタイマーの細かさの分、大きく出る側に最大で約 16 ms の誤差がある。画面はヒットを 100 ms ごとに取り込むため、画面に出るまでは最大で約 100 ms 長くなる。検索の司令のスレッドが無い版（#102 より前）は測らない（結果の `Typing.Mode` が `none` になる。失敗にはしない）
  - 選択行のプレビュー … `perf.yml` では測らない。`measure_perf.ps1 -Preview <件数>` で、検索で見つかったヒットの先頭から件数分を、結果の表を↓キーで移るのと同じ順に、検索のキャッシュ無し・ありの両方でプレビューする（語ごとに新しいプロセス `tools/perf/measure_preview.ps1`。ヒットの無い語は飛ばす）。1 回ごとの読み込み（画面の最初の読みと同じ呼び方の `readContentIndexLines`。前に読んだファイルの控えを次の読みに渡す）と表づくり（`HitRow.BuildPreview`）の時間・作ったセルの数・メモリを `preview.csv` に、語ごとの統計と、GC のあとに残るメモリ・検索のキャッシュを捨てた分を `result.json` の `Preview`・`metrics.csv`・`summary.md` の「プレビュー」に出す。`-Render`（`-Preview` と一緒に指定。STA で動く）は、いちばん大きな表を画面の部品に入れて Measure・Arrange する時間も 5 回測り（描画は、残るメモリを取ったあとに行うので、残るメモリには入らない）、1 回目（部品の初期化が入る）と 2 回目以降の中央値・最大、行・列・セルの数を `Preview.Words[].Render`（`FirstMs`・`RestMs`。形式の版 4 で追加）に出す。表を作る時間も、最初の 1 回と 2 回目以降に分けて `BuildFirstMs`・`BuildRestMs`（版 4）に出す。見えている範囲のセルだけを作る今の表のために、表の行がそのとき持っているセルの数（`CreatedCells`。見える範囲を作ったあとの数）と、描画の部品の数・右と下へスクロールして範囲を作り直す時間・横に 30 px 刻みで 1 画面ぶん動かす時間（`HScrollMs`）と範囲を決め直した回数（`HScrollChanges`。2 以下を確かめる）・描画のあとに残るメモリ（`Render` の `Elements`・`ScrollMs`・`RenderRetainedMB`）も出す（版 5）。`RenderRetainedMB` は、表を持ったまま描画を繰り返し、GC をしたあとのマネージドヒープの、描画の前からの増え（表と部品を保持している間の値。手放したあとの値ではない）。`-ReadMore`（`-Preview` と一緒に指定）は、セルの数が最大だった行の表へ下に 200 行ずつ最大 5 回読み足す時間（読む・行を作る・見える範囲のセルを作る）を `Preview.Words[].ReadMore`（版 5）に出す。`-PreviewFullRead`（`-Preview` と一緒に指定）は、控えを捨てて毎回ファイルの全体を読む（初めて開くファイルの最初の読みに当たる）読み方でも、別のプロセスで同じ選択を測り、`Preview.Words[].FullRead`（形式の版 3 で追加）に今の読み方と同じ形で並べる。切り替えが効いたかは、`readContentIndexText` が呼ばれた回数（`ReadTextCallsUncached`）で確かめ、呼ばれていなければ失敗にする。`perf-check.yml` の `search` ジョブが上限と比べる（[速さの回帰テストと上限の決め方](perf-check.md)）
  - リソース … 別のスレッドで 0.2 秒ごと（および段階の切り替わり）に、プロセスのワーキングセット・プライベート・マネージドヒープ、CPU 時間、スレッド・ハンドルの数、GC の回数と、PC 全体の CPU・空きメモリを記録する。検索では、検索 1 回ごとのメモリも記録し、10 回あたりの増え方（最小二乗の傾き）を出す（検索を続けたときにメモリが増え続けないかを見るため）
- 冷えた 1 回目（`cold` が `1` のとき）… 既定（`0`）では OS のファイルキャッシュは空にしない。本文インデックスは作成の直後なので OS のキャッシュに載っており、PC を起動した直後の検索（ディスクから読む）とは違う。`1` なら、検索の語ごとのプロセス（`measure_search.ps1 -ColdCache`）で、司令のスレッドを作る直前に、OS のファイルキャッシュを空にする（`tools/perf/cold_cache.ps1`）。読んだ量の数え（WMI）の空読みと、空にする型のコンパイルは、その前に済ませる（計測に入れない）。司令のスレッドの用意（`lib.ps1` の読み込み・用意の空の検索）も冷えた状態から始まる。1 回目の検索は用意が済んでから送るので、用意で開いたディレクトリと gram 索引の区画は温まり、本文インデックスは冷えたまま読む。1 回目の読んだ量は、空にした直後から 1 回目の検索が終わるまでを数える
  - 空にし方: システムのファイルキャッシュの作業セットを空にし（`SetSystemFileCacheSize`）、変更された一覧を書き出し（`NtSetSystemInformation` の `MemoryFlushModifiedList`）、スタンバイの一覧を捨てる（`MemoryPurgeStandbyList`）。Windows の API だけを使い（`Add-Type` で呼ぶ。計測の道具なので製品の決まりの外）、外の道具はダウンロードしない。`Add-Type -TypeDefinition`・`DllImport` を使うのは `tools/` の中でこのファイルだけ（`tests/meta/tools_native.Tests.ps1` が確かめる。製品の `scripts/` では使わない。[安全性の検査](../../safety/checks.md)の 5 番）。PC 全体のキャッシュを捨てるので、CI の実行機（管理者で動く）の上でなければ測る前に止める（手元の PC のキャッシュは捨てない）
  - 冷えていたことの指標: 検索 1 回ごとに、その検索の間に置き場のボリュームが物理的に読んだ量（`Win32_PerfRawData_PerfDisk_LogicalDisk` の `DiskReadBytesPersec` の累計の差。キャッシュから返した読みは入らない）÷ プロセスが読んだ量（`Win32_Process` の `ReadTransferCount` の差。キャッシュから返した分も入る）。冷えていれば 1 に近く（Defender やほかのプロセスの読みで 1 を超えることもある）、温まっていれば 0 に近い。1 回目にプロセスが読んだ量が 1 MB 未満の語は、ほかの読みだけで割合が跳ねるので「見分けられない」とし、冷えていたかの根拠にしない（Summary の「冷えていたか」に「見分けられない」と出る。見分けられる語が 1 つも無い起動は警告を出す。失敗にはしない）。量と割合は `cold` によらず `searches.csv` の `VolumeReadBytes`・`ProcessReadBytes`・`ColdRatio` に出る
  - インデックス作成の後: `cold` が `1` なら、`measure_perf.ps1` はインデックス作成（pack と gram 索引）の後、置き場のボリュームの読みが落ち着くまで待ってから検索を測る（`Run.IndexSettle`。Summary の「冷えた 1 回目」の節に待った秒が出る）。書き出しの後始末や Defender の走査の読みが、1 語目の割合に混ざらないようにするため
  - 効かない範囲: 空にするのは OS のファイルキャッシュだけで、Defender の検査済みの控え（同じファイルを二度は検査しない）・ほかのプロセスの作業セット・作業フォルダと別のボリューム（`C:` の .NET や PowerShell）は冷えない。指標も作業フォルダのボリュームの読みだけを見る
  - 線: 見分けられる語で、冷えた 1 回目の割合が線（`measure_perf.ps1 -ColdMinRatio`。既定 0.5）を下回る（か測れない）語があれば、結果を書いた後に計測を失敗にする。線の決め方は下の「冷えた 1 回目の線」
  - 内訳（`cold_parts` が `1` のとき。`base_ref` が空のときだけ）… 計測の段の後に、`tools/perf/measure_cold_parts.ps1` が `words` の語ごとに、冷えた 1 回目の時間を分けて測る。司令のスレッドと同じ用意（照合のプール・用意の空の検索）を済ませてから OS のファイルキャッシュを空にし、画面の検索と同じ関数をこのプロセスで呼ぶ。測り方を 3 つ、語と測り方ごとに新しいプロセスで 2 組（2 組目は順を逆にする）測り、組の中央値を Summary の「冷えた 1 回目の内訳」と artifact の `cold_parts.md`・`cold_parts.json` に出す。合否は置かない
    - `asis` … 画面と同じ（照合のプールあり）。冷えた 1 回目・温まった 2 回目と 3 回目・キャッシュをもう一度空にした 4 回目（プロセスは温まり、ファイルだけ冷えている）。1 回目と 4 回目の差が、プロセスの中の初めての分（関数・照合のプール・C# の部品の初めての呼び出し）
    - `pool` … 照合のプールの全部のスレッドで照合の関数を 1 回動かしてから（ファイルは読まない）、冷えた 1 回目。`asis` の 1 回目との差が、照合のプールの初めての分
    - `serial` … プールを使わず、このスレッドで 1 つずつ照合する。列挙・gram 索引の絞り込み・ファイルごとの「開いて閉じるだけ」の時間と照合の時間を分ける（ファイルごとの値は `cold_parts.json` の `PerFile`）
  - 結果: 「検索」の節が「冷えた 1 回目」（語ごとの 1 回目の時間・ボリュームとプロセスが読んだ量・割合・3 回目以降の割合の中央値・冷えていたか）と「温まった 3 回目以降」（今までの表。時間の統計は 3 回目以降だけから作る。2 回目は、1 回目に読まなかった部分がまだ冷えていることがあるので、どちらにも入れない）に分かれる。`result.json` の `Search[].Cold`（形式の版 7。版 10 で、列挙が終わるまで `ListMs`・用意が済むまで `ReadyMs` を足した。`Distinguishable`・`Ok` は見分けられない語で `null`）、`metrics.csv` の `search_cold_*`・`search_warm_ratio`。`count` は 3 以上にする
- 大きさとメモリの上限（`tools/perf/perf_limits.ps1`）… `-Index` を測った run で、次を Summary の「大きさとメモリの上限」の節・`result.json` の `Limits`・`metrics.csv`（`content_index_mb`・`gram_content_ratio`・`index_peak_working_set_mb`・`search_peak_working_set_mb`・`limit_problems`）に出し、上限を超えた項目があれば、結果を書いた後に失敗にする（理由は `Limits.Problems`）。上限が 0 以下の項目と、測れなかった項目（gram 索引を作らなかった版など）は判定せず、理由を `Limits.Notes` に書く
  - 索引の大きさ … gram 索引の合計 ÷ 本文インデックスの合計（バイトで求める）。上限は `measure_perf.ps1 -MaxGramRatio`（既定 1.0。[gram 索引の「前提」](../index-data/gram-index.md#前提)の「索引は本文インデックスより大きくしない」。本文インデックスの形は変えないので、分母は今の本文インデックスの大きさ）。判定は丸めないバイトで行い、丸めた比（`Limits.GramRatio`）は表示だけに使う。本文インデックスの合計は、pack を作らなかった・使い回したときも測る（`Index.ContentBytes`）。分子は `<作業フォルダ>\store\gram` の全部（perf の置き場は `store\content` にインデックスを 1 つだけ置く）
    - 比は scale で大きく変わる（gram 索引に、データの量によらない固定の分があるため。今の索引で scale 1 が 0.040、0.1 が 0.281、0.04 が 0.403）。決まり（1 倍）を満たすかの判定は、scale 1 の run で見る
  - メモリのピーク … インデックス作成のプロセス（pack と gram 索引の作成。`Index.PeakWorkingSetMB`）と、検索のプロセス（語ごとのうち最大。`Search[].PeakWorkingSetMB`）のワーキングセットのピーク。上限は `-MaxIndexPeakMB`・`-MaxSearchPeakMB`（MB。既定 0 は判定しない。`perf.yml` と `measure_compare.ps1` からはまだ渡せない）
    - 値の性質: ピークは OS とランナーの状態で run ごとに揺れる。検索のピークは、語ごとのプロセスで `count` 回続けて検索した後の、そのプロセスの全体のピーク（1 回の検索の値ではない）。入力しながらの検索・プレビュー・取り込み・Excel の流れ読み・書き出しのピークは対象外（それぞれの節に数字だけを出す）
  - 前と後の比べ（`measure_compare.ps1`）では、上限の合否は後の捨ての起動だけで行う（前は数字を出すだけ。組 1 からは同じ置き場を測り直すだけなので、同じ理由が組の数だけ並ばないよう判定しない）。メモリのピークの上限も、判定するのは後の捨ての起動のプロセスのピークだけになる。後が超えた起動は「失敗した起動」に出る。捨ての起動（インデックス作成をした回）の値を、`compare.md` の「大きさとメモリのピーク」の表と `compare.json` の `WarmupLimits` に、データごと・ref ごとに出す（組 1 からはインデックスを作り直さないので、インデックス作成のピークは捨ての起動の値を見る）
- 共有フォルダの条件（`share` が `1` のとき）… 本文インデックスをネットワークの共有に置いた利用者の条件を測る。データを作った後・測る前に 1 回だけ、`tools/perf/new_share.ps1` が作業フォルダ（`<RUNNER_TEMP>\perf`。本文インデックスと gram 索引の置き場を含む）を SMB の共有にし、ホスト名の UNC（`\\<ホスト名>\<共有>`）で届くことを確かめる（CI の実行機の上でなければ、共有を作らずに止める）。IP アドレスの UNC と `\\localhost` は使わない（IP アドレスはインターネットのゾーンになり、`\\localhost` はローカルのパスとして探される）。`measure_perf.ps1 -ShareIndex` に、同じ本文インデックスをその UNC で指したパスを渡す。インデックス作成はローカルだけで行い、ローカルの検索・全件の出力を測った後に、検索（語ごとの新しいプロセス）と全件の出力（`full_export` が `0` でないとき）を、同じ引数で共有の側でもう一度測る。全件の出力の結果のファイルは、どちらもローカルに書く。`defender`・`cold` と組み合わせられる（`cold` なら共有の側の語ごとのプロセスでも、1 回目の前に OS のファイルキャッシュを空にし、冷えていたかを、共有の元のフォルダのボリュームの読みで同じ線で判定する。`tools/perf/volume_io.ps1` の `getVolumeName` が、この PC のホスト名の UNC を共有の元のフォルダのボリュームに読み替える）。`base_ref` があるときは測らない（`0` 以外なら比べの段が警告を出す）。測り終えたら、ジョブの終わりに共有を外す（「共有フォルダを外す」の段。失敗した run でも外す）。共有の側では、検索の司令は用意の空の検索をしない（ネットワークの場所なので `Prewarm.Skipped` が `network`。[検索を速くする仕組み の「用意の空の検索」](../search/speed.md#用意の空の検索)）ので、共有の側の 1 回目は、ローカルの側と違って温まっていない数字になる
  - 冷えた 1 回目の割合: 共有の側は、Defender ありで、数十 MB 以上を読む語で約 2 になった（run 46923808937・46995946959。ローカルは約 1）。Defender なしでは、数十 MB 以上を読む語で約 1.03 だった（run 46995926834。読む量の少ない語は、ローカルと同じく 2〜3）ので、Defender がサーバーの側の開きで、もう一度読んでいるものと見られる（中の仕組みは確かめていない）。Defender ありでは分子が約 2 倍に出るので、線 0.5 で冷えていなかったことを見分ける力は、ローカルより弱い
  - 比べる値: 語ごとに、1 回目と 2 回目の表がそろうまで（`ShownMs`）と数え終わるまで（`TotalMs`）、全件の出力の形式ごとの中央値と 1 回目を、ローカル・共有・比（共有 ÷ ローカル）で並べる。結果は Summary の「共有フォルダの条件」（共有の版）と「共有フォルダ」の節、`result.json` の `Share`（`Words[]` の `HitTotal`・`ShareHitTotal`（検索の総数。1 回目から順に数え終えた最初の回の値。どの回も時間切れなら `-1`）・`ShareTruncated`（共有の側が上限で打ち切ったか）と、`FirstShownMs`・`SecondShownMs`・`FirstTotalMs`・`SecondTotalMs` が `Local`・`Share`・`Ratio` を持つ。`FullExport.Formats[]` の `Ms`（中央値）・`FirstMs` も同じ。`cold` なら `Words[].ShareCold`）・`Run.Share`、`metrics.csv` の `share_search_<shown|total>_<ms|ratio>`（`stat` が `first`・`second`）・`share_full_export_<形式>_<ms|ratio>`・`share_problems`、`share-searches.csv`（共有の側の検索 1 回ごと）。速さに上限・合否は置かない（数字を並べるだけ）
  - 答えの確かめ: 共有の側のヒット件数・検索の総数（`HitTotal`。上限で打ち切った語でもヒット件数は上限でそろうので、総数で比べる。1 回目が時間切れなら 2 回目以降に数え終えた回で比べ、どの回も時間切れ（`-1`）のときと、総数を数えない版は比べない）・全件の出力の総数がローカルと違う、または共有の側の全件の出力が全件を書けなかったときは、結果を書いた後に計測を失敗にする（`Share.Problems`）
  - 共有の側の子のプロセス（検索・全件の出力）が落ちたときは、ほかの子と同じく `measure_perf.ps1` がその場で止まり、ローカルの結果も書かない（共有の側だけを測り直すことは無いので、この形にしている）
  - 効かない範囲: 共有は同じ実行機の中にあるので、ネットワークの遅れと帯域は入らない（SMB とリダイレクターを通る分だけが入る）。本物のファイルサーバーより速く出る側の数字で、共有での目標の判定には使わない。共有の側はローカルの後に測るので、順の影響（`cold` でなければ OS のキャッシュが温まっている）は 1 回の run では切り分けない
- 結果は、ジョブの Summary（表と Mermaid のグラフ）と、artifact `perf-<実行の番号>`（保存期間は 90 日）に出力する。パスやファイル名は出力しない
  - `summary.md` … Summary と同じ内容（「Excel の流れ読み」「Office からの取り込み」「入力しながらの検索」の節を含む）
  - `child-failure-<スクリプト名>.log` … 子の起動（`measure_perf.ps1` が起動する `measure_search.ps1` など、`measure_compare.ps1` が起動する `measure_perf.ps1`）が失敗したときだけ、その子の出力（標準エラーを含む）の全部を、その起動の結果の置き場に残す（`invokeChildScript -failureLog`）
  - `result.json` … すべての数字。形式の版（`Schema`。gram 索引の項目を足した版が 6、冷えた 1 回目（`Search[].Cold`）を足し、`cold` のときに時間の統計を 3 回目以降だけで作るようにした版が 7、`Search[]` の `Packs`・`AllPacks`・`GramUsed` を `PacksAfterNarrow`・`PacksBeforeNarrow`・`Route`・`RouteCounts` に改め、`HitPacks`・読んだバイト数・期待する値との比べ（`Expected`・`ExpectationProblems`・`ExpectationWarnings`・`NarrowRatio`）を足した版が 8、全件の出力（`FullExport`）・共有フォルダ（`Share`・`Run.Share`。`share` が `0` の run と、これを足す前の版 9 の結果には無い（`null`）。無いのは測っていないこと）と、最初の 1 件・最初の 1 画面分（`Run.PageHits`・`Search[]` の `FirstHitMs`・`PageMs`・`FirstFirstHitMs`・`FirstPageMs`・`FirstTotalMs`）を足した版が 9。版 9 には、大きさとメモリの上限（`Limits`）・本文インデックスの合計（`Index.ContentBytes`・`Index.ContentMB`）・gram 索引の合計のバイト（`Index.Gram.Bytes`）も足した。1 回目の要求を司令の用意が済むまで待ってから送るようにし、`Search[].Cold` に `ListMs`・`ReadyMs`、`searches.csv`・`Search[]` の 1 回目の行に `ReadyMs` を足した版が 10）と実行の情報（実行の番号・ref・コミット・scale・日時・ランナーの CPU）を含む
  - `metrics.csv` … 1 行 1 指標の縦長の形（`run_id, date, ref, sha, scale, metric, word, stat, value, unit`）。実行をまたいで数字を貯め、Grafana などで見るときに使う（貯める仕組みはまだ無い）。共有フォルダの条件の値は `share_` で始まる（上の「共有フォルダの条件」）
  - `searches.csv`（検索 1 回ごと）・`typing.csv`（入力しながらの検索、1 回の入力ごと）・`resource-xlsx.csv`・`resource-ingest.csv`・`resource-index.csv`・`resource-search.csv`・`resource-typing.csv`（リソースの記録）
  - `share-searches.csv`（共有の側の検索 1 回ごと。`searches.csv` と同じ列）・`share.json`・`share.md`（共有の条件。SMB の版）… `share` が `1` のときだけ
- ランナー（4 コア）は手元の PC と条件が違う。Defender の状態（リアルタイム保護の有無・利用者の PC の既定に近いか・作業フォルダが除外に入っているか。「有効（既定に近い・作業フォルダの除外なし）」が Defender ありの条件）は、結果の「環境」と `result.json` の `Run.DefenderRealtime`・`Run.DefenderLikeDefault`・`Run.DefenderWorkExcluded`（設定と除外の一覧を読むのは CI の実行機の上だけ。手元では `null`）に、前と後の比べでは `compare.json` の `Defender`・`DefenderBySide`・`DefenderMatch` と「前と後の比べ」の節に出力する。前と後で違えば失敗にする。比べるときは、同じワークフローで測った数字どうしで比べる。同じ条件でも、本文インデックスの作成の時間は 5 割ほどぶれることがある
- 手元でも同じ計測スクリプトで測れる（`.\tools\measure_perf.ps1 -Index <TSV のフォルダ> -Work <作業フォルダ> -Words <words.tsv> -Typing <入力の回数>`）。渡した TSV は本文インデックスに変換され、元の TSV は削除される

### 冷えた 1 回目の線

線（`-ColdMinRatio` の既定）は 0.5。読む量がいちばん小さい語（`0 件`）とほかの語で、空にした直後（1 回目）と温まった後（2・3 回目）を、3 本の run で測って決めた（`count` 3。割合 = ボリュームが読んだ量 ÷ プロセスが読んだ量）。

| run | 条件 | 1 回目（空にした直後）の割合 | 2・3 回目（温まった後）の割合 |
|---|---|---|---|
| [46559552017](https://github.com/hsgwa/tebunko/actions/runs/46559552017) | scale 0.1・Defender なし・EPYC 9V74 | `0 件` 85.86・`まれ` 4.66・大量 1.03・正規表現 1.03・正規表現（文字あり）4.64 | どの語も 0.00 |
| [46559627750](https://github.com/hsgwa/tebunko/actions/runs/46559627750) | scale 0.1・Defender あり・EPYC 7763 | `0 件` 758.62・`まれ` 8.18・大量 1.08・正規表現 1.08・正規表現（文字あり）5.15 | ほとんど 0.00。ただし `0 件` の 2 回目 8.42、`まれ` 0.11、大量・正規表現の 3 回目は 58,504・3,072（プロセスが読んだのが 48〜60 バイトで、Defender の読みが分子に入った） |
| [46559570426](https://github.com/hsgwa/tebunko/actions/runs/46559570426) | scale 1・Defender あり・EPYC 9V74 | `0 件` 96.22・`まれ` 1.59・大量 1.00・正規表現 1.00・正規表現（文字あり）1.64 | どの語も 0.00（大量・正規表現は 2 回目以降も約 1GB を読むが、OS のキャッシュから返るのでボリュームは 0） |

- 空にした直後は、プロセスが読んだ分がすべてディスクから来るので、割合は 1 以上になる（いちばん小さかったのは 1.00）。ボリュームの側には、gram 索引を地図（MemoryMappedFile）で読んだ分・スクリプトの読み込み・Defender の読みも入るので、読む量の小さい語ほど 1 を大きく超える。
- 温まった後は 0 に近い。1 と 0 の間の 0.5 を線にした。
- 限界: プロセスが読む量が数十 KB 以下の回（`0 件` の語や、検索のキャッシュから答えた回）は、Defender やほかのプロセスの読みだけで割合が 1 を大きく超えることがある（上の 8.42 など）。そのため、`0 件` の語では、キャッシュを空にし損ねても線では見つけられない。空にし損ねを見つけるのは、1 回目に 1 MB 以上を読む語（`まれ`・大量など）の割合になる。

### 同じ ref どうしの比べの幅

同じ ref を `base_ref` と `ref` に渡して（scale 0.1・count 3・rounds 4・cold 1・defender 1）、同じ機械の中の揺れを 2 本の run で測った。

| run | 条件 | 温まった 3 回目以降（7 語の比の範囲） | 冷えた 1 回目（7 語の比の範囲） |
|---|---|---|---|
| [46586883807](https://github.com/hsgwa/tebunko/actions/runs/46586883807) | 捨ての起動あり。「外れ」の組なし | 0.953〜1.042 | 0.977〜1.030 |
| [46618186472](https://github.com/hsgwa/tebunko/actions/runs/46618186472) | 捨ての起動の後に読みが落ち着くまで待つ版（6 秒待った）。EPYC 9V74 | 0.916〜1.089 | 0.846〜1.062 |

- 目安: 同じ条件（scale 0.1・rounds 4）の前と後の比べでは、温まった値で比が 0.91〜1.09、冷えた 1 回目で 0.85〜1.07 の中に入る差は、揺れの中として読まない。これは 2 本の run の値から出した、読まない差の下限の目安で、本当の揺れはこれより広いことがある（run を重ねて広げる）。100 ms に満たない語（`0 件`・`まれ` など）と、冷えた 1 回目の 2 秒ほどの語は、揺れの割合が大きい
- rounds 2 では組ごとの値の中央値が 2 つの平均になり、1 つの外れで動くので、この幅は使えない（判断に使う比べは rounds 4 以上）
- 幅は run の CPU の型・scale で変わりうる。目標の判定に使う比べ（scale 1）は、同じ ref の比べも scale 1 で流して幅を確かめる

## 取り込みの計測（手元の Windows。Excel・Word・PowerPoint が入った機械で）

```
.\tools\perf\new_ingest_data.ps1 -Dest C:\perf\office -Docx 50 -Pptx 50
.\tools\measure_perf.ps1 -Office C:\perf\office -Work C:\perf\work -Repeat 1
```

- データ（`new_ingest_data.ps1`）… .docx・.pptx（`-Docx`・`-Pptx`。既定 200）、.doc・.ppt（`-Doc`・`-Ppt`。既定 0）はテストデータの複製、.xlsx（`-Xlsx`。既定 0）は tebunko-perfdata の `new_books.ps1` で作ったブック（`-Books`）の先頭の数冊。50 ファイルごとにフォルダを分ける（フォルダごとの本文インデックスの書き出しも一緒に測るため）。同じ引数からは同じ構成・同じ中身になる。Excel は .xlsx、Word は .doc、PowerPoint は .ppt を読むので、使う Office はデータにある種類で決まる
- 測り方（`tools/perf/measure_ingest.ps1`）… `-Repeat` 回（既定 3）、1 回ごとに新しいプロセス・空のワークスペースで流す（Office の起動を含む、初めての取り込みの時間）。測る tebunko の `scripts` を作業フォルダに写して `setting.config` を書くので、利用者の設定・既定のワークスペース・リポジトリの `setting.config` には触らない。取り込みは起動口 `indexer.ps1 -Channel` で動かし、記録のスレッドが受け渡しの口の `Progress.Phase` を読んで、段階（クロール・確認・取り込み・仕上げ）ごとの時間とリソースを出す。1 ファイルあたりの ms は、取り込みの段階の秒 ÷ ファイル数
- 成功・失敗は、ワークスペースの `store\ingest_status.tsv` を計測の側で読んで数える（同じ相対パスは最後の行の状態）。成功 + 失敗がファイル数と合わなければ、終了コードが 0 でなければ、取り込みの段階が読めなかったとき・知らない段階の名前が来たときは、計測を失敗にする。失敗したファイルがあれば `summary.md` に書く
- 段階ごと・種類ごとの時間は、取り込みの終わりに受け渡しの口の `StageTimings` に入り、`measure_ingest.ps1` の JSON の `Stages`（秒。起動・クロール・取り込み・仕上げのまとめ・gram 索引・その他・全体と、内訳のうちまとめ・結果待ち（`IngestWait`。司令が取り込みのワーカーの結果を待った時間））と `Kinds`（種類ごとの件数・抽出・コピー・置き場への移しの秒・1 件の平均 ms）になる。同じ内容がインデックス作成ログにも出る（[警告・お知らせ](../indexing/log-warnings.md)）。`Progress.Phase` から出す段階の秒とは別の測り方で、全体との差が小さいかを見る確かめに使える。`StageTimings` が無い版では `null`
- リソースの表が測るのは、計測の PowerShell のプロセスだけ。EXCEL・WINWORD・POWERPNT のプロセスは含まない（「PC の CPU」には含む）
- Office を使う取り込み（.xlsx・.doc・.ppt）の時間に固定の上限を付けた合否のテストは無い。Office の時間は機械・Defender・Office の版で大きく揺れるので、比べるのは同じ機械・同じ日・同じ引数で続けて測った数字どうしにする（Office の版は結果の実行の情報に出す）。比べ方は下の「Office を使う形式の比べ方」。Office を使わずに読む .docx・.pptx は、`perf-check.yml` が固定の上限と比べる

## 計測の口（取り込みの計測が頼るもの）

取り込みのコードを書き直すときは、この口を変えない。変えるときは、先に計測（`measure_ingest.ps1`）を直し、変える前の版を測り直してから比べる。

| 口 | 中身 |
|---|---|
| 起動口 | `scripts\tebunko\indexer.ps1 -Channel <口>`。終了コード 0 = 完了 |
| 読み込み口 | `scripts\tebunko\lib.ps1`（`resolveTebunkoLib` が頼っている）の `newIndexerChannel`（引数 `retryFailed`・`confirmTargets`・`workers`） |
| Excel の流れ読み | `scripts\tebunko\indexer\indexer_lib.ps1`（`lib.ps1` も読み込む）が読み込む `readXlsxObjectUnits`（引数 `path`・`failures`・`sizeFailures`）。無い版は `xlsx` を渡すと失敗する。`readWorkbookObjectUnits`（同じ引数）があればそれを使う |
| 受け渡しの口 | `Progress.Phase` と、その値 `クロール`・`確認`・`取り込み`・`仕上げ`。`StageTimings`（`@{ Stages; Kinds }`。段階ごと・種類ごとの時間。無い版は `$null` として扱う） |
| 設定 | `setting.config` がツールのフォルダにあること。キー `targetFolders`（`@{ name; path; enabled }` の配列）・`workspaceFolder`・`ingestThreads` |
| 取り込み一覧 | ワークスペースの `store\ingest_status.tsv`。見出しの `相対パス`・`状態`。状態の値 `済`・`失敗` |
| 取り込んだ結果 | 最後の回のワークスペース（`<作業フォルダ>\ingest\ws`。`measure_ingest.ps1` は次の回の始めまで消さない）の下に、本文インデックスのファイル `content_index.*.tsv`（[インデックスのファイルの形](../index-data/format.md#配置命名規則)の形。サブフォルダの下にもできる）があること。取り込みの回帰テスト（`perf_ingest.Tests.ps1`）が、数と合計の大きさを数える |


## 処理の記録（trace）と、起動から最初の検索までの計測

処理のどこにどれぐらい時間がかかったかを、区分ごとに入り切りできる形で記録する口。普段は何もしない（環境変数 `TEBUNKO_TRACE` が無ければ、控えもファイルも作らない）。速さの直しの前に、まず「どこに時間がかかっているか」を実測で見るために使う。

| 項目 | 中身 |
|---|---|
| 口 | `scripts/shared/core/trace.ps1`（`initTrace`・`testTrace`・`markTrace`・`writeTrace`）。ツールを知らない。書けなくても例外を出さない |
| 入り切り | 環境変数 `TEBUNKO_TRACE` に区分名をカンマで並べる（例 `startup,search`。`*` で全部。空・未設定なら全部切り）。読むのは `gui.ps1` の先頭の 1 か所だけ。検索の司令のスレッドには、`SearchService` が同じ指定と同じ起点を渡す |
| 経過の起点 | 画面のプロセスの起動時刻。スレッドの間で同じ起点を使うので、画面と司令のスレッドの記録を並べて読める |
| 出力先 | ワークスペースの `trace\<プロセスの起動日時>_<PID>_<スレッドの番号>.tsv`。列は 時刻・経過ミリ秒・区分・名前・スレッド。ネットワークのワークスペースには書かない。スレッドごとに別のファイルなので、混ざらない。ワークスペースを移すときには移さない（診断用） |
| 書く時 | 区分ごとに、1 回の区間が終わった時にまとめて 1 回（下の表）。`startup` は最初の検索の 1 回だけ（`-Once`） |
| 区切りを入れるときの注意 | `GetNewClosure()` したスクリプトブロック（`startWorkspaceMove` の終わりの処理など）の中からは、関数を名前で呼べない（`markTrace` も同じ）。区切りは、そのコールバックが呼ぶ関数（`finishWorkspaceMove` など）の中に置く |
| 入れない所 | インデクサ（別プロセス）。インデクサの中の段階ごとの時間は、取り込みの段階のログ（`IngestTiming`）にある |

### 区分と入れ所

| 区分 | 区間（始まり → 区切り → 終わり） | 書く時 |
|---|---|---|
| `startup` | 下の区切り 1〜11 | `finishSearch`（最初の 1 回） |
| `search` | 画面: 送り（`startSearch`）→ 取り出し終わり・flush の終わり（`afterPumpSearch`。`pumpSearch` の 1 回ごと、表へ反映する見出しがあった回だけ。名前に、反映を待つ見出しの数・ヒットの数を付ける）→ 最初の行（`afterPumpSearch`）→ 総数（`finishSearch`）。司令のスレッド: 受け取り → gram 索引で絞り終え → ファイルの列挙の終わり → `searchContentIndex` の終わり → 終わり（`narrow`・`cancelled`・`error`・`done` を名前に付ける） | 画面は `finishSearch`、司令は `invokeSearchRequest` の終わり |
| `preview` | 行を選ぶ（`showDetail`）→ 本文が入る（`applyDetail`）。続きを読む: `startReadMore` → `applyReadMore` | `applyDetail`・`applyReadMore` の終わり |
| `archive` | 始め（`startIndexArchiveJob`。名前に エクスポート／インポート が付く。ダイアログの前の準備の仕事〈大きさを数える・目録を読む〉と本番の仕事の 2 回通るので、記録も 2 組出る）→ 最初の進み具合（`updateImportProgress`。進み具合が 0 でなくなった最初の 1 回）→ 裏の仕事の終わり → 一覧・ツリーの読み直しの終わり | 読み直しの終わり（失敗のときは裏の仕事の終わり） |
| `workspace` | 移動の始め（`startWorkspaceMove`）→ 裏の移動の終わり（`finishWorkspaceMove` の始め）→ 画面の読み直しの終わり（`finishWorkspaceMove`） | `finishWorkspaceMove` の終わり |
| `index` | 開始の押下（`startIndexing`）→ 確認の画面を閉じる（`confirmIndexingTargets`）→ インデクサのプロセスを起動（`continueStartIndexing`）→ 最初の進み具合（`updateIndexingProgress`）→ 終わりを受ける（`finishIndexing` の始め）→ 一覧・ツリーの読み直しの終わり | `finishIndexing` の終わり |
| `result` | 結果の表とコピー。並べ替え（`applySort`: 始め → 鍵と行を作り終え → `sortGroupOrder` の終わり → `resetShownRows` の終わり → 終わり）。表の作り直し（`rebuildResults`: 始め → 行と続きの行を作り終え → `getResultItems` の終わり → 終わり）。表の入れ替え（`setResultItems`: 始め → 印を付け終え → ObservableCollection を作り終え → ItemsSource を入れ終え →〈選び直すときだけ〉ScrollIntoView の前 → 終わり。終わりの名前に ScrollIntoView を呼んだか）。見出しの開閉（`toggleFileGroup`）・続きの行（`showMoreGroupRows`）・すべて開く／折りたたむ（`setAllFileGroupsExpanded`）・検索の終わり（`finishResults`。この 2 つのあとに、表の描画 `traceResultDrawn`: 並べて描き終え → 手が空いた。名前にごみ集めの回数）・出力の準備（`getExportHits`）・選んだ行を集める（`getSelectedRows`）・コピー（`copySelectedRows`）の始め → 境目 → 終わり | 操作の終わり（`applySort`・`toggleFileGroup`・`showMoreGroupRows`・`setAllFileGroupsExpanded`・`finishResults`・`copySelectedRows`・`startExport`）に `writeResultTrace` で 1 回 |
| `target` | ツリーの全選択（`setAllIndexChecked`: 始め → 印を付け終え → `saveSearchExcludes` の終わり → 終わり）。一覧の見出しの全選択（`toggleAllIndexRows`: 始め → 印を付け終え → 終わり） | それぞれの終わり（ツリーは［検索］の画面、一覧はインデックス管理の画面にあり、画面どうしは呼び合わないので、書く所は 2 か所） |
| `export` | 司令のスレッド: 受け取り（`invokeSearchExportTraced`。名前に形式）→ 表の分を書き終え（`writeSearchExportBody`。名前に件数と範囲）→ 終わり（名前に結果と件数）。画面のスレッドの準備（`getExportHits`）は `result` に入る | 司令は `invokeSearchExportTraced` の終わり |

区切りは処理の境目にだけ置き、見出しごと・行ごとのループの中には置かない（区分が切りのときの呼び出しの費用で値がゆがむため）。名前の括弧の中には件数（見出しの数・項目の数・行の数・続きの行の有無・ScrollIntoView の有無）を入れる。集計するときは、括弧の前までを区切りの名前として読む。

入れ所は `tests/meta/trace_points.Tests.ps1` が確かめる（関数を移す・名前を変えるときは、その表も直す）。

### 起動から最初の検索までの区切り（`startup`）

| 区切り | 区間の終点 | 取る所 |
|---|---|---|
| 1 | PowerShell の起動（プロセスの開始 → `gui.ps1` の先頭） | `gui.ps1` |
| 2 | WPF の読み込みと起動中の表示（`stepSplash 5`） | `stepSplash` |
| 3 | `shared.ps1`・`settings.ps1`・`lib.ps1` ほかの読み込み（`stepSplash 50`） | `stepSplash` |
| 4 | 多重起動の判定・ワークスペース・XAML と部品の読み込み（→ `Loaded`） | `window_events.ps1` |
| 5 | 窓が出る（`Loaded` → `ContentRendered`） | `window_events.ps1` |
| 6 | 起動時の読み込みの画面のスレッドの分（`loadStartupData` の終わり） | `startup.ps1` |
| 7 | 裏の列に出したインデックスのツリーが画面に入る | `applyIndexTreeData` |
| 8 | 検索の司令のスレッドの用意が済む（画面と並んで進むので、他の区間とは重ねて読む） | `markSearchSentTrace` |
| 9 | 検索の送り | `markSearchSentTrace` |
| 10 | 表に最初の行が出る | `pumpSearch` |
| 11 | 総数が決まる | `finishSearch` |
| 12 | 送りまでに、窓が入力を受け付けなかった最長の時間（外から測る） | `measure_startup.ps1` |

### 測り方（手元の Windows）

```
.\tools\perf\measure_startup.ps1 -Workspace <インデックス入りのワークスペース> -Words "語1","語2" -Count 5 -Out <結果のファイル>
.\tools\perf\read_trace.ps1 -Dir <ワークスペース>\trace -Category preview
```

- `measure_startup.ps1` は、ツール（`scripts\`）を一時フォルダに写し、`-Workspace` を指す設定ファイルを置いて、`TEBUNKO_TRACE=startup,search` で画面を起動する（語ごとに、1 回目は温めとして別に出し、あと `-Count` 回）。窓が出たら UI オートメーションで語を入れて検索を押し、記録に `startup` の行が書かれたら閉じる。起こしたプロセスの PID だけを閉じる・止める（名前で探して止めない）。記録は `-Workspace` の `trace\` に書かれ、読んだあとにその回の分を消す。
- 起動は `tebunko.bat` と同じ呼び出しの形（`powershell.exe -Command "& gui.ps1"`）。`tebunko.bat` は子のプロセスを `start` で切り離すため、PID を控えられない。
- 表は区間の長さ（終点 - 始まり）と経過（起点から）の、中央値と最大。区間の始まりは表の中の前の区切り（8 は `stepSplash 50`）。外から測った「起動 → 記録が書かれる」と区切り 11 の経過の差も添える。
- `read_trace.ps1` はどの区分の記録にも使える（`-Category`）。区切りの定義を渡さないときは、記録に出てきた名前を経過の中央値の順に並べる。
- 検索の中の内訳（読み込みと照合）は、`measure_search.ps1` の `LoadMs`・`ListMs`・`MatchMs` で補う。
- 速さの計測は、手元でなく CI（`perf.yml`）で行うのが基本。この計測は、直す所を決めるための一度きりの切り分けで、`perf.yml` には入れていない。

## 性能の目標の測り方

性能の目標（G1〜G4）と、その測る条件・判定のしかたは [性能の目標](../structure/performance.md) にある（そこを正とする）。ここには、その条件を perf.yml でどう作り、どの数字で判定するかだけを書く。性能は CI で、同じ run の中の数字で測る。

| 目標 | perf.yml の入力 | 判定に使う数字 |
|---|---|---|
| 共通 | `scale` 1・`defender` 1。G2 のほかは `cold` 1 | 実行機の CPU の型（Summary の「環境」・`result.json` の `Run.Cpu`）が AMD EPYC 7763 の run の数字。ほかの型の run は「目標の判定には使わない」と出る（上の「CPU の型」） |
| G1 | `count`・`words`（測る語を絞るとき） | 語ごとの冷えた 1 回目。索引で絞れる語は表がそろうまで（1 回目の `ShownMs`）、1 画面分で判定する語は最初の 1 画面分（`FirstPageMs`。`measure_perf.ps1 -PageHits` の件数まで）、目標の外の語は最初の 1 件（`FirstFirstHitMs`。今の版より遅くしないことの比べ）。上の「最初の 1 件・最初の 1 画面分（G1）」 |
| G2 | `full_export` | 全件の出力の、形式（CSV・TSV）ごとの中央値（温まった状態）。上の「全件の出力（G2）」 |
| G3 | `books`（標本の冊数。`,` で並べると冊数ごと） | 今の `books` は、今の製品の .docx の参考の見積もり（Defender なし・冷えていない・1 回。上の「標本から全体への見積もり」）で、判定の数字ではない。G3 の判定の形（C# の読み手・.xlsx・Defender あり・5 組）は、まだ perf.yml に無い（下の「これからの形」）。試作の数字は、試作（PoC #362）の形で測った |
| G4 | `base_ref` に 0a647f62 を渡し、`rounds` 4 以上 | 前と後の比べの比（`compare.json`）。同じ run の中で 0a647f62 を測り直した値と比べる（上の「前と後の比べ」）。今比べられるのは検索だけ。出力・作成の比べと DLL の有無の切り替えは、下の「これからの形」 |

判定の手順:

1. 上の入力で perf.yml を流す。
2. 実行機の CPU の型が AMD EPYC 7763 か確かめる。違えば参考にし、判定の数字にしない（流し直す）。
3. 5 組の中央値を、[性能の目標](../structure/performance.md) の目標と比べる。G3 は、判定の形が perf.yml に入るまで、この手順の対象外にする。2 つの形の比べでは、差が同点の線（[性能の目標 の「測る条件」](../structure/performance.md#測る条件)）の中なら同点と読む。scale 1 の比べは、同じ ref どうしの比べも scale 1 で流して、揺れの幅を確かめる（上の「同じ ref どうしの比べの幅」）。
4. 結果は、PR の本文に run の番号・CPU の型・条件と一緒に書く。

## これからの形（検討中）

ここは、メンテナが 2026-11-30〜12-03 に決めたが、まだコードに入っていない形である（検討中。まだコードに無い）。入れる PR で上の節へ移し、この節を消す。入ると、上の perf.yml の計測に、性能の目標の測り方（一から作る時間・DLL の有無）が加わる。冷えた 1 回目と全件の出力は、上の perf.yml の節で測るようになった。

- 1 画面分の件数（`measure_perf.ps1 -PageHits`）の既定を、50 から 12 にする。
- メモリのピークの上限（`-MaxIndexPeakMB`・`-MaxSearchPeakMB`）は、インデックス作成と検索で別の値にする。今の製品の scale 1 の実測（インデックス作成 515.9 MB・検索 968.8 MB。run 46772613225。参考。Xeon 8573C・Defender なし・温まった状態。インデックス作成は取り込みを除く後半の処理）に余裕を足して決める（2026-12-03）。値は、索引の形を入れる PR で、新しい形の実測と合わせて決める。
- 取り込みの標本から全体への見積もりの揺れの扱いは、G3（[性能の目標](../structure/performance.md#g3-インデックスを一から作る)）に従う。

試作（PoC）で測った、今の実測と目標の差は [性能の目標 の「今の実測と目標の差」](../structure/performance.md#今の実測と目標の差) にある。
