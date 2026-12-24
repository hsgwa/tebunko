# ［設定］タブ

細かい仕様は [［設定］タブ](../settings-tab.md) にある。写真の中で利用者のフォルダのパスが出る部分は、塗りつぶして `C:\Users\test\...` と描き直している（[撮り方](index.md#撮り方と撮り直し方)）。

## 目的

インデックス・取り込み一覧・ログを置く場所（ワークスペース）を確かめ、変える。設定ファイルの場所も見られる。

## 部品と並び

- カード「インデックス設定」（見出しの帯と行）から始める（題「設定」と説明は置かない）。
- 「ワークスペース」の行（カード「インデックス設定」の中。見出しの帯の下、行の間に線）。今の場所、既定の場所の説明、［変更…］［既定に戻す］、変え方の注意。
- 「設定ファイル」の行（同じカードの中）。設定ファイルの場所と、置き場所の説明。
- カード「検索結果」の「検索結果の件数の上限」の行。［制限あり］（数の欄と「件」）と［制限なし］、入力が正しくないときの理由（欄の直下。場所は常に空けてある）、範囲と既定、重さの注意。

## 状態と遷移

```mermaid
stateDiagram-v2
    state "settings-tab/normal" as normal
    state "settings-tab/limit-none" as limitnone
    state "settings-tab/limit-error" as limiterror
    state "settings-tab/running-warning" as running
    state "settings-tab/empty-confirm" as empty
    state "settings-tab/nonempty-confirm" as nonempty
    state "settings-tab/index-confirm" as index
    state "settings-tab/invalid-warning" as invalid
    state "settings-tab/text-open" as textext
    state "settings-tab/text-open-editor" as textexteditor
    state "settings-tab/editor-selected" as editorselected
    normal --> textext: テキストファイルの［変更…］
    textext --> normal: ［キャンセル］
    normal --> textexteditor: エディタを選んである状態でテキストファイルの［変更…］
    textexteditor --> editorselected: ［OK］
    editorselected --> normal: ［メモ帳に戻す］
    normal --> limitnone: 件数の上限で［制限なし］を選ぶ
    limitnone --> normal: ［制限あり］を選ぶ
    normal --> limiterror: 件数の上限に正しくない値を入れて Enter
    limiterror --> normal: Esc
    normal --> running: 作成中に［変更…］（21）
    running --> normal: ［OK］
    normal --> empty: 空のフォルダを選ぶ（31）
    normal --> nonempty: 空でないフォルダを選ぶ（32）
    normal --> index: インデックスのあるフォルダを選ぶ（33）
    normal --> invalid: 使えないフォルダを選ぶ（34）
    empty --> normal: ［移動する］または［キャンセル］
    nonempty --> normal: 選択またはキャンセル
    index --> normal: 選択またはキャンセル
    invalid --> normal: ［OK］
```

［既定に戻す］の確認（35）と OS のフォルダ選択（30）は、写真に撮らない（[撮らないもの](index.md#撮らないもの)）。
状態の判定と画面の更新は[状態の判定と操作の流れ](../state-flow.md)、メッセージの一覧は[メッセージ一覧](../messages.md)にあり、ここには書き写さない。
## 表示する文言

| 状態 | 文言 |
|---|---|
| 普通 | 「ワークスペース」「インデックスとログの保存先。…」、［変更…］［既定に戻す］。「設定ファイル」「ツールのフォルダに置いています。」。「検索結果の件数の上限」［制限あり］［制限なし］ |
| 作成中の［変更…］ | 「更新中はワークスペースを変えられません。更新が終わるまでお待ちください（［中止］で止められます）。」 |
| 空のフォルダ | 「インデックスとログを「<フォルダ>」へ移動します。」「移動中は、検索とインデックスの更新はできません。」、［移動する］［キャンセル］（［既定に戻す］からは［戻す］） |
| 空でないフォルダ | 「選んだフォルダは空ではありません。ワークスペースには空のフォルダを選んでください」。選択肢は「中に「workspace」を作って使う」「このフォルダのまま使う」、［キャンセル］ |
| インデックスのあるフォルダ | 「「<フォルダ>」には、すでにインデックスがあります。」、［今のインデックスを移動する］［そのフォルダのインデックスを使う］［キャンセル］ |
| 使えないフォルダ | 「…は今のインデックスのフォルダの中です。インデックスの外のフォルダを選んでください。」、［OK］ |

## 写真

### settings-tab/normal（既定でないワークスペース。遷移 7）

![既定でないワークスペース](../../../images/screens/settings-tab/normal.png)

### settings-tab/text-open（テキストの開き方のダイアログ）

![テキストの開き方のダイアログ](../../../images/screens/settings-tab/text-open.png)

### settings-tab/text-open-editor（テキストの開き方のダイアログ。エディタを選んである）

![テキストの開き方のダイアログ（エディタを選んである）](../../../images/screens/settings-tab/text-open-editor.png)

### settings-tab/editor-selected（［設定］。エディタを選んである）

![エディタを選んである［設定］](../../../images/screens/settings-tab/editor-selected.png)

### settings-tab/limit-none（件数の上限が［制限なし］）

![件数の上限が［制限なし］](../../../images/screens/settings-tab/limit-none.png)

### settings-tab/limit-error（件数の上限の入力が正しくない）

![件数の上限の入力が正しくない](../../../images/screens/settings-tab/limit-error.png)

### settings-tab/running-warning（作成中に［変更…］。遷移 21）

![作成中に［変更…］](../../../images/screens/settings-tab/running-warning.png)

### settings-tab/empty-confirm（空のフォルダを選んだときの確認。遷移 31）

![空のフォルダを選んだときの確認](../../../images/screens/settings-tab/empty-confirm.png)

### settings-tab/nonempty-confirm（空でないフォルダを選んだときの確認。遷移 32）

![空でないフォルダを選んだときの確認](../../../images/screens/settings-tab/nonempty-confirm.png)

### settings-tab/index-confirm（インデックスのあるフォルダを選んだときの確認。遷移 33）

![インデックスのあるフォルダを選んだときの確認](../../../images/screens/settings-tab/index-confirm.png)

### settings-tab/invalid-warning（使えないフォルダを選んだときの警告。遷移 34）

![使えないフォルダを選んだときの警告](../../../images/screens/settings-tab/invalid-warning.png)
