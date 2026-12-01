## 文法マニュアル

---

### 1. 基本構造とコメント

* **実行方法**: コマンドライン引数にスクリプトファイルのパスを指定して起動します（例: `vbvb.exe main.txt`）。


* **行単位の記述**: 1行につき1文を記述します。


* **空行とコメント**: 空行は無視されます。先頭がシングルクォーテーション `'` で始まる行はコメントとして扱われます。


* **大文字・小文字の区別**: キーワード、変数名、サブルーチン名、コントロール名、プロパティ名、組み込み関数名はすべて大文字・小文字を区別しません。



```vb
' これはコメント行です
Dim count = 10

```

---

### 2. データ型とリテラル

| 型 | 記述例 | 説明 |
| --- | --- | --- |
| **数値** | `42`, `-3.14` | 内部的には倍精度浮動小数点数（`Double`）として評価されます。 |
| **文字列** | `"Hello"` | ダブルクォーテーション `"` で囲みます（文字列内の `""` エスケープには非対応）。 |
| **真偽値** | `True`, `False` | 条件式やコントロールの `Visible` 等で使用します。 |
| **1次元配列** | `Dim arr(5)` | 下限・上限インデックスを持つ動的リサイズ可能な配列です。 |

---

### 3. 変数と配列

#### 変数の宣言・代入

`Dim` による宣言、または変数への直接代入で変数を作成できます。スコープはスクリプト全体で共有（グローバル）です（`Sub` の仮引数のみ呼び出し中にローカル退避されます）。

```vb
Dim a              ' 初期値 Nothing で宣言
Dim msg = "開始"   ' 初期値付きで宣言
x = 100            ' Dim なしの直接代入も可能

```

#### 1次元配列の宣言・操作・サイズ変更

添字は `0` 始まり（上限のみ指定）または `下限 To 上限` で指定します。

```vb
Dim items(4)           ' インデックス 0 ～ 4（要素数 5）
Dim scores(1 To 10)    ' インデックス 1 ～ 10（要素数 10）
Dim emptyArr()         ' 要素数 0 の空配列（0 To -1）

items(0) = "Apple"
scores(1) = 95

' サイズ変更（既存範囲のデータは保持）
ReDim items(9)         ' 0 ～ 9 に拡張
ReDim scores(0 To 15)  ' 下限・上限を指定してリサイズ

```

---

### 4. 演算子

優先順位の高い順に以下の演算子が利用できます。

1. **括弧**: `( ... )`


2. **乗算・除算**: `*`, `/`${}_{}$


3. **加算・減算・文字列連結**: `+`, `-`, `&`


* `&` は両辺を文字列に変換して連結します。


* `+` は片方が文字列の場合は文字列連結、両方数値の場合は数値加算になります。




4. **比較演算子**: `=`, `<>`, `<`, `>`, `<=`, `>=`（両辺が数値変換可能なら数値比較、それ以外は文字列比較）



---

### 5. 制御構文

#### 条件分岐 (`If ... Then ... Else ... End If`)

単一行 `If` は非対応のため、必ず複数行ブロックで記述します（ネスト対応）。

```vb
If score >= 80 Then
    Result.Text = "合格"
Else
    Result.Text = "不合格"
End If

```

#### 反復処理 (`For ... To ... [Step ...] ... Next`)

指定した変数でループを実行します（ネスト対応）。`Step` 省略時は `1` ずつ増加します。

```vb
For i = 1 To 5
    MsgBox("カウント: " & i)
Next

For i = 10 To 0 Step -2
    MsgBox("カウントダウン: " & i)
Next

```

#### 終了・復帰 (`Exit` / `Return`)

* **`Exit`**: フォームを閉じ、スクリプト全体の実行を直ちに終了します。


* **`Return`**: 現在実行中の `Sub` を抜けて呼び出し元へ戻ります（トップレベルで実行した場合はスクリプト全体の実行を終了します）。



---

### 6. サブルーチン (`Sub ... End Sub`)

処理をまとめて名前を付け、スクリプト内やボタンのクリックイベントから呼び出せます。引数の定義・受け渡しに対応しています。

```vb
Sub Greet(userName, count)
    If count <= 0 Then
        Return
    End If
    MsgBox("こんにちは、" & userName & " さん")
End Sub

' 呼び出し方法（Call 付き・なし両対応）
Call Greet("田中", 1)
Greet("鈴木", 2)

' 引数なし Sub の場合は括弧省略も可能
Sub SayHello
    MsgBox("Hello")
End Sub

Call SayHello
SayHello

```

---

### 7. GUI フォーム定義（JSON）と操作

#### フォームの読み込み

JSONファイルからフォームを生成して表示します。第2引数 `formname` を省略した場合は JSON 内の先頭フォームが選択されます。別のフォームを読み込むと、前のフォームは自動的に閉じられます。

```vb
Form("ui.json")                 ' 先頭のフォームを表示
Form("ui.json", "SubForm")      ' 指定した名前のフォームを表示
Form = "ui.json"                ' 代入構文もサポート

```

#### JSON ファイルの書式

ルートオブジェクトのキーがフォーム名になります。

```json
{
  "MainForm": {
    "Text": "サンプルアプリ",
    "Size": "400, 260",
    "BackColor": "#F5F5F5",
    "Object": {
      "TitleLabel": {
        "Type": "Label",
        "Text": "名前を入力してください",
        "Location": "20, 20",
        "FontSize": 12,
        "ForeColor": "Navy"
      },
      "NameBox": {
        "Type": "TextBox",
        "Text": "",
        "Location": "20, 50",
        "Size": "250, 25"
      },
      "LogBox": {
        "Type": "TextBox",
        "Location": "20, 130",
        "Size": "350, 100",
        "Multiline": true,
        "WordWrap": true,
        "ScrollBars": "Vertical"
      },
      "RunButton": {
        "Type": "Button",
        "Text": "実行",
        "Location": "280, 48",
        "Size": "90, 28",
        "Sub": "OnRunClick"
      }
    }
  }
}

```

#### 対応コントロールとプロパティ

| コントロール `Type` | 主なJSON指定項目・スクリプト操作可能プロパティ |
| --- | --- |
| **フォーム共通** | `Text`（タイトル）, `Size`（`"幅, 高さ"`）, `BackColor`

 |
| **`Label`** | `Text`, `Location`（`"X, Y"`）, `Size`（省略時 `AutoSize = True`）, `FontSize`, `ForeColor`, `BackColor`, `Visible`

 |
| **`TextBox`** | `Text`, `Location`, `Size`, `Multiline`（`True`/`False`）, `WordWrap`, `ScrollBars`（`None`/`Horizontal`/`Vertical`/`Both`）, `FontSize`, `ForeColor`, `BackColor`, `Visible`

 |
| **`Button`** | `Text`, `Location`, `Size`, `Sub`（クリック時に呼び出す `Sub` 名）, `FontSize`, `ForeColor`, `BackColor`, `Visible`

 |

* **色指定 (`ForeColor` / `BackColor`) の形式**:
* 16進数: `"#RRGGBB"`, `"#AARRGGBB"`, `"0xRRGGBB"`


* RGB(A)カンマ区切り: `"255, 128, 0"`, `"255, 128, 0, 255"`


* 色名: `"Red"`, `"Blue"`, `"DarkGray"`, `"Transparent"` など




* **スクリプトからの読み書き**: `コントロール名.プロパティ名` で値を取得・変更でき、変更は画面へ即時反映されます（例: `NameBox.Text = "テスト"`, `TitleLabel.Visible = False`）。



---

### 8. エラー制御

実行時エラーが発生した際の挙動を `ErrorMode` で切り替えられます。エラー発生時は自動的にメッセージが **`LastError`** 変数に、元のスクリプト上の1始まり行番号が **`LastErrorLine`** 変数に記録されます。

#### エラー制御モード一覧

| 指定値（数値 / 文字列） | 動作 |
| --- | --- |
| `0` / `"ExitPopup"` | ポップアップでエラーを表示し、プログラムを終了（既定値）

 |
| `1` / `"ExitSilent"` | ポップアップを表示せず、プログラムを終了

 |
| `2` / `"ContinuePopup"` | ポップアップ表示後、`LastError` / `LastErrorLine` に記録して次の行へ続行 |
| `3` / `"ContinueSilent"` | ポップアップを表示せず、`LastError` / `LastErrorLine` に記録して次の行へ続行 |

```vb
ErrorMode = "ContinueSilent"
' または関数形式: ErrorMode("ContinueSilent")

Dim val = ReadText("not_found.txt")
If LastError <> "" Then
    MsgBox("行 " & LastErrorLine & " でエラー: " & LastError)
    ClearError()
End If

```

---

### 9. 組み込み関数リファレンス

#### ダイアログ・システム・日時・乱数

| 関数 | 引数 | 戻り値・説明 |
| --- | --- | --- |
| `MsgBox(msg, [title])` | メッセージ, タイトル(省略可) | メッセージボックスを表示し、押下ボタン文字列（`"OK"`）を返す。

 |
| `Sleep(ms)` | 待機時間（ミリ秒） | UIの応答を保ちながら指定ミリ秒待機し、`True` を返す。

 |
| `Process(path, [args])` | 実行ファイルパス, 引数(省略可) | 外部プログラムを起動し、`True` を返す（相対パスはスクリプト基準）。

 |
| `Rand(min, max)` | 最小整数, 最大整数 | `min` 以上 `max` 以下のランダムな整数を返す。 |
| `DateTime()` | なし | 現在日時を `"yyyy/MM/dd HH:mm:ss"` 形式の文字列で返す。 |

#### 型変換・文字列・文字コード

| 関数 | 引数 | 戻り値・説明 |
| --- | --- | --- |
| `CInt(value)` | 数値または数値文字列 | 四捨五入して整数（`Int32`）に変換する。

 |
| `CDbl(value)` | 数値または数値文字列 | 倍精度浮動小数点数（`Double`）に変換する。

 |
| `CStr(value)` | 任意の値 | 文字列に変換する（`Nothing` は `""`）。

 |
| `Val(value)` | 文字列または数値 | 文字列先頭の数値部分を抽出して `Double` で返す（変換不可時は `0`）。

 |
| `Len(str)` | 文字列 | 文字数を返す。

 |
| `Mid(str, start, [len])` | 文字列, 開始位置(1始まり), 文字数(省略可) | 部分文字列を切り出して返す。

 |
| `InStr(str, find)` | 対象文字列, 検索文字列 | `find` が最初に現れる位置（1始まり）を返す。見つからない場合は `0`。

 |
| `CHR(code)` | Unicodeコードポイント | 文字コードに対応する1文字（サロゲートペア対応）を返す。

 |
| `ASC(str)` | 文字列 | 先頭文字のUnicodeコードポイントを返す（空文字は `0`）。

 |

#### ファイル入出力（テキスト / バイナリ）

相対パスはすべて**スクリプトファイルが置かれているフォルダ**を基準に解決されます。

| 関数 | 引数 | 戻り値・説明 |
| --- | --- | --- |
| `Exist(path)` | ファイルパス | ファイルが存在すれば `True`、存在しなければ `False` を返す。

 |
| `Encode(name)` | 文字コード名 | テキスト読み書きの文字コードを設定する（既定は BOMなし `UTF-8`）。指定例: `"UTF8"`, `"UTF8BOM"`, `"SJIS"`, `"UTF16"`, `"ASCII"`。

 |
| `ReadText(path)` | ファイルパス | 現在のエンコードでテキストファイル全体を読み込み文字列で返す。

 |
| `WriteText(path, text)` | ファイルパス, 文字列 | テキストファイルへ上書き保存し、`True` を返す。

 |
| `AppendText(path, text)` | ファイルパス, 文字列 | テキストファイルの末尾へ追記し、`True` を返す。

 |
| `ReadByte(path)` | ファイルパス | バイナリファイルを読み込み、`0` 始まりの整数配列（各要素 `0`～`255`）で返す。

 |
| `WriteByte(path, array)` | ファイルパス, 配列変数 | `0`～`255` の整数配列をバイナリファイルへ書き出し、`True` を返す。

 |

#### 配列・エラー操作

| 関数 | 引数 | 戻り値・説明 |
| --- | --- | --- |
| `LBound(array)` | 配列変数 | 配列の下限インデックスを返す。

 |
| `UBound(array)` | 配列変数 | 配列の上限インデックスを返す。

 |
| `ErrorMode(mode)` | モード番号または名称 | エラー制御モードを変更し、設定後のモード名を返す。

 |
| `ErrorVar(varName)` | 変数名文字列 | エラーメッセージ格納先の変数名（既定 `"LastError"`）を変更する。

 |
| `ClearError()` | なし | エラーメッセージ変数（`LastError`）を `""` に、行番号変数（`LastErrorLine`）を `0` にリセットする。 |
