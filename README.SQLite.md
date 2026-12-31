[DuckDB版](README.md) | SQLite版

# はじめに

Windowsにはデフォルトで、SQLite用のDLL「winsqlite3.dll」がインストールされていることを最近知りました。
そこで、Excel上で手軽にSQLを実行出来るツールを作成しました。
外部のソフトをインストールできない職場環境でも、Excelのマクロさえ使えればモダンなSQLでデータ分析が可能です。

> 📥 **ツール本体のダウンロード**
> [EasySQLite_v1_0.zip](https://github.com/takanaweb5/EasyDuckDB/releases/tag/EasySQLite-v1.0)

実行時にセキュリティのエラーが出る場合は、エクスプローラーからファイルのプロパティを開き、セキュリティの「許可する」にチェックを入れてください。

<img src="https://qiita-user-contents.imgix.net/https%3A%2F%2Fqiita-image-store.s3.ap-northeast-1.amazonaws.com%2F0%2F411106%2F302c9acf-1120-4c24-84f9-d9ef3e7ccd75.png?ixlib=rb-4.1.1&auto=format&gif-q=60&q=75&w=1400&fit=max&s=ab0c55ecacf8224b7945cba2a0ef2a89" width="250">

もっと機能的な分析ツールが欲しい方には、DuckDBをExcelから利用できる「[EasyDuckDB](https://github.com/takanaweb5/EasyDuckDB/blob/master/README.md)」をお試しください。

---

# 外観

![Animation.gif](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/f5c4ceae-0f5f-41c6-8d73-b14cf05865e3.gif)

---

# 動作環境・準備

- **VBAの使えるExcel**（Windows環境・64bit版のみで動作確認済み）

※ **インストール作業は一切不要です。**
SQLiteのエンジンである `winsqlite3.dll` はWindows10以降のOSに標準で搭載されているため、DLLのダウンロードも不要で、そのまま動作します。

---

# お試し

以下のリンクからサンプルのExcelファイルをダウンロードすれば、いろいろお試し出来ます。

[sample.xlsm](https://github.com/takanaweb5/EasyDuckDB/raw/refs/heads/master/sample/SQLite/sample.xlsm)

実行時にセキュリティのエラーが出る場合は、エクスプローラーからファイルのプロパティを開き、セキュリティの「許可する」にチェックを入れてください。

<img src="https://qiita-user-contents.imgix.net/https%3A%2F%2Fqiita-image-store.s3.ap-northeast-1.amazonaws.com%2F0%2F411106%2F302c9acf-1120-4c24-84f9-d9ef3e7ccd75.png?ixlib=rb-4.1.1&auto=format&gif-q=60&q=75&w=1400&fit=max&s=ab0c55ecacf8224b7945cba2a0ef2a89" width="250">

<FONT COLOR="RED">注意：Windows版のExcel（VBAが使用できる環境）で動作します。</FONT>

上記は以下のページのファイルのリンクになります。

https://github.com/takanaweb5/EasyDuckDB/tree/master/sample/SQLite


---

# 出来ること

## SQLのSELECT結果をExcelのセルに表示
実行したSELECT文の結果を、Excelのセルに直接展開・表示できます。
`{{Sheet1!}}` のようにセル範囲を指定するだけで、Excel上のデータに対してSQLiteのSQLを実行できます（※仕組みは[後ほど解説します](#excelデータをsqlで扱える仕組み)）。

## SQLiteのテーブル読み込み
`ATTACH` でSQLiteファイルに接続し、テーブルの読み込みが可能です。

```sql
-- SQLiteのテーブルを読み込み
ATTACH '{MYPATH}\sample.sqlite' AS db;  -- sample.sqliteは例。実際のファイル名に書き換えてください
-- {MYPATH}はこのファイルの存在するフォルダのフルパスに置換されます
SELECT * FROM db.test
```

## SQLiteファイルへのテーブル作成
データの読み込みだけでなく、<FONT COLOR="RED">**Excelのデータを使ったSQLiteファイルへの書き出し**</FONT>もできます。

```sql
-- SQLiteのファイルにEXCELデータからテーブルを作成
ATTACH '{MYPATH}\sample.sqlite' AS db;
-- AS db の db は任意のアタッチ名（以降のSQLで db.test のように参照する名前）
DROP TABLE IF EXISTS db.test;
CREATE TABLE db.test AS
SELECT *
FROM {{Sheet1!}}
```

---

# 使い方

## 基本操作

セルにSQLを書き込み、そのセル範囲を選択した状態で「SQL実行」ボタンを押下します。

![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/e071d432-0255-4067-bf51-fb45dff59aed.png)

ExcelのデータをSQLに与えるには、セルの範囲を `{{Sheet1!A1:F1000}}` のように `{{}}` で囲んで指定します。
※**セル関数で参照を与える書式と同じです**（定義された名前も使用可能です）。

```sql
FROM {{Sheet1!A1:F1000}}
FROM {{Sheet1}}    -- シート全体のデータ範囲を対象とするケース
FROM {{Sheet1!}}   -- 上記と同じ
FROM {{A1:F1000}}  -- SQLと同じシートの場合はシート名を省略可能
FROM {{A:F}}       -- A:F列のデータ範囲を対象とするケース
```

さらに、`{{}}` 内がセル範囲として解決できない場合は **Excelの数式として評価**され、2次元配列が返ればそれがデータ源になります。スピル参照演算子 `#` と組み合わせると、行数が変わるデータも固定範囲を書かずに指定できます。

```sql
FROM {{A1#}}                        -- A1を起点とするスピル範囲全体
FROM {{VSTACK(A1:E1, A2#)}}         -- 見出し行とスピル範囲を縦に結合
FROM {{VSTACK({"COL1","COL2","COL3"},A1#)}} -- COL1,COL2,COL3を見出しとして結合
FROM {{VSTACK("COL" & SEQUENCE(1,COLUMNS(A1#)),A1#)}} -- COL1,COL2... 列数分自動生成
FROM {{Table1[#ALL]}}               -- テーブル範囲を対象とするケース
```

---

## セル参照機能

SQLの中に `{A1}` や `{Sheet1!A1}` のように `{}` で囲んでセルアドレスを記述すると、その部分が指定したセルの内容で動的に置き換わります。
この機能を使うことで、以下のような便利な使い方ができます。

### 1. サブクエリの記述（★筆者最もおすすめの機能）

わざわざCTE（WITH句）を使って1つの長いSQLにまとめなくても、サブクエリ部分を独立したセルのSQLとして分けて記述できます。サブクエリ単体での実行・デバッグも容易に行えます。
<FONT COLOR="RED">**注意：サブクエリにするSQLは末尾に;「セミコロン」を付けないようにしてください。**</FONT>

![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/95641c5a-f22c-41d1-8d16-991abb6f5088.png)

### 2. パラメータの記述

レコードの抽出条件などに、特定セルの値を差し込んで使用することができます。

![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/2f1a78db-37a0-4995-80f0-5097877f4131.png)

### 3. ファイル名などの置き換え

SQLiteのファイル名などをセルに記述しておき、`{}` でSQLに差し込めます。
SQLを書き換えずに、セルの値を変えるだけで接続先のファイルを切り替えられます。

```sql
ATTACH '{B1}' AS db;
SELECT * FROM db.test;
```
※B1 に ファイル名（sample.sqlite など）が入力されている例

### 4. {MYPATH}について

`{MYPATH}` と記述された箇所は、作業中のExcelファイルが存在するフォルダのフルパスに置換されます。
SQLiteファイルをExcelと同じフォルダに指定したい場合などにご利用ください。

```sql
ATTACH '{MYPATH}\sample.sqlite' AS db;
```


### 5. 見出し列の選択

下記の例のように見出し列のセル範囲（複数列のセル範囲）を指定した場合は、見出しの羅列（カンマ区切り）としてSQLに展開します（※空白セルは無視します）。

![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/2d64647e-2e53-4a9c-b1f6-08bcef19a379.png)

具体的に `{A1:C1}` 部分が展開されたSQLは以下の通りとなります。
※見出しがシートの1行目の場合は、`{A:C}` と簡潔に記述することも可能です。

```sql
SELECT 名前,科目,点数
FROM {{A:C}}
```

---

## ユーザー定義セル関数

### 1. ValueJoin()関数

IN演算子の条件の羅列などを想定して、セル範囲の各値を区切り文字で連結して返します。

#### 書式

```excel
=ValueJoin(両端文字, 区切り文字, 連結セル, ...)
```

#### 引数の説明

- **両端文字**：各値の前後に付与する文字を指定します。
  - `"'"`（シングルクォート1文字）の時：`'111','222','333'`
  - `"[]"` の時：`[111],[222],[333]`
  - `""` の時：`111,222,333`
- **区切り文字**：`","` など
- **連結セル**：値を連結したいセル範囲を指定します（複数のセル範囲を指定可能です。※空白セルは無視します）。

---

### 2. SQLQuery()関数

Googleスプレッドシートの `QUERY()` 関数の感覚で使える関数です。
SQLの実行結果をセル関数で表示します。

#### 書式

```excel
=SQLQuery(SQLの入力されたセルまたはSQL文字列, [見出し,] 再計算のトリガーにしたいセルがあれば指定可, ...)
```

#### 引数の説明

- **SQLの入力されたセルまたはSQL文字列**（必須）：実行するSQLが入力されたセル、またはSQL文字列を指定します。
- **見出し**（省略可）：第2引数にTRUE/FALSEを指定すると見出し指定として扱われます。TRUEで結果の先頭行に見出し（列名）を含め、FALSEでデータ行のみ返します。省略時はTRUEです。
- **再計算のトリガーにしたいセル**（省略可）：第2引数以降にセル参照を指定した場合は、すべて再計算のトリガーとして扱われます。個別セルまたはセル範囲を必要に応じて複数指定できます。

#### 使用例

![Animation2.gif](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/43ce510f-3610-453f-bb0c-047704c9e01d.gif)

---

### 3. ReplaceCellRef()関数

セル参照部分を置換した後のSQL（実際にデータベースに渡すSQL）を表示します。
エラー発生時の原因究明・デバッグなどにご利用ください。

※セルの書式設定で「折り返して全体を表示する」にチェックを入れて実行してください。

#### 書式

```excel
=ReplaceCellRef(SQLの入力されたセル)
```

---

# ExcelデータをSQLで扱える仕組み

SQLの中に `{{Sheet1!A1:F1000}}` のように記述されたセル範囲は、実行時にSQLite内部で自動的に **一時テーブル（TEMP TABLE）** として作成されます。

1. SQL文中の `{{...}}` から指定されたセル範囲のデータを取得
2. 1行目をカラム名とし、SQLiteのインメモリ上に一時テーブルを自動生成
3. SQL文中の `{{...}}` を一時テーブル名に置き換えてクエリを実行

外部ファイルへの書き出しなどを挟まず、メモリ上で直接テーブル化して処理しているため、Excel上のデータに対しても高速にSQLを実行できます。

### 必要なカラムだけを自動選択して高速化

セル範囲に対象外の列が多数含まれている場合でも、**SQL内に登場するカラム（列）だけを自動判定して一時テーブルを作成**することができます（全列を取り込むか、必要な列だけに絞り込むかは設定画面から指定可能です）。

<img src="https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/283a1262-8148-428b-a9da-f8f2205e3b7f.png" width="400">

不要な列の転送をスキップすることで、列数が多い大きな表でもメモリを圧迫せず、より高速に処理が行えます。

> **⚠️ 注意：**
> このカラム判別は、列名がSQL文中に含まれているかを**単純に部分一致させているだけ**です。
> そのため `NATURAL JOIN` など列名がSQL文中に明記されない構文では列が漏れる場合があるので、その場合は設定から「全列対象」にして実行してください。

---

# あとがき

昔作成した以下のツール（EasySQL）をベースに、SQLite用に大幅改良しました。

https://qiita.com/takahasinaoki/items/7b3918f781a74ae6394f

より高機能なDuckDB版「EasyDuckDB」もあります。

[DuckDB版](README.md)


※VBAプロジェクトには便宜上パスワードをかけていますが、コードを参照する際のパスワードは「3」です。
