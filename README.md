
DuckDB版 | [SQLite版](README.SQLite.md)

# はじめに

Excelのデータや外部ファイル（CSV/Parquetなど）に対して、**DuckDBの超高速かつモダンなSQLをセル上から直接実行できるツール「EasyDuckDB」** を作成しました。

「Excel上で手軽にSQLを実行したい」「VBAやPower Queryでは重い大量データをサクッと分析したい」という方におすすめです。

> 📥 **ツール本体のダウンロード**
> [EasyDuckDB_v1_0.zip](https://github.com/takanaweb5/EasyDuckDB/releases/tag/EasyDuckDB-v1.0)

実行時にセキュリティのエラーが出る場合は、エクスプローラーからファイルのプロパティを開き、セキュリティの「許可する」にチェックを入れてください。

<img src="https://qiita-user-contents.imgix.net/https%3A%2F%2Fqiita-image-store.s3.ap-northeast-1.amazonaws.com%2F0%2F411106%2F302c9acf-1120-4c24-84f9-d9ef3e7ccd75.png?ixlib=rb-4.1.1&auto=format&gif-q=60&q=75&w=1400&fit=max&s=ab0c55ecacf8224b7945cba2a0ef2a89" width="250">

---

# 外観

![Animation.gif](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/f5c4ceae-0f5f-41c6-8d73-b14cf05865e3.gif)

---

# 動作環境・準備

- **VBAの使えるExcel**（Windows環境・64bit版のみで動作確認済み）
- **duckdb.dll**（DuckDB公式のC APIライブラリ）

※ DuckDB自体のインストール作業は不要です。ダウンロードしたDLLを用意するだけで動作します（基本的には本ツールと同じフォルダ、またはパスの通った場所に配置します）。

### duckdb.dll の入手手順

以下のDuckDB公式サイトから Windows 向け C/C++ 用のDLLをダウンロードしてください。

https://duckdb.org/docs/2.0/installation?platform=windows&environment=c

---

# お試し

以下のリンクからサンプルのExcelファイルをダウンロードすれば、いろいろお試し出来ます。

[sample.xlsm](https://github.com/takanaweb5/EasyDuckDB/raw/master/sample/sample.xlsm)

実行時にセキュリティのエラーが出る場合は、エクスプローラーからファイルのプロパティを開き、セキュリティの「許可する」にチェックを入れてください。

<img src="https://qiita-user-contents.imgix.net/https%3A%2F%2Fqiita-image-store.s3.ap-northeast-1.amazonaws.com%2F0%2F411106%2F302c9acf-1120-4c24-84f9-d9ef3e7ccd75.png?ixlib=rb-4.1.1&auto=format&gif-q=60&q=75&w=1400&fit=max&s=ab0c55ecacf8224b7945cba2a0ef2a89" width="250">

<FONT COLOR="RED">注意：Windows版のExcel（VBAが使用できる環境）で動作します。
また、duckdb.dll をファイルと同じかパスの通ったフォルダに配置してください。</FONT>

上記は以下のページのファイルのリンクになります。

https://github.com/takanaweb5/EasyDuckDB/tree/master/sample

※duckdb.dll を準備せずに、まず使い勝手を試したい方には、一切のインストールが不要なSQLite版「EasySQLite」もあります。

[SQLite版](README.SQLite.md)


---

# 出来ること

### 独自機能

- **SQLのSELECT結果を、Excelのセルに直接展開・表示できます**
- **Excel上のデータに対して、DuckDBのモダンなSQLを実行できます**（※仕組みは[後ほど解説します](#excelデータをsqlで扱える仕組み)）

### DuckDBの標準機能

- CSVファイルやParquetファイルに対して直接SQLを実行可能（超高速に分析できます）
- データの読み込みだけでなく、SQL結果の書き出しも可能です

### DuckDBの拡張機能

標準で用意されている拡張機能により、以下の操作も可能です。

- MySQL・PostgreSQL・SQLite のデータに対してSQLを実行可能
- `CONNECT` 機能を使えば、MySQL・PostgreSQLに対してネイティブなSQLを実行可能
- SQLiteでも、用意された関数にSQLを与えればネイティブなSQLを実行可能
- 読み込みだけでなく、<FONT COLOR="RED">**Excelのデータを使った外部DBへの書き出し**</FONT>も可能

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

### 3. ユーザIDなどの置き換え

ユーザID・パスワードなどをセルに記述しておき、`{}` でSQLに差し込めます。
接続情報をSQL文中に直接書かなくて済むため、管理や環境ごとの切り替えが容易です。

```sql
INSTALL mysql;
LOAD mysql;
ATTACH 'host=localhost user={B1} password={B2} database=MYSQL_DB port=3306' AS db (TYPE mysql);
```

※B1・B2 に ユーザID・パスワードが入力されている例

### 4. {MYPATH}について

`{MYPATH}` と記述された箇所は、作業中のExcelファイルが存在するフォルダのフルパスに置換されます。
CSVの出力先をExcelと同じフォルダに指定したい場合などにご利用ください。

![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/bd918192-cc31-4ab9-adf1-41f85a86a6bc.png)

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

SQLの中に `{{Sheet1!A1:F1000}}` のように記述されたセル範囲は、実行時にDuckDB内部で自動的に **一時テーブル（TEMP TABLE）** として作成されます。

1. SQL文中の `{{...}}` から指定されたセル範囲のデータを取得
2. 1行目をカラム名とし、DuckDBのインメモリ上に一時テーブルを自動生成
3. SQL文中の `{{...}}` を一時テーブル名に置き換えてクエリを実行

外部ファイルへの書き出しなどを挟まず、メモリ上で直接テーブル化して処理しているため、Excel上のデータに対しても高速にモダンなSQLを実行できます。

### 必要なカラムだけを自動選択して高速化

セル範囲に対象外の列が多数含まれている場合でも、**SQL内に登場するカラム（列）だけを自動判定して一時テーブルを作成**することができます（全列を取り込むか、必要な列だけに絞り込むかは設定画面から指定可能です）。

<img src="https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/59041919-f597-4636-b8e8-ce59a23fae72.png" width="400">

不要な列の転送をスキップすることで、列数が多い大きな表でもメモリを圧迫せず、より高速に処理が行えます。

> **⚠️ 注意：カラム自動判別の制約について**
> このカラム判別はSQLの構文解析（パーサー）を行っているわけではなく、**「列名がSQL文中に文字列として含まれているか（単純な部分一致）」** だけで判定するシンプルな仕組みです。
> そのため、`COLUMNS(*)` や正規表現による動的な列指定、`SELECT * EXCLUDE (列名)` や `REPLACE` 句など、**「SQL文中に取得したい列名が直接明記されない構文」** を使った場合、必要な列が一時テーブルから漏れてしまう現象が発生します。
> こうした構文を利用する場合は、設定から「全列対象」にして実行してください。

---

# SQLサンプル集

DuckDBの構文のサンプル集を用意しています。
CSV・Parquetファイルの読み書き、SQLite・MySQL・PostgreSQLとの連携など、実践的なSQLをまとめています。

→ **[SQLサンプル集](https://github.com/takanaweb5/EasyDuckDB/blob/master/sample/SAMPLE.md)**

---

# あとがき

昔作成した以下のツール（EasySQL）をベースに、DuckDB用に大幅改良しました。

https://qiita.com/takahasinaoki/items/7b3918f781a74ae6394f



※VBAプロジェクトには便宜上パスワードをかけていますが、コードを参照する際のパスワードは「3」です。

---

# 最後に

人に薦めたいほど気に入って頂けましたら、ブログやX（旧Twitter）などで紹介して頂ければうれしいです。
多くの人の反響が、開発の励みになります。
