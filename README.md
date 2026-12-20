
# 外観
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/9714c9b7-a27a-4d9e-81db-82818c4c70bf.png)

# 動作環境
- VBAの使えるEXCELが必要です
- DuckDBの公式サイトから**duckdb.dll**をダウンロードして用意することが必要です
DuckDB自体のインストールは不要です。DLLだけあれば動作します

以下の公式サイトからDLLをダウンロードできます

https://duckdb.org/docs/2.0/installation?platform=windows&environment=c


# 出来ること
### 独自機能
- <FONT COLOR="RED">SQLのSELECT結果を、EXCELのセルに表示させることが出来ます</FONT>
- <FONT COLOR="RED">EXCELのデータに対して、DuckDBのモダンなSQLを実行することが出来ます</FONT>

### DuckDBの標準機能
- CSVファイルやParquetファイルに対してSQLを実行することが出来ます
しかも、分析も超高速です
- 読み込みだけでなく、書き出しも可能です

### DuckDBの拡張機能
標準で用意されている拡張機能で
- MySQL・PostgreSQL・SQLite　のデータに対して SQLを実行することが出来ます
- CONNECT機能を使えばMySQL・PostgreSQLに対しては、ネイティブなSQLを実行させることが出来ます
- SQLiteでも、用意された関数にSQLを与えればネイティブなSQLを実行させることが出来ます
- 読み込みだけでなく、<FONT COLOR="RED">EXCELのデータを使った書き出し</FONT>も可能です


# 使い方
セルにSQLを書き込み、そのセル範囲を選択した状態でSQLの実行ボタンを押下します
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/46c422f1-5582-3cd1-e4f2-d4e9bfa048e7.png)

EXCELのデータをSQLに与えるには、セルの範囲を```{{Sheet1!A1:F1000}}```のように{{}}で囲んで指定します
※セル関数で参照を与える書式と同じです(定義された名前も使用可能です)
```sql
FROM {{Sheet1!A1:F1000}}
FROM {{Sheet1}}    -- シート全体のデータ範囲を対象とするケース
FROM {{Sheet1!}}   -- 上記と同じ
FROM {{A1:F1000}}  -- SQLと同じシートの場合はシート名を省略可能
FROM {{A:F}}       -- A:F列のデータ範囲を対象とするケース
```

## セル参照機能
SQLの中に```{A1}```や```{Sheet1!A1}```のように{}で囲んでセルのアドレスを記述すれば、{A1}の部分をA1セルの内容で置き換えます。
この機能を使えばこれから例にあげるような便利な使い方ができます。

### 1.サブクエリの記述
<font color="RED">**筆者の最もおすすめの機能です**</font>
下記の例のようにサブクエリ部分を独立したSQLで記述することができ、サブクエリ部分のSQLの単体での実行も可能です。
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/fa5b44c3-efea-99ca-c921-c61e48c59d80.png)

### 2.パラメータの記述
レコードの抽出条件に特定のセルの値を使用することができます。
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/793a4c14-3329-52d1-be35-5741e112177d.png)

### 3.{MYPATH}について
{MYPATH}と記述された箇所は、作業中のEXCELファイルの存在するフォルダのフルパスに置換されます。
CSVの出力ファイルをEXCELと同じフォルダに指定したいようなケースでご利用ください
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/2b7afa02-a950-09ad-b4c1-ca07fc368fb4.png)

### 4.{MYSHEET}について
{MYSHEET}と記述された箇所は、SQLの記述されているシートの名称に置換されます。
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/e9793c53-45cb-a430-f7fa-b68d1ed97996.png)

### 6.複数行の選択
下記の例の様に複数行のセル範囲を指定することも可能です。
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/1a6311f9-7fc5-a409-a547-ea6ebcc1bf2a.png)

### 7.見出列の選択
下記の例の様に見出列のセル範囲（複数列のセル範囲）を指定した場合は、見出しの羅列としてSQLに展開します。
※空白セルは無視します
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/fbe1db5c-cbf9-0f76-f841-678af9a6ce66.png)
具体的に{A1:C1}部分が展開されたSQLは以下の通りとなります。
※見出しがシートの1行目の場合は、{A:C}と簡潔に記述することも可能です

```SQL
SELECT 名前,科目,点数
  FROM {{A1:C5}}
```

## ユーザー定義セル関数


### 1.ValueJoin()関数
IN演算子の条件の羅列を想定して、セル範囲の各値を区切り文字で連結して返します。
#### 書式
=ValueJoin(両端文字, 区切り文字, 連結セル, ...)

#### 使用例
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/9b51ad14-26d5-67ef-d206-9600f4947b07.png)

**両端文字**
例
"'"「シングルコート1文字の時」の時、'111','222','333'
"[]"の時、[111],[222],[333]
""の時、111,222,333

**区切り文字**
","など

**連結セル**
値を連結したいセル範囲を指定します（複数のセル範囲を指定可能です）
※空白セルは無視します

### 2.DuckQuery()関数
GoogleスプレッドシートのQUERY()関数のようなものです
SQLの実行結果をセル関数で表示します。

#### 書式
=DuckQuery(SQLの入力されたセル, 再計算のトリガーにしたいセルがあれば指定可, ...)

#### 使用例
![image.png](https://qiita-image-store.s3.ap-northeast-1.amazonaws.com/0/411106/83ef08d1-77a9-888c-9d43-1f8f5d56ec33.png)

**SQLの入力されたセル**
SQLの入力されたセルを指定します。

**再計算のトリガーにしたいセル**
省略可です。
再計算のトリガーにしたいセルがある時のみ指定します。
個別セル または セル範囲を 必要に応じて複数指定することが出来ます。

### 3.ReplaceCellRef()関数
セル参照部分の置換とコメント削除後のSQL(データベースに渡すSQL)を表示します。
エラー時の原因究明などに利用ください。
※セルの書式設定で「折り返して全体を表示する」にチェックを入れて実行してください。

#### 書式
=ReplaceCellRef(SQLの入力されたセル)


# あとがき
昔作った、以下のツールをDuckDB用に改良しました

https://qiita.com/takahasinaoki/items/7b3918f781a74ae6394f
