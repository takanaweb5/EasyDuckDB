# DuckDB 構文集

※DuckDB バージョン2.0以上を対象としています。

`{{Sheet1!}}` は対象データがあるシート名に、`{MYPATH}` はブックがあるフォルダのパスに置き換わります。ファイル名・接続情報は環境に合わせて書き換えてください。

## 目次

| 対象                        | 内容                                               |
| --------------------------- | -------------------------------------------------- |
| [CSVファイル](#csvファイル) | 読み込み・一括読込・書き出し・Shift-JIS対応        |
| [SQLite](#sqlite)           | ATTACH・テーブル作成・USE・sqlite_query            |
| [MySQL](#mysql)             | ATTACH・テーブル作成・USE・mysql_query・CONNECT    |
| [PostgreSQL](#postgresql)   | ATTACH・テーブル作成・USE・postgres_query・CONNECT |

---

# CSVファイル

## CSVファイルの読み込み

```sql
-- CSVファイルを直接読み込み
SELECT *
FROM '{MYPATH}\sample.csv';
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
```

## 複数のCSVをまとめて読み込む

ワイルドカードでフォルダ内の複数CSVを一括で読み込めます（`*`＝任意の文字列、`?`＝任意の1文字、`**`＝サブフォルダ再帰）。

```sql
-- フォルダ内の全CSVをまとめて読み込み（** でサブフォルダも再帰的に対象）
SELECT *
FROM read_csv('**\*.csv', union_by_name = true);
-- union_by_name = true：列構成が違うCSV同士でも列名で結合
-- filename = true を追加すると、どのファイルの行か分かる filename 列が付く
```

## CSVファイルの書き出し

```sql
-- SELECT結果をCSVに出力（ヘッダ行あり・カンマ区切り）
COPY (
  SELECT * FROM {{Sheet1!}}
) TO '{MYPATH}\sample.csv' (HEADER, DELIMITER ',');
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
```

## Shift-JIS（CP932）のCSVを読み込む

`encodings` 拡張機能が必要です。

```sql
-- INSTALL encodings;  -- 初回のみ・通信あり：拡張機能をPCにダウンロード
-- LOAD encodings;     -- セッション毎・通信不要：拡張機能を読み込み

-- Shift-JISのCSVを読み込み（'CP932' も指定可）
SELECT *
FROM read_csv('{MYPATH}\test.csv', encoding = 'shift_jis');
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
```

## Parquetファイルも同様に

**Parquet** は列指向のバイナリ形式のファイルです。CSVよりサイズが小さく読み込みも高速で、同じ構文で読み書きできます。

```sql
-- Parquetファイルを直接読み込み
SELECT *
FROM '{MYPATH}\sample.parquet';
-- {MYPATH} はブックがあるフォルダのパスに置き換わります

-- SELECT結果をParquet形式で出力
COPY (
  SELECT * FROM {{Sheet1!}}
) TO '{MYPATH}\sample.parquet' (FORMAT PARQUET); --（FORMATは拡張子から推測されるため省略可）
```

---

# SQLite

`sqlite` 拡張機能が必要です。

```sql
INSTALL sqlite;  -- 初回のみ・通信あり：拡張機能をPCにダウンロード
LOAD sqlite;     -- セッション毎・通信不要：拡張機能を読み込み
```

## SQLiteファイルに接続してテーブルを作成

```sql
-- SQLiteファイルに接続（なければ新規作成される）
ATTACH '{MYPATH}\sample.sqlite' AS db (TYPE sqlite);
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
-- AS db の db は任意のアタッチ名（以降のSQLで db.test のように参照する名前）
-- 既存テーブルがあれば削除して作り直す
DROP TABLE IF EXISTS db.test;
CREATE TABLE db.test AS
SELECT * FROM {{Sheet1!}};
```

## テーブルの読み込み

```sql
ATTACH '{MYPATH}\sample.sqlite' AS db (TYPE sqlite);
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
-- アタッチ名.テーブル名 で参照
SELECT * FROM db.test;
```

## スキーマ指定を省略

`USE` で以降のSQLのスキーマ（アタッチ名）指定を省略できます。

```sql
ATTACH '{MYPATH}\sample.sqlite' AS db (TYPE sqlite);
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
USE db;            -- 以降 db.test は test と書ける
SELECT * FROM test;
```

## バージョンの取得

`sqlite_query()` でSQLiteのネイティブSQLを実行します。

```sql
ATTACH '{MYPATH}\sample.sqlite' AS db (TYPE sqlite);
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
-- SQLiteのバージョンを取得
FROM sqlite_query('db', 'SELECT sqlite_version()');
```

## ネイティブなSQLを実行（$$記法）

`$$` で囲むとSQLiteのネイティブSQLをそのまま実行できます。
SQLite固有の関数（`strftime` など）が使えます。

```sql
-- A1:A5 にネイティブSQLを記述（月ごとの売上高を集計）
SELECT
  strftime('%Y-%m', "売上日") AS 年月,
  SUM("単価" * "数量") AS 売上高
FROM test
GROUP BY 1
```

```sql
ATTACH '{MYPATH}\sample.sqlite' AS db (TYPE sqlite);
-- {MYPATH} はブックがあるフォルダのパスに置き換わります
-- {A1:A5} のSQLをSQLiteのネイティブ実行
FROM sqlite_query('db', $${A1:A5}$$);
```

---

# MySQL

`mysql` 拡張機能が必要です。

```sql
INSTALL mysql;  -- 初回のみ・通信あり：拡張機能をPCにダウンロード
LOAD mysql;     -- セッション毎・通信不要：拡張機能を読み込み
```

## MySQLに接続してテーブルを作成

接続文字列では `database=` でデータベースを指定します。

```sql
-- MySQLサーバーに接続（接続情報は環境に合わせて変更）
ATTACH 'host=localhost user=admin password=1234 database=MYSQL_DB port=3306' AS db (TYPE mysql);
-- AS db の db は任意のアタッチ名（以降のSQLで db.test のように参照する名前）
-- READ_ONLY を付けると読み込み専用： ATTACH '...' AS db (TYPE mysql, READ_ONLY);

-- 既存テーブルがあれば削除して作り直す
DROP TABLE IF EXISTS db.test;
CREATE TABLE db.test AS
SELECT * FROM {{Sheet1!}};
```

## テーブルの読み込み

```sql
ATTACH 'host=localhost user=admin password=1234 database=MYSQL_DB port=3306' AS db (TYPE mysql);
-- アタッチ名.テーブル名 で参照
SELECT * FROM db.test;
```

## スキーマ指定を省略

```sql
ATTACH 'host=localhost user=admin password=1234 database=MYSQL_DB port=3306' AS db (TYPE mysql);
USE db;            -- 以降 db.test は test と書ける
SELECT * FROM test;
```

## バージョンの取得

`mysql_query()` でMySQLのネイティブSQLを実行します。

```sql
ATTACH 'host=localhost user=admin password=1234 database=MYSQL_DB port=3306' AS db (TYPE mysql);
-- MySQLのバージョンを取得
FROM mysql_query('db', 'SELECT version()');
```

## ネイティブなSQLを実行（CONNECT）

`CONNECT` で以降のSQLをMySQLのネイティブ実行に切り替えられます。
MySQL固有の構文がそのまま使えます。

```sql
ATTACH 'host=localhost user=admin password=1234 database=MYSQL_DB port=3306' AS db (TYPE mysql);
-- MySQLのネイティブ実行に切り替え
CONNECT db;
-- 月ごとの売上高を集計（MySQLの構文で記述）
SELECT
  DATE_FORMAT(`売上日`, '%Y-%m') AS 年月,
  SUM(`単価` * `数量`) AS 売上高
FROM test
GROUP BY 1;
```

---

# PostgreSQL

`postgres` 拡張機能が必要です。

```sql
INSTALL postgres;  -- 初回のみ・通信あり：拡張機能をPCにダウンロード
LOAD postgres;     -- セッション毎・通信不要：拡張機能を読み込み
```

## PostgreSQLに接続してテーブルを作成

接続文字列では `dbname=` でデータベースを指定します。

```sql
-- PostgreSQLサーバーに接続（接続情報は環境に合わせて変更）
ATTACH 'host=localhost user=admin password=1234 dbname=POSTGRES_DB port=5432' AS db (TYPE postgres);
-- AS db の db は任意のアタッチ名（以降のSQLで db.test のように参照する名前）
-- READ_ONLY を付けると読み込み専用： ATTACH '...' AS db (TYPE postgres, READ_ONLY);

-- 既存テーブルがあれば削除して作り直す
DROP TABLE IF EXISTS db.test;
CREATE TABLE db.test AS
SELECT * FROM {{Sheet1!}};
```

## テーブルの読み込み

```sql
ATTACH 'host=localhost user=admin password=1234 dbname=POSTGRES_DB port=5432' AS db (TYPE postgres);
-- アタッチ名.テーブル名 で参照
SELECT * FROM db.test;
```

## スキーマ指定を省略

```sql
ATTACH 'host=localhost user=admin password=1234 dbname=POSTGRES_DB port=5432' AS db (TYPE postgres);
USE db;            -- 以降 db.test は test と書ける
SELECT * FROM test;
```

## バージョンの取得

`postgres_query()` でPostgreSQLのネイティブSQLを実行します。

```sql
ATTACH 'host=localhost user=admin password=1234 dbname=POSTGRES_DB port=5432' AS db (TYPE postgres);
-- PostgreSQLのバージョンを取得
FROM postgres_query('db', 'SELECT version()');
```

## ネイティブなSQLを実行（CONNECT）

`CONNECT` で以降のSQLをPostgreSQLのネイティブ実行に切り替えられます。
PostgreSQL固有の構文（`TO_CHAR`、ダブルクォートによる識別子引用など）がそのまま使えます。

```sql
ATTACH 'host=localhost user=admin password=1234 dbname=POSTGRES_DB port=5432' AS db (TYPE postgres);
-- PostgreSQLのネイティブ実行に切り替え
CONNECT db;
-- 月ごとの売上高を集計（PostgreSQLの構文で記述）
SELECT
  TO_CHAR("売上日", 'YYYY-MM') AS 年月,
  SUM("単価" * "数量") AS 売上高
FROM test
GROUP BY 1;
```
