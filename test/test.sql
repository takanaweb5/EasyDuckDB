-- ============================================================================
-- EasyDuckDB テスト用SQL
-- ============================================================================
-- [使い方]
--   各ブロックを1つのセルに貼り付けて「SQL実行」ボタンで実行する。
--   1ブロックに複数ステートメントがある場合、最後の SELECT の結果が出力される。
--   期待結果は各コメントに記載。#NUM! / #VALUE! も「正しい期待結果」である。
--
-- [{MYPATH}について]
--   {MYPATH} はブックのあるフォルダのフルパスに置換される。
--   CSV/Parquet の出力先はブックと同じフォルダになる。
-- ============================================================================


-- ============================================================================
-- [ブロック1] 型テスト：テーブル作成＋データ投入＋SELECT
-- ----------------------------------------------------------------------------
-- id             : 連番キー（行の識別用）
-- col_boolean    : TRUE/FALSE
-- col_tinyint    : -128～127（0xFF系は -256 補正で符号付き化されること）
-- col_hugeint    : BIGINTに収まる値はそのまま、溢れは #NUM!
-- col_double     : NaN / Infinity / -Infinity のセル表示を確認
-- col_date       : 1970-01-01=原点、1969-12-31=負の日数の変換確認
-- col_time       : 00:00:00（CDate(0) 相当）の表示確認
-- col_timestamp  : マイクロ秒あり（表示側の丸め確認）
-- col_decimal    : DECIMAL → 内部整数÷10^scale でDouble化して表示
-- col_uuid       : 未対応型 → #VALUE! が正しい
-- col_array      : ネスト型(LIST)未対応 → #VALUE! が正しい
-- NULL           : セル書き込みモード→空白、SQLQuery関数モード→#NULL!
-- ============================================================================
DROP TABLE IF EXISTS type_test;
CREATE TABLE type_test (
    id            INTEGER,
    col_boolean   BOOLEAN,
    col_tinyint   TINYINT,
    col_smallint  SMALLINT,
    col_integer   INTEGER,
    col_bigint    BIGINT,
    col_hugeint   HUGEINT,
    col_float     FLOAT,
    col_double    DOUBLE,
    col_varchar   VARCHAR,
    col_date      DATE,
    col_time      TIME,
    col_timestamp TIMESTAMP,
    col_decimal   DECIMAL(10, 2),
    col_uuid      UUID,
    col_array     INTEGER[]
);

INSERT INTO type_test VALUES
-- 1行目：正常値（負の値を含む）
( 1, TRUE, -1, -12345, -123456789, -1234567890123456789,
  -12345678901234567890123456789,              -- HUGEINT(BIGINT範囲外だが有効)
  -1.5::FLOAT, -3.141592653589793, '正常値',
  DATE '2024-01-15', TIME '12:34:56', TIMESTAMP '2024-01-15 12:34:56',
  123.45::DECIMAL(10,2), 'a0eebc99-9c0b-4ef8-bb6d-6bb9bd380a11'::UUID, [1, 2, 3]),

-- 2行目：負の最小値（HUGEINTは負方向オーバーフロー → #NUM!）
( 2, FALSE, -128, -32768, -2147483648, -9223372036854775808,
  -170141183460469231731687303715884105728,    -- HUGEINT最小値 → #NUM!
  -3.4028235e+38::FLOAT, -1.7976931348623157e+308, '最小値',
  DATE '1969-12-31',                           -- 負の日数の変換
  TIME '00:00:00',                             -- CDate(0) 相当
  TIMESTAMP '1969-12-31 23:59:59',
  -99999999.99::DECIMAL(10,2), 'b1ffcd88-8d0c-4ef8-bb6d-6bb9bd380b22'::UUID, []),

-- 3行目：正の最大値（HUGEINTは正方向オーバーフロー → #NUM!）
( 3, TRUE, 127, 32767, 2147483647, 9223372036854775807,
  170141183460469231731687303715884105727,     -- HUGEINT最大値 → #NUM!
  3.4028235e+38::FLOAT, 1.7976931348623157e+308, '最大値',
  DATE '9999-12-31', TIME '23:59:59',
  TIMESTAMP '9999-12-31 23:59:59.999999',      -- マイクロ秒あり
  99999999.99::DECIMAL(10,2), 'c2ffcd88-8d0c-4ef8-bb6d-6bb9bd380c33'::UUID,
  [2147483647]),

-- 4行目：全列NULL（セルモード→空白、関数モード→#NULL!）
( 4, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL,
  NULL, NULL, NULL),

-- 5行目：DOUBLE特殊値 NaN + 他列NULL（NULL混在行でもある）
( 5, NULL, NULL, NULL, NULL, NULL, NULL, NULL, 'NaN'::DOUBLE, 'NaN',
  NULL, NULL, NULL, NULL, NULL, NULL),

-- 6行目：DOUBLE特殊値 +Infinity
( 6, NULL, NULL, NULL, NULL, NULL, NULL, NULL, 'Infinity'::DOUBLE, 'Infinity',
  NULL, NULL, NULL, NULL, NULL, NULL),

-- 7行目：DOUBLE特殊値 -Infinity
( 7, NULL, NULL, NULL, NULL, NULL, NULL, NULL, '-Infinity'::DOUBLE, '-Infinity',
  NULL, NULL, NULL, NULL, NULL, NULL),

-- 8行目：VARCHARのみ値あり、他NULL（NULL混在行）
( 8, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, '文字のみ他NULL',
  NULL, NULL, NULL, NULL, NULL, NULL);

SELECT * FROM type_test;


-- ============================================================================
-- [ブロック2] 文字列テスト：12バイト境界（インライン格納 ⇔ ポインタ参照）
-- ----------------------------------------------------------------------------
-- duckdb_string_t は 12バイト以下がインライン、超過はポインタ経由。
-- バイト数基準なので半角は12文字、全角は4文字、絵文字は3文字が境界。
-- VARCHAR はセル書き込み時に先頭へ ' が付く（数値・日付への自動変換防止）。
-- ============================================================================
DROP TABLE IF EXISTS string_test;
CREATE TABLE string_test (
    id    INTEGER,
    label VARCHAR,
    val   VARCHAR
);

INSERT INTO string_test VALUES
( 1, '空文字(0バイト)', ''),
( 2, 'NULL', NULL),
( 3, '半角11文字(11バイト)', 'ABCDEFGHIJK'),
( 4, '半角12文字(12バイト=境界)', 'ABCDEFGHIJKL'),
( 5, '半角13文字(13バイト=ポインタ)', 'ABCDEFGHIJKLM'),
( 6, '全角3文字(9バイト)', 'あいう'),
( 7, '全角4文字(12バイト=境界)', 'あいうえ'),
( 8, '全角5文字(15バイト=ポインタ)', 'あいうえお'),
( 9, '混在 半角9+全角1(12バイト=境界)', 'ABCDEFGHIあ'),
(10, '混在 半角10+全角1(13バイト=ポインタ)', 'ABCDEFGHIJあ'),
(11, '絵文字3文字(12バイト=境界)', '😀😀😀'),
(12, '絵文字4文字(16バイト=ポインタ)', '😀😀😀😀'),
(13, 'シングルクォート入り', 'O''Reilly'),
(14, '改行・タブ入り', '行1' || chr(10) || '行2' || chr(9) || 'TAB後'),
(15, '前後スペース', '  abc  '),
(16, '数値に見える文字列', '0123'),
(17, '日付に見える文字列', '2024-01-01'),
(18, 'TRUEに見える文字列', 'TRUE'),
(19, '長い文字列(全角100字=300バイト)', repeat('あいうえおかきくけこ', 10));

SELECT id, label, val,
       length(val)       AS 文字数,
       octet_length(encode(val)) AS バイト数
FROM string_test
ORDER BY id;


-- ============================================================================
-- [ブロック3] エッジケース：0件結果（ヘッダのみ返ること、落ちないこと）
-- ============================================================================
SELECT * FROM type_test WHERE 1 = 0;


-- ============================================================================
-- [ブロック4] CSV 書き出し → 読み込み（ラウンドトリップ）
-- ----------------------------------------------------------------------------
-- CSVは型が落ちる（auto_detectで推論）。NULLと空文字の区別も失われる。
-- ============================================================================
COPY (SELECT * FROM type_test) TO '{MYPATH}\test_out.csv' (HEADER);
SELECT * FROM read_csv('{MYPATH}\test_out.csv', header = true,
                       auto_detect = true);


-- ============================================================================
-- [ブロック5] 文字列テーブルのCSV往復（引用符・改行・空文字の扱い確認）
-- ============================================================================
COPY (SELECT * FROM string_test) TO '{MYPATH}\test_str_out.csv' (HEADER);
SELECT * FROM read_csv('{MYPATH}\test_str_out.csv', header = true,
                       auto_detect = true);


-- ============================================================================
-- [ブロック6] Parquet 書き出し → 読み込み（ラウンドトリップ）
-- ----------------------------------------------------------------------------
-- Parquetは型が保持される。DECIMAL/UUID/配列は読み込み時も #VALUE!。
-- NULL が正しく往復することも確認する。
-- ============================================================================
COPY (SELECT * FROM type_test) TO '{MYPATH}\test_out.parquet'
    (FORMAT PARQUET);
SELECT * FROM read_parquet('{MYPATH}\test_out.parquet');


-- ============================================================================
-- [ブロック7] 文字列テーブルのParquet往復（12バイト境界の再現確認）
-- ============================================================================
COPY (SELECT * FROM string_test) TO '{MYPATH}\test_str_out.parquet'
    (FORMAT PARQUET);
SELECT * FROM read_parquet('{MYPATH}\test_str_out.parquet');


-- ============================================================================
-- [ブロック8] valPtr=0 パス（validityビットマップを持たない列）
-- ----------------------------------------------------------------------------
-- NULLになり得ない列（定数式・NOT NULL制約）では
-- duckdb_vector_get_validity がNULLポインタを返し、
-- 「すべて有効」パスを通る。Debugログで valPtr=0 を確認する。
-- ============================================================================
SELECT 1 AS 定数int, 'abc' AS 定数str, TRUE AS 定数bool,
       1.5 AS 定数dbl, DATE '2024-01-01' AS 定数date;
-- ※ 1.5 はDECIMAL(2,1)型 → DECIMAL変換の実地テストでもある

DROP TABLE IF EXISTS notnull_test;
CREATE TABLE notnull_test (
    id   INTEGER NOT NULL,
    name VARCHAR NOT NULL
);
INSERT INTO notnull_test VALUES (1, 'a'), (2, 'b'), (3, 'c');
SELECT * FROM notnull_test;

SELECT * FROM (VALUES (1, 'x'), (2, 'y')) AS t(id, name);


-- ============================================================================
-- [ブロック9] SQLNULL型（typeId=36）の確認
-- ----------------------------------------------------------------------------
-- SELECT NULL のような型のないNULL列はSQLNULL型になる。
-- ただし前段のvalidityチェックでNULL行は先に弾かれるため、
-- ReadVectorValue の SqlNull ケースを通るかどうかが観察ポイント。
-- Debugに "SqlNull" が出るか、"NULL" パスで処理されるかを見る。
-- ============================================================================
SELECT NULL AS n;

SELECT NULL AS n UNION ALL SELECT NULL;

SELECT NULL AS n, 1 AS dummy;


-- ============================================================================
-- [ブロック10] DECIMAL変換の確認（小数リテラル・計算結果がDECIMALで返る）
-- ----------------------------------------------------------------------------
-- 1.5*3 のような式はDECIMALで返る。内部整数÷10^scaleでDouble表示されるか確認。
-- ============================================================================
SELECT 1.5 * 3 AS dec_mul,        -- DECIMAL → 4.5
       1.1 + 2.2 AS dec_add,      -- DECIMAL → 3.3（浮動小数誤差なしで出るはず）
       123.45::DECIMAL(10,2) AS dec_wide,
       -9.99::DECIMAL(38,4) AS dec_huge;  -- width>18 → int128内部型
