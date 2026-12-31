VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "DuckDBAccess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' DuckDB C API 定数（ヘッダ duckdb.h 準拠）
Private Const DuckDBSuccess As Long = 0
Private Const DuckDBTypeBoolean As Long = 1
Private Const DuckDBTypeTinyInt As Long = 2
Private Const DuckDBTypeSmallInt As Long = 3
Private Const DuckDBTypeInteger As Long = 4
Private Const DuckDBTypeBigInt As Long = 5
Private Const DuckDBTypeFloat As Long = 10
Private Const DuckDBTypeDouble As Long = 11
Private Const DuckDBTypeTimestamp As Long = 12
Private Const DuckDBTypeDate As Long = 13
Private Const DuckDBTypeTime As Long = 14
Private Const DuckDBTypeHugeInt As Long = 16
Private Const DuckDBTypeVarchar As Long = 17
Private Const DuckDBTypeDecimal As Long = 19
Private Const DuckDBTypeSqlNull As Long = 36

Private Declare PtrSafe Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName As String) As LongPtr
Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef Dest As Any, ByRef Source As Any, ByVal Length As LongPtr)
Private Declare PtrSafe Sub duckdb_free Lib "duckdb.dll" (ByVal ptr As LongPtr)
Private Declare PtrSafe Function duckdb_library_version Lib "duckdb.dll" () As LongPtr

' DB / 接続 / クエリ関連
Private Declare PtrSafe Function duckdb_open Lib "duckdb.dll" (ByVal path As LongPtr, ByRef out_db As LongPtr) As Long
Private Declare PtrSafe Function duckdb_close Lib "duckdb.dll" (ByRef db As LongPtr) As Long
Private Declare PtrSafe Function duckdb_connect Lib "duckdb.dll" (ByVal db As LongPtr, ByRef out_conn As LongPtr) As Long
Private Declare PtrSafe Function duckdb_disconnect Lib "duckdb.dll" (ByRef conn As LongPtr) As Long
Private Declare PtrSafe Function duckdb_query Lib "duckdb.dll" (ByVal conn As LongPtr, ByVal query As LongPtr, ByVal out_result As LongPtr) As Long
Private Declare PtrSafe Sub duckdb_destroy_result Lib "duckdb.dll" (ByVal result As LongPtr)
Private Declare PtrSafe Function duckdb_result_error Lib "duckdb.dll" (ByVal result As LongPtr) As LongPtr
Private Declare PtrSafe Function duckdb_rows_changed Lib "duckdb.dll" (ByVal result As LongPtr) As LongLong

' 結果メタデータ・チャンク取得関連
Private Declare PtrSafe Function duckdb_column_count Lib "duckdb.dll" (ByVal result As LongPtr) As LongLong
Private Declare PtrSafe Function duckdb_column_name Lib "duckdb.dll" (ByVal result As LongPtr, ByVal col As LongLong) As LongPtr
Private Declare PtrSafe Function duckdb_result_chunk_count Lib "duckdb.dll" (ByVal result As LongPtr) As LongLong
Private Declare PtrSafe Function duckdb_result_get_chunk Lib "duckdb.dll" (ByVal result As LongPtr, ByVal chunk_index As LongLong) As LongPtr
Private Declare PtrSafe Sub duckdb_destroy_data_chunk Lib "duckdb.dll" (ByRef chunk As LongPtr)
Private Declare PtrSafe Function duckdb_data_chunk_get_size Lib "duckdb.dll" (ByVal chunk As LongPtr) As LongLong
Private Declare PtrSafe Function duckdb_data_chunk_get_column_count Lib "duckdb.dll" (ByVal chunk As LongPtr) As LongLong
Private Declare PtrSafe Function duckdb_data_chunk_get_vector Lib "duckdb.dll" (ByVal chunk As LongPtr, ByVal col_idx As LongLong) As LongPtr

' ベクタ（列データ・NULL判定・型）取得関連
Private Declare PtrSafe Function duckdb_vector_get_column_type Lib "duckdb.dll" (ByVal vector As LongPtr) As LongPtr
Private Declare PtrSafe Function duckdb_get_type_id Lib "duckdb.dll" (ByVal logical_type As LongPtr) As Long
Private Declare PtrSafe Sub duckdb_destroy_logical_type Lib "duckdb.dll" (ByRef type_ptr As LongPtr)
Private Declare PtrSafe Function duckdb_decimal_scale Lib "duckdb.dll" (ByVal type_ptr As LongPtr) As Byte
Private Declare PtrSafe Function duckdb_decimal_internal_type Lib "duckdb.dll" (ByVal type_ptr As LongPtr) As Long
Private Declare PtrSafe Function duckdb_vector_get_data Lib "duckdb.dll" (ByVal vector As LongPtr) As LongPtr
Private Declare PtrSafe Function duckdb_vector_get_validity Lib "duckdb.dll" (ByVal vector As LongPtr) As LongPtr
Private Declare PtrSafe Function duckdb_validity_row_is_valid Lib "duckdb.dll" (ByVal validity As LongPtr, ByVal Row As LongLong) As Byte

' Appender関連
Private Declare PtrSafe Function duckdb_appender_create Lib "duckdb.dll" (ByVal conn As LongPtr, ByVal schema As LongPtr, ByVal table As LongPtr, ByRef out_appender As LongPtr) As Long
Private Declare PtrSafe Function duckdb_appender_end_row Lib "duckdb.dll" (ByVal appender As LongPtr) As Long
Private Declare PtrSafe Function duckdb_appender_flush Lib "duckdb.dll" (ByVal appender As LongPtr) As Long
Private Declare PtrSafe Function duckdb_appender_destroy Lib "duckdb.dll" (ByRef appender As LongPtr) As Long
Private Declare PtrSafe Function duckdb_appender_error Lib "duckdb.dll" (ByVal appender As LongPtr) As LongPtr
Private Declare PtrSafe Function duckdb_append_null Lib "duckdb.dll" (ByVal appender As LongPtr) As Long
Private Declare PtrSafe Function duckdb_append_bool Lib "duckdb.dll" (ByVal appender As LongPtr, ByVal val As Byte) As Long
Private Declare PtrSafe Function duckdb_append_int64 Lib "duckdb.dll" (ByVal appender As LongPtr, ByVal val As LongLong) As Long
Private Declare PtrSafe Function duckdb_append_double Lib "duckdb.dll" (ByVal appender As LongPtr, ByVal val As Double) As Long
Private Declare PtrSafe Function duckdb_append_date Lib "duckdb.dll" (ByVal appender As LongPtr, ByVal val As Long) As Long
Private Declare PtrSafe Function duckdb_append_time Lib "duckdb.dll" (ByVal appender As LongPtr, ByVal val As LongLong) As Long
Private Declare PtrSafe Function duckdb_append_timestamp Lib "duckdb.dll" (ByVal appender As LongPtr, ByVal val As LongLong) As Long
Private Declare PtrSafe Function duckdb_append_varchar Lib "duckdb.dll" (ByVal appender As LongPtr, ByVal val As LongPtr) As Long

Private Const TYPE_INFER_ROWS As Long = 500

Private FDll As LongPtr
Private FSQL As String
Private FDB As LongPtr
Private FConn As LongPtr
Private FHasHeader As Boolean
Private FQueryMode As Boolean

' duckdb_string_t(16バイト) 短い文字列(<=12バイト)はインライン格納
Private Type DuckDBStringShort
    strLen As Long
    inlined(0 To 11) As Byte
End Type

' duckdb_string_t(16バイト) 長い文字列は先頭4バイトのプレフィックス+ポインタ
Private Type DuckDBStringLong
    strLen As Long
    prefix(0 To 3) As Byte
    ptr As LongPtr
End Type

' 1列分のデータの一括コピー先（列の型に対応する配列だけを使用する）
Private Type VectorBuffer
    byt() As Byte
    i16() As Integer
    i32() As Long
    i64() As LongLong
    flt() As Single
    dbl() As Double
    str() As DuckDBStringShort
End Type

'*****************************************************************************
'[概要] コンストラクタ
'[引数] なし
'[戻値] なし
'*****************************************************************************
Private Sub Class_Initialize()
    Dim strDll As String
    FHasHeader = True
    FQueryMode = False
    FDll = LoadLibrary("duckdb.dll")
    If FDll = 0 Then
        strDll = GetSetting(REGKEY, "KEY", "DllFolder", "")
        If strDll = "" Then
            FDll = LoadLibrary(ThisWorkbook.path & "\duckdb.dll")
        Else
            If LCase(Right(strDll, 4)) <> ".dll" Then
                strDll = strDll & IIf(Right(strDll, 1) = "\", "", "\") & "duckdb.dll"
            End If
            FDll = LoadLibrary(strDll)
        End If
    End If

    If OpenDB() <> DuckDBSuccess Then Call Err.Raise(513, , "DuckDBのオープンに失敗しました")
End Sub

'*****************************************************************************
'[概要] デストラクタ
'[引数] なし
'[戻値] なし
'*****************************************************************************
Private Sub Class_Terminate()
    Call CloseDB
    If FDll <> 0 Then Call FreeLibrary(FDll)
End Sub

'*****************************************************************************
'[概要] データベースを開いてコネクションを取得する
'[引数] なし
'[戻値] 成功時0(DuckDBSuccess)
'*****************************************************************************
Private Function OpenDB() As Long
    OpenDB = duckdb_open(0, FDB)
    If OpenDB = DuckDBSuccess Then
        OpenDB = duckdb_connect(FDB, FConn)
    End If
End Function

'*****************************************************************************
'[概要] コネクションを切断してデータベースを閉じる
'[引数] なし
'[戻値] なし
'*****************************************************************************
Private Sub CloseDB()
    If FConn <> 0 Then Call duckdb_disconnect(FConn)
    If FDB <> 0 Then Call duckdb_close(FDB)
End Sub

'*****************************************************************************
'[プロパティ] SQL
'[引数] なし
'*****************************************************************************
Public Property Get SQL() As String
    SQL = FSQL
End Property
Public Property Let SQL(ByVal strSQL As String)
    FSQL = strSQL
End Property

'*****************************************************************************
'[プロパティ] 結果の先頭行に列名（見出し）を含めるか
'[引数] True:含める、False:含めない
'*****************************************************************************
Public Property Let HasHeader(ByVal blnValue As Boolean)
    FHasHeader = blnValue
End Property

'*****************************************************************************
'[プロパティ] クエリ用途モード（Trueの時、NULLはEmptyではなく#NULL!エラーとして返す）
'[引数] True:クエリ用途、False:通常
'*****************************************************************************
Public Property Let QueryMode(ByVal blnValue As Boolean)
    FQueryMode = blnValue
End Property

'*****************************************************************************
'[概要] DuckDBライブラリ（duckdb.dll）のバージョンを取得する
'[引数] なし
'[戻値] DuckDBのバージョン文字列（例：v1.4.4）
'*****************************************************************************
Public Function GetLibraryVersion() As String
    GetLibraryVersion = UTF8ToString(duckdb_library_version())
End Function

'*****************************************************************************
'[概要] 更新系またはDDLのSQLを実行する
'[引数] SQL
'[戻値] 更新系SQLの時、更新レコード数（SELECTやDDLでは0）
'*****************************************************************************
Public Function Execute(Optional ByVal strSQL As String = "") As Long
    Dim res As LongPtr ' duckdb_result 構造体バッファ（環境に合わせて十分なサイズを確保）
    Dim resBuf(0 To 255) As LongPtr

    If strSQL = "" Then strSQL = FSQL

    On Error GoTo ErrHandle
    res = VarPtr(resBuf(0))
    If duckdb_query(FConn, StrPtr(StringToUTF8(strSQL)), res) <> DuckDBSuccess Then
        Call Err.Raise(513, , UTF8ToString(duckdb_result_error(res)))
    End If

    Execute = CLng(duckdb_rows_changed(res))
    Call duckdb_destroy_result(res)
    Exit Function
ErrHandle:
    Call duckdb_destroy_result(res)
    Call Err.Raise(Err.Number, Err.Source, Err.Description)
End Function

'*****************************************************************************
'[概要] SQLのSELECT文を実行し結果をセルに設定する
'[引数] 結果を設定するセル、SQL
'[戻値] SQL結果のレコード数
'*****************************************************************************
Public Function ExecuteToRange(ByRef objRange As Range, Optional ByVal strSQL As String = "") As Long
    Dim vData As Variant
    vData = ExecuteToArray(strSQL)
    Set objRange = objRange.Resize(UBound(vData, 1) - LBound(vData, 1) + 1, UBound(vData, 2) - LBound(vData, 2) + 1)
    objRange.Value = vData
    ExecuteToRange = UBound(vData, 1)
End Function

'*****************************************************************************
'[概要] SQLのSELECT文を実行し結果を2次元配列の表で取得する
'[引数] SQL
'[戻値] 実行結果の2次元配列
'*****************************************************************************
Public Function ExecuteToArray(Optional ByVal strSQL As String = "") As Variant
    Dim resBuf(0 To 255) As LongPtr
    Dim res As LongPtr
    Dim colCount As Long, chunkCount As Long, totalRows As Long
    Dim cIdx As Long, rBase As Long, rowInChunk As Long, x As Long, y As Long
    Dim chunk As LongPtr, chunkSize As Long, vec As LongPtr, lType As LongPtr, typeId As Long
    Dim dataPtr As LongPtr, valPtr As LongPtr
    Dim lngScale As Long, lngDecType As Long, loadTypeId As Long
    Dim buf As VectorBuffer
    Dim vData() As Variant

    If strSQL = "" Then strSQL = FSQL

    On Error GoTo ErrHandle
    res = VarPtr(resBuf(0))
    If duckdb_query(FConn, StrPtr(StringToUTF8(strSQL)), res) <> DuckDBSuccess Then
        Call Err.Raise(513, , UTF8ToString(duckdb_result_error(res)))
    End If

    colCount = CLng(duckdb_column_count(res))
    chunkCount = CLng(duckdb_result_chunk_count(res))

    ' 総行数を集計
    For cIdx = 0 To chunkCount - 1
        chunk = duckdb_result_get_chunk(res, cIdx)
        totalRows = totalRows + CLng(duckdb_data_chunk_get_size(chunk))
        Call duckdb_destroy_data_chunk(chunk)
    Next

    ' 見出しなしで明細行が0件の場合は#N/Aを返す
    If Not FHasHeader And totalRows = 0 Then
        Call duckdb_destroy_result(res)
        ExecuteToArray = CVErr(xlErrNA)
        Exit Function
    End If

    If FHasHeader Then
        ReDim vData(0 To totalRows, 1 To colCount)
    Else
        ReDim vData(1 To totalRows, 1 To colCount)
    End If

    If FHasHeader Then
        For x = 1 To colCount
            vData(0, x) = UTF8ToString(duckdb_column_name(res, x - 1))
        Next
    End If

    rBase = 1
    For cIdx = 0 To chunkCount - 1
        chunk = duckdb_result_get_chunk(res, cIdx)
        chunkSize = CLng(duckdb_data_chunk_get_size(chunk))
        
        For x = 1 To colCount
            vec = duckdb_data_chunk_get_vector(chunk, x - 1)
            lType = duckdb_vector_get_column_type(vec)
            typeId = duckdb_get_type_id(lType)
            dataPtr = duckdb_vector_get_data(vec)
            valPtr = duckdb_vector_get_validity(vec)
            ' DECIMALは内部整数型とスケールを取得し、コピーは内部型で行う
            lngScale = 0
            lngDecType = 0
            loadTypeId = typeId
            If typeId = DuckDBTypeDecimal Then
                lngScale = duckdb_decimal_scale(lType)
                lngDecType = duckdb_decimal_internal_type(lType)
                loadTypeId = lngDecType
            End If
            Call LoadVector(buf, dataPtr, loadTypeId, chunkSize)
            
            For rowInChunk = 0 To chunkSize - 1
                y = rBase + rowInChunk
                If valPtr = 0 Then
                    ' バリデーションポインタがNULLなら、すべて有効
                    vData(y, x) = ReadVectorValue(buf, typeId, rowInChunk, lngScale, lngDecType)
                Else
                    ' バリデーションポインタがある場合、NULLチェック
                    If duckdb_validity_row_is_valid(valPtr, rowInChunk) = 0 Then
                        vData(y, x) = IIf(FQueryMode, CVErr(xlErrNull), Empty)
                    Else
                        vData(y, x) = ReadVectorValue(buf, typeId, rowInChunk, lngScale, lngDecType)
                    End If
                End If
            Next
            Call duckdb_destroy_logical_type(lType)
        Next
        
        rBase = rBase + chunkSize
        Call duckdb_destroy_data_chunk(chunk)
    Next
    
    Call duckdb_destroy_result(res)
    ExecuteToArray = vData
    Exit Function
ErrHandle:
    Call duckdb_destroy_result(res)
    Call Err.Raise(Err.Number, Err.Source, Err.Description)
End Function

'*****************************************************************************
'[概要] ベクタのデータ領域を型に応じた配列へ一括コピーする
'       （CopyMemoryは環境により1回の呼び出しが非常に遅いため、1列につき1回にまとめる）
'[引数] コピー先、データ領域ポインタ、型ID、行数
'[戻値] なし
'*****************************************************************************
Private Sub LoadVector(ByRef buf As VectorBuffer, ByVal dataPtr As LongPtr, ByVal typeId As Long, ByVal lngCount As Long)
    If lngCount <= 0 Then Exit Sub
    Select Case typeId
        Case DuckDBTypeTinyInt, DuckDBTypeBoolean
            ReDim buf.byt(0 To lngCount - 1)
            Call CopyMemory(ByVal VarPtr(buf.byt(0)), ByVal dataPtr, lngCount * LenB(buf.byt(0)))
        Case DuckDBTypeSmallInt
            ReDim buf.i16(0 To lngCount - 1)
            Call CopyMemory(ByVal VarPtr(buf.i16(0)), ByVal dataPtr, lngCount * LenB(buf.i16(0)))
        Case DuckDBTypeInteger, DuckDBTypeDate
            ReDim buf.i32(0 To lngCount - 1)
            Call CopyMemory(ByVal VarPtr(buf.i32(0)), ByVal dataPtr, lngCount * LenB(buf.i32(0)))
        Case DuckDBTypeBigInt, DuckDBTypeTime, DuckDBTypeTimestamp
            ReDim buf.i64(0 To lngCount - 1)
            Call CopyMemory(ByVal VarPtr(buf.i64(0)), ByVal dataPtr, lngCount * LenB(buf.i64(0)))
        Case DuckDBTypeHugeInt
            '1行につき下位64bit、上位64bitの順に2要素
            ReDim buf.i64(0 To lngCount * 2 - 1)
            Call CopyMemory(ByVal VarPtr(buf.i64(0)), ByVal dataPtr, lngCount * 2 * LenB(buf.i64(0)))
        Case DuckDBTypeFloat
            ReDim buf.flt(0 To lngCount - 1)
            Call CopyMemory(ByVal VarPtr(buf.flt(0)), ByVal dataPtr, lngCount * LenB(buf.flt(0)))
        Case DuckDBTypeDouble
            ReDim buf.dbl(0 To lngCount - 1)
            Call CopyMemory(ByVal VarPtr(buf.dbl(0)), ByVal dataPtr, lngCount * LenB(buf.dbl(0)))
        Case DuckDBTypeVarchar
            ReDim buf.str(0 To lngCount - 1)
            Call CopyMemory(ByVal VarPtr(buf.str(0)), ByVal dataPtr, lngCount * LenB(buf.str(0)))
    End Select
End Sub

'*****************************************************************************
'[概要] 一括コピー済みの配列から指定行の値を読み取る
'[引数] LoadVectorでコピーした配列、型ID、行番号(0始まり)、DECIMALのスケール、DECIMALの内部型
'[戻値] 読み取った値
'*****************************************************************************
Private Function ReadVectorValue(ByRef buf As VectorBuffer, ByVal typeId As Long, ByVal idx As Long, _
                                 Optional ByVal lngScale As Long = 0, Optional ByVal lngDecType As Long = 0) As Variant
    On Error GoTo ConvError
    Dim i64 As LongLong, i64Hi As LongLong, byt As Byte
    Select Case typeId
        Case DuckDBTypeTinyInt
            'int8を読み取る(VBAのByteは符号なしなので128以上は-256で符号付きに補正)
            byt = buf.byt(idx)
            ReadVectorValue = CLng(IIf(byt > 127, byt - 256, byt))
        Case DuckDBTypeSmallInt
            'int16はVBAのInteger(符号付き2バイト)にそのままコピーできる
            ReadVectorValue = CLng(buf.i16(idx))
        Case DuckDBTypeInteger
            ReadVectorValue = buf.i32(idx)
        Case DuckDBTypeBigInt
            ReadVectorValue = buf.i64(idx)
        Case DuckDBTypeHugeInt
            '128bit整数: 下位64bitの符号と上位64bitが一致する（BIGINTに収まる）場合だけ値を返す
            i64 = buf.i64(idx * 2)
            i64Hi = buf.i64(idx * 2 + 1)
            If (i64 < 0 And i64Hi <> -1) Or (i64 >= 0 And i64Hi <> 0) Then
                ReadVectorValue = CVErr(xlErrNum)
            Else
                ReadVectorValue = i64
            End If
        Case DuckDBTypeDouble
            ReadVectorValue = buf.dbl(idx)
        Case DuckDBTypeFloat
            ReadVectorValue = buf.flt(idx)
        Case DuckDBTypeBoolean
            ReadVectorValue = (buf.byt(idx) <> 0)
        Case DuckDBTypeDate
            '1970-01-01からの日数(int32)を日付に変換
            ReadVectorValue = DateSerial(1970, 1, 1) + buf.i32(idx)
        Case DuckDBTypeTime
            '00:00:00からのマイクロ秒(int64)を時刻に変換
            ReadVectorValue = CDate(buf.i64(idx) / 86400000000#)
        Case DuckDBTypeTimestamp
            '1970-01-01 00:00:00(UTC)からのマイクロ秒(int64)を日時に変換
            ReadVectorValue = #1/1/1970# + buf.i64(idx) / 86400000000#
        Case DuckDBTypeVarchar
            '数値・日付に見える文字列がセル書き込み時に自動変換されないよう先頭に'を付ける
            ReadVectorValue = ReadDuckString(buf.str(idx))
            If ReadVectorValue <> "" And Not FQueryMode Then
                ReadVectorValue = "'" & ReadVectorValue
            End If
        Case DuckDBTypeDecimal
            '固定小数点: 内部整数(型はlngDecType)を10^lngScaleで割ってDouble化
            Select Case lngDecType
                Case DuckDBTypeSmallInt
                    ReadVectorValue = buf.i16(idx) / 10 ^ lngScale
                Case DuckDBTypeInteger
                    ReadVectorValue = buf.i32(idx) / 10 ^ lngScale
                Case DuckDBTypeBigInt
                    ReadVectorValue = buf.i64(idx) / 10 ^ lngScale
                Case DuckDBTypeHugeInt
                    'int128をDouble近似: 下位が負なら上位に+1して借り上げ（符号付きのまま正確に合成できる）
                    i64 = buf.i64(idx * 2)
                    i64Hi = buf.i64(idx * 2 + 1)
                    If i64 < 0 Then i64Hi = i64Hi + 1
                    ReadVectorValue = (i64Hi * 18446744073709551616# + i64) / 10 ^ lngScale
            End Select
        Case DuckDBTypeSqlNull
            ReadVectorValue = IIf(FQueryMode, CVErr(xlErrNull), Empty)
        Case Else
            '未対応の型（DECIMAL・UUID・ネスト型等）は空白ではなく#VALUE!として返す
            ReadVectorValue = CVErr(xlErrValue)
    End Select
    Exit Function
ConvError:
    '変換時の例外（日時範囲外のオーバーフロー等）は中断せず#VALUE!として返す
    ReadVectorValue = CVErr(xlErrValue)
End Function

'*****************************************************************************
'[概要] duckdb_string_t構造体から文字列を取得する
'[引数] duckdb_string_t構造体
'[戻値] 取得した文字列
'*****************************************************************************
Private Function ReadDuckString(ByRef s As DuckDBStringShort) As String
    If s.strLen <= 0 Then Exit Function
    If s.strLen <= 12 Then
        ReadDuckString = UTF8ToString(VarPtr(s.inlined(0)), s.strLen)
    Else
        Dim sl As DuckDBStringLong
        LSet sl = s '共用体ビューの切り替え(16バイトをそのまま転送)
        ReadDuckString = UTF8ToString(sl.ptr, s.strLen)
    End If
End Function

'*****************************************************************************
'[概要] テンポラリテーブル名と範囲のDictionaryをもとに、テンポラリテーブルを順に作成する
'[引数] テーブル名と（範囲, 参照文字列）のDictionary、SQL（列名の出現判定に使用）、True:SQLに出現する列のみ、False:全列
'[戻値] なし
'*****************************************************************************
Public Sub CreateTempTables(ByRef objTempTableRanges As Object, ByVal strSQL As String, ByVal blnSelectOnly As Boolean)
    Dim objTempKey As Variant
    Dim vItem As Variant
    For Each objTempKey In objTempTableRanges.Keys
        vItem = objTempTableRanges(objTempKey)
        Call CreateTempTable(CStr(objTempKey), vItem(0), strSQL, blnSelectOnly)
    Next
End Sub

'*****************************************************************************
'[概要] データをTEMPテーブルに投入する
'       blnSelectOnlyがTrueならSQLに列名が出現する列だけを対象とする（該当なしの場合は全列）
'[引数] テーブル名、投入元のデータ(2次元配列。1行目を列名、2行目以降をデータとする)、SQL（列名の出現判定に使用）、True:SQLに出現する列のみ、False:全列
'[戻値] なし
'*****************************************************************************
Private Sub CreateTempTable(ByVal strName As String, ByRef vTableData As Variant, ByVal strSourceSQL As String, ByVal blnSelectOnly As Boolean)
    Dim strTypes() As String
    Dim lngSrcCols() As Long
    Dim lngSelCount As Long
    Dim strCols As String
    Dim strErr As String
    Dim strSQL As String
    Dim resBuf(0 To 255) As LongPtr
    Dim res As LongPtr
    Dim app As LongPtr
    Dim lngRow As Long, lngCol As Long
    Dim lngRowCount As Long, lngColCount As Long

On Error GoTo ErrHandle
    lngRowCount = UBound(vTableData, 1)
    lngColCount = UBound(vTableData, 2)

    If blnSelectOnly Then lngSelCount = DBHelper.FindSourceCols(vTableData, lngColCount, strSourceSQL, lngSrcCols)
    If lngSelCount = 0 Then
        ReDim lngSrcCols(1 To lngColCount)
        For lngCol = 1 To lngColCount
            lngSrcCols(lngCol) = lngCol
        Next
        lngSelCount = lngColCount
    End If

    ' 対象列数分の型配列を確保
    ReDim strTypes(1 To lngSelCount)
    For lngCol = 1 To lngSelCount
        strTypes(lngCol) = InferColumnType(vTableData, lngSrcCols(lngCol), Application.Min(lngRowCount, TYPE_INFER_ROWS))

        ' 例："col1" TEXT, "col2" INTEGER, ...
        If strCols <> "" Then
            strCols = strCols & ", "
        End If
        strCols = strCols & """" & CStr(vTableData(1, lngSrcCols(lngCol))) & """ " & strTypes(lngCol)
    Next

    ' テーブル作成SQLを組み立て
    strSQL = "CREATE TEMP TABLE """ & strName & """ (" & strCols & ")"
    res = VarPtr(resBuf(0))
    If duckdb_query(FConn, StrPtr(StringToUTF8(strSQL)), res) <> DuckDBSuccess Then
        strErr = UTF8ToString(duckdb_result_error(res))
        Call duckdb_destroy_result(res)
        Call Err.Raise(513, , strErr)
    End If
    Call duckdb_destroy_result(res)

    ' Appenderを使ってデータを挿入
    If duckdb_appender_create(FConn, 0, StrPtr(StringToUTF8(strName)), app) <> DuckDBSuccess Then Call Err.Raise(513, , "Appenderの作成に失敗しました")
    For lngRow = 2 To lngRowCount
        For lngCol = 1 To lngSelCount
            If AppendValue(app, vTableData(lngRow, lngSrcCols(lngCol)), strTypes(lngCol)) <> DuckDBSuccess Then Call Err.Raise(513, , UTF8ToString(duckdb_appender_error(app)))
        Next
        If duckdb_appender_end_row(app) <> DuckDBSuccess Then Call Err.Raise(513, , UTF8ToString(duckdb_appender_error(app)))
    Next
    If duckdb_appender_flush(app) <> DuckDBSuccess Then Call Err.Raise(513, , UTF8ToString(duckdb_appender_error(app)))
    Call duckdb_appender_destroy(app)
    Exit Sub
ErrHandle:
    If app <> 0 Then Call duckdb_appender_destroy(app)
    Call Err.Raise(Err.Number, Err.Source, Err.Description)
End Sub

'*****************************************************************************
'[概要] SQL内の{{範囲}}を、範囲のデータから作成したテンポラリテーブル名（ダブルクオート付き）に置換する
'       テンポラリテーブルは作成せず、テーブル名をKeyとして（データ配列, 参照文字列）の配列をDictionaryに格納する（同じ名前は1回だけ格納する）
'[引数] 置換前のSQL、参照を評価する基準のシート、テーブル名と（データ配列, 参照文字列）のDictionary（出力）
'[戻値] 置換後のSQL（解決できない{{...}}は残す）
'*****************************************************************************
Public Function ReplaceTempTableRef(ByVal strSQL As String, ByRef objSheet As Worksheet, ByRef objTempTableRanges As Object) As String
    ReplaceTempTableRef = DBHelper.ReplaceTempTableRef(strSQL, objSheet, objTempTableRanges)
End Function

'*****************************************************************************
'[概要] 列の値からDuckDBの列型を推論する（日付・時刻は DATE / TIME / TIMESTAMP を判定）
'[引数] 値の2次元配列、列番号、判定終了行（見出しの次の行から判定する）
'[戻値] DuckDBの型名
'*****************************************************************************
Private Function InferColumnType(ByRef vData As Variant, ByVal lngCol As Long, ByVal lngLast As Long) As String
    Dim lngRow As Long, v As Variant, strKind As String, strKinds As String
    Dim blnDay As Boolean, blnTime As Boolean
    blnDay = True
    blnTime = True
    ' 明細行（行番号2）から判定終了行までループ
    For lngRow = 2 To lngLast
        v = vData(lngRow, lngCol)
        strKind = DBHelper.GetCellKind(v)
        If strKind <> "" And InStr(strKinds, strKind) = 0 Then
            strKinds = strKinds & strKind
        End If
        If strKind = "T" Then
            If CDbl(v) <> Int(CDbl(v)) Then blnDay = False
            If Int(CDbl(v)) <> 0 Then blnTime = False
        End If
    Next
    Select Case strKinds
    Case "B"
        InferColumnType = "BOOLEAN"
    Case "I"
        InferColumnType = "BIGINT"
    Case "D", "DI", "ID"
        InferColumnType = "DOUBLE"
    Case "T"
        Select Case True
        Case blnDay
            InferColumnType = "DATE"
        Case blnTime
            InferColumnType = "TIME"
        Case Else
            InferColumnType = "TIMESTAMP"
        End Select
    Case Else
        InferColumnType = "VARCHAR"
    End Select
End Function

'*****************************************************************************
'[概要] 値を列型に応じて変換し、Appenderに追加する（空の値はNULLとして追加）
'[引数] Appender、値、DuckDBの型名
'[戻値] DuckDBの処理結果（0:成功）
'*****************************************************************************
Private Function AppendValue(ByVal app As LongPtr, ByVal v As Variant, ByVal strType As String) As Long
    If IsError(v) Or IsEmpty(v) Then
        AppendValue = duckdb_append_null(app)
    ElseIf VarType(v) = vbString And v = "" Then
        AppendValue = duckdb_append_null(app)
    Else
        Select Case strType
        Case "BOOLEAN"
            AppendValue = duckdb_append_bool(app, IIf(CBool(v), 1, 0))
        Case "BIGINT"
            If CDbl(v) <> Int(CDbl(v)) Then
                Call Err.Raise(13, , "BIGINT列に小数が含まれています")
            End If
            AppendValue = duckdb_append_int64(app, CLngLng(CDbl(v)))
        Case "DOUBLE"
            AppendValue = duckdb_append_double(app, CDbl(v))
        Case "DATE"
            If CDbl(v) <> Int(CDbl(v)) Then
                Call Err.Raise(13, , "DATE列に時刻が含まれています")
            End If
            AppendValue = duckdb_append_date(app, CLng(Int(CDbl(v))) - CLng(DateSerial(1970, 1, 1)))
        Case "TIME"
            AppendValue = duckdb_append_time(app, CLngLng(Round((CDbl(v) - Int(CDbl(v))) * 86400000000#)))
        Case "TIMESTAMP"
            AppendValue = duckdb_append_timestamp(app, CLngLng(Round((CDbl(v) - CDbl(DateSerial(1970, 1, 1))) * 86400000000#)))
        Case Else
            AppendValue = duckdb_append_varchar(app, StrPtr(StringToUTF8(CStr(v))))
        End Select
    End If
End Function

