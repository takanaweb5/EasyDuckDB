VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SQLiteAccess"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' SQLite3 C API 定数（winsqlite3.dll: OS標準搭載のためパス解決・LoadLibraryは不要）
Private Const SQLITE_OK As Long = 0
Private Const SQLITE_ROW As Long = 100
Private Const SQLITE_DONE As Long = 101
Private Const SQLITE_INTEGER As Long = 1
Private Const SQLITE_FLOAT As Long = 2
Private Const SQLITE_TEXT As Long = 3
Private Const SQLITE_BLOB As Long = 4
Private Const SQLITE_NULL As Long = 5
Private Const SQLITE_TRANSIENT As Long = -1 '文字列をSQLite側にコピーさせる指定

Private Const TYPE_INFER_ROWS As Long = 500

' DB / ステートメント関連
Private Declare PtrSafe Function sqlite3_open Lib "winsqlite3.dll" (ByVal filename As LongPtr, ByRef ppDb As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_close Lib "winsqlite3.dll" (ByVal DB As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_errmsg Lib "winsqlite3.dll" (ByVal DB As LongPtr) As LongPtr
Private Declare PtrSafe Function sqlite3_exec Lib "winsqlite3.dll" (ByVal DB As LongPtr, ByVal sql As LongPtr, ByVal callback As LongPtr, ByVal arg As LongPtr, ByRef errmsg As LongPtr) As Long
Private Declare PtrSafe Sub sqlite3_free Lib "winsqlite3.dll" (ByVal ptr As LongPtr)
Private Declare PtrSafe Function sqlite3_changes Lib "winsqlite3.dll" (ByVal DB As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_libversion Lib "winsqlite3.dll" () As LongPtr

' プリペアドステートメント関連
Private Declare PtrSafe Function sqlite3_prepare_v2 Lib "winsqlite3.dll" (ByVal DB As LongPtr, ByVal zSql As LongPtr, ByVal nByte As Long, ByRef ppStmt As LongPtr, ByVal pzTail As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_step Lib "winsqlite3.dll" (ByVal stmt As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_reset Lib "winsqlite3.dll" (ByVal stmt As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_finalize Lib "winsqlite3.dll" (ByVal stmt As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_stmt_readonly Lib "winsqlite3.dll" (ByVal stmt As LongPtr) As Long

' 列情報関連
Private Declare PtrSafe Function sqlite3_column_count Lib "winsqlite3.dll" (ByVal stmt As LongPtr) As Long
Private Declare PtrSafe Function sqlite3_column_name Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal N As Long) As LongPtr
Private Declare PtrSafe Function sqlite3_column_type Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal col As Long) As Long
Private Declare PtrSafe Function sqlite3_column_int64 Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal col As Long) As LongLong
Private Declare PtrSafe Function sqlite3_column_double Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal col As Long) As Double
Private Declare PtrSafe Function sqlite3_column_text Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal col As Long) As LongPtr
Private Declare PtrSafe Function sqlite3_column_decltype Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal col As Long) As LongPtr

' バインド関連
Private Declare PtrSafe Function sqlite3_bind_null Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal idx As Long) As Long
Private Declare PtrSafe Function sqlite3_bind_int64 Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal idx As Long, ByVal val As LongLong) As Long
Private Declare PtrSafe Function sqlite3_bind_double Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal idx As Long, ByVal val As Double) As Long
Private Declare PtrSafe Function sqlite3_bind_text Lib "winsqlite3.dll" (ByVal stmt As LongPtr, ByVal idx As Long, ByVal val As LongPtr, ByVal n As Long, ByVal destructor As LongPtr) As Long

Private FSQL As String
Private FDB As LongPtr
Private FHasHeader As Boolean
Private FQueryMode As Boolean

'*****************************************************************************
'[概要] コンストラクタ
'[引数] なし
'[戻値] なし
'*****************************************************************************
Private Sub Class_Initialize()
    FHasHeader = True
    If OpenDB() <> SQLITE_OK Then Call Err.Raise(513, , "SQLiteのオープンに失敗しました")
End Sub

'*****************************************************************************
'[概要] デストラクタ
'[引数] なし
'[戻値] なし
'*****************************************************************************
Private Sub Class_Terminate()
    Call CloseDB
End Sub

'*****************************************************************************
'[概要] インメモリデータベースを開く（TEMPテーブル利用のため接続はクラス寿命中保持する）
'[引数] なし
'[戻値] 成功時0(SQLITE_OK)
'*****************************************************************************
Private Function OpenDB() As Long
    OpenDB = sqlite3_open(StrPtr(StringToUTF8(":memory:")), FDB)
End Function

'*****************************************************************************
'[概要] データベースを閉じる
'[引数] なし
'[戻値] なし
'*****************************************************************************
Private Sub CloseDB()
    If FDB <> 0 Then Call sqlite3_close(FDB)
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
'[概要] SQLiteライブラリ（winsqlite3.dll）のバージョンを取得する
'[引数] なし
'[戻値] SQLiteのバージョン文字列（例：3.46.1）
'*****************************************************************************
Public Function GetLibraryVersion() As String
    GetLibraryVersion = UTF8ToString(sqlite3_libversion())
End Function

'*****************************************************************************
'[概要] 更新系またはDDLのSQLを実行する
'[引数] SQL
'[戻値] 更新系SQLの時、更新レコード数（SELECTやDDLでは0）
'*****************************************************************************
Public Function Execute(Optional ByVal strSQL As String = "") As Long
    Dim pErr As LongPtr
    Dim strErr As String

    If strSQL = "" Then strSQL = FSQL
    ' SQL中のNBSP（改行しない空白）を通常の空白に置換する（Web等からコピーしたSQL対策）
    strSQL = Replace(strSQL, ChrW(&HA0), " ")

    If sqlite3_exec(FDB, StrPtr(StringToUTF8(strSQL)), 0, 0, pErr) <> SQLITE_OK Then
        If pErr <> 0 Then
            strErr = UTF8ToString(pErr)
            Call sqlite3_free(pErr)
        Else
            strErr = UTF8ToString(sqlite3_errmsg(FDB))
        End If
        Call Err.Raise(513, , strErr)
    End If
    Execute = sqlite3_changes(FDB)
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
'[概要] SQLのSELECT文を実行し結果を2次元配列の表で取得する（0行目は列名）
'[引数] SQL
'[戻値] 実行結果の2次元配列
'*****************************************************************************
Public Function ExecuteToArray(Optional ByVal strSQL As String = "") As Variant
    Dim stmt As LongPtr, stmtNext As LongPtr
    Dim colCount As Long, rowCount As Long
    Dim x As Long, y As Long
    Dim rc As Long
    Dim vData() As Variant
    Dim blnBool() As Boolean
    Dim blnDate() As Boolean
    Dim strUtf8 As String
    Dim pSql As LongPtr, pTail As LongPtr

    If strSQL = "" Then strSQL = FSQL
    ' SQL中のNBSP（改行しない空白）を通常の空白に置換する（Web等からコピーしたSQL対策）
    strSQL = Replace(strSQL, ChrW(&HA0), " ")

On Error GoTo ErrHandle
    ' 複数ステートメントを順に実行し、最後の文の結果を返す
    ' （UTF8文字列はpTailが指し続けるのでローカル変数に保持する）
    strUtf8 = StringToUTF8(strSQL)
    pSql = StrPtr(strUtf8)
    Do
        If sqlite3_prepare_v2(FDB, pSql, -1, stmtNext, VarPtr(pTail)) <> SQLITE_OK Then
            Call Err.Raise(513, , UTF8ToString(sqlite3_errmsg(FDB)))
        End If
        If stmtNext = 0 Then Exit Do

        ' 前の文が未実行なら実行してから破棄する（SELECT等の読み取り専用はそのまま破棄）
        If stmt <> 0 Then
            If sqlite3_stmt_readonly(stmt) = 0 Then
                rc = sqlite3_step(stmt)
                Do While rc = SQLITE_ROW
                    rc = sqlite3_step(stmt)
                Loop
                If rc <> SQLITE_DONE Then Call Err.Raise(513, , UTF8ToString(sqlite3_errmsg(FDB)))
            End If
            Call sqlite3_finalize(stmt)
        End If
        stmt = stmtNext
        stmtNext = 0

        ' 列を返さない文（ATTACH等）はその場で実行して完了させる
        If sqlite3_column_count(stmt) = 0 Then
            If sqlite3_step(stmt) <> SQLITE_DONE Then Call Err.Raise(513, , UTF8ToString(sqlite3_errmsg(FDB)))
            Call sqlite3_finalize(stmt)
            stmt = 0
        End If

        If pTail = 0 Or pTail <= pSql Then Exit Do
        pSql = pTail
    Loop

    ' 最後の文が結果を持たない場合は#N/Aを返す
    If stmt = 0 Then
        ExecuteToArray = CVErr(xlErrNA)
        Exit Function
    End If

    colCount = sqlite3_column_count(stmt)

    ' 行数を数えてからresetで先頭に戻し、確定した件数で配列を確保する
    rc = sqlite3_step(stmt)
    Do While rc = SQLITE_ROW
        rowCount = rowCount + 1
        rc = sqlite3_step(stmt)
    Loop
    If rc <> SQLITE_DONE Then Call Err.Raise(513, , UTF8ToString(sqlite3_errmsg(FDB)))
    Call sqlite3_reset(stmt)

    ' 見出しなしで明細行が0件の場合は#N/Aを返す
    If Not FHasHeader And rowCount = 0 Then
        Call sqlite3_finalize(stmt)
        ExecuteToArray = CVErr(xlErrNA)
        Exit Function
    End If

    If FHasHeader Then
        ReDim vData(0 To rowCount, 1 To colCount)
    Else
        ReDim vData(1 To rowCount, 1 To colCount)
    End If
    ReDim blnBool(1 To colCount)
    ReDim blnDate(1 To colCount)
    For x = 1 To colCount
        If FHasHeader Then
            vData(0, x) = UTF8ToString(sqlite3_column_name(stmt, x - 1))
        End If
        ' 宣言型がBOOLEANの列は読み出し時にTrue/Falseへ、DATE/TIMESTAMPの列は日付値へ戻す
        Select Case UCase$(UTF8ToString(sqlite3_column_decltype(stmt, x - 1)))
        Case "BOOLEAN"
            blnBool(x) = True
        Case "DATE", "TIMESTAMP"
            blnDate(x) = True
        End Select
    Next

    For y = 1 To rowCount
        rc = sqlite3_step(stmt)
        For x = 1 To colCount
            Select Case sqlite3_column_type(stmt, x - 1)
            Case SQLITE_INTEGER
                If blnBool(x) Then
                    vData(y, x) = (sqlite3_column_int64(stmt, x - 1) <> 0)
                ElseIf blnDate(x) Then
                    vData(y, x) = CDate(sqlite3_column_int64(stmt, x - 1))
                Else
                    vData(y, x) = sqlite3_column_int64(stmt, x - 1)
                End If
            Case SQLITE_FLOAT
                If blnDate(x) Then
                    vData(y, x) = CDate(sqlite3_column_double(stmt, x - 1))
                Else
                    vData(y, x) = sqlite3_column_double(stmt, x - 1)
                End If
            Case SQLITE_TEXT
                '数値・日付に見える文字列がセル書き込み時に自動変換されないよう先頭に'を付ける
                vData(y, x) = UTF8ToString(sqlite3_column_text(stmt, x - 1))
                If vData(y, x) <> "" And Not FQueryMode Then
                    vData(y, x) = "'" & vData(y, x)
                End If
            Case SQLITE_NULL
                vData(y, x) = IIf(FQueryMode, CVErr(xlErrNull), Empty)
            Case Else ' SQLITE_BLOB等
                vData(y, x) = CVErr(xlErrValue)
            End Select
        Next
    Next

    Call sqlite3_finalize(stmt)
    ExecuteToArray = vData
    Exit Function
ErrHandle:
    If stmt <> 0 Then Call sqlite3_finalize(stmt)
    If stmtNext <> 0 Then Call sqlite3_finalize(stmtNext)
    Call Err.Raise(Err.Number, Err.Source, Err.Description)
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
    Dim strPlaceholders As String
    Dim strErr As String
    Dim strSQL As String
    Dim pErr As LongPtr
    Dim stmt As LongPtr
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

        ' 例："col1" INTEGER, "col2" TEXT, ...
        If strCols <> "" Then
            strCols = strCols & ", "
            strPlaceholders = strPlaceholders & ","
        End If
        strCols = strCols & """" & CStr(vTableData(1, lngSrcCols(lngCol))) & """ " & strTypes(lngCol)
        strPlaceholders = strPlaceholders & "?"
    Next

    ' テーブル作成SQLを組み立てて実行
    strSQL = "CREATE TEMP TABLE """ & strName & """ (" & strCols & ")"
    If sqlite3_exec(FDB, StrPtr(StringToUTF8(strSQL)), 0, 0, pErr) <> SQLITE_OK Then
        If pErr <> 0 Then
            strErr = UTF8ToString(pErr)
            Call sqlite3_free(pErr)
        Else
            strErr = UTF8ToString(sqlite3_errmsg(FDB))
        End If
        Call Err.Raise(513, , strErr)
    End If

    ' INSERT文をprepareしてバインドで行を投入する
    strSQL = "INSERT INTO """ & strName & """ VALUES (" & strPlaceholders & ")"
    If sqlite3_prepare_v2(FDB, StrPtr(StringToUTF8(strSQL)), -1, stmt, 0) <> SQLITE_OK Then
        Call Err.Raise(513, , UTF8ToString(sqlite3_errmsg(FDB)))
    End If
    For lngRow = 2 To lngRowCount
        For lngCol = 1 To lngSelCount
            If BindValue(stmt, lngCol, vTableData(lngRow, lngSrcCols(lngCol)), strTypes(lngCol)) <> SQLITE_OK Then Call Err.Raise(513, , UTF8ToString(sqlite3_errmsg(FDB)))
        Next
        If sqlite3_step(stmt) <> SQLITE_DONE Then Call Err.Raise(513, , UTF8ToString(sqlite3_errmsg(FDB)))
        Call sqlite3_reset(stmt)
    Next
    Call sqlite3_finalize(stmt)
    Exit Sub
ErrHandle:
    If stmt <> 0 Then Call sqlite3_finalize(stmt)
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
'[概要] 列の値からSQLiteの列型を推論する（日付・時刻はExcelシリアル値の数値で格納する）
'[引数] 値の2次元配列、列番号、判定終了行（見出しの次の行から判定する）
'[戻値] SQLiteの型名
'*****************************************************************************
Private Function InferColumnType(ByRef vData As Variant, ByVal lngCol As Long, ByVal lngLast As Long) As String
    Dim lngRow As Long, v As Variant, strKind As String, strKinds As String
    Dim blnDay As Boolean
    blnDay = True
    ' 明細行（行番号2）から判定終了行までループ
    For lngRow = 2 To lngLast
        v = vData(lngRow, lngCol)
        strKind = DBHelper.GetCellKind(v)
        If strKind <> "" And InStr(strKinds, strKind) = 0 Then
            strKinds = strKinds & strKind
        End If
        If strKind = "T" Then
            If CDbl(v) <> Int(CDbl(v)) Then blnDay = False
        End If
    Next
    Select Case strKinds
    Case "B"
        InferColumnType = "BOOLEAN"
    Case "I"
        InferColumnType = "INTEGER"
    Case "D", "DI", "ID"
        InferColumnType = "REAL"
    Case "T"
        InferColumnType = IIf(blnDay, "DATE", "TIMESTAMP")
    Case Else
        InferColumnType = "TEXT"
    End Select
End Function

'*****************************************************************************
'[概要] 値を列型に応じて変換し、ステートメントにバインドする（空の値はNULLとしてバインド）
'[引数] ステートメント、バインド位置、値、SQLiteの型名
'[戻値] SQLiteの処理結果（0:成功）
'*****************************************************************************
Private Function BindValue(ByVal stmt As LongPtr, ByVal idx As Long, ByVal v As Variant, ByVal strType As String) As Long
    If IsError(v) Or IsEmpty(v) Then
        BindValue = sqlite3_bind_null(stmt, idx)
    ElseIf VarType(v) = vbString And v = "" Then
        BindValue = sqlite3_bind_null(stmt, idx)
    ElseIf VarType(v) = vbDate Then
        ' 日付・時刻はExcelシリアル値の数値で格納する
        BindValue = sqlite3_bind_double(stmt, idx, CDbl(v))
    Else
        Select Case strType
        Case "INTEGER"
            If VarType(v) = vbBoolean Then
                BindValue = sqlite3_bind_int64(stmt, idx, IIf(v, 1, 0))
            Else
                If CDbl(v) <> Int(CDbl(v)) Then
                    Call Err.Raise(13, , "INTEGER列に小数が含まれています")
                End If
                BindValue = sqlite3_bind_int64(stmt, idx, CLngLng(CDbl(v)))
            End If
        Case "REAL"
            BindValue = sqlite3_bind_double(stmt, idx, CDbl(v))
        Case Else
            BindValue = BindText(stmt, idx, CStr(v))
        End Select
    End If
End Function

'*****************************************************************************
'[概要] 文字列をUTF-8に変換してステートメントにバインドする（SQLITE_TRANSIENTでSQLite側にコピーさせる）
'[引数] ステートメント、バインド位置、文字列
'[戻値] SQLiteの処理結果（0:成功）
'*****************************************************************************
Private Function BindText(ByVal stmt As LongPtr, ByVal idx As Long, ByVal s As String) As Long
    BindText = sqlite3_bind_text(stmt, idx, StrPtr(StringToUTF8(s)), -1, SQLITE_TRANSIENT)
End Function
