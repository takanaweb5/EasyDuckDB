Attribute VB_Name = "CellFuncs"
Option Explicit
'Option Private Module
'*****************************************************************************
'Option Private Module をコメントアウトすることで、外部にセル関数を公開する
'*****************************************************************************

'*****************************************************************************
'[概要] セル関数用のTextJoinもどき
'[引数] Wrapper:例："'"→'テキスト'、""""→"テキスト"、"[]"→[テキスト]
'       Delimiter:区切り文字（","等）、
'       Ranges():連結する Range
'[戻値] 連結後の文字列
'*****************************************************************************
Public Function ValueJoin(ByVal Wrapper As String, ByVal Delimiter As String, ParamArray Ranges())
Attribute ValueJoin.VB_Description = "以下の例のようにセルの値を区切り文字で連結します\n　　'AAA','BBB','CCC'　　や　　[AAA],[BBB],[CCC]\nSQLのIN演算子の条件の羅列などに利用すると便利です\n第1引数：値を囲む文字を指定します "" ' ""　や　""[]"" など\n第2引数：区切り文字を指定します "",""　など\n※第3引数以降は連結したいセル範囲を必要なだけ指定できます"
Attribute ValueJoin.VB_ProcData.VB_Invoke_Func = " \n20"
    Dim i       As Long
    Dim objCell As Range
    Dim strL    As String '左端に付ける文字
    Dim strR    As String '右端に付ける文字
    
    If Len(Wrapper) <= 1 Then
        strL = Wrapper
        strR = Wrapper
    Else
        strL = Left(Wrapper, Int(Len(Wrapper) / 2))
        strR = Right(Wrapper, Int(Len(Wrapper) / 2))
    End If
    
    For i = LBound(Ranges) To UBound(Ranges)
        For Each objCell In Ranges(i)
            If Not IsError(objCell.Value) Then
                If objCell.Value <> "" Then
                    ValueJoin = ValueJoin & Delimiter & strL & objCell.Text & strR
                End If
            End If
        Next
    Next
    '先頭の区切り文字を削除
    ValueJoin = Mid(ValueJoin, Len(Delimiter) + 1)
End Function

'*****************************************************************************
'[概要] SQLの結果を2次元配列で取得する
'[引数] SQLの入力されたセルまたはSQL文字列、Args():先頭が数値またはBooleanなら見出し指定(Trueで先頭行に見出し、省略時True)、それ以外は再計算トリガーのセル
'[戻値] 実行結果(2次元配列)※セル関数でスピルで取り出す
'*****************************************************************************
Public Function SQLQuery(ByVal SQL As Variant, ParamArray Args()) As Variant
Attribute SQLQuery.VB_Description = "SQLの実行結果をスピルで返します\n第1引数：SQLの入力されたセルまたはSQL文字列を指定します\n第2引数：TRUE/FALSEなら結果に見出しを含めるかどうかを指定(省略時は見出しあり)、セル参照なら再計算のトリガーにしたいセル範囲を指定します\n※第3引数以降も再計算のトリガーにしたいセル範囲を必要なだけ指定できます"
Attribute SQLQuery.VB_ProcData.VB_Invoke_Func = " \n20"
On Error GoTo ErrHandle
    'SQLを取得し、構文チェックを実施する
    Dim clsDBAccess  As New DuckDBAccess
    Dim objTempTableRanges As Object
    Dim strSQL As String
    Dim objSheet As Worksheet
    '第1引数がセルの場合はその文字列を、文字列の場合はそのままSQLとして使い、共通で参照置換を実施する
    If TypeOf SQL Is Range Then
        Dim objRange As Range
        Set objRange = SQL
        Set objSheet = objRange.Worksheet
        strSQL = GetRangeText(objRange)
    Else
        Set objSheet = Application.Caller.Worksheet
        strSQL = CStr(SQL)
    End If
    strSQL = ReplaceCellReference(strSQL, objSheet)
    clsDBAccess.SQL = clsDBAccess.ReplaceTempTableRef(strSQL, objSheet, objTempTableRanges)
    Call clsDBAccess.CreateTempTables(objTempTableRanges, strSQL, DecideSelectOnly(objTempTableRanges, strSQL, False))

    '第2引数がBooleanなら見出し指定、セル参照等は再計算トリガーとして扱う
    Dim blnHeader As Boolean
    blnHeader = True

    If UBound(Args) >= LBound(Args) Then
        ' ParamArrayが設定されている場合、最初の引数がBooleanかどうか判定
        If Not TypeOf Args(0) Is Range Then
            If VarType(Args(0)) = vbBoolean Or IsNumeric(Args(0)) Then
                blnHeader = CBool(Args(0))
            End If
        End If
    End If

    'SELECT文の実行結果の2次元配列を取得（0件の場合は#N/Aがそのまま返る）
    clsDBAccess.HasHeader = blnHeader
    clsDBAccess.QueryMode = True
    SQLQuery = clsDBAccess.ExecuteToArray()
    Exit Function
ErrHandle:
    'エラーメッセージを表示
    SQLQuery = Err.Description
End Function

'*****************************************************************************
'[概要] セル参照部分の置換とコメント削除後のSQL(データベースに渡すSQL)を表示
'[引数] SQLの入力させたセル
'[戻値] セルの参照値を置換したSQL
'*****************************************************************************
Public Function ReplaceCellRef(ByRef objSQLCell As Range) As String
Attribute ReplaceCellRef.VB_Description = "セル参照を反映した後の、データベースに渡すSQLを表示します"
Attribute ReplaceCellRef.VB_ProcData.VB_Invoke_Func = " \n20"
    ReplaceCellRef = ReplaceCellReference(GetRangeText(objSQLCell), objSQLCell.Worksheet)
End Function

