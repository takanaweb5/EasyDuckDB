Attribute VB_Name = "DBHelper"
Option Explicit

Private Const CP_UTF8 As Long = 65001
Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
                                                                     ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Const TEMP_WARN_CELLS As Double = 500000

'*****************************************************************************
'[概要] UTF-8文字列へのポインタをVB文字列に変換する
'[引数] null終端UTF-8文字列へのポインタ
'[戻値] 変換後の文字列
'*****************************************************************************
Public Function UTF8ToString(ByVal pUtf8 As LongPtr) As String
On Error GoTo ErrHandle
    Dim size As Long
    size = MultiByteToWideChar(CP_UTF8, 0, pUtf8, -1, 0, 0)
    'sizeはnull終端文字を含むため、長さ0の文字列の時は1が返る
    If size <= 1 Then Exit Function

    Dim result As String
    '必要な長さを確保する(null終端を除く)
    result = String(size - 1, vbNullChar)
    If MultiByteToWideChar(CP_UTF8, 0, pUtf8, -1, StrPtr(result), size) <> 0 Then
        UTF8ToString = result
    End If

    Exit Function
ErrHandle:
    UTF8ToString = ""
End Function

'*****************************************************************************
'[概要] VB文字列をUTF-8のバイト列に変換する
'[引数] 変換元の文字列
'[戻値] UTF-8に変換したバイト列(null終端を含む)
'*****************************************************************************
Public Function StringToUTF8(ByVal strText As String) As String
On Error GoTo ErrHandle
    StringToUTF8 = ""
    If strText = "" Then Exit Function
    
    Dim size As Long
    size = WideCharToMultiByte(CP_UTF8, 0, StrPtr(strText), -1, 0, 0, 0, 0)
    If size = 0 Then Exit Function
    
    ReDim buf(size) As Byte
    If WideCharToMultiByte(CP_UTF8, 0, StrPtr(strText), -1, VarPtr(buf(0)), size, 0, 0) <> 0 Then
        StringToUTF8 = buf
    End If
    
    Exit Function
ErrHandle:
    StringToUTF8 = ""
End Function

'*****************************************************************************
'[概要] 文字列のうちASCIIの小文字(a-z)だけを大文字にする（全角英字などは変換しない：DuckDBの大文字小文字の扱いに合わせる）
'[引数] 変換する文字列
'[戻値] 変換後の文字列
'*****************************************************************************
Public Function ToUpperAscii(ByVal strSource As String) As String
    Dim i As Long, code As Long, strRet As String
    For i = 1 To Len(strSource)
        code = AscW(Mid(strSource, i, 1))
        If AscW("a") <= code And code <= AscW("z") Then
            code = code - AscW("a") + AscW("A")
        End If
        strRet = strRet & ChrW(code)
    Next
    ToUpperAscii = strRet
End Function

'*****************************************************************************
'[概要] SQLのセルを基準に、数式と同じ参照構文の文字列をRangeとして取得する
'[引数] 参照文字列（例：A1、Sheet2!A1、[Book1.xlsx]Sheet2!$H$6:$I$8、名前）、参照を評価する基準のシート
'[戻値] 参照先のRange（不正な参照の時はNothing）
'*****************************************************************************
Public Function ToRange(ByVal strAddress As String, ByRef objSheet As Worksheet) As Range
    If InStr(1, strAddress, "{") > 0 Then Exit Function
    On Error Resume Next
    Set ToRange = objSheet.Evaluate(strAddress)
End Function

'*****************************************************************************
'[概要] SQLに出現する列だけにするかを返す（確認を表示する場合は、その結果で決める）
'[引数] テーブル名と範囲のDictionary、SQL、確認を表示するかどうか
'[戻値] True:SQLに出現する列のみ、False:全列
'*****************************************************************************
Public Function DecideSelectOnly(ByRef objTempTableRanges As Object, ByVal strSQL As String, ByVal blnConfirm As Boolean) As Boolean
    Dim blnSelectOnly As Boolean
    Dim strWarn As String

    blnSelectOnly = Not CBool(GetSetting(REGKEY, "KEY", "TempCol", True))
    If blnConfirm And Not blnSelectOnly Then
        strWarn = GetTempTableWarning(objTempTableRanges, strSQL)
        If strWarn <> "" Then
            blnSelectOnly = (MsgBox(strWarn, vbYesNo + vbExclamation, "TEMPテーブル作成の確認") = vbYes)
        End If
    End If
    DecideSelectOnly = blnSelectOnly
End Function

'*****************************************************************************
'[概要] 作成するテンポラリテーブルのうち、SQLに出現する列だけにすると減らせるセル数の合計が閾値以上なら確認メッセージを作成する
'[引数] テーブル名と（範囲, 参照文字列）のDictionary、SQL
'[戻値] 確認メッセージ（閾値未満の場合は空文字）
'*****************************************************************************
Private Function GetTempTableWarning(ByRef objTempTableRanges As Object, ByVal strSQL As String) As String
    Dim objTempKey As Variant
    Dim objRng As Range
    Dim vItem As Variant
    Dim vData As Variant
    Dim lngSrcCols() As Long
    Dim lngRows As Long, lngCols As Long, lngSel As Long
    Dim dblReduce As Double
    Dim strLines As String

    For Each objTempKey In objTempTableRanges.Keys
        vItem = objTempTableRanges(objTempKey)
        Set objRng = vItem(0)
        vData = ReadRangeValues(objRng)
        lngRows = objRng.Rows.Count - 1
        lngCols = objRng.Columns.Count
        lngSel = FindSourceCols(vData, lngCols, strSQL, lngSrcCols)
        If lngSel > 0 Then
            dblReduce = dblReduce + CDbl(lngRows) * (lngCols - lngSel)
            strLines = strLines & "{{" & vItem(1) & "}}：" & Format(lngRows, "#,##0") & "行 × " & lngCols & "列 → " & lngSel & "列（" & Format((lngCols - lngSel) / lngCols, "0%") & "削減）" & vbCrLf
        Else
            strLines = strLines & "{{" & vItem(1) & "}}：" & Format(lngRows, "#,##0") & "行 × " & lngCols & "列 → 出現列がないため全列" & vbCrLf
        End If
    Next

    If dblReduce >= TEMP_WARN_CELLS Then
        GetTempTableWarning = "テンポラリテーブルの作成対象は以下です。" & vbCrLf & strLines & _
                              "合計 " & Format(dblReduce, "#,##0") & "セル減らせます。" & vbCrLf & _
                              "対象をすべて「ＳＱＬに出現するカラムのみ」にして実行しますか？"
    End If
End Function

'*****************************************************************************
'[概要] 範囲の値を2次元配列で取得する（1セルの場合も2次元配列にする）
'[引数] 範囲
'[戻値] 範囲の値（2次元配列）
'*****************************************************************************
Public Function ReadRangeValues(ByRef objRange As Range) As Variant
    Dim vData As Variant
    Dim vOne(1 To 1, 1 To 1) As Variant
    vData = objRange.Value
    If Not IsArray(vData) Then
        vOne(1, 1) = vData
        vData = vOne
    End If
    ReadRangeValues = vData
End Function

'*****************************************************************************
'[概要] 範囲の見出し（1行目）から列名を取得する（空の場合は col＋列番号）
'[引数] 範囲のデータ（2次元配列）、列番号
'[戻値] 列名
'*****************************************************************************
Public Function GetColumnName(ByRef vData As Variant, ByVal lngCol As Long) As String
    If IsError(vData(1, lngCol)) Then
        GetColumnName = ""
    Else
        GetColumnName = CStr(vData(1, lngCol))
    End If
    ' もし列名が空なら、col1, col2, ... とする
    If GetColumnName = "" Then
        GetColumnName = "col" & lngCol
    End If
End Function

