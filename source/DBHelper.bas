Attribute VB_Name = "DBHelper"
Option Explicit
Option Private Module

Private Const CP_UTF8 As Long = 65001
Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
                                                                     ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
Private Const TEMP_WARN_CELLS As Double = 500000

'*****************************************************************************
'[概要] UTF-8文字列へのポインタをVB文字列に変換する
'       lngBytesを省略した場合はnull終端までを変換する
'[引数] UTF-8文字列へのポインタ、バイト数(省略時はnull終端まで)
'[戻値] 変換後の文字列
'*****************************************************************************
Public Function UTF8ToString(ByVal pUtf8 As LongPtr, Optional ByVal lngBytes As Long = -1) As String
On Error GoTo ErrHandle
    If pUtf8 = 0 Then Exit Function

    Dim size As Long
    Dim result As String

    If lngBytes < 0 Then
        'null終端までを変換
        size = MultiByteToWideChar(CP_UTF8, 0, pUtf8, -1, 0, 0)
        'sizeはnull終端文字を含むため、長さ0の文字列の時は1が返る
        If size <= 1 Then Exit Function
        '必要な長さを確保する(null終端を除く)
        result = String(size - 1, vbNullChar)
        If MultiByteToWideChar(CP_UTF8, 0, pUtf8, -1, StrPtr(result), size) <> 0 Then
            UTF8ToString = result
        End If
    Else
        If lngBytes = 0 Then Exit Function
        'UTF-16の文字数はUTF-8のバイト数を超えないため、バイト数分を確保して1回で変換する
        result = String(lngBytes, vbNullChar)
        UTF8ToString = Left$(result, MultiByteToWideChar(CP_UTF8, 0, pUtf8, lngBytes, StrPtr(result), lngBytes))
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
'[概要] 文字列のうちASCIIの小文字(a-z)だけを大文字にする（全角英字などは変換しない）
'[引数] 変換する文字列
'[戻値] 変換後の文字列
'*****************************************************************************
Private Function ToUpperAscii(ByVal strSource As String) As String
    Dim i As Long, code As Long
    For i = 1 To Len(strSource)
        code = AscW(Mid$(strSource, i, 1))
        If AscW("a") <= code And code <= AscW("z") Then
            Mid$(strSource, i, 1) = ChrW$(code - AscW("a") + AscW("A"))
        End If
    Next
    ToUpperAscii = strSource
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
    Dim vItem As Variant
    Dim vTableData As Variant
    Dim lngSrcCols() As Long
    Dim lngRows As Long, lngCols As Long, lngSel As Long
    Dim dblReduce As Double
    Dim strLines As String

    For Each objTempKey In objTempTableRanges.Keys
        vItem = objTempTableRanges(objTempKey)
        vTableData = vItem(0)
        lngRows = UBound(vTableData, 1) - 1
        lngCols = UBound(vTableData, 2)
        lngSel = FindSourceCols(vTableData, lngCols, strSQL, lngSrcCols)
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
'[概要] 範囲の列のうち、見出し名（大文字小文字を区別しない）がSQLに出現する列の番号を配列に格納する
'[引数] 範囲のデータ（2次元配列）、列数、SQL、列番号の格納先（出力）
'[戻値] 出現した列数（0の場合は該当なし）
'*****************************************************************************
Public Function FindSourceCols(ByRef vData As Variant, ByVal lngCols As Long, ByVal strSQL As String, ByRef lngSrcCols() As Long) As Long
    Dim lngCol As Long
    Dim lngCount As Long
    Dim strUpperSQL As String
    strUpperSQL = ToUpperAscii(strSQL)
    ReDim lngSrcCols(1 To lngCols)
    For lngCol = 1 To lngCols
        If InStr(1, strUpperSQL, ToUpperAscii(CStr(vData(1, lngCol))), vbBinaryCompare) > 0 Then
            lngCount = lngCount + 1
            lngSrcCols(lngCount) = lngCol
        End If
    Next
    FindSourceCols = lngCount
End Function

'*****************************************************************************
'[概要] 全行・全列の範囲を、左上セルの隣から連続する値の終端までに絞る（全行の範囲は列、全列の範囲は行を絞る）
'[引数] 対象の範囲
'[戻値] 絞り込み後の範囲（左上セルが空の場合はエラー）
'*****************************************************************************
Private Function TrimRange(ByRef objRange As Range) As Range
    Dim lngTop As Long, lngLeft As Long
    Dim lngEndRow As Long, lngEndCol As Long

    ' 全行・全列の範囲以外の場合、そのまま返す
    If objRange.Rows.Count = Rows.Count Or _
       objRange.Columns.Count = Columns.Count Then
        ' 処理を続ける
    Else
        Set TrimRange = objRange
        Exit Function
    End If

    ' 左上セルが空の場合、エラーにする
    If IsEmpty(objRange.Cells(1, 1).Value) Then
        Call Err.Raise(513, , "範囲の左上セルが空のため、テンポラリテーブルを作成できません")
    End If

    lngTop = objRange.Row
    lngLeft = objRange.Column
    lngEndRow = lngTop + objRange.Rows.Count - 1
    lngEndCol = lngLeft + objRange.Columns.Count - 1

    ' 全行の範囲は列を、全列の範囲は行を、左上セルの隣から連続する値の終端まで絞る
    If objRange.Columns.Count = Columns.Count Then
        If IsEmpty(objRange.Cells(1, 2).Value) Then
            lngEndCol = lngLeft
        Else
            lngEndCol = objRange.Cells(1, 1).End(xlToRight).Column
        End If
    End If
    If objRange.Rows.Count = Rows.Count Then
        If IsEmpty(objRange.Cells(2, 1).Value) Then
            lngEndRow = lngTop
        Else
            lngEndRow = objRange.Cells(1, 1).End(xlDown).Row
        End If
    End If
    Set TrimRange = objRange.Resize(lngEndRow - lngTop + 1, lngEndCol - lngLeft + 1)
End Function

'*****************************************************************************
'[概要] 文字列からTEMPテーブル名を作成する（使えない文字は_に置換）
'[引数] 名前の元になる文字列（ブック!シート!参照）
'[戻値] TEMPテーブル名（先頭はTMP_）
'*****************************************************************************
Private Function MakeTempTableName(ByVal strSource As String) As String
    Dim strSrc As String, strName As String
    Dim i As Long, code As Long
    strSrc = strSource
    For i = 1 To Len(strSrc)
        code = AscW(Mid(strSrc, i, 1))
        If (AscW("0") <= code And code <= AscW("9")) Or _
           (AscW("A") <= code And code <= AscW("Z")) Or _
           (AscW("a") <= code And code <= AscW("z")) Or _
           code = AscW("_") Or _
           0 > code Or 127 < code Then
            strName = strName & Mid(strSrc, i, 1)
        Else
            strName = strName & "_"
        End If
    Next
    MakeTempTableName = UCase("TMP_" & strName)
End Function

'*****************************************************************************
'[概要] セルの値の種類を返す（B:真偽値、I:整数、D:小数、T:日付時刻、S:文字列、空文字:NULL扱い）
'[引数] セルの値
'[戻値] 値の種類
'*****************************************************************************
Public Function GetCellKind(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
    Case vbBoolean
        GetCellKind = "B"
    Case vbDate
        GetCellKind = "T"
    Case vbString
        If v <> "" Then GetCellKind = "S"
    Case Else
        If IsNumeric(v) Then
            If CDbl(v) = Int(CDbl(v)) And Abs(CDbl(v)) < 9E+18 Then
                GetCellKind = "I"
            Else
                GetCellKind = "D"
            End If
        Else
            GetCellKind = "S"
        End If
    End Select
End Function

'*****************************************************************************
'[概要] SQL内の{{範囲}}を、範囲のデータから作成したテンポラリテーブル名（ダブルクオート付き）に置換する
'       テンポラリテーブルは作成せず、テーブル名をKeyとして（データ配列, 参照文字列）の配列をDictionaryに格納する（同じ名前は1回だけ格納する）
'       {{...}}が範囲でない場合は式として評価し、2次元配列が返ればそれをデータ源とする（例：{{VStack(A1:B5,D1:D5)}}）
'[引数] 置換前のSQL、参照を評価する基準のシート、テーブル名と（データ配列, 参照文字列）のDictionary（出力）
'[戻値] 置換後のSQL（解決できない{{...}}は残す）
'*****************************************************************************
Public Function ReplaceTempTableRef(ByVal strSQL As String, ByRef objSheet As Worksheet, ByRef objTempTableRanges As Object) As String
    Dim objRegExp As Object
    Dim objMatch As Object
    Dim objRng As Range
    Dim strRef As String
    Dim strTempName As String
    Dim vTableData As Variant

    Set objTempTableRanges = CreateObject("Scripting.Dictionary")
    Set objRegExp = CreateObject("VBScript.RegExp")

    objRegExp.Global = True
    objRegExp.Pattern = "\{\{(.+?)\}\}"

    ReplaceTempTableRef = strSQL
    If objRegExp.Test(strSQL) Then
        For Each objMatch In objRegExp.Execute(strSQL)
            ' 例：{A1} または {Sheet1!A1:B10} や名前など
            strRef = objMatch.SubMatches(0)
            Set objRng = DBHelper.ToRange(strRef, objSheet)
            If objRng Is Nothing Then
                ' シート名のみの場合　例：Sheet1 → Sheet1!A1
                If Right(strRef, 1) = "!" Then
                    Set objRng = DBHelper.ToRange(strRef & "A1", objSheet)
                Else
                    Set objRng = DBHelper.ToRange(strRef & "!A1", objSheet)
                End If
                If Not objRng Is Nothing Then
                    Set objRng = objRng.Worksheet.Cells
                End If
            End If
            If Not objRng Is Nothing Then
                Set objRng = DBHelper.TrimRange(objRng)
            End If
            If Not objRng Is Nothing Then
                vTableData = objRng.Value
            Else
                ' 範囲でなければ式として評価し、2次元配列が返ればデータ源とする（例：VStack）
                On Error Resume Next
                vTableData = objSheet.Evaluate(strRef)
                On Error GoTo 0
                If Not IsArray(vTableData) Then vTableData = Empty
            End If
            If IsArray(vTableData) Then
                strTempName = DBHelper.MakeTempTableName(strRef)
                If Not objTempTableRanges.Exists(strTempName) Then
                    Call objTempTableRanges.Add(strTempName, Array(vTableData, strRef))
                End If
                ReplaceTempTableRef = Replace(ReplaceTempTableRef, objMatch.Value, """" & strTempName & """")
            End If
        Next
    End If
End Function

