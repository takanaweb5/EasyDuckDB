Attribute VB_Name = "ExecSQL"
Option Explicit
Option Private Module

Public Const REGKEY = "EasyDuckDB"
Private Const TEMP_WARN_CELLS As Double = 500000

'*****************************************************************************
'[概要] 選択されたセルを元にSELECT文のひな形を作成する
'[引数] なし
'[戻値] なし
'*****************************************************************************
Public Sub MakeSQL()
    Dim objSelection As Range
    Dim objArea   As Range
    Dim strSQL    As String
    Dim strSELECT As String
    Dim strFROM   As String
    Dim i As Long
    
    If Selection Is Nothing Then
        Exit Sub
    End If
    If TypeOf Selection Is Range Then
        Set objSelection = Selection
    Else
        Exit Sub
    End If

    'SELECT句の設定
    For Each objArea In objSelection.Areas
        For i = 1 To objArea.Columns.Count
            If strSELECT = "" Then
                strSELECT = "SELECT" & vbCrLf
            End If
            strSELECT = strSELECT & "  " & objArea.Cells(1, i).text & "," & vbCrLf
        Next
    Next
    strSELECT = Left(strSELECT, Len(strSELECT) - 3)

    'FROM句の設定
    If objSelection.Areas.Count > 1 Then
        strFROM = Replace("FROM {{[Sheet]!}}", "[Sheet]", objSelection.Worksheet.Name)
    ElseIf objSelection.Rows.Count > 1 Then
        strFROM = Replace("FROM {{[Sheet]![Range]}}", "[Sheet]", objSelection.Worksheet.Name)
        strFROM = Replace(strFROM, "[Range]", objSelection.AddressLocal(False, False, xlA1))
    Else
        strFROM = Replace("FROM {{[Sheet]}}", "[Sheet]", objSelection.Worksheet.Name)
    End If
    
    'その他の句の識別子のみ設定
    If objSelection.Areas.Count > 1 Then
        strSQL = strSELECT & vbCrLf & strFROM
    Else
        strSQL = strSELECT & vbCrLf & _
                   strFROM & vbCrLf & _
                   "WHERE " & vbCrLf & _
                   "GROUP BY" & vbCrLf & _
                   "HAVING " & vbCrLf & _
                   "ORDER BY"
    End If
    
    Call SetClipbordText(strSQL)
    Dim strMsg As String
    strMsg = "以下のSQLをクリップボードにコピーしました。" & vbCrLf & strSQL
    Call MsgBox(strMsg)
End Sub

'*****************************************************************************
'[概要] クリップボードにテキストを設定する
'[引数] 設定する文字列
'[戻値] なし
'*****************************************************************************
Public Sub SetClipbordText(ByVal strText As String)
    With CreateObject("Forms.TextBox.1")
        .MultiLine = True
        .text = strText
        .SelStart = 0
        .SelLength = .TextLength
        .Copy
    End With
End Sub

'*****************************************************************************
'[概要] SQLを実行する
'[引数] 1:Select文用,2:更新系用
'[戻値] なし
'*****************************************************************************
Public Sub ExecuteSQL1()
    Call ExecuteSQL(True)
End Sub
Public Sub ExecuteSQL2()
    Call ExecuteSQL(False)
End Sub

'*****************************************************************************
'[概要] SQL文を実行する
'[引数] True:Select文、False:更新系SQL
'[戻値] なし
'*****************************************************************************
Private Sub ExecuteSQL(ByVal IsSelect As Boolean)
On Error GoTo ErrHandle
    If Selection Is Nothing Then
        Exit Sub
    End If
    If Not (TypeOf Selection Is Range) Then
        Exit Sub
    End If
    
    Dim objSQLCell As Range
    Set objSQLCell = Selection
    If objSQLCell Is Nothing Then
        Exit Sub
    End If
    
    If IsSelect Then
        'セルを選択させる
        Dim objTopLeftCell As Range
        Set objTopLeftCell = SelectCell("結果を表示するセルを選択してください", Selection)
        If objTopLeftCell Is Nothing Then
            Exit Sub
        Else
            '選択領域の左上のセルを設定
            Set objTopLeftCell = objTopLeftCell.Cells(1)
            
            '結果のシートを表示して、結果のセルを選択
            Call objTopLeftCell.Worksheet.Activate
            Call objTopLeftCell.Select
            DoEvents
        End If
    End If
    
    Dim clsDBAccess  As DuckDBAccess
    
    On Error Resume Next
    Set clsDBAccess = New DuckDBAccess
    If Err.Number <> 0 Then
        If Err.LastDllError = 126 Then
            Call MsgBox( _
                "DuckDB.dll が見つかりません。" & vbCrLf & _
                "以下のいずれかを実施してください。" & vbCrLf & _
                "・PATH の通ったフォルダーにコピーする" & vbCrLf & _
                "・このファイルと同じフォルダーにコピーする" & vbCrLf & _
                "・設定から DLL のあるフォルダーを登録する", _
                vbCritical, _
                "エラー" _
            )
            Exit Sub
        End If
    End If
    
    On Error GoTo ErrHandle
    
    'SQLを実行
    Dim dblTime As Double
    Dim lngRecCount As Long
    Dim strTitle As String
    Dim strTime As String

    dblTime = Timer() '計測開始（エラー時の実行時間表示用）
    strTime = vbCrLf & vbCrLf & "実行時間：{実行時間} 秒"

    Dim objTempTableRanges As Object
    Dim strSQL As String
    Dim strReplaced As String
    Dim blnSelectOnly As Boolean
    strSQL = ReplaceCellReference(objSQLCell)
    strReplaced = clsDBAccess.ReplaceTempTableRef(strSQL, objSQLCell.Worksheet, objTempTableRanges)
    blnSelectOnly = DecideSelectOnly(objTempTableRanges, strSQL, True)

    dblTime = Timer() '計測開始（確認ダイアログの待ち時間除外）
    Call clsDBAccess.CreateTempTables(objTempTableRanges, strSQL, blnSelectOnly)
    clsDBAccess.SQL = strReplaced

    If IsSelect Then
        lngRecCount = clsDBAccess.ExecuteToRange(objTopLeftCell)
        strTitle = "レコード件数は "
    Else
        lngRecCount = clsDBAccess.Execute()
        strTitle = "更新件数は "
    End If

    Call MsgBox(strTitle & lngRecCount & " 件です" & Replace(strTime, "{実行時間}", Int(Timer() - dblTime)))
    Exit Sub
ErrHandle:
    Dim strErrMsg As String
    If InStr(1, Err.Description, "パラメーターの値が設定されていません") > 0 Then
        strErrMsg = "カラムの指定に誤りがあります" & vbCrLf & clsDBAccess.CheckSQL
    Else
        strErrMsg = Err.Description
    End If
    Call MsgBox(strErrMsg & Replace(strTime, "{実行時間}", Int(Timer() - dblTime)))
End Sub

'*****************************************************************************
'[概要] フォームを表示してセルを選択させる
'[引数] 表示するメッセージ、objCurrentCell：初期選択させるセル
'[戻値] 選択されたセル（キャンセル時はNothing）
'*****************************************************************************
Public Function SelectCell(ByVal strMsg As String, ByRef objCurrentCell As Range) As Range
    Dim strCell As String
    'フォームを表示
    With frmSelectCell
        .Label.Caption = strMsg
        Call objCurrentCell.Worksheet.Activate
        .RefEdit.text = objCurrentCell.AddressLocal
        Call .Show
        If .IsOK = True Then
            strCell = .RefEdit
        End If
    End With
    Call Unload(frmSelectCell)
    If strCell <> "" Then
        Set SelectCell = Range(strCell)
        If SelectCell.Address = SelectCell.Cells(1, 1).MergeArea.Address Then
            Set SelectCell = SelectCell.Cells(1, 1)
        End If
    End If
End Function

'*****************************************************************************
'[概要] SQLの{A1}の部分をA1セルの中身で置換する
'       ただし、{MYPATH}の部分はカレントフォルダに置換える
'               {MYSHEET}の部分はSQLのあるシート名に置換える
'[引数] SQLの入力させたセル
'[戻値] セルの参照値を置換したSQL
'*****************************************************************************
Public Function ReplaceCellReference(ByRef objSQLCell As Range) As String
Attribute ReplaceCellReference.VB_Description = "セル参照の反映とコメント削除を実行した後の、データベースに渡すSQLを表示します"
Attribute ReplaceCellReference.VB_ProcData.VB_Invoke_Func = " \n19"
On Error GoTo ErrHandle
    Dim objRegExp  As Object
    Dim objMatch   As Object
    Dim strSubSQL  As String
    Dim strReplace As String
    Dim objRng As Range
    
    Set objRegExp = CreateObject("VBScript.RegExp")
    objRegExp.Global = True
    objRegExp.Pattern = "\{(.+?)\}"
    
    ReplaceCellReference = GetRangeText(objSQLCell)
    If objRegExp.Test(ReplaceCellReference) Then
        For Each objMatch In objRegExp.Execute(ReplaceCellReference)
            strReplace = objMatch.SubMatches(0)
            Select Case StrConv(strReplace, vbUpperCase)
            Case "MYPATH"
                ReplaceCellReference = Replace(ReplaceCellReference, objMatch, ActiveWorkbook.path)
            Case "MYSHEET"
                ReplaceCellReference = Replace(ReplaceCellReference, objMatch, objSQLCell.Worksheet.Name)
            Case Else
                Set objRng = ToRange(strReplace, objSQLCell.Worksheet)
                If Not objRng Is Nothing Then
                    strSubSQL = ReplaceCellReference(objRng)
                    ReplaceCellReference = Replace(ReplaceCellReference, objMatch, strSubSQL)
                End If
            End Select
        Next
    End If
ErrHandle:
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
'[概要] SQLの選択されたセルの値を取得する
'[引数] SQLの入力させたRange
'[戻値] セルの値（複数行の時：値が初期値でないセルの値を改行で連結）
'               （複数列の時：値が初期値でないセルの値を[]ではさみ","で連結）
'*****************************************************************************
Private Function GetRangeText(ByRef objRange As Range) As String
    Dim i As Long
    Dim strCellText As String
    Dim objCell As Range
    
    '単一セルの時
    If objRange.Count = 1 Or objRange.Address = objRange(1, 1).MergeArea.Address Then
        GetRangeText = objRange(1).text
        Exit Function
    End If
    
    '見出し選択時
    If objRange.Rows.Count = 1 Or objRange.Rows.Count = Rows.Count Then
        '領域の数だけLOOP
        For Each objCell In objRange.Areas
            '列数分LOOPし、各項目をコンマで連結　例：姓, 名
            For i = 1 To objCell.Columns.Count
                strCellText = objCell.Cells(1, i)
                If strCellText <> "" Then
                    If GetRangeText = "" Then
                        GetRangeText = strCellText
                    Else
                        GetRangeText = GetRangeText & "," & strCellText
                    End If
                End If
            Next
        Next
    Else
        '行数分LOOPし、各セルの値を改行で連結
        For i = 1 To objRange.Rows.Count
            strCellText = objRange.Cells(i, 1)
            If strCellText <> "" Then
                If GetRangeText = "" Then
                    GetRangeText = strCellText
                Else
                    GetRangeText = GetRangeText & vbLf & strCellText
                End If
            End If
        Next
    End If
End Function

'*****************************************************************************
'[概要] 設定画面を表示する
'[引数] なし
'[戻値] なし
'*****************************************************************************
Public Sub SetOption()
    'フォームを表示
    Call frmOption.Show
End Sub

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
        If InStr(1, strUpperSQL, ToUpperAscii(GetColumnName(vData, lngCol)), vbBinaryCompare) > 0 Then
            lngCount = lngCount + 1
            lngSrcCols(lngCount) = lngCol
        End If
    Next
    FindSourceCols = lngCount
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

'*****************************************************************************
'[概要] 文字列のうちASCIIの小文字(a-z)だけを大文字にする（全角英字などは変換しない：DuckDBの大文字小文字の扱いに合わせる）
'[引数] 変換する文字列
'[戻値] 変換後の文字列
'*****************************************************************************
Private Function ToUpperAscii(ByVal strSource As String) As String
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


