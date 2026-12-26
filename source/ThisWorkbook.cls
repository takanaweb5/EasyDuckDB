Option Explicit

'*****************************************************************************
'[概要] アドインインストール時に実行される
'[引数] なし
'[戻値] なし
'*****************************************************************************
'Private Sub Workbook_AddinInstall()
'End Sub

'*****************************************************************************
'[概要] アドインアンインストール時に設定画面で保存したレジストリを削除する
'[引数] なし
'[戻値] なし
'*****************************************************************************
Private Sub Workbook_AddinUninstall()
    ' 設定画面で保存したレジストリ（EasySQLキー配下）を削除する
    On Error Resume Next
    Call DeleteSetting(REGKEY)
    On Error GoTo 0
End Sub

'*****************************************************************************
'[概要] ユーザ定義セル関数のHELPを設定
'      （xmlとbasファイルのAttributeを直接書き換える）
'[引数] なし
'[戻値] なし
'*****************************************************************************
'開発時に1度だけ実行する
Private Sub InstHelpMsg()
    Dim strMsg As String
    Dim strInMsg(1 To 3) As String

    strMsg = "以下の例のようにセルの値を区切り文字で連結します" & vbLf
    strMsg = strMsg & "　　'AAA','BBB','CCC'　　や　　[AAA],[BBB],[CCC]" & vbLf
    strMsg = strMsg & "SQLのIN演算子の条件の羅列などに利用すると便利です" & vbLf
    strMsg = strMsg & "第1引数：値を囲む文字を指定します "" ' ""　や　""[]"" など" & vbLf
    strMsg = strMsg & "第2引数：区切り文字を指定します "",""　など" & vbLf
    strMsg = strMsg & "※第3引数以降は連結したいセル範囲を必要なだけ指定できます"
    strInMsg(1) = "：値を囲む文字 "" ' "" や ""[]"" など"
    strInMsg(2) = "：区切り文字 "" , "" など"
    strInMsg(3) = "：値を連結したいセル範囲を指定します(複数指定可)"
    Call Application.MacroOptions("ValueJoin", strMsg, , , , , "EasySQL", , , , Array(strInMsg(1), strInMsg(2), strInMsg(3)))

    strMsg = "SQLの実行結果をスピルで返します" & vbLf
    strMsg = strMsg & "第1引数：SQLの入力されたセルまたはSQL文字列を指定します" & vbLf
    strMsg = strMsg & "第2引数：TRUE/FALSEなら結果に見出しを含めるかどうかを指定(省略時は見出しあり)、セル参照なら再計算のトリガーにしたいセル範囲を指定します" & vbLf
    strMsg = strMsg & "※第3引数以降も再計算のトリガーにしたいセル範囲を必要なだけ指定できます"
    strInMsg(1) = "：SQLの入力されたセルまたはSQL文字列"
    strInMsg(2) = "：TRUE/FALSEなら結果に見出しを含めるかどうかを指定(省略時は見出しあり)、セル参照なら再計算のトリガーにしたいセル範囲(以降の引数もすべて同様)"
    Call Application.MacroOptions("SQLQuery", strMsg, , , , , "EasySQL", , , , Array(strInMsg(1), strInMsg(2)))

    strMsg = "セル参照を反映した後の、データベースに渡すSQLを表示します"
    strInMsg(1) = "：SQLの入力されたセル"
    Call Application.MacroOptions("ReplaceCellRef", strMsg, , , , , "EasySQL", , , , Array(strInMsg(1)))

    ThisWorkbook.Save '(xmlとbasファイルのAttributeに焼き付け保存される)
End Sub
'
'*****************************************************************************
'[概要] ユーザ定義セル関数のHELPを削除(xmlをクリアする)
'[引数] なし
'[戻値] なし
'*****************************************************************************
'Private Sub UninstHelpMsg()
'    Dim arrEmpty(0) As String
'    arrEmpty(0) = ""
'
'    On Error Resume Next
'    Call Application.MacroOptions("ValueJoin", Description:="", Category:=14, ArgumentDescriptions:=arrEmpty)
'    Call Application.MacroOptions("SQLQuery", Description:="", Category:=14, ArgumentDescriptions:=arrEmpty)
'    Call Application.MacroOptions("ReplaceCellRef", Description:="", Category:=14, ArgumentDescriptions:=arrEmpty)
'    ThisWorkbook.Save '(xmlに保存される)
'End Sub
