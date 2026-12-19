VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOption 
   Caption         =   "オプション"
   ClientHeight    =   4500
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   4980
   OleObjectBlob   =   "frmOption.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "frmOption"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

'*****************************************************************************
'[イベント]　cmdOpenFolder_Click
'[ 概  要 ]　Folderを開くクリック時
'*****************************************************************************
Private Sub cmdOpenFolder_Click()
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "duckdb.dll を選択してください"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "すべてのファイル (*.*)", "*.*"

        ' ファイル名欄の初期表示
        .InitialFileName = "duckdb.dll"

        ' 「開く」が押された場合のみ処理
        If .Show = -1 Then
            txtFolder.text = .SelectedItems(1)
        End If
    End With
End Sub

'*****************************************************************************
'[イベント]　UserForm_Initialize
'[ 概  要 ]　フォームロード時
'*****************************************************************************
Private Sub UserForm_Initialize()
    txtFolder.text = GetSetting(REGKEY, "KEY", "DllFolder", "")
    If GetSetting(REGKEY, "KEY", "TempCol", True) Then
        optTempCol1.Value = True
    Else
        optTempCol2.Value = True
    End If

    Dim clsDBAccess As DuckDBAccess
    Dim strDuck As String
    On Error Resume Next
    Set clsDBAccess = New DuckDBAccess
    strDuck = clsDBAccess.GetLibraryVersion()
    If Err.Number <> 0 Then
        strDuck = "読み込めません"
    End If
    On Error GoTo 0

    txtVersion.text = "EasyDuckDB" & "   Ver 1.0" & vbCrLf & "duckdb.dll" & "   " & strDuck
End Sub

'*****************************************************************************
'[イベント]　cmdOK_Click
'[ 概  要 ]　ＯＫボタン押下時
'*****************************************************************************
Private Sub cmdOK_Click()
    Call SaveSetting(REGKEY, "KEY", "DllFolder", txtFolder.text)
    Call SaveSetting(REGKEY, "KEY", "TempCol", optTempCol1.Value)
    Call Unload(Me)
End Sub

'*****************************************************************************
'[イベント]　cmdCancel_Click
'[ 概  要 ]　キャンセルボタン押下時
'*****************************************************************************
Private Sub cmdCancel_Click()
    Call Unload(Me)
End Sub

