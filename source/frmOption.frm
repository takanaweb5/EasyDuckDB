VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmOption 
   Caption         =   "オプション"
   ClientHeight    =   5700
   ClientLeft      =   48
   ClientTop       =   336
   ClientWidth     =   5064
   OleObjectBlob   =   "frmOption.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "frmOption"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare PtrSafe Function LoadCursor Lib "user32" Alias "LoadCursorA" (ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As LongPtr) As LongPtr

Private Const IDC_HAND As Long = 32649           ' システムの手カーソルID
Private Const URL_COLOR_HOVER As Long = &H800080 ' ホバー時の文字色（紫）

Private mlblURLColor As Long                     ' ラベルの元の文字色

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
            txtFolder.Text = .SelectedItems(1)
        End If
    End With
End Sub

'*****************************************************************************
'[イベント]　UserForm_Initialize
'[ 概  要 ]　フォームロード時
'*****************************************************************************
Private Sub UserForm_Initialize()
    txtFolder.Text = GetSetting(REGKEY, "KEY", "DllFolder", "")
    mlblURLColor = lblURL.ForeColor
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

    txtVersion.Text = "EasyDuckDB" & "   Ver 1.0" & vbCrLf & "duckdb.dll" & "   " & strDuck
End Sub

'*****************************************************************************
'[イベント]　cmdOK_Click
'[ 概  要 ]　ＯＫボタン押下時
'*****************************************************************************
Private Sub cmdOK_Click()
    Call SaveSetting(REGKEY, "KEY", "DllFolder", txtFolder.Text)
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

'*****************************************************************************
'[イベント]　lblURL_Click
'[ 概  要 ]　URLラベルクリック時
'*****************************************************************************
Private Sub lblURL_Click()
    Call ThisWorkbook.FollowHyperlink(lblURL.Caption)
End Sub

'*****************************************************************************
'[イベント]　lblURL_MouseMove
'[ 概  要 ]　URLラベルにマウスが乗った時
'*****************************************************************************
Private Sub lblURL_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    lblURL.ForeColor = URL_COLOR_HOVER
    Call SetCursor(LoadCursor(0, IDC_HAND))
End Sub

'*****************************************************************************
'[イベント]　lblSample_Click
'[ 概  要 ]　サンプルラベルクリック時
'*****************************************************************************
Private Sub lblSample_Click()
    Call ThisWorkbook.FollowHyperlink("https://github.com/takanaweb5/EasyDuckDB/blob/master/sample/SAMPLE.md")
End Sub

'*****************************************************************************
'[イベント]　lblSample_MouseMove
'[ 概  要 ]　サンプルラベルにマウスが乗った時
'*****************************************************************************
Private Sub lblSample_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    lblSample.ForeColor = URL_COLOR_HOVER
    Call SetCursor(LoadCursor(0, IDC_HAND))
End Sub

'*****************************************************************************
'[イベント]　UserForm_MouseMove
'[ 概  要 ]　URLラベルからマウスが離れた時
'*****************************************************************************
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    lblURL.ForeColor = mlblURLColor
    lblSample.ForeColor = mlblURLColor
End Sub

