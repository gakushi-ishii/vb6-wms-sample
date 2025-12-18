Attribute VB_Name = "modMain"
Option Explicit

Public gCurrentUser As String
Public gIsAuthenticated As Boolean

Public Sub Main()
    On Error GoTo ErrHandler

    ' 初期化
    EnsureDir AppPath & "\logs"
    Logger.Init AppPath & "\logs"
    Logger.Info "Application start"

    ' ログイン
    gIsAuthenticated = False
    frmLogin.Show vbModal
    If Not gIsAuthenticated Then
        Logger.Info "Login cancelled"
        GoTo CleanExit
    End If

    Load frmMain
    frmMain.Show
    Exit Sub

ErrHandler:
    MsgBox "アプリ初期化でエラー: " & Err.Description, vbExclamation
CleanExit:
    Logger.Info "Application end"
End Sub

' 単純なロガーのシングルトン
Private mLogger As clsLogger
Public Property Get Logger() As clsLogger
    If mLogger Is Nothing Then Set mLogger = New clsLogger
    Set Logger = mLogger
End Property