Attribute VB_Name = "clsAuth"
Option Explicit

' 簡易認証（今は固定、後で DB 認証に差し替え）
Public Function Authenticate(ByVal userId As String, ByVal password As String) As Boolean
    ' TODO: Users テーブルへ置換
    If LCase$(Trim$(userId)) = "admin" And password = "password" Then
        Authenticate = True
    Else
        Authenticate = False
    End If
End Function