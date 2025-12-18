Attribute VB_Name = "modUtil"
Option Explicit

Public Function AppPath() As String
    Dim p As String
    p = App.Path
    If Right$(p, 1) = "\" Then
        AppPath = Left$(p, Len(p) - 1)
    Else
        AppPath = p
    End If
End Function

Public Sub EnsureDir(ByVal dirPath As String)
    On Error Resume Next
    MkDir dirPath
End Sub

Public Function TodayLogPath() As String
    TodayLogPath = AppPath & "\logs\app_" & Format$(Date, "yyyymmdd") & ".log"
End Function