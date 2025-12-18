Attribute VB_Name = "clsLogger"
Option Explicit

Private mLogDir As String

Public Sub Init(ByVal logDir As String)
    mLogDir = logDir
End Sub

Public Sub Info(ByVal message As String)
    WriteLine "INFO", message
End Sub

Public Sub [Error](ByVal message As String)
    WriteLine "ERROR", message
End Sub

Private Sub WriteLine(ByVal level As String, ByVal message As String)
    On Error Resume Next
    Dim f As Integer
    f = FreeFile
    Dim line As String
    line = Format$(Now, "yyyy-mm-dd hh:nn:ss") & " [" & level & "] " & message
    Open TodayLogPath For Append As #f
    Print #f, line
    Close #f
End Sub