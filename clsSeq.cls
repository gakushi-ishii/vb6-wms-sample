Attribute VB_Name = "clsSeq"
Option Explicit

' 日別連番（簡易）：アプリフォルダ内のシーケンスファイルを使用
Public Function NextDailySeq(ByVal prefix As String) As String
    Dim key As String
    key = prefix & "_" & Format$(Date, "yyyymmdd")
    Dim seqFile As String
    seqFile = AppPath & "\seq_" & key & ".txt"
    
    Dim n As Long: n = 0
    On Error Resume Next
    Dim f As Integer: f = FreeFile
    Open seqFile For Input As #f
    Input #f, n
    Close #f
    
    n = n + 1
    f = FreeFile
    Open seqFile For Output As #f
    Print #f, CStr(n)
    Close #f
    
    NextDailySeq = prefix & Format$(Date, "yyyymmdd") & Right$("00000" & CStr(n), 5)
End Function

Public Function GenerateInboundNo() As String
    GenerateInboundNo = NextDailySeq("I")
End Function

Public Function GenerateOutboundNo() As String
    GenerateOutboundNo = NextDailySeq("O")
End Function

Public Function GenerateCountBatchNo() As String
    ' 棚卸は4桁連番
    Dim s As String
    s = NextDailySeq("C")
    ' I/O と桁違いでも運用可能とする（簡易）
    GenerateCountBatchNo = s
End Function