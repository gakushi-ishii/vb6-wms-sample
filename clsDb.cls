Attribute VB_Name = "clsDb"
Option Explicit

' ADO は遅延バインディング（参照設定不要、CreateObject 利用）
Private mCn As Object   ' ADODB.Connection
Private mInTrans As Boolean
Private mConnStr As String

Public Property Let ConnectionString(ByVal s As String)
    mConnStr = s
End Property

Public Property Get ConnectionString() As String
    ConnectionString = mConnStr
End Property

Public Sub Open()
    If mCn Is Nothing Then
        Set mCn = CreateObject("ADODB.Connection")
        mCn.ConnectionTimeout = 15
        mCn.Open mConnStr
    ElseIf mCn.State = 0 Then
        mCn.Open mConnStr
    End If
End Sub

Public Sub Close()
    On Error Resume Next
    If Not mCn Is Nothing Then
        If mCn.State <> 0 Then mCn.Close
    End If
    Set mCn = Nothing
End Sub

Public Sub BeginTrans()
    If mCn Is Nothing Then Open
    mCn.BeginTrans
    mInTrans = True
End Sub

Public Sub Commit()
    If mInTrans Then
        mCn.CommitTrans
        mInTrans = False
    End If
End Sub

Public Sub Rollback()
    If mInTrans Then
        mCn.RollbackTrans
        mInTrans = False
    End If
End Sub

Public Sub ExecNonQuery(ByVal sql As String)
    Dim cmd As Object ' ADODB.Command
    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = mCn
    cmd.CommandText = sql
    cmd.CommandType = 1 ' adCmdText
    cmd.Execute
End Sub

Public Function ExecQuery(ByVal sql As String) As Object
    Dim rs As Object ' ADODB.Recordset
    Set rs = CreateObject("ADODB.Recordset")
    rs.CursorLocation = 3 ' adUseClient
    rs.Open sql, mCn, 3, 1 ' adOpenStatic, adLockReadOnly
    Set ExecQuery = rs
End Function