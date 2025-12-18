VERSION 5.00
Begin VB.Form frmLogin 
   Caption         =   "ログイン"
   ClientHeight    =   3090
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   5100
   LinkTopic       =   "Form1"
   MaxButton       =   0
   MinButton       =   0
   ScaleHeight     =   3090
   ScaleWidth      =   5100
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdOK
      Caption         =   "ログイン(&L)"
      Height          =   375
      Left            =   1800
      TabIndex        =   4
      Top             =   1920
      Width           =   1200
   End
   Begin VB.CommandButton cmdCancel
      Caption         =   "キャンセル(&C)"
      Height          =   375
      Left            =   3150
      TabIndex        =   5
      Top             =   1920
      Width           =   1200
   End
   Begin VB.TextBox txtUserId
      Height          =   315
      Left            =   1800
      TabIndex        =   0
      Top             =   360
      Width           =   2745
   End
   Begin VB.TextBox txtPassword
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   2
      Top             =   960
      Width           =   2745
   End
   Begin VB.Label lblUser
      Caption         =   "ユーザーID(&U):"
      Height          =   255
      Left            =   360
      TabIndex        =   1
      Top             =   360
      Width           =   1320
   End
   Begin VB.Label lblPass
      Caption         =   "パスワード(&P):"
      Height          =   255
      Left            =   360
      TabIndex        =   3
      Top             =   960
      Width           =   1320
   End
End
Attribute VB_Name = "frmLogin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    gIsAuthenticated = False
    Unload Me
End Sub

Private Sub cmdOK_Click()
    Dim au As New clsAuth
    If au.Authenticate(Trim$(txtUserId.Text), txtPassword.Text) Then
        gCurrentUser = Trim$(txtUserId.Text)
        gIsAuthenticated = True
        Logger.Info "User login: " & gCurrentUser
        Unload Me
    Else
        MsgBox "ユーザーIDまたはパスワードが正しくありません。", vbExclamation
        txtPassword.SelStart = 0
        txtPassword.SelLength = Len(txtPassword.Text)
        txtPassword.SetFocus
    End If
End Sub

Private Sub Form_Load()
    txtUserId.Text = "admin"
    txtPassword.Text = "password"
End Sub