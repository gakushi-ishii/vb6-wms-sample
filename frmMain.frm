VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "WMS Sample - メインメニュー"
   ClientHeight    =   3960
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6480
   LinkTopic       =   "Form2"
   ScaleHeight     =   3960
   ScaleWidth      =   6480
   StartUpPosition =   2  'CenterScreen
   Begin VB.Label lblStatus
      Alignment       =   0  'Left Justify
      Caption         =   "Ready"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   3600
      Width           =   6240
   End
End
Begin VB.Menu mnuMaster
   Caption         =   "マスタ(&M)"
   Begin VB.Menu mnuProduct
      Caption      =   "商品マスタ(&P)"
   End
   Begin VB.Menu mnuLocation
      Caption      =   "ロケーションマスタ(&L)"
   End
End
Begin VB.Menu mnuTrans
   Caption         =   "在庫処理(&T)"
   Begin VB.Menu mnuInbound
      Caption      =   "入庫登録(&I)"
   End
   Begin VB.Menu mnuOutbound
      Caption      =   "出庫登録(&O)"
   End
   Begin VB.Menu mnuInventory
      Caption      =   "棚卸(&N)"
   End
End
Begin VB.Menu mnuInquiry
   Caption         =   "照会(&Q)"
   Begin VB.Menu mnuStockInquiry
      Caption      =   "在庫照会(&S)"
   End
End
Begin VB.Menu mnuFile
   Caption         =   "ファイル(&F)"
   Begin VB.Menu mnuExit
      Caption      =   "終了(&X)"
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()
    lblStatus.Caption = "User: " & IIf(LenB(gCurrentUser) = 0, "(unknown)", gCurrentUser)
End Sub

Private Sub mnuExit_Click()
    Unload Me
    End
End Sub

Private Sub mnuProduct_Click()
    MsgBox "商品マスタは未実装です。", vbInformation
End Sub

Private Sub mnuLocation_Click()
    MsgBox "ロケーションマスタは未実装です。", vbInformation
End Sub

Private Sub mnuInbound_Click()
    MsgBox "入庫登録は未実装です。", vbInformation
End Sub

Private Sub mnuOutbound_Click()
    MsgBox "出庫登録は未実装です。", vbInformation
End Sub

Private Sub mnuInventory_Click()
    MsgBox "棚卸は未実装です。", vbInformation
End Sub

Private Sub mnuStockInquiry_Click()
    MsgBox "在庫照会は未実装です。", vbInformation
End Sub