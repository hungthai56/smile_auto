VERSION 5.00
Begin VB.Form frmReceivingBrowseDetail
   Caption = "Smile BO v0.9.18 - Receiving Detail (read only)"
   ClientWidth = 12360
   ClientHeight = 9060
   StartUpPosition = 2
   Begin VB.TextBox txtDetail
      Left = 240
      Top = 240
      Width = 11880
      Height = 7800
      MultiLine = -1
      ScrollBars = 3
      Locked = -1
      BeginProperty Font
         Name = "Segoe UI"
         Size = 10
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.CommandButton cmdClose
      Left = 9960
      Top = 8280
      Width = 2160
      Height = 540
      Caption = "Close"
      BeginProperty Font
         Name = "Segoe UI"
         Size = 10
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
End
Attribute VB_Name = "frmReceivingBrowseDetail"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Public Sub ShowDetail(ByVal value As String)
    txtDetail.Text = value
    Me.Show vbModal
End Sub
Private Sub cmdClose_Click()
    Me.Hide
End Sub
