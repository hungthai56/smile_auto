VERSION 5.00
Begin VB.Form frmLayoutLauncher
   Caption = "Smile BO Recovery - Layout Preview"
   ClientHeight = 4100
   ClientWidth = 7200
   StartUpPosition = 2
   Begin VB.CommandButton cmdOpen0
      Caption = "frmListOfReceiving"
      Left = 240
      Top = 240
      Width = 6720
      Height = 570
   End
   Begin VB.CommandButton cmdOpen1
      Caption = "frmReceivingHeader"
      Left = 240
      Top = 960
      Width = 6720
      Height = 570
   End
   Begin VB.CommandButton cmdOpen2
      Caption = "frmReceivingPaste"
      Left = 240
      Top = 1680
      Width = 6720
      Height = 570
   End
   Begin VB.CommandButton cmdOpen3
      Caption = "frmReceivingDetailWithoutPO"
      Left = 240
      Top = 2400
      Width = 6720
      Height = 570
   End
   Begin VB.CommandButton cmdOpen4
      Caption = "frmReceivingDetailWithoutPOOld"
      Left = 240
      Top = 3120
      Width = 6720
      Height = 570
   End
End
Attribute VB_Name = "frmLayoutLauncher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdOpen0_Click()
    frmListOfReceiving.Show vbModal
    Unload frmListOfReceiving
End Sub

Private Sub cmdOpen1_Click()
    frmReceivingHeader.Show vbModal
    Unload frmReceivingHeader
End Sub

Private Sub cmdOpen2_Click()
    frmReceivingPaste.Show vbModal
    Unload frmReceivingPaste
End Sub

Private Sub cmdOpen3_Click()
    frmReceivingDetailWithoutPO.Show vbModal
    Unload frmReceivingDetailWithoutPO
End Sub

Private Sub cmdOpen4_Click()
    frmReceivingDetailWithoutPOOld.Show vbModal
    Unload frmReceivingDetailWithoutPOOld
End Sub
