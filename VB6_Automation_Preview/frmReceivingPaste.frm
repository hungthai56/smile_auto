VERSION 5.00
Begin VB.Form frmReceivingPaste
   Caption = "Paste to Receiving [Layout Preview]"
   ClientWidth = 11355
   ClientHeight = 7350
   StartUpPosition = 2
   Begin VB.CommandButton cmdPaste
      Left = 120
      Top = 6600
      Width = 1095
      Height = 615
      Caption = "Paste"
      Enabled = 0
   End
   Begin VB.CommandButton cmdExcel
      Left = 1680
      Top = 6600
      Width = 1095
      Height = 615
      Caption = "To Excel..."
      Enabled = 0
   End
   Begin VB.CommandButton cmdCancel
      Left = 8880
      Top = 6600
      Width = 1095
      Height = 615
      Caption = "Cancel"
      Enabled = 0
   End
   Begin VB.CommandButton cmdOK
      Left = 10200
      Top = 6600
      Width = 1095
      Height = 615
      Caption = "OK"
      Enabled = 0
   End
   Begin VB.Label fg
      Left = 120
      Top = 120
      Width = 11175
      Height = 6375
      Caption = "[VSFlex8LCtl.VSFlexGrid] fg"
      BorderStyle = 1
      BackColor = &H00F3F3F3&
      ForeColor = &H00808080&
   End
End
Attribute VB_Name = "frmReceivingPaste"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Layout only: no original business logic or COM initialization.
