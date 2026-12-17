VERSION 5.00
Begin VB.Form frmReceivingDetailWithoutPO
   Caption = "Receiving Items [Layout Preview]"
   ClientWidth = 13980
   ClientHeight = 9735
   StartUpPosition = 2
   Begin VB.Frame Frame1
      Left = 0
      Top = 0
      Width = 12735
      Height = 1095
      Caption = ""
      Begin VB.TextBox txtVendorCode
         Left = 960
         Top = 600
         Width = 1215
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVoucherNo
         Left = 960
         Top = 240
         Width = 1215
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVDate
         Left = 3000
         Top = 240
         Width = 1095
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVPeriod
         Left = 5040
         Top = 240
         Width = 1095
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVType
         Left = 5400
         Top = 600
         Width = 735
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.Label lbSubAmountR
         Left = 9840
         Top = 180
         Width = 1815
         Height = 255
         Caption = ""
      End
      Begin VB.Label lbTotalAmountR
         Left = 9840
         Top = 780
         Width = 1815
         Height = 255
         Caption = ""
      End
      Begin VB.Label lbTaxAmountR
         Left = 9840
         Top = 480
         Width = 1815
         Height = 255
         Caption = ""
      End
      Begin VB.Label lbTaxAmount
         Left = 7800
         Top = 480
         Width = 1815
         Height = 255
         Caption = ""
      End
      Begin VB.Label Label13
         Left = 6480
         Top = 480
         Width = 1095
         Height = 255
         Caption = "Tax Amount"
      End
      Begin VB.Label lbTotalAmount
         Left = 7800
         Top = 780
         Width = 1815
         Height = 255
         Caption = ""
      End
      Begin VB.Label lbSubAmount
         Left = 7800
         Top = 180
         Width = 1815
         Height = 255
         Caption = ""
      End
      Begin VB.Label Label7
         Left = 6480
         Top = 780
         Width = 1095
         Height = 255
         Caption = "Total Amount"
      End
      Begin VB.Label Label3
         Left = 6480
         Top = 180
         Width = 1095
         Height = 255
         Caption = "Sub Amount"
      End
      Begin VB.Label lblVendorName
         Left = 2280
         Top = 615
         Width = 3855
         Height = 255
         Caption = "Vendor Name"
      End
      Begin VB.Label Label12
         Left = 120
         Top = 615
         Width = 855
         Height = 255
         Caption = "Vendor"
      End
      Begin VB.Label Label11
         Left = 2280
         Top = 255
         Width = 735
         Height = 255
         Caption = "PODate"
      End
      Begin VB.Label Label2
         Left = 120
         Top = 255
         Width = 855
         Height = 255
         Caption = "Voucher"
      End
      Begin VB.Label Label10
         Left = 4320
         Top = 255
         Width = 735
         Height = 255
         Caption = "VPeriod"
      End
      Begin VB.Label Label9
         Left = 4800
         Top = 600
         Width = 615
         Height = 255
         Caption = "VType"
      End
   End
   Begin VB.Frame Frame2
      Left = 0
      Top = 1080
      Width = 5295
      Height = 3135
      Caption = "List of POs belong to selected Vendor"
      Begin VB.CommandButton cmdPOFilter
         Left = 4680
         Top = 180
         Width = 615
         Height = 375
         Caption = "PO..."
         Enabled = 0
      End
      Begin VB.Label dtPODate
         Left = 3240
         Top = 240
         Width = 1335
         Height = 315
         Caption = "[TDBDate6Ctl.TDBDate] dtPODate"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.TextBox tbPODept
         Left = 1920
         Top = 240
         Width = 735
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbPOID
         Left = 600
         Top = 240
         Width = 735
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.Label VSFGPR
         Left = 45
         Top = 600
         Width = 5175
         Height = 2415
         Caption = "[VSFlex8LCtl.VSFlexGrid] VSFGPR"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label Label5
         Left = 2760
         Top = 240
         Width = 495
         Height = 255
         Caption = "Date"
      End
      Begin VB.Label Label4
         Left = 1440
         Top = 240
         Width = 495
         Height = 255
         Caption = "Dept"
      End
      Begin VB.Label Label1
         Left = 120
         Top = 240
         Width = 495
         Height = 255
         Caption = "POID"
      End
   End
   Begin VB.Frame Frame3
      Left = 5280
      Top = 1080
      Width = 8655
      Height = 3135
      Caption = "List of Items  belong to selected PO"
      Begin VB.Label VSFGDetailPR
         Left = 120
         Top = 240
         Width = 8415
         Height = 2775
         Caption = "[VSFlex8LCtl.VSFlexGrid] VSFGDetailPR"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
   End
   Begin VB.CommandButton cmdDelete
      Left = 10200
      Top = 4200
      Width = 855
      Height = 375
      Caption = "&Delete"
      Enabled = 0
   End
   Begin VB.CommandButton cmdClose
      Left = 12840
      Top = 120
      Width = 975
      Height = 495
      Caption = "Close"
      Enabled = 0
   End
   Begin VB.Frame Frame5
      Left = 0
      Top = 4200
      Width = 13935
      Height = 5415
      Caption = "          -List of items"
      Begin VB.CommandButton cmdDiscount
         Left = 5640
         Top = 0
         Width = 1095
         Height = 375
         Caption = "Discount"
         Enabled = 0
      End
      Begin VB.CommandButton cmdPaste
         Left = 12360
         Top = 0
         Width = 975
         Height = 375
         Caption = "Paste..."
         Enabled = 0
      End
      Begin VB.Label VSFGItems
         Left = 120
         Top = 360
         Width = 13695
         Height = 4935
         Caption = "[VSFlex8LCtl.VSFlexGrid] VSFGItems"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
         Begin VB.Frame frDiscount
            Left = 5520
            Top = 0
            Width = 4215
            Height = 2655
            Caption = "Discount"
            Begin VB.CommandButton cmdDscOK
               Left = 2640
               Top = 1920
               Width = 1335
               Height = 495
               Caption = "OK"
               Enabled = 0
            End
            Begin VB.TextBox tbDscAmount
               Left = 2280
               Top = 1320
               Width = 1695
               Height = 375
               Text = ""
               Locked = -1
            End
            Begin VB.TextBox tbDscPcnt
               Left = 2280
               Top = 840
               Width = 735
               Height = 375
               Text = ""
               Locked = -1
            End
            Begin VB.CommandButton cmdDscClose
               Left = 3840
               Top = 0
               Width = 375
               Height = 375
               Caption = "X"
               Enabled = 0
            End
            Begin VB.Label Label15
               Left = 240
               Top = 1440
               Width = 1815
               Height = 255
               Caption = "Discount Amount"
            End
            Begin VB.Label Label14
               Left = 240
               Top = 960
               Width = 1815
               Height = 255
               Caption = "Discount %"
            End
            Begin VB.Label lbDscSub
               Left = 2280
               Top = 480
               Width = 1695
               Height = 255
               Caption = "0.00"
            End
            Begin VB.Label Label6
               Left = 240
               Top = 480
               Width = 1815
               Height = 255
               Caption = "Total Sub Amount"
            End
         End
         Begin VB.Label cobDepartment
            Left = 4320
            Top = 840
            Width = 1215
            Height = 375
            Caption = "[TrueOleDBList60.TDBCombo] cobDepartment"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
         Begin VB.Label cobLocation
            Left = 2400
            Top = 720
            Width = 1215
            Height = 375
            Caption = "[TrueOleDBList60.TDBCombo] cobLocation"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
         Begin VB.Label cobImTaxCode
            Left = 6480
            Top = 720
            Width = 855
            Height = 375
            Caption = "[TrueOleDBList60.TDBCombo] cobImTaxCode"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
         Begin VB.Label cobSpecTaxCode
            Left = 5520
            Top = 720
            Width = 855
            Height = 375
            Caption = "[TrueOleDBList60.TDBCombo] cobSpecTaxCode"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
         Begin VB.Label cobVATCode
            Left = 9360
            Top = 960
            Width = 855
            Height = 495
            Caption = "[TrueOleDBList60.TDBCombo] cobVATCode"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
         Begin VB.Label cobTax3Code
            Left = 8640
            Top = 600
            Width = 855
            Height = 495
            Caption = "[TrueOleDBList60.TDBCombo] cobTax3Code"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
         Begin VB.Label cobTax5Code
            Left = 7560
            Top = 720
            Width = 855
            Height = 495
            Caption = "[TrueOleDBList60.TDBCombo] cobTax5Code"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
         Begin VB.Label cobSubCode
            Left = 1560
            Top = 1200
            Width = 1212
            Height = 372
            Caption = "[TrueOleDBList60.TDBCombo] cobSubCode"
            BorderStyle = 1
            BackColor = &H00F3F3F3&
            ForeColor = &H00808080&
         End
      End
      Begin VB.CheckBox ckPO
         Left = 120
         Top = 0
         Width = 615
         Height = 255
         Caption = "PO"
         Enabled = 0
      End
   End
End
Attribute VB_Name = "frmReceivingDetailWithoutPO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Layout only: no original business logic or COM initialization.
