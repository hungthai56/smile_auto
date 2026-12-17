VERSION 5.00
Begin VB.Form frmReceivingDetailWithoutPOOld
   Caption = "Receiving Items [Layout Preview]"
   ClientWidth = 11910
   ClientHeight = 8625
   StartUpPosition = 2
   Begin VB.CommandButton cmdPaste
      Left = 10680
      Top = 6000
      Width = 1095
      Height = 495
      Caption = "Paste..."
      Enabled = 0
   End
   Begin VB.Frame Frame2
      Left = 0
      Top = 1080
      Width = 4095
      Height = 1815
      Caption = "List of POs belong to selected Vendor"
      Begin VB.Label VSFGPR
         Left = 45
         Top = 240
         Width = 3975
         Height = 1455
         Caption = "[VSFlex8LCtl.VSFlexGrid] VSFGPR"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
   End
   Begin VB.Frame Frame3
      Left = 4080
      Top = 1080
      Width = 7815
      Height = 1815
      Caption = "List of Items  belong to selected PO"
      Begin VB.Label VSFGDetailPR
         Left = 120
         Top = 240
         Width = 7575
         Height = 1455
         Caption = "[VSFlex8LCtl.VSFlexGrid] VSFGDetailPR"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
   End
   Begin VB.CommandButton cmdEdit
      Left = 10680
      Top = 6600
      Width = 1095
      Height = 495
      Caption = "Edit"
      Enabled = 0
   End
   Begin VB.CommandButton cmdDelete
      Left = 10680
      Top = 7200
      Width = 1095
      Height = 495
      Caption = "Delete"
      Enabled = 0
   End
   Begin VB.CommandButton cmdClose
      Left = 10680
      Top = 8040
      Width = 1095
      Height = 495
      Caption = "Close"
      Enabled = 0
   End
   Begin VB.Frame Frame5
      Left = 0
      Top = 5880
      Width = 10575
      Height = 2775
      Caption = "List of items"
      Begin VB.Label VSFGItems
         Left = 120
         Top = 360
         Width = 10335
         Height = 2295
         Caption = "[VSFlex8LCtl.VSFlexGrid] VSFGItems"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
   End
   Begin VB.Frame Frame4
      Left = 0
      Top = 2880
      Width = 11895
      Height = 3015
      Caption = ""
      Begin VB.TextBox tbBarCode
         Left = 1080
         Top = 2520
         Width = 1935
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmountVN2
         Left = 8760
         Top = 600
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmountVN1
         Left = 8760
         Top = 240
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmountVN5
         Left = 8760
         Top = 1680
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmountVN4
         Left = 8760
         Top = 1320
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmountVN3
         Left = 8760
         Top = 960
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbExRate
         Left = 10320
         Top = 2160
         Width = 1455
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbOrgAmount
         Left = 7680
         Top = 2520
         Width = 1335
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbTotalAmount
         Left = 7680
         Top = 2160
         Width = 1335
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbOrgPrice
         Left = 4560
         Top = 2400
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.CheckBox ckPO
         Left = 120
         Top = 0
         Width = 975
         Height = 255
         Caption = "PO"
         Enabled = 0
      End
      Begin VB.CommandButton cmdUpdate
         Left = 9720
         Top = 2520
         Width = 975
         Height = 375
         Caption = "Update"
         Enabled = 0
      End
      Begin VB.TextBox txtTaxAmount5
         Left = 7680
         Top = 1680
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmount4
         Left = 7680
         Top = 1320
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmount3
         Left = 7680
         Top = 960
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmount2
         Left = 7680
         Top = 600
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtTaxAmount1
         Left = 7680
         Top = 240
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtItemCode
         Left = 1080
         Top = 240
         Width = 1215
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.Label cobDepartment
         Left = 1080
         Top = 1560
         Width = 1215
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] cobDepartment"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.CommandButton cmdAddNewItem
         Left = 10800
         Top = 2520
         Width = 975
         Height = 375
         Caption = "Ok"
         Enabled = 0
      End
      Begin VB.TextBox txtTrnQty
         Left = 4560
         Top = 240
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtPrice
         Left = 4560
         Top = 600
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtDiscount
         Left = 4560
         Top = 960
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtFee1
         Left = 3000
         Top = 1440
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtFee2
         Left = 3000
         Top = 1800
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtFee3
         Left = 3000
         Top = 2160
         Width = 975
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.Label cobLocation
         Left = 1080
         Top = 960
         Width = 1215
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] cobLocation"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label cobImTaxCode
         Left = 6720
         Top = 240
         Width = 855
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] cobImTaxCode"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label cobSpecTaxCode
         Left = 6720
         Top = 600
         Width = 855
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] cobSpecTaxCode"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label cobVATCode
         Left = 6720
         Top = 1320
         Width = 855
         Height = 495
         Caption = "[TrueOleDBList60.TDBCombo] cobVATCode"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label cobTax3Code
         Left = 6720
         Top = 960
         Width = 855
         Height = 495
         Caption = "[TrueOleDBList60.TDBCombo] cobTax3Code"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label cobTax5Code
         Left = 6720
         Top = 1680
         Width = 855
         Height = 495
         Caption = "[TrueOleDBList60.TDBCombo] cobTax5Code"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label lbBarCode
         Left = 120
         Top = 2580
         Width = 975
         Height = 255
         Caption = "Bar Code"
      End
      Begin VB.Label lbOrgAmount
         Left = 6120
         Top = 2520
         Width = 1335
         Height = 255
         Caption = "Amount in VND"
      End
      Begin VB.Label Label1
         Index = 1
         Left = 6120
         Top = 2160
         Width = 1335
         Height = 255
         Caption = "Total Amount"
      End
      Begin VB.Label Label14
         Left = 9600
         Top = 2280
         Width = 855
         Height = 255
         Caption = "ExRate"
      End
      Begin VB.Label Label6
         Index = 1
         Left = 3720
         Top = 2400
         Width = 735
         Height = 255
         Caption = "Price"
      End
      Begin VB.Label lbUnit
         Left = 2400
         Top = 240
         Width = 1095
         Height = 255
         Caption = ""
      End
      Begin VB.Label lblDepartment
         Left = 2400
         Top = 1560
         Width = 1815
         Height = 375
         Caption = ""
      End
      Begin VB.Label Label1
         Index = 0
         Left = 120
         Top = 1560
         Width = 975
         Height = 255
         Caption = "Department"
      End
      Begin VB.Label lblItemName
         Left = 1080
         Top = 600
         Width = 2415
         Height = 255
         Caption = ""
      End
      Begin VB.Label lblTaxType
         Index = 0
         Left = 5760
         Top = 240
         Width = 1215
         Height = 375
         Caption = "Tax 1"
      End
      Begin VB.Label lblTaxType
         Index = 1
         Left = 5760
         Top = 600
         Width = 1215
         Height = 375
         Caption = "Tax 2"
      End
      Begin VB.Label lblTaxType
         Index = 3
         Left = 5760
         Top = 1320
         Width = 1215
         Height = 375
         Caption = "VAT"
      End
      Begin VB.Label Label8
         Left = 3720
         Top = 240
         Width = 855
         Height = 255
         Caption = "Qualtity"
      End
      Begin VB.Label Label6
         Index = 0
         Left = 3720
         Top = 600
         Width = 855
         Height = 255
         Caption = "Price"
      End
      Begin VB.Label Label5
         Left = 3720
         Top = 960
         Width = 855
         Height = 255
         Caption = "Discount"
      End
      Begin VB.Label lblTaxType
         Index = 2
         Left = 5760
         Top = 960
         Width = 1215
         Height = 375
         Caption = "Tax3"
      End
      Begin VB.Label lblTaxType
         Index = 4
         Left = 5760
         Top = 1680
         Width = 1215
         Height = 255
         Caption = "Tax5"
      End
      Begin VB.Label lblItemCode
         Left = 120
         Top = 300
         Width = 975
         Height = 255
         Caption = "ItemCode"
      End
      Begin VB.Label lblTax5Name
         Left = 9840
         Top = 1680
         Width = 1815
         Height = 255
         Caption = ""
      End
      Begin VB.Label lblTax3Name
         Left = 9840
         Top = 960
         Width = 1815
         Height = 375
         Caption = ""
      End
      Begin VB.Label lblTax4Name
         Left = 9840
         Top = 1320
         Width = 1815
         Height = 375
         Caption = ""
      End
      Begin VB.Label lblTax2Name
         Left = 9840
         Top = 600
         Width = 1815
         Height = 375
         Caption = ""
      End
      Begin VB.Label lblTax1Name
         Left = 9840
         Top = 240
         Width = 1815
         Height = 375
         Caption = ""
      End
      Begin VB.Label Label23
         Left = 2160
         Top = 1440
         Width = 855
         Height = 255
         Caption = "Fee1"
      End
      Begin VB.Label Label24
         Left = 2160
         Top = 1800
         Width = 855
         Height = 375
         Caption = "Fee2"
      End
      Begin VB.Label Label25
         Left = 2160
         Top = 2160
         Width = 855
         Height = 255
         Caption = "Fee3"
      End
      Begin VB.Label Label27
         Left = 120
         Top = 960
         Width = 975
         Height = 255
         Caption = "Location"
      End
      Begin VB.Label lblLocantionName
         Left = 1080
         Top = 1320
         Width = 3015
         Height = 255
         Caption = ""
      End
   End
   Begin VB.Frame Frame1
      Left = 0
      Top = 0
      Width = 11895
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
End
Attribute VB_Name = "frmReceivingDetailWithoutPOOld"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Layout only: no original business logic or COM initialization.
