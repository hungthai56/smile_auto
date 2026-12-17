VERSION 5.00
Begin VB.Form frmReceivingHeader
   Caption = "Receiving Header [Automation Preview]"
   ClientWidth = 10665
   ClientHeight = 9600
   StartUpPosition = 2
   Begin VB.Label lblImportedPO
      Left = 240
      Top = 8620
      Width = 10000
      Height = 750
      Caption = "OFFLINE PREVIEW - saving and posting disabled."
   End
   Begin VB.Frame Frame3
      Left = 0
      Top = 0
      Width = 10575
      Height = 615
      Caption = "Select a type of receiving item"
      Begin VB.OptionButton opNonePO
         Left = 4560
         Top = 240
         Width = 1575
         Height = 255
         Caption = "None PO"
         Enabled = 0
      End
      Begin VB.OptionButton opHasPO
         Left = 3000
         Top = 240
         Width = 1215
         Height = 255
         Caption = " PO"
         Enabled = 0
      End
   End
   Begin VB.Frame Frame2
      Left = 0
      Top = 600
      Width = 10575
      Height = 3012
      Caption = "Select a vendor from  below Grid"
      Begin VB.CommandButton cmdSearhVendor
         Left = 7320
         Top = 180
         Width = 972
         Height = 372
         Caption = "Search..."
         Enabled = 0
      End
      Begin VB.TextBox tbVendorName
         Left = 4920
         Top = 240
         Width = 2292
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.Label VSFGVendor
         Left = 120
         Top = 600
         Width = 10332
         Height = 2292
         Caption = "[VSFlex8LCtl.VSFlexGrid] VSFGVendor"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label Label22
         Left = 3600
         Top = 240
         Width = 1212
         Height = 252
         Caption = "Vendor Name"
      End
   End
   Begin VB.Frame Frame1
      Left = 0
      Top = 3600
      Width = 10575
      Height = 2775
      Caption = ""
      Begin VB.CommandButton cmdRef
         Left = 4440
         Top = 2040
         Width = 495
         Height = 375
         Caption = "..."
         Enabled = 0
      End
      Begin VB.TextBox txtInvoiceType
         Left = 6720
         Top = 240
         Width = 1695
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtInvoiceForm
         Left = 8520
         Top = 240
         Width = 1815
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtAccountNo
         Left = 3600
         Top = 960
         Width = 1335
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.CommandButton cmdAcc
         Left = 4920
         Top = 960
         Width = 375
         Height = 315
         Caption = "..."
         Enabled = 0
      End
      Begin VB.CheckBox ckNonAP
         Left = 2640
         Top = 960
         Width = 855
         Height = 255
         Caption = "Non AP"
         Enabled = 0
      End
      Begin VB.CommandButton cmdGet
         Left = 6240
         Top = 1680
         Width = 435
         Height = 315
         Caption = ">"
         Enabled = 0
      End
      Begin VB.TextBox tbITaxCode
         Left = 6720
         Top = 2400
         Width = 3615
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbIAdd
         Left = 6720
         Top = 2040
         Width = 3615
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbIComp
         Left = 6720
         Top = 1680
         Width = 3615
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox tbIDesc
         Left = 6720
         Top = 1320
         Width = 3615
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.CommandButton cmdSearchVendor
         Left = 2160
         Top = 240
         Width = 255
         Height = 315
         Caption = "..."
         Enabled = 0
      End
      Begin VB.TextBox txtInvoiceNumber
         Left = 9120
         Top = 600
         Width = 1215
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtInvoiceSeri
         Left = 6720
         Top = 600
         Width = 1215
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVreference
         Left = 1320
         Top = 2040
         Width = 3135
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtReceiveby
         Left = 1320
         Top = 2400
         Width = 3615
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVendorCode
         Left = 1320
         Top = 240
         Width = 855
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVoucherNo
         Left = 1320
         Top = 960
         Width = 1215
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVDescription
         Left = 1320
         Top = 1680
         Width = 3615
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.TextBox txtVPeriod
         Left = 1320
         Top = 600
         Width = 1095
         Height = 315
         Text = ""
         Locked = -1
      End
      Begin VB.Label dtpVDate
         Left = 1320
         Top = 1320
         Width = 1215
         Height = 315
         Caption = "[TDBDate6Ctl.TDBDate] dtpVDate"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label dtIDate
         Left = 6720
         Top = 960
         Width = 1455
         Height = 315
         Caption = "[TDBDate6Ctl.TDBDate] dtIDate"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label tcboType
         Left = 3600
         Top = 600
         Width = 1335
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] tcboType"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label cobDepartment
         Left = 3600
         Top = 1320
         Width = 1335
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] cobDepartment"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label Label23
         Left = 5160
         Top = 240
         Width = 1455
         Height = 255
         Caption = "Invoice Type/Form"
      End
      Begin VB.Label Label21
         Left = 3120
         Top = 1320
         Width = 495
         Height = 255
         Caption = "Dept:"
      End
      Begin VB.Label Label20
         Left = 2640
         Top = 600
         Width = 735
         Height = 375
         Caption = "Type:"
      End
      Begin VB.Label Label19
         Left = 5400
         Top = 2400
         Width = 1095
         Height = 255
         Caption = "Tax Code"
      End
      Begin VB.Label Label18
         Left = 5400
         Top = 2040
         Width = 1215
         Height = 255
         Caption = "Address"
      End
      Begin VB.Label Label17
         Left = 5400
         Top = 1680
         Width = 855
         Height = 255
         Caption = "Company"
      End
      Begin VB.Label Label16
         Left = 5400
         Top = 960
         Width = 1095
         Height = 255
         Caption = "Invoice Date"
      End
      Begin VB.Label Label15
         Left = 5400
         Top = 1320
         Width = 1215
         Height = 255
         Caption = "Description"
      End
      Begin VB.Label Label14
         Left = 8280
         Top = 600
         Width = 855
         Height = 255
         Caption = "Number"
      End
      Begin VB.Label Label13
         Left = 5400
         Top = 600
         Width = 1215
         Height = 255
         Caption = "Invoice Seri"
      End
      Begin VB.Label Label8
         Left = 240
         Top = 2040
         Width = 1095
         Height = 255
         Caption = "Reference"
      End
      Begin VB.Label Label7
         Left = 240
         Top = 2400
         Width = 1095
         Height = 255
         Caption = "Receive by"
      End
      Begin VB.Label lblVendorName
         Left = 2520
         Top = 240
         Width = 2655
         Height = 255
         Caption = ""
      End
      Begin VB.Label Label12
         Left = 240
         Top = 240
         Width = 1095
         Height = 255
         Caption = "Vendor"
      End
      Begin VB.Label Label11
         Left = 240
         Top = 1320
         Width = 1095
         Height = 255
         Caption = "V. Date"
      End
      Begin VB.Label Label9
         Left = 240
         Top = 960
         Width = 975
         Height = 375
         Caption = "Voucher No"
      End
      Begin VB.Label Label3
         Left = 240
         Top = 1680
         Width = 1095
         Height = 255
         Caption = "Description"
      End
      Begin VB.Label Label4
         Left = 240
         Top = 600
         Width = 1095
         Height = 255
         Caption = "Period"
      End
   End
   Begin VB.CommandButton cmdAlloc
      Left = 7440
      Top = 7320
      Width = 1095
      Height = 495
      Caption = "Exp Alloc"
      Enabled = 0
   End
   Begin VB.Frame Frame4
      Left = 0
      Top = 6360
      Width = 7095
      Height = 1815
      Caption = "Statistics"
      Begin VB.Label tcboSta
         Index = 0
         Left = 1920
         Top = 240
         Width = 1335
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] tcboSta"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label tcboSta
         Index = 3
         Left = 1920
         Top = 1320
         Width = 1335
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] tcboSta"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label tcboSta
         Index = 2
         Left = 1920
         Top = 960
         Width = 1335
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] tcboSta"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label tcboSta
         Index = 1
         Left = 1920
         Top = 600
         Width = 1335
         Height = 375
         Caption = "[TrueOleDBList60.TDBCombo] tcboSta"
         BorderStyle = 1
         BackColor = &H00F3F3F3&
         ForeColor = &H00808080&
      End
      Begin VB.Label lbSta
         Index = 0
         Left = 3360
         Top = 300
         Width = 3615
         Height = 255
         Caption = ""
      End
      Begin VB.Label lblbSta
         Index = 3
         Left = 120
         Top = 1320
         Width = 1815
         Height = 255
         Caption = "Department"
      End
      Begin VB.Label lblbSta
         Index = 2
         Left = 120
         Top = 960
         Width = 1815
         Height = 255
         Caption = "Department"
      End
      Begin VB.Label lblbSta
         Index = 1
         Left = 120
         Top = 600
         Width = 1815
         Height = 255
         Caption = "Department"
      End
      Begin VB.Label lblbSta
         Index = 0
         Left = 120
         Top = 240
         Width = 1815
         Height = 255
         Caption = "Department"
      End
      Begin VB.Label lbSta
         Index = 1
         Left = 3360
         Top = 660
         Width = 3615
         Height = 255
         Caption = ""
      End
      Begin VB.Label lbSta
         Index = 2
         Left = 3360
         Top = 1020
         Width = 3615
         Height = 255
         Caption = ""
      End
      Begin VB.Label lbSta
         Index = 3
         Left = 3360
         Top = 1380
         Width = 3615
         Height = 255
         Caption = ""
      End
   End
   Begin VB.TextBox txtPUser
      Left = 3600
      Top = 7200
      Width = 2295
      Height = 315
      Text = ""
      Locked = -1
   End
   Begin VB.TextBox txtVStatus
      Left = 3600
      Top = 7200
      Width = 855
      Height = 315
      Text = ""
      Locked = -1
   End
   Begin VB.TextBox txtStatus
      Left = 5160
      Top = 7200
      Width = 735
      Height = 315
      Text = ""
      Locked = -1
   End
   Begin VB.TextBox txtVSeq
      Left = 1320
      Top = 7200
      Width = 1215
      Height = 315
      Text = ""
      Locked = -1
   End
   Begin VB.TextBox txtVtype
      Left = 1320
      Top = 7200
      Width = 1215
      Height = 315
      Text = ""
      Locked = -1
   End
   Begin VB.CommandButton cmdClose
      Left = 9360
      Top = 7320
      Width = 1095
      Height = 495
      Caption = "Close"
      Enabled = -1
   End
   Begin VB.CommandButton cmdSaveRcvVoucher
      Left = 7440
      Top = 6600
      Width = 1095
      Height = 495
      Caption = "Detail"
      Enabled = 0
   End
   Begin VB.Label Label5
      Left = 2760
      Top = 7320
      Width = 615
      Height = 255
      Caption = "PUser"
   End
   Begin VB.Label Label1
      Left = 2760
      Top = 7200
      Width = 615
      Height = 255
      Caption = "VStatus"
   End
   Begin VB.Label Label6
      Left = 4560
      Top = 7200
      Width = 495
      Height = 255
      Caption = "Status"
   End
   Begin VB.Label Label2
      Left = 240
      Top = 7200
      Width = 615
      Height = 255
      Caption = "VSeq"
   End
   Begin VB.Label Label10
      Left = 240
      Top = 7200
      Width = 615
      Height = 255
      Caption = "Vtype"
   End
End
Attribute VB_Name = "frmReceivingHeader"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mEditingDescription As Boolean
Private mDescriptionLegacy As String
Private mPreviewCaption As String

' Layout only: no original business logic or COM initialization.

Public Sub ShowImportedPreview()
    If Not DraftReady Then Exit Sub
    opHasPO.Value = True
    opNonePO.Value = False
    tbVendorName.Font.Name = "Segoe UI"
    txtVDescription.Font.Name = "Segoe UI"
    tbVendorName.Text = Draft.VendorUnicode
    dtpVDate.Caption = Draft.OrderDate
    dtIDate.Caption = Draft.OrderDate
    txtVPeriod.Text = Draft.Period
    mEditingDescription = False
    txtVDescription.Locked = False
    txtVDescription.Text = Draft.DescriptionUnicode
    lblImportedPO.Caption = "PO: " & Draft.OrderNo & " | Total: " & Draft.Total & " VND | " & Draft.RowCount & " items" & vbCrLf & Draft.ReferenceStatus & " | Candidate NCC: " & Draft.CandidateVendorCode & " | Save/Post disabled."
    mPreviewCaption = lblImportedPO.Caption
    mEditingDescription = True
    txtVDescription_Change
    Me.Show vbModal
    mEditingDescription = False
    mDescriptionLegacy = ""
End Sub

Private Sub txtVDescription_Change()
    If Not mEditingDescription Then Exit Sub
    On Error GoTo InvalidText
    mDescriptionLegacy = UnicodeToTCVN3(txtVDescription.Text)
    If Len(mDescriptionLegacy) > 250 Then GoTo InvalidText
    lblImportedPO.Caption = mPreviewCaption & " | TCVN3 ready (local only)."
    Exit Sub
InvalidText:
    mDescriptionLegacy = ""
    lblImportedPO.Caption = mPreviewCaption & " | TCVN3 conversion failed or too long."
End Sub

Private Sub cmdClose_Click()
    Me.Hide
End Sub
