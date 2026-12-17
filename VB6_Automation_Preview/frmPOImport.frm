VERSION 5.00
Begin VB.Form frmPOImport
   Caption = "Nhap kho tu PDF - OFFLINE PREVIEW"
   ClientWidth = 10800
   ClientHeight = 7335
   StartUpPosition = 2
   Begin VB.TextBox txtFile
      Left = 240
      Top = 480
      Width = 8550
      Height = 375
   End
   Begin VB.CommandButton cmdBrowse
      Caption = "Chon PDF..."
      Left = 9000
      Top = 450
      Width = 1560
      Height = 435
   End
   Begin VB.Label lblFile
      Caption = "File don dat hang (PO)"
      Left = 240
      Top = 180
      Width = 6000
      Height = 255
   End
   Begin VB.ComboBox cboMode
      Style = 2
      Left = 240
      Top = 1080
      Width = 3000
      Height = 315
   End
   Begin VB.CommandButton cmdRead
      Caption = "Doc va kiem tra PDF"
      Left = 3420
      Top = 1020
      Width = 2640
      Height = 435
   End
   Begin VB.Label lblStatus
      Caption = "Chua doc PDF."
      Left = 240
      Top = 1620
      Width = 10320
      Height = 720
   End
   Begin VB.TextBox txtPreview
      Left = 240
      Top = 2400
      Width = 10320
      Height = 4200
      MultiLine = -1
      Locked = -1
      ScrollBars = 3
   End
   Begin VB.CommandButton cmdLive
      Caption = "Tra PO SQL (read only)"
      Left = 240
      Top = 6720
      Width = 3000
      Height = 435
      Enabled = 0
   End
   Begin VB.CommandButton cmdApply
      Caption = "Xem phieu nhap (Preview)"
      Left = 6420
      Top = 6720
      Width = 2520
      Height = 435
      Enabled = 0
   End
   Begin VB.CommandButton cmdCancel
      Caption = "Thoat"
      Left = 9120
      Top = 6720
      Width = 1440
      Height = 435
   End
End
Attribute VB_Name = "frmPOImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mAccepted As Boolean
Private mBusy As Boolean

Public Function Pick() As Boolean
    mAccepted = False
    ResetPreview
    Me.Show vbModal
    Pick = mAccepted And DraftReady
End Function

Private Sub Form_Load()
    cboMode.AddItem "Tu dong nhan dien NCC"
    cboMode.AddItem "NCC la Unicode"
    cboMode.AddItem "NCC la TCVN3"
    cboMode.ListIndex = 0
    On Error Resume Next
    txtPreview.Font.Name = "Segoe UI"
    txtPreview.Font.Size = 11
End Sub

Private Sub cmdBrowse_Click()
    Dim p As String
    p = PickPDF(Me.hWnd)
    If Len(p) > 0 Then txtFile.Text = p
End Sub

Private Sub ResetPreview()
    DraftReady = False
    cmdApply.Enabled = False
    cmdLive.Enabled = False
    txtPreview.Text = ""
    lblStatus.Caption = "Can doc lai PDF."
End Sub

Private Sub txtFile_Change()
    ResetPreview
End Sub

Private Sub cboMode_Click()
    ResetPreview
End Sub

Private Sub cmdRead_Click()
    Dim mode As String, why As String
    If mBusy Then Exit Sub
    ResetPreview
    mBusy = True
    cmdRead.Enabled = False
    lblStatus.Caption = "Dang doc PDF..."
    lblStatus.Refresh
    mode = "auto"
    If cboMode.ListIndex = 1 Then mode = "unicode"
    If cboMode.ListIndex = 2 Then mode = "tcvn3"
    If ReadPurchasePDF(Trim$(txtFile.Text), mode, why) Then
        txtPreview.Text = "PO: " & Draft.OrderNo & vbCrLf & "NCC: " & Draft.VendorUnicode & vbCrLf & "Date: " & Draft.OrderDate & vbCrLf & "Delivery: " & Draft.DeliveryDate & vbCrLf & "Desc: " & Draft.DescriptionUnicode & vbCrLf & "Total: " & Draft.Total & " VND" & vbCrLf & vbCrLf & Draft.RowsUnicode & vbCrLf & vbCrLf & Draft.LineCheck
        lblStatus.Caption = Draft.ReferenceStatus & " | NCC code: " & Draft.CandidateVendorCode & " | Da kiem tra " & Draft.RowCount & " dong hang. NCC: " & Draft.VendorMode & ". Can xac nhan NCC va PO tren he thong goc."
        If Draft.CaseFolded Then lblStatus.Caption = lblStatus.Caption & " Chu hoa co dau da chuyen dang glyph thuong."
        cmdApply.Enabled = True
        cmdLive.Enabled = True
    Else
        lblStatus.Caption = "Khong the doc PDF."
        MsgBox why, vbExclamation
    End If
    cmdRead.Enabled = True
    mBusy = False
End Sub

Private Sub cmdApply_Click()
    If Not DraftReady Or mBusy Then Exit Sub
    mAccepted = True
    Me.Hide
End Sub

Private Sub cmdCancel_Click()
    If mBusy Then Exit Sub
    mAccepted = False
    DraftReady = False
    Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mBusy Then
        Cancel = 1
    ElseIf UnloadMode = vbFormControlMenu Then
        Cancel = 1
        cmdCancel_Click
    End If
End Sub

Private Sub cmdLive_Click()
    If mBusy Or Not DraftReady Then Exit Sub
    frmPOLive.InspectDraft Draft.OrderNo, Draft.OrderDate, Draft.VendorGlyph, Draft.RowsGlyph, Draft.Total, Draft.DescriptionGlyph, Draft.VendorUnicode, Draft.RowsUnicode
    Unload frmPOLive
End Sub
