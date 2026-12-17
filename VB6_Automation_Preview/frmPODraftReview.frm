VERSION 5.00
Begin VB.Form frmPODraftReview
   Caption = "Phieu nhap kho - local review"
   ClientWidth = 11280
   ClientHeight = 7500
   StartUpPosition = 2
   Begin VB.Label lblTitle
      Left = 240
      Top = 180
      Width = 10800
      Height = 720
      Caption = "Local worksheet only. No save/post."
   End
   Begin VB.ListBox lstLines
      Left = 240
      Top = 960
      Width = 10800
      Height = 2400
   End
   Begin VB.TextBox txtDetail
      Left = 240
      Top = 3480
      Width = 10800
      Height = 2160
      Locked = -1
      MultiLine = -1
      ScrollBars = 3
   End
   Begin VB.Label lblQty
      Left = 240
      Top = 5820
      Width = 4200
      Height = 360
      Caption = "SL thuc nhan (nhap tay, dau cham):"
   End
   Begin VB.TextBox txtQty
      Left = 4500
      Top = 5760
      Width = 2200
      Height = 420
   End
   Begin VB.CommandButton cmdSet
      Left = 6900
      Top = 5760
      Width = 2400
      Height = 420
      Caption = "Ghi vao nhap cuc bo"
   End
   Begin VB.Label lblStatus
      Left = 240
      Top = 6360
      Width = 8500
      Height = 840
      Caption = "No authorization to receive."
   End
   Begin VB.CommandButton cmdClose
      Left = 9300
      Top = 6720
      Width = 1740
      Height = 420
      Caption = "Dong"
   End
End
Attribute VB_Name = "frmPODraftReview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mRows As Collection
Private mQty() As String
Public Sub Review(ByVal rows As Collection, ByVal po As Long, ByVal orderDate As String, ByVal vendorGlyph As String, ByVal descriptionGlyph As String)
    Dim i As Long
    Set mRows = rows
    ReDim mQty(1 To rows.Count)
    lblTitle.Caption = "PO " & CStr(po) & " | Voucher date: " & orderDate & " | Invoice date: " & orderDate & vbCrLf & TCVN3ToUnicode(vendorGlyph) & " | " & TCVN3ToUnicode(descriptionGlyph)
    lblTitle.Font.Name = "Segoe UI"
    txtDetail.Font.Name = "Segoe UI"
    lstLines.Font.Name = "Segoe UI"
    lstLines.Clear
    For i = 1 To rows.Count
        lstLines.AddItem LineLabel(i)
    Next i
    lstLines.ListIndex = 0
    ShowSummary
    Me.Show vbModal
End Sub
Private Function LineLabel(ByVal i As Long) As String
    Dim a As Variant, qtyLabel As String
    a = mRows(i)
    qtyLabel = "[not entered]"
    If Len(mQty(i)) > 0 Then qtyLabel = mQty(i)
    LineLabel = a(0) & " | " & TCVN3ToUnicode(CStr(a(1))) & " | " & a(7) & " | " & a(PLAN_STATUS) & " | Actual: " & qtyLabel
End Function
Private Sub lstLines_Click()
    Dim i As Long, a As Variant, remaining As String
    i = lstLines.ListIndex + 1
    If i < 1 Then Exit Sub
    a = mRows(i)
    remaining = "[unknown]"
    If Not IsNull(a(PLAN_REMAINING)) Then remaining = CStr(a(PLAN_REMAINING))
    txtDetail.Text = "PDF: " & TCVN3ToUnicode(CStr(a(1))) & " | Unit: " & TCVN3ToUnicode(CStr(a(2))) & " | Warehouse: " & TCVN3ToUnicode(CStr(a(5))) & vbCrLf & _
        "Ordered: " & a(3) & " | Price: " & a(4) & vbCrLf & _
        "SQL candidate: subID=" & a(6) & " | Item=" & a(7) & " | SQL name=" & SQLLegacyDisplay(CStr(a(12))) & vbCrLf & _
        "SQL UnitCode=" & a(8) & " | Location=" & a(9) & " | Remaining=" & remaining & vbCrLf & _
        "Unit/location mapping and PO state NOT verified. Local worksheet only."
    txtQty.Text = mQty(i)
    txtQty.Enabled = (a(PLAN_STATUS) = "QTY_CANDIDATE")
    cmdSet.Enabled = txtQty.Enabled
End Sub
Private Sub cmdSet_Click()
    Dim i As Long, a As Variant, qty As Variant
    i = lstLines.ListIndex + 1
    If i < 1 Then Exit Sub
    a = mRows(i)
    If a(PLAN_STATUS) <> "QTY_CANDIDATE" Then Exit Sub
    If Len(Trim$(txtQty.Text)) = 0 Then
        mQty(i) = ""
    Else
        If Not ParsePlanDecimal(txtQty.Text, qty) Then
            MsgBox "Invalid quantity. Use digits and dot, max 5 decimals.", vbExclamation: Exit Sub
        End If
        If IsNull(a(PLAN_REMAINING)) Then Exit Sub
        If qty <= 0 Or qty > CDec(a(PLAN_REMAINING)) Then
            MsgBox "Quantity must be positive and <= SQL remaining quantity.", vbExclamation: Exit Sub
        End If
        mQty(i) = Trim$(txtQty.Text)
    End If
    lstLines.List(i - 1) = LineLabel(i)
    txtQty.Text = mQty(i)
    ShowSummary
End Sub
Private Sub ShowSummary()
    Dim i As Long, n As Long
    For i = 1 To mRows.Count
        If Len(mQty(i)) > 0 Then n = n + 1
    Next i
    lblStatus.Caption = CStr(n) & "/" & CStr(mRows.Count) & " quantities entered. Local only; not a voucher. Closing discards worksheet. Save/Post locked."
End Sub
Private Sub cmdClose_Click()
    Me.Hide
End Sub
