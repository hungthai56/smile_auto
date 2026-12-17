VERSION 5.00
Begin VB.Form frmAutoReceiving
   Caption = "Smile BO v0.9.16 - Nhap hang tu PDF"
   ClientWidth = 15000
   ClientHeight = 9840
   StartUpPosition = 2
   Begin VB.Label lblStatus
      Left = 240
      Top = 180
      Width = 14520
      Height = 360
      Caption = "Preparing PDF / SQL..."
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.ListBox lstQueue
      Left = 240
      Top = 660
      Width = 14520
      Height = 1560
      IntegralHeight = 0
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblHeader
      Left = 240
      Top = 2340
      Width = 14520
      Height = 660
      Caption = ""
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblDesc
      Left = 240
      Top = 3060
      Width = 14520
      Height = 300
      Caption = "Dien giai (Unicode, tu dong TCVN3)"
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.TextBox txtDesc
      Left = 240
      Top = 3420
      Width = 14520
      Height = 420
      MaxLength = 250
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblInvoice
      Left = 240
      Top = 3960
      Width = 2200
      Height = 300
      Caption = "Serie / So hoa don:"
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.TextBox txtSeri
      Left = 2500
      Top = 3900
      Width = 2500
      Height = 420
      MaxLength = 20
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.TextBox txtInvoice
      Left = 5200
      Top = 3900
      Width = 2800
      Height = 420
      MaxLength = 30
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblDate
      Left = 8300
      Top = 3960
      Width = 6400
      Height = 300
      Caption = ""
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblCols
      Left = 240
      Top = 4440
      Width = 14520
      Height = 300
      Caption = "Hang hoa | DVT | SL dat | Don gia | Ma hang | SL de xuat | Trang thai"
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.ListBox lstLines
      Left = 240
      Top = 4800
      Width = 14520
      Height = 2040
      IntegralHeight = 0
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblQty
      Left = 240
      Top = 6960
      Width = 3400
      Height = 300
      Caption = "SL de xuat (khong phai thuc nhan):"
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.TextBox txtQty
      Left = 3900
      Top = 6900
      Width = 2100
      Height = 420
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblTotal
      Left = 6300
      Top = 6960
      Width = 8460
      Height = 360
      Caption = ""
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.TextBox txtAudit
      Left = 240
      Top = 7920
      Width = 14520
      Height = 1020
      MultiLine = -1
      Locked = -1
      ScrollBars = 3
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.Label lblEdit
      Left = 240
      Top = 9060
      Width = 11000
      Height = 660
      Caption = "Local only; no save/post."
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.CommandButton cmdStop
      Left = 11340
      Top = 9060
      Width = 1500
      Height = 480
      Caption = "Dung"
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.CommandButton cmdClose
      Left = 13020
      Top = 9060
      Width = 1740
      Height = 480
      Caption = "Dong"
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.CommandButton cmdAudit
      Caption = "Chi tiet kiem tra"
      Left = 11340
      Top = 7380
      Width = 3420
      Height = 420
      BeginProperty Font
         Name = "Segoe UI"
         Size = 9
         Charset = 0
         Weight = 400
         Underline = 0
         Italic = 0
         Strikethrough = 0
      EndProperty
   End
   Begin VB.CommandButton cmdTrial
      Caption = "Phieu thu / Chinh sua"
      Left = 240
      Top = 7380
      Width = 3420
      Height = 420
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
   Begin VB.Timer tmrNext
      Enabled = 0
      Interval = 100
   End
End
Attribute VB_Name = "frmAutoReceiving"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MAX_FILES As Long = 100
Private mCount As Long, mNext As Long, mCurrent As Long, mLine As Long
Private mBusy As Boolean, mRendering As Boolean
Private mShowAudit As Boolean
Private mHotel As String
Private mPath(1 To MAX_FILES) As String
Private mData(1 To MAX_FILES) As TPurchaseDraft
Private mRows(1 To MAX_FILES) As Collection
Private mQty(1 To MAX_FILES) As Object
Private mReadOK(1 To MAX_FILES) As Boolean
Private mPOIds(1 To MAX_FILES) As Long
Private mStatus(1 To MAX_FILES) As String
Private mVendor(1 To MAX_FILES) As String
Private mAudit(1 To MAX_FILES) As String
Private mDesc(1 To MAX_FILES) As String
Private mGlyph(1 To MAX_FILES) As String
Private mSeri(1 To MAX_FILES) As String
Private mInvoice(1 To MAX_FILES) As String

Public Sub StartImport(ByVal multiple As Boolean)
    Dim files As Collection, path As Variant, singlePath As String
    If Not SQLSessionOpen() Then Exit Sub
    mHotel = SessionHotel()
    Set files = New Collection
    If multiple Then
        Set files = PickPDFs(Me.hWnd)
    Else
        singlePath = PickPDF(Me.hWnd)
        If Len(singlePath) > 0 Then files.Add singlePath
    End If
    If files.Count = 0 Then Exit Sub
    If files.Count > MAX_FILES Then
        MsgBox "Select at most 100 PDFs at a time.", vbExclamation: Exit Sub
    End If
    For Each path In files
        mCount = mCount + 1
        mPath(mCount) = CStr(path)
        mStatus(mCount) = "PENDING"
        lstQueue.AddItem ""
        RenderQueue mCount
    Next path
    mNext = 1: mBusy = True
    SetEditing False
    cmdClose.Enabled = False
    cmdStop.Enabled = True
    tmrNext.Enabled = True
    Me.Show vbModal
End Sub
Private Sub Form_Load()
    cmdTrial.Font.Name = "Segoe UI"
    cmdTrial.Enabled = False
    lblStatus.Font.Name = "Segoe UI"
    lstQueue.Font.Name = "Segoe UI"
    lblHeader.Font.Name = "Segoe UI"
    lblDesc.Font.Name = "Segoe UI"
    txtDesc.Font.Name = "Segoe UI"
    lblInvoice.Font.Name = "Segoe UI"
    txtSeri.Font.Name = "Segoe UI"
    txtInvoice.Font.Name = "Segoe UI"
    lblDate.Font.Name = "Segoe UI"
    lblCols.Font.Name = "Segoe UI"
    lstLines.Font.Name = "Segoe UI"
    lblQty.Font.Name = "Segoe UI"
    txtQty.Font.Name = "Segoe UI"
    lblTotal.Font.Name = "Segoe UI"
    txtAudit.Font.Name = "Segoe UI"
    lblEdit.Font.Name = "Segoe UI"
    cmdStop.Font.Name = "Segoe UI"
    cmdClose.Font.Name = "Segoe UI"
    cmdAudit.Font.Name = "Segoe UI"
    lblDesc.Caption = DecodeUnicodeHex("004400691EC5006E0020006700691EA30069002000280055006E00690063006F00640065002C002000741EF1002000630068007500791EC3006E0020005400430056004E00330029")
    lblInvoice.Caption = DecodeUnicodeHex("004B00FD0020006800691EC700750020002F002000531ED10020006800F300610020011101A1006E003A")
    lblCols.Caption = DecodeUnicodeHex("005400EA006E0020006800E0006E00670020007C00200110005600540020007C00200053004C002001111EB700740020007C0020011001A1006E00200067006900E10020007C0020004D00E30020006800E0006E00670020007C00200053004C002001111EC10020007800751EA500740020007C0020005400721EA1006E006700200074006800E10069")
    lblQty.Caption = DecodeUnicodeHex("0053004C002001111EC10020007800751EA5007400200028006B006800F4006E00670020007000681EA300690020007400681EF100630020006E00681EAD006E0029003A")
    cmdClose.Caption = DecodeUnicodeHex("011000F3006E0067")
    cmdStop.Caption = DecodeUnicodeHex("00441EEB006E0067")
    cmdAudit.Caption = DecodeUnicodeHex("00580065006D00200074006800F4006E0067002000740069006E0020006B00691EC3006D0020007400720061")
    txtAudit.Visible = False
    cmdAudit.Enabled = False
End Sub
Private Sub RenderQueue(ByVal i As Long)
    Dim title As String
    title = CStr(i) & " | " & AutoStatusText(mStatus(i)) & " | "
    If mReadOK(i) Then title = title & "PO " & mData(i).OrderNo & " | " & mData(i).VendorUnicode & " | "
    lstQueue.List(i - 1) = title & mPath(i)
End Sub
Private Sub tmrNext_Timer()
    Dim i As Long, j As Long, k As Long, why As String, a As Variant, duplicate As Boolean
    tmrNext.Enabled = False
    If Not mBusy Then Exit Sub
    i = mNext
    If i > mCount Then FinishImport: Exit Sub
    On Error GoTo Failed
    If Not SQLSessionOpen() Or SessionHotel() <> mHotel Then
        mStatus(i) = "SESSION_LOST": mAudit(i) = "Reconnect and run again."
        GoTo NextFile
    End If
    lblStatus.Caption = "Reading PDF and SQL: " & i & "/" & mCount & " | " & mHotel
    lblStatus.Refresh
    If Not ReadPurchasePDF(mPath(i), "auto", why) Then
        mStatus(i) = "PDF_ERROR": mAudit(i) = why: GoTo NextFile
    End If
    CopyDraft Draft, mData(i)
    mPOIds(i) = AutoPOId(Draft.OrderNo)
    mReadOK(i) = True
    mDesc(i) = Draft.DescriptionUnicode
    mGlyph(i) = AutoDescriptionGlyph(mDesc(i))
    ' Check the typed numeric PO, not textual leading-zero variants.
    For j = 1 To i - 1
        If mReadOK(j) Then
            If mPOIds(j) = mPOIds(i) Then
                duplicate = True
                mStatus(j) = "DUPLICATE_PDF"
                Set mQty(j) = Nothing
                RenderQueue j
            End If
        End If
    Next j
    If duplicate Then
        mStatus(i) = "DUPLICATE_PDF": mAudit(i) = "Repeated PO in this import. No quantity proposed."
        GoTo NextFile
    End If
    Set mRows(i) = PrepareAutoDraft(mData(i), mVendor(i), mAudit(i), mStatus(i))
    If mStatus(i) = "LOCAL_PLAN" Then
        Set mQty(i) = CreateObject("Scripting.Dictionary")
        For k = 1 To mRows(i).Count
            a = mRows(i).Item(k)
            mQty(i).Add CStr(k), CStr(a(3))
        Next k
    End If
    GoTo NextFile
Failed:
    mStatus(i) = "REVIEW_ERROR"
    mAudit(i) = "Local preparation failed: " & CStr(Err.Number)
    Set mQty(i) = Nothing
NextFile:
    DraftReady = False
    RenderQueue i
    mNext = i + 1
    tmrNext.Enabled = True
End Sub
Private Sub FinishImport()
    Dim i As Long, ready As Long, review As Long, pending As Long
    tmrNext.Enabled = False: mBusy = False
    For i = 1 To mCount
        Select Case mStatus(i)
            Case "LOCAL_PLAN": ready = ready + 1
            Case "PENDING": pending = pending + 1
            Case Else: review = review + 1
        End Select
    Next i
    lblStatus.Caption = "Local plans: " & ready & " | Review: " & review & " | Pending: " & pending & " | Hotel: " & mHotel
    cmdClose.Enabled = True: cmdStop.Enabled = False
    cmdAudit.Enabled = True
    If mCount > 0 Then lstQueue.ListIndex = 0
    ShowCurrent
End Sub
Private Sub SetEditing(ByVal enabled As Boolean)
    txtDesc.Enabled = enabled: txtSeri.Enabled = enabled: txtInvoice.Enabled = enabled
    txtQty.Enabled = False
    cmdTrial.Enabled = False
End Sub
Private Sub lstQueue_Click()
    If Not mBusy And Not mRendering Then ShowCurrent
End Sub
Private Sub ShowCurrent()
    Dim i As Long, k As Long, a As Variant, lines As Variant
    mRendering = True: mLine = 0
    i = lstQueue.ListIndex + 1: mCurrent = i
    SetEditing False
    lstLines.Clear: txtQty.Text = "": txtDesc.Text = "": txtSeri.Text = "": txtInvoice.Text = ""
    lblHeader.Caption = "": lblDate.Caption = "": lblTotal.Caption = "": txtAudit.Text = ""
    lblEdit.Caption = DecodeUnicodeHex("00421EA3006E0020006E006800E10070002000740072006F006E0067002000621ED90020006E00681EDB002C00200063006801B00061002000741EA1006F0020006300681EE9006E0067002000741EEB002E0020011000F3006E0067002000731EBD002000621ECF002000621EA3006E0020006E006800E10070002E")
    If i < 1 Or i > mCount Then GoTo Finished
    txtAudit.Text = Left$(mAudit(i), 20000)
    If Not mReadOK(i) Then
        lblHeader.Caption = AutoStatusText(mStatus(i))
        GoTo Finished
    End If
    With mData(i)
        lblHeader.Caption = "PO " & .OrderNo & DecodeUnicodeHex("0020007C0020004300F300200050004F0020007C0020004E00430043003A0020") & mVendor(i) & " - " & .VendorUnicode & vbCrLf & DecodeUnicodeHex("004E006700E000790020006300681EE9006E0067002000741EEB003A0020") & .OrderDate & " | Hotel: " & mHotel & " | " & AutoStatusText(mStatus(i))
        lblDate.Caption = DecodeUnicodeHex("004E006700E000790020006800F300610020011101A1006E003A0020") & .OrderDate & DecodeUnicodeHex("0020007C0020004B1EF3002F00731ED100200070006800691EBF0075003A00200063006801B000610020007800E100630020006D0069006E0068")
        txtDesc.Text = mDesc(i): txtSeri.Text = mSeri(i): txtInvoice.Text = mInvoice(i)
        If mRows(i) Is Nothing Then
            lines = Split(.RowsUnicode, vbCrLf)
            For k = 0 To UBound(lines): lstLines.AddItem lines(k): Next k
        Else
            For k = 1 To mRows(i).Count: lstLines.AddItem RowLabel(i, k): Next k
        End If
    End With
    SetEditing True
    cmdTrial.Enabled = True
    If mStatus(i) <> "LOCAL_PLAN" Then lblEdit.Caption = AutoStatusText(mStatus(i)) & DecodeUnicodeHex("002020140020004B006800F4006E0067002001111EC10020007800751EA500740020006E00681EAD007000200074006800EA006D003B00200063006801B000610020006C01B00075002000530051004C002E")
    UpdateTotal
    If lstLines.ListCount > 0 Then lstLines.ListIndex = 0
Finished:
    mRendering = False
    ShowLine
End Sub
Private Function RowLabel(ByVal i As Long, ByVal k As Long) As String
    Dim a As Variant, f As Variant, lines As Variant, qty As String
    a = mRows(i).Item(k)
    lines = Split(mData(i).RowsUnicode, vbCrLf)
    f = Split(lines(k - 1), " | ")
    qty = "-"
    If Not mQty(i) Is Nothing Then qty = CStr(mQty(i).Item(CStr(k)))
    RowLabel = f(1) & " | " & f(2) & " | " & a(3) & " | " & a(4) & " | " & a(7) & " | " & qty & " | " & AutoStatusText(CStr(a(PLAN_STATUS)))
End Function
Private Sub lstLines_Click()
    If Not mRendering Then ShowLine
End Sub
Private Sub ShowLine()
    Dim i As Long, k As Long, a As Variant
    If mBusy Or mRendering Then Exit Sub
    i = mCurrent: k = lstLines.ListIndex + 1: mLine = k
    mRendering = True
    txtQty.Enabled = False: txtQty.Text = ""
    If i < 1 Or k < 1 Then GoTo Finished
    If mRows(i) Is Nothing Then GoTo Finished
    a = mRows(i).Item(k)
    If Not mQty(i) Is Nothing Then
        txtQty.Text = CStr(mQty(i).Item(CStr(k)))
        txtQty.Enabled = (mStatus(i) = "LOCAL_PLAN")
    End If
    txtAudit.Text = "Item=" & a(7) & " | PO line=" & a(6) & " | UnitCode=" & a(8) & " | Location=" & a(9) & vbCrLf & Left$(mAudit(i), 19000)
Finished:
    mRendering = False
End Sub
Private Sub txtDesc_Change()
    Dim i As Long
    If mRendering Or mBusy Then Exit Sub
    i = mCurrent
    If i < 1 Then Exit Sub
    mDesc(i) = txtDesc.Text: mGlyph(i) = ""
    On Error GoTo Invalid
    mGlyph(i) = AutoDescriptionGlyph(mDesc(i))
    lblEdit.Caption = "Description converted to TCVN3 in memory. No SQL save."
    Exit Sub
Invalid:
    lblEdit.Caption = "Invalid description for TCVN3. Correct before future use."
End Sub
Private Sub txtSeri_Change()
    If mRendering Or mBusy Or mCurrent < 1 Then Exit Sub
    mSeri(mCurrent) = txtSeri.Text
End Sub
Private Sub txtInvoice_Change()
    If mRendering Or mBusy Or mCurrent < 1 Then Exit Sub
    mInvoice(mCurrent) = txtInvoice.Text
End Sub
Private Sub txtQty_Change()
    Dim i As Long, k As Long, a As Variant
    If mRendering Or mBusy Then Exit Sub
    i = mCurrent: k = mLine
    If i < 1 Or k < 1 Then Exit Sub
    If mStatus(i) <> "LOCAL_PLAN" Or mQty(i) Is Nothing Then Exit Sub
    a = mRows(i).Item(k)
    If Not AutoQtyValid(txtQty.Text, a) Then
        mQty(i).Item(CStr(k)) = ""
        lblEdit.Caption = "Invalid proposed quantity. Enter a positive number <= SQL remaining."
    Else
        mQty(i).Item(CStr(k)) = Trim$(txtQty.Text)
        lblEdit.Caption = "Local proposed quantity updated. No actual receipt confirmed."
    End If
    mRendering = True
    lstLines.List(k - 1) = RowLabel(i, k)
    lstLines.ListIndex = k - 1
    mRendering = False
    UpdateTotal
End Sub
Private Sub UpdateTotal()
    Dim i As Long, k As Long, a As Variant, q As Variant, price As Variant, total As Variant
    On Error GoTo InvalidTotal
    i = mCurrent
    If i < 1 Then Exit Sub
    lblTotal.Caption = "PDF total: " & mData(i).Total & " VND | Local plan: -"
    If mQty(i) Is Nothing Then Exit Sub
    total = CDec(0)
    For k = 1 To mRows(i).Count
        a = mRows(i).Item(k)
        If Not ParsePlanDecimal(CStr(mQty(i).Item(CStr(k))), q) Then Exit Sub
        If Not ParsePlanDecimal(CStr(a(4)), price) Then Exit Sub
        total = total + q * price
    Next k
    lblTotal.Caption = "PDF: " & mData(i).Total & " VND | Proposed: " & CStr(total) & " VND"
    Exit Sub
InvalidTotal:
    lblTotal.Caption = "Local total unavailable; review quantities."
End Sub
Private Sub cmdAudit_Click()
    mShowAudit = Not mShowAudit
    txtAudit.Visible = mShowAudit
    If mShowAudit Then
        cmdAudit.Caption = DecodeUnicodeHex("1EA8006E00200074006800F4006E0067002000740069006E0020006B00691EC3006D0020007400720061")
    Else
        cmdAudit.Caption = DecodeUnicodeHex("00580065006D00200074006800F4006E0067002000740069006E0020006B00691EC3006D0020007400720061")
    End If
End Sub
Private Sub cmdStop_Click()
    If mBusy Then FinishImport
End Sub
Private Sub cmdClose_Click()
    If Not mBusy Then Me.Hide
End Sub
Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mBusy Then
        Cancel = 1
    ElseIf UnloadMode = vbFormControlMenu Then
        Cancel = 1: Me.Hide
    End If
End Sub

Private Sub cmdTrial_Click()
    Dim i As Long, candidateRows As Collection
    If mBusy Or mRendering Then Exit Sub
    i = mCurrent
    If i < 1 Or i > mCount Then Exit Sub
    If Not mReadOK(i) Then Exit Sub
    Set candidateRows = mRows(i)
    frmReceiptTrial.OpenTrial mData(i), candidateRows, mHotel, mVendor(i), mDesc(i), mSeri(i), mInvoice(i), mStatus(i)
    Unload frmReceiptTrial
End Sub
