VERSION 5.00
Begin VB.Form frmPOBatch
   Caption = "Nhap nhieu PDF - OFFLINE PREVIEW"
   ClientWidth = 12000
   ClientHeight = 8400
   StartUpPosition = 2
   Begin VB.CommandButton cmdAdd
      Left = 240
      Top = 180
      Width = 1800
      Height = 450
      Caption = "Them PDF..."
   End
   Begin VB.CommandButton cmdRun
      Left = 2160
      Top = 180
      Width = 1800
      Height = 450
      Caption = "Kiem tra tat ca"
   End
   Begin VB.CommandButton cmdStop
      Left = 4080
      Top = 180
      Width = 1500
      Height = 450
      Caption = "Dung"
   End
   Begin VB.CommandButton cmdClear
      Left = 5700
      Top = 180
      Width = 1500
      Height = 450
      Caption = "Xoa danh sach"
   End
   Begin VB.ComboBox cboMode
      Left = 7440
      Top = 240
      Width = 4200
      Height = 315
      Style = 2
   End
   Begin VB.ListBox lstQueue
      Left = 240
      Top = 840
      Width = 11520
      Height = 2640
   End
   Begin VB.Label lblStatus
      Left = 240
      Top = 3600
      Width = 11520
      Height = 480
      Caption = "Chon cac PDF. Khong ket noi database."
   End
   Begin VB.TextBox txtDetail
      Left = 240
      Top = 4200
      Width = 11520
      Height = 3240
      MultiLine = -1
      Locked = -1
      ScrollBars = 3
   End
   Begin VB.CommandButton cmdLive
      Left = 240
      Top = 7680
      Width = 3200
      Height = 480
      Caption = "Tra PO SQL (read only)"
      Enabled = 0
   End
   Begin VB.CommandButton cmdPreview
      Left = 6600
      Top = 7680
      Width = 3060
      Height = 480
      Caption = "Xem phieu nhap"
   End
   Begin VB.CommandButton cmdClose
      Left = 9840
      Top = 7680
      Width = 1920
      Height = 480
      Caption = "Thoat"
   End
   Begin VB.Timer tmrNext
      Enabled = 0
      Interval = 100
   End
End
Attribute VB_Name = "frmPOBatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Const MAX_QUEUE As Long = 100
Private mCount As Long
Private mNext As Long
Private mBusy As Boolean
Private mPaths(1 To MAX_QUEUE) As String
Private mDrafts(1 To MAX_QUEUE) As TPurchaseDraft
Private mOK(1 To MAX_QUEUE) As Boolean
Private mDuplicate(1 To MAX_QUEUE) As Boolean
Private mStatus(1 To MAX_QUEUE) As String
Private mError(1 To MAX_QUEUE) As String

Private Sub Form_Load()
    cboMode.AddItem "Tu dong nhan dien NCC"
    cboMode.AddItem "NCC la Unicode"
    cboMode.AddItem "NCC la TCVN3"
    cboMode.ListIndex = 0
    txtDetail.Font.Name = "Segoe UI"
    UpdateButtons
End Sub

Private Sub UpdateButtons()
    cmdAdd.Enabled = Not mBusy
    cmdClear.Enabled = Not mBusy
    cmdRun.Enabled = Not mBusy And mCount > 0
    cmdStop.Enabled = mBusy
    cboMode.Enabled = Not mBusy
    cmdClose.Enabled = Not mBusy
    cmdPreview.Enabled = False
    cmdLive.Enabled = False
    If Not mBusy And lstQueue.ListIndex >= 0 Then
        cmdPreview.Enabled = mOK(lstQueue.ListIndex + 1) And Not mDuplicate(lstQueue.ListIndex + 1)
        cmdLive.Enabled = cmdPreview.Enabled
    End If
End Sub

Private Sub RenderRow(ByVal i As Long)
    Dim title As String
    title = CStr(i) & " | " & mStatus(i) & " | "
    If mOK(i) Then title = title & "PO " & mDrafts(i).OrderNo & " | "
    lstQueue.List(i - 1) = title & mPaths(i)
End Sub

Private Sub cmdAdd_Click()
    Dim chosen As Collection, item As Variant, i As Long, exists As Boolean
    Set chosen = PickPDFs(Me.hWnd)
    For Each item In chosen
        exists = False
        For i = 1 To mCount
            If StrComp(mPaths(i), CStr(item), vbTextCompare) = 0 Then exists = True
        Next i
        If Not exists Then
            If mCount = MAX_QUEUE Then
                MsgBox "Maximum 100 PDFs per queue.", vbExclamation
                Exit For
            End If
            mCount = mCount + 1
            mPaths(mCount) = CStr(item)
            mStatus(mCount) = "PENDING"
            lstQueue.AddItem ""
            RenderRow mCount
        End If
    Next item
    InvalidateQueue
    lblStatus.Caption = "Can kiem tra lai toan bo danh sach."
    UpdateButtons
End Sub

Private Sub InvalidateQueue()
    Dim i As Long
    For i = 1 To mCount
        mOK(i) = False
        mDuplicate(i) = False
        mError(i) = ""
        mStatus(i) = "PENDING"
        RenderRow i
    Next i
    txtDetail.Text = ""
    DraftReady = False
    UpdateButtons
End Sub

Private Sub cboMode_Click()
    If Not mBusy Then InvalidateQueue
End Sub

Private Sub cmdRun_Click()
    If mBusy Or mCount = 0 Then Exit Sub
    InvalidateQueue
    mNext = 1
    mBusy = True
    UpdateButtons
    tmrNext.Enabled = True
End Sub

Private Sub tmrNext_Timer()
    Dim mode As String, i As Long, j As Long, why As String
    tmrNext.Enabled = False
    If Not mBusy Then Exit Sub
    i = mNext
    If i > mCount Then
        FinishQueue "Kiem tra xong"
        Exit Sub
    End If
    lblStatus.Caption = "Dang doc " & CStr(i) & "/" & CStr(mCount)
    lblStatus.Refresh
    mode = "auto"
    If cboMode.ListIndex = 1 Then mode = "unicode"
    If cboMode.ListIndex = 2 Then mode = "tcvn3"
    If ReadPurchasePDF(mPaths(i), mode, why) Then
        CopyDraft Draft, mDrafts(i)
        mOK(i) = True
        mStatus(i) = Draft.ReferenceStatus
        For j = 1 To i - 1
            If mOK(j) Then
                If mDrafts(j).OrderNo = Draft.OrderNo Then
                    mDuplicate(j) = True
                    mDuplicate(i) = True
                    mStatus(j) = "DUPLICATE_PO"
                    mStatus(i) = "DUPLICATE_PO"
                    RenderRow j
                End If
            End If
        Next j
    Else
        mStatus(i) = "ERROR"
        mError(i) = why
    End If
    DraftReady = False
    RenderRow i
    mNext = i + 1
    tmrNext.Enabled = True
End Sub

Private Sub FinishQueue(ByVal message As String)
    Dim i As Long, good As Long, dup As Long, pending As Long, failed As Long
    tmrNext.Enabled = False
    mBusy = False
    For i = 1 To mCount
        If mDuplicate(i) Then
            dup = dup + 1
        ElseIf mOK(i) Then
            good = good + 1
        ElseIf mStatus(i) = "ERROR" Then
            failed = failed + 1
        Else
            pending = pending + 1
        End If
    Next i
    lblStatus.Caption = message & " | Read: " & good & " | Duplicate: " & dup & " | Error: " & failed & " | Pending: " & pending
    lstQueue_Click
    UpdateButtons
End Sub

Private Sub cmdStop_Click()
    FinishQueue "Da dung (sau PDF hien tai)"
End Sub

Private Sub lstQueue_Click()
    Dim i As Long
    i = lstQueue.ListIndex + 1
    If i < 1 Then
        txtDetail.Text = ""
    ElseIf mOK(i) Then
        With mDrafts(i)
            txtDetail.Text = mStatus(i) & " | NCC code: " & .CandidateVendorCode & vbCrLf & "PO: " & .OrderNo & " | Date: " & .OrderDate & " | Total: " & .Total & vbCrLf & .VendorUnicode & vbCrLf & .RowsUnicode & vbCrLf & vbCrLf & .LineCheck
            If .CaseFolded Then txtDetail.Text = txtDetail.Text & vbCrLf & "Review uppercase TCVN3 glyphs."
        End With
    Else
        txtDetail.Text = mStatus(i) & vbCrLf & mError(i)
    End If
    UpdateButtons
End Sub

Private Sub cmdPreview_Click()
    Dim i As Long
    If mBusy Then Exit Sub
    i = lstQueue.ListIndex + 1
    If i < 1 Then Exit Sub
    If Not mOK(i) Or mDuplicate(i) Then Exit Sub
    CopyDraft mDrafts(i), Draft
    DraftReady = True
    frmReceivingHeader.ShowImportedPreview
    Unload frmReceivingHeader
    DraftReady = False
End Sub

Private Sub cmdClear_Click()
    InvalidateQueue
    mCount = 0
    lstQueue.Clear
    lblStatus.Caption = "Chon cac PDF."
    UpdateButtons
End Sub

Private Sub cmdClose_Click()
    If Not mBusy Then Me.Hide
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mBusy Then Cancel = 1
End Sub

Private Sub cmdLive_Click()
    Dim i As Long
    If mBusy Then Exit Sub
    i = lstQueue.ListIndex + 1
    If i < 1 Then Exit Sub
    If Not mOK(i) Or mDuplicate(i) Then Exit Sub
    With mDrafts(i)
        frmPOLive.InspectDraft .OrderNo, .OrderDate, .VendorGlyph, .RowsGlyph, .Total, .DescriptionGlyph, .VendorUnicode, .RowsUnicode
    End With
    Unload frmPOLive
End Sub
