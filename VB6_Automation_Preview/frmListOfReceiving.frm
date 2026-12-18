VERSION 5.00
Begin VB.Form frmListOfReceiving
   Caption = "Smile BO v0.9.23 - List Of Receiving"
   ClientWidth = 12840
   ClientHeight = 9480
   StartUpPosition = 2
   Begin VB.Label lblFrom
      Left = 240
      Top = 180
      Width = 1500
      Height = 300
      Caption = "From (dd/mm/yyyy)"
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
   Begin VB.Label lblTo
      Left = 2160
      Top = 180
      Width = 1500
      Height = 300
      Caption = "To (dd/mm/yyyy)"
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
   Begin VB.Label lblSource
      Left = 4080
      Top = 180
      Width = 1800
      Height = 300
      Caption = "Voucher source"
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
   Begin VB.Label lblVendor
      Left = 6840
      Top = 180
      Width = 3200
      Height = 300
      Caption = "Vendor name / code"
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
   Begin VB.TextBox txtFrom
      Left = 240
      Top = 540
      Width = 1740
      Height = 405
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
   Begin VB.TextBox txtTo
      Left = 2160
      Top = 540
      Width = 1740
      Height = 405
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
   Begin VB.ComboBox cboSource
      Left = 4080
      Top = 540
      Width = 2520
      Height = 420
      Style = 2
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
   Begin VB.TextBox txtVendor
      Left = 6840
      Top = 540
      Width = 3360
      Height = 405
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
   Begin VB.CommandButton cmdSearch
      Left = 10440
      Top = 510
      Width = 2160
      Height = 495
      Caption = "Search / Load"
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
   Begin VB.Label lblColumns
      Left = 240
      Top = 1200
      Width = 12360
      Height = 360
      Caption = "Date | Source | Voucher no. | Vendor | TotalAmountVN"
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
   Begin VB.ListBox lstReceipts
      Left = 240
      Top = 1620
      Width = 12360
      Height = 4620
      IntegralHeight = 0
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
   Begin VB.Label lblCount
      Left = 240
      Top = 6300
      Width = 12360
      Height = 360
      Caption = "Connect SQL, then Search."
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
   Begin VB.TextBox txtSelected
      Left = 240
      Top = 6780
      Width = 12360
      Height = 1020
      Locked = -1
      MultiLine = -1
      ScrollBars = 2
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
   Begin VB.CommandButton cmdEdit
      Left = 240
      Top = 7980
      Width = 2160
      Height = 540
      Caption = "Detail"
      Enabled = 0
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
   Begin VB.CommandButton cmdImportPO
      Left = 2640
      Top = 7980
      Width = 2640
      Height = 540
      Caption = "Nhap kho tu PDF"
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
   Begin VB.CommandButton cmdBatchPO
      Left = 5520
      Top = 7980
      Width = 2640
      Height = 540
      Caption = "Nhap nhieu PDF"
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
   Begin VB.CommandButton cmdDeleteTrial
      Left = 8400
      Top = 7980
      Width = 1800
      Height = 540
      Caption = "Delete trial"
      Enabled = 0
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
      Left = 10440
      Top = 7980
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
   Begin VB.Label lblOffline
      Left = 240
      Top = 8820
      Width = 7500
      Height = 420
      Caption = "SQL: disconnected"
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
   Begin VB.CommandButton cmdSession
      Left = 8040
      Top = 8700
      Width = 2160
      Height = 540
      Caption = "Ket noi"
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
   Begin VB.CommandButton cmdDisconnect
      Left = 10440
      Top = 8700
      Width = 2160
      Height = 540
      Caption = "Ngat ket noi"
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
Attribute VB_Name = "frmListOfReceiving"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mRows As Collection
Private mBusy As Boolean
Private mLoading As Boolean
Private mHotel As String
Private mInitialConnect As Boolean

Private Sub Form_Load()
    mLoading = True
    txtFrom.Text = Format$(DateSerial(Year(Date), Month(Date), 1), "dd\/mm\/yyyy")
    txtTo.Text = Format$(Date, "dd\/mm\/yyyy")
    cboSource.AddItem "All sources"
    cboSource.AddItem "Temporary"
    cboSource.AddItem "Official table"
    cboSource.AddItem DecodeUnicodeHex("0050006800691EBF00750020007400681EED0020006C006F00630061006C")
    cmdDeleteTrial.Caption = DecodeUnicodeHex("005800F3006100200070006800691EBF00750020007400681EED")
    cboSource.ListIndex = 0
    mLoading = False
    RefreshSessionStatus
End Sub
Private Sub ClearList()
    Set mRows = Nothing
    mHotel = ""
    lstReceipts.Clear
    txtSelected.Text = ""
    cmdEdit.Enabled = False
    cmdDeleteTrial.Enabled = False
    lblCount.Caption = "Search / Load to refresh."
End Sub
Private Sub RefreshSessionStatus()
    lblOffline.Caption = SQLSessionLabel()
    cmdDisconnect.Enabled = SQLSessionOpen()
    cmdSession.Enabled = Not cmdDisconnect.Enabled
    cmdSearch.Enabled = cmdDisconnect.Enabled And Not mBusy
    If Not cmdDisconnect.Enabled Then ClearList
    If Len(mHotel) > 0 And mHotel <> SessionHotel() Then ClearList
End Sub
Private Sub Form_Activate()
    Dim reason As String
    RefreshSessionStatus
    If mInitialConnect Or mBusy Then Exit Sub
    mInitialConnect = True
    If SQLSessionOpen() Then Exit Sub
    lblOffline.Caption = "Connecting SmileLocal..."
    lblOffline.Refresh
    If TryStartRememberedSmile(reason) Then
        RefreshSessionStatus
        cmdSearch_Click
    Else
        RefreshSessionStatus
        lblOffline.Caption = "SmileLocal: " & Left$(reason, 180)
    End If
End Sub
Private Sub cmdSession_Click()
    Dim reason As String
    If TryStartRememberedSmile(reason) Then
        RefreshSessionStatus
        cmdSearch_Click
        Exit Sub
    End If
    frmPOLive.ConnectOnly reason
    Unload frmPOLive
    ClearList
    RefreshSessionStatus
    If SQLSessionOpen() Then cmdSearch_Click
End Sub
Private Sub cmdDisconnect_Click()
    CloseSQLSession
    DraftReady = False
    ClearList
    RefreshSessionStatus
End Sub
Private Sub cmdSearch_Click()
    Dim cn As Object, fromDay As Date, toDay As Date, source As String, row As Variant
    Dim limited As Boolean, scanned As Long, message As String
    If mBusy Then Exit Sub
    ClearList
    mBusy = True: cmdSearch.Enabled = False
    On Error GoTo Failed
    fromDay = ReceivingDate(txtFrom.Text): toDay = ReceivingDate(txtTo.Text)
    Select Case cboSource.ListIndex
        Case 0: source = "ALL"
        Case 1: source = "TEMP"
        Case 2: source = "OFFICIAL"
        Case 3: source = "TRIAL"
        Case Else: Err.Raise vbObjectError + 981, , "Select voucher source."
    End Select
    Set cn = CurrentSQLConnection()
    mHotel = SessionHotel()
    lblCount.Caption = "Loading...": lblCount.Refresh
    Set mRows = ReadReceivingList(cn, mHotel, fromDay, toDay, source, Trim$(txtVendor.Text), limited, scanned)
    For Each row In mRows
        lstReceipts.AddItem CStr(row(2))
    Next row
    message = CStr(mRows.Count) & " shown / " & CStr(scanned) & " scanned | " & mHotel
    If limited Then message = message & " | LIMIT 500: narrow date/source; vendor search is partial."
    lblCount.Caption = message
    If lstReceipts.ListCount > 0 Then lstReceipts.ListIndex = 0
    GoTo Finished
Failed:
    message = Err.Description
    ClearList
    lblCount.Caption = Left$(message, 200)
    MsgBox message, vbExclamation
Finished:
    Set cn = Nothing
    mBusy = False
    RefreshSessionStatus
    lstReceipts_Click
End Sub
Private Sub lstReceipts_Click()
    Dim row As Variant
    cmdEdit.Enabled = False
    cmdDeleteTrial.Enabled = False
    txtSelected.Text = ""
    If mRows Is Nothing Then Exit Sub
    If lstReceipts.ListIndex < 0 Then Exit Sub
    row = mRows.Item(lstReceipts.ListIndex + 1)
    txtSelected.Text = CStr(row(2)) & vbCrLf & "Period: " & CStr(row(5)) & " | " & CStr(row(4))
    cmdEdit.Enabled = Not mBusy And SQLSessionOpen()
    cmdDeleteTrial.Enabled = cmdEdit.Enabled And CBool(row(7))
End Sub
Private Sub lstReceipts_DblClick()
    If cmdEdit.Enabled Then cmdEdit_Click
End Sub
Private Sub cmdEdit_Click()
    Dim cn As Object, row As Variant, detail As String
    If mBusy Then Exit Sub
    On Error GoTo Failed
    If mRows Is Nothing Then Exit Sub
    If lstReceipts.ListIndex < 0 Then Exit Sub
    If mHotel <> SessionHotel() Then Err.Raise vbObjectError + 981, , "Session changed. Reload list."
    row = mRows.Item(lstReceipts.ListIndex + 1)
    Set cn = CurrentSQLConnection()
    detail = ReadReceivingDetail(cn, mHotel, CStr(row(0)), CStr(row(1)))
    frmReceivingBrowseDetail.ShowDetail detail
    Unload frmReceivingBrowseDetail
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub
Private Sub cmdDeleteTrial_Click()
    Dim row As Variant, voucher As String
    If mBusy Or Not cmdDeleteTrial.Enabled Then Exit Sub
    On Error GoTo Failed
    If mRows Is Nothing Then Exit Sub
    If lstReceipts.ListIndex < 0 Then Exit Sub
    row = mRows.Item(lstReceipts.ListIndex + 1)
    If Not CBool(row(7)) Or CStr(row(0)) <> "TEMP" Or mHotel <> SessionHotel() Then Exit Sub
    If MsgBox(DecodeUnicodeHex("005800F3006100200070006800691EBF00750020007400681EED0020006C006F00630061006C") & " " & CStr(row(6)) & "?", vbYesNo Or vbQuestion Or vbDefaultButton2) <> vbYes Then Exit Sub
    mBusy = True: cmdDeleteTrial.Enabled = False: cmdSearch.Enabled = False
    voucher = DeleteLocalReceiptTrial(mHotel, CStr(row(1)), CStr(row(6)))
    MsgBox DecodeUnicodeHex("011000E30020007800F300610020007600E00020006B00691EC3006D00200074007200610020006C1EA10069002000740072006F006E0067002000530051004C003A") & " " & voucher, vbInformation
    mBusy = False
    cmdSearch_Click
    Exit Sub
Failed:
    mBusy = False
    MsgBox Err.Description, vbExclamation
    RefreshSessionStatus
    lstReceipts_Click
End Sub

Private Sub txtFrom_Change()
    If Not mLoading Then ClearList
End Sub
Private Sub txtTo_Change()
    If Not mLoading Then ClearList
End Sub
Private Sub txtVendor_Change()
    If Not mLoading Then ClearList
End Sub
Private Sub cboSource_Click()
    If Not mLoading Then ClearList
End Sub
Private Sub OpenAutoReceiving(ByVal multiple As Boolean)
    If mBusy Then Exit Sub
    If Not SQLSessionOpen() Then
        cmdSession_Click
        If Not SQLSessionOpen() Then Exit Sub
    End If
    frmAutoReceiving.StartImport multiple
    Unload frmAutoReceiving
    DraftReady = False
    RefreshSessionStatus
    If SQLSessionOpen() Then cmdSearch_Click
End Sub
Private Sub cmdImportPO_Click()
    OpenAutoReceiving False
End Sub
Private Sub cmdBatchPO_Click()
    OpenAutoReceiving True
End Sub
Private Sub cmdClose_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    CloseSQLSession
End Sub
