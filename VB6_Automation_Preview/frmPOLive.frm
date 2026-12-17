VERSION 5.00
Begin VB.Form frmPOLive
   Caption = "Smile BO v0.9.17 - SQL session / PO"
   ClientWidth = 10800
   ClientHeight = 8900
   StartUpPosition = 2
   Begin VB.Label lblDSN
      Left = 240
      Top = 300
      Width = 1800
      Height = 300
      Caption = "ODBC DSN"
   End
   Begin VB.Label lblDB
      Left = 240
      Top = 780
      Width = 1800
      Height = 300
      Caption = "Database"
   End
   Begin VB.Label lblUser
      Left = 240
      Top = 1260
      Width = 1800
      Height = 300
      Caption = "SQL user"
   End
   Begin VB.Label lblPass
      Left = 240
      Top = 1740
      Width = 1800
      Height = 300
      Caption = "SQL password"
   End
   Begin VB.TextBox txtDSN
      Left = 2200
      Top = 300
      Width = 4300
      Height = 360
      Text = "AMACC"
   End
   Begin VB.TextBox txtDB
      Left = 2200
      Top = 780
      Width = 4300
      Height = 360
      Text = "SMILE_BO"
   End
   Begin VB.TextBox txtUser
      Left = 2200
      Top = 1260
      Width = 4300
      Height = 360
   End
   Begin VB.TextBox txtPass
      Left = 2200
      Top = 1740
      Width = 4300
      Height = 360
      PasswordChar = "*"
   End
   Begin VB.CheckBox chkWindows
      Left = 6700
      Top = 300
      Width = 3300
      Height = 360
      Caption = "Windows authentication"
   End
   Begin VB.Label lblHotel
      Left = 240
      Top = 2220
      Width = 1800
      Height = 300
      Caption = "Expected HotelID"
   End
   Begin VB.TextBox txtHotel
      Left = 2200
      Top = 2220
      Width = 4300
      Height = 360
   End
   Begin VB.CheckBox chkReadOnly
      Left = 240
      Top = 2700
      Width = 10000
      Height = 420
      Caption = "Authorized account (read-only unless TEST copy confirmed)"
   End
   Begin VB.CommandButton cmdQuery
      Left = 6700
      Top = 1260
      Width = 3000
      Height = 480
      Caption = "Query PO (read only)"
   End
   Begin VB.CommandButton cmdClose
      Left = 6700
      Top = 1800
      Width = 3000
      Height = 420
      Caption = "Close"
   End
   Begin VB.CommandButton cmdDraft
      Left = 6700
      Top = 780
      Width = 3000
      Height = 420
      Caption = "Phieu nhap (local)"
      Enabled = 0
   End
   Begin VB.Label lblPO
      Left = 240
      Top = 3180
      Width = 10200
      Height = 480
      Caption = "PO"
   End
   Begin VB.TextBox txtResult
      Left = 240
      Top = 3700
      Width = 10200
      Height = 4800
      Locked = -1
      MultiLine = -1
      ScrollBars = 3
   End
End
Attribute VB_Name = "frmPOLive"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mPO As Long
Private mDate As String
Private mPDFSummary As String
Private mBusy As Boolean
Private mRows As Collection
Private mVendor As String
Private mGlyphRows As String
Private mDescription As String
Private mConnectOnly As Boolean

Public Sub ConnectOnly()
    mConnectOnly = True
    mPO = 0
    Set mRows = Nothing
    cmdDraft.Enabled = False
    cmdDraft.Visible = False
    cmdQuery.Caption = "Connect SQL"
    cmdQuery.Enabled = True
    lblPO.Caption = "Select expected HotelID; actual PO hotel checked on each query."
    txtResult.Font.Name = "Segoe UI"
    txtResult.Text = "Use a SELECT-only account for live SQL. SMILE_BO_TEST can enable an isolated description probe. Credentials are not saved."
    PrepareSessionControls
    Me.Show vbModal
End Sub

Private Sub PrepareSessionControls()
    Dim active As Boolean
    active = SQLSessionOpen()
    If active Then
        txtDSN.Text = SessionDSN()
        txtDB.Text = SessionDB()
        txtHotel.Text = SessionHotel()
        txtUser.Text = SessionUser()
        If SessionWindows() Then
            chkWindows.Value = 1
        Else
            chkWindows.Value = 0
        End If
        chkReadOnly.Value = 1
    Else
        chkReadOnly.Value = 0
    End If
    txtPass.Text = ""
    txtDSN.Enabled = Not active
    txtDB.Enabled = Not active
    txtHotel.Enabled = Not active
    chkWindows.Enabled = Not active
    chkReadOnly.Enabled = Not active
    txtUser.Enabled = (Not active And chkWindows.Value = 0)
    txtPass.Enabled = txtUser.Enabled
End Sub

Public Sub InspectDraft(ByVal orderNo As String, ByVal orderDate As String, ByVal vendorGlyph As String, ByVal rowsGlyph As String, ByVal total As String, ByVal descriptionGlyph As String, Optional ByVal vendorUnicode As String = "", Optional ByVal rowsUnicode As String = "")
    Dim id As Long
    On Error GoTo InvalidPO
    If Len(orderNo) = 0 Or orderNo Like "*[!0-9]*" Then GoTo InvalidPO
    id = CLng(orderNo)
    If id <= 0 Then GoTo InvalidPO
    mConnectOnly = False
    cmdDraft.Visible = True
    cmdQuery.Caption = "Query PO"
    cmdQuery.Enabled = True
    Set mRows = Nothing
    cmdDraft.Enabled = False
    mVendor = vendorGlyph
    mGlyphRows = rowsGlyph
    mDescription = descriptionGlyph
    mPO = id
    mDate = orderDate
    lblPO.Caption = "PDF PO: " & orderNo & " | Date: " & mDate & " | Read only."
    txtResult.Font.Name = "Segoe UI"
    If Len(vendorUnicode) = 0 Then vendorUnicode = TCVN3ToUnicode(vendorGlyph)
    If Len(rowsUnicode) = 0 Then rowsUnicode = TCVN3ToUnicode(rowsGlyph)
    mPDFSummary = "PDF: " & vendorUnicode & vbCrLf & rowsUnicode & vbCrLf & "PDF total: " & total & vbCrLf & vbCrLf
    txtResult.Text = Left$(mPDFSummary, 10000)
    PrepareSessionControls
    Me.Show vbModal
    Exit Sub
InvalidPO:
    MsgBox "Invalid PO number for SQL int.", vbExclamation
End Sub

Private Sub chkWindows_Click()
    InvalidateReview
    txtUser.Enabled = (chkWindows.Value = 0)
    txtPass.Enabled = (chkWindows.Value = 0)
    If chkWindows.Value <> 0 Then txtPass.Text = ""
End Sub

Private Sub cmdQuery_Click()
    Dim cn As Object, result As String, pass As String
    Dim stepName As String, diagnostic As String, failureNumber As Long
    Dim testWrite As Boolean
    If mBusy Then Exit Sub
    txtResult.Text = ""
    Set mRows = Nothing
    cmdDraft.Enabled = False
    If chkReadOnly.Value <> 1 Then
        MsgBox "Confirm authorized account. Use SELECT-only outside the test copy.", vbExclamation
        Exit Sub
    End If
    mBusy = True
    cmdQuery.Enabled = False
    cmdClose.Enabled = False
    On Error GoTo Failed
    pass = txtPass.Text
    txtPass.Text = ""
    txtResult.Text = "Querying SQL Server..."
    txtResult.Refresh
    stepName = "ODBC open / database verification"
    If Not SQLSessionOpen() Then
        If Not txtDSN.Enabled Then Err.Raise vbObjectError + 975, , "Connection lost. Re-enter credentials to connect again."
        If StrComp(Trim$(txtDB.Text), "SMILE_BO_TEST", vbTextCompare) = 0 Then
            testWrite = (MsgBox("Enable the description write probe ONLY in the isolated restored SMILE_BO_TEST database? No new voucher or posting. Choose No for read-only.", vbYesNo Or vbQuestion Or vbDefaultButton2) = vbYes)
        End If
        StartSQLSession Trim$(txtDSN.Text), Trim$(txtDB.Text), Trim$(txtHotel.Text), chkWindows.Value = 1, Trim$(txtUser.Text), pass, testWrite
    End If
    pass = ""
    Set cn = CurrentSQLConnection()
    PrepareSessionControls
    txtResult.Text = "Connected; database verified." & vbCrLf & SQLSessionLabel() & vbCrLf
    If mConnectOnly Then GoTo Finished
    stepName = "HotelID validation"
    RequirePOHotel cn, mPO, SessionHotel()
    stepName = "PO report"
    result = POLiveReport(cn, mPO, mDate, SessionHotel(), mVendor)
    txtResult.Text = Left$(mPDFSummary, 8000) & result
    stepName = "Local draft comparison"
    Set mRows = BuildDraftReview(cn, mPO, mDate, mVendor, mGlyphRows, SessionHotel())
    txtResult.Text = Left$(mPDFSummary, 8000) & DraftMatchSummary(mRows) & vbCrLf & vbCrLf & result
    cmdDraft.Enabled = True
    GoTo Finished
Failed:
    failureNumber = Err.Number
    Select Case failureNumber
        Case vbObjectError + 965, vbObjectError + 966, vbObjectError + 990, vbObjectError + 974, vbObjectError + 975
            diagnostic = Err.Description
        Case Else
            diagnostic = SafeAdoDiagnostic(cn, failureNumber)
    End Select
    Set mRows = Nothing
    cmdDraft.Enabled = False
    ' A wrong/missing hotel is a data rejection, not a failed login.
    If failureNumber <> vbObjectError + 974 And failureNumber <> vbObjectError + 975 Then CloseSQLSession
    PrepareSessionControls
    txtResult.Text = txtResult.Text & vbCrLf & "FAILED STAGE: " & stepName & vbCrLf & diagnostic & vbCrLf & "READ FAILED. Check ODBC and SQL permissions; no data written."
Finished:
    On Error Resume Next
    Set cn = Nothing
    pass = ""
    txtPass.Text = ""
    mBusy = False
    cmdQuery.Enabled = Not (mConnectOnly And SQLSessionOpen())
    cmdClose.Enabled = True
End Sub

Private Sub cmdClose_Click()
    If Not mBusy Then
        txtPass.Text = ""
        Me.Hide
    End If
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If mBusy Then
        Cancel = 1
    ElseIf UnloadMode = vbFormControlMenu Then
        Cancel = 1
        txtPass.Text = ""
        Me.Hide
    End If
End Sub

Private Sub cmdDraft_Click()
    If mBusy Then Exit Sub
    If mRows Is Nothing Then Exit Sub
    frmPODraftReview.Review mRows, mPO, mDate, mVendor, mDescription
    Unload frmPODraftReview
End Sub

Private Sub InvalidateReview()
    Set mRows = Nothing
    cmdDraft.Enabled = False
End Sub
Private Sub txtHotel_Change()
    InvalidateReview
End Sub
Private Sub txtDSN_Change()
    InvalidateReview
End Sub
Private Sub txtDB_Change()
    InvalidateReview
End Sub
Private Sub txtUser_Change()
    InvalidateReview
End Sub
Private Sub chkReadOnly_Click()
    InvalidateReview
End Sub
