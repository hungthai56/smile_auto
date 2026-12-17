VERSION 5.00
Begin VB.Form frmReceiptTrial
   Caption = "Smile Auto v0.9.17 - Receipt editor"
   ClientWidth = 14600
   ClientHeight = 8640
   StartUpPosition = 2
   Begin VB.Label lblContext
      Left = 240
      Top = 180
      Width = 14100
      Height = 660
      Caption = "LOCAL TEST ONLY - no SQL changes"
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
   Begin VB.Label lblVDate
      Left = 240
      Top = 900
      Width = 3000
      Height = 300
      Caption = "Ngay chung tu"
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
   Begin VB.TextBox txtVDate
      Left = 240
      Top = 1260
      Width = 3000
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
   Begin VB.Label lblIDate
      Left = 3500
      Top = 900
      Width = 3000
      Height = 300
      Caption = "Ngay hoa don"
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
   Begin VB.TextBox txtIDate
      Left = 3500
      Top = 1260
      Width = 3000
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
   Begin VB.Label lblSeri
      Left = 6760
      Top = 900
      Width = 3000
      Height = 300
      Caption = "Ky hieu"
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
   Begin VB.TextBox txtSeri
      Left = 6760
      Top = 1260
      Width = 3000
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
   Begin VB.Label lblInvoice
      Left = 10020
      Top = 900
      Width = 4200
      Height = 300
      Caption = "So hoa don"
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
   Begin VB.TextBox txtInvoice
      Left = 10020
      Top = 1260
      Width = 4200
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
   Begin VB.Label lblDesc
      Left = 240
      Top = 1800
      Width = 14100
      Height = 300
      Caption = "Dien giai"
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
   Begin VB.TextBox txtDesc
      Left = 240
      Top = 2160
      Width = 14100
      Height = 420
      MaxLength = 250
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
   Begin VB.Label lblRows
      Left = 240
      Top = 2700
      Width = 14100
      Height = 300
      Caption = "Mat hang | DVT | Kho | SL | Don gia | Thanh tien | Ma hang"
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
   Begin VB.ListBox lstRows
      Left = 240
      Top = 3060
      Width = 14100
      Height = 2460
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
   Begin VB.Label lblWarehouse
      Left = 240
      Top = 5700
      Width = 4100
      Height = 300
      Caption = "Kho / ma kho"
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
   Begin VB.TextBox txtWarehouse
      Left = 240
      Top = 6060
      Width = 4100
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
   Begin VB.Label lblUnit
      Left = 4500
      Top = 5700
      Width = 1500
      Height = 300
      Caption = "DVT"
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
   Begin VB.TextBox txtUnit
      Left = 4500
      Top = 6060
      Width = 1500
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
   Begin VB.Label lblQty
      Left = 6160
      Top = 5700
      Width = 1800
      Height = 300
      Caption = "So luong"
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
   Begin VB.TextBox txtQty
      Left = 6160
      Top = 6060
      Width = 1800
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
   Begin VB.Label lblPrice
      Left = 8120
      Top = 5700
      Width = 2300
      Height = 300
      Caption = "Don gia"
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
   Begin VB.TextBox txtPrice
      Left = 8120
      Top = 6060
      Width = 2300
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
   Begin VB.Label lblAmount
      Left = 10580
      Top = 5700
      Width = 3760
      Height = 300
      Caption = "Thanh tien (sua duoc)"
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
   Begin VB.TextBox txtAmount
      Left = 10580
      Top = 6060
      Width = 3760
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
   Begin VB.Label lblTotal
      Left = 240
      Top = 6660
      Width = 14100
      Height = 360
      Caption = "Tong tien thu: 0 VND"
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
   Begin VB.Label lblNotice
      Left = 240
      Top = 7140
      Width = 10000
      Height = 540
      Caption = "Local edits. Test SQL writes description only on isolated test copy."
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
   Begin VB.CommandButton cmdSQLProbe
      Left = 10500
      Top = 7140
      Width = 3840
      Height = 540
      Caption = "Test SQL (description)"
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
   Begin VB.CommandButton cmdApply
      Left = 240
      Top = 7920
      Width = 2600
      Height = 480
      Caption = "Cap nhat dong"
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
   Begin VB.CommandButton cmdSave
      Left = 3000
      Top = 7920
      Width = 2600
      Height = 480
      Caption = "Luu phieu thu"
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
   Begin VB.CommandButton cmdLoad
      Left = 5760
      Top = 7920
      Width = 2600
      Height = 480
      Caption = "Mo phieu thu"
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
   Begin VB.CommandButton cmdDelete
      Left = 8520
      Top = 7920
      Width = 2600
      Height = 480
      Caption = "Xoa phieu thu"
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
      Left = 11280
      Top = 7920
      Width = 3060
      Height = 480
      Caption = "Dong"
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
Attribute VB_Name = "frmReceiptTrial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mItems As Collection
Private mPO As String, mHotel As String, mVendor As String, mStatus As String
Private mChanging As Boolean, mSelected As Long
Private mAmountEdited As Boolean
Private mSavedPath As String

Public Sub OpenTrial(ByRef d As TPurchaseDraft, ByVal candidates As Collection, ByVal hotel As String, ByVal vendor As String, ByVal description As String, ByVal seri As String, ByVal invoice As String, ByVal status As String)
    Dim lines As Variant, f As Variant, a As Variant, k As Long, item As Object
    On Error GoTo Failed
    Set mItems = New Collection
    mPO = CStr(AutoPOId(d.OrderNo)): mHotel = hotel: mVendor = vendor: mStatus = status
    If Not ValidHotelCode(mHotel) Then Err.Raise vbObjectError + 1021, , "Invalid hotel."
    lblContext.Caption = "Receipt editor | PO " & mPO & " | " & mHotel & " | " & vendor & " - " & d.VendorUnicode & vbCrLf & "Original audit: " & AutoStatusText(status) & " | Edits local except explicit description SQL test."
    txtVDate.Text = d.OrderDate: txtIDate.Text = d.OrderDate
    txtDesc.Text = description: txtSeri.Text = seri: txtInvoice.Text = invoice
    lines = Split(d.RowsUnicode, vbCrLf)
    For k = 0 To UBound(lines)
        f = Split(lines(k), " | ")
        If UBound(f) <> 6 Then Err.Raise vbObjectError + 1021, , "Invalid PDF line."
        Set item = CreateObject("Scripting.Dictionary")
        item.Add "name", CStr(f(1)): item.Add "unit", CStr(f(2)): item.Add "qty", CStr(f(3))
        item.Add "price", CStr(f(4)): item.Add "warehouse", CStr(f(6)): item.Add "code", ""
        If Not candidates Is Nothing Then
            If k + 1 <= candidates.Count Then
                a = candidates.Item(k + 1)
                item("code") = CStr(a(7))
                If CStr(a(9)) <> "" And CStr(a(9)) <> "[NULL]" Then item("warehouse") = CStr(a(9))
            End If
        End If
        mItems.Add item
    Next k
    mSavedPath = TrialPath()
    cmdSQLProbe.Enabled = SessionTestWrite()
    RenderItems 1
    Me.Show vbModal
    Exit Sub
Failed:
    MsgBox "Cannot open local test: " & Err.Description, vbExclamation
End Sub

Private Function TrialPath() As String
    Dim fs As Object, folder As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = Environ$("LOCALAPPDATA")
    If Len(folder) = 0 Then Err.Raise vbObjectError + 1021, , "LOCALAPPDATA unavailable."
    folder = fs.BuildPath(folder, "SmileAutoTrial")
    If Not fs.FolderExists(folder) Then fs.CreateFolder folder
    TrialPath = fs.BuildPath(folder, mHotel & "_PO" & mPO & ".trial")
End Function

Private Function DecimalInput(ByVal value As String, ByVal positive As Boolean) As Variant
    Dim n As Variant
    If Not ParsePlanDecimal(Replace(Trim$(value), ",", "."), n) Then Err.Raise vbObjectError + 1021, , "Use ungrouped number with at most 5 decimal places."
    If positive And n <= 0 Then Err.Raise vbObjectError + 1021, , "Quantity must be greater than zero."
    DecimalInput = n
End Function

Private Function NumberText(ByVal n As Variant) As String
    NumberText = Replace(CStr(n), ",", ".")
End Function

Private Function CleanField(ByVal value As String, ByVal maxLen As Long, ByVal isRequired As Boolean) As String
    value = Trim$(value)
    If Len(value) > maxLen Or InStr(value, vbTab) > 0 Or InStr(value, vbCr) > 0 Or InStr(value, vbLf) > 0 Then Err.Raise vbObjectError + 1021, , "Invalid text field."
    If isRequired And Len(value) = 0 Then Err.Raise vbObjectError + 1021, , "Required field is empty."
    CleanField = value
End Function

Private Function ItemAmount(ByVal item As Object) As Variant
    ItemAmount = CDec(DecimalInput(CStr(item("qty")), True)) * CDec(DecimalInput(CStr(item("price")), False))
End Function

Private Sub RenderItems(ByVal selected As Long)
    Dim item As Object, total As Variant
    mChanging = True
    lstRows.Clear: total = CDec(0)
    For Each item In mItems
        lstRows.AddItem item("name") & " | " & item("unit") & " | " & item("warehouse") & " | " & item("qty") & " | " & item("price") & " | " & NumberText(ItemAmount(item)) & " | " & item("code")
        total = total + ItemAmount(item)
    Next item
    lblTotal.Caption = "Tong tien thu (chua thue): " & Format$(total, "#,##0.#####") & " VND"
    If selected >= 1 And selected <= mItems.Count Then lstRows.ListIndex = selected - 1
    mChanging = False
    ShowItem selected
End Sub

Private Sub ShowItem(ByVal selected As Long)
    Dim item As Object
    If selected < 1 Or selected > mItems.Count Then Exit Sub
    mChanging = True: mSelected = selected
    Set item = mItems.Item(selected)
    txtWarehouse.Text = item("warehouse"): txtUnit.Text = item("unit")
    txtQty.Text = item("qty"): txtPrice.Text = item("price")
    txtAmount.Text = NumberText(ItemAmount(item))
    mAmountEdited = False
    mChanging = False
End Sub

Private Function ApplyItem() As Boolean
    Dim item As Object, qty As Variant, price As Variant, warehouse As String, unit As String
    Dim targetAmount As Variant, derivedPrice As Variant, validatedPrice As Variant
    On Error GoTo Failed
    If mSelected < 1 Then Exit Function
    Set item = mItems.Item(mSelected)
    qty = DecimalInput(txtQty.Text, True): price = DecimalInput(txtPrice.Text, False)
    If mAmountEdited Then
        targetAmount = DecimalInput(txtAmount.Text, False)
        derivedPrice = CDec(targetAmount / qty)
        If Not ParsePlanDecimal(NumberText(derivedPrice), validatedPrice) Then Err.Raise vbObjectError + 1021, , "Amount needs a unit price with more than 5 decimals. Adjust quantity, amount or unit price."
        If CDec(qty) * CDec(validatedPrice) <> targetAmount Then Err.Raise vbObjectError + 1021, , "Amount cannot be represented exactly at the supported unit price precision."
        price = validatedPrice
    End If
    warehouse = CleanField(txtWarehouse.Text, 100, True): unit = CleanField(txtUnit.Text, 40, True)
    item("qty") = NumberText(qty): item("price") = NumberText(price)
    item("warehouse") = warehouse: item("unit") = unit
    ApplyItem = True
    Exit Function
Failed:
    MsgBox Err.Description, vbExclamation
End Function

Private Sub lstRows_Click()
    Dim target As Long
    If mChanging Then Exit Sub
    target = lstRows.ListIndex + 1
    If target < 1 Or target = mSelected Then Exit Sub
    If Not ApplyItem() Then
        mChanging = True: lstRows.ListIndex = mSelected - 1: mChanging = False
        Exit Sub
    End If
    RenderItems target
End Sub

Private Sub UpdateAmount()
    Dim qty As Variant, price As Variant
    If mChanging Then Exit Sub
    On Error GoTo Invalid
    qty = DecimalInput(txtQty.Text, True): price = DecimalInput(txtPrice.Text, False)
    mChanging = True
    txtAmount.Text = NumberText(qty * price)
    mAmountEdited = False
    mChanging = False
    Exit Sub
Invalid:
    mChanging = True
    txtAmount.Text = "-"
    mAmountEdited = False
    mChanging = False
End Sub
Private Sub txtAmount_Change()
    If Not mChanging Then mAmountEdited = True
End Sub
Private Sub txtQty_Change()
    UpdateAmount
End Sub
Private Sub txtPrice_Change()
    UpdateAmount
End Sub
Private Sub cmdApply_Click()
    If ApplyItem() Then RenderItems mSelected
End Sub

Private Function TrialHeader() As String
    Dim d As Date, g As String
    d = ReceivingDate(txtVDate.Text): d = ReceivingDate(txtIDate.Text)
    g = AutoDescriptionGlyph(txtDesc.Text)
    TrialHeader = "SMILE_AUTO_LOCAL_TEST_V1" & vbTab & mHotel & vbTab & mPO & vbTab & mVendor & vbCrLf & _
        CleanField(txtVDate.Text, 10, True) & vbTab & CleanField(txtIDate.Text, 10, True) & vbTab & CleanField(txtDesc.Text, 250, True) & vbTab & CleanField(txtSeri.Text, 20, False) & vbTab & CleanField(txtInvoice.Text, 30, False)
End Function
Private Sub cmdSave_Click()
    Dim fs As Object, stream As Object, item As Object, payload As String
    On Error GoTo Failed
    If Not ApplyItem() Then Exit Sub
    RenderItems mSelected
    payload = TrialHeader() & vbCrLf & CStr(mItems.Count)
    For Each item In mItems
        payload = payload & vbCrLf & CleanField(CStr(item("name")), 1000, True) & vbTab & CleanField(CStr(item("code")), 30, False) & vbTab & item("unit") & vbTab & item("warehouse") & vbTab & item("qty") & vbTab & item("price")
    Next item
    Set fs = CreateObject("Scripting.FileSystemObject")
    If fs.FileExists(mSavedPath) Then
        If MsgBox("Replace the existing LOCAL test file?", vbYesNo Or vbQuestion) <> vbYes Then Exit Sub
    End If
    Set stream = fs.CreateTextFile(mSavedPath, True, True)
    stream.Write payload: stream.Close
    lblNotice.Caption = "Saved LOCAL test only: " & mSavedPath
    Exit Sub
Failed:
    MsgBox "Local test not saved: " & Err.Description, vbExclamation
End Sub
Private Sub cmdLoad_Click()
    Dim fs As Object, stream As Object, header As Variant, fields As Variant, n As Long, k As Long, item As Object
    Dim loaded As Collection, h As String, d As Date, g As String, rec As Variant
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(mSavedPath) Then MsgBox "No local test file for this PO.", vbInformation: Exit Sub
    If fs.GetFile(mSavedPath).Size > 2097152 Then Err.Raise vbObjectError + 1021, , "Local file too large."
    Set stream = fs.OpenTextFile(mSavedPath, 1, False, -1)
    header = Split(stream.ReadLine, vbTab)
    If UBound(header) <> 3 Then GoTo Invalid
    If header(0) <> "SMILE_AUTO_LOCAL_TEST_V1" Or header(1) <> mHotel Or header(2) <> mPO Or header(3) <> mVendor Then GoTo Invalid
    fields = Split(stream.ReadLine, vbTab)
    If UBound(fields) <> 4 Then GoTo Invalid
    d = ReceivingDate(CStr(fields(0))): d = ReceivingDate(CStr(fields(1))): g = AutoDescriptionGlyph(CStr(fields(2)))
    h = CleanField(CStr(fields(3)), 20, False): h = CleanField(CStr(fields(4)), 30, False)
    n = CLng(stream.ReadLine)
    If n <> mItems.Count Or n < 1 Then GoTo Invalid
    Set loaded = New Collection
    For k = 1 To n
        rec = Split(stream.ReadLine, vbTab)
        If UBound(rec) <> 5 Then GoTo Invalid
        Set item = CreateObject("Scripting.Dictionary")
        item.Add "name", CleanField(CStr(rec(0)), 1000, True): item.Add "code", CleanField(CStr(rec(1)), 30, False)
        item.Add "unit", CleanField(CStr(rec(2)), 40, True): item.Add "warehouse", CleanField(CStr(rec(3)), 100, True)
        item.Add "qty", NumberText(DecimalInput(CStr(rec(4)), True)): item.Add "price", NumberText(DecimalInput(CStr(rec(5)), False))
        loaded.Add item
    Next k
    If Not stream.AtEndOfStream Then GoTo Invalid
    stream.Close
    txtVDate.Text = fields(0): txtIDate.Text = fields(1): txtDesc.Text = fields(2): txtSeri.Text = fields(3): txtInvoice.Text = fields(4)
    Set mItems = loaded
    RenderItems 1: lblNotice.Caption = "Loaded local test. No SQL changed."
    Exit Sub
Invalid:
    Err.Raise vbObjectError + 1021, , "Local test format or identity mismatch."
Failed:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    MsgBox "Cannot open local test file.", vbExclamation
End Sub
Private Sub cmdDelete_Click()
    Dim fs As Object
    On Error GoTo Failed
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Not fs.FileExists(mSavedPath) Then MsgBox "No local test file.", vbInformation: Exit Sub
    If MsgBox("Delete this LOCAL test file only?", vbYesNo Or vbQuestion) <> vbYes Then Exit Sub
    fs.DeleteFile mSavedPath, False
    lblNotice.Caption = "Local test deleted. No SQL changed."
    Exit Sub
Failed:
    MsgBox "Local file could not be deleted.", vbExclamation
End Sub
Private Sub cmdSQLProbe_Click()
    Dim report As String
    On Error GoTo Failed
    If Not SessionTestWrite() Then Err.Raise vbObjectError + 1101, , "Connect to an isolated SMILE_BO_TEST copy with explicit test write permission first."
    If Not ApplyItem() Then Exit Sub
    RenderItems mSelected
    If MsgBox("Change ONLY the description of the unique existing temporary voucher for this PO in SMILE_BO_TEST? Other edits will NOT be saved. No new voucher, qty changes or posting.", vbYesNo Or vbQuestion Or vbDefaultButton2) <> vbYes Then Exit Sub
    report = TestWriteExistingDescription(CLng(mPO), mHotel, txtDesc.Text)
    lblNotice.Caption = "SQL test completed: description only. See result."
    MsgBox report, vbInformation, "SQL TEST - read back"
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "SQL TEST"
End Sub
Private Sub cmdClose_Click()
    Me.Hide
End Sub
