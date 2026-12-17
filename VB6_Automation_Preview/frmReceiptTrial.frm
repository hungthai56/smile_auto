VERSION 5.00
Begin VB.Form frmReceiptTrial
   Caption = "Smile Auto v0.9.21 - Receipt editor"
   ClientWidth = 14600
   ClientHeight = 8640
   StartUpPosition = 2
   Begin VB.Label lblContext
      Left = 240
      Top = 180
      Width = 14100
      Height = 660
      Caption = "Receipt review - no SQL save"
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
   Begin VB.ComboBox txtWarehouse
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
   Begin VB.ComboBox txtUnit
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
      Caption = "Tong tien: 0 VND"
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
      Caption = "Review only. No voucher has been saved."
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
      Caption = "Kiem tra phieu"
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
   Begin VB.CommandButton cmdNative
      Left = 3700
      Top = 7920
      Width = 5000
      Height = 480
      Caption = "Nhap qua Smile BO"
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
Private mOrderDate As String, mVendorGlyph As String
Private mLocations As Collection
Private mUnits As Collection

Public Sub OpenTrial(ByRef d As TPurchaseDraft, ByVal candidates As Collection, ByVal hotel As String, ByVal vendor As String, ByVal description As String, ByVal seri As String, ByVal invoice As String, ByVal status As String)
    Dim lines As Variant, f As Variant, a As Variant, k As Long, item As Object
    On Error GoTo Failed
    Set mItems = New Collection
    mPO = CStr(AutoPOId(d.OrderNo)): mHotel = hotel: mVendor = vendor: mStatus = status
    If Not ValidHotelCode(mHotel) Then Err.Raise vbObjectError + 1021, , "Invalid hotel."
    lblContext.Caption = "Receipt editor | PO " & mPO & " | " & mHotel & " | " & vendor & " - " & d.VendorUnicode & vbCrLf & "Original audit: " & AutoStatusText(status) & " | " & DecodeUnicodeHex("0043006801B00061002000741EA1006F00200070006800691EBF00750020006D1EDB0069")
    mOrderDate = d.OrderDate: mVendorGlyph = d.VendorGlyph
    txtVDate.Text = d.OrderDate: txtIDate.Text = d.OrderDate
    txtDesc.Text = description: txtSeri.Text = seri: txtInvoice.Text = invoice
    lines = Split(d.RowsUnicode, vbCrLf)
    For k = 0 To UBound(lines)
        f = Split(lines(k), " | ")
        If UBound(f) <> 6 Then Err.Raise vbObjectError + 1021, , "Invalid PDF line."
        Set item = CreateObject("Scripting.Dictionary")
        item.Add "name", CStr(f(1)): item.Add "unit", CStr(f(2)): item.Add "qty", CStr(f(3))
        item.Add "price", CStr(f(4)): item.Add "warehouse", CStr(f(6)): item.Add "code", ""
        item.Add "originalUnit", CStr(f(2)): item.Add "originalWarehouse", CStr(f(6))
        If Not candidates Is Nothing Then
            If k + 1 <= candidates.Count Then
                a = candidates.Item(k + 1)
                item("code") = CStr(a(7))
                If CStr(a(9)) <> "" And CStr(a(9)) <> "[NULL]" Then item("warehouse") = CStr(a(9))
            End If
        End If
        mItems.Add item
    Next k
    LoadLocationChoices
    RenderItems 1
    cmdNative.Enabled = True
    Me.Show vbModal
    Exit Sub
Failed:
    MsgBox "Cannot open receipt editor: " & Err.Description, vbExclamation
End Sub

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
    lblTotal.Caption = "Tong tien (chua thue): " & Format$(total, "#,##0.#####") & " VND"
    If selected >= 1 And selected <= mItems.Count Then lstRows.ListIndex = selected - 1
    mChanging = False
    ShowItem selected
End Sub

Private Sub LoadLocationChoices()
    Dim cn As Object, row As Variant
    On Error GoTo Failed
    Set mLocations = New Collection
    Set cn = CurrentSQLConnection()
    If StrComp(mHotel, SessionHotel(), vbTextCompare) <> 0 Then Exit Sub
    Set mLocations = ReceiptCatalog(cn, mHotel, "LOCATION")
    Exit Sub
Failed:
    Set mLocations = New Collection
End Sub

Private Sub LoadItemChoices(ByVal item As Object)
    Dim cn As Object, row As Variant
    On Error GoTo Failed
    txtWarehouse.Clear: txtUnit.Clear
    Set mUnits = New Collection
    If Not mLocations Is Nothing Then
        For Each row In mLocations
            txtWarehouse.AddItem CStr(row(0)) & " | " & CStr(row(1))
        Next row
    End If
    Set cn = CurrentSQLConnection()
    If StrComp(mHotel, SessionHotel(), vbTextCompare) <> 0 Then Exit Sub
    Set mUnits = ReceiptCatalog(cn, mHotel, "UNIT", CStr(item("code")))
    For Each row In mUnits
        txtUnit.AddItem CStr(row(0)) & " | " & CStr(row(1))
    Next row
    Exit Sub
Failed:
    Set mUnits = New Collection
End Sub

Private Sub ShowItem(ByVal selected As Long)
    Dim item As Object
    If selected < 1 Or selected > mItems.Count Then Exit Sub
    mChanging = True: mSelected = selected
    Set item = mItems.Item(selected)
    LoadItemChoices item
    txtWarehouse.Text = CatalogDisplay(mLocations, CStr(item("warehouse")))
    txtUnit.Text = CatalogDisplay(mUnits, CStr(item("unit")))
    If mStatus = "EXISTING_HISTORY" Then
        lblNotice.Caption = DecodeUnicodeHex("0050004F0020011100E30020006300F30020006C1ECB00630068002000731EED0020006E00681EAD0070002E0020004300F30020007400681EC3002000621EA5006D0020004E00681EAD0070002000710075006100200053006D0069006C006500200042004F002001111EC30020007400681EED002000741EA1006F00200070006800691EBF00750020006D1EDB0069002E")
    ElseIf txtWarehouse.ListCount = 0 Or txtUnit.ListCount = 0 Then
        lblNotice.Caption = DecodeUnicodeHex("0043006801B000610020007800E100630020006D0069006E0068002000640061006E00680020006D1EE500630020006B0068006F00200068006F1EB700630020011101A1006E002000761ECB0020007400ED006E0068002E0020004B00691EC3006D0020007400720061002000740072006F006E006700200053006D0069006C006500200042004F002E")
    Else
        lblNotice.Caption = DecodeUnicodeHex("0043006801B000610020006C01B0007500200070006800691EBF0075002E002000421EA5006D0020004E00681EAD0070002000710075006100200053006D0069006C006500200042004F002001111EC30020007400681EF100630020006800691EC7006E002E")
    End If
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
    warehouse = CleanField(txtWarehouse.Text, 160, True): unit = CleanField(txtUnit.Text, 100, True)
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
    Dim d As Date, g As String
    On Error GoTo Failed
    If Not ApplyItem() Then Exit Sub
    d = ReceivingDate(txtVDate.Text): d = ReceivingDate(txtIDate.Text)
    g = AutoDescriptionGlyph(txtDesc.Text)
    g = CleanField(txtSeri.Text, 20, False): g = CleanField(txtInvoice.Text, 30, False)
    RenderItems mSelected
    If mStatus = "EXISTING_HISTORY" Then
        lblNotice.Caption = DecodeUnicodeHex("0050004F0020011100E30020006300F30020006C1ECB00630068002000731EED0020006E00681EAD0070002E0020004300F30020007400681EC3002000621EA5006D0020004E00681EAD0070002000710075006100200053006D0069006C006500200042004F002001111EC30020007400681EED002000741EA1006F00200070006800691EBF00750020006D1EDB0069002E")
    ElseIf cmdNative.Enabled Then
        lblNotice.Caption = DecodeUnicodeHex("011000E30020006B00691EC3006D0020007400720061002000641EEF0020006C00691EC70075002E00200043006801B000610020006C01B0007500200070006800691EBF0075002E002000421EA5006D0020004E00681EAD0070002000710075006100200053006D0069006C006500200042004F002E")
    Else
        lblNotice.Caption = DecodeUnicodeHex("004B00691EC3006D00200074007200610020006B1EBF00740020007100751EA3002000740072006F006E006700200053006D0069006C006500200042004F00200074007201B01EDB00630020006B006800690020007400681EED0020006C1EA10069002E")
    End If
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub cmdNative_Click()
    Dim item As Object, glyph As String, d As Date, result As String, rawWarehouse As String, rawUnit As String
    Dim allowExisting As Boolean
    On Error GoTo Failed
    If Not ApplyItem() Then Exit Sub
    d = ReceivingDate(txtVDate.Text): d = ReceivingDate(txtIDate.Text)
    glyph = AutoDescriptionGlyph(txtDesc.Text)
    For Each item In mItems
        rawWarehouse = CStr(item("warehouse")): rawUnit = CStr(item("unit"))
        If InStr(rawWarehouse, " | ") > 0 Then rawWarehouse = Mid$(rawWarehouse, InStr(rawWarehouse, " | ") + 3)
        If InStr(rawUnit, " | ") > 0 Then rawUnit = Mid$(rawUnit, InStr(rawUnit, " | ") + 3)
        If StrComp(rawWarehouse, CStr(item("originalWarehouse")), vbTextCompare) <> 0 Or StrComp(rawUnit, CStr(item("originalUnit")), vbTextCompare) <> 0 Then Err.Raise vbObjectError + 1140, , "Warehouse/unit edits are not transferred by this native bridge."
    Next item
    allowExisting = (mStatus = "EXISTING_HISTORY")
    If allowExisting Then
        If MsgBox(DecodeUnicodeHex("0050004F0020011100E30020006300F30020006C1ECB00630068002000731EED0020006E00681EAD0070002E002000421EA1006E0020006D00751ED1006E0020007400681EED002000741EA1006F00200070006800691EBF00750020006D1EDB00690020007400681EAD0074002001111EC30020006B00691EC3006D00200074007200610020007600E0002000741EF10020007800F30061002000740072006F006E006700200053006D0069006C006500200042004F003F0020004B006800F4006E00670020006700680069002000731ED5002E00200053006D0069006C0065002000761EAB006E0020006300F30020007400681EC3002000741EEB0020006300681ED1006900200050004F0020011100E30020006E00681EAD006E002001111EE7002E"), vbYesNo Or vbExclamation Or vbDefaultButton2) <> vbYes Then Exit Sub
    Else
        If MsgBox(DecodeUnicodeHex("00541EA1006F00200070006800691EBF00750020006E00681EAD0070002000710075006100200053006D0069006C006500200042004F002001110061006E0067002001110103006E00670020006E00681EAD0070003F0020004B00691EC3006D00200074007200610020011100FA006E00670020006B006800E100630068002000731EA1006E002E0020004B006800F4006E00670020006700680069002000731ED5002E"), vbYesNo Or vbQuestion Or vbDefaultButton2) <> vbYes Then Exit Sub
    End If
    cmdNative.Enabled = False
    result = NativeReceive(CLng(mPO), mHotel, mVendor, mOrderDate, mVendorGlyph, txtVDate.Text, txtIDate.Text, glyph, CleanField(txtSeri.Text, 20, False), CleanField(txtInvoice.Text, 30, False), mItems, allowExisting)
    lblNotice.Caption = result
    MsgBox result, vbInformation
    Exit Sub
Failed:
    lblNotice.Caption = Err.Description
    MsgBox Err.Description, vbExclamation
End Sub

Private Sub Form_Load()
    lblVDate.Caption = DecodeUnicodeHex("004E006700E000790020006300681EE9006E0067002000741EEB")
    lblIDate.Caption = DecodeUnicodeHex("004E006700E000790020006800F300610020011101A1006E")
    lblSeri.Caption = DecodeUnicodeHex("004B00FD0020006800691EC70075")
    lblInvoice.Caption = DecodeUnicodeHex("00531ED10020006800F300610020011101A1006E")
    lblDesc.Caption = DecodeUnicodeHex("004400691EC5006E0020006700691EA30069")
    lblWarehouse.Caption = DecodeUnicodeHex("004B0068006F0020006E00681EAD0070")
    lblUnit.Caption = DecodeUnicodeHex("011000560054")
    lblQty.Caption = DecodeUnicodeHex("00531ED10020006C01B001A11EE3006E0067")
    lblPrice.Caption = DecodeUnicodeHex("011001A1006E00200067006900E1")
    lblAmount.Caption = DecodeUnicodeHex("0054006800E0006E00680020007400691EC1006E")
    cmdApply.Caption = DecodeUnicodeHex("004B00691EC3006D002000740072006100200070006800691EBF0075")
    cmdClose.Caption = DecodeUnicodeHex("011000F3006E0067")
    cmdNative.Caption = DecodeUnicodeHex("004E00681EAD0070002000710075006100200053006D0069006C006500200042004F")
End Sub

Private Sub cmdClose_Click()
    Me.Hide
End Sub
