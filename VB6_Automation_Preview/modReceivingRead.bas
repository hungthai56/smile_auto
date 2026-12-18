Attribute VB_Name = "modReceivingRead"
Option Explicit
' Read-only receiving browser. Fixed SELECT templates, no stored procedures.
Public Const ReceivingLimit As Long = 500

Public Function ReceivingDate(ByVal value As String) As Date
    Dim d As Date, y As Long, m As Long, dayNo As Long
    value = Trim$(value)
    If Not value Like "##/##/####" Then GoTo Invalid
    dayNo = CLng(Left$(value, 2)): m = CLng(Mid$(value, 4, 2)): y = CLng(Right$(value, 4))
    If y < 1900 Or y > 9998 Or m < 1 Or m > 12 Or dayNo < 1 Or dayNo > 31 Then GoTo Invalid
    d = DateSerial(y, m, dayNo)
    If Year(d) <> y Or Month(d) <> m Or Day(d) <> dayNo Then GoTo Invalid
    ReceivingDate = d
    Exit Function
Invalid:
    Err.Raise vbObjectError + 981, , "Invalid date. Use dd/mm/yyyy."
End Function

Private Function HotelLiteral(ByVal hotel As String) As String
    If Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 981, , "Invalid HotelID."
    HotelLiteral = "'" & UCase$(hotel) & "'"
End Function

Private Function SequenceLiteral(ByVal seq As String) As String
    Dim i As Long, n As Long
    If Len(seq) < 1 Or Len(seq) > 19 Then GoTo Invalid
    For i = 1 To Len(seq)
        n = AscW(Mid$(seq, i, 1))
        If n < 48 Or n > 57 Then GoTo Invalid
    Next i
    If Left$(seq, 1) = "0" Then GoTo Invalid
    If Len(seq) = 19 And StrComp(seq, "9223372036854775807", vbBinaryCompare) > 0 Then GoTo Invalid
    SequenceLiteral = seq
    Exit Function
Invalid:
    Err.Raise vbObjectError + 981, , "Invalid voucher sequence."
End Function

Private Function HeaderTable(ByVal source As String) As String
    Select Case source
        Case "TEMP": HeaderTable = "dbo.tmpReceivingHeader"
        Case "OFFICIAL": HeaderTable = "dbo.ReceivingHeader"
        Case Else: Err.Raise vbObjectError + 981, , "Unknown voucher source."
    End Select
End Function
Private Function DetailTable(ByVal source As String) As String
    Select Case source
        Case "TEMP": DetailTable = "dbo.tmpReceivingDetail"
        Case "OFFICIAL": DetailTable = "dbo.ReceivingDetail"
        Case Else: Err.Raise vbObjectError + 981, , "Unknown voucher source."
    End Select
End Function

Public Function RcvField(ByVal rs As Object, ByVal fieldName As String) As String
    Dim v As Variant
    v = rs.Fields(fieldName).Value
    If IsNull(v) Then
        RcvField = "[NULL]"
    ElseIf VarType(v) = vbDate Then
        RcvField = Format$(v, "dd\/mm\/yyyy")
    Else
        RcvField = CStr(v)
    End If
End Function
Public Function RcvDisplay(ByVal rs As Object, ByVal fieldName As String) As String
    RcvDisplay = SQLLegacyDisplay(RcvField(rs, fieldName))
End Function
Private Function OneLine(ByVal s As String) As String
    OneLine = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
End Function
Private Sub RcvClose(ByVal rs As Object)
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
End Sub
Private Function HeaderColumns() As String
    HeaderColumns = "CONVERT(varchar(20),VSeq) AS SeqText,VNo,VDate,VPeriod,VendorCode,VendorName,VDesc,InvoiceSeri,InvoiceNumber,TotalAmountVN,ReceivedNonePO,Status,VStatus,PUser,HotelID"
End Function
Private Function HeaderBranch(ByVal source As String, ByVal criteria As String) As String
    HeaderBranch = "SELECT '" & source & "' AS RcvSource," & HeaderColumns() & " FROM " & HeaderTable(source) & criteria
End Function

' Client-side Unicode vendor filter over the bounded SQL date/source window.
' Returns collections of variants: source, seq, display row, vendor, description.
Public Function ReadReceivingList(ByVal cn As Object, ByVal hotel As String, ByVal fromDay As Date, ByVal toDay As Date, ByVal source As String, ByVal vendorFilter As String, ByRef limited As Boolean, ByRef scanned As Long) As Collection
    Dim rs As Object, result As New Collection, criteria As String, q As String
    Dim vendor As String, rowText As String, src As String, seq As String, diagnostic As String, n As Long
    On Error GoTo Failed
    limited = False: scanned = 0
    If fromDay > toDay Or DateDiff("d", fromDay, toDay) > 365 Then Err.Raise vbObjectError + 981, , "Date range must be 1 to 366 days."
    If source <> "ALL" And source <> "TEMP" And source <> "OFFICIAL" And source <> "TRIAL" Then Err.Raise vbObjectError + 981, , "Invalid source."
    criteria = " WHERE HotelID=" & HotelLiteral(hotel) & " AND VDate>=CONVERT(datetime,'" & Format$(fromDay, "yyyymmdd") & "',112) AND VDate<CONVERT(datetime,'" & Format$(DateAdd("d", 1, toDay), "yyyymmdd") & "',112)"
    If source = "ALL" Then
        q = HeaderBranch("TEMP", criteria) & " UNION ALL " & HeaderBranch("OFFICIAL", criteria)
    ElseIf source = "TRIAL" Then
        q = HeaderBranch("TEMP", criteria & " AND VNo LIKE 'LT-%' AND PUser='TST' AND LEFT(VDesc,13)='[LOCAL TEST] '")
    Else
        q = HeaderBranch(source, criteria)
    End If
    q = "SELECT TOP 501 * FROM (" & q & ") AS r ORDER BY VDate DESC,RcvSource,SeqText DESC,VNo,VPeriod"
    Set rs = cn.Execute(q)
    Do Until rs.EOF
        If scanned >= ReceivingLimit Then
            limited = True: Exit Do
        End If
        scanned = scanned + 1
        src = RcvField(rs, "RcvSource"): seq = RcvField(rs, "SeqText")
        vendor = RcvDisplay(rs, "VendorName")
        If Len(vendorFilter) = 0 Or InStr(1, vendor, vendorFilter, vbTextCompare) > 0 Or InStr(1, RcvField(rs, "VendorCode"), vendorFilter, vbTextCompare) > 0 Then
            rowText = RcvField(rs, "VDate") & " | " & src & " | " & RcvField(rs, "VNo") & " | " & vendor & " | " & RcvField(rs, "TotalAmountVN")
            result.Add Array(src, seq, OneLine(rowText), vendor, RcvDisplay(rs, "VDesc"), RcvField(rs, "VPeriod"), RcvField(rs, "VNo"), (src = "TEMP" And ValidLocalTrialNumber(RcvField(rs, "VNo")) And RcvField(rs, "PUser") = "TST" And Left$(RcvField(rs, "VDesc"), 13) = "[LOCAL TEST] "))
        End If
        rs.MoveNext
    Loop
    RcvClose rs
    Set ReadReceivingList = result
    Exit Function
Failed:
    n = Err.Number
    If n = vbObjectError + 981 Then diagnostic = Err.Description Else diagnostic = SafeAdoDiagnostic(cn, n)
    RcvClose rs
    Err.Raise vbObjectError + 982, , "Receiving list: " & diagnostic
End Function

' VSeq=CheckNo is supported by existing receiving history and routine evidence.
' Reject duplicate headers globally within the selected source. Never read other-hotel detail values.
Public Function ReadReceivingDetail(ByVal cn As Object, ByVal hotel As String, ByVal source As String, ByVal seq As String) As String
    Dim rs As Object, q As String, h As String, t As String, k As String, scope As String
    Dim report As String, n As Long, diagnostic As String, count As Long
    On Error GoTo Failed
    h = HeaderTable(source): t = DetailTable(source): k = SequenceLiteral(seq): scope = HotelLiteral(hotel)
    q = "SELECT TOP 2 " & HeaderColumns() & " FROM " & h & " WHERE VSeq=" & k & " AND HotelID=" & scope & _
        " AND (SELECT COUNT(*) FROM " & h & " WHERE VSeq=" & k & ")=1"
    Set rs = cn.Execute(q)
    If rs.EOF Then Err.Raise vbObjectError + 981, , "Voucher missing, wrong hotel or ambiguous VSeq. Reload the list."
    If StrComp(Trim$(RcvField(rs, "HotelID")), hotel, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 981, , "Header HotelID mismatch or missing."
    report = source & " | Hotel: " & hotel & " | VSeq: " & k & vbCrLf & _
        "Voucher: " & RcvField(rs, "VNo") & " | Date: " & RcvField(rs, "VDate") & " | Period: " & RcvField(rs, "VPeriod") & vbCrLf & _
        "Vendor: " & RcvField(rs, "VendorCode") & " - " & RcvDisplay(rs, "VendorName") & vbCrLf & _
        "Description: " & RcvDisplay(rs, "VDesc") & vbCrLf & _
        "Invoice: " & RcvField(rs, "InvoiceSeri") & " / " & RcvField(rs, "InvoiceNumber") & vbCrLf & _
        "TotalAmountVN: " & RcvField(rs, "TotalAmountVN") & vbCrLf & _
        "Status (raw): " & RcvField(rs, "Status") & " | VStatus: " & RcvField(rs, "VStatus") & " | ReceivedNonePO: " & RcvField(rs, "ReceivedNonePO") & vbCrLf & vbCrLf
    rs.MoveNext
    If Not rs.EOF Then Err.Raise vbObjectError + 981, , "Ambiguous VSeq (multiple headers). Detail blocked."
    RcvClose rs: Set rs = Nothing
    q = "SELECT COUNT(*) AS uncertain FROM " & t & " WHERE CheckNo=" & k & " AND (HotelID IS NULL OR HotelID<>" & scope & ")"
    Set rs = cn.Execute(q)
    If rs.EOF Then Err.Raise vbObjectError + 981, , "Cannot verify detail scope."
    If RcvField(rs, "uncertain") <> "0" Then Err.Raise vbObjectError + 981, , "Detail HotelID missing or conflicting. Detail blocked."
    RcvClose rs: Set rs = Nothing
    ' Repeat unique header/scope check in actual detail SELECT to limit race exposure.
    q = "SELECT TOP 501 IVCode,TrnQty,UPrice,SubAmountVN,TotalAmountVN,Location,IPONo,podtlID FROM " & t & " WHERE CheckNo=" & k & " AND HotelID=" & scope & _
        " AND (SELECT COUNT(*) FROM " & h & " WHERE VSeq=" & k & ")=1 AND EXISTS (SELECT 1 FROM " & h & " WHERE VSeq=" & k & " AND HotelID=" & scope & ")" & _
        " AND NOT EXISTS (SELECT 1 FROM " & t & " WHERE CheckNo=" & k & " AND (HotelID IS NULL OR HotelID<>" & scope & ")) ORDER BY ITrnSeq"
    Set rs = cn.Execute(q)
    report = report & "Item code | Qty | Unit price | Subtotal VN | Total VN | Location | PO | PO line" & vbCrLf
    Do Until rs.EOF
        If count >= ReceivingLimit Or Len(report) > 26000 Then
            report = report & "[Detail display limit reached; truncated.]" & vbCrLf: Exit Do
        End If
        report = report & RcvField(rs, "IVCode") & " | " & RcvField(rs, "TrnQty") & " | " & RcvField(rs, "UPrice") & " | " & RcvField(rs, "SubAmountVN") & " | " & RcvField(rs, "TotalAmountVN") & " | " & RcvField(rs, "Location") & " | " & RcvField(rs, "IPONo") & " | " & RcvField(rs, "podtlID") & vbCrLf
        count = count + 1
        rs.MoveNext
    Loop
    RcvClose rs
    If count = 0 Then report = report & "No matching detail rows. Reload and verify in original Smile BO." & vbCrLf
    ReadReceivingDetail = report & vbCrLf & "Read only. Source is not proof of posting; queries are not an atomic snapshot."
    Exit Function
Failed:
    n = Err.Number
    If n = vbObjectError + 981 Then diagnostic = Err.Description Else diagnostic = SafeAdoDiagnostic(cn, n)
    RcvClose rs
    Err.Raise vbObjectError + 982, , "Receiving detail: " & diagnostic
End Function
