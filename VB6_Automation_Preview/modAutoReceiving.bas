Attribute VB_Name = "modAutoReceiving"
Option Explicit
' All values in this module are LOCAL proposals, never a saved receipt.
Public Function AutoPOId(ByVal value As String) As Long
    If Len(value) < 1 Or Len(value) > 10 Or value Like "*[!0-9]*" Then Err.Raise vbObjectError + 1010, , "Invalid PO number."
    AutoPOId = CLng(value)
    If AutoPOId <= 0 Then Err.Raise vbObjectError + 1010, , "Invalid PO number."
End Function

Public Function AutoDraftStatus(ByVal rows As Collection, ByVal audit As String) As String
    Dim a As Variant, ordered As Variant
    AutoDraftStatus = "REVIEW"
    If InStr(1, audit, "STOP AUTO-RECEIVE:", vbBinaryCompare) > 0 Then
        AutoDraftStatus = "EXISTING_HISTORY": Exit Function
    End If
    If InStr(1, audit, "LIMIT:", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, audit, "DATE: MISMATCH", vbBinaryCompare) > 0 Then Exit Function
    If InStr(1, audit, "VENDOR NAME: MISMATCH", vbBinaryCompare) > 0 Then Exit Function
    If rows Is Nothing Then Exit Function
    If rows.Count = 0 Then Exit Function
    For Each a In rows
        If a(PLAN_STATUS) = "HISTORY_REVIEW" Then
            AutoDraftStatus = "EXISTING_HISTORY": Exit Function
        End If
    Next a
    For Each a In rows
        If a(PLAN_STATUS) <> "QTY_CANDIDATE" Then Exit Function
        If IsNull(a(PLAN_REMAINING)) Then Exit Function
        If Not ParsePlanDecimal(CStr(a(3)), ordered) Then Exit Function
        If CDec(a(PLAN_REMAINING)) <> ordered Then Exit Function
    Next a
    AutoDraftStatus = "LOCAL_PLAN"
End Function

Public Function PrepareAutoDraft(ByRef d As TPurchaseDraft, ByRef vendorCode As String, ByRef audit As String, ByRef status As String) As Collection
    Dim cn As Object, rs As Object, rows As Collection, id As Long
    Dim reason As String, stepName As String, code As String
    On Error GoTo Failed
    vendorCode = "": audit = "": status = "REVIEW"
    stepName = "session / hotel"
    id = AutoPOId(d.OrderNo)
    Set cn = CurrentSQLConnection()
    RequirePOHotel cn, id, SessionHotel()
    stepName = "PO header"
    Set rs = ReadPOHeader(cn, id)
    If rs.EOF Then Err.Raise vbObjectError + 1010, , "PO header missing."
    If RcvField(rs, "HotelID") <> SessionHotel() Then Err.Raise vbObjectError + 1010, , "Hotel mismatch."
    If RcvField(rs, "PODate") = d.OrderDate And NameCandidate(d.VendorGlyph, RcvField(rs, "VendorName")) Then
        code = RcvField(rs, "VendorCode")
        If code Like "*[!0-9]*" Or Len(code) = 0 Or Len(code) > 9 Then code = ""
    End If
    rs.MoveNext
    If Not rs.EOF Then Err.Raise vbObjectError + 1010, , "Ambiguous PO header."
    rs.Close: Set rs = Nothing
    stepName = "SQL audit"
    audit = POLiveReport(cn, id, d.OrderDate, SessionHotel(), d.VendorGlyph)
    stepName = "line comparison"
    Set rows = BuildDraftReview(cn, id, d.OrderDate, d.VendorGlyph, d.RowsGlyph, SessionHotel())
    status = AutoDraftStatus(rows, audit)
    vendorCode = code
    If Len(code) = 0 And status = "LOCAL_PLAN" Then status = "REVIEW"
    Set PrepareAutoDraft = rows
    Exit Function
Failed:
    Select Case Err.Number
        Case vbObjectError + 974, vbObjectError + 975, vbObjectError + 966, vbObjectError + 990, vbObjectError + 1010
            reason = Err.Description
        Case Else
            reason = SafeAdoDiagnostic(cn, Err.Number)
    End Select
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    vendorCode = "": status = "SQL_REVIEW"
    audit = stepName & ": " & reason
End Function

Public Function AutoDescriptionGlyph(ByVal value As String) As String
    If Len(Trim$(value)) = 0 Or InStr(value, vbCr) > 0 Or InStr(value, vbLf) > 0 Or InStr(value, vbTab) > 0 Then Err.Raise vbObjectError + 1011, , "Enter a single-line description."
    AutoDescriptionGlyph = UnicodeToTCVN3(value)
    If Len(AutoDescriptionGlyph) > 250 Then Err.Raise vbObjectError + 1011, , "Description exceeds 250 legacy characters."
End Function

Public Function AutoQtyValid(ByVal value As String, ByVal row As Variant) As Boolean
    Dim qty As Variant
    If row(PLAN_STATUS) <> "QTY_CANDIDATE" Then Exit Function
    If IsNull(row(PLAN_REMAINING)) Then Exit Function
    If Not ParsePlanDecimal(value, qty) Then Exit Function
    AutoQtyValid = (qty > 0 And qty <= CDec(row(PLAN_REMAINING)))
End Function

Public Function AutoStatusText(ByVal status As String) As String
    Select Case status
        Case "PENDING": AutoStatusText = DecodeUnicodeHex("004300681EDD002000781EED0020006C00FD")
        Case "LOCAL_PLAN": AutoStatusText = DecodeUnicodeHex("004E006800E10070002001111EC10020007800751EA50074")
        Case "EXISTING_HISTORY": AutoStatusText = DecodeUnicodeHex("004300F30020006C1ECB00630068002000731EED0020006E00681EAD0070")
        Case "DUPLICATE_PDF": AutoStatusText = DecodeUnicodeHex("0054007200F9006E006700200050004F002000740072006F006E0067002001111EE300740020006E00681EAD0070")
        Case "SESSION_LOST": AutoStatusText = DecodeUnicodeHex("004D1EA500740020006B1EBF00740020006E1ED10069002000530051004C")
        Case "SQL_REVIEW": AutoStatusText = DecodeUnicodeHex("00431EA7006E0020006B00691EC3006D0020007400720061002000530051004C002F0050004F")
        Case "PDF_ERROR": AutoStatusText = DecodeUnicodeHex("004B006800F4006E0067002001111ECD00630020011101B01EE300630020005000440046")
        Case "REVIEW_ERROR": AutoStatusText = DecodeUnicodeHex("004C1ED7006900200063006800751EA9006E002000621ECB00200070006800691EBF0075")
        Case "HISTORY_REVIEW": AutoStatusText = DecodeUnicodeHex("004300F30020006C1ECB00630068002000731EED0020006E00681EAD0070")
        Case "QTY_CANDIDATE": AutoStatusText = DecodeUnicodeHex("004B00681EDB00700020007301A1002000621ED9")
        Case "HEADER_REVIEW": AutoStatusText = DecodeUnicodeHex("004B00691EC3006D0020007400720061002001111EA7007500200070006800691EBF0075002F004E00430043")
        Case "NO_MATCH": AutoStatusText = DecodeUnicodeHex("004B006800F4006E00670020006B00681EDB00700020006800E0006E0067")
        Case "AMBIGUOUS": AutoStatusText = DecodeUnicodeHex("004E006800691EC100750020006400F2006E00670020006300F9006E00670020006B00681EDB0070")
        Case "REUSED_SQL_LINE": AutoStatusText = DecodeUnicodeHex("0054007200F9006E00670020006C006900EA006E0020006B1EBF00740020006400F2006E00670020006800E0006E0067")
        Case "LINE_COUNT_REVIEW": AutoStatusText = DecodeUnicodeHex("004C1EC700630068002000731ED10020006400F2006E0067")
        Case "SCOPE_UNKNOWN": AutoStatusText = DecodeUnicodeHex("0043006801B000610020007200F50020006B006800E100630068002000731EA1006E")
        Case "REVIEW": AutoStatusText = DecodeUnicodeHex("00431EA7006E0020006B00691EC3006D0020007400720061")
        Case Else: AutoStatusText = status
    End Select
End Function
