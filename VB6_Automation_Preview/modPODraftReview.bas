Attribute VB_Name = "modPODraftReview"
Option Explicit
' Local candidate worksheet only. No SQL mutation or posting permission.
' Array: PDF row, name, unit, qty, price, warehouse, candidate ID, code,
' SQL unit, SQL warehouse, remaining, status, SQL name.
Private Declare Function NormalizeString Lib "Normaliz.dll" (ByVal NormForm As Long, ByVal src As Long, ByVal srcLen As Long, ByVal dst As Long, ByVal dstLen As Long) As Long
Public Const PLAN_STATUS As Long = 11
Public Const PLAN_REMAINING As Long = 10
Private Function GlyphChar(ByVal c As String) As String
    Select Case AscW(c)
        Case 224: GlyphChar = ChrW(181)
        Case 225: GlyphChar = ChrW(184)
        Case 7843: GlyphChar = ChrW(182)
        Case 227: GlyphChar = ChrW(183)
        Case 7841: GlyphChar = ChrW(185)
        Case 259: GlyphChar = ChrW(168)
        Case 7857: GlyphChar = ChrW(187)
        Case 7855: GlyphChar = ChrW(190)
        Case 7859: GlyphChar = ChrW(188)
        Case 7861: GlyphChar = ChrW(189)
        Case 7863: GlyphChar = ChrW(198)
        Case 226: GlyphChar = ChrW(169)
        Case 7847: GlyphChar = ChrW(199)
        Case 7845: GlyphChar = ChrW(202)
        Case 7849: GlyphChar = ChrW(200)
        Case 7851: GlyphChar = ChrW(201)
        Case 7853: GlyphChar = ChrW(203)
        Case 232: GlyphChar = ChrW(204)
        Case 233: GlyphChar = ChrW(208)
        Case 7867: GlyphChar = ChrW(206)
        Case 7869: GlyphChar = ChrW(207)
        Case 7865: GlyphChar = ChrW(209)
        Case 234: GlyphChar = ChrW(170)
        Case 7873: GlyphChar = ChrW(210)
        Case 7871: GlyphChar = ChrW(213)
        Case 7875: GlyphChar = ChrW(211)
        Case 7877: GlyphChar = ChrW(212)
        Case 7879: GlyphChar = ChrW(214)
        Case 236: GlyphChar = ChrW(215)
        Case 237: GlyphChar = ChrW(221)
        Case 7881: GlyphChar = ChrW(216)
        Case 297: GlyphChar = ChrW(220)
        Case 7883: GlyphChar = ChrW(222)
        Case 242: GlyphChar = ChrW(223)
        Case 243: GlyphChar = ChrW(227)
        Case 7887: GlyphChar = ChrW(225)
        Case 245: GlyphChar = ChrW(226)
        Case 7885: GlyphChar = ChrW(228)
        Case 244: GlyphChar = ChrW(171)
        Case 7891: GlyphChar = ChrW(229)
        Case 7889: GlyphChar = ChrW(232)
        Case 7893: GlyphChar = ChrW(230)
        Case 7895: GlyphChar = ChrW(231)
        Case 7897: GlyphChar = ChrW(233)
        Case 417: GlyphChar = ChrW(172)
        Case 7901: GlyphChar = ChrW(234)
        Case 7899: GlyphChar = ChrW(237)
        Case 7903: GlyphChar = ChrW(235)
        Case 7905: GlyphChar = ChrW(236)
        Case 7907: GlyphChar = ChrW(238)
        Case 249: GlyphChar = ChrW(239)
        Case 250: GlyphChar = ChrW(243)
        Case 7911: GlyphChar = ChrW(241)
        Case 361: GlyphChar = ChrW(242)
        Case 7909: GlyphChar = ChrW(244)
        Case 432: GlyphChar = ChrW(173)
        Case 7915: GlyphChar = ChrW(245)
        Case 7913: GlyphChar = ChrW(248)
        Case 7917: GlyphChar = ChrW(246)
        Case 7919: GlyphChar = ChrW(247)
        Case 7921: GlyphChar = ChrW(249)
        Case 7923: GlyphChar = ChrW(250)
        Case 253: GlyphChar = ChrW(253)
        Case 7927: GlyphChar = ChrW(251)
        Case 7929: GlyphChar = ChrW(252)
        Case 7925: GlyphChar = ChrW(254)
        Case 273: GlyphChar = ChrW(174)
        Case 258: GlyphChar = ChrW(161)
        Case 194: GlyphChar = ChrW(162)
        Case 202: GlyphChar = ChrW(163)
        Case 212: GlyphChar = ChrW(164)
        Case 416: GlyphChar = ChrW(165)
        Case 431: GlyphChar = ChrW(166)
        Case 272: GlyphChar = ChrW(167)
        Case 192: GlyphChar = ChrW(181)
        Case 193: GlyphChar = ChrW(184)
        Case 7842: GlyphChar = ChrW(182)
        Case 195: GlyphChar = ChrW(183)
        Case 7840: GlyphChar = ChrW(185)
        Case 7856: GlyphChar = ChrW(187)
        Case 7854: GlyphChar = ChrW(190)
        Case 7858: GlyphChar = ChrW(188)
        Case 7860: GlyphChar = ChrW(189)
        Case 7862: GlyphChar = ChrW(198)
        Case 7846: GlyphChar = ChrW(199)
        Case 7844: GlyphChar = ChrW(202)
        Case 7848: GlyphChar = ChrW(200)
        Case 7850: GlyphChar = ChrW(201)
        Case 7852: GlyphChar = ChrW(203)
        Case 200: GlyphChar = ChrW(204)
        Case 201: GlyphChar = ChrW(208)
        Case 7866: GlyphChar = ChrW(206)
        Case 7868: GlyphChar = ChrW(207)
        Case 7864: GlyphChar = ChrW(209)
        Case 7872: GlyphChar = ChrW(210)
        Case 7870: GlyphChar = ChrW(213)
        Case 7874: GlyphChar = ChrW(211)
        Case 7876: GlyphChar = ChrW(212)
        Case 7878: GlyphChar = ChrW(214)
        Case 204: GlyphChar = ChrW(215)
        Case 205: GlyphChar = ChrW(221)
        Case 7880: GlyphChar = ChrW(216)
        Case 296: GlyphChar = ChrW(220)
        Case 7882: GlyphChar = ChrW(222)
        Case 210: GlyphChar = ChrW(223)
        Case 211: GlyphChar = ChrW(227)
        Case 7886: GlyphChar = ChrW(225)
        Case 213: GlyphChar = ChrW(226)
        Case 7884: GlyphChar = ChrW(228)
        Case 7890: GlyphChar = ChrW(229)
        Case 7888: GlyphChar = ChrW(232)
        Case 7892: GlyphChar = ChrW(230)
        Case 7894: GlyphChar = ChrW(231)
        Case 7896: GlyphChar = ChrW(233)
        Case 7900: GlyphChar = ChrW(234)
        Case 7898: GlyphChar = ChrW(237)
        Case 7902: GlyphChar = ChrW(235)
        Case 7904: GlyphChar = ChrW(236)
        Case 7906: GlyphChar = ChrW(238)
        Case 217: GlyphChar = ChrW(239)
        Case 218: GlyphChar = ChrW(243)
        Case 7910: GlyphChar = ChrW(241)
        Case 360: GlyphChar = ChrW(242)
        Case 7908: GlyphChar = ChrW(244)
        Case 7914: GlyphChar = ChrW(245)
        Case 7912: GlyphChar = ChrW(248)
        Case 7916: GlyphChar = ChrW(246)
        Case 7918: GlyphChar = ChrW(247)
        Case 7920: GlyphChar = ChrW(249)
        Case 7922: GlyphChar = ChrW(250)
        Case 221: GlyphChar = ChrW(253)
        Case 7926: GlyphChar = ChrW(251)
        Case 7928: GlyphChar = ChrW(252)
        Case 7924: GlyphChar = ChrW(254)
        Case Else: GlyphChar = c
    End Select
End Function
Private Function GlyphText(ByVal s As String) As String
    Dim i As Long
    For i = 1 To Len(s)
        GlyphText = GlyphText & GlyphChar(Mid$(s, i, 1))
    Next i
End Function
Public Function NameCandidate(ByVal pdfGlyph As String, ByVal sqlName As String) As Boolean
    ' Either exact stored glyphs or exact Unicode-to-glyph conversion. Not proof of identity.
    NameCandidate = (StrComp(Trim$(pdfGlyph), Trim$(sqlName), vbBinaryCompare) = 0 Or _
        StrComp(Trim$(pdfGlyph), GlyphText(Trim$(sqlName)), vbBinaryCompare) = 0)
End Function
Private Function ValueText(ByVal v As Variant) As String
    If Not IsNull(v) Then ValueText = CStr(v)
End Function
Public Function ParsePlanDecimal(ByVal s As String, ByRef amount As Variant) As Boolean
    Dim i As Long, c As String, whole As Variant, frac As Variant, scaleFactor As Variant, dot As Boolean, n As Long, w As Long
    On Error GoTo Invalid
    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 19 Then Exit Function
    whole = CDec(0): frac = CDec(0): scaleFactor = CDec(1)
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c = "." Then
            If dot Or w = 0 Then Exit Function
            dot = True
        ElseIf c >= "0" And c <= "9" Then
            If dot Then
                n = n + 1
                If n > 5 Then Exit Function
                frac = frac * 10 + Asc(c) - 48: scaleFactor = scaleFactor * 10
            Else
                w = w + 1
                If w > 13 Then Exit Function
                whole = whole * 10 + Asc(c) - 48
            End If
        Else
            Exit Function
        End If
    Next i
    If w = 0 Or (dot And n = 0) Then Exit Function
    amount = CDec(whole + frac / scaleFactor)
    ParsePlanDecimal = True
Invalid:
End Function
Private Function PlanFlagClear(ByVal rs As Object) As Boolean
    Dim n As Variant, v As Variant
    For Each n In Array("Finished", "IsFinished", "IsForcedFinished")
        v = rs.Fields(CStr(n)).Value
        If IsNull(v) Then Exit Function
        If CDec(v) <> 0 Then Exit Function
    Next n
    PlanFlagClear = True
End Function
Public Function BuildDraftReview(ByVal cn As Object, ByVal po As Long, ByVal orderDate As String, ByVal vendorGlyph As String, ByVal rowsGlyph As String, ByVal expectedHotel As String) As Collection
    Dim result As New Collection, raw As New Collection, rs As Object, rows As Variant, f As Variant, x As Variant, a As Variant
    Dim i As Long, j As Long, hits As Long, picked As Long, qty As Variant, price As Variant, ordered As Variant, got As Variant
    Dim vendor As Variant, scope As String, status As String, headerOK As Boolean, r As Variant, used As Object, history As Object, hasUnmatched As Boolean
    Dim stepName As String, diagnostic As String
    stepName = "Initialize"
    On Error GoTo Failed
    Set used = CreateObject("Scripting.Dictionary")
    Set history = CreateObject("Scripting.Dictionary")
    stepName = "Header"
    Set rs = ReadPOHeader(cn, po)
    If rs.EOF Then GoTo Failed
    vendor = rs.Fields("VendorCode").Value
    scope = Trim$(ValueText(rs.Fields("HotelID").Value))
    If Len(scope) = 0 Or StrComp(scope, expectedHotel, vbTextCompare) <> 0 Then GoTo Failed
    headerOK = (Format$(rs.Fields("PODate").Value, "dd/mm/yyyy") = orderDate And NameCandidate(vendorGlyph, ValueText(rs.Fields("VendorName").Value)))
    rs.MoveNext
    If Not rs.EOF Then GoTo Failed
    rs.Close
    If IsNull(vendor) Then GoTo Failed
    If CDec(vendor) <= 0 Or CDec(vendor) > 999999999 Then GoTo Failed
    stepName = "Vendor"
    Set rs = ReadPOVendor(cn, CLng(vendor))
    If rs.EOF Then GoTo Failed
    headerOK = headerOK And NameCandidate(vendorGlyph, ValueText(rs.Fields("ClientName").Value))
    If IsNull(rs.Fields("isAP").Value) Or IsNull(rs.Fields("Deleted").Value) Then
        headerOK = False
    Else
        headerOK = headerOK And CBool(rs.Fields("isAP").Value) And Not CBool(rs.Fields("Deleted").Value)
    End If
    rs.MoveNext
    If Not rs.EOF Then GoTo Failed
    rs.Close
    stepName = "Unmatched history"
    Set rs = ReadPOUnmatched(cn, po)
    If rs.EOF Then GoTo Failed
    hasUnmatched = (CLng(rs.Fields("staged_unmatched").Value) > 0 Or CLng(rs.Fields("official_unmatched").Value) > 0)
    rs.Close
    stepName = "Line history"
    Set rs = ReadPOLineHistory(cn, po)
    Do Until rs.EOF
        If history.Count >= 500 Then GoTo Failed
        history.Add CStr(rs.Fields("subID").Value), (CLng(rs.Fields("staged_links").Value) > 0 Or CLng(rs.Fields("official_links").Value) > 0)
        rs.MoveNext
    Loop
    rs.Close
    stepName = "PO lines"
    Set rs = ReadPOLines(cn, po)
    Do Until rs.EOF
        If raw.Count >= 500 Then GoTo Failed
        ordered = rs.Fields("Qty").Value: got = rs.Fields("ReceivedQty").Value
        status = "REVIEW"
        If Not IsNull(ordered) And Not IsNull(got) Then
            If CDec(ordered) > 0 And CDec(got) >= 0 And CDec(got) < CDec(ordered) And PlanFlagClear(rs) Then status = "QTY_CANDIDATE"
        End If
        If Len(scope) = 0 Or StrComp(scope, Trim$(ValueText(rs.Fields("HotelID").Value)), vbBinaryCompare) <> 0 Then status = "SCOPE_UNKNOWN"
        If Not history.Exists(ValueText(rs.Fields("subID").Value)) Then GoTo Failed
        If history(ValueText(rs.Fields("subID").Value)) Or hasUnmatched Then status = "HISTORY_REVIEW"
        raw.Add Array(ValueText(rs.Fields("subID").Value), ValueText(rs.Fields("itemCode").Value), ValueText(rs.Fields("itemName").Value), _
            ValueText(rs.Fields("UnitCode").Value), ValueText(rs.Fields("Location").Value), ordered, rs.Fields("Price").Value, _
            rs.Fields("RemainingQty").Value, status)
        rs.MoveNext
    Loop
    rs.Close
    If history.Count <> raw.Count Then GoTo Failed
    stepName = "PDF row matching"
    rows = Split(rowsGlyph, vbCrLf)
    If UBound(rows) >= 500 Or raw.Count = 0 Then GoTo Failed
    For i = 0 To UBound(rows)
        f = Split(rows(i), " | ")
        If UBound(f) <> 6 Then GoTo Failed
        If f(0) <> CStr(i + 1) Then GoTo Failed
        If Len(Trim$(f(1))) = 0 Or Len(Trim$(f(2))) = 0 Or Len(Trim$(f(6))) = 0 Then GoTo Failed
        If Not ParsePlanDecimal(CStr(f(3)), qty) Then GoTo Failed
        If Not ParsePlanDecimal(CStr(f(4)), price) Then GoTo Failed
        If qty <= 0 Then GoTo Failed
        hits = 0: picked = 0
        For j = 1 To raw.Count
            a = raw(j)
            If Not IsNull(a(5)) And Not IsNull(a(6)) Then
                If NameCandidate(CStr(f(1)), CStr(a(2))) And CDec(a(5)) = qty And CDec(a(6)) = price Then
                    hits = hits + 1: picked = j
                End If
            End If
        Next j
        status = "NO_MATCH"
        If hits > 1 Then status = "AMBIGUOUS"
        If hits = 1 Then
            a = raw(picked)
            status = CStr(a(8))
            If Len(CStr(a(0))) = 0 Or Len(Trim$(CStr(a(1)))) = 0 Then status = "MISSING_ID"
            If Not headerOK And status <> "HISTORY_REVIEW" And status <> "SCOPE_UNKNOWN" Then status = "HEADER_REVIEW"
            If used.Exists(CStr(a(0))) Then
                used(CStr(a(0))) = CLng(used(CStr(a(0)))) + 1
            Else
                used.Add CStr(a(0)), 1
            End If
            result.Add Array(f(0), f(1), f(2), f(3), f(4), f(6), a(0), a(1), a(3), a(4), a(7), status, a(2))
        Else
            result.Add Array(f(0), f(1), f(2), f(3), f(4), f(6), "", "", "", "", Null, status, "")
        End If
    Next i
    stepName = "Finalize candidates"
    Dim finalRows As New Collection
    For Each r In result
        If Len(CStr(r(6))) > 0 Then
            If used(CStr(r(6))) <> 1 Then r(PLAN_STATUS) = "REUSED_SQL_LINE"
        End If
        If raw.Count <> result.Count Then r(PLAN_STATUS) = "LINE_COUNT_REVIEW"
        finalRows.Add r
    Next r
    Set BuildDraftReview = finalRows
    Exit Function
Failed:
    If Err.Number = vbObjectError + 973 Then
        diagnostic = Err.Description
    Else
        diagnostic = SafeAdoDiagnostic(cn, Err.Number)
    End If
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 990, , "Draft comparison incomplete at " & stepName & ". " & diagnostic & ". No draft accepted."
End Function

' Explicit legacy boundary. Classic .VnTime folds accented uppercase letters.
Private Function NormalizeNFC(ByVal value As String) As String
    Dim needed As Long, actual As Long, buf As String
    If Len(value) = 0 Then Exit Function
    needed = NormalizeString(1, StrPtr(value), Len(value), 0, 0)
    If needed <= 0 Then Err.Raise vbObjectError + 832, , "Unicode normalization failed."
    buf = String$(needed, ChrW(0))
    actual = NormalizeString(1, StrPtr(value), Len(value), StrPtr(buf), needed)
    If actual <= 0 Then Err.Raise vbObjectError + 832, , "Unicode normalization failed."
    NormalizeNFC = Left$(buf, actual)
End Function
Public Function UnicodeToTCVN3(ByVal value As String) As String
    Dim i As Long, c As String, n As Long, g As String
    value = NormalizeNFC(value)
    For i = 1 To Len(value)
        c = Mid$(value, i, 1)
        n = AscW(c)
        g = GlyphChar(c)
        If g = c Then
            If Not ((n >= 32 And n <= 126) Or n = 9 Or n = 10 Or n = 13 Or n = 253) Then Err.Raise vbObjectError + 830, , "Unsupported Unicode character or non-NFC input."
        End If
        UnicodeToTCVN3 = UnicodeToTCVN3 & g
    Next i
End Function
Public Function TCVN3ToUnicode(ByVal value As String) As String
    Dim i As Long, c As String
    For i = 1 To Len(value)
        c = Mid$(value, i, 1)
        Select Case AscW(c)
            Case 181: c = ChrW(224)
            Case 184: c = ChrW(225)
            Case 182: c = ChrW(7843)
            Case 183: c = ChrW(227)
            Case 185: c = ChrW(7841)
            Case 168: c = ChrW(259)
            Case 187: c = ChrW(7857)
            Case 190: c = ChrW(7855)
            Case 188: c = ChrW(7859)
            Case 189: c = ChrW(7861)
            Case 198: c = ChrW(7863)
            Case 169: c = ChrW(226)
            Case 199: c = ChrW(7847)
            Case 202: c = ChrW(7845)
            Case 200: c = ChrW(7849)
            Case 201: c = ChrW(7851)
            Case 203: c = ChrW(7853)
            Case 204: c = ChrW(232)
            Case 208: c = ChrW(233)
            Case 206: c = ChrW(7867)
            Case 207: c = ChrW(7869)
            Case 209: c = ChrW(7865)
            Case 170: c = ChrW(234)
            Case 210: c = ChrW(7873)
            Case 213: c = ChrW(7871)
            Case 211: c = ChrW(7875)
            Case 212: c = ChrW(7877)
            Case 214: c = ChrW(7879)
            Case 215: c = ChrW(236)
            Case 221: c = ChrW(237)
            Case 216: c = ChrW(7881)
            Case 220: c = ChrW(297)
            Case 222: c = ChrW(7883)
            Case 223: c = ChrW(242)
            Case 227: c = ChrW(243)
            Case 225: c = ChrW(7887)
            Case 226: c = ChrW(245)
            Case 228: c = ChrW(7885)
            Case 171: c = ChrW(244)
            Case 229: c = ChrW(7891)
            Case 232: c = ChrW(7889)
            Case 230: c = ChrW(7893)
            Case 231: c = ChrW(7895)
            Case 233: c = ChrW(7897)
            Case 172: c = ChrW(417)
            Case 234: c = ChrW(7901)
            Case 237: c = ChrW(7899)
            Case 235: c = ChrW(7903)
            Case 236: c = ChrW(7905)
            Case 238: c = ChrW(7907)
            Case 239: c = ChrW(249)
            Case 243: c = ChrW(250)
            Case 241: c = ChrW(7911)
            Case 242: c = ChrW(361)
            Case 244: c = ChrW(7909)
            Case 173: c = ChrW(432)
            Case 245: c = ChrW(7915)
            Case 248: c = ChrW(7913)
            Case 246: c = ChrW(7917)
            Case 247: c = ChrW(7919)
            Case 249: c = ChrW(7921)
            Case 250: c = ChrW(7923)
            Case 253: c = ChrW(253)
            Case 251: c = ChrW(7927)
            Case 252: c = ChrW(7929)
            Case 254: c = ChrW(7925)
            Case 174: c = ChrW(273)
            Case 161: c = ChrW(258)
            Case 162: c = ChrW(194)
            Case 163: c = ChrW(202)
            Case 164: c = ChrW(212)
            Case 165: c = ChrW(416)
            Case 166: c = ChrW(431)
            Case 167: c = ChrW(272)
            Case Else
                If Not ((AscW(c) >= 32 And AscW(c) <= 126) Or AscW(c) = 9 Or AscW(c) = 10 Or AscW(c) = 13) Then Err.Raise vbObjectError + 831, , "Unsupported TCVN3 character."
        End Select
        TCVN3ToUnicode = TCVN3ToUnicode & c
    Next i
End Function

' Display ONLY for known legacy name fields, never for IDs or already-Unicode PDF text.
Public Function SQLLegacyDisplay(ByVal value As String) As String
    On Error GoTo Unconverted
    SQLLegacyDisplay = TCVN3ToUnicode(value)
    Exit Function
Unconverted:
    SQLLegacyDisplay = value & " [encoding review]"
End Function

Public Function DraftMatchSummary(ByVal rows As Collection) As String
    Dim a As Variant, n As Long, candidate As Long, s As String
    For Each a In rows
        If Len(CStr(a(6))) > 0 And a(PLAN_STATUS) <> "REUSED_SQL_LINE" And a(PLAN_STATUS) <> "LINE_COUNT_REVIEW" Then n = n + 1
        If a(PLAN_STATUS) = "QTY_CANDIDATE" Then candidate = candidate + 1
        s = s & "PDF #" & a(0) & " | " & TCVN3ToUnicode(CStr(a(1))) & " | SQL item=" & a(7) & " | " & a(PLAN_STATUS) & vbCrLf
    Next a
    DraftMatchSummary = "PDF / SQL: " & n & "/" & rows.Count & " name/qty/price candidates; " & candidate & " local quantity candidates." & vbCrLf & s & "Unit/location and receipt authorization not confirmed."
End Function
