Attribute VB_Name = "modPOLiveRead"
Option Explicit

' Diagnostic codes only: never show connection strings, passwords or SQL error text.
Public Function SafeAdoDiagnostic(ByVal cn As Object, ByVal number As Long) As String
    Dim e As Object, state As String, native As Long, count As Long
    SafeAdoDiagnostic = "VB/ADO error=" & CStr(number)
    On Error Resume Next
    If cn Is Nothing Then Exit Function
    For Each e In cn.Errors
        state = "": native = 0
        state = CStr(e.SQLState)
        native = CLng(e.NativeError)
        If Len(state) = 5 And Not (state Like "*[!A-Za-z0-9]*") Then
            SafeAdoDiagnostic = SafeAdoDiagnostic & " | SQLSTATE=" & state
        End If
        SafeAdoDiagnostic = SafeAdoDiagnostic & " Native=" & CStr(native)
        count = count + 1
        If count >= 8 Then Exit For
    Next e
End Function
' v0.9.5 - read-only queries using an already authorized ADODB.Connection.
' v0.9.6: used by the read-only Preview dialog. No SQL write support.
' Pass a connection using the ODBC-compatible MSDASQL provider.
Private Function POSelect(ByVal cn As Object, ByVal sqlText As String, ByVal id As Long, Optional ByVal expectedMarkers As Long = 1) As Object
    Dim idText As String, i As Long, markerCount As Long, diagnostic As String, stepName As String
    On Error GoTo Failed
    stepName = "Validate SELECT"
    If cn Is Nothing Then Err.Raise vbObjectError + 950
    If cn.State <> 1 Then Err.Raise vbObjectError + 951
    If id <= 0 Then Err.Raise vbObjectError + 952
    ' All callers supply fixed internal SELECT templates, never user SQL.
    ' Only a positive, already typed Long is substituted, not free-form text.
    idText = Trim$(Str$(id))
    For i = 1 To Len(idText)
        If AscW(Mid$(idText, i, 1)) < 48 Or AscW(Mid$(idText, i, 1)) > 57 Then Err.Raise vbObjectError + 952
    Next i
    If Left$(UCase$(LTrim$(sqlText)), 7) <> "SELECT " Then Err.Raise vbObjectError + 953
    markerCount = Len(sqlText) - Len(Replace(sqlText, "?", ""))
    If markerCount <> expectedMarkers Or expectedMarkers < 1 Or expectedMarkers > 2 Then Err.Raise vbObjectError + 954
    sqlText = Replace(sqlText, "?", idText)
    ' Same late-bound Connection.Execute path as successful SELECT DB_NAME().
    stepName = "Connection.Execute SELECT"
    Set POSelect = cn.Execute(sqlText)
    Exit Function
Failed:
    diagnostic = SafeAdoDiagnostic(cn, Err.Number)
    Err.Raise vbObjectError + 973, , "DIRECT SELECT v0.9.22 at " & stepName & ": " & diagnostic
End Function

Public Function ReadPOHeader(ByVal cn As Object, ByVal id As Long) As Object
    Set ReadPOHeader = POSelect(cn, _
        "SELECT POID, PODate, DueDate, VendorCode, VendorName, StatePO, DeptCode, Location, HotelID " & _
        "FROM dbo.tmpPO WHERE POID = ?; ", id)
End Function

Public Function ReadPOLines(ByVal cn As Object, ByVal id As Long) As Object
    Set ReadPOLines = POSelect(cn, _
        "SELECT subID, itemCode, itemName, UnitCode, Location, Department, Vendor, HotelID, " & _
        "Qty, ReceivedQty, Price, SubAmount, TotalAmount, VATRate, Finished, IsFinished, IsForcedFinished, " & _
        "CASE WHEN Qty IS NULL OR ReceivedQty IS NULL THEN NULL ELSE Qty - ReceivedQty END AS RemainingQty " & _
        "FROM dbo.tmpPODtl WHERE POID = ? ORDER BY subID; ", id)
End Function

Public Function ReadPOVendor(ByVal cn As Object, ByVal id As Long) As Object
    Set ReadPOVendor = POSelect(cn, _
        "SELECT ClientFolioNum, ClientName, isAP, Deleted, HotelID " & _
        "FROM dbo.CLIENT WHERE ClientFolioNum = ?; ", id)
End Function

Private Function SafeToken(ByVal s As String) As Boolean
    If Len(s) < 1 Or Len(s) > 100 Then Exit Function
    SafeToken = Not (s Like "*[!A-Za-z0-9_ -]*")
End Function

Public Function OpenPOReadConnection(ByVal dsn As String, ByVal db As String, ByVal windowsAuth As Boolean, ByVal user As String, ByVal password As String, Optional ByVal configuredDSN As Boolean = False) As Object
    Dim cn As Object, rs As Object, cs As String, trusted As String, diagnostic As String, e As Object
    On Error GoTo Failed
    If Not SafeToken(dsn) Or Not SafeToken(db) Then Err.Raise vbObjectError + 960
    If InStr(1, "|master|model|msdb|tempdb|", "|" & LCase$(db) & "|", vbBinaryCompare) > 0 Then Err.Raise vbObjectError + 961
    trusted = "No"
    If windowsAuth Then trusted = "Yes"
    If Not configuredDSN And Not windowsAuth And Len(user) = 0 Then Err.Raise vbObjectError + 962
    cs = "Provider=MSDASQL;Extended Properties=""DSN=" & dsn & ";DATABASE=" & db & ";Trusted_Connection=" & trusted & ";"";Persist Security Info=False;"
    Set cn = CreateObject("ADODB.Connection")
    cn.ConnectionTimeout = 10
    cn.CommandTimeout = 20
    cn.Mode = 1
    If StrComp(dsn, "SmileLocal", vbTextCompare) = 0 Then cn.Mode = 3 ' local test only; actual host checked below
    If configuredDSN Then
        cs = "Provider=MSDASQL;Extended Properties=""DSN=" & dsn & ";DATABASE=" & db & ";"";Persist Security Info=False;"
        cn.Open cs
    ElseIf windowsAuth Then
        cn.Open cs
    Else
        cn.Open cs, user, password
    End If
    password = ""
    Set rs = cn.Execute("SELECT DB_NAME() AS db_name")
    If rs.EOF Then Err.Raise vbObjectError + 963
    If StrComp(CStr(rs.Fields("db_name").Value), db, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 964
    rs.Close: Set rs = Nothing
    If StrComp(dsn, "SmileLocal", vbTextCompare) = 0 Then RequireLocalTrialServer cn
    Set OpenPOReadConnection = cn
    Exit Function
Failed:
    password = ""
    If Err.Number = vbObjectError + 973 Or Err.Number = vbObjectError + 1150 Then
        diagnostic = Err.Description
    Else
        diagnostic = SafeAdoDiagnostic(cn, Err.Number)
    End If
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If Not cn Is Nothing Then cn.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 965, , "ODBC open/DB verification failed. " & diagnostic
End Function

Private Function FieldText(ByVal rs As Object, ByVal name As String) As String
    Dim v As Variant
    v = rs.Fields(name).Value
    If IsNull(v) Then
        FieldText = "[NULL]"
    ElseIf VarType(v) = vbDate Then
        FieldText = Format$(v, "dd/mm/yyyy")
    Else
        FieldText = CStr(v)
    End If
End Function

Private Function LineAssessment(ByVal rs As Object) As String
    Dim qty As Variant, received As Variant, flag As Variant, name As Variant
    qty = rs.Fields("Qty").Value
    received = rs.Fields("ReceivedQty").Value
    If IsNull(qty) Or IsNull(received) Then
        LineAssessment = "UNKNOWN_QTY": Exit Function
    End If
    If CDec(qty) <= 0 Or CDec(received) < 0 Or CDec(received) > CDec(qty) Then
        LineAssessment = "INVALID_QTY": Exit Function
    End If
    For Each name In Array("Finished", "IsFinished", "IsForcedFinished")
        flag = rs.Fields(CStr(name)).Value
        If IsNull(flag) Then
            LineAssessment = "UNKNOWN_FLAG": Exit Function
        End If
        If CBool(flag) Then
            LineAssessment = "CLOSED_FLAG": Exit Function
        End If
    Next name
    If CDec(received) = CDec(qty) Then
        LineAssessment = "NO_REMAINING"
    ElseIf CDec(received) > 0 Then
        LineAssessment = "PARTIAL_CANDIDATE"
    Else
        LineAssessment = "OPEN_CANDIDATE"
    End If
End Function

Public Function ReadPOLineHistory(ByVal cn As Object, ByVal id As Long) As Object
    Set ReadPOLineHistory = POSelect(cn, _
        "SELECT p.subID, p.itemCode, " & _
        "(SELECT COUNT(*) FROM dbo.tmpReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID) AS staged_links, " & _
        "(SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID) AS official_links, " & _
        "(SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND (d.IVCode IS NULL OR d.IVCode<>p.itemCode OR p.itemCode IS NULL)) AS official_item_conflicts, " & _
        "(SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND (d.HotelID IS NULL OR p.HotelID IS NULL OR d.HotelID<>p.HotelID)) AS official_scope_uncertain, " & _
        "(SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND NOT EXISTS (SELECT 1 FROM dbo.ReceivingHeader h WHERE h.VSeq=d.CheckNo)) AS official_header_missing, " & _
        "(SELECT COUNT(*) FROM dbo.tmpReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND NOT EXISTS (SELECT 1 FROM dbo.tmpReceivingHeader h WHERE h.VSeq=d.CheckNo)) AS staged_header_missing " & _
        "FROM dbo.tmpPODtl p WHERE p.POID=? ORDER BY p.subID; ", id)
End Function

Public Function ReadPOUnmatched(ByVal cn As Object, ByVal id As Long) As Object
    Set ReadPOUnmatched = POSelect(cn, _
        "SELECT " & _
        "(SELECT COUNT(*) FROM dbo.tmpReceivingDetail d WHERE d.IPONo=? AND NOT EXISTS (SELECT 1 FROM dbo.tmpPODtl p WHERE p.POID=d.IPONo AND p.subID=d.podtlID)) AS staged_unmatched, " & _
        "(SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=? AND NOT EXISTS (SELECT 1 FROM dbo.tmpPODtl p WHERE p.POID=d.IPONo AND p.subID=d.podtlID)) AS official_unmatched; ", id, 2)
End Function

Private Function POHistoryReport(ByVal cn As Object, ByVal id As Long) As String
    Dim rs As Object, report As String, n As Long, linked As Boolean
    Dim diagnostic As String, stepName As String
    On Error GoTo Failed
    stepName = "ReadPOUnmatched"
    Set rs = ReadPOUnmatched(cn, id)
    If rs.EOF Then Err.Raise vbObjectError + 970
    report = "HISTORY AUDIT (POID + podtlID; scope not confirmed)" & vbCrLf
    report = report & "Unmatched detail rows: temporary=" & FieldText(rs, "staged_unmatched") & " official=" & FieldText(rs, "official_unmatched") & vbCrLf
    If CLng(rs.Fields("staged_unmatched").Value) > 0 Or CLng(rs.Fields("official_unmatched").Value) > 0 Then linked = True
    rs.Close
    stepName = "ReadPOLineHistory"
    Set rs = ReadPOLineHistory(cn, id)
    Do Until rs.EOF
        n = n + 1
        If n > 50 Or Len(report) > 6500 Then
            report = report & "LIMIT: history truncated; review required." & vbCrLf
            Exit Do
        End If
        report = report & "#" & FieldText(rs, "subID") & " " & FieldText(rs, "itemCode") & _
            " temp=" & FieldText(rs, "staged_links") & " official=" & FieldText(rs, "official_links") & _
            " item conflicts=" & FieldText(rs, "official_item_conflicts") & " scope uncertain=" & FieldText(rs, "official_scope_uncertain") & _
            " missing header (temp/official)=" & FieldText(rs, "staged_header_missing") & "/" & FieldText(rs, "official_header_missing") & vbCrLf
        If CLng(rs.Fields("staged_links").Value) > 0 Or CLng(rs.Fields("official_links").Value) > 0 Then linked = True
        rs.MoveNext
    Loop
    rs.Close
    If linked Then report = report & "STOP AUTO-RECEIVE: existing receipt history; review partial/duplicate receipt manually." & vbCrLf
    POHistoryReport = report & "Links are not proof of posting, receipt quantity or HotelID scope." & vbCrLf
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
    Err.Raise vbObjectError + 971, , "History audit failed at " & stepName & ". " & diagnostic
End Function

Private Function ReadPOScopeQty(ByVal cn As Object, ByVal id As Long) As Object
    Set ReadPOScopeQty = POSelect(cn, _
        "SELECT p.subID, p.itemCode, p.Qty, p.ReceivedQty, " & _
        " CASE WHEN p.Qty IS NULL OR p.ReceivedQty IS NULL THEN 'UNKNOWN' " & _
        " WHEN p.Qty<=0 OR p.ReceivedQty<0 OR p.ReceivedQty>p.Qty THEN 'INVALID' " & _
        " WHEN p.ReceivedQty=p.Qty THEN 'FULL_QTY' " & _
        " WHEN p.ReceivedQty=0 THEN 'ZERO_QTY' ELSE 'PARTIAL_QTY' END AS qty_state, " & _
        " CASE WHEN p.Finished=1 OR p.IsFinished=1 OR p.IsForcedFinished=1 THEN 'CLOSED_FLAG' " & _
        " WHEN p.Finished IS NULL OR p.IsFinished IS NULL OR p.IsForcedFinished IS NULL THEN 'UNKNOWN_FLAG' " & _
        " WHEN p.Finished=0 AND p.IsFinished=0 AND p.IsForcedFinished=0 THEN 'CLEAR_FLAGS' ELSE 'UNKNOWN_FLAG' END AS flag_state, " & _
        " CASE WHEN p.HotelID IS NULL OR LTRIM(RTRIM(p.HotelID))='' THEN 1 ELSE 0 END AS po_scope_missing, " & _
        " (SELECT COUNT(*) FROM dbo.tmpPO h WHERE h.POID=p.POID) AS po_header_count, " & _
        " (SELECT COUNT(*) FROM dbo.tmpPO h WHERE h.POID=p.POID AND h.HotelID IS NOT NULL AND LTRIM(RTRIM(h.HotelID))<>'' AND p.HotelID IS NOT NULL AND LTRIM(RTRIM(p.HotelID))<>'' AND h.HotelID=p.HotelID) AS po_header_scope_matches, " & _
        " (SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID) AS official_links, " & _
        " (SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND (d.HotelID IS NULL OR LTRIM(RTRIM(d.HotelID))='')) AS official_scope_missing, " & _
        " (SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND d.HotelID IS NOT NULL AND LTRIM(RTRIM(d.HotelID))<>'' AND p.HotelID IS NOT NULL AND LTRIM(RTRIM(p.HotelID))<>'' AND d.HotelID<>p.HotelID) AS official_scope_conflict, " & _
        " (SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND (SELECT COUNT(*) FROM dbo.ReceivingHeader h WHERE h.VSeq=d.CheckNo)<>1) AS official_header_not_unique, " & _
        " (SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND EXISTS (SELECT 1 FROM dbo.ReceivingHeader h WHERE h.VSeq=d.CheckNo AND (h.HotelID IS NULL OR LTRIM(RTRIM(h.HotelID))=''))) AS official_header_scope_missing, " & _
        " (SELECT COUNT(*) FROM dbo.ReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID AND EXISTS (SELECT 1 FROM dbo.ReceivingHeader h WHERE h.VSeq=d.CheckNo AND h.HotelID IS NOT NULL AND LTRIM(RTRIM(h.HotelID))<>'' AND p.HotelID IS NOT NULL AND LTRIM(RTRIM(p.HotelID))<>'' AND h.HotelID<>p.HotelID)) AS official_header_scope_conflict, " & _
        " (SELECT COUNT(*) FROM dbo.tmpReceivingDetail d WHERE d.IPONo=p.POID AND d.podtlID=p.subID) AS staged_links " & _
        "FROM dbo.tmpPODtl p WHERE p.POID=? ORDER BY p.subID; ", id)
End Function

Private Function POScopeQtyReport(ByVal cn As Object, ByVal id As Long) As String
    Dim rs As Object, report As String, n As Long, fields As Variant, f As Variant
    Dim diagnostic As String, stepName As String
    On Error GoTo Failed
    stepName = "ReadPOScopeQty"
    Set rs = ReadPOScopeQty(cn, id)
    report = "QTY AND HOTEL SCOPE AUDIT (not receipt authorization)" & vbCrLf
    fields = Array("qty_state", "flag_state", "po_scope_missing", "po_header_count", "po_header_scope_matches", "official_links", "official_scope_missing", "official_scope_conflict", "official_header_not_unique", "official_header_scope_missing", "official_header_scope_conflict", "staged_links")
    Do Until rs.EOF
        n = n + 1
        If n > 50 Or Len(report) > 7500 Then
            report = report & "LIMIT: incomplete report; review required." & vbCrLf
            Exit Do
        End If
        report = report & "#" & FieldText(rs, "subID") & " " & FieldText(rs, "itemCode") & vbCrLf
        For Each f In fields
            report = report & CStr(f) & "=" & FieldText(rs, CStr(f)) & " | "
        Next f
        report = report & vbCrLf
        rs.MoveNext
    Loop
    rs.Close
    If n = 0 Then report = report & "NO PO LINES." & vbCrLf
    POScopeQtyReport = report & "FULL_QTY is a PO counter, not proof of physical receipt or posting." & vbCrLf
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
    Err.Raise vbObjectError + 972, , "Scope/quantity audit failed at " & stepName & ". " & diagnostic
End Function

Public Function POLiveReport(ByVal cn As Object, ByVal id As Long, ByVal pdfDate As String, ByVal expectedHotel As String, ByVal pdfVendorGlyph As String) As String
    Dim rs As Object, result As String, vendor As Variant, headerDate As String, n As Long
    Dim name As Variant
    Dim stepName As String, diagnostic As String, failureNumber As Long
    On Error GoTo Failed
    result = "SQL READ ONLY | " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbCrLf & "PO: " & CStr(id) & vbCrLf
    stepName = "ReadPOHeader"
    Set rs = ReadPOHeader(cn, id)
    stepName = "ReadPOHeader / recordset fields"
    If rs.EOF Then
        rs.Close
        POLiveReport = result & "PO_NOT_FOUND. No receipt authorization."
        Exit Function
    End If
    If IsNull(rs.Fields("HotelID").Value) Then Err.Raise vbObjectError + 974, , "PO HotelID missing."
    If StrComp(Trim$(CStr(rs.Fields("HotelID").Value)), expectedHotel, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 974, , "PO HotelID mismatch."
    vendor = rs.Fields("VendorCode").Value
    headerDate = FieldText(rs, "PODate")
    result = result & "PODate: " & headerDate & " | PDF date: " & pdfDate & vbCrLf
    If headerDate <> pdfDate Then
        result = result & "DATE: MISMATCH - review." & vbCrLf
    Else
        result = result & "DATE: MATCH" & vbCrLf
    End If
    If NameCandidate(pdfVendorGlyph, FieldText(rs, "VendorName")) Then
        result = result & "VENDOR NAME: MATCH (candidate)" & vbCrLf
    Else
        result = result & "VENDOR NAME: MISMATCH - review." & vbCrLf
    End If
    For Each name In Array("VendorCode", "VendorName", "StatePO", "DeptCode", "Location", "HotelID")
        If CStr(name) = "VendorName" Then
            result = result & CStr(name) & ": " & SQLLegacyDisplay(FieldText(rs, CStr(name))) & vbCrLf
        Else
            result = result & CStr(name) & ": " & FieldText(rs, CStr(name)) & vbCrLf
        End If
    Next name
    rs.MoveNext
    If Not rs.EOF Then
        rs.Close
        POLiveReport = result & "AMBIGUOUS PO HEADER. Stop; HotelID/key scope not confirmed."
        Exit Function
    End If
    rs.Close
    If Not IsNull(vendor) Then
        If CDec(vendor) > 0 And CDec(vendor) <= 999999999 Then
            stepName = "ReadPOVendor"
            Set rs = ReadPOVendor(cn, CLng(vendor))
            If rs.EOF Then
                result = result & "CLIENT: not found" & vbCrLf
            Else
                result = result & "CLIENT: " & SQLLegacyDisplay(FieldText(rs, "ClientName")) & " | isAP=" & FieldText(rs, "isAP") & " | Deleted=" & FieldText(rs, "Deleted") & " | HotelID=" & FieldText(rs, "HotelID") & vbCrLf
                rs.MoveNext
                If Not rs.EOF Then result = result & "AMBIGUOUS CLIENT - review." & vbCrLf
            End If
            rs.Close
        End If
    End If
    stepName = "POHistoryReport"
    result = result & vbCrLf & POHistoryReport(cn, id) & vbCrLf
    stepName = "POScopeQtyReport"
    result = result & vbCrLf & POScopeQtyReport(cn, id) & vbCrLf
    result = result & vbCrLf & "PO LINES (Unicode display; original SQL codes unchanged):" & vbCrLf
    stepName = "ReadPOLines"
    Set rs = ReadPOLines(cn, id)
    Do Until rs.EOF
        n = n + 1
        If n > 500 Or Len(result) > 18000 Then
            result = result & "LIMIT: report size exceeded; incomplete report." & vbCrLf
            Exit Do
        End If
        result = result & "#" & FieldText(rs, "subID") & " " & FieldText(rs, "itemCode") & " " & SQLLegacyDisplay(FieldText(rs, "itemName")) & vbCrLf
        result = result & "Qty=" & FieldText(rs, "Qty") & " Received=" & FieldText(rs, "ReceivedQty") & " Remaining=" & FieldText(rs, "RemainingQty") & " Price=" & FieldText(rs, "Price") & vbCrLf
        result = result & "Unit=" & FieldText(rs, "UnitCode") & " Location=" & FieldText(rs, "Location") & " Vendor=" & FieldText(rs, "Vendor") & " Hotel=" & FieldText(rs, "HotelID") & " | " & LineAssessment(rs) & vbCrLf
        rs.MoveNext
    Loop
    rs.Close
    If n = 0 Then result = result & "NO PO LINES." & vbCrLf
    stepName = "Receipt counts"
    Set rs = POSelect(cn, "SELECT (SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE IPONo = ?) AS staged_line_count, (SELECT COUNT(*) FROM dbo.ReceivingDetail WHERE IPONo = ?) AS official_line_count", id, 2)
    If Not rs.EOF Then result = result & vbCrLf & "Existing detail rows: temporary=" & FieldText(rs, "staged_line_count") & " official=" & FieldText(rs, "official_line_count") & vbCrLf
    rs.Close
    POLiveReport = result & vbCrLf & "REVIEW ONLY. StatePO/PRinUse, HotelID, item/unit/location mapping and actual receipt not verified. Counts are not proof of duplicate or posting. Separate SELECTs are not an atomic snapshot. No save/post."
    Exit Function
Failed:
    failureNumber = Err.Number
    If failureNumber = vbObjectError + 971 Or failureNumber = vbObjectError + 972 Or failureNumber = vbObjectError + 973 Or failureNumber = vbObjectError + 974 Then
        diagnostic = Err.Description
    Else
        diagnostic = SafeAdoDiagnostic(cn, failureNumber)
    End If
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 966, , "PO query failed at " & stepName & ". " & diagnostic & ". No result accepted."
End Function
