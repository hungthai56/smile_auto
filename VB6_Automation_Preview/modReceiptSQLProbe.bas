Attribute VB_Name = "modReceiptSQLProbe"
Option Explicit

' A deliberately narrow real write probe. Never creates a voucher or touches PO counters.
' Only enabled after explicit confirmation on an isolated restored database.
Private Function ProbeQuote(ByVal s As String) As String
    ProbeQuote = "N'" & Replace(s, "'", "''") & "'"
End Function

Private Function ProbeSeq(ByVal s As String) As String
    If Len(s) < 1 Or Len(s) > 19 Or s Like "*[!0-9]*" Then Err.Raise vbObjectError + 1101, , "Invalid voucher identity."
    If Left$(s, 1) = "0" Then Err.Raise vbObjectError + 1101, , "Invalid voucher identity."
    If Len(s) = 19 And StrComp(s, "9223372036854775807", vbBinaryCompare) > 0 Then Err.Raise vbObjectError + 1101, , "Invalid voucher identity."
    ProbeSeq = s
End Function

Public Function TestWriteExistingDescription(ByVal po As Long, ByVal hotel As String, ByVal description As String) As String
    Dim cn As Object, rs As Object, q As String, scope As String, poText As String
    Dim seq As String, voucher As String, oldValue As String, glyph As String, afterValue As String
    Dim period As String, inTx As Boolean, committed As Boolean, why As String
    On Error GoTo Failed
    If Not SessionTestWrite() Then Err.Raise vbObjectError + 1101, , "Test write session required."
    If po <= 0 Or Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 1101, , "Invalid PO/hotel."
    If StrComp(hotel, SessionHotel(), vbTextCompare) <> 0 Then Err.Raise vbObjectError + 1101, , "Session hotel changed."
    glyph = AutoDescriptionGlyph(description)
    scope = ProbeQuote(hotel): poText = CStr(po)
    Set cn = CurrentSQLConnection()
    Set rs = cn.Execute("SELECT DB_NAME() AS dbname")
    If rs.EOF Then Err.Raise vbObjectError + 1101, , "Cannot verify database."
    If StrComp(CStr(rs.Fields("dbname").Value), "SMILE_BO_TEST", vbTextCompare) <> 0 Then Err.Raise vbObjectError + 1101, , "Wrong database: blocked."
    rs.Close: Set rs = Nothing
    cn.BeginTrans
    inTx = True
    RequirePOHotel cn, po, hotel
    ' Only one existing temp voucher, all its lines scoped to this PO and hotel.
    q = "SELECT TOP 2 CONVERT(varchar(20),h.VSeq) AS SeqText,h.VNo,h.VPeriod,h.VDesc FROM dbo.tmpReceivingHeader h WITH (UPDLOCK,HOLDLOCK) "
    q = q & "WHERE h.HotelID=" & scope & " AND EXISTS (SELECT 1 FROM dbo.tmpReceivingDetail d WITH (HOLDLOCK) WHERE d.CheckNo=h.VSeq AND d.IPONo=" & poText & " AND d.HotelID=" & scope & ") "
    q = q & "AND NOT EXISTS (SELECT 1 FROM dbo.tmpReceivingDetail d WITH (HOLDLOCK) WHERE d.CheckNo=h.VSeq AND (d.IPONo IS NULL OR d.IPONo<>" & poText & " OR d.HotelID IS NULL OR d.HotelID<>" & scope & ")) "
    q = q & "AND (SELECT COUNT(*) FROM dbo.tmpReceivingHeader h2 WITH (HOLDLOCK) WHERE h2.VSeq=h.VSeq)=1 "
    q = q & "AND h.VNo IS NOT NULL AND h.VPeriod IS NOT NULL AND h.VendorCode=(SELECT TOP 1 p.VendorCode FROM dbo.tmpPO p WITH (HOLDLOCK) WHERE p.POID=" & poText & " AND p.HotelID=" & scope & ") "
    q = q & "AND NOT EXISTS (SELECT 1 FROM dbo.ReceivingHeader o WITH (HOLDLOCK) WHERE o.VNo=h.VNo AND o.VPeriod=h.VPeriod) "
    q = q & "AND NOT EXISTS (SELECT 1 FROM dbo.ReceivingDetail o WITH (HOLDLOCK) WHERE o.IPONo=" & poText & ") "
    q = q & "AND NOT EXISTS (SELECT 1 FROM dbo.tmpReceivingDetail x WITH (HOLDLOCK) WHERE x.IPONo=" & poText & " AND (x.CheckNo IS NULL OR x.CheckNo<>h.VSeq OR x.HotelID IS NULL OR x.HotelID<>" & scope & "))"
    Set rs = cn.Execute(q)
    If rs.EOF Then Err.Raise vbObjectError + 1101, , "No unique existing temporary voucher for this PO; no write."
    seq = ProbeSeq(CStr(rs.Fields("SeqText").Value))
    voucher = RcvField(rs, "VNo"): period = RcvField(rs, "VPeriod"): oldValue = RcvField(rs, "VDesc")
    rs.MoveNext
    If Not rs.EOF Then Err.Raise vbObjectError + 1101, , "Ambiguous temporary voucher; no write."
    rs.Close: Set rs = Nothing
    If StrComp(oldValue, glyph, vbBinaryCompare) = 0 Then Err.Raise vbObjectError + 1101, , "Description already identical. Edit it to test a real change."
    ' DB guard in the same statement; write only VDesc. Verify exact raw TCVN3 after conversion.
    q = "UPDATE dbo.tmpReceivingHeader SET VDesc=CONVERT(varchar(250)," & ProbeQuote(glyph) & ") WHERE DB_NAME()=N'SMILE_BO_TEST' AND VSeq=" & seq & " AND HotelID=" & scope
    cn.Execute q
    q = "SELECT VDesc FROM dbo.tmpReceivingHeader WHERE DB_NAME()=N'SMILE_BO_TEST' AND VSeq=" & seq & " AND HotelID=" & scope
    Set rs = cn.Execute(q)
    If rs.EOF Then Err.Raise vbObjectError + 1101, , "No row after write; rollback."
    afterValue = RcvField(rs, "VDesc")
    rs.MoveNext
    If Not rs.EOF Then Err.Raise vbObjectError + 1101, , "Ambiguous row after write; rollback."
    rs.Close: Set rs = Nothing
    If StrComp(afterValue, glyph, vbBinaryCompare) <> 0 Then Err.Raise vbObjectError + 1101, , "TCVN3 readback mismatch; rollback."
    cn.CommitTrans
    inTx = False: committed = True
    Set rs = cn.Execute(q)
    If rs.EOF Then Err.Raise vbObjectError + 1101, , "Committed, but readback row missing. Check the test database."
    afterValue = RcvField(rs, "VDesc")
    rs.MoveNext
    If Not rs.EOF Then Err.Raise vbObjectError + 1101, , "Committed, but readback ambiguous. Check the test database."
    rs.Close: Set rs = Nothing
    If StrComp(afterValue, glyph, vbBinaryCompare) <> 0 Then Err.Raise vbObjectError + 1101, , "Committed, but description changed after commit. Check the test database."
    TestWriteExistingDescription = "COMMITTED + SQL READBACK MATCH" & vbCrLf & "Database: SMILE_BO_TEST | Hotel: " & hotel & vbCrLf & "PO: " & poText & " | Voucher: " & voucher & " | Period: " & period & " | VSeq: " & seq & vbCrLf & "Before: " & SQLLegacyDisplay(oldValue) & vbCrLf & "After: " & SQLLegacyDisplay(afterValue) & vbCrLf & "Only VDesc was changed; no new voucher or posting."
    Exit Function
Failed:
    why = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If inTx Then
        Err.Clear
        cn.RollbackTrans
        If Err.Number <> 0 Then why = why & " | Rollback could not be confirmed. Disconnect and inspect test DB."
    End If
    If committed Then why = "COMMIT already completed; " & why
    On Error GoTo 0
    Err.Raise vbObjectError + 1101, , why
End Function
