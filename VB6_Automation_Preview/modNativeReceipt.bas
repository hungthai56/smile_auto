Attribute VB_Name = "modNativeReceipt"
Option Explicit

Private Function NativeHex(ByVal value As String) As String
    Dim k As Long
    NativeHex = "x"
    For k = 1 To Len(value)
        NativeHex = NativeHex & Right$("0000" & Hex$(AscW(Mid$(value, k, 1)) And &HFFFF&), 4)
    Next k
End Function
Private Function NQuote(ByVal v As String) As String
    If InStr(v, Chr$(34)) Or InStr(v, "%") Then Err.Raise vbObjectError + 1140, , "Invalid executable path."
    NQuote = Chr$(34) & v & Chr$(34)
End Function
Private Function SQuote(ByVal v As String) As String
    SQuote = "N'" & Replace(v, "'", "''") & "'"
End Function
Private Function HeaderIdentities(ByVal cn As Object, ByVal hotel As String, ByVal vendor As String) As Object
    Dim rs As Object, ids As Object, scope As String, q As String, n As Long
    Set ids = CreateObject("Scripting.Dictionary")
    scope = " WHERE HotelID=" & SQuote(hotel) & " AND VendorCode=" & vendor
    q = "SELECT TOP 20001 SeqText FROM (SELECT CONVERT(varchar(20),VSeq) AS SeqText FROM dbo.tmpReceivingHeader" & scope & " UNION SELECT CONVERT(varchar(20),VSeq) FROM dbo.ReceivingHeader" & scope & ") AS s"
    Set rs = cn.Execute(q)
    Do Until rs.EOF
        n = n + 1
        If n > 20000 Then
            rs.Close
            Err.Raise vbObjectError + 1140, , "Too many existing vouchers to verify a new test."
        End If
        ids.Add RcvField(rs, "SeqText"), True
        rs.MoveNext
    Loop
    rs.Close
    Set HeaderIdentities = ids
End Function

Private Sub NoReceiptHistory(ByVal cn As Object, ByVal po As Long)
    Dim rs As Object
    Set rs = cn.Execute("SELECT (SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE IPONo=" & CStr(po) & ")+(SELECT COUNT(*) FROM dbo.ReceivingDetail WHERE IPONo=" & CStr(po) & ") AS n")
    If rs.EOF Then Err.Raise vbObjectError + 1140, , "Cannot check receiving history."
    If CDec(rs.Fields("n").Value) <> 0 Then
        rs.Close
        Err.Raise vbObjectError + 1140, , "PO already has receiving history."
    End If
    rs.Close
End Sub

Private Function NativeFailureText(ByVal rc As Long) As String
    Select Case rc
    Case 0: NativeFailureText = DecodeUnicodeHex("0043006801B000610020007400EC006D0020007400681EA5007900200070006800691EBF00750020006D1EDB00690020006C006900EA006E0020006B1EBF007400200050004F002E")
    Case 1: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020006B00681EDF00690020006300681EA100790020011101B01EE300630020006300F4006E0067002000631EE500200068006F1EB700630020006C1ED7006900200050006F007700650072005300680065006C006C002E")
    Case 2: NativeFailureText = DecodeUnicodeHex("011000E3002000681EE7007900200074007201B01EDB00630020006B006800690020006C01B00075002E")
    Case 10: NativeFailureText = DecodeUnicodeHex("004C1ED700690020007800E100630020006D0069006E0068002000700068006900EA006E00200053006D0069006C006500200042004F002E")
    Case 11: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020007400EC006D0020011101B01EE30063002000631EED0061002000731ED50020004C0069007300740020004F006600200052006500630065006900760069006E0067002E")
    Case 12: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020007400680061006F0020007400E100630020011101B01EE300630020006E00FA007400200054006800EA006D002E")
    Case 13: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020006D1EDF0020011101B01EE3006300200052006500630065006900760069006E00670020004800650061006400650072002E")
    Case 14: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020006300681ECD006E0020011101B01EE300630020004300F300200050004F002E")
    Case 15: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020007400EC006D0020006B00691EBF006D0020011101B01EE300630020006E006800E0002000630075006E0067002000631EA50070002E")
    Case 16: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020006300681ECD006E00200068006F1EB700630020007800E100630020006D0069006E00680020011101B01EE300630020006E006800E0002000630075006E0067002000631EA50070002E")
    Case 17: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020011100691EC1006E0020011101B01EE3006300200074006800F4006E0067002000740069006E002001111EA7007500200070006800691EBF0075002E")
    Case 18: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020007800E10063002001111ECB006E00680020011101B01EE300630020006E00FA00740020004C01B00075002E")
    Case 20: NativeFailureText = DecodeUnicodeHex("004C1ED700690020006B006800690020006C01B00075002001111EA7007500200070006800691EBF0075003B0020006300F30020007400681EC30020011100E3002000741EA1006F0020006300681EE9006E0067002000741EEB002E")
    Case 21: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020006D1EDF0020011101B01EE3006300200052006500630065006900760069006E00670020004900740065006D0073002E")
    Case 22: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020007400EC006D0020006B00691EBF006D0020011101B01EE30063002000731ED100200050004F002E")
    Case 23: NativeFailureText = DecodeUnicodeHex("004B006800F4006E00670020006300681ECD006E0020011101B01EE300630020006400F2006E006700200050004F002000740072006F006E006700200053006D0069006C006500200042004F002E")
    Case 24: NativeFailureText = DecodeUnicodeHex("0043006801B0006100200068006F00E0006E002000741EA500740020006B00691EC3006D00200074007200610020006800E0006E00670020006800F30061002E")
    Case Else: NativeFailureText = DecodeUnicodeHex("004C1ED700690020006300F4006E0067002000631EE50020011100691EC100750020006B006800691EC3006E00200053006D0069006C006500200042004F002E")
    End Select
    NativeFailureText = NativeFailureText & " [" & CStr(rc) & "]"
End Function

' Native Smile performs the save under its own logged-in user. No direct SQL mutation.
Public Function NativeReceive(ByVal po As Long, ByVal hotel As String, ByVal vendor As String, ByVal originalDate As String, ByVal vendorGlyph As String, ByVal vdate As String, ByVal idate As String, ByVal descGlyph As String, ByVal seri As String, ByVal invoice As String, ByVal items As Collection, Optional ByVal allowExisting As Boolean = False) As String
    Dim cn As Object, rs As Object, lookup As Object, item As Object, code As String, q As String
    Dim processes As Object, proc As Object, nativePid As Long, fs As Object, sh As Object, ps As String, script As String, rc As Long
    Dim qty As Variant, price As Variant, voucher As String, seq As String, why As String
    Dim beforeHeaders As Object, newHeaders As Object, newLinked As Object, rowData As Variant, key As Variant, candidate As String, scanned As Long
    On Error GoTo Failed
    If po <= 0 Or Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 1140, , "Invalid PO/hotel."
    If Len(vendor) < 1 Or Len(vendor) > 9 Or vendor Like "*[!0-9]*" Then Err.Raise vbObjectError + 1140, , "Invalid vendor."
    If Not SQLSessionOpen() Or StrComp(SessionHotel(), hotel, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 1140, , "Connect to correct hotel."
    Set cn = CurrentSQLConnection()
    RequirePOHotel cn, po, hotel
    If Not allowExisting Then NoReceiptHistory cn, po
    Set rs = ReadPOHeader(cn, po)
    If rs.EOF Then Err.Raise vbObjectError + 1140, , "PO missing."
    If Trim$(RcvField(rs, "VendorCode")) <> vendor Or Not NameCandidate(vendorGlyph, RcvField(rs, "VendorName")) Or RcvField(rs, "PODate") <> originalDate Then Err.Raise vbObjectError + 1140, , "Vendor/date mismatch."
    vendorGlyph = RcvField(rs, "VendorName")
    rs.Close: Set rs = Nothing
    Set lookup = CreateObject("Scripting.Dictionary")
    For Each item In items
        code = Trim$(CStr(item("code")))
        If Len(code) = 0 Or lookup.Exists(code) Then Err.Raise vbObjectError + 1140, , "Item mapping is ambiguous."
        lookup.Add code, item
    Next item
    If lookup.Count = 0 Then Err.Raise vbObjectError + 1140, , "No items."
    Set rs = ReadPOLines(cn, po)
    Do Until rs.EOF
        code = Trim$(RcvField(rs, "itemCode"))
        If Not lookup.Exists(code) Then Err.Raise vbObjectError + 1140, , "PO lines changed."
        Set item = lookup.Item(code)
        If StrComp(RcvField(rs, "HotelID"), hotel, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 1140, , "PO line hotel mismatch."
        If IsNull(rs.Fields("ReceivedQty").Value) Or IsNull(rs.Fields("Qty").Value) Or IsNull(rs.Fields("Price").Value) Then Err.Raise vbObjectError + 1140, , "PO quantity unknown."
        If Not ParsePlanDecimal(CStr(item("qty")), qty) Or Not ParsePlanDecimal(CStr(item("price")), price) Then Err.Raise vbObjectError + 1140, , "Invalid quantity/price."
        If Not allowExisting Then
            If CDec(rs.Fields("ReceivedQty").Value) <> 0 Then Err.Raise vbObjectError + 1140, , "PO already received; use explicit existing-PO test."
        End If
        If CDec(rs.Fields("Qty").Value) <> qty Or CDec(rs.Fields("Price").Value) <> price Then Err.Raise vbObjectError + 1140, , "Native bridge supports unedited PO quantity and price only."
        lookup.Remove code
        rs.MoveNext
    Loop
    rs.Close: Set rs = Nothing
    If lookup.Count <> 0 Then Err.Raise vbObjectError + 1140, , "Missing PO lines."
    Set processes = GetObject("winmgmts:\\.\root\cimv2").ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name='SMILEACC.exe'")
    If processes.Count <> 1 Then Err.Raise vbObjectError + 1140, , "Open exactly one original Smile BO and sign in."
    For Each proc In processes
        nativePid = CLng(proc.ProcessId)
    Next proc
    q = "SELECT COUNT(*) AS n FROM sys.dm_exec_sessions WHERE is_user_process=1 AND database_id=DB_ID() AND host_process_id=" & CStr(nativePid) & " AND UPPER(host_name)=UPPER(" & SQuote(Environ$("COMPUTERNAME")) & ")"
    Set rs = cn.Execute(q)
    If rs.EOF Then Err.Raise vbObjectError + 1140, , "Cannot verify native SQL session."
    If CDec(rs.Fields("n").Value) < 1 Then Err.Raise vbObjectError + 1140, , "Native Smile SQL session not visible on AMACC. Check same server and DBA session visibility."
    rs.Close: Set rs = Nothing
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set sh = CreateObject("WScript.Shell")
    ps = Environ$("SystemRoot") & "\System32\WindowsPowerShell\v1.0\powershell.exe"
    script = fs.BuildPath(App.Path, "tools\native_receiving_bridge.ps1")
    If Not fs.FileExists(script) Then Err.Raise vbObjectError + 1140, , "Missing native bridge. Pull source."
    If Not allowExisting Then NoReceiptHistory cn, po
    ' Snapshot existing identities so an old receipt can never be reported as new.
    Set beforeHeaders = HeaderIdentities(cn, hotel, vendor)
    rc = sh.Run(NQuote(ps) & " -NoLogo -NoProfile -File " & NQuote(script) & " -NativePid " & CStr(nativePid) & " -PO " & CStr(po) & " -Hotel " & hotel & " -Vendor " & vendor & " -VendorHex " & NativeHex(vendorGlyph) & " -VDate " & vdate & " -IDate " & idate & " -DescHex " & NativeHex(descGlyph) & " -SeriHex " & NativeHex(seri) & " -InvoiceHex " & NativeHex(invoice), 1, True)
    ' A bridge exit code never proves a save. Compare with the before snapshot.
    Set newHeaders = CreateObject("Scripting.Dictionary")
    Set newLinked = CreateObject("Scripting.Dictionary")
    q = "SELECT TOP 20001 CONVERT(varchar(20),h.VSeq) AS SeqText,h.VNo,h.VDate,h.VDesc,CASE WHEN EXISTS(SELECT 1 FROM dbo.tmpReceivingDetail d WHERE d.CheckNo=h.VSeq AND d.HotelID=h.HotelID AND d.IPONo=" & CStr(po) & ") THEN 1 ELSE 0 END AS LinkedPO FROM dbo.tmpReceivingHeader h WHERE h.HotelID=" & SQuote(hotel) & " AND h.VendorCode=" & vendor
    Set rs = cn.Execute(q)
    Do Until rs.EOF
        scanned = scanned + 1
        If scanned > 20000 Then Err.Raise vbObjectError + 1140, , "Too many vouchers to verify; inspect Smile."
        candidate = RcvField(rs, "SeqText")
        If Not beforeHeaders.Exists(candidate) Then
            If newHeaders.Exists(candidate) Then Err.Raise vbObjectError + 1140, , "Ambiguous new voucher identity."
            rowData = Array(RcvField(rs, "VNo"), RcvField(rs, "VDate"), RcvField(rs, "VDesc"))
            newHeaders.Add candidate, rowData
            If RcvField(rs, "LinkedPO") = "1" Then newLinked.Add candidate, rowData
        End If
        rs.MoveNext
    Loop
    rs.Close: Set rs = Nothing
    If newLinked.Count = 0 Then
        If newHeaders.Count = 1 Then
            For Each key In newHeaders.Keys
                rowData = newHeaders.Item(key)
                If CStr(rowData(1)) = vdate And StrComp(CStr(rowData(2)), descGlyph, vbBinaryCompare) = 0 Then
                    NativeReceive = "New header candidate: " & CStr(rowData(0)) & " (VSeq " & CStr(key) & "). PO not linked. Check original Smile and delete only this test voucher if confirmed."
                    Exit Function
                End If
            Next key
        End If
        NativeReceive = DecodeUnicodeHex("0043006801B000610020007800E100630020006D0069006E00680020011101B01EE3006300200070006800691EBF00750020006D1EDB0069002E") & vbCrLf & NativeFailureText(rc)
        If rc >= 20 Or rc = 0 Then NativeReceive = NativeReceive & vbCrLf & DecodeUnicodeHex("004B00691EC3006D002000740072006100200053006D0069006C0065002000671ED1006300200074007201B01EDB00630020006B006800690020007400681EED0020006C1EA10069002E")
        Exit Function
    End If
    If newLinked.Count <> 1 Or newHeaders.Count <> 1 Then
        NativeReceive = "Multiple new vouchers detected. Inspect original Smile; no unique result accepted."
        Exit Function
    End If
    For Each key In newLinked.Keys
        seq = CStr(key): rowData = newLinked.Item(key)
    Next key
    voucher = CStr(rowData(0))
    If CStr(rowData(1)) <> vdate Or StrComp(CStr(rowData(2)), descGlyph, vbBinaryCompare) <> 0 Then
        NativeReceive = "New linked voucher candidate: " & voucher & ". Header mismatch. Review original Smile."
        Exit Function
    End If
    If Len(seq) < 1 Or Len(seq) > 19 Or seq Like "*[!0-9]*" Then Err.Raise vbObjectError + 1140, , "Invalid voucher sequence."
    Set lookup = CreateObject("Scripting.Dictionary")
    For Each item In items
        lookup.Add Trim$(CStr(item("code"))), item
    Next item
    Set rs = cn.Execute("SELECT IVCode,TrnQty,UPrice,IPONo,HotelID FROM dbo.tmpReceivingDetail WHERE CheckNo=" & seq)
    Do Until rs.EOF
        code = Trim$(RcvField(rs, "IVCode"))
        If Not lookup.Exists(code) Then GoTo Review
        Set item = lookup.Item(code)
        If RcvField(rs, "IPONo") <> CStr(po) Or StrComp(RcvField(rs, "HotelID"), hotel, vbTextCompare) <> 0 Then GoTo Review
        If IsNull(rs.Fields("TrnQty").Value) Or IsNull(rs.Fields("UPrice").Value) Then GoTo Review
        If Not ParsePlanDecimal(CStr(item("qty")), qty) Or Not ParsePlanDecimal(CStr(item("price")), price) Then GoTo Review
        If CDec(rs.Fields("TrnQty").Value) <> qty Or CDec(rs.Fields("UPrice").Value) <> price Then GoTo Review
        lookup.Remove code
        rs.MoveNext
    Loop
    If lookup.Count <> 0 Then GoTo Review
    rs.Close
    NativeReceive = "New linked voucher candidate " & voucher & " | PO " & CStr(po) & vbCrLf & "SQL matches date, description, item codes, quantities and prices. Confirm ownership and invoice, warehouse, unit and tax in original Smile; no posting performed by this bridge."
    Exit Function
Review:
    rs.Close
    NativeReceive = "New voucher candidate: " & voucher & ". SQL comparison incomplete or mismatch. Review original Smile; do not retry."
    Exit Function
Failed:
    why = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 1140, , why & " Check original Smile before retrying."
End Function
