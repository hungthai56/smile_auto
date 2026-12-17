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

' Native Smile performs the save under its own logged-in user. No direct SQL mutation.
Public Function NativeReceive(ByVal po As Long, ByVal hotel As String, ByVal vendor As String, ByVal originalDate As String, ByVal vendorGlyph As String, ByVal vdate As String, ByVal idate As String, ByVal descGlyph As String, ByVal seri As String, ByVal invoice As String, ByVal items As Collection) As String
    Dim cn As Object, rs As Object, lookup As Object, item As Object, code As String, q As String
    Dim processes As Object, proc As Object, nativePid As Long, fs As Object, sh As Object, ps As String, script As String, rc As Long
    Dim qty As Variant, price As Variant, voucher As String, seq As String, why As String
    On Error GoTo Failed
    If po <= 0 Or Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 1140, , "Invalid PO/hotel."
    If Len(vendor) < 1 Or Len(vendor) > 9 Or vendor Like "*[!0-9]*" Then Err.Raise vbObjectError + 1140, , "Invalid vendor."
    If Not SQLSessionOpen() Or StrComp(SessionHotel(), hotel, vbTextCompare) <> 0 Then Err.Raise vbObjectError + 1140, , "Connect to correct hotel."
    Set cn = CurrentSQLConnection()
    RequirePOHotel cn, po, hotel
    NoReceiptHistory cn, po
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
        If CDec(rs.Fields("ReceivedQty").Value) <> 0 Or CDec(rs.Fields("Qty").Value) <> qty Or CDec(rs.Fields("Price").Value) <> price Then Err.Raise vbObjectError + 1140, , "Native bridge supports full unedited PO quantity and price only."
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
    NoReceiptHistory cn, po
    rc = sh.Run(NQuote(ps) & " -NoLogo -NoProfile -File " & NQuote(script) & " -NativePid " & CStr(nativePid) & " -PO " & CStr(po) & " -Hotel " & hotel & " -Vendor " & vendor & " -VendorHex " & NativeHex(vendorGlyph) & " -VDate " & vdate & " -IDate " & idate & " -DescHex " & NativeHex(descGlyph) & " -SeriHex " & NativeHex(seri) & " -InvoiceHex " & NativeHex(invoice), 1, True)
    ' A bridge exit code never proves a save. Check SQL.
    q = "SELECT TOP 2 CONVERT(varchar(20),h.VSeq) AS SeqText,h.VNo,h.VDate,h.VDesc FROM dbo.tmpReceivingHeader h WHERE h.HotelID=" & SQuote(hotel) & " AND h.VendorCode=" & vendor & " AND EXISTS(SELECT 1 FROM dbo.tmpReceivingDetail d WHERE d.CheckNo=h.VSeq AND d.HotelID=h.HotelID AND d.IPONo=" & CStr(po) & ")"
    Set rs = cn.Execute(q)
    If rs.EOF Then
        rs.Close
        NativeReceive = "No linked voucher found. Check original Smile before retrying. Bridge code: " & CStr(rc)
        Exit Function
    End If
    voucher = RcvField(rs, "VNo"): seq = RcvField(rs, "SeqText")
    If RcvField(rs, "VDate") <> vdate Or StrComp(RcvField(rs, "VDesc"), descGlyph, vbBinaryCompare) <> 0 Then GoTo Review
    rs.MoveNext
    If Not rs.EOF Then GoTo Review
    rs.Close: Set rs = Nothing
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
    NativeReceive = "Voucher " & voucher & " | PO " & CStr(po) & vbCrLf & "SQL matches date, description, item codes, quantities and prices. Check invoice, warehouse, unit and tax in original Smile."
    Exit Function
Review:
    rs.Close
    NativeReceive = "Voucher found: " & voucher & ". SQL comparison incomplete or mismatch. Review original Smile; do not retry."
    Exit Function
Failed:
    why = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    On Error GoTo 0
    Err.Raise vbObjectError + 1140, , why & " Check original Smile before retrying."
End Function
