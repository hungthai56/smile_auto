Attribute VB_Name = "modLocalReceiptTrial"
Option Explicit

' A real local-only SQL persistence experiment, not native PO receiving.
' Copies the exact unposted native receipt for an existing PO; uses a test
' identity/number and does not change PO counters, inventory, AP or GL.
Private Function TrialText(ByVal value As String) As String
    TrialText = "N'" & Replace(value, "'", "''") & "'"
End Function

Private Function TrialDate(ByVal value As Date) As String
    TrialDate = "CONVERT(date,'" & Format$(value, "yyyymmdd") & "',112)"
End Function

Public Sub RequireLocalTrialServer(ByVal cn As Object)
    Dim rs As Object, machine As String, instance As String, db As String
    Set rs = cn.Execute("SELECT CONVERT(nvarchar(128),SERVERPROPERTY('MachineName')) AS Machine,CONVERT(nvarchar(128),SERVERPROPERTY('InstanceName')) AS Inst,DB_NAME() AS Db,CONVERT(int,SERVERPROPERTY('IsClustered')) AS Clustered")
    If rs.EOF Then Err.Raise vbObjectError + 1150, , "Cannot verify SQL host."
    machine = RcvField(rs, "Machine"): instance = RcvField(rs, "Inst"): db = RcvField(rs, "Db")
    If StrComp(machine, Environ$("COMPUTERNAME"), vbTextCompare) <> 0 Or StrComp(instance, "SQLEXPRESS", vbTextCompare) <> 0 Or StrComp(db, "SMILE_BO", vbTextCompare) <> 0 Or RcvField(rs, "Clustered") <> "0" Then
        rs.Close
        Err.Raise vbObjectError + 1150, , "Blocked: use SmileLocal pointing to this PC's SQLEXPRESS / SMILE_BO."
    End If
    rs.Close
End Sub

Private Function TrialNumber(ByVal value As String, ByVal positive As Boolean) As String
    Dim n As Variant
    value = Trim$(value)
    If Not ParsePlanDecimal(value, n) Then Err.Raise vbObjectError + 1150, , "Invalid exact decimal."
    If n < 0 Or (positive And n = 0) Then Err.Raise vbObjectError + 1150, , "Invalid trial quantity/price."
    TrialNumber = Replace(CStr(n), ",", ".")
    If TrialNumber Like "*[!0-9.]*" Then Err.Raise vbObjectError + 1150, , "Invalid numeric representation."
End Function

Public Function SaveLocalReceiptTrial(ByVal po As Long, ByVal hotel As String, ByVal vendor As String, ByVal orderDate As String, ByVal vendorGlyph As String, ByVal vdate As Date, ByVal invoiceDate As Date, ByVal description As String, ByVal seri As String, ByVal invoice As String, ByVal items As Collection) As String
    Dim cn As Object, rs As Object, q As String, item As Object, code As String, sid As String, qty As String, price As String
    Dim voucher As String, seq As String, rowCount As String, why As String, dispatched As Boolean
    On Error GoTo Failed
    If po <= 0 Or Not ValidHotelCode(hotel) Then Err.Raise vbObjectError + 1150, , "Invalid PO context."
    If Len(vendor) < 1 Or Len(vendor) > 9 Or vendor Like "*[!0-9]*" Then Err.Raise vbObjectError + 1150, , "Invalid vendor."
    If Not SQLSessionOpen() Then Err.Raise vbObjectError + 1150, , "Connect SmileLocal first."
    If SessionDSN() <> "SmileLocal" Or SessionHotel() <> hotel Then Err.Raise vbObjectError + 1150, , "Local session / hotel mismatch."
    If Len(description) > 250 Or Len(seri) > 20 Or Len(invoice) > 30 Then Err.Raise vbObjectError + 1150, , "Text length exceeds trial limit."
    If items Is Nothing Then Err.Raise vbObjectError + 1150, , "No item mapping."
    If items.Count < 1 Or items.Count > 100 Then Err.Raise vbObjectError + 1150, , "Invalid item count."
    Set cn = CurrentSQLConnection()
    RequireLocalTrialServer cn
    RequirePOHotel cn, po, hotel
    Set rs = ReadPOHeader(cn, po)
    If rs.EOF Then Err.Raise vbObjectError + 1150, , "PO missing."
    If Not NameCandidate(vendorGlyph, RcvField(rs, "VendorName")) Then Err.Raise vbObjectError + 1150, , "Vendor mismatch."
    rs.Close: Set rs = Nothing
    q = "DECLARE @machine nvarchar(128)=" & TrialText(Environ$("COMPUTERNAME")) & ",@po int=" & CStr(po) & ",@hotel varchar(30)=" & TrialText(hotel) & ",@vendor int=" & vendor & ";" & vbCrLf
    q = q & "DECLARE @vd date=" & TrialDate(vdate) & ",@id date=" & TrialDate(invoiceDate) & ",@orderDate date=" & TrialDate(ReceivingDate(orderDate)) & ";" & vbCrLf
    q = q & "DECLARE @desc nvarchar(250)=" & TrialText(description) & ",@seri nvarchar(20)=" & TrialText(seri) & ",@invoice nvarchar(30)=" & TrialText(invoice) & ";" & vbCrLf
    q = q & "DECLARE @wanted TABLE(subid int PRIMARY KEY,code varchar(20),qty decimal(18,5),price decimal(18,5));" & vbCrLf
    For Each item In items
        code = Trim$(CStr(item("code"))): sid = Trim$(CStr(item("lineid")))
        If Len(code) < 1 Or Len(code) > 20 Or Len(sid) < 1 Or Len(sid) > 10 Or sid Like "*[!0-9]*" Then Err.Raise vbObjectError + 1150, , "Unique PO item mapping required."
        If CLng(sid) <= 0 Then Err.Raise vbObjectError + 1150, , "Invalid PO line."
        qty = TrialNumber(CStr(item("qty")), True): price = TrialNumber(CStr(item("price")), False)
        q = q & "INSERT INTO @wanted VALUES(" & CStr(CLng(sid)) & "," & TrialText(code) & "," & qty & "," & price & ");" & vbCrLf
    Next item
    q = q & "IF @@TRANCOUNT<>0 THROW 51000,'Existing transaction; reconnect before trial.',1;" & vbCrLf
    q = q & "SET NOCOUNT ON; SET XACT_ABORT ON; SET LOCK_TIMEOUT 10000;" & vbCrLf
    q = q & "BEGIN TRY" & vbCrLf
    q = q & "BEGIN TRANSACTION;" & vbCrLf
    q = q & "IF DB_NAME()<>N'SMILE_BO' OR UPPER(ISNULL(CONVERT(nvarchar(128),SERVERPROPERTY('MachineName')),N''))<>UPPER(@machine) OR UPPER(ISNULL(CONVERT(nvarchar(128),SERVERPROPERTY('InstanceName')),N''))<>N'SQLEXPRESS' OR ISNULL(CONVERT(int,SERVERPROPERTY('IsClustered')),1)<>0 THROW 51001,'Not the local SQLEXPRESS instance.',1;" & vbCrLf
    q = q & "IF ISNULL(HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','VIEW DEFINITION'),0)<>1 THROW 51023,'Local metadata visibility required.',1;" & vbCrLf
    q = q & "IF EXISTS (SELECT 1 FROM sys.triggers WHERE is_disabled=0 AND parent_id IN (OBJECT_ID('dbo.tmpReceivingHeader'),OBJECT_ID('dbo.tmpReceivingDetail'),OBJECT_ID('dbo.ReceivingInvoice'))) THROW 51002,'Enabled receipt-table trigger: inspect before trial.',1;" & vbCrLf
    q = q & "IF EXISTS (SELECT 1 FROM dbo.tmpReceivingHeader h JOIN dbo.tmpReceivingDetail d ON d.CheckNo=h.VSeq WHERE h.HotelID=@hotel AND h.VNo LIKE 'LT-%' AND h.PUser='TST' AND d.IPONo=@po AND d.HotelID=@hotel) THROW 51024,'Existing local trial for this PO. Delete it in the trial list first.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.tmpPO WITH(UPDLOCK,HOLDLOCK) WHERE POID=@po)=0 OR (SELECT COUNT(*) FROM dbo.tmpPO WHERE POID=@po)<>1 THROW 51003,'PO missing or ambiguous.',1;" & vbCrLf
    q = q & "IF NOT EXISTS(SELECT 1 FROM dbo.tmpPO WHERE POID=@po AND HotelID=@hotel AND VendorCode=@vendor AND CONVERT(date,PODate)=@orderDate) THROW 51004,'PO context mismatch.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM @wanted)=0 OR (SELECT COUNT(*) FROM dbo.tmpPODtl WHERE POID=@po AND HotelID=@hotel)<>(SELECT COUNT(*) FROM @wanted) THROW 51005,'Incomplete PO mapping.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM @wanted w WHERE (SELECT COUNT(*) FROM dbo.tmpPODtl p WHERE p.POID=@po AND p.HotelID=@hotel AND p.subID=w.subid AND RTRIM(p.itemCode)=w.code AND p.Vendor=@vendor AND p.Qty=w.qty AND p.Price=w.price)<>1) THROW 51006,'First trial requires original PO quantities/prices.',1;" & vbCrLf
    q = q & "DECLARE @templates TABLE(seq bigint PRIMARY KEY);" & vbCrLf
    q = q & "INSERT INTO @templates SELECT h.VSeq FROM dbo.tmpReceivingHeader h WITH(UPDLOCK,HOLDLOCK) WHERE h.HotelID=@hotel AND h.VendorCode=@vendor AND h.ReceivedNonePO=0 AND h.VNo NOT LIKE 'LT-%' AND EXISTS(SELECT 1 FROM dbo.tmpReceivingDetail d WHERE d.CheckNo=h.VSeq AND d.IPONo=@po AND d.HotelID=@hotel);" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM @templates)<>1 THROW 51007,'Need one existing native temporary receipt for this PO.',1;" & vbCrLf
    q = q & "DECLARE @oldSeq bigint=(SELECT seq FROM @templates), @newSeq bigint, @newNo varchar(20)='LT-'+LEFT(REPLACE(CONVERT(varchar(36),NEWID()),'-',''),16);" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM dbo.ReceivingHeader WHERE VSeq=@oldSeq) OR (SELECT COUNT(*) FROM dbo.tmpReceivingHeader WHERE VSeq=@oldSeq)<>1 THROW 51008,'Template header identity not unique to temporary table.',1;" & vbCrLf
    q = q & "IF NOT EXISTS(SELECT 1 FROM dbo.tmpReceivingHeader WHERE VSeq=@oldSeq AND VPeriod=YEAR(@vd)*100+MONTH(@vd)) THROW 51009,'Use the same accounting period as the template.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE CheckNo=@oldSeq)<>(SELECT COUNT(*) FROM @wanted) THROW 51010,'Template contains other or missing lines.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM @wanted w WHERE (SELECT COUNT(*) FROM dbo.tmpReceivingDetail d WHERE d.CheckNo=@oldSeq AND d.HotelID=@hotel AND d.IPONo=@po AND d.podtlID=w.subid AND RTRIM(d.IVCode)=w.code AND d.TrnQty=w.qty AND d.UPrice=w.price)<>1) THROW 51011,'Template line or amount differs.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.ReceivingInvoice WHERE VSeq=@oldSeq)<>1 OR NOT EXISTS(SELECT 1 FROM dbo.ReceivingInvoice i JOIN dbo.tmpReceivingHeader h ON h.VSeq=i.VSeq AND h.VNo=i.VNo AND h.VPeriod=i.VPeriod AND h.HotelID=i.HotelID WHERE i.VSeq=@oldSeq AND i.HotelID=@hotel) THROW 51012,'Need one linked invoice template.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM dbo.tmpReceivingHeader WHERE VNo=@newNo) OR EXISTS(SELECT 1 FROM dbo.ReceivingHeader WHERE VNo=@newNo) THROW 51013,'Trial voucher number collision.',1;" & vbCrLf
    q = q & "DECLARE @ids TABLE(id bigint); DECLARE @detailIds TABLE(id bigint);" & vbCrLf
    q = q & "INSERT INTO dbo.tmpReceivingHeader ([VNo],[InvoiceSeri],[InvoiceNumber],[VDesc],[VDate],[VPeriod],[PDate],[PUser],[VStatus],[Status],[VendorCode],[VendorName],[ReceiveBy],[VRef],[VType],[ReceivedNonePO],[NonAP],[PAccNo],[PDeptCode],[Sts1],[Sts2],[Sts3],[Sts4],[InvoiceType],[InvoiceForm],[HotelID],[subAmount],[SubAmountVN],[Discount],[Fee1],[Fee2],[Fee3],[Tax1Amount],[Tax2Amount],[Tax3Amount],[Tax4Amount],[Tax5Amount],"
    q = q & "[TotalAmount],[Tax1AmountVN],[Tax2AmountVN],[Tax3AmountVN],[Tax4AmountVN],[Tax5AmountVN],[TotalAmountVN]) OUTPUT INSERTED.VSeq INTO @ids(id) SELECT"
    q = q & " @newNo,@seri,@invoice,@desc,@vd,h.[VPeriod],GETDATE(),'TST',h.[VStatus],h.[Status],h.[VendorCode],h.[VendorName],h.[ReceiveBy],h.[VRef],h.[VType],h.[ReceivedNonePO],h.[NonAP],h.[PAccNo],h.[PDeptCode],h.[Sts1],h.[Sts2],h.[Sts3],h.[Sts4],h.[InvoiceType],h.[InvoiceForm],h.[HotelID],h.[subAmount],h.[SubAmountVN],h.[Discount],h.[Fee1],h.[Fee2],h.[Fee3],h.[Tax1Amount],h.[Tax2Amount],h.[Tax3Amount],h.[Tax4Amount],"
    q = q & "h.[Tax5Amount],h.[TotalAmount],h.[Tax1AmountVN],h.[Tax2AmountVN],h.[Tax3AmountVN],h.[Tax4AmountVN],h.[Tax5AmountVN],h.[TotalAmountVN] FROM dbo.tmpReceivingHeader h WHERE h.VSeq=@oldSeq AND h.HotelID=@hotel;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM @ids)<>1 THROW 51014,'Header insert count mismatch.',1;" & vbCrLf
    q = q & "SET @newSeq=(SELECT id FROM @ids);" & vbCrLf
    q = q & "IF @newSeq IS NULL OR @newSeq<=0 OR EXISTS(SELECT 1 FROM dbo.ReceivingHeader WHERE VSeq=@newSeq) THROW 51015,'Invalid or conflicting new header identity.',1;" & vbCrLf
    q = q & "INSERT INTO dbo.ReceivingInvoice ([VNo],[VPeriod],[InvoiceDate],[InvoiceDesc],[InvoiceName],[InvoiceCompany],[InvoiceAddress],[InvoiceTaxCode],[VSeq],[HotelID]) SELECT @newNo,i.[VPeriod],@id,i.[InvoiceDesc],i.[InvoiceName],i.[InvoiceCompany],i.[InvoiceAddress],i.[InvoiceTaxCode],@newSeq,i.[HotelID] FROM dbo.ReceivingInvoice i WHERE i.VSeq=@oldSeq AND i.HotelID=@hotel;" & vbCrLf
    q = q & "IF @@ROWCOUNT<>1 THROW 51016,'Invoice insert count mismatch.',1;" & vbCrLf
    q = q & "INSERT INTO dbo.tmpReceivingDetail ([ITrnDate],[Cashier],[ITrnCode],[ITrnSub],[IVCode],[TrnQty],[UPrice],[CheckNo],[subAmount],[UDiscount],[ImTaxRate],[SpecTaxRate],[Tax3Rate],[VATRate],[Tax5Rate],[ImTaxCode],[SpecTaxCode],[Tax3Code],[VATCode],[Tax5Code],[Ufee1],[Ufee2],[Ufee3],[Location],[IPRNo],[IPONo],[Department],[Status],[VType],[podtlID],[DisCount],[Fee1],[Fee2],[Fee3],[Tax1Amount],[Tax2Amount],[Tax3Amount],"
    q = q & "[Tax4Amount],[Tax5Amount],[TaTolAmount],[OrPrice],[SubAmountVN],[Tax1AmountVN],[Tax2AmountVN],[Tax3AmountVN],[Tax4AmountVN],[Tax5AmountVN],[TotalAmountVN],[ISubCode],[HotelID]) OUTPUT INSERTED.ITrnSeq INTO @detailIds(id) SELECT"
    q = q & " @vd,'TST',d.[ITrnCode],d.[ITrnSub],d.[IVCode],d.[TrnQty],d.[UPrice],@newSeq,d.[subAmount],d.[UDiscount],d.[ImTaxRate],d.[SpecTaxRate],d.[Tax3Rate],d.[VATRate],d.[Tax5Rate],d.[ImTaxCode],d.[SpecTaxCode],d.[Tax3Code],d.[VATCode],d.[Tax5Code],d.[Ufee1],d.[Ufee2],d.[Ufee3],d.[Location],d.[IPRNo],d.[IPONo],d.[Department],d.[Status],d.[VType],d.[podtlID],d.[DisCount],d.[Fee1],d.[Fee2],d.[Fee3],d.[Tax1Amount],"
    q = q & "d.[Tax2Amount],d.[Tax3Amount],d.[Tax4Amount],d.[Tax5Amount],d.[TaTolAmount],d.[OrPrice],d.[SubAmountVN],d.[Tax1AmountVN],d.[Tax2AmountVN],d.[Tax3AmountVN],d.[Tax4AmountVN],d.[Tax5AmountVN],d.[TotalAmountVN],d.[ISubCode],d.[HotelID] FROM dbo.tmpReceivingDetail d WHERE d.CheckNo=@oldSeq AND d.HotelID=@hotel;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM @detailIds)<>(SELECT COUNT(*) FROM @wanted) THROW 51017,'Detail insert count mismatch.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.tmpReceivingHeader WHERE VSeq=@newSeq AND HotelID=@hotel AND VNo=@newNo AND VendorCode=@vendor AND VDate=@vd AND PUser='TST' AND CONVERT(varbinary(max),CONVERT(nvarchar(250),VDesc))=CONVERT(varbinary(max),@desc) AND COALESCE(InvoiceSeri,'')=@seri AND COALESCE(InvoiceNumber,'')=@invoice)<>1 THROW 51018,'Header readback mismatch (including TCVN3).',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.ReceivingInvoice WHERE VSeq=@newSeq AND HotelID=@hotel AND VNo=@newNo AND InvoiceDate=@id)<>1 THROW 51019,'Invoice readback mismatch.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE CheckNo=@newSeq)<>(SELECT COUNT(*) FROM @wanted) THROW 51020,'Detail readback count mismatch.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM @wanted w WHERE (SELECT COUNT(*) FROM dbo.tmpReceivingDetail d WHERE d.CheckNo=@newSeq AND d.HotelID=@hotel AND d.IPONo=@po AND d.podtlID=w.subid AND RTRIM(d.IVCode)=w.code AND d.TrnQty=w.qty AND d.UPrice=w.price AND d.ITrnDate=@vd AND d.Cashier='TST')<>1) THROW 51021,'Detail readback mismatch.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM dbo.tmpReceivingHeader h CROSS JOIN (SELECT COALESCE(SUM([subAmount]),0) AS [subAmount],COALESCE(SUM([SubAmountVN]),0) AS [SubAmountVN],COALESCE(SUM([DisCount]),0) AS [Discount],COALESCE(SUM([Fee1]),0) AS [Fee1],COALESCE(SUM([Fee2]),0) AS [Fee2],COALESCE(SUM([Fee3]),0) AS [Fee3],COALESCE(SUM([Tax1Amount]),0) AS [Tax1Amount],COALESCE(SUM([Tax2Amount]),0) AS"
    q = q & " [Tax2Amount],COALESCE(SUM([Tax3Amount]),0) AS [Tax3Amount],COALESCE(SUM([Tax4Amount]),0) AS [Tax4Amount],COALESCE(SUM([Tax5Amount]),0) AS [Tax5Amount],COALESCE(SUM([TaTolAmount]),0) AS [TotalAmount],COALESCE(SUM([Tax1AmountVN]),0) AS [Tax1AmountVN],COALESCE(SUM([Tax2AmountVN]),0) AS [Tax2AmountVN],COALESCE(SUM([Tax3AmountVN]),0) AS [Tax3AmountVN],COALESCE(SUM([Tax4AmountVN]),0) AS"
    q = q & " [Tax4AmountVN],COALESCE(SUM([Tax5AmountVN]),0) AS [Tax5AmountVN],COALESCE(SUM([TotalAmountVN]),0) AS [TotalAmountVN] FROM dbo.tmpReceivingDetail WHERE CheckNo=@newSeq AND HotelID=@hotel) s WHERE h.VSeq=@newSeq AND (COALESCE(h.[subAmount],0)<>s.[subAmount] OR COALESCE(h.[SubAmountVN],0)<>s.[SubAmountVN] OR COALESCE(h.[Discount],0)<>s.[Discount] OR COALESCE(h.[Fee1],0)<>s.[Fee1] OR COALESCE(h.[Fee2],0)<>s.[Fee2] OR"
    q = q & " COALESCE(h.[Fee3],0)<>s.[Fee3] OR COALESCE(h.[Tax1Amount],0)<>s.[Tax1Amount] OR COALESCE(h.[Tax2Amount],0)<>s.[Tax2Amount] OR COALESCE(h.[Tax3Amount],0)<>s.[Tax3Amount] OR COALESCE(h.[Tax4Amount],0)<>s.[Tax4Amount] OR COALESCE(h.[Tax5Amount],0)<>s.[Tax5Amount] OR COALESCE(h.[TotalAmount],0)<>s.[TotalAmount] OR COALESCE(h.[Tax1AmountVN],0)<>s.[Tax1AmountVN] OR COALESCE(h.[Tax2AmountVN],0)<>s.[Tax2AmountVN] OR"
    q = q & " COALESCE(h.[Tax3AmountVN],0)<>s.[Tax3AmountVN] OR COALESCE(h.[Tax4AmountVN],0)<>s.[Tax4AmountVN] OR COALESCE(h.[Tax5AmountVN],0)<>s.[Tax5AmountVN] OR COALESCE(h.[TotalAmountVN],0)<>s.[TotalAmountVN])) THROW 51022,'Template header totals do not match detail totals.',1;" & vbCrLf
    q = q & "COMMIT TRANSACTION;" & vbCrLf
    q = q & "SELECT @newNo AS VoucherNo,CONVERT(varchar(20),@newSeq) AS SeqText,(SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE CheckNo=@newSeq AND HotelID=@hotel) AS Lines;" & vbCrLf
    q = q & "END TRY" & vbCrLf
    q = q & "BEGIN CATCH" & vbCrLf
    q = q & "IF XACT_STATE()<>0 ROLLBACK TRANSACTION;" & vbCrLf
    q = q & "THROW;" & vbCrLf
    q = q & "END CATCH;" & vbCrLf
    dispatched = True
    Set rs = cn.Execute(q)
    Do While Not rs Is Nothing
        If rs.State = 1 Then
            If rs.Fields.Count = 3 Then Exit Do
        End If
        Set rs = rs.NextRecordset
    Loop
    If rs Is Nothing Then Err.Raise vbObjectError + 1150, , "No SQL confirmation."
    If rs.EOF Then Err.Raise vbObjectError + 1150, , "No SQL confirmation."
    voucher = RcvField(rs, "VoucherNo"): seq = RcvField(rs, "SeqText"): rowCount = RcvField(rs, "Lines")
    rs.Close: Set rs = Nothing
    If Not ValidLocalTrialNumber(voucher) Or rowCount <> CStr(items.Count) Then Err.Raise vbObjectError + 1150, , "Unexpected SQL confirmation."
    ' A second SELECT after COMMIT confirms persistence, not just in-transaction results.
    Set rs = cn.Execute("SELECT COUNT(*) AS n FROM dbo.tmpReceivingHeader WHERE VSeq=" & LocalTrialSequence(seq) & " AND VNo=" & TrialText(voucher) & " AND HotelID=" & TrialText(hotel) & " AND PUser='TST' AND LEFT(VDesc,13)='[LOCAL TEST] '")
    If rs.EOF Then Err.Raise vbObjectError + 1150, , "Committed header readback unavailable."
    If RcvField(rs, "n") <> "1" Then Err.Raise vbObjectError + 1150, , "Committed header readback mismatch."
    rs.Close: Set rs = Nothing
    Set rs = cn.Execute("SELECT (SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE CheckNo=" & LocalTrialSequence(seq) & " AND HotelID=" & TrialText(hotel) & " AND Cashier='TST') AS Lines,(SELECT COUNT(*) FROM dbo.ReceivingInvoice WHERE VSeq=" & LocalTrialSequence(seq) & " AND HotelID=" & TrialText(hotel) & " AND VNo=" & TrialText(voucher) & ") AS Invoices")
    If rs.EOF Then Err.Raise vbObjectError + 1150, , "Committed details readback unavailable."
    If RcvField(rs, "Lines") <> rowCount Or RcvField(rs, "Invoices") <> "1" Then Err.Raise vbObjectError + 1150, , "Committed details readback mismatch."
    rs.Close: Set rs = Nothing
    SaveLocalReceiptTrial = "LOCAL SQL COMMITTED: " & voucher & " | VSeq " & seq & " | Lines " & rowCount & vbCrLf & "Verified after commit. PO counters unchanged. Delete via local trial list only; do not post."
    Exit Function
Failed:
    why = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If dispatched Then
        If Not cn Is Nothing Then cn.Execute "IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;"
        CloseSQLSession
        why = why & " | Verify local LT- records before retrying."
    End If
    On Error GoTo 0
    Err.Raise vbObjectError + 1150, , why
End Function


Public Function ValidLocalTrialNumber(ByVal voucher As String) As Boolean
    If Len(voucher) <> 19 Or Left$(voucher, 3) <> "LT-" Then Exit Function
    ValidLocalTrialNumber = Not (UCase$(Mid$(voucher, 4)) Like "*[!0-9A-F]*")
End Function

Private Function LocalTrialSequence(ByVal seq As String) As String
    If Len(seq) < 1 Or Len(seq) > 19 Or seq Like "*[!0-9]*" Or Left$(seq, 1) = "0" Then Err.Raise vbObjectError + 1151, , "Invalid trial sequence."
    If Len(seq) = 19 And StrComp(seq, "9223372036854775807", vbBinaryCompare) > 0 Then Err.Raise vbObjectError + 1151, , "Invalid trial sequence."
    LocalTrialSequence = seq
End Function

' Only remove synthetic LT- rows created by our own local persistence experiment.
' Never call the native reversal routines: they would decrement PO counters.
Public Function DeleteLocalReceiptTrial(ByVal hotel As String, ByVal seq As String, ByVal voucher As String) As String
    Dim cn As Object, rs As Object, q As String, why As String, dispatched As Boolean
    On Error GoTo Failed
    If Not ValidHotelCode(hotel) Or Not ValidLocalTrialNumber(voucher) Then Err.Raise vbObjectError + 1151, , "Invalid local trial selection."
    seq = LocalTrialSequence(seq)
    If Not SQLSessionOpen() Then Err.Raise vbObjectError + 1151, , "Connect SmileLocal."
    If SessionDSN() <> "SmileLocal" Or SessionHotel() <> hotel Then Err.Raise vbObjectError + 1151, , "Local session / hotel mismatch."
    Set cn = CurrentSQLConnection()
    RequireLocalTrialServer cn
    q = "DECLARE @seq bigint=" & seq & ",@hotel varchar(30)=" & TrialText(hotel) & ",@vno varchar(20)=" & TrialText(voucher) & ",@machine nvarchar(128)=" & TrialText(Environ$("COMPUTERNAME")) & ";" & vbCrLf
    q = q & "IF @@TRANCOUNT<>0 THROW 51100,'Unexpected transaction.',1;" & vbCrLf
    q = q & "SET NOCOUNT ON; SET XACT_ABORT ON; SET LOCK_TIMEOUT 10000;" & vbCrLf
    q = q & "BEGIN TRY BEGIN TRANSACTION;" & vbCrLf
    q = q & "IF DB_NAME()<>N'SMILE_BO' OR UPPER(ISNULL(CONVERT(nvarchar(128),SERVERPROPERTY('MachineName')),N''))<>UPPER(@machine) OR UPPER(ISNULL(CONVERT(nvarchar(128),SERVERPROPERTY('InstanceName')),N''))<>N'SQLEXPRESS' OR ISNULL(CONVERT(int,SERVERPROPERTY('IsClustered')),1)<>0 THROW 51101,'Not the local SQLEXPRESS instance.',1;" & vbCrLf
    q = q & "IF ISNULL(HAS_PERMS_BY_NAME(DB_NAME(),'DATABASE','VIEW DEFINITION'),0)<>1 THROW 51102,'Local metadata visibility required.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM sys.triggers WHERE is_disabled=0 AND parent_id IN (OBJECT_ID('dbo.tmpReceivingHeader'),OBJECT_ID('dbo.tmpReceivingDetail'),OBJECT_ID('dbo.ReceivingInvoice'))) THROW 51103,'Enabled receipt trigger; restore backup instead.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM sys.foreign_keys WHERE delete_referential_action<>0 AND referenced_object_id IN (OBJECT_ID('dbo.tmpReceivingHeader'),OBJECT_ID('dbo.tmpReceivingDetail'),OBJECT_ID('dbo.ReceivingInvoice'))) THROW 51104,'Cascade action exists; restore backup instead.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.tmpReceivingHeader WITH(UPDLOCK,HOLDLOCK) WHERE VSeq=@seq)<>1 OR (SELECT COUNT(*) FROM dbo.tmpReceivingHeader WHERE VSeq=@seq AND HotelID=@hotel AND VNo=@vno AND PUser='TST' AND LEFT(VDesc,13)='[LOCAL TEST] ')<>1 THROW 51105,'Not a uniquely marked local trial.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM dbo.ReceivingHeader WITH(UPDLOCK,HOLDLOCK) WHERE VSeq=@seq OR VNo=@vno) OR EXISTS(SELECT 1 FROM dbo.ReceivingDetail WITH(UPDLOCK,HOLDLOCK) WHERE CheckNo=@seq) THROW 51106,'Official receipt conflict; deletion blocked.',1;" & vbCrLf
    q = q & "DECLARE @n int=(SELECT COUNT(*) FROM dbo.tmpReceivingDetail WITH(UPDLOCK,HOLDLOCK) WHERE CheckNo=@seq);" & vbCrLf
    q = q & "IF @n<1 OR @n>100 OR (SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE CheckNo=@seq AND HotelID=@hotel AND Cashier='TST')<>@n THROW 51107,'Mixed or missing trial details.',1;" & vbCrLf
    q = q & "IF (SELECT COUNT(*) FROM dbo.ReceivingInvoice WITH(UPDLOCK,HOLDLOCK) WHERE VSeq=@seq)<>1 OR (SELECT COUNT(*) FROM dbo.ReceivingInvoice WHERE VSeq=@seq AND HotelID=@hotel AND VNo=@vno)<>1 THROW 51108,'Invoice scope mismatch.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM dbo.RCVCheck WITH(UPDLOCK,HOLDLOCK) WHERE VNo=@vno) THROW 51109,'Receipt check exists; deletion blocked.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM dbo.InvTrnInfo i WITH(UPDLOCK,HOLDLOCK) JOIN dbo.tmpReceivingDetail d ON i.ITrnSeq=d.ITrnSeq WHERE d.CheckNo=@seq AND i.TrnType='R') THROW 51110,'Receipt transaction info exists; deletion blocked.',1;" & vbCrLf
    q = q & "DELETE FROM dbo.tmpReceivingDetail WHERE CheckNo=@seq AND HotelID=@hotel AND Cashier='TST'; IF @@ROWCOUNT<>@n THROW 51111,'Detail deletion count mismatch.',1;" & vbCrLf
    q = q & "DELETE FROM dbo.ReceivingInvoice WHERE VSeq=@seq AND HotelID=@hotel AND VNo=@vno; IF @@ROWCOUNT<>1 THROW 51112,'Invoice deletion count mismatch.',1;" & vbCrLf
    q = q & "DELETE FROM dbo.tmpReceivingHeader WHERE VSeq=@seq AND HotelID=@hotel AND VNo=@vno AND PUser='TST' AND LEFT(VDesc,13)='[LOCAL TEST] '; IF @@ROWCOUNT<>1 THROW 51113,'Header deletion count mismatch.',1;" & vbCrLf
    q = q & "IF EXISTS(SELECT 1 FROM dbo.tmpReceivingHeader WHERE VSeq=@seq) OR EXISTS(SELECT 1 FROM dbo.tmpReceivingDetail WHERE CheckNo=@seq) OR EXISTS(SELECT 1 FROM dbo.ReceivingInvoice WHERE VSeq=@seq) THROW 51114,'Trial remains; rolling back.',1;" & vbCrLf
    q = q & "COMMIT TRANSACTION; SELECT @vno AS DeletedVoucher;" & vbCrLf
    q = q & "END TRY BEGIN CATCH IF XACT_STATE()<>0 ROLLBACK TRANSACTION; THROW; END CATCH;" & vbCrLf
    dispatched = True
    Set rs = cn.Execute(q)
    Do While Not rs Is Nothing
        If rs.State = 1 Then
            If rs.Fields.Count = 1 Then Exit Do
        End If
        Set rs = rs.NextRecordset
    Loop
    If rs Is Nothing Then Err.Raise vbObjectError + 1151, , "No deletion confirmation."
    If rs.EOF Then Err.Raise vbObjectError + 1151, , "No deletion confirmation."
    If RcvField(rs, "DeletedVoucher") <> voucher Then Err.Raise vbObjectError + 1151, , "Deletion confirmation mismatch."
    rs.Close: Set rs = Nothing
    Set rs = cn.Execute("SELECT (SELECT COUNT(*) FROM dbo.tmpReceivingHeader WHERE VSeq=" & seq & ")+(SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE CheckNo=" & seq & ")+(SELECT COUNT(*) FROM dbo.ReceivingInvoice WHERE VSeq=" & seq & ") AS n")
    If rs.EOF Then Err.Raise vbObjectError + 1151, , "Deletion readback unavailable."
    If RcvField(rs, "n") <> "0" Then Err.Raise vbObjectError + 1151, , "Deletion readback mismatch."
    rs.Close
    DeleteLocalReceiptTrial = voucher
    Exit Function
Failed:
    why = Err.Description
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    If dispatched Then
        If Not cn Is Nothing Then cn.Execute "IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;"
        CloseSQLSession
        why = why & " | Reconnect and check this trial before retrying."
    End If
    On Error GoTo 0
    Err.Raise vbObjectError + 1151, , why
End Function
