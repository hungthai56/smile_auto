-- Read-only before/after snapshot for a native receiving operation on the existing database.
-- Change PO and HotelID to the authorized order. Run once before and once after
-- Smile BO creates the voucher; save the result grids locally. Never post.
SET NOCOUNT ON;
DECLARE @PO int = 0;
DECLARE @Hotel varchar(30) = 'GLT';
IF DB_NAME() <> N'SMILE_BO' OR @PO <= 0
BEGIN
    RAISERROR('Use SMILE_BO and enter the authorized PO first.', 16, 1);
    RETURN;
END;
IF (SELECT COUNT(*) FROM dbo.tmpPO WHERE POID=@PO)=1
   AND EXISTS(SELECT 1 FROM dbo.tmpPO WHERE POID=@PO AND HotelID=@Hotel)
BEGIN
    SELECT 'CONTEXT' AS SnapshotTable, DB_NAME() AS DBName, GETDATE() AS CapturedAt, @PO AS POID, @Hotel AS HotelID;
    SELECT 'PO' AS SnapshotTable, p.* FROM dbo.tmpPO p WHERE p.POID=@PO AND p.HotelID=@Hotel;
    SELECT 'PO_DETAIL' AS SnapshotTable, p.* FROM dbo.tmpPODtl p WHERE p.POID=@PO AND p.HotelID=@Hotel ORDER BY p.subID;
    SELECT 'TEMP_HEADER' AS SnapshotTable, h.* FROM dbo.tmpReceivingHeader h WHERE h.HotelID=@Hotel
      AND EXISTS(SELECT 1 FROM dbo.tmpReceivingDetail d WHERE d.CheckNo=h.VSeq AND d.IPONo=@PO AND d.HotelID=@Hotel);
    SELECT 'TEMP_DETAIL' AS SnapshotTable, d.* FROM dbo.tmpReceivingDetail d WHERE d.IPONo=@PO AND d.HotelID=@Hotel ORDER BY d.ITrnSeq;
    SELECT 'OFFICIAL_HEADER' AS SnapshotTable, h.* FROM dbo.ReceivingHeader h WHERE h.HotelID=@Hotel
      AND EXISTS(SELECT 1 FROM dbo.ReceivingDetail d WHERE d.CheckNo=h.VSeq AND d.IPONo=@PO AND d.HotelID=@Hotel);
    SELECT 'OFFICIAL_DETAIL' AS SnapshotTable, d.* FROM dbo.ReceivingDetail d WHERE d.IPONo=@PO AND d.HotelID=@Hotel ORDER BY d.ITrnSeq;
END
ELSE RAISERROR('PO missing, ambiguous or wrong hotel.', 16, 1);
