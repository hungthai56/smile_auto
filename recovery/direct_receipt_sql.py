"""Direct receiving SQL reconstruction, not wired into the application.

Derived from SMILEINV.dll SaveHeader (0x112DA7B0), current receiving
item insertion (0x1138CA50), and native deletion. No UI automation.
No connection opening, credential handling, guessed native defaults or
database execution here. The caller must resolve native voucher numbering,
operator authorization, current period, statuses, tax/FX, stock mapping and
the InvTrnInfo branch before using these parameterized statements.
"""
from dataclasses import dataclass

HEADER = (
    "VNo InvoiceSeri InvoiceNumber VDesc VDate VPeriod PUser VStatus Status "
    "VendorCode VendorName ReceiveBy VRef VType PDate ReceivedNonePO NonAP "
    "PAccNo PDeptCode Sts1 Sts2 Sts3 Sts4 InvoiceType InvoiceForm HotelID"
).split()
INVOICE = (
    "VNo VPeriod InvoiceDate InvoiceDesc InvoiceCompany InvoiceAddress "
    "InvoiceTaxCode VSeq HotelID"
).split()
DETAIL = (
    "ITrnDate Cashier ITrnCode ITrnSub IVCode TrnQty UPrice OrPrice CheckNo "
    "SubAmount SubAmountVN UDiscount ImTaxRate SpecTaxRate Tax3Rate VATRate Tax5Rate "
    "ImTaxCode SpecTaxCode Tax3Code VATCode Tax5Code Ufee1 Ufee2 Ufee3 "
    "Location IPRNo IPONo Department Status VType podtlID Discount Fee1 Fee2 Fee3 "
    "Tax1Amount Tax2Amount Tax3Amount Tax4Amount Tax5Amount TaTolAmount "
    "Tax1AmountVN Tax2AmountVN Tax3AmountVN Tax4AmountVN Tax5AmountVN TotalAmountVN "
    "ISubCode HotelID"
).split()
INFO = "TrnType ITrnSeq UIDate UInfo1 UInfo2 UInfo3".split()

@dataclass(frozen=True)
class Statement:
    sql: str
    args: tuple

def _insert(table, columns, values, identity=None):
    missing = set(columns) - set(values)
    extra = set(values) - set(columns)
    if missing or extra:
        raise ValueError(f"{table}: missing={sorted(missing)}, extra={sorted(extra)}")
    names = ",".join(f"[{c}]" for c in columns)
    placeholders = ",".join("?" for _ in columns)
    base = f"INSERT INTO dbo.[{table}] ({names})"
    if identity:
        # OUTPUT INTO supports SQL Server tables with enabled triggers.
        sql = (
            f"SET NOCOUNT ON; DECLARE @new TABLE (Id bigint); {base} "
            f"OUTPUT INSERTED.[{identity}] INTO @new(Id) VALUES ({placeholders}); "
            "SELECT Id FROM @new;"
        )
    else:
        sql = f"{base} VALUES ({placeholders});"
    return Statement(sql, tuple(values[c] for c in columns))

def insert_header(values):
    if values.get("ReceivedNonePO") != 0:
        raise ValueError("Only PO-linked receiving is in scope.")
    if not values.get("HotelID") or not values.get("PUser") or not values.get("VNo"):
        raise ValueError("Hotel, authorized operator and native voucher number required.")
    return _insert("tmpReceivingHeader", HEADER, values, "VSeq")

def insert_invoice(values):
    return _insert("ReceivingInvoice", INVOICE, values)

def insert_detail(values):
    if not values.get("CheckNo") or not values.get("podtlID") or not values.get("IPONo"):
        raise ValueError("Receipt and PO line identity required.")
    if values.get("TrnQty", 0) <= 0:
        raise ValueError("Positive receipt quantity required.")
    return _insert("tmpReceivingDetail", DETAIL, values, "ITrnSeq")

def insert_line_info(values):
    if values.get("TrnType") != "R":
        raise ValueError("Receipt transaction type required.")
    return _insert("InvTrnInfo", INFO, values)

def lock_po_line(hotel, po, subid):
    return Statement(
        "SELECT Qty,ReceivedQty,Price,IsFinished,IsForcedFinished,Vendor,itemCode "
        "FROM dbo.tmpPODtl WITH(UPDLOCK,HOLDLOCK) "
        "WHERE HotelID=? AND POID=? AND subID=?;",
        (hotel, po, subid),
    )

def increase_received(hotel, po, subid, quantity):
    if quantity <= 0:
        raise ValueError("Positive quantity required.")
    # Native eligibility filter recovered at 0x113B4FDD; retain it even for trials.
    # Execute inside the same transaction as the inserts; require exactly one row.
    return Statement(
        "UPDATE dbo.tmpPODtl SET ReceivedQty=COALESCE(ReceivedQty,0)+? "
        "WHERE HotelID=? AND POID=? AND subID=? "
        "AND COALESCE(IsFinished,0)=0 AND COALESCE(IsForcedFinished,0)=0 "
        "AND Qty-COALESCE(ReceivedQty,0)>=?;",
        (quantity, hotel, po, subid, quantity),
    )

def refresh_header_amounts(hotel, vseq):
    fields = (
        ("SubAmount", "SubAmount"), ("SubAmountVN", "SubAmountVN"),
        ("Discount", "Discount"), ("Fee1", "Fee1"), ("Fee2", "Fee2"), ("Fee3", "Fee3"),
        *[(f"Tax{i}Amount", f"Tax{i}Amount") for i in range(1, 6)],
        ("TotalAmount", "TaTolAmount"),
        *[(f"Tax{i}AmountVN", f"Tax{i}AmountVN") for i in range(1, 6)],
        ("TotalAmountVN", "TotalAmountVN"),
    )
    totals = ",".join(f"COALESCE(SUM([{src}]),0) AS [{dst}]" for dst,src in fields)
    assignments = ",".join(f"h.[{dst}]=s.[{dst}]" for dst,_ in fields)
    return Statement(
        f"UPDATE h SET {assignments} FROM dbo.tmpReceivingHeader h "
        f"CROSS JOIN (SELECT {totals} FROM dbo.tmpReceivingDetail "
        "WHERE HotelID=? AND CheckNo=?) s WHERE h.HotelID=? AND h.VSeq=?;",
        (hotel,vseq,hotel,vseq),
    )

def readback(hotel, vseq):
    return (
        Statement("SELECT * FROM dbo.tmpReceivingHeader WHERE HotelID=? AND VSeq=?;",(hotel,vseq)),
        Statement("SELECT * FROM dbo.ReceivingInvoice WHERE HotelID=? AND VSeq=?;",(hotel,vseq)),
        Statement("SELECT * FROM dbo.tmpReceivingDetail WHERE HotelID=? AND CheckNo=?;",(hotel,vseq)),
    )

# Required transaction orchestration, not implemented here:
# 1. Verify native auth, period, numbering, vendor, tax, stock and unique PO line mappings.
# 2. Begin transaction, lock PO and numbering scope, verify no existing conflicting receipt.
# 3. Insert header -> VSeq, invoice -> VSeq, lines -> ITrnSeq, conditional InvTrnInfo.
# 4. Increase counters exactly once, apply native finish rules, verify header amounts.
# 5. Read back all records, validate native status/side effects, commit or rollback.
# UpdateReceivingHeader1 and sp_UpdateAmounttmpReceivingHeader are referenced
# in the original binary, but their server-side definitions are not yet recovered.
