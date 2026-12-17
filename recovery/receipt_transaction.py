"""Independent SQL receiving core. No UI automation or SQL connection creation.

The caller must implement NativeRules from the recovered Smile business rules.
The current project has no such implementation; do not wire to a production button.
A connection must be dedicated to this operation (autocommit=False), not shared.
"""
from dataclasses import dataclass
from decimal import Decimal
from typing import Protocol
import re


class ReceiptError(RuntimeError):
    pass


@dataclass(frozen=True)
class ReceiptRequest:
    hotel: str
    po: int
    vendor: int
    # Input header edits and items use Unicode; the policy resolves TCVN3 and codes.
    header_edits: dict
    items: tuple


@dataclass(frozen=True)
class ResolvedReceipt:
    header: dict
    invoice: dict
    details: tuple
    # One entry per detail: None when native business rule does not require info.
    info: tuple


class NativeRules(Protocol):
    def resolve(self, cur, request: ReceiptRequest) -> ResolvedReceipt:
        """Authenticate/authorize operator, lock native numbering, resolve period,
        all codes, amounts, statuses and the receipt eligibility rules.
        Must use the same transaction and never commit or roll back itself."""
        ...

    def finalize(self, cur, resolved: ResolvedReceipt, vseq: int, line_ids: tuple):
        """Apply recovered finish rules and native header calculation routines.
        Must not commit, post, or execute on a separate connection."""
        ...

    def verify(self, cur, resolved: ResolvedReceipt, vseq: int, line_ids: tuple):
        """Raise if any native postcondition is not satisfied, including totals,
        status and relevant side effects. No mutations in this step."""
        ...


@dataclass(frozen=True)
class Result:
    voucher: str
    vseq: int
    line_ids: tuple
    committed: bool


# Actual column names from the exported receiving schema. No silent defaults.
HEADER = tuple('VNo InvoiceSeri InvoiceNumber VDesc VDate VPeriod PDate PUser VStatus Status VendorCode VendorName ReceiveBy VRef VType ReceivedNonePO NonAP PAccNo PDeptCode Sts1 Sts2 Sts3 Sts4 InvoiceType InvoiceForm HotelID'.split())
INVOICE = tuple('VNo VPeriod InvoiceDate InvoiceDesc InvoiceName InvoiceCompany InvoiceAddress InvoiceTaxCode VSeq HotelID'.split())
DETAIL = tuple('ITrnDate Cashier ITrnCode ITrnSub IVCode TrnQty UPrice CheckNo subAmount UDiscount ImTaxRate SpecTaxRate Tax3Rate VATRate Tax5Rate ImTaxCode SpecTaxCode Tax3Code VATCode Tax5Code Ufee1 Ufee2 Ufee3 Location IPRNo IPONo Department Status VType podtlID DisCount Fee1 Fee2 Fee3 Tax1Amount Tax2Amount Tax3Amount Tax4Amount Tax5Amount TaTolAmount OrPrice SubAmountVN Tax1AmountVN Tax2AmountVN Tax3AmountVN Tax4AmountVN Tax5AmountVN TotalAmountVN ISubCode HotelID'.split())
INFO = tuple('TrnType ITrnSeq UIDate UInfo1 UInfo2 UInfo3'.split())


def _query(cur, sql, *args):
    cur.execute(sql, *args)
    return cur.fetchall()


def _one(cur, sql, *args):
    rows = _query(cur, sql, *args)
    if len(rows) != 1:
        raise ReceiptError('Expected exactly one SQL row.')
    return rows[0]


def _scalar(cur, sql, *args):
    return _one(cur, sql, *args)[0]


def _write(cur, sql, *args):
    cur.execute(sql, *args)
    # Return the affected count immediately in the batch, not driver rowcount.
    while cur.description is None:
        if not cur.nextset():
            raise ReceiptError('SQL did not return the expected verification result.')
    rows = cur.fetchall()
    if len(rows) != 1 or len(rows[0]) != 1:
        raise ReceiptError('Unexpected SQL verification result.')
    result = rows[0][0]
    while cur.nextset():
        if cur.description is not None:
            raise ReceiptError('Unexpected extra SQL result set.')
    return result


def _insert(cur, table, columns, data, identity=None):
    if set(data) != set(columns):
        raise ReceiptError(f'{table}: incomplete or unexpected native field mapping.')
    col = ','.join('[' + c + ']' for c in columns)
    marks = ','.join('?' for _ in columns)
    args = [data[c] for c in columns]
    base = f'INSERT INTO dbo.[{table}] ({col})'
    if identity:
        sql = ('SET NOCOUNT ON; DECLARE @new TABLE(Id bigint); ' + base +
               f' OUTPUT INSERTED.[{identity}] INTO @new(Id) VALUES ({marks}); SELECT Id FROM @new;')
        result = _write(cur, sql, *args)
        if not isinstance(result, int) or result <= 0:
            raise ReceiptError('Invalid generated identity.')
        return result
    if _write(cur, f'SET NOCOUNT ON; {base} VALUES ({marks}); SELECT @@ROWCOUNT;', *args) != 1:
        raise ReceiptError('Expected exactly one inserted row.')


def _decimal(value):
    if value is None or isinstance(value, (float, bool)):
        raise ReceiptError('Exact numeric value required.')
    d = Decimal(value)
    if not d.is_finite():
        raise ReceiptError('Non-finite numeric value.')
    return d


def _same(actual, expected):
    # SQL CHAR pads fixed-width identifiers; other text must match exactly.
    if isinstance(expected, Decimal):
        return _decimal(actual) == expected
    return actual == expected


def _assert_fields(cur, table, columns, expected, where, args):
    select = ','.join('[' + c + ']' for c in columns)
    row = _one(cur, f'SELECT {select} FROM dbo.[{table}] WHERE {where};', *args)
    for c, actual in zip(columns, row):
        if not _same(actual, expected[c]):
            raise ReceiptError(f'Readback mismatch: {table}.{c}')


def _check_plan(request, plan):
    h, i = plan.header, plan.invoice
    if set(h) != set(HEADER) or set(i) != set(INVOICE) - {'VSeq'}:
        raise ReceiptError('Native header/invoice mapping incomplete.')
    if not plan.details or len(plan.details) != len(plan.info):
        raise ReceiptError('Native detail/info mapping incomplete.')
    if (h['HotelID'], h['VendorCode'], h['ReceivedNonePO']) != (request.hotel, request.vendor, 0):
        raise ReceiptError('Header scope mismatch.')
    if not h['PUser'] or not h['VNo'] or not h['VPeriod']:
        raise ReceiptError('Authorized operator, native number and period required.')
    if any(i[k] != h[k] for k in ('HotelID', 'VNo', 'VPeriod')):
        raise ReceiptError('Invoice scope mismatch.')
    seen = set()
    for d, info in zip(plan.details, plan.info):
        if set(d) != set(DETAIL) - {'CheckNo'}:
            raise ReceiptError('Native detail mapping incomplete.')
        if (d['HotelID'], d['IPONo'], d['Cashier']) != (request.hotel, request.po, h['PUser']):
            raise ReceiptError('Detail scope mismatch.')
        if not isinstance(d['podtlID'], int) or d['podtlID'] <= 0 or d['podtlID'] in seen:
            raise ReceiptError('Duplicate or missing PO line identity.')
        seen.add(d['podtlID'])
        if not d['IVCode'] or d['Location'] is None or _decimal(d['TrnQty']) <= 0 or _decimal(d['UPrice']) < 0:
            raise ReceiptError('Invalid receiving detail.')
        if info is not None and (set(info) != set(INFO) - {'ITrnSeq'} or info['TrnType'] != 'R'):
            raise ReceiptError('Invalid native InvTrnInfo mapping.')


def execute_receipt(cn, request: ReceiptRequest, rules: NativeRules, *, commit=False):
    """Run a resolved receipt in a single SQL Server transaction.

    Default is rollback after verifying all writes. Commit is a developer API,
    NOT exposed by the app until a real NativeRules implementation is recovered.
    The caller must own the dedicated connection and have authorized SQL access.
    On commit/network uncertainty the caller must reconcile before retrying.
    """
    if rules is None:
        raise ReceiptError('Native business rules not resolved.')
    if getattr(cn, 'autocommit', None) is not False:
        raise ReceiptError('Dedicated non-autocommit connection required.')
    if not re.fullmatch(r'[A-Za-z0-9_-]{1,30}', request.hotel) or not isinstance(request.po, int) or request.po <= 0 or not isinstance(request.vendor, int) or request.vendor <= 0:
        raise ReceiptError('Invalid PO scope.')
    cur = cn.cursor()
    committing = False
    try:
        cur.execute('SET XACT_ABORT ON; SET LOCK_TIMEOUT 10000; SET TRANSACTION ISOLATION LEVEL SERIALIZABLE;')
        if _scalar(cur, 'SELECT DB_NAME();') != 'SMILE_BO':
            raise ReceiptError('Wrong database.')
        if _scalar(cur, 'SELECT COUNT(*) FROM dbo.tmpPO WITH (UPDLOCK,HOLDLOCK) WHERE POID=? AND HotelID=? AND VendorCode=?;', request.po, request.hotel, request.vendor) != 1:
            raise ReceiptError('PO header missing or ambiguous.')
        plan = rules.resolve(cur, request)
        _check_plan(request, plan)
        h = plan.header
        # Native numbering checks span other journal types; the policy must also
        # validate those. This second check covers both receiving tables.
        n = _scalar(cur, 'SELECT (SELECT COUNT(*) FROM dbo.tmpReceivingHeader WITH (UPDLOCK,HOLDLOCK) WHERE VNo=? AND VPeriod=?)+(SELECT COUNT(*) FROM dbo.ReceivingHeader WITH (UPDLOCK,HOLDLOCK) WHERE VNo=? AND VPeriod=?);', h['VNo'], h['VPeriod'], h['VNo'], h['VPeriod'])
        if n != 0:
            raise ReceiptError('Voucher number already exists.')
        before = {}
        # Acquire row locks in a stable order before any write.
        for d in sorted(plan.details, key=lambda d: d['podtlID']):
            sid = d['podtlID']
            row = _one(cur, 'SELECT Qty,ReceivedQty,IsFinished,IsForcedFinished,itemCode,Vendor FROM dbo.tmpPODtl WITH (UPDLOCK,HOLDLOCK) WHERE HotelID=? AND POID=? AND subID=?;', request.hotel, request.po, sid)
            ordered, received, finished, forced, code, vendor = row
            received = Decimal(0) if received is None else _decimal(received)
            qty = _decimal(d['TrnQty'])
            if finished or forced or received < 0 or _decimal(ordered) - received < qty:
                raise ReceiptError('PO line closed or insufficient remaining quantity.')
            if str(code).strip() != str(d['IVCode']).strip() or vendor != request.vendor:
                raise ReceiptError('PO line item/vendor mismatch.')
            before[sid] = received
        vseq = _insert(cur, 'tmpReceivingHeader', HEADER, h, 'VSeq')
        invoice = dict(plan.invoice, VSeq=vseq)
        _insert(cur, 'ReceivingInvoice', INVOICE, invoice)
        line_ids = []
        detail_records = []
        for d, info in zip(plan.details, plan.info):
            detail = dict(d, CheckNo=vseq)
            sid, qty = d['podtlID'], _decimal(d['TrnQty'])
            trnseq = _insert(cur, 'tmpReceivingDetail', DETAIL, detail, 'ITrnSeq')
            line_ids.append(trnseq)
            detail_records.append(detail)
            if info is not None:
                _insert(cur, 'InvTrnInfo', INFO, dict(info, ITrnSeq=trnseq))
            count = _write(cur, 'SET NOCOUNT ON; UPDATE dbo.tmpPODtl SET ReceivedQty=COALESCE(ReceivedQty,0)+? WHERE HotelID=? AND POID=? AND subID=? AND COALESCE(ReceivedQty,0)=? AND COALESCE(IsFinished,0)=0 AND COALESCE(IsForcedFinished,0)=0 AND Qty-COALESCE(ReceivedQty,0)>=?; SELECT @@ROWCOUNT;', qty, request.hotel, request.po, sid, before[sid], qty)
            if count != 1:
                raise ReceiptError('PO counter changed unexpectedly.')
        rules.finalize(cur, plan, vseq, tuple(line_ids))
        _assert_fields(cur, 'tmpReceivingHeader', HEADER, h, 'HotelID=? AND VSeq=?', (request.hotel, vseq))
        _assert_fields(cur, 'ReceivingInvoice', INVOICE, invoice, 'HotelID=? AND VSeq=?', (request.hotel, vseq))
        if _scalar(cur, 'SELECT COUNT(*) FROM dbo.tmpReceivingDetail WHERE CheckNo=?;', vseq) != len(line_ids):
            raise ReceiptError('Detail count mismatch.')
        for trnseq, detail, info in zip(line_ids, detail_records, plan.info):
            _assert_fields(cur, 'tmpReceivingDetail', DETAIL, detail, 'HotelID=? AND ITrnSeq=?', (request.hotel, trnseq))
            if info is not None:
                _assert_fields(cur, 'InvTrnInfo', INFO, dict(info, ITrnSeq=trnseq), 'TrnType=? AND ITrnSeq=?', ('R', trnseq))
            sid = detail['podtlID']
            actual = _scalar(cur, 'SELECT ReceivedQty FROM dbo.tmpPODtl WHERE HotelID=? AND POID=? AND subID=?;', request.hotel, request.po, sid)
            if _decimal(actual) != before[sid] + _decimal(detail['TrnQty']):
                raise ReceiptError('PO counter readback mismatch.')
        rules.verify(cur, plan, vseq, tuple(line_ids))
        if commit:
            committing = True
            cn.commit()
        else:
            cn.rollback()
        return Result(h['VNo'], vseq, tuple(line_ids), commit)
    except Exception as exc:
        try:
            cn.rollback()
        except Exception as rollback_error:
            raise ReceiptError('Rollback not confirmed; reconcile database before retry.') from rollback_error
        if committing:
            raise ReceiptError('Commit outcome uncertain; reconcile database before retry.') from exc
        raise
    finally:
        cur.close()
