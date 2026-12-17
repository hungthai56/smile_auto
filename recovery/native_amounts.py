"""Reconstructed native receiving header aggregate (no posting).

The SQL fragments at 0x1106CFA0..0x1106DA30, referenced at 0x113B1081
and 0x112CE221, sum detail columns into the temporary header. We retain
that mapping but add explicit HotelID scoping and row count verification.
The separate native UpdateReceivingHeader1/sp_UpdateAmount... branches are
not claimed recovered; this module does not replace them blindly.
"""
from decimal import Decimal

TOTALS=(('subAmount','subAmount'),('SubAmountVN','SubAmountVN'),
        ('Discount','DisCount'),('Fee1','Fee1'),('Fee2','Fee2'),('Fee3','Fee3'),
        *((f'Tax{i}Amount',f'Tax{i}Amount') for i in range(1,6)),
        ('TotalAmount','TaTolAmount'),
        *((f'Tax{i}AmountVN',f'Tax{i}AmountVN') for i in range(1,6)),
        ('TotalAmountVN','TotalAmountVN'))

class AmountError(ValueError):pass

def _exact(value):
    if value is None:return Decimal(0)
    if isinstance(value,(float,bool)):raise AmountError('Expected exact SQL decimal.')
    n=Decimal(value)
    if not n.is_finite():raise AmountError('Invalid amount.')
    return n


def aggregate_details(details):
    if not details:raise AmountError('Empty voucher.')
    result={dst:Decimal(0) for dst,_ in TOTALS}
    for d in details:
        for dst,src in TOTALS:
            if src not in d:raise AmountError('Missing detail amount: '+src)
            result[dst]+=_exact(d[src])
    return result


def read_header_amounts(cur,hotel,vseq):
    cols=','.join('['+dst+']' for dst,_ in TOTALS)
    cur.execute(f'SELECT {cols} FROM dbo.tmpReceivingHeader WHERE HotelID=? AND VSeq=?;',hotel,vseq)
    rows=cur.fetchall()
    if len(rows)!=1 or len(rows[0])!=len(TOTALS):raise AmountError('Ambiguous header totals.')
    if any(n is None for n in rows[0]):raise AmountError('Header aggregate is NULL.')
    return {dst:_exact(n) for (dst,_),n in zip(TOTALS,rows[0])}


def verify_header_amounts(cur,hotel,vseq,details):
    expected=aggregate_details(details)
    actual=read_header_amounts(cur,hotel,vseq)
    if expected!=actual:raise AmountError('Header totals do not match native aggregate.')
    return actual


def scoped_aggregate_statement(hotel,vseq):
    """Parameterized native-style SQL, not executed or committed here."""
    sums=','.join(f'COALESCE(SUM([{src}]),0) AS [{dst}]' for dst,src in TOTALS)
    sets=','.join(f'h.[{dst}]=s.[{dst}]' for dst,_ in TOTALS)
    return (f'SET NOCOUNT ON; UPDATE h SET {sets} FROM dbo.tmpReceivingHeader h '
            f'CROSS JOIN (SELECT {sums} FROM dbo.tmpReceivingDetail WHERE HotelID=? AND CheckNo=?) s '
            'WHERE h.HotelID=? AND h.VSeq=?; SELECT @@ROWCOUNT;', (hotel,vseq,hotel,vseq))
