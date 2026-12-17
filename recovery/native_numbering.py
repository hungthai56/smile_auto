"""Restricted reconstruction of the ordinary SR numbering path in SMILEINV.dll.

Static evidence: 0x111F24D0..0x111F77C3; receiving caller 0x112DE61A.
The native SR special/global flag and alternative database routing remain
unresolved. This is a candidate calculator, not a production number allocator.
"""
from dataclasses import dataclass
import re

class NumberingError(ValueError):
    pass

# Native scans are global, not filtered to HotelID. Do not narrow these.
# Last source is restricted to PaymentMode=1 in the binary.
SOURCES = (
    ('JVoucher','JVNo','JVPeriod',False),
    ('tmpJVoucher','JVNo','JVPeriod',False),
    ('tmpINVVoucher','VNo','VPeriod',False),
    ('INVVoucher','VNo','VPeriod',False),
    ('tmpReceivingHeader','VNo','VPeriod',False),
    ('ReceivingHeader','VNo','VPeriod',False),
    ('tmpISInvoice','VNo','VPeriod',False),
    ('ISInvoice','VNo','VPeriod',False),
    ('ARInvoicePayment','VoucherNo','GLPeriod',False),
    ('APInvoicePayment','VoucherNo','GLPeriod',False),
    ('tmpISInvoice','dVNo','VPeriod',True),
)

@dataclass(frozen=True)
class VoucherPattern:
    period: int
    prefix: str
    width: int
    month_reset: bool
    year_reset: bool

    @property
    def like(self):
        return self.prefix + '[0-9]' * self.width


def _flag(value):
    if value is None or type(value) not in (bool, int) or value not in (0, 1, -1):
        raise NumberingError('Reset flag is not verified.')
    return bool(value)


def expand_pattern(period, template, voucher_len, month_reset, year_reset):
    if type(period) is not int or not 190001 <= period <= 999912 or not 1 <= period % 100 <= 12:
        raise NumberingError('Invalid inventory period.')
    if not isinstance(template, str) or len(template) > 100:
        raise NumberingError('Invalid VoucherInit.')
    if type(voucher_len) is not int or not 0 <= voucher_len <= 20:
        raise NumberingError('Invalid VoucherLen.')
    # Native uses V0 for empty init, otherwise replaces these three tokens.
    year, month = divmod(period, 100)
    prefix = (template or 'V0').replace('{YYYY}',str(year)).replace('{YY}',f'{year%100:02d}').replace('{MM}',f'{month:02d}')
    # Limit this lift to the verified literal prefix branch, excluding SQL LIKE
    # wildcard/bracket behavior, other template syntax, spaces and non-ASCII.
    if not re.fullmatch(r'[A-Za-z0-9-]+',prefix):
        raise NumberingError('Unsupported native prefix pattern.')
    # 0x111F34D8: native minimum length is prefix length + 3.
    width = max(voucher_len, len(prefix)+3) - len(prefix)
    if len(prefix)+width > 20:
        raise NumberingError('Voucher exceeds receiving VNo column.')
    return VoucherPattern(period,prefix,width,_flag(month_reset),_flag(year_reset))


def next_candidate(pattern, maxima):
    """Native normal path: largest numeric suffix + 1 (caller offset zero).

    SQL MAX returns one value per source under the exact fixed-width LIKE pattern.
    LastVoucher is read but its floating result is discarded at 0x111F29A3;
    the recovered branch does not use it as a sequence counter.
    """
    if len(maxima) != len(SOURCES):
        raise NumberingError('Incomplete native numbering scope.')
    highest = 0
    for value in maxima:
        if value is None:
            continue
        if not isinstance(value,str) or not re.fullmatch(re.escape(pattern.prefix)+r'[0-9]{'+str(pattern.width)+'}', value):
            raise NumberingError('Native maximum does not match exact prefix/width.')
        highest = max(highest,int(value[len(pattern.prefix):]))
    suffix = str(highest+1)
    if len(suffix)>pattern.width:
        # Native overflow behavior is not safe for a fixed-width search pattern.
        raise NumberingError('Voucher sequence exhausted; native policy required.')
    return pattern.prefix+suffix.zfill(pattern.width)


def query_maxima(cur, pattern, *, same_database_verified=False, ordinary_sr_verified=False):
    """Read candidate maxima with serializable range locks.

    Requires a dedicated transaction owned by the caller. Never commits or
    allocates; no update to JType. Explicit verification of the native routing
    and SR global branch is mandatory. No caller currently provides that proof.
    """
    if same_database_verified is not True or ordinary_sr_verified is not True:
        raise NumberingError('Native database routing/SR branch not verified.')
    maxima=[]
    for table,number,period,mode in SOURCES:
        q=f'SELECT MAX([{number}]) FROM dbo.[{table}] WITH (UPDLOCK,HOLDLOCK) WHERE [{number}] LIKE ?'
        args=[pattern.like]
        if mode:
            q+=' AND COALESCE(PaymentMode,0)=1'
        # Native month reset takes precedence over year reset.
        if pattern.month_reset:
            q+=f' AND [{period}]=?';args.append(pattern.period)
        elif pattern.year_reset:
            q+=f' AND [{period}] BETWEEN ? AND ?';args.extend((pattern.period//100*100+1,pattern.period//100*100+12))
        cur.execute(q+';',*args)
        rows=cur.fetchall()
        if len(rows)!=1 or len(rows[0])!=1:
            raise NumberingError('Unexpected maximum result from '+table)
        maxima.append(rows[0][0])
    return tuple(maxima)
