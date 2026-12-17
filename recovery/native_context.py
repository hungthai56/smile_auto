"""Native context reader for the independent receiving writer.

Only names/configuration fields found in the original binary are queried.
No password values, no writes, no guessed voucher number.
"""
from dataclasses import dataclass
import re


class ContextError(RuntimeError):
    pass


@dataclass(frozen=True)
class NumberingContext:
    period: int
    jtype: str
    voucher_type: str
    last_voucher: object
    voucher_init: object
    voucher_len: object
    open_voucher: object
    month_reset: object
    year_reset: object


def _rows(cur, sql, *args):
    cur.execute(sql, *args)
    return cur.fetchall()


def load_numbering_context(cur, jtype: str):
    """Read current inventory period and exact JType configuration.

    jtype must be the real selected receiving voucher type, not an inferred
    value. The native generator's branch/reset semantics still require proof.
    """
    if not isinstance(jtype, str) or not jtype.strip() or len(jtype)>50:
        raise ContextError('A native JType is required.')
    rows = _rows(cur, "SELECT ParaStr FROM dbo.GlobPara WHERE ParaName=?;", 'INVPeriod')
    if len(rows)!=1:
        raise ContextError('Inventory period missing or ambiguous.')
    value=str(rows[0][0]).strip()
    if not re.fullmatch(r'[0-9]{6}',value) or not 1<=int(value[-2:])<=12:
        raise ContextError('Invalid inventory period.')
    period=int(value)
    rows=_rows(cur, 'SELECT JType,VoucherType,LastVoucher,VoucherInit,VoucherLen,OpenVoucher,VoucherMonthReset,VoucherYearReset FROM dbo.JType WHERE JType=?;',jtype)
    if len(rows)!=1 or str(rows[0][0]).strip()!=jtype:
        raise ContextError('Voucher definition missing or ambiguous.')
    return NumberingContext(period,*rows[0])


def inspect_native_routine_contracts(cur):
    """Return only procedure/parameter metadata, not definitions or passwords."""
    return _rows(cur, '''SELECT o.name,p.parameter_id,p.name,t.name,p.max_length,p.precision,p.scale,p.is_output
FROM sys.objects o JOIN sys.schemas s ON o.schema_id=s.schema_id
LEFT JOIN sys.parameters p ON o.object_id=p.object_id
LEFT JOIN sys.types t ON p.user_type_id=t.user_type_id
WHERE s.name=? AND o.type IN ('P','PC') AND o.name IN (?,?)
ORDER BY o.name,p.parameter_id;''','dbo','UpdateReceivingHeader1','sp_UpdateAmounttmpReceivingHeader')
