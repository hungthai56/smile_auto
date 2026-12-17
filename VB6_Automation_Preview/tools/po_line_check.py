"""Explicit offline PO line reconciliation. No database access or posting authority."""
import datetime as dt
import decimal
import re
import unicodedata as ud
D = decimal.Decimal
CODE = re.compile(r'[A-Za-z0-9_.-]{1,64}\Z')


def norm(s):
    return ' '.join(ud.normalize('NFC', s).casefold().split())


def quantity(value):
    # Decimal strings only; avoid float rounding and malformed quantities.
    if not isinstance(value, str) or not re.fullmatch(r'\d{1,15}(?:\.\d{1,6})?', value):
        raise ValueError('Invalid snapshot quantity.')
    return D(value)


def validate_snapshot(data):
    if not isinstance(data.get('scope'), str) or not CODE.fullmatch(data['scope']):
        raise ValueError('Missing/invalid property scope.')
    if data.get('source') not in ('manual', 'export'):
        raise ValueError('Unknown snapshot source.')
    try:
        stamp = dt.datetime.fromisoformat(data['collected_utc'].replace('Z', '+00:00'))
        if stamp.utcoffset() != dt.timedelta(0): raise ValueError()
    except (ValueError, TypeError, KeyError, AttributeError) as e:
        raise ValueError('Snapshot requires UTC collection timestamp.') from e
    if type(data.get('pr_in_use')) is not int or data['pr_in_use'] not in (0,1):
        raise ValueError('PRinUse must be confirmed as 0 or 1.')
    codes={v['code'] for v in data['vendors']}
    for order in data['orders']:
        if type(order.get('state_po')) is not int:
            raise ValueError('Missing PO state.')
        ids=set()
        for r in order['rows']:
            for field in ('line_id','item_code','warehouse_code','unit_code'):
                if not isinstance(r.get(field),str) or not CODE.fullmatch(r[field]):
                    raise ValueError('Missing/invalid line mapping: '+field)
            if r['line_id'] in ids: raise ValueError('Duplicate line ID in PO.')
            ids.add(r['line_id'])
            if not isinstance(r.get('vendor_code'), str) or r['vendor_code'] not in codes:
                raise ValueError('Unknown line vendor.')
            if type(r.get('is_finished')) is not bool or type(r.get('is_forced_finished')) is not bool:
                raise ValueError('Unknown line completion status.')
            ordered=quantity(r['qty']); received=quantity(r.get('received_qty'))
            if ordered <= 0 or received > ordered:
                raise ValueError('Invalid received/ordered quantities.')
    return stamp


def identity(r):
    return tuple(norm(r[k]) for k in ('name','unit','warehouse'))


def assess(p, data, code, now=None):
    """Only called after the existing full PO content comparison succeeds.
    PDF quantities are ORDERED quantities, not confirmed physical receipt.
    """
    stamp=validate_snapshot(data)
    now=now or dt.datetime.now(dt.timezone.utc)
    age=now-stamp
    if age<dt.timedelta(minutes=-5) or age>dt.timedelta(hours=24):
        return 'SNAPSHOT_STALE', ['Snapshot time invalid or older than 24 hours.']
    order=next(o for o in data['orders'] if o['order']==p['order'])
    if data['pr_in_use']==1 and order['state_po'] not in (1,2):
        return 'PO_STATE_BLOCKED', ['PO state does not meet recovered candidate condition.']
    lines={}
    for r in order['rows']:
        k=identity(r)
        if k in lines: return 'PO_LINE_AMBIGUOUS', ['Duplicate item/unit/warehouse identity; manual review.']
        lines[k]=r
    details=['Scope: '+data['scope']+' | '+data['source']+' | UTC: '+data['collected_utc'], 'Ordered quantities only; not actual receipt.']
    problems=set()
    for i,r in enumerate(p['rows'],1):
        s=lines[identity(r)]
        ordered=quantity(s['qty']); received=quantity(s['received_qty']); remaining=ordered-received
        state='OPEN'
        # Conservative restriction: verify vendor on each line even in header branch.
        if s['vendor_code']!=code:
            state='VENDOR_MISMATCH'; problems.add(state)
        elif s['is_finished'] or s['is_forced_finished']:
            state='CLOSED'; problems.add(state)
        elif remaining==0:
            state='FULLY_RECEIVED'; problems.add(state)
        elif D(r['qty'])>remaining:
            state='PARTIAL_REMAINING'; problems.add(state)
        details.append(f"{i}. ID {s['line_id']} | Item {s['item_code']} | UOM {s['unit_code']} | WH {s['warehouse_code']} | Ordered {ordered:f} | Received {received:f} | Remaining {remaining:f} | {state}")
    if len(problems)>1: status='PO_MULTIPLE_ISSUES'
    elif problems: status='PO_'+next(iter(problems))
    else: status='PO_LINES_OPEN_SNAPSHOT'
    return status,details
