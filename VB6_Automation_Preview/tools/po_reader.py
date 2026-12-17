"""Offline purchase-order reader; no database, no posting, no OCR."""
import argparse, datetime as dt, decimal, json, re, sys, unicodedata as ud
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parent))
import po_line_check
D = decimal.Decimal
# ABC/TCVN3 single-byte lowercase glyphs; uppercase untoned special letters.
LOW = 'àáảãạăằắẳẵặâầấẩẫậèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵđ'
GLYPHS = 'µ¸¶·¹¨»¾¼½Æ©ÇÊÈÉËÌÐÎÏÑªÒÕÓÔÖ×ÝØÜÞßãáâä«åèæçé¬êíëìîïóñòô\u00adõøö÷ùúýûüþ®'
UP = 'ĂÂÊÔƠƯĐ'; UPGLYPHS = '¡¢£¤¥¦§'
ENC = dict(zip(LOW + UP, GLYPHS + UPGLYPHS, strict=True)); DEC = {v:k for k,v in ENC.items()}
MARKERS = set('«µ¨©ª¬®¡¢£¤¥¦§¸¶·¹»¾¼½')
class POError(ValueError): pass

def legacy_encode(s):
    out=[]; folded=False
    for c in ud.normalize('NFC',s):
        if c in ENC: out.append(ENC[c])
        elif c.lower() in ENC:
            # Classic .VnTime lowercase glyphs avoid control-byte uppercase TCVN variants.
            out.append(ENC[c.lower()]); folded=True
        elif 32 <= ord(c) <= 126: out.append(c)
        else: raise POError('Unsupported character for classic ABC/TCVN3: U+%04X' % ord(c))
    return ''.join(out),folded

def vendor_decode(s,mode='auto'):
    if mode=='auto': mode='tcvn3' if any(c in MARKERS for c in s) else 'unicode'
    if mode=='tcvn3':
        # Reject unsupported mixed Unicode/legacy characters rather than corrupt a name.
        if any(ord(c)>127 and c not in DEC for c in s): raise POError('Mixed/unsupported vendor encoding; review source.')
        return ''.join(DEC.get(c,c) for c in s),s,mode,False
    u=ud.normalize('NFC',s); g,folded=legacy_encode(u); return u,g,mode,folded

def one(values,name):
    if len(values)!=1: raise POError(f'Expected exactly one {name}; found {len(values)}.')
    return values[0]

def date(s):
    try: return dt.datetime.strptime(s,'%d/%m/%Y').date()
    except ValueError as e: raise POError('Invalid date: '+s) from e

MONEY=r'(?:\d{1,3}(?:\.\d{3})+|\d+)'
QTY=r'\d+(?:,\d{1,3})?'
ROW=re.compile(r'^\s*(\d+)\s{2,}(.+?)\s{2,}(\S+(?: \S+)*)\s{2,}('+QTY+r')\s{2,}('+MONEY+r')\s{2,}('+MONEY+r')(?:\s{2,}(.*?))?\s*$')

# Alternate layout observed in twinBASIC error: quantity and unit touch,
# and the warehouse precedes the last two money columns.
ROW_QTY_FIRST = re.compile(r'^\s*(\d+)\s{2,}(.+?)\s{2,}('+QTY+r')\s*([^\W\d_]+(?:[ /.-][^\W\d_]+)*)\s+(Kho .+?)\s+('+MONEY+r')\s+('+MONEY+r')\s*$')

def receipt_description(rows, order, order_date):
    # Preserve exact names, do not guess abbreviations or quantities. Keep complete names
    # within the observed varchar(250) limit; always retain the date and PO on fallback.
    names = list(dict.fromkeys(r['name'].strip() for r in rows))
    names = [n[:1].lower() + n[1:] for n in names]
    desc = f"Nhập kho hàng {', '.join(names)} ngày {order_date:%d/%m/%Y}"
    if len(legacy_encode(desc)[0]) <= 250:
        return desc
    return f'Nhập kho hàng theo PO {order} - ngày {order_date:%d/%m/%Y}'

def parse(text,mode='auto'):
    text=ud.normalize('NFC',text).replace('\u00a0',' ')
    order,date_s=one(re.findall(r'(?im)^\s*Order\s*No\s*:\s*(\d{1,3}(?:,\d{3})+|\d+)\s+Ngày\s*:\s*(\d{1,2}/\d{1,2}/\d{4})\s*$',text),'Order No / order date')
    order=order.replace(',',''); d=date(date_s)
    vendor=one(re.findall(r'(?im)^\s*To\s*:\s*([^\n\r]+?)\s*$',text),'vendor To')
    vu,vg,mode,folded=vendor_decode(vendor.strip(),mode)
    delivery=date(one(re.findall(r'(?im)^\s*-?\s*Ngày giao\s*:\s*(\d{1,2}/\d{1,2}/\d{4})\s*$',text),'delivery date'))
    if delivery<d: raise POError('Delivery date precedes order date.')
    total_s=one(re.findall(r'(?im)^\s*Total\s*:\s*('+MONEY+r')\s*$',text),'Total')
    money=lambda x:int(x.replace('.',''))
    total=money(total_s)
    # Exactly one table; never infer an actual received quantity from a PO.
    lines=text.splitlines(); start=one([i for i,l in enumerate(lines) if re.search(r'\bSTT\b',l) and 'Số Lượng' in l and 'Đơn Giá' in l],'table header')
    end=one([i for i,l in enumerate(lines) if re.match(r'\s*Total\s*:',l,re.I)],'table end')
    if end<=start: raise POError('Invalid table boundaries.')
    rows=[]; alternate_warehouse_column=None
    for l in lines[start+1:end]:
        if not l.strip(): continue
        m=ROW.fullmatch(l)
        alt=ROW_QTY_FIRST.fullmatch(l) if not m else None
        if m or alt:
            if m:
                n,name,unit,q,p,a,warehouse=m.groups()
                alternate_warehouse_column=None
            else:
                n,name,q,unit,warehouse,p,a=alt.groups()
                alternate_warehouse_column=alt.start(5)
            n=int(n); q=D(q.replace(',','.')); p=money(p); a=money(a)
            if n!=len(rows)+1 or q<=0 or p<0 or q*p!=D(a): raise POError(f'Invalid sequence/amount at line {n}.')
            if not warehouse or not warehouse.strip().startswith('Kho '): raise POError(f'Missing/unexpected warehouse on line {n}; review PDF.')
            if re.match(r'^\s*\d',warehouse): raise POError('Unexpected receipt columns; review PDF.')
            rows.append(dict(n=n,name=name.strip(),unit=unit.strip(),qty=str(q),price=p,amount=a,warehouse=warehouse.strip()))
        elif re.match(r'^\s*\d',l): raise POError('Unparsed item row: '+l.strip())
        elif rows:
            # Only the warehouse column is allowed to wrap in the supported templates.
            indent=len(l)-len(l.lstrip())
            aligned=alternate_warehouse_column is not None and abs(indent-alternate_warehouse_column)<=3 and re.fullmatch(r'[^\W\d_]+(?:[ /.-][^\W\d_]+)*',l.strip())
            if indent<75 and not aligned: raise POError('Unexpected wrapped row; review PDF.')
            rows[-1]['warehouse']+=' '+l.strip()
        elif not ('Tên Hàng' in l or 'nhận' in l or 'lệch' in l): raise POError('Unexpected header continuation.')
    if not rows or sum(r['amount'] for r in rows)!=total: raise POError('Line total does not match PO total.')
    desc=receipt_description(rows, order, d)
    dg,df=legacy_encode(desc)
    lines=[]
    for r in rows:
        name,nf=legacy_encode(r['name']); unit,uf=legacy_encode(r['unit']); wh,wf=legacy_encode(r['warehouse']); folded |= nf or uf or wf
        if any(' | ' in field for field in (name, unit, wh)):
            raise POError('Ambiguous item delimiter; review PDF.')
        lines.append(f"{r['n']} | {name} | {unit} | {r['qty']} | {r['price']} | {r['amount']} | {wh}")
    return dict(order=order,order_date=d.strftime('%d/%m/%Y'),delivery_date=delivery.strftime('%d/%m/%Y'),period=d.strftime('%Y%m'),vendor_unicode=vu,vendor_legacy=vg,vendor_mode=mode,description=desc,description_legacy=dg,total=total,rows=rows,rows_legacy='\r\n'.join(lines),case_folded=bool(folded or df))

def read_pdf(path):
    from pypdf import PdfReader
    if path.stat().st_size>20*1024*1024: raise POError('PDF exceeds preview limit (20 MiB).')
    reader=PdfReader(str(path),strict=False)
    if reader.is_encrypted: raise POError('Encrypted PDF is not supported.')
    if len(reader.pages)!=1: raise POError('Preview supports one-page PO only; review multi-page document manually.')
    text=reader.pages[0].extract_text(extraction_mode='layout') or ''
    if not text.strip(): raise POError('No selectable text; scanned PDF not supported.')
    return text

def norm(s):
    return ' '.join(ud.normalize('NFC',s).casefold().split())

def load_reference(path):
    # Explicitly offline, single-property snapshot. No database access.
    if path is None or not path.exists(): return None
    if path.stat().st_size>5*1024*1024: raise POError('Reference snapshot too large.')
    data=json.loads(path.read_text(encoding='utf-8-sig'))
    if not isinstance(data,dict) or type(data.get('schema')) is not int or data.get('schema') not in (1,2) or not isinstance(data.get('vendors'),list) or not isinstance(data.get('orders'),list): raise POError('Invalid reference schema.')
    codes=set(); orders=set()
    for v in data['vendors']:
        if not isinstance(v,dict) or not isinstance(v.get('code'),str) or not re.fullmatch(r'[A-Za-z0-9_.-]{1,64}',v['code']) or not isinstance(v.get('name'),str) or not norm(v['name']): raise POError('Invalid vendor in reference.')
        if v['code'] in codes: raise POError('Duplicate vendor code in reference.')
        codes.add(v['code'])
    for o in data['orders']:
        if not isinstance(o,dict) or not isinstance(o.get('order'),str) or not re.fullmatch(r'[0-9]+',o['order']) or o.get('vendor_code') not in codes or not isinstance(o.get('date'),str) or type(o.get('total')) is not int or o['total']<0 or not isinstance(o.get('rows'),list) or not o['rows']: raise POError('Invalid order in reference.')
        date(o['date'])
        if o['order'] in orders: raise POError('Duplicate order in reference.')
        orders.add(o['order'])
        if sum(row_key(r)[4] for r in o['rows'])!=o['total']: raise POError('Reference order total mismatch.')
    if data['schema']==2: po_line_check.validate_snapshot(data)
    return data

def row_key(r):
    if not isinstance(r,dict) or any(not isinstance(r.get(k),str) or not norm(r[k]) for k in ('name','unit','warehouse')) or not isinstance(r.get('qty'),str) or type(r.get('price')) is not int or type(r.get('amount')) is not int: raise POError('Invalid reference item.')
    try: q=D(r['qty'])
    except decimal.InvalidOperation as e: raise POError('Invalid reference quantity.') from e
    if not q.is_finite() or q<=0 or r['price']<0 or q*r['price']!=r['amount']: raise POError('Invalid reference amount.')
    return (norm(r['name']),norm(r['unit']),q,r['price'],r['amount'],norm(r['warehouse']))

def match_reference(p, ref):
    if ref is None: return 'NO_REFERENCE',''
    vendors=[v for v in ref['vendors'] if norm(v['name'])==norm(p['vendor_unicode'])]
    if not vendors: return 'VENDOR_NOT_FOUND',''
    if len(vendors)!=1: return 'VENDOR_AMBIGUOUS',''
    code=vendors[0]['code']; orders=[o for o in ref['orders'] if o['order']==p['order']]
    if not orders: return 'PO_NOT_FOUND',code
    o=orders[0]
    if o['vendor_code']!=code: return 'PO_VENDOR_MISMATCH',code
    if date(o['date'])!=date(p['order_date']): return 'PO_DATE_MISMATCH',code
    if o['total']!=p['total']: return 'PO_TOTAL_MISMATCH',code
    if sorted(map(row_key,o['rows']))!=sorted(map(row_key,p['rows'])): return 'PO_ITEMS_MISMATCH',code
    return 'MATCHED_SNAPSHOT',code

def hex_glyph(s): return s.encode('latin-1').hex().upper()
def utf16_hex(s): return s.encode('utf-16-be').hex().upper()

def protocol(p, reference=None, version=1):
    # ASCII only: VB6 decodes glyph bytes into Unicode code points, not system ANSI.
    fields=['SMILEPO1',p['order'],p['order_date'],p['delivery_date'],p['period'],hex_glyph(p['vendor_legacy']),hex_glyph(p['description_legacy']),str(p['total']),str(len(p['rows'])),hex_glyph(p['rows_legacy']),p['vendor_mode'],'1' if p['case_folded'] else '0']
    if version in (2,3,4):
        fields[0]='SMILEPO'+str(version)
        status,code=match_reference(p,reference)
        details=[]
        if version in (3,4):
            if status=='MATCHED_SNAPSHOT' and reference.get('schema')==2:
                status,details=po_line_check.assess(p,reference,code)
            elif status=='MATCHED_SNAPSHOT':
                details=['Legacy reference: line status and remaining quantity not verified.']
            else:
                details=['No verified line mapping; review required.']
        fields.extend((status,code))
        if version in (3,4): fields.append(hex_glyph('\r\n'.join(details)))
    if version==4:
        unicode_rows='\r\n'.join(f"{r['n']} | {r['name']} | {r['unit']} | {r['qty']} | {r['price']} | {r['amount']} | {r['warehouse']}" for r in p['rows'])
        fields.extend(utf16_hex(x) for x in (p['vendor_unicode'],p['description'],unicode_rows))
    return '\n'.join(fields)+'\n' 

def main():
    a=argparse.ArgumentParser(); a.add_argument('pdf',type=Path); a.add_argument('out',type=Path); a.add_argument('--vendor-mode',choices=['auto','unicode','tcvn3'],default='auto'); a.add_argument('--reference',type=Path); a.add_argument('--protocol',type=int,choices=[1,2,3,4],default=1); args=a.parse_args()
    try: result=protocol(parse(read_pdf(args.pdf),args.vendor_mode),load_reference(args.reference),args.protocol); code=0
    except Exception as e:
        message=str(e).replace('\r',' ').replace('\n',' ')[:500]
        result='ERROR\n'+('U16:'+utf16_hex(message) if args.protocol==4 else message.encode('ascii','backslashreplace').decode('ascii'))+'\n'; code=2
    args.out.write_text(result,encoding='ascii'); return code
if __name__=='__main__': sys.exit(main())
