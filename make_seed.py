"""Build seed-data.js (old months + Data ledger) from the original เบิกค่าโรงแรม Excel file.
Mirrors importBuf() in app.js."""
import sys, json, re, datetime, openpyxl
src, out = sys.argv[1], sys.argv[2]
MS = ['มค', 'กพ', 'มีค', 'เมย', 'พค', 'มิย', 'กค', 'สค', 'กย', 'ตค', 'พย', 'ธค']
wb = openpyxl.load_workbook(src, data_only=True)
m = re.search(r'Y(\d{4})', src)
year = int(m.group(1)) if m else datetime.date.today().year

def key(v):
    return v.strftime('%Y-%m-%d') if isinstance(v, datetime.datetime) else ''
def txt(v):
    if v is None: return ''
    if isinstance(v, datetime.datetime): return key(v)
    return str(v).strip()
def num(v):
    try: return float(v)
    except (TypeError, ValueError): return 0.0
def clean(n):
    return int(n) if n == int(n) else n

entries, ledger, seq = [], [], 1
for ws in wb.worksheets:
    norm = re.sub(r'[.\s]', '', ws.title)
    if norm in MS and 'ลำดับ' in txt(ws['A1'].value):
        month = f'{year}-{MS.index(norm) + 1:02d}'
        for r in range(2, ws.max_row + 1):
            g = lambda c: ws.cell(r, c).value
            name = txt(g(3))
            if not name: continue
            qty, price, tot = num(g(6)), num(g(7)), num(g(8))
            typ = 'car' if name.lower() == 'car' else 'fuel' if name.startswith('น้ำมัน') else 'hotel'
            entries.append({'id': f'seed{seq}', 'seq': seq, 'month': month, 'type': typ, 'date': key(g(2)),
                'name': 'Car' if typ == 'car' else name, 'place': txt(g(4)), 'detail': txt(g(5)),
                'qty': clean(qty or 1), 'price': clean(price or (tot / qty if qty else tot) or 0),
                'sent': key(g(9)), 'paid': key(g(10)), 'from': '', 'to': '', 'cfrom': '', 'cto': '', 'seed': True})
            seq += 1
    if ws.title.lower() == 'data':
        last = ''
        for r in range(3, ws.max_row + 1):
            b, amt = ws.cell(r, 2).value, num(ws.cell(r, 3).value)
            if not amt: continue
            last = key(b) or last  # rows without a date (e.g. "กิน") keep the previous row's date
            ledger.append({'id': f'seedL{seq}', 'seq': seq, 'date': last,
                'note': txt(ws.cell(r, 4).value) if isinstance(b, datetime.datetime) else txt(b),
                'amt': clean(amt), 'xlsx': True, 'manual': True})
            seq += 1

# every month before the current one is already claimed and paid (user's decision, 4 Dec 2026):
# rows with no sent/paid date get the receipt date (or the month's last day when there is none)
import calendar
cutoff = datetime.date.today().strftime('%Y-%m')
for e in entries:
    if e['month'] >= cutoff: continue
    y, mo = map(int, e['month'].split('-'))
    when = e['date'] or f"{e['month']}-{calendar.monthrange(y, mo)[1]:02d}"
    if not e['sent']: e['sent'] = e['paid'] or when; e['assumed'] = True
    if not e['paid']: e['paid'] = e['sent']; e['assumed'] = True

# car/fuel already paid were entered in the ledger by hand: don't auto-add them again
for e in entries:
    if e['paid'] and e['type'] in ('car', 'fuel') and ledger: e['noLedger'] = True

data = {'version': 2, 'source': src.replace('\\', '/').split('/')[-1], 'year': year, 'entries': entries, 'ledger': ledger}
with open(out, 'w', encoding='utf-8') as f:
    f.write('/* ข้อมูลเดือนเก่าจากไฟล์ต้นฉบับ — สร้างโดย make_seed.py, แอปโหลดให้ครั้งแรกที่เปิด */\n')
    f.write('window.SEED_DATA = ' + json.dumps(data, ensure_ascii=False, indent=0) + ';\n')
print(len(entries), 'entries,', len(ledger), 'ledger rows, months:', sorted({e['month'] for e in entries}))
print('unpaid', [(e['month'], e['name']) for e in entries if not e['paid']], 'assumed', sum(1 for e in entries if e.get('assumed')))
print('total', sum(e['qty'] * e['price'] for e in entries), 'ledger balance', sum(l['amt'] for l in ledger))
