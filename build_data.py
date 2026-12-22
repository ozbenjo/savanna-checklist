import json, sys, openpyxl
# Reads equipment.xlsx and writes data.js (the list the app shows).
ws = openpyxl.load_workbook('equipment.xlsx', data_only=True).active
it = ws.iter_rows(values_only=True)
hdr = [str(c).strip() if c is not None else '' for c in next(it)]
def col(name, default):
    return hdr.index(name) if name in hdr else default
iN, iB, iL, iS, iC = col('שם הפריט',1), col('תיק',2), col('מיקום',3), col('מדף',4), col('הערות',5)
s = lambda v: str(v).strip() if v is not None else ''
rows = []
for n, r in enumerate(it, start=2):
    r = list(r) + [None] * 10
    name = s(r[iN])
    if not name:
        continue
    bag = s(r[iB]); bag = '' if bag == 'n/a' else bag
    loc = s(r[iL])
    if not loc:
        sys.exit('Row %d (%s) has no location (מיקום). Fix the Excel file and upload it again.' % (n, name))
    rows.append([loc, bag, name, s(r[iC]), s(r[iS])])
if not rows:
    sys.exit('No items found in equipment.xlsx')
open('data.js', 'w', encoding='utf-8').write('const D=' + json.dumps(rows, ensure_ascii=False, separators=(',', ':')) + ';\n')
print(len(rows), 'items written to data.js')
