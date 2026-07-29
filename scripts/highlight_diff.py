import openpyxl
from openpyxl.styles import PatternFill
from pathlib import Path

OUTPUT = Path(__file__).parent.parent / 'output'

yellow_fill = PatternFill(start_color='FFFFFF00', end_color='FFFFFF00', fill_type='solid')

# Load both GG files
wb_old = openpyxl.load_workbook(OUTPUT / 'GG20260612.xlsx', data_only=True)
ws_old = wb_old['Sheet1']
wb_new = openpyxl.load_workbook(OUTPUT / 'GG20260613.xlsx')
ws_new = wb_new['Sheet1']

# Extract old GG data: (pn[:10], vin[:17], req_type) -> qty
old_data = {}
for r in range(2, ws_old.max_row + 1):
    seq = ws_old.cell(row=r, column=1).value
    if seq is None or not str(seq).strip().isdigit():
        continue
    req_type = str(ws_old.cell(row=r, column=4).value or '')
    pn = str(ws_old.cell(row=r, column=9).value or '').strip()
    vin = str(ws_old.cell(row=r, column=5).value or '').strip()
    qty = ws_old.cell(row=r, column=14).value or 0
    key = (pn[:10], vin[:17], req_type[:4])
    old_data[key] = qty

# Compare with new GG
diffs = 0
for r in range(2, ws_new.max_row + 1):
    seq = ws_new.cell(row=r, column=1).value
    if seq is None or not str(seq).strip().isdigit():
        continue
    req_type = str(ws_new.cell(row=r, column=4).value or '')
    pn = str(ws_new.cell(row=r, column=9).value or '').strip()
    vin = str(ws_new.cell(row=r, column=5).value or '').strip()
    qty = ws_new.cell(row=r, column=14).value or 0
    key = (pn[:10], vin[:17], req_type[:4])

    old_qty = old_data.get(key)
    if old_qty is not None and old_qty != qty:
        ws_new.cell(row=r, column=14).fill = yellow_fill
        name = str(ws_new.cell(row=r, column=10).value or '')[:30]
        print('Seq#%s [%s] %s | VIN:%s | 旧:%s -> 新:%s' % (
            seq, req_type, name, vin[:20], old_qty, qty))
        diffs += 1

# Also highlight new entries not in old GG
new_count = 0
for r in range(2, ws_new.max_row + 1):
    seq = ws_new.cell(row=r, column=1).value
    if seq is None or not str(seq).strip().isdigit():
        continue
    req_type = str(ws_new.cell(row=r, column=4).value or '')
    pn = str(ws_new.cell(row=r, column=9).value or '').strip()
    vin = str(ws_new.cell(row=r, column=5).value or '').strip()
    key = (pn[:10], vin[:17], req_type[:4])
    if key not in old_data and '缺陷' in req_type:
        ws_new.cell(row=r, column=14).fill = yellow_fill
        name = str(ws_new.cell(row=r, column=10).value or '')[:30]
        qty = ws_new.cell(row=r, column=14).value or 0
        print('NEW Seq#%s [%s] %s | VIN:%s | Qty:%s' % (seq, req_type, name, vin[:20], qty))
        new_count += 1

wb_new.save(OUTPUT / 'GG20260613.xlsx')
print()
print('数量差异: %d | 新增需求: %d' % (diffs, new_count))
print('黄色标记已写入 GG20260613.xlsx')
