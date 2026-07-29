"""GG回写脚本：将用户确认的GG数据写回spare parts的tracking列"""
import openpyxl
from openpyxl.styles import PatternFill
from collections import defaultdict
from datetime import datetime
from pathlib import Path

PROJECT = Path(__file__).parent.parent
DATA = PROJECT / 'data'
OUTPUT = PROJECT / 'output'
GG_DATE = '20260720'

# Load GG (user-confirmed version)
gg_path = OUTPUT / f'GG{GG_DATE}_v2.xlsx'
if not gg_path.exists():
    gg_path = OUTPUT / f'GG{GG_DATE}.xlsx'
if not gg_path.exists():
    gg_path = OUTPUT / f'GG{GG_DATE}-最终版.xlsx'
print(f'Reading GG: {gg_path}')
wb_gg = openpyxl.load_workbook(gg_path)
ws_gg = wb_gg.active

# Extract 60-缺陷补发 rows with PN, VIN, qty
air_rows = []
for r in range(2, ws_gg.max_row + 1):
    row_type = str(ws_gg.cell(row=r, column=4).value or '')
    if '缺陷' not in row_type:
        continue
    pn = str(ws_gg.cell(row=r, column=9).value or '').strip()
    vin = str(ws_gg.cell(row=r, column=5).value or '').strip()
    qty = ws_gg.cell(row=r, column=13).value or 0
    remark = str(ws_gg.cell(row=r, column=16).value or '').strip()
    air_rows.append({'pn': pn, 'vin': vin, 'qty': int(qty), 'remark': remark})
    print(f'  GG air row: PN={pn[:30]}, VIN={vin[:20]}, qty={qty}')

# Load shipments for tracing lookup (when qty=0)
wb_ship = openpyxl.load_workbook(DATA / '✅补发任务跟进.xlsx', data_only=True)
ws_ship = wb_ship[wb_ship.sheetnames[0]]

ship_by_pn = defaultdict(list)
for row in ws_ship.iter_rows(min_row=2, max_row=ws_ship.max_row, values_only=True):
    pn = str(row[0]).strip() if row[0] else ''
    ship_type = str(row[17]).strip() if row[17] else ''
    if not pn or '备件' not in ship_type:
        continue
    status = str(row[10]).strip() if row[10] else ''
    if status == 'Arrived':
        continue
    eta = row[14]
    tracing = str(row[11]).strip() if row[11] else ''
    ship_by_pn[pn].append({'eta': eta, 'tracing': tracing})

def find_earliest_tracing(pn):
    """Find earliest ETA tracing for a PN (not arrived, 备件发运 only)"""
    key13 = pn[:13]
    candidates = ship_by_pn.get(key13, [])
    if not candidates:
        key10 = pn[:10]
        candidates = ship_by_pn.get(key10, [])
    # Also try broader match
    if not candidates:
        for k, v in ship_by_pn.items():
            if pn[:10] in k or k in pn[:10]:
                candidates = v
                break
    with_eta = [s for s in candidates if isinstance(s['eta'], datetime)]
    if with_eta:
        earliest = min(with_eta, key=lambda s: s['eta'])
        return earliest['tracing']
    return None

# Match and generate tracking values: (pn, vin[:17]) -> tracking_value
tracking_map = {}
for air in air_rows:
    if air['qty'] > 0:
        tracking_map[(air['pn'], air['vin'][:17])] = f'GG{GG_DATE}'
        print(f'  -> GG{GG_DATE}: {air["pn"][:25]} / {air["vin"][:17]}')
    else:
        tracing = find_earliest_tracing(air['pn'])
        if tracing:
            tracking_map[(air['pn'], air['vin'][:17])] = tracing
            print(f'  -> tracing {tracing}: {air["pn"][:25]} / {air["vin"][:17]}')
        else:
            print(f'  [WARN] No tracing found for: {air["pn"]} / {air["vin"][:17]}')
            tracking_map[(air['pn'], air['vin'][:17])] = f'GG{GG_DATE}'

# Process spare parts files
orange_fill = PatternFill(start_color='FF948A54', end_color='FF948A54', fill_type='solid')

sp_files = sorted(DATA.glob('spare parts*.xlsx'))
if not sp_files:
    print('ERROR: No spare parts files found in data/')
    exit(1)

for sp_path in sp_files:
    sp_name = sp_path.name
    print(f'\nProcessing: {sp_name}')
    wb_sp = openpyxl.load_workbook(sp_path)
    ws_sp = wb_sp['Ordered Parts']

    # Clear old marker fill
    old_marker_row = 1
    for r in range(2, ws_sp.max_row + 1):
        cell = ws_sp.cell(row=r, column=21)
        try:
            if cell.fill.start_color.rgb == 'FF948A54':
                old_marker_row = r
        except:
            pass
    if old_marker_row > 1:
        ws_sp.cell(row=old_marker_row, column=21).fill = PatternFill(fill_type=None)
        print(f'  Old marker at row {old_marker_row} cleared')

    updated = 0
    max_updated_row = 0
    for r in range(2, ws_sp.max_row + 1):
        pn_cell = ws_sp.cell(row=r, column=18)
        if pn_cell.font and pn_cell.font.strike:
            continue

        verified_pn = str(pn_cell.value or '').strip()
        if not verified_pn or verified_pn == 'None':
            continue

        vin_cell = ws_sp.cell(row=r, column=6)
        vin = str(vin_cell.value or '').strip()

        # Match by PN + VIN
        matched_tracking = None
        for gg_pn, gg_vin in tracking_map:
            if gg_vin == vin[:17]:
                pns_in_cell = [p.strip() for p in verified_pn.split('\n') if p.strip()]
                if not pns_in_cell:
                    pns_in_cell = [verified_pn]
                for cell_pn in pns_in_cell:
                    if cell_pn == gg_pn or gg_pn == cell_pn or gg_pn in cell_pn or cell_pn in gg_pn:
                        matched_tracking = tracking_map[(gg_pn, gg_vin)]
                        break
            if matched_tracking:
                break

        if matched_tracking:
            tracking_cell = ws_sp.cell(row=r, column=21)
            tracking_cell.value = matched_tracking
            updated += 1
            max_updated_row = max(max_updated_row, r)
            print(f'  Row {r}: {verified_pn[:30]} -> {matched_tracking}')

    # Move marker to max updated row
    if max_updated_row > 0:
        ws_sp.cell(row=max_updated_row, column=21).fill = orange_fill
        print(f'  Marker moved to row {max_updated_row}')

    wb_sp.save(sp_path)
    print(f'Saved: {sp_name} ({updated} rows updated)')

print(f'\n=== Writeback complete ===')
print(f'Total air rows: {len(air_rows)}')
print(f'GG batch: GG{GG_DATE}')
print(f'Updated: {len(sp_files)} file(s)')
print(f'Tracking written: {len(tracking_map)} entries')
