import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

PROJECT = Path(__file__).parent.parent
DATA = PROJECT / 'data'
OUTPUT = PROJECT / 'output'

TODAY = datetime(2026, 7, 20)
TWO_WEEKS = TODAY + timedelta(days=14)

# Styles
thin_border = Border(
    left=Side(style='thin', color='FF1F2329'),
    right=Side(style='thin', color='FF1F2329'),
    top=Side(style='thin', color='FF1F2329'),
    bottom=Side(style='thin', color='FF1F2329'),
)
header_fill = PatternFill(start_color='FFD9F3FD', end_color='FFD9F3FD', fill_type='solid')
header_font = Font(bold=True, size=10)
data_font = Font(size=10)
center_align = Alignment(horizontal='center', vertical='center', wrap_text=False)
left_align = Alignment(horizontal='left', vertical='center', wrap_text=False)

# Load spare parts
wb_sp = openpyxl.load_workbook(DATA / 'spare parts.xlsx', data_only=True)
ws_sp = wb_sp['Ordered Parts']
print('spare parts rows:', ws_sp.max_row)

# Find last processed row marker (FF948A54 on tracking column = col 21)
last_processed = 1  # default: process from row 2
for r in range(2, ws_sp.max_row + 1):
    cell = ws_sp.cell(row=r, column=21)
    try:
        if cell.fill.start_color.rgb == 'FF948A54':
            last_processed = r
    except:
        pass
print(f'Last processed marker at row: {last_processed} (processing from row {last_processed + 1})')

demands = []
for r in range(last_processed + 1, ws_sp.max_row + 1):
    # Check strikethrough on verified PN column (deleted rows)
    pn_cell = ws_sp.cell(row=r, column=18)
    if pn_cell.font and pn_cell.font.strike:
        continue

    # Check tracking column
    tracking_cell = ws_sp.cell(row=r, column=21)
    tracking = tracking_cell.value
    if tracking and str(tracking).strip():
        continue

    verified_pn = pn_cell.value
    if not verified_pn or str(verified_pn).strip() == 'None' or not str(verified_pn).strip():
        continue

    order_date = ws_sp.cell(row=r, column=2).value
    pn_raw = str(verified_pn).strip()
    if '5210100EA1' in pn_raw: continue
    # Split multi-PN entries
    pns = []
    for p in pn_raw.split('\n'):
        p = p.strip()
        if p and p != 'None' and len(p) > 2:
            pns.append(p)
    if not pns:
        pns = [pn_raw]

    vin = str(ws_sp.cell(row=r, column=6).value or '').strip()
    car = str(ws_sp.cell(row=r, column=7).value or '').strip() or 'G6'
    name_cn = str(ws_sp.cell(row=r, column=19).value or '').strip()
    if not name_cn or name_cn == 'None':
        name_cn = str(ws_sp.cell(row=r, column=8).value or '').strip()
    name_en = str(ws_sp.cell(row=r, column=20).value or '').strip()
    qty = ws_sp.cell(row=r, column=10).value or 1
    claim = str(ws_sp.cell(row=r, column=14).value or '').strip()
    if claim == 'None': claim = ''
    desc = str(ws_sp.cell(row=r, column=15).value or '').strip()
    if desc == 'None': desc = ''
    resp = 'MSF' if claim == 'MSF' else ''

    xp_comment = str(ws_sp.cell(row=r, column=17).value or '').strip()
    if xp_comment == 'None': xp_comment = ''

    for p in pns:
        demands.append({'pn':p,'vin':vin,'car_model':car,'name_cn':name_cn,'name_en':name_en,
            'qty':qty,'claim':claim,'desc':desc,'responsible':resp,'order_date':order_date,
            'xp_comment':xp_comment})

# Dedup by (pn, vin, claim)
seen = set(); unique = []
for d in demands:
    key = (d['pn'], d['vin'][:17], d['claim'])
    if key not in seen: seen.add(key); unique.append(d)
demands = unique

# Load shipments - separate 备件 and ALL
wb_ship = openpyxl.load_workbook(DATA / '✅补发任务跟进.xlsx', data_only=True)
ws_ship = wb_ship[wb_ship.sheetnames[0]]

ship_by_pn = defaultdict(list)      # 备件发运 only
all_ship_by_pn = defaultdict(list)  # ALL types (备件 + 质损)

for row in ws_ship.iter_rows(min_row=2, max_row=ws_ship.max_row, values_only=True):
    pn = str(row[0]).strip() if row[0] else ''
    ship_type = str(row[17]).strip() if row[17] else ''
    if not pn: continue
    entry = {
        'demand': row[3] or 0, 'delivered': row[4] or 0,
        'status': str(row[10]).strip() if row[10] else '',
        'transport': str(row[9]).strip() if row[9] else '',
        'eta': row[14], 'arrived': row[15],
        'tracing': str(row[11]).strip() if row[11] else '',
        'batch': str(row[6]).strip() if row[6] else '',
        'ship_type': ship_type,
    }
    # Key: base part number up to version (e.g. 7305002FJ1-00)
    # -00 = same version family, -01/-02 = different colors → separate
    base = pn[:13] if len(pn) >= 13 else pn[:10]
    all_ship_by_pn[base].append(entry)
    if '备件' in ship_type:
        ship_by_pn[base].append(entry)

def find_candidates(pn, pool):
    # Exact match on base (first 13 chars = up to -XX version)
    key = pn[:13] if len(pn) >= 13 else pn[:10]
    candidates = pool.get(key, [])
    if not candidates:
        # Fallback: same family, broader match on first 10 chars
        key10 = pn[:10]
        candidates = pool.get(key10, [])
    return candidates

def analyze(pn, demand_qty):
    """Returns all info needed for GG row."""
    candidates = find_candidates(pn, ship_by_pn)
    all_candidates = find_candidates(pn, all_ship_by_pn)

    # Not arrived yet: all 备件发运 not in "Arrived" status
    not_arrived = [s for s in candidates if s['status'] != 'Arrived']

    # In transit (has_been_shipped) for coverage check
    # Sea freight: add 2 weeks to ETA
    def effective_eta(s):
        if not isinstance(s['eta'], datetime):
            return None
        if s['transport'] == 'By Sea':
            return s['eta'] + timedelta(days=14)
        return s['eta']

    in_transit = [s for s in candidates if s['status'] == 'has been shipped']
    in_2w = [s for s in in_transit if effective_eta(s) and TODAY <= effective_eta(s) <= TWO_WEEKS]
    in_later = [s for s in in_transit if effective_eta(s) and effective_eta(s) > TWO_WEEKS]
    in_past = [s for s in in_transit if effective_eta(s) and effective_eta(s) < TODAY]  # ETA passed
    in_no_eta = [s for s in in_transit if not effective_eta(s)]

    # 备件需求: sum of demand qty from ALL 备件发运 not yet arrived
    spare_demand_total = sum(s['demand'] for s in not_arrived)

    total_in_2w = sum(s['demand'] for s in in_2w)
    total_in_past = sum(s['demand'] for s in in_past)
    total_in_transit_delivered = sum(s['delivered'] for s in in_transit)

    # Coverage: in_2w (arriving soon) + in_past (overdue, should arrive any day)
    can_cover = (total_in_2w + total_in_past) >= demand_qty

    best_eta = None
    all_with_eta = [s for s in in_transit if effective_eta(s)]
    if all_with_eta:
        best_eta = min(effective_eta(s) for s in all_with_eta)

    transports = set(s['transport'] for s in in_transit)

    # Covering tracings (in_past first since overdue, then in_2w)
    covering_tracings = []
    remaining_qty = demand_qty
    for s in sorted(in_past + in_2w, key=lambda x: effective_eta(x) or datetime(2099,1,1)):
        if remaining_qty <= 0: break
        covering_tracings.append(s['tracing'])
        remaining_qty -= s['demand']

    # Judgment: 在途 from 备件, 已到 from ALL (备件+质损)
    parts = []
    if total_in_2w > 0: parts.append('在途%d(2周内)' % total_in_2w)
    later_total = sum(s['demand'] for s in in_later)
    if later_total > 0: parts.append('在途%d(>2周)' % later_total)
    no_eta_total = sum(s['demand'] for s in in_no_eta)
    if no_eta_total > 0: parts.append('在途%d(无ETA)' % no_eta_total)
    past_total = sum(s['demand'] for s in in_past)
    if past_total > 0: parts.append('在途%d(ETA已过)' % past_total)
    # Also count pending (status empty, not yet shipped)
    pending = [s for s in candidates if s['status'] not in ('Arrived', 'has been shipped')]
    pending_total = sum(s['demand'] for s in pending)
    if pending_total > 0: parts.append('待发%d' % pending_total)

    # All arrived (备件+质损) for total consumption view
    all_arrived = [s for s in all_candidates if s['status'] == 'Arrived']
    total_all_arrived = sum(s['demand'] for s in all_arrived)
    if total_all_arrived > 0: parts.append('已到%d(全部)' % total_all_arrived)
    if not parts: parts.append('无记录')
    judgment = '; '.join(parts)

    return {
        'spare_demand_total': spare_demand_total,
        'in_transit_total': total_in_transit_delivered,
        'can_cover': can_cover,
        'best_eta': best_eta,
        'transports': transports,
        'covering_tracings': covering_tracings,
        'judgment': judgment,
    }

# Generate GG
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'Sheet1'

# Headers (23 cols, 需求数量=原始需求, 计划发出数量=实际发运数量)
headers = ['序号','添加人','责任方','补发类型','VIN No.','PM/QPF Number',
           '故障描述','车型','料号','名称','名称英文',
           '需求数量','计划发出数量','在途Tracing','发运需求','remark',
           '需求日期','备件需求','备件在途','运输方式','ETA','可否覆盖','判断依据']
widths = [5,7,8,11,20,15,15,5,20,25,35,8,10,30,8,40,10,8,8,8,10,8,35]

for i,(h,w) in enumerate(zip(headers,widths)):
    cell = ws.cell(row=1, column=i+1, value=h)
    cell.fill = header_fill; cell.font = header_font
    cell.border = thin_border; cell.alignment = center_align
    ws.column_dimensions[get_column_letter(i+1)].width = w

seq=0; r=2
for d in demands:
    info = analyze(d['pn'], d['qty'])
    car = d['car_model'] or 'G6'
    eta_str = info['best_eta'].strftime('%m/%d') if info['best_eta'] else '-'
    transport_str = '/'.join(info['transports']) if info['transports'] else '-'
    cover_str = 'Y' if info['can_cover'] else 'N'
    order_str = d['order_date'].strftime('%m/%d') if isinstance(d['order_date'], datetime) else '-'
    tracing_str = ', '.join(info['covering_tracings']) if info['covering_tracings'] else ''

    # 60-缺陷补发
    seq += 1
    hand = '手带' if '手带' in d.get('xp_comment','') else ''

    if d['pn'].startswith('9110300FF5'):
        air_qty = 0; air_method = ''; air_remark = '已确认无需发运'; air_tracing = ''
    elif info['can_cover']:
        air_qty = 0; air_method = '空运'; air_remark = '已在途可覆盖'; air_tracing = tracing_str
    else:
        air_qty = d['qty']; air_method = '空运'; air_remark = '需空运(无在途可覆盖)'; air_tracing = ''
    if hand: air_remark += ' 手带'

    row_data = [seq, '', d['responsible'], '60-缺陷补发', d['vin'], d['claim'], d['desc'], car, d['pn'],
                d['name_cn'], d['name_en'], d['qty'], air_qty, air_tracing, air_method, air_remark,
                order_str, info['spare_demand_total'], info['in_transit_total'],
                transport_str, eta_str, cover_str, info['judgment']]
    for c, val in enumerate(row_data):
        cell = ws.cell(row=r, column=c+1, value=val)
        cell.font = data_font; cell.border = thin_border
        cell.alignment = center_align if c in [0,1,2,3,7,11,12,13,14,16,17,18,19,20,21] else left_align
    r += 1

    # 20-备件补发 (skip for 9110300FF5)
    if d['pn'].startswith('9110300FF5'):
        continue

    seq += 1
    demand = d['qty']
    in_transit = info['spare_demand_total']

    # 20-备件补发数量规则（记忆版本）
    if info['can_cover']:
        sea_qty = 0; sea_remark = '已在途无需额外'
    elif in_transit > demand * 2:
        sea_qty = 0; sea_remark = '备件在途充足, 无需补发'
    elif in_transit >= demand:
        sea_qty = min(demand, 5)
        sea_remark = '在途充足, 维持库存补发'
    elif in_transit > 0:
        sea_qty = demand
        if sea_qty >= 1000: sea_qty = min(sea_qty, 100)
        sea_remark = '在途不足, 需海运补发'
    else:
        # 无记录默认5个 (2026-06-26); 大批量小件最多100个
        if demand >= 1000:
            sea_qty = 100
        else:
            sea_qty = 5
        sea_remark = '首次备件, 需海运'

    if hand: sea_remark += ' 手带'
    row_data = [seq, '', '', '20-备件补发', '', '', '', car, d['pn'], d['name_cn'], d['name_en'],
                0, sea_qty, '', '海运', sea_remark,
                order_str, info['spare_demand_total'], info['in_transit_total'],
                transport_str, eta_str, cover_str, info['judgment']]
    for c, val in enumerate(row_data):
        cell = ws.cell(row=r, column=c+1, value=val)
        cell.font = data_font; cell.border = thin_border
        cell.alignment = center_align if c in [0,1,2,3,7,11,12,13,14,16,17,18,19,20,21] else left_align
    r += 1

ws.freeze_panes = 'A2'
wb.save(OUTPUT / 'GG20260720_v3.xlsx')

air = sum(1 for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True)
          if '缺陷补发' in str(row[3]) and (row[12] or 0) > 0)
sea = sum(1 for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True)
          if '备件补发' in str(row[3]) and (row[12] or 0) > 0)
demand_count = sum(1 for row in ws.iter_rows(min_row=2, max_row=ws.max_row, values_only=True)
                   if '缺陷补发' in str(row[3]))
print('GG20260720_v3.xlsx: %d行 (%d条需求) | 需空运:%d | 需海运:%d | 可覆盖:%d' % (
    ws.max_row-1, demand_count, air, sea, demand_count-air))

# ---- 回写提醒 ----
# 规则：不能基于Claude生成的GG直接回写spare parts。
# 用户会手动修改GG，必须基于用户修改后的GG{YYYYMMDD}-最终版.xlsx再回写。
# 回写规则详见 memory/tracking-writeback-rules.md
print('[提醒] 请检查GG输出，修改确认后保存为 GG20260720_v3-最终版.xlsx，再运行回写脚本。')
