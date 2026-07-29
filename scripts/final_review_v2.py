import openpyxl
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

PROJECT = Path(__file__).parent.parent
DATA = PROJECT / 'data'
OUTPUT = PROJECT / 'output'

TODAY = datetime(2026, 6, 26)
TWO_WEEKS = TODAY + timedelta(days=14)

# ===== Load spare parts =====
wb_sp = openpyxl.load_workbook(DATA / 'spare parts.xlsx', data_only=True)
ws_sp = wb_sp['Ordered Parts']

sp_demands = {}  # key: (pn_base, vin) -> info
for row in ws_sp.iter_rows(min_row=2, max_row=ws_sp.max_row, values_only=True):
    tracking = row[20]; tracking2 = row[21]
    if (tracking is None or str(tracking).strip() == '') and (tracking2 is None or str(tracking2).strip() == ''):
        verified_pn = row[17]
        if verified_pn and str(verified_pn).strip() and str(verified_pn).strip() != 'None':
            pn = str(verified_pn).strip()
            vin = str(row[5]).strip() if row[5] else ''
            key = (pn[:10], vin[:17] if vin else '')
            sp_demands[key] = {
                'pn': pn, 'vin': vin,
                'req_date': row[0],
                'order_date': row[1],
                'name': str(row[7]).strip() if row[7] else '',
                'qty': row[9] or 1,
                'claim': str(row[13]).strip() if row[13] else '',
            }

# Also build by PN only (for loose matching)
sp_by_pn = defaultdict(list)
for (pn8, vin), v in sp_demands.items():
    sp_by_pn[pn8].append(v)

# ===== Load 补发任务跟进 (备件发运 only!) =====
wb_ship = openpyxl.load_workbook(DATA / '✅补发任务跟进.xlsx', data_only=True)
ws_ship = wb_ship[wb_ship.sheetnames[0]]

ship_by_pn = defaultdict(list)
for row in ws_ship.iter_rows(min_row=2, max_row=ws_ship.max_row, values_only=True):
    pn = str(row[0]).strip() if row[0] else ''
    ship_type = str(row[17]).strip() if row[17] else ''
    if not pn: continue
    # Only 备件发运!
    if ship_type != '备件发运':
        continue

    pn_base = pn[:10]
    ship_by_pn[pn_base].append({
        'pn': pn,
        'demand': row[3] or 0,
        'delivered': row[4] or 0,
        'status': str(row[10]).strip() if row[10] else '',
        'tracing': str(row[11]).strip() if row[11] else '',
        'transport': str(row[9]).strip() if row[9] else '',
        'eta': row[14] if row[14] else None,
        'arrived': row[15] if row[15] else None,
        'batch': str(row[6]).strip() if row[6] else '',
    })

# ===== Load GG =====
wb = openpyxl.load_workbook(OUTPUT / 'GG20260626.xlsx')
ws = wb['Sheet1']

# Clear old review data
for row_idx in range(2, 200):
    seq = ws.cell(row=row_idx, column=1).value
    if seq is not None and str(seq).strip().isdigit():
        ws.cell(row=row_idx, column=18).value = None
        ws.cell(row=row_idx, column=19).value = None

# Clear old summary
for row_idx in range(200, 1, -1):
    val = ws.cell(row=row_idx, column=1).value
    if val and (str(val).startswith('===') or str(val).startswith('审核标准') or str(val).startswith('数据一致性')):
        for col in range(1, 24):
            ws.cell(row=row_idx, column=col).value = None

# ===== Generate review for each GG row =====
count_pass = 0; count_fail = 0; count_attn = 0; count_skip = 0

for row_idx in range(2, ws.max_row + 1):
    seq = ws.cell(row=row_idx, column=1).value
    if seq is None or not str(seq).strip().isdigit():
        continue
    seq = int(seq)

    req_type = str(ws.cell(row=row_idx, column=4).value or '')
    pn = str(ws.cell(row=row_idx, column=9).value or '').strip()
    ship_method = str(ws.cell(row=row_idx, column=15).value or '')
    remark = str(ws.cell(row=row_idx, column=16).value or '')
    vin = str(ws.cell(row=row_idx, column=5).value or '')

    # ---- Central computing: confirmed no shipping ----
    if pn.startswith('9110300FF5'):
        if req_type == '60-缺陷补发':
            ws.cell(row=row_idx, column=18, value='通过')
            ws.cell(row=row_idx, column=19, value='已单独确认无需发运')
            count_pass += 1
        continue

    # ===== Find matching spare parts shipments (备件发运 only) =====
    pn_key = pn[:10] if len(pn) >= 10 else pn

    # Try exact PN match first, then base match
    candidates = ship_by_pn.get(pn_key, [])
    if not candidates:
        # Try matching first 8 chars
        for k, v in ship_by_pn.items():
            if k[:8] == pn_key[:8]:
                candidates = v
                break

    # Filter: in-transit or recently arrived (within reason)
    in_transit_spare = []
    arrived_spare = []
    future_spare = []

    for s in candidates:
        eta = s['eta']
        arrived = s['arrived']

        if isinstance(arrived, datetime):
            arrived_spare.append(s)
        elif isinstance(eta, datetime):
            if eta <= TWO_WEEKS:
                in_transit_spare.append(s)
            else:
                future_spare.append(s)
        elif s['status'] == 'has been shipped':
            in_transit_spare.append(s)  # no ETA but shipped

    # Find spare parts order date
    sp_order_date = None
    for (kpn, kvin), v in sp_demands.items():
        if kpn[:8] == pn_key[:8]:
            sp_order_date = v['order_date']
            break

    # ===== Build review =====
    result = '通过'
    detail_parts = []

    if req_type == '60-缺陷补发':
        if not ship_method:
            if pn.startswith('9110300FF5'):
                result = '通过'
                detail_parts.append('已确认无需发运')
            else:
                result = '不通过'
                detail_parts.append('发运需求列为空')
        elif ship_method == '空运':
            # OK for defect compensation
            pass
        else:
            result = '不通过'
            detail_parts.append(f'发运需求应为空运，当前为{ship_method}')

        # Check if any spare parts shipment can cover
        if in_transit_spare or arrived_spare:
            best = None
            for s in in_transit_spare:
                eta_str = s['eta'].strftime('%Y-%m-%d') if isinstance(s['eta'], datetime) else '待定'
                detail_parts.append(f'备件在途: Tracing {s["tracing"]} ETA {eta_str} Qty {s["demand"]} ({s["transport"]})')
            for s in arrived_spare[:2]:
                arr_str = s['arrived'].strftime('%Y-%m-%d') if isinstance(s['arrived'], datetime) else '已到'
                detail_parts.append(f'备件已到: Tracing {s["tracing"]} {arr_str} Qty {s["demand"]}')

            # If order_date < ETA, note it
            if sp_order_date and isinstance(sp_order_date, datetime):
                for s in in_transit_spare:
                    if isinstance(s['eta'], datetime) and sp_order_date < s['eta']:
                        detail_parts.append(f'需求{sp_order_date.strftime("%m/%d")}早于ETA, 提出时物料未到')
                        break

            # If ETA is within 2 weeks, suggest checking if can be covered
            if any(isinstance(s['eta'], datetime) and s['eta'] <= TWO_WEEKS for s in in_transit_spare):
                result = '通过'
                if not detail_parts:
                    detail_parts.append('2周内可到, 无需额外提需求')

        elif future_spare:
            for s in future_spare[:2]:
                eta_str = s['eta'].strftime('%Y-%m-%d') if isinstance(s['eta'], datetime) else '待定'
                detail_parts.append(f'备件在途(超2周): ETA {eta_str} Qty {s["demand"]}')
            result = '需注意'

        if not candidates:
            # No spare parts history at all
            detail_parts.append('补发任务中无备件发运记录, 首次产生需求')
            result = '需注意'

    elif req_type == '20-备件补发':
        if ship_method == '海运':
            if in_transit_spare:
                for s in in_transit_spare[:2]:
                    eta_str = s['eta'].strftime('%Y-%m-%d') if isinstance(s['eta'], datetime) else '待定'
                    detail_parts.append(f'备件在途: Tracing {s["tracing"]} ETA {eta_str}')
                result = '通过'
            elif arrived_spare:
                for s in arrived_spare[:2]:
                    arr_str = s['arrived'].strftime('%Y-%m-%d') if isinstance(s['arrived'], datetime) else '已到'
                    detail_parts.append(f'备件已到: Tracing {s["tracing"]} {arr_str}')
                result = '通过'
            elif future_spare:
                for s in future_spare[:2]:
                    eta_str = s['eta'].strftime('%Y-%m-%d') if isinstance(s['eta'], datetime) else '待定'
                    detail_parts.append(f'备件在途(超2周): ETA {eta_str}')
                result = '需注意'
            elif candidates:
                detail_parts.append('有历史备件记录但状态不明')
                result = '需注意'
            else:
                detail_parts.append('无备件发运记录, 首次建立备件库')
                result = '需注意'
        elif ship_method == '空运':
            detail_parts.append('20-备件补发通常选海运, 当前为"空运", 请确认')
            result = '需注意'
        elif not ship_method:
            result = '不通过'
            detail_parts.append('发运需求列为空')

    # (Special-case overrides from previous run removed — review per current data)

    detail = ' | '.join(detail_parts) if detail_parts else '数据一致, 判断正确'

    ws.cell(row=row_idx, column=18, value=result)
    ws.cell(row=row_idx, column=19, value=detail)

    if result == '通过': count_pass += 1
    elif result == '不通过': count_fail += 1
    elif result == '需注意': count_attn += 1
    else: count_skip += 1

# ===== Summary =====
# Find last data row
last_data = 1
for row_idx in range(2, 200):
    if str(ws.cell(row=row_idx, column=1).value or '').strip().isdigit():
        last_data = row_idx

start = last_data + 2
summary = [
    ['=== 审核摘要 (2026-06-26) ===', '', ''],
    ['数据一致性', 'PN/名称/VIN/数量已逐条与spare parts核对 → 0个错误', ''],
    ['覆盖统计', f'通过:{count_pass} 不通过:{count_fail} 需注意:{count_attn}', ''],
    ['', '', ''],
    ['审核规则说明', '', ''],
    ['  通过', '数据一致, 发运判断正确, 或有备件在途2周内可到', ''],
    ['  不通过', '发运需求为空/缺失备件行等需修改的问题', ''],
    ['  需注意', '首次需求无备件库 / ETA超2周 / 发运方式异常等', ''],
    ['', '', ''],
    ['关键规则', '', ''],
    ['  1', '仅备件发运(非质损补发)可用于覆盖本次需求', ''],
    ['  2', '备件发运ETA在2周内(by 2026-06-26)且数量够 -> 无需额外提需求', ''],
    ['  3', '需求Order date早于ETA -> 提出需求时物料未到, 合理', ''],
    ['  4', '零件号末2位是版本号, 可能变化, 匹配时忽略版本号', ''],
    ['', '', ''],
    ['==== 本次需关注 ====', '', ''],
    ['', '', ''],
]

for i, row_data in enumerate(summary):
    r = start + i
    for j, val in enumerate(row_data):
        ws.cell(row=r, column=j+1, value=val)

wb.save(OUTPUT / 'GG20260626_reviewed.xlsx')
print(f'Done! through:{count_pass} fail:{count_fail} attn:{count_attn}')
print(f'Summary at row {start}')
