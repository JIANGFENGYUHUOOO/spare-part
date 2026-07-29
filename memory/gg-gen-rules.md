---
name: gg-gen-rules
description: GG生成器(gen_gg.py)的完整筛选与判断规则
metadata:
  type: project
---

# GG 生成规则

## 筛选条件（按优先级）

1. **跳过已处理**：tracking列(col 21) 有 FF948A54 橙色标记的行，从该行+1开始处理
2. **跳过删除线**：verified PN 列(col 18) `font.strike = True` → 用户在Excel中划了删除线
3. **跳过已有tracking**：tracking列(col 21) 有值 → 已发运过
4. **跳过空PN**：verified PN 列(col 18) 为空 / 'None'
5. **跳过 5210100EA1**：已取消的零件
6. **不再按日期过滤**：当前无日期限制（之前 order_date >= 5/26 已移除，改用颜色标记管理）

## 零件号匹配

- 主键：PN前13位 = `pn[:13]`（到版本号 `-XX` 为止）
- 后备：PN前10位 = `pn[:10]`
- 不同版本号（如 `-00-02`、`-00-04`）归为同一家族，共享在途/已到数据

## 覆盖判断

### 在途分类

| 类别 | 条件 | 显示 |
|------|------|------|
| `in_2w` | ETA在 TODAY 到 TODAY+14天 | "在途N(2周内)" |
| `in_later` | ETA > TODAY+14天 | "在途N(>2周)" |
| `in_past` | ETA < TODAY（已过期） | "在途N(ETA已过)" |
| `in_no_eta` | 无ETA | "在途N(无ETA)" |

海运 ETA = 原始ETA + 14天；其他运输方式不加。

### 覆盖计算

```
can_cover = (in_2w + in_past) >= demand_qty
```

ETA已过的在途件视为可覆盖——它已经在途了，随时到。

### 已到货

仅显示 ALL 类型（备件+质损）中 status="Arrived" 的：`已到N(全部)`

Arrived 不参与覆盖计算（往期已消耗）。

## 60-缺陷补发（空运）

| 条件 | 数量 | 备注 |
|------|------|------|
| `can_cover` | 0 | "已在途可覆盖" |
| 否则 | = 需求数量 | "需空运(无在途可覆盖)" |
| 9110300FF5 | 0 | "已确认无需发运"（不发20行） |

## 20-备件补发（海运）

| 条件 | 数量 | 备注 |
|------|------|------|
| `can_cover` | 0 | "已在途无需额外" |
| `in_transit > demand × 2` | 0 | "备件在途充足, 无需补发" |
| `in_transit >= demand` | min(demand, 5) | "在途充足, 维持库存补发" |
| `in_transit > 0` | demand (≤100 if ≥1000) | "在途不足, 需海运补发" |
| `in_transit == 0` (无记录) | **→ 默认5个**（2026-06-26更新） | "首次备件, 需海运" |

> **注意**：`in_transit` 此处指 `spare_demand_total` = 所有备件发运中非Arrived的需求总和

## 特殊规则

- **9110300FF5**：缺陷补发数量=0，不生成20-备件补发行
- **5210100EA1**：直接跳过
- **手带**：含"手带"备注的在 remark 后追加 "手带"

## 相关脚本

- `scripts/gen_gg.py` — GG生成主脚本
- `scripts/final_review_v2.py` — GG审核工具
