---
name: no-record-default-qty
description: 备件补发无记录时的默认数量改为5个
metadata:
  type: project
---

对于补发任务中无备件发运记录（判断依据显示"无记录"）的零件号，20-备件补发的默认数量应该是 **5个**。

## 当前状态

- 用户已在本次 GG20260626 中手动修改完毕，**本次代码暂未更新**
- 下次运行 gen_gg.py 前需修改 `in_transit == 0` 分支（"首次备件"分支），改为固定 `sea_qty = 5`

## 旧逻辑（需替换）

```python
# 旧：按需求大小阶梯
if demand >= 1000:      sea_qty = 100
elif demand >= 100:     sea_qty = min(demand, 100)
else:                   sea_qty = max(2, min(demand, 5))
```

## 新逻辑

```python
# 新：无记录统一5个
sea_qty = min(5, demand)  # 或固定5，待确认
```

**Why:** 用户反馈无记录的应该默认5个，确保首次建库有足够库存。
**How to apply:** 下次修改 gen_gg.py 中 20-备件补发数量规则。
