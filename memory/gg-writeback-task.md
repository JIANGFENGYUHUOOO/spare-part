---
name: gg-writeback-task
description: GG确认后回写到spare parts的规则与流程
metadata:
  type: project
---

## 回写流程

1. 用户手动修改 GG 输出后告知"开始回传"
2. 以用户确认的 GG 文件为 **唯一来源**，按 **PN + VIN** 匹配 spare parts 行
   - GG col 9 (料号) ↔ spare parts col 18 (verifiedpartnumber@XPteam)
   - GG col 5 (VIN) ↔ spare parts col 6 (VIN)
3. 同时更新 `spare parts.xlsx` 和 `spare parts (N).xlsx`

## 回写规则

**看 GG 中 60-缺陷补发 行的 计划发出数量（col 13）：**

| 计划发出数量 | 含义 | tracking 列（col 21）写什么 |
|-------------|------|---------------------------|
| **> 0** | 这次要空运补发 | `GG{YYYYMMDD}` — 本次GG批次号 |
| **= 0** | 有在途备件可覆盖，不发 | 去 `✅补发任务跟进.xlsx` 找 **最早ETA** 的 Tracing No |

## 找 Tracing No 的规则

当 60-缺陷补发 qty = 0（被覆盖）时：
1. 在 `✅补发任务跟进.xlsx` 中匹配（PN 前13位 → 前10位，同 gen_gg）
2. 筛选：**备件发运** + status **不等于 "Arrived"**
3. 取 **ETA 最早** 的那条
4. 如果 ETA 为空 → 报错提醒
5. 如果找不到候选 → 报错提醒

## 跳过

- 删除线行（font.strike）自动跳过
- GG 中 PN+VIN 在 spare parts 中找不到 → 跳过（已不在当前文件中）

**Why:** 回传目的是让后续人能看到：要么知道是本次GG发的（GG批次号），要么能追溯到覆盖它的在途备件（Tracing No）。
**How to apply:** 用户确认 GG 后，匹配 PN+VIN，按规则写 tracking 值。
