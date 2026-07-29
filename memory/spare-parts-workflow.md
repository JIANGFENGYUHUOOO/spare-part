---
name: spare-parts-workflow
description: 备件需求处理的完整操作流程
metadata:
  type: project
---

# 备件需求处理工作流

## 输入文件

| 文件 | 路径 | 来源 |
|------|------|------|
| 麦格纳需求 | `data/spare parts.xlsx` → Ordered Parts sheet | 用户每两周更新 |
| 补发任务跟进 | `data/✅补发任务跟进.xlsx` | 奥地利发运历史 |

## 操作步骤

### 1. 数据准备
- 将最新 `spare parts (N).xlsx` 复制为 `data/spare parts.xlsx`
- 将最新 `✅补发任务跟进_xxx.xlsx` 复制为 `data/✅补发任务跟进.xlsx`
- 旧版本自动备份到 `backup/`

### 2. 运行GG生成
```bash
python scripts/gen_gg.py
```
- 自动检测上次处理标记（FF948A54），从标记行+1开始
- 输出：`output/GG{YYYYMMDD}.xlsx`

### 3. 人工确认
- 用户手动修改 GG 输出（调整数量、备注等）
- 用户确认后告知开始回传

### 4. 回写（待用户信号）
- 将 GG 的发运信息回写到 `spare parts.xlsx`
- 规则见 [[gg-writeback-task]]
- 更新 FF948A54 处理标记

## 关键日期
- 处理频率：每两周一次
- 覆盖窗口：TODAY + 14天
- 海运ETA缓冲：+14天

## 脚本列表
- `gen_gg.py` — GG生成（22列输出）
- `highlight_diff.py` — GG版本差异对比
