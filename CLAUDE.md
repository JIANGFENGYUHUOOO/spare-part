# CLAUDE.md

小鹏海外KD备件需求处理工作区。用户岳浩楠每两周处理一次奥地利（麦格纳）备件发运需求。

## 项目结构

```
Spare Part/
├── CLAUDE.md            (本文件)
├── scripts/             (Python 脚本)
│   ├── gen_gg.py        (GG 生成器)
│   └── highlight_diff.py  (GG 差异对比)
├── data/                (参考数据 / 输入)
│   ├── spare parts.xlsx (麦格纳需求 — Ordered Parts sheet)
│   └── ✅补发任务跟进.xlsx (发运历史，等同补发件清单-奥地利)
├── output/              (生成的 GG 结果)
│   └── GG{YYYYMMDD}.xlsx
├── memory/              (项目记忆)
│   ├── spare-parts-workflow.md (完整操作流程)
│   ├── gg-gen-rules.md (GG生成规则详情)
│   ├── no-record-default-qty.md (无记录默认5个)
│   └── gg-writeback-task.md (GG回写规则)
└── backup/              (历史快照)
```

## 工作流

详见 [[spare-parts-workflow]]。输入2个Excel → 生成GG + 回写spare parts。

- `data/spare parts.xlsx`（Ordered Parts）— 麦格纳需求
- `data/✅补发任务跟进.xlsx` — 发运历史
- `output/GG{YYYYMMDD}.xlsx` — Claude生成，22列

## 关键规则速查

- **筛选**：verified PN有值 + 非删除线(font.strike) + tracking为空
- **覆盖**：仅备件发运、has_been_shipped、海运ETA+14天、≤2周 **+ ETA已过也算覆盖**、数量≥需求
- **Arrived**：往期已消耗，不覆盖本次
- **备件在途**(>0) → 不再提备件补发(即使>2周)
- **首次备件**：无记录默认 **5个**（2026-06-26更新），大批量小件最多100个
- **9110300FF5**：无需发运，不发20行
- **5210100EA1**：已取消
- **删除线行**：自动跳过（用户在Excel中划线标记废弃）
- **格式**：表头浅蓝底、细边框、首行冻结、不换行
- **不保留.py**：每次根据workflow重写

## 日常操作

1. 更新数据：将最新 `spare parts (N).xlsx` 复制为 `data/spare parts.xlsx`，`✅补发任务跟进_xxx.xlsx` 复制为 `data/✅补发任务跟进.xlsx`
2. 运行GG生成：`python scripts/gen_gg.py`
3. 人工确认GG后保存为 `GG{YYYYMMDD}-最终版.xlsx`
4. 等用户信号 → 回写到 spare parts.xlsx
