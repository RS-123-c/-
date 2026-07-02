---
name: szu-carbon-report
description: 用于深圳大学校园「碳排放核算」场景一：Book1 用电汇总 + 电网排放因子 + 碳排放计算；返回核算结果。
---

# 校园碳排放核算（场景一）

## 附加脚本

- `carbon_workflow.py`：含 `DEFAULT_MONTH`（默认 `2020-05`）与 `TOOL_SEQUENCE`（推荐工具顺序元组）。

## 推荐工具顺序

1. `aggregate_szu_consumption`：传入 `month=YYYY-MM`，或 `start_date` / `end_date`。
2. `get_emission_factor`
3. `calculate_carbon_emission`：使用上两步返回的电量与因子数值。

## 输出要求（仅核算结果）

- 返回统计时段：`period_label` / `period_start` / `period_end`
- 返回样本规模：`n_rows`
- 返回总用电量：`total_kwh`
- 返回分项用电量：`breakdown.television` / `breakdown.laundry` / `breakdown.airconditioner` / `breakdown.others`
- 返回排放因子：`factor_value`（kgCO2/kWh）
- 返回碳排放总量：`carbon_emission`（kgCO2）

## Word 文档（可选）

用户明确要求 Word 时使用 MCP Word 工具。







