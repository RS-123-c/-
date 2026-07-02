---
name: szu-cooling-optimization
description: 用于深圳大学校园「空调节能与舒适性」场景二：实况天气 + Book1 元信息 + 温度与空调画像 + 通俗节电建议；用户要求时再用 Word MCP。
---

# 校园空调节能与建议（场景二）

## 附加脚本

- `cooling_workflow.py`：`DEFAULT_WEATHER_CITY`（南山区 adcode）、`TOOL_SEQUENCE` 推荐顺序。

## 推荐工具顺序

1. `get_weather`（可用脚本中的默认 adcode 思路，或直接依赖工具默认参数）。
2. `summarize_szu_dataset_meta`
3. `analyze_szu_temp_ac_profile`
4. `generate_szu_ac_advice`：将 `get_weather` 返回作为 `weather_data`，将画像与元信息组织为 `historical_profile`。

## Word 文档（可选）

用户明确要求 Word 时使用 MCP Word 工具。
