---
name: szu-weather-inquiry
description: 用户仅询问实况天气、温湿度等，不涉及 Book1 历史或碳核算：只调用 get_weather。附加脚本 weather_workflow.py 列出允许的工具名。
---

# 实况天气查询（轻量场景）

## 附加脚本

- `weather_workflow.py`：`ALLOWED_TOOLS` 仅包含 `get_weather`。

## 步骤

1. 调用 `get_weather`。
2. 概括温度、湿度、天气现象；说明为行政区/城市级参考（与工具返回一致）。

## 禁止

勿调用 `aggregate_szu_consumption`、`summarize_szu_dataset_meta` 等与 Book1 相关的工具。
