---
name: szu-business-doc-writing
description: 用于深圳大学业务文档固定模板写作：通过函数参数填充生成 docx（不使用 MCP）。支持两个功能：碳核算报告模板、节能建议模板；适用于用户明确要求“保存/导出 Word 文件”。
---

# 业务文档固定模板写作（非 MCP）

## 附加脚本

- `../szu_tool_bindings/campus_doc_writer.py`：固定模板写作实现。
- `../szu_tool_bindings/tool_bindings.py`：将文档写作函数注册为工具。

## 目标

通过**参数化函数填充固定模板**生成 `.docx`，提高输出可靠性与一致性；避免自由生成文本导致结构漂移。

## 可用函数（两类）

1. `generate_carbon_accounting_docx`
   - 用途：生成“碳排放核算报告”固定模板。
   - 关键参数：时段、样本条数、总用电、分项用电、排放因子、碳排放、平均气温、平均空调负荷比、文件名。

2. `generate_energy_saving_advice_docx`
   - 用途：生成“节能建议”固定模板。
   - 关键参数：实况摘要、画像摘要、措施清单、结论建议、文件名。

## 图表分析函数（推荐搭配）

- `analyze_szu_energy_patterns`：输出峰谷时段、空调占比、温度-负荷相关性、可执行建议。
- `export_szu_trend_line_chart`：导出总用电/空调用电曲线图。
- `export_szu_breakdown_bar_chart`：导出分项用电柱状图。
- `export_szu_temp_ac_scatter_chart`：导出温度-空调负荷散点图。
- `export_szu_analysis_chart_bundle`：一键导出上述三类图表。

将图表路径通过 `chart_image_paths` 传入两个文档函数，即可把图表嵌入报告。

## 使用规则

- 仅当用户明确要求“生成 Word/docx/保存文件”时调用本技能函数。
- 文件统一写入 `data/` 目录，返回绝对路径。
- 若目标文件被占用（如 Word 正在打开），函数自动回退为 `_from_agent.docx` 文件名，保证可写成功。
- 若依赖缺失（如 `python-docx` 不可用），返回明确错误，不编造“已生成”结果。

## 可靠性兜底

- 脚本内提供 `_materialize_docx_from_agent_text(agent_text)` 作为兜底：当模型文本声称已生成 docx 但实际未落盘时，可根据文本里的文件名模式补写文档，确保结果与回复一致。

