---
name: szu-tool-bindings
description: 深圳大学 Book1 能碳与天气、空调建议的进程内实现；业务逻辑在同目录 campus_tool_impl.py，LangChain 工具在 tool_bindings.py。run_deep_agent 会注入 BISHE2_SKILLS_* 路径后再加载。
---

# 进程内业务工具（无 app 包）

## 脚本

- `campus_tool_impl.py`：Book1 读取与汇总、高德天气、碳因子与碳排放、空调建议（知识库 + 可选 LLM）；仅读环境变量与 `BISHE2_SKILLS_REPO_ROOT` 等。
- `tool_bindings.py`：`@tool` 导出，供 `create_deep_agent` 使用。

## 数据与模板路径

由 `run_deep_agent.py` 设置：

- `BISHE2_SKILLS_REPO_ROOT`：仓库根目录
- `BISHE2_SKILLS_DATA_DIR`：默认 `{根}/data`（含 `Book1.xlsx`）
- `BISHE2_SKILLS_TEMPLATE_DIR`：默认 `{根}/templates`（含 `校园空调节能通俗策略.md`）
