"""碳核算场景辅助常量与约定（供 SKILL 引用，可在编辑器中直接阅读）。"""

# 用户未指定时段时的默认自然月（与 Book1 样本期一致）
DEFAULT_MONTH = "2020-05"

# 推荐工具调用顺序（名称与 LangChain 工具一致）
TOOL_SEQUENCE = (
    "aggregate_szu_consumption",
    "get_emission_factor",
    "calculate_carbon_emission",
)
