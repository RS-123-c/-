"""空调节能场景辅助常量与约定。"""

# 与 app.config 默认一致；仅作文档化常量供 SKILL 引用（实际调用仍用 get_weather 的默认参数）
DEFAULT_WEATHER_CITY = "440305"

TOOL_SEQUENCE = (
    "get_weather",
    "summarize_szu_dataset_meta",
    "analyze_szu_temp_ac_profile",
    "generate_szu_ac_advice",
)
