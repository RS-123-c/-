"""SKILL 配套：LangChain @tool 绑定同目录 `campus_tool_impl`（无 app 依赖）。"""
from __future__ import annotations

from typing import Any, Dict

from langchain_core.tools import tool

import campus_tool_impl as impl
import campus_doc_writer as doc_writer
import campus_analytics as analytics


@tool
def aggregate_szu_consumption(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
) -> Dict[str, Any]:
    """汇总深圳大学 Book1.xlsx 分钟级用电；总电量为该时段内各行「电视+洗衣机+空调+其他」之和的累计，并给出分项合计与 ac rate、气温统计。二选一：month=YYYY-MM（自然月）；或 start_date、end_date（仅日：YYYY-MM-DD 或 2020/5/1，含结束日全天；含时刻：与 Book1.xlsx 中一致如 2020/5/1 0:00:00，结束时刻包含在内；month 留空）。"""
    return impl.aggregate_szu_consumption(month=month, start_date=start_date, end_date=end_date)


@tool
def get_emission_factor() -> Dict[str, Any]:
    """获取固定电网碳排放因子（默认 0.5878，可由环境变量 EMISSION_FACTOR 覆盖）。"""
    return impl.get_emission_factor()


@tool
def calculate_carbon_emission(total_kwh: float, emission_factor: float) -> Dict[str, Any]:
    """根据用电量与排放因子计算碳排放量。"""
    return impl.calculate_carbon_emission(total_kwh=total_kwh, emission_factor=emission_factor)


@tool
def get_weather(city: str = "") -> Dict[str, Any]:
    """高德开放平台实况天气（weatherInfo）；未传 city 时默认南山区 adcode（深圳大学区位）。未配置 AMAP_API_KEY 时使用 mock。"""
    raw = (city or "").strip()
    if not raw:
        raw = impl._szu_weather_amap_city()
    return impl.get_weather(raw)


@tool
def summarize_szu_dataset_meta() -> Dict[str, Any]:
    """读取 Book1.xlsx 的起止时间与行数等元信息。"""
    return impl.summarize_szu_dataset_meta()


@tool
def analyze_szu_temp_ac_profile() -> Dict[str, Any]:
    """基于 Book1.xlsx 全量数据按温度分箱统计 ac rate 与空调用电，并计算气温与 ac rate 相关系数。"""
    return impl.analyze_szu_temp_ac_profile()


@tool
def generate_szu_ac_advice(weather_data: Dict[str, Any], historical_profile: Dict[str, Any]) -> Dict[str, Any]:
    """结合实况与 Book1 历史：读《校园空调节能通俗策略》知识库（templates 下 md），若已配置 LLM 则生成通俗节电建议，否则用内置模板。"""
    return impl.generate_szu_ac_advice(weather_data=weather_data, historical_profile=historical_profile)


@tool
def generate_carbon_accounting_docx(
    report_title: str,
    period_start: str,
    period_end: str,
    n_rows: int,
    total_kwh: float,
    tv_kwh: float,
    laundry_kwh: float,
    ac_kwh: float,
    others_kwh: float,
    emission_factor: float,
    carbon_kg: float,
    mean_temp_c: float,
    mean_ac_rate: float,
    chart_image_paths: list[str] | None = None,
    analysis_insights: list[str] | None = None,
    filename: str = "深圳大学_碳排放核算_最新.docx",
) -> Dict[str, Any]:
    """按固定模板生成碳排放核算报告 docx（不走 MCP）。"""
    return doc_writer.generate_carbon_accounting_docx(
        report_title=report_title,
        period_start=period_start,
        period_end=period_end,
        n_rows=n_rows,
        total_kwh=total_kwh,
        tv_kwh=tv_kwh,
        laundry_kwh=laundry_kwh,
        ac_kwh=ac_kwh,
        others_kwh=others_kwh,
        emission_factor=emission_factor,
        carbon_kg=carbon_kg,
        mean_temp_c=mean_temp_c,
        mean_ac_rate=mean_ac_rate,
        chart_image_paths=chart_image_paths,
        analysis_insights=analysis_insights,
        filename=filename,
    )


@tool
def generate_energy_saving_advice_docx(
    report_title: str,
    weather_summary: str,
    profile_summary: str,
    key_actions: list[str],
    recommendation: str,
    chart_image_paths: list[str] | None = None,
    analysis_insights: list[str] | None = None,
    filename: str = "空调节能建议_最新.docx",
) -> Dict[str, Any]:
    """按固定模板生成节能建议 docx（不走 MCP）。"""
    return doc_writer.generate_energy_saving_advice_docx(
        report_title=report_title,
        weather_summary=weather_summary,
        profile_summary=profile_summary,
        key_actions=key_actions,
        recommendation=recommendation,
        chart_image_paths=chart_image_paths,
        analysis_insights=analysis_insights,
        filename=filename,
    )


@tool
def analyze_szu_energy_patterns(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
) -> Dict[str, Any]:
    """深度分析 Book1：峰谷时段、空调占比、温度-负荷相关性与优化建议。"""
    return analytics.analyze_szu_energy_patterns(month=month, start_date=start_date, end_date=end_date)


@tool
def export_szu_trend_line_chart(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
    freq: str = "",
    filename: str = "",
) -> Dict[str, Any]:
    """导出总用电与空调用电趋势曲线图。"""
    return analytics.export_szu_trend_line_chart(
        month=month, start_date=start_date, end_date=end_date, freq=freq, filename=filename
    )


@tool
def export_szu_breakdown_bar_chart(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
    filename: str = "",
) -> Dict[str, Any]:
    """导出电视/洗衣机/空调/其他分项柱状图。"""
    return analytics.export_szu_breakdown_bar_chart(month=month, start_date=start_date, end_date=end_date, filename=filename)


@tool
def export_szu_temp_ac_scatter_chart(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
    filename: str = "",
) -> Dict[str, Any]:
    """导出气温-空调负荷散点图（含拟合线）。"""
    return analytics.export_szu_temp_ac_scatter_chart(month=month, start_date=start_date, end_date=end_date, filename=filename)


@tool
def export_szu_analysis_chart_bundle(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
) -> Dict[str, Any]:
    """一键导出曲线图/柱状图/散点图，并返回图表路径集合。"""
    return analytics.export_szu_analysis_chart_bundle(month=month, start_date=start_date, end_date=end_date)


@tool
def query_szu_ac_data(
    query_date: str = "",
    start_date: str = "",
    end_date: str = "",
    group_by: str = "raw",
) -> Dict[str, Any]:
    """查询空调数据（支持单日 query_date、区间 start/end、按小时/按天汇总）。"""
    return analytics.query_szu_ac_data(
        query_date=query_date, start_date=start_date, end_date=end_date, group_by=group_by
    )


def get_szu_tools() -> list[Any]:
    return [
        aggregate_szu_consumption,
        get_emission_factor,
        calculate_carbon_emission,
        get_weather,
        summarize_szu_dataset_meta,
        analyze_szu_temp_ac_profile,
        generate_szu_ac_advice,
        generate_carbon_accounting_docx,
        generate_energy_saving_advice_docx,
        analyze_szu_energy_patterns,
        export_szu_trend_line_chart,
        export_szu_breakdown_bar_chart,
        export_szu_temp_ac_scatter_chart,
        export_szu_analysis_chart_bundle,
        query_szu_ac_data,
    ]
