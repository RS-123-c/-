"""固定模板业务文档写作（不依赖 MCP）。"""
from __future__ import annotations

import os
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List


def _repo_root() -> Path:
    return Path(os.environ["BISHE2_SKILLS_REPO_ROOT"]).resolve()


def _data_dir() -> Path:
    return Path(os.environ.get("BISHE2_SKILLS_DATA_DIR") or (_repo_root() / "data")).resolve()


def _safe_docx_filename(filename: str, default_name: str) -> str:
    raw = (filename or "").strip()
    m = re.search(r"([^\s\\/:：*?\"<>|]+?\.docx)\b", raw, flags=re.IGNORECASE)
    if m:
        raw = m.group(1)
    if not raw:
        raw = default_name
    name = Path(raw).name
    if not name.lower().endswith(".docx"):
        name = f"{name}.docx"
    return name


def _save_docx_atomic(doc: Any, target_path: Path) -> str:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path = target_path.with_name(f".{target_path.name}.tmp")
    doc.save(str(tmp_path))
    try:
        os.replace(str(tmp_path), str(target_path))
        return str(target_path.resolve())
    except PermissionError:
        alt_path = target_path.with_name(f"{target_path.stem}_from_agent{target_path.suffix}")
        os.replace(str(tmp_path), str(alt_path))
        return str(alt_path.resolve())
    finally:
        try:
            if tmp_path.exists():
                tmp_path.unlink(missing_ok=True)
        except Exception:
            pass


def _add_cover_block(doc: Any, title: str, subtitle: str = "") -> None:
    doc.add_heading(title, level=0)
    if subtitle:
        doc.add_paragraph(subtitle)
    doc.add_paragraph(f"编制日期：{datetime.now().strftime('%Y-%m-%d')}")
    doc.add_paragraph("编制单位：深圳大学校园能碳业务系统（自动生成）")


def _set_table_cell(table: Any, row: int, col: int, text: str) -> None:
    table.cell(row, col).text = str(text)


def _safe_float(value: float, default: float = 0.0) -> float:
    try:
        return float(value)
    except Exception:
        return float(default)


def _normalize_chart_paths(chart_image_paths: List[str] | None) -> List[Path]:
    out: List[Path] = []
    for p in chart_image_paths or []:
        raw = str(p or "").strip()
        if not raw:
            continue
        pp = Path(raw)
        if pp.exists() and pp.is_file():
            out.append(pp.resolve())
    return out


def _append_chart_section(doc: Any, chart_paths: List[Path], heading: str = "图表分析") -> None:
    if not chart_paths:
        return
    from docx.shared import Inches

    doc.add_heading(heading, level=1)
    for idx, p in enumerate(chart_paths, start=1):
        doc.add_paragraph(f"图 {idx}：{p.name}")
        doc.add_picture(str(p), width=Inches(6.3))


def _append_chart_insights(doc: Any, insights: List[str] | None) -> None:
    rows = [str(x).strip() for x in (insights or []) if str(x).strip()]
    if not rows:
        return
    doc.add_heading("图表解读", level=2)
    for i, text in enumerate(rows, start=1):
        doc.add_paragraph(f"{i}. {text}")


def _materialize_docx_from_agent_text(agent_text: str) -> str | None:
    """
    Best-effort safety net: if the agent *claims* it saved a .docx but the tool
    didn't actually write a file, create one under ./data for consistency.
    """
    if not agent_text:
        return None

    m = re.search(r"\*\*([^*\n\r]+?\.docx)\*\*", agent_text, flags=re.IGNORECASE)
    if not m:
        m = re.search(r"文件名称为[:：]\s*([^\s]+?\.docx)\b", agent_text, flags=re.IGNORECASE)
    if not m:
        return None

    filename = Path(m.group(1)).name
    out_dir = _data_dir()
    out_dir.mkdir(parents=True, exist_ok=True)
    out_path = (out_dir / filename).resolve()

    try:
        from docx import Document
    except Exception:
        return None

    doc = Document()
    lines = [ln.strip() for ln in agent_text.splitlines() if ln.strip()]
    title = lines[0] if lines else filename
    doc.add_heading(title, level=0)
    for ln in lines[1:]:
        doc.add_paragraph(ln)
    return _save_docx_atomic(doc, out_path)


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
    """按固定模板生成碳排放核算报告 docx（偏正式报告风格）。"""
    try:
        from docx import Document
    except Exception as exc:
        return {"ok": False, "error": f"python-docx 不可用: {exc}"}

    total_kwh = _safe_float(total_kwh)
    tv_kwh = _safe_float(tv_kwh)
    laundry_kwh = _safe_float(laundry_kwh)
    ac_kwh = _safe_float(ac_kwh)
    others_kwh = _safe_float(others_kwh)
    emission_factor = _safe_float(emission_factor)
    carbon_kg = _safe_float(carbon_kg)
    mean_temp_c = _safe_float(mean_temp_c)
    mean_ac_rate = _safe_float(mean_ac_rate)

    tco2 = round(carbon_kg / 1000.0, 2)
    title = (report_title or "").strip() or f"当前碳排放报告{period_start}-{period_end}"
    name = _safe_docx_filename(filename, "深圳大学_碳排放核算_最新.docx")
    out_path = (_data_dir() / name).resolve()

    doc = Document()
    _add_cover_block(doc, title, "（校园碳核算专项报告）")

    doc.add_heading("一、核算边界与方法说明", level=1)
    doc.add_paragraph("核算边界：以深圳大学校园用电数据为核算对象，采用运营控制边界口径。")
    doc.add_paragraph(f"核算时段：{period_start} ~ {period_end}，共 {int(n_rows)} 条分钟数据。")
    doc.add_paragraph("核算方法：按分钟行“电视+洗衣机+空调+其他”累计得总电量，再乘以电网排放因子得到碳排放量。")
    doc.add_paragraph("数据来源：Book1.xlsx 分钟级汇总。")

    doc.add_heading("二、关键指标汇总", level=1)
    table = doc.add_table(rows=8, cols=2)
    table.style = "Table Grid"
    _set_table_cell(table, 0, 0, "指标")
    _set_table_cell(table, 0, 1, "数值")
    _set_table_cell(table, 1, 0, "总用电量（kWh）")
    _set_table_cell(table, 1, 1, f"{total_kwh:.4f}")
    _set_table_cell(table, 2, 0, "电视用电（kWh）")
    _set_table_cell(table, 2, 1, f"{tv_kwh:.4f}")
    _set_table_cell(table, 3, 0, "洗衣机用电（kWh）")
    _set_table_cell(table, 3, 1, f"{laundry_kwh:.4f}")
    _set_table_cell(table, 4, 0, "空调用电（kWh）")
    _set_table_cell(table, 4, 1, f"{ac_kwh:.4f}")
    _set_table_cell(table, 5, 0, "其他用电（kWh）")
    _set_table_cell(table, 5, 1, f"{others_kwh:.4f}")
    _set_table_cell(table, 6, 0, "排放因子（kgCO2/kWh）")
    _set_table_cell(table, 6, 1, f"{emission_factor:.4f}")
    _set_table_cell(table, 7, 0, "碳排放总量（kgCO2 / 吨CO2）")
    _set_table_cell(table, 7, 1, f"{carbon_kg:.2f} / {tco2:.2f}")

    doc.add_heading("三、结果分析", level=1)
    doc.add_paragraph(
        f"总用电量为 {total_kwh:.4f} kWh，其中空调用电 {ac_kwh:.4f} kWh，占比 {((ac_kwh / total_kwh) * 100 if total_kwh else 0):.2f}%。"
    )
    doc.add_paragraph(f"按排放因子 {emission_factor:.4f} kgCO2/kWh 计算，碳排放总量为 {carbon_kg:.2f} kgCO2（{tco2:.2f} 吨 CO2）。")
    doc.add_paragraph(f"环境相关指标：平均气温 {mean_temp_c:.2f}℃，平均空调负荷比 {mean_ac_rate:.4f}。")

    doc.add_heading("四、结论与建议", level=1)
    doc.add_paragraph("结论：该时段碳排放主要受用电总量与空调负荷影响。")
    doc.add_paragraph("建议：优先关注高温时段空调策略优化、分区运行与负荷平滑，降低单位活动量碳排放。")
    doc.add_paragraph("附注：本报告为固定模板自动生成版本，适用于业务复核与流程存档。")

    chart_paths = _normalize_chart_paths(chart_image_paths)
    _append_chart_section(doc, chart_paths, heading="五、图表分析")
    if not analysis_insights:
        auto_insights = [
            f"空调用电占总用电比例约 {((ac_kwh / total_kwh) * 100 if total_kwh else 0):.2f}%。",
            f"平均气温 {mean_temp_c:.2f}℃，平均空调负荷比 {mean_ac_rate:.4f}。",
            f"按排放因子 {emission_factor:.4f} 估算，单位电量碳排放稳定。",
        ]
        _append_chart_insights(doc, auto_insights)
    else:
        _append_chart_insights(doc, analysis_insights)

    saved_path = _save_docx_atomic(doc, out_path)
    return {
        "ok": True,
        "path": saved_path,
        "filename": Path(saved_path).name,
        "template": "carbon_accounting_v2",
        "charts_embedded": [str(p) for p in chart_paths],
        "analysis_insights": analysis_insights or [],
    }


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
    """按固定模板生成节能建议报告 docx（偏正式报告风格）。"""
    try:
        from docx import Document
    except Exception as exc:
        return {"ok": False, "error": f"python-docx 不可用: {exc}"}

    title = (report_title or "").strip() or "校园空调节能建议"
    actions = [str(x).strip() for x in (key_actions or []) if str(x).strip()]
    name = _safe_docx_filename(filename, "空调节能建议_最新.docx")
    out_path = (_data_dir() / name).resolve()

    doc = Document()
    _add_cover_block(doc, title, "（校园节能建议专项报告）")

    doc.add_heading("一、背景与目标", level=1)
    doc.add_paragraph("目标：基于当前天气与历史用能画像，给出可执行、可跟踪的节能优化建议。")
    doc.add_paragraph("适用范围：校园建筑空调运行优化与日常节能管理。")

    doc.add_heading("二、当前实况与历史画像", level=1)
    doc.add_paragraph(f"实况摘要：{weather_summary}")
    doc.add_paragraph(f"历史画像：{profile_summary}")

    doc.add_heading("三、建议措施（固定模板）", level=1)
    if not actions:
        actions = ["按区域分时调温，避免全区域同频满负荷运行。", "人离开及时关小或关闭空调。", "定期清洁滤网与风道，提高能效。"]
    action_table = doc.add_table(rows=len(actions) + 1, cols=2)
    action_table.style = "Table Grid"
    _set_table_cell(action_table, 0, 0, "序号")
    _set_table_cell(action_table, 0, 1, "措施")
    for idx, item in enumerate(actions, start=1):
        _set_table_cell(action_table, idx, 0, str(idx))
        _set_table_cell(action_table, idx, 1, item)

    doc.add_heading("四、执行安排与预期成效", level=1)
    doc.add_paragraph(recommendation or "建议优先执行低成本、可快速落地的调温与运行优化策略。")
    doc.add_paragraph("建议建立月度复盘机制，跟踪执行率、温控舒适度与能耗强度变化。")
    doc.add_paragraph("附注：本报告为固定模板自动生成版本，适用于业务执行与留档。")

    chart_paths = _normalize_chart_paths(chart_image_paths)
    _append_chart_section(doc, chart_paths, heading="五、图表分析")
    if not analysis_insights:
        auto_insights = [
            "曲线图可用于识别高峰时段与空调负荷同步变化区间。",
            "分项柱状图可用于判断空调在总用电中的主导程度。",
            "散点图与拟合线可用于评估气温变化对空调策略的敏感性。",
        ]
        _append_chart_insights(doc, auto_insights)
    else:
        _append_chart_insights(doc, analysis_insights)

    saved_path = _save_docx_atomic(doc, out_path)
    return {
        "ok": True,
        "path": saved_path,
        "filename": Path(saved_path).name,
        "template": "energy_advice_v2",
        "charts_embedded": [str(p) for p in chart_paths],
        "analysis_insights": analysis_insights or [],
    }

