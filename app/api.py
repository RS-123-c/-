from __future__ import annotations
import os
import re
import sys
from pathlib import Path
from typing import Any

import httpx
import pandas as pd
from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from docx import Document

PROJECT_ROOT = Path(__file__).resolve().parent.parent
WEB_DIR = PROJECT_ROOT / "web"
TOOL_BINDINGS_DIR = PROJECT_ROOT / "deepagent_template" / "skills" / "szu_tool_bindings"
DATA_DIR = (PROJECT_ROOT / "data").resolve()

if str(TOOL_BINDINGS_DIR) not in sys.path:
    sys.path.insert(0, str(TOOL_BINDINGS_DIR))

os.environ.setdefault("BISHE2_SKILLS_REPO_ROOT", str(PROJECT_ROOT))
os.environ.setdefault("BISHE2_SKILLS_DATA_DIR", str((PROJECT_ROOT / "data").resolve()))
os.environ.setdefault("BISHE2_SKILLS_TEMPLATE_DIR", str((PROJECT_ROOT / "templates").resolve()))

from deepagent_template.skills.szu_tool_bindings import campus_tool_impl as impl  # noqa: E402
from deepagent_template.skills.szu_tool_bindings import campus_analytics as analytics  # noqa: E402
from deepagent_template.skills.szu_tool_bindings import campus_doc_writer as doc_writer  # noqa: E402
from deepagent_template.run_deep_agent import invoke_deep_agent  # noqa: E402

app = FastAPI(title="SZU Carbon Digital Twin API", version="1.0.0")

if WEB_DIR.exists():
    app.mount("/dashboard-assets", StaticFiles(directory=str(WEB_DIR)), name="dashboard-assets")


class AgentRunRequest(BaseModel):
    user_input: str
    session_id: str | None = None


def _is_general_chat(text: str) -> bool:
    t = (text or "").strip()
    if not t:
        return True
    smalltalk = (
        "你好",
        "您好",
        "hi",
        "hello",
        "在吗",
        "你是谁",
        "你能做什么",
        "谢谢",
        "再见",
    )
    business_markers = (
        "碳",
        "排放",
        "核算",
        "空调",
        "天气",
        "曲线图",
        "柱状图",
        "散点图",
        "图表",
        "查询",
        "docx",
        "word",
        "报告",
    )
    if any(k in t.lower() for k in smalltalk):
        if not any(k in t for k in business_markers):
            return True
    if not any(k in t for k in business_markers):
        # For non-business generic messages, avoid forcing business pipelines.
        return True
    return False


def _run_general_chat(user_input: str) -> dict[str, Any]:
    text = (user_input or "").strip()
    if not text:
        reply = "你好，我在。你可以让我做碳排放核算、空调数据查询、画图表或生成报告。"
    elif any(k in text.lower() for k in ("你好", "您好", "hi", "hello")):
        reply = "你好！我是深大能碳助手。你可以直接说：查询某日空调数据、生成曲线图、或生成碳核算报告。"
    else:
        reply = "我收到了你的消息。若你要业务功能，请告诉我时间范围和目标（例如：查询2020-05-01空调数据）。"
    return {
        "assistant_text": reply,
        "structured_result": {
            "scene": "general_chat",
            "advice_text": reply,
            "visualization": {"power_breakdown": [], "weather_table": []},
        },
    }


def _extract_month(text: str) -> str:
    m = re.search(r"(20\d{2})[-/年](0?[1-9]|1[0-2])", text)
    if not m:
        return ""
    return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"


def _extract_date_range(text: str) -> tuple[str, str]:
    matches = re.findall(r"(20\d{2}[-/]\d{1,2}[-/]\d{1,2})", text)
    if len(matches) >= 2:
        return matches[0], matches[1]
    return "", ""


def _extract_single_date(text: str) -> str:
    m = re.search(r"(20\d{2}[-/]\d{1,2}[-/]\d{1,2})", text)
    return m.group(1) if m else ""

def _extract_docx_filename(text: str) -> str:
    m = re.search(r"文件名称为[:：]\s*([^\s]+?\.docx)\b", text, flags=re.IGNORECASE)
    if m:
        return m.group(1).strip().strip('"').strip("'")
    m = re.search(r"文件名为[:：]\s*([^\s]+?\.docx)\b", text, flags=re.IGNORECASE)
    if m:
        return m.group(1).strip().strip('"').strip("'")
    return ""


def _extract_image_filename(text: str) -> str:
    m = re.search(r"(?:文件名称为|文件名为)[:：]\s*([^\s]+?\.(?:png|jpg|jpeg|webp|svg))\b", text, flags=re.IGNORECASE)
    if m:
        return m.group(1).strip().strip('"').strip("'")
    return ""


def _wants_docx(text: str) -> bool:
    t = text.lower()
    return any(k in t for k in ("docx", ".docx", "word", "保存到data", "保存到 data", "保存到 data 目录", "保存到data目录"))


def _write_carbon_docx(filename: str, report_title: str, report_sections: list[tuple[str, str]]) -> str:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    safe_name = Path(filename).name if filename else "深圳大学_碳排放核算_最新.docx"
    out_path = (DATA_DIR / safe_name).resolve()
    doc = Document()
    doc.add_heading(report_title, level=0)
    for heading, body in report_sections:
        doc.add_heading(heading, level=1)
        for para in [p.strip() for p in str(body).split("\n") if p.strip()]:
            doc.add_paragraph(para)
    doc.save(str(out_path))
    return str(out_path)


def _pick_scene(user_input: str) -> str:
    s = user_input.lower()
    if any(k in s for k in ("曲线图", "柱状图", "散点图", "图表", "查询")):
        return "cooling_optimization"
    if any(k in s for k in ("天气", "气温", "空调", "降温", "制冷", "建议")):
        return "cooling_optimization"
    return "carbon_report"


def _power_breakdown_from_aggregate(agg: dict[str, Any]) -> list[dict[str, Any]]:
    breakdown = agg.get("breakdown") or {}
    return [
        {"name": "电视", "value": float(breakdown.get("television", 0.0))},
        {"name": "洗衣机", "value": float(breakdown.get("laundry", 0.0))},
        {"name": "空调", "value": float(breakdown.get("airconditioner", 0.0))},
        {"name": "其他", "value": float(breakdown.get("others", 0.0))},
    ]


def _is_business_query(text: str) -> bool:
    t = (text or "").strip()
    markers = ("碳", "排放", "核算", "空调", "天气", "曲线图", "柱状图", "散点图", "图表", "查询", "报告", "能耗")
    return any(k in t for k in markers)


def _fallback_power_breakdown(user_input: str) -> list[dict[str, Any]]:
    """Best-effort breakdown so left pie chart can always refresh on business queries."""
    start_date, end_date = _extract_date_range(user_input)
    month = _extract_month(user_input) or "2020-05"
    try:
        if start_date and end_date:
            agg = impl.aggregate_szu_consumption(start_date=start_date, end_date=end_date)
        elif start_date:
            agg = impl.aggregate_szu_consumption(start_date=start_date, end_date=start_date)
        else:
            agg = impl.aggregate_szu_consumption(month=month)
        return _power_breakdown_from_aggregate(agg)
    except Exception:
        return []


def _fallback_weather_table(user_input: str) -> list[dict[str, Any]]:
    """
    Fill right-side table based on user-specified time range.
    Uses Book1 historical rows (temp available; weather/humidity/wind as placeholders).
    """
    start_date, end_date = _extract_date_range(user_input)
    one_day = _extract_single_date(user_input)
    if one_day and not start_date and not end_date:
        start_date, end_date = one_day, one_day
    if not start_date and not end_date:
        return []
    try:
        rows = _fetch_historical_weather_rows(start_date=start_date, end_date=end_date, limit=240)
        if rows:
            return rows
    except Exception:
        pass
    # Degrade gracefully only when historical weather API is unavailable.
    try:
        return _weather_rows_from_book1(start_date=start_date, end_date=end_date, limit=200)
    except Exception:
        return []


def _weather_code_to_text(code: int) -> str:
    mapping = {
        0: "晴",
        1: "基本晴",
        2: "局部多云",
        3: "阴",
        45: "雾",
        48: "雾凇",
        51: "小毛雨",
        53: "毛雨",
        55: "强毛雨",
        61: "小雨",
        63: "中雨",
        65: "大雨",
        71: "小雪",
        73: "中雪",
        75: "大雪",
        80: "阵雨",
        81: "较强阵雨",
        82: "强阵雨",
        95: "雷暴",
    }
    return mapping.get(int(code), "未知")


def _wind_power_text(speed_kmh: float) -> str:
    s = float(speed_kmh)
    if s < 1:
        return "0级"
    if s < 6:
        return "1级"
    if s < 12:
        return "2级"
    if s < 20:
        return "3级"
    if s < 29:
        return "4级"
    if s < 39:
        return "5级"
    if s < 50:
        return "6级"
    return "7级+"


def _wind_dir_text(deg: float) -> str:
    dirs = ["北风", "东北风", "东风", "东南风", "南风", "西南风", "西风", "西北风", "北风"]
    idx = int((float(deg) + 22.5) // 45)
    return dirs[idx]


def _fetch_historical_weather_rows(start_date: str, end_date: str, limit: int = 120) -> list[dict[str, Any]]:
    """
    Fetch historical hourly weather for SZU location (Nanshan, Shenzhen) via Open-Meteo Archive.
    """
    st = pd.to_datetime(start_date, errors="coerce", format="mixed")
    et = pd.to_datetime(end_date, errors="coerce", format="mixed")
    if pd.isna(st) or pd.isna(et):
        return []
    if len(str(end_date).strip()) <= 10:
        et = et.normalize() + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)

    start_day = st.strftime("%Y-%m-%d")
    end_day = et.strftime("%Y-%m-%d")
    url = "https://archive-api.open-meteo.com/v1/archive"
    params = {
        "latitude": 22.5333,
        "longitude": 113.9333,
        "start_date": start_day,
        "end_date": end_day,
        "timezone": "Asia/Shanghai",
        "hourly": "temperature_2m,relative_humidity_2m,weather_code,wind_speed_10m,wind_direction_10m",
    }
    with httpx.Client(timeout=20.0) as client:
        resp = client.get(url, params=params)
        resp.raise_for_status()
        data = resp.json()

    hourly = data.get("hourly") or {}
    times = hourly.get("time") or []
    temp = hourly.get("temperature_2m") or []
    hum = hourly.get("relative_humidity_2m") or []
    code = hourly.get("weather_code") or []
    ws = hourly.get("wind_speed_10m") or []
    wd = hourly.get("wind_direction_10m") or []

    per_day: dict[str, list[dict[str, float]]] = {}
    for i in range(min(len(times), len(temp), len(hum), len(code), len(ws), len(wd))):
        ts = pd.to_datetime(times[i], errors="coerce", format="mixed")
        if pd.isna(ts):
            continue
        if ts < st or ts > et:
            continue
        day_key = ts.strftime("%Y-%m-%d")
        per_day.setdefault(day_key, []).append(
            {
                "temp": float(temp[i]),
                "humidity": float(hum[i]),
                "code": float(code[i]),
                "wind_speed": float(ws[i]),
                "wind_deg": float(wd[i]),
            }
        )

    out: list[dict[str, Any]] = []
    for day in sorted(per_day.keys()):
        arr = per_day[day]
        if not arr:
            continue
        avg_temp = sum(x["temp"] for x in arr) / len(arr)
        avg_hum = sum(x["humidity"] for x in arr) / len(arr)
        avg_ws = sum(x["wind_speed"] for x in arr) / len(arr)
        avg_wd = sum(x["wind_deg"] for x in arr) / len(arr)
        avg_code = round(sum(x["code"] for x in arr) / len(arr))
        out.append(
            {
                "time": f"{day} 00:00:00",
                "weather": _weather_code_to_text(int(avg_code)),
                "temp": f"{avg_temp:.1f}",
                "humidity": f"{int(round(avg_hum))}%",
                "windDir": _wind_dir_text(avg_wd),
                "windPower": _wind_power_text(avg_ws),
            }
        )
    return out[:limit]


def _weather_rows_from_book1(start_date: str = "", end_date: str = "", limit: int = 36) -> list[dict[str, Any]]:
    df = impl._load_book1_df().copy()
    if start_date and end_date:
        st = pd.to_datetime(start_date, errors="coerce", format="mixed")
        et = pd.to_datetime(end_date, errors="coerce", format="mixed")
        if pd.notna(st) and pd.notna(et):
            if len(end_date) <= 10:
                et = et.normalize() + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
            df = df[(df["date"] >= st) & (df["date"] <= et)]

    if df.empty:
        return []

    sample = df.sort_values("date").head(limit)
    rows: list[dict[str, Any]] = []
    for _, r in sample.iterrows():
        rows.append(
            {
                "time": str(r["date"]),
                "weather": "-",
                "temp": f"{float(r.get('temp', 0.0)):.1f}",
                "humidity": "-",
                "windDir": "-",
                "windPower": "-",
            }
        )
    return rows


def _run_carbon_scene(user_input: str) -> dict[str, Any]:
    month = _extract_month(user_input) or "2020-05"
    start_date, end_date = _extract_date_range(user_input)
    if start_date and end_date:
        agg = impl.aggregate_szu_consumption(start_date=start_date, end_date=end_date)
    else:
        agg = impl.aggregate_szu_consumption(month=month)

    ef = impl.get_emission_factor()
    carbon = impl.calculate_carbon_emission(float(agg["total_kwh"]), float(ef["factor_value"]))

    structured = {
        "scene": "carbon_report",
        "period_label": agg["period_label"],
        "period_start": agg["period_start"],
        "period_end": agg["period_end"],
        "n_rows": agg["n_rows"],
        "mean_temp_c": agg.get("mean_temp_c"),
        "mean_ac_rate": agg.get("mean_ac_rate"),
        "consumption_summary": {
            "total_kwh": agg["total_kwh"],
            "television": agg["breakdown"]["television"],
            "laundry": agg["breakdown"]["laundry"],
            "airconditioner": agg["breakdown"]["airconditioner"],
            "others": agg["breakdown"]["others"],
        },
        "carbon_summary": {
            "emission_factor": ef["factor_value"],
            "carbon_emission": carbon["carbon_emission"],
            "unit": carbon["unit"],
        },
        "advice_text": "",
        "visualization": {
            "power_breakdown": _power_breakdown_from_aggregate(agg),
            "weather_table": [],
        },
    }

    # Build a fuller report text (matches the user's desired structure)
    st = structured["period_start"]
    et = structured["period_end"]
    n = structured["n_rows"]
    total = structured["consumption_summary"]["total_kwh"]
    tv = structured["consumption_summary"]["television"]
    ld = structured["consumption_summary"]["laundry"]
    ac = structured["consumption_summary"]["airconditioner"]
    ot = structured["consumption_summary"]["others"]
    factor = structured["carbon_summary"]["emission_factor"]
    kg = structured["carbon_summary"]["carbon_emission"]
    tco2 = round(float(kg) / 1000.0, 2)
    mean_temp = structured.get("mean_temp_c")
    mean_ac_rate = structured.get("mean_ac_rate")

    report_title = f"深圳大学碳排放核算报告（{st}~{et}）"
    s1 = (
        f"统计时段：{st} ~ {et}，共 {n} 条分钟数据。\n"
        "数据来源：Book1.xlsx 分钟级汇总。"
    )
    s2 = (
        f"总用电量 {total} kWh。\n"
        "总用电量取该时段内各分钟行「电视+洗衣机+空调+其他」之和的累计（与四类分别求和再相加一致）。\n"
        f"分项电量（kWh）：电视 {tv:.4f}，洗衣机 {ld:.4f}，空调 {ac:.4f}，其他 {ot:.4f}。"
    )
    s3 = f"排放因子 {factor} kgCO2/kWh，碳排放总量 {kg} kgCO2（约 {tco2} 吨 CO2）。"
    s4 = f"时段平均气温 {mean_temp}℃，平均空调负荷比 {mean_ac_rate}。"

    full_text = (
        f"当前碳排放报告 {st}~{et}\n"
        f"一、统计时段与数据来源\n{s1}\n"
        f"二、用电量与分项\n{s2}\n"
        f"三、碳排放核算\n{s3}\n"
        f"四、气温与空调负荷\n{s4}"
    )
    structured["advice_text"] = full_text

    # Optional docx export when the user requests it
    if _wants_docx(user_input):
        filename = _extract_docx_filename(user_input)
        out_path = _write_carbon_docx(
            filename=filename,
            report_title=report_title,
            report_sections=[
                ("一、统计时段与数据来源", s1),
                ("二、用电量与分项", s2),
                ("三、碳排放核算", s3),
                ("四、气温与空调负荷", s4),
            ],
        )
        structured["carbon_docx_path"] = out_path

    return {
        "assistant_text": structured["advice_text"],
        "structured_result": structured,
    }


def _run_cooling_scene(user_input: str) -> dict[str, Any]:
    start_date, end_date = _extract_date_range(user_input)
    one_day = _extract_single_date(user_input)
    if one_day and not start_date and not end_date:
        start_date, end_date = one_day, one_day

    # 1) AC data query
    if "查询" in user_input and "空调" in user_input and all(k not in user_input for k in ("曲线图", "柱状图", "散点图", "图表")):
        q = analytics.query_szu_ac_data(query_date=one_day, start_date=start_date, end_date=end_date, group_by="hour")
        return {
            "assistant_text": (
                f"空调数据查询完成：{q.get('period_start')} ~ {q.get('period_end')}，"
                f"共 {q.get('n_rows')} 条，空调用电总量 {q.get('airconditioner_kwh_total')} kWh。"
            ),
            "structured_result": {
                "scene": "cooling_query",
                "advice_text": "已返回按小时汇总的空调数据。",
                "query_result": q,
                "visualization": {"power_breakdown": [], "weather_table": []},
            },
        }

    # 2) chart requests
    if "曲线图" in user_input or "柱状图" in user_input or "散点图" in user_input or "图表" in user_input:
        img_name = _extract_image_filename(user_input)
        chart_paths: list[str] = []
        chart_meta: dict[str, Any] = {}
        if "曲线图" in user_input:
            rs = analytics.export_szu_trend_line_chart(start_date=start_date, end_date=end_date, filename=img_name or "")
            chart_paths.append(rs["path"])
            chart_meta["trend"] = rs
        if "柱状图" in user_input:
            rs = analytics.export_szu_breakdown_bar_chart(start_date=start_date, end_date=end_date, filename=img_name or "")
            chart_paths.append(rs["path"])
            chart_meta["bar"] = rs
        if "散点图" in user_input:
            rs = analytics.export_szu_temp_ac_scatter_chart(start_date=start_date, end_date=end_date, filename=img_name or "")
            chart_paths.append(rs["path"])
            chart_meta["scatter"] = rs
        if ("图表" in user_input) and not chart_paths:
            bundle = analytics.export_szu_analysis_chart_bundle(start_date=start_date, end_date=end_date)
            chart_paths = bundle["chart_paths"]
            chart_meta = bundle

        insights = analytics.analyze_szu_energy_patterns(start_date=start_date, end_date=end_date).get("suggestions", [])

        # optional report generation with charts
        doc_path = None
        if _wants_docx(user_input):
            filename = _extract_docx_filename(user_input) or "深圳大学_空调图表分析_最新.docx"
            doc_ret = doc_writer.generate_energy_saving_advice_docx(
                report_title="深圳大学空调图表分析报告",
                weather_summary="基于 Book1 历史数据分析（无实时天气依赖）。",
                profile_summary=f"分析时段：{start_date or '全量'} ~ {end_date or '全量'}。",
                key_actions=insights[:5],
                recommendation="建议依据图表峰谷特征优化空调运行策略。",
                chart_image_paths=chart_paths,
                analysis_insights=insights[:6],
                filename=filename,
            )
            doc_path = doc_ret.get("path")

        return {
            "assistant_text": f"图表生成完成，共 {len(chart_paths)} 张。" + (f" 报告已生成：{doc_path}" if doc_path else ""),
            "structured_result": {
                "scene": "cooling_chart",
                "advice_text": "已完成图表分析并给出建议。",
                "chart_paths": chart_paths,
                "chart_meta": chart_meta,
                "analysis_insights": insights[:6],
                "report_docx_path": doc_path,
                "visualization": {"power_breakdown": [], "weather_table": []},
            },
        }

    # 3) default cooling optimization
    weather = impl.get_weather(impl._szu_weather_amap_city())
    profile = impl.analyze_szu_temp_ac_profile()
    advice = impl.generate_szu_ac_advice(weather_data=weather, historical_profile=profile)

    md_body = (advice.get("advice_markdown") or "").strip()
    one_line = (advice.get("recommendation") or "").strip()
    structured = {
        "scene": "cooling_optimization",
        "weather_now": weather,
        "historical_profile": {
            "n_rows": profile.get("n_rows"),
            "corr_temp_ac_rate": profile.get("corr_temp_ac_rate"),
            "temp_bins": profile.get("temp_bins"),
        },
        # 仪表盘 extractAdvice 优先读 advice_text：须放完整建议正文，勿仅放一句 data 依据
        "advice_text": md_body or one_line or "已根据历史画像生成空调建议。",
        "advice_markdown": md_body,
        "advice_basis_line": one_line,
        "visualization": {
            "power_breakdown": [],
            "weather_table": _weather_rows_from_book1(start_date=start_date, end_date=end_date),
        },
    }

    return {
        "assistant_text": structured["advice_markdown"] or structured["advice_text"],
        "structured_result": structured,
    }


@app.get("/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/dashboard")
def dashboard() -> HTMLResponse:
    index_path = WEB_DIR / "index.html"
    if not index_path.exists():
        raise HTTPException(status_code=404, detail="Dashboard page not found.")
    css_path = WEB_DIR / "styles.css"
    js_path = WEB_DIR / "app.js"
    css_v = int(css_path.stat().st_mtime) if css_path.exists() else 0
    js_v = int(js_path.stat().st_mtime) if js_path.exists() else 0
    html = index_path.read_text(encoding="utf-8")
    html = html.replace("/dashboard-assets/styles.css", f"/dashboard-assets/styles.css?v={css_v}")
    html = html.replace("/dashboard-assets/app.js", f"/dashboard-assets/app.js?v={js_v}")
    return HTMLResponse(
        content=html,
        headers={
            "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
            "Pragma": "no-cache",
            "Expires": "0",
        },
    )


@app.get("/")
def root_redirect() -> RedirectResponse:
    return RedirectResponse(url="/dashboard", status_code=307)


@app.post("/agent/run")
async def agent_run(payload: AgentRunRequest) -> dict[str, Any]:
    sid = (payload.session_id or "dashboard-default").strip() or "dashboard-default"
    try:
        assistant_text, _raw = await invoke_deep_agent(payload.user_input, thread_id=f"web-{sid}")

        # Best-effort extraction for frontend artifact panel.
        docx_match = re.search(r"([^\s\\/:*?\"<>|]+?\.docx)\b", assistant_text, flags=re.IGNORECASE)
        chart_matches = re.findall(r"([A-Za-z]:\\[^\n\r]*?\.(?:png|jpg|jpeg|webp|svg))", assistant_text, flags=re.IGNORECASE)

        structured = {
            "scene": "deepagent_autonomous",
            "advice_text": assistant_text,
            "report_docx_path": str((DATA_DIR / docx_match.group(1)).resolve()) if docx_match else None,
            "chart_paths": chart_matches,
            "visualization": {"power_breakdown": [], "weather_table": []},
        }
        if _is_business_query(payload.user_input):
            structured["visualization"]["power_breakdown"] = _fallback_power_breakdown(payload.user_input)
            structured["visualization"]["weather_table"] = _fallback_weather_table(payload.user_input)
        return {"assistant_text": assistant_text, "structured_result": structured}
    except Exception as exc:
        # Fail-open for smalltalk to avoid user-facing HTTP 500 in normal chat.
        if _is_general_chat(payload.user_input):
            return _run_general_chat(payload.user_input)
        return {
            "assistant_text": f"当前请求调用失败：{type(exc).__name__}。请稍后重试，或换一个更具体的业务指令。",
            "structured_result": {
                "scene": "deepagent_error",
                "advice_text": f"Agent run failed: {type(exc).__name__}: {exc}",
                "visualization": {"power_breakdown": [], "weather_table": []},
            },
        }

