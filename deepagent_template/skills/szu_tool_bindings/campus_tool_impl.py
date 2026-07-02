"""
深圳大学能碳业务实现（原 app.tools + app.campus_ac_advice），仅依赖环境变量与
`BISHE2_SKILLS_REPO_ROOT` / `BISHE2_SKILLS_DATA_DIR` / `BISHE2_SKILLS_TEMPLATE_DIR`（由 run_deep_agent 设置）。
"""
from __future__ import annotations

import json
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import httpx
import numpy as np
import pandas as pd

# ---------------------------------------------------------------------------
# 路径与配置（不 import app）
# ---------------------------------------------------------------------------


def _repo_root() -> Path:
    return Path(os.environ["BISHE2_SKILLS_REPO_ROOT"]).resolve()


def _data_dir() -> Path:
    return Path(os.environ.get("BISHE2_SKILLS_DATA_DIR") or (_repo_root() / "data")).resolve()


def _template_dir() -> Path:
    return Path(os.environ.get("BISHE2_SKILLS_TEMPLATE_DIR") or (_repo_root() / "templates")).resolve()


def _amap_api_key() -> str:
    return (os.getenv("AMAP_API_KEY") or os.getenv("AMAP_KEY") or "").strip()


def _emission_factor() -> float:
    return float(os.getenv("EMISSION_FACTOR", "0.5878"))


def _amap_city() -> str:
    return (os.getenv("AMAP_CITY", "杭州") or "杭州").strip()


def _szu_weather_amap_city() -> str:
    return (os.getenv("SZU_WEATHER_AMAP_CITY", "440305") or "440305").strip()


def _ac_playbook_path() -> Path:
    p = (os.getenv("BISHE2_AC_PLAYBOOK") or "").strip()
    if p:
        return Path(p)
    return _template_dir() / "校园空调节能通俗策略.md"


def _ac_playbook_max_chars() -> int:
    return int(os.getenv("BISHE2_AC_PLAYBOOK_MAX_CHARS", "32000")) or 32000


def _ac_advice_llm_timeout() -> float:
    return float(os.getenv("BISHE2_AC_ADVICE_LLM_TIMEOUT", "90"))


def _llm_api_key() -> str:
    return (os.getenv("LLM_API_KEY") or os.getenv("OPENAI_API_KEY") or "").strip()


def _llm_base_url() -> str:
    return (os.getenv("LLM_BASE_URL") or os.getenv("OPENAI_BASE_URL") or "").strip()


def _llm_model() -> str:
    return (os.getenv("LLM_MODEL") or "gpt-4o-mini").strip()


# ---------------------------------------------------------------------------
# Book1 与用电统计（原 app.tools）
# ---------------------------------------------------------------------------

_book1_df_cache: tuple[str, float, pd.DataFrame] | None = None


def _is_calendar_date_only_token(s: str) -> bool:
    t = str(s).strip()
    return bool(re.fullmatch(r"\d{4}[-/]\d{1,2}[-/]\d{1,2}", t))


def _book1_path() -> Path:
    path = _data_dir() / "Book1.xlsx"
    if path.is_file():
        return path.resolve()
    raise FileNotFoundError(
        "未找到深圳大学分钟级数据集：请将 Book1.xlsx 放在 data 目录下，"
        "列需包含 date、television、laundry、airconditioner、others、空调负荷比(ac rate)；"
        "气温可为列名 temp，或按 Excel 第七列（无 temp 表头时由程序读取为温度）。"
    )


def _normalize_book1_columns(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    mapping: Dict[str, str] = {}
    for c in out.columns:
        key = str(c).strip().lower().replace(" ", "_").replace("-", "_")
        mapping[c] = key
    out = out.rename(columns=mapping)
    if "acrate" in out.columns and "ac_rate" not in out.columns:
        out["ac_rate"] = out["acrate"]
    if "air_conditioner" in out.columns and "airconditioner" not in out.columns:
        out["airconditioner"] = out["air_conditioner"]
    for need in ("date", "television", "laundry", "airconditioner", "others"):
        if need not in out.columns:
            raise ValueError(f"数据集缺少必要列: {need}，当前列为: {list(out.columns)}")
    if "temp" not in out.columns:
        if len(out.columns) >= 7:
            out["temp"] = pd.to_numeric(out.iloc[:, 6], errors="coerce")
        else:
            raise ValueError(
                "数据集缺少气温列 temp，且列数不足 7 列，无法按第七列推断温度；当前列为: "
                + str(list(out.columns))
            )
    if "ac_rate" not in out.columns:
        for c in out.columns:
            if "ac" in c and "rate" in c:
                out["ac_rate"] = out[c]
                break
    if "ac_rate" not in out.columns:
        raise ValueError("数据集缺少空调负荷比列（期望列名含 ac 与 rate，如 ac rate）")
    out["date"] = pd.to_datetime(out["date"], errors="coerce", format="mixed")
    out = out.dropna(subset=["date"])
    for col in ("television", "laundry", "airconditioner", "others", "ac_rate", "temp"):
        out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0.0)
    return out


def _weather_location_note(city: str) -> str:
    if str(city).strip() == str(_szu_weather_amap_city()).strip():
        return "代表深圳大学所在南山区实况，作校园室外参考。"
    return "实况天气为高德行政区/城市级参考数据。"


def _load_book1_df() -> pd.DataFrame:
    global _book1_df_cache
    path = _book1_path()
    key = str(path.resolve())
    try:
        mtime = path.stat().st_mtime
    except OSError:
        mtime = 0.0
    if _book1_df_cache and _book1_df_cache[0] == key and _book1_df_cache[1] == mtime:
        return _book1_df_cache[2]
    df = pd.read_excel(path, engine="openpyxl")
    out = _normalize_book1_columns(df)
    _book1_df_cache = (key, mtime, out)
    return out


def summarize_szu_dataset_meta() -> Dict[str, Any]:
    df = _load_book1_df()
    return {
        "site": "深圳大学",
        "min_date": str(df["date"].min()),
        "max_date": str(df["date"].max()),
        "n_rows": int(len(df)),
        "columns": list(df.columns),
        "source": str(_book1_path()),
    }


def aggregate_szu_consumption(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
) -> Dict[str, Any]:
    df = _load_book1_df()

    start_raw = str(start_date).strip()
    end_raw = str(end_date).strip()
    use_range = bool(start_raw and end_raw)
    if use_range:
        st = pd.to_datetime(start_raw, errors="coerce", format="mixed")
        et = pd.to_datetime(end_raw, errors="coerce", format="mixed")
        if pd.isna(st) or pd.isna(et):
            raise ValueError(
                "start_date / end_date 无法解析；支持 YYYY-MM-DD、2020/5/1 或与数据一致的 2020/5/1 0:00:00 等格式"
            )
        start_only = _is_calendar_date_only_token(start_raw)
        end_only = _is_calendar_date_only_token(end_raw)
        start_b = st.normalize() if start_only else st
        if end_only:
            end_day = et.normalize()
            if end_day < start_b.normalize():
                raise ValueError("结束日期不能早于开始日期")
            end_exclusive = end_day + pd.Timedelta(days=1)
            mask = (df["date"] >= start_b) & (df["date"] < end_exclusive)
            period_label = f"{start_b.date()}~{end_day.date()}"
        else:
            if et < start_b:
                raise ValueError("结束时间不能早于开始时间")
            mask = (df["date"] >= start_b) & (df["date"] <= et)
            period_label = f"{start_raw}~{end_raw}"
    else:
        m = str(month).strip()
        if not m:
            raise ValueError("请提供 month（YYYY-MM）或 start_date + end_date（日历日或带时刻字符串）")
        if not re.fullmatch(r"\d{4}-\d{2}", m):
            raise ValueError("month 须为 YYYY-MM，例如 2020-05")
        y, mon = int(m[:4]), int(m[5:7])
        start = pd.Timestamp(year=y, month=mon, day=1)
        if mon == 12:
            end_exclusive = pd.Timestamp(year=y + 1, month=1, day=1)
        else:
            end_exclusive = pd.Timestamp(year=y, month=mon + 1, day=1)
        period_label = m

    if not use_range:
        sub = df[(df["date"] >= start) & (df["date"] < end_exclusive)].copy()
    else:
        sub = df.loc[mask].copy()
        if not sub.empty:
            period_label = f"{sub['date'].min()}~{sub['date'].max()}"
    if sub.empty:
        raise ValueError(
            f"在数据集中未找到时段 {period_label} 的有效记录，"
            f"请检查日期范围 {df['date'].min()} ~ {df['date'].max()}"
        )

    usage_cols = ("television", "laundry", "airconditioner", "others")
    total_kwh = float(sub.loc[:, usage_cols].sum(axis=1).sum())
    tv = float(sub["television"].sum())
    ld = float(sub["laundry"].sum())
    ac = float(sub["airconditioner"].sum())
    ot = float(sub["others"].sum())
    mean_temp = float(sub["temp"].mean())
    mean_ac_rate = float(sub["ac_rate"].mean())
    max_ac_rate = float(sub["ac_rate"].max())

    return {
        "site": "深圳大学",
        "month": period_label,
        "period_label": period_label,
        "period_start": str(sub["date"].min()),
        "period_end": str(sub["date"].max()),
        "n_rows": int(len(sub)),
        "total_kwh": round(total_kwh, 4),
        "breakdown": {
            "television": round(tv, 4),
            "laundry": round(ld, 4),
            "airconditioner": round(ac, 4),
            "others": round(ot, 4),
        },
        "mean_temp_c": round(mean_temp, 3),
        "mean_ac_rate": round(mean_ac_rate, 6),
        "max_ac_rate": round(max_ac_rate, 6),
        "source": str(_book1_path()),
    }


def get_emission_factor() -> Dict[str, Any]:
    ef = _emission_factor()
    return {
        "factor_name": "regional_grid_emission_factor",
        "factor_value": ef,
        "unit": "kgCO2/kWh",
    }


def calculate_carbon_emission(total_kwh: float, emission_factor: float) -> Dict[str, Any]:
    carbon_emission = round(total_kwh * emission_factor, 2)
    return {
        "formula": "carbon_emission = total_kwh * emission_factor",
        "total_kwh": total_kwh,
        "emission_factor": emission_factor,
        "carbon_emission": carbon_emission,
        "unit": "kgCO2",
    }


_ALIASES_TO_ADCODE: dict[str, str] = {
    "湘潭": "430300",
    "湘谭": "430300",
    "长沙": "430100",
    "株洲": "430200",
    "北京": "110000",
    "上海": "310000",
    "广州": "440100",
    "深圳": "440300",
    "杭州": "330100",
    "武汉": "420100",
    "成都": "510100",
    "南京": "320100",
    "西安": "610100",
    "重庆": "500000",
    "天津": "120000",
    "青岛": "370200",
    "厦门": "350200",
    "苏州": "320500",
}

_MOCK_WEATHER_RETURN = 34.0, 68.0, "晴热"


def coerce_weather_city_for_request(raw: str) -> str:
    s0 = (raw or "").strip()
    if re.fullmatch(r"\d{5,6}", s0):
        return s0
    for name in sorted(_ALIASES_TO_ADCODE.keys(), key=len, reverse=True):
        if name in s0:
            return name
    t = re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "", s0)
    for name in sorted(_ALIASES_TO_ADCODE.keys(), key=len, reverse=True):
        if name in t:
            return name
    if 2 <= len(s0) <= 8 and re.fullmatch(r"[\u4e00-\u9fa5]+", s0):
        return s0
    if 2 <= len(t) <= 6 and re.fullmatch(r"[\u4e00-\u9fa5]+", t) and t != s0:
        return t
    return s0


def _weather_normalize_name(name: str) -> str:
    t = str(name or "").strip()
    if t.endswith("市") and len(t) > 2:
        t = t[:-1]
    return t


def _weather_adcode_candidates(city: str) -> list[str]:
    c0 = coerce_weather_city_for_request(str(city or "").strip())
    if re.fullmatch(r"\d{5,6}", c0):
        return [c0]
    seen: set[str] = set()
    out: list[str] = []
    for cand in (c0, c0 + "市" if c0 and not c0.endswith("市") else None):
        if not cand or cand in seen:
            continue
        seen.add(cand)
        out.append(cand)
    base = _weather_normalize_name(c0)
    for key in (base, c0):
        if key and key in _ALIASES_TO_ADCODE and _ALIASES_TO_ADCODE[key] not in seen:
            ac = _ALIASES_TO_ADCODE[key]
            seen.add(ac)
            out.append(ac)
    for extra in (base + "市",):
        if extra in _ALIASES_TO_ADCODE and _ALIASES_TO_ADCODE[extra] not in seen:
            ac = _ALIASES_TO_ADCODE[extra]
            seen.add(ac)
            out.append(ac)
    return out if out else [c0 or str(_amap_city())]


def _amap_weather_lives(key: str, city_param: str) -> tuple[Any, str]:
    url = "https://restapi.amap.com/v3/weather/weatherInfo"
    response = httpx.get(
        url,
        params={"key": key, "city": city_param, "extensions": "base"},
        timeout=15.0,
    )
    response.raise_for_status()
    payload: dict[str, Any] = response.json()
    lives = payload.get("lives") or []
    st = str(payload.get("status", ""))
    if st == "1" and lives:
        return (lives, "")
    if st == "1" and not lives:
        return (
            None,
            "status=1 但 lives 为空（常因 city 不是城市名/正确 adcode；可依赖 coerce_weather_city_for_request 清洗）",
        )
    return (None, str(payload.get("info") or payload.get("infocode") or "no_lives"))


def get_weather(city: str = "") -> Dict[str, Any]:
    key = _amap_api_key()
    city_raw = str(city or "").strip()
    if not city_raw:
        city_raw = _amap_city()
    city_use = coerce_weather_city_for_request(city_raw)
    note = _weather_location_note(city_use)
    t0, h0, w0 = _MOCK_WEATHER_RETURN
    if not key:
        mock_report = "南山区（模拟）" if note.startswith("代表") else "参考城市（模拟）"
        return {
            "city": city_use,
            "city_query_raw": city_raw if city_raw != city_use else None,
            "report_city": mock_report,
            "temperature": t0,
            "humidity": h0,
            "weather": w0,
            "location_note": note,
            "source": "mock",
        }

    lives_ok: list[dict[str, Any]] | None = None
    used_param = city_use
    last_info = ""
    for ctry in _weather_adcode_candidates(city_use):
        try:
            lvs, einfo = _amap_weather_lives(key, ctry)
        except (httpx.HTTPError, OSError) as exc:
            last_info = str(exc)
            continue
        if lvs:
            lives_ok = lvs
            used_param = ctry
            break
        last_info = einfo

    if lives_ok:
        live = lives_ok[0]
        report_city = str(live.get("city") or live.get("province") or "").strip()
        n = _weather_location_note(used_param)
        out: Dict[str, Any] = {
            "city": used_param,
            "report_city": report_city,
            "temperature": float(live["temperature"]),
            "humidity": float(str(live.get("humidity", "0")).replace("%", "").strip() or 0),
            "weather": live["weather"],
            "location_note": n,
            "source": "amap",
        }
        if city_raw != used_param:
            out["city_query_raw"] = city_raw
        return out

    tried = _weather_adcode_candidates(city_use)[:4]
    fail_note = (
        f"高德未返回该地点实况（已按清洗后的城市尝试：{', '.join(tried) if tried else '—'}）。"
        f" {last_info or '无有效 lives'}。以下数值为本地占位，仅作界面不中断用。"
    )
    if city_raw and city_raw != city_use:
        fail_note = f"查询串已规范为「{city_use}」。" + fail_note
    if note and not note.startswith("代表"):
        fail_note = note + " " + fail_note
    if key:
        fail_note += (
            " 若本句仍与预期不符，请**重启**加载代码后的服务（旧版本不会把长句洗成城市名）。"
            " 已用规范城市名仍无实况时：登录高德控制台 → 应用与 Key，确认是 **Web 服务** 类型、已开通/具备 **天气/实况** 类接口调用权限且**日配额**未用尽。"
        )
    mock_report = (
        "南山区（模拟）" if str(city_use).strip() == str(_szu_weather_amap_city()).strip() else "参考城市（模拟）"
    )
    return {
        "city": city_use,
        "city_query_raw": city_raw if city_raw != city_use else None,
        "report_city": mock_report,
        "temperature": t0,
        "humidity": h0,
        "weather": w0,
        "location_note": fail_note,
        "source": "mock",
        "amap_error": last_info or "empty_lives",
    }


def analyze_szu_temp_ac_profile() -> Dict[str, Any]:
    df = _load_book1_df()
    edges = [-np.inf, 18, 22, 26, 30, np.inf]
    labels = ["<18℃", "18–22℃", "22–26℃", "26–30℃", "≥30℃"]
    df = df.copy()
    df["temp_bin"] = pd.cut(df["temp"], bins=edges, labels=labels, right=False)

    bins_out: List[Dict[str, Any]] = []
    for lab in labels:
        part = df[df["temp_bin"] == lab]
        if part.empty:
            bins_out.append(
                {
                    "temp_bin": lab,
                    "n": 0,
                    "mean_temp": None,
                    "mean_ac_rate": None,
                    "mean_airconditioner": None,
                }
            )
            continue
        bins_out.append(
            {
                "temp_bin": lab,
                "n": int(len(part)),
                "mean_temp": round(float(part["temp"].mean()), 3),
                "mean_ac_rate": round(float(part["ac_rate"].mean()), 6),
                "mean_airconditioner": round(float(part["airconditioner"].mean()), 6),
            }
        )

    corr = 0.0
    if len(df) > 2 and df["temp"].std() > 0 and df["ac_rate"].std() > 0:
        corr = float(np.corrcoef(df["temp"].values, df["ac_rate"].values)[0, 1])

    return {
        "site": "深圳大学",
        "n_rows": int(len(df)),
        "temp_bins": bins_out,
        "corr_temp_ac_rate": round(corr, 4),
        "source": str(_book1_path()),
    }


# ---------------------------------------------------------------------------
# 空调建议（原 app.campus_ac_advice）
# ---------------------------------------------------------------------------

_TEMP_SEGMENTS: list[tuple[str, float, float]] = [
    ("<18℃", -1e9, 18.0),
    ("18–22℃", 18.0, 22.0),
    ("22–26℃", 22.0, 26.0),
    ("26–30℃", 26.0, 30.0),
    ("≥30℃", 30.0, 1e9),
]


def _load_playbook() -> str:
    p = _ac_playbook_path()
    mx = _ac_playbook_max_chars()
    if p.is_file():
        try:
            t = p.read_text(encoding="utf-8")
            return t[:mx] if len(t) > mx else t
        except OSError:
            pass
    return ""


def _segment_name_for_t(cur: float) -> str:
    for name, lo, hi in _TEMP_SEGMENTS:
        if lo <= cur < hi:
            return name
    return "未归类"


def _n_rows_from_facts(facts: Dict[str, Any]) -> int:
    s1 = facts.get("步骤1_先吃透_当次实况与历史分档")
    if isinstance(s1, dict):
        return int(s1.get("总历史分钟行数_全部用于相关计算") or 0)
    return 0


def _facts_for_prompt(weather_data: Dict[str, Any], historical_profile: Dict[str, Any], cur_t: float) -> Dict[str, Any]:
    bins: List[Dict[str, Any]] = []
    raw_bins = list(historical_profile.get("temp_bins") or [])
    ars: list[tuple[str, float, int]] = []
    for b in raw_bins:
        if not b or not b.get("n"):
            continue
        ar = b.get("mean_ac_rate")
        if ar is None:
            ar = 0.0
        f_ar = float(ar) * 100.0
        n_n = int(b.get("n", 0) or 0)
        name = b.get("temp_bin") or "—"
        bins.append(
            {
                "这一气温段怎么划分": name,
                "深大历史里这会儿空调一般开到多_百分力": round(f_ar, 2),
                "有数据的分钟数": n_n,
            }
        )
        if n_n > 0 and ar is not None:
            ars.append((str(name), f_ar, n_n))

    seg_now = _segment_name_for_t(cur_t)
    cur_h = int(weather_data.get("humidity", 0) or 0)
    row_from_raw = next(
        (b for b in raw_bins if b and b.get("temp_bin") == seg_now and b.get("n", 0)),
        None,
    )
    if row_from_raw and row_from_raw.get("mean_ac_rate") is not None:
        row_match: Optional[tuple[str, float, int]] = (
            seg_now,
            float(row_from_raw["mean_ac_rate"]) * 100,
            int(row_from_raw.get("n", 0)),
        )
    else:
        row_match = next((r for r in ars if r[0] == seg_now), None) if ars else None
    extrem_rich = max(ars, key=lambda x: x[1]) if ars else None
    extrem_spare = min(ars, key=lambda x: x[1]) if ars else None
    corr = round(float(historical_profile.get("corr_temp_ac_rate") or 0.0), 2)

    analysis_hint: Dict[str, Any] = {
        "当前气温落在的温段名称": seg_now,
        "人话一句": "若分箱名与上段不完全一致，以分箱表为准对照",
        "和天气是否一起涨_数值越大越同涨": corr,
    }
    if row_match:
        analysis_hint["你这段在历史上空调平均开到多_百分力"] = round(row_match[1], 2)
        analysis_hint["该分箱有样本的分钟数"] = row_match[2]
    if extrem_rich and extrem_spare and extrem_rich[0] != extrem_spare[0]:
        analysis_hint["各温段对比_历史上开得最足的是哪段_约"] = f"{extrem_rich[0]}（约{extrem_rich[1]:.1f}）"
        analysis_hint["各温段对比_相对温和的是哪段_约"] = f"{extrem_spare[0]}（约{extrem_spare[1]:.1f}）"
    if cur_h >= 70:
        analysis_hint["体感和省钱提醒"] = "偏潮闷，可优先想通风减潮，不要只靠狂降温"
    elif cur_h < 50:
        analysis_hint["体感和省钱提醒"] = "偏干，可不必把温度压太低"

    return {
        "步骤1_先吃透_当次实况与历史分档": {
            "本地点实况_温度_湿度_字述": {
                "温度大约多少度": round(cur_t, 1),
                "湿度大概百分之多少": cur_h,
                "天气字述": (weather_data.get("weather") or "—")[:24],
            },
            "总历史分钟行数_全部用于相关计算": int(historical_profile.get("n_rows") or 0),
        },
        "步骤2_各温段上历史平均「空调开多足」_百分力表示": bins,
        "步骤3_上述分析要点": analysis_hint,
    }


def _llm_synthesize(playbook: str, facts: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    if not _llm_api_key():
        return None
    try:
        from langchain_core.messages import HumanMessage, SystemMessage
        from langchain_openai import ChatOpenAI
    except ImportError:
        return None

    sys_text = (
        "你是给深圳大学师生写「怎么开空调更省、也更舒服」的说明助手。下面有《策略知识库》和当次从校园历史算出来的数。\n\n"
        "**你写正文时必须按顺序做三件事**（在脑子里做完再写，不必单独标题写出步骤名）：\n"
        "1) **先分析《本次从校园数据里整理的事实》**：用一两句话点明今日本地点气温、湿度、天气字述；你落在哪一温段；"
        "各温段历史上「空调开多足」谁高谁低、与气温是否同涨。数字必须来自本 JSON，**不得编造**。\n"
        "2) **再调《策略知识库》**：必须覆盖知识库里**第 3 节（大中小间）**、**第 4 节（时段）**、**第 6 节（小白清单）**、**第 9 节（小情境）**各至少一条与今次气温、湿度、"
        "「天和用电是否一条线」相挂钩的**具体**说法（改写成人话，**禁止**用节号当小标题）；不抄全文、不堆无关章节。\n"
        "3) **写出可执行、好懂的正文**：因每次温湿度和分档不同，**写法必须随数据变化，忌固定套话、忌两次输出雷同**；"
        "结构可用多个 ## 小标题，含体感、人多人少、今天可怎么做、可省的电从哪来等。\n\n"
        "**用语（强制）**：日常口语；**禁止**在正文使用「冷水机、末端、预冷、相关系数、ac rate、负荷、occupancy」等行话，"
        "用大白话或一句比方代替。\n"
        "**篇幅**：主文**不少于 600 中文字**（在 JSON 的 markdown 里）。\n\n"
        "**输出**（只输出一个 JSON 对象，不要 ``` 围栏）：\n"
        "{\n"
        '  "markdown": "全文，用 ## 小标题的 markdown 正文",\n'
        '  "one_line_依据": "一句：参照知识库+深大多少条历史分钟与当次实况，数据路径可提一句"\n'
        "}"
    )
    user_payload = {
        "策略知识库_全篇或节选_请仅在需要时择要运用": playbook or "（无本地知识库文件，可仅凭事实与通识写，仍须通俗）",
        "本次_程序已先算好_历史气温与空调用电对比事实": facts,
    }
    kwargs: Dict[str, Any] = {
        "api_key": _llm_api_key(),
        "model": _llm_model(),
        "temperature": 0.52,
        "timeout": _ac_advice_llm_timeout(),
        "max_retries": 0,
        "max_tokens": 6000,
    }
    bu = _llm_base_url()
    if bu:
        kwargs["base_url"] = bu
    try:
        llm = ChatOpenAI(**kwargs)
    except Exception:
        return None

    try:
        resp = llm.invoke(
            [
                SystemMessage(content=sys_text),
                HumanMessage(content=json.dumps(user_payload, ensure_ascii=False, indent=2)),
            ]
        )
    except Exception:
        return None
    text = (resp.content or "").strip()
    if not text:
        return None
    m = re.search(r"\{[\s\S]*\}\s*$", text)
    if m:
        text = m.group(0)
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return {
            "markdown": text,
            "one_line_依据": (
                f"已参考深圳大学约 {_n_rows_from_facts(facts)} 条历史分钟与当前天气做归纳。"
            ),
        }


def _parse_playbook_section_bullets(md: str, section_ids: set[int]) -> dict[int, list[str]]:
    """从《校园空调节能通俗策略》类 markdown 中抽取 `## N.` 下以 `- ` 开头的要点行。"""
    out: dict[int, list[str]] = {n: [] for n in section_ids}
    cur = -1
    for raw in md.splitlines():
        line = raw.rstrip()
        m = re.match(r"^##\s+(\d+)\.\s*", line)
        if m:
            num = int(m.group(1))
            cur = num if num in section_ids else -1
            continue
        if cur > 0 and line.strip().startswith("- "):
            txt = line.strip()[2:].strip()
            if txt:
                out[cur].append(txt)
    return out


def _pick_playbook_bullets(
    sections: dict[int, list[str]], cur_t: float, cur_h: float, corr: float, hour: int
) -> list[str]:
    """按气温、湿度、相关性与本地时刻，从知识库 3/4/6/9 节各择若干条，忌重复、忌空泛套话。"""
    s3, s4, s6, s9 = (
        sections.get(3) or [],
        sections.get(4) or [],
        sections.get(6) or [],
        sections.get(9) or [],
    )
    picked: list[str] = []
    seen: set[str] = set()

    def _take(pool: list[str], pred, max_n: int | None = 1) -> int:
        if max_n is not None and max_n <= 0:
            return 0
        n = 0
        for line in pool:
            if line in seen:
                continue
            if pred(line):
                picked.append(line)
                seen.add(line)
                n += 1
                if max_n is not None and n >= max_n:
                    break
        return n

    # --- 第 3 节：最多 2 条 ---
    n3 = 0
    if hour >= 22 or hour < 7:
        n3 += _take(s3, lambda ln: "宿舍" in ln, 1)
    if cur_t >= 28:
        n3 += _take(s3, lambda ln: "大课室" in ln or "报告厅" in ln, 2 - n3)
        n3 += _take(s3, lambda ln: "图书馆" in ln, 2 - n3)
    elif cur_t >= 24:
        n3 += _take(s3, lambda ln: "图书馆" in ln, 2 - n3)
        n3 += _take(s3, lambda ln: "小讨论间" in ln or "研讨室" in ln, 2 - n3)
    else:
        n3 += _take(s3, lambda ln: "小讨论间" in ln or "研讨室" in ln, 2 - n3)
        n3 += _take(s3, lambda ln: "教师办公室" in ln or "系馆" in ln, 2 - n3)
    if n3 < 2:
        _take(s3, lambda _: True, 2 - n3)

    # --- 第 4 节：1 条 ---
    if hour >= 22 or hour < 7:
        _take(s4, lambda ln: "夜里" in ln or "宿舍" in ln, 1)
    elif 6 <= hour < 11:
        _take(s4, lambda ln: "早晨" in ln, 1)
    elif 11 <= hour < 14:
        _take(s4, lambda ln: "午饭" in ln, 1)
    elif 14 <= hour < 18:
        _take(s4, lambda ln: "下午" in ln and "晒" in ln, 1)
    elif 18 <= hour < 22:
        _take(s4, lambda ln: "晚课" in ln or "自修" in ln, 1)
    else:
        _take(s4, lambda _: True, 1)

    # --- 第 6 节：最多 3 条 ---
    s6_preds: list = []
    if cur_h >= 65:
        s6_preds.append(lambda ln: "潮" in ln)
    s6_preds.append(lambda ln: "人走" in ln or "屋空" in ln or "课休" in ln)
    if cur_t >= 27:
        s6_preds.append(lambda ln: "窗帘" in ln or "遮阳" in ln)
    s6_preds.append(lambda ln: "滤网" in ln or "进出风" in ln)
    s6_preds.append(lambda ln: "抬 1" in ln or "1℃" in ln)
    s6_preds.append(lambda ln: "分区" in ln or "半边" in ln)
    s6_count = 0
    for pred in s6_preds:
        if s6_count >= 3:
            break
        before = len(picked)
        _take(s6, pred, 1)
        if len(picked) > before:
            s6_count += 1

    # --- 第 9 节：1 条（优先最贴切的小情境；无命中再退到任意一条）---
    n9 = 0
    if abs(corr) < 0.12:
        n9 += _take(s9, lambda ln: "路标" in ln or "一条线" in ln, 1)
    if n9 == 0 and cur_t >= 28 and cur_h >= 65 and 12 <= hour < 18:
        n9 += _take(s9, lambda ln: "又热又潮" in ln, 1)
    if n9 == 0 and 22 <= cur_t < 28 and cur_h < 70:
        n9 += _take(s9, lambda ln: "讨论室" in ln and "三五" in ln, 1)
    if n9 == 0 and 24 <= cur_t < 31 and cur_h < 70:
        n9 += _take(s9, lambda ln: "图书馆" in ln and "靠窗" in ln, 1)
    if n9 == 0:
        n9 += _take(s9, lambda _: True, 1)

    # 去重保序、控制篇幅
    out_lines: list[str] = []
    seen2: set[str] = set()
    for ln in picked:
        key = ln[:120]
        if key in seen2:
            continue
        seen2.add(key)
        out_lines.append(ln)
    return out_lines[:14]


def _format_kb_block(lines: list[str], cur_t: float, cur_h: float, corr: float, hour: int) -> str:
    if not lines:
        return ""
    intro = (
        f"下面几条是从《校园空调节能通俗策略》里**按今天 {cur_t:.0f}℃、湿度约 {cur_h:.0f}%**、"
        f"本地大约 **{hour} 点**、以及历史上「天热空调是否跟着紧」**相关系数约 {corr:.2f}** 筛出来的，"
        f"可直接当检查清单用：\n\n"
    )
    body = "\n".join(f"- {ln}" for ln in lines)
    return intro + body + "\n\n"


def _template_synthesize(
    weather_data: Dict[str, Any],
    historical_profile: Dict[str, Any],
    cur_t: float,
    cur_h: float,
    corr: float,
    bins: List[Dict],
    playbook: str = "",
) -> Dict[str, Any]:
    cur_bin: Optional[Dict[str, Any]] = None
    for b in bins:
        if b.get("n", 0) and b.get("temp_bin") and "_range" in b:
            lo, hi = b["_range"]
            if lo <= cur_t < hi:
                cur_bin = b
                break
    n_rows = int(historical_profile.get("n_rows") or 0)
    src = str(historical_profile.get("source") or "")

    p1 = (
        f"先看你在外面这点：大约 **{cur_t:.0f}℃**、感觉上湿度大概 **{cur_h:.0f}%**（{weather_data.get('weather', '—')}），"
        f"属于「{('闷湿' if cur_h >= 70 else '还过得去')}」那类。\n"
    )
    p2 = ""
    if cur_bin and cur_bin.get("mean_ac_rate") is not None:
        p2 = (
            f"对照咱们学校**以前在这种气温附近**的用电习惯：同类的天气段里，空调这边大致开到「过去平均大概「"
            f"{float(cur_bin['mean_ac_rate']) * 100:.0f}」分力气」的档次（你把它理解成：那一阵子大家开得多齐、多足就行，不是算你个人）。\n"
            f"这意思是：今天不比别人「历史常态」**明显更费**，就已经算会过日子了；若今天人特少或特多，略高略低都正常。\n"
        )
    p3 = ""
    if cur_h >= 70:
        p3 = "**潮的时候**：别只盯着把温度一降再降；人觉得闷，可以先想到通风、减潮，比单纯低温省电，人也不易感冒。\n"
    if cur_t < 24:
        p3 += "**不算很热**：教室、空房间人不多时，尽量别一开机就顶格，留一点给后面更热的时候。\n"
    if cur_t >= 30:
        p3 += "**特热时**：人多的时段需求一起上来，要留意别同一分钟全楼一起从关拉到最猛——能**错开一点、分区域**更好。\n"
    hour = datetime.now().hour
    kb_lines: list[str] = []
    if playbook.strip():
        sec_map = _parse_playbook_section_bullets(playbook, {3, 4, 6, 9})
        if any(sec_map.values()):
            kb_lines = _pick_playbook_bullets(sec_map, cur_t, cur_h, corr, hour)
    kb_block = _format_kb_block(kb_lines, cur_t, cur_h, corr, hour)
    p3_head = ""
    if kb_block:
        p3_head = kb_block + "**再结合今天的体感与历史对表，补充记这几点**：\n"
    p4 = ""
    if abs(corr) < 0.1:
        p4 = "历史上「天越热空调就越齐刷刷开大」的线，拉得**不那么直**——可能课表、放假、人多少掺在里面了，所以**单日别拿一条温度死磕**，要配合教室有没有人空着。\n"
    elif abs(corr) > 0.3:
        p4 = "大体上，天气热起来时空调也会跟着紧起来——所以**看天的节奏**有参考价值，但仍要结合有没有大活动、放假。\n"
    if kb_block:
        p5 = (
            "**和知识库第 5、7 节同思路的习惯提醒**（与上文清单互补，不重复抠温度数字）：\n"
            "– 程序给的「这一温段平均开多足」是**路标**不是命令：人少、放假略低，活动大、人挤略高，都正常。\n"
            "– 要舒服常可先动**风速、开停、分路**，再决定要不要把温度一拉再低。\n"
            "– **天气预报**讲的是大面上的天，**本校历史画像**讲的是咱们校园过去的习惯，两边都瞄一眼，不迷信其中一个。\n"
        )
    else:
        p5 = (
            "**能动手的小习惯**（不依赖设备型号）：\n"
            "– 人体还能接受时，**设定别一味最低**，往往升一点点就能省一截，体感差别不一定大；\n"
            "– **人走、房间空**就关小或关，对电费最伤的就是「没几个人却冻一整间」；\n"
            "– 滤网、进出风**别堵、常擦**，比硬降温度更划算；\n"
            "– 分区域、分尖峰，比「全楼一个按钮」好。\n"
        )
    md = f"## 一、先说说眼下的天\n\n{p1}\n## 二、和咱们自己学校的历史对一对\n\n{p2 or '（本温段在统计里行数少，不单独和「同温段」对表，以常识节电习惯为准。）\n'}\n## 三、分情况怎么办\n\n{p3_head}{p3}\n## 四、和「天一条线往上涨」大不大？\n\n{p4 or '有数据在算，就按上面对「人多人少」和「分区域」一起看。'}\n## 五、能立刻照做的几件事\n\n{p5}\n"
    return {
        "markdown": md,
        "one_line_依据": f"本段按校园知识库+历史约 {n_rows} 条分钟与当前实况写就；数据文件 {src or 'data/Book1.xlsx'}。",
    }


def _attach_bin_ranges(bins: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    edges = [
        ("<18℃", -1e9, 18),
        ("18–22℃", 18, 22),
        ("22–26℃", 22, 26),
        ("26–30℃", 26, 30),
        ("≥30℃", 30, 1e9),
    ]
    le = {e[0]: (e[1], e[2]) for e in edges}
    out: List[Dict[str, Any]] = []
    for b in bins:
        if not isinstance(b, dict):
            continue
        lab = str(b.get("temp_bin") or "")
        if lab in le:
            x = {**b, "_range": le[lab]}
            out.append(x)
    return out or bins  # type: ignore


def generate_szu_ac_advice(weather_data: Dict[str, Any], historical_profile: Dict[str, Any]) -> Dict[str, Any]:
    cur_t = float(weather_data["temperature"])
    cur_h = float(weather_data.get("humidity", 0))
    bins = _attach_bin_ranges(list(historical_profile.get("temp_bins") or []))
    corr = float(historical_profile.get("corr_temp_ac_rate") or 0.0)
    facts = _facts_for_prompt(weather_data, historical_profile, cur_t)
    playbook = _load_playbook()

    mode = "template"
    out_md = ""
    one = ""
    data = _llm_synthesize(playbook, facts)
    if data and (data.get("markdown") or "").strip():
        out_md = (data.get("markdown") or "").strip()
        one = (data.get("one_line_依据") or "").strip()
        mode = "llm"
    if not out_md:
        t = _template_synthesize(weather_data, historical_profile, cur_t, cur_h, corr, bins, playbook)
        out_md = t.get("markdown") or ""
        one = t.get("one_line_依据") or ""
    sec = re.split(r"(?m)^##\s+", out_md)
    if len(sec) > 1:
        head = sec[0].strip() or "说明"
        advice_list = [head] + [f"## {s.strip()}" for s in sec[1:7]]
    else:
        chunks = [c.strip() for c in re.split(r"\n{2,}", out_md) if c.strip()][:8]
        advice_list = chunks if len(chunks) > 1 else [out_md or "（无正文）"]

    return {
        "park_name": "深圳大学",
        "weather": weather_data,
        "historical_profile": historical_profile,
        "advice_list": advice_list,
        "advice_markdown": out_md,
        "recommendation": one
        or (
            f"数据依据：深圳大学 Book1.xlsx 中约 {int(historical_profile.get('n_rows') or 0)} 条"
            f"历史分钟，并与当前天气对照；{historical_profile.get('source', 'data/Book1.xlsx')}。"
        ),
        "advice_mode": mode,
    }
