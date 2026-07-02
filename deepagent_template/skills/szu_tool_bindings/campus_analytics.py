"""Book1.xlsx 深度分析与图表导出工具（固定函数）。"""
from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List
import re

import matplotlib
matplotlib.use("Agg", force=True)
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import pandas as pd
import seaborn as sns

import campus_tool_impl as impl

sns.set_theme(style="whitegrid")
plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "Arial Unicode MS", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False


def _data_dir() -> Path:
    return Path(os.environ.get("BISHE2_SKILLS_DATA_DIR") or "").resolve()


def _charts_dir() -> Path:
    out = (_data_dir() / "charts").resolve()
    out.mkdir(parents=True, exist_ok=True)
    return out


def _safe_chart_filename(filename: str, default_name: str) -> str:
    raw = (filename or "").strip()
    m = re.search(r"([^\s\\/:：*?\"<>|]+?\.(?:png|jpg|jpeg|webp|svg))\b", raw, flags=re.IGNORECASE)
    if m:
        raw = m.group(1)
    if not raw:
        raw = default_name
    name = Path(raw).name
    if "." not in name:
        name = f"{name}.png"
    return name


def _filter_df(month: str = "", start_date: str = "", end_date: str = "") -> pd.DataFrame:
    df = impl._load_book1_df().copy()
    # Single-day/single-time query support: if only one side is provided, use it for both bounds.
    if start_date and not end_date:
        end_date = start_date
    if end_date and not start_date:
        start_date = end_date

    if start_date and end_date:
        st = pd.to_datetime(start_date, errors="coerce", format="mixed")
        et = pd.to_datetime(end_date, errors="coerce", format="mixed")
        if pd.isna(st) or pd.isna(et):
            raise ValueError("start_date/end_date 格式无效。")
        if len(str(start_date).strip()) <= 10:
            st = st.normalize()
        if len(str(end_date).strip()) <= 10:
            et = et.normalize() + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
        return df[(df["date"] >= st) & (df["date"] <= et)].copy()
    if month:
        agg = impl.aggregate_szu_consumption(month=month)
        st = pd.to_datetime(agg["period_start"], errors="coerce", format="mixed")
        et = pd.to_datetime(agg["period_end"], errors="coerce", format="mixed")
        return df[(df["date"] >= st) & (df["date"] <= et)].copy()
    return df


def _build_timeseries(df: pd.DataFrame, freq: str = "D") -> pd.DataFrame:
    tmp = df.copy()
    tmp["total_kwh"] = tmp[["television", "laundry", "airconditioner", "others"]].sum(axis=1)
    rs_freq = "h" if str(freq).upper() == "H" else str(freq).lower()
    grp = (
        tmp.set_index("date")[["total_kwh", "airconditioner", "temp", "ac_rate"]]
        .resample(rs_freq)
        .agg({"total_kwh": "sum", "airconditioner": "sum", "temp": "mean", "ac_rate": "mean"})
    )
    grp = grp.reset_index()
    return grp


def _choose_freq(df: pd.DataFrame, requested_freq: str) -> str:
    f = (requested_freq or "").upper()
    if f in ("H", "D", "W"):
        return f
    if df.empty:
        return "D"
    span = df["date"].max() - df["date"].min()
    hours = span.total_seconds() / 3600.0
    if hours <= 36:
        return "H"
    if hours <= 24 * 45:
        return "D"
    return "W"


def export_szu_trend_line_chart(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
    freq: str = "",
    filename: str = "",
) -> Dict[str, Any]:
    """导出总用电与空调用电趋势曲线图。"""
    df = _filter_df(month=month, start_date=start_date, end_date=end_date)
    if df.empty:
        raise ValueError("无可用数据用于绘图。")
    freq = _choose_freq(df, freq)
    grp = _build_timeseries(df, freq=freq)
    if grp.empty:
        raise ValueError("聚合后无可用数据用于绘图。")

    fig, ax = plt.subplots(figsize=(11, 4.5))
    ax.plot(grp["date"], grp["total_kwh"], label="总用电量", linewidth=2.0)
    ax.plot(grp["date"], grp["airconditioner"], label="空调用电量", linewidth=1.8)
    ax.set_title("深圳大学用电趋势曲线")
    ax.set_xlabel("时间")
    ax.set_ylabel("电量（kWh）")
    ax.legend()
    if freq == "H":
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%m-%d %H:%M"))
        ax.xaxis.set_major_locator(mdates.HourLocator(interval=2))
    elif freq == "D":
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m-%d"))
        ax.xaxis.set_major_locator(mdates.DayLocator(interval=1))
    else:
        ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m-%d"))
        ax.xaxis.set_major_locator(mdates.WeekdayLocator(interval=1))
    fig.autofmt_xdate()

    name = _safe_chart_filename(filename, f"szu_trend_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
    out_path = (_charts_dir() / Path(name).name).resolve()
    fig.tight_layout()
    fig.savefig(out_path, dpi=180)
    plt.close(fig)
    return {
        "ok": True,
        "path": str(out_path),
        "n_points": int(len(grp)),
        "freq": freq,
        "period_start": str(df["date"].min()),
        "period_end": str(df["date"].max()),
    }


def export_szu_breakdown_bar_chart(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
    filename: str = "",
) -> Dict[str, Any]:
    """导出电视/洗衣机/空调/其他分项柱状图。"""
    df = _filter_df(month=month, start_date=start_date, end_date=end_date)
    if df.empty:
        raise ValueError("无可用数据用于绘图。")

    sums = {
        "电视": float(df["television"].sum()),
        "洗衣机": float(df["laundry"].sum()),
        "空调": float(df["airconditioner"].sum()),
        "其他": float(df["others"].sum()),
    }

    fig, ax = plt.subplots(figsize=(8, 4.5))
    ax.bar(list(sums.keys()), list(sums.values()), color=["#5B8FF9", "#61DDAA", "#F6BD16", "#7262FD"])
    ax.set_title("用电分项柱状图")
    ax.set_ylabel("电量（kWh）")
    for i, (_, v) in enumerate(sums.items()):
        ax.text(i, v, f"{v:.0f}", ha="center", va="bottom", fontsize=9)

    name = _safe_chart_filename(filename, f"szu_breakdown_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
    out_path = (_charts_dir() / Path(name).name).resolve()
    fig.tight_layout()
    fig.savefig(out_path, dpi=180)
    plt.close(fig)
    return {
        "ok": True,
        "path": str(out_path),
        "breakdown": sums,
        "period_start": str(df["date"].min()),
        "period_end": str(df["date"].max()),
        "n_rows": int(len(df)),
    }


def export_szu_temp_ac_scatter_chart(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
    filename: str = "",
) -> Dict[str, Any]:
    """导出气温-空调负荷散点图与拟合线。"""
    df = _filter_df(month=month, start_date=start_date, end_date=end_date)
    if df.empty:
        raise ValueError("无可用数据用于绘图。")
    corr = float(df["temp"].corr(df["ac_rate"])) if len(df) > 2 else 0.0

    fig, ax = plt.subplots(figsize=(8, 4.5))
    sns.regplot(data=df, x="temp", y="ac_rate", scatter_kws={"s": 10, "alpha": 0.35}, line_kws={"color": "red"}, ax=ax)
    ax.set_title(f"气温与空调负荷关系（相关系数 {corr:.3f}）")
    ax.set_xlabel("气温（℃）")
    ax.set_ylabel("空调负荷比（ac rate）")

    name = _safe_chart_filename(filename, f"szu_temp_ac_{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
    out_path = (_charts_dir() / Path(name).name).resolve()
    fig.tight_layout()
    fig.savefig(out_path, dpi=180)
    plt.close(fig)
    return {
        "ok": True,
        "path": str(out_path),
        "corr_temp_ac_rate": round(corr, 4),
        "period_start": str(df["date"].min()),
        "period_end": str(df["date"].max()),
        "n_rows": int(len(df)),
    }


def analyze_szu_energy_patterns(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
) -> Dict[str, Any]:
    """输出更细粒度统计与可执行建议。"""
    df = _filter_df(month=month, start_date=start_date, end_date=end_date)
    if df.empty:
        raise ValueError("无可用数据用于分析。")

    df = df.copy()
    df["total_kwh"] = df[["television", "laundry", "airconditioner", "others"]].sum(axis=1)
    df["hour"] = df["date"].dt.hour

    hourly = df.groupby("hour", as_index=False).agg(total_kwh=("total_kwh", "mean"), ac_kwh=("airconditioner", "mean"), temp=("temp", "mean"))
    peak_hour_row = hourly.sort_values("total_kwh", ascending=False).iloc[0]
    low_hour_row = hourly.sort_values("total_kwh", ascending=True).iloc[0]
    ac_share = float(df["airconditioner"].sum() / df["total_kwh"].sum()) if float(df["total_kwh"].sum()) > 0 else 0.0
    corr = float(df["temp"].corr(df["ac_rate"])) if len(df) > 2 else 0.0

    suggestions: List[str] = []
    suggestions.append(f"重点关注 {int(peak_hour_row['hour'])}:00 时段，该时段平均总用电最高。")
    if ac_share > 0.45:
        suggestions.append("空调用电占比较高，建议优先执行分区控制与设定温度优化。")
    else:
        suggestions.append("空调用电占比中等，可同步优化洗衣机等可转移负荷时段。")
    if corr > 0.3:
        suggestions.append("气温与空调负荷相关性较高，建议建立“温度触发”策略动态调节空调。")
    elif corr < 0.1:
        suggestions.append("气温与空调负荷相关性弱，建议排查课表/占用率等非气象因素。")
    suggestions.append(f"低谷时段约为 {int(low_hour_row['hour'])}:00，可考虑把可移峰任务转移到低谷。")

    return {
        "site": "深圳大学",
        "n_rows": int(len(df)),
        "ac_share_total": round(ac_share, 4),
        "corr_temp_ac_rate": round(corr, 4),
        "peak_hour": int(peak_hour_row["hour"]),
        "valley_hour": int(low_hour_row["hour"]),
        "hourly_profile": hourly.to_dict(orient="records"),
        "suggestions": suggestions,
    }


def export_szu_analysis_chart_bundle(
    month: str = "",
    start_date: str = "",
    end_date: str = "",
) -> Dict[str, Any]:
    """一键导出三类图并返回路径集合。"""
    line = export_szu_trend_line_chart(month=month, start_date=start_date, end_date=end_date)
    bar = export_szu_breakdown_bar_chart(month=month, start_date=start_date, end_date=end_date)
    scatter = export_szu_temp_ac_scatter_chart(month=month, start_date=start_date, end_date=end_date)
    pattern = analyze_szu_energy_patterns(month=month, start_date=start_date, end_date=end_date)
    insights = [
        f"峰时约为 {pattern['peak_hour']}:00，谷时约为 {pattern['valley_hour']}:00。",
        f"空调用电占总用电比例约 {pattern['ac_share_total'] * 100:.2f}%。",
        f"气温与空调负荷相关系数约 {pattern['corr_temp_ac_rate']:.4f}。",
        *pattern.get("suggestions", [])[:3],
    ]
    return {
        "ok": True,
        "chart_paths": [line["path"], bar["path"], scatter["path"]],
        "line": line,
        "bar": bar,
        "scatter": scatter,
        "pattern": pattern,
        "insights": insights,
    }


def query_szu_ac_data(
    query_date: str = "",
    start_date: str = "",
    end_date: str = "",
    group_by: str = "raw",
) -> Dict[str, Any]:
    """
    查询空调数据。支持：
    - query_date=YYYY-MM-DD（单日）
    - start_date/end_date（区间）
    group_by: raw/hour/day
    """
    if query_date and not start_date and not end_date:
        start_date = query_date
        end_date = query_date
    df = _filter_df(start_date=start_date, end_date=end_date)
    if df.empty:
        return {"ok": False, "message": "该时段无数据", "rows": []}

    g = (group_by or "raw").lower()
    if g == "hour":
        out = (
            df.assign(hour=df["date"].dt.strftime("%Y-%m-%d %H:00:00"))
            .groupby("hour", as_index=False)
            .agg(
                airconditioner_kwh=("airconditioner", "sum"),
                ac_rate_mean=("ac_rate", "mean"),
                temp_mean=("temp", "mean"),
                n_rows=("date", "count"),
            )
        )
        rows = out.to_dict(orient="records")
    elif g == "day":
        out = (
            df.assign(day=df["date"].dt.strftime("%Y-%m-%d"))
            .groupby("day", as_index=False)
            .agg(
                airconditioner_kwh=("airconditioner", "sum"),
                ac_rate_mean=("ac_rate", "mean"),
                temp_mean=("temp", "mean"),
                n_rows=("date", "count"),
            )
        )
        rows = out.to_dict(orient="records")
    else:
        cols = ["date", "airconditioner", "ac_rate", "temp", "television", "laundry", "others"]
        rows = df.loc[:, cols].to_dict(orient="records")

    total_ac = float(df["airconditioner"].sum())
    mean_ac_rate = float(df["ac_rate"].mean())
    mean_temp = float(df["temp"].mean())
    return {
        "ok": True,
        "period_start": str(df["date"].min()),
        "period_end": str(df["date"].max()),
        "n_rows": int(len(df)),
        "airconditioner_kwh_total": round(total_ac, 4),
        "ac_rate_mean": round(mean_ac_rate, 6),
        "temp_mean": round(mean_temp, 4),
        "group_by": g,
        "rows": rows,
    }

