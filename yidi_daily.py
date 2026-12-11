# -*- coding: utf-8 -*-
"""异地箱码每日分析脚本。"""

import argparse
import datetime
import os
import re

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ==================== 配色 ====================
NAVY = "1F3864"
BLUE = "2E5496"
GREY = "F2F2F2"
RED = "C00000"
ORANGE = "ED7D31"
GREEN = "548235"

PALETTE = [
    "2E5496",
    "ED7D31",
    "548235",
    "C00000",
    "7030A0",
    "1FBD81",
    "0090C9",
    "F79009",
    "9E480E",
    "264478",
    "636363",
    "997300",
    "43682B",
    "BF9000",
    "255E91",
    "843C0C",
]

# 红灯(P0)阈值 —— 首页「昨日简报」只列命中项
RATE_THRESHOLD = 10.0
MIN_YIDI_BOX = 5
SURGE_PCT_VS_YDAY = 15.0
SURGE_PCT_VS_7D = 20.0
SURGE_ABS_BOX = 20
RATE_SURGE_PT = 2.0
TREND_DAYS = 30
BRIEFING_REGION_LIMIT = 5


def fill(color):
    return PatternFill("solid", fgColor=color)


def normalize_date(value):
    """统一为 YYYY-MM-DD。斜杠日期按日/月/年（如 31/8/2026）。"""
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    text = str(value).strip()
    if not text or text.lower() == "nan":
        return None

    iso_match = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})$", text)
    if iso_match:
        year, month, day = map(int, iso_match.groups())
        try:
            return datetime.date(year, month, day).isoformat()
        except ValueError:
            return None

    slash_match = re.match(r"^(\d{1,2})/(\d{1,2})/(\d{4})$", text)
    if slash_match:
        day, month, year = map(int, slash_match.groups())
        try:
            return datetime.date(year, month, day).isoformat()
        except ValueError:
            return None

    parsed = pd.to_datetime(text, errors="coerce")
    if pd.isna(parsed):
        return None
    return parsed.strftime("%Y-%m-%d")


def normalize_history_frame(history):
    if history is None or history.empty:
        return pd.DataFrame()
    frame = history.copy()
    frame["日期"] = frame["日期"].map(normalize_date)
    frame = frame.dropna(subset=["日期"])
    frame = frame.drop_duplicates(subset=["日期"], keep="last")
    frame = frame.sort_values("日期").reset_index(drop=True)
    if "异地箱码" in frame.columns:
        frame["异地箱码_环比"] = frame["异地箱码"].diff()
    if "异地率%" in frame.columns:
        frame["异地率%_环比"] = frame["异地率%"].diff().round(2)
    return frame


def build_compare_context(history, date_str):
    """相对昨天、近7日均值的整体对比（不含当天）。"""
    empty = {
        "yesterday": None,
        "mean7": None,
        "vs_yesterday": None,
        "vs_mean7": None,
    }
    if history is None or history.empty:
        return empty

    frame = normalize_history_frame(history)
    prior = frame[frame["日期"] < date_str]
    if prior.empty:
        return empty

    yesterday_row = prior.iloc[-1]
    window = prior.tail(7)
    mean7 = {
        "总箱码": round(float(window["总箱码"].mean()), 1),
        "异地箱码": round(float(window["异地箱码"].mean()), 1),
        "异地率%": round(float(window["异地率%"].mean()), 2),
        "跨大区箱码": round(float(window["跨大区箱码"].mean()), 1),
        "新出现异地": round(float(window["新出现异地"].mean()), 1),
        "天数": int(len(window)),
    }
    yesterday = {
        "日期": str(yesterday_row["日期"]),
        "总箱码": int(yesterday_row["总箱码"]),
        "异地箱码": int(yesterday_row["异地箱码"]),
        "异地率%": float(yesterday_row["异地率%"]),
        "跨大区箱码": int(yesterday_row["跨大区箱码"]),
        "新出现异地": int(yesterday_row["新出现异地"]),
    }

    today_row = frame[frame["日期"] == date_str]
    if today_row.empty:
        return {
            "yesterday": yesterday,
            "mean7": mean7,
            "vs_yesterday": None,
            "vs_mean7": None,
        }

    today = today_row.iloc[-1]

    def delta(today_val, base_val):
        if base_val is None or pd.isna(base_val):
            return None
        base = float(base_val)
        cur = float(today_val)
        abs_diff = round(cur - base, 2)
        pct = round(100.0 * (cur - base) / base, 1) if base else None
        return {"abs": abs_diff, "pct": pct}

    vs_yesterday = {
        "总箱码": delta(today["总箱码"], yesterday["总箱码"]),
        "异地箱码": delta(today["异地箱码"], yesterday["异地箱码"]),
        "异地率%": delta(today["异地率%"], yesterday["异地率%"]),
        "跨大区箱码": delta(today["跨大区箱码"], yesterday["跨大区箱码"]),
        "新出现异地": delta(today["新出现异地"], yesterday["新出现异地"]),
    }
    vs_mean7 = {
        "总箱码": delta(today["总箱码"], mean7["总箱码"]),
        "异地箱码": delta(today["异地箱码"], mean7["异地箱码"]),
        "异地率%": delta(today["异地率%"], mean7["异地率%"]),
        "跨大区箱码": delta(today["跨大区箱码"], mean7["跨大区箱码"]),
        "新出现异地": delta(today["新出现异地"], mean7["新出现异地"]),
    }
    return {
        "yesterday": yesterday,
        "mean7": mean7,
        "vs_yesterday": vs_yesterday,
        "vs_mean7": vs_mean7,
    }


def build_p0_alerts(summary):
    """仅红灯：整体突增 + SCP地区异地率超阈。"""
    alerts = []
    overview = summary["overview"]
    compare = summary.get("compare") or {}
    vs_yday = compare.get("vs_yesterday") or {}
    vs_mean7 = compare.get("vs_mean7") or {}

    def surge_hit(delta_info, pct_threshold):
        if not delta_info:
            return False
        abs_diff = delta_info.get("abs")
        pct = delta_info.get("pct")
        if abs_diff is None or abs_diff < SURGE_ABS_BOX:
            return False
        return pct is not None and pct >= pct_threshold

    yday_box = vs_yday.get("异地箱码")
    mean_box = vs_mean7.get("异地箱码")
    if surge_hit(yday_box, SURGE_PCT_VS_YDAY):
        alerts.append(
            {
                "level": "P0",
                "type": "整体异地箱码突增(较昨日)",
                "where": "全国合计",
                "metric": (
                    f"异地箱码 {overview['yidi_unique_box']}，"
                    f"较昨日 {yday_box['abs']:+.0f}（{yday_box['pct']:+.1f}%）"
                ),
                "action": "核对各大区增量来源，优先看东/中/南区异地清单",
                "sort_key": (0, -(yday_box["pct"] or 0), -overview["yidi_unique_box"]),
            }
        )
    if surge_hit(mean_box, SURGE_PCT_VS_7D):
        alerts.append(
            {
                "level": "P0",
                "type": "整体异地箱码突增(较7日均值)",
                "where": "全国合计",
                "metric": (
                    f"异地箱码 {overview['yidi_unique_box']}，"
                    f"较7日均值 {mean_box['abs']:+.0f}（{mean_box['pct']:+.1f}%）"
                ),
                "action": "对照近一周趋势，排查是否单日集中扫码或跨区异常",
                "sort_key": (0, -(mean_box["pct"] or 0), -overview["yidi_unique_box"]),
            }
        )

    yday_rate = vs_yday.get("异地率%")
    mean_rate = vs_mean7.get("异地率%")
    if yday_rate and yday_rate.get("abs") is not None and yday_rate["abs"] >= RATE_SURGE_PT:
        alerts.append(
            {
                "level": "P0",
                "type": "整体异地率抬升(较昨日)",
                "where": "全国合计",
                "metric": (
                    f"异地率 {overview['yidi_rate_pct']}% ，"
                    f"较昨日 {yday_rate['abs']:+.2f}pt"
                ),
                "action": "打开异地提醒，按地区异地率排序核查",
                "sort_key": (1, -yday_rate["abs"], -overview["yidi_rate_pct"]),
            }
        )
    if mean_rate and mean_rate.get("abs") is not None and mean_rate["abs"] >= RATE_SURGE_PT:
        alerts.append(
            {
                "level": "P0",
                "type": "整体异地率抬升(较7日均值)",
                "where": "全国合计",
                "metric": (
                    f"异地率 {overview['yidi_rate_pct']}% ，"
                    f"较7日均值 {mean_rate['abs']:+.2f}pt"
                ),
                "action": "对照7日均值判断是否持续走高，而非单日波动",
                "sort_key": (1, -mean_rate["abs"], -overview["yidi_rate_pct"]),
            }
        )

    for region in summary.get("region_drilldown") or []:
        if region["rate_pct"] > RATE_THRESHOLD and region["yidi"] >= MIN_YIDI_BOX:
            alerts.append(
                {
                    "level": "P0",
                    "type": "地区异地率超阈",
                    "where": f"{region['daqu']} · {region['region']}",
                    "metric": (
                        f"异地 {region['yidi']}/{region['total']}，"
                        f"异地率 {region['rate_pct']}% "
                        f"（阈>{RATE_THRESHOLD}% 且≥{MIN_YIDI_BOX}箱）"
                    ),
                    "action": (
                        f"下钻该地区产品/规格；未报备 {region['norep']} 箱需优先核实"
                        if region.get("norep")
                        else "下钻该地区产品/规格与 SCP 明细"
                    ),
                    "sort_key": (2, -region["rate_pct"], -region["yidi"]),
                }
            )

    alerts.sort(key=lambda item: item["sort_key"])
    for item in alerts:
        item.pop("sort_key", None)
    return alerts


def fmt_delta_box(info):
    if not info or info.get("abs") is None:
        return "—"
    pct = info.get("pct")
    if pct is None:
        return f"{info['abs']:+.0f}"
    return f"{info['abs']:+.0f}（{pct:+.1f}%）"


def fmt_delta_rate(info):
    if not info or info.get("abs") is None:
        return "—"
    return f"{info['abs']:+.2f}pt"


def fmt_kpi_sub(yday_info, mean_info, is_rate=False):
    left = fmt_delta_rate(yday_info) if is_rate else fmt_delta_box(yday_info)
    right = fmt_delta_rate(mean_info) if is_rate else fmt_delta_box(mean_info)
    return f"较前日 {left}  |  较7日均 {right}"


def top_daqu_sentence(summary):
    mapping = summary.get("yidi_by_daqu") or {}
    ranked = sorted(mapping.items(), key=lambda item: -int(item[1]))
    if not ranked:
        return "各大区暂无异地箱码。"
    total = sum(int(value) for _, value in ranked) or 1
    top = ranked[:2]
    share = 100.0 * sum(int(value) for _, value in top) / total
    detail = "、".join(f"{name} {value}" for name, value in top)
    return f"量主要在{detail}，合计约占异地箱码 {share:.0f}%。"


def split_p0_alerts(alerts):
    national = [item for item in alerts if item.get("where") == "全国合计"]
    regions = [item for item in alerts if item.get("where") != "全国合计"]
    shown = national + regions[:BRIEFING_REGION_LIMIT]
    hidden = max(0, len(regions) - BRIEFING_REGION_LIMIT)
    return shown, hidden


def build_headline(summary, date_str):
    overview = summary["overview"]
    compare = summary.get("compare") or {}
    p0 = summary.get("p0_alerts") or []
    parts = [
        f"{date_str}（昨日数据）异地箱码 {overview['yidi_unique_box']}",
        f"异地率 {overview['yidi_rate_pct']}%",
    ]
    vs_yday = (compare.get("vs_yesterday") or {}).get("异地箱码")
    if vs_yday and vs_yday.get("abs") is not None:
        parts.append(f"较前日 {vs_yday['abs']:+.0f}")
    vs_mean = (compare.get("vs_mean7") or {}).get("异地箱码")
    if vs_mean and vs_mean.get("abs") is not None:
        parts.append(f"较7日均值 {vs_mean['abs']:+.0f}")
    if p0:
        top = p0[0]
        parts.append(f"红灯 {len(p0)} 条，首要：{top['where']}（{top['type']}）")
    else:
        parts.append("昨日无整体突击红灯，维持常规巡检即可")
    return "；".join(parts) + "。"


def build_judgment_paragraph(summary, date_str):
    overview = summary["overview"]
    compare = summary.get("compare") or {}
    vs_yday = compare.get("vs_yesterday") or {}
    vs_mean7 = compare.get("vs_mean7") or {}
    p0 = summary.get("p0_alerts") or []
    shown, hidden = split_p0_alerts(p0)

    box_yday = vs_yday.get("异地箱码") or {}
    box_mean = vs_mean7.get("异地箱码") or {}
    rate_yday = vs_yday.get("异地率%") or {}
    box_abs = box_yday.get("abs")
    if box_abs is None:
        volume = "较前日暂无可比历史"
    elif abs(box_abs) < 5:
        volume = "较前日基本持平"
    elif box_abs > 0:
        volume = f"较前日增加 {box_abs:.0f} 箱"
    else:
        volume = f"较前日减少 {abs(box_abs):.0f} 箱"

    mean_abs = box_mean.get("abs")
    if mean_abs is None:
        mean_text = "近7日均值暂缺"
    elif mean_abs < 0:
        mean_text = f"低于近7日均值约 {abs(mean_abs):.0f} 箱"
    elif mean_abs > 0:
        mean_text = f"高于近7日均值约 {mean_abs:.0f} 箱"
    else:
        mean_text = "与近7日均值相当"

    rate_abs = rate_yday.get("abs")
    if rate_abs is None:
        rate_text = "异地率暂无可比"
    elif rate_abs >= RATE_SURGE_PT:
        rate_text = f"异地率 {overview['yidi_rate_pct']}%，较前日 {rate_abs:+.2f}pt，升幅需关注"
    elif rate_abs <= -RATE_SURGE_PT:
        rate_text = f"异地率 {overview['yidi_rate_pct']}%，较前日 {rate_abs:+.2f}pt"
    else:
        rate_text = f"异地率 {overview['yidi_rate_pct']}%，较前日 {rate_abs:+.2f}pt，属小幅波动"

    structure = top_daqu_sentence(summary)
    if shown:
        first = shown[0]
        extra = f"；另有 {hidden} 个超阈地区见异地提醒" if hidden else ""
        action = f"红灯首要看 {first['where']}（{first['type']}）{extra}。"
    else:
        action = "昨日无红灯，建议按东/中区做常规巡检即可。"

    return (
        f"{date_str} 为昨日清洗数据。异地箱码 {overview['yidi_unique_box']}，"
        f"{volume}，{mean_text}。{rate_text}。{structure}{action}"
    )


# ==================== 1. 数据分析 ====================
def analyze(df):
    def unique_box_count(frame):
        return frame["箱码"].nunique()

    total = unique_box_count(df)
    yidi = df[df["本地or异地"] == "异地"].copy()
    yidi_box = unique_box_count(yidi)
    bendi_box = unique_box_count(df[df["本地or异地"] == "本地"])

    result = {
        "overview": {
            "total_rows": int(len(df)),
            "total_unique_box": int(total),
            "yidi_unique_box": int(yidi_box),
            "bendi_unique_box": int(bendi_box),
            "yidi_rate_pct": round(100 * yidi_box / total, 2) if total else 0,
        }
    }

    def group_unique_boxes(frame, dimension):
        grouped = (
            frame.groupby(dimension)["箱码"]
            .nunique()
            .sort_values(ascending=False)
        )
        return {str(key): int(value) for key, value in grouped.items()}

    result["yidi_by_daqu"] = group_unique_boxes(yidi, "SCP大区")
    result["yidi_by_sheng"] = group_unique_boxes(yidi, "SCP省")
    result["yidi_by_product"] = group_unique_boxes(yidi, "产品名")

    def calculate_rate(dimension):
        total_grouped = df.groupby(dimension)["箱码"].nunique()
        yidi_grouped = yidi.groupby(dimension)["箱码"].nunique()
        values = {}

        for key in total_grouped.index:
            total_count = int(total_grouped[key])
            yidi_count = int(yidi_grouped.get(key, 0))
            values[str(key)] = {
                "total": total_count,
                "yidi": yidi_count,
                "rate_pct": (
                    round(100 * yidi_count / total_count, 2)
                    if total_count
                    else 0
                ),
            }

        return dict(
            sorted(values.items(), key=lambda item: -item[1]["yidi"])
        )

    result["rate_by_sheng"] = calculate_rate("SCP省")

    spec_total = df.groupby("产品规格")["箱码"].nunique()
    spec_yidi = yidi.groupby("产品规格")["箱码"].nunique()
    spec_rate = {}

    for spec in spec_total.index:
        total_count = int(spec_total[spec])
        yidi_count = int(spec_yidi.get(spec, 0))
        spec_rate[str(spec)] = {
            "total": total_count,
            "yidi": yidi_count,
            "rate_pct": (
                round(100 * yidi_count / total_count, 2)
                if total_count
                else 0
            ),
        }

    result["spec_rate"] = dict(
        sorted(spec_rate.items(), key=lambda item: -item[1]["rate_pct"])
    )

    # 提醒汇总
    alerts = {}
    product_province_total = df.groupby(["产品名", "SCP省"])["箱码"].nunique()
    product_province_yidi = yidi.groupby(["产品名", "SCP省"])["箱码"].nunique()

    alert_count = 0
    for key in product_province_yidi.index:
        yidi_count = int(product_province_yidi[key])
        total_count = int(product_province_total.get(key, yidi_count))
        rate = 100 * yidi_count / total_count if total_count else 0
        if rate > 10 and yidi_count >= 5:
            alert_count += 1

    alerts["异地率超阈值(>10%)"] = alert_count
    alerts["异地未报备"] = int(
        yidi[yidi["报备情况"].isna()]
        .groupby(["产品名", "SCP省"])["箱码"]
        .nunique()
        .shape[0]
    )

    cross_region = yidi[yidi["大区判断"] == "其他大区"]
    result["cross_region_box"] = int(cross_region["箱码"].nunique())
    alerts["跨大区流动"] = int(
        cross_region.groupby(["SCP大区", "扫码大区"])["箱码"]
        .nunique()
        .shape[0]
    )

    new_yidi = yidi[yidi["是否上一年已出现"] == "否"]
    result["new_yidi_box"] = int(new_yidi["箱码"].nunique())
    alerts["新出现异地(上一年未现)"] = int(
        min(
            15,
            new_yidi.groupby(["产品名", "SCP省"])["箱码"]
            .nunique()
            .shape[0],
        )
    )

    result["alert_summary"] = alerts
    result["alert_total"] = sum(alerts.values())

    # 四级钻取：SCP地区 -> 产品名 -> 产品规格 -> SCP
    def total_by(dimensions):
        return df.groupby(dimensions)["箱码"].nunique()

    def yidi_by(dimensions):
        return yidi.groupby(dimensions)["箱码"].nunique()

    daqu_total = total_by("SCP大区")
    daqu_yidi = yidi_by("SCP大区")
    daqu_rate = {}

    for key in daqu_total.index:
        total_count = int(daqu_total[key])
        yidi_count = int(daqu_yidi.get(key, 0))
        daqu_rate[str(key)] = {
            "total": total_count,
            "yidi": yidi_count,
            "rate_pct": (
                round(100 * yidi_count / total_count, 2)
                if total_count
                else 0
            ),
        }

    result["daqu_rate"] = dict(
        sorted(daqu_rate.items(), key=lambda item: -item[1]["yidi"])
    )

    region_no_report = (
        yidi[yidi["报备情况"].isna()]
        .groupby("SCP地区")["箱码"]
        .nunique()
    )
    region_total = total_by("SCP地区")
    region_yidi = yidi_by("SCP地区")
    region_product_total = total_by(["SCP地区", "产品名"])
    region_product_yidi = yidi_by(["SCP地区", "产品名"])

    if "SCP" not in df.columns:
        raise ValueError("源数据缺少必需列『SCP』")

    df["_SCP展示"] = (
        df["SCP"]
        .fillna("")
        .astype(str)
        .str.strip()
        .replace("", "未识别SCP")
    )
    yidi["_SCP展示"] = (
        yidi["SCP"]
        .fillna("")
        .astype(str)
        .str.strip()
        .replace("", "未识别SCP")
    )

    region_spec_total = total_by(["SCP地区", "产品名", "产品规格"])
    region_spec_yidi = yidi_by(["SCP地区", "产品名", "产品规格"])
    region_scp_total = total_by(
        ["SCP地区", "产品名", "产品规格", "_SCP展示"]
    )
    region_scp_yidi = yidi_by(
        ["SCP地区", "产品名", "产品规格", "_SCP展示"]
    )

    regions = []

    for region in region_total.index:
        total_count = int(region_total[region])
        yidi_count = int(region_yidi.get(region, 0))
        if yidi_count <= 0:
            continue

        region_rows = df[df["SCP地区"] == region]
        daqu = str(region_rows["SCP大区"].iloc[0]) if not region_rows.empty else ""

        region_node = {
            "region": str(region),
            "daqu": daqu,
            "total": total_count,
            "yidi": yidi_count,
            "rate_pct": (
                round(100 * yidi_count / total_count, 2)
                if total_count
                else 0
            ),
            "norep": int(region_no_report.get(region, 0)),
            "products": [],
        }

        product_keys = sorted(
            [
                key
                for key in region_product_yidi.index
                if key[0] == region and int(region_product_yidi[key]) > 0
            ],
            key=lambda key: -int(region_product_yidi[key]),
        )

        for product_key in product_keys:
            product_total = int(region_product_total.get(product_key, 0))
            product_yidi = int(region_product_yidi[product_key])
            product_node = {
                "product": str(product_key[1]),
                "total": product_total,
                "yidi": product_yidi,
                "rate_pct": (
                    round(100 * product_yidi / product_total, 2)
                    if product_total
                    else 0
                ),
                "specs": [],
            }

            spec_keys = sorted(
                [
                    key
                    for key in region_spec_yidi.index
                    if key[0] == region
                    and key[1] == product_key[1]
                    and int(region_spec_yidi[key]) > 0
                ],
                key=lambda key: -int(region_spec_yidi[key]),
            )

            for spec_key in spec_keys:
                spec_total = int(region_spec_total.get(spec_key, 0))
                spec_yidi = int(region_spec_yidi[spec_key])
                spec_node = {
                    "spec": str(spec_key[2]),
                    "total": spec_total,
                    "yidi": spec_yidi,
                    "rate_pct": (
                        round(100 * spec_yidi / spec_total, 2)
                        if spec_total
                        else 0
                    ),
                    "scps": [],
                }

                scp_keys = sorted(
                    [
                        key
                        for key in region_scp_yidi.index
                        if key[0] == region
                        and key[1] == product_key[1]
                        and key[2] == spec_key[2]
                        and int(region_scp_yidi[key]) > 0
                    ],
                    key=lambda key: (-int(region_scp_yidi[key]), str(key[3])),
                )

                for scp_key in scp_keys:
                    scp_total = int(region_scp_total.get(scp_key, 0))
                    scp_yidi = int(region_scp_yidi[scp_key])
                    spec_node["scps"].append(
                        {
                            "scp": str(scp_key[3]),
                            "total": scp_total,
                            "yidi": scp_yidi,
                            "rate_pct": (
                                round(100 * scp_yidi / scp_total, 2)
                                if scp_total
                                else 0
                            ),
                        }
                    )

                product_node["specs"].append(spec_node)

            region_node["products"].append(product_node)

        regions.append(region_node)

    regions.sort(key=lambda item: -item["yidi"])
    result["region_drilldown"] = regions
    return result, yidi


# ==================== 2. 历史汇总 ====================
def append_history(outdir, date_str, summary):
    path = os.path.join(outdir, "历史汇总.csv")
    overview = summary["overview"]
    row = {
        "日期": date_str,
        "总箱码": overview["total_unique_box"],
        "异地箱码": overview["yidi_unique_box"],
        "异地率%": overview["yidi_rate_pct"],
        "跨大区箱码": summary["cross_region_box"],
        "新出现异地": summary["new_yidi_box"],
        "提醒总数": summary["alert_total"],
    }

    for daqu in ["东区", "中区", "南区", "西区", "北区", "西北区"]:
        row["大区_" + daqu] = summary["yidi_by_daqu"].get(daqu, 0)

    if os.path.exists(path):
        history = pd.read_csv(path)
        history = normalize_history_frame(history)
        history = history[history["日期"] != date_str]
        history = pd.concat(
            [history, pd.DataFrame([row])],
            ignore_index=True,
        )
    else:
        history = pd.DataFrame([row])

    history = normalize_history_frame(history)
    history.to_csv(path, index=False, encoding="utf-8-sig")
    return history, path


# ==================== 3. Excel 生成 ====================
def _no_line_props():
    props = GraphicalProperties()
    props.ln = LineProperties(noFill=True)
    return props


def style_chart_chrome(chart, hide_cat_labels=False, horizontal_bar=False):
    """去掉网格和黑色轴线，避免和柱上标签抢位置。"""
    chart.x_axis.majorGridlines = None
    chart.y_axis.majorGridlines = None
    chart.x_axis.spPr = _no_line_props()
    chart.y_axis.spPr = _no_line_props()
    cat_axis = chart.y_axis if horizontal_bar else chart.x_axis
    if hide_cat_labels:
        cat_axis.tickLblPos = "none"
    cat_axis.majorTickMark = "none"
    cat_axis.minorTickMark = "none"


def add_line_chart(sheet, data_sheet, title, anchor, start_row, end_row, max_col=3):
    if end_row < start_row:
        return None
    chart = LineChart()
    chart.title = title
    chart.height = 7.4
    chart.width = 10.4
    chart.legend.position = "b"
    chart.add_data(
        Reference(
            data_sheet,
            min_col=2,
            min_row=start_row - 1,
            max_col=max_col,
            max_row=end_row,
        ),
        titles_from_data=True,
    )
    chart.set_categories(
        Reference(data_sheet, min_col=1, min_row=start_row, max_row=end_row)
    )
    chart.dataLabels = None
    style_chart_chrome(chart)
    line_colors = [BLUE, "A6A6A6"]
    for index, series in enumerate(chart.series):
        series.graphicalProperties.line.solidFill = line_colors[index % len(line_colors)]
        series.graphicalProperties.line.width = 18000
        series.marker.symbol = "none"
    sheet.add_chart(chart, anchor)
    return chart


def add_bar_chart(sheet, data_sheet, title, anchor, start_row, end_row, chart_type="col"):
    if end_row < start_row:
        return None
    chart = BarChart()
    chart.title = title
    chart.type = chart_type
    chart.height = 8.6 if chart_type == "bar" else 7.4
    chart.width = 10.4
    chart.gapWidth = 90
    chart.add_data(
        Reference(
            data_sheet,
            min_col=2,
            min_row=start_row - 1,
            max_row=end_row,
        ),
        titles_from_data=True,
    )
    chart.set_categories(
        Reference(data_sheet, min_col=1, min_row=start_row, max_row=end_row)
    )
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.showCatName = True
    chart.dataLabels.showSerName = False
    chart.dataLabels.dLblPos = "outEnd"
    chart.series[0].graphicalProperties.line.noFill = True
    chart.series[0].dPt = []
    count = end_row - start_row + 1
    for index in range(count):
        data_point = DataPoint(idx=index)
        data_point.graphicalProperties.solidFill = PALETTE[index % len(PALETTE)]
        data_point.graphicalProperties.line.noFill = True
        chart.series[0].dPt.append(data_point)
    chart.varyColors = True
    chart.legend = None
    style_chart_chrome(chart, hide_cat_labels=True, horizontal_bar=(chart_type == "bar"))
    sheet.add_chart(chart, anchor)
    return chart


def write_briefing_sheet(workbook, summary, date_str, data_sheet, chart_refs):
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    overview = summary["overview"]
    compare = summary.get("compare") or {}
    p0_alerts = summary.get("p0_alerts") or []
    shown_alerts, hidden_regions = split_p0_alerts(p0_alerts)
    yesterday = compare.get("yesterday")
    mean7 = compare.get("mean7")
    vs_yday = compare.get("vs_yesterday") or {}
    vs_mean7 = compare.get("vs_mean7") or {}

    sheet = workbook.create_sheet("昨日简报", 0)
    sheet.sheet_view.showGridLines = False
    sheet.merge_cells("A1:L1")
    sheet["A1"] = f"异地箱码 · 昨日简报 · {date_str}"
    sheet["A1"].font = Font(bold=True, color="FFFFFF", size=16)
    sheet["A1"].fill = fill(NAVY)
    sheet["A1"].alignment = Alignment(horizontal="center", vertical="center")
    sheet.row_dimensions[1].height = 32

    sheet.merge_cells("A2:L2")
    sheet["A2"] = (
        "数据为次日清洗的昨日结果 | 对比：前日 + 近7日均值 | "
        "本页给领导一分钟阅读，图表全集在 Dashboard，地区明细在异地提醒"
    )
    sheet["A2"].font = Font(size=9, color="666666", italic=True)
    sheet["A2"].alignment = Alignment(horizontal="center")

    sheet.merge_cells("A4:L4")
    sheet["A4"] = "一、昨日判断"
    sheet["A4"].font = Font(bold=True, size=13, color=NAVY)

    sheet.merge_cells("A5:L7")
    sheet["A5"] = build_judgment_paragraph(summary, date_str)
    sheet["A5"].font = Font(size=12, color="333333")
    sheet["A5"].alignment = Alignment(wrap_text=True, vertical="top")
    sheet.row_dimensions[5].height = 22
    sheet.row_dimensions[6].height = 22
    sheet.row_dimensions[7].height = 22

    sheet["A9"] = "二、数字对照（昨日 vs 前日 vs 近7日均值）"
    sheet["A9"].font = Font(bold=True, size=13, color=NAVY)

    headers = ["指标", "昨日", "前日", "近7日均值", "较前日", "较7日均值"]
    for col, header in enumerate(headers, start=1):
        cell = sheet.cell(10, col, header)
        cell.font = header_font
        cell.fill = fill(BLUE)
        cell.border = border
        cell.alignment = Alignment(horizontal="center")

    yday_label = yesterday["日期"] if yesterday else "—"
    mean_label = f"{mean7['天数']}天" if mean7 else "—"
    kpi_rows = [
        (
            "异地箱码",
            overview["yidi_unique_box"],
            yesterday["异地箱码"] if yesterday else "—",
            mean7["异地箱码"] if mean7 else "—",
            fmt_delta_box(vs_yday.get("异地箱码")),
            fmt_delta_box(vs_mean7.get("异地箱码")),
        ),
        (
            "异地率%",
            overview["yidi_rate_pct"],
            yesterday["异地率%"] if yesterday else "—",
            mean7["异地率%"] if mean7 else "—",
            fmt_delta_rate(vs_yday.get("异地率%")),
            fmt_delta_rate(vs_mean7.get("异地率%")),
        ),
        (
            "跨大区箱码",
            summary["cross_region_box"],
            yesterday["跨大区箱码"] if yesterday else "—",
            mean7["跨大区箱码"] if mean7 else "—",
            fmt_delta_box(vs_yday.get("跨大区箱码")),
            fmt_delta_box(vs_mean7.get("跨大区箱码")),
        ),
    ]
    for row_index, row in enumerate(kpi_rows):
        for col_index, value in enumerate(row, start=1):
            cell = sheet.cell(11 + row_index, col_index, value)
            cell.border = border
            if col_index == 1:
                cell.font = Font(bold=True)
            if isinstance(value, float):
                cell.number_format = "0.00"
    sheet.merge_cells("A14:L14")
    sheet["A14"] = f"前日日期：{yday_label}  |  近7日窗口：{mean_label}"
    sheet["A14"].font = Font(size=9, color="666666")

    sheet["A16"] = "三、图：昨天特殊吗 / 量在哪个大区"
    sheet["A16"].font = Font(bold=True, size=13, color=NAVY)
    sheet.merge_cells("A17:F17")
    sheet["A17"] = (
        "趋势图只看近30天，灰线为近7日均值。点多不再逐个标数字，避免挤成一团。"
    )
    sheet["A17"].font = Font(size=9, color="666666")
    sheet.merge_cells("G17:L17")
    sheet["G17"] = top_daqu_sentence(summary)
    sheet["G17"].font = Font(size=9, color="666666")

    if chart_refs:
        add_line_chart(
            sheet,
            data_sheet,
            "异地箱码近30日趋势（含7日均线）",
            "A18",
            chart_refs["trend_start"],
            chart_refs["trend_end"],
        )
        add_bar_chart(
            sheet,
            data_sheet,
            "各大区异地箱码",
            "G18",
            chart_refs["daqu_start"],
            chart_refs["daqu_end"],
        )

    red_start = 36
    sheet.cell(red_start, 1, "四、红灯（仅 P0，首页最多列出5个超阈地区）").font = Font(
        bold=True,
        size=13,
        color=RED,
    )
    sheet.cell(
        red_start + 1,
        1,
        (
            f"规则：地区异地率>{RATE_THRESHOLD}%且异地箱≥{MIN_YIDI_BOX}；"
            f"或整体箱量较前日≥+{SURGE_PCT_VS_YDAY}%且+{SURGE_ABS_BOX}箱 / "
            f"较7日均≥+{SURGE_PCT_VS_7D}%且+{SURGE_ABS_BOX}箱；"
            f"或异地率抬升≥+{RATE_SURGE_PT}pt"
        ),
    ).font = Font(size=9, color="666666", italic=True)

    alert_header_row = red_start + 3
    for col, header in enumerate(
        ["优先级", "类型", "位置", "关键指标", "建议动作"], start=1
    ):
        cell = sheet.cell(alert_header_row, col, header)
        cell.font = header_font
        cell.fill = fill(RED)
        cell.border = border

    if not shown_alerts:
        sheet.cell(alert_header_row + 1, 1, "无")
        sheet.cell(alert_header_row + 1, 2, "昨日无红灯")
        sheet.cell(alert_header_row + 1, 3, "—")
        sheet.cell(alert_header_row + 1, 4, "未触发 P0 阈值")
        sheet.cell(alert_header_row + 1, 5, "按东/中区做常规巡检")
        for col in range(1, 6):
            sheet.cell(alert_header_row + 1, col).border = border
            sheet.cell(alert_header_row + 1, col).fill = fill("E2EFDA")
        next_row = alert_header_row + 3
    else:
        for index, alert in enumerate(shown_alerts):
            row = alert_header_row + 1 + index
            values = [
                alert["level"],
                alert["type"],
                alert["where"],
                alert["metric"],
                alert["action"],
            ]
            for col, value in enumerate(values, start=1):
                cell = sheet.cell(row, col, value)
                cell.border = border
                cell.alignment = Alignment(wrap_text=True, vertical="center")
                if col == 1:
                    cell.font = Font(bold=True, color=RED)
                    cell.fill = fill("FCE4D6")
            sheet.row_dimensions[row].height = 32
        next_row = alert_header_row + 2 + len(shown_alerts)
        if hidden_regions:
            sheet.cell(
                next_row,
                1,
                f"另有 {hidden_regions} 个超阈地区未列在首页，请到「异地提醒」查看。",
            ).font = Font(size=9, color=RED)
            next_row += 2

    if chart_refs and shown_alerts:
        sheet.cell(next_row, 1, "红灯对应：省异地率 Top（量不够的已排除）").font = Font(
            bold=True, color=NAVY
        )
        add_bar_chart(
            sheet,
            data_sheet,
            "Top10 省 异地率%",
            f"A{next_row + 1}",
            chart_refs["rate_start"],
            chart_refs["rate_end"],
            "bar",
        )
        next_row += 16

    sheet.cell(next_row, 1, "五、今日建议").font = Font(bold=True, size=13, color=NAVY)
    if shown_alerts:
        advice = [
            f"1. 先跟 {shown_alerts[0]['where']}：{shown_alerts[0]['action']}",
            "2. 需要看全部图请点下方 Dashboard；需要下钻地区请点异地提醒。",
        ]
    else:
        advice = [
            "1. 昨日无红灯，无需专项升级，维持东区、中区常规巡检。",
            "2. 需要看全部图请点下方 Dashboard；需要下钻地区请点异地提醒。",
        ]
    for offset, line in enumerate(advice):
        sheet.cell(next_row + 1 + offset, 1, line)

    link_row = next_row + 4
    dash = sheet.cell(link_row, 1, "查看全部图表 → Dashboard")
    dash.hyperlink = "#'Dashboard'!A1"
    dash.font = Font(color="0563C1", underline="single", bold=True)
    alert_link = sheet.cell(link_row, 3, "查看地区明细 → 异地提醒")
    alert_link.hyperlink = "#'异地提醒'!A1"
    alert_link.font = Font(color="0563C1", underline="single", bold=True)

    widths = [14, 22, 20, 36, 22, 18, 14, 12, 12, 12, 12, 12]
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width
    return sheet


def build_excel(df, summary, yidi, history, out_path, date_str):
    header_font = Font(bold=True, color="FFFFFF", size=11)
    title_font = Font(bold=True, color="FFFFFF", size=16)
    kpi_font = Font(bold=True, size=22, color=NAVY)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    overview = summary["overview"]
    workbook = Workbook()

    # ---------- RawData ----------
    raw_sheet = workbook.create_sheet("RawData")
    columns = list(df.columns)
    raw_sheet.append(columns)

    for _, row in df.iterrows():
        raw_sheet.append(
            [
                None
                if pd.isna(value)
                else (
                    value
                    if isinstance(
                        value,
                        (int, float, np.integer, np.floating),
                    )
                    else str(value)
                )
                for value in row
            ]
        )

    for column in range(1, len(columns) + 1):
        raw_sheet.cell(1, column).font = header_font
        raw_sheet.cell(1, column).fill = fill(NAVY)

    raw_sheet.freeze_panes = "A2"

    # ---------- 数据表 ----------
    data_sheet = workbook.create_sheet("数据表")
    data_sheet["A1"] = "本页是图表数据源，阅读请看「昨日简报」或 Dashboard"
    data_sheet["A1"].font = Font(bold=True, size=13, color=NAVY)
    data_sheet["A2"] = (
        "口径:唯一箱码去重 | 异地判定:本地or异地列 | 昨日日期:"
        + date_str
        + " | 全量历史仍在「历史汇总」"
    )
    data_sheet["A2"].font = Font(italic=True, size=9, color="808080")

    def write_block(start_row, title, headers, rows):
        data_sheet.cell(start_row, 1, title).font = Font(
            bold=True,
            color=NAVY,
            size=11,
        )

        for column_index, header in enumerate(headers):
            cell = data_sheet.cell(start_row + 1, 1 + column_index, header)
            cell.font = header_font
            cell.fill = fill(BLUE)
            cell.border = border
            cell.alignment = Alignment(horizontal="center")

        for row_index, row in enumerate(rows):
            for column_index, value in enumerate(row):
                cell = data_sheet.cell(
                    start_row + 2 + row_index,
                    1 + column_index,
                    value,
                )
                cell.border = border
                cell.number_format = (
                    "0.00" if isinstance(value, float) else "General"
                )

        return start_row + 2, start_row + 1 + len(rows)

    compare = summary.get("compare") or {}
    yesterday = compare.get("yesterday")
    mean7 = compare.get("mean7")
    vs_yday = compare.get("vs_yesterday") or {}
    vs_mean7 = compare.get("vs_mean7") or {}
    compare_start, compare_end = write_block(
        4,
        "① 昨日 vs 前日 vs 近7日均值",
        ["指标", "昨日", "前日", "近7日均值", "较前日", "较7日均值"],
        [
            [
                "异地箱码",
                overview["yidi_unique_box"],
                yesterday["异地箱码"] if yesterday else "—",
                mean7["异地箱码"] if mean7 else "—",
                fmt_delta_box(vs_yday.get("异地箱码")),
                fmt_delta_box(vs_mean7.get("异地箱码")),
            ],
            [
                "异地率%",
                overview["yidi_rate_pct"],
                yesterday["异地率%"] if yesterday else "—",
                mean7["异地率%"] if mean7 else "—",
                fmt_delta_rate(vs_yday.get("异地率%")),
                fmt_delta_rate(vs_mean7.get("异地率%")),
            ],
            [
                "总箱码",
                overview["total_unique_box"],
                yesterday["总箱码"] if yesterday else "—",
                mean7["总箱码"] if mean7 else "—",
                fmt_delta_box(vs_yday.get("总箱码")),
                fmt_delta_box(vs_mean7.get("总箱码")),
            ],
            [
                "跨大区箱码",
                summary["cross_region_box"],
                yesterday["跨大区箱码"] if yesterday else "—",
                mean7["跨大区箱码"] if mean7 else "—",
                fmt_delta_box(vs_yday.get("跨大区箱码")),
                fmt_delta_box(vs_mean7.get("跨大区箱码")),
            ],
            [
                "新出现异地",
                summary["new_yidi_box"],
                yesterday["新出现异地"] if yesterday else "—",
                mean7["新出现异地"] if mean7 else "—",
                fmt_delta_box(vs_yday.get("新出现异地")),
                fmt_delta_box(vs_mean7.get("新出现异地")),
            ],
        ],
    )

    daqu_start, daqu_end = write_block(
        compare_end + 2,
        "② 各大区 异地箱码数",
        ["大区", "异地箱码数"],
        list(summary["yidi_by_daqu"].items()),
    )
    local_start, local_end = write_block(
        daqu_end + 2,
        "③ 本地 vs 异地",
        ["类别", "唯一箱码数"],
        [
            ["本地", overview["bendi_unique_box"]],
            ["异地", overview["yidi_unique_box"]],
        ],
    )
    province_start, province_end = write_block(
        local_end + 2,
        "④ Top10 省 异地箱码数",
        ["省", "异地箱码数"],
        list(summary["yidi_by_sheng"].items())[:10],
    )
    product_start, product_end = write_block(
        province_end + 2,
        "⑤ Top10 产品 异地箱码数",
        ["产品", "异地箱码数"],
        list(summary["yidi_by_product"].items())[:10],
    )

    province_rate_rows = sorted(
        [
            (key, value)
            for key, value in summary["rate_by_sheng"].items()
            if value["yidi"] >= 5
        ],
        key=lambda item: -item[1]["rate_pct"],
    )[:10]

    rate_start, rate_end = write_block(
        product_end + 2,
        "⑥ Top10 省 异地率%(异地箱码≥5)",
        ["省", "异地率%", "异地箱码", "总箱码", "是否超阈"],
        [
            [
                key,
                float(value["rate_pct"]),
                value["yidi"],
                value["total"],
                (
                    "是"
                    if value["rate_pct"] > RATE_THRESHOLD
                    and value["yidi"] >= MIN_YIDI_BOX
                    else "否"
                ),
            ]
            for key, value in province_rate_rows
        ],
    )

    mean7_box = mean7["异地箱码"] if mean7 else None
    history_tail = history.tail(TREND_DAYS) if history is not None else pd.DataFrame()
    trend_rows = [
        [
            str(row["日期"]),
            int(row["异地箱码"]),
            mean7_box if mean7_box is not None else None,
        ]
        for _, row in history_tail.iterrows()
    ]
    trend_start, trend_end = write_block(
        rate_end + 2,
        f"⑦ 异地箱码近{TREND_DAYS}日趋势(含近7日均线·全量见历史汇总)",
        ["日期", "异地箱码", "近7日均"],
        trend_rows,
    )

    alert_rows = list(summary["alert_summary"].items()) + [
        ["合计", summary["alert_total"]]
    ]
    write_block(
        trend_end + 2,
        "⑧ 异地提醒汇总",
        ["提醒类型", "数量(条)"],
        alert_rows,
    )

    data_sheet.column_dimensions["A"].width = 30
    for column in ["B", "C", "D", "E", "F"]:
        data_sheet.column_dimensions[column].width = 14

    # ---------- 历史汇总 ----------
    history_sheet = workbook.create_sheet("历史汇总")

    for column_index, header in enumerate(history.columns):
        cell = history_sheet.cell(1, 1 + column_index, header)
        cell.font = header_font
        cell.fill = fill(NAVY)

    for row_index, (_, row) in enumerate(history.iterrows()):
        for column_index, column_name in enumerate(history.columns):
            value = row[column_name]
            history_sheet.cell(
                2 + row_index,
                1 + column_index,
                None if pd.isna(value) else value,
            )

    history_sheet.freeze_panes = "A2"

    # ---------- Dashboard ----------
    dashboard = workbook.active
    dashboard.title = "Dashboard"
    dashboard.sheet_view.showGridLines = False
    dashboard.merge_cells("A1:L1")
    dashboard["A1"] = "异地箱码 · 昨日数据看板 · " + date_str
    dashboard["A1"].font = title_font
    dashboard["A1"].fill = fill(NAVY)
    dashboard["A1"].alignment = Alignment(horizontal="center")
    dashboard.merge_cells("A2:L2")
    dashboard["A2"] = (
        "数据为次日清洗的昨日结果 | 对比：前日 + 近7日均值 | "
        "口径:唯一箱码去重 | 阅读顺序：趋势 → 大区 → 异地率"
    )
    dashboard["A2"].alignment = Alignment(horizontal="center")

    for column in range(1, 13):
        dashboard.column_dimensions[get_column_letter(column)].width = 11

    dashboard.row_dimensions[1].height = 34
    dashboard.row_dimensions[5].height = 36
    dashboard.row_dimensions[7].height = 28

    cards = [
        (
            "总唯一箱码",
            overview["total_unique_box"],
            BLUE,
            "0",
            fmt_kpi_sub(vs_yday.get("总箱码"), vs_mean7.get("总箱码")),
        ),
        (
            "异地箱码",
            overview["yidi_unique_box"],
            ORANGE,
            "0",
            fmt_kpi_sub(vs_yday.get("异地箱码"), vs_mean7.get("异地箱码")),
        ),
        (
            "异地率",
            overview["yidi_rate_pct"],
            RED,
            '0.0"%"',
            fmt_kpi_sub(vs_yday.get("异地率%"), vs_mean7.get("异地率%"), True),
        ),
        (
            "跨大区箱码",
            summary["cross_region_box"],
            NAVY,
            "0",
            fmt_kpi_sub(vs_yday.get("跨大区箱码"), vs_mean7.get("跨大区箱码")),
        ),
        (
            "新出现异地",
            summary["new_yidi_box"],
            GREEN,
            "0",
            fmt_kpi_sub(vs_yday.get("新出现异地"), vs_mean7.get("新出现异地")),
        ),
    ]

    column = 1
    for label, value, color, number_format, sub_text in cards:
        dashboard.merge_cells(
            start_row=4,
            start_column=column,
            end_row=4,
            end_column=column + 1,
        )
        dashboard.merge_cells(
            start_row=5,
            start_column=column,
            end_row=6,
            end_column=column + 1,
        )
        dashboard.merge_cells(
            start_row=7,
            start_column=column,
            end_row=7,
            end_column=column + 1,
        )
        dashboard.cell(4, column, label).fill = fill(color)
        dashboard.cell(4, column).font = Font(bold=True, color="FFFFFF")
        dashboard.cell(5, column, value).font = kpi_font
        dashboard.cell(5, column).fill = fill(GREY)
        dashboard.cell(5, column).number_format = number_format
        dashboard.cell(7, column, sub_text).font = Font(size=8, color="666666")
        dashboard.cell(7, column).alignment = Alignment(
            wrap_text=True, vertical="center"
        )
        column += 2

    # 第一排：趋势 + 大区
    add_line_chart(
        dashboard,
        data_sheet,
        "异地箱码近30日趋势（灰线=近7日均，不逐点标数）",
        "A9",
        trend_start,
        trend_end,
    )
    add_bar_chart(
        dashboard,
        data_sheet,
        "各大区异地箱码",
        "H9",
        daqu_start,
        daqu_end,
    )

    # 第二排：异地率 + 省量
    add_bar_chart(
        dashboard,
        data_sheet,
        "Top10 省 异地率%",
        "A28",
        rate_start,
        rate_end,
        "bar",
    )
    add_bar_chart(
        dashboard,
        data_sheet,
        "Top10 省 异地箱码数",
        "H28",
        province_start,
        province_end,
        "bar",
    )

    # 第三排：产品 + 缩小的饼图
    add_bar_chart(
        dashboard,
        data_sheet,
        "Top10 产品 异地箱码数",
        "A47",
        product_start,
        product_end,
        "bar",
    )
    pie_chart = PieChart()
    pie_chart.title = "本地 vs 异地"
    pie_chart.height = 4.6
    pie_chart.width = 6.2
    pie_chart.add_data(
        Reference(
            data_sheet,
            min_col=2,
            min_row=local_start - 1,
            max_row=local_end,
        ),
        titles_from_data=True,
    )
    pie_chart.set_categories(
        Reference(
            data_sheet,
            min_col=1,
            min_row=local_start,
            max_row=local_end,
        )
    )
    pie_chart.dataLabels = DataLabelList()
    pie_chart.dataLabels.showPercent = True
    pie_chart.dataLabels.showVal = False
    pie_chart.dataLabels.showCatName = False
    pie_chart.varyColors = True
    pie_chart.legend.position = "b"
    pie_chart.graphicalProperties = _no_line_props()
    dashboard.add_chart(pie_chart, "H47")

    # ---------- 异地提醒 ----------
    alert_sheet = workbook.create_sheet("异地提醒")
    alert_sheet["A1"] = (
        "异地提醒清单 · SCP地区主维度 + 四级钻取(点左侧 +/- 展开明细)"
    )
    alert_sheet["A1"].font = Font(bold=True, size=13, color=RED)
    alert_sheet["A3"] = "异地率阈值(%)"
    alert_sheet["B3"] = RATE_THRESHOLD
    alert_sheet["A4"] = "最小箱码数"
    alert_sheet["B4"] = MIN_YIDI_BOX

    current_row = 6
    alert_sheet.cell(current_row, 1, "【SCP大区 汇总】").font = Font(
        bold=True,
        color=NAVY,
    )
    current_row += 1

    for column_index, header in enumerate(
        ["SCP大区", "异地箱码", "总箱码", "异地率%"]
    ):
        cell = alert_sheet.cell(current_row, 1 + column_index, header)
        cell.font = header_font
        cell.fill = fill(NAVY)

    current_row += 1
    for key, value in summary["daqu_rate"].items():
        alert_sheet.cell(current_row, 1, key)
        alert_sheet.cell(current_row, 2, value["yidi"])
        alert_sheet.cell(current_row, 3, value["total"])
        alert_sheet.cell(current_row, 4, float(value["rate_pct"]))
        current_row += 1

    current_row += 1
    alert_sheet.cell(
        current_row,
        1,
        "【SCP地区 明细(可钻取)】",
    ).font = Font(bold=True, color=RED)
    current_row += 1
    header_row = current_row

    for column_index, header in enumerate(
        ["层级 / 名称", "异地箱码", "总箱码", "异地率%", "未报备", "状态"]
    ):
        cell = alert_sheet.cell(current_row, 1 + column_index, header)
        cell.font = header_font
        cell.fill = fill(RED)

    current_row += 1

    for region in summary["region_drilldown"]:
        region_row = current_row
        alert_sheet.cell(
            region_row,
            1,
            f"▍{region['region']} ({region['daqu']})",
        )
        alert_sheet.cell(region_row, 2, region["yidi"])
        alert_sheet.cell(region_row, 3, region["total"])
        alert_sheet.cell(region_row, 4, float(region["rate_pct"]))
        alert_sheet.cell(region_row, 5, region["norep"])
        alert_sheet.cell(
            region_row,
            6,
            (
                f'=IF(AND(D{region_row}>=$B$3,B{region_row}>=$B$4),'
                f'"⚠高异地率预警",IF(B{region_row}>=$B$4,"关注","正常"))'
            ),
        )
        current_row += 1

        for product in region["products"]:
            product_row = current_row
            alert_sheet.cell(
                product_row,
                1,
                f"    • {product['product']}",
            )
            alert_sheet.cell(product_row, 2, product["yidi"])
            alert_sheet.cell(product_row, 3, product["total"])
            alert_sheet.cell(product_row, 4, float(product["rate_pct"]))
            alert_sheet.row_dimensions[product_row].outline_level = 1
            alert_sheet.row_dimensions[product_row].hidden = True
            current_row += 1

            for spec in product["specs"]:
                spec_row = current_row
                alert_sheet.cell(
                    spec_row,
                    1,
                    f"        - {spec['spec']}",
                )
                alert_sheet.cell(spec_row, 2, spec["yidi"])
                alert_sheet.cell(spec_row, 3, spec["total"])
                alert_sheet.cell(spec_row, 4, float(spec["rate_pct"]))
                alert_sheet.row_dimensions[spec_row].outline_level = 2
                alert_sheet.row_dimensions[spec_row].hidden = True
                current_row += 1

                for scp in spec.get("scps", []):
                    scp_row = current_row
                    is_highlighted = int(scp["yidi"]) >= int(
                        alert_sheet["B4"].value
                    )

                    alert_sheet.cell(
                        scp_row,
                        1,
                        f"            ▸ {scp['scp']}",
                    )
                    alert_sheet.cell(scp_row, 2, scp["yidi"])
                    alert_sheet.cell(scp_row, 3, scp["total"])
                    alert_sheet.cell(scp_row, 4, float(scp["rate_pct"]))
                    alert_sheet.row_dimensions[scp_row].outline_level = 3
                    alert_sheet.row_dimensions[scp_row].hidden = not is_highlighted

                    if is_highlighted:
                        for column in range(1, 7):
                            alert_sheet.cell(scp_row, column).fill = fill("FFF2CC")

                        alert_sheet.cell(scp_row, 1).fill = fill("FFD966")
                        alert_sheet.cell(scp_row, 1).font = Font(
                            bold=True,
                            color=RED,
                        )
                        alert_sheet.cell(scp_row, 2).fill = fill("F4CCCC")
                        alert_sheet.cell(scp_row, 2).font = Font(
                            bold=True,
                            color=RED,
                        )
                        alert_sheet.row_dimensions[spec_row].hidden = False
                        alert_sheet.row_dimensions[product_row].hidden = False

                    current_row += 1

    alert_sheet.sheet_properties.outlinePr.summaryBelow = False

    for column_index, width in enumerate([30, 11, 10, 10, 9, 16]):
        alert_sheet.column_dimensions[
            get_column_letter(1 + column_index)
        ].width = width

    alert_sheet.freeze_panes = alert_sheet.cell(header_row + 1, 1)
    rule_row = current_row + 2
    alert_sheet.cell(rule_row, 1, "提醒规则(5类):").font = Font(
        bold=True,
        color=NAVY,
    )

    rules = [
        "1. 异地率超阈值(>10%且≥5箱)",
        "2. 异地箱码突增(日/月环比)",
        "3. 出现异地但报备情况为空(未报备)",
        "4. 跨大区流动(大区判断=其他大区)",
        "5. 本期新出现(上一年未现)",
    ]
    for index, rule in enumerate(rules):
        alert_sheet.cell(rule_row + 1 + index, 1, rule)

    write_briefing_sheet(
        workbook,
        summary,
        date_str,
        data_sheet,
        {
            "trend_start": trend_start,
            "trend_end": trend_end,
            "daqu_start": daqu_start,
            "daqu_end": daqu_end,
            "rate_start": rate_start,
            "rate_end": rate_end,
        },
    )

    sheet_order = [
        "昨日简报",
        "Dashboard",
        "数据表",
        "历史汇总",
        "异地提醒",
        "RawData",
    ]
    for index, sheet_name in enumerate(sheet_order):
        workbook.move_sheet(
            sheet_name,
            -(workbook.sheetnames.index(sheet_name) - index),
        )

    workbook.save(out_path)


# ==================== 4. 程序入口 ====================
def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("input")
    parser.add_argument("--sheet", default=None)
    parser.add_argument("--outdir", default=".")
    parser.add_argument("--date", default=None)
    args = parser.parse_args()

    os.makedirs(args.outdir, exist_ok=True)
    excel_file = pd.ExcelFile(args.input)
    df = pd.read_excel(
        args.input,
        sheet_name=args.sheet or excel_file.sheet_names[0],
    )

    dates = pd.to_datetime(df["查询日期"], errors="coerce").dropna()
    date_str = args.date or (
        dates.max().strftime("%Y-%m-%d")
        if len(dates)
        else datetime.date.today().isoformat()
    )

    summary, yidi = analyze(df)
    history, history_path = append_history(args.outdir, date_str, summary)
    summary["compare"] = build_compare_context(history, date_str)
    summary["p0_alerts"] = build_p0_alerts(summary)
    summary["headline"] = build_headline(summary, date_str)

    year, month, day = date_str.split("-")
    output_path = os.path.join(
        args.outdir,
        f"异地箱码分析报表_{int(year)}.{int(month)}.{int(day)}.xlsx",
    )

    build_excel(
        df,
        summary,
        yidi,
        history,
        output_path,
        date_str,
    )
    print("[完成]", output_path)
    print("[历史]", history_path)
    print("[红灯]", len(summary["p0_alerts"]), "条")
    print("[结论]", summary["headline"])


if __name__ == "__main__":
    main()
