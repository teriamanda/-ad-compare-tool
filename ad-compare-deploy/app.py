"""广告测试对比看板（导入版）

不连接任何 XMP / 真实投放平台。数据全部来自用户上传的 Excel/CSV，
或使用内置模拟数据做演示。

核心能力：
1. 导入数据（Excel/CSV）或使用模拟数据。
2. 自定义对比分组：按「广告系列名」里是否包含某关键词把系列分到 A/B/C… 组。
3. 自定义时间段：只统计落在所选日期范围内的数据。
4. 自选对比指标：原表里所有数值列都可勾选参与对比，并自选聚合方式。
5. 两张离线 ECharts 图表（随导入数据动态生成）：
   - 图一：每日成本(柱) + 每日 ROI(折线) 双轴趋势图。
   - 图二：分组对比 点击率/次日留存率/完播率(柱) + ROI(折线) 双轴归因图。
6. 刷新按钮：改完时间/关键词/指标等维度后手动触发整个对比更新。
"""

from __future__ import annotations

import json
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd
import streamlit as st
from streamlit.components.v1 import html as st_html

st.set_page_config(page_title="广告测试对比看板（导入版）", page_icon="📊", layout="wide")

# ============================================================
# 常量：列名识别规则（大小写不敏感、命中即用）
# ============================================================
DATE_KEYWORDS = ["date", "日期", "时间", "day", "time", "created", "report_date"]
NAME_KEYWORDS = ["campaign", "广告系列", "系列", "计划", "adname", "ad_name", "ad set", "广告组"]
COST_KEYWORDS = ["cost", "花费", "消耗", "spend", "费用", "amount", "金额"]
ROI_KEYWORDS = ["roi", "回本", "internal", "内部"]
CTR_KEYWORDS = ["ctr", "点击率", "click_through", "click-through"]
RETENTION_KEYWORDS = ["留存", "retention", "d1", "次日", "次留"]
COMPLETION_KEYWORDS = ["完播", "completion", "p25", "25%", "video_complete"]
CPM_KEYWORDS = ["cpm", "千次展示", "千次", "cost per mille", "千次曝光"]
CHANNEL_KEYWORDS = ["渠道", "channel", "media", "平台", "platform", "network", "adnet", "媒介", "media source"]
COUNTRY_KEYWORDS = ["国家", "country", "geo", "地区", "region", "market", "市场", "国家/地区"]
# 「越小越好」的指标（成本类）
LOW_BETTER_KEYWORDS = ["cost", "花费", "消耗", "spend", "费用", "cpc", "cpa", "cpm", "cpi", "单价"]
# 率类指标：按百分比显示 + 用加权平均聚合（率优先判断，避免「点击率」被当成计数）
RATE_KEYWORDS = ["率", "roi", "ctr", "cvr", "cr", "rate", "retention", "留存", "完播", "completion", "回本"]
# 体积类指标：用「求和」聚合
COUNT_KEYWORDS = ["展示", "曝光", "点击", "安装", "注册", "激活", "impr", "click", "install", "view", "conversion", "转化", "量", "数", "count"]
# CPI 单安装成本
CPI_KEYWORDS = ["cpi", "单安装", "cost per install", "安装成本", "单安装成本", "cost_per_install"]

WIN_CSS = "background-color:#d1fae5;color:#065f46;font-weight:700"
LOSE_CSS = "background-color:#fee2e2;color:#991b1b;font-weight:700"
NEUTRAL_CSS = "background-color:#f3f4f6;color:#374151;font-weight:600"


# ============================================================
# 模拟数据（演示用）
# ============================================================
def build_mock_dataframe() -> pd.DataFrame:
    """生成一份模拟广告投放导出表（约 3 个月），覆盖 VO / AEO / 2.5 / 3.0 多种测试系列，
    系列名含产品(chanpin) + 素材方向(素材方向1~4)。

    跑法倾向设计（让图表讲出归因故事）：
    - AEO_PURCHASE / UAC2.5：偏获客，点击率高，但留存/完播偏低 → 短期(D0)ROI 强、长期弱。
    - VO / UAC3.0：偏质量，点击率略低，但留存/完播高 → 长期(D7/D30)ROI 强。
    """
    rng = np.random.default_rng(20260617)
    today = date.today()
    span_days = 90  # 约 3 个月

    # (系列名, 国家, 渠道) —— 产品统一 chanpin，系列名带素材方向
    templates = [
        ("chanpin-FB-MY-AND-AEO_PURCHASE-素材方向1", "MY", "FB"),
        ("chanpin-FB-MY-AND-AEO_PURCHASE-素材方向2", "MY", "FB"),
        ("chanpin-FB-MY-AND-VO-素材方向1", "MY", "FB"),
        ("chanpin-FB-MY-AND-VO-素材方向3", "MY", "FB"),
        ("chanpin-FB-TH-AND-AEO_PURCHASE-素材方向2", "TH", "FB"),
        ("chanpin-FB-TH-AND-VO-素材方向4", "TH", "FB"),
        ("chanpin-TT-ID-AND-AEO_PURCHASE-素材方向1", "ID", "TT"),
        ("chanpin-TT-ID-AND-VO-素材方向2", "ID", "TT"),
        ("chanpin-TT-IN-AND-AEO_PURCHASE-素材方向3", "IN", "TT"),
        ("chanpin-TT-IN-AND-VO-素材方向1", "IN", "TT"),
        ("chanpin-GG-MY-AND-UAC2.5-素材方向1", "MY", "GG"),
        ("chanpin-GG-MY-AND-UAC3.0-素材方向2", "MY", "GG"),
        ("chanpin-GG-TH-AND-UAC2.5-素材方向3", "TH", "GG"),
        ("chanpin-GG-TH-AND-UAC3.0-素材方向4", "TH", "GG"),
        ("chanpin-GG-ID-AND-UAC2.5-素材方向2", "ID", "GG"),
        ("chanpin-GG-ID-AND-UAC3.0-素材方向1", "ID", "GG"),
    ]

    rows: list[dict] = []
    for name, country, channel in templates:
        active_days = int(rng.integers(35, 75))
        offsets = rng.choice(range(span_days), size=active_days, replace=False)

        upper = name.upper()
        is_acquisition = ("AEO_PURCHASE" in upper) or ("2.5" in upper)   # 获客型
        is_quality = ("-VO" in upper or "VO-" in upper or upper.endswith("VO") or "3.0" in upper)  # 质量型

        # 跑法偏置
        short_bias = 0.05 if is_acquisition else (-0.03 if is_quality else 0.0)
        long_bias = -0.04 if is_acquisition else (0.07 if is_quality else 0.0)
        ctr_bias = 0.012 if is_acquisition else (-0.006 if is_quality else 0.0)
        ret_bias = -0.05 if is_acquisition else (0.06 if is_quality else 0.0)
        comp_bias = -0.05 if is_acquisition else (0.06 if is_quality else 0.0)
        # 获客型(AEO/2.5)竞价更激进 → CPM 偏高；质量型(VO/3.0) 偏低
        cpm_bias = 1.8 if is_acquisition else (-1.2 if is_quality else 0.0)
        # CPI（单安装成本）：质量型(VO/3.0) 更贵，获客型(AEO/2.5) 更便宜
        cpi_bias = 1.6 if is_quality else (-1.0 if is_acquisition else 0.0)

        for off in offsets:
            d = today - timedelta(days=int(off))
            cost = float(rng.integers(80, 900))
            impr = int(cost * rng.integers(80, 200))
            clicks = int(impr * float(np.clip(rng.normal(0.03, 0.01), 0.005, 0.1)))
            installs = int(clicks * float(np.clip(rng.normal(0.35, 0.1), 0.05, 0.8)))
            cpm = float(np.clip(cost / impr * 1000 + cpm_bias, 2.0, 30.0))
            cpi = float(np.clip(rng.normal(5.5 + cpi_bias, 1.2), 3.0, 9.0))
            rows.append(
                {
                    "日期": d,
                    "广告系列名": name,
                    "国家": country,
                    "渠道": channel,
                    "消耗": round(cost, 2),
                    "CPI": round(cpi, 2),
                    "展示量": impr,
                    "点击量": clicks,
                    "安装数": installs,
                    "点击率": round(float(np.clip(rng.normal(0.035 + ctr_bias, 0.008), 0.01, 0.12)), 4),
                    "CPM": round(cpm, 2),
                    "次日留存率": round(float(np.clip(rng.normal(0.22 + ret_bias, 0.05), 0.05, 0.6)), 4),
                    "25%完播率": round(float(np.clip(rng.normal(0.42 + comp_bias, 0.07), 0.1, 0.85)), 4),
                    "D0 ROI": round(float(np.clip(rng.normal(0.11 + short_bias, 0.03), 0.02, 0.35)), 4),
                    "D7 ROI": round(float(np.clip(rng.normal(0.22 + long_bias, 0.06), 0.03, 0.6)), 4),
                    "D30 ROI": round(float(np.clip(rng.normal(0.40 + long_bias, 0.09), 0.05, 0.9)), 4),
                }
            )
    df = pd.DataFrame(rows)
    df = df.sort_values(["日期", "广告系列名"]).reset_index(drop=True)
    return df


# ============================================================
# 列识别
# ============================================================
def _match_column(columns: list[str], keywords: list[str]) -> str | None:
    lowered = {str(c).lower(): c for c in columns}
    for kw in keywords:
        for low, orig in lowered.items():
            if kw in low:
                return orig
    return None


def detect_date_column(df: pd.DataFrame) -> str | None:
    for c in df.columns:
        if pd.api.types.is_datetime64_any_dtype(df[c]):
            return c
    return _match_column(list(df.columns), DATE_KEYWORDS)


def detect_name_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), NAME_KEYWORDS)


def detect_cost_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), COST_KEYWORDS)


def detect_roi_column(df: pd.DataFrame) -> str | None:
    # 优先 D7 ROI（对比 D7 而非 D0）
    cols = list(df.columns)
    for kw in ["d7", "7d", "7 roi", "7roi", "d7roi", "day7", "day 7", "7日", "7天"]:
        m = _match_column(cols, [kw])
        if m:
            return m
    return _match_column(cols, ROI_KEYWORDS)


def detect_roi_d0_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), ["d0", "0d", "day0", "day 0", "0日", "d0roi", "0roi", "次日roi"])


def detect_roi_d7_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), ["d7", "7d", "day7", "day 7", "7日", "7天", "d7roi", "7roi"])


def detect_ctr_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), CTR_KEYWORDS)


def detect_retention_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), RETENTION_KEYWORDS)


def detect_completion_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), COMPLETION_KEYWORDS)


def detect_cpm_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), CPM_KEYWORDS)


def detect_cpi_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), CPI_KEYWORDS)


def detect_channel_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), CHANNEL_KEYWORDS)


def detect_country_column(df: pd.DataFrame) -> str | None:
    return _match_column(list(df.columns), COUNTRY_KEYWORDS)


def numeric_columns(df: pd.DataFrame, exclude: set[str]) -> list[str]:
    return [c for c in df.columns if c not in exclude and pd.api.types.is_numeric_dtype(df[c])]


def categorical_columns(df: pd.DataFrame, exclude: set[str], max_card: int = 30) -> list[str]:
    cols = []
    for c in df.columns:
        if c in exclude or pd.api.types.is_numeric_dtype(df[c]):
            continue
        try:
            if df[c].nunique(dropna=True) <= max_card:
                cols.append(c)
        except Exception:
            continue
    return cols


def coerce_date_column(df: pd.DataFrame, col: str) -> pd.DataFrame:
    """健壮地把任意格式的日期列解析成 datetime。兼容：
    ISO(2026-03-21)、斜线(2026/3/21 或 3/21/2026)、日月年(21/3/2026)、
    YYYYMMDD(20260321 整数或字符串)、Excel 序列号、带时分秒、中文(2026年3月21日) 等。
    注意：纯数值列不能直接 to_datetime（会被当成纳秒），需按 Excel 序列号 / YYYYMMDD 单独处理。
    """
    import warnings
    df = df.copy()
    s = df[col]
    if pd.api.types.is_datetime64_any_dtype(s):
        return df
    if int(s.notna().sum()) == 0:
        df[col] = pd.to_datetime(s, errors="coerce")
        return df

    def _try(series, **kw):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            try:
                return pd.to_datetime(series, errors="coerce", **kw)
            except Exception:
                return pd.Series([pd.NaT] * len(series))

    # 纯数值列：Excel 序列号 或 YYYYMMDD
    if pd.api.types.is_numeric_dtype(s):
        sn = pd.to_numeric(s, errors="coerce")
        nonnull = sn.dropna()
        if len(nonnull) and nonnull.between(20000, 60000).all():
            df[col] = pd.to_datetime(sn, unit="D", origin="1899-12-30", errors="coerce")
            return df
        best = _try(sn.astype("Int64").astype(str), format="%Y%m%d")
        if int(best.notna().sum()) == 0:
            best = _try(sn)
        df[col] = best
        return df

    # 字符串/对象列：自动推断 + dayfirst 兜底
    best = _try(s)
    p2 = _try(s, dayfirst=True)
    if int(p2.notna().sum()) > int(best.notna().sum()):
        best = p2
    # 中文日期 2026年3月21日
    if int(best.notna().sum()) == 0 and s.astype(str).str.contains("年").any():
        cn = s.astype(str).str.replace("年", "-").str.replace("月", "-").str.replace("日", "").str.strip()
        best = _try(cn)
    df[col] = best
    return df


def infer_direction(metric: str) -> str:
    """返回 high(越大越好) / low(越小越好) / neutral(中性，不参与高低着色)。"""
    m = str(metric).lower()
    # 单位成本（cpc/cpa/cpm/cpi）越小越好
    if any(k in m for k in ["cpc", "cpa", "cpm", "cpi", "单价", "cost_per", "per_click", "per_install"]):
        return "low"
    # 总额类（消耗/花费/spend）是中性，不标高低
    if any(k in m for k in ["消耗", "花费", "spend", "金额", "总成本", "总花费", "费用"]):
        return "neutral"
    return "high"


def looks_like_ratio(series: pd.Series) -> bool:
    s = pd.to_numeric(series, errors="coerce").dropna()
    if len(s) < 2:
        return False
    return bool((s.abs().max() < 1.5) and not np.allclose(s, np.round(s)))


def is_rate_metric(metric: str) -> bool:
    m = str(metric).lower()
    return any(k in m for k in RATE_KEYWORDS)


def is_count_metric(metric: str) -> bool:
    if is_rate_metric(metric):
        return False
    m = str(metric).lower()
    return any(k in m for k in COUNT_KEYWORDS)


def is_cost_metric(metric: str) -> bool:
    return _match_column([metric], COST_KEYWORDS) is not None


def method_for_metric(metric: str, rate_method: str) -> str:
    """体积类指标(消耗/展示/点击/安装)固定用求和；率类指标(ROI/点击率/留存/完播)用 rate_method。"""
    if is_cost_metric(metric) or is_count_metric(metric):
        return "求和"
    return rate_method


def semantic_rank(metric: str) -> int:
    """指标语义排序优先级（越小越靠前）。按关键词识别，兼容中英文列名；
    未识别的排到 50，体积类(展示/点击/安装)排到最后。"""
    c = str(metric).lower()
    # ROI 按 day 分（先于通用 ROI）
    if any(k in c for k in ["d30", "30d", "day30", "30日", "30天"]):
        return 5
    if any(k in c for k in ["d7", "7d", "day7", "day 7", "7日", "7天"]):
        return 4
    if any(k in c for k in ["d0", "0d", "day0", "day 0", "0日", "次日roi"]):
        return 3
    if any(k in c for k in ROI_KEYWORDS):
        return 6
    if any(k in c for k in CPI_KEYWORDS):
        return 2
    if any(k in c for k in COST_KEYWORDS):
        return 1
    if any(k in c for k in CPM_KEYWORDS + ["cpc", "cpa", "cost_per", "per_click", "per_action"]):
        return 7
    if any(k in c for k in CTR_KEYWORDS):
        return 8
    if any(k in c for k in RETENTION_KEYWORDS):
        return 9
    if any(k in c for k in COMPLETION_KEYWORDS):
        return 10
    if is_count_metric(metric):
        return 98
    return 50


def order_metrics(metrics: list[str]) -> list[str]:
    """按语义优先级排序（消耗→CPI→D0/D7/D30 ROI→CPM→点击率→留存→完播→…→展示/点击/安装）。"""
    return sorted(metrics, key=lambda m: (semantic_rank(m), str(m)))


def is_default_metric(metric: str) -> bool:
    """是否默认纳入对比：表格里有什么就用什么；仅排除展示/点击/安装这类体积量。"""
    return not is_count_metric(metric)


def is_percent_metric(metric: str, series: pd.Series) -> bool:
    """率类指标强制按百分比显示；其余按数值范围判断。"""
    if is_rate_metric(metric):
        return True
    return looks_like_ratio(series)


def normalize_rate_columns(df: pd.DataFrame) -> pd.DataFrame:
    """把「率类指标」统一归一为 0~1 的小数比例，方便统一按百分比展示。
    若某率列数值普遍 >=1.5（说明是 29.5 这种百分数写法），则除以 100。
    CPM/消耗等非率列不动。
    """
    df = df.copy()
    for c in df.columns:
        if not is_rate_metric(c) or not pd.api.types.is_numeric_dtype(df[c]):
            continue
        s = pd.to_numeric(df[c], errors="coerce").dropna()
        if len(s) and s.abs().max() >= 1.5:
            df[c] = pd.to_numeric(df[c], errors="coerce") / 100.0
    return df


def add_time_bucket(df: pd.DataFrame, date_col: str, granularity: str) -> pd.DataFrame:
    """给 df 增加 _bucket_key(用于排序) 和 _bucket(用于显示)。粒度：日/分自然周/分月。"""
    s = df[date_col]
    if granularity == "分自然周":
        # 自然周：以周一为起点
        key = (s - pd.to_timedelta(s.dt.weekday, unit="D")).dt.normalize().dt.date
        df = df.assign(_bucket_key=key, _bucket=key.map(lambda d: "W" + d.strftime("%m-%d")))
    elif granularity == "分月":
        key = s.dt.to_period("M")
        df = df.assign(_bucket_key=key, _bucket=key.astype(str))
    else:  # 日
        key = s.dt.normalize().dt.date
        df = df.assign(_bucket_key=key, _bucket=key.map(lambda d: d.strftime("%m-%d")))
    return df


# ============================================================
# 分组匹配
# ============================================================
def parse_groups(raw: list[dict]) -> list[dict]:
    groups: list[dict] = []
    for item in raw:
        name = (item.get("name") or "").strip()
        kw_text = (item.get("keywords") or "").strip()
        if not name or not kw_text:
            continue
        keywords = [k.strip() for k in kw_text.replace("，", ",").replace("、", ",").replace("\n", ",").split(",") if k.strip()]
        if keywords:
            groups.append({"name": name, "keywords": keywords})
    return groups


def assign_group(name_value, groups: list[dict]) -> str | None:
    if not isinstance(name_value, str):
        return None
    upper = name_value.upper()
    for g in groups:
        for kw in g["keywords"]:
            if kw and kw.upper() in upper:
                return g["name"]
    return None


# ============================================================
# 聚合
# ============================================================
def aggregate(series: pd.Series, method: str, weight: pd.Series | None) -> float:
    s = pd.to_numeric(series, errors="coerce")
    if method == "求和":
        return float(s.sum())
    if method == "消耗加权平均":
        if weight is not None:
            w = pd.to_numeric(weight, errors="coerce").fillna(0.0)
            mask = w > 0
            if mask.sum() > 0:
                return float((s[mask] * w[mask]).sum() / w[mask].sum())
        return float(s.mean())
    return float(s.mean())


# ============================================================
# 对比表构建 + 着色
# ============================================================
def build_comparison(
    grouped: dict[str, pd.DataFrame],
    metrics: list[str],
    rate_method: str,
    weight_col: str | None,
    pct_set: set[str],
    dir_map: dict[str, str],
) -> tuple[pd.DataFrame, list[str]]:
    group_names = list(grouped.keys())
    rows: list[dict] = []
    for metric in metrics:
        m_method = method_for_metric(metric, rate_method)
        row: dict[str, object] = {"指标": metric, "聚合": m_method}
        for g in group_names:
            row[g] = aggregate(grouped[g][metric], m_method, grouped[g][weight_col] if weight_col else None)
        if len(group_names) == 2:
            a, b = row[group_names[0]], row[group_names[1]]
            diff = a - b
            row["差值(A-B)"] = diff
            row["差异%"] = (diff / abs(b)) if b not in (0, None) and not pd.isna(b) else np.nan
        rows.append(row)
    comp = pd.DataFrame(rows).set_index("指标")
    return comp, group_names


def style_comparison(comp: pd.DataFrame, group_names: list[str], dir_map: dict[str, str], pct_set: set[str]) -> pd.io.formats.style.Styler:
    """对比表着色 + 按指标行决定是否百分比显示。
    注意：表格里「指标是行、分组是列」，所以是否百分比取决于行(指标)，不能按列格式化。
    这里保留数值用于着色判断，显示值按单元格所在指标行格式化为字符串。
    """
    numeric = comp.copy()

    def fmt_cell(metric: str, col: str, val) -> str:
        if pd.isna(val):
            return "—"
        if col == "聚合":
            return str(val)
        is_rate = is_rate_metric(metric)
        if col == "差异%":
            return f"{val:+.1%}"
        if col == "差值(A-B)":
            return f"{val:+.2%}" if is_rate else f"{val:+,.2f}"
        return f"{val:.2%}" if is_rate else f"{val:,.2f}"

    display = pd.DataFrame(
        {c: [fmt_cell(m, c, numeric.at[m, c]) for m in numeric.index] for c in numeric.columns},
        index=numeric.index,
    )

    def color_groups(row: pd.Series) -> list[str]:
        metric = row.name
        styles = [""] * len(row)
        cols = list(row.index)
        d = dir_map.get(metric, "high")
        if d == "neutral":
            return styles  # 中性指标（如消耗总额）不标高低
        vals = {g: numeric.at[metric, g] for g in group_names if g in row.index}
        valid = {g: v for g, v in vals.items() if pd.notna(v)}
        if valid:
            winner = max(valid, key=valid.get) if d == "high" else min(valid, key=valid.get)
            loser = min(valid, key=valid.get) if d == "high" else max(valid, key=valid.get)
            for g in group_names:
                if g not in row.index:
                    continue
                idx = cols.index(g)
                if g == winner:
                    styles[idx] = WIN_CSS
                elif g == loser and len(valid) > 1:
                    styles[idx] = LOSE_CSS
        if "差值(A-B)" in cols and len(group_names) == 2:
            a = numeric.at[metric, group_names[0]]
            b = numeric.at[metric, group_names[1]]
            if pd.notna(a) and pd.notna(b):
                d = dir_map.get(metric, "high")
                diff = a - b
                idx = cols.index("差值(A-B)")
                better = (diff > 0) if d == "high" else (diff < 0)
                styles[idx] = WIN_CSS if better else LOSE_CSS if diff != 0 else NEUTRAL_CSS
        return styles

    return display.style.apply(color_groups, axis=1)


# ============================================================
# ECharts 离线渲染
# ============================================================
@st.cache_data(show_spinner=False)
def _echarts_js() -> str:
    p = Path(__file__).resolve().parent / "assets" / "echarts.min.js"
    if not p.exists():
        return ""  # 缺失时退化为无图（不应发生，部署时随包带上）
    return p.read_text(encoding="utf-8")


def _series_unit(name: str) -> str:
    """根据系列名判断数值单位：成本/CPM/CPI 用 $，率/ROI 用 %，其余无单位。"""
    n = str(name).lower()
    if is_rate_metric(name):
        return "%"
    if any(k in n for k in ["消耗", "成本", "cost", "花费", "spend", "cpm", "cpi", "金额"]):
        return "$"
    return ""


def _units_from_option(opt: dict) -> dict:
    return {s["name"]: _series_unit(s["name"]) for s in opt.get("series", []) if s.get("name")}


@st.cache_data(show_spinner=False)
def _build_chart_html(opt1: dict, opt2: dict | None, height: int) -> str:
    js = _echarts_js()
    if not js:
        return ""
    half = height // 2
    units1 = json.dumps(_units_from_option(opt1), ensure_ascii=False)
    units2 = json.dumps(_units_from_option(opt2), ensure_ascii=False) if opt2 else "null"
    opt2_js = json.dumps(opt2) if opt2 else "null"
    c2_div = f'<div id="c2" style="width:100%;height:{half}px;margin-top:18px;"></div>' if opt2 else ""
    return f"""
    <script>{js}</script>
    <div id="c1" style="width:100%;height:{half}px;"></div>
    {c2_div}
    <script>
    // tooltip 按系列单位显示（率/ROI 带 %，成本/CPM 带 $）
    function _mkFmt(units){{
        return function(params){{
            if(!params) return '';
            var arr = (params.length!==undefined) ? params : [params];
            if(!arr.length) return '';
            var s = (arr[0].axisValueLabel!==undefined ? arr[0].axisValueLabel : '') + '';
            arr.forEach(function(p){{
                var u = (units && units[p.seriesName]!==undefined) ? units[p.seriesName] : '';
                var v = (p.value===null||p.value===undefined||p.value==='-'||isNaN(p.value)) ? '—' : p.value;
                s += '<br/>' + p.marker + p.seriesName + ': <b>' + v + u + '</b>';
            }});
            return s;
        }};
    }}
    var opt1 = {json.dumps(opt1)};
    opt1.tooltip = {{trigger:'axis', formatter:_mkFmt({units1})}};
    var c1 = echarts.init(document.getElementById('c1'));
    c1.setOption(opt1);
    var c2 = null;
    if({opt2_js} !== null){{
        var opt2 = {opt2_js};
        opt2.tooltip = {{trigger:'axis', formatter:_mkFmt({units2})}};
        c2 = echarts.init(document.getElementById('c2'));
        c2.setOption(opt2);
    }}
    function _resizeAll(){{ try{{c1.resize();}}catch(e){{}} if(c2){{try{{c2.resize();}}catch(e){{}}}} }}
    window.addEventListener('resize', _resizeAll);
    // 移动端首次渲染时容器宽度常未就绪，延时 + load + ResizeObserver 兜底重画
    window.addEventListener('load', _resizeAll);
    setTimeout(_resizeAll, 200);
    setTimeout(_resizeAll, 600);
    if(window.ResizeObserver){{
        var ro = new ResizeObserver(function(){{ _resizeAll(); }});
        ro.observe(document.getElementById('c1'));
        if(document.getElementById('c2')){{ ro.observe(document.getElementById('c2')); }}
    }}
    </script>
    """


CHART_PALETTE = ["#2563eb", "#f97316", "#10b981", "#a855f7", "#e11d48", "#0891b2"]


def _scaled(metric: str, val):
    """率类 ×100 用于百分比轴；其余原值。"""
    if val is None:
        return None
    return round(val * 100, 2) if is_rate_metric(metric) else round(val, 2)


def build_chart1_option(dates, group_names, bar_metric, bar_series, line_metric, line_series, granularity) -> dict:
    """图一：各分组 柱状指标(左轴) + 对比指标折线(右轴) 的趋势对比。柱/折线指标可自选。"""
    series = []
    legend = []
    bar_is_rate = is_rate_metric(bar_metric) if bar_metric and bar_metric != "（无）" else False
    line_is_rate = is_rate_metric(line_metric) if line_metric and line_metric != "（无）" else False
    for i, g in enumerate(group_names):
        c = CHART_PALETTE[i % len(CHART_PALETTE)]
        if bar_metric and bar_metric != "（无）":
            bar_name = f"{g} {bar_metric}"
            legend.append(bar_name)
            series.append({"name": bar_name, "type": "bar", "yAxisIndex": 0, "data": [_scaled(bar_metric, v) for v in bar_series[g]], "itemStyle": {"color": c}, "barMaxWidth": 28})
        if line_metric and line_metric != "（无）":
            line_name = f"{g} {line_metric}"
            legend.append(line_name)
            series.append({"name": line_name, "type": "line", "yAxisIndex": 1, "data": [_scaled(line_metric, v) for v in line_series[g]], "smooth": True, "symbol": "circle", "symbolSize": 5, "connectNulls": True, "itemStyle": {"color": c}, "lineStyle": {"width": 2, "type": "dashed"}})
    gran_zh = {"日": "每日", "分自然周": "每周", "分月": "每月"}.get(granularity, "")
    parts = []
    if bar_metric and bar_metric != "（无）":
        parts.append(f"{bar_metric}(柱)")
    if line_metric and line_metric != "（无）":
        parts.append(f"{line_metric}(折线)")
    title = f"图一：{gran_zh}{' + '.join(parts)} 分组趋势对比"
    left_name = (bar_metric or "数值") + ("(%)" if bar_is_rate else "")
    right_name = (line_metric or "对比指标") + ("(%)" if line_is_rate else "")
    return {
        "backgroundColor": "#ffffff",
        "title": {"text": title, "left": "center", "textStyle": {"fontSize": 14}},
        "tooltip": {"trigger": "axis"},
        "legend": {"data": legend, "top": 26},
        "grid": {"left": 64, "right": 70, "top": 72, "bottom": 56},
        "xAxis": {"type": "category", "data": dates, "axisLabel": {"rotate": 35, "fontSize": 10}},
        "yAxis": [
            {"type": "value", "name": left_name, "position": "left", "axisLabel": {"formatter": "{value}%" if bar_is_rate else "{value}"}},
            {"type": "value", "name": right_name, "position": "right", "axisLabel": {"formatter": "{value}%" if line_is_rate else "{value}"}, "splitLine": {"show": False}},
        ],
        "series": series,
    }


def build_chart2_option(group_names, bar_metrics, roi_values, roi_metric) -> dict:
    """图二：分组所选柱指标(柱) + 对比指标(折线)。bar_metrics: [(metric, [values per group])]。
    率类柱走左轴(%)，金额类柱(CPM/CPI)走第3轴($)，对比指标折线走右轴。
    """
    BAR_COLORS = {"点击率": "#60a5fa", "次日留存率": "#34d399", "25%完播率": "#fbbf24", "CPM": "#f472b6", "CPI": "#a78bfa"}
    series = []
    legend = []
    has_cost_bar = any((not is_rate_metric(m)) for m, _ in bar_metrics)
    cost_axis = 2 if has_cost_bar else 0
    for m, vals in bar_metrics:
        is_rate = is_rate_metric(m)
        legend.append(m)
        series.append({"name": m, "type": "bar", "yAxisIndex": 0 if is_rate else cost_axis, "data": [_scaled(m, v) for v in vals], "itemStyle": {"color": BAR_COLORS.get(m, "#9ca3af")}, "barMaxWidth": 36})
    if roi_values is not None:
        rname = roi_metric or "对比指标"
        legend.append(rname)
        series.append({"name": rname, "type": "line", "yAxisIndex": 1, "data": [_scaled(roi_metric, v) for v in roi_values], "symbol": "circle", "symbolSize": 7, "itemStyle": {"color": "#111827"}, "lineStyle": {"width": 2.5}})
    yAxis = [
        {"type": "value", "name": "率类(%)", "position": "left", "axisLabel": {"formatter": "{value}%"}},
        {"type": "value", "name": (roi_metric or "对比指标") + "(%)", "position": "right", "axisLabel": {"formatter": "{value}%"}, "splitLine": {"show": False}},
    ]
    grid_right = 64
    if has_cost_bar:
        yAxis.append({"type": "value", "name": "金额($)", "position": "right", "offset": 64, "axisLabel": {"formatter": "${value}"}, "splitLine": {"show": False}})
        grid_right = 130
    bar_txt = "、".join(m for m, _ in bar_metrics) or "（无柱指标）"
    return {
        "backgroundColor": "#ffffff",
        "title": {"text": f"图二：分组 {bar_txt}(柱) + {roi_metric or '对比指标'}(折线) 归因", "left": "center", "textStyle": {"fontSize": 14}},
        "tooltip": {"trigger": "axis", "axisPointer": {"type": "shadow"}},
        "legend": {"data": legend, "top": 26},
        "grid": {"left": 64, "right": grid_right, "top": 64, "bottom": 48},
        "xAxis": {"type": "category", "data": group_names},
        "yAxis": yAxis,
        "series": series,
    }


def render_charts(opt1: dict | None, opt2: dict | None) -> None:
    if opt1 is None and opt2 is None:
        return
    height = 0
    if opt1 is not None:
        height += 420
    if opt2 is not None:
        height += 440
    html_str = _build_chart_html(opt1 if opt1 is not None else {}, opt2, height)
    if html_str:
        st_html(html_str, height=height + 12)


# ============================================================
# 主流程
# ============================================================
def main() -> None:
    st.title("📊 广告测试对比看板（导入版）")
    st.caption("不连接 XMP：上传 Excel/CSV，按自定义关键词分组、自定义时间段做对比；带两张离线趋势/归因图。默认模拟数据演示。")

    with st.expander("🔒 数据安全 & 如何下载到本机使用（数据不出你的电脑）", expanded=False):
        st.markdown(
            "**这个看板不连接任何投放平台，也不联网**——连图表用的 ECharts 都是本地打包的，全程没有任何外发请求。"
        )
        st.markdown(
            "**数据生命周期：** 你上传的 Excel/CSV 只在「本次会话的内存」里处理——"
            "**不写磁盘、不上传云端，关闭页面即清除**，下次打开需重新上传。"
        )
        st.markdown("**想让数据绝对不出本机？把项目下载到本机运行即可（3 步）：**")
        st.code(
            "python3 -m venv .venv\n"
            "source .venv/bin/activate        # Windows: .venv\\Scripts\\activate\n"
            "pip install -r requirements.txt\n"
            "streamlit run app.py",
            language="bash",
        )
        st.markdown("打开 `http://localhost:8501`。**只要在本机运行，数据 100% 只留在你的电脑里。**")
        st.caption("⚠️ 反之：若部署到 Streamlit Community Cloud 等云服务器，数据会先经网络传到那台服务器、在其临时内存里处理（代码不写盘、不持久化，会话结束/容器重启即清）——但物理上毕竟经过了第三方服务器与传输链路，要做到数据绝对不出本机，请勿部署上云。")

    # ---------------- 1. 数据导入 ----------------
    with st.sidebar:
        st.header("1️⃣ 数据导入")
        st.caption("🔒 数据仅在本机内存处理：不上传云端、不保存、关闭即清除。")
        use_mock = st.toggle("使用内置模拟数据（演示）", value=True)
        uploaded = None
        if not use_mock:
            uploaded = st.file_uploader("上传 Excel / CSV", type=["xlsx", "xls", "csv"])

    if uploaded is not None:
        try:
            if uploaded.name.lower().endswith(".csv"):
                raw_df = pd.read_csv(uploaded)
            else:
                raw_df = pd.read_excel(uploaded)
        except Exception as e:
            st.error(f"读取文件失败：{e}")
            return
    else:
        raw_df = build_mock_dataframe()
        if not use_mock:
            st.info("请上传文件，或打开「使用内置模拟数据」。")
            return

    if raw_df.empty:
        st.warning("数据为空。")
        return

    all_cols = list(raw_df.columns)
    date_col_default = detect_date_column(raw_df)
    name_col_default = detect_name_column(raw_df)
    cost_col_default = detect_cost_column(raw_df)

    # ---------------- 2. 列设置 ----------------
    # 消耗/花费列改为自动识别（不再手动选，避免困惑）；它是加权平均的权重列
    real_cost_col = detect_cost_column(raw_df)
    with st.sidebar:
        st.header("2️⃣ 列设置")
        name_col = st.selectbox("广告系列名列（关键词匹配）", all_cols, index=all_cols.index(name_col_default) if name_col_default else 0)
        date_col = st.selectbox("日期列", ["（不按日期筛选）"] + all_cols, index=0 if not date_col_default else 1 + all_cols.index(date_col_default))
        st.caption(f"消耗/花费列（加权用，自动识别）：**{real_cost_col or '未识别'}**" + ("" if real_cost_col else "，未识别时率类指标改用算术平均"))

    real_date_col = None if date_col.startswith("（") else date_col

    if real_date_col:
        _total = len(raw_df)
        raw_df = coerce_date_column(raw_df, real_date_col)
        _bad = int(raw_df[real_date_col].isna().sum())
        if _total and _bad / _total > 0.3:
            st.warning(f"日期列「{real_date_col}」有 {_bad}/{_total} 行无法识别为日期已忽略。若格式特殊(如 日/月/年)，多数已自动兼容；仍失败可在表格里把日期改成标准格式。")
        raw_df = raw_df.dropna(subset=[real_date_col])

    # 率类列统一归一为 0~1（兼容 29.5 这种百分数写法）
    raw_df = normalize_rate_columns(raw_df)

    exclude = {name_col}
    if real_date_col:
        exclude.add(real_date_col)
    # 消耗列既是加权权重，也作为对比指标参与对比（默认第一行）
    metric_candidates = numeric_columns(raw_df, exclude)

    # ---------------- 必需列校验 ----------------
    # 这几列是对比的基础，必须存在（缺一不可）；其余指标按表格有什么算什么
    missing_required: list[str] = []
    if not detect_name_column(raw_df):
        missing_required.append("广告系列名/广告组名（用于关键词匹配，列名含 系列/campaign/广告组/计划 等）")
    if not real_cost_col:
        missing_required.append("消耗/Cost（列名需含 消耗/cost/花费/spend/费用）")
    if not detect_roi_d0_column(raw_df):
        missing_required.append("D0 ROI（列名需含 d0/0d/day0）")
    if not detect_roi_d7_column(raw_df):
        missing_required.append("D7 ROI（列名需含 d7/7d/day7）")
    if missing_required:
        st.error("⚠️ 缺少必需列，无法对比：\n\n- " + "\n- ".join(missing_required))
        st.info("这 4 类列是对比基础（广告系列名、消耗、D0 ROI、D7 ROI），必须要有。请检查表格列名——括号内为可自动识别的关键词；列名差太多可在「2️⃣ 列设置」手动指定广告系列名列。其余指标有什么都会自动带上。")
        return

    # ---------------- 3. 时间段 ----------------
    with st.sidebar:
        st.header("3️⃣ 时间段")
        start_d = end_d = None
        if real_date_col:
            date_min = raw_df[real_date_col].min().date()
            date_max = raw_df[real_date_col].max().date()
            try:
                drange = st.date_input("对比时间段", value=(date_min, date_max), min_value=date_min, max_value=date_max)
            except Exception:
                drange = (date_min, date_max)
            start_d, end_d = (drange[0], drange[1]) if isinstance(drange, tuple) and len(drange) == 2 else (date_min, date_max)
            if start_d > end_d:
                st.error("开始日期不能晚于结束日期。")
                return
        else:
            st.caption("未选日期列，将使用全部数据。")

    # ---------------- 4. 筛选（渠道 / 国家 / 其他） ----------------
    cat_cols = categorical_columns(raw_df, exclude)
    channel_col = detect_channel_column(raw_df)
    country_col = detect_country_column(raw_df)
    with st.sidebar:
        st.header("4️⃣ 筛选")
        # 广告系列筛选：可搜索、定向只纳入部分系列（如仅 素材方向1/2）
        campaign_uniq = sorted([str(v) for v in raw_df[name_col].dropna().unique()])
        campaign_vals = st.multiselect(
            f"广告系列（{name_col}，可搜索定向）", campaign_uniq, default=campaign_uniq,
            help="默认全部纳入。可在框里输入关键词（如“素材方向1”）只勾选你想分析的系列。"
        )
        channel_vals: list = []
        if channel_col:
            uniq = sorted([str(v) for v in raw_df[channel_col].dropna().unique()])
            channel_vals = st.multiselect(f"渠道（{channel_col}）", uniq, default=uniq)
        else:
            st.caption("未识别到渠道列（含「渠道/channel/media」等）。")
        country_vals: list = []
        if country_col:
            uniq = sorted([str(v) for v in raw_df[country_col].dropna().unique()])
            country_vals = st.multiselect(f"国家（{country_col}）", uniq, default=uniq)
        used = {c for c in [channel_col, country_col, name_col, real_date_col] if c}
        other_cats = [c for c in cat_cols if c not in used]
        filter_col = "（不筛选）"
        filter_vals: list = []
        if other_cats:
            filter_col = st.selectbox("其他列筛选（可选）", ["（不筛选）"] + other_cats)
            if not filter_col.startswith("（"):
                uniq = [v for v in raw_df[filter_col].dropna().unique().tolist()]
                filter_vals = st.multiselect(f"保留哪些 {filter_col}", uniq, default=uniq)
        st.header("5️⃣ 率类指标聚合")
        rate_choice = st.radio(
            "ROI / 点击率 / 留存 / 完播 / CPM 等",
            ["消耗加权平均（推荐）", "算术平均"],
            index=0,
            help="率类指标怎么汇总成一个数。\n· 消耗加权平均：按消耗加权，反映真实投放结构（推荐）。\n· 算术平均：每个系列等权平均。",
        )
        rate_method = "消耗加权平均" if rate_choice.startswith("消耗加权") else "算术平均"
        st.caption("体积类指标（消耗/展示/点击/安装）固定用「求和」，无需选择。")
        if rate_method == "消耗加权平均" and not real_cost_col:
            st.warning("加权平均需要先在「2️⃣ 列设置」里指定消耗列。")

    # ---------------- 对比分组定义 ----------------
    st.subheader("自定义对比分组")
    st.caption("为每组输入名称 + 关键词（逗号分隔）。系统按「广告系列名」是否包含关键词分组，匹配优先级从上到下。")

    if "group_count" not in st.session_state:
        st.session_state.group_count = 2
    cc1, cc2, cc3, cc4 = st.columns([1, 1, 1, 1])
    with cc1:
        if st.button("➕ 增加一组", use_container_width=True):
            st.session_state.group_count = min(st.session_state.group_count + 1, 6)
    with cc2:
        if st.button("➖ 减少一组", use_container_width=True):
            st.session_state.group_count = max(st.session_state.group_count - 1, 2)
    with cc3:
        if st.button("⚡ VO/AEO", use_container_width=True):
            st.session_state["_preset"] = "vo_aeo"
    with cc4:
        if st.button("⚡ 2.5/3.0", use_container_width=True):
            st.session_state["_preset"] = "25_30"

    preset = st.session_state.pop("_preset", None)
    default_groups = {
        "vo_aeo": [("VO 组", "VO"), ("AEO 组", "AEO_PURCHASE,AEO")],
        "25_30": [("UAC 2.5 组", "2.5,UAC2.5"), ("UAC 3.0 组", "3.0,UAC3.0")],
    }

    raw_groups: list[dict] = []
    for i in range(st.session_state.group_count):
        g_cols = st.columns([1, 3])
        d_name, d_kw = ("", "")
        if preset and i < len(default_groups[preset]):
            d_name, d_kw = default_groups[preset][i]
        with g_cols[0]:
            gname = st.text_input(f"组 {i+1} 名称", value=d_name, key=f"gname_{i}")
        with g_cols[1]:
            gkw = st.text_input(f"组 {i+1} 关键词（逗号分隔）", value=d_kw, key=f"gkw_{i}", placeholder="例如：VO  或  AEO_PURCHASE,AEO")
        raw_groups.append({"name": gname, "keywords": gkw})

    groups = parse_groups(raw_groups)

    # ---------------- 选择对比指标 ----------------
    st.subheader("选择对比指标")
    if not metric_candidates:
        st.warning("没有识别到数值指标列，请检查列设置。")
        return
    # 默认勾选：自动识别出的广告指标（消耗/CPI/ROI/CPM/点击率/留存/完播…）；
    # 展示量/点击量/安装量 与未识别列默认不勾，可手动加
    ordered_candidates = order_metrics(metric_candidates)
    default_chosen = [m for m in ordered_candidates if is_default_metric(m)] or ordered_candidates[:6]
    chosen = st.multiselect(
        "勾选要对比的指标（按语义自动排序：消耗→CPI→D0/D7/D30 ROI→CPM→点击率→留存→完播；展示/点击/安装默认不展示）",
        ordered_candidates, default=default_chosen,
    )
    chosen = order_metrics(chosen)

    # ---------------- 图表设置（轴/指标可自选） ----------------
    with st.expander("📈 图表设置（时间粒度 + 各轴指标自选）", expanded=False):
        st.caption("图一的时间粒度、柱/折线指标；图二要显示哪些柱，都可以在这里自己选。")
        granularity = st.radio("图一时间粒度（X 轴）", ["日", "分自然周", "分月"], horizontal=True, index=0, help="图一按 日/自然周(周一起)/月 汇总趋势。")
        num_opts = ["（无）"] + list(metric_candidates)
        # 柱状指标选项：含消耗（消耗被排除在 metric_candidates 外，这里补回，便于图一默认用消耗）
        bar_opts = order_metrics(list(metric_candidates) + ([real_cost_col] if real_cost_col else []))

        def _idx(options, val):
            return options.index(val) if val in options else 0

        roi_default = detect_roi_column(raw_df) or (chosen[0] if chosen else None)
        # 图一默认柱 = 消耗（自动识别）
        c1_bar_default = real_cost_col or (bar_opts[0] if bar_opts else None)
        # 图二默认柱：点击率/留存/完播（自动识别，存在才加）
        c2_default = [c for c in [detect_ctr_column(raw_df), detect_retention_column(raw_df), detect_completion_column(raw_df)] if c and c in bar_opts]

        s1 = st.columns(3)
        with s1[0]:
            chart_line_col = st.selectbox("对比指标 = 折线（图一右轴 / 图二折线，默认 D7 ROI）", num_opts, index=_idx(num_opts, roi_default), key="chart_line")
        with s1[1]:
            chart1_bar_col = st.selectbox("图一柱状指标（图一左轴，默认 消耗）", ["（无）"] + bar_opts, index=0 if not c1_bar_default else 1 + _idx(bar_opts, c1_bar_default), key="chart1_bar")
        with s1[2]:
            st.caption("图二柱状指标（可多选）↓")
        chart2_bar_cols = st.multiselect(
            "图二柱状指标（可多选，如想看 CPI 就加进来、不想看完播率就去掉）",
            bar_opts, default=c2_default, key="chart2_bars",
        )

    # ============================================================
    # 刷新门控：只有点「刷新对比」或首次/换数据时才重算
    # ============================================================
    if "result" not in st.session_state:
        st.session_state.result = None

    data_sig = int(pd.util.hash_pandas_object(raw_df, index=False).sum()) if len(raw_df) else 0
    current_sig = (
        data_sig,
        name_col,
        real_date_col,
        real_cost_col,
        str(start_d),
        str(end_d),
        name_col,
        tuple(campaign_vals),
        channel_col,
        tuple(channel_vals),
        country_col,
        tuple(country_vals),
        filter_col,
        tuple(filter_vals),
        json.dumps(groups, ensure_ascii=False),
        tuple(chosen),
        rate_method,
        granularity,
        chart_line_col,
        chart1_bar_col,
        tuple(chart2_bar_cols),
    )

    refresh_clicked = st.button("🔄 刷新对比", type="primary", use_container_width=False)
    last = st.session_state.result
    data_changed = (last is None) or (last.get("data_sig") != data_sig)
    must_compute = (last is None) or refresh_clicked or data_changed

    if must_compute:
        st.session_state.result = _compute(
            raw_df=raw_df,
            name_col=name_col,
            real_date_col=real_date_col,
            real_cost_col=real_cost_col,
            start_d=start_d,
            end_d=end_d,
            campaign_vals=campaign_vals,
            channel_col=channel_col,
            channel_vals=channel_vals,
            country_col=country_col,
            country_vals=country_vals,
            filter_col=filter_col,
            filter_vals=filter_vals,
            groups=groups,
            chosen=chosen,
            rate_method=rate_method,
            granularity=granularity,
            chart_line_col=chart_line_col,
            chart1_bar_col=chart1_bar_col,
            chart2_bar_cols=chart2_bar_cols,
            current_sig=current_sig,
            data_sig=data_sig,
        )
        if refresh_clicked:
            st.toast("已刷新对比 ✅")

    result = st.session_state.result
    stale = bool(result and result.get("sig") != current_sig)
    if stale:
        st.info("⚠️ 你修改了维度但还没点【刷新对比】，下方是上次结果。点按钮应用最新设置。")

    _render_result(result)


def _compute(
    raw_df, name_col, real_date_col, real_cost_col, start_d, end_d,
    campaign_vals, channel_col, channel_vals, country_col, country_vals, filter_col, filter_vals,
    groups, chosen, rate_method, granularity,
    chart_line_col, chart1_bar_col, chart2_bar_cols,
    current_sig, data_sig,
) -> dict:
    """执行一次完整的过滤 + 分组 + 对比 + 图表数据计算，结果存 session_state。"""
    # 过滤：日期 + 广告系列 + 渠道 + 国家 + 其他列
    mask = pd.Series([True] * len(raw_df), index=raw_df.index)
    if real_date_col and start_d and end_d:
        mask &= raw_df[real_date_col].dt.date.between(start_d, end_d)
    if campaign_vals:
        mask &= raw_df[name_col].astype(str).isin([str(v) for v in campaign_vals])
    if channel_col and channel_vals:
        mask &= raw_df[channel_col].astype(str).isin([str(v) for v in channel_vals])
    if country_col and country_vals:
        mask &= raw_df[country_col].astype(str).isin([str(v) for v in country_vals])
    if filter_col and not filter_col.startswith("（") and filter_vals:
        mask &= raw_df[filter_col].isin(filter_vals)
    work = raw_df[mask].copy()

    result: dict = {"sig": current_sig, "data_sig": data_sig, "work": work, "chosen": chosen, "rate_method": rate_method,
                    "name_col": name_col, "real_date_col": real_date_col, "real_cost_col": real_cost_col,
                    "groups_valid": len(groups) >= 2 and len(chosen) > 0}

    if not (len(groups) >= 2 and len(chosen) > 0):
        result["grouped"] = {}
        result["chart1"] = None
        result["chart2"] = None
        return result

    # 分组
    work["_组"] = work[name_col].apply(lambda v: assign_group(v, groups))
    matched = work[work["_组"].notna()].copy()
    grouped: dict[str, pd.DataFrame] = {}
    for g in groups:
        sub = matched[matched["_组"] == g["name"]]
        if not sub.empty:
            grouped[g["name"]] = sub

    pct_set = {m for m in chosen if is_percent_metric(m, work[m])}
    dir_map = {m: infer_direction(m) for m in chosen}
    comp, gnames = build_comparison(grouped, chosen, rate_method, real_cost_col, pct_set, dir_map)

    result.update({"grouped": grouped, "matched": matched, "unassigned": int((work["_组"].isna()).sum()),
                   "comp": comp, "gnames": gnames, "pct_set": pct_set, "dir_map": dir_map})

    def _agg(df_: pd.DataFrame, col: str) -> float:
        return aggregate(df_[col], method_for_metric(col, rate_method), df_[real_cost_col] if real_cost_col else None)

    # ----- 图一 + 各分组趋势明细表（按时间粒度汇总）-----
    chart1 = None
    group_tables: dict[str, pd.DataFrame] = {}
    if real_date_col and grouped:
        gnames1 = list(grouped.keys())
        bucketed = {g: add_time_bucket(grouped[g].copy(), real_date_col, granularity) for g in gnames1}
        all_keys = sorted(set().union(*[set(bucketed[g]["_bucket_key"]) for g in gnames1]))
        key_label: dict = {}
        for g in gnames1:
            for k, lab in zip(bucketed[g]["_bucket_key"], bucketed[g]["_bucket"]):
                key_label[k] = lab
        dates = [key_label[k] for k in all_keys]
        bar1_series: dict[str, list] = {g: [] for g in gnames1}
        line1_series: dict[str, list] = {g: [] for g in gnames1}
        # 明细表展示的列：消耗(若有) + 对比指标 + 图二所选柱指标
        table_metric_cols: list[str] = []
        if real_cost_col and real_cost_col not in table_metric_cols:
            table_metric_cols.append(real_cost_col)
        for c in [chart_line_col] + list(chart2_bar_cols):
            if c and c != "（无）" and c not in table_metric_cols:
                table_metric_cols.append(c)
        table_rows: dict[str, list] = {g: [] for g in gnames1}
        for k in all_keys:
            label = key_label[k]
            for g in gnames1:
                sub = bucketed[g][bucketed[g]["_bucket_key"] == k]
                if sub.empty:
                    bar1_series[g].append(0 if chart1_bar_col != "（无）" else None)
                    line1_series[g].append(None)
                    row = {"对比时间": label}
                    for c in table_metric_cols:
                        row[c] = None
                else:
                    if chart1_bar_col != "（无）":
                        bar1_series[g].append(_agg(sub, chart1_bar_col))
                    else:
                        bar1_series[g].append(None)
                    line1_series[g].append(_agg(sub, chart_line_col) if chart_line_col != "（无）" else None)
                    row = {"对比时间": label}
                    for c in table_metric_cols:
                        row[c] = round(_agg(sub, c), 4)
                    table_rows[g].append(row)
        # 图一（柱指标 + 折线指标至少一个有效）
        if chart1_bar_col != "（无）" or chart_line_col != "（无）":
            chart1 = build_chart1_option(
                dates, gnames1,
                bar_metric=chart1_bar_col, bar_series=bar1_series,
                line_metric=chart_line_col, line_series=line1_series,
                granularity=granularity,
            )
        group_tables = {g: pd.DataFrame(table_rows[g]) for g in gnames1}
    result["chart1"] = chart1
    result["group_tables"] = group_tables

    # ----- 图二：分组所选柱指标(柱) + 对比指标(折线) -----
    chart2 = None
    if grouped:
        gnames2 = list(grouped.keys())
        bar_list = [(m, [_agg(grouped[g], m) for g in gnames2]) for m in chart2_bar_cols if m and m != "（无）"]
        roi2 = [_agg(grouped[g], chart_line_col) for g in gnames2] if chart_line_col != "（无）" else None
        if bar_list or roi2:
            chart2 = build_chart2_option(gnames2, bar_list, roi2, chart_line_col if chart_line_col != "（无）" else None)
    result["chart2"] = chart2

    return result


def _render_result(result: dict) -> None:
    if not result:
        return
    chosen = result["chosen"]
    name_col = result["name_col"]
    real_cost_col = result["real_cost_col"]
    real_date_col = result["real_date_col"]

    if not result.get("groups_valid"):
        st.info("请至少完整填写 2 组对比（名称+关键词）并勾选至少 1 个指标后，点【刷新对比】。")
        _render_data_preview(result)
        return

    grouped: dict[str, pd.DataFrame] = result["grouped"]
    if not grouped:
        st.warning("没有任何系列匹配到你输入的关键词，请检查关键词或系列名列。")
        _render_data_preview(result)
        return

    comp = result["comp"]
    gnames = result["gnames"]
    pct_set = result["pct_set"]
    dir_map = result["dir_map"]

    # 概览
    st.subheader("对比结果")
    # 顶部醒目显示本次对比覆盖的时间段；消耗等信息都在下方对比表第一行
    series_total = result["matched"][name_col].nunique()
    unassigned = result.get("unassigned", 0)
    cap_parts = []
    if real_date_col and not result["work"].empty:
        dmin = result["work"][real_date_col].min().date()
        dmax = result["work"][real_date_col].max().date()
        cap_parts.append(f"🕒 对比时间段：{dmin} ~ {dmax}")
    cap_parts.append(f"对比组：{' vs '.join(gnames)}")
    cap_parts.append(f"纳入系列：{series_total} 个")
    if unassigned:
        cap_parts.append(f"未匹配：{unassigned} 个")
    st.caption("　｜　".join(cap_parts))

    # 对比表（消耗为第一行）
    st.dataframe(style_comparison(comp, gnames, dir_map, pct_set), use_container_width=True)

    if pct_set:
        st.caption(f"百分比显示：{', '.join(sorted(pct_set))}")
    _dir_zh = {"low": "越小越好", "high": "越大越好", "neutral": "中性(不评高低)"}
    st.caption("｜".join(f"{m} → {_dir_zh.get(dir_map[m], '越大越好')}" for m in chosen))

    # 谁赢小结
    if len(gnames) == 2:
        a, b = gnames
        wins = {a: 0, b: 0}
        for m in chosen:
            d = dir_map.get(m, "high")
            if d == "neutral":
                continue
            va, vb = comp.loc[m, a], comp.loc[m, b]
            if pd.isna(va) or pd.isna(vb):
                continue
            wins[a if (va > vb if d == "high" else va < vb) else b] += 1
        if wins[a] or wins[b]:
            st.success(f"领先统计：**{a}** 领先 {wins[a]} 项 ｜ **{b}** 领先 {wins[b]} 项")

    # 图表
    st.subheader("📈 趋势 / 归因图表")
    st.caption("💡 建议在**电脑**上查看图表；手机端因屏幕/渲染限制，图表有时显示不出来（其他表格、筛选、设置手机都能正常用）。")
    if result.get("chart1") is None and result.get("chart2") is None:
        st.caption("图表需要：日期列 + 消耗列 + ROI列（图一）；至少一个中间指标列或ROI列（图二）。可在上方「图表指标映射」配置。")
    else:
        render_charts(result.get("chart1"), result.get("chart2"))

    # 分组趋势明细表（每个关键词组一张表，最左列为对比时间）
    gt: dict = result.get("group_tables") or {}
    gt = {g: df for g, df in gt.items() if not df.empty}
    if gt:
        st.subheader("📋 各分组趋势明细表（按所选时间粒度，每组一张）")
        st.caption("最左「对比时间」列为该时段；消耗为求和，其余为所选聚合方式；除 CPM 外，所有率/ROI 均按百分比显示。")
        gcols = st.columns(len(gt))
        for i, (g, df) in enumerate(gt.items()):
            with gcols[i]:
                st.markdown(f"**{g}**（{len(df)} 个时段）")
                disp = df.copy()
                fmt: dict[str, str] = {}
                for c in disp.columns:
                    if c == "对比时间":
                        continue
                    fmt[c] = "{:.2%}" if is_rate_metric(c) else "{:,.2f}"
                st.dataframe(disp.style.format(fmt, na_rep="—"), use_container_width=True, hide_index=True)

    # 分组明细
    st.subheader("分组明细（命中的广告系列）")
    detail_cols = [name_col]
    if real_date_col:
        detail_cols.append(real_date_col)
    detail_cols += [c for c in chosen]
    for gname, gdf in grouped.items():
        with st.expander(f"{gname}（{gdf[name_col].nunique()} 个系列 / {len(gdf)} 行）"):
            show_cols = [c for c in detail_cols if c in gdf.columns]
            detail = gdf[show_cols].copy()
            if real_date_col in detail.columns:
                detail = detail.sort_values(real_date_col, ascending=False)
            fmt_map = {c: ("{:.2%}" if c in pct_set else "{:,.2f}") for c in chosen if c in detail.columns}
            st.dataframe(detail.style.format(fmt_map, na_rep="—") if fmt_map else detail, use_container_width=True, hide_index=True)

    st.markdown("---")
    _render_data_preview(result)
    _render_calc_help(result)


def _render_calc_help(result: dict) -> None:
    """页面底部：加权/聚合计算说明。"""
    cost = result.get("real_cost_col")
    method = result.get("rate_method", "消耗加权平均")
    with st.expander("📖 加权与聚合计算说明（多个日期/系列怎么合并）"):
        st.markdown(f"**当前聚合方式（率类指标）：** `{method}`　｜　**加权列：** `{cost or '未识别'}`")
        st.markdown(
            """
数据在所选时间段内可能跨**多个日期、多个系列**，按下述规则合并成对比表里的一个数：

**1. 体积类指标（消耗 / 展示量 / 点击量 / 安装数）→ 直接求和**
> 例：某组在 5 天的花费分别是 100, 200, 150, 80, 120 → 该组消耗 = **650**

**2. 率类指标（ROI / 点击率 / 留存 / 完播 等）→ 按所选聚合方式**

- **消耗加权平均（推荐）**：`Σ(指标 × 消耗) ÷ Σ消耗`，花费多的日期/系列权重更大，更接近真实投放结构。
  > 例：第1天 ROI=10%、消耗=100；第2天 ROI=30%、消耗=400
  > → 加权 ROI = (10%×100 + 30%×400) ÷ (100+400) = **26%**（而非简单的 20%）

- **算术平均**：`Σ指标 ÷ 行数`，每行（每个日期/系列）等权。
  > 同例 → (10% + 30%) ÷ 2 = **20%**

**3. 图表的时间粒度（日 / 自然周 / 月）**
先按所选粒度把数据分桶，再在**每个桶内**用上述规则合并。
> 例：选「分自然周」时，先把每天数据归到所在周，每周得到一个「周消耗（求和）」和「周 ROI（加权）」，再画成趋势。

**4. 分组**
按「广告系列名」是否包含你输入的关键词，把系列分到各组；组内多系列、多日期的数据按上述 1/2 规则合并。各组之间用**同一套规则**，保证可比。
            """
        )


def _render_data_preview(result: dict) -> None:
    work: pd.DataFrame = result["work"]
    show = work[[c for c in work.columns if not str(c).startswith("_")]]
    with st.expander("当前参与计算的数据预览"):
        st.caption(f"共 {len(work)} 行；系列名列：{result['name_col']}；日期列：{result['real_date_col'] or '未选'}")
        st.dataframe(show.head(50), use_container_width=True, hide_index=True)


if __name__ == "__main__":
    main()
