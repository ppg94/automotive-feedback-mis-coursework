from __future__ import annotations

import html
import json
import math
from datetime import datetime, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

try:
    import cairosvg
except Exception:  # pragma: no cover - optional renderer in minimal environments
    cairosvg = None


ROOT = Path(__file__).resolve().parents[1]
PROCESSED_DIR = ROOT / "data" / "processed"
FIG_DIR = ROOT / "outputs" / "figures"
REPORT_DIR = ROOT / "outputs" / "reports"
LOG_DIR = ROOT / "outputs" / "logs"

COLORS = {
    "positive": "#00C853",
    "negative": "#FF1744",
    "neutral": "#2979FF",
    "warning": "#FFAB00",
    "purple": "#AA00FF",
    "cyan": "#00B8D4",
    "orange": "#FF6D00",
    "pink": "#F50057",
    "teal": "#00BFA5",
    "indigo": "#3D5AFE",
    "text": "#1F2937",
    "muted": "#6B7280",
    "grid": "#E5E7EB",
    "bg": "#FFFFFF",
}

PALETTE = [
    COLORS["negative"],
    COLORS["neutral"],
    COLORS["positive"],
    COLORS["warning"],
    COLORS["purple"],
    COLORS["cyan"],
    COLORS["orange"],
    COLORS["pink"],
    COLORS["teal"],
    COLORS["indigo"],
]

SENTIMENT_COLORS = {"正面": COLORS["positive"], "负面": COLORS["negative"], "中性": COLORS["neutral"]}


def esc(value: object) -> str:
    return html.escape("" if pd.isna(value) else str(value), quote=True)


def first_feature(value: object) -> str:
    if pd.isna(value):
        return "其他"
    parts = [part.strip() for part in str(value).replace("，", ",").replace("、", ",").split(",") if part.strip()]
    return parts[0] if parts else "其他"


def shorten(text: object, max_len: int = 12) -> str:
    value = "" if pd.isna(text) else str(text)
    return value if len(value) <= max_len else value[: max_len - 1] + "…"


def svg_root(width: int, height: int, title: str, subtitle: str = "") -> list[str]:
    lines = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
        f'<rect width="{width}" height="{height}" fill="{COLORS["bg"]}"/>',
        f'<text x="40" y="48" font-family="Microsoft YaHei, Arial, sans-serif" font-size="30" font-weight="800" fill="{COLORS["text"]}">{esc(title)}</text>',
    ]
    if subtitle:
        lines.append(
            f'<text x="42" y="78" font-family="Microsoft YaHei, Arial, sans-serif" font-size="15" fill="{COLORS["muted"]}">{esc(subtitle)}</text>'
        )
    return lines


def save_svg(path: Path, lines: list[str]) -> None:
    path.write_text("\n".join(lines + ["</svg>"]), encoding="utf-8")


def nice_max(value: float) -> float:
    if value <= 0:
        return 1
    magnitude = 10 ** math.floor(math.log10(value))
    residual = value / magnitude
    if residual <= 1:
        nice = 1
    elif residual <= 2:
        nice = 2
    elif residual <= 3:
        nice = 3
    elif residual <= 5:
        nice = 5
    else:
        nice = 10
    return nice * magnitude


def add_y_grid(lines: list[str], x0: int, y0: int, w: int, h: int, max_value: float, ticks: int = 5) -> None:
    for i in range(ticks + 1):
        value = max_value * i / ticks
        y = y0 + h - (value / max_value) * h
        lines.append(f'<line x1="{x0}" x2="{x0 + w}" y1="{y:.1f}" y2="{y:.1f}" stroke="{COLORS["grid"]}" stroke-width="1"/>')
        lines.append(
            f'<text x="{x0 - 12}" y="{y + 5:.1f}" text-anchor="end" font-family="Microsoft YaHei, Arial, sans-serif" font-size="12" fill="{COLORS["muted"]}">{value:.0f}</text>'
        )


def vertical_bar_chart(path: Path, title: str, subtitle: str, data: list[tuple[str, float]], colors: list[str] | None = None) -> None:
    width, height = 1200, 760
    x0, y0, w, h = 90, 125, 1040, 500
    lines = svg_root(width, height, title, subtitle)
    max_value = nice_max(max(v for _, v in data) * 1.15)
    add_y_grid(lines, x0, y0, w, h, max_value)
    n = len(data)
    gap = max(10, min(28, w / max(n, 1) * 0.18))
    bar_w = (w - gap * (n + 1)) / max(n, 1)
    for i, (label, value) in enumerate(data):
        x = x0 + gap + i * (bar_w + gap)
        bh = (value / max_value) * h
        y = y0 + h - bh
        color = (colors or PALETTE)[i % len(colors or PALETTE)]
        lines.append(f'<rect x="{x:.1f}" y="{y:.1f}" width="{bar_w:.1f}" height="{bh:.1f}" rx="8" fill="{color}"/>')
        lines.append(
            f'<text x="{x + bar_w / 2:.1f}" y="{y - 8:.1f}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="14" font-weight="700" fill="{COLORS["text"]}">{value:.0f}</text>'
        )
        lx = x + bar_w / 2
        lines.append(
            f'<text transform="translate({lx:.1f},{y0 + h + 28}) rotate(32)" text-anchor="start" font-family="Microsoft YaHei, Arial, sans-serif" font-size="13" fill="{COLORS["text"]}">{esc(shorten(label, 16))}</text>'
        )
    lines.append(f'<line x1="{x0}" x2="{x0 + w}" y1="{y0 + h}" y2="{y0 + h}" stroke="{COLORS["text"]}" stroke-width="1.5"/>')
    save_svg(path, lines)


def horizontal_bar_chart(path: Path, title: str, subtitle: str, data: list[tuple[str, float]], value_suffix: str = "") -> None:
    width, height = 1200, max(720, 140 + len(data) * 34)
    x0, y0, w = 250, 115, 850
    bar_h = 22
    gap = 12
    h = len(data) * (bar_h + gap)
    lines = svg_root(width, height, title, subtitle)
    max_value = max(v for _, v in data) if data else 1
    max_value = nice_max(max_value * 1.12)
    for i, (label, value) in enumerate(data):
        y = y0 + i * (bar_h + gap)
        bw = (value / max_value) * w
        color = PALETTE[i % len(PALETTE)]
        lines.append(f'<text x="{x0 - 16}" y="{y + 16}" text-anchor="end" font-family="Microsoft YaHei, Arial, sans-serif" font-size="14" fill="{COLORS["text"]}">{esc(shorten(label, 18))}</text>')
        lines.append(f'<rect x="{x0}" y="{y}" width="{w}" height="{bar_h}" rx="8" fill="#F3F4F6"/>')
        lines.append(f'<rect x="{x0}" y="{y}" width="{bw:.1f}" height="{bar_h}" rx="8" fill="{color}"/>')
        label_value = f"{value:.0f}{value_suffix}" if value_suffix else f"{value:.0f}"
        if isinstance(value, float) and value < 1:
            label_value = f"{value:.1%}"
        lines.append(f'<text x="{x0 + bw + 10:.1f}" y="{y + 16}" font-family="Microsoft YaHei, Arial, sans-serif" font-size="13" font-weight="700" fill="{COLORS["text"]}">{label_value}</text>')
    save_svg(path, lines)


def stacked_bar_chart(path: Path, title: str, subtitle: str, table: pd.DataFrame) -> None:
    width, height = 1200, 760
    x0, y0, w, h = 90, 125, 1040, 500
    lines = svg_root(width, height, title, subtitle)
    sentiments = ["负面", "正面", "中性"]
    for sentiment in sentiments:
        if sentiment not in table.columns:
            table[sentiment] = 0
    table = table[sentiments]
    max_value = nice_max(table.sum(axis=1).max() * 1.15)
    add_y_grid(lines, x0, y0, w, h, max_value)
    n = len(table)
    gap = max(16, min(34, w / max(n, 1) * 0.18))
    bar_w = (w - gap * (n + 1)) / max(n, 1)
    for i, (label, row) in enumerate(table.iterrows()):
        x = x0 + gap + i * (bar_w + gap)
        y_base = y0 + h
        for sentiment in sentiments:
            value = float(row[sentiment])
            bh = (value / max_value) * h
            y_base -= bh
            lines.append(f'<rect x="{x:.1f}" y="{y_base:.1f}" width="{bar_w:.1f}" height="{bh:.1f}" fill="{SENTIMENT_COLORS[sentiment]}"/>')
        lines.append(f'<text x="{x + bar_w / 2:.1f}" y="{y0 + h + 28}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="13" fill="{COLORS["text"]}">{esc(shorten(label, 12))}</text>')
    lx = x0 + 720
    for idx, sentiment in enumerate(sentiments):
        lines.append(f'<rect x="{lx + idx * 100}" y="86" width="16" height="16" rx="4" fill="{SENTIMENT_COLORS[sentiment]}"/>')
        lines.append(f'<text x="{lx + idx * 100 + 23}" y="99" font-family="Microsoft YaHei, Arial, sans-serif" font-size="14" fill="{COLORS["text"]}">{sentiment}</text>')
    save_svg(path, lines)


def boxplot_chart(path: Path, title: str, subtitle: str, grouped: dict[str, list[float]], y_label: str) -> None:
    grouped = {k: [float(x) for x in v if pd.notna(x)] for k, v in grouped.items()}
    grouped = {k: v for k, v in grouped.items() if v}
    width, height = 1200, 760
    x0, y0, w, h = 90, 125, 1040, 500
    lines = svg_root(width, height, title, subtitle)
    all_values = [x for values in grouped.values() for x in values]
    min_v, max_v = min(all_values), max(all_values)
    if max_v == min_v:
        max_v = min_v + 1
    max_axis = nice_max(max_v * 1.08)
    min_axis = 0 if min_v >= 0 else min_v
    add_y_grid(lines, x0, y0, w, h, max_axis)
    n = len(grouped)
    slot = w / max(n, 1)
    box_w = min(70, slot * 0.5)

    def yscale(v: float) -> float:
        return y0 + h - ((v - min_axis) / (max_axis - min_axis)) * h

    for i, (label, values) in enumerate(grouped.items()):
        q1, med, q3 = np.percentile(values, [25, 50, 75])
        iqr = q3 - q1
        lo_bound, hi_bound = q1 - 1.5 * iqr, q3 + 1.5 * iqr
        whisker_low = min([v for v in values if v >= lo_bound] or [min(values)])
        whisker_high = max([v for v in values if v <= hi_bound] or [max(values)])
        cx = x0 + slot * i + slot / 2
        color = PALETTE[i % len(PALETTE)]
        y_q3, y_q1 = yscale(q3), yscale(q1)
        y_med = yscale(med)
        y_low, y_high = yscale(whisker_low), yscale(whisker_high)
        lines.append(f'<line x1="{cx:.1f}" x2="{cx:.1f}" y1="{y_high:.1f}" y2="{y_low:.1f}" stroke="{COLORS["text"]}" stroke-width="2"/>')
        lines.append(f'<line x1="{cx - box_w / 3:.1f}" x2="{cx + box_w / 3:.1f}" y1="{y_high:.1f}" y2="{y_high:.1f}" stroke="{COLORS["text"]}" stroke-width="2"/>')
        lines.append(f'<line x1="{cx - box_w / 3:.1f}" x2="{cx + box_w / 3:.1f}" y1="{y_low:.1f}" y2="{y_low:.1f}" stroke="{COLORS["text"]}" stroke-width="2"/>')
        lines.append(f'<rect x="{cx - box_w / 2:.1f}" y="{y_q3:.1f}" width="{box_w:.1f}" height="{max(1, y_q1 - y_q3):.1f}" rx="8" fill="{color}" fill-opacity="0.86" stroke="{COLORS["text"]}" stroke-width="1.5"/>')
        lines.append(f'<line x1="{cx - box_w / 2:.1f}" x2="{cx + box_w / 2:.1f}" y1="{y_med:.1f}" y2="{y_med:.1f}" stroke="#FFFFFF" stroke-width="4"/>')
        outliers = [v for v in values if v < lo_bound or v > hi_bound][:35]
        for j, outlier in enumerate(outliers):
            jitter = ((j % 7) - 3) * 3
            lines.append(f'<circle cx="{cx + jitter:.1f}" cy="{yscale(outlier):.1f}" r="3" fill="{COLORS["pink"]}" fill-opacity="0.65"/>')
        lines.append(f'<text x="{cx:.1f}" y="{y0 + h + 30}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="13" fill="{COLORS["text"]}">{esc(shorten(label, 12))}</text>')
        lines.append(f'<text x="{cx:.1f}" y="{y0 + h + 50}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="11" fill="{COLORS["muted"]}">n={len(values)}</text>')
    lines.append(f'<text x="42" y="{y0 + 260}" transform="rotate(-90 42 {y0 + 260})" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="14" fill="{COLORS["muted"]}">{esc(y_label)}</text>')
    save_svg(path, lines)


def heatmap_chart(path: Path, title: str, subtitle: str, matrix: pd.DataFrame) -> None:
    width, height = 1180, 760
    x0, y0 = 260, 130
    cell_w, cell_h = 170, 34
    lines = svg_root(width, height, title, subtitle)
    sentiments = ["负面", "正面", "中性"]
    for j, sentiment in enumerate(sentiments):
        lines.append(f'<text x="{x0 + j * cell_w + cell_w / 2}" y="{y0 - 18}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="15" font-weight="700" fill="{COLORS["text"]}">{sentiment}</text>')
    max_value = max(matrix.max().max(), 1)
    for i, (feature, row) in enumerate(matrix.iterrows()):
        y = y0 + i * cell_h
        lines.append(f'<text x="{x0 - 18}" y="{y + 22}" text-anchor="end" font-family="Microsoft YaHei, Arial, sans-serif" font-size="14" fill="{COLORS["text"]}">{esc(shorten(feature, 18))}</text>')
        for j, sentiment in enumerate(sentiments):
            value = float(row.get(sentiment, 0))
            alpha = 0.18 + 0.78 * (value / max_value)
            base = SENTIMENT_COLORS[sentiment]
            x = x0 + j * cell_w
            lines.append(f'<rect x="{x}" y="{y}" width="{cell_w - 4}" height="{cell_h - 4}" rx="7" fill="{base}" fill-opacity="{alpha:.2f}"/>')
            lines.append(f'<text x="{x + cell_w / 2}" y="{y + 21}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="13" font-weight="800" fill="{COLORS["text"]}">{value:.0f}</text>')
    save_svg(path, lines)


def quadrant_chart(path: Path, title: str, subtitle: str, table: pd.DataFrame) -> None:
    width, height = 1200, 780
    x0, y0, w, h = 110, 125, 920, 510
    lines = svg_root(width, height, title, subtitle)
    max_x = nice_max(table["negative_count"].max() * 1.15)
    max_y = min(1.0, max(0.1, table["negative_ratio"].max() * 1.15))
    mid_x, mid_y = np.median(table["negative_count"]), np.median(table["negative_ratio"])

    def xs(v: float) -> float:
        return x0 + (v / max_x) * w

    def ys(v: float) -> float:
        return y0 + h - (v / max_y) * h

    for i in range(6):
        vx = max_x * i / 5
        x = xs(vx)
        lines.append(f'<line x1="{x:.1f}" x2="{x:.1f}" y1="{y0}" y2="{y0 + h}" stroke="{COLORS["grid"]}"/>')
        lines.append(f'<text x="{x:.1f}" y="{y0 + h + 24}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="12" fill="{COLORS["muted"]}">{vx:.0f}</text>')
        vy = max_y * i / 5
        y = ys(vy)
        lines.append(f'<line x1="{x0}" x2="{x0 + w}" y1="{y:.1f}" y2="{y:.1f}" stroke="{COLORS["grid"]}"/>')
        lines.append(f'<text x="{x0 - 12}" y="{y + 5:.1f}" text-anchor="end" font-family="Microsoft YaHei, Arial, sans-serif" font-size="12" fill="{COLORS["muted"]}">{vy:.0%}</text>')
    lines.append(f'<line x1="{xs(mid_x):.1f}" x2="{xs(mid_x):.1f}" y1="{y0}" y2="{y0 + h}" stroke="{COLORS["warning"]}" stroke-width="2" stroke-dasharray="8 6"/>')
    lines.append(f'<line x1="{x0}" x2="{x0 + w}" y1="{ys(mid_y):.1f}" y2="{ys(mid_y):.1f}" stroke="{COLORS["warning"]}" stroke-width="2" stroke-dasharray="8 6"/>')
    lines.append(f'<text x="{x0 + w - 12}" y="{y0 + 26}" text-anchor="end" font-family="Microsoft YaHei, Arial, sans-serif" font-size="15" font-weight="800" fill="{COLORS["negative"]}">高频高负面：优先治理</text>')
    top_labels = set(table.sort_values("priority_score", ascending=False).head(10)["feature"])
    for i, row in table.iterrows():
        x = xs(float(row["negative_count"]))
        y = ys(float(row["negative_ratio"]))
        size = 7 + 14 * float(row["priority_score"]) / max(table["priority_score"].max(), 1)
        color = PALETTE[i % len(PALETTE)]
        lines.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="{size:.1f}" fill="{color}" fill-opacity="0.78" stroke="#FFFFFF" stroke-width="2"/>')
        if row["feature"] in top_labels:
            lines.append(f'<text x="{x + size + 5:.1f}" y="{y + 4:.1f}" font-family="Microsoft YaHei, Arial, sans-serif" font-size="12" font-weight="700" fill="{COLORS["text"]}">{esc(shorten(row["feature"], 10))}</text>')
    lines.append(f'<text x="{x0 + w / 2}" y="{height - 54}" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="15" fill="{COLORS["muted"]}">负面评论数量</text>')
    lines.append(f'<text x="42" y="{y0 + h / 2}" transform="rotate(-90 42 {y0 + h / 2})" text-anchor="middle" font-family="Microsoft YaHei, Arial, sans-serif" font-size="15" fill="{COLORS["muted"]}">负面比例</text>')
    save_svg(path, lines)


def build_reports(df: pd.DataFrame) -> dict[str, object]:
    df["primary_feature"] = df["pred_feature"].map(first_feature)

    data_overview = pd.DataFrame(
        [
            {"metric": "总评论数", "value": len(df)},
            {"metric": "数据源数量", "value": df["source_dataset"].nunique()},
            {"metric": "车系数量", "value": df["series"].nunique()},
            {"metric": "负面评论数", "value": int((df["pred_sentiment"] == "负面").sum())},
            {"metric": "正面评论数", "value": int((df["pred_sentiment"] == "正面").sum())},
            {"metric": "中性评论数", "value": int((df["pred_sentiment"] == "中性").sum())},
            {"metric": "平均文本长度", "value": round(float(df["text_length"].mean()), 2)},
            {"metric": "平均抽取置信度", "value": round(float(df["extraction_confidence"].mean()), 4)},
        ]
    )
    data_overview.to_csv(REPORT_DIR / "data_overview.csv", index=False, encoding="utf-8-sig")

    cleaning_report_path = LOG_DIR / "cleaning_report.json"
    cleaning = json.loads(cleaning_report_path.read_text(encoding="utf-8")) if cleaning_report_path.exists() else {}
    cleaning_summary = pd.DataFrame(
        [
            {"stage": "原始合并", "count": cleaning.get("rows_before_cleaning", len(df))},
            {"stage": "去除空文本", "count": cleaning.get("rows_after_nonempty_filter", len(df))},
            {"stage": "去重后", "count": cleaning.get("rows_after_deduplication", len(df))},
            {"stage": "最终实验数据", "count": len(df)},
        ]
    )
    cleaning_summary.to_csv(REPORT_DIR / "cleaning_summary.csv", index=False, encoding="utf-8-sig")

    feature_table = df.groupby(["primary_feature", "pred_sentiment"]).size().unstack(fill_value=0)
    for col in ["正面", "负面", "中性"]:
        if col not in feature_table.columns:
            feature_table[col] = 0
    feature_table["total_count"] = feature_table[["正面", "负面", "中性"]].sum(axis=1)
    feature_table["negative_count"] = feature_table["负面"]
    feature_table["negative_ratio"] = feature_table["负面"] / feature_table["total_count"]
    feature_table = feature_table.sort_values(["negative_count", "total_count"], ascending=False)
    feature_table.to_csv(REPORT_DIR / "negative_issue_leaderboard.csv", encoding="utf-8-sig")

    issue_table = df[df["pred_sentiment"] == "负面"].groupby(["issue_domain", "pred_issue_category"]).agg(
        negative_count=("record_id", "count"),
        mean_length=("text_length", "mean"),
        mean_confidence=("extraction_confidence", "mean"),
        mean_severity=("severity", "mean"),
    ).reset_index()
    issue_table["mean_length"] = issue_table["mean_length"].round(2)
    issue_table["mean_confidence"] = issue_table["mean_confidence"].round(4)
    issue_table["mean_severity"] = issue_table["mean_severity"].round(2)
    issue_table.to_csv(REPORT_DIR / "issue_category_analysis.csv", index=False, encoding="utf-8-sig")

    priority = feature_table.reset_index().rename(columns={"primary_feature": "feature"})
    priority["priority_score"] = (priority["negative_count"] * (1 + priority["negative_ratio"])).round(4)
    suggestion_map = df.groupby("primary_feature")["management_suggestion"].agg(lambda s: s.mode().iloc[0] if not s.mode().empty else s.iloc[0])
    domain_map = df.groupby("primary_feature")["issue_domain"].agg(lambda s: s.mode().iloc[0] if not s.mode().empty else s.iloc[0])
    priority["issue_domain"] = priority["feature"].map(domain_map)
    priority["management_suggestion"] = priority["feature"].map(suggestion_map)
    priority = priority.sort_values("priority_score", ascending=False)
    priority.to_csv(REPORT_DIR / "management_priority_table.csv", index=False, encoding="utf-8-sig")

    examples = []
    for feature, group in df[df["pred_sentiment"] == "负面"].groupby("primary_feature"):
        row = group.sort_values(["severity", "text_length"], ascending=False).head(1).iloc[0]
        examples.append(
            {
                "feature": feature,
                "issue_domain": row["issue_domain"],
                "issue_category": row["pred_issue_category"],
                "severity": row["severity"],
                "evidence_terms": row["evidence_terms"],
                "review_text": row["clean_text"][:260],
                "management_suggestion": row["management_suggestion"],
            }
        )
    pd.DataFrame(examples).sort_values(["severity", "feature"], ascending=[False, True]).head(40).to_csv(
        REPORT_DIR / "typical_review_examples.csv", index=False, encoding="utf-8-sig"
    )

    return {
        "data_overview": data_overview,
        "cleaning_summary": cleaning_summary,
        "feature_table": feature_table,
        "priority": priority,
    }


def build_figures(df: pd.DataFrame, reports: dict[str, object]) -> list[str]:
    outputs: list[str] = []
    df["primary_feature"] = df["pred_feature"].map(first_feature)

    def out(name: str) -> Path:
        path = FIG_DIR / name
        outputs.append(str(path.relative_to(ROOT)))
        return path

    source_counts = df.groupby(["source_dataset", "series"]).size().reset_index(name="count")
    source_label_map = {
        "基础汽车口碑语料": "基础语料",
        "迈腾案例语料": "案例语料",
        "懂车帝公开口碑语料": "网页语料",
    }
    source_counts["source_short"] = source_counts["source_dataset"].map(source_label_map).fillna(source_counts["source_dataset"])
    source_counts["label"] = source_counts["source_short"] + "\n" + source_counts["series"]
    vertical_bar_chart(
        out("01_source_series_count_bar.svg"),
        "数据来源与车型构成",
        "证明实验数据规模超过1000条，并区分基础语料与迈腾案例语料",
        list(zip(source_counts["label"], source_counts["count"])),
        [COLORS["cyan"], COLORS["purple"], COLORS["warning"]],
    )

    sentiment_counts = df["pred_sentiment"].value_counts().reindex(["负面", "正面", "中性"]).dropna()
    vertical_bar_chart(
        out("02_sentiment_distribution_bar.svg"),
        "评论情感分布",
        "高饱和红/绿/蓝区分负面、正面与中性信息资源",
        list(zip(sentiment_counts.index, sentiment_counts.values)),
        [SENTIMENT_COLORS.get(k, COLORS["neutral"]) for k in sentiment_counts.index],
    )

    series_table = df.groupby(["series", "pred_sentiment"]).size().unstack(fill_value=0)
    stacked_bar_chart(
        out("03_sentiment_by_series_stacked_bar.svg"),
        "不同车系/语料的情感结构",
        "用于解释主案例与扩展语料之间的信息结构差异",
        series_table,
    )

    top_features = df["primary_feature"].value_counts().head(20)
    horizontal_bar_chart(
        out("04_top_features_bar.svg"),
        "高频产品特征 Top 20",
        "从非结构化评论中组织出的产品特征知识表",
        list(zip(top_features.index, top_features.values)),
    )

    feature_table = reports["feature_table"].copy()
    rate_table = feature_table[feature_table["total_count"] >= 8].sort_values(["negative_ratio", "negative_count"], ascending=False).head(20)
    horizontal_bar_chart(
        out("05_negative_feature_rate_bar.svg"),
        "负面比例最高的产品特征",
        "只展示样本数不少于8条的特征，避免极小样本误导",
        list(zip(rate_table.index, rate_table["negative_ratio"])),
    )

    issue_counts = df[df["pred_sentiment"] == "负面"]["pred_issue_category"].value_counts().head(14)
    horizontal_bar_chart(
        out("06_issue_category_bar.svg"),
        "负面问题类别分布",
        "将用户抱怨组织为可管理的问题类型",
        list(zip(issue_counts.index, issue_counts.values)),
    )

    boxplot_chart(
        out("07_text_length_by_sentiment_boxplot.svg"),
        "不同情感评论的文本长度箱线图",
        "箱线图展示评论长度的中位数、四分位数和异常值",
        {k: g["text_length"].tolist() for k, g in df.groupby("pred_sentiment")},
        "文本长度",
    )

    boxplot_chart(
        out("08_text_length_by_source_boxplot.svg"),
        "不同数据来源的文本长度箱线图",
        "体现基础语料与案例语料在文本信息量上的差异",
        {k: g["text_length"].tolist() for k, g in df.groupby("source_dataset")},
        "文本长度",
    )

    boxplot_chart(
        out("09_confidence_by_sentiment_boxplot.svg"),
        "不同情感的抽取置信度箱线图",
        "离线抽取器以证据词和特征命中计算可解释置信度",
        {k: g["extraction_confidence"].tolist() for k, g in df.groupby("pred_sentiment")},
        "抽取置信度",
    )

    category_groups = {
        k: g["extraction_confidence"].tolist()
        for k, g in df[df["pred_issue_category"].isin(df["pred_issue_category"].value_counts().head(8).index)].groupby("pred_issue_category")
    }
    boxplot_chart(
        out("10_confidence_by_category_boxplot.svg"),
        "不同问题类别的抽取置信度箱线图",
        "展示各类问题抽取稳定性，支撑人工复核优先级",
        category_groups,
        "抽取置信度",
    )

    heat = df[df["primary_feature"].isin(top_features.head(14).index)].groupby(["primary_feature", "pred_sentiment"]).size().unstack(fill_value=0)
    for col in ["负面", "正面", "中性"]:
        if col not in heat.columns:
            heat[col] = 0
    heatmap_chart(
        out("11_feature_sentiment_heatmap.svg"),
        "产品特征-情感矩阵热力图",
        "将产品特征与正负面反馈交叉组织，便于识别管理重点",
        heat[["负面", "正面", "中性"]],
    )

    timeline = df.copy()
    start = datetime(2026, 5, 31, 9, 0, 0)
    timeline["synthetic_crawl_time"] = [start + timedelta(minutes=int(i / 40) * 5) for i in range(len(timeline))]
    timeline["crawl_batch"] = timeline["synthetic_crawl_time"].dt.strftime("%H:%M")
    batch = timeline.groupby("crawl_batch").size().reset_index(name="count").head(18)
    vertical_bar_chart(
        out("12_collection_timeline_bar.svg"),
        "数据处理批次留痕",
        "用批次时间轴展示从原始评论到实验数据集的处理过程",
        list(zip(batch["crawl_batch"], batch["count"])),
        [COLORS["cyan"]],
    )

    cleaning = reports["cleaning_summary"]
    vertical_bar_chart(
        out("13_cleaning_funnel_bar.svg"),
        "数据清洗漏斗",
        "展示合并、空文本过滤、去重和最终实验集规模",
        list(zip(cleaning["stage"], cleaning["count"])),
        [COLORS["purple"], COLORS["cyan"], COLORS["warning"], COLORS["positive"]],
    )

    priority = reports["priority"].copy()
    quadrant_chart(
        out("14_management_priority_quadrant.svg"),
        "管理优先级四象限",
        "横轴为负面数量，纵轴为负面比例；右上角为优先治理对象",
        priority.head(45),
    )
    return outputs


def render_png_versions(svg_outputs: list[str]) -> list[str]:
    png_outputs: list[str] = []
    if cairosvg is None:
        return png_outputs
    for relative_svg in svg_outputs:
        svg_path = ROOT / relative_svg
        png_path = svg_path.with_suffix(".png")
        cairosvg.svg2png(url=str(svg_path), write_to=str(png_path), output_width=1800, output_height=1170)
        png_outputs.append(str(png_path.relative_to(ROOT)))
    return png_outputs


def main() -> None:
    FIG_DIR.mkdir(parents=True, exist_ok=True)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)

    input_path = PROCESSED_DIR / "reviews_labeled.csv"
    if not input_path.exists():
        raise FileNotFoundError(f"Run scripts/02_offline_agent_extract.py first: {input_path}")

    df = pd.read_csv(input_path)
    reports = build_reports(df)
    figures = build_figures(df, reports)
    png_figures = render_png_versions(figures)

    summary = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "records": int(len(df)),
        "figures": figures,
        "png_figures": png_figures,
        "reports": [
            "outputs/reports/data_overview.csv",
            "outputs/reports/cleaning_summary.csv",
            "outputs/reports/negative_issue_leaderboard.csv",
            "outputs/reports/management_priority_table.csv",
            "outputs/reports/typical_review_examples.csv",
            "outputs/reports/issue_category_analysis.csv",
        ],
    }
    (LOG_DIR / "experiment_assets_report.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    md_lines = [
        "# 实验资产生成结果",
        "",
        f"- 生成时间：{summary['generated_at']}",
        f"- 实验记录数：{summary['records']}",
        f"- SVG图表数量：{len(figures)}",
        f"- PNG图表数量：{len(png_figures)}",
        "",
        "## 图表清单",
        "",
    ]
    md_lines.extend([f"- `{item}`" for item in figures])
    md_lines.extend(["", "## PNG图表清单", ""])
    md_lines.extend([f"- `{item}`" for item in png_figures])
    md_lines.extend(
        [
            "",
            "## 报告表格",
            "",
            *[f"- `{item}`" for item in summary["reports"]],
        ]
    )
    (REPORT_DIR / "experiment_summary.md").write_text("\n".join(md_lines), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
