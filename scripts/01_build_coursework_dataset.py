from __future__ import annotations

import json
import re
from datetime import datetime
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
PROCESSED_DIR = ROOT / "data" / "processed"
LOG_DIR = ROOT / "outputs" / "logs"


def clean_text(value: object) -> str:
    text = "" if pd.isna(value) else str(value)
    text = re.sub(r"\s+", " ", text).strip()
    text = text.replace("\u3000", " ")
    return text


def normalize_feature(value: object) -> str:
    text = clean_text(value)
    text = re.sub(r"[，、/|;；\s]+", ",", text)
    return text.strip(",")


def sentiment_label(polarity: object) -> str:
    if pd.isna(polarity) or str(polarity).strip() == "":
        return ""
    try:
        value = int(polarity)
    except Exception:
        return ""
    if value > 0:
        return "正面"
    if value < 0:
        return "负面"
    return "中性"


def load_source(file_name: str, source_dataset: str, series: str, is_case_study: bool) -> pd.DataFrame:
    source_path = ROOT / file_name
    df = pd.read_excel(source_path)
    required = {"comment", "feature", "featureNum", "polarity"}
    missing = sorted(required.difference(df.columns))
    if missing:
        raise ValueError(f"{file_name} missing columns: {missing}")

    out = df.copy()
    out["source_file"] = file_name
    out["source_platform"] = "coursework_local_dataset"
    out["source_dataset"] = source_dataset
    out["series"] = series
    out["model_name"] = ""
    out["is_case_study"] = is_case_study
    out["source_url"] = ""
    out["detail_url"] = ""
    out["crawl_time"] = ""
    out["publish_time"] = ""
    out["raw_tags"] = ""
    out["like_count"] = ""
    out["comment_count"] = ""
    out["rating"] = ""
    return out


def load_public_reviews() -> pd.DataFrame:
    source_path = RAW_DIR / "dongchedi_public_reviews.csv"
    if not source_path.exists():
        return pd.DataFrame()

    df = pd.read_csv(source_path)
    if "review_text" not in df.columns:
        raise ValueError(f"{source_path} missing column: review_text")

    out = pd.DataFrame()
    out["comment"] = df["review_text"]
    out["feature"] = ""
    out["featureNum"] = ""
    out["polarity"] = ""
    out["source_file"] = str(source_path.relative_to(ROOT))
    out["source_platform"] = df.get("source_platform", "懂车帝")
    out["source_dataset"] = "懂车帝公开口碑语料"
    out["series"] = df.get("series", "未知车系")
    out["model_name"] = df.get("model_name", "")
    out["is_case_study"] = out["series"].astype(str).eq("迈腾")
    out["source_url"] = df.get("source_url", "")
    out["detail_url"] = df.get("detail_url", "")
    out["crawl_time"] = df.get("crawl_time", "")
    out["publish_time"] = df.get("publish_time", "")
    out["raw_tags"] = df.get("raw_tags", "")
    out["like_count"] = df.get("like_count", "")
    out["comment_count"] = df.get("comment_count", "")
    out["rating"] = df.get("rating", "")
    return out


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)

    base_df = load_source("test.xlsx", "基础汽车口碑语料", "多车型汽车口碑", False)
    case_df = load_source("maiteng_2020_TSI.xlsx", "迈腾案例语料", "迈腾", True)
    public_df = load_public_reviews()

    frames = [base_df, case_df]
    if not public_df.empty:
        frames.append(public_df)
    combined = pd.concat(frames, ignore_index=True)
    before_rows = len(combined)

    combined["review_text"] = combined["comment"].map(clean_text)
    combined["clean_text"] = combined["review_text"].map(clean_text)
    combined["reference_feature"] = combined["feature"].map(normalize_feature)
    combined["reference_feature_count"] = pd.to_numeric(combined["featureNum"], errors="coerce").fillna(0).astype(int)
    combined["reference_polarity"] = pd.to_numeric(combined["polarity"], errors="coerce")
    combined["reference_sentiment"] = combined["reference_polarity"].map(sentiment_label)
    combined["review_length_chars"] = combined["clean_text"].str.len()
    combined["review_clause_count"] = combined["clean_text"].str.count(r"[。！？!?；;]") + 1
    combined["has_multi_feature_label"] = combined["reference_feature"].str.contains(",", regex=False)

    combined = combined[combined["clean_text"].str.len() > 0].copy()
    after_nonempty = len(combined)
    combined = combined.drop_duplicates(
        subset=["source_dataset", "series", "clean_text", "reference_feature", "reference_polarity"],
        keep="first",
    ).copy()
    after_dedup = len(combined)

    combined.insert(0, "record_id", [f"R{i:05d}" for i in range(1, len(combined) + 1)])

    columns = [
        "record_id",
        "source_platform",
        "source_dataset",
        "source_file",
        "source_url",
        "detail_url",
        "crawl_time",
        "publish_time",
        "series",
        "model_name",
        "is_case_study",
        "review_text",
        "clean_text",
        "raw_tags",
        "like_count",
        "comment_count",
        "rating",
        "reference_feature",
        "reference_feature_count",
        "reference_polarity",
        "reference_sentiment",
        "review_length_chars",
        "review_clause_count",
        "has_multi_feature_label",
    ]
    combined = combined[columns]

    raw_output = RAW_DIR / "coursework_local_sources_combined.csv"
    clean_output = PROCESSED_DIR / "reviews_1000plus_clean.csv"
    demo_output = PROCESSED_DIR / "demo_reviews.csv"
    report_output = LOG_DIR / "cleaning_report.json"

    combined.to_csv(raw_output, index=False, encoding="utf-8-sig")
    combined.to_csv(clean_output, index=False, encoding="utf-8-sig")

    demo = pd.concat(
        [
            combined[combined["reference_sentiment"] == "负面"].head(10),
            combined[combined["reference_sentiment"] == "正面"].head(10),
            combined[combined["is_case_study"]].head(10),
            combined[combined["source_dataset"] == "懂车帝公开口碑语料"].head(15),
        ],
        ignore_index=True,
    ).drop_duplicates(subset=["record_id"])
    demo.to_csv(demo_output, index=False, encoding="utf-8-sig")

    summary = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "input_files": ["test.xlsx", "maiteng_2020_TSI.xlsx"]
        + (["data/raw/dongchedi_public_reviews.csv"] if not public_df.empty else []),
        "rows_before_cleaning": before_rows,
        "rows_after_nonempty_filter": after_nonempty,
        "rows_after_deduplication": after_dedup,
        "final_rows": len(combined),
        "meets_1000_plus_requirement": len(combined) >= 1000,
        "reference_sentiment_distribution": combined[combined["reference_sentiment"] != ""]["reference_sentiment"].value_counts().to_dict(),
        "source_distribution": combined["source_dataset"].value_counts().to_dict(),
        "public_review_rows": int((combined["source_dataset"] == "懂车帝公开口碑语料").sum()),
        "case_study_rows": int(combined["is_case_study"].sum()),
        "outputs": {
            "raw_combined": str(raw_output.relative_to(ROOT)),
            "clean_dataset": str(clean_output.relative_to(ROOT)),
            "demo_dataset": str(demo_output.relative_to(ROOT)),
        },
    }
    report_output.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
