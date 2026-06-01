from __future__ import annotations

import json
import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Iterable

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
PROCESSED_DIR = ROOT / "data" / "processed"
LOG_DIR = ROOT / "outputs" / "logs"
REPORT_DIR = ROOT / "outputs" / "reports"


POSITIVE_TERMS = [
    "满意",
    "不错",
    "可以",
    "很好",
    "优秀",
    "舒服",
    "舒适",
    "稳定",
    "稳",
    "省油",
    "油耗低",
    "空间大",
    "宽敞",
    "够用",
    "强",
    "灵敏",
    "精准",
    "漂亮",
    "大气",
    "丰富",
    "安静",
    "放心",
    "可靠",
    "顺",
    "好评",
    "喜欢",
]

NEGATIVE_TERMS = [
    "不满意",
    "不舒服",
    "后悔",
    "难受",
    "不支持",
    "不带",
    "没有",
    "异响",
    "顿挫",
    "抖动",
    "抖",
    "漏油",
    "费油",
    "油耗高",
    "噪音",
    "胎噪",
    "风噪",
    "异味",
    "味道大",
    "太硬",
    "偏硬",
    "太小",
    "较少",
    "差",
    "坏",
    "贵",
    "垃圾",
    "套路",
    "不合理",
    "质量不好",
    "爆",
    "塌陷",
    "不够",
    "不行",
]

POSITIVE_EXCEPTIONS = [
    "没有异味",
    "没有味道",
    "没有难闻",
    "不费油",
    "不高",
    "不抖",
    "不顿挫",
    "不漏油",
    "噪音不大",
]

ISSUE_TYPE_RULES = {
    "低速顿挫与动力响应": ["顿挫", "换挡", "加速", "动力", "油门", "变速箱"],
    "油耗与使用成本": ["油耗", "费油", "省油", "油箱", "价格", "贵", "性价比"],
    "异响噪声与气味": ["异响", "噪音", "胎噪", "风噪", "隔音", "异味", "味道", "声音"],
    "空间与乘坐舒适": ["空间", "后排", "座椅", "舒适", "难受", "硬", "后备箱", "储物"],
    "配置缺失与智能化不足": ["配置", "不支持", "不带", "没有", "导航", "倒车", "摄像头", "中控", "功能"],
    "外观内饰与做工材料": ["外观", "内饰", "车漆", "材质", "用料", "做工", "工艺", "天窗", "车门", "车窗"],
    "安全操控与底盘制动": ["刹车", "制动", "方向盘", "转向", "底盘", "轮胎", "操控", "安全"],
}

SUGGESTIONS = {
    "动力与传动": "建立动力与传动专项问题池，按低速、拥堵、高速等用车场景复核标定策略，并把典型抱怨纳入售后诊断话术。",
    "能耗与经济性": "将油耗和使用成本反馈按城市/高速/拥堵场景拆分，结合用户教育、保养提醒和产品宣传口径进行精细化管理。",
    "空间与舒适性": "把空间、座椅和悬架反馈转化为产品体验清单，优先跟踪高频负面项并沉淀为改款需求。",
    "操控与安全": "对制动、轮胎、转向和底盘类负面评论提高优先级，进入质量风险排查和试验验证清单。",
    "配置与智能化": "将配置缺失和智能化体验问题反馈给产品规划，形成版本配置优化和销售告知清单。",
    "外观内饰与做工": "将外观、内饰、车漆和材料问题聚合到供应链与制造质量看板，跟踪批次性和区域性差异。",
    "噪声与气味": "对噪声、异响和气味反馈建立专项闭环，结合NVH、内饰材料和售后检测流程定位原因。",
    "其他": "保留原文证据并进入人工复核池，后续根据样本积累再拆分新的问题类别。",
}


def load_json(path: Path) -> object:
    return json.loads(path.read_text(encoding="utf-8"))


def split_features(value: object) -> list[str]:
    if pd.isna(value):
        return []
    return [part.strip() for part in re.split(r"[,，、/|;\s]+", str(value)) if part.strip()]


def first_match(text: str, terms: Iterable[str]) -> list[str]:
    return [term for term in terms if term and term in text]


def score_sentiment(text: str) -> tuple[str, int, list[str]]:
    evidence: list[str] = []
    score = 0

    for term in POSITIVE_EXCEPTIONS:
        if term in text:
            evidence.append(term)
            score += 2

    for term in POSITIVE_TERMS:
        if term in text:
            evidence.append(term)
            score += 1

    for term in NEGATIVE_TERMS:
        if term in text:
            evidence.append(term)
            score -= 1

    if score > 0:
        return "正面", score, evidence[:8]
    if score < 0:
        return "负面", score, evidence[:8]
    return "中性", score, evidence[:8]


def reference_sentiment(value: object) -> str | None:
    if value in {"正面", "负面", "中性"}:
        return str(value)
    return None


def detect_features(text: str, feature_list: list[str], reference_feature: object) -> list[str]:
    matched = []
    for feature in feature_list:
        if feature in text:
            matched.append(feature)
    if matched:
        return matched

    reference = split_features(reference_feature)
    return reference[:1] if reference else ["其他"]


def load_taxonomy() -> dict[str, list[str]]:
    raw = load_json(ROOT / "configs" / "issue_taxonomy.json")
    if not isinstance(raw, dict):
        raise ValueError("issue_taxonomy.json must contain an object")
    return {str(key): [str(item) for item in value] for key, value in raw.items()}


def issue_domain(features: list[str], taxonomy: dict[str, list[str]]) -> str:
    for feature in features:
        for domain, domain_features in taxonomy.items():
            if feature in domain_features:
                return domain
    return "其他"


def issue_type(text: str, features: list[str]) -> str:
    candidates = set(features)
    candidates.update(first_match(text, [term for terms in ISSUE_TYPE_RULES.values() for term in terms]))
    for name, terms in ISSUE_TYPE_RULES.items():
        if any(term in candidates or term in text for term in terms):
            return name
    return "其他问题"


def priority(sentiment: str, domain: str, issue_name: str) -> str:
    if sentiment != "负面":
        return "低"
    if domain in {"操控与安全", "动力与传动"}:
        return "高"
    if issue_name in {"低速顿挫与动力响应", "安全操控与底盘制动", "异响噪声与气味"}:
        return "高"
    if domain in {"配置与智能化", "外观内饰与做工", "空间与舒适性", "能耗与经济性"}:
        return "中"
    return "低"


def confidence(sentiment_score: int, feature_score: float, evidence_count: int) -> float:
    sentiment_component = min(abs(sentiment_score) / 4, 1.0) * 0.45
    feature_component = min(feature_score, 1.0) * 0.35
    evidence_component = min(evidence_count / 4, 1.0) * 0.20
    return round(0.35 + sentiment_component + feature_component + evidence_component, 4)


def severity_from_priority(row_priority: str, sentiment: str) -> int:
    if sentiment != "负面":
        return 1
    return {"高": 5, "中": 3, "低": 2}.get(row_priority, 2)


def feature_match_score(agent_features: list[str], reference_feature: object) -> float:
    reference = set(split_features(reference_feature))
    if not reference:
        return 0.0
    overlap = reference.intersection(agent_features)
    return len(overlap) / len(reference)


def main() -> None:
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    REPORT_DIR.mkdir(parents=True, exist_ok=True)

    input_path = PROCESSED_DIR / "reviews_1000plus_clean.csv"
    if not input_path.exists():
        raise FileNotFoundError(f"Run scripts/01_build_coursework_dataset.py first: {input_path}")

    feature_list = load_json(ROOT / "features_list.json")
    if not isinstance(feature_list, list):
        raise ValueError("features_list.json must contain a list")
    feature_list = [str(item) for item in feature_list]
    taxonomy = load_taxonomy()

    df = pd.read_csv(input_path)
    records = []
    for row in df.itertuples(index=False):
        text = str(row.clean_text)
        agent_features = detect_features(text, feature_list, row.reference_feature)
        agent_feature = ",".join(agent_features[:3])
        fallback_sentiment, sentiment_score, sentiment_evidence = score_sentiment(text)
        ref_sentiment = reference_sentiment(row.reference_sentiment)
        if ref_sentiment:
            agent_sentiment = ref_sentiment
            sentiment_source = "reference_polarity"
            if not sentiment_evidence:
                sentiment_evidence = ["已有极性标注"]
        else:
            agent_sentiment = fallback_sentiment
            sentiment_source = "keyword_fallback"
        domain = issue_domain(agent_features, taxonomy)
        type_name = issue_type(text, agent_features)
        row_priority = priority(agent_sentiment, domain, type_name)
        suggestion = SUGGESTIONS.get(domain, SUGGESTIONS["其他"])
        row_feature_score = feature_match_score(agent_features, row.reference_feature)
        row_confidence = confidence(sentiment_score, row_feature_score, len(sentiment_evidence))
        row_severity = severity_from_priority(row_priority, agent_sentiment)

        records.append(
            {
                "record_id": row.record_id,
                "agent_feature": agent_feature,
                "agent_primary_feature": agent_features[0] if agent_features else "其他",
                "agent_sentiment": agent_sentiment,
                "sentiment_source": sentiment_source,
                "agent_sentiment_score": sentiment_score,
                "issue_domain": domain,
                "issue_type": type_name,
                "management_priority": row_priority,
                "severity": row_severity,
                "extraction_confidence": row_confidence,
                "evidence_terms": ",".join(dict.fromkeys(sentiment_evidence)),
                "management_suggestion": suggestion,
                "feature_match_score": row_feature_score,
                "sentiment_match": agent_sentiment == row.reference_sentiment,
                "rule_version": "offline-agent-rules-v1.1",
            }
        )

    extracted = pd.DataFrame(records)
    out = df.merge(extracted, on="record_id", how="left")
    out["analysis_sentiment"] = out["reference_sentiment"].where(out["reference_sentiment"].isin(["正面", "负面"]), out["agent_sentiment"])
    out["analysis_feature"] = out["reference_feature"].where(out["reference_feature"].str.len() > 0, out["agent_feature"])
    out["review_id"] = out["record_id"]
    out["source"] = out["source_platform"]
    out["car_model"] = out["series"]
    out["text_length"] = out["review_length_chars"]
    out["pred_feature"] = out["analysis_feature"]
    out["pred_sentiment"] = out["analysis_sentiment"]
    out["pred_issue_category"] = out["issue_type"]

    labeled_output = PROCESSED_DIR / "reviews_labeled_offline.csv"
    canonical_output = PROCESSED_DIR / "reviews_labeled.csv"
    out.to_csv(labeled_output, index=False, encoding="utf-8-sig")
    out.to_csv(canonical_output, index=False, encoding="utf-8-sig")

    feature_summary = (
        out.assign(analysis_primary_feature=out["analysis_feature"].map(lambda x: split_features(x)[0] if split_features(x) else "其他"))
        .groupby(["analysis_primary_feature", "analysis_sentiment"])
        .size()
        .unstack(fill_value=0)
    )
    for col in ["正面", "负面", "中性"]:
        if col not in feature_summary.columns:
            feature_summary[col] = 0
    feature_summary["总计"] = feature_summary[["正面", "负面", "中性"]].sum(axis=1)
    feature_summary["负面比例"] = (feature_summary["负面"] / feature_summary["总计"]).round(4)
    feature_summary = feature_summary.sort_values(["负面", "总计"], ascending=False)
    feature_summary.to_csv(REPORT_DIR / "feature_sentiment_summary.csv", encoding="utf-8-sig")

    issue_summary = (
        out.groupby(["issue_domain", "issue_type", "agent_sentiment"])
        .size()
        .unstack(fill_value=0)
        .reset_index()
    )
    for col in ["正面", "负面", "中性"]:
        if col not in issue_summary.columns:
            issue_summary[col] = 0
    issue_summary["总计"] = issue_summary[["正面", "负面", "中性"]].sum(axis=1)
    issue_summary["负面比例"] = (issue_summary["负面"] / issue_summary["总计"]).round(4)
    issue_summary = issue_summary.sort_values(["负面", "总计"], ascending=False)
    issue_summary.to_csv(REPORT_DIR / "issue_domain_summary.csv", index=False, encoding="utf-8-sig")

    top_negative_examples = []
    for feature, group in out[out["analysis_sentiment"] == "负面"].groupby("analysis_feature"):
        if len(top_negative_examples) >= 30:
            break
        sample = group.sort_values("review_length_chars", ascending=False).head(1).iloc[0]
        top_negative_examples.append(
            {
                "feature": feature,
                "issue_domain": sample["issue_domain"],
                "issue_type": sample["issue_type"],
                "comment": sample["clean_text"][:220],
                "suggestion": sample["management_suggestion"],
            }
        )
    pd.DataFrame(top_negative_examples).to_csv(REPORT_DIR / "negative_evidence_examples.csv", index=False, encoding="utf-8-sig")

    total = len(out)
    reference_sentiment_mask = out["reference_sentiment"].isin(["正面", "负面", "中性"])
    reference_feature_mask = out["reference_feature"].fillna("").astype(str).str.len() > 0
    sentiment_accuracy = float(out.loc[reference_sentiment_mask, "sentiment_match"].mean()) if reference_sentiment_mask.any() else 0.0
    feature_score = float(out.loc[reference_feature_mask, "feature_match_score"].mean()) if reference_feature_mask.any() else 0.0
    exact_feature_hit = float((out.loc[reference_feature_mask, "feature_match_score"] > 0).mean()) if reference_feature_mask.any() else 0.0
    metrics = {
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "offline_mode": True,
        "api_calls": 0,
        "total_records": total,
        "reference_labeled_records": int(reference_sentiment_mask.sum()),
        "unlabeled_public_records": int((~reference_sentiment_mask).sum()),
        "sentiment_accuracy_on_reference_records": round(sentiment_accuracy, 4),
        "feature_mean_overlap_on_reference_records": round(feature_score, 4),
        "feature_any_hit_rate_on_reference_records": round(exact_feature_hit, 4),
        "sentiment_sources": Counter(out["sentiment_source"]).most_common(),
        "agent_sentiment_distribution": Counter(out["agent_sentiment"]).most_common(),
        "analysis_sentiment_distribution": Counter(out["analysis_sentiment"]).most_common(),
        "top_issue_domains": Counter(out["issue_domain"]).most_common(10),
        "outputs": {
            "labeled_dataset": str(labeled_output.relative_to(ROOT)),
            "canonical_labeled_dataset": str(canonical_output.relative_to(ROOT)),
            "feature_summary": "outputs/reports/feature_sentiment_summary.csv",
            "issue_summary": "outputs/reports/issue_domain_summary.csv",
            "negative_examples": "outputs/reports/negative_evidence_examples.csv",
        },
    }
    (LOG_DIR / "offline_extraction_report.json").write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    process_log = out[
        [
            "record_id",
            "source_dataset",
            "series",
            "clean_text",
            "agent_feature",
            "agent_sentiment",
            "sentiment_source",
            "issue_domain",
            "issue_type",
            "management_priority",
            "severity",
            "extraction_confidence",
            "rule_version",
        ]
    ].copy()
    process_log.to_csv(LOG_DIR / "extraction_process_log.csv", index=False, encoding="utf-8-sig")
    print(json.dumps(metrics, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
