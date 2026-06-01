from __future__ import annotations

import csv
import html as html_lib
import re
import time
import urllib.error
import urllib.request
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin, urlsplit, urlunsplit

from lxml import html


ROOT = Path(__file__).resolve().parents[1]
RAW_DIR = ROOT / "data" / "raw"
LOG_DIR = ROOT / "outputs" / "logs"

BASE = "https://www.dongchedi.com"

SERIES_ID_NAMES = {
    "415": "迈腾",
    "398": "帕萨特",
    "347": "君越",
    "96": "奥迪A4L",
    "289": "雅阁",
    "535": "凯美瑞",
    "1147": "天籁",
}

SEED_URLS = [
    # 中型车及同级对照车系，页面均为公开口碑页。
    "https://www.dongchedi.com/auto/series/score/415-x-x-x-x-x-x",   # 迈腾
    "https://www.dongchedi.com/auto/series/score/398-x-x-x-x-x-x",   # 帕萨特
    "https://www.dongchedi.com/auto/series/score/347-x-x-x-x-x-x",   # 君越
    "https://www.dongchedi.com/auto/series/score/96-x-x-x-x-x-x",    # 奥迪A4L
    "https://www.dongchedi.com/auto/series/score/289-x-x-x-x-x-x",   # 雅阁
    "https://www.dongchedi.com/auto/series/score/535-x-x-x-x-x-x",   # 凯美瑞
    "https://www.dongchedi.com/auto/series/score/1147-x-x-x-x-x-x",  # 天籁
]


def normalize_url(url: str) -> str:
    split = urlsplit(url)
    return urlunsplit((split.scheme, split.netloc, split.path, "", ""))


def fetch(url: str) -> tuple[str, str]:
    request = urllib.request.Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"
            ),
            "Accept-Language": "zh-CN,zh;q=0.9",
        },
    )
    with urllib.request.urlopen(request, timeout=25) as response:
        final_url = response.geturl()
        body = response.read().decode("utf-8", "ignore")
    return final_url, body


def text_content(node) -> str:
    return " ".join("".join(node.xpath(".//text()")).split())


def extract_series(page_title: str, url: str) -> str:
    match = re.search(r"/score/(\d+)-", url)
    if match and match.group(1) in SERIES_ID_NAMES:
        return SERIES_ID_NAMES[match.group(1)]
    title = page_title.strip()
    for sep in ["怎么样", "值得买吗", "_"]:
        if sep in title:
            value = title.split(sep)[0].strip()
            if value:
                return value
    return f"series_{match.group(1)}" if match else "未知车系"


def extract_model(article) -> str:
    for h2 in article.xpath(".//h2"):
        text = text_content(h2)
        if "点评车型" in text:
            return re.sub(r"^点评车型[:：]?", "", text).strip()
    return ""


def extract_main_review(article) -> str:
    candidates = [text_content(p) for p in article.xpath('.//p[contains(@class,"line-4")]')]
    candidates = [item for item in candidates if len(item) >= 30]
    return max(candidates, key=len) if candidates else ""


def first_int(pattern: str, text: str) -> str:
    match = re.search(pattern, text)
    return match.group(1) if match else ""


def first_float(value: str) -> str:
    match = re.search(r"\d+(?:\.\d+)?", value)
    return match.group(0) if match else ""


def parse_article(article, page_title: str, page_url: str, crawl_time: str) -> dict[str, str] | None:
    review_text = extract_main_review(article)
    if len(review_text) < 30:
        return None

    detail_links = article.xpath('.//a[contains(@href,"/koubei/")]/@href')
    detail_url = ""
    review_id = ""
    if detail_links:
        detail_url = urljoin(BASE, detail_links[0].split("#")[0])
        match = re.search(r"/koubei/(\d+)", detail_url)
        review_id = match.group(1) if match else ""

    article_text = text_content(article)
    score_values = [text_content(node) for node in article.xpath('.//*[contains(@class,"styles_score-item")]')]
    rating = first_float(score_values[0]) if score_values else first_float(article_text.split("分")[0][-8:])

    publish_time = first_int(r"(\d{4}-\d{2}-\d{2})", article_text)
    purchase_time = first_int(r"(\d{4}-\d{2})\s*提车时间", article_text)
    if not purchase_time:
        purchase_time = first_int(r"(\d{4}-\d{2})", article_text)

    return {
        "source_platform": "懂车帝",
        "source_method": "public_html",
        "source_url": page_url,
        "detail_url": detail_url,
        "review_id": review_id or str(abs(hash(review_text))),
        "crawl_time": crawl_time,
        "publish_time": publish_time,
        "series": extract_series(page_title, page_url),
        "model_name": extract_model(article),
        "rating": rating,
        "purchase_time": purchase_time,
        "comment_count": first_int(r"(\d+)评论", article_text),
        "like_count": first_int(r"(\d+)赞同", article_text),
        "raw_tags": "",
        "review_text": html_lib.unescape(review_text),
    }


def discover_score_links(body: str) -> list[str]:
    links = []
    for href in re.findall(r'href="(/auto/series/score/[^"]+)', body):
        full = normalize_url(urljoin(BASE, href))
        match = re.search(r"/score/(\d+)-", full)
        if full.startswith(BASE + "/auto/series/score/") and match and match.group(1) in SERIES_ID_NAMES:
            links.append(full)
    return links


def parse_page(url: str, body: str, crawl_time: str) -> tuple[list[dict[str, str]], list[str], str]:
    root = html.fromstring(body)
    title = "".join(root.xpath("//title/text()")).strip()
    records = []
    for article in root.xpath("//article"):
        parsed = parse_article(article, title, url, crawl_time)
        if parsed:
            records.append(parsed)
    return records, discover_score_links(body), title


def write_csv(path: Path, rows: list[dict[str, str]]) -> None:
    if not rows:
        return
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)

    max_pages = 160
    target_reviews = 900
    delay_seconds = 0.18

    queue = list(dict.fromkeys(SEED_URLS))
    seen_pages: set[str] = set()
    records_by_id: dict[str, dict[str, str]] = {}
    crawl_log: list[dict[str, str | int]] = []
    crawl_time = datetime.now().isoformat(timespec="seconds")

    while queue and len(seen_pages) < max_pages and len(records_by_id) < target_reviews:
        url = normalize_url(queue.pop(0))
        if url in seen_pages:
            continue
        seen_pages.add(url)
        started = datetime.now().isoformat(timespec="seconds")
        status = "ok"
        title = ""
        discovered = 0
        added = 0
        try:
            final_url, body = fetch(url)
            page_records, score_links, title = parse_page(normalize_url(final_url), body, crawl_time)
            discovered = len(page_records)
            for row in page_records:
                key = row["review_id"] or row["review_text"][:80]
                if key not in records_by_id:
                    records_by_id[key] = row
                    added += 1
            for link in score_links:
                if link not in seen_pages and link not in queue and len(queue) < 400:
                    queue.append(link)
        except (urllib.error.URLError, TimeoutError, ValueError) as exc:
            status = f"error: {type(exc).__name__}"
        crawl_log.append(
            {
                "started_at": started,
                "url": url,
                "status": status,
                "page_title": title,
                "records_found": discovered,
                "records_added": added,
                "total_records": len(records_by_id),
                "queue_size": len(queue),
            }
        )
        time.sleep(delay_seconds)

    records = list(records_by_id.values())
    output_path = RAW_DIR / "dongchedi_public_reviews.csv"
    log_path = LOG_DIR / "public_crawl_log.csv"
    write_csv(output_path, records)
    write_csv(log_path, [{k: str(v) for k, v in row.items()} for row in crawl_log])

    summary = {
        "crawl_time": crawl_time,
        "pages_visited": len(seen_pages),
        "reviews_collected": len(records),
        "target_reviews": target_reviews,
        "max_pages": max_pages,
        "output": str(output_path.relative_to(ROOT)),
        "log": str(log_path.relative_to(ROOT)),
    }
    print(summary)


if __name__ == "__main__":
    main()
