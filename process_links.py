#!/usr/bin/env python3
"""Process KakaoTalk "send to myself" CSV and extract/categorize URLs."""

import csv
import re
import time
import urllib.parse
from datetime import datetime
from collections import Counter

import requests
from requests.exceptions import RequestException
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

INPUT_CSV = "/root/.claude/uploads/357fa355-a519-589c-816c-132f2d5e3f74/12e3374c-chatwithme_converted.csv"
OUT_CSV = "/root/Desktop/kakaotalk_links.csv"
OUT_XLSX = "/root/Desktop/kakaotalk_links.xlsx"

URL_RE = re.compile(r'https?://[^\s]+')

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8",
}

CATEGORY_RULES = [
    ("AI/생성형AI", ["ai", "gpt", "llm", "claude", "openai", "gemini", "chatgpt",
                    "인공지능", "생성형", "aicx", "aipm"]),
    ("프로덕트/PM", ["pm", "product", "프로덕트", "기획", "ux", "ui", "notion",
                   "roadmap", "스프린트", "기능", "서비스"]),
    ("커리어/채용", ["career", "커리어", "채용", "취업", "인턴", "resume", "portfolio",
                  "직무", "이직", "careet", "linkedin", "인턴십"]),
    ("개발/코딩", ["sql", "코딩", "개발", "velog", "github", "stack", "python",
                 "javascript", "엔지니어", "engineer", "dev"]),
    ("마케팅/광고", ["marketing", "마케팅", "광고", "brunch", "newsletter", "maily",
                  "뉴스레터", "콘텐츠", "copylist", "카피"]),
    ("디자인/브랜딩", ["design", "디자인", "브랜딩", "brand", "figma", "ui"]),
    ("라이프", ["blog.naver", "instagram", "threads", "lifestyle", "라이프"]),
    ("쇼핑/이커머스", ["shop", "쇼핑", "이커머스", "store", "ecommerce"]),
]


def classify(url: str, title: str, text: str) -> str:
    combined = (url + " " + title + " " + text).lower()
    for cat, keywords in CATEGORY_RULES:
        for kw in keywords:
            if kw.lower() in combined:
                return cat
    return "기타"


def extract_tags(url: str, title: str) -> list[str]:
    tags = []
    combined = (url + " " + title).lower()
    tag_map = {
        "AI": ["ai", "gpt", "llm", "openai", "chatgpt", "claude"],
        "PM": ["pm", "product", "프로덕트"],
        "커리어": ["career", "커리어", "취업", "채용", "인턴"],
        "SQL": ["sql"],
        "뉴스레터": ["newsletter", "maily", "뉴스레터"],
        "UX": ["ux", "ui"],
        "마케팅": ["marketing", "마케팅"],
        "스타트업": ["startup", "스타트업"],
        "개발": ["velog", "engineer", "코딩", "개발"],
        "Notion": ["notion"],
        "LinkedIn": ["linkedin"],
        "SNS": ["instagram", "threads"],
        "카피라이팅": ["copylist", "카피"],
        "브런치": ["brunch"],
        "블로그": ["blog.naver", "m.blog"],
        "채용": ["채용", "ats", "roundhr"],
    }
    for tag, keywords in tag_map.items():
        for kw in keywords:
            if kw in combined:
                if tag not in tags:
                    tags.append(tag)
                break
    return tags[:3]


def fetch_title_and_summary(url: str) -> tuple[str, str]:
    try:
        resp = requests.get(url, headers=HEADERS, timeout=10, allow_redirects=True)
        resp.raise_for_status()
        html = resp.text

        # title
        title_match = re.search(r'<title[^>]*>(.*?)</title>', html, re.IGNORECASE | re.DOTALL)
        title = title_match.group(1).strip() if title_match else ""
        title = re.sub(r'\s+', ' ', title)

        # og:description or meta description
        desc = ""
        for pattern in [
            r'<meta[^>]+property=["\']og:description["\'][^>]+content=["\']([^"\']+)["\']',
            r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+property=["\']og:description["\']',
            r'<meta[^>]+name=["\']description["\'][^>]+content=["\']([^"\']+)["\']',
            r'<meta[^>]+content=["\']([^"\']+)["\'][^>]+name=["\']description["\']',
        ]:
            m = re.search(pattern, html, re.IGNORECASE)
            if m:
                desc = m.group(1).strip()
                break

        summary = desc[:200] if desc else (title[:100] if title else "내용 확인 불가 - 메타 정보 없음")
        return title, summary

    except requests.exceptions.Timeout:
        return "", "내용 확인 불가 - 타임아웃"
    except requests.exceptions.SSLError:
        return "", "내용 확인 불가 - SSL 오류"
    except requests.exceptions.ConnectionError:
        return "", "내용 확인 불가 - 연결 실패"
    except requests.exceptions.HTTPError as e:
        return "", f"내용 확인 불가 - HTTP {e.response.status_code}"
    except Exception as e:
        return "", f"내용 확인 불가 - {str(e)[:60]}"


def normalize_url(url: str) -> str:
    # Strip trailing punctuation that might have been grabbed
    url = url.rstrip('.,;)')
    return url


def get_domain(url: str) -> str:
    try:
        parsed = urllib.parse.urlparse(url)
        domain = parsed.netloc
        if domain.startswith("www."):
            domain = domain[4:]
        if domain.startswith("m."):
            domain = domain[2:]
        return domain
    except Exception:
        return url


def parse_datetime(date_str: str, time_str: str) -> str:
    """Convert Korean date/time strings to ISO-ish format."""
    # date_str: "2026년 3월 6일 금요일"
    # time_str: "오후 2:09"
    try:
        date_clean = re.sub(r'[년월일]', '-', date_str).split()[0]
        parts = [p for p in date_clean.split('-') if p]
        year, month, day = int(parts[0]), int(parts[1]), int(parts[2])

        ampm = "오전" if "오전" in time_str else "오후"
        hm = time_str.replace("오전", "").replace("오후", "").strip()
        hh, mm = map(int, hm.split(":"))
        if ampm == "오후" and hh != 12:
            hh += 12
        elif ampm == "오전" and hh == 12:
            hh = 0

        return f"{year:04d}-{month:02d}-{day:02d} {hh:02d}:{mm:02d}"
    except Exception:
        return f"{date_str} {time_str}"


def main():
    import os
    os.makedirs("/root/Desktop", exist_ok=True)

    # Read CSV
    rows = []
    with open(INPUT_CSV, encoding="utf-8") as f:
        reader = csv.DictReader(f)
        for row in reader:
            rows.append(row)

    # Extract URL rows
    seen_urls = set()
    link_rows = []
    for row in rows:
        msg = row.get("message", "")
        urls = URL_RE.findall(msg)
        for url in urls:
            url = normalize_url(url)
            if url in seen_urls:
                continue
            seen_urls.add(url)
            link_rows.append({
                "date": row.get("date", ""),
                "time": row.get("time", ""),
                "original_text": msg,
                "url": url,
            })

    print(f"Found {len(link_rows)} unique URLs")

    # Enrich each URL
    results = []
    for i, item in enumerate(link_rows, 1):
        url = item["url"]
        domain = get_domain(url)
        sent_at = parse_datetime(item["date"], item["time"])

        print(f"[{i}/{len(link_rows)}] {domain} ...", end=" ", flush=True)
        title, summary = fetch_title_and_summary(url)
        print(title[:40] if title else "no title")

        category = classify(url, title, item["original_text"])
        tags = extract_tags(url, title)

        results.append({
            "sent_at": sent_at,
            "original_text": item["original_text"],
            "url": url,
            "domain": domain,
            "category": category,
            "topic_tags": ", ".join(tags),
            "title": title,
            "short_summary": summary,
            "direct_link": url,
        })
        time.sleep(0.3)

    # Save CSV
    df = pd.DataFrame(results)
    df.to_csv(OUT_CSV, index=False, encoding="utf-8-sig")
    print(f"Saved CSV: {OUT_CSV}")

    # Build XLSX
    wb = openpyxl.Workbook()

    # Sheet1: Link list
    ws1 = wb.active
    ws1.title = "링크 목록"
    cols = ["sent_at", "original_text", "url", "domain", "category",
            "topic_tags", "title", "short_summary", "direct_link"]
    col_labels = ["보낸시각", "원본메시지", "URL", "도메인", "카테고리",
                  "주제태그", "페이지제목", "요약", "링크"]

    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF")
    for ci, label in enumerate(col_labels, 1):
        cell = ws1.cell(row=1, column=ci, value=label)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for ri, row in enumerate(results, 2):
        for ci, col in enumerate(cols, 1):
            ws1.cell(row=ri, column=ci, value=row[col])

    # Column widths
    widths = [18, 40, 50, 20, 16, 20, 40, 60, 50]
    for ci, w in enumerate(widths, 1):
        ws1.column_dimensions[get_column_letter(ci)].width = w

    # Sheet2: Stats
    ws2 = wb.create_sheet("통계")

    def write_section(ws, start_row, title, data_pairs):
        ws.cell(row=start_row, column=1, value=title).font = Font(bold=True, size=12)
        r = start_row + 1
        for k, v in data_pairs:
            ws.cell(row=r, column=1, value=k)
            ws.cell(row=r, column=2, value=v)
            r += 1
        return r + 1

    total = len(results)
    cat_counts = Counter(r["category"] for r in results)
    domain_counts = Counter(r["domain"] for r in results)

    # Monthly
    month_counts = Counter()
    for r in results:
        try:
            ym = r["sent_at"][:7]
        except Exception:
            ym = "unknown"
        month_counts[ym] += 1

    # Weekly
    week_counts = Counter()
    for r in results:
        try:
            dt = datetime.strptime(r["sent_at"], "%Y-%m-%d %H:%M")
            wk = dt.strftime("%Y-W%U")
        except Exception:
            wk = "unknown"
        week_counts[wk] += 1

    # Topic tags
    all_tags = []
    for r in results:
        all_tags.extend([t.strip() for t in r["topic_tags"].split(",") if t.strip()])
    tag_counts = Counter(all_tags)

    r_idx = 1
    r_idx = write_section(ws2, r_idx, "📊 총 링크 수", [("총 링크 수", total)])
    r_idx = write_section(ws2, r_idx, "📁 카테고리별", sorted(cat_counts.items(), key=lambda x: -x[1]))
    r_idx = write_section(ws2, r_idx, "🌐 도메인별", sorted(domain_counts.items(), key=lambda x: -x[1]))
    r_idx = write_section(ws2, r_idx, "📅 월별 추이", sorted(month_counts.items()))
    r_idx = write_section(ws2, r_idx, "📆 주간 추이", sorted(week_counts.items()))
    r_idx = write_section(ws2, r_idx, "🏷️ 주제 TOP 10", tag_counts.most_common(10))

    ws2.column_dimensions["A"].width = 25
    ws2.column_dimensions["B"].width = 12

    wb.save(OUT_XLSX)
    print(f"Saved XLSX: {OUT_XLSX}")

    # Print summary
    print("\n=== 처리 완료 ===")
    print(f"총 링크: {total}개")
    print("카테고리별:")
    for k, v in sorted(cat_counts.items(), key=lambda x: -x[1]):
        print(f"  {k}: {v}개")


if __name__ == "__main__":
    main()
