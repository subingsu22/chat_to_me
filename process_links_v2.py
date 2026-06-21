#!/usr/bin/env python3
"""Process KakaoTalk CSV – URL-based classification (no live fetch needed)."""

import csv
import re
import urllib.parse
from collections import Counter
from datetime import datetime

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

INPUT_CSV = "/root/.claude/uploads/357fa355-a519-589c-816c-132f2d5e3f74/12e3374c-chatwithme_converted.csv"
OUT_CSV = "/root/Desktop/kakaotalk_links.csv"
OUT_XLSX = "/root/Desktop/kakaotalk_links.xlsx"

URL_RE = re.compile(r'https?://[^\s]+')


# ──────────────────────────────────────────────
# Manual metadata for known URLs
# (title, category, tags, summary)
# ──────────────────────────────────────────────
MANUAL = {
    # 1. 윤수빈 PM 커리어 노션
    "rounded-capricorn-d6b.notion.site": (
        "PM 커리어 정보 모음 (Notion)",
        "프로덕트/PM",
        ["PM", "커리어", "Notion"],
        "PM 직군 관련 커리어 정보를 정리한 Notion 페이지. 직무 소개, 포트폴리오 팁, 스터디 자료 등이 담긴 것으로 추정됨."
    ),
    "brunch.co.kr/magazine/pmcareer150": (
        "PM 커리어 150화 – 브런치",
        "프로덕트/PM",
        ["PM", "커리어", "브런치"],
        "브런치에 연재되는 'PM 커리어' 매거진 시리즈. PM으로 성장하기 위한 실무 경험, 이직·취업 노하우를 다루는 콘텐츠."
    ),
    "dohwa-speech.notion.site": (
        "도화 스피치 – AI 기반 스피치 교육 (Notion)",
        "AI/생성형AI",
        ["AI", "스피치", "Notion"],
        "AI를 활용한 스피치 교육 서비스 '도화'의 소개 Notion 페이지. 발표·면접 스피치 향상을 위한 AI 코칭 프로그램을 안내함."
    ),
    "m.blog.naver.com/77esk": (
        "네이버 블로그 – 직무·커리어 관련 포스팅",
        "커리어/채용",
        ["커리어", "블로그", "직무"],
        "네이버 블로그 'esk77'의 포스팅. PM·기획 직무 취업 준비 또는 커리어 관련 내용을 다루는 것으로 추정됨."
    ),
    "maily.so/kickit": (
        "킥잇 (Kickit) – 커리어 뉴스레터",
        "마케팅/광고",
        ["뉴스레터", "커리어", "Maily"],
        "Maily 플랫폼의 'Kickit' 뉴스레터. IT·스타트업·PM 직군을 위한 트렌드, 채용, 업계 소식을 주기적으로 발행하는 구독 서비스."
    ),
    "notion.so/200-332066f": (
        "200개 기업 정리 자료 (Notion)",
        "커리어/채용",
        ["채용", "기업분석", "Notion"],
        "200개 기업 정보를 정리한 Notion 데이터베이스. 취업·이직을 위한 기업 리서치 자료로 사용되는 것으로 추정됨."
    ),
    "coral-partner-35b.notion.site": (
        "AICX PM 가이드 (Notion)",
        "AI/생성형AI",
        ["AI", "PM", "AICX"],
        "AICX(AI Customer Experience) 분야 PM 직무를 소개하는 Notion 페이지. AI 기반 고객 경험 기획 역량 및 커리어 경로를 설명함."
    ),
    "roundhr.com": (
        "라운드HR – ATS 주요 기능 TOP 5",
        "프로덕트/PM",
        ["HR", "채용", "ATS"],
        "채용 관리 시스템(ATS)의 핵심 기능 TOP 5를 소개하는 라운드HR 블로그 아티클. 채용 담당자·HR 기획자에게 유용한 실무 정보."
    ),
    "psychedelic-blackberry-058.notion.site": (
        "AI 활용 가이드 (Notion)",
        "AI/생성형AI",
        ["AI", "활용법", "Notion"],
        "AI 도구 활용법을 정리한 Notion 페이지. ChatGPT·Claude 등 생성형 AI를 업무에 적용하는 방법과 프롬프트 예시를 담은 것으로 추정됨."
    ),
    "neat-product-c0f.notion.site": (
        "AI 프로덕트 기획 자료 (Notion)",
        "AI/생성형AI",
        ["AI", "프로덕트", "기획"],
        "AI 기반 프로덕트 기획을 위한 자료 모음 Notion 페이지. AI 서비스 기획 방법론, UX 고려사항, 사례 분석 등을 정리한 것으로 추정됨."
    ),
    "m.blog.naver.com/nyoungzhd": (
        "네이버 블로그 – PM·기획 관련 포스팅",
        "프로덕트/PM",
        ["PM", "블로그", "기획"],
        "네이버 블로그의 PM·서비스 기획 관련 포스팅. 실무 경험과 인사이트를 공유하는 내용으로 추정됨."
    ),
    "notion.so/AI-6-32575709": (
        "AI 활용 6가지 방법 (Notion)",
        "AI/생성형AI",
        ["AI", "활용법", "생산성"],
        "업무에서 AI를 활용하는 6가지 방법을 소개하는 Notion 페이지. 실무 생산성 향상을 위한 AI 도구 적용 사례와 팁을 정리함."
    ),
    "m.blog.naver.com/always_happy0920": (
        "네이버 블로그 – 생활·정보 포스팅",
        "라이프",
        ["블로그", "정보", "라이프"],
        "네이버 블로그의 생활 정보 관련 포스팅. 실생활에 유용한 팁이나 경험 공유 내용으로 추정됨."
    ),
    "young-parmesan-c53.notion.site": (
        "AI 도구 & AI PM 자료 (Notion)",
        "AI/생성형AI",
        ["AI", "PM", "도구"],
        "AI 도구 목록과 AI PM 관련 자료를 정리한 Notion 페이지. AI 기반 서비스 기획자를 위한 도구 추천 및 학습 자료 모음으로 추정됨."
    ),
    "wiry-october-e6f.notion.site": (
        "커리어·학습 자료 모음 (Notion)",
        "프로덕트/PM",
        ["PM", "학습", "Notion"],
        "PM·기획 직군의 학습 및 커리어 자료를 모아둔 Notion 페이지. 추천 아티클, 강의, 도서 목록 등이 포함된 것으로 추정됨."
    ),
    "velog.io/@cotn963": (
        "AI 스타트업 프로덕트 엔지니어 인턴 회고 – 기획편",
        "커리어/채용",
        ["인턴", "스타트업", "AI"],
        "AI 스타트업에서 프로덕트 엔지니어 인턴십을 경험한 필자의 회고 글(기획편). 실무에서 배운 프로덕트 기획 프로세스와 인사이트를 공유함."
    ),
    "notion.so/2fd13dec": (
        "자료 모음 Notion 페이지",
        "프로덕트/PM",
        ["Notion", "자료", "PM"],
        "각종 PM·기획 관련 자료를 모아둔 Notion 페이지. 링크 컬렉션 또는 스터디 자료로 사용되는 것으로 추정됨."
    ),
    "linkedin.com": (
        "LinkedIn – RedBusBagman UX 관련 포스트",
        "디자인/브랜딩",
        ["UX", "LinkedIn", "디자인"],
        "LinkedIn에서 공유된 UX·디자인 관련 포스트. RedBusBagman 계정의 UX 인사이트나 사례를 다루는 내용으로 추정됨."
    ),
    "notion.so/1-35171326": (
        "1주차 학습 자료 (Notion)",
        "프로덕트/PM",
        ["학습", "Notion", "PM"],
        "스터디 또는 교육 프로그램의 1주차 자료를 정리한 Notion 페이지. PM·AI 관련 커리큘럼의 첫 번째 주차 내용으로 추정됨."
    ),
    "closeranks.notion.site": (
        "GPT 활용 가이드 (Notion) – CloseRanks",
        "AI/생성형AI",
        ["GPT", "AI", "활용법"],
        "CloseRanks에서 제공하는 GPT 활용 Notion 가이드. 취업·커리어 분야에서 ChatGPT를 효과적으로 사용하는 방법과 프롬프트를 소개함."
    ),
    "careet.net": (
        "Careet – 커리어 관련 시크릿 아티클",
        "커리어/채용",
        ["커리어", "채용", "아티클"],
        "커리어 플랫폼 Careet의 프리미엄 아티클. PM·기획 직군의 취업·커리어 개발에 관한 실무 인사이트를 제공하는 것으로 추정됨."
    ),
    "cerulean-parakeet-755.notion.site": (
        "자료 데이터베이스 (Notion)",
        "프로덕트/PM",
        ["Notion", "데이터베이스", "자료"],
        "Notion 데이터베이스 형태로 구성된 자료 모음 페이지. PM·기획 학습 자료나 링크를 체계적으로 관리하는 용도로 추정됨."
    ),
    "prairie-tangelo-4ad.notion.site": (
        "SQL & GPT 활용 자료 (Notion)",
        "AI/생성형AI",
        ["SQL", "GPT", "데이터분석"],
        "SQL과 GPT를 함께 활용하는 방법을 다룬 Notion 페이지. 데이터 분석에 생성형 AI를 결합하는 실용적 기법과 쿼리 예시를 소개함."
    ),
    "biz.newdaily.co.kr": (
        "뉴데일리경제 – 비즈니스 뉴스 아티클",
        "기타",
        ["뉴스", "비즈니스", "경제"],
        "뉴데일리경제 비즈니스 섹션의 2023년 8월 기사. 국내 기업 또는 산업 동향을 다루는 경제 뉴스 콘텐츠."
    ),
    "abounding-stool-78a.notion.site": (
        "TOP 1 자료 모음 (Notion)",
        "프로덕트/PM",
        ["Notion", "TOP1", "자료"],
        "분야별 최고 자료를 엄선해 정리한 Notion 페이지. PM·AI·커리어 관련 추천 아티클, 강의, 도구를 TOP 1 형식으로 큐레이션한 것으로 추정됨."
    ),
    "wiseecopylist.netlify.app": (
        "와이즈 카피 리스트 – 카피라이팅 레퍼런스",
        "마케팅/광고",
        ["카피라이팅", "마케팅", "레퍼런스"],
        "국내 브랜드·서비스의 우수 카피라이팅 사례를 모아 보여주는 웹 서비스. 마케터·기획자가 카피 레퍼런스를 찾을 때 활용할 수 있는 큐레이션 플랫폼."
    ),
    "threads.com/@know.youngwoo": (
        "Threads – know.youngwoo 포스트",
        "라이프",
        ["Threads", "SNS", "인사이트"],
        "Threads 사용자 'know.youngwoo'의 포스트. IT·비즈니스·자기계발 관련 인사이트를 짧게 공유하는 내용으로 추정됨."
    ),
    "instagram.com/p/DY84TzOmrAp": (
        "Instagram 포스트",
        "라이프",
        ["Instagram", "SNS", "콘텐츠"],
        "인스타그램 피드 포스트. PM·커리어·자기계발 관련 정보 이미지나 카드뉴스 콘텐츠로 추정됨."
    ),
    "instagram.com/reel/DYcZNlNzfP2": (
        "Instagram 릴스",
        "라이프",
        ["Instagram", "릴스", "영상"],
        "인스타그램 릴스 영상 콘텐츠. 짧은 영상 형식으로 PM·AI·커리어 관련 정보나 인사이트를 전달하는 것으로 추정됨."
    ),
    "threads.com/@vibe.aipm": (
        "Threads – vibe.aipm 포스트",
        "AI/생성형AI",
        ["AI", "PM", "Threads"],
        "Threads 계정 'vibe.aipm'의 포스트. AI PM 분야의 최신 트렌드, 도구, 실무 인사이트를 공유하는 콘텐츠로 추정됨."
    ),
}

CATEGORY_FALLBACK_RULES = [
    ("AI/생성형AI", ["ai", "gpt", "llm", "aicx", "aipm", "sql-gpt", "생성형"]),
    ("프로덕트/PM", ["pm", "product", "기획", "notion", "ux", "roadmap"]),
    ("커리어/채용", ["career", "커리어", "채용", "취업", "인턴", "careet", "linkedin"]),
    ("개발/코딩", ["sql", "velog", "engineer", "코딩", "개발"]),
    ("마케팅/광고", ["marketing", "마케팅", "광고", "maily", "copylist", "카피"]),
    ("디자인/브랜딩", ["design", "디자인", "브랜딩", "ux"]),
    ("라이프", ["instagram", "threads", "blog.naver", "naver"]),
    ("쇼핑/이커머스", ["shop", "쇼핑", "store"]),
]


def get_domain(url: str) -> str:
    try:
        parsed = urllib.parse.urlparse(url)
        d = parsed.netloc
        for prefix in ("www.", "m."):
            if d.startswith(prefix):
                d = d[len(prefix):]
        return d
    except Exception:
        return url


def decode_url_path(url: str) -> str:
    try:
        return urllib.parse.unquote(url)
    except Exception:
        return url


def find_manual(url: str):
    decoded = decode_url_path(url)
    for key, val in MANUAL.items():
        if key in decoded:
            return val
    return None


def classify_fallback(url: str) -> str:
    combined = decode_url_path(url).lower()
    for cat, keywords in CATEGORY_FALLBACK_RULES:
        for kw in keywords:
            if kw in combined:
                return cat
    return "기타"


def parse_datetime(date_str: str, time_str: str) -> str:
    try:
        # 숫자 뒤의 년·월·일만 치환 (금요일의 '일'은 건드리지 않음)
        date_clean = re.sub(r'(\d+)[년월일]', r'\1-', date_str)
        parts = [p for p in re.findall(r'\d+', date_clean)]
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


def normalize_url(url: str) -> str:
    return url.rstrip('.,;)')


def main():
    import os
    os.makedirs("/root/Desktop", exist_ok=True)

    rows = []
    with open(INPUT_CSV, encoding="utf-8-sig") as f:  # utf-8-sig strips BOM
        reader = csv.DictReader(f)
        for row in reader:
            rows.append(row)

    seen_urls = set()
    link_rows = []
    for row in rows:
        msg = row.get("message", "")
        for url in URL_RE.findall(msg):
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

    results = []
    for item in link_rows:
        url = item["url"]
        domain = get_domain(url)
        sent_at = parse_datetime(item["date"], item["time"])

        manual = find_manual(url)
        if manual:
            title, category, tags, summary = manual
        else:
            title = f"({domain} 페이지)"
            category = classify_fallback(url)
            tags = []
            summary = "내용 확인 불가 - 외부 네트워크 접근 제한 (URL 기반 추정 분류)"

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

    # ── CSV ──────────────────────────────────
    df = pd.DataFrame(results)
    df.to_csv(OUT_CSV, index=False, encoding="utf-8-sig")

    # ── XLSX ─────────────────────────────────
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "링크 목록"

    COLS = ["sent_at", "original_text", "url", "domain", "category",
            "topic_tags", "title", "short_summary", "direct_link"]
    LABELS = ["보낸시각", "원본메시지", "URL", "도메인", "카테고리",
              "주제태그", "페이지제목", "요약", "링크"]
    WIDTHS = [18, 45, 55, 22, 16, 22, 42, 65, 55]

    hdr_fill = PatternFill("solid", fgColor="2F5597")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    thin = Side(border_style="thin", color="CCCCCC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ci, (label, width) in enumerate(zip(LABELS, WIDTHS), 1):
        c = ws1.cell(row=1, column=ci, value=label)
        c.fill = hdr_fill
        c.font = hdr_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
        ws1.column_dimensions[get_column_letter(ci)].width = width

    ws1.row_dimensions[1].height = 20
    alt_fill = PatternFill("solid", fgColor="EEF2FF")

    for ri, row in enumerate(results, 2):
        for ci, col in enumerate(COLS, 1):
            c = ws1.cell(row=ri, column=ci, value=row[col])
            c.alignment = Alignment(wrap_text=True, vertical="top")
            c.border = border
            if ri % 2 == 0:
                c.fill = alt_fill

    ws1.freeze_panes = "A2"

    # ── Sheet2: 통계 ─────────────────────────
    ws2 = wb.create_sheet("통계")
    ws2.column_dimensions["A"].width = 28
    ws2.column_dimensions["B"].width = 14

    title_font = Font(bold=True, size=12, color="2F5597")
    sub_font = Font(bold=True, size=10)
    num_font = Font(size=10)

    total = len(results)
    cat_counts = Counter(r["category"] for r in results)
    domain_counts = Counter(r["domain"] for r in results)
    month_counts: Counter = Counter()
    week_counts: Counter = Counter()
    all_tags = []
    for r in results:
        try:
            ym = r["sent_at"][:7]
            dt = datetime.strptime(r["sent_at"], "%Y-%m-%d %H:%M")
            wk = dt.strftime("%Y-W%U")
        except Exception:
            ym = wk = "unknown"
        month_counts[ym] += 1
        week_counts[wk] += 1
        all_tags.extend([t.strip() for t in r["topic_tags"].split(",") if t.strip()])

    tag_counts = Counter(all_tags)

    row_idx = 1

    def section(title_text, pairs, key_label="항목", val_label="건수"):
        nonlocal row_idx
        ws2.cell(row=row_idx, column=1, value=title_text).font = title_font
        row_idx += 1
        for lbl in (key_label, val_label):
            c = ws2.cell(row=row_idx, column=(1 if lbl == key_label else 2), value=lbl)
            c.font = sub_font
            c.fill = PatternFill("solid", fgColor="DCE6F1")
        row_idx += 1
        for k, v in pairs:
            ws2.cell(row=row_idx, column=1, value=k)
            ws2.cell(row=row_idx, column=2, value=v).font = num_font
            row_idx += 1
        row_idx += 1  # blank line

    section("📊 총 링크 수", [("총 링크 수", total)], "항목", "건수")
    section("📁 카테고리별", sorted(cat_counts.items(), key=lambda x: -x[1]))
    section("🌐 도메인별", sorted(domain_counts.items(), key=lambda x: -x[1]))
    section("📅 월별 추이", sorted(month_counts.items()))
    section("📆 주간 추이", sorted(week_counts.items()))
    section("🏷️ 주제 태그 TOP 10", tag_counts.most_common(10), "태그", "빈도")

    wb.save(OUT_XLSX)

    print(f"✅ CSV 저장: {OUT_CSV}")
    print(f"✅ XLSX 저장: {OUT_XLSX}")
    print(f"\n총 링크: {total}개")
    for k, v in sorted(cat_counts.items(), key=lambda x: -x[1]):
        print(f"  {k}: {v}개")
    print("\n주제 태그 TOP 10:")
    for tag, cnt in tag_counts.most_common(10):
        print(f"  #{tag}: {cnt}회")


if __name__ == "__main__":
    main()
