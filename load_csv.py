#!/usr/bin/env python3
"""
load_csv.py  –  kakaotalk_links.csv → SQLite 누적 적재
사용법:
    python load_csv.py                          # 기본 경로 CSV 사용
    python load_csv.py path/to/other.csv        # 파일 직접 지정
    python load_csv.py --stats                  # DB 통계만 출력
"""

import argparse
import csv
import os
import sqlite3
import sys
from pathlib import Path

DB_PATH      = Path(__file__).parent / "db" / "kakaotalk_links.db"
SCHEMA_PATH  = Path(__file__).parent / "db" / "schema.sql"
DEFAULT_CSV  = Path("/root/Desktop/kakaotalk_links.csv")

REQUIRED_COLS = {"url", "sent_at", "domain", "category", "topic_tags",
                 "title", "short_summary", "original_text"}


# ── DB 초기화 ────────────────────────────────────────────────────────────────

def init_db(conn: sqlite3.Connection) -> None:
    with open(SCHEMA_PATH, encoding="utf-8") as f:
        conn.executescript(f.read())
    conn.commit()


# ── CSV 적재 ─────────────────────────────────────────────────────────────────

def load_csv(csv_path: Path, conn: sqlite3.Connection) -> dict:
    if not csv_path.exists():
        sys.exit(f"[ERROR] 파일 없음: {csv_path}")

    with open(csv_path, encoding="utf-8-sig") as f:
        reader = csv.DictReader(f)
        rows = list(reader)

    if not rows:
        return {"total": 0, "inserted": 0, "skipped": 0}

    missing = REQUIRED_COLS - set(rows[0].keys())
    if missing:
        sys.exit(f"[ERROR] CSV에 필요한 컬럼 없음: {missing}")

    source_file = csv_path.name
    inserted = skipped = 0

    for row in rows:
        url = (row.get("url") or "").strip()
        if not url:
            continue

        try:
            conn.execute(
                """
                INSERT INTO links
                    (url, domain, sent_at, original_text, category,
                     topic_tags, title, short_summary, source_file)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    url,
                    row.get("domain", ""),
                    row.get("sent_at", ""),
                    row.get("original_text", ""),
                    row.get("category", ""),
                    row.get("topic_tags", ""),
                    row.get("title", ""),
                    row.get("short_summary", ""),
                    source_file,
                ),
            )
            inserted += 1
        except sqlite3.IntegrityError:
            # url UNIQUE 제약 위반 → 이미 존재하는 URL → 스킵
            skipped += 1

    conn.commit()
    return {"total": len(rows), "inserted": inserted, "skipped": skipped}


# ── 통계 출력 ─────────────────────────────────────────────────────────────────

def print_stats(conn: sqlite3.Connection) -> None:
    total = conn.execute("SELECT COUNT(*) FROM links").fetchone()[0]
    print(f"\n{'─'*40}")
    print(f"  DB 총 링크 수: {total}개")
    print(f"{'─'*40}")

    print("\n[카테고리별]")
    for row in conn.execute(
        "SELECT category, COUNT(*) c FROM links GROUP BY category ORDER BY c DESC"
    ):
        print(f"  {row[0] or '미분류':<18} {row[1]}개")

    print("\n[도메인별 TOP 10]")
    for row in conn.execute(
        "SELECT domain, COUNT(*) c FROM links GROUP BY domain ORDER BY c DESC LIMIT 10"
    ):
        print(f"  {row[0] or '-':<30} {row[1]}개")

    print("\n[월별 추이]")
    for row in conn.execute(
        "SELECT substr(sent_at,1,7) ym, COUNT(*) c FROM links "
        "WHERE sent_at != '' GROUP BY ym ORDER BY ym"
    ):
        print(f"  {row[0]}  {row[1]}개")

    print("\n[소스 파일별]")
    for row in conn.execute(
        "SELECT source_file, COUNT(*) c FROM links GROUP BY source_file ORDER BY c DESC"
    ):
        print(f"  {row[0] or '-':<35} {row[1]}개")
    print()


# ── main ─────────────────────────────────────────────────────────────────────

def main() -> None:
    parser = argparse.ArgumentParser(description="KakaoTalk 링크 CSV → SQLite 누적 적재")
    parser.add_argument("csv", nargs="?", default=str(DEFAULT_CSV), help="CSV 파일 경로")
    parser.add_argument("--stats", action="store_true", help="DB 통계만 출력")
    args = parser.parse_args()

    DB_PATH.parent.mkdir(parents=True, exist_ok=True)

    conn = sqlite3.connect(DB_PATH)
    conn.execute("PRAGMA journal_mode=WAL")   # 동시 읽기 안전
    conn.execute("PRAGMA foreign_keys=ON")

    init_db(conn)

    if args.stats:
        print_stats(conn)
        conn.close()
        return

    csv_path = Path(args.csv)
    print(f"▶  적재 시작: {csv_path.name}  →  {DB_PATH}")

    result = load_csv(csv_path, conn)
    print(f"   읽은 행:   {result['total']}개")
    print(f"   신규 추가: {result['inserted']}개  ✅")
    print(f"   중복 스킵: {result['skipped']}개  ⏭")

    print_stats(conn)
    conn.close()


if __name__ == "__main__":
    main()
