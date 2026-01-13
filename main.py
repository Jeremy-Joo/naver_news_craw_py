import argparse
import os
import re
import sys
import time
from datetime import datetime, timedelta
from typing import List, Dict, Set, Optional
from collections import Counter

import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl.utils import get_column_letter


# ----------------------------------------
# 1) oid -> 신문사 이름 매핑
# ----------------------------------------
OID_TO_NAME = {
    "032": "경향신문",
    "015": "한국경제",
    "023": "조선일보",
    "009": "매일경제",
    "008": "머니투데이",
    "011": "서울경제",
    "029": "디지털타임스",
    "030": "전자신문",
}

DEFAULT_DATES_FILE = "dates.txt"
DEFAULT_MAX_PAGE = 5
DEFAULT_TIMEOUT = 10

# ========================================
# 콘솔: 한 줄 진행률 표시(B 방식)
# ========================================
def progress_line(msg: str, width: int = 120):
    s = msg if len(msg) <= width else (msg[: width - 3] + "...")
    sys.stdout.write("\r" + s.ljust(width))
    sys.stdout.flush()

def progress_done(msg: str = "", width: int = 120):
    # 마지막 라인도 width만큼 덮어써서 잔상 제거 후 줄바꿈
    if msg:
        progress_line(msg, width=width)
    else:
        sys.stdout.write("\r" + (" " * width))
        sys.stdout.flush()
        sys.stdout.write("\r")
    sys.stdout.write("\n")
    sys.stdout.flush()

# ========================================
# 날짜 유틸
# ========================================
def get_today_str() -> str:
    return datetime.today().strftime("%Y%m%d")

def normalize_date_str(s: str) -> str:
    s = s.strip().replace(".", "-").replace("/", "-")
    if re.fullmatch(r"\d{8}", s):
        return s
    m = re.fullmatch(r"(\d{4})-(\d{2})-(\d{2})", s)
    if m:
        return f"{m.group(1)}{m.group(2)}{m.group(3)}"
    raise ValueError(f"날짜 형식이 올바르지 않습니다: {s}")

def daterange(start_yyyymmdd: str, end_yyyymmdd: str) -> List[str]:
    start = datetime.strptime(start_yyyymmdd, "%Y%m%d")
    end = datetime.strptime(end_yyyymmdd, "%Y%m%d")
    if end < start:
        raise ValueError(f"종료일이 시작일보다 빠릅니다: {start_yyyymmdd} ~ {end_yyyymmdd}")
    out: List[str] = []
    cur = start
    while cur <= end:
        out.append(cur.strftime("%Y%m%d"))
        cur += timedelta(days=1)
    return out

def parse_range_string(range_str: str) -> List[str]:
    # "2026-01-01~2026-01-05" / "20260101-20260105" 모두 허용
    line = range_str.strip().replace("~", "-")
    line = re.sub(r"\s+", "", line)
    if "-" not in line:
        raise ValueError("범위는 반드시 시작-종료 형식이어야 합니다. 예: 20260101-20260105")
    a, b = line.split("-", 1)
    return daterange(normalize_date_str(a), normalize_date_str(b))

def parse_ranges_file(path: str) -> List[str]:
    all_dates: List[str] = []
    with open(path, "r", encoding="utf-8") as f:
        for raw in f:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            line = line.replace("~", "-")
            line = re.sub(r"\s+", "", line)
            if "-" in line:
                a, b = line.split("-", 1)
                all_dates.extend(daterange(normalize_date_str(a), normalize_date_str(b)))
            else:
                all_dates.append(normalize_date_str(line))
    return sorted(set(all_dates))

# ========================================
# 엑셀 유틸
# ========================================
def autofit_worksheet_columns(ws, min_width=8, max_width=80, padding=2):
    for col_idx, col in enumerate(ws.columns, 1):
        max_len = 0
        for cell in col:
            v = cell.value
            if v is None:
                continue
            length = len(str(v)) * 1.1
            if length > max_len:
                max_len = length
        ws.column_dimensions[get_column_letter(col_idx)].width = max(
            min_width, min(max_len + padding, max_width)
        )

def apply_hyperlinks(ws, link_on_title=False):
    headers = {cell.value: cell.col_idx for cell in ws[1]}
    col_url = headers.get("url")
    col_title = headers.get("title")
    if not col_url:
        return

    for row in range(2, ws.max_row + 1):
        cell_url = ws.cell(row=row, column=col_url)
        url_value = cell_url.value
        if not url_value:
            continue
        cell_url.hyperlink = url_value
        cell_url.style = "Hyperlink"

        if link_on_title and col_title:
            cell_title = ws.cell(row=row, column=col_title)
            if cell_title.value:
                cell_title.hyperlink = url_value
                cell_title.style = "Hyperlink"

def save_articles_to_excel(articles: List[Dict], date_str: str, link_on_title: bool = True) -> Optional[str]:
    if not articles:
        return None

    df = pd.DataFrame(articles)
    df.insert(0, "no", range(1, len(df) + 1))
    df = df[["no", "date", "oid", "press", "page", "title", "url", "summary"]]

    filename = f"naver_news_all_{date_str}.xlsx"

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        # ALL sheet
        df.to_excel(writer, sheet_name="ALL", index=False)
        ws_all = writer.book["ALL"]
        apply_hyperlinks(ws_all, link_on_title=link_on_title)
        autofit_worksheet_columns(ws_all)

        # per-press sheets
        for press_name, group in df.groupby("press"):
            sheet = str(press_name)[:31]
            group.to_excel(writer, sheet_name=sheet, index=False)
            ws = writer.book[sheet]
            apply_hyperlinks(ws, link_on_title=link_on_title)
            autofit_worksheet_columns(ws)

    return filename

# ========================================
# 크롤링
# ========================================
def to_absolute_nnews_url(href: str) -> str:
    """
    네이버가 상대경로를 주는 경우가 있어 보강.
    - "/mnews/article/..." -> "https://n.news.naver.com/mnews/article/..."
    """
    if href.startswith("/"):
        return "https://n.news.naver.com" + href
    return href

def crawl_naver_paper_one_press(
    oid: str,
    date: str,
    max_page: int,
    timeout: int,
    d_idx: int,
    d_total: int,
    o_idx: int,
    o_total: int,
    progress_width: int = 120,
) -> List[Dict]:
    base_url = "https://news.naver.com/main/list.naver"
    target_prefix = f"https://n.news.naver.com/mnews/article/{oid}"
    press_name = OID_TO_NAME.get(oid, oid)

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    }

    articles: List[Dict] = []
    seen_urls: Set[str] = set()
    last_added = 0

    for page in range(1, max_page + 1):
        progress_line(
            f"[{d_idx}/{d_total}] {date} | "
            f"[{o_idx}/{o_total}] {press_name}({oid}) | "
            f"page {page}/{max_page} | found {len(seen_urls)} (+{last_added})",
            width=progress_width
        )

        params = {
            "mode": "LPOD",
            "mid": "sec",
            "oid": oid,
            "listType": "paper",
            "date": date,
            "page": page,
        }

        try:
            resp = requests.get(base_url, params=params, headers=headers, timeout=timeout)
        except requests.RequestException:
            # 실패시 해당 신문사 중단
            return articles

        if resp.status_code != 200:
            return articles

        soup = BeautifulSoup(resp.text, "html.parser")
        before = len(seen_urls)

        for a in soup.find_all("a", href=True):
            href = to_absolute_nnews_url(a["href"])
            if not href.startswith(target_prefix):
                continue

            title = a.get_text(strip=True)
            if not title:
                continue

            if href in seen_urls:
                continue

            seen_urls.add(href)
            articles.append(
                {
                    "date": date,
                    "oid": oid,
                    "press": press_name,
                    "page": page,
                    "title": title,
                    "url": href,
                    "summary": "",
                }
            )

        last_added = len(seen_urls) - before
        if last_added == 0:
            break

    return articles

# ========================================
# 날짜 목록 결정 규칙(최종)
# ========================================
def resolve_dates(args, argv: List[str]) -> List[str]:
    """
    최종 규칙:
    - --range가 있으면: 그 범위 사용
    - --range가 없으면:
        - dates.txt가 있으면: 파일 읽기
        - dates.txt가 없으면: 오늘 날짜 1개만
    (즉, --max-page만 바꿔도 정상 실행됨)
    """
    if args.date_range:
        return parse_range_string(args.date_range)

    script_dir = os.path.dirname(os.path.abspath(argv[0]))
    dates_path = os.path.join(script_dir, DEFAULT_DATES_FILE)

    if os.path.exists(dates_path):
        return parse_ranges_file(dates_path)

    return [get_today_str()]

# ========================================
# 메인
# ========================================
def main():
    parser = argparse.ArgumentParser(
        description="네이버 지면기사 크롤링 → 날짜별 엑셀 생성 (진행률 한 줄 갱신)"
    )
    parser.add_argument(
        "--range", dest="date_range",
        help="날짜 범위 (예: 20260101-20260105 또는 2026-01-01~2026-01-05)"
    )
    parser.add_argument("--max-page", type=int, default=DEFAULT_MAX_PAGE)
    parser.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT)
    parser.add_argument("--link-on-title", action="store_true")
    parser.add_argument("--oids", nargs="*", default=list(OID_TO_NAME.keys()))
    parser.add_argument("--progress-width", type=int, default=120, help="진행률 라인 폭")
    parser.add_argument("--summary", action="store_true", help="날짜별 신문사 수집 요약 출력")
    args = parser.parse_args()

    try:
        dates = resolve_dates(args, sys.argv)
    except Exception as e:
        print(f"❌ 날짜 설정 오류: {e}")
        sys.exit(1)

    print("========================================")
    print("네이버 지면기사 크롤러 (최종 확정판)")
    print(f"- 날짜 개수: {len(dates)}")
    print(f"- 날짜: {dates[0]} ... {dates[-1]}" if len(dates) > 1 else f"- 날짜: {dates[0]}")
    print(f"- OID 개수: {len(args.oids)} / {args.oids}")
    print(f"- max_page: {args.max_page}, timeout: {args.timeout}s")
    print("========================================")
    print("진행중에는 같은 줄이 계속 갱신됩니다.\n")

    total_files = 0
    t0_all = time.time()

    for d_idx, date in enumerate(dates, 1):
        t0 = time.time()
        all_articles: List[Dict] = []
        per_press_counter = Counter()

        for o_idx, oid in enumerate(args.oids, 1):
            arts = crawl_naver_paper_one_press(
                oid=oid,
                date=date,
                max_page=args.max_page,
                timeout=args.timeout,
                d_idx=d_idx,
                d_total=len(dates),
                o_idx=o_idx,
                o_total=len(args.oids),
                progress_width=args.progress_width,
            )
            all_articles.extend(arts)
            if arts:
                per_press_counter[arts[0]["press"]] += len(arts)
            else:
                # 매핑만으로 press 이름 기록(0개라도)
                per_press_counter[OID_TO_NAME.get(oid, oid)] += 0

        progress_done(
            f"[{d_idx}/{len(dates)}] {date} | 수집 완료: {len(all_articles)}개 → 엑셀 저장 중...",
            width=args.progress_width
        )

        filename = save_articles_to_excel(all_articles, date_str=date, link_on_title=args.link_on_title)
        dt = time.time() - t0

        if filename:
            total_files += 1
            print(f"💾 저장 완료: {filename} (기사 {len(all_articles)}개, {dt:.1f}s)")
        else:
            print(f"⚠ 저장할 기사가 없습니다. (엑셀 생성 안 함, {dt:.1f}s)")

        if args.summary:
            print("— 신문사별 수집 요약 —")
            # 매핑 순서를 최대한 유지하며 출력
            for oid in args.oids:
                press = OID_TO_NAME.get(oid, oid)
                print(f"  - {press}: {per_press_counter.get(press, 0)}개")
            print()

    dt_all = time.time() - t0_all
    print(f"\n✅ 전체 완료: 생성된 엑셀 {total_files}개 / 날짜 {len(dates)}개 (총 {dt_all:.1f}s)")

if __name__ == "__main__":
    main()
