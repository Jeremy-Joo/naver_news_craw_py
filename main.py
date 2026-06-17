import argparse
import os
import re
import sys
import time
from datetime import datetime, timedelta
from typing import List, Dict, Optional
from collections import Counter

import requests
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl.utils import get_column_letter

# 출력이 리다이렉트되면 cp949로 인코딩되어 이모지에서 UnicodeEncodeError가 나므로
# UTF-8로 강제하고, 그래도 안 되는 문자는 ?로 대체해 크래시를 막는다
for _stream in (sys.stdout, sys.stderr):
    if _stream and hasattr(_stream, "reconfigure"):
        try:
            _stream.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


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
DEFAULT_DELAY = 0.3  # 요청 간 대기(초). 네이버 차단 방지용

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

def progress_clear(width: int = 120):
    # 진행률 라인을 지우고 커서를 줄 처음으로(경고 메시지 출력 전용)
    sys.stdout.write("\r" + (" " * width) + "\r")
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

def parse_date_or_range_line(line: str) -> List[str]:
    # 허용 형식: 단일 날짜(20260413, 2026-04-13) / 범위(20260101-20260105, 2026-01-01~2026-01-05)
    line = re.sub(r"\s+", "", line.strip())

    try:
        return [normalize_date_str(line)]
    except ValueError:
        pass

    if "~" in line:
        a, b = line.split("~", 1)
    else:
        m = re.fullmatch(r"(\d{8})-(\d{8})", line)
        if not m:
            raise ValueError(
                f"날짜/범위 형식 오류: {line} "
                "(예: 20260413, 20260101-20260105, 2026-01-01~2026-01-05)"
            )
        a, b = m.groups()
    return daterange(normalize_date_str(a), normalize_date_str(b))

def parse_range_string(range_str: str) -> List[str]:
    return parse_date_or_range_line(range_str)

def parse_ranges_file(path: str) -> List[str]:
    all_dates: List[str] = []
    with open(path, "r", encoding="utf-8") as f:
        for raw in f:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            all_dates.extend(parse_date_or_range_line(line))
    return sorted(set(all_dates))

# ========================================
# 단어 빈도 분석
# ========================================
# 제목에서 의미 없는 흔한 단어(불용어)
STOPWORDS = {
    "것", "등", "수", "더", "새", "첫", "안", "왜", "또", "내", "위해", "통해",
    "오늘", "올해", "내년", "지난해", "이번", "지난", "관련", "대한", "위한",
    "포토", "사진", "영상", "속보", "단독", "종합", "기자", "뉴스", "오늘의",
    # 지면 코너명(주제가 아닌 단어)
    "사설", "기고", "칼럼", "부고", "별세", "인사", "동정", "만평",
}

# 단어 끝의 조사 제거용(긴 것부터 검사)
JOSA_SUFFIXES = (
    "에서", "까지", "부터", "으로", "에게", "한테", "보다", "마저", "조차",
    "은", "는", "이", "가", "을", "를", "에", "의", "도", "로", "와", "과", "만",
)

def tokenize_title(title: str) -> List[str]:
    tokens = re.findall(r"[가-힣A-Za-z0-9]+", title)
    out: List[str] = []
    for t in tokens:
        t = t.lower()
        for suf in JOSA_SUFFIXES:
            # 떼고 나서 2글자 이상 남을 때만 조사로 간주(예: "회의"→"회" 방지)
            if t.endswith(suf) and len(t) - len(suf) >= 2:
                t = t[: -len(suf)]
                break
        if len(t) < 2 or t.isdigit() or t in STOPWORDS:
            continue
        out.append(t)
    return out

def build_word_stats(articles: List[Dict], top_n: int = 100) -> pd.DataFrame:
    presses: List[str] = []  # 수집 순서 유지
    per_press: Dict[str, Counter] = {}
    total: Counter = Counter()

    for art in articles:
        press = art["press"]
        if press not in per_press:
            per_press[press] = Counter()
            presses.append(press)
        for w in tokenize_title(art["title"]):
            per_press[press][w] += 1
            total[w] += 1

    rows = []
    for word, cnt in total.items():
        if cnt < 2:
            continue
        counts = [per_press[p].get(word, 0) for p in presses]
        press_cnt = sum(1 for c in counts if c > 0)
        rows.append([word, press_cnt, cnt] + counts)

    # 전체 빈도 높은 단어 우선, 같으면 많은 신문사에 공통 등장한 순
    rows.sort(key=lambda r: (-r[2], -r[1], r[0]))
    return pd.DataFrame(rows[:top_n], columns=["단어", "신문사수", "전체빈도"] + presses)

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

def apply_table_ui(ws):
    # 머리글 자동 필터(클릭 정렬/필터) + 첫 행 틀 고정
    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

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

def load_existing_articles(filename: str) -> List[Dict]:
    # 기존 파일의 ALL 시트에서 기사 목록 복원(형식이 다르면 빈 목록)
    try:
        df = pd.read_excel(filename, sheet_name="ALL", dtype=str)
    except Exception:
        return []
    needed = {"press", "title", "url"}
    if not needed.issubset(df.columns):
        return []

    out: List[Dict] = []
    for _, row in df.iterrows():
        out.append({
            "press": str(row["press"]),
            "title": str(row["title"]),
            "url": str(row["url"]),
        })
    return out

def write_workbook(df: pd.DataFrame, articles: List[Dict], filename: str, link_on_title: bool,
                   rankings: Optional[List[Dict]] = None,
                   office_top: Optional[List[Dict]] = None):
    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        # 많이본뉴스 sheet: 전체 언론사별 가장 많이 본 기사 1건(최근 1시간 집계 스냅샷)
        if office_top:
            top_df = pd.DataFrame(office_top)[["press", "title", "url", "collected_at"]]
            top_df.to_excel(writer, sheet_name="많이본뉴스", index=False)
            ws_top = writer.book["많이본뉴스"]
            apply_hyperlinks(ws_top, link_on_title=link_on_title)
            autofit_worksheet_columns(ws_top)
            apply_table_ui(ws_top)

        # 랭킹 sheet: 신문사별 많이 본 뉴스 TOP 20 (조회수순)
        if rankings:
            rank_df = pd.DataFrame(rankings)[["press", "rank", "views", "title", "url"]]
            rank_df.to_excel(writer, sheet_name="랭킹", index=False)
            ws_rank = writer.book["랭킹"]
            apply_hyperlinks(ws_rank, link_on_title=link_on_title)
            autofit_worksheet_columns(ws_rank)
            apply_table_ui(ws_rank)

        # 단어분석 sheet: 신문사별 공통 단어 빈도
        word_df = build_word_stats(articles)
        if not word_df.empty:
            word_df.to_excel(writer, sheet_name="단어분석", index=False)
            ws_words = writer.book["단어분석"]
            autofit_worksheet_columns(ws_words)
            apply_table_ui(ws_words)

        # per-press sheets (신문사명이 시트명이므로 no/title/url만)
        for press_name, group in df.groupby("press"):
            sheet = str(press_name)[:31]
            press_df = group[["title", "url"]].copy()
            press_df.insert(0, "no", range(1, len(press_df) + 1))
            press_df.to_excel(writer, sheet_name=sheet, index=False)
            ws = writer.book[sheet]
            apply_hyperlinks(ws, link_on_title=link_on_title)
            autofit_worksheet_columns(ws)
            apply_table_ui(ws)

        # ALL sheet (맨 뒤)
        df.to_excel(writer, sheet_name="ALL", index=False)
        ws_all = writer.book["ALL"]
        apply_hyperlinks(ws_all, link_on_title=link_on_title)
        autofit_worksheet_columns(ws_all)
        apply_table_ui(ws_all)

def save_articles_to_excel(articles: List[Dict], date_str: str, link_on_title: bool = True,
                           rankings: Optional[List[Dict]] = None,
                           office_top: Optional[List[Dict]] = None) -> Optional[str]:
    if not articles:
        return None

    filename = f"naver_news_all_{date_str}.xlsx"

    # 같은 날짜 파일이 이미 있으면 기존 기사와 병합(URL 기준 중복 제거, 새 기사만 추가)
    if os.path.exists(filename):
        existing = load_existing_articles(filename)
        if existing:
            known = {a["url"] for a in existing}
            new_only = [a for a in articles if a["url"] not in known]
            articles = existing + new_only
            print(f"ℹ 기존 파일 병합: 기존 {len(existing)}개 + 신규 {len(new_only)}개 = 총 {len(articles)}개")

    df = pd.DataFrame(articles)
    df.insert(0, "no", range(1, len(df) + 1))
    df = df[["no", "press", "title", "url"]]

    try:
        write_workbook(df, articles, filename, link_on_title, rankings=rankings, office_top=office_top)
        return filename
    except PermissionError:
        # 파일이 엑셀 등에서 열려 있어 잠긴 경우: 번호를 붙인 새 파일로 저장
        for n in range(2, 100):
            alt = f"naver_news_all_{date_str}_{n}.xlsx"
            if os.path.exists(alt):
                continue
            try:
                write_workbook(df, articles, alt, link_on_title, rankings=rankings, office_top=office_top)
                print(f"⚠ {filename} 파일이 열려 있어 쓸 수 없습니다 → {alt}(으)로 저장했습니다.")
                return alt
            except PermissionError:
                continue
        raise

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
    session: requests.Session,
    oid: str,
    date: str,
    max_page: int,
    timeout: int,
    delay: float,
    d_idx: int,
    d_total: int,
    o_idx: int,
    o_total: int,
    progress_width: int = 120,
) -> List[Dict]:
    base_url = "https://news.naver.com/main/list.naver"
    target_prefix = f"https://n.news.naver.com/mnews/article/{oid}"
    press_name = OID_TO_NAME.get(oid, oid)

    by_url: Dict[str, Dict] = {}
    last_added = 0

    for page in range(1, max_page + 1):
        progress_line(
            f"[{d_idx}/{d_total}] {date} | "
            f"[{o_idx}/{o_total}] {press_name}({oid}) | "
            f"page {page}/{max_page} | found {len(by_url)} (+{last_added})",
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
            resp = session.get(base_url, params=params, timeout=timeout)
        except requests.RequestException as e:
            progress_clear(progress_width)
            print(f"⚠ 요청 실패: {press_name}({oid}) {date} page {page} - {e} (해당 신문사 수집 중단)")
            return list(by_url.values())

        if resp.status_code != 200:
            progress_clear(progress_width)
            print(f"⚠ HTTP {resp.status_code}: {press_name}({oid}) {date} page {page} (해당 신문사 수집 중단)")
            return list(by_url.values())

        soup = BeautifulSoup(resp.text, "html.parser")
        before = len(by_url)

        for a in soup.find_all("a", href=True):
            href = to_absolute_nnews_url(a["href"])
            if not href.startswith(target_prefix):
                continue

            title = a.get_text(strip=True)
            if not title:
                continue

            existing = by_url.get(href)
            if existing:
                # 같은 기사를 가리키는 링크가 여러 개일 때 더 긴 텍스트를 제목으로 채택
                if len(title) > len(existing["title"]):
                    existing["title"] = title
                continue

            by_url[href] = {
                "date": date,
                "oid": oid,
                "press": press_name,
                "page": page,
                "title": title,
                "url": href,
            }

        last_added = len(by_url) - before
        if last_added == 0:
            break

        if delay > 0:
            time.sleep(delay)

    return list(by_url.values())

def crawl_press_ranking(session: requests.Session, oid: str, date: str, timeout: int) -> List[Dict]:
    # 신문사별 '많이 본 뉴스' TOP 20 (조회수는 신문사에 따라 미제공일 수 있음)
    url = f"https://media.naver.com/press/{oid}/ranking"
    press_name = OID_TO_NAME.get(oid, oid)

    try:
        resp = session.get(url, params={"type": "popular", "date": date}, timeout=timeout)
    except requests.RequestException as e:
        progress_clear()
        print(f"⚠ 랭킹 요청 실패: {press_name}({oid}) {date} - {e}")
        return []
    if resp.status_code != 200:
        progress_clear()
        print(f"⚠ 랭킹 HTTP {resp.status_code}: {press_name}({oid}) {date}")
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    out: List[Dict] = []
    for a in soup.find_all("a", href=True):
        if f"/article/{oid}/" not in a["href"]:
            continue
        title_el = a.find("strong", class_="list_title")
        if not title_el:
            continue

        rank_el = a.find("em", class_="list_ranking_num")
        rank_text = rank_el.get_text(strip=True) if rank_el else ""
        rank = int(rank_text) if rank_text.isdigit() else len(out) + 1

        views = None
        view_el = a.find("span", class_="list_view")
        if view_el:
            m = re.search(r"[\d,]+", view_el.get_text())
            if m:
                views = int(m.group().replace(",", ""))

        out.append({
            "press": press_name,
            "rank": rank,
            "views": views,
            "title": title_el.get_text(strip=True),
            "url": a["href"].split("?")[0],
        })

    out.sort(key=lambda r: r["rank"])
    return out

def crawl_office_top_articles(session: requests.Session, timeout: int) -> List[Dict]:
    # officeList 페이지의 '언론사별 가장 많이 본 뉴스'(최근 1시간 집계, 언론사당 1건, 전체 언론사)
    url = "https://news.naver.com/main/officeList.naver"
    try:
        resp = session.get(url, timeout=timeout)
    except requests.RequestException as e:
        print(f"⚠ 많이본뉴스 요청 실패: {e}")
        return []
    if resp.status_code != 200:
        print(f"⚠ 많이본뉴스 HTTP {resp.status_code}")
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    section = soup.find("div", class_=lambda c: c and "_officeTopRanking" in c)
    if not section:
        print("⚠ 많이본뉴스 영역을 찾지 못했습니다(페이지 구조 변경 가능성)")
        return []

    collected_at = datetime.now().strftime("%Y-%m-%d %H:%M")
    out: List[Dict] = []
    for li in section.find_all("li"):
        tit = li.find("a", class_=lambda c: c and "list_tit" in c)
        press_a = li.find("a", class_=lambda c: c and "list_press" in c)
        if not tit or not press_a:
            continue
        m = re.search(r"officeId=(\d+)", press_a.get("href", ""))
        out.append({
            "press": press_a.get_text(strip=True),
            "oid": m.group(1) if m else "",
            "title": tit.get_text(strip=True),
            "url": tit["href"].split("?")[0],
            "collected_at": collected_at,
        })
    return out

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

    # exe로 빌드된 경우 exe 폴더, 스크립트면 스크립트 폴더 → 그다음 현재 폴더 순으로 탐색
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(os.path.abspath(sys.executable))
    else:
        base_dir = os.path.dirname(os.path.abspath(argv[0]))

    for d in (base_dir, os.getcwd()):
        dates_path = os.path.join(d, DEFAULT_DATES_FILE)
        if os.path.exists(dates_path):
            print(f"ℹ 날짜 파일 사용: {dates_path}")
            return parse_ranges_file(dates_path)

    print(f"ℹ {DEFAULT_DATES_FILE} 파일이 없어 오늘 날짜만 수집합니다.")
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
    parser.add_argument("--delay", type=float, default=DEFAULT_DELAY, help="페이지 요청 간 대기 시간(초)")
    parser.add_argument("--link-on-title", action="store_true")
    parser.add_argument("--oids", nargs="*", default=list(OID_TO_NAME.keys()))
    parser.add_argument("--progress-width", type=int, default=120, help="진행률 라인 폭")
    parser.add_argument("--summary", action="store_true", help="날짜별 신문사 수집 요약 출력")
    parser.add_argument("--no-ranking", action="store_true", help="신문사별 많이 본 뉴스(랭킹) 시트 생략")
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
    print(f"- max_page: {args.max_page}, timeout: {args.timeout}s, delay: {args.delay}s")
    print("========================================")
    print("진행중에는 같은 줄이 계속 갱신됩니다.\n")

    session = requests.Session()
    session.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    })

    total_files = 0
    t0_all = time.time()

    # 언론사별 가장 많이 본 뉴스(실시간 1시간 집계 스냅샷)는 실행 시점 데이터라
    # 한 번만 수집하고 오늘 날짜 파일에만 넣는다
    today = get_today_str()
    office_top: List[Dict] = []
    if not args.no_ranking and today in dates:
        office_top = crawl_office_top_articles(session, args.timeout)
        if office_top:
            print(f"ℹ 언론사별 가장 많이 본 뉴스 {len(office_top)}건 수집 (오늘 날짜 파일에 포함)")

    for d_idx, date in enumerate(dates, 1):
        t0 = time.time()
        all_articles: List[Dict] = []
        per_press_counter = Counter()

        for o_idx, oid in enumerate(args.oids, 1):
            arts = crawl_naver_paper_one_press(
                session=session,
                oid=oid,
                date=date,
                max_page=args.max_page,
                timeout=args.timeout,
                delay=args.delay,
                d_idx=d_idx,
                d_total=len(dates),
                o_idx=o_idx,
                o_total=len(args.oids),
                progress_width=args.progress_width,
            )
            all_articles.extend(arts)
            per_press_counter[OID_TO_NAME.get(oid, oid)] += len(arts)

        rankings: List[Dict] = []
        if not args.no_ranking:
            for o_idx, oid in enumerate(args.oids, 1):
                progress_line(
                    f"[{d_idx}/{len(dates)}] {date} | 랭킹 [{o_idx}/{len(args.oids)}] {OID_TO_NAME.get(oid, oid)}",
                    width=args.progress_width
                )
                rankings.extend(crawl_press_ranking(session, oid, date, args.timeout))
                if args.delay > 0:
                    time.sleep(args.delay)

        progress_done(
            f"[{d_idx}/{len(dates)}] {date} | 수집 완료: {len(all_articles)}개 → 엑셀 저장 중...",
            width=args.progress_width
        )

        filename = save_articles_to_excel(all_articles, date_str=date, link_on_title=args.link_on_title,
                                          rankings=rankings,
                                          office_top=office_top if date == today else None)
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

def pause_if_frozen():
    # exe(PyInstaller)로 실행하면 종료 시 콘솔 창이 바로 닫히므로 결과 확인용 대기
    if getattr(sys, "frozen", False):
        try:
            input("\n종료하려면 Enter 키를 누르세요...")
        except EOFError:
            pass

if __name__ == "__main__":
    try:
        main()
    finally:
        pause_if_frozen()
