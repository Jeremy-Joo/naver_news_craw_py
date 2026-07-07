"""
네이버 지면뉴스 크롤러 통합판 (엑셀 + PDF + GUI)

실행 방법:
- 인자 없이 실행(더블클릭 포함)  → GUI 창이 열림
- 명령 인자를 주고 실행           → 콘솔 모드 (예: python main.py --range 20260701-20260703 --pdf)
- 콘솔 모드를 기본 설정으로 실행   → python main.py --cli  (dates.txt 또는 오늘 날짜)

주요 기능:
- 지면기사 목록 수집 → 엑셀 (많이본뉴스/랭킹/단어분석/의제비교/신문사별/ALL 시트)
- --pdf: 랭킹(많이 본 뉴스) 상위 기사 본문을 받아 날짜별 PDF 생성
- 지면 뉴스 제공 언론사 30곳 지원 (--oids all 또는 GUI 체크박스)
- 본문 요청 딜레이는 언론사 수에 비례해 자동(무작위 지터)
"""
import argparse
import contextlib
import json
import os
import queue
import random
import re
import sys
import threading
import time
from datetime import datetime, timedelta
from typing import List, Dict, Optional, Tuple
from collections import Counter

import requests
from requests.adapters import HTTPAdapter
try:
    from urllib3.util.retry import Retry
except ImportError:  # urllib3가 requests에 번들된 구버전 대비
    from requests.packages.urllib3.util.retry import Retry
from bs4 import BeautifulSoup
import pandas as pd
from openpyxl.utils import get_column_letter
from fpdf import FPDF
from fpdf.enums import WrapMode

import tkinter as tk
from tkinter import messagebox, scrolledtext, ttk


# ----------------------------------------
# 1) 지면 뉴스 제공 언론사 전체
# (officeList.naver 에서 '신문 게재 기사' 아이콘이 있는 언론사, 2026-07-05 확인)
# ----------------------------------------
PAPER_PRESS_GROUPS: Dict[str, Dict[str, str]] = {
    "종합": {
        "032": "경향신문", "005": "국민일보", "020": "동아일보", "021": "문화일보",
        "081": "서울신문", "022": "세계일보", "023": "조선일보", "025": "중앙일보",
        "028": "한겨레", "469": "한국일보",
    },
    "경제": {
        "009": "매일경제", "008": "머니투데이", "011": "서울경제", "277": "아시아경제",
        "018": "이데일리", "014": "파이낸셜뉴스", "015": "한국경제", "016": "헤럴드경제",
    },
    "IT": {
        "029": "디지털타임스", "030": "전자신문",
    },
    "매거진/전문지": {
        "353": "중앙SUNDAY", "640": "코리아중앙데일리", "044": "코리아헤럴드",
    },
    "지역": {
        "654": "강원도민일보", "087": "강원일보", "666": "경기일보", "658": "국제신문",
        "656": "대전일보", "088": "매일신문", "082": "부산일보",
    },
}
OID_TO_NAME: Dict[str, str] = {
    oid: name for group in PAPER_PRESS_GROUPS.values() for oid, name in group.items()
}

# 기본 수집 대상(기존 8곳) — 기본 실행 부하를 그대로 유지
DEFAULT_OIDS = ["032", "015", "023", "009", "008", "011", "029", "030"]

DEFAULT_DATES_FILE = "dates.txt"
DEFAULT_MAX_PAGE = 5
DEFAULT_TIMEOUT = 10
DEFAULT_DELAY = 0.3  # 목록/랭킹 요청 간 대기(초). 네이버 차단 방지용
DEFAULT_RETRIES = 3  # 일시적 오류 시 재시도 횟수
DEFAULT_BACKOFF = 0.5  # 재시도 간 대기 증가 계수(0.5 → 0.5s, 1.0s, 2.0s ...)
OUTPUT_ROOT = "뉴스"  # 엑셀 저장 최상위 폴더(아래에 월별 YYYYMM 하위 폴더 생성)

PDF_OUTPUT_ROOT = "뉴스_PDF"
DEFAULT_PDF_TOP = 20  # 신문사당 PDF 본문 최대 기사 수
KOREAN_FONT_PATH = r"C:\Windows\Fonts\malgun.ttf"
KOREAN_FONT_BOLD_PATH = r"C:\Windows\Fonts\malgunbd.ttf"

# 기사 본문 안에 섞여 나오는 이미지 캡션/동영상 영역 등 노이즈 제거용
BODY_NOISE_SELECTORS = ".end_photo_org, .img_desc, .vod_area, script, style"

# GUI에서 마지막으로 선택한 값(출력 옵션/날짜/신문사/PDF 옵션) 저장 파일
SETTINGS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "gui_settings.json")

# ========================================
# 본문 요청 딜레이(사용자 설정 없이 자동)
# ========================================
FEW_PRESS_MAX = 8  # 이 수 이하면 '적은' 언론사로 간주(기존 기본 8곳 기준)


def pick_body_delay(n_press: int) -> float:
    """본문 요청 간 대기 시간(초)을 무작위로 고른다.
    고정 간격은 기계 패턴이 뚜렷해 차단에 취약하므로 지터를 섞고,
    언론사가 많을수록(총 요청량이 클수록) 구간을 위로 올린다.
    - 8곳 이하: 1.2~1.4초 (평균 약 1.3초)
    - 9곳 이상: 수에 비례해 1.5초에서 2.3초 구간으로 상승 (30곳에서 상한)
    """
    if n_press <= FEW_PRESS_MAX:
        return random.uniform(1.2, 1.4)
    t = min(1.0, (n_press - FEW_PRESS_MAX) / 22)  # 9곳≈0.05 → 30곳=1.0
    lo = 1.5 + 0.5 * t
    return random.uniform(lo, min(lo + 0.3, 2.3))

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

# dates.txt 안에서 "key = value"로 지정할 수 있는 설정
#   파일키: (build_agenda_comparison 인자명, 변환함수)
AGENDA_SETTING_SPECS = {
    "common_ratio": ("common_min_ratio", float),   # 공통 의제로 볼 최소 신문사 비율(0~1)
    "agenda_top": ("top_per_press", int),           # 신문사별 단독 의제 최대 개수
    "min_freq": ("min_freq", int),                  # 잡음 제거용 최소 등장 횟수
}

def parse_ranges_file(path: str) -> List[str]:
    dates, _ = parse_dates_file(path)
    return dates

def parse_dates_file(path: str):
    """
    dates.txt를 읽어 (날짜목록, 의제설정)을 함께 반환한다.
    - 날짜/범위 줄: 20260617, 20260617-20260618, 2026-06-17~2026-06-18
    - 설정 줄    : common_ratio = 0.7  (= 가 있으면 설정으로 인식)
    - # 로 시작하거나 빈 줄은 무시
    """
    all_dates: List[str] = []
    settings: Dict = {}
    with open(path, "r", encoding="utf-8") as f:
        for raw in f:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            if line.startswith("["):       # [설정], [날짜] 같은 구역 헤더는 시각적 구분용 → 무시
                continue

            # 값 옆 인라인 주석 제거:  common_ratio = 0.5   # 설명  →  common_ratio = 0.5
            line = line.split("#", 1)[0].strip()
            if not line:
                continue

            # "=" 가 있으면 설정 줄로 처리(날짜/범위에는 = 가 없음)
            if "=" in line:
                key, _, val = line.partition("=")
                key, val = key.strip().lower(), val.strip()
                if key in AGENDA_SETTING_SPECS:
                    attr, caster = AGENDA_SETTING_SPECS[key]
                    try:
                        settings[attr] = caster(val)
                    except ValueError:
                        print(f"[경고] 설정 값 오류(무시): {line}")
                else:
                    print(f"[경고] 알 수 없는 설정(무시): {key}  "
                          f"(사용 가능: {', '.join(AGENDA_SETTING_SPECS)})")
                continue

            all_dates.extend(parse_date_or_range_line(line))

    return sorted(set(all_dates)), settings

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

def aggregate_word_counts(articles: List[Dict]):
    """
    기사 제목들을 토큰화해 단어 빈도를 집계한다.
    반환: (presses, per_press, total)
      - presses: 수집 순서를 유지한 신문사 목록
      - per_press: {신문사: Counter(단어->빈도)}
      - total: Counter(단어->전체빈도)
    """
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

    return presses, per_press, total

def build_word_stats(articles: List[Dict], top_n: int = 100) -> pd.DataFrame:
    presses, per_press, total = aggregate_word_counts(articles)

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

def build_agenda_comparison(articles: List[Dict], common_min_ratio: float = 0.5,
                            top_per_press: int = 15, min_freq: int = 2) -> pd.DataFrame:
    """
    신문사 간 '의제' 차이를 비교한다.
    - 공통 의제: 여러 신문사에 동시에 등장한 단어(다수 언론이 함께 다룬 주제)
    - 단독 의제: 특정 한 신문사에서만 등장한 단어(그 신문사만 주목한 주제)

    common_min_ratio: 공통으로 볼 최소 신문사 비율(0.5 = 전체의 절반 이상)
    top_per_press:    신문사별 단독 의제 최대 개수
    min_freq:         이 빈도 미만 단어는 잡음으로 제외
    """
    presses, per_press, total = aggregate_word_counts(articles)
    n_press = len(presses)
    if n_press == 0:
        return pd.DataFrame(columns=["구분", "신문사", "단어", "빈도", "신문사수"])

    # 단어별로 몇 개 신문사에 등장했는지
    word_press_cnt = {
        w: sum(1 for p in presses if per_press[p].get(w, 0) > 0)
        for w in total
    }

    rows = []

    # 1) 공통 의제: 다수 신문사 공통 등장
    common_threshold = max(2, int(round(n_press * common_min_ratio)))
    common = [
        (w, total[w], word_press_cnt[w])
        for w in total
        if word_press_cnt[w] >= common_threshold and total[w] >= min_freq
    ]
    # 많은 신문사에 등장한 순 → 전체빈도 순 → 가나다
    common.sort(key=lambda x: (-x[2], -x[1], x[0]))
    for w, cnt, pc in common:
        rows.append(["공통", "전체", w, cnt, pc])

    # 2) 신문사별 단독 의제: 해당 신문사에서만 등장한 단어
    for p in presses:
        solo = [
            (w, c) for w, c in per_press[p].items()
            if word_press_cnt[w] == 1 and c >= min_freq
        ]
        solo.sort(key=lambda x: (-x[1], x[0]))
        for w, c in solo[:top_per_press]:
            rows.append(["단독", p, w, c, 1])

    return pd.DataFrame(rows, columns=["구분", "신문사", "단어", "빈도", "신문사수"])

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
                   office_top: Optional[List[Dict]] = None,
                   agenda_opts: Optional[Dict] = None):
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

        # 의제비교 sheet: 공통 의제 vs 신문사 단독 의제
        agenda_df = build_agenda_comparison(articles, **(agenda_opts or {}))
        if not agenda_df.empty:
            agenda_df.to_excel(writer, sheet_name="의제비교", index=False)
            ws_agenda = writer.book["의제비교"]
            autofit_worksheet_columns(ws_agenda)
            apply_table_ui(ws_agenda)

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

def build_output_path(date_str: str, suffix: str = "", run_stamp: str = "") -> str:
    # 뉴스/202606/naver_news_all_20260612_1030.xlsx 형태로 경로 구성(폴더 자동 생성)
    # run_stamp(실행 시각 HHMM)가 있으면 붙여서 실행할 때마다 새 파일을 만든다
    month = date_str[:6] if len(date_str) >= 6 and date_str[:6].isdigit() else "기타"
    out_dir = os.path.join(OUTPUT_ROOT, month)
    os.makedirs(out_dir, exist_ok=True)
    stamp = f"_{run_stamp}" if run_stamp else ""
    return os.path.join(out_dir, f"naver_news_all_{date_str}{stamp}{suffix}.xlsx")

def save_articles_to_excel(articles: List[Dict], date_str: str, link_on_title: bool = True,
                           rankings: Optional[List[Dict]] = None,
                           office_top: Optional[List[Dict]] = None,
                           agenda_opts: Optional[Dict] = None,
                           run_stamp: str = "") -> Optional[Tuple[str, int]]:
    if not articles:
        return None

    filename = build_output_path(date_str, run_stamp=run_stamp)

    # 같은 날짜 파일이 이미 있으면 기존 기사와 병합(URL 기준 중복 제거, 새 기사만 추가)
    if os.path.exists(filename):
        existing = load_existing_articles(filename)
        if existing:
            known = {a["url"] for a in existing}
            new_only = [a for a in articles if a["url"] not in known]
            articles = existing + new_only
            print(f"[정보] 기존 파일 병합: 기존 {len(existing)}개 + 신규 {len(new_only)}개 = 총 {len(articles)}개")

    df = pd.DataFrame(articles)
    df.insert(0, "no", range(1, len(df) + 1))
    df = df[["no", "press", "title", "url"]]

    try:
        write_workbook(df, articles, filename, link_on_title, rankings=rankings, office_top=office_top,
                       agenda_opts=agenda_opts)
        return filename, len(articles)
    except PermissionError:
        # 파일이 엑셀 등에서 열려 있어 잠긴 경우: 번호를 붙인 새 파일로 저장
        for n in range(2, 100):
            alt = build_output_path(date_str, f"_{n}", run_stamp=run_stamp)
            if os.path.exists(alt):
                continue
            try:
                write_workbook(df, articles, alt, link_on_title, rankings=rankings, office_top=office_top,
                               agenda_opts=agenda_opts)
                print(f"[경고] {filename} 파일이 열려 있어 쓸 수 없습니다 → {alt}(으)로 저장했습니다.")
                return alt, len(articles)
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
            print(f"[경고] 요청 실패: {press_name}({oid}) {date} page {page} - {e} (해당 신문사 수집 중단)")
            return list(by_url.values())

        if resp.status_code != 200:
            progress_clear(progress_width)
            print(f"[경고] HTTP {resp.status_code}: {press_name}({oid}) {date} page {page} (해당 신문사 수집 중단)")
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
        print(f"[경고] 랭킹 요청 실패: {press_name}({oid}) {date} - {e}")
        return []
    if resp.status_code != 200:
        progress_clear()
        print(f"[경고] 랭킹 HTTP {resp.status_code}: {press_name}({oid}) {date}")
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
        print(f"[경고] 많이본뉴스 요청 실패: {e}")
        return []
    if resp.status_code != 200:
        print(f"[경고] 많이본뉴스 HTTP {resp.status_code}")
        return []

    soup = BeautifulSoup(resp.text, "html.parser")
    section = soup.find("div", class_=lambda c: c and "_officeTopRanking" in c)
    if not section:
        print("[경고] 많이본뉴스 영역을 찾지 못했습니다(페이지 구조 변경 가능성)")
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
# 기사 본문 → PDF
# ========================================
def fetch_article_body(session: requests.Session, url: str, timeout: int) -> Tuple[Optional[Dict], Optional[str]]:
    try:
        resp = session.get(url, timeout=timeout)
    except requests.RequestException as e:
        return None, f"요청 실패: {e}"
    if resp.status_code != 200:
        return None, f"HTTP {resp.status_code}"

    soup = BeautifulSoup(resp.text, "html.parser")
    title_el = soup.select_one("#title_area")
    body_el = soup.select_one("#dic_area")
    if not title_el or not body_el:
        return None, "본문 영역을 찾지 못함(페이지 구조 변경 가능성)"

    for noise in body_el.select(BODY_NOISE_SELECTORS):
        noise.decompose()
    for br in body_el.find_all("br"):
        br.replace_with("\n")

    date_el = soup.select_one(".media_end_head_info_datestamp_time")
    press_el = soup.select_one(".media_end_head_top_logo img")
    reporter_el = soup.select_one(".media_end_head_journalist_name")

    body_text = re.sub(r"\n{3,}", "\n\n", body_el.get_text().strip())

    article = {
        "title": title_el.get_text(strip=True),
        "press": press_el.get("alt", "").strip() if press_el else "",
        "date": date_el.get_text(strip=True) if date_el else "",
        "reporter": reporter_el.get_text(strip=True) if reporter_el else "",
        "url": url,
        "body": body_text,
    }
    return article, None


def build_pdf(articles: List[Dict], failures: List[Dict], out_path: str):
    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_font("Malgun", "", KOREAN_FONT_PATH)
    pdf.add_font("Malgun", "B", KOREAN_FONT_BOLD_PATH)

    # multi_cell 기본값(new_x=RIGHT)을 쓰면 커서가 오른쪽에 남아 다음 full-width
    # multi_cell의 가용 폭이 거의 0이 되어 무한루프에 빠지므로, 매번 왼쪽 여백으로 복귀시킨다.
    # URL처럼 공백 없이 긴 문자열도 줄바꿈되도록 문자 단위 줄바꿈(CHAR) 사용.
    def line(text: str, height: float):
        pdf.multi_cell(0, height, text, wrapmode=WrapMode.CHAR, new_x="LMARGIN", new_y="NEXT")

    for art in articles:
        pdf.add_page()
        pdf.set_font("Malgun", "B", 14)
        line(art["title"], 8)
        pdf.ln(2)

        meta = " | ".join(v for v in (art["press"], art["date"], art["reporter"]) if v)
        pdf.set_font("Malgun", "", 9)
        if meta:
            line(meta, 5)
        line(art["url"], 5)
        pdf.ln(4)

        pdf.set_font("Malgun", "", 11)
        line(art["body"], 7)

    if failures:
        pdf.add_page()
        pdf.set_font("Malgun", "B", 12)
        line("수집 실패 목록", 8)
        pdf.ln(2)
        pdf.set_font("Malgun", "", 10)
        for fail in failures:
            line(f"- {fail['url']} : {fail['reason']}", 6)

    pdf.output(out_path)


def build_pdf_output_path(label: str, mode: str, run_stamp: str = "") -> str:
    month = label[:6] if len(label) >= 6 and label[:6].isdigit() else "기타"
    out_dir = os.path.join(PDF_OUTPUT_ROOT, month)
    os.makedirs(out_dir, exist_ok=True)
    stamp = f"_{run_stamp}" if run_stamp else ""
    return os.path.join(out_dir, f"news_pdf_{mode}_{label}{stamp}.pdf")

# ========================================
# HTTP 세션(재시도 + 백오프)
# ========================================
def build_session(retries: int = DEFAULT_RETRIES, backoff: float = DEFAULT_BACKOFF) -> requests.Session:
    """
    일시적 네트워크 오류(연결 끊김)나 서버 혼잡(429/5xx)에 자동 재시도하는 세션.
    - retries: 재시도 횟수
    - backoff: 재시도 간 대기 증가 계수. 대기 = backoff * (2 ** (재시도횟수-1))
    """
    session = requests.Session()
    session.headers.update({
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    })

    retry = Retry(
        total=retries,
        connect=retries,
        read=retries,
        backoff_factor=backoff,
        status_forcelist=(429, 500, 502, 503, 504),
        raise_on_status=False,  # 5xx여도 예외 대신 응답 반환(기존 status_code 처리 흐름 유지)
    )
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session

# ========================================
# 날짜 목록 결정 규칙(최종)
# ========================================
def resolve_dates(args, argv: List[str]):
    """
    (날짜목록, 의제설정)을 반환한다.
    최종 규칙:
    - --range가 있으면: 그 범위 사용(설정은 없음)
    - --range가 없으면:
        - dates.txt가 있으면: 파일에서 날짜 + 설정 읽기
        - dates.txt가 없으면: 오늘 날짜 1개만
    (즉, --max-page만 바꿔도 정상 실행됨)
    """
    if args.date_range:
        return parse_range_string(args.date_range), {}

    # exe로 빌드된 경우 exe 폴더, 스크립트면 스크립트 폴더 → 그다음 현재 폴더 순으로 탐색
    if getattr(sys, "frozen", False):
        base_dir = os.path.dirname(os.path.abspath(sys.executable))
    else:
        base_dir = os.path.dirname(os.path.abspath(argv[0]))

    for d in (base_dir, os.getcwd()):
        dates_path = os.path.join(d, DEFAULT_DATES_FILE)
        if os.path.exists(dates_path):
            print(f"[정보] 날짜 파일 사용: {dates_path}")
            return parse_dates_file(dates_path)

    print(f"[정보] {DEFAULT_DATES_FILE} 파일이 없어 오늘 날짜만 수집합니다.")
    return [get_today_str()], {}

# ========================================
# 수집 파이프라인(콘솔/GUI 공용)
# ========================================
def collect_paper_articles(session, date: str, oids: List[str], max_page: int,
                           timeout: int, delay: float,
                           d_idx: int = 1, d_total: int = 1,
                           progress_width: int = 120):
    """지면기사 목록 수집. 반환: (기사목록, 신문사별 건수 Counter)"""
    all_articles: List[Dict] = []
    per_press = Counter()
    for o_idx, oid in enumerate(oids, 1):
        arts = crawl_naver_paper_one_press(
            session=session, oid=oid, date=date, max_page=max_page,
            timeout=timeout, delay=delay,
            d_idx=d_idx, d_total=d_total, o_idx=o_idx, o_total=len(oids),
            progress_width=progress_width,
        )
        all_articles.extend(arts)
        per_press[OID_TO_NAME.get(oid, oid)] += len(arts)
    return all_articles, per_press


def collect_rankings(session, date: str, oids: List[str], timeout: int, delay: float,
                     d_idx: int = 1, d_total: int = 1, progress_width: int = 120) -> List[Dict]:
    """신문사별 많이 본 뉴스 TOP20 수집(엑셀 랭킹 시트 + PDF 본문 대상으로 공용)"""
    rankings: List[Dict] = []
    for o_idx, oid in enumerate(oids, 1):
        progress_line(
            f"[{d_idx}/{d_total}] {date} | 랭킹 [{o_idx}/{len(oids)}] {OID_TO_NAME.get(oid, oid)}",
            width=progress_width,
        )
        rankings.extend(crawl_press_ranking(session, oid, date, timeout))
        if delay > 0:
            time.sleep(delay)
    return rankings


def make_top_pdf(session, date: str, rankings: List[Dict], pdf_top: int,
                 timeout: int, progress_width: int = 120, run_stamp: str = "") -> Optional[str]:
    """수집해 둔 랭킹에서 신문사당 상위 pdf_top건 본문을 받아 PDF 생성.
    같은 이름의 PDF가 이미 있으면 본문 요청 없이 건너뜀. 반환: 생성 경로 또는 None
    본문 요청 딜레이는 언론사 수에 비례해 자동 결정(pick_body_delay)."""
    out_path = build_pdf_output_path(date, "top20", run_stamp=run_stamp)
    if os.path.exists(out_path):
        print(f"[정보] PDF가 이미 있어 본문 수집을 건너뜁니다: {out_path}")
        return None

    per_press_count = Counter()
    seen = set()
    urls: List[str] = []
    for r in rankings:  # crawl_press_ranking이 rank순으로 정렬해 반환
        if per_press_count[r["press"]] >= pdf_top or r["url"] in seen:
            continue
        seen.add(r["url"])
        per_press_count[r["press"]] += 1
        urls.append(r["url"])

    if not urls:
        print("[경고] PDF 대상 기사가 없습니다(랭킹 미수집).")
        return None

    n_press = len(per_press_count)
    print(f"[정보] PDF 본문 수집 대상: {len(urls)}건 (신문사당 최대 {pdf_top}건, 딜레이 자동: {n_press}곳 기준)")
    articles: List[Dict] = []
    failures: List[Dict] = []
    for i, url in enumerate(urls, 1):
        progress_line(f"{date} | PDF 본문 [{i}/{len(urls)}] {url}", width=progress_width)
        article, err = fetch_article_body(session, url, timeout)
        if article:
            articles.append(article)
        else:
            failures.append({"url": url, "reason": err})
        if i < len(urls):
            time.sleep(pick_body_delay(n_press))
    progress_done()

    if not articles:
        print("[경고] 본문 수집에 성공한 기사가 없어 PDF를 만들지 않습니다.")
        return None
    build_pdf(articles, failures, out_path)
    print(f"[저장] PDF 저장 완료: {out_path} (기사 {len(articles)}건, 실패 {len(failures)}건)")
    return out_path

# ========================================
# 콘솔(CLI) 모드
# ========================================
def main():
    # 출력을 파일/파이프로 넘기거나(예: > log.txt) 콘솔 코드페이지가 cp949여도
    # 한글이 깨지거나 인코딩 에러로 멈추지 않도록 표준 출력을 UTF-8로 고정
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8")
        except (AttributeError, ValueError):
            pass

    parser = argparse.ArgumentParser(
        description="네이버 지면기사 크롤링 → 엑셀 + (옵션) TOP 랭킹 본문 PDF. "
                    "인자 없이 실행하면 GUI가 열립니다."
    )
    parser.add_argument("--cli", action="store_true",
                        help="GUI 없이 콘솔 모드로 기본 설정 실행(dates.txt 또는 오늘 날짜)")
    parser.add_argument("--range", dest="date_range",
                        help="날짜 범위 (예: 20260101-20260105 또는 2026-01-01~2026-01-05)")
    parser.add_argument("--max-page", type=int, default=DEFAULT_MAX_PAGE)
    parser.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT)
    parser.add_argument("--delay", type=float, default=DEFAULT_DELAY, help="목록 페이지 요청 간 대기 시간(초)")
    parser.add_argument("--retries", type=int, default=DEFAULT_RETRIES, help="요청 실패 시 재시도 횟수")
    parser.add_argument("--backoff", type=float, default=DEFAULT_BACKOFF, help="재시도 간 대기 증가 계수")
    parser.add_argument("--link-on-title", action="store_true")
    parser.add_argument("--oids", nargs="*", default=DEFAULT_OIDS,
                        help="수집할 언론사 oid 목록. 'all'이면 지면 제공 언론사 전체(30곳)")
    parser.add_argument("--progress-width", type=int, default=120, help="진행률 라인 폭")
    parser.add_argument("--summary", action="store_true", help="날짜별 신문사 수집 요약 출력")
    parser.add_argument("--no-ranking", action="store_true", help="랭킹 시트 생략")
    parser.add_argument("--pdf", action="store_true",
                        help="랭킹 상위 기사 본문을 받아 날짜별 PDF도 생성")
    parser.add_argument("--pdf-top", type=int, default=DEFAULT_PDF_TOP,
                        help=f"신문사당 '많이 본 뉴스' 랭킹 상위 몇 건까지 본문을 PDF에 담을지 "
                             f"(기본 {DEFAULT_PDF_TOP}=TOP20 전체, 줄이면 요청 수·시간 비례 감소)")
    args = parser.parse_args()

    if args.oids == ["all"]:
        args.oids = list(OID_TO_NAME.keys())

    unknown = [o for o in args.oids if o not in OID_TO_NAME]
    if unknown:
        print(f"[경고] 지면 뉴스 제공 목록에 없는 oid: {unknown} (그대로 시도합니다)")

    need_ranking = not args.no_ranking or args.pdf
    if args.pdf and args.no_ranking:
        print("[정보] --pdf 는 랭킹 데이터가 필요해 랭킹을 수집합니다(랭킹 시트는 생략).")

    try:
        dates, agenda_opts = resolve_dates(args, sys.argv)
    except Exception as e:
        print(f"[오류] 날짜 설정 오류: {e}")
        sys.exit(1)

    print("========================================")
    print("네이버 지면기사 크롤러 (통합판)")
    print(f"- 날짜 개수: {len(dates)}")
    print(f"- 날짜: {dates[0]} ... {dates[-1]}" if len(dates) > 1 else f"- 날짜: {dates[0]}")
    print(f"- OID 개수: {len(args.oids)} / {args.oids}")
    print(f"- max_page: {args.max_page}, timeout: {args.timeout}s, delay: {args.delay}s")
    print(f"- retries: {args.retries}, backoff: {args.backoff}")
    print(f"- PDF 생성: {'예 (신문사당 ' + str(args.pdf_top) + '건, 딜레이 자동)' if args.pdf else '아니오(엑셀만)'}")
    if agenda_opts:
        print(f"- 의제비교 설정(dates.txt): {agenda_opts}")
    print("========================================")
    print("진행중에는 같은 줄이 계속 갱신됩니다.\n")

    session = build_session(retries=args.retries, backoff=args.backoff)

    total_files = 0
    t0_all = time.time()
    # 출력 파일명에 붙는 실행 시각(HHMM) — 실행할 때마다 새 파일 생성
    run_stamp = datetime.now().strftime("%H%M")

    # 언론사별 가장 많이 본 뉴스(실시간 1시간 집계 스냅샷)는 실행 시점 데이터라
    # 한 번만 수집하고 오늘 날짜 파일에만 넣는다
    today = get_today_str()
    office_top: List[Dict] = []
    if not args.no_ranking and today in dates:
        office_top = crawl_office_top_articles(session, args.timeout)
        if office_top:
            print(f"[정보] 언론사별 가장 많이 본 뉴스 {len(office_top)}건 수집 (오늘 날짜 파일에 포함)")

    for d_idx, date in enumerate(dates, 1):
        t0 = time.time()

        all_articles, per_press_counter = collect_paper_articles(
            session, date, args.oids, args.max_page, args.timeout, args.delay,
            d_idx=d_idx, d_total=len(dates), progress_width=args.progress_width,
        )

        rankings: List[Dict] = []
        if need_ranking:
            rankings = collect_rankings(
                session, date, args.oids, args.timeout, args.delay,
                d_idx=d_idx, d_total=len(dates), progress_width=args.progress_width,
            )

        progress_done(
            f"[{d_idx}/{len(dates)}] {date} | 수집 완료: {len(all_articles)}개 → 엑셀 저장 중...",
            width=args.progress_width
        )

        result = save_articles_to_excel(
            all_articles, date_str=date, link_on_title=args.link_on_title,
            rankings=rankings if not args.no_ranking else None,
            office_top=office_top if date == today else None,
            agenda_opts=agenda_opts,
            run_stamp=run_stamp,
        )
        dt = time.time() - t0

        if result:
            filename, total_count = result
            total_files += 1
            print(f"[저장] 저장 완료: {filename} (기사 {total_count}개, {dt:.1f}s)")
        else:
            print(f"[경고] 저장할 기사가 없습니다. (엑셀 생성 안 함, {dt:.1f}s)")

        if args.pdf:
            make_top_pdf(session, date, rankings, args.pdf_top,
                         args.timeout, progress_width=args.progress_width,
                         run_stamp=run_stamp)

        if args.summary:
            print("— 신문사별 수집 요약 —")
            # 매핑 순서를 최대한 유지하며 출력
            for oid in args.oids:
                press = OID_TO_NAME.get(oid, oid)
                print(f"  - {press}: {per_press_counter.get(press, 0)}개")
            print()

    dt_all = time.time() - t0_all
    print(f"\n[완료] 전체 완료: 생성된 엑셀 {total_files}개 / 날짜 {len(dates)}개 (총 {dt_all:.1f}s)")

# ========================================
# GUI 모드
# ========================================
class _QueueWriter:
    """크롤링 함수들의 print/진행률(\r) 출력을 GUI 로그로 넘기는 stdout 대체.
    \r로 갱신되는 중간 진행률은 버리고 줄바꿈으로 확정된 줄만 로그에 남긴다."""

    def __init__(self, q: "queue.Queue[str]"):
        self.q = q
        self._buf = ""

    def write(self, s: str):
        self._buf += s
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            line = line.split("\r")[-1].strip()
            if line:
                self.q.put(line)
        if "\r" in self._buf:
            self._buf = self._buf.split("\r")[-1]

    def flush(self):
        pass


class PdfGuiApp:
    def __init__(self, root: tk.Tk):
        self.root = root
        root.title("네이버 지면뉴스 수집 (Excel / PDF)")

        self.log_queue: "queue.Queue[str]" = queue.Queue()
        self.worker: threading.Thread | None = None
        self.last_out_dir: str | None = None

        settings = self._load_settings()
        saved_oids = settings.get("oids") or DEFAULT_OIDS

        # excel: 엑셀만 / excel_pdf: 엑셀+PDF / pdf_only: PDF만(TOP 랭킹 본문)
        self.output_mode = tk.StringVar(value=settings.get("output_mode", "excel"))
        self.date_var = tk.StringVar(value=settings.get("date_range") or get_today_str())
        self.pdf_top_var = tk.IntVar(value=settings.get("pdf_top", DEFAULT_PDF_TOP))
        self.oid_vars: dict[str, tk.BooleanVar] = {}
        self._saved_oids = saved_oids

        self._build_widgets()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(150, self._poll_log_queue)

    # ---------- 설정 저장/복원 ----------
    def _load_settings(self) -> dict:
        try:
            with open(SETTINGS_FILE, encoding="utf-8") as f:
                return json.load(f)
        except (OSError, ValueError):
            return {}

    def _save_settings(self):
        try:
            pdf_top = self.pdf_top_var.get()
        except tk.TclError:
            pdf_top = DEFAULT_PDF_TOP
        data = {
            "output_mode": self.output_mode.get(),
            "date_range": self.date_var.get().strip(),
            "oids": [oid for oid, v in self.oid_vars.items() if v.get()],
            "pdf_top": pdf_top,
        }
        try:
            with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
                json.dump(data, f, ensure_ascii=False, indent=1)
        except OSError:
            pass

    def _on_close(self):
        self._save_settings()
        self.root.destroy()

    # ---------- UI 구성 ----------
    def _build_widgets(self):
        pad = {"padx": 8, "pady": 4}

        mode_frame = ttk.LabelFrame(self.root, text="출력 옵션")
        mode_frame.pack(fill="x", **pad)
        ttk.Radiobutton(mode_frame, text="Excel만 (지면기사 정리)", variable=self.output_mode,
                        value="excel", command=self._on_mode_change).pack(anchor="w")
        ttk.Radiobutton(mode_frame, text="Excel + PDF (TOP 랭킹 본문 포함)", variable=self.output_mode,
                        value="excel_pdf", command=self._on_mode_change).pack(anchor="w")
        ttk.Radiobutton(mode_frame, text="PDF만 (TOP 랭킹 본문)", variable=self.output_mode,
                        value="pdf_only", command=self._on_mode_change).pack(anchor="w")

        # --- 수집 옵션(모든 모드 공용) ---
        self.crawl_frame = ttk.LabelFrame(self.root, text="수집 옵션")

        date_row = ttk.Frame(self.crawl_frame)
        date_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(date_row, text="날짜(하루: 20260701 / 범위: 20260701-20260703):").pack(side="left")
        ttk.Entry(date_row, textvariable=self.date_var, width=24).pack(side="left", padx=(4, 0))

        press_header = ttk.Frame(self.crawl_frame)
        press_header.pack(fill="x", padx=4, pady=(6, 0))
        ttk.Label(press_header, text="신문사 선택 (지면 뉴스 제공 언론사 전체)").pack(side="left")
        ttk.Button(press_header, text="전체 선택", width=9,
                   command=lambda: self._set_all_oids(True)).pack(side="right", padx=(4, 0))
        ttk.Button(press_header, text="전체 해제", width=9,
                   command=lambda: self._set_all_oids(False)).pack(side="right")

        for group_name, presses in PAPER_PRESS_GROUPS.items():
            gf = ttk.LabelFrame(self.crawl_frame, text=group_name)
            gf.pack(fill="x", padx=4, pady=2)
            for i, (oid, name) in enumerate(presses.items()):
                var = tk.BooleanVar(value=(oid in self._saved_oids))
                self.oid_vars[oid] = var
                ttk.Checkbutton(gf, text=name, variable=var).grid(
                    row=i // 5, column=i % 5, sticky="w", padx=4
                )

        # --- PDF 옵션(excel_pdf/pdf_only 전용) ---
        self.pdf_opt_frame = ttk.LabelFrame(self.root, text="PDF 옵션")
        row = ttk.Frame(self.pdf_opt_frame)
        row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(row, text="신문사당 본문 기사 수:").pack(side="left")
        ttk.Spinbox(row, from_=1, to=20, textvariable=self.pdf_top_var, width=5).pack(side="left", padx=(4, 0))
        pdf_help = (
            "· 각 신문사 '많이 본 뉴스' 랭킹에서 상위 몇 건까지 본문을 PDF에 담을지 정합니다.\n"
            "   (20 = TOP20 전체 / 엑셀의 랭킹 시트에는 값과 무관하게 항상 TOP20 전체가 들어감)\n"
            "· 요청 수 = 신문사 수 × 기사 수라서 값을 줄이면 수집 시간이 크게 짧아집니다.\n"
            "   예) 8곳 × 20건 = 160건(약 4분) / 8곳 × 5건 = 40건(약 1분) / 30곳 × 20건 = 600건(약 20분)\n"
            "· 본문 요청 딜레이: 언론사 수에 따라 자동 조절(8곳 이하 약 1.3초, 많을수록 1.5~2.3초 무작위)"
        )
        ttk.Label(self.pdf_opt_frame, text=pdf_help, foreground="gray25",
                  justify="left").pack(anchor="w", padx=8, pady=(2, 6))

        # --- 실행/로그 ---
        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(**pad)
        self.run_button = ttk.Button(btn_frame, text="수집 시작", command=self._start)
        self.run_button.pack(side="left")
        self.open_folder_button = ttk.Button(
            btn_frame, text="결과 폴더 열기", command=self._open_result_folder, state="disabled"
        )
        self.open_folder_button.pack(side="left", padx=(6, 0))

        self.log_text = scrolledtext.ScrolledText(self.root, width=84, height=14, state="disabled")
        self.log_text.pack(fill="both", expand=True, **pad)

        self._on_mode_change()

    def _on_mode_change(self):
        mode = self.output_mode.get()
        self.crawl_frame.pack_forget()
        self.pdf_opt_frame.pack_forget()
        # 로그 영역 위로 순서 유지를 위해 실행 버튼 프레임 앞에 배치
        self.crawl_frame.pack(fill="x", padx=8, pady=4, before=self.run_button.master)
        if mode in ("excel_pdf", "pdf_only"):
            self.pdf_opt_frame.pack(fill="x", padx=8, pady=4, before=self.run_button.master)

    def _set_all_oids(self, value: bool):
        for var in self.oid_vars.values():
            var.set(value)

    def _open_result_folder(self):
        if self.last_out_dir and os.path.isdir(self.last_out_dir):
            os.startfile(os.path.abspath(self.last_out_dir))

    # ---------- 로그 ----------
    def _log(self, msg: str):
        self.log_queue.put(msg)

    def _poll_log_queue(self):
        while True:
            try:
                msg = self.log_queue.get_nowait()
            except queue.Empty:
                break
            self.log_text.configure(state="normal")
            self.log_text.insert("end", msg + "\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.root.after(150, self._poll_log_queue)

    # ---------- 실행 ----------
    def _start(self):
        if self.worker and self.worker.is_alive():
            return
        if not any(v.get() for v in self.oid_vars.values()):
            messagebox.showerror("오류", "신문사를 하나 이상 선택하세요.")
            return
        try:
            dates = parse_date_or_range_line(self.date_var.get().strip() or get_today_str())
        except ValueError as e:
            messagebox.showerror("오류", f"날짜 형식 오류: {e}")
            return

        self._save_settings()
        self.run_button.configure(state="disabled")
        self.open_folder_button.configure(state="disabled")
        self.worker = threading.Thread(target=self._run_job, args=(dates,), daemon=True)
        self.worker.start()

    def _run_job(self, dates: list):
        mode = self.output_mode.get()
        try:
            # 크롤링 함수들의 print/진행률 출력도 GUI 로그에 표시
            with contextlib.redirect_stdout(_QueueWriter(self.log_queue)):
                self._job_crawl(
                    dates,
                    make_excel=(mode in ("excel", "excel_pdf")),
                    make_pdf=(mode in ("excel_pdf", "pdf_only")),
                )
        except Exception as e:
            self._log(f"[오류] {e}")
        finally:
            self.root.after(0, lambda: self.run_button.configure(state="normal"))

    def _job_crawl(self, dates: list, make_excel: bool, make_pdf: bool):
        oids = [oid for oid, var in self.oid_vars.items() if var.get()]
        session = build_session(retries=DEFAULT_RETRIES, backoff=DEFAULT_BACKOFF)
        today = get_today_str()
        # 출력 파일명에 붙는 실행 시각(HHMM) — 수집 시작 버튼을 누를 때마다 새 파일 생성
        run_stamp = datetime.now().strftime("%H%M")

        self._log(f"[정보] 수집 시작: 날짜 {len(dates)}개 / 신문사 {len(oids)}곳 "
                  f"(Excel {'O' if make_excel else 'X'}, PDF {'O' if make_pdf else 'X'})")

        for d_idx, date in enumerate(dates, 1):
            self._log(f"===== [{d_idx}/{len(dates)}] {date} =====")

            if make_excel:
                articles, per_press = collect_paper_articles(
                    session, date, oids, DEFAULT_MAX_PAGE, DEFAULT_TIMEOUT, DEFAULT_DELAY,
                    d_idx=d_idx, d_total=len(dates),
                )
                for press, cnt in per_press.items():
                    self._log(f"  - {press}: {cnt}개")

            self._log("[정보] 랭킹(많이 본 뉴스) 수집 중...")
            rankings = collect_rankings(
                session, date, oids, DEFAULT_TIMEOUT, DEFAULT_DELAY,
                d_idx=d_idx, d_total=len(dates),
            )

            if make_excel:
                office_top = None
                if date == today:
                    office_top = crawl_office_top_articles(session, DEFAULT_TIMEOUT) or None
                result = save_articles_to_excel(
                    articles, date_str=date, link_on_title=False,
                    rankings=rankings, office_top=office_top,
                    run_stamp=run_stamp,
                )
                if result:
                    filename, total = result
                    self._log(f"[저장] 엑셀 저장 완료: {filename} (기사 {total}개)")
                    self.last_out_dir = os.path.dirname(filename)
                else:
                    self._log("[경고] 저장할 기사가 없습니다. (엑셀 생성 안 함)")

            if make_pdf:
                out_path = make_top_pdf(
                    session, date, rankings, self.pdf_top_var.get(), DEFAULT_TIMEOUT,
                    run_stamp=run_stamp,
                )
                if out_path:
                    self.last_out_dir = os.path.dirname(out_path)

        self._log(f"[완료] 전체 완료: 날짜 {len(dates)}개 처리")
        if self.last_out_dir:
            self.root.after(0, lambda: self.open_folder_button.configure(state="normal"))
        self.root.after(0, lambda: messagebox.showinfo("완료", "작업이 완료되었습니다."))


def run_gui():
    root = tk.Tk()
    PdfGuiApp(root)
    root.mainloop()

# ========================================
# 진입점: 인자 없으면 GUI, 있으면 콘솔
# ========================================
def pause_if_frozen():
    # exe(PyInstaller)로 실행하면 종료 시 콘솔 창이 바로 닫히므로 결과 확인용 대기
    if getattr(sys, "frozen", False):
        try:
            input("\n종료하려면 Enter 키를 누르세요...")
        except EOFError:
            pass

if __name__ == "__main__":
    if len(sys.argv) <= 1:
        run_gui()
    else:
        try:
            main()
        finally:
            pause_if_frozen()
