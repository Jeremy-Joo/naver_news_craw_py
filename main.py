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
import platform
import queue
import random
import re
import subprocess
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
from fpdf.enums import WrapMode, MethodReturnValue

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext, ttk
except ImportError:  # tkinter 미설치 환경(예: 리눅스 서버)에서도 콘솔 모드는 동작
    tk = None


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
OUTPUT_ROOT = "뉴스"  # 엑셀 저장 최상위 폴더(아래에 월별 YYYY_MM 하위 폴더 생성)

PDF_OUTPUT_ROOT = "뉴스_PDF"
DEFAULT_PDF_TOP = 20  # 신문사당 PDF 본문 최대 기사 수

# OS별 한글 폰트 후보 (일반체, 굵은체). 굵은체가 없으면 일반체로 대체.
# fpdf2는 TrueType(.ttf)만 지원하므로 CFF 기반 OTF(Noto CJK 등)는 제외.
KOREAN_FONT_CANDIDATES = {
    "Windows": [
        (r"C:\Windows\Fonts\malgun.ttf", r"C:\Windows\Fonts\malgunbd.ttf"),
    ],
    "Darwin": [  # macOS
        ("/System/Library/Fonts/Supplemental/AppleGothic.ttf", None),
        ("/Library/Fonts/AppleGothic.ttf", None),
        (os.path.expanduser("~/Library/Fonts/NanumGothic.ttf"),
         os.path.expanduser("~/Library/Fonts/NanumGothicBold.ttf")),
    ],
    "Linux": [
        ("/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
         "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf"),
        ("/usr/share/fonts/nanum/NanumGothic.ttf",
         "/usr/share/fonts/nanum/NanumGothicBold.ttf"),
        (os.path.expanduser("~/.local/share/fonts/NanumGothic.ttf"),
         os.path.expanduser("~/.local/share/fonts/NanumGothicBold.ttf")),
    ],
}


def find_korean_font() -> Tuple[str, str]:
    """(일반체, 굵은체) 한글 폰트 파일 경로를 OS별 후보에서 찾는다.
    굵은체가 없으면 일반체를 대신 쓰고, 아예 없으면 설치 안내와 함께 실패."""
    for regular, bold in KOREAN_FONT_CANDIDATES.get(platform.system(), []):
        if os.path.exists(regular):
            if not (bold and os.path.exists(bold)):
                bold = regular
            return regular, bold
    raise RuntimeError(
        "PDF용 한글 폰트를 찾지 못했습니다. "
        "(macOS: AppleGothic 확인 / Linux: sudo apt install fonts-nanum 후 재시도)"
    )


DEFAULT_PDF_FONT_SIZE = 11  # PDF 본문 글자 크기(pt). 제목은 +3, 메타정보는 -2로 비례

# PDF 용지 비율: 이름 → (가로mm, 세로mm). A4는 fpdf 기본 세로형 포맷을 그대로 쓴다.
# 가로폭은 A4 긴 변(297mm)으로 맞추고 세로를 비율대로 줄인 가로형 용지.
PDF_RATIOS: Dict[str, object] = {
    "A4": "A4",
    "4:3": (297, 222.8),
    "16:9": (297, 167.1),
    "21:9": (297, 127.3),
}
DEFAULT_PDF_RATIO = "A4"
# 2단 조판의 단 간격(mm)과 줄 높이 배수(hgt()의 0.62mm/pt를 배수로 환산한 값)
PDF_COLUMN_GUTTER = 8
PDF_LINE_HEIGHT_RATIO = 1.76
# 2단 조판에서 마지막 페이지에 남는 잔량이 한 단 용량의 이 비율 이하이면
# 그 페이지만 2단을 풀고 전폭 1단으로 흘린다(좁은 단에 몇 줄만 남는 모양 방지).
# 1.0 = 오른쪽 단까지 안 넘어가는 잔량은 전부 전폭 처리(왼쪽 단만 쓰이면 2단이 무의미).
PDF_TAIL_FULLWIDTH_RATIO = 1.0

# 시스템 폰트 폴더(글꼴 목록 및 '직접 선택' 대화상자 시작 위치)
def system_fonts_dir() -> str:
    if sys.platform == "win32":
        return os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    if sys.platform == "darwin":
        return "/System/Library/Fonts"
    return "/usr/share/fonts"


_WF = system_fonts_dir()  # Windows Fonts 폴더 기준 경로 조립용

# PDF 글꼴 선택 목록: 표시명 → (일반체, 굵은체 또는 None). 존재하는 것만 GUI에 노출.
# 굵은체가 None이면 제목/굵은 부분도 일반체로 대체. 모두 fpdf2에서 로드 확인된 폰트.
PDF_FONT_CHOICES = {
    "맑은 고딕": (os.path.join(_WF, "malgun.ttf"), os.path.join(_WF, "malgunbd.ttf")),
    "나눔고딕": (os.path.join(_WF, "NanumGothic.ttf"), os.path.join(_WF, "NanumGothicBold.ttf")),
    "나눔고딕 라이트": (os.path.join(_WF, "NanumGothicLight.ttf"), os.path.join(_WF, "NanumGothic.ttf")),
    "나눔명조": (os.path.join(_WF, "NanumMyeongjo.ttf"), os.path.join(_WF, "NanumMyeongjoBold.ttf")),
    "나눔손글씨 펜": (os.path.join(_WF, "NanumPenScript-Regular.ttf"), None),
    "KoPub 돋움": (os.path.join(_WF, "KoPubDotumMedium.ttf"), os.path.join(_WF, "KoPubDotumBold.ttf")),
    "KoPub 바탕": (os.path.join(_WF, "KoPubBatangMedium.ttf"), os.path.join(_WF, "KoPubBatangBold.ttf")),
    "본고딕(Noto)": (os.path.join(_WF, "NotoSansKR-Regular.ttf"), os.path.join(_WF, "NotoSansKR-Bold.ttf")),
    "굴림": (os.path.join(_WF, "gulim.ttc"), None),
    "바탕": (os.path.join(_WF, "batang.ttc"), None),
    "은 바탕": (os.path.join(_WF, "UnBatang.ttf"), None),
    "은 돋움": (os.path.join(_WF, "UnDotum.ttf"), None),
    # macOS / Linux
    "AppleGothic": ("/System/Library/Fonts/Supplemental/AppleGothic.ttf", None),
    "나눔고딕(Linux)": ("/usr/share/fonts/truetype/nanum/NanumGothic.ttf",
                     "/usr/share/fonts/truetype/nanum/NanumGothicBold.ttf"),
}


def available_pdf_fonts() -> Dict[str, Tuple[str, Optional[str]]]:
    return {name: paths for name, paths in PDF_FONT_CHOICES.items() if os.path.exists(paths[0])}


def resolve_pdf_font(name: str = "", custom_path: str = "") -> Tuple[str, str]:
    """선택한 글꼴의 (일반체, 굵은체) 파일 경로.
    직접 지정한 ttf가 있으면 그것을, 목록 선택이면 해당 폰트를, 없으면 OS 기본."""
    if custom_path and os.path.exists(custom_path):
        return custom_path, custom_path
    fonts = available_pdf_fonts()
    if name in fonts:
        regular, bold = fonts[name]
        return regular, (bold if bold and os.path.exists(bold) else regular)
    return find_korean_font()


def open_folder(path: str):
    """탐색기/파인더/파일관리자로 폴더 열기 (OS별 분기)"""
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])

# 기사 본문 안에 섞여 나오는 이미지 캡션/동영상 영역 등 노이즈 제거용
BODY_NOISE_SELECTORS = ".end_photo_org, .img_desc, .vod_area, script, style"

def is_frozen() -> bool:
    # PyInstaller는 sys.frozen, Nuitka는 __compiled__ 전역으로 판별
    return bool(getattr(sys, "frozen", False)) or "__compiled__" in globals()


def app_base_dir() -> str:
    """설정/데이터 파일(gui_settings.json, dates.txt)의 기준 폴더 = 원본 exe가 있는 폴더.
    onefile exe는 실행마다 임시 폴더에 풀리는데 __file__·sys.executable 모두 그 임시 폴더를
    가리켜(종료 시 삭제 → 설정이 안 남던 원인), 도구별로 '진짜 exe 위치'를 찾아야 한다.
    - Nuitka onefile : 환경변수 NUITKA_ONEFILE_DIRECTORY 가 원본 exe 폴더
    - PyInstaller    : sys.frozen=True 이고 sys.executable 이 원본 exe
    - 그 외 frozen   : sys.argv[0] (실행된 exe 경로)
    - 스크립트 실행  : 이 파일(__file__) 위치"""
    nuitka_dir = os.environ.get("NUITKA_ONEFILE_DIRECTORY")
    if nuitka_dir and os.path.isdir(nuitka_dir):
        return nuitka_dir
    if getattr(sys, "frozen", False):  # PyInstaller
        return os.path.dirname(os.path.abspath(sys.executable))
    if is_frozen():  # Nuitka standalone(폴더형) 등
        return os.path.dirname(os.path.abspath(sys.argv[0]))
    return os.path.dirname(os.path.abspath(__file__))


# GUI에서 마지막으로 선택한 값(출력 옵션/날짜/신문사/PDF 옵션 등) 저장 파일
SETTINGS_FILE = os.path.join(app_base_dir(), "gui_settings.json")

# ----------------------------------------
# 저장소 기준 폴더(비우면 현재 폴더). 아래에 뉴스/뉴스_PDF 폴더가 생성된다.
# ----------------------------------------
OUTPUT_BASE_DIR = ""


def set_output_base(path: str):
    global OUTPUT_BASE_DIR
    OUTPUT_BASE_DIR = (path or "").strip()


def excel_root() -> str:
    return os.path.join(OUTPUT_BASE_DIR, OUTPUT_ROOT) if OUTPUT_BASE_DIR else OUTPUT_ROOT


def pdf_root() -> str:
    return os.path.join(OUTPUT_BASE_DIR, PDF_OUTPUT_ROOT) if OUTPUT_BASE_DIR else PDF_OUTPUT_ROOT

# ----------------------------------------
# Windows 시스템 등록(시작프로그램 / 작업 스케줄러)
# ----------------------------------------
STARTUP_RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
STARTUP_APP_NAME = "NaverNewsCrawler"
SCHED_TASK_NAME = "NaverNewsCrawler_Daily"


def launch_command(extra_args: str = "") -> str:
    # 지금 실행 중인 형태(exe 또는 python 스크립트) 그대로 다시 실행하는 명령
    if is_frozen():
        cmd = f'"{os.path.abspath(sys.executable)}"'
    else:
        cmd = f'"{sys.executable}" "{os.path.abspath(__file__)}"'
    return f"{cmd} {extra_args}".strip()


def startup_register():
    import winreg
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, STARTUP_RUN_KEY, 0, winreg.KEY_SET_VALUE) as key:
        winreg.SetValueEx(key, STARTUP_APP_NAME, 0, winreg.REG_SZ, launch_command())


def startup_unregister():
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, STARTUP_RUN_KEY, 0, winreg.KEY_SET_VALUE) as key:
            winreg.DeleteValue(key, STARTUP_APP_NAME)
    except FileNotFoundError:
        pass


def startup_is_registered() -> bool:
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, STARTUP_RUN_KEY) as key:
            winreg.QueryValueEx(key, STARTUP_APP_NAME)
        return True
    except FileNotFoundError:
        return False


def _schtasks(args: List[str]):
    flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    # schtasks는 콘솔 코드페이지(한국어 Windows는 CP949)로 출력하므로 oem으로 디코딩
    return subprocess.run(["schtasks", *args], capture_output=True, text=True,
                          encoding="oem", errors="replace", creationflags=flags)


def scheduler_register(time_hhmm: str, extra_args: str):
    result = _schtasks(["/Create", "/F", "/SC", "DAILY", "/TN", SCHED_TASK_NAME,
                        "/ST", time_hhmm, "/TR", launch_command(extra_args)])
    if result.returncode != 0:
        raise RuntimeError((result.stderr or result.stdout or "").strip())


def scheduler_unregister():
    _schtasks(["/Delete", "/F", "/TN", SCHED_TASK_NAME])


def scheduler_is_registered() -> bool:
    return _schtasks(["/Query", "/TN", SCHED_TASK_NAME]).returncode == 0

# ========================================
# 본문 요청 딜레이(사용자 설정 없이 자동)
# ========================================
FEW_PRESS_MAX = 8  # 이 수 이하면 '적은' 언론사로 간주(기존 기본 8곳 기준)


def body_delay_range(n_press: int, total_items: int = 0) -> Tuple[float, float]:
    """본문 요청 간 대기 구간(초). 언론사 수와 전체 수집량이 늘수록 위로 올린다.
    - 8곳 이하: 1.2초부터
    - 9곳 이상: 수에 비례해 1.5~2.0초로 상승(30곳에서 상한)
    - 총량 가중: 100건을 넘어서면 100건마다 0.3초씩, 최대 1.5초까지 추가
      (지면기사까지 담으면 요청이 수백 건이 되므로 더 느슨하게 간다)
    """
    if n_press <= FEW_PRESS_MAX:
        lo = 1.2
    else:
        t = min(1.0, (n_press - FEW_PRESS_MAX) / 22)  # 9곳≈0.05 → 30곳=1.0
        lo = 1.5 + 0.5 * t
    lo += min(1.5, max(0, total_items - 100) / 100 * 0.3)
    return lo, lo + 0.3


def pick_body_delay(n_press: int, total_items: int = 0) -> float:
    """본문 요청 간 대기 시간(초). 고정 간격은 기계 패턴이 뚜렷해 차단에
    취약하므로 구간 안에서 무작위로 고른다."""
    lo, hi = body_delay_range(n_press, total_items)
    return random.uniform(lo, hi)


def estimate_collect_seconds(n_press: int, total_items: int) -> float:
    """예상 소요 시간(초). 딜레이 평균에 요청 자체 시간(건당 0.4초)을 더한다."""
    lo, hi = body_delay_range(n_press, total_items)
    return total_items * ((lo + hi) / 2 + 0.4)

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

def month_dir_name(date_str: str) -> str:
    # 월별 폴더명: 20260612 → 2026_06 (날짜 형식이 아니면 '기타')
    if len(date_str) >= 6 and date_str[:6].isdigit():
        return f"{date_str[:4]}_{date_str[4:6]}"
    return "기타"


def build_output_path(date_str: str, suffix: str = "", run_stamp: str = "") -> str:
    # 뉴스/2026_06/naver_news_all_20260612_1030.xlsx 형태로 경로 구성(폴더 자동 생성)
    # run_stamp(실행 시각 HHMM)가 있으면 붙여서 실행할 때마다 새 파일을 만든다
    out_dir = os.path.join(excel_root(), month_dir_name(date_str))
    os.makedirs(out_dir, exist_ok=True)
    stamp = f"_{run_stamp}" if run_stamp else ""
    return os.path.join(out_dir, f"naver_news_all_{date_str}{stamp}{suffix}.xlsx")

def save_articles_to_excel(articles: List[Dict], date_str: str, link_on_title: bool = True,
                           rankings: Optional[List[Dict]] = None,
                           office_top: Optional[List[Dict]] = None,
                           agenda_opts: Optional[Dict] = None,
                           run_stamp: str = "",
                           file_label: str = "") -> Optional[Tuple[str, int]]:
    """file_label을 주면 파일명 날짜 부분을 수집 날짜 대신 그 값(예: 오늘)으로 쓴다."""
    if not articles:
        return None

    label = file_label or date_str
    filename = build_output_path(label, run_stamp=run_stamp)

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
            alt = build_output_path(label, f"_{n}", run_stamp=run_stamp)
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


def build_pdf(articles: List[Dict], failures: List[Dict], out_path: str,
              font_size: int = DEFAULT_PDF_FONT_SIZE,
              font_files: Optional[Tuple[str, str]] = None,
              ratio: str = DEFAULT_PDF_RATIO, two_col: bool = False):
    pdf = FPDF(format=PDF_RATIOS.get(ratio, "A4"))
    pdf.set_auto_page_break(auto=True, margin=15)
    font_regular, font_bold = font_files or find_korean_font()
    pdf.add_font("Malgun", "", font_regular)
    pdf.add_font("Malgun", "B", font_bold)

    size_title = font_size + 3
    size_meta = max(7, font_size - 2)

    def hgt(pt: float) -> float:
        return round(pt * 0.62, 1)  # 글자 크기에 비례한 줄 높이

    # multi_cell 기본값(new_x=RIGHT)을 쓰면 커서가 오른쪽에 남아 다음 full-width
    # multi_cell의 가용 폭이 거의 0이 되어 무한루프에 빠지므로, 매번 왼쪽 여백으로 복귀시킨다.
    # URL처럼 공백 없이 긴 문자열도 줄바꿈되도록 문자 단위 줄바꿈(CHAR) 사용.
    def line(text: str, height: float):
        pdf.multi_cell(0, height, text, wrapmode=WrapMode.CHAR, new_x="LMARGIN", new_y="NEXT")

    def col_flow(text: str):
        with pdf.text_columns(ncols=2, gutter=PDF_COLUMN_GUTTER,
                              line_height=PDF_LINE_HEIGHT_RATIO,
                              wrapmode=WrapMode.CHAR) as cols:
            cols.write(text)

    def split_tail(text: str) -> Tuple[str, str]:
        """2단 조판의 마지막 페이지에 떨어질 잔량을 미리 계산해 (앞부분, 잔량)으로 자른다.

        fpdf2의 text_columns는 왼쪽 단을 페이지 바닥까지 채운 뒤 오른쪽 단으로 넘어가므로,
        잔량이 두어 줄뿐이면 마지막 페이지가 '좁은 왼쪽 단에 몇 줄 + 나머지 백지'가 된다.
        그 페이지만 전폭 1단으로 돌리기 위해 자를 지점을 찾는다.
        잔량이 넉넉하거나(2단이 제 역할을 함) 위치 추적에 실패하면 ("", "")를 돌려
        기존 2단 흐름을 그대로 쓰게 한다.
        줄 높이·단 폭은 text_columns가 쓰는 값과 같아야 하므로 그대로 재현해서 계산한다.
        """
        line_h = pdf.font_size * PDF_LINE_HEIGHT_RATIO   # text_columns의 줄 높이(mm)
        col_w = (pdf.w - pdf.l_margin - pdf.r_margin - PDF_COLUMN_GUTTER) / 2
        lines = pdf.multi_cell(w=col_w, h=line_h, text=text, wrapmode=WrapMode.CHAR,
                               dry_run=True, output=MethodReturnValue.LINES,
                               new_x="LMARGIN", new_y="NEXT")
        if not lines:
            return "", ""
        bottom = pdf.h - pdf.b_margin
        # 한 단에 들어가는 줄 수. 첫 페이지는 제목/메타가 차지한 만큼 줄어든다.
        first_cap = int((bottom - max(pdf.t_margin, pdf.y)) / line_h + 1e-9)
        page_cap = int((bottom - pdf.t_margin) / line_h + 1e-9)
        if first_cap < 1 or page_cap < 1:
            return "", ""
        if len(lines) <= first_cap * 2:      # 한 페이지로 끝나는 기사
            tail_n, col_cap = len(lines), first_cap
        else:
            rest = len(lines) - first_cap * 2
            tail_n = rest % (page_cap * 2) or page_cap * 2   # 딱 떨어지면 마지막 페이지가 꽉 찬 것
            col_cap = page_cap
        if tail_n > col_cap * PDF_TAIL_FULLWIDTH_RATIO:
            return "", ""                    # 잔량이 충분 → 2단 유지
        # 잘라낸 줄들을 원문에서 순서대로 훑어 자를 위치(문자 오프셋)를 구한다.
        cut = 0
        for wrapped in lines[:len(lines) - tail_n]:
            piece = wrapped.strip()
            if not piece:                    # 빈 줄(문단 사이)은 건너뛴다
                continue
            idx = text.find(piece, cut)
            if idx < 0:
                return "", ""
            cut = idx + len(piece)
        return text[:cut], text[cut:].strip()

    # 본문은 2단 조판 옵션에 따라 흐름이 달라진다(제목/메타는 항상 전폭).
    def body_block(text: str):
        if not two_col:
            line(text, hgt(font_size))
            return
        head, tail = split_tail(text)
        if not tail:                         # 잔량이 넉넉함 → 통째로 2단
            col_flow(text)
            return
        if head:
            col_flow(head)
            pdf.add_page()
        line(tail, hgt(font_size))           # 마지막 페이지 잔량만 전폭 1단

    for art in articles:
        pdf.add_page()
        pdf.set_font("Malgun", "B", size_title)
        line(art["title"], hgt(size_title))
        pdf.ln(2)

        meta = " | ".join(v for v in (art["press"], art["date"], art["reporter"]) if v)
        pdf.set_font("Malgun", "", size_meta)
        if meta:
            line(meta, hgt(size_meta))
        line(art["url"], hgt(size_meta))
        pdf.ln(4)

        pdf.set_font("Malgun", "", font_size)
        body_block(art["body"])

    if failures:
        pdf.add_page()
        pdf.set_font("Malgun", "B", font_size + 1)
        line("수집 실패 목록", hgt(font_size + 1))
        pdf.ln(2)
        pdf.set_font("Malgun", "", size_meta + 1)
        for fail in failures:
            line(f"- {fail['url']} : {fail['reason']}", hgt(size_meta + 1))

    pdf.output(out_path)


def build_pdf_output_path(label: str, mode: str, run_stamp: str = "",
                          suffix: str = "") -> str:
    out_dir = os.path.join(pdf_root(), month_dir_name(label))
    os.makedirs(out_dir, exist_ok=True)
    stamp = f"_{run_stamp}" if run_stamp else ""
    return os.path.join(out_dir, f"news_pdf_{mode}_{label}{stamp}{suffix}.pdf")


def build_pdf_split_dir(date: str, run_stamp: str = "") -> str:
    # 기사별 개별 PDF 저장 폴더: 뉴스_PDF/2026_07/기사별_20260707_1030/
    stamp = f"_{run_stamp}" if run_stamp else ""
    out_dir = os.path.join(pdf_root(), month_dir_name(date), f"기사별_{date}{stamp}")
    os.makedirs(out_dir, exist_ok=True)
    return out_dir


def sanitize_filename(name: str, max_len: int = 40) -> str:
    # Windows 파일명 금지 문자 제거 + 길이 제한
    name = re.sub(r'[\\/:*?"<>|\r\n\t]', ' ', name)
    name = re.sub(r'\s+', ' ', name).strip()
    return name[:max_len].rstrip() or "제목없음"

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
    if getattr(args, "today", False):  # 스케줄러 자동 실행용: dates.txt 무시하고 오늘만
        return [get_today_str()], {}

    if args.date_range:
        return parse_range_string(args.date_range), {}

    # exe로 빌드된 경우 exe 폴더, 스크립트면 스크립트 폴더 → 그다음 현재 폴더 순으로 탐색
    for d in (app_base_dir(), os.getcwd()):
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


def pick_pdf_items(rankings: List[Dict], papers: Optional[List[Dict]],
                   pdf_top: int, paper_top: int,
                   use_ranking: bool = True, use_paper: bool = False) -> List[Dict]:
    """PDF 본문을 받을 기사를 고른다(URL 기준 중복 제거).
    - 랭킹: 신문사당 pdf_top건. 네이버가 20건까지만 주므로 그게 사실상 상한
    - 지면기사: 신문사당 paper_top건. 랭킹과 병행하면 합산된다
    """
    seen = set()
    items: List[Dict] = []

    if use_ranking:
        per_press = Counter()
        for r in rankings:  # crawl_press_ranking이 rank순으로 정렬해 반환
            if per_press[r["press"]] >= pdf_top or r["url"] in seen:
                continue
            seen.add(r["url"])
            per_press[r["press"]] += 1
            items.append(r)

    if use_paper and papers:
        per_press = Counter()
        for a in papers:
            if per_press[a["press"]] >= paper_top or a["url"] in seen:
                continue
            seen.add(a["url"])
            per_press[a["press"]] += 1
            # 지면기사는 순위·조회수가 없어 목록 순서를 순번으로 쓴다
            items.append({"press": a["press"], "rank": per_press[a["press"]],
                          "views": None, "title": a["title"], "url": a["url"]})

    return items


def fetch_pdf_bodies(session, items: List[Dict], date: str, timeout: int,
                     progress_width: int = 120) -> Tuple[List[Dict], List[Dict]]:
    """고른 기사들의 본문을 받는다. 반환: (기사, 실패목록)
    실패 항목에는 신문사를 함께 남겨 신문사별 PDF에 나눠 담을 수 있게 한다."""
    n_press = len({it["press"] for it in items}) or 1
    total = len(items)
    articles: List[Dict] = []
    failures: List[Dict] = []

    for i, it in enumerate(items, 1):
        title_short = (it.get("title") or "")[:28]
        progress_line(
            f"{date} | 본문 수집 [{i}/{total}] {it['press']} {it.get('rank', '?')}위: {title_short}",
            width=progress_width,
        )
        article, err = fetch_article_body(session, it["url"], timeout)
        if article:
            articles.append(article)
        else:
            failures.append({"press": it["press"], "url": it["url"], "reason": err})
            progress_clear(progress_width)
            print(f"[경고] 본문 실패 [{i}/{total}] {it['press']}: {err}")
        if i < total:
            time.sleep(pick_body_delay(n_press, total))

    progress_done(f"{date} | 본문 수집 완료: 성공 {len(articles)}건 / 실패 {len(failures)}건",
                  width=progress_width)
    return articles, failures


def group_by_press(articles: List[Dict], failures: List[Dict],
                   split_press: bool) -> List[Tuple[str, List[Dict], List[Dict]]]:
    """PDF로 묶을 단위를 나눈다. 반환: [(파일명 접미사, 기사, 실패)]
    split_press=False면 통째로 하나, True면 신문사마다 하나씩."""
    if not split_press:
        return [("", articles, failures)]

    groups: Dict[str, List[Dict]] = {}
    for art in articles:
        groups.setdefault(art.get("press") or "기타", []).append(art)

    out = []
    for press in sorted(groups):
        fails = [f for f in failures if f.get("press") == press]
        out.append((f"_{sanitize_filename(press, 12)}", groups[press], fails))
    return out


def write_top_pdfs(articles: List[Dict], failures: List[Dict], name_label: str,
                   run_stamp: str, split: bool, split_press: bool, date: str,
                   progress_width: int = 120,
                   pdf_font_size: int = DEFAULT_PDF_FONT_SIZE,
                   pdf_font_files: Optional[Tuple[str, str]] = None,
                   pdf_ratio: str = DEFAULT_PDF_RATIO,
                   pdf_two_col: bool = False) -> Optional[str]:
    """모아둔 기사로 PDF를 만든다. 반환: 마지막으로 만든 파일(또는 폴더) 경로."""
    if not articles:
        print("[경고] 본문 수집에 성공한 기사가 없어 PDF를 만들지 않습니다.")
        return None

    if split:  # 기사별 개별 PDF (신문사별 분리보다 우선)
        out_dir = build_pdf_split_dir(name_label, run_stamp=run_stamp)
        for idx, art in enumerate(articles, 1):
            progress_line(f"{date} | PDF 생성 [{idx}/{len(articles)}] {art['title'][:30]}",
                          width=progress_width)
            fname = (f"{idx:03d}_{sanitize_filename(art['press'], 12)}_"
                     f"{sanitize_filename(art['title'], 30)}.pdf")
            build_pdf([art], [], os.path.join(out_dir, fname),
                      font_size=pdf_font_size, font_files=pdf_font_files,
                      ratio=pdf_ratio, two_col=pdf_two_col)
        progress_done()
        if failures:
            with open(os.path.join(out_dir, "수집실패목록.txt"), "w", encoding="utf-8") as f:
                for fail in failures:
                    f.write(f"{fail['url']} : {fail['reason']}\n")
        print(f"[저장] 기사별 PDF 저장 완료: {out_dir} (기사 {len(articles)}건, 실패 {len(failures)}건)")
        return out_dir

    last_path = None
    for suffix, arts, fails in group_by_press(articles, failures, split_press):
        out_path = build_pdf_output_path(name_label, "top20", run_stamp=run_stamp,
                                         suffix=suffix)
        build_pdf(arts, fails, out_path, font_size=pdf_font_size,
                  font_files=pdf_font_files, ratio=pdf_ratio, two_col=pdf_two_col)
        print(f"[저장] PDF 저장 완료: {out_path} (기사 {len(arts)}건, 실패 {len(fails)}건)")
        last_path = out_path
    return last_path


def make_top_pdf(session, date: str, rankings: List[Dict], pdf_top: int,
                 timeout: int, progress_width: int = 120, run_stamp: str = "",
                 split: bool = False, label: str = "",
                 pdf_font_size: int = DEFAULT_PDF_FONT_SIZE,
                 pdf_font_files: Optional[Tuple[str, str]] = None,
                 pdf_ratio: str = DEFAULT_PDF_RATIO,
                 pdf_two_col: bool = False,
                 papers: Optional[List[Dict]] = None,
                 paper_top: int = 0,
                 use_ranking: bool = True,
                 split_press: bool = False) -> Optional[str]:
    """하루치 PDF 생성(랭킹/지면기사 → 본문 → PDF).
    - split=True : 기사별 개별 PDF → 기사별_날짜_시각\\NNN_신문사_제목.pdf
    - split_press=True: 신문사마다 PDF 하나씩 (파일명 끝에 _신문사)
    - label: 파일명 날짜 부분을 수집 날짜 대신 이 값(예: 오늘)으로 사용
    반환: 생성된 파일(또는 폴더) 경로, 실패 시 None"""
    name_label = label or date
    items = pick_pdf_items(rankings, papers, pdf_top, paper_top,
                           use_ranking=use_ranking, use_paper=paper_top > 0)
    if not items:
        print("[경고] PDF 대상 기사가 없습니다(수집 대상 미선택 또는 미수집).")
        return None

    n_press = len({it["press"] for it in items})
    print(f"[정보] PDF 본문 수집 대상: {len(items)}건 (신문사 {n_press}곳, 딜레이 자동) → "
          f"{'기사별 개별 PDF' if split else ('신문사별 PDF' if split_press else '단일 PDF 묶음')}")

    articles, failures = fetch_pdf_bodies(session, items, date, timeout, progress_width)
    return write_top_pdfs(articles, failures, name_label, run_stamp, split, split_press,
                          date, progress_width, pdf_font_size, pdf_font_files,
                          pdf_ratio, pdf_two_col)

# ========================================
# 키워드 추출: 저장된 수집 엑셀에서 제목에 키워드가 포함된 기사 추리기
# ========================================
_SEARCH_SKIP_DIRS = {".git", "__pycache__", "build", "build_basic",
                     "dist", "dist_basic", "dist_nuitka", "뉴스_PDF", "node_modules"}


def find_saved_excels(date_filter: Optional[List[str]] = None) -> List[Tuple[str, str]]:
    """저장 폴더에서 수집 엑셀 목록을 찾는다. 반환: [(수집날짜, 경로)] 날짜순.
    기준 폴더(OUTPUT_BASE_DIR, 비었으면 현재 폴더) 전체를 훑되 빌드/캐시 폴더는 제외."""
    base = OUTPUT_BASE_DIR or "."
    out: List[Tuple[str, str]] = []
    for dirpath, dirs, files in os.walk(base):
        dirs[:] = [d for d in dirs if d not in _SEARCH_SKIP_DIRS]
        for f in files:
            m = re.match(r"naver_news_all_(\d{8}).*\.xlsx$", f)
            if not m:
                continue
            if date_filter and m.group(1) not in date_filter:
                continue
            out.append((m.group(1), os.path.join(dirpath, f)))
    out.sort()
    return out


def search_saved_articles(keyword: str, date_filter: Optional[List[str]] = None,
                          presses: Optional[set] = None,
                          progress_width: int = 120) -> Tuple[List[Dict], int]:
    """저장된 엑셀들의 기사 제목에서 키워드(대소문자 무시)를 찾는다.
    반환: (매칭 기사 목록[date/press/title/url], 검색한 파일 수). URL 중복 제거."""
    kw = keyword.lower()
    files = find_saved_excels(date_filter)
    seen = set()
    matches: List[Dict] = []
    for i, (date, path) in enumerate(files, 1):
        progress_line(f"검색 [{i}/{len(files)}] {os.path.basename(path)} | 일치 {len(matches)}건",
                      width=progress_width)
        for art in load_existing_articles(path):
            if kw not in art["title"].lower():
                continue
            if presses and art["press"] not in presses:
                continue
            if art["url"] in seen:
                continue
            seen.add(art["url"])
            matches.append({"date": date, **art})
    progress_done(f"검색 완료: 파일 {len(files)}개에서 {len(matches)}건 일치", width=progress_width)
    return matches, len(files)


def save_search_excel(keyword: str, matches: List[Dict], run_stamp: str = "") -> str:
    out_dir = os.path.join(excel_root(), "검색")
    os.makedirs(out_dir, exist_ok=True)
    stamp = f"_{run_stamp}" if run_stamp else ""
    path = os.path.join(
        out_dir, f"검색_{sanitize_filename(keyword, 20)}_{get_today_str()}{stamp}.xlsx")
    df = pd.DataFrame(matches)[["date", "press", "title", "url"]]
    df.insert(0, "no", range(1, len(df) + 1))
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="검색결과", index=False)
        ws = writer.book["검색결과"]
        apply_hyperlinks(ws, link_on_title=True)
        autofit_worksheet_columns(ws)
        apply_table_ui(ws)
    return path


def make_search_pdf(session, keyword: str, items: List[Dict], timeout: int,
                    run_stamp: str = "", split: bool = False,
                    pdf_font_size: int = DEFAULT_PDF_FONT_SIZE,
                    pdf_font_files: Optional[Tuple[str, str]] = None,
                    pdf_ratio: str = DEFAULT_PDF_RATIO,
                    pdf_two_col: bool = False,
                    progress_width: int = 120) -> Optional[str]:
    """키워드로 추려낸 기사들의 본문을 받아 PDF 생성(묶음 또는 기사별)."""
    label = f"검색_{sanitize_filename(keyword, 20)}_{get_today_str()}"
    stamp = f"_{run_stamp}" if run_stamp else ""
    n_press = len({it["press"] for it in items}) or 1
    total = len(items)
    print(f"[정보] PDF 본문 수집 대상: {total}건 (언론사 {n_press}곳, 딜레이 자동) → "
          f"{'기사별 개별 PDF' if split else '단일 PDF 묶음'}")

    articles: List[Dict] = []
    failures: List[Dict] = []
    for i, it in enumerate(items, 1):
        progress_line(f"검색 본문 [{i}/{total}] {it['press']}: {(it.get('title') or '')[:28]}",
                      width=progress_width)
        article, err = fetch_article_body(session, it["url"], timeout)
        if article:
            articles.append(article)
        else:
            failures.append({"url": it["url"], "reason": err})
            progress_clear(progress_width)
            print(f"[경고] 본문 실패 [{i}/{total}] {it['press']}: {err}")
        if i < total:
            time.sleep(pick_body_delay(n_press))
    progress_done(f"본문 수집 완료: 성공 {len(articles)}건 / 실패 {len(failures)}건",
                  width=progress_width)

    if not articles:
        print("[경고] 본문 수집에 성공한 기사가 없어 PDF를 만들지 않습니다.")
        return None

    base_dir = os.path.join(pdf_root(), "검색")
    if split:
        out_dir = os.path.join(base_dir, f"{label}{stamp}")
        os.makedirs(out_dir, exist_ok=True)
        for idx, art in enumerate(articles, 1):
            progress_line(f"PDF 생성 [{idx}/{len(articles)}] {art['title'][:30]}", width=progress_width)
            fname = (f"{idx:03d}_{sanitize_filename(art['press'], 12)}_"
                     f"{sanitize_filename(art['title'], 30)}.pdf")
            build_pdf([art], [], os.path.join(out_dir, fname),
                      font_size=pdf_font_size, font_files=pdf_font_files,
                      ratio=pdf_ratio, two_col=pdf_two_col)
        progress_done()
        if failures:
            with open(os.path.join(out_dir, "수집실패목록.txt"), "w", encoding="utf-8") as f:
                for fail in failures:
                    f.write(f"{fail['url']} : {fail['reason']}\n")
        print(f"[저장] 기사별 PDF 저장 완료: {out_dir} (기사 {len(articles)}건, 실패 {len(failures)}건)")
        return out_dir

    os.makedirs(base_dir, exist_ok=True)
    out_path = os.path.join(base_dir, f"{label}{stamp}.pdf")
    build_pdf(articles, failures, out_path, font_size=pdf_font_size, font_files=pdf_font_files,
              ratio=pdf_ratio, two_col=pdf_two_col)
    print(f"[저장] PDF 저장 완료: {out_path} (기사 {len(articles)}건, 실패 {len(failures)}건)")
    return out_path

# ========================================
# 콘솔(CLI) 모드
# ========================================
def run_search_mode(args):
    """--search: 저장된 수집 엑셀에서 키워드 추출 (크롤링 없음, --pdf 시 본문만 요청)"""
    keyword = args.search.strip()
    date_filter = parse_range_string(args.date_range) if args.date_range else None
    presses = {OID_TO_NAME.get(o, o) for o in args.oids} if args.oids else None
    run_stamp = datetime.now().strftime("%H%M")

    print("========================================")
    print(f"키워드 추출: '{keyword}'")
    print(f"- 검색 위치: {OUTPUT_BASE_DIR or os.getcwd()}")
    print(f"- 파일 날짜: {date_filter[0]} ~ {date_filter[-1]}" if date_filter else "- 파일 날짜: 전체")
    print(f"- 언론사 필터: {sorted(presses)}" if presses else "- 언론사 필터: 전체")
    print("========================================\n")

    matches, n_files = search_saved_articles(keyword, date_filter, presses,
                                             progress_width=args.progress_width)
    if not matches:
        print("[결과] 일치하는 기사가 없습니다.")
        return

    path = save_search_excel(keyword, matches, run_stamp=run_stamp)
    print(f"[저장] 검색 결과 엑셀: {path} ({len(matches)}건)")

    if args.pdf:
        session = build_session(retries=args.retries, backoff=args.backoff)
        pdf_font_files = resolve_pdf_font(custom_path=args.pdf_font)
        make_search_pdf(session, keyword, matches, args.timeout, run_stamp=run_stamp,
                        split=args.pdf_split, pdf_font_size=args.pdf_font_size,
                        pdf_font_files=pdf_font_files, pdf_ratio=args.pdf_ratio,
                        pdf_two_col=args.pdf_2col, progress_width=args.progress_width)


def main():
    # 콘솔 없이 실행(pythonw/스케줄러)되면 stdout이 None이라 진행률 출력에서 죽음 → 무시로 대체
    if sys.stdout is None:
        sys.stdout = open(os.devnull, "w", encoding="utf-8")
    if sys.stderr is None:
        sys.stderr = open(os.devnull, "w", encoding="utf-8")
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
    parser.add_argument("--today", action="store_true",
                        help="dates.txt를 무시하고 오늘 날짜만 수집 (스케줄러 자동 실행용)")
    parser.add_argument("--range", dest="date_range",
                        help="날짜 범위 (예: 20260101-20260105 또는 2026-01-01~2026-01-05)")
    parser.add_argument("--out-dir", default="",
                        help="엑셀/PDF 저장 기준 폴더 (기본: 현재 폴더 아래 뉴스/뉴스_PDF)")
    parser.add_argument("--name-today", action="store_true",
                        help="파일명을 수집 날짜 대신 오늘 날짜로 저장")
    parser.add_argument("--search", default="",
                        help="크롤링 대신 저장된 수집 엑셀의 제목에서 키워드를 추려 별도 엑셀로 저장. "
                             "--range로 파일 날짜 제한, --oids로 언론사 필터, --pdf로 매칭 기사 본문 PDF")
    parser.add_argument("--max-page", type=int, default=DEFAULT_MAX_PAGE)
    parser.add_argument("--timeout", type=int, default=DEFAULT_TIMEOUT)
    parser.add_argument("--delay", type=float, default=DEFAULT_DELAY, help="목록 페이지 요청 간 대기 시간(초)")
    parser.add_argument("--retries", type=int, default=DEFAULT_RETRIES, help="요청 실패 시 재시도 횟수")
    parser.add_argument("--backoff", type=float, default=DEFAULT_BACKOFF, help="재시도 간 대기 증가 계수")
    parser.add_argument("--link-on-title", action="store_true")
    parser.add_argument("--oids", nargs="*", default=None,
                        help=f"수집할 언론사 oid 목록(기본 {len(DEFAULT_OIDS)}곳). "
                             "'all'이면 지면 제공 언론사 전체(30곳)")
    parser.add_argument("--progress-width", type=int, default=120, help="진행률 라인 폭")
    parser.add_argument("--summary", action="store_true", help="날짜별 신문사 수집 요약 출력")
    parser.add_argument("--no-ranking", action="store_true", help="랭킹 시트 생략")
    parser.add_argument("--pdf", action="store_true",
                        help="랭킹 상위 기사 본문을 받아 날짜별 PDF도 생성")
    parser.add_argument("--pdf-top", type=int, default=DEFAULT_PDF_TOP,
                        help=f"신문사당 '많이 본 뉴스' 랭킹 상위 몇 건까지 본문을 PDF에 담을지 "
                             f"(기본 {DEFAULT_PDF_TOP}=TOP20 전체, 줄이면 요청 수·시간 비례 감소)")
    parser.add_argument("--pdf-split", action="store_true",
                        help="PDF를 기사별 개별 파일로 저장 (기본: 하나의 PDF로 묶음)")
    parser.add_argument("--pdf-font", default="",
                        help="PDF 한글 글꼴 파일 경로 (ttf/ttc/otf, 예: C:\\Windows\\Fonts\\NanumMyeongjo.ttf). "
                             "미지정 시 OS 자동 탐색")
    parser.add_argument("--pdf-font-size", type=int, default=DEFAULT_PDF_FONT_SIZE,
                        help=f"PDF 본문 글자 크기 pt (기본 {DEFAULT_PDF_FONT_SIZE}, 제목 +3/메타 -2 비례)")
    parser.add_argument("--pdf-ratio", choices=list(PDF_RATIOS), default=DEFAULT_PDF_RATIO,
                        help=f"PDF 용지 비율 (기본 {DEFAULT_PDF_RATIO}. A4 외에는 가로 297mm 고정 가로형)")
    parser.add_argument("--pdf-2col", action="store_true",
                        help="PDF 본문을 2단으로 조판 (가로가 넓은 16:9/21:9에서 권장)")
    parser.add_argument("--pdf-no-ranking", action="store_true",
                        help="PDF에서 '많이 본 뉴스'를 제외 (지면기사만 담을 때)")
    parser.add_argument("--pdf-paper", type=int, default=0, metavar="N",
                        help="지면기사도 신문사당 N건 PDF에 담기 (랭킹과 합산, 0=사용 안 함). "
                             "랭킹은 네이버가 20건까지만 주므로 더 담으려면 이 옵션을 쓴다")
    parser.add_argument("--pdf-split-press", action="store_true",
                        help="신문사마다 PDF를 따로 저장 (파일명 끝에 _신문사)")
    parser.add_argument("--pdf-merge-range", action="store_true",
                        help="기간 수집 시 날짜별로 나누지 않고 전체를 하나의 PDF로 통합")
    args = parser.parse_args()

    if args.out_dir:
        set_output_base(args.out_dir)

    if args.oids == ["all"]:
        args.oids = list(OID_TO_NAME.keys())

    # 키워드 추출 모드: 크롤링 없이 저장된 결과에서 추려냄
    if args.search:
        run_search_mode(args)
        return

    args.oids = args.oids or DEFAULT_OIDS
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
    pdf_mode_txt = "기사별 개별 파일" if args.pdf_split else "하나로 묶음"
    pdf_col_txt = "2단" if args.pdf_2col else "1단"
    print(f"- PDF 생성: {'예 (신문사당 ' + str(args.pdf_top) + '건, ' + pdf_mode_txt + ', 글자 ' + str(args.pdf_font_size) + 'pt, ' + args.pdf_ratio + ' ' + pdf_col_txt + ', 딜레이 자동)' if args.pdf else '아니오(엑셀만)'}")
    if args.out_dir:
        print(f"- 저장 폴더: {args.out_dir}")
    if args.name_today:
        print("- 파일명: 오늘 날짜 기준")
    if agenda_opts:
        print(f"- 의제비교 설정(dates.txt): {agenda_opts}")
    print("========================================")
    print("진행중에는 같은 줄이 계속 갱신됩니다.\n")

    session = build_session(retries=args.retries, backoff=args.backoff)

    total_files = 0
    t0_all = time.time()
    # 출력 파일명에 붙는 실행 시각(HHMM) — 실행할 때마다 새 파일 생성
    run_stamp = datetime.now().strftime("%H%M")
    # 파일명을 오늘 날짜로 저장하는 옵션(수집 날짜와 무관하게 실행일 기준)
    file_label = get_today_str() if args.name_today else ""
    if file_label and len(dates) > 1:
        print("[정보] 오늘 날짜 파일명 옵션: 기간 수집 시 엑셀은 한 파일로 병합되고, "
              "묶음 PDF는 첫 날짜만 생성됩니다.")
    pdf_font_files = resolve_pdf_font(custom_path=args.pdf_font) if args.pdf else None

    # 언론사별 가장 많이 본 뉴스(실시간 1시간 집계 스냅샷)는 실행 시점 데이터라
    # 한 번만 수집하고 오늘 날짜 파일에만 넣는다
    today = get_today_str()
    office_top: List[Dict] = []
    if not args.no_ranking and today in dates:
        office_top = crawl_office_top_articles(session, args.timeout)
        if office_top:
            print(f"[정보] 언론사별 가장 많이 본 뉴스 {len(office_top)}건 수집 (오늘 날짜 파일에 포함)")

    # 기간 통합 PDF용 누적 버퍼(--pdf-merge-range)
    merged_articles: List[Dict] = []
    merged_failures: List[Dict] = []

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
            file_label=file_label,
        )
        dt = time.time() - t0

        if result:
            filename, total_count = result
            total_files += 1
            print(f"[저장] 저장 완료: {filename} (기사 {total_count}개, {dt:.1f}s)")
        else:
            print(f"[경고] 저장할 기사가 없습니다. (엑셀 생성 안 함, {dt:.1f}s)")

        if args.pdf:
            if args.pdf_merge_range and len(dates) > 1:
                # 기간 통합: 날짜마다 본문만 모아두고 마지막에 한 번에 PDF로 만든다
                items = pick_pdf_items(rankings, all_articles, args.pdf_top,
                                       args.pdf_paper,
                                       use_ranking=not args.pdf_no_ranking,
                                       use_paper=args.pdf_paper > 0)
                arts, fails = fetch_pdf_bodies(session, items, date, args.timeout,
                                               args.progress_width)
                merged_articles.extend(arts)
                merged_failures.extend(fails)
            else:
                make_top_pdf(session, date, rankings, args.pdf_top,
                             args.timeout, progress_width=args.progress_width,
                             run_stamp=run_stamp, split=args.pdf_split,
                             label=file_label, pdf_font_size=args.pdf_font_size,
                             pdf_font_files=pdf_font_files, pdf_ratio=args.pdf_ratio,
                             pdf_two_col=args.pdf_2col,
                             papers=all_articles, paper_top=args.pdf_paper,
                             use_ranking=not args.pdf_no_ranking,
                             split_press=args.pdf_split_press)

        if args.summary:
            print("— 신문사별 수집 요약 —")
            # 매핑 순서를 최대한 유지하며 출력
            for oid in args.oids:
                press = OID_TO_NAME.get(oid, oid)
                print(f"  - {press}: {per_press_counter.get(press, 0)}개")
            print()

    if merged_articles:
        span = f"{dates[0]}-{dates[-1]}"
        write_top_pdfs(merged_articles, merged_failures, file_label or span, run_stamp,
                       split=args.pdf_split, split_press=args.pdf_split_press,
                       date=span, progress_width=args.progress_width,
                       pdf_font_size=args.pdf_font_size, pdf_font_files=pdf_font_files,
                       pdf_ratio=args.pdf_ratio, pdf_two_col=args.pdf_2col)

    dt_all = time.time() - t0_all
    print(f"\n[완료] 전체 완료: 생성된 엑셀 {total_files}개 / 날짜 {len(dates)}개 (총 {dt_all:.1f}s)")

# ========================================
# GUI 모드
# ========================================
class _QueueWriter:
    """크롤링 함수들의 print/진행률(\r) 출력을 GUI로 넘기는 stdout 대체.
    - 줄바꿈으로 확정된 줄   → ("line", 내용)  : 로그창에 쌓임
    - \r로 갱신되는 진행 상황 → ("status", 내용): 상태줄에 실시간 표시"""

    def __init__(self, q: "queue.Queue[tuple]"):
        self.q = q
        self._buf = ""

    def write(self, s: str):
        self._buf += s
        while "\n" in self._buf:
            line, self._buf = self._buf.split("\n", 1)
            line = line.split("\r")[-1].strip()
            if line:
                self.q.put(("line", line))
        if "\r" in self._buf:
            self._buf = self._buf.split("\r")[-1]
            status = self._buf.strip()
            if status:
                self.q.put(("status", status))

    def flush(self):
        pass


class PdfGuiApp:
    def __init__(self, root):
        self.root = root
        root.title("네이버 지면뉴스 수집 (Excel / PDF)")

        self.log_queue: "queue.Queue[tuple]" = queue.Queue()
        self.worker: threading.Thread | None = None
        self.last_out_dir: str | None = None

        settings = self._load_settings()
        # 저장된 적 없으면(첫 실행) 기본 8곳. 빈 리스트([])는 '전체 해제'를 의도한 것이므로 그대로 유지.
        # ( `... or DEFAULT_OIDS` 로 쓰면 빈 리스트가 falsy라 전체 해제가 기본값으로 되돌아감 )
        saved_oids = settings.get("oids")
        if saved_oids is None:
            saved_oids = DEFAULT_OIDS

        # 작업(task): collect=뉴스 수집 / collect_kw=수집+키워드 분류 / search=키워드 검색
        # 예전 설정에서 마이그레이션(output_mode, 또는 collect+collect_keyword 체크)
        task, out_excel, out_pdf = self._migrate_task(settings)
        self.task_mode = tk.StringVar(value=task)
        self.out_excel_var = tk.BooleanVar(value=settings.get("out_excel", out_excel))
        self.out_pdf_var = tk.BooleanVar(value=settings.get("out_pdf", out_pdf))

        # 저장된 적 없으면 오늘 날짜. 빈 문자열("")은 검색 모드의 '전체 기간'을 의도한 것이라 유지.
        # (수집 모드에서 비어 있어도 실행 시 오늘로 처리되므로 안전)
        _saved_date = settings.get("date_range")
        self.date_var = tk.StringVar(value=get_today_str() if _saved_date is None else _saved_date)
        self.out_dir_var = tk.StringVar(value=settings.get("out_dir", ""))
        self.name_today_var = tk.BooleanVar(value=settings.get("name_today", False))
        self.pdf_top_var = tk.IntVar(value=settings.get("pdf_top", DEFAULT_PDF_TOP))
        self.pdf_split_var = tk.BooleanVar(value=settings.get("pdf_split", False))
        self.pdf_font_var = tk.StringVar(value=settings.get("pdf_font_name", ""))
        self.pdf_font_custom = settings.get("pdf_font_custom", "")
        self.pdf_font_size_var = tk.IntVar(value=settings.get("pdf_font_size", DEFAULT_PDF_FONT_SIZE))
        self.pdf_ratio_var = tk.StringVar(value=settings.get("pdf_ratio", DEFAULT_PDF_RATIO))
        self.pdf_2col_var = tk.BooleanVar(value=settings.get("pdf_2col", False))
        self.pdf_ranking_var = tk.BooleanVar(value=settings.get("pdf_ranking", True))
        self.pdf_paper_var = tk.IntVar(value=settings.get("pdf_paper", 0))
        self.pdf_split_press_var = tk.BooleanVar(value=settings.get("pdf_split_press", False))
        self.pdf_merge_range_var = tk.BooleanVar(value=settings.get("pdf_merge_range", False))
        self.sched_time_var = tk.StringVar(value=settings.get("sched_time", "07:00"))
        self.keyword_var = tk.StringVar(value=settings.get("keyword", ""))
        self.keyword_pdf_var = tk.BooleanVar(value=settings.get("keyword_pdf", False))
        self.status_var = tk.StringVar(value="대기 중")
        self.oid_vars: dict[str, tk.BooleanVar] = {}
        self._saved_oids = saved_oids

        self._build_widgets()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(150, self._poll_log_queue)

    @staticmethod
    def _migrate_task(settings: dict) -> Tuple[str, bool, bool]:
        # 현재 설정(task_mode) 우선, 없으면 예전 output_mode → (task, out_excel, out_pdf)
        out_excel = settings.get("out_excel", True)
        out_pdf = settings.get("out_pdf", False)
        task = settings.get("task_mode")
        if task in ("collect", "collect_kw", "search"):
            # 예전 'collect + collect_keyword 체크' → collect_kw 모드로 승격
            if task == "collect" and settings.get("collect_keyword"):
                task = "collect_kw"
            return task, out_excel, out_pdf
        old = settings.get("output_mode")
        mapping = {
            "excel": ("collect", True, False),
            "excel_pdf": ("collect", True, True),
            "pdf_only": ("collect", False, True),
            "keyword": ("search", True, False),
        }
        return mapping.get(old, ("collect", True, False))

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
        try:
            pdf_font_size = self.pdf_font_size_var.get()
        except tk.TclError:
            pdf_font_size = DEFAULT_PDF_FONT_SIZE
        try:
            pdf_paper = self.pdf_paper_var.get()
        except tk.TclError:
            pdf_paper = 0
        data = {
            "task_mode": self.task_mode.get(),
            "out_excel": self.out_excel_var.get(),
            "out_pdf": self.out_pdf_var.get(),
            "date_range": self.date_var.get().strip(),
            "out_dir": self.out_dir_var.get().strip(),
            "name_today": self.name_today_var.get(),
            "oids": [oid for oid, v in self.oid_vars.items() if v.get()],
            "pdf_top": pdf_top,
            "pdf_split": self.pdf_split_var.get(),
            "pdf_font_name": self.pdf_font_var.get(),
            "pdf_font_custom": self.pdf_font_custom,
            "pdf_font_size": pdf_font_size,
            "pdf_ratio": self.pdf_ratio_var.get(),
            "pdf_2col": self.pdf_2col_var.get(),
            "pdf_ranking": self.pdf_ranking_var.get(),
            "pdf_paper": pdf_paper,
            "pdf_split_press": self.pdf_split_press_var.get(),
            "pdf_merge_range": self.pdf_merge_range_var.get(),
            "sched_time": self.sched_time_var.get().strip(),
            "keyword": self.keyword_var.get().strip(),
            "keyword_pdf": self.keyword_pdf_var.get(),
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

        # === 1) 작업 선택 (라디오 3개) ===
        task_frame = ttk.LabelFrame(self.root, text="작업 선택")
        task_frame.pack(fill="x", **pad)
        ttk.Radiobutton(task_frame, text="뉴스 수집 (네이버에서 새로 가져오기)",
                        variable=self.task_mode, value="collect",
                        command=self._on_mode_change).pack(anchor="w")
        ttk.Radiobutton(task_frame, text="뉴스 수집 + 키워드 분류 (수집하면서 키워드 기사를 따로 분류)",
                        variable=self.task_mode, value="collect_kw",
                        command=self._on_mode_change).pack(anchor="w")
        ttk.Radiobutton(task_frame, text="키워드 검색 (이미 저장된 수집 결과에서 찾기)",
                        variable=self.task_mode, value="search",
                        command=self._on_mode_change).pack(anchor="w")

        # === 2) 출력 형식 (수집/수집+분류 모드, 체크박스) ===
        self.format_frame = ttk.LabelFrame(self.root, text="출력 형식 (원하는 것 체크)")
        fr = ttk.Frame(self.format_frame)
        fr.pack(fill="x", padx=4, pady=4)
        ttk.Checkbutton(fr, text="Excel (지면기사 정리)", variable=self.out_excel_var,
                        command=self._on_mode_change).pack(side="left")
        ttk.Checkbutton(fr, text="PDF (TOP 랭킹 본문)", variable=self.out_pdf_var,
                        command=self._on_mode_change).pack(side="left", padx=(12, 0))

        # === 2-b) 수집+키워드 분류 모드의 키워드 입력 ===
        self.collect_kw_frame = ttk.LabelFrame(self.root, text="키워드 분류")
        ckr = ttk.Frame(self.collect_kw_frame)
        ckr.pack(fill="x", padx=4, pady=4)
        ttk.Label(ckr, text="분류 키워드:").pack(side="left")
        ttk.Entry(ckr, textvariable=self.keyword_var, width=20).pack(side="left", padx=(4, 6))
        ttk.Label(ckr, text="이번에 수집한 기사 중 제목에 이 키워드가 든 것만 별도 엑셀(뉴스\\검색\\)로 저장",
                  foreground="gray40").pack(side="left")

        # --- 수집 옵션(모든 모드 공용) ---
        self.crawl_frame = ttk.LabelFrame(self.root, text="수집 옵션")

        date_row = ttk.Frame(self.crawl_frame)
        date_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(date_row, text="날짜(하루: 20260701 / 범위: 20260701-20260703):").pack(side="left")
        ttk.Entry(date_row, textvariable=self.date_var, width=24).pack(side="left", padx=(4, 0))

        save_row = ttk.Frame(self.crawl_frame)
        save_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(save_row, text="저장 폴더:").pack(side="left")
        ttk.Entry(save_row, textvariable=self.out_dir_var, width=44).pack(side="left", padx=(4, 4))
        ttk.Button(save_row, text="찾아보기", command=self._pick_out_dir).pack(side="left")
        ttk.Label(save_row, text="(비우면 프로그램 폴더 아래 뉴스/뉴스_PDF)",
                  foreground="gray40").pack(side="left", padx=(6, 0))

        ttk.Checkbutton(self.crawl_frame,
                        text="파일명을 오늘 날짜로 저장 (기간 수집 시 엑셀은 한 파일로 합쳐짐)",
                        variable=self.name_today_var).pack(anchor="w", padx=4)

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
        # 수집 대상: 랭킹은 네이버가 20건까지만 줘서 그게 상한, 지면기사는 건수 지정
        ttk.Checkbutton(row, text="많이 본 뉴스", variable=self.pdf_ranking_var).pack(side="left")
        ttk.Label(row, text="신문사당").pack(side="left", padx=(4, 0))
        ttk.Spinbox(row, from_=1, to=20, textvariable=self.pdf_top_var, width=4).pack(side="left", padx=(4, 12))
        ttk.Label(row, text="+ 지면기사 신문사당").pack(side="left")
        ttk.Spinbox(row, from_=0, to=100, textvariable=self.pdf_paper_var,
                    width=4).pack(side="left", padx=(4, 0))
        ttk.Label(row, text="건 (0=사용 안 함)").pack(side="left", padx=(2, 0))

        split_row = ttk.Frame(self.pdf_opt_frame)
        split_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(split_row, text="저장 방식:").pack(side="left")
        ttk.Radiobutton(split_row, text="하나의 PDF로 묶음", variable=self.pdf_split_var,
                        value=False).pack(side="left", padx=(4, 0))
        ttk.Radiobutton(split_row, text="기사별 개별 PDF", variable=self.pdf_split_var,
                        value=True).pack(side="left", padx=(4, 0))
        ttk.Checkbutton(split_row, text="신문사별로 나누기",
                        variable=self.pdf_split_press_var).pack(side="left", padx=(12, 0))
        ttk.Checkbutton(split_row, text="기간 전체를 하나로 통합",
                        variable=self.pdf_merge_range_var).pack(side="left", padx=(12, 0))

        font_row = ttk.Frame(self.pdf_opt_frame)
        font_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(font_row, text="글꼴:").pack(side="left")
        font_names = list(available_pdf_fonts().keys())
        self.font_combo = ttk.Combobox(font_row, textvariable=self.pdf_font_var,
                                       values=font_names, width=14, state="readonly")
        if not self.pdf_font_var.get() and font_names and not self.pdf_font_custom:
            self.pdf_font_var.set(font_names[0])
        self.font_combo.pack(side="left", padx=(4, 4))
        # 목록에서 고르면 직접 선택했던 ttf는 해제
        self.font_combo.bind("<<ComboboxSelected>>", lambda e: self._clear_custom_font())
        ttk.Button(font_row, text="ttf 직접 선택...", command=self._pick_font_file).pack(side="left")
        self.font_custom_label = ttk.Label(font_row, foreground="gray40")
        self.font_custom_label.pack(side="left", padx=(4, 0))
        self._update_font_custom_label()
        ttk.Label(font_row, text="본문 크기(pt):").pack(side="left", padx=(12, 0))
        ttk.Spinbox(font_row, from_=8, to=20, textvariable=self.pdf_font_size_var,
                    width=4).pack(side="left", padx=(4, 0))

        page_row = ttk.Frame(self.pdf_opt_frame)
        page_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(page_row, text="용지 비율:").pack(side="left")
        ttk.Combobox(page_row, textvariable=self.pdf_ratio_var, values=list(PDF_RATIOS),
                     width=6, state="readonly").pack(side="left", padx=(4, 12))
        ttk.Checkbutton(page_row, text="본문 2단 조판",
                        variable=self.pdf_2col_var).pack(side="left")
        pdf_help = (
            "· 각 신문사 '많이 본 뉴스' 랭킹에서 상위 몇 건까지 본문을 PDF에 담을지 정합니다.\n"
            "   (20 = TOP20 전체 / 엑셀의 랭킹 시트에는 값과 무관하게 항상 TOP20 전체가 들어감)\n"
            "· 저장 방식 — 묶음: 날짜별 PDF 1개 / 기사별: '기사별_날짜_시각' 폴더에 기사마다 PDF 1개씩\n"
            "· 요청 수 = 신문사 수 × 기사 수라서 값을 줄이면 수집 시간이 크게 짧아집니다.\n"
            "   예) 8곳 × 20건 = 160건(약 4분) / 8곳 × 5건 = 40건(약 1분) / 30곳 × 20건 = 600건(약 20분)\n"
            "· 본문 요청 딜레이: 언론사 수에 따라 자동 조절(8곳 이하 약 1.3초, 많을수록 1.5~2.3초 무작위)\n"
            "· 용지 비율 — A4(세로) 외에는 가로 297mm 고정 가로형. 16:9/21:9는 한 줄이 길어지므로\n"
            "   '본문 2단 조판'을 함께 켜는 것을 권합니다(제목·언론사 줄은 항상 전폭)."
        )
        ttk.Label(self.pdf_opt_frame, text=pdf_help, foreground="gray25",
                  justify="left").pack(anchor="w", padx=8, pady=(2, 6))

        # --- 키워드 추출 옵션(keyword 모드 전용) ---
        self.keyword_frame = ttk.LabelFrame(self.root, text="키워드 추출")
        kw_row = ttk.Frame(self.keyword_frame)
        kw_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(kw_row, text="키워드:").pack(side="left")
        ttk.Entry(kw_row, textvariable=self.keyword_var, width=24).pack(side="left", padx=(4, 12))
        ttk.Checkbutton(kw_row, text="매칭 기사 본문 PDF도 생성",
                        variable=self.keyword_pdf_var,
                        command=self._on_mode_change).pack(side="left")
        kw_help = (
            "· 저장 폴더의 수집 엑셀(naver_news_all_*.xlsx, 예전 news_02/03 포함) 제목에서 키워드를 찾습니다.\n"
            "· 날짜를 비우면 전체 파일 검색, 체크된 신문사만 결과에 포함(전체 선택 버튼 활용).\n"
            "· 결과: 뉴스\\검색\\검색_키워드_날짜_시각.xlsx (+ PDF 옵션 시 뉴스_PDF\\검색\\)"
        )
        ttk.Label(self.keyword_frame, text=kw_help, foreground="gray25",
                  justify="left").pack(anchor="w", padx=8, pady=(2, 6))

        # --- 시스템 등록(Windows 전용) ---
        self.sys_frame = ttk.LabelFrame(self.root, text="시스템 등록 (Windows)")
        self.sys_frame.pack(fill="x", **pad)

        su_row = ttk.Frame(self.sys_frame)
        su_row.pack(fill="x", padx=4, pady=(4, 0))
        ttk.Label(su_row, text="시작프로그램(로그인 시 GUI 자동 실행):").pack(side="left")
        self.startup_status = ttk.Label(su_row, text="-", foreground="gray40")
        self.startup_status.pack(side="left", padx=(4, 8))
        self.startup_reg_btn = ttk.Button(su_row, text="등록", width=6, command=self._startup_register)
        self.startup_reg_btn.pack(side="left")
        self.startup_unreg_btn = ttk.Button(su_row, text="해제", width=6, command=self._startup_unregister)
        self.startup_unreg_btn.pack(side="left", padx=(4, 0))

        sc_row = ttk.Frame(self.sys_frame)
        sc_row.pack(fill="x", padx=4, pady=(2, 4))
        ttk.Label(sc_row, text="매일 자동 수집(작업 스케줄러, 현재 화면 설정 사용):").pack(side="left")
        ttk.Entry(sc_row, textvariable=self.sched_time_var, width=6).pack(side="left", padx=(4, 0))
        self.sched_status = ttk.Label(sc_row, text="-", foreground="gray40")
        self.sched_status.pack(side="left", padx=(4, 8))
        self.sched_reg_btn = ttk.Button(sc_row, text="등록", width=6, command=self._scheduler_register)
        self.sched_reg_btn.pack(side="left")
        self.sched_unreg_btn = ttk.Button(sc_row, text="해제", width=6, command=self._scheduler_unregister)
        self.sched_unreg_btn.pack(side="left", padx=(4, 0))

        # --- 실행/로그 ---
        btn_frame = ttk.Frame(self.root)
        btn_frame.pack(**pad)
        self.run_button = ttk.Button(btn_frame, text="수집 시작", command=self._start)
        self.run_button.pack(side="left")
        self.open_folder_button = ttk.Button(
            btn_frame, text="결과 폴더 열기", command=self._open_result_folder, state="disabled"
        )
        self.open_folder_button.pack(side="left", padx=(6, 0))

        # 진행 상황 상태줄: \r로 갱신되는 세부 진행(페이지/기사 단위)을 실시간 표시
        status_row = ttk.Frame(self.root)
        status_row.pack(fill="x", padx=8)
        ttk.Label(status_row, text="진행:").pack(side="left")
        ttk.Label(status_row, textvariable=self.status_var, foreground="blue",
                  anchor="w").pack(side="left", fill="x", expand=True, padx=(4, 0))

        self.log_text = scrolledtext.ScrolledText(self.root, width=84, height=14, state="disabled")
        self.log_text.pack(fill="both", expand=True, **pad)

        self._on_mode_change()
        self._refresh_system_status()

    def _on_mode_change(self):
        task = self.task_mode.get()
        for fr in (self.format_frame, self.collect_kw_frame, self.crawl_frame,
                   self.pdf_opt_frame, self.keyword_frame):
            fr.pack_forget()

        collecting = task in ("collect", "collect_kw")
        # 작업별 프레임 배치 (시스템 등록 프레임 앞에)
        if collecting:
            self.format_frame.pack(fill="x", padx=8, pady=4, before=self.sys_frame)
        if task == "collect_kw":
            self.collect_kw_frame.pack(fill="x", padx=8, pady=4, before=self.sys_frame)
        self.crawl_frame.pack(fill="x", padx=8, pady=4, before=self.sys_frame)
        if task == "search":
            self.keyword_frame.pack(fill="x", padx=8, pady=4, before=self.sys_frame)

        # PDF 옵션은 PDF가 실제로 만들어질 때만 노출
        show_pdf = ((collecting and self.out_pdf_var.get())
                    or (task == "search" and self.keyword_pdf_var.get()))
        if show_pdf:
            self.pdf_opt_frame.pack(fill="x", padx=8, pady=4, before=self.sys_frame)

        self.run_button.configure(text="검색 시작" if task == "search" else "수집 시작")

    def _set_all_oids(self, value: bool):
        for var in self.oid_vars.values():
            var.set(value)

    def _pick_out_dir(self):
        path = filedialog.askdirectory(title="저장 폴더 선택")
        if path:
            self.out_dir_var.set(os.path.normpath(path))

    def _pick_font_file(self):
        # 이전에 고른 폰트가 있으면 그 폴더, 없으면 시스템 폰트 폴더에서 시작
        if self.pdf_font_custom and os.path.exists(self.pdf_font_custom):
            init_dir = os.path.dirname(self.pdf_font_custom)
        else:
            init_dir = system_fonts_dir()
        path = filedialog.askopenfilename(
            title="PDF 글꼴 파일 선택 (ttf / ttc / otf)",
            initialdir=init_dir,
            filetypes=[("글꼴 파일", "*.ttf *.ttc *.otf"), ("TrueType", "*.ttf"),
                       ("모든 파일", "*.*")],
        )
        if path:
            self.pdf_font_custom = path
            self._update_font_custom_label()

    def _clear_custom_font(self):
        self.pdf_font_custom = ""
        self._update_font_custom_label()

    def _update_font_custom_label(self):
        if self.pdf_font_custom:
            self.font_custom_label.config(text=f"직접 선택: {os.path.basename(self.pdf_font_custom)}")
        else:
            self.font_custom_label.config(text="")

    # ---------- 시스템 등록(Windows) ----------
    def _refresh_system_status(self):
        if sys.platform != "win32":
            for w in (self.startup_reg_btn, self.startup_unreg_btn,
                      self.sched_reg_btn, self.sched_unreg_btn):
                w.configure(state="disabled")
            self.startup_status.config(text="Windows 전용")
            self.sched_status.config(text="Windows 전용")
            return
        try:
            self.startup_status.config(text="등록됨" if startup_is_registered() else "안 됨")
        except Exception:
            self.startup_status.config(text="확인 실패")
        try:
            self.sched_status.config(text="등록됨" if scheduler_is_registered() else "안 됨")
        except Exception:
            self.sched_status.config(text="확인 실패")

    def _startup_register(self):
        try:
            startup_register()
            self._log("[시스템] 시작프로그램 등록 완료 — 로그인하면 GUI가 자동 실행됩니다.")
        except Exception as e:
            messagebox.showerror("오류", f"시작프로그램 등록 실패: {e}")
        self._refresh_system_status()

    def _startup_unregister(self):
        try:
            startup_unregister()
            self._log("[시스템] 시작프로그램 등록을 해제했습니다.")
        except Exception as e:
            messagebox.showerror("오류", f"시작프로그램 해제 실패: {e}")
        self._refresh_system_status()

    def _build_schedule_args(self) -> str:
        # 현재 화면 설정을 스케줄 실행 인자로 변환(날짜는 실행 시점의 '오늘', 수집 작업 전용)
        oids = [oid for oid, var in self.oid_vars.items() if var.get()]
        args = ["--today", "--oids", *oids]
        out_dir = self.out_dir_var.get().strip()
        if out_dir:
            args += ["--out-dir", f'"{out_dir}"']
        if self.name_today_var.get():
            args.append("--name-today")
        if self.out_pdf_var.get():
            args += ["--pdf", "--pdf-top", str(self.pdf_top_var.get()),
                     "--pdf-font-size", str(self.pdf_font_size_var.get()),
                     "--pdf-ratio", self.pdf_ratio_var.get()]
            if self.pdf_split_var.get():
                args.append("--pdf-split")
            if not self.pdf_ranking_var.get():
                args.append("--pdf-no-ranking")
            if self.pdf_paper_var.get() > 0:
                args += ["--pdf-paper", str(self.pdf_paper_var.get())]
            if self.pdf_split_press_var.get():
                args.append("--pdf-split-press")
            if self.pdf_merge_range_var.get():
                args.append("--pdf-merge-range")
            if self.pdf_2col_var.get():
                args.append("--pdf-2col")
            if self.pdf_font_custom:
                args += ["--pdf-font", f'"{self.pdf_font_custom}"']
        return " ".join(args)

    def _scheduler_register(self):
        t = self.sched_time_var.get().strip()
        if not re.fullmatch(r"\d{2}:\d{2}", t):
            messagebox.showerror("오류", "시간 형식은 HH:MM 입니다. 예) 07:00")
            return
        try:
            extra = self._build_schedule_args()
            scheduler_register(t, extra)
            self._save_settings()
            self._log(f"[시스템] 스케줄러 등록 완료 — 매일 {t}에 자동 수집 (인자: {extra})")
        except Exception as e:
            messagebox.showerror("오류", f"스케줄러 등록 실패: {e}")
        self._refresh_system_status()

    def _scheduler_unregister(self):
        try:
            scheduler_unregister()
            self._log("[시스템] 스케줄러 등록을 해제했습니다.")
        except Exception as e:
            messagebox.showerror("오류", f"스케줄러 해제 실패: {e}")
        self._refresh_system_status()

    def _open_result_folder(self):
        if self.last_out_dir and os.path.isdir(self.last_out_dir):
            open_folder(os.path.abspath(self.last_out_dir))

    # ---------- 로그 ----------
    def _log(self, msg: str):
        self.log_queue.put(("line", msg))

    def _set_status(self, msg: str):
        self.log_queue.put(("status", msg))

    def _poll_log_queue(self):
        lines: list = []
        last_status = None
        while True:
            try:
                kind, msg = self.log_queue.get_nowait()
            except queue.Empty:
                break
            if kind == "status":
                last_status = msg  # 같은 폴링 주기에 여러 개 오면 마지막 것만 표시
            else:
                lines.append(msg)
        if lines:
            self.log_text.configure(state="normal")
            self.log_text.insert("end", "\n".join(lines) + "\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        if last_status is not None:
            self.status_var.set(last_status)
        self.root.after(150, self._poll_log_queue)

    # ---------- 실행 ----------
    def _start(self):
        if self.worker and self.worker.is_alive():
            return
        if not any(v.get() for v in self.oid_vars.values()):
            messagebox.showerror("오류", "신문사를 하나 이상 선택하세요.")
            return
        task = self.task_mode.get()
        if task == "search":
            if not self.keyword_var.get().strip():
                messagebox.showerror("오류", "키워드를 입력하세요.")
                return
            date_text = self.date_var.get().strip()
            try:
                # 검색: 날짜를 비우면 저장된 전체 파일 검색
                dates = parse_date_or_range_line(date_text) if date_text else None
            except ValueError as e:
                messagebox.showerror("오류", f"날짜 형식 오류: {e}")
                return
        else:  # collect / collect_kw
            if not (self.out_excel_var.get() or self.out_pdf_var.get()):
                messagebox.showerror("오류", "출력 형식(Excel/PDF)을 하나 이상 선택하세요.")
                return
            if task == "collect_kw" and not self.keyword_var.get().strip():
                messagebox.showerror("오류", "분류 키워드를 입력하세요.")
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

    def _run_job(self, dates):
        task = self.task_mode.get()
        try:
            # 크롤링 함수들의 print/진행률 출력도 GUI 로그에 표시
            with contextlib.redirect_stdout(_QueueWriter(self.log_queue)):
                if task == "search":
                    self._job_search(dates)
                else:
                    self._job_crawl(dates)
        except Exception as e:
            self._log(f"[오류] {e}")
        finally:
            self.root.after(0, lambda: self.run_button.configure(state="normal"))

    def _job_search(self, dates):
        """키워드 추출: 저장된 수집 엑셀에서 제목 검색 (dates=None이면 전체 파일)"""
        t0 = time.time()
        run_stamp = datetime.now().strftime("%H%M")
        set_output_base(self.out_dir_var.get())
        keyword = self.keyword_var.get().strip()
        presses = {OID_TO_NAME[o] for o, v in self.oid_vars.items() if v.get()}

        self._log(f"[검색] 키워드 '{keyword}' — 저장된 수집 엑셀에서 추출 "
                  f"(파일 날짜: {'전체' if not dates else f'{dates[0]}~{dates[-1]}'}, "
                  f"언론사 {len(presses)}곳)")
        matches, n_files = search_saved_articles(keyword, dates, presses)
        self._log(f"[검색] 파일 {n_files}개 검색 → {len(matches)}건 일치")

        if not matches:
            self._set_status("완료 (일치 없음)")
            self.root.after(0, lambda: messagebox.showinfo("완료", "일치하는 기사가 없습니다."))
            return

        path = save_search_excel(keyword, matches, run_stamp=run_stamp)
        self._log(f"[저장] 검색 결과 엑셀: {path} ({len(matches)}건)")
        self.last_out_dir = os.path.dirname(path)

        if self.keyword_pdf_var.get():
            session = build_session(retries=DEFAULT_RETRIES, backoff=DEFAULT_BACKOFF)
            pdf_font_files = resolve_pdf_font(self.pdf_font_var.get(), self.pdf_font_custom)
            out = make_search_pdf(session, keyword, matches, DEFAULT_TIMEOUT,
                                  run_stamp=run_stamp, split=self.pdf_split_var.get(),
                                  pdf_font_size=self.pdf_font_size_var.get(),
                                  pdf_font_files=pdf_font_files,
                                  pdf_ratio=self.pdf_ratio_var.get(),
                                  pdf_two_col=self.pdf_2col_var.get())
            if out:
                self.last_out_dir = out if os.path.isdir(out) else os.path.dirname(out)

        elapsed = time.time() - t0
        self._log(f"[완료] 키워드 추출 완료 (총 {elapsed:.0f}초)")
        self._set_status(f"완료 (총 {elapsed:.0f}초)")
        if self.last_out_dir:
            self.root.after(0, lambda: self.open_folder_button.configure(state="normal"))
        self.root.after(0, lambda: messagebox.showinfo("완료", "작업이 완료되었습니다."))

    def _job_crawl(self, dates: list):
        make_excel = self.out_excel_var.get()
        make_pdf = self.out_pdf_var.get()
        merge_range = self.pdf_merge_range_var.get()
        do_kw = self.task_mode.get() == "collect_kw"  # 수집+키워드 분류 모드
        keyword = self.keyword_var.get().strip()
        # 키워드 분류는 지면기사 제목을 대상으로 하므로 그때도 목록 수집이 필요
        need_paper = make_excel or do_kw

        oids = [oid for oid, var in self.oid_vars.items() if var.get()]
        session = build_session(retries=DEFAULT_RETRIES, backoff=DEFAULT_BACKOFF)
        today = get_today_str()
        t0 = time.time()
        # 출력 파일명에 붙는 실행 시각(HHMM) — 수집 시작 버튼을 누를 때마다 새 파일 생성
        run_stamp = datetime.now().strftime("%H%M")

        set_output_base(self.out_dir_var.get())
        file_label = today if self.name_today_var.get() else ""
        if file_label and len(dates) > 1:
            self._log("[정보] 오늘 날짜 파일명 옵션: 기간 수집 시 엑셀은 한 파일로 병합되고, "
                      "묶음 PDF는 첫 날짜만 생성됩니다.")
        pdf_font_files = None
        if make_pdf:
            pdf_font_files = resolve_pdf_font(self.pdf_font_var.get(), self.pdf_font_custom)

        outputs = []
        if make_excel:
            outputs.append("Excel")
        if make_pdf:
            src = []
            if self.pdf_ranking_var.get():
                src.append(f"랭킹{self.pdf_top_var.get()}")
            if self.pdf_paper_var.get() > 0:
                src.append(f"지면{self.pdf_paper_var.get()}")
            outputs.append("PDF " + "+".join(src or ["대상없음"]) + " "
                           + ("기사별" if self.pdf_split_var.get() else "묶음")
                           + ("/신문사별" if self.pdf_split_press_var.get() else "")
                           + ("/기간통합" if merge_range else "")
                           + f"/{self.pdf_ratio_var.get()}"
                           + f"/{self.pdf_font_size_var.get()}pt"
                           + ("/2단" if self.pdf_2col_var.get() else ""))
        if do_kw:
            outputs.append(f"키워드추림('{keyword}')")
        self._log(f"[정보] 수집 시작: 날짜 {len(dates)}개 / 신문사 {len(oids)}곳 "
                  f"→ {', '.join(outputs)}")

        kw_all = []  # 키워드 추림 대상(여러 날짜 누적)
        merged_articles: List[Dict] = []   # 기간 통합 PDF용 누적 버퍼
        merged_failures: List[Dict] = []
        for d_idx, date in enumerate(dates, 1):
            self._log(f"===== [{d_idx}/{len(dates)}] {date} =====")

            articles = []
            if need_paper:
                self._set_status(f"[{d_idx}/{len(dates)}] {date} | 지면기사 목록 수집 시작...")
                articles, per_press = collect_paper_articles(
                    session, date, oids, DEFAULT_MAX_PAGE, DEFAULT_TIMEOUT, DEFAULT_DELAY,
                    d_idx=d_idx, d_total=len(dates),
                )
                self._log(f"[목록] 지면기사 {len(articles)}건 수집:")
                for press, cnt in per_press.items():
                    self._log(f"  - {press}: {cnt}개")

            self._log("[정보] 랭킹(많이 본 뉴스) 수집 중...")
            rankings = collect_rankings(
                session, date, oids, DEFAULT_TIMEOUT, DEFAULT_DELAY,
                d_idx=d_idx, d_total=len(dates),
            )
            self._log(f"[랭킹] {len(rankings)}건 수집 완료")

            if make_excel:
                office_top = None
                if date == today:
                    self._set_status(f"[{d_idx}/{len(dates)}] {date} | 언론사별 많이 본 뉴스 수집 중...")
                    office_top = crawl_office_top_articles(session, DEFAULT_TIMEOUT) or None
                self._set_status(f"[{d_idx}/{len(dates)}] {date} | 엑셀 저장 중...")
                result = save_articles_to_excel(
                    articles, date_str=date, link_on_title=False,
                    rankings=rankings, office_top=office_top,
                    run_stamp=run_stamp, file_label=file_label,
                )
                if result:
                    filename, total = result
                    self._log(f"[저장] 엑셀 저장 완료: {filename} (기사 {total}개)")
                    self.last_out_dir = os.path.dirname(filename)
                else:
                    self._log("[경고] 저장할 기사가 없습니다. (엑셀 생성 안 함)")

            if do_kw:  # 이번 수집분에서 키워드 매칭 기사 누적
                kw = keyword.lower()
                for art in articles:
                    if kw in art["title"].lower():
                        kw_all.append({"date": date, **art})

            if make_pdf:
                if merge_range and len(dates) > 1:
                    # 기간 통합: 날짜마다 본문만 모아두고 마지막에 한 번에 만든다
                    items = pick_pdf_items(rankings, articles, self.pdf_top_var.get(),
                                           self.pdf_paper_var.get(),
                                           use_ranking=self.pdf_ranking_var.get(),
                                           use_paper=self.pdf_paper_var.get() > 0)
                    arts, fails = fetch_pdf_bodies(session, items, date, DEFAULT_TIMEOUT)
                    merged_articles.extend(arts)
                    merged_failures.extend(fails)
                else:
                    out_path = make_top_pdf(
                        session, date, rankings, self.pdf_top_var.get(), DEFAULT_TIMEOUT,
                        run_stamp=run_stamp, split=self.pdf_split_var.get(),
                        label=file_label, pdf_font_size=self.pdf_font_size_var.get(),
                        pdf_font_files=pdf_font_files,
                        pdf_ratio=self.pdf_ratio_var.get(),
                        pdf_two_col=self.pdf_2col_var.get(),
                        papers=articles, paper_top=self.pdf_paper_var.get(),
                        use_ranking=self.pdf_ranking_var.get(),
                        split_press=self.pdf_split_press_var.get(),
                    )
                    if out_path:
                        # 기사별 모드는 폴더, 묶음 모드는 파일 경로를 돌려줌
                        self.last_out_dir = out_path if os.path.isdir(out_path) else os.path.dirname(out_path)

        if merged_articles:
            span = f"{dates[0]}-{dates[-1]}"
            out_path = write_top_pdfs(
                merged_articles, merged_failures, file_label or span, run_stamp,
                split=self.pdf_split_var.get(), split_press=self.pdf_split_press_var.get(),
                date=span, pdf_font_size=self.pdf_font_size_var.get(),
                pdf_font_files=pdf_font_files, pdf_ratio=self.pdf_ratio_var.get(),
                pdf_two_col=self.pdf_2col_var.get())
            if out_path:
                self.last_out_dir = out_path if os.path.isdir(out_path) else os.path.dirname(out_path)

        if do_kw:
            if kw_all:
                path = save_search_excel(keyword, kw_all, run_stamp=run_stamp)
                self._log(f"[저장] 키워드 '{keyword}' 추림 결과: {path} ({len(kw_all)}건)")
                self.last_out_dir = os.path.dirname(path)
            else:
                self._log(f"[정보] 키워드 '{keyword}'와 일치하는 기사가 이번 수집분에 없습니다.")

        elapsed = time.time() - t0
        self._log(f"[완료] 전체 완료: 날짜 {len(dates)}개 처리 (총 {elapsed:.0f}초)")
        self._set_status(f"완료 (총 {elapsed:.0f}초)")
        if self.last_out_dir:
            self.root.after(0, lambda: self.open_folder_button.configure(state="normal"))
        self.root.after(0, lambda: messagebox.showinfo("완료", "작업이 완료되었습니다."))


def _monitor_workarea_at(x: int, y: int):
    """(x,y) 지점이 속한 모니터의 작업 영역(작업표시줄 제외) 사각형을 반환.
    다중 모니터에서 커서가 있는 화면을 알아내는 용도. 반환: (left, top, right, bottom) 또는 None"""
    if sys.platform != "win32":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        class MONITORINFO(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD),
                        ("rcMonitor", wintypes.RECT),
                        ("rcWork", wintypes.RECT),
                        ("dwFlags", wintypes.DWORD)]

        MONITOR_DEFAULTTONEAREST = 2
        pt = wintypes.POINT(x, y)
        hmon = ctypes.windll.user32.MonitorFromPoint(pt, MONITOR_DEFAULTTONEAREST)
        mi = MONITORINFO()
        mi.cbSize = ctypes.sizeof(MONITORINFO)
        if ctypes.windll.user32.GetMonitorInfoW(hmon, ctypes.byref(mi)):
            r = mi.rcWork
            return r.left, r.top, r.right, r.bottom
    except Exception:
        pass
    return None


def position_window_at_cursor(root):
    """창을 현재 커서 위치를 중심으로 배치(다중 모니터: 커서가 있는 화면 안에 들어오도록 보정)."""
    try:
        root.update_idletasks()
        w = root.winfo_reqwidth() or root.winfo_width()
        h = root.winfo_reqheight() or root.winfo_height()
        cx, cy = root.winfo_pointerx(), root.winfo_pointery()
        area = _monitor_workarea_at(cx, cy)
        if area:
            left, top, right, bottom = area
        else:  # 폴백: 기본(주) 화면 전체
            left, top = 0, 0
            right, bottom = root.winfo_screenwidth(), root.winfo_screenheight()
        # 커서 중심 배치 후 해당 모니터 경계 안으로 클램프
        x = min(max(cx - w // 2, left), max(left, right - w))
        y = min(max(cy - h // 2, top), max(top, bottom - h))
        root.geometry(f"+{int(x)}+{int(y)}")
    except Exception:
        pass  # 위치 지정 실패해도 창은 정상적으로 뜬다


def run_gui():
    if tk is None:
        print("[오류] tkinter를 사용할 수 없어 GUI를 열 수 없습니다.")
        print("       (Linux: sudo apt install python3-tk 설치 후 재시도)")
        print("       콘솔 모드는 인자와 함께 실행하세요. 예) python main.py --cli")
        sys.exit(1)
    root = tk.Tk()
    root.withdraw()  # 위치 잡기 전 깜빡임 방지
    PdfGuiApp(root)
    position_window_at_cursor(root)
    root.deiconify()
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
