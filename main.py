import requests
from bs4 import BeautifulSoup
from datetime import datetime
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

# ----------------------------------------
# 2) 오늘 날짜 YYYYMMDD 문자열 반환
# ----------------------------------------
def get_today_str():
    return datetime.today().strftime("%Y%m%d")

# ----------------------------------------
# 3) 엑셀 시트 열 너비 자동 조절
# ----------------------------------------
def autofit_worksheet_columns(ws, min_width=8, max_width=80, padding=2):
    """
    시트의 모든 열에 대해
    - 셀 내용 길이를 기준으로 너비 자동 조절
    - 너무 긴 값은 max_width까지만 확장
    """
    for col_idx, col in enumerate(ws.columns, 1):
        max_len = 0

        for cell in col:
            value = cell.value
            if value is None:
                continue

            text = str(value)
            # 한글/영문 섞임 감안해서 약간 보정
            length = len(text) * 1.1

            if length > max_len:
                max_len = length

        adjusted = max(min_width, min(max_len + padding, max_width))
        ws.column_dimensions[get_column_letter(col_idx)].width = adjusted

# ----------------------------------------
# 4) URL을 하이퍼링크로 변환
# ----------------------------------------
def apply_hyperlinks(ws, link_on_title=False):
    """
    url 열을 클릭 가능한 링크로 변환
    (옵션) title 열에도 링크를 같이 걸 수 있음
    """
    # 헤더 행에서 열 위치 찾기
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

        # URL 셀을 하이퍼링크로 전환
        cell_url.hyperlink = url_value
        cell_url.style = "Hyperlink"

        # (옵션) 제목에도 링크 적용
        if link_on_title and col_title:
            cell_title = ws.cell(row=row, column=col_title)
            if cell_title.value:
                cell_title.hyperlink = url_value
                cell_title.style = "Hyperlink"

# ----------------------------------------
# 5) 한 신문사(oid)에 대해 기사 링크 크롤링
# ----------------------------------------
def crawl_naver_paper_one_press(oid, date=None, max_page=5):
    """
    한 신문사(oid)에 대해 지면기사 리스트 페이지를 1~max_page까지 돌면서
    https://n.news.naver.com/mnews/article/{oid} 로 시작하는 기사 링크만 수집
    """
    if date is None:
        date = get_today_str()

    base_url = "https://news.naver.com/main/list.naver"
    target_prefix = f"https://n.news.naver.com/mnews/article/{oid}"

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/120.0.0.0 Safari/537.36"
        )
    }

    press_name = OID_TO_NAME.get(oid, oid)  # 매핑에 없으면 oid 그대로
    articles = []
    seen_urls = set()

    for page in range(1, max_page + 1):
        params = {
            "mode": "LPOD",
            "mid": "sec",
            "oid": oid,
            "listType": "paper",
            "date": date,
            "page": page,
        }

        print(f"▶ [{press_name}] 페이지 {page} 요청 중...")

        resp = requests.get(base_url, params=params, headers=headers, timeout=10)

        if resp.status_code != 200:
            print(f"  ⚠ 상태 코드 {resp.status_code} - 여기서 중단")
            break

        soup = BeautifulSoup(resp.text, "html.parser")

        before_count = len(seen_urls)

        # 페이지 내 모든 a 태그에서 원하는 prefix만 필터링
        for a in soup.find_all("a", href=True):
            href = a["href"]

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
                    "summary": "",  # 나중에 본문 요약 넣고 싶으면 여기서 채우기
                }
            )

        added = len(seen_urls) - before_count
        print(f"  → 이 페이지에서 새로 찾은 기사: {added}개")

        if added == 0:
            print("  새 기사 링크가 없으므로 이 신문사 크롤링 종료")
            break

    print(f"✅ [{press_name}] 전체 수집 기사 수: {len(articles)}개\n")
    return articles

# ----------------------------------------
# 6) 기사들을 엑셀 파일로 저장 (시트 분리 + 열 자동조절 + 링크 활성화)
# ----------------------------------------
def save_articles_to_excel(articles, date_str, link_on_title=False):
    """
    - ALL 시트: 모든 기사
    - 신문사별 시트: press(신문사 이름) 기준으로 나눈 시트
    - 열 너비 자동 맞춤
    - URL 하이퍼링크 활성화
    - (옵션) 제목도 하이퍼링크 처리 가능
    """
    if not articles:
        print("저장할 기사가 없습니다.")
        return

    df = pd.DataFrame(articles)

    # no 컬럼 추가
    df.insert(0, "no", range(1, len(df) + 1))

    # 컬럼 순서 정리
    df = df[["no", "date", "oid", "press", "page", "title", "url", "summary"]]

    filename = f"naver_news_all_{date_str}.xlsx"

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        # 1) ALL 시트
        df.to_excel(writer, sheet_name="ALL", index=False)
        ws_all = writer.book["ALL"]
        apply_hyperlinks(ws_all, link_on_title=link_on_title)
        autofit_worksheet_columns(ws_all)

        # 2) 신문사별 시트
        for press_name, group in df.groupby("press"):
            safe_sheet_name = press_name[:31]  # 엑셀 시트 이름 31자 제한
            group.to_excel(writer, sheet_name=safe_sheet_name, index=False)
            ws_press = writer.book[safe_sheet_name]
            apply_hyperlinks(ws_press, link_on_title=link_on_title)
            autofit_worksheet_columns(ws_press)

    print(f"💾 엑셀 저장 완료(링크 활성화 + 열 너비 자동조절): {filename}")

# ----------------------------------------
# 7) 메인 실행부
# ----------------------------------------
if __name__ == "__main__":
    # 오늘 날짜 기준 (원하면 다른 날짜로 직접 지정 가능)
    date = get_today_str()

    # 크롤링할 신문사 oid 목록
    oid_list = ["032", "015", "023", "009", "008", "011", "029", "030"]

    all_articles = []

    for oid in oid_list:
        arts = crawl_naver_paper_one_press(oid, date=date, max_page=5)
        all_articles.extend(arts)

    print("=== 일부 미리보기 ===")
    for i, a in enumerate(all_articles[:5], 1):
        print(f"[{i}] ({a['press']} p{a['page']}) {a['title']} -> {a['url']}")

    # 제목도 클릭 가능하게 하고 싶으면 link_on_title=True
    save_articles_to_excel(all_articles, date_str=date, link_on_title=True)
