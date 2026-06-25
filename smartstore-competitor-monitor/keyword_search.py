"""
네이버 쇼핑 키워드 검색 → 상위 N개 결과 추출 → Excel 저장

사용법:
  python keyword_search.py

설정: 이 파일 맨 아래 KEYWORDS 리스트에 키워드 추가
"""
import re
import json
import time
import os
import requests
from bs4 import BeautifulSoup
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# =============================================================================
# 여기만 수정하면 됩니다
# =============================================================================
KEYWORDS = [
    {"keyword": "주스메이커", "top_n": 20},
    # {"keyword": "믹서기", "top_n": 30},
    # {"keyword": "에어프라이어", "top_n": 20},
]

OUTPUT_DIR = r"C:\Users\Administrator\Desktop"   # 보고서 저장 경로
DELAY = 1.5                                       # 요청 간 딜레이 (초)
# =============================================================================


_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "same-origin",
    "Sec-Fetch-User": "?1",
}

_session = None


def _get_session():
    """세션 생성 후 네이버 쇼핑 메인을 먼저 방문해 쿠키를 확보."""
    global _session
    if _session is not None:
        return _session

    _session = requests.Session()
    _session.headers.update(_HEADERS)

    # 쿠키 워밍업 — 메인 페이지 방문
    try:
        _session.get("https://shopping.naver.com/", timeout=10)
        time.sleep(1)
        _session.get("https://search.shopping.naver.com/", timeout=10)
        time.sleep(1)
    except Exception:
        pass

    return _session


# ---------------------------------------------------------------------------
# 검색 수집
# ---------------------------------------------------------------------------

def search_naver_shopping(keyword, top_n=20):
    """
    네이버 쇼핑에서 키워드 검색 후 상위 top_n개 결과 반환.

    Returns:
        list of dict: [
            {rank, name, store, price, review_count, rating, category, link}
        ]
    """
    sess = _get_session()
    results = []
    page_size = 40
    page = 1

    while len(results) < top_n:
        url = (
            "https://search.shopping.naver.com/search/all"
            f"?query={requests.utils.quote(keyword)}"
            f"&pagingIndex={page}&pagingSize={page_size}&sort=rel"
        )
        print(f"  페이지 {page} 요청 중...")
        time.sleep(DELAY)

        try:
            sess.headers["Referer"] = (
                "https://search.shopping.naver.com/search/all"
                f"?query={requests.utils.quote(keyword)}"
            )
            resp = sess.get(url, timeout=15)
            resp.raise_for_status()
        except Exception as e:
            print(f"  요청 실패: {e}")
            break

        soup = BeautifulSoup(resp.text, "html.parser")
        page_products = _parse_products(soup, keyword)

        if not page_products:
            print("  더 이상 결과 없음")
            break

        for p in page_products:
            if len(results) >= top_n:
                break
            p["rank"] = len(results) + 1
            results.append(p)

        page += 1

    return results


def _parse_products(soup, keyword):
    """__NEXT_DATA__ JSON에서 상품 목록 추출."""
    products = []

    tag = soup.find("script", {"id": "__NEXT_DATA__"})
    if not tag:
        return products

    try:
        data = json.loads(tag.string)
        initial = (
            data.get("props", {})
                .get("pageProps", {})
                .get("initialState", {})
        )

        # 여러 경로 시도
        items = (
            initial.get("products", {}).get("list", [])
            or initial.get("search", {}).get("products", {}).get("list", [])
            or []
        )

        for item in items:
            name = item.get("productName") or item.get("name") or ""
            store = item.get("mallName") or item.get("storeName") or ""
            price = _safe_int(item.get("price") or item.get("salePrice") or item.get("lowPrice"))
            review_count = _safe_int(item.get("reviewCount"))
            rating_raw = item.get("scoreInfo") or item.get("averageReviewScore")
            rating = _safe_float(rating_raw)
            category = item.get("category1Name") or item.get("category") or ""
            link = item.get("mallProductUrl") or item.get("link") or ""

            products.append({
                "rank": 0,
                "name": _clean_html(name),
                "store": store,
                "price": price,
                "review_count": review_count,
                "rating": rating,
                "category": category,
                "link": link,
            })

    except Exception as e:
        print(f"  파싱 오류: {e}")

    return products


# ---------------------------------------------------------------------------
# Excel 저장
# ---------------------------------------------------------------------------

def save_to_excel(all_results, output_dir):
    """
    키워드별 시트로 Excel 저장.
    all_results: {keyword: [products]}
    """
    wb = Workbook()
    first = True

    for keyword, products in all_results.items():
        if first:
            ws = wb.active
            ws.title = keyword[:30]
            first = False
        else:
            ws = wb.create_sheet(keyword[:30])

        _write_sheet(ws, keyword, products)

    os.makedirs(output_dir, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d-%H%M")
    path = os.path.join(output_dir, f"키워드분석_{ts}.xlsx")
    wb.save(path)
    return path


def _write_sheet(ws, keyword, products):
    BLUE = "2E75B6"
    WHITE = "FFFFFF"
    ALT = "EBF3FB"

    # 제목
    ws.cell(row=1, column=1, value=f"네이버 쇼핑 검색: {keyword}")
    ws.cell(row=1, column=1).font = Font(bold=True, size=13)
    ws.cell(row=2, column=1, value=f"수집시각: {datetime.now().strftime('%Y-%m-%d %H:%M')}  |  총 {len(products)}건")
    ws.cell(row=2, column=1).font = Font(italic=True, color="595959", size=9)

    # 헤더
    headers = ["순위", "상품명", "스토어", "판매가(원)", "리뷰수", "평점", "카테고리", "링크"]
    header_fill = PatternFill("solid", fgColor=BLUE)
    header_font = Font(bold=True, color=WHITE, size=10)
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=4, column=col, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[4].height = 20

    # 데이터
    for i, p in enumerate(products, 5):
        row_vals = [
            p.get("rank"),
            p.get("name", ""),
            p.get("store", ""),
            p.get("price"),
            p.get("review_count"),
            p.get("rating"),
            p.get("category", ""),
            p.get("link", ""),
        ]
        bg = ALT if i % 2 == 0 else WHITE
        fill = PatternFill("solid", fgColor=bg)
        for col, val in enumerate(row_vals, 1):
            cell = ws.cell(row=i, column=col, value=val)
            cell.fill = fill
            cell.alignment = Alignment(vertical="center")

        ws.cell(row=i, column=4).number_format = "#,##0"
        ws.cell(row=i, column=5).number_format = "#,##0"

    # 컬럼 너비
    widths = [6, 45, 20, 12, 10, 8, 15, 60]
    for col, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(col)].width = w


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _safe_int(v):
    try:
        return int(str(v).replace(",", "").strip())
    except Exception:
        return None


def _safe_float(v):
    try:
        return round(float(str(v).strip()), 1)
    except Exception:
        return None


def _clean_html(text):
    return re.sub(r"<[^>]+>", "", text).strip()


# ---------------------------------------------------------------------------
# 실행
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    if not KEYWORDS:
        print("KEYWORDS 리스트가 비어 있습니다. 이 파일 상단에 키워드를 추가하세요.")
        exit()

    all_results = {}
    for entry in KEYWORDS:
        keyword = entry["keyword"]
        top_n = entry.get("top_n", 20)
        print(f"\n[키워드] '{keyword}' 상위 {top_n}개 수집 중...")
        products = search_naver_shopping(keyword, top_n)
        all_results[keyword] = products
        print(f"  → {len(products)}개 수집 완료")
        if len(KEYWORDS) > 1:
            time.sleep(DELAY * 2)

    path = save_to_excel(all_results, OUTPUT_DIR)
    print(f"\n저장 완료: {path}")
