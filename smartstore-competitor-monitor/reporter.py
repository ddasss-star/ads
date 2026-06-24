"""
Excel 보고서 생성 (openpyxl).
파일명: 경쟁사분석_YYYYMMDD-HHMM.xlsx
시트: 가격현황 / 예상성적 / 검색순위 / 히스토리
"""
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
import config

_BLUE = "2E75B6"
_WHITE = "FFFFFF"
_ALT = "EBF3FB"
_RED = "C00000"
_GREEN = "375623"
_GRAY = "808080"
_DISCLAIMER_COLOR = "595959"


def generate_report(products, history):
    """
    Args:
        products: list of product dicts (current run)
        history: dict of product_key -> list of snapshots

    Returns:
        str: 저장된 파일 경로
    """
    wb = Workbook()

    _sheet_price(wb, products, history)
    _sheet_performance(wb, products, history)
    _sheet_rank(wb, products)
    _sheet_history(wb, history)

    if "Sheet" in wb.sheetnames:
        del wb["Sheet"]

    ts = datetime.now().strftime("%Y%m%d-%H%M")
    filename = f"경쟁사분석_{ts}.xlsx"
    os.makedirs(config.OUTPUT_DIR, exist_ok=True)
    path = os.path.join(config.OUTPUT_DIR, filename)
    wb.save(path)
    return path


# ---------------------------------------------------------------------------
# Sheet 1: 가격현황
# ---------------------------------------------------------------------------

def _sheet_price(wb, products, history):
    ws = wb.create_sheet("가격현황")
    headers = ["제품명", "스토어", "현재가(원)", "기간최저가", "기간최고가", "가격변화율", "수집시각", "상품URL"]
    _header_row(ws, 1, headers)

    for i, p in enumerate(products, 2):
        key = _product_key(p)
        snaps = history.get(key, [])
        prices = [s["price"] for s in snaps if s.get("price")]

        curr = p.get("price")
        min_p = min(prices) if prices else None
        max_p = max(prices) if prices else None

        change_pct = None
        if curr and len(snaps) >= 2:
            first_p = next((s["price"] for s in snaps if s.get("price")), None)
            if first_p and first_p > 0:
                change_pct = round((curr - first_p) / first_p * 100, 1)

        change_str = f"{change_pct:+.1f}%" if change_pct is not None else ""

        row = [
            p.get("title", ""),
            p.get("store_name", ""),
            curr,
            min_p,
            max_p,
            change_str,
            _fmt_ts(p.get("timestamp")),
            p.get("url", ""),
        ]
        _data_row(ws, i, row)

        cell = ws.cell(row=i, column=6)
        if change_pct and change_pct > 3:
            cell.font = Font(color=_RED, bold=True)
        elif change_pct and change_pct < -3:
            cell.font = Font(color=_GREEN, bold=True)

        for col in [3, 4, 5]:
            ws.cell(row=i, column=col).number_format = "#,##0"

    _auto_width(ws)


# ---------------------------------------------------------------------------
# Sheet 2: 예상성적
# ---------------------------------------------------------------------------

def _sheet_performance(wb, products, history):
    ws = wb.create_sheet("예상성적")
    headers = [
        "제품명", "스토어", "현재가(원)", "리뷰수",
        "주간리뷰증가", "평점", "예상월판매량", "예상월매출(원)",
        "판매건수텍스트", "수집시각",
    ]
    _header_row(ws, 1, headers)

    disclaimer = (
        f"※ 예상 판매량 = 리뷰 증가량 × {config.CONVERSION_FACTOR} (리뷰율 {100/config.CONVERSION_FACTOR:.0f}% 가정). "
        "포토리뷰 이벤트 운영 스토어는 과소 추정 가능. config.py의 CONVERSION_FACTOR로 조정 권장."
    )
    cell = ws.cell(row=2, column=1, value=disclaimer)
    cell.font = Font(italic=True, color=_DISCLAIMER_COLOR, size=8)
    ws.merge_cells(f"A2:{get_column_letter(len(headers))}2")
    ws.row_dimensions[2].height = 14

    for i, p in enumerate(products, 3):
        trend = p.get("trend") or {}
        row = [
            p.get("title", ""),
            p.get("store_name", ""),
            p.get("price"),
            p.get("review_count"),
            trend.get("review_growth_weekly"),
            p.get("rating"),
            p.get("estimated_monthly_sales"),
            p.get("estimated_monthly_revenue"),
            p.get("sales_text", ""),
            _fmt_ts(p.get("timestamp")),
        ]
        _data_row(ws, i, row)
        for col in [3, 7, 8]:
            ws.cell(row=i, column=col).number_format = "#,##0"

    _auto_width(ws)


# ---------------------------------------------------------------------------
# Sheet 3: 검색순위
# ---------------------------------------------------------------------------

def _sheet_rank(wb, products):
    ws = wb.create_sheet("검색순위")
    headers = ["키워드", "순위", "제품명", "스토어", "현재가(원)", "리뷰수", "전회대비", "수집시각"]
    _header_row(ws, 1, headers)

    kw_products = [p for p in products if p.get("source_type") == "keyword"]

    if not kw_products:
        cell = ws.cell(row=2, column=1,
                       value="키워드 검색 결과 없음 — config.py에서 type:keyword 경쟁사를 추가하고 API 키를 설정하세요.")
        cell.font = Font(italic=True, color=_GRAY)
        _auto_width(ws)
        return

    for i, p in enumerate(kw_products, 2):
        trend = p.get("trend") or {}
        rank_change = trend.get("rank_change")

        if rank_change is None:
            change_str = "-"
        elif rank_change > 0:
            change_str = f"▲{rank_change}"
        elif rank_change < 0:
            change_str = f"▽{abs(rank_change)}"
        else:
            change_str = "−"

        row = [
            p.get("source_keyword", ""),
            p.get("rank"),
            p.get("title", ""),
            p.get("store_name", ""),
            p.get("price"),
            p.get("review_count"),
            change_str,
            _fmt_ts(p.get("timestamp")),
        ]
        _data_row(ws, i, row)

        cell = ws.cell(row=i, column=7)
        if change_str.startswith("▲"):
            cell.font = Font(color=_GREEN, bold=True)
        elif change_str.startswith("▽"):
            cell.font = Font(color=_RED)

        ws.cell(row=i, column=5).number_format = "#,##0"

    _auto_width(ws)


# ---------------------------------------------------------------------------
# Sheet 4: 히스토리
# ---------------------------------------------------------------------------

def _sheet_history(wb, history):
    ws = wb.create_sheet("히스토리")
    headers = ["제품명", "스토어", "수집일시", "가격(원)", "리뷰수", "평점", "순위", "상품키"]
    _header_row(ws, 1, headers)

    row_num = 2
    for key, snaps in history.items():
        short_key = key[:60] if len(key) > 60 else key
        for snap in reversed(snaps[-50:]):
            row = [
                snap.get("title", ""),
                snap.get("store_name", ""),
                _fmt_ts(snap.get("timestamp")),
                snap.get("price"),
                snap.get("review_count"),
                snap.get("rating"),
                snap.get("rank"),
                short_key,
            ]
            _data_row(ws, row_num, row)
            ws.cell(row=row_num, column=4).number_format = "#,##0"
            row_num += 1

    _auto_width(ws)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _header_row(ws, row_num, headers):
    header_font = Font(bold=True, color=_WHITE, size=10)
    header_fill = PatternFill("solid", fgColor=_BLUE)
    header_align = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row_num].height = 22

    for col, text in enumerate(headers, 1):
        cell = ws.cell(row=row_num, column=col, value=text)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align


def _data_row(ws, row_num, values):
    bg = _ALT if row_num % 2 == 0 else _WHITE
    fill = PatternFill("solid", fgColor=bg)
    for col, val in enumerate(values, 1):
        cell = ws.cell(row=row_num, column=col, value=val)
        cell.fill = fill
        cell.alignment = Alignment(vertical="center")


def _auto_width(ws, min_w=10, max_w=55):
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        max_len = max(
            (len(str(cell.value)) for cell in col if cell.value is not None),
            default=0,
        )
        ws.column_dimensions[col_letter].width = max(min_w, min(max_len + 2, max_w))


def _fmt_ts(ts):
    if not ts:
        return ""
    return str(ts)[:16].replace("T", " ")


def _product_key(p):
    return p.get("url") or f"{p.get('source_keyword')}:{p.get('rank')}" or ""
