import pandas as pd
import numpy as np

from openpyxl import load_workbook

# =========================
# 파일 경로
# =========================
EXCEL_PATH = r"C:\Users\Administrator\Desktop\2026년5월-쇼핑몰별 - 복사본-2.xlsm"

# =========================
# 상태 우선순위
# =========================
PRIORITY = {
    "NORMAL": 0,
    "CHECK": 1,
    "BLOCK": 2
}

# =========================
# 숫자 안전 변환
# =========================
def safe_float(v):

    try:

        if pd.isna(v):
            return 0

        s = str(v)

        if s.lower() == "nan":
            return 0

        s = s.replace(",", "")
        s = s.replace("₩", "")
        s = s.replace("원", "")

        s = s.strip()

        if s == "":
            return 0

        return float(s)

    except:

        return 0

# =========================
# KEY 정규화
# =========================
def normalize_key(v):

    # =========================
    # None / NaN 처리
    # =========================
    if pd.isna(v):
        return ""

    try:

        # 숫자 처리
        if isinstance(v, float):

            if v.is_integer():
                v = int(v)

        s = str(v)

        # nan 문자열 제거
        if s.lower() == "nan":
            return ""

        # 줄바꿈 제거
        s = s.replace("\n", "")
        s = s.replace("\r", "")

        # 공백 제거
        s = s.strip()

        # .0 제거
        if s.endswith(".0"):
            s = s[:-2]

        return s

    except:

        return ""

# =========================
# WORK_DYNAMIC 읽기
# 수식 결과값 읽기
# =========================
wb_ws = load_workbook(
    EXCEL_PATH,
    data_only=True,
    keep_vba=True
)

ws_work = wb_ws["WORK_DYNAMIC"]

data = ws_work.values

columns = next(data)

columns = [
    str(c).strip() if c is not None else ""
    for c in columns
]

ws = pd.DataFrame(data, columns=columns)

ws = ws.fillna("")

# =========================
# 데이터 시트 읽기
# =========================
wb_data = load_workbook(
    EXCEL_PATH,
    data_only=True,
    keep_vba=True
)

ws_data = wb_data["데이터"]

product_key_set = set()

shipping_map = {}

for r in range(2, ws_data.max_row + 1):

    # =========================
    # B + C + D = 데이터 KEY
    # =========================
    b = ws_data.cell(r, 2).value   # B
    c = ws_data.cell(r, 3).value   # C
    d = ws_data.cell(r, 4).value   # D

    data_key = "".join([
        normalize_key(b),
        normalize_key(c),
        normalize_key(d)
    ])

    data_key = normalize_key(data_key)

    if data_key == "":
        continue

    product_key_set.add(data_key)

    # =========================
    # 배송비 (H열)
    # =========================
    shipping_value = safe_float(
        ws_data.cell(r, 8).value
    )

    shipping_map[data_key] = shipping_value

# =========================
# 제주도서 시트
# =========================
island_df = pd.read_excel(
    EXCEL_PATH,
    sheet_name="제주도서",
    dtype=str
)

zipcode_set = set(
    island_df.iloc[:, 0].astype(str)
)

# =========================
# VALIDATION / STATUS 초기화
# =========================
ws["VALIDATION"] = ""
ws["STATUS"] = "NORMAL"

# =========================
# INNER_QTY 숫자 변환
# =========================
ws["INNER_QTY_NUM"] = ws["INNER_QTY"].apply(safe_float)

# =========================
# 유효 KEY만 필터
# =========================
valid_ws = ws[
    (ws["GROUP_ID"] != "") &
    (ws["PRODUCT_KEY"] != "")
]
# =========================
# GROUP_ID + PRODUCT_KEY 기준
# INNER_QTY 합계
# =========================
qty_group_sum = valid_ws.groupby(
    ["GROUP_ID", "PRODUCT_KEY"]
)["INNER_QTY_NUM"].sum().to_dict()

if group_id == "" or product_key == "":

    errors.append("KEY 없음")
    statuses.append("BLOCK")

else:

    group_key = (
        group_id,
        product_key
    )

    qty_sum = qty_group_sum.get(
        group_key,
        0
    )

    if qty_sum != total_qty:

        errors.append("총 수량 불일치")
        statuses.append("BLOCK")

print("===== 수량 비교 =====")

print("GROUP_ID:", repr(group_id))
print("PRODUCT_KEY:", repr(product_key))

print("qty_sum:", repr(qty_sum), type(qty_sum))
print("total_qty:", repr(total_qty), type(total_qty))

# =========================
# RULE ENGINE
# =========================
for idx, row in ws.iterrows():

    errors = []
    statuses = []

    # =========================
    # 값 읽기
    # =========================

    product_key = normalize_key(
        row.get("PRODUCT_KEY", "")
    )

    if product_key == "":
        print("⚠️ PRODUCT_KEY EMPTY ROW:", row)

    group_id = normalize_key(
        row.get("GROUP_ID", "")
    )

    total_qty = safe_float(
        row.get("TOTAL_QTY", 0)
    )

    inner_qty = safe_float(
        row.get("INNER_QTY", 0)
    )

    bm = safe_float(
        row.get("BM", 0)
    )

    import math

    bm = safe_float(row.get("BM", 0))
    total_qty = safe_float(row.get("TOTAL_QTY", 0))

    if bm > 0:

        box_count = math.ceil(total_qty / bm)

    else:

        box_count = 1

    shipping_paid = safe_float(
        row.get("배송비\n합계", 0)
    )

    zipcode = normalize_key(
        row.get("우편번호", "")
    )

    shipping_type = normalize_key(
        row.get("배송비\n형태", "")
    )

    # =========================
    # 1. 상품 미존재
    # =========================
    if product_key not in product_key_set:

        errors.append("상품 미존재")
        statuses.append("BLOCK")

    # =========================
    # 2. 총 수량 불일치
    # =========================
    group_key = (
        group_id,
        product_key
    )

    qty_sum = qty_group_sum.get(
        group_key,
        0
    )

    if qty_sum != total_qty:

        errors.append("총 수량 불일치")
        statuses.append("BLOCK")

        print("===== 수량 비교 =====")

        print("GROUP_ID:", repr(group_id))
        print("PRODUCT_KEY:", repr(product_key))

        print("qty_sum:", repr(qty_sum), type(qty_sum))
        print("total_qty:", repr(total_qty), type(total_qty))

    # =========================
    # 3. BM 초과
    # =========================
    if bm > 0:

        if inner_qty > bm:

            errors.append("BM 초과")
            statuses.append("CHECK")

    # =========================
    # 배송비 계산
    # =========================
    unit_shipping = shipping_map.get(product_key)

    if unit_shipping is None:
        print("⚠️ UNIT_SHIPPING 없음:", product_key)
        unit_shipping = 0

    unit_shipping = safe_float(unit_shipping)

    calc_shipping = safe_float(box_count) * safe_float(unit_shipping)

    # =========================
    # 디버깅
    # =========================
    print("========== 배송비 검사 ==========")

    print("PRODUCT_KEY:", repr(product_key))
    print("BOX_COUNT:", repr(box_count))
    print("UNIT_SHIPPING:", repr(unit_shipping))
    print("CALC_SHIPPING:", repr(calc_shipping))
    print("SHIPPING_PAID:", repr(shipping_paid))

    print("=== SHIPPING DEBUG ===")
    print("PRODUCT_KEY:", product_key)
    print("TOTAL_QTY:", total_qty)
    print("BM:", bm)
    print("BOX_COUNT:", box_count)
    print("UNIT_SHIPPING:", unit_shipping)
    print("PAID:", shipping_paid)

    # =========================
    # 4. 배송비 부족
    # =========================
    if calc_shipping > shipping_paid:

        errors.append("배송비 부족")
        statuses.append("BLOCK")

    # =========================
    # 5. 배송비 초과
    # =========================
    elif calc_shipping < shipping_paid:

        errors.append("배송비 초과")
        statuses.append("CHECK")

    # =========================
    # 6. 제주 / 도서산간
    # =========================
    if zipcode in zipcode_set:

        if box_count > 1:

            errors.append("제주/도서산간")
            statuses.append("BLOCK")

    # =========================
    # 7. 착불
    # =========================
    if shipping_type != "선결제":

        if "착불" in shipping_type:

            errors.append("착불")
            statuses.append("CHECK")

    # =========================
    # 최종 상태
    # =========================
    if len(statuses) == 0:

        final_status = "NORMAL"

    else:

        final_status = max(
            statuses,
            key=lambda x: PRIORITY[x]
        )

    # =========================
    # 저장
    # =========================
    ws.at[idx, "VALIDATION"] = ", ".join(errors)

    ws.at[idx, "STATUS"] = final_status

# =========================
# openpyxl 저장
# =========================
wb = load_workbook(
    EXCEL_PATH,
    keep_vba=True
)

ws_excel = wb["WORK_DYNAMIC"]

# =========================
# 헤더 위치 찾기
# =========================
header_map = {}

for col in range(
    1,
    ws_excel.max_column + 1
):

    header_name = ws_excel.cell(
        1,
        col
    ).value

    if header_name is not None:

        header_map[
            str(header_name)
        ] = col

# =========================
# VALIDATION / STATUS 컬럼
# =========================
validation_col = header_map["VALIDATION"]

status_col = header_map["STATUS"]

# =========================
# 결과 저장
# =========================
for idx in range(len(ws)):

    excel_row = idx + 2

    ws_excel.cell(
        excel_row,
        validation_col
    ).value = ws.iloc[idx]["VALIDATION"]

    ws_excel.cell(
        excel_row,
        status_col
    ).value = ws.iloc[idx]["STATUS"]

# =========================
# 저장
# =========================
wb.save(EXCEL_PATH)

print("VALIDATION ENGINE 완료")