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

    if pd.isna(v):
        return ""

    try:

        if isinstance(
            v,
            (
                int,
                float,
                np.integer,
                np.floating
            )
        ):

            if float(v).is_integer():
                v = int(v)

        s = str(v)

        if s.lower() == "nan":
            return ""

        s = s.replace("\n", "")
        s = s.replace("\r", "")

        s = s.strip()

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

    str(c)
    .replace("\n", "")
    .replace("\r", "")
    .strip()

    if c is not None else ""

    for c in columns
]

ws = pd.DataFrame(data, columns=columns)

ws = ws.fillna("")

# =========================
# KEY 정규화
# =========================
key_cols = [
    "GROUP_ID",
    "PRODUCT_KEY",
    "BOX_SEQ"
]

for c in key_cols:

    if c in ws.columns:

        ws[c] = ws[c].apply(normalize_key)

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
    b = ws_data.cell(r, 2).value
    c = ws_data.cell(r, 3).value
    d = ws_data.cell(r, 4).value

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
ws["INNER_QTY_NUM"] = ws["INNER_QTY"].apply(
    safe_float
)

# =========================
# INNER_QTY 숫자 변환
# =========================
ws["상품주문번호"] = ws["상품주문번호"].apply(
    normalize_key
)

# =========================
# 유효 KEY만 필터
# =========================
valid_ws = ws[
    (ws["GROUP_ID"] != "") &
    (ws["PRODUCT_KEY"] != "")&
    (ws["상품주문번호"] != "")
]

# =========================
# GROUP_ID + PRODUCT_KEY 기준
# INNER_QTY 합계
# =========================
qty_group_sum = valid_ws.groupby(
    ["GROUP_ID", "PRODUCT_KEY","상품주문번호"]
)["INNER_QTY_NUM"].sum().to_dict()

# =========================
# RULE ENGINE
# GROUP 기준 VALIDATION
# =========================

import math

def validate_group(group_df):

    errors = []
    statuses = []

    # -------------------
    # GROUP 대표 행
    # -------------------

    first_row = group_df.iloc[0]

    group_id = normalize_key(
        first_row["GROUP_ID"]
    )

    # -------------------
    # 배송비 계산
    # GROUP 기준
    # -------------------

    shipping_paid = safe_float(
        first_row.get("배송비합계", 0)
    )

    calc_shipping = 0

    for idx, row in group_df.iterrows():

        product_key = normalize_key(
            row.get("PRODUCT_KEY", "")
        )

        bm = safe_float(
            row.get("BM", 0)
        )

        total_qty = safe_float(
            row.get("TOTAL_QTY", 0)
        )

        unit_shipping = safe_float(
            shipping_map.get(product_key, 0)
        )

        if bm > 0:

            box_count = math.ceil(
                total_qty / bm
            )

        else:

            box_count = 1

        calc_shipping += (
            box_count * unit_shipping
        )

    # -------------------
    # 배송비 부족
    # -------------------

    if calc_shipping > shipping_paid:

        errors.append("배송비 부족")

        statuses.append("BLOCK")

    # -------------------
    # 배송비 초과
    # 현재 NORMAL 처리
    # -------------------

    # 실무 정책상 무시

    # -------------------
    # Duplicate BOX
    # 같은 BOX_SEQ + PRODUCT_KEY
    # -------------------

    dup_check = group_df.groupby(
        ["BOX_SEQ", "PRODUCT_KEY"]
    ).size()

    if (dup_check > 1).any():

        errors.append("Duplicate BOX")

        statuses.append("CHECK")

    # -------------------
    # Empty BOX
    # BOX 존재
    # INNER_QTY 합계 = 0
    # -------------------

    empty_box_check = group_df.groupby(
        ["BOX_SEQ"]
    )["INNER_QTY_NUM"].sum()

    if (empty_box_check <= 0).any():

        errors.append("Empty BOX")

        statuses.append("BLOCK")

    # -------------------
    # Mixed BOX
    # BM 다른 상품 혼합
    # -------------------

    mixed_box = False

    for box_seq, box_df in group_df.groupby("BOX_SEQ"):

        bm_count = box_df["BM"].nunique()

        if bm_count > 1:

            mixed_box = True

    if mixed_box:

        errors.append("Mixed BOX")

        statuses.append("CHECK")

    # -------------------
    # PRODUCT_KEY 존재 검사
    # -------------------

    for idx, row in group_df.iterrows():

        product_key = normalize_key(
            row.get("PRODUCT_KEY", "")
        )

        if product_key not in product_key_set:

            errors.append("상품 미존재")

            statuses.append("BLOCK")

    # -------------------
    # BM 초과
    # -------------------

    for idx, row in group_df.iterrows():

        bm = safe_float(
            row.get("BM", 0)
        )

        inner_qty = safe_float(
            row.get("INNER_QTY", 0)
        )

        if bm > 0:

            if inner_qty > bm:

                errors.append("BM 초과")

                statuses.append("CHECK")

    # -------------------
    # 총 수량 검사
    # GROUP + PRODUCT 기준
    # -------------------

    qty_sum_df = group_df.groupby(
        ["PRODUCT_KEY"]
    )["INNER_QTY_NUM"].sum()

    for product_key, qty_sum in qty_sum_df.items():

        target_rows = group_df[
            group_df["PRODUCT_KEY"] == product_key
        ]

        total_qty = safe_float(
            target_rows.iloc[0]["TOTAL_QTY"]
        )

        if int(round(qty_sum)) != int(round(total_qty)):

            errors.append("총 수량 불일치")

            statuses.append("BLOCK")

    # -------------------
    # 중복 제거
    # -------------------

    errors = list(dict.fromkeys(errors))

    statuses = list(dict.fromkeys(statuses))

    # -------------------
    # 최종 STATUS
    # -------------------

    if "BLOCK" in statuses:

        final_status = "BLOCK"

    elif "CHECK" in statuses:

        final_status = "CHECK"

    else:

        final_status = "NORMAL"

    # -------------------
    # GROUP 전체 반영
    # -------------------

    group_df["VALIDATION"] = ", ".join(errors)

    group_df["STATUS"] = final_status

    return group_df

# =========================
# GROUP LOOP
# =========================

result_groups = []

for group_id, group_df in ws.groupby("GROUP_ID"):

    validated_group = validate_group(group_df)

    result_groups.append(validated_group)

# =========================
# 최종 병합
# =========================

ws = pd.concat(result_groups)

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

        header_name = (
            str(header_name)
            .replace("\n", "")
            .replace("\r", "")
            .strip()
        )

        header_map[header_name] = col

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
# SAVE AS
# =========================
from datetime import datetime

timestamp = datetime.now().strftime(
    "%Y%m%d_%H%M%S"
)

NEW_PATH = rf"C:\Users\Administrator\Desktop\VALIDATION_{timestamp}.xlsm"

wb.save(NEW_PATH)