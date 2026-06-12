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
    (ws["PRODUCT_KEY"] != "") &
    (ws["상품주문번호"] != "")
    ]

# =========================
# GROUP_ID + PRODUCT_KEY 기준
# INNER_QTY 합계
# =========================
qty_group_sum = valid_ws.groupby(
    ["GROUP_ID", "PRODUCT_KEY", "상품주문번호"]
)["INNER_QTY_NUM"].sum().to_dict()

# =========================
# GROUP VALIDATION ENGINE
# =========================

import math

def validate_group(group_df):

    errors = []
    statuses = []

    # =========================
    # GROUP 정보
    # =========================

    first_row = group_df.iloc[0]

    group_id = normalize_key(
        first_row["GROUP_ID"]
    )

    # =========================
    # 배송비합계 계산
    # 배송비묶음번호(AH) 기준 1회만 합산
    # =========================

    shipping_group_map = {}

    for idx, row in group_df.iterrows():

        shipping_group_no = normalize_key(
            row["배송비묶음번호"]
        )

        shipping_amount = safe_float(
            row["배송비합계"]
        )

        # 배송비묶음번호 없는 경우 제외
        if shipping_group_no == "":
            continue

        # 이미 계산된 묶음 제외
        if shipping_group_no in shipping_group_map:
            continue

        shipping_group_map[
            shipping_group_no
        ] = shipping_amount

    shipping_paid = sum(
        shipping_group_map.values()
    )

    # =========================
    # 배송비 계산
    # =========================

    calc_shipping = 0

    counted_boxes = set()

    print()
    print("#################################")
    print("GROUP START")
    print("#################################")

    print(
        group_df[
            [
                "GROUP_ID",
                "PRODUCT_KEY",
                "TOTAL_QTY",
                "BOX_SEQ",
                "INNER_QTY",
                "BM"
            ]
        ]
    )

    print("#################################")
    print()

    for idx, row in group_df.iterrows():

        bm = safe_float(
            row["BM"]
        )

        # -------------------
        # 배송비 조회
        # -------------------

        unit_shipping = safe_float(
            shipping_map.get(product_key, 0)
        )

        # =========================
        # 배송비묶음번호 + BOX_SEQ
        # 기준 배송비 계산
        # =========================

        shipping_group_no = normalize_key(
            row["배송비묶음번호"]
        )

        box_seq = normalize_key(
            row["BOX_SEQ"]
        )

        shipping_key = (
            shipping_group_no,
            box_seq
        )

        shipping_cost = 0

        if shipping_key not in counted_boxes:
            shipping_cost = unit_shipping

            calc_shipping += shipping_cost

            counted_boxes.add(
                shipping_key
            )

        # =========================
        # 디버깅
        # =========================

        print()
        print("=== SHIPPING DEBUG ===")

        print("PRODUCT_KEY:", product_key)

        print(
            "배송비묶음번호:",
            shipping_group_no
        )

        print("TOTAL_QTY:", total_qty)

        print("BM:", bm)

        print(
            "BOX_SEQ:",
            box_seq
        )

        print(
            "SHIPPING_KEY:",
            shipping_key
        )

        print(
            "UNIT_SHIPPING:",
            unit_shipping
        )

        print(
            "SHIPPING_COST:",
            shipping_cost
        )

    print()
    print("========== 배송비 검사 ==========")

    print("GROUP_ID:", repr(group_id))
    print("SHIPPING_PAID:", repr(shipping_paid))
    print("CALC_SHIPPING:", repr(calc_shipping))

    print("=================================")
    print()

    # =========================
    # 배송비 부족
    # =========================

    if calc_shipping > shipping_paid:

        errors.append("배송비 부족")

        statuses.append("BLOCK")

    # =========================
    # DUPLICATE ORDER CHECK
    # (ORIGIN만 사용)
    # =========================

    print()
    print("========== DUPLICATE ORDER CHECK (ORIGIN ONLY) ==========")

    dup_check = group_df.groupby(
        ["PRODUCT_KEY", "TOTAL_QTY"]
    ).agg({
        "상품주문번호": "nunique"
    })

    print(dup_check)
    print("========================================================")

    # "완전히 같은 주문이 여러 번 존재" = 상품주문번호도 중복이어야 함
    duplicate_flag = (dup_check["상품주문번호"] > 1).any()

    if duplicate_flag:
        errors.append("DUPLICATE ORDER")
        statuses.append("CHECK")

    print()
    print("========== DUPLICATE ORDER CHECK ==========")
    print(dup_check)
    print("==========================================")

    if (dup_check > 1).any():
        errors.append("DUPLICATE ORDER")
        statuses.append("CHECK")

    # =========================
    # Empty BOX
    # =========================

    empty_check = group_df.groupby(
        "BOX_SEQ"
    )["INNER_QTY_NUM"].sum()

    print()
    print("========== EMPTY BOX ==========")
    print(empty_check)
    print("================================")
    print()

    if (empty_check <= 0).any():

        errors.append("Empty BOX")

        statuses.append("BLOCK")

    # =========================
    # Mixed BOX
    # =========================

    for box_seq, box_df in group_df.groupby("BOX_SEQ"):

        unique_bm = box_df["BM"].nunique()

        if unique_bm > 1:

            print()
            print("========== MIXED BOX ==========")

            print("BOX_SEQ:", box_seq)

            print(
                box_df[
                    [
                        "PRODUCT_KEY",
                        "BM",
                        "INNER_QTY"
                    ]
                ]
            )

            print("===============================")
            print()

            errors.append("Mixed BOX")

            statuses.append("CHECK")

    # =========================
    # 총 수량 검사
    # =========================

    qty_sum_map = group_df.groupby(
        ["상품주문번호", "PRODUCT_KEY"]
    )["INNER_QTY_NUM"].sum().to_dict()

    checked_orders = set()

    for idx, row in group_df.iterrows():

        order_no = normalize_key(row["상품주문번호"])
        product_key = normalize_key(row["PRODUCT_KEY"])

        key = (order_no, product_key)

        if key in checked_orders:
            continue

        checked_orders.add(key)

        total_qty = safe_float(row["TOTAL_QTY"])
        qty_sum = safe_float(qty_sum_map.get(key, 0))

        print()
        print("========== 총 수량 검사 ==========")
        print("GROUP_ID:", group_id)
        print("ORDER_NO:", order_no)
        print("PRODUCT_KEY:", product_key)
        print("QTY_SUM:", qty_sum)
        print("TOTAL_QTY:", total_qty)
        print("=================================")

        if int(round(qty_sum)) != int(round(total_qty)):
            errors.append("총 수량 불일치")
            statuses.append("BLOCK")

    # =========================
    # 최종 STATUS
    # =========================

    if "BLOCK" in statuses:

        final_status = "BLOCK"

    elif "CHECK" in statuses:

        final_status = "CHECK"

    else:

        final_status = "NORMAL"

    # =========================
    # GROUP 전체 반영
    # =========================

    group_df["VALIDATION"] = ", ".join(
        list(set(errors))
    )

    group_df["STATUS"] = final_status

    return group_df

# =========================
# GROUP LOOP
# =========================

result_groups = []

for group_id, group_df in ws.groupby("GROUP_ID"):

    # =========================
    # SOURCE_TYPE 방어 처리
    # (컬럼 없으면 전체 ORIGIN 처리)
    # =========================
    if "SOURCE_TYPE" in group_df.columns:
        group_df = group_df[group_df["SOURCE_TYPE"] == "ORIGIN"]
    else:
        group_df = group_df.copy()

    # 비어있으면 스킵
    if len(group_df) == 0:
        continue

    validated_group = validate_group(group_df.copy())

    # =========================
    # ★ 반드시 필요 (누락되어 있었음)
    # =========================
    result_groups.append(validated_group)

# =========================
# 최종 병합
# =========================

if len(result_groups) > 0:
    ws = pd.concat(result_groups, ignore_index=True)
else:
    ws = ws.copy()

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
