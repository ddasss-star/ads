import pandas as pd
import numpy as np
from openpyxl import load_workbook
from datetime import datetime
import math

# =========================
# 파일 경로 및 설정
# =========================
EXCEL_PATH = r"C:\Users\Administrator\Desktop\2026년5월-쇼핑몰별 - 복사본-2.xlsm"


def safe_float(v):
    try:
        if pd.isna(v): return 0
        s = str(v).lower()
        if s == "nan": return 0
        s = s.replace(",", "").replace("₩", "").replace("원", "").strip()
        return float(s) if s != "" else 0
    except:
        return 0


def normalize_key(v):
    if pd.isna(v): return ""
    try:
        if isinstance(v, (int, float, np.integer, np.floating)):
            if float(v).is_integer(): v = int(v)
        s = str(v).lower()
        if s == "nan": return ""
        s = s.replace("\n", "").replace("\r", "").strip()
        if s.endswith(".0"): s = s[:-2]
        return s
    except:
        return ""


# =========================
# 데이터 로드
# =========================
wb_ws = load_workbook(EXCEL_PATH, data_only=True, keep_vba=True)
ws_work = wb_ws["WORK_DYNAMIC"]
data = list(ws_work.values)
columns = [str(c).replace("\n", "").replace("\r", "").strip() if c is not None else "" for c in data[0]]
ws = pd.DataFrame(data[1:], columns=columns)
ws = ws.fillna("")

# 전처리
key_cols = ["GROUP_ID", "PRODUCT_KEY", "BOX_SEQ", "상품주문번호"]
for c in key_cols:
    if c in ws.columns:
        ws[c] = ws[c].apply(normalize_key)

ws["INNER_QTY_NUM"] = ws["INNER_QTY"].apply(safe_float)

# =========================
# GROUP 내부 박스번호 및 RECEIVER_OUTPUT 연동 (★ 수정완료)
# =========================
# VBA가 생성한 BOX_SEQ 컬럼 값을 그대로 가져옵니다.
ws["BOX_NO"] = pd.to_numeric(ws["BOX_SEQ"], errors='coerce').fillna(1).astype(int)
ws["RECEIVER_OUTPUT"] = ""

for gid, g_df in ws.groupby("GROUP_ID"):
    if gid == "":
        continue

    g_df = g_df.sort_index()
    total_boxes = g_df["BOX_NO"].max()  # 그룹 내 가장 큰 박스 번호가 총 박스 수

    for row in g_df.itertuples():
        receiver_name = str(row.수취인명).strip()

        # 총 박스가 1개라면 번호를 붙이지 않고, 2개 이상일 때만 번호를 붙입니다.
        if total_boxes <= 1:
            ws.loc[row.Index, "RECEIVER_OUTPUT"] = receiver_name
        else:
            ws.loc[row.Index, "RECEIVER_OUTPUT"] = f"{receiver_name}{row.BOX_NO}"

# 배송비 맵 구성
ws_data = wb_ws["데이터"]
shipping_map = {}
for r in range(2, ws_data.max_row + 1):
    data_key = "".join([normalize_key(ws_data.cell(r, i).value) for i in [2, 3, 4]])
    if data_key:
        shipping_map[data_key] = safe_float(ws_data.cell(r, 8).value)


# =========================
# VALIDATION ENGINE
# =========================
def validate_group(group_df):
    errors = []
    statuses = []
    group_id = normalize_key(group_df.iloc[0]["GROUP_ID"])

    # --- 배송비합계 계산 ---
    shipping_group_map = {}
    for idx, row in group_df.iterrows():
        sg_no = normalize_key(row["배송비묶음번호"])
        if sg_no and sg_no not in shipping_group_map:
            shipping_group_map[sg_no] = safe_float(row["배송비합계"])
    shipping_paid = sum(shipping_group_map.values())

    # --- 배송비 계산 & 디버깅 ---
    calc_shipping = 0
    counted_boxes = set()

    print()
    print("#################################")
    print(f"GROUP START: {group_id}")
    print("#################################")
    # SOURCE_TYPE도 확인용으로 출력에 추가
    print(group_df[["GROUP_ID", "PRODUCT_KEY", "TOTAL_QTY", "BOX_SEQ", "INNER_QTY", "BM"]])
    print("#################################")

    for idx, row in group_df.iterrows():
        p_key = normalize_key(row["PRODUCT_KEY"])
        bm = safe_float(row["BM"])
        t_qty = safe_float(row["TOTAL_QTY"])
        unit_shipping = safe_float(shipping_map.get(p_key, 0))

        sg_no = normalize_key(row["배송비묶음번호"])
        box_seq = normalize_key(row["BOX_NO"])
        shipping_key = (sg_no, box_seq)

        shipping_cost = 0
        if shipping_key not in counted_boxes:
            shipping_cost = unit_shipping
            calc_shipping += shipping_cost
            counted_boxes.add(shipping_key)

        print()
        print("=== SHIPPING DEBUG ===")
        print(f"PRODUCT_KEY: {p_key}")
        print(f"배송비묶음번호: {sg_no}")
        print(f"TOTAL_QTY: {t_qty}")
        print(f"BM: {bm}")
        print(f"BOX_SEQ: {box_seq}")
        print(f"SHIPPING_KEY: {shipping_key}")
        print(f"UNIT_SHIPPING: {unit_shipping}")
        print(f"SHIPPING_COST: {shipping_cost}")

    print()
    print("========== 배송비 검사 ==========")
    print("GROUP_ID:", repr(group_id))
    print("SHIPPING_PAID:", repr(shipping_paid))
    print("CALC_SHIPPING:", repr(calc_shipping))
    print("=================================")

    if calc_shipping > shipping_paid:
        errors.append("배송비 부족")
        statuses.append("BLOCK")

    # --- DUPLICATE ORDER CHECK ---
    print()
    print("========== DUPLICATE ORDER CHECK ==========")
    dup_check = group_df.groupby(["PRODUCT_KEY", "TOTAL_QTY"])["상품주문번호"].nunique()
    print(dup_check)
    print("========================================================")
    if (dup_check > 1).any():
        errors.append("DUPLICATE ORDER")
        statuses.append("CHECK")

    # --- EMPTY BOX CHECK ---
    empty_check = group_df.groupby("BOX_SEQ")["INNER_QTY_NUM"].sum()
    print()
    print("========== EMPTY BOX ==========")
    print(empty_check)
    print("================================")
    if (empty_check <= 0).any():
        errors.append("Empty BOX")
        statuses.append("BLOCK")

    # --- MIXED BOX CHECK ---
    for box_seq, box_df in group_df.groupby("BOX_SEQ"):
        if box_df["BM"].nunique() > 1:
            print()
            print("========== MIXED BOX ==========")
            print("BOX_SEQ:", box_seq)
            print(box_df[["PRODUCT_KEY", "BM", "INNER_QTY"]])
            print("===============================")
            errors.append("Mixed BOX")
            statuses.append("CHECK")

    # --- 총 수량 검사 ---
    qty_sum_map = group_df.groupby(["상품주문번호", "PRODUCT_KEY"])["INNER_QTY_NUM"].sum().to_dict()
    checked_keys = set()
    for idx, row in group_df.iterrows():
        ord_no = normalize_key(row["상품주문번호"])
        p_key = normalize_key(row["PRODUCT_KEY"])
        key = (ord_no, p_key)
        if key in checked_keys: continue
        checked_keys.add(key)

        t_qty = safe_float(row["TOTAL_QTY"])
        q_sum = qty_sum_map.get(key, 0)

        print()
        print("========== 총 수량 검사 ==========")
        print(f"GROUP_ID: {group_id} | ORDER_NO: {ord_no}")
        print(f"PRODUCT_KEY: {p_key}")
        print(f"QTY_SUM: {q_sum} | TOTAL_QTY: {t_qty}")
        print("=================================")

        if int(round(q_sum)) != int(round(t_qty)):
            errors.append("총 수량 불일치")
            statuses.append("BLOCK")

    # STATUS 결정
    if "BLOCK" in statuses:
        final_status = "BLOCK"
    elif "CHECK" in statuses:
        final_status = "CHECK"
    else:
        final_status = "NORMAL"

    group_df["VALIDATION"] = ", ".join(list(set(errors)))
    group_df["STATUS"] = final_status
    return group_df


# =========================
# 실행 및 저장
# =========================
result_list = []
for gid, g_df in ws.groupby("GROUP_ID"):
    if gid == "":
        result_list.append(g_df)
        continue

    # ---------------------------------------------------
    # SOURCE_TYPE 필터링 삭제: 모든 행을 검증에 포함
    # ---------------------------------------------------
    validated_g = validate_group(g_df.copy())
    result_list.append(validated_g)

ws_final = pd.concat(result_list).sort_index()

# 엑셀 쓰기
wb = load_workbook(EXCEL_PATH, keep_vba=True)
ws_excel = wb["WORK_DYNAMIC"]

# 헤더 매핑
h_map = {str(ws_excel.cell(1, c).value).replace("\n", "").replace("\r", "").strip(): c
         for c in range(1, ws_excel.max_column + 1) if ws_excel.cell(1, c).value}

v_col, s_col = h_map.get("VALIDATION"), h_map.get("STATUS")
receiver_output_col = h_map.get("RECEIVER_OUTPUT")

for idx, row in ws_final.iterrows():

    excel_row = idx + 2

    ws_excel.cell(
        excel_row,
        v_col
    ).value = row["VALIDATION"]

    ws_excel.cell(
        excel_row,
        s_col
    ).value = row["STATUS"]

    ws_excel.cell(idx + 2, receiver_output_col).value = row["RECEIVER_OUTPUT"]

    # =========================
    # RECEIVER_OUTPUT 저장
    # =========================

    receiver_output_col = h_map["RECEIVER_OUTPUT"]

    ws_excel.cell(
        excel_row,
        receiver_output_col
    ).value = row["RECEIVER_OUTPUT"]

timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
wb.save(rf"C:\Users\Administrator\Desktop\VALIDATION_{timestamp}.xlsm")