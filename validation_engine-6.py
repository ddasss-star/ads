from datetime import datetime
import math
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import column_index_from_string
from copy import copy
import numpy as np
import pandas as pd

# ==============================================================================
# [★ 필수 확인] 엑셀 시트의 1행에 적힌 글자와 '토씨 하나 틀리지 않고' 똑같이 적어야 합니다.
# ==============================================================================
COLS = {
    "GROUP_ID": "GROUP_ID(합포장그룹ID)",
    "PRODUCT_KEY": "PRODUCT_KEY(상품옵션)",
    "BOX_SEQ": "BOX_SEQ(박스순번)",
    "ORDER_NO": "상품주문번호",
    "INNER_QTY": "INNER_QTY(내품수량(송장당))",
    "TOTAL_QTY": "TOTAL_QTY(주문수량(원본))",
    "BM": "BM(최대수량)",
    "SHIPPING_GROUP": "배송비묶음번호",
    "SHIPPING_TOTAL": "배송비합계",
    "VALIDATION": "VALIDATION(검증결과)",
    "STATUS": "STATUS(상태값)",
    "BOX_COUNT": "BOX_COUNT(박스개수)",

    # 제주도서 판정용 컬럼
    "ADDRESS": "기본배송지",
    "EXTRA_SHIPPING": "제주/도서추가배송비",
    "ZIP_CODE": "우편번호",
}

EXCEL_PATH = r"C:\Users\Administrator\Desktop\2026년5월-쇼핑몰별 - 복사본-2.xlsm"


def safe_float(v):
    try:
        if pd.isna(v):
            return 0
        s = str(v).lower()
        if s == "nan":
            return 0
        s = s.replace(",", "").replace("₩", "").replace("원", "").strip()
        return float(s) if s != "" else 0
    except:
        return 0


def normalize_key(v):
    if pd.isna(v):
        return ""
    try:
        if isinstance(v, (int, float, np.integer, np.floating)):
            if float(v).is_integer():
                v = int(v)
        s = str(v).lower()
        if s == "nan":
            return ""
        s = s.replace("\n", "").replace("\r", "").strip()
        if s.endswith(".0"):
            s = s[:-2]
        return s
    except:
        return ""


def clean_zip_code(v):
    if pd.isna(v) or v is None:
        return ""
    s = str(v).strip()
    if "." in s:
        s = s.split(".")[0]
    if s.lower() == "nan":
        return ""
    return s


# =========================
# 데이터 로드
# =========================
print("🔄 엑셀 파일을 로드하는 중...")
wb_ws = load_workbook(EXCEL_PATH, data_only=True, keep_vba=True)
ws_work = wb_ws["WORK_DYNAMIC"]
data = list(ws_work.values)

columns = [
    str(c).replace("\n", "").replace("\r", "").strip() if c is not None else ""
    for c in data[0]
]
ws = pd.DataFrame(data[1:], columns=columns)
ws = ws.fillna("")

# 컬럼 검증
missing_cols = [v for k, v in COLS.items() if v not in ws.columns]
if missing_cols:
    print("\n❌ [에러] 엑셀 시트에 아래 컬럼 이름이 존재하지 않습니다!")
    print(f"누락된 컬럼: {missing_cols}")
    print("\n🔍 현재 엑셀에 존재하는 실제 컬럼 목록입니다. 대소문자/괄호를 대조해 보세요:")
    print(list(ws.columns))
    exit(1)

# 전처리
key_cols = [COLS["GROUP_ID"], COLS["PRODUCT_KEY"], COLS["BOX_SEQ"], COLS["ORDER_NO"]]
for c in key_cols:
    ws[c] = ws[c].apply(normalize_key)

ws[COLS["ZIP_CODE"]] = ws[COLS["ZIP_CODE"]].apply(clean_zip_code)
ws["INNER_QTY_NUM"] = ws[COLS["INNER_QTY"]].apply(safe_float)
ws["BOX_NO"] = (
    pd.to_numeric(ws[COLS["BOX_SEQ"]], errors="coerce").fillna(1).astype(int)
)

# ✨ [위치 탐색 고정] BN열부터 CA열까지의 물리적 위치 인덱스 확보
bn_idx = column_index_from_string('BN') - 1
ca_idx = column_index_from_string('CA') - 1

# 배송비 맵 구성
shipping_map = {}
ws_data = wb_ws["데이터"]
for r in range(2, ws_data.max_row + 1):
    data_key = "".join([normalize_key(ws_data.cell(r, i).value) for i in [2, 3, 4]])
    if data_key:
        shipping_map[data_key] = safe_float(ws_data.cell(r, 8).value)

# 제주도서 맵 구성
island_lookup = {}
ws_island = wb_ws["제주도서"]
for r in range(2, ws_island.max_row + 1):
    zip_key = clean_zip_code(ws_island.cell(r, 1).value)
    val1 = safe_float(ws_island.cell(r, 8).value)
    val2 = safe_float(ws_island.cell(r, 9).value)
    if zip_key:
        island_lookup[zip_key] = val1 + val2


# ==============================================================================
# VALIDATION ENGINE
# ==============================================================================
def validate_group(group_df):
    row_errors = {idx: [] for idx in group_df.index}
    row_statuses = {idx: [] for idx in group_df.index}

    # --- 0. 🎯 [신규] 그룹 내 DB 미매칭/수식 에러 통합 검사 (BN~CA) ---
    has_group_error = False
    excel_error_symbols = ["#VALUE", "#N/A", "#REF", "#NAME", "#DIV/0", "#NUM", "NAN", "NONE"]

    # BO열의 물리적 위치 인덱스 계산 (BN이 0번째라면 BO는 1번째)
    bo_relative_idx = column_index_from_string('BO') - column_index_from_string('BN')

    for i in range(len(group_df)):
        row_vals = group_df.iloc[i, bn_idx:ca_idx + 1].values

        # 💡 BO열에 "ERROR"라는 문자열이 찍혀있다면 무조건 에러로 판정
        if len(row_vals) > bo_relative_idx:
            bo_val = str(row_vals[bo_relative_idx]).strip().upper()
            if "ERROR" in bo_val:
                has_group_error = True
                break

        for val in row_vals:
            # 💡 [삭제 및 변경] 아예 비어있는 결측치나 빈 셀은 에러로 잡지 않고 패스(통과)합니다.
            if pd.isna(val) or str(val).strip() == "":
                continue

            cell_str = str(val).strip().upper()

            # 2. 엑셀 지정 수식 에러 기호 기재 여부 체크
            if any(symbol in cell_str for symbol in excel_error_symbols):
                has_group_error = True
                break

        if has_group_error:
            break

    # 그룹 내에서 에러 셀이 한 개라도 발견되었다면 해당 합포장 그룹 전체를 BLOCK 대상으로 확정시킵니다.
    if has_group_error:
        for idx in group_df.index:
            row_errors[idx].append("DB ERROR")
            row_statuses[idx].append("BLOCK")

    # --- 배송비 계산 ---
    shipping_group_map = {}
    for idx, row in group_df.iterrows():
        sg_no = normalize_key(row[COLS["SHIPPING_GROUP"]])
        if sg_no and sg_no not in shipping_group_map:
            shipping_group_map[sg_no] = safe_float(row[COLS["SHIPPING_TOTAL"]])
    shipping_paid = sum(shipping_group_map.values())

    first_row = group_df.iloc[0]
    base_address = str(first_row[COLS["ADDRESS"]])
    extra_shipping = safe_float(first_row[COLS["EXTRA_SHIPPING"]])
    zip_code = clean_zip_code(first_row[COLS["ZIP_CODE"]])

    is_island = ("제주" in base_address) or (extra_shipping != 0)
    island_surcharge = island_lookup.get(zip_code, 0) if is_island else 0

    calc_shipping = 0
    counted_boxes = set()

    for idx, row in group_df.iterrows():
        p_key = normalize_key(row[COLS["PRODUCT_KEY"]])
        unit_shipping = safe_float(shipping_map.get(p_key, 0))
        sg_no = normalize_key(row[COLS["SHIPPING_GROUP"]])
        box_seq = normalize_key(row["BOX_NO"])
        shipping_key = (sg_no, box_seq)

        if shipping_key not in counted_boxes:
            calc_shipping += (unit_shipping + island_surcharge)
            counted_boxes.add(shipping_key)

    if calc_shipping > shipping_paid:
        shortage = calc_shipping - shipping_paid
        error_msg = f"배송비 부족({int(shortage):,}원)"
        for idx in group_df.index:
            row_errors[idx].append(error_msg)
            row_statuses[idx].append("BLOCK")

    # --- 1. DUPLICATE ORDER CHECK ---
    b_counts = group_df[COLS["BOX_COUNT"]].apply(safe_float)
    t_qtys = group_df[COLS["TOTAL_QTY"]].apply(safe_float)
    bms = group_df[COLS["BM"]].apply(safe_float)

    dup_target_filter = (b_counts == 1) & (t_qtys < bms)
    dup_target_df = group_df[dup_target_filter]

    if not dup_target_df.empty:
        dup_check = dup_target_df.groupby([COLS["PRODUCT_KEY"], COLS["TOTAL_QTY"]])[COLS["ORDER_NO"]].nunique()
        dup_keys = dup_check[dup_check > 1].index
        for idx, row in dup_target_df.iterrows():
            p_key = normalize_key(row[COLS["PRODUCT_KEY"]])
            t_qty = safe_float(row[COLS["TOTAL_QTY"]])
            if (p_key, t_qty) in dup_keys:
                row_errors[idx].append("DUPLICATE ORDER")
                row_statuses[idx].append("CHECK")

    # --- 2. EMPTY BOX CHECK ---
    for box_seq, box_df in group_df.groupby(COLS["BOX_SEQ"]):
        if box_df["INNER_QTY_NUM"].sum() <= 0:
            for idx in box_df.index:
                row_errors[idx].append("Empty BOX")
                row_statuses[idx].append("BLOCK")

    # --- 3. MIXED BOX CHECK ---

    mixed_found = False

    for box_seq, box_df in group_df.groupby(COLS["BOX_SEQ"]):

        # BM 종류가 서로 다른 경우만
        if box_df[COLS["BM"]].nunique() > 1:

            # TOTAL_QTY < BM 인 행이 하나라도 있는지 검사
            for _, row in box_df.iterrows():

                total_qty = safe_float(row[COLS["TOTAL_QTY"]])
                bm = safe_float(row[COLS["BM"]])

                if total_qty < bm:
                    mixed_found = True
                    break

        if mixed_found:
            break

    # =========================
    # GROUP 전체 CHECK 처리
    # =========================

    if mixed_found:

        for idx in group_df.index:

            total_qty = safe_float(
                group_df.loc[idx, COLS["TOTAL_QTY"]]
            )

            bm = safe_float(
                group_df.loc[idx, COLS["BM"]]
            )

            # TOTAL_QTY < BM 인 행만 CHECK
            if total_qty < bm:
                row_errors[idx].append("Mixed BOX")
                row_statuses[idx].append("CHECK")

    # --- 4. 총 수량 검사 ---
    qty_sum_map = group_df.groupby([COLS["ORDER_NO"], COLS["PRODUCT_KEY"]])["INNER_QTY_NUM"].sum().to_dict()
    for idx, row in group_df.iterrows():
        ord_no = normalize_key(row[COLS["ORDER_NO"]])
        p_key = normalize_key(row[COLS["PRODUCT_KEY"]])
        key = (ord_no, p_key)
        t_qty = safe_float(row[COLS["TOTAL_QTY"]])
        q_sum = qty_sum_map.get(key, 0)
        if int(round(q_sum)) != int(round(t_qty)):
            row_errors[idx].append("총 수량 불일치")
            row_statuses[idx].append("BLOCK")

    # 결과 취합 (줄바꿈 처리)
    validations = []
    statuses = []
    for idx in group_df.index:
        errors_list = list(set(row_errors[idx]))
        validations.append("\n".join(errors_list))

        st_list = row_statuses[idx]
        if "BLOCK" in st_list:
            statuses.append("BLOCK")
        elif "CHECK" in st_list:
            statuses.append("CHECK")
        else:
            statuses.append("NORMAL")

    group_df[COLS["VALIDATION"]] = validations
    group_df[COLS["STATUS"]] = statuses
    return group_df


# 그룹 연산 수행
result_list = []
for gid, g_df in ws.groupby(COLS["GROUP_ID"]):
    if gid == "":
        result_list.append(g_df)
        continue
    validated_g = validate_group(g_df.copy())
    result_list.append(validated_g)

ws_final = pd.concat(result_list).sort_index()

# ==============================================================================
# 엑셀 쓰기 및 디자인 서식 적용
# ==============================================================================
print("🎨 엑셀 서식 및 디자인 적용 중...")
wb = load_workbook(EXCEL_PATH, keep_vba=True)
ws_excel = wb["WORK_DYNAMIC"]

# 1행 헤더 위치 동적 탐색
h_map = {
    str(ws_excel.cell(1, c).value).replace("\n", "").replace("\r", "").strip(): c
    for c in range(1, ws_excel.max_column + 1)
    if ws_excel.cell(1, c).value
}
v_col, s_col = h_map.get(COLS["VALIDATION"]), h_map.get(COLS["STATUS"])

# 데이터 값 채워넣기
for idx, row in ws_final.iterrows():
    excel_row = idx + 2
    if v_col:
        ws_excel.cell(excel_row, v_col).value = row[COLS["VALIDATION"]]
    if s_col:
        ws_excel.cell(excel_row, s_col).value = row[COLS["STATUS"]]

# 범위 변수 지정
start_col = column_index_from_string('BN')
end_col = column_index_from_string('CA')
by_col = column_index_from_string('BY')
bz_col = column_index_from_string('BZ')

# 모든 테두리 스타일 (검은색 테두리)
thin_side = Side(style='thin', color='000000')
border_style = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

# CHECK / BLOCK 색상 및 글꼴 스타일
check_fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
check_font = Font(color='9C5700', name='맑은 고딕')

block_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
block_font = Font(color='9C0000', name='맑은 고딕')

# [조건 1] BN1 ~ CA1 헤더 영역 -> AU1 서식 복사 + 테두리 강제 적용
au1_cell = ws_excel['AU1']
for col_idx in range(start_col, end_col + 1):
    target_cell = ws_excel.cell(row=1, column=col_idx)
    if au1_cell.font: target_cell.font = copy(au1_cell.font)
    if au1_cell.fill: target_cell.fill = copy(au1_cell.fill)
    if au1_cell.alignment: target_cell.alignment = copy(au1_cell.alignment)
    if au1_cell.number_format: target_cell.number_format = au1_cell.number_format
    target_cell.border = border_style

# [조건 2~4] 데이터 행 서식 일괄 적용
for r_idx in range(2, ws_excel.max_row + 1):
    status_value = ws_excel.cell(row=r_idx, column=bz_col).value

    for c_idx in range(start_col, end_col + 1):
        cell = ws_excel.cell(row=r_idx, column=c_idx)

        # 모든 셀에 검은색 테두리 주입
        cell.border = border_style

        # BY열(줄바꿈) 및 일반 행 세로 정렬 서식 설정
        if c_idx == by_col:
            cell.alignment = Alignment(wrap_text=True, vertical='center')
        else:
            cell.alignment = Alignment(vertical='center')

        # BZ(STATUS) 값에 따른 조건부 서식 분기 조치
        if status_value == "CHECK":
            cell.fill = check_fill
            cell.font = check_font
        elif status_value == "BLOCK":
            cell.fill = block_fill
            cell.font = block_font
        else:
            cell.fill = PatternFill(fill_type=None)
            cell.font = Font(color='000000', name='맑은 고딕')
# =========================
# STATUS == NORMAL 행 숨김
# =========================

status_col = h_map["STATUS(상태값)"]

for r in range(2, ws_excel.max_row + 1):

    status_value = str(
        ws_excel.cell(r, status_col).value
    ).strip()

    if status_value == "NORMAL":

        ws_excel.row_dimensions[r].hidden = True

    else:

        ws_excel.row_dimensions[r].hidden = False

# =========================
# 컬럼 숨김
# VT, BU, BV, BW, BX, CA
# =========================

for col_letter in ["VT", "BU", "BV", "BW", "BX", "CA"]:

    ws_excel.column_dimensions[col_letter].hidden = True

# 최종 저장
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
wb.save(rf"C:\Users\Administrator\Desktop\VALIDATION_{timestamp}.xlsm")
print("✅ BN~CA 열 수식 에러 검출 로직까지 완벽 반영 완료!")