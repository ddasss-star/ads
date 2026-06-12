from datetime import datetime
import math
import openpyxl
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import column_index_from_string
from copy import copy
import numpy as np
import pandas as pd
import os
import sys
import traceback

COLS = {
    "SESSION_ID": "SESSION_ID",  # ★ 추가: 세션 ID 컬럼
    "GROUP_ID": "GROUP_ID(합포장그룹ID)",
    "PRODUCT_KEY": "PRODUCT_KEY(상품옵션)",
    "BOX_SEQ": "BOX_SEQ(박스번호)",
    "ORDER_NO": "상품주문번호",
    "INNER_QTY": "INNER_QTY(내품수량)",
    "TOTAL_QTY": "TOTAL_QTY(주문수량)",
    "BM": "BM(최대수량)",
    "SHIPPING_GROUP": "배송비묶음번호",
    "SHIPPING_TOTAL": "배송비합계",
    "SHIPPING_TYPE": "배송비형태",
    "VALIDATION": "VALIDATION(검증결과)",
    "STATUS": "STATUS(상태값)",
    "BOX_COUNT": "BOX_COUNT(박스개수)",
    "EXTRA_COST": "EXTRA_COST(추가배송비)",
    "MAX_BOX_COUNT": "MAX_BOX_COUNT(총박스수)",
    "COLLECT_CONFIRM": "추가 배송비수금 여부",
    "ADDRESS": "기본배송지",
    "EXTRA_SHIPPING": "제주/도서추가배송비",
    "ZIP_CODE": "우편번호",
    "RECEIVER_ORIGINAL": "수취인명",
    "RECEIVER_OUTPUT": "RECEIVER_OUTPUT(수취인명)",
}


def get_box_type(p_key, inner_qty):
    p_key = str(p_key).strip().lower()
    try:
        qty = float(inner_qty)
    except:
        qty = 0

    group_1 = ['5210640874', '12597173883']
    if p_key in group_1:
        return "중" if qty >= 30 else ""

    group_2 = ['5404321251', '12597173884']
    if p_key in group_2:
        return "중" if qty >= 3 else ""

    group_3 = [
        '10385297936', '10385282521', '10103913652',
        '12085631023', '10385300543'
    ]
    if p_key in group_3:
        return "중" if int(round(qty)) == 3 else ""

    group_4 = [
        '10353664951', '12597173887', '10353682210', '12597173886',
        '12843543896', '5214702125', '13441803568',
        '6291330439snt 창호 샷시 고임판: (2t)', '6291330439snt 창호 샷시 고임판: (3t)',
        '6291330439snt 창호 샷시 고임판: (5t)', '6291330439snt 창호 샷시 고임판: (8t)',
        '6291330439snt 창호 샷시 고임판: (10t)', '6291330439snt 창호 샷시 고임판: (12t)',
        '6291330439snt 창호 샷시 고임판: (20t)', '6291330439snt 창호 샷시 고임판: (혼합형)'
    ]
    if p_key in group_4:
        return "중"

    group_5 = [
        '7061516350', '12597173885', '5203935119', '13279024942',
        '13204306516', '13292801340', '13298337871', '13298360542',
        '13298360537', '13298360539', '13298360544', '13155559899',
        '13155579604', '13155579606', '13393054636', '13199465192',
        '13156026985'
    ]
    if p_key in group_5:
        return "대1"

    return ""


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


DESKTOP_PATH = os.path.join(os.path.expanduser("~"), "Desktop")
LOG_PATH = os.path.join(DESKTOP_PATH, "python_error.txt")


def write_log(message):
    try:
        with open(LOG_PATH, "a", encoding="utf-8") as f:
            f.write(str(message) + "\n")
    except:
        pass


try:
    if os.path.exists(LOG_PATH):
        os.remove(LOG_PATH)
except:
    pass

write_log("=== 스마트스토어 배송비 검증 시스템 시작 ===")

MODE = "LIVE"
EXCEL_PATH = None

if len(sys.argv) > 1:
    EXCEL_PATH = sys.argv[1]

if len(sys.argv) > 2:
    MODE = sys.argv[2].upper()

TARGET_FILE_NAME = f"WORK_{MODE}.xlsm"
TARGET_SHEET_NAME = f"WORK_{MODE}"

if not EXCEL_PATH:
    EXCEL_PATH = os.path.join(DESKTOP_PATH, TARGET_FILE_NAME)

print(f"▶ 현재 실행 MODE: {MODE}")
print(f"▶ 대상 EXCEL 파일: {EXCEL_PATH}")
print(f"▶ 대상 SHEET 이름: {TARGET_SHEET_NAME}")

try:
    wb_ws = load_workbook(EXCEL_PATH, data_only=True, keep_vba=True)

    if TARGET_SHEET_NAME in wb_ws.sheetnames:
        ws_work = wb_ws[TARGET_SHEET_NAME]
    else:
        print(f"⚠️ {TARGET_SHEET_NAME} 시트가 없어 첫 번째 시트를 로드합니다.")
        ws_work = wb_ws.worksheets[0]

    ws_work.protection.sheet = False

    original_max_row = ws_work.max_row
    data = list(ws_work.values)

    raw_columns = [
        str(c).replace("\n", "").replace("\r", "").strip() if c is not None else ""
        for c in data[0]
    ]

    seen = {}
    unique_columns = []
    for col in raw_columns:
        if col == "":
            count = seen.get("", 0) + 1
            seen[""] = count
            unique_columns.append(f"_EMPTY_COL_{count}")
        elif col in seen:
            count = seen[col] + 1
            seen[col] = count
            unique_columns.append(f"{col}_{count}")
        else:
            seen[col] = 0
            unique_columns.append(col)

    ws = pd.DataFrame(data[1:], columns=unique_columns)
    ws = ws.fillna("")


    def find_column(df, candidates):
        for col in df.columns:
            clean = str(col).replace("\n", "").replace("\r", "").strip()
            for candidate in candidates:
                if candidate in clean:
                    return col
        return None


    COLUMN_ALIASES = {
        "SESSION_ID": ["SESSION_ID", "세션 ID", "세션ID", "세션번호"],  # ★ 추가
        "GROUP_ID": ["GROUP_ID", "합포장그룹"],
        "PRODUCT_KEY": ["PRODUCT_KEY", "상품옵션"],
        "BOX_SEQ": ["BOX_SEQ", "박스순번"],
        "ORDER_NO": ["상품주문번호"],
        "INNER_QTY": ["INNER_QTY", "내품수량"],
        "TOTAL_QTY": ["TOTAL_QTY", "주문수량"],
        "BM": ["BM", "최대수량"],
        "SHIPPING_GROUP": ["배송비묶음번호"],
        "SHIPPING_TOTAL": ["배송비합계"],
        "SHIPPING_TYPE": ["배송비형태"],
        "VALIDATION": ["VALIDATION", "검증결과"],
        "STATUS": ["STATUS", "상태"],
        "BOX_COUNT": ["BOX_COUNT", "박스개수"],
        "EXTRA_COST": ["EXTRA_COST", "추가배송비"],
        "MAX_BOX_COUNT": ["MAX_BOX_COUNT", "최대박스수량"],
        "COLLECT_CONFIRM": ["추가 배송비수금 여부"],
        "ADDRESS": ["기본배송지"],
        "EXTRA_SHIPPING": ["제주/도서추가배송비"],
        "ZIP_CODE": ["우편번호"],
        "RECEIVER_ORIGINAL": ["수취인명"],
        "RECEIVER_OUTPUT": ["(수취인명)", "RECEIVER_OUTPUT"],
    }

    REAL_COLS = {}
    for key, aliases in COLUMN_ALIASES.items():
        found_col = find_column(ws, aliases)
        if found_col is None:
            write_log(f"❌ [컬럼 매칭 실패] 엑셀 시트에서 '{key}' 항목을 찾을 수 없습니다. (매칭 후보: {aliases})")
            print(f"❌ 컬럼을 찾을 수 없음 : {key}")
            exit(1)
        REAL_COLS[key] = found_col

    if COLS["MAX_BOX_COUNT"] not in ws.columns:
        ws[COLS["MAX_BOX_COUNT"]] = 1

    missing_cols = [v for k, v in COLS.items() if v not in ws.columns]
    if missing_cols:
        write_log(f"❌ [에러] 누락된 필수 컬럼이 존재합니다: {missing_cols}")
        print("\n❌ [에러] 엑셀 시트에 아래 컬럼 이름이 존재하지 않습니다!")
        print(f"누락된 컬럼: {missing_cols}")
        exit(1)

    # ★ 정규화 키 컬럼에 SESSION_ID 추가
    key_cols = [COLS["SESSION_ID"], COLS["GROUP_ID"], COLS["PRODUCT_KEY"], COLS["BOX_SEQ"], COLS["ORDER_NO"]]
    for c in key_cols:
        ws[c] = ws[c].apply(normalize_key)

    ws[COLS["ZIP_CODE"]] = ws[COLS["ZIP_CODE"]].apply(clean_zip_code)
    ws["INNER_QTY_NUM"] = ws[COLS["INNER_QTY"]].apply(safe_float)
    ws["BOX_NO"] = (
        pd.to_numeric(ws[COLS["BOX_SEQ"]], errors="coerce").fillna(1).astype(int)
    )

    bn_idx = column_index_from_string('BN') - 1
    cc_idx = column_index_from_string('CC') - 1
    bo_relative_idx = column_index_from_string('BO') - column_index_from_string('BN')

    shipping_map = {}
    external_path = os.path.join(DESKTOP_PATH, "2026년5월-쇼핑몰별 - 2026.05.29.xlsm")

    if not os.path.exists(external_path):
        write_log(f"❌ [파일 에러] 외부 단가표 파일이 바탕화면 경로에 없습니다: {external_path}")

    wb_external = openpyxl.load_workbook(external_path, data_only=True)
    ws_data = wb_external["데이터"]

    for r in range(2, ws_data.max_row + 1):
        data_key = "".join([normalize_key(ws_data.cell(r, i).value) for i in [2, 3, 4]])
        if data_key:
            shipping_map[data_key] = safe_float(ws_data.cell(r, 8).value)

    island_lookup = {}
    ws_island = wb_external["제주도서"]
    for r in range(2, ws_island.max_row + 1):
        zip_key = clean_zip_code(ws_island.cell(r, 1).value)
        val1 = safe_float(ws_island.cell(r, 8).value)
        val2 = safe_float(ws_island.cell(r, 9).value)
        if zip_key:
            island_lookup[zip_key] = val1 + val2


    def validate_group(group_df):
        row_errors = {idx: [] for idx in group_df.index}
        row_statuses = {idx: [] for idx in group_df.index}
        row_extra_costs = {idx: 0 for idx in group_df.index}

        has_group_error = False
        excel_error_symbols = ["#VALUE", "#N/A", "#REF", "#NAME", "#DIV/0", "#NUM", "NAN", "NONE"]

        for i in range(len(group_df)):
            row_vals = group_df.iloc[i, bn_idx:cc_idx + 1].values
            if len(row_vals) > bo_relative_idx:
                bo_val = str(row_vals[bo_relative_idx]).strip().upper()
                if "ERROR" in bo_val:
                    has_group_error = True
                    break

            for val in row_vals:
                if pd.isna(val) or str(val).strip() == "":
                    continue
                cell_str = str(val).strip().upper()
                if any(symbol in cell_str for symbol in excel_error_symbols):
                    has_group_error = True
                    break
            if has_group_error:
                break

        if has_group_error:
            for idx in group_df.index:
                row_errors[idx].append("DB 미매칭 및 엑셀 수식 에러")
                row_statuses[idx].append("BLOCK")

        shipping_group_map = {}
        for idx, row in group_df.iterrows():
            sg_no = normalize_key(row[COLS["SHIPPING_GROUP"]])
            ship_type = str(row[COLS["SHIPPING_TYPE"]]).strip()

            if "무료" in ship_type or "착불" in ship_type:
                ship_amt = 0
            else:
                ship_amt = safe_float(row[COLS["SHIPPING_TOTAL"]])

            map_key = sg_no if sg_no != "" else f"EMPTY_{idx}"

            if map_key not in shipping_group_map:
                shipping_group_map[map_key] = {
                    "total": ship_amt,
                    "extra": safe_float(row[COLS["EXTRA_SHIPPING"]]),
                    "type": ship_type
                }

        shipping_paid = sum(info["total"] for info in shipping_group_map.values())

        # 착불인데 shipping_paid = 0 이면 BLOCK
        has_chalbul = any("착불" in info["type"] for info in shipping_group_map.values())
        if has_chalbul and shipping_paid == 0:
            for idx in group_df.index:
                row_errors[idx].append("[착불] 배송비 미수취 → 수금 필요")
                row_statuses[idx].append("BLOCK")

        first_row = group_df.iloc[0]
        base_address = str(first_row[COLS["ADDRESS"]])
        zip_code = clean_zip_code(first_row[COLS["ZIP_CODE"]])
        extra_shipping = group_df[COLS["EXTRA_SHIPPING"]].apply(safe_float).max()

        is_jeju_addr = "제주" in base_address
        is_extra_shipped = extra_shipping != 0
        unique_box_count = group_df[COLS["BOX_SEQ"]].nunique()

        total_group_boxes = unique_box_count

        for idx, row in group_df.iterrows():
            raw_receiver = row.get(COLS["RECEIVER_ORIGINAL"], "")

            if pd.isna(raw_receiver) or str(raw_receiver).strip().upper() in ["ERROR", "NAN"]:
                s12 = "ERROR"
            else:
                s12 = str(raw_receiver).strip()

            actual_box_seq = row.get(COLS["BOX_SEQ"], 1)
            try:
                actual_box_seq = int(actual_box_seq)
            except (ValueError, TypeError):
                actual_box_seq = 1

            try:
                total_group_boxes = int(total_group_boxes)
            except (ValueError, TypeError):
                total_group_boxes = 1

            if total_group_boxes <= 1:
                final_receiver = s12
            else:
                final_receiver = f"{s12} [{actual_box_seq}/{total_group_boxes}]"

            group_df.at[idx, COLS["RECEIVER_OUTPUT"]] = final_receiver

        is_island = is_jeju_addr or is_extra_shipped

        island_db_surcharge = island_lookup.get(zip_code, 0)
        if is_island:
            if island_db_surcharge > 0:
                island_surcharge = island_db_surcharge
            else:
                island_surcharge = 3000 if is_jeju_addr else 7000
        else:
            island_surcharge = 0

        sg_to_max_fee = {}
        box_to_max_fee = {}

        g_id_log = first_row.get(COLS["GROUP_ID"], "알수없음")
        s_id_log = first_row.get(COLS["SESSION_ID"], "알수없음")  # ★ 추가
        write_log(f"\n──────────────────────────────────────────────────")
        write_log(f"▶ [배송비 계산 시작] 세션 ID: {s_id_log} | 합포장그룹 ID: {g_id_log}")  # ★ 수정

        for idx, row in group_df.iterrows():
            sg_no = normalize_key(row[COLS["SHIPPING_GROUP"]])
            sg_key = sg_no if sg_no != "" else f"EMPTY_SG_{idx}"

            box_seq = normalize_key(row[COLS["BOX_SEQ"]])
            box_key = box_seq if box_seq != "" else f"EMPTY_BOX_{idx}"

            p_key = normalize_key(row[COLS["PRODUCT_KEY"]])
            ship_type = str(row[COLS["SHIPPING_TYPE"]]).strip()

            if "무료" in ship_type:
                unit_shipping = 0
                log_detail = f"({ship_type} 조건으로 기본 배송비 단가 0원 판정)"
            elif "착불" in ship_type:
                # 착불 = DB에서 단가 불러옴 (선결제와 동일)
                unit_shipping = safe_float(shipping_map.get(p_key, 0))
                log_detail = f"(착불 조건 DB 조회 단가: {unit_shipping:,}원)"
            else:
                unit_shipping = safe_float(shipping_map.get(p_key, 0))
                log_detail = f"(DB 조회 단가: {unit_shipping:,}원)"

            if sg_key not in sg_to_max_fee:
                sg_to_max_fee[sg_key] = unit_shipping
            else:
                if unit_shipping > sg_to_max_fee[sg_key]:
                    sg_to_max_fee[sg_key] = unit_shipping

            if box_key not in box_to_max_fee:
                box_to_max_fee[box_key] = unit_shipping
                write_log(f"   * [최초 등록] 박스번호 {box_key} ➔ 단가: {unit_shipping:,}원 {log_detail}")
            else:
                if unit_shipping > box_to_max_fee[box_key]:
                    write_log(
                        f"   * [단가 업데이트] 박스번호 {box_key} ➔ 기존 {box_to_max_fee[box_key]:,}원 미달로 {unit_shipping:,}원 갱신 {log_detail}")
                    box_to_max_fee[box_key] = unit_shipping
                else:
                    write_log(
                        f"   * [중복 제외/유지] 박스번호 {box_key} ➔ 기존 최고가({box_to_max_fee[box_key]:,}원)가 현재 단가({unit_shipping:,}원)보다 크거나 같음 패스")

        calc_shipping = 0
        for box_key, max_unit_fee in box_to_max_fee.items():
            calc_shipping += (max_unit_fee + island_surcharge)

        total_paid_boxes = 0.0
        for map_key, info in shipping_group_map.items():
            unit_price = sg_to_max_fee.get(map_key, 0)
            if "착불" in info["type"] or "무료" in info["type"]:
                total_paid_boxes += 0.0
            elif unit_price > 0:
                net_paid = info["total"] - info["extra"]
                total_paid_boxes += (net_paid / unit_price)
            else:
                total_paid_boxes += 0.0

        max_box_count = max(1, int(math.floor(total_paid_boxes)))

        if calc_shipping > shipping_paid:
            shortage = int(calc_shipping - shipping_paid)

            for idx in group_df.index:
                row_extra_costs[idx] = shortage
                collect_raw = group_df.loc[idx, COLS["COLLECT_CONFIRM"]]
                current_collect_confirm = "" if (pd.isna(collect_raw) or collect_raw == "") else str(
                    collect_raw).strip()

                if current_collect_confirm == "예":
                    row_errors[idx].append("[배송비 부족] 수금완료")
                    row_statuses[idx].append("CHECK")
                else:
                    if is_island:
                        if is_jeju_addr and (unique_box_count > 1):
                            row_errors[idx].append("[제주] 1박스당 추가 배송비 수금 필요")
                        elif (not is_jeju_addr) and (unique_box_count > 1):
                            row_errors[idx].append("[도서] 1박스당 추가 배송비 수금 필요")
                        else:
                            row_errors[idx].append("[배송비 부족] 제주/도서 추가 배송비 수금 필요")
                    else:
                        row_errors[idx].append(f"[배송비 부족] {shortage:,}원 추가 수금 필요")

                    row_statuses[idx].append("BLOCK")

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
                    row_errors[idx].append("[중복 주문] 주문 실수인지 확인")
                    row_statuses[idx].append("CHECK")

        for box_seq, box_df in group_df.groupby(COLS["BOX_SEQ"]):
            if box_df["INNER_QTY_NUM"].sum() <= 0:
                for idx in box_df.index:
                    row_errors[idx].append("[내품 없음] 오류")
                    row_statuses[idx].append("BLOCK")

        for box_seq, box_df in group_df.groupby(COLS["BOX_SEQ"]):
            if box_df[COLS["BM"]].nunique() > 1:
                for idx in box_df.index:
                    row_errors[idx].append("[합포장] 1박스에 포장 되는지 확인")
                    row_statuses[idx].append("CHECK")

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

        if group_df[COLS["SHIPPING_TYPE"]].astype(str).str.contains("착불").any():
            for idx in group_df.index:
                row_errors[idx].append(f"[착불 포함] 최대 {max_box_count}박스 가능")
                row_statuses[idx].append("CHECK")

        if unique_box_count > max_box_count and calc_shipping > 0:
            for idx in group_df.index:
                collect_raw = group_df.loc[idx, COLS["COLLECT_CONFIRM"]]
                current_collect_confirm = "" if (pd.isna(collect_raw) or collect_raw == "") else str(
                    collect_raw).strip()

                if current_collect_confirm != "예":
                    row_errors[idx].append(f"[배송비 부족] 최대 {max_box_count}박스 가능")
                    row_statuses[idx].append("BLOCK")

        if unique_box_count > 10:
            for idx in group_df.index:
                row_errors[idx].append(f"[10박스 초과] 총 {unique_box_count}박스")
                row_statuses[idx].append("CHECK")

        group_has_block = any("BLOCK" in row_statuses[idx] for idx in group_df.index)
        group_has_check = any("CHECK" in row_statuses[idx] for idx in group_df.index)

        validations, statuses, extra_costs = [], [], []
        for idx in group_df.index:
            errors_list = list(set(row_errors[idx]))
            validations.append("\n".join(errors_list))

            if group_has_block:
                statuses.append("BLOCK")
            elif group_has_check:
                statuses.append("CHECK")
            else:
                statuses.append("NORMAL")
            extra_costs.append(row_extra_costs[idx])

        group_df[COLS["VALIDATION"]] = validations
        group_df[COLS["STATUS"]] = statuses
        group_df["EXTRA_COST"] = extra_costs
        group_df[COLS["MAX_BOX_COUNT"]] = max_box_count
        group_df["RECEIVED_SHIPPING"] = shipping_paid

        write_log(f"    ➔ [박스별 정산 요약]")
        write_log(f"      - 계산된 최종 배송비 합산 (calc_shipping) : {calc_shipping:,.0f}원")
        write_log(f"      - 중복제거 그룹 받은배송비 (CC열 기입대상) : {shipping_paid:,.0f}원")
        write_log(f"      - 판정된 부족분 추가배송비 (EXTRA_COST)     : {row_extra_costs[group_df.index[0]]:,.0f}원")
        write_log(f"      - 차감 보정된 최대 박스수 (MAX_BOX_COUNT)  : {max_box_count}박스 (실제 포장 박스: {unique_box_count}박스)")
        write_log(f"      - 낸 배송비 : {shipping_paid}원)")

        return group_df


    print(f"총 로드된 행 수: {len(ws)}")

    # ── 현재 세션 ID 추출 (마지막 행 기준) ──────────
    latest_session_id = ws[COLS["SESSION_ID"]].replace("", pd.NA).dropna().iloc[-1]
    print(f"▶ 현재 세션 ID: {latest_session_id}")

    # ── 현재 세션만 필터링 ───────────────────────────
    ws_current = ws[ws[COLS["SESSION_ID"]] == latest_session_id].copy()
    ws_past = ws[ws[COLS["SESSION_ID"]] != latest_session_id].copy()

    print(f"   현재 세션 행 수: {len(ws_current)}")
    print(f"   과거 세션 행 수 (검증 제외): {len(ws_past)}")

    result_list = []

    # 과거 세션은 검증 없이 그대로 유지
    if len(ws_past) > 0:
        result_list.append(ws_past)

    # 현재 세션만 검증
    for (sid, gid), g_df in ws_current.groupby([COLS["SESSION_ID"], COLS["GROUP_ID"]]):
        if gid == "":
            result_list.append(g_df)
            continue
        validated_g = validate_group(g_df.copy())
        result_list.append(validated_g)

    ws_final = pd.concat(result_list).sort_index()

    ws_final[COLS["VALIDATION"]] = ws_final[COLS["VALIDATION"]].fillna("")
    ws_final[COLS["STATUS"]] = ws_final[COLS["STATUS"]].fillna("NORMAL")
    ws_final["EXTRA_COST"] = ws_final["EXTRA_COST"].fillna(0)
    ws_final["RECEIVED_SHIPPING"] = ws_final["RECEIVED_SHIPPING"].fillna(0)

    print("엑셀 서식 및 디자인 적용 중...")
    wb = load_workbook(EXCEL_PATH, keep_vba=True)
    if TARGET_SHEET_NAME in wb.sheetnames:
        ws_excel = wb[TARGET_SHEET_NAME]
    else:
        ws_excel = wb.worksheets[0]

    ws_excel.protection.sheet = False
    if hasattr(ws_excel.protection, 'disable'):
        ws_excel.protection.disable()

    print(f"▶ [{TARGET_SHEET_NAME}] 기존 데이터 셀 비우기 진행 중 (덮어쓰기 강제 보장)...")
    if ws_excel.max_row >= 2:
        for r in range(2, ws_excel.max_row + 1):
            for c in range(1, ws_excel.max_column + 1):
                ws_excel.cell(row=r, column=c).value = None

    h_map = {str(ws_excel.cell(1, c).value).replace("\n", "").replace("\r", "").strip(): c for c in
             range(1, ws_excel.max_column + 1) if ws_excel.cell(1, c).value}
    v_col = h_map.get(COLS["VALIDATION"])
    s_col = h_map.get(COLS["STATUS"])
    e_col = h_map.get(COLS["EXTRA_COST"])
    m_col = h_map.get(COLS["MAX_BOX_COUNT"])
    cc_col_idx = column_index_from_string('CC')

    ws_excel.cell(row=1, column=cc_col_idx, value="받은\n배송비")
    ws_excel.cell(row=1, column=cc_col_idx).alignment = Alignment(wrap_text=True, horizontal='center',
                                                                  vertical='center')

    da_idx = column_index_from_string('CG')
    db_idx = column_index_from_string('CH')
    ws_excel.cell(row=1, column=da_idx, value="박스타입")
    ws_excel.cell(row=1, column=db_idx, value="운임구분\n(선,착불)")
    ws_excel.cell(row=1, column=da_idx).alignment = Alignment(horizontal='center', vertical='center')
    ws_excel.cell(row=1, column=db_idx).alignment = Alignment(wrap_text=True, horizontal='center', vertical='center')

    col_to_idx = {col_name: i + 1 for i, col_name in enumerate(unique_columns)}

    for idx, row in ws_final.reset_index(drop=True).iterrows():
        excel_row = idx + 2

        for col_name, c_idx in col_to_idx.items():
            ws_excel.cell(excel_row, c_idx).value = row[col_name]

        if v_col:
            ws_excel.cell(excel_row, v_col).value = row[COLS["VALIDATION"]]
        if s_col:
            ws_excel.cell(excel_row, s_col).value = row[COLS["STATUS"]]
        if e_col:
            ws_excel.cell(excel_row, e_col).value = row["EXTRA_COST"]
        if m_col:
            ws_excel.cell(excel_row, m_col).value = row[COLS["MAX_BOX_COUNT"]]
        ws_excel.cell(excel_row, cc_col_idx).value = row["RECEIVED_SHIPPING"]

        p_key_raw = row[COLS["PRODUCT_KEY"]]
        inner_qty_raw = row["INNER_QTY_NUM"]
        ws_excel.cell(excel_row, da_idx).value = get_box_type(p_key_raw, inner_qty_raw)
        ws_excel.cell(excel_row, db_idx).value = ""

    start_col = column_index_from_string('BN')
    end_col = column_index_from_string('CH')
    ce_col_idx = column_index_from_string('CE')

    thin_side = Side(style='thin', color='000000')
    border_style = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    check_fill = PatternFill(start_color='FFEB9C', end_color='FFEB9C', fill_type='solid')
    check_font = Font(color='9C5700', name='맑은 고딕')
    block_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')
    block_font = Font(color='9C0000', name='맑은 고딕')

    center_target_cols = {
        column_index_from_string('BY'), column_index_from_string('BZ'),
        column_index_from_string('CA'), column_index_from_string('CB'),
        column_index_from_string('CC'), column_index_from_string('CD'),
        column_index_from_string('CE'), column_index_from_string('CF'),
        da_idx, db_idx, s_col, e_col
    }

    for r_idx in range(2, ws_excel.max_row + 1):
        status_value = ws_excel.cell(row=r_idx, column=s_col).value if s_col else ""
        for c_idx in range(start_col, end_col + 1):
            cell = ws_excel.cell(row=r_idx, column=c_idx)
            cell.border = border_style

            if c_idx == cc_col_idx or c_idx == ce_col_idx:
                cell.number_format = '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)'

            if c_idx == v_col:
                cell.alignment = Alignment(wrap_text=True, horizontal='left', vertical='center')
            elif c_idx in center_target_cols:
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(vertical='center')

            if status_value == "CHECK":
                cell.fill = check_fill
                cell.font = check_font
            elif status_value == "BLOCK":
                cell.fill = block_fill
                cell.font = block_font
            else:
                cell.font = Font(color='000000', name='맑은 고딕')
                cell.fill = PatternFill(fill_type=None)

    # 실제 데이터 행 이후 CC(받은 배송비)·CE(추가 배송비)에 남은 0 제거
    last_data_row = len(ws_final) + 1
    for r_idx in range(last_data_row + 1, ws_excel.max_row + 1):
        ws_excel.cell(r_idx, cc_col_idx).value = None
        ws_excel.cell(r_idx, ce_col_idx).value = None

    # ── MODE=UPLOAD: 검증 없이 덮어쓰기만 ──────────
    if MODE == "UPLOAD":
        UPLOAD_FILE_NAME = "택배업로드.xlsm"
        UPLOAD_PATH = os.path.join(DESKTOP_PATH, UPLOAD_FILE_NAME)

        if not os.path.exists(UPLOAD_PATH):
            print(f"❌ {UPLOAD_FILE_NAME} 파일이 없습니다.")
            sys.exit(1)

        # EXCEL_PATH = WORK_LIVE 경로를 인자로 받음
        wb_src = load_workbook(EXCEL_PATH, keep_vba=True, data_only=True)
        ws_src = wb_src[TARGET_SHEET_NAME] if TARGET_SHEET_NAME in wb_src.sheetnames else wb_src.worksheets[0]
        s_col_upload = None

        for c in range(1, ws_src.max_column + 1):
            h = str(ws_src.cell(1, c).value or "").replace("\n", "").replace("\r", "").strip()
            if "STATUS" in h or "상태값" in h:
                s_col_upload = c
                break

        wb_upload = load_workbook(UPLOAD_PATH, keep_vba=True)
        ws_upload = wb_upload.worksheets[0]
        ws_upload.protection.sheet = False

        for row in ws_upload.iter_rows(min_row=1, max_row=ws_upload.max_row, min_col=1, max_col=ws_upload.max_column):
            for cell in row:
                cell.value = None

        upload_row_idx = 1
        for c_idx in range(1, ws_src.max_column + 1):
            ws_upload.cell(1, c_idx).value = ws_src.cell(1, c_idx).value

        for r_idx in range(2, ws_src.max_row + 1):
            status_value = ws_src.cell(r_idx, s_col_upload).value if s_col_upload else ""
            if status_value == "BLOCK":
                continue
            upload_row_idx += 1
            for c_idx in range(1, ws_src.max_column + 1):
                ws_upload.cell(upload_row_idx, c_idx).value = ws_src.cell(r_idx, c_idx).value

        ws_upload.protection.sheet = False
        wb_upload.save(UPLOAD_PATH)
        print(f"✅ MODE=UPLOAD 완료 → {UPLOAD_FILE_NAME} 덮어쓰기 성공 (BLOCK 제외)")
        sys.exit(0)

    if MODE == "LIVE":
        UPLOAD_FILE_NAME = "택배업로드.xlsm"
        UPLOAD_PATH = os.path.join(DESKTOP_PATH, UPLOAD_FILE_NAME)

        if os.path.exists(UPLOAD_PATH):
            print(f"▶ {UPLOAD_FILE_NAME} 파일 데이터 덮어쓰기(OVER) 시작...")
            write_log(f"\n▶ [{UPLOAD_FILE_NAME} 덮어쓰기 시작]")

            try:
                wb_upload = openpyxl.load_workbook(UPLOAD_PATH, keep_vba=True)
                ws_upload = wb_upload.worksheets[0]

                ws_upload.protection.sheet = False

                print(f"   - 기존 데이터 영역 초기화 중...")
                for row in ws_upload.iter_rows(min_row=1, max_row=ws_upload.max_row, min_col=1,
                                               max_col=ws_upload.max_column):
                    for cell in row:
                        cell.value = None

                print(f"   - 최신 검증 데이터 복사 중 (★BLOCK 상태 행 제외 완료)...")
                upload_row_idx = 1

                for c_idx in range(1, ws_excel.max_column + 1):
                    val = ws_excel.cell(row=1, column=c_idx).value
                    ws_upload.cell(row=upload_row_idx, column=c_idx, value=val)

                for r_idx in range(2, ws_excel.max_row + 1):
                    status_value = ws_excel.cell(row=r_idx, column=s_col).value if s_col else ""
                    if status_value == "BLOCK":
                        continue

                    upload_row_idx += 1
                    for c_idx in range(1, ws_excel.max_column + 1):
                        val = ws_excel.cell(row=r_idx, column=c_idx).value
                        ws_upload.cell(row=upload_row_idx, column=c_idx, value=val)

                ws_upload.protection.sheet = False
                wb_upload.save(UPLOAD_PATH)
                print(f"✅ {UPLOAD_FILE_NAME} 덮어쓰기 성공!")
                write_log(f"✅ {UPLOAD_FILE_NAME} 덮어쓰기 성공 (BLOCK 제외 필터 작동)")

            except PermissionError:
                print(f"❌ 오류: '{UPLOAD_FILE_NAME}' 파일이 열려 있습니다. 닫고 다시 실행하세요.")
                write_log(f"❌ 오류: {UPLOAD_FILE_NAME} 파일 잠김으로 덮어쓰기 실패")
        else:
            print(f"⚠️ 바탕화면에 '{UPLOAD_FILE_NAME}' 파일이 없어 복사를 건너뜁니다.")

    if MODE == "LIVE" and "WORK_DYNAMIC" in wb.sheetnames:
        print("▶ [클린업] 잔여 임시 WORK_DYNAMIC 시트를 파일에서 안전하게 해제 및 삭제합니다.")
        wb.remove(wb["WORK_DYNAMIC"])
        write_log("🧹 잔여 WORK_DYNAMIC 시트 제거 완료")

    ws_excel.protection.sheet = False
    wb.save(EXCEL_PATH)
    write_log("\n✅ 모든 프로세스가 피드백 로직을 반영하여 에러 없이 완료되었습니다.")
    print(f"✅ {MODE} 파일 수정 규칙 반영 검증 및 서식 적용 성공 (시트 보호 해제 및 완벽한 덮어쓰기 완료)")

except Exception as e:
    write_log("\n" + "!" * 60)
    write_log("🚨 프로그램 실행 중 치명적인 시스템 오류가 발생했습니다.")
    write_log("!" * 60)
    write_log(traceback.format_exc())
    print(f"❌ 오류 발생! 바탕화면의 'python_error.txt'를 확인하세요. 원인: {e}")
    sys.exit(1)