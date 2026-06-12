import openpyxl
import os

DESKTOP     = os.path.join(os.path.expanduser("~"), "Desktop")
UPLOAD_PATH = os.path.join(DESKTOP, "택배업로드--BUILD.xlsm")
LOG_PATH    = os.path.join(DESKTOP, "SHIPMENT_LOG.xlsx")

COL_GROUP_ID   = 73   # BU
COL_SESSION_ID = 79   # CA
COL_BOX_SEQ    = 76   # BX
COL_MAP_KEY    = 107  # DC

# 보여야 할 열 (나머지는 숨김)
VISIBLE_COLS = {42, 43, 44, 45, 48, 66, 67, 70, 76, 105, 106, 107}
# AP, AQ, AR, AS, AV, BN, BO, BR, BX, DA, DB, DC

def append_to_log():

    # ── 1. 택배업로드.xlsm 읽기 ──────────────────
    wb_src = openpyxl.load_workbook(UPLOAD_PATH, keep_vba=True, data_only=True)
    ws_src = wb_src.worksheets[0]
    last_row = ws_src.max_row

    # ── 2. DC열 MAP_KEY 생성 ─────────────────────
    ws_src.cell(1, COL_MAP_KEY).value = "MAP_KEY"

    for r in range(2, last_row + 1):
        group_id = ws_src.cell(r, COL_GROUP_ID).value
        session_id = ws_src.cell(r, COL_SESSION_ID).value
        box_seq = ws_src.cell(r, COL_BOX_SEQ).value

        # 3개 중 하나라도 비어있으면 MAP_KEY 생성 안 함
        if not group_id or not session_id or not box_seq:
            continue

        ws_src.cell(r, COL_MAP_KEY).value = (
            f"{group_id}_{session_id}_{box_seq}"
        )

    wb_src.save(UPLOAD_PATH)
    print(f"✅ MAP_KEY DC열 기록 완료")

    # ── 3. SHIPMENT_LOG.xlsx APPEND (A~DC 전체) ──
    wb_src2 = openpyxl.load_workbook(UPLOAD_PATH, keep_vba=True, data_only=True)
    ws_src2 = wb_src2.worksheets[0]

    if os.path.exists(LOG_PATH):
        wb_log        = openpyxl.load_workbook(LOG_PATH)
        ws_log        = wb_log.active
        next_row      = ws_log.max_row + 1
        start_src_row = 2
    else:
        wb_log        = openpyxl.Workbook()
        ws_log        = wb_log.active
        ws_log.title  = "LOG"
        next_row      = 1
        start_src_row = 1

    appended = 0
    for r in range(start_src_row, ws_src2.max_row + 1):
        row_vals = [ws_src2.cell(r, c).value for c in range(1, 108)]
        if all(v is None or str(v).strip() == "" for v in row_vals):
            continue
        for c, val in enumerate(row_vals, 1):
            ws_log.cell(next_row, c).value = val
        next_row += 1
        appended += 1

    # ── 4. 열 숨기기 (VISIBLE_COLS 제외 전체) ────
    for c in range(1, 108):
        col_letter = openpyxl.utils.get_column_letter(c)
        if c in VISIBLE_COLS:
            ws_log.column_dimensions[col_letter].hidden = False
        else:
            ws_log.column_dimensions[col_letter].hidden = True

    wb_log.save(LOG_PATH)
    print(f"✅ SHIPMENT_LOG.xlsx APPEND 완료 → {appended}행 추가")
    print(f"   열 숨기기 적용: AP,AQ,AR,AS,AV,BN,BO,BR,BX,DA,DB,DC 만 표시")

if __name__ == "__main__":
    append_to_log()