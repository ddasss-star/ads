import os
import glob
import tkinter as tk
from tkinter import messagebox
import openpyxl
import xlrd
import xlwt
from xlutils.copy import copy as xl_copy

DESKTOP      = os.path.join(os.path.expanduser("~"), "Desktop")
MASTER_SHEET = "네이버 스마트스토어"

MASTER_COL_ORDER   = 2  # B열 주문번호
MASTER_COL_WAYBILL = 7  # G열 운송장번호

SEND_PATTERN = "스마트스토어택배송장 일괄발송*.xls*"


def find_master():
    files = glob.glob(os.path.join(DESKTOP, "*쇼핑몰별*.xlsm"))
    # 바탕화면의 최신 쇼핑몰별 파일 선택 (이름순 X)
    return max(files, key=os.path.getmtime) if files else None


# ── 팝업 확인 ─────────────────────────────────────
root = tk.Tk()
root.title("발송 처리 확인")
root.geometry("350x210")
root.resizable(False, False)
root.lift()
root.attributes("-topmost", True)

result = {"confirmed": False}
var1 = tk.BooleanVar()
var2 = tk.BooleanVar()
var3 = tk.BooleanVar()

tk.Label(root, text="발송 처리 하시겠습니까?",
         font=("맑은 고딕", 12, "bold")).pack(pady=10)
tk.Checkbutton(root, text="품절 상품 없음",
               variable=var1, font=("맑은 고딕", 10)).pack(anchor="w", padx=30)
tk.Checkbutton(root, text="발송 못한 송장 없음",
               variable=var2, font=("맑은 고딕", 10)).pack(anchor="w", padx=30)
tk.Checkbutton(root, text="방문수령/퀵서비스 없음",
               variable=var3, font=("맑은 고딕", 10)).pack(anchor="w", padx=30)

def on_confirm():
    if not (var1.get() and var2.get() and var3.get()):
        messagebox.showwarning("확인 필요", "3가지 항목을 모두 체크해주세요.")
        return
    result["confirmed"] = True
    root.destroy()

def on_cancel():
    root.destroy()

btn_frame = tk.Frame(root)
btn_frame.pack(pady=15)
tk.Button(btn_frame, text="확인", width=10,
          command=on_confirm).pack(side="left", padx=5)
tk.Button(btn_frame, text="취소", width=10,
          command=on_cancel).pack(side="left", padx=5)

root.mainloop()

if not result["confirmed"]:
    print("⚠️ 발송 처리 취소됨")
    exit(0)

# ── 마스터 파일 탐색 ──────────────────────────────
master_path = find_master()
if not master_path:
    messagebox.showerror("오류", "쇼핑몰별 마스터 파일을 찾을 수 없습니다.")
    exit(1)

print(f"▶ 마스터 파일: {os.path.basename(master_path)}")

# ── 일괄발송 파일 탐색 ────────────────────────────
send_files = glob.glob(os.path.join(DESKTOP, SEND_PATTERN))
if not send_files:
    messagebox.showerror("오류", "일괄발송 파일을 찾을 수 없습니다.\n바탕화면에 파일이 있는지 확인하세요.")
    exit(1)

send_path = send_files[0]
print(f"▶ 일괄발송 파일: {os.path.basename(send_path)}")

# ── 마스터 파일 읽기 ──────────────────────────────
wb_master = openpyxl.load_workbook(master_path, keep_vba=True, data_only=True)
ws_master = wb_master[MASTER_SHEET]

# ── WORK_LIVE에서 현재(최신) 세션 주문번호 수집 ──
LIVE_COL_ORDER   = 2   # B열 상품주문번호
LIVE_COL_SESSION = 79  # CA열 SESSION_ID
current_session_orders = set()
live_files = glob.glob(os.path.join(DESKTOP, "*LIVE*.xlsm"))
if live_files:
    wb_live = openpyxl.load_workbook(live_files[0], data_only=True, keep_vba=True)
    ws_live = None
    for sh in wb_live.sheetnames:
        if "LIVE" in sh.upper():
            ws_live = wb_live[sh]
            break
    if ws_live is None:
        ws_live = wb_live.worksheets[0]
    latest_sid = None
    for r in range(2, ws_live.max_row + 1):
        sid = ws_live.cell(r, LIVE_COL_SESSION).value
        if sid is not None and str(sid).strip() != "":
            latest_sid = str(sid).strip()
    for r in range(2, ws_live.max_row + 1):
        sid = ws_live.cell(r, LIVE_COL_SESSION).value
        if latest_sid is not None and str(sid).strip() != latest_sid:
            continue
        o = ws_live.cell(r, LIVE_COL_ORDER).value
        if o is not None and str(o).strip() != "":
            current_session_orders.add(str(o).strip())
    print(f"▶ 현재 세션 주문 수: {len(current_session_orders)} (세션 {latest_sid})")

# ── 일괄발송 파일 쓰기 (.xls 형식) ───────────────
try:
    rb      = xlrd.open_workbook(send_path, formatting_info=True)
    wb_send = xl_copy(rb)
    ws_send = wb_send.get_sheet(0)
except Exception as e:
    messagebox.showerror("오류", f"일괄발송 파일 열기 실패:\n{e}")
    exit(1)

written = 0
send_row = 1  # 0-based, 1행부터 (0행=헤더)

for r in range(2, ws_master.max_row + 1):
    order_no = ws_master.cell(r, MASTER_COL_ORDER).value
    waybill  = ws_master.cell(r, MASTER_COL_WAYBILL).value

    if not order_no or not waybill:
        continue

    # 새 세션 주문만 발송 (WORK_LIVE 현재 세션 기준)
    if current_session_orders and str(order_no).strip() not in current_session_orders:
        continue

    # "-" 제거 + 여러 송장이면 첫 번째만
    waybill_str = str(waybill).strip().replace("-", "")
    if "\n" in waybill_str:
        waybill_str = waybill_str.split("\n")[0].strip()

    if not waybill_str:
        continue

    ws_send.write(send_row, 0, str(order_no).strip())  # A열 주문번호
    ws_send.write(send_row, 1, "택배,등기,소포")         # B열 배송방법
    ws_send.write(send_row, 2, "CJ대한통운")             # C열 택배사
    ws_send.write(send_row, 3, waybill_str)             # D열 운송장번호
    ws_send.write(send_row, 4, "")                       # E열 비움
    send_row += 1
    written  += 1

# 기존(이전 세션) 잔여 행 비우기 — 새로 붙여넣은 것만 남김
old_nrows = rb.sheet_by_index(0).nrows
for r in range(send_row, old_nrows):
    for c in range(5):  # A~E
        ws_send.write(r, c, "")

wb_send.save(send_path)

print(f"✅ 일괄발송 파일 저장 완료 → {written}행")

# 완료 → CMD(콘솔) 창 닫고 안내 팝업
try:
    import ctypes
    _hwnd = ctypes.windll.kernel32.GetConsoleWindow()
    if _hwnd:
        ctypes.windll.user32.ShowWindow(_hwnd, 0)  # SW_HIDE
except Exception:
    pass

messagebox.showinfo("완료", f"발송 처리 완료! (총 {written}건)\n\n스마트스토어에 업로드 해주세요.")