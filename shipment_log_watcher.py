import openpyxl
import os
import sys
import time
import fnmatch
import subprocess
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

# pythonw.exe(콘솔 없음)로 실행되면 stdout/stderr가 None → print에서 크래시.
# devnull로 돌려서 print가 안전하게 무시되도록 한다.
if sys.stdout is None:
    sys.stdout = open(os.devnull, "w", encoding="utf-8")
if sys.stderr is None:
    sys.stderr = open(os.devnull, "w", encoding="utf-8")

DESKTOP       = os.path.join(os.path.expanduser("~"), "Desktop")
DOWNLOAD_PATH = os.path.join(os.path.expanduser("~"), "Downloads")
UPLOAD_PATH   = os.path.join(DESKTOP, "택배업로드.xlsm")
LOG_PATH      = os.path.join(DESKTOP, "SHIPMENT_LOG.xlsx")

COL_GROUP_ID   = 73   # BU
COL_SESSION_ID = 79   # CA
COL_BOX_SEQ    = 76   # BX
COL_MAP_KEY    = 107  # DC

VISIBLE_COLS = {42, 43, 44, 45, 48, 66, 67, 70, 76, 85, 86, 107}
# AP, AQ, AR, AS, AV, BN, BO, BR, BX, CG, CH, DC

CJ_PATTERN = "파일접수 상세내역*.xls*"

def is_duplicate_waybill(cj_file_path):
    if not os.path.exists(LOG_PATH):
        return False

    wb_cj  = openpyxl.load_workbook(cj_file_path, data_only=True)
    ws_cj  = wb_cj.worksheets[0]

    cj_waybills = set()
    for r in range(2, ws_cj.max_row + 1):
        val = ws_cj.cell(r, 8).value
        if val and str(val).strip():
            cj_waybills.add(str(val).strip())

    if not cj_waybills:
        return False

    wb_log = openpyxl.load_workbook(LOG_PATH)
    ws_log = wb_log.active

    waybill_col = None
    for c in range(1, ws_log.max_column + 1):
        header = ws_log.cell(1, c).value
        if header and "운송장번호" in str(header):
            waybill_col = c
            break

    if waybill_col is None:
        return False

    log_waybills = set()
    for r in range(2, ws_log.max_row + 1):
        val = ws_log.cell(r, waybill_col).value
        if val and str(val).strip():
            log_waybills.add(str(val).strip())

    duplicates = cj_waybills & log_waybills
    if duplicates:
        print(f"⚠️  중복 운송장번호 감지 → APPEND 건너뜀")
        print(f"   중복 개수: {len(duplicates)}건")
        print(f"   중복 샘플: {list(duplicates)[:3]}")
        return True

    return False

import glob as _glob

def append_to_delivery_log(cj_file_path):
    """CJ 다운로드 파일 전체를 택배송장내역 파일에 APPEND"""

    # 택배송장내역 파일 자동 탐색 (소프트코딩)
    log_files = _glob.glob(os.path.join(DESKTOP, "*택배송장내역*.xlsm"))
    if not log_files:
        print("⚠️ 택배송장내역 파일을 찾을 수 없습니다.")
        return None

    delivery_log_path = log_files[0]
    print(f"▶ 택배송장내역 파일: {os.path.basename(delivery_log_path)}")

    try:
        # CJ 파일 읽기
        wb_cj  = openpyxl.load_workbook(cj_file_path, data_only=True)
        ws_cj  = wb_cj.worksheets[0]
        cj_max_row = ws_cj.max_row
        cj_max_col = ws_cj.max_column

        if cj_max_row < 2:
            print("⚠️ CJ 파일 데이터 없음")
            return 0

        # 택배송장내역 파일 열기 → "통합" 시트에만 APPEND
        wb_log = openpyxl.load_workbook(delivery_log_path, keep_vba=True)
        if "통합" not in wb_log.sheetnames:
            print("⚠️ '통합' 시트를 찾을 수 없습니다.")
            return None
        ws_log = wb_log["통합"]
        ws_log.protection.sheet = False

        # 마지막 데이터 행 찾기 (APPEND 위치)
        next_row = ws_log.max_row + 1
        # 완전 빈 행이 있을 수 있으므로 역방향으로 실제 마지막 행 탐색
        for r in range(ws_log.max_row, 0, -1):
            if any(ws_log.cell(r, c).value is not None
                   for c in range(1, cj_max_col + 1)):
                next_row = r + 1
                break

        # 2행부터 APPEND (1행=헤더 건너뜀)
        appended = 0
        for r in range(2, cj_max_row + 1):
            row_vals = [ws_cj.cell(r, c).value for c in range(1, cj_max_col + 1)]
            if all(v is None or str(v).strip() == "" for v in row_vals):
                continue
            for c, val in enumerate(row_vals, 1):
                ws_log.cell(next_row, c).value = val
            next_row += 1
            appended += 1

        wb_log.save(delivery_log_path)
        print(f"✅ 택배송장내역 APPEND 완료 → {appended}행 추가")
        return appended

    except PermissionError:
        print(f"❌ 택배송장내역 파일이 열려있습니다. 닫고 다시 시도하세요.")
        return None
    except Exception as e:
        print(f"❌ 택배송장내역 APPEND 오류: {e}")
        return None


def build_map_key_and_append(cj_file_path):
    print("▶ MAP_KEY 생성 및 SHIPMENT_LOG APPEND 시작...")

    if is_duplicate_waybill(cj_file_path):
        return

    try:
        wb_src   = openpyxl.load_workbook(UPLOAD_PATH, keep_vba=True, data_only=True)
        ws_src   = wb_src.worksheets[0]
        last_row = ws_src.max_row

        ws_src.cell(1, COL_MAP_KEY).value = "MAP_KEY"

        for r in range(2, last_row + 1):
            group_id   = ws_src.cell(r, COL_GROUP_ID).value
            session_id = ws_src.cell(r, COL_SESSION_ID).value
            box_seq    = ws_src.cell(r, COL_BOX_SEQ).value

            if not group_id or not session_id or not box_seq:
                continue

            ws_src.cell(r, COL_MAP_KEY).value = (
                f"{group_id}_{session_id}_{box_seq}"
            )

        wb_src.save(UPLOAD_PATH)
        print("✅ MAP_KEY DC열 기록 완료")

    except PermissionError:
        print("❌ 택배업로드.xlsm 파일이 열려있습니다. 닫고 다시 시도하세요.")
        return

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

    for c in range(1, 108):
        col_letter = openpyxl.utils.get_column_letter(c)
        ws_log.column_dimensions[col_letter].hidden = (
            c not in VISIBLE_COLS
        )

    wb_log.save(LOG_PATH)
    print(f"✅ SHIPMENT_LOG APPEND 완료 → {appended}행 추가")

# ── 스마트스토어 다운로드 핸들러 ─────────────────
SS_PATTERN = "스마트스토어*선택주문발주발송관리*.xls*"

class SmartStoreDownloadHandler(FileSystemEventHandler):

    def on_moved(self, event):
        if event.is_directory:
            return

        src_name  = os.path.basename(event.src_path)
        dest_name = os.path.basename(event.dest_path)

        if not src_name.endswith(".crdownload"):
            return

        if fnmatch.fnmatch(dest_name, SS_PATTERN):
            print(f"\n🔔 [스마트스토어 다운로드완료] 감지: {dest_name}")
            time.sleep(1)

            import tkinter as tk
            from tkinter import messagebox

            root = tk.Tk()
            root.withdraw()  # 메인창 숨김
            root.attributes("-topmost", True)

            answer = messagebox.askyesno(
                "데이터 불러오기",
                "데이터를 불러올까요?",
            )
            root.destroy()

            if answer:
                print("▶ Run_All_Channels_Process 실행 중...")

                # 쇼핑몰별 마스터 파일 자동 탐색
                master_files = _glob.glob(
                    os.path.join(DESKTOP, "*쇼핑몰별*.xlsm")
                )
                if not master_files:
                    print("❌ 쇼핑몰별 마스터 파일을 찾을 수 없습니다.")
                    return

                # 바탕화면의 최신 쇼핑몰별 파일 선택 (이름순 X)
                master_path = max(master_files, key=os.path.getmtime)

                # VBA 매크로 호출 (이미 열려있으면 GetObject, 없으면 새로 열기)
                # 실패하면 조용히 끝나지 않고 반드시 안내 팝업을 띄운다.
                master_base = os.path.basename(master_path)
                here = os.path.dirname(os.path.abspath(__file__))
                arrange_ps = os.path.join(here, "arrange_excel_windows.ps1")
                loading_ps = os.path.join(here, "loading_window.ps1")
                flag_path = os.path.join(os.environ.get("TEMP", here), "worklive_done.flag")
                vbs = (
                    f'Set xl = Nothing\n'
                    f'Set wb = Nothing\n'
                    f'Set wbTarget = Nothing\n'
                    f'\n'
                    f'On Error Resume Next\n'
                    f'Set xl = GetObject(, "Excel.Application")\n'
                    f'On Error GoTo 0\n'
                    f'\n'
                    f'If xl Is Nothing Then\n'
                    f'    Set xl = CreateObject("Excel.Application")\n'
                    f'End If\n'
                    f'xl.Visible = False\n'
                    f'\n'
                    f'On Error Resume Next\n'
                    f'For Each wb In xl.Workbooks\n'
                    f'    If InStr(LCase(wb.FullName), LCase("{master_base}")) > 0 Then\n'
                    f'        Set wbTarget = wb\n'
                    f'        Exit For\n'
                    f'    End If\n'
                    f'Next\n'
                    f'On Error GoTo 0\n'
                    f'\n'
                    f'If wbTarget Is Nothing Then\n'
                    f'    On Error Resume Next\n'
                    f'    Set wbTarget = xl.Workbooks.Open("{master_path}")\n'
                    f'    On Error GoTo 0\n'
                    f'End If\n'
                    f'\n'
                    f'If wbTarget Is Nothing Then\n'
                    f'    MsgBox "쇼핑몰별 파일을 열 수 없습니다." & vbCrLf & '
                    f'"{master_base}", vbCritical, "주문 불러오기 실패"\n'
                    f'    CreateObject("Scripting.FileSystemObject").CreateTextFile("{flag_path}", True).Close\n'
                    f'    WScript.Quit\n'
                    f'End If\n'
                    f'\n'
                    f'wbTarget.Activate\n'
                    f'On Error Resume Next\n'
                    f'Err.Clear\n'
                    f'xl.Run "Run_All_Channels_Process"\n'
                    f'If Err.Number <> 0 Then\n'
                    f'    MsgBox "주문 불러오기 매크로 실행에 실패했습니다 (오류 " & Err.Number & ")." & vbCrLf & '
                    f'Err.Description & vbCrLf & vbCrLf & '
                    f'"Excel을 완전히 종료한 뒤 쇼핑몰별 파일을 다시 열고 다시 시도해 주세요.", '
                    f'vbCritical, "주문 불러오기 실패"\n'
                    f'End If\n'
                    f'On Error GoTo 0\n'
                    f'xl.Visible = True\n'
                    f'CreateObject("WScript.Shell").Run "powershell -NoProfile -ExecutionPolicy Bypass -File ""{arrange_ps}""", 0, False\n'
                    f'CreateObject("Scripting.FileSystemObject").CreateTextFile("{flag_path}", True).Close\n'
                )

                # 한글 메시지가 깨지지 않도록 UTF-16(BOM)으로 저장 → cscript가 유니코드로 인식
                vbs_path = os.path.join(DESKTOP, "_run_macro.vbs")
                with open(vbs_path, "w", encoding="utf-16") as f:
                    f.write(vbs)

                # 로딩 창 표시 (매크로 끝나면 flag 생성 → 자동 닫힘)
                try:
                    if os.path.exists(flag_path):
                        os.remove(flag_path)
                except Exception:
                    pass
                subprocess.Popen(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                                  "-File", loading_ps, "-FlagPath", flag_path],
                                 creationflags=subprocess.CREATE_NO_WINDOW)

                subprocess.Popen(["cscript", "//NoLogo", vbs_path],
                                 creationflags=subprocess.CREATE_NO_WINDOW)
            else:
                print("⚠️ 신규 주문 가져오기 취소됨")

# ── 파일 감시 핸들러 ──────────────────────────────
class CJDownloadHandler(FileSystemEventHandler):

    def on_moved(self, event):
        if event.is_directory:
            return

        src_name  = os.path.basename(event.src_path)
        dest_name = os.path.basename(event.dest_path)

        # .crdownload → 실제파일 (Chrome 다운로드 완료) 만 허용
        if not src_name.endswith(".crdownload"):
            return
        if fnmatch.fnmatch(dest_name, CJ_PATTERN):
            print(f"\n🔔 [다운로드완료] 감지: {dest_name}")
            time.sleep(1)
            appended = append_to_delivery_log(cj_file_path=event.dest_path)  # 택배송장내역 APPEND

            # 택배송장내역 연동 결과 팝업
            import tkinter as tk
            from tkinter import messagebox

            root = tk.Tk()
            root.withdraw()  # 메인창 숨김
            root.attributes("-topmost", True)

            if appended:
                messagebox.showinfo(
                    "택배송장내역 연동",
                    "파일접수 상세내역 다운로드 감지!\n택배 송장 내역에 연동 됐습니다.",
                )
            else:
                messagebox.showwarning(
                    "택배송장내역 연동",
                    "파일접수 상세내역을 감지했지만\n택배 송장 내역 연동에 실패했습니다.",
                )
            root.destroy()

            build_map_key_and_append(cj_file_path=event.dest_path)  # SHIPMENT_LOG + 송장매핑

            # 일괄발송(송장 매핑 + 발송처리) 자동 실행 — 새 세션만 대상
            map_script = os.path.join(os.path.dirname(os.path.abspath(__file__)), "map_waybill.py")
            if os.path.exists(map_script):
                py_exe = sys.executable
                if py_exe.lower().endswith("pythonw.exe"):
                    cand = py_exe[:-len("pythonw.exe")] + "python.exe"
                    if os.path.exists(cand):
                        py_exe = cand
                subprocess.Popen([py_exe, "-X", "utf8", map_script],
                                 creationflags=subprocess.CREATE_NO_WINDOW)
                print("▶ 일괄발송(map_waybill) 자동 실행")


# ── 메인 실행 ─────────────────────────────────────
if __name__ == "__main__":
    print(f"👀 Downloads 폴더 감시 시작...")
    print(f"   CJ 패턴:           {CJ_PATTERN}")
    print(f"   스마트스토어 패턴:  {SS_PATTERN}")
    print(f"   감시 경로:          {DOWNLOAD_PATH}\n")

    observer = Observer()

    # CJ 다운로드 감지
    observer.schedule(CJDownloadHandler(),
                      DOWNLOAD_PATH, recursive=False)

    # 스마트스토어 다운로드 감지
    observer.schedule(SmartStoreDownloadHandler(),
                      DOWNLOAD_PATH, recursive=False)

    observer.start()

    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        observer.stop()
        print("\n🛑 감시 종료")

    observer.join()