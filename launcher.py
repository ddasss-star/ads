import customtkinter as ctk
from tkinter import messagebox
import subprocess
import os
import glob
import webbrowser
import threading

ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

DESKTOP  = os.path.join(os.path.expanduser("~"), "Desktop")
DOWNLOAD = os.path.join(os.path.expanduser("~"), "Downloads")


# ── 경로 탐색 ─────────────────────────────────────
def find_python():
    candidates = [
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Python"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "Python"),
        os.path.join(os.environ.get("APPDATA", ""), "Python"),
        "C:\\Python",
        "C:\\Program Files\\Python",
        "C:\\Program Files (x86)\\Python",
    ]
    for base in candidates:
        if os.path.isdir(base):
            for sub in os.listdir(base):
                exe = os.path.join(base, sub, "python.exe")
                if os.path.isfile(exe):
                    return exe
            exe = os.path.join(base, "python.exe")
            if os.path.isfile(exe):
                return exe
    return None


def find_script(name):
    bases = [
        os.path.join(os.environ.get("USERPROFILE", ""), "PycharmProjects"),
        os.path.join(os.environ.get("USERPROFILE", ""), "PyCharmMiscProject"),
    ]
    for base in bases:
        if not os.path.isdir(base):
            continue
        p = os.path.join(base, name)
        if os.path.isfile(p):
            return p
        for sub in os.listdir(base):
            p = os.path.join(base, sub, name)
            if os.path.isfile(p):
                return p
    return None


PYTHON_PATH  = find_python()
MAP_SCRIPT   = find_script("map_waybill.py")
SEND_SCRIPT  = find_script("send_process.py")
LIVE_SCRIPT  = find_script("20260529-2319.py")
CJ_FOCUS_PS1 = find_script("cj_focus.ps1")


# ── 단계 자동 감지 ────────────────────────────────
def detect_phase():
    live_exists   = bool(glob.glob(os.path.join(DESKTOP, "*LIVE*.xlsm")))
    upload_exists = os.path.exists(os.path.join(DESKTOP, "택배업로드.xlsm"))
    cj_exists     = bool(glob.glob(os.path.join(DOWNLOAD, "파일접수 상세내역*.xls*")))
    log_exists    = os.path.exists(os.path.join(DESKTOP, "SHIPMENT_LOG.xlsx"))

    if not live_exists:
        return 1, "스마트스토어 발주파일을 다운로드하세요"
    elif not upload_exists:
        return 2, "재검증 후 택배업로드를 반영하세요"
    elif not cj_exists:
        return 3, "CJ 사이트에서 송장 출력 후\n파일을 다운로드하세요"
    elif not log_exists:
        return 4, "CJ 파일 감지 대기 중..."
    else:
        return 5, "송장 매핑 후 발송 처리하세요"


PHASE_ICONS = {1: "📥", 2: "✅", 3: "🚚", 4: "⏳", 5: "🚀"}


# ── 버튼 액션 ─────────────────────────────────────
def run_all_channels():
    master = glob.glob(os.path.join(DESKTOP, "*쇼핑몰별*.xlsm"))
    if not master:
        messagebox.showerror("오류", "쇼핑몰별 마스터 파일을 찾을 수 없습니다.")
        return
    # 바탕화면의 최신 쇼핑몰별 파일 선택 (이름순 X)
    master_path = max(master, key=os.path.getmtime)
    base = os.path.basename(master_path)
    here = os.path.dirname(os.path.abspath(__file__))
    arrange_ps = os.path.join(here, "arrange_excel_windows.ps1")
    loading_ps = os.path.join(here, "loading_window.ps1")
    flag_path = os.path.join(os.environ.get("TEMP", here), "worklive_done.flag")

    vbs = (
        'On Error Resume Next\n'
        'Set xl = GetObject(, "Excel.Application")\n'
        'On Error GoTo 0\n'
        'If xl Is Nothing Then\n'
        '    Set xl = CreateObject("Excel.Application")\n'
        'End If\n'
        'xl.Visible = False\n'
        'Dim wbTarget\n'
        'On Error Resume Next\n'
        'For Each wb In xl.Workbooks\n'
        f'    If InStr(LCase(wb.FullName), LCase("{base}")) > 0 Then\n'
        '        Set wbTarget = wb\n'
        '        Exit For\n'
        '    End If\n'
        'Next\n'
        'On Error GoTo 0\n'
        'If wbTarget Is Nothing Then\n'
        '    On Error Resume Next\n'
        f'    Set wbTarget = xl.Workbooks.Open("{master_path}")\n'
        '    On Error GoTo 0\n'
        'End If\n'
        'If wbTarget Is Nothing Then\n'
        '    MsgBox "쇼핑몰별 파일을 열 수 없습니다." & vbCrLf & '
        f'"{base}", vbCritical, "주문 불러오기 실패"\n'
        f'    CreateObject("Scripting.FileSystemObject").CreateTextFile("{flag_path}", True).Close\n'
        '    WScript.Quit\n'
        'End If\n'
        'wbTarget.Activate\n'
        'On Error Resume Next\n'
        'Err.Clear\n'
        'xl.Run "Run_All_Channels_Process"\n'
        'If Err.Number <> 0 Then\n'
        '    MsgBox "주문 불러오기 매크로 실행에 실패했습니다 (오류 " & Err.Number & ")." & vbCrLf & '
        'Err.Description & vbCrLf & vbCrLf & '
        '"Excel을 완전히 종료한 뒤 쇼핑몰별 파일을 다시 열고 다시 시도해 주세요.", '
        'vbCritical, "주문 불러오기 실패"\n'
        'End If\n'
        'On Error GoTo 0\n'
        'xl.Visible = True\n'
        f'CreateObject("WScript.Shell").Run "powershell -NoProfile -ExecutionPolicy Bypass -File ""{arrange_ps}""", 0, False\n'
        f'CreateObject("Scripting.FileSystemObject").CreateTextFile("{flag_path}", True).Close\n'
    )
    # 한글 메시지가 깨지지 않도록 UTF-16(BOM)으로 저장 → cscript가 유니코드로 인식
    vbs_path = os.path.join(DESKTOP, "_run_all_channels.vbs")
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


def run_send_process():
    if not PYTHON_PATH or not SEND_SCRIPT:
        messagebox.showerror("오류", "send_process.py 를 찾을 수 없습니다.")
        return
    subprocess.Popen([PYTHON_PATH, "-X", "utf8", SEND_SCRIPT],
                     creationflags=subprocess.CREATE_NO_WINDOW)


def run_cj_open():
    threading.Thread(target=_run_cj_open_worker, daemon=True).start()


def _run_cj_open_worker():
    url = "https://loisparcelp.cjlogistics.com/index.do"
    if CJ_FOCUS_PS1:
        try:
            result = subprocess.run(
                ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass",
                 "-File", CJ_FOCUS_PS1],
                capture_output=True, text=True, timeout=15
            )
            if "OK" in (result.stdout or ""):
                return
        except Exception:
            pass
    try:
        subprocess.Popen(["chrome.exe", "--new-tab", url])
    except FileNotFoundError:
        webbrowser.open(url)


def run_map_waybill():
    if not PYTHON_PATH or not MAP_SCRIPT:
        messagebox.showerror("오류", "map_waybill.py 를 찾을 수 없습니다.")
        return
    subprocess.Popen([PYTHON_PATH, "-X", "utf8", MAP_SCRIPT],
                     creationflags=subprocess.CREATE_NO_WINDOW)


def run_revalidation():
    live_files = glob.glob(os.path.join(DESKTOP, "*LIVE*.xlsm"))
    if not live_files:
        messagebox.showerror("오류", "WORK_LIVE 파일을 찾을 수 없습니다.")
        return
    if not PYTHON_PATH or not LIVE_SCRIPT:
        messagebox.showerror("오류", "20260529-2319.py 를 찾을 수 없습니다.")
        return
    subprocess.Popen([PYTHON_PATH, "-X", "utf8", LIVE_SCRIPT,
                      live_files[0], "LIVE"],
                     creationflags=subprocess.CREATE_NO_WINDOW)


def open_shipment_log():
    log_path = os.path.join(DESKTOP, "SHIPMENT_LOG.xlsx")
    if not os.path.isfile(log_path):
        messagebox.showerror("오류", "SHIPMENT_LOG.xlsx 를 찾을 수 없습니다.")
        return
    os.startfile(log_path)


def refresh_phase():
    phase, msg = detect_phase()
    icon = PHASE_ICONS.get(phase, "")
    phase_label.configure(text=f"PHASE {phase}  {icon}")
    guide_label.configure(text=msg)
    for i, btn in enumerate(buttons):
        if i + 1 == phase:
            btn.configure(fg_color="#1a73e8", text_color="white",
                          hover_color="#1558b0")
        else:
            btn.configure(fg_color="#f0f4ff", text_color="#333333",
                          hover_color="#dce8ff")


# ── UI ───────────────────────────────────────────
app = ctk.CTk()
app.title("물류 자동화")
app.geometry("300x520")
app.resizable(False, False)
app.configure(fg_color="white")

# 헤더
header = ctk.CTkFrame(app, fg_color="#1a73e8", corner_radius=0, height=65)
header.pack(fill="x")
header.pack_propagate(False)
ctk.CTkLabel(
    header,
    text="📦  물류 자동화",
    font=("맑은 고딕", 17, "bold"),
    text_color="white"
).place(relx=0.5, rely=0.5, anchor="center")

# 단계 안내 패널
guide_frame = ctk.CTkFrame(app, fg_color="#f0f4ff", corner_radius=10)
guide_frame.pack(fill="x", padx=15, pady=(12, 5))

ctk.CTkLabel(
    guide_frame,
    text="지금 할 일",
    font=("맑은 고딕", 12),
    text_color="#888888"
).pack(anchor="w", padx=12, pady=(8, 0))

phase_label = ctk.CTkLabel(
    guide_frame,
    text="1단계  📥",
    font=("맑은 고딕", 16, "bold"),
    text_color="#1a73e8"
)
phase_label.pack(anchor="w", padx=12)

guide_label = ctk.CTkLabel(
    guide_frame,
    text="",
    font=("맑은 고딕", 14),
    text_color="#444444",
    justify="left"
)
guide_label.pack(anchor="w", padx=12, pady=(2, 10))

# 구분선
ctk.CTkFrame(app, fg_color="#eeeeee", height=1).pack(fill="x", padx=15, pady=6)

# 버튼 목록
BTN_DATA = [
    ("🏭   새 주문 불러오기",      run_all_channels),
    ("📤   주문 발송 처리",           run_send_process),
    ("🌐   CJ대한통운 사이트 이동",      run_cj_open),
    ("🔗   운송장번호 연동",           run_map_waybill),
    ("🔄   재검증",              run_revalidation),
]

buttons = []
for label, cmd in BTN_DATA:
    btn = ctk.CTkButton(
        app,
        text=label,
        font=("맑은 고딕", 14),
        fg_color="#f0f4ff",
        text_color="#333333",
        hover_color="#dce8ff",
        corner_radius=8,
        height=44,
        anchor="w",
        command=cmd
    )
    btn.pack(fill="x", padx=15, pady=3)
    buttons.append(btn)

# 새로고침
ctk.CTkButton(
    app,
    text="🔁   새로고침",
    font=("맑은 고딕", 12),
    fg_color="white",
    text_color="#888888",
    hover_color="#f5f5f5",
    border_width=1,
    border_color="#dddddd",
    corner_radius=8,
    height=32,
    command=refresh_phase
).pack(fill="x", padx=15, pady=(6, 15))

# 초기 단계 감지
refresh_phase()
app.mainloop()