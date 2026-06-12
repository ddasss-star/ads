import xlwings as xw
import pandas as pd

print("🚀 시작")

# =========================
# 엑셀 열기
# =========================
wb = xw.Book(r"C:\Users\Administrator\Desktop\Python\2026-04-07\쇼핑몰별.xlsm")

# =========================
# 시트 선택
# =========================
ws_bm = wb.sheets["데이터"]

# =========================
# 데이터 읽기
# =========================
bm_df = ws_bm.used_range.options(pd.DataFrame).value

print("👉 bm_df 로드 완료")

# =========================
# 🔥 컬럼명 출력
# =========================
print("\n📌 컬럼 리스트:")
for c in bm_df.columns:
    print(f"[{c}]")

# =========================
# 디버그용 전체 출력
# =========================
print("\n📌 전체 컬럼 raw:")
print(bm_df.columns.tolist())