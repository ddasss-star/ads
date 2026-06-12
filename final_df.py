import xlwings as xw
import pandas as pd
from collections import defaultdict

print("🚀 시작")

# =========================
# 엑셀 열기
# =========================
wb = xw.Book(r"C:\Users\Administrator\Desktop\Python\2026-04-07\쇼핑몰별.xlsm")

ws = wb.sheets["네이버 스마트스토어"]
ws_bm = wb.sheets["데이터"]

# =========================
# 데이터 읽기
# =========================
df = ws.range("B1").options(pd.DataFrame, expand='table').value
bm_df = ws_bm.range("A1").options(pd.DataFrame, expand='table').value

print("👉 데이터 로드 완료")

# =========================
# COL_MAP (그대로 사용)
# =========================
COL_MAP = {
    "수취인명": "수취인명",
    "수취인\n연락처1": "수취인\n연락처1",
    "기본\n배송지": "기본\n배송지",
    "상세\n배송지": "상세\n배송지",
    "상품번호": "상품번호",
    "수량": "수량"
}

# =========================
# 주소 생성
# =========================
df["주소"] = df["기본\n배송지"].fillna('') + " " + df["상세\n배송지"].fillna('')

# =========================
# 그룹 생성
# =========================
df["group_id"] = df.groupby(
    ["수취인명", "수취인\n연락처1", "주소"]
).ngroup()

# =========================
# 🔥 매핑키 생성 (주문쪽만)
# =========================
df["매핑키"] = (
    df["상품번호"].astype(str)
    + df["옵션정보(내품명)"].astype(str)
)

# =========================
# 🔥 BM MAP (A열 = 매핑키)
# =========================
bm_map = dict(zip(
    bm_df.iloc[:, 0],   # A열 (매핑키)
    bm_df["한도수량"]
))

# =========================
# 집계 (매핑키 기준)
# =========================
agg = df.groupby(
    ["group_id", "매핑키"],
    as_index=False
)["수량"].sum()

# =========================
# 분할 함수
# =========================
def split(qty, bm):
    res = []
    while qty > 0:
        if qty >= bm:
            res.append(bm)
            qty -= bm
        else:
            res.append(qty)
            qty = 0
    return res

# =========================
# 박스 분할
# =========================
rows = []

for _, r in agg.iterrows():
    bm = bm_map.get(r["매핑키"])

    if bm is None or pd.isna(bm):
        raise Exception(f"❌ BM 없음 → {r['매핑키']}")

    for q in split(int(r["수량"]), int(bm)):
        rows.append({
            "group_id": r["group_id"],
            "매핑키": r["매핑키"],
            "수량": q
        })

box_df = pd.DataFrame(rows)

# =========================
# 박스 패킹
# =========================
from collections import defaultdict

final = []

for gid, gdf in box_df.groupby("group_id"):
    boxes = []

    for _, r in gdf.iterrows():
        key = r["매핑키"]
        q = r["수량"]

        placed = False

        for b in boxes:
            if b.get(key, 0) + q <= bm_map[key]:
                b[key] += q
                placed = True
                break

        if not placed:
            new = defaultdict(int)
            new[key] = q
            boxes.append(new)

    for i, b in enumerate(boxes, 1):
        for key, q in b.items():
            final.append({
                "group_id": gid,
                "box_id": f"{gid}_{i}",
                "매핑키": key,
                "수량": q
            })

final_df = pd.DataFrame(final)

# =========================
# 결과 확인
# =========================
print("✅ final_df 생성 완료")
print(final_df.head())