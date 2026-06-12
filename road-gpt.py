import os
import glob
import time
import xlwings as xw

# -----------------------------
# 설정
# -----------------------------
DEST_PATH = r"C:\Users\Administrator\Desktop\Python\2026-04-07\쇼핑몰별.xlsm"
SRC_FOLDER = r"C:\Users\Administrator\Downloads"
PASSWORD = "aaaa"

def get_latest_file(folder):
    files = glob.glob(os.path.join(folder, "스마트스토어*선택주문발주발송관리*.xls*"))
    if not files:
        return None
    return max(files, key=os.path.getmtime)

def run():
    app = xw.App(visible=True)
    app.display_alerts = False
    app.screen_updating = True

    try:
        # 최신 파일 찾기
        latest_file = get_latest_file(SRC_FOLDER)
        if not latest_file:
            raise Exception("다운로드 폴더에 스마트스토어_선택주문발송관리 파일이 없습니다.")

        # 대상 워크북 열기
        wb_dest = app.books.open(DEST_PATH)
        ws_dest = wb_dest.sheets["네이버 스마트스토어"]

        # 소스 파일 열기
        wb_src = app.books.open(latest_file, password=PASSWORD)
        ws_src = wb_src.sheets[0]  # 첫 시트

        # -----------------------------
        # 붙여넣을 범위
        # -----------------------------
        last_src = ws_src.range("B" + str(ws_src.cells.last_cell.row)).end("up").row
        last_dest = ws_dest.range("B" + str(ws_dest.cells.last_cell.row)).end("up").row
        paste_start = last_dest + 1

        # -----------------------------
        # A~BL 붙여넣기 (행 단위, 열 고정)
        # -----------------------------
        data = ws_src.range(f"A3:BL{last_src}").value
        ws_dest.range(f"B{paste_start}").value = data

        time.sleep(0.3)

        # 붙여넣은 범위 마지막 행 (절대 기준)
        end_row = ws_dest.range("B" + str(ws_dest.cells.last_cell.row)).end("up").row

        # -----------------------------
        # BN~BV 자동채우기 (값+수식+서식)
        # -----------------------------
        auto_cols = ["BN","BO","BP","BQ","BR","BS","BT","BU","BV"]
        last_shop = ws_dest.range("BN" + str(ws_dest.cells.last_cell.row)).end("up").row

        if last_shop < end_row:
            for col in auto_cols:
                base_cell = ws_dest.range(f"{col}{last_shop}")
                target_range = ws_dest.range(f"{col}{last_shop+1}:{col}{end_row}")

                # 값+수식+서식 모두 붙여넣기
                base_cell.api.Copy()
                target_range.api.PasteSpecial(-4104)  # xlPasteAll

        app.api.CutCopyMode = False

        # -----------------------------
        # 붙여넣은 범위 서식 적용 (A~BL 보호)
        # -----------------------------
        pasted = ws_dest.range(f"{paste_start}:{end_row}")
        pasted.color = (255, 255, 0)
        pasted.api.VerticalAlignment = -4108
        pasted.api.Borders.LineStyle = 1

        # -----------------------------
        # 붙여넣은 범위 정렬 (L열 기준)
        # -----------------------------
        ws_dest.range(f"{paste_start}:{end_row}").api.Sort(
            Key1=ws_dest.range(f"L{paste_start}").api,
            Order1=1,
            Header=0
        )

        # -----------------------------
        # 소스 파일 닫기, 대상 저장
        # -----------------------------
        wb_src.api.Close(SaveChanges=False)
        wb_dest.api.Save()

        print("✅ 신규 주문 데이터 가져오기 완료! (A~BL 보호, BN~BV 자동채우기)")

    except Exception as e:
        print(f"❌ 오류 발생: {e}")

    finally:
        pass

if __name__ == "__main__":
    run()