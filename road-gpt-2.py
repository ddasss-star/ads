import os
import glob
import time
import xlwings as xw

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

    try:
        print("1. 파일 찾기")
        latest_file = get_latest_file(SRC_FOLDER)
        print("파일:", latest_file)
        input("👉 확인 후 엔터")

        print("2. 파일 열기")
        wb_dest = app.books.open(DEST_PATH)
        ws_dest = wb_dest.sheets["네이버 스마트스토어"]

        wb_src = app.books.open(latest_file, password=PASSWORD)
        ws_src = wb_src.sheets[0]
        input("👉 파일 열림 확인")

        print("3. 마지막 행 계산")
        last_src = ws_src.range("B" + str(ws_src.cells.last_cell.row)).end("up").row
        last_dest = ws_dest.range("B" + str(ws_dest.cells.last_cell.row)).end("up").row
        paste_start = last_dest + 1

        print("last_src:", last_src)
        print("last_dest:", last_dest)
        print("paste_start:", paste_start)
        input("👉 값 확인")

        print("4-1. B열 텍스트 형식 지정")

        data = ws_src.range(f"A3:BL{last_src}").value
        row_count = len(data)

        target_range = ws_dest.range(
            f"B{paste_start}:B{paste_start + row_count - 1}"
        )

        target_range.number_format = "@"

        print("4. 데이터 붙여넣기")
        ws_dest.range(f"B{paste_start}").value = data
        input("👉 붙여넣기 결과 확인")

        print("5. end_row 계산")
        end_row = ws_dest.range("B" + str(ws_dest.cells.last_cell.row)).end("up").row
        print("end_row:", end_row)
        input("👉 끝 행 확인")

        print("6. BN~BV FillDown")
        auto_cols = ["BN","BO","BP","BQ","BR","BS","BT","BU","BV"]
        last_shop = ws_dest.range("BN" + str(ws_dest.cells.last_cell.row)).end("up").row

        print("last_shop:", last_shop)
        input("👉 기준 행 확인")

        if last_shop < end_row:
            for col in auto_cols:
                print("채우는 열:", col)
                fill_range = ws_dest.range(f"{col}{last_shop}:{col}{end_row}")
                fill_range.api.FillDown()

        input("👉 FillDown 결과 확인")

        print("7. 서식 적용")
        format_source = ws_dest.range(f"{paste_start - 1}:{paste_start - 1}")
        format_target = ws_dest.range(f"{paste_start}:{end_row}")

        format_source.api.Copy()
        format_target.api.PasteSpecial(-4122)

        print("8. 정렬")

        sort_range = ws_dest.range(f"B{paste_start}:BV{end_row}")
        key_range = ws_dest.range(f"L{paste_start}")

        sort_range.api.Sort(
            Key1=key_range.api,
            Order1=1,  # 오름차순
            Header=0,  # 헤더 없음
            Orientation=1  # 🔥 행 기준 정렬 (Left-to-Right)
        )

        input("👉 정렬 확인")

        print("10. A열 날짜 입력")

        from datetime import datetime

        today = datetime.now().strftime("%Y-%m-%d")

        row_count = len(data)

        date_range = ws_dest.range(
            f"A{paste_start}:A{paste_start + row_count - 1}"
        )

        # 문자열로 입력 (형식 깨짐 방지)
        date_range.value = [[today] for _ in range(row_count)]

        input("👉 A열 날짜 확인")

        print("11. 택배업로드 파일 열기")

        UPLOAD_PATH = r"C:\Users\Administrator\Desktop\Python\2026-04-07\택배업로드.xlsm"

        wb_upload = app.books.open(UPLOAD_PATH)
        ws_upload = wb_upload.sheets["Sheet1"]

        input("👉 택배업로드 파일 열림 확인")

        print("12. 데이터 복사 → 택배업로드 (덮어쓰기)")

        # 복사할 데이터
        copy_range = ws_dest.range(f"A{paste_start}:BV{end_row}").value

        # 🔥 항상 2행부터 시작
        upload_start_row = 2

        # (선택) 기존 데이터 삭제 → 깔끔하게 덮어쓰기
        last_row_upload = ws_upload.range("A" + str(ws_upload.cells.last_cell.row)).end("up").row
        if last_row_upload >= 2:
            ws_upload.range(f"A2:BV{last_row_upload}").clear_contents()

        # 붙여넣기
        ws_upload.range(f"A{upload_start_row}").value = copy_range

        input("👉 택배업로드 덮어쓰기 확인")

        wb_src.api.Close(SaveChanges=False)
        wb_dest.api.Save()

        print("✅ 완료")

    except Exception as e:
        print("❌ 오류:", e)

if __name__ == "__main__":
    run()