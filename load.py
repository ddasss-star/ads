import xlwings as xw
import os
import glob
from datetime import datetime


def import_and_fill_shop_data():
    # --- 경로 및 설정 ---
    dest_path = r"C:\Users\Administrator\Desktop\Python\2026-04-07\쇼핑몰별.xlsm"
    download_path = r"C:\Users\Administrator\Downloads"
    src_password = "aaaa"

    # 엑셀 앱 실행 (보이지 않게 설정하려면 visible=False)
    app = xw.App(visible=True, add_book=False)

    try:
        # --- 1. 대상 파일 열기 ---
        wb_dest = app.books.open(dest_path)
        ws_dest = wb_dest.sheets["네이버 스마트스토어"]

        # --- 2. 최신 스마트스토어 파일 찾기 ---
        # 파일 패턴 설정
        search_pattern = os.path.join(download_path, "스마트스토어*선택주문발주발송관리*.xls*")
        files = glob.glob(search_pattern)

        if not files:
            print("다운로드 폴더에 해당 파일이 없습니다.")
            return

        # 가장 최근에 수정된 파일 찾기
        latest_file = max(files, key=os.path.getmtime)

        # --- 3. 소스 파일 열기 (비밀번호 포함) ---
        wb_src = app.books.open(latest_file, password=src_password)
        ws_src = wb_src.sheets[0]  # 첫 번째 시트

        # --- 4. A열 삽입 ---
        ws_src.range("A:A").api.Insert()

        # --- 5. 데이터 복사 및 붙여넣기 ---
        last_src = ws_src.range("B" + str(ws_src.cells.last_cell.row)).end('up').row
        copy_range = ws_src.range(f"3:{last_src}")

        last_dest = ws_dest.range("B" + str(ws_dest.cells.last_cell.row)).end('up').row
        target_row = last_dest + 1

        # 복사 및 모두 붙여넣기 (VBA의 xlPasteAll 대응)
        copy_range.copy()
        ws_dest.range(f"{target_row}: {target_row}").paste()

        # 붙여넣은 범위 계산
        new_last_row = ws_dest.range("B" + str(ws_dest.cells.last_cell.row)).end('up').row
        pasted_range = ws_dest.range(f"{target_row}:{new_last_row}")

        # --- 6. BN~BU 자동채우기 (수식 및 서식) ---
        cols_to_fill = ["BN", "BO", "BP", "BQ", "BR", "BS", "BT", "BU"]
        last_shop = ws_dest.range("BN" + str(target_row - 1)).end('up').row  # 기존 데이터의 마지막 행

        if last_shop < new_last_row:
            for col in cols_to_fill:
                # 수식 복사 (R1C1 방식)
                source_formula = ws_dest.range(f"{col}{last_shop}").formula_r1c1
                fill_range = ws_dest.range(f"{col}{last_shop + 1}:{col}{new_last_row}")
                fill_range.formula_r1c1 = source_formula

                # 서식 복사
                ws_dest.range(f"{col}{last_shop}").copy()
                fill_range.paste(paste='formats')

        # --- 7. 붙여넣은 범위 서식 적용 ---
        # 1. 노란색 채우기 (RGB: 255, 255, 0)
        pasted_range.color = (255, 255, 0)

        # 2. 수직 가운데 정렬 & 3. 테두리 적용 (Excel API 사용)
        pasted_range.api.VerticalAlignment = xw.constants.VAlign.xlVAlignCenter
        for border_id in [7, 8, 9, 10, 11, 12]:  # 주변 및 내부 테두리
            pasted_range.api.Borders(border_id).LineStyle = 1  # xlContinuous

        # 4. L열 기준 오름차순 정렬
        # Key1은 L열의 첫 번째 셀 기준
        pasted_range.api.Sort(Key1=ws_dest.range(f"L{target_row}").api, Order1=1)  # 1 = xlAscending

        # --- 마무리 ---
        wb_src.close()
        print("신규 주문 데이터 가져오기 완료!")

    except Exception as e:
        print(f"오류 발생: {e}")

    finally:  # 여기가 90라인 근처일 것입니다.
        # 앱을 닫거나 상태를 복구하는 코드
        print("작업 종료")