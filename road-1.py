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


 except Exception as e:
        print(f"오류 발생: {e}")

finally:  # 여기가 90라인 근처일 것입니다.
        # 앱을 닫거나 상태를 복구하는 코드
        print("작업 종료")