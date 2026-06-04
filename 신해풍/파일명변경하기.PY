import os
import traceback
import sys

# 필요한 라이브러리가 없을 때 자동으로 에러를 보여주고 멈추도록 예외 처리
try:
    import pandas as pd
except ImportError:
    print("\n❌ 오류: 'pandas' 라이브러리가 설치되어 있지 않습니다.")
    print("👉 명령 프롬프트(cmd) 창을 열고 'pip install pandas openpyxl'을 입력하여 설치하세요.")
    print("\n" + "="*50)
    input("📌 종료하려면 [Enter]를 누르세요...")
    sys.exit()

def run_rename_task():
    # 1. 설정 (파일 경로 및 폴더명 확인)
    excel_file = '신해풍.xlsx'         # 엑셀 파일명
    target_folder = './신해풍비엘/'    # 파일 및 폴더들이 들어있는 상위 폴더 경로
    sheet_name = 0                  # 첫 번째 시트

    try:
        # 파일이나 폴더의 존재 유무 사전 체크
        if not os.path.exists(excel_file):
            print(f"❌ 오류: 엑셀 파일 '{excel_file}'을 찾을 수 없습니다.")
            print("👉 파이썬 스크립트와 동일한 폴더에 '신해풍.xlsx' 파일이 있는지 확인하세요.")
            return

        if not os.path.exists(target_folder):
            print(f"❌ 오류: 대상 폴더 '{target_folder}'가 존재하지 않습니다.")
            print("👉 파이썬 스크립트와 동일한 위치에 '신해풍비엘' 폴더가 있는지 확인하세요.")
            return

        # 2. 엑셀 읽기 (A10부터 시작하므로 skiprows=9)
        df = pd.read_excel(excel_file, sheet_name=sheet_name, skiprows=9, usecols="A,C", header=None)
        df.columns = ['BL_NO', 'Shipper']

        print(f"📊 데이터 로드 완료: 총 {len(df)}개의 행을 검사합니다.")
        print("="*50)

        file_success = 0
        file_fail = 0
        folder_success = 0
        folder_fail = 0

        # 3. 이름 변경 루프
        for index, row in df.iterrows():
            bl_no = str(row['BL_NO']).strip()
            shipper = str(row['Shipper']).strip()

            # 데이터가 비어있으면 건너뜀
            if not bl_no or bl_no == 'nan' or not shipper or shipper == 'nan':
                continue

            # 파일명/폴더명으로 사용할 수 없는 특수문자 제거
            for char in ['\\', '/', ':', '*', '?', '"', '<', '>', '|']:
                shipper = shipper.replace(char, '')

            # --------------------------------------------------
            # [기능 1] PDF 파일 이름 변경 로직
            # --------------------------------------------------
            old_file_path = os.path.join(target_folder, f"{bl_no}.pdf")
            new_file_name = f"{bl_no}_{shipper}.pdf"
            new_file_path = os.path.join(target_folder, new_file_name)

            if os.path.exists(old_file_path):
                try:
                    if os.path.exists(new_file_path):
                        print(f"📄 [파일 중복] 이미 변경됨: {new_file_name}")
                    else:
                        os.rename(old_file_path, new_file_path)
                        print(f"📄 [파일 성공] {bl_no}.pdf -> {new_file_name}")
                        file_success += 1
                except Exception as e:
                    print(f"📄 [파일 실패] {bl_no}.pdf 변경 중 에러: {e}")
                    file_fail += 1

            # --------------------------------------------------
            # [기능 2] 하위 폴더 이름 변경 로직
            # --------------------------------------------------
            old_dir_path = os.path.join(target_folder, bl_no)
            new_dir_name = f"{bl_no}_{shipper}"
            new_dir_path = os.path.join(target_folder, new_dir_name)

            if os.path.exists(old_dir_path) and os.path.isdir(old_dir_path):
                try:
                    if os.path.exists(new_dir_path):
                        print(f"📁 [폴더 중복] 이미 변경됨: {new_dir_name}")
                    else:
                        os.rename(old_dir_path, new_dir_path)
                        print(f"📁 [폴더 성공] {bl_no} -> {new_dir_name}")
                        folder_success += 1
                except Exception as e:
                    print(f"📁 [폴더 실패] {bl_no} 폴더 변경 중 에러: {e}")
                    folder_fail += 1

        # 4. 결과 출력
        print("="*50)
        print("✨ 작업 완료 결과 정산")
        print(f"📄 PDF 파일 변경 -> 성공: {file_success}건 / 실패(오류): {file_fail}건")
        print(f"📁 하위 폴더 변경 -> 성공: {folder_success}건 / 실패(오류): {folder_fail}건")

    except Exception:
        print("\n❌ 실행 중 예기치 못한 치명적인 에러가 발생했습니다:")
        # 에러 내용을 화면에 상세히 출력해 줍니다.
        traceback.print_exc()

if __name__ == "__main__":
    run_rename_task()
    print("\n" + "="*50)
    # [핵심] 프로그램이 정상 완료되거나 함수 내부 에러가 나도 무조건 창을 고정시킵니다.
    input("📌 모든 작업이 완료 또는 중단되었습니다. 창을 닫으려면 [Enter]를 누르세요...")