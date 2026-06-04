import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
import os
import traceback  # 에러 메시지 상세 출력을 위해 필요

try:
    # 1. 경로 및 파일 설정
    base_path = r'C:\Users\lekyw\파이썬코드\매입매출'
    list_file = os.path.join(base_path, '신규업체LIST.xlsx')
    target_file = os.path.join(base_path, '2025년총매입매출(합산)---------최종.xlsx')

    print("1. 파일을 불러오는 중입니다...")
    
    # 2. 데이터 불러오기
    # 신규업체LIST의 Z열(25번 인덱스)
    df_list = pd.read_excel(list_file, usecols="Z", skiprows=1, header=None)
    new_vendors = set(df_list[25].dropna().astype(str).str.strip())
    
    print(f"   - 참조할 업체 수: {len(new_vendors)}개")

    # 3. 엑셀 파일 열기
    print("2. 대상 파일을 분석 중입니다. 잠시만 기다려주세요...")
    wb = load_workbook(target_file)
    ws = wb.active 

    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # 4. 비교 및 색칠 (C열은 3번째 열)
    count = 0
    for row in range(2, ws.max_row + 1):
        cell_value = str(ws.cell(row=row, column=3).value).strip() if ws.cell(row=row, column=3).value else ""
        
        if cell_value in new_vendors:
            for col in range(1, ws.max_column + 1):
                ws.cell(row=row, column=col).fill = yellow_fill
            count += 1

    # 5. 저장
    print(f"3. 총 {count}개의 행을 찾았습니다. 저장 중...")
    save_name = '2025년총매입매출(합산)_결과물.xlsx'
    wb.save(os.path.join(base_path, save_name))
    
    print("\n✅ 모든 작업이 성공적으로 완료되었습니다!")
    print(f"파일 저장 위치: {base_path}\\{save_name}")

except Exception:
    print("\n❌ 오류가 발생했습니다! 아래 내용을 확인하세요:\n")
    # 에러 내용을 화면에 출력
    print(traceback.format_exc())

finally:
    print("\n" + "="*50)
    input("이 창은 엔터키를 누르기 전까지 꺼지지 않습니다. 내용을 확인 후 엔터를 누르세요.")