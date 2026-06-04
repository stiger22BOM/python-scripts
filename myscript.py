import openpyxl
from deep_translator import GoogleTranslator
import os

# 1. 파일 설정 (사용자님의 실제 파일명으로 수정)
input_file = '진성물류.xlsx' 
output_file = '진성물류_서식유지_번역.xlsx'

if not os.path.exists(input_file):
    print(f"❌ 파일을 찾을 수 없습니다: {input_file}")
else:
    try:
        print("🔄 원본 파일을 불러오는 중입니다 (서식 유지)...")
        # 엑셀 파일 열기
        wb = openpyxl.load_workbook(input_file)
        ws = wb.active # 첫 번째 시트 선택

        translator = GoogleTranslator(source='ko', target='en')

        # 2. C열(3번째 열) 데이터 번역
        # 3행부터 시작 (1, 2행은 제목줄이므로 제외)
        start_row = 3 
        
        print("🚀 번역을 시작합니다...")
        for row in range(start_row, ws.max_row + 1):
            cell = ws.cell(row=row, column=3) # C열은 3번째 열
            
            if cell.value and isinstance(cell.value, str):
                # 한글 품명이 있을 때만 번역
                try:
                    translated = translator.translate(cell.value)
                    print(f"[{row}행] {cell.value} -> {translated}")
                    cell.value = translated # 해당 셀의 값만 변경 (서식은 유지)
                except:
                    continue

        # 3. 다른 이름으로 저장
        wb.save(output_file)
        print(f"\n✅ 완료! 원본과 동일한 양식의 파일이 생성되었습니다: {output_file}")

    except Exception as e:
        print(f"❗ 오류 발생: {e}")

input("\n[엔터를 누르면 종료됩니다]")