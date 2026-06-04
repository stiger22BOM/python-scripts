import openpyxl
from openpyxl.comments import Comment
import os
import re

def final_perfect_cleaning_sync():
    # 1. 경로 및 파일 설정
    base_path = r"C:\Users\lekyw\파이썬코드\CLP 만들기"
    file_name = "대진CLP.xlsx"
    file_path = os.path.join(base_path, file_name)

    try:
        if not os.path.exists(file_path):
            print(f"❌ 파일을 찾을 수 없습니다: {file_path}")
            return

        print(f"🔍 [1/3] 파일 로드 중 (서식 보존 모드)...")
        wb = openpyxl.load_workbook(file_path, data_only=False)
        
        all_sheets = wb.sheetnames
        target_sheet_name = all_sheets[-1]   # 마지막 시트
        source_sheet_names = all_sheets[:-1]  # 이전 모든 시트
        target_ws = wb[target_sheet_name]
        
        # 2. 데이터 수집 (역순 스캔: 최신 데이터 우선)
        print(f"📂 [2/3] 이전 {len(source_sheet_names)}개 시트 데이터 정밀 분석 중...")
        master_db = {}

        for s_name in reversed(source_sheet_names):
            ws = wb[s_name]
            for row in range(2, ws.max_row + 1):
                mark_val = ws.cell(row=row, column=6).value
                if mark_val is not None:
                    # [초정밀 클렌징] 
                    # 1. 문자열화 
                    # 2. 모든 종류의 공백/줄바꿈/특수공백(\xa0 등) 제거 (\s는 모든 공백문자 대응)
                    # 3. 영문 대문자화
                    clean_mark = "".join(str(mark_val).split()).upper()
                    
                    if clean_mark and clean_mark not in master_db:
                        g_cell = ws.cell(row=row, column=7)
                        master_db[clean_mark] = {
                            'G': g_cell.value,
                            'H': ws.cell(row=row, column=8).value,
                            'I': ws.cell(row=row, column=9).value,
                            'J': ws.cell(row=row, column=10).value,
                            'K': ws.cell(row=row, column=11).value,
                            'G_comment': g_cell.comment
                        }

        # 3. 마지막 시트 업데이트
        print(f"✍️ [3/3] 마지막 시트('{target_sheet_name}') 매칭 및 데이터 입력...")
        update_count = 0
        
        for row in range(5, target_ws.max_row + 1):
            target_mark_val = target_ws.cell(row=row, column=6).value
            if target_mark_val is None: continue

            # 타겟 마킹도 동일하게 초정밀 클렌징
            clean_target_mark = "".join(str(target_mark_val).split()).upper()
            
            if clean_target_mark in master_db:
                source = master_db[clean_target_mark]
                
                # G, H, I, J, K열 값 입력 (서식 변동 없음)
                col_map = {7: 'G', 8: 'H', 9: 'I', 10: 'J', 11: 'K'}
                for col_idx, key in col_map.items():
                    target_ws.cell(row=row, column=col_idx).value = source[key]
                
                # G열 메모 복사 (서식/내용 유지)
                if source['G_comment']:
                    source_cmt = source['G_comment']
                    target_ws.cell(row=row, column=7).comment = None
                    new_cmt = Comment(source_cmt.text, source_cmt.author)
                    new_cmt.width = source_cmt.width
                    new_cmt.height = source_cmt.height
                    target_ws.cell(row=row, column=7).comment = new_cmt
                
                update_count += 1

        # 4. 저장
        output_file = os.path.join(base_path, "2026 대진 이슬 CLP-2_매칭최종보완완료.xlsx")
        wb.save(output_file)
        print(f"✅ 완료! 총 {update_count}건의 데이터를 매칭했습니다.")

    except Exception as e:
        print(f"❌ 오류 발생: {e}")

if __name__ == "__main__":
    final_perfect_cleaning_sync()
    input("\n모든 작업이 완료되었습니다. 엔터를 눌러 종료하세요.")