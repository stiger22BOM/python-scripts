import openpyxl
from openpyxl.comments import Comment
import os
import re

def sync_internal_clp_data():
    base_path = os.path.dirname(os.path.abspath(__file__))
    file_name = "이우리스트.xlsx" 
    file_path = os.path.join(base_path, file_name)

    try:
        if not os.path.exists(file_path):
            print(f"❌ 파일을 찾을 수 없습니다: {file_path}")
            return

        print(f"🔍 [1/3] '{file_name}' 로딩 중...")
        wb = openpyxl.load_workbook(file_path, data_only=False)
        
        all_sheets = wb.sheetnames
        target_sheet_name = all_sheets[-1]  
        source_sheet_names = all_sheets[:-1] 
        target_ws = wb[target_sheet_name]
        
        # 2. 데이터 수집 (DB 생성)
        print(f"📂 [2/3] 이전 {len(source_sheet_names)}개 시트에서 데이터 수집 중...")
        master_db = {}

        for s_name in source_sheet_names:
            ws = wb[s_name]
            for row in range(2, ws.max_row + 1):
                name_val = ws.cell(row=row, column=2).value # B열
                if name_val:
                    # 기호 제거 및 순수 한글/영문 이름만 추출
                    clean_name = re.sub(r'[^가-힣a-zA-Z0-9]', '', str(name_val)).upper()
                    if not clean_name: continue
                    
                    master_db[clean_name] = {
                        'G': ws.cell(row=row, column=7).value,
                        'H': ws.cell(row=row, column=8).value,
                        'I': ws.cell(row=row, column=9).value,
                        'G_comment': ws.cell(row=row, column=7).comment
                    }
        
        db_keys = sorted(master_db.keys(), key=len, reverse=True) # 긴 이름부터 비교하도록 정렬
        print(f"💡 DB 생성 완료 ({len(db_keys)}건)")

        # 3. 업데이트 단계
        print(f"✍️ [3/3] '{target_sheet_name}' 시트 업데이트 중...")
        update_count = 0
        
        for row in range(5, target_ws.max_row + 1):
            cell_val = target_ws.cell(row=row, column=2).value
            if not cell_val: continue

            # 현재 셀의 텍스트 정제
            target_text = re.sub(r'[^가-힣a-zA-Z0-9]', '', str(cell_val)).upper()
            
            match_key = None
            # 전략: DB에 있는 화주명 중 하나라도 현재 셀 텍스트에 포함되어 있는가?
            for key in db_keys:
                if key in target_text or target_text in key:
                    if len(key) >= 2: # 최소 2글자 이상 일치 시
                        match_key = key
                        break

            if match_key:
                source = master_db[match_key]
                # 값 입력
                target_ws.cell(row=row, column=7).value = source['G']
                target_ws.cell(row=row, column=8).value = source['H']
                target_ws.cell(row=row, column=9).value = source['I']
                
                # 메모 복사
                if source['G_comment']:
                    sc = source['G_comment']
                    target_ws.cell(row=row, column=7).comment = Comment(sc.text, sc.author, sc.width, sc.height)
                
                update_count += 1
                # print(f"   ✅ 성공: [{cell_val}] <- [{match_key}]") # 성공 로그가 너무 많으면 주석 처리

        # 4. 저장
        output_file = os.path.join(base_path, "이우리스트_업데이트완료.xlsx")
        wb.save(output_file)
        print(f"\n✨ 완료! 총 {update_count}건의 데이터를 채웠습니다.")

    except Exception as e:
        print(f"❌ 오류 발생: {e}")

if __name__ == "__main__":
    sync_internal_clp_data()
    input("\n작업 완료. 엔터를 누르세요...")