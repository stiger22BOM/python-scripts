import openpyxl
from openpyxl.comments import Comment
import os
import traceback
from difflib import get_close_matches

def sync_clp_with_b_to_g_comments_v2():
    clp_file = 'CLP.xlsx'
    ewoo_file = '이우리스트.xlsx'
    output_file = 'CLP_업데이트_최종본.xlsx'

    try:
        if not os.path.exists(clp_file) or not os.path.exists(ewoo_file):
            print("❌ 파일을 찾을 수 없습니다. CLP.xlsx와 이우리스트.xlsx를 확인해주세요.")
            return

        print("🔍 [1/2] 이우리스트 분석 중 (B열 메모 정밀 추출)...")
        # 메모 데이터를 읽기 위해 data_only=False 설정
        ewoo_wb = openpyxl.load_workbook(ewoo_file, data_only=False)
        ewoo_ws = ewoo_wb.active
        
        ewoo_info = {}
        ewoo_names_list = []
        
        # 이우리스트 데이터 수집 (A: 화주명, B: 전화번호 및 메모)
        for row in range(2, ewoo_ws.max_row + 1):
            name_cell = ewoo_ws.cell(row=row, column=1)
            if name_cell.value:
                clean_name = str(name_cell.value).strip()
                ewoo_names_list.append(clean_name)
                
                # B열(2번)에서 전화번호와 메모(Note) 추출
                phone_cell = ewoo_ws.cell(row=row, column=2)
                extracted_memo = ""
                if phone_cell.comment:
                    extracted_memo = phone_cell.comment.text
                
                ewoo_info[clean_name] = {
                    'phone': phone_cell.value or "",
                    'address': ewoo_ws.cell(row=row, column=3).value or "",
                    'ship_type': ewoo_ws.cell(row=row, column=4).value or "",
                    'memo': extracted_memo
                }

        print("🔄 [2/2] CLP 파일 업데이트 중 (유사도 70% 적용)...")
        clp_wb = openpyxl.load_workbook(clp_file)
        clp_ws = clp_wb.active
        
        update_count = 0
        for row in range(5, clp_ws.max_row + 1):
            clp_name_cell = clp_ws.cell(row=row, column=2) # B열: 화주명
            if clp_name_cell.value:
                target_name = str(clp_name_cell.value).strip()
                match_name = None

                # 1. 완전 일치 확인
                if target_name in ewoo_info:
                    match_name = target_name
                else:
                    # 🔥 [수정] 유사도 매칭 임계값을 0.7(70%)로 상향
                    matches = get_close_matches(target_name, ewoo_names_list, n=1, cutoff=0.7)
                    if matches:
                        match_name = matches[0]

                if match_name:
                    info = ewoo_info[match_name]
                    # CLP G열(7번)에 전화번호 값 입력
                    target_g_cell = clp_ws.cell(row=row, column=7)
                    target_g_cell.value = info['phone']
                    
                    # CLP H, I열 업데이트
                    clp_ws.cell(row=row, column=8).value = info['address']
                    clp_ws.cell(row=row, column=9).value = info['ship_type']
                    
                    # 🔥 이우리스트 B열의 메모를 CLP G열에 삽입
                    if info['memo']:
                        # 기존 메모가 있을 경우를 대비해 초기화 후 삽입
                        target_g_cell.comment = None
                        target_g_cell.comment = Comment(info['memo'], "System")
                    
                    update_count += 1

        clp_wb.save(output_file)
        print(f"✅ 완료! 총 {update_count}건의 정보가 70% 이상 일치하여 업데이트되었습니다.")
        print(f"📄 생성 파일: {output_file}")

    except Exception as e:
        print("❌ 오류 발생:")
        traceback.print_exc()

if __name__ == "__main__":
    sync_clp_with_b_to_g_comments_v2()
    input("\n작업 완료. 엔터를 누르면 종료됩니다.")