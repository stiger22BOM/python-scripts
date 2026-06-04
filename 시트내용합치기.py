import openpyxl
from openpyxl.comments import Comment
import os
import gc

def merge_xlsx_final_stable():
    input_file = "2025 이우CLP(경원) (편집).xlsx" 
    output_file = "시트통합_최종_성공_보완.xlsx"

    if not os.path.exists(input_file):
        print(f"❌ 파일을 찾을 수 없습니다: {input_file}")
        return

    print(f"🔄 [초절전 모드] 시트 통합 및 G열 메모 추출 시작...")

    try:
        # data_only=False로 한 번만 열어서 메모리와 속도를 잡습니다.
        src_wb = openpyxl.load_workbook(input_file, data_only=False, keep_links=False)
        
        new_wb = openpyxl.Workbook()
        new_ws = new_wb.active
        new_ws.title = "통합결과"

        current_row = 1
        # 유지할 열: B(2), C(3), D(4), G(7), H(8), I(9)
        cols_to_keep = [2, 3, 4, 7, 8, 9]

        for sheet_name in src_wb.sheetnames:
            ws = src_wb[sheet_name]
            print(f"📑 [{sheet_name}] 시트 분석 중...")

            # ws.rows 대신 필요한 범위만 제한적으로 접근하여 메모리 방어
            # 행의 끝을 감지하기 위해 빈 행이 연속 10번 나오면 시트 종료로 간주
            empty_count = 0
            
            for r_idx in range(1, ws.max_row + 1):
                # 핵심 열(B, C, D, G) 중 하나라도 데이터가 있는지 확인
                # .cell() 접근 시 메모리 생성을 최소화하기 위해 노력
                cell_b_val = ws.cell(row=r_idx, column=2).value
                cell_g_val = ws.cell(row=r_idx, column=7).value
                
                if cell_b_val is None and cell_g_val is None:
                    empty_count += 1
                    if empty_count > 10: break # 연속 10행이 비어있으면 데이터 끝으로 판단
                    continue
                
                empty_count = 0 # 데이터 발견 시 카운트 리셋
                
                new_col_idx = 1
                for c_idx in cols_to_keep:
                    source_cell = ws.cell(row=r_idx, column=c_idx)
                    target_cell = new_ws.cell(row=current_row, column=new_col_idx)
                    
                    # 값 복사
                    target_cell.value = source_cell.value
                    
                    # 🔥 [G열 메모 보존] 원본 G열(7번)일 때 메모 복사
                    if c_idx == 7 and source_cell.comment:
                        target_cell.comment = Comment(source_cell.comment.text, source_cell.comment.author)
                    
                    new_col_idx += 1
                
                current_row += 1
                
                # 500행마다 시스템 메모리 강제 정리 유도
                if current_row % 500 == 0:
                    gc.collect()

        new_wb.save(output_file)
        print(f"✅ [성공] 메모리 에러 없이 통합 완료: {output_file}")

    except Exception as e:
        print(f"❌ 오류 발생: {e}")
        import traceback
        traceback.print_exc()
    finally:
        if 'src_wb' in locals():
            src_wb.close() # 파일 닫기

if __name__ == "__main__":
    merge_xlsx_final_stable()
    input("\n작업 완료. 엔터를 누르면 창이 닫힙니다.")