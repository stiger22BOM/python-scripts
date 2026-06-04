import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
import os

# 1. 경로 설정
file_path = r'C:\Users\lekyw\파이썬코드\매입매출\2025년총매입매출.xlsx'

if not os.path.exists(file_path):
    print(f"파일을 찾을 수 없습니다: {file_path}")
else:
    # 엑셀 로드
    wb = load_workbook(file_path)
    
    if '매출' in wb.sheetnames and '매입' in wb.sheetnames:
        # 데이터 불러오기
        df_sales = pd.read_excel(file_path, sheet_name='매출')
        df_purchase = pd.read_excel(file_path, sheet_name='매입')
        
        # 두 시트 합치기
        combined_df = pd.concat([df_sales, df_purchase], ignore_index=True)
        
        # C열 기준 중복 체크 (C열은 3번째 열이므로 인덱스 2)
        target_col = combined_df.columns[2]
        
        # 중복 여부 확인 (나중에 색칠하기 위함)
        is_duplicate = combined_df.duplicated(subset=[target_col], keep=False)
        duplicated_ids = combined_df.loc[is_duplicate, target_col].unique()

        # D, E, F열 합산 처리 (D=3, E=4, F=5)
        sum_cols = [combined_df.columns[3], combined_df.columns[4], combined_df.columns[5]]
        
        # 데이터 그룹화 및 합산
        result_df = combined_df.groupby(target_col, as_index=False).agg({
            col: ('sum' if col in sum_cols else 'first') for col in combined_df.columns
        })

        # 2. '중복합산' 시트 작업
        if '중복합산' in wb.sheetnames:
            del wb['중복합산']
        ws_new = wb.create_sheet('중복합산')
        
        # 참조 시트 (디자인 복사용)
        ref_ws = wb['매출']
        
        # 서식 설정 (녹색 채우기)
        green_fill = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")
        
        # 헤더 작성 및 스타일 적용
        for c_idx, col_name in enumerate(result_df.columns, 1):
            cell = ws_new.cell(row=1, column=c_idx, value=col_name)
            # 참조 시트 1행(헤더) 스타일 복사
            ref_cell = ref_ws.cell(row=1, column=c_idx)
            cell.font = Font(name=ref_cell.font.name, size=ref_cell.font.size, bold=ref_cell.font.bold)
            # 열 너비 복사
            col_letter = ref_ws.cell(row=1, column=c_idx).column_letter
            ws_new.column_dimensions[col_letter].width = ref_ws.column_dimensions[col_letter].width

        # 데이터 작성
        for r_idx, row_data in enumerate(result_df.values, 2):
            # 행 높이 복사 (참조 시트 2행 기준)
            ws_new.row_dimensions[r_idx].height = ref_ws.row_dimensions[2].height
            
            # 해당 행이 원래 중복이었는지 확인
            current_id = row_data[result_df.columns.get_loc(target_col)]
            is_originally_dup = current_id in duplicated_ids
            
            for c_idx, value in enumerate(row_data, 1):
                new_cell = ws_new.cell(row=r_idx, column=c_idx, value=value)
                
                # 참조 시트 데이터 셀 스타일 복사 (글꼴, 크기)
                ref_data_cell = ref_ws.cell(row=2, column=c_idx)
                new_cell.font = Font(name=ref_data_cell.font.name, size=ref_data_cell.font.size)
                
                # 중복 데이터인 경우 행 전체 녹색 표시
                if is_originally_dup:
                    new_cell.fill = green_fill

        wb.save(file_path)
        print("중복 데이터 통합 및 서식 적용이 완료되었습니다.")
    else:
        print("시트 명칭을 확인해 주세요 ('매출', '매입' 필수)")