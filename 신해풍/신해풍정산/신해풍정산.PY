import os
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from copy import copy

# 1. 경로 설정
base_path = r'C:\Users\lekyw\파이썬코드\신해풍\신해풍정산'
sample_file_name = '신해풍정산.xlsx'
output_file_name = '신해풍정산_최종결과_V23.xlsx'

sample_path = os.path.join(base_path, sample_file_name)
output_path = os.path.join(base_path, output_file_name)

# 스타일 정의
orange_fill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')
green_fill = PatternFill(start_color='92D050', end_color='92D050', fill_type='solid')
yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
bold_center = Alignment(horizontal='center', vertical='center', wrap_text=True)

def copy_cell_style(src_cell, target_cell):
    """셀의 폰트, 테두리, 채우기, 표시형식, 정렬을 복사"""
    if src_cell.has_style:
        target_cell.font = copy(src_cell.font)
        target_cell.border = copy(src_cell.border)
        target_cell.fill = copy(src_cell.fill)
        target_cell.number_format = copy(src_cell.number_format)
        target_cell.alignment = copy(src_cell.alignment)

try:
    # 1. 메인 샘플 파일 로드
    wb_final = load_workbook(sample_path)
    fcl_ref = wb_final['FCL샘플']
    lcl_ref = wb_final['LCL샘플']
    
    # 2. 작업 대상 파일 탐색 (DEBIT 포함 파일)
    target_files = [f for f in os.listdir(base_path) 
                    if 'DEBIT' in f.upper() and f.endswith('.xlsx') 
                    and f not in [sample_file_name, output_file_name]]

    for file_name in target_files:
        print(f"처리 중인 파일: {file_name}")
        file_path = os.path.join(base_path, file_name)
        src_wb = load_workbook(file_path, data_only=False)
        
        # 파일 내에서 'DEBIT'이라는 단어가 포함된 시트 찾기
        debit_ws_name = next((s for s in src_wb.sheetnames if 'DEBIT' in s.upper()), src_wb.active.title)
        src_ws = src_wb[debit_ws_name]

        # [A] FCL / LCL 판별 (A2 셀의 "TO : BOM" 유무)
        is_lcl = "TO : BOM" in str(src_ws['A2'].value or "").strip()
        ref_ws = lcl_ref if is_lcl else fcl_ref

        # [B] 새 시트 생성 (LCL샘플 시트 뒤로 배치)
        new_ws = wb_final.create_sheet(title=file_name.replace(".xlsx", "")[:30], index=wb_final.index(lcl_ref) + 1)

        # [C] 1~25행 데이터 및 서식 전체 복사
        for r in range(1, 26):
            new_ws.row_dimensions[r].height = src_ws.row_dimensions[r].height if src_ws.row_dimensions[r].height else 22
            for c in range(1, 14):
                if not is_lcl and c == 13: continue # FCL은 M열 제외
                src_cell = src_ws.cell(row=r, column=c)
                target_cell = new_ws.cell(row=r, column=c, value=src_cell.value)
                copy_cell_style(src_cell, target_cell)

        # [D] 수정사항: FCL샘플 A14~H14 강제 복사 (내용 및 색상)
        for c in range(1, 9): # A~H
            s_cell = fcl_ref.cell(row=14, column=c)
            t_cell = new_ws.cell(row=14, column=c, value=s_cell.value)
            copy_cell_style(s_cell, t_cell)

        # [E] 상단 병합 및 제목 서식 적용
        new_ws.merge_cells('A1:L1')
        new_ws.merge_cells('A2:L2')
        new_ws.merge_cells('C7:L7')
        copy_cell_style(fcl_ref['C7'], new_ws['C7']) # FCL샘플의 제목 스타일 적용

        # [F] 헤더 병합 및 열 너비
        for c in range(1, 13):
            if f"{get_column_letter(c)}8" not in new_ws.merged_cells:
                new_ws.merge_cells(start_row=8, start_column=c, end_row=9, end_column=c)
            new_ws.column_dimensions[get_column_letter(c)].width = 18

        # [G] 수정사항: J26~L26 달러($) 표시 포함 10~26행 통화 서식
        for col in ['J', 'K', 'L']:
            for r in range(10, 27): # 26행까지 적용
                new_ws[f"{col}{r}"].number_format = '"$"#,##0.00'
        new_ws['I26'].number_format = '"\\"#,##0' # I26은 원화

        # [H] 주황(26행), 녹색(27행) 합계 및 수식
        # 요청사항: E, F, G 열 합계 수식 포함
        for col_idx in range(5, 13): # E열(5)부터 L열(12)까지
            col_letter = get_column_letter(col_idx)
            o_cell = new_ws.cell(row=26, column=col_idx)
            g_cell = new_ws.cell(row=27, column=col_idx)
            
            # 주황색/녹색 배경 및 선 설정
            if col_idx >= 9: # I열부터는 배경색 지정
                o_cell.fill, g_cell.fill = orange_fill, green_fill
                o_cell.border, g_cell.border = thin_border, thin_border
                o_cell.font, g_cell.font = Font(bold=True), Font(bold=True)
                o_cell.alignment, g_cell.alignment = bold_center, bold_center

            # 합계 수식 (E, F, G 열 포함)
            o_cell.value = f"=SUM({col_letter}10:{col_letter}25)"
            
            # 녹색행 원화 환산 수식
            if col_idx == 9: # I열
                g_cell.value = f"=I26"
            elif col_idx > 9: # J, K, L열
                g_cell.value = f"={col_letter}26*$K$30"
            
            if col_idx >= 9: g_cell.number_format = '"\\"#,##0'

        # [I] 하단 정산 박스 복사 (31행~) 및 노란색 환율셀
        ref_start, ref_end = 19, (43 if is_lcl else 22)
        for r_idx in range(ref_start, ref_end + 1):
            target_r = 31 + (r_idx - ref_start)
            for c_idx in range(1, 14):
                src_box = ref_ws.cell(row=r_idx, column=c_idx)
                target_box = new_ws.cell(row=target_r, column=c_idx, value=src_box.value)
                copy_cell_style(src_box, target_box)
        
        # 환율 입력셀(K30) 노란색 설정
        new_ws['K30'].fill = yellow_fill
        new_ws['K30'].border = thin_border

    wb_final.save(output_path)
    print(f"\n★ 수정 반영 완료! 파일명: {output_file_name}")

except Exception as e:
    import traceback; traceback.print_exc()
finally:
    input("\n엔터를 누르면 프로그램을 종료합니다...")