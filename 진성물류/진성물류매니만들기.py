import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.cell.cell import MergedCell

# 파일명 설정
file_unim = '진성운임.xlsx'
file_mani = '진성매니.xlsx'

def safe_float(value):
    if value is None or pd.isna(value): return 0.0
    try:
        if isinstance(value, (int, float)): return float(value)
        return float(str(value).replace(',', '').strip())
    except: return 0.0

def write_safe(ws, row, col, value):
    """병합된 셀 구조를 고려하여 안전하게 값 입력"""
    cell = ws.cell(row=row, column=col)
    if isinstance(cell, MergedCell):
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = value
                return
    else:
        cell.value = value

try:
    print("🔄 BL NO 정렬 및 최종 서식 적용 중...")

    # 1. 데이터 읽기 및 정제
    df = pd.read_excel(file_unim, header=2)
    df_needed = df.iloc[0:47, [4, 7, 9, 18]].copy()
    df_needed.columns = ['BL_NO', 'VENDER', 'ITEM', 'AMOUNT_S']
    df_needed = df_needed.dropna(subset=['BL_NO'])
    df_needed['BL_NO'] = df_needed['BL_NO'].astype(str).str.strip()

    # 2. [핵심] BL NO 정렬 로직 추가
    # 중복 없는 BL 리스트 생성
    unique_bls = df_needed[['BL_NO', 'VENDER']].drop_duplicates('BL_NO').copy()
    
    # 정렬용 임시 열 생성 (1순위: 첫 글자, 2순위: 마지막 글자)
    unique_bls['first_char'] = unique_bls['BL_NO'].str[0]
    unique_bls['last_char'] = unique_bls['BL_NO'].str[-1]
    
    # 알파벳 순 정렬 (A-Z)
    unique_bls = unique_bls.sort_values(by=['first_char', 'last_char'], ascending=[True, True])

    # 3. 진성매니 파일 로드 및 초기화
    wb = load_workbook(file_mani)
    ws = wb.active

    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row >= 4:
            ws.unmerge_cells(str(merged_range))
    for r in range(4, 101):
        for c in range(1, 16):
            ws.cell(row=r, column=c).value = None
            ws.cell(row=r, column=c).border = Border()

    # 4. 정렬된 순서대로 데이터 입력
    current_row = 4
    bl_to_row = {}
    max_d_length = 10 

    for _, row in unique_bls.iterrows():
        bl_no = row['BL_NO']
        vender_name = str(row['VENDER'])
        
        write_safe(ws, current_row, 3, bl_no)  # C열
        write_safe(ws, current_row, 4, vender_name) # D열
        bl_to_row[bl_no] = current_row
        
        # D열 너비 계산용
        current_len = sum(2 if ord(char) > 128 else 1 for char in vender_name)
        if current_len > max_d_length: max_d_length = current_len
        current_row += 1

    ws.column_dimensions['D'].width = max_d_length * 1.2

    # 금액 데이터 합산
    extra_cost_count = {bl: 0 for bl in bl_to_row.keys()}
    for _, row in df_needed.iterrows():
        bl = row['BL_NO']
        item_name = str(row['ITEM'])
        val_s = safe_float(row['AMOUNT_S'])
        if bl in bl_to_row:
            target_r = bl_to_row[bl]
            if "OCEAN FREIGHT" in item_name: target_c = 10
            elif "HANDLING" in item_name: target_c = 11
            elif "CO CHARGE" in item_name: target_c = 12
            else:
                target_c = 13 if extra_cost_count[bl] == 0 else 14
                extra_cost_count[bl] += 1
            old_val = safe_float(ws.cell(row=target_r, column=target_c).value)
            write_safe(ws, target_r, target_c, old_val + val_s)

    # 5. 스타일 적용 (PP 표시 및 테두리/통화)
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    center_align = Alignment(horizontal='center', vertical='center')
    won_format = '_-₩* #,##0_-;-(₩* #,##0)_-;_-₩* "-"_-;_-@_-'

    for r in range(4, current_row):
        # J열 PP 체크
        j_cell = ws.cell(row=r, column=10)
        if safe_float(j_cell.value) == 0:
            j_cell.value = "PP"
            j_cell.number_format = 'General'
        
        for c in range(1, 16):
            cell = ws.cell(row=r, column=c)
            cell.border = thin_border
            cell.alignment = center_align
            if 10 <= c <= 14 and cell.value != "PP":
                cell.number_format = won_format

    # 6. A, B열 재병합
    if current_row > 4:
        ws.merge_cells(start_row=4, start_column=1, end_row=current_row-1, end_column=1)
        ws.merge_cells(start_row=4, start_column=2, end_row=current_row-1, end_column=2)

    # 7. TOTAL 행 설정
    total_row = current_row
    green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    ws.cell(row=total_row, column=1).value = "TOTAL"
    for c in range(1, 16):
        cell = ws.cell(row=total_row, column=c)
        cell.border = thin_border
        cell.alignment = center_align
        if 10 <= c <= 14:
            col_let = get_column_letter(c)
            cell.value = f"=SUM({col_let}4:{col_let}{total_row-1})"
            cell.fill = green_fill
            cell.font = Font(bold=True)
            cell.number_format = won_format

    # 8. 잔여 행 삭제
    if total_row < 100:
        ws.delete_rows(total_row + 1, 100 - total_row)

    output_name = '진성매니_최종_정렬완료.xlsx'
    wb.save(output_name)
    print(f"✅ 정렬 및 모든 서식 적용이 완료되었습니다: {output_name}")

except Exception as e:
    print(f"❌ 에러 발생: {e}")

input("\n엔터를 누르면 종료됩니다...")