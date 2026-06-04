import os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import traceback

def apply_settlement(tgt_wb, sheet_name, sample_name, max_col):
    """FCL/LCL 개별 정산 및 서식 적용 함수"""
    if sheet_name not in tgt_wb.sheetnames: return
    
    ws = tgt_wb[sheet_name]
    sample_ws = tgt_wb[sample_name]
    
    # 1. 전역 열 너비 18 고정 (A~N열)
    for i in range(1, 15): 
        ws.column_dimensions[get_column_letter(i)].width = 18

    # 2. 동적 행 위치 계산 (L열 기준 마지막 데이터 찾기)
    # 8행부터 아래로 내려가며 데이터가 있는 마지막 행을 찾습니다.
    last_data_row = 8
    while ws.cell(row=last_data_row + 1, column=12).value:
        last_data_row += 1
    
    # 3. 행 높이 설정 (8행 ~ 주황색 박스 행까지 높이 30)
    # 1~7행은 원본 서식을 유지하기 위해 건드리지 않습니다.
    total_row = last_data_row + 1
    for r in range(8, total_row + 1): 
        ws.row_dimensions[r].height = 30

    # 4. M, N열 데이터 영역 원화 서식 (9행 ~ 마지막 데이터행)
    for r in range(9, last_data_row + 1):
        ws.cell(row=r, column=13).number_format = '"₩"#,##0' # M열
        ws.cell(row=r, column=14).number_format = '"₩"#,##0' # N열

    # 5. 주황색 TOTAL 박스 생성 (데이터 바로 다음 행)
    orange_fill = PatternFill(start_color='FFC000', end_color='FFC000', fill_type='solid')
    box_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    bold_malgun = Font(name='Malgun Gothic', size=11, bold=True)

    for c in [12, 13, 14]: # L, M, N열
        cell = ws.cell(row=total_row, column=c)
        if c == 12: 
            cell.value = "TOTAL"
        else:
            col_let = get_column_letter(c)
            cell.value = f"=SUM({col_let}9:{col_let}{last_data_row})"
            cell.number_format = '"₩"#,##0'
        cell.font, cell.fill, cell.border = bold_malgun, orange_fill, box_border
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # 6. 정산 박스 시작 위치 (동적 offset 계산)
    # FCL: 주황색 박스 아래 7행 여백 / LCL: 주황색 박스 아래 9행 여백
    gap = 7 if sheet_name == "FCL" else 9
    box_dest_start = total_row + gap + 1 
    
    sample_start_row = 27 if sheet_name == "FCL" else 26
    sample_end_row = 31 if sheet_name == "FCL" else 30
    offset = box_dest_start - sample_start_row

    # 7. 정산 박스 복사 및 서식 적용
    for r_idx, src_r in enumerate(range(sample_start_row, sample_end_row + 1)):
        tgt_r = box_dest_start + r_idx
        ws.row_dimensions[tgt_r].height = sample_ws.row_dimensions[src_r].height
        
        for c in range(1, 15):
            s = sample_ws.cell(row=src_r, column=c)
            d = ws.cell(row=tgt_r, column=c, value=s.value)
            if s.has_style:
                d.font = Font(name=s.font.name, size=s.font.size, bold=s.font.bold)
                d.fill = PatternFill(fill_type=s.fill.fill_type, start_color=s.fill.start_color)
                d.border = Border(left=s.border.left, right=s.border.right, top=s.border.top, bottom=s.border.bottom)
                d.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

            # 정산 박스 내부 원화 표시 (FCL 31행 / LCL 28행)
            if sheet_name == "LCL" and tgt_r == (28 + offset) and 3 <= c <= 14:
                d.number_format = '"₩"#,##0'
            if sheet_name == "FCL" and tgt_r == (31 + offset) and 3 <= c <= 13:
                d.number_format = '"₩"#,##0'

    # 8. LCL 전용 데이터 매핑
    if sheet_name == "LCL":
        ws.cell(row=27 + offset, column=1, value=last_data_row - 8)
        costs = [ws.cell(row=r, column=14).value for r in range(9, last_data_row + 1) if ws.cell(row=r, column=14).value]
        for i, val in enumerate(costs[:5]):
            target_cell = ws.cell(row=30 + offset, column=4 + i)
            target_cell.value = val
            target_cell.number_format = '"₩"#,##0'

    # 9. 병합 정보 복사
    for m in sample_ws.merged_cells.ranges:
        if sample_start_row <= m.min_row <= sample_end_row:
            new_m = f"{get_column_letter(m.min_col)}{m.min_row + offset}:{get_column_letter(m.max_col)}{m.max_row + offset}"
            try: ws.merge_cells(new_m)
            except: pass

def main():
    try:
        base_path = r'C:\Users\lekyw\파이썬코드\케이물류\케이물류정산'
        target_path = os.path.join(base_path, 'K물류정산.xlsx')
        
        if not os.path.exists(target_path):
            print(f"❌ 파일을 찾을 수 없습니다: {target_path}")
            return

        tgt_wb = openpyxl.load_workbook(target_path)

        for mode in ["FCL", "LCL"]:
            filename = None
            for f in os.listdir(base_path):
                if f"DETAIL MANIFEST {mode}" in f.upper() and f.endswith(".xlsx") and not f.startswith("~$"):
                    filename = os.path.join(base_path, f)
                    break
            
            if filename:
                print(f"🔄 {mode} 시트 동적 정산 처리 중...")
                src_wb = openpyxl.load_workbook(filename, data_only=True)
                src_ws = src_wb[mode]
                if mode in tgt_wb.sheetnames: del tgt_wb[mode]
                new_ws = tgt_wb.create_sheet(mode, 0 if mode == "FCL" else 1)
                
                # 원본 데이터 복사 (1~8행 색깔 및 서식 보존을 위해 전체 복사)
                for r in src_ws.rows:
                    for cell in r:
                        new_cell = new_ws.cell(row=cell.row, column=cell.column, value=cell.value)
                        if cell.has_style:
                            new_cell.font = Font(name=cell.font.name, size=cell.font.size, bold=cell.font.bold)
                            new_cell.fill = PatternFill(fill_type=cell.fill.fill_type, start_color=cell.fill.start_color)
                            new_cell.alignment = Alignment(horizontal=cell.alignment.horizontal, vertical=cell.alignment.vertical, wrap_text=True)
                            new_cell.border = Border(left=cell.border.left, right=cell.border.right, top=cell.border.top, bottom=cell.border.bottom)
                for m in src_ws.merged_cells.ranges: new_ws.merge_cells(str(m))
                
                apply_settlement(tgt_wb, mode, f"{mode}샘플", 14)

        tgt_wb.save(target_path)
        print("✅ 동적 정산 완료! (1-8행 서식 유지 및 데이터 연동)")
        os.startfile(target_path)
        
    except Exception:
        print("\n❌ 오류 발생:")
        traceback.print_exc()
    finally:
        print("\n" + "="*50)
        input("창이 닫히지 않도록 대기 중입니다. 엔터를 누르면 종료됩니다.")

if __name__ == "__main__":
    main()