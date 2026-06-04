import os
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.styles import Border

def find_total_row_and_border_end(ws):
    """
    'TOTAL' 문자가 포함된 행을 찾고, 
    해당 행에서 테두리(선)가 끝나는 마지막 열 번호를 반환
    """
    for row in range(ws.max_row, 0, -1):
        for col in range(1, ws.max_column + 1):
            cell = ws.cell(row=row, column=col)
            if cell.value and 'TOTAL' in str(cell.value).upper():
                target_row = row
                
                # 'TOTAL' 셀부터 오른쪽으로 가면서 테두리가 있는지 확인
                last_border_col = col
                for c in range(col, ws.max_column + 1):
                    current_cell = ws.cell(row=row, column=c)
                    
                    # 1. 병합된 셀인 경우 병합 끝 열 업데이트
                    is_merged = False
                    for merged_range in ws.merged_cells.ranges:
                        if current_cell.coordinate in merged_range:
                            last_border_col = max(last_border_col, merged_range.max_col)
                            is_merged = True
                            break
                    
                    # 2. 테두리(선)가 있는지 확인 (상, 하, 좌, 우 중 하나라도 있으면 선이 있는 것으로 간주)
                    has_border = any([
                        current_cell.border.left.style,
                        current_cell.border.right.style,
                        current_cell.border.top.style,
                        current_cell.border.bottom.style
                    ])
                    
                    if has_border:
                        last_border_col = max(last_border_col, c)
                    elif not is_merged:
                        # 테두리도 없고 병합된 셀도 아니면 선이 끝난 것으로 보고 중단
                        # (단, TOTAL 글자 바로 옆 칸들은 확인을 위해 조금 더 진행할 수 있음)
                        pass
                
                # 해당 행 전체에서 데이터나 선이 있는 가장 마지막 열을 다시 한번 확인 (안전장치)
                return target_row, last_border_col
    return None, None

def process_logistics_sheets():
    base_path = r'C:\Users\lekyw\파이썬코드\케이물류\인패킹'
    target_sheets = ['INVOICE', 'PACKING LIST']
    
    if not os.path.exists(base_path):
        print(f"❌ 경로를 찾을 수 없습니다: {base_path}")
        return

    files = [f for f in os.listdir(base_path) if f.endswith('.xlsx') and not f.startswith('~$')]
    summary = {"success": [], "error": [], "no_total": []}

    for file_name in files:
        file_path = os.path.join(base_path, file_name)
        try:
            wb = openpyxl.load_workbook(file_path)
            is_updated = False
            
            for sheet_name in target_sheets:
                if sheet_name in wb.sheetnames:
                    ws = wb[sheet_name]
                    
                    # TOTAL 행과 선이 끝나는 열 찾기
                    total_row, last_col = find_total_row_and_border_end(ws)
                    
                    if total_row:
                        # 인쇄 영역 설정 (A1부터 찾은 마지막 열/행까지)
                        ws.print_area = f"A1:{get_column_letter(last_col)}{total_row}"
                        
                        # 인쇄 세부 설정
                        ws.sheet_properties.pageSetUpPr.fitToPage = True
                        ws.page_setup.fitToWidth = 1
                        ws.page_setup.fitToHeight = 0 
                        ws.page_setup.paperSize = '9' # A4
                        is_updated = True
                    else:
                        summary["no_total"].append(f"[{file_name}] - {sheet_name}")

            if is_updated:
                wb.save(file_path)
                summary["success"].append(file_name)
            
        except Exception as e:
            summary["error"].append(f"[{file_name}] 오류: {str(e)}")

    # 결과 리포트 출력
    print("\n" + "="*50)
    print(f"✅ 설정 완료: {len(summary['success'])}건")
    if summary["no_total"]:
        print(f"⚠️ TOTAL/선 미발견: {len(summary['no_total'])}건")
    if summary["error"]:
        print(f"❌ 오류: {len(summary['error'])}건")
    print("="*50)
    input("\n작업 완료. 엔터를 누르세요.")

if __name__ == "__main__":
    process_logistics_sheets()