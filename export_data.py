import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import MergedCell
import os

def run_debug_export():
    source_file = '진성물류_전체시트_번역.xlsx'
    
    if not os.path.exists(source_file):
        print(f"❌ 원본 파일을 찾을 수 없습니다: {source_file}")
        return

    # data_only=True로 읽어야 수식이 아닌 결과값을 가져옵니다.
    wb_source = openpyxl.load_workbook(source_file, data_only=True)
    
    for sheet_name in wb_source.sheetnames:
        ws_src = wb_source[sheet_name]
        print(f"\n🔍 [{sheet_name}] 시트 스캔 중...")

        row = 3
        while row <= ws_src.max_row:
            shipper = ws_src.cell(row=row, column=2).value # B열 실화주
            
            if shipper:
                shipper = str(shipper).strip()
                print(f"📦 화주 확인: {shipper}")
                
                # 데이터 수집 (품명이 있는 행들 모으기)
                item_data = []
                temp_row = row
                while temp_row <= ws_src.max_row:
                    # 다음 화주가 나오면 중단
                    if temp_row > row and ws_src.cell(row=temp_row, column=2).value:
                        break
                    
                    p_name = ws_src.cell(row=temp_row, column=3).value # C열 품명
                    if p_name:
                        item_data.append({
                            'marks': ws_src.cell(row=temp_row, column=8).value, # H열
                            'desc': p_name, # C열
                            'ctns': ws_src.cell(row=temp_row, column=4).value or 0, # D열
                            'pcs': ws_src.cell(row=temp_row, column=6).value or 0, # F열
                            'price': ws_src.cell(row=temp_row, column=9).value or 0, # I열
                            'kgs': ws_src.cell(row=temp_row, column=11).value or 0, # K열
                            'cbm': ws_src.cell(row=temp_row, column=7).value or 0 # G열
                        })
                    temp_row += 1

                # 결과 입력 시도
                target_file = f"{shipper}.xlsx"
                if os.path.exists(target_file):
                    wb_tgt = openpyxl.load_workbook(target_file)
                    ws_tgt = wb_tgt.active
                    
                    # 데이터가 들어갈 시작 행 찾기 (Descriptions 등의 키워드 아래)
                    fill_start = 10 # 기본값
                    for r in range(1, 20):
                        if "Description" in str(ws_tgt.cell(r, 2).value):
                            fill_start = r + 1
                            break
                    
                    # ⚠️ 기존 데이터 지우기 (초기화)
                    # TOTAL 행 전까지 데이터를 깨끗이 지워야 결과가 바뀐 게 보입니다.
                    for r in range(fill_start, fill_start + 20):
                        for c in range(1, 10):
                            if "TOTAL" not in str(ws_tgt.cell(r, 2).value):
                                ws_tgt.cell(r, c).value = None

                    # 데이터 입력
                    for i, d in enumerate(item_data):
                        curr = fill_start + i
                        ws_tgt.cell(curr, 1).value = d['marks']
                        ws_tgt.cell(curr, 2).value = d['desc']
                        ws_tgt.cell(curr, 3).value = d['ctns']
                        ws_tgt.cell(curr, 4).value = d['pcs']
                        ws_tgt.cell(curr, 5).value = d['price']
                        ws_tgt.cell(curr, 6).value = f"=D{curr}*E{curr}" # Amount
                        ws_tgt.cell(curr, 7).value = d['kgs']
                        ws_tgt.cell(curr, 8).value = d['cbm']
                    
                    # 파일 저장 (덮어쓰기 테스트를 위해 _완료 없이 저장해봅니다)
                    output_path = f"{shipper}_결과확인.xlsx"
                    wb_tgt.save(output_path)
                    print(f"   ✅ {output_path} 생성 완료 (품목 {len(item_data)}개)")
                
                row = temp_row
            else:
                row += 1

run_debug_export()
input("\n[확인 후 엔터]")