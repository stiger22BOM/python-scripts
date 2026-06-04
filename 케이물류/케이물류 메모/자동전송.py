import os
import openpyxl
import re
from datetime import datetime, timedelta
from difflib import SequenceMatcher
from openpyxl.utils import range_boundaries
from openpyxl.styles import Alignment

def get_similarity(a, b):
    """6번 규칙: 유사도 90% 이상 확인용"""
    if not a or not b: return 0.0
    return SequenceMatcher(None, a, b).ratio()

def clean_name_for_match(name):
    """상호명 정제 (매칭용)"""
    if not name: return ""
    return re.sub(r'주식회사|\(주\)|주\s*\)|(\(주\s*)', '', str(name)).strip()

def write_with_style(ws, row, col, value, fmt=None):
    """16번 규칙: 데이터 입력 및 가운데 정렬"""
    cell = ws.cell(row=row, column=col)
    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            min_col, min_row, _, _ = range_boundaries(str(merged_range))
            cell = ws.cell(row=row, column=min_col)
            if min_col != col: return
            break
    cell.value = value
    if fmt: cell.number_format = fmt
    cell.alignment = Alignment(horizontal='center', vertical='center')

def get_refined_packing_data(folder, bl):
    """12번 규칙 수정: 단어 10개 미만, 콤마 제거, 영문 전용"""
    res = {"shipper": "", "commodity": ""}
    if not bl: return res
    
    target = next((f for f in os.listdir(folder) if str(bl).strip() in f and f.endswith('.xlsx')), None)
    if not target: return res

    try:
        wb = openpyxl.load_workbook(os.path.join(folder, target), data_only=True)
        ws = next((wb[s] for s in wb.sheetnames if "PACKING" in s.upper()), wb.active)

        # 1. Shipper(AF) 찾기
        for r in range(1, 15):
            for c in [1, 2, 3]:
                if any(k in str(ws.cell(row=r, column=c).value or "").upper() for k in ["SHIPPER", "FROM"]):
                    res["shipper"] = str(ws.cell(row=r+1, column=c).value or "").split('\n')[0].upper()
                    break
            if res["shipper"]: break

        # 2. W열 품명 추출
        words = []
        start_row = 0
        for r in range(1, 20):
            for c in [4, 5]: # D, E열 검색
                cell_val = str(ws.cell(row=r, column=c).value or "").upper()
                if "DESCRIPTION" in cell_val:
                    start_row = r + 1; break
            if start_row: break
        
        if start_row:
            for r in range(start_row, start_row + 30):
                for c in [4, 5]:
                    val = str(ws.cell(row=r, column=c).value or "")
                    # 영문 3자 이상 추출 (영문 이외 제외)
                    matches = re.findall(r'[A-Z]{3,}', val.upper())
                    for m in matches:
                        if m not in words and m not in ["TOTAL", "WEIGHT", "NET", "CBM", "PACKING", "LIST"]:
                            words.append(m)
        
        # 수정사항: 단어 10개 미만, 콤마 없이 공백으로 연결
        res["commodity"] = " ".join(words[:9])[:199]
    except: pass
    return res

def run_automation_v11():
    path = r'C:\Users\lekyw\파이썬코드\케이물류'
    try:
        src_wb = openpyxl.load_workbook(os.path.join(path, '케이물류.xlsx'), data_only=True)
        ptr_wb = openpyxl.load_workbook(os.path.join(path, '거래처.xlsx'), data_only=True)
        tgt_wb = openpyxl.load_workbook(os.path.join(path, '전송1.xlsx'))
        
        src_ws, ptr_ws, tgt_ws = src_wb.active, ptr_wb.active, tgt_wb.active
        p_folder = os.path.join(path, '인패킹')

        # 거래처 DB 로드
        partners = []
        for r in range(8, ptr_ws.max_row + 1):
            if ptr_ws.cell(row=r, column=2).value:
                partners.append({
                    'clean_key': clean_name_for_match(ptr_ws.cell(row=r, column=2).value),
                    'target_name': str(ptr_ws.cell(row=r, column=3).value or "").strip(), # C열 이름
                    'addr': f"{ptr_ws.cell(row=r, column=5).value or ''} {ptr_ws.cell(row=r, column=6).value or ''}".strip(),
                    'biz': str(ptr_ws.cell(row=r, column=9).value or "").replace("-", "")
                })

        today, tomorrow = datetime.now(), datetime.now() + timedelta(days=1)
        
        for i, r_idx in enumerate(range(9, src_ws.max_row + 1)):
            t_row = 4 + i
            bl = src_ws.cell(row=r_idx, column=5).value
            if not bl: continue

            # [1] 인패킹 & 고정값 (12, 15번)
            pk = get_refined_packing_data(p_folder, bl)
            write_with_style(tgt_ws, t_row, 23, pk["commodity"]) # W (공백 구분)
            write_with_style(tgt_ws, t_row, 32, pk["shipper"])   # AF
            write_with_style(tgt_ws, t_row, 33, "CHINA")         # AG
            write_with_style(tgt_ws, t_row, 16, "FOB")           # P
            write_with_style(tgt_ws, t_row, 26, "LCL")           # Z
            write_with_style(tgt_ws, t_row, 20, "GT")            # T

            # [2] 화주 매칭 (수정된 6번: 유사도 90% & C열 추출)
            con_raw = str(src_ws.cell(row=r_idx, column=3).value or "").split('\n')[0].strip()
            con_clean = clean_name_for_match(con_raw)
            f_name, f_addr, f_biz = con_raw, "", ""
            for p in partners:
                if get_similarity(con_clean, p['clean_key']) >= 0.9:
                    f_name, f_addr, f_biz = p['target_name'], p['addr'], p['biz']
                    break
            
            write_with_style(tgt_ws, t_row, 38, f_name) # AL
            write_with_style(tgt_ws, t_row, 39, f_addr) # AM
            write_with_style(tgt_ws, t_row, 41, f_biz)  # AO

            # [3] 순번 및 기본 정보
            write_with_style(tgt_ws, t_row, 1, i + 1)
            write_and_style_dates = lambda c, v, f: write_with_style(tgt_ws, t_row, c, v, f)
            write_and_style_dates(3, today, 'yyyy-mm-dd')
            write_and_style_dates(4, tomorrow, 'yyyy-mm-dd')
            write_with_style(tgt_ws, t_row, 13, bl)
            write_with_style(tgt_ws, t_row, 19, src_ws.cell(row=r_idx, column=6).value) # PCS
            write_with_style(tgt_ws, t_row, 21, src_ws.cell(row=r_idx, column=7).value) # WT
            write_with_style(tgt_ws, t_row, 22, src_ws.cell(row=r_idx, column=8).value) # CBM
            write_with_style(tgt_ws, t_row, 44, "SAME AS CONSIGNEE") # AR

        tgt_wb.save(os.path.join(path, '전송1_최종_품명수정완료.xlsx'))
        print("✅ 12번(품명 10개 미만/콤마제거) 및 6번(유사도 90%) 규칙이 적용되었습니다.")

    except Exception as e:
        print(f"❌ 오류: {e}")

if __name__ == "__main__":
    run_automation_v11()