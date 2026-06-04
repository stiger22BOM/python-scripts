import openpyxl
from openpyxl.styles import Alignment, Font
from datetime import datetime, timedelta
import os
import re
import traceback

def safe_float(value):
    if value is None or value == "": return 0.0
    if isinstance(value, (int, float)): return float(value)
    only_num = re.sub(r'[^0-9.]', '', str(value))
    try: return float(only_num) if only_num else 0.0
    except: return 0.0

def process_logistics_v50():
    FILES = {
        "src": "진성물류_최종보완_전품목.xlsx",
        "target": "전송1.xlsx",
        "partner": "거래처.xlsx",
        "output": "전송1_최종결과_S열수정완료.xlsx"
    }

    try:
        print("🔍 1단계: 진성물류 및 거래처 데이터 정밀 분석 중...")
        if not os.path.exists(FILES["src"]):
            print(f"❌ 오류: '{FILES['src']}' 파일이 없습니다."); return

        wb_src = openpyxl.load_workbook(FILES["src"], data_only=True)
        ws_src = wb_src.active
        
        bl_summary = {}
        bl_order = []
        current_bl = None

        # [진성물류 분석]
        for r in range(3, ws_src.max_row + 1):
            bl_val = ws_src.cell(row=r, column=1).value 
            p_name_raw = ws_src.cell(row=r, column=3).value 
            
            # 주황색 셀(선박 정보) 제외 로직
            if not bl_val and any(k in str(p_name_raw or "") for k in ["Vessel", "VOYAGE", "진성툴", "Water"]):
                break

            if bl_val:
                current_bl = str(bl_val).strip().upper()
                if current_bl not in bl_order: bl_order.append(current_bl)
            
            if not current_bl: continue

            if current_bl not in bl_summary:
                bl_summary[current_bl] = {
                    'box': 0.0, 'kg': 0.0, 'cbm': 0.0, 'eng_desc': "",
                    'shipper': "YIWU HANRUI TRADING CO.,LTD",
                    'kr_name': str(ws_src.cell(row=r, column=2).value or "").strip(),
                    'marks': [], 'items': []
                }
            
            # 수치 데이터 (병합 대응)
            if ws_src.cell(row=r, column=4).value: bl_summary[current_bl]['box'] = safe_float(ws_src.cell(row=r, column=4).value)
            if ws_src.cell(row=r, column=7).value: bl_summary[current_bl]['cbm'] = safe_float(ws_src.cell(row=r, column=7).value)
            if ws_src.cell(row=r, column=11).value: bl_summary[current_bl]['kg'] += safe_float(ws_src.cell(row=r, column=11).value)
            
            # O열 영문품명
            o_val = ws_src.cell(row=r, column=15).value
            if o_val and not bl_summary[current_bl]['eng_desc']: bl_summary[current_bl]['eng_desc'] = str(o_val).strip()

            # M열 쉬퍼 조건
            m_val = str(ws_src.cell(row=r, column=13).value or "").upper()
            if "XINHE" in m_val: bl_summary[current_bl]['shipper'] = "YIWU XINHE IMPORT AND EXPORT CO., LTD."
            elif "HAOSHUO" in m_val: bl_summary[current_bl]['shipper'] = "YIWU HAOSHUO IMPORT AND EXPORT LIMITED"

            if p_name_raw: bl_summary[current_bl]['items'].append(str(p_name_raw))
            if ws_src.cell(row=r, column=8).value: bl_summary[current_bl]['marks'].append(str(ws_src.cell(row=r, column=8).value))

        # [거래처 로드]
        partner_db = {}
        if os.path.exists(FILES["partner"]):
            wb_p = openpyxl.load_workbook(FILES["partner"], data_only=True)
            ws_p = wb_p.active
            for r in range(8, ws_p.max_row + 1):
                name = str(ws_p.cell(row=r, column=2).value or "").strip()
                if name: partner_db[name] = {
                    'en_n': ws_p.cell(row=r, column=3).value, 'en_a': ws_p.cell(row=r, column=5).value,
                    'code': ws_p.cell(row=r, column=8).value, 'biz': ws_p.cell(row=r, column=9).value
                }

        # [전송1 작성]
        print("🔍 2단계: [전송1] 누락된 모든 열(C, D, P, W, Z, AG, AR) 강제 기입 중...")
        wb_target = openpyxl.load_workbook(FILES["target"])
        ws_target = wb_target.active
        
        # 서식 기준
        ref_font = ws_target.cell(row=4, column=13).font
        base_font = Font(name=ref_font.name, size=ref_font.size)
        center_align = Alignment(horizontal='center', vertical='center', wrap_text=True)

        today = datetime.now().strftime('%Y-%m-%d')
        tomorrow = (datetime.now() + timedelta(days=1)).strftime('%Y-%m-%d')
        az4_val = ws_target['AZ4'].value # 기본값

        for i, bl_no in enumerate(bl_order):
            curr_r = 4 + i
            s = bl_summary[bl_no]
            p = partner_db.get(s['kr_name'], {})

            # --- 누락 열 집중 입력 ---
            ws_target.cell(row=curr_r, column=1).value = i + 1            # A열 (연번)
            ws_target.cell(row=curr_r, column=3).value = today            # C열 (날짜1)
            ws_target.cell(row=curr_r, column=4).value = tomorrow         # D열 (날짜2)
            ws_target.cell(row=curr_r, column=13).value = bl_no           # M열 (B/L)
            ws_target.cell(row=curr_r, column=16).value = "FOB"           # P열 (16번)
            ws_target.cell(row=curr_r, column=20).value = "GT"            # T열 (20번)
            
            # W열(23번): 진성 O열 품명이 있으면 넣고, 없으면 AZ4 고정값
            ws_target.cell(row=curr_r, column=23).value = s['eng_desc'] if s['eng_desc'] else az4_val
            
            ws_target.cell(row=curr_r, column=26).value = "LCL"           # Z열 (26번)
            ws_target.cell(row=curr_r, column=33).value = "CHINA"         # AG열 (33번)
            ws_target.cell(row=curr_r, column=44).value = "SAME AS CONSIGNEE" # AR열 (44번)

            # --- 수치 및 정보 ---
            ws_target.cell(row=curr_r, column=19).value = s['box']        # S열
            ws_target.cell(row=curr_r, column=21).value = round(s['kg'], 3) # U열
            ws_target.cell(row=curr_r, column=22).value = round(s['cbm'], 3) # V열
            ws_target.cell(row=curr_r, column=32).value = s['shipper']    # AF열

            # --- 거래처 정보 (AL, AM, AO) ---
            ws_target.cell(row=curr_r, column=37).value = p.get('code')   # AK열
            ws_target.cell(row=curr_r, column=38).value = p.get('en_n')   # AL열
            ws_target.cell(row=curr_r, column=39).value = p.get('en_a')   # AM열
            ws_target.cell(row=curr_r, column=41).value = p.get('biz')    # AO열

            # --- 마크/품명 (AY, AZ) ---
            if s['marks']: ws_target.cell(row=curr_r, column=51).value = "\n".join(list(dict.fromkeys(s['marks'])))
            if s['items']: ws_target.cell(row=curr_r, column=52).value = "\n".join(list(dict.fromkeys(s['items'])))

            # 서식 및 행높이
            ws_target.row_dimensions[curr_r].height = 25
            for c in range(1, 55):
                cell = ws_target.cell(row=curr_r, column=c)
                cell.font = base_font
                cell.alignment = center_align

        wb_target.save(FILES["output"])
        print(f"✨ v5.0 완료! 모든 누락 열이 복구되었습니다.")

    except Exception:
        traceback.print_exc()

if __name__ == "__main__":
    process_logistics_v50()
    input("\n[완료] 결과 파일을 확인하세요.")