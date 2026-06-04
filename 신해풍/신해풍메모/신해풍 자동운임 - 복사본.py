import openpyxl
import os
import traceback
import re
from datetime import datetime

def normalize(text):
    """비교를 위해 숫자만 남기거나 공백/특수문자 제거"""
    if not text: return ""
    return re.sub(r'[^A-Z0-9가-힣]', '', str(text).upper().strip())

def run_freight_task():
    try:
        # [설정] 기본 경로
        base_path = r'C:\Users\lekyw\파이썬코드\신해풍'
        path_sh = os.path.join(base_path, '신해풍.xlsx')
        path_un_template = os.path.join(base_path, '운임입력.xlsx')
        path_gr = os.path.join(base_path, '거래처.xlsx')
        
        # [수정] 전송1_지능형매칭 파일 자동 검색
        js_keyword = "전송1_지능형매칭"
        js_files = [f for f in os.listdir(base_path) if js_keyword in f and f.endswith('.xlsx')]
        
        if not js_files:
            print(f"❌ 오류: '{js_keyword}' 문구가 포함된 파일을 찾을 수 없습니다.")
            return
        
        # 가장 최근 파일을 선택
        js_filename = sorted(js_files)[-1]
        path_js = os.path.join(base_path, js_filename)
        print(f"📢 참조 파일 확인: '{js_filename}'")

        now = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_filename = f'운임입력_결과_{now}.xlsx'
        path_output = os.path.join(base_path, output_filename)

        print("1. 파일 로딩 및 데이터 분석 시작...")
        wb_sh = openpyxl.load_workbook(path_sh, data_only=True)
        ws_sh = wb_sh.active
        wb_js = openpyxl.load_workbook(path_js, data_only=True)
        ws_js = wb_js.active
        wb_gr = openpyxl.load_workbook(path_gr, data_only=True)
        ws_gr = wb_gr.active
        wb_un = openpyxl.load_workbook(path_un_template)
        ws_un = wb_un.active

        # [사전준비 1] 거래처.xlsx: H열(코드) 기준 B열(상호) 맵핑
        code_to_name = {}
        for r in range(2, ws_gr.max_row + 1):
            c_name = ws_gr.cell(row=r, column=2).value   # B열: 상호명
            c_code = ws_gr.cell(row=r, column=8).value   # H열: 정산처코드
            if c_code:
                code_to_name[normalize(c_code)] = str(c_name).strip() if c_name else ""

        # [사전준비 2] 전송1_지능형매칭: M열(HBL) 기준 AK열(정산처코드) 맵핑
        js_mapping = {}
        for r in range(4, ws_js.max_row + 1):
            hbl = ws_js.cell(row=r, column=13).value      # M열: HBL
            ak_val = ws_js.cell(row=r, column=37).value   # AK열: 정산처코드
            if hbl:
                js_mapping[str(hbl).strip()] = ak_val

        # M B/L NO 추출 (신해풍 파일 C7)
        m_bl_raw = ws_sh.cell(row=7, column=3).value
        m_bl_no = str(m_bl_raw).split('/')[0].strip() if m_bl_raw else ""

        costs_config = [
            (9, 'OF', 'OCEAN FREIGHT', 'KRW', 'N'),
            (11, 'OF', 'OCEAN FREIGHT', 'USD', 'N'),
            (10, 'HCA', 'HANDLING CHARGE', 'USD', 'Y'),
            (12, 'OTC', 'OTHER CHARGE', 'USD', 'N')
        ]

        target_row = 4
        sh_row = 10
        print(f"2. G열(코드) 및 H열(상호) 정밀 매칭 진행 중...")

        while ws_sh.cell(row=sh_row, column=1).value:
            hbl_sh = str(ws_sh.cell(row=sh_row, column=1).value).strip()
            
            # --- 매칭 로직 ---
            # 1. 지능형매칭 파일의 AK열에서 코드 추출
            target_code = js_mapping.get(hbl_sh, "")
            
            # 2. 추출한 코드로 거래처 파일에서 상호명 추출
            target_name = ""
            if target_code:
                target_name = code_to_name.get(normalize(target_code), "거래처미등록")
            else:
                target_name = "매칭코드누락"

            for col_idx, code, name, currency, tax_yn in costs_config:
                amount_raw = ws_sh.cell(row=sh_row, column=col_idx).value
                try:
                    if amount_raw is None or float(amount_raw) == 0: continue
                    amount = float(amount_raw)
                except: continue

                # 운임입력 파일 데이터 입력
                ws_un.cell(row=target_row, column=1).value = "SEA"
                ws_un.cell(row=target_row, column=2).value = "IMP"
                ws_un.cell(row=target_row, column=3).value = "AR"
                ws_un.cell(row=target_row, column=4).value = m_bl_no
                ws_un.cell(row=target_row, column=5).value = hbl_sh
                ws_un.cell(row=target_row, column=6).value = "H"
                
                # G열: 정산처코드 / H열: 상호명
                ws_un.cell(row=target_row, column=7).value = target_code
                ws_un.cell(row=target_row, column=8).value = target_name
                
                # 나머지 고정 항목
                ws_un.cell(row=target_row, column=9).value = code
                ws_un.cell(row=target_row, column=10).value = name
                ws_un.cell(row=target_row, column=11).value = tax_yn
                ws_un.cell(row=target_row, column=13).value = currency
                ws_un.cell(row=target_row, column=15).value = "B/L"
                ws_un.cell(row=target_row, column=16).value = 1
                if tax_yn == 'Y': ws_un.cell(row=target_row, column=12).value = "10%"
                if currency == "KRW": ws_un.cell(row=target_row, column=14).value = 1.00
                ws_un.cell(row=target_row, column=18).value = amount
                
                # 계산 수식
                formula_s = f"=R{target_row}*N{target_row}*P{target_row}"
                ws_un.cell(row=target_row, column=19).value = formula_s
                ws_un.cell(row=target_row, column=17).value = formula_s
                ws_un.cell(row=target_row, column=20).value = f"=S{target_row}*0.1" if tax_yn == 'Y' else 0
                ws_un.cell(row=target_row, column=21).value = f"=S{target_row}+T{target_row}"

                target_row += 1
            sh_row += 1

        wb_un.save(path_output)
        print(f"✅ 작업 완료! 참조파일: {js_filename}")
        print(f"📄 결과파일: {output_filename}")

    except Exception:
        traceback.print_exc()

if __name__ == "__main__":
    run_freight_task()
    input("\n엔터를 누르면 종료됩니다...")