import openpyxl
import os
import traceback
from datetime import datetime
from fuzzywuzzy import process

def run_freight_task():
    try:
        base_path = r'C:\Users\lekyw\파이썬코드\신해풍'
        path_sh = os.path.join(base_path, '신해풍.xlsx')
        path_un_template = os.path.join(base_path, '운임입력.xlsx')
        path_js = os.path.join(base_path, '전송1.xlsx')
        path_gr = os.path.join(base_path, '거래처.xlsx')

        now = datetime.now().strftime('%Y%m%d_%H%M%S')
        output_filename = f'운임입력_결과_{now}.xlsx'
        path_output = os.path.join(base_path, output_filename)

        print("1. 파일 로딩 및 거래처/전송 데이터 분석 중...")
        wb_sh = openpyxl.load_workbook(path_sh, data_only=True)
        ws_sh = wb_sh.active
        wb_js = openpyxl.load_workbook(path_js, data_only=True)
        ws_js = wb_js.active
        wb_gr = openpyxl.load_workbook(path_gr, data_only=True)
        ws_gr = wb_gr.active
        wb_un = openpyxl.load_workbook(path_un_template)
        ws_un = wb_un.active

        # [사전준비] 거래처.xlsx 데이터 (B열: 업체명, H열: 정산처코드/내용)
        client_mapping = {}
        client_names = []
        for r in range(8, ws_gr.max_row + 1):
            name = ws_gr.cell(row=r, column=2).value
            h_val = ws_gr.cell(row=r, column=8).value # H열 데이터
            if name:
                clean_name = str(name).strip().upper()
                client_mapping[clean_name] = h_val
                client_names.append(clean_name)

        # [사전준비] 전송1.xlsx 데이터 (HBL별 정산처명)
        js_data = {}
        for r in range(4, ws_js.max_row + 1):
            hbl = str(ws_js.cell(row=r, column=13).value).strip() if ws_js.cell(row=r, column=13).value else ""
            if hbl:
                js_data[hbl] = ws_js.cell(row=r, column=37).value # AK열

        # M B/L NO 추출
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
        print(f"2. F열 'H' 입력 및 G열 매핑 작업 중...")

        while ws_sh.cell(row=sh_row, column=1).value:
            hbl_sh = str(ws_sh.cell(row=sh_row, column=1).value).strip()
            shipper_name_sh = str(ws_sh.cell(row=sh_row, column=3).value).strip() if ws_sh.cell(row=sh_row, column=3).value else ""
            
            # G열에 들어갈 거래처 파일 H열 내용 찾기
            vendor_name_candidate = js_data.get(hbl_sh)
            if not vendor_name_candidate and shipper_name_sh:
                match = process.extractOne(shipper_name_sh.upper(), client_names)
                if match and match[1] >= 85:
                    vendor_name_candidate = match[0]
            
            # 최종 거래처 H열 값 확정
            final_g_value = ""
            if vendor_name_candidate:
                lookup_name = str(vendor_name_candidate).strip().upper()
                final_g_value = client_mapping.get(lookup_name, "")
                if not final_g_value:
                    match_h = process.extractOne(lookup_name, client_names)
                    if match_h and match_h[1] >= 95:
                        final_g_value = client_mapping.get(match_h[0], "")

            for col_idx, code, name, currency, tax_yn in costs_config:
                amount_raw = ws_sh.cell(row=sh_row, column=col_idx).value
                try:
                    if amount_raw is None: continue
                    amount = float(amount_raw)
                    if amount == 0: continue
                except: continue

                # 데이터 입력
                ws_un.cell(row=target_row, column=1).value = "SEA"   # A
                ws_un.cell(row=target_row, column=2).value = "IMP"   # B
                ws_un.cell(row=target_row, column=3).value = "AR"    # C
                ws_un.cell(row=target_row, column=4).value = m_bl_no # D
                ws_un.cell(row=target_row, column=5).value = hbl_sh # E
                
                # --- 수정 확인: F열에 "H" 입력 ---
                ws_un.cell(row=target_row, column=6).value = "H"     # F
                
                # G열: 거래처 파일 H열에서 가져온 내용
                ws_un.cell(row=target_row, column=7).value = final_g_value 
                # H열: 신해풍 파일 화주명
                ws_un.cell(row=target_row, column=8).value = shipper_name_sh
                
                # I, J, K, L, M, N, O, P 열 (코드 및 고정값)
                ws_un.cell(row=target_row, column=9).value = code
                ws_un.cell(row=target_row, column=10).value = name
                ws_un.cell(row=target_row, column=11).value = tax_yn
                ws_un.cell(row=target_row, column=13).value = currency
                ws_un.cell(row=target_row, column=15).value = "B/L"
                ws_un.cell(row=target_row, column=16).value = 1
                
                if tax_yn == 'Y': ws_un.cell(row=target_row, column=12).value = "10%"
                if currency == "KRW": ws_un.cell(row=target_row, column=14).value = 1.00
                
                # Q, R, S, T, U 열 (수식 및 단가)
                ws_un.cell(row=target_row, column=18).value = amount
                ws_un.cell(row=target_row, column=18).number_format = '#,##0.00'
                
                formula_s = f"=R{target_row}*N{target_row}*P{target_row}"
                ws_un.cell(row=target_row, column=19).value = formula_s
                ws_un.cell(row=target_row, column=17).value = formula_s
                
                if tax_yn == 'Y': 
                    ws_un.cell(row=target_row, column=20).value = f"=S{target_row}*0.1"
                else: 
                    ws_un.cell(row=target_row, column=20).value = 0
                
                ws_un.cell(row=target_row, column=21).value = f"=S{target_row}+T{target_row}"

                target_row += 1
            sh_row += 1

        wb_un.save(path_output)
        print(f"✅ F열 'H' 입력 및 G열 매핑 완료! 파일: {output_filename}")

    except Exception:
        traceback.print_exc()

if __name__ == "__main__":
    run_freight_task()
    input("\n작업 완료. 엔터를 누르면 종료됩니다...")