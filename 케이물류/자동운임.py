import openpyxl
from openpyxl.styles import numbers
import os
import re
import traceback

def clean_num(val):
    """숫자만 남기고 모든 기호 제거 (사업자번호 비교 및 금액 가공용)"""
    if val is None: return ""
    return re.sub(r'[^0-9.]', '', str(val))

def run_process():
    try:
        # 1. 경로 및 파일 설정
        p_main = '전송1_최종_품명수정완료.xlsx'
        p_target = '운임입력.xlsx'
        p_partner = '거래처.xlsx'
        p_history_dir = r'C:\Users\lekyw\파이썬코드\케이물류\운임내역서'

        print("데이터 정합성 검토 및 로딩 중...")
        wb_main = openpyxl.load_workbook(p_main, data_only=True)
        ws_main = wb_main.active
        wb_target = openpyxl.load_workbook(p_target)
        ws_target = wb_target.active
        wb_partner = openpyxl.load_workbook(p_partner, data_only=True)
        ws_partner = wb_partner.active

        # 2. 매핑 정보 (운임코드 및 과세여부)
        item_full_map = {"OF": "OCEAN FREIGHT", "DOC": "DOCUMENT FEE", "COC": "C/O CHARGE"}
        item_code_map = {"OCEAN FREIGHT": "OF", "DOCUMENT FEE": "DOC", "C/O CHARGE": "COC"}
        tax_map = {"OCEAN FREIGHT": "N", "DOCUMENT FEE": "Y", "C/O CHARGE": "N"}

        # 3. 거래처 DB 구축 (사업자번호 I열 기준)
        # H열: 정산처코드, B열: 거래처명(ENG)라고 가정 (B열이 아니면 column 번호를 수정하세요)
        partner_db = {}
        for r in range(2, ws_partner.max_row + 1):
            biz_no = clean_num(ws_partner.cell(row=r, column=9).value) # I열
            acc_code = ws_partner.cell(row=r, column=8).value           # H열 (정산처코드)
            acc_name_eng = ws_partner.cell(row=r, column=2).value       # B열 (거래처명 예시, 필요시 변경)
            
            if biz_no:
                partner_db[biz_no] = {'code': acc_code, 'name': acc_name_eng}

        # 4. 전송1 파일에서 B/L 및 사업자번호 추출
        main_list = []
        for r in range(4, ws_main.max_row + 1):
            m_bl = ws_main.cell(row=r, column=2).value   # B열
            h_bl = ws_main.cell(row=r, column=13).value  # M열
            biz_no = clean_num(ws_main.cell(row=r, column=41).value) # AO열
            if h_bl:
                main_list.append({'m_bl': m_bl, 'h_bl': h_bl, 'biz': biz_no})

        # 5. 운임입력 파일 행 삽입 (BL당 3행)
        ws_target.insert_rows(4, amount=len(main_list) * 3)

        for i, data in enumerate(main_list):
            base_row = 4 + (i * 3)
            # 8번 항목: 사업자번호로 거래처 정보 조회
            p_info = partner_db.get(data['biz'], {'code': '', 'name': ''})

            # 외부 운임내역서 매칭
            matched_items = []
            for filename in os.listdir(p_history_dir):
                if filename.endswith(".xlsx"):
                    try:
                        h_wb = openpyxl.load_workbook(os.path.join(p_history_dir, filename), data_only=True)
                        h_ws = h_wb.active
                        if str(h_ws.cell(row=9, column=7).value).strip() == str(data['h_bl']).strip():
                            for r_off in range(15, 18):
                                code = h_ws.cell(row=r_off, column=1).value
                                amt = h_ws.cell(row=r_off, column=6).value
                                matched_items.append((code, amt))
                            h_wb.close(); break
                        h_wb.close()
                    except: continue

            # 데이터 입력
            for r_idx in range(3):
                row = base_row + r_idx
                ws_target.cell(row=row, column=1).value = "SEA"   # A
                ws_target.cell(row=row, column=2).value = "IMP"   # B
                ws_target.cell(row=row, column=3).value = "AR"    # C
                ws_target.cell(row=row, column=4).value = data['m_bl'] # D
                ws_target.cell(row=row, column=5).value = data['h_bl'] # E
                ws_target.cell(row=row, column=6).value = "H"     # F
                
                # 8번 항목 결과 입력
                ws_target.cell(row=row, column=7).value = p_info['code'] # G 정산처코드
                ws_target.cell(row=row, column=8).value = p_info['name'] # H 거래처명(ENG)

                ws_target.cell(row=row, column=13).value = "KRW"  # M
                ws_target.cell(row=row, column=14).value = 1.00   # N
                ws_target.cell(row=row, column=15).value = "B/L"   # O
                ws_target.cell(row=row, column=16).value = 1      # P

                if len(matched_items) > r_idx:
                    code, amt = matched_items[r_idx]
                    full_name = item_full_map.get(code, code) if code else ""
                    ws_target.cell(row=row, column=9).value = item_code_map.get(full_name, "") # I
                    ws_target.cell(row=row, column=10).value = full_name # J
                    
                    is_tax = tax_map.get(full_name, "N")
                    ws_target.cell(row=row, column=11).value = is_tax # K
                    
                    num_amt = float(clean_num(amt)) if clean_num(amt) else 0
                    
                    # Q, S열 (콤마), R열 (소수점 2자리)
                    for col in [17, 19]:
                        ws_target.cell(row=row, column=col).value = num_amt
                        ws_target.cell(row=row, column=col).number_format = '#,##0'
                    
                    ws_target.cell(row=row, column=18).value = num_amt
                    ws_target.cell(row=row, column=18).number_format = '#,##0.00'

                    # 세액 및 합계
                    vat = (num_amt * 0.1) if is_tax == "Y" else 0
                    if is_tax == "Y": ws_target.cell(row=row, column=12).value = "10%"
                    ws_target.cell(row=row, column=20).value = vat
                    ws_target.cell(row=row, column=20).number_format = '#,##0'
                    ws_target.cell(row=row, column=21).value = num_amt + vat
                    ws_target.cell(row=row, column=21).number_format = '#,##0'

        # 7번 항목: S열 0원 행 삭제 (역순)
        print("공급가액 검증 및 불필요 행 제거 중...")
        for r_del in range(ws_target.max_row, 3, -1):
            if ws_target.cell(row=r_del, column=19).value in [0, None]:
                ws_target.delete_rows(r_del)

        wb_target.save('운임입력_최종본.xlsx')
        print("✅ 모든 조건이 반영된 파일이 생성되었습니다!")

    except Exception:
        print("\n❌ 오류 발생:")
        print(traceback.format_exc())

if __name__ == "__main__":
    run_process()
    input("\n작업 완료. 엔터를 누르면 창이 닫힙니다...")