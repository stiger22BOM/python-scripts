import openpyxl
import re
import os

# --- 설정값 분리 ---
FILES = {
    "trans": "전송1_최종결과_S열수정완료.xlsx",
    "jin": "진성물류_최종보완_전품목.xlsx",
    "partner": "거래처.xlsx",
    "target": "운임입력.xlsx",
    "output": "운임입력_최종본_수정완료.xlsx"
}

def safe_float(value):
    if value in (None, ""): return 0.0
    if isinstance(value, (int, float)): return float(value)
    num = re.sub(r'[^0-9.]', '', str(value))
    try: return float(num) if num else 0.0
    except: return 0.0

def clean_key(val):
    return str(val or "").strip().upper()

def get_partner_db(filename):
    """거래처 파일: H열(정산처코드)을 키로 하여 B열(한글 거래처명) 추출"""
    if not os.path.exists(filename):
        raise FileNotFoundError(f"⚠️ '{filename}' 파일이 작업 폴더에 없습니다.")
    wb = openpyxl.load_workbook(filename, data_only=True)
    ws = wb.active
    db = {}
    
    # 8행부터 데이터 읽기
    for row in ws.iter_rows(min_row=8, values_only=True):
        if len(row) < 8: continue
        p_kr_name = str(row[1] or "").strip() # B열: 한글 거래처명
        p_code = clean_key(row[7])            # H열: 정산처코드 ⭐매칭 키로 사용
        
        if p_code:
            db[p_code] = p_kr_name
    return db

def get_jin_mani_db(filename):
    """진성물류 파일 중 시트명에 '매니'가 포함된 시트 데이터 추출"""
    if not os.path.exists(filename):
        raise FileNotFoundError(f"⚠️ '{filename}' 파일이 작업 폴더에 없습니다.")
        
    wb = openpyxl.load_workbook(filename, data_only=True)
    db = {}
    mani_sheet_count = 0
    
    print(f"\n📢 [시트 스캔] '진성물류' 파일 내부 모든 시트 목록: {wb.sheetnames}")
    
    for sheet_name in wb.sheetnames:
        if not re.search(r'매니', sheet_name):
            continue
            
        print(f"  -> 🎯 매니 포함 시트 매칭 성공: [{sheet_name}] 데이터 추출 시작")
        mani_sheet_count += 1
        ws = wb[sheet_name]
        data = list(ws.values)
        if len(data) < 3: continue 
        
        for row in data[2:]:
            if len(row) < 14: continue
            
            bl_val = clean_key(row[2]) # C열 B/L 번호
            if not bl_val: continue
            
            # J~N열 금액 파싱
            ofc_amt = safe_float(row[9])   # J열: OFC
            hdc_amt = safe_float(row[10])  # K열: HDC
            coc_amt = safe_float(row[11])  # L열: COC
            otc_amt = safe_float(row[12]) + safe_float(row[13]) # M열 + N열: OTC
            
            if bl_val not in db:
                db[bl_val] = {'OFC': 0.0, 'HDC': 0.0, 'COC': 0.0, 'OTC': 0.0}
            
            db[bl_val]['OFC'] += ofc_amt
            db[bl_val]['HDC'] += hdc_amt
            db[bl_val]['COC'] += coc_amt
            db[bl_val]['OTC'] += otc_amt
            
    print(f"📢 [스캔 완료] 총 {mani_sheet_count}개의 '매니' 관련 시트를 로드했습니다.\n")
    return db

def process_shipping_rates_v48():
    print(f"🚀 [운임입력] 프로세스 시작 (ver 4.8 - AK열 정산처코드 기반 정밀 매칭)")
    try:
        # 파일 존재 유무 사전 점검
        for key, fname in FILES.items():
            if key != "output" and not os.path.exists(fname):
                raise FileNotFoundError(f"필수 파일이 없습니다: {fname}")

        partner_db = get_partner_db(FILES["partner"])
        jin_db = get_jin_mani_db(FILES["jin"])
        
        wb_s = openpyxl.load_workbook(FILES["trans"], data_only=True)
        ws_s = wb_s.active
        
        wb_t = openpyxl.load_workbook(FILES["target"])
        ws_t = wb_t.active
        
        # 기존 데이터 초기화 (4행부터 끝까지 삭제)
        if ws_t.max_row >= 4: 
            ws_t.delete_rows(4, ws_t.max_row)

        curr_r = 4
        match_count = 0
        
        # 전송 파일 순회 (4행부터 시작)
        for row in ws_s.iter_rows(min_row=4, values_only=True):
            if len(row) < 37: continue  # AK열까지 데이터가 있는지 보장하기 위함
            
            m_bl = str(row[1] or "").strip()       # B열 -> M.B/L 번호
            h_bl = clean_key(row[12])              # M열 -> H.B/L 번호
            
            if not h_bl: continue
            
            # ⭐ 전송 파일의 AK열 (37번째 열, 인덱스 36) -> 정산처코드 추출
            trans_partner_code = clean_key(row[36]) 
            
            # 진성 '매니' 데이터에 존재하는 H.B/L일 때만 매칭 진행
            if h_bl in jin_db:
                j = jin_db[h_bl]
                match_count += 1
                
                # 금액이 존재하는 항목만 비용 리스트 구축
                charges = []
                if j['OFC'] > 0: charges.append(('OCEAN FREIGHT', 'OFC', 'N', j['OFC']))
                if j['HDC'] > 0: charges.append(('HANDLING CHARGE', 'HDC', 'Y', j['HDC']))
                if j['COC'] > 0: charges.append(('C/O CHARGE', 'COC', 'N', j['COC']))
                if j['OTC'] > 0: charges.append(('OTHER CHARGE', 'OTC', 'N', j['OTC']))

                # 거래처 파일 매칭 연계 (정산처코드로 한글 거래처명 조회)
                # 만약 거래처 파일에 해당하는 코드가 없으면 코드 자체를 이름 자리에 기본값 분배
                partner_kr_name = partner_db.get(trans_partner_code, "")

                # 동일 비엘 정보 항목별로 행 생성하여 연속 기입
                for name, code, tax, amt in charges:
                    tax_val = (amt * 0.1) if tax == 'Y' else 0
                    total_amt = amt + tax_val
                    
                    # 로우 데이터 구성
                    # index 6 (G열) = trans_partner_code / index 7 (H열) = partner_kr_name
                    row_data = [
                        "SEA", "IMP", "AR", m_bl, h_bl, "H", trans_partner_code, partner_kr_name,
                        code, name, tax, "10%" if tax == 'Y' else "", "KRW", 1.0, "B/L", 1,
                        amt, amt, amt, tax_val, total_amt
                    ]
                    
                    # 데이터 쓰기 및 콤마 서식 세팅
                    for c_idx, value in enumerate(row_data, 1):
                        cell = ws_t.cell(row=curr_r, column=c_idx)
                        cell.value = value
                        
                        # Q열(17)부터 U열(21)까지는 3자리 콤마 회계 서식 적용
                        if 17 <= c_idx <= 21:
                            cell.number_format = '#,##0'
                            
                    curr_r += 1

        wb_t.save(FILES["output"])
        print(f"✨ 작업 완료! 생성파일: {FILES['output']}")
        print(f"📊 총 매칭 성공 및 입력된 B/L 개수: {match_count}개")

    except Exception as e:
        print("\n❌❌❌ 에러가 발생하여 작업을 중단했습니다 ❌❌❌")
        print(f"에러 내용: {e}")
        import traceback
        traceback.print_exc()
    
    print("\n---------------------------------------------------")
    input("[종료하려면 엔터 키를 누르세요...]")

if __name__ == "__main__":
    process_shipping_rates_v48()