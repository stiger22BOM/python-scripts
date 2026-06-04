import os
import re
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from pypdf import PdfReader

def normalize_name(name):
    """업체명에서 공백, 대소문자, 공통 수식어(CO.,LTD 등)를 제거하여 비교용 텍스트 생성"""
    if not name:
        return ""
    # 1. 대문자 변환
    name = str(name).upper()
    # 2. 공통 수식어 제거 (정규표현식)
    name = re.sub(r'\(.*?\)', '', name) # 괄호와 그 안의 내용 제거
    name = re.sub(r'CO\.,?\s*LTD\.?|LTD\.?|CO\.?\s*LTD|INC\.?|CORP\.?|COMPANY', '', name)
    # 3. 특수문자 및 공백 제거
    name = re.sub(r'[^A-Z0-9가-힣]', '', name)
    return name.strip()

def load_customer_lookup(file_path):
    """거래처 파일에서 정규화된 상호를 키로 하여 데이터 로드"""
    lookup = {}
    if not os.path.exists(file_path):
        print(f"경고: {file_path} 파일을 찾을 수 없습니다.")
        return lookup
    
    wb = load_workbook(file_path, data_only=True)
    ws = wb.active
    # C(3번째), H(8번째), I(9번째) 열 기준 (1-based index)
    for row in ws.iter_rows(min_row=2, values_only=True):
        raw_name = row[2] # C열
        if raw_name:
            norm_name = normalize_name(raw_name)
            lookup[norm_name] = {
                "code": row[7] if row[7] else "",   # H열 정산처코드
                "biz_no": row[8] if row[8] else "" # I열 사업자번호
            }
    return lookup

def extract_bl_data_final(pdf_path):
    try:
        reader = PdfReader(pdf_path)
        text_lines = [line.strip() for page in reader.pages for line in page.extract_text().split('\n') if line.strip()]
        full_text = " ".join(text_lines)
        
        data = {k: "" for k in ["bl_no", "vessel", "voy", "qty", "weight", "cbm", "shipper", "consignee", "consignee_addr"]}

        # B/L No. 추출
        bl_patterns = [r'(ZHINX[0-9A-Z]+)', r'(PSSE[0-9A-Z]+)', r'(XHF[0-9A-Z]+)', r'(COHEAR[0-9A-Z]+)', r'(GH[0-9A-Z]+)', r'(CST[0-9A-Z]+)']
        for p in bl_patterns:
            match = re.search(p, full_text)
            if match:
                data["bl_no"] = match.group(1)
                break

        # Vessel & Voyage
        vv_match = re.search(r'(XIN XIANG XUE LAN|A ROKKO|SKY TIARA|CONTSHIP\s+[A-Z]+)\s+([0-9A-Z]{4,})', full_text, re.I)
        if vv_match:
            data["vessel"] = vv_match.group(1).strip()
            data["voy"] = vv_match.group(2).strip()

        # Shipper & Consignee
        if len(text_lines) > 0:
            data["shipper"] = text_lines[0]
            for i, line in enumerate(text_lines):
                if i > 1 and ("LTD" in line or "CO." in line) and data["shipper"] not in line:
                    if "SAME AS" not in line and "BOMYOUNG" not in line and "NHF" not in line:
                        data["consignee"] = line.strip()
                        data["consignee_addr"] = " ".join(text_lines[i+1:i+3])
                        break

        # Quantity (S열) - PALLET 무시하고 숫자만 추출
        qty_match = re.search(r'(\d+)\s*(CARTONS|PALLET|PALLETS|PKGS|CTNS|PCS)', full_text, re.I)
        if qty_match:
            data["qty"] = qty_match.group(1)

        # Weight & CBM
        weight_match = re.search(r'([\d.]+)\s*KGS', full_text, re.I)
        cbm_match = re.search(r'([\d.]+)\s*CBM', full_text, re.I)
        if weight_match: data["weight"] = weight_match.group(1)
        if cbm_match: data["cbm"] = cbm_match.group(1)

        return data
    except Exception as e:
        print(f"오류: {e}")
        return None

def run_automation():
    source_dir = "./신해풍비엘"
    template_file = "전송1.xlsx"
    customer_file = "거래처.xlsx"
    
    customer_db = load_customer_lookup(customer_file)
    wb = load_workbook(template_file)
    ws = wb.active
    align_style = Alignment(horizontal='center', vertical='center', wrap_text=True)

    today = datetime.now().strftime("%Y-%m-%d")
    tomorrow = (datetime.now() + timedelta(days=1)).strftime("%Y-%m-%d")
    current_row = 4
    seq = 1
    
    pdf_files = [f for f in os.listdir(source_dir) if f.lower().endswith('.pdf')]
    
    for pdf_file in pdf_files:
        info = extract_bl_data_final(os.path.join(source_dir, pdf_file))
        if not info: continue
        
        # 화주명 정규화 후 거래처 파일에서 검색
        norm_consignee = normalize_name(info["consignee"])
        cust_info = customer_db.get(norm_consignee, {"code": "", "biz_no": ""})
        
        mapping = {
            'A': seq, 'C': today, 'D': tomorrow,
            'F': info["vessel"], 'G': info["voy"], 'M': info["bl_no"],
            'S': info["qty"], 'T': "GT", 'U': info["weight"],
            'V': info["cbm"], 'W': "", 'Z': "LCL",
            'AF': info["shipper"], 'AG': "CHINA",
            'AK': cust_info["code"],   # 정산처코드 (H열)
            'AL': info["consignee"],   # 화주명
            'AM': info["consignee_addr"],
            'AO': cust_info["biz_no"], # 사업자번호 (I열)
            'AR': "SAME AS CONSIGNEE"
        }

        for col, val in mapping.items():
            cell = ws[f'{col}{current_row}']
            cell.value = val
            cell.alignment = align_style

        print(f"[{seq}] {pdf_file} 완료 (매칭: {'성공' if cust_info['code'] else '실패'})")
        current_row += 1
        seq += 1

    output_path = f"전송1_지능형매칭_{datetime.now().strftime('%m%d_%H%M')}.xlsx"
    wb.save(output_path)
    print(f"\n✅ 작업 완료: {output_path}")

if __name__ == "__main__":
    run_automation()