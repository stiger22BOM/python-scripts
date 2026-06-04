import openpyxl
from openpyxl.styles import Alignment
from datetime import datetime, timedelta
import os
import traceback
# fuzzywuzzy 대신 RapidFuzz 사용 (pip install rapidfuzz 필요)
from rapidfuzz import process, utils 

def run_task():
    try:
        # 1. 경로 설정 (실행 파일 위치 기준)
        base_path = os.getcwd() 
        path_sh = os.path.join(base_path, '신해풍.xlsx')
        path_js_template = os.path.join(base_path, '전송1.xlsx') # 템플릿 파일
        path_gr = os.path.join(base_path, '거래처.xlsx')

        print("1. 파일 로딩 및 준비 중...")
        wb_sh = openpyxl.load_workbook(path_sh, data_only=True)
        ws_sh = wb_sh.active
        
        # 결과 저장을 위한 템플릿 로드
        wb_js = openpyxl.load_workbook(path_js_template)
        ws_js = wb_js.active
        
        wb_gr = openpyxl.load_workbook(path_gr, data_only=True)
        ws_gr = wb_gr.active

        # M B/L NO 추출 (7행 C열)
        m_bl_raw = ws_sh.cell(row=7, column=3).value
        m_bl_no = str(m_bl_raw).split('/')[0].strip() if m_bl_raw else ""

        # 데이터 개수 파악 (신해풍 A열 10행부터)
        h_bl_rows = []
        curr = 10
        while ws_sh.cell(row=curr, column=1).value:
            h_bl_rows.append(curr)
            curr += 1
        data_count = len(h_bl_rows)

        now = datetime.now()
        today = now.strftime('%Y-%m-%d')
        tomorrow = (now + timedelta(days=1)).strftime('%Y-%m-%d')
        # 파일명 뒤에 붙일 타임스탬프 (예: 20260410_1530)
        timestamp = now.strftime('%Y%m%d_%H%M')

        # 거래처 데이터 정제
        client_data = []
        for r in range(8, ws_gr.max_row + 1):
            name = ws_gr.cell(row=r, column=2).value
            if name:
                clean_name = str(name).strip().upper()
                client_data.append({
                    'search_name': clean_name,
                    'C': ws_gr.cell(row=r, column=3).value,
                    'E': ws_gr.cell(row=r, column=5).value,
                    'I': ws_gr.cell(row=r, column=9).value,
                    'H': ws_gr.cell(row=r, column=8).value
                })
        client_search_list = [c['search_name'] for c in client_data]

        print(f"2. 총 {data_count}개의 행 매핑 및 고정값 입력 시작...")
        
        center_alignment = Alignment(horizontal='center', vertical='center')

        for i in range(data_count):
            sh_row = 10 + i
            js_row = 4 + i
            
            # 기본 데이터 매핑
            ws_js.cell(row=js_row, column=1).value = i + 1  # A열: 순번
            ws_js.cell(row=js_row, column=2).value = m_bl_no # B열
            ws_js.cell(row=js_row, column=3).value = today   # C열
            ws_js.cell(row=js_row, column=4).value = tomorrow # D열
            
            # 수량 및 HBL 데이터
            ws_js.cell(row=js_row, column=13).value = ws_sh.cell(row=sh_row, column=1).value # M열
            ws_js.cell(row=js_row, column=19).value = ws_sh.cell(row=sh_row, column=5).value # S열
            ws_js.cell(row=js_row, column=21).value = ws_sh.cell(row=sh_row, column=6).value # U열
            ws_js.cell(row=js_row, column=22).value = ws_sh.cell(row=sh_row, column=7).value # V열
            
            # --- 고정값 입력 (요청 사항 반영) ---
            ws_js.cell(row=js_row, column=16).value = "FOB"                  # P열 (16번)
            ws_js.cell(row=js_row, column=26).value = "LCL"                  # Z열 (26번)
            ws_js.cell(row=js_row, column=44).value = "SAME AS CONSIGNEE"    # AR열 (44번)
            
            # 기존 고정값
            ws_js.cell(row=js_row, column=20).value = "GT"                   # T열
            ws_js.cell(row=js_row, column=32).value = "WEIHAI NEW HAIFENG LOGISTICS CO.,LTD" # AF열
            ws_js.cell(row=js_row, column=33).value = "CHINA"                # AG열
            
            # 거래처 매핑 (RapidFuzz 사용)
            shipper_name = str(ws_sh.cell(row=sh_row, column=3).value).strip().upper()
            if shipper_name:
                # RapidFuzz의 extractOne은 (결과값, 점수, 인덱스)를 반환함
                match_res = process.extractOne(shipper_name, client_search_list, processor=utils.default_process)
                if match_res and match_res[1] >= 85:
                    target = client_data[match_res[2]]
                    ws_js.cell(row=js_row, column=37).value = target['H'] # AK
                    ws_js.cell(row=js_row, column=38).value = target['C'] # AL
                    ws_js.cell(row=js_row, column=39).value = target['E'] # AM
                    ws_js.cell(row=js_row, column=41).value = target['I'] # AO

            # 서식 지정
            ws_js.row_dimensions[js_row].height = 20
            for col in range(1, 45): # AR열(44)까지 포함하도록 범위 확장
                ws_js.cell(row=js_row, column=col).alignment = center_alignment

        # 3. 별도 파일로 저장 (백업 기능 포함)
        output_filename = f"전송1_{timestamp}.xlsx"
        output_path = os.path.join(base_path, output_filename)
        wb_js.save(output_path)
        
        print(f"✅ 작업 완료! 새 파일이 생성되었습니다: {output_filename}")

    except Exception:
        traceback.print_exc()

if __name__ == "__main__":
    run_task()
    input("\n엔터를 누르면 종료됩니다...")