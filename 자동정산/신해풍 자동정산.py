import xlwings as xw
import os
import glob
import traceback
import time
from datetime import datetime

# --- 색상 및 선 설정 ---
COL_BLUE_ACCENT1_L40 = (155, 194, 230)
COL_LIGHT_BLUE = (219, 229, 241)
COL_ORANGE = (255, 192, 0)
COL_YELLOW = (255, 255, 0)
COL_RED = (255, 0, 0)

BORDERS_ALL = 1
BORDER_WEIGHT_THIN = 2

# --- 유틸리티 함수 ---
def find_keyword(ws, keyword):
    keyword_clean = str(keyword).upper().replace(" ", "")
    used_rng = ws.used_range
    data = used_rng.value
    
    if not data: return None
    if not isinstance(data, list): data = [[data]]
    elif not isinstance(data[0], list): data = [data]
    
    start_row = used_rng.row
    start_col = used_rng.column
    
    for r_idx, row in enumerate(data):
        for c_idx, val in enumerate(row):
            if val is not None:
                if keyword_clean in str(val).upper().replace(" ", ""):
                    return ws.range((start_row + r_idx, start_col + c_idx))
    return None

def apply_borders(rng):
    for border_id in range(7, 13): 
        try:
            rng.api.Borders(border_id).LineStyle = BORDERS_ALL
            rng.api.Borders(border_id).Weight = BORDER_WEIGHT_THIN
        except: pass

def run_recursive_automation():
    base_path = os.path.dirname(os.path.abspath(__file__))
    master_root = os.path.join(base_path, "일일정산파일")
    source_root = os.path.join(base_path, "일일정산")
    
    print(f"--- [재검색 및 자동 정산 시작] ---")
    app = xw.App(visible=True)
    
    try:
        partner_dirs = [d for d in os.listdir(source_root) if os.path.isdir(os.path.join(source_root, d))]
        
        for partner_dir in partner_dirs:
            # 🌟 폴더명에 오타나 추가 글자(물류, 무역 등)가 있어도 핵심 파트너명 추출
            partner_key = ""
            if "신해풍" in partner_dir: partner_key = "신해풍"
            elif "케이물류" in partner_dir: partner_key = "케이물류"
            elif "진성" in partner_dir: partner_key = "진성"
            elif "일신" in partner_dir: partner_key = "일신"
            elif "제이더블유" in partner_dir: partner_key = "제이더블유"
            elif "설아" in partner_dir: partner_key = "설아"
            else: 
                continue # 관련 없는 폴더 무시

            print(f"\n▶ [{partner_dir}] 마스터 매칭 중...")
            master_files = glob.glob(os.path.join(master_root, f"*{partner_key}*.xlsx"))
            if not master_files:
                print(f"   ⚠️ 마스터 파일({partner_key})을 찾지 못해 건너뜁니다.")
                continue
            
            target_wb = app.books.open(master_files[0])
            partner_source_path = os.path.join(source_root, partner_dir)
            source_files = glob.glob(os.path.join(partner_source_path, "**", "*.xlsx"), recursive=True)

            for sf_path in source_files:
                file_name = os.path.basename(sf_path)
                if "~$" in file_name: continue
                
                if partner_key == "케이물류" and "DETAILMANIFEST" not in file_name.upper().replace(" ", ""): continue
                
                # 엑셀 충돌 방지 로직
                swb = None
                for attempt in range(3):
                    try:
                        swb = app.books.open(sf_path)
                        break 
                    except Exception as e:
                        if attempt < 2:
                            print(f"   ⏳ 엑셀 프로그램 대기 중... 2초 후 재시도합니다. ({attempt+1}/3)")
                            time.sleep(2)
                        else:
                            print(f"   ❌ '{file_name}' 열기 실패. 엑셀 팝업을 확인하세요.")
                            raise e
                            
                print(f"   📄 파일 분석: {file_name}")
                
                for sheet in swb.sheets:
                    sn = sheet.name.upper().replace(" ", "")
                    fn = file_name.upper().replace(" ", "")
                    move_flag = False
                    
                    if partner_key == "신해풍" and "DEBIT" in sn: move_flag = True
                    elif partner_key == "케이물류": move_flag = True
                    elif partner_key == "진성" and "매니" in sn: move_flag = True
                    elif partner_key == "제이더블유" and "2026년청구서" in sn: move_flag = True
                    
                    # 🌟 일신: 시트명, 파일명, 엑셀 내용(A1~E10) 중 하나라도 '선적서류'가 있으면 이동
                    elif partner_key == "일신":
                        if "선적서류" in sn or "선적서류" in fn: 
                            move_flag = True
                        else:
                            try:
                                if "선적서류" in str(sheet.range("A1:E10").value).replace(" ", ""):
                                    move_flag = True
                            except: pass

                    # 🌟 설아: 시트명, 파일명, 엑셀 내용 중 하나라도 '청구'가 포함되면 이동
                    elif partner_key == "설아":
                        if "청구" in sn or "청구" in fn:
                            move_flag = True
                        else:
                            try:
                                if "청구" in str(sheet.range("A1:E10").value).replace(" ", ""):
                                    move_flag = True
                            except: pass

                    if move_flag:
                        print(f"      ➡️ 시트 이동 및 서식 매칭: {sheet.name}")
                        sheet.api.Copy(After=target_wb.sheets[-1].api)
                        new_ws = target_wb.sheets[-1]
                        
                        try:
                            if partner_key == "신해풍": apply_haifeng_logic(target_wb, new_ws)
                            elif partner_key == "케이물류": apply_klogis_logic(target_wb, new_ws)
                            elif partner_key == "진성": apply_jinsung_logic(target_wb, new_ws)
                            elif partner_key == "일신": apply_ilshin_logic(target_wb, new_ws)
                            elif partner_key == "제이더블유": apply_jw_logic(target_wb, new_ws)
                            elif partner_key == "설아": apply_seolah_logic(target_wb, new_ws)
                        except Exception as e:
                            print(f"      ⚠️ 서식 적용 중 오류: {e}")
                            traceback.print_exc()

                swb.close()
            
            target_wb.save()
            print(f"   💾 {partner_key} 업데이트 완료")
            target_wb.close()

    except Exception as e:
        print("\n[치명적 오류 발생!]")
        traceback.print_exc()
    finally:
        try: app.quit()
        except: pass
        input("\n✅ 모든 작업이 종료되었습니다. 창을 닫으려면 엔터를 누르세요.")


# --- 🌟 박스 복사 함수 🌟 ---
def copy_box_logic(target_wb, dst_ws, keywords, target_row, check_rate_above=True, sheet_hint=None):
    if isinstance(keywords, str): keywords = [keywords]
    
    found = None
    source_ws = None
    
    for i in range(target_wb.sheets.count - 1, 0, -1):
        sheet = target_wb.sheets[i-1]
        
        if sheet_hint and sheet_hint not in sheet.name.upper():
            continue
            
        data = sheet.used_range.value
        if not data: continue
        if not isinstance(data, list): data = [[data]]
        elif not isinstance(data[0], list): data = [data]
        
        start_row = sheet.used_range.row
        start_col = sheet.used_range.column
        
        for r_idx in range(len(data)-1, -1, -1):
            row = data[r_idx]
            for c_idx, val in enumerate(row):
                if val is not None:
                    val_str = str(val).upper().replace(" ", "")
                    for kw in keywords:
                        if kw.upper().replace(" ", "") in val_str:
                            found = sheet.range((start_row + r_idx, start_col + c_idx))
                            source_ws = sheet
                            break
                if found: break
            if found: break
        if found: break

    if found:
        box_start_row = found.row
        
        if check_rate_above:
            for offset in range(1, 6):
                if box_start_row - offset > 0:
                    check_rng = source_ws.range(f"A{box_start_row - offset}:O{box_start_row - offset}")
                    check_val = str(check_rng.value).upper().replace(" ", "")
                    if any(k in check_val for k in ["RATE", "130", "1490", "$"]):
                        box_start_row -= offset
                        break
                    
        copy_rows = f"{box_start_row}:{box_start_row+18}" 
        paste_rows = f"{target_row}:{target_row+18}"
        
        source_ws.api.Rows(copy_rows).Copy(Destination=dst_ws.api.Rows(paste_rows))
        
        try: dst_ws.range(f"A{target_row}").api.AddComment(f"'{source_ws.name}' 시트 행 {box_start_row}에서 통째로 복사됨")
        except: pass
        print(f"         ✅ 정산박스 복사 완료 (소스: '{source_ws.name}', 캡처키워드: {keywords[0]})")
    else:
        print(f"         ⚠️ 실패: {sheet_hint if sheet_hint else '전체'} 시트에서 {keywords} 정산박스를 찾지 못했습니다!")


# --- 파트너별 상세 매칭 로직 ---

def apply_ilshin_logic(target_wb, ws):
    """일신: A~N 열너비 18, 금액/CBM 4행 아래 박스 매칭, B/C열 정렬 및 연한파랑 지정"""
    ws.range("A:N").column_width = 18
    
    # 금액/CBM 텍스트 찾기
    found_cbm = find_keyword(ws, "금액/CBM")
    if found_cbm: 
        copy_box_logic(target_wb, ws, ["BOMYOUNG", "BONYOUNG"], found_cbm.row + 4, True)
    else:
        # 혹시 금액/CBM 글자가 없더라도 마지막 데이터 줄 아래에 무조건 복사하도록 안전장치
        copy_box_logic(target_wb, ws, ["BOMYOUNG", "BONYOUNG"], ws.used_range.last_cell.row + 4, True)
        
    last_row = ws.used_range.last_cell.row
    ws.range(f"B1:B{last_row}").api.HorizontalAlignment = -4152 
    ws.range(f"C1:C{last_row}").api.HorizontalAlignment = -4131 
    
    keywords = ["중국국내운임", "원산지증명비용", "중국내륙비용", "중국통관수수료"]
    for i in range(1, last_row + 1):
        val_b = str(ws.range(f"B{i}").value).replace(" ", "")
        val_c = str(ws.range(f"C{i}").value).replace(" ", "")
        if any(k in val_b for k in keywords) or any(k in val_c for k in keywords):
            ws.range(f"B{i}:C{i}").color = COL_LIGHT_BLUE


def apply_seolah_logic(target_wb, ws):
    """설아: 행높이 30, 열너비 18, 마지막 데이터 기준 20행 아래 박스 통째 복사"""
    last_row = ws.used_range.last_cell.row
    ws.range(f"9:{last_row}").row_height = 30
    ws.range("A:N").column_width = 18
    copy_box_logic(target_wb, ws, ["BOMYOUNG", "BONYOUNG"], last_row + 20, True)


def apply_jinsung_logic(target_wb, ws):
    found_total = find_keyword(ws, "TOTAL")
    total_row = found_total.row if found_total else ws.used_range.last_cell.row
    ws.range(f"2:{total_row}").row_height = 30
    ws.range("A:N").column_width = 18
    
    found_cont = find_keyword(ws, "컨테이너:")
    if found_cont:
        found_work = find_keyword(ws, "작업비")
        if found_work:
            r = found_work.row + 2
            ws.range(f"A{r}").value = "컨테이너"
            ws.range(f"A{r+1}").value = "작업비"
            for row_num in [r, r+1]:
                ws.range(f"B{row_num}").number_format = '"₩"#,##0'
                ws.range(f"C{row_num}").number_format = '"₩"#,##0'
                ws.range(f"A{row_num}:C{row_num}").color = COL_YELLOW
                apply_borders(ws.range(f"A{row_num}:C{row_num}"))
                
    if found_total: 
        ws.range(f"L{total_row}:O{total_row}").color = COL_LIGHT_BLUE
        
    found_pp = find_keyword(ws, "PP")
    if found_pp: ws.range(f"J{found_pp.row}").color = COL_ORANGE
        
    found_profit = find_keyword(ws, "총 프로핏")
    if found_profit:
        pr = found_profit.row + 4
        ws.range(f"H{pr}:J{pr+1}").api.Merge()
        ws.range(f"H{pr}").value = "M/BL NO : "
        ws.range(f"H{pr}").color = COL_YELLOW
        apply_borders(ws.range(f"H{pr}"))

    target_row = ws.used_range.last_cell.row + 3
    found_weihai = find_keyword(ws, "위해보명")
    
    if found_weihai and found_weihai.column >= 10:
        copy_box_logic(target_wb, ws, ["TAXFEE", "CUSTOMSFEE"], target_row, False)
    elif "FCL" in ws.name.upper():
        copy_box_logic(target_wb, ws, ["진성P/F", "화재보험료"], target_row, False)
    else:
        copy_box_logic(target_wb, ws, ["관부가세", "총해운비"], target_row, False)


def apply_klogis_logic(target_wb, ws):
    title = str(ws.range("A1").value).upper() + str(ws.range("A2").value).upper()
    last_num_row = ws.range('A' + str(ws.api.Rows.Count)).end('up').row
    
    is_lcl = "LCL" in title
    sheet_hint = "LCL" if is_lcl else "FCL"
    
    if "FCL" in title or "LCL" in title:
        ws.range(f"1:{last_num_row+1}").row_height = 30
        ws.range(f"A:O").column_width = 18
        
        total_row = last_num_row + 1
        total_rng = ws.range(f"L{total_row}:O{total_row}")
        total_rng.color = COL_ORANGE
        total_rng.api.Font.Bold = True
        apply_borders(total_rng)
        
        total_rng.api.HorizontalAlignment = -4108
        
        ws.range(f"L{total_row}").value = "TOTAL"
        ws.range(f"M{total_row}").formula = f"=SUM(M9:M{last_num_row})"
        
        if is_lcl:
            ws.range(f"N{total_row}").formula = f"=SUM(N9:N{last_num_row})"
            
        copy_box_logic(target_wb, ws, ["K-물류", "K물류"], total_row + 10, True, sheet_hint)
        
        final_last_row = ws.used_range.last_cell.row
        ws.api.PageSetup.PrintArea = f"$A$1:$O${final_last_row}"


def apply_haifeng_logic(target_wb, ws):
    found_weihai = False
    found_tobom = False
    last_row = ws.used_range.last_cell.row
    
    for cell in ws.range("A1:K5"):
        val = str(cell.value).upper().replace(" ", "")
        if "WEIHAI" in val or "HAIFENG" in val: found_weihai = True
        if "TO:BOM" in val: found_tobom = True

    if found_weihai:
        ws.range(f"7:{last_row}").row_height = 22
        ws.range("A:K").column_width = 18
        try: ws.range("M:M").delete()
        except: pass
        for s in ws.shapes: 
            try: s.delete() 
            except: pass
            
        target_row = last_row + 7
        for r in range(10, last_row + 1):
            if ws.range(f"A{r}").color == COL_YELLOW or ws.range(f"H{r}").color == COL_YELLOW:
                target_row = r + 7
                break
        copy_box_logic(target_wb, ws, ["BOMYOUNG", "BONYOUNG"], target_row, True)

    if found_tobom:
        ws.range("4:21").row_height = 18
        ws.range("A:K").column_width = 18
        
        for r in range(16, 26):
            e_val = ws.range(f"E{r}").value
            if e_val is not None and str(e_val).strip() != "":
                e_text = str(ws.range(f"E{r}").text).upper()
                h_i_rng = ws.range(f"H{r}:I{r}")
                apply_borders(h_i_rng)
                h_i_rng.color = COL_BLUE_ACCENT1_L40 
                
                if "US$" in e_text or "$" in e_text: 
                    ws.range(f"I{r}").formula = f"=E{r}*F1"
                else: 
                    ws.range(f"I{r}").formula = f"=E{r}"
                    
        target_row = ws.used_range.last_cell.row + 3
        copy_box_logic(target_wb, ws, ["CON`T X-RAY FEE", "CON'T X-RAY FEE"], target_row, False)


def apply_jw_logic(target_wb, ws):
    now = datetime.now()
    today_str = f"{now.month}月{now.day}日"
    found_date = find_keyword(ws, today_str)
    
    if found_date and found_date.row > 2:
        ws.range(f"2:{found_date.row - 1}").delete()
            
    last_num_row = ws.range('A' + str(ws.api.Rows.Count)).end('up').row
    copy_box_logic(target_wb, ws, ["BOMYOUNG", "BONYOUNG"], last_num_row + 8, True)
    
    apply_borders(ws.range(f"J{last_num_row+1}"))
    apply_borders(ws.range(f"Q{last_num_row+1}"))
    ws.range(f"J{last_num_row+1}").color = COL_ORANGE
    ws.range(f"Q{last_num_row+1}").color = COL_ORANGE


if __name__ == "__main__":
    run_recursive_automation()