import os
import win32api
import win32print
import time
import pandas as pd
import win32com.client
import re
import traceback
import msvcrt
from PyPDF2 import PdfMerger

def clean_only_numbers(text):
    """모든 텍스트에서 숫자만 추출"""
    if not text: return ""
    return "".join(re.findall(r'\d+', str(text)))

def excel_sheet_to_pdf(excel_path, output_pdf, sheet_name):
    """엑셀 시트를 PDF로 변환 (오류 방지 및 안정화 버전)"""
    excel = None
    wb = None
    try:
        # DispatchEx를 사용하여 독립적인 새로운 엑셀 프로세스 실행
        excel = win32com.client.DispatchEx("Excel.Application")
        
        # 속성 설정이 차단되는 환경을 고려하여 try-except 처리
        try:
            excel.Visible = False
            excel.DisplayAlerts = False
        except:
            pass 

        wb = excel.Workbooks.Open(os.path.abspath(excel_path))
        target_ws = None
        
        # 시트명 매칭 (대소문자/공백 무시)
        search_name = sheet_name.upper().replace(" ", "")
        for sh in wb.Sheets:
            if search_name in sh.Name.upper().replace(" ", ""):
                target_ws = sh
                break
        
        if target_ws:
            # 인쇄 영역 최적화 (한 페이지에 맞추기)
            target_ws.PageSetup.Zoom = False
            target_ws.PageSetup.FitToPagesWide = 1
            target_ws.PageSetup.FitToPagesTall = False 
            
            # PDF 저장 (0은 PDF 포맷을 의미)
            target_ws.ExportAsFixedFormat(0, os.path.abspath(output_pdf))
            return True
        return False
    except Exception as e:
        print(f"  ! 변환 오류 ({sheet_name}): {e}")
        return False
    finally:
        if wb:
            wb.Close(False)
        if excel:
            excel.Quit()

def final_batch_process():
    try:
        # 1. 경로 설정 (필요 시 수정하세요)
        base_path = r'C:\Users\lekyw\파이썬코드\케이물류'
        main_excel = os.path.join(base_path, '케이물류.xlsx')
        hbl_folder = os.path.join(base_path, 'HBL')
        inpack_folder = os.path.join(base_path, '인패킹')
        output_folder = os.path.join(base_path, '출력파일')
        temp_folder = os.path.join(base_path, 'temp')

        # 폴더 생성
        for d in [output_folder, temp_folder]:
            if not os.path.exists(d): os.makedirs(d)

        print("1. [케이물류.xlsx] 분석 중...")
        # 9행부터 데이터 시작, E열(index 4)에서 B/L 번호 추출
        df = pd.read_excel(main_excel, skiprows=8)
        raw_bl_list = df.iloc[:, 4].dropna().astype(str).tolist()
        
        final_print_list = []

        for bl_no in raw_bl_list:
            bl_digit = clean_only_numbers(bl_no)
            if not bl_digit: continue

            print(f"\n▶ B/L [{bl_no}] 매칭 및 PDF 생성 시도...")
            merger = PdfMerger()
            found_any = False

            # 2. HBL 폴더 (PDF) 매칭
            for f in os.listdir(hbl_folder):
                if bl_digit in clean_only_numbers(f) and f.lower().endswith('.pdf'):
                    merger.append(os.path.join(hbl_folder, f))
                    print(f"  - HBL 발견: {f}")
                    found_any = True
                    break

            # 3. 인패킹 폴더 (Excel) 매칭 및 변환
            for f in os.listdir(inpack_folder):
                if bl_digit in clean_only_numbers(f) and f.lower().endswith('.xlsx') and not f.startswith('~$'):
                    ex_path = os.path.join(inpack_folder, f)
                    # 검색할 시트명 리스트
                    for s_name in ['INVOICE', 'PACKING']:
                        tmp_pdf = os.path.join(temp_folder, f"{bl_digit}_{s_name}.pdf")
                        if excel_sheet_to_pdf(ex_path, tmp_pdf, s_name):
                            merger.append(tmp_pdf)
                            found_any = True
                    print(f"  - 인패킹 변환 완료: {f}")

            # 파일이 하나라도 있으면 최종 PDF 생성
            if found_any:
                safe_bl_name = bl_no.replace('/', '_').replace(':', '_')
                final_path = os.path.join(output_folder, f"FINAL_{safe_bl_name}.pdf")
                with open(final_path, "wb") as fout:
                    merger.write(fout)
                final_print_list.append((bl_no, final_path))
            merger.close()

        # 4. 일괄 출력 안내
        if final_print_list:
            print(f"\n✅ 총 {len(final_print_list)}건의 서류 묶음이 생성되었습니다.")
            print(f"위치: {output_folder}")
            
            user_input = input("\n프린터로 모두 출력할까요? (Y/N): ").upper()
            if user_input == 'Y':
                for _, p in final_print_list:
                    print(f"출력 중: {os.path.basename(p)}")
                    win32api.ShellExecute(0, "print", os.path.abspath(p), None, ".", 0)
                    time.sleep(3) # 인쇄 스풀러 과부하 방지
        else:
            print("\n❌ 매칭된 파일이 없습니다. 폴더와 엑셀을 다시 확인해 주세요.")

    except Exception as e:
        print(f"\n🔥 치명적 오류 발생:\n{e}")
        traceback.print_exc()
    finally:
        print("\n" + "="*50)
        print("프로그램이 종료되었습니다. 10초 후 창이 자동으로 닫힙니다.")
        print("또는 엔터 키를 누르면 즉시 종료됩니다.")
        
        start_time = time.time()
        while time.time() - start_time < 10:
            if msvcrt.kbhit(): break
            time.sleep(0.1)

if __name__ == "__main__":
    final_batch_process()