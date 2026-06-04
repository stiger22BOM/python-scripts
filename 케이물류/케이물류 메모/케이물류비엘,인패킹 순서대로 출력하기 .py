import os
import pandas as pd
import win32com.client
from PyPDF2 import PdfMerger

def excel_sheet_to_pdf(excel_path, output_pdf, sheet_name):
    """엑셀의 특정 시트 하나만 PDF로 변환"""
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    wb = None
    try:
        wb = excel.Workbooks.Open(os.path.abspath(excel_path))
        sheet_names = [sh.Name for sh in wb.Sheets]
        if sheet_name in sheet_names:
            ws = wb.Worksheets(sheet_name)
            try:
                ws.PageSetup.Zoom = False
                ws.PageSetup.FitToPagesWide = 1
                ws.PageSetup.FitToPagesTall = False 
            except:
                pass
            ws.ExportAsFixedFormat(0, os.path.abspath(output_pdf))
            return True
        return False
    except Exception as e:
        print(f"  └ ❌ {sheet_name} 변환 실패: {e}")
        return False
    finally:
        if wb: wb.Close(False)
        excel.Quit()

def final_batch_process():
    # 1. 경로 설정
    base_path = r'C:\Users\lekyw\파이썬코드\케이물류'
    main_excel = os.path.join(base_path, '케이물류.xlsx')
    hbl_folder = os.path.join(base_path, 'HBL')
    inpack_folder = os.path.join(base_path, '인패킹')
    output_folder = os.path.join(base_path, '병합완료_결과')
    temp_folder = os.path.join(base_path, 'temp')
    
    for folder in [output_folder, temp_folder]:
        if not os.path.exists(folder): os.makedirs(folder)

    # 2. BL 목록 추출 (수정된 구간)
    try:
        # header=None으로 설정하여 모든 행을 읽은 뒤, 8번 인덱스(9행)부터 E열만 가져옵니다.
        # 만약 시트 이름이 'Sheet1'이 아니라면 sheet_name='시트명'을 추가하세요.
        raw_df = pd.read_excel(main_excel, header=None)
        
        # 9행(Index 8)부터 끝까지, E열(Index 4)의 데이터만 추출
        bl_list = raw_df.iloc[8:, 4].dropna().astype(str).str.strip().tolist()
        
        # 'House B/L No'라는 제목이 리스트에 들어갔을 경우 제거
        bl_list = [bl for bl in bl_list if "B/L" not in bl and bl != "nan"]
        
        if not bl_list:
            print("❌ E열 9행 이후에 읽어올 BL 번호가 없습니다. 엑셀 파일을 확인해주세요.")
            return
        print(f"✅ {len(bl_list)}개의 BL 번호를 확인했습니다: {bl_list[:3]}...")
    except Exception as e:
        print(f"❌ 메인 엑셀 읽기 오류: {e}")
        return

    final_print_list = []
    
    # 3. 병합 로직 실행
    for bl_no in bl_list:
        merger = PdfMerger()
        hbl_found = False
        inpack_found = False
        print(f"\n📦 BL NO: {bl_no} 작업 중...")

        # [순서 1] HBL PDF 추가
        for f in sorted(os.listdir(hbl_folder)):
            if bl_no in f and f.lower().endswith('.pdf'):
                try:
                    merger.append(os.path.join(hbl_folder, f))
                    hbl_found = True
                    print(f"  [1] HBL 추가 완료: {f}")
                except: pass

        # [순서 2 & 3] 인패킹 엑셀 시트 추가
        for f in sorted(os.listdir(inpack_folder)):
            if bl_no in f and f.lower().endswith('.xlsx') and not f.startswith('~$'):
                ex_path = os.path.join(inpack_folder, f)
                inv_pdf = os.path.join(temp_folder, f"{bl_no}_INV.pdf")
                if excel_sheet_to_pdf(ex_path, inv_pdf, 'INVOICE'):
                    merger.append(inv_pdf)
                    print(f"  [2] INVOICE 추가 완료")
                    inpack_found = True
                
                pkl_pdf = os.path.join(temp_folder, f"{bl_no}_PKL.pdf")
                if excel_sheet_to_pdf(ex_path, pkl_pdf, 'PACKING LIST'):
                    merger.append(pkl_pdf)
                    print(f"  [3] PACKING LIST 추가 완료")
                    inpack_found = True

        if hbl_found or inpack_found:
            final_path = os.path.join(output_folder, f"FINAL_{bl_no}.pdf")
            try:
                with open(final_path, "wb") as fout:
                    merger.write(fout)
                final_print_list.append((bl_no, final_path))
            except: pass
        merger.close()

    # 4. 최종 일괄 출력
    if final_print_list:
        print(f"\n총 {len(final_print_list)}건의 병합이 완료되었습니다.")
        choice = input("전체 인쇄하시겠습니까? (Y/N): ").upper()
        if choice == 'Y':
            for _, path in final_print_list:
                os.startfile(path, "print")
            print("✅ 인쇄 요청 완료.")
    
    input("\n엔터를 누르면 종료됩니다.")

if __name__ == "__main__":
    final_batch_process()