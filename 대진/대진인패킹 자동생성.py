"""
대진 인보이스/패킹리스트 자동 생성 스크립트 (전면 재작성)

[처리 흐름]
- 전송결과.xlsx 순번(No.) 순서 = 대진.xlsx 화주 순서 → 1:1 직접 매칭
- 거래처.xlsx 불필요 (전송결과에서 직접 읽기)
- xlwings 제거 → openpyxl 사용 (Excel 설치 불필요)

[전송결과 열 매핑]
  AF열(인덱스31) = SHIPPER명    → 인보/패킹 A3
  AL열(인덱스37) = 화주 영문명  → 인보/패킹 A8
  AM열(인덱스38) = 영문 주소    → 인보/패킹 A9
  AY열(인덱스50) = MARK         → 인보/패킹 A20
  날짜(생성일)                  → 인보/패킹 D4

[대진 파일 열 매핑]
  C열(인덱스2)  = MARK & NO
  E열(인덱스4)  = PACKAGE(수량)
  F열(인덱스5)  = KG
  G열(인덱스6)  = CBM
  I열(인덱스8)  = 총수량(M)
  J열(인덱스9)  = 성분          → 인보/패킹 B20~
  K열(인덱스10) = 단가           → 인보 D20~

[출력 구조]
  인보 시트: A20=MARK, B20~=성분, C20~=총수량, D20~=단가, E20~=C*D수식
             TOTAL행: C=SUM수식, E=SUM수식
  패킹 시트: A20=MARK, B20~=성분, C20~=PKG, D20~=KG, E20~=CBM
             TOTAL행: C=SUM수식, D=SUM수식, E=SUM수식
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os
import re
import glob
import copy
import traceback


# =============================================
# 유틸 함수
# =============================================

def to_float(v):
    if v is None: return 0.0
    try:
        return float(str(v).replace(',','').strip())
    except:
        return 0.0

def safe_str(v, default=''):
    s = str(v).strip() if v is not None else ''
    return default if s in ('', 'nan', 'None') else s

def find_latest_result_file(base_path):
    files = glob.glob(os.path.join(base_path, '대진_전송결과_*.xlsx'))
    return max(files, key=os.path.getmtime) if files else None

ITEM_ROW_HEIGHT = 22.5  # 품목 행 고정 높이

def copy_row_style(ws, src_row, dst_row, max_col=5):
    """src_row 서식을 dst_row에 복사 (행 높이 포함)"""
    for col in range(1, max_col + 1):
        src = ws.cell(row=src_row, column=col)
        dst = ws.cell(row=dst_row, column=col)
        if src.font:          dst.font          = copy.copy(src.font)
        if src.fill:          dst.fill          = copy.copy(src.fill)
        if src.border:        dst.border        = copy.copy(src.border)
        if src.alignment:     dst.alignment     = copy.copy(src.alignment)
        if src.number_format: dst.number_format = src.number_format
    # 행 높이 고정
    ws.row_dimensions[dst_row].height = ITEM_ROW_HEIGHT

def insert_rows(ws, row_idx, count):
    """row_idx 위치에 count행 삽입 (openpyxl insert_rows)"""
    ws.insert_rows(row_idx, amount=count)

def find_total_row(ws, search_col=2, start_row=20, max_search=50):
    """B열에서 TOTAL 텍스트 있는 행 번호 반환"""
    for r in range(start_row, start_row + max_search):
        v = ws.cell(row=r, column=search_col).value
        if v and 'TOTAL' in str(v).upper():
            return r
    return None

def set_thin_border(ws, row, col):
    thin = Side(style='thin')
    ws.cell(row=row, column=col).border = Border(
        left=thin, right=thin, top=thin, bottom=thin
    )

def set_center(ws, row, col):
    ws.cell(row=row, column=col).alignment = Alignment(
        horizontal='center', vertical='center', wrap_text=True
    )


# =============================================
# 메인 함수
# =============================================

def run_automation():
    try:
        base_path     = os.path.dirname(os.path.abspath(__file__))
        result_file   = find_latest_result_file(base_path)
        daejin_file   = os.path.join(base_path, '대진.xlsx')
        template_file = os.path.join(base_path, '인보이스,패킹리스트.xlsx')

        for fpath, fname in [
            (daejin_file,   '대진.xlsx'),
            (template_file, '인보이스,패킹리스트.xlsx'),
        ]:
            if not os.path.exists(fpath):
                print(f"❌ '{fname}' 파일을 찾을 수 없습니다: {fpath}")
                return
        if not result_file:
            print("❌ '대진_전송결과_*.xlsx' 파일을 찾을 수 없습니다.")
            return

        print(f"📂 전송결과 파일: {os.path.basename(result_file)}")

        # -----------------------------------------------
        # [1] 전송결과 파일 로드 - 순번 순서대로 리스트 구성
        # AF(31)=SHIPPER, AL(37)=영문명, AM(38)=영문주소, AY(50)=MARK
        # -----------------------------------------------
        print("📂 전송결과 파일 로딩 중...")
        wb_res = load_workbook(result_file, read_only=True, data_only=True)
        ws_res = wb_res.active

        result_list = []
        for row in ws_res.iter_rows(min_row=3, values_only=True):
            no_val = row[0]
            if not no_val or str(no_val).strip() in ('', 'nan', 'No.'):
                continue
            result_list.append({
                'shipper': safe_str(row[31] if len(row) > 31 else None),  # AF
                'eng_name': safe_str(row[37] if len(row) > 37 else None), # AL
                'eng_addr': safe_str(row[38] if len(row) > 38 else None), # AM
                'mark':     safe_str(row[50] if len(row) > 50 else None), # AY
            })

        print(f"   → 전송결과 로드: {len(result_list)}건")

        # -----------------------------------------------
        # [2] 대진 파일 로드 - 화주별 성분/수량 그룹핑
        # 사업자 포함 B열 행만 추출, 순번 순서 유지
        # -----------------------------------------------
        print("📂 대진 파일 로딩 중...")
        df_d_raw = pd.read_excel(daejin_file, header=None)
        d_hdr = 0
        for idx, row in df_d_raw.iterrows():
            if any(kw in ''.join(str(v) for v in row.values) for kw in ('품명','CBM','성분')):
                d_hdr = idx
                break
        df_d = pd.read_excel(daejin_file, header=d_hdr)
        df_d.columns = [str(c).strip() for c in df_d.columns]

        # TOTAL 이전까지
        for idx, row in df_d.iterrows():
            if 'TOTAL' in ''.join(str(v).upper() for v in row.iloc[:5]):
                df_d = df_d.iloc[:idx]
                break

        # B열 ffill + 정제
        df_d.iloc[:, 1] = df_d.iloc[:, 1].ffill()
        df_d = df_d[df_d.iloc[:, 1].notna()].copy()
        df_d['_clean'] = (
            df_d.iloc[:, 1].astype(str)
            .str.replace('사업자', '', regex=False)
            .str.strip()
        )

        # 사업자 포함 행 기준으로 화주 순서 추출
        biz_rows  = df_d[df_d.iloc[:, 1].astype(str).str.contains('사업자', na=False)]
        name_order = list(dict.fromkeys(biz_rows['_clean'].tolist()))

        # 화주별 전체 행 그룹 (성분 여러 행 포함)
        groups = {name: grp for name, grp in df_d.groupby('_clean', sort=False)}

        print(f"   → 대진 화주 수: {len(name_order)}건")

        if len(name_order) > len(result_list):
            print(f"   ⚠️  대진({len(name_order)}건) > 전송결과({len(result_list)}건)")

        # -----------------------------------------------
        # [3] 날짜 폴더 생성
        # -----------------------------------------------
        today_str = datetime.now().strftime('%Y-%m-%d')
        out_dir   = os.path.join(base_path, today_str)
        os.makedirs(out_dir, exist_ok=True)

        today_val = datetime.now().strftime('%Y-%m-%d')
        success   = 0
        fail_list = []

        # -----------------------------------------------
        # [4] 화주별 인보이스/패킹 파일 생성
        # -----------------------------------------------
        for seq, clean_name in enumerate(name_order):
            if seq >= len(result_list):
                print(f"   ⚠️  전송결과 범위 초과: '{clean_name}'")
                fail_list.append(clean_name)
                continue

            r_info   = result_list[seq]
            shipper  = r_info['shipper']
            eng_name = r_info['eng_name']
            eng_addr = r_info['eng_addr']
            mark     = r_info['mark']

            group = groups.get(clean_name)
            if group is None or group.empty:
                print(f"   ⚠️  대진 파일에서 찾지 못함: '{clean_name}'")
                fail_list.append(clean_name)
                continue

            print(f"   📄 순번{seq+1:2} | {clean_name} → 영문명: {eng_name}")

            # 템플릿 복사해서 새 워크북 생성
            wb = load_workbook(template_file)

            # 시트명 확인 (인보 시트, 패킹 시트)
            sheet_names = wb.sheetnames
            ws_inv = wb[sheet_names[0]]  # 첫 번째 시트 = 인보이스
            ws_pkg = wb[sheet_names[1]]  # 두 번째 시트 = 패킹리스트

            # -------------------------------------------
            # 공통 헤더 입력 (인보/패킹 동일)
            # -------------------------------------------
            for ws in [ws_inv, ws_pkg]:
                ws['A3'] = shipper          # AF열 SHIPPER명
                ws['A4'] = 'CHINA'
                ws['A8'] = eng_name         # AL열 영문명
                ws['A9'] = eng_addr         # AM열 영문주소
                ws['D4'] = today_val        # 생성 날짜 D4
                ws['A20'] = mark if mark else ''  # AY열 MARK

                for cell in [ws['A3'], ws['A4'], ws['A8'], ws['A9'], ws['D4'], ws['A20']]:
                    cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

            # -------------------------------------------
            # 데이터 행 처리
            # -------------------------------------------
            num_items = len(group)
            START_ROW = 20

            # ① 템플릿 로드 직후 TOTAL 행 원래 위치 기억 (행 삽입 전)
            orig_total_inv = find_total_row(ws_inv, search_col=2,
                                            start_row=START_ROW + 1, max_search=30)
            orig_total_pkg = find_total_row(ws_pkg, search_col=2,
                                            start_row=START_ROW + 1, max_search=30)

            # ② 행이 2개 이상이면 START_ROW+1 위치에 (num_items-1)행 삽입
            inserted = num_items - 1  # 삽입된 행 수
            if num_items > 1:
                for ws in [ws_inv, ws_pkg]:
                    ws.insert_rows(START_ROW + 1, amount=inserted)
                    # 삽입된 행에 서식 복사 (행 높이 포함)
                    for i in range(1, num_items):
                        copy_row_style(ws, START_ROW, START_ROW + i)

            # ③ START_ROW(20행) 높이도 고정
            for ws in [ws_inv, ws_pkg]:
                ws.row_dimensions[START_ROW].height = ITEM_ROW_HEIGHT

            # ④ 삽입된 행만큼 TOTAL 행 위치 보정
            total_inv = (orig_total_inv + inserted) if orig_total_inv else None
            total_pkg = (orig_total_pkg + inserted) if orig_total_pkg else None

            # 각 성분 행 입력
            marks_in_group = group.iloc[:, 2].dropna().unique()  # C열 MARK

            for i, (_, m_row) in enumerate(group.iterrows()):
                curr = START_ROW + i

                # A열: MARK (단일이면 첫 행만, 복수면 각각)
                mark_val = safe_str(m_row.iloc[2])  # C열
                if i == 0 or len(marks_in_group) > 1:
                    for ws in [ws_inv, ws_pkg]:
                        ws.cell(row=curr, column=1).value = mark_val

                # B열: 성분명
                comp_val = safe_str(m_row.iloc[9])  # J열
                for ws in [ws_inv, ws_pkg]:
                    ws.cell(row=curr, column=2).value = comp_val

                # 인보이스: C=총수량, D=단가, E=C*D 수식
                qty_val  = to_float(m_row.iloc[8])   # I열 총수량
                price_val = to_float(m_row.iloc[10]) # K열 단가
                ws_inv.cell(row=curr, column=3).value = qty_val if qty_val > 0 else None
                ws_inv.cell(row=curr, column=4).value = price_val if price_val > 0 else None
                c_col = get_column_letter(3)
                d_col = get_column_letter(4)
                ws_inv.cell(row=curr, column=5).value = f'={c_col}{curr}*{d_col}{curr}'

                # 패킹: C=PKG, D=KG, E=CBM
                pkg_val = to_float(m_row.iloc[4])  # E열
                kg_val  = to_float(m_row.iloc[5])  # F열
                cbm_val = to_float(m_row.iloc[6])  # G열
                ws_pkg.cell(row=curr, column=3).value = pkg_val if pkg_val > 0 else None
                ws_pkg.cell(row=curr, column=4).value = kg_val  if kg_val  > 0 else None
                ws_pkg.cell(row=curr, column=5).value = cbm_val if cbm_val > 0 else None

                # 서식: 가운데 정렬 + 테두리
                for ws in [ws_inv, ws_pkg]:
                    for col in range(1, 6):
                        cell = ws.cell(row=curr, column=col)
                        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                        set_thin_border(ws, curr, col)

            # A열 병합 (단일 MARK + 복수 행일 때)
            if num_items > 1 and len(marks_in_group) <= 1:
                for ws in [ws_inv, ws_pkg]:
                    ws.merge_cells(
                        start_row=START_ROW, start_column=1,
                        end_row=START_ROW + num_items - 1, end_column=1
                    )
                    ws.cell(row=START_ROW, column=1).alignment = Alignment(
                        horizontal='center', vertical='center', wrap_text=True
                    )

            # 패킹: PKG/KG/CBM 값이 첫 행에만 있으면 C/D/E 병합
            if num_items > 1:
                pkg_vals = group.iloc[:, 4].apply(to_float)
                kg_vals  = group.iloc[:, 5].apply(to_float)
                cbm_vals = group.iloc[:, 6].apply(to_float)
                if pkg_vals[pkg_vals > 0].count() <= 1 and \
                   kg_vals[kg_vals > 0].count()  <= 1 and \
                   cbm_vals[cbm_vals > 0].count() <= 1:
                    for col in [3, 4, 5]:
                        ws_pkg.merge_cells(
                            start_row=START_ROW, start_column=col,
                            end_row=START_ROW + num_items - 1, end_column=col
                        )
                        ws_pkg.cell(row=START_ROW, column=col).alignment = Alignment(
                            horizontal='center', vertical='center'
                        )

            # -------------------------------------------
            # TOTAL 행 수식 입력
            # 행 삽입 전 미리 기억한 위치 + 삽입 행 수로 정확한 위치 계산
            # -------------------------------------------
            end_data_row = START_ROW + num_items - 1
            s = START_ROW
            e = end_data_row
            c_col = get_column_letter(3)
            d_col = get_column_letter(4)
            e_col = get_column_letter(5)

            if total_inv:
                ws_inv.cell(row=total_inv, column=3).value = f'=SUM({c_col}{s}:{c_col}{e})'
                ws_inv.cell(row=total_inv, column=5).value = f'=SUM({e_col}{s}:{e_col}{e})'
                print(f'      → 인보 TOTAL: {total_inv}행 | C=SUM({s}:{e}), E=SUM({s}:{e})')
            else:
                print(f'      ⚠️  인보 TOTAL 행을 찾지 못했습니다.')

            if total_pkg:
                ws_pkg.cell(row=total_pkg, column=3).value = f'=SUM({c_col}{s}:{c_col}{e})'
                ws_pkg.cell(row=total_pkg, column=4).value = f'=SUM({d_col}{s}:{d_col}{e})'
                ws_pkg.cell(row=total_pkg, column=5).value = f'=SUM({e_col}{s}:{e_col}{e})'
                print(f'      → 패킹 TOTAL: {total_pkg}행 | C/D/E=SUM({s}:{e})')
            else:
                print(f'      ⚠️  패킹 TOTAL 행을 찾지 못했습니다.')


            # -------------------------------------------
            # 파일 저장
            # -------------------------------------------
            save_name = re.sub(r'[\/:*?"<>|]', '', clean_name)
            out_path  = os.path.join(out_dir, f'{save_name}.xlsx')
            wb.save(out_path)
            print(f"      ✅ 저장: {save_name}.xlsx")
            success += 1

        print(f"\n✅ 완료! {success}개 파일 → '{today_str}' 폴더")
        if fail_list:
            print(f"   ⚠️  실패 목록: {fail_list}")

    except Exception:
        print(f"\n❌ 오류 발생:\n{traceback.format_exc()}")
    finally:
        input("\n엔터를 누르면 창이 닫힙니다...")


if __name__ == "__main__":
    run_automation()