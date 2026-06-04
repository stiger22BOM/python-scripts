"""
대진 자동 운임 스크립트 (개선 버전 3 - 직접 순번 매칭)

[처리 흐름]
1. 대진.xlsx B열 상호(사업자 포함 행) 순서대로 화주별 운임 집계
2. 전송결과.xlsx No.(순번) 순서와 1:1 직접 매칭
   → 거래처코드(AK열), HBL번호(M열) 획득
   (거래처.xlsx 불필요 - 중간 단계 제거로 매칭 실패 없음)
3. 운임입력.xlsx 4행부터 화주별 OF/HDC/COC/PSS 입력
   - 1~3행 고정 (서식/색상 유지)
   - A열: SEA, B열: IMP, C열: AR, D열: MBL번호, E열: HBL번호
   - F열: H, G열: 거래처코드, H열: 한글상호
   - I열: 운임코드, J열: 운임명, K열: 과세여부
   - M열: KRW, N열: 1.00, O열: B/L, P열: 1
   - Q/R열: 단가(소수점2자리), S열: 공급가액(천단위)
   - K=Y이면 T열: 부가세(S*0.1), U열: S+T 합계
   - S열 0원 행 제외
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime
import os
import re
import glob
import traceback
import copy


# =============================================
# 유틸 함수
# =============================================

def clean_biz_no(value):
    return re.sub(r'[-_\s\n\r]', '', str(value))

def to_float(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return 0.0
    try:
        return float(str(value).replace(',', '').strip())
    except:
        return 0.0

def find_latest_result_file(base_path):
    pattern = os.path.join(base_path, '대진_전송결과_*.xlsx')
    files = glob.glob(pattern)
    if not files:
        return None
    return max(files, key=os.path.getmtime)

def copy_cell_style(src_cell, dst_cell):
    """서식(폰트/배경/정렬/테두리) 복사"""
    if src_cell.font:
        dst_cell.font = copy.copy(src_cell.font)
    if src_cell.fill:
        dst_cell.fill = copy.copy(src_cell.fill)
    if src_cell.alignment:
        dst_cell.alignment = copy.copy(src_cell.alignment)
    if src_cell.border:
        dst_cell.border = copy.copy(src_cell.border)
    if src_cell.number_format:
        dst_cell.number_format = src_cell.number_format

def set_cell(ws, row, col, value, align='center', num_format=None, ref_ws=None, ref_row=3):
    """셀 값 입력 + 3행 서식 복사"""
    cell = ws.cell(row=row, column=col)
    cell.value = value
    cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=False)
    if ref_ws:
        copy_cell_style(ref_ws.cell(row=ref_row, column=col), cell)
        cell.alignment = Alignment(horizontal=align, vertical='center')
    if num_format:
        cell.number_format = num_format
    return cell


# =============================================
# 메인 함수
# =============================================

def process_freight_input():
    try:
        # -----------------------------------------------
        # [1] 파일 경로
        # -----------------------------------------------
        base_path    = os.path.dirname(os.path.abspath(__file__))
        daejin_file  = os.path.join(base_path, '대진.xlsx')
        freight_file = os.path.join(base_path, '운임입력.xlsx')
        result_file  = find_latest_result_file(base_path)
        output_file  = os.path.join(base_path, f'대진_운임결과_{datetime.now().strftime("%m%d_%H%M")}.xlsx')

        for fpath, fname in [(daejin_file,'대진.xlsx'),(freight_file,'운임입력.xlsx')]:
            if not os.path.exists(fpath):
                print(f"❌ '{fname}' 파일을 찾을 수 없습니다: {fpath}")
                return
        if not result_file:
            print(f"❌ '대진_전송결과_*.xlsx' 파일을 찾을 수 없습니다.")
            return

        print(f"📂 전송결과 파일: {os.path.basename(result_file)}")

        # -----------------------------------------------
        # [2] 전송결과 파일 로드
        # 구조: 1행=섹션헤더, 2행=컬럼헤더, 3행~=데이터
        # B열(인덱스1)=MBL번호, M열(인덱스12)=HBL번호, AK열(인덱스36)=거래처코드
        # 순번(No.) 순서 = 대진 파일 화주 순서 → 1:1 직접 매칭
        # -----------------------------------------------
        print("📂 전송결과 파일 로딩 중...")
        wb_res = load_workbook(result_file, read_only=True, data_only=True)
        ws_res = wb_res.active

        result_list = []  # 순번 순서대로 [{code, mbl, hbl}, ...]
        mbl_no = None

        for row in ws_res.iter_rows(min_row=3, values_only=True):
            no_val = row[0]
            if not no_val or str(no_val).strip() in ('', 'nan', 'No.'):
                continue
            code_val = row[36] if len(row) > 36 else None
            mbl_val  = row[1]  if len(row) > 1  else None
            hbl_val  = row[12] if len(row) > 12 else None

            if not mbl_no and mbl_val and str(mbl_val).strip() not in ('', 'nan', 'B/L NO\n(20)'):
                mbl_no = str(mbl_val).strip()

            result_list.append({
                'code': str(code_val).strip() if code_val else '',
                'mbl':  str(mbl_val).strip()  if mbl_val  else '',
                'hbl':  str(hbl_val).strip()  if hbl_val  else '',
            })

        print(f"   → 전송결과 로드: {len(result_list)}건 | MBL: {mbl_no}")

        # -----------------------------------------------
        # [3] 대진 파일 로드 - 화주별 운임 집계
        # 헤더: 2행(인덱스)
        # G열(6)=CBM, M열(12)=운송료단가, N열(13)=총청구액
        # O열(14)=CO(COC), P열(15)=PSS, Q열(16)=핸드링차지(HDC)
        # -----------------------------------------------
        print("📂 대진 파일 로딩 중...")
        df_d_raw = pd.read_excel(daejin_file, header=None)
        d_hdr = 0
        for idx, row in df_d_raw.iterrows():
            if any(kw in ''.join(str(v) for v in row.values) for kw in ('품명','화주','상호','CBM')):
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
        df_d['_clean_name'] = (
            df_d.iloc[:, 1].astype(str)
            .str.replace('사업자', '', regex=False)
            .str.strip()
        )

        # 화주별 집계
        # OF 계산 기준:
        #   단일 행 → CBM × 운송료단가 (운송료단가 0이면 총청구액)
        #   병합 행(복수 행) → 총청구액(N열) 합계
        # HDC/COC/PSS는 첫 번째 유효 행에서 읽기
        freight_data = {}  # {clean_name: {of, hdc, coc, pss}}
        for name, group in df_d.groupby('_clean_name', sort=False):
            main = group.iloc[0]  # 첫 번째 행 (HDC/COC/PSS용)
            coc  = to_float(main.iloc[14])  # O열 CO
            pss  = to_float(main.iloc[15])  # P열 PSS
            hdc  = to_float(main.iloc[16])  # Q열 핸드링차지

            if len(group) == 1:
                # 단일 행: CBM × 운송료단가
                cbm       = to_float(main.iloc[6])   # G열 CBM
                rate      = to_float(main.iloc[12])  # M열 운송료단가
                total_chg = to_float(main.iloc[13])  # N열 총청구액
                of_amount = round(cbm * rate, 2) if rate > 0 else total_chg
            else:
                # 병합 행(복수 행): 총청구액(N열) 합계
                of_amount = round(
                    group.iloc[:, 13].apply(to_float).sum(), 2
                )

            freight_data[name] = {
                'of':  of_amount,
                'hdc': hdc,
                'coc': coc,
                'pss': pss,
            }

        print(f"   → 대진 화주 수: {len(freight_data)}건")

        # -----------------------------------------------
        # [5] 운임입력 파일 작성
        # 1~3행 고정, 4행부터 화주별 OF/HDC/COC/PSS 입력
        # -----------------------------------------------
        print("📝 운임입력 파일 작성 중...")
        wb_d = load_workbook(freight_file)
        ws_d = wb_d.active
        ws_ref = ws_d  # 3행 서식 참조용

        # 운임 정의
        CHARGES = [
            ('OF',  'OCEAN FREIGHT',      'N'),
            ('HDC', 'HANDLING CHARGE',    'Y'),
            ('COC', 'C/O CHARGE',         'N'),
            ('PSS', 'PEAK SEASON SURCHARGE', 'N'),
        ]

        write_row = 4  # 4행부터 시작
        ok_count = 0
        fail_names = []

        # 대진 화주 순서와 전송결과 순번이 1:1 대응
        freight_list = list(freight_data.items())  # 순서 보장

        if len(freight_list) > len(result_list):
            print(f"   ⚠️  대진 화주({len(freight_list)}건) > 전송결과({len(result_list)}건) - 초과분은 건너뜁니다.")

        for seq, (clean_name, amounts) in enumerate(freight_list):
            # 순번으로 전송결과와 직접 매칭
            if seq >= len(result_list):
                print(f"   ⚠️  전송결과 범위 초과: '{clean_name}' (순번 {seq+1})")
                fail_names.append(clean_name)
                continue

            info        = result_list[seq]
            client_code = info['code']
            hbl         = info['hbl']
            mbl         = info['mbl'] or mbl_no or ''

            print(f"   🔗 순번{seq+1:2} | {clean_name} → 코드: {client_code} | HBL: {hbl}")

            charge_map = {
                'OF':  amounts['of'],
                'HDC': amounts['hdc'],
                'COC': amounts['coc'],
                'PSS': amounts['pss'],
            }

            rows_written = 0
            for code, charge_name, vat in CHARGES:
                amount = charge_map[code]

                # S열 0원이면 행 건너뜀
                s_amount = round(amount)
                if s_amount == 0:
                    continue

                # 열 입력
                set_cell(ws_d, write_row, 1,  'SEA',         ref_ws=ws_ref)  # A
                set_cell(ws_d, write_row, 2,  'IMP',         ref_ws=ws_ref)  # B
                set_cell(ws_d, write_row, 3,  'AR',          ref_ws=ws_ref)  # C
                set_cell(ws_d, write_row, 4,  mbl,           ref_ws=ws_ref)  # D MBL번호
                set_cell(ws_d, write_row, 5,  hbl,           ref_ws=ws_ref)  # E HBL번호
                set_cell(ws_d, write_row, 6,  'H',           ref_ws=ws_ref)  # F
                set_cell(ws_d, write_row, 7,  client_code,   ref_ws=ws_ref)  # G 거래처코드
                set_cell(ws_d, write_row, 8,  clean_name,    ref_ws=ws_ref)  # H 한글상호
                set_cell(ws_d, write_row, 9,  code,          ref_ws=ws_ref)  # I 운임코드
                set_cell(ws_d, write_row, 10, charge_name,   ref_ws=ws_ref)  # J 운임명
                set_cell(ws_d, write_row, 11, vat,           ref_ws=ws_ref)  # K 과세여부
                # L열 부가세(%) - Y이면 10% 표시
                if vat == 'Y':
                    set_cell(ws_d, write_row, 12, '10%', ref_ws=ws_ref)      # L
                set_cell(ws_d, write_row, 13, 'KRW',         ref_ws=ws_ref)  # M 통화
                set_cell(ws_d, write_row, 14, 1.00,          ref_ws=ws_ref,
                         num_format='0.00')                                   # N 환율
                set_cell(ws_d, write_row, 15, 'B/L',         ref_ws=ws_ref)  # O 단가구분
                set_cell(ws_d, write_row, 16, 1,             ref_ws=ws_ref)  # P 수량
                # Q열 단가 (소수점2자리)
                set_cell(ws_d, write_row, 17, round(amount, 2),
                         ref_ws=ws_ref, num_format='#,##0.00')                # Q 단가
                # R열 공급가액(외화) = 단가 * 수량 (소수점2자리)
                set_cell(ws_d, write_row, 18, round(amount, 2),
                         ref_ws=ws_ref, num_format='#,##0.00')                # R 공급가액(외화)
                # S열 공급가액 (천단위 콤마)
                set_cell(ws_d, write_row, 19, s_amount,
                         ref_ws=ws_ref, num_format='#,##0')                   # S 공급가액
                # T열: K=Y이면 S/0.1 수식 (부가세)
                if vat == 'Y':
                    s_col = get_column_letter(19)
                    t_cell = ws_d.cell(row=write_row, column=20)
                    t_cell.value = f'={s_col}{write_row}*0.1'
                    t_cell.number_format = '#,##0'
                    t_cell.alignment = Alignment(horizontal='center', vertical='center')
                    copy_cell_style(ws_ref.cell(row=3, column=20), t_cell)
                    t_cell.alignment = Alignment(horizontal='center', vertical='center')

                # U열: S + T 합계
                s_col = get_column_letter(19)
                t_col = get_column_letter(20)
                u_cell = ws_d.cell(row=write_row, column=21)
                if vat == 'Y':
                    u_cell.value = f'={s_col}{write_row}+{t_col}{write_row}'
                else:
                    u_cell.value = f'={s_col}{write_row}'
                u_cell.number_format = '#,##0'
                u_cell.alignment = Alignment(horizontal='center', vertical='center')
                copy_cell_style(ws_ref.cell(row=3, column=21), u_cell)
                u_cell.alignment = Alignment(horizontal='center', vertical='center')

                print(f"   ✅ {write_row}행 | {clean_name} | {code} {charge_name} | {s_amount:,}원")
                write_row += 1
                rows_written += 1

            if rows_written > 0:
                ok_count += 1

        # -----------------------------------------------
        # [6] 저장
        # -----------------------------------------------
        wb_d.save(output_file)
        print(f"\n✅ 완료!")
        print(f"   저장 경로: {output_file}")
        print(f"   처리 화주: {ok_count}건 | 매칭 실패: {len(fail_names)}건")
        if fail_names:
            print(f"   ⚠️  실패 목록: {fail_names}")

    except Exception:
        print("\n❌ 에러 발생:")
        traceback.print_exc()
    finally:
        print("\n" + "=" * 50)
        input("엔터를 누르면 창이 닫힙니다...")


if __name__ == "__main__":
    process_freight_input()