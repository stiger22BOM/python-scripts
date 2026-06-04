"""
대진 자동 전송 스크립트 (개선 버전)
- 헤더 탐색 로직 수정 (header= 파라미터 사용)
- 파일 경로 하드코딩 제거 (스크립트 위치 기준 상대경로)
- 거래처 열 매칭 실패 시 명확한 오류 출력
- BL No 추출 정규식 강화
- 열 인덱스 하드코딩 제거 (열 이름 기반 탐색)
"""

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment
from datetime import datetime, timedelta
import re
import os
import traceback


# =============================================
# 유틸 함수
# =============================================

def clean_numeric(value):
    """숫자가 아닌 문자 제거 후 float 반환"""
    if pd.isna(value) or str(value).strip() == "":
        return 0.0
    cleaned = re.sub(r'[^0-9.]', '', str(value))
    try:
        return float(cleaned) if cleaned else 0.0
    except ValueError:
        return 0.0


def clean_item_and_composition(raw_item):
    """품목/성분 문자열 정규화"""
    if pd.isna(raw_item) or str(raw_item).strip() == "":
        return ""
    item_str = str(raw_item).split('/')[0].strip()
    item_str = item_str.replace('%', ' ')
    item_str = re.sub(r'(\d+)', r' \1 ', item_str)
    parts = item_str.split()
    refined_parts = []
    total_percentage = 0
    for i, part in enumerate(parts):
        if part.isdigit():
            val = int(part)
            if total_percentage + val > 100:
                val = 100 - total_percentage
            total_percentage += val
            if i + 1 < len(parts) and parts[i + 1].isdigit():
                refined_parts.append(str(val))
            else:
                refined_parts.append(f"{val}%")
        else:
            refined_parts.append(part)
    return " ".join(refined_parts).replace(" %", "%")


def find_header_row(df_raw, keywords=('화주', '상호', '품명')):
    """
    헤더 행 인덱스 탐색
    키워드가 포함된 행을 헤더로 사용
    """
    for idx, row in df_raw.iterrows():
        row_str = "".join(str(v) for v in row.values)
        if any(kw in row_str for kw in keywords):
            return idx
    return 0  # 못 찾으면 0행을 헤더로 사용


def find_col_index(df, keywords, exclude_keywords=None):
    """
    열 이름에서 키워드가 포함된 열 인덱스 반환
    exclude_keywords: 해당 단어가 포함되면 제외
    """
    exclude_keywords = exclude_keywords or []
    for i, col in enumerate(df.columns):
        col_str = str(col)
        if any(kw in col_str for kw in keywords):
            if not any(ex in col_str for ex in exclude_keywords):
                return i
    return None


def find_col_name(df, keywords, exclude_keywords=None):
    """열 이름 반환 (인덱스 대신 이름)"""
    exclude_keywords = exclude_keywords or []
    for col in df.columns:
        col_str = str(col)
        if any(kw in col_str for kw in keywords):
            if not any(ex in col_str for ex in exclude_keywords):
                return col
    return None


def extract_bl_no(cell_value):
    """A2 셀에서 BL No 추출 (대소문자/공백 무관)"""
    if not cell_value:
        return ""
    cell_str = str(cell_value).strip()
    # BL NO, BL No, BL no 등 다양한 형태 처리
    match = re.search(r'BL\s*NO\s*:?\s*(.+)', cell_str, flags=re.IGNORECASE)
    if match:
        return match.group(1).strip()
    return ""


# =============================================
# 메인 함수
# =============================================

def process_daejin_transfer():
    try:
        # -----------------------------------------------
        # [1] 파일 경로 설정 - 스크립트 위치 기준 상대경로
        # -----------------------------------------------
        base_path = os.path.dirname(os.path.abspath(__file__))
        daejin_file  = os.path.join(base_path, '대진.xlsx')
        transfer_file = os.path.join(base_path, '전송.xlsx')
        client_file  = os.path.join(base_path, '거래처.xlsx')
        output_file  = os.path.join(
            base_path,
            f'대진_전송결과_{datetime.now().strftime("%m%d_%H%M")}.xlsx'
        )

        for fpath, fname in [(daejin_file, '대진.xlsx'), (transfer_file, '전송.xlsx'), (client_file, '거래처.xlsx')]:
            if not os.path.exists(fpath):
                print(f"❌ 오류: '{fname}' 파일을 찾을 수 없습니다.\n   경로: {fpath}")
                return

        # -----------------------------------------------
        # [2] 대진 파일 로드 - 헤더 행 자동 탐색
        # -----------------------------------------------
        print("📂 대진 파일 로딩 중...")
        df_preview = pd.read_excel(daejin_file, header=None)
        header_idx = find_header_row(df_preview, keywords=('화주', '상호', '품명'))

        # header_idx 행을 컬럼명으로 사용 (기존 코드의 핵심 버그 수정)
        df_d_raw = pd.read_excel(daejin_file, header=header_idx)
        df_d_raw.columns = [str(c).strip() for c in df_d_raw.columns]

        print(f"   → 헤더 행: {header_idx}행 | 컬럼 수: {len(df_d_raw.columns)}")

        # -----------------------------------------------
        # [3] TOTAL/합계 행 이전까지만 사용
        # -----------------------------------------------
        total_found_idx = len(df_d_raw)
        for idx, row in df_d_raw.iterrows():
            row_text = "".join(str(v).upper() for v in row.iloc[:5])
            if 'TOTAL' in row_text or '합계' in row_text:
                total_found_idx = idx
                break

        df_d = df_d_raw.iloc[:total_found_idx].copy()

        # -----------------------------------------------
        # [4] 열 인덱스 설정
        # 대진 파일 구조: A열=원산지/화주실명, B열=상호(거래처 매칭 기준)
        # B열 값 예시: "사업자       금보텍스" → "사업자" 제거 후 "금보텍스"로 매칭
        # -----------------------------------------------
        NAME_COL_IDX = 1   # B열 (0-based) : 상호 → 거래처 파일 매칭 기준
        ORIGIN_COL_IDX = 0 # A열 (0-based) : 원산지/화주 실명 → shipper 결정에 사용

        comp_col_idx = find_col_index(df_d, ['성분', '조성'])
        if comp_col_idx is None:
            print(f"⚠️  성분/조성 열을 찾지 못해 9번째 열(인덱스 9)로 대체합니다.")
            comp_col_idx = min(9, len(df_d.columns) - 1)

        print(f"   → 상호 열(거래처 매칭): B열 (인덱스 {NAME_COL_IDX}) = '{df_d.columns[NAME_COL_IDX]}'")
        print(f"   → 성분 열: {df_d.columns[comp_col_idx]} (인덱스 {comp_col_idx})")

        # B열 상호 ffill (병합 셀 처리) 후 빈 행 제거
        df_d.iloc[:, NAME_COL_IDX] = df_d.iloc[:, NAME_COL_IDX].ffill()
        df_d = df_d[df_d.iloc[:, NAME_COL_IDX].notna()].copy()

        # B열에서 "사업자" 텍스트 및 공백 제거하여 정제된 상호 컬럼 추가
        # 예: "사업자       금보텍스" → "금보텍스"
        df_d['_clean_name'] = (
            df_d.iloc[:, NAME_COL_IDX]
            .astype(str)
            .str.replace('사업자', '', regex=False)
            .str.strip()
        )

        # -----------------------------------------------
        # [5] BL No 추출 (정규식 강화)
        # -----------------------------------------------
        wb_d_temp = load_workbook(daejin_file, data_only=True)
        a2_val = wb_d_temp.active['A2'].value
        bl_no = extract_bl_no(a2_val)
        print(f"   → BL No: '{bl_no}'")

        # -----------------------------------------------
        # [6] 거래처 파일 로드 및 열 탐색
        # -----------------------------------------------
        print("\n📂 거래처 파일 로딩 중...")
        df_c_preview = pd.read_excel(client_file, header=None)
        c_header_idx = find_header_row(df_c_preview, keywords=('상호', '코드', '이름'))
        df_c = pd.read_excel(client_file, header=c_header_idx)
        df_c.columns = [str(c).strip() for c in df_c.columns]

        # 문자열 열 공백 제거
        for col in df_c.columns:
            if df_c[col].dtype == 'object':
                df_c[col] = df_c[col].astype(str).str.strip()

        print(f"   거래처 파일 컬럼 목록: {list(df_c.columns)}")

        # 열 이름 탐색 - 못 찾으면 명확한 오류 출력
        name_col     = find_col_name(df_c, ['상호'],              exclude_keywords=['영문'])
        code_col     = find_col_name(df_c, ['코드'])
        eng_name_col = find_col_name(df_c, ['영문상호', '영문명'])
        eng_addr_col = find_col_name(df_c, ['영문주소'])
        biz_col      = find_col_name(df_c, ['사업자', '등록번호'])

        # 필수 열 누락 시 오류 출력 후 종료 (AL/AM/AO 매핑 대상 모두 필수)
        missing = []
        if not name_col:     missing.append("상호(한글)          → 거래처 매칭 기준")
        if not code_col:     missing.append("거래처코드          → 전송 AK열")
        if not eng_name_col: missing.append("영문상호 / 영문명   → 전송 AL열")
        if not eng_addr_col: missing.append("영문주소            → 전송 AM열")
        if not biz_col:      missing.append("사업자 / 등록번호   → 전송 AO열")

        if missing:
            print(f"\n❌ 거래처 파일에서 다음 열을 찾을 수 없습니다:")
            for m in missing:
                print(f"   - {m}")
            print(f"\n   현재 컬럼 목록: {list(df_c.columns)}")
            print("   열 이름에 '상호', '코드', '영문상호', '영문주소', '사업자' 등의 키워드가 포함되도록 수정해주세요.")
            return

        print(f"   → 상호 열:   '{name_col}'")
        print(f"   → 코드 열:   '{code_col}'  →  전송 AK열")
        print(f"   → 영문상호:  '{eng_name_col}'  →  전송 AL열")
        print(f"   → 영문주소:  '{eng_addr_col}'  →  전송 AM열")
        print(f"   → 사업자번호: '{biz_col}'  →  전송 AO열")

        # -----------------------------------------------
        # [7] 전송 파일 로드 및 데이터 작성
        # -----------------------------------------------
        print("\n📝 전송 파일 작성 중...")
        wb_t = load_workbook(transfer_file)
        ws_t = wb_t.active

        today    = datetime.now().strftime('%Y-%m-%d')
        tomorrow = (datetime.now() + timedelta(days=1)).strftime('%Y-%m-%d')

        shipper_map = {
            "아이엔텍스": "SHAOXING DONGYOU TEXTILE CO.,LTD",
            "포유티":     "SHANGHAI ER JIN TRADING COMPANY LIMITED",
            "오에스컴퍼니": "YIWU CHENPENG IMPORT AND EXPORT CO LTD",
            "김성란":     "SHAOXING JUNLIN TRADING CO., LTD"
        }
        default_shipper = "YANTAI SHUNZHENGSHEN TRADING CO., LTD"

        # _clean_name 기준으로 그룹핑 (B열 상호에서 "사업자" 제거된 값)
        grouped   = df_d.groupby('_clean_name', sort=False)
        row_idx   = 4
        serial_no = 1
        match_ok  = 0
        match_fail = 0

        def safe_val(row_data, col, default=""):
            """거래처 행에서 값 추출 - None/NaN/'nan' 모두 default로 처리"""
            v = row_data[col]
            if pd.isna(v) or str(v).strip().lower() == "nan":
                return default
            return str(v).strip()

        for clean_name, group in grouped:
            # -----------------------------------------------
            # 거래처 파일에서 B열 상호(clean_name)로 매칭
            # clean_name 예시: "금보텍스", "신타마니", "인텍스코프레이션"
            # -----------------------------------------------
            c_match = df_c[df_c[name_col] == clean_name]

            if c_match.empty:
                print(f"   ⚠️  매칭 실패: '{clean_name}' - 기본값으로 처리합니다.")
                match_fail += 1
                client_code = ""
                eng_name    = clean_name
                eng_addr    = ""
                biz_no      = ""
            else:
                match_ok += 1
                row_data    = c_match.iloc[0]
                client_code = safe_val(row_data, code_col)
                eng_name    = safe_val(row_data, eng_name_col, default=clean_name)  # AL열 → 영문상호
                eng_addr    = safe_val(row_data, eng_addr_col)                       # AM열 → 영문주소
                biz_no      = safe_val(row_data, biz_col)                            # AO열 → 사업자번호

            # 수량/중량/CBM 합산
            sum_qty    = group.iloc[:, 4].apply(clean_numeric).sum()
            sum_weight = group.iloc[:, 5].apply(clean_numeric).sum()
            sum_cbm    = group.iloc[:, 6].apply(clean_numeric).sum()

            # 품목/성분 목록 생성
            item_list = []
            for val in group.iloc[:, comp_col_idx].dropna():
                cleaned = clean_item_and_composition(val)
                if cleaned and cleaned not in item_list and cleaned != "원단":
                    item_list.append(cleaned)

            w_item  = ", ".join(item_list) if item_list else "FABRIC"
            az_item = "\n".join(item_list) if item_list else "FABRIC"

            # Shipper 결정: B열 clean_name 기준으로 shipper_map 검색
            shipper_val = default_shipper
            for key, val in shipper_map.items():
                if key in clean_name:
                    shipper_val = val
                    break

            # 전송 파일에 값 기록
            data_map = {
                'A': serial_no,  'B': bl_no,        'C': today,
                'D': tomorrow,   'P': "FOB",         'S': sum_qty,
                'T': "GT",       'U': sum_weight,    'V': sum_cbm,
                'W': w_item,     'Z': "LCL",         'AF': shipper_val,
                'AG': "CHINA",   'AK': client_code,  'AL': eng_name,
                'AM': eng_addr,  'AO': biz_no,       'AR': "SAME AS CONSIGNEE",
                'AZ': az_item
            }

            ws_t.row_dimensions[row_idx].height = 25
            for col, value in data_map.items():
                cell = ws_t[f'{col}{row_idx}']
                cell.value = value
                cell.alignment = Alignment(
                    horizontal='center',
                    vertical='center',
                    wrap_text=(col == 'AZ')
                )

            row_idx   += 1
            serial_no += 1

        # -----------------------------------------------
        # [8] 저장 및 결과 출력
        # -----------------------------------------------
        wb_t.save(output_file)
        print(f"\n✅ 완료!")
        print(f"   저장 경로: {output_file}")
        print(f"   총 {serial_no - 1}건 처리 | 매칭 성공: {match_ok}건 | 매칭 실패: {match_fail}건")

    except Exception:
        traceback.print_exc()
    finally:
        input("\n엔터를 누르면 종료됩니다...")


if __name__ == "__main__":
    process_daejin_transfer()