import openpyxl
from openpyxl.cell.cell import MergedCell
from deep_translator import GoogleTranslator
import os
import time
import traceback
import re

# 고유명사 및 특수 매핑
KEYWORD_MAP = {
    "모서리 커버": "Corner Cover", "비니": "Beanie", "아크릴 스탠드": "Acrylic Stand",
    "백팩": "Backpack", "스프링": "Spring", "전기 모터": "Motor",
    "철사": "Cable", "봉투": "OPP Bag", "소파": "Sofa", "장식품": "Ornament"
}

# 번역 결과 캐싱을 위한 딕셔너리 (중복 번역 방지)
translation_cache = {}

def translate_safe(text, translator):
    if not text: return ""
    text_str = str(text).strip()
    
    # 1. 고유명사 맵 확인
    for ko, en in KEYWORD_MAP.items():
        if ko in text_str: return en
    
    # 2. 캐시 확인 (이미 번역한 적이 있다면 즉시 반환)
    if text_str in translation_cache:
        return translation_cache[text_str]
    
    # 3. 신규 번역 진행
    try:
        # 특수문자 제거 (번역 품질 향상)
        clean_text = re.sub(r'[^\w\s,]', '', text_str)
        time.sleep(0.3)  # API 차단 방지용 딜레이
        translated = translator.translate(clean_text)
        
        # 단어 개수 제한 (실무상 3~4단어가 적당)
        result = " ".join(translated.split()[:4])
        
        # 캐시에 저장
        translation_cache[text_str] = result
        return result
    except Exception as e:
        print(f"⚠️ 번역 오류 ({text_str}): {e}")
        return text_str

def safe_write(ws, r, c, value):
    """병합된 셀인지 확인 후 안전하게 쓰기"""
    cell = ws.cell(row=r, column=c)
    if not isinstance(cell, MergedCell):
        cell.value = value

def main():
    try:
        input_file = '진성물류.xlsx'
        output_file = '진성물류_최종보완_전품목.xlsx'

        if not os.path.exists(input_file):
            print(f"❌ 파일을 찾을 수 없습니다: {input_file}")
            return

        print("🚀 [진성물류] 번역 및 품목 취합 로직 가동...")
        wb = openpyxl.load_workbook(input_file)
        translator = GoogleTranslator(source='ko', target='en')

        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            print(f"📑 [{sheet_name}] 시트 처리 중...")

            bl_groups = {}     # B/L별 품명 리스트
            bl_first_row = {}  # B/L별 시작 행 번호
            current_bl = None

            # --- 1단계: 번역 및 데이터 수집 ---
            max_row = ws.max_row
            for r in range(3, max_row + 1):
                bl_val = ws.cell(row=r, column=1).value
                raw_name = ws.cell(row=r, column=3).value # C열: 한국어 품명
                
                # A열(B/L) 값이 있으면 갱신
                if bl_val is not None:
                    current_bl = str(bl_val).strip()
                
                if not current_bl or not raw_name:
                    continue

                # 품명 번역 (캐싱 활용)
                translated_name = translate_safe(raw_name, translator)
                
                # C열에 번역된 영문 이름 쓰기
                safe_write(ws, r, 3, translated_name)

                # B/L별 그룹화 로직
                if current_bl not in bl_groups:
                    bl_groups[current_bl] = []
                    bl_first_row[current_bl] = r
                
                # 중복 품명 제외하고 리스트업
                if translated_name not in bl_groups[current_bl]:
                    bl_groups[current_bl].append(translated_name)

            # --- 2단계: O열(15번)에 취합된 데이터 입력 ---
            print(f"📝 [{sheet_name}] O열 취합 데이터 입력 중...")
            for bl_no, names in bl_groups.items():
                target_row = bl_first_row[bl_no]
                # 품명이 여러 개일 경우 콤마로 연결, 최대 길이 제한
                combined_text = ", ".join(names)[:240] 
                safe_write(ws, target_row, 15, combined_text)

        wb.save(output_file)
        print(f"\n✨ 작업 완료! 결과물: {output_file}")

    except Exception as e:
        print(f"❌ 치명적 오류 발생")
        traceback.print_exc()

if __name__ == "__main__":
    main()
    input("\n종료하려면 엔터를 누르세요...")