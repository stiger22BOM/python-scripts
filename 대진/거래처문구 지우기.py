import pandas as pd
import re
import os

def ultra_fast_clean_korean():
    # 1. 경로 설정
    folder_path = r"C:\Users\lekyw\파이썬코드\대진"
    file_path = os.path.join(folder_path, "거래처.xlsx")
    output_path = os.path.join(folder_path, "거래처_정리완료.xlsx")
    
    if not os.path.exists(file_path):
        print(f"❌ 파일을 찾을 수 없습니다: {file_path}")
        return

    print("🚀 초고속 엔진(Pandas)으로 데이터 분석 및 수정을 시작합니다...")

    try:
        # 2. 데이터 불러오기 (1~7행은 머리말로 따로 보관, 8행부터 데이터)
        df_header = pd.read_excel(file_path, nrows=7, header=None) # 1~7행 보관
        df_data = pd.read_excel(file_path, skiprows=7) # 8행부터 데이터

        # 3. 열 인덱스 정의 (A=0, B=1, C=2, D=3, E=4)
        b_col = df_data.columns[1] # B열 (거래처명 등)
        e_col = df_data.columns[4] # E열 (주소 등)

        # 4. [수정] B열에서 (주), 주식회사 제거 및 공백 정리
        df_data[b_col] = df_data[b_col].astype(str).str.replace(r"\(주\)|주식회사", "", regex=True).str.strip()
        print("   ✍️ B열의 '(주)' 및 '주식회사' 문구 제거 완료!")

        # 5. [수정] E열에 한글(주소 등)이 포함된 행 삭제
        original_len = len(df_data)
        korean_pattern = '[가-힣]'
        
        # E열에서 한글이 검색되지 않는 행만 필터링하여 남김
        df_data = df_data[~df_data[e_col].astype(str).str.contains(korean_pattern, na=False)]
        
        print(f"   📊 필터링 완료: {original_len}행 -> {len(df_data)}행 (삭제된 한글 주소 행: {original_len - len(df_data)}개)")

        # 6. 서식을 유지하며 저장 (XlsxWriter 사용)
        print("   💾 서식을 적용하여 파일을 저장 중입니다...")
        writer = pd.ExcelWriter(output_path, engine='xlsxwriter')
        
        # 헤더(1~7행) 먼저 쓰기
        df_header.to_excel(writer, sheet_name='Sheet1', index=False, header=False)
        
        # 데이터(8행부터) 이어 쓰기
        df_data.to_excel(writer, sheet_name='Sheet1', startrow=7, index=False)

        # 기본 서식 설정 (글꼴, 크기 등 일괄 적용)
        workbook  = writer.book
        worksheet = writer.sheets['Sheet1']
        
        base_format = workbook.add_format({'font_name': '돋움', 'font_size': 9})
        worksheet.set_column('A:ZZ', None, base_format) # 모든 열에 기본 글꼴 적용

        writer.close()
        print(f"✅ 모든 작업이 완료되었습니다! 파일 확인: {output_path}")

    except Exception as e:
        print(f"❌ 에러 발생: {e}")
    
    input("\n[작업 완료] 엔터를 누르면 종료됩니다.")

if __name__ == "__main__":
    ultra_fast_clean_korean()