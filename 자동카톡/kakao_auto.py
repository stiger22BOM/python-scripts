import pandas as pd
import pyautogui
import pyperclip
import time
import datetime
import os
import math

# --- [설정] ---
FILE_NAME = "2026 이우CLP.xlsx"

def send_kakao(shipper_search, final_msg):
    """카카오톡 전송 보완 로직 (대기 시간 및 클릭 보완)"""
    
    # 1. 채팅방 찾아 바로가기 (Ctrl + K)
    pyautogui.hotkey('ctrl', 'k') 
    time.sleep(1.5) 
    
    # 2. 검색어 입력 (-CO 제외)
    pyperclip.copy(shipper_search)
    pyautogui.hotkey('ctrl', 'v')
    time.sleep(2.5) # 검색 결과 필터링 시간 대폭 증가 (중요)
    
    # 3. 첫 번째 항목 확실히 선택 (엔터 전 아래 방향키 입력)
    pyautogui.press('down')
    time.sleep(0.5)
    pyautogui.press('enter')
    time.sleep(2.5) # 채팅방 열리는 시간 대폭 증가
    
    # 4. 메시지 입력 및 전송
    pyperclip.copy(final_msg)
    pyautogui.hotkey('ctrl', 'v')
    time.sleep(0.8)
    pyautogui.press('enter')
    time.sleep(1.2)
    
    # 5. ESC로 채팅방 닫기 (메인창 복귀)
    pyautogui.press('esc')
    time.sleep(1.0)

def main():
    try:
        path = os.path.join(os.getcwd(), FILE_NAME)
        today_sheet = datetime.datetime.now().strftime('%m-%d')
        today_date = datetime.datetime.now().strftime('%Y-%m-%d')

        if not os.path.exists(path):
            print(f"❌ 파일을 찾을 수 없습니다: {path}")
            return

        print(f"\n--- [보명해운항공 자동 발송 시스템] ---")
        start_row = int(input("시작할 행 번호(예: 5): "))
        end_row = int(input("종료할 행 번호(예: 10): "))

        # 데이터 로드
        df = pd.read_excel(path, sheet_name=today_sheet, header=None)
        target_range = df.iloc[start_row-1 : end_row, [1, 2]]

        # 1. 공통 문구 편집 기능
        print("\n" + "="*50)
        print("📝 기본 문구를 확인하세요. 수정을 원하면 아래에 입력하세요.")
        print("(수정 없이 진행하려면 그냥 '엔터'를 누르세요)")
        print("="*50)
        
        sample_msg = f"""고객님의 화물이 입항되었습니다. 
수입검사 유무 및 작업상황 확인후 스케줄 전달 드리겠습니다."""
        
        print(f"[현재 기본본문]: {sample_msg}")
        user_edit = input("\n[수정할 본문 입력] > ").strip()
        if user_edit:
            sample_msg = user_edit

        # 2. 발송 리스트 구성
        send_list = []
        for _, row in target_range.iterrows():
            raw_name = str(row.iloc[0]).strip()
            qty = row.iloc[1]
            if raw_name == 'nan' or not raw_name: continue
            
            search_name = raw_name.replace("-CO", "").strip()
            
            # 소수점 제거
            try: qty_val = int(float(qty))
            except: qty_val = qty

            # 개별 메시지 조립
            final_msg = f"""#보명해운항공#
*입항통지안내* 안녕하세요  
{sample_msg}
통관 완료 후 도착지 정보에 따라 배송이 
진행될 예정입니다. 변동 사항이 있을 
경우 메세지 or 전화연락 부탁드립니다. 

 -화주명 : {raw_name}
-입항수량 : {qty_val} GT
-입항날짜 : {today_date}
-통관문의 : 032-773-1823~5
행복한 하루 되세요 . 감사합니다."""
            
            send_list.append((search_name, raw_name, final_msg))

        # 3. 최종 확인
        print(f"\n총 {len(send_list)}건의 발송 준비가 완료되었습니다.")
        confirm = input("실제로 발송을 시작할까요? (Y/N): ")
        if confirm.upper() != 'Y': return

        print("\n🚀 5초 뒤 시작! 카카오톡 창을 '클릭'해서 활성화하세요.")
        time.sleep(5)

        for s_name, r_name, f_msg in send_list:
            print(f"▶ [{r_name}] 검색 및 전송 중...")
            send_kakao(s_name, f_msg)

        print("\n✅ 발송 완료!")

    except Exception as e:
        print(f"\n❌ 오류: {e}")

if __name__ == "__main__":
    main()
    input("\n엔터를 누르면 종료됩니다.")