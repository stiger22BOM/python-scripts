"""PC 카카오톡 정시 반복 알림 (pyautogui 방식)

사용법:
  pip install pyautogui pyperclip schedule
  python kakao_scheduler.py            # schedule.json 대로 계속 실행
  python kakao_scheduler.py --test     # 첫 번째 작업을 지금 즉시 1회 발송 (동작 확인용)

주의:
  - PC 카톡이 로그인된 상태여야 하고, 실행 중 마우스/키보드를 건드리면 오발송될 수 있음
  - 화면 잠금/절전 상태에서는 동작하지 않음
  - 마우스를 화면 좌측 상단 모서리로 던지면 pyautogui 비상정지(FailSafe)
"""
import datetime
import json
import os
import sys
import time

import pyautogui
import pyperclip
import schedule

CONFIG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "schedule.json")
WEEKDAYS = "월화수목금토일"

pyautogui.FAILSAFE = True


def send_kakao(room, msg):
    """채팅방 검색(Ctrl+K) -> 첫 결과 열기 -> 붙여넣기 -> 전송 -> ESC"""
    pyautogui.hotkey("ctrl", "k")
    time.sleep(1.5)
    pyperclip.copy(room)
    pyautogui.hotkey("ctrl", "v")
    time.sleep(2.5)
    pyautogui.press("down")
    time.sleep(0.5)
    pyautogui.press("enter")
    time.sleep(2.5)
    pyperclip.copy(msg)
    pyautogui.hotkey("ctrl", "v")
    time.sleep(0.8)
    pyautogui.press("enter")
    time.sleep(1.2)
    pyautogui.press("esc")
    time.sleep(1.0)


def run_job(job):
    now = datetime.datetime.now()
    wd = WEEKDAYS[now.weekday()]
    days = job.get("days", "")
    if days and wd not in days:
        return
    msg = job["message"].format(
        date=now.strftime("%Y-%m-%d"), time=now.strftime("%H:%M"), weekday=wd + "요일"
    )
    try:
        send_kakao(job["room"], msg)
        print(f"[{now:%Y-%m-%d %H:%M:%S}] 발송 완료 -> {job['room']}")
    except Exception as e:  # 한 건 실패해도 스케줄러는 계속 동작
        print(f"[{now:%Y-%m-%d %H:%M:%S}] 발송 실패: {e}")


def main():
    with open(CONFIG, encoding="utf-8") as f:
        jobs = json.load(f)["jobs"]

    if "--test" in sys.argv:
        print("3초 후 첫 번째 작업을 즉시 발송합니다. 카톡 창을 준비하세요.")
        time.sleep(3)
        j = dict(jobs[0], days="")
        run_job(j)
        return

    for job in jobs:
        schedule.every().day.at(job["time"]).do(run_job, job)
        print(f"등록: {job['time']} {job.get('days') or '매일'} -> {job['room']}")

    print("스케줄러 실행 중... (종료: Ctrl+C)")
    while True:
        schedule.run_pending()
        time.sleep(1)


if __name__ == "__main__":
    main()
