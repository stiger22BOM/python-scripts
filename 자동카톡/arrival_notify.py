"""수입 화물 입항 예정 내역 -> 엑셀 정리 -> 카톡 단체방 전송 (평일 09:00)

pip install pandas openpyxl pyautogui pyperclip schedule holidays
  python arrival_notify.py              # 상주 실행: 08:50 준비, 09:00 전송
  python arrival_notify.py --prepare    # 자료 확인/엑셀/메시지 작성만 (전송 안 함)
  python arrival_notify.py --send       # 지금 전송 (준비 안 됐으면 준비 후 전송)
  python arrival_notify.py --send --dry # 전송 직전까지만 (메시지 출력)

산출물(출력/ 폴더): 입항내역_YYYY-MM-DD.xlsx, 메시지_YYYY-MM-DD.txt
기록: 출력/sent_log.json (중복전송 방지), 출력/report.log (성공/실패 보고)
"""
import datetime as dt
import glob
import json
import os
import sys
import time

import pandas as pd

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "출력")
LOG = os.path.join(OUT, "sent_log.json")
REPORT = os.path.join(OUT, "report.log")
WD = "월화수목금토일"
os.makedirs(OUT, exist_ok=True)


def cfg():
    with open(os.path.join(BASE, "arrival_config.json"), encoding="utf-8") as f:
        return json.load(f)


def report(msg):
    line = f"[{dt.datetime.now():%Y-%m-%d %H:%M:%S}] {msg}"
    print(line)
    with open(REPORT, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def is_workday(d, c):
    if d.weekday() >= 5:
        return False
    if d.isoformat() in c.get("extra_holidays", []):
        return False
    try:
        import holidays
        if d in holidays.KR(years=d.year):
            return False
    except ImportError:
        report("⚠ holidays 미설치: 공휴일 자동판별 불가 (extra_holidays만 적용)")
    return True


def pick(df, names):
    for n in names:
        if n in df.columns:
            return n
    return None


def load(c):
    d = c["input_dir"] if os.path.isabs(c["input_dir"]) else os.path.join(BASE, c["input_dir"])
    files = [f for f in glob.glob(os.path.join(d, c["input_glob"])) if not os.path.basename(f).startswith("~$")]
    if not files:
        return None, "입항 자료 파일 없음"
    path = max(files, key=os.path.getmtime)
    df = pd.read_excel(path, dtype=object)
    df.columns = [str(x).strip() for x in df.columns]
    cols = {k: pick(df, v) for k, v in c["columns"].items()}
    if not cols["vessel"] or not cols["date"]:
        return None, f"필수 컬럼(선박명/입항일) 못 찾음: {path} / 헤더={list(df.columns)}"
    return (df, cols, path), None


def build(today, c):
    got, err = load(c)
    if err:
        return None, err
    df, cols, path = got
    rows = []
    for _, r in df.iterrows():
        raw = r[cols["date"]]
        ts = pd.to_datetime(raw, errors="coerce")
        if pd.isna(ts):
            continue
        t = ""
        if cols["time"] and not pd.isna(r[cols["time"]]):
            t = str(r[cols["time"]]).strip()
            if len(t) >= 5 and t[2] == ":":
                t = t[:5]
        elif ts.hour or ts.minute:
            t = f"{ts:%H:%M}"
        g = lambda k: ("" if not cols[k] or pd.isna(r[cols[k]]) else str(r[cols[k]]).strip())
        rows.append({"입항일": ts.date(), "입항시간": t, "선박명": g("vessel"), "항차": g("voyage")})
    end = today + dt.timedelta(days=c["lookahead_days"])
    rows = [x for x in rows if today <= x["입항일"] <= end]
    if not rows:
        return None, f"{today}~{end} 입항 예정 내역 없음 ({os.path.basename(path)})"
    out = pd.DataFrame(rows).sort_values(["입항일", "입항시간", "선박명"])
    # 비어 있는 값은 임의로 채우지 않고 '확인필요'로 표시
    out = out.replace("", "확인필요")
    return (out, path), None


def make_message(out, c):
    lines = [c["prefix"], ""]
    for d, g in out.groupby("입항일"):
        lines.append(f"■ {d:%Y-%m-%d}({WD[d.weekday()]})")
        for _, r in g.iterrows():
            lines.append(f" - {r['선박명']} / 항차 {r['항차']} / 입항시간 {r['입항시간']}")
        lines.append("")
    return "\n".join(lines).rstrip()


def paths(today):
    return (os.path.join(OUT, f"입항내역_{today}.xlsx"), os.path.join(OUT, f"메시지_{today}.txt"))


def prepare(today=None):
    today, c = today or dt.date.today(), cfg()
    if not is_workday(today, c):
        report(f"{today} 휴무일(주말/공휴일): 실행 안 함")
        return False
    res, err = build(today, c)
    if err:
        report(f"❌ 전송 불가 - {err}")
        return False
    out, src = res
    xl, tx = paths(today)
    out.to_excel(xl, index=False)
    msg = make_message(out, c)
    with open(tx, "w", encoding="utf-8") as f:
        f.write(msg)
    report(f"✔ 준비 완료: {len(out)}건 (원본 {os.path.basename(src)}) -> {os.path.basename(xl)}")
    return True


def sent_today(today):
    try:
        with open(LOG, encoding="utf-8") as f:
            return str(today) in json.load(f)
    except (FileNotFoundError, ValueError):
        return False


def mark_sent(today, room):
    try:
        with open(LOG, encoding="utf-8") as f:
            log = json.load(f)
    except (FileNotFoundError, ValueError):
        log = {}
    log[str(today)] = {"room": room, "at": f"{dt.datetime.now():%H:%M:%S}"}
    with open(LOG, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1)


def send_kakao(room, msg):
    import pyautogui, pyperclip
    pyautogui.hotkey("ctrl", "k"); time.sleep(1.5)
    pyperclip.copy(room); pyautogui.hotkey("ctrl", "v"); time.sleep(2.5)
    pyautogui.press("down"); time.sleep(0.5)
    pyautogui.press("enter"); time.sleep(2.5)
    pyperclip.copy(msg); pyautogui.hotkey("ctrl", "v"); time.sleep(0.8)
    pyautogui.press("enter"); time.sleep(1.2)
    pyautogui.press("esc")


def send(dry=False):
    today, c = dt.date.today(), cfg()
    if not is_workday(today, c):
        report(f"{today} 휴무일: 전송 안 함")
        return
    if sent_today(today) and not dry:
        report(f"⏭ {today} 이미 전송됨: 중복 전송 방지")
        return
    _, tx = paths(today)
    if not os.path.exists(tx) and not prepare(today):
        return  # 사유는 prepare에서 보고됨 (자료 없으면 전송하지 않음)
    with open(tx, encoding="utf-8") as f:
        msg = f.read()
    if dry:
        print(f"--- DRY RUN → {c['room']} ---\n{msg}")
        return
    try:
        send_kakao(c["room"], msg)
        mark_sent(today, c["room"])
        report(f"✅ 전송 성공 -> {c['room']}")
    except Exception as e:
        report(f"❌ 전송 실패 -> {c['room']}: {e}")


def main():
    a = sys.argv[1:]
    if "--prepare" in a:
        prepare()
    elif "--send" in a:
        send("--dry" in a)
    else:
        import schedule
        c = cfg()
        for d in ("monday", "tuesday", "wednesday", "thursday", "friday"):
            getattr(schedule.every(), d).at(c["prepare_time"]).do(prepare)
            getattr(schedule.every(), d).at(c["send_time"]).do(send)
        report(f"스케줄러 시작: 평일 {c['prepare_time']} 준비 / {c['send_time']} 전송")
        while True:
            schedule.run_pending()
            time.sleep(1)


if __name__ == "__main__":
    main()
