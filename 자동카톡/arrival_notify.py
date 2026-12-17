"""수입 화물 입항 예정 내역 -> 엑셀 정리 -> 카톡 단체방 전송 (평일 09:00)

pip install pandas openpyxl pyautogui pyperclip schedule holidays
  python arrival_notify.py              # 상주 실행: 08:50 준비, 09:00 전송
  python arrival_notify.py --pick       # CLP 엑셀 선택(경로 저장)
  python arrival_notify.py --prepare    # 자료 확인/엑셀/메시지 작성만 (전송 안 함)
  python arrival_notify.py --send       # 지금 전송 (준비 안 됐으면 준비 후 전송)
  python arrival_notify.py --send --dry # 전송 직전까지만 (메시지 출력)
  (테스트 전송: --room 이경원  → 해당 방으로만 보내고 전송기록은 남기지 않음)
  (행 지정: --start 5 --end 10 / 실행 때 직접 입력: --ask / 설정파일 start_row,end_row)
  (--date 2026-12-16 을 붙이면 그 날짜 기준으로 실행: 테스트용)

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


def today_date():
    """--date YYYY-MM-DD 로 날짜를 지정해 테스트 가능"""
    a = sys.argv
    if "--date" in a and a.index("--date") + 1 < len(a):
        return dt.date.fromisoformat(a[a.index("--date") + 1])
    return dt.date.today()


def room_override():
    a = sys.argv
    return a[a.index("--room") + 1] if "--room" in a and a.index("--room") + 1 < len(a) else None


def row_range(c):
    """읽을 행 범위. 우선순위: --ask(직접 입력) > --start/--end > 설정파일 start_row/end_row(0=표 끝까지)"""
    a = sys.argv

    def opt(name):
        return int(a[a.index(name) + 1]) if name in a and a.index(name) + 1 < len(a) else None

    start = opt("--start") or c.get("start_row", 5)
    end = opt("--end") or c.get("end_row", 0) or None
    if "--ask" in a:
        s = input(f"시작 행 번호 (엔터={start}): ").strip()
        e = input(f"종료 행 번호 (엔터={end or '표 끝까지'}): ").strip()
        start = int(s) if s else start
        end = int(e) if e else end
    if end and end < start:
        raise SystemExit(f"❌ 종료 행({end})이 시작 행({start})보다 작습니다.")
    return start, end


def find_sheet(names, d):
    """시트명 형식: 26.12.17목 / 2026.12.17 / 12-17 / 2026-12-17 (뒤에 요일 등이 붙어도 됨)"""
    pats = (f"{d:%y.%m.%d}", f"{d:%Y.%m.%d}", f"{d:%m-%d}", f"{d:%Y-%m-%d}")
    for n in names:
        sn = str(n).strip().replace(" ", "")
        if any(sn.startswith(p) for p in pats):
            return n
    return None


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


def find_clp(c):
    """CLP 파일 경로: clp_path(파일 또는 폴더). 비어 있으면 --pick 으로 선택."""
    p = c.get("clp_path", "")
    if p and not os.path.isabs(p):
        p = os.path.join(BASE, p)
    if p and os.path.isdir(p):
        fs = [f for f in glob.glob(os.path.join(p, c.get("clp_glob", "*CLP*.xls*")))
              if not os.path.basename(f).startswith("~$")]
        p = max(fs, key=os.path.getmtime) if fs else ""
    return p if p and os.path.isfile(p) else None


def pick_clp():
    """파일 선택 창에서 CLP 엑셀을 골라 arrival_config.json 에 저장"""
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk(); root.withdraw()
    p = filedialog.askopenfilename(title="CLP 엑셀 선택", filetypes=[("Excel", "*.xlsx *.xlsm *.xls")])
    if not p:
        print("선택 취소")
        return
    c = cfg(); c["clp_path"] = p
    with open(os.path.join(BASE, "arrival_config.json"), "w", encoding="utf-8") as f:
        json.dump(c, f, ensure_ascii=False, indent=2)
    print(f"CLP 경로 저장: {p}")


def build(today, c):
    """CLP 엑셀에서 날짜(MM-DD) 시트별로 B열 화주명 / C열 CT수량 등을 읽는다."""
    import openpyxl
    from openpyxl.utils import column_index_from_string as ci
    path = find_clp(c)
    if not path:
        return None, "CLP 파일을 찾을 수 없음 (python arrival_notify.py --pick 으로 선택)"
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    col = {k: (ci(v) if v else None) for k, v in c["columns"].items()}
    rows, missing = [], []
    start, end = row_range(c)
    report(f"읽을 행: {start}행 ~ {end or '표 끝'}행")
    for i in range(c["lookahead_days"] + 1):
        d = today + dt.timedelta(days=i)
        if not is_workday(d, c):
            continue
        name = find_sheet(wb.sheetnames, d)
        if not name:
            missing.append(f"{d:%y.%m.%d}")
            continue
        ws = wb[name]
        for r in ws.iter_rows(min_row=start, max_row=end, values_only=True):
            cell = lambda k: ("" if not col[k] or col[k] > len(r) or r[col[k] - 1] is None
                              else str(r[col[k] - 1]).strip())
            shipper = cell("shipper")
            if not shipper:
                if rows and rows[-1]["입항일"] == d:
                    break  # 표 끝
                continue
            if shipper.replace(" ", "") in ("합계", "TOTAL", "Total", "total"):
                continue
            qty = cell("qty")
            try:
                qty = str(int(float(qty)))
            except ValueError:
                pass
            rows.append({"입항일": d, "화주명": shipper, "CT수량": qty, "선박명": cell("vessel"),
                         "항차": cell("voyage"), "입항시간": cell("time")})
    wb.close()
    if missing:
        report(f"ℹ 해당 날짜 시트 없음: {', '.join(missing)}")
    if not rows:
        return None, f"입항 예정 내역 없음 (CLP: {os.path.basename(path)}, 시트 없음: {missing})"
    out = pd.DataFrame(rows)
    # 컬럼 지정 안 한 항목은 제외, 지정했는데 빈 값은 임의로 채우지 않고 '확인필요'
    keep = ["입항일", "화주명", "CT수량"] + [n for n, k in (("선박명", "vessel"), ("항차", "voyage"), ("입항시간", "time")) if col[k]]
    out = out[keep].replace("", "확인필요")
    return (out, path), None


def make_messages(out, c):
    """화주(CLP B열)별 1통: [(key, room, msg)]"""
    items = []
    tpl = "\n".join(c["template"])
    for _, r in out.iterrows():
        d = r["입항일"]
        msg = tpl.format(화주명=r["화주명"], 입항수량=r["CT수량"], 입항날짜=f"{d:%Y-%m-%d}")
        room = c["room"] if c.get("room_mode", "group") == "group" else r["화주명"].replace("-CO", "").strip()
        room = room_override() or room
        items.append({"key": f"{d}|{r['화주명']}", "room": room, "msg": msg})
    return items


def paths(today):
    return (os.path.join(OUT, f"입항내역_{today}.xlsx"), os.path.join(OUT, f"메시지_{today}.json"))


def prepare(today=None):
    today, c = today or today_date(), cfg()
    if not is_workday(today, c):
        report(f"{today} 휴무일(주말/공휴일): 실행 안 함")
        return False
    res, err = build(today, c)
    if err:
        report(f"❌ 전송 불가 - {err}")
        return False
    out, src = res
    xl, js = paths(today)
    out.to_excel(xl, index=False)
    items = make_messages(out, c)
    with open(js, "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=1)
    report(f"✔ 준비 완료: {len(items)}건 (원본 {os.path.basename(src)}) -> {os.path.basename(xl)}")
    return True


def load_log():
    try:
        with open(LOG, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, ValueError):
        return {}


def mark_sent(today, key):
    log = load_log()
    log.setdefault(str(today), []).append(key)
    with open(LOG, "w", encoding="utf-8") as f:
        json.dump(log, f, ensure_ascii=False, indent=1)


def send_kakao(room, msg):
    import pyautogui, pyperclip
    try:  # 카톡 창을 앞으로 (Ctrl+K 는 카톡 창이 활성화돼 있어야 동작)
        w = [x for x in pyautogui.getWindowsWithTitle("카카오톡") if x.title.strip() == "카카오톡"]
        if w:
            if w[0].isMinimized:
                w[0].restore()
            w[0].activate()
            time.sleep(1.0)
    except Exception:
        pass
    pyautogui.hotkey("ctrl", "k"); time.sleep(1.5)
    pyperclip.copy(room); pyautogui.hotkey("ctrl", "v"); time.sleep(2.5)
    pyautogui.press("down"); time.sleep(0.5)
    pyautogui.press("enter"); time.sleep(2.5)
    pyperclip.copy(msg); pyautogui.hotkey("ctrl", "v"); time.sleep(0.8)
    pyautogui.press("enter"); time.sleep(1.2)
    pyautogui.press("esc")


def send(dry=False, wait=0):
    today, c = today_date(), cfg()
    test = "--room" in sys.argv or "--test" in sys.argv  # 테스트: 기록/재사용 파일 안 남김
    if not is_workday(today, c):
        report(f"{today} 휴무일: 전송 안 함")
        return
    if test:
        res, err = build(today, c)
        if err:
            report(f"❌ 전송 불가 - {err}")
            return
        items, done = make_messages(res[0], c), set()
        report(f"🧪 테스트 모드: 전송 기록을 남기지 않습니다 ({len(items)}건 -> {room_override() or c['room']})")
    else:
        _, js = paths(today)
        # 행/날짜 옵션을 주거나 --dry 이면 항상 새로 읽음 (이전에 만든 메시지 재사용 방지)
        fresh = dry or any(o in sys.argv for o in ("--start", "--end", "--ask", "--date"))
        if (fresh or not os.path.exists(js)) and not prepare(today):
            return  # 자료 없으면 전송하지 않음 (사유는 prepare에서 보고)
        with open(js, encoding="utf-8") as f:
            items = json.load(f)
        done = set(load_log().get(str(today), []))
    ok = fail = skip = 0
    if wait and not dry and any(it["key"] not in done for it in items):
        print(f"\n▶ {wait}초 뒤 전송을 시작합니다. 카카오톡(PC)을 로그인해 두고, 시작 후에는 마우스/키보드를 만지지 마세요.")
        print("  중단: Ctrl+C 또는 마우스를 화면 왼쪽 위 모서리로")
        time.sleep(wait)
    for it in items:
        if it["key"] in done and not dry:
            skip += 1
            continue
        if dry:
            print(f"--- DRY RUN → {it['room']} ---\n{it['msg']}\n")
            continue
        try:
            send_kakao(it["room"], it["msg"])
            if not test:
                mark_sent(today, it["key"])
            ok += 1
            report(f"✅ 전송 성공 [{it['key']}] -> {it['room']}")
        except Exception as e:
            fail += 1
            report(f"❌ 전송 실패 [{it['key']}] -> {it['room']}: {e}")
    if not dry:
        report(f"📋 결과: 성공 {ok} / 실패 {fail} / 중복건너뜀 {skip} (전체 {len(items)})")


def main():
    a = sys.argv[1:]
    if "--pick" in a:
        pick_clp()
    elif "--prepare" in a:
        prepare()
    elif "--send" in a:
        send("--dry" in a, wait=5)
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
