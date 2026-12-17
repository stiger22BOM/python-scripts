"""한중 노선 선박 출항 알림 -> PC 카카오톡 방 자동 전송

설치:  python -m pip install pyautogui pyperclip
실행:  python vessel_alert.py              # 계속 켜 두기 (PC 켜짐 + 카톡 로그인 + 화면 잠금 해제)
테스트(카톡 전송 없음, 화면에만 출력):
       python vessel_alert.py --status     # 10척 현재 AIS 상태 표
       python vessel_alert.py --list --dry # 오늘 출항 목록 메시지 미리보기
       python vessel_alert.py --list --dry --date 2026-12-18
테스트 전송:  python vessel_alert.py --list --room 이경원   # 이경원에게만 1회 전송(기록 안 남김)

알림 규칙
 1) 매일 21:00(일~금) 그날 요일 출항 목록
 2) 정기 출항일: 출항 2시간 전부터 30분마다 확인(:00/:30)
    - 출항 약 1시간 전 '출항 전 상태' / 출항 기록 감지 시 '중국 출항' / 지연 시 '출항 지연 가능성'
    - 같은 건은 한 번만 (출력/vessel_state.json 에 기록)
 3) 평소에는 매일 21:00 하루 1회 확인 (정기 외 출항 감지 시 알림)
 4) 접속 실패/해석 실패는 추측하지 않고 '확인 불가' 로 알림
"""
import datetime as dt
import html as htmllib
import json
import os
import re
import sys
import time
import urllib.request

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "출력")
STATE = os.path.join(OUT, "vessel_state.json")
REPORT = os.path.join(OUT, "report.log")
KST = dt.timezone(dt.timedelta(hours=9))
CST = dt.timezone(dt.timedelta(hours=8))
UTC = dt.timezone.utc
WD = "월화수목금토일"
os.makedirs(OUT, exist_ok=True)


def cfg():
    with open(os.path.join(BASE, "vessel_config.json"), encoding="utf-8") as f:
        return json.load(f)


def report(msg):
    line = f"[{dt.datetime.now(KST):%Y-%m-%d %H:%M:%S}] {msg}"
    print(line)
    with open(REPORT, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def argv_val(name):
    a = sys.argv
    return a[a.index(name) + 1] if name in a and a.index(name) + 1 < len(a) else None


# ---------------------------------------------------------------- 사이트 읽기
def page_url(v):
    return (f"https://maritimeoptima.com/public/vessels/pages/imo:{v['imo']}"
            f"/mmsi:{v['mmsi']}/{v['name'].replace(' ', '_')}.html")


def fetch(v):
    req = urllib.request.Request(page_url(v), headers={"User-Agent": "Mozilla/5.0"})
    return urllib.request.urlopen(req, timeout=25).read().decode("utf-8", "ignore")


_TS = re.compile(r"(\d{1,2})(?:st|nd|rd|th) (\w{3}) (\d{2}):(\d{2}) UTC")
_MON = {m: i + 1 for i, m in enumerate("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split())}


def _ts(text, now):
    out = []
    for d, mon, hh, mm in _TS.findall(text):
        if mon not in _MON:
            continue
        t = dt.datetime(now.year, _MON[mon], int(d), int(hh), int(mm), tzinfo=UTC)
        if t > now.astimezone(UTC) + dt.timedelta(days=2):
            t = t.replace(year=t.year - 1)
        out.append(t)
    return out


def parse(h, now):
    """공개 페이지 -> {status, where, calls:[{port,cc,in_port,arr,dep}]}  (해석 못 하면 ValueError)"""
    t = re.sub(r"<script.*?</script>|<style.*?</style>", "", h, flags=re.S)
    t = re.sub(r"<[^>]+>", "\n", t)
    L = [htmllib.unescape(x.strip()) for x in t.split("\n") if x.strip()]
    s = "\n".join(L)
    if "Recent port calls" not in s or "\nStatus\n" not in s:
        raise ValueError("페이지 구조를 해석하지 못함")
    status = s.split("\nStatus\n")[1].split("\n")[0]
    m = re.search(r"Where is .*? now\?\n(.*?)\nLast AIS", s, re.S)
    where = re.sub(r"\s+", " ", m.group(1)).replace(" .", ".").replace(" ,", ",") if m else ""
    seg = s.split("Recent port calls\n")[-1]
    seg = re.split(r"\nParticulars|\nFull history", seg)[0].split("\n")
    calls = []
    for i in range(1, len(seg) - 1):
        if re.fullmatch(r"[a-z]{2}", seg[i]):
            info = seg[i + 1]
            ts = _ts(info, now)
            in_port = "still in port" in info
            arr = ts[0] if (info.startswith("Arrived") or (len(ts) == 2)) and ts else None
            dep = ts[1] if len(ts) == 2 else None
            calls.append({"port": seg[i - 1], "cc": seg[i], "in_port": in_port, "arr": arr, "dep": dep, "info": info})
    if not calls:
        raise ValueError("최근 입출항 기록을 찾지 못함")
    return {"status": status, "where": where, "calls": calls}


# ---------------------------------------------------------------- 메시지
def hm(t, tz):
    return f"{t.astimezone(tz):%m/%d %H:%M}"


def sched_dt(v, d):
    hh, mm = map(int, v["kst"].split(":"))
    return dt.datetime(d.year, d.month, d.day, hh, mm, tzinfo=KST)


def msg_list(c, d):
    wd = WD[d.weekday()]
    vs = [v for v in c["vessels"] if wd in v["days"]]
    if not vs:
        return None
    lines = [f"[출항 알림] {d.month}/{d.day}({wd}) 출항 {len(vs)}척"]
    lines += [f"- {v['name']} ({v['from']} → {v['to']})" for v in vs]
    lines.append("※ 정기 스케줄 기준이며 실제 운항은 변동될 수 있습니다.")
    return "\n".join(lines)


def state_text(v, o):
    c0 = o["calls"][0]
    if c0["cc"] == "cn" and c0["in_port"]:
        return f"{v['from']} 접안 중(출항 대기)" if o["status"].lower().startswith("moored") else f"{v['from']} 항내 ({o['status']})"
    if c0["cc"] == "kr" and c0["in_port"]:
        return f"한국항({c0['port']}) 접안 중, 중국 출항지로 이동 전"
    if c0["cc"] == "kr":
        return f"한국항({c0['port']}) 출항 후 이동 중 ({o['where']})"
    return f"{o['where'] or o['status']}"


def msg_pre(v, o, sched):
    return (f"🚢 {v['name']} 출항 전 상태 (정기 {sched:%H:%M})\n- 노선: {v['from']} → {v['to']}\n"
            f"- 현재 상태: {state_text(v, o)}\n- 출처: Maritime Optima")


def msg_depart(v, o, dep, sched):
    diff = round((dep - sched).total_seconds() / 60)
    rel = "정시(±30분 이내)" if abs(diff) <= 30 else (f"{diff}분 지연" if diff > 0 else f"{-diff}분 빠름")
    eta = dep + dt.timedelta(hours=v["hours"])
    return (f"🚢 {v['name']} 중국 출항\n- 출항항: {v['from']}\n"
            f"- 출항 시각: {hm(dep, KST)} (중국 {dep.astimezone(CST):%H:%M})\n- 정기 대비: {rel}\n"
            f"- 한국 도착 예상: {hm(eta, KST)} ({v['to']}) (추정치)\n- 출처: Maritime Optima\n"
            "※ AIS 기준 시각이라 공식 운항 시간과 다를 수 있습니다.")


def msg_delay(v, o, now, sched):
    c0 = o["calls"][0]
    pos = f"{c0['port']} ({'중국' if c0['cc'] == 'cn' else '한국' if c0['cc'] == 'kr' else c0['cc']})" if c0["in_port"] else (o["where"] or o["status"])
    hrs = (now - sched).total_seconds() / 3600
    return (f"🚢 {v['name']} 출항 지연 가능성\n- 출항항: {v['from']}\n"
            f"- 정기 출항: {hm(sched, KST)} (중국 {sched.astimezone(CST):%H:%M})\n"
            f"- 현재: 출항 기록 없음 (정기보다 {hrs:.1f}시간 경과)\n- 최근 위치: {pos}\n- 출처: Maritime Optima\n"
            "※ 아직 출항 기록이 확인되지 않았다는 뜻입니다.")


def msg_fail(v, why):
    return f"🚢 {v['name']} 상태 확인 불가\n- 사유: {why}\n- 출처: Maritime Optima (확인되지 않은 정보는 추정하지 않습니다)"


# ---------------------------------------------------------------- 상태/전송
def load_state():
    try:
        with open(STATE, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, ValueError):
        return {"sent": {}, "last_depart": {}}


def save_state(st):
    with open(STATE, "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=1)


def _fg_title():
    """현재 맨 앞 창 제목 (Windows 전용, 아니면 None)"""
    try:
        import ctypes
        u = ctypes.windll.user32
        buf = ctypes.create_unicode_buffer(512)
        u.GetWindowTextW(u.GetForegroundWindow(), buf, 512)
        return buf.value
    except Exception:
        return None


def _activate_kakao(pyautogui):
    """카톡 메인 창을 찾아 복원하고 맨 앞으로. 실패하면 예외 (엉뚱한 곳에 입력하지 않기 위해)"""
    try:
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
    except Exception:
        return  # Windows 가 아니면 확인 생략
    found = []

    @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
    def cb(hwnd, _):
        buf = ctypes.create_unicode_buffer(256)
        u.GetWindowTextW(hwnd, buf, 256)
        if buf.value.strip() == "카카오톡":
            found.append(hwnd)
        return True
    u.EnumWindows(cb, 0)
    if not found:
        raise RuntimeError("카카오톡 창을 찾지 못함 (PC 카톡 실행/로그인 상태 확인)")
    for h in found:
        u.ShowWindow(h, 9)  # SW_RESTORE (최소화/트레이 상태에서 복원)
        pyautogui.press("alt")
        u.SetForegroundWindow(h)
        time.sleep(1.0)
        if (_fg_title() or "").strip() == "카카오톡":
            return
    raise RuntimeError(f"카카오톡 창을 맨 앞으로 가져오지 못함 (현재 맨 앞 창: {_fg_title()!r}). 화면 잠금/다른 창 확인")


def send_kakao(room, msg):
    """카톡 창 활성화 확인 -> 방 검색/열기 -> 방 제목 확인 -> 붙여넣기+Enter.
    창/방이 확인되지 않으면 아무것도 보내지 않고 예외를 낸다."""
    import pyautogui, pyperclip
    _activate_kakao(pyautogui)
    pyautogui.hotkey("ctrl", "k"); time.sleep(1.5)
    pyperclip.copy(room); pyautogui.hotkey("ctrl", "v"); time.sleep(2.5)
    pyautogui.press("down"); time.sleep(0.5)
    pyautogui.press("enter"); time.sleep(2.5)
    t = _fg_title()
    if t is not None and room.strip() not in t:
        pyautogui.press("esc")
        raise RuntimeError(f"채팅방 '{room}' 이(가) 열리지 않음 (현재 맨 앞 창: {t!r}) - 전송하지 않음")
    pyperclip.copy(msg); pyautogui.hotkey("ctrl", "v"); time.sleep(0.8)
    pyautogui.press("enter"); time.sleep(1.2)
    pyautogui.press("esc"); time.sleep(1.0)


class Notifier:
    """같은 key 는 한 번만 전송. dry/test 이면 기록 없이 출력/테스트 방으로만."""

    def __init__(self, c, dry=False, room=None, record=True, sender=None):
        self.c, self.dry, self.room, self.record = c, dry, room or c["room"], record
        self.sender = sender or send_kakao
        self.st = load_state() if record else {"sent": {}, "last_depart": {}}

    def seen(self, key):
        return key in self.st["sent"]

    def send(self, key, msg):
        if self.seen(key):
            return False
        if self.dry:
            print(f"--- DRY RUN → {self.room} [{key}] ---\n{msg}\n")
            self.st["sent"][key] = "dry"
            return True
        try:
            self.sender(self.room, msg)
        except Exception as e:
            report(f"❌ 전송 실패 [{key}]: {e}")
            return False
        report(f"✅ 전송 완료 [{key}] -> {self.room} (대상 채팅방 창 확인 후 전송. 카톡에 실제 도착했는지는 방에서 확인)")
        self.st["sent"][key] = f"{dt.datetime.now(KST):%Y-%m-%d %H:%M}"
        if self.record:
            save_state(self.st)
        return True


# ---------------------------------------------------------------- 점검 로직
def observe(v, now, fetcher):
    try:
        return parse(fetcher(v), now), None
    except Exception as e:
        return None, f"{type(e).__name__}: {e}"


def departed_from_cn(o, sched, now):
    c0 = o["calls"][0]
    if c0["cc"] == "cn" and not c0["in_port"] and c0["dep"]:
        if sched - dt.timedelta(hours=3) <= c0["dep"] <= now + dt.timedelta(minutes=5):
            return c0["dep"]
    return None


def check_scheduled(c, nt, v, sched, now, fetcher):
    """정기 출항 1건 점검. 반환: 알림을 보냈는지"""
    base = f"{sched:%Y-%m-%d}|{v['imo']}"
    if nt.seen(base + "|depart"):
        return
    delay_h = 4 if v.get("volatile") else 2
    o, err = observe(v, now, fetcher)
    if err:
        nt.send(base + "|fail", msg_fail(v, "Maritime Optima 접속 또는 해석 실패"))
        report(f"⚠ {v['name']} 확인 불가: {err}")
        return
    dep = departed_from_cn(o, sched, now)
    if dep:
        if nt.send(base + "|depart", msg_depart(v, o, dep, sched)):
            nt.st["last_depart"][str(v["imo"])] = dep.isoformat()
            if nt.record:
                save_state(nt.st)
        return
    if now >= sched + dt.timedelta(hours=delay_h):
        nt.send(base + "|delay", msg_delay(v, o, now, sched))
    elif sched - dt.timedelta(hours=1) <= now <= sched:
        nt.send(base + "|pre", msg_pre(v, o, sched))


def check_daily(c, nt, v, now, fetcher):
    """평소 하루 1회: 정기 외 출항 감지"""
    o, err = observe(v, now, fetcher)
    if err:
        nt.send(f"{now:%Y-%m-%d}|{v['imo']}|dailyfail", msg_fail(v, "Maritime Optima 접속 또는 해석 실패"))
        report(f"⚠ {v['name']} 확인 불가: {err}")
        return
    c0 = o["calls"][0]
    if c0["cc"] == "cn" and not c0["in_port"] and c0["dep"] and c0["dep"] >= now - dt.timedelta(hours=24):
        key = f"{c0['dep']:%Y-%m-%d %H:%M}|{v['imo']}|depart"
        done = any(k.endswith(f"|{v['imo']}|depart") and k.split("|")[0] in (f"{c0['dep'].astimezone(KST):%Y-%m-%d}", f"{(c0['dep'].astimezone(KST) - dt.timedelta(days=1)):%Y-%m-%d}") for k in nt.st["sent"])
        if not done:
            sched = sched_dt(v, c0["dep"].astimezone(KST).date())
            nt.send(key, msg_depart(v, o, c0["dep"], sched).replace("- 정기 대비:", "- (정기 외/확인 시점 감지) 정기 대비:"))


def tick(c, nt, now, fetcher=fetch):
    """1분 주기로 호출. now 는 KST."""
    today = now.date()
    if now.strftime("%H:%M") == c["list_time"] and now.weekday() != 5:
        m = msg_list(c, today)
        if m:
            nt.send(f"{today}|list", m)
    daily = now.strftime("%H:%M") == c["daily_check_time"]
    if now.minute not in (0, 30) and not daily:
        return
    scheduled = set()
    for v in c["vessels"]:
        for d in (today - dt.timedelta(days=1), today):
            if WD[d.weekday()] not in v["days"]:
                continue
            sched = sched_dt(v, d)
            delay_h = 4 if v.get("volatile") else 2
            if sched - dt.timedelta(hours=2) <= now <= sched + dt.timedelta(hours=delay_h + 3):
                scheduled.add(v["imo"])
                if now.minute in (0, 30):
                    check_scheduled(c, nt, v, sched, now, fetcher)
    if daily:
        for v in c["vessels"]:
            if v["imo"] not in scheduled:
                check_daily(c, nt, v, now, fetcher)


# ---------------------------------------------------------------- 실행
def cmd_status(c):
    now = dt.datetime.now(KST)
    for v in c["vessels"]:
        o, err = observe(v, now, fetch)
        if err:
            print(f"{v['name']:22} 확인 불가 ({err})")
            continue
        c0 = o["calls"][0]
        print(f"{v['name']:22} {o['status']:24} 최근기록: {c0['port']}({c0['cc']}) {c0['info']}")


def main():
    c = cfg()
    a = sys.argv[1:]
    if "--status" in a:
        return cmd_status(c)
    test_room = argv_val("--room")
    nt = Notifier(c, dry="--dry" in a, room=test_room, record=not (test_room or "--dry" in a))
    if "--list" in a:
        d = dt.date.fromisoformat(argv_val("--date")) if argv_val("--date") else dt.datetime.now(KST).date()
        m = msg_list(c, d)
        if not m:
            return report(f"{d} 출항 선박 없음")
        nt.send(f"{d}|list|manual", m)
        return
    if "--check" in a:  # 지금 즉시 전 선박 정기/일일 점검 (테스트용: --dry 권장)
        now = dt.datetime.now(KST)
        for v in c["vessels"]:
            for d in (now.date() - dt.timedelta(days=1), now.date()):
                if WD[d.weekday()] in v["days"]:
                    check_scheduled(c, nt, v, sched_dt(v, d), now, fetch)
        return
    report(f"선박 출항 알림 시작 → {nt.room} (목록 {c['list_time']}, 정기일 30분 점검). 종료: Ctrl+C")
    last = None
    while True:
        now = dt.datetime.now(KST).replace(second=0, microsecond=0)
        if now != last:
            last = now
            try:
                tick(c, nt, now)
            except Exception as e:
                report(f"⚠ 점검 중 오류(계속 실행): {type(e).__name__}: {e}")
        time.sleep(5)


if __name__ == "__main__":
    main()
