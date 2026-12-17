"""보명-동신 컨테이너 자동 알림 시스템

엑셀(입항목록) -> 날짜별 M/BL·컨테이너 -> 무료 공식 조회 -> 카톡방 전송

원칙
 - 엑셀은 읽기 전용으로만 연다 (원본 수정/저장 없음. 열려 있어 잠겨 있으면 임시 복사본을 읽음)
 - Navo24 등 유료 API/조회는 사용하지 않는다. 무료 공식 서비스에서 확인 안 되는 값은 '미확인'
 - 컨테이너 번호가 아닌 줄(부두직, FCL, 빈칸 등)은 조회하지 않고 별도 표시
 - 같은 컨테이너는 한 번만 조회하고 관련 M/BL에 같은 결과를 연결

실행
  python container_alert.py --inspect          # 엑셀 첫 줄/헤더 확인 (설정 맞추기용)
  python container_alert.py --dry              # 조회 후 메시지만 출력 (카톡 전송 없음)
  python container_alert.py --send --room 이경원   # 테스트 전송(기록 안 남김)
  python container_alert.py --send             # 설정된 방(room)으로 지금 전송
  python container_alert.py --loop             # 평일 send_time 에 자동 전송 (창 켜 둠)
  옵션: --date 2026-12-18 (조회할 입항일 지정, 없으면 내일)
"""
import datetime as dt
import json
import os
import re
import shutil
import sys
import tempfile
import time

BASE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(BASE, "출력")
STATE = os.path.join(OUT, "container_state.json")
REPORT = os.path.join(OUT, "container_report.log")
KST = dt.timezone(dt.timedelta(hours=9))
WD = "월화수목금토일"
CNTR_RE = re.compile(r"^[A-Z]{4}\d{7}$")
os.makedirs(OUT, exist_ok=True)


def cfg():
    with open(os.path.join(BASE, "container_config.json"), encoding="utf-8") as f:
        return json.load(f)


def report(msg):
    line = f"[{dt.datetime.now(KST):%Y-%m-%d %H:%M:%S}] {msg}"
    print(line)
    with open(REPORT, "a", encoding="utf-8") as f:
        f.write(line + "\n")


def argv_val(name):
    a = sys.argv
    return a[a.index(name) + 1] if name in a and a.index(name) + 1 < len(a) else None


def today_kst():
    v = argv_val("--date")
    return dt.date.fromisoformat(v) if v else dt.datetime.now(KST).date()


# ------------------------------------------------------------------ 엑셀 (읽기 전용)
def open_readonly(path):
    import openpyxl
    try:
        return openpyxl.load_workbook(path, read_only=True, data_only=True), None
    except PermissionError:  # 다른 사람이 열어 둔 경우: 임시 복사본을 읽음 (원본은 건드리지 않음)
        tmp = tempfile.mkdtemp()
        cp = os.path.join(tmp, "copy.xlsx")
        shutil.copy2(path, cp)
        return openpyxl.load_workbook(cp, read_only=True, data_only=True), tmp


def norm(s):
    return re.sub(r"[\s_\-]", "", str(s or "")).upper()


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v or "").strip()
    for fmt in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d", "%y.%m.%d", "%y-%m-%d", "%m/%d", "%m-%d"):
        try:
            d = dt.datetime.strptime(re.sub(r"\(.*?\)|[가-힣]", "", s).strip(), fmt).date()
            return d if d.year > 1900 else d.replace(year=today_kst().year)
        except ValueError:
            continue
    return None


CNTR_FIND = re.compile(r"(?<![A-Z0-9])([A-Z]{4})\s?(\d{7})(?![A-Z0-9])")  # M/BL 안의 같은 패턴 오인 방지


def target_date(c):
    """조회 대상 날짜: --date 지정 > 오늘 + target_offset_days(기본 1=내일). 주말이면 다음 월요일."""
    if argv_val("--date"):
        return dt.date.fromisoformat(argv_val("--date"))
    d = dt.datetime.now(KST).date() + dt.timedelta(days=c.get("target_offset_days", 1))
    while d.weekday() >= 5:
        d += dt.timedelta(days=1)
    return d


def parse_cell(text, c):
    """'JDSNGP1195E1175 / JDSU1640780 / 11건', '동신창고 M/BL / CNTR 9건', 'M/BL / CNTR / 부두직' ..."""
    raw = re.sub(r"\s+", " ", str(text)).strip()
    up = raw.upper()
    m = CNTR_FIND.search(up)
    cntr = (m.group(1) + m.group(2)) if m else None
    head = raw[: m.start()] if m else raw
    tail = raw[m.end():] if m else ""
    head = head.replace("/", " ").strip()
    note_parts, mbl = [], ""
    for tok in head.split():
        if re.search(r"[가-힣]", tok):
            note_parts.append(tok)      # 동신창고 등 앞에 붙은 표기
        else:
            mbl = (mbl + " " + tok).strip()
    cnt = re.search(r"(\d+)\s*건", tail)
    count = int(cnt.group(1)) if cnt else None
    rest = re.sub(r"\d+\s*건", "", tail).replace("/", " ").strip()
    label = next((x for x in c.get("skip_labels", ["부두직", "FCL"]) if x.upper() in raw.upper()), None)
    if rest and not label:
        note_parts.append(rest)         # 업체명 등
    why = ""
    if not cntr:
        why = f"컨테이너 번호 없음({label})" if label else "컨테이너 번호 없음"
    elif label:
        why = label                      # 컨테이너 번호는 있으나 부두직/FCL 표기 -> 조회 제외, 별도 표시
    return {"mbl": mbl, "cntr": cntr if not why else None, "cntr_no": cntr, "count": count,
            "note": " ".join(note_parts), "why": why, "cell": raw}


def read_rows(c):
    """엑셀(읽기 전용) -> 날짜 열 형식: 1행(날짜) 아래 셀들 -> [{date,row,mbl,cntr,...}]"""
    wb, tmp = open_readonly(c["excel_path"])
    try:
        if c["sheet"] not in wb.sheetnames:
            raise ValueError(f"시트 '{c['sheet']}' 없음 (있는 시트: {wb.sheetnames})")
        data = [list(r) for r in wb[c["sheet"]].iter_rows(values_only=True)]
    finally:
        wb.close()
        if tmp:
            shutil.rmtree(tmp, ignore_errors=True)
    hdr_i, dates = None, {}
    for i, r in enumerate(data[: c.get("date_row_search", 15)]):
        found = {j: to_date(x) for j, x in enumerate(r) if isinstance(x, (dt.datetime, dt.date))}
        if len(found) >= 2:
            hdr_i, dates = i, found
            break
    if hdr_i is None:
        raise ValueError("날짜가 가로로 적힌 헤더 줄을 찾지 못함 - --inspect 로 확인")
    rows = []
    for j, d in dates.items():
        for i, r in enumerate(data[hdr_i + 1:], start=hdr_i + 2):
            cell = r[j] if j < len(r) else None
            if cell in (None, "") or not str(cell).strip():
                continue
            p = parse_cell(cell, c)
            p.update({"date": d, "row": i, "cntr_raw": p["cell"]})
            rows.append(p)
    return rows


def plan(rows, target):
    """대상 날짜만 -> {날짜:[행]}, 조회 대상 {컨테이너:[(날짜,mbl)]}, 제외 목록"""
    by_date, targets, excluded = {}, {}, []
    for r in rows:
        if r["date"] != target:
            continue
        by_date.setdefault(r["date"], []).append(r)
        if r["cntr"]:
            targets.setdefault(r["cntr"], []).append((r["date"], r["mbl"]))
        else:
            excluded.append(r)
    return by_date, targets, excluded


# ------------------------------------------------------------------ 컨테이너 조회 (무료 공식 서비스만)
UNKNOWN = "미확인"


class Result(dict):
    """vessel, status, discharged(양하 완료 일시), gate_out(Gate Out 일시), source — 없으면 미확인"""

    @staticmethod
    def empty(why=""):
        return Result(vessel=None, voyage=None, status=None, discharged=None, gate_out=None, source=None, note=why)


def load_providers(c):
    import container_providers as cp  # 사이트별 조회 모듈 (무료 공식 서비스 전용)
    return [cp.REGISTRY[n] for n in c["providers"] if n in cp.REGISTRY]


def lookup_all(targets, c, providers=None):
    """컨테이너 1건당 정확히 1번 조회. 못 찾으면 미확인."""
    try:
        providers = providers if providers is not None else load_providers(c)
    except ImportError:
        providers = []
    def one(cn):
        res = Result.empty("조회 모듈 없음" if not providers else "")
        for p in providers:
            try:
                r = p(cn)
            except Exception as e:
                res["note"] = f"{type(e).__name__}: {e}"
                continue
            if r and any(r.get(k) for k in ("vessel", "voyage", "status", "discharged", "gate_out")):
                return Result(Result.empty(), **r)
        return res

    from concurrent.futures import ThreadPoolExecutor
    keys = list(targets)
    with ThreadPoolExecutor(max_workers=c.get("lookup_workers", 3)) as ex:  # 사이트가 느려(건당 40~50초) 3건씩 동시 조회
        results = dict(zip(keys, ex.map(one, keys)))
    for k, v in results.items():
        if v.get("note"):
            report(f"⚠ {k} 조회 오류: {v['note']}")
    return results


# ------------------------------------------------------------------ 메시지
def fdt(v):
    if isinstance(v, dt.datetime):
        return f"{v:%m/%d %H:%M}"
    return str(v) if v else UNKNOWN


def make_messages(by_date, results, excluded, d0):
    msgs = []
    for d in sorted(by_date):
        lines = [f"[컨테이너 현황] {d.month}/{d.day}({WD[d.weekday()]}) 입항"]
        by_mbl = {}
        for r in by_date[d]:
            by_mbl.setdefault(r["mbl"] or "(M/BL 없음)", []).append(r)
        for mbl, rs in by_mbl.items():
            if not any(r["cntr"] for r in rs):
                continue
            lines.append(f"■ M/BL {mbl}")
            for r in rs:
                if not r["cntr"]:
                    continue  # 컨테이너 번호가 아닌 줄은 아래 '조회 제외 항목'에 별도 표시
                x = results.get(r["cntr"]) or Result.empty()
                extra = " ".join(x for x in (f"{r['count']}건" if r.get("count") else "", f"[{r['note']}]" if r.get("note") else "") if x)
                lines.append(f"  - {r['cntr']} {extra}".rstrip())
                voy = f" (모선항차 {x['voyage']})" if x.get("voyage") else ""
                lines.append(f"    선박명 {x['vessel'] or UNKNOWN}{voy} / 상태 {x['status'] or UNKNOWN}")
                lines.append(f"    양하 완료 {fdt(x['discharged'])} / Gate Out {fdt(x['gate_out'])}")
        lines.append(f"※ 무료 공식 조회 기준, 확인되지 않은 항목은 '{UNKNOWN}'으로 표시")
        msgs.append((f"{d}", "\n".join(lines)))
    return msgs


# ------------------------------------------------------------------ 전송/실행
def send_kakao(room, msg):
    import vessel_alert
    vessel_alert.send_kakao(room, msg)


def load_state():
    try:
        with open(STATE, encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, ValueError):
        return {}


def run(send=False, record=True, room=None, providers=None):
    c = cfg()
    d0 = target_date(c)
    try:
        rows = read_rows(c)
    except (ValueError, OSError) as e:
        report(f"❌ 엑셀 읽기 실패: {e}")
        return False
    by_date, targets, excluded = plan(rows, d0)
    if not by_date:
        report(f"{d0} 입항 자료 없음: 전송하지 않음")
        return False
    n_rows = sum(len(v) for v in by_date.values())
    report(f"읽기 완료: {d0} {n_rows}줄, 조회 대상 컨테이너 {len(targets)}개(중복 제거), 조회 제외 {len(excluded)}줄")
    results = lookup_all(targets, c, providers)
    msgs = make_messages(by_date, results, excluded, d0)
    ex_note = None
    if excluded:
        ex_note = "[조회 제외 항목]\n" + "\n".join(
            f"- {r['date']:%m/%d} M/BL {r['mbl'] or '-'} / {r['cntr_no'] or '컨테이너 번호 없음'} : {r['why']}" + (f" ({r['count']}건)" if r.get("count") else "") for r in excluded)
        msgs.append(("excluded", ex_note))
    if not send:
        for k, m in msgs:
            print(f"--- DRY [{k}] ---\n{m}\n")
        return True
    st = load_state() if record else {}
    room = room or c["room"]
    ok = True
    for k, m in msgs:
        key = f"{d0}|{k}"
        if record and key in st:
            report(f"⏭ 이미 전송됨: {key}")
            continue
        try:
            send_kakao(room, m)
            report(f"✅ 전송 성공 [{key}] -> {room}")
            if record:
                st[key] = f"{dt.datetime.now(KST):%H:%M}"
                json.dump(st, open(STATE, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        except Exception as e:
            ok = False
            report(f"❌ 전송 실패 [{key}]: {e}")
    return ok


def inspect():
    c = cfg()
    wb, tmp = open_readonly(c["excel_path"])
    print("시트:", wb.sheetnames)
    ws = wb[c["sheet"]]
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        print(i + 1, [x for x in r][:12])
        if i >= 12:
            break
    wb.close()
    if tmp:
        shutil.rmtree(tmp, ignore_errors=True)


def main():
    a = sys.argv[1:]
    if "--inspect" in a:
        return inspect()
    room = argv_val("--room")
    if "--loop" in a:
        c = cfg()
        report(f"컨테이너 알림 시작: 평일 {c['send_time']} 전송. 종료: Ctrl+C")
        last = None
        while True:
            now = dt.datetime.now(KST).replace(second=0, microsecond=0)
            if now != last and now.weekday() < 5 and now.strftime("%H:%M") == c["send_time"]:
                last = now
                try:
                    run(send=True)
                except Exception as e:
                    report(f"⚠ 오류(계속 실행): {type(e).__name__}: {e}")
            time.sleep(5)
    run(send="--send" in a, record=not room, room=room)


if __name__ == "__main__":
    main()
