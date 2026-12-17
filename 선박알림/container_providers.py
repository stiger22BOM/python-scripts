"""무료 공식 조회 서비스 모듈 (유료 API 사용 금지)

각 조회 함수는 컨테이너 번호를 받아
  {"vessel": 선박명, "status": 상태, "discharged": datetime|None, "gate_out": datetime|None, "source": 출처}
를 돌려주거나, 확인할 수 없으면 None 을 돌려준다. (추측하지 않음)

아직 구현되지 않은 서비스는 None -> 메시지에 '미확인' 으로 표시된다.
"""


import datetime as dt
import html as _html
import http.cookiejar
import re
import urllib.parse
import urllib.request

ICON = "https://scon.icpa.or.kr"
_opener = None


def _get_opener():
    global _opener
    if _opener is None:
        cj = http.cookiejar.CookieJar()
        _opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
        _opener.addheaders = [("User-Agent", "Mozilla/5.0")]
        _opener.open(f"{ICON}/containerInfo/list.do?menuKey=125", timeout=40).read()  # 세션 쿠키
    return _opener


def _cells(tr):
    return [re.sub(r"\s+", " ", _html.unescape(re.sub(r"<[^>]+>", "", x))).strip()
            for x in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", tr, re.S)]


def incheon_icon(cntr, days_back=10):
    """iCON '컨테이너 반출입 결과 정보' (무료 공개 화면, 로그인 불필요)
    컬럼: 번호, 터미널명, 컨테이너 번호, 사이즈 타입, 모선항차, 반출입구분, 적/공, 반출입 일시
    - Gate Out = 반출 + Full 의 일시.  선박명/양하 완료는 이 화면에 없어 None(미확인), 모선항차 코드는 voyage 로 전달
    - 한 번 조회에 40~50초 걸림(사이트 응답 속도)"""
    today = dt.date.today()
    data = urllib.parse.urlencode({
        "currentPageNo": 1, "menuKey": 125, "recordCountPerPage": 10, "searchTermCd": "", "searchIoCd": "",
        "searchCntnrNo": cntr, "searchStartDt": (today - dt.timedelta(days=days_back)).isoformat(),
        "searchEndDt": today.isoformat()}).encode()
    req = urllib.request.Request(f"{ICON}/containerInfo/list.do", data=data,
                                 headers={"Referer": f"{ICON}/containerInfo/list.do?menuKey=125"})
    page = _get_opener().open(req, timeout=120).read().decode("utf-8", "ignore")
    if "컨테이너 반출입 결과 정보" not in page:
        raise ValueError("iCON 응답을 해석하지 못함")
    events = []
    for tb in re.findall(r"<tbody>(.*?)</tbody>", page, re.S):
        for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", tb, re.S):
            c = _cells(tr)
            if len(c) >= 8 and c[2].replace(" ", "").upper() == cntr:
                try:
                    events.append({"term": c[1], "voy": c[4], "io": c[5], "fe": c[6],
                                   "at": dt.datetime.strptime(c[7][:19], "%Y-%m-%d %H:%M:%S")})
                except ValueError:
                    pass
    if not events:
        return None  # 기록 없음 = 미확인(추측하지 않음)
    events.sort(key=lambda e: e["at"])
    out = [e for e in events if e["io"] == "반출" and e["fe"].lower().startswith("f")]
    last = events[-1]
    voy = next((e["voy"] for e in events if e["voy"]), None)
    if out:
        o = out[-1]
        return {"vessel": None, "voyage": voy, "status": f"반출(Gate Out) 완료 - {o['term']}", "discharged": None,
                "gate_out": o["at"], "source": "인천항만공사 iCON"}
    return {"vessel": None, "voyage": voy, "status": f"{last['io']} {last['fe']} - {last['term']} (Gate Out 기록 없음)",
            "discharged": None, "gate_out": None, "source": "인천항만공사 iCON"}


def pnct(cntr):           # 평택 PNCT  https://www.pnct.co.kr/
    return None


def pdpt(cntr):           # 평택 국제여객터미널  https://pdpt.or.kr/
    return None


REGISTRY = {"incheon_icon": incheon_icon, "pnct": pnct, "pdpt": pdpt}
