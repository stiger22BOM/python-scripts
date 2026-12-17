"""무료 공식 조회 서비스 모듈 (유료 API 사용 금지)

각 조회 함수는 컨테이너 번호를 받아
  {"vessel": 선박명, "status": 상태, "discharged": datetime|None, "gate_out": datetime|None, "source": 출처}
를 돌려주거나, 확인할 수 없으면 None 을 돌려준다. (추측하지 않음)

아직 구현되지 않은 서비스는 None -> 메시지에 '미확인' 으로 표시된다.
"""


def incheon_icon(cntr):   # 인천항만공사 iCON  https://scon.icpa.or.kr/
    return None


def pnct(cntr):           # 평택 PNCT  https://www.pnct.co.kr/
    return None


def pdpt(cntr):           # 평택 국제여객터미널  https://pdpt.or.kr/
    return None


REGISTRY = {"incheon_icon": incheon_icon, "pnct": pnct, "pdpt": pdpt}
