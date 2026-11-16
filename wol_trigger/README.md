# 폰에서 회사 PC 켜기 (Wake-on-LAN + Tailscale)

구성: 폰 → (Tailscale) → NAS의 웹 서버 → 매직 패킷 → 회사 PC

## 1. PC 쪽 (한 번만)
BIOS(PRIME A320M-K): Advanced → APM → Power On By PCI-E = Enabled, ErP Ready = Disabled.
Windows: Realtek 어댑터 속성에서 Wake on Magic Packet 사용, 빠른 시작 끄기.

## 2. NAS에 서버 올리기
`wol_server.py`는 Python 3만 있으면 됩니다(외부 패키지 없음).
1. `config.example.json`을 `config.json`으로 복사하고 수정
   - `broadcast`: 사내망 브로드캐스트 주소(보통 `192.168.x.255`)
   - `token`: 긴 랜덤 문자열 (`python3 -c "import secrets;print(secrets.token_urlsafe(24))"`)
   - `pc_ip`: PC의 고정 IP(상태 표시용, 선택). 공유기에서 DHCP 고정 권장
2. 실행: `python3 wol_server.py` (먼저 `python3 wol_server.py send`로 직접 테스트 가능)
3. 상시 실행
   - Synology: 제어판 → 작업 스케줄러 → 부팅 시 사용자 정의 스크립트
   - QNAP: autorun.sh 또는 Container Station
   - Docker를 쓸 경우 반드시 `--network host` (브로드캐스트가 나가야 함):
     `docker run -d --restart=always --network host -v $PWD:/app -w /app python:3-alpine python wol_server.py`

## 3. Tailscale
NAS와 폰에 Tailscale 설치 후 같은 계정으로 로그인. 폰 브라우저에서
`http://<NAS의-Tailscale-IP>:8765` 접속 → 토큰 입력 → ⚡ 켜기.
홈 화면에 추가해 두면 앱처럼 쓸 수 있습니다. 포트포워딩은 하지 마세요(Tailscale만 사용).

## 보안
토큰은 필수이고 `config.json`은 git에서 제외됩니다. 공유기에서 이 포트를 외부로 열지 마세요.
