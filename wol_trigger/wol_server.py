#!/usr/bin/env python3
"""폰에서 누르는 Wake-on-LAN 웹 트리거 (표준 라이브러리만 사용).

NAS 등 사무실의 상시 켜진 기기에서 실행하고, Tailscale로 접속한다.
설정은 환경변수 또는 같은 폴더의 config.json (config.example.json 참고).
"""
import hmac
import json
import os
import socket
import subprocess
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

CFG_FILE = Path(__file__).with_name("config.json")


def load_config():
    cfg = {}
    if CFG_FILE.exists():
        cfg = json.loads(CFG_FILE.read_text(encoding="utf-8"))
    env = os.environ
    cfg["mac"] = env.get("WOL_MAC", cfg.get("mac", ""))
    cfg["pc_ip"] = env.get("WOL_PC_IP", cfg.get("pc_ip", ""))  # 상태 확인용 (선택)
    cfg["broadcast"] = env.get("WOL_BROADCAST", cfg.get("broadcast", "255.255.255.255"))
    cfg["token"] = env.get("WOL_TOKEN", cfg.get("token", ""))
    cfg["bind"] = env.get("WOL_BIND", cfg.get("bind", "0.0.0.0"))
    cfg["port"] = int(env.get("WOL_PORT", cfg.get("port", 8765)))
    cfg["name"] = env.get("WOL_NAME", cfg.get("name", "회사 PC"))
    return cfg


def send_magic_packet(mac: str, broadcast: str):
    raw = bytes.fromhex(mac.replace("-", "").replace(":", ""))
    if len(raw) != 6:
        raise ValueError("MAC 주소 형식이 올바르지 않습니다")
    packet = b"\xff" * 6 + raw * 16
    with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
        s.setsockopt(socket.SOL_SOCKET, socket.SO_BROADCAST, 1)
        for port in (9, 7):
            s.sendto(packet, (broadcast, port))


def is_online(ip: str) -> bool:
    if not ip:
        return False
    try:
        r = subprocess.run(["ping", "-c", "1", "-W", "1", ip],
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=3)
        return r.returncode == 0
    except Exception:
        return False


PAGE = """<!doctype html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{name} 켜기</title>
<style>
body{{font-family:system-ui,sans-serif;background:#111;color:#eee;display:flex;
flex-direction:column;align-items:center;justify-content:center;min-height:100vh;margin:0;gap:18px;padding:16px}}
button{{font-size:1.4rem;padding:22px 40px;border:0;border-radius:16px;background:#2f80ed;color:#fff;width:100%;max-width:340px}}
input{{font-size:1rem;padding:12px;border-radius:10px;border:1px solid #444;background:#222;color:#eee;width:100%;max-width:340px;box-sizing:border-box}}
#st{{font-size:1.1rem}}
</style></head><body>
<h2>{name}</h2><div id="st">상태 확인 중…</div>
<input id="tk" type="password" placeholder="비밀번호(토큰)" autocomplete="current-password">
<button id="b">⚡ 켜기</button><div id="msg"></div>
<script>
const $=id=>document.getElementById(id);
$("tk").value=localStorage.getItem("tk")||"";
async function st(){{try{{const r=await fetch("status");const j=await r.json();
$("st").textContent=j.online===null?"상태 확인 안 함":(j.online?"🟢 켜져 있음":"🔴 꺼져 있음");}}catch(e){{$("st").textContent="상태 확인 실패";}}}}
$("b").onclick=async()=>{{localStorage.setItem("tk",$("tk").value);
const r=await fetch("wake",{{method:"POST",headers:{{"X-Token":$("tk").value}}}});
$("msg").textContent=r.ok?"신호를 보냈습니다. 1~2분 뒤 상태를 확인하세요.":"실패: "+r.status;setTimeout(st,15000);}};
st();setInterval(st,10000);
</script></body></html>"""


def make_handler(cfg):
    class H(BaseHTTPRequestHandler):
        def _send(self, code, body, ctype="text/html; charset=utf-8"):
            data = body.encode("utf-8") if isinstance(body, str) else body
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(data)))
            self.end_headers()
            self.wfile.write(data)

        def do_GET(self):
            if self.path.split("?")[0] == "/status":
                online = is_online(cfg["pc_ip"]) if cfg["pc_ip"] else None
                self._send(200, json.dumps({"online": online}), "application/json")
            else:
                self._send(200, PAGE.format(name=cfg["name"]))

        def do_POST(self):
            if self.path != "/wake":
                return self._send(404, "not found", "text/plain")
            token = self.headers.get("X-Token", "")
            if not hmac.compare_digest(token, cfg["token"]):
                return self._send(403, "forbidden", "text/plain")
            try:
                send_magic_packet(cfg["mac"], cfg["broadcast"])
            except Exception as e:
                return self._send(500, f"error: {e}", "text/plain")
            self._send(200, "sent", "text/plain")

        def log_message(self, fmt, *args):
            sys.stderr.write("%s %s\n" % (self.address_string(), fmt % args))

    return H


def main():
    cfg = load_config()
    if not cfg["mac"] or not cfg["token"] or cfg["token"] == "여기에-긴-랜덤-문자열":
        sys.exit("mac, token 설정이 필요합니다 (config.example.json 참고)")
    if len(sys.argv) > 1 and sys.argv[1] == "send":  # 터미널에서 바로 전송: python wol_server.py send
        send_magic_packet(cfg["mac"], cfg["broadcast"])
        return print("매직 패킷 전송 완료")
    print(f"http://{cfg['bind']}:{cfg['port']}  (대상 {cfg['mac']})")
    ThreadingHTTPServer((cfg["bind"], cfg["port"]), make_handler(cfg)).serve_forever()


if __name__ == "__main__":
    main()
