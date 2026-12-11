# 마장 재고 현황 사이트 서버 (http://127.0.0.1:8000)
#  - <루트>\웹 의 index.html, data.json 만 제공 (다른 파일·폴더 목록은 제공 안 함)
#  - 외부(Cloudflare Tunnel 경유) 접속은 공용 비밀번호(HTTP 기본 인증) 필요
#    비밀번호 파일: 이 폴더의 웹서버_비밀번호.txt (첫 줄). 바꾸면 바로 적용됨
#  - 이 PC에서 직접 http://localhost:8000 으로 여는 경우는 비밀번호 없이 열림
import base64
import hmac
import os
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

# 경로는 이 파일 위치 기준: <루트>\자동화\웹서버.py, <루트>\웹\
HERE = os.path.dirname(os.path.abspath(__file__))
WEB_DIR = os.path.join(os.path.dirname(HERE), "웹")
PW_FILE = os.path.join(HERE, "웹서버_비밀번호.txt")
TUNNEL_FILE = os.path.join(HERE, "외부주소.txt")
FILES = {
    "/": ("index.html", "text/html; charset=utf-8"),
    "/index.html": ("index.html", "text/html; charset=utf-8"),
    "/data.json": ("data.json", "application/json; charset=utf-8"),
}
USER = "majang"


def read_password():
    try:
        with open(PW_FILE, encoding="utf-8-sig") as f:
            return f.readline().strip()
    except OSError:
        return ""


class Handler(BaseHTTPRequestHandler):
    server_version = "majang"
    sys_version = ""

    def is_local_direct(self):
        # Cloudflare Tunnel 경유 요청은 cloudflared가 같은 PC에서 보내므로
        # Cf-Connecting-IP 헤더 유무로 외부 접속을 구분한다.
        return self.client_address[0] in ("127.0.0.1", "::1") and not self.headers.get("Cf-Connecting-IP")

    def authorized(self):
        if self.is_local_direct():
            return True
        pw = read_password()
        if not pw:
            return False  # 비밀번호 파일이 없으면 외부 접속 차단
        h = self.headers.get("Authorization", "")
        if not h.startswith("Basic "):
            return False
        try:
            user, _, given = base64.b64decode(h[6:]).decode("utf-8").partition(":")
        except Exception:
            return False
        return hmac.compare_digest(given.encode("utf-8"), pw.encode("utf-8"))

    def send_common(self, code, ctype=None, length=0):
        self.send_response(code)
        if ctype:
            self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(length))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")

    def do_GET(self, head=False):
        if not self.authorized():
            body = "비밀번호가 필요합니다.".encode("utf-8")
            self.send_common(401, "text/plain; charset=utf-8", len(body))
            self.send_header("WWW-Authenticate", 'Basic realm="majang", charset="UTF-8"')
            self.end_headers()
            if not head:
                self.wfile.write(body)
            return
        path = self.path.split("?", 1)[0]
        if path == "/local/tunnel" and self.is_local_direct():
            # 이 PC에서 직접 열었을 때만: 현재 외부 주소 알려주기
            try:
                with open(TUNNEL_FILE, encoding="utf-8-sig") as f:
                    body = f.read().strip().encode("utf-8")
            except OSError:
                body = b""
            self.send_common(200, "text/plain; charset=utf-8", len(body))
            self.end_headers()
            if not head:
                self.wfile.write(body)
            return
        if path not in FILES:
            self.send_common(404, "text/plain; charset=utf-8", 9)
            self.end_headers()
            if not head:
                self.wfile.write(b"not found")
            return
        name, ctype = FILES[path]
        try:
            with open(os.path.join(WEB_DIR, name), "rb") as f:
                body = f.read()
        except OSError:
            self.send_common(503, "text/plain; charset=utf-8", 11)
            self.end_headers()
            if not head:
                self.wfile.write(b"unavailable")
            return
        self.send_common(200, ctype, len(body))
        self.end_headers()
        if not head:
            self.wfile.write(body)

    def do_HEAD(self):
        self.do_GET(head=True)

    def log_message(self, fmt, *args):
        pass  # 매분 요청 로그는 남기지 않음


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
    ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()
