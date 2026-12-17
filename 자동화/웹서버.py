# 마장 재고 현황 사이트 서버 (http://127.0.0.1:8000)
#  - <루트>\웹 의 index.html, login.html, data.json 만 제공 (다른 파일·폴더 목록은 제공 안 함)
#  - 외부(Cloudflare Tunnel 경유) 접속은 직원 로그인 필요 (직원번호 + 비밀번호)
#    직원 목록: 이 폴더의 직원.txt (직원번호 비밀번호 이름 부서 직급). 바꾸면 바로 적용됨
#    로그인은 30일 유지 (세션.json). 직원.txt 에서 빼면 그 직원은 바로 접속 불가
#  - 이 PC에서 직접 http://localhost:8000 으로 여는 경우는 로그인 없이 열림 (알림은 그 기기에만 저장)
#  - 재고 알림 설정은 직원별로 알림설정\<직원번호>.json 에 저장 (PC·휴대폰 같이 씀)
import hashlib
import hmac
import json
import os
import re
import secrets
import sys
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

# 경로는 이 파일 위치 기준: <루트>\자동화\웹서버.py, <루트>\웹\
HERE = os.path.dirname(os.path.abspath(__file__))
WEB_DIR = os.path.join(os.path.dirname(HERE), "웹")
STAFF_FILE = os.path.join(HERE, "직원.txt")
SESSION_FILE = os.path.join(HERE, "세션.json")
ALERT_DIR = os.path.join(HERE, "알림설정")
ID_RE = re.compile(r"[A-Za-z0-9_-]{1,32}")
TUNNEL_FILE = os.path.join(HERE, "외부주소.txt")
HTML = "text/html; charset=utf-8"
FILES = {  # 로그인해야 받을 수 있는 파일
    "/": ("index.html", HTML),
    "/index.html": ("index.html", HTML),
    "/data.json": ("data.json", "application/json; charset=utf-8"),
}
COOKIE = "mj_sess"
SESSION_DAYS = 30
MAX_BODY = 256 * 1024

# 비밀번호 맞추기 시도 막기: 접속 주소별 10분에 10번, 직원번호별 10분에 5번 틀리면 10분 차단
FAIL_WINDOW = 600
FAIL_IP_MAX = 10
FAIL_ID_MAX = 5

lock = threading.Lock()
fails = {}       # 키 → [실패 시각...]
sessions = {}    # sha256(토큰) → {"id": 직원번호, "exp": 만료 시각}
staff_cache = {"mtime": None, "data": {}}


def load_staff():
    """직원.txt → {직원번호: {id, pw, name, dept, rank}} (파일이 바뀌면 다시 읽음)"""
    try:
        mtime = os.path.getmtime(STAFF_FILE)
    except OSError:
        return {}
    if staff_cache["mtime"] == mtime:
        return staff_cache["data"]
    data = {}
    with open(STAFF_FILE, encoding="utf-8-sig") as f:
        for line in f:
            line = line.strip()
            if not line or line.startswith("#"):
                continue
            p = line.split()
            if len(p) < 2 or not ID_RE.fullmatch(p[0]):
                continue  # 머리글 줄 등 (아이디는 영문·숫자만, 알림설정 파일 이름으로도 쓰임)
            uid = p[0].lower()
            data[uid] = {"id": uid, "pw": p[1], "name": p[2] if len(p) > 2 else "",
                          "dept": p[3] if len(p) > 3 else "", "rank": p[4] if len(p) > 4 else ""}
    staff_cache.update(mtime=mtime, data=data)
    return data


def norm_pw(p):
    """숫자 비밀번호는 앞자리 0을 채워 4자리로 (943 과 0943 을 같게)"""
    return p.zfill(4) if p.isdigit() else p


def hash_token(t):
    return hashlib.sha256(t.encode("utf-8")).hexdigest()


def load_sessions():
    try:
        with open(SESSION_FILE, encoding="utf-8") as f:
            d = json.load(f)
        now = time.time()
        sessions.update({k: v for k, v in d.items() if v.get("exp", 0) > now})
    except (OSError, ValueError):
        pass


def save_sessions():
    tmp = SESSION_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(sessions, f)
    os.replace(tmp, SESSION_FILE)


def too_many(key):
    now = time.time()
    lst = [t for t in fails.get(key, []) if now - t < FAIL_WINDOW]
    fails[key] = lst
    return lst


class Handler(BaseHTTPRequestHandler):
    server_version = "majang"
    sys_version = ""

    # ---------- 공통 ----------
    def is_local_direct(self):
        # Cloudflare Tunnel 경유 요청은 cloudflared가 같은 PC에서 보내므로
        # Cf-Connecting-IP 헤더 유무로 외부 접속을 구분한다.
        return self.client_address[0] in ("127.0.0.1", "::1") and not self.headers.get("Cf-Connecting-IP")

    def client_ip(self):
        return self.headers.get("Cf-Connecting-IP") or self.client_address[0]

    def is_https(self):
        return bool(self.headers.get("Cf-Connecting-IP")) or self.headers.get("X-Forwarded-Proto", "") == "https"

    def send_common(self, code, ctype=None, length=0, extra=()):
        self.send_response(code)
        if ctype:
            self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(length))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("Referrer-Policy", "no-referrer")
        for k, v in extra:
            self.send_header(k, v)
        self.end_headers()

    def reply(self, code, body=b"", ctype="text/plain; charset=utf-8", extra=(), head=False):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_common(code, ctype, len(body), extra)
        if not head:
            self.wfile.write(body)

    def reply_json(self, code, obj, extra=()):
        self.reply(code, json.dumps(obj, ensure_ascii=False), "application/json; charset=utf-8", extra)

    def cookie_token(self):
        for part in self.headers.get("Cookie", "").split(";"):
            k, _, v = part.strip().partition("=")
            if k == COOKIE and v:
                return v
        return None

    def current_user(self):
        """로그인한 직원 (없으면 None)"""
        t = self.cookie_token()
        if not t:
            return None
        h = hash_token(t)
        with lock:
            s = sessions.get(h)
            if not s or s["exp"] < time.time():
                return None
        return load_staff().get(s["id"])

    def allowed(self):
        return self.is_local_direct() or self.current_user() is not None

    def read_json(self):
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_BODY:
            raise ValueError("too large")
        return json.loads(self.rfile.read(n).decode("utf-8") or "null")

    def csrf_ok(self):
        # 다른 사이트에서 보낸 요청 막기: 이 사이트의 fetch 만 붙이는 머리글
        return self.headers.get("X-Requested-With") == "fetch"

    def send_file(self, name, ctype, head=False):
        try:
            with open(os.path.join(WEB_DIR, name), "rb") as f:
                body = f.read()
        except OSError:
            self.reply(503, "unavailable", head=head)
            return
        self.reply(200, body, ctype, head=head)

    # ---------- GET ----------
    def do_GET(self, head=False):
        path = self.path.split("?", 1)[0]
        if path in ("/login", "/login.html"):
            if self.current_user():
                self.reply(302, extra=[("Location", "./")], head=head)
            else:
                self.send_file("login.html", HTML, head)
            return
        if path == "/api/me":
            u = self.current_user()
            me = {k: u[k] for k in ("id", "name", "dept", "rank")} if u else None
            if not u and not self.is_local_direct():
                self.reply_json(401, {"user": None})
            else:
                self.reply_json(200, {"user": me, "local": self.is_local_direct()})
            return
        if path == "/api/alerts":
            u = self.current_user()
            if not u:
                self.reply_json(401, {"error": "login"})
                return
            try:
                with open(os.path.join(ALERT_DIR, u["id"] + ".json"), encoding="utf-8") as f:
                    rules = json.load(f)
            except (OSError, ValueError):
                rules = []
            self.reply_json(200, {"rules": rules})
            return
        if path == "/local/tunnel" and self.is_local_direct():
            # 이 PC에서 직접 열었을 때만: 현재 외부 주소 알려주기
            try:
                with open(TUNNEL_FILE, encoding="utf-8-sig") as f:
                    body = f.read().strip()
            except OSError:
                body = ""
            self.reply(200, body, head=head)
            return
        if path not in FILES:
            self.reply(404, "not found", head=head)
            return
        if not self.allowed():
            if path in ("/", "/index.html"):
                self.reply(302, extra=[("Location", "login")], head=head)
            else:
                self.reply_json(401, {"error": "login"})
            return
        self.send_file(*FILES[path], head=head)

    def do_HEAD(self):
        self.do_GET(head=True)

    # ---------- POST / PUT ----------
    def do_POST(self):
        path = self.path.split("?", 1)[0]
        if not self.csrf_ok():
            self.reply_json(403, {"error": "bad request"})
            return
        if path == "/api/login":
            self.login()
        elif path == "/api/logout":
            t = self.cookie_token()
            if t:
                with lock:
                    if sessions.pop(hash_token(t), None):
                        save_sessions()
            self.reply_json(200, {"ok": True}, [("Set-Cookie", self.cookie("", 0))])
        else:
            self.reply_json(404, {"error": "not found"})

    def do_PUT(self):
        path = self.path.split("?", 1)[0]
        if not self.csrf_ok():
            self.reply_json(403, {"error": "bad request"})
            return
        if path != "/api/alerts":
            self.reply_json(404, {"error": "not found"})
            return
        u = self.current_user()
        if not u:
            self.reply_json(401, {"error": "login"})
            return
        try:
            rules = clean_rules(self.read_json())
        except (ValueError, TypeError):
            self.reply_json(400, {"error": "형식이 맞지 않습니다"})
            return
        os.makedirs(ALERT_DIR, exist_ok=True)
        p = os.path.join(ALERT_DIR, u["id"] + ".json")
        with lock:
            with open(p + ".tmp", "w", encoding="utf-8") as f:
                json.dump(rules, f, ensure_ascii=False)
            os.replace(p + ".tmp", p)
        self.reply_json(200, {"ok": True, "count": len(rules)})

    def cookie(self, value, max_age):
        c = f"{COOKIE}={value}; Path=/; HttpOnly; SameSite=Lax; Max-Age={max_age}"
        return c + ("; Secure" if self.is_https() else "")

    def login(self):
        ip = "ip:" + self.client_ip()
        try:
            body = self.read_json() or {}
            uid = str(body.get("id", "")).strip().lower()
            pw = str(body.get("pw", "")).strip()
        except (ValueError, TypeError, AttributeError):
            self.reply_json(400, {"error": "형식이 맞지 않습니다"})
            return
        with lock:
            if len(too_many(ip)) >= FAIL_IP_MAX or len(too_many("id:" + uid)) >= FAIL_ID_MAX:
                self.reply_json(429, {"error": "여러 번 틀려서 10분 동안 로그인할 수 없습니다. 잠시 뒤 다시 해 주세요."})
                return
        u = load_staff().get(uid)
        ok = bool(u) and hmac.compare_digest(norm_pw(pw).encode("utf-8"), norm_pw(u["pw"]).encode("utf-8"))
        if not ok:
            with lock:
                now = time.time()
                fails.setdefault(ip, []).append(now)
                fails.setdefault("id:" + uid, []).append(now)
            self.reply_json(401, {"error": "직원번호 또는 비밀번호가 맞지 않습니다."})
            return
        token = secrets.token_urlsafe(32)
        with lock:
            fails.pop("id:" + uid, None)
            now = time.time()
            for k in [k for k, v in sessions.items() if v["exp"] < now]:
                del sessions[k]
            sessions[hash_token(token)] = {"id": uid, "exp": now + SESSION_DAYS * 86400}
            save_sessions()
        self.reply_json(200, {"ok": True, "name": u["name"]},
                        [("Set-Cookie", self.cookie(token, SESSION_DAYS * 86400))])

    def log_message(self, fmt, *args):
        pass  # 매분 요청 로그는 남기지 않음


RULE_TYPES = {"row", "group", "kw"}


def clean_rules(rules):
    """알림 설정 검사: 정해진 칸만 남김"""
    if not isinstance(rules, list) or len(rules) > 500:
        raise ValueError("bad rules")
    out = []
    for r in rules:
        if not isinstance(r, dict) or r.get("type") not in RULE_TYPES:
            raise ValueError("bad rule")
        limit = r.get("limit")
        if not isinstance(limit, (int, float)) or isinstance(limit, bool) or limit < 0:
            raise ValueError("bad limit")
        out.append({
            "id": re.sub(r"[^0-9a-z]", "", str(r.get("id", "")))[:20] or secrets.token_hex(4),
            "type": r["type"],
            "target": str(r.get("target", ""))[:500],
            "unit": "kg" if r.get("unit") == "kg" else "box",
            "limit": limit,
            "label": str(r.get("label", ""))[:200],
            "sub": str(r.get("sub", ""))[:500],
        })
    return out


if __name__ == "__main__":
    port = int(sys.argv[1]) if len(sys.argv) > 1 else 8000
    load_sessions()
    ThreadingHTTPServer(("127.0.0.1", port), Handler).serve_forever()
