# -*- coding: utf-8 -*-
"""North 6 Menu & Admin Server.

Provides:
- Static file serving for the QR Menu (index.html), Admin Panel (admin.html), assets, and fonts.
- Persistent JSON menu storage (data/menu.json).
- Password-protected admin authentication with 2-Step Verification (OTP + TOTP) and IP rate limiting.
"""

import base64
import hashlib
import hmac
import json
import mimetypes
import os
import secrets
import struct
import time
from http import cookies
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import urlparse

ROOT = Path(__file__).resolve().parent
DATA_DIR = ROOT / "data"
MENU_FILE = DATA_DIR / "menu.json"
AUTH_FILE = DATA_DIR / "auth.json"

SESSION_TTL = 4 * 3600  # 4 hours
CHALLENGE_TTL = 300     # 5 minutes
RATE_LIMIT_MAX = 5      # max failed attempts
RATE_LIMIT_WINDOW = 900 # 15 minutes


# --- Rate Limiter (sliding window per IP + bucket) ---
class RateLimiter:
    def __init__(self, max_attempts=RATE_LIMIT_MAX, window_sec=RATE_LIMIT_WINDOW):
        self.max_attempts = max_attempts
        self.window_sec = window_sec
        self.attempts = {}  # (ip, bucket) -> [timestamps]

    def _prune(self, key, now):
        recent = [t for t in self.attempts.get(key, []) if now - t < self.window_sec]
        if recent:
            self.attempts[key] = recent
        else:
            self.attempts.pop(key, None)
        return recent

    def is_limited(self, ip, bucket):
        now = time.time()
        recent = self._prune((ip, bucket), now)
        if len(recent) >= self.max_attempts:
            retry_after = int(self.window_sec - (now - recent[0])) + 1
            return True, max(retry_after, 1)
        return False, 0

    def record_failure(self, ip, bucket):
        now = time.time()
        key = (ip, bucket)
        recent = self._prune(key, now)
        recent.append(now)
        self.attempts[key] = recent
        return max(0, self.max_attempts - len(recent))

    def reset(self, ip, bucket):
        self.attempts.pop((ip, bucket), None)


LIMITER = RateLimiter()
CHALLENGES = {}  # challenge_token -> { "otp": str, "expires": float, "ip": str }
SESSIONS = {}    # session_token -> { "user": str, "expires": float }


def hash_password(password: str, salt: bytes | None = None) -> tuple[str, str]:
    if salt is None:
        salt = secrets.token_bytes(16)
    dk = hashlib.scrypt(password.encode("utf-8"), salt=salt, n=16384, r=8, p=1, dklen=32)
    return base64.b64encode(salt).decode("ascii"), base64.b64encode(dk).decode("ascii")


def verify_password(password: str, salt_b64: str, hash_b64: str) -> bool:
    salt = base64.b64decode(salt_b64.encode("ascii"))
    expected = base64.b64decode(hash_b64.encode("ascii"))
    actual = hashlib.scrypt(password.encode("utf-8"), salt=salt, n=16384, r=8, p=1, dklen=32)
    return hmac.compare_digest(actual, expected)


def generate_totp_secret() -> str:
    return base64.b32encode(secrets.token_bytes(20)).decode("ascii").rstrip("=")


def verify_totp(secret_b32: str, code: str, window: int = 1) -> bool:
    if not code or not code.isdigit() or len(code) != 6:
        return False
    padded = secret_b32 + "=" * ((8 - len(secret_b32) % 8) % 8)
    key = base64.b32decode(padded, casefold=True)
    counter = int(time.time() // 30)
    for offset in range(-window, window + 1):
        msg = struct.pack(">Q", counter + offset)
        digest = hmac.new(key, msg, hashlib.sha1).digest()
        pos = digest[-1] & 0x0F
        trunc = struct.unpack(">I", digest[pos:pos + 4])[0] & 0x7FFFFFFF
        if f"{trunc % 1000000:06d}" == code:
            return True
    return False


def ensure_auth_file():
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    if AUTH_FILE.exists():
        return json.loads(AUTH_FILE.read_text(encoding="utf-8"))
    salt_b64, hash_b64 = hash_password("North6@Admin2026")
    data = {
        "username": "admin",
        "password_salt": salt_b64,
        "password_hash": hash_b64,
        "totp_secret": generate_totp_secret(),
        "totp_enabled": False,
        "session_secret": secrets.token_hex(32),
    }
    AUTH_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")
    return data


def save_auth_file(data):
    AUTH_FILE.write_text(json.dumps(data, indent=2), encoding="utf-8")


def sign_session(token: str, secret: str) -> str:
    sig = hmac.new(secret.encode("utf-8"), token.encode("utf-8"), hashlib.sha256).hexdigest()
    return f"{token}.{sig}"


def verify_session_cookie(cookie_header: str | None, secret: str) -> str | None:
    if not cookie_header:
        return None
    c = cookies.SimpleCookie()
    try:
        c.load(cookie_header)
    except Exception:
        return None
    morsel = c.get("north6_admin")
    if not morsel or "." not in morsel.value:
        return None
    token, sig = morsel.value.rsplit(".", 1)
    expected = hmac.new(secret.encode("utf-8"), token.encode("utf-8"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(sig, expected):
        return None
    sess = SESSIONS.get(token)
    if not sess or sess["expires"] < time.time():
        SESSIONS.pop(token, None)
        return None
    return token


class North6Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(ROOT), **kwargs)

    def log_message(self, format, *args):
        # Keep console output clean so 2FA codes stand out clearly
        pass

    def _client_ip(self) -> str:
        fwd = self.headers.get("X-Forwarded-For")
        if fwd:
            return fwd.split(",")[0].strip()
        return self.client_address[0]

    def _read_json(self):
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0 or length > 2_000_000:
            return None
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def _send_json(self, status: int, payload: dict, extra_headers: dict | None = None):
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _require_admin(self) -> tuple[bool, dict]:
        auth = ensure_auth_file()
        token = verify_session_cookie(self.headers.get("Cookie"), auth["session_secret"])
        if not token:
            self._send_json(401, {"error": "Unauthorized. Please log in."})
            return False, auth
        return True, auth

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/api/menu":
            if not MENU_FILE.exists():
                self._send_json(404, {"error": "Menu data not found"})
                return
            data = json.loads(MENU_FILE.read_text(encoding="utf-8"))
            self._send_json(200, data)
            return

        if path == "/api/admin/status":
            auth = ensure_auth_file()
            token = verify_session_cookie(self.headers.get("Cookie"), auth["session_secret"])
            self._send_json(200, {
                "authenticated": bool(token),
                "username": auth["username"] if token else None,
                "totpEnabled": bool(auth.get("totp_enabled")),
            })
            return

        if path == "/api/admin/totp-setup":
            ok, auth = self._require_admin()
            if not ok:
                return
            secret = auth["totp_secret"]
            uri = f"otpauth://totp/North6:admin?secret={secret}&issuer=North6%20Menu"
            self._send_json(200, {
                "secret": secret,
                "otpauthUri": uri,
                "totpEnabled": bool(auth.get("totp_enabled")),
            })
            return

        # Block direct access to data/ folder
        if path.startswith("/data/"):
            self.send_error(403, "Forbidden")
            return

        super().do_GET()

    def do_POST(self):
        parsed = urlparse(self.path)
        path = parsed.path
        ip = self._client_ip()

        if path == "/api/admin/login":
            limited, retry = LIMITER.is_limited(ip, "login")
            if limited:
                self._send_json(429, {
                    "error": f"Too many login attempts. Locked for {retry} seconds.",
                    "retryAfter": retry,
                })
                return

            body = self._read_json() or {}
            username = str(body.get("username", "")).strip()
            password = str(body.get("password", ""))
            auth = ensure_auth_file()

            if username != auth["username"] or not verify_password(password, auth["password_salt"], auth["password_hash"]):
                rem = LIMITER.record_failure(ip, "login")
                self._send_json(401, {
                    "error": f"Invalid credentials. {rem} attempt(s) remaining before lockout.",
                    "remaining": rem,
                })
                return

            LIMITER.reset(ip, "login")
            otp = f"{secrets.randbelow(1_000_000):06d}"
            challenge_token = secrets.token_urlsafe(24)
            CHALLENGES[challenge_token] = {
                "otp": otp,
                "expires": time.time() + CHALLENGE_TTL,
                "ip": ip,
            }
            print(f"\n[NORTH 6 ADMIN 2FA] One-Time Verification Code for {ip}: {otp} (valid 5 mins)\n", flush=True)

            self._send_json(200, {
                "step": "2fa_required",
                "challengeToken": challenge_token,
                "totpEnabled": bool(auth.get("totp_enabled")),
                "message": "Enter the 6-digit verification code from the server console or your Authenticator app.",
            })
            return

        if path == "/api/admin/verify-2fa":
            limited, retry = LIMITER.is_limited(ip, "2fa")
            if limited:
                self._send_json(429, {
                    "error": f"Too many 2FA attempts. Locked for {retry} seconds.",
                    "retryAfter": retry,
                })
                return

            body = self._read_json() or {}
            challenge_token = str(body.get("challengeToken", ""))
            code = str(body.get("code", "")).strip()
            ch = CHALLENGES.get(challenge_token)

            if not ch or ch["expires"] < time.time():
                CHALLENGES.pop(challenge_token, None)
                self._send_json(401, {"error": "Verification session expired. Please log in again."})
                return

            auth = ensure_auth_file()
            otp_match = hmac.compare_digest(code, ch["otp"])
            totp_match = verify_totp(auth["totp_secret"], code)

            if not (otp_match or totp_match):
                rem = LIMITER.record_failure(ip, "2fa")
                self._send_json(401, {
                    "error": f"Invalid 2-step code. {rem} attempt(s) remaining.",
                    "remaining": rem,
                })
                return

            LIMITER.reset(ip, "2fa")
            CHALLENGES.pop(challenge_token, None)

            sess_token = secrets.token_urlsafe(32)
            SESSIONS[sess_token] = {"user": auth["username"], "expires": time.time() + SESSION_TTL}
            signed = sign_session(sess_token, auth["session_secret"])
            cookie_val = f"north6_admin={signed}; HttpOnly; SameSite=Strict; Path=/; Max-Age={SESSION_TTL}"

            self._send_json(200, {"authenticated": True}, {"Set-Cookie": cookie_val})
            return

        if path == "/api/admin/logout":
            auth = ensure_auth_file()
            token = verify_session_cookie(self.headers.get("Cookie"), auth["session_secret"])
            if token:
                SESSIONS.pop(token, None)
            self._send_json(
                200,
                {"authenticated": False},
                {"Set-Cookie": "north6_admin=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0"},
            )
            return

        if path == "/api/admin/enable-totp":
            ok, auth = self._require_admin()
            if not ok:
                return
            body = self._read_json() or {}
            code = str(body.get("code", "")).strip()
            if not verify_totp(auth["totp_secret"], code):
                self._send_json(400, {"error": "Code did not match your Authenticator app."})
                return
            auth["totp_enabled"] = True
            save_auth_file(auth)
            self._send_json(200, {"totpEnabled": True})
            return

        if path == "/api/admin/change-password":
            ok, auth = self._require_admin()
            if not ok:
                return
            body = self._read_json() or {}
            current_pw = str(body.get("currentPassword", ""))
            new_pw = str(body.get("newPassword", ""))
            if not verify_password(current_pw, auth["password_salt"], auth["password_hash"]):
                self._send_json(400, {"error": "Current password is incorrect."})
                return
            if len(new_pw) < 8:
                self._send_json(400, {"error": "New password must be at least 8 characters."})
                return
            salt_b64, hash_b64 = hash_password(new_pw)
            auth["password_salt"] = salt_b64
            auth["password_hash"] = hash_b64
            save_auth_file(auth)
            self._send_json(200, {"ok": True})
            return

        if path == "/api/admin/menu":
            ok, _ = self._require_admin()
            if not ok:
                return
            body = self._read_json()
            if not isinstance(body, dict) or "cuisines" not in body:
                self._send_json(400, {"error": "Invalid menu payload."})
                return
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            MENU_FILE.write_text(json.dumps(body, indent=2, ensure_ascii=False), encoding="utf-8")
            self._send_json(200, {"ok": True})
            return

        self.send_error(404, "Not Found")


class HighConcurrencyServer(ThreadingHTTPServer):
    request_queue_size = 512
    allow_reuse_address = True


def run(port: int = 8000):
    ensure_auth_file()
    mimetypes.add_type("font/ttf", ".ttf")
    server = HighConcurrencyServer(("0.0.0.0", port), North6Handler)
    print(f"North 6 Menu & Admin Server running at http://localhost:{port}", flush=True)
    server.serve_forever()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    run(port)
