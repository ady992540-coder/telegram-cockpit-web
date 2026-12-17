"""
================================================================
  TELEGRAM COCKPIT WEB 24/7 — phục vụ dashboard tài khoản Telegram
================================================================

CÁCH CHẠY TRÊN LOCAL:
    python telegram_cockpit_web.py --port 8080
    Mở http://127.0.0.1:8080/

CÁCH CHẠY TRÊN RENDER (gói Free):
    Start command: python telegram_cockpit_web.py
    Render tự cấp biến PORT; health check tại /health.

BIẾN MÔI TRƯỜNG:
    PORT                              (Render tự cấp)
    TELEGRAM_COCKPIT_CACHE_SECONDS    Thời gian cache HTML (mặc định 300 giây)
    TELEGRAM_COCKPIT_USER             Tên đăng nhập Basic Auth
    TELEGRAM_COCKPIT_PASSWORD         Mật khẩu Basic Auth
    GOOGLE_CREDENTIALS_FILE           Đường dẫn Service Account JSON
                                      (mặc định /etc/secrets/fb_sheet_sa.json)
    TONG_QUAN_SHEET_ID                ID Google Sheet trang tổng quan báo cáo
    TELEGRAM_SOURCE_SHEET_ID          ID Sheet nguồn tài khoản Telegram
    TELEGRAM_COCKPIT_SHEET_URL        URL Google Sheet Telegram Cockpit
    TELEGRAM_COCKPIT_WEB_URL          URL trang web (hiển thị liên kết nội bộ)

ENDPOINT:
    GET /            -> Trang Telegram Cockpit (HTML, có cache)
    GET /health      -> JSON trạng thái (không cần đăng nhập, cho UptimeRobot)
    GET /robots.txt  -> Chặn công cụ tìm kiếm lập chỉ mục

GHI CHÚ:
    - Chỉ đọc dữ liệu, không ghi Google Sheet, không chứa bí mật trong mã.
    - Nếu chưa dựng xong dữ liệu, trang chờ tự làm mới sau vài giây.
"""

from __future__ import annotations

import argparse
import base64
import json
import os
import secrets
import sys
import threading
import time
import traceback
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

import telegram_cockpit as tc

try:
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

# Đọc credentials từ Render Secret File hoặc biến môi trường JSON nếu có.
if not os.getenv("GOOGLE_CREDENTIALS_FILE"):
    _tam = "/etc/secrets/fb_sheet_sa.json"
    if os.path.isfile(_tam):
        os.environ["GOOGLE_CREDENTIALS_FILE"] = _tam
if not os.getenv("GOOGLE_CREDENTIALS_FILE"):
    _raw = (os.getenv("GOOGLE_CREDENTIALS", "")
            or os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "")).strip()
    if _raw:
        _dich = "/tmp/fb_sheet_sa.json"
        if not os.path.isfile(_dich):
            with open(_dich, "w", encoding="utf-8") as f:
                f.write(_raw)
        os.environ["GOOGLE_CREDENTIALS_FILE"] = _dich

CACHE_SECONDS = max(30, int(
    os.getenv("TELEGRAM_COCKPIT_CACHE_SECONDS")
    or os.getenv("COCKPIT_CACHE_SECONDS", "300")))
AUTH_USER = (os.getenv("TELEGRAM_COCKPIT_USER")
             or os.getenv("COCKPIT_USER", "")).strip()
AUTH_PASS = (os.getenv("TELEGRAM_COCKPIT_PASSWORD")
             or os.getenv("COCKPIT_PASSWORD", "")).strip()
BAT_BAO_VE = bool(AUTH_USER and AUTH_PASS)

_cache = {"html": "", "built_at": 0.0, "error": "", "building": False}
_lock = threading.Lock()

_TRANG_CHO = """<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="refresh" content="4">
<title>Telegram Cockpit — đang tải dữ liệu</title>
<style>
body{margin:0;min-height:100vh;display:flex;align-items:center;justify-content:center;
font-family:"Segoe UI",system-ui,Arial,sans-serif;background:#f4f6fb;color:#111827}
.hop{background:#fff;border:1px solid #e5e7eb;border-radius:18px;padding:28px 34px;
box-shadow:0 10px 30px rgba(15,23,42,.08);text-align:center;max-width:430px}
h1{font-size:20px;margin:0 0 8px}
p{margin:0;color:#6b7280;font-size:13px;line-height:1.55}
.load{width:34px;height:34px;margin:0 auto 14px;border-radius:50%;
border:4px solid #e5e7eb;border-top-color:#0ea5e9;animation:q 1s linear infinite}
@keyframes q{to{transform:rotate(360deg)}}
</style>
</head>
<body><div class="hop">
<div class="load"></div>
<h1>Telegram Cockpit đang tải dữ liệu…</h1>
<p>Hệ thống đang đọc Google Sheet nguồn và các báo cáo Telegram. Trang sẽ tự làm mới sau vài giây.</p>
</div></body>
</html>"""


def _cap_nhat():
    """Dựng lại HTML Telegram Cockpit và cập nhật cache."""
    with _lock:
        if _cache["building"]:
            return
        _cache["building"] = True
    try:
        mo_hinh = tc.xay_mo_hinh()
        html_text = tc.tao_html(mo_hinh)
        with _lock:
            _cache["html"] = html_text
            _cache["built_at"] = time.time()
            _cache["error"] = ""
        so = mo_hinh.get("so_lieu", {})
        print(f"🟢 Đã dựng Telegram Cockpit lúc {datetime.now().strftime('%H:%M:%S')} "
              f"({len(html_text):,} ký tự) — {so.get('tong', 0)} tài khoản · "
              f"{so.get('song', 0)}/{so.get('co_du_lieu', 0)} còn sống · "
              f"{so.get('hop_le', 0)} session hiệu lực",
              flush=True)
    except Exception as exc:  # noqa: BLE001
        with _lock:
            _cache["error"] = f"{type(exc).__name__}: {str(exc)[:300]}"
        print("🔴 Lỗi dựng Telegram Cockpit:\n" + traceback.format_exc()[-1200:],
              flush=True)
    finally:
        with _lock:
            _cache["building"] = False


def _vong_lap_nen():
    while True:
        _cap_nhat()
        time.sleep(CACHE_SECONDS)


def lay_html():
    with _lock:
        html_text = _cache["html"]
        built_at = _cache["built_at"]
        building = _cache["building"]
    if html_text:
        if time.time() - built_at >= CACHE_SECONDS and not building:
            threading.Thread(target=_cap_nhat, daemon=True).start()
        return html_text
    if not building:
        threading.Thread(target=_cap_nhat, daemon=True).start()
    return _TRANG_CHO


class Handler(BaseHTTPRequestHandler):
    server_version = "TelegramCockpit/1.0"

    def _gui(self, code: int, body, content_type="text/html; charset=utf-8",
             extra: dict | None = None):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Robots-Tag", "noindex, nofollow, noarchive")
        self.send_header("Referrer-Policy", "no-referrer")
        self.send_header("X-Content-Type-Options", "nosniff")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(data)

    def _kiem_tra_auth(self) -> bool:
        if not BAT_BAO_VE:
            return True
        header = self.headers.get("Authorization", "")
        if not header.startswith("Basic "):
            return False
        try:
            raw = base64.b64decode(header[6:].strip()).decode("utf-8")
            user, _, pw = raw.partition(":")
            return (secrets.compare_digest(user, AUTH_USER)
                    and secrets.compare_digest(pw, AUTH_PASS))
        except Exception:
            return False

    def _health(self):
        with _lock:
            ready = bool(_cache["html"])
            built_at = _cache["built_at"]
            err = _cache["error"]
            building = _cache["building"]
        payload = {
            "ok": True,
            "service": "telegram-cockpit",
            "data_ready": ready,
            "building": building,
            "built_at": (datetime.fromtimestamp(built_at)
                         .strftime("%d/%m/%Y %H:%M:%S") if built_at else ""),
            "age_seconds": int(time.time() - built_at) if built_at else None,
            "cache_seconds": CACHE_SECONDS,
            "last_error": err,
        }
        self._gui(200, json.dumps(payload, ensure_ascii=False),
                  "application/json; charset=utf-8")

    def do_GET(self):
        path = self.path.split("?", 1)[0].rstrip("/") or "/"
        if path in ("/health", "/healthz", "/api/health"):
            return self._health()
        if path == "/robots.txt":
            return self._gui(200, "User-agent: *\nDisallow: /\n",
                             "text/plain; charset=utf-8")
        if not self._kiem_tra_auth():
            return self._gui(401, "Cần đăng nhập để xem Telegram Cockpit.\n",
                             "text/plain; charset=utf-8",
                             {"WWW-Authenticate": 'Basic realm="Telegram Cockpit"'})
        if path in ("/", "/index.html", "/telegram-cockpit"):
            return self._gui(200, lay_html())
        if path == "/favicon.ico":
            return self._gui(204, b"", "image/x-icon")
        return self._gui(302, b"", "text/plain; charset=utf-8",
                         {"Location": "/"})

    def do_HEAD(self):
        path = self.path.split("?", 1)[0].rstrip("/") or "/"
        if path in ("/health", "/healthz", "/api/health"):
            return self._health()
        self._gui(200, b"", "text/html; charset=utf-8")

    def log_message(self, fmt, *args):
        # Bỏ qua log ping /health để log Render gọn gàng.
        if "health" in str(args[0] if args else ""):
            return
        print(f"[{self.log_date_time_string()}] {fmt % args}", flush=True)


def main():
    parser = argparse.ArgumentParser(description="Telegram Cockpit Web 24/7")
    parser.add_argument("--host", default="0.0.0.0")
    parser.add_argument("--port", type=int, default=int(os.getenv("PORT", "8080")))
    args = parser.parse_args()

    print("🟢 Telegram Cockpit Web khởi động", flush=True)
    print(f"🔐 Basic Auth: {'BẬT' if BAT_BAO_VE else 'TẮT (chưa đặt TELEGRAM_COCKPIT_USER/PASSWORD)'}",
          flush=True)
    print(f"🕒 Cache: {CACHE_SECONDS} giây | Credentials: "
          f"{os.getenv('GOOGLE_CREDENTIALS_FILE', '(mặc định)')}", flush=True)

    threading.Thread(target=_vong_lap_nen, daemon=True).start()
    server = ThreadingHTTPServer((args.host, args.port), Handler)
    print(f"🌐 Đang nghe tại http://{args.host}:{args.port} | health: /health",
          flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
