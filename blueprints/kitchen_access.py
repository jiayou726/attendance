"""Password-only gate for formal kitchen routes; no database work before auth."""
import hashlib
import hmac
import os
import secrets
import time
from collections import defaultdict, deque
from threading import Lock
from urllib.parse import urlsplit

from flask import abort, redirect, render_template_string, request, session, url_for
from itsdangerous import BadData, URLSafeTimedSerializer

PREFIX = "/admin/order-tool"
COOKIE = "kitchen_access_v1"
TTL = 7 * 24 * 60 * 60
WINDOW = 15 * 60
MAX_ATTEMPTS = 5

PAGE = """<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex,nofollow"><title>團膳管理登入</title>
<style>body{font-family:system-ui,sans-serif;background:#f4f6f8;display:grid;place-items:center;min-height:95vh;margin:0}main{background:white;padding:2rem;border-radius:14px;width:min(340px,80vw);box-shadow:0 4px 24px #0001}input,button{box-sizing:border-box;width:100%;padding:.8rem;margin-top:.7rem;font-size:1rem;border:1px solid #aaa;border-radius:8px}button{background:#245f47;color:white;border:0}p{line-height:1.5}.error{color:#a12622}</style></head>
<body><main><h1>團膳管理系統</h1><p>請輸入密碼，登入有效期限為七天。</p>
{% if error %}<p class="error" role="alert">{{ error }}</p>{% endif %}
<form method="post" action="{{ url_for('kitchen_access_login') }}">
<input type="hidden" name="csrf" value="{{ csrf }}">
<input type="hidden" name="next" value="{{ target }}">
<label for="password">密碼</label><input id="password" name="password" type="password" autocomplete="current-password" required autofocus maxlength="256">
<button type="submit">登入</button></form></main></body></html>"""


def _safe_target(value):
    if not value or any(ord(c) < 32 for c in value) or "\\" in value:
        return PREFIX + "/"
    parts = urlsplit(value)
    if parts.netloc or parts.scheme or not (parts.path == PREFIX or parts.path.startswith(PREFIX + "/")):
        return PREFIX + "/"
    if parts.path in {PREFIX + "/login", PREFIX + "/logout"}:
        return PREFIX + "/"
    return value


def install_kitchen_access(app):
    password = app.config.get("KITCHEN_ACCESS_PASSWORD", os.getenv("KITCHEN_ACCESS_PASSWORD", ""))
    secret = app.config.get("KITCHEN_SESSION_SECRET", os.getenv("KITCHEN_SESSION_SECRET", ""))
    # Existing local development and legacy test fixtures can exercise their
    # original workflows. All deployed instances fail closed if missing config.
    enabled = bool(password) or not (app.testing or app.config.get("KITCHEN_ACCESS_LOCAL_BYPASS", False))
    ready = bool(password and secret)
    signer = URLSafeTimedSerializer(secret, salt="formal-kitchen-access-v1") if ready else None
    marker = hmac.new(secret.encode(), password.encode(), hashlib.sha256).hexdigest() if ready else ""
    attempts = defaultdict(deque)
    lock = Lock()

    def csrf():
        if not session.get("_kitchen_access_csrf"):
            session["_kitchen_access_csrf"] = secrets.token_urlsafe(32)
        return session["_kitchen_access_csrf"]

    def csrf_ok():
        expected = session.get("_kitchen_access_csrf", "")
        received = request.form.get("csrf", "")
        return bool(expected and received and hmac.compare_digest(expected, received))

    def authorized():
        if not ready:
            return False
        try:
            value = signer.loads(request.cookies.get(COOKIE, ""), max_age=TTL)
            return isinstance(value, str) and hmac.compare_digest(value, marker)
        except BadData:
            return False

    def allow_attempt():
        now = time.monotonic()
        ip = request.remote_addr or "unknown"
        with lock:
            for key in list(attempts):
                queue = attempts[key]
                while queue and now - queue[0] >= WINDOW:
                    queue.popleft()
                if not queue:
                    del attempts[key]
            if ip not in attempts and len(attempts) >= 10000:
                return False
            queue = attempts[ip]
            if len(queue) >= MAX_ATTEMPTS:
                return False
            queue.append(now)
            return True

    app.jinja_env.globals.update(kitchen_access_enabled=lambda: enabled, kitchen_access_csrf=csrf)

    @app.route(PREFIX + "/login", methods=["GET", "POST"])
    def kitchen_access_login():
        if not ready:
            abort(503)
        target = _safe_target(request.values.get("next"))
        error = ""
        status = 200
        if request.method == "POST":
            if not csrf_ok():
                abort(400)
            if not allow_attempt():
                app.logger.warning("kitchen_access rate limited")
                status, error = 429, "嘗試次數過多，請稍後再試。"
            elif hmac.compare_digest(request.form.get("password", "").encode(), password.encode()):
                session.pop("_kitchen_access_csrf", None)
                response = redirect(target, code=303)
                response.set_cookie(COOKIE, signer.dumps(marker), max_age=TTL, httponly=True,
                                    secure=bool(request.is_secure or os.getenv("RENDER")), samesite="Lax", path=PREFIX)
                response.headers["Cache-Control"] = "no-store"
                app.logger.info("kitchen_access login success")
                return response
            else:
                app.logger.warning("kitchen_access login failed")
                status, error = 401, "密碼錯誤。"
        return render_template_string(PAGE, target=target, csrf=csrf(), error=error), status, {"Cache-Control": "no-store", "X-Robots-Tag": "noindex, nofollow"}

    @app.post(PREFIX + "/logout")
    def kitchen_access_logout():
        if not csrf_ok():
            abort(400)
        session.pop("_kitchen_access_csrf", None)
        response = redirect(url_for("kitchen_access_login"), code=303)
        response.delete_cookie(COOKIE, path=PREFIX)
        return response

    @app.before_request
    def protect_formal_kitchen():
        path = request.path
        if not (path == PREFIX or path.startswith(PREFIX + "/")):
            return None
        # Practice accounts have their own independent authentication.
        if path.startswith(PREFIX + "/practice-workspace/") or request.endpoint in {
            "order_tool.ai_menu_practice_login", "order_tool.ai_menu_practice",
            "kitchen_access_login", "kitchen_access_logout",
        }:
            return None
        if not enabled:
            return None
        if not ready:
            abort(503)
        if authorized():
            return None
        if request.method not in {"GET", "HEAD"}:
            abort(401)
        return redirect(url_for("kitchen_access_login", next=request.full_path.rstrip("?")))

    @app.after_request
    def prevent_kitchen_cache(response):
        if request.path == PREFIX or request.path.startswith(PREFIX + "/"):
            response.headers["Cache-Control"] = "private, no-store"
            response.headers["X-Robots-Tag"] = "noindex, nofollow"
        return response
