"""Playwright side: keep an OWA login in a dedicated profile and capture bearer tokens.

Only token *metadata* is ever printed. The profile lives in ~/.local/share/outlook-web-mcp/profile (0700).
"""
from __future__ import annotations

import json
import os
import time

import authstore as oc

OWA_URL = "https://outlook.office.com/mail/"
LOGIN_GRACE = 20  # seconds a login page must persist before we ask the user to sign in again
HOSTS = ("outlook.office.com", "outlook.cloud.microsoft", "outlook.office365.com", "graph.microsoft.com", "substrate.office.com")
# Outlook on the web may redirect outlook.office.com/mail to outlook.cloud.microsoft/mail.
MAILBOX_URLS = ("outlook.office.com/mail", "outlook.cloud.microsoft/mail", "outlook.office365.com/mail")


def _chrome() -> str | None:
    """Use an already-installed Playwright Chromium (any revision) instead of downloading a new one."""
    import glob
    import os
    found = sorted(glob.glob(os.path.expanduser("~/.cache/ms-playwright/chromium-*/chrome-linux*/chrome")))
    return found[-1] if found else None


def _browser_args() -> list[str]:
    """Chromium's sandbox stays on. Set OUTLOOK_WEB_MCP_NO_SANDBOX=1 only where it cannot start
    (for example some containers); that lowers browser isolation on the pages you sign in to."""
    return ["--no-sandbox"] if os.environ.get("OUTLOOK_WEB_MCP_NO_SANDBOX", "").lower() in ("1", "true", "yes") else []


def _ctx(p, headless: bool):
    oc.ensure_dirs()
    args = _browser_args()
    # Playwright adds --no-sandbox by itself unless chromium_sandbox is True.
    ctx = p.chromium.launch_persistent_context(
        str(oc.PROFILE), headless=headless, args=args, executable_path=_chrome(),
        chromium_sandbox="--no-sandbox" not in args, viewport={"width": 1280, "height": 900})
    try:  # session cookies die with the browser, so restore the ones we saved last time
        ctx.add_cookies(json.loads(oc.COOKIES.read_text()))
    except Exception:
        pass
    return ctx


def _save_cookies(ctx):
    """Keep Microsoft/Office cookies (including session cookies) so a headless run stays signed in."""
    keep = [c for c in ctx.cookies() if any(d in c["domain"] for d in ("microsoft", "office", "live.com", "msft"))]
    if keep:
        fd = os.open(oc.COOKIES, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w") as f:
            json.dump(keep, f)


def _watch(page, seen: dict, endpoints: list):
    def on_req(req):
        try:
            u = req.url.split("?")[0]
            host = u.split("/")[2]
            if host not in HOSTS:
                return
            auth = req.headers.get("authorization", "")
            if auth.lower().startswith("bearer "):
                meta = oc.save_token(auth[7:])
                if meta:
                    seen[meta["aud"]] = meta
            if len(endpoints) < 200:
                endpoints.append(f"{req.method} {u}")
        except Exception:
            pass
    page.on("request", on_req)


def on_login_page(page) -> bool:
    return any(h in page.url for h in ("login.microsoftonline.com", "login.live.com", "adfs", "sso."))


def on_mailbox(page) -> bool:
    return any(u in page.url for u in MAILBOX_URLS) and not on_login_page(page)


def login(timeout: int = 600) -> dict:
    """Headed login: you complete MFA once; returns when the mailbox UI is reached."""
    import fcntl
    from playwright.sync_api import sync_playwright
    oc.ensure_dirs()
    lock = open(oc.HOME / "login.lock", "a+")  # held while the window is open, so `token` does not collide
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        lock.close()
        return {"ok": False, "error": "another login window is already open", "tokens": []}
    seen, eps = {}, []
    try:
        with sync_playwright() as p:
            ctx = _ctx(p, headless=False)
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            _watch(page, seen, eps)
            page.goto(OWA_URL)
            end = time.time() + timeout
            while time.time() < end:
                if on_mailbox(page) and any("outlook" in a for a in seen):
                    page.wait_for_timeout(5000)
                    break
                page.wait_for_timeout(1000)
            _save_cookies(ctx)
            ctx.close()
    finally:
        fcntl.flock(lock, fcntl.LOCK_UN)
        lock.close()
    return {"ok": any("outlook" in a for a in seen), "tokens": list(seen.values())}


def _lock_held(name: str) -> bool:
    import fcntl
    try:
        with open(oc.HOME / name, "a+") as f:
            try:
                fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError:
                return True
            fcntl.flock(f, fcntl.LOCK_UN)
    except OSError:
        pass
    return False


def keepalive_running() -> bool:
    """True when a `keepalive` process holds the profile (two browsers must never share it)."""
    return _lock_held("keepalive.lock")


def login_running() -> bool:
    """True while an `owm.py login` window holds the profile."""
    return _lock_held("login.lock")


def refresh(wait: int = 60, probe: bool = False, want: tuple = ("outlook",), extra_wait: int = 30) -> dict:
    """Headless: open OWA with the saved profile and capture fresh tokens.

    `want` names the audiences (keys of oc.KNOWN_AUDIENCES) that must be seen. `outlook` is the base: once
    it has arrived, the others get `extra_wait` more seconds. If some never show up the state is `partial`
    and `missing` lists them; `ok` means every wanted audience was refreshed. OWA does not call every
    audience on every page load, so a headless run can capture `outlook` and miss `graph`."""
    if keepalive_running():
        return {"state": "keepalive-running", "tokens": []}
    if login_running():
        return {"state": "login-running", "tokens": []}
    from playwright.sync_api import sync_playwright
    seen, eps = {}, []
    state = "timeout"
    with sync_playwright() as p:
        try:
            ctx = _ctx(p, headless=True)
        except Exception as e:  # e.g. a browser not started by this tool still holds the profile
            if "ProcessSingleton" in str(e) or "SingletonLock" in str(e):
                return {"state": "profile-busy", "tokens": []}
            raise
        page = ctx.pages[0] if ctx.pages else ctx.new_page()
        _watch(page, seen, eps)
        try:
            page.goto(OWA_URL, wait_until="domcontentloaded", timeout=45000)
        except Exception:
            pass
        end = time.time() + wait
        login_since = None
        got_outlook_at = None
        picked = False
        while time.time() < end:
            if any("outlook" in a for a in seen):
                missing = oc.missing_audiences(seen, want)
                if not missing:
                    page.wait_for_timeout(4000 if probe else 1500)
                    state = "ok"
                    break
                got_outlook_at = got_outlook_at or time.time()
                if time.time() - got_outlook_at > extra_wait:
                    state = "partial"
                    break
            # Silent SSO passes through login.microsoftonline.com; only a page that stays there needs a human.
            if on_login_page(page):
                if not picked:  # "Pick an account": click the remembered account so a live session signs in silently
                    tile = page.locator('div[role="button"]:has-text("@")')
                    if tile.count() == 1:
                        try:
                            tile.first.click()
                            picked = True
                        except Exception:
                            pass
                login_since = login_since or time.time()
                if time.time() - login_since > LOGIN_GRACE:
                    state = "need-login"
                    break
            else:
                login_since = None
            page.wait_for_timeout(500)
        if state == "ok":
            _save_cookies(ctx)
        ctx.close()
    out = {"state": state, "tokens": list(seen.values())}
    if state == "partial":
        out["missing"] = oc.missing_audiences(seen, want)
    if probe:
        out["endpoints"] = sorted(set(eps))
    return out


def keepalive(interval: int = 30) -> int:
    """Keep ONE browser open on the Outlook tab and harvest the tokens it renews by itself.

    The tab renews its own tokens in the background, so unlike a fresh headless launch it does not
    depend on the server-side session surviving a restart. Sign in once in its window; it then runs
    until the tenant's sign-in policy ends the session. Status goes to keepalive.json.
    """
    import fcntl
    from playwright.sync_api import sync_playwright
    oc.ensure_dirs()
    lock = open(oc.HOME / "keepalive.lock", "a+")
    try:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        print("keepalive is already running")
        return 1
    status_file = oc.HOME / "keepalive.json"
    st = {"started": time.time(), "state": "starting", "need_login_events": 0, "tokens_seen": 0, "last_token_at": None}

    def write(state):
        st.update(state=state, checked=time.time())
        out = [t for t in oc.token_status(0) if "outlook.office" in t["aud"]]
        st["outlook_expires_in"] = out[0]["expires_in"] if out else None
        st["graph_expires_in"] = oc.audience_status(margin=0)["graph"]["expires_in"]
        tmp = status_file.with_suffix(".tmp")
        tmp.write_text(json.dumps(st))
        os.replace(tmp, status_file)

    with sync_playwright() as p:
        ctx = _ctx(p, headless=False)
        page = ctx.pages[0] if ctx.pages else ctx.new_page()

        def on_req(req):
            try:
                if req.url.split("?")[0].split("/")[2] not in HOSTS:
                    return
                a = req.headers.get("authorization", "")
                if a.lower().startswith("bearer ") and oc.save_token(a[7:]):
                    st["tokens_seen"] += 1
                    st["last_token_at"] = time.time()
            except Exception:
                pass
        ctx.on("request", on_req)
        try:
            page.goto(OWA_URL, wait_until="domcontentloaded", timeout=60000)
        except Exception:
            pass
        last_cookies = last_pick = 0.0
        prev = "starting"
        while True:
            try:
                page.wait_for_timeout(interval * 1000)
                login = on_login_page(page)
                state = "need-login" if login else "ok"
                if state == "need-login" and prev != "need-login":
                    st["need_login_events"] += 1
                if login and time.time() - last_pick > 600:  # live session: the remembered account signs in silently
                    tile = page.locator('div[role="button"]:has-text("@")')
                    if tile.count() == 1:
                        tile.first.click()
                        last_pick = time.time()
                if not login and time.time() - last_cookies > 600:
                    _save_cookies(ctx)
                    last_cookies = time.time()
                prev = state
                write(state)
            except Exception as e:  # window closed, browser crashed, ...
                write(f"stopped: {type(e).__name__}")
                return 2
