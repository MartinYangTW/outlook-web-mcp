"""Sign-in commands shared by outlook-web-mcp and teams-web-mcp:
login, token, token-check, logout, keepalive, keepalive-log.

This file is identical in both repositories; change both together (a test compares them).
"""
from __future__ import annotations

import json

import authstore as oc

COMMANDS = ("login", "token", "token-check", "logout", "keepalive", "keepalive-log")
SHARED_NOTE = "outlook-web-mcp and teams-web-mcp share this sign-in: signing out signs out both"


def _out(o) -> None:
    print(json.dumps(o, ensure_ascii=False, indent=2, default=str))


def add_parsers(sub, token_aud: str = "outlook", check_aud: str = "all") -> None:
    """Add the sign-in subcommands. The two tools differ only in which audience they ask for by default."""
    audiences = [*oc.KNOWN_AUDIENCES, "all"]
    sub.add_parser("login", help="sign in once in a browser window")
    p = sub.add_parser("token", help="refresh tokens headless; --aud picks which audiences must come back")
    p.add_argument("--aud", choices=audiences, default=token_aud,
                   help=f"outlook (mail), graph (Teams) or all; default {token_aud}")
    p = sub.add_parser("token-check", help="exit 1 if a wanted audience has no valid token (refreshes nothing)")
    p.add_argument("--aud", choices=audiences, default=check_aud)
    p = sub.add_parser("logout", help="delete the shared local sign-in (tokens, cookies, browser profile); needs --yes")
    p.add_argument("--yes", action="store_true")
    p = sub.add_parser("keepalive", help="keep one browser signed in and collect the tokens it renews")
    p.add_argument("--interval", type=int, default=30)
    sub.add_parser("keepalive-log", help="print one line about the keepalive browser")


def run(a) -> int:
    if a.cmd == "keepalive-log":
        print(oc.keepalive_line())
        return 0
    if a.cmd == "token-check":
        want = list(oc.KNOWN_AUDIENCES) if a.aud == "all" else [a.aud]
        st = oc.audience_status()
        bad = [w for w in want if not st[w]["valid"]]
        _out({"ok": not bad, "invalid": bad, "audiences": st})
        return 1 if bad else 0
    import session
    if a.cmd == "logout":
        if session.keepalive_running():
            _out({"ok": False, "error": "a keepalive browser is running and owns the profile; stop it first"})
            return 2
        if not a.yes:
            _out({"ok": False, "would_remove": [p.name for p in oc.logout_targets()], "note": SHARED_NOTE,
                  "error": "nothing removed; add --yes to delete the local sign-in"})
            return 2
        _out({"ok": True, "removed": oc.remove_session_files(), "note": SHARED_NOTE})
        return 0
    try:
        if a.cmd == "login":
            r = session.login()
            _out(r)
            return 0 if r["ok"] else 1
        if a.cmd == "keepalive":
            return session.keepalive(a.interval)
        want = tuple(oc.KNOWN_AUDIENCES) if a.aud == "all" else (a.aud,)
        r = session.refresh(want=want)
    except ModuleNotFoundError as e:
        if not (e.name or "").startswith("playwright"):
            raise
        _out({"ok": False, "error": "this command needs Playwright; see the README, section on signing in"})
        return 2
    r["audiences"] = oc.audience_status()  # every known audience, not only what this run captured
    _out(r)
    return 0 if r["state"] == "ok" else 1
