"""Shared sign-in store of outlook-web-mcp and teams-web-mcp: paths, token file, keepalive state.

This file is identical in both repositories; change both together (a test compares them).
Tokens are credentials: they are stored 0600 and never printed or logged.
"""
from __future__ import annotations

import base64
import json
import os
import shutil
import time
from pathlib import Path

HOME = Path(os.environ.get("OUTLOOK_WEB_MCP_HOME", Path.home() / ".local/share/outlook-web-mcp"))
TOKEN_PATH = HOME / "token.json"
PROFILE = HOME / "profile"
COOKIES = HOME / "cookies.json"


def secure_dir(p: Path) -> Path:
    """Create a directory that only the owner can use (0700), and tighten it if it already exists."""
    p.mkdir(parents=True, exist_ok=True)
    os.chmod(p, 0o700)
    return p


# Backup tools that honour CACHEDIR.TAG (tar --exclude-caches, restic --exclude-caches, borg --exclude-caches)
# skip a directory that holds this file. It is a hint for tools that opt in, not a guarantee.
CACHEDIR_TAG = ("Signature: 8a477f597d28d172789f06886806bc55\n"
                "# Created by outlook-web-mcp / teams-web-mcp. This directory holds sign-in data and messages that should not be backed up.\n"
                "# See https://bford.info/cachedir/\n")


def mark_not_for_backup(p: Path) -> None:
    """Put a CACHEDIR.TAG in directory p (only if there is none yet)."""
    try:
        fd = os.open(p / "CACHEDIR.TAG", os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    except FileExistsError:
        return
    with os.fdopen(fd, "w") as f:
        f.write(CACHEDIR_TAG)


def ensure_dirs() -> None:
    secure_dir(HOME)
    mark_not_for_backup(HOME)
    for sub in ("attachments", "logs", "profile"):  # older versions created these with the default umask
        if (HOME / sub).is_dir():
            os.chmod(HOME / sub, 0o700)


def jwt_claims(token: str) -> dict:
    try:
        seg = token.split(".")[1]
        return json.loads(base64.urlsafe_b64decode(seg + "=" * (-len(seg) % 4)))
    except Exception:
        return {}


def save_token(token: str) -> dict | None:
    """Store a captured bearer token keyed by audience. Returns metadata only (never the token)."""
    c = jwt_claims(token)
    aud = str(c.get("aud", ""))
    if not aud or not c.get("exp"):
        return None
    ensure_dirs()
    data = load_tokens()
    old = data.get(aud)
    if old and old.get("exp", 0) >= c["exp"]:
        return {"aud": aud, "exp": old["exp"]}
    data[aud] = {"token": token, "exp": c["exp"], "scp": c.get("scp", "")}
    tmp = TOKEN_PATH.with_suffix(".tmp")
    fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w") as f:
        json.dump(data, f)
    os.replace(tmp, TOKEN_PATH)
    return {"aud": aud, "exp": c["exp"], "scp": c.get("scp", "")}


def load_tokens() -> dict:
    try:
        return json.loads(TOKEN_PATH.read_text())
    except Exception:
        return {}


def token_status(margin: int = 120) -> list[dict]:
    now = time.time()
    return [{"aud": a, "expires_in": int(t["exp"] - now), "valid": t["exp"] - now > margin,
             "scp": t.get("scp", "")[:80]} for a, t in load_tokens().items()]


# token.json contract (also read by teams-web-mcp): {audience: {"token": jwt, "exp": unix, "scp": str}}.
# session.py is the only writer. Each audience expires on its own, so "the sign-in works" does not mean every
# audience is fresh: mail uses `outlook`, Teams uses `graph`.
KNOWN_AUDIENCES = {"outlook": "outlook.office", "graph": "graph.microsoft"}


def audience_status(now: float | None = None, margin: int = 120) -> dict:
    """Per known audience name: seconds left of the longest-lived stored token (None = none stored) and validity."""
    now = now or time.time()
    out = {}
    for name, sub in KNOWN_AUDIENCES.items():
        exps = [t["exp"] for a, t in load_tokens().items() if sub in a]
        left = int(max(exps) - now) if exps else None
        out[name] = {"expires_in": left, "valid": left is not None and left > margin}
    return out


def missing_audiences(seen, want) -> list[str]:
    """Names in `want` (keys of KNOWN_AUDIENCES) that no audience in `seen` matches."""
    return [w for w in want if not any(KNOWN_AUDIENCES[w] in a for a in seen)]


# ------------------------------------------------------------------ keepalive history
def keepalive_line(now: float | None = None) -> str:
    """One line describing the keepalive browser (see session.keepalive), for building a history."""
    from datetime import datetime, timezone
    now = now or time.time()
    stamp = datetime.fromtimestamp(now, timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    try:
        d = json.loads((HOME / "keepalive.json").read_text())
    except Exception:
        return f"{stamp} keepalive=none"
    left = d.get("outlook_expires_in")
    gl = d.get("graph_expires_in")
    return (f"{stamp} state={d['state']} stale_s={int(now - d.get('checked', 0))} up_h={(now - d['started']) / 3600:.1f} "
            f"need_login_events={d['need_login_events']} tokens_seen={d['tokens_seen']} "
            f"outlook_left_h={'' if left is None else round(left / 3600, 1)} "
            f"graph_left_h={'' if gl is None else round(gl / 3600, 1)}")


def log_keepalive_history(every: int = 1800) -> bool:
    """Append keepalive_line() to logs/keepalive-history.log at most once per `every` seconds."""
    mark = HOME / "keepalive-history.mark"
    try:
        if time.time() - mark.stat().st_mtime < every:
            return False
    except OSError:
        pass
    secure_dir(HOME / "logs")
    with open(HOME / "logs" / "keepalive-history.log", "a") as f:
        f.write(keepalive_line() + "\n")
    mark.touch()
    return True


def logout_targets() -> list[Path]:
    """Files that make up the local sign-in: tokens, cookies, the browser profile and keepalive state."""
    return [p for p in (TOKEN_PATH, COOKIES, PROFILE, HOME / "keepalive.json") if p.exists() or p.is_symlink()]


def remove_session_files() -> list[str]:
    """Delete the local sign-in. Returns the names removed. The caller must make sure no browser uses the profile."""
    removed = []
    for p in logout_targets():
        if p.is_dir() and not p.is_symlink():
            shutil.rmtree(p)
        else:
            p.unlink()
        removed.append(p.name)
    return removed
