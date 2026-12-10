"""outlook-web-mcp core: Outlook on the web session, REST client, local store, search.

Reads and writes a Microsoft 365 mailbox through the same REST API the Outlook web app
uses (https://outlook.office.com/api/v2.0), authenticated with a bearer token captured
from a signed-in Outlook Web session (see session.py). No Azure app registration, no
Microsoft Graph app, no admin consent.

Tokens are credentials: they are stored 0600 and never printed or logged.
"""
from __future__ import annotations

import base64
import html
import json
import os
import re
import shutil
import sqlite3
import time
import urllib.error
import urllib.parse
import urllib.request
from html.parser import HTMLParser
from pathlib import Path

__version__ = "0.1.3"

HOME = Path(os.environ.get("OUTLOOK_WEB_MCP_HOME", Path.home() / ".local/share/outlook-web-mcp"))
DB_PATH = HOME / "mail.db"
TOKEN_PATH = HOME / "token.json"
PROFILE = HOME / "profile"
COOKIES = HOME / "cookies.json"
MAX_BODY = 200_000


def secure_dir(p: Path) -> Path:
    """Create a directory that only the owner can use (0700), and tighten it if it already exists."""
    p.mkdir(parents=True, exist_ok=True)
    os.chmod(p, 0o700)
    return p


# Backup tools that honour CACHEDIR.TAG (tar --exclude-caches, restic --exclude-caches, borg --exclude-caches)
# skip a directory that holds this file. It is a hint for tools that opt in, not a guarantee.
CACHEDIR_TAG = ("Signature: 8a477f597d28d172789f06886806bc55\n"
                "# Created by outlook-web-mcp. This directory holds sign-in data and mail that should not be backed up.\n"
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


# ------------------------------------------------------------------ text
class _Text(HTMLParser):
    BLOCK = {"p", "div", "br", "tr", "li", "h1", "h2", "h3", "h4", "table", "blockquote"}

    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.out: list[str] = []
        self.skip = 0

    def handle_starttag(self, tag, attrs):
        if tag in ("script", "style", "head"):
            self.skip += 1
        elif tag in self.BLOCK:
            self.out.append("\n")
        elif tag == "td":
            self.out.append(" ")

    def handle_endtag(self, tag):
        if tag in ("script", "style", "head"):
            self.skip = max(0, self.skip - 1)
        elif tag in self.BLOCK:
            self.out.append("\n")

    def handle_data(self, data):
        if not self.skip:
            self.out.append(data)


def html_to_text(src: str) -> str:
    p = _Text()
    p.feed(src)
    text = html.unescape("".join(p.out)).replace("\xa0", " ")
    text = re.sub(r"[ \t]+", " ", text)
    return re.sub(r"\n\s*\n+", "\n\n", text).strip()


def text_to_html(text: str) -> str:
    """Plain text to HTML that keeps line breaks and leading indentation."""
    lines = []
    for ln in text.rstrip("\n").split("\n"):
        body = ln.lstrip(" ")
        lines.append("&nbsp;" * (len(ln) - len(body)) + html.escape(body))
    return '<div style="font-family:Calibri,sans-serif;font-size:11pt">' + "<br>\n".join(lines) + "<br><br></div>"


# ------------------------------------------------------------------ tokens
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
# This tool is the only writer. Each audience expires on its own, so "the sign-in works" does not mean every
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


# ------------------------------------------------------------------ REST
# backend name -> (base url, audience substring)
BACKENDS = {
    "outlook": ("https://outlook.office.com/api/v2.0", "outlook.office"),
    "graph": ("https://graph.microsoft.com/v1.0", "graph.microsoft"),
}
SELECT = ("id,receivedDateTime,sentDateTime,from,toRecipients,ccRecipients,subject,bodyPreview,body,"
          "hasAttachments,conversationId,webLink,internetMessageId,isRead,flag")


class AuthError(Exception):
    pass


def _bearer(backend: str) -> str:
    sub = BACKENDS[backend][1]
    now = time.time()
    for aud, t in load_tokens().items():
        if sub in aud and t["exp"] - now > 60:
            return t["token"]
    raise AuthError(f"no valid token for {backend}")


def _https(url: str) -> str:
    """Every request goes to a fixed https host; refuse anything else (for example a hostile nextLink)."""
    if not url.startswith("https://"):
        raise ValueError("refusing a non-https URL")
    return url


def api_get(backend: str, path: str, params: dict | None = None, timeout: int = 30):
    base = BACKENDS[backend][0]
    url = base + path + (("?" + urllib.parse.urlencode(params, safe="$,:")) if params else "")
    req = urllib.request.Request(_https(url), headers={
        "Authorization": "Bearer " + _bearer(backend), "Accept": "application/json",
        "Prefer": 'outlook.body-content-type="text"'})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:  # nosec B310 - _https() allows https only
            return json.loads(r.read())
    except urllib.error.HTTPError as e:
        if e.code in (401, 403):
            raise AuthError(f"{backend} HTTP {e.code}") from None
        raise


def api_write(backend: str, method: str, path: str, payload: dict | None = None, timeout: int = 30):
    req = urllib.request.Request(
        _https(BACKENDS[backend][0] + path), method=method,
        data=json.dumps(payload).encode() if payload is not None else b"",
        headers={"Authorization": "Bearer " + _bearer(backend), "Accept": "application/json",
                 "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:  # nosec B310 - _https() allows https only
            body = r.read()
    except urllib.error.HTTPError as e:
        if e.code in (401, 403):
            raise AuthError(f"{backend} HTTP {e.code} (token may lack the needed scope)") from None
        raise
    return json.loads(body) if body else {}


def _g(d: dict, *keys):
    """Case-insensitive getter so Outlook REST (PascalCase) and Graph (camelCase) share code."""
    for k in keys:
        for kk, v in d.items():
            if kk.lower() == k.lower():
                return v
    return None


def _addr(rec) -> tuple[str, str]:
    e = _g(rec or {}, "emailAddress") or {}
    return (_g(e, "name") or "", (_g(e, "address") or "").lower())


# ------------------------------------------------------------------ mail read
def normalize(m: dict, folder: str = "inbox") -> dict:
    body = _g(m, "body") or {}
    content = _g(body, "content") or ""
    if str(_g(body, "contentType") or "").lower() == "html":
        content = html_to_text(content)
    fn, fa = _addr(_g(m, "from"))
    to = ", ".join(a for _, a in map(_addr, _g(m, "toRecipients") or []))
    cc = ", ".join(a for _, a in map(_addr, _g(m, "ccRecipients") or []))
    flag = _g(_g(m, "flag") or {}, "flagStatus") or ""
    return {"id": _g(m, "id"), "internet_id": _g(m, "internetMessageId") or "",
            "received": _g(m, "receivedDateTime") or _g(m, "sentDateTime") or "",
            "is_read": int(bool(_g(m, "isRead"))), "flag": str(flag),
            "from_name": fn, "from_addr": fa, "to": to, "cc": cc,
            "subject": _g(m, "subject") or "", "preview": (_g(m, "bodyPreview") or "")[:500],
            "body": content[:MAX_BODY], "has_att": int(bool(_g(m, "hasAttachments"))), "folder": folder,
            "conv_id": _g(m, "conversationId") or "", "web_link": _g(m, "webLink") or ""}


def _follow(backend: str, d: dict):
    """Yield items across @odata.nextLink pages, refusing a nextLink on another host (token safety)."""
    base = BACKENDS[backend][0]
    while True:
        yield from d.get("value", [])
        nxt = d.get("@odata.nextLink")
        if not nxt:
            return
        if not nxt.startswith(base):
            raise ValueError("unexpected nextLink host")
        path, _, query = nxt[len(base):].partition("?")
        d = api_get(backend, path, dict(urllib.parse.parse_qsl(query)))


def fetch_since(backend: str, since_iso: str | None, top: int = 50, folder: str = "inbox") -> list[dict]:
    field = "sentDateTime" if folder == "sentitems" else "receivedDateTime"
    params = {"$select": SELECT, "$orderby": f"{field} desc", "$top": str(top)}
    if since_iso:
        params["$filter"] = f"{field} gt {since_iso}"
    d = api_get(backend, f"/me/mailfolders/{folder}/messages", params)
    return [normalize(m, folder) for m in d.get("value", [])]


def fetch_range(backend: str, folder: str, since_iso: str, page: int = 100, cap: int = 20000):
    field = "sentDateTime" if folder == "sentitems" else "receivedDateTime"
    d = api_get(backend, f"/me/mailfolders/{folder}/messages",
                {"$select": SELECT, "$orderby": f"{field} desc", "$top": str(page), "$filter": f"{field} ge {since_iso}"})
    for i, m in enumerate(_follow(backend, d)):
        if i >= cap:
            return
        yield normalize(m, folder)


def fetch_state(backend: str, top: int = 100) -> list[tuple[str, int, str]]:
    """(id, is_read, flag) of the newest inbox messages, to detect read/flag changes."""
    d = api_get(backend, "/me/mailfolders/inbox/messages",
                {"$select": "id,isRead,flag", "$orderby": "receivedDateTime desc", "$top": str(top)})
    return [(_g(m, "id"), int(bool(_g(m, "isRead"))), str(_g(_g(m, "flag") or {}, "flagStatus") or ""))
            for m in d.get("value", [])]


def fetch_attachments(backend: str, msg_id: str) -> list[dict]:
    d = api_get(backend, f"/me/messages/{urllib.parse.quote(msg_id, safe='')}/attachments",
                {"$select": "id,name,contentType,size,isInline"})
    return [{"id": _g(a, "id"), "name": _g(a, "name"), "type": _g(a, "contentType"),
             "size": _g(a, "size"), "inline": bool(_g(a, "isInline"))} for a in d.get("value", [])]


# ------------------------------------------------------------------ calendar (read only)
CAL_SELECT = ("id,subject,start,end,isAllDay,isCancelled,location,organizer,attendees,"
              "onlineMeeting,bodyPreview,webLink,iCalUId,lastModifiedDateTime,seriesMasterId,type")


def normalize_event(e: dict) -> dict:
    start, end = _g(e, "start") or {}, _g(e, "end") or {}
    om = _g(e, "onlineMeeting") or {}
    on, oa = _addr(_g(e, "organizer"))
    return {"id": _g(e, "id"), "ical_uid": _g(e, "iCalUId") or "", "subject": _g(e, "subject") or "",
            "start": _g(start, "dateTime") or "", "end": _g(end, "dateTime") or "",
            "tz": _g(start, "timeZone") or "", "all_day": bool(_g(e, "isAllDay")),
            "cancelled": bool(_g(e, "isCancelled")), "location": _g(_g(e, "location") or {}, "displayName") or "",
            "organizer": on or oa, "attendees": [a for _, a in map(_addr, _g(e, "attendees") or []) if a],
            "online_url": _g(om, "joinUrl") or "", "preview": (_g(e, "bodyPreview") or "")[:500],
            "web_link": _g(e, "webLink") or "", "series": _g(e, "seriesMasterId") or "",
            "type": _g(e, "type") or "", "last_modified": _g(e, "lastModifiedDateTime") or ""}


def fetch_calendar(backend: str, start_iso: str, end_iso: str, cap: int = 2000) -> list[dict]:
    """Read-only expanded calendar view (recurrences expanded into instances) between two UTC instants."""
    d = api_get(backend, "/me/calendarview",
                {"startDateTime": start_iso, "endDateTime": end_iso, "$select": CAL_SELECT,
                 "$orderby": "start/dateTime", "$top": "100"})
    out = []
    for i, e in enumerate(_follow(backend, d)):
        if i >= cap:
            break
        out.append(normalize_event(e))
    return out


# ------------------------------------------------------------------ mail write (drafts; sending is explicit)
def create_reply_draft(backend: str, msg_id: str, text: str, reply_all: bool = False) -> dict:
    """Create a reply draft in Drafts (never sends). The quoted original is appended by the server."""
    q = urllib.parse.quote(msg_id, safe="")
    key = "Comment" if backend == "outlook" else "comment"  # Outlook REST rejects camelCase with 400
    mark = "OWM-REPLY-TEXT-MARKER"  # server collapses newlines in the comment; patch HTML afterwards
    d = api_write(backend, "POST", f"/me/messages/{q}/{'createReplyAll' if reply_all else 'createReply'}", {key: mark})
    content = _g(_g(d, "body") or {}, "content") or ""
    if mark not in content:
        raise RuntimeError(f"draft {_g(d, 'id')} created without the reply text; fix or delete it in Outlook")
    html_body = content.replace(mark, text_to_html(text), 1)
    patch = ({"Body": {"ContentType": "HTML", "Content": html_body}} if backend == "outlook"
             else {"body": {"contentType": "html", "content": html_body}})
    api_write(backend, "PATCH", f"/me/messages/{urllib.parse.quote(_g(d, 'id'), safe='')}", patch)
    to = ", ".join(a for _, a in map(_addr, _g(d, "toRecipients") or []))
    return {"draft_id": _g(d, "id"), "to": to, "subject": _g(d, "subject"), "web_link": _g(d, "webLink")}


def create_new_draft(backend: str, to: list[str], subject: str, text: str, cc: list[str] | None = None) -> dict:
    """Create a NEW mail as a draft (never sends). Body is HTML so line breaks survive."""
    pas = backend == "outlook"
    rec = lambda addrs: [({"EmailAddress": {"Address": a}} if pas else {"emailAddress": {"address": a}}) for a in addrs]
    body = ({"ContentType": "HTML", "Content": text_to_html(text)} if pas
            else {"contentType": "html", "content": text_to_html(text)})
    payload = {("Subject" if pas else "subject"): subject, ("Body" if pas else "body"): body,
               ("ToRecipients" if pas else "toRecipients"): rec(to)}
    if cc:
        payload["CcRecipients" if pas else "ccRecipients"] = rec(cc)
    d = api_write(backend, "POST", "/me/messages", payload)
    return {"draft_id": _g(d, "id"), "web_link": _g(d, "webLink")}


def read_draft(backend: str, draft_id: str) -> dict:
    d = api_get(backend, f"/me/messages/{urllib.parse.quote(draft_id, safe='')}",
                {"$select": "subject,body,toRecipients,ccRecipients,isDraft"})
    n = normalize(d, "drafts")
    return {"to": n["to"], "cc": n["cc"], "subject": n["subject"], "body": n["body"], "is_draft": _g(d, "isDraft")}


def send_draft(backend: str, draft_id: str) -> None:
    api_write(backend, "POST", f"/me/messages/{urllib.parse.quote(draft_id, safe='')}/send")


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


# ------------------------------------------------------------------ local store
SCHEMA = """
CREATE TABLE IF NOT EXISTS messages(
  id TEXT PRIMARY KEY, internet_id TEXT, received TEXT, from_name TEXT, from_addr TEXT,
  to_addr TEXT, cc TEXT, subject TEXT, preview TEXT, body TEXT, has_att INTEGER, folder TEXT,
  conv_id TEXT, web_link TEXT, seen_at REAL, is_read INTEGER DEFAULT 0, flag TEXT DEFAULT '');
CREATE INDEX IF NOT EXISTS ix_recv ON messages(received);
CREATE VIRTUAL TABLE IF NOT EXISTS fts USING fts5(subject, from_addr, body, content='', tokenize='trigram');
CREATE TABLE IF NOT EXISTS kv(k TEXT PRIMARY KEY, v TEXT);
"""


def connect(readonly: bool = False) -> sqlite3.Connection:
    ensure_dirs()
    if readonly:
        con = sqlite3.connect(f"file:{DB_PATH}?mode=ro", uri=True)
    else:
        con = sqlite3.connect(DB_PATH)
        con.executescript(SCHEMA)
        os.chmod(DB_PATH, 0o600)
    con.row_factory = sqlite3.Row
    return con


def kv_get(con, k, default=None):
    r = con.execute("SELECT v FROM kv WHERE k=?", (k,)).fetchone()
    return r["v"] if r else default


def kv_set(con, k, v):
    con.execute("INSERT INTO kv VALUES(?,?) ON CONFLICT(k) DO UPDATE SET v=excluded.v", (k, str(v)))


def insert(con, m: dict) -> int:
    """Store a message; returns its rowid, or 0 when it was already stored."""
    if con.execute("SELECT 1 FROM messages WHERE id=?", (m["id"],)).fetchone():
        return 0
    cur = con.execute(
        "INSERT INTO messages(id,internet_id,received,from_name,from_addr,to_addr,cc,subject,preview,body,"
        "has_att,folder,conv_id,web_link,seen_at,is_read,flag) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (m["id"], m["internet_id"], m["received"], m["from_name"], m["from_addr"], m["to"], m["cc"],
         m["subject"], m["preview"], m["body"], m["has_att"], m["folder"], m["conv_id"], m["web_link"],
         time.time(), m.get("is_read", 0), m.get("flag", "")))
    con.execute("INSERT INTO fts(rowid,subject,from_addr,body) VALUES(?,?,?,?)",
                (cur.lastrowid, m["subject"], m["from_addr"], m["body"]))
    return cur.lastrowid


def search(con, query: str = "", sender: str = "", since: str = "", limit: int = 20,
           folder: str = "", to: str = "") -> list[sqlite3.Row]:
    where, args = [], []
    if folder:
        where.append("folder = ?")
        args.append(folder)
    if to:
        where.append("(to_addr LIKE ? OR cc LIKE ?)")
        args += [f"%{to}%"] * 2
    if query:
        if len(query) >= 3:
            where.append("rowid IN (SELECT rowid FROM fts WHERE fts MATCH ?)")
            args.append('"' + query.replace('"', '""') + '"')
        else:
            where.append("(subject LIKE ? OR body LIKE ?)")
            args += [f"%{query}%"] * 2
    if sender:
        where.append("(from_addr LIKE ? OR from_name LIKE ?)")
        args += [f"%{sender}%"] * 2
    # The WHERE fragments are fixed strings and every value is passed as a bound parameter below.
    sql = "SELECT * FROM messages" + (" WHERE " + " AND ".join(where) if where else "")  # nosec B608
    return con.execute(sql + " ORDER BY received DESC LIMIT ?", (*args, min(limit, 100))).fetchall()


# ------------------------------------------------------------------ untrusted text
# Characters that are invisible or reorder text. They can hide instructions from a human reader while an
# AI still reads them (zero-width and bidi controls, the Unicode "tag" block, C0/C1 controls except \t \n \r).
_INVISIBLE = re.compile("[\u200b-\u200f\u202a-\u202e\u2060-\u2064\u2066-\u2069\ufeff\U000e0000-\U000e007f"
                        "\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]")


def clean_untrusted(text: str) -> str:
    """Remove invisible and direction-changing characters from text that came from other people."""
    return _INVISIBLE.sub("", text or "")


# ------------------------------------------------------------------ data removal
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


def purge_mail(keep_days: int | None = None, dry_run: bool = False) -> dict:
    """Delete stored mail. keep_days=None removes the whole database file (including tables other tools added
    to it); otherwise only messages received more than keep_days days ago, with their search index entries."""
    if keep_days is None:
        files = [p for p in (Path(str(DB_PATH) + s) for s in ("", "-wal", "-shm", "-journal")) if p.exists()]
        count = 0
        if DB_PATH.exists():
            try:
                with sqlite3.connect(f"file:{DB_PATH}?mode=ro", uri=True) as con:
                    count = con.execute("SELECT count(*) FROM messages").fetchone()[0]
            except sqlite3.Error:
                pass
        if not dry_run:
            for p in files:
                p.unlink()
        return {"scope": "all", "messages": count, "files": [p.name for p in files]}
    from datetime import datetime, timedelta, timezone
    cutoff = (datetime.now(timezone.utc) - timedelta(days=keep_days)).strftime("%Y-%m-%dT%H:%M:%SZ")
    if not DB_PATH.exists():
        return {"scope": f"older than {keep_days} days", "cutoff": cutoff, "messages": 0}
    con = connect(readonly=dry_run)
    rows = con.execute("SELECT rowid, subject, from_addr, body FROM messages WHERE received < ?", (cutoff,)).fetchall()
    if not dry_run:
        for r in rows:  # the index stores no text of its own, so each entry is removed with the values it was built from
            con.execute("INSERT INTO fts(fts,rowid,subject,from_addr,body) VALUES('delete',?,?,?,?)",
                        (r["rowid"], r["subject"], r["from_addr"], r["body"]))
        con.execute("DELETE FROM messages WHERE received < ?", (cutoff,))
        con.commit()
        if rows:  # compacting a large database is slow, so only when something was removed
            con.execute("VACUUM")
    con.close()
    return {"scope": f"older than {keep_days} days", "cutoff": cutoff, "messages": len(rows)}


def purge_attachments(keep_days: int | None = None, dry_run: bool = False) -> dict:
    """Delete saved attachments (all, or only files older than keep_days). Symlinks are removed, never followed."""
    root = HOME / "attachments"
    cutoff = None if keep_days is None else time.time() - keep_days * 86400
    files, size = [], 0
    if root.is_dir():
        for dirpath, _dirs, names in os.walk(root, followlinks=False):
            for n in names:
                p = Path(dirpath) / n
                st = os.lstat(p)
                if cutoff is None or st.st_mtime < cutoff:
                    files.append(p)
                    size += st.st_size
    if not dry_run:
        for p in files:
            p.unlink()
        for dirpath, dirs, names in os.walk(root, topdown=False, followlinks=False):  # drop emptied folders
            if Path(dirpath) != root and not os.listdir(dirpath):
                os.rmdir(dirpath)
    return {"files": len(files), "bytes": size}


# ------------------------------------------------------------------ automatic retention
RETENTION_ENV = "OUTLOOK_WEB_MCP_KEEP_DAYS"
RETENTION_EVERY = 20 * 3600  # run the cleanup at most about once a day, however often poll runs


def retention_days() -> int | None:
    """Days of mail to keep, from OUTLOOK_WEB_MCP_KEEP_DAYS. Unset or empty means keep everything.
    A bad value is an error, never "delete everything"."""
    raw = os.environ.get(RETENTION_ENV, "").strip()
    if not raw:
        return None
    if not raw.isdigit() or int(raw) < 1:
        raise ValueError(f"{RETENTION_ENV} must be a whole number of days, 1 or more (got {raw!r})")
    return int(raw)


def apply_retention(force: bool = False) -> dict | None:
    """Delete mail and saved attachments older than OUTLOOK_WEB_MCP_KEEP_DAYS. Returns None when retention is
    off or already ran recently; otherwise what was deleted."""
    days = retention_days()
    if days is None:
        return None
    con = connect()
    last = float(kv_get(con, "last_retention", 0) or 0)
    if not force and time.time() - last < RETENTION_EVERY:
        con.close()
        return None
    con.close()
    result = {"keep_days": days, "mail": purge_mail(days), "attachments": purge_attachments(days)}
    con = connect()
    kv_set(con, "last_retention", time.time())
    con.commit()
    con.close()
    return result
