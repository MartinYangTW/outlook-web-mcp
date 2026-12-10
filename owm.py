#!/usr/bin/env python3
"""outlook-web-mcp CLI — read/write a Microsoft 365 mailbox via Outlook on the web.

  login       sign in once in a browser (you complete MFA); the session profile is kept locally
  token       refresh bearer tokens headless (prints metadata only, never the token)
  keepalive   keep ONE browser open on Outlook and harvest the tokens it renews (see README)
  probe       refresh, then report which REST backend answers (outlook / graph)
  poll        fetch new inbox mail into the local store (no notifications)
  backfill    store older inbox + sent mail (paged)
  search      full-text search the local store; show / recent / sent / thread
  calendar    read upcoming calendar events (live)
  reply       create a reply DRAFT (does not send); compose creates a new mail draft
  send-draft  send an existing draft (requires --yes)
  status      store size, token validity
  --self-test
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime, timedelta, timezone

import owmcore as oc


def out(o):
    print(json.dumps(o, ensure_ascii=False, indent=2, default=str))


def ensure_token(backend: str) -> bool:
    try:
        oc._bearer(backend)
        return True
    except oc.AuthError:
        pass
    import session
    session.refresh()
    try:
        oc._bearer(backend)
        return True
    except oc.AuthError:
        return False


def pick_backend(con) -> str:
    return oc.kv_get(con, "backend", "") or "outlook"


def cmd_probe(a):
    import session
    r = session.refresh(probe=True)
    res = {"state": r["state"], "tokens": r["tokens"], "backends": {}}
    for b in oc.BACKENDS:
        try:
            oc.api_get(b, "/me/mailfolders/inbox/messages", {"$top": "1", "$select": "id"})
            res["backends"][b] = "ok"
        except Exception as e:
            res["backends"][b] = f"{type(e).__name__}: {e}"[:120]
    good = [b for b, v in res["backends"].items() if v == "ok"]
    if good:
        con = oc.connect()
        oc.kv_set(con, "backend", good[0])
        con.commit()
    res["selected"] = good[0] if good else None
    out(res)
    return 0 if good else 1


def cmd_poll(a):
    try:
        oc.retention_days()
    except ValueError as e:
        out({"ok": False, "error": str(e)})
        return 2
    con = oc.connect()
    backend = a.backend or pick_backend(con)
    if not ensure_token(backend):
        out({"ok": False, "error": "no valid token (need login?)"})
        return 1
    since = oc.kv_get(con, "last_received")
    try:
        msgs = oc.fetch_since(backend, since, top=50 if since is None else 100)
    except oc.AuthError as e:
        out({"ok": False, "error": str(e)})
        return 1
    new = 0
    for m in sorted(msgs, key=lambda x: x["received"]):
        new += bool(oc.insert(con, m))
    if msgs:
        oc.kv_set(con, "last_received", max(m["received"] for m in msgs))
    try:
        last_sent = oc.kv_get(con, "last_sent")
        sent = oc.fetch_since(backend, last_sent, top=50 if last_sent is None else 100, folder="sentitems")
        for m in sorted(sent, key=lambda x: x["received"]):
            oc.insert(con, m)
        if sent:
            oc.kv_set(con, "last_sent", max(m["received"] for m in sent))
    except Exception as e:
        print(f"warning: sent sync failed: {type(e).__name__}", file=sys.stderr)
    con.commit()
    con.close()
    res = {"ok": True, "backend": backend, "fetched": len(msgs), "new": new}
    ret = oc.apply_retention()
    if ret:
        res["retention"] = ret
    out(res)
    return 0


def cmd_backfill(a):
    con = oc.connect()
    backend = pick_backend(con)
    if not ensure_token(backend):
        out({"ok": False, "error": "no valid token (need login?)"})
        return 1
    since = (datetime.now(timezone.utc) - timedelta(days=a.days)).strftime("%Y-%m-%dT%H:%M:%SZ")
    res = {}
    for folder in ("inbox", "sentitems"):
        seen = new = 0
        for m in oc.fetch_range(backend, folder, since):
            seen += 1
            new += bool(oc.insert(con, m))
            if seen % 500 == 0:
                con.commit()
        res[folder] = {"seen": seen, "new": new}
    con.commit()
    out({"ok": True, "since": since, **res})
    return 0


def cmd_calendar(a):
    con = oc.connect()
    backend = pick_backend(con)
    if not ensure_token(backend):
        out({"ok": False, "error": "no valid token (need login?)"})
        return 1
    now = datetime.now(timezone.utc)
    start = (now - timedelta(days=a.past)).strftime("%Y-%m-%dT%H:%M:%SZ")
    end = (now + timedelta(days=a.days)).strftime("%Y-%m-%dT%H:%M:%SZ")
    try:
        events = oc.fetch_calendar(backend, start, end)
    except oc.AuthError as e:
        out({"ok": False, "error": str(e)})
        return 1
    out({"ok": True, "start": start, "end": end, "count": len(events), "events": events})
    return 0


def row(r, body=False):
    d = {k: r[k] for k in ("id", "received", "from_name", "from_addr", "to_addr", "subject", "preview",
                           "has_att", "is_read", "flag", "web_link")}
    if body:
        d["body"] = r["body"]
    return d


def cmd_query(a):
    con = oc.connect(readonly=True)
    if a.cmd == "search":
        out([row(r) for r in oc.search(con, a.query, a.sender, a.since, a.limit, a.folder, a.to)])
    elif a.cmd == "sent":
        out([row(r) for r in oc.search(con, a.query, "", a.since, a.limit, "sentitems", a.to)])
    elif a.cmd == "recent":
        since = (datetime.now(timezone.utc) - timedelta(days=a.days)).strftime("%Y-%m-%dT%H:%M:%SZ")
        out([row(r) for r in oc.search(con, since=since, limit=a.limit, folder="inbox")])
    elif a.cmd == "show":
        r = con.execute("SELECT * FROM messages WHERE id=?", (a.id,)).fetchone()
        out(row(r, True) if r else {"error": "not found"})
    elif a.cmd == "thread":
        r = con.execute("SELECT conv_id FROM messages WHERE id=?", (a.id,)).fetchone()
        if not r or not r["conv_id"]:
            out({"error": "not found or no conversation id"})
        else:
            rows = con.execute("SELECT * FROM messages WHERE conv_id=? ORDER BY received", (r["conv_id"],)).fetchall()
            out([dict(row(x, True), folder=x["folder"]) for x in rows])
    return 0


def cmd_reply(a):
    con = oc.connect()
    backend = pick_backend(con)
    if not ensure_token(backend):
        out({"ok": False, "error": "no valid token (need login?)"})
        return 1
    text = open(a.text_file).read() if a.text_file else a.text
    if not text:
        out({"ok": False, "error": "give --text or --text-file"})
        return 2
    d = oc.create_reply_draft(backend, a.id, text, a.all)
    out({"ok": True, "draft": d, "note": "draft only; send with: owm send-draft <draft_id> --yes"})
    return 0


def cmd_compose(a):
    con = oc.connect()
    backend = pick_backend(con)
    if not ensure_token(backend):
        out({"ok": False, "error": "no valid token (need login?)"})
        return 1
    text = open(a.text_file).read() if a.text_file else a.text
    d = oc.create_new_draft(backend, a.to, a.subject, text, a.cc)
    out({"ok": True, "draft": d, "readback": oc.read_draft(backend, d["draft_id"]),
         "note": "draft only; send with: owm send-draft <draft_id> --yes"})
    return 0


def cmd_send_draft(a):
    if not a.yes:
        out({"ok": False, "error": "refusing to send without --yes (this sends a real email)"})
        return 2
    con = oc.connect()
    backend = pick_backend(con)
    if not ensure_token(backend):
        out({"ok": False, "error": "no valid token (need login?)"})
        return 1
    oc.send_draft(backend, a.draft_id)
    out({"ok": True, "sent": a.draft_id})
    return 0


def cmd_logout(a):
    import session
    if session.keepalive_running():
        out({"ok": False, "error": "a keepalive browser is running and owns the profile; stop it first"})
        return 2
    if not a.yes:
        out({"ok": False, "would_remove": [p.name for p in oc.logout_targets()],
             "error": "nothing removed; add --yes to delete the local sign-in"})
        return 2
    out({"ok": True, "removed": oc.remove_session_files()})
    return 0


def cmd_purge(a):
    if a.keep_days is not None and a.keep_days < 0:
        out({"ok": False, "error": "--keep-days must be 0 or more"})
        return 2
    if not a.yes:
        out({"ok": False, "would_delete": {"mail": oc.purge_mail(a.keep_days, dry_run=True),
                                           "attachments": oc.purge_attachments(a.keep_days, dry_run=True)},
             "error": "nothing deleted; add --yes"})
        return 2
    out({"ok": True, "deleted": {"mail": oc.purge_mail(a.keep_days), "attachments": oc.purge_attachments(a.keep_days)}})
    return 0


def cmd_keepalive_log(a):
    """Print one line about the keepalive browser."""
    print(oc.keepalive_line())
    return 0


def cmd_status(a):
    con = oc.connect()
    n = con.execute("SELECT count(*) c FROM messages").fetchone()["c"]
    try:
        keep = oc.retention_days()
    except ValueError as e:
        keep = f"invalid: {e}"
    out({"messages": n, "backend": pick_backend(con), "last_received": oc.kv_get(con, "last_received"),
         "keep_days": keep, "tokens": oc.token_status(),
         "audiences": oc.audience_status()})
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--self-test", action="store_true")
    ap.add_argument("--version", action="version", version=f"outlook-web-mcp {oc.__version__}")
    sub = ap.add_subparsers(dest="cmd")
    sub.add_parser("login")
    p = sub.add_parser("token", help="refresh tokens headless; --aud picks which audiences must come back")
    p.add_argument("--aud", choices=["outlook", "graph", "all"], default="outlook",
                   help="outlook (mail, default), graph (Teams, used by teams-web-mcp) or all")
    p = sub.add_parser("token-check", help="exit 1 if a wanted audience has no valid token (for cron; refreshes nothing)")
    p.add_argument("--aud", choices=["outlook", "graph", "all"], default="all")
    p = sub.add_parser("logout", help="delete the local sign-in (tokens, cookies, browser profile); needs --yes")
    p.add_argument("--yes", action="store_true")
    p = sub.add_parser("purge", help="delete stored mail and saved attachments; --keep-days N keeps newer ones; needs --yes")
    p.add_argument("--keep-days", type=int, default=None)
    p.add_argument("--yes", action="store_true")
    p = sub.add_parser("keepalive")
    p.add_argument("--interval", type=int, default=30)
    sub.add_parser("probe")
    p = sub.add_parser("poll")
    p.add_argument("--backend", choices=list(oc.BACKENDS))
    p = sub.add_parser("backfill")
    p.add_argument("--days", type=int, default=90)
    p = sub.add_parser("calendar")
    p.add_argument("--days", type=int, default=14)
    p.add_argument("--past", type=int, default=0)
    p = sub.add_parser("search")
    p.add_argument("query", nargs="?", default="")
    p.add_argument("--sender", default="")
    p.add_argument("--since", default="")
    p.add_argument("--limit", type=int, default=20)
    p.add_argument("--folder", default="", choices=["", "inbox", "sentitems"])
    p.add_argument("--to", default="")
    p = sub.add_parser("sent")
    p.add_argument("query", nargs="?", default="")
    p.add_argument("--to", default="")
    p.add_argument("--since", default="")
    p.add_argument("--limit", type=int, default=20)
    p = sub.add_parser("recent")
    p.add_argument("--days", type=int, default=3)
    p.add_argument("--limit", type=int, default=30)
    p = sub.add_parser("show")
    p.add_argument("id")
    p = sub.add_parser("thread")
    p.add_argument("id")
    p = sub.add_parser("reply")
    p.add_argument("id")
    p.add_argument("--text", default="")
    p.add_argument("--text-file")
    p.add_argument("--all", action="store_true")
    p = sub.add_parser("compose")
    p.add_argument("--to", nargs="+", required=True)
    p.add_argument("--cc", nargs="*", default=[])
    p.add_argument("--subject", required=True)
    p.add_argument("--text", default="")
    p.add_argument("--text-file")
    p = sub.add_parser("send-draft")
    p.add_argument("draft_id")
    p.add_argument("--yes", action="store_true")
    sub.add_parser("status")
    sub.add_parser("keepalive-log")
    a = ap.parse_args(argv)
    if a.self_test:
        import subprocess
        return subprocess.run([sys.executable, "-m", "unittest", "discover", "-s",
                               str(oc.Path(__file__).parent / "tests")]).returncode
    if a.cmd == "login":
        import session
        r = session.login()
        out(r)
        return 0 if r["ok"] else 1
    if a.cmd == "keepalive":
        import session
        return session.keepalive(a.interval)
    if a.cmd == "token":
        import session
        want = tuple(oc.KNOWN_AUDIENCES) if a.aud == "all" else (a.aud,)
        r = session.refresh(want=want)
        r["audiences"] = oc.audience_status()  # every known audience, not only what this run captured
        out(r)
        return 0 if r["state"] == "ok" else 1
    if a.cmd == "token-check":
        want = list(oc.KNOWN_AUDIENCES) if a.aud == "all" else [a.aud]
        st = oc.audience_status()
        bad = [w for w in want if not st[w]["valid"]]
        out({"ok": not bad, "invalid": bad, "audiences": st})
        return 1 if bad else 0
    dispatch = {"probe": cmd_probe, "poll": cmd_poll, "backfill": cmd_backfill, "calendar": cmd_calendar,
                "reply": cmd_reply, "compose": cmd_compose, "send-draft": cmd_send_draft, "status": cmd_status,
                "keepalive-log": cmd_keepalive_log,
                "logout": cmd_logout, "purge": cmd_purge}
    if a.cmd in dispatch:
        return dispatch[a.cmd](a)
    if a.cmd in ("search", "sent", "recent", "show", "thread"):
        return cmd_query(a)
    ap.print_help()
    return 2


if __name__ == "__main__":
    sys.exit(main())
