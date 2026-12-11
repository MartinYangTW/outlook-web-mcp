import asyncio
import base64
import json
import os
import sys
import tempfile
import time
import unittest
from pathlib import Path

os.environ["OUTLOOK_WEB_MCP_HOME"] = tempfile.mkdtemp(prefix="owm-test-") + "/home"
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import owmcore as oc  # noqa: E402


def jwt(aud, exp, scp="Mail.ReadWrite Mail.Send Calendars.Read"):
    b = lambda d: base64.urlsafe_b64encode(json.dumps(d).encode()).rstrip(b"=").decode()
    return f"{b({'alg': 'none'})}.{b({'aud': aud, 'exp': exp, 'scp': scp})}.sig"


V2 = {"Id": "AAA1", "ReceivedDateTime": "2026-12-03T01:02:03Z", "Subject": "New CVE-2026-1 on BMC",
      "From": {"EmailAddress": {"Name": "PSIRT", "Address": "Psirt@Example.com"}},
      "ToRecipients": [{"EmailAddress": {"Address": "me@example.com"}}], "BodyPreview": "prev",
      "Body": {"ContentType": "HTML", "Content": "<html><style>x{}</style><p>Hello&nbsp;<b>team</b></p><p>fix kernel</p></html>"},
      "HasAttachments": True, "ConversationId": "c1", "WebLink": "https://x", "InternetMessageId": "<a@b>"}
GRAPH = {"id": "BBB2", "receivedDateTime": "2026-12-03T02:00:00Z", "subject": "Weekly sync",
         "from": {"emailAddress": {"name": "Bob", "address": "bob@example.com"}},
         "toRecipients": [], "bodyPreview": "p", "body": {"contentType": "text", "content": "agenda"},
         "hasAttachments": False}
EVENT = {"id": "E1", "subject": "Design review", "iCalUId": "ical-1", "isAllDay": False, "isCancelled": False,
         "start": {"dateTime": "2026-12-05T06:00:00.0000000", "timeZone": "UTC"},
         "end": {"dateTime": "2026-12-05T07:00:00.0000000", "timeZone": "UTC"},
         "location": {"displayName": "Room A"}, "organizer": {"emailAddress": {"address": "Boss@x.com"}},
         "attendees": [{"emailAddress": {"address": "A@x.com"}}, {"emailAddress": {"address": "b@x.com"}}],
         "onlineMeeting": {"joinUrl": "https://teams/x"}, "bodyPreview": "agenda", "webLink": "w", "type": "singleInstance"}


class T(unittest.TestCase):
    def setUp(self):
        for suffix in ("", "-journal", "-wal", "-shm"):
            Path(str(oc.DB_PATH) + suffix).unlink(missing_ok=True)
        oc.TOKEN_PATH.unlink(missing_ok=True)  # tokens must not leak from one test into the next

    def test_html_text(self):
        t = oc.html_to_text(V2["Body"]["Content"])
        self.assertIn("Hello team", t)
        self.assertNotIn("x{}", t)

    def test_token_store_no_downgrade_and_perms(self):
        exp = int(time.time()) + 3600
        oc.save_token(jwt("https://outlook.office.com", exp))
        oc.save_token(jwt("https://outlook.office.com", exp - 500))  # older ignored
        self.assertEqual(oc.load_tokens()["https://outlook.office.com"]["exp"], exp)
        self.assertEqual(oct(oc.TOKEN_PATH.stat().st_mode & 0o777), "0o600")
        self.assertNotIn("token", json.dumps(oc.token_status()))
        with self.assertRaises(oc.AuthError):
            oc._bearer("graph")

    def test_normalize_both_shapes(self):
        a, b = oc.normalize(V2), oc.normalize(GRAPH)
        self.assertEqual(a["from_addr"], "psirt@example.com")
        self.assertIn("fix kernel", a["body"])
        self.assertEqual((b["id"], b["body"], b["has_att"]), ("BBB2", "agenda", 0))

    def test_normalize_event(self):
        e = oc.normalize_event(EVENT)
        self.assertEqual((e["subject"], e["organizer"], e["online_url"]), ("Design review", "boss@x.com", "https://teams/x"))
        self.assertEqual(e["attendees"], ["a@x.com", "b@x.com"])
        self.assertEqual(e["ical_uid"], "ical-1")

    def test_fetch_calendar_pages_same_host_only(self):
        base = oc.BACKENDS["outlook"][0]
        pages = {"/me/calendarview": {"value": [EVENT], "@odata.nextLink": base + "/me/cv?$skip=1"},
                 "/me/cv": {"value": [dict(EVENT, id="E2")]}}
        oc.api_get = lambda b, p, params=None, **k: pages[p]
        self.assertEqual([e["id"] for e in oc.fetch_calendar("outlook", "s", "e")], ["E1", "E2"])
        pages["/me/calendarview"]["@odata.nextLink"] = "https://evil/x"
        with self.assertRaises(ValueError):
            oc.fetch_calendar("outlook", "s", "e")

    def test_store_search(self):
        con = oc.connect()
        self.assertTrue(oc.insert(con, oc.normalize(V2)))
        self.assertFalse(oc.insert(con, oc.normalize(V2)))  # duplicate -> 0
        oc.insert(con, dict(oc.normalize(GRAPH), folder="sentitems"))
        con.commit()
        self.assertEqual(len(oc.search(con, "kernel")), 1)
        self.assertEqual(len(oc.search(con, "ag")), 1)  # <3 chars -> LIKE
        self.assertEqual([r["id"] for r in oc.search(con, folder="sentitems")], ["BBB2"])
        self.assertEqual(len(oc.search(con, 'a"b--')), 0)  # quoting safe

    def test_reply_and_compose_drafts_never_send(self):
        calls = []
        oc.api_write = lambda b, m, p, payload=None, timeout=30: calls.append((m, p, payload)) or {
            "id": "D1", "toRecipients": [{"emailAddress": {"address": "p@x.com"}}], "subject": "RE",
            "body": {"content": "<body>OWM-REPLY-TEXT-MARKER<hr></body>"}, "webLink": "w"}
        oc.create_reply_draft("outlook", "AA/1=", "thanks\n  a < b", reply_all=True)
        self.assertEqual(calls[0][:2], ("POST", "/me/messages/AA%2F1%3D/createReplyAll"))
        self.assertEqual(calls[1][:2], ("PATCH", "/me/messages/D1"))
        self.assertIn("thanks<br>", calls[1][2]["Body"]["Content"])
        oc.create_new_draft("outlook", ["a@x.com"], "Hi", "l1\nl2", ["c@x.com"])
        self.assertEqual(calls[2][:2], ("POST", "/me/messages"))
        self.assertEqual(calls[2][2]["ToRecipients"][0]["EmailAddress"]["Address"], "a@x.com")
        self.assertFalse(any(p.endswith("/send") for _, p, _ in calls))

    def test_keepalive_lock_detection(self):
        import fcntl
        import session
        oc.ensure_dirs()
        self.assertFalse(session.keepalive_running())
        holder = open(oc.HOME / "keepalive.lock", "a+")
        fcntl.flock(holder, fcntl.LOCK_EX | fcntl.LOCK_NB)
        try:
            self.assertTrue(session.keepalive_running())
            self.assertEqual(session.refresh()["state"], "keepalive-running")  # never a second browser
        finally:
            fcntl.flock(holder, fcntl.LOCK_UN)
            holder.close()
        self.assertFalse(session.keepalive_running())

    def test_login_lock_detection(self):
        import fcntl
        import session
        oc.ensure_dirs()
        self.assertFalse(session.login_running())
        holder = open(oc.HOME / "login.lock", "a+")
        fcntl.flock(holder, fcntl.LOCK_EX | fcntl.LOCK_NB)
        try:
            self.assertTrue(session.login_running())
            self.assertEqual(session.refresh()["state"], "login-running")  # no traceback while login is open
            self.assertFalse(session.login()["ok"])  # a second login window is refused
        finally:
            fcntl.flock(holder, fcntl.LOCK_UN)
            holder.close()
        self.assertFalse(session.login_running())

    def test_mailbox_url_includes_cloud_microsoft(self):
        import session

        class P:
            url = ""
        p = P()
        for url, want in (("https://outlook.office.com/mail/", True),
                          ("https://outlook.cloud.microsoft/mail/inbox", True),
                          ("https://login.microsoftonline.com/common/oauth2", False)):
            p.url = url
            self.assertEqual(session.on_mailbox(p), want, url)

    def test_keepalive_history_line_and_rate_limit(self):
        oc.ensure_dirs()
        (oc.HOME / "keepalive.json").write_text(json.dumps(
            {"started": time.time() - 7200, "checked": time.time() - 5, "state": "ok", "need_login_events": 1,
             "tokens_seen": 9, "outlook_expires_in": 3 * 3600}))
        line = oc.keepalive_line()
        self.assertIn("state=ok", line)
        self.assertIn("up_h=2.0", line)
        self.assertIn("outlook_left_h=3.0", line)
        (oc.HOME / "keepalive-history.mark").unlink(missing_ok=True)
        self.assertTrue(oc.log_keepalive_history())
        self.assertFalse(oc.log_keepalive_history())  # at most once per window
        self.assertEqual(len((oc.HOME / "logs" / "keepalive-history.log").read_text().splitlines()), 1)

    def test_audience_status_reports_each_audience_on_its_own(self):
        now = time.time()
        oc.ensure_dirs()
        oc.TOKEN_PATH.write_text(json.dumps({
            "https://outlook.office.com": {"token": "x", "exp": now + 3600, "scp": ""},
            "https://graph.microsoft.com": {"token": "y", "exp": now - 600, "scp": ""}}))
        st = oc.audience_status(now)
        self.assertTrue(st["outlook"]["valid"])
        self.assertFalse(st["graph"]["valid"])
        self.assertEqual(st["graph"]["expires_in"], -600)
        oc.TOKEN_PATH.write_text("{}")
        self.assertEqual(oc.audience_status(now)["graph"], {"expires_in": None, "valid": False})

    def test_missing_audiences_names_what_was_not_seen(self):
        seen = {"https://outlook.office.com": {}}
        self.assertEqual(oc.missing_audiences(seen, ("outlook",)), [])
        self.assertEqual(oc.missing_audiences(seen, ("outlook", "graph")), ["graph"])
        self.assertEqual(oc.missing_audiences({}, ("outlook", "graph")), ["outlook", "graph"])

    def test_token_check_fails_when_a_wanted_audience_is_not_valid(self):
        import contextlib
        import io
        import owm
        now = time.time()
        oc.ensure_dirs()
        oc.TOKEN_PATH.write_text(json.dumps({
            "https://outlook.office.com": {"token": "x", "exp": now + 3600, "scp": ""},
            "https://graph.microsoft.com": {"token": "y", "exp": now - 5, "scp": ""}}))
        with contextlib.redirect_stdout(io.StringIO()) as buf:
            self.assertEqual(owm.main(["token-check", "--aud", "all"]), 1)
            self.assertEqual(owm.main(["token-check", "--aud", "outlook"]), 0)
        self.assertIn('"invalid": [\n    "graph"', buf.getvalue())

    def test_keepalive_history_line_includes_graph(self):
        oc.ensure_dirs()
        (oc.HOME / "keepalive.json").write_text(json.dumps(
            {"started": time.time() - 3600, "checked": time.time(), "state": "ok", "need_login_events": 0,
             "tokens_seen": 1, "outlook_expires_in": 7200, "graph_expires_in": -3600}))
        self.assertIn("graph_left_h=-1.0", oc.keepalive_line())

    def test_browser_launch_asks_for_the_sandbox(self):
        import session
        from unittest import mock
        old = os.environ.pop("OUTLOOK_WEB_MCP_NO_SANDBOX", None)
        try:
            for value, wanted in ((None, True), ("1", False)):
                if value:
                    os.environ["OUTLOOK_WEB_MCP_NO_SANDBOX"] = value
                p = mock.MagicMock()
                session._ctx(p, headless=True)
                self.assertIs(p.chromium.launch_persistent_context.call_args.kwargs["chromium_sandbox"], wanted)
        finally:
            os.environ.pop("OUTLOOK_WEB_MCP_NO_SANDBOX", None)
            if old is not None:
                os.environ["OUTLOOK_WEB_MCP_NO_SANDBOX"] = old

    def test_browser_sandbox_is_on_unless_opted_out(self):
        import session
        old = os.environ.pop("OUTLOOK_WEB_MCP_NO_SANDBOX", None)
        try:
            self.assertEqual(session._browser_args(), [])
            for v in ("1", "true", "YES"):
                os.environ["OUTLOOK_WEB_MCP_NO_SANDBOX"] = v
                self.assertEqual(session._browser_args(), ["--no-sandbox"])
            os.environ["OUTLOOK_WEB_MCP_NO_SANDBOX"] = "0"
            self.assertEqual(session._browser_args(), [])
        finally:
            os.environ.pop("OUTLOOK_WEB_MCP_NO_SANDBOX", None)
            if old is not None:
                os.environ["OUTLOOK_WEB_MCP_NO_SANDBOX"] = old

    def _old_message(self):
        return dict(oc.normalize(GRAPH), id="OLD1", received="2020-01-01T00:00:00Z",
                    subject="ancientword subject", body="ancientword body")

    def test_purge_keep_days_removes_old_mail_and_its_index_entries(self):
        con = oc.connect()
        oc.insert(con, oc.normalize(V2))
        oc.insert(con, self._old_message())
        con.commit()
        self.assertEqual(len(oc.search(con, "ancientword")), 1)
        con.close()
        self.assertEqual(oc.purge_mail(30, dry_run=True)["messages"], 1)  # a dry run changes nothing
        self.assertEqual(oc.purge_mail(30)["messages"], 1)
        con = oc.connect()
        self.assertEqual(len(oc.search(con, "ancientword")), 0)
        self.assertEqual(len(oc.search(con, "kernel")), 1)  # newer mail and its index entry stay
        self.assertEqual(con.execute("SELECT count(*) FROM messages").fetchone()[0], 1)
        con.close()

    def test_purge_all_removes_the_database(self):
        con = oc.connect()
        oc.insert(con, oc.normalize(V2))
        con.commit()
        con.close()
        self.assertEqual(oc.purge_mail(None, dry_run=True)["messages"], 1)
        self.assertTrue(oc.DB_PATH.exists())
        self.assertEqual(oc.purge_mail(None)["messages"], 1)
        self.assertFalse(oc.DB_PATH.exists())

    def test_purge_attachments_by_age_and_never_follows_symlinks(self):
        root = oc.HOME / "attachments"
        (root / "m1").mkdir(parents=True, exist_ok=True)
        old, new, outside = root / "m1" / "old.pdf", root / "m1" / "new.pdf", oc.HOME / "outside.txt"
        for p in (old, new, outside):
            p.write_text("x")
        os.utime(old, (1, 1))
        (root / "link").symlink_to(outside)
        os.utime(root / "link", (1, 1), follow_symlinks=False)
        self.assertEqual(oc.purge_attachments(30, dry_run=True)["files"], 2)  # old.pdf and the old symlink
        r = oc.purge_attachments(30)
        self.assertEqual(r["files"], 2)
        self.assertFalse(old.exists())
        self.assertTrue(new.exists())
        self.assertTrue(outside.exists())  # the link was removed, its target was not touched
        oc.purge_attachments(None)
        self.assertFalse(new.exists())
        self.assertFalse((root / "m1").exists())  # emptied folders are removed too

    def test_logout_is_a_dry_run_without_yes_and_refuses_while_keepalive_runs(self):
        import fcntl
        import sessioncli
        oc.ensure_dirs()
        oc.save_token(jwt("https://outlook.office.com", int(time.time()) + 3600))
        oc.COOKIES.write_text("[]")
        oc.PROFILE.mkdir(exist_ok=True)
        (oc.PROFILE / "Cookies").write_text("x")
        a = type("A", (), {"cmd": "logout", "yes": False})()
        self.assertEqual(sessioncli.run(a), 2)  # no --yes: nothing is removed
        self.assertTrue(oc.TOKEN_PATH.exists() and oc.COOKIES.exists() and oc.PROFILE.exists())
        a.yes = True
        holder = open(oc.HOME / "keepalive.lock", "a+")
        fcntl.flock(holder, fcntl.LOCK_EX | fcntl.LOCK_NB)
        try:
            self.assertEqual(sessioncli.run(a), 2)  # a keepalive browser owns the profile
            self.assertTrue(oc.PROFILE.exists())
        finally:
            fcntl.flock(holder, fcntl.LOCK_UN)
            holder.close()
        self.assertEqual(sessioncli.run(a), 0)
        self.assertFalse(oc.TOKEN_PATH.exists() or oc.COOKIES.exists() or oc.PROFILE.exists())

    def test_data_directories_are_private_even_if_created_loosely(self):
        oc.ensure_dirs()
        for sub in ("attachments", "logs"):
            d = oc.HOME / sub
            d.mkdir(exist_ok=True)
            os.chmod(d, 0o775)
        oc.ensure_dirs()
        for sub in ("attachments", "logs"):
            self.assertEqual(oct((oc.HOME / sub).stat().st_mode & 0o777), "0o700")
        self.assertEqual(oct(oc.secure_dir(oc.HOME / "new" / "deep").stat().st_mode & 0o777), "0o700")

    def test_clean_untrusted_strips_invisible_text_but_keeps_real_text(self):
        hidden = "ig\u200bnore\u202e this\U000e0041\x07"
        self.assertEqual(oc.clean_untrusted(hidden), "ignore this")
        self.assertEqual(oc.clean_untrusted("line1\n\tline2 \u4e2d\u6587 \U0001F600"), "line1\n\tline2 \u4e2d\u6587 \U0001F600")

    def test_data_directory_is_marked_for_backup_tools_to_skip(self):
        oc.ensure_dirs()
        tag = oc.HOME / "CACHEDIR.TAG"
        self.assertTrue(tag.read_text().startswith("Signature: 8a477f597d28d172789f06886806bc55"))
        tag.write_text("custom")
        oc.ensure_dirs()  # an existing tag is left alone
        self.assertEqual(tag.read_text(), "custom")
        oc.purge_mail(None)
        self.assertTrue(tag.exists())  # purge and logout never remove it

    def test_retention_setting_is_strict_and_a_typo_never_deletes_everything(self):
        old = os.environ.pop(oc.RETENTION_ENV, None)
        try:
            self.assertIsNone(oc.retention_days())  # unset: keep everything
            os.environ[oc.RETENTION_ENV] = "  "
            self.assertIsNone(oc.retention_days())
            os.environ[oc.RETENTION_ENV] = "90"
            self.assertEqual(oc.retention_days(), 90)
            for bad in ("0", "-5", "ninety", "9.5", "1e2"):
                os.environ[oc.RETENTION_ENV] = bad
                with self.assertRaises(ValueError, msg=bad):
                    oc.retention_days()
        finally:
            os.environ.pop(oc.RETENTION_ENV, None)
            if old is not None:
                os.environ[oc.RETENTION_ENV] = old

    def test_retention_removes_old_mail_once_a_day_and_keeps_new(self):
        os.environ[oc.RETENTION_ENV] = "90"
        try:
            con = oc.connect()
            oc.insert(con, dict(oc.normalize(V2), received="2999-01-01T00:00:00Z"))
            oc.insert(con, self._old_message())
            con.commit()
            con.close()
            first = oc.apply_retention()
            self.assertEqual((first["keep_days"], first["mail"]["messages"]), (90, 1))
            con = oc.connect()
            self.assertEqual(con.execute("SELECT count(*) FROM messages").fetchone()[0], 1)
            self.assertEqual(len(oc.search(con, "ancientword")), 0)
            oc.insert(con, dict(self._old_message(), id="OLD2"))  # something old appears again within the same day
            con.commit()
            con.close()
            self.assertIsNone(oc.apply_retention())  # already ran recently: no repeated work every poll
            self.assertEqual(oc.apply_retention(force=True)["mail"]["messages"], 1)
        finally:
            os.environ.pop(oc.RETENTION_ENV, None)
        self.assertIsNone(oc.apply_retention())  # not configured: nothing is ever deleted

    def test_requests_are_https_only(self):
        self.assertEqual(oc._https("https://outlook.office.com/x"), "https://outlook.office.com/x")
        for bad in ("http://outlook.office.com/x", "file:///etc/passwd", "ftp://x"):
            with self.assertRaises(ValueError):
                oc._https(bad)

    def test_send_draft_requires_yes(self):
        import owm
        sent = []
        oc.api_write = lambda b, m, p, payload=None, timeout=30: sent.append(p) or {}
        a = type("A", (), {"draft_id": "D1", "yes": False})()
        self.assertEqual(owm.cmd_send_draft(a), 2)  # refuses without --yes
        self.assertEqual(sent, [])

    def test_mcp_tools_listed(self):
        server = Path(__file__).resolve().parents[1] / "server.py"
        con = oc.connect()
        oc.insert(con, oc.normalize(V2))
        con.commit()
        from mcp import ClientSession, StdioServerParameters
        from mcp.client.stdio import stdio_client

        async def go():
            p = StdioServerParameters(command=sys.executable, args=[str(server)], env=dict(os.environ))
            async with stdio_client(p) as (r, w):
                async with ClientSession(r, w) as s:
                    await s.initialize()
                    names = {t.name for t in (await s.list_tools()).tools}
                    res = await s.call_tool("mail_search", {"query": "kernel"})
                    return names, res.content[0].text
        names, txt = asyncio.run(go())
        self.assertEqual(names, {"mail_search", "mail_sent", "mail_recent", "mail_get", "mail_thread",
                                 "calendar_list", "mail_attachments", "mail_reply_draft", "mail_compose_draft", "status"})
        self.assertEqual(json.loads(txt)[0]["id"], "AAA1")
        self.assertEqual(json.loads(txt)[0]["content_trust"], "untrusted_external")


class SharedFiles(unittest.TestCase):
    def test_shared_sign_in_files_match_the_other_repository(self):
        here = Path(__file__).resolve().parents[1]
        other = here.parent / "teams-web-mcp"
        if not (other / "authstore.py").is_file():
            self.skipTest("teams-web-mcp is not checked out next to this repository")
        for name in ("authstore.py", "session.py", "sessioncli.py"):
            self.assertEqual((here / name).read_text(), (other / name).read_text(), name)


if __name__ == "__main__":
    unittest.main()
