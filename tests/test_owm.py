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


if __name__ == "__main__":
    unittest.main()
