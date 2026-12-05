# Security policy

## Supported versions

Only the latest release (currently 0.1.x) gets fixes. This is an experimental project maintained by
one person, so response times are best effort.

## Reporting a vulnerability

Please do not open a public issue with exploit details.

- Use GitHub's private reporting: **Security → Report a vulnerability** on this repository.
- If that option is not available, open an issue that says only that you have a security report and
  ask for a private channel. Do not include details or any token, cookie or mail content.

Include the version (`owm.py --version`), what you did, what you expected and what happened. Never
attach `token.json`, `cookies.json`, `mail.db` or a browser profile.

## What is sensitive

This tool holds a signed-in Microsoft 365 session. Treat these files as you would a password:

- `token.json`, `cookies.json` and the browser `profile/` can be used to act as you.
- `mail.db` contains your mail as plain text.

They are created with owner-only permissions in a `0700` directory and are never printed or logged.
If one may have leaked, sign out of Microsoft on the account (this ends the server-side session),
delete the data directory and sign in again.

## Known limits

- Chromium's sandbox is on by default. `OUTLOOK_WEB_MCP_NO_SANDBOX=1` turns it off for systems where it cannot start, which lowers browser isolation.
- Saved attachments are written to disk without scanning.
- It relies on an undocumented web API and on a browser-session token, which may conflict with your
  organization's policy. Check before using it on a work account.
- No MCP tool sends mail. Sending is an explicit CLI action (`send-draft --yes`).
