# Changelog

All notable changes are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/),
and versions follow [Semantic Versioning](https://semver.org/). Before 1.0.0 anything may change.

## Unreleased

- Fix: Chromium's sandbox was in fact off, because Playwright adds `--no-sandbox` unless it is asked for the
  sandbox. It is now requested (`OUTLOOK_WEB_MCP_NO_SANDBOX=1` still turns it off).
- The sign-in store and sign-in commands moved to `authstore.py` and `sessioncli.py`, shared with
  teams-web-mcp, which can now sign in by itself. `logout` says that it signs out both.
- `token.json` is now a documented contract with teams-web-mcp (one sign-in, this tool the only writer).
  `owm token --aud outlook|graph|all` states which audiences must be refreshed; `refresh()` takes `want`
  and returns `state: partial` plus `missing` instead of a plain ok when a wanted audience never arrived.
  `status` (CLI and MCP) shows `audiences` with the validity of `outlook` and `graph` separately, and the
  keepalive status file and history line carry `graph_expires_in` / `graph_left_h`.
- `owm token-check [--aud ...]` exits 1 when a wanted audience has no valid token, so a cron job can notify.

- `login` now recognizes the mailbox at `outlook.cloud.microsoft/mail` (Outlook on the web redirects there)
  and closes its window a few seconds after sign-in, instead of waiting for the 10-minute timeout.
- While a `login` window is open it holds `login.lock`: `token` (and anything that refreshes) returns
  `state: login-running` instead of failing with a browser traceback, and a second `login` is refused.
  If some other browser holds the profile, `token` returns `state: profile-busy`.

Documentation:

- New sections "Where it runs" (what works in which environment, and what the author has and has not tried)
  and "Signing in without a display" (X11 forwarding, a virtual desktop, signing in elsewhere and copying
  the files). Native Windows is documented as unsupported (use WSL2).
- The security notes now name everyone who administers the machine or the layer under it (hypervisor, cloud
  or container host, backup and snapshot systems), not only root.
- A `Dockerfile` and `docker/entrypoint.sh`: the image bundles Chromium and a virtual desktop (Xvfb, x11vnc,
  noVNC) so the first sign-in works on a machine with no display, and runs as a non-root user with no
  capabilities and a read-only root filesystem. Commands: `login`, `keepalive`, `desktop`, `mcp`, `serve`,
  `shell`, or any `owm.py` command. A new "Docker" section describes it. CI builds the image and runs it with the hardening flags.
- Corrected the version in the Status section and added the observed `keepalive` lifetime as one sample.

## 0.1.3

- `OUTLOOK_WEB_MCP_KEEP_DAYS` turns on automatic retention: `poll` deletes mail (with its search index
  entries) and saved attachments older than that many days, at most about once a day. Unset keeps
  everything. A value that is not a whole number of 1 or more is an error.
- `status` shows `keep_days`. Compacting the database after a cleanup now only happens when something was removed.

## 0.1.2

- `owm.py logout --yes` deletes the local sign-in (tokens, cookies, browser profile); `owm.py purge
  [--keep-days N] --yes` deletes stored mail (with its search index entries) and saved attachments.
  Without `--yes` both only report what they would remove. Neither is available over MCP.
- Mail and calendar items returned over MCP are labelled `content_trust: untrusted_external` and have
  invisible and direction-changing characters removed; tool descriptions say the text is untrusted.
- `attachments/` and `logs/` are created `0700`, and an existing looser folder is tightened.
- The data directory gets a `CACHEDIR.TAG` so backup tools that honour it skip the directory.
- Requests are refused unless they use `https`.
- Dependency bounds in `requirements.txt` (`mcp` below 3, `playwright` below 2); development tools in
  `requirements-dev.txt`; GitHub Actions runs tests on Python 3.10 to 3.13, `ruff`, `bandit` and
  `pip-audit`; Dependabot is configured.
- Remove dead code found by `ruff`.

## 0.1.1

- Chromium now starts with its sandbox on. `--no-sandbox` is used only when `OUTLOOK_WEB_MCP_NO_SANDBOX=1` is set.

## 0.1.0

First public version.

- Sign in through a persistent browser profile and capture the Outlook Web bearer tokens (`login`,
  `token`, `probe`); optional `keepalive` browser (experimental).
- Local SQLite store with full-text search for inbox and sent mail (`poll`, `backfill`, `search`,
  `sent`, `recent`, `show`, `thread`).
- Read-only calendar and attachment listing and download.
- Reply and compose create drafts only; line breaks are kept. `send-draft --yes` on the CLI is the
  only way to send.
- stdio MCP server with `mail_search`, `mail_sent`, `mail_recent`, `mail_get`, `mail_thread`,
  `calendar_list`, `mail_attachments`, `mail_reply_draft`, `mail_compose_draft` and `status`.
- `owm.py --version`.
