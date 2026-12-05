# Changelog

All notable changes are listed here. The format follows [Keep a Changelog](https://keepachangelog.com/),
and versions follow [Semantic Versioning](https://semver.org/). Before 1.0.0 anything may change.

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
