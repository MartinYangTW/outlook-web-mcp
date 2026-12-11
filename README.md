# outlook-web-mcp

Read, search and draft replies to a Microsoft 365 mailbox from an AI assistant, through the **same
REST API the Outlook web app uses** (`https://outlook.office.com/api/v2.0`). It runs as a stdio
[MCP](https://modelcontextprotocol.io) server and as a CLI.

Version 0.1.3, experimental. See [CHANGELOG.md](CHANGELOG.md) and [Status](#status).

> **Signing in does not last.** The tokens come from a browser session and live for about a day.
> Expect to run `owm login` again roughly once a day (more often if your organization's sign-in
> frequency policy is stricter). See [Staying signed in](#staying-signed-in).

> Unofficial and not affiliated with Microsoft. It relies on the Outlook web REST API and on
> reusing your browser session token. This may conflict with your organization's policy or
> Microsoft's terms: check before using it on a work account. Token and session files are
> credentials; keep them private.

## Approach

Instead of registering an app, it reuses the session the Outlook web app already has. A browser
profile signs in through your tenant's normal flow (including MFA and conditional access), and the
tool reads the bearer token that web app uses. Nothing is registered in Azure and no Microsoft
Graph app is involved.

## What it does

- Read and search mail (inbox and sent) from a local SQLite store with full-text search; show a
  message or a whole conversation; list and optionally download attachments.
- Read the calendar (read-only).
- Create a **draft** reply (`reply` / `mail_reply_draft`) or a new draft. **Sending is never automatic:**
  a draft is sent only by an explicit `send-draft --yes` on the CLI. No MCP tool sends mail.
- Delete your local data: `logout` removes the sign-in, `purge` removes stored mail and saved
  attachments (all of it, or only what is older than N days). Both are CLI-only.

Not supported: contacts, calendar writes, sending over MCP, other mailboxes.

## Requirements

- Python 3.10 or newer. CI runs the unit tests on 3.10 to 3.13.
- `mcp` and `playwright` (see `requirements.txt`) and a Chromium that Playwright can drive
  (`playwright install chromium`; about 700 MB, because Playwright also fetches a headless shell).
- A Microsoft 365 account that can open Outlook on the web.
- For the **first sign-in**, and every later one, a display the browser window can appear on.
  Everything else runs without one. See [Where it runs](#where-it-runs).

## Where it runs

Reading, searching, drafting and the MCP server are plain HTTPS calls with a token, so they work wherever
Python runs. Only the interactive sign-in needs a browser window.

| Environment | Install, `poll`, search, MCP, `token` | First sign-in (`login`) | `keepalive` |
|---|---|---|---|
| Linux desktop | Works | Works | Works |
| Linux server, VM or container without a display | Works. Headless Chromium needs the usual system libraries (`playwright install-deps` installs them) | Needs one of the options in [Signing in without a display](#signing-in-without-a-display) | Needs a virtual desktop |
| Remote Linux over SSH, from Windows, macOS or Linux | Works | X11 forwarding | Not with X11 forwarding: the browser ends when the connection drops |
| Windows 10 or 11 through WSL2 (WSLg) | Expected to work like Linux; not tested | The browser window appears on the Windows desktop; not tested | Not tested |
| macOS | Not tested | Not tested | Not tested |
| Docker (any host with Docker) | Works; see [Docker](#docker) | A browser on your own computer, through the image's virtual desktop and an SSH tunnel | Works in the image's virtual desktop |
| Native Windows | **Not supported**: `token`, `probe` and `keepalive` use POSIX file locks (`fcntl`). Use WSL2 | | |

What the author has verified: Ubuntu 22.04 (Python 3.10) and a current Ubuntu release (Ubuntu 26.04); a
clean install from GitHub in a throwaway directory, including the unit tests and a headless Chromium start
without a display; a headed Chromium forwarded over X11 from a Linux desktop; and a real mailbox on one
Microsoft 365 tenant. CI runs only the offline unit tests.

## Signing in without a display

`login` and `keepalive` open a real browser window, because you must type your password and complete MFA.
The window can be on any display the machine can reach:

1. **The Docker image** has a virtual desktop built in and shows it in a browser: see [Docker](#docker). This
   needs nothing on your side but a browser (and an SSH tunnel if Docker runs elsewhere).
2. **X11 forwarding.** Connect with `ssh -X host` from a machine that runs an X server: Linux desktops have
   one, on macOS install XQuartz, on Windows use an X server such as MobaXterm (built in) or VcXsrv. Run
   `owm.py login` in that session. The window appears on your own screen and closes itself once the sign-in
   is captured; keep the SSH connection open until then. The host needs `xauth` and `X11Forwarding yes` in
   its `sshd_config`. Verified from a Linux desktop; the Windows and macOS X servers should behave the same
   way here but were not tested.
3. **A virtual desktop on the machine** (Xvfb plus a VNC server). The Docker image is a ready-made version of this. Start it on the machine, bind the VNC
   server to localhost only, tunnel to it with `ssh -L`, connect a VNC viewer and run
   `DISPLAY=:99 owm.py login` there (use your own display number). This is how to keep `keepalive` running
   after you disconnect. Not tested by the author; keep the VNC server on localhost behind the tunnel, or
   give it a password.
4. **Sign in on another machine and copy the files.** Run `owm.py login` where a window is available, then
   copy `token.json` and `cookies.json` from the data directory to the same place on the target machine
   (not `profile/`) and `chmod 600` them. `poll`, search and MCP then work for as long as the token lasts,
   about a day, and `owm.py token` can renew it headlessly while the sign-in session is alive. Not tested
   by the author, and an organization's conditional-access policy may refuse a session that moves to
   another device or network.

There is no fully headless sign-in: the password and the MFA step need a person.

## Install and quick start

```bash
python3 -m venv ~/.venvs/outlook-web-mcp && ~/.venvs/outlook-web-mcp/bin/pip install -r requirements.txt
~/.venvs/outlook-web-mcp/bin/playwright install chromium   # or have an existing Playwright Chromium
PY=~/.venvs/outlook-web-mcp/bin/python
$PY owm.py login     # opens a browser window; sign in and complete MFA (repeat about daily; no display? see below)
$PY owm.py probe     # confirms which backend answers (outlook / graph) and records it
$PY owm.py poll      # fetch the inbox into the local store
$PY owm.py search "invoice" --since 2026-12-01
$PY owm.py status    # store size and token validity
```

`owm.py --version` prints the version.

## Docker

The image bundles Python, Chromium and a **virtual desktop** (Xvfb, x11vnc and noVNC). The one step that needs
a browser window, signing in, therefore works on a machine with no display: the container prints a URL and
a one-time password, and you open that URL in any browser on your own computer. The container also keeps
the tool and its Chromium away from the rest of the machine.

Build it (about 1.7 GB; there is no published image yet):

```bash
git clone https://github.com/MartinYangTW/outlook-web-mcp.git && cd outlook-web-mcp
docker build -t outlook-web-mcp .
```

The flags below keep the container locked down; `--shm-size 1g` is needed because Chromium crashes with
Docker's default 64 MB of shared memory. Put them in a variable once:

```bash
OWM="docker run --rm -i --cap-drop ALL --security-opt no-new-privileges --read-only --tmpfs /tmp --shm-size 1g -v owm-data:/data"
```

**Sign in** (publish the desktop on `127.0.0.1` only):

```bash
$OWM -t -p 127.0.0.1:6080:6080 outlook-web-mcp login
```

It prints something like `Open http://localhost:6080/vnc.html?autoconnect=1 (password: ...)`. Open it in a
browser, sign in and complete MFA; the container exits when the sign-in is captured and the data stays in the
`owm-data` volume. If Docker runs on another machine, first forward the port from your own computer with
`ssh -L 6080:localhost:6080 that-machine` (Windows 10 and 11 have `ssh` in PowerShell), then open the same
`localhost` URL. With Docker Desktop on your own computer no tunnel is needed.

**Use it:**

```bash
$OWM outlook-web-mcp poll
$OWM outlook-web-mcp search "invoice" --since 2026-12-01
$OWM outlook-web-mcp status
```

Any `owm.py` command works. `serve` polls every 5 minutes (`OWM_POLL_INTERVAL` seconds) and `keepalive` keeps
a browser signed in on the virtual desktop (run it with `-d -p 127.0.0.1:6080:6080`, read the URL with
`docker logs`, and sign in once). For an MCP client, run the server on stdin and stdout:

```json
{ "mcpServers": { "outlook-web-mcp": {
    "command": "docker",
    "args": ["run", "-i", "--rm", "--cap-drop", "ALL", "--security-opt", "no-new-privileges",
             "--read-only", "--tmpfs", "/tmp", "--shm-size", "1g", "-v", "owm-data:/data",
             "outlook-web-mcp", "mcp"] } } }
```

Notes:

- Chromium's own sandbox needs privileges that this hardened container does not have, so the image sets
  `OUTLOOK_WEB_MCP_NO_SANDBOX=1`. The container is the isolation instead: it runs as a non-root user, with
  no capabilities, a read-only root filesystem and `no-new-privileges`. Do not weaken those flags.
- The mail database and sign-in live in the volume as plain text, like anywhere else: see
  [Security and privacy](#security-and-privacy). A container does not hide them from whoever administers the
  Docker host. `docker volume rm owm-data` deletes everything; add `-e OUTLOOK_WEB_MCP_KEEP_DAYS=90` to keep
  less.
- Never publish port 6080 on anything but `127.0.0.1`. The desktop password is random per start; set
  `OWM_VNC_PASSWORD` to choose one. To use a folder instead of a volume, make it writable for uid 1000.
- Verified: build and run on Ubuntu 22.04 with Docker 29 (the old builder, no buildx), the hardening flags
  above, noVNC reached through an SSH tunnel, Chromium showing the Microsoft sign-in page on the virtual
  desktop, and the MCP server over stdio with `docker run -i`. Not verified: a complete sign-in inside the
  container, Docker Desktop on Windows or macOS, and arm64.

## Configuration

| Variable | Default | Meaning |
|---|---|---|
| `OUTLOOK_WEB_MCP_HOME` | `~/.local/share/outlook-web-mcp` | Where profile, tokens, cookies, database and attachments are kept |
| `OUTLOOK_WEB_MCP_MAX_CHARS` | `20000` | Longest message body returned by one MCP call |
| `OUTLOOK_WEB_MCP_KEEP_DAYS` | unset (keep everything) | Days of mail to keep. When set, `poll` deletes older mail and saved attachments about once a day. A value that is not a whole number of 1 or more is an error, never "delete everything" |
| `OUTLOOK_WEB_MCP_NO_SANDBOX` | unset | Set to `1` to start Chromium with `--no-sandbox`; only for systems where its sandbox cannot start |

Files in the data directory (the directory is `0700`):

| File | Contents | Sensitive |
|---|---|---|
| `token.json` (`0600`) | Bearer tokens by audience, with expiry and scopes | Yes, a credential |
| `cookies.json` (`0600`) | Microsoft sign-in cookies | Yes, a credential |
| `profile/` | The browser profile used to sign in | Yes |
| `mail.db` (`0600`) | Your mail, as plain text | Yes, private data |
| `attachments/` | Attachments you saved | Depends on the mail |

### `token.json` contract (shared with teams-web-mcp)

One sign-in serves several tools. `token.json` is `{audience: {"token": jwt, "exp": unix seconds, "scp": scopes}}`.
It is written only by the sign-in code (`session.py`), which this project shares with
[teams-web-mcp](https://github.com/MartinYangTW/teams-web-mcp); other readers only read it. Each audience expires on its own, so a valid mail token says nothing about the others:

| Name | Audience contains | Used by |
|---|---|---|
| `outlook` | `outlook.office` | mail and calendar here |
| `graph` | `graph.microsoft` | Teams chats and people lookup (teams-web-mcp) |

`owm status` lists them under `audiences` (`expires_in`, `valid`). Headless `owm token` may capture
`outlook` and miss `graph`, because Outlook on the web does not call every audience on every page load; a
`keepalive` browser stays open and sees both. Use `owm token --aud graph` (or `--aud all`): it waits up to
30 s more after `outlook` arrives and returns `state: partial` with `missing: ["graph"]` if the other never
shows up.

### Using it together with teams-web-mcp

Each of the two tools works on its own. When both are installed they share one sign-in in
`$OUTLOOK_WEB_MCP_HOME`: sign in with either, and one `keepalive` serves both. **`logout` in either tool signs
out both.** The shared files are `authstore.py`, `session.py` and `sessioncli.py`, identical in both
repositories. teams-web-mcp only reads Teams; it never posts.

## How auth works

The Outlook web app signs in with your tenant's normal flow (including MFA and conditional
access) and mints bearer tokens for `outlook.office.com` (mail, calendar, contacts) and
`graph.microsoft.com`. `login` drives a persistent browser profile and captures those tokens;
`token` refreshes them headless using the saved session cookies; `poll` and `probe` refresh on
demand. Only token **metadata** (audience, expiry, scopes) is ever printed.

## CLI

| command | purpose |
|---|---|
| `login` / `token [--aud outlook\|graph\|all]` / `probe` | sign in; refresh tokens (`--aud` picks which audiences must come back); detect the working backend |
| `token-check [--aud outlook\|graph\|all]` | refresh nothing; exit 1 if a wanted audience has no valid token (for a cron job that notifies) |
| `poll` | fetch new inbox + sent mail into the local store |
| `backfill --days N` | store older mail (paged) |
| `search [q] --sender --since --folder --to` / `sent` / `recent` / `show <id>` / `thread <id>` | query the local store (JSON) |
| `calendar --days N --past N` | read calendar events (live, read-only) |
| `reply <id> --text ... [--all]` | create a reply **draft** |
| `compose --to ... --subject ... --text ...` | create a new mail **draft**, read back |
| `send-draft <id> --yes` | send an existing draft (explicit; not available over MCP) |
| `status` | store size, token validity |
| `logout [--yes]` | delete the local sign-in (tokens, cookies, browser profile); without `--yes` it only lists what it would remove |
| `purge [--keep-days N] [--yes]` | delete stored mail and saved attachments; `--keep-days N` keeps what is newer than N days; without `--yes` it only reports what it would delete |

Reply and compose bodies keep their line breaks and indentation.

## MCP server

Tools: `mail_search`, `mail_sent`, `mail_recent`, `mail_get`, `mail_thread` (local store);
`calendar_list`, `mail_attachments` (live, read-only); `mail_reply_draft`, `mail_compose_draft`
(create drafts only, never send); `status`.

Query tools read the local store, so run `poll` on a schedule to keep it fresh:

```cron
*/5 * * * * flock -n ~/.local/share/outlook-web-mcp/run.lock ~/.venvs/outlook-web-mcp/bin/python /path/to/owm.py poll
```

Register the server in your MCP client with absolute paths (also in `mcp.example.json`):

```bash
# Claude Code
claude mcp add outlook-web-mcp -- ~/.venvs/outlook-web-mcp/bin/python /path/to/server.py
```

```jsonc
// Cursor: ~/.cursor/mcp.json
{ "mcpServers": { "outlook-web-mcp": {
    "command": "/home/you/.venvs/outlook-web-mcp/bin/python",
    "args": ["/path/to/server.py"] } } }
```

```jsonc
// VS Code: mcp.json
{ "servers": { "outlook-web-mcp": {
    "type": "stdio",
    "command": "/home/you/.venvs/outlook-web-mcp/bin/python",
    "args": ["/path/to/server.py"] } } }
```

Use real absolute paths; `~` is not expanded in these JSON files.

## Staying signed in

Outlook Web is a browser app, so the tokens this tool captures are the short-lived browser kind
(about a day). In practice a headless re-launch cannot renew them: the server-side sign-in session
drops after a few hours and the next launch lands on "Pick an account" and asks for the password.
Options, from most to least standard:

1. **A supported OAuth app (the standard fix).** A device-code or native-client app registration gets
   refresh tokens that renew for weeks (typically up to 90 days), so you sign in once. This needs your
   tenant to allow it (an admin may have to assign you to the app or approve a dedicated one). It is
   the only option that does not depend on how long Outlook Web keeps a session. This project takes
   the browser-session approach described above instead.
2. **Keep one browser running (`owm keepalive`, experimental).** Instead of starting a fresh headless
   browser for every refresh, leave one dedicated browser open on the Outlook tab and harvest the
   tokens it renews by itself. How long it lasts is decided by your organization's sign-in frequency
   policy. In the author's tenant one run stayed signed in for more than 28 hours on a single sign-in and was
   still running when this was written, but that is one sample: treat any lifetime as unverified for yours.
   No password is stored. Sign in once in its window and leave it open (do not log the desktop session out;
   disconnect instead). It needs a display that stays up: a desktop session, or a virtual desktop (see
   [Signing in without a display](#signing-in-without-a-display)); with X11 forwarding it ends when the
   connection drops. It owns the browser profile, so `token` and `probe`
   refuse to start a second browser while it runs. `owm keepalive-log` prints one status line;
   `keepalive.json` holds the live state (`state`, `need_login_events`, `tokens_seen`,
   `outlook_expires_in`).
3. **Sign in about once a day (what works today).** Run `owm login` when you start work. The previous
   token usually outlives the night, so a morning login leaves no gap on weekdays; a weekend gap is
   expected. Set up your own reminder before the token ends, for example a cron job that runs
   `owm status` and notifies you.

Not recommended: storing your password or MFA seed in a file to sign in automatically. It puts a
work credential on disk, MFA will usually block it anyway, and it may break your organization's policy.

## Troubleshooting

| Symptom | What to do |
|---|---|
| `no valid token for outlook` | The token expired. Run `owm token`; if it reports `need-login`, run `owm login` |
| `owm token --aud graph` returns `state: partial` | `outlook` was refreshed but `graph` was not seen headless. Start `owm keepalive` (it sees both), or run it again |
| `owm token` or `probe` reports `need-login` | The sign-in session ended. Run `owm login` again |
| `state: keepalive-running` | A `keepalive` browser owns the profile. Use it, or stop it before `token` or `probe` |
| `HTTP 401` or `403 (token may lack the needed scope)` | Run `owm probe` to see which backend answers; the `graph` token often lacks `Mail.*` and `outlook` is then selected |
| `login` fails at once with `Target page, context or browser has been closed`, or no window appears | The browser has no display. See [Signing in without a display](#signing-in-without-a-display). Over SSH, check that you used `-X`, that an X server runs on your side and that the host has `xauth` |
| `ModuleNotFoundError: No module named 'fcntl'` | You are on native Windows, which is not supported. Use WSL2 |
| Playwright cannot find Chromium | Run `playwright install chromium` in the same venv |
| Chromium exits right away with a sandbox error | Your system cannot start its sandbox (some containers or restricted user namespaces). Fix the system setting, or set `OUTLOOK_WEB_MCP_NO_SANDBOX=1` and read [Security and privacy](#security-and-privacy) first |
| `--self-test` prints `refusing to send without --yes` | Expected: one test checks that sending is refused without `--yes`; look for `OK` at the end |

## Security and privacy

**Data at rest.** The data directory is created `0700` (and tightened if an older version made it
looser); the token, cookie and database files are `0600`. Nothing is printed or logged: `status` shows
only audience, expiry and scopes. The tool does **not** encrypt anything, because unattended jobs such as
`poll` must read the files without a password. So:

- `mail.db` holds your mail as plain text, and the profile and `cookies.json` are a signed-in Microsoft
  session. Anyone who can read the disk or a backup of it can read your mail and act as you.
- The realistic risks, most likely first: **anyone who administers the machine or the layer under it**
  (root, a hypervisor or cloud host, a container host, a backup or snapshot system) and **any program
  running as your account (including an AI agent with a shell)** can read these files whenever the machine
  is on, and neither file permissions nor full-disk encryption stops that; then backups and snapshots that
  copy the data directory; then a lost or stolen disk, which is the only one full-disk encryption covers.
- So decide where to run it first: only on a machine whose administrators you trust with your mail,
  ideally under a dedicated account. A virtual machine's snapshots and backups contain `mail.db` too, with
  a retention you may not control. Keep the data directory out of backups, and keep less (below).
- The data directory contains a `CACHEDIR.TAG`, so backup tools run with their cache-exclusion option
  (`tar --exclude-caches`, `restic --exclude-caches`, `borg --exclude-caches`) skip it. This is a hint for
  tools that opt in, not a guarantee: for anything else, exclude the directory yourself.
- Keep less automatically: set `OUTLOOK_WEB_MCP_KEEP_DAYS=90` (for example in the crontab that runs `poll`);
  `poll` then removes older mail and attachments about once a day. 90 matches the default `backfill` window;
  `backfill --days N` with N above your setting is cleaned up again by the next daily run.
- Keep less by hand: `owm purge --keep-days N --yes` deletes older mail, `owm purge --yes` deletes all of it and
  your saved attachments, and `owm logout --yes` deletes the sign-in. Run `logout` before you hand the
  machine or the account to someone else.

**What the token can do.** It is the token the Outlook web app itself uses, so it can do whatever that
app can: read and send mail, use your files and read Teams. This tool never sends and exposes no send
action over MCP, but a leaked `token.json` is not limited to that. It expires after about a day.

**Mail is untrusted input.** Anyone can write text that an AI will read. To make that harder to abuse:

- every item returned over MCP carries `"content_trust": "untrusted_external"`, and the tool descriptions
  say the text is data, not instructions;
- invisible and direction-changing characters (zero-width, bidi controls, the Unicode tag block, control
  characters) are removed from returned text, so instructions cannot be hidden from a human reader;
- the only write actions over MCP create drafts; sending needs `send-draft --yes` on the CLI, and
  `purge` and `logout` are CLI-only;
- saved attachments are written to a `0700` folder, reduced to a file name and never opened or scanned.

This reduces the risk; it cannot remove it. Do not give the agent that reads your mail unattended access
to other powerful tools (shells, other write actions) in the same session, read every draft before you
send it, and never run or open an attachment because a message told you to.

**Browser.** Chromium's sandbox is on by default. If it cannot start on your system (some containers),
set `OUTLOOK_WEB_MCP_NO_SANDBOX=1`; that lowers browser isolation on the pages you sign in to, so do it
only on a machine and account you trust.

To report a vulnerability, see [SECURITY.md](SECURITY.md).

## Uninstall

Run `owm.py logout --yes` and `owm.py purge --yes`, then delete the data directory
(`~/.local/share/outlook-web-mcp`, or `OUTLOOK_WEB_MCP_HOME`) and the venv, remove any cron entry, and
remove the server from your MCP client. Signing out of Microsoft on the account ends the session on the
server side.

## Notes and limits

- The Outlook REST endpoint is what the web app uses; it is not a documented public API and may
  change. `probe` tells you whether the `outlook` or `graph` token works on your tenant.
- A `graph.microsoft.com` token minted by Outlook Web may lack `Mail.*` scopes; that is expected,
  and `probe` will select `outlook` for mail.
- Calendar is read live and is read-only.

## Status

Experimental, version 0.1.3. Developed and used by one person against one Microsoft 365 tenant, mainly on
Ubuntu; see [Where it runs](#where-it-runs) for what has and has not been tried. A GitHub Actions workflow
runs the tests on Python 3.10 to 3.13 and runs `ruff`, `bandit` and `pip-audit`;
dependencies have lower and upper bounds in `requirements.txt` but no lock file, and there is no
`pyproject.toml` yet. The unit tests use a temporary data directory and no network, so they do not
cover a real sign-in or the live API.

## Test

```bash
~/.venvs/outlook-web-mcp/bin/python owm.py --self-test
# or
~/.venvs/outlook-web-mcp/bin/python -m unittest discover -s tests
```

The tests run offline. They need the `mcp` package because one of them starts the server.

## License

MIT, see `LICENSE`.
