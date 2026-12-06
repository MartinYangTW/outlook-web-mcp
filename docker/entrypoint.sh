#!/usr/bin/env bash
# Entry point of the outlook-web-mcp image. Everything it prints for people goes to stderr, so the
# `mcp` command keeps stdout clean for the MCP protocol.
set -eu

PORT=${OWM_NOVNC_PORT:-6080}
SCREEN=${OWM_SCREEN:-1280x900x24}
INTERVAL=${OWM_POLL_INTERVAL:-300}

log() { echo "owm-docker: $*" >&2; }

usage() {
  cat >&2 <<'EOF'
outlook-web-mcp in a container. Commands:

  login        open a browser on a virtual desktop and sign in (see the URL it prints)
  keepalive    keep one browser signed in on that desktop (experimental)
  desktop      only start the virtual desktop, for debugging
  mcp          run the MCP server on stdin/stdout (use with `docker run -i`)
  serve        poll for new mail every OWM_POLL_INTERVAL seconds (default 300)
  shell        a shell in the container
  <anything else>   passed to owm.py: status, token, probe, poll, backfill, search, recent, show, thread,
                    calendar, reply, compose, send-draft, logout, purge, --version ...

Keep the data on a volume: -v owm-data:/data. Publish the desktop only to your own machine:
-p 127.0.0.1:6080:6080. Give Chromium shared memory: --shm-size 1g.
EOF
}

start_desktop() {
  mkdir -p "$HOME" "$XDG_CACHE_HOME" "$XDG_CONFIG_HOME"
  rm -f /tmp/.X99-lock
  Xvfb "$DISPLAY" -screen 0 "$SCREEN" -nolisten tcp >/dev/null 2>&1 &
  for _ in $(seq 1 50); do [ -S /tmp/.X11-unix/X99 ] && break; sleep 0.2; done
  [ -S /tmp/.X11-unix/X99 ] || { log "the virtual display did not start"; exit 1; }
  VNC_PASSWORD=${OWM_VNC_PASSWORD:-$(head -c 24 /dev/urandom | base64 | tr -dc 'A-Za-z0-9' | head -c 12)}
  x11vnc -display "$DISPLAY" -localhost -forever -shared -passwd "$VNC_PASSWORD" -quiet -bg \
         -o /tmp/x11vnc.log >/dev/null 2>&1
  websockify --web /usr/share/novnc "$PORT" localhost:5900 >/tmp/websockify.log 2>&1 &
  sleep 1
  log "sign-in desktop is up. Open  http://localhost:$PORT/vnc.html?autoconnect=1  in a browser (password: $VNC_PASSWORD)"
  log "if this container runs on another machine, first run: ssh -L $PORT:localhost:$PORT <that machine>"
}

cmd=${1:-help}
[ $# -gt 0 ] && shift

case "$cmd" in
  login)     start_desktop; exec python /app/owm.py login ;;
  keepalive) start_desktop; exec python /app/owm.py keepalive "$@" ;;
  desktop)   start_desktop; log "desktop only; stop the container to end it"; exec sleep infinity ;;
  mcp)       mkdir -p "$HOME" "$XDG_CACHE_HOME" "$XDG_CONFIG_HOME"; exec python /app/server.py ;;
  serve)     mkdir -p "$HOME" "$XDG_CACHE_HOME" "$XDG_CONFIG_HOME"
             while true; do python /app/owm.py poll || true; sleep "$INTERVAL"; done ;;
  shell)     exec bash "$@" ;;
  help|-h|--help) usage ;;
  *)         mkdir -p "$HOME" "$XDG_CACHE_HOME" "$XDG_CONFIG_HOME"; exec python /app/owm.py "$cmd" "$@" ;;
esac
