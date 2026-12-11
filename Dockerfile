# outlook-web-mcp in a container.
#
#   docker build -t outlook-web-mcp .
#   docker run --rm -it -v owm-data:/data -p 127.0.0.1:6080:6080 --shm-size 1g outlook-web-mcp login
#
# The image carries a virtual desktop (Xvfb + x11vnc + noVNC) so the one step that needs a browser window,
# signing in, works on a machine with no display: open the printed URL in any browser on your own computer.
# See "Docker" in the README.
FROM python:3.12-slim-bookworm

LABEL org.opencontainers.image.title="outlook-web-mcp" \
      org.opencontainers.image.source="https://github.com/MartinYangTW/outlook-web-mcp" \
      org.opencontainers.image.licenses="MIT"

ENV PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PLAYWRIGHT_BROWSERS_PATH=/opt/pw \
    OUTLOOK_WEB_MCP_HOME=/data \
    DISPLAY=:99 \
    HOME=/tmp/home \
    XDG_CACHE_HOME=/tmp/cache \
    XDG_CONFIG_HOME=/tmp/config \
    OUTLOOK_WEB_MCP_NO_SANDBOX=1

# Virtual desktop, a web VNC client and a small init that reaps child processes. libatomic1 is needed by the
# Node.js that ships inside Playwright; the slim Python image does not have it.
RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      xvfb x11vnc novnc websockify tini ca-certificates fonts-liberation fonts-noto-cjk libatomic1 \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt .
# Chromium plus the system libraries it needs. Playwright fetches a full browser (for the sign-in window)
# and a headless shell (for background token refresh).
RUN pip install -r requirements.txt \
 && playwright install --with-deps chromium \
 && chmod -R a+rX /opt/pw \
 && rm -rf /var/lib/apt/lists/*

COPY owm.py owmcore.py server.py session.py authstore.py sessioncli.py LICENSE /app/
COPY docker/entrypoint.sh /app/entrypoint.sh
RUN chmod 0755 /app/entrypoint.sh \
 && useradd --create-home --uid 1000 --shell /usr/sbin/nologin owm \
 && mkdir -p /data && chown owm:owm /data

USER owm
VOLUME /data
EXPOSE 6080
ENTRYPOINT ["/usr/bin/tini", "--", "/app/entrypoint.sh"]
CMD ["help"]
