import json
import os
import re
import struct
import sys
import zlib
from pathlib import Path

# ---------------------------------------------------------------------------
# Self-contained PWA / TWA helpers (no external pwa_twa_patch module required)
# ---------------------------------------------------------------------------

SERVICE_WORKER_JS = """
const CACHE_NAME = 'jobhunter-ai-v1';
const OFFLINE_SHELL = ['/', '/manifest.json'];

self.addEventListener('install', (event) => {
  event.waitUntil(
    caches.open(CACHE_NAME).then((cache) => cache.addAll(OFFLINE_SHELL)).catch(() => {})
  );
  self.skipWaiting();
});

self.addEventListener('activate', (event) => {
  event.waitUntil(
    caches.keys().then((keys) =>
      Promise.all(keys.filter((k) => k !== CACHE_NAME).map((k) => caches.delete(k)))
    )
  );
  self.clients.claim();
});

self.addEventListener('fetch', (event) => {
  if (event.request.method !== 'GET') return;
  const url = new URL(event.request.url);
  if (url.origin !== self.location.origin) return;

  if (event.request.mode === 'navigate') {
    event.respondWith(
      fetch(event.request).catch(() => caches.match('/'))
    );
  }
});
""".strip()

PWA_HEAD_SNIPPET = """
<link rel="manifest" href="/manifest.json">
<meta name="theme-color" content="#0f172a">
<meta name="mobile-web-app-capable" content="yes">
<script>
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('/sw.js').catch(() => {});
  });
}
</script>
""".strip()


def get_manifest_payload() -> dict:
    return {
        "name": "JobHunter AI App",
        "short_name": "JobHunter AI",
        "description": (
            "Find. Apply. Prepare. Get Hired. ATS scoring, JD decoding, "
            "mock tests, and reply tracking."
        ),
        "start_url": "/?source=twa",
        "scope": "/",
        "display": "standalone",
        "orientation": "portrait-primary",
        "background_color": "#0f172a",
        "theme_color": "#0f172a",
        "icons": [
            {
                "src": "/static/icon-192.png",
                "sizes": "192x192",
                "type": "image/png",
                "purpose": "any maskable",
            },
            {
                "src": "/static/icon-512.png",
                "sizes": "512x512",
                "type": "image/png",
                "purpose": "any maskable",
            },
        ],
    }


def get_assetlinks_payload() -> list:
    package_name = os.environ.get("TWA_PACKAGE_NAME", "com.jobhunterai.app").strip()
    raw_fps = os.environ.get("TWA_SHA256_CERT_FINGERPRINTS", "")
    fingerprints = [fp.strip().upper() for fp in raw_fps.split(",") if fp.strip()]
    if not fingerprints:
        fingerprints = ["REPLACE_WITH_RELEASE_KEYSTORE_SHA256_FINGERPRINT"]

    return [
        {
            "relation": ["delegate_permission/common.handle_all_urls"],
            "target": {
                "namespace": "android_app",
                "package_name": package_name,
                "sha256_cert_fingerprints": fingerprints,
            },
        }
    ]


def register_flask_pwa_routes(app) -> None:
    from flask import Response, jsonify

    @app.route("/manifest.json")
    def pwa_manifest():
        return Response(
            json.dumps(get_manifest_payload()),
            mimetype="application/manifest+json",
        )

    @app.route("/.well-known/assetlinks.json")
    def twa_assetlinks():
        return jsonify(get_assetlinks_payload())

    @app.route("/sw.js")
    def pwa_service_worker():
        return Response(
            SERVICE_WORKER_JS,
            mimetype="application/javascript",
            headers={"Service-Worker-Allowed": "/"},
        )


def _send_static_png(handler, disk_path: Path) -> bool:
    if not disk_path.exists() or not disk_path.is_file():
        return False
    body = disk_path.read_bytes()
    handler.send_response(200)
    handler.send_header("Content-Type", "image/png")
    handler.send_header("Content-Length", str(len(body)))
    handler.send_header("Cache-Control", "public, max-age=86400")
    handler.end_headers()
    handler.wfile.write(body)
    return True


def try_handle_pwa_http_handler(handler, base_dir: Path | None = None) -> bool:
    path = handler.path.split("?", 1)[0]
    root = base_dir or Path(__file__).resolve().parent

    if path == "/manifest.json":
        body = json.dumps(get_manifest_payload()).encode("utf-8")
        handler.send_response(200)
        handler.send_header("Content-Type", "application/manifest+json; charset=utf-8")
        handler.send_header("Content-Length", str(len(body)))
        handler.end_headers()
        handler.wfile.write(body)
        return True

    if path == "/.well-known/assetlinks.json":
        body = json.dumps(get_assetlinks_payload()).encode("utf-8")
        handler.send_response(200)
        handler.send_header("Content-Type", "application/json; charset=utf-8")
        handler.send_header("Content-Length", str(len(body)))
        handler.end_headers()
        handler.wfile.write(body)
        return True

    if path == "/sw.js":
        body = SERVICE_WORKER_JS.encode("utf-8")
        handler.send_response(200)
        handler.send_header("Content-Type", "application/javascript; charset=utf-8")
        handler.send_header("Service-Worker-Allowed", "/")
        handler.send_header("Content-Length", str(len(body)))
        handler.end_headers()
        handler.wfile.write(body)
        return True

    if path in ("/static/icon-192.png", "/static/icon-512.png"):
        return _send_static_png(handler, root / path.lstrip("/"))

    return False


# ---------------------------------------------------------------------------
# Icon generator & patcher for 26dec_1150.py
# ---------------------------------------------------------------------------

def make_png(path: Path, size: int, rgb=(15, 23, 42)) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    r, g, b = rgb
    raw = bytearray()
    for _ in range(size):
        raw.append(0)
        for _ in range(size):
            raw.extend((r, g, b, 255))

    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data) & 0xFFFFFFFF
        return struct.pack("!I", len(data)) + tag + data + struct.pack("!I", crc)

    ihdr = struct.pack("!IIBBBBB", size, size, 8, 6, 0, 0, 0)
    idat = zlib.compress(bytes(raw), level=9)
    png = (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", ihdr)
        + chunk(b"IDAT", idat)
        + chunk(b"IEND", b"")
    )
    path.write_bytes(png)


def _extract_self_contained_block() -> str:
    src = Path(__file__).read_text(encoding="utf-8")
    marker = "# === BEGIN INLINE PWA/TWA ==="
    end_marker = "# === END INLINE PWA/TWA ==="
    if marker in src and end_marker in src:
        start = src.index(marker)
        end = src.index(end_marker) + len(end_marker)
        return src[start:end]
    return ""


def patch_app_file(app_path: Path) -> None:
    src = app_path.read_text(encoding="utf-8")

    # 1. Remove broken external pwa_twa_patch import if present
    src = re.sub(
        r"from pwa_twa_patch import \([^)]*\)\s*\n?",
        "",
        src,
        flags=re.MULTILINE,
    )
    src = re.sub(
        r"^from pwa_twa_patch import .*$\n?",
        "",
        src,
        flags=re.MULTILINE,
    )

    # 2. Fix literal {PWA_HEAD_SNIPPET} injected by earlier patcher
    src = src.replace("{PWA_HEAD_SNIPPET}</head>", PWA_HEAD_SNIPPET + "\n</head>")

    # 3. Inline self-contained PWA/TWA helpers once
    if "def get_manifest_payload(" not in src:
        inline_block = (
            "\n# === BEGIN INLINE PWA/TWA ===\n"
            + f"SERVICE_WORKER_JS = {SERVICE_WORKER_JS!r}\n"
            + f"PWA_HEAD_SNIPPET = {PWA_HEAD_SNIPPET!r}\n"
            + "import json as _pwa_json\n"
            + "import os as _pwa_os\n"
            + "from pathlib import Path as _PWA_Path\n\n"
            + "def get_manifest_payload():\n"
            + f"    return {_pwa_json_repr(get_manifest_payload())}\n\n"
            + "def get_assetlinks_payload():\n"
            + "    pkg = _pwa_os.environ.get('TWA_PACKAGE_NAME', 'com.jobhunterai.app').strip()\n"
            + "    raw = _pwa_os.environ.get('TWA_SHA256_CERT_FINGERPRINTS', '')\n"
            + "    fps = [x.strip().upper() for x in raw.split(',') if x.strip()] or ['REPLACE_WITH_RELEASE_KEYSTORE_SHA256_FINGERPRINT']\n"
            + "    return [{'relation': ['delegate_permission/common.handle_all_urls'], 'target': {'namespace': 'android_app', 'package_name': pkg, 'sha256_cert_fingerprints': fps}}]\n\n"
            + "def register_flask_pwa_routes(app):\n"
            + "    from flask import Response, jsonify\n"
            + "    @app.route('/manifest.json')\n"
            + "    def pwa_manifest(): return Response(_pwa_json.dumps(get_manifest_payload()), mimetype='application/manifest+json')\n"
            + "    @app.route('/.well-known/assetlinks.json')\n"
            + "    def twa_assetlinks(): return jsonify(get_assetlinks_payload())\n"
            + "    @app.route('/sw.js')\n"
            + "    def pwa_service_worker(): return Response(SERVICE_WORKER_JS, mimetype='application/javascript', headers={'Service-Worker-Allowed': '/'})\n\n"
            + "def try_handle_pwa_http_handler(handler, base_dir=None):\n"
            + "    path = handler.path.split('?', 1)[0]\n"
            + "    root = _PWA_Path(base_dir) if base_dir else _PWA_Path(__file__).resolve().parent\n"
            + "    if path == '/manifest.json':\n"
            + "        body = _pwa_json.dumps(get_manifest_payload()).encode('utf-8')\n"
            + "        handler.send_response(200); handler.send_header('Content-Type', 'application/manifest+json; charset=utf-8'); handler.send_header('Content-Length', str(len(body))); handler.end_headers(); handler.wfile.write(body); return True\n"
            + "    if path == '/.well-known/assetlinks.json':\n"
            + "        body = _pwa_json.dumps(get_assetlinks_payload()).encode('utf-8')\n"
            + "        handler.send_response(200); handler.send_header('Content-Type', 'application/json; charset=utf-8'); handler.send_header('Content-Length', str(len(body))); handler.end_headers(); handler.wfile.write(body); return True\n"
            + "    if path == '/sw.js':\n"
            + "        body = SERVICE_WORKER_JS.encode('utf-8')\n"
            + "        handler.send_response(200); handler.send_header('Content-Type', 'application/javascript; charset=utf-8'); handler.send_header('Service-Worker-Allowed', '/'); handler.send_header('Content-Length', str(len(body))); handler.end_headers(); handler.wfile.write(body); return True\n"
            + "    if path in ('/static/icon-192.png', '/static/icon-512.png'):\n"
            + "        fp = root / path.lstrip('/')\n"
            + "        if fp.exists() and fp.is_file():\n"
            + "            body = fp.read_bytes()\n"
            + "            handler.send_response(200); handler.send_header('Content-Type', 'image/png'); handler.send_header('Content-Length', str(len(body))); handler.send_header('Cache-Control', 'public, max-age=86400'); handler.end_headers(); handler.wfile.write(body); return True\n"
            + "    return False\n"
            + "# === END INLINE PWA/TWA ===\n"
        )
        lines = src.splitlines(keepends=True)
        insert_at = 0
        for i, line in enumerate(lines):
            if line.startswith(("import ", "from ")):
                insert_at = i + 1
        lines.insert(insert_at, inline_block)
        src = "".join(lines)

    # 4. Ensure Flask or BaseHTTPRequestHandler wiring exists
    if "register_flask_pwa_routes(" not in src and re.search(r"^\s*app\s*=\s*Flask\(", src, re.M):
        src = re.sub(
            r"(^\s*app\s*=\s*Flask\([^\n]*\)\s*$)",
            r"\1\nregister_flask_pwa_routes(app)",
            src,
            count=1,
            flags=re.M,
        )

    if "try_handle_pwa_http_handler(" not in src and "def do_GET(self" in src:
        src = re.sub(
            r"(def do_GET\(self[^)]*\):\s*\n)",
            r"\1        if try_handle_pwa_http_handler(self):\n            return\n",
            src,
            count=1,
        )

    app_path.write_text(src, encoding="utf-8")


def _pwa_json_repr(obj) -> str:
    return repr(obj)


def main() -> None:
    root = Path.cwd()
    icon_192 = root / "static" / "icon-192.png"
    icon_512 = root / "static" / "icon-512.png"
    if not icon_192.exists():
        make_png(icon_192, 192)
    if not icon_512.exists():
        make_png(icon_512, 512)

    target = Path(sys.argv[1]) if len(sys.argv) > 1 else (root / "26dec_1150.py")
    if target.exists():
        patch_app_file(target)
        print(f"Amended {target} (self-contained PWA/TWA, no external import) + static icons.")
    else:
        print(f"Icons ensured at {icon_192} and {icon_512}; {target} not found in cwd.")


if __name__ == "__main__":
    main()
