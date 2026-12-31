import json
import os


def get_manifest_payload() -> dict:
    return {
        "name": "JobHunter AI App",
        "short_name": "JobHunter AI",
        "description": "Find. Apply. Prepare. Get Hired. ATS scoring, JD decoding, mock tests, and reply tracking.",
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


def register_flask_pwa_routes(app):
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


def try_handle_pwa_http_handler(handler) -> bool:
    path = handler.path.split("?", 1)[0]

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

    return False
