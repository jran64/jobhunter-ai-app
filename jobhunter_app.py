import json
import mimetypes
import os
import socket
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "jobhunter_data")
os.makedirs(DATA_DIR, exist_ok=True)

ASSETLINKS_PRIMARY = os.path.join(DATA_DIR, "assetlinks.json")
ASSETLINKS_ROOT = os.path.join(BASE_DIR, "assetlinks.json")
MANIFEST_FILE = os.path.join(BASE_DIR, "manifest.json")
OFFLINE_FILE = os.path.join(BASE_DIR, "offline.html")

PORTALS = [
    ("Naukri", "https://www.naukri.com/"),
    ("LinkedIn", "https://www.linkedin.com/jobs/"),
    ("Indeed", "https://www.indeed.com/"),
    ("Foundit", "https://www.foundit.in/"),
    ("Wellfound", "https://wellfound.com/jobs"),
    ("Instahyre", "https://www.instahyre.com/"),
    ("Internshala", "https://internshala.com/"),
    ("Glassdoor", "https://www.glassdoor.com/Job/index.htm"),
    ("We Work Remotely", "https://weworkremotely.com/"),
    ("Cutshort / IIMJobs", "https://cutshort.io/"),
]

DEFAULT_MANIFEST = {
    "name": "JobHunter AI",
    "short_name": "JobHunter AI",
    "start_url": "/",
    "scope": "/",
    "display": "standalone",
    "background_color": "#0f172a",
    "theme_color": "#0f172a",
    "description": "All-in-one job search hub, application tracker, auto-fill helper, and career prep assistant.",
    "icons": [
        {"src": "/icon-192.png", "sizes": "192x192", "type": "image/png"},
        {"src": "/icon-512.png", "sizes": "512x512", "type": "image/png"},
    ],
}

OFFLINE_HTML = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Offline — JobHunter AI</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; background: #0f172a; color: #f8fafc; margin: 0; padding: 2rem; display: grid; place-items: center; min-height: 100vh; }
    .card { max-width: 460px; background: #1e293b; border: 1px solid #334155; border-radius: 14px; padding: 1.75rem; }
    h1 { margin: 0 0 0.5rem; font-size: 1.35rem; }
    p { color: #cbd5e1; line-height: 1.5; margin: 0 0 1.25rem; }
    a, button { display: inline-block; background: #38bdf8; color: #0f172a; font-weight: 600; text-decoration: none; border: none; border-radius: 8px; padding: 0.65rem 1rem; cursor: pointer; }
  </style>
</head>
<body>
  <div class="card">
    <h1>You are currently offline</h1>
    <p>JobHunter AI couldn't reach the network. Reconnect to browse job boards, sync updates, or open your privacy policy.</p>
    <button onclick="location.reload()">Try Again</button>
    <a href="/">Home</a>
  </div>
</body>
</html>
"""

PRIVACY_HTML = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Privacy Policy — JobHunter AI</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; background: #0b1120; color: #e2e8f0; margin: 0; padding: 2rem 1rem; line-height: 1.65; }
    main { max-width: 820px; margin: 0 auto; background: #111827; border: 1px solid #1f2937; border-radius: 16px; padding: 2rem; }
    h1 { margin-top: 0; color: #f8fafc; font-size: 1.85rem; }
    h2 { color: #38bdf8; font-size: 1.2rem; margin-top: 1.75rem; }
    ul { padding-left: 1.25rem; }
    li { margin-bottom: 0.45rem; }
    a { color: #7dd3fc; }
    .meta { color: #94a3b8; font-size: 0.9rem; margin-bottom: 1.25rem; }
  </style>
</head>
<body>
  <main>
    <h1>Privacy Policy for JobHunter AI</h1>
    <div class="meta">Last updated: December 10, 2026 &bull; App: JobHunter AI</div>
    <p>JobHunter AI helps job seekers discover roles across external job portals, organize application progress, prepare auto-fill profile details, and access optional Pro tools. We respect your privacy and do not sell your personal information or resumes to third-party data brokers.</p>

    <h2>1. Information You Provide &amp; App Usage</h2>
    <ul>
      <li><strong>Profile &amp; Auto-Fill Details:</strong> Name, contact info, target roles, skills, work history summaries, and application notes you enter to speed up job applications.</li>
      <li><strong>Uploaded Resumes:</strong> Resume files or text you choose to upload for parsing, tailoring, or application preparation.</li>
      <li><strong>Application Tracker Data:</strong> Job titles, companies, portal sources, application dates, and status stages you log.</li>
      <li><strong>Technical &amp; Diagnostic Data:</strong> Basic request logs, cache/offline state, and error diagnostics needed to keep the web app and Android wrapper running reliably.</li>
    </ul>

    <h2>2. Optional Pro Features</h2>
    <ul>
      <li><strong>Email Reply Tracking (Pro):</strong> If you opt into email reply tracking, only authorized message metadata or updates needed to detect application responses or interview threads are processed according to the permissions you grant, and you can disconnect at any time.</li>
      <li><strong>Interview Prep (Pro):</strong> Prompts, role details, or practice notes you submit for interview preparation are used to generate study questions, talking points, and feedback for your session.</li>
    </ul>

    <h2>3. External Job Portals &amp; Billing</h2>
    <p>JobHunter AI links out to third-party job boards (such as Naukri, LinkedIn, Indeed, Foundit, Wellfound, Instahyre, Internshala, Glassdoor, We Work Remotely, and Cutshort / IIMJobs). When you visit an external site or submit an application there, that site's own privacy policy applies. Paid upgrades or subscriptions, where enabled, are processed through the applicable store or payment provider.</p>

    <h2>4. Data Retention, Control &amp; Deletion</h2>
    <p>You can review, update, export, or clear your saved profile, resume, and tracker data in the app or request data deletion and support by contacting us through our repository or support channel at <a href="https://github.com/jran64/jobhunter-ai-app">github.com/jran64/jobhunter-ai-app</a>.</p>

    <h2>5. Changes to This Policy</h2>
    <p>We may update this Privacy Policy as features evolve. Material updates will be reflected on this page with a revised date.</p>
  </main>
</body>
</html>
"""


def build_home_html() -> str:
    portal_items = "\n".join(
        f'      <li><a href="{url}" target="_blank" rel="noopener noreferrer">{name}</a></li>'
        for name, url in PORTALS
    )
    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="theme-color" content="#0f172a" />
  <link rel="manifest" href="/manifest.json" />
  <link rel="icon" type="image/png" sizes="192x192" href="/icon-192.png" />
  <title>JobHunter AI</title>
  <style>
    body {{ font-family: system-ui, -apple-system, sans-serif; background: #0f172a; color: #f8fafc; margin: 0; padding: 2rem 1rem; }}
    main {{ max-width: 820px; margin: 0 auto; background: #1e293b; border: 1px solid #334155; border-radius: 16px; padding: 2rem; }}
    h1 {{ margin: 0 0 0.4rem; }}
    p {{ color: #cbd5e1; }}
    ul {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(210px, 1fr)); gap: 0.65rem; list-style: none; padding: 0; margin: 1.25rem 0 1.75rem; }}
    li a {{ display: block; padding: 0.75rem 1rem; background: #0f172a; color: #38bdf8; text-decoration: none; border-radius: 10px; border: 1px solid #334155; font-weight: 500; }}
    li a:hover {{ border-color: #38bdf8; }}
    footer {{ display: flex; gap: 1rem; flex-wrap: wrap; font-size: 0.92rem; }}
    footer a {{ color: #94a3b8; }}
  </style>
</head>
<body>
  <main>
    <h1>JobHunter AI</h1>
    <p>Curated job portals, application tracking, auto-fill prep, and career tools in one workspace.</p>
    <ul>
{portal_items}
    </ul>
    <footer>
      <a href="/privacy">Privacy Policy</a>
      <a href="/offline.html">Offline Page</a>
      <a href="/.well-known/assetlinks.json">Asset Links</a>
    </footer>
  </main>
</body>
</html>
"""


def resolve_assetlinks_bytes() -> bytes:
    for candidate in (ASSETLINKS_PRIMARY, ASSETLINKS_ROOT):
        if os.path.isfile(candidate):
            with open(candidate, "rb") as f:
                content = f.read().strip()
                return content if content else b"[]"
    return b"[]"


def load_manifest_bytes() -> bytes:
    if os.path.isfile(MANIFEST_FILE):
        with open(MANIFEST_FILE, "rb") as f:
            return f.read()
    return json.dumps(DEFAULT_MANIFEST, indent=2).encode("utf-8")


def load_offline_bytes() -> bytes:
    if os.path.isfile(OFFLINE_FILE):
        with open(OFFLINE_FILE, "rb") as f:
            return f.read()
    return OFFLINE_HTML.encode("utf-8")


def auto_crop_white_border_icons(sizes=(192, 512)) -> None:
    try:
        from PIL import Image, ImageChops
    except ImportError:
        return

    for size in sizes:
        icon_path = os.path.join(BASE_DIR, f"icon-{size}.png")
        if not os.path.isfile(icon_path):
            continue
        with Image.open(icon_path) as img:
            rgba = img.convert("RGBA")
            bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
            diff = ImageChops.difference(rgba, bg)
            bbox = diff.getbbox()
            if bbox:
                cropped = rgba.crop(bbox).resize((size, size), Image.Resampling.LANCZOS)
                cropped.save(icon_path, format="PNG")


class JobHunterHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def _send_bytes(self, body: bytes, content_type: str, status: int = 200) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "public, max-age=300")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path

        if path in ("/", "/index.html"):
            self._send_bytes(build_home_html().encode("utf-8"), "text/html; charset=utf-8", 200)
            return

        if path == "/privacy":
            self._send_bytes(PRIVACY_HTML.encode("utf-8"), "text/html; charset=utf-8", 200)
            return

        if path == "/offline.html":
            self._send_bytes(load_offline_bytes(), "text/html; charset=utf-8", 200)
            return

        if path == "/manifest.json":
            self._send_bytes(load_manifest_bytes(), "application/manifest+json; charset=utf-8", 200)
            return

        if path == "/.well-known/assetlinks.json":
            self._send_bytes(resolve_assetlinks_bytes(), "application/json; charset=utf-8", 200)
            return

        if path in ("/icon-192.png", "/icon-512.png"):
            icon_file = os.path.join(BASE_DIR, path.lstrip("/"))
            if os.path.isfile(icon_file):
                with open(icon_file, "rb") as f:
                    self._send_bytes(f.read(), "image/png", 200)
                return

        safe_rel = os.path.normpath(path.lstrip("/"))
        if safe_rel and not safe_rel.startswith(".."):
            static_candidate = os.path.join(BASE_DIR, safe_rel)
            if os.path.isfile(static_candidate):
                ctype, _ = mimetypes.guess_type(static_candidate)
                with open(static_candidate, "rb") as f:
                    self._send_bytes(f.read(), ctype or "application/octet-stream", 200)
                return

        self._send_bytes(load_offline_bytes(), "text/html; charset=utf-8", 404)

    def log_message(self, format: str, *args) -> None:
        sys.stdout.write(f"[JobHunter] {self.address_string()} - {format % args}\n")


def get_lan_ip() -> str:
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as s:
            s.connect(("8.8.8.8", 80))
            return s.getsockname()[0]
    except OSError:
        return "127.0.0.1"


def main() -> None:
    auto_crop_white_border_icons()
    port = int(os.environ.get("PORT", "8000"))
    lan_ip = get_lan_ip()
    server = ThreadingHTTPServer(("0.0.0.0", port), JobHunterHandler)
    print(f"  -> Open on PC:     http://127.0.0.1:{port}")
    print(f"  -> Open on LAN:    http://{lan_ip}:{port}")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down JobHunter AI...")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
