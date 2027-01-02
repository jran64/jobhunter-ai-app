import base64
import copy
import csv
import email
import html
import imaplib
import ipaddress
import json
import mimetypes
import os
import re
import shutil
import signal
import socket
import subprocess
import sys
import threading
import urllib.parse
import webbrowser
import xml.etree.ElementTree as ET
import zipfile
import zlib
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from email.header import decode_header
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

import requests

try:
    from google import genai
except ImportError:
    genai = None

try:
    from schemas import ResumeDoc, JobDescriptionDoc
    from ingest import extract_structured
except ImportError:
    ResumeDoc = None
    JobDescriptionDoc = None
    extract_structured = None


def parse_resume_and_jd_structured(resume_text: str, jd_text: str) -> dict:
    if not extract_structured or not ResumeDoc or not JobDescriptionDoc:
        return {"error": "Structured ingestion modules not available."}
    resume_doc = extract_structured(
        resume_text,
        ResumeDoc,
        "Extract strictly from the text. Preserve original facts and numbers. Assign sequential IDs: exp_1, exp_2 for roles; exp_1_b1, exp_1_b2 for bullets.",
    )
    jd_doc = extract_structured(
        jd_text,
        JobDescriptionDoc,
        "Extract strictly from the text. Assign sequential IDs: req_1, req_2 for required/experience; pref_1, pref_2 for preferred.",
    )
    return {
        "resume": resume_doc.model_dump(),
        "job_description": jd_doc.model_dump(),
    }

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
except ImportError:
    openpyxl = None

try:
    from PIL import Image, ImageChops
except ImportError:
    Image = None
    ImageChops = None

try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None


# ==========================================
# 1. PORTABLE PATHS & USER CONFIGURATION
# ==========================================
APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(APP_DIR, "jobhunter_data")
DEFAULT_RESUMES_DIR = os.path.join(DATA_DIR, "resumes")
CONFIG_FILE = os.path.join(DATA_DIR, "user_config.json")
APPLIED_LOG_FILE = os.path.join(DATA_DIR, "applied_jobs.json")
FILED_SITES_FILE = os.path.join(DATA_DIR, "autofill_sites.json")
CUSTOM_SITES_FILE = os.path.join(DATA_DIR, "custom_sites.json")
EMAIL_ALERTS_FILE = os.path.join(DATA_DIR, "company_email_alerts.json")
EXCEL_TRACKER_FILE = os.path.join(DATA_DIR, "applied_jobs_tracker.xlsx")
ASSETLINKS_PRIMARY = os.path.join(DATA_DIR, "assetlinks.json")
ASSETLINKS_ROOT = os.path.join(APP_DIR, "assetlinks.json")
MANIFEST_FILE = os.path.join(APP_DIR, "manifest.json")
OFFLINE_FILE = os.path.join(APP_DIR, "offline.html")

APP_TAGLINE = (
    "Tired of job searching? Just Got a Speed Upgrade. One click Job Hunting!!! "
    "Try this app. A quick, effortless way to apply, auto-fill, check, and track—all in one place!"
)


def load_local_env(env_path: str) -> bool:
    if not os.path.isfile(env_path):
        return False
    loaded_any = False
    try:
        with open(env_path, "r", encoding="utf-8-sig") as f:
            for raw_line in f:
                line = raw_line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, val = line.split("=", 1)
                key = key.strip().lstrip("\ufeff")
                val = val.strip()
                if len(val) >= 2 and (
                    (val.startswith('"') and val.endswith('"'))
                    or (val.startswith("'") and val.endswith("'"))
                ):
                    val = val[1:-1]
                if key:
                    os.environ[key] = val
                    loaded_any = True
    except Exception as exc:
        print(f"[env] Failed to load {env_path}: {exc}", file=sys.stderr)
    return loaded_any


load_local_env(os.path.join(DATA_DIR, ".env"))
load_local_env(os.path.join(APP_DIR, ".env"))

PRO_CONTACT_EMAIL = os.getenv("PRO_CONTACT_EMAIL", "").strip()
PRO_DISABLED_FOR_TESTING = False
import json as _json, hmac as _hmac, hashlib as _hashlib, time as _time

from pwa_twa_patch import (
    PWA_HEAD_SNIPPET,
    register_flask_pwa_routes,
    try_handle_pwa_http_handler,
)
PRO_PASS_SECRET = os.getenv("PRO_PASS_SECRET", "change-me-in-render-env").strip()
PRO_PASSES_JSON = os.getenv("PRO_PASSES_JSON", "{}").strip()
PRO_COOKIE_NAME = "jh_pro_pass"

def _load_pro_passes():
    try:
        data = _json.loads(PRO_PASSES_JSON or "{}")
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}

def _sign_pass(code: str, exp_ts: int) -> str:
    msg = f"{code}:{exp_ts}".encode("utf-8")
    sig = _hmac.new(PRO_PASS_SECRET.encode("utf-8"), msg, _hashlib.sha256).hexdigest()
    return f"{code}.{exp_ts}.{sig}"

def _verify_pass_cookie(cookie_val: str) -> bool:
    if not cookie_val or cookie_val.count(".") != 2:
        return False
    code, exp_s, sig = cookie_val.split(".", 2)
    try:
        exp_ts = int(exp_s)
    except ValueError:
        return False
    if exp_ts < int(_time.time()):
        return False
    expected = _sign_pass(code, exp_ts).split(".", 2)[2]
    if not _hmac.compare_digest(sig, expected):
        return False
    passes = _load_pro_passes()
    meta = passes.get(code)
    if not isinstance(meta, dict):
        return False
    if meta.get("revoked"):
        return False
    return True

PRO_PREVIEW_ONLY = os.getenv("PRO_PREVIEW_ONLY", "1").strip().lower() in ("1", "true", "yes")

def is_pro_preview_only(handler=None) -> bool:
    if handler is not None and _request_has_pro_pass(handler):
        return False
    return PRO_PREVIEW_ONLY and not PRO_DISABLED_FOR_TESTING

def build_pro_preview_html(feature_name: str, summary: str) -> str:
    contact = PRO_CONTACT_EMAIL or "the JobHunter AI team"
    return f"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>{html.escape(feature_name)} (Pro Preview) &#8212; JobHunter AI</title>
  <style>
    body {{ font-family: system-ui, sans-serif; background: #0f172a; color: #f8fafc; margin: 0; padding: 32px 16px; display: grid; place-items: center; min-height: 100vh; }}
    .card {{ max-width: 640px; background: #1e293b; border: 2px solid #f7c64b; border-radius: 16px; padding: 28px; box-shadow: 0 12px 30px rgba(0,0,0,0.35); }}
    .badge {{ display: inline-block; background: #f7c64b; color: #081a3b; font-weight: 900; font-size: 0.78rem; padding: 4px 10px; border-radius: 999px; letter-spacing: 0.06em; text-transform: uppercase; margin-bottom: 10px; }}
    h1 {{ margin: 0 0 10px; font-size: 1.5rem; }}
    p {{ color: #cbd5e1; line-height: 1.55; margin: 0 0 18px; }}
    .preview-box {{ background: #0f172a; border: 1px dashed #475569; border-radius: 10px; padding: 14px; color: #94a3b8; font-size: 0.9rem; margin-bottom: 18px; }}
    .actions {{ display: flex; gap: 10px; flex-wrap: wrap; }}
    a {{ display: inline-block; padding: 10px 16px; border-radius: 8px; font-weight: 800; text-decoration: none; }}
    .btn-gold {{ background: #f7c64b; color: #081a3b; }}
    .btn-back {{ background: #334155; color: #f8fafc; }}
  </style>
</head>
<body>
  <div class="card">
    <span class="badge">Pro Feature ? Preview Only</span>
    <h1>{html.escape(feature_name)}</h1>
    <p>{html.escape(summary)}</p>
    <div class="preview-box">Preview mode is active. Upgrade to <strong>JobHunter AI Pro</strong> to unlock full scheduling, live inbox reply scanning, full mock tests, and AI interview prep. Contact: <strong>{html.escape(contact)}</strong></div>
    <div class="actions">
      <a class="btn-back" href="/">&larr; Back to JobHunter AI</a>
      <a class="btn-gold" href="mailto:{html.escape(PRO_CONTACT_EMAIL)}?subject=Upgrade%20to%20JobHunter%20AI%20Pro">Unlock Pro</a>
    </div>
  </div>
</body>
</html>"""

CLEAN_START = os.getenv("CLEAN_START", "").strip().lower() in ("1", "true", "yes") or "--clean" in sys.argv

DEFAULT_USER_CONFIG = {
    "name": "",
    "first_name": "",
    "last_name": "",
    "email": "",
    "phone": "",
    "linkedin": "",
    "full_location": "",
    "resumes_dir": "",
}

CURATED_PORTALS = [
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
    "description": APP_TAGLINE,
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
  <meta name="theme-color" content="#0f172a" />
  <title>Offline — JobHunter AI</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; background: #0f172a; color: #f8fafc; margin: 0; padding: 2rem; display: grid; place-items: center; min-height: 100vh; }
    .card { max-width: 480px; background: #1e293b; border: 1px solid #334155; border-radius: 14px; padding: 1.75rem; }
    h1 { margin: 0 0 0.5rem; font-size: 1.35rem; }
    p { color: #cbd5e1; line-height: 1.5; margin: 0 0 1.25rem; }
    .actions { display: flex; gap: 0.75rem; flex-wrap: wrap; }
    button, a { display: inline-block; background: #38bdf8; color: #0f172a; font-weight: 600; text-decoration: none; border: none; border-radius: 8px; padding: 0.65rem 1rem; cursor: pointer; }
    a.secondary { background: #334155; color: #f8fafc; }
  </style>
</head>
<body>
  <div class="card">
    <h1>You are currently offline</h1>
    <p>JobHunter AI couldn't reach the network. Reconnect to fetch live boards or check inbox replies, or return to your workspace.</p>
    <div class="actions">
      <button type="button" onclick="location.reload()">Try Again</button>
      <a class="secondary" href="/">Home</a>
    </div>
  </div>
</body>
</html>
"""

PRIVACY_HTML = """<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <meta name="theme-color" content="#0b1120" />
  <title>Privacy Policy — JobHunter AI</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; background: #0b1120; color: #e2e8f0; margin: 0; padding: 2rem 1rem; line-height: 1.65; }
    main { max-width: 860px; margin: 0 auto; background: #111827; border: 1px solid #1f2937; border-radius: 16px; padding: 2rem; }
    h1 { margin-top: 0; color: #f8fafc; font-size: 1.85rem; }
    h2 { color: #38bdf8; font-size: 1.15rem; margin-top: 1.6rem; }
    ul { padding-left: 1.25rem; }
    li { margin-bottom: 0.45rem; }
    a { color: #7dd3fc; }
    .meta { color: #94a3b8; font-size: 0.9rem; margin-bottom: 1.25rem; }
    .top-link { display: inline-block; margin-bottom: 1rem; color: #38bdf8; text-decoration: none; font-weight: 600; }
  </style>
</head>
<body>
  <main>
    <a class="top-link" href="/">&larr; Back to JobHunter AI</a>
    <h1>Privacy Policy for JobHunter AI</h1>
    <div class="meta">Last updated: December 24, 2026 &bull; App: JobHunter AI</div>
    <p>JobHunter AI helps job seekers discover opportunities, check resume alignment, prepare application auto-fill details, track applications, and monitor optional inbox replies. We do not sell personal profile data or resumes to third-party data brokers.</p>
    <h2>1. Information Handled</h2>
    <ul>
      <li><strong>Profile &amp; Auto-Fill Data:</strong> Name, email, phone, optional profile/portfolio URL, location, and auto-fill snippets you configure for job applications.</li>
      <li><strong>Resumes &amp; Tracker Records:</strong> Resumes in your configured or uploaded folder, application history, saved auto-fill sites, and tracker logs.</li>
      <li><strong>Optional Inbox Reply Alerts:</strong> When environment credentials are configured for inbox checks, message headers are inspected to match replies against tracked companies and roles.</li>
      <li><strong>Optional AI Custom Scraper &amp; Prep:</strong> If an AI API key is configured, job descriptions and resume context are used to extract listings or generate ATS gap checks, interview prep, and mock tests.</li>
    </ul>
    <h2>2. External Job Portals &amp; Pro Features</h2>
    <p>JobHunter AI links out to job boards and career sites. Submitting applications on external portals is governed by each portal's privacy policy. Contact <strong></strong> for support.</p>
    <h2>3. Data Control &amp; Contact</h2>
    <p>You can update or clear saved profile settings, resumes, and tracker files in your configured data directory (such as <code>jobhunter_data/</code>), or use the Complete Reset button in your browser.</p>
  </main>
</body>
</html>
"""

CALENDAR_HTML = r"""<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Interview &amp; Follow-Up Calendar — JobHunter AI</title>
  <style>
    body { font-family: system-ui, -apple-system, sans-serif; background: #0f172a; color: #f8fafc; margin: 0; padding: 24px; line-height: 1.5; }
    .box { max-width: 820px; margin: 0 auto; background: #1e293b; border: 1px solid #334155; border-radius: 16px; padding: 24px; box-shadow: 0 12px 28px rgba(0,0,0,0.3); }
    a.back { color: #38bdf8; text-decoration: none; font-weight: 700; display: inline-block; margin-bottom: 14px; }
    h1 { margin: 0 0 8px; font-size: 1.5rem; }
    p.sub { color: #cbd5e1; margin: 0 0 18px; }
    .form-grid { display: grid; grid-template-columns: 1.4fr 1fr auto; gap: 10px; }
    @media (max-width: 680px) { .form-grid { grid-template-columns: 1fr; } }
    input { padding: 10px 12px; border-radius: 8px; border: 1px solid #475569; background: #0f172a; color: #f8fafc; font-size: 0.95rem; }
    button, a.btn { background: #38bdf8; color: #0f172a; border: none; border-radius: 8px; padding: 10px 16px; font-weight: 800; cursor: pointer; text-decoration: none; display: inline-flex; align-items: center; justify-content: center; }
    button:hover, a.btn:hover { background: #7dd3fc; }
    .list { margin-top: 22px; display: grid; gap: 10px; }
    .item { background: #0f172a; border: 1px solid #334155; border-radius: 10px; padding: 14px 16px; display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-wrap: wrap; }
    .empty { color: #94a3b8; font-size: 0.92rem; }
  </style>
</head>
<body>
  <div class="box">
    <a class="back" href="/">&larr; Back to JobHunter AI</a>
    <h1>&#128197; Interview &amp; Follow-Up Calendar</h1>
    <p class="sub">Schedule interview reminders or follow-ups and launch them in Google Calendar.</p>
    <div class="form-grid">
      <input id="evTitle" type="text" placeholder="Event title (e.g., Interview — Data Analyst)" />
      <input id="evDate" type="datetime-local" />
      <button type="button" id="addEvBtn">Save &amp; Open Google Calendar</button>
    </div>
    <div class="list" id="evList"></div>
  </div>
  <script>
    const KEY = "jobhunter_ai_followup_reminders_v1";
    const params = new URLSearchParams(window.location.search);
    if (params.get("title")) document.getElementById("evTitle").value = params.get("title");
    const pad = n => String(n).padStart(2, "0");
    const nextDay = new Date(Date.now() + 24 * 60 * 60 * 1000);
    document.getElementById("evDate").value = `${nextDay.getFullYear()}-${pad(nextDay.getMonth() + 1)}-${pad(nextDay.getDate())}T10:00`;
    function escCal(s) { return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); }
    function loadEvents() { try { return JSON.parse(localStorage.getItem(KEY) || "[]"); } catch { return []; } }
    function saveEvents(items) { try { localStorage.setItem(KEY, JSON.stringify(items)); } catch {} }
    function toGcalLink(title, dueAt) {
      const start = new Date(dueAt);
      const end = new Date(start.getTime() + 30 * 60000);
      const fmt = d => d.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, "");
      const q = new URLSearchParams({ action: "TEMPLATE", text: title || "Job Interview", details: "Scheduled via JobHunter AI", dates: `${fmt(start)}/${fmt(end)}` });
      return `https://calendar.google.com/calendar/render?${q.toString()}`;
    }
    function renderEvents() {
      const list = document.getElementById("evList");
      const items = loadEvents();
      if (!items.length) {
        list.innerHTML = '<div class="empty">No scheduled reminders yet. Add one above to open Google Calendar.</div>';
        return;
      }
      list.innerHTML = items.map(it => {
        const dtLabel = new Date(it.dueAt).toLocaleString();
        const url = toGcalLink(it.title, it.dueAt);
        return `<div class="item">
          <div><strong>${escCal(it.title)}</strong><br/><small style="color:#94a3b8;">${escCal(dtLabel)}</small></div>
          <a class="btn" href="${url}" target="_blank" rel="noopener">Open in Google Calendar &#8599;</a>
        </div>`;
      }).join("");
    }
    document.getElementById("addEvBtn").addEventListener("click", () => {
      const title = document.getElementById("evTitle").value.trim() || "Job Interview";
      const dueAt = document.getElementById("evDate").value;
      if (!dueAt) return;
      const items = loadEvents();
      items.unshift({ title, dueAt, company: "", role: title });
      saveEvents(items);
      renderEvents();
      window.open(toGcalLink(title, dueAt), "_blank", "noopener");
    });
    renderEvents();
  </script>
</body>
</html>
"""

RESUME_TEXT_CACHE: dict[str, tuple[float, str]] = {}
EXCEL_DEBOUNCE_LOCK = threading.Lock()
EXCEL_TIMER: threading.Timer | None = None
FETCH_CANCEL_EVENT = threading.Event()


def _is_safe_http_url(raw_url: str) -> bool:
    try:
        parsed = urlparse((raw_url or "").strip())
        if parsed.scheme.lower() not in ("http", "https"):
            return False
        host = (parsed.hostname or "").strip().lower()
        if not host or host in ("localhost", "metadata.google.internal"):
            return False
        try:
            ip = ipaddress.ip_address(host)
            if ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_reserved or ip.is_multicast:
                return False
        except ValueError:
            pass
        return True
    except Exception:
        return False


def get_effective_resumes_dir(resumes_dir: str) -> str:
    clean_dir = (resumes_dir or "").strip()
    if clean_dir:
        return clean_dir
    os.makedirs(DEFAULT_RESUMES_DIR, exist_ok=True)
    return DEFAULT_RESUMES_DIR


def load_user_config() -> dict:
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(DEFAULT_RESUMES_DIR, exist_ok=True)
    cfg = dict(DEFAULT_USER_CONFIG)
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                saved = json.load(f)
                if isinstance(saved, dict):
                    for k, v in saved.items():
                        if k in DEFAULT_USER_CONFIG and v is not None:
                            cfg[k] = v
        except Exception:
            pass
    cfg["resumes_dir"] = (cfg.get("resumes_dir") or "").strip()
    return cfg


def save_user_config(cfg: dict) -> dict:
    os.makedirs(DATA_DIR, exist_ok=True)
    clean_cfg = dict(DEFAULT_USER_CONFIG)
    for k in DEFAULT_USER_CONFIG:
        if k in cfg and cfg[k] is not None:
            clean_cfg[k] = cfg[k]
    full_name = (clean_cfg.get("name") or "").strip()
    parts = full_name.split()
    clean_cfg["first_name"] = parts[0] if parts else ""
    clean_cfg["last_name"] = " ".join(parts[1:]) if len(parts) > 1 else ""
    resumes_dir = (clean_cfg.get("resumes_dir") or "").strip()
    clean_cfg["resumes_dir"] = resumes_dir
    os.makedirs(resumes_dir or DEFAULT_RESUMES_DIR, exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(clean_cfg, f, indent=2)
    return clean_cfg


def wipe_all_testing_credentials_and_files() -> dict:
    RESUME_TEXT_CACHE.clear()
    clean_cfg = save_user_config(dict(DEFAULT_USER_CONFIG))
    for path in (APPLIED_LOG_FILE, FILED_SITES_FILE, CUSTOM_SITES_FILE, EMAIL_ALERTS_FILE, EXCEL_TRACKER_FILE):
        try:
            if os.path.isfile(path):
                os.remove(path)
        except Exception:
            pass
    if os.path.isdir(DEFAULT_RESUMES_DIR):
        for fname in os.listdir(DEFAULT_RESUMES_DIR):
            fpath = os.path.join(DEFAULT_RESUMES_DIR, fname)
            try:
                if os.path.isfile(fpath):
                    os.remove(fpath)
            except Exception:
                pass
    return clean_cfg


HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, application/xml, text/xml, */*",
}


# ==========================================
# 2. SCORING & ELIGIBILITY CONFIGURATION
# ==========================================
MIN_COMPOSITE_SCORE = 25.0
MIN_MUST_HAVE_SKILLS = 0
MIN_TOTAL_SKILLS = 1

INDIA_TERMS = [
    "india", "hyderabad", "bengaluru", "bangalore", "mumbai", "pune",
    "chennai", "delhi", "ncr", "gurgaon", "gurugram", "noida", "kolkata",
    "apac", "asia pacific", "asia", "ist", "utc+5:30", "gmt+5:30",
]
GLOBAL_REMOTE_TERMS = ["anywhere", "global", "worldwide", "work from anywhere", "international"]
NON_INDIA_LOCATIONS = [
    "north america", "americas", "namer", "latam", "latin america",
    "emea", "europe", "eu only", "eea", "uk & ireland", "anz", "mena", "africa",
    "us only", "u.s. only", "usa only", "cet", "est", "pst", "cst", "mst",
    "usa", "u.s.a", "u.s.", "united states", "canada", "mexico", "brazil",
    "argentina", "colombia", "chile", "uk", "united kingdom", "england",
    "scotland", "ireland", "germany", "france", "spain", "italy", "netherlands",
    "poland", "bulgaria", "romania", "portugal", "sweden", "norway", "denmark",
    "finland", "switzerland", "austria", "belgium", "ukraine", "philippines",
    "singapore", "japan", "china", "south korea", "australia", "new zealand",
    "nigeria", "south africa", "kenya", "egypt", "uae", "dubai", "saudi arabia",
    "israel", "san francisco", "new york", "austin", "seattle", "boston",
    "chicago", "los angeles", "denver", "atlanta", "arlington", "london",
    "berlin", "toronto", "vancouver", "sydney", "melbourne", "tokyo", "manila",
    "cupertino",
]
NON_INDIA_AUTH_PHRASES = [
    "authorized to work in the us", "authorized to work in the u.s",
    "authorized to work in the united states", "us work authorization",
    "u.s. work authorization", "must reside in the us", "must reside in the u.s",
    "must reside in the united states", "based in the us", "based in the u.s",
    "based in the united states", "us citizens only", "u.s. citizens only",
    "us residents only", "must be located in the us", "must be located in the united states",
    "eligible to work in the uk", "right to work in the uk",
    "based in canada", "reside in canada", "hybrid",
]
EXCLUDED_TITLES = [
    "ux research", "machine learning", "ml/algos", "drg", "medical coding",
    "nurse", "physician", "slovak",
]
TARGET_TITLES = [
    "quality assurance", "qa", "operations", "compliance", "audit", "auditor",
    "risk", "data analyst", "data analytics", "business analyst",
    "business intelligence", "bi developer", "bi analyst", "power bi",
    "dashboard", "project manager", "program manager", "product owner", "scrum",
    "supply chain", "process improvement", "trust", "governance", "research",
    "insights", "reporting analyst", "analytics engineer", "data scientist",
]
MUST_HAVE_SKILLS = [
    "sql", "excel", "power bi", "audit", "quality assurance", "root cause",
    "operations", "kpi", "supply chain", "six sigma", "iso", "dax", "power query",
]
BONUS_SKILLS = [
    "python", "pandas", "agile", "scrum", "stakeholder", "dashboard",
    "reporting", "data visualization", "data cleaning", "requirements",
    "surveillance", "governance", "risk", "analysis", "statistical",
    "research", "business intelligence", "process improvement",
]

GREENHOUSE_BOARDS = {
    "Cloudflare": "cloudflare", "DigitalOcean": "digitalocean", "DuckDuckGo": "duckduckgo",
    "Faire": "faire", "Hims & Hers": "himshers", "LogicGate": "logicgate",
    "Patreon": "patreon", "Rec Room": "recroom", "VAST Data": "vastdata",
    "VGS": "vgs", "Abnormal Security": "abnormalsecurity", "Upstart": "upstart",
    "Renaissance": "renaissance", "DealHub": "dealhub", "Beekeeper": "beekeeper",
    "Intrado": "intrado", "GitLab": "gitlab", "Twilio": "twilio",
    "Automattic": "automattic", "Sanity": "sanity", "Wellhub": "wellhub",
    "Wikimedia Foundation": "wikimedia", "Invisible Tech": "invisible", "Verra": "verra",
}
LEVER_BOARDS = {
    "Workera": "workera", "UserGems": "usergems", "Welocalize": "weloglobal",
    "Outliant": "outliant", "Yodo1": "yodo1", "Kraken": "kraken",
    "Intellistack": "formstack", "Clipboard Health": "clipboardhealth", "LeadSimple": "leadsimple",
}
ASHBY_BOARDS = {
    "Census": "census", "Sorcero": "sorcero", "Zapier": "zapier", "Deel": "deel",
    "PostHog": "posthog", "Supabase": "supabase", "Chainlink Labs": "chainlink",
    "Metabase": "metabase", "Xapo Bank": "xapobank", "Study.com": "study",
}


# ==========================================
# 3. PWA, ICON & STORE ASSET HELPERS
# ==========================================
def resolve_assetlinks_bytes() -> bytes:
    for candidate in (ASSETLINKS_PRIMARY, ASSETLINKS_ROOT):
        if os.path.isfile(candidate):
            try:
                with open(candidate, "rb") as f:
                    content = f.read().strip()
                    if content:
                        return content
            except Exception:
                pass
    env_json = os.environ.get("ASSETLINKS_JSON", "").strip()
    if env_json:
        return env_json.encode("utf-8")
    return b"[]"

def load_manifest_bytes() -> bytes:
    if os.path.isfile(MANIFEST_FILE):
        try:
            with open(MANIFEST_FILE, "rb") as f:
                content = f.read().strip()
                if content:
                    return content
        except Exception:
            pass
    return json.dumps(DEFAULT_MANIFEST, indent=2).encode("utf-8")


def load_offline_bytes() -> bytes:
    if os.path.isfile(OFFLINE_FILE):
        try:
            with open(OFFLINE_FILE, "rb") as f:
                content = f.read().strip()
                if content:
                    return content
        except Exception:
            pass
    return OFFLINE_HTML.encode("utf-8")


def auto_crop_white_border_icons(sizes=(192, 512)) -> None:
    if Image is None or ImageChops is None:
        return
    for size in sizes:
        icon_path = os.path.join(APP_DIR, f"icon-{size}.png")
        if not os.path.isfile(icon_path):
            continue
        try:
            with Image.open(icon_path) as img:
                rgba = img.convert("RGBA")
                w, h = rgba.size
                pix = rgba.load()
                min_x, min_y, max_x, max_y = w, h, -1, -1
                for y in range(h):
                    for x in range(w):
                        r, g, b, a = pix[x, y]
                        if a > 20 and not (r > 242 and g > 242 and b > 242):
                            if x < min_x: min_x = x
                            if y < min_y: min_y = y
                            if x > max_x: max_x = x
                            if y > max_y: max_y = y
                if max_x >= min_x and max_y >= min_y:
                    cropped = rgba.crop((min_x, min_y, max_x + 1, max_y + 1))
                    cw, ch = cropped.size
                    side = max(cw, ch)
                    canvas = Image.new("RGBA", (side, side), (255, 255, 255, 255))
                    canvas.paste(cropped, ((side - cw) // 2, (side - ch) // 2), cropped)
                    canvas.resize((size, size), Image.Resampling.LANCZOS).save(icon_path, format="PNG")
        except Exception:
            continue


# ==========================================
# 4. PERSISTENT STORAGE & DEBOUNCED EXCEL
# ==========================================
def normalize_job_id(title: str, company: str, url: str = "") -> str:
    clean_url = (url or "").split("?")[0].strip().lower()
    if clean_url and clean_url != "#":
        return clean_url
    return f"{(title or '').strip().lower()}::{(company or '').strip().lower()}"


def extract_site_domain(url: str) -> str:
    try:
        parsed = urllib.parse.urlparse((url or "").strip().lower())
        host = parsed.netloc.replace("www.", "")
        if not host:
            return ""
        if any(ats in host for ats in ("greenhouse.io", "lever.co", "ashbyhq.com", "myworkdayjobs.com")):
            parts = [p for p in parsed.path.split("/") if p]
            if parts:
                return f"{host}/{parts[0]}"
        return host
    except Exception:
        return ""


def get_clean_company_domain(job: dict) -> str:
    dom = (job.get("siteDomain") or extract_site_domain(job.get("applyUrl", "")) or "").strip().lower()
    dom = dom.replace("www.", "").split("/")[0]
    generic_hosts = {
        "greenhouse.io", "lever.co", "ashbyhq.com", "myworkdayjobs.com",
        "remotive.com", "remoteok.com", "jobicy.com", "himalayas.app",
        "workingnomads.com", "freelancer.com", "guru.com", "truelancer.com",
        "arbeitnow.com", "remote.co", "naukri.com", "linkedin.com",
        "indeed.com", "foundit.in", "wellfound.com", "instahyre.com",
        "internshala.com", "glassdoor.com", "weworkremotely.com", "cutshort.io",
    }
    if dom and "." in dom and dom not in generic_hosts:
        return dom
    comp_slug = re.sub(r"[^a-z0-9]", "", (job.get("company") or "").lower())
    return f"{comp_slug}.com" if comp_slug else "company.com"


def load_applied_records() -> dict[str, dict]:
    records = {}
    os.makedirs(DATA_DIR, exist_ok=True)
    if os.path.exists(APPLIED_LOG_FILE):
        try:
            with open(APPLIED_LOG_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    for k, v in data.items():
                        key = str(k).lower().strip()
                        records[key] = v if isinstance(v, dict) else {"applied": bool(v), "seen": False}
                elif isinstance(data, list):
                    for k in data:
                        records[str(k).lower().strip()] = {"applied": True, "seen": True}
        except Exception:
            pass
    return records


def load_applied_history() -> set[str]:
    return {k for k, v in load_applied_records().items() if isinstance(v, dict) and v.get("applied")}


def save_applied_history_from_jobs(jobs: list[dict]) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    history = load_applied_records()
    for j in jobs:
        if j.get("applied") or j.get("seen"):
            is_applied = bool(j.get("applied"))
            is_seen = bool(j.get("seen")) or is_applied
            meta = {
                "applied": is_applied,
                "seen": is_seen,
                "title": j.get("title", ""),
                "company": j.get("company", ""),
                "applyUrl": j.get("applyUrl", ""),
                "resumeFile": j.get("resumeFile", ""),
                "siteDomain": j.get("siteDomain", ""),
                "seenAt": j.get("seenAt") or (j.get("appliedAt") if is_seen else ""),
                "appliedAt": j.get("appliedAt") if is_applied else "",
            }
            history[normalize_job_id(j.get("title", ""), j.get("company", ""), j.get("applyUrl", ""))] = meta
            history[normalize_job_id(j.get("title", ""), j.get("company", ""), "")] = meta
    with open(APPLIED_LOG_FILE, "w", encoding="utf-8") as f:
        json.dump(history, f, indent=2)


def load_filed_sites() -> dict[str, dict]:
    os.makedirs(DATA_DIR, exist_ok=True)
    if os.path.exists(FILED_SITES_FILE):
        try:
            with open(FILED_SITES_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, dict):
                    return data
        except Exception:
            pass
    return {}


def save_filed_sites(sites_map: dict[str, dict]) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(FILED_SITES_FILE, "w", encoding="utf-8") as f:
        json.dump(sites_map, f, indent=2)


def record_filed_site(job: dict, user_cfg: dict) -> dict[str, dict]:
    sites = load_filed_sites()
    domain = extract_site_domain(job.get("applyUrl", ""))
    if domain:
        existing = sites.get(domain, {})
        sites[domain] = {
            "domain": domain,
            "company": job.get("company", existing.get("company", "")),
            "last_filed": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "count": existing.get("count", 0) + 1,
            "resume_used": job.get("resumeFile", ""),
            "jd_url": job.get("applyUrl", ""),
            "role_title": job.get("title", ""),
            "profile_snapshot": dict(user_cfg),
        }
        save_filed_sites(sites)
    return sites


def load_saved_custom_sites() -> list[dict]:
    os.makedirs(DATA_DIR, exist_ok=True)
    if os.path.exists(CUSTOM_SITES_FILE):
        try:
            with open(CUSTOM_SITES_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                if isinstance(data, list):
                    return data
        except Exception:
            pass
    return []


def save_custom_sites(sites: list[dict]) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(CUSTOM_SITES_FILE, "w", encoding="utf-8") as f:
        json.dump(sites, f, indent=2)


def list_user_resumes(resumes_dir: str) -> list[str]:
    found = set()
    for d in ((resumes_dir or "").strip(), DEFAULT_RESUMES_DIR):
        if not d or not os.path.isdir(d):
            continue
        try:
            for f in os.listdir(d):
                if os.path.isfile(os.path.join(d, f)) and f.lower().endswith((".pdf", ".doc", ".docx", ".txt")):
                    found.add(f)
        except Exception:
            continue
    return sorted(found)


def resolve_resume_path(resume_file: str, resumes_dir: str) -> str:
    clean_file = os.path.basename((resume_file or "").strip())
    if not clean_file:
        return ""
    for directory in (resumes_dir, DEFAULT_RESUMES_DIR):
        clean_dir = (directory or "").strip()
        if clean_dir:
            candidate = os.path.join(clean_dir, clean_file)
            if os.path.isfile(candidate):
                return candidate
    return ""


def remove_resume_file(resume_file: str, resumes_dir: str) -> bool:
    clean_file = os.path.basename((resume_file or "").strip())
    if not clean_file:
        return False
    removed = False
    for directory in (resumes_dir, DEFAULT_RESUMES_DIR):
        clean_dir = (directory or "").strip()
        if clean_dir:
            candidate = os.path.join(clean_dir, clean_file)
            if os.path.isfile(candidate):
                try:
                    os.remove(candidate)
                    RESUME_TEXT_CACHE.pop(candidate, None)
                    removed = True
                except Exception:
                    pass
    return removed


def _extract_text_from_pdf_bytes(raw_bytes: bytes) -> str:
    extracted_chunks = []

    def _parse_pdf_content_stream(decoded_text: str) -> list[str]:
        lines = []
        for block in re.findall(r"\[(.*?)\]\s*TJ|\((.*?)\)\s*Tj", decoded_text, flags=re.S):
            raw_seg = block[0] if block[0] else block[1]
            piece = "".join(re.findall(r"\((.*?)\)", raw_seg, flags=re.S)) if block[0] else raw_seg
            piece = (
                piece.replace(r"\(", "(").replace(r"\)", ")").replace(r"\\", "\\")
                .replace(r"\n", " ").replace(r"\r", " ").replace(r"\t", " ")
            )
            piece = re.sub(r"\\[0-7]{1,3}", " ", piece)
            piece = re.sub(r"[^\x20-\x7E]+", " ", piece).strip()
            if piece:
                lines.append(piece)
        return lines

    for m in re.finditer(rb"stream[\r\n]+(.*?)[\r\n]+endstream", raw_bytes, flags=re.S):
        stream_data = m.group(1)
        header_window = raw_bytes[max(0, m.start() - 250):m.start()]
        decompressed = None
        if b"ASCII85Decode" in header_window and b"FlateDecode" in header_window:
            try:
                decompressed = zlib.decompress(base64.a85decode(stream_data.strip(), adobe=True))
            except Exception:
                try:
                    decompressed = zlib.decompress(base64.a85decode(stream_data.strip(), adobe=False))
                except Exception:
                    decompressed = None
        elif b"FlateDecode" in header_window:
            try:
                decompressed = zlib.decompress(stream_data)
            except Exception:
                decompressed = None
        else:
            decompressed = stream_data
        if decompressed:
            extracted_chunks.extend(_parse_pdf_content_stream(decompressed.decode("latin-1", errors="ignore")))

    return re.sub(r"\s+", " ", " ".join(extracted_chunks)).strip()


def read_resume_excerpt(resume_file: str, resumes_dir: str, max_chars: int = 3500) -> str:
    clean_requested = os.path.basename((resume_file or "").strip())
    path = resolve_resume_path(clean_requested, resumes_dir) if clean_requested else ""
    if not path or not os.path.isfile(path):
        if clean_requested:
            return ""
        available = list_user_resumes(resumes_dir)
        if available:
            path = resolve_resume_path(available[0], resumes_dir)
    if not path or not os.path.isfile(path):
        return ""

    try:
        mtime = os.path.getmtime(path)
        cached = RESUME_TEXT_CACHE.get(path)
        if cached and cached[0] == mtime:
            return cached[1][:max_chars]
    except Exception:
        mtime = 0.0

    ext = os.path.splitext(path)[1].lower()
    cleaned = ""
    try:
        if ext == ".docx":
            with zipfile.ZipFile(path) as zf:
                root = ET.fromstring(zf.read("word/document.xml"))
            cleaned = re.sub(r"\s+", " ", " ".join(el.text for el in root.iter() if el.text)).strip()
        elif ext == ".pdf":
            if PdfReader is not None:
                try:
                    reader = PdfReader(path)
                    cleaned = re.sub(r"\s+", " ", " ".join((page.extract_text() or "") for page in reader.pages[:8])).strip()
                except Exception:
                    pass
            if not cleaned and shutil.which("pdftotext"):
                try:
                    proc = subprocess.run(["pdftotext", "-q", path, "-"], capture_output=True, text=True, timeout=8)
                    cleaned = re.sub(r"\s+", " ", proc.stdout or "").strip()
                except Exception:
                    pass
            if not cleaned:
                with open(path, "rb") as f:
                    cleaned = _extract_text_from_pdf_bytes(f.read())
        elif ext == ".txt":
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                cleaned = re.sub(r"\s+", " ", f.read()).strip()
        else:
            with open(path, "rb") as f:
                raw = f.read(max_chars * 4)
            words = re.findall(r"[A-Za-z][A-Za-z0-9\.\,\-\+\#\/\@\(\)\:\;\s]{3,}", raw.decode("latin-1", errors="ignore"))
            cleaned = re.sub(r"\s+", " ", " ".join(words)).strip()
        if mtime:
            RESUME_TEXT_CACHE[path] = (mtime, cleaned)
        return cleaned[:max_chars]
    except Exception:
        return f"Uploaded Resume File: {os.path.basename(path)}"


def summarize_jd_bullets(raw_desc: str, matched_skills: list[dict] | None = None, max_bullets: int = 8) -> str:
    text = re.sub(r"\s+", " ", (raw_desc or "")).strip()
    if not text:
        return "• Salient JD details available via the role link."
    raw_parts = re.split(r"(?<=[.!?])\s+|\s+[•▪●\-–]\s+|\s*\|\s*", text)
    priority_terms = (
        "responsib", "require", "qualif", "experience", "develop", "build",
        "analy", "manage", "lead", "design", "sql", "python", "excel",
        "power bi", "dashboard", "kpi", "audit", "quality", "stakeholder",
        "report", "data", "degree", "years", "collaborat", "implement", "support",
    )
    scored_sentences, seen_norm = [], set()
    for part in raw_parts:
        s = part.strip(" -•▪●\t\r\n")
        if len(s) < 24 or len(s) > 240:
            continue
        low = s.lower()
        if any(skip in low for skip in ("equal opportunity", "eeo", "cookie", "privacy policy", "click here", "apply now", "criminal histories", "arrest or conviction", "fair chance", "e-verify", "revolutionize how the world interacts", "we use artificial intelligence (ai) to help")):
            continue
        if low[:45] in seen_norm:
            continue
        seen_norm.add(low[:45])
        scored_sentences.append((sum(1 for term in priority_terms if term in low), s))
    scored_sentences.sort(key=lambda x: x[0], reverse=True)
    chosen = [s for _, s in scored_sentences[:max_bullets]]
    if not chosen:
        fallback = text[:260].rsplit(" ", 1)[0]
        chosen = [fallback + ("..." if len(text) > 260 else "")]
    bullets = [f"• {item.rstrip('.')}" for item in chosen]
    if matched_skills:
        skill_names = [s["name"].upper() if len(s["name"]) <= 3 else s["name"].title() for s in matched_skills[:8]]
        if skill_names:
            bullets.append(f"• Key JD Skills: {', '.join(skill_names)}")
    return "\n".join(bullets[:max_bullets])


SKILL_DISPLAY_MAP = {
    "power bi": "Power BI",
    "power query": "Power Query",
    "sql": "SQL",
    "dax": "DAX",
    "kpi": "KPI",
    "iso": "ISO",
    "bi": "BI",
    "qa": "QA",
    "data visualization": "Data Visualization",
    "business intelligence": "Business Intelligence",
    "quality assurance": "Quality Assurance",
    "root cause": "Root Cause Analysis",
    "process improvement": "Process Improvement",
}


def _format_skill_label(s: str) -> str:
    key = (s or "").strip().lower()
    if not key:
        return ""
    if key in SKILL_DISPLAY_MAP:
        return SKILL_DISPLAY_MAP[key]
    return key.upper() if len(key) <= 3 else key.title()


SKILL_ALIASES = {
    "sql": {"sql", "t-sql", "tsql", "pl/sql", "plsql", "postgresql", "postgres", "mysql", "bigquery", "snowflake", "sqlite"},
    "excel": {"excel", "ms excel", "microsoft excel", "xlookup", "vlookup", "pivot table", "pivot tables", "spreadsheets", "xls", "xlsx"},
    "power bi": {"power bi", "powerbi", "pbi", "dax", "power query", "powerbi desktop"},
    "dax": {"dax", "data analysis expressions", "power bi"},
    "power query": {"power query", "m query", "get and transform", "power bi"},
    "audit": {"audit", "audits", "auditing", "internal audit", "quality audit", "iso audit", "compliance audit"},
    "quality assurance": {"quality assurance", "qa", "qc", "quality control", "zero defect", "defect"},
    "root cause": {"root cause", "rca", "root cause analysis", "5 whys", "fishbone", "corrective action", "capa"},
    "operations": {"operations", "operational", "ops", "logistics", "service delivery"},
    "kpi": {"kpi", "kpis", "key performance indicator", "key performance indicators", "metrics", "sla"},
    "supply chain": {"supply chain", "scm", "procurement", "inventory", "logistics", "demand planning"},
    "six sigma": {"six sigma", "lean six sigma", "dmaic", "green belt", "black belt"},
    "iso": {"iso", "iso 9001", "iso 27001", "iso auditing", "iso audit", "standards"},
    "data visualization": {"data visualization", "data viz", "visualization", "dashboards", "dashboard", "reporting"},
    "dashboard": {"dashboard", "dashboards", "power bi", "tableau", "looker", "reporting"},
    "reporting": {"reporting", "reports", "kpi reporting", "executive reporting", "analytics"},
    "business intelligence": {"business intelligence", "bi", "bi developer", "bi analyst", "power bi", "tableau"},
    "process improvement": {"process improvement", "continuous improvement", "ci", "lean", "workflow optimization"},
    "data cleaning": {"data cleaning", "data cleansing", "data wrangling", "data validation", "etl"},
    "stakeholder": {"stakeholder", "stakeholders", "cross functional", "cross-functional", "leadership"},
    "requirements": {"requirements", "brd", "frd", "user stories", "gap analysis"},
}


def _normalize_match_text(text: str) -> str:
    s = (text or "").lower()
    s = re.sub(r"[-_/]+", " ", s)
    s = re.sub(r"[^a-z0-9+#.\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _skill_present(norm_text: str, skill: str) -> bool:
    key = _normalize_match_text(skill)
    variants = SKILL_ALIASES.get(key, {key})
    tokens = set(norm_text.split())
    for v in variants:
        if " " in v:
            if v in norm_text:
                return True
        elif v in tokens:
            return True
    return False


def extract_jd_skills_and_requirements(job: dict) -> tuple[list[str], list[str], list[str]]:
    title = job.get("title", "Target Role")
    jd_text = (job.get("description") or "").strip() or summarize_jd_bullets(title, job.get("matchedSkills"))
    jd_full_lower = f"{title} {jd_text}".lower()
    matched_must = [kw for kw in MUST_HAVE_SKILLS if re.search(rf"\b{re.escape(kw)}\b", jd_full_lower)]
    matched_bonus = [kw for kw in BONUS_SKILLS if re.search(rf"\b{re.escape(kw)}\b", jd_full_lower)]
    core_jd_skills = list(dict.fromkeys(matched_must + matched_bonus))
    stop_words = {
        "the", "and", "for", "with", "that", "this", "from", "will", "have", "are",
        "you", "your", "our", "role", "work", "team", "experience", "skills", "ability",
        "including", "years", "working", "strong", "knowledge", "using", "support",
        "jobs", "recruitment", "search", "employment", "http", "https", "www", "com",
    }
    freq: dict[str, int] = {}
    for w in re.findall(r"\b[a-zA-Z][a-zA-Z0-9\+\#\-]{2,22}\b", jd_full_lower):
        if w not in stop_words:
            freq[w] = freq.get(w, 0) + 1
    top_jd_terms = [k for k, _ in sorted(freq.items(), key=lambda x: x[1], reverse=True)[:18]]
    req_lines = []
    for part in re.split(r"(?<=[.!?])\s+|\s+[•▪●\-–]\s+", jd_text):
        s = part.strip(" -•▪●\t\r\n")
        low_s = s.lower()
        if not any(b in low_s for b in ("fair chance", "criminal histor", "arrest or conviction", "e-verify", "equal opportunity", "eeo", "revolutionize how the world")) and 25 <= len(s) <= 210 and any(k in low_s for k in ("require", "qualif", "must have", "years", "degree", "experience in", "proficien", "certif", "skill")):
            req_lines.append(s.rstrip("."))
    return core_jd_skills, top_jd_terms, req_lines[:6]


def run_ats_gap_check(job: dict, user_cfg: dict, resume_override: str | None = None) -> dict:
    title = job.get("title", "Target Role")
    company = job.get("company", "Target Company")
    score = float(job.get("score", 0.0))
    resume_file = (job.get("resumeFile") or "") if resume_override is None else (resume_override or "")
    resume_excerpt = read_resume_excerpt(resume_file, user_cfg.get("resumes_dir", ""), max_chars=4500)
    if any(tok in resume_excerpt for tok in ("endobj", "/FlateDecode", "/MediaBox", "ASCII85Decode", "endstream")):
        resume_excerpt = ""
    norm_resume = _normalize_match_text(resume_excerpt)
    res_lower = resume_excerpt.lower()
    core_jd_skills, top_jd_terms, req_lines = extract_jd_skills_and_requirements(job)
    present_skills = [s for s in core_jd_skills if _skill_present(norm_resume, s)]
    missing_skills = [s for s in core_jd_skills if s not in present_skills]
    stop_words = {
        "the", "and", "for", "with", "that", "this", "from", "will", "have", "are",
        "you", "your", "our", "role", "work", "team", "experience", "skills", "ability",
        "including", "years", "working", "strong", "knowledge", "using", "support",
        "jobs", "recruitment", "search", "employment", "http", "https", "www", "com",
    }
    missing_keywords = [t for t in top_jd_terms if t not in res_lower and t not in missing_skills][:8]
    missing_reqs, matched_reqs = [], []
    for line in req_lines:
        tokens = [w for w in re.findall(r"\b[a-z]{4,18}\b", line.lower()) if w not in stop_words]
        overlap = sum(1 for t in tokens if t in res_lower)
        if not tokens or (overlap / max(1, len(tokens))) < 0.35:
            missing_reqs.append(line)
        else:
            matched_reqs.append(line)
    missing_skill_labels = [_format_skill_label(s) for s in missing_skills]
    grounded_match = None
    try:
        from chunker import build_index_cards
        from matcher import match_requirements_to_resume
        if req_lines:
            resume_doc = {
                "name": user_cfg.get("name", ""),
                "skills": present_skills,
                "experience": [
                    {
                        "id": "exp_1",
                        "title": resume_file or "Uploaded Resume",
                        "bullets": [{"id": "exp_1_excerpt", "text": resume_excerpt[:1200]}] if resume_excerpt else [],
                    }
                ],
            }
            jd_doc = {
                "title": title,
                "company": company,
                "required": [{"id": f"req_{i + 1}", "text": line} for i, line in enumerate(req_lines)],
            }
            grounded_match = match_requirements_to_resume(build_index_cards(resume_doc=resume_doc, jd_doc=jd_doc))
    except Exception:
        grounded_match = None
    return {
        "role": title, "company": company, "resume_file": resume_file or "No Resume Selected",
        "ats_score": score, "jd_skills": ([_format_skill_label(s) for s in core_jd_skills] if core_jd_skills else ["No JD text scraped ? open link"]),
        "jd_requirements": req_lines, "missing_skills": missing_skill_labels,
        "missing_keywords": [_format_skill_label(k) for k in missing_keywords],
        "missing_skills_count": len(missing_skill_labels),
        "present_skills": [_format_skill_label(s) for s in present_skills],
        "missing_requirements": missing_reqs[:6], "matched_requirements": matched_reqs[:6],
        "matched_skills_count": len(present_skills),
        "has_resume_text": bool(resume_excerpt.strip()),
        "resume_chars": len(resume_excerpt), "grounded_match": grounded_match,
    }


def build_resume_comparison_map(job: dict, user_cfg: dict) -> dict[str, dict]:
    resumes_dir = user_cfg.get("resumes_dir", "")
    files = list_user_resumes(resumes_dir)
    matched_must = [s["name"] for s in job.get("matchedSkills", []) if s.get("starred")]
    matched_bonus = [s["name"] for s in job.get("matchedSkills", []) if not s.get("starred")]
    comparison_map: dict[str, dict] = {}
    for fname in files:
        comp, t_sc, s_sc, r_sc = compute_resume_ats_score(job, matched_must, matched_bonus, fname, resumes_dir)
        gap = run_ats_gap_check(job, user_cfg, resume_override=fname)
        comparison_map[fname] = {
            "resume_file": fname, "score": comp, "title_score": t_sc,
            "skill_score": s_sc, "resume_overlap_score": r_sc,
            "missing_count": gap["missing_skills_count"], "missing_skills": gap["missing_skills"],
            "present_skills": gap["present_skills"], "jd_skills": gap["jd_skills"],
            "jd_requirements": gap["jd_requirements"], "missing_requirements": gap["missing_requirements"],
        }
    return comparison_map


def sync_job_selected_resume_locked(job: dict, resume_file: str, user_cfg: dict) -> None:
    clean_file = os.path.basename((resume_file or "").strip())
    resumes_dir = user_cfg.get("resumes_dir", "")
    available = list_user_resumes(resumes_dir)
    if clean_file and clean_file not in available and available:
        clean_file = available[0]
    job["resumeFile"] = clean_file
    matched_must = [s["name"] for s in job.get("matchedSkills", []) if s.get("starred")]
    matched_bonus = [s["name"] for s in job.get("matchedSkills", []) if not s.get("starred")]
    comp, t_sc, s_sc, r_sc = compute_resume_ats_score(job, matched_must, matched_bonus, clean_file, resumes_dir)
    job["score"] = comp
    job["titleScore"] = f"{t_sc}/30"
    job["skillsScore"] = f"{s_sc}/40"
    job["seniorityScore"] = f"{r_sc}/30"
    job["resumeComparison"] = build_resume_comparison_map(job, user_cfg)
    gap_info = run_ats_gap_check(job, user_cfg, resume_override=clean_file)
    job["missingSkillsCount"] = gap_info["missing_skills_count"]
    job["missingSkills"] = gap_info["missing_skills"]
    job["jdSkills"] = gap_info["jd_skills"]
    job["jdRequirements"] = gap_info["jd_requirements"]


DIFFICULTY_STAGES = {
    1: ("Stage 1 — Foundation & Core Screening", "fundamental concepts, resume walkthrough, and baseline tool proficiency"),
    2: ("Stage 2 — Applied Scenario & Hands-On Execution", "real-world problem solving, data/process workflows, and metric trade-offs"),
    3: ("Stage 3 — Complex Edge Cases & Cross-Functional Trade-Offs", "ambiguous requirements, root-cause failures, governance, and stakeholder pushback"),
    4: ("Stage 4 — Executive / Bar-Raiser Panel Challenge", "high-stakes strategic architecture, leadership judgment, and end-to-end ownership"),
}


def get_stage_subject_links(job: dict, stage: int) -> dict:
    stage_num = max(1, min(4, int(stage or 1)))
    title = (job.get("title") or "Operations & Analytics").strip()
    matched = [s.get("name", "") for s in (job.get("matchedSkills") or []) if s.get("name")]
    top_subject = ", ".join(matched[:3]) if matched else title
    stage_topic_map = {
        1: f"{title} {top_subject} tutorial core concepts",
        2: f"{title} {top_subject} case study walkthrough",
        3: f"{title} {top_subject} root cause governance guide",
        4: f"{title} {top_subject} strategy 30 60 90 day plan",
    }
    query_str = stage_topic_map[stage_num]
    jid = urllib.parse.quote(job.get("id", ""))
    return {
        "stage": stage_num, "subject": top_subject,
        "video_url": f"https://www.youtube.com/results?search_query={urllib.parse.quote_plus(query_str)}",
        "pdf_url": f"https://www.google.com/search?q={urllib.parse.quote_plus(query_str + ' pdf guide')}",
        "mock_test_url": f"/prep?id={jid}&mode=mock_test&stage={stage_num}",
        "interview_url": f"/prep?id={jid}&mode=interview&stage={stage_num}",
    }


def build_mock_test_items(job: dict, user_cfg: dict, stage: int = 1) -> list[dict]:
    stage_num = max(1, min(4, int(stage or 1)))
    title = job.get("title", "Target Role")
    company = job.get("company", "Target Company")
    resume_file = job.get("resumeFile") or "No resume file uploaded"
    matched = [s.get("name", "") for s in (job.get("matchedSkills") or []) if s.get("name")]
    skills_str = ", ".join(matched) if matched else "core domain & analytical skills"
    stage_q_a = {
        1: [
            (f"Define the key KPIs and validation checks essential for {title} using {skills_str}.", f"Define clear leading/lagging KPIs tied to {skills_str}, check null/duplicate rates, reconcile totals against source records, and verify date/filter boundaries."),
            ("Walk through how you clean, structure, and verify raw inputs before building a report or audit.", "Standardize formats, remove duplicates, validate data types/ranges, log anomalies, and cross-check summary counts before analysis."),
            (f"Which specific project in {resume_file} best demonstrates your readiness for {company}?", f"Select the project in {resume_file} with the clearest workflow ownership, tools used, and measurable outcome."),
            ("Explain a standard workflow you follow to ensure zero-defect delivery.", "Follow a checklist: requirement check -> data/process prep -> peer review -> sign-off -> versioned delivery."),
            ("How do you document assumptions so another team member can reproduce your work?", "Record data sources, definitions, filters, formulas/rules, and caveats in a concise README or notes block."),
        ],
        2: [
            (f"A primary KPI tied to {skills_str} drops by 18% week-over-week. Outline your 3-step root-cause diagnostic.", "(1) Verify tracking/pipeline/filter changes; (2) Segment by cohort, channel, or region to isolate the drop; (3) Test hypotheses and apply targeted fix."),
            ("Two departments provide conflicting figures for the same operational metric. How do you reconcile them?", "Audit metric definitions, time windows, inclusion/exclusion rules, and source tables side-by-side, then align stakeholders on a single source of truth."),
            (f"Design a dashboard/tracker view for {company} leadership that highlights bottlenecks without clutter.", "Put headline KPIs and variance alerts at the top, group trend charts logically, keep filters clean, and remove decorative clutter."),
            (f"You discover a recurring manual bottleneck in {title} workflows. How do you automate or streamline it?", "Measure repetitive manual steps, standardize templates/queries/rules, automate recurring checks, and validate outputs against manual spot-checks."),
            ("Prioritize three competing requests with identical Friday deadlines.", "Rank by urgency, business impact, and dependency blockers, communicate trade-offs early, and confirm priority order with stakeholders."),
        ],
        3: [
            (f"Midway through an audit/analysis for {company}, upstream schema/process rules change silently. How do you detect and recover?", "Halt automated publishing if anomalies spike, inspect upstream schema/source logs, isolate broken fields, backfill cleanly, and add validation alerts."),
            ("A senior stakeholder disputes your findings because they contradict an earlier assumption. Walk through your evidence defense.", "Review the disputed assumption objectively, walk through reproducible evidence and edge cases calmly, and show how conclusions hold up."),
            ("How do you design preventive controls when historical data has 15% missing or noisy records?", "Flag missing/noisy records explicitly, avoid silent imputation that distorts trends, and add input/completeness checks at collection points."),
            ("Describe a trade-off between speed of delivery and strict compliance/quality assurance.", "Use risk-based gating—fast-track low-risk updates while keeping strict checks on high-impact or regulated workflows."),
            ("Build an escalation matrix for high-severity anomalies discovered right before release.", "Classify severity (Critical/High/Medium/Low), assign owners and response SLAs, and define immediate containment and escalation paths."),
        ],
        4: [
            (f"Architect a 90-day roadmap to elevate {company}'s {title} maturity from reactive reporting to predictive governance.", "Days 1-30: audit current state & quick wins; Days 31-60: standardize workflows, KPIs & controls; Days 61-90: scale automation, governance & executive reporting."),
            ("You inherit a failing cross-functional program with missed SLAs and low trust. What are your first 14 days?", "Map SLA misses, interview stakeholders/team, stabilize top bottlenecks, reset clear owners & cadence, and communicate transparent milestones."),
            ("How do you quantify the ROI of quality, compliance, and analytics initiatives to executive leadership?", "Link initiatives to hours saved, error/rework reduction, risk avoided, revenue/retention impact, and delivery speed."),
            ("Defend a high-impact decision where you had to say 'no' to a VP to protect long-term operational integrity.", "Present data-backed risk exposure clearly, propose a safer alternative path, and document the shared decision."),
            (f"Stress-test your own resume ({resume_file}): what is your biggest skill gap for {title} and how have you mitigated it?", "State the gap transparently, highlight concrete steps/projects taken to close it, and show how you verify accuracy."),
        ],
    }
    return [{"index": idx + 1, "question": q, "answer": a} for idx, (q, a) in enumerate(stage_q_a.get(stage_num, stage_q_a[1]))]


def build_job_prep_content(job: dict, mode: str, user_cfg: dict, stage: int = 1) -> str:
    stage_num = max(1, min(4, int(stage or 1)))
    stage_label, stage_focus = DIFFICULTY_STAGES[stage_num]
    links = get_stage_subject_links(job, stage_num)
    title = job.get("title", "Target Role")
    company = job.get("company", "Target Company")
    jd_text = (job.get("description") or "").strip() or summarize_jd_bullets(title, job.get("matchedSkills"))
    resume_file = job.get("resumeFile") or "No resume file uploaded"
    resume_excerpt = read_resume_excerpt(resume_file, user_cfg.get("resumes_dir", ""))
    matched = [s.get("name", "") for s in (job.get("matchedSkills") or []) if s.get("name")]
    resource_header = (
        f"STAGE {stage_num} STUDY LINKS ({links['subject']}):\n"
        f"• Video Reference: {links['video_url']}\n"
        f"• PDF Reference: {links['pdf_url']}\n"
    )
    api_key = os.getenv("GEMINI_API_KEY")
    if genai and api_key:
        try:
            client = genai.Client(api_key=api_key)
            prompt = (
                f"Generate tailored Interview Prep for '{title}' at '{company}' calibrated to {stage_label} ({stage_focus}).\n"
                f"Resume ({resume_file}), skills ({', '.join(matched)}).\n\nJD:\n{jd_text[:3000]}\n\nRESUME:\n{resume_excerpt[:2000]}"
            )
            resp = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
            if resp and resp.text:
                return f"{resource_header}\n{'=' * 68}\n\n{resp.text.strip()}"
        except Exception as exc:
            print(f"[gemini-prep] Fallback to heuristic: {exc}", file=sys.stderr)
    skills_str = ", ".join(matched) if matched else "core domain & analytical skills"
    stage_prep = {
        1: f"- 'Tell me about your background and how it maps to {title}.' -> Connect {resume_file} directly to {skills_str}.\n- 'Which tools and methodologies are you strongest in?' -> Give concrete examples with metrics.",
        2: f"- 'Walk through a real operational or analytical problem you solved with {skills_str}.' -> Situation, Baseline, Action, Quantified Impact.\n- 'How do you validate accuracy before presenting?' -> Explain your QA/audit checklist.",
        3: "- 'Tell me about a high-stakes root cause investigation where initial assumptions were wrong.' -> Highlight rigor and corrective controls.\n- 'How do you balance speed vs. zero-defect compliance under tight SLAs?' -> Explain risk-tiered controls.",
        4: f"- 'If hired as {title}, what would your 30-60-90 day plan look like?' -> Quick wins, systemic fixes, executive KPIs.\n- 'Tell me about influencing cross-functional leaders without direct authority.' -> Executive alignment & governance.",
    }
    return (
        f"INTERVIEW PREP — {title} ({company})\nDIFFICULTY: {stage_label} (Level {stage_num}/4 — {stage_focus})\n"
        f"Resume Used: {resume_file} | Matched Skills: {skills_str}\n{resource_header}{'=' * 68}\n\n"
        f"1. Resume Leverage ({resume_file}):\n   Highlight measurable outcomes around {skills_str}.\n\n"
        f"2. High-Probability Questions & STAR Talking Points:\n{stage_prep[stage_num]}\n\n"
        f"3. JD Salient Points:\n{summarize_jd_bullets(jd_text, job.get('matchedSkills'), max_bullets=5)}"
    )


def render_prep_page_html(job: dict, mode: str, user_cfg: dict, stage: int = 1) -> str:
    stage_num = max(1, min(4, int(stage or 1)))
    stage_label, stage_focus = DIFFICULTY_STAGES[stage_num]
    s_links = get_stage_subject_links(job, stage_num)
    jid = job.get("id", "")
    title = job.get("title", "Target Role")
    company = job.get("company", "Target Company")
    label = "Interactive Mock Test" if mode == "mock_test" else "Interview Prep"
    stage_links = " &nbsp;|&nbsp; ".join(
        f'<a href="/prep?id={urllib.parse.quote(jid)}&mode={urllib.parse.quote(mode)}&stage={st}" style="color:{"#fde68a" if st == stage_num else "#38bdf8"};font-weight:{"900" if st == stage_num else "700"};">Stage {st}</a>'
        for st in range(1, 5)
    )
    if mode == "mock_test":
        items = build_mock_test_items(job, user_cfg, stage=stage_num)
        cards_html = "".join(
            f'<div class="q-card"><div class="q-title">Question {it["index"]}</div><div class="q-prompt">{html.escape(it["question"])}</div>'
            f'<textarea class="q-input" id="ansInput_{it["index"]}" rows="3" placeholder="Write your answer..."></textarea>'
            f'<div class="q-actions"><button type="button" class="btn-reveal" data-reveal="{it["index"]}">Show Model Answer</button></div>'
            f'<div class="model-ans" id="modelAns_{it["index"]}" style="display:none;"><strong>Model Answer:</strong><br/>{html.escape(it["answer"])}</div></div>'
            for it in items
        )
        body_block = f"""
        <div class="mock-toolbar">
          <button type="button" class="btn-primary" id="submitTestBtn">Submit Mock Test &amp; Review All Answers</button>
          <button type="button" class="btn-secondary" id="revealAllBtn">Reveal All Model Answers</button>
          <span class="score-readout" id="testScoreBox">Answered: 0 / {len(items)}</span>
        </div>
        <div class="q-list">{cards_html}</div>
        <script>
          const totalQ = {len(items)};
          function updateCount() {{ let f = 0; for (let i = 1; i <= totalQ; i++) {{ if (document.getElementById("ansInput_" + i)?.value.trim()) f++; }} document.getElementById("testScoreBox").textContent = "Answered: " + f + " / " + totalQ; }}
          for (let i = 1; i <= totalQ; i++) document.getElementById("ansInput_" + i)?.addEventListener("input", updateCount);
          document.querySelectorAll("button[data-reveal]").forEach(b => b.addEventListener("click", () => {{
            const box = document.getElementById("modelAns_" + b.dataset.reveal);
            const h = box.style.display === "none"; box.style.display = h ? "block" : "none"; b.textContent = h ? "Hide Model Answer" : "Show Model Answer";
          }}));
          document.getElementById("revealAllBtn").onclick = () => {{ for (let i = 1; i <= totalQ; i++) {{ document.getElementById("modelAns_" + i).style.display = "block"; }} }};
          document.getElementById("submitTestBtn").onclick = () => {{ let f = 0; for (let i = 1; i <= totalQ; i++) {{ if (document.getElementById("ansInput_" + i)?.value.trim()) f++; document.getElementById("modelAns_" + i).style.display = "block"; }} document.getElementById("testScoreBox").textContent = "Submitted: " + f + "/" + totalQ + " attempted"; }};
        </script>"""
    else:
        body_block = f"<pre>{html.escape(build_job_prep_content(job, mode, user_cfg, stage=stage_num))}</pre>"
    return f"""<!doctype html><html lang="en"><head><meta charset="utf-8" /><meta name="viewport" content="width=device-width, initial-scale=1" />
<title>{html.escape(label)} — {html.escape(title)} (Stage {stage_num})</title>
<style>body{{font-family:system-ui,sans-serif;background:#0f172a;color:#f8fafc;padding:22px;margin:0;}}.wrap{{max-width:920px;margin:0 auto;}}
.bar{{background:#1e293b;border:2px solid #38bdf8;border-radius:12px;padding:16px 18px;margin-bottom:16px;}}.top-nav{{display:flex;justify-content:space-between;align-items:center;gap:10px;flex-wrap:wrap;margin-bottom:8px;}}
.back-link{{color:#7dd3fc;text-decoration:none;font-weight:700;}}.res-row{{display:flex;gap:10px;margin-top:10px;}}.res-btn{{padding:6px 12px;border-radius:7px;font-weight:800;text-decoration:none;font-size:0.86rem;}}
.mock-toolbar{{display:flex;flex-wrap:wrap;gap:10px;align-items:center;background:#1e293b;border:1px solid #334155;border-radius:12px;padding:14px 16px;margin-bottom:16px;}}
.btn-primary{{background:#10b981;color:#052e16;border:none;border-radius:8px;padding:9px 16px;font-weight:800;cursor:pointer;}}.btn-secondary{{background:#334155;color:#f8fafc;border:none;border-radius:8px;padding:9px 14px;font-weight:700;cursor:pointer;}}
.score-readout{{margin-left:auto;font-weight:800;color:#fde68a;}}.q-list{{display:grid;gap:14px;}}.q-card{{background:#1e293b;border:1px solid #334155;border-radius:12px;padding:16px 18px;}}
.q-title{{font-size:0.8rem;font-weight:800;color:#38bdf8;text-transform:uppercase;}}.q-prompt{{font-size:1rem;font-weight:700;margin:6px 0 10px;}}
.q-input{{width:100%;box-sizing:border-box;padding:10px;border-radius:8px;border:1px solid #475569;background:#0f172a;color:#f8fafc;font-family:inherit;}}
.btn-reveal{{margin-top:8px;background:#0284c7;color:#fff;border:none;border-radius:7px;padding:7px 12px;font-weight:700;cursor:pointer;}}
.model-ans{{margin-top:10px;background:#064e3b;border:1px solid #10b981;color:#ecfdf5;border-radius:9px;padding:12px;}}
pre{{background:#fff;color:#0f172a;padding:18px;border-radius:10px;white-space:pre-wrap;font-size:0.95rem;line-height:1.6;}}</style></head>
<body><div class="wrap"><div class="bar"><div class="top-nav"><strong>{html.escape(label)} — {html.escape(title)} ({html.escape(company)})</strong><a class="back-link" href="/">&larr; Back to JobHunter AI</a></div>
<div style="color:#cbd5e1;font-size:0.88rem;margin:4px 0 8px;">{html.escape(stage_label)} &bull; {html.escape(stage_focus)}</div><div>{stage_links}</div>
<div class="res-row"><a class="res-btn" style="background:#ef4444;color:#fff;" href="{html.escape(s_links['video_url'])}" target="_blank" rel="noopener">&#127909; Stage {stage_num} Video</a>
<a class="res-btn" style="background:#f59e0b;color:#0f172a;" href="{html.escape(s_links['pdf_url'])}" target="_blank" rel="noopener">&#128196; Stage {stage_num} PDF</a></div></div>{body_block}</div></body></html>"""


def update_excel_tracker(jobs: list[dict], resumes_dir: str) -> str:
    os.makedirs(DATA_DIR, exist_ok=True)
    headers = [
        "Status", "Applied Timestamp", "Company", "Role Title", "Platform",
        "Location", "Eligibility", "ATS Score", "Resume Link",
        "Previously Filed Site", "Key JD Highlights (Bullets)", "JD Link",
    ]
    sorted_jobs = sorted(
        jobs,
        key=lambda x: (
            1 if x.get("applied") else (0.5 if x.get("seen") else 0),
            str(x.get("appliedAt") or x.get("seenAt") or ""),
            float(x.get("opportunityRank") or x.get("score") or 0.0),
        ),
        reverse=True,
    )
    rows = []
    for j in sorted_jobs:
        bulleted_jd = summarize_jd_bullets(j.get("description", ""), j.get("matchedSkills"))
        res_name = j.get("resumeFile", "")
        res_path = resolve_resume_path(res_name, resumes_dir)
        res_uri = Path(res_path).as_uri() if res_path else ""
        jd_url = j.get("applyUrl", "")
        if j.get("applied"):
            status_label = "Applied"
        elif j.get("seen"):
            status_label = "Seen"
        else:
            status_label = "Pending"
        rows.append({
            "vals": [
                status_label, j.get("appliedAt") or j.get("seenAt", ""),
                j.get("company", ""), j.get("title", ""), j.get("platform", ""),
                j.get("location", ""), j.get("regionLabel", ""), j.get("score", 0),
                res_name or "No resume in folder", "Yes" if j.get("previouslyFiledSite") else "No",
                bulleted_jd, jd_url,
            ],
            "resume_uri": res_uri, "jd_url": jd_url if jd_url.startswith("http") else "",
            "bullet_count": bulleted_jd.count("\n") + 1,
        })
    if openpyxl:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Job Tracker"
        ws.append(headers)
        header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        applied_fill = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
        seen_fill = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
        link_font = Font(color="1D4ED8", underline="single")
        for col_idx in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
        for r_idx, item in enumerate(rows, start=2):
            ws.append(item["vals"])
            ws.row_dimensions[r_idx].height = max(48, item["bullet_count"] * 22)
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.alignment = Alignment(vertical="top", wrap_text=(c_idx == 11))
                if item["vals"][0] == "Applied":
                    cell.fill = applied_fill
                elif item["vals"][0] == "Seen":
                    cell.fill = seen_fill
            if item["resume_uri"]:
                ws.cell(row=r_idx, column=9).hyperlink = item["resume_uri"]
                ws.cell(row=r_idx, column=9).font = link_font
            if item["jd_url"]:
                ws.cell(row=r_idx, column=12).hyperlink = item["jd_url"]
                ws.cell(row=r_idx, column=12).font = link_font
        ws.auto_filter.ref = f"A1:L{max(2, len(rows) + 1)}"
        ws.freeze_panes = "A2"
        for col_letter, width in {"A": 13, "B": 20, "C": 22, "D": 34, "E": 20, "F": 22, "G": 20, "H": 15, "I": 32, "J": 18, "K": 62, "L": 44}.items():
            ws.column_dimensions[col_letter].width = width
        wb.save(EXCEL_TRACKER_FILE)
        return EXCEL_TRACKER_FILE
    csv_fallback = EXCEL_TRACKER_FILE.replace(".xlsx", ".csv")
    with open(csv_fallback, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        writer.writerows([r["vals"] for r in rows])
    return csv_fallback


def schedule_excel_update() -> None:
    """Debounced background Excel write for snappy UI clicks."""
    global EXCEL_TIMER
    with EXCEL_DEBOUNCE_LOCK:
        if EXCEL_TIMER is not None:
            EXCEL_TIMER.cancel()

        def _bg():
            with STATE_LOCK:
                jobs_snap = copy.deepcopy(APP_STATE["jobs"])
                res_dir = USER_CONFIG_INTERNAL.get("resumes_dir", "")
            try:
                update_excel_tracker(jobs_snap, res_dir)
            except Exception as exc:
                print(f"[excel] Background update failed: {exc}", file=sys.stderr)

        EXCEL_TIMER = threading.Timer(1.2, _bg)
        EXCEL_TIMER.daemon = True
        EXCEL_TIMER.start()


def open_and_relocate_excel_window(file_path: str) -> None:
    try:
        os.startfile(file_path)
    except AttributeError:
        webbrowser.open(Path(file_path).as_uri())


# ==========================================
# 5. COMPANY REPLY EMAIL ALERT MONITOR (IMAP)
# ==========================================
def _decode_mime_str(raw_val: str) -> str:
    if not raw_val:
        return ""
    decoded = []
    for part, enc in decode_header(raw_val):
        decoded.append(part.decode(enc or "utf-8", errors="replace") if isinstance(part, bytes) else str(part))
    return "".join(decoded).strip()


def _extract_email_addr(from_header: str) -> str:
    m = re.search(r"<([^>]+)>", from_header or "")
    if m:
        return m.group(1).strip()
    m2 = re.search(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", from_header or "")
    return m2.group(0).strip() if m2 else ""


def _register_company_lookup(company_map: dict, company: str, title: str, apply_url: str, resume_file: str, is_applied: bool = False) -> None:
    comp = (company or "").strip()
    dom = extract_site_domain(apply_url or "")
    entry = {"company": comp, "role_title": (title or "").strip(), "jd_url": (apply_url or "").strip(), "resume_file": (resume_file or "").strip(), "is_applied": is_applied}
    keys = []
    if len(comp) >= 3 and "client" not in comp.lower() and "employer" not in comp.lower():
        keys.append(comp.lower())
    generic_ats = ("greenhouse", "lever", "ashby", "workday", "remotive", "remoteok", "jobicy", "himalayas", "workingnomads", "freelancer", "guru", "truelancer", "arbeitnow", "remote.co")
    if dom:
        if "/" in dom and len(dom.split("/")[-1]) >= 3:
            keys.append(dom.split("/")[-1].lower())
        elif not any(ats in dom for ats in generic_ats) and len(dom.split(".")[0]) >= 3:
            keys.append(dom.split(".")[0].lower())
        if not entry["company"]:
            entry["company"] = dom.split(".")[0].capitalize()
    for k in keys:
        existing = company_map.get(k)
        if not existing or (entry["is_applied"] and not existing.get("is_applied")):
            company_map[k] = entry


def get_gmail_app_password() -> str:
    return re.sub(r"\s+", "", os.getenv("GMAIL_APP_PASSWORD", "")).strip()


def check_company_email_replies(jobs: list[dict], user_cfg: dict) -> list[dict]:
    app_pwd = get_gmail_app_password()
    imap_user = (user_cfg.get("email") or "").strip()
    if not app_pwd or not imap_user:
        return []
    company_map: dict[str, dict] = {}
    for j in jobs:
        _register_company_lookup(company_map, j.get("company", ""), j.get("title", ""), j.get("applyUrl", ""), j.get("resumeFile", ""), is_applied=bool(j.get("applied")))
    for dom, info in load_filed_sites().items():
        _register_company_lookup(company_map, info.get("company", ""), info.get("role_title", ""), info.get("jd_url", f"https://{dom}"), info.get("resume_used", ""), is_applied=True)
    for _, rec in load_applied_records().items():
        if isinstance(rec, dict) and (rec.get("company") or rec.get("applyUrl")):
            _register_company_lookup(company_map, rec.get("company", ""), rec.get("title", ""), rec.get("applyUrl", ""), rec.get("resumeFile", ""), is_applied=True)
    if not company_map:
        return []
    alerts = []
    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com", 993)
        mail.login(imap_user, app_pwd)
        mail.select("INBOX")
        status, msg_nums = mail.search(None, "ALL")
        if status == "OK" and msg_nums[0]:
            for num in reversed(msg_nums[0].split()[-50:]):
                st, msg_data = mail.fetch(num, "(RFC822)")
                if st != "OK" or not msg_data or not msg_data[0]:
                    continue
                msg = email.message_from_bytes(msg_data[0][1])
                sender = _decode_mime_str(msg.get("From", ""))
                sender_email = _extract_email_addr(sender)
                subject = _decode_mime_str(msg.get("Subject", ""))
                date_str = _decode_mime_str(msg.get("Date", ""))
                msg_id = _decode_mime_str(msg.get("Message-ID", "")) or f"{sender}:{subject}"
                haystack = f"{sender} {subject}".lower()
                matched_info = next((info for key, info in company_map.items() if re.search(rf"\b{re.escape(key)}\b", haystack)), None)
                if matched_info:
                    res_file = matched_info.get("resume_file", "")
                    alerts.append({
                        "id": msg_id, "account_email": imap_user,
                        "company": matched_info.get("company") or "Matched Employer",
                        "role_title": matched_info.get("role_title", ""),
                        "jd_url": matched_info.get("jd_url", ""),
                        "resume_file": res_file,
                        "resume_url": f"/resume/{urllib.parse.quote(res_file)}" if res_file else "",
                        "from": sender, "from_email": sender_email,
                        "subject": subject, "date": date_str[:25],
                    })
        mail.logout()
    except Exception as exc:
        print(f"[imap] Reply check failed: {exc}", file=sys.stderr)
    os.makedirs(DATA_DIR, exist_ok=True)
    with open(EMAIL_ALERTS_FILE, "w", encoding="utf-8") as f:
        json.dump(alerts, f, indent=2)
    return alerts


# ==========================================
# 6. LIVE 10 JOB BOARDS FETCHERS (PARALLEL)
# ==========================================
def clean(text: str) -> str:
    raw = html.unescape(text or "")
    raw = re.sub(r"<[^>]+>", " ", raw)
    raw = re.sub(r"&[a-zA-Z0-9#]+;", " ", raw)
    raw = re.sub(r"\b(?:rgb\([^)]+\)|font-size|color)\b[^;\n]*", " ", raw, flags=re.I)
    return re.sub(r"\s+", " ", html.unescape(raw)).strip()


def from_remotive() -> list[dict]:
    jobs = []
    for cat in ["data", "business", "project-management", "qa"]:
        try:
            r = requests.get(f"https://remotive.com/api/remote-jobs?category={cat}", headers=HEADERS, timeout=4)
            for j in r.json().get("jobs", []):
                jobs.append({"title": j.get("title", ""), "company": j.get("company_name", ""), "location": j.get("candidate_required_location", "Remote") or "Remote", "date": (j.get("publication_date") or "")[:10], "url": j.get("url", ""), "source": f"Remotive ({cat})", "description": clean(j.get("description", "")), "is_remote_board": True})
        except Exception as exc:
            print(f"[remotive:{cat}] {exc}", file=sys.stderr)
    return jobs


def from_remoteok() -> list[dict]:
    try:
        r = requests.get("https://remoteok.com/api", headers=HEADERS, timeout=4)
        data = r.json()
        rows = data[1:] if isinstance(data, list) and len(data) > 1 else []
        return [
            {
                "title": j.get("position", ""),
                "company": j.get("company", ""),
                "location": j.get("location", "Remote") or "Remote",
                "date": (j.get("date") or "")[:10],
                "url": j.get("url", ""),
                "source": "RemoteOK",
                "description": clean(j.get("description", "")),
                "is_remote_board": True,
            }
            for j in rows
            if isinstance(j, dict)
        ]
    except Exception as exc:
        print(f"[remoteok] {exc}", file=sys.stderr)
        return []


def from_jobicy() -> list[dict]:
    jobs = []
    for industry in ["data-science", "business", "management"]:
        try:
            r = requests.get(f"https://jobicy.com/api/v2/remote-jobs?count=50&industry={industry}", headers=HEADERS, timeout=4)
            for j in r.json().get("jobs", []):
                jobs.append({"title": j.get("jobTitle", ""), "company": j.get("companyName", ""), "location": j.get("jobGeo", "Remote") or "Remote", "date": (j.get("pubDate") or "")[:10], "url": j.get("url", ""), "source": f"Jobicy ({industry})", "description": clean(j.get("jobDescription", "")), "is_remote_board": True})
        except Exception as exc:
            print(f"[jobicy:{industry}] {exc}", file=sys.stderr)
    return jobs


def from_himalayas() -> list[dict]:
    try:
        r = requests.get("https://himalayas.app/jobs/api?limit=50", headers=HEADERS, timeout=4)
        return [{"title": j.get("title", ""), "company": j.get("companyName", ""), "location": ", ".join(j.get("locationRestrictions") or ["Remote"]), "date": str(j.get("pubDate", ""))[:10], "url": j.get("applicationLink") or j.get("guid", ""), "source": "Himalayas", "description": clean(j.get("description", "")), "is_remote_board": True} for j in r.json().get("jobs", [])]
    except Exception as exc:
        print(f"[himalayas] {exc}", file=sys.stderr)
        return []


def from_workingnomads() -> list[dict]:
    try:
        r = requests.get("https://www.workingnomads.com/api/exposed_jobs/", headers=HEADERS, timeout=4)
        return [{"title": j.get("title", ""), "company": j.get("company_name", ""), "location": j.get("location", "Remote") or "Remote", "date": (j.get("pub_date") or "")[:10], "url": j.get("url", ""), "source": "WorkingNomads", "description": clean(j.get("description", "")), "is_remote_board": True} for j in r.json()]
    except Exception as exc:
        print(f"[workingnomads] {exc}", file=sys.stderr)
        return []


def from_freelancer_com() -> list[dict]:
    jobs = []
    for q in ["data analysis", "power bi", "business analyst", "quality assurance", "sql excel"]:
        try:
            r = requests.get(f"https://www.freelancer.com/api/projects/0.1/projects/active/?query={urllib.parse.quote(q)}&limit=25&full_description=true&job_details=true", headers=HEADERS, timeout=4)
            if r.status_code != 200:
                continue
            for p in (r.json().get("result") or {}).get("projects", []):
                seo_url = p.get("seo_url", "")
                skills = " ".join(j.get("name", "") for j in (p.get("jobs") or []))
                jobs.append({"title": p.get("title", ""), "company": "Freelancer.com Client", "location": "Remote / Global (Freelance)", "date": "", "url": f"https://www.freelancer.com/projects/{seo_url}" if seo_url else "https://www.freelancer.com/jobs", "source": "Freelancer.com", "description": clean(f"{p.get('description', '')} {skills}"), "is_remote_board": True})
        except Exception as exc:
            print(f"[freelancer:{q}] {exc}", file=sys.stderr)
    return jobs


def from_arbeitnow() -> list[dict]:
    try:
        r = requests.get("https://www.arbeitnow.com/api/job-board-api", headers=HEADERS, timeout=4)
        return [{"title": j.get("title", ""), "company": j.get("company_name", ""), "location": j.get("location", "Remote") or "Remote", "date": "", "url": j.get("url", ""), "source": "Arbeitnow", "description": clean(j.get("description", "")), "is_remote_board": True} for j in r.json().get("data", []) if j.get("remote")]
    except Exception as exc:
        print(f"[arbeitnow] {exc}", file=sys.stderr)
        return []


def from_greenhouse() -> list[dict]:
    jobs = []
    for company, slug in GREENHOUSE_BOARDS.items():
        try:
            r = requests.get(f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs?content=true", headers=HEADERS, timeout=4)
            if r.status_code != 200:
                continue
            for j in r.json().get("jobs", []):
                jobs.append({"title": j.get("title", ""), "company": company, "location": (j.get("location") or {}).get("name", ""), "date": (j.get("updated_at") or "")[:10], "url": j.get("absolute_url", ""), "source": f"Greenhouse ({company})", "description": clean(j.get("content", "")), "is_remote_board": False})
        except Exception as exc:
            print(f"[greenhouse:{company}] {exc}", file=sys.stderr)
    return jobs


def from_lever() -> list[dict]:
    jobs = []
    for company, slug in LEVER_BOARDS.items():
        try:
            r = requests.get(f"https://api.lever.co/v0/postings/{slug}?mode=json", headers=HEADERS, timeout=4)
            if r.status_code != 200:
                continue
            for j in r.json():
                cats = j.get("categories") or {}
                loc = cats.get("location", "")
                wp = j.get("workplaceType", "")
                jobs.append({"title": j.get("text", ""), "company": company, "location": f"{loc} ({wp})".strip() if wp else loc, "date": "", "url": j.get("hostedUrl", ""), "source": f"Lever ({company})", "description": clean(j.get("descriptionPlain", "") or j.get("description", "")), "is_remote_board": False})
        except Exception as exc:
            print(f"[lever:{company}] {exc}", file=sys.stderr)
    return jobs


def from_ashby() -> list[dict]:
    jobs = []
    for company, slug in ASHBY_BOARDS.items():
        try:
            r = requests.get(f"https://api.ashbyhq.com/posting-api/job-board/{slug}", headers=HEADERS, timeout=4)
            if r.status_code != 200:
                continue
            for j in r.json().get("jobs", []):
                loc = j.get("location", "")
                if j.get("isRemote"):
                    loc = f"Remote - {loc}" if loc else "Remote"
                jobs.append({"title": j.get("title", ""), "company": company, "location": loc, "date": (j.get("publishedAt") or "")[:10], "url": j.get("jobUrl", ""), "source": f"Ashby ({company})", "description": clean(j.get("descriptionPlain", "") or j.get("descriptionHtml", "")), "is_remote_board": False})
        except Exception as exc:
            print(f"[ashby:{company}] {exc}", file=sys.stderr)
    return jobs


# ==========================================
# 7. ATS SCORING & CUSTOM SCRAPER
# ==========================================
def _has_word(text: str, terms: list[str]) -> bool:
    return any(re.search(r"(?<![a-z0-9])" + re.escape(t) + r"(?![a-z0-9])", text) for t in terms)


def check_remote_india_eligibility(job: dict) -> tuple[bool, str, int]:
    loc = (job.get("location") or "").lower().strip()
    title = (job.get("title") or "").lower().strip()
    desc = (job.get("description") or "").lower()
    if any(phrase in desc or phrase in loc for phrase in NON_INDIA_AUTH_PHRASES):
        return False, "", 0
    if _has_word(f"{loc} {title}", INDIA_TERMS):
        return True, "India/APAC eligible", 10
    if _has_word(loc, NON_INDIA_LOCATIONS) or _has_word(title, NON_INDIA_LOCATIONS):
        return False, "", 0
    if _has_word(f"{loc} {title}", GLOBAL_REMOTE_TERMS):
        return True, "Global Remote", 5
    if job.get("is_remote_board", False) or _has_word(f"{loc} {title}", ["remote"]):
        return True, "Global Remote", 3
    return False, "", 0


def match_best_resume_from_folder(combined_text: str, resumes_dir: str) -> str:
    files = list_user_resumes(resumes_dir)
    if not files:
        return ""
    if len(files) == 1:
        return files[0]
    if any(k in combined_text for k in ["power bi", "dashboard", "bi developer", "bi analyst", "visualization", "business intelligence"]):
        role_keywords = ["dashboard", "power", "bi", "visual", "analytics"]
    elif any(k in combined_text for k in ["project manager", "program manager", "business analyst", "product owner", "scrum"]):
        role_keywords = ["project", "program", "manager", "pm", "business", "ba"]
    elif any(k in combined_text for k in ["data scientist", "data analyst", "data analytics", "research", "insights", "reporting analyst", "analytics engineer"]):
        role_keywords = ["research", "data", "analyst", "scientist", "sql"]
    else:
        role_keywords = ["qa", "quality", "audit", "operations", "ops", "def"]
    return max(files, key=lambda fn: sum(2 for kw in role_keywords if kw in fn.lower()))


def compute_resume_ats_score(job: dict, matched_must: list[str], matched_bonus: list[str], resume_file: str, resumes_dir: str) -> tuple[float, float, float, float]:
    title_lower = (job.get("title") or "").lower()
    desc_text = (job.get("description") or "").strip()
    jd_full = f"{title_lower} {desc_text.lower()}"

    title_score = 30.0 if any(_has_word(title_lower, [kw]) for kw in TARGET_TITLES) else 15.0

    # Honest skill score: penalize when core JD skills are missing from resume
    all_jd_skills = list(dict.fromkeys(matched_must + matched_bonus))
    if not all_jd_skills or len(desc_text) < 80:
        # Title-only or minimal scrape (e.g. Internshala link fallback)
        skill_score = 0.0
    else:
        skill_score = round(min(40.0, (((len(matched_must) * 2.5) + len(matched_bonus)) / 9.0) * 40.0), 1)

    resume_overlap_score = 0.0
    if resume_file:
        res_text = read_resume_excerpt(resume_file, resumes_dir, max_chars=3500).lower()
        jd_tokens = {w for w in re.findall(r"\b[a-z][a-z0-9\+\#]{2,20}\b", jd_full) if w not in {"the", "and", "for", "with", "that", "this", "from", "will", "have", "are", "you", "your", "our", "role", "work", "team"}}
        if jd_tokens and res_text:
            resume_overlap_score = round(min(1.0, sum(1 for tok in jd_tokens if tok in res_text) / max(8, min(len(jd_tokens), 35))) * 30.0, 1)

        # If we have a real JD with core skills, deduct missing skills so 100% never shows alongside missing skills
        if all_jd_skills and res_text:
            norm_res = _normalize_match_text(res_text)
            present_count = sum(1 for s in all_jd_skills if _skill_present(norm_res, s))
            missing_count = len(all_jd_skills) - present_count
            if missing_count > 0:
                penalty = min(35.0, missing_count * (40.0 / max(1, len(all_jd_skills))) * 0.65)
                skill_score = round(max(0.0, skill_score - penalty), 1)

    total = round(min(100.0, title_score + skill_score + resume_overlap_score), 1)
    # Hard ceiling: if any JD skill is missing, never display 100.0%
    if total >= 100.0 and all_jd_skills and resume_file:
        norm_res = _normalize_match_text(read_resume_excerpt(resume_file, resumes_dir, max_chars=3500).lower())
        if any(not _skill_present(norm_res, s) for s in all_jd_skills):
            total = 94.0
    return total, title_score, skill_score, resume_overlap_score


def select_resume_and_note(job: dict, matched_skills: list[str], user_cfg: dict) -> tuple[str, str]:
    title = job.get("title", "Role")
    company = job.get("company", "Company")
    combined = f"{title} {(job.get('description') or '')[:600]}".lower()
    resume_file = match_best_resume_from_folder(combined, user_cfg.get("resumes_dir", ""))
    if any(k in combined for k in ["power bi", "dashboard", "bi developer", "bi analyst", "visualization", "business intelligence"]):
        core_pitch = "I build dashboards for sales and profitability analysis, operational monitoring, and KPI tracking, turning complex datasets into clear views that leaders actually use."
    elif any(k in combined for k in ["project manager", "program manager", "business analyst", "product owner", "scrum"]):
        core_pitch = "I have led cross-functional initiatives end-to-end, managing requirements, stakeholder alignment, planning, and on-time delivery."
    elif any(k in combined for k in ["data scientist", "data analyst", "data analytics", "research", "insights", "reporting analyst", "analytics engineer"]):
        core_pitch = "I bring hands-on experience in data cleaning, trend analysis, research, and KPI reporting, turning raw data into actionable recommendations."
    else:
        core_pitch = "I bring strong experience in quality assurance, audits, process compliance, and root cause analysis to drive measurable operational improvements."
    top_skills_str = ", ".join(_format_skill_label(s) for s in matched_skills[:6]) or "Operations and Analysis"
    u_name = (user_cfg.get("name") or "Applicant").strip()
    contact_line = " | ".join(p for p in [user_cfg.get("phone"), user_cfg.get("email"), user_cfg.get("linkedin")] if (p or "").strip())
    cover_note = (
        f"Dear Hiring Team at {company},\n\nI am applying for the {title} position. {core_pitch} "
        f"Your description highlights {top_skills_str}, which align directly with my background. "
        f"I am comfortable collaborating remotely and communicating insights clearly.\n\nSincerely,\n{u_name}"
        + (f"\n{contact_line}" if contact_line else "")
    )
    return resume_file, cover_note


def format_job_for_ui(job: dict, user_cfg: dict, is_custom: bool = False, custom_source_url: str = "", newly_scraped: bool = False) -> dict | None:
    title = job.get("title", "")
    description = job.get("description", "")
    title_lower = title.lower()
    full_text = f"{title_lower} {description.lower()}"
    if any(bad in title_lower for bad in EXCLUDED_TITLES):
        return None
    is_ok, reason, opp_bonus = check_remote_india_eligibility(job)
    if not is_custom:
        if not is_ok or not any(_has_word(title_lower, [kw]) for kw in TARGET_TITLES):
            return None
    else:
        if not is_ok and _has_word(f"{(job.get('location') or '').lower()} {title_lower}", NON_INDIA_LOCATIONS):
            return None
        reason = reason if is_ok else ("India/APAC eligible" if _has_word(full_text, INDIA_TERMS) else "International / Global")
        opp_bonus = opp_bonus if is_ok else 5
    matched_must = [kw for kw in MUST_HAVE_SKILLS if re.search(rf"\b{re.escape(kw)}\b", full_text)]
    matched_bonus = [kw for kw in BONUS_SKILLS if re.search(rf"\b{re.escape(kw)}\b", full_text)]
    if not is_custom and (len(matched_must) < MIN_MUST_HAVE_SKILLS or (len(matched_must) + len(matched_bonus)) < MIN_TOTAL_SKILLS):
        return None
    all_matched = matched_must + matched_bonus
    resume_file, cover_note = select_resume_and_note(job, all_matched, user_cfg)
    composite_score, title_score, skill_score, resume_overlap_score = compute_resume_ats_score(job, matched_must, matched_bonus, resume_file, user_cfg.get("resumes_dir", ""))
    if not is_custom and composite_score < MIN_COMPOSITE_SCORE:
        return None
    raw_url = (job.get("url") or "").strip()
    apply_url = raw_url if re.match(r"^https?://", raw_url, flags=re.I) else "#"
    domain = extract_site_domain(apply_url)
    item = {
        "id": f"job-{abs(hash(normalize_job_id(title, job.get('company', ''), apply_url))) % 10**9}",
        "title": title, "company": job.get("company", "Company"),
        "platform": job.get("source", "Custom Scrape"), "location": job.get("location", "Remote"),
        "regionTag": "india" if "india" in reason.lower() else "global", "regionLabel": reason,
        "applyUrl": apply_url, "siteDomain": domain,
        "cleanCompanyDomain": get_clean_company_domain({"company": job.get("company", "Company"), "applyUrl": apply_url, "siteDomain": domain}),
        "customSourceUrl": custom_source_url, "newlyScraped": bool(newly_scraped),
        "description": description,
        "score": composite_score,
        "opportunityRank": round(composite_score + opp_bonus + (len(matched_must) * 1.5), 1),
        "skillsScore": f"{skill_score}/40", "titleScore": f"{title_score}/30",
        "seniorityScore": f"{resume_overlap_score}/30",
        "matchedSkills": [{"name": s, "starred": True} for s in matched_must] + [{"name": s, "starred": False} for s in matched_bonus],
        "resumeFile": resume_file, "coverNote": cover_note,
        "seen": False, "seenAt": "",
        "applied": False, "appliedAt": "", "previouslyFiledSite": False,
        "resumeComparison": {}, "jdSkills": [], "jdRequirements": [],
    }
    sync_job_selected_resume_locked(item, resume_file, user_cfg)
    return item


def _safe_join_url(base_url: str, candidate_href: str) -> str:
    href = html.unescape((candidate_href or "").strip())
    if not href or href.startswith(("#", "javascript:", "mailto:", "tel:")):
        return base_url
    joined = urllib.parse.urljoin(base_url, href)
    return joined if re.match(r"^https?://", joined, flags=re.I) else base_url


def ai_scrape_custom_url(target_url: str, user_cfg: dict, newly_scraped: bool = False) -> list[dict]:
    if not _is_safe_http_url(target_url):
        raise ValueError("Blocked URL: only public http(s) career URLs are allowed.")
    r = requests.get(target_url, headers=HEADERS, timeout=5)
    r.raise_for_status()
    raw_html = r.text
    domain = urllib.parse.urlparse(target_url).netloc.replace("www.", "")
    company_guess = domain.split(".")[0].capitalize() if domain else "Company"
    api_key = os.getenv("GEMINI_API_KEY")
    if genai and api_key:
        try:
            client = genai.Client(api_key=api_key)
            resp = client.models.generate_content(
                model="gemini-3.5-flash-lite",
                contents=f"Extract up to 8 relevant open job roles from this career page ({target_url}). Return ONLY a JSON array with keys: `title`, `company`, `location`, `description`, `url`.\n\nText:\n{clean(raw_html)[:14000]}",
                config={"response_mime_type": "application/json"},
            )
            items = json.loads(resp.text)
            if isinstance(items, list) and items:
                results, seen_ids = [], set()
                for it in items:
                    formatted = format_job_for_ui(
                        {"title": it.get("title", "Role"), "company": it.get("company") or company_guess, "location": it.get("location") or "International / Global", "description": it.get("description") or it.get("title", ""), "url": _safe_join_url(target_url, it.get("url") or target_url), "source": f"AI Scrape ({domain})", "is_remote_board": True},
                        user_cfg, is_custom=True, custom_source_url=target_url, newly_scraped=newly_scraped,
                    )
                    if formatted and formatted["id"] not in seen_ids:
                        seen_ids.add(formatted["id"])
                        results.append(formatted)
                if results:
                    return results
        except Exception as exc:
            print(f"[ai-scrape] Fallback to link parser: {exc}", file=sys.stderr)
    links = re.findall(r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>', raw_html, flags=re.I | re.S)
    discovered, seen_ids = [], set()
    for href, inner in links:
        clean_title = clean(inner)
        if 8 <= len(clean_title) <= 100 and any(kw in clean_title.lower() for kw in TARGET_TITLES):
            formatted = format_job_for_ui(
                {"title": clean_title, "company": company_guess, "location": "International / Global", "description": clean_title, "url": _safe_join_url(target_url, href), "source": f"Custom Scrape ({domain})", "is_remote_board": True},
                user_cfg, is_custom=True, custom_source_url=target_url, newly_scraped=newly_scraped,
            )
            if formatted and formatted["id"] not in seen_ids:
                seen_ids.add(formatted["id"])
                discovered.append(formatted)
            if len(discovered) >= 8:
                break
    return discovered


# ==========================================
# 8. APP STATE & 10-BOARD PARALLEL WORKER
# ==========================================
INITIAL_CFG = load_user_config()
def _request_has_pro_pass(handler) -> bool:
    cookie_hdr = handler.headers.get("Cookie", "")
    for part in cookie_hdr.split(";"):
        part = part.strip()
        if part.startswith(PRO_COOKIE_NAME + "="):
            return _verify_pass_cookie(part.split("=", 1)[1].strip())
    return False

APP_STATE = {
    "user_config": dict(INITIAL_CFG),
    "available_resumes": list_user_resumes(INITIAL_CFG["resumes_dir"]),
    "filed_sites": {} if CLEAN_START else load_filed_sites(),
    "custom_sites": [] if CLEAN_START else load_saved_custom_sites(),
    "curated_portals": [{"name": n, "url": u} for n, u in CURATED_PORTALS],
    "pro_contact_email": PRO_CONTACT_EMAIL,
    "pro_disabled_for_testing": PRO_DISABLED_FOR_TESTING,
    "jobs": [],
    "email_alerts": [],
    "fetching_boards": False,
    "fetch_stopped": False,
    "fetch_progress": 0,
    "fetch_done": 0,
    "fetch_total": 10,
    "fetch_current": "Ready — click Fetch All 10",
}
USER_CONFIG_INTERNAL = dict(INITIAL_CFG)
STATE_LOCK = threading.Lock()


def sync_filed_flags_locked() -> None:
    filed_map = APP_STATE["filed_sites"]
    for j in APP_STATE["jobs"]:
        dom = j.get("siteDomain") or extract_site_domain(j.get("applyUrl", ""))
        j["previouslyFiledSite"] = bool(dom and dom in filed_map)


def refresh_job_resumes_and_notes_locked() -> None:
    cfg = dict(USER_CONFIG_INTERNAL)
    APP_STATE["available_resumes"] = list_user_resumes(cfg["resumes_dir"])
    available_set = set(APP_STATE["available_resumes"])
    for j in APP_STATE["jobs"]:
        skills = [s["name"] for s in j.get("matchedSkills", [])]
        default_res, note = select_resume_and_note(j, skills, cfg)
        chosen_res = j.get("resumeFile") if j.get("resumeFile") in available_set else default_res
        j["coverNote"] = note
        sync_job_selected_resume_locked(j, chosen_res, cfg)


def fetch_all_10_boards_worker() -> None:
    FETCH_CANCEL_EVENT.clear()
    fetchers = [
        ("Remotive", from_remotive),
        ("RemoteOK", from_remoteok),
        ("Jobicy", from_jobicy),
        ("Himalayas", from_himalayas),
        ("WorkingNomads", from_workingnomads),
        ("Arbeitnow", from_arbeitnow),
        ("Greenhouse", from_greenhouse),
        ("Lever", from_lever),
        ("Ashby", from_ashby),
        ("Freelancer.com", from_freelancer_com),
    ]
    total = len(fetchers)
    with STATE_LOCK:
        if APP_STATE["fetching_boards"]:
            return
        APP_STATE["fetching_boards"] = True
        APP_STATE["fetch_stopped"] = False
        APP_STATE["fetch_progress"] = 0
        APP_STATE["fetch_done"] = 0
        APP_STATE["fetch_total"] = total
        APP_STATE["fetch_current"] = "Starting 10 sites..."
        cfg_snapshot = dict(USER_CONFIG_INTERNAL)

    all_raw = []
    pool = ThreadPoolExecutor(max_workers=10)
    try:
        activity_records = load_applied_records()
        previously_applied = {k for k, v in activity_records.items() if isinstance(v, dict) and v.get("applied")}
        filed_sites = load_filed_sites()
        future_map = {pool.submit(fn): name for name, fn in fetchers}
        done_count = 0
        for fut in as_completed(future_map):
            name = future_map[fut]
            if FETCH_CANCEL_EVENT.is_set():
                for pending in future_map:
                    pending.cancel()
                with STATE_LOCK:
                    APP_STATE["fetch_stopped"] = True
                    APP_STATE["fetch_current"] = "Stopped by user (kept partial results)"
                break
            try:
                all_raw.extend(fut.result(timeout=4))
            except Exception as exc:
                print(f"[fetch-worker:{name}] {exc}", file=sys.stderr)
            done_count += 1
            with STATE_LOCK:
                APP_STATE["fetch_done"] = done_count
                APP_STATE["fetch_progress"] = int((done_count / total) * 100)
                APP_STATE["fetch_current"] = f"Fetched {name} ({done_count}/{total})"

        seen, formatted_list = set(), []
        for raw_job in all_raw:
            t, c, u = raw_job.get("title", ""), raw_job.get("company", ""), raw_job.get("url", "")
            dedup = (t.lower().strip(), c.lower().strip())
            if dedup in seen:
                continue
            seen.add(dedup)
            id_url = normalize_job_id(t, c, u)
            id_plain = normalize_job_id(t, c, "")
            if id_url in previously_applied or id_plain in previously_applied:
                continue
            item = format_job_for_ui(raw_job, cfg_snapshot, is_custom=False)
            if not item:
                continue
            rec = activity_records.get(id_url) or activity_records.get(id_plain) or {}
            if isinstance(rec, dict) and rec.get("seen"):
                item["seen"] = True
                item["seenAt"] = rec.get("seenAt", "")
            if item.get("siteDomain") in filed_sites:
                item["previouslyFiledSite"] = True
            formatted_list.append(item)

        formatted_list.sort(key=lambda x: x["opportunityRank"], reverse=True)
        with STATE_LOCK:
            existing_custom = [j for j in APP_STATE["jobs"] if j.get("customSourceUrl")]
            APP_STATE["jobs"] = existing_custom + formatted_list
            sync_filed_flags_locked()
            if not FETCH_CANCEL_EVENT.is_set():
                APP_STATE["fetch_current"] = f"Done ({len(formatted_list)} matching roles)"
        schedule_excel_update()
    finally:
        pool.shutdown(wait=False, cancel_futures=True)
        with STATE_LOCK:
            APP_STATE["fetching_boards"] = False


# ==========================================
# 9. UNIFIED MOBILE + PC PWA HTML UI
# ==========================================
DASHBOARD_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0" />
  <meta name="theme-color" content="#081a3b" />
  <link rel="manifest" href="/manifest.json" />
  <link rel="icon" type="image/png" sizes="192x192" href="/icon-192.png" />
  <link rel="apple-touch-icon" href="/icon-192.png" />
  <title>JobHunter AI App (PC &amp; Mobile)</title>
  <style>
    :root {
      --bg-page: #f4f6f9; --bg-card: #ffffff; --text-main: #1e293b; --text-muted: #475569;
      --border-light: #e2e8f0; --primary-blue: #2563eb; --primary-blue-hover: #1d4ed8;
      --applied-green: #16a34a; --applied-green-hover: #15803d;
      --teal-resume: #0f766e; --teal-resume-hover: #115e59; --amber-btn: #d97706;
      --navy-deep: #081a3b; --navy-mid: #102b5b; --navy-accent: #183f80;
      --gold-soft: #f7c64b; --gold-bright: #f8ca59;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }
    body { background: var(--bg-page); color: var(--text-main); padding: 18px; line-height: 1.5; font-size: 15px; }
    .container { max-width: 1240px; margin: 0 auto; }

    header {
      display: flex; flex-wrap: wrap; justify-content: space-between; align-items: stretch; gap: 24px;
      margin-bottom: 18px; background: linear-gradient(125deg, #081a3b 0%, #102b5b 56%, #183f80 100%);
      border: 1px solid #2b528d; border-bottom: 3px solid var(--gold-soft); border-radius: 20px;
      padding: 22px 26px; box-shadow: 0 12px 28px rgba(8, 26, 59, 0.22); color: #f8fafc;
    }
    .brand-left { display: flex; align-items: center; gap: 22px; flex: 1 1 700px; min-width: 0; }
    .hero-poster-frame {
      position: relative; flex: 0 0 280px; height: 185px; border-radius: 14px; overflow: hidden;
      background: #081836; border: 2px solid var(--gold-soft); box-shadow: 0 8px 20px rgba(6, 18, 42, 0.35);
    }
    .hero-poster-frame > img { width: 100%; height: 100%; object-fit: cover; display: block; }
    .hero-poster-badge {
      position: absolute; bottom: 8px; right: 8px; background: rgba(255,255,255,0.96);
      border: 2px solid #f7c64b; border-radius: 11px; padding: 4px 8px;
      display: flex; align-items: center; gap: 7px; box-shadow: 0 6px 14px rgba(8, 26, 59, 0.38);
    }
    .hero-poster-badge img { width: 34px; height: 34px; border-radius: 7px; object-fit: contain; }
    .brand-brief-box { flex: 1 1 360px; min-width: 0; display: flex; flex-direction: column; justify-content: center; gap: 10px; }
    .brand-brief-box h1 { font-size: 1.9rem; font-weight: 900; color: #fff; line-height: 1.2; }
    .hero-tagline { margin: 0; color: var(--gold-bright); font-size: clamp(1.1rem, 2.2vw, 1.5rem); font-weight: 900; }
    .hero-microline { margin: 0; color: #fde68a; font-size: 0.94rem; font-weight: 800; letter-spacing: 0.08em; }
    .header-meta { display: flex; flex-direction: column; justify-content: center; gap: 10px; align-items: flex-end; }
    .mode-action-row { display: flex; flex-wrap: wrap; align-items: center; justify-content: flex-end; gap: 8px; }
    .lan-badge { background: rgba(255,255,255,0.12); color: #f8fafc; border: 1px solid rgba(253,230,138,0.45); padding: 6px 12px; border-radius: 8px; font-size: 0.85rem; font-weight: 700; }
    .features-btn {
      background: linear-gradient(135deg, #f7c64b 0%, #f59e0b 100%); color: var(--navy-deep);
      border: 1px solid #fde68a; padding: 6px 13px; border-radius: 8px; font-size: 0.85rem; font-weight: 900; cursor: pointer;
    }
    .privacy-link { color: var(--navy-deep); font-size: 0.85rem; font-weight: 800; text-decoration: none; background: var(--gold-soft); border: 1px solid var(--gold-bright); padding: 6px 12px; border-radius: 8px; }

    .campaign-stack {
      display: grid; gap: 14px; margin: 0 0 18px;
      background: linear-gradient(180deg, #0b2047 0%, #102b5b 100%);
      border: 1px solid #2b528d; border-top: 2px solid rgba(247,198,75,0.45);
      border-radius: 20px; padding: 14px; box-shadow: 0 14px 32px rgba(8, 26, 59, 0.18);
    }
    .campaign-two-col { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 14px; }
    @media (max-width: 980px) { .campaign-two-col { grid-template-columns: 1fr; } }
    .campaign-card {
      display: grid; grid-template-columns: minmax(175px, 0.42fr) minmax(220px, 0.58fr); overflow: hidden;
      border-radius: 16px; background: linear-gradient(135deg, #081a3b 0%, #102b5b 58%, #163d79 100%);
      border: 1px solid rgba(247,198,75,0.36); color: #f8fafc; min-height: 235px;
    }
    .campaign-art { min-height: 220px; background: #081836; border-right: 1px solid rgba(247,198,75,0.25); }
    .campaign-art img { width: 100%; height: 100%; min-height: 220px; display: block; object-fit: cover; }
    .campaign-copy { display: flex; flex-direction: column; justify-content: space-between; align-items: flex-start; gap: 9px; padding: 18px; }
    .campaign-kicker { color: var(--gold-bright); font-size: 0.76rem; font-weight: 900; letter-spacing: 0.12em; text-transform: uppercase; }
    .campaign-copy h2 { color: #fff; font-size: clamp(1.15rem, 1.75vw, 1.45rem); line-height: 1.18; font-weight: 900; }
    .campaign-copy p { color: #e2ecff; font-size: 0.88rem; line-height: 1.46; }
    .campaign-points { display: flex; flex-wrap: wrap; gap: 6px; }
    .campaign-points span { border: 1px solid rgba(247,198,75,0.42); background: rgba(247,198,75,0.11); border-radius: 999px; padding: 4px 10px; color: #fef3c7; font-size: 0.74rem; font-weight: 700; }
    .campaign-actions { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
    .campaign-btn { border: 0; border-radius: 8px; padding: 8px 12px; font-size: 0.81rem; font-weight: 900; text-decoration: none; cursor: pointer; display: inline-flex; align-items: center; gap: 6px; }
    .campaign-btn.gold { background: var(--gold-soft); color: #081a3b; }
    .campaign-btn.light { background: #fffdf7; color: #102b5b; border: 1px solid rgba(247,198,75,0.65); }
    .campaign-btn.secondary-gold { background: rgba(247,198,75,0.16); color: #fde68a; border: 1px solid rgba(247,198,75,0.55); }
    .campaign-btn.calendar { background: #fef3c7; color: #081a3b; border: 1px solid var(--gold-soft); }
    .campaign-footnote { color: #fde68a; font-size: 0.74rem; opacity: 0.92; }

    .profile-launcher-bar {
      display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px;
      background: linear-gradient(125deg, #081a3b 0%, #102b5b 100%); color: #f8fafc;
      border: 1px solid #2b528d; border-top: 2px solid var(--gold-soft); border-radius: 14px; padding: 14px 20px;
    }
    .profile-launcher-left { display: flex; flex-wrap: wrap; align-items: center; gap: 10px; }
    .profile-summary-strip { font-size: 0.92rem; color: #cbd5e1; }
    .profile-summary-strip strong { color: #fff; }
    .btn-profile-dark { background: #1e293b; color: #fff; border: 1px solid #475569; padding: 10px 18px; border-radius: 8px; font-size: 0.94rem; font-weight: 700; cursor: pointer; }
    .btn-complete-reset { background: #991b1b; color: #fff; border: 1px solid #fca5a5; padding: 10px 16px; border-radius: 8px; font-size: 0.9rem; font-weight: 800; cursor: pointer; }

    .alert-banner { display: none; background: #fef2f2; border: 2px solid #ef4444; border-radius: 10px; padding: 14px 18px; margin-bottom: 16px; color: #7f1d1d; }
    .alert-banner.visible { display: block; }
    .alert-item { font-size: 0.9rem; padding: 8px 0; border-top: 1px solid #fecaca; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; }
    .alert-link-btn { display: inline-flex; align-items: center; gap: 4px; padding: 5px 11px; border-radius: 6px; font-size: 0.82rem; font-weight: 700; text-decoration: none; }
    .alert-jd-btn { background: #1d4ed8; color: #fff; }
    .alert-res-btn { background: #0f766e; color: #fff; }
    .alert-reply-btn { background: #dc2626; color: #fff; }

    .card { background: var(--bg-card); border: 1px solid var(--border-light); border-radius: 12px; padding: 16px 18px; margin-bottom: 16px; }
    .card h2 { font-size: 1.08rem; font-weight: 800; margin-bottom: 12px; color: #0f172a; }
    .meta-line { font-size: 0.9rem; color: #334155; margin-bottom: 6px; }
    .input-group { display: flex; gap: 10px; flex-wrap: wrap; margin-bottom: 10px; }
    input[type="text"], input[type="url"], input[type="email"], select { padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 7px; font-size: 0.92rem; background: #fff; outline: none; flex: 1; min-width: 150px; }

    .btn { border: none; padding: 9px 14px; border-radius: 7px; font-size: 0.88rem; font-weight: 700; cursor: pointer; text-decoration: none; display: inline-flex; align-items: center; justify-content: center; gap: 6px; white-space: nowrap; }
    .btn:disabled { opacity: 0.45; cursor: not-allowed; }
    .btn-blue { background: var(--primary-blue); color: #fff; }
    .btn-green { background: var(--applied-green); color: #fff; }
    .btn-dark { background: #0f172a; color: #fff; }
    .btn-amber { background: var(--amber-btn); color: #fff; }
    .btn-indigo { background: #4338ca; color: #fff; }
    .btn-emerald { background: #047857; color: #fff; }
    .btn-danger { background: #dc2626; color: #fff; }
    .btn-outline { background: #fff; color: var(--text-main); border: 1px solid #cbd5e1; }
    .btn-row { display: flex; flex-wrap: wrap; gap: 10px; margin-top: 10px; align-items: center; }

    .fetch-monitor-inline {
      display: flex; flex-wrap: wrap; align-items: center; gap: 10px;
      background: #eff6ff; border: 1px solid #93c5fd; border-radius: 10px;
      padding: 8px 12px; margin-top: 10px; font-size: 0.84rem; color: #1e3a8a; font-weight: 700;
    }
    .fetch-track { flex: 1 1 180px; height: 8px; background: #dbeafe; border-radius: 999px; overflow: hidden; }
    .real-progress-fill { height: 100%; width: 0%; background: linear-gradient(90deg, #16a34a, #2563eb); transition: width 0.2s ease; }
    .btn-stop-fetch {
      background: #dc2626; color: #fff; border: 1px solid #991b1b; padding: 6px 12px;
      border-radius: 7px; font-size: 0.82rem; font-weight: 800; cursor: pointer; display: none;
    }
    .btn-stop-fetch.visible { display: inline-flex; align-items: center; gap: 5px; }

    .site-chips { display: flex; flex-wrap: wrap; gap: 8px; margin-bottom: 10px; }
    .portal-check-chip { display: inline-flex; align-items: center; gap: 6px; font-size: 0.84rem; font-weight: 700; background: #eff6ff; border: 1px solid #bfdbfe; color: #1d4ed8; padding: 5px 12px; border-radius: 999px; cursor: pointer; }
    .portal-ext-link { color: inherit; text-decoration: none; font-weight: 800; }
    .site-chip { display: inline-flex; align-items: center; gap: 6px; font-size: 0.84rem; background: #f1f5f9; border: 1px solid #cbd5e1; padding: 4px 10px; border-radius: 999px; }
    .site-chip button { background: #ef4444; color: #fff; border: none; border-radius: 50%; width: 18px; height: 18px; cursor: pointer; font-weight: 700; }

    .filter-bar { background: var(--bg-card); border: 1px solid var(--border-light); border-radius: 12px; padding: 14px 18px; margin-bottom: 16px; display: flex; flex-wrap: wrap; align-items: center; gap: 12px; }
    .select-all-lbl { display: inline-flex; align-items: center; gap: 6px; font-size: 0.86rem; font-weight: 700; color: #334155; cursor: pointer; }
    .ats-slider-wrap { display: inline-flex; align-items: center; gap: 8px; padding: 4px 10px; border-radius: 999px; background: #f1f5f9; border: 1px solid #cbd5e1; font-size: 0.84rem; font-weight: 700; color: #081a3b; }
    .ats-slider-wrap input[type="range"] { width: 120px; accent-color: #081a3b; cursor: pointer; }
    .ats-slider-val { min-width: 44px; text-align: center; background: #fef3c7; color: #081a3b; border-radius: 999px; padding: 2px 7px; font-weight: 800; }

    /* Bigger & centered unapplied badge */
    .status-pill {
      display: flex; align-items: center; justify-content: center; gap: 8px;
      flex: 1 1 100%; max-width: 440px; min-height: 54px; margin: 4px auto 0;
      background: linear-gradient(135deg, #081a3b 0%, #183f80 100%); color: #f8fafc;
      border: 2px solid #f7c64b; border-radius: 14px; padding: 12px 26px;
      font-size: 1.08rem; font-weight: 800;
      box-shadow: 0 6px 16px rgba(8, 26, 59, 0.24);
      white-space: nowrap; font-variant-numeric: tabular-nums;
    }
    .status-pill .count-num { color: #f8ca59; font-size: 1.25rem; font-weight: 900; }
    .status-pill .count-sub { color: #fde68a; font-size: 0.96rem; font-weight: 800; }
    .applied-excel-note { background: #ecfdf5; border: 1px solid #86efac; color: #166534; border-radius: 10px; padding: 10px 14px; margin-bottom: 12px; font-size: 0.88rem; font-weight: 700; }

    .table-card { background: var(--bg-card); border: 1px solid var(--border-light); border-radius: 12px; overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; text-align: left; }
    th { background: #f8fafc; color: var(--text-muted); font-size: 0.82rem; text-transform: uppercase; padding: 14px 16px; border-bottom: 1px solid var(--border-light); }
    td { padding: 16px; border-bottom: 1px solid var(--border-light); vertical-align: top; font-size: 0.92rem; }
    tr.row-applied { background: #f0fdf4; }
    tr.row-seen { background: #fffbeb; }
    tr.row-scraped-highlight { background: #fffbeb; border-left: 5px solid #f59e0b; box-shadow: inset 0 0 0 1px #fde68a; }
    tr.row-highlight { outline: 3px solid #2563eb; background: #eff6ff; }
    .badge-scraped { display: inline-block; background: #fef3c7; color: #92400e; border: 1px solid #f59e0b; font-size: 0.76rem; font-weight: 800; padding: 2px 8px; border-radius: 999px; margin-bottom: 5px; }
    .job-row-top-header { display: flex; align-items: flex-start; gap: 10px; margin-bottom: 4px; }
    .btn-row-close-topleft { flex-shrink: 0; background: #fee2e2; color: #b91c1c; border: 1.5px solid #fca5a5; width: 28px; height: 28px; border-radius: 7px; font-size: 1.05rem; font-weight: 900; cursor: pointer; display: inline-flex; align-items: center; justify-content: center; }
    .role-title { font-size: 1.06rem; font-weight: 800; color: #0f172a; text-decoration: none; display: block; }
    .role-title:hover { color: var(--primary-blue); text-decoration: underline; }
    .meta { font-size: 0.88rem; color: var(--text-muted); margin-bottom: 8px; }
    .badge-loc { display: inline-block; background: #ecfdf5; color: #047857; border: 1px solid #a7f3d0; font-size: 0.8rem; font-weight: 700; padding: 3px 9px; border-radius: 6px; margin-right: 5px; margin-bottom: 5px; }
    .badge-tag { display: inline-block; background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; font-size: 0.8rem; font-weight: 700; padding: 3px 9px; border-radius: 999px; margin-right: 5px; margin-bottom: 5px; }
    .badge-filed { display: inline-block; background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; font-size: 0.8rem; font-weight: 700; padding: 3px 9px; border-radius: 6px; margin-bottom: 5px; }
    .btn-return-row { background: #f8fafc; color: #334155; border: 1px solid #cbd5e1; padding: 3px 8px; border-radius: 6px; font-size: 0.76rem; font-weight: 700; cursor: pointer; margin-top: 4px; }

    .score-big { font-size: 1.25rem; font-weight: 800; color: #15803d; }
    .score-big.low { color: #b91c1c; }
    .score-sub { font-size: 0.8rem; color: var(--text-muted); margin-top: 2px; }
    .progress-bar { width: 115px; height: 7px; background: #e2e8f0; border-radius: 999px; margin-top: 6px; overflow: hidden; }
    .progress-fill { height: 100%; background: #16a34a; transition: width 0.2s ease; }
    .progress-fill.low { background: #ef4444; }
    .btn-ats-check { margin-top: 9px; background: #eff6ff; color: #1d4ed8; border: 1.5px solid #93c5fd; padding: 7px 11px; border-radius: 8px; font-size: 0.82rem; font-weight: 800; cursor: pointer; display: inline-flex; align-items: center; gap: 7px; }
    .btn-upgrade-resume { margin-top: 6px; background: #fef3c7; color: #78350f; border: 1px solid #f59e0b; padding: 6px 10px; border-radius: 8px; font-size: 0.78rem; font-weight: 800; cursor: pointer; display: inline-flex; align-items: center; gap: 5px; }
    .missing-count-badge { display: inline-flex; background: #fef3c7; color: #92400e; border: 1px solid #f59e0b; padding: 2px 8px; border-radius: 999px; font-size: 0.75rem; font-weight: 800; }
    .missing-count-badge.high-gap { background: #fee2e2; color: #991b1b; border-color: #ef4444; }
    .missing-count-badge.zero-gap { background: #dcfce7; color: #166534; border-color: #22c55e; }
    .jd-compare-inline { margin-top: 8px; font-size: 0.78rem; color: #334155; background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 7px; padding: 6px 8px; max-width: 240px; line-height: 1.4; }

    .actions-stack { display: flex; flex-direction: column; gap: 9px; min-width: 300px; max-width: 365px; }
    .resume-menu-row { display: flex; align-items: center; gap: 7px; }
    .resume-menu-select { flex: 1; padding: 7px 9px; font-size: 0.84rem; border: 1px solid #0f766e; border-radius: 7px; background: #f0fdfa; color: #0f766e; font-weight: 700; min-width: 0; }
    .btn-resume { background: var(--teal-resume); color: #fff; border: none; padding: 7px 11px; border-radius: 7px; font-size: 0.82rem; font-weight: 700; cursor: pointer; text-decoration: none; }
    .action-row-primary { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }
    .btn-apply { flex: 2; background: var(--primary-blue); color: #fff; border: none; padding: 9px 15px; border-radius: 7px; font-size: 0.9rem; font-weight: 800; cursor: pointer; }
    .btn-apply.seen { background: #fef3c7; color: #78350f; border: 1.5px solid #f59e0b; }
    .btn-apply.applied { background: var(--applied-green); color: #fff; }
    .btn-confirm-applied { background: #ecfdf5; color: #166534; border: 1px solid #86efac; padding: 8px 10px; border-radius: 7px; font-size: 0.82rem; font-weight: 800; cursor: pointer; white-space: nowrap; }
    .action-row-prep { display: grid; grid-template-columns: 1fr 1fr 1.35fr; gap: 7px; align-items: center; }
    .btn-mini { padding: 8px 10px; font-size: 0.84rem; width: 100%; }
    .btn-company-email { background: #0f172a; color: #fff; border: 1px solid #0f172a; }
    .btn-company-email.recd { background: #b91c1c; color: #fff; border: 1px solid #991b1b; font-weight: 800; box-shadow: 0 2px 6px rgba(185, 28, 28, 0.35); }
    .reply-action-split { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; align-items: stretch; }
    .reply-status-box { background: #f8fafc; border: 1px solid #cbd5e1; border-radius: 8px; padding: 7px 9px; display: flex; flex-direction: column; justify-content: space-between; gap: 5px; }
    .reply-box-heading { font-size: 0.72rem; font-weight: 800; text-transform: uppercase; letter-spacing: 0.04em; color: #475569; }
    .btn-autofill-prompt { background: #fffbeb; color: #92400e; border: 1px solid #f59e0b; padding: 7px 10px; border-radius: 7px; font-size: 0.82rem; font-weight: 700; cursor: pointer; text-align: left; }

    .modal-backdrop { display: none; position: fixed; inset: 0; background: rgba(15,23,42,0.62); align-items: center; justify-content: center; padding: 16px; z-index: 50; }
    .modal-backdrop.open { display: flex; }
    .modal-box { background: #fff; border-radius: 14px; max-width: 860px; width: 100%; padding: 22px; max-height: 90vh; overflow-y: auto; box-shadow: 0 12px 28px rgba(15,23,42,0.28); }
    .modal-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; border-bottom: 1px solid var(--border-light); padding-bottom: 10px; gap: 8px; }
    .modal-box pre { background: #f8fafc; border: 1px solid var(--border-light); padding: 14px; border-radius: 8px; white-space: pre-wrap; font-size: 0.92rem; line-height: 1.55; margin: 10px 0; max-height: 360px; overflow-y: auto; }
    .features-table-wrap { max-height: 58vh; overflow-y: auto; border: 1px solid #cbd5e1; border-radius: 10px; margin-top: 10px; }
    .features-table { width: 100%; border-collapse: collapse; font-size: 0.85rem; }
    .features-table th { position: sticky; top: 0; background: #0f172a; color: #f8fafc; padding: 9px 11px; text-align: left; }
    .features-table td { padding: 8px 11px; border-bottom: 1px solid #e2e8f0; color: #1e293b; vertical-align: top; }
    .profile-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(230px, 1fr)); gap: 12px; margin-bottom: 12px; }
    .field-wrap { display: flex; flex-direction: column; gap: 5px; }
    .field-wrap label { font-size: 0.8rem; font-weight: 700; color: var(--text-muted); text-transform: uppercase; }
    .upload-zone { border: 1px dashed #94a3b8; background: #f8fafc; border-radius: 8px; padding: 12px 14px; margin-top: 10px; }
    .resume-chip-list { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 8px; }
    .resume-chip { display: inline-flex; align-items: center; gap: 7px; background: #e2e8f0; color: #0f172a; border: 1px solid #94a3b8; padding: 5px 11px; border-radius: 999px; font-size: 0.84rem; font-weight: 700; }
    .resume-chip button { background: #dc2626; color: #fff; border: none; border-radius: 50%; width: 19px; height: 19px; cursor: pointer; font-weight: 800; }
    .toast { position: fixed; bottom: 18px; right: 18px; background: #0f172a; color: #fff; padding: 10px 16px; border-radius: 9px; font-size: 0.9rem; font-weight: 700; opacity: 0; pointer-events: none; transition: opacity 0.2s; z-index: 60; }
    .toast.show { opacity: 1; }
    .jh-tooltip {
      position: fixed; z-index: 99999; max-width: 280px; background: #081a3b; color: #f8fafc;
      border: 1px solid #f7c64b; border-radius: 10px; padding: 10px 12px;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      font-size: 0.84rem; line-height: 1.45; box-shadow: 0 10px 25px rgba(8, 26, 59, 0.48);
      pointer-events: none; opacity: 0; transform: translateY(4px); transition: opacity 0.15s ease, transform 0.15s ease;
    }
    .jh-tooltip.visible { opacity: 1; transform: translateY(0); }
    .jh-tooltip-title { font-weight: 800; color: #f7c64b; margin-bottom: 3px; font-size: 0.88rem; }
  </style>
</head>
<body>
<div class="container">
  <header id="top">
    <div class="brand-left">
      <div class="hero-poster-frame">
        <img src="/poster_match.png" alt="JobHunter AI Hero" loading="eager" onerror="this.style.display='none'" />
        <div class="hero-poster-badge">
          <img src="/icon-192.png" alt="Logo" onerror="this.style.display='none'" />
          <div style="line-height:1.15;color:#081a3b;">
            <div style="font-size:0.7rem;font-weight:900;">Confident, Cool &amp; Easy</div>
            <div style="display:inline-block;margin-top:2px;background:#f7c64b;color:#081a3b;font-size:0.62rem;font-weight:900;padding:1px 6px;border-radius:999px;">Job Search &#128269;</div>
          </div>
        </div>
      </div>
      <div class="brand-brief-box">
        <h1>JobHunter AI App (PC &amp; Mobile)</h1>
        <p class="hero-tagline">Find. Apply. Prepare. Get Hired.</p>
        <p class="hero-microline">Confident. Cool. Easy.</p>
      </div>
    </div>
    <div class="header-meta">
      <div class="mode-action-row">
        <button type="button" class="features-btn" id="appFeaturesBtn">&#10024; App Features</button>
      </div>
      <div class="lan-badge">Live URL: __MOBILE_URL__</div>
      <a class="privacy-link" href="/privacy">Privacy Policy</a>
    </div>
  </header>

  <section class="campaign-stack" aria-label="Your JobHunter AI workspace actions">
    <div class="campaign-two-col">
      <article class="campaign-card">
        <div class="campaign-art"><img src="/poster_discover.png" alt="Match and improve" loading="eager" onerror="this.style.display='none'" /></div>
        <div class="campaign-copy">
          <div>
            <span class="campaign-kicker">Match and improve</span>
            <h2>Make Every Application More Job-Ready.</h2>
          </div>
          <p>Upload your resume, compare it with job requirements, review the estimated ATS match, and identify missing skills and keywords before you apply.</p>
          <div class="campaign-points"><span>Resume matching</span><span>ATS gap check</span><span>Skill insights</span></div>
          <div class="campaign-actions">
            <a class="campaign-btn gold" href="#jobPortalSection">Explore Job Portals &rarr;</a>
            <button class="campaign-btn secondary-gold" type="button" id="posterAtsCta">Check ATS on First Job</button>
            <button class="campaign-btn gold" type="button" id="posterExcelCta">Open My Tracker &rarr;</button>
            <a class="campaign-btn light" id="bookmarkletLink" href="#autofillSetupModal">Set Up Auto-Fill</a>
          </div>
          <span class="campaign-footnote">Match scores are estimates, not guarantees of shortlisting.</span>
        </div>
      </article>

      <article class="campaign-card">
        <div class="campaign-art"><img src="/poster_prepare.png" alt="Prepare to impress" loading="eager" onerror="this.style.display='none'" /></div>
        <div class="campaign-copy">
          <div>
            <span class="campaign-kicker">Prepare to impress</span>
            <h2>Get Interview-Ready Before the Call.</h2>
          </div>
          <p>Open a job and use its built-in JD summary, role-specific mock test, and interview preparation tools. Turn each opportunity into a focused preparation plan.</p>
          <div class="campaign-points"><span>Decode JD</span><span>Skill test</span><span>AI interview prep</span></div>
          <div class="campaign-actions">
            <a class="campaign-btn gold" href="#jobResultsSection">Choose a Job &amp; Prepare &rarr;</a>
            <a class="campaign-btn calendar" id="posterCalendarBtn" href="/calendar" target="_blank" rel="noopener">&#128197; Calendar Page &#8599;</a>
            <button class="campaign-btn secondary-gold" type="button" id="posterCheckRepliesCta">Check Company Replies</button>
          </div>
          <span class="campaign-footnote">JD, Test and Interview Prep actions are available on each listed job.</span>
        </div>
      </article>
    </div>

    <div class="profile-launcher-bar">
      <div class="profile-launcher-left">
        <button type="button" class="btn-profile-dark" id="openProfileModalBtn">&#9881;&#65039; User Profile &amp; Resume Data Entry</button>
        <button type="button" class="btn-complete-reset" id="completeResetBtn">&#128260; Complete Reset</button>
      </div>
      <div class="profile-summary-strip" id="profileSummaryStrip"><strong>Profile:</strong> Not configured yet &bull; <strong>Resumes:</strong> None uploaded</div>
    </div>
  </section>

  <section class="alert-banner" id="emailAlertBanner">
    <h3>&#128233; Company Reply Alert! New Response(s) Detected in Your Inbox</h3>
    <div id="emailAlertList"></div>
  </section>

  <section class="card" id="jobPortalSection">
    <h2>&#127760; Custom Site Scraper &amp; Top 10 Job Portals</h2>
    <div class="input-group">
      <input type="url" id="customSiteUrl" placeholder="Paste any career page URL (e.g. https://jobs.ashbyhq.com/zapier)" />
      <button type="button" class="btn btn-blue" id="addSiteBtn">Scrape &amp; Score</button>
    </div>
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px;">
      <span class="meta-line" style="margin:0;"><strong>Tick Job Portals to Select (Top 10):</strong></span>
      <label class="select-all-lbl"><input type="checkbox" id="selectAllPortals" /> Select All</label>
    </div>
    <div class="site-chips" id="portalLinks"></div>
    <div class="site-chips" id="siteChips"></div>
    <div class="meta-line"><strong>Previously Filed Sites Saved:</strong> <span id="filedSitesCount">0</span> &bull; <strong>Session Rule:</strong> Green Applied ticks show for the last 5 confirmed applications; all earlier ones are saved in Excel.</div>
    <div class="btn-row">
      <button type="button" class="btn btn-emerald" id="fetchAll10Btn">&#9889; Fetch All 10 Boards</button>
      <button type="button" class="btn btn-blue" id="fetchSelectedPortalsBtn">Fetch Selected Sites</button>
    </div>
    <div class="fetch-monitor-inline">
      <span id="fetchStatusBadge">Ready — click Fetch All 10</span>
      <div class="fetch-track"><div class="real-progress-fill" id="realProgressFill"></div></div>
      <span id="fetchCountMeta">0/10 boards</span>
      <button type="button" class="btn-stop-fetch" id="stopFetchBtn">&#9209; Stop Fetch</button>
    </div>
  </section>

  <section class="filter-bar">
    <input type="text" id="searchInput" placeholder="Filter title, company, or keyword..." />
    <select id="regionFilter" style="max-width:215px;">
      <option value="all">All Opportunities</option>
      <option value="india">India / APAC</option>
      <option value="global">International / Global</option>
    </select>
    <div class="ats-slider-wrap" title="Filter roles by ATS score (0% to 100%)">
      <label for="atsMinSlider">ATS:</label>
      <input type="range" id="atsMinSlider" min="0" max="100" step="1" value="0" />
      <span class="ats-slider-val" id="atsMinValue">0%+</span>
    </div>
    <label class="select-all-lbl"><input type="checkbox" id="unappliedOnlyToggle" checked /> Unapplied Only</label>
    <label class="select-all-lbl"><input type="checkbox" id="appliedOnlyToggle" /> Applied</label>
    <label class="select-all-lbl"><input type="checkbox" id="replyReceivedToggle" /> Company Reply Received</label>
    <button type="button" class="btn btn-outline" id="resetFiltersBtn" style="padding:6px 12px;font-size:0.84rem;">Reset Filters</button>
    <div class="status-pill" id="countPill" role="status" aria-live="polite"><span class="count-num" id="countNum">0</span><span id="countLabel">unapplied</span><span class="count-sub" id="countSub">(0 shown)</span></div>
  </section>

  <div class="applied-excel-note" id="appliedExcelNote" style="display:none;">
    &#128202; Green <strong>Applied &#10003;</strong> ticks show for the <strong>last 5</strong> confirmed applied jobs in this list. All earlier applied jobs are preserved in your Excel tracker.
  </div>

  <section class="table-card" id="jobResultsSection">
    <table>
      <thead>
        <tr>
          <th>Role &amp; Platform</th>
          <th>ATS Score &amp; Check</th>
          <th>Resume &amp; Actions</th>
        </tr>
      </thead>
      <tbody id="jobsBody"></tbody>
    </table>
  </section>
</div>

<!-- App Features Modal -->
<div class="modal-backdrop" id="featuresModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3>&#10024; JobHunter AI — Complete Button &amp; Feature Specs</h3>
      <button type="button" class="btn btn-outline" data-close="featuresModal">&times;</button>
    </div>
    <div class="features-table-wrap">
      <table class="features-table">
        <thead><tr><th>Section</th><th>Button</th><th>Specification / Action</th></tr></thead>
        <tbody>
          <tr><td>Header</td><td>App Features</td><td>Opens this complete button &amp; feature reference table.</td></tr>
          <tr><td>Header</td><td>Privacy Policy</td><td>Opens <code>/privacy</code> explaining local data handling and external portals.</td></tr>
          <tr><td>Match Card</td><td>Explore Job Portals</td><td>Scrolls to the Custom Scraper &amp; Top 10 Job Portals panel.</td></tr>
          <tr><td>Match Card</td><td>Check ATS on First Job</td><td>Highlights the first job row and runs the ATS Skills/Requirements Gap Check.</td></tr>
          <tr><td>Match Card</td><td>Open My Tracker</td><td>Updates and opens the Excel/CSV tracker (<code>applied_jobs_tracker.xlsx</code>).</td></tr>
          <tr><td>Match Card</td><td>Set Up Auto-Fill</td><td>Opens the 1-click Auto-Fill Bookmarklet setup &amp; active profile preview.</td></tr>
          <tr><td>Prepare Card</td><td>Choose a Job &amp; Prepare</td><td>Scrolls to the job results table for JD, Test, and Interview Prep actions.</td></tr>
          <tr><td>Prepare Card</td><td>Calendar Page</td><td>Opens <code>/calendar</code> to save interview reminders &amp; launch Google Calendar.</td></tr>
          <tr><td>Prepare Card</td><td>Check Company Replies</td><td>Scans Gmail IMAP headers for replies matching tracked companies/roles.</td></tr>
          <tr><td>Launcher</td><td>User Profile &amp; Resume Data Entry</td><td>Opens profile editor + multi-resume upload/removal + auto-extract from resume.</td></tr>
          <tr><td>Launcher</td><td>Complete Reset</td><td>Clears browser storage, profile, uploaded resumes, and logs for a fresh start.</td></tr>
          <tr><td>Portals</td><td>Scrape &amp; Score</td><td>Scrapes open roles from the pasted career URL, adds to top, and highlights them.</td></tr>
          <tr><td>Portals</td><td>Fetch All 10 Boards</td><td>Runs parallel fetching across the 10 built-in boards (starts only on click).</td></tr>
          <tr><td>Portals</td><td>Fetch Selected Sites</td><td>Fetches and scores jobs only from the ticked portals in the Top 10 list.</td></tr>
          <tr><td>Portals</td><td>Stop Fetch</td><td>Cancels remaining board fetches and keeps only jobs fetched up to that point.</td></tr>
          <tr><td>Filters</td><td>ATS Slider (0–100%)</td><td>Filters jobs by minimum ATS score and rescales the ATS progress bar from 0% to 100%.</td></tr>
          <tr><td>Filters</td><td>Reset Filters</td><td>Clears search, region, ATS slider, applied, and reply filters back to defaults.</td></tr>
        </tbody>
      </table>
    </div>
    <div style="display:flex;justify-content:flex-end;margin-top:14px;">
      <button type="button" class="btn btn-dark" data-close="featuresModal">Close</button>
    </div>
  </div>
</div>

<!-- Profile Modal -->
<div class="modal-backdrop" id="profileModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3>&#9881;&#65039; User Profile &amp; Resume Data Entry</h3>
      <div style="display:flex;gap:8px;align-items:center;">
        <button type="button" class="btn btn-amber" id="autoFillProfileFromResumeBtn" style="padding:6px 12px;font-size:0.82rem;">&#9889; Auto-Fill from Resume</button>
        <button type="button" class="btn btn-outline" data-close="profileModal">&times;</button>
      </div>
    </div>
    <div class="profile-grid">
      <div class="field-wrap"><label>Full Name</label><input type="text" id="cfgName" placeholder="Your Full Name" /></div>
      <div class="field-wrap"><label>Email Address</label><input type="email" id="cfgEmail" placeholder="you@gmail.com" /></div>
      <div class="field-wrap"><label>Phone Number</label><input type="text" id="cfgPhone" placeholder="+91 9876543210" /></div>
      <div class="field-wrap"><label>Profile / Portfolio Link</label><input type="url" id="cfgLinkedin" placeholder="Optional URL" /></div>
      <div class="field-wrap"><label>Location</label><input type="text" id="cfgLocation" placeholder="Hyderabad, India" /></div>
      <div class="field-wrap"><label>Resumes Folder Path</label><input type="text" id="cfgResumesDir" placeholder="Optional local folder path" /></div>
    </div>
    <div class="upload-zone">
      <div class="field-wrap"><label>Upload or Remove Resume File(s) (.pdf, .doc, .docx, .txt)</label></div>
      <div style="display:flex;gap:10px;margin-top:6px;flex-wrap:wrap;">
        <input type="file" id="directResumeFilesInput" multiple accept=".pdf,.doc,.docx,.txt" style="display:none;" />
        <input type="file" id="directResumeFolderInput" webkitdirectory directory multiple style="display:none;" />
        <button type="button" class="btn btn-blue" id="pickResumeFilesBtn">&#128196; Upload Resume File(s)</button>
        <button type="button" class="btn btn-indigo" id="pickResumeFolderBtn">&#128193; Upload Resume Folder</button>
      </div>
      <div class="resume-chip-list" id="modalResumeChips">None uploaded yet</div>
    </div>
    <div style="display:flex;justify-content:space-between;flex-wrap:wrap;gap:10px;margin-top:16px;">
      <button type="button" class="btn btn-danger" id="wipeTestDataBtn">&#128465;&#65039; Wipe Test Data</button>
      <button type="button" class="btn btn-green" id="saveConfigBtn">&#128190; Save &amp; Close</button>
    </div>
  </div>
</div>

<!-- Auto-Fill Setup Modal -->
<div class="modal-backdrop" id="autofillSetupModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3>&#9889; 1-Click Job Application Form Auto-Fill Setup</h3>
      <button type="button" class="btn btn-outline" data-close="autofillSetupModal">&times;</button>
    </div>
    <div class="upload-zone" style="margin-bottom:12px;">
      <div class="btn-row" style="margin-top:0;">
        <a id="modalBookmarkletDragBtn" href="#" class="btn btn-amber">&#9889; Auto-Fill Job Form</a>
        <button type="button" class="btn btn-blue" id="copyBookmarkletCodeBtn">&#128203; Copy Script</button>
        <button type="button" class="btn btn-outline" id="editProfileFromAutofillBtn">&#9881;&#65039; Edit Profile</button>
      </div>
    </div>
    <pre id="autofillPreviewBox"></pre>
    <div style="display:flex;justify-content:flex-end;"><button type="button" class="btn btn-dark" data-close="autofillSetupModal">Close</button></div>
  </div>
</div>

<!-- Info Modal -->
<div class="modal-backdrop" id="infoModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3 id="modalTitle">Details</h3>
      <button type="button" class="btn btn-outline" data-close="infoModal">&times;</button>
    </div>
    <pre id="modalBody"></pre>
    <div style="display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;">
      <a id="modalReplyMailBtn" href="#" class="btn btn-danger" style="display:none;">&#9993;&#65039; Reply in Default Mail</a>
      <button type="button" class="btn btn-dark" data-close="infoModal">Close</button>
    </div>
  </div>
</div>

<style>
  .pro-preview-banner { background:#fef3c7; border:1.5px solid #f59e0b; color:#78350f; border-radius:10px; padding:12px 14px; font-weight:800; margin-bottom:12px; }
  .pro-tier-card { border:1px solid #cbd5e1; border-radius:10px; padding:12px 14px; margin-bottom:10px; background:#f8fafc; }
  .pro-tier-lbl { font-size:0.75rem; font-weight:900; text-transform:uppercase; color:#1d4ed8; margin-bottom:4px; }
  .pro-blur { filter:blur(5px); user-select:none; pointer-events:none; opacity:0.75; }
  .pro-lock-box { background:#0f172a; color:#fde68a; border:1px solid #f7c64b; border-radius:10px; padding:12px 14px; font-weight:700; }
</style>
<div class="modal-backdrop" id="proPreviewModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3 id="proModalTitle">Pro Feature Preview</h3>
      <button type="button" class="btn btn-outline" data-close="proPreviewModal">&times;</button>
    </div>
    <div class="pro-preview-banner">This is a Pro feature. Only a preview is available right now - the full feature will unlock once you subscribe.</div>
    <div class="pro-tier-card">
      <div class="pro-tier-lbl">1. Free Sample</div>
      <div id="proSample1"></div>
    </div>
    <div class="pro-tier-card">
      <div class="pro-tier-lbl">2. Blurred Preview</div>
      <div class="pro-blur" id="proSample2"></div>
    </div>
    <div class="pro-lock-box">
      <div class="pro-tier-lbl" style="color:#f7c64b;">3. Subscription Required</div>
      <div id="proSample3">Rs 99 initial subscription, then Rs 10/month renewal (1 individual user only?no multi-client/resume sharing). Email rajashkavi@gmail.com for UPI & unlock code.</div>
    </div>
    <div style="display:flex;justify-content:flex-end;gap:10px;flex-wrap:wrap;margin-top:14px;">
      <div id="proUnlockBox" style="display:flex;gap:8px;flex-wrap:wrap;width:100%;margin:10px 0 6px;"><input id="proCodeInput" type="text" placeholder="Enter Pro unlock code (e.g. JH-9012)" style="flex:1;min-width:200px;padding:8px 10px;border:1px solid #cbd5e1;border-radius:8px;" /><button type="button" id="proUnlockBtn" class="btn btn-primary">Unlock Pro</button><div id="proUnlockMsg" style="width:100%;font-size:0.85rem;font-weight:700;color:#0f172a;"></div></div>
      <a id="proSubscribeMailBtn" href="mailto:rajashkavi@gmail.com?subject=JobHunter%20AI%20Pro%20Subscription%20(Rs%2099)" class="btn btn-amber">&#9993;&#65039; Subscribe (Rs 99)</a>
      <button type="button" class="btn btn-dark" data-close="proPreviewModal">Close</button>
    </div>
  </div>
</div>
<div class="toast" id="toast"></div>

<script>
let state = { user_config: {}, available_resumes: [], jobs: [], custom_sites: [], curated_portals: [], filed_sites: {}, email_alerts: [], fetching_boards: false, fetch_stopped: false };
let selectedPortals = new Set();
let portalsInitialized = false;
let progressPollTimer = null;
let autoRevealedAfterStop = false;

const esc = s => String(s || "").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;");
const safeHref = u => /^https?:\/\//i.test(String(u || "").trim()) ? String(u).trim() : "#";
const showToast = msg => { const t = document.getElementById("toast"); t.textContent = msg; t.classList.add("show"); clearTimeout(window._t); window._t = setTimeout(() => t.classList.remove("show"), 3000); };

document.querySelectorAll("[data-close]").forEach(b => b.onclick = () => document.getElementById(b.dataset.close).classList.remove("open"));
document.querySelectorAll(".modal-backdrop").forEach(bg => bg.addEventListener("click", e => { if (e.target === bg) bg.classList.remove("open"); }));

function openInfoModal(title, bodyText, replyMailto = "") {
  document.getElementById("modalTitle").textContent = title;
  document.getElementById("modalBody").textContent = bodyText;
  const replyBtn = document.getElementById("modalReplyMailBtn");
  if (replyMailto && /^mailto:/i.test(replyMailto)) {
    replyBtn.href = replyMailto;
    replyBtn.style.display = "inline-flex";
  } else {
    replyBtn.style.display = "none";
    replyBtn.href = "#";
  }
  document.getElementById("infoModal").classList.add("open");
}

function buildMailtoReply(alertObj) {
  const to = alertObj.from_email || alertObj.from || "";
  const subj = (alertObj.subject || "").startsWith("Re:") ? alertObj.subject : `Re: ${alertObj.subject || "Application Follow-Up"}`;
  return `mailto:${encodeURIComponent(to)}?subject=${encodeURIComponent(subj)}`;
}

async function copyTextSafe(text) {
  try { await navigator.clipboard.writeText(text); return true; } catch { return false; }
}

function populateProfileModalInputs() {
  const cfg = state.user_config || {};
  document.getElementById("cfgName").value = cfg.name || "";
  document.getElementById("cfgEmail").value = cfg.email || "";
  document.getElementById("cfgPhone").value = cfg.phone || "";
  document.getElementById("cfgLinkedin").value = cfg.linkedin || "";
  document.getElementById("cfgLocation").value = cfg.full_location || "";
  document.getElementById("cfgResumesDir").value = cfg.resumes_dir || "";
}

function buildBookmarkletUri(cfg) {
  const P = { name: cfg.name || "", first_name: cfg.first_name || "", last_name: cfg.last_name || "", email: cfg.email || "", phone: cfg.phone || "", linkedin: cfg.linkedin || "", full_location: cfg.full_location || "" };
  const code = `(function(){var P=${JSON.stringify(P)};var fields=document.querySelectorAll('input,textarea');var n=0;fields.forEach(function(el){var k=((el.name||'')+' '+(el.id||'')+' '+(el.placeholder||'')).toLowerCase();if(!el.value){if(k.includes('first')&&k.includes('name')){el.value=P.first_name;n++;}else if(k.includes('last')&&k.includes('name')){el.value=P.last_name;n++;}else if(k.includes('name')&&!k.includes('company')){el.value=P.name;n++;}else if(k.includes('email')){el.value=P.email;n++;}else if(k.includes('phone')||k.includes('mobile')){el.value=P.phone;n++;}else if(k.includes('linkedin')||k.includes('portfolio')){el.value=P.linkedin;n++;}else if(k.includes('location')||k.includes('city')){el.value=P.full_location;n++;}}});alert('JobHunter AI: Auto-filled '+n+' field(s)!');})();`;
  return "javascript:" + encodeURIComponent(code);
}

function ensureFetchedJobsAreVisible() {
  const jobs = state.jobs || [];
  if (!jobs.length) return;
  const sliderEl = document.getElementById("atsMinSlider");
  const unappliedOnly = document.getElementById("unappliedOnlyToggle").checked;
  const appliedOnly = document.getElementById("appliedOnlyToggle").checked;
  const replyOnly = document.getElementById("replyReceivedToggle").checked;
  const minAts = Number(sliderEl ? sliderEl.value : 0);

  const wouldShowAny = jobs.some(j => {
    if (unappliedOnly && !appliedOnly && j.applied) return false;
    if (appliedOnly && !unappliedOnly && !j.applied) return false;
    if (getJobActiveScore(j) < minAts) return false;
    if (replyOnly && !getMatchingReplyAlert(j)) return false;
    return true;
  });

  if (!wouldShowAny) {
    if (sliderEl) {
      sliderEl.value = "0";
      document.getElementById("atsMinValue").textContent = "0%+";
    }
    document.getElementById("appliedOnlyToggle").checked = false;
    document.getElementById("replyReceivedToggle").checked = false;
    document.getElementById("unappliedOnlyToggle").checked = false;
  }
}

function isProPreviewMode() {
  if (window.__JH_PRO_UNLOCKED__ || document.documentElement.dataset.proUnlocked === "1") return false;
  return Boolean(state && state.pro_preview_only);
}

function openProPreviewModal(featureName, job) {
  if (window.__JH_PRO_UNLOCKED__ || window.__JH_PRO_CHECKING__) return;

  const role = job ? `${job.title} (${job.company})` : "Selected Role";
  const contact = (state && state.pro_contact_email) || "rajashkavi@gmail.com";
  const samples = {
    "Calendar Page": [
      `Reminder 1 (Free): Follow up on ${role} in 48 hours via Google Calendar.`,
      `Reminder 2 (Blurred): Automated 2-round interview prep block + recruiter SLA alert.`,
      `Unlock full calendar scheduling, reminders, and export for Rs 99.`
    ],
    "Company Reply": [
      `Reply Check 1 (Free): Matches inbox sender domains against ${role}.`,
      `Reply Check 2 (Blurred): Thread sentiment, interview invite detection, one-click draft.`,
      `Unlock live Gmail reply monitoring and alerts for Rs 99.`
    ],
    "Test": [
      `Q1 (Free): Walk through your core workflow & validation checks for ${role}.`,
      `Q2 (Blurred): Root-cause RCA scenario + model answer rubric + score tracking.`,
      `Unlock all 4 stages & full interactive mock tests for Rs 99.`
    ],
    "Interview Prep": [
      `Prompt 1 (Free): STAR story mapping your top achievement to ${role}.`,
      `Prompt 2 (Blurred): Hiring-manager follow-ups, edge cases, and 30-60-90 day plan.`,
      `Unlock full AI interview prep & study guides for Rs 99.`
    ],
    "Upgrade Resume": [
      `Tip 1 (Free): Add measurable KPI impact bullets aligned to ${role}.`,
      `Tip 2 (Blurred): Keyword injection map + ATS section rewrites for missing skills.`,
      `Unlock full resume upgrade suggestions for Rs 99.`
    ],
    "ATS Check": [
      `Check 1 (Free): Top skill coverage snapshot for ${role}.`,
      `Check 2 (Blurred): Full JD requirement gap table + exact missing keyword list.`,
      `Unlock full ATS gap analysis for Rs 99.`
    ]
  };
  const arr = samples[featureName] || samples["ATS Check"];
  document.getElementById("proModalTitle").textContent = `${featureName} - Pro Preview`;
  document.getElementById("proSample1").textContent = arr[0];
  document.getElementById("proSample2").textContent = arr[1];
  document.getElementById("proSample3").textContent = `${arr[2]} Send email to ${contact} to unlock all features for Rs 99 only. UPI will be sent to only those who like to avail full features.`;
  const subBtn = document.getElementById("proSubscribeMailBtn");
  subBtn.textContent = `Subscribe (Rs 99) - ${contact}`;
  subBtn.href = `mailto:${encodeURIComponent(contact)}?subject=${encodeURIComponent("JobHunter AI Pro (Rs 99) - " + featureName)}`;
  document.getElementById("proPreviewModal").classList.add("open");
}


document.addEventListener("click", async (e) => {
  if (!e.target || e.target.id !== "proUnlockBtn") return;
  const code = (document.getElementById("proCodeInput")?.value || "").trim();
  const msgEl = document.getElementById("proUnlockMsg");
  if (!code) {
    if (msgEl) msgEl.textContent = "Please enter your unlock code.";
    return;
  }
  if (msgEl) msgEl.textContent = "Verifying...";
  try {
    const res = await fetch("/api/pro/unlock", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ code })
    });
    const data = await res.json().catch(() => ({}));
    if (res.ok && data.ok) {
      if (msgEl) msgEl.textContent = "Pro unlocked! Refreshing...";
      window.__JH_PRO_UNLOCKED__ = true;
      document.getElementById("proPreviewModal")?.classList.remove("open");
      location.reload();
    } else {
      if (msgEl) msgEl.textContent = data.error || "Invalid, expired, or revoked code.";
    }
  } catch (err) {
    if (msgEl) msgEl.textContent = "Network error while verifying code.";
  }
});


window.__JH_FORCE_UNLOCK__ = async () => {
  try {
    const r = await fetch("/api/pro/status", { credentials: "same-origin" });
    const j = await r.json().catch(() => ({}));
    if (j && j.unlocked) {
      window.__JH_PRO_UNLOCKED__ = true;
      document.documentElement.dataset.proUnlocked = "1";
      const m = document.getElementById("proPreviewModal");
      if (m) { m.classList.remove("open"); m.style.display = "none"; }
      return true;
    }
  } catch (_) {}
  return false;
};
setInterval(() => {
  if (window.__JH_PRO_UNLOCKED__ || document.documentElement.dataset.proUnlocked === "1") {
    const m = document.getElementById("proPreviewModal");
    if (m && (m.classList.contains("open") || m.style.display === "block")) {
      m.classList.remove("open");
      m.style.display = "none";
    }
  }
}, 250);
window.__JH_FORCE_UNLOCK__();


window.__JH_LAST_PRO_ACTION__ = null;
(function () {
  const origOpen = window.openProPreviewModal;
  if (typeof origOpen === "function" && !origOpen.__jhWrapped) {
    const wrapped = async function (featureName, job) {
      window.__JH_LAST_PRO_ACTION__ = { featureName, job };
      let unlocked = Boolean(window.__JH_PRO_UNLOCKED__ || document.documentElement.dataset.proUnlocked === "1");
      if (!unlocked) {
        try {
          const r = await fetch("/api/pro/status", { credentials: "same-origin" });
          const j = await r.json().catch(() => ({}));
          if (j && j.unlocked) {
            unlocked = true;
            window.__JH_PRO_UNLOCKED__ = true;
            document.documentElement.dataset.proUnlocked = "1";
          }
        } catch (_) {}
      }
      if (unlocked) {
        const jid = job && job.id ? encodeURIComponent(job.id) : "";
        if (featureName && /test/i.test(featureName) && jid) {
          window.open(`/prep?id=${jid}&mode=mock_test&stage=1`, "_blank", "noopener");
          return;
        }
        if (featureName && /reply|email|mail/i.test(featureName) && job) {
          const alerts = Array.isArray(state.email_alerts) ? state.email_alerts : [];
          const match = alerts.find(a => (a.company || "").toLowerCase().includes((job.company || "").toLowerCase()));
          if (match) {
            const subj = encodeURIComponent("Re: " + (match.subject || job.title || ""));
            const mailto = match.from ? `mailto:${match.from}?subject=${subj}` : "";
            openInfoModal(`Company Reply ? ${job.company}`, `Company Reply: Yes (Recd)\nFrom: ${match.from || ""}\nSubject: ${match.subject || ""}\nDate: ${match.date || ""}`, mailto);
          } else {
            openInfoModal(`Company Reply ? ${job.company}`, `Company Reply: No\nNo reply email detected yet from ${job.company}.`);
          }
          return;
        }
        return;
      }
      return origOpen.apply(this, arguments);
    };
    wrapped.__jhWrapped = true;
    window.openProPreviewModal = wrapped;
  }
})();

async function fetchState() {
  const res = await fetch("/api/state", { cache: "no-store" });
  state = await res.json();
  if (state.fetch_stopped && !autoRevealedAfterStop && (state.jobs || []).length > 0) {
    autoRevealedAfterStop = true;
    ensureFetchedJobsAreVisible();
  }
  renderAll();
}

function updateFetchProgressUI() {
  const pct = Number(state.fetch_progress || 0);
  const done = Number(state.fetch_done || 0);
  const total = Number(state.fetch_total || 10);
  document.getElementById("realProgressFill").style.width = `${pct}%`;
  document.getElementById("fetchCountMeta").textContent = `${done}/${total} boards`;
  document.getElementById("fetchStatusBadge").textContent = state.fetch_current || "Ready";
  document.getElementById("stopFetchBtn").classList.toggle("visible", Boolean(state.fetching_boards));
}

function startProgressPolling() {
  stopProgressPolling();
  autoRevealedAfterStop = false;
  document.getElementById("stopFetchBtn").classList.add("visible");
  progressPollTimer = setInterval(async () => {
    try {
      const d = await (await fetch("/api/state", { cache: "no-store" })).json();
      state = d;
      updateFetchProgressUI();
      if (!d.fetching_boards) {
        stopProgressPolling();
        if (d.fetch_stopped && (d.jobs || []).length > 0) {
          ensureFetchedJobsAreVisible();
        }
        renderAll();
      }
    } catch {}
  }, 600);
}
function stopProgressPolling() {
  if (progressPollTimer) { clearInterval(progressPollTimer); progressPollTimer = null; }
}

function getMatchingReplyAlert(job) {
  const alerts = state.email_alerts || [];
  const comp = String(job.company || "").trim().toLowerCase();
  const title = String(job.title || "").trim().toLowerCase();
  return alerts.find(a => {
    const aComp = String(a.company || "").trim().toLowerCase();
    const aRole = String(a.role_title || "").trim().toLowerCase();
    return (comp && aComp && (aComp.includes(comp) || comp.includes(aComp))) || (title && aRole && aRole === title);
  }) || null;
}

function getLast5AppliedIdSet() {
  const applied = (state.jobs || []).filter(j => j.applied).sort((a, b) => String(b.appliedAt || "").localeCompare(String(a.appliedAt || "")));
  return new Set(applied.slice(0, 5).map(j => j.id));
}

function getJobActiveScore(job) {
  const compMap = job.resumeComparison || {};
  const activeComp = compMap[job.resumeFile] || null;
  return Number((activeComp && activeComp.score !== undefined) ? activeComp.score : (job.score || 0));
}

function renderAll() {
  const cfg = state.user_config || {};
  const resList = state.available_resumes || [];
  document.getElementById("bookmarkletLink").href = buildBookmarkletUri(cfg);
  document.getElementById("profileSummaryStrip").innerHTML =
    `<strong>Profile:</strong> ${cfg.name ? esc(cfg.name) : "Not configured yet"} &bull; <strong>Resumes:</strong> ${resList.length ? resList.length + " ready" : "None uploaded"}`;
  document.getElementById("modalResumeChips").innerHTML = resList.length
    ? resList.map(f => `<span class="resume-chip"><span>${esc(f)}</span><button type="button" data-remove-resume="${esc(f)}">&times;</button></span>`).join("")
    : `<span class="meta-line" style="margin:0;">None uploaded yet</span>`;
  document.getElementById("filedSitesCount").textContent = Object.keys(state.filed_sites || {}).length;
  updateFetchProgressUI();

  const portals = state.curated_portals || [];
  if (!portalsInitialized && portals.length) {
    portals.forEach(p => selectedPortals.add(p.url));
    portalsInitialized = true;
  }
  document.getElementById("portalLinks").innerHTML = portals.map(p => `
    <label class="portal-check-chip">
      <input type="checkbox" class="portal-cb" value="${esc(p.url)}" ${selectedPortals.has(p.url) ? "checked" : ""} />
      <span>${esc(p.name)}</span>
      <a class="portal-ext-link" href="${esc(safeHref(p.url))}" target="_blank" rel="noopener">&#8599;</a>
    </label>
  `).join("");
  document.getElementById("selectAllPortals").checked = portals.length > 0 && portals.every(p => selectedPortals.has(p.url));

  document.getElementById("siteChips").innerHTML = (state.custom_sites || []).map(s => `
    <span class="site-chip"><span>${esc(s.url.replace(/^https?:\/\//, ""))} (${s.jobs_found})</span><button type="button" data-remove-site="${esc(s.url)}">&times;</button></span>
  `).join("");

  const alerts = state.email_alerts || [];
  const alertBanner = document.getElementById("emailAlertBanner");
  alertBanner.classList.toggle("visible", alerts.length > 0);
  if (alerts.length) {
    document.getElementById("emailAlertList").innerHTML = alerts.map(a => `
      <div class="alert-item">
        <div><strong>${esc(a.company)}</strong> — <em>${esc(a.subject)}</em> (${esc(a.from)})</div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;">
          <a href="${esc(buildMailtoReply(a))}" class="alert-link-btn alert-reply-btn">&#9993;&#65039; Reply</a>
          ${a.jd_url ? `<a href="${esc(safeHref(a.jd_url))}" target="_blank" rel="noopener" class="alert-link-btn alert-jd-btn">Open JD</a>` : ""}
          ${a.resume_url ? `<a href="${esc(a.resume_url)}" target="_blank" rel="noopener" class="alert-link-btn alert-res-btn">Resume</a>` : ""}
        </div>
      </div>
    `).join("");
  }

  const allAppliedCount = (state.jobs || []).filter(j => j.applied).length;
  document.getElementById("appliedExcelNote").style.display = allAppliedCount > 5 ? "block" : "none";
  const last5Set = getLast5AppliedIdSet();

  const q = document.getElementById("searchInput").value.trim().toLowerCase();
  const reg = document.getElementById("regionFilter").value;
  const sliderEl = document.getElementById("atsMinSlider");
  const minAts = Math.max(0, Math.min(100, Number(sliderEl ? sliderEl.value : 0)));
  const valEl = document.getElementById("atsMinValue");
  if (valEl) valEl.textContent = `${minAts}%+`;

  const unappliedOnly = document.getElementById("unappliedOnlyToggle").checked;
  const appliedOnly = document.getElementById("appliedOnlyToggle").checked;
  const replyOnly = document.getElementById("replyReceivedToggle").checked;

  const filtered = (state.jobs || []).filter(j => {
    if (unappliedOnly && !appliedOnly && j.applied) return false;
    if (appliedOnly && !unappliedOnly && !j.applied) return false;
    if (getJobActiveScore(j) < minAts) return false;
    if (replyOnly && !getMatchingReplyAlert(j)) return false;
    if (reg !== "all" && j.regionTag !== reg) return false;
    if (q && !`${j.title} ${j.company} ${j.description}`.toLowerCase().includes(q)) return false;
    return true;
  });

  const unappliedCount = (state.jobs || []).filter(j => !j.applied).length;
  document.getElementById("countNum").textContent = String(unappliedCount);
  document.getElementById("countLabel").textContent = "unapplied";
  document.getElementById("countSub").textContent = `(${filtered.length} shown)`;

  document.getElementById("jobsBody").innerHTML = filtered.map(j => {
    const compMap = j.resumeComparison || {};
    const activeComp = compMap[j.resumeFile] || null;
    const scoreVal = getJobActiveScore(j);
    const barPct = Math.max(0, Math.min(100, scoreVal));
    const isLow = scoreVal < minAts;
    const missingCnt = Number((activeComp && activeComp.missing_count !== undefined) ? activeComp.missing_count : (j.missingSkillsCount ?? 0));
    const jdSkillsList = (activeComp && activeComp.jd_skills) ? activeComp.jd_skills : (j.jdSkills || []);
    const missingList = (activeComp && activeComp.missing_skills) ? activeComp.missing_skills.slice(0, 4) : [];
    const replyAlert = getMatchingReplyAlert(j);
    const gotReply = Boolean(replyAlert);
    const isApplied = Boolean(j.applied);
    const showApplied = isApplied && last5Set.has(j.id);
    const isSeen = !isApplied && Boolean(j.seen);
    const isScraped = Boolean(j.newlyScraped);
    const rowClass = [
      showApplied ? "row-applied" : (isSeen ? "row-seen" : ""),
      isScraped ? "row-scraped-highlight" : ""
    ].filter(Boolean).join(" ");
    const applyBtnClass = showApplied ? "applied" : (isSeen ? "seen" : "");
    const applyBtnLabel = showApplied ? "Applied ✓" : (isSeen ? "Seen (Open Again)" : "Apply");
    const badgeClass = missingCnt === 0 ? "zero-gap" : (missingCnt >= 5 ? "high-gap" : "");
    const menuOptions = resList.length
      ? resList.map(fn => {
          const ri = compMap[fn];
          return `<option value="${esc(fn)}" ${fn === j.resumeFile ? "selected" : ""}>${esc(fn)} — ${ri ? Number(ri.score).toFixed(1) : scoreVal.toFixed(1)}% (${ri ? ri.missing_count : missingCnt} missing)</option>`;
        }).join("")
      : `<option value="">No resume uploaded</option>`;
    return `
      <tr id="row-${esc(j.id)}" class="${rowClass}">
        <td>
          ${isScraped ? `<div><span class="badge-scraped">&#10024; Scraped URL Result</span></div>` : ""}
          <div class="job-row-top-header">
            <button type="button" class="btn-row-close-topleft" data-action="close-jd-row" data-id="${esc(j.id)}">&times;</button>
            <a href="${esc(safeHref(j.applyUrl))}" target="_blank" rel="noopener" class="role-title">${esc(j.title)}</a>
          </div>
          <div class="meta">${esc(j.company)} &bull; ${esc(j.platform)}</div>
          <div><span class="badge-loc">${esc(j.location)}</span><span class="badge-tag">${esc(j.regionLabel)}</span></div>
          ${j.previouslyFiledSite ? `<div><span class="badge-filed">&#9889; Site Filed Before (${esc(j.siteDomain)})</span></div>` : ""}
          <button type="button" class="btn-return-row" data-action="return-top">&#8592; Return</button>
        </td>
        <td>
          <div class="score-big ${isLow ? "low" : ""}">${scoreVal.toFixed(1)}%</div>
          <div class="score-sub">ATS Acceptance (0–100%)</div>
          <div class="progress-bar"><div class="progress-fill ${isLow ? "low" : ""}" style="width:${barPct.toFixed(1)}%"></div></div>
          <button type="button" class="btn-ats-check" data-action="ats-check" data-id="${esc(j.id)}">
            <span>&#128269; ATS Check</span>
            <span class="missing-count-badge ${badgeClass}">${missingCnt === 0 ? "✓ 0 missing" : "⚠ " + missingCnt + " missing"}</span>
          </button>
          <button type="button" class="btn-upgrade-resume" data-action="upgrade-resume" data-id="${esc(j.id)}">&#10024; Upgrade Resume</button>
          <div class="jd-compare-inline">
            <div><strong>JD Skills:</strong> ${esc(jdSkillsList.length ? jdSkillsList.slice(0, 5).join(", ") : "Role & Core Req")}</div>
            <div><strong>Missing (${missingCnt}):</strong> ${esc(missingList.length ? missingList.join(", ") : "None")}</div>
          </div>
        </td>
        <td>
          <div class="actions-stack">
            <div class="resume-menu-row">
              <select class="resume-menu-select" data-action="select-resume" data-id="${esc(j.id)}">${menuOptions}</select>
              ${j.resumeFile ? `<a href="/resume/${encodeURIComponent(j.resumeFile)}" target="_blank" class="btn-resume">Open</a>` : `<button type="button" data-action="open-profile-upload" class="btn-resume">Upload</button>`}
            </div>
            ${j.previouslyFiledSite ? `<button type="button" class="btn-autofill-prompt" data-action="autofill-prompt" data-id="${esc(j.id)}">&#128203; Auto-Fill Saved Profile &amp; Note</button>` : ""}
            <div class="action-row-primary">
              <button type="button" class="btn-apply ${applyBtnClass}" data-action="apply" data-id="${esc(j.id)}">${applyBtnLabel}</button>
              ${!isApplied
                ? `<button type="button" class="btn-confirm-applied" data-action="confirm-applied" data-id="${esc(j.id)}">Confirm Applied</button>`
                : `<button type="button" class="btn btn-outline" data-action="unapply" data-id="${esc(j.id)}">Undo</button>`}
              <button type="button" class="btn btn-outline" data-action="note" data-id="${esc(j.id)}">Cover Note</button>
            </div>
            <div class="reply-action-split">
              <div class="reply-status-box">
                <span class="reply-box-heading">Awaiting Reply</span>
                <button type="button" class="btn btn-company-email ${gotReply ? "recd" : ""} btn-mini" data-action="reply-email" data-id="${esc(j.id)}">${gotReply ? "Company Reply: Yes (Recd)" : "Company Reply: No"}</button>
                <span class="score-sub">${gotReply ? "Recd — click to Reply" : "Awaiting reply"}</span>
              </div>
              <div class="reply-status-box">
                <span class="reply-box-heading">Action</span>
                <a class="btn btn-outline btn-mini" href="/calendar?title=${encodeURIComponent(`Interview: ${j.title} — ${j.company}`)}" target="_blank" rel="noopener">&#128197; Calendar</a>
              </div>
            </div>
            <div class="action-row-prep">
              <button type="button" class="btn btn-outline btn-mini" data-action="jd" data-id="${esc(j.id)}">JD</button>
              <button type="button" class="btn btn-emerald btn-mini" data-action="mock_test" data-id="${esc(j.id)}">Test</button>
              <button type="button" class="btn btn-indigo btn-mini" data-action="interview" data-id="${esc(j.id)}">Interview Prep</button>
            </div>
          </div>
        </td>
      </tr>
    `;
  }).join("");
}

// Event bindings
document.getElementById("appFeaturesBtn").onclick = () => document.getElementById("featuresModal").classList.add("open");
document.getElementById("posterCalendarBtn").onclick = e => { if (isProPreviewMode()) { e.preventDefault(); openProPreviewModal("Calendar Page", (state.jobs || [])[0] || null); } };
document.getElementById("openProfileModalBtn").onclick = () => { populateProfileModalInputs(); document.getElementById("profileModal").classList.add("open"); };
document.getElementById("posterExcelCta").onclick = async () => {
  try {
    const isLocalHost = ["127.0.0.1", "localhost"].includes(window.location.hostname);
    if (!isLocalHost) {
      const a = document.createElement("a");
      a.href = "/api/open-excel";
      a.download = "applied_jobs_tracker.xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      return;
    }
    const res = await fetch("/api/open-excel", { method: "POST", body: "{}" });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);

    const contentType = res.headers.get("content-type") || "";
    if (contentType.includes("application/json")) {
      const data = await res.json();
      if (data.download_url) {
        const a = document.createElement("a");
        a.href = data.download_url;
        a.download = "applied_jobs_tracker.xlsx";
        document.body.appendChild(a);
        a.click();
        a.remove();
      }
      showToast(data.message || "Tracker ready.");
      return;
    }

    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "applied_jobs_tracker.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showToast("Excel tracker downloaded!");
  } catch (err) {
    showToast(`Tracker failed: ${err.message}`);
  }
};
document.getElementById("posterAtsCta").onclick = async () => {
  if (isProPreviewMode()) return openProPreviewModal("ATS Check", (state.jobs || [])[0] || null);
  if (!state.jobs.length) return showToast("Fetch jobs first to run ATS Check.");
  const first = state.jobs[0];
  document.getElementById(`row-${first.id}`)?.scrollIntoView({ behavior: "smooth", block: "center" });
  const d = await (await fetch("/api/ats-check", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: first.id, resume_file: first.resumeFile || "" }) })).json();
  if (d.ok) openInfoModal(`ATS Check — ${d.role}`, `Resume: ${d.resume_file}\nScore: ${Number(d.ats_score).toFixed(1)}%\nMissing (${d.missing_skills_count}): ${(d.missing_skills || []).join(", ")}`);
};
document.getElementById("posterCheckRepliesCta").onclick = async () => {
  if (isProPreviewMode()) return openProPreviewModal("Company Reply", (state.jobs || [])[0] || null);
  const btn = document.getElementById("posterCheckRepliesCta");
  btn.disabled = true; btn.textContent = "Checking...";
  try {
    const d = await (await fetch("/api/check-replies", { method: "POST", body: "{}" })).json();
    await fetchState();
    showToast(`${d.count || 0} company reply alert(s) found.`);
  } finally { btn.disabled = false; btn.textContent = "Check Company Replies"; }
};

// Hover Tooltip Popup (top-level IIFE)
(function () {
  const tipMap = [
    { match: "App Features", title: "App Features", desc: "Opens the complete button & feature reference table." },
    { match: "Privacy Policy", title: "Privacy Policy", desc: "Opens /privacy explaining local data handling and external portals." },
    { match: "Explore Job Portals", title: "Top 10 Job Portals", desc: "Scrolls to the Custom Scraper & Top 10 Job Portals panel." },
    { match: "Check ATS on First Job", title: "Quick ATS Check", desc: "Highlights the first job row and runs the ATS Skills/Requirements Gap Check." },
    { match: "Open My Tracker", title: "Excel Application Tracker", desc: "Updates and opens applied_jobs_tracker.xlsx in Excel." },
    { match: "Set Up Auto-Fill", title: "1-Click Auto-Fill Setup", desc: "Opens the Auto-Fill Bookmarklet setup & active profile preview." },
    { match: "Choose a Job & Prepare", title: "Job Preparation", desc: "Scrolls to the job table for JD, Mock Test, and Interview Prep actions." },
    { match: "Calendar Page", title: "Interview Calendar", desc: "Opens /calendar to save interview reminders & launch Google Calendar." },
    { match: "Check Company Replies", title: "Inbox Reply Scanner", desc: "Scans Gmail IMAP headers for replies matching tracked companies/roles." },
    { match: "User Profile & Resume Data Entry", title: "Profile & Resumes", desc: "Opens profile editor, multi-resume upload/removal & auto-extract." },
    { match: "Complete Reset", title: "Complete Reset", desc: "Clears browser storage, profile, uploaded resumes, and logs for a fresh start." },
    { match: "Scrape & Score", title: "Custom Site Scraper", desc: "Scrapes open roles from the pasted URL, adds to top, and highlights them." },
    { match: "Fetch All 10 Boards", title: "Bulk 10-Board Fetch", desc: "Runs parallel fetching across all 10 built-in job boards." },
    { match: "Fetch Selected Sites", title: "Selective Fetch", desc: "Replaces the list with jobs only from the ticked portals above." },
    { match: "Stop Fetch", title: "Stop Active Fetch", desc: "Cancels remaining board fetches and displays only jobs fetched so far." },
    { match: "ATS:", title: "ATS Slider (0–100%)", desc: "Filters jobs by minimum ATS score and rescales ATS bars from 0% to 100%." },
    { match: "Reset Filters", title: "Reset Filters", desc: "Clears search, region, ATS slider, applied, and reply filters back to defaults." },
  ];

  const tipEl = document.createElement("div");
  tipEl.className = "jh-tooltip";
  document.body.appendChild(tipEl);

  function findTip(el) {
    const target = el.closest("button, a, select, label, [role='button'], .btn, .ats-slider-wrap");
    if (!target) return null;
    const text = (target.innerText || target.textContent || "").trim();
    if (!text) return null;
    return tipMap.find(item => text.toLowerCase().includes(item.match.toLowerCase())) || null;
  }

  function positionTip(e) {
    const pad = 14;
    const rect = tipEl.getBoundingClientRect();
    let x = e.clientX + pad;
    let y = e.clientY + pad;
    if (x + rect.width > window.innerWidth - 10) x = e.clientX - rect.width - pad;
    if (y + rect.height > window.innerHeight - 10) y = e.clientY - rect.height - pad;
    tipEl.style.left = Math.max(8, x) + "px";
    tipEl.style.top = Math.max(8, y) + "px";
  }

  document.addEventListener("mouseover", (e) => {
    const tip = findTip(e.target);
    if (!tip) return;
    tipEl.innerHTML = `<div class="jh-tooltip-title">${esc(tip.title)}</div><div>${esc(tip.desc)}</div>`;
    tipEl.classList.add("visible");
    positionTip(e);
  });

  document.addEventListener("mousemove", (e) => {
    if (tipEl.classList.contains("visible")) positionTip(e);
  });

  document.addEventListener("mouseout", (e) => {
    if (e.target.closest("button, a, select, label, [role='button'], .btn, .ats-slider-wrap")) {
      tipEl.classList.remove("visible");
    }
  });
})();

document.getElementById("bookmarkletLink").onclick = e => {
  e.preventDefault();
  document.getElementById("modalBookmarkletDragBtn").href = buildBookmarkletUri(state.user_config || {});
  const c = state.user_config || {};
  document.getElementById("autofillPreviewBox").textContent = `Name: ${c.name || ""}\nEmail: ${c.email || ""}\nPhone: ${c.phone || ""}\nURL: ${c.linkedin || ""}\nLocation: ${c.full_location || ""}`;
  document.getElementById("autofillSetupModal").classList.add("open");
};
document.getElementById("copyBookmarkletCodeBtn").onclick = async () => { await copyTextSafe(buildBookmarkletUri(state.user_config || {})); showToast("Copied Auto-Fill script!"); };
document.getElementById("editProfileFromAutofillBtn").onclick = () => { document.getElementById("autofillSetupModal").classList.remove("open"); populateProfileModalInputs(); document.getElementById("profileModal").classList.add("open"); };
document.getElementById("fetchAll10Btn").onclick = async () => { await fetch("/api/fetch-all-10", { method: "POST", body: "{}" }); startProgressPolling(); };
document.getElementById("stopFetchBtn").onclick = async () => {
  const d = await (await fetch("/api/stop-fetch", { method: "POST", body: "{}" })).json();
  stopProgressPolling();
  autoRevealedAfterStop = true;
  await fetchState();
  ensureFetchedJobsAreVisible();
  renderAll();
  showToast(`Stopped fetch — showing ${d.jobs_kept ?? (state.jobs || []).length} fetched role(s).`);
};
document.getElementById("fetchSelectedPortalsBtn").onclick = async () => {
  const urls = Array.from(selectedPortals);
  if (!urls.length) {
    alert("Please tick at least one portal.");
    return showToast("Please tick at least one portal.");
  }
  showToast(`Fetching marked portal(s) only (${urls.length})...`);
  const d = await (await fetch("/api/fetch-selected-portals", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ urls }) })).json();
  await fetchState();
  ensureFetchedJobsAreVisible();
  renderAll();
  showToast(`Fetched ${d.jobs_found || 0} role(s) from marked site(s).`);
};
document.getElementById("addSiteBtn").onclick = async () => {
  const url = document.getElementById("customSiteUrl").value.trim();
  if (!url) return showToast("Paste a URL first.");
  const d = await (await fetch("/api/custom-sites", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ url }) })).json();
  if (!d.ok) return showToast(d.error || "Scrape failed.");
  document.getElementById("customSiteUrl").value = "";
  await fetchState();
  ensureFetchedJobsAreVisible();
  renderAll();
  showToast(`Added & highlighted ${d.jobs_found || 0} role(s) from custom URL.`);
};
document.getElementById("selectAllPortals").onchange = e => {
  selectedPortals.clear();
  if (e.target.checked) (state.curated_portals || []).forEach(p => selectedPortals.add(p.url));
  renderAll();
};
document.getElementById("portalLinks").onchange = e => {
  const cb = e.target.closest(".portal-cb");
  if (cb) { cb.checked ? selectedPortals.add(cb.value) : selectedPortals.delete(cb.value); }
};
document.getElementById("siteChips").onclick = async e => {
  const b = e.target.closest("button[data-remove-site]");
  if (!b) return;
  await fetch("/api/custom-sites", { method: "DELETE", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ url: b.dataset.removeSite }) });
  await fetchState();
};
document.getElementById("saveConfigBtn").onclick = async () => {
  await fetch("/api/save-config", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({
    name: document.getElementById("cfgName").value.trim(), email: document.getElementById("cfgEmail").value.trim(),
    phone: document.getElementById("cfgPhone").value.trim(), linkedin: document.getElementById("cfgLinkedin").value.trim(),
    full_location: document.getElementById("cfgLocation").value.trim(), resumes_dir: document.getElementById("cfgResumesDir").value.trim(),
  })});
  document.getElementById("profileModal").classList.remove("open");
  await fetchState();
  showToast("Profile saved!");
};
document.getElementById("completeResetBtn").onclick = async () => {
  if (!confirm("Clear browser storage, profile, resumes, and logs?")) return;
  localStorage.clear();
  await fetch("/api/wipe-test-data", { method: "POST", body: "{}" });
  window.location.reload();
};
document.getElementById("wipeTestDataBtn").onclick = async () => { await fetch("/api/wipe-test-data", { method: "POST", body: "{}" }); await fetchState(); showToast("Test data wiped."); };
document.getElementById("pickResumeFilesBtn").onclick = () => document.getElementById("directResumeFilesInput").click();
document.getElementById("pickResumeFolderBtn").onclick = () => document.getElementById("directResumeFolderInput").click();
async function uploadFiles(list) {
  const files = Array.from(list || []);
  if (!files.length) return;
  const payload = [];
  for (const f of files) {
    const b64 = await new Promise(res => { const r = new FileReader(); r.onload = () => res(String(r.result).split(",")[1] || ""); r.readAsDataURL(f); });
    payload.push({ name: f.name, content_b64: b64 });
  }
  await fetch("/api/upload-resumes", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ files: payload }) });
  await fetchState();
  showToast(`Uploaded ${payload.length} resume(s).`);
}
document.getElementById("directResumeFilesInput").onchange = e => uploadFiles(e.target.files);
document.getElementById("directResumeFolderInput").onchange = e => uploadFiles(e.target.files);
document.getElementById("modalResumeChips").onclick = async e => {
  const b = e.target.closest("button[data-remove-resume]");
  if (!b) return;
  await fetch("/api/remove-resume", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ filename: b.dataset.removeResume }) });
  await fetchState();
};
document.getElementById("autoFillProfileFromResumeBtn").onclick = async () => {
  const d = await (await fetch("/api/extract-profile-from-resume", { method: "POST", body: "{}" })).json();
  if (d.ok && d.extracted) {
    const ex = d.extracted;
    if (ex.name) document.getElementById("cfgName").value = ex.name;
    if (ex.email) document.getElementById("cfgEmail").value = ex.email;
    if (ex.phone) document.getElementById("cfgPhone").value = ex.phone;
    if (ex.linkedin) document.getElementById("cfgLinkedin").value = ex.linkedin;
    if (ex.full_location) document.getElementById("cfgLocation").value = ex.full_location;
    showToast("Filled from resume!");
  }
};
["searchInput", "regionFilter", "atsMinSlider", "unappliedOnlyToggle", "appliedOnlyToggle", "replyReceivedToggle"].forEach(id => {
  document.getElementById(id).addEventListener("input", renderAll);
  document.getElementById(id).addEventListener("change", renderAll);
});
document.getElementById("resetFiltersBtn").onclick = () => {
  document.getElementById("searchInput").value = "";
  document.getElementById("regionFilter").value = "all";
  document.getElementById("atsMinSlider").value = "0";
  document.getElementById("atsMinValue").textContent = "0%+";
  document.getElementById("unappliedOnlyToggle").checked = true;
  document.getElementById("appliedOnlyToggle").checked = false;
  document.getElementById("replyReceivedToggle").checked = false;
  renderAll();
};
document.getElementById("jobsBody").addEventListener("change", async e => {
  const sel = e.target.closest('select[data-action="select-resume"]');
  if (!sel) return;
  const d = await (await fetch("/api/select-resume", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: sel.dataset.id, resume_file: sel.value }) })).json();
  if (d.ok && d.job) {
    const gapRes = await fetch("/api/ats-check", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: sel.dataset.id, resume_file: sel.value }),
    });
    const gapData = await gapRes.json();
    if (gapData && gapData.ok) {
      d.job.resumeComparison = d.job.resumeComparison || {};
      d.job.resumeComparison[sel.value] = {
        ...(d.job.resumeComparison[sel.value] || {}),
        resume_file: sel.value,
        score: d.job.score,
        missing_count: gapData.missing_skills_count,
        missing_skills: gapData.missing_skills || [],
        present_skills: gapData.present_skills || [],
        jd_skills: gapData.jd_skills || [],
      };
      d.job.missingSkillsCount = gapData.missing_skills_count;
    }
    const idx = state.jobs.findIndex(j => j.id === sel.dataset.id);
    if (idx !== -1) state.jobs[idx] = d.job;
    renderAll();
    showToast(`ATS updated to ${Number(d.job.score).toFixed(1)}%`);
  }
});
document.getElementById("jobsBody").addEventListener("click", async e => {
  const btn = e.target.closest("button[data-action]");
  if (!btn) return;
  const action = btn.dataset.action;
  const job = state.jobs.find(j => j.id === btn.dataset.id);
  if (action === "return-top") return window.scrollTo({ top: 0, behavior: "smooth" });
  if (action === "open-profile-upload") { populateProfileModalInputs(); return document.getElementById("profileModal").classList.add("open"); }
  if (!job) return;
  if (action === "close-jd-row") {
    state.jobs = state.jobs.filter(j => j.id !== job.id); renderAll();
    await fetch("/api/dismiss-job", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id }) });
  } else if (action === "calendar") {
    if (isProPreviewMode()) return openProPreviewModal("Calendar Page", job);
    window.open(`/calendar?title=${encodeURIComponent("Interview: " + job.title + " ? " + job.company)}`, "_blank", "noopener");
  } else if (action === "ats-check") {
    if (isProPreviewMode()) return openProPreviewModal("ATS Check", job);
    const d = await (await fetch("/api/ats-check", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id, resume_file: job.resumeFile || "" }) })).json();
    if (d.ok) openInfoModal(`ATS Check — ${d.role}`, `Resume: ${d.resume_file}\nATS Score: ${Number(d.ats_score).toFixed(1)}%\n\nMissing Skills (${d.missing_skills_count}):\n• ${(d.missing_skills || []).join("\n• ") || "None"}\n\nMatched Skills:\n• ${(d.present_skills || []).join(", ") || "None"}`);
  } else if (action === "upgrade-resume") {
    if (isProPreviewMode()) return openProPreviewModal("Upgrade Resume", job);
    const d = await (await fetch("/api/suggest-resume-upgrade", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id, resume_file: job.resumeFile || "" }) })).json();
    if (d.ok) openInfoModal(`Resume Upgrade Suggestions — ${d.role}`, `Resume: ${d.resume_file}\nCurrent ATS: ${Number(d.ats_score).toFixed(1)}%\n\n${d.suggestions}`);
  } else if (action === "apply") {
    await fetch("/api/mark-seen", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id }) });
    await copyTextSafe(job.coverNote || "");
    if (/^https?:\/\//i.test(job.applyUrl || "")) window.open(job.applyUrl, "_blank", "noopener");
    await fetchState();
    showToast(job.applied ? "Opened job link & cover note copied!" : "Marked as Seen — click 'Confirm Applied' after submitting on the site.");
  } else if (action === "confirm-applied") {
    if (!confirm(`Did you physically submit your application for "${job.title}" at ${job.company} on their site?`)) return;
    await fetch("/api/apply", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id, applied: true, resume_file: job.resumeFile || "" }) });
    await fetchState();
    showToast("Applied ✓ — moved to top of Excel tracker!");
  } else if (action === "unapply") {
    await fetch("/api/apply", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id, applied: false, resume_file: job.resumeFile || "" }) });
    await fetchState();
    showToast("Removed Applied status (kept as Seen).");
  } else if (action === "note") {
    await copyTextSafe(job.coverNote || "");
    openInfoModal(`Cover Note — ${job.title}`, job.coverNote || "");
  } else if (action === "reply-email") {
    if (isProPreviewMode()) return openProPreviewModal("Company Reply", job);
    const a = getMatchingReplyAlert(job);
    if (a) {
      openInfoModal(`Company Reply — ${job.company}`, `Company Reply: Yes (Recd)\nFrom: ${a.from}\nSubject: ${a.subject}\nDate: ${a.date}`, buildMailtoReply(a));
    } else {
      openInfoModal(`Company Reply — ${job.company}`, `Company Reply: No\nNo reply email detected yet from ${job.company}.`);
    }
  } else if (action === "jd") {
    const d = await (await fetch("/api/jd-bullets", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id }) })).json();
    openInfoModal(`JD Highlights — ${job.title}`, d.bullets || "");
  } else if (action === "mock_test") {
    if (window.__JH_PRO_UNLOCKED__ || document.documentElement.dataset.proUnlocked === "1") {
      window.open(`/prep?id=${encodeURIComponent(job.id)}&mode=mock_test&stage=1`, "_blank", "noopener");
      return;
    }
    if (isProPreviewMode()) return openProPreviewModal("Test", job);
    window.open(`/prep?id=${encodeURIComponent(job.id)}&mode=mock_test&stage=1`, "_blank", "noopener");
  } else if (action === "interview") {
    if (isProPreviewMode()) return openProPreviewModal("Interview Prep", job);
    const d = await (await fetch("/api/job-prep", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ id: job.id, mode: "interview", stage: 1 }) })).json();
    openInfoModal(`Interview Prep — ${job.title}`, d.content || "");
  } else if (action === "autofill-prompt") {
    const c = state.user_config || {};
    const txt = `Site: ${job.siteDomain}\nName: ${c.name || ""}\nEmail: ${c.email || ""}\nPhone: ${c.phone || ""}\nLocation: ${c.full_location || ""}\n\n${job.coverNote || ""}`;
    await copyTextSafe(txt);
    openInfoModal(`Auto-Fill Ready — ${job.company}`, txt);
  }
});

fetchState();
</script>
</body>
</html>
"""


# ==========================================
# 10. WEB SERVER & LAUNCHER
# ==========================================
def get_lan_ip() -> str:
    s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
    try:
        s.connect(("8.8.8.8", 80))
        return s.getsockname()[0]
    except Exception:
        return "127.0.0.1"
    finally:
        s.close()


def _extract_profile_fields_from_resume_text(text: str) -> dict:
    raw = text or ""
    out = {"name": "", "email": "", "phone": "", "linkedin": "", "full_location": ""}
    if m := re.search(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}", raw): out["email"] = m.group(0).strip()
    if m := re.search(r"(?:\+?\d{1,3}[\s\-]?)?(?:\(?\d{2,5}\)?[\s\-]?)?\d{4,5}[\s\-]?\d{4,6}", raw):
        cand = re.sub(r"\s+", " ", m.group(0)).strip()
        if len(re.sub(r"\D", "", cand)) >= 10: out["phone"] = cand
    if m := re.search(r"https?://(?:www\.)?(?:linkedin\.com/in/[A-Za-z0-9_\-%/]+|github\.com/[A-Za-z0-9_\-%/]+|[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/?[A-Za-z0-9_\-%/]*)", raw, flags=re.I):
        out["linkedin"] = m.group(0).strip().rstrip(".,)")
    if m := re.search(r"\b(Hyderabad|Bengaluru|Bangalore|Mumbai|Pune|Chennai|Delhi|NCR|Gurugram|Gurgaon|Noida|Kolkata|Remote|India)\b", raw, flags=re.I):
        out["full_location"] = m.group(0).strip()
    for line in re.split(r"[\r\n]+", raw[:600]):
        s = re.sub(r"\s+", " ", line).strip()
        if s and "@" not in s and "http" not in s.lower() and not re.search(r"\d{5,}", s) and re.fullmatch(r"[A-Z][a-zA-Z\.\'\-]{1,25}(?:\s+[A-Z][a-zA-Z\.\'\-]{1,25}){1,3}", s):
            out["name"] = s; break
    return out


class JobHunterHandler(BaseHTTPRequestHandler):
    def log_message(self, format, *args): pass

    def _send_json(self, payload: dict, status: int = 200) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_html(self, html_str: str, status: int = 200) -> None:
        body = html_str.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _read_json_body(self) -> dict:
        length = int(self.headers.get("Content-Length", 0))
        return json.loads(self.rfile.read(length).decode("utf-8", errors="replace")) if length > 0 else {}

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        if path == "/.well-known/assetlinks.json":
            body = resolve_assetlinks_bytes()
            self.send_response(200); self.send_header("Content-Type", "application/json"); self.send_header("Content-Length", str(len(body))); self.end_headers(); self.wfile.write(body); return
        if path == "/manifest.json":
            body = load_manifest_bytes()
            self.send_response(200); self.send_header("Content-Type", "application/manifest+json"); self.send_header("Content-Length", str(len(body))); self.end_headers(); self.wfile.write(body); return
        if path == "/offline.html":
            body = load_offline_bytes()
            self.send_response(200); self.send_header("Content-Type", "text/html; charset=utf-8"); self.send_header("Content-Length", str(len(body))); self.end_headers(); self.wfile.write(body); return
        if path == "/privacy": return self._send_html(PRIVACY_HTML)
        if path == "/api/pro/status":
            return self._send_json({"ok": True, "unlocked": _request_has_pro_pass(self)})
        if path == "/calendar":
            if is_pro_preview_only(self):
                return self._send_html(build_pro_preview_html("Interview & Follow-Up Calendar", "Save interview reminders, track follow-up dates, and launch them directly in Google Calendar."))
            return self._send_html(CALENDAR_HTML)
        if path == "/prep":
            qs = parse_qs(parsed.query)
            job_id = (qs.get("id") or [""])[0]
            mode = (qs.get("mode") or ["interview"])[0]
            stage_num = int((qs.get("stage") or ["1"])[0]) if str((qs.get("stage") or ["1"])[0]).isdigit() else 1
            with STATE_LOCK:
                job = next((j for j in APP_STATE["jobs"] if j.get("id") == job_id), APP_STATE["jobs"][0] if APP_STATE["jobs"] else None)
                cfg_snap = dict(USER_CONFIG_INTERNAL)
            if is_pro_preview_only(self):
                label = "Interactive Mock Test" if mode == "mock_test" else "AI Interview Prep"
                return self._send_html(build_pro_preview_html(label, "Preview mode shows this Pro feature overview. Upgrade to unlock all 4 difficulty stages, full Q&A, and tailored STAR answers."))
            return self._send_html(render_prep_page_html(job, mode, cfg_snap, stage=stage_num)) if job else self._send_html("<h2>No job available yet.</h2>", status=404)
        if path.startswith("/resume/"):
            clean_name = os.path.basename(urllib.parse.unquote(path[len("/resume/"):]))
            with STATE_LOCK: res_dir = USER_CONFIG_INTERNAL.get("resumes_dir", "")
            full_path = resolve_resume_path(clean_name, res_dir)
            if full_path and os.path.isfile(full_path):
                ctype, _ = mimetypes.guess_type(full_path)
                with open(full_path, "rb") as f: data = f.read()
                self.send_response(200); self.send_header("Content-Type", ctype or "application/octet-stream"); self.send_header("Content-Disposition", f'inline; filename="{clean_name}"'); self.send_header("Content-Length", str(len(data))); self.end_headers(); self.wfile.write(data); return
            self.send_response(404); self.end_headers(); return
        if path in ("/icon-192.png", "/icon-512.png", "/poster_match.png", "/poster_discover.png", "/poster_prepare.png"):
            fname = path.lstrip("/")
            for candidate in (os.path.join(APP_DIR, fname), os.path.join(DATA_DIR, fname), os.path.join(APP_DIR, "icon-192.png")):
                if os.path.isfile(candidate):
                    with open(candidate, "rb") as f: data = f.read()
                    self.send_response(200); self.send_header("Content-Type", "image/png"); self.send_header("Content-Length", str(len(data))); self.end_headers(); self.wfile.write(data); return
            self.send_response(404); self.end_headers(); return
        if path == "/api/state":
            with STATE_LOCK:
                payload = {
                    "user_config": dict(USER_CONFIG_INTERNAL),
                    "available_resumes": list_user_resumes(USER_CONFIG_INTERNAL.get("resumes_dir", "")),
                    "filed_sites": dict(APP_STATE["filed_sites"]), "custom_sites": list(APP_STATE["custom_sites"]),
                    "curated_portals": list(APP_STATE["curated_portals"]),
                    "pro_preview_only": is_pro_preview_only(self),
                    "pro_contact_email": PRO_CONTACT_EMAIL,
                    "jobs": list(APP_STATE["jobs"]),
                    "email_alerts": list(APP_STATE["email_alerts"]), "fetching_boards": APP_STATE["fetching_boards"],
                    "fetch_stopped": APP_STATE["fetch_stopped"], "fetch_progress": APP_STATE["fetch_progress"],
                    "fetch_done": APP_STATE["fetch_done"], "fetch_total": APP_STATE["fetch_total"],
                    "fetch_current": APP_STATE["fetch_current"],
                }
           if path == "/api/open-excel":
            xlsx_bytes = None
            for cand in (
                os.path.join(DATA_DIR, "applied_jobs_tracker.xlsx"),
                os.path.join(APP_DIR, "applied_jobs_tracker.xlsx"),
            ):
                if os.path.isfile(cand):
                    xlsx_bytes = Path(cand).read_bytes()
                    break
            if xlsx_bytes is None:
                try:
                    schedule_excel_update()
                except Exception:
                    pass
                for cand in (
                    os.path.join(DATA_DIR, "applied_jobs_tracker.xlsx"),
                    os.path.join(APP_DIR, "applied_jobs_tracker.xlsx"),
                ):
                    if os.path.isfile(cand):
                        xlsx_bytes = Path(cand).read_bytes()
                        break
            if xlsx_bytes is None:
                try:
                    import io, openpyxl
                    wb = openpyxl.Workbook()
                    ws = wb.active
                    ws.title = "Applied Jobs"
                    ws.append(["Role", "Company", "Platform", "ATS Score", "Status"])
                    buf = io.BytesIO()
                    wb.save(buf)
                    xlsx_bytes = buf.getvalue()
                except Exception:
                    return self._send_json({"ok": False, "error": "Tracker workbook not generated yet."}, status=404)
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            self.send_header("Content-Disposition", 'attachment; filename="applied_jobs_tracker.xlsx"')
            self.send_header("Content-Length", str(len(xlsx_bytes)))
            self.end_headers()
            try:
                self.wfile.write(xlsx_bytes)
            except (BrokenPipeError, ConnectionResetError):
                return
            return
        port = self.server.server_address[1]
        self._send_html(DASHBOARD_HTML.replace("__MOBILE_URL__", html.escape(f"http://{get_lan_ip()}:{port}")))

    def do_POST(self) -> None:
        path = urlparse(self.path).path
        try: data = self._read_json_body()
        except Exception: data = {}
        if path == "/api/fetch-all-10":
            threading.Thread(target=fetch_all_10_boards_worker, daemon=True).start()
            return self._send_json({"ok": True})
        if path == "/api/stop-fetch":
            FETCH_CANCEL_EVENT.set()
            with STATE_LOCK:
                APP_STATE["fetching_boards"] = False
                APP_STATE["fetch_stopped"] = True
                kept = len(APP_STATE["jobs"])
                APP_STATE["fetch_current"] = f"Stopped — showing {kept} fetched role(s)"
            return self._send_json({"ok": True, "stopped": True, "jobs_kept": kept})
        if path == "/api/save-config":
            RESUME_TEXT_CACHE.clear()
            with STATE_LOCK:
                saved = save_user_config({**USER_CONFIG_INTERNAL, **{k: data[k] for k in DEFAULT_USER_CONFIG if k in data}})
                USER_CONFIG_INTERNAL.clear(); USER_CONFIG_INTERNAL.update(saved); APP_STATE["user_config"] = dict(saved)
                refresh_job_resumes_and_notes_locked()
            schedule_excel_update()
            return self._send_json({"ok": True, "user_config": saved})
        if path == "/api/wipe-test-data":
            with STATE_LOCK:
                clean_cfg = wipe_all_testing_credentials_and_files()
                USER_CONFIG_INTERNAL.clear(); USER_CONFIG_INTERNAL.update(clean_cfg)
                APP_STATE["user_config"] = dict(clean_cfg); APP_STATE["available_resumes"] = []
                APP_STATE["filed_sites"] = {}; APP_STATE["custom_sites"] = []; APP_STATE["email_alerts"] = []; APP_STATE["jobs"] = []
            return self._send_json({"ok": True})
        if path == "/api/extract-profile-from-resume":
            with STATE_LOCK:
                res_dir = USER_CONFIG_INTERNAL.get("resumes_dir", "")
                files = list_user_resumes(res_dir)
                if not files: return self._send_json({"ok": False, "error": "No resumes uploaded."}, status=400)
                excerpt = read_resume_excerpt(files[0], res_dir, max_chars=4000)
            return self._send_json({"ok": True, "resume_file": files[0], "extracted": _extract_profile_fields_from_resume_text(excerpt)})
        if path == "/api/upload-resumes":
            RESUME_TEXT_CACHE.clear()
            with STATE_LOCK:
                target_dir = USER_CONFIG_INTERNAL.get("resumes_dir") or DEFAULT_RESUMES_DIR
                os.makedirs(target_dir, exist_ok=True); os.makedirs(DEFAULT_RESUMES_DIR, exist_ok=True)
                for item in (data.get("files") or []):
                    raw_name = os.path.basename((item.get("name") or "").strip())
                    b64 = item.get("content_b64") or ""
                    if raw_name and b64 and raw_name.lower().endswith((".pdf", ".doc", ".docx", ".txt")):
                        fb = base64.b64decode(b64)
                        with open(os.path.join(target_dir, raw_name), "wb") as f: f.write(fb)
                        if target_dir != DEFAULT_RESUMES_DIR:
                            with open(os.path.join(DEFAULT_RESUMES_DIR, raw_name), "wb") as f: f.write(fb)
                refresh_job_resumes_and_notes_locked()
            schedule_excel_update()
            return self._send_json({"ok": True})
        if path == "/api/remove-resume":
            fname = os.path.basename((data.get("filename") or "").strip())
            with STATE_LOCK:
                removed = remove_resume_file(fname, USER_CONFIG_INTERNAL.get("resumes_dir", ""))
                refresh_job_resumes_and_notes_locked()
            schedule_excel_update()
            return self._send_json({"ok": removed})
        if path == "/api/select-resume":
            with STATE_LOCK:
                job = next((j for j in APP_STATE["jobs"] if j["id"] == data.get("id")), None)
                if not job: return self._send_json({"ok": False}, status=404)
                sync_job_selected_resume_locked(job, data.get("resume_file", ""), USER_CONFIG_INTERNAL)
                updated_job = dict(job)
            schedule_excel_update()
            return self._send_json({"ok": True, "job": updated_job})
        if path == "/api/dismiss-job":
            with STATE_LOCK: APP_STATE["jobs"] = [j for j in APP_STATE["jobs"] if j["id"] != data.get("id")]
            schedule_excel_update()
            return self._send_json({"ok": True})
        if path == "/api/mark-seen":
            with STATE_LOCK:
                target = next((j for j in APP_STATE["jobs"] if j["id"] == data.get("id")), None)
                if not target: return self._send_json({"ok": False}, status=404)
                if not target.get("applied"):
                    target["seen"] = True
                    target["seenAt"] = target.get("seenAt") or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                save_applied_history_from_jobs(APP_STATE["jobs"])
            schedule_excel_update()
            return self._send_json({"ok": True})
        if path == "/api/apply":
            with STATE_LOCK:
                target = next((j for j in APP_STATE["jobs"] if j["id"] == data.get("id")), None)
                if not target: return self._send_json({"ok": False}, status=404)
                flag = bool(data.get("applied", True))
                target["applied"] = flag
                target["seen"] = True
                target["seenAt"] = target.get("seenAt") or datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                target["appliedAt"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S") if flag else ""
                if flag: APP_STATE["filed_sites"] = record_filed_site(target, USER_CONFIG_INTERNAL)
                sync_filed_flags_locked()
                save_applied_history_from_jobs(APP_STATE["jobs"])
            schedule_excel_update()
            return self._send_json({"ok": True})
        if path == "/api/open-excel":
            with STATE_LOCK: excel_path = update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL.get("resumes_dir", ""))
            open_and_relocate_excel_window(excel_path)
            return self._send_json({"ok": True})
        if path == "/api/jd-bullets":
            with STATE_LOCK: target = next((j for j in APP_STATE["jobs"] if j["id"] == data.get("id")), None)
            if not target: return self._send_json({"ok": False}, status=404)
            return self._send_json({"ok": True, "bullets": summarize_jd_bullets(target.get("description", ""), target.get("matchedSkills"))})
        if path == "/api/ats-check":
            with STATE_LOCK:
                target = next((j for j in APP_STATE["jobs"] if j["id"] == data.get("id")), None)
                cfg_snap = dict(USER_CONFIG_INTERNAL)
            if not target: return self._send_json({"ok": False}, status=404)
            return self._send_json({"ok": True, **run_ats_gap_check(target, cfg_snap, resume_override=data.get("resume_file"))})
        if path == "/api/suggest-resume-upgrade":
            with STATE_LOCK:
                job = next((j for j in APP_STATE["jobs"] if j.get("id") == data.get("id")), None)
                cfg = dict(USER_CONFIG_INTERNAL)
            if not job: return self._send_json({"ok": False}, status=404)
            gap = run_ats_gap_check(job, cfg, resume_override=data.get("resume_file"))
            bullets = [f'• Add phrase: "Hands-on experience with {s} to improve KPI accuracy and workflow delivery."' for s in (gap.get("missing_skills") or [])[:8]]
            if not bullets: bullets.append("• Strong ATS match already! Quantify 2–3 key outcomes with numbers (%, time saved, SLA).")
            gm = gap.get("grounded_match") or {}
            if gm.get("requirements"):
                bullets.append("")
                bullets.append(f"Grounded Evidence Check — {gm.get('overall_grounded_score', 0)}% (Matched: {gm.get('matched_count', 0)}, Partial: {gm.get('partial_count', 0)}, Missing: {gm.get('missing_count', 0)})")
                for r in gm["requirements"]:
                    ev = ", ".join(e.get("card_id", "") for e in (r.get("evidence") or [])) or "no evidence"
                    bullets.append(f"• [{r.get('status', '').upper()}] {r.get('req_id', '')}: {r.get('requirement_text', '')} ({ev})")
            return self._send_json({"ok": True, "role": job.get("title", ""), "resume_file": gap.get("resume_file", ""), "ats_score": gap.get("ats_score", 0), "suggestions": "\n".join(bullets), "grounded_match": gm or None})
        if path == "/api/job-prep":
            with STATE_LOCK:
                target = next((j for j in APP_STATE["jobs"] if j["id"] == data.get("id")), None)
                cfg_snap = dict(USER_CONFIG_INTERNAL)
            if not target: return self._send_json({"ok": False}, status=404)
            if is_pro_preview_only(self):
                preview = "PRO PREVIEW ? Interview Prep\n\nUpgrade to JobHunter AI Pro to unlock full tailored STAR answers, all 4 difficulty stages, and study links.\n\nSample Question:\n? Tell me about your background and how it maps to " + target.get("title", "this role") + "."
                return self._send_json({"ok": True, "pro_preview": True, "content": preview})
            return self._send_json({"ok": True, "content": build_job_prep_content(target, data.get("mode", "interview"), cfg_snap, stage=int(data.get("stage", 1)))})
        if path == "/api/check-replies":
            if is_pro_preview_only(self):
                return self._send_json({"ok": True, "pro_preview": True, "count": 0, "alerts": [], "message": "Pro Preview: Live Gmail company reply scanning is a Pro feature."})
            with STATE_LOCK: jobs_snap, cfg_snap = list(APP_STATE["jobs"]), dict(USER_CONFIG_INTERNAL)
            alerts = check_company_email_replies(jobs_snap, cfg_snap)
            with STATE_LOCK: APP_STATE["email_alerts"] = alerts
            return self._send_json({"ok": True, "count": len(alerts), "alerts": alerts})
        if path == "/api/fetch-selected-portals":
            raw_urls = [u for u in (data.get("urls") or [])[:10] if _is_safe_http_url(u)]
            if not raw_urls:
                return self._send_json({"ok": False, "error": "Please tick at least one portal."}, status=400)
            with STATE_LOCK: cfg_snap = dict(USER_CONFIG_INTERNAL)
            found, seen_ids = [], set()
            for u in raw_urls:
                try:
                    for item in ai_scrape_custom_url(u, cfg_snap, newly_scraped=False):
                        if item["id"] not in seen_ids:
                            seen_ids.add(item["id"])
                            found.append(item)
                except Exception as exc:
                    print(f"[fetch-selected] {u}: {exc}", file=sys.stderr)
            with STATE_LOCK:
                # Fetch Selected Sites replaces the active list with only the marked portal(s)
                APP_STATE["jobs"] = found
                APP_STATE["fetch_stopped"] = False
                APP_STATE["fetch_current"] = f"Fetched {len(found)} role(s) from selected site(s)"
                sync_filed_flags_locked()
            schedule_excel_update()
            return self._send_json({"ok": True, "jobs_found": len(found)})
        if path == "/api/custom-sites":
            url = (data.get("url") or "").strip()
            if url and not re.match(r"^https?://", url, flags=re.I): url = "https://" + url
            if not _is_safe_http_url(url):
                return self._send_json({"ok": False, "error": "Invalid or blocked URL."}, status=400)
            with STATE_LOCK: cfg_snap = dict(USER_CONFIG_INTERNAL)
            try:
                found = ai_scrape_custom_url(url, cfg_snap, newly_scraped=True)
                with STATE_LOCK:
                    for old in APP_STATE["jobs"]:
                        old["newlyScraped"] = False
                    seen = {j["id"] for j in APP_STATE["jobs"]}
                    new_items = [x for x in found if x["id"] not in seen]
                    APP_STATE["jobs"] = new_items + APP_STATE["jobs"]
                    sites = [s for s in APP_STATE["custom_sites"] if s["url"] != url]
                    sites.append({"url": url, "jobs_found": len(found)})
                    APP_STATE["custom_sites"] = sites; save_custom_sites(sites); sync_filed_flags_locked()
                schedule_excel_update()
                return self._send_json({"ok": True, "jobs_found": len(found)})
            except Exception as exc:
                return self._send_json({"ok": False, "error": str(exc)}, status=500)
        if path == "/api/pro/unlock":
            code = str((data or {}).get("code", "")).strip()
            passes = _load_pro_passes()
            meta = passes.get(code)
            now_ts = int(_time.time())
            valid = (
                isinstance(meta, dict)
                and not meta.get("revoked")
                and int(meta.get("expires_at", 0) or 0) > now_ts
            )
            if not valid:
                return self._send_json({"ok": False, "error": "Invalid, expired, or revoked code."}, status=403)
            exp_ts = int(meta.get("expires_at", now_ts + 30 * 86400))
            signed = _sign_pass(code, exp_ts)
            max_age = max(60, exp_ts - now_ts)
            cookie_hdr = f"{PRO_COOKIE_NAME}={signed}; Path=/; Max-Age={max_age}; HttpOnly; SameSite=Lax; Secure"
            self.send_response(200)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Set-Cookie", cookie_hdr)
            payload = _json.dumps({"ok": True, "expires_at": exp_ts}).encode("utf-8")
            self.send_header("Content-Length", str(len(payload)))
            self.end_headers()
            self.wfile.write(payload)
            return
        self._send_json({"ok": False, "error": "Unknown endpoint"}, status=404)

    def do_DELETE(self) -> None:
        if urlparse(self.path).path == "/api/custom-sites":
            try: data = self._read_json_body()
            except Exception: data = {}
            url = (data.get("url") or "").strip()
            with STATE_LOCK:
                APP_STATE["custom_sites"] = [s for s in APP_STATE["custom_sites"] if s["url"] != url]
                save_custom_sites(APP_STATE["custom_sites"])
                APP_STATE["jobs"] = [j for j in APP_STATE["jobs"] if j.get("customSourceUrl") != url]
            schedule_excel_update()
            return self._send_json({"ok": True})
        self._send_json({"ok": False}, status=404)


def run_server():
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(DEFAULT_RESUMES_DIR, exist_ok=True)
    auto_crop_white_border_icons((192, 512))
    host = os.environ.get("HOST", "0.0.0.0").strip() or "0.0.0.0"
    base_port = int(os.environ.get("PORT", "10000"))
    server = None
    for port in [base_port] + list(range(8001, 8020)):
        try:
            server = ThreadingHTTPServer((host, port), JobHunterHandler)
            break
        except OSError:
            continue
    if server is None:
        raise RuntimeError("Could not bind HTTP server on any port.")
    bound_host, bound_port = server.server_address[0], server.server_address[1]
    local_url = f"http://127.0.0.1:{bound_port}"
    print(f"JobHunter AI running at {bound_host}:{bound_port} (local: {local_url}, Waiting for Fetch click)", flush=True)

    def _shutdown(signum, frame):
        threading.Thread(target=server.shutdown, daemon=True).start()

    signal.signal(signal.SIGINT, _shutdown)
    if hasattr(signal, "SIGTERM"):
        signal.signal(signal.SIGTERM, _shutdown)
    if os.environ.get("NO_BROWSER", "").strip() != "1":
        threading.Timer(0.8, lambda: webbrowser.open(local_url)).start()
    try:
        server.serve_forever(poll_interval=0.3)
    finally:
        server.server_close()

if __name__ == "__main__":
    run_server()
