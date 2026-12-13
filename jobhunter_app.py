import base64
import csv
import email
import html
import imaplib
import json
import mimetypes
import os
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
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
from urllib.parse import urlparse

import requests

try:
    from google import genai
except ImportError:
    genai = None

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
    "Stop losing track of opportunities! "
    "Still job hunting the old-fashioned way? Apply smarter, automate the boring stuff, "
    "track every opportunity, and stay one step ahead—all with one app!"
)


def load_local_env(env_path: str) -> None:
    if not os.path.exists(env_path):
        return
    try:
        with open(env_path, "r", encoding="utf-8") as f:
            for raw_line in f:
                line = raw_line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, val = line.split("=", 1)
                key = key.strip()
                val = val.strip().strip('"').strip("'")
                if key and key not in os.environ:
                    os.environ[key] = val
    except Exception:
        pass


load_local_env(os.path.join(DATA_DIR, ".env"))
load_local_env(os.path.join(APP_DIR, ".env"))

PRO_CONTACT_EMAIL = os.getenv("PRO_CONTACT_EMAIL", "").strip() or "becalm4now@gmail.com"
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
      <button type="button" title="Reload the page and retry network connection" onclick="location.reload()">Try Again</button>
      <a class="secondary" title="Return to JobHunter AI Home" href="/">Home</a>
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
    <div class="meta">Last updated: December 12, 2026 &bull; App: JobHunter AI</div>
    <p>JobHunter AI helps job seekers discover opportunities, match resumes, prepare application auto-fill details, track applications, and monitor optional inbox replies. We do not sell personal profile data or resumes to third-party data brokers.</p>
    <h2>1. Information Handled</h2>
    <ul>
      <li><strong>Profile &amp; Auto-Fill Data:</strong> Name, email, phone, LinkedIn URL, location, and auto-fill snippets you configure for job applications.</li>
      <li><strong>Resumes &amp; Tracker Records:</strong> Resumes in your configured or uploaded folder, application history, saved auto-fill sites, and tracker logs.</li>
      <li><strong>Optional Inbox Reply Alerts:</strong> When environment credentials are configured for inbox checks, message headers are inspected to match replies against tracked companies and roles.</li>
      <li><strong>Optional AI Custom Scraper &amp; Prep:</strong> If an AI API key is configured, job descriptions and resume context are used to extract listings or generate tailored ATS resumes, interview prep, and mock tests.</li>
    </ul>
    <h2>2. External Job Portals &amp; Pro Features</h2>
    <p>JobHunter AI links out to job boards and career sites (including Naukri, LinkedIn, Indeed, Foundit, Wellfound, Instahyre, Internshala, Glassdoor, We Work Remotely, and Cutshort / IIMJobs). Submitting applications on external portals is governed by each portal's privacy policy. Interested users can unlock all Pro features for Rs 99 / $1 by emailing <strong>becalm4now@gmail.com</strong>.</p>
    <h2>3. Data Control &amp; Contact</h2>
    <p>You can update or clear saved profile settings, resumes, and tracker files in your configured data directory (such as <code>jobhunter_data/</code>), or reset session state in your browser. Please note that on ephemeral cloud hosting (such as standard Render instances), local files in the data directory may reset when the service restarts or redeploys unless a Render Disk is attached.</p>
    <p>For questions, data requests, or Pro inquiries, contact support via <a href="https://github.com/jran64/jobhunter-ai-app" target="_blank" rel="noopener noreferrer">github.com/jran64/jobhunter-ai-app</a> or email <strong>becalm4now@gmail.com</strong>.</p>
  </main>
</body>
</html>
"""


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
    if resumes_dir:
        try:
            os.makedirs(resumes_dir, exist_ok=True)
        except Exception:
            pass
    else:
        os.makedirs(DEFAULT_RESUMES_DIR, exist_ok=True)
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(clean_cfg, f, indent=2)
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
GLOBAL_REMOTE_TERMS = [
    "anywhere", "global", "worldwide", "work from anywhere", "international",
]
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
SENIORITY_KEYWORDS = [
    "leadership", "senior", "lead", "manager", "director",
    "cross-functional", "process improvement", "delivery", "strategy",
    "stakeholder management",
]

GREENHOUSE_BOARDS = {
    "Cloudflare": "cloudflare",
    "DigitalOcean": "digitalocean",
    "DuckDuckGo": "duckduckgo",
    "Faire": "faire",
    "Hims & Hers": "himshers",
    "LogicGate": "logicgate",
    "Patreon": "patreon",
    "Rec Room": "recroom",
    "VAST Data": "vastdata",
    "VGS": "vgs",
    "Abnormal Security": "abnormalsecurity",
    "Upstart": "upstart",
    "Renaissance": "renaissance",
    "DealHub": "dealhub",
    "Beekeeper": "beekeeper",
    "Intrado": "intrado",
    "GitLab": "gitlab",
    "Twilio": "twilio",
    "Automattic": "automattic",
    "Sanity": "sanity",
    "Wellhub": "wellhub",
    "Wikimedia Foundation": "wikimedia",
    "Invisible Tech": "invisible",
    "Verra": "verra",
}
LEVER_BOARDS = {
    "Workera": "workera",
    "UserGems": "usergems",
    "Welocalize": "weloglobal",
    "Outliant": "outliant",
    "Yodo1": "yodo1",
    "Kraken": "kraken",
    "Intellistack": "formstack",
    "Clipboard Health": "clipboardhealth",
    "LeadSimple": "leadsimple",
}
ASHBY_BOARDS = {
    "Census": "census",
    "Sorcero": "sorcero",
    "Zapier": "zapier",
    "Deel": "deel",
    "PostHog": "posthog",
    "Supabase": "supabase",
    "Chainlink Labs": "chainlink",
    "Metabase": "metabase",
    "Xapo Bank": "xapobank",
    "Study.com": "study",
}
WORKDAY_BOARDS = [
    ("Cengage Group", "cengage.wd5.myworkdayjobs.com", "cengage", "CengageNorthAmericaCareers"),
    ("McGraw Hill", "mheducation.wd5.myworkdayjobs.com", "mheducation", "MHE_Careers"),
    ("DocuSign", "docusign.wd1.myworkdayjobs.com", "docusign", "DocuSignCareers"),
    ("Workiva", "workiva.wd1.myworkdayjobs.com", "workiva", "careers"),
    ("Quest Software", "quest.wd1.myworkdayjobs.com", "quest", "Quest_Careers"),
]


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
                corner = rgba.getpixel((0, 0))
                bg = Image.new("RGBA", rgba.size, corner if corner[3] > 200 else (255, 255, 255, 255))
                diff = ImageChops.difference(rgba, bg)
                bbox = diff.getbbox()
                if bbox:
                    cropped = rgba.crop(bbox).resize((size, size), Image.Resampling.LANCZOS)
                    cropped.save(icon_path, format="PNG")
        except Exception:
            continue


# ==========================================
# 4. PERSISTENT STORAGE: APPLIED, FILED SITES & EXCEL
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
                        if isinstance(v, dict):
                            records[key] = v
                        elif v:
                            records[key] = {"applied": True}
                elif isinstance(data, list):
                    for k in data:
                        records[str(k).lower().strip()] = {"applied": True}
        except Exception:
            pass
    return records


def load_applied_history() -> set[str]:
    return set(load_applied_records().keys())


def save_applied_history_from_jobs(jobs: list[dict]) -> None:
    os.makedirs(DATA_DIR, exist_ok=True)
    history = load_applied_records()
    for j in jobs:
        if j.get("applied"):
            meta = {
                "applied": True,
                "title": j.get("title", ""),
                "company": j.get("company", ""),
                "applyUrl": j.get("applyUrl", ""),
                "resumeFile": j.get("resumeFile", ""),
                "siteDomain": j.get("siteDomain", ""),
                "appliedAt": j.get("appliedAt") or datetime.now().strftime("%Y-%m-%d %H:%M"),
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
    dirs_to_check = []
    if (resumes_dir or "").strip():
        dirs_to_check.append((resumes_dir or "").strip())
    dirs_to_check.append(DEFAULT_RESUMES_DIR)

    for d in dirs_to_check:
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


def _extract_text_from_pdf_bytes(raw_bytes: bytes) -> str:
    extracted_chunks = []

    def _parse_pdf_content_stream(decoded_text: str) -> list[str]:
        lines = []
        for block in re.findall(r"\[(.*?)\]\s*TJ|\((.*?)\)\s*Tj", decoded_text, flags=re.S):
            raw_seg = block[0] if block[0] else block[1]
            if block[0]:
                parts = re.findall(r"\((.*?)\)", raw_seg, flags=re.S)
                piece = "".join(parts)
            else:
                piece = raw_seg
            piece = (
                piece.replace(r"\(", "(")
                .replace(r"\)", ")")
                .replace(r"\\", "\\")
                .replace(r"\n", " ")
                .replace(r"\r", " ")
                .replace(r"\t", " ")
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
                a85 = base64.a85decode(stream_data.strip(), adobe=True)
                decompressed = zlib.decompress(a85)
            except Exception:
                try:
                    a85 = base64.a85decode(stream_data.strip(), adobe=False)
                    decompressed = zlib.decompress(a85)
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
            text_stream = decompressed.decode("latin-1", errors="ignore")
            extracted_chunks.extend(_parse_pdf_content_stream(text_stream))

    return re.sub(r"\s+", " ", " ".join(extracted_chunks)).strip()


def read_resume_excerpt(resume_file: str, resumes_dir: str, max_chars: int = 3500) -> str:
    path = resolve_resume_path(resume_file, resumes_dir)
    if not path or not os.path.isfile(path):
        available = list_user_resumes(resumes_dir)
        if available:
            path = resolve_resume_path(available[0], resumes_dir)
    if not path or not os.path.isfile(path):
        return ""

    ext = os.path.splitext(path)[1].lower()
    fname = os.path.basename(path)
    try:
        if ext == ".docx":
            with zipfile.ZipFile(path) as zf:
                xml_bytes = zf.read("word/document.xml")
            root = ET.fromstring(xml_bytes)
            texts = [el.text for el in root.iter() if el.text]
            cleaned = re.sub(r"\s+", " ", " ".join(texts)).strip()
            return cleaned[:max_chars]

        elif ext == ".pdf":
            if PdfReader is not None:
                try:
                    reader = PdfReader(path)
                    pages_text = [(page.extract_text() or "") for page in reader.pages[:8]]
                    cleaned = re.sub(r"\s+", " ", " ".join(pages_text)).strip()
                    if cleaned:
                        return cleaned[:max_chars]
                except Exception:
                    pass

            if shutil.which("pdftotext"):
                try:
                    proc = subprocess.run(
                        ["pdftotext", "-q", path, "-"],
                        capture_output=True,
                        text=True,
                        timeout=8,
                    )
                    cleaned = re.sub(r"\s+", " ", proc.stdout or "").strip()
                    if cleaned:
                        return cleaned[:max_chars]
                except Exception:
                    pass

            with open(path, "rb") as f:
                pdf_bytes = f.read()
            cleaned = _extract_text_from_pdf_bytes(pdf_bytes)
            if cleaned:
                return cleaned[:max_chars]
            return ""

        elif ext == ".txt":
            with open(path, "r", encoding="utf-8", errors="ignore") as f:
                cleaned = re.sub(r"\s+", " ", f.read()).strip()
            return cleaned[:max_chars]

        else:
            with open(path, "rb") as f:
                raw = f.read(max_chars * 4)
            words = re.findall(r"[A-Za-z][A-Za-z0-9\.\,\-\+\#\/\@\(\)\:\;\s]{3,}", raw.decode("latin-1", errors="ignore"))
            cleaned = re.sub(r"\s+", " ", " ".join(words)).strip()
            return cleaned[:max_chars]
    except Exception:
        return f"Uploaded Resume File: {fname}"


def summarize_jd_bullets(raw_desc: str, matched_skills: list[dict] | None = None, max_bullets: int = 5) -> str:
    text = re.sub(r"\s+", " ", (raw_desc or "")).strip()
    if not text:
        return "• Details available via JD Link."
    raw_parts = re.split(r"(?<=[.!?])\s+|\s+[•▪●\-–]\s+|\s*\|\s*", text)
    priority_terms = (
        "responsib", "require", "qualif", "experience", "develop", "build",
        "analy", "manage", "lead", "design", "sql", "python", "excel",
        "power bi", "dashboard", "kpi", "audit", "quality", "stakeholder",
        "report", "data", "degree", "years", "collaborat", "implement", "support",
    )
    scored_sentences = []
    seen_norm = set()
    for part in raw_parts:
        s = part.strip(" -•▪●\t\r\n")
        if len(s) < 28 or len(s) > 220:
            continue
        low = s.lower()
        if any(skip in low for skip in ("equal opportunity", "eeo", "cookie", "privacy policy", "click here", "apply now")):
            continue
        norm_key = low[:45]
        if norm_key in seen_norm:
            continue
        seen_norm.add(norm_key)
        score = sum(1 for term in priority_terms if term in low)
        scored_sentences.append((score, s))
    scored_sentences.sort(key=lambda x: x[0], reverse=True)
    chosen = [s for _, s in scored_sentences[:max_bullets]]
    if not chosen:
        fallback = text[:240].rsplit(" ", 1)[0]
        chosen = [fallback + ("..." if len(text) > 240 else "")]
    bullets = [f"• {item.rstrip('.')}" for item in chosen]
    if matched_skills:
        skill_names = [s["name"].upper() if len(s["name"]) <= 3 else s["name"].title() for s in matched_skills[:6]]
        if skill_names:
            bullets.append(f"• Key Skills: {', '.join(skill_names)}")
    return "\n".join(bullets[:max_bullets])


def generate_tailored_ats_resume(job: dict, user_cfg: dict) -> dict:
    title = job.get("title", "Target Role")
    company = job.get("company", "Target Company")
    orig_score = float(job.get("score", 0.0))
    jd_text = (job.get("description") or "").strip() or summarize_jd_bullets(title, job.get("matchedSkills"))
    resume_file = job.get("resumeFile") or ""
    resumes_dir = user_cfg.get("resumes_dir", "")
    resume_excerpt = read_resume_excerpt(resume_file, resumes_dir, max_chars=4000)

    if any(tok in resume_excerpt for tok in ("endobj", "/FlateDecode", "/MediaBox", "ASCII85Decode", "endstream")):
        resume_excerpt = ""

    u_name = (user_cfg.get("name") or "CANDIDATE NAME").strip()
    u_email = (user_cfg.get("email") or "").strip()
    u_phone = (user_cfg.get("phone") or "").strip()
    u_linkedin = (user_cfg.get("linkedin") or "").strip()
    u_loc = (user_cfg.get("full_location") or "").strip()
    contact_line = " | ".join([p for p in (u_loc, u_phone, u_email, u_linkedin) if p])

    # Identify all JD skills & missing gap skills compared against uploaded resume text
    jd_full_lower = f"{title} {jd_text}".lower()
    res_lower = resume_excerpt.lower()
    matched_must = [kw for kw in MUST_HAVE_SKILLS if re.search(rf"\b{re.escape(kw)}\b", jd_full_lower)]
    matched_bonus = [kw for kw in BONUS_SKILLS if re.search(rf"\b{re.escape(kw)}\b", jd_full_lower)]
    all_jd_skills = list(dict.fromkeys(matched_must + matched_bonus))

    present_skills = [s for s in all_jd_skills if re.search(rf"\b{re.escape(s)}\b", res_lower)]
    missing_skills = [s for s in all_jd_skills if s not in present_skills]

    # Also extract top frequent JD domain terms missing from resume
    stop_words = {
        "the", "and", "for", "with", "that", "this", "from", "will", "have", "are",
        "you", "your", "our", "role", "work", "team", "experience", "skills", "ability",
        "including", "years", "working", "strong", "knowledge", "using", "support",
        "jobs", "recruitment", "search", "employment", "http", "https", "www", "com",
    }
    jd_words = re.findall(r"\b[a-zA-Z][a-zA-Z0-9\+\#\-]{2,22}\b", jd_full_lower)
    freq: dict[str, int] = {}
    for w in jd_words:
        if w not in stop_words:
            freq[w] = freq.get(w, 0) + 1
    top_jd_terms = [k for k, _ in sorted(freq.items(), key=lambda x: x[1], reverse=True)[:18]]
    missing_terms = [t for t in top_jd_terms if t not in res_lower and t not in missing_skills][:10]

    def _fmt_skill(s: str) -> str:
        return s.upper() if len(s) <= 3 else s.title()

    verified_skills_line = ", ".join(_fmt_skill(s) for s in (present_skills or all_jd_skills[:8])) or "Operations, Data Analysis, Quality Assurance"
    recommended_gap_list = [_fmt_skill(s) for s in (missing_skills + missing_terms)]
    recommended_gap_line = ", ".join(recommended_gap_list) if recommended_gap_list else "None — all core JD keywords already present!"

    # Helper to score any generated resume string using the exact ATS scoring formula
    def _score_draft_text(draft_body: str) -> float:
        title_l = title.lower()
        t_sc = 30.0 if any(_has_word(title_l, [kw]) for kw in TARGET_TITLES) else 15.0
        raw_sp = (len(matched_must) * 2.5) + (len(matched_bonus) * 1.0)
        s_sc = round(min(40.0, (raw_sp / 9.0) * 40.0), 1)
        jd_tokens = {w for w in re.findall(r"\b[a-z][a-z0-9\+\#]{2,20}\b", jd_full_lower) if w not in stop_words}
        draft_l = draft_body.lower()
        if jd_tokens:
            hits = sum(1 for tok in jd_tokens if tok in draft_l)
            ratio = min(1.0, hits / max(8, min(len(jd_tokens), 35)))
            r_sc = round(ratio * 30.0, 1)
        else:
            r_sc = 30.0
        return round(min(100.0, t_sc + s_sc + r_sc), 1)

    # 1. Build Strictly Truthful Refined Resume (AI if available, else structured truthful refinement)
    truthful_body = ""
    api_key = os.getenv("GEMINI_API_KEY")
    if genai and api_key:
        try:
            client = genai.Client(api_key=api_key)
            prompt = (
                f"You are an expert ATS Resume Writer. Rewrite and refine the candidate's uploaded resume for '{title}' at '{company}'.\n"
                f"STRICT RULE: Stay 100% truthful to the candidate's uploaded resume facts. Do NOT invent fake jobs, degrees, or unverified tools. "
                f"Instead, rephrase their real achievements using exact phrasing and verified keywords from the Job Description.\n"
                f"Format with clean single-column ATS sections: HEADER, TARGET ROLE SUMMARY, VERIFIED CORE COMPETENCIES, "
                f"PROFESSIONAL EXPERIENCE & KEY ACHIEVEMENTS, and EDUCATION / CERTIFICATIONS.\n\n"
                f"CANDIDATE CONTACT:\n{u_name}\n{contact_line}\n\n"
                f"JOB DESCRIPTION ({title} @ {company}):\n{jd_text[:3500]}\n\n"
                f"UPLOADED RESUME CONTENT ({resume_file or 'Base Resume'}):\n{resume_excerpt[:3500] or 'Use candidate profile cleanly.'}"
            )
            resp = client.models.generate_content(model="gemini-2.5-flash", contents=prompt)
            if resp and resp.text:
                truthful_body = resp.text.strip()
        except Exception:
            pass

    if not truthful_body:
        jd_bullets = summarize_jd_bullets(jd_text, job.get("matchedSkills"), max_bullets=4)
        exp_block = (
            resume_excerpt[:2600]
            if resume_excerpt
            else (
                f"• Experienced professional ({resume_file or 'Uploaded Resume'}) with background in {verified_skills_line}.\n"
                f"• Proven track record delivering structured analysis, process compliance, and measurable operational results."
            )
        )
        truthful_body = (
            f"{u_name.upper()}\n"
            f"{contact_line}\n"
            f"{'=' * 68}\n\n"
            f"TARGET ROLE: {title} ({company})\n\n"
            f"PROFESSIONAL SUMMARY (STRICTLY TRUTHFUL & JD-ALIGNED)\n"
            f"Results-driven professional targeting the {title} role at {company}. "
            f"Brings verified hands-on experience in {verified_skills_line}, directly aligned with {company}'s operational and analytical priorities.\n\n"
            f"VERIFIED CORE COMPETENCIES (FROM UPLOADED RESUME)\n"
            f"{verified_skills_line}\n\n"
            f"ROLE ALIGNMENT SNAPSHOT FOR {company.upper()}\n"
            f"{jd_bullets}\n\n"
            f"PROFESSIONAL EXPERIENCE & BACKGROUND (REFINED FROM {resume_file or 'UPLOADED RESUME'})\n"
            f"{exp_block}"
        )

    # 2. Build Optional Boosted Version (with Recommended JD Skills injected for ~100% ATS Match)
    boosted_skills_block = f"{verified_skills_line}, {recommended_gap_line}" if recommended_gap_list else verified_skills_line
    boosted_body = (
        f"{truthful_body}\n\n"
        f"{'-' * 68}\n"
        f"ADDITIONAL JD-ALIGNED COMPETENCIES & KEYWORDS (USER-OPTED FOR ATS SYNC)\n"
        f"{boosted_skills_block}\n"
    )

    truthful_score = max(orig_score, _score_draft_text(truthful_body))
    boosted_score = max(truthful_score, _score_draft_text(boosted_body))

    return {
        "resume_file": resume_file or "Uploaded Resume",
        "orig_score": orig_score,
        "truthful_score": truthful_score,
        "boosted_score": boosted_score,
        "truthful_resume": truthful_body,
        "boosted_resume": boosted_body,
        "recommended_skills": recommended_gap_list,
    }


def build_job_prep_content(job: dict, mode: str, user_cfg: dict) -> str:
    title = job.get("title", "Target Role")
    company = job.get("company", "Target Company")
    jd_text = (job.get("description") or "").strip() or summarize_jd_bullets(title, job.get("matchedSkills"))
    resume_file = job.get("resumeFile") or "No resume file uploaded"
    resume_excerpt = read_resume_excerpt(resume_file, user_cfg.get("resumes_dir", ""))
    matched = [s.get("name", "") for s in (job.get("matchedSkills") or []) if s.get("name")]

    api_key = os.getenv("GEMINI_API_KEY")
    if genai and api_key:
        try:
            client = genai.Client(api_key=api_key)
            if mode == "mock_test":
                prompt = (
                    f"Create a targeted 8-question Mock Test to crack the '{title}' role at '{company}'.\n"
                    f"Base every question directly on this Job Description and the candidate's Resume ({resume_file}).\n"
                    f"Include 5 multiple-choice/scenario questions and 3 practical problem-solving questions, followed by an Answer Key & brief rationale.\n\n"
                    f"JOB DESCRIPTION:\n{jd_text[:3000]}\n\nRESUME CONTEXT:\n{resume_excerpt[:2000]}"
                )
            else:
                prompt = (
                    f"Generate tailored Interview Prep for the '{title}' role at '{company}'.\n"
                    f"Compare the Job Description against the candidate's Resume ({resume_file}) and matched skills ({', '.join(matched)}).\n"
                    f"Provide: (1) Top alignment strengths from the resume, (2) Potential skill/experience probes, and "
                    f"(3) 6 high-probability interview questions with concise STAR-method talking points.\n\n"
                    f"JOB DESCRIPTION:\n{jd_text[:3000]}\n\nRESUME CONTEXT:\n{resume_excerpt[:2000]}"
                )
            resp = client.models.generate_content(model="gemini-2.5-flash", contents=prompt)
            if resp and resp.text:
                return resp.text.strip()
        except Exception:
            pass

    skills_str = ", ".join(matched) if matched else "core domain & analytical skills"
    if mode == "mock_test":
        return (
            f"MOCK TEST TO CRACK — {title} ({company})\n"
            f"Resume Used: {resume_file} | Focus Areas: {skills_str}\n\n"
            f"Q1 (Scenario): A key metric tied to {skills_str} drops unexpectedly in production. What is your first 3-step root-cause diagnostic?\n"
            f"Q2 (Data/Logic): How do you validate data accuracy and edge cases before sharing findings with stakeholders?\n"
            f"Q3 (Prioritization): You receive two urgent requests for {title} deliverables with conflicting deadlines. How do you triage?\n"
            f"Q4 (Process/Quality): How do you prevent a recurring operational or reporting error from happening a second time?\n"
            f"Q5 (Stakeholder Alignment): A non-technical stakeholder pushes for an unverified conclusion—how do you respond?\n\n"
            f"ANSWER KEY & GUIDANCE:\n"
            f"- Emphasize measurable outcomes, structured root-cause analysis (5 Whys / data checks), clear trade-offs, and proactive communication grounded in {resume_file}."
        )

    return (
        f"INTERVIEW PREP — {title} ({company})\n"
        f"Resume Used: {resume_file} | Matched Skills: {skills_str}\n\n"
        f"1. Leverage Your Resume ({resume_file}):\n"
        f"   Highlight concrete impact around {skills_str} and connect past projects directly to the JD requirements.\n\n"
        f"2. Likely Questions & STAR Angle:\n"
        f"   - 'Walk me through a time you solved a complex problem using {skills_str}.' -> Situation, metric/baseline, action taken, quantified result.\n"
        f"   - 'How do you handle ambiguous requirements or shifting priorities?' -> Clarify goals early, set milestones, communicate risks.\n"
        f"   - 'Tell me about a mistake or audit/quality gap you caught.' -> Own the gap, explain root cause fix, show preventive safeguard.\n\n"
        f"3. JD Snapshot:\n{summarize_jd_bullets(jd_text, job.get('matchedSkills'), max_bullets=4)}"
    )


def update_excel_tracker(jobs: list[dict], resumes_dir: str) -> str:
    os.makedirs(DATA_DIR, exist_ok=True)
    headers = [
        "Status", "Applied Timestamp", "Company", "Role Title", "Platform",
        "Location", "Eligibility", "ATS Score", "Resume Link",
        "Previously Filed Site", "Key JD Highlights (Bullets)", "JD Link",
    ]
    rows = []
    for j in jobs:
        bulleted_jd = summarize_jd_bullets(j.get("description", ""), j.get("matchedSkills"))
        res_name = j.get("resumeFile", "")
        res_path = resolve_resume_path(res_name, resumes_dir)
        res_uri = Path(res_path).as_uri() if res_path else ""
        jd_url = j.get("applyUrl", "")
        rows.append({
            "vals": [
                "Applied" if j.get("applied") else "Pending",
                j.get("appliedAt", ""),
                j.get("company", ""),
                j.get("title", ""),
                j.get("platform", ""),
                j.get("location", ""),
                j.get("regionLabel", ""),
                j.get("score", 0),
                res_name or "No resume in folder",
                "Yes" if j.get("previouslyFiledSite") else "No",
                bulleted_jd,
                jd_url,
            ],
            "resume_uri": res_uri,
            "jd_url": jd_url if jd_url.startswith("http") else "",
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
        link_font = Font(color="1D4ED8", underline="single")

        for col_idx in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font

        for r_idx, item in enumerate(rows, start=2):
            row_vals = item["vals"]
            ws.append(row_vals)
            ws.row_dimensions[r_idx].height = max(48, item["bullet_count"] * 22)
            for c_idx in range(1, len(headers) + 1):
                cell = ws.cell(row=r_idx, column=c_idx)
                cell.alignment = Alignment(vertical="top", wrap_text=(c_idx == 11))
                if row_vals[0] == "Applied":
                    cell.fill = applied_fill
            if item["resume_uri"]:
                res_cell = ws.cell(row=r_idx, column=9)
                res_cell.hyperlink = item["resume_uri"]
                res_cell.font = link_font
            if item["jd_url"]:
                jd_cell = ws.cell(row=r_idx, column=12)
                jd_cell.hyperlink = item["jd_url"]
                jd_cell.font = link_font

        col_widths = {
            "A": 12, "B": 18, "C": 22, "D": 34, "E": 20, "F": 22,
            "G": 20, "H": 15, "I": 32, "J": 18, "K": 62, "L": 44,
        }
        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width
        wb.save(EXCEL_TRACKER_FILE)
        return EXCEL_TRACKER_FILE
    else:
        csv_fallback = EXCEL_TRACKER_FILE.replace(".xlsx", ".csv")
        with open(csv_fallback, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            writer.writerows([r["vals"] for r in rows])
        return csv_fallback


# ==========================================
# 5. COMPANY REPLY EMAIL ALERT MONITOR (IMAP)
# ==========================================
def _decode_mime_str(raw_val: str) -> str:
    if not raw_val:
        return ""
    parts = decode_header(raw_val)
    decoded = []
    for part, enc in parts:
        if isinstance(part, bytes):
            decoded.append(part.decode(enc or "utf-8", errors="replace"))
        else:
            decoded.append(str(part))
    return "".join(decoded).strip()


def _register_company_lookup(company_map: dict, company: str, title: str, apply_url: str, resume_file: str, is_applied: bool = False) -> None:
    comp = (company or "").strip()
    dom = extract_site_domain(apply_url or "")
    entry = {
        "company": comp,
        "role_title": (title or "").strip(),
        "jd_url": (apply_url or "").strip(),
        "resume_file": (resume_file or "").strip(),
        "is_applied": is_applied,
    }
    keys_to_add = []
    if len(comp) >= 3 and "client" not in comp.lower() and "employer" not in comp.lower():
        keys_to_add.append(comp.lower())
    generic_ats = (
        "greenhouse", "lever", "ashby", "workday", "remotive", "remoteok",
        "jobicy", "himalayas", "workingnomads", "freelancer", "guru",
        "truelancer", "arbeitnow", "remote.co",
    )
    if dom:
        if "/" in dom:
            slug = dom.split("/")[-1]
            if len(slug) >= 3:
                keys_to_add.append(slug.lower())
        elif not any(ats in dom for ats in generic_ats):
            root_dom = dom.split(".")[0]
            if len(root_dom) >= 3:
                keys_to_add.append(root_dom.lower())
        if not entry["company"]:
            entry["company"] = dom.split(".")[0].capitalize()

    for k in keys_to_add:
        existing = company_map.get(k)
        if not existing or (entry["is_applied"] and not existing.get("is_applied")):
            company_map[k] = entry


def check_company_email_replies(jobs: list[dict], user_cfg: dict) -> list[dict]:
    app_pwd = os.getenv("GMAIL_APP_PASSWORD", "").strip()
    imap_user = (user_cfg.get("email") or os.getenv("GMAIL_USER", "")).strip()
    if not app_pwd or not imap_user:
        return []

    company_map: dict[str, dict] = {}
    for j in jobs:
        _register_company_lookup(
            company_map, j.get("company", ""), j.get("title", ""),
            j.get("applyUrl", ""), j.get("resumeFile", ""), is_applied=bool(j.get("applied")),
        )
    for dom, info in load_filed_sites().items():
        _register_company_lookup(
            company_map, info.get("company", ""), info.get("role_title", ""),
            info.get("jd_url", f"https://{dom}"), info.get("resume_used", ""), is_applied=True,
        )
    for _, rec in load_applied_records().items():
        if isinstance(rec, dict) and (rec.get("company") or rec.get("applyUrl")):
            _register_company_lookup(
                company_map, rec.get("company", ""), rec.get("title", ""),
                rec.get("applyUrl", ""), rec.get("resumeFile", ""), is_applied=True,
            )

    if not company_map:
        return []

    alerts = []
    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com", 993)
        mail.login(imap_user, app_pwd)
        mail.select("INBOX")
        status, msg_nums = mail.search(None, "ALL")
        if status == "OK" and msg_nums[0]:
            ids = msg_nums[0].split()[-50:]
            for num in reversed(ids):
                st, msg_data = mail.fetch(num, "(BODY.PEEK[HEADER.FIELDS (FROM SUBJECT DATE MESSAGE-ID)])")
                if st != "OK" or not msg_data or not msg_data[0]:
                    continue
                raw_header = msg_data[0][1]
                msg = email.message_from_bytes(raw_header)
                sender = _decode_mime_str(msg.get("From", ""))
                subject = _decode_mime_str(msg.get("Subject", ""))
                date_str = _decode_mime_str(msg.get("Date", ""))
                msg_id = _decode_mime_str(msg.get("Message-ID", "")) or f"{sender}:{subject}"
                haystack = f"{sender} {subject}".lower()

                matched_info = None
                for key, info in company_map.items():
                    if re.search(rf"\b{re.escape(key)}\b", haystack):
                        matched_info = info
                        break

                if matched_info:
                    res_file = matched_info.get("resume_file", "")
                    res_url = f"/resume/{urllib.parse.quote(res_file)}" if res_file else ""
                    alerts.append({
                        "id": msg_id,
                        "company": matched_info.get("company") or "Matched Employer",
                        "role_title": matched_info.get("role_title", ""),
                        "jd_url": matched_info.get("jd_url", ""),
                        "resume_file": res_file,
                        "resume_url": res_url,
                        "from": sender,
                        "subject": subject,
                        "date": date_str[:25],
                    })
        mail.logout()
    except Exception:
        pass

    os.makedirs(DATA_DIR, exist_ok=True)
    with open(EMAIL_ALERTS_FILE, "w", encoding="utf-8") as f:
        json.dump(alerts, f, indent=2)
    return alerts


# ==========================================
# 6. LIVE 100% FREE JOB & FREELANCE FETCHERS
# ==========================================
def clean(text: str) -> str:
    text = re.sub(r"<[^>]+>", " ", text or "")
    return re.sub(r"\s+", " ", html.unescape(text)).strip()


def _parse_rss_feed(url: str, source_name: str, default_company: str = "Freelance Client") -> list[dict]:
    jobs = []
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        r.raise_for_status()
        root = ET.fromstring(r.content)
        for item in root.findall(".//item"):
            title = clean(item.findtext("title") or "")
            link = (item.findtext("link") or "").strip()
            desc = clean(item.findtext("description") or "")
            pub = (item.findtext("pubDate") or "")[:16]
            jobs.append({
                "title": title,
                "company": default_company,
                "location": "Remote / Global",
                "date": pub,
                "url": link,
                "source": source_name,
                "description": desc,
                "is_remote_board": True,
            })
    except Exception:
        pass
    return jobs


def from_remotive() -> list[dict]:
    jobs = []
    for cat in ["data", "business", "project-management", "qa"]:
        try:
            r = requests.get(f"https://remotive.com/api/remote-jobs?category={cat}", headers=HEADERS, timeout=15)
            r.raise_for_status()
            for j in r.json().get("jobs", []):
                jobs.append({
                    "title": j.get("title", ""),
                    "company": j.get("company_name", ""),
                    "location": j.get("candidate_required_location", "Remote") or "Remote",
                    "date": (j.get("publication_date") or "")[:10],
                    "url": j.get("url", ""),
                    "source": f"Remotive ({cat})",
                    "description": clean(j.get("description", "")),
                    "is_remote_board": True,
                })
        except Exception:
            pass
    return jobs


def from_remoteok() -> list[dict]:
    jobs = []
    try:
        r = requests.get("https://remoteok.com/api", headers=HEADERS, timeout=15)
        r.raise_for_status()
        for j in r.json()[1:]:
            if not isinstance(j, dict):
                continue
            jobs.append({
                "title": j.get("position", ""),
                "company": j.get("company", ""),
                "location": j.get("location", "Remote") or "Remote",
                "date": (j.get("date") or "")[:10],
                "url": j.get("url", ""),
                "source": "RemoteOK",
                "description": clean(j.get("description", "")),
                "is_remote_board": True,
            })
    except Exception:
        pass
    return jobs


def from_jobicy() -> list[dict]:
    jobs = []
    for industry in ["data-science", "business", "management"]:
        try:
            r = requests.get(f"https://jobicy.com/api/v2/remote-jobs?count=50&industry={industry}", headers=HEADERS, timeout=15)
            r.raise_for_status()
            for j in r.json().get("jobs", []):
                jobs.append({
                    "title": j.get("jobTitle", ""),
                    "company": j.get("companyName", ""),
                    "location": j.get("jobGeo", "Remote") or "Remote",
                    "date": (j.get("pubDate") or "")[:10],
                    "url": j.get("url", ""),
                    "source": f"Jobicy ({industry})",
                    "description": clean(j.get("jobDescription", "")),
                    "is_remote_board": True,
                })
        except Exception:
            pass
    return jobs


def from_himalayas() -> list[dict]:
    jobs = []
    try:
        r = requests.get("https://himalayas.app/jobs/api?limit=50", headers=HEADERS, timeout=15)
        r.raise_for_status()
        for j in r.json().get("jobs", []):
            locs = j.get("locationRestrictions") or ["Remote"]
            jobs.append({
                "title": j.get("title", ""),
                "company": j.get("companyName", ""),
                "location": ", ".join(locs) if isinstance(locs, list) else str(locs),
                "date": str(j.get("pubDate", ""))[:10],
                "url": j.get("applicationLink") or j.get("guid", ""),
                "source": "Himalayas",
                "description": clean(j.get("description", "")),
                "is_remote_board": True,
            })
    except Exception:
        pass
    return jobs


def from_workingnomads() -> list[dict]:
    jobs = []
    try:
        r = requests.get("https://www.workingnomads.com/api/exposed_jobs/", headers=HEADERS, timeout=15)
        r.raise_for_status()
        for j in r.json():
            jobs.append({
                "title": j.get("title", ""),
                "company": j.get("company_name", ""),
                "location": j.get("location", "Remote") or "Remote",
                "date": (j.get("pub_date") or "")[:10],
                "url": j.get("url", ""),
                "source": "WorkingNomads",
                "description": clean(j.get("description", "")),
                "is_remote_board": True,
            })
    except Exception:
        pass
    return jobs


def from_freelancer_com() -> list[dict]:
    jobs = []
    for q in ["data analysis", "power bi", "business analyst", "quality assurance", "sql excel"]:
        try:
            url = (
                "https://www.freelancer.com/api/projects/0.1/projects/active/"
                f"?query={requests.utils.quote(q)}&limit=25&full_description=true&job_details=true"
            )
            r = requests.get(url, headers=HEADERS, timeout=15)
            if r.status_code != 200:
                continue
            projects = (r.json().get("result") or {}).get("projects", [])
            for p in projects:
                seo_url = p.get("seo_url", "")
                full_url = f"https://www.freelancer.com/projects/{seo_url}" if seo_url else "https://www.freelancer.com/jobs"
                skills = " ".join(j.get("name", "") for j in (p.get("jobs") or []))
                jobs.append({
                    "title": p.get("title", ""),
                    "company": "Freelancer.com Client",
                    "location": "Remote / Global (Freelance)",
                    "date": "",
                    "url": full_url,
                    "source": "Freelancer.com",
                    "description": clean(f"{p.get('description', '')} {skills}"),
                    "is_remote_board": True,
                })
        except Exception:
            pass
    return jobs


def from_guru() -> list[dict]:
    feeds = [
        "https://www.guru.com/d/jobs/c/business-finance/rss/",
        "https://www.guru.com/d/jobs/c/programming-development/sc/data-science-analytics/rss/",
        "https://www.guru.com/d/jobs/c/administrative-secretarial/rss/",
    ]
    jobs = []
    for feed in feeds:
        jobs.extend(_parse_rss_feed(feed, "Guru.com", "Guru Freelance Client"))
    return jobs


def from_truelancer() -> list[dict]:
    feeds = [
        "https://www.truelancer.com/freelance-jobs-rss?category=data-entry-admin",
        "https://www.truelancer.com/freelance-jobs-rss?category=finance-accounting",
    ]
    jobs = []
    for feed in feeds:
        parsed = _parse_rss_feed(feed, "Truelancer", "Truelancer Client (India/Global)")
        for item in parsed:
            item["location"] = "India / Global Remote (Freelance)"
        jobs.extend(parsed)
    return jobs


def from_arbeitnow() -> list[dict]:
    jobs = []
    try:
        r = requests.get("https://www.arbeitnow.com/api/job-board-api", headers=HEADERS, timeout=15)
        r.raise_for_status()
        for j in r.json().get("data", []):
            if not j.get("remote"):
                continue
            jobs.append({
                "title": j.get("title", ""),
                "company": j.get("company_name", ""),
                "location": j.get("location", "Remote") or "Remote",
                "date": "",
                "url": j.get("url", ""),
                "source": "Arbeitnow",
                "description": clean(j.get("description", "")),
                "is_remote_board": True,
            })
    except Exception:
        pass
    return jobs


def from_remoteco() -> list[dict]:
    return _parse_rss_feed("https://remote.co/remote-jobs/feed/", "Remote.co", "Remote.co Employer")


def from_greenhouse() -> list[dict]:
    jobs = []
    for company, slug in GREENHOUSE_BOARDS.items():
        url = f"https://boards-api.greenhouse.io/v1/boards/{slug}/jobs?content=true"
        try:
            r = requests.get(url, headers=HEADERS, timeout=12)
            if r.status_code != 200:
                continue
            for j in r.json().get("jobs", []):
                loc = (j.get("location") or {}).get("name", "")
                jobs.append({
                    "title": j.get("title", ""),
                    "company": company,
                    "location": loc,
                    "date": (j.get("updated_at") or "")[:10],
                    "url": j.get("absolute_url", ""),
                    "source": f"Greenhouse ({company})",
                    "description": clean(j.get("content", "")),
                    "is_remote_board": False,
                })
        except Exception:
            pass
    return jobs


def from_lever() -> list[dict]:
    jobs = []
    for company, slug in LEVER_BOARDS.items():
        url = f"https://api.lever.co/v0/postings/{slug}?mode=json"
        try:
            r = requests.get(url, headers=HEADERS, timeout=12)
            if r.status_code != 200:
                continue
            for j in r.json():
                cats = j.get("categories") or {}
                loc = cats.get("location", "")
                workplace = j.get("workplaceType", "")
                full_loc = f"{loc} ({workplace})".strip() if workplace else loc
                jobs.append({
                    "title": j.get("text", ""),
                    "company": company,
                    "location": full_loc,
                    "date": "",
                    "url": j.get("hostedUrl", ""),
                    "source": f"Lever ({company})",
                    "description": clean(j.get("descriptionPlain", "") or j.get("description", "")),
                    "is_remote_board": False,
                })
        except Exception:
            pass
    return jobs


def from_ashby() -> list[dict]:
    jobs = []
    for company, slug in ASHBY_BOARDS.items():
        url = f"https://api.ashbyhq.com/posting-api/job-board/{slug}"
        try:
            r = requests.get(url, headers=HEADERS, timeout=12)
            if r.status_code != 200:
                continue
            for j in r.json().get("jobs", []):
                loc = j.get("location", "")
                if j.get("isRemote"):
                    loc = f"Remote - {loc}" if loc else "Remote"
                jobs.append({
                    "title": j.get("title", ""),
                    "company": company,
                    "location": loc,
                    "date": (j.get("publishedAt") or "")[:10],
                    "url": j.get("jobUrl", ""),
                    "source": f"Ashby ({company})",
                    "description": clean(j.get("descriptionPlain", "") or j.get("descriptionHtml", "")),
                    "is_remote_board": False,
                })
        except Exception:
            pass
    return jobs


def from_workday() -> list[dict]:
    jobs = []
    search_terms = ["data analyst", "business analyst", "business intelligence", "power bi", "audit", "operations"]
    for company, host, tenant, site in WORKDAY_BOARDS:
        api_url = f"https://{host}/wday/cxs/{tenant}/{site}/jobs"
        wd_headers = {**HEADERS, "Content-Type": "application/json"}
        for term in search_terms:
            try:
                payload = {"appliedFacets": {}, "limit": 20, "offset": 0, "searchText": term}
                r = requests.post(api_url, json=payload, headers=wd_headers, timeout=12)
                if r.status_code != 200:
                    continue
                for j in r.json().get("jobPostings", []):
                    ext_path = j.get("externalPath", "")
                    jobs.append({
                        "title": j.get("title", ""),
                        "company": company,
                        "location": j.get("locationsText", ""),
                        "date": j.get("postedOn", ""),
                        "url": f"https://{host}/{site}{ext_path}",
                        "source": f"Workday ({company})",
                        "description": j.get("title", ""),
                        "is_remote_board": False,
                    })
            except Exception:
                pass
    return jobs


# ==========================================
# 7. ATS ACCEPTANCE SCORING, RESUME MATCHING & CUSTOM SCRAPER
# ==========================================
def _has_word(text: str, terms: list[str]) -> bool:
    for term in terms:
        pattern = r"(?<![a-z0-9])" + re.escape(term) + r"(?![a-z0-9])"
        if re.search(pattern, text):
            return True
    return False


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

    best_file = files[0]
    best_score = -1
    for fname in files:
        fl = fname.lower()
        score = sum(2 for kw in role_keywords if kw in fl)
        if score > best_score:
            best_score = score
            best_file = fname
    return best_file


def compute_resume_ats_score(job: dict, matched_must: list[str], matched_bonus: list[str], resume_file: str, resumes_dir: str) -> tuple[float, float, float, float]:
    """Calculates ATS screening acceptance level (%) based on uploaded resume content + JD alignment."""
    title_lower = (job.get("title") or "").lower()
    desc_lower = (job.get("description") or "").lower()
    jd_full = f"{title_lower} {desc_lower}"

    title_score = 30.0 if any(_has_word(title_lower, [kw]) for kw in TARGET_TITLES) else 15.0
    raw_skill_points = (len(matched_must) * 2.5) + (len(matched_bonus) * 1.0)
    skill_score = round(min(40.0, (raw_skill_points / 9.0) * 40.0), 1)

    resume_overlap_score = 0.0
    if resume_file:
        res_text = read_resume_excerpt(resume_file, resumes_dir, max_chars=3000).lower()
        jd_tokens = {
            w for w in re.findall(r"\b[a-z][a-z0-9\+\#]{2,20}\b", jd_full)
            if w not in {"the", "and", "for", "with", "that", "this", "from", "will", "have", "are", "you", "your", "our", "role", "work", "team"}
        }
        if jd_tokens and res_text:
            hits = sum(1 for tok in jd_tokens if tok in res_text)
            ratio = min(1.0, hits / max(8, min(len(jd_tokens), 35)))
            resume_overlap_score = round(ratio * 30.0, 1)
        else:
            resume_overlap_score = 12.0

    composite = round(min(100.0, title_score + skill_score + resume_overlap_score), 1)
    return composite, title_score, skill_score, resume_overlap_score


def select_resume_and_note(job: dict, matched_skills: list[str], user_cfg: dict) -> tuple[str, str]:
    title = job.get("title", "Role")
    company = job.get("company", "Company")
    desc = job.get("description", "")
    combined = f"{title} {desc[:600]}".lower()

    resume_file = match_best_resume_from_folder(combined, user_cfg.get("resumes_dir", ""))

    if any(k in combined for k in ["power bi", "dashboard", "bi developer", "bi analyst", "visualization", "business intelligence"]):
        core_pitch = (
            "I build dashboards for sales and profitability analysis, operational monitoring, and KPI tracking, "
            "turning complex datasets into clear views that leaders actually use."
        )
    elif any(k in combined for k in ["project manager", "program manager", "business analyst", "product owner", "scrum"]):
        core_pitch = (
            "I have led cross-functional initiatives end-to-end, managing requirements, "
            "stakeholder alignment, planning, and on-time delivery."
        )
    elif any(k in combined for k in ["data scientist", "data analyst", "data analytics", "research", "insights", "reporting analyst", "analytics engineer"]):
        core_pitch = (
            "I bring hands-on experience in data cleaning, trend analysis, research, "
            "and KPI reporting, turning raw data into actionable recommendations."
        )
    else:
        core_pitch = (
            "I bring strong experience in quality assurance, audits, process compliance, and root cause "
            "analysis to drive measurable operational improvements."
        )

    formatted = [s.upper() if len(s) <= 3 else s.title() for s in matched_skills[:6]]
    top_skills_str = ", ".join(formatted) if formatted else "Operations and Analysis"
    u_name = (user_cfg.get("name") or "Applicant").strip()
    contact_parts = [p for p in [user_cfg.get("phone"), user_cfg.get("email"), user_cfg.get("linkedin")] if (p or "").strip()]
    contact_line = " | ".join(contact_parts)

    cover_note = (
        f"Dear Hiring Team at {company},\n\n"
        f"I am applying for the {title} position. {core_pitch} "
        f"Your description highlights {top_skills_str}, which align directly with my background. "
        f"I am comfortable collaborating remotely and communicating insights clearly to both technical and leadership stakeholders.\n\n"
        f"I would welcome the opportunity to discuss how I can contribute to {company}.\n\n"
        f"Sincerely,\n{u_name}"
        + (f"\n{contact_line}" if contact_line else "")
    )
    return resume_file, cover_note


def format_job_for_ui(job: dict, user_cfg: dict, is_custom: bool = False, custom_source_url: str = "") -> dict | None:
    title = job.get("title", "")
    description = job.get("description", "")
    title_lower = title.lower()
    full_text = f"{title_lower} {description.lower()}"

    if any(bad in title_lower for bad in EXCLUDED_TITLES):
        return None

    is_ok, reason, opp_bonus = check_remote_india_eligibility(job)
    if not is_custom:
        if not is_ok:
            return None
        title_hits = sum(1 for kw in TARGET_TITLES if _has_word(title_lower, [kw]))
        if title_hits == 0:
            return None
    else:
        if not is_ok and _has_word(f"{(job.get('location') or '').lower()} {title_lower}", NON_INDIA_LOCATIONS):
            return None
        reason = reason if is_ok else ("India/APAC eligible" if _has_word(full_text, INDIA_TERMS) else "International / Global")
        opp_bonus = opp_bonus if is_ok else 5

    matched_must = [kw for kw in MUST_HAVE_SKILLS if re.search(rf"\b{re.escape(kw)}\b", full_text)]
    matched_bonus = [kw for kw in BONUS_SKILLS if re.search(rf"\b{re.escape(kw)}\b", full_text)]

    if not is_custom:
        if len(matched_must) < MIN_MUST_HAVE_SKILLS or (len(matched_must) + len(matched_bonus)) < MIN_TOTAL_SKILLS:
            return None

    all_matched = matched_must + matched_bonus
    resume_file, cover_note = select_resume_and_note(job, all_matched, user_cfg)
    composite_score, title_score, skill_score, resume_overlap_score = compute_resume_ats_score(
        job, matched_must, matched_bonus, resume_file, user_cfg.get("resumes_dir", "")
    )

    if not is_custom and composite_score < MIN_COMPOSITE_SCORE:
        return None

    skills_chips = [{"name": s, "starred": True} for s in matched_must] + [
        {"name": s, "starred": False} for s in matched_bonus
    ]
    apply_url = job.get("url", "#")
    domain = extract_site_domain(apply_url)

    return {
        "id": f"job-{abs(hash(normalize_job_id(title, job.get('company', ''), apply_url))) % 10**9}",
        "title": title,
        "company": job.get("company", "Company"),
        "platform": job.get("source", "Custom Scrape"),
        "location": job.get("location", "Remote"),
        "regionTag": "india" if "india" in reason.lower() else "global",
        "regionLabel": reason,
        "applyUrl": apply_url,
        "siteDomain": domain,
        "customSourceUrl": custom_source_url,
        "description": description,
        "score": composite_score,
        "opportunityRank": round(composite_score + opp_bonus + (len(matched_must) * 1.5), 1),
        "skillsScore": f"{skill_score}/40",
        "titleScore": f"{title_score}/30",
        "seniorityScore": f"{resume_overlap_score}/30",
        "matchedSkills": skills_chips,
        "resumeFile": resume_file,
        "coverNote": cover_note,
        "applied": False,
        "appliedAt": "",
        "previouslyFiledSite": False,
    }


def ai_scrape_custom_url(target_url: str, user_cfg: dict) -> list[dict]:
    r = requests.get(target_url, headers=HEADERS, timeout=18)
    r.raise_for_status()
    raw_html = r.text
    domain = urllib.parse.urlparse(target_url).netloc.replace("www.", "")
    company_guess = domain.split(".")[0].capitalize() if domain else "Company"

    api_key = os.getenv("GEMINI_API_KEY")
    if genai and api_key:
        try:
            text_snippet = clean(raw_html)[:14000]
            client = genai.Client(api_key=api_key)
            prompt = (
                f"Extract up to 8 relevant open job roles (Operations, QA, Audit, Data/BI Analyst, Project Manager) "
                f"from this career page ({target_url}). Return ONLY a JSON array of objects with keys: "
                f"`title`, `company`, `location`, `description`, `url`.\n\nText:\n{text_snippet}"
            )
            resp = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=prompt,
                config={"response_mime_type": "application/json"},
            )
            items = json.loads(resp.text)
            if isinstance(items, list) and items:
                results = []
                for it in items:
                    formatted = format_job_for_ui({
                        "title": it.get("title", "Operations & Analytics Role"),
                        "company": it.get("company") or company_guess,
                        "location": it.get("location") or "International / Global",
                        "description": it.get("description") or it.get("title", ""),
                        "url": urllib.parse.urljoin(target_url, it.get("url") or target_url),
                        "source": f"AI Scrape ({domain})",
                        "is_remote_board": True,
                    }, user_cfg, is_custom=True, custom_source_url=target_url)
                    if formatted:
                        results.append(formatted)
                if results:
                    return results
        except Exception:
            pass

    links = re.findall(r'<a[^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>', raw_html, flags=re.I | re.S)
    discovered = []
    seen_titles = set()
    for href, inner in links:
        clean_title = clean(inner)
        if 8 <= len(clean_title) <= 100 and any(kw in clean_title.lower() for kw in TARGET_TITLES):
            if clean_title.lower() in seen_titles:
                continue
            seen_titles.add(clean_title.lower())
            formatted = format_job_for_ui({
                "title": clean_title,
                "company": company_guess,
                "location": "International / Global",
                "description": clean_title,
                "url": urllib.parse.urljoin(target_url, href),
                "source": f"Custom Scrape ({domain})",
                "is_remote_board": True,
            }, user_cfg, is_custom=True, custom_source_url=target_url)
            if formatted:
                discovered.append(formatted)
            if len(discovered) >= 8:
                break

    if not discovered:
        page_title_m = re.search(r"<title>(.*?)</title>", raw_html, flags=re.I | re.S)
        page_title = clean(page_title_m.group(1)) if page_title_m else f"{company_guess} Careers"
        fallback = format_job_for_ui({
            "title": f"{company_guess} — {page_title[:45]}",
            "company": company_guess,
            "location": "International / Global",
            "description": page_title,
            "url": target_url,
            "source": f"Custom Scrape ({domain})",
            "is_remote_board": True,
        }, user_cfg, is_custom=True, custom_source_url=target_url)
        if fallback:
            discovered.append(fallback)
    return discovered


# ==========================================
# 8. APP STATE & PARALLEL PIPELINE RUNNER
# ==========================================
INITIAL_CFG = load_user_config()
APP_STATE = {
    "user_config": dict(INITIAL_CFG),
    "available_resumes": list_user_resumes(INITIAL_CFG["resumes_dir"]),
    "filed_sites": {} if CLEAN_START else load_filed_sites(),
    "custom_sites": [] if CLEAN_START else load_saved_custom_sites(),
    "curated_portals": [{"name": n, "url": u} for n, u in CURATED_PORTALS],
    "pro_contact_email": PRO_CONTACT_EMAIL,
    "jobs": [],
    "email_alerts": [],
    "fetching_boards": False,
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
    for j in APP_STATE["jobs"]:
        matched_must = [s["name"] for s in j.get("matchedSkills", []) if s.get("starred")]
        matched_bonus = [s["name"] for s in j.get("matchedSkills", []) if not s.get("starred")]
        skills = matched_must + matched_bonus
        res_file, note = select_resume_and_note(j, skills, cfg)
        j["resumeFile"] = res_file
        j["coverNote"] = note
        comp, t_sc, s_sc, r_sc = compute_resume_ats_score(
            j, matched_must, matched_bonus, res_file, cfg.get("resumes_dir", "")
        )
        j["score"] = comp
        j["titleScore"] = f"{t_sc}/30"
        j["skillsScore"] = f"{s_sc}/40"
        j["seniorityScore"] = f"{r_sc}/30"


def fetch_all_14_boards_worker() -> None:
    with STATE_LOCK:
        if APP_STATE["fetching_boards"]:
            return
        APP_STATE["fetching_boards"] = True
        cfg_snapshot = dict(USER_CONFIG_INTERNAL)

    try:
        previously_applied = load_applied_history()
        filed_sites = load_filed_sites()

        fetchers = [
            ("Remotive", from_remotive),
            ("RemoteOK", from_remoteok),
            ("Jobicy", from_jobicy),
            ("Himalayas", from_himalayas),
            ("WorkingNomads", from_workingnomads),
            ("Freelancer.com", from_freelancer_com),
            ("Guru.com", from_guru),
            ("Truelancer", from_truelancer),
            ("Arbeitnow", from_arbeitnow),
            ("Remote.co", from_remoteco),
            ("Greenhouse", from_greenhouse),
            ("Lever", from_lever),
            ("Ashby", from_ashby),
            ("Workday", from_workday),
        ]

        all_raw = []
        with ThreadPoolExecutor(max_workers=8) as pool:
            future_map = {pool.submit(fn): name for name, fn in fetchers}
            for fut in as_completed(future_map):
                try:
                    items = fut.result()
                    all_raw.extend(items)
                except Exception:
                    pass

        seen = set()
        formatted_list = []
        for raw_job in all_raw:
            t = raw_job.get("title", "")
            c = raw_job.get("company", "")
            u = raw_job.get("url", "")
            dedup = (t.lower().strip(), c.lower().strip())
            if dedup in seen:
                continue
            seen.add(dedup)

            if (
                normalize_job_id(t, c, u) in previously_applied
                or normalize_job_id(t, c, "") in previously_applied
            ):
                continue

            item = format_job_for_ui(raw_job, cfg_snapshot, is_custom=False)
            if not item:
                continue
            if item.get("siteDomain") in filed_sites:
                item["previouslyFiledSite"] = True
            formatted_list.append(item)

        formatted_list.sort(key=lambda x: x["opportunityRank"], reverse=True)

        with STATE_LOCK:
            existing_custom = [j for j in APP_STATE["jobs"] if j.get("customSourceUrl")]
            APP_STATE["jobs"] = existing_custom + formatted_list
            sync_filed_flags_locked()
            update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])

        with STATE_LOCK:
            jobs_snapshot = list(APP_STATE["jobs"])
            cfg_now = dict(USER_CONFIG_INTERNAL)
        alerts = check_company_email_replies(jobs_snapshot, cfg_now)
        if alerts:
            with STATE_LOCK:
                APP_STATE["email_alerts"] = alerts
    finally:
        with STATE_LOCK:
            APP_STATE["fetching_boards"] = False


def email_monitor_loop() -> None:
    while True:
        time.sleep(300)
        with STATE_LOCK:
            jobs_snapshot = list(APP_STATE["jobs"])
            cfg_now = dict(USER_CONFIG_INTERNAL)
        alerts = check_company_email_replies(jobs_snapshot, cfg_now)
        if alerts:
            with STATE_LOCK:
                APP_STATE["email_alerts"] = alerts


# ==========================================
# 9. UNIFIED MOBILE + PC PWA HTML UI
# ==========================================
DASHBOARD_HTML = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0" />
  <meta name="theme-color" content="#0f172a" />
  <link rel="manifest" href="/manifest.json" />
  <link rel="icon" type="image/png" sizes="192x192" href="/icon-192.png" />
  <link rel="apple-touch-icon" href="/icon-192.png" />
  <title>JobHunter AI App (PC & Mobile)</title>
  <style>
    :root {
      --bg-page: #f4f6f9;
      --bg-card: #ffffff;
      --text-main: #1e293b;
      --text-muted: #64748b;
      --border-light: #e2e8f0;
      --primary-blue: #2563eb;
      --primary-blue-hover: #1d4ed8;
      --applied-green: #16a34a;
      --applied-green-hover: #15803d;
      --teal-resume: #0f766e;
      --teal-resume-hover: #115e59;
      --amber-btn: #d97706;
    }
    * { box-sizing: border-box; margin: 0; padding: 0; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; }
    body { background: var(--bg-page); color: var(--text-main); padding: 16px; line-height: 1.45; }
    .container { max-width: 1200px; margin: 0 auto; }
    header { display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 12px; margin-bottom: 14px; }
    .brand-left { display: flex; align-items: center; gap: 14px; flex: 1 1 520px; }
    .logo-frame { width: 84px; height: 84px; border-radius: 16px; overflow: hidden; background: #0f172a; flex-shrink: 0; display: block; padding: 0; box-shadow: 0 3px 10px rgba(15, 23, 42, 0.16); }
    .app-logo { width: 100%; height: 100%; object-fit: cover; display: block; transform: scale(1.25); }
    header h1 { font-size: 1.25rem; font-weight: 800; color: #0f172a; margin-bottom: 2px; }
    header p { font-size: 0.82rem; color: var(--text-muted); }
    .header-meta { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; }
    .lan-badge { background: #e0f2fe; color: #0369a1; border: 1px solid #bae6fd; padding: 5px 10px; border-radius: 8px; font-size: 0.78rem; font-weight: 600; }
    .privacy-link { color: #0f172a; font-size: 0.78rem; font-weight: 600; text-decoration: none; background: #fff; border: 1px solid #cbd5e1; padding: 5px 10px; border-radius: 8px; }
    .privacy-link:hover { background: #f8fafc; }

    .profile-launcher-bar {
      display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px;
      background: #0f172a; color: #f8fafc; border-radius: 10px; padding: 12px 16px; margin-bottom: 14px;
      box-shadow: 0 3px 10px rgba(15, 23, 42, 0.14);
    }
    .profile-summary-strip { font-size: 0.81rem; color: #cbd5e1; }
    .profile-summary-strip strong { color: #ffffff; }
    .btn-profile-dark {
      background: #1e293b; color: #ffffff; border: 1px solid #475569; padding: 9px 15px;
      border-radius: 8px; font-size: 0.84rem; font-weight: 700; cursor: pointer;
      display: inline-flex; align-items: center; gap: 7px; transition: 0.15s;
    }
    .btn-profile-dark:hover { background: #334155; border-color: #38bdf8; }

    .alert-banner { display: none; background: #fef2f2; border: 2px solid #ef4444; border-radius: 10px; padding: 12px 16px; margin-bottom: 14px; color: #7f1d1d; }
    .alert-banner.visible { display: block; }
    .alert-banner h3 { font-size: 0.95rem; font-weight: 800; margin-bottom: 6px; color: #b91c1c; }
    .alert-item { font-size: 0.83rem; padding: 8px 0; border-top: 1px solid #fecaca; display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 8px; }
    .alert-links { display: flex; flex-wrap: wrap; gap: 6px; }
    .alert-link-btn { display: inline-flex; align-items: center; gap: 4px; padding: 4px 10px; border-radius: 6px; font-size: 0.76rem; font-weight: 700; text-decoration: none; }
    .alert-jd-btn { background: #1d4ed8; color: #fff; }
    .alert-jd-btn:hover { background: #1e40af; }
    .alert-res-btn { background: #0f766e; color: #fff; }
    .alert-res-btn:hover { background: #115e59; }

    .card { background: var(--bg-card); border: 1px solid var(--border-light); border-radius: 10px; padding: 14px 16px; box-shadow: 0 1px 2px rgba(0,0,0,0.04); margin-bottom: 14px; }
    .card h2 { font-size: 0.95rem; font-weight: 700; margin-bottom: 10px; color: #0f172a; }
    .grid-panels { display: grid; grid-template-columns: 1.25fr 0.75fr; gap: 14px; margin-bottom: 14px; }
    .grid-panels .card { margin-bottom: 0; }
    @media (max-width: 860px) { .grid-panels { grid-template-columns: 1fr; } }

    .profile-grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 10px; margin-bottom: 10px; }
    .field-wrap { display: flex; flex-direction: column; gap: 4px; }
    .field-wrap label { font-size: 0.72rem; font-weight: 700; color: var(--text-muted); text-transform: uppercase; }
    .meta-line { font-size: 0.8rem; color: #334155; margin-bottom: 5px; }
    .meta-line strong { color: #0f172a; }

    .input-group { display: flex; gap: 8px; flex-wrap: wrap; margin-bottom: 8px; }
    input[type="text"], input[type="url"], input[type="email"], select {
      padding: 7px 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 0.83rem; background: #fff; outline: none; flex: 1; min-width: 140px;
    }
    .upload-zone {
      border: 1px dashed #94a3b8; background: #f8fafc; border-radius: 8px; padding: 10px 12px; margin-top: 8px;
    }
    .upload-btn-row { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 6px; align-items: center; }
    .btn { border: none; padding: 8px 13px; border-radius: 6px; font-size: 0.82rem; font-weight: 600; cursor: pointer; transition: 0.15s; white-space: nowrap; text-decoration: none; display: inline-flex; align-items: center; justify-content: center; gap: 5px; }
    .btn:disabled { opacity: 0.55; cursor: not-allowed; }
    .btn-blue { background: var(--primary-blue); color: #fff; }
    .btn-blue:hover { background: var(--primary-blue-hover); }
    .btn-green { background: var(--applied-green); color: #fff; }
    .btn-green:hover { background: var(--applied-green-hover); }
    .btn-dark { background: #0f172a; color: #fff; }
    .btn-dark:hover { background: #1e293b; }
    .btn-amber { background: var(--amber-btn); color: #fff; }
    .btn-amber:hover { background: #b45309; }
    .btn-indigo { background: #4338ca; color: #fff; }
    .btn-indigo:hover { background: #3730a3; }
    .btn-emerald { background: #047857; color: #fff; }
    .btn-emerald:hover { background: #065f46; }
    .btn-outline { background: #fff; color: var(--text-main); border: 1px solid #cbd5e1; }
    .btn-outline:hover { background: #f8fafc; }
    .btn-row { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 8px; align-items: center; }
    .btn-col { display: flex; flex-direction: column; gap: 8px; align-items: stretch; }
    .pro-tools-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; }
    @media (max-width: 520px) { .pro-tools-grid { grid-template-columns: 1fr; } }

    .pro-badge { background: #fef08a; color: #854d0e; font-size: 0.65rem; font-weight: 800; padding: 1px 6px; border-radius: 999px; letter-spacing: 0.4px; }
    .portal-toolbar { display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 6px; }
    .select-all-lbl { display: inline-flex; align-items: center; gap: 5px; font-size: 0.75rem; font-weight: 600; color: #334155; cursor: pointer; }
    .portal-check-chip { display: inline-flex; align-items: center; gap: 5px; font-size: 0.75rem; font-weight: 600; background: #eff6ff; border: 1px solid #bfdbfe; color: #1d4ed8; padding: 4px 10px; border-radius: 999px; cursor: pointer; user-select: none; transition: 0.15s; }
    .portal-check-chip:has(input:checked) { background: #dbeafe; border-color: #2563eb; color: #1e3a8a; }
    .portal-check-chip input[type="checkbox"] { cursor: pointer; accent-color: #2563eb; }
    .portal-ext-link { color: inherit; text-decoration: none; font-weight: 700; }
    .portal-ext-link:hover { text-decoration: underline; }

    .site-chips { display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 10px; }
    .site-chip { display: inline-flex; align-items: center; gap: 6px; font-size: 0.75rem; background: #f1f5f9; border: 1px solid #cbd5e1; padding: 3px 9px; border-radius: 999px; color: #1e293b; }
    .site-chip button { background: #ef4444; color: #fff; border: none; border-radius: 50%; width: 16px; height: 16px; font-size: 0.7rem; line-height: 1; cursor: pointer; font-weight: 700; }

    .filter-bar { background: var(--bg-card); border: 1px solid var(--border-light); border-radius: 10px; padding: 12px 16px; margin-bottom: 14px; display: flex; flex-wrap: wrap; align-items: center; gap: 10px; }
    .status-pill { background: #f1f5f9; color: #334155; font-size: 0.78rem; font-weight: 600; padding: 4px 10px; border-radius: 999px; }

    .table-card { background: var(--bg-card); border: 1px solid var(--border-light); border-radius: 10px; overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; text-align: left; }
    th { background: #f8fafc; color: var(--text-muted); font-size: 0.73rem; text-transform: uppercase; padding: 12px 14px; border-bottom: 1px solid var(--border-light); }
    td { padding: 14px; border-bottom: 1px solid var(--border-light); vertical-align: top; font-size: 0.84rem; }
    tr.row-applied { background: #f0fdf4; }

    .role-title { font-size: 0.96rem; font-weight: 700; color: #0f172a; text-decoration: none; display: block; margin-bottom: 2px; }
    .role-title:hover { color: var(--primary-blue); text-decoration: underline; }
    .meta { font-size: 0.79rem; color: var(--text-muted); margin-bottom: 6px; }
    .badge-loc { display: inline-block; background: #ecfdf5; color: #047857; border: 1px solid #a7f3d0; font-size: 0.72rem; font-weight: 600; padding: 2px 7px; border-radius: 5px; margin-right: 4px; margin-bottom: 4px; }
    .badge-tag { display: inline-block; background: #eff6ff; color: #1d4ed8; border: 1px solid #bfdbfe; font-size: 0.72rem; font-weight: 600; padding: 2px 7px; border-radius: 999px; margin-right: 4px; margin-bottom: 4px; }
    .badge-filed { display: inline-block; background: #fef3c7; color: #92400e; border: 1px solid #fcd34d; font-size: 0.72rem; font-weight: 700; padding: 2px 7px; border-radius: 5px; margin-bottom: 4px; }

    .score-big { font-size: 1.15rem; font-weight: 800; color: #15803d; }
    .score-big.low { color: #b91c1c; }
    .score-sub { font-size: 0.7rem; color: var(--text-muted); margin-top: 2px; }
    .progress-bar { width: 96px; height: 6px; background: #e2e8f0; border-radius: 999px; margin-top: 5px; overflow: hidden; }
    .progress-fill { height: 100%; background: #16a34a; }
    .progress-fill.low { background: #ef4444; }
    .btn-ats-tailor {
      margin-top: 7px; background: #fef2f2; color: #b91c1c; border: 1px solid #fca5a5;
      padding: 5px 8px; border-radius: 6px; font-size: 0.72rem; font-weight: 700; cursor: pointer;
      display: inline-flex; align-items: center; gap: 4px; transition: 0.15s;
    }
    .btn-ats-tailor:hover { background: #fee2e2; border-color: #ef4444; }

    .skill-chip { display: inline-block; font-size: 0.73rem; padding: 2px 7px; border-radius: 4px; background: #f1f5f9; margin: 2px; }
    .skill-chip.star { background: #eff6ff; color: #1d4ed8; font-weight: 600; }

    .actions-stack { display: flex; flex-direction: column; gap: 6px; min-width: 235px; }
    .btn-resume { background: var(--teal-resume); color: #fff; border: none; padding: 6px 10px; border-radius: 6px; font-size: 0.76rem; font-weight: 600; display: inline-flex; align-items: center; justify-content: space-between; gap: 6px; cursor: pointer; text-align: left; text-decoration: none; transition: background 0.15s; }
    .btn-resume:hover { background: var(--teal-resume-hover); }
    .btn-resume.missing { background: #64748b; }
    .action-row { display: flex; gap: 6px; }
    .btn-apply { flex: 2; background: var(--primary-blue); color: #fff; border: none; padding: 8px 12px; border-radius: 6px; font-size: 0.83rem; font-weight: 700; cursor: pointer; transition: background 0.2s; }
    .btn-apply:hover { background: var(--primary-blue-hover); }
    .btn-apply.applied { background: var(--applied-green); }
    .btn-apply.applied:hover { background: var(--applied-green-hover); }
    .btn-autofill-prompt { background: #fffbeb; color: #92400e; border: 1px solid #f59e0b; padding: 5px 8px; border-radius: 6px; font-size: 0.75rem; font-weight: 600; cursor: pointer; text-align: left; }

    .modal-backdrop { display: none; position: fixed; inset: 0; background: rgba(15,23,42,0.6); align-items: center; justify-content: center; padding: 16px; z-index: 50; }
    .modal-backdrop.open { display: flex; }
    .modal-box { background: #fff; border-radius: 12px; max-width: 680px; width: 100%; padding: 20px; max-height: 90vh; overflow-y: auto; box-shadow: 0 10px 25px rgba(15,23,42,0.25); }
    .modal-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px; border-bottom: 1px solid var(--border-light); padding-bottom: 8px; }
    .modal-header h3 { font-size: 1.02rem; font-weight: 800; color: #0f172a; }
    .modal-box pre { background: #f8fafc; border: 1px solid var(--border-light); padding: 12px; border-radius: 6px; white-space: pre-wrap; font-size: 0.82rem; margin: 10px 0; max-height: 360px; overflow-y: auto; }
    .pro-contact-box { background: #f0f9ff; border: 1px solid #bae6fd; color: #0c4a6e; border-radius: 8px; padding: 12px 14px; font-size: 0.84rem; margin: 10px 0 14px; }
    .pro-price-pill { display: inline-block; background: #dcfce7; color: #166534; border: 1px solid #86efac; font-weight: 800; font-size: 0.85rem; padding: 3px 10px; border-radius: 999px; margin-bottom: 8px; }
    .toast { position: fixed; bottom: 16px; right: 16px; background: #0f172a; color: #fff; padding: 9px 14px; border-radius: 8px; font-size: 0.82rem; opacity: 0; pointer-events: none; transition: opacity 0.2s; z-index: 60; }
    .toast.show { opacity: 1; }
  </style>
</head>
<body>
<div class="container">
  <header>
    <div class="brand-left">
      <div class="logo-frame">
        <img src="/icon-192.png" alt="JobHunter AI Logo" class="app-logo" width="192" height="192" />
      </div>
      <div>
        <h1>JobHunter AI App (PC &amp; Mobile)</h1>
        <p><strong>Stop losing track of opportunities!</strong> Still job hunting the old-fashioned way? Apply smarter, automate the boring stuff, track every opportunity, and stay one step ahead—all with one app!</p>
      </div>
    </div>
    <div class="header-meta">
      <div class="lan-badge" title="Current live web or LAN address for accessing this app from PC or mobile">Live URL: __MOBILE_URL__</div>
      <a class="privacy-link" href="/privacy" title="Read the JobHunter AI Privacy Policy">Privacy Policy</a>
    </div>
  </header>

  <!-- Dark Button Bar to Open User Profile & Resume Data Entry Modal -->
  <section class="profile-launcher-bar">
    <button type="button" class="btn-profile-dark" id="openProfileModalBtn" title="Open pop-up form to enter your personal profile details and upload resume files">
      &#9881;&#65039; User Profile &amp; Resume Data Entry
    </button>
    <div class="profile-summary-strip" id="profileSummaryStrip">
      <strong>Profile:</strong> Not configured yet &bull; <strong>Resumes:</strong> None uploaded
    </div>
  </section>

  <!-- Company Email Reply Alert Banner -->
  <section class="alert-banner" id="emailAlertBanner">
    <h3>&#128233; Company Reply Alert! New Response(s) Detected in Your Inbox</h3>
    <div id="emailAlertList"></div>
  </section>

  <div class="grid-panels">
    <!-- Left Card: Custom Site Scraper + Top 10 Curated Portals -->
    <section class="card">
      <h2>&#127760; Custom Site Scraper &amp; Top 10 Job Portals</h2>
      <div class="input-group">
        <input type="url" id="customSiteUrl" title="Paste any company career page URL to scrape and score open roles" placeholder="Paste any career page URL (e.g. https://jobs.ashbyhq.com/zapier)" />
        <button type="button" class="btn btn-blue" id="addSiteBtn" title="Scrape open jobs from the pasted career URL and compute ATS match scores">Scrape &amp; Score</button>
      </div>
      <div class="portal-toolbar">
        <span class="meta-line" style="margin-bottom:0;"><strong>Tick Job Portals to Select (Top 10):</strong></span>
        <label class="select-all-lbl" title="Select or deselect all top 10 job portals">
          <input type="checkbox" id="selectAllPortals" /> Select All
        </label>
      </div>
      <div class="site-chips" id="portalLinks"></div>
      <div class="site-chips" id="siteChips"></div>
      <div class="meta-line"><strong>Previously Filed Sites Saved:</strong> <span id="filedSitesCount">0</span> site(s) ready for repeat auto-fill</div>
      <div class="meta-line"><strong>Session Rule:</strong> Applied jobs turn green now and automatically clear when you close/reopen the browser.</div>
      <div class="field-wrap" style="margin-bottom:8px;">
        <label for="disciplineKeyword">Discipline / Role Keyword (Optional filter for fetched site roles)</label>
        <input
          type="text"
          id="disciplineKeyword"
          title="Filter displayed roles by keyword such as Data Analyst, QA, Audit, Power BI, or Operations"
          placeholder="e.g. Data Analyst, QA, Audit, Power BI, Operations..."
        />
      </div>
      <div class="btn-row">
        <button type="button" class="btn btn-blue" id="fetchSelectedPortalsBtn" title="Fetch and score job listings from all ticked portals above">Fetch Selected Sites</button>
      </div>
    </section>

    <!-- Right Card: Email Reply Monitor, PRO Prep Tools, Excel Tracker & Bookmarklet -->
    <section class="card">
      <h2>&#128232; Reply Monitor, Prep Tools &amp; Tracker</h2>
      <div class="btn-col">
        <button type="button" class="btn btn-dark" id="checkRepliesBtn" title="Scan your Gmail inbox for replies from companies you applied to (PRO — Rs 99 / $1)">
          &#128269; Check Company Email Replies Now <span class="pro-badge">PRO</span>
        </button>
        <div class="pro-tools-grid">
          <button type="button" class="btn btn-outline" id="globalJdBtn" title="Inspect structured Job Description breakdown and key requirements (PRO — Rs 99 / $1)">
            &#128196; JD <span class="pro-badge">PRO</span>
          </button>
          <button type="button" class="btn btn-indigo" id="globalInterviewPrepBtn" title="Generate tailored STAR-method interview prep questions from your resume and JD (PRO — Rs 99 / $1)">
            &#127919; Interview Prep <span class="pro-badge">PRO</span>
          </button>
          <button type="button" class="btn btn-emerald" id="globalMockTestBtn" title="Generate a role-specific Mock Test with answer key to crack your interview (PRO — Rs 99 / $1)">
            &#128221; Mock Test <span class="pro-badge">PRO</span>
          </button>
        </div>
        <button type="button" class="btn btn-amber" id="openExcelBtn" title="Open or export your auto-synced Excel job application tracker with bulleted JDs and links (PRO — Rs 99 / $1)">
          &#128202; Open Excel Tracker <span class="pro-badge">PRO</span>
        </button>
        <a class="btn btn-outline" id="bookmarkletLink" href="#" title="Drag this button to your browser bookmarks bar for 1-click profile auto-fill on external job forms">
          &#9889; Form Auto-Fill Bookmarklet
        </a>
      </div>
    </section>
  </div>

  <!-- Filter Bar -->
  <section class="filter-bar">
    <input type="text" id="searchInput" title="Search jobs by title, company name, or matched skill" placeholder="Filter title, company, skill..." />
    <select id="regionFilter" style="max-width:230px;" title="Filter job listings by location eligibility (All, India/APAC, or Global)">
      <option value="all">All Opportunities</option>
      <option value="india">India / APAC</option>
      <option value="global">International / Global</option>
    </select>
    <label class="select-all-lbl" style="white-space:nowrap;" title="Show only jobs you have not marked as Applied yet">
      <input type="checkbox" id="unappliedOnlyToggle" checked /> Unapplied Only
    </label>
    <button type="button" class="btn btn-outline" id="resetFiltersBtn" style="padding:5px 10px; font-size:0.76rem;" title="Clear all search, region, and keyword filters">Reset Filters</button>
    <span class="status-pill" id="countPill" title="Count of unapplied and currently displayed job opportunities">0 unapplied (0 total)</span>
  </section>

  <!-- Jobs Table -->
  <section class="table-card">
    <table>
      <thead>
        <tr>
          <th>Role &amp; Platform</th>
          <th>ATS Score</th>
          <th>Matched Skills</th>
          <th>Resume &amp; Actions</th>
        </tr>
      </thead>
      <tbody id="jobsBody"></tbody>
    </table>
  </section>
</div>

<!-- User Profile & Resume Data Entry Pop-up Modal -->
<div class="modal-backdrop" id="profileModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3>&#9881;&#65039; User Profile &amp; Resume Data Entry</h3>
      <button type="button" class="btn btn-outline" id="closeProfileModalTopBtn" style="padding:4px 9px;" title="Close profile settings pop-up">&times;</button>
    </div>
    <div class="profile-grid">
      <div class="field-wrap">
        <label>Full Name</label>
        <input type="text" id="cfgName" title="Enter your full name for cover notes and form auto-fill" placeholder="Your Full Name" />
      </div>
      <div class="field-wrap">
        <label>Email Address</label>
        <input type="email" id="cfgEmail" title="Enter your email address for cover notes, auto-fill, and company reply alerts" placeholder="you@gmail.com" />
      </div>
      <div class="field-wrap">
        <label>Phone Number</label>
        <input type="text" id="cfgPhone" title="Enter your phone number for cover notes and form auto-fill" placeholder="+91 9876543210" />
      </div>
      <div class="field-wrap">
        <label>LinkedIn URL</label>
        <input type="url" id="cfgLinkedin" title="Enter your LinkedIn profile URL" placeholder="https://linkedin.com/in/yourprofile" />
      </div>
      <div class="field-wrap">
        <label>Location</label>
        <input type="text" id="cfgLocation" title="Enter your preferred city, state, or country (empty by default)" placeholder="" />
      </div>
      <div class="field-wrap">
        <label>Resumes Folder Path (Optional)</label>
        <input type="text" id="cfgResumesDir" title="Optional local folder path containing your resumes for automatic matching" placeholder="Optional local folder path" />
      </div>
    </div>

    <div class="upload-zone">
      <div class="field-wrap">
        <label>Upload Resume File(s) Directly (.pdf, .doc, .docx, .txt)</label>
      </div>
      <div class="upload-btn-row">
        <input type="file" id="directResumeFilesInput" multiple accept=".pdf,.doc,.docx,.txt" style="display:none;" />
        <button type="button" class="btn btn-blue" id="pickResumeFilesBtn" title="Select and upload one or more resume files directly from your device">
          &#128196; Upload Resume File(s)
        </button>
      </div>
      <div class="meta-line" style="margin-top:8px; margin-bottom:0;">
        <strong>Available Resumes:</strong> <span id="detectedResumesText">None uploaded yet</span>
      </div>
    </div>

    <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:14px;">
      <button type="button" class="btn btn-outline" id="cancelProfileModalBtn" title="Close without saving changes">Cancel</button>
      <button type="button" class="btn btn-green" id="saveConfigBtn" title="Save your profile details and refresh ATS resume matching scores">&#128190; Save</button>
    </div>
  </div>
</div>

<!-- Info / Tailored ATS Resume Modal -->
<div class="modal-backdrop" id="infoModal">
  <div class="modal-box">
    <div class="modal-header">
      <h3 id="modalTitle">Details</h3>
      <button type="button" class="btn btn-outline" id="closeModalTopBtn" style="padding:4px 9px;" title="Close dialog">&times;</button>
    </div>

    <!-- Comparative ATS Score & Optional Skill Injection Box (shown only for Tailored ATS Resume) -->
    <div id="atsCompareBox" style="display:none; background:#f8fafc; border:1px solid #cbd5e1; border-radius:8px; padding:12px; margin-bottom:10px; font-size:0.82rem;">
      <div style="display:flex; flex-wrap:wrap; justify-content:space-between; gap:8px; margin-bottom:8px;">
        <div><strong>Uploaded Resume (<span id="atsOrigFile"></span>):</strong> <span id="atsOrigScore" style="color:#b91c1c; font-weight:800;"></span></div>
        <div><strong>New Tailored ATS Score:</strong> <span id="atsNewScore" style="color:#15803d; font-weight:800;"></span></div>
      </div>
      <div id="atsGapNotice" style="background:#fffbeb; border:1px solid #fcd34d; color:#92400e; padding:8px 10px; border-radius:6px; margin-bottom:8px;">
        <strong>Missing JD Keywords Detected:</strong> <span id="atsMissingSkillsText"></span>
      </div>
      <label style="display:flex; align-items:flex-start; gap:8px; cursor:pointer; font-weight:600; color:#0f172a;">
        <input type="checkbox" id="injectRecSkillsToggle" style="margin-top:3px;" />
        <span>
          Insert recommended JD skills into resume to maximize ATS match (<span id="atsBoostedTarget"></span>)
          <br/><small style="color:#b91c1c; font-weight:600;">&#9888;&#65039; Interview Caution: Only enable if you genuinely possess or can confidently defend these skills in an interview.</small>
        </span>
      </label>
    </div>

    <pre id="modalBody"></pre>
    <div style="display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;">
      <button type="button" class="btn btn-green" id="downloadModalBtn" style="display:none;" title="Download this tailored ATS resume as a text file">&#11015;&#65039; Download Resume</button>
      <button type="button" class="btn btn-outline" id="copyModalBtn" title="Copy the text shown above to your clipboard">&#128203; Copy</button>
      <button type="button" class="btn btn-dark" id="closeModalBtn" title="Close this window">Close</button>
    </div>
  </div>
</div>

<!-- PRO Inquiry Modal (Rs 99 / $1 for All PRO Features) -->
<div class="modal-backdrop" id="upgradeModal">
  <div class="modal-box">
    <h3 id="upgradeTitle">&#128640; Unlock All PRO Features</h3>
    <p id="upgradeDesc" style="font-size:0.86rem; color:#334155; margin-top:8px;"></p>
    <div class="pro-contact-box">
      <div class="pro-price-pill">All PRO Features Bundle: &#8377;99 / $1 One-Time</div>
      <p style="margin-bottom:8px;">
        Includes <strong>Company Email Reply Monitor</strong>, <strong>JD Analyzer</strong>, <strong>Interview Prep</strong>, <strong>Mock Test to Crack</strong>, and <strong>Excel Tracker</strong>.
      </p>
      <p>
        Interested in upgrading? Send an email to <strong id="proEmailDisplay">becalm4now@gmail.com</strong>
        <button type="button" class="btn btn-outline" id="copyProEmailBtn" style="padding:4px 9px; font-size:0.75rem; margin-left:6px;" title="Copy support email address to clipboard">Copy Email</button>
      </p>
      <p style="margin-top:8px; font-size:0.81rem;">
        The payment UPI ID for <strong>&#8377;99 / $1</strong> will be shared directly with interested parties who write in—once payment confirmation is received, the upgraded PRO version of the app will be sent to you.
      </p>
    </div>
    <div style="display:flex;justify-content:flex-end;gap:8px;flex-wrap:wrap;">
      <button type="button" class="btn btn-outline" id="closeUpgradeBtn" title="Close PRO upgrade dialog">Close</button>
      <a class="btn btn-blue" id="proMailtoLink" href="mailto:becalm4now@gmail.com?subject=JobHunter%20AI%20All%20PRO%20Features%20(Rs%2099%20%2F%20%241)" title="Open your email client to request the Rs 99 / $1 All PRO upgrade">Send Email &#9993;</a>
    </div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
let state = {
  user_config: {},
  available_resumes: [],
  jobs: [],
  custom_sites: [],
  curated_portals: [],
  pro_contact_email: "becalm4now@gmail.com",
  filed_sites: {},
  email_alerts: [],
  fetching_boards: false
};
let selectedPortals = new Set();
let portalsInitialized = false;
let lastAlertCount = 0;
let configHydrated = false;
let currentModalDownloadFilename = "";
let atsTailorCache = null;

window.addEventListener("pagehide", () => {
  try {
    navigator.sendBeacon("/api/browser-closed", new Blob(["{}"], { type: "application/json" }));
  } catch {}
});

function showToast(msg) {
  const t = document.getElementById("toast");
  t.textContent = msg;
  t.classList.add("show");
  setTimeout(() => t.classList.remove("show"), 3000);
}

function esc(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

async function copyTextSafe(text) {
  if (!text) return false;
  try {
    if (navigator.clipboard && window.isSecureContext) {
      await navigator.clipboard.writeText(text);
      return true;
    }
  } catch {}
  try {
    const ta = document.createElement("textarea");
    ta.value = text;
    ta.style.position = "fixed";
    ta.style.opacity = "0";
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand("copy");
    document.body.removeChild(ta);
    return ok;
  } catch {
    return false;
  }
}

function openInfoModal(title, bodyText, downloadFilename = "", atsData = null) {
  document.getElementById("modalTitle").textContent = title;
  document.getElementById("modalBody").textContent = bodyText;
  currentModalDownloadFilename = downloadFilename;
  atsTailorCache = atsData;

  const compareBox = document.getElementById("atsCompareBox");
  if (atsData) {
    compareBox.style.display = "block";
    document.getElementById("atsOrigFile").textContent = atsData.resume_file || "Base Resume";
    document.getElementById("atsOrigScore").textContent = `${Number(atsData.orig_score).toFixed(1)}%`;
    document.getElementById("atsNewScore").textContent = `${Number(atsData.truthful_score).toFixed(1)}% (Strictly Truthful)`;
    document.getElementById("atsBoostedTarget").textContent = `${Number(atsData.boosted_score).toFixed(1)}%`;
    const missingList = atsData.recommended_skills || [];
    document.getElementById("atsMissingSkillsText").textContent = missingList.length
      ? missingList.join(", ")
      : "None — all core JD keywords are already in your resume!";
    const toggle = document.getElementById("injectRecSkillsToggle");
    toggle.checked = false;
    toggle.disabled = missingList.length === 0;
  } else {
    compareBox.style.display = "none";
  }

  const dlBtn = document.getElementById("downloadModalBtn");
  dlBtn.style.display = downloadFilename ? "inline-flex" : "none";
  document.getElementById("infoModal").classList.add("open");
}

document.getElementById("injectRecSkillsToggle").addEventListener("change", (e) => {
  if (!atsTailorCache) return;
  const useBoosted = e.target.checked;
  document.getElementById("modalBody").textContent = useBoosted
    ? atsTailorCache.boosted_resume
    : atsTailorCache.truthful_resume;
  document.getElementById("atsNewScore").textContent = useBoosted
    ? `${Number(atsTailorCache.boosted_score).toFixed(1)}% (+Recommended Skills)`
    : `${Number(atsTailorCache.truthful_score).toFixed(1)}% (Strictly Truthful)`;
});

function openUpgradeModal(featureLabel) {
  const contactEmail = state.pro_contact_email || "becalm4now@gmail.com";
  document.getElementById("upgradeTitle").textContent = `🚀 ${featureLabel} — All PRO Access (₹99 / $1)`;
  document.getElementById("upgradeDesc").textContent =
    `"${featureLabel}" is included in the All PRO Features package for just ₹99 / $1.`;
  document.getElementById("proEmailDisplay").textContent = contactEmail;
  const subj = encodeURIComponent(`JobHunter AI All PRO Upgrade (Rs 99 / $1) — ${featureLabel}`);
  const body = encodeURIComponent(`Hi,\n\nI am interested in the All PRO Features upgrade (Rs 99 / $1) in JobHunter AI (including ${featureLabel}). Please share the payment UPI ID.\n`);
  document.getElementById("proMailtoLink").href = `mailto:${encodeURIComponent(contactEmail)}?subject=${subj}&body=${body}`;
  document.getElementById("upgradeModal").classList.add("open");
}

function buildBookmarkletUri(cfg) {
  const P = {
    name: cfg.name || "",
    first_name: cfg.first_name || "",
    last_name: cfg.last_name || "",
    email: cfg.email || "",
    phone: cfg.phone || "",
    linkedin: cfg.linkedin || "",
    full_location: cfg.full_location || ""
  };
  const code = `(function(){var P=${JSON.stringify(P)};function run(){var setVal=function(el,val){if(!el||!val||el.value)return;var proto=el.tagName==='TEXTAREA'?HTMLTextAreaElement.prototype:HTMLInputElement.prototype;var setter=Object.getOwnPropertyDescriptor(proto,'value');if(setter&&setter.set)setter.set.call(el,val);else el.value=val;el.dispatchEvent(new Event('input',{bubbles:true}));el.dispatchEvent(new Event('change',{bubbles:true}));};var inputs=Array.from(document.querySelectorAll('input:not([type=hidden]):not([type=file]):not([type=submit]):not([type=checkbox]):not([type=radio]),textarea'));var filled=0;for(var i=0;i<inputs.length;i++){var el=inputs[i];var lbl=(el.labels&&el.labels[0]?el.labels[0].innerText:'')+' '+(el.getAttribute('aria-label')||'')+' '+(el.placeholder||'')+' '+(el.name||'')+' '+(el.id||'');var k=lbl.toLowerCase();if(k.indexOf('first')!==-1&&k.indexOf('name')!==-1){setVal(el,P.first_name);filled++;}else if(k.indexOf('last')!==-1&&k.indexOf('name')!==-1){setVal(el,P.last_name);filled++;}else if((k.indexOf('full name')!==-1||k==='name'||k.indexOf('your name')!==-1)&&k.indexOf('company')===-1){setVal(el,P.name);filled++;}else if(k.indexOf('email')!==-1){setVal(el,P.email);filled++;}else if(k.indexOf('phone')!==-1||k.indexOf('mobile')!==-1){setVal(el,P.phone);filled++;}else if(k.indexOf('linkedin')!==-1){setVal(el,P.linkedin);filled++;}else if(k.indexOf('location')!==-1||k.indexOf('city')!==-1){setVal(el,P.full_location);filled++;}}alert('Auto-filled '+filled+' field(s). Please attach your resume and review before submitting!');}run();})();`;
  return "javascript:" + encodeURIComponent(code);
}

function playAlertTone() {
  try {
    const AudioCtx = window.AudioContext || window.webkitAudioContext;
    if (!AudioCtx) return;
    const ctx = new AudioCtx();
    const osc = ctx.createOscillator();
    osc.type = "sine";
    osc.frequency.setValueAtTime(880, ctx.currentTime);
    osc.connect(ctx.destination);
    osc.start();
    osc.stop(ctx.currentTime + 0.25);
  } catch {}
}

async function fetchState() {
  const res = await fetch("/api/state", { cache: "no-store" });
  state = await res.json();
  renderAll();
}

function matchesRegionFilter(job, reg) {
  if (reg === "all") return true;
  const loc = String(job.location || "").toLowerCase();
  const label = String(job.regionLabel || "").toLowerCase();
  const tag = String(job.regionTag || "").toLowerCase();
  const isIndia =
    tag === "india" ||
    label.includes("india") ||
    /\b(india|hyderabad|bengaluru|bangalore|mumbai|pune|chennai|delhi|ncr|gurgaon|gurugram|noida|kolkata|apac)\b/.test(loc);

  if (reg === "india") return isIndia;
  if (reg === "global") {
    return !isIndia || /\b(international|global|worldwide|remote|anywhere)\b/.test(`${loc} ${label}`);
  }
  return true;
}

function renderAll() {
  const cfg = state.user_config || {};
  if (!configHydrated) {
    document.getElementById("cfgName").value = cfg.name || "";
    document.getElementById("cfgEmail").value = cfg.email || "";
    document.getElementById("cfgPhone").value = cfg.phone || "";
    document.getElementById("cfgLinkedin").value = cfg.linkedin || "";
    document.getElementById("cfgLocation").value = cfg.full_location || "";
    document.getElementById("cfgResumesDir").value = cfg.resumes_dir || "";
    configHydrated = true;
  }

  document.getElementById("bookmarkletLink").href = buildBookmarkletUri(cfg);

  const resList = state.available_resumes || [];
  document.getElementById("detectedResumesText").textContent = resList.length
    ? resList.join(", ")
    : "None uploaded yet";

  const profileLabel = cfg.name ? `${esc(cfg.name)}${cfg.email ? " (" + esc(cfg.email) + ")" : ""}` : "Not configured yet";
  const resumeSummaryLabel = resList.length ? `${resList.length} file(s) ready` : "None uploaded";
  document.getElementById("profileSummaryStrip").innerHTML =
    `<strong>Profile:</strong> ${profileLabel} &bull; <strong>Resumes:</strong> ${resumeSummaryLabel}`;

  document.getElementById("filedSitesCount").textContent = Object.keys(state.filed_sites || {}).length;

  const portals = state.curated_portals || [];
  if (!portalsInitialized && portals.length) {
    portals.forEach(p => selectedPortals.add(p.url));
    portalsInitialized = true;
  }

  const portalsEl = document.getElementById("portalLinks");
  portalsEl.innerHTML = portals.map(p => {
    const checked = selectedPortals.has(p.url) ? "checked" : "";
    return `
      <label class="portal-check-chip" title="Tick to include ${esc(p.name)} when clicking Fetch Selected Sites">
        <input type="checkbox" class="portal-cb" value="${esc(p.url)}" data-name="${esc(p.name)}" ${checked} />
        <span>${esc(p.name)}</span>
        <a class="portal-ext-link" href="${esc(p.url)}" data-portal-url="${esc(p.url)}" target="_blank" rel="noopener" title="Open ${esc(p.name)} in a new browser tab">&#8599;</a>
      </label>
    `;
  }).join("");

  const selectAllEl = document.getElementById("selectAllPortals");
  if (selectAllEl) {
    selectAllEl.checked = portals.length > 0 && portals.every(p => selectedPortals.has(p.url));
  }

  const alerts = state.email_alerts || [];
  const alertBanner = document.getElementById("emailAlertBanner");
  if (alerts.length > 0) {
    alertBanner.classList.add("visible");
    document.getElementById("emailAlertList").innerHTML = alerts.map(a => {
      const rolePart = a.role_title ? ` &mdash; <strong>Role:</strong> ${esc(a.role_title)}` : "";
      const jdLinkHtml = a.jd_url
        ? `<a href="${esc(a.jd_url)}" target="_blank" rel="noopener" class="alert-link-btn alert-jd-btn" title="Open the original job description link">&#128279; Open Specific JD</a>`
        : "";
      const resLinkHtml = a.resume_url
        ? `<a href="${esc(a.resume_url)}" target="_blank" rel="noopener" class="alert-link-btn alert-res-btn" title="Open the resume used for this application">&#128196; Resume: ${esc(a.resume_file)}</a>`
        : "";
      return `
        <div class="alert-item">
          <div>
            <strong>${esc(a.company)}</strong>${rolePart}<br/>
            <em>${esc(a.subject)}</em> (${esc(a.from)} &bull; ${esc(a.date)})
          </div>
          <div class="alert-links">
            ${jdLinkHtml}
            ${resLinkHtml}
          </div>
        </div>
      `;
    }).join("");
    if (alerts.length > lastAlertCount) playAlertTone();
  } else {
    alertBanner.classList.remove("visible");
  }
  lastAlertCount = alerts.length;

  const chipsEl = document.getElementById("siteChips");
  chipsEl.innerHTML = (state.custom_sites || []).map(s => `
    <span class="site-chip">
      <span>${esc(s.url.replace(/^https?:\/\//, ""))} (${s.jobs_found})</span>
      <button type="button" data-remove-site="${esc(s.url)}" title="Remove this custom scraped site and its job listings">&times;</button>
    </span>
  `).join("");

  const q = document.getElementById("searchInput").value.trim().toLowerCase();
  const reg = document.getElementById("regionFilter").value;
  const kw = document.getElementById("disciplineKeyword").value.trim().toLowerCase();
  const unappliedOnly = document.getElementById("unappliedOnlyToggle").checked;

  const filtered = (state.jobs || []).filter(j => {
    if (unappliedOnly && j.applied) return false;
    const okReg = matchesRegionFilter(j, reg);
    const skillsStr = (j.matchedSkills || []).map(s => s.name.toLowerCase()).join(" ");
    const haystack = `${j.title || ""} ${j.company || ""} ${j.description || ""} ${skillsStr}`.toLowerCase();
    const okQ = !q || j.title.toLowerCase().includes(q) || j.company.toLowerCase().includes(q) || skillsStr.includes(q);
    const okKw = !kw || haystack.includes(kw);
    return okReg && okQ && okKw;
  });

  const unappliedCount = (state.jobs || []).filter(j => !j.applied).length;
  document.getElementById("countPill").textContent = `${unappliedCount} unapplied (${filtered.length} shown)`;

  const tbody = document.getElementById("jobsBody");
  tbody.innerHTML = filtered.map(j => {
    const scoreVal = Number(j.score || 0);
    const isLowAts = scoreVal < 75.0;
    const skillsHtml = (j.matchedSkills || []).map(s =>
      `<span class="skill-chip ${s.starred ? "star" : ""}">${s.starred ? "&#9733; " : ""}${esc(s.name)}</span>`
    ).join("");
    const filedBadge = j.previouslyFiledSite
      ? `<div><span class="badge-filed">&#9889; Site Filed Before (${esc(j.siteDomain)}) &mdash; Auto-Fill Ready</span></div>`
      : "";
    const autoFillPromptBtn = j.previouslyFiledSite
      ? `<button type="button" class="btn-autofill-prompt" data-action="autofill-prompt" data-id="${esc(j.id)}" title="Copy your saved profile details and cover note for this previously filed site">&#128203; Auto-Fill Saved Profile &amp; Note</button>`
      : "";

    const resumeBtnHtml = j.resumeFile
      ? `<a href="/resume/${encodeURIComponent(j.resumeFile)}" target="_blank" rel="noopener" class="btn-resume" title="Open your matched uploaded resume (${esc(j.resumeFile)}) in a new tab">
           <span>&#128196; Resume Uploaded: ${esc(j.resumeFile)}</span>
         </a>`
      : `<button type="button" data-action="open-profile-upload" class="btn-resume missing" title="No resume uploaded yet — click to open User Profile & Resume Data Entry">
           <span>&#128196; Resume Uploaded: None (Click to Upload)</span>
         </button>`;

    const tailorAtsBtnHtml = isLowAts
      ? `<button type="button" class="btn-ats-tailor" data-action="tailor-ats" data-id="${esc(j.id)}" title="ATS match is below 75% — click to generate a tailored ATS-optimized resume from your uploaded resume and this JD">&#10024; Tailor ATS Resume (&lt;75% Match)</button>`
      : "";

    return `
      <tr class="${j.applied ? "row-applied" : ""}">
        <td>
          <a href="${esc(j.applyUrl)}" target="_blank" rel="noopener" class="role-title" title="Open the full job posting on ${esc(j.platform)}">${esc(j.title)}</a>
          <div class="meta">${esc(j.company)} &bull; ${esc(j.platform)}</div>
          <div>
            <span class="badge-loc">${esc(j.location)}</span>
            <span class="badge-tag">${esc(j.regionLabel)}</span>
          </div>
          ${filedBadge}
        </td>
        <td>
          <div class="score-big ${isLowAts ? "low" : ""}" title="ATS screening acceptance level calculated from your uploaded resume and this Job Description">${scoreVal.toFixed(1)}%</div>
          <div class="score-sub">ATS Acceptance</div>
          <div class="progress-bar"><div class="progress-fill ${isLowAts ? "low" : ""}" style="width:${Math.min(100, scoreVal)}%"></div></div>
          ${tailorAtsBtnHtml}
        </td>
        <td>${skillsHtml}</td>
        <td>
          <div class="actions-stack">
            ${resumeBtnHtml}
            ${autoFillPromptBtn}
            <div class="action-row">
              <button type="button" class="btn btn-outline" data-action="note" data-id="${esc(j.id)}" title="Preview and copy a tailored cover note for this role">Note</button>
              <button type="button" class="btn-apply ${j.applied ? "applied" : ""}" data-action="apply" data-id="${esc(j.id)}" title="${j.applied ? "Click to undo Applied status" : "Copy cover note, open job application link, and mark this role as Applied"}">
                ${j.applied ? "Applied ✓" : "Apply"}
              </button>
            </div>
          </div>
        </td>
      </tr>
    `;
  }).join("");
}

// Profile & Resume Data Entry Pop-up Modal Handlers
document.getElementById("openProfileModalBtn").addEventListener("click", () => {
  document.getElementById("profileModal").classList.add("open");
});

document.getElementById("closeProfileModalTopBtn").addEventListener("click", () => {
  document.getElementById("profileModal").classList.remove("open");
});

document.getElementById("cancelProfileModalBtn").addEventListener("click", () => {
  document.getElementById("profileModal").classList.remove("open");
});

document.getElementById("pickResumeFilesBtn").addEventListener("click", () => {
  document.getElementById("directResumeFilesInput").click();
});

async function uploadSelectedResumeFiles(fileList) {
  const allowedExt = [".pdf", ".doc", ".docx", ".txt"];
  const validFiles = Array.from(fileList || []).filter(f => {
    const lower = f.name.toLowerCase();
    return allowedExt.some(ext => lower.endsWith(ext));
  });
  if (!validFiles.length) {
    showToast("Select .pdf, .doc, .docx, or .txt resume files.");
    return;
  }

  const encodedFiles = [];
  for (const file of validFiles) {
    const buf = await file.arrayBuffer();
    let binary = "";
    const bytes = new Uint8Array(buf);
    for (let i = 0; i < bytes.byteLength; i++) {
      binary += String.fromCharCode(bytes[i]);
    }
    encodedFiles.push({
      name: file.name,
      content_b64: btoa(binary)
    });
  }

  const res = await fetch("/api/upload-resumes", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      files: encodedFiles,
      resumes_dir: document.getElementById("cfgResumesDir").value.trim()
    })
  });
  const data = await res.json();
  if (data.ok) {
    await fetchState();
    showToast(`Uploaded ${data.uploaded} resume file(s) & updated ATS scores!`);
  } else {
    showToast("Upload error: " + (data.error || "Failed"));
  }
}

document.getElementById("directResumeFilesInput").addEventListener("change", async (e) => {
  await uploadSelectedResumeFiles(e.target.files);
  e.target.value = "";
});

document.getElementById("saveConfigBtn").addEventListener("click", async () => {
  const payload = {
    name: document.getElementById("cfgName").value.trim(),
    email: document.getElementById("cfgEmail").value.trim(),
    phone: document.getElementById("cfgPhone").value.trim(),
    linkedin: document.getElementById("cfgLinkedin").value.trim(),
    full_location: document.getElementById("cfgLocation").value.trim(),
    resumes_dir: document.getElementById("cfgResumesDir").value.trim(),
  };
  const res = await fetch("/api/save-config", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload)
  });
  const data = await res.json();
  if (data.ok) {
    configHydrated = false;
    document.getElementById("profileModal").classList.remove("open");
    await fetchState();
    showToast(`Saved! ${data.resume_count} resume(s) active for ATS matching.`);
  }
});

// Top 10 Portals Selection & Fetch
document.getElementById("selectAllPortals").addEventListener("change", (e) => {
  const checked = e.target.checked;
  selectedPortals.clear();
  if (checked) {
    (state.curated_portals || []).forEach(p => selectedPortals.add(p.url));
  }
  renderAll();
});

document.getElementById("portalLinks").addEventListener("change", (e) => {
  const cb = e.target.closest("input.portal-cb");
  if (!cb) return;
  if (cb.checked) selectedPortals.add(cb.value);
  else selectedPortals.delete(cb.value);
  const portals = state.curated_portals || [];
  document.getElementById("selectAllPortals").checked = portals.length > 0 && portals.every(p => selectedPortals.has(p.url));
});

document.getElementById("portalLinks").addEventListener("click", (e) => {
  const link = e.target.closest("a[data-portal-url]");
  if (!link) return;
  document.getElementById("customSiteUrl").value = link.dataset.portalUrl;
});

document.getElementById("fetchSelectedPortalsBtn").addEventListener("click", async () => {
  const urls = Array.from(selectedPortals);
  if (!urls.length) return showToast("Tick at least one job portal first.");
  const btn = document.getElementById("fetchSelectedPortalsBtn");
  btn.disabled = true;
  btn.textContent = `Fetching ${urls.length} Site(s)...`;
  try {
    const res = await fetch("/api/fetch-selected-sites", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ urls })
    });
    const data = await res.json();
    if (data.error) showToast("Error: " + data.error);
    else {
      showToast(`Processed ${data.processed} ticked site(s), added ${data.added} job(s) & synced Excel.`);
      await fetchState();
    }
  } finally {
    btn.disabled = false;
    btn.textContent = "Fetch Selected Sites";
  }
});

document.getElementById("addSiteBtn").addEventListener("click", async () => {
  const input = document.getElementById("customSiteUrl");
  const url = input.value.trim();
  if (!url) return showToast("Paste a career page URL first.");
  const btn = document.getElementById("addSiteBtn");
  btn.disabled = true;
  btn.textContent = "Scraping...";
  try {
    const res = await fetch("/api/add-site", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ url })
    });
    const data = await res.json();
    if (data.error) showToast("Error: " + data.error);
    else {
      showToast(`Added ${data.added} matching job(s) & updated Excel!`);
      input.value = "";
      await fetchState();
    }
  } finally {
    btn.disabled = false;
    btn.textContent = "Scrape & Score";
  }
});

document.getElementById("siteChips").addEventListener("click", async (e) => {
  const removeBtn = e.target.closest("button[data-remove-site]");
  if (!removeBtn) return;
  await fetch("/api/remove-site", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ url: removeBtn.dataset.removeSite })
  });
  showToast("Removed site and its scraped listings.");
  await fetchState();
});

// Right Panel PRO Actions (Rs 99 / $1 Bundle)
document.getElementById("checkRepliesBtn").addEventListener("click", () => {
  openUpgradeModal("Check Company Email Replies");
});

document.getElementById("globalJdBtn").addEventListener("click", () => {
  openUpgradeModal("JD Analysis");
});

document.getElementById("globalInterviewPrepBtn").addEventListener("click", () => {
  openUpgradeModal("Interview Prep");
});

document.getElementById("globalMockTestBtn").addEventListener("click", () => {
  openUpgradeModal("Mock Test to Crack");
});

document.getElementById("openExcelBtn").addEventListener("click", () => {
  openUpgradeModal("Open Excel Tracker");
});

document.getElementById("resetFiltersBtn").addEventListener("click", () => {
  document.getElementById("searchInput").value = "";
  document.getElementById("regionFilter").value = "all";
  document.getElementById("disciplineKeyword").value = "";
  document.getElementById("unappliedOnlyToggle").checked = true;
  renderAll();
  showToast("Filters reset.");
});

// Table Row Actions
const tbody = document.getElementById("jobsBody");
tbody.addEventListener("click", async (e) => {
  const btn = e.target.closest("button");
  if (!btn) return;

  if (btn.dataset.action === "open-profile-upload") {
    document.getElementById("profileModal").classList.add("open");
    return;
  }

  const job = state.jobs.find(j => j.id === btn.dataset.id);
  if (!job) return;
  const cfg = state.user_config || {};

  if (btn.dataset.action === "tailor-ats") {
    const origText = btn.textContent;
    btn.disabled = true;
    btn.textContent = "Generating ATS Resume...";
    try {
      const res = await fetch("/api/tailor-ats-resume", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ id: job.id })
      });
      const data = await res.json();
      if (data.ok && data.truthful_resume) {
        const safeTitle = (job.title || "Role").replace(/[^a-z0-9]+/gi, "_").replace(/^_|_$/g, "");
        openInfoModal(
          `Tailored ATS Resume — ${job.title} (${job.company})`,
          data.truthful_resume,
          `ATS_Tailored_Resume_${safeTitle}.txt`,
          data
        );
      } else {
        showToast("Error: " + (data.error || "Could not tailor resume."));
      }
    } finally {
      btn.disabled = false;
      btn.textContent = origText;
    }
    return;
  }

  if (btn.dataset.action === "note") {
    openInfoModal(`Cover Note — ${job.title}`, job.coverNote);
  }

  if (btn.dataset.action === "autofill-prompt") {
    const autoFillBundle = [
      `Name: ${cfg.name || ""}`,
      `Email: ${cfg.email || ""}`,
      `Phone: ${cfg.phone || ""}`,
      `LinkedIn: ${cfg.linkedin || ""}`,
      `Location: ${cfg.full_location || ""}`,
      `Resume to Attach: ${job.resumeFile || "Select from uploaded resumes"}`,
      `\nCover Note:\n${job.coverNote}`
    ].join("\n");
    await copyTextSafe(autoFillBundle);
    openInfoModal(
      `Previously Filed Site (${job.siteDomain}) — Auto-Fill Ready`,
      "Copied to clipboard! Paste into the portal or click the Form Auto-Fill Bookmarklet:\n\n" + autoFillBundle
    );
  }

  if (btn.dataset.action === "apply") {
    const wasApplied = job.applied;
    if (!wasApplied && job.previouslyFiledSite) {
      showToast(`Prompt: You filed on ${job.siteDomain} before! Saved profile & note copied.`);
    }
    await fetch("/api/toggle-apply", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ id: job.id })
    });
    await fetchState();
    if (!wasApplied) {
      await copyTextSafe(job.coverNote);
      if (job.applyUrl && job.applyUrl !== "#") window.open(job.applyUrl, "_blank", "noopener");
      if (!job.previouslyFiledSite) {
        showToast("Marked Applied (Green) & Excel auto-updated! Will auto-remove once browser closes.");
      }
    } else {
      showToast("Reverted to unapplied & Excel auto-updated.");
    }
  }
});

document.getElementById("searchInput").addEventListener("input", renderAll);
document.getElementById("regionFilter").addEventListener("change", renderAll);
document.getElementById("disciplineKeyword").addEventListener("input", renderAll);
document.getElementById("unappliedOnlyToggle").addEventListener("change", renderAll);

document.getElementById("closeUpgradeBtn").addEventListener("click", () => {
  document.getElementById("upgradeModal").classList.remove("open");
});

document.getElementById("copyProEmailBtn").addEventListener("click", async () => {
  const emailAddr = document.getElementById("proEmailDisplay").textContent || "becalm4now@gmail.com";
  await copyTextSafe(emailAddr);
  showToast("Email copied!");
});

document.getElementById("closeModalBtn").addEventListener("click", () => {
  document.getElementById("infoModal").classList.remove("open");
});

document.getElementById("closeModalTopBtn").addEventListener("click", () => {
  document.getElementById("infoModal").classList.remove("open");
});

document.getElementById("copyModalBtn").addEventListener("click", async () => {
  await copyTextSafe(document.getElementById("modalBody").textContent);
  showToast("Copied to clipboard!");
});

document.getElementById("downloadModalBtn").addEventListener("click", () => {
  const content = document.getElementById("modalBody").textContent || "";
  const blob = new Blob([content], { type: "text/plain;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = currentModalDownloadFilename || "Tailored_ATS_Resume.txt";
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
  showToast("Tailored ATS resume downloaded!");
});

setInterval(() => { if (state.fetching_boards) fetchState(); }, 2000);
setInterval(fetchState, 60000);

(async function init() {
  await fetch("/api/purge-applied-on-open", { method: "POST" });
  await fetchState();
})();
</script>
</body>
</html>"""


# ==========================================
# 10. HTTP SERVER & LAN / CLOUD ACCESS
# ==========================================
def get_public_or_lan_url(port: int) -> str:
    render_host = (os.getenv("RENDER_EXTERNAL_HOSTNAME") or "").strip()
    if render_host:
        return f"https://{render_host}"
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return f"http://{ip}:{port}"
    except Exception:
        return f"http://127.0.0.1:{port}"


def purge_applied_jobs_from_active_list() -> int:
    with STATE_LOCK:
        before = len(APP_STATE["jobs"])
        APP_STATE["jobs"] = [j for j in APP_STATE["jobs"] if not j.get("applied")]
        return before - len(APP_STATE["jobs"])


class JobHunterAppHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def _send_bytes(self, body: bytes, content_type: str, status: int = 200):
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store" if content_type.startswith("application/json") else "public, max-age=300")
        self.end_headers()
        self.wfile.write(body)

    def _send_json(self, payload: dict, status: int = 200):
        self._send_bytes(json.dumps(payload).encode("utf-8"), "application/json; charset=utf-8", status)

    def do_GET(self):
        parsed = urlparse(self.path)
        path = parsed.path

        if path == "/healthz":
            self._send_bytes(b"ok", "text/plain; charset=utf-8", 200)
            return
        if path in ("/", "/index.html"):
            live_url = get_public_or_lan_url(self.server.server_port)
            page = DASHBOARD_HTML.replace("__MOBILE_URL__", live_url).encode("utf-8")
            self._send_bytes(page, "text/html; charset=utf-8", 200)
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
        if path == "/api/state":
            with STATE_LOCK:
                snapshot = {
                    **APP_STATE,
                    "user_config": dict(USER_CONFIG_INTERNAL),
                    "jobs": list(APP_STATE["jobs"]),
                    "custom_sites": list(APP_STATE["custom_sites"]),
                    "email_alerts": list(APP_STATE["email_alerts"]),
                }
            self._send_json(snapshot, 200)
            return
        if path in ("/icon-192.png", "/icon-512.png"):
            icon_file = os.path.join(APP_DIR, path.lstrip("/"))
            if os.path.isfile(icon_file):
                with open(icon_file, "rb") as f:
                    self._send_bytes(f.read(), "image/png", 200)
                return
            self._send_bytes(b"Icon not found", "text/plain; charset=utf-8", 404)
            return
        if path.startswith("/resume/"):
            raw_name = urllib.parse.unquote(path[len("/resume/"):])
            safe_name = os.path.basename(raw_name)
            with STATE_LOCK:
                rdir = USER_CONFIG_INTERNAL["resumes_dir"]
            resume_path = resolve_resume_path(safe_name, rdir)
            if resume_path and os.path.exists(resume_path):
                with open(resume_path, "rb") as f:
                    file_bytes = f.read()
                ctype, _ = mimetypes.guess_type(resume_path)
                self._send_bytes(file_bytes, ctype or "application/octet-stream", 200)
            else:
                msg = (
                    f"Resume file '{safe_name}' was not found.\n"
                    f"Please upload your resume files in User Profile & Resume Data Entry."
                ).encode("utf-8")
                self._send_bytes(msg, "text/plain; charset=utf-8", 404)
            return

        safe_rel = os.path.normpath(path.lstrip("/"))
        if safe_rel and not safe_rel.startswith(".."):
            static_candidate = os.path.join(APP_DIR, safe_rel)
            if os.path.isfile(static_candidate):
                ctype, _ = mimetypes.guess_type(static_candidate)
                with open(static_candidate, "rb") as f:
                    self._send_bytes(f.read(), ctype or "application/octet-stream", 200)
                return

        self._send_bytes(load_offline_bytes(), "text/html; charset=utf-8", 404)

    def do_POST(self):
        path = urlparse(self.path).path
        try:
            length = int(self.headers.get("Content-Length", 0))
        except ValueError:
            length = 0
        raw_body = self.rfile.read(max(0, min(length, 25_000_000))).decode("utf-8") if length > 0 else "{}"
        try:
            data = json.loads(raw_body or "{}")
        except Exception:
            data = {}

        if path == "/api/save-config":
            with STATE_LOCK:
                updated = dict(USER_CONFIG_INTERNAL)
                for k in ("name", "email", "phone", "linkedin", "full_location", "resumes_dir"):
                    if k in data:
                        updated[k] = data[k]
                saved = save_user_config(updated)
                USER_CONFIG_INTERNAL.clear()
                USER_CONFIG_INTERNAL.update(saved)
                APP_STATE["user_config"] = dict(saved)
                refresh_job_resumes_and_notes_locked()
                update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
                res_count = len(APP_STATE["available_resumes"])
            self._send_json({"ok": True, "resume_count": res_count}, 200)

        elif path == "/api/upload-resumes":
            files = data.get("files") if isinstance(data.get("files"), list) else []
            custom_dir = (data.get("resumes_dir") or "").strip()
            target_dir = get_effective_resumes_dir(custom_dir or USER_CONFIG_INTERNAL.get("resumes_dir", ""))
            os.makedirs(target_dir, exist_ok=True)
            uploaded_count = 0
            for fobj in files:
                fname = os.path.basename(str(fobj.get("name") or "").strip())
                b64_data = str(fobj.get("content_b64") or "")
                if not fname or not b64_data:
                    continue
                if not fname.lower().endswith((".pdf", ".doc", ".docx", ".txt")):
                    continue
                try:
                    raw_bytes = base64.b64decode(b64_data)
                    with open(os.path.join(target_dir, fname), "wb") as out_f:
                        out_f.write(raw_bytes)
                    uploaded_count += 1
                except Exception:
                    continue
            with STATE_LOCK:
                refresh_job_resumes_and_notes_locked()
                update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
            self._send_json({"ok": True, "uploaded": uploaded_count}, 200)

        elif path in ("/api/browser-closed", "/api/purge-applied-on-open"):
            removed = purge_applied_jobs_from_active_list()
            self._send_json({"ok": True, "removed": removed}, 200)

        elif path == "/api/fetch-selected-sites":
            urls = data.get("urls") if isinstance(data.get("urls"), list) else []
            clean_urls = []
            for u in urls:
                s = str(u or "").strip()
                if not s:
                    continue
                if not s.startswith("http"):
                    s = "https://" + s
                if s not in clean_urls:
                    clean_urls.append(s)
            if not clean_urls:
                self._send_json({"error": "No valid portal URLs selected."}, 400)
                return
            with STATE_LOCK:
                cfg_snap = dict(USER_CONFIG_INTERNAL)
            added_total = 0
            for target_url in clean_urls[:10]:
                try:
                    scraped = ai_scrape_custom_url(target_url, cfg_snap)
                    with STATE_LOCK:
                        existing_ids = {j.get("id") for j in APP_STATE["jobs"]}
                        fresh = [j for j in scraped if j.get("id") not in existing_ids]
                        APP_STATE["jobs"] = fresh + APP_STATE["jobs"]
                        APP_STATE["custom_sites"] = [s for s in APP_STATE["custom_sites"] if s["url"] != target_url]
                        APP_STATE["custom_sites"].append({"url": target_url, "jobs_found": len(scraped)})
                        save_custom_sites(APP_STATE["custom_sites"])
                        sync_filed_flags_locked()
                    added_total += len(fresh)
                except Exception:
                    pass
            with STATE_LOCK:
                update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
            self._send_json({"ok": True, "processed": len(clean_urls), "added": added_total}, 200)

        elif path == "/api/add-site":
            url = (data.get("url") or "").strip()
            if not url.startswith("http"):
                url = "https://" + url
            try:
                with STATE_LOCK:
                    cfg_snap = dict(USER_CONFIG_INTERNAL)
                new_jobs = ai_scrape_custom_url(url, cfg_snap)
                with STATE_LOCK:
                    APP_STATE["jobs"] = new_jobs + APP_STATE["jobs"]
                    APP_STATE["custom_sites"] = [s for s in APP_STATE["custom_sites"] if s["url"] != url]
                    APP_STATE["custom_sites"].append({"url": url, "jobs_found": len(new_jobs)})
                    save_custom_sites(APP_STATE["custom_sites"])
                    sync_filed_flags_locked()
                    update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
                self._send_json({"ok": True, "added": len(new_jobs)}, 200)
            except Exception as e:
                self._send_json({"error": str(e)}, 400)

        elif path == "/api/remove-site":
            url = (data.get("url") or "").strip()
            with STATE_LOCK:
                APP_STATE["custom_sites"] = [s for s in APP_STATE["custom_sites"] if s["url"] != url]
                APP_STATE["jobs"] = [j for j in APP_STATE["jobs"] if j.get("customSourceUrl") != url]
                save_custom_sites(APP_STATE["custom_sites"])
                update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
            self._send_json({"ok": True}, 200)

        elif path == "/api/fetch-boards":
            with STATE_LOCK:
                already_fetching = APP_STATE["fetching_boards"]
            if not already_fetching:
                threading.Thread(target=fetch_all_14_boards_worker, daemon=True).start()
            self._send_json({"ok": True}, 200)

        elif path == "/api/tailor-ats-resume":
            jid = data.get("id")
            with STATE_LOCK:
                job = next((j for j in APP_STATE["jobs"] if j["id"] == jid), None)
                cfg_now = dict(USER_CONFIG_INTERNAL)
            if not job:
                self._send_json({"ok": False, "error": "Job not found."}, 404)
                return
            result = generate_tailored_ats_resume(job, cfg_now)
            self._send_json({"ok": True, **result}, 200)

        elif path == "/api/job-prep":
            jid = data.get("id")
            mode = data.get("mode") or "interview"
            with STATE_LOCK:
                job = next((j for j in APP_STATE["jobs"] if j["id"] == jid), None)
                cfg_now = dict(USER_CONFIG_INTERNAL)
            if not job:
                self._send_json({"ok": False, "error": "Job not found."}, 404)
                return
            content = build_job_prep_content(job, mode, cfg_now)
            self._send_json({"ok": True, "content": content}, 200)

        elif path == "/api/toggle-apply":
            jid = data.get("id")
            with STATE_LOCK:
                job = next((j for j in APP_STATE["jobs"] if j["id"] == jid), None)
                if job:
                    job["applied"] = not job["applied"]
                    job["appliedAt"] = datetime.now().strftime("%Y-%m-%d %H:%M") if job["applied"] else ""
                    if job["applied"]:
                        APP_STATE["filed_sites"] = record_filed_site(job, USER_CONFIG_INTERNAL)
                    sync_filed_flags_locked()
                    save_applied_history_from_jobs(APP_STATE["jobs"])
                    update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
            self._send_json({"ok": True}, 200)

        elif path == "/api/check-replies":
            with STATE_LOCK:
                cfg_now = dict(USER_CONFIG_INTERNAL)
                jobs_snapshot = list(APP_STATE["jobs"])
            if not os.getenv("GMAIL_APP_PASSWORD", "").strip():
                self._send_json({
                    "error": "Set GMAIL_APP_PASSWORD in your environment or .env file to check inbox replies."
                }, 200)
                return
            alerts = check_company_email_replies(jobs_snapshot, cfg_now)
            with STATE_LOCK:
                APP_STATE["email_alerts"] = alerts
            self._send_json({"ok": True, "count": len(alerts)}, 200)

        elif path == "/api/sync-excel":
            with STATE_LOCK:
                update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
            self._send_json({"ok": True}, 200)

        elif path == "/api/open-excel":
            with STATE_LOCK:
                path_out = update_excel_tracker(APP_STATE["jobs"], USER_CONFIG_INTERNAL["resumes_dir"])
            if os.environ.get("RENDER"):
                self._send_json({"ok": True, "message": f"Saved tracker on server: {path_out}"}, 200)
                return
            try:
                os.startfile(path_out)
            except AttributeError:
                webbrowser.open(Path(path_out).as_uri())
            self._send_json({"ok": True}, 200)

        else:
            self._send_json({"ok": False, "error": "Not found"}, 404)

    def log_message(self, format, *args):
        pass


def main():
    auto_crop_white_border_icons()
    with STATE_LOCK:
        rdir = (USER_CONFIG_INTERNAL.get("resumes_dir") or "").strip()
        if rdir:
            try:
                os.makedirs(rdir, exist_ok=True)
            except Exception:
                pass
        else:
            os.makedirs(DEFAULT_RESUMES_DIR, exist_ok=True)
        if not CLEAN_START:
            APP_STATE["filed_sites"] = load_filed_sites()
            APP_STATE["custom_sites"] = load_saved_custom_sites()

    if "--no-autofetch" not in sys.argv and not CLEAN_START:
        threading.Thread(target=fetch_all_14_boards_worker, daemon=True).start()

    threading.Thread(target=email_monitor_loop, daemon=True).start()

    port = int(os.environ.get("PORT", "8000"))
    server = ThreadingHTTPServer(("0.0.0.0", port), JobHunterAppHandler)
    live_url = get_public_or_lan_url(port)
    print("=" * 64)
    print("  JobHunter AI App (PC + Mobile + PWA) is LIVE!")
    print(f"  -> Local PC:   http://127.0.0.1:{port}")
    print(f"  -> Live / LAN: {live_url}")
    print("  Press Ctrl+C to stop.")
    print("=" * 64)

    if not os.environ.get("RENDER") and "--no-browser" not in sys.argv:
        webbrowser.open(f"http://127.0.0.1:{port}")

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down JobHunter AI App...")
        server.server_close()


if __name__ == "__main__":
    main()
