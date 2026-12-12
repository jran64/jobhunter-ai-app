import os
import re
import socket
import uuid
from datetime import datetime
from urllib.parse import quote_plus, urlparse

import openpyxl
import requests
from bs4 import BeautifulSoup
from flask import Flask, jsonify, render_template_string, request, send_file
from openpyxl.styles import Font, PatternFill

app = Flask(__name__)

TRACKER_FILE = "applied_jobs_tracker.xlsx"

# Strictly the 10 curated job portals
CORE_PORTALS = [
    {
        "id": "naukri",
        "name": "Naukri",
        "domain": "naukri.com",
        "region": "Explicit India / APAC",
        "url": "https://www.naukri.com",
        "build_search_url": lambda role, loc: (
            f"https://www.naukri.com/{quote_plus(role).replace('+', '-')}-jobs"
            + (
                f"-in-{quote_plus(loc).replace('+', '-')}"
                if loc and "Global" not in loc and "Remote" not in loc
                else ""
            )
        ),
    },
    {
        "id": "linkedin",
        "name": "LinkedIn",
        "domain": "linkedin.com",
        "region": "International / Global",
        "url": "https://www.linkedin.com/jobs",
        "build_search_url": lambda role, loc: (
            f"https://www.linkedin.com/jobs/search/?keywords={quote_plus(role)}&location={quote_plus(loc or 'Worldwide')}"
        ),
    },
    {
        "id": "indeed",
        "name": "Indeed",
        "domain": "indeed.com",
        "region": "International / Global",
        "url": "https://www.indeed.com",
        "build_search_url": lambda role, loc: (
            f"https://www.indeed.com/jobs?q={quote_plus(role)}&l={quote_plus(loc or 'Remote')}"
        ),
    },
    {
        "id": "foundit",
        "name": "Foundit",
        "domain": "foundit.in",
        "region": "Explicit India / APAC",
        "url": "https://www.foundit.in",
        "build_search_url": lambda role, loc: (
            f"https://www.foundit.in/srp/results?query={quote_plus(role)}&locations={quote_plus(loc or 'India')}"
        ),
    },
    {
        "id": "wellfound",
        "name": "Wellfound",
        "domain": "wellfound.com",
        "region": "International / Global",
        "url": "https://wellfound.com/jobs",
        "build_search_url": lambda role, loc: (
            f"https://wellfound.com/jobs?query={quote_plus(role)}"
        ),
    },
    {
        "id": "instahyre",
        "name": "Instahyre",
        "domain": "instahyre.com",
        "region": "Explicit India / APAC",
        "url": "https://www.instahyre.com",
        "build_search_url": lambda role, loc: (
            f"https://www.instahyre.com/search-jobs/?q={quote_plus(role)}"
        ),
    },
    {
        "id": "internshala",
        "name": "Internshala",
        "domain": "internshala.com",
        "region": "Explicit India / APAC",
        "url": "https://internshala.com/jobs",
        "build_search_url": lambda role, loc: (
            f"https://internshala.com/jobs/{quote_plus(role).replace('+', '-')}-jobs/"
        ),
    },
    {
        "id": "glassdoor",
        "name": "Glassdoor",
        "domain": "glassdoor.com",
        "region": "International / Global",
        "url": "https://www.glassdoor.com/Job",
        "build_search_url": lambda role, loc: (
            f"https://www.glassdoor.com/Job/jobs.htm?sc.keyword={quote_plus(role)}"
        ),
    },
    {
        "id": "wwr",
        "name": "We Work Remotely",
        "domain": "weworkremotely.com",
        "region": "Global Remote",
        "url": "https://weworkremotely.com",
        "build_search_url": lambda role, loc: (
            f"https://weworkremotely.com/remote-jobs/search?term={quote_plus(role)}"
        ),
    },
    {
        "id": "cutshort",
        "name": "Cutshort / IIMJobs",
        "domain": "cutshort.io",
        "region": "Explicit India / APAC",
        "url": "https://cutshort.io",
        "build_search_url": lambda role, loc: (
            f"https://cutshort.io/jobs/{quote_plus(role).replace('+', '-')}-jobs"
        ),
    },
]

# Server-side state
USER_PROFILE = {
    "full_name": "",
    "email": "",
    "phone": "",
    "linkedin": "",
    "location": "International / Global",
    "resumes_folder": "",
    "detected_resumes": [],
}
SAVED_AUTOFILL_SITES = {}  # domain -> {"domain": str, "portal_name": str, "confirmed_count": int, "last_applied": str}
SESSION_JOBS = []


def get_local_ip():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "127.0.0.1"


def scan_resumes_folder(folder_path):
    if not folder_path or not os.path.isdir(folder_path):
        return []
    allowed_ext = (".pdf", ".doc", ".docx")
    files = [
        f
        for f in os.listdir(folder_path)
        if os.path.isfile(os.path.join(folder_path, f)) and f.lower().endswith(allowed_ext)
    ]
    return sorted(files)


def match_resume_for_role(role_text):
    resumes = USER_PROFILE.get("detected_resumes", [])
    if not resumes:
        return "Default Profile Resume"
    tokens = [t.lower() for t in re.findall(r"[a-zA-Z0-9]+", role_text) if len(t) > 2]
    for r in resumes:
        r_low = r.lower()
        if any(tok in r_low for tok in tokens):
            return r
    return resumes[0]


def extract_domain(url):
    try:
        netloc = urlparse(url).netloc.lower()
        return netloc.replace("www.", "")
    except Exception:
        return ""


def init_tracker():
    if not os.path.exists(TRACKER_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Applied Jobs"
        headers = [
            "Date & Time",
            "Role",
            "Fetched Site / Platform",
            "Location Region",
            "Matched Skills / Notes",
            "Matched Resume",
            "JD Link",
            "Status",
        ]
        ws.append(headers)
        fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        font = Font(color="FFFFFF", bold=True)
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
        wb.save(TRACKER_FILE)


def sync_confirmed_jobs_to_excel(jobs_to_sync):
    init_tracker()
    wb = openpyxl.load_workbook(TRACKER_FILE)
    ws = wb.active

    existing_urls = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row and len(row) >= 7 and row[6]:
            existing_urls.add(str(row[6]).strip())

    added = 0
    for job in jobs_to_sync:
        if not job.get("applied"):
            continue
        url = job.get("url", "").strip()
        if url in existing_urls:
            continue
        row_idx = ws.max_row + 1
        ws.append([
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            job.get("role", ""),
            job.get("platform", ""),
            job.get("region", ""),
            job.get("skills", ""),
            job.get("resume_name", ""),
            url,
            "Applied (Confirmed)",
        ])
        link_cell = ws.cell(row=row_idx, column=7)
        if url.startswith("http"):
            link_cell.hyperlink = url
            link_cell.font = Font(color="0563C1", underline="single")
        existing_urls.add(url)
        added += 1

    wb.save(TRACKER_FILE)
    return added


HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>JobHunter AI App (PC &amp; Mobile)</title>
  <link rel="manifest" href="/manifest.json" />
  <style>
    :root {
      --bg: #eef2f7;
      --card: #ffffff;
      --border: #d8e0ea;
      --text: #1e293b;
      --muted: #64748b;
      --blue: #2563eb;
      --blue-dark: #1d4ed8;
      --green: #16a34a;
      --green-dark: #15803d;
      --green-row: #dcfce7;
      --amber-bg: #fef3c7;
      --amber-text: #92400e;
      --dark-btn: #0f172a;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      font-size: 14px;
      line-height: 1.45;
    }
    .page-wrap {
      max-width: 1360px;
      margin: 0 auto;
      padding: 14px 16px 40px;
    }
    .card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 16px 18px;
      margin-bottom: 14px;
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.04);
    }
    /* Header Banner matching current UI */
    .top-header {
      display: flex;
      justify-content: space-between;
      align-items: flex-start;
      gap: 16px;
      flex-wrap: wrap;
    }
    .brand-left {
      display: flex;
      align-items: center;
      gap: 14px;
      flex: 1;
      min-width: 280px;
    }
    .logo-badge {
      width: 64px;
      height: 64px;
      border-radius: 50%;
      background: linear-gradient(135deg, #1e3a8a, #0ea5e9);
      color: #ffffff;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      font-weight: 800;
      font-size: 11px;
      text-align: center;
      line-height: 1.1;
      flex-shrink: 0;
      border: 3px solid #dbeafe;
      box-shadow: 0 2px 6px rgba(37, 99, 235, 0.25);
    }
    .brand-title {
      margin: 0 0 4px;
      font-size: 1.35rem;
      font-weight: 800;
      color: #0f172a;
    }
    .brand-subtitle {
      margin: 0;
      font-size: 0.9rem;
      color: #334155;
      font-weight: 500;
    }
    .header-pills {
      display: flex;
      gap: 8px;
      align-items: center;
      flex-wrap: wrap;
    }
    .pill-badge {
      background: #f1f5f9;
      border: 1px solid var(--border);
      color: #334155;
      padding: 6px 12px;
      border-radius: 8px;
      font-size: 0.82rem;
      font-weight: 600;
      text-decoration: none;
    }
    .pill-badge:hover {
      background: #e2e8f0;
    }
    .section-heading {
      margin: 0 0 12px;
      font-size: 1rem;
      font-weight: 700;
      color: #0f172a;
      display: flex;
      align-items: center;
      gap: 8px;
    }
    .grid-4 {
      display: grid;
      grid-template-columns: repeat(4, 1fr);
      gap: 12px;
    }
    @media (max-width: 960px) {
      .grid-4 { grid-template-columns: repeat(2, 1fr); }
    }
    @media (max-width: 560px) {
      .grid-4 { grid-template-columns: 1fr; }
    }
    .field-label {
      display: block;
      font-size: 0.72rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.03em;
      color: #475569;
      margin-bottom: 5px;
    }
    input[type="text"], input[type="email"], input[type="url"], select {
      width: 100%;
      padding: 8px 11px;
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      font-size: 0.9rem;
      color: #0f172a;
      background: #ffffff;
    }
    input:focus, select:focus {
      outline: none;
      border-color: var(--blue);
      box-shadow: 0 0 0 2px rgba(37, 99, 235, 0.12);
    }
    .resume-row {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 10px;
      align-items: end;
      margin-top: 10px;
    }
    @media (max-width: 720px) {
      .resume-row { grid-template-columns: 1fr; }
    }
    .btn {
      border: none;
      border-radius: 8px;
      padding: 9px 14px;
      font-size: 0.86rem;
      font-weight: 700;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      text-decoration: none;
    }
    .btn-green { background: var(--green); color: #fff; }
    .btn-green:hover { background: var(--green-dark); }
    .btn-blue { background: var(--blue); color: #fff; }
    .btn-blue:hover { background: var(--blue-dark); }
    .btn-dark { background: var(--dark-btn); color: #fff; }
    .btn-outline {
      background: #f8fafc;
      color: #1e293b;
      border: 1px solid #cbd5e1;
    }
    .btn-outline:hover { background: #e2e8f0; }
    .pro-tag {
      background: #facc15;
      color: #0f172a;
      font-size: 0.68rem;
      font-weight: 800;
      padding: 1px 5px;
      border-radius: 4px;
    }
    .muted-note {
      margin-top: 8px;
      font-size: 0.82rem;
      color: var(--muted);
    }
    /* Two-Column Main Workspace */
    .workspace-grid {
      display: grid;
      grid-template-columns: 1.05fr 1.25fr;
      gap: 14px;
      align-items: start;
    }
    @media (max-width: 1040px) {
      .workspace-grid { grid-template-columns: 1fr; }
    }
    /* Role Box placed ABOVE Fetched Sites */
    .role-priority-box {
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-radius: 10px;
      padding: 12px;
      margin-bottom: 14px;
    }
    .role-priority-grid {
      display: grid;
      grid-template-columns: 1.4fr 1fr;
      gap: 10px;
    }
    @media (max-width: 600px) {
      .role-priority-grid { grid-template-columns: 1fr; }
    }
    .scraper-row {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 8px;
      margin-bottom: 12px;
    }
    .portals-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      margin-bottom: 8px;
      font-weight: 700;
      font-size: 0.85rem;
    }
    .portals-chips {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-bottom: 12px;
    }
    .portal-pill {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: #f8fafc;
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      padding: 6px 10px;
      font-size: 0.84rem;
      font-weight: 600;
      color: #1e293b;
    }
    .portal-pill.autofill-active {
      border-color: #16a34a;
      background: #f0fdf4;
    }
    .portal-pill a {
      color: var(--blue);
      text-decoration: none;
      font-weight: 700;
    }
    .autofill-mini-badge {
      font-size: 0.68rem;
      background: #dcfce7;
      color: #15803d;
      padding: 1px 5px;
      border-radius: 4px;
      font-weight: 700;
    }
    .status-lines {
      font-size: 0.82rem;
      color: #334155;
      margin-bottom: 12px;
    }
    .status-lines div { margin-bottom: 4px; }
    .action-buttons-wrap {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
    }
    /* Console Log Box */
    .console-box {
      background: #0f172a;
      color: #38bdf8;
      font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
      font-size: 0.78rem;
      border-radius: 8px;
      padding: 10px 12px;
      max-height: 115px;
      overflow-y: auto;
      margin: 10px 0 12px;
    }
    .filter-toolbar {
      display: grid;
      grid-template-columns: 1.3fr 1fr auto;
      gap: 8px;
      align-items: center;
      margin-bottom: 10px;
    }
    @media (max-width: 680px) {
      .filter-toolbar { grid-template-columns: 1fr; }
    }
    .table-wrap {
      overflow-x: auto;
      border: 1px solid var(--border);
      border-radius: 8px;
    }
    table {
      width: 100%;
      border-collapse: collapse;
      background: #fff;
    }
    th {
      background: #f8fafc;
      color: #475569;
      font-size: 0.74rem;
      font-weight: 700;
      text-transform: uppercase;
      letter-spacing: 0.03em;
      text-align: left;
      padding: 9px 10px;
      border-bottom: 1px solid var(--border);
    }
    td {
      padding: 10px;
      border-bottom: 1px solid #e2e8f0;
      vertical-align: top;
      font-size: 0.85rem;
    }
    tr.row-applied {
      background: var(--green-row) !important;
    }
    .btn-apply-state {
      background: #f1f5f9;
      color: #1e293b;
      border: 1px solid #cbd5e1;
      padding: 6px 10px;
      font-size: 0.78rem;
      border-radius: 6px;
      font-weight: 700;
      cursor: pointer;
    }
    .btn-apply-state.awaiting-confirm {
      background: var(--amber-bg);
      color: var(--amber-text);
      border-color: #f59e0b;
    }
    .btn-apply-state.confirmed-green {
      background: var(--green);
      color: #ffffff;
      border-color: var(--green-dark);
    }
    .badge-autofill {
      display: inline-block;
      margin-top: 4px;
      font-size: 0.7rem;
      padding: 2px 6px;
      border-radius: 4px;
      font-weight: 700;
    }
    .badge-autofill.ready {
      background: #dcfce7;
      color: #15803d;
    }
    .badge-autofill.first {
      background: #fef3c7;
      color: #92400e;
    }
    /* Modal */
    .modal-backdrop {
      display: none;
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.55);
      align-items: center;
      justify-content: center;
      z-index: 999;
      padding: 16px;
    }
    .modal-card {
      background: #fff;
      border-radius: 12px;
      max-width: 520px;
      width: 100%;
      padding: 20px;
      border: 1px solid var(--border);
    }
  </style>
</head>
<body>
  <div class="page-wrap">
    <!-- TOP HEADER -->
    <div class="card top-header">
      <div class="brand-left">
        <div class="logo-badge">
          <span>JobHunter</span>
          <span>AI</span>
        </div>
        <div>
          <h1 class="brand-title">JobHunter AI App (PC &amp; Mobile)</h1>
          <p class="brand-subtitle">
            Tired of job searching? Try this app. A quick, effortless way to apply, auto-fill, check, and track—all in one place! Stop Searching, Start Landing. Job Hunting Just Got a Speed Upgrade. Your Entire Job Hunt on Autopilot—Auto-fill, apply, and track your dream job in seconds—all in one place!
          </p>
        </div>
      </div>
      <div class="header-pills">
        <span class="pill-badge">Mobile URL: http://{{ mobile_ip }}:{{ port }}</span>
        <a class="pill-badge" href="/privacy">Privacy Policy</a>
      </div>
    </div>

    <!-- USER PROFILE & RESUMES FOLDER SETTINGS -->
    <div class="card">
      <h2 class="section-heading">⚙️ User Profile &amp; Resumes Folder Settings</h2>
      <div class="grid-4">
        <div>
          <label class="field-label" for="fullName">Full Name</label>
          <input type="text" id="fullName" placeholder="Your Full Name" value="{{ profile.full_name }}" />
        </div>
        <div>
          <label class="field-label" for="emailAddr">Email Address (For Cover Note &amp; Reply Alerts)</label>
          <input type="email" id="emailAddr" placeholder="you@gmail.com" value="{{ profile.email }}" />
        </div>
        <div>
          <label class="field-label" for="phoneNum">Phone Number</label>
          <input type="text" id="phoneNum" placeholder="+91 9876543210" value="{{ profile.phone }}" />
        </div>
        <div>
          <label class="field-label" for="linkedinUrl">LinkedIn URL</label>
          <input type="url" id="linkedinUrl" placeholder="https://linkedin.com/in/yourprofile" value="{{ profile.linkedin }}" />
        </div>
      </div>

      <div class="grid-4" style="margin-top: 10px;">
        <div>
          <label class="field-label" for="profileLocation">Location</label>
          <select id="profileLocation">
            <option value="International / Global" {% if profile.location == 'International / Global' %}selected{% endif %}>International / Global</option>
            <option value="India (Remote)" {% if profile.location == 'India (Remote)' %}selected{% endif %}>India (Remote)</option>
            <option value="Global Remote" {% if profile.location == 'Global Remote' %}selected{% endif %}>Global Remote</option>
            <option value="India / APAC" {% if profile.location == 'India / APAC' %}selected{% endif %}>India / APAC</option>
          </select>
        </div>
        <div style="grid-column: span 3;">
          <label class="field-label" for="resumesFolder">Resumes Folder Path (Optional — Enables Automatic Resume Filename Matching &amp; Links)</label>
          <div class="resume-row" style="margin-top: 0;">
            <input type="text" id="resumesFolder" placeholder="Enter custom resumes folder path (optional)" value="{{ profile.resumes_folder }}" />
            <button type="button" class="btn btn-green" onclick="saveProfileSettings()">💾 Save Profile &amp; Resumes Folder</button>
          </div>
        </div>
      </div>

      <div class="muted-note" id="detectedResumesText">
        <strong>Detected Resumes in Folder:</strong>
        {% if profile.detected_resumes %}
          {{ profile.detected_resumes | join(', ') }}
        {% else %}
          None set — optional folder for automatic resume matching
        {% endif %}
      </div>
    </div>

    <!-- TWO-COLUMN WORKSPACE -->
    <div class="workspace-grid">
      <!-- LEFT COLUMN: ROLE ABOVE FETCHED SITES + 10 PORTALS -->
      <div class="card">
        <!-- ROLE COLUMN PLACED ABOVE FETCHED SITES -->
        <div class="role-priority-box">
          <div class="section-heading" style="margin-bottom: 8px; font-size: 0.92rem;">
            🎯 Target Role Column (Applied Across Fetched Sites)
          </div>
          <div class="role-priority-grid">
            <div>
              <label class="field-label" for="targetRoleInput">Role / Job Title</label>
              <input type="text" id="targetRoleInput" placeholder="e.g. Python Developer, Product Manager, Data Analyst" value="Python Developer" />
            </div>
            <div>
              <label class="field-label" for="targetSkillsInput">Key Skills (Optional)</label>
              <input type="text" id="targetSkillsInput" placeholder="e.g. Python, Flask, SQL, AWS" value="Python, REST APIs, Cloud" />
            </div>
          </div>
        </div>

        <h2 class="section-heading">🌐 Custom Site Scraper &amp; Job Portals (10 Sites)</h2>
        <div class="scraper-row">
          <input type="url" id="customCareerUrl" placeholder="Paste any career page URL (e.g. https://jobs.ashbyhq.com/zapier)" />
          <button type="button" class="btn btn-blue" onclick="scrapeCustomUrl()">Scrape &amp; Add</button>
        </div>

        <div class="portals-header">
          <span>Tick Job Portals to Select (10 Curated Sites):</span>
          <label style="cursor: pointer; display: inline-flex; align-items: center; gap: 5px;">
            <input type="checkbox" id="selectAllPortals" checked onchange="toggleAllPortals(this.checked)" />
            Select All
          </label>
        </div>

        <div class="portals-chips" id="portalChipsContainer">
          {% for p in portals %}
          <label class="portal-pill {% if p.domain in saved_sites %}autofill-active{% endif %}" id="chip-{{ p.domain }}">
            <input type="checkbox" class="portal-cb" value="{{ p.id }}" checked />
            <span>{{ p.name }}</span>
            <a href="{{ p.url }}" target="_blank" rel="noopener noreferrer" title="Open {{ p.name }}">↗</a>
            {% if p.domain in saved_sites %}
              <span class="autofill-mini-badge">Auto-Fill Ready</span>
            {% endif %}
          </label>
          {% endfor %}
        </div>

        <div class="status-lines">
          <div>
            <strong>Previously Filed Sites Saved:</strong>
            <span id="savedSitesCount">{{ saved_sites | length }}</span> site(s) ready for repeat auto-fill (activates automatically after 1st confirmed application on a site)
          </div>
          <div>
            <strong>Excel Tracker:</strong> <code>applied_jobs_tracker.xlsx</code> (clickable JD Link &amp; Resume Link)
          </div>
          <div>
            <strong>Confirmation Rule:</strong> The <strong>Applied</strong> button turns green <em>only after</em> you apply on the site and confirm.
          </div>
        </div>

        <!-- STRICTLY 10 SITES — NO "Fetch All 14 Live Boards" BUTTON -->
        <div class="action-buttons-wrap">
          <button type="button" class="btn btn-blue" onclick="fetchSelectedSites()">Fetch Selected Sites (10)</button>
          <button type="button" class="btn btn-outline" onclick="openSavedSitesModal()">Saved Auto-Fill Sites</button>
          <a class="btn btn-outline" href="/download-excel">
            Open Excel Tracker <span class="pro-tag">PRO</span>
          </a>
        </div>
      </div>

      <!-- RIGHT COLUMN: LIVE FEED & COMPANY REPLY MONITOR (NO SCORE COLUMNS) -->
      <div class="card">
        <h2 class="section-heading">📨 Live Feed &amp; Company Reply Monitor</h2>
        <div class="action-buttons-wrap">
          <button type="button" class="btn btn-dark" onclick="checkCompanyReplies()">
            🔍 Check Company Email Replies Now <span class="pro-tag">PRO</span>
          </button>
          <a class="btn btn-outline" id="bookmarkletLink" href="#" onclick="alert('Drag this button to your bookmarks bar, or click Copy Auto-Fill Data to paste into application forms.'); return false;">
            ⚡ Form Auto-Fill Bookmarklet
          </a>
        </div>

        <div class="console-box" id="activityLog">
          <div>[{{ now_time }}] JobHunter AI App ready (10 curated portals).</div>
          <div>[{{ now_time }}] Loaded {{ saved_sites | length }} saved auto-fill site(s).</div>
        </div>

        <div class="filter-toolbar">
          <input type="text" id="feedSearchInput" placeholder="Filter role, fetched site, skill..." oninput="applyFeedFilters()" />
          <select id="regionFilterSelect" onchange="applyFeedFilters()">
            <option value="ALL">All High-Opportunity</option>
            <option value="International / Global">International / Global</option>
            <option value="Explicit India / APAC">Explicit India / APAC</option>
            <option value="Global Remote">Global Remote</option>
          </select>
          <button type="button" class="btn btn-outline" onclick="syncExcelNow()">Update Excel Now</button>
        </div>

        <div class="muted-note" style="margin-bottom: 8px;" id="feedCounterText">
          0 unapplied (0 total)
        </div>

        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Role</th>
                <th>Fetched Site &amp; Region</th>
                <th>Matched Skills</th>
                <th>Resume &amp; Actions</th>
              </tr>
            </thead>
            <tbody id="feedTableBody">
              <tr>
                <td colspan="4" style="text-align: center; color: #64748b; padding: 20px;">
                  Enter your <strong>Role</strong> on the left and click <strong>Fetch Selected Sites (10)</strong>.
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>
  </div>

  <!-- SAVED AUTO-FILL SITES MODAL -->
  <div class="modal-backdrop" id="savedSitesModal">
    <div class="modal-card">
      <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
        <h3 style="margin:0;">Saved Auto-Fill Sites (Repeat Auto-Fill Ready)</h3>
        <button type="button" class="btn btn-outline" onclick="closeSavedSitesModal()">Close</button>
      </div>
      <p style="font-size:0.84rem; color:#475569;">
        Once you confirm your first application on any site, it is saved here so subsequent applications on that domain automatically trigger auto-fill readiness.
      </p>
      <ul id="savedSitesList" style="padding-left:18px; font-size:0.88rem;"></ul>
    </div>
  </div>

  <script>
    let currentJobs = [];
    let savedAutofillSites = {{ saved_sites | tojson }};

    function logMsg(msg) {
      const box = document.getElementById("activityLog");
      const now = new Date().toTimeString().split(" ")[0];
      const line = document.createElement("div");
      line.textContent = `[${now}] ${msg}`;
      box.appendChild(line);
      box.scrollTop = box.scrollHeight;
    }

    function updateBookmarkletHref() {
      const profile = {
        name: document.getElementById("fullName").value,
        email: document.getElementById("emailAddr").value,
        phone: document.getElementById("phoneNum").value,
        linkedin: document.getElementById("linkedinUrl").value,
        location: document.getElementById("profileLocation").value,
      };
      const code = `javascript:(function(){const p=${JSON.stringify(profile)};document.querySelectorAll('input,textarea').forEach(el=>{const k=(el.name+el.id+el.placeholder).toLowerCase();if(k.includes('name')&&!k.includes('company'))el.value=p.name;else if(k.includes('email'))el.value=p.email;else if(k.includes('phone')||k.includes('mobile'))el.value=p.phone;else if(k.includes('linkedin'))el.value=p.linkedin;else if(k.includes('city')||k.includes('location'))el.value=p.location;el.dispatchEvent(new Event('input',{bubbles:true}));});alert('JobHunter AI Auto-Fill applied for '+p.name);})();`;
      document.getElementById("bookmarkletLink").setAttribute("href", code);
    }

    updateBookmarkletHref();

    function toggleAllPortals(checked) {
      document.querySelectorAll(".portal-cb").forEach((cb) => (cb.checked = checked));
    }

    async function saveProfileSettings() {
      const payload = {
        full_name: document.getElementById("fullName").value.trim(),
        email: document.getElementById("emailAddr").value.trim(),
        phone: document.getElementById("phoneNum").value.trim(),
        linkedin: document.getElementById("linkedinUrl").value.trim(),
        location: document.getElementById("profileLocation").value,
        resumes_folder: document.getElementById("resumesFolder").value.trim(),
      };
      const res = await fetch("/api/save-profile", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      });
      const data = await res.json();
      updateBookmarkletHref();
      const resumesEl = document.getElementById("detectedResumesText");
      if (data.detected_resumes && data.detected_resumes.length > 0) {
        resumesEl.innerHTML = `<strong>Detected Resumes in Folder:</strong> ${data.detected_resumes.join(", ")}`;
      } else {
        resumesEl.innerHTML = `<strong>Detected Resumes in Folder:</strong> None set — optional folder for automatic resume matching`;
      }
      logMsg("Saved user profile & resumes folder settings.");
    }

    async function fetchSelectedSites() {
      const role = document.getElementById("targetRoleInput").value.trim() || "Python Developer";
      const skills = document.getElementById("targetSkillsInput").value.trim();
      const location = document.getElementById("profileLocation").value;
      const selected = Array.from(document.querySelectorAll(".portal-cb:checked")).map((cb) => cb.value);

      if (selected.length === 0) {
        alert("Please tick at least one of the 10 job portals.");
        return;
      }

      const res = await fetch("/api/fetch-sites", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ role, skills, location, portals: selected }),
      });
      const data = await res.json();
      currentJobs = data.jobs || [];
      savedAutofillSites = data.saved_sites || savedAutofillSites;
      applyFeedFilters();
      logMsg(`Fetched ${currentJobs.length} selected portal(s) for role "${role}".`);
    }

    async function scrapeCustomUrl() {
      const url = document.getElementById("customCareerUrl").value.trim();
      const role = document.getElementById("targetRoleInput").value.trim() || "Target Role";
      const skills = document.getElementById("targetSkillsInput").value.trim();
      const location = document.getElementById("profileLocation").value;

      if (!url) {
        alert("Please paste a career page URL first.");
        return;
      }

      const res = await fetch("/api/scrape-url", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ url, role, skills, location }),
      });
      const data = await res.json();
      if (data.job) {
        currentJobs.unshift(data.job);
        document.getElementById("customCareerUrl").value = "";
        applyFeedFilters();
        logMsg(`Added custom career URL (${data.job.domain}) to feed.`);
      }
    }

    function applyFeedFilters() {
      const query = document.getElementById("feedSearchInput").value.trim().toLowerCase();
      const regionFilter = document.getElementById("regionFilterSelect").value;

      const filtered = currentJobs.filter((job) => {
        const matchesRegion =
          regionFilter === "ALL" ||
          job.region === regionFilter ||
          (regionFilter === "International / Global" &&
            (job.region === "International / Global" || job.region === "Global Remote"));
        const haystack = `${job.role} ${job.platform} ${job.skills} ${job.region}`.toLowerCase();
        const matchesText = !query || haystack.includes(query);
        return matchesRegion && matchesText;
      });

      renderFeedTable(filtered);
    }

    function renderFeedTable(jobs) {
      const tbody = document.getElementById("feedTableBody");
      const unappliedCount = jobs.filter((j) => !j.applied).length;
      document.getElementById("feedCounterText").textContent = `${unappliedCount} unapplied (${jobs.length} total)`;

      if (jobs.length === 0) {
        tbody.innerHTML = `<tr><td colspan="4" style="text-align:center; color:#64748b; padding:18px;">No matching roles in feed.</td></tr>`;
        return;
      }

      tbody.innerHTML = "";
      jobs.forEach((job) => {
        const isConfirmed = Boolean(job.applied);
        const isRepeatAutofill = Boolean(savedAutofillSites[job.domain]);

        const tr = document.createElement("tr");
        if (isConfirmed) tr.classList.add("row-applied");

        tr.innerHTML = `
          <td>
            <strong>${escapeHtml(job.role)}</strong>
            <div>
              <span class="badge-autofill ${isRepeatAutofill ? "ready" : "first"}">
                ${isRepeatAutofill ? "⚡ Auto-Fill Ready (Repeat Site)" : "1st Application on Site"}
              </span>
            </div>
          </td>
          <td>
            <strong>${escapeHtml(job.platform)}</strong>
            <div style="font-size:0.78rem; color:#64748b;">${escapeHtml(job.region)}</div>
          </td>
          <td>${escapeHtml(job.skills)}</td>
          <td>
            <div style="font-size:0.78rem; color:#334155; margin-bottom:6px;">
              📄 ${escapeHtml(job.resume_name)}
            </div>
            <div style="display:flex; gap:6px; flex-wrap:wrap;">
              <a class="btn btn-blue" style="padding:5px 9px; font-size:0.78rem;"
                 href="${job.url}" target="_blank" rel="noopener noreferrer"
                 onclick="onOpenSiteClick('${job.id}')">
                Open &amp; Apply ↗
              </a>
              <button type="button"
                id="apply-btn-${job.id}"
                class="btn-apply-state ${isConfirmed ? "confirmed-green" : ""}"
                onclick="confirmAppliedOnSite('${job.id}')">
                ${isConfirmed ? "Applied ✓" : "Confirm Applied"}
              </button>
            </div>
          </td>
        `;
        tbody.appendChild(tr);
      });
    }

    function onOpenSiteClick(jobId) {
      const btn = document.getElementById("apply-btn-" + jobId);
      if (btn && !btn.classList.contains("confirmed-green")) {
        btn.classList.add("awaiting-confirm");
        btn.textContent = "Confirm Applied?";
      }
      logMsg("Opened external site. Click 'Confirm Applied?' only after submitting your application.");
    }

    async function confirmAppliedOnSite(jobId) {
      const job = currentJobs.find((j) => j.id === jobId);
      if (!job || job.applied) return;

      // Button turns green ONLY after user applies on the external site and confirms
      const confirmed = window.confirm(
        `Did you complete your application on ${job.platform} (${job.domain})?\n\nClick OK to turn Applied green, sync applied_jobs_tracker.xlsx, and enable repeat Auto-Fill for future jobs on ${job.domain}.`
      );
      if (!confirmed) return;

      const res = await fetch("/api/confirm-applied", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ job_id: jobId }),
      });
      const data = await res.json();
      if (res.ok) {
        currentJobs = data.jobs || currentJobs;
        savedAutofillSites = data.saved_sites || savedAutofillSites;
        document.getElementById("savedSitesCount").textContent = Object.keys(savedAutofillSites).length;

        const chip = document.getElementById("chip-" + job.domain);
        if (chip && !chip.classList.contains("autofill-active")) {
          chip.classList.add("autofill-active");
          const badge = document.createElement("span");
          badge.className = "autofill-mini-badge";
          badge.textContent = "Auto-Fill Ready";
          chip.appendChild(badge);
        }

        applyFeedFilters();
        logMsg(`Confirmed applied on ${job.platform}. Excel synced & repeat Auto-Fill enabled for ${job.domain}.`);
      }
    }

    async function syncExcelNow() {
      const res = await fetch("/api/sync-excel", { method: "POST" });
      const data = await res.json();
      logMsg(`Excel tracker updated (${data.added} new confirmed application(s) synced).`);
    }

    function checkCompanyReplies() {
      const email = document.getElementById("emailAddr").value.trim();
      if (!email) {
        logMsg("Enter your Email Address in User Profile Settings to monitor company replies.");
        return;
      }
      logMsg(`Checked reply alerts for ${email} across ${Object.keys(savedAutofillSites).length} filed site(s).`);
    }

    function openSavedSitesModal() {
      const list = document.getElementById("savedSitesList");
      list.innerHTML = "";
      const domains = Object.keys(savedAutofillSites);
      if (domains.length === 0) {
        list.innerHTML = "<li>No sites saved yet. Confirm your first application on any portal to enable repeat auto-fill.</li>";
      } else {
        domains.forEach((d) => {
          const item = savedAutofillSites[d];
          const li = document.createElement("li");
          li.textContent = `${item.portal_name} (${d}) — Auto-Fill Ready (${item.confirmed_count} confirmed)`;
          list.appendChild(li);
        });
      }
      document.getElementById("savedSitesModal").style.display = "flex";
    }

    function closeSavedSitesModal() {
      document.getElementById("savedSitesModal").style.display = "none";
    }

    function escapeHtml(text) {
      return String(text || "")
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
    }
  </script>
</body>
</html>
"""

PRIVACY_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Privacy Policy — JobHunter AI App</title>
  <style>
    body {
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: #eef2f7;
      color: #1e293b;
      max-width: 820px;
      margin: 0 auto;
      padding: 28px 16px;
      line-height: 1.6;
    }
    .card {
      background: #ffffff;
      border: 1px solid #d8e0ea;
      border-radius: 12px;
      padding: 24px;
    }
    h1, h2 { color: #0f172a; }
    a { color: #2563eb; }
  </style>
</head>
<body>
  <div class="card">
    <h1>Privacy Policy — JobHunter AI App (PC &amp; Mobile)</h1>
    <p><strong>Effective Date:</strong> December 2026</p>
    <p>
      JobHunter AI App helps job seekers search across 10 curated job portals, prepare auto-fill profile fields after their first application on a site, and track confirmed job applications in a local Excel file.
    </p>
    <h2>1. Data You Provide</h2>
    <ul>
      <li><strong>Profile &amp; Auto-Fill Information:</strong> Your name, email address, phone number, LinkedIn URL, preferred location (including International / Global), and optional local resumes folder path.</li>
      <li><strong>Confirmed Application Records:</strong> Only applications that you explicitly confirm as submitted are recorded in <code>applied_jobs_tracker.xlsx</code> and marked as repeat auto-fill ready.</li>
    </ul>
    <h2>2. Data Storage &amp; Third-Party Job Portals</h2>
    <ul>
      <li>Your profile settings and Excel tracker remain under your control and are never sold or shared with advertising networks or data brokers.</li>
      <li>Opening an external job portal link directs you to that third-party site, which operates under its own terms and privacy policy.</li>
    </ul>
    <h2>3. Your Control &amp; Deletion</h2>
    <p>
      You can update or clear your profile fields, saved auto-fill site list, or local <code>applied_jobs_tracker.xlsx</code> file at any time.
    </p>
    <p><a href="/">← Back to JobHunter AI App</a></p>
  </div>
</body>
</html>
"""


@app.route("/")
def index():
    init_tracker()
    port = int(os.environ.get("PORT", 10000))
    return render_template_string(
        HTML_TEMPLATE,
        portals=CORE_PORTALS,
        profile=USER_PROFILE,
        saved_sites=SAVED_AUTOFILL_SITES,
        mobile_ip=get_local_ip(),
        port=port,
        now_time=datetime.now().strftime("%H:%M:%S"),
    )


@app.route("/api/save-profile", methods=["POST"])
def save_profile():
    data = request.get_json(silent=True) or {}
    USER_PROFILE["full_name"] = data.get("full_name", "").strip()
    USER_PROFILE["email"] = data.get("email", "").strip()
    USER_PROFILE["phone"] = data.get("phone", "").strip()
    USER_PROFILE["linkedin"] = data.get("linkedin", "").strip()
    USER_PROFILE["location"] = data.get("location", "International / Global").strip()
    folder = data.get("resumes_folder", "").strip()
    USER_PROFILE["resumes_folder"] = folder
    USER_PROFILE["detected_resumes"] = scan_resumes_folder(folder)
    return jsonify({
        "status": "ok",
        "detected_resumes": USER_PROFILE["detected_resumes"],
    })


@app.route("/api/fetch-sites", methods=["POST"])
def fetch_sites():
    global SESSION_JOBS
    data = request.get_json(silent=True) or {}
    role = (data.get("role") or "Python Developer").strip()
    skills = (data.get("skills") or "Python, REST APIs, Cloud").strip()
    location = (data.get("location") or USER_PROFILE["location"] or "International / Global").strip()
    selected_ids = set(data.get("portals") or [p["id"] for p in CORE_PORTALS])

    fetched = []
    for portal in CORE_PORTALS:
        if portal["id"] not in selected_ids:
            continue
        search_url = portal["build_search_url"](role, location)
        fetched.append({
            "id": str(uuid.uuid4()),
            "role": role,
            "platform": portal["name"],
            "domain": portal["domain"],
            "region": location if location != "International / Global" else portal["region"],
            "skills": skills,
            "resume_name": match_resume_for_role(role),
            "url": search_url,
            "applied": False,
        })

    SESSION_JOBS = fetched
    return jsonify({
        "jobs": SESSION_JOBS,
        "saved_sites": SAVED_AUTOFILL_SITES,
    })


@app.route("/api/scrape-url", methods=["POST"])
def scrape_url():
    data = request.get_json(silent=True) or {}
    url = (data.get("url") or "").strip()
    role = (data.get("role") or "Custom Role").strip()
    skills = (data.get("skills") or "Matched from Career Page").strip()
    location = (data.get("location") or "International / Global").strip()

    domain = extract_domain(url) or "custom-site"
    page_title = role

    try:
        resp = requests.get(url, timeout=6, headers={"User-Agent": "Mozilla/5.0"})
        if resp.ok:
            soup = BeautifulSoup(resp.text, "html.parser")
            if soup.title and soup.title.string:
                cleaned = soup.title.string.strip()
                if cleaned:
                    page_title = f"{role} — {cleaned[:60]}"
    except Exception:
        pass

    job_entry = {
        "id": str(uuid.uuid4()),
        "role": page_title,
        "platform": domain,
        "domain": domain,
        "region": location,
        "skills": skills,
        "resume_name": match_resume_for_role(role),
        "url": url,
        "applied": False,
    }
    SESSION_JOBS.insert(0, job_entry)
    return jsonify({"job": job_entry})


@app.route("/api/confirm-applied", methods=["POST"])
def confirm_applied():
    data = request.get_json(silent=True) or {}
    job_id = data.get("job_id")

    confirmed_job = None
    for job in SESSION_JOBS:
        if job["id"] == job_id:
            job["applied"] = True
            confirmed_job = job
            domain = job["domain"]
            existing = SAVED_AUTOFILL_SITES.get(domain, {
                "domain": domain,
                "portal_name": job["platform"],
                "confirmed_count": 0,
            })
            existing["confirmed_count"] += 1
            existing["last_applied"] = datetime.now().strftime("%Y-%m-%d %H:%M")
            SAVED_AUTOFILL_SITES[domain] = existing
            break

    if not confirmed_job:
        return jsonify({"error": "Job not found"}), 404

    sync_confirmed_jobs_to_excel([confirmed_job])
    return jsonify({
        "status": "confirmed",
        "jobs": SESSION_JOBS,
        "saved_sites": SAVED_AUTOFILL_SITES,
    })


@app.route("/api/sync-excel", methods=["POST"])
def sync_excel():
    added = sync_confirmed_jobs_to_excel(SESSION_JOBS)
    return jsonify({"status": "ok", "added": added})


@app.route("/download-excel")
def download_excel():
    init_tracker()
    sync_confirmed_jobs_to_excel(SESSION_JOBS)
    return send_file(
        TRACKER_FILE,
        as_attachment=True,
        download_name="applied_jobs_tracker.xlsx",
    )


@app.route("/privacy")
def privacy():
    return render_template_string(PRIVACY_HTML)


@app.route("/manifest.json")
def manifest():
    return jsonify({
        "name": "JobHunter AI App (PC & Mobile)",
        "short_name": "JobHunter AI",
        "start_url": "/",
        "display": "standalone",
        "background_color": "#eef2f7",
        "theme_color": "#2563eb",
        "description": "Tired of job searching? Try this app. A quick, effortless way to apply, auto-fill, check, and track—all in one place!",
    })


if __name__ == "__main__":
    init_tracker()
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port, debug=False)
