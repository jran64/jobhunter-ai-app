from datetime import datetime
import io
import os
import re
from urllib.parse import urljoin, urlparse
from bs4 import BeautifulSoup
from flask import Flask, jsonify, render_template_string, request, send_file
import openpyxl
import requests

try:
  from pypdf import PdfReader
except ImportError:
  PdfReader = None

try:
  import docx
except ImportError:
  docx = None

app = Flask(__name__)

# Core 10 Job Portals (direct listing URLs instead of generic homepages)
JOB_PORTALS = [
    {
        "id": "naukri",
        "name": "Naukri",
        "url": "https://www.naukri.com/operations-jobs",
    },
    {
        "id": "linkedin",
        "name": "LinkedIn",
        "url": "https://www.linkedin.com/jobs/search/?keywords=Operations",
    },
    {
        "id": "indeed",
        "name": "Indeed",
        "url": "https://in.indeed.com/jobs?q=Operations",
    },
    {
        "id": "foundit",
        "name": "Foundit",
        "url": "https://www.foundit.in/srp/results?query=Operations",
    },
    {
        "id": "wellfound",
        "name": "Wellfound",
        "url": "https://wellfound.com/role/r/operations",
    },
    {
        "id": "instahyre",
        "name": "Instahyre",
        "url": "https://www.instahyre.com/search-jobs/",
    },
    {
        "id": "internshala",
        "name": "Internshala",
        "url": "https://internshala.com/jobs/operations-jobs/",
    },
    {
        "id": "glassdoor",
        "name": "Glassdoor",
        "url": "https://www.glassdoor.co.in/Job/india-operations-jobs-SRCH_IL.0,5_IN115_KO6,16.htm",
    },
    {
        "id": "wwr",
        "name": "We Work Remotely",
        "url": "https://weworkremotely.com/remote-jobs",
    },
    {
        "id": "cutshort",
        "name": "Cutshort / IIMJobs",
        "url": "https://cutshort.io/jobs/operations-jobs",
    },
]

STOPWORDS = {
    "the",
    "and",
    "for",
    "with",
    "you",
    "your",
    "are",
    "this",
    "that",
    "from",
    "have",
    "will",
    "our",
    "job",
    "role",
    "work",
    "team",
    "experience",
    "years",
    "skills",
    "ability",
    "using",
    "including",
    "required",
    "preferred",
    "about",
    "more",
    "view",
    "details",
    "apply",
    "jobs",
}

GENERIC_TITLES = (
    "making top professionals",
    "find your dream job",
    "jobs - recruitment",
    "sign in",
    "log in",
    "privacy policy",
    "terms of use",
    "about us",
    "contact us",
    "pricing",
    "for employers",
)

# Clean initial state (0 jobs populated at startup)
APP_STATE = {
    "profile": {
        "full_name": "",
        "email": "",
        "phone": "",
        "linkedin": "",
        "location": "India (Remote)",
        "resumes_folder": "",
    },
    "resumes": {},  # filename -> extracted text
    "saved_autofill_sites": [],
}

TRACKER_FILE = "applied_jobs_tracker.xlsx"


def tokenize(text: str) -> set[str]:
  words = re.findall(r"\b[a-zA-Z][a-zA-Z0-9+#.-]{2,}\b", (text or "").lower())
  return {w for w in words if w not in STOPWORDS}


def extract_text_from_bytes(filename: str, data: bytes) -> str:
  lower = filename.lower()
  try:
    if lower.endswith((".txt", ".md")):
      return data.decode("utf-8", errors="ignore")
    if lower.endswith(".pdf") and PdfReader:
      reader = PdfReader(io.BytesIO(data))
      return "\n".join(page.extract_text() or "" for page in reader.pages)
    if lower.endswith(".docx") and docx:
      doc = docx.Document(io.BytesIO(data))
      return "\n".join(p.text for p in doc.paragraphs)
  except Exception:
    pass
  return ""


def load_folder_resumes(folder_path: str) -> dict[str, str]:
  loaded = {}
  if not folder_path or not os.path.isdir(folder_path):
    return loaded
  for fname in os.listdir(folder_path):
    fpath = os.path.join(folder_path, fname)
    if os.path.isfile(fpath) and fname.lower().endswith(
        (".pdf", ".docx", ".txt", ".md")
    ):
      with open(fpath, "rb") as f:
        text = extract_text_from_bytes(fname, f.read())
        if text.strip():
          loaded[fname] = text
  return loaded


def get_all_resumes() -> dict[str, str]:
  combined = dict(APP_STATE["resumes"])
  folder = APP_STATE["profile"].get("resumes_folder", "").strip()
  if folder:
    combined.update(load_folder_resumes(folder))
  return combined


def pick_best_resume(
    jd_tokens: set[str], resumes_map: dict[str, str]
) -> str | None:
  if not resumes_map:
    return None
  best_name, best_hits = None, -1
  for fname, rtext in resumes_map.items():
    hits = len(jd_tokens.intersection(tokenize(rtext)))
    if hits > best_hits:
      best_hits = hits
      best_name = fname
  return best_name


def calculate_jd_resume_score(
    title: str, jd_text: str, role_keywords: str
) -> dict:
  jd_tokens = tokenize(f"{title} {jd_text}")
  resumes_map = get_all_resumes()
  resume_text = "\n".join(resumes_map.values())
  resume_tokens = tokenize(resume_text)
  target_tokens = tokenize(role_keywords)
  best_resume = pick_best_resume(jd_tokens, resumes_map)

  if resume_tokens:
    overlap = sorted(jd_tokens.intersection(resume_tokens))
    denom = max(min(len(jd_tokens), 35), 1)
    resume_pts = min(70.0, (len(overlap) / denom) * 100.0)

    if target_tokens:
      role_hits = len(tokenize(title).intersection(target_tokens))
      role_pts = min(30.0, (role_hits / len(target_tokens)) * 30.0)
    else:
      role_pts = 15.0 if jd_text else 10.0

    score = round(min(98.0, max(25.0, resume_pts + role_pts)), 1)
    hint = (
        f"{len(overlap)} resume & JD keyword hits"
        if overlap
        else "Low resume keyword overlap"
    )
    return {
        "score": score,
        "matched_skills": overlap[:8],
        "score_hint": hint,
        "best_resume": best_resume,
    }

  # Fallback when no resume is uploaded/configured yet
  if target_tokens:
    role_hits = sorted(jd_tokens.intersection(target_tokens))
    if role_hits:
      score = round(min(85.0, 50.0 + len(role_hits) * 12.0), 1)
      hint = (
          f"Role filter hit ({', '.join(role_hits[:2])}) — upload resume for"
          " full JD score"
      )
    else:
      score = 35.0
      hint = "No role filter match — upload resume for JD score"
    return {
        "score": score,
        "matched_skills": role_hits[:6],
        "score_hint": hint,
        "best_resume": None,
    }

  return {
      "score": 40.0,
      "matched_skills": [],
      "score_hint": "Upload resume or set role keyword to score JD fit",
      "best_resume": None,
  }


def classify_region(text: str) -> str:
  lower = text.lower()
  if any(
      k in lower
      for k in (
          "india",
          "bangalore",
          "bengaluru",
          "hyderabad",
          "mumbai",
          "delhi",
          "pune",
          "chennai",
          "apac",
          "₹",
      )
  ):
    return "India / APAC"
  return "International / Global"


def fetch_full_jd(url: str, fallback_text: str) -> str:
  """Attempts to fetch deeper JD text from a direct job link; falls back cleanly if blocked."""
  try:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"}
    r = requests.get(url, headers=headers, timeout=6)
    if r.status_code == 200:
      soup = BeautifulSoup(r.text, "html.parser")
      for tag in soup(["script", "style", "nav", "footer", "header"]):
        tag.decompose()
      body_text = " ".join(soup.get_text(" ", strip=True).split())
      if len(body_text) > 150:
        return body_text[:2500]
  except Exception:
    pass
  return fallback_text


def scrape_url(url: str, source_name: str, role_keywords: str) -> list[dict]:
  headers = {
      "User-Agent": (
          "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
          " (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
      ),
      "Accept-Language": "en-US,en;q=0.9",
  }
  resp = requests.get(url, headers=headers, timeout=12)
  resp.raise_for_status()
  soup = BeautifulSoup(resp.text, "html.parser")

  domain = urlparse(url).netloc.replace("www.", "")
  jobs = []
  seen_titles = set()
  target_tokens = tokenize(role_keywords)

  for a in soup.find_all("a", href=True):
    raw_title = " ".join(a.get_text(" ", strip=True).split())
    if len(raw_title) < 6 or len(raw_title) > 130:
      continue
    lower_title = raw_title.lower()
    if any(g in lower_title for g in GENERIC_TITLES):
      continue
    if lower_title in seen_titles:
      continue

    href = urljoin(url, a["href"])
    is_job_path = any(
        seg in href.lower()
        for seg in (
            "/job",
            "/jobs/",
            "/role/",
            "/careers/",
            "/position",
            "ashbyhq.com/",
            "greenhouse.io/",
            "lever.co/",
        )
    )
    has_role_word = any(
        w in lower_title
        for w in (
            "analyst",
            "manager",
            "operations",
            "engineer",
            "lead",
            "director",
            "specialist",
            "associate",
            "executive",
            "qa",
            "audit",
            "consultant",
            "coordinator",
            "supply chain",
        )
    )
    if not (is_job_path or has_role_word):
      continue

    card_text = (
        " ".join(a.parent.get_text(" ", strip=True).split())[:800]
        if a.parent
        else raw_title
    )
    if target_tokens and not tokenize(f"{raw_title} {card_text}").intersection(
        target_tokens
    ):
      continue

    seen_titles.add(lower_title)
    # Fetch deeper JD text for top 8 results so scoring & JD modal have rich text
    jd_text = (
        fetch_full_jd(href, card_text) if len(jobs) < 8 else card_text
    )
    scoring = calculate_jd_resume_score(raw_title, jd_text, role_keywords)

    jobs.append({
        "id": f"{domain}-{len(jobs)+1}",
        "title": raw_title,
        "platform": source_name,
        "domain": domain,
        "url": href,
        "jd_text": jd_text,
        "region": classify_region(f"{raw_title} {card_text}"),
        "score": scoring["score"],
        "score_hint": scoring["score_hint"],
        "matched_skills": scoring["matched_skills"],
        "best_resume": scoring["best_resume"],
        "autofill_ready": domain in APP_STATE["saved_autofill_sites"],
        "applied": False,
        "note": "",
    })
    if len(jobs) >= 15:
      break

  return jobs


def sync_excel_tracker(job: dict):
  if os.path.exists(TRACKER_FILE):
    wb = openpyxl.load_workbook(TRACKER_FILE)
    ws = wb.active
  else:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Applied Jobs"
    ws.append([
        "Date Applied",
        "Role Title",
        "Platform",
        "JD & Resume Match %",
        "Matched Skills",
        "Resume Link / File",
        "JD Summary",
        "JD Link",
        "Note",
    ])

  ws.append([
      datetime.now().strftime("%Y-%m-%d %H:%M"),
      job.get("title", ""),
      job.get("platform", ""),
      f"{job.get('score', 0)}%",
      ", ".join(job.get("matched_skills", [])),
      job.get("best_resume") or "Default Profile",
      (job.get("jd_text") or "")[:300],
      job.get("url", ""),
      job.get("note", ""),
  ])
  wb.save(TRACKER_FILE)


@app.route("/manifest.json")
def manifest():
  return jsonify({
      "name": "JobHunter AI App",
      "short_name": "JobHunter AI",
      "start_url": "/",
      "display": "standalone",
      "background_color": "#f8fafc",
      "theme_color": "#0f766e",
  })


@app.route("/privacy")
def privacy():
  return (
      "<h2>JobHunter AI App — Privacy Policy</h2>"
      "<p>Your profile details, uploaded resumes, and application tracker stay"
      " within your active session and local tracker file. No personal data is"
      " sold or shared with third parties.</p>"
  )


@app.route("/api/profile", methods=["POST"])
def save_profile():
  data = request.form
  APP_STATE["profile"].update({
      "full_name": data.get("full_name", "").strip(),
      "email": data.get("email", "").strip(),
      "phone": data.get("phone", "").strip(),
      "linkedin": data.get("linkedin", "").strip(),
      "location": data.get("location", "India (Remote)").strip(),
      "resumes_folder": data.get("resumes_folder", "").strip(),
  })
  for f in request.files.getlist("resume_files"):
    if f and f.filename:
      text = extract_text_from_bytes(f.filename, f.read())
      if text.strip():
        APP_STATE["resumes"][f.filename] = text

  resumes_map = get_all_resumes()
  return jsonify({
      "ok": True,
      "resumes": list(resumes_map.keys()),
      "profile": APP_STATE["profile"],
  })


@app.route("/api/scrape", methods=["POST"])
def api_scrape():
  payload = request.get_json(force=True)
  custom_url = (payload.get("custom_url") or "").strip()
  selected_ids = payload.get("portal_ids") or []
  role_keywords = (payload.get("role_keywords") or "").strip()

  targets = []
  if custom_url:
    if not custom_url.startswith(("http://", "https://")):
      custom_url = "https://" + custom_url
    targets.append(
        {"name": urlparse(custom_url).netloc or "Custom Site", "url": custom_url}
    )

  for p in JOB_PORTALS:
    if p["id"] in selected_ids:
      targets.append({"name": p["name"], "url": p["url"]})

  all_jobs = []
  logs = []
  for t in targets:
    try:
      found = scrape_url(t["url"], t["name"], role_keywords)
      all_jobs.extend(found)
      logs.append(f"Fetched {t['url']} ({len(found)} clean job(s))")
    except Exception as e:
      logs.append(f"[!] Error ({t['url']}): {e}")

  all_jobs.sort(key=lambda j: j["score"], reverse=True)
  return jsonify({"jobs": all_jobs, "logs": logs})


@app.route("/api/apply", methods=["POST"])
def api_apply():
  job = request.get_json(force=True)
  domain = job.get("domain", "")
  if domain and domain not in APP_STATE["saved_autofill_sites"]:
    APP_STATE["saved_autofill_sites"].append(domain)
  sync_excel_tracker(job)
  return jsonify({
      "ok": True,
      "saved_sites": APP_STATE["saved_autofill_sites"],
  })


@app.route("/api/tracker")
def download_tracker():
  if not os.path.exists(TRACKER_FILE):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Date Applied", "Role Title", "Platform", "Match %", "JD Link"])
    wb.save(TRACKER_FILE)
  return send_file(TRACKER_FILE, as_attachment=True)


HTML_PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <link rel="manifest" href="/manifest.json" />
  <title>JobHunter AI App (PC & Mobile)</title>
  <style>
    body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif; background: #f8fafc; color: #0f172a; margin: 0; padding: 20px; }
    .container { max-width: 1160px; margin: 0 auto; }
    .card { background: #fff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 18px; margin-bottom: 18px; box-shadow: 0 1px 2px rgba(0,0,0,0.03); }
    h1 { margin: 0 0 6px; font-size: 22px; }
    h3 { margin: 0 0 12px; font-size: 16px; color: #1e293b; }
    .grid { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 10px; }
    label { display: block; font-size: 11px; font-weight: 700; color: #475569; margin-bottom: 4px; text-transform: uppercase; }
    input[type="text"], input[type="email"], select, textarea { width: 100%; box-sizing: border-box; padding: 8px 10px; border: 1px solid #cbd5e1; border-radius: 6px; font-size: 13px; }
    button { background: #2563eb; color: #fff; border: none; border-radius: 6px; padding: 7px 12px; font-size: 12px; font-weight: 600; cursor: pointer; }
    button:hover { background: #1d4ed8; }
    button.secondary { background: #f1f5f9; color: #1e293b; border: 1px solid #cbd5e1; }
    button.amber { background: #d97706; }
    button.green { background: #059669; }
    button.purple { background: #7c3aed; }
    .action-stack { display: flex; flex-wrap: wrap; gap: 5px; margin-top: 6px; }
    .portals { display: flex; flex-wrap: wrap; gap: 10px; margin: 10px 0; font-size: 13px; }
    .log-box { background: #0f172a; color: #cbd5e1; font-family: monospace; font-size: 12px; padding: 10px; border-radius: 6px; max-height: 110px; overflow-y: auto; }
    table { width: 100%; border-collapse: collapse; margin-top: 12px; font-size: 13px; }
    th, td { text-align: left; padding: 12px 10px; border-bottom: 1px solid #e2e8f0; vertical-align: top; }
    th { background: #f1f5f9; font-size: 11px; color: #475569; }
    tr.applied-row { background: #ecfdf5; }
    .badge { display: inline-block; padding: 2px 7px; border-radius: 999px; font-size: 11px; background: #e0f2fe; color: #0369a1; margin-right: 4px; }
    .skill-pill { display: inline-block; padding: 2px 6px; border-radius: 4px; font-size: 11px; background: #f1f5f9; color: #334155; margin: 2px; }
    .empty-state { text-align: center; padding: 40px 16px; color: #64748b; }
    .modal-backdrop { display: none; position: fixed; inset: 0; background: rgba(15,23,42,0.55); align-items: center; justify-content: center; z-index: 50; }
    .modal { background: #fff; border-radius: 10px; max-width: 640px; width: 92%; max-height: 82vh; overflow-y: auto; padding: 20px; box-shadow: 0 10px 25px rgba(0,0,0,0.2); }
  </style>
</head>
<body>
<div class="container">
  <div class="card">
    <h1>JobHunter AI App (PC &amp; Mobile)</h1>
    <div style="font-size: 13px; color: #475569;">
      Apply smarter, track every opportunity, and score jobs directly against your JD &amp; Resume. • <a href="/privacy">Privacy Policy</a>
    </div>
  </div>

  <!-- Profile & Resume Settings -->
  <div class="card">
    <h3>⚙️ User Profile &amp; Resume Matching Settings</h3>
    <form id="profileForm" enctype="multipart/form-data">
      <div class="grid">
        <div><label>Full Name</label><input type="text" id="pName" name="full_name" placeholder="Your Full Name" /></div>
        <div><label>Email Address</label><input type="email" id="pEmail" name="email" placeholder="you@gmail.com" /></div>
        <div><label>Phone Number</label><input type="text" id="pPhone" name="phone" placeholder="+91 9876543210" /></div>
        <div><label>LinkedIn URL</label><input type="text" id="pLinkedin" name="linkedin" placeholder="https://linkedin.com/in/yourprofile" /></div>
        <div><label>Location</label><input type="text" id="pLocation" name="location" value="India (Remote)" /></div>
        <div><label>Upload Resumes (PDF / DOCX / TXT)</label><input type="file" name="resume_files" multiple accept=".pdf,.docx,.txt,.md" /></div>
        <div><label>Or Local Resumes Folder Path</label><input type="text" name="resumes_folder" placeholder="Optional local folder path" /></div>
      </div>
      <div style="margin-top: 12px; display: flex; flex-wrap: wrap; align-items: center; gap: 12px;">
        <button type="submit">💾 Save Profile &amp; Resumes</button>
        <span id="resumeStatus" style="font-size: 12px; color: #475569;">Detected Resumes: None set</span>
      </div>
    </form>
  </div>

  <!-- Custom Site Scraper & Job Portals (Starts Clean & Unticked) -->
  <div class="card">
    <h3>🌐 Custom Site Scraper &amp; Job Portals</h3>
    <div style="display: flex; gap: 8px; margin-bottom: 10px;">
      <input type="text" id="customUrl" placeholder="Paste clean career page URL (e.g. https://jobs.ashbyhq.com/zapier or https://weworkremotely.com/remote-jobs)" />
      <button onclick="runScrape(false)">Scrape &amp; Score</button>
    </div>

    <div class="portals">
      <label style="display:inline-flex; align-items:center; gap:4px; text-transform:none; font-size:13px;">
        <input type="checkbox" id="selectAll" onchange="toggleAllPortals(this.checked)" /> Select All
      </label>
      {% for p in portals %}
      <label style="display:inline-flex; align-items:center; gap:4px; text-transform:none; font-weight:500; font-size:13px;">
        <input type="checkbox" class="portal-cb" value="{{ p.id }}" /> {{ p.name }}
      </label>
      {% endfor %}
    </div>

    <div style="font-size: 12px; color: #475569; margin: 8px 0;">
      <strong>Saved Auto-Fill Sites:</strong> <span id="savedSitesCount">0</span> •
      <strong>Excel Tracker:</strong> <code>applied_jobs_tracker.xlsx</code> •
      <strong>Session Rule:</strong> Applied jobs turn green now and clear automatically when you close/reopen the browser.
    </div>

    <div style="margin: 10px 0;">
      <label>Discipline / Role Keyword Filter (Optional)</label>
      <input type="text" id="roleKeywords" placeholder="e.g. Data Analyst, QA, Audit, Power BI, Operations..." />
    </div>

    <div style="display: flex; flex-wrap: wrap; gap: 8px;">
      <button onclick="runScrape(false)">Fetch Selected Sites</button>
      <button class="secondary" onclick="runScrape(true)">Fetch All 10 Portals</button>
      <button class="secondary" onclick="showSavedSites()">Saved Auto-Fill Sites</button>
      <button class="amber" onclick="window.location='/api/tracker'">Open Excel Tracker</button>
    </div>
  </div>

  <!-- Live Feed & Results -->
  <div class="card">
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
      <h3 style="margin:0;">📨 Live Feed &amp; JD Match Board</h3>
      <a id="bookmarkletLink" href="#" style="font-size:12px; color:#2563eb; font-weight:600; text-decoration:none;">⚡ Form Auto-Fill Bookmarklet</a>
    </div>
    <div class="log-box" id="logBox">[Ready] Clean workspace initialized. 0 jobs populated on start.</div>

    <div style="display: flex; flex-wrap: wrap; gap: 10px; margin-top: 14px; align-items: center;">
      <input type="text" id="searchFilter" placeholder="Filter title, company, skill..." oninput="renderJobs()" style="max-width: 300px;" />
      <select id="regionFilter" onchange="renderJobs()" style="max-width: 210px;">
        <option value="ALL">All Opportunities</option>
        <option value="India / APAC">India / APAC</option>
        <option value="International / Global">International / Global</option>
      </select>
      <label style="display:inline-flex; align-items:center; gap:5px; text-transform:none; font-size:13px; margin:0;">
        <input type="checkbox" id="unappliedOnly" checked onchange="renderJobs()" /> Unapplied Only
      </label>
      <span id="jobCount" style="font-size: 12px; color: #64748b; margin-left: auto;">0 jobs</span>
    </div>

    <div id="tableContainer">
      <div class="empty-state">
        Clean start — no jobs loaded yet.<br/>
        Upload your resume above, then paste a career URL or tick portals and click <strong>Fetch Selected Sites</strong>.
      </div>
    </div>
  </div>
</div>

<!-- Modal for JD, Interview Prep, Mock Test, Note, and Auto-Fill -->
<div class="modal-backdrop" id="modalBackdrop" onclick="if(event.target===this) closeModal()">
  <div class="modal">
    <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:12px;">
      <h3 id="modalTitle" style="margin:0;">Details</h3>
      <button class="secondary" onclick="closeModal()">✕ Close</button>
    </div>
    <div id="modalBody" style="font-size: 13px; line-height: 1.55; color: #1e293b;"></div>
  </div>
</div>

<script>
  let JOBS = [];
  let SAVED_SITES = [];

  function logMsg(msg) {
    const box = document.getElementById("logBox");
    const ts = new Date().toTimeString().split(" ")[0];
    box.innerHTML += `<br>[${ts}] ${msg}`;
    box.scrollTop = box.scrollHeight;
  }

  function toggleAllPortals(checked) {
    document.querySelectorAll(".portal-cb").forEach(cb => cb.checked = checked);
  }

  function updateBookmarklet() {
    const name = document.getElementById("pName").value || "";
    const email = document.getElementById("pEmail").value || "";
    const phone = document.getElementById("pPhone").value || "";
    const linkedin = document.getElementById("pLinkedin").value || "";
    const code = `javascript:(function(){const d={name:${JSON.stringify(name)},email:${JSON.stringify(email)},phone:${JSON.stringify(phone)},linkedin:${JSON.stringify(linkedin)}};document.querySelectorAll('input').forEach(i=>{const k=(i.name+i.id+i.placeholder).toLowerCase();if(k.includes('name')&&d.name)i.value=d.name;if(k.includes('mail')&&d.email)i.value=d.email;if((k.includes('phone')||k.includes('tel'))&&d.phone)i.value=d.phone;if(k.includes('linkedin')&&d.linkedin)i.value=d.linkedin;});alert('JobHunter AI Profile Auto-Filled!');})();`;
    document.getElementById("bookmarkletLink").href = code;
  }
  updateBookmarklet();

  document.getElementById("profileForm").addEventListener("submit", async (e) => {
    e.preventDefault();
    updateBookmarklet();
    const formData = new FormData(e.target);
    const res = await fetch("/api/profile", { method: "POST", body: formData });
    const data = await res.json();
    const list = data.resumes.length ? data.resumes.join(", ") : "None set";
    document.getElementById("resumeStatus").textContent = "Detected Resumes: " + list;
    logMsg("Profile saved. Active resumes: " + list);
  });

  async function runScrape(fetchAll) {
    const customUrl = document.getElementById("customUrl").value.trim();
    const roleKeywords = document.getElementById("roleKeywords").value.trim();
    const portalIds = fetchAll
      ? Array.from(document.querySelectorAll(".portal-cb")).map(cb => cb.value)
      : Array.from(document.querySelectorAll(".portal-cb:checked")).map(cb => cb.value);

    if (!customUrl && portalIds.length === 0) {
      logMsg("Select at least one portal or paste a Custom Site URL first.");
      return;
    }

    logMsg("Scraping and scoring against JD & Resume...");
    const res = await fetch("/api/scrape", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ custom_url: customUrl, portal_ids: portalIds, role_keywords: roleKeywords })
    });
    const data = await res.json();
    (data.logs || []).forEach(logMsg);
    JOBS = data.jobs || [];
    renderJobs();
  }

  function renderJobs() {
    const q = document.getElementById("searchFilter").value.toLowerCase();
    const region = document.getElementById("regionFilter").value;
    const unappliedOnly = document.getElementById("unappliedOnly").checked;

    const filtered = JOBS.filter(j => {
      if (unappliedOnly && j.applied) return false;
      if (region !== "ALL" && j.region !== region) return false;
      if (q && !(j.title + " " + j.platform + " " + j.matched_skills.join(" ")).toLowerCase().includes(q)) return false;
      return true;
    });

    document.getElementById("jobCount").textContent = `${filtered.length} shown (${JOBS.length} total)`;
    const container = document.getElementById("tableContainer");

    if (filtered.length === 0) {
      container.innerHTML = `<div class="empty-state">No jobs in current view.</div>`;
      return;
    }

    let rows = filtered.map(j => `
      <tr class="${j.applied ? 'applied-row' : ''}">
        <td>
          <a href="${j.url}" target="_blank" style="font-weight: 600; color: #1d4ed8; text-decoration: none;">${j.title}</a>
          <div style="font-size: 12px; color: #64748b; margin: 4px 0;">${j.platform} (${j.domain})</div>
          <span class="badge">${j.region}</span>
          ${j.autofill_ready ? '<span class="badge" style="background:#fef3c7;color:#92400e;">⚡ Auto-Fill Ready</span>' : ''}
          ${j.note ? `<div style="font-size:11px; color:#0f766e; margin-top:4px;">📝 Note: ${j.note}</div>` : ''}
        </td>
        <td>
          <strong style="font-size: 15px; color: #0f766e;">${j.score}%</strong>
          <div style="font-size: 11px; color: #475569; margin-top: 3px;">${j.score_hint}</div>
        </td>
        <td>
          ${j.matched_skills.length
            ? j.matched_skills.map(s => `<span class="skill-pill">${s}</span>`).join("")
            : '<span style="color:#94a3b8;font-size:12px;">—</span>'}
        </td>
        <td>
          <div style="font-size: 11px; color: #475569;">
            📄 Resume: <strong>${j.best_resume || "None uploaded"}</strong>
          </div>
          <div class="action-stack">
            <button class="secondary" onclick="openJD('${j.id}')">📄 JD</button>
            <button class="purple" onclick="openPrep('${j.id}')">🎯 Interview Prep</button>
            <button class="secondary" onclick="openMock('${j.id}')">📝 Mock Test</button>
            <button class="secondary" onclick="copyAutoFill('${j.id}')">📋 Auto-Fill Note</button>
            <button class="secondary" onclick="addNote('${j.id}')">Note</button>
            <button class="green" onclick="markApplied('${j.id}')">${j.applied ? "Applied ✓" : "Apply"}</button>
          </div>
        </td>
      </tr>
    `).join("");

    container.innerHTML = `
      <table>
        <thead>
          <tr>
            <th style="width: 34%;">ROLE &amp; PLATFORM</th>
            <th style="width: 22%;">
              JD &amp; RESUME MATCH
              <div style="font-weight:400; font-size:10px; color:#64748b;">Keyword &amp; skill overlap (not hiring odds)</div>
            </th>
            <th style="width: 18%;">MATCHED SKILLS</th>
            <th style="width: 26%;">RESUME &amp; ACTIONS</th>
          </tr>
        </thead>
        <tbody>${rows}</tbody>
      </table>
    `;
  }

  function openModal(title, html) {
    document.getElementById("modalTitle").textContent = title;
    document.getElementById("modalBody").innerHTML = html;
    document.getElementById("modalBackdrop").style.display = "flex";
  }
  function closeModal() {
    document.getElementById("modalBackdrop").style.display = "none";
  }

  function openJD(id) {
    const j = JOBS.find(x => x.id === id);
    openModal(`Job Description — ${j.title}`, `<p><strong>Platform:</strong> ${j.platform} | <strong>Match:</strong> ${j.score}% (${j.score_hint})</p><hr/><p>${j.jd_text}</p><p><a href="${j.url}" target="_blank">Open Original Posting ↗</a></p>`);
  }

  function openPrep(id) {
    const j = JOBS.find(x => x.id === id);
    const skills = j.matched_skills.length ? j.matched_skills.join(", ") : "core role workflows";
    openModal(`🎯 Interview Prep — ${j.title}`, `
      <ul>
        <li><strong>Role Focus:</strong> Walk through a measurable project where you improved <em>${skills}</em>.</li>
        <li><strong>Process &amp; Metrics:</strong> Which KPIs do you track weekly for ${j.title}?</li>
        <li><strong>Scenario Question:</strong> Describe a bottleneck you diagnosed and resolved end-to-end.</li>
      </ul>
    `);
  }

  function openMock(id) {
    const j = JOBS.find(x => x.id === id);
    const topSkill = j.matched_skills[0] || "Operations / Analysis";
    openModal(`📝 Mock Test — ${j.title}`, `
      <p><strong>Q1:</strong> For a <em>${j.title}</em> role emphasizing <strong>${topSkill}</strong>, what is your first step when data or SLA numbers conflict across two teams?</p>
      <p><strong>Q2:</strong> Outline a 30-60-90 day plan to improve turnaround time and reporting accuracy.</p>
      <textarea rows="4" placeholder="Draft your practice answers here..."></textarea>
    `);
  }

  function copyAutoFill(id) {
    const j = JOBS.find(x => x.id === id);
    const name = document.getElementById("pName").value || "Candidate";
    const email = document.getElementById("pEmail").value || "";
    const phone = document.getElementById("pPhone").value || "";
    const skills = j.matched_skills.slice(0, 4).join(", ") || "relevant domain skills";
    const note = `Hi Hiring Team,\n\nI am applying for ${j.title}. My background aligns closely with ${skills}.\n\nBest regards,\n${name} | ${email} | ${phone}`;
    navigator.clipboard?.writeText(note);
    openModal("📋 Copied Profile & Cover Note", `<textarea rows="6">${note}</textarea>`);
  }

  function addNote(id) {
    const j = JOBS.find(x => x.id === id);
    const val = prompt("Add application note:", j.note || "");
    if (val !== null) {
      j.note = val.trim();
      renderJobs();
    }
  }

  function showSavedSites() {
    openModal("⚡ Saved Auto-Fill Sites", SAVED_SITES.length
      ? `<ul>${SAVED_SITES.map(s => `<li>${s}</li>`).join("")}</ul>`
      : "<p>No sites saved yet. Click <strong>Apply</strong> on any listing to mark its domain ready for repeat auto-fill.</p>");
  }

  async function markApplied(jobId) {
    const job = JOBS.find(j => j.id === jobId);
    if (!job) return;
    job.applied = true;
    job.autofill_ready = true;
    window.open(job.url, "_blank");
    const res = await fetch("/api/apply", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(job)
    });
    const data = await res.json();
    SAVED_SITES = data.saved_sites || [];
    document.getElementById("savedSitesCount").textContent = SAVED_SITES.length;
    logMsg(`Applied & auto-synced Excel tracker: ${job.title}`);
    renderJobs();
  }
</script>
</body>
</html>
"""


@app.route("/")
def index():
  return render_template_string(HTML_PAGE, portals=JOB_PORTALS)


if __name__ == "__main__":
  port = int(os.environ.get("PORT", 10000))
  app.run(host="0.0.0.0", port=port)
