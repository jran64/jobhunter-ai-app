import html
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
STATE_FILE = os.path.join(DATA_DIR, "workspace_state.json")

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

DEFAULT_STATE = {
    "profile": {
        "full_name": "",
        "email": "",
        "phone": "",
        "location": "",
        "target_roles": "",
        "skills": "",
        "summary": "",
        "resume_text": "",
    },
    "applications": [],
    "pro": {
        "enabled": False,
        "email_tracking_enabled": False,
        "tracked_inbox": "",
        "interview_focus": "",
        "interview_notes": "",
    },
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
    <p>JobHunter AI couldn't reach the network. Saved local profile, resume, and tracker data remain available in your browser.</p>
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
    <div class="meta">Last updated: December 10, 2026 &bull; App: JobHunter AI</div>
    <p>JobHunter AI helps job seekers discover roles across external job boards, organize application tracking, prepare auto-fill profile fields, and access optional Pro tools. We do not sell personal profile information or uploaded resumes to third-party data brokers.</p>

    <h2>1. Information Handled</h2>
    <ul>
      <li><strong>Profile &amp; Auto-Fill Data:</strong> Name, contact details, location, target roles, skills, career summary, and application notes you enter to speed up job applications.</li>
      <li><strong>Uploaded Resumes:</strong> Resume files or text you upload for parsing, tailoring, or application auto-fill preparation.</li>
      <li><strong>Application Tracker Logs:</strong> Roles, companies, portals, application dates, and status stages you record.</li>
      <li><strong>Technical &amp; Diagnostic Data:</strong> Basic request logs, offline/cache state, and diagnostics needed for reliable operation.</li>
    </ul>

    <h2>2. Optional Pro Features</h2>
    <ul>
      <li><strong>Email Reply Tracking (Pro):</strong> When explicitly opted into by you, only permitted reply/thread updates needed to surface application responses are used, and you can disable or disconnect at any time.</li>
      <li><strong>Interview Prep (Pro):</strong> Target roles, prompts, or notes you provide for interview preparation are used to generate practice prompts, talking points, and preparation notes.</li>
    </ul>

    <h2>3. External Job Portals &amp; Billing</h2>
    <p>JobHunter AI links out to third-party job boards (Naukri, LinkedIn, Indeed, Foundit, Wellfound, Instahyre, Internshala, Glassdoor, We Work Remotely, and Cutshort / IIMJobs). Any information you submit on an external portal is governed by that portal's privacy policy. Where paid Pro features or subscriptions are offered, billing is handled through the applicable store or payment provider.</p>

    <h2>4. Data Control &amp; Contact</h2>
    <p>You can edit or clear your saved workspace data anytime or request support and data deletion via <a href="https://github.com/jran64/jobhunter-ai-app" target="_blank" rel="noopener noreferrer">github.com/jran64/jobhunter-ai-app</a>.</p>
  </main>
</body>
</html>
"""


def load_state() -> dict:
    merged = json.loads(json.dumps(DEFAULT_STATE))
    if os.path.isfile(STATE_FILE):
        try:
            with open(STATE_FILE, "r", encoding="utf-8") as f:
                raw = json.load(f)
            if isinstance(raw, dict):
                if isinstance(raw.get("profile"), dict):
                    merged["profile"].update(raw["profile"])
                if isinstance(raw.get("applications"), list):
                    merged["applications"] = raw["applications"]
                if isinstance(raw.get("pro"), dict):
                    merged["pro"].update(raw["pro"])
        except Exception:
            pass
    return merged


def save_state(state: dict) -> None:
    clean = {
        "profile": {
            "full_name": str(state.get("profile", {}).get("full_name", "")),
            "email": str(state.get("profile", {}).get("email", "")),
            "phone": str(state.get("profile", {}).get("phone", "")),
            "location": str(state.get("profile", {}).get("location", "")),
            "target_roles": str(state.get("profile", {}).get("target_roles", "")),
            "skills": str(state.get("profile", {}).get("skills", "")),
            "summary": str(state.get("profile", {}).get("summary", "")),
            "resume_text": str(state.get("profile", {}).get("resume_text", "")),
        },
        "applications": state.get("applications", []) if isinstance(state.get("applications"), list) else [],
        "pro": {
            "enabled": bool(state.get("pro", {}).get("enabled", False)),
            "email_tracking_enabled": bool(state.get("pro", {}).get("email_tracking_enabled", False)),
            "tracked_inbox": str(state.get("pro", {}).get("tracked_inbox", "")),
            "interview_focus": str(state.get("pro", {}).get("interview_focus", "")),
            "interview_notes": str(state.get("pro", {}).get("interview_notes", "")),
        },
    }
    with open(STATE_FILE, "w", encoding="utf-8") as f:
        json.dump(clean, f, indent=2)


def build_home_html() -> str:
    portal_items = "\n".join(
        f'        <a class="portal-chip" href="{html.escape(url)}" target="_blank" rel="noopener noreferrer">{html.escape(name)}</a>'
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
  <title>JobHunter AI — Job Search, Auto-Fill &amp; Application Tracker</title>
  <style>
    :root {{
      --bg: #0f172a;
      --panel: #1e293b;
      --panel-2: #0b1120;
      --border: #334155;
      --text: #f8fafc;
      --muted: #94a3b8;
      --accent: #38bdf8;
      --accent-dark: #0f172a;
      --success: #22c55e;
    }}
    * {{ box-sizing: border-box; }}
    body {{ font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif; background: var(--bg); color: var(--text); margin: 0; padding: 1.5rem 1rem 3rem; line-height: 1.5; }}
    .wrap {{ max-width: 1040px; margin: 0 auto; display: grid; gap: 1.25rem; }}
    header, section, footer {{ background: var(--panel); border: 1px solid var(--border); border-radius: 16px; padding: 1.5rem; }}
    .hero {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 1rem; flex-wrap: wrap; }}
    h1 {{ margin: 0 0 0.35rem; font-size: 1.75rem; }}
    h2 {{ margin: 0 0 0.75rem; font-size: 1.2rem; color: var(--accent); }}
    p {{ margin: 0; color: #cbd5e1; }}
    .badge {{ display: inline-flex; align-items: center; gap: 0.4rem; background: rgba(56, 189, 248, 0.14); color: var(--accent); border: 1px solid rgba(56, 189, 248, 0.35); padding: 0.35rem 0.75rem; border-radius: 999px; font-size: 0.85rem; font-weight: 600; }}
    .portals {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(175px, 1fr)); gap: 0.65rem; margin-top: 0.75rem; }}
    .portal-chip {{ display: block; padding: 0.7rem 0.9rem; background: var(--panel-2); color: var(--accent); text-decoration: none; border: 1px solid var(--border); border-radius: 10px; font-weight: 600; text-align: center; }}
    .portal-chip:hover {{ border-color: var(--accent); transform: translateY(-1px); }}
    .grid-2 {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 1.25rem; }}
    label {{ display: block; font-size: 0.88rem; color: #cbd5e1; margin-bottom: 0.3rem; font-weight: 500; }}
    input, textarea, select {{ width: 100%; background: var(--panel-2); color: var(--text); border: 1px solid var(--border); border-radius: 10px; padding: 0.6rem 0.75rem; font: inherit; margin-bottom: 0.8rem; }}
    textarea {{ min-height: 84px; resize: vertical; }}
    .btn-row {{ display: flex; gap: 0.6rem; flex-wrap: wrap; align-items: center; }}
    button {{ background: var(--accent); color: var(--accent-dark); border: none; border-radius: 10px; padding: 0.65rem 1.05rem; font-weight: 700; cursor: pointer; }}
    button.secondary {{ background: #334155; color: var(--text); }}
    button.danger {{ background: #ef4444; color: #ffffff; }}
    .autofill-box {{ background: var(--panel-2); border: 1px dashed var(--border); border-radius: 12px; padding: 0.9rem; margin-top: 0.85rem; white-space: pre-wrap; font-size: 0.9rem; color: #e2e8f0; }}
    table {{ width: 100%; border-collapse: collapse; margin-top: 0.75rem; font-size: 0.92rem; }}
    th, td {{ text-align: left; padding: 0.6rem 0.5rem; border-bottom: 1px solid var(--border); }}
    th {{ color: var(--muted); font-size: 0.82rem; text-transform: uppercase; letter-spacing: 0.04em; }}
    .status-msg {{ font-size: 0.88rem; color: var(--success); min-height: 1.2rem; }}
    .pro-banner {{ display: flex; justify-content: space-between; align-items: center; gap: 1rem; flex-wrap: wrap; background: rgba(56, 189, 248, 0.08); border: 1px solid rgba(56, 189, 248, 0.3); border-radius: 12px; padding: 0.9rem 1rem; margin-bottom: 1rem; }}
    footer {{ display: flex; justify-content: space-between; align-items: center; gap: 1rem; flex-wrap: wrap; font-size: 0.9rem; }}
    footer a {{ color: #94a3b8; }}
  </style>
</head>
<body>
  <div class="wrap">
    <header class="hero">
      <div>
        <span class="badge">JobHunter AI &bull; Workspace</span>
        <h1 style="margin-top:0.5rem;">JobHunter AI</h1>
        <p>Launch 10 job portals, prepare auto-fill answers, track applications, and manage optional Pro tools.</p>
      </div>
      <div id="statusMsg" class="status-msg"></div>
    </header>

    <section>
      <h2>Curated Job Portals</h2>
      <p>Open any board in a new tab and use your Auto-Fill Prep card below to copy details quickly.</p>
      <div class="portals">
{portal_items}
      </div>
    </section>

    <div class="grid-2">
      <section>
        <h2>Profile, Resume &amp; Auto-Fill Helper</h2>
        <label for="full_name">Full Name</label>
        <input id="full_name" type="text" placeholder="Your full name" />

        <label for="email">Email</label>
        <input id="email" type="email" placeholder="you@example.com" />

        <label for="phone">Phone</label>
        <input id="phone" type="text" placeholder="+91 ..." />

        <label for="location">Preferred Location / Remote</label>
        <input id="location" type="text" placeholder="Hyderabad / Remote" />

        <label for="target_roles">Target Roles</label>
        <input id="target_roles" type="text" placeholder="Software Engineer, Backend Developer" />

        <label for="skills">Key Skills</label>
        <input id="skills" type="text" placeholder="Python, SQL, APIs, Cloud" />

        <label for="summary">Short Pitch / Summary</label>
        <textarea id="summary" placeholder="2-3 lines summarizing your experience and strengths..."></textarea>

        <label for="resume_text">Resume Highlights / Pasted Resume</label>
        <textarea id="resume_text" placeholder="Paste resume text or key accomplishments for quick auto-fill..."></textarea>

        <div class="btn-row">
          <button type="button" onclick="saveProfile()">Save Profile</button>
          <button type="button" class="secondary" onclick="copyAutoFillSnippet()">Copy Auto-Fill Summary</button>
        </div>
        <div id="autoFillPreview" class="autofill-box">Fill in your profile to generate a ready-to-paste auto-fill snippet.</div>
      </section>

      <section>
        <h2>Application Tracker</h2>
        <label for="app_company">Company</label>
        <input id="app_company" type="text" placeholder="Company name" />

        <label for="app_role">Role</label>
        <input id="app_role" type="text" placeholder="Role title" />

        <label for="app_portal">Portal</label>
        <select id="app_portal">
          <option value="Naukri">Naukri</option>
          <option value="LinkedIn">LinkedIn</option>
          <option value="Indeed">Indeed</option>
          <option value="Foundit">Foundit</option>
          <option value="Wellfound">Wellfound</option>
          <option value="Instahyre">Instahyre</option>
          <option value="Internshala">Internshala</option>
          <option value="Glassdoor">Glassdoor</option>
          <option value="We Work Remotely">We Work Remotely</option>
          <option value="Cutshort / IIMJobs">Cutshort / IIMJobs</option>
        </select>

        <label for="app_status">Status</label>
        <select id="app_status">
          <option value="Applied">Applied</option>
          <option value="Screening">Screening</option>
          <option value="Interview">Interview</option>
          <option value="Offer">Offer</option>
          <option value="On Hold">On Hold</option>
        </select>

        <div class="btn-row">
          <button type="button" onclick="addApplication()">Add Application</button>
        </div>

        <table>
          <thead>
            <tr>
              <th>Company / Role</th>
              <th>Portal</th>
              <th>Status</th>
              <th>Action</th>
            </tr>
          </thead>
          <tbody id="appTableBody"></tbody>
        </table>
      </section>
    </div>

    <section>
      <div class="pro-banner">
        <div>
          <h2 style="margin-bottom:0.2rem;">Optional Pro Tools — Email Reply Tracking &amp; Interview Prep</h2>
          <p>Toggle Pro mode, configure reply tracking notes, and draft interview prep talking points.</p>
        </div>
        <button type="button" class="secondary" id="proToggleBtn" onclick="togglePro()">Enable Pro Mode</button>
      </div>

      <div class="grid-2">
        <div>
          <label for="tracked_inbox">Email Reply Tracking (Inbox / Label Note)</label>
          <input id="tracked_inbox" type="text" placeholder="e.g. Gmail label: Job-Replies" />
          <label><input id="email_tracking_enabled" type="checkbox" style="width:auto; margin-right:0.4rem;" /> Enable Email Reply Tracking reminders</label>
        </div>
        <div>
          <label for="interview_focus">Interview Prep Target Role / Topic</label>
          <input id="interview_focus" type="text" placeholder="e.g. System design, Python APIs, behavioral stories" />
          <label for="interview_notes">Interview Prep Notes &amp; Questions</label>
          <textarea id="interview_notes" placeholder="Key STAR stories, questions to ask interviewers, or prep checklist..."></textarea>
        </div>
      </div>
      <div class="btn-row">
        <button type="button" onclick="savePro()">Save Pro Settings</button>
        <button type="button" class="secondary" onclick="generatePrepStarter()">Generate Prep Starter</button>
      </div>
    </section>

    <footer>
      <div>JobHunter AI &bull; All-in-one job search &amp; tracking workspace</div>
      <div class="btn-row">
        <a href="/privacy">Privacy Policy</a>
        <a href="/offline.html">Offline Page</a>
        <a href="/.well-known/assetlinks.json">Asset Links</a>
      </div>
    </footer>
  </div>

  <script>
    let state = {{
      profile: {{}},
      applications: [],
      pro: {{ enabled: false, email_tracking_enabled: false, tracked_inbox: "", interview_focus: "", interview_notes: "" }}
    }};

    function setStatus(msg) {{
      const el = document.getElementById("statusMsg");
      el.textContent = msg;
      setTimeout(() => {{ if (el.textContent === msg) el.textContent = ""; }}, 3000);
    }}

    function buildAutoFillText(p) {{
      const lines = [];
      if (p.full_name) lines.push("Name: " + p.full_name);
      if (p.email) lines.push("Email: " + p.email);
      if (p.phone) lines.push("Phone: " + p.phone);
      if (p.location) lines.push("Location: " + p.location);
      if (p.target_roles) lines.push("Target Roles: " + p.target_roles);
      if (p.skills) lines.push("Skills: " + p.skills);
      if (p.summary) lines.push("Summary: " + p.summary);
      return lines.length ? lines.join("\\n") : "Fill in your profile to generate a ready-to-paste auto-fill snippet.";
    }}

    function renderAll() {{
      const p = state.profile || {{}};
      for (const key of ["full_name", "email", "phone", "location", "target_roles", "skills", "summary", "resume_text"]) {{
        const el = document.getElementById(key);
        if (el) el.value = p[key] || "";
      }}
      document.getElementById("autoFillPreview").textContent = buildAutoFillText(p);

      const tbody = document.getElementById("appTableBody");
      const apps = state.applications || [];
      if (!apps.length) {{
        tbody.innerHTML = '<tr><td colspan="4" style="color:#94a3b8;">No applications tracked yet.</td></tr>';
      }} else {{
        tbody.innerHTML = apps.map((item, idx) => `
          <tr>
            <td><strong>${{escapeHtml(item.company || "")}}</strong><br><span style="color:#94a3b8;">${{escapeHtml(item.role || "")}}</span></td>
            <td>${{escapeHtml(item.portal || "")}}</td>
            <td>${{escapeHtml(item.status || "Applied")}}</td>
            <td><button type="button" class="danger" style="padding:0.35rem 0.6rem;font-size:0.8rem;" onclick="removeApplication(${{idx}})">Remove</button></td>
          </tr>
        `).join("");
      }}

      const pro = state.pro || {{}};
      document.getElementById("proToggleBtn").textContent = pro.enabled ? "Pro Mode: Active" : "Enable Pro Mode";
      document.getElementById("tracked_inbox").value = pro.tracked_inbox || "";
      document.getElementById("email_tracking_enabled").checked = Boolean(pro.email_tracking_enabled);
      document.getElementById("interview_focus").value = pro.interview_focus || "";
      document.getElementById("interview_notes").value = pro.interview_notes || "";
    }}

    function escapeHtml(str) {{
      return String(str).replace(/[&<>"']/g, s => ({{ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }}[s]));
    }}

    async function persistState(message) {{
      try {{
        localStorage.setItem("jobhunter_ai_state", JSON.stringify(state));
      }} catch (_) {{}}
      try {{
        const res = await fetch("/api/state", {{
          method: "POST",
          headers: {{ "Content-Type": "application/json" }},
          body: JSON.stringify(state)
        }});
        if (res.ok) {{
          const data = await res.json();
          if (data && data.state) state = data.state;
        }}
      }} catch (_) {{}}
      renderAll();
      if (message) setStatus(message);
    }}

    function saveProfile() {{
      state.profile = {{
        full_name: document.getElementById("full_name").value.trim(),
        email: document.getElementById("email").value.trim(),
        phone: document.getElementById("phone").value.trim(),
        location: document.getElementById("location").value.trim(),
        target_roles: document.getElementById("target_roles").value.trim(),
        skills: document.getElementById("skills").value.trim(),
        summary: document.getElementById("summary").value.trim(),
        resume_text: document.getElementById("resume_text").value
      }};
      persistState("Profile saved");
    }}

    function copyAutoFillSnippet() {{
      saveProfile();
      const text = buildAutoFillText(state.profile);
      if (navigator.clipboard && navigator.clipboard.writeText) {{
        navigator.clipboard.writeText(text).then(() => setStatus("Auto-fill snippet copied")).catch(() => setStatus("Auto-fill preview updated"));
      }} else {{
        setStatus("Auto-fill preview updated");
      }}
    }}

    function addApplication() {{
      const company = document.getElementById("app_company").value.trim();
      const role = document.getElementById("app_role").value.trim();
      const portal = document.getElementById("app_portal").value;
      const status = document.getElementById("app_status").value;
      if (!company && !role) {{
        setStatus("Enter a company or role first");
        return;
      }}
      state.applications = state.applications || [];
      state.applications.unshift({{ company, role, portal, status }});
      document.getElementById("app_company").value = "";
      document.getElementById("app_role").value = "";
      persistState("Application added");
    }}

    function removeApplication(idx) {{
      state.applications.splice(idx, 1);
      persistState("Application removed");
    }}

    function togglePro() {{
      state.pro = state.pro || {{}};
      state.pro.enabled = !state.pro.enabled;
      persistState(state.pro.enabled ? "Pro mode enabled" : "Pro mode paused");
    }}

    function savePro() {{
      state.pro = {{
        enabled: true,
        email_tracking_enabled: document.getElementById("email_tracking_enabled").checked,
        tracked_inbox: document.getElementById("tracked_inbox").value.trim(),
        interview_focus: document.getElementById("interview_focus").value.trim(),
        interview_notes: document.getElementById("interview_notes").value
      }};
      persistState("Pro settings saved");
    }}

    function generatePrepStarter() {{
      const role = document.getElementById("interview_focus").value.trim() || state.profile.target_roles || "Target Role";
      const skills = state.profile.skills || "core technical & problem-solving skills";
      const starter = [
        "Role Focus: " + role,
        "Key Skills to Highlight: " + skills,
        "1. Walk through a recent project where you solved a tough bottleneck.",
        "2. Prepare 2 STAR stories covering ownership and cross-team collaboration.",
        "3. Ask about team priorities, success metrics in the first 90 days, and hiring timeline."
      ].join("\\n");
      document.getElementById("interview_notes").value = starter;
      savePro();
    }}

    (async function init() {{
      try {{
        const cached = localStorage.getItem("jobhunter_ai_state");
        if (cached) state = JSON.parse(cached);
      }} catch (_) {{}}
      try {{
        const res = await fetch("/api/state");
        if (res.ok) {{
          const data = await res.json();
          if (data && data.state) state = data.state;
        }}
      }} catch (_) {{}}
      renderAll();
    }})();
  </script>
</body>
</html>
"""


def resolve_assetlinks_bytes() -> bytes:
    for candidate in (ASSETLINKS_PRIMARY, ASSETLINKS_ROOT):
        if os.path.isfile(candidate):
            with open(candidate, "rb") as f:
                content = f.read().strip()
                if content:
                    return content
    return b"[]"


def load_manifest_bytes() -> bytes:
    if os.path.isfile(MANIFEST_FILE):
        with open(MANIFEST_FILE, "rb") as f:
            content = f.read().strip()
            if content:
                return content
    return json.dumps(DEFAULT_MANIFEST, indent=2).encode("utf-8")


def load_offline_bytes() -> bytes:
    if os.path.isfile(OFFLINE_FILE):
        with open(OFFLINE_FILE, "rb") as f:
            content = f.read().strip()
            if content:
                return content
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
        try:
            with Image.open(icon_path) as img:
                rgba = img.convert("RGBA")
                bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
                diff = ImageChops.difference(rgba, bg)
                bbox = diff.getbbox()
                if bbox:
                    cropped = rgba.crop(bbox).resize((size, size), Image.Resampling.LANCZOS)
                    cropped.save(icon_path, format="PNG")
        except Exception:
            continue


class JobHunterHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def _send_bytes(self, body: bytes, content_type: str, status: int = 200) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store" if content_type.startswith("application/json") else "public, max-age=300")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        path = urlparse(self.path).path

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

        if path == "/api/state":
            payload = json.dumps({"ok": True, "state": load_state()}).encode("utf-8")
            self._send_bytes(payload, "application/json; charset=utf-8", 200)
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

    def do_POST(self) -> None:
        path = urlparse(self.path).path
        if path != "/api/state":
            self._send_bytes(b'{"ok":false,"error":"Not found"}', "application/json; charset=utf-8", 404)
            return

        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0

        raw_body = self.rfile.read(max(0, min(length, 2_000_000)))
        try:
            parsed = json.loads(raw_body.decode("utf-8") or "{}")
            incoming_state = parsed.get("state") if isinstance(parsed, dict) and isinstance(parsed.get("state"), dict) else parsed
            if not isinstance(incoming_state, dict):
                incoming_state = {}
            save_state(incoming_state)
            saved = load_state()
            self._send_bytes(json.dumps({"ok": True, "state": saved}).encode("utf-8"), "application/json; charset=utf-8", 200)
        except Exception as exc:
            err = json.dumps({"ok": False, "error": str(exc)}).encode("utf-8")
            self._send_bytes(err, "application/json; charset=utf-8", 400)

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
