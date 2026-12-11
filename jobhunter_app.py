from flask import Flask, render_template_string

app = Flask(__name__)

LIVE_SITE_URL = "https://jobhunter-ai-app.onrender.com/"

CLEAN_PAGE_HTML = """<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Jobs Hunter</title>
  <style>
    :root {
      --bg: #f8fafc;
      --surface: #ffffff;
      --border: #e2e8f0;
      --text: #0f172a;
      --muted: #475569;
      --accent: #111827;
      --accent-hover: #1f2937;
    }

    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      font-family: system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }

    .container {
      max-width: 880px;
      margin: 0 auto;
      padding: 32px 20px 64px;
    }

    .icon-bar {
      margin-bottom: 16px;
    }

    .site-icon-link {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      width: 46px;
      height: 46px;
      border-radius: 999px;
      background: var(--surface);
      border: 1px solid var(--border);
      text-decoration: none;
      font-size: 21px;
      color: var(--text);
    }

    .site-icon-link:hover {
      border-color: var(--accent);
    }

    h1 {
      margin: 0 0 10px;
      font-size: 2rem;
      line-height: 1.2;
    }

    .lead {
      margin: 0 0 22px;
      color: var(--muted);
    }

    .subhead {
      font-weight: 600;
      margin-bottom: 14px;
    }

    .cards-stack {
      display: flex;
      flex-direction: column;
      gap: 14px;
      margin-bottom: 24px;
    }

    .feature-card {
      display: block;
      text-decoration: none;
      color: inherit;
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 18px 20px;
      transition: border-color 0.15s ease, transform 0.15s ease;
    }

    .feature-card:hover {
      border-color: var(--accent);
      transform: translateY(-1px);
    }

    .feature-card h3 {
      margin: 0 0 6px;
      font-size: 1.08rem;
    }

    .feature-card p {
      margin: 0 0 8px;
      color: var(--muted);
    }

    .card-fields {
      font-size: 0.9rem;
      color: var(--text);
    }

    .callout {
      margin: 18px 0 16px;
    }

    .btn-primary {
      display: inline-block;
      padding: 10px 18px;
      border-radius: 8px;
      background: var(--accent);
      color: #ffffff;
      text-decoration: none;
      font-weight: 600;
    }

    .btn-primary:hover {
      background: var(--accent-hover);
    }

    .workspace-panel {
      margin-top: 36px;
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 12px;
      padding: 22px;
    }

    .workspace-block {
      padding: 16px 0;
      border-bottom: 1px solid var(--border);
    }

    .workspace-block:last-child {
      border-bottom: none;
      padding-bottom: 0;
    }

    .grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(210px, 1fr));
      gap: 12px;
      margin-top: 10px;
    }

    label {
      display: block;
      font-size: 0.85rem;
      font-weight: 600;
      margin-bottom: 4px;
    }

    input,
    textarea {
      width: 100%;
      padding: 8px 10px;
      border: 1px solid var(--border);
      border-radius: 8px;
      font: inherit;
      background: var(--bg);
      color: var(--text);
    }
  </style>
</head>
<body>
  <div class="container">
    <!-- Single icon link pointing to the live rendered Jobs Hunter site -->
    <div class="icon-bar">
      <a
        href="__LIVE_SITE_URL__"
        class="site-icon-link"
        title="Jobs Hunter"
        aria-label="Jobs Hunter"
      >
        <span aria-hidden="true">✍️</span>
      </a>
    </div>

    <h1>Jobs Hunter</h1>
    <p class="lead">
      Welcome to Jobs Hunter, your workspace for finding matching roles across portals,
      keeping your profile and resume ready, and streamlining application auto-fill and tracking.
    </p>

    <div class="subhead">With Jobs Hunter, you can:</div>

    <div class="cards-stack">
      <!-- Card 1 -> Same page workspace (#workspace-panel) -->
      <a href="__LIVE_SITE_URL__#workspace-panel" class="feature-card" data-focus="profile-role">
        <h3>📢 Get feedback &amp; prep your profile</h3>
        <p>
          Set up your target role, preferred location, contact details, and resume folder
          before applying.
        </p>
        <div class="card-fields">
          <strong>Relevant data to fill:</strong> Target Role, Location / Remote, Contact Info, Resume Folder
        </div>
      </a>

      <!-- Card 2 -> Same page workspace (#workspace-panel) -->
      <a href="__LIVE_SITE_URL__#workspace-panel" class="feature-card" data-focus="filter-skills">
        <h3>🧠 Personalize &amp; filter for each role</h3>
        <p>
          Enter key skills, compensation expectations, work mode, and target job portals to
          filter relevant openings.
        </p>
        <div class="card-fields">
          <strong>Relevant data to fill:</strong> Skills &amp; Keywords, Expected Salary, Portals &amp; Work Mode
        </div>
      </a>

      <!-- Card 3 -> Same page workspace (#workspace-panel) -->
      <a href="__LIVE_SITE_URL__#workspace-panel" class="feature-card" data-focus="tracker-role">
        <h3>✍️ Streamline applications &amp; tracking</h3>
        <p>
          Keep auto-fill answers, company and role records, application status, and follow-up
          notes synced on the same page.
        </p>
        <div class="card-fields">
          <strong>Relevant data to fill:</strong> Company &amp; Role, Status &amp; Follow-Up, Auto-Fill Notes
        </div>
      </a>
    </div>

    <p class="callout">
      🦄 <strong>Don't let scattered portals and manual tracking slow down your search.</strong>
      Click Get Started to jump into your Jobs Hunter AI workspace.
    </p>

    <a href="__LIVE_SITE_URL__#workspace-panel" class="btn-primary">Get Started</a>

    <section id="workspace-panel" class="workspace-panel" aria-label="Jobs Hunter Workspace">
      <h2>Jobs Hunter Workspace</h2>

      <div class="workspace-block">
        <h3>📢 Profile &amp; Resume Details</h3>
        <div class="grid">
          <div>
            <label for="profile-role">Target Role &amp; Location</label>
            <input id="profile-role" type="text" placeholder="e.g., Backend Engineer - Remote" />
          </div>
          <div>
            <label for="profile-contact">Contact Info</label>
            <input id="profile-contact" type="text" placeholder="e.g., name@email.com | +91-0000000000" />
          </div>
          <div>
            <label for="profile-resume">Resume Folder / File</label>
            <input id="profile-resume" type="text" placeholder="e.g., resumes/latest_cv.pdf" />
          </div>
        </div>
      </div>

      <div class="workspace-block">
        <h3>🧠 Role Filters &amp; Portals</h3>
        <div class="grid">
          <div>
            <label for="filter-skills">Skills &amp; Role Keywords</label>
            <input id="filter-skills" type="text" placeholder="e.g., Python, SQL, Operations, QA" />
          </div>
          <div>
            <label for="filter-salary">Expected Compensation</label>
            <input id="filter-salary" type="text" placeholder="e.g., 10-15 LPA or $85k+" />
          </div>
          <div>
            <label for="filter-portals">Portals &amp; Work Mode</label>
            <input id="filter-portals" type="text" placeholder="e.g., LinkedIn, Naukri, Wellfound - Remote" />
          </div>
        </div>
      </div>

      <div class="workspace-block">
        <h3>✍️ Application Auto-Fill &amp; Tracker</h3>
        <div class="grid">
          <div>
            <label for="tracker-role">Company, Role &amp; Status</label>
            <input id="tracker-role" type="text" placeholder="e.g., Acme Corp - Data Analyst - Applied" />
          </div>
          <div>
            <label for="tracker-notes">Auto-Fill Answers &amp; Follow-Up Notes</label>
            <textarea id="tracker-notes" rows="2" placeholder="Notice period, portfolio link, follow-up date..."></textarea>
          </div>
        </div>
      </div>
    </section>
  </div>

  <script>
    document.querySelectorAll(".feature-card").forEach((card) => {
      card.addEventListener("click", () => {
        const focusId = card.getAttribute("data-focus");
        setTimeout(() => {
          const el = document.getElementById(focusId);
          if (el) {
            el.focus({ preventScroll: true });
          }
        }, 150);
      });
    });
  </script>
</body>
</html>
""".replace("__LIVE_SITE_URL__", LIVE_SITE_URL)


@app.route("/")
def index():
    return render_template_string(CLEAN_PAGE_HTML)


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=10000, debug=True)
