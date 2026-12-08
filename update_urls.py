import re

p = "jobhunter_app.py"
code = open(p, encoding="utf-8").read()

# 1. Update DEFAULT_USER_CONFIG: add portfolio_urls, make target_role blank, remove gmail_app_password
old_cfg_pat = r'DEFAULT_USER_CONFIG\s*=\s*\{.*?\n\}'
new_cfg = '''DEFAULT_USER_CONFIG = {
    "name": "",
    "first_name": "",
    "last_name": "",
    "email": "",
    "phone": "",
    "linkedin": "",
    "portfolio_urls": "",
    "target_role": "",
    "full_location": "India",
    "preferred_regions": "",
    "remote_only": False,
    "resumes_dir": DEFAULT_RESUMES_DIR,
}'''
code, cnt = re.subn(old_cfg_pat, new_cfg, code, count=1, flags=re.S)
assert cnt == 1, "Could not find DEFAULT_USER_CONFIG block"

# 2. Remove Gmail alerts file path & IMAP monitor loop
code = code.replace('EMAIL_ALERTS_FILE = os.path.join(DATA_DIR, "company_email_alerts.json")\n', "")
code = code.replace('safe_profile = {k: v for k, v in user_cfg.items() if k != "gmail_app_password"}', 'safe_profile = dict(user_cfg)')
code = code.replace('"user_config": {k: v for k, v in INITIAL_CFG.items() if k != "gmail_app_password"},', '"user_config": dict(INITIAL_CFG),')
code = code.replace('    "has_gmail_password": bool(INITIAL_CFG.get("gmail_app_password") or os.getenv("GMAIL_APP_PASSWORD")),\n', "")
code = code.replace('    "email_alerts": [],\n', "")

code = re.sub(
    r"# ==========================================\n# 4\. COMPANY REPLY EMAIL ALERT MONITOR \(IMAP\)\n# ==========================================.*?(?=# ==========================================\n# 5\. TOP 10 JOB SITES FETCHERS)",
    "",
    code,
    flags=re.S,
)
code = re.sub(
    r"def email_monitor_loop\(\) -> None:.*?(?=# ==========================================\n# 8\. UNIFIED MOBILE \+ PC PWA HTML UI)",
    "",
    code,
    flags=re.S,
)

# 3. Include LinkedIn + all Portfolio/Other URLs in cover notes
old_contact = 'contact_line = " | ".join(p for p in [user_cfg.get("phone"), user_cfg.get("email"), user_cfg.get("linkedin")] if (p or "").strip())'
new_contact = '''extra_urls = [u.strip() for u in (user_cfg.get("portfolio_urls") or "").replace(",", " ").split() if u.strip()]
    contact_line = " | ".join(p for p in [user_cfg.get("phone"), user_cfg.get("email"), user_cfg.get("linkedin"), *extra_urls] if (p or "").strip())'''
assert old_contact in code, "Could not find contact_line"
code = code.replace(old_contact, new_contact, 1)

# 4. Update Profile Form HTML: replace Gmail Password field with Portfolio / Other URLs
old_fields_pat = r'<div class="field-wrap">\s*<label>LinkedIn URL</label>.*?</div>\s*<div class="field-wrap">\s*<label>Gmail App Password \(Optional Alerts\)</label>.*?</div>'
new_fields = '''<div class="field-wrap">
        <label>LinkedIn URL</label>
        <input type="url" id="cfgLinkedin" placeholder="https://linkedin.com/in/yourprofile" />
      </div>
      <div class="field-wrap">
        <label>Portfolio / GitHub / Other URLs</label>
        <input type="text" id="cfgPortfolioUrls" placeholder="https://github.com/you, https://portfolio.site" />
      </div>'''
code, cnt = re.subn(old_fields_pat, new_fields, code, count=1, flags=re.S)
assert cnt == 1, "Could not find LinkedIn / Gmail HTML fields"

# Remove Email Alert Banner HTML & make Check Replies open Gmail directly
code = re.sub(
    r'\s*<!-- Company Email Reply Alert Banner -->\s*<section class="alert-banner" id="emailAlertBanner">.*?</section>',
    "",
    code,
    flags=re.S,
)
old_btn = '<button class="btn btn-dark" id="checkRepliesBtn">&#128269; Check Company Email Replies Now</button>'
new_btn = '<a class="btn btn-dark" id="checkRepliesBtn" href="https://mail.google.com/mail/u/0/#inbox" target="_blank" rel="noopener">&#128269; Open Gmail Inbox (Check Replies)</a>'
assert old_btn in code, "Could not find checkRepliesBtn"
code = code.replace(old_btn, new_btn, 1)

# 5. Update JS Bookmarklet, Render, Save Config & Auto-Fill Prompt to include portfolio_urls
old_bm_p_pat = r'linkedin:\s*cfg\.linkedin\s*\|\|\s*"",'
new_bm_p = 'linkedin: cfg.linkedin || "",\n        portfolio_urls: cfg.portfolio_urls || "",'
code, cnt = re.subn(old_bm_p_pat, new_bm_p, code, count=1)
assert cnt == 1, "Could not find bookmarklet linkedin property"

old_bm_match = "else if(k.includes('linkedin')){setVal(el,P.linkedin);filled++;}"
new_bm_match = "else if(k.includes('linkedin')){setVal(el,P.linkedin);filled++;}else if((k.includes('github')||k.includes('portfolio')||k.includes('website')||k.includes('other url')||k.includes('personal url'))&&P.portfolio_urls){const urls=P.portfolio_urls.split(/[,\\s]+/).filter(Boolean);const gh=urls.find(u=>u.toLowerCase().includes('github'));const chosen=k.includes('github')?(gh||urls[0]):(urls.find(u=>!u.toLowerCase().includes('github'))||urls[0]);if(chosen){setVal(el,chosen);filled++;}}"
assert old_bm_match in code, "Could not find bookmarklet linkedin matcher"
code = code.replace(old_bm_match, new_bm_match, 1)

code = code.replace("email_alerts: [], ", "")
code = code.replace(
    'document.getElementById("cfgLinkedin").value = cfg.linkedin || "";',
    'document.getElementById("cfgLinkedin").value = cfg.linkedin || "";\n        document.getElementById("cfgPortfolioUrls").value = cfg.portfolio_urls || "";',
    1,
)
code = re.sub(r'\s*if \(state\.has_gmail_password\) \{[^}]+\}', "", code)
code = re.sub(r'\s*const alerts = state\.email_alerts \|\| \[\];.*?lastAlertCount = alerts\.length;', "", code, flags=re.S)

old_save_pat = r'linkedin:\s*document\.getElementById\("cfgLinkedin"\)\.value\.trim\(\),'
new_save = 'linkedin: document.getElementById("cfgLinkedin").value.trim(),\n        portfolio_urls: document.getElementById("cfgPortfolioUrls").value.trim(),'
code, cnt = re.subn(old_save_pat, new_save, code, count=1)
assert cnt == 1, "Could not find saveConfigBtn linkedin line"

code = re.sub(r'\s*gmail_app_password:\s*document\.getElementById\("cfgGmailPwd"\)\.value\.trim\(\),', "", code)
code = code.replace('document.getElementById("cfgGmailPwd").value = ""; ', "")
code = re.sub(
    r'\s*document\.getElementById\("checkRepliesBtn"\)\.addEventListener\("click", async \(\) => \{.*?\}\);',
    "",
    code,
    flags=re.S,
)
code = code.replace(
    '`LinkedIn: ${cfg.linkedin || ""}`,',
    '`LinkedIn: ${cfg.linkedin || ""}`,\n          `Portfolio / Other URLs: ${cfg.portfolio_urls || ""}`,',
    1,
)

# 6. Update backend /api/save-config allowed keys & remove /api/check-replies + email_monitor_loop
code = code.replace(
    'for k in ("name", "target_role", "email", "phone", "linkedin", "full_location", "preferred_regions", "remote_only", "resumes_dir"):',
    'for k in ("name", "target_role", "email", "phone", "linkedin", "portfolio_urls", "full_location", "preferred_regions", "remote_only", "resumes_dir"):',
    1,
)
code = re.sub(r'\s*if data\.get\("gmail_app_password"\):.*?"gmail_app_password"\]\)', "", code, flags=re.S)
code = re.sub(r'\s*elif self\.path == "/api/check-replies":.*?(?=\n\s*elif self\.path ==|\n\s*else:)', "", code, flags=re.S)
code = re.sub(r'\s*threading\.Thread\(target=email_monitor_loop[^)]*\)\.start\(\)', "", code)

open(p, "w", encoding="utf-8").write(code)
print("SUCCESS: Blank Target Role, Portfolio/Other URLs added, and Gmail Password removed!")
