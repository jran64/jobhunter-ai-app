from schemas import ResumeDoc, JobDescriptionDoc
from ingest import extract_structured

sample_resume = """
Alex Rivera
Operations & Analytics Manager
Skills: SQL, Excel, Power BI, Root Cause Analysis, Lean Six Sigma

Experience:
Senior Operations Analyst | Acme Logistics | 2022 - Present
- Reduced shipment delay rate by 18% using SQL-based bottleneck tracking.
- Managed a team of 6 analysts reviewing 12,000+ monthly orders.
"""

sample_jd = """
Senior Operations & Analytics Specialist - Example Corp
Required:
- 3+ years in Operations, Quality Assurance, or Root Cause Analysis
- Proficiency in SQL, Excel, and Power BI dashboards
Preferred:
- Experience with Lean Six Sigma or ISO 9001 audits
"""

resume_doc = extract_structured(
    sample_resume,
    ResumeDoc,
    "Extract strictly from the text. Preserve original facts and numbers. Assign sequential IDs: exp_1, exp_2 for roles; exp_1_b1, exp_1_b2 for bullets."
)
print("=== RESUME DOC ===")
print(resume_doc.model_dump_json(indent=2))

jd_doc = extract_structured(
    sample_jd,
    JobDescriptionDoc,
    "Extract strictly from the text. Assign sequential IDs: req_1, req_2 for required/experience; pref_1, pref_2 for preferred."
)
print("=== JD DOC ===")
print(jd_doc.model_dump_json(indent=2))
