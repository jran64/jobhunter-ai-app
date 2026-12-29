from __future__ import annotations

import re
from dataclasses import dataclass, asdict
from typing import Any


STOP_WORDS = {
    "the", "and", "for", "with", "that", "this", "from", "will", "have", "are",
    "you", "your", "our", "role", "work", "team", "experience", "skills", "ability",
    "including", "years", "working", "strong", "knowledge", "using", "support",
    "jobs", "recruitment", "search", "employment", "http", "https", "www", "com",
    "into", "across", "must", "have", "plus", "preferred", "required", "candidates",
}

SKILL_ALIASES: dict[str, set[str]] = {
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


@dataclass
class EvidenceMatch:
    card_id: str
    section: str
    role: str
    score: float
    excerpt: str


@dataclass
class RequirementResult:
    req_id: str
    section: str  # "required" | "preferred"
    requirement_text: str
    status: str  # "matched" | "partial" | "missing"
    confidence: float  # 0.0 to 1.0
    evidence: list[dict[str, Any]]

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _normalize(text: str) -> str:
    s = (text or "").lower()
    s = re.sub(r"[-_/]+", " ", s)
    s = re.sub(r"[^a-z0-9+#.\s]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _tokens(text: str) -> set[str]:
    norm = _normalize(text)
    toks = {t for t in norm.split() if len(t) >= 2 and t not in STOP_WORDS}
    expanded = set(toks)
    for alias_key, aliases in SKILL_ALIASES.items():
        if alias_key in norm or (toks & aliases):
            expanded.add(alias_key)
            expanded.update(aliases)
    return expanded


def _score_card_against_req(req_text: str, card: dict[str, Any]) -> tuple[float, str]:
    req_toks = _tokens(req_text)
    if not req_toks:
        return 0.0, ""
    card_text = str(card.get("text") or "")
    card_toks = _tokens(card_text)
    if not card_toks:
        return 0.0, ""

    overlap = req_toks & card_toks
    if not overlap:
        return 0.0, ""

    coverage = len(overlap) / max(1, min(len(req_toks), 8))
    section = str(card.get("section") or "")
    section_bonus = 0.12 if section == "bullet" else (0.06 if section == "role_summary" else 0.02)
    score = min(1.0, round(coverage + section_bonus, 3))

    excerpt = re.sub(r"^\[[^\]]+\]\s*", "", card_text).strip()
    if len(excerpt) > 180:
        excerpt = excerpt[:177].rstrip() + "..."
    return score, excerpt


def match_requirements_to_resume(
    cards: list[dict[str, Any]],
    top_k: int = 3,
) -> dict[str, Any]:
    """Deterministically match JD cards (required/preferred) to Resume cards.

    Returns a grounded coverage report with per-requirement evidence card IDs
    and no fabricated claims.
    """
    resume_cards = [c for c in cards if c.get("doc_type") == "resume"]
    jd_cards = [c for c in cards if c.get("doc_type") == "jd"]

    results: list[RequirementResult] = []
    for jd_card in jd_cards:
        req_id = str(jd_card.get("id") or "req")
        section = str(jd_card.get("section") or "required")
        req_text = str(jd_card.get("text") or "").strip()

        scored: list[EvidenceMatch] = []
        for rc in resume_cards:
            sc, excerpt = _score_card_against_req(req_text, rc)
            if sc > 0:
                scored.append(
                    EvidenceMatch(
                        card_id=str(rc.get("id") or ""),
                        section=str(rc.get("section") or ""),
                        role=str(rc.get("role") or ""),
                        score=sc,
                        excerpt=excerpt,
                    )
                )
        scored.sort(key=lambda m: m.score, reverse=True)
        top_matches = scored[:top_k]

        best_score = top_matches[0].score if top_matches else 0.0
        if best_score >= 0.55:
            status = "matched"
        elif best_score >= 0.22:
            status = "partial"
        else:
            status = "missing"

        results.append(
            RequirementResult(
                req_id=req_id,
                section=section,
                requirement_text=req_text,
                status=status,
                confidence=best_score,
                evidence=[asdict(m) for m in top_matches],
            )
        )

    required_items = [r for r in results if r.section == "required"]
    preferred_items = [r for r in results if r.section == "preferred"]

    def _ratio(items: list[RequirementResult]) -> float:
        if not items:
            return 1.0
        total = sum(1.0 if r.status == "matched" else (0.5 if r.status == "partial" else 0.0) for r in items)
        return round((total / len(items)) * 100.0, 1)

    req_coverage = _ratio(required_items)
    pref_coverage = _ratio(preferred_items)
    overall_score = round((req_coverage * 0.75) + (pref_coverage * 0.25), 1)

    missing_required = [r.to_dict() for r in required_items if r.status == "missing"]
    partial_required = [r.to_dict() for r in required_items if r.status == "partial"]

    return {
        "overall_grounded_score": overall_score,
        "required_coverage_pct": req_coverage,
        "preferred_coverage_pct": pref_coverage,
        "total_requirements": len(results),
        "matched_count": sum(1 for r in results if r.status == "matched"),
        "partial_count": sum(1 for r in results if r.status == "partial"),
        "missing_count": sum(1 for r in results if r.status == "missing"),
        "missing_required": missing_required,
        "partial_required": partial_required,
        "requirements": [r.to_dict() for r in results],
    }
