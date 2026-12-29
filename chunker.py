from __future__ import annotations

from dataclasses import dataclass, asdict
from typing import Any


@dataclass
class IndexCard:
    id: str
    doc_type: str  # "resume" | "jd"
    section: str  # "role_summary" | "bullet" | "skills" | "required" | "preferred"
    role: str
    company: str = ""
    dates: str = ""
    text: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _get(obj: Any, key: str, default: Any = "") -> Any:
    if isinstance(obj, dict):
        return obj.get(key, default)
    return getattr(obj, key, default)


def chunk_resume_doc(resume_doc: Any) -> list[IndexCard]:
    """Convert a ResumeDoc (or dict) into metadata-tagged index cards."""
    cards: list[IndexCard] = []

    candidate_name = (_get(resume_doc, "name", "") or "").strip()
    summary = (_get(resume_doc, "summary", "") or "").strip()
    if summary:
        cards.append(
            IndexCard(
                id="summary_1",
                doc_type="resume",
                section="role_summary",
                role=candidate_name or "Candidate Summary",
                text=summary,
            )
        )

    skills = _get(resume_doc, "skills", []) or []
    if skills:
        skill_text = ", ".join(str(s).strip() for s in skills if str(s).strip())
        if skill_text:
            cards.append(
                IndexCard(
                    id="skills_1",
                    doc_type="resume",
                    section="skills",
                    role=candidate_name or "Skills",
                    text=skill_text,
                )
            )

    experiences = _get(resume_doc, "experience", []) or []
    for idx, exp in enumerate(experiences, start=1):
        exp_id = (_get(exp, "id", "") or f"exp_{idx}").strip()
        role_title = (_get(exp, "title", "") or _get(exp, "role", "") or "Role").strip()
        company = (_get(exp, "company", "") or "").strip()
        dates = (_get(exp, "dates", "") or _get(exp, "period", "") or "").strip()
        role_summary = (_get(exp, "summary", "") or "").strip()

        header_bits = [role_title]
        if company:
            header_bits.append(f"at {company}")
        if dates:
            header_bits.append(f"({dates})")
        header = " ".join(header_bits)

        cards.append(
            IndexCard(
                id=exp_id,
                doc_type="resume",
                section="role_summary",
                role=role_title,
                company=company,
                dates=dates,
                text=f"{header}. {role_summary}".strip(),
            )
        )

        bullets = _get(exp, "bullets", []) or []
        for b_idx, bullet in enumerate(bullets, start=1):
            if isinstance(bullet, dict):
                b_id = (bullet.get("id") or f"{exp_id}_b{b_idx}").strip()
                b_text = (bullet.get("text") or "").strip()
            else:
                b_id = (getattr(bullet, "id", None) or f"{exp_id}_b{b_idx}").strip()
                b_text = (getattr(bullet, "text", None) or str(bullet)).strip()
            if not b_text:
                continue
            cards.append(
                IndexCard(
                    id=b_id,
                    doc_type="resume",
                    section="bullet",
                    role=role_title,
                    company=company,
                    dates=dates,
                    text=f"[{header}] {b_text}",
                )
            )

    return cards


def chunk_jd_doc(jd_doc: Any) -> list[IndexCard]:
    """Convert a JobDescriptionDoc (or dict) into metadata-tagged index cards."""
    cards: list[IndexCard] = []

    role_title = (_get(jd_doc, "title", "") or _get(jd_doc, "role", "") or "Target Role").strip()
    company = (_get(jd_doc, "company", "") or "").strip()

    required_items = _get(jd_doc, "required", []) or _get(jd_doc, "requirements", []) or []
    for idx, item in enumerate(required_items, start=1):
        if isinstance(item, dict):
            item_id = (item.get("id") or f"req_{idx}").strip()
            text = (item.get("text") or "").strip()
        else:
            item_id = (getattr(item, "id", None) or f"req_{idx}").strip()
            text = (getattr(item, "text", None) or str(item)).strip()
        if not text:
            continue
        cards.append(
            IndexCard(
                id=item_id,
                doc_type="jd",
                section="required",
                role=role_title,
                company=company,
                text=text,
            )
        )

    preferred_items = _get(jd_doc, "preferred", []) or _get(jd_doc, "nice_to_have", []) or []
    for idx, item in enumerate(preferred_items, start=1):
        if isinstance(item, dict):
            item_id = (item.get("id") or f"pref_{idx}").strip()
            text = (item.get("text") or "").strip()
        else:
            item_id = (getattr(item, "id", None) or f"pref_{idx}").strip()
            text = (getattr(item, "text", None) or str(item)).strip()
        if not text:
            continue
        cards.append(
            IndexCard(
                id=item_id,
                doc_type="jd",
                section="preferred",
                role=role_title,
                company=company,
                text=text,
            )
        )

    return cards


def build_index_cards(resume_doc: Any | None = None, jd_doc: Any | None = None) -> list[dict[str, Any]]:
    cards: list[IndexCard] = []
    if resume_doc is not None:
        cards.extend(chunk_resume_doc(resume_doc))
    if jd_doc is not None:
        cards.extend(chunk_jd_doc(jd_doc))
    return [c.to_dict() for c in cards]
