from __future__ import annotations

from dataclasses import dataclass
from datetime import datetime, timezone
from typing import Any

from sqlalchemy import select
from sqlalchemy.orm import Session

from .models import Applicant, ApplicantProfile, Match, Opportunity


def _now() -> datetime:
    return datetime.now(timezone.utc)


def _norm(text: str | None) -> str:
    return (text or "").lower()


def _contains_any(text: str, keywords: list[str]) -> list[str]:
    return [k for k in keywords if k.lower() in text]


def _profile_text(profile: ApplicantProfile | None, applicant: Applicant) -> str:
    parts = [
        applicant.display_name,
        applicant.display_name_fa or "",
        getattr(profile, "headline", "") or "",
        getattr(profile, "profession", "") or "",
        getattr(profile, "summary_md", "") or "",
        getattr(profile, "location_text", "") or "",
    ]
    return "\n".join(parts).lower()


def score_match(applicant: Applicant, opportunity: Opportunity, *, profile: ApplicantProfile | None = None) -> dict[str, Any]:
    """Deterministic, evidence-based matching. Unknown is never treated as a pass."""
    title = _norm(opportunity.title)
    desc = _norm(opportunity.description_text)
    loc = _norm(opportunity.location_text)
    country = _norm(opportunity.country_code)
    text = f"{title}\n{desc}\n{loc}\n{country}"
    ptext = _profile_text(profile, applicant)

    strengths: list[str] = []
    gaps: list[str] = []
    blockers: list[str] = []
    risks: list[str] = []
    evidence: dict[str, Any] = {}

    # 1 Skills/role match (20)
    role_keywords = [k for k in ["midwife", "maternity", "nurse", "it", "devops", "network", "security", "software", "engineer", "teacher", "developer"] if k in ptext or k in title]
    # fallback: use profession tokens
    prof_tokens = [t for t in _norm(getattr(profile, "profession", None)).replace('/', ' ').replace('-', ' ').split() if len(t) > 3]
    role_keywords = list(dict.fromkeys(role_keywords + prof_tokens[:5]))
    matched_roles = _contains_any(text, role_keywords) if role_keywords else []
    if matched_roles:
        skills_score = min(20, 10 + 2 * len(matched_roles))
        strengths.append(f"Role/skill keywords matched: {', '.join(matched_roles[:6])}")
    elif role_keywords:
        skills_score = 4
        gaps.append("No clear role/skill keyword overlap found in opportunity text.")
    else:
        skills_score = 0
        gaps.append("Applicant profile lacks structured skills/profession keywords; skills match unknown.")
    evidence["skills"] = {"keywords": role_keywords[:10], "matched": matched_roles[:10]}

    # 2 Experience (15) - unknown unless explicit evidence exists
    experience_score = 5
    gaps.append("Experience years not structured in DB; experience match is partial/unknown.")
    evidence["experience"] = {"status": "unknown"}

    # 3 Education (10)
    education_score = 5
    gaps.append("Education match not structurally verified.")
    evidence["education"] = {"status": "unknown"}

    # 4 Language (10)
    language_score = 3
    if any(k in text for k in ["english", "ielts", "toefl", "german", "deutsch", "finnish", "swedish"]):
        risks.append("Language requirement mentioned; verify applicant level against actual requirement.")
        language_score = 5
    else:
        gaps.append("Language requirement not explicit in opportunity text.")
    evidence["language"] = {"status": "unknown_or_partial"}

    # 5 Visa eligibility evidence (10)
    visa_score = 0
    if any(k in text for k in ["visa sponsorship", "sponsorship", "work permit", "blue card", "relocation support", "visa support"]):
        visa_score = 8
        strengths.append("Opportunity text mentions sponsorship/visa/relocation support.")
    else:
        gaps.append("Visa/sponsorship evidence not found in opportunity text.")
    evidence["visa"] = {"status": "evidence_found" if visa_score else "unknown"}

    # 6 Sponsorship/relocation evidence (10)
    sponsor_score = 8 if visa_score else 2
    evidence["sponsorship"] = {"status": "partial" if visa_score else "unknown"}

    # 7 Registration/license (10)
    reg_score = 5
    if any(k in text for k in ["license", "registration", "nmc", "coru", "registered", "certification"]):
        reg_score = 3
        risks.append("Professional registration/license appears required; verify applicant eligibility.")
    else:
        gaps.append("Professional registration requirement unknown.")
    evidence["registration"] = {"status": "unknown"}

    # 8 Location fit (5)
    location_score = 3
    if country and country in ptext:
        location_score = 5
        strengths.append("Target country appears in applicant profile text.")
    else:
        gaps.append("Location preference not explicitly confirmed for this applicant.")
    evidence["location"] = {"country": opportunity.country_code, "status": "partial"}

    # 9 Salary/contract (5)
    salary_score = 2
    gaps.append("Salary/contract fit unknown (not structured).")
    evidence["salary_contract"] = {"status": "unknown"}

    # 10 Constraints/readiness (5)
    readiness_score = 3
    gaps.append("Document/readiness constraints not fully structured; manual review required.")
    evidence["readiness"] = {"status": "unknown"}

    total = skills_score + experience_score + education_score + language_score + visa_score + sponsor_score + reg_score + location_score + salary_score + readiness_score
    total = max(0, min(100, total))

    # blockers based on hard evidence
    if opportunity.status in {"EXPIRED", "CLOSED", "REJECTED", "PORTAL_ONLY"}:
        blockers.append(f"Opportunity status is {opportunity.status}; not actionable.")
    if not opportunity.canonical_url:
        blockers.append("Missing canonical URL/evidence.")

    recommendation = "review"
    if blockers:
        recommendation = "blocked"
    elif total >= 70 and not blockers:
        recommendation = "shortlist_for_human_review"
    elif total >= 45:
        recommendation = "review_with_gaps"
    else:
        recommendation = "low_priority"

    confidence = "low"
    known_signals = sum(1 for v in evidence.values() if isinstance(v, dict) and v.get("status") not in {"unknown", "unknown_or_partial"})
    if known_signals >= 4:
        confidence = "medium"
    if known_signals >= 7:
        confidence = "high"

    return {
        "score": total,
        "confidence": confidence,
        "recommendation": recommendation,
        "strengths": strengths,
        "gaps": gaps,
        "blockers": blockers,
        "risks": risks,
        "evidence": evidence,
        "components": {
            "skills_role": skills_score,
            "experience": experience_score,
            "education": education_score,
            "language": language_score,
            "visa_eligibility": visa_score,
            "sponsorship": sponsor_score,
            "registration": reg_score,
            "location": location_score,
            "salary_contract": salary_score,
            "constraints_readiness": readiness_score,
        },
        "calculated_at": _now().isoformat(),
        "version": "rule_v1",
    }


def compute_and_store_matches(session: Session, *, applicant_key: str | None = None, opportunity_statuses: list[str] | None = None, limit_opportunities: int = 200) -> dict[str, Any]:
    opp_statuses = opportunity_statuses or ["VERIFIED", "ACTIONABLE", "NEEDS_REVIEW"]
    applicants_q = select(Applicant).where(Applicant.is_active == True)  # noqa: E712
    if applicant_key:
        applicants_q = applicants_q.where(Applicant.applicant_key == applicant_key)
    applicants = session.execute(applicants_q).scalars().all()
    opps = session.execute(select(Opportunity).where(Opportunity.status.in_(opp_statuses)).order_by(Opportunity.last_seen_at.desc().nullslast()).limit(limit_opportunities)).scalars().all()
    created = 0
    updated = 0
    for applicant in applicants:
        profile = next((p for p in (applicant.profiles or []) if p.is_current), (applicant.profiles or [None])[0])
        for opp in opps:
            result = score_match(applicant, opp, profile=profile)
            existing = session.execute(select(Match).where(Match.applicant_id == applicant.id, Match.opportunity_id == opp.id, Match.score_version == "rule_v1")).scalar_one_or_none()
            if existing:
                existing.score = float(result["score"])
                existing.status = result["recommendation"]
                existing.reasons_json = result
                existing.calculated_at = _now()
                updated += 1
            else:
                session.add(Match(
                    applicant_id=applicant.id,
                    opportunity_id=opp.id,
                    score=float(result["score"]),
                    score_version="rule_v1",
                    status=result["recommendation"],
                    reasons_json=result,
                    calculated_at=_now(),
                ))
                created += 1
    session.commit()
    return {"applicants": len(applicants), "opportunities": len(opps), "created": created, "updated": updated, "statuses": opp_statuses}
