from __future__ import annotations

from datetime import datetime, timezone
from typing import Any
from urllib.parse import urlsplit

from sqlalchemy import select
from sqlalchemy.orm import Session

from .models import Opportunity, OpportunitySourceLink, Source


PORTAL_HINTS = ["home", "welcome", "official website", "job search", "jobs", "careers", "portal", "search jobs"]
DETAIL_PATH_HINTS = ["/job", "/jobs/", "/vacanc", "/position", "/career/", "/opening", "/posting", "/advert", "/detail", "/apply", "/stellen", "/emploi", "/vacature", "/anzeigen", "/opportunit"]
GENERIC_TITLE_HINTS = ["job search", "workforce", "official website", "portal", "home", "careers", "vacancies", "jobs in", "find a job", "open roles", "all jobs", "job openings", "jobs"]
VALIDATION_STATUSES = {"RAW", "NEEDS_REVIEW", "VERIFIED", "ACTIONABLE", "EXPIRED", "CLOSED", "REJECTED", "PORTAL_ONLY"}


def _now():
    return datetime.now(timezone.utc)


def _is_portal_url(url: str | None) -> bool:
    if not url:
        return True
    try:
        p = urlsplit(url)
    except Exception:
        return False
    path = (p.path or "/").strip().lower()
    if path in ("", "/"):
        return True
    # very shallow generic paths
    shallow = {"/jobs", "/job", "/careers", "/vacancies", "/employment", "/en", "/de", "/fi", "/home"}
    if path.rstrip('/') in shallow:
        return True
    return False


def _is_detail_like_url(url: str | None) -> bool:
    if not url:
        return False
    if _is_portal_url(url):
        return False
    try:
        p = urlsplit(url)
    except Exception:
        return False
    path = (p.path or "").lower()
    segments = [x for x in path.split('/') if x]
    if any(h in path for h in DETAIL_PATH_HINTS):
        return True
    # Deep paths are often detail pages (board/company/job-id/slug)
    return len(segments) >= 3


def validate_opportunity(opp: Opportunity, *, source: Source | None = None, source_link: OpportunitySourceLink | None = None) -> dict[str, Any]:
    reasons: list[str] = []
    missing: list[str] = []
    evidence: list[dict[str, Any]] = []
    score = 0

    url = (source_link.source_url if source_link and source_link.source_url else opp.canonical_url) or ""
    title = (opp.title or "").strip()
    org = None
    if opp.organization and opp.organization.name:
        org = opp.organization.name
    # sometimes org name is generic source name - treat carefully
    desc = (opp.description_text or "").strip()
    location = (opp.location_text or "").strip()
    country = (opp.country_code or "").strip()

    # 1 URL/detail (20)
    if _is_detail_like_url(url):
        score += 20
        evidence.append({"field": "url", "status": "ok", "value": url})
    elif url:
        reasons.append("URL is generic/portal-like, not a specific job detail page")
        missing.append("job_detail_url")
        evidence.append({"field": "url", "status": "portal_or_generic", "value": url})
    else:
        reasons.append("Missing URL")
        missing.append("url")

    # 2 title (15)
    title_low = title.lower()
    generic_title = (not title) or any(h in title_low for h in GENERIC_TITLE_HINTS) or len(title) < 5
    if title and not generic_title:
        score += 15
        evidence.append({"field": "title", "status": "ok", "value": title})
    else:
        reasons.append("Title is missing or too generic")
        missing.append("real_job_title")

    # 3 employer (10)
    org_generic = False
    if org:
        org_low = org.lower()
        org_generic = any(x in org_low for x in ["jobsearch", "portal", "official", "indeed", "linkedin", "eures"]) and not _is_detail_like_url(url)
    if org and not org_generic:
        score += 10
        evidence.append({"field": "employer", "status": "ok", "value": org})
    else:
        reasons.append("Employer not clearly identified")
        missing.append("employer")

    # 4 location/country (10)
    if location or country:
        score += 10
        evidence.append({"field": "location", "status": "ok", "value": location or country})
    else:
        reasons.append("Location/country details missing")
        missing.append("location")

    # 5 description/requirements (15)
    if len(desc) >= 40:
        score += 15
        evidence.append({"field": "description", "status": "ok", "value": desc[:120]})
    else:
        reasons.append("Description/requirements missing or too short")
        missing.append("description")

    # 6 freshness (10)
    posted = opp.posted_at or opp.first_seen_at
    if posted:
        score += 5
        evidence.append({"field": "posted_or_seen", "status": "partial", "value": posted.isoformat()})
    else:
        missing.append("posted_date")
    if opp.deadline_at:
        score += 5
        evidence.append({"field": "deadline", "status": "ok", "value": opp.deadline_at.isoformat()})
    else:
        missing.append("deadline")

    # 7 source credibility (10)
    trust = (source.trust_score if source and source.trust_score is not None else 50)
    if trust >= 70:
        score += 10
        reasons.append("Source trust is high")
    elif trust >= 40:
        score += 6
        reasons.append("Source trust is medium")
    else:
        score += 2
        reasons.append("Source trust is low/unknown")

    # 8 actionability signals (10)
    action_signals = 0
    if _is_detail_like_url(url):
        action_signals += 5
    if desc:
        action_signals += 2
    if not opp.expired_at:
        action_signals += 3
    score += min(10, action_signals)
    if opp.expired_at:
        reasons.append("Opportunity is expired")
        missing.append("active_status")

    score = max(0, min(100, score))

    # classification
    portal_only = _is_portal_url(url) or (generic_title and not _is_detail_like_url(url))
    essential_missing = any(x in missing for x in ["job_detail_url", "real_job_title", "url"])

    if opp.status in {"EXPIRED", "expired"} or opp.expired_at:
        status = "EXPIRED"
    elif opp.status in {"CLOSED", "closed"}:
        status = "CLOSED"
    elif portal_only:
        status = "PORTAL_ONLY"
    elif essential_missing:
        status = "NEEDS_REVIEW"
    else:
        # real-looking but maybe incomplete
        status = "VERIFIED" if score >= 60 and not any(x in missing for x in ["employer", "description"]) else "NEEDS_REVIEW"

    # ACTIONABLE requires strict criteria, never by score alone
    actionable = (
        status == "VERIFIED"
        and _is_detail_like_url(url)
        and bool(title) and not generic_title
        and bool(org) and not org_generic
        and bool(country or location)
        and len(desc) >= 40
        and not opp.expired_at
    )
    if actionable:
        status = "ACTIONABLE"

    return {
        "status": status,
        "score": score,
        "actionable": actionable,
        "reasons": reasons,
        "missing_fields": missing,
        "evidence": evidence,
        "checked_at": _now().isoformat(),
        "weights": {
            "detail_url": 20, "real_title": 15, "employer": 10, "location_country": 10,
            "description_requirements": 15, "freshness": 10, "source_trust": 10, "actionability_signals": 10,
        },
        "rule": "No ACTIONABLE by score alone; missing essential fields forces review; portal/homepage => PORTAL_ONLY",
    }


def _append_history(payload: dict[str, Any], entry: dict[str, Any], *, limit: int = 30) -> dict[str, Any]:
    history = list(payload.get("validation_history") or [])
    history.append(entry)
    payload["validation_history"] = history[-limit:]
    return payload


def apply_validation(session: Session, opportunity_id: str, *, actor: str = "system:validator") -> dict[str, Any]:
    opp = session.get(Opportunity, opportunity_id)
    if not opp:
        raise ValueError("Opportunity not found")
    link = session.execute(select(OpportunitySourceLink).where(OpportunitySourceLink.opportunity_id == opp.id)).scalars().first()
    source = session.get(Source, link.source_id) if link else None
    result = validate_opportunity(opp, source=source, source_link=link)
    old_status = opp.status
    # Preserve human REJECTED unless explicitly revalidated by keeping evidence but showing auto result; we still store history.
    payload = dict(opp.normalized_payload_json or {})
    human_review = payload.get("human_review") or {}
    if human_review.get("decision") == "REJECTED" and opp.status == "REJECTED":
        result["status"] = "REJECTED"
        result["actionable"] = False
        result["reasons"] = list(result.get("reasons") or []) + ["Human review rejected this opportunity"]
    opp.status = result["status"]
    payload["validation"] = result
    payload["last_validation_at"] = result["checked_at"]
    _append_history(payload, {
        "at": result["checked_at"],
        "actor": actor,
        "old_status": old_status,
        "new_status": result["status"],
        "score": result["score"],
        "missing_fields": result.get("missing_fields") or [],
    })
    opp.normalized_payload_json = payload
    session.commit()
    return {"id": opp.id, "old_status": old_status, **result}


def validate_opportunities(session: Session, *, limit: int = 500, only_unvalidated: bool = False, actor: str = "system:validator") -> dict[str, Any]:
    q = select(Opportunity).order_by(Opportunity.created_at.desc()).limit(limit)
    rows = session.execute(q).scalars().all()
    counts = {k: 0 for k in ["RAW", "NEEDS_REVIEW", "VERIFIED", "ACTIONABLE", "EXPIRED", "CLOSED", "REJECTED", "PORTAL_ONLY"]}
    checked = 0
    for opp in rows:
        payload = dict(opp.normalized_payload_json or {})
        if only_unvalidated and payload.get("validation"):
            continue
        link = session.execute(select(OpportunitySourceLink).where(OpportunitySourceLink.opportunity_id == opp.id)).scalars().first()
        source = session.get(Source, link.source_id) if link else None
        result = validate_opportunity(opp, source=source, source_link=link)
        human_review = payload.get("human_review") or {}
        old_status = opp.status
        if human_review.get("decision") == "REJECTED" and opp.status == "REJECTED":
            result["status"] = "REJECTED"
            result["actionable"] = False
        opp.status = result["status"]
        payload["validation"] = result
        payload["last_validation_at"] = result["checked_at"]
        _append_history(payload, {
            "at": result["checked_at"],
            "actor": actor,
            "old_status": old_status,
            "new_status": result["status"],
            "score": result["score"],
            "missing_fields": result.get("missing_fields") or [],
        })
        opp.normalized_payload_json = payload
        counts[result["status"]] = counts.get(result["status"], 0) + 1
        checked += 1
    session.commit()
    return {"checked": checked, "counts": counts}


def apply_human_review(session: Session, opportunity_id: str, *, decision: str, actor: str, reason: str = "") -> dict[str, Any]:
    decision = (decision or "").strip().upper()
    if decision not in {"VERIFIED", "REJECTED", "NEEDS_REVIEW"}:
        raise ValueError("decision must be VERIFIED, REJECTED, or NEEDS_REVIEW")
    opp = session.get(Opportunity, opportunity_id)
    if not opp:
        raise ValueError("Opportunity not found")
    now = _now().isoformat()
    payload = dict(opp.normalized_payload_json or {})
    old_status = opp.status
    payload["human_review"] = {
        "decision": decision,
        "actor": actor or "human",
        "reason": (reason or "").strip()[:1000],
        "at": now,
    }
    opp.status = decision
    payload.setdefault("validation", {})
    _append_history(payload, {
        "at": now,
        "actor": actor or "human",
        "old_status": old_status,
        "new_status": decision,
        "score": (payload.get("validation") or {}).get("score"),
        "missing_fields": (payload.get("validation") or {}).get("missing_fields") or [],
        "human_reason": (reason or "").strip()[:500],
    })
    opp.normalized_payload_json = payload
    session.commit()
    return {"id": opp.id, "old_status": old_status, "status": decision, "actor": actor, "reason": reason, "at": now}
