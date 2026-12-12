from __future__ import annotations

from datetime import datetime, timezone
from pathlib import Path
from typing import Any
import os

from sqlalchemy import func, or_, select
from sqlalchemy.orm import Session

from .engine import get_engine
from .models import Applicant, Application, EmailMessage, Followup, Opportunity, OpportunitySnapshot, OpportunitySourceLink, Source

PROJECT_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_DB_PATH = PROJECT_ROOT / "data" / "migrationhunter.db"


class DatabaseNotReadyError(RuntimeError):
    pass


def _sqlite_path_from_url(url: str) -> Path | None:
    if not url.startswith("sqlite:///"):
        return None
    raw = url[len("sqlite:///"):]
    return Path(raw)


def resolve_database_target(db_path: str | os.PathLike[str] | None = None) -> str:
    """Resolve DB target without creating directories/files.

    - explicit arg / MIGRATIONHUNTER_DB_PATH may be a SQLAlchemy URL or path.
    - relative file paths are resolved against project root (not CWD).
    """
    configured = db_path or os.getenv("MIGRATIONHUNTER_DB_PATH")
    if configured:
        if isinstance(configured, str) and "://" in configured:
            return configured
        p = Path(configured)
        if not p.is_absolute():
            p = PROJECT_ROOT / p
        return f"sqlite:///{p.as_posix()}"
    return f"sqlite:///{DEFAULT_DB_PATH.as_posix()}"


def ensure_database_ready(db_path: str | None = None) -> str:
    url = resolve_database_target(db_path)
    p = _sqlite_path_from_url(url)
    if p is not None and not p.exists():
        raise DatabaseNotReadyError(
            f"Database file not found: {p}. "
            "Initialize it with: python -m alembic upgrade head "
            "and then import reference data (see docs/TESTING.md / db importers). "
            "Set MIGRATIONHUNTER_DB_PATH to point to an initialized database if needed."
        )
    engine = get_engine(url, echo=False)
    try:
        with engine.connect() as conn:
            conn.execute(select(1))
    finally:
        engine.dispose()
    return url


def get_session_factory_for_db(db_path: str | None = None):
    url = ensure_database_ready(db_path)
    engine = get_engine(url)
    from sqlalchemy.orm import sessionmaker
    return sessionmaker(bind=engine, autoflush=False, autocommit=False, expire_on_commit=False, future=True)


def list_applicants(session: Session) -> list[dict[str, Any]]:
    rows = session.execute(select(Applicant).order_by(Applicant.display_name)).scalars().all()
    return [
        {"id": a.applicant_key or a.id, "uuid": a.id, "name_fa": a.display_name_fa or a.display_name, "name": a.display_name, "email": a.email_primary}
        for a in rows
    ]


def list_opportunities(
    session: Session,
    *,
    country: str | None = None,
    track: str | None = None,
    source: str | None = None,
    q: str | None = None,
    status: str | None = None,
    min_score: int | None = None,
    limit: int = 200,
) -> list[dict[str, Any]]:
    stmt = (
        select(Opportunity, Source.name)
        .select_from(Opportunity)
        .join(OpportunitySourceLink, OpportunitySourceLink.opportunity_id == Opportunity.id, isouter=True)
        .join(Source, Source.id == OpportunitySourceLink.source_id, isouter=True)
        .order_by(Opportunity.last_seen_at.desc().nullslast(), Opportunity.created_at.desc())
    )
    if country:
        stmt = stmt.where(Opportunity.country_code == country.upper())
    if track:
        stmt = stmt.where(Opportunity.opportunity_type == track)
    if source:
        stmt = stmt.where(Source.name == source)
    if q:
        like = f"%{q.strip()}%"
        stmt = stmt.where(or_(Opportunity.title.ilike(like), Opportunity.description_text.ilike(like)))
    if status:
        stmt = stmt.where(Opportunity.status == status)
    rows = session.execute(stmt).all()
    seen = set()
    out = []
    for opp, source_name in rows:
        if opp.id in seen:
            continue
        seen.add(opp.id)
        v = ((opp.normalized_payload_json or {}).get('validation') or {}) if isinstance(opp.normalized_payload_json, dict) else {}
        score = v.get('score')
        if min_score is not None and (score is None or int(score) < min_score):
            continue
        out.append({
            "id": opp.id,
            "title": opp.title,
            "country": opp.country_code,
            "type": opp.opportunity_type,
            "source": source_name,
            "url": opp.canonical_url,
            "status": opp.status,
            "score": score,
            "missing": v.get('missing_fields') or [],
            "last_seen_at": opp.last_seen_at.isoformat() if opp.last_seen_at else None,
        })
        if len(out) >= limit:
            break
    return out


def list_applications(session: Session, *, applicant_key: str | None = None, limit: int = 200) -> list[dict[str, Any]]:
    stmt = select(Application, Applicant).join(Applicant, Applicant.id == Application.applicant_id, isouter=True)
    if applicant_key:
        stmt = stmt.where(Applicant.applicant_key == applicant_key)
    stmt = stmt.order_by(Application.applied_at.desc().nullslast(), Application.created_at.desc()).limit(limit)
    rows = session.execute(stmt).all()
    return [
        {
            "id": app.id,
            "external_ref": app.external_ref,
            "applicant": a.display_name if a else None,
            "applicant_key": a.applicant_key if a else None,
            "status": app.status,
            "applied_at": app.applied_at.isoformat() if app.applied_at else None,
            "opportunity_id": app.opportunity_id,
            "notes": app.notes,
        }
        for app, a in rows
    ]


def list_sources(session: Session, *, track: str | None = None, enabled_only: bool = True) -> list[dict[str, Any]]:
    stmt = select(Source).order_by(Source.name)
    if track:
        stmt = stmt.where(Source.track == track)
    if enabled_only:
        stmt = stmt.where(Source.enabled == True)  # noqa: E712
    rows = session.execute(stmt).scalars().all()
    return [{"id": s.id, "source_key": s.source_key, "name": s.name, "track": s.track, "country_code": s.country_code, "base_url": s.base_url, "enabled": s.enabled} for s in rows]


def list_followups(session: Session, *, status: str | None = None, overdue_only: bool = False, limit: int = 200) -> list[dict[str, Any]]:
    stmt = select(Followup, Applicant).join(Applicant, Applicant.id == Followup.applicant_id, isouter=True)
    now = datetime.now(timezone.utc)
    if status:
        stmt = stmt.where(Followup.status == status)
    if overdue_only:
        stmt = stmt.where(Followup.due_at.is_not(None), Followup.due_at < now, Followup.status != 'completed')
    stmt = stmt.order_by(Followup.due_at.asc().nullslast(), Followup.created_at.desc()).limit(limit)
    rows = session.execute(stmt).all()
    return [
        {
            "id": f.id,
            "title": f.title,
            "status": f.status,
            "due_at": f.due_at.isoformat() if f.due_at else None,
            "applicant": a.display_name if a else None,
            "applicant_key": a.applicant_key if a else None,
            "application_id": f.application_id,
            "email_message_id": f.email_message_id,
            "legacy_ref": f.legacy_ref,
        }
        for f, a in rows
    ]


def dashboard_metrics(session: Session) -> dict[str, Any]:
    now = datetime.now(timezone.utc)
    return {
        "applicants": session.scalar(select(func.count()).select_from(Applicant)) or 0,
        "opportunities": session.scalar(select(func.count()).select_from(Opportunity)) or 0,
        "jobs": session.scalar(select(func.count()).select_from(Opportunity).where(Opportunity.opportunity_type == 'job')) or 0,
        "education": session.scalar(select(func.count()).select_from(Opportunity).where(Opportunity.opportunity_type == 'education')) or 0,
        "applications": session.scalar(select(func.count()).select_from(Application)) or 0,
        "followups_pending": session.scalar(select(func.count()).select_from(Followup).where(Followup.status == 'pending')) or 0,
        "followups_unresolved": session.scalar(select(func.count()).select_from(Followup).where(Followup.status == 'unresolved')) or 0,
        "followups_overdue": session.scalar(select(func.count()).select_from(Followup).where(Followup.due_at.is_not(None), Followup.due_at < now, Followup.status != 'completed')) or 0,
        "emails": session.scalar(select(func.count()).select_from(EmailMessage)) or 0,
    }


def update_application_status(session: Session, application_id: str, new_status: str, *, actor: str = "web_ui", reason: str = "") -> bool:
    allowed = {
        "draft", "sent", "replied", "follow_up", "interview", "offer", "rejected", "closed", "unknown",
        # lifecycle statuses (Phase 2J)
        "DISCOVERED", "VALIDATING", "VERIFIED", "SHORTLISTED", "HUMAN_REVIEW", "APPROVED", "PREPARED", "SENT",
        "FOLLOW_UP", "RESPONSE", "INTERVIEW", "OFFER", "REJECTED", "CLOSED",
    }
    if new_status not in allowed:
        raise ValueError("Invalid status")
    if new_status == "APPROVED" and actor in {"system", "automation", "auto"}:
        raise ValueError("APPROVED requires human confirmation")
    app = session.get(Application, application_id)
    if not app:
        return False
    old = app.status
    app.status = new_status
    meta = dict(app.metadata_json or {})
    history = list(meta.get("status_history") or [])
    history.append({
        "at": datetime.now(timezone.utc).isoformat(),
        "from": old,
        "to": new_status,
        "actor": actor,
        "reason": (reason or "")[:500],
    })
    meta["status_history"] = history[-100:]
    app.metadata_json = meta
    session.commit()
    return True


def complete_followup(session: Session, followup_id: str) -> bool:
    f = session.get(Followup, followup_id)
    if not f:
        return False
    f.status = "completed"
    f.completed_at = datetime.now(timezone.utc)
    session.commit()
    return True


def add_followup(session: Session, *, title: str, due_date: str | None = None, applicant_key: str | None = None, application_id: str | None = None, notes: str | None = None) -> str:
    title = (title or "").strip()
    if not title:
        raise ValueError("Title is required")
    if len(title) > 300:
        raise ValueError("Title too long")
    app = session.get(Application, application_id) if application_id else None
    if application_id and not app:
        raise ValueError("Application not found")
    applicant = None
    if applicant_key:
        applicant = session.execute(select(Applicant).where(Applicant.applicant_key == applicant_key)).scalar_one_or_none()
        if applicant is None:
            raise ValueError("Applicant not found")
    if app and applicant and app.applicant_id != applicant.id:
        raise ValueError("Applicant/application mismatch")
    due_at = None
    if due_date:
        try:
            due_at = datetime.strptime(due_date.strip(), "%Y-%m-%d").replace(tzinfo=timezone.utc)
        except ValueError as e:
            raise ValueError("Invalid due date") from e
    f = Followup(
        applicant_id=app.applicant_id if app else (applicant.id if applicant else None),
        application_id=app.id if app else None,
        due_at=due_at,
        status="pending",
        title=title,
        notes=(notes or "").strip() or None,
        reminder_source="web_ui",
    )
    session.add(f)
    session.commit()
    return f.id

def get_opportunity_detail(session: Session, opportunity_id: str) -> dict[str, Any] | None:
    opp = session.get(Opportunity, opportunity_id)
    if not opp:
        return None
    links = session.execute(select(OpportunitySourceLink).where(OpportunitySourceLink.opportunity_id == opp.id)).scalars().all()
    src_rows = []
    for link in links:
        src = session.get(Source, link.source_id)
        src_rows.append({
            "source_name": src.name if src else None,
            "source_key": src.source_key if src else None,
            "source_url": link.source_url,
            "is_primary": bool(link.is_primary),
            "first_seen_at": link.first_seen_at.isoformat() if link.first_seen_at else None,
            "last_seen_at": link.last_seen_at.isoformat() if link.last_seen_at else None,
        })
    snaps = session.execute(select(OpportunitySnapshot).where(OpportunitySnapshot.opportunity_id == opp.id).order_by(OpportunitySnapshot.observed_at.desc()).limit(20)).scalars().all()
    applications = session.execute(select(Application).where(Application.opportunity_id == opp.id).order_by(Application.created_at.desc()).limit(50)).scalars().all()
    payload = opp.normalized_payload_json or {}
    validation = payload.get("validation") or {}
    history = payload.get("validation_history") or []
    human_review = payload.get("human_review") or {}
    return {
        "id": opp.id,
        "title": opp.title,
        "type": opp.opportunity_type,
        "country": opp.country_code,
        "location": opp.location_text,
        "url": opp.canonical_url,
        "status": opp.status,
        "description": opp.description_text,
        "posted_at": opp.posted_at.isoformat() if opp.posted_at else None,
        "deadline_at": opp.deadline_at.isoformat() if opp.deadline_at else None,
        "first_seen_at": opp.first_seen_at.isoformat() if opp.first_seen_at else None,
        "last_seen_at": opp.last_seen_at.isoformat() if opp.last_seen_at else None,
        "expired_at": opp.expired_at.isoformat() if opp.expired_at else None,
        "organization": opp.organization.name if opp.organization else None,
        "sources": src_rows,
        "snapshots": [
            {
                "observed_at": s.observed_at.isoformat() if s.observed_at else None,
                "change_type": s.change_type,
                "status": s.status,
                "title": s.title,
                "url": s.url,
            } for s in snaps
        ],
        "applications": [
            {"id": a.id, "status": a.status, "external_ref": a.external_ref, "applied_at": a.applied_at.isoformat() if a.applied_at else None}
            for a in applications
        ],
        "validation": validation,
        "validation_history": history,
        "human_review": human_review,
        "raw_payload": opp.raw_payload_json or {},
    }


def list_sources_summary(session: Session) -> list[dict[str, Any]]:
    rows = session.execute(select(Source).order_by(Source.name)).scalars().all()
    out = []
    for s in rows:
        opp_count = session.scalar(select(func.count()).select_from(OpportunitySourceLink).where(OpportunitySourceLink.source_id == s.id)) or 0
        out.append({
            "id": s.id,
            "source_key": s.source_key,
            "name": s.name,
            "track": s.track,
            "country_code": s.country_code,
            "base_url": s.base_url,
            "enabled": bool(s.enabled),
            "trust_score": s.trust_score,
            "opportunity_links": int(opp_count),
        })
    return out


def get_applicant_detail(session: Session, applicant_key: str) -> dict[str, Any] | None:
    a = session.execute(select(Applicant).where(Applicant.applicant_key == applicant_key)).scalar_one_or_none()
    if not a:
        return None
    apps = session.execute(select(Application).where(Application.applicant_id == a.id).order_by(Application.created_at.desc()).limit(100)).scalars().all()
    fups = session.execute(select(Followup).where(Followup.applicant_id == a.id).order_by(Followup.due_at.asc().nullslast()).limit(100)).scalars().all()
    emails = session.execute(select(EmailMessage).where(EmailMessage.applicant_id == a.id).order_by(EmailMessage.received_at.desc().nullslast()).limit(100)).scalars().all()
    profiles = list(a.profiles or [])
    aliases = list(a.aliases or [])
    return {
        "id": a.applicant_key or a.id,
        "uuid": a.id,
        "name": a.display_name,
        "name_fa": a.display_name_fa,
        "email": a.email_primary,
        "phone": a.phone,
        "is_active": bool(a.is_active),
        "profiles": [{"label": p.profile_label, "headline": p.headline, "profession": p.profession, "location": p.location_text, "linkedin_url": p.linkedin_url, "source_path": p.source_path, "is_current": bool(p.is_current)} for p in profiles],
        "aliases": [{"alias_key": al.alias_key, "source_system": al.source_system} for al in aliases],
        "applications": [{"id": ap.id, "status": ap.status, "external_ref": ap.external_ref, "applied_at": ap.applied_at.isoformat() if ap.applied_at else None, "opportunity_id": ap.opportunity_id} for ap in apps],
        "followups": [{"id": f.id, "title": f.title, "status": f.status, "due_at": f.due_at.isoformat() if f.due_at else None} for f in fups],
        "emails": [{"id": e.id, "direction": e.direction, "subject": e.subject, "from": e.from_email, "to": e.to_email, "status": e.status, "classification": e.classification, "sent_at": e.sent_at.isoformat() if e.sent_at else None, "received_at": e.received_at.isoformat() if e.received_at else None} for e in emails],
    }

