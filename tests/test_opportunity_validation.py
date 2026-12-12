from datetime import datetime, timezone

from db.opportunity_validation import validate_opportunity


class Obj:
    def __init__(self, **kw):
        for k, v in kw.items():
            setattr(self, k, v)


def test_portal_url_is_not_actionable():
    opp = Obj(
        title="Job Search Portal",
        canonical_url="https://example.com/jobs",
        description_text="Welcome to our jobs portal",
        location_text="",
        country_code="FI",
        organization=Obj(name="Example Careers"),
        posted_at=None,
        first_seen_at=None,
        deadline_at=None,
        expired_at=None,
        status="RAW",
        normalized_payload_json={},
    )
    res = validate_opportunity(opp, source=Obj(trust_score=80), source_link=Obj(source_url="https://example.com/jobs"))
    assert res["status"] == "PORTAL_ONLY"
    assert res["actionable"] is False
    assert "job_detail_url" in res["missing_fields"] or "real_job_title" in res["missing_fields"]


def test_detail_job_can_be_actionable_when_evidence_sufficient():
    opp = Obj(
        title="Registered Midwife - Maternity Ward",
        canonical_url="https://hospital.example.com/careers/jobs/12345-midwife",
        description_text="We are hiring a registered midwife. Requirements: midwifery degree, English communication, clinical experience. Visa support may be available.",
        location_text="Helsinki",
        country_code="FI",
        organization=Obj(name="Helsinki Hospital"),
        posted_at=datetime(2026, 12, 1, tzinfo=timezone.utc),
        first_seen_at=datetime(2026, 12, 1, tzinfo=timezone.utc),
        deadline_at=None,
        expired_at=None,
        status="RAW",
        normalized_payload_json={},
    )
    res = validate_opportunity(opp, source=Obj(trust_score=80), source_link=Obj(source_url=opp.canonical_url))
    assert res["status"] == "ACTIONABLE"
    assert res["actionable"] is True
    assert res["score"] >= 60


def test_missing_essential_fields_forces_review():
    opp = Obj(
        title="Software Engineer",
        canonical_url="https://company.example.com/careers/jobs/engineer-1",
        description_text="Short",
        location_text="",
        country_code="",
        organization=None,
        posted_at=None,
        first_seen_at=None,
        deadline_at=None,
        expired_at=None,
        status="RAW",
        normalized_payload_json={},
    )
    res = validate_opportunity(opp, source=Obj(trust_score=50), source_link=Obj(source_url=opp.canonical_url))
    assert res["status"] == "NEEDS_REVIEW"
    assert res["actionable"] is False
