# Phase 2F — Live Evidence Test (Limited)

**Date:** 2026-12-12  
**Type:** Limited live evidence test (rule-engine validation on real public job pages)  
**Scope:** 3 independent real job detail pages + 1 portal/listing page  
**Method:** Fetched real job data from public Greenhouse board API (GitLab board), constructed opportunity objects, ran `db.opportunity_validation.validate_opportunity`.

## Results

| # | URL | Title | Status | Score | Actionable | Missing |
|---|---|---|---|---:|---:|---|
| 1 | https://job-boards.greenhouse.io/gitlab/jobs/8962191002 | Backend Engineer (Go), Primitives: Workflow Engine | ACTIONABLE | 95 | true | deadline |
| 2 | https://job-boards.greenhouse.io/gitlab/jobs/8704363002 | Backend Engineer (Python),AI Engineering: Agent Foundations | ACTIONABLE | 95 | true | deadline |
| 3 | https://job-boards.greenhouse.io/gitlab/jobs/8940898002 | Backend Engineer (Ruby), AI Engineering: AI Catalog | ACTIONABLE | 95 | true | deadline |
| 4 | https://job-boards.greenhouse.io/gitlab | GitLab Jobs (portal) | PORTAL_ONLY | 20 | false | job_detail_url, real_job_title, employer, location, description, deadline |

## Observations
- Real detail pages were correctly classified as **ACTIONABLE** (detail URL, real title, employer, location/description evidence present).
- Portal/listing page was correctly classified as **PORTAL_ONLY** (generic title, no detail URL, missing core evidence).
- Missing `deadline` on detail pages is expected and does not force non-actionable when core evidence exists.
- This validates the rule engine behavior, not full crawl->DB ingestion for these specific URLs.

## Fix applied during test
- Refined `_is_detail_like_url` to inspect path segments/hints (not whole URL hostname) so board roots are not mistaken as detail pages.
- Expanded generic title hints to include plain "jobs/open roles/job openings".

## Status
- Phase 2F rule engine live-evidence sanity: **TESTED (limited)**
- Full crawl+ingest+DB persistence on these sources: **NOT VERIFIED**
