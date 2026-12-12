# MigrationHunter — Master Scenario (سناریوی جامع و اجرایی)

**تاریخ تدوین:** 2026-12-12  
**وضعیت سند:** ACTIVE / LIVING (مبتنی بر واقعیت کد و دیتابیس)  
**مالک فنی:** تیم MigrationHunter  
**مسیر پروژه:** `D:\Design & Source Code\Imigration\MigrationHunter`  
**مخزن:** `https://github.com/Soheiladv/Iran-to-Opportunity`  
**دیتابیس عملیاتی:** `data/migrationhunter.db` (SQLite)

> این سند جایگزین/مرجع بالادستی سناریوهای پراکنده است. اسناد قدیمی (`PLAN_OPERATION.md`, `00_README_FA.md`, `EXECUTION_GUIDE.md`, `BUILD_VERIFICATION.md`, `docs/reports/PROJECT_STATUS_AUDIT.md`, اسناد `docs/database/*`) همچنان به‌عنوان سابقه حفظ می‌شوند و نباید بدون دلیل حذف شوند. در تعارض، **واقعیت کد + DB + تست** ملاک است.

---

## 1) Vision and Product Goals

### چشم‌انداز
MigrationHunter یک سامانه عملیاتی محلی برای مدیریت end-to-end مسیر مهاجرت شغلی/تحصیلی ایرانیان است: کشف فرصت، اعتبارسنجی شواهد، تطبیق با متقاضی، مدیریت درخواست، مکاتبات ایمیلی، پیگیری، و آمادگی پرونده.

### هدف محصول
- تبدیل خروجی‌های پراکنده کراول/جستجو به **فرصت‌های قابل‌پیگیری** با شواهد.
- پشتیبانی هم‌زمان از چند متقاضی مستقل (Multi-Applicant).
- جلوگیری از ادعاهای غیرقابل‌اتکا: هر وضعیت مهم باید مبنای داده/شواهد داشته باشد.
- کاهش کار دستی تکراری، بدون خودکارسازی عملیات حساس (ارسال ایمیل/ثبت درخواست/تأیید نهایی).

### خروجی نهایی مورد انتظار
`Opportunity Discovery -> Evidence/Verification -> Matching -> Human Review -> Application -> Follow-up -> Communication -> Visa/Education Tracking -> Outcome`

---

## 2) Current Project State (بر اساس ممیزی کد/DB)

### وضعیت کلی
پروژه یک سیستم هیبرید **Python محلی** است (نه Django/FastAPI production stack). دو لایه هم‌زمان وجود دارد:
- **Legacy/file-based pipeline:** اسکریپت‌های `job_crawler.py`, `education_crawler.py`, `web_ui.py`, `run.py`, خروجی JSON/Excel/MD.
- **DB-backed core (جدیدتر):** SQLite + SQLAlchemy + Alembic در `db/`, `migrations/`, `data/migrationhunter.db` برای applicants/opportunities/applications/followups/email workspace/sources/crawl runs/snapshots.

### شواهد کلیدی
- DB آماده و مهاجرت‌شده: `alembic_version` = `3c1a_email_workspace` (آخرین migration موجود در مخزن).
- جداول DB: `applicants`, `applicant_profiles`, `opportunities`, `opportunity_source_links`, `opportunity_snapshots`, `applications`, `followups`, `email_*`, `sources`, `crawl_runs`, `matches`, `visa_cases` ...
- Web UI محلی: `web_ui.py` (3511 خط) با routeهای DB-backed برای dashboard/opportunities/applications/followups/applicants/email و routeهای legacy برای education/visa/reports/settings/linkedin.
- سرویس اعتبارسنجی فرصت: `db/opportunity_validation.py`.
- سرویس ایمیل: `db/email_service.py`, `db/email_web.py`.
- Firecrawl: کلاینت/ingest در `db/firecrawl_client.py`, `db/firecrawl_ingest.py` (در UI دکمه ingest exists). اتصال MCP Firecrawl در `opencode.json` (untracked) وجود دارد.

### خلاصه واقع‌بینانه
- **هسته عملیاتی محلی:** IMPLEMENTED/جزئی.
- **Production-grade reliability/security/automation:** ناقص.
- **Live external acceptance (ایمیل واقعی، crawl واقعی در محیط هدف، send واقعی):** NOT VERIFIED / محدود.

---

## 3) Implemented Features (وضعیت واقعی)

| حوزه | وضعیت | شواهد | توضیح |
|---|---|---|---|
| SQLite schema + Alembic migrations | IMPLEMENTED | `db/models/*`, `migrations/versions/*`, `alembic.ini` | Schema اصلی و email workspace ایجاد شده. |
| DB session/engine/services | IMPLEMENTED | `db/engine.py`, `db/session.py`, `db/services.py` | خواندن داشبورد/لیست‌ها از DB. |
| Applicants (DB model + import) | IMPLEMENTED | `db/models/applicant.py`, `db/importers/applicants.py`, `/applicants` | لیست متقاضی‌ها و شمارنده‌ها. |
| Opportunities storage + source links + snapshots | IMPLEMENTED | `db/models/opportunity.py`, `db/importers/*` | ساختار فرصت/منبع/اسنپ‌شات موجود است. |
| Opportunity validation rule engine | IMPLEMENTED | `db/opportunity_validation.py`, `/opportunities/validate` | امتیاز 0-100، وضعیت PORTAL_ONLY/NEEDS_REVIEW/VERIFIED/ACTIONABLE/EXPIRED/CLOSED. |
| Firecrawl ingest (job) | IMPLEMENTED (code path) | `db/firecrawl_ingest.py`, `/opportunities/crawl` POST | نیازمند env `FIRECRAWL_API_KEY` و منبع معتبر؛ اجرای واقعی در این ممیزی انجام نشده. |
| Applications tracking (DB list + status update) | IMPLEMENTED (basic) | `db/services.py`, `/applications`, `/applications/status` | تغییر وضعیت محدود و بدون workflow کامل تاریخچه. |
| Followups (DB list/add/complete) | IMPLEMENTED (basic) | `db/services.py`, `/followups*` | پیگیری پایه موجود است. |
| Email workspace (DB + UI + service) | IMPLEMENTED (partial) | `db/models/email.py`, `db/email_service.py`, `db/email_web.py`, `/email*` | تنظیم حساب، sync IMAP، قالب‌ها، draft، send با تأیید صریح. Live acceptance واقعی نشده. |
| Legacy crawlers/reports | IMPLEMENTED | `job_crawler.py`, `education_crawler.py`, `unified_report.py`, `build_dashboard.py` | مسیر file-based همچنان فعال/مورد استفاده. |
| Visa journey tracker (legacy/file) | IMPLEMENTED (partial) | `visa_tracker.py`, `/visa*` in web_ui | چک‌لیست/دفترچه، نه سیستم کیس ویزای DB-محور کامل. |
| Education application bank (legacy/file) | IMPLEMENTED (partial) | `education_crawler.py`, `/education*` | بانک JSON محلی؛ با DB opportunity/application یکپارچه نشده. |
| LinkedIn live workflow | IMPLEMENTED (fragile) | `linkedin_live.py`, `/linkedin*` | وابسته به Selenium/Chrome/DOM؛ NOT VERIFIED در این اجرا. |
| Tests (pure/unit) | IMPLEMENTED (small) | `tests/*`, `pytest.ini` | 26 تست گذرانده شده قبلاً طبق گزارش فاز 1؛ پوشش integration کم. |

---

## 4) Incomplete Features

| قابلیت | وضعیت | شکاف اصلی |
|---|---|---|
| Opportunity detail page (sources/snapshots/verification history/human review) | PARTIALLY IMPLEMENTED | UI جزئیات/تاریخچه کامل ندارد. |
| Human review for opportunity (confirm/reject + actor/time/reason) | PLANNED/NOT VERIFIED | فیلد/فلو در DB/UI کامل نیست؛ نیازمند مدل audit/review event. |
| Applicant profile detail (full) | PARTIALLY IMPLEMENTED | DB profile هست اما صفحه جزئیات/گپ‌ها/مدارک/مچ کامل نیست. |
| Multi-applicant matching engine | PARTIALLY IMPLEMENTED | جدول `matches` هست؛ موتور امتیازدهی/دلایل/ریسک/اقدام و UI کامل نیست. |
| Application lifecycle history | PARTIALLY IMPLEMENTED | status update هست؛ تاریخچه انتقال وضعیت/actor/reason ندارد. |
| Email live acceptance | NOT VERIFIED | کد هست؛ اتصال واقعی IMAP/SMTP با حساب واقعی تست نشده. |
| Automation engine/scheduler | PLANNED | فقط اجراهای دستی؛ cron/scheduler/queue/pause-resume/run history واقعی ندارد. |
| Source governance dashboard | PARTIALLY IMPLEMENTED | جدول sources هست؛ health/reliability/conflict/stale governance کامل نیست. |
| Data quality/provenance/conflict resolution | PARTIALLY IMPLEMENTED | provenance پایه در source links/snapshots هست؛ conflict UI/قواعد کامل نیست. |
| Security/auth/RBAC/audit | PLANNED/PARTIAL | UI محلی بدون auth؛ secret handling بهتر شده اما RBAC/audit کامل نیست. |
| Backup/restore tested | PARTIALLY IMPLEMENTED | فایل‌های `.bak` وجود دارد؛ backup زمان‌بندی‌شده/restore test رسمی نشده. |
| Production readiness | PARTIALLY IMPLEMENTED | اجرای محلی ممکن؛ deploy/service management/health checks رسمی ناقص. |

---

## 5) Remaining Phases (Execution Plan)

وضعیت فازها در این سند بر اساس وضعیت فعلی کد علامت‌گذاری می‌شود و در ادامه با پیاده‌سازی واقعی به‌روزرسانی می‌شود.

| فاز | هدف | وضعیت شروع |
|---|---|---|
| 2F | Opportunity Verification Engine | IMPLEMENTED (core) / needs detail+human review+real evidence tests |
| 2G-1 | Live Email Acceptance | IMPLEMENTED (code) / NOT VERIFIED (live) |
| 2H | Multi-Applicant Matching Engine | PARTIAL (schema only) |
| 2I | Automation Engine | PLANNED |
| 2J | Complete Applicant & Opportunity Workflow | PARTIAL |
| 2K | Legacy Pages & Reporting | PARTIAL |
| 2L | Data Quality & Source Governance | PARTIAL |
| 2M | Security, Backup & Reliability | PARTIAL |
| 2N | Production Readiness | PARTIAL |

**Rule:** هر فاز بعد از پیاده‌سازی باید حداقل یک evidence (test/log/screenshot/data record) داشته باشد؛ در غیر این صورت NOT VERIFIED می‌ماند.

---

## 6) Functional Requirements

### 6.1 Applicants
- CRUD حداقلی پروفایل متقاضی (حداقل read/update در UI، create/import از config/DB).
- پروفایل مستقل برای هر متقاضی: هویت، تماس، حرفه، مهارت، زبان، مدارک، هدف کشور/ویزای، محدودیت‌ها.
- نمایش فرصت‌های matched، درخواست‌ها، ایمیل‌ها، follow-upها، gapها.

### 6.2 Opportunity Discovery & Verification
- Crawl/ingest از منابع مجاز.
- ثبت source link + snapshot + raw/normalized payload.
- اعتبارسنجی rule-based با شواهد فیلدبه‌فیلد.
- وضعیت‌ها: `RAW`, `NEEDS_REVIEW`, `VERIFIED`, `ACTIONABLE`, `EXPIRED`, `CLOSED`, `REJECTED`, `PORTAL_ONLY`.
- جدا بودن VERIFIED از ACTIONABLE.

### 6.3 Matching
- امتیاز 0-100 برای هر (applicant, opportunity).
- دلایل، نقاط قوت، شکاف‌ها، موانع قطعی، ریسک، اقدام پیشنهادی.
- عدم حدس داده نامعلوم (Unknown).

### 6.4 Applications
- چرخه وضعیت: `DISCOVERED`, `VALIDATING`, `VERIFIED`, `SHORTLISTED`, `HUMAN_REVIEW`, `APPROVED`, `PREPARED`, `SENT`, `FOLLOW_UP`, `RESPONSE`, `INTERVIEW`, `OFFER`, `REJECTED`, `CLOSED`.
- تاریخچه تغییر وضعیت (زمان، actor، دلیل).
- `APPROVED` فقط انسانی؛ `SENT` فقط پس از ارسال واقعی ثبت‌شده.

### 6.5 Email Workspace
- اتصال IMAP/SMTP با secret در env (نه DB).
- Sync inbound با dedupe.
- طبقه‌بندی محافظه‌کارانه.
- Draft/Template/Preview.
- ارسال واقعی فقط با تأیید صریح انسانی.

### 6.6 Follow-up / Automation / Reporting
- Follow-up دستی و پیشنهادی.
- Automation برای کارهای غیرحساس.
- گزارش‌های واقعی از DB/file evidence.

---

## 7) Non-Functional Requirements

- **Reliability:** خطاهای crawl/API نباید DB را خراب کند؛ transaction-safe.
- **Traceability:** داده مهم دارای source/time/evidence باشد.
- **Security:** secret خارج از DB/log/UI؛ حداقل hardening برای UI محلی.
- **Performance:** لیست‌ها paginated/limited؛ crawl با timeout/rate limit.
- **Maintainability:** logic جدید در `db/services` یا ماژول‌های کوچک؛ UI قدیمی را بدون شکستن توسعه بده.
- **Testability:** توابع pure با pytest؛ smoke tests برای مسیرهای حیاتی.
- **Local-first:** اجرا روی Windows/local machine.

---

## 8) System Architecture

### اجزا
- **CLI/scripts:** `run.py`, crawlers, validators, importers.
- **Web UI:** `web_ui.py` (`ThreadingHTTPServer`) + HTML server-rendered.
- **DB layer:** SQLAlchemy models + Alembic + SQLite.
- **Services:** opportunity validation, email service, firecrawl ingest.
- **Storage:** `data/` (DB/backups), `memory/` (legacy JSON/MD), `output/`, `dashboard/`.

### جریان داده (هدف)
`Source -> CrawlRun -> Raw payload/Snapshot -> Opportunity/SourceLink -> Validation evidence -> Match -> Human review -> Application -> Followup/Email -> Outcome`

### وضعیت معماری
- IMPLEMENTED: DB core + UI hybrid.
- TECH DEBT: `web_ui.py` monolithic، منطق duplicated بین legacy و DB، نبود API/service boundary واضح.

---

## 9) Database Architecture

### جداول اصلی (موجود)
- Applicant domain: `applicants`, `applicant_aliases`, `applicant_profiles`, `documents`
- Opportunity domain: `sources`, `organizations`, `countries`, `opportunities`, `opportunity_source_links`, `opportunity_snapshots`, `crawl_runs`, `matches`
- Application domain: `applications`, `contacts`, `followups`, `visa_cases`
- Email domain: `email_accounts`, `email_messages`, `email_templates`, `email_drafts`, `email_send_attempts`, `email_sync_runs`

### شکاف‌های schema
- Application status history/audit table (ندارد).
- Opportunity review decision table (ندارد؛ فعلاً باید در payload JSON ثبت شود).
- Match explanation fields غنی‌تر (JSON هست، کافی برای MVP).
- Automation run/job table (ندارد).

### Migration policy
- SQLite now, SQLAlchemy/Alembic.
- تغییر schema فقط با migration و backup.
- برای MVPهای محلی، metadata JSON قابل استفاده است اما برای audit دائمی جدول اختصاصی بهتر است.

---

## 10) Applicant Management

**Current:** مدل applicant/profile/alias موجود؛ `/applicants` لیست و لینک به applications/followups دارد.  
**Gap:** صفحه جزئیات، فرم ویرایش کامل، مدیریت مدارک/مهارت/زبان/محدودیت ساخت‌یافته، gap analysis.

**Plan:**
- صفحه `/applicants?id=...` (DB-backed) با پروفایل، alias، applications، followups، matched opportunities.
- فرم حداقلی ویرایش فیلدهای کلیدی.
- ذخیره داده ساخت‌یافته در `ApplicantProfile.metadata_json` بدون migration.

---

## 11) Opportunity Discovery

**Current:** crawlers legacy + Firecrawl ingest به DB.  
**Gap:** اجرای زمان‌بندی‌شده، source health یکپارچه، مشاهده run history در UI.

**Plan:**
- ثبت CrawlRun برای runهای دستی/خودکار.
- UI برای آخرین runها و خطاها.
- محدودیت rate/timeout/retry.

---

## 12) Opportunity Verification

**Current:** rule engine با score 0-100، evidence، missing fields، statuses اصلی.  
**Gap:** REJECTED workflow انسانی، verification history timeline، بررسی جزئیات صفحه آگهی واقعی در تست زنده محدود.

**Rules (must):**
- ACTIONABLE فقط وقتی URL/detail واقعی + عنوان واقعی + employer + location/country + description کافی + not expired.
- Portal/homepage => `PORTAL_ONLY`.
- Missing essential => `NEEDS_REVIEW`.
- Score alone never makes ACTIONABLE.
- Human reject => `REJECTED` با reason/time.

**Evidence model:** `normalized_payload_json.validation` + `validation_history[]` + `human_review`.

---

## 13) Employer Management

**Current:** `organizations`, `contacts` در DB؛ UI مدیریت اختصاصی کامل ندارد.  
**Gap:** صفحه employer/contact، dedupe، ارتباط با opportunities/applications.

**Plan:** حداقل صفحه read-only از DB + لینک از opportunity detail.

---

## 14) Evidence Management

**Current:** source links, crawl runs, snapshots, raw/normalized payload JSON.  
**Gap:** UI evidence timeline، file artifacts/screenshots index.

**Plan:** نمایش evidence در opportunity detail؛ نگهداری snapshot/history JSON.

---

## 15) Applicant Matching

**Current:** جدول `matches` موجود؛ منطق matching کامل ندارد.  
**Gap:** scoring engine، explainability، blockers، UI، tests.

**Scoring dimensions (0-100 total):**
1. Job Skills Match (20)
2. Experience Match (15)
3. Education Match (10)
4. Language Match (10)
5. Visa Eligibility Evidence (10)
6. Sponsorship/Relocation Evidence (10)
7. Professional Registration/License (10)
8. Location/Relocation Fit (5)
9. Salary/Contract Fit (5)
10. Applicant Constraints/Readiness (5)

**Rules:** Unknown != No. Missing evidence reduces confidence, not auto-reject unless hard blocker is evidenced.

---

## 16) Application Management

**Current:** basic list/status update.  
**Gap:** lifecycle کامل، history، human approval gate، sent evidence.

**Plan:** نگاشت وضعیت‌های legacy به lifecycle جدید، ثبت history در metadata JSON، UI timeline.

---

## 17) Email Workspace

**Current:** account config (env secret name), IMAP sync, classification, templates, drafts, preview, explicit-approval send path.  
**Gap:** live test واقعی با حساب، OAuth2 در صورت نیاز، threading/linking UI بهتر.

**Safety rules:**
- No send without explicit human confirmation.
- No real send during automated execution.
- No credentials stored in DB.

---

## 18) Follow-up Management

**Current:** create/list/complete basic.  
**Gap:** suggested follow-ups from events, overdue dashboard, linkage to opportunity/contact.

---

## 19) Visa and Education Tracking

**Current:** legacy visa tracker and education bank (file/JSON) با UI.  
**Gap:** DB integration، per-applicant case model usage، evidence/docs linkage.

---

## 20) Automation Engine

**Current:** PLANNED (manual runs only).  
**Target:** local scheduler/runner برای کارهای امن.

**Allowed automated tasks:** crawl/ingest, validation, dedupe, matching refresh, follow-up reminders, report generation, health checks.  
**Forbidden automated tasks:** send email, submit application, final approve/reject without human record.

**MVP implementation:** manual "Run now" actions + persisted run log + guardrails; cron hook documented.

---

## 21) UI/UX Requirements

- RTL/Farsi-first, readable, consistent navigation.
- همه صفحات وضعیت داده را نشان دهند (DB/legacy/manual).
- Empty/error states واضح.
- Human actions (approve/reject/send) با تأیید صریح.
- Detail pages: opportunity/applicant/application.

---

## 22) Security Requirements

- Secrets only in env/secret store, not DB/log/UI.
- `.env` ignored; `.env.example` sanitized.
- Localhost bind by default.
- Input validation and output escaping in HTML.
- CSRF/auth hardening for state-changing routes (MVP: local token/session plan; current gap documented).
- No destructive actions without confirmation.

---

## 23) Data Quality Requirements

- Canonical URL normalization.
- Dedupe by identity key.
- Provenance per record.
- Stale data detection.
- Conflict detection (same opportunity different fields).
- Never silently overwrite conflicting evidence.

---

## 24) Backup and Recovery

- DB backup before migrations/risky operations.
- Timestamped backup files in `data/backups/`.
- Restore test procedure documented and periodically executed.
- Keep legacy files untouched.

---

## 25) Deployment Requirements

- Windows local run (`python web_ui.py` / scripts).
- env config via `.env`.
- dependencies pinned in requirements files.
- DB migration before run.
- health check command/script.

---

## 26) Testing and Acceptance Criteria

### Minimum automated
- Pytest for validation rules.
- Pytest for matching rules.
- Pytest for status transitions/guards.
- Import/smoke tests for DB services.

### Manual acceptance
- Opportunity validation on 3-5 real independent job pages + 1 portal page.
- Email IMAP sync test with real account (read-only) if credentials available.
- Draft/preview test; no real send without explicit user confirmation.
- DB backup/restore smoke.

### Evidence rule
هر نتیجه با وضعیت `TESTED/LIVE TESTED/OPERATIONAL` باید evidence path/log داشته باشد.

---

## 27) Operational Workflow

1. Configure env and DB.
2. Import/sync sources and applicants.
3. Crawl/ingest opportunities.
4. Validate opportunities (auto) + human review (manual).
5. Match applicants to VERIFIED/ACTIONABLE opportunities.
6. Human selects opportunity and creates application draft.
7. Prepare draft email/docs.
8. Human approves send/submission.
9. Track responses/follow-ups.
10. Update visa/education/application outcomes.

---

## 28) Risks and Dependencies

- **Anti-bot/JS sites:** crawl ممکن است ناقص باشد.
- **Firecrawl dependency:** نیازمند API key و quota؛ نباید معیار موفقیت نهایی باشد.
- **Email provider auth:** Gmail/Outlook ممکن است OAuth2 بخواهد.
- **Monolithic UI:** ریسک regression.
- **Data drift:** legacy JSON و DB هم‌زمان.
- **Legal/visa rules:** باید از منابع رسمی/به‌روز تأیید شوند؛ عدم قطعیت = Unknown.

---

## 29) Final Definition of Done

پروژه «عملیاتی» محسوب می‌شود وقتی:
- Master scenario با واقعیت کد/DB هم‌خوان است. ✅ (این سند)
- Opportunity verification روی نمونه واقعی محدود تست شده و نتایج ثبت شده. ⏳
- Email workspace با حساب واقعی read-only sync تست شده؛ send فقط با تأیید انسانی. ⏳
- Matching برای چند متقاضی با خروجی explainable کار می‌کند. ⏳
- Application lifecycle + history + human gates در UI/DB قابل استفاده است. ⏳
- Automation امن با run history و pause/resume حداقلی فعال است. ⏳
- Backup/restore drill انجام شده. ⏳
- تست‌های خودکار مسیرهای حیاتی pass می‌شوند. ⏳
- هیچ راز در repo/DB/log/UI leak نشده باشد. ⏳

---

## Status Register (Initial)

| Capability | Status | Evidence |
|---|---|---|
| Master scenario document | IMPLEMENTED | `docs/MASTER_SCENARIO.md` |
| DB schema/migrations | IMPLEMENTED | `migrations/versions/*`, Alembic head `3c1a_email_workspace` |
| Opportunity validation engine + history | IMPLEMENTED / TESTED (unit) | `db/opportunity_validation.py`, `tests/test_opportunity_validation.py` (5 passed) |
| Opportunity human review/reject (UI+service) | IMPLEMENTED / NOT LIVE TESTED | `db/opportunity_validation.py:apply_human_review`, `/opportunity?id=...`, POST `/opportunities/review` |
| Opportunity detail page (sources/snapshots/history) | IMPLEMENTED / NOT LIVE TESTED | `web_ui.py` (`/opportunity`) |
| Multi-applicant matching MVP (rule-based) | IMPLEMENTED / TESTED (unit) | `db/matching.py`, `/matches`, `tests/test_matching.py` (2 passed) |
| Applicant detail page (DB-backed) | IMPLEMENTED / NOT LIVE TESTED | `web_ui.py` (`/applicant`) |
| Source governance summary page | IMPLEMENTED / NOT LIVE TESTED | `web_ui.py` (`/sources`), `db/services.list_sources_summary` |
| Email workspace code | IMPLEMENTED | `db/email_service.py`, `db/email_web.py` |
| Email live IMAP/SMTP acceptance | NOT VERIFIED / BLOCKED (no credentials) | no live account test; send remains human-confirmation only |
| Automation engine | PLANNED | no scheduler/run history |
| Backup/restore drill | NOT VERIFIED | backup files exist, no formal restore test log |
| Security hardening (auth/rbac/audit) | PARTIAL / PLANNED | localhost bind; secrets not stored in DB; no auth/RBAC/CSRF full implementation |

---

## Execution Log (this run)

- 2026-12-12: Repo/DB/code inspected. Confirmed SQLite DB and Alembic head `3c1a_email_workspace`. Confirmed existing validation/email/opportunity services.
- 2026-12-12: Master scenario created (`docs/MASTER_SCENARIO.md`).
- 2026-12-12: Implemented code increments: validation history + human review service, opportunity/applicant detail pages, source governance summary, matching MVP (rule_v1) + UI, tests added. `pytest tests/test_opportunity_validation.py tests/test_matching.py -q --tb=short -p no:capture` => 5 passed.
- Next: live email acceptance with real account (read-only sync) when credentials are provided; real opportunity evidence test on 3-5 independent URLs + 1 portal; automation run-history; application status history/audit table; backup/restore drill.
