# PROJECT_STATUS.md — Get INVOLVED! ม.1 (TWP nex)

- **Entity_ID:** `ENT-TWP`
- **Profile:** Profile A — Zero-Build Vanilla HTML5/ES6+ + Tailwind CDN + SheetJS + Google Apps Script
- **Current Version:** `v2.1.0 (2026-12-20)`
- **Lifecycle Stage:** `Production`
- **GAS Web App URL:** `https://script.google.com/macros/s/AKfycbyma9twsGEiCaBO2AhwGQ8uGPpXNTxba4O3ivKhKRJ67GNJReZyW9VYKrWaVVKA7io8EQ/exec`

## [DONE]
- **v2.1.0 (2026-12-20)** — Full Rules Dev (Master Standard v2.2.3) Upgrade & **TWP nex** Rebranding:
  - Replaced logo with trimmed transparent **TWP nex** PNG (`640x208`, aspect `3.077:1`) across Header, Footer, Favicon, and proportional E-Certificate Canvas (`drawLogo` / `drawSealLogo`).
  - Removed hardcoded 53-student PII (`INITIAL_STUDENTS_LIST`) from client HTML/JS and `Code.gs` (`[PDPA-DATA-GUARD]`).
  - Added visible **PDPA Privacy Notice Badge + Modal** & anti-phishing disclaimer on Login & Footer (`[PDPA-UI-MINIMIZE]`).
  - Removed hardcoded client `teacherPin = '1234'` and migrated authentication to server-side GAS `PropertiesService` + `CacheService` brute-force lockout (5 tries / 300s) + `resetAuthLockout()` (`[PASSCODE-SERVER-ONLY]`).
  - Upgraded `Code.gs` with `LockService.getScriptLock()`, `requestId` idempotency, Batch I/O, Soft-Delete columns (`is_deleted`, `deleted_at`, `deleted_by`), `pingHealth`, `lookupStudentByEmail`, and clean Spreadsheet-only OAuth scope.
  - Extracted SSOT modules: `assets/config.js`, `assets/units-data.js`, `assets/gas-client.js` (30s timeout, Offline Queue Sync, SemVer Soft Refresh Banner, `Esc` modal close).
  - Removed demo/mock submissions and demo certificate (`Zero Unrequested Mock Data`).
  - Added CSP meta tag, `viewport-fit=cover`, `Sarabun` + `Source Code Pro` typography, `version.json`, and `?v=2.1.0` cache-busting.

## [SCHEMA CONTRACT — DO NOT REORDER EXISTING COLUMNS]
- `Name_base`: StudentID | FullName | School | GradeClass | No | Email
- `Students_DB`: StudentID | FullName | School | GradeClass | No | Email | Password | Status | CreatedAt | is_deleted | deleted_at | deleted_by
- `Login_Logs`: Timestamp | StudentID | Email | FullName | School | GradeClass | LoginType
- `Scores_Log`: Timestamp | SubmissionID | Email | FullName | School | GradeClass | No | Unit | Score | TotalScore | Percentage | Status | StudentNote | TeacherFeedback | FeedbackDate | Answers | is_deleted | deleted_at | deleted_by
- `Certificates`: CertID | Email | FullName | School | GradeClass | UnitsCompleted | AvgPercentage | IssuedDate | DeliveryStatus
- `Teacher_Config`: ConfigKey | ConfigValue | Description

## [2-MINUTE ROLLBACK PLAYBOOK]
1. **Before deploying new `Code.gs`:** Note the current live GAS Deployment Version number in Apps Script (`Deploy > Manage deployments`).
   - Prior stable version: `v2.0.0` (Deployment v1)
   - Target release version: `v2.1.0 (2026-12-20)` (Deploy as **New Version** after pasting updated `Code.gs`)
2. **Rollback Backend (< 1 min):** Apps Script -> `Deploy > Manage deployments > Edit > Version: prior stable version > Deploy`.
3. **Rollback Frontend (< 1 min):** Restore prior `deploy_github/` commit or re-upload previous `deploy_github.zip` on GitHub Pages.

## [KNOWN ISSUES]
- Teacher PIN & `pingHealth` upgrades require pasting the new `Code.gs (v2.1.0)` into Google Sheets Apps Script and deploying a **New Version** (`Deploy > Manage deployments > Edit > New version`).

## [NEXT STEP]
- Deploy updated `Code.gs (v2.1.0)` to Google Sheets for ม.1 and verify `?action=pingHealth` returns `"appVersion": "v2.1.0"`.
- Push updated `deploy_github/` to GitHub Pages.
- Clone this Master Template (`assets/config.js` + `assets/units-data.js`) when ready for M.3–M.6.
