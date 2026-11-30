# Security Architecture, Known Limitations & Remaining Setup Requirements

## 1. Security Controls Implemented

1. **Fail-Closed Server-Side Identity Verification**:
   - Every RPC and `doGet()` endpoint resolves identity on the server via `SecurityService.getVerifiedActor()`.
   - Browser-supplied email addresses, roles, and execution mode flags (`isWebApp` / `allowEffectiveFallback`) are never accepted from the client; `buildServerRpcContext()` determines Web App vs. Container UI exclusively on the server via `SpreadsheetApp.getUi()`.
   - **Web App mode** (`isWebApp === true`) and **Installable `onEdit` triggers** (`ctx.triggerEvent`) **never** fall back to `Session.getEffectiveUser()`, ensuring anonymous visitors or third-party editors can never inherit Owner/Admin privileges.
   - **Spreadsheet-bound container modals/menus** fall back to `Session.getEffectiveUser()` only when `inContainerUi === true` (authenticated Google Sheets user session) and strictly map `isOwner = (ownerEmail === resolvedEmail)` so non-owner collaborators never elevate to Owner.
2. **Server-Side RBAC & Manager Data Isolation**:
   - Enforces `Admin`, `Manager`, and `Employee` roles stored in protected `System Settings!F5:J` + `ScriptProperties` (`OPSPILOT_ADMIN_EMAILS`).
   - Enforces `ManagerService.canManageTask()` across `listEscalations()`, `verifyCompletion()`, `acknowledgeIssue()`, `getPendingTaskReport()`, `getManagerDashboardSummary()`, `TaskService.listTasksForActor()`, `CompletionService.listCompletionsForActor()`, and `CompletionService.submitCompletion()`, preventing scoped managers from viewing or mutating another manager's team records.
   - Unregistered emails throw `AUTH_NOT_REGISTERED`; deactivated users throw `AUTH_USER_INACTIVE`; unauthorized actions throw `FORBIDDEN` / `FORBIDDEN_TASK_OWNER` and log `ACCESS_DENIED` to `Audit Log`.
3. **Concurrency, Duplicate Protection & Append-Only Audit Resilience**:
   - State mutations, `nextSequenceId()`, `syncAndRepairCycles()`, and `AuditService.log()` acquire `LockService.getScriptLock()` (`20s` timeout) using re-entrant `scriptLockDepth` tracking so nested server operations never deadlock.
   - `AuditService` enforces strict append-only writes and buffers failed writes in a persistent queue (`OPSPILOT_AUDIT_PENDING_QUEUE` in `ScriptProperties`) flushed automatically on the next write so audit events are never silently lost.
   - Completions verify `Cycle ID`, `Idempotency Key` (`CMP:<CycleID>`), `SubmissionToken`, and `PeriodKey` (`TaskID|yyyy-MM-dd`). Cycle progression (`syncAndRepairCycles()` / `advanceTaskToNextCycle()`) halts and throws `RECURRENCE_COLLISION_LIMIT` if the 100-retry collision guard is exhausted rather than emitting duplicate period cycles.
   - Escalations track per-cycle `Notification Keys` (`ALERT1`, `FOLLOW24`, `ESC_MGRACK24`, `ESC_UNRES48`).
4. **Input Validation, Settings Allowlist, Trigger Safety & Injection Defenses**:
   - Strict boolean parsing (`SecurityService.parseBooleanInput`) handles `'TRUE'`, `'FALSE'`, `'1'`, `'0'` safely in `setTaskActive()`, `saveTask()`, and settings.
   - `DateRecurrenceEngine.parseIsoDate()` rejects invalid dates and calendar rollovers (such as Feb 30); `TaskService.saveTask()` validates `currentDueAtIso` consistently before creating or updating tasks.
   - `SettingsService` validates against an explicit allowlist of the 28 supported `CONFIG.DEFAULT_SETTINGS` keys, blocks unknown/unsupported keys (`UNSUPPORTED_SETTING_KEY`) atomically, protects `TRIGGER_HEARTBEAT_LAST` from manual overwrites (`READONLY_SETTING`), and checks numeric bounds, calendar holidays, HTTPS URLs, and emails.
   - `TriggerHealthService` only creates, deduplicates, inspects, or deletes OpsPilot-owned handlers (`scheduledAutomationTick`, `triggerHealthMonitorTick`, `handleInstallableEdit`), leaving unrelated project triggers untouched.
   - `sanitizeForSheet()` prevents formula injection (`=`, `+`, `-`, `@`, `\t`).
   - `escapeHtml()` escapes email HTML; frontend portals create DOM text safely via `textContent`.
5. **Safe Email Defaults**:
   - `TEST_MODE = TRUE` and `ALLOW_REAL_TEST_EMAILS = FALSE` by default (`MOCK_TEST_LOGGED`).
   - Seeded directory entries and escalation defaults use safe `*.test.local` placeholder emails (no external or personal emails hardcoded).
   - `appsscript.json` uses `"access": "MYSELF"`, least-privilege mail scope (`script.send_mail` instead of full Gmail), and `https://www.googleapis.com/auth/drive` (required by Google Apps Script's `DriveApp.createFolder`/`getFolderById`).

---

## 2. Known Limitations (Honest Threat Model)

1. **Personal `@gmail.com` Web App Identity Limitation**:
   - Google Apps Script intentionally suppresses `Session.getActiveUser().getEmail()` (returns `""`) on consumer `@gmail.com` accounts when a Web App runs as `"Execute as: Me"`.
   - Because `OpsPilot 360` refuses to trust client-supplied identity or elevate `getEffectiveUser()` in Web App mode, **multi-user Web App authentication does not work on personal `@gmail.com` accounts and fails closed (`AUTH_IDENTITY_UNAVAILABLE`)**.
   - Personal Gmail users should operate via the **Spreadsheet-bound `Allo Ops` menu and sheet workflow**; multi-user Web App SSO requires a Google Workspace domain.
2. **Non-Owner Modal Write Limitation in Google Sheets**:
   - In Google Sheets container modals, `google.script.run` executes under the active collaborator's permissions. Non-owner collaborators cannot directly write to protected sheets (`Completion History`, `Task Master`, `Audit Log`) from a container modal (`PROTECTED_RANGE_WRITE_BLOCKED`), whereas the Owner can operate all modals directly.
3. **Spreadsheet Owner Authority**:
   - The Google account owning the spreadsheet can override Google Sheets protections directly inside the sheet UI.
4. **Apps Script & MailApp Quotas**:
   - Hourly triggers run within Google's approximate hourly window; `MailApp` daily limits apply (`~100/day` personal Gmail, `~1,500/day` Workspace); max script execution is `6 minutes`.
5. **Offline Verification Scope**:
   - Static syntax, security guards, `.xlsx` formulas, and negative-identity/RBAC unit paths were verified offline via `verify_project.py`. Live runtime execution inside Google's servers (real Google OAuth, `SpreadsheetApp`, `DriveApp`, `MailApp`, triggers, and personal Gmail Web App behavior) has **not** been executed in this offline environment and requires manual deployment & execution in your Google account.

---

## 3. Remaining Setup Requirements

1. Import `OpsPilot_360_Operations_Template.xlsx` into Google Sheets and upload `appsscript/` code.
2. Complete one-time manual Google OAuth consent (`Allo Ops → Admin & Setup → 1. Initialize / Repair Workbook`).
3. Run **Allo Ops → Admin & Setup → 6. Run Automated Test Suite (17 Scenarios)** on your Google account and inspect `Test Results`.
4. For multi-user production later, migrate to a Google Workspace domain, replace `*.test.local` emails with authorized staff emails, switch `appsscript.json` `webapp.access` to `DOMAIN`, deploy Web App, and set `TEST_MODE = FALSE`.
