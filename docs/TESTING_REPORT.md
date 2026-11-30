# Testing Report — OpsPilot 360 Final

## 1. Local Automated Build & Static Verification (Executed)

Commands executed directly in `OpsPilot_360_Final/` after final edits:
```powershell
python tools/build_xlsx_template.py
python tools/verify_project.py
```

Observed results:
- **Template build**: `Generated d:\new project\OpsPilot_360_Final\template\OpsPilot_360_Operations_Template.xlsx (24500 bytes) with 8 sheets.`
- **Apps Script validation**:
  - `gs_files`: `14` `.gs` files — balanced delimiters, strings, comments, regexes; `0` `TODO`/`FIXME`/`PLACEHOLDER` markers; `0` external/personal email leaks.
  - `html_files`: `3` `.html` files — balanced inline `<script>` syntax; `0` external/personal email leaks.
  - `top_functions`: `35` global functions resolved.
  - `rpc_calls_checked`: `16` `google.script.run.api_*()` calls matched exported server functions in `12_WebAppAndMenu.gs`.
  - `appsscript.json`: `timeZone = Asia/Kolkata`, `runtimeVersion = V8`, `webapp.access = MYSELF` (personal Gmail safe default), least-privilege `script.send_mail` scope verified.
  - `00_Config.gs`: `TEST_MODE = TRUE`, `ALLOW_REAL_TEST_EMAILS = FALSE` verified.
- **XLSX template validation**:
  - `sheets`: `8` required tabs in exact order (`Dashboard`, `Task Master`, `Employee Workspace`, `Completion History`, `Manager Dashboard`, `Escalation Log`, `System Settings`, `Audit Log`).
  - `formulas`: `685` Excel/Sheets formulas — balanced parentheses, valid sheet cross-references, `0` `#REF!`/`#NAME?`/`_xlfn.` tokens.
  - `validations`: `10` data validation rules verified.
  - `cf_rules`: `37` conditional formatting rules verified.
  - `sheetProtection`: Enabled across all 8 sheets (`B3, B6, E6:I6` unlocked on `Employee Workspace`).
  - `Default Tasks`: `Daily Operations Update` (High, Employee A), `Portal Task A` (High, Employee B), `Portal Task B` (Medium, Employee C), `Portal Task C` (Medium, Employee D).
- **Overall Local Status**: `STATUS: ALL CHECKS PASSED (0 errors)`.

---

## 2. Live Google Apps Script Integration Test Suite (`appsscript/13_Tests.gs`)

> **Important Honesty & Authorization Disclosure**: Live execution of `TestSuite.runAllTests()` requires a real Google account with OAuth authorization (`SpreadsheetApp.create`, `DriveApp`, `LockService`, `MailApp`, `ScriptApp`). Personal `@gmail.com` Web App authentication has **not** been tested live against Google's servers and is explicitly designed to fail closed whenever `Session.getActiveUser().getEmail()` returns blank. Because this workspace runs offline without a Google Apps Script runtime, live Google cloud execution is **Pending Manual Authorization & Execution** in your Google Apps Script project (`Allo Ops → Admin & Setup → 6. Run Automated Test Suite (17 Scenarios)`).

| # | Test Case | Expected Result | Actual Result (Current) | Status | Remaining Limitation |
|---|---|---|---|---|---|
| **1** | **Recurring Cycle Next Generation** (`TSK-002`, 7 days) | Completing `TSK-002-C0001` closes cycle, appends `Completion History`, generates `TSK-002-C0002` due `+7d 18:00 IST`, keeps 1 `Task Master` row. | Code & assertions verified statically in `13_Tests.gs`; live execution awaits Google OAuth run. | Pending Live GAS Run (Static Pass) | Requires live `SpreadsheetApp` runtime |
| **2** | **Single-Point Completion & Deduplication** | Blocks unauthorized channel (`INVALID_CHANNEL`), cross-employee attempt (`FORBIDDEN_TASK_OWNER`), closed cycle & duplicate `submissionToken`; `Employee Workspace` unlocks only `B3,B6,E6:I6`. | Code & sheet protections verified statically across `05_SheetSetup.gs`, `07_CompletionService.gs`, and `.xlsx`. | Pending Live GAS Run (Static Pass) | Requires live `Protection` API runtime |
| **3** | **Daily Task Without Ticket ID** | Rejects missing WhatsApp checkbox & missing WhatsApp update reference; completes without Ticket ID (`N/A (Daily Task)` + `remarks`); next working day skips Sat/Sun to Monday. | Code & validation assertions verified in `07_CompletionService.gs` & `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live `SpreadsheetApp` runtime |
| **4** | **Same-Day Manager Alert** | At `due + 1h` in `TEST_MODE=TRUE`, marks `Overdue`, creates 1 `Escalation Log` row, captures safe `MOCK_TEST_LOGGED` payload containing Employee, Task, Due Date, Status & Required Action. | Safe mock notification logger verified in `08_NotificationEscalation.gs` & `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Live `MailApp` send skipped by design in `TEST_MODE` |
| **5** | **Manager Action / Acknowledgement & Verification** | Denies Employee ack; Manager ack records verified email, timestamp, comments & action; Manager Verify (`Verified`) & Reject (`Rejected` + rework escalation) persist. | All RPCs (`api_acknowledgeIssue`, `api_verifyCompletion`) matched and verified in `09_ManagerService.gs` & `UI_ManagerConsole.html`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **6** | **Leadership Escalation** | `+24h` missing Manager Ack triggers `ESC_MGRACK24` on unacked `TSK-002`; `+48h` unresolved triggers `ESC_UNRES48` on acked `TSK-003` with complete issue & ack history. | Dual-path escalation logic verified in `08_NotificationEscalation.gs` & `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **7** | **SLA Timing Logic & Holidays** | Respects `HOLIDAY_DATES` skip (`2026-12-07` -> `2026-12-08`), custom `MGR_FIRST_ALERT_HOURS=3`, Admin-only settings RBAC, and `EMAIL_SENDING_ENABLED=FALSE` suppression. | Verified in `02_SettingsService.gs`, `04_DateRecurrenceEngine.gs`, and `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **8** | **Idempotency: No Duplicates After Repeated Runs** | 3 consecutive `runScheduledAutomation()` runs at identical timestamp create 0 new tasks, 0 duplicate escalations, and 0 duplicate notifications. | Lock + idempotency key checks verified in `06_TaskService.gs` & `08_NotificationEscalation.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **9** | **Extended QA (Invalid Inputs, Formula Injection, 15d/30d, Pending Report & Dashboard)** | Rejects bad/empty Task IDs, neutralizes `=` formula injection, verifies 15d/30d due dates, Manager Dashboard KPIs, and Pending Task Report CSV. | Static & `.xlsx` formulas (`685`) passed locally; GAS runtime assertions ready in `runScenario9`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **10** | **Identity & Personal Gmail Security (Fail Closed, Unregistered, Inactive, RBAC, Owner)** | WebApp & Installable Trigger fail closed on blank `getActiveUser()` (`AUTH_IDENTITY_UNAVAILABLE`); Container UI fails closed if both active & effective empty; unregistered (`AUTH_NOT_REGISTERED`), inactive (`AUTH_USER_INACTIVE`), and unauthorized roles (`FORBIDDEN`) rejected; Personal Gmail Owner resolves `Admin` (`isOwner=true`); non-owner collaborator stays `Employee` (`isOwner=false`). | All fail-closed & RBAC branches verified statically in `01_Security.gs` & `13_Tests.gs`; `appsscript.json` `"access": "MYSELF"` verified via `verify_project.py`. Live GAS test awaits OAuth run. | Pending Live GAS Run (Static Pass) | Personal Gmail Web App SSO not claimed; live GAS execution requires real Google account |
| **11** | **Manager Data Isolation & Cross-Manager RBAC** | Scoped managers see only their own managed tasks, completions, escalations, pending reports, and roster stats; cross-manager `acknowledgeIssue`, `verifyCompletion`, and `submitCompletion` fail with `FORBIDDEN`. | Isolation and cross-manager RBAC guards verified statically across `06_TaskService.gs`, `07_CompletionService.gs`, `09_ManagerService.gs`, and `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **12** | **Strict Boolean Task Handling (`TRUE`/`FALSE`/`1`/`0`)** | `setTaskActive()` and `saveTask()` parse `'TRUE'`, `'FALSE'`, `'1'`, `'0'` deterministically and reject invalid strings (`INVALID_BOOLEAN`). | `parseBooleanInput()` and callers verified statically in `01_Security.gs`, `06_TaskService.gs`, and `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **13** | **Recurring Cycle Duplicate & Collision Limit Protection** | `syncAndRepairCycles()` shifts open cycles colliding on completed periods and aborts with `RECURRENCE_COLLISION_LIMIT` after 100 retries without creating duplicate cycles. | `findNextUncollidedDueDate()` and collision limit assertions verified statically in `06_TaskService.gs` & `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **14** | **Server-Side Task Due Date Validation** | `saveTask()` validates `currentDueAtIso` consistently before creating or editing tasks, rejecting empty, null, malformed, or calendar-rollover dates (`2026-02-30`). | `isValidCalendarComponents()` & `parseValidatedDueDateInput()` verified statically across `04_DateRecurrenceEngine.gs`, `06_TaskService.gs`, and `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **15** | **Trigger Ownership Safety & Handler Verification** | Installer/uninstaller manage only OpsPilot handlers (`scheduledAutomationTick`, `triggerHealthMonitorTick`, `handleInstallableEdit`); health check checks exact handlers and preserves unrelated triggers. | `OWNED_SPECS` & mock `ScriptApp` scenario verified statically in `10_TriggerHealthService.gs` & `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **16** | **Settings Allowlist & Atomic Batch Validation** | Rejects unknown keys (`UNSUPPORTED_SETTING_KEY`), manual writes to `TRIGGER_HEARTBEAT_LAST` (`READONLY_SETTING`), invalid bounds/floats/booleans/dates/URLs atomically without partial writes. | `SUPPORTED_KEYS` & pre-validation loop verified statically in `02_SettingsService.gs` & `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
| **17** | **Sequence Concurrency & Append-Only Audit Fallback** | Locked `nextSequenceId()` emits monotonic unique IDs; nested `withScriptLock()` avoids deadlock; failed sheet appends buffer in `OPSPILOT_AUDIT_PENDING_QUEUE` and flush automatically on next write. | Re-entrant `scriptLockDepth` & fallback buffer verified statically in `01_Security.gs`, `02_SettingsService.gs`, `03_AuditService.gs`, and `13_Tests.gs`. | Pending Live GAS Run (Static Pass) | Requires live GAS execution |
