# OpsPilot 360 — Google Sheets & Apps Script Operations SLA Automation System

**OpsPilot 360** is a full-stack **Google Sheets + Google Apps Script (V8) + Gmail (`MailApp`) + Google Drive** system for recurring task scheduling, SLA monitoring, completion proof tracking, manager verification, and multi-level leadership escalation.

> **Personal Gmail (`@gmail.com`) Compatibility**: Configured out of the box for safe single-account testing via `"access": "MYSELF"` in `appsscript.json`, `TEST_MODE = TRUE` (mock email logging), and both Spreadsheet-bound (`Allo Ops` menu modals + `Employee Workspace`) and owner Web App execution modes.

---

## Live Portal Previews

### Employee Portal — Task Submission & Next-Cycle Advancement
![Employee Portal Completion](screenshots/employee-portal-completion.png)

### Manager Console — Completion Verification & Pending Task Report
![Manager Console Verification](screenshots/manager-console-verification.png)

---

## End-to-End Operational Workflow

```
Task Creation (Task Master: Priority, Frequency, Assignee, Manager)
   │
   ▼
Recurring Cycle Generation (Asia/Kolkata, Configurable Working Days & Holidays)
   │
   ├──► Employee Portal / Spreadsheet Workspace (Single Submission Process)
   │       ├── Daily Operations Update: WhatsApp confirmation + Update Reference/Proof (No Ticket ID)
   │       └── Portal Tasks A / B / C: Mandatory Ticket ID + Completion Proof / Drive Upload
   │       ▼
   │    LockService + Cycle ID + Submission Token Guard ──► Completion History + Next Cycle Exactly Once
   │       ▼
   │    Manager Console Verification (Verify / Approve OR Reject with Remarks ──► Escalation Log Rework Flag)
   │
   └──► Deadline Missed (+ Grace Period)
           ▼
        Marked Overdue + Logged Once in Escalation Log + Pending Task Report (CSV Export)
           │
           ├── Same-Day Overdue ──────────────► 1st Manager Alert (MOCK_TEST_LOGGED in TEST_MODE)
           ├── +24h Unresolved ───────────────► Manager Follow-Up Alert
           ├── +24h Missing Manager Ack ──────► Leadership Escalation (Full Issue History)
           └── +48h Unresolved ───────────────► Leadership Escalation (Full Issue & Ack History)
```

---

## Architecture & Repository Structure

| Path | Description |
|---|---|
| [`appsscript/00_Config.gs`..`13_Tests.gs`](appsscript/) | `14` modular Apps Script services (`Config`, `Security`, `Settings`, `Audit`, `DateRecurrence`, `SheetSetup`, `TaskService`, `CompletionService`, `NotificationEscalation`, `ManagerService`, `TriggerHealth`, `DriveService`, `WebAppAndMenu`, `Tests`) |
| [`appsscript/UI_EmployeePortal.html`](appsscript/UI_EmployeePortal.html) | Interactive Employee Workspace Portal (task queue, completion form, Drive proof upload, completion history) |
| [`appsscript/UI_ManagerConsole.html`](appsscript/UI_ManagerConsole.html) | Manager Operations Console (KPIs, Verify/Reject workflow, Escalation acknowledgement, Pending Task Report + CSV export) |
| [`appsscript/UI_AdminConsole.html`](appsscript/UI_AdminConsole.html) | Admin Control Center (Task Master CRUD, RBAC User Directory, SLA/Recurrence Settings, Triggers, Test Suite, Audit Log) |
| [`template/OpsPilot_360_Operations_Template.xlsx`](template/OpsPilot_360_Operations_Template.xlsx) | Reproducible 8-sheet workbook (`685` formulas, `10` data validations, `37` conditional formatting rules, sheet/range protections) |
| [`tools/build_xlsx_template.py`](tools/build_xlsx_template.py) | Zero-dependency OOXML `.xlsx` generator script |
| [`tools/verify_project.py`](tools/verify_project.py) | Static security, syntax, RPC/trigger cross-reference, and XLSX structure verifier |
| [`docs/`](docs/) | Architecture & Schema, Deployment & Setup Guide, Roles & Permissions, Security & Known Limitations, Trigger Guide, Testing & User Guides |

---

## Deployment Tracks

| Track | Audience | Operating Interface | Identity Verification |
|---|---|---|---|
| **1. Personal Gmail Prototype (Default)** | Individual owner / evaluator on `@gmail.com` | Spreadsheet-bound `Allo Ops` menu + `Only myself` Web App | Server-verified Google session; fail-closed if identity unavailable |
| **2. Multi-User Production** | Google Workspace organization (`@company.com`) | Web App (`Execute as: Me`, `Access: DOMAIN`) + locked backend sheet | Server-verified Workspace `Session.getActiveUser().getEmail()` on every request |

---

## Safe Default Configuration

- **`TEST_MODE = TRUE`** and **`ALLOW_REAL_TEST_EMAILS = FALSE`** by default (notifications log safely to `Escalation Log` without sending external emails).
- Seeded demo accounts use placeholder `*.test.local` addresses; replace with real addresses before switching `TEST_MODE` to `FALSE`.

---

## Documentation Index

- [Deployment & Setup Guide](docs/DEPLOYMENT_AND_SETUP_GUIDE.md)
- [Architecture & Database Schema](docs/ARCHITECTURE_AND_SCHEMA.md)
- [Roles & Permissions](docs/ROLES_AND_PERMISSIONS.md)
- [Security & Known Limitations](docs/SECURITY_AND_KNOWN_LIMITATIONS.md)
- [Trigger & Automation Guide](docs/TRIGGER_AND_AUTOMATION_GUIDE.md)
- [User Guide (Admin, Employee & Manager)](docs/USER_GUIDE_ADMIN_EMPLOYEE_MANAGER.md)
- [Testing Report](docs/TESTING_REPORT.md)
- [Troubleshooting Guide](docs/TROUBLESHOOTING_GUIDE.md)
