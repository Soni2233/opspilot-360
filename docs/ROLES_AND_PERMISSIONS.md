# Roles & Permissions Configuration — OpsPilot 360

## 1. Server-Enforced RBAC Matrix

| Feature / Endpoint | Employee | Manager | Admin |
|---|---|---|---|
| View own assigned tasks, priority & due dates | Yes | Yes | Yes |
| Submit completion for own assigned tasks | Yes | Yes | Yes |
| Submit completion for another employee's task | **Denied** | Managed team only (logged) | Yes (logged) |
| View `Completion History` | Own rows | Managed team only (Global Mgrs: All) | All |
| View Managed Employee Tasks & Pending Task Report | **Denied** | Managed team only | Yes |
| Verify / Approve or Reject submitted completions | **Denied** | Managed team only | Yes |
| Acknowledge overdue issues (`Comments` + `Action Taken`) | **Denied** | Managed team only | Yes |
| Manage Task Master, Role Directory & `System Settings` | **Denied** | **Denied** | Yes |
| Install Triggers, Run Health Check & Run Automated Tests | **Denied** | **Denied** | Yes |

---

## 2. How Identity Verification Works by Deployment Track

| Context | Identity Source | Fail-Closed Behavior | Notes |
|---|---|---|---|
| **Spreadsheet-Bound Menu / Modal (Personal Gmail & Workspace)** | `Session.getActiveUser()` → container `Session.getEffectiveUser()` | Rejects if both are empty (`AUTH_IDENTITY_UNAVAILABLE`). | Runs as the signed-in user who opened the spreadsheet and granted OAuth consent. Non-owner collaborators retain their registered role in `System Settings!F5:J` (never elevated to Owner). |
| **Installable `onEdit` Trigger (`Employee Workspace!H6`)** | `e.user.getEmail()` → `Session.getActiveUser()` | Rejects if empty (`AUTH_IDENTITY_UNAVAILABLE`); **never** falls back to `getEffectiveUser()`. | Executes under Owner sheet permissions so valid domain editors can submit via `B6:I6 -> H6` without direct access to `Completion History`. On personal `@gmail.com`, `e.user` may be blank for non-owners (fails closed safely). |
| **Web App (`doGet`, `Execute as: Me`)** | `Session.getActiveUser().getEmail()` ONLY | Rejects immediately if empty (`AUTH_IDENTITY_UNAVAILABLE`); **never** falls back to `getEffectiveUser()`. | Supported for multi-user SSO only in Google Workspace (`Access: DOMAIN`). On personal `@gmail.com`, `"access": "MYSELF"` is used in `appsscript.json` and fails closed if `getActiveUser()` is blank. |

---

## 3. Google Sheets Sharing & Protection Strategy

1. **Personal Gmail Prototype Sharing**:
   - Keep the spreadsheet private to your personal `@gmail.com` Owner account while evaluating.
   - If sharing the spreadsheet with another `@gmail.com` collaborator as Editor for prototype testing, ensure `SheetSetupService.setupWorkbook()` has run so `Dashboard`, `Task Master`, `Completion History`, `Manager Dashboard`, `Escalation Log`, `System Settings`, and `Audit Log` remain protected (`Owner Only`) and only `Employee Workspace!B3, B6, E6:I6` are unprotected.
   - Note: Google Sheets blocks non-owner collaborators from writing directly to protected sheets inside container modals (`PROTECTED_RANGE_WRITE_BLOCKED`), which is why multi-user write isolation in production requires Google Workspace Web App deployment.
2. **Multi-User Production Sharing (Google Workspace)**:
   - Spreadsheet owned by dedicated Ops/Admin account; keep spreadsheet private (or Viewer-only for read-only dashboard access).
   - Employees and Managers operate exclusively through the deployed Workspace Web App URL.
