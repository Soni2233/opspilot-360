# Trigger & Automation Guide — OpsPilot 360

## 1. Required Triggers

| Handler Function | Trigger Type | Schedule | Responsibility |
|---|---|---|---|
| `scheduledAutomationTick` | Time-driven (`Clock`) | Every **1 hour** | Runs `TaskService.syncAndRepairCycles()`, updates overdue detections, logs/dispatches L1/L2/Missing-Ack/48h Leadership alerts, updates `TRIGGER_HEARTBEAT_LAST`. |
| `triggerHealthMonitorTick` | Time-driven (`Clock`) | Every **4 hours** | Checks `TRIGGER_HEARTBEAT_LAST` gap vs `TRIGGER_HEALTH_MAX_GAP_HOURS`, installed trigger count, and `MailApp.getRemainingDailyQuota()`; alerts Admins in production if unhealthy. |
| `handleInstallableEdit` | Installable Spreadsheet `onEdit` | On sheet edit | Processes `Employee Workspace!H6` single-location submissions under Owner permissions and logs direct `Task Master` / `System Settings` edits to `Audit Log`. |
| `onOpen` | Simple Trigger | On sheet open | Builds the **Allo Ops** custom menu. |

---

## 2. Installing & Repairing Triggers

### Recommended: Automated Installer
Run **Allo Ops → Admin & Setup → 3. Install / Repair Automation Triggers** (or click **Install / Repair Triggers** in Admin Console).
`TriggerHealthService.installAutomationTriggers()` and `uninstallAutomationTriggers()` strictly scope trigger deduplication, installation, and removal to the 3 OpsPilot-owned handlers (`scheduledAutomationTick`, `triggerHealthMonitorTick`, `handleInstallableEdit`), never deleting unrelated project triggers. `getTriggerStatus()` verifies the exact expected handler names and event types (`CLOCK` / `ON_EDIT`).

### Manual Fallback (Apps Script Editor → Triggers)
1. Click **+ Add Trigger**:
   - `scheduledAutomationTick` → `Time-driven` → `Hour timer` → `Every hour`
   - `triggerHealthMonitorTick` → `Time-driven` → `Hour timer` → `Every 4 hours`
   - `handleInstallableEdit` → `From spreadsheet` → `On edit`

---

## 3. Configurable Recurrence & SLA Timings (`System Settings`)

- `TIMEZONE`: `Asia/Kolkata` (UTC+05:30).
- `WORKING_DAYS`: Comma-separated ISO weekdays (`1`=Mon .. `7`=Sun). Default `1,2,3,4,5` (Mon–Fri); change to `1,2,3,4,5,6` for Mon–Sat.
- `HOLIDAY_DATES`: Comma-separated `yyyy-MM-dd` dates skipped by daily working-day tasks.
- `RECURRENCE_ANCHOR_MODE`: `FROM_COMPLETION` (default) or `FIXED_SCHEDULE`.
- `PENDING_GRACE_MINUTES`: `0` (marks Overdue immediately after due time).
- `MGR_FIRST_ALERT_HOURS`: `0` (first same-day manager alert on next hourly run after deadline).
- `MGR_FOLLOWUP_HOURS`: `24` (manager follow-up after 24h unresolved).
- `MGR_ACK_ESCALATION_HOURS`: `24` (leadership escalation if manager has not acknowledged 24h after 1st alert).
- `LEADERSHIP_ESCALATION_HOURS`: `48` (leadership escalation if unresolved after 48h).
