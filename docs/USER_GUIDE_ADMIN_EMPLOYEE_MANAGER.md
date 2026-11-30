# OpsPilot 360 — User Guide (Admin, Employee & Manager)

---

## Part 1: Employee Guide

### Viewing Assigned Tasks, Priority & Due Dates
1. **Personal Gmail Prototype**: Inside the Google Sheet, click **Allo Ops → Open Employee Workspace Portal** (or use the `Employee Workspace` sheet tab). *(In Google Workspace Production, employees open the deployed Web App URL `?view=employee`.)*
2. Check **1. My Assigned Tasks**:
   - **Priority**: `High` (red), `Medium` (yellow), `Low` (blue).
   - **Status**: `Pending` (yellow) or `Overdue` (red — also highlighted in the top red alert banner).
   - If a Manager previously **Rejected** a completion, a red banner alerts you to check your history remarks and submit valid proof.

### Completing Daily Operations Update (`TSK-001`)
1. Share your daily update in your team WhatsApp group first.
2. Click **Complete** next to **Daily Operations Update**.
3. Leave Ticket ID blank (**not required**).
4. Tick **"I confirm the Daily Operations Update has been shared on WhatsApp"**.
5. Enter your **Completion Proof / WhatsApp Update Reference** (required — e.g., WhatsApp message timestamp, summary, or link, minimum 3 chars) or upload a screenshot proof (`.png`, `.jpg`, `.pdf` <= 5 MB).
6. Optionally add **Completion Remarks** and click **Submit Completion**.

### Completing Portal Tasks (`Portal Task A`, `B`, or `C`)
1. Click **Complete** next to your task.
2. Enter the **Ticket ID** (`3–63` characters: letters, digits, `-`, `_`, `.`, `/`, `#`).
3. Enter **Completion Proof / Update Reference** (and optionally upload a Drive attachment).
4. Optionally add **Completion Remarks** and click **Submit Completion**.
5. Do not submit twice — each cycle closes immediately and generates the next recurring cycle automatically.

### In-Sheet Single Submission Alternative (`Employee Workspace` Tab)
If enabled by your Admin, select Task ID in `B6`, enter Ticket ID in `E6` (portal tasks) OR tick WhatsApp in `F6` (daily task), enter Proof/Update Ref in `G6`, optional Remarks in `I6`, and tick `H6` (`SUBMIT`).

---

## Part 2: Manager Guide

Inside the Google Sheet, click **Allo Ops → Open Manager Console** (or `<WEB_APP_URL>?view=manager` in Google Workspace Production):

1. **Overview & All Tasks**:
   - Review the 8 live KPIs (`Assigned`, `Completed`, `Pending`, `Overdue`, `Verify Queue`, `Pending Ack`, `Acknowledged`, `Leadership Esc`) and Employee-Wise Performance breakdown.
   - Filter **All Employee Tasks** by Status (`Pending`, `Overdue`, `Inactive`, `All`) and by Employee.
2. **Verify Completions (Approve or Reject)**:
   - Open the **Verify Completions** tab (check **Pending Verification Only**).
   - Inspect submitted `Ticket ID`, `WhatsApp Shared`, `Proof / Update Ref`, `Employee Remarks`, and `Drive File URL`.
   - Click **Verify / Reject**, choose `Verified (Approve)` or `Rejected (Rework Required)`, enter **Manager Verification Remarks**, and click **Save Verification**.
   - Rejecting a completion automatically creates a high-priority `Completion Rejected` entry in `Escalation Log` and notifies the employee banner.
3. **Issues & Escalation History (Manager Acknowledgement)**:
   - Open **Issues & Escalation History** to track SLA violations, delivery mode (`MOCK_TEST_LOGGED` in test mode or `SENT` in production), and escalation timestamps.
   - Click **Acknowledge**, enter **Manager Comments** and **Action Taken**, and confirm. Your verified Google email and IST timestamp are permanently logged.
4. **Employee Pending Task Report**:
   - Open the **Pending Task Report** tab, filter by Employee, Status (`Pending`, `Overdue`, `Pending & Overdue`), and Priority (`High`, `Medium`, `Low`), click **Generate Report**, and optionally click **Download CSV**.

---

## Part 3: Admin Guide

Inside the Google Sheet, click **Allo Ops → Open Admin Console** (or `<WEB_APP_URL>?view=admin` in Google Workspace Production):

1. **Task Master**: Add new recurring tasks, edit frequencies (`DAILY_WORKING_DAY` or `EVERY_N_DAYS`), adjust `Priority`, reassign `Employee Email` / `Manager Email`, or click **Deactivate / Activate**.
2. **Users & Roles**: Register authorized employees, managers, and admins (`Admin`, `Manager`, `Employee`) and replace `*.test.local` dummy emails before production.
3. **SLA, Recurrence & Test Mode**: Configure `WORKING_DAYS` (`1,2,3,4,5`), `HOLIDAY_DATES`, `MGR_FIRST_ALERT_HOURS`, `MGR_FOLLOWUP_HOURS`, `MGR_ACK_ESCALATION_HOURS`, `LEADERSHIP_ESCALATION_HOURS`, `TEST_MODE`, `ALLOW_REAL_TEST_EMAILS`, `SIMULATED_NOW_ISO`, and email recipients.
4. **Automation, Tests & Audit**: Run SLA automation manually, install/repair triggers, check Trigger & `MailApp` quota health, provision Google Drive folders, run the automated test suite, and audit security logs.
