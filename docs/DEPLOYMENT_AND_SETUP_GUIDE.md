# Deployment & Setup Guide — OpsPilot 360

This guide strictly separates **Track 1: Personal Gmail (`@gmail.com`) Prototype & Safe Testing Deployment** from **Track 2: Multi-User Production Deployment**.

---

## Track 1: Personal Gmail (`@gmail.com`) Prototype Deployment (Default)

Use this workflow when running and testing OpsPilot 360 on a personal `@gmail.com` account without a Google Workspace domain.

### Why Spreadsheet-Bound Workflow Is Used for Personal Gmail
- On personal `@gmail.com` accounts, Google Apps Script **cannot** deploy with `"Anyone within your Google Workspace domain"`.
- Even when a Web App is deployed as `"Execute as: Me"` + `"Only myself"`, Google frequently returns an empty string `""` for `Session.getActiveUser().getEmail()` on consumer Gmail accounts.
- `SecurityService` is intentionally **fail-closed**: it never trusts frontend-supplied emails/roles and never falls back to `getEffectiveUser()` inside Web App or installable trigger contexts.
- Therefore, for personal Gmail testing, operate inside the **Spreadsheet-bound workflow** (`Allo Ops` menu modals and `Employee Workspace` sheet), where Google Sheets OAuth authenticates your Google account directly.

### Step 1: Import the Google Sheets Template
1. Open [Google Drive](https://drive.google.com) under your personal `@gmail.com` account.
2. Upload [template/OpsPilot_360_Operations_Template.xlsx](../template/OpsPilot_360_Operations_Template.xlsx).
3. Open with **Google Sheets** and choose **File → Save as Google Sheets**.

### Step 2: Upload Apps Script Source Files
1. Open **Extensions → Apps Script** inside the Google Sheet.
2. Click **Project Settings (gear)** → enable **"Show 'appsscript.json' manifest file in editor"**.
3. Replace `appsscript.json` with [appsscript/appsscript.json](../appsscript/appsscript.json) (already configured with `"access": "MYSELF"` — no Google Workspace domain required).
4. Create all `14` `.gs` files (`00_Config.gs` through `13_Tests.gs`) and `3` HTML files (`UI_EmployeePortal`, `UI_ManagerConsole`, `UI_AdminConsole`) from `appsscript/`.
5. Save (`Ctrl+S`). *(Or use `clasp push` via [.clasp.json.example](../.clasp.json.example).)*

### Step 3: Authorize & Initialize Workbook (Manual Google Account Step)
1. Reload the Google Spreadsheet tab and wait ~5 seconds for the **Allo Ops** menu.
2. Click **Allo Ops → Admin & Setup → 1. Initialize / Repair Workbook (8 Sheets)**.
3. Complete Google's one-time manual OAuth consent prompt (*Advanced → Go to OpsPilot 360 (unsafe)* → Approve `spreadsheets`, `drive`, `script.send_mail`, `script.scriptapp`, `script.container.ui`, `userinfo.email`).
4. Run **Allo Ops → Admin & Setup → 2. Provision Google Drive Folders** and **3. Install / Repair Automation Triggers**.

### Step 4: Safe Personal Gmail Testing (`TEST_MODE = TRUE`)
1. Confirm `System Settings` has:
   - `TEST_MODE = TRUE`
   - `ALLOW_REAL_TEST_EMAILS = FALSE`
2. Run **Allo Ops → Admin & Setup → 6. Run Automated Test Suite (17 Scenarios)** to execute all 17 scenarios in an isolated `[TEST]` sandbox spreadsheet and inspect the generated `Test Results` sheet.
3. To test the interactive UI consoles personally inside your Google Sheet:
   - Open **Allo Ops → Open Admin Console** → in **Task Master**, assign a test task to your own `@gmail.com` address (your Spreadsheet Owner session holds verified `Admin` + `Manager` + `Employee` privileges inside the sheet modal).
   - Open **Allo Ops → Open Employee Workspace Portal** to submit completions, then open **Allo Ops → Open Manager Console** to verify/reject completions, view Pending Task Report CSV, and acknowledge issues.
4. *(Optional)* If you wish to deploy the Web App for yourself only, deploy **New deployment → Web app → Execute as: Me → Who has access: Only myself**. Note that if Google returns a blank `getActiveUser()` for your consumer session, the Web App will fail closed (`AUTH_IDENTITY_UNAVAILABLE`) and direct you back to the **Allo Ops** menu inside the Google Sheet.

---

## Track 2: Multi-User Production Deployment (Google Workspace Required)

Use this workflow when deploying OpsPilot 360 for multiple employees and managers across your organization.

### Prerequisites
- A **Google Workspace domain** (e.g., `@company.com`) so `Session.getActiveUser().getEmail()` returns verified corporate Google identities across a `"Execute as: Me"` Web App.
- A dedicated Admin/Ops service account owning the master spreadsheet (keep direct spreadsheet sharing restricted to Admins; employees operate exclusively through the Web App).

### Production Cutover Checklist
1. **Replace All Dummy `*.test.local` Emails**:
   - **`System Settings!B19:B22`** (or **Admin Console → SLA, Recurrence & Test Mode**):
     - `DEFAULT_MANAGER_EMAIL`: Primary Operations Manager email.
     - `MANAGER_EMAILS`: Comma-separated global Manager emails.
     - `LEADERSHIP_EMAILS`: Comma-separated Leadership escalation emails.
     - `ADMIN_ALERT_EMAILS`: Comma-separated Admin trigger-health alert emails.
   - **`System Settings!F5:J`** (or **Admin Console → Users & Roles**):
     - Replace `employee.a..d@opspilot360.test.local`, `manager@...`, `leadership@...`, and `admin@...` with real authorized employee/manager/admin Google Workspace accounts.
   - **`Task Master!F5:G`** (or **Admin Console → Task Master**):
     - Update `Employee Email` and `Manager Email` for `TSK-001` through `TSK-004`.
2. **Deploy Multi-User Web App**:
   - In `appsscript.json`, update `"webapp": { "executeAs": "USER_DEPLOYING", "access": "DOMAIN" }`.
   - Deploy **New deployment → Web app → Execute as: Me → Who has access: Anyone within your Google Workspace domain**.
   - Paste the Web App URL into `System Settings → WEB_APP_URL`.
3. **Enable Production Email Delivery**:
   - Confirm all 17 automated tests pass.
   - Set `TEST_MODE = FALSE` and clear `SIMULATED_NOW_ISO` in `System Settings`.
   - Confirm **Allo Ops → Admin & Setup → 5. Check Automation Health** reports `HEALTHY`.
