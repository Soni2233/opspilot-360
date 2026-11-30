/**
 * @fileoverview Spreadsheet custom menu, installable onEdit handler,
 * scheduled trigger global entrypoints, Web App router (doGet),
 * and server-verified RPC endpoints for OpsPilot 360 HTML consoles.
 */

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Allo Ops')
      .addItem('Open Employee Workspace Portal', 'openEmployeePortalModal')
      .addItem('Open Manager Console', 'openManagerConsoleModal')
      .addItem('Open Admin Console', 'openAdminConsoleModal')
      .addSeparator()
      .addSubMenu(
        SpreadsheetApp.getUi().createMenu('Admin & Setup')
          .addItem('1. Initialize / Repair Workbook (8 Sheets)', 'menuSetupWorkbook')
          .addItem('2. Provision Google Drive Folders', 'menuSetupDrive')
          .addItem('3. Install / Repair Automation Triggers', 'menuInstallTriggers')
          .addItem('4. Run SLA & Escalation Automation Now', 'menuRunAutomationNow')
          .addItem('5. Check Automation Health', 'menuHealthCheck')
          .addItem('6. Run Automated Test Suite (17 Scenarios)', 'menuRunAutomatedTests')
          .addSeparator()
          .addItem('Show Web App URL', 'menuShowWebAppUrl')
          .addItem('Add Administrator', 'menuAddAdmin')
      )
      .addToUi();
  } catch (err) {
    console.error('onOpen menu creation failed:', err);
  }
}

function scheduledAutomationTick() {
  try {
    return NotificationEscalationService.runScheduledAutomation({ systemActor: true });
  } catch (err) {
    return SecurityService.handleSafeError(err, 'scheduledAutomationTick', { email: 'SYSTEM_TRIGGER', role: CONFIG.ROLES.SYSTEM });
  }
}

function triggerHealthMonitorTick() {
  try {
    return TriggerHealthService.checkTriggerHealth({ systemActor: true });
  } catch (err) {
    return SecurityService.handleSafeError(err, 'triggerHealthMonitorTick', { email: 'SYSTEM_MONITOR', role: CONFIG.ROLES.SYSTEM });
  }
}

/**
 * Installable onEdit trigger (runs as Owner) enabling single-location in-sheet
 * task completion from Employee Workspace!B6:I6 when checkbox H6 is ticked.
 */
function handleInstallableEdit(e) {
  if (!e || !e.range) {
    return;
  }
  const sheet = e.range.getSheet();
  const sheetName = sheet.getName();
  const ss = sheet.getParent();

  if (sheetName === CONFIG.SHEETS.EMPLOYEE_WORKSPACE && e.range.getA1Notation() === 'H6') {
    const val = e.range.getValue();
    if (val !== true && String(val).toUpperCase() !== 'TRUE') {
      return;
    }

    e.range.setValue(false);

    try {
      const taskId = String(sheet.getRange('B6').getValue() || '').trim();
      const cycleId = String(sheet.getRange('D6').getValue() || '').trim();
      const ticketId = String(sheet.getRange('E6').getValue() || '').trim();
      const whatsappShared = sheet.getRange('F6').getValue() === true || String(sheet.getRange('F6').getValue()).toUpperCase() === 'TRUE';
      const proofRef = String(sheet.getRange('G6').getValue() || '').trim();
      const remarks = String(sheet.getRange('I6').getValue() || '').trim();

      const res = CompletionService.submitCompletion(
        {
          taskId: taskId,
          cycleId: cycleId,
          ticketId: ticketId,
          whatsappShared: whatsappShared,
          proofRef: proofRef,
          remarks: remarks,
          channel: 'SHEET_STAGING'
        },
        { triggerEvent: e, spreadsheet: ss }
      );

      sheet.getRange('E6').setValue('');
      sheet.getRange('F6').setValue(false);
      sheet.getRange('G6').setValue('');
      sheet.getRange('I6').setValue('');
      sheet.getRange('B7').setValue(
        'SUCCESS: Completed ' + res.closedCycleId + ' (' + res.timeliness + '). Next cycle ' +
        res.nextCycleId + ' due ' + res.nextDueDisplay + '.'
      ).setFontColor(CONFIG.COLORS.GREEN_FG);
      ss.toast('Task completed! Next cycle: ' + res.nextCycleId, 'OpsPilot 360', 5);
    } catch (err) {
      const safe = SecurityService.handleSafeError(err, 'EmployeeWorkspaceSubmit', null, ss);
      sheet.getRange('B7').setValue('ERROR: ' + safe.message).setFontColor(CONFIG.COLORS.RED_FG);
      ss.toast(safe.message, 'OpsPilot 360 Validation', 6);
    }
    return;
  }

  if (sheetName === CONFIG.SHEETS.TASK_MASTER || sheetName === CONFIG.SHEETS.SYSTEM_SETTINGS) {
    try {
      const actorEmail = e.user ? SecurityService.normalizeEmail(e.user.getEmail()) : 'DIRECT_EDITOR';
      AuditService.log({
        actorEmail: actorEmail || 'DIRECT_EDITOR',
        actorRole: 'Admin',
        actionType: 'MANUAL_SHEET_EDIT',
        targetEntity: sheetName + '!' + e.range.getA1Notation(),
        outcome: 'SUCCESS',
        details: 'Direct cell edit on protected configuration/master sheet'
      }, ss);
    } catch (auditErr) {
      console.error('[OpsPilot360][MANUAL_SHEET_EDIT] Unexpected audit failure:', auditErr && auditErr.message ? auditErr.message : auditErr);
    }
  }
}

/**
 * Web App router. Verifies Google identity and RBAC server-side before serving UI.
 */
function doGet(e) {
  const requestedView = String(e && e.parameter && e.parameter.view ? e.parameter.view : '').toLowerCase();
  const ss = SettingsService.resolveSpreadsheet();

  try {
    const actor = SecurityService.getVerifiedActor({ isWebApp: true, spreadsheet: ss });
    let view = requestedView;
    if (!view) {
      view = actor.roles.admin ? 'admin' : (actor.roles.manager ? 'manager' : 'employee');
    }

    if (view === 'admin') {
      SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Access Admin Web Console', ss);
      return renderHtml('UI_AdminConsole', 'OpsPilot 360 — Admin Control Center');
    }
    if (view === 'manager') {
      SecurityService.requireRole(actor, [CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'Access Manager Web Console', ss);
      return renderHtml('UI_ManagerConsole', 'OpsPilot 360 — Manager Console');
    }
    return renderHtml('UI_EmployeePortal', 'OpsPilot 360 — Employee Workspace');
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'doGet:' + (requestedView || 'auto'), null, ss);
    const html = '<div style="font-family:Segoe UI,Arial,sans-serif;max-width:600px;margin:48px auto;padding:24px;border:1px solid #FECACA;background:#FEF2F2;border-radius:8px;color:#991B1B;">' +
      '<h2 style="margin-top:0;">OpsPilot 360 — Web App Access Restricted (Fail Closed)</h2>' +
      '<p>' + SecurityService.escapeHtml(safe.message) + '</p>' +
      '<p style="font-size:13px;color:#334155;"><strong>Using a personal @gmail.com account?</strong> Open the Google Sheet directly and use the <strong>Allo Ops</strong> menu (Employee Workspace Portal, Manager Console, Admin Console) for secure Spreadsheet-bound operation.</p>' +
      '<p style="font-size:12px;color:#64748B;">Error Code: ' + SecurityService.escapeHtml(safe.code) + ' | Ref: ' + SecurityService.escapeHtml(safe.refId || '-') + '</p>' +
      '</div>';
    return HtmlService.createHtmlOutput(html).setTitle('OpsPilot 360 — Access Restricted');
  }
}

function renderHtml(templateName, title) {
  return HtmlService.createHtmlOutputFromFile(templateName)
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function openEmployeePortalModal() {
  const ctx = buildServerRpcContext();
  try {
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.EMPLOYEE, CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'Open Employee Portal', ctx.spreadsheet);
    const html = HtmlService.createHtmlOutputFromFile('UI_EmployeePortal').setWidth(1000).setHeight(700);
    SpreadsheetApp.getUi().showModalDialog(html, 'OpsPilot 360 — Employee Workspace Portal');
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'openEmployeePortalModal', null, ctx.spreadsheet);
    SpreadsheetApp.getUi().alert('Access Denied', safe.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function openManagerConsoleModal() {
  const ctx = buildServerRpcContext();
  try {
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'Open Manager Console', ctx.spreadsheet);
    const html = HtmlService.createHtmlOutputFromFile('UI_ManagerConsole').setWidth(1080).setHeight(720);
    SpreadsheetApp.getUi().showModalDialog(html, 'OpsPilot 360 — Manager Operations Console');
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'openManagerConsoleModal', null, ctx.spreadsheet);
    SpreadsheetApp.getUi().alert('Access Denied', safe.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function openAdminConsoleModal() {
  const ctx = buildServerRpcContext();
  try {
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Open Admin Console', ctx.spreadsheet);
    const html = HtmlService.createHtmlOutputFromFile('UI_AdminConsole').setWidth(1080).setHeight(720);
    SpreadsheetApp.getUi().showModalDialog(html, 'OpsPilot 360 — Admin Control Center');
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'openAdminConsoleModal', null, ctx.spreadsheet);
    SpreadsheetApp.getUi().alert('Access Denied', safe.message, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function menuSetupWorkbook() {
  const ui = SpreadsheetApp.getUi();
  try {
    const res = SheetSetupService.setupWorkbook();
    ui.alert('Workbook Setup Complete', res.message, ui.ButtonSet.OK);
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuSetupWorkbook');
    ui.alert('Setup Error', safe.message, ui.ButtonSet.OK);
  }
}

function menuSetupDrive() {
  const ui = SpreadsheetApp.getUi();
  try {
    const res = DriveService.ensureDriveFolders(null, { actorContext: { allowEffectiveFallback: true } });
    ui.alert('Drive Folders Ready', 'Root Folder ID: ' + res.rootFolderId + '\nURL: ' + res.rootUrl, ui.ButtonSet.OK);
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuSetupDrive');
    ui.alert('Drive Setup Error', safe.message, ui.ButtonSet.OK);
  }
}

function menuInstallTriggers() {
  const ui = SpreadsheetApp.getUi();
  try {
    const res = TriggerHealthService.installAutomationTriggers({ allowEffectiveFallback: true });
    ui.alert('Triggers Configured', res.triggersInstalled.length ? res.triggersInstalled.join('\n') : 'All 3 required triggers are already active.', ui.ButtonSet.OK);
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuInstallTriggers');
    ui.alert('Trigger Error', safe.message, ui.ButtonSet.OK);
  }
}

function menuRunAutomationNow() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ctx = buildServerRpcContext();
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Run SLA & Escalation Automation', ctx.spreadsheet);
    const res = NotificationEscalationService.runScheduledAutomation({ actorContext: ctx, spreadsheet: ctx.spreadsheet });
    ui.alert(
      'Automation Run Complete',
      'Evaluated: ' + res.tasksChecked + ' tasks\nRepaired Cycles: ' + res.cyclesRepaired +
      '\nOverdue: ' + res.overdueDetected + '\n1st Alerts: ' + res.firstAlertsSent +
      '\n24h Follow-Ups: ' + res.followUpsSent + '\nLeadership Escalations: ' + res.leadershipEscalationsSent +
      '\nTest Mode: ' + res.testMode,
      ui.ButtonSet.OK
    );
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuRunAutomationNow');
    ui.alert('Automation Error', safe.message, ui.ButtonSet.OK);
  }
}

function menuHealthCheck() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ctx = buildServerRpcContext();
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Check Automation Health', ctx.spreadsheet);
    const h = TriggerHealthService.getTriggerStatus(ctx.spreadsheet);
    ui.alert(
      'Automation Health Status: ' + h.status,
      'Healthy: ' + h.healthy + '\nLast Run (IST): ' + h.lastRunIst +
      '\nGap Hours: ' + (h.gapHours !== null ? h.gapHours : 'N/A') +
      '\nActive Triggers: ' + h.installedHandlers.length +
      '\nMailApp Remaining Quota: ' + (h.remainingMailQuota !== null ? h.remainingMailQuota : 'N/A'),
      ui.ButtonSet.OK
    );
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuHealthCheck');
    ui.alert('Health Check Error', safe.message, ui.ButtonSet.OK);
  }
}

function menuRunAutomatedTests() {
  const ui = SpreadsheetApp.getUi();
  try {
    const report = TestSuite.runAllTests({ sendRealTestEmails: false, cleanupAfter: true, writeSheetReport: true });
    const lines = report.results.map(function (r) {
      return (r.passed ? '[PASS] ' : '[FAIL] ') + r.scenario + ': ' + r.actual;
    });
    ui.alert(
      'OpsPilot 360 Test Suite: ' + report.passedCount + '/' + report.totalCount + ' Passed',
      lines.slice(0, 12).join('\n') + '\n\nFull details written to "Test Results" sheet.',
      ui.ButtonSet.OK
    );
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuRunAutomatedTests');
    ui.alert('Test Suite Error', safe.message, ui.ButtonSet.OK);
  }
}

function menuShowWebAppUrl() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ctx = buildServerRpcContext();
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Show Web App URL', ctx.spreadsheet);
    const url = ScriptApp.getService().getUrl() || SettingsService.getSetting('WEB_APP_URL', ctx.spreadsheet);
    ui.alert(
      'OpsPilot 360 Web App URL',
      url || 'Not deployed yet.\n\nPersonal Gmail prototype: Use the Allo Ops menu inside this Google Sheet (recommended), or deploy Web App with Execute as: Me and Who has access: Only myself.\n\nGoogle Workspace production: Deploy with Execute as: Me and Who has access: Anyone within your domain.',
      ui.ButtonSet.OK
    );
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuShowWebAppUrl');
    ui.alert('Error', safe.message, ui.ButtonSet.OK);
  }
}

function menuAddAdmin() {
  const ui = SpreadsheetApp.getUi();
  try {
    const ctx = buildServerRpcContext();
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Add Administrator', ctx.spreadsheet);
    const resp = ui.prompt('Add Administrator', 'Enter verified Google account email:', ui.ButtonSet.OK_CANCEL);
    if (resp.getSelectedButton() !== ui.Button.OK) return;
    const email = SecurityService.normalizeEmail(resp.getResponseText());
    if (!SecurityService.isValidEmail(email)) {
      throw SecurityService.createPublicError('INVALID_EMAIL', 'Please enter a valid email address.');
    }
    const props = PropertiesService.getScriptProperties();
    const list = SecurityService.getPropertyAdminEmails();
    if (list.indexOf(email) === -1) {
      list.push(email);
      props.setProperty(CONFIG.PROP_KEYS.ADMIN_EMAILS, list.join(','));
    }
    SettingsService.upsertUser({ email: email, name: email.split('@')[0], role: CONFIG.ROLES.ADMIN, active: true }, ctx);
    ui.alert('Administrator Added', email + ' granted Admin access.', ui.ButtonSet.OK);
  } catch (err) {
    const safe = SecurityService.handleSafeError(err, 'menuAddAdmin');
    ui.alert('Error', safe.message, ui.ButtonSet.OK);
  }
}

/**
 * Server-side context probe: NEVER trusts any flag supplied by the browser.
 */
function buildServerRpcContext() {
  let inContainerUi = false;
  try {
    SpreadsheetApp.getUi();
    inContainerUi = true;
  } catch (err) {
    inContainerUi = false;
  }
  return {
    isWebApp: !inContainerUi,
    allowEffectiveFallback: inContainerUi,
    spreadsheet: SettingsService.resolveSpreadsheet()
  };
}

function getNavigationUrls(actor, ss, ctx) {
  if (!ctx || ctx.isWebApp !== true) {
    return {};
  }
  let baseUrl = '';
  try {
    baseUrl = ScriptApp.getService().getUrl() || '';
  } catch (ignore) {}
  if (!baseUrl) {
    baseUrl = SettingsService.getSetting('WEB_APP_URL', ss);
  }
  if (!baseUrl) return {};
  const nav = { employee: baseUrl + '?view=employee' };
  if (actor.roles.manager) nav.manager = baseUrl + '?view=manager';
  if (actor.roles.admin) nav.admin = baseUrl + '?view=admin';
  return nav;
}

/* ============================================================================
 * SERVER RPC API FOR HTML CONSOLES (google.script.run)
 * ========================================================================== */

/**
 * Recursively converts Date instances (and strips non-JSON types) because
 * Apps Script google.script.run silently returns null to withSuccessHandler
 * whenever any nested property in the payload is a native Date object.
 */
function serializeForClientRpc(val) {
  if (val === null || val === undefined) {
    return val;
  }
  if (val instanceof Date) {
    return isNaN(val.getTime()) ? '' : DateRecurrenceEngine.formatIstTimestamp(val);
  }
  if (Array.isArray(val)) {
    return val.map(serializeForClientRpc);
  }
  if (typeof val === 'object') {
    const out = {};
    Object.keys(val).forEach(function (k) {
      out[k] = serializeForClientRpc(val[k]);
    });
    return out;
  }
  if (typeof val === 'function' || typeof val === 'symbol') {
    return undefined;
  }
  return val;
}

function api_getEmployeePortalData() {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.EMPLOYEE, CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'Load Employee Portal', ctx.spreadsheet);
    const tasks = TaskService.listTasksForActor(ctx);
    const completions = CompletionService.listCompletionsForActor(50, ctx);
    return serializeForClientRpc({
      ok: true,
      actor: { name: actor.name, email: actor.email, role: actor.role, roles: actor.roles },
      navUrls: getNavigationUrls(actor, ctx.spreadsheet, ctx),
      isTestMode: SettingsService.isTestMode(ctx.spreadsheet),
      effectiveNow: DateRecurrenceEngine.formatIstDisplay(SettingsService.getEffectiveNow(ctx.spreadsheet)),
      tasks: tasks,
      completions: completions
    });
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_getEmployeePortalData', actor, ctx.spreadsheet);
  }
}

function api_submitEmployeeCompletion(payload) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    const cleanPayload = Object.assign({}, payload || {}, {
      channel: ctx.isWebApp ? 'WEB_APP' : 'SIDEBAR_MODAL'
    });
    return serializeForClientRpc(CompletionService.submitCompletion(cleanPayload, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_submitEmployeeCompletion', actor, ctx.spreadsheet);
  }
}

function api_getManagerConsoleData() {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    const summary = ManagerService.getManagerDashboardSummary(ctx);
    return serializeForClientRpc(Object.assign(summary, {
      actor: { name: actor.name, email: actor.email, role: actor.role, roles: actor.roles },
      navUrls: getNavigationUrls(actor, ctx.spreadsheet, ctx)
    }));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_getManagerConsoleData', actor, ctx.spreadsheet);
  }
}

function api_acknowledgeIssue(payload) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(ManagerService.acknowledgeIssue(payload, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_acknowledgeIssue', actor, ctx.spreadsheet);
  }
}

function api_verifyCompletion(payload) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(ManagerService.verifyCompletion(payload, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_verifyCompletion', actor, ctx.spreadsheet);
  }
}

function api_getPendingTaskReport(filters) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(ManagerService.getPendingTaskReport(filters, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_getPendingTaskReport', actor, ctx.spreadsheet);
  }
}

function api_getAdminConsoleData() {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Load Admin Console', ctx.spreadsheet);
    return serializeForClientRpc({
      ok: true,
      actor: { name: actor.name, email: actor.email, role: actor.role, roles: actor.roles },
      navUrls: getNavigationUrls(actor, ctx.spreadsheet, ctx),
      tasks: TaskService.listAllTasks(ctx.spreadsheet),
      users: SettingsService.listUsers(ctx.spreadsheet),
      settings: SettingsService.getAllSettings(ctx.spreadsheet),
      triggerStatus: TriggerHealthService.getTriggerStatus(ctx.spreadsheet),
      auditEntries: AuditService.getRecentEntries(60, ctx.spreadsheet)
    });
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_getAdminConsoleData', actor, ctx.spreadsheet);
  }
}

function api_saveTask(payload) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(TaskService.saveTask(payload, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_saveTask', actor, ctx.spreadsheet);
  }
}

function api_toggleTaskActive(taskId, activeFlag) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(TaskService.setTaskActive(taskId, activeFlag, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_toggleTaskActive', actor, ctx.spreadsheet);
  }
}

function api_updateSettings(updates) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(SettingsService.updateSettingsBatch(updates, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_updateSettings', actor, ctx.spreadsheet);
  }
}

function api_upsertUser(userInput) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(SettingsService.upsertUser(userInput, ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_upsertUser', actor, ctx.spreadsheet);
  }
}

function api_runAutomationNow() {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Run Manual Automation', ctx.spreadsheet);
    return serializeForClientRpc(NotificationEscalationService.runScheduledAutomation({ actorContext: ctx, spreadsheet: ctx.spreadsheet }));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_runAutomationNow', actor, ctx.spreadsheet);
  }
}

function api_installTriggers() {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    return serializeForClientRpc(TriggerHealthService.installAutomationTriggers(ctx));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_installTriggers', actor, ctx.spreadsheet);
  }
}

function api_checkHealth() {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Check Trigger Health', ctx.spreadsheet);
    return serializeForClientRpc(TriggerHealthService.getTriggerStatus(ctx.spreadsheet));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_checkHealth', actor, ctx.spreadsheet);
  }
}

function api_provisionDrive() {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Provision Drive Workspace', ctx.spreadsheet);
    return serializeForClientRpc(DriveService.ensureDriveFolders(ctx.spreadsheet, { actorContext: ctx }));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_provisionDrive', actor, ctx.spreadsheet);
  }
}

function api_runTestSuite(options) {
  const ctx = buildServerRpcContext();
  let actor = null;
  try {
    actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Run Automated Test Suite', ctx.spreadsheet);
    return serializeForClientRpc(TestSuite.runAllTests(Object.assign({ cleanupAfter: true, writeSheetReport: false }, options || {})));
  } catch (err) {
    return SecurityService.handleSafeError(err, 'api_runTestSuite', actor, ctx.spreadsheet);
  }
}
