/**
 * @fileoverview One-click native Google Sheets builder & repairer for OpsPilot 360.
 * Creates/validates all 8 required sheets with schemas, default tasks, formulas,
 * dropdown validations, conditional formatting, frozen panes, filters, protections,
 * and Manager Dashboard charts.
 */

const SheetSetupService = (function () {
  function setupWorkbook(options) {
    const opts = options || {};
    const ss = opts.ss || SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      throw SecurityService.createPublicError('NO_SPREADSHEET', 'No spreadsheet found.');
    }

    let actor = { email: 'SYSTEM_SETUP', role: CONFIG.ROLES.ADMIN };
    if (!opts.isTestSandbox) {
      const ctx = Object.assign({ allowEffectiveFallback: true, spreadsheet: ss }, opts.actorContext || {});
      actor = SecurityService.getVerifiedActor(ctx);
      SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Initialize Workbook Structure', ss);
    }

    ss.setSpreadsheetTimeZone(CONFIG.DEFAULT_TIMEZONE);

    const requiredOrder = [
      CONFIG.SHEETS.DASHBOARD,
      CONFIG.SHEETS.TASK_MASTER,
      CONFIG.SHEETS.EMPLOYEE_WORKSPACE,
      CONFIG.SHEETS.COMPLETION_HISTORY,
      CONFIG.SHEETS.MANAGER_DASHBOARD,
      CONFIG.SHEETS.ESCALATION_LOG,
      CONFIG.SHEETS.SYSTEM_SETTINGS,
      CONFIG.SHEETS.AUDIT_LOG
    ];

    const created = [];
    requiredOrder.forEach(function (name, idx) {
      let sh = ss.getSheetByName(name);
      if (!sh) {
        sh = ss.insertSheet(name, idx);
        created.push(name);
      }
    });

    const defaultSheet1 = ss.getSheetByName('Sheet1');
    if (defaultSheet1 && ss.getSheets().length > requiredOrder.length) {
      try { ss.deleteSheet(defaultSheet1); } catch (ignore) {}
    }

    requiredOrder.forEach(function (name, idx) {
      const sh = ss.getSheetByName(name);
      if (sh) {
        ss.setActiveSheet(sh);
        ss.moveActiveSheet(idx + 1);
      }
    });

    setupSystemSettingsSheet(ss, actor);
    setupTaskMasterSheet(ss, actor);
    setupCompletionHistorySheet(ss);
    setupEscalationLogSheet(ss);
    setupAuditLogSheet(ss);
    setupEmployeeWorkspaceSheet(ss);
    setupManagerDashboardSheet(ss, opts.skipCharts === true);
    setupDashboardSheet(ss);

    if (!opts.skipProtections) {
      applyWorkbookProtections(ss);
    }

    if (!opts.isTestSandbox) {
      const props = PropertiesService.getScriptProperties();
      props.setProperty(CONFIG.PROP_KEYS.SYSTEM_INITIALIZED, 'TRUE');
      props.setProperty('OPSPILOT_SHEET_ID', ss.getId());
      if (actor && SecurityService.isValidEmail(actor.email)) {
        const admins = SecurityService.getPropertyAdminEmails();
        if (admins.indexOf(actor.email) === -1) {
          admins.push(actor.email);
          props.setProperty(CONFIG.PROP_KEYS.ADMIN_EMAILS, admins.join(','));
        }
      }
      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'SETUP_EXECUTED',
        targetEntity: 'Workbook (8 Sheets)',
        outcome: 'SUCCESS',
        details: 'Initialized/repaired OpsPilot 360 workbook. Newly created: ' + (created.length ? created.join(', ') : 'None (repaired existing)')
      }, ss);
    }

    const dash = ss.getSheetByName(CONFIG.SHEETS.DASHBOARD);
    if (dash) {
      ss.setActiveSheet(dash);
    }

    return {
      ok: true,
      sheetsCreated: created,
      message: 'OpsPilot 360 workbook initialized across all 8 required sheets (TEST_MODE=TRUE by default).'
    };
  }

  function ensureSheetDimensions(sheet, minRows, minCols) {
    const curRows = sheet.getMaxRows();
    if (curRows < minRows) {
      sheet.insertRowsAfter(curRows, minRows - curRows);
    }
    const curCols = sheet.getMaxColumns();
    if (curCols < minCols) {
      sheet.insertColumnsAfter(curCols, minCols - curCols);
    }
  }

  function applyBanner(sheet, numCols, title, subtitle, frozenCols) {
    const splitCol = frozenCols && frozenCols > 0 && frozenCols < numCols ? frozenCols : 0;
    // Clear any prior banner merges or column freezes so frozen column boundaries never cross merged cells
    sheet.setFrozenColumns(0);
    sheet.getRange(1, 1, 2, numCols).breakApart();

    sheet.getRange(1, 1, 1, numCols)
      .clearContent()
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY)
      .setFontColor(CONFIG.COLORS.HEADER_TEXT)
      .setFontSize(14)
      .setFontWeight('bold')
      .setVerticalAlignment('middle');
    sheet.setRowHeight(1, 34);

    sheet.getRange(2, 1, 1, numCols)
      .clearContent()
      .setBackground(CONFIG.COLORS.SUBHEADER_BG)
      .setFontColor('#334155')
      .setFontSize(10)
      .setVerticalAlignment('middle');
    sheet.setRowHeight(2, 24);

    if (splitCol > 0) {
      if (splitCol > 1) {
        sheet.getRange(1, 1, 1, splitCol).merge();
        sheet.getRange(2, 1, 1, splitCol).merge();
      }
      sheet.getRange(1, 1).setValue('OPSPILOT 360');
      sheet.getRange(2, 1).setValue('Allo Innoware');
      sheet.getRange(1, splitCol + 1, 1, numCols - splitCol).merge().setValue(title);
      sheet.getRange(2, splitCol + 1, 1, numCols - splitCol).merge().setValue(subtitle);
    } else {
      sheet.getRange(1, 1, 1, numCols).merge().setValue(title);
      sheet.getRange(2, 1, 1, numCols).merge().setValue(subtitle);
    }
  }

  function styleTableHeaders(sheet, row, startCol, headers) {
    const range = sheet.getRange(row, startCol, 1, headers.length);
    range.setValues([headers])
      .setBackground(CONFIG.COLORS.SECONDARY_SLATE)
      .setFontColor(CONFIG.COLORS.HEADER_TEXT)
      .setFontWeight('bold')
      .setFontSize(10)
      .setVerticalAlignment('middle')
      .setWrap(true);
    sheet.setRowHeight(row, 30);
    return range;
  }

  function setupSystemSettingsSheet(ss, actor) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
    ensureSheetDimensions(sh, 105, 10);
    applyBanner(
      sh,
      10,
      'OPSPILOT 360 — SYSTEM SETTINGS & ROLE DIRECTORY (ALLO INNOWARE)',
      'Admin-only config. TEST_MODE defaults to TRUE with dummy identities. Replace *.test.local before enabling production emails.'
    );

    styleTableHeaders(sh, 4, 1, ['Setting Key', 'Value', 'Description', 'Category']);
    styleTableHeaders(sh, 4, 6, ['Email', 'Display Name', 'Role', 'Manager Email', 'Active']);

    const existingKeys = {};
    const scanEnd = Math.min(Math.max(sh.getLastRow(), SCHEMA.SETTINGS_START_ROW), SCHEMA.SETTINGS_END_ROW);
    const vals = sh.getRange(SCHEMA.SETTINGS_START_ROW, 1, scanEnd - SCHEMA.SETTINGS_START_ROW + 1, 1).getValues();
    vals.forEach(function (r, idx) {
      const k = String(r[0] || '').trim();
      if (k) {
        existingKeys[k] = SCHEMA.SETTINGS_START_ROW + idx;
      }
    });

    let nextKvRow = SCHEMA.SETTINGS_START_ROW;
    Object.keys(existingKeys).forEach(function (k) {
      if (existingKeys[k] >= nextKvRow) {
        nextKvRow = existingKeys[k] + 1;
      }
    });

    const missingRows = [];
    CONFIG.DEFAULT_SETTINGS.forEach(function (defRow) {
      if (!existingKeys[defRow[0]] && nextKvRow + missingRows.length <= SCHEMA.SETTINGS_END_ROW) {
        missingRows.push(defRow.slice());
      }
    });
    if (missingRows.length) {
      sh.getRange(nextKvRow, 1, missingRows.length, 4).setValues(missingRows);
    }

    // Row 35: Effective Clock serial helper (switches between SIMULATED_NOW_ISO and NOW())
    sh.getRange(SCHEMA.SETTINGS_CLOCK_ROW, 1).setValue('EFFECTIVE_CLOCK_SERIAL').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange(SCHEMA.SETTINGS_CLOCK_ROW, 2).setFormula(
      '=IF(UPPER(INDEX($B$5:$B$33,MATCH("TEST_MODE",$A$5:$A$33,0))&"")="TRUE",' +
      'IFERROR(DATEVALUE(LEFT(INDEX($B$5:$B$33,MATCH("SIMULATED_NOW_ISO",$A$5:$A$33,0)),10))+' +
      'TIMEVALUE(MID(INDEX($B$5:$B$33,MATCH("SIMULATED_NOW_ISO",$A$5:$A$33,0)),12,8)),NOW()),NOW())'
    ).setNumberFormat('yyyy-mm-dd hh:mm:ss').setBackground('#E2E8F0');
    sh.getRange(SCHEMA.SETTINGS_CLOCK_ROW, 3, 1, 2).setValues([['Auto-computed IST clock (uses SIMULATED_NOW_ISO when TEST_MODE=TRUE)', 'Computed']]).setBackground('#E2E8F0');

    const hasUsers = sh.getRange(SCHEMA.USERS_START_ROW, 6, 10, 1).getValues().some(function (r) {
      return String(r[0] || '').trim() !== '';
    });

    if (!hasUsers) {
      const ownerEmail = ss.getOwner() ? SecurityService.normalizeEmail(ss.getOwner().getEmail()) : '';
      const defaultUsers = [
        ['admin@opspilot360.test.local', 'System Admin (Test)', 'Admin', 'leadership@opspilot360.test.local', true],
        ['manager@opspilot360.test.local', 'Operations Manager (Test)', 'Manager', 'leadership@opspilot360.test.local', true],
        ['leadership@opspilot360.test.local', 'Executive Leadership (Test)', 'Admin', '', true],
        ['employee.a@opspilot360.test.local', 'Employee A', 'Employee', 'manager@opspilot360.test.local', true],
        ['employee.b@opspilot360.test.local', 'Employee B', 'Employee', 'manager@opspilot360.test.local', true],
        ['employee.c@opspilot360.test.local', 'Employee C', 'Employee', 'manager@opspilot360.test.local', true],
        ['employee.d@opspilot360.test.local', 'Employee D', 'Employee', 'manager@opspilot360.test.local', true]
      ];
      if (ownerEmail && SecurityService.isValidEmail(ownerEmail)) {
        defaultUsers.unshift([ownerEmail, 'Spreadsheet Owner (Admin)', 'Admin', '', true]);
      }
      const seen = {};
      const cleanUsers = [];
      defaultUsers.forEach(function (u) {
        const em = SecurityService.normalizeEmail(u[0]);
        if (em && !seen[em]) {
          seen[em] = true;
          cleanUsers.push([em, u[1], u[2], u[3], u[4]]);
        }
      });
      sh.getRange(SCHEMA.USERS_START_ROW, 6, cleanUsers.length, 5).setValues(cleanUsers);
    }

    sh.getRange('H5:H100').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['Admin', 'Manager', 'Employee'], true).setAllowInvalid(false).build()
    );
    sh.getRange('J5:J100').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    sh.getRange('B5:B33').setNumberFormat('@');

    sh.setFrozenRows(4);
    sh.setColumnWidths(1, 1, 240);
    sh.setColumnWidths(2, 1, 250);
    sh.setColumnWidths(3, 1, 360);
    sh.setColumnWidths(4, 1, 110);
    sh.setColumnWidths(5, 1, 30);
    sh.setColumnWidths(6, 1, 260);
    sh.setColumnWidths(7, 1, 190);
    sh.setColumnWidths(8, 1, 110);
    sh.setColumnWidths(9, 1, 240);
    sh.setColumnWidths(10, 1, 80);
    SettingsService.invalidateCache(ss);
    SpreadsheetApp.flush();
  }

  function buildTaskMasterStatusFormula(rowNum) {
    return '=IF(A' + rowNum + '="","",IF(M' + rowNum + '=FALSE,"Inactive",' +
      'IF(\'System Settings\'!$B$35 > Q' + rowNum + ' + TIME(0,VALUE(INDEX(\'System Settings\'!$B$5:$B$33,MATCH("PENDING_GRACE_MINUTES",\'System Settings\'!$A$5:$A$33,0))),0),"Overdue","Pending")))';
  }

  function setupTaskMasterSheet(ss, actor) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
    const headers = [
      'Task ID', 'Task Name', 'Category', 'Priority', 'Assigned Employee', 'Employee Email',
      'Manager Email', 'Frequency Type', 'Frequency Days', 'Due Time (IST)', 'Requires Ticket ID',
      'Requires Proof', 'Active', 'Current Cycle ID', 'Cycle Number', 'Cycle Start Date',
      'Current Due DateTime', 'Current Status', 'Last Completed At', 'Last Completed By',
      'Last Ticket / Proof Ref', 'Last Verification Status', 'Notification State', 'SOP Notes',
      'Created At', 'Updated At', 'Updated By'
    ];
    ensureSheetDimensions(sh, 250, headers.length);

    applyBanner(
      sh,
      headers.length,
      'OPSPILOT 360 — TASK MASTER (RECURRING TASK REGISTRY)',
      'Single source of truth for recurring tasks, priority, and active cycles. Admins manage tasks via Allo Ops -> Admin Console.',
      2
    );
    styleTableHeaders(sh, SCHEMA.TASK_MASTER_HEADER_ROW, 1, headers);

    const hasTasks = sh.getRange(SCHEMA.TASK_MASTER_START_ROW, 1, 5, 1).getValues().some(function (r) {
      return String(r[0] || '').trim() !== '';
    });

    if (!hasTasks) {
      const now = SettingsService.getEffectiveNow(ss);
      const startIst = DateRecurrenceEngine.parseIsoDate(DateRecurrenceEngine.getIstDateKey(now) + ' 09:00:00');
      const dailyDue = DateRecurrenceEngine.calculateInitialDueDate(CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY, 1, '18:00', now, ss);
      const due7 = DateRecurrenceEngine.calculateInitialDueDate(CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, 7, '18:00', now, ss);
      const due15 = DateRecurrenceEngine.calculateInitialDueDate(CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, 15, '18:00', now, ss);
      const due30 = DateRecurrenceEngine.calculateInitialDueDate(CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, 30, '18:00', now, ss);
      const actorEmail = actor && actor.email ? actor.email : 'SYSTEM_SETUP';

      const rows = [
        [
          'TSK-001', 'Daily Operations Update', CONFIG.TASK_CATEGORIES.DAILY_WHATSAPP, CONFIG.PRIORITIES.HIGH,
          'Employee A', 'employee.a@opspilot360.test.local', 'manager@opspilot360.test.local',
          CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY, 1, '18:00', false, true, true,
          'TSK-001-C0001', 1, startIst, dailyDue, buildTaskMasterStatusFormula(5),
          '', '', '', '', CONFIG.NOTIFICATION_STATE.NONE,
          'Share daily operations update on WhatsApp and submit WhatsApp update reference (no Ticket ID required).',
          now, now, actorEmail
        ],
        [
          'TSK-002', 'Portal Task A', CONFIG.TASK_CATEGORIES.PORTAL_TASK, CONFIG.PRIORITIES.HIGH,
          'Employee B', 'employee.b@opspilot360.test.local', 'manager@opspilot360.test.local',
          CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, 7, '18:00', true, true, true,
          'TSK-002-C0001', 1, startIst, due7, buildTaskMasterStatusFormula(6),
          '', '', '', '', CONFIG.NOTIFICATION_STATE.NONE,
          'Weekly portal reconciliation task (every 7 days). Ticket ID and proof required.',
          now, now, actorEmail
        ],
        [
          'TSK-003', 'Portal Task B', CONFIG.TASK_CATEGORIES.PORTAL_TASK, CONFIG.PRIORITIES.MEDIUM,
          'Employee C', 'employee.c@opspilot360.test.local', 'manager@opspilot360.test.local',
          CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, 15, '18:00', true, true, true,
          'TSK-003-C0001', 1, startIst, due15, buildTaskMasterStatusFormula(7),
          '', '', '', '', CONFIG.NOTIFICATION_STATE.NONE,
          'Bi-monthly portal compliance task (every 15 days). Ticket ID and proof required.',
          now, now, actorEmail
        ],
        [
          'TSK-004', 'Portal Task C', CONFIG.TASK_CATEGORIES.PORTAL_TASK, CONFIG.PRIORITIES.MEDIUM,
          'Employee D', 'employee.d@opspilot360.test.local', 'manager@opspilot360.test.local',
          CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, 30, '18:00', true, true, true,
          'TSK-004-C0001', 1, startIst, due30, buildTaskMasterStatusFormula(8),
          '', '', '', '', CONFIG.NOTIFICATION_STATE.NONE,
          'Monthly portal audit task (every 30 days). Ticket ID and proof required.',
          now, now, actorEmail
        ]
      ];
      sh.getRange(SCHEMA.TASK_MASTER_START_ROW, 1, rows.length, headers.length).setValues(rows);
    }

    sh.getRange('P5:Q200').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('S5:S200').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('Y5:Z200').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('J5:J200').setNumberFormat('@');

    sh.getRange('C5:C200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Daily WhatsApp', 'Portal Task'], true).build());
    sh.getRange('D5:D200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['High', 'Medium', 'Low'], true).build());
    const settingsSh = ss.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
    sh.getRange('F5:G200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(settingsSh.getRange('F5:F100'), true).build());
    sh.getRange('H5:H200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['DAILY_WORKING_DAY', 'EVERY_N_DAYS'], true).build());
    sh.getRange('K5:M200').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

    applyStatusConditionalFormatting(sh, sh.getRange('R5:R200'));
    applyPriorityConditionalFormatting(sh, sh.getRange('D5:D200'));

    sh.setFrozenRows(SCHEMA.TASK_MASTER_HEADER_ROW);
    sh.setFrozenColumns(2);
    ensureFilter(sh, SCHEMA.TASK_MASTER_HEADER_ROW, 1, 200, headers.length);
    sh.autoResizeColumns(1, 15);
    sh.setColumnWidth(2, 210);
    sh.setColumnWidth(17, 155);
    sh.setColumnWidth(24, 300);
  }

  function setupCompletionHistorySheet(ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
    const headers = [
      'Completion ID', 'Task ID', 'Task Name', 'Priority', 'Cycle ID', 'Cycle #',
      'Employee Name', 'Employee Email', 'Due DateTime (IST)', 'Completed At (IST)',
      'Timeliness', 'Delay Hours', 'Ticket ID', 'WhatsApp Shared',
      'Proof / Update Ref', 'Employee Remarks', 'Drive File URL', 'Channel',
      'Recorded By', 'Submission Token', 'Idempotency Key',
      'Verification Status', 'Verified By', 'Verified At', 'Manager Remarks'
    ];
    ensureSheetDimensions(sh, 2010, headers.length);
    applyBanner(
      sh,
      headers.length,
      'OPSPILOT 360 — COMPLETION HISTORY & MANAGER VERIFICATION LEDGER',
      'Append-only completion log with Ticket/WhatsApp proof, employee remarks, duplicate tokens, and manager verification.',
      5
    );
    styleTableHeaders(sh, SCHEMA.COMPLETION_HEADER_ROW, 1, headers);

    sh.getRange('I5:J2000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('X5:X2000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('L5:L2000').setNumberFormat('0.00');

    const rules = [
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('On Time').setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setBold(true).setRanges([sh.getRange('K5:K2000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Late').setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG).setBold(true).setRanges([sh.getRange('K5:K2000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.VERIFICATION_STATUS.VERIFIED).setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setBold(true).setRanges([sh.getRange('V5:V2000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.VERIFICATION_STATUS.PENDING).setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG).setBold(true).setRanges([sh.getRange('V5:V2000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.VERIFICATION_STATUS.REJECTED).setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([sh.getRange('V5:V2000')]).build()
    ];
    sh.setConditionalFormatRules(rules);

    sh.setFrozenRows(SCHEMA.COMPLETION_HEADER_ROW);
    sh.setFrozenColumns(5);
    ensureFilter(sh, SCHEMA.COMPLETION_HEADER_ROW, 1, 2000, headers.length);
    sh.setColumnWidth(3, 190);
    sh.setColumnWidth(5, 145);
    sh.setColumnWidth(8, 220);
    sh.setColumnWidth(15, 240);
    sh.setColumnWidth(16, 220);
    sh.setColumnWidth(25, 240);
  }

  function setupEscalationLogSheet(ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.ESCALATION_LOG);
    const headers = [
      'Escalation ID', 'Task ID', 'Task Name', 'Priority', 'Cycle ID', 'Employee Name',
      'Employee Email', 'Manager Email', 'Due DateTime (IST)', 'Issue Detected At (IST)',
      'Issue Status', 'Overdue Hours', 'First Alert Sent At', 'Follow-Up 24h Sent At',
      'Leadership Escalated At', 'Escalation Reason', 'Manager Ack Status',
      'Manager Ack By', 'Manager Ack At', 'Manager Comments', 'Action Taken',
      'Resolved At', 'Resolution Note', 'Delivery Mode', 'Notified Recipients', 'Notification Keys'
    ];
    ensureSheetDimensions(sh, 1010, headers.length);
    applyBanner(
      sh,
      headers.length,
      'OPSPILOT 360 — ESCALATION LOG, MOCK TEST NOTIFICATIONS & MANAGER ACKNOWLEDGEMENTS',
      'Tracks overdue cycles, mock/live SLA notifications, Manager acknowledgements, completion rejections, and Leadership escalations.',
      5
    );
    styleTableHeaders(sh, SCHEMA.ESCALATION_HEADER_ROW, 1, headers);

    sh.getRange('I5:J1000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('M5:O1000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('S5:S1000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('V5:V1000').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange('L5:L1000').setNumberFormat('0.00');

    const rules = [
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ISSUE_STATUS.RESOLVED).setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setBold(true).setRanges([sh.getRange('K5:K1000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ISSUE_STATUS.ACKNOWLEDGED).setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setBold(true).setRanges([sh.getRange('K5:K1000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ISSUE_STATUS.MGR_ALERTED).setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG).setBold(true).setRanges([sh.getRange('K5:K1000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ISSUE_STATUS.FOLLOWUP_24H_SENT).setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG).setBold(true).setRanges([sh.getRange('K5:K1000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ISSUE_STATUS.LEADERSHIP_ESCALATED).setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([sh.getRange('K5:K1000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ISSUE_STATUS.COMPLETION_REJECTED).setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([sh.getRange('K5:K1000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ACK_STATUS.ACKNOWLEDGED).setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setBold(true).setRanges([sh.getRange('Q5:Q1000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.ACK_STATUS.PENDING).setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG).setBold(true).setRanges([sh.getRange('Q5:Q1000')]).build()
    ];
    sh.setConditionalFormatRules(rules);

    sh.setFrozenRows(SCHEMA.ESCALATION_HEADER_ROW);
    sh.setFrozenColumns(5);
    ensureFilter(sh, SCHEMA.ESCALATION_HEADER_ROW, 1, 1000, headers.length);
    sh.setColumnWidth(3, 180);
    sh.setColumnWidth(20, 220);
    sh.setColumnWidth(21, 220);
    sh.setColumnWidth(26, 260);
  }

  function setupAuditLogSheet(ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.AUDIT_LOG);
    const headers = [
      'Audit ID', 'Timestamp (IST)', 'Actor Email', 'Actor Role',
      'Action Type', 'Target Entity', 'Outcome', 'Details', 'Environment'
    ];
    ensureSheetDimensions(sh, 5010, headers.length);
    applyBanner(
      sh,
      headers.length,
      'OPSPILOT 360 — SECURITY & SYSTEM AUDIT LOG',
      'Protected immutable operational, notification, verification, and security trail.'
    );
    styleTableHeaders(sh, SCHEMA.AUDIT_HEADER_ROW, 1, headers);

    const rules = [
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('SUCCESS').setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setRanges([sh.getRange('G5:G5000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('DENIED').setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([sh.getRange('G5:G5000')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('ERROR').setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([sh.getRange('G5:G5000')]).build()
    ];
    sh.setConditionalFormatRules(rules);

    sh.setFrozenRows(SCHEMA.AUDIT_HEADER_ROW);
    ensureFilter(sh, SCHEMA.AUDIT_HEADER_ROW, 1, 5000, headers.length);
    sh.setColumnWidth(2, 160);
    sh.setColumnWidth(3, 240);
    sh.setColumnWidth(8, 440);
  }

  function setupEmployeeWorkspaceSheet(ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.EMPLOYEE_WORKSPACE);
    ensureSheetDimensions(sh, 120, 10);
    applyBanner(
      sh,
      10,
      'OPSPILOT 360 — EMPLOYEE WORKSPACE (SINGLE TASK SUBMISSION LOCATION)',
      '1) Filter name in B3  2) Select Task ID in B6  3) Portal: enter Ticket ID & Proof; Daily: tick WhatsApp & enter WhatsApp Ref -> Tick H6 to SUBMIT.'
    );

    sh.getRange('A3').setValue('Filter Employee:').setFontWeight('bold').setBackground('#E2E8F0');
    if (!sh.getRange('B3').getValue()) {
      sh.getRange('B3').setValue('ALL');
    }
    const settingsSh = ss.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
    const empNames = settingsSh.getRange('G5:G50').getValues()
      .map(function (r) { return String(r[0] || '').trim(); })
      .filter(Boolean);
    sh.getRange('B3').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['ALL'].concat(empNames), true).setAllowInvalid(true).build()
    ).setBackground('#FFFFFF').setFontWeight('bold');

    sh.getRange('D3').setValue('Web Portal:').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange('E3:J3').merge()
      .setValue('Recommended: Allo Ops -> Open Employee Workspace Portal (supports Remarks & Drive file proof upload)')
      .setBackground('#E2E8F0').setFontColor('#1E3A8A');

    sh.getRange('A5').setValue('SUBMIT PANEL').setBackground(CONFIG.COLORS.ACCENT_TEAL).setFontColor('#FFFFFF').setFontWeight('bold');
    styleTableHeaders(sh, 5, 2, [
      'Task ID (Select)', 'Task Name (Auto)', 'Current Cycle ID (Auto)',
      'Ticket ID (Portal Only)', 'WhatsApp Shared? (Daily)', 'Proof / Update Ref (Required)', 'SUBMIT (Tick Box)'
    ]);
    sh.getRange('I5:J5').setValues([['Employee Remarks (Optional)', 'Guidance']])
      .setBackground(CONFIG.COLORS.SECONDARY_SLATE).setFontColor('#FFFFFF').setFontWeight('bold');

    const taskIdRule = SpreadsheetApp.newDataValidation()
      .requireValueInRange(ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER).getRange('A5:A104'), true)
      .setAllowInvalid(false)
      .build();
    sh.getRange('B6').setDataValidation(taskIdRule).setBackground(CONFIG.COLORS.STAGING_BG);
    sh.getRange('C6').setFormula('=IFERROR(INDEX(\'Task Master\'!B$5:B$104,MATCH(B6,\'Task Master\'!A$5:A$104,0)),"")').setBackground('#F1F5F9');
    sh.getRange('D6').setFormula('=IFERROR(INDEX(\'Task Master\'!N$5:N$104,MATCH(B6,\'Task Master\'!A$5:A$104,0)),"")').setBackground('#F1F5F9');
    sh.getRange('E6').setBackground(CONFIG.COLORS.STAGING_BG);
    sh.getRange('F6').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build()).setValue(false).setBackground(CONFIG.COLORS.STAGING_BG);
    sh.getRange('G6').setBackground(CONFIG.COLORS.STAGING_BG);
    sh.getRange('H6').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build()).setValue(false).setBackground('#DBEAFE');
    sh.getRange('I6').setBackground(CONFIG.COLORS.STAGING_BG);
    sh.getRange('J6').setFormula('=IF(B6="","Select Task ID",IFERROR(IF(INDEX(\'Task Master\'!K$5:K$104,MATCH(B6,\'Task Master\'!A$5:A$104,0))=TRUE,"Portal: Ticket ID & Proof Ref required","Daily: Tick WhatsApp & enter Update Ref (No Ticket)"),"Select valid Task ID"))')
      .setBackground('#F8FAFC').setWrap(true);

    sh.getRange('A7').setValue('Submission Result:').setFontWeight('bold').setBackground('#F8FAFC');
    sh.getRange('B7:J7').merge().setValue('Ready. Select Task ID in B6, fill required proof/WhatsApp reference in G6, and tick H6 to submit.')
      .setBackground('#F8FAFC').setFontColor('#334155');
    sh.setRowHeight(6, 30);

    sh.getRange('A10:J10').merge().setValue('ASSIGNED RECURRING TASKS, PRIORITY & OVERDUE TRACKER (READ-ONLY)')
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    styleTableHeaders(sh, 11, 1, [
      'Task ID', 'Task Name', 'Priority', 'Assigned Employee', 'Cycle ID',
      'Frequency', 'Due DateTime (IST)', 'Status', 'Last Completed At', 'Verification'
    ]);

    sh.getRange('A12').setFormula(
      '=IFERROR(FILTER({\'Task Master\'!A5:A104,\'Task Master\'!B5:B104,\'Task Master\'!D5:D104,\'Task Master\'!E5:E104,\'Task Master\'!N5:N104,' +
      'IF(\'Task Master\'!H5:H104="DAILY_WORKING_DAY","Daily working day","Every "&\'Task Master\'!I5:I104&" days"),' +
      '\'Task Master\'!Q5:Q104,\'Task Master\'!R5:R104,\'Task Master\'!S5:S104,\'Task Master\'!V5:V104},' +
      '\'Task Master\'!M5:M104=TRUE,IF($B$3="ALL",\'Task Master\'!A5:A104<>"",\'Task Master\'!E5:E104=$B$3)),' +
      '{"No active tasks found","","","","","","","","",""})'
    );
    sh.getRange('G12:G35').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('I12:I35').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    applyStatusConditionalFormatting(sh, sh.getRange('H12:H35'));
    applyPriorityConditionalFormatting(sh, sh.getRange('C12:C35'));

    sh.getRange('A38:J38').merge().setValue('COMPLETION HISTORY & VERIFICATION STATUS (FILTERED BY EMPLOYEE)')
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    styleTableHeaders(sh, 39, 1, [
      'Completion ID', 'Task ID', 'Task Name', 'Priority', 'Cycle ID', 'Employee',
      'Completed At (IST)', 'Ticket / WhatsApp', 'Timeliness', 'Verification Status'
    ]);

    sh.getRange('A40').setFormula(
      '=IFERROR(SORT(FILTER({\'Completion History\'!A5:A2000,\'Completion History\'!B5:B2000,\'Completion History\'!C5:C2000,' +
      '\'Completion History\'!D5:D2000,\'Completion History\'!E5:E2000,\'Completion History\'!G5:G2000,\'Completion History\'!J5:J2000,' +
      'IF(\'Completion History\'!M5:M2000<>"",\'Completion History\'!M5:M2000,IF(\'Completion History\'!N5:N2000=TRUE,"WhatsApp Shared","")),' +
      '\'Completion History\'!K5:K2000,\'Completion History\'!V5:V2000},' +
      '\'Completion History\'!A5:A2000<>"",IF($B$3="ALL",\'Completion History\'!A5:A2000<>"",\'Completion History\'!G5:G2000=$B$3)),7,FALSE),' +
      '{"No completions recorded yet","","","","","","","","",""})'
    );
    sh.getRange('G40:G80').setNumberFormat('yyyy-mm-dd hh:mm:ss');

    sh.setFrozenRows(4);
    sh.setColumnWidth(1, 130);
    sh.setColumnWidth(2, 180);
    sh.setColumnWidth(3, 150);
    sh.setColumnWidth(4, 150);
    sh.setColumnWidth(5, 165);
    sh.setColumnWidth(6, 165);
    sh.setColumnWidth(7, 200);
    sh.setColumnWidth(8, 125);
    sh.setColumnWidth(9, 190);
    sh.setColumnWidth(10, 220);
  }

  function setupManagerDashboardSheet(ss, skipCharts) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.MANAGER_DASHBOARD);
    ensureSheetDimensions(sh, 120, 15);
    applyBanner(
      sh,
      9,
      'OPSPILOT 360 — MANAGER OPERATIONS, PENDING TASK REPORT & ESCALATION DASHBOARD',
      'Live SLA health, employee performance, completion verification, pending task report, and leadership escalations.'
    );

    sh.getRange('A3').setValue('Filter Employee:').setFontWeight('bold').setBackground('#E2E8F0');
    if (!sh.getRange('B3').getValue()) {
      sh.getRange('B3').setValue('ALL');
    }
    const settingsSh = ss.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
    const empNames = settingsSh.getRange('G5:G50').getValues().map(function (r) { return String(r[0] || '').trim(); }).filter(Boolean);
    sh.getRange('B3').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['ALL'].concat(empNames), true).setAllowInvalid(true).build()
    ).setBackground('#FFFFFF').setFontWeight('bold');
    sh.getRange('D3').setValue('Effective Clock:').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange('E3').setFormula('=\'System Settings\'!B35').setNumberFormat('yyyy-mm-dd hh:mm:ss').setBackground('#E2E8F0');
    sh.getRange('F3').setValue('Mode:').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange('G3:I3').merge().setFormula('=IF(UPPER(INDEX(\'System Settings\'!B5:B33,MATCH("TEST_MODE",\'System Settings\'!A5:A33,0))&"")="TRUE","TEST MODE (MOCK EMAILS)","PRODUCTION LIVE")')
      .setFontWeight('bold').setBackground('#E2E8F0');

    const kpiLabels = [
      'Total Assigned', 'Completed Cycles', 'Pending Tasks', 'Overdue Tasks',
      'On-Time Rate', 'Pending Verification', 'Pending Mgr Ack', 'Acknowledged', 'Leadership Escalations'
    ];
    const kpiFormulas = [
      '=COUNTIF(\'Task Master\'!M5:M200,TRUE)',
      '=COUNTIF(\'Completion History\'!A5:A5000,"?*")',
      '=COUNTIFS(\'Task Master\'!M5:M200,TRUE,\'Task Master\'!R5:R200,"Pending")',
      '=COUNTIFS(\'Task Master\'!M5:M200,TRUE,\'Task Master\'!R5:R200,"Overdue")',
      '=IFERROR(COUNTIF(\'Completion History\'!K5:K5000,"On Time")/COUNTIF(\'Completion History\'!A5:A5000,"?*"),1)',
      '=COUNTIF(\'Completion History\'!V5:V5000,"Pending Verification")',
      '=COUNTIFS(\'Escalation Log\'!Q5:Q2000,"Pending",\'Escalation Log\'!K5:K2000,"<>Resolved")',
      '=COUNTIF(\'Escalation Log\'!Q5:Q2000,"Acknowledged")',
      '=COUNTIFS(\'Escalation Log\'!A5:A2000,"?*",\'Escalation Log\'!P5:P2000,"?*")'
    ];
    sh.getRange(5, 1, 1, 9).setValues([kpiLabels])
      .setBackground(CONFIG.COLORS.SECONDARY_SLATE).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange(6, 1, 1, 9).setFormulas([kpiFormulas])
      .setBackground('#F8FAFC').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
    sh.getRange('E6').setNumberFormat('0.0%');
    sh.setRowHeight(6, 36);
    sh.getRange('B6').setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG);
    sh.getRange('C6').setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG);
    sh.getRange('D6').setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG);
    sh.getRange('I6').setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG);

    sh.getRange('A8:I8').merge().setValue('EMPLOYEE-WISE PERFORMANCE BREAKDOWN')
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    styleTableHeaders(sh, 9, 1, [
      'Employee Name', 'Employee Email', 'Assigned Active', 'Pending',
      'Overdue', 'Completed Total', 'On-Time Rate', 'Pending Verification', 'Open Escalations'
    ]);

    const empFormulas = [];
    for (let r = 10; r <= 19; r++) {
      const sRow = r - 5;
      empFormulas.push([
        '=IF(\'System Settings\'!H' + sRow + '="Employee",\'System Settings\'!G' + sRow + ',"")',
        '=IF(A' + r + '="","",\'System Settings\'!F' + sRow + ')',
        '=IF(A' + r + '="","",COUNTIFS(\'Task Master\'!$F$5:$F$200,B' + r + ',\'Task Master\'!$M$5:$M$200,TRUE))',
        '=IF(A' + r + '="","",COUNTIFS(\'Task Master\'!$F$5:$F$200,B' + r + ',\'Task Master\'!$M$5:$M$200,TRUE,\'Task Master\'!$R$5:$R$200,"Pending"))',
        '=IF(A' + r + '="","",COUNTIFS(\'Task Master\'!$F$5:$F$200,B' + r + ',\'Task Master\'!$M$5:$M$200,TRUE,\'Task Master\'!$R$5:$R$200,"Overdue"))',
        '=IF(A' + r + '="","",COUNTIF(\'Completion History\'!$H$5:$H$5000,B' + r + '))',
        '=IF(A' + r + '="","",IFERROR(COUNTIFS(\'Completion History\'!$H$5:$H$5000,B' + r + ',\'Completion History\'!$K$5:$K$5000,"On Time")/F' + r + ',1))',
        '=IF(A' + r + '="","",COUNTIFS(\'Completion History\'!$H$5:$H$5000,B' + r + ',\'Completion History\'!$V$5:$V$5000,"Pending Verification"))',
        '=IF(A' + r + '="","",COUNTIFS(\'Escalation Log\'!$G$5:$G$2000,B' + r + ',\'Escalation Log\'!$K$5:$K$2000,"<>Resolved"))'
      ]);
    }
    sh.getRange(10, 1, empFormulas.length, 9).setFormulas(empFormulas);
    sh.getRange('G10:G19').setNumberFormat('0.0%');

    sh.getRange('A21:I21').merge().setValue('EMPLOYEE PENDING TASK REPORT (PENDING & OVERDUE BY DUE DATE)')
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    styleTableHeaders(sh, 22, 1, [
      'Task ID', 'Task Name', 'Priority', 'Employee', 'Cycle ID',
      'Due DateTime (IST)', 'Status', 'Notification State', 'Last Verification'
    ]);
    sh.getRange('A23').setFormula(
      '=IFERROR(SORT(FILTER({\'Task Master\'!A5:A104,\'Task Master\'!B5:B104,\'Task Master\'!D5:D104,\'Task Master\'!E5:E104,\'Task Master\'!N5:N104,' +
      '\'Task Master\'!Q5:Q104,\'Task Master\'!R5:R104,\'Task Master\'!W5:W104,\'Task Master\'!V5:V104},' +
      '\'Task Master\'!M5:M104=TRUE,IF($B$3="ALL",\'Task Master\'!A5:A104<>"",\'Task Master\'!E5:E104=$B$3)),6,TRUE),' +
      '{"No active tasks","","","","","","","",""})'
    );
    sh.getRange('F23:F36').setNumberFormat('yyyy-mm-dd hh:mm');
    applyStatusConditionalFormatting(sh, sh.getRange('G23:G36'));
    applyPriorityConditionalFormatting(sh, sh.getRange('C23:C36'));

    sh.getRange('A38:I38').merge().setValue('PENDING ISSUES, MANAGER ACKNOWLEDGEMENTS & LEADERSHIP ESCALATIONS')
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    styleTableHeaders(sh, 39, 1, [
      'Escalation ID', 'Task Name', 'Priority', 'Employee', 'Cycle ID',
      'Issue Status', 'Ack Status', 'Manager Ack By', 'Delivery / Reason'
    ]);
    sh.getRange('A40').setFormula(
      '=IFERROR(SORT(FILTER({\'Escalation Log\'!A5:A1000,\'Escalation Log\'!C5:C1000,\'Escalation Log\'!D5:D1000,' +
      '\'Escalation Log\'!F5:F1000,\'Escalation Log\'!E5:E1000,\'Escalation Log\'!K5:K1000,\'Escalation Log\'!Q5:Q1000,' +
      '\'Escalation Log\'!R5:R1000,\'Escalation Log\'!X5:X1000&" | "&\'Escalation Log\'!P5:P1000},\'Escalation Log\'!A5:A1000<>""),1,FALSE),' +
      '{"No escalations logged","","","","","","","",""})'
    );

    sh.setFrozenRows(4);
    sh.setColumnWidths(1, 9, 160);
    sh.setColumnWidth(2, 210);

    sh.getRange('K5:L8').setValues([
      ['Status', 'Count'],
      ['Completed', '=B6'],
      ['Pending', '=C6'],
      ['Overdue', '=D6']
    ]).setFontColor('#64748B').setFontSize(9);

    if (!skipCharts) {
      sh.getCharts().forEach(function (c) { sh.removeChart(c); });
      const statusChart = sh.newChart()
        .setChartType(Charts.ChartType.PIE)
        .addRange(sh.getRange('K5:L8'))
        .setPosition(5, 11, 0, 20)
        .setOption('title', 'Task Status Breakdown')
        .setOption('pieHole', 0.45)
        .setOption('colors', ['#16A34A', '#EAB308', '#DC2626'])
        .setOption('width', 420)
        .setOption('height', 240)
        .build();

      const empChart = sh.newChart()
        .setChartType(Charts.ChartType.COLUMN)
        .addRange(sh.getRange('A9:A19'))
        .addRange(sh.getRange('D9:F19'))
        .setPosition(18, 11, 0, 20)
        .setOption('title', 'Employee Performance (Pending / Overdue / Completed)')
        .setOption('isStacked', true)
        .setOption('colors', ['#EAB308', '#DC2626', '#16A34A'])
        .setOption('width', 420)
        .setOption('height', 250)
        .build();

      sh.insertChart(statusChart);
      sh.insertChart(empChart);
    }
  }

  function setupDashboardSheet(ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.DASHBOARD);
    ensureSheetDimensions(sh, 80, 10);
    applyBanner(
      sh,
      9,
      'OPSPILOT 360 — AI OPERATIONS & RECURRING TASK CONTROL CENTER (ALLO INNOWARE)',
      'Task Creation -> Assignment -> Due Date -> Employee Completion -> Manager Verification -> Pending Report -> Alert -> Ack -> Leadership Escalation -> Next Cycle.'
    );

    sh.getRange('A3').setValue('Environment:').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange('B3:C3').merge().setFormula('=\'Manager Dashboard\'!G3').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange('D3').setValue('Last Automation Run:').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange('E3:F3').merge().setFormula('=IF(INDEX(\'System Settings\'!B5:B33,MATCH("TRIGGER_HEARTBEAT_LAST",\'System Settings\'!A5:A33,0))="","Not Run Yet",INDEX(\'System Settings\'!B5:B33,MATCH("TRIGGER_HEARTBEAT_LAST",\'System Settings\'!A5:A33,0)))')
      .setBackground('#E2E8F0');
    sh.getRange('G3').setValue('Trigger Health:').setFontWeight('bold').setBackground('#E2E8F0');
    sh.getRange('H3:I3').merge().setFormula(
      '=IF(E3="Not Run Yet","PENDING SETUP",IFERROR(IF((\'System Settings\'!B35 - DATEVALUE(LEFT(E3,10)) - TIMEVALUE(MID(E3,12,8)))*24 <= VALUE(INDEX(\'System Settings\'!B5:B33,MATCH("TRIGGER_HEALTH_MAX_GAP_HOURS",\'System Settings\'!A5:A33,0))),"HEALTHY","STALE ALERT"),"PENDING SETUP"))'
    ).setFontWeight('bold').setBackground('#E2E8F0');

    sh.getRange('A5:G5').setValues([[
      'Active Recurring Tasks', 'Pending', 'Overdue', 'Completed Cycles', 'Pending Verification', 'Open Escalations', 'On-Time Rate'
    ]]).setBackground(CONFIG.COLORS.SECONDARY_SLATE).setFontColor('#FFFFFF').setFontWeight('bold').setHorizontalAlignment('center');

    sh.getRange('A6:G6').setFormulas([[
      '=\'Manager Dashboard\'!A6',
      '=\'Manager Dashboard\'!C6',
      '=\'Manager Dashboard\'!D6',
      '=\'Manager Dashboard\'!B6',
      '=\'Manager Dashboard\'!F6',
      '=COUNTIFS(\'Escalation Log\'!A5:A2000,"?*",\'Escalation Log\'!K5:K2000,"<>Resolved")',
      '=\'Manager Dashboard\'!E6'
    ]]).setBackground('#F8FAFC').setFontSize(15).setFontWeight('bold').setHorizontalAlignment('center');
    sh.getRange('G6').setNumberFormat('0.0%');
    sh.setRowHeight(6, 36);
    sh.getRange('B6').setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG);
    sh.getRange('C6').setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG);
    sh.getRange('D6').setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG);

    sh.getRange('A8:I8').merge().setValue('QUICK ROLE ACCESS & WORKFLOW NAVIGATION')
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    sh.getRange('A9:C12').setValues([
      ['Role', 'Operating Interface', 'Primary Actions'],
      ['Employee', 'Allo Ops -> Employee Workspace Portal OR Employee Workspace tab', 'View tasks/priority/due dates, complete Daily WhatsApp (no Ticket ID, ref required) or Portal Ticket + proof & remarks.'],
      ['Manager', 'Allo Ops -> Manager Console OR Manager Dashboard tab', 'Inspect all tasks & Pending Task Report, Verify/Reject completions with remarks, Acknowledge overdue issues.'],
      ['Admin', 'Allo Ops -> Admin Console OR System Settings tab', 'Manage Task Master, Role Directory, System Settings (TEST_MODE/SLA), Triggers, and Run Automated Tests.']
    ]);
    sh.getRange('A9:C9').setBackground(CONFIG.COLORS.SECONDARY_SLATE).setFontColor('#FFFFFF').setFontWeight('bold');
    sh.getRange('A10:C12').setWrap(true);

    sh.getRange('A14:I14').merge().setValue('ACTIVE RECURRING TASKS — LIVE SNAPSHOT')
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    styleTableHeaders(sh, 15, 1, [
      'Task ID', 'Task Name', 'Priority', 'Assigned To', 'Cycle ID', 'Frequency', 'Due DateTime (IST)', 'Status', 'Last Completed'
    ]);
    sh.getRange('A16').setFormula(
      '=IFERROR(FILTER({\'Task Master\'!A5:A104,\'Task Master\'!B5:B104,\'Task Master\'!D5:D104,\'Task Master\'!E5:E104,\'Task Master\'!N5:N104,' +
      'IF(\'Task Master\'!H5:H104="DAILY_WORKING_DAY","Daily working day","Every "&\'Task Master\'!I5:I104&" days"),' +
      '\'Task Master\'!Q5:Q104,\'Task Master\'!R5:R104,\'Task Master\'!S5:S104},\'Task Master\'!M5:M104=TRUE),' +
      '{"No active tasks","","","","","","","",""})'
    );
    sh.getRange('G16:G30').setNumberFormat('yyyy-mm-dd hh:mm');
    sh.getRange('I16:I30').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    applyStatusConditionalFormatting(sh, sh.getRange('H16:H30'));
    applyPriorityConditionalFormatting(sh, sh.getRange('C16:C30'));

    sh.setFrozenRows(4);
    sh.setColumnWidths(1, 9, 160);
    sh.setColumnWidth(2, 210);
    sh.setColumnWidth(3, 210);
  }

  function applyStatusConditionalFormatting(sheet, range) {
    const targetCol = range.getColumn();
    const existing = sheet.getConditionalFormatRules().filter(function (r) {
      return r.getRanges().every(function (rg) { return rg.getColumn() !== targetCol; });
    });
    existing.push(
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.TASK_STATUS.COMPLETED).setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setBold(true).setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.TASK_STATUS.PENDING).setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG).setBold(true).setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.TASK_STATUS.OVERDUE).setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.TASK_STATUS.INACTIVE).setBackground(CONFIG.COLORS.GRAY_BG).setFontColor(CONFIG.COLORS.GRAY_FG).setRanges([range]).build()
    );
    sheet.setConditionalFormatRules(existing);
  }

  function applyPriorityConditionalFormatting(sheet, range) {
    const targetCol = range.getColumn();
    const existing = sheet.getConditionalFormatRules().filter(function (r) {
      return r.getRanges().every(function (rg) { return rg.getColumn() !== targetCol; });
    });
    existing.push(
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.PRIORITIES.HIGH).setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.PRIORITIES.MEDIUM).setBackground(CONFIG.COLORS.YELLOW_BG).setFontColor(CONFIG.COLORS.YELLOW_FG).setBold(true).setRanges([range]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(CONFIG.PRIORITIES.LOW).setBackground('#E0F2FE').setFontColor('#075985').setBold(true).setRanges([range]).build()
    );
    sheet.setConditionalFormatRules(existing);
  }

  function ensureFilter(sheet, headerRow, startCol, numRows, numCols) {
    const existing = sheet.getFilter();
    if (existing) {
      existing.remove();
    }
    sheet.getRange(headerRow, startCol, numRows, numCols).createFilter();
  }

  function applyWorkbookProtections(ss) {
    const owner = ss.getOwner();
    const ownerEmail = owner ? SecurityService.normalizeEmail(owner.getEmail()) : '';

    [
      CONFIG.SHEETS.DASHBOARD,
      CONFIG.SHEETS.TASK_MASTER,
      CONFIG.SHEETS.COMPLETION_HISTORY,
      CONFIG.SHEETS.MANAGER_DASHBOARD,
      CONFIG.SHEETS.ESCALATION_LOG,
      CONFIG.SHEETS.SYSTEM_SETTINGS,
      CONFIG.SHEETS.AUDIT_LOG
    ].forEach(function (name) {
      const sh = ss.getSheetByName(name);
      if (!sh) return;
      sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
      const prot = sh.protect().setDescription('OpsPilot 360 Protected Sheet: ' + name);
      restrictEditorsToOwner(prot, ownerEmail);
    });

    const empSh = ss.getSheetByName(CONFIG.SHEETS.EMPLOYEE_WORKSPACE);
    if (empSh) {
      empSh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
      const prot = empSh.protect().setDescription('Employee Workspace Protected (Single Submission Panel Open)');
      prot.setUnprotectedRanges([
        empSh.getRange('B3'),
        empSh.getRange('B6'),
        empSh.getRange('E6:I6')
      ]);
      restrictEditorsToOwner(prot, ownerEmail);
    }
  }

  function restrictEditorsToOwner(protection, ownerEmail) {
    try {
      if (protection.canDomainEdit()) {
        protection.setDomainEdit(false);
      }
      const currentEditors = protection.getEditors();
      if (currentEditors && currentEditors.length) {
        const toRemove = currentEditors.filter(function (u) {
          return SecurityService.normalizeEmail(u.getEmail()) !== ownerEmail;
        });
        if (toRemove.length) {
          protection.removeEditors(toRemove);
        }
      }
    } catch (ignore) {}
  }

  return {
    setupWorkbook: setupWorkbook,
    applyWorkbookProtections: applyWorkbookProtections,
    buildTaskMasterStatusFormula: buildTaskMasterStatusFormula
  };
})();
