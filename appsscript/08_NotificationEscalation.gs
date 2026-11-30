/**
 * @fileoverview Automated SLA Evaluation, Mock/Live Email Notification & Leadership Escalation Engine.
 *
 * Implements configurable, fully idempotent SLA stages:
 *  1. Deadline passed (+ grace): Marks Overdue and creates 1 Escalation Log row per Cycle ID.
 *  2. Same day after deadline (MGR_FIRST_ALERT_HOURS): 1st Manager Alert.
 *  3. Unresolved >= MGR_FOLLOWUP_HOURS (default 24h): Manager Follow-Up Notification.
 *  4. Missing Manager Ack >= MGR_ACK_ESCALATION_HOURS (default 24h): Leadership Escalation.
 *  5. Unresolved >= LEADERSHIP_ESCALATION_HOURS (default 48h): Leadership Escalation with Full History.
 *
 * TEST_MODE SAFETY:
 * - When TEST_MODE=TRUE (default), real emails are NEVER sent unless ALLOW_REAL_TEST_EMAILS=TRUE
 *   and a valid TEST_EMAIL_RECIPIENT is configured. Instead, notifications are safely recorded in
 *   Escalation Log (Delivery Mode = MOCK_TEST_LOGGED) and Audit Log.
 */

const NotificationEscalationService = (function () {
  function runScheduledAutomation(context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = ctx.systemActor
      ? SecurityService.getVerifiedActor({ allowSystemContext: true, systemActor: true })
      : SecurityService.getVerifiedActor(Object.assign({ spreadsheet: ss, allowEffectiveFallback: true }, ctx.actorContext || {}));

    if (!ctx.systemActor) {
      SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN, CONFIG.ROLES.MANAGER], 'Run Escalation Automation', ss);
    }

    return SecurityService.withScriptLock(function () {
      const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);

      // Step 1: Synchronize / repair recurring cycles before SLA checks
      const syncStats = TaskService.syncAndRepairCycles(ss, now);

      const settings = SettingsService.getAllSettings(ss);
      const graceMin = SettingsService.getNumberSetting('PENDING_GRACE_MINUTES', 0, 0, 1440, ss);
      const firstAlertHrs = SettingsService.getNumberSetting('MGR_FIRST_ALERT_HOURS', 0, 0, 72, ss);
      const followUpHrs = SettingsService.getNumberSetting('MGR_FOLLOWUP_HOURS', 24, 1, 168, ss);
      const leadershipUnresHrs = SettingsService.getNumberSetting('LEADERSHIP_ESCALATION_HOURS', 48, 1, 336, ss);
      const mgrAckEscHrs = SettingsService.getNumberSetting('MGR_ACK_ESCALATION_HOURS', 24, 1, 168, ss);

      const emailEnabled = SettingsService.getBooleanSetting('EMAIL_SENDING_ENABLED', true, ss);
      const isTestMode = SettingsService.getBooleanSetting('TEST_MODE', true, ss);
      const allowRealTestSend = SettingsService.getBooleanSetting('ALLOW_REAL_TEST_EMAILS', false, ss);
      const testRecipient = SecurityService.normalizeEmail(settings.TEST_EMAIL_RECIPIENT || '');
      const leadershipEmails = parseEmailList(settings.LEADERSHIP_EMAILS || '');
      const defaultManagerEmail = SecurityService.normalizeEmail(settings.DEFAULT_MANAGER_EMAIL || '');

      const tasks = TaskService.listAllTasks(ss, now);
      const escMap = loadEscalationMapByCycle(ss);
      const taskMasterSheet = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
      const escSheet = ss.getSheetByName(CONFIG.SHEETS.ESCALATION_LOG);

      const summary = {
        ok: true,
        evaluatedAt: DateRecurrenceEngine.formatIstDisplay(now),
        testMode: isTestMode,
        cyclesRepaired: syncStats.repaired,
        cyclesInitialized: syncStats.initialized,
        tasksChecked: tasks.length,
        overdueDetected: 0,
        escalationsCreated: 0,
        firstAlertsSent: 0,
        followUpsSent: 0,
        leadershipEscalationsSent: 0,
        emailsDispatched: 0,
        skippedDuplicates: 0
      };

      for (let i = 0; i < tasks.length; i++) {
        const task = tasks[i];
        if (!task.active || !task.currentDueAt || !task.currentCycleId) {
          continue;
        }

        const deadlineMs = task.currentDueAt.getTime() + (graceMin * 60 * 1000);
        if (now.getTime() <= deadlineMs) {
          continue;
        }

        summary.overdueDetected++;
        const hoursOverdue = Math.max(0, Math.round(DateRecurrenceEngine.hoursBetween(task.currentDueAt, now) * 100) / 100);

        let esc = escMap[task.currentCycleId];
        if (!esc) {
          esc = createEscalationRow(task, now, hoursOverdue, ss, escSheet);
          escMap[task.currentCycleId] = esc;
          summary.escalationsCreated++;
        } else {
          esc.overdueHours = hoursOverdue;
          escSheet.getRange(esc.rowNumber, SCHEMA.ESCALATION_COLS.OVERDUE_HOURS + 1).setValue(hoursOverdue);
        }

        if (esc.issueStatus === CONFIG.ISSUE_STATUS.RESOLVED) {
          continue;
        }

        const keysSet = parseKeySet(esc.notificationKeys);
        const mgrRecipient = task.managerEmail || defaultManagerEmail;

        // 1. Same-day First Manager Alert
        const alert1Key = 'ALERT1:' + task.currentCycleId;
        if (!keysSet[alert1Key] && hoursOverdue >= firstAlertHrs) {
          const dispatch1 = dispatchNotification({
            recipients: [mgrRecipient],
            cc: [],
            subject: '[Action Required] Task Overdue: ' + task.taskName + ' (' + task.employeeName + ')',
            stageLabel: 'First Manager Alert (Same Day Overdue)',
            requiredAction: 'Follow up with ' + task.employeeName + ' to ensure completion and acknowledge this alert in OpsPilot 360 Manager Console within ' + mgrAckEscHrs + ' hours.',
            task: task,
            escalation: esc,
            hoursOverdue: hoursOverdue,
            includeFullHistory: false,
            idempotencyKey: alert1Key,
            emailEnabled: emailEnabled,
            isTestMode: isTestMode,
            allowRealTestSend: allowRealTestSend,
            testRecipient: testRecipient,
            ctx: ctx,
            ss: ss,
            now: now
          });

          if (dispatch1.processed) {
            keysSet[alert1Key] = true;
            esc.firstAlertAt = now;
            if (esc.mgrAckStatus !== CONFIG.ACK_STATUS.ACKNOWLEDGED) {
              esc.issueStatus = CONFIG.ISSUE_STATUS.MGR_ALERTED;
            }
            esc.deliveryMode = dispatch1.deliveryMode;
            esc.notifiedRecipients = mergeRecipients(esc.notifiedRecipients, dispatch1.actualRecipients);
            esc.notificationKeys = Object.keys(keysSet).join(',');
            persistEscalationState(esc, escSheet);
            updateTaskNotificationState(task.rowNumber, CONFIG.NOTIFICATION_STATE.MGR_ALERT_SENT, taskMasterSheet);

            AuditService.log({
              actorEmail: actor.email,
              actorRole: actor.role,
              actionType: isTestMode ? 'MOCK_ALERT_LOGGED' : 'ALERT_SENT',
              targetEntity: task.currentCycleId,
              outcome: 'SUCCESS',
              details: '[' + dispatch1.deliveryMode + '] 1st Manager alert -> ' + dispatch1.actualRecipients.join(', ') + ' (' + alert1Key + ')'
            }, ss, now);

            summary.firstAlertsSent++;
            summary.emailsDispatched++;
          }
        } else if (keysSet[alert1Key]) {
          summary.skippedDuplicates++;
        }

        // 2. 24-Hour Unresolved Manager Follow-Up
        const follow24Key = 'FOLLOW24:' + task.currentCycleId;
        if (!keysSet[follow24Key] && hoursOverdue >= followUpHrs) {
          const dispatch2 = dispatchNotification({
            recipients: [mgrRecipient],
            cc: [],
            subject: '[24h Follow-Up] Task Still Unresolved: ' + task.taskName + ' (' + task.employeeName + ')',
            stageLabel: '24-Hour Unresolved Follow-Up Alert',
            requiredAction: 'Task has remained unresolved for ' + hoursOverdue.toFixed(1) + ' hours past deadline. Immediate intervention & Manager Acknowledgement required before Leadership escalation at ' + leadershipUnresHrs + 'h.',
            task: task,
            escalation: esc,
            hoursOverdue: hoursOverdue,
            includeFullHistory: true,
            idempotencyKey: follow24Key,
            emailEnabled: emailEnabled,
            isTestMode: isTestMode,
            allowRealTestSend: allowRealTestSend,
            testRecipient: testRecipient,
            ctx: ctx,
            ss: ss,
            now: now
          });

          if (dispatch2.processed) {
            keysSet[follow24Key] = true;
            esc.followup24hAt = now;
            if (esc.issueStatus !== CONFIG.ISSUE_STATUS.LEADERSHIP_ESCALATED && esc.mgrAckStatus !== CONFIG.ACK_STATUS.ACKNOWLEDGED) {
              esc.issueStatus = CONFIG.ISSUE_STATUS.FOLLOWUP_24H_SENT;
            }
            esc.deliveryMode = dispatch2.deliveryMode;
            esc.notifiedRecipients = mergeRecipients(esc.notifiedRecipients, dispatch2.actualRecipients);
            esc.notificationKeys = Object.keys(keysSet).join(',');
            persistEscalationState(esc, escSheet);
            updateTaskNotificationState(task.rowNumber, CONFIG.NOTIFICATION_STATE.MGR_FOLLOWUP_SENT, taskMasterSheet);

            AuditService.log({
              actorEmail: actor.email,
              actorRole: actor.role,
              actionType: isTestMode ? 'MOCK_FOLLOWUP_LOGGED' : 'FOLLOWUP_SENT',
              targetEntity: task.currentCycleId,
              outcome: 'SUCCESS',
              details: '[' + dispatch2.deliveryMode + '] 24h follow-up -> ' + dispatch2.actualRecipients.join(', ') + ' (' + follow24Key + ')'
            }, ss, now);

            summary.followUpsSent++;
            summary.emailsDispatched++;
          }
        } else if (keysSet[follow24Key]) {
          summary.skippedDuplicates++;
        }

        // 3. Leadership Escalation Checks (missing 24h Manager Ack AND/OR 48h Unresolved)
        const ackMissingKey = 'ESC_MGRACK24:' + task.currentCycleId;
        const unres48Key = 'ESC_UNRES48:' + task.currentCycleId;

        const missingAckDue = Boolean(
          !keysSet[ackMissingKey] &&
          esc.mgrAckStatus !== CONFIG.ACK_STATUS.ACKNOWLEDGED &&
          esc.firstAlertAt &&
          DateRecurrenceEngine.hoursBetween(esc.firstAlertAt, now) >= mgrAckEscHrs
        );

        const unresolved48Due = Boolean(
          !keysSet[unres48Key] &&
          hoursOverdue >= leadershipUnresHrs
        );

        if (missingAckDue || unresolved48Due) {
          const triggeredReasons = [];
          const keysToAdd = [];
          if (missingAckDue) {
            triggeredReasons.push('MISSING_MGR_ACK_' + mgrAckEscHrs + 'H');
            keysToAdd.push(ackMissingKey);
          }
          if (unresolved48Due) {
            triggeredReasons.push('UNRESOLVED_' + leadershipUnresHrs + 'H');
            keysToAdd.push(unres48Key);
          }

          const dispatchEsc = dispatchNotification({
            recipients: leadershipEmails.length ? leadershipEmails : [mgrRecipient],
            cc: mgrRecipient ? [mgrRecipient] : [],
            subject: '[LEADERSHIP ESCALATION] ' + task.taskName + ' (' + task.employeeName + ') — ' + triggeredReasons.join(' + '),
            stageLabel: 'Leadership Escalation (' + triggeredReasons.join(' & ') + ')',
            requiredAction: 'Leadership review required. Inspect complete issue & acknowledgement history below and direct remediation.',
            task: task,
            escalation: esc,
            hoursOverdue: hoursOverdue,
            includeFullHistory: true,
            idempotencyKey: keysToAdd.join('+'),
            emailEnabled: emailEnabled,
            isTestMode: isTestMode,
            allowRealTestSend: allowRealTestSend,
            testRecipient: testRecipient,
            ctx: ctx,
            ss: ss,
            now: now
          });

          if (dispatchEsc.processed) {
            keysToAdd.forEach(function (k) { keysSet[k] = true; });
            if (!esc.leadershipEscAt) {
              esc.leadershipEscAt = now;
            }
            esc.escalationReason = mergeReasonString(esc.escalationReason, triggeredReasons);
            esc.issueStatus = CONFIG.ISSUE_STATUS.LEADERSHIP_ESCALATED;
            esc.deliveryMode = dispatchEsc.deliveryMode;
            esc.notifiedRecipients = mergeRecipients(esc.notifiedRecipients, dispatchEsc.actualRecipients);
            esc.notificationKeys = Object.keys(keysSet).join(',');
            persistEscalationState(esc, escSheet);
            updateTaskNotificationState(task.rowNumber, CONFIG.NOTIFICATION_STATE.LEADERSHIP_ESCALATED, taskMasterSheet);

            AuditService.log({
              actorEmail: actor.email,
              actorRole: actor.role,
              actionType: isTestMode ? 'MOCK_LEADERSHIP_ESCALATION_LOGGED' : 'LEADERSHIP_ESCALATED',
              targetEntity: task.currentCycleId,
              outcome: 'SUCCESS',
              details: '[' + dispatchEsc.deliveryMode + '] Escalated (' + triggeredReasons.join(', ') + ') -> ' + dispatchEsc.actualRecipients.join(', ')
            }, ss, now);

            summary.leadershipEscalationsSent++;
            summary.emailsDispatched++;
          }
        }
      }

      if (!ctx.skipHeartbeatUpdate) {
        SettingsService.setSetting('TRIGGER_HEARTBEAT_LAST', DateRecurrenceEngine.formatIstTimestamp(now), ss);
      }

      return summary;
    });
  }

  function resolveEscalationOnCompletion(cycleId, resolvedAt, note, ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.ESCALATION_LOG);
    if (!sh || sh.getLastRow() < SCHEMA.ESCALATION_START_ROW) {
      return;
    }
    const map = loadEscalationMapByCycle(ss);
    const esc = map[cycleId];
    if (!esc || esc.issueStatus === CONFIG.ISSUE_STATUS.RESOLVED) {
      return;
    }
    sh.getRange(esc.rowNumber, SCHEMA.ESCALATION_COLS.ISSUE_STATUS + 1).setValue(CONFIG.ISSUE_STATUS.RESOLVED);
    sh.getRange(esc.rowNumber, SCHEMA.ESCALATION_COLS.RESOLVED_AT + 1, 1, 2).setValues([[
      resolvedAt,
      SecurityService.sanitizeForSheet(note)
    ]]);
    sh.getRange(esc.rowNumber, SCHEMA.ESCALATION_COLS.RESOLVED_AT + 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }

  /**
   * Logs a rejected completion into Escalation Log so the rework obligation is visible
   * to both the Manager and Employee until valid proof is submitted.
   */
  function logRejectedCompletionIssue(compRecord, managerEmail, remarks, now, ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.ESCALATION_LOG);
    const map = loadEscalationMapByCycle(ss);
    const key = compRecord.cycleId + ':REJ';
    const existing = map[compRecord.cycleId];
    if (existing) {
      sh.getRange(existing.rowNumber, SCHEMA.ESCALATION_COLS.ISSUE_STATUS + 1).setValue(CONFIG.ISSUE_STATUS.COMPLETION_REJECTED);
      sh.getRange(existing.rowNumber, SCHEMA.ESCALATION_COLS.ESCALATION_REASON + 1).setValue('COMPLETION_REJECTED_REWORK');
      sh.getRange(existing.rowNumber, SCHEMA.ESCALATION_COLS.MGR_COMMENTS + 1, 1, 2).setValues([[
        SecurityService.sanitizeForSheet('Rejected ' + compRecord.completionId + ': ' + remarks),
        SecurityService.sanitizeForSheet('Rejected completion; rework requested by ' + managerEmail)
      ]]);
      return existing.escalationId;
    }

    const escId = SettingsService.nextSequenceId(
      CONFIG.PROP_KEYS.SEQ_ESCALATION,
      'ESC-',
      5,
      ss,
      CONFIG.SHEETS.ESCALATION_LOG,
      SCHEMA.ESCALATION_START_ROW
    );
    const writeRow = Math.max(SCHEMA.ESCALATION_START_ROW, sh.getLastRow() + 1);
    const task = TaskService.getTaskById(compRecord.taskId, ss, now);
    sh.getRange(writeRow, 1, 1, 26).setValues([[
      escId, compRecord.taskId, compRecord.taskName, compRecord.priority || CONFIG.PRIORITIES.MEDIUM,
      compRecord.cycleId, compRecord.employeeName, compRecord.employeeEmail,
      task ? task.managerEmail : managerEmail, now, now,
      CONFIG.ISSUE_STATUS.COMPLETION_REJECTED, 0, '', '', '', 'COMPLETION_REJECTED_REWORK',
      CONFIG.ACK_STATUS.ACKNOWLEDGED, managerEmail, now,
      SecurityService.sanitizeForSheet('Rejected ' + compRecord.completionId + ': ' + remarks),
      'Manager rejected submitted completion; employee rework required',
      '', '', CONFIG.DELIVERY_MODE.MOCK_TEST_LOGGED, compRecord.employeeEmail, key
    ]]);
    sh.getRange(writeRow, 9, 1, 2).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    sh.getRange(writeRow, 19).setNumberFormat('yyyy-mm-dd hh:mm:ss');
    return escId;
  }

  function loadEscalationMapByCycle(ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.ESCALATION_LOG);
    const map = {};
    if (!sh || sh.getLastRow() < SCHEMA.ESCALATION_START_ROW) {
      return map;
    }
    const numRows = sh.getLastRow() - SCHEMA.ESCALATION_START_ROW + 1;
    const rows = sh.getRange(SCHEMA.ESCALATION_START_ROW, 1, numRows, 26).getValues();
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const cycleId = String(r[SCHEMA.ESCALATION_COLS.CYCLE_ID] || '').trim();
      if (!cycleId) continue;

      map[cycleId] = {
        rowNumber: SCHEMA.ESCALATION_START_ROW + i,
        escalationId: String(r[SCHEMA.ESCALATION_COLS.ESCALATION_ID] || '').trim(),
        taskId: String(r[SCHEMA.ESCALATION_COLS.TASK_ID] || '').trim(),
        taskName: String(r[SCHEMA.ESCALATION_COLS.TASK_NAME] || '').trim(),
        priority: String(r[SCHEMA.ESCALATION_COLS.PRIORITY] || CONFIG.PRIORITIES.MEDIUM).trim(),
        cycleId: cycleId,
        employeeName: String(r[SCHEMA.ESCALATION_COLS.EMPLOYEE_NAME] || '').trim(),
        employeeEmail: SecurityService.normalizeEmail(r[SCHEMA.ESCALATION_COLS.EMPLOYEE_EMAIL]),
        managerEmail: SecurityService.normalizeEmail(r[SCHEMA.ESCALATION_COLS.MANAGER_EMAIL]),
        dueAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.ESCALATION_COLS.DUE_AT]),
        detectedAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.ESCALATION_COLS.DETECTED_AT]),
        issueStatus: String(r[SCHEMA.ESCALATION_COLS.ISSUE_STATUS] || '').trim(),
        overdueHours: Number(r[SCHEMA.ESCALATION_COLS.OVERDUE_HOURS] || 0),
        firstAlertAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.ESCALATION_COLS.FIRST_ALERT_AT]),
        followup24hAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.ESCALATION_COLS.FOLLOWUP_24H_AT]),
        leadershipEscAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.ESCALATION_COLS.LEADERSHIP_ESC_AT]),
        escalationReason: String(r[SCHEMA.ESCALATION_COLS.ESCALATION_REASON] || '').trim(),
        mgrAckStatus: String(r[SCHEMA.ESCALATION_COLS.MGR_ACK_STATUS] || CONFIG.ACK_STATUS.PENDING).trim(),
        mgrAckBy: String(r[SCHEMA.ESCALATION_COLS.MGR_ACK_BY] || '').trim(),
        mgrAckAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.ESCALATION_COLS.MGR_ACK_AT]),
        mgrComments: String(r[SCHEMA.ESCALATION_COLS.MGR_COMMENTS] || '').trim(),
        actionTaken: String(r[SCHEMA.ESCALATION_COLS.ACTION_TAKEN] || '').trim(),
        resolvedAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.ESCALATION_COLS.RESOLVED_AT]),
        resolutionNote: String(r[SCHEMA.ESCALATION_COLS.RESOLUTION_NOTE] || '').trim(),
        deliveryMode: String(r[SCHEMA.ESCALATION_COLS.DELIVERY_MODE] || '').trim(),
        notifiedRecipients: String(r[SCHEMA.ESCALATION_COLS.NOTIFIED_RECIPIENTS] || '').trim(),
        notificationKeys: String(r[SCHEMA.ESCALATION_COLS.NOTIFICATION_KEYS] || '').trim()
      };
    }
    return map;
  }

  function createEscalationRow(task, detectedAt, hoursOverdue, ss, escSheet) {
    const escId = SettingsService.nextSequenceId(
      CONFIG.PROP_KEYS.SEQ_ESCALATION,
      'ESC-',
      5,
      ss,
      CONFIG.SHEETS.ESCALATION_LOG,
      SCHEMA.ESCALATION_START_ROW
    );
    const writeRow = Math.max(SCHEMA.ESCALATION_START_ROW, escSheet.getLastRow() + 1);
    const rowData = [
      escId, task.taskId, task.taskName, task.priority, task.currentCycleId, task.employeeName,
      task.employeeEmail, task.managerEmail, task.currentDueAt, detectedAt,
      CONFIG.ISSUE_STATUS.PENDING_ALERT, hoursOverdue, '', '', '', '',
      CONFIG.ACK_STATUS.PENDING, '', '', '', '', '', '', '', '', ''
    ];
    escSheet.getRange(writeRow, 1, 1, 26).setValues([rowData]);
    escSheet.getRange(writeRow, 9, 1, 2).setNumberFormat('yyyy-mm-dd hh:mm:ss');

    return {
      rowNumber: writeRow,
      escalationId: escId,
      taskId: task.taskId,
      taskName: task.taskName,
      priority: task.priority,
      cycleId: task.currentCycleId,
      employeeName: task.employeeName,
      employeeEmail: task.employeeEmail,
      managerEmail: task.managerEmail,
      dueAt: task.currentDueAt,
      detectedAt: detectedAt,
      issueStatus: CONFIG.ISSUE_STATUS.PENDING_ALERT,
      overdueHours: hoursOverdue,
      firstAlertAt: null,
      followup24hAt: null,
      leadershipEscAt: null,
      escalationReason: '',
      mgrAckStatus: CONFIG.ACK_STATUS.PENDING,
      mgrAckBy: '',
      mgrAckAt: null,
      mgrComments: '',
      actionTaken: '',
      resolvedAt: null,
      resolutionNote: '',
      deliveryMode: '',
      notifiedRecipients: '',
      notificationKeys: ''
    };
  }

  function persistEscalationState(esc, escSheet) {
    escSheet.getRange(esc.rowNumber, SCHEMA.ESCALATION_COLS.ISSUE_STATUS + 1, 1, 6).setValues([[
      esc.issueStatus,
      esc.overdueHours,
      esc.firstAlertAt || '',
      esc.followup24hAt || '',
      esc.leadershipEscAt || '',
      esc.escalationReason
    ]]);
    escSheet.getRange(esc.rowNumber, SCHEMA.ESCALATION_COLS.DELIVERY_MODE + 1, 1, 3).setValues([[
      esc.deliveryMode,
      esc.notifiedRecipients,
      esc.notificationKeys
    ]]);
  }

  function updateTaskNotificationState(rowNumber, state, taskMasterSheet) {
    taskMasterSheet.getRange(rowNumber, SCHEMA.TASK_COLS.NOTIFICATION_STATE + 1).setValue(state);
  }

  function dispatchNotification(params) {
    const cleanTo = uniqueValidEmails(params.recipients);
    const cleanCc = uniqueValidEmails(params.cc || []).filter(function (e) { return cleanTo.indexOf(e) === -1; });
    const intendedAll = uniqueValidEmails(cleanTo.concat(cleanCc));
    if (!cleanTo.length) {
      return { processed: false, deliveryMode: CONFIG.DELIVERY_MODE.FAILED, actualRecipients: [] };
    }

    const esc = params.escalation;
    const task = params.task;
    const ssUrl = getSafeSpreadsheetUrl(params.ss);
    const webAppUrl = SettingsService.getSetting('WEB_APP_URL', params.ss);
    const portalLink = webAppUrl || ssUrl;

    const ticketOrProof = task.lastProofRef
      ? task.lastProofRef
      : (task.requiresTicketId ? 'None submitted yet (Ticket ID & Proof Pending)' : 'Daily WhatsApp Confirmation & Update Ref Pending');

    const dueStr = task.currentDueDisplay || DateRecurrenceEngine.formatIstDisplay(task.currentDueAt);
    const statusLabel = esc.issueStatus + ' (' + params.hoursOverdue.toFixed(1) + 'h overdue)';

    let historyHtml = '';
    let historyText = '';
    if (params.includeFullHistory) {
      const firstAlertStr = esc.firstAlertAt ? DateRecurrenceEngine.formatIstDisplay(esc.firstAlertAt) : 'Not sent';
      const followStr = esc.followup24hAt ? DateRecurrenceEngine.formatIstDisplay(esc.followup24hAt) : 'Not sent';
      const ackAtStr = esc.mgrAckAt ? DateRecurrenceEngine.formatIstDisplay(esc.mgrAckAt) : 'Pending';
      historyHtml =
        '<h3 style="color:#1B365D;margin-top:18px;">Complete Issue &amp; Acknowledgement History</h3>' +
        '<table style="border-collapse:collapse;width:100%;font-size:13px;">' +
        rowHtml('Escalation ID', esc.escalationId) +
        rowHtml('Detected At', DateRecurrenceEngine.formatIstDisplay(esc.detectedAt)) +
        rowHtml('1st Manager Alert', firstAlertStr) +
        rowHtml('24h Follow-Up', followStr) +
        rowHtml('Manager Ack Status', esc.mgrAckStatus) +
        rowHtml('Manager Ack By / At', (esc.mgrAckBy || 'N/A') + ' (' + ackAtStr + ')') +
        rowHtml('Manager Comments', esc.mgrComments || 'None recorded') +
        rowHtml('Action Taken', esc.actionTaken || 'None recorded') +
        rowHtml('Last Verification', task.lastVerificationStatus || 'N/A') +
        rowHtml('Last Task Completion', task.lastCompletedDisplay || 'No prior completion recorded') +
        '</table>';

      historyText =
        '\n--- Complete Issue History ---\n' +
        'Escalation ID: ' + esc.escalationId + '\n' +
        'Detected At: ' + DateRecurrenceEngine.formatIstDisplay(esc.detectedAt) + '\n' +
        '1st Manager Alert: ' + firstAlertStr + '\n' +
        '24h Follow-Up: ' + followStr + '\n' +
        'Manager Ack Status: ' + esc.mgrAckStatus + '\n' +
        'Manager Ack By: ' + (esc.mgrAckBy || 'N/A') + ' (' + ackAtStr + ')\n' +
        'Manager Comments: ' + (esc.mgrComments || 'None recorded') + '\n' +
        'Action Taken: ' + (esc.actionTaken || 'None recorded') + '\n';
    }

    const prefix = params.isTestMode ? '[TEST MODE] ' : '';
    const fullSubject = prefix + params.subject;
    const htmlBody =
      '<div style="font-family:Arial,sans-serif;color:#1E293B;max-width:660px;border:1px solid #CBD5E1;border-radius:8px;overflow:hidden;">' +
      '<div style="background:#1B365D;color:#FFFFFF;padding:16px 20px;">' +
      '<div style="font-size:12px;letter-spacing:1px;opacity:0.85;">OPSPILOT 360 — ALLO INNOWARE</div>' +
      '<div style="font-size:18px;font-weight:bold;margin-top:4px;">' + SecurityService.escapeHtml(params.stageLabel) + '</div>' +
      '</div>' +
      '<div style="padding:20px;">' +
      (params.isTestMode ? '<div style="background:#FEF9C3;color:#854D0E;padding:8px 12px;border-radius:4px;margin-bottom:12px;font-weight:bold;">TEST MODE ACTIVE — Mock notification logged safely (intended recipients: ' + SecurityService.escapeHtml(intendedAll.join(', ')) + ')</div>' : '') +
      '<table style="border-collapse:collapse;width:100%;font-size:14px;">' +
      rowHtml('Employee Name', task.employeeName + ' (' + task.employeeEmail + ')') +
      rowHtml('Task Name', task.taskName + ' [' + task.taskId + ' / ' + task.currentCycleId + ']') +
      rowHtml('Priority', task.priority) +
      rowHtml('Due Date (IST)', dueStr) +
      rowHtml('Current Status', statusLabel) +
      rowHtml('Ticket ID / Proof', ticketOrProof) +
      rowHtml('Required Manager Action', params.requiredAction) +
      '</table>' +
      historyHtml +
      (portalLink ? '<p style="margin-top:20px;"><a href="' + SecurityService.escapeHtml(portalLink) + '" style="background:#0D9488;color:#FFFFFF;padding:10px 16px;text-decoration:none;border-radius:5px;font-weight:bold;display:inline-block;">Open OpsPilot 360 Console</a></p>' : '') +
      '<p style="font-size:11px;color:#64748B;margin-top:20px;">Idempotency Key: ' + SecurityService.escapeHtml(params.idempotencyKey) + ' | Timezone: Asia/Kolkata</p>' +
      '</div></div>';

    const textBody =
      'OPSPILOT 360 — ALLO INNOWARE\n' +
      params.stageLabel + '\n\n' +
      'Employee Name: ' + task.employeeName + ' (' + task.employeeEmail + ')\n' +
      'Task Name: ' + task.taskName + ' [' + task.taskId + ' / ' + task.currentCycleId + ']\n' +
      'Priority: ' + task.priority + '\n' +
      'Due Date: ' + dueStr + '\n' +
      'Current Status: ' + statusLabel + '\n' +
      'Ticket ID / Proof: ' + ticketOrProof + '\n' +
      'Required Manager Action: ' + params.requiredAction + '\n' +
      historyText +
      '\nIdempotency Key: ' + params.idempotencyKey;

    if (!params.emailEnabled) {
      AuditService.log({
        actorEmail: 'SYSTEM',
        actorRole: CONFIG.ROLES.SYSTEM,
        actionType: 'EMAIL_SUPPRESSED',
        targetEntity: task.currentCycleId,
        outcome: 'SKIPPED',
        details: 'EMAIL_SENDING_ENABLED=FALSE; suppressed ' + params.idempotencyKey
      }, params.ss, params.now);
      return { processed: false, deliveryMode: CONFIG.DELIVERY_MODE.SUPPRESSED, actualRecipients: [] };
    }

    let deliveryMode = CONFIG.DELIVERY_MODE.MOCK_TEST_LOGGED;
    let actualRecipients = intendedAll;

    if (params.isTestMode) {
      // Safe Mock Notification Log by default — NEVER send real emails during testing unless explicitly opted in
      deliveryMode = CONFIG.DELIVERY_MODE.MOCK_TEST_LOGGED;
      if (params.allowRealTestSend && params.testRecipient && SecurityService.isValidEmail(params.testRecipient) && !params.ctx.isTestSandbox) {
        if (MailApp.getRemainingDailyQuota() >= 1) {
          MailApp.sendEmail({
            to: params.testRecipient,
            subject: fullSubject,
            body: textBody,
            htmlBody: htmlBody,
            name: 'OpsPilot 360 (TEST)'
          });
          actualRecipients = [params.testRecipient];
        }
      }
    } else {
      if (MailApp.getRemainingDailyQuota() < 1) {
        AuditService.log({
          actorEmail: 'SYSTEM',
          actorRole: CONFIG.ROLES.SYSTEM,
          actionType: 'MAIL_QUOTA_EXHAUSTED',
          targetEntity: task.currentCycleId,
          outcome: 'ERROR',
          details: 'Daily MailApp quota exhausted while sending ' + params.idempotencyKey
        }, params.ss, params.now);
        return { processed: false, deliveryMode: CONFIG.DELIVERY_MODE.FAILED, actualRecipients: [] };
      }

      const mailOpts = {
        to: cleanTo.join(','),
        subject: fullSubject,
        body: textBody,
        htmlBody: htmlBody,
        name: 'OpsPilot 360 — Allo Innoware'
      };
      if (cleanCc.length) {
        mailOpts.cc = cleanCc.join(',');
      }
      MailApp.sendEmail(mailOpts);
      deliveryMode = CONFIG.DELIVERY_MODE.SENT;
    }

    if (Array.isArray(params.ctx.emailOutboxSpy)) {
      params.ctx.emailOutboxSpy.push({
        to: cleanTo.join(','),
        cc: cleanCc.join(','),
        intendedRecipients: intendedAll,
        subject: fullSubject,
        htmlBody: htmlBody,
        textBody: textBody,
        idempotencyKey: params.idempotencyKey,
        stageLabel: params.stageLabel,
        deliveryMode: deliveryMode
      });
    }

    return {
      processed: true,
      deliveryMode: deliveryMode,
      actualRecipients: actualRecipients
    };
  }

  function rowHtml(label, value) {
    return '<tr>' +
      '<td style="padding:7px 10px;border:1px solid #E2E8F0;background:#F8FAFC;font-weight:bold;width:36%;">' + SecurityService.escapeHtml(label) + '</td>' +
      '<td style="padding:7px 10px;border:1px solid #E2E8F0;">' + SecurityService.escapeHtml(value) + '</td>' +
      '</tr>';
  }

  function getSafeSpreadsheetUrl(ss) {
    try { return ss.getUrl(); } catch (err) { return ''; }
  }

  function parseEmailList(raw) {
    return uniqueValidEmails(String(raw || '').split(/[,;\s]+/));
  }

  function uniqueValidEmails(arr) {
    const seen = {};
    const out = [];
    (arr || []).forEach(function (em) {
      const clean = SecurityService.normalizeEmail(em);
      if (clean && SecurityService.isValidEmail(clean) && !seen[clean]) {
        seen[clean] = true;
        out.push(clean);
      }
    });
    return out;
  }

  function parseKeySet(raw) {
    const set = {};
    String(raw || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean).forEach(function (k) {
      set[k] = true;
    });
    return set;
  }

  function mergeRecipients(existingStr, newArr) {
    return uniqueValidEmails(String(existingStr || '').split(',').concat(newArr || [])).join(', ');
  }

  function mergeReasonString(existing, addedArr) {
    const set = {};
    String(existing || '').split('+').map(function (s) { return s.trim(); }).filter(Boolean).forEach(function (r) {
      set[r] = true;
    });
    (addedArr || []).forEach(function (r) { set[r] = true; });
    return Object.keys(set).join('+');
  }

  return {
    runScheduledAutomation: runScheduledAutomation,
    resolveEscalationOnCompletion: resolveEscalationOnCompletion,
    logRejectedCompletionIssue: logRejectedCompletionIssue,
    loadEscalationMapByCycle: loadEscalationMapByCycle
  };
})();
