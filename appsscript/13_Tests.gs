/**
 * @fileoverview Comprehensive Automated Test Suite for OpsPilot 360 (Allo Innoware).
 *
 * Covers all 8 required assignment scenarios PLUS extended QA scenarios:
 *  1. Recurring Cycle Next Generation (7-day, plus 15-day & 30-day verification)
 *  2. Single-Point Completion, RBAC, & Duplicate Submission Prevention
 *  3. Daily Task Without Ticket ID (requires WhatsApp confirmation + proof/update ref; weekend skip)
 *  4. Same-Day Manager Alert (safe mock log in TEST_MODE)
 *  5. Manager Action / Acknowledgement & Completion Verification (Approve / Reject)
 *  6. Leadership Escalation (24h Missing Ack & 48h Unresolved with Full History)
 *  7. SLA Timing Logic & Configurability + Holiday Skip
 *  8. Idempotency: No Duplicate Tasks, Cycles, Escalations, or Alerts After Repeated Runs
 *  9. Extended QA: Invalid Inputs, Empty Fields, Bad Task IDs, Formula Injection Sanitization,
 *     Submission Token Deduplication, Multi-Employee Pending Task Report & Dashboard Accuracy
 * 10. Identity & Personal Gmail Security Matrix: Missing Identity (Fail Closed), Unregistered Users,
 *     Inactive Users, Unauthorized Roles, and Personal Gmail Owner/Collaborator Container Access
 * 11. Manager Data Isolation & Cross-Manager RBAC (Escalations, Completions, Tasks, Verify, Ack)
 * 12. Strict Boolean Task Handling ('TRUE', 'FALSE', '1', '0')
 * 13. Recurring Cycle Duplicate & Max Collision-Retry Limit Protection
 * 14. Server-Side Task Due Date Validation (Invalid, Rolled-Over & Empty Dates)
 * 15. Trigger Ownership Safety & Exact Handler Health Checks
 * 16. Settings Allowlist & Atomic Batch Type/Bounds Validation
 * 17. Sequence Concurrency, Re-Entrant Locking & Append-Only Audit Fallback Resilience
 */

const TestSuite = (function () {
  function runAllTests(options) {
    const opts = options || {};
    const cleanupAfter = opts.cleanupAfter !== false;
    const sendRealTestEmails = opts.sendRealTestEmails === true;
    const writeSheetReport = opts.writeSheetReport === true;

    const prodSs = SpreadsheetApp.getActiveSpreadsheet();
    const configuredTestRecipient = prodSs ? SettingsService.getSetting('TEST_EMAIL_RECIPIENT', prodSs) : '';

    const sandboxName = '[TEST] OpsPilot 360 Sandbox ' + DateRecurrenceEngine.formatIstTimestamp(new Date());
    const sandboxSs = SpreadsheetApp.create(sandboxName);
    const sandboxId = sandboxSs.getId();
    const outboxSpy = [];
    const results = [];

    try {
      SheetSetupService.setupWorkbook({
        ss: sandboxSs,
        skipProtections: false,
        skipCharts: true,
        isTestSandbox: true
      });

      SettingsService.setSetting('TEST_MODE', 'TRUE', sandboxSs);
      SettingsService.setSetting('ALLOW_REAL_TEST_EMAILS', sendRealTestEmails ? 'TRUE' : 'FALSE', sandboxSs);
      SettingsService.setSetting('SIMULATED_NOW_ISO', '2026-12-01T10:00:00+05:30', sandboxSs);
      if (configuredTestRecipient && SecurityService.isValidEmail(configuredTestRecipient)) {
        SettingsService.setSetting('TEST_EMAIL_RECIPIENT', configuredTestRecipient, sandboxSs);
      }

      resetBaselineTaskDates(sandboxSs);

      results.push(runScenario1_Recurring7DayNextCycle(sandboxSs));
      results.push(runScenario2_SingleLocationAndDuplicateGuard(sandboxSs));
      results.push(runScenario3_DailyTaskWithoutTicketId(sandboxSs));
      results.push(runScenario4_SameDayManagerAlert(sandboxSs, outboxSpy, sendRealTestEmails));
      results.push(runScenario5_ManagerAcknowledgementAndVerification(sandboxSs));
      results.push(runScenario6_LeadershipEscalation(sandboxSs, outboxSpy, sendRealTestEmails));
      results.push(runScenario7_SlaTimingAndNotificationControl(sandboxSs, outboxSpy, sendRealTestEmails));
      results.push(runScenario8_NoDuplicatesAfterRepeatedRuns(sandboxSs, outboxSpy, sendRealTestEmails));
      results.push(runScenario9_ExtendedQaValidationAndReports(sandboxSs));
      results.push(runScenario10_IdentityAndPersonalGmailSecurity(sandboxSs));
      results.push(runScenario11_ManagerDataIsolation(sandboxSs, outboxSpy));
      results.push(runScenario12_BooleanTaskHandling(sandboxSs));
      results.push(runScenario13_CycleCollisionProtection(sandboxSs));
      results.push(runScenario14_TaskDateValidation(sandboxSs));
      results.push(runScenario15_TriggerOwnershipSafety(sandboxSs));
      results.push(runScenario16_SettingsValidation(sandboxSs));
      results.push(runScenario17_SequenceAndAuditResilience(sandboxSs));
    } finally {
      if (cleanupAfter) {
        try { DriveApp.getFileById(sandboxId).setTrashed(true); } catch (ignore) {}
      }
    }

    const passedCount = results.filter(function (r) { return r.passed; }).length;
    if (writeSheetReport && prodSs) {
      writeTestResultsSheet(prodSs, results);
    }

    return {
      ok: passedCount === results.length,
      passedCount: passedCount,
      totalCount: results.length,
      sandboxId: sandboxId,
      cleanedUp: cleanupAfter,
      emailsCapturedInSpy: outboxSpy.length,
      results: results
    };
  }

  function resetBaselineTaskDates(ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
    const baseStart = DateRecurrenceEngine.buildIstDate(2026, 12, 1, 9, 0, 0);
    sh.getRange(5, SCHEMA.TASK_COLS.CYCLE_START_DATE + 1, 1, 2).setValues([[baseStart, DateRecurrenceEngine.buildIstDate(2026, 12, 4, 18, 0, 0)]]);
    sh.getRange(6, SCHEMA.TASK_COLS.CYCLE_START_DATE + 1, 1, 2).setValues([[baseStart, DateRecurrenceEngine.buildIstDate(2026, 12, 8, 18, 0, 0)]]);
    sh.getRange(7, SCHEMA.TASK_COLS.CYCLE_START_DATE + 1, 1, 2).setValues([[baseStart, DateRecurrenceEngine.buildIstDate(2026, 12, 16, 18, 0, 0)]]);
    sh.getRange(8, SCHEMA.TASK_COLS.CYCLE_START_DATE + 1, 1, 2).setValues([[baseStart, DateRecurrenceEngine.buildIstDate(2026, 12, 31, 18, 0, 0)]]);
    SpreadsheetApp.flush();
  }

  function makeActorCtx(email, ss, nowDate) {
    return { spreadsheet: ss, isTestSandbox: true, testActorOverride: email, nowOverride: nowDate };
  }

  function assert(condition, msg) {
    if (!condition) throw new Error('Assertion failed: ' + msg);
  }

  function runScenario1_Recurring7DayNextCycle(ss) {
    const name = '1. Recurring Cycle Next Generation (7-day)';
    try {
      const compTime = DateRecurrenceEngine.buildIstDate(2026, 12, 8, 16, 0, 0);
      const before = TaskService.getTaskById('TSK-002', ss, compTime);
      assert(before && before.currentCycleId === 'TSK-002-C0001', 'Initial cycle should be TSK-002-C0001');
      assert(before.priority === CONFIG.PRIORITIES.HIGH, 'Priority should be High');

      const res = CompletionService.submitCompletion(
        {
          taskId: 'TSK-002',
          cycleId: 'TSK-002-C0001',
          ticketId: 'PORTAL-A-7001',
          proofRef: 'Weekly reconciliation screenshot verified',
          remarks: 'Balanced all ledger entries',
          submissionToken: 'tok-scen-001',
          channel: 'WEB_APP'
        },
        makeActorCtx('employee.b@opspilot360.test.local', ss, compTime)
      );

      assert(res.ok === true, 'Completion must succeed');
      assert(res.nextCycleId === 'TSK-002-C0002', 'Next cycle must be TSK-002-C0002');
      assert(res.timeliness === 'On Time', 'Must be marked On Time');

      const after = TaskService.getTaskById('TSK-002', ss, compTime);
      assert(after.currentCycleId === 'TSK-002-C0002' && after.cycleNumber === 2, 'Task Master must advance to C0002');
      assert(DateRecurrenceEngine.getIstDateKey(after.currentDueAt) === '2026-12-15', 'Next due date must be +7 days (2026-12-15)');
      assert(TaskService.listAllTasks(ss, compTime).filter(function (t) { return t.taskId === 'TSK-002'; }).length === 1, 'No duplicate TSK-002 rows');

      return {
        scenario: name,
        passed: true,
        expected: 'Closes TSK-002-C0001, creates TSK-002-C0002 due 2026-12-15 18:00 IST with 0 duplicates',
        actual: 'Closed ' + res.closedCycleId + ', generated ' + after.currentCycleId + ' due ' + after.currentDueDisplay
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Next 7-day cycle generated', actual: err.message };
    }
  }

  function runScenario2_SingleLocationAndDuplicateGuard(ss) {
    const name = '2. Single-Point Completion, RBAC & Duplicate Prevention';
    try {
      const now = DateRecurrenceEngine.buildIstDate(2026, 12, 8, 16, 10, 0);

      let bypassBlocked = false;
      try {
        CompletionService.submitCompletion(
          { taskId: 'TSK-002', ticketId: 'PORTAL-A-7002', proofRef: 'x', channel: 'BYPASS_DIRECT' },
          makeActorCtx('employee.b@opspilot360.test.local', ss, now)
        );
      } catch (e) { bypassBlocked = e.publicCode === 'INVALID_CHANNEL'; }
      assert(bypassBlocked, 'Unauthorized submission channel must be blocked');

      let crossUserBlocked = false;
      try {
        CompletionService.submitCompletion(
          { taskId: 'TSK-002', ticketId: 'PORTAL-A-7002', proofRef: 'x', channel: 'WEB_APP' },
          makeActorCtx('employee.a@opspilot360.test.local', ss, now)
        );
      } catch (e) { crossUserBlocked = e.publicCode === 'FORBIDDEN_TASK_OWNER'; }
      assert(crossUserBlocked, 'Cross-employee completion must be rejected');

      let dupCycleBlocked = false;
      try {
        CompletionService.submitCompletion(
          { taskId: 'TSK-002', cycleId: 'TSK-002-C0001', ticketId: 'PORTAL-A-7001', proofRef: 'dup', channel: 'WEB_APP' },
          makeActorCtx('employee.b@opspilot360.test.local', ss, now)
        );
      } catch (e) { dupCycleBlocked = e.publicCode === 'DUPLICATE_OR_STALE_CYCLE'; }
      assert(dupCycleBlocked, 'Duplicate cycle submission must be rejected');

      let dupTokenBlocked = false;
      try {
        CompletionService.submitCompletion(
          { taskId: 'TSK-002', cycleId: 'TSK-002-C0002', ticketId: 'PORTAL-A-7002', proofRef: 'dup', submissionToken: 'tok-scen-001', channel: 'WEB_APP' },
          makeActorCtx('employee.b@opspilot360.test.local', ss, now)
        );
      } catch (e) { dupTokenBlocked = e.publicCode === 'DUPLICATE_SUBMISSION'; }
      assert(dupTokenBlocked, 'Duplicate submissionToken must be rejected');

      const empSh = ss.getSheetByName(CONFIG.SHEETS.EMPLOYEE_WORKSPACE);
      const prots = empSh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
      assert(prots.length === 1, 'Employee Workspace must be protected');
      const unprotected = prots[0].getUnprotectedRanges().map(function (rg) { return rg.getA1Notation(); }).sort();
      assert(unprotected.join(',') === 'B3,B6,E6:I6', 'Only single submission panel + filter may be unprotected, got: ' + unprotected.join(','));

      return {
        scenario: name,
        passed: true,
        expected: 'Single location enforced, cross-employee denied, cycle & token duplicates blocked, protections verified',
        actual: 'All 4 guards triggered; unprotected ranges=[' + unprotected.join(',') + ']'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Single-location & duplicate guard', actual: err.message };
    }
  }

  function runScenario3_DailyTaskWithoutTicketId(ss) {
    const name = '3. Daily Task Without Ticket ID';
    try {
      const friTime = DateRecurrenceEngine.buildIstDate(2026, 12, 4, 17, 30, 0);

      let missingWaRejected = false;
      try {
        CompletionService.submitCompletion(
          { taskId: 'TSK-001', whatsappShared: false, proofRef: 'WA msg 17:28', channel: 'SHEET_STAGING' },
          makeActorCtx('employee.a@opspilot360.test.local', ss, friTime)
        );
      } catch (e) { missingWaRejected = e.publicCode === 'WHATSAPP_CONFIRMATION_REQUIRED'; }
      assert(missingWaRejected, 'Daily task must require WhatsApp confirmation');

      let missingProofRejected = false;
      try {
        CompletionService.submitCompletion(
          { taskId: 'TSK-001', whatsappShared: true, proofRef: '', channel: 'SHEET_STAGING' },
          makeActorCtx('employee.a@opspilot360.test.local', ss, friTime)
        );
      } catch (e) { missingProofRejected = e.publicCode === 'MISSING_WHATSAPP_PROOF'; }
      assert(missingProofRejected, 'Daily task must require WhatsApp update reference/proof when Ticket ID is omitted');

      const res = CompletionService.submitCompletion(
        {
          taskId: 'TSK-001',
          cycleId: 'TSK-001-C0001',
          ticketId: '',
          whatsappShared: true,
          proofRef: 'Shared daily status on Ops WhatsApp at 17:28 IST',
          remarks: 'Shift handover completed cleanly',
          channel: 'SHEET_STAGING'
        },
        makeActorCtx('employee.a@opspilot360.test.local', ss, friTime)
      );

      assert(res.ok === true, 'Daily task should succeed without Ticket ID');
      const after = TaskService.getTaskById('TSK-001', ss, friTime);
      assert(DateRecurrenceEngine.getIstDateKey(after.currentDueAt) === '2026-12-07', 'Next working day after Fri Dec 4 must skip Sat/Sun to Mon 2026-12-07');

      const hist = CompletionService.listCompletionsForActor(10, makeActorCtx('employee.a@opspilot360.test.local', ss, friTime));
      const dailyRec = hist.find(function (c) { return c.cycleId === 'TSK-001-C0001'; });
      assert(dailyRec && dailyRec.whatsappShared === true && dailyRec.ticketId === 'N/A (Daily Task)' && dailyRec.remarks === 'Shift handover completed cleanly',
        'Completion History must store WhatsApp confirmation, N/A ticket, and employee remarks');

      return {
        scenario: name,
        passed: true,
        expected: 'Daily task rejects missing WhatsApp/proof, completes without Ticket ID, next due skips weekend to Mon 2026-12-07',
        actual: 'Completed ' + res.closedCycleId + '; next cycle ' + after.currentCycleId + ' due ' + after.currentDueDisplay
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Daily task without Ticket ID', actual: err.message };
    }
  }

  function runScenario4_SameDayManagerAlert(ss, outboxSpy, sendReal) {
    const name = '4. Same-Day Manager Alert (Mock Safe Log)';
    try {
      const simNow = DateRecurrenceEngine.buildIstDate(2026, 12, 16, 19, 0, 0);
      SettingsService.setSetting('SIMULATED_NOW_ISO', '2026-12-16T19:00:00+05:30', ss);

      const spyStart = outboxSpy.length;
      const runRes = NotificationEscalationService.runScheduledAutomation({
        spreadsheet: ss, systemActor: true, isTestSandbox: true, nowOverride: simNow,
        emailOutboxSpy: outboxSpy, sendRealTestEmails: sendReal
      });

      assert(runRes.ok === true && runRes.testMode === true, 'Automation run must execute in TEST_MODE');
      assert(runRes.firstAlertsSent >= 1, 'At least 1 same-day 1st Manager alert must log');

      const alertForTsk003 = outboxSpy.slice(spyStart).find(function (m) {
        return m.idempotencyKey === 'ALERT1:TSK-003-C0001';
      });
      assert(Boolean(alertForTsk003), 'Alert for TSK-003-C0001 must be captured');
      assert(alertForTsk003.deliveryMode === CONFIG.DELIVERY_MODE.MOCK_TEST_LOGGED, 'Must use MOCK_TEST_LOGGED in TEST_MODE');
      assert(alertForTsk003.htmlBody.indexOf('Employee C') !== -1 && alertForTsk003.htmlBody.indexOf('Portal Task B') !== -1 &&
        alertForTsk003.htmlBody.indexOf('2026-12-16 18:00 IST') !== -1 && alertForTsk003.htmlBody.indexOf('Required Manager Action') !== -1,
        'Notification payload must contain Employee, Task, Due Date, and Required Action');

      return {
        scenario: name,
        passed: true,
        expected: 'Same-day overdue creates Escalation Log entry and captures safe MOCK_TEST_LOGGED manager alert',
        actual: 'Logged ' + runRes.firstAlertsSent + ' first alert(s) in MOCK_TEST_LOGGED mode for ALERT1:TSK-003-C0001'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Same-day manager alert', actual: err.message };
    }
  }

  function runScenario5_ManagerAcknowledgementAndVerification(ss) {
    const name = '5. Manager Action / Acknowledgement & Completion Verification';
    try {
      const ackTime = DateRecurrenceEngine.buildIstDate(2026, 12, 16, 20, 30, 0);

      let empDenied = false;
      try {
        ManagerService.acknowledgeIssue(
          { cycleId: 'TSK-003-C0001', comments: 'Self ack', actionTaken: 'None' },
          makeActorCtx('employee.c@opspilot360.test.local', ss, ackTime)
        );
      } catch (e) { empDenied = e.publicCode === 'FORBIDDEN'; }
      assert(empDenied, 'Employee must be forbidden from acknowledging issues');

      const ackRes = ManagerService.acknowledgeIssue(
        {
          cycleId: 'TSK-003-C0001',
          comments: 'Checked with Employee C; portal maintenance active',
          actionTaken: 'Follow-up scheduled for 10 AM tomorrow'
        },
        makeActorCtx('manager@opspilot360.test.local', ss, ackTime)
      );
      assert(ackRes.ok === true && ackRes.ackBy === 'manager@opspilot360.test.local', 'Manager ack must succeed');

      // Also test Manager Verification (Verify TSK-002-C0001 and Reject TSK-001-C0001)
      const mgrCtx = makeActorCtx('manager@opspilot360.test.local', ss, ackTime);
      const completions = CompletionService.listCompletionsForActor(50, mgrCtx);
      const cmpPortal = completions.find(function (c) { return c.cycleId === 'TSK-002-C0001'; });
      const cmpDaily = completions.find(function (c) { return c.cycleId === 'TSK-001-C0001'; });
      assert(Boolean(cmpPortal) && Boolean(cmpDaily), 'Both prior completions must be visible to Manager');

      const verOk = ManagerService.verifyCompletion({ completionId: cmpPortal.completionId, decision: 'Verified', remarks: 'Ledger proof verified' }, mgrCtx);
      assert(verOk.decision === CONFIG.VERIFICATION_STATUS.VERIFIED, 'Verification approval must persist');

      const rejOk = ManagerService.verifyCompletion({ completionId: cmpDaily.completionId, decision: 'Rejected', remarks: 'Please include group link next time' }, mgrCtx);
      assert(rejOk.decision === CONFIG.VERIFICATION_STATUS.REJECTED && Boolean(rejOk.escalationId), 'Rejection must persist and log rework escalation');

      return {
        scenario: name,
        passed: true,
        expected: 'Employee denied ack; Manager ack recorded; Manager Verify & Reject workflows persist',
        actual: 'Acked ' + ackRes.escalationId + '; Verified ' + cmpPortal.completionId + '; Rejected ' + cmpDaily.completionId + ' -> ' + rejOk.escalationId
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Manager ack & completion verification', actual: err.message };
    }
  }

  function runScenario6_LeadershipEscalation(ss, outboxSpy, sendReal) {
    const name = '6. Leadership Escalation (24h Missing Ack & 48h Unresolved)';
    try {
      const time25h = DateRecurrenceEngine.buildIstDate(2026, 12, 17, 20, 0, 0);
      const spy25Start = outboxSpy.length;
      NotificationEscalationService.runScheduledAutomation({
        spreadsheet: ss, systemActor: true, isTestSandbox: true, nowOverride: time25h,
        emailOutboxSpy: outboxSpy, sendRealTestEmails: sendReal
      });

      const msgs25 = outboxSpy.slice(spy25Start);
      assert(msgs25.some(function (m) { return m.idempotencyKey.indexOf('ESC_MGRACK24:TSK-002-C0002') !== -1; }),
        'Unacknowledged TSK-002-C0002 must escalate at +24h missing ack');
      assert(!msgs25.some(function (m) { return m.idempotencyKey.indexOf('ESC_MGRACK24:TSK-003-C0001') !== -1; }),
        'Acknowledged TSK-003-C0001 must NOT trigger missing-ack escalation');

      const time49h = DateRecurrenceEngine.buildIstDate(2026, 12, 18, 19, 0, 0);
      const spy49Start = outboxSpy.length;
      NotificationEscalationService.runScheduledAutomation({
        spreadsheet: ss, systemActor: true, isTestSandbox: true, nowOverride: time49h,
        emailOutboxSpy: outboxSpy, sendRealTestEmails: sendReal
      });

      const unresEsc = outboxSpy.slice(spy49Start).find(function (m) {
        return m.idempotencyKey.indexOf('ESC_UNRES48:TSK-003-C0001') !== -1;
      });
      assert(Boolean(unresEsc), 'Unresolved TSK-003-C0001 must escalate at +48h');
      assert(unresEsc.htmlBody.indexOf('Complete Issue') !== -1 && unresEsc.htmlBody.indexOf('portal maintenance active') !== -1,
        'Leadership escalation must contain complete issue and manager ack history');

      return {
        scenario: name,
        passed: true,
        expected: '24h missing ack escalates TSK-002; 48h unresolved escalates acknowledged TSK-003 with full history',
        actual: 'Verified ESC_MGRACK24 on TSK-002-C0002 and ESC_UNRES48 (with ack history) on TSK-003-C0001'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Leadership escalation paths', actual: err.message };
    }
  }

  function runScenario7_SlaTimingAndNotificationControl(ss, outboxSpy, sendReal) {
    const name = '7. SLA Timing Logic, Holidays & Notification Control';
    try {
      const adminEmail = SettingsService.listUsers(ss).find(function (u) { return u.role === CONFIG.ROLES.ADMIN; }).email;
      const mgrCtx = makeActorCtx('manager@opspilot360.test.local', ss);

      let mgrDenied = false;
      try { SettingsService.updateSettingsBatch({ MGR_FIRST_ALERT_HOURS: 3 }, mgrCtx); } catch (e) { mgrDenied = e.publicCode === 'FORBIDDEN'; }
      assert(mgrDenied, 'Only Admin may edit SLA settings');

      SettingsService.updateSettingsBatch(
        { MGR_FIRST_ALERT_HOURS: 3, EMAIL_SENDING_ENABLED: 'FALSE', HOLIDAY_DATES: '2026-12-07' },
        makeActorCtx(adminEmail, ss)
      );

      // Verify holiday date skip: Fri Dec 4 + holiday Mon Dec 7 -> Tue Dec 8
      const friTask = { frequencyType: CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY, dueTime: '18:00', currentDueAt: DateRecurrenceEngine.buildIstDate(2026, 12, 4, 18, 0, 0) };
      const nextAfterHol = DateRecurrenceEngine.calculateNextDueDate(friTask, DateRecurrenceEngine.buildIstDate(2026, 12, 4, 17, 0, 0), ss);
      assert(DateRecurrenceEngine.getIstDateKey(nextAfterHol) === '2026-12-08', 'Holiday skip must advance Mon Dec 7 to Tue Dec 8');

      // TSK-004 due Dec 31 18:00 -> at +1h (19:00) below 3h AND paused
      const t1h = DateRecurrenceEngine.buildIstDate(2026, 12, 31, 19, 0, 0);
      const b1 = outboxSpy.length;
      NotificationEscalationService.runScheduledAutomation({
        spreadsheet: ss, systemActor: true, isTestSandbox: true, nowOverride: t1h,
        emailOutboxSpy: outboxSpy, sendRealTestEmails: sendReal
      });
      assert(outboxSpy.slice(b1).filter(function (m) { return m.idempotencyKey.indexOf('TSK-004') !== -1; }).length === 0,
        '0 alerts below 3h threshold');

      // At +3.5h (21:30) while EMAIL_SENDING_ENABLED=FALSE -> suppressed
      const t35h = DateRecurrenceEngine.buildIstDate(2026, 12, 31, 21, 30, 0);
      const b2 = outboxSpy.length;
      NotificationEscalationService.runScheduledAutomation({
        spreadsheet: ss, systemActor: true, isTestSandbox: true, nowOverride: t35h,
        emailOutboxSpy: outboxSpy, sendRealTestEmails: sendReal
      });
      assert(outboxSpy.slice(b2).length === 0, 'EMAIL_SENDING_ENABLED=FALSE must suppress notifications');

      // Re-enable at 21:35 -> ALERT1:TSK-004-C0001 logs cleanly
      SettingsService.updateSettingsBatch({ EMAIL_SENDING_ENABLED: 'TRUE' }, makeActorCtx(adminEmail, ss));
      const t36h = DateRecurrenceEngine.buildIstDate(2026, 12, 31, 21, 35, 0);
      const b3 = outboxSpy.length;
      NotificationEscalationService.runScheduledAutomation({
        spreadsheet: ss, systemActor: true, isTestSandbox: true, nowOverride: t36h,
        emailOutboxSpy: outboxSpy, sendRealTestEmails: sendReal
      });
      assert(outboxSpy.slice(b3).some(function (m) { return m.idempotencyKey === 'ALERT1:TSK-004-C0001'; }),
        'Re-enabling notifications at >= 3h overdue must emit ALERT1:TSK-004-C0001');

      return {
        scenario: name,
        passed: true,
        expected: 'Configurable SLA hours, holiday skip, and EMAIL_SENDING_ENABLED suppression all enforced',
        actual: 'Holiday skipped 2026-12-07->2026-12-08; suppressed <3h & paused; dispatched ALERT1:TSK-004-C0001 when enabled'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'SLA timing & notification control', actual: err.message };
    }
  }

  function runScenario8_NoDuplicatesAfterRepeatedRuns(ss, outboxSpy, sendReal) {
    const name = '8. Idempotency: No Duplicate Tasks, Entries or Alerts';
    try {
      const sameTime = DateRecurrenceEngine.buildIstDate(2026, 12, 31, 21, 40, 0);
      const tasksBefore = TaskService.listAllTasks(ss, sameTime).length;
      const escRowsBefore = Object.keys(NotificationEscalationService.loadEscalationMapByCycle(ss)).length;
      const outboxBefore = outboxSpy.length;

      let totalNewAlerts = 0;
      for (let i = 0; i < 3; i++) {
        const res = NotificationEscalationService.runScheduledAutomation({
          spreadsheet: ss, systemActor: true, isTestSandbox: true, nowOverride: sameTime,
          emailOutboxSpy: outboxSpy, sendRealTestEmails: sendReal
        });
        totalNewAlerts += res.emailsDispatched;
      }

      assert(TaskService.listAllTasks(ss, sameTime).length === tasksBefore, 'No duplicate tasks created');
      assert(Object.keys(NotificationEscalationService.loadEscalationMapByCycle(ss)).length === escRowsBefore, 'No duplicate escalation rows');
      assert(totalNewAlerts === 0 && outboxSpy.length === outboxBefore, '0 duplicate alerts across 3 consecutive runs');

      return {
        scenario: name,
        passed: true,
        expected: '3 repeated runs produce 0 new tasks, 0 duplicate escalations, 0 duplicate alerts',
        actual: 'Tasks=' + tasksBefore + ', Escalations=' + escRowsBefore + ', NewAlerts=' + totalNewAlerts
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Full idempotency', actual: err.message };
    }
  }

  function runScenario9_ExtendedQaValidationAndReports(ss) {
    const name = '9. Extended QA: Invalid Inputs, Sanitization, 15d/30d Recurrence & Reports';
    try {
      const now = DateRecurrenceEngine.buildIstDate(2026, 12, 18, 12, 0, 0);
      const mgrCtx = makeActorCtx('manager@opspilot360.test.local', ss, now);

      // Invalid/empty/missing task IDs
      let badIdCaught = false;
      try { CompletionService.submitCompletion({ taskId: 'TSK-999', ticketId: 'ABC-1', proofRef: 'x', channel: 'WEB_APP' }, mgrCtx); }
      catch (e) { badIdCaught = e.publicCode === 'TASK_NOT_FOUND'; }
      assert(badIdCaught, 'Nonexistent Task ID must return TASK_NOT_FOUND');

      let emptyIdCaught = false;
      try { CompletionService.submitCompletion({ taskId: '', channel: 'WEB_APP' }, mgrCtx); }
      catch (e) { emptyIdCaught = e.publicCode === 'INVALID_INPUT'; }
      assert(emptyIdCaught, 'Empty Task ID must return INVALID_INPUT');

      // Formula injection sanitization check
      const sanitized = SecurityService.sanitizeForSheet('=HYPERLINK("http://evil")');
      assert(sanitized.indexOf("'") === 0, 'Leading = must be neutralized with single quote');

      // 15-day & 30-day due date math check
      const due15 = DateRecurrenceEngine.calculateNextDueDate(
        { frequencyType: CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, frequencyDays: 15, dueTime: '18:00', currentDueAt: DateRecurrenceEngine.buildIstDate(2026, 12, 16, 18, 0, 0) },
        DateRecurrenceEngine.buildIstDate(2026, 12, 16, 15, 0, 0),
        ss
      );
      const due30 = DateRecurrenceEngine.calculateNextDueDate(
        { frequencyType: CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS, frequencyDays: 30, dueTime: '18:00', currentDueAt: DateRecurrenceEngine.buildIstDate(2026, 12, 1, 18, 0, 0) },
        DateRecurrenceEngine.buildIstDate(2026, 12, 1, 15, 0, 0),
        ss
      );
      assert(DateRecurrenceEngine.getIstDateKey(due15) === '2026-12-31', '15-day recurrence Dec 16 -> Dec 31');
      assert(DateRecurrenceEngine.getIstDateKey(due30) === '2026-12-31', '30-day recurrence Dec 1 -> Dec 31');

      // Manager Dashboard KPIs & Pending Task Report
      const dash = ManagerService.getManagerDashboardSummary(mgrCtx);
      assert(dash.ok && dash.kpis.totalAssigned === 4 && dash.kpis.completedTotal >= 2, 'Manager Dashboard KPIs accurate');
      const report = ManagerService.getPendingTaskReport({ status: 'Overdue', priority: 'ALL' }, mgrCtx);
      assert(report.ok && report.count >= 2 && report.csv.indexOf('Task ID,Task Name,Priority') === 0, 'Pending Task Report & CSV valid');

      return {
        scenario: name,
        passed: true,
        expected: 'Invalid inputs rejected, formula injection neutralized, 15d/30d math & Manager KPIs/Pending Report accurate',
        actual: 'All QA guards passed; Pending Report Overdue count=' + report.count + ', ActiveTasks=' + dash.kpis.totalAssigned
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Extended QA checks', actual: err.message };
    }
  }

  function runScenario10_IdentityAndPersonalGmailSecurity(ss) {
    const name = '10. Identity & Personal Gmail Security (Fail Closed, Unregistered, Inactive, RBAC, Owner)';
    try {
      const ownerObj = ss.getOwner();
      const ownerEmail = ownerObj ? SecurityService.normalizeEmail(ownerObj.getEmail()) : 'admin@opspilot360.test.local';

      const makeMockSession = function (activeEm, effEm) {
        return {
          getActiveUser: function () { return { getEmail: function () { return activeEm || ''; } }; },
          getEffectiveUser: function () { return { getEmail: function () { return effEm || ''; } }; }
        };
      };

      const expectErrorCode = function (fn, expectedCode, label) {
        let actualCode = 'NO_ERROR';
        try {
          fn();
        } catch (e) {
          actualCode = e.publicCode || e.message;
        }
        assert(actualCode === expectedCode, label + ' expected ' + expectedCode + ', got ' + actualCode);
      };

      // 1. Missing identity in Web App ("Execute as: Me" on personal @gmail.com returns blank activeUser) -> MUST fail closed
      expectErrorCode(function () {
        SecurityService.getVerifiedActor({
          isTestSandbox: true,
          isWebApp: true,
          allowEffectiveFallback: true, // even if mistakenly passed, Web App MUST NEVER use effectiveUser
          spreadsheet: ss,
          mockSession: makeMockSession('', ownerEmail)
        });
      }, 'AUTH_IDENTITY_UNAVAILABLE', 'Web App missing activeUser must fail closed');

      // 2. Missing identity in Installable onEdit trigger (blank e.user & blank activeUser) -> MUST fail closed
      expectErrorCode(function () {
        SecurityService.getVerifiedActor({
          isTestSandbox: true,
          triggerEvent: { user: { getEmail: function () { return ''; } } },
          spreadsheet: ss,
          mockSession: makeMockSession('', ownerEmail)
        });
      }, 'AUTH_IDENTITY_UNAVAILABLE', 'Installable trigger missing event.user must fail closed');

      // 3. Missing identity in Container UI (both active and effective blank) -> MUST fail closed
      expectErrorCode(function () {
        SecurityService.getVerifiedActor({
          isTestSandbox: true,
          isWebApp: false,
          allowEffectiveFallback: true,
          spreadsheet: ss,
          mockSession: makeMockSession('', '')
        });
      }, 'AUTH_IDENTITY_UNAVAILABLE', 'Container UI missing both identities must fail closed');

      // 4. Unregistered user -> AUTH_NOT_REGISTERED
      expectErrorCode(function () {
        SecurityService.getVerifiedActor({
          isTestSandbox: true,
          isWebApp: false,
          allowEffectiveFallback: true,
          spreadsheet: ss,
          mockSession: makeMockSession('', 'unregistered.stranger@gmail.com')
        });
      }, 'AUTH_NOT_REGISTERED', 'Unregistered email must be rejected');

      // 5. Inactive user -> AUTH_USER_INACTIVE
      const adminCtx = makeActorCtx('admin@opspilot360.test.local', ss);
      SettingsService.upsertUser({
        email: 'inactive.user@opspilot360.test.local',
        name: 'Inactive User',
        role: CONFIG.ROLES.EMPLOYEE,
        managerEmail: 'manager@opspilot360.test.local',
        active: false
      }, adminCtx);

      expectErrorCode(function () {
        SecurityService.getVerifiedActor({
          isTestSandbox: true,
          isWebApp: false,
          allowEffectiveFallback: true,
          spreadsheet: ss,
          mockSession: makeMockSession('', 'inactive.user@opspilot360.test.local')
        });
      }, 'AUTH_USER_INACTIVE', 'Inactive user must be rejected');

      // 6. Unauthorized roles (Employee -> Admin/Manager; Manager -> Admin)
      const empCtx = makeActorCtx('employee.a@opspilot360.test.local', ss);
      expectErrorCode(function () {
        TaskService.saveTask({ taskName: 'Rogue Task', employeeEmail: 'employee.a@opspilot360.test.local', frequencyType: 'EVERY_N_DAYS', frequencyDays: 7 }, empCtx);
      }, 'FORBIDDEN', 'Employee saving Task Master must be denied');
      expectErrorCode(function () {
        ManagerService.getManagerDashboardSummary(empCtx);
      }, 'FORBIDDEN', 'Employee accessing Manager Dashboard must be denied');

      const mgrCtx = makeActorCtx('manager@opspilot360.test.local', ss);
      expectErrorCode(function () {
        SettingsService.updateSettingsBatch({ TEST_MODE: 'FALSE' }, mgrCtx);
      }, 'FORBIDDEN', 'Manager changing System Settings must be denied');

      // 7. Personal Gmail Owner Access in Container UI (blank activeUser, effectiveUser == Owner) -> Admin
      const ownerActor = SecurityService.getVerifiedActor({
        isTestSandbox: true,
        isWebApp: false,
        allowEffectiveFallback: true,
        spreadsheet: ss,
        mockSession: makeMockSession('', ownerEmail)
      });
      assert(ownerActor.role === CONFIG.ROLES.ADMIN && ownerActor.roles.admin === true, 'Owner container session must resolve as Admin');
      if (ownerObj) {
        assert(ownerActor.isOwner === true, 'Spreadsheet Owner flag must be true');
      }

      // 8. Non-owner Collaborator in Container UI -> retains Employee role ONLY (never elevated to Owner/Admin)
      const collabActor = SecurityService.getVerifiedActor({
        isTestSandbox: true,
        isWebApp: false,
        allowEffectiveFallback: true,
        spreadsheet: ss,
        mockSession: makeMockSession('', 'employee.a@opspilot360.test.local')
      });
      assert(collabActor.role === CONFIG.ROLES.EMPLOYEE && collabActor.isOwner === false && collabActor.roles.admin === false,
        'Non-owner container collaborator must NOT be elevated to Owner/Admin');

      return {
        scenario: name,
        passed: true,
        expected: 'Missing identity fails closed in WebApp/Trigger/Container; unregistered/inactive/unauthorized denied; Owner & Collaborator roles accurate',
        actual: 'Verified fail-closed WebApp/Trigger/Container, unregistered/inactive rejections, RBAC denials, Owner=' + ownerActor.role + ', Collab=' + collabActor.role
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Identity & personal Gmail security matrix', actual: err.message };
    }
  }

  function runScenario11_ManagerDataIsolation(ss, outboxSpy) {
    const name = '11. Manager Data Isolation & Cross-Manager RBAC';
    try {
      const adminEmail = SettingsService.listUsers(ss).find(function (u) { return u.role === CONFIG.ROLES.ADMIN; }).email;
      const adminCtx = makeActorCtx(adminEmail, ss);

      const expectError = function (fn, code, label) {
        let caught = '';
        try {
          fn();
        } catch (err) {
          caught = err && err.publicCode ? err.publicCode : err.message;
        }
        assert(caught === code, label + ' expected ' + code + ', got ' + (caught || 'NO_ERROR'));
      };

      const mgr1Email = 'mgr1@opspilot360.test.local';
      const mgr2Email = 'mgr2@opspilot360.test.local';
      const empM1Email = 'emp.m1@opspilot360.test.local';
      const empM2Email = 'emp.m2@opspilot360.test.local';

      SettingsService.upsertUser({ email: mgr1Email, name: 'Manager One', role: CONFIG.ROLES.MANAGER, active: true }, adminCtx);
      SettingsService.upsertUser({ email: mgr2Email, name: 'Manager Two', role: CONFIG.ROLES.MANAGER, active: true }, adminCtx);
      SettingsService.upsertUser({ email: empM1Email, name: 'Employee M1', role: CONFIG.ROLES.EMPLOYEE, managerEmail: mgr1Email, active: true }, adminCtx);
      SettingsService.upsertUser({ email: empM2Email, name: 'Employee M2', role: CONFIG.ROLES.EMPLOYEE, managerEmail: mgr2Email, active: true }, adminCtx);

      const t1Created = TaskService.saveTask({
        taskName: 'Team M1 Audited Task',
        category: CONFIG.TASK_CATEGORIES.PORTAL_TASK,
        priority: CONFIG.PRIORITIES.HIGH,
        employeeEmail: empM1Email,
        employeeName: 'Employee M1',
        managerEmail: mgr1Email,
        frequencyType: CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS,
        frequencyDays: 7,
        dueTime: '18:00',
        requiresTicketId: true,
        active: true,
        currentDueAtIso: '2026-11-28T18:00:00+05:30'
      }, adminCtx);

      const t2Created = TaskService.saveTask({
        taskName: 'Team M2 Restricted Task',
        category: CONFIG.TASK_CATEGORIES.PORTAL_TASK,
        priority: CONFIG.PRIORITIES.HIGH,
        employeeEmail: empM2Email,
        employeeName: 'Employee M2',
        managerEmail: mgr2Email,
        frequencyType: CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS,
        frequencyDays: 7,
        dueTime: '18:00',
        requiresTicketId: true,
        active: true,
        currentDueAtIso: '2026-11-28T18:00:00+05:30'
      }, adminCtx);

      const escTime = DateRecurrenceEngine.buildIstDate(2026, 11, 29, 12, 0, 0);
      NotificationEscalationService.runScheduledAutomation({
        spreadsheet: ss,
        systemActor: true,
        isTestSandbox: true,
        nowOverride: escTime,
        emailOutboxSpy: outboxSpy,
        sendRealTestEmails: false
      });

      const mgr1Ctx = makeActorCtx(mgr1Email, ss, escTime);
      const mgr2Ctx = makeActorCtx(mgr2Email, ss, escTime);

      const m1EscBefore = ManagerService.listEscalations(false, mgr1Ctx);
      assert(m1EscBefore.some(function (e) { return e.cycleId === t1Created.cycleId; }), 'Manager 1 must see M1 escalation');
      assert(!m1EscBefore.some(function (e) { return e.cycleId === t2Created.cycleId; }), 'Manager 1 must NOT see M2 escalation');

      expectError(function () {
        ManagerService.acknowledgeIssue({
          cycleId: t2Created.cycleId,
          comments: 'Unauthorized cross-manager ack attempt',
          actionTaken: 'Should fail closed'
        }, mgr1Ctx);
      }, 'FORBIDDEN', 'Manager 1 acknowledging M2 escalation must fail');

      const m1Tasks = TaskService.listTasksForActor(mgr1Ctx);
      assert(m1Tasks.some(function (t) { return t.taskId === t1Created.taskId; }), 'Manager 1 sees M1 task');
      assert(!m1Tasks.some(function (t) { return t.taskId === t2Created.taskId; }), 'Manager 1 must NOT see M2 task');

      const m1Pending = ManagerService.getPendingTaskReport({}, mgr1Ctx);
      assert(!m1Pending.rows.some(function (r) { return r.taskId === t2Created.taskId; }), 'Manager 1 pending report must exclude M2 tasks');

      const c1Res = CompletionService.submitCompletion({
        taskId: t1Created.taskId,
        cycleId: t1Created.cycleId,
        ticketId: 'M1-101',
        proofRef: 'M1 completion proof',
        channel: 'WEB_APP'
      }, makeActorCtx(empM1Email, ss, escTime));

      const c2Res = CompletionService.submitCompletion({
        taskId: t2Created.taskId,
        cycleId: t2Created.cycleId,
        ticketId: 'M2-202',
        proofRef: 'M2 completion proof',
        channel: 'WEB_APP'
      }, makeActorCtx(empM2Email, ss, escTime));

      const m1Completions = CompletionService.listCompletionsForActor(100, mgr1Ctx);
      assert(m1Completions.some(function (c) { return c.completionId === c1Res.completionId; }), 'Manager 1 sees M1 completion');
      assert(!m1Completions.some(function (c) { return c.completionId === c2Res.completionId; }), 'Manager 1 must NOT see M2 completion');

      const m1Summary = ManagerService.getManagerDashboardSummary(mgr1Ctx);
      assert(!m1Summary.employeeStats.some(function (s) { return s.email === empM2Email; }), 'Manager 1 dashboard stats must exclude M2 employees');
      assert(!m1Summary.tasks.some(function (t) { return t.taskId === t2Created.taskId; }), 'Manager 1 dashboard tasks must exclude M2 tasks');
      assert(!m1Summary.recentCompletions.some(function (c) { return c.completionId === c2Res.completionId; }), 'Manager 1 dashboard completions must exclude M2');

      expectError(function () {
        ManagerService.verifyCompletion({
          completionId: c2Res.completionId,
          decision: CONFIG.VERIFICATION_STATUS.VERIFIED,
          remarks: 'Unauthorized cross-manager verification'
        }, mgr1Ctx);
      }, 'FORBIDDEN', 'Manager 1 verifying M2 completion must fail');

      expectError(function () {
        CompletionService.submitCompletion({
          taskId: t2Created.taskId,
          cycleId: c2Res.nextCycleId,
          ticketId: 'M2-203',
          proofRef: 'Cross manager submit',
          channel: 'WEB_APP'
        }, mgr1Ctx);
      }, 'FORBIDDEN_TASK_OWNER', 'Manager 1 submitting M2 task completion must fail');

      const m2Ver = ManagerService.verifyCompletion({
        completionId: c2Res.completionId,
        decision: CONFIG.VERIFICATION_STATUS.VERIFIED,
        remarks: 'Authorized verification by Manager 2'
      }, mgr2Ctx);
      assert(m2Ver.ok === true, 'Authorized Manager 2 verification succeeds');

      TaskService.setTaskActive(t1Created.taskId, 'FALSE', adminCtx);
      TaskService.setTaskActive(t2Created.taskId, 'FALSE', adminCtx);

      return {
        scenario: name,
        passed: true,
        expected: 'Scoped managers isolated across tasks, completions, escalations, dashboard stats, verify & ack',
        actual: 'M1 excluded from all M2 tasks/completions/escalations/stats and blocked with FORBIDDEN on cross-manager mutations'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Manager data isolation', actual: err.message };
    }
  }

  function runScenario12_BooleanTaskHandling(ss) {
    const name = '12. Strict Boolean Task Handling (TRUE/FALSE/1/0)';
    try {
      const adminEmail = SettingsService.listUsers(ss).find(function (u) { return u.role === CONFIG.ROLES.ADMIN; }).email;
      const adminCtx = makeActorCtx(adminEmail, ss);

      const created = TaskService.saveTask({
        taskName: 'Boolean Flag Check Task',
        category: CONFIG.TASK_CATEGORIES.DAILY_WHATSAPP,
        priority: CONFIG.PRIORITIES.LOW,
        employeeEmail: 'employee.a@opspilot360.test.local',
        employeeName: 'Employee A',
        managerEmail: 'manager@opspilot360.test.local',
        frequencyType: CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY,
        frequencyDays: 1,
        dueTime: '18:00',
        requiresTicketId: '0',
        requiresProof: '1',
        active: 'FALSE',
        currentDueAtIso: '2026-12-22T18:00:00+05:30'
      }, adminCtx);

      let task = TaskService.getTaskById(created.taskId, ss);
      assert(task.active === false, 'saveTask active="FALSE" must store false');
      assert(task.requiresTicketId === false, 'saveTask requiresTicketId="0" must store false');
      assert(task.requiresProof === true, 'saveTask requiresProof="1" must store true');

      const rTrueStr = TaskService.setTaskActive(created.taskId, 'TRUE', adminCtx);
      assert(rTrueStr.active === true && TaskService.getTaskById(created.taskId, ss).active === true, '"TRUE" -> true');

      const rFalseStr = TaskService.setTaskActive(created.taskId, 'FALSE', adminCtx);
      assert(rFalseStr.active === false && TaskService.getTaskById(created.taskId, ss).active === false, '"FALSE" -> false (never truthy)');

      const rOneStr = TaskService.setTaskActive(created.taskId, '1', adminCtx);
      assert(rOneStr.active === true && TaskService.getTaskById(created.taskId, ss).active === true, '"1" -> true');

      const rZeroStr = TaskService.setTaskActive(created.taskId, '0', adminCtx);
      assert(rZeroStr.active === false && TaskService.getTaskById(created.taskId, ss).active === false, '"0" -> false');

      let invalidRejected = false;
      try {
        TaskService.setTaskActive(created.taskId, 'NOT_A_BOOLEAN', adminCtx);
      } catch (e) {
        invalidRejected = e.publicCode === 'INVALID_BOOLEAN';
      }
      assert(invalidRejected, 'Invalid boolean string must reject with INVALID_BOOLEAN');

      return {
        scenario: name,
        passed: true,
        expected: 'TRUE/FALSE/1/0 handled deterministically; invalid boolean strings rejected',
        actual: 'Verified saveTask & setTaskActive with FALSE, TRUE, 0, 1 and INVALID_BOOLEAN guard'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Boolean string parsing', actual: err.message };
    }
  }

  function runScenario13_CycleCollisionProtection(ss) {
    const name = '13. Recurring Cycle Duplicate & Collision Limit Protection';
    try {
      const adminEmail = SettingsService.listUsers(ss).find(function (u) { return u.role === CONFIG.ROLES.ADMIN; }).email;
      const now = DateRecurrenceEngine.buildIstDate(2026, 12, 10, 12, 0, 0);
      const adminCtx = makeActorCtx(adminEmail, ss, now);

      const created = TaskService.saveTask({
        taskName: 'Collision Retry Guard Task',
        category: CONFIG.TASK_CATEGORIES.PORTAL_TASK,
        priority: CONFIG.PRIORITIES.MEDIUM,
        employeeEmail: 'employee.b@opspilot360.test.local',
        employeeName: 'Employee B',
        managerEmail: 'manager@opspilot360.test.local',
        frequencyType: CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS,
        frequencyDays: 1,
        dueTime: '18:00',
        requiresTicketId: true,
        active: true,
        currentDueAtIso: '2026-12-10T18:00:00+05:30'
      }, adminCtx);

      // Seed Completion History rows blocking 105 consecutive daily periods starting Dec 11
      const ch = ss.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
      const batchRows = [];
      for (let d = 1; d <= 105; d++) {
        const dueAt = DateRecurrenceEngine.addIstDays(DateRecurrenceEngine.buildIstDate(2026, 12, 10, 18, 0, 0), d, 18, 0);
        const fakeCid = created.taskId + '-C' + String(100 + d).padStart(4, '0');
        batchRows.push([
          'CMP-COL-' + String(d).padStart(4, '0'),
          created.taskId,
          'Collision Retry Guard Task',
          CONFIG.PRIORITIES.MEDIUM,
          fakeCid,
          100 + d,
          'Employee B',
          'employee.b@opspilot360.test.local',
          dueAt,
          now,
          'On Time',
          0,
          'COL-' + d,
          'N/A',
          'Seeded period blocker',
          '',
          '',
          'TEST_RUNNER',
          adminEmail,
          'tok-col-' + d,
          'CMP:' + fakeCid,
          CONFIG.VERIFICATION_STATUS.VERIFIED,
          adminEmail,
          now,
          'Seeded collision test'
        ]);
      }
      const startWriteRow = Math.max(SCHEMA.COMPLETION_START_ROW, ch.getLastRow() + 1);
      ch.getRange(startWriteRow, 1, batchRows.length, 25).setValues(batchRows);
      SpreadsheetApp.flush();

      const taskBefore = TaskService.getTaskById(created.taskId, ss, now);
      let limitErrCaught = false;
      try {
        SecurityService.withScriptLock(function () {
          return TaskService.advanceTaskToNextCycle(taskBefore, now, adminEmail, 'Test overflow', ss);
        });
      } catch (e) {
        limitErrCaught = e.publicCode === 'RECURRENCE_COLLISION_LIMIT';
      }
      assert(limitErrCaught, 'Exhausting 100 collision retries must stop with RECURRENCE_COLLISION_LIMIT');

      const taskAfter = TaskService.getTaskById(created.taskId, ss, now);
      assert(taskAfter.currentCycleId === taskBefore.currentCycleId, 'Task Master must NOT advance to a duplicate cycle when collision limit is hit');

      // Also verify syncAndRepairCycles stops cleanly on collision instead of creating duplicate cycle
      const tm = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
      tm.getRange(taskAfter.rowNumber, SCHEMA.TASK_COLS.CURRENT_DUE_AT + 1)
        .setValue(DateRecurrenceEngine.buildIstDate(2026, 12, 11, 18, 0, 0));
      let syncLimitCaught = false;
      try {
        TaskService.syncAndRepairCycles(ss, now);
      } catch (e) {
        syncLimitCaught = e.publicCode === 'RECURRENCE_COLLISION_LIMIT';
      }
      assert(syncLimitCaught, 'syncAndRepairCycles must report RECURRENCE_COLLISION_LIMIT when all 100 retries collide');

      TaskService.setTaskActive(created.taskId, 'FALSE', adminCtx);

      return {
        scenario: name,
        passed: true,
        expected: 'Stops and reports RECURRENCE_COLLISION_LIMIT after 100 colliding periods without writing duplicate cycle',
        actual: 'Both advanceTaskToNextCycle & syncAndRepairCycles aborted cleanly on RECURRENCE_COLLISION_LIMIT; cycle unchanged (' + taskAfter.currentCycleId + ')'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Collision retry guard', actual: err.message };
    }
  }

  function runScenario14_TaskDateValidation(ss) {
    const name = '14. Server-Side Task Due Date Validation';
    try {
      const adminEmail = SettingsService.listUsers(ss).find(function (u) { return u.role === CONFIG.ROLES.ADMIN; }).email;
      const adminCtx = makeActorCtx(adminEmail, ss);
      const countBefore = TaskService.listAllTasks(ss).length;

      const expectInvalidDate = function (payload, label) {
        let code = '';
        try {
          TaskService.saveTask(payload, adminCtx);
        } catch (err) {
          code = err && err.publicCode ? err.publicCode : err.message;
        }
        assert(code === 'INVALID_DATE', label + ' expected INVALID_DATE, got ' + (code || 'NO_ERROR'));
      };

      const basePayload = {
        taskName: 'Date Validation Check',
        category: CONFIG.TASK_CATEGORIES.PORTAL_TASK,
        priority: CONFIG.PRIORITIES.MEDIUM,
        employeeEmail: 'employee.c@opspilot360.test.local',
        employeeName: 'Employee C',
        managerEmail: 'manager@opspilot360.test.local',
        frequencyType: CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS,
        frequencyDays: 7,
        dueTime: '18:00',
        requiresTicketId: true,
        active: true
      };

      expectInvalidDate(Object.assign({}, basePayload, { currentDueAtIso: 'not-a-valid-date' }), 'Invalid string due date on create');
      expectInvalidDate(Object.assign({}, basePayload, { currentDueAtIso: '2026-02-30T18:00:00+05:30' }), 'Calendar rollover Feb 30 on create');
      expectInvalidDate(Object.assign({}, basePayload, { currentDueAtIso: '' }), 'Empty currentDueAtIso on create');
      expectInvalidDate(Object.assign({}, basePayload, { currentDueAtIso: null }), 'Null currentDueAtIso on create');

      assert(TaskService.listAllTasks(ss).length === countBefore, 'Rejected date inputs must not create partial Task Master rows');

      expectInvalidDate({
        taskId: 'TSK-004',
        taskName: 'Portal Task C',
        employeeEmail: 'employee.d@opspilot360.test.local',
        managerEmail: 'manager@opspilot360.test.local',
        frequencyType: CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS,
        frequencyDays: 30,
        dueTime: '18:00',
        currentDueAtIso: '2026-02-30'
      }, 'Calendar rollover on edit');

      const validTask = TaskService.saveTask(Object.assign({}, basePayload, { currentDueAtIso: '2026-12-24T18:00:00+05:30' }), adminCtx);
      assert(validTask.ok === true, 'Valid ISO due date on new task must succeed');
      TaskService.setTaskActive(validTask.taskId, 'FALSE', adminCtx);

      return {
        scenario: name,
        passed: true,
        expected: 'Rejects invalid, empty, null, and calendar-rollover currentDueAtIso values consistently on create & edit',
        actual: 'Blocked all 5 invalid/missing date attempts before sheet write; valid ISO task saved (' + validTask.taskId + ')'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Task date validation', actual: err.message };
    }
  }

  function runScenario15_TriggerOwnershipSafety(ss) {
    const name = '15. Trigger Ownership Safety & Handler Verification';
    try {
      const adminEmail = SettingsService.listUsers(ss).find(function (u) { return u.role === CONFIG.ROLES.ADMIN; }).email;
      let seq = 1;
      const store = [
        { id: 'ext-1', handler: 'unrelatedFinanceReport', eventType: 'CLOCK', source: 'CLOCK' },
        { id: 'dup-1', handler: 'scheduledAutomationTick', eventType: 'CLOCK', source: 'CLOCK' },
        { id: 'dup-2', handler: 'scheduledAutomationTick', eventType: 'CLOCK', source: 'CLOCK' },
        { id: 'bad-edit', handler: 'handleInstallableEdit', eventType: 'CLOCK', source: 'CLOCK' }
      ];
      const makeTr = function (rec) {
        return {
          _rec: rec,
          getUniqueId: function () { return rec.id; },
          getHandlerFunction: function () { return rec.handler; },
          getEventType: function () { return rec.eventType; },
          getTriggerSource: function () { return rec.source; }
        };
      };
      const mockScriptApp = {
        getProjectTriggers: function () { return store.map(makeTr); },
        deleteTrigger: function (tr) {
          const id = tr.getUniqueId();
          for (let i = store.length - 1; i >= 0; i--) {
            if (store[i].id === id) store.splice(i, 1);
          }
        },
        newTrigger: function (fn) {
          const entry = { id: 'new-' + (seq++), handler: fn, eventType: 'CLOCK', source: 'CLOCK' };
          return {
            timeBased: function () {
              entry.eventType = 'CLOCK';
              entry.source = 'CLOCK';
              return {
                everyHours: function () {
                  return { create: function () { store.push(entry); } };
                }
              };
            },
            forSpreadsheet: function () {
              entry.source = 'SPREADSHEETS';
              return {
                onEdit: function () {
                  entry.eventType = 'ON_EDIT';
                  return { create: function () { store.push(entry); } };
                }
              };
            }
          };
        }
      };

      const sbCtx = { spreadsheet: ss, isTestSandbox: true, testActorOverride: adminEmail, mockScriptApp: mockScriptApp };
      const preStatus = TriggerHealthService.getTriggerStatus(ss, sbCtx);
      assert(preStatus.status === 'TRIGGER_CONFIG_MISMATCH' && !preStatus.healthy, 'Must flag duplicate/mismatched/missing owned handlers');
      assert(preStatus.unrelatedTriggerCount === 1, 'Must count unrelated trigger separately');

      const installRes = TriggerHealthService.installAutomationTriggers(sbCtx);
      assert(installRes.ok && installRes.unrelatedPreservedCount === 1, 'Installer must preserve unrelated project trigger');
      assert(store.some(function (t) { return t.handler === 'unrelatedFinanceReport'; }), 'Unrelated trigger still present after install');

      const now = SettingsService.getEffectiveNow(ss);
      SettingsService.setSetting('TRIGGER_HEARTBEAT_LAST', DateRecurrenceEngine.formatIstTimestamp(now), ss);
      const healthyStatus = TriggerHealthService.getTriggerStatus(ss, sbCtx);
      assert(healthyStatus.triggersConfiguredValid === true && healthyStatus.healthy === true && healthyStatus.status === 'HEALTHY',
        'Health check must verify exact 3 owned handlers & valid eventTypes -> HEALTHY');
      assert(healthyStatus.installedHandlers.length === 3, 'Only 3 OpsPilot-owned triggers counted');

      const uninstRes = TriggerHealthService.uninstallAutomationTriggers(sbCtx);
      assert(uninstRes.removedCount === 3 && uninstRes.unrelatedPreservedCount === 1, 'Uninstaller must remove only 3 owned triggers');
      assert(store.length === 1 && store[0].handler === 'unrelatedFinanceReport', 'Unrelated trigger must remain untouched after uninstall');

      return {
        scenario: name,
        passed: true,
        expected: 'Installer/uninstaller only touch OpsPilot-owned triggers; health verifies exact handlers & event types',
        actual: 'Preserved unrelated trigger through install & uninstall; detected mismatch -> installed 3 valid -> HEALTHY'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Trigger ownership safety', actual: err.message };
    }
  }

  function runScenario16_SettingsValidation(ss) {
    const name = '16. Settings Allowlist & Atomic Validation';
    try {
      const adminEmail = SettingsService.listUsers(ss).find(function (u) { return u.role === CONFIG.ROLES.ADMIN; }).email;
      const adminCtx = makeActorCtx(adminEmail, ss);
      const origOrg = SettingsService.getSetting('ORG_NAME', ss);

      const expectBatchCode = function (updates, code, label) {
        let caught = '';
        try {
          SettingsService.updateSettingsBatch(updates, adminCtx);
        } catch (err) {
          caught = err && err.publicCode ? err.publicCode : err.message;
        }
        assert(caught === code, label + ' expected ' + code + ', got ' + (caught || 'NO_ERROR'));
      };

      expectBatchCode({ UNKNOWN_ARBITRARY_KEY: 'abc' }, 'UNSUPPORTED_SETTING_KEY', 'Unknown key rejected');
      expectBatchCode({ ORG_NAME: 'Temp Unsaved Org', BOGUS_KEY: '1' }, 'UNSUPPORTED_SETTING_KEY', 'Mixed batch with unknown key rejected atomically');
      assert(SettingsService.getSetting('ORG_NAME', ss) === origOrg, 'Failed atomic batch must not partial-write ORG_NAME');
      expectBatchCode({ TRIGGER_HEARTBEAT_LAST: '2026-12-01 10:00:00' }, 'READONLY_SETTING', 'System-managed heartbeat read-only');
      expectBatchCode({ PORTAL_DUE_HOUR: 25 }, 'INVALID_SETTING', 'Out-of-range hour rejected');
      expectBatchCode({ PENDING_GRACE_MINUTES: 1.5 }, 'INVALID_SETTING', 'Non-integer number rejected');
      expectBatchCode({ TEST_MODE: 'MAYBE' }, 'INVALID_SETTING', 'Invalid boolean setting rejected');
      expectBatchCode({ HOLIDAY_DATES: '2026-02-30' }, 'INVALID_DATE', 'Calendar-invalid holiday date rejected');
      expectBatchCode({ WEB_APP_URL: 'http://insecure.example.com' }, 'INVALID_SETTING', 'Non-HTTPS WEB_APP_URL rejected');
      expectBatchCode({ TIMEZONE: 'America/New_York' }, 'INVALID_SETTING', 'Non-IST timezone rejected');

      const validRes = SettingsService.updateSettingsBatch({ PORTAL_ROLL_TO_WORKING_DAY: '1', ORG_NAME: 'Allo Innoware' }, adminCtx);
      assert(validRes.ok && SettingsService.getSetting('PORTAL_ROLL_TO_WORKING_DAY', ss) === 'TRUE', 'Valid setting batch normalized cleanly');

      return {
        scenario: name,
        passed: true,
        expected: 'Rejects unknown keys, readonly heartbeat, bad types/bounds/dates/URLs atomically',
        actual: 'Blocked all 9 invalid batches atomically with 0 partial writes; valid batch normalized cleanly'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Settings validation', actual: err.message };
    }
  }

  function runScenario17_SequenceAndAuditResilience(ss) {
    const name = '17. Sequence Concurrency, Append-Only Audit & Fallback';
    try {
      const generated = {};
      for (let i = 0; i < 5; i++) {
        const sid = SettingsService.nextSequenceId(
          CONFIG.PROP_KEYS.SEQ_COMPLETION,
          'CMP-',
          5,
          ss,
          CONFIG.SHEETS.COMPLETION_HISTORY,
          SCHEMA.COMPLETION_START_ROW
        );
        assert(!generated[sid], 'Sequential nextSequenceId calls must never emit duplicates: ' + sid);
        generated[sid] = true;
      }

      const nested = SecurityService.withScriptLock(function () {
        return SecurityService.withScriptLock(function () {
          return 'NESTED_LOCK_OK';
        });
      });
      assert(nested === 'NESTED_LOCK_OK', 'Re-entrant withScriptLock must succeed without deadlock');

      const fakeSs = {
        getId: function () { return ss.getId(); },
        getName: function () { return ss.getName(); },
        getSheetByName: function () { return null; }
      };
      const bufRes = AuditService.log({
        actorEmail: 'SYSTEM_TEST',
        actorRole: CONFIG.ROLES.SYSTEM,
        actionType: 'TEST_BUFFERED_EVENT',
        targetEntity: 'FALLBACK_QUEUE',
        outcome: 'SUCCESS',
        details: 'Verified buffered preservation when Audit Log is temporarily unreachable'
      }, fakeSs);
      assert(bufRes.buffered === true && AuditService.getPendingFallbackCount(ss) >= 1,
        'Audit event must be preserved in fallback queue rather than silently dropped');

      const flushRes = AuditService.log({
        actorEmail: 'SYSTEM_TEST',
        actorRole: CONFIG.ROLES.SYSTEM,
        actionType: 'TEST_FLUSH_TRIGGER',
        targetEntity: 'FALLBACK_FLUSH',
        outcome: 'SUCCESS',
        details: 'Flushed pending audit buffer back into append-only sheet'
      }, ss);
      assert(flushRes.ok === true && AuditService.getPendingFallbackCount(ss) === 0,
        'Pending fallback audit events must flush automatically on next AuditService.log call');

      const recent = AuditService.getRecentEntries(10, ss);
      assert(recent.some(function (a) { return a.actionType === 'TEST_BUFFERED_EVENT'; }), 'Buffered event must appear in Audit Log');
      assert(recent.some(function (a) { return a.actionType === 'TEST_FLUSH_TRIGGER'; }), 'Flush event must appear in Audit Log');

      return {
        scenario: name,
        passed: true,
        expected: 'Unique monotonic sequence IDs, re-entrant lock, and zero-loss fallback queue flush',
        actual: '5 unique CMP sequences, re-entrant lock ok, buffered audit event preserved & flushed to Audit Log'
      };
    } catch (err) {
      return { scenario: name, passed: false, expected: 'Sequence & audit resilience', actual: err.message };
    }
  }

  function writeTestResultsSheet(ss, results) {
    const sh = ss.getSheetByName('Test Results') || ss.insertSheet('Test Results');
    sh.clear();
    sh.getRange(1, 1, 1, 4).setValues([['Scenario', 'Expected Result', 'Actual Result', 'Status']])
      .setBackground(CONFIG.COLORS.PRIMARY_NAVY).setFontColor('#FFFFFF').setFontWeight('bold');
    const rows = results.map(function (r) {
      return [r.scenario, r.expected, r.actual, r.passed ? 'PASS' : 'FAIL'];
    });
    if (rows.length) {
      sh.getRange(2, 1, rows.length, 4).setValues(rows);
    }
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 3, 280);
    sh.setColumnWidth(4, 90);
    sh.setConditionalFormatRules([
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('PASS').setBackground(CONFIG.COLORS.GREEN_BG).setFontColor(CONFIG.COLORS.GREEN_FG).setBold(true).setRanges([sh.getRange('D2:D100')]).build(),
      SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('FAIL').setBackground(CONFIG.COLORS.RED_BG).setFontColor(CONFIG.COLORS.RED_FG).setBold(true).setRanges([sh.getRange('D2:D100')]).build()
    ]);
  }

  return {
    runAllTests: runAllTests
  };
})();
