/**
 * @fileoverview Manager Verification (Approve/Reject Completion), Overdue Issue Acknowledgement,
 * Employee Pending Task Report, and Manager Operations Dashboard Service.
 */

const ManagerService = (function () {
  function canManageTask(actor, task, ss) {
    if (!actor || !actor.roles) {
      return false;
    }
    if (actor.roles.admin) {
      return true;
    }
    if (!actor.roles.manager) {
      return false;
    }
    const settings = SettingsService.getAllSettings(ss);
    const globalMgrs = String(settings.MANAGER_EMAILS || '')
      .concat(',', String(settings.LEADERSHIP_EMAILS || ''))
      .split(/[,;\s]+/)
      .map(SecurityService.normalizeEmail)
      .filter(Boolean);
    if (globalMgrs.indexOf(actor.email) !== -1) {
      return true;
    }
    const taskMgr = SecurityService.normalizeEmail((task && task.managerEmail) || settings.DEFAULT_MANAGER_EMAIL || '');
    return Boolean(taskMgr && taskMgr === actor.email);
  }

  function listEscalations(openOnly, context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'View Escalation Queue', ss);

    const map = NotificationEscalationService.loadEscalationMapByCycle(ss);
    const taskMap = {};
    TaskService.listAllTasks(ss).forEach(function (t) {
      taskMap[t.taskId] = t;
    });
    const userMap = {};
    SettingsService.listUsers(ss).forEach(function (u) {
      userMap[u.email] = u;
    });

    const list = [];
    Object.keys(map).forEach(function (k) {
      const e = map[k];
      const fallbackMgr = e.managerEmail || (userMap[e.employeeEmail] ? userMap[e.employeeEmail].managerEmail : '');
      const taskRef = taskMap[e.taskId] || { managerEmail: fallbackMgr };
      if (!canManageTask(actor, taskRef, ss)) {
        return;
      }
      list.push({
        escalationId: e.escalationId,
        taskId: e.taskId,
        taskName: e.taskName,
        priority: e.priority,
        cycleId: e.cycleId,
        employeeName: e.employeeName,
        employeeEmail: e.employeeEmail,
        managerEmail: e.managerEmail,
        dueDisplay: e.dueAt ? DateRecurrenceEngine.formatIstDisplay(e.dueAt) : '',
        detectedDisplay: e.detectedAt ? DateRecurrenceEngine.formatIstDisplay(e.detectedAt) : '',
        issueStatus: e.issueStatus,
        overdueHours: e.overdueHours,
        firstAlertDisplay: e.firstAlertAt ? DateRecurrenceEngine.formatIstDisplay(e.firstAlertAt) : '',
        followup24hDisplay: e.followup24hAt ? DateRecurrenceEngine.formatIstDisplay(e.followup24hAt) : '',
        leadershipEscDisplay: e.leadershipEscAt ? DateRecurrenceEngine.formatIstDisplay(e.leadershipEscAt) : '',
        escalationReason: e.escalationReason,
        mgrAckStatus: e.mgrAckStatus,
        mgrAckBy: e.mgrAckBy,
        mgrAckAtDisplay: e.mgrAckAt ? DateRecurrenceEngine.formatIstDisplay(e.mgrAckAt) : '',
        mgrComments: e.mgrComments,
        actionTaken: e.actionTaken,
        resolvedDisplay: e.resolvedAt ? DateRecurrenceEngine.formatIstDisplay(e.resolvedAt) : '',
        resolutionNote: e.resolutionNote,
        deliveryMode: e.deliveryMode,
        notifiedRecipients: e.notifiedRecipients
      });
    });

    const filtered = openOnly
      ? list.filter(function (item) { return item.issueStatus !== CONFIG.ISSUE_STATUS.RESOLVED; })
      : list;

    return filtered.reverse();
  }

  /**
   * Manager Acknowledgement of an overdue/escalated issue.
   */
  function acknowledgeIssue(payload, context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'Acknowledge Escalation Issue', ss);

    const cycleId = String(payload && payload.cycleId ? payload.cycleId : '').trim();
    const escalationId = String(payload && payload.escalationId ? payload.escalationId : '').trim();
    if (!cycleId && !escalationId) {
      throw SecurityService.createPublicError('INVALID_INPUT', 'Cycle ID or Escalation ID is required.');
    }

    const comments = SecurityService.validateText(payload && payload.comments, 3, 500, 'Manager Comments');
    const actionTaken = SecurityService.validateText(payload && payload.actionTaken, 3, 300, 'Action Taken');

    return SecurityService.withScriptLock(function () {
      const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
      const map = NotificationEscalationService.loadEscalationMapByCycle(ss);
      let targetEsc = cycleId ? map[cycleId] : null;
      if (!targetEsc && escalationId) {
        Object.keys(map).some(function (k) {
          if (map[k].escalationId === escalationId) {
            targetEsc = map[k];
            return true;
          }
          return false;
        });
      }

      if (!targetEsc) {
        throw SecurityService.createPublicError('ISSUE_NOT_FOUND', 'Escalation record was not found.');
      }

      const task = TaskService.getTaskById(targetEsc.taskId, ss, now);
      if (!canManageTask(actor, task || { managerEmail: targetEsc.managerEmail }, ss)) {
        AuditService.log({
          actorEmail: actor.email,
          actorRole: actor.role,
          actionType: 'ACCESS_DENIED',
          targetEntity: targetEsc.cycleId,
          outcome: 'DENIED',
          details: 'Manager attempted to acknowledge issue assigned to another manager'
        }, ss, now);
        throw SecurityService.createPublicError('FORBIDDEN', 'You are not authorized to acknowledge issues for this task.');
      }

      const sh = ss.getSheetByName(CONFIG.SHEETS.ESCALATION_LOG);
      const nextIssueStatus = targetEsc.issueStatus === CONFIG.ISSUE_STATUS.RESOLVED
        ? CONFIG.ISSUE_STATUS.RESOLVED
        : (targetEsc.issueStatus === CONFIG.ISSUE_STATUS.LEADERSHIP_ESCALATED
          ? CONFIG.ISSUE_STATUS.LEADERSHIP_ESCALATED
          : CONFIG.ISSUE_STATUS.ACKNOWLEDGED);

      sh.getRange(targetEsc.rowNumber, SCHEMA.ESCALATION_COLS.ISSUE_STATUS + 1).setValue(nextIssueStatus);
      sh.getRange(targetEsc.rowNumber, SCHEMA.ESCALATION_COLS.MGR_ACK_STATUS + 1, 1, 5).setValues([[
        CONFIG.ACK_STATUS.ACKNOWLEDGED,
        actor.email,
        now,
        comments,
        actionTaken
      ]]);
      sh.getRange(targetEsc.rowNumber, SCHEMA.ESCALATION_COLS.MGR_ACK_AT + 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'MGR_ACK',
        targetEntity: targetEsc.cycleId,
        outcome: 'SUCCESS',
        details: 'Acknowledged ' + targetEsc.escalationId + ' (' + targetEsc.taskName + '). Action: ' + actionTaken
      }, ss, now);

      return {
        ok: true,
        escalationId: targetEsc.escalationId,
        cycleId: targetEsc.cycleId,
        issueStatus: nextIssueStatus,
        ackBy: actor.email,
        ackAtDisplay: DateRecurrenceEngine.formatIstDisplay(now)
      };
    });
  }

  /**
   * Manager Verification: Approve ('Verified') or Reject ('Rejected') a submitted completion
   * in Completion History with Manager Remarks.
   */
  function verifyCompletion(payload, context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'Verify / Reject Task Completion', ss);

    const completionId = String(payload && payload.completionId ? payload.completionId : '').trim();
    const decision = String(payload && payload.decision ? payload.decision : '').trim();
    if (!completionId) {
      throw SecurityService.createPublicError('INVALID_INPUT', 'Completion ID is required.');
    }
    if (decision !== CONFIG.VERIFICATION_STATUS.VERIFIED && decision !== CONFIG.VERIFICATION_STATUS.REJECTED) {
      throw SecurityService.createPublicError('INVALID_DECISION', 'Decision must be Verified or Rejected.');
    }
    const remarks = SecurityService.validateText(payload && payload.remarks, 3, 500, 'Verification Remarks');

    return SecurityService.withScriptLock(function () {
      const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
      const comp = CompletionService.findCompletionById(completionId, ss);
      if (!comp) {
        throw SecurityService.createPublicError('COMPLETION_NOT_FOUND', 'Completion record not found: ' + completionId);
      }

      const task = TaskService.getTaskById(comp.taskId, ss, now);
      const empUser = task ? null : SettingsService.getUserByEmail(comp.employeeEmail, ss);
      const authTarget = task || { managerEmail: empUser ? empUser.managerEmail : '' };
      if (!canManageTask(actor, authTarget, ss)) {
        AuditService.log({
          actorEmail: actor.email,
          actorRole: actor.role,
          actionType: 'ACCESS_DENIED',
          targetEntity: comp.completionId + ' (' + comp.cycleId + ')',
          outcome: 'DENIED',
          details: 'Manager attempted to verify completion assigned to another manager'
        }, ss, now);
        throw SecurityService.createPublicError('FORBIDDEN', 'You are not authorized to verify completions for this task.');
      }

      const ch = ss.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
      ch.getRange(comp.rowNumber, SCHEMA.COMPLETION_COLS.VERIFICATION_STATUS + 1, 1, 4).setValues([[
        decision,
        actor.email,
        now,
        remarks
      ]]);
      ch.getRange(comp.rowNumber, SCHEMA.COMPLETION_COLS.VERIFIED_AT + 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');

      if (task) {
        const tm = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
        tm.getRange(task.rowNumber, SCHEMA.TASK_COLS.LAST_VERIFICATION_STATUS + 1).setValue(decision);
      }

      let escalationId = '';
      if (decision === CONFIG.VERIFICATION_STATUS.REJECTED) {
        escalationId = NotificationEscalationService.logRejectedCompletionIssue(comp, actor.email, remarks, now, ss);
      }

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: decision === CONFIG.VERIFICATION_STATUS.VERIFIED ? 'COMPLETION_VERIFIED' : 'COMPLETION_REJECTED',
        targetEntity: comp.completionId + ' (' + comp.cycleId + ')',
        outcome: 'SUCCESS',
        details: decision + ' by ' + actor.email + ': ' + remarks
      }, ss, now);

      return {
        ok: true,
        completionId: comp.completionId,
        cycleId: comp.cycleId,
        decision: decision,
        verifiedBy: actor.email,
        verifiedAtDisplay: DateRecurrenceEngine.formatIstDisplay(now),
        escalationId: escalationId
      };
    });
  }

  /**
   * Employee Pending Task Report with filter support and CSV summary.
   */
  function getPendingTaskReport(filters, context) {
    const ctx = context || {};
    const f = filters || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'Generate Employee Pending Task Report', ss);

    const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
    const tasks = TaskService.listAllTasks(ss, now).filter(function (t) { return t.active; });

    const empFilter = SecurityService.normalizeEmail(f.employeeEmail || '');
    const statusFilter = String(f.status || 'ALL').trim(); // ALL, Pending, Overdue
    const prioFilter = String(f.priority || 'ALL').trim();

    const rows = tasks.filter(function (t) {
      if (!canManageTask(actor, t, ss)) return false;
      if (empFilter && empFilter !== 'all' && t.employeeEmail !== empFilter) return false;
      if (statusFilter !== 'ALL' && t.currentStatus !== statusFilter) return false;
      if (prioFilter !== 'ALL' && t.priority !== prioFilter) return false;
      return true;
    }).map(function (t) {
      const hrsRemaining = t.currentDueAt ? Math.round(DateRecurrenceEngine.hoursBetween(now, t.currentDueAt) * 10) / 10 : 0;
      return {
        taskId: t.taskId,
        taskName: t.taskName,
        priority: t.priority,
        employeeName: t.employeeName,
        employeeEmail: t.employeeEmail,
        cycleId: t.currentCycleId,
        dueDisplay: t.currentDueDisplay,
        status: t.currentStatus,
        hoursDelta: hrsRemaining,
        notificationState: t.notificationState,
        lastVerificationStatus: t.lastVerificationStatus || 'N/A'
      };
    }).sort(function (a, b) {
      return a.hoursDelta - b.hoursDelta; // Most overdue first
    });

    const csvHeader = ['Task ID', 'Task Name', 'Priority', 'Employee Name', 'Employee Email', 'Cycle ID', 'Due Date (IST)', 'Status', 'Hours Remaining', 'Notification State', 'Last Verification'];
    const csvLines = [csvHeader.join(',')].concat(rows.map(function (r) {
      return [
        r.taskId, r.taskName, r.priority, r.employeeName, r.employeeEmail,
        r.cycleId, r.dueDisplay, r.status, r.hoursDelta, r.notificationState, r.lastVerificationStatus
      ].map(function (cell) {
        return '"' + String(cell).replace(/"/g, '""') + '"';
      }).join(',');
    }));

    return {
      ok: true,
      generatedAt: DateRecurrenceEngine.formatIstDisplay(now),
      count: rows.length,
      rows: rows,
      csv: csvLines.join('\n')
    };
  }

  function getManagerDashboardSummary(context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN], 'View Manager Dashboard', ss);

    const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
    const tasks = TaskService.listAllTasks(ss, now).filter(function (t) { return canManageTask(actor, t, ss); });
    const completions = CompletionService.listCompletionsForActor(500, ctx);
    const escalations = listEscalations(false, ctx);

    const activeTasks = tasks.filter(function (t) { return t.active; });
    const pendingTasks = activeTasks.filter(function (t) { return t.currentStatus === CONFIG.TASK_STATUS.PENDING; });
    const overdueTasks = activeTasks.filter(function (t) { return t.currentStatus === CONFIG.TASK_STATUS.OVERDUE; });
    const openEscalations = escalations.filter(function (e) { return e.issueStatus !== CONFIG.ISSUE_STATUS.RESOLVED; });
    const pendingAck = openEscalations.filter(function (e) { return e.mgrAckStatus === CONFIG.ACK_STATUS.PENDING; });
    const leadershipEscalated = escalations.filter(function (e) { return Boolean(e.leadershipEscDisplay || e.escalationReason.indexOf('UNRESOLVED_') !== -1 || e.escalationReason.indexOf('MISSING_MGR_ACK') !== -1); });
    const pendingVerification = completions.filter(function (c) { return c.verificationStatus === CONFIG.VERIFICATION_STATUS.PENDING; });

    const empMap = {};
    SettingsService.listUsers(ss).forEach(function (u) {
      if (
        u.role === CONFIG.ROLES.EMPLOYEE &&
        u.active &&
        (canManageTask(actor, { managerEmail: u.managerEmail }, ss) ||
          activeTasks.some(function (t) { return t.employeeEmail === u.email; }))
      ) {
        empMap[u.email] = {
          name: u.name, email: u.email, assigned: 0, pending: 0, overdue: 0,
          completed: 0, onTime: 0, pendingVerification: 0, openEscalations: 0
        };
      }
    });

    activeTasks.forEach(function (t) {
      if (!empMap[t.employeeEmail]) {
        empMap[t.employeeEmail] = {
          name: t.employeeName, email: t.employeeEmail, assigned: 0, pending: 0, overdue: 0,
          completed: 0, onTime: 0, pendingVerification: 0, openEscalations: 0
        };
      }
      empMap[t.employeeEmail].assigned++;
      if (t.currentStatus === CONFIG.TASK_STATUS.PENDING) empMap[t.employeeEmail].pending++;
      else if (t.currentStatus === CONFIG.TASK_STATUS.OVERDUE) empMap[t.employeeEmail].overdue++;
    });

    completions.forEach(function (c) {
      if (empMap[c.employeeEmail]) {
        empMap[c.employeeEmail].completed++;
        if (c.timeliness === 'On Time') empMap[c.employeeEmail].onTime++;
        if (c.verificationStatus === CONFIG.VERIFICATION_STATUS.PENDING) empMap[c.employeeEmail].pendingVerification++;
      }
    });

    openEscalations.forEach(function (e) {
      if (empMap[e.employeeEmail]) {
        empMap[e.employeeEmail].openEscalations++;
      }
    });

    const employeeStats = Object.keys(empMap).map(function (k) {
      const s = empMap[k];
      s.onTimeRate = s.completed > 0 ? Math.round((s.onTime / s.completed) * 1000) / 10 : 100;
      return s;
    });

    return {
      ok: true,
      generatedAt: DateRecurrenceEngine.formatIstDisplay(now),
      isTestMode: SettingsService.isTestMode(ss),
      kpis: {
        totalAssigned: activeTasks.length,
        completedTotal: completions.length,
        pending: pendingTasks.length,
        overdue: overdueTasks.length,
        pendingVerification: pendingVerification.length,
        pendingAck: pendingAck.length,
        acknowledged: escalations.filter(function (e) { return e.mgrAckStatus === CONFIG.ACK_STATUS.ACKNOWLEDGED; }).length,
        leadershipEscalated: leadershipEscalated.length
      },
      employeeStats: employeeStats,
      tasks: tasks,
      escalations: escalations,
      recentCompletions: completions.slice(0, 60)
    };
  }

  return {
    canManageTask: canManageTask,
    listEscalations: listEscalations,
    acknowledgeIssue: acknowledgeIssue,
    verifyCompletion: verifyCompletion,
    getPendingTaskReport: getPendingTaskReport,
    getManagerDashboardSummary: getManagerDashboardSummary
  };
})();
