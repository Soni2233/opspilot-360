/**
 * @fileoverview Single-location Employee Task Completion Service.
 * Enforces:
 *  - Role & assignee authorization
 *  - Portal Tasks: mandatory Ticket ID + proof/reference
 *  - Daily Operations Update: NO Ticket ID required, requires WhatsApp confirmation AND proof/update reference
 *  - Optional Employee Remarks
 *  - LockService + Cycle ID + Submission Token duplicate prevention
 */

const CompletionService = (function () {
  function submitCompletion(payload, context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(
      actor,
      [CONFIG.ROLES.EMPLOYEE, CONFIG.ROLES.MANAGER, CONFIG.ROLES.ADMIN],
      'Submit Task Completion',
      ss
    );

    const taskId = String(payload && payload.taskId ? payload.taskId : '').trim();
    if (!taskId) {
      throw SecurityService.createPublicError('INVALID_INPUT', 'Please select a Task ID.');
    }

    const channel = String(payload.channel || 'WEB_APP').trim();
    if (['WEB_APP', 'SHEET_STAGING', 'SIDEBAR_MODAL', 'TEST_RUNNER'].indexOf(channel) === -1) {
      throw SecurityService.createPublicError('INVALID_CHANNEL', 'Completion must be submitted through the authorized Employee Workspace.');
    }

    const submissionToken = String(payload.submissionToken || '').trim();
    if (submissionToken && !/^[A-Za-z0-9_\-]{6,64}$/.test(submissionToken)) {
      throw SecurityService.createPublicError('INVALID_TOKEN', 'Invalid submission request token.');
    }

    return SecurityService.withScriptLock(function () {
      const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
      const task = TaskService.getTaskById(taskId, ss, now);
      if (!task) {
        throw SecurityService.createPublicError('TASK_NOT_FOUND', 'Task ID not found: ' + taskId);
      }
      if (!task.active) {
        throw SecurityService.createPublicError('TASK_INACTIVE', 'This task is currently deactivated and cannot be completed.');
      }

      const isAuthorizedActor = actor.roles.admin ||
        task.employeeEmail === actor.email ||
        (actor.roles.manager && ManagerService.canManageTask(actor, task, ss));
      if (!isAuthorizedActor) {
        AuditService.log({
          actorEmail: actor.email,
          actorRole: actor.role,
          actionType: 'ACCESS_DENIED',
          targetEntity: task.taskId,
          outcome: 'DENIED',
          details: 'Unauthorized user attempted to complete task assigned to ' + task.employeeEmail + ' (manager=' + task.managerEmail + ')'
        }, ss, now);
        throw SecurityService.createPublicError(
          'FORBIDDEN_TASK_OWNER',
          'You can only submit completion for tasks assigned to or managed by you (' + actor.email + ').'
        );
      }

      const requestedCycleId = String(payload.cycleId || '').trim();
      if (requestedCycleId && requestedCycleId !== task.currentCycleId) {
        throw SecurityService.createPublicError(
          'DUPLICATE_OR_STALE_CYCLE',
          'Cycle ' + requestedCycleId + ' is already closed or superseded by active cycle ' + task.currentCycleId + '.'
        );
      }

      const activeCycleId = task.currentCycleId;
      const idempotencyKey = 'CMP:' + activeCycleId;

      if (isDuplicateSubmission(activeCycleId, idempotencyKey, submissionToken, ss)) {
        AuditService.log({
          actorEmail: actor.email,
          actorRole: actor.role,
          actionType: 'TASK_COMPLETED',
          targetEntity: activeCycleId,
          outcome: 'SKIPPED_DUPLICATE',
          details: 'Duplicate submission blocked for cycle ' + activeCycleId + (submissionToken ? ' token=' + submissionToken : '')
        }, ss, now);
        throw SecurityService.createPublicError(
          'DUPLICATE_SUBMISSION',
          'Completion has already been recorded for cycle ' + activeCycleId + '.'
        );
      }

      let cleanTicketId = '';
      let whatsappSharedVal = 'N/A';
      const cleanProofRef = SecurityService.sanitizeForSheet(String(payload.proofRef || '').slice(0, 500));
      const cleanRemarks = SecurityService.sanitizeForSheet(String(payload.remarks || '').slice(0, 500));
      let driveFileUrl = '';

      if (payload.proofFile && payload.proofFile.base64 && !ctx.isTestSandbox) {
        const uploadResult = DriveService.saveProofAttachment(task.taskId, activeCycleId, payload.proofFile, ss);
        driveFileUrl = uploadResult.fileUrl;
      } else if (payload.mockDriveUrl) {
        driveFileUrl = SecurityService.sanitizeForSheet(payload.mockDriveUrl);
      }

      if (task.requiresTicketId) {
        const rawTicket = String(payload.ticketId || '').trim();
        if (!SecurityService.isValidTicketId(rawTicket)) {
          throw SecurityService.createPublicError(
            'INVALID_TICKET_ID',
            'A valid Ticket ID (3-63 chars: letters, digits, -, _, ., /, #) is required for portal task ' + task.taskName + '.'
          );
        }
        cleanTicketId = SecurityService.sanitizeForSheet(rawTicket);

        if (task.requiresProof && !cleanProofRef && !driveFileUrl) {
          throw SecurityService.createPublicError(
            'MISSING_PROOF',
            'Completion proof (reference/URL or uploaded file) is required for portal task ' + task.taskName + '.'
          );
        }
      } else {
        // Daily Operations Update: NO Ticket ID required; requires WhatsApp confirmation AND proof/update reference
        const waFlag = SecurityService.parseBooleanInput(payload.whatsappShared, false, 'WhatsApp Confirmation');
        if (!waFlag) {
          throw SecurityService.createPublicError(
            'WHATSAPP_CONFIRMATION_REQUIRED',
            'Please confirm that the daily WhatsApp operations update was shared.'
          );
        }
        if ((!cleanProofRef || cleanProofRef.length < 3) && !driveFileUrl) {
          throw SecurityService.createPublicError(
            'MISSING_WHATSAPP_PROOF',
            'Daily Operations Update does not need a Ticket ID, but requires a WhatsApp update reference or proof (at least 3 characters or file attachment).'
          );
        }
        whatsappSharedVal = true;
        cleanTicketId = 'N/A (Daily Task)';
      }

      const graceMin = SettingsService.getNumberSetting('PENDING_GRACE_MINUTES', 0, 0, 1440, ss);
      const dueMs = task.currentDueAt ? task.currentDueAt.getTime() : now.getTime();
      const isLate = now.getTime() > (dueMs + graceMin * 60 * 1000);
      const timeliness = isLate ? 'Late' : 'On Time';
      const delayHours = isLate
        ? Math.round(DateRecurrenceEngine.hoursBetween(task.currentDueAt, now) * 100) / 100
        : 0;

      const completionId = SettingsService.nextSequenceId(
        CONFIG.PROP_KEYS.SEQ_COMPLETION,
        'CMP-',
        5,
        ss,
        CONFIG.SHEETS.COMPLETION_HISTORY,
        SCHEMA.COMPLETION_START_ROW
      );

      const compSheet = ss.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
      const writeRow = Math.max(SCHEMA.COMPLETION_START_ROW, compSheet.getLastRow() + 1);
      compSheet.getRange(writeRow, 1, 1, 25).setValues([[
        completionId,
        task.taskId,
        task.taskName,
        task.priority,
        activeCycleId,
        task.cycleNumber,
        task.employeeName,
        task.employeeEmail,
        task.currentDueAt || now,
        now,
        timeliness,
        delayHours,
        cleanTicketId,
        whatsappSharedVal,
        cleanProofRef,
        cleanRemarks,
        driveFileUrl,
        channel,
        actor.email,
        submissionToken || completionId,
        idempotencyKey,
        CONFIG.VERIFICATION_STATUS.PENDING,
        '',
        '',
        ''
      ]]);
      compSheet.getRange(writeRow, 9, 1, 2).setNumberFormat('yyyy-mm-dd hh:mm:ss');

      NotificationEscalationService.resolveEscalationOnCompletion(
        activeCycleId,
        now,
        'Resolved upon ' + timeliness.toLowerCase() + ' completion (' + completionId + ') by ' + actor.email,
        ss
      );

      const proofSummary = task.requiresTicketId
        ? ('Ticket: ' + cleanTicketId + (cleanProofRef ? ' | ' + cleanProofRef : ''))
        : ('WhatsApp Ref: ' + cleanProofRef);

      const nextCycle = TaskService.advanceTaskToNextCycle(task, now, actor.email, proofSummary, ss);

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'TASK_COMPLETED',
        targetEntity: activeCycleId,
        outcome: 'SUCCESS',
        details: 'Completed ' + task.taskName + ' [' + task.priority + '] (' + timeliness + ', ' + completionId + '). Next cycle ' +
          nextCycle.nextCycleId + ' due ' + DateRecurrenceEngine.formatIstDisplay(nextCycle.nextDueAt)
      }, ss, now);

      return {
        ok: true,
        completionId: completionId,
        taskId: task.taskId,
        taskName: task.taskName,
        closedCycleId: activeCycleId,
        nextCycleId: nextCycle.nextCycleId,
        nextCycleNumber: nextCycle.nextCycleNumber,
        nextDueDisplay: DateRecurrenceEngine.formatIstDisplay(nextCycle.nextDueAt),
        timeliness: timeliness,
        driveFileUrl: driveFileUrl
      };
    });
  }

  function isDuplicateSubmission(cycleId, idempotencyKey, submissionToken, ss) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
    if (!sh || sh.getLastRow() < SCHEMA.COMPLETION_START_ROW) {
      return false;
    }
    const numRows = sh.getLastRow() - SCHEMA.COMPLETION_START_ROW + 1;
    const rows = sh.getRange(SCHEMA.COMPLETION_START_ROW, 1, numRows, 21).getValues();
    for (let i = 0; i < rows.length; i++) {
      const existingCycle = String(rows[i][SCHEMA.COMPLETION_COLS.CYCLE_ID] || '').trim();
      const existingKey = String(rows[i][SCHEMA.COMPLETION_COLS.IDEMPOTENCY_KEY] || '').trim();
      const existingToken = String(rows[i][SCHEMA.COMPLETION_COLS.SUBMISSION_TOKEN] || '').trim();
      if (existingCycle === cycleId || existingKey === idempotencyKey) {
        return true;
      }
      if (submissionToken && existingToken && existingToken === submissionToken) {
        return true;
      }
    }
    return false;
  }

  function mapCompletionRow(r, rowNum) {
    const empEmail = SecurityService.normalizeEmail(r[SCHEMA.COMPLETION_COLS.EMPLOYEE_EMAIL]);
    const compDate = DateRecurrenceEngine.parseIsoDate(r[SCHEMA.COMPLETION_COLS.COMPLETED_AT]);
    const verDate = DateRecurrenceEngine.parseIsoDate(r[SCHEMA.COMPLETION_COLS.VERIFIED_AT]);
    let waShared = false;
    try {
      waShared = SecurityService.parseBooleanInput(r[SCHEMA.COMPLETION_COLS.WHATSAPP_SHARED], false, 'WhatsApp Shared');
    } catch (ignore) {
      waShared = false;
    }
    return {
      rowNumber: rowNum,
      completionId: String(r[SCHEMA.COMPLETION_COLS.COMPLETION_ID] || ''),
      taskId: String(r[SCHEMA.COMPLETION_COLS.TASK_ID] || ''),
      taskName: String(r[SCHEMA.COMPLETION_COLS.TASK_NAME] || ''),
      priority: String(r[SCHEMA.COMPLETION_COLS.PRIORITY] || ''),
      cycleId: String(r[SCHEMA.COMPLETION_COLS.CYCLE_ID] || ''),
      employeeName: String(r[SCHEMA.COMPLETION_COLS.EMPLOYEE_NAME] || ''),
      employeeEmail: empEmail,
      completedAtDisplay: compDate ? DateRecurrenceEngine.formatIstDisplay(compDate) : String(r[SCHEMA.COMPLETION_COLS.COMPLETED_AT] || ''),
      timeliness: String(r[SCHEMA.COMPLETION_COLS.TIMELINESS] || ''),
      delayHours: Number(r[SCHEMA.COMPLETION_COLS.DELAY_HOURS] || 0),
      ticketId: String(r[SCHEMA.COMPLETION_COLS.TICKET_ID] || ''),
      whatsappShared: waShared,
      proofRef: String(r[SCHEMA.COMPLETION_COLS.PROOF_REF] || ''),
      remarks: String(r[SCHEMA.COMPLETION_COLS.EMPLOYEE_REMARKS] || ''),
      driveFileUrl: String(r[SCHEMA.COMPLETION_COLS.DRIVE_FILE_URL] || ''),
      channel: String(r[SCHEMA.COMPLETION_COLS.SUBMISSION_CHANNEL] || ''),
      verificationStatus: String(r[SCHEMA.COMPLETION_COLS.VERIFICATION_STATUS] || CONFIG.VERIFICATION_STATUS.PENDING),
      verifiedBy: String(r[SCHEMA.COMPLETION_COLS.VERIFIED_BY] || ''),
      verifiedAtDisplay: verDate ? DateRecurrenceEngine.formatIstDisplay(verDate) : '',
      managerRemarks: String(r[SCHEMA.COMPLETION_COLS.MANAGER_REMARKS] || '')
    };
  }

  /**
   * Internal server helper to resolve a completion record by ID before server-side RBAC / manager checks.
   */
  function findCompletionById(completionId, ss) {
    const targetId = String(completionId || '').trim();
    if (!targetId) return null;
    const target = SettingsService.resolveSpreadsheet(ss);
    const sh = target.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
    if (!sh || sh.getLastRow() < SCHEMA.COMPLETION_START_ROW) {
      return null;
    }
    const numRows = sh.getLastRow() - SCHEMA.COMPLETION_START_ROW + 1;
    const rows = sh.getRange(SCHEMA.COMPLETION_START_ROW, 1, numRows, 25).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      if (String(rows[i][SCHEMA.COMPLETION_COLS.COMPLETION_ID] || '').trim() === targetId) {
        return mapCompletionRow(rows[i], SCHEMA.COMPLETION_START_ROW + i);
      }
    }
    return null;
  }

  function listCompletionsForActor(limit, context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    const sh = ss.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
    if (!sh || sh.getLastRow() < SCHEMA.COMPLETION_START_ROW) {
      return [];
    }

    let taskMap = null;
    let userMap = null;
    if (actor.roles.manager && !actor.roles.admin) {
      taskMap = {};
      TaskService.listAllTasks(ss).forEach(function (t) {
        taskMap[t.taskId] = t;
      });
      userMap = {};
      SettingsService.listUsers(ss).forEach(function (u) {
        userMap[u.email] = u;
      });
    }

    const numRows = sh.getLastRow() - SCHEMA.COMPLETION_START_ROW + 1;
    const rows = sh.getRange(SCHEMA.COMPLETION_START_ROW, 1, numRows, 25).getValues();
    const out = [];
    const maxItems = limit || 60;

    for (let i = rows.length - 1; i >= 0 && out.length < maxItems; i--) {
      const r = rows[i];
      const empEmail = SecurityService.normalizeEmail(r[SCHEMA.COMPLETION_COLS.EMPLOYEE_EMAIL]);
      const taskId = String(r[SCHEMA.COMPLETION_COLS.TASK_ID] || '').trim();

      if (!actor.roles.admin) {
        if (actor.roles.manager) {
          const fallbackMgr = userMap[empEmail] ? userMap[empEmail].managerEmail : '';
          const taskRef = taskMap[taskId] || { managerEmail: fallbackMgr };
          if (empEmail !== actor.email && !ManagerService.canManageTask(actor, taskRef, ss)) {
            continue;
          }
        } else if (empEmail !== actor.email) {
          continue;
        }
      }

      out.push(mapCompletionRow(r, SCHEMA.COMPLETION_START_ROW + i));
    }
    return out;
  }

  return {
    submitCompletion: submitCompletion,
    isDuplicateSubmission: isDuplicateSubmission,
    findCompletionById: findCompletionById,
    listCompletionsForActor: listCompletionsForActor
  };
})();
