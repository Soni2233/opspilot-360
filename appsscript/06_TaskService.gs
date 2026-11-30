/**
 * @fileoverview Task Master CRUD (Admin only), Recurring Task Generator (syncAndRepairCycles),
 * Priority support, period-level duplicate protection, and atomic next-cycle creation.
 */

const TaskService = (function () {
  const MAX_COLLISION_RETRIES = 100;

  function parseSheetBool(rawVal, defaultVal) {
    try {
      return SecurityService.parseBooleanInput(rawVal, defaultVal, 'Sheet Flag');
    } catch (ignore) {
      return Boolean(defaultVal);
    }
  }

  function parseValidatedDueDateInput(rawVal, label) {
    const str = rawVal === null || rawVal === undefined ? '' : String(rawVal).trim();
    if (!str) {
      throw SecurityService.createPublicError('INVALID_DATE', (label || 'Due date') + ' cannot be empty or missing.');
    }
    const parsed = DateRecurrenceEngine.parseIsoDate(str);
    if (!parsed || isNaN(parsed.getTime())) {
      throw SecurityService.createPublicError(
        'INVALID_DATE',
        'Invalid ' + (label || 'due date') + ': "' + str + '". Expected valid YYYY-MM-DD or ISO timestamp.'
      );
    }
    return parsed;
  }

  function listAllTasks(ss, nowOverride) {
    const target = SettingsService.resolveSpreadsheet(ss);
    const sh = target.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
    if (!sh || sh.getLastRow() < SCHEMA.TASK_MASTER_START_ROW) {
      return [];
    }

    const lastRow = sh.getLastRow();
    const numRows = lastRow - SCHEMA.TASK_MASTER_START_ROW + 1;
    const rows = sh.getRange(SCHEMA.TASK_MASTER_START_ROW, 1, numRows, 27).getValues();
    const now = SettingsService.getEffectiveNow(target, nowOverride);
    const graceMin = SettingsService.getNumberSetting('PENDING_GRACE_MINUTES', 0, 0, 1440, target);

    const tasks = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const taskId = String(r[SCHEMA.TASK_COLS.TASK_ID] || '').trim();
      if (!taskId) continue;

      const active = parseSheetBool(r[SCHEMA.TASK_COLS.ACTIVE], false);
      const dueDate = DateRecurrenceEngine.parseIsoDate(r[SCHEMA.TASK_COLS.CURRENT_DUE_AT]);
      const startDate = DateRecurrenceEngine.parseIsoDate(r[SCHEMA.TASK_COLS.CYCLE_START_DATE]);
      const lastCompDate = DateRecurrenceEngine.parseIsoDate(r[SCHEMA.TASK_COLS.LAST_COMPLETED_AT]);

      let computedStatus = CONFIG.TASK_STATUS.INACTIVE;
      if (active) {
        if (dueDate) {
          const overdueThresholdMs = dueDate.getTime() + (graceMin * 60 * 1000);
          computedStatus = now.getTime() > overdueThresholdMs ? CONFIG.TASK_STATUS.OVERDUE : CONFIG.TASK_STATUS.PENDING;
        } else {
          computedStatus = CONFIG.TASK_STATUS.PENDING;
        }
      }

      tasks.push({
        rowNumber: SCHEMA.TASK_MASTER_START_ROW + i,
        taskId: taskId,
        taskName: String(r[SCHEMA.TASK_COLS.TASK_NAME] || '').trim(),
        category: String(r[SCHEMA.TASK_COLS.CATEGORY] || '').trim(),
        priority: String(r[SCHEMA.TASK_COLS.PRIORITY] || CONFIG.PRIORITIES.MEDIUM).trim(),
        employeeName: String(r[SCHEMA.TASK_COLS.EMPLOYEE_NAME] || '').trim(),
        employeeEmail: SecurityService.normalizeEmail(r[SCHEMA.TASK_COLS.EMPLOYEE_EMAIL]),
        managerEmail: SecurityService.normalizeEmail(r[SCHEMA.TASK_COLS.MANAGER_EMAIL]),
        frequencyType: String(r[SCHEMA.TASK_COLS.FREQUENCY_TYPE] || '').trim(),
        frequencyDays: parseInt(r[SCHEMA.TASK_COLS.FREQUENCY_DAYS], 10) || 1,
        dueTime: formatDueTimeCell(r[SCHEMA.TASK_COLS.DUE_TIME]),
        requiresTicketId: parseSheetBool(r[SCHEMA.TASK_COLS.REQUIRES_TICKET_ID], false),
        requiresProof: parseSheetBool(r[SCHEMA.TASK_COLS.REQUIRES_PROOF], true),
        active: active,
        currentCycleId: String(r[SCHEMA.TASK_COLS.CURRENT_CYCLE_ID] || '').trim(),
        cycleNumber: parseInt(r[SCHEMA.TASK_COLS.CYCLE_NUMBER], 10) || 1,
        cycleStartDate: startDate,
        cycleStartDisplay: startDate ? DateRecurrenceEngine.formatIstTimestamp(startDate) : '',
        currentDueAt: dueDate,
        currentDueAtIso: dueDate ? DateRecurrenceEngine.formatIstTimestamp(dueDate) : '',
        currentDueDisplay: dueDate ? DateRecurrenceEngine.formatIstDisplay(dueDate) : '',
        currentStatus: computedStatus,
        lastCompletedAt: lastCompDate,
        lastCompletedDisplay: lastCompDate ? DateRecurrenceEngine.formatIstDisplay(lastCompDate) : '',
        lastCompletedBy: String(r[SCHEMA.TASK_COLS.LAST_COMPLETED_BY] || '').trim(),
        lastProofRef: String(r[SCHEMA.TASK_COLS.LAST_PROOF_REF] || '').trim(),
        lastVerificationStatus: String(r[SCHEMA.TASK_COLS.LAST_VERIFICATION_STATUS] || '').trim(),
        notificationState: String(r[SCHEMA.TASK_COLS.NOTIFICATION_STATE] || CONFIG.NOTIFICATION_STATE.NONE).trim(),
        sopNotes: String(r[SCHEMA.TASK_COLS.SOP_NOTES] || '').trim()
      });
    }
    return tasks;
  }

  function formatDueTimeCell(val) {
    if (val instanceof Date && !isNaN(val.getTime())) {
      const p = DateRecurrenceEngine.getIstParts(val);
      return String(p.hour).padStart(2, '0') + ':' + String(p.minute).padStart(2, '0');
    }
    const s = String(val || '18:00').trim();
    return /^([01]\d|2[0-3]):[0-5]\d$/.test(s) ? s : '18:00';
  }

  function getTaskById(taskId, ss, nowOverride) {
    const targetId = String(taskId || '').trim();
    const tasks = listAllTasks(ss, nowOverride);
    for (let i = 0; i < tasks.length; i++) {
      if (tasks[i].taskId === targetId) {
        return tasks[i];
      }
    }
    return null;
  }

  function listTasksForActor(context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    const all = listAllTasks(ss, ctx.nowOverride);
    if (actor.roles.admin) {
      return all;
    }
    if (actor.roles.manager) {
      return all.filter(function (t) {
        return t.employeeEmail === actor.email || ManagerService.canManageTask(actor, t, ss);
      });
    }
    return all.filter(function (t) {
      return t.active && t.employeeEmail === actor.email;
    });
  }

  function saveTask(input, context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Save / Modify Task Master', ss);

    if (!input || typeof input !== 'object' || Array.isArray(input)) {
      throw SecurityService.createPublicError('INVALID_INPUT', 'Task payload must be an object.');
    }

    const taskName = SecurityService.validateText(input.taskName, 3, 80, 'Task Name');
    const employeeEmail = SecurityService.normalizeEmail(input.employeeEmail);
    if (!SecurityService.isValidEmail(employeeEmail)) {
      throw SecurityService.createPublicError('INVALID_EMAIL', 'Assigned Employee Email is invalid.');
    }
    const empUser = SettingsService.getUserByEmail(employeeEmail, ss);
    const employeeName = SecurityService.validateText(
      input.employeeName || (empUser ? empUser.name : employeeEmail.split('@')[0]),
      2, 60, 'Employee Name'
    );

    const fallbackMgr = SettingsService.getSetting('DEFAULT_MANAGER_EMAIL', ss);
    const managerEmail = SecurityService.normalizeEmail(
      input.managerEmail || (empUser && empUser.managerEmail ? empUser.managerEmail : fallbackMgr)
    );
    if (!SecurityService.isValidEmail(managerEmail)) {
      throw SecurityService.createPublicError('INVALID_EMAIL', 'Manager Email is invalid.');
    }

    const frequencyType = String(input.frequencyType || '').trim();
    if (frequencyType !== CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY && frequencyType !== CONFIG.FREQUENCY_TYPES.EVERY_N_DAYS) {
      throw SecurityService.createPublicError('INVALID_FREQUENCY', 'Frequency Type must be DAILY_WORKING_DAY or EVERY_N_DAYS.');
    }

    const frequencyDays = frequencyType === CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY
      ? 1
      : parseInt(input.frequencyDays, 10);
    if (isNaN(frequencyDays) || frequencyDays < 1 || frequencyDays > 365) {
      throw SecurityService.createPublicError('INVALID_FREQUENCY_DAYS', 'Frequency Days must be an integer between 1 and 365.');
    }

    const priority = [CONFIG.PRIORITIES.HIGH, CONFIG.PRIORITIES.MEDIUM, CONFIG.PRIORITIES.LOW].indexOf(String(input.priority || '')) !== -1
      ? String(input.priority)
      : CONFIG.PRIORITIES.MEDIUM;

    const dueTimeRaw = String(input.dueTime || '18:00').trim();
    if (dueTimeRaw && !/^([01]\d|2[0-3]):[0-5]\d$/.test(dueTimeRaw)) {
      throw SecurityService.createPublicError('INVALID_TIME', 'Due Time must be HH:mm (24-hour IST).');
    }
    const dueTime = dueTimeRaw || '18:00';

    const category = input.category === CONFIG.TASK_CATEGORIES.DAILY_WHATSAPP
      ? CONFIG.TASK_CATEGORIES.DAILY_WHATSAPP
      : CONFIG.TASK_CATEGORIES.PORTAL_TASK;
    const requiresTicketId = SecurityService.parseBooleanInput(
      input.requiresTicketId,
      category === CONFIG.TASK_CATEGORIES.PORTAL_TASK,
      'Requires Ticket ID'
    );
    const requiresProof = SecurityService.parseBooleanInput(input.requiresProof, true, 'Requires Proof');
    const active = SecurityService.parseBooleanInput(input.active, true, 'Active');
    const sopNotes = SecurityService.sanitizeForSheet(String(input.sopNotes || '').slice(0, 500));
    const hasDueOverride = Object.prototype.hasOwnProperty.call(input, 'currentDueAtIso');
    const validatedDueOverride = hasDueOverride
      ? parseValidatedDueDateInput(input.currentDueAtIso, 'Current Due Date (currentDueAtIso)')
      : null;

    return SecurityService.withScriptLock(function () {
      const sh = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
      const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
      const existingId = String(input.taskId || '').trim();
      const existing = existingId ? getTaskById(existingId, ss, now) : null;

      if (existingId && !existing) {
        throw SecurityService.createPublicError('TASK_NOT_FOUND', 'Task ID not found: ' + existingId);
      }

      if (existing) {
        const r = existing.rowNumber;
        const dueAt = hasDueOverride ? validatedDueOverride : existing.currentDueAt;

        sh.getRange(r, 2, 1, 12).setValues([[
          taskName, category, priority, employeeName, employeeEmail, managerEmail,
          frequencyType, frequencyDays, dueTime, requiresTicketId, requiresProof, active
        ]]);
        if (hasDueOverride) {
          sh.getRange(r, SCHEMA.TASK_COLS.CURRENT_DUE_AT + 1).setValue(dueAt);
        }
        sh.getRange(r, SCHEMA.TASK_COLS.SOP_NOTES + 1).setValue(sopNotes);
        sh.getRange(r, SCHEMA.TASK_COLS.UPDATED_AT + 1, 1, 2).setValues([[now, actor.email]]);

        const actionLabel = !active && existing.active
          ? 'TASK_DEACTIVATED'
          : (employeeEmail !== existing.employeeEmail ? 'TASK_REASSIGNED' : 'TASK_UPDATED');

        AuditService.log({
          actorEmail: actor.email,
          actorRole: actor.role,
          actionType: actionLabel,
          targetEntity: existing.taskId,
          outcome: 'SUCCESS',
          details: 'Updated "' + taskName + '" [' + priority + '] assigned=' + employeeEmail + ', freq=' + frequencyType + '(' + frequencyDays + 'd), active=' + active
        }, ss, now);

        return { ok: true, taskId: existing.taskId, action: actionLabel };
      }

      const initialDue = hasDueOverride
        ? validatedDueOverride
        : DateRecurrenceEngine.calculateInitialDueDate(frequencyType, frequencyDays, dueTime, now, ss);
      if (!(initialDue instanceof Date) || isNaN(initialDue.getTime())) {
        throw SecurityService.createPublicError('INVALID_DATE', 'Missing or invalid initial due date for new task.');
      }

      const newTaskId = SettingsService.nextSequenceId(
        CONFIG.PROP_KEYS.SEQ_TASK,
        'TSK-',
        3,
        ss,
        CONFIG.SHEETS.TASK_MASTER,
        SCHEMA.TASK_MASTER_START_ROW
      );
      const cycleNumber = 1;
      const cycleId = newTaskId + '-C0001';

      const newRowNum = Math.max(SCHEMA.TASK_MASTER_START_ROW, sh.getLastRow() + 1);
      const statusFormula = SheetSetupService.buildTaskMasterStatusFormula(newRowNum);

      sh.getRange(newRowNum, 1, 1, 27).setValues([[
        newTaskId, taskName, category, priority, employeeName, employeeEmail, managerEmail,
        frequencyType, frequencyDays, dueTime, requiresTicketId, requiresProof, active,
        cycleId, cycleNumber, now, initialDue, statusFormula,
        '', '', '', '', CONFIG.NOTIFICATION_STATE.NONE, sopNotes, now, now, actor.email
      ]]);
      sh.getRange(newRowNum, 16, 1, 2).setNumberFormat('yyyy-mm-dd hh:mm');

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'TASK_CREATED',
        targetEntity: newTaskId,
        outcome: 'SUCCESS',
        details: 'Created "' + taskName + '" [' + priority + '] cycle=' + cycleId + ' assigned=' + employeeEmail + ' due=' + DateRecurrenceEngine.formatIstDisplay(initialDue)
      }, ss, now);

      return { ok: true, taskId: newTaskId, cycleId: cycleId, action: 'TASK_CREATED' };
    });
  }

  function setTaskActive(taskId, activeFlag, context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Toggle Task Active Status', ss);

    const cleanTaskId = String(taskId || '').trim();
    if (!cleanTaskId) {
      throw SecurityService.createPublicError('INVALID_INPUT', 'Task ID is required.');
    }
    const activeBool = SecurityService.parseBooleanInput(activeFlag, undefined, 'activeFlag');

    return SecurityService.withScriptLock(function () {
      const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
      const task = getTaskById(cleanTaskId, ss, now);
      if (!task) {
        throw SecurityService.createPublicError('TASK_NOT_FOUND', 'Task ID not found: ' + cleanTaskId);
      }
      const sh = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
      sh.getRange(task.rowNumber, SCHEMA.TASK_COLS.ACTIVE + 1).setValue(activeBool);
      sh.getRange(task.rowNumber, SCHEMA.TASK_COLS.UPDATED_AT + 1, 1, 2).setValues([[now, actor.email]]);

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: activeBool ? 'TASK_REACTIVATED' : 'TASK_DEACTIVATED',
        targetEntity: task.taskId,
        outcome: 'SUCCESS',
        details: 'Set Active=' + activeBool + ' for ' + task.taskName
      }, ss, now);

      return { ok: true, taskId: task.taskId, active: activeBool };
    });
  }

  /**
   * Builds a map of existing Cycle IDs and Recurrence Period Keys (TaskID|yyyy-MM-dd)
   * from Completion History to guarantee zero duplicate cycles for the same period.
   */
  function loadCompletedKeysMap(ss) {
    const byCycle = {};
    const byPeriod = {};
    const ch = ss.getSheetByName(CONFIG.SHEETS.COMPLETION_HISTORY);
    if (!ch || ch.getLastRow() < SCHEMA.COMPLETION_START_ROW) {
      return { byCycle: byCycle, byPeriod: byPeriod };
    }
    const numRows = ch.getLastRow() - SCHEMA.COMPLETION_START_ROW + 1;
    const rows = ch.getRange(SCHEMA.COMPLETION_START_ROW, 1, numRows, 10).getValues();
    rows.forEach(function (r) {
      const cid = String(r[SCHEMA.COMPLETION_COLS.CYCLE_ID] || '').trim();
      const tid = String(r[SCHEMA.COMPLETION_COLS.TASK_ID] || '').trim();
      const due = DateRecurrenceEngine.parseIsoDate(r[SCHEMA.COMPLETION_COLS.DUE_AT]);
      if (cid) {
        byCycle[cid] = {
          completedAt: DateRecurrenceEngine.parseIsoDate(r[SCHEMA.COMPLETION_COLS.COMPLETED_AT]),
          recordedBy: String(r[SCHEMA.COMPLETION_COLS.EMPLOYEE_EMAIL] || ''),
          dueAt: due
        };
      }
      if (tid && due) {
        byPeriod[DateRecurrenceEngine.buildPeriodKey(tid, due)] = cid;
      }
    });
    return { byCycle: byCycle, byPeriod: byPeriod };
  }

  /**
   * Recurring Task Generator & Self-Healing Synchronizer.
   * Must be called inside LockService.
   * - Repairs interrupted half-finished completions if Completion History already recorded Current Cycle ID.
   * - Initializes missing Cycle ID / Due Date on newly added/manually edited Task Master rows.
   * - Never generates a duplicate cycle if a cycle already exists for that same recurrence period.
   */
  function findNextUncollidedDueDate(task, candidateDue, completedMaps, ss, nowForAudit) {
    let nextDue = candidateDue;
    let guard = 0;
    while (completedMaps.byPeriod[DateRecurrenceEngine.buildPeriodKey(task.taskId, nextDue)] && guard < MAX_COLLISION_RETRIES) {
      const prevTime = nextDue.getTime();
      const stepped = DateRecurrenceEngine.calculateNextDueDate(
        Object.assign({}, task, { currentDueAt: nextDue }),
        nextDue,
        ss
      );
      if (!(stepped instanceof Date) || isNaN(stepped.getTime()) || stepped.getTime() <= prevTime) {
        AuditService.log({
          actorEmail: 'SYSTEM_TRIGGER',
          actorRole: CONFIG.ROLES.SYSTEM,
          actionType: 'RECURRENCE_NON_ADVANCING',
          targetEntity: task.taskId,
          outcome: 'ERROR',
          details: 'Cycle progression stalled without advancing past period ' + DateRecurrenceEngine.buildPeriodKey(task.taskId, nextDue)
        }, ss, nowForAudit);
        throw SecurityService.createPublicError(
          'RECURRENCE_COLLISION_LIMIT',
          'Cycle progression stalled for ' + task.taskId + ' while resolving period collision.'
        );
      }
      nextDue = stepped;
      guard++;
    }

    const resolvedKey = DateRecurrenceEngine.buildPeriodKey(task.taskId, nextDue);
    if (completedMaps.byPeriod[resolvedKey]) {
      AuditService.log({
        actorEmail: 'SYSTEM_TRIGGER',
        actorRole: CONFIG.ROLES.SYSTEM,
        actionType: 'RECURRENCE_COLLISION_LIMIT',
        targetEntity: task.taskId,
        outcome: 'ERROR',
        details: 'Reached max collision-retry limit (' + MAX_COLLISION_RETRIES + ') for period ' + resolvedKey
      }, ss, nowForAudit);
      throw SecurityService.createPublicError(
        'RECURRENCE_COLLISION_LIMIT',
        'Stopped cycle generation for ' + task.taskId + ': reached max collision-retry limit (' + MAX_COLLISION_RETRIES + ') without finding an uncompleted period.'
      );
    }
    return nextDue;
  }

  function syncAndRepairCycles(ss, nowOverride) {
    return SecurityService.withScriptLock(function () {
      const target = SettingsService.resolveSpreadsheet(ss);
      const now = SettingsService.getEffectiveNow(target, nowOverride);
      const sh = target.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
      const tasks = listAllTasks(target, now);
      const completedMaps = loadCompletedKeysMap(target);
      const seenTaskIds = {};
      const seenCycleIds = {};

      let repaired = 0;
      let initialized = 0;
      let skippedInvalid = 0;

      tasks.forEach(function (t) {
        if (seenTaskIds[t.taskId]) {
          AuditService.log({
            actorEmail: 'SYSTEM_TRIGGER',
            actorRole: CONFIG.ROLES.SYSTEM,
            actionType: 'DUPLICATE_TASK_DETECTED',
            targetEntity: t.taskId,
            outcome: 'ERROR',
            details: 'Duplicate Task Master row detected at row ' + t.rowNumber + '; skipped cycle generation.'
          }, target, now);
          skippedInvalid++;
          return;
        }
        seenTaskIds[t.taskId] = true;

        if (!t.active) {
          return;
        }
        if (!SecurityService.isValidEmail(t.employeeEmail)) {
          skippedInvalid++;
          AuditService.log({
            actorEmail: 'SYSTEM_TRIGGER',
            actorRole: CONFIG.ROLES.SYSTEM,
            actionType: 'TASK_SKIPPED',
            targetEntity: t.taskId,
            outcome: 'ERROR',
            details: 'Invalid Employee Email on active task: ' + t.employeeEmail
          }, target, now);
          return;
        }

        // Repair case: Completion History already recorded currentCycleId, but Task Master did not advance yet
        if (t.currentCycleId && completedMaps.byCycle[t.currentCycleId]) {
          const compRec = completedMaps.byCycle[t.currentCycleId];
          const advanced = advanceTaskToNextCycle(
            t,
            compRec.completedAt || now,
            compRec.recordedBy || 'SYSTEM_REPAIR',
            t.lastProofRef || 'Repaired from Completion History',
            target,
            completedMaps
          );
          seenCycleIds[advanced.nextCycleId] = true;
          repaired++;
          AuditService.log({
            actorEmail: 'SYSTEM_TRIGGER',
            actorRole: CONFIG.ROLES.SYSTEM,
            actionType: 'CYCLE_REPAIRED',
            targetEntity: t.currentCycleId,
            outcome: 'SUCCESS',
            details: 'Synchronized Task Master next cycle (' + advanced.nextCycleId + ') from existing Completion History record'
          }, target, now);
          return;
        }

        // Initialize missing cycle/due date if task was manually added to sheet without cycle metadata
        if (!t.currentCycleId || !t.currentDueAt) {
          let nextNum = Math.max(1, t.cycleNumber || 1);
          let newCid = t.currentCycleId || (t.taskId + '-C' + String(nextNum).padStart(4, '0'));
          let cidGuard = 0;
          while ((completedMaps.byCycle[newCid] || seenCycleIds[newCid]) && cidGuard < MAX_COLLISION_RETRIES) {
            nextNum++;
            newCid = t.taskId + '-C' + String(nextNum).padStart(4, '0');
            cidGuard++;
          }
          if (completedMaps.byCycle[newCid] || seenCycleIds[newCid]) {
            AuditService.log({
              actorEmail: 'SYSTEM_TRIGGER',
              actorRole: CONFIG.ROLES.SYSTEM,
              actionType: 'RECURRENCE_COLLISION_LIMIT',
              targetEntity: t.taskId,
              outcome: 'ERROR',
              details: 'Reached max collision-retry limit (' + MAX_COLLISION_RETRIES + ') assigning Cycle ID for ' + t.taskId
            }, target, now);
            throw SecurityService.createPublicError(
              'RECURRENCE_COLLISION_LIMIT',
              'Stopped cycle initialization for ' + t.taskId + ': unable to allocate non-duplicate Cycle ID after ' + MAX_COLLISION_RETRIES + ' retries.'
            );
          }
          seenCycleIds[newCid] = true;

          const baseDue = t.currentDueAt || DateRecurrenceEngine.calculateInitialDueDate(t.frequencyType, t.frequencyDays, t.dueTime, now, target);
          const initDue = findNextUncollidedDueDate(t, baseDue, completedMaps, target, now);
          sh.getRange(t.rowNumber, SCHEMA.TASK_COLS.CURRENT_CYCLE_ID + 1, 1, 4).setValues([[newCid, nextNum, now, initDue]]);
          initialized++;
          AuditService.log({
            actorEmail: 'SYSTEM_TRIGGER',
            actorRole: CONFIG.ROLES.SYSTEM,
            actionType: 'CYCLE_INITIALIZED',
            targetEntity: newCid,
            outcome: 'SUCCESS',
            details: 'Initialized missing cycle for ' + t.taskName + ' due ' + DateRecurrenceEngine.formatIstDisplay(initDue)
          }, target, now);
          return;
        }

        // Duplicate period guard on active open cycle row (same period already completed under another cycle ID)
        seenCycleIds[t.currentCycleId] = true;
        const currentPeriodKey = DateRecurrenceEngine.buildPeriodKey(t.taskId, t.currentDueAt);
        const completedCidForPeriod = completedMaps.byPeriod[currentPeriodKey];
        if (completedCidForPeriod && completedCidForPeriod !== t.currentCycleId) {
          const shiftedDue = findNextUncollidedDueDate(t, t.currentDueAt, completedMaps, target, now);
          sh.getRange(t.rowNumber, SCHEMA.TASK_COLS.CURRENT_DUE_AT + 1).setValue(shiftedDue);
          sh.getRange(t.rowNumber, SCHEMA.TASK_COLS.UPDATED_AT + 1, 1, 2).setValues([[now, 'SYSTEM_TRIGGER']]);
          repaired++;
          AuditService.log({
            actorEmail: 'SYSTEM_TRIGGER',
            actorRole: CONFIG.ROLES.SYSTEM,
            actionType: 'CYCLE_PERIOD_REPAIRED',
            targetEntity: t.currentCycleId,
            outcome: 'SUCCESS',
            details: 'Shifted colliding due date from period ' + currentPeriodKey + ' to ' + DateRecurrenceEngine.formatIstDisplay(shiftedDue)
          }, target, now);
        }
      });

      return { repaired: repaired, initialized: initialized, skippedInvalid: skippedInvalid };
    });
  }

  /**
   * Atomically advances Task Master to the next recurring cycle exactly once.
   * Guarded against duplicate Cycle IDs and duplicate same-period due dates.
   */
  function advanceTaskToNextCycle(task, completionTime, actorEmail, proofSummary, ss, preloadedMaps) {
    const sh = ss.getSheetByName(CONFIG.SHEETS.TASK_MASTER);
    const currentCellCycleId = String(sh.getRange(task.rowNumber, SCHEMA.TASK_COLS.CURRENT_CYCLE_ID + 1).getValue() || '').trim();
    if (currentCellCycleId !== task.currentCycleId) {
      throw SecurityService.createPublicError(
        'CYCLE_CONFLICT',
        'Cycle state changed concurrently (' + currentCellCycleId + ' != ' + task.currentCycleId + '). Aborting duplicate cycle generation.'
      );
    }

    const maps = preloadedMaps || loadCompletedKeysMap(ss);
    const nextCycleNumber = task.cycleNumber + 1;
    const nextCycleId = task.taskId + '-C' + String(nextCycleNumber).padStart(4, '0');
    if (maps.byCycle[nextCycleId]) {
      throw SecurityService.createPublicError('DUPLICATE_CYCLE_ID', 'Cycle ID ' + nextCycleId + ' already exists.');
    }

    const baseNextDueAt = DateRecurrenceEngine.calculateNextDueDate(task, completionTime, ss);
    const nextDueAt = findNextUncollidedDueDate(task, baseNextDueAt, maps, ss, completionTime);

    sh.getRange(task.rowNumber, SCHEMA.TASK_COLS.CURRENT_CYCLE_ID + 1, 1, 4).setValues([[
      nextCycleId,
      nextCycleNumber,
      completionTime,
      nextDueAt
    ]]);

    sh.getRange(task.rowNumber, SCHEMA.TASK_COLS.LAST_COMPLETED_AT + 1, 1, 5).setValues([[
      completionTime,
      actorEmail,
      SecurityService.sanitizeForSheet(proofSummary),
      CONFIG.VERIFICATION_STATUS.PENDING,
      CONFIG.NOTIFICATION_STATE.NONE
    ]]);

    sh.getRange(task.rowNumber, SCHEMA.TASK_COLS.UPDATED_AT + 1, 1, 2).setValues([[
      completionTime,
      actorEmail
    ]]);

    return {
      nextCycleId: nextCycleId,
      nextCycleNumber: nextCycleNumber,
      nextDueAt: nextDueAt
    };
  }

  return {
    listAllTasks: listAllTasks,
    getTaskById: getTaskById,
    listTasksForActor: listTasksForActor,
    saveTask: saveTask,
    setTaskActive: setTaskActive,
    syncAndRepairCycles: syncAndRepairCycles,
    advanceTaskToNextCycle: advanceTaskToNextCycle
  };
})();
