/**
 * @fileoverview Append-only Audit Log writer recording security events, role changes,
 * task mutations, completions, verifications, notifications, acknowledgements, and errors.
 */

const AuditService = (function () {
  const PENDING_QUEUE_KEY = 'OPSPILOT_AUDIT_PENDING_QUEUE';
  const MAX_PENDING_QUEUE = 50;

  function loadPendingQueue() {
    try {
      const raw = PropertiesService.getScriptProperties().getProperty(PENDING_QUEUE_KEY);
      if (!raw) return [];
      const parsed = JSON.parse(raw);
      return Array.isArray(parsed) ? parsed : [];
    } catch (err) {
      console.error('[OpsPilot360][AuditService] Failed to read pending audit queue:', err && err.message ? err.message : err);
      return [];
    }
  }

  function savePendingQueue(queue) {
    try {
      const props = PropertiesService.getScriptProperties();
      if (!queue || !queue.length) {
        props.deleteProperty(PENDING_QUEUE_KEY);
      } else {
        const trimmed = queue.slice(-MAX_PENDING_QUEUE);
        props.setProperty(PENDING_QUEUE_KEY, JSON.stringify(trimmed));
      }
    } catch (err) {
      console.error('[OpsPilot360][AuditService] CRITICAL: Failed to persist pending audit queue:', err && err.message ? err.message : err);
    }
  }

  function sanitizeAuditPayload(entry, timestampStr, envLabel) {
    const e = entry || {};
    return {
      timestampStr: timestampStr,
      actorEmail: SecurityService.sanitizeForSheet(e.actorEmail || 'SYSTEM'),
      actorRole: SecurityService.sanitizeForSheet(e.actorRole || 'System'),
      actionType: SecurityService.sanitizeForSheet(e.actionType || 'EVENT'),
      targetEntity: SecurityService.sanitizeForSheet(e.targetEntity || ''),
      outcome: SecurityService.sanitizeForSheet(e.outcome || 'SUCCESS'),
      details: SecurityService.sanitizeForSheet(String(e.details || '').slice(0, 500)),
      envLabel: envLabel || 'TEST'
    };
  }

  function appendSanitizedRowLocked(target, sheet, payload) {
    const auditId = SettingsService.nextSequenceId(
      CONFIG.PROP_KEYS.SEQ_AUDIT,
      'AUD-',
      6,
      target,
      CONFIG.SHEETS.AUDIT_LOG,
      SCHEMA.AUDIT_START_ROW
    );
    const row = [
      auditId,
      payload.timestampStr,
      payload.actorEmail,
      payload.actorRole,
      payload.actionType,
      payload.targetEntity,
      payload.outcome,
      payload.details,
      payload.envLabel
    ];
    const writeRow = Math.max(SCHEMA.AUDIT_START_ROW, sheet.getLastRow() + 1);
    sheet.getRange(writeRow, 1, 1, row.length).setValues([row]);
    return { auditId: auditId, rowNumber: writeRow };
  }

  function flushPendingEventsLocked(target, sheet) {
    const queue = loadPendingQueue();
    if (!queue.length) return 0;
    const targetId = target.getId();
    const isSandbox = target.getName().indexOf('[TEST]') === 0;
    const remaining = [];
    let flushed = 0;

    queue.forEach(function (item) {
      const matchesTarget = item.ssId ? item.ssId === targetId : !isSandbox;
      if (!matchesTarget) {
        remaining.push(item);
        return;
      }
      try {
        appendSanitizedRowLocked(target, sheet, item.payload);
        flushed++;
      } catch (err) {
        console.error('[OpsPilot360][AuditService] Failed to flush queued audit event:', err && err.message ? err.message : err);
        remaining.push(item);
      }
    });

    if (flushed > 0 || remaining.length !== queue.length) {
      savePendingQueue(remaining);
    }
    return flushed;
  }

  function flushPendingEvents(ss) {
    return SecurityService.withScriptLock(function () {
      const target = ss || SettingsService.resolveSpreadsheet();
      const sheet = target ? target.getSheetByName(CONFIG.SHEETS.AUDIT_LOG) : null;
      if (!target || !sheet) {
        return 0;
      }
      return flushPendingEventsLocked(target, sheet);
    });
  }

  function getPendingFallbackCount(ss) {
    const queue = loadPendingQueue();
    if (!ss) return queue.length;
    const targetId = ss.getId();
    const isSandbox = ss.getName().indexOf('[TEST]') === 0;
    return queue.filter(function (item) {
      return item.ssId ? item.ssId === targetId : !isSandbox;
    }).length;
  }

  function log(entry, ss, nowOverride) {
    let targetForClock = null;
    try {
      targetForClock = ss || SpreadsheetApp.getActiveSpreadsheet();
    } catch (ignore) {
      targetForClock = ss || null;
    }

    let now;
    try {
      now = targetForClock
        ? SettingsService.getEffectiveNow(targetForClock, nowOverride)
        : (nowOverride instanceof Date ? nowOverride : new Date());
    } catch (err) {
      now = nowOverride instanceof Date ? nowOverride : new Date();
    }

    let timestampStr = '';
    try {
      timestampStr = DateRecurrenceEngine.formatIstTimestamp(now);
    } catch (err) {
      timestampStr = new Date().toISOString();
    }

    let envLabel = 'TEST';
    try {
      envLabel = targetForClock ? (SettingsService.isTestMode(targetForClock) ? 'TEST' : 'PROD') : 'PROD';
    } catch (ignore) {}

    const payload = sanitizeAuditPayload(entry, timestampStr, envLabel);

    try {
      return SecurityService.withScriptLock(function () {
        const target = ss || SettingsService.resolveSpreadsheet();
        const sheet = target ? target.getSheetByName(CONFIG.SHEETS.AUDIT_LOG) : null;
        if (!target || !sheet) {
          throw new Error('Audit Log sheet is unavailable');
        }
        flushPendingEventsLocked(target, sheet);
        const res = appendSanitizedRowLocked(target, sheet, payload);
        return { ok: true, auditId: res.auditId, rowNumber: res.rowNumber, buffered: false };
      }, undefined, { skipFlush: true });
    } catch (err) {
      const targetId = targetForClock && targetForClock.getId ? targetForClock.getId() : '';
      const msg = err && err.message ? err.message : String(err);
      console.error('[OpsPilot360][AuditService] Append failed; buffering audit event (' + payload.actionType + '): ' + msg);
      const queue = loadPendingQueue();
      queue.push({ ssId: targetId, payload: payload });
      savePendingQueue(queue);
      return { ok: false, buffered: true, error: msg };
    }
  }

  function getRecentEntries(limit, ss) {
    const target = SettingsService.resolveSpreadsheet(ss);
    const sheet = target.getSheetByName(CONFIG.SHEETS.AUDIT_LOG);
    if (!sheet) {
      return [];
    }
    try { SpreadsheetApp.flush(); } catch (ignore) {}
    if (sheet.getLastRow() < SCHEMA.AUDIT_START_ROW) {
      return [];
    }
    const lastRow = sheet.getLastRow();
    const total = lastRow - SCHEMA.AUDIT_START_ROW + 1;
    const count = Math.min(total, limit || 60);
    const startRow = lastRow - count + 1;
    const rows = sheet.getRange(startRow, 1, count, 9).getValues();
    const result = [];
    for (let i = rows.length - 1; i >= 0; i--) {
      const r = rows[i];
      result.push({
        auditId: String(r[SCHEMA.AUDIT_COLS.AUDIT_ID] || ''),
        timestamp: String(r[SCHEMA.AUDIT_COLS.TIMESTAMP] || ''),
        actorEmail: String(r[SCHEMA.AUDIT_COLS.ACTOR_EMAIL] || ''),
        actorRole: String(r[SCHEMA.AUDIT_COLS.ACTOR_ROLE] || ''),
        actionType: String(r[SCHEMA.AUDIT_COLS.ACTION_TYPE] || ''),
        targetEntity: String(r[SCHEMA.AUDIT_COLS.TARGET_ENTITY] || ''),
        outcome: String(r[SCHEMA.AUDIT_COLS.OUTCOME] || ''),
        details: String(r[SCHEMA.AUDIT_COLS.DETAILS] || ''),
        environment: String(r[SCHEMA.AUDIT_COLS.ENVIRONMENT] || '')
      });
    }
    return result;
  }

  return {
    log: log,
    getRecentEntries: getRecentEntries,
    flushPendingEvents: flushPendingEvents,
    getPendingFallbackCount: getPendingFallbackCount
  };
})();
