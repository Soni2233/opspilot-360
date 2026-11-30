/**
 * @fileoverview Time-driven & Installable Trigger Manager + Health & Quota Monitor.
 * Prevents duplicate triggers, checks heartbeat freshness & daily mail quota,
 * and respects TEST_MODE so real emails are not emitted during test runs.
 */

const TriggerHealthService = (function () {
  const AUTOMATION_HANDLER = 'scheduledAutomationTick';
  const HEALTH_HANDLER = 'triggerHealthMonitorTick';
  const EDIT_HANDLER = 'handleInstallableEdit';

  const OWNED_SPECS = {};
  OWNED_SPECS[AUTOMATION_HANDLER] = { eventType: 'CLOCK' };
  OWNED_SPECS[HEALTH_HANDLER] = { eventType: 'CLOCK' };
  OWNED_SPECS[EDIT_HANDLER] = { eventType: 'ON_EDIT', source: 'SPREADSHEETS' };

  function isOwnedHandler(handlerName) {
    return Object.prototype.hasOwnProperty.call(OWNED_SPECS, String(handlerName || '').trim());
  }

  function isTriggerMatchingSpec(handlerName, eventType, source) {
    const spec = OWNED_SPECS[handlerName];
    if (!spec) return false;
    if (String(eventType || '') !== spec.eventType) return false;
    if (spec.source && source && String(source) !== spec.source) return false;
    return true;
  }

  function getScriptAppRef(context) {
    const ctx = context || {};
    if (ctx.isTestSandbox === true && ctx.mockScriptApp) {
      return ctx.mockScriptApp;
    }
    return ScriptApp;
  }

  function installAutomationTriggers(context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(Object.assign({ allowEffectiveFallback: true, spreadsheet: ss }, ctx));
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Install Automation Triggers', ss);

    return SecurityService.withScriptLock(function () {
      const scriptApp = getScriptAppRef(ctx);
      const existing = scriptApp.getProjectTriggers();
      const validOwnedHandlers = {};
      let unrelatedPreserved = 0;

      existing.forEach(function (tr) {
        const fn = tr.getHandlerFunction();
        if (!isOwnedHandler(fn)) {
          unrelatedPreserved++;
          return;
        }
        const matchesSpec = isTriggerMatchingSpec(fn, tr.getEventType(), tr.getTriggerSource());
        if (!matchesSpec || validOwnedHandlers[fn]) {
          scriptApp.deleteTrigger(tr);
        } else {
          validOwnedHandlers[fn] = true;
        }
      });

      const installed = [];

      if (!validOwnedHandlers[AUTOMATION_HANDLER]) {
        scriptApp.newTrigger(AUTOMATION_HANDLER).timeBased().everyHours(1).create();
        installed.push(AUTOMATION_HANDLER + ' (Every 1 hour)');
      }
      if (!validOwnedHandlers[HEALTH_HANDLER]) {
        scriptApp.newTrigger(HEALTH_HANDLER).timeBased().everyHours(4).create();
        installed.push(HEALTH_HANDLER + ' (Every 4 hours)');
      }
      if (!validOwnedHandlers[EDIT_HANDLER]) {
        scriptApp.newTrigger(EDIT_HANDLER).forSpreadsheet(ss).onEdit().create();
        installed.push(EDIT_HANDLER + ' (Spreadsheet onEdit)');
      }

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'TRIGGERS_INSTALLED',
        targetEntity: 'ScriptApp Triggers',
        outcome: 'SUCCESS',
        details: (installed.length ? 'Installed: ' + installed.join('; ') : 'All 3 owned triggers already active') +
          ' | Unrelated project triggers preserved: ' + unrelatedPreserved
      }, ss);

      return {
        ok: true,
        triggersInstalled: installed,
        unrelatedPreservedCount: unrelatedPreserved,
        activeTriggers: getTriggerStatus(ss, ctx)
      };
    });
  }

  function uninstallAutomationTriggers(context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(Object.assign({ allowEffectiveFallback: true, spreadsheet: ss }, ctx));
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Uninstall Automation Triggers', ss);

    return SecurityService.withScriptLock(function () {
      const scriptApp = getScriptAppRef(ctx);
      const triggers = scriptApp.getProjectTriggers();
      let removedCount = 0;
      let unrelatedPreservedCount = 0;

      triggers.forEach(function (tr) {
        if (isOwnedHandler(tr.getHandlerFunction())) {
          scriptApp.deleteTrigger(tr);
          removedCount++;
        } else {
          unrelatedPreservedCount++;
        }
      });

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'TRIGGERS_REMOVED',
        targetEntity: 'ScriptApp Triggers',
        outcome: 'SUCCESS',
        details: 'Removed ' + removedCount + ' OpsPilot-owned triggers; preserved ' + unrelatedPreservedCount + ' unrelated triggers'
      }, ss);

      return {
        ok: true,
        removedCount: removedCount,
        unrelatedPreservedCount: unrelatedPreservedCount
      };
    });
  }

  function getTriggerStatus(ss, options) {
    const target = SettingsService.resolveSpreadsheet(ss);
    const opts = options || {};
    const scriptApp = getScriptAppRef(opts);
    let ownedTriggers = [];
    let unrelatedTriggerCount = 0;

    try {
      scriptApp.getProjectTriggers().forEach(function (tr) {
        const handler = tr.getHandlerFunction();
        const item = {
          id: tr.getUniqueId(),
          handler: handler,
          eventType: String(tr.getEventType()),
          source: String(tr.getTriggerSource())
        };
        if (isOwnedHandler(handler)) {
          ownedTriggers.push(item);
        } else {
          unrelatedTriggerCount++;
        }
      });
    } catch (err) {
      ownedTriggers = [];
    }

    const validHandlers = {};
    const handlerCounts = {};
    const mismatchedHandlers = [];

    ownedTriggers.forEach(function (t) {
      handlerCounts[t.handler] = (handlerCounts[t.handler] || 0) + 1;
      if (isTriggerMatchingSpec(t.handler, t.eventType, t.source)) {
        validHandlers[t.handler] = true;
      } else if (mismatchedHandlers.indexOf(t.handler) === -1) {
        mismatchedHandlers.push(t.handler);
      }
    });

    const missingHandlers = Object.keys(OWNED_SPECS).filter(function (h) {
      return !validHandlers[h];
    });
    const duplicateHandlers = Object.keys(handlerCounts).filter(function (h) {
      return handlerCounts[h] > 1;
    });
    const triggersConfiguredValid = missingHandlers.length === 0 && mismatchedHandlers.length === 0 && duplicateHandlers.length === 0;

    const lastRunStr = SettingsService.getSetting('TRIGGER_HEARTBEAT_LAST', target);
    const maxGapHours = SettingsService.getNumberSetting('TRIGGER_HEALTH_MAX_GAP_HOURS', 2, 1, 72, target);
    const minQuota = SettingsService.getNumberSetting('HEALTH_MIN_MAIL_QUOTA', 20, 0, 1500, target);
    const now = SettingsService.getEffectiveNow(target, opts.nowOverride);

    let gapHours = null;
    let healthy = false;
    let status = 'NOT_RUN_YET';
    let remainingMailQuota = null;
    try {
      remainingMailQuota = MailApp.getRemainingDailyQuota();
    } catch (ignore) {
      remainingMailQuota = null;
    }

    const quotaOk = remainingMailQuota === null || remainingMailQuota >= minQuota;
    const lastDate = lastRunStr ? DateRecurrenceEngine.parseIsoDate(lastRunStr) : null;
    if (lastDate) {
      gapHours = Math.round(DateRecurrenceEngine.hoursBetween(lastDate, now) * 100) / 100;
    }

    if (mismatchedHandlers.length > 0 || duplicateHandlers.length > 0) {
      status = 'TRIGGER_CONFIG_MISMATCH';
    } else if (missingHandlers.length > 0) {
      status = 'TRIGGERS_MISSING';
    } else if (!lastDate) {
      status = 'NOT_RUN_YET';
    } else if (gapHours > maxGapHours) {
      status = 'STALE';
    } else if (!quotaOk) {
      status = 'LOW_MAIL_QUOTA';
    } else {
      status = 'HEALTHY';
      healthy = true;
    }

    return {
      status: status,
      healthy: healthy,
      triggersConfiguredValid: triggersConfiguredValid,
      missingHandlers: missingHandlers,
      mismatchedHandlers: mismatchedHandlers,
      duplicateHandlers: duplicateHandlers,
      unrelatedTriggerCount: unrelatedTriggerCount,
      lastRunIst: lastRunStr || 'Never',
      gapHours: gapHours,
      maxGapHours: maxGapHours,
      remainingMailQuota: remainingMailQuota,
      installedHandlers: ownedTriggers
    };
  }

  function checkTriggerHealth(context) {
    const ctx = context || {};
    const ss = SettingsService.resolveSpreadsheet(ctx.spreadsheet);
    const health = getTriggerStatus(ss, ctx);
    const now = SettingsService.getEffectiveNow(ss, ctx.nowOverride);
    const isTest = SettingsService.isTestMode(ss);

    if (!health.healthy) {
      AuditService.log({
        actorEmail: 'SYSTEM_MONITOR',
        actorRole: CONFIG.ROLES.SYSTEM,
        actionType: 'TRIGGER_HEALTH_WARNING',
        targetEntity: 'Automation Triggers',
        outcome: 'ERROR',
        details: 'Health=' + health.status + ', lastRun=' + health.lastRunIst + ', triggers=' + health.installedHandlers.length + ', quota=' + health.remainingMailQuota
      }, ss, now);

      const allowRealTest = SettingsService.getBooleanSetting('ALLOW_REAL_TEST_EMAILS', false, ss);
      const emailEnabled = SettingsService.getBooleanSetting('EMAIL_SENDING_ENABLED', true, ss);
      const adminEmails = SettingsService.getSetting('ADMIN_ALERT_EMAILS', ss).split(/[,;\s]+/).filter(SecurityService.isValidEmail);
      const props = PropertiesService.getScriptProperties();
      const todayKey = DateRecurrenceEngine.getIstDateKey(now);

      // Only send real alert email in Production (never during TEST_MODE unless explicitly opted in)
      if (!isTest && emailEnabled && adminEmails.length > 0 && !ctx.isTestSandbox && props.getProperty(CONFIG.PROP_KEYS.LAST_HEALTH_ALERT_DATE) !== todayKey) {
        if (MailApp.getRemainingDailyQuota() >= 1) {
          MailApp.sendEmail({
            to: adminEmails.join(','),
            subject: '[CRITICAL] OpsPilot 360 Trigger Health Alert (' + health.status + ')',
            body: 'OpsPilot 360 health monitor detected status: ' + health.status +
              '\nLast Heartbeat (IST): ' + health.lastRunIst +
              '\nHours Since Last Run: ' + (health.gapHours !== null ? health.gapHours : 'N/A') +
              '\nInstalled Triggers: ' + health.installedHandlers.length +
              '\nRemaining Mail Quota: ' + health.remainingMailQuota,
            name: 'OpsPilot 360 Monitor'
          });
          props.setProperty(CONFIG.PROP_KEYS.LAST_HEALTH_ALERT_DATE, todayKey);
        }
      } else if (isTest && allowRealTest) {
        // Intentional no-op unless real test recipient configured; already audited above
      }
    } else {
      AuditService.log({
        actorEmail: 'SYSTEM_MONITOR',
        actorRole: CONFIG.ROLES.SYSTEM,
        actionType: 'TRIGGER_HEALTH_OK',
        targetEntity: 'Automation Triggers',
        outcome: 'SUCCESS',
        details: 'Healthy. Last run: ' + health.lastRunIst + ' (' + health.gapHours + 'h ago), quota=' + health.remainingMailQuota
      }, ss, now);
    }

    return health;
  }

  return {
    installAutomationTriggers: installAutomationTriggers,
    uninstallAutomationTriggers: uninstallAutomationTriggers,
    getTriggerStatus: getTriggerStatus,
    checkTriggerHealth: checkTriggerHealth
  };
})();
