/**
 * @fileoverview Server-side authentication, RBAC authorization, input validation,
 * formula-injection sanitization, HTML escaping, concurrency locking, and safe error handling.
 *
 * SECURITY PRINCIPLES:
 * - Never trust a role, user email, or channel flag supplied by the browser.
 * - Identity is always resolved on the server via Session/Event context.
 * - All critical state mutations execute inside LockService.getScriptLock().
 */

const SecurityService = (function () {
  let scriptLockDepth = 0;

  /**
   * Normalizes an email address for deterministic comparisons.
   * @param {string} email
   * @return {string}
   */
  function normalizeEmail(email) {
    return String(email || '').trim().toLowerCase();
  }

  /**
   * Validates standard email syntax.
   * @param {string} email
   * @return {boolean}
   */
  function isValidEmail(email) {
    const cleaned = normalizeEmail(email);
    return cleaned.length <= 120 && /^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]{2,}$/.test(cleaned);
  }

  /**
   * Validates Ticket ID format for portal tasks (3-63 chars).
   * @param {string} ticketId
   * @return {boolean}
   */
  function isValidTicketId(ticketId) {
    const cleaned = String(ticketId || '').trim();
    return /^[A-Za-z0-9][A-Za-z0-9._\-\/#]{2,62}$/.test(cleaned);
  }

  /**
   * Validates and bounds-checks user text input.
   * @param {*} val
   * @param {number} minLen
   * @param {number} maxLen
   * @param {string} label
   * @return {string}
   */
  function validateText(val, minLen, maxLen, label) {
    const cleaned = String(val === null || val === undefined ? '' : val)
      .replace(/[\u0000-\u001f\u007f]/g, ' ')
      .trim();
    if (cleaned.length < minLen || cleaned.length > maxLen) {
      throw createPublicError(
        'INVALID_TEXT',
        label + ' must be between ' + minLen + ' and ' + maxLen + ' characters.'
      );
    }
    return sanitizeForSheet(cleaned);
  }

  /**
   * Strictly parses boolean inputs including strings ('TRUE'/'FALSE', '1'/'0', 'YES'/'NO')
   * and numbers (1/0). Rejects invalid strings rather than letting 'FALSE' evaluate truthy.
   * @param {*} value
   * @param {boolean=} defaultVal
   * @param {string=} fieldName
   * @return {boolean}
   */
  function parseBooleanInput(value, defaultVal, fieldName) {
    if (typeof value === 'boolean') {
      return value;
    }
    if (typeof value === 'number') {
      if (value === 1) return true;
      if (value === 0) return false;
    }
    if (value === null || value === undefined) {
      if (typeof defaultVal === 'boolean') {
        return defaultVal;
      }
      throw createPublicError('INVALID_BOOLEAN', (fieldName || 'Flag') + ' is required (TRUE/FALSE or 1/0).');
    }
    const str = String(value).trim();
    if (!str) {
      if (typeof defaultVal === 'boolean') {
        return defaultVal;
      }
      throw createPublicError('INVALID_BOOLEAN', (fieldName || 'Flag') + ' is required (TRUE/FALSE or 1/0).');
    }
    const upper = str.toUpperCase();
    if (upper === 'TRUE' || upper === '1' || upper === 'YES') {
      return true;
    }
    if (upper === 'FALSE' || upper === '0' || upper === 'NO') {
      return false;
    }
    throw createPublicError('INVALID_BOOLEAN', (fieldName || 'Flag') + ' must be TRUE, FALSE, 1, or 0.');
  }

  /**
   * Neutralizes Google Sheets / CSV formula injection by prefixing values
   * starting with =, +, -, @, tab, or CR with a single quote.
   * @param {*} value
   * @return {string}
   */
  function sanitizeForSheet(value) {
    if (value === null || value === undefined) {
      return '';
    }
    const str = String(value).replace(/\r\n/g, ' ').replace(/[\r\n]/g, ' ').trim();
    if (!str) {
      return '';
    }
    if (/^[=+\-@\t]/.test(str)) {
      return "'" + str;
    }
    return str;
  }

  /**
   * Escapes dynamic values prior to HTML template interpolation (XSS defense).
   * @param {*} value
   * @return {string}
   */
  function escapeHtml(value) {
    if (value === null || value === undefined) {
      return '';
    }
    return String(value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  /**
   * Checks ScriptProperties admin list (server-only, not sheet-editable).
   * @return {string[]}
   */
  function getPropertyAdminEmails() {
    const raw = PropertiesService.getScriptProperties().getProperty(CONFIG.PROP_KEYS.ADMIN_EMAILS) || '';
    return raw.split(/[,;\s]+/).map(normalizeEmail).filter(Boolean);
  }

  /**
   * Resolves the verified server-side actor identity.
   * Rejects unverified identities rather than trusting browser parameters.
   *
   * @param {Object=} context { triggerEvent, allowSystemContext, systemActor, testActorOverride, isTestSandbox, isWebApp, allowEffectiveFallback, spreadsheet }
   * @return {{ email: string, name: string, role: string, roles: Object, managerEmail: string, isOwner: boolean, source: string }}
   */
  function getVerifiedActor(context) {
    const ctx = context || {};

    if (ctx.allowSystemContext === true && ctx.systemActor === true) {
      return {
        email: 'SYSTEM_TRIGGER',
        name: 'Automated Scheduler',
        role: CONFIG.ROLES.SYSTEM,
        roles: { admin: true, manager: true, employee: false },
        managerEmail: '',
        isOwner: true,
        source: 'TIME_TRIGGER'
      };
    }

    // Controlled sandbox test actor impersonation ONLY when explicitly flagged by 13_Tests.gs
    if (ctx.testActorOverride && ctx.isTestSandbox === true) {
      const testEmail = normalizeEmail(ctx.testActorOverride);
      const ss = ctx.spreadsheet;
      const userRecord = SettingsService.getUserByEmail(testEmail, ss);
      if (!userRecord || !userRecord.active) {
        throw createPublicError('AUTH_UNKNOWN_USER', 'Test user is not registered or inactive: ' + testEmail);
      }
      return enrichActorRoles(userRecord, false, 'TEST_SANDBOX', ss);
    }

    const sess = (ctx.isTestSandbox === true && ctx.mockSession) ? ctx.mockSession : Session;
    let resolvedEmail = '';
    let source = 'SESSION_ACTIVE';

    if (ctx.triggerEvent) {
      // Installable triggers execute as the Owner/installer; ONLY trust event.user or getActiveUser(),
      // NEVER fall back to getEffectiveUser() inside an installable trigger.
      if (ctx.triggerEvent.user) {
        try {
          resolvedEmail = normalizeEmail(ctx.triggerEvent.user.getEmail());
          source = 'TRIGGER_EVENT_USER';
        } catch (err) {
          resolvedEmail = '';
        }
      }
      if (!resolvedEmail) {
        try {
          resolvedEmail = normalizeEmail(sess.getActiveUser().getEmail());
          source = 'TRIGGER_SESSION_ACTIVE';
        } catch (err) {
          resolvedEmail = '';
        }
      }
      if (!resolvedEmail) {
        throw createPublicError(
          'AUTH_IDENTITY_UNAVAILABLE',
          'Could not verify editor identity on installable trigger (consumer @gmail.com privacy restriction). Use the Allo Ops menu modal inside the spreadsheet as an authorized account.'
        );
      }
    } else if (ctx.isWebApp === true) {
      // Web App ("Execute as: Me") MUST verify getActiveUser() and fail closed if unavailable.
      // Never elevate anonymous or personal-Gmail Web App callers via getEffectiveUser().
      try {
        resolvedEmail = normalizeEmail(sess.getActiveUser().getEmail());
        source = 'WEBAPP_SESSION_ACTIVE';
      } catch (err) {
        resolvedEmail = '';
      }
      if (!resolvedEmail) {
        throw createPublicError(
          'AUTH_IDENTITY_UNAVAILABLE',
          'Web App identity could not be verified. On personal @gmail.com accounts, Google Apps Script Web Apps running as owner return a blank active user email. For safe personal Gmail operation, use the Spreadsheet-bound workflow (Allo Ops menu inside the Google Sheet). Multi-user Web App SSO requires a Google Workspace domain.'
        );
      }
    } else {
      // Spreadsheet-bound Menu / Modal UI executes under the signed-in collaborator's OAuth session.
      try {
        resolvedEmail = normalizeEmail(sess.getActiveUser().getEmail());
        source = 'CONTAINER_SESSION_ACTIVE';
      } catch (err) {
        resolvedEmail = '';
      }
      if (!resolvedEmail && ctx.allowEffectiveFallback === true) {
        try {
          resolvedEmail = normalizeEmail(sess.getEffectiveUser().getEmail());
          source = 'CONTAINER_SESSION_EFFECTIVE';
        } catch (err) {
          resolvedEmail = '';
        }
      }
      if (!resolvedEmail) {
        throw createPublicError(
          'AUTH_IDENTITY_UNAVAILABLE',
          'Your Google account email could not be verified inside this spreadsheet session. Ensure you have authorized the script and signed into Google.'
        );
      }
    }

    const ss = ctx.spreadsheet || SpreadsheetApp.getActiveSpreadsheet();
    const ownerEmail = ss && ss.getOwner() ? normalizeEmail(ss.getOwner().getEmail()) : '';
    const isOwner = Boolean(ownerEmail && ownerEmail === resolvedEmail);
    const propAdmins = getPropertyAdminEmails();
    const isPropAdmin = propAdmins.indexOf(resolvedEmail) !== -1;

    const userRecord = SettingsService.getUserByEmail(resolvedEmail, ss);
    if (userRecord) {
      if (!userRecord.active) {
        throw createPublicError(
          'AUTH_USER_INACTIVE',
          'Access denied. Your user account (' + resolvedEmail + ') is deactivated in System Settings.'
        );
      }
      if ((isOwner || isPropAdmin) && userRecord.role !== CONFIG.ROLES.ADMIN) {
        userRecord.role = CONFIG.ROLES.ADMIN;
      }
      return enrichActorRoles(userRecord, isOwner, source, ss);
    }

    // Bootstrap Spreadsheet Owner or ScriptProperties Admin even before user directory edit
    if (isOwner || isPropAdmin) {
      return enrichActorRoles({
        email: resolvedEmail,
        name: resolvedEmail.split('@')[0],
        role: CONFIG.ROLES.ADMIN,
        managerEmail: '',
        active: true
      }, isOwner, source + '_ADMIN_BOOTSTRAP', ss);
    }

    throw createPublicError(
      'AUTH_NOT_REGISTERED',
      'Access denied. Your Google account (' + resolvedEmail + ') is not registered in System Settings.'
    );
  }

  function enrichActorRoles(userRecord, isOwner, source, ss) {
    const settings = SettingsService.getAllSettings(ss);
    const globalMgrs = String(settings.MANAGER_EMAILS || '')
      .concat(',', String(settings.LEADERSHIP_EMAILS || ''))
      .concat(',', String(settings.DEFAULT_MANAGER_EMAIL || ''))
      .split(/[,;\s]+/)
      .map(normalizeEmail)
      .filter(Boolean);

    const isAdmin = userRecord.role === CONFIG.ROLES.ADMIN || isOwner;
    const isManager = isAdmin || userRecord.role === CONFIG.ROLES.MANAGER || globalMgrs.indexOf(userRecord.email) !== -1;
    const isEmployee = userRecord.role === CONFIG.ROLES.EMPLOYEE || isManager;

    return {
      email: userRecord.email,
      name: userRecord.name,
      role: isAdmin ? CONFIG.ROLES.ADMIN : (isManager ? CONFIG.ROLES.MANAGER : CONFIG.ROLES.EMPLOYEE),
      roles: { admin: isAdmin, manager: isManager, employee: isEmployee },
      managerEmail: userRecord.managerEmail || '',
      isOwner: Boolean(isOwner),
      source: source
    };
  }

  /**
   * Asserts that the verified actor holds at least one required role.
   * Records ACCESS_DENIED to Audit Log on failure.
   */
  function requireRole(actor, allowedRoles, actionLabel, ss) {
    if (!actor || allowedRoles.indexOf(actor.role) === -1) {
      const actorEmail = actor ? actor.email : 'UNKNOWN';
      const actorRole = actor ? actor.role : 'NONE';
      try {
        AuditService.log({
          actorEmail: actorEmail,
          actorRole: actorRole,
          actionType: 'ACCESS_DENIED',
          targetEntity: actionLabel,
          outcome: 'DENIED',
          details: 'Role ' + actorRole + ' attempted restricted action: ' + actionLabel
        }, ss);
      } catch (auditErr) {
        console.error('[OpsPilot360][Audit][ACCESS_DENIED]', auditErr && auditErr.message ? auditErr.message : auditErr);
      }
      throw createPublicError(
        'FORBIDDEN',
        'Permission denied for ' + actionLabel + '. Required role: ' + allowedRoles.join(' or ') + '.'
      );
    }
  }

  /**
   * Serializes critical state transitions under LockService.getScriptLock().
   * Re-entrant within the same Apps Script execution via scriptLockDepth tracking.
   */
  function withScriptLock(fn, timeoutMs, options) {
    const opts = options || {};
    if (scriptLockDepth > 0) {
      scriptLockDepth++;
      try {
        return fn();
      } finally {
        scriptLockDepth--;
      }
    }
    const lock = LockService.getScriptLock();
    const waitMs = timeoutMs || CONFIG.LOCK_TIMEOUT_MS;
    const acquired = lock.tryLock(waitMs);
    if (!acquired) {
      throw createPublicError(
        'CONCURRENCY_BUSY',
        'Another operation is currently updating OpsPilot 360 records. Please retry in a few seconds.'
      );
    }
    scriptLockDepth++;
    try {
      return fn();
    } finally {
      scriptLockDepth--;
      if (opts.skipFlush !== true) {
        try {
          SpreadsheetApp.flush();
        } catch (ignore) {
          // Safe ignore
        }
      }
      lock.releaseLock();
    }
  }

  function createPublicError(code, publicMessage) {
    const err = new Error(publicMessage);
    err.publicCode = code;
    err.isPublicError = true;
    return err;
  }

  /**
   * Converts any thrown exception into a sanitized client-safe object
   * with a correlation reference ID while logging details internally.
   */
  function handleSafeError(err, operationName, actor, ss) {
    const rawMsg = err && err.message ? String(err.message) : '';
    const isProtectedErr = !err.isPublicError && /protected cell or object/i.test(rawMsg);
    const isPublic = Boolean(err && err.isPublicError);
    const code = isProtectedErr
      ? 'PROTECTED_RANGE_WRITE_BLOCKED'
      : (isPublic && err.publicCode ? err.publicCode : 'INTERNAL_ERROR');
    let refId = '';
    try {
      refId = Utilities.getUuid().slice(0, 8);
    } catch (ignore) {
      refId = String(Date.now()).slice(-8);
    }
    const safeMsg = isProtectedErr
      ? 'Protected sheet prevented direct write from a non-owner modal session. Use the Employee Workspace staging row (B6:I6 -> H6) or operate as the Spreadsheet Owner.'
      : (isPublic
        ? String(err.message)
        : 'An unexpected operational error occurred during ' + operationName + ' (Ref: ' + refId + '). Please contact an administrator.');

    console.error('[OpsPilot360][' + operationName + '][' + code + '][Ref:' + refId + ']', err && err.message ? err.message : err);
    try {
      AuditService.log({
        actorEmail: actor && actor.email ? actor.email : 'UNKNOWN',
        actorRole: actor && actor.role ? actor.role : 'UNKNOWN',
        actionType: 'ERROR',
        targetEntity: operationName,
        outcome: 'ERROR',
        details: 'Ref ' + refId + ' | ' + code + ': ' + (err && err.message ? String(err.message).slice(0, 220) : 'Unknown failure')
      }, ss);
    } catch (auditErr) {
      console.error('[OpsPilot360][AuditFallback][' + operationName + ']', auditErr && auditErr.message ? auditErr.message : auditErr);
    }

    return {
      ok: false,
      code: code,
      refId: refId,
      message: safeMsg
    };
  }

  return {
    normalizeEmail: normalizeEmail,
    isValidEmail: isValidEmail,
    isValidTicketId: isValidTicketId,
    validateText: validateText,
    parseBooleanInput: parseBooleanInput,
    sanitizeForSheet: sanitizeForSheet,
    escapeHtml: escapeHtml,
    getPropertyAdminEmails: getPropertyAdminEmails,
    getVerifiedActor: getVerifiedActor,
    requireRole: requireRole,
    withScriptLock: withScriptLock,
    createPublicError: createPublicError,
    handleSafeError: handleSafeError
  };
})();
