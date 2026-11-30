/**
 * @fileoverview System Settings & ScriptProperties Configuration Service.
 * Bridges the Admin-protected System Settings sheet (SLA, working days, contacts,
 * test mode, user role directory) with ScriptProperties (sequences, Drive IDs, admins).
 */

const SettingsService = (function () {
  const _sandboxSeqFloor = {};
  let _settingsCache = {};
  let _usersCache = {};

  function invalidateCache(ss) {
    if (!ss) {
      _settingsCache = {};
      _usersCache = {};
      return;
    }
    try {
      const id = ss.getId();
      delete _settingsCache[id];
      delete _usersCache[id];
    } catch (ignore) {
      _settingsCache = {};
      _usersCache = {};
    }
  }
  const SUPPORTED_KEYS = {};
  CONFIG.DEFAULT_SETTINGS.forEach(function (row) {
    SUPPORTED_KEYS[row[0]] = true;
  });

  const NUMERIC_BOUNDS = {
    DEFAULT_DAILY_DUE_HOUR: [0, 23],
    DEFAULT_DAILY_DUE_MINUTE: [0, 59],
    PORTAL_DUE_HOUR: [0, 23],
    PENDING_GRACE_MINUTES: [0, 1440],
    MGR_FIRST_ALERT_HOURS: [0, 72],
    MGR_FOLLOWUP_HOURS: [1, 168],
    LEADERSHIP_ESCALATION_HOURS: [1, 336],
    MGR_ACK_ESCALATION_HOURS: [1, 168],
    TRIGGER_HEALTH_MAX_GAP_HOURS: [1, 72],
    HEALTH_MIN_MAIL_QUOTA: [0, 1500]
  };

  const BOOLEAN_KEYS = ['PORTAL_ROLL_TO_WORKING_DAY', 'TEST_MODE', 'ALLOW_REAL_TEST_EMAILS', 'EMAIL_SENDING_ENABLED'];
  const EMAIL_LIST_KEYS = ['MANAGER_EMAILS', 'LEADERSHIP_EMAILS', 'ADMIN_ALERT_EMAILS'];
  const SINGLE_EMAIL_KEYS = ['DEFAULT_MANAGER_EMAIL', 'TEST_EMAIL_RECIPIENT'];

  function validateSettingValue(key, rawValue, options) {
    const opts = options || {};
    const cleanKey = String(key || '').trim();
    if (!cleanKey || !Object.prototype.hasOwnProperty.call(SUPPORTED_KEYS, cleanKey)) {
      throw SecurityService.createPublicError('UNSUPPORTED_SETTING_KEY', 'Unsupported or unknown setting key: ' + cleanKey);
    }
    if (cleanKey === 'TRIGGER_HEARTBEAT_LAST' && !opts.allowSystemManaged) {
      throw SecurityService.createPublicError('READONLY_SETTING', 'TRIGGER_HEARTBEAT_LAST is system-managed and cannot be edited manually.');
    }

    let val = rawValue === null || rawValue === undefined ? '' : String(rawValue).trim();

    if (Object.prototype.hasOwnProperty.call(NUMERIC_BOUNDS, cleanKey)) {
      const bounds = NUMERIC_BOUNDS[cleanKey];
      const num = Number(val);
      if (typeof rawValue === 'boolean' || val === '' || isNaN(num) || !Number.isInteger(num) || num < bounds[0] || num > bounds[1]) {
        throw SecurityService.createPublicError(
          'INVALID_SETTING',
          cleanKey + ' must be an integer between ' + bounds[0] + ' and ' + bounds[1] + '.'
        );
      }
      return String(num);
    }

    if (BOOLEAN_KEYS.indexOf(cleanKey) !== -1) {
      try {
        return SecurityService.parseBooleanInput(rawValue, undefined, cleanKey) ? 'TRUE' : 'FALSE';
      } catch (err) {
        throw SecurityService.createPublicError('INVALID_SETTING', cleanKey + ' must be TRUE or FALSE (or 1/0).');
      }
    }

    if (cleanKey === 'TIMEZONE') {
      if (val !== CONFIG.DEFAULT_TIMEZONE) {
        throw SecurityService.createPublicError('INVALID_SETTING', 'TIMEZONE is fixed to ' + CONFIG.DEFAULT_TIMEZONE + '.');
      }
      return val;
    }

    if (cleanKey === 'ORG_NAME') {
      return SecurityService.validateText(val, 2, 80, 'ORG_NAME');
    }

    if (cleanKey === 'WORKING_DAYS') {
      const days = val.split(/[,;\s]+/).map(function (d) { return d.trim(); }).filter(Boolean);
      if (!days.length || days.some(function (d) { return ['1', '2', '3', '4', '5', '6', '7'].indexOf(d) === -1; })) {
        throw SecurityService.createPublicError('INVALID_SETTING', 'WORKING_DAYS must be comma-separated ISO weekdays 1..7 (e.g. 1,2,3,4,5).');
      }
      const uniqueDays = [];
      days.forEach(function (d) {
        if (uniqueDays.indexOf(d) === -1) uniqueDays.push(d);
      });
      return uniqueDays.join(',');
    }

    if (cleanKey === 'HOLIDAY_DATES') {
      if (!val) return '';
      const tokens = val.split(/[,;\s]+/).map(function (d) { return d.trim(); }).filter(Boolean);
      const uniqueDates = [];
      tokens.forEach(function (d) {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || !DateRecurrenceEngine.parseIsoDate(d)) {
          throw SecurityService.createPublicError('INVALID_DATE', 'Invalid calendar date in HOLIDAY_DATES: ' + d + ' (expected YYYY-MM-DD).');
        }
        if (uniqueDates.indexOf(d) === -1) uniqueDates.push(d);
      });
      return uniqueDates.join(',');
    }

    if (cleanKey === 'RECURRENCE_ANCHOR_MODE') {
      if (val !== CONFIG.RECURRENCE_ANCHOR_MODE.FROM_COMPLETION && val !== CONFIG.RECURRENCE_ANCHOR_MODE.FIXED_SCHEDULE) {
        throw SecurityService.createPublicError('INVALID_SETTING', 'RECURRENCE_ANCHOR_MODE must be FROM_COMPLETION or FIXED_SCHEDULE.');
      }
      return val;
    }

    if (SINGLE_EMAIL_KEYS.indexOf(cleanKey) !== -1) {
      if (!val) {
        if (cleanKey === 'DEFAULT_MANAGER_EMAIL') {
          throw SecurityService.createPublicError('INVALID_EMAIL', 'DEFAULT_MANAGER_EMAIL cannot be empty.');
        }
        return '';
      }
      if (/[,;\s]/.test(val) || !SecurityService.isValidEmail(val)) {
        throw SecurityService.createPublicError('INVALID_EMAIL', cleanKey + ' must be a single valid email address.');
      }
      return SecurityService.normalizeEmail(val);
    }

    if (EMAIL_LIST_KEYS.indexOf(cleanKey) !== -1) {
      if (!val) return '';
      const emails = val.split(/[,;\s]+/).filter(Boolean);
      emails.forEach(function (em) {
        if (!SecurityService.isValidEmail(em)) {
          throw SecurityService.createPublicError('INVALID_EMAIL', 'Invalid email address in ' + cleanKey + ': ' + em);
        }
      });
      return emails.map(SecurityService.normalizeEmail).join(', ');
    }

    if (cleanKey === 'DRIVE_ROOT_FOLDER_ID') {
      if (!val) return '';
      if (!/^[A-Za-z0-9_\-]{6,120}$/.test(val)) {
        throw SecurityService.createPublicError('INVALID_SETTING', 'DRIVE_ROOT_FOLDER_ID must be a valid Google Drive folder ID.');
      }
      return val;
    }

    if (cleanKey === 'WEB_APP_URL') {
      if (!val) return '';
      if (val.length > 500 || !/^https:\/\/[^\s<>"]+$/.test(val)) {
        throw SecurityService.createPublicError('INVALID_SETTING', 'WEB_APP_URL must be an https:// URL with no spaces.');
      }
      return val;
    }

    if (cleanKey === 'SIMULATED_NOW_ISO' || cleanKey === 'TRIGGER_HEARTBEAT_LAST') {
      if (!val) return '';
      if (!DateRecurrenceEngine.parseIsoDate(val)) {
        throw SecurityService.createPublicError('INVALID_DATE', cleanKey + ' must be a valid ISO/IST timestamp.');
      }
      return SecurityService.sanitizeForSheet(val);
    }

    return SecurityService.sanitizeForSheet(val);
  }

  function resolveSpreadsheet(ss) {
    if (ss) {
      return ss;
    }
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) {
      return active;
    }
    const propId = PropertiesService.getScriptProperties().getProperty('OPSPILOT_SHEET_ID');
    if (propId) {
      return SpreadsheetApp.openById(propId);
    }
    throw SecurityService.createPublicError('NO_SPREADSHEET', 'No active Google Spreadsheet context was found.');
  }

  function normalizeLoadedSettingValue(key, rawValue) {
    let val = rawValue;
    if (val instanceof Date) {
      val = Utilities.formatDate(val, CONFIG.DEFAULT_TIMEZONE, 'HH:mm');
    } else if (typeof val === 'boolean') {
      val = val ? 'TRUE' : 'FALSE';
    } else if (BOOLEAN_KEYS.indexOf(key) !== -1 && val !== null && val !== undefined && String(val).trim() !== '') {
      try {
        val = SecurityService.parseBooleanInput(val, undefined, key) ? 'TRUE' : 'FALSE';
      } catch (ignore) {
        // Keep raw value so UI/validation can surface invalid manual edits
      }
    }
    return val === null || val === undefined ? '' : String(val).trim();
  }

  function getAllSettings(ss) {
    const target = resolveSpreadsheet(ss);
    const cacheKey = target.getId();
    if (Object.prototype.hasOwnProperty.call(_settingsCache, cacheKey)) {
      return Object.assign({}, _settingsCache[cacheKey]);
    }

    const map = {};
    CONFIG.DEFAULT_SETTINGS.forEach(function (row) {
      map[row[0]] = normalizeLoadedSettingValue(row[0], row[1]);
    });

    const sheet = target.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
    if (sheet) {
      const endRow = Math.min(sheet.getLastRow(), SCHEMA.SETTINGS_END_ROW);
      if (endRow >= SCHEMA.SETTINGS_START_ROW) {
        const numRows = endRow - SCHEMA.SETTINGS_START_ROW + 1;
        const values = sheet.getRange(SCHEMA.SETTINGS_START_ROW, 1, numRows, 4).getValues();
        values.forEach(function (r) {
          const key = String(r[SCHEMA.SETTINGS_KV_COLS.KEY] || '').trim();
          if (key) {
            map[key] = normalizeLoadedSettingValue(key, r[SCHEMA.SETTINGS_KV_COLS.VALUE]);
          }
        });
      }
    }

    const props = PropertiesService.getScriptProperties();
    const propWebUrl = props.getProperty(CONFIG.PROP_KEYS.WEB_APP_URL);
    if (!map.WEB_APP_URL && propWebUrl) {
      map.WEB_APP_URL = propWebUrl;
    }
    const propDriveId = props.getProperty(CONFIG.PROP_KEYS.DRIVE_ROOT_FOLDER_ID);
    if (!map.DRIVE_ROOT_FOLDER_ID && propDriveId) {
      map.DRIVE_ROOT_FOLDER_ID = propDriveId;
    }

    _settingsCache[cacheKey] = map;
    return Object.assign({}, map);
  }

  function getSetting(key, ss) {
    const all = getAllSettings(ss);
    return Object.prototype.hasOwnProperty.call(all, key) ? all[key] : '';
  }

  function getBooleanSetting(key, defaultVal, ss) {
    const raw = getSetting(key, ss);
    if (raw === '') {
      return Boolean(defaultVal);
    }
    try {
      return SecurityService.parseBooleanInput(raw, Boolean(defaultVal), key);
    } catch (ignore) {
      return Boolean(defaultVal);
    }
  }

  function getNumberSetting(key, defaultVal, minVal, maxVal, ss) {
    const raw = getSetting(key, ss);
    const parsed = Number(raw);
    if (raw === '' || isNaN(parsed)) {
      return defaultVal;
    }
    let val = parsed;
    if (typeof minVal === 'number' && val < minVal) {
      val = minVal;
    }
    if (typeof maxVal === 'number' && val > maxVal) {
      val = maxVal;
    }
    return val;
  }

  function setSetting(key, value, ss) {
    const cleanKey = String(key || '').trim();
    const cleanVal = validateSettingValue(cleanKey, value, { allowSystemManaged: true });

    return SecurityService.withScriptLock(function () {
      const target = resolveSpreadsheet(ss);
      const sheet = target.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
      if (!sheet) {
        throw SecurityService.createPublicError('MISSING_SHEET', 'System Settings sheet not found.');
      }

      const scanEnd = Math.min(Math.max(sheet.getLastRow(), SCHEMA.SETTINGS_START_ROW), SCHEMA.SETTINGS_END_ROW);
      const numRows = scanEnd - SCHEMA.SETTINGS_START_ROW + 1;
      const keys = sheet.getRange(SCHEMA.SETTINGS_START_ROW, 1, numRows, 1).getValues();
      let updated = false;
      let firstBlankRow = -1;

      for (let i = 0; i < keys.length; i++) {
        const k = String(keys[i][0] || '').trim();
        if (k === cleanKey) {
          sheet.getRange(SCHEMA.SETTINGS_START_ROW + i, 2).setValue(cleanVal);
          updated = true;
          break;
        }
        if (!k && firstBlankRow === -1) {
          firstBlankRow = SCHEMA.SETTINGS_START_ROW + i;
        }
      }

      if (!updated) {
        const writeRow = firstBlankRow !== -1 ? firstBlankRow : Math.min(SCHEMA.SETTINGS_END_ROW, scanEnd + 1);
        let desc = 'Configured parameter';
        let cat = 'General';
        CONFIG.DEFAULT_SETTINGS.some(function (row) {
          if (row[0] === cleanKey) {
            desc = row[2];
            cat = row[3];
            return true;
          }
          return false;
        });
        sheet.getRange(writeRow, 1, 1, 4).setValues([[cleanKey, cleanVal, desc, cat]]);
      }

      if (cleanKey === 'WEB_APP_URL') {
        PropertiesService.getScriptProperties().setProperty(CONFIG.PROP_KEYS.WEB_APP_URL, cleanVal);
      } else if (cleanKey === 'DRIVE_ROOT_FOLDER_ID') {
        PropertiesService.getScriptProperties().setProperty(CONFIG.PROP_KEYS.DRIVE_ROOT_FOLDER_ID, cleanVal);
      }
      invalidateCache(target);
      return cleanVal;
    });
  }

  function updateSettingsBatch(updates, context) {
    const ctx = context || {};
    const ss = resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Update System Settings', ss);

    if (!updates || typeof updates !== 'object' || Array.isArray(updates)) {
      throw SecurityService.createPublicError('INVALID_INPUT', 'Settings payload must be an object of key/value pairs.');
    }
    const keysToUpdate = Object.keys(updates);
    if (!keysToUpdate.length) {
      throw SecurityService.createPublicError('INVALID_INPUT', 'At least one setting key must be supplied.');
    }

    // Atomic pre-validation across all keys before mutating the sheet
    const validatedPairs = keysToUpdate.map(function (key) {
      const cleanKey = String(key || '').trim();
      const validatedVal = validateSettingValue(cleanKey, updates[key], { allowSystemManaged: false });
      return { key: cleanKey, value: validatedVal };
    });

    return SecurityService.withScriptLock(function () {
      const updatedKeys = [];
      validatedPairs.forEach(function (pair) {
        setSetting(pair.key, pair.value, ss);
        updatedKeys.push(pair.key);
      });

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'SETTINGS_UPDATED',
        targetEntity: 'System Settings',
        outcome: 'SUCCESS',
        details: 'Updated settings keys: ' + updatedKeys.join(', ')
      }, ss);

      return { ok: true, updatedKeys: updatedKeys };
    });
  }

  function listUsers(ss) {
    const target = resolveSpreadsheet(ss);
    const cacheKey = target.getId();
    if (Object.prototype.hasOwnProperty.call(_usersCache, cacheKey)) {
      return _usersCache[cacheKey].map(function (u) {
        return Object.assign({}, u);
      });
    }

    const sheet = target.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
    if (!sheet) {
      return [];
    }
    const lastRow = sheet.getLastRow();
    if (lastRow < SCHEMA.USERS_START_ROW) {
      return [];
    }
    const numRows = lastRow - SCHEMA.USERS_START_ROW + 1;
    const rows = sheet.getRange(SCHEMA.USERS_START_ROW, 6, numRows, 5).getValues();
    const users = [];
    for (let i = 0; i < rows.length; i++) {
      const email = SecurityService.normalizeEmail(rows[i][0]);
      if (!email) {
        continue;
      }
      let isActive = true;
      try {
        isActive = SecurityService.parseBooleanInput(rows[i][4], true, 'User Active Flag');
      } catch (ignore) {
        isActive = String(rows[i][4]).trim().toUpperCase() !== 'FALSE';
      }
      users.push({
        rowNumber: SCHEMA.USERS_START_ROW + i,
        email: email,
        name: String(rows[i][1] || '').trim() || email.split('@')[0],
        role: String(rows[i][2] || CONFIG.ROLES.EMPLOYEE).trim(),
        managerEmail: SecurityService.normalizeEmail(rows[i][3]),
        active: isActive
      });
    }
    _usersCache[cacheKey] = users;
    return users.map(function (u) {
      return Object.assign({}, u);
    });
  }

  function getUserByEmail(email, ss) {
    const targetEmail = SecurityService.normalizeEmail(email);
    if (!targetEmail) {
      return null;
    }
    const users = listUsers(ss);
    for (let i = 0; i < users.length; i++) {
      if (users[i].email === targetEmail) {
        return users[i];
      }
    }
    return null;
  }

  function upsertUser(userInput, context) {
    const ctx = context || {};
    const ss = resolveSpreadsheet(ctx.spreadsheet);
    const actor = SecurityService.getVerifiedActor(ctx);
    SecurityService.requireRole(actor, [CONFIG.ROLES.ADMIN], 'Manage User Role', ss);

    const email = SecurityService.normalizeEmail(userInput.email);
    if (!SecurityService.isValidEmail(email)) {
      throw SecurityService.createPublicError('INVALID_EMAIL', 'Please enter a valid email address.');
    }
    const name = SecurityService.validateText(userInput.name, 2, 80, 'Display Name');
    const role = String(userInput.role || '').trim();
    if ([CONFIG.ROLES.ADMIN, CONFIG.ROLES.MANAGER, CONFIG.ROLES.EMPLOYEE].indexOf(role) === -1) {
      throw SecurityService.createPublicError('INVALID_ROLE', 'Role must be Admin, Manager, or Employee.');
    }
    const managerEmail = userInput.managerEmail ? SecurityService.normalizeEmail(userInput.managerEmail) : '';
    if (managerEmail && !SecurityService.isValidEmail(managerEmail)) {
      throw SecurityService.createPublicError('INVALID_EMAIL', 'Manager Email is invalid.');
    }
    const active = SecurityService.parseBooleanInput(userInput.active, true, 'User Active Flag');

    return SecurityService.withScriptLock(function () {
      const sheet = ss.getSheetByName(CONFIG.SHEETS.SYSTEM_SETTINGS);
      const users = listUsers(ss);
      let existingRow = -1;
      for (let i = 0; i < users.length; i++) {
        if (users[i].email === email) {
          existingRow = users[i].rowNumber;
          break;
        }
      }

      if (existingRow === -1) {
        const maxRows = Math.max(1, sheet.getMaxRows() - SCHEMA.USERS_START_ROW + 1);
        const colFVals = sheet.getRange(SCHEMA.USERS_START_ROW, 6, maxRows, 1).getValues();
        let lastUserRow = SCHEMA.USERS_START_ROW - 1;
        for (let r = 0; r < colFVals.length; r++) {
          if (String(colFVals[r][0] || '').trim() !== '') {
            lastUserRow = SCHEMA.USERS_START_ROW + r;
          }
        }
        existingRow = lastUserRow + 1;
      }

      sheet.getRange(existingRow, 6, 1, 5).setValues([[email, name, role, managerEmail, active]]);
      invalidateCache(ss);

      AuditService.log({
        actorEmail: actor.email,
        actorRole: actor.role,
        actionType: 'USER_ROLE_UPDATED',
        targetEntity: email,
        outcome: 'SUCCESS',
        details: 'Saved user ' + name + ' role=' + role + ', active=' + active
      }, ss);

      return {
        ok: true,
        user: { email: email, name: name, role: role, managerEmail: managerEmail, active: active }
      };
    });
  }

  function getEffectiveNow(ss, explicitOverride) {
    if (explicitOverride instanceof Date && !isNaN(explicitOverride.getTime())) {
      return new Date(explicitOverride.getTime());
    }
    const isTest = getBooleanSetting('TEST_MODE', true, ss);
    if (isTest) {
      const iso = getSetting('SIMULATED_NOW_ISO', ss);
      if (iso) {
        const parsed = DateRecurrenceEngine.parseIsoDate(iso);
        if (parsed) {
          return parsed;
        }
      }
    }
    return new Date();
  }

  function isTestMode(ss) {
    return getBooleanSetting('TEST_MODE', true, ss);
  }

  function nextSequenceId(propKey, prefix, padLen, ss, sheetName, startRow) {
    return SecurityService.withScriptLock(function () {
      const target = resolveSpreadsheet(ss);
      const isSandboxSheet = target.getName().indexOf('[TEST]') === 0;
      const sandboxKey = target.getId() + ':' + propKey;

      if (isSandboxSheet && Object.prototype.hasOwnProperty.call(_sandboxSeqFloor, sandboxKey)) {
        const fastNum = _sandboxSeqFloor[sandboxKey] + 1;
        _sandboxSeqFloor[sandboxKey] = fastNum;
        return prefix + String(fastNum).padStart(padLen, '0');
      }

      let maxExisting = 0;
      if (target && sheetName) {
        const sheet = target.getSheetByName(sheetName);
        if (sheet && sheet.getLastRow() >= startRow) {
          const colVals = sheet.getRange(startRow, 1, sheet.getLastRow() - startRow + 1, 1).getValues();
          colVals.forEach(function (r) {
            const val = String(r[0] || '').trim();
            if (val.indexOf(prefix) === 0) {
              const num = parseInt(val.slice(prefix.length), 10);
              if (!isNaN(num) && num > maxExisting) {
                maxExisting = num;
              }
            }
          });
        }
      }

      if (isSandboxSheet) {
        const prevFloor = _sandboxSeqFloor[sandboxKey] || 0;
        const nextSandboxNum = Math.max(maxExisting, prevFloor) + 1;
        _sandboxSeqFloor[sandboxKey] = nextSandboxNum;
        return prefix + String(nextSandboxNum).padStart(padLen, '0');
      }

      const props = PropertiesService.getScriptProperties();
      const currentProp = parseInt(props.getProperty(propKey) || '0', 10) || 0;
      const nextNum = Math.max(currentProp, maxExisting) + 1;
      props.setProperty(propKey, String(nextNum));
      return prefix + String(nextNum).padStart(padLen, '0');
    }, undefined, { skipFlush: true });
  }

  return {
    SUPPORTED_KEYS: Object.freeze(Object.keys(SUPPORTED_KEYS)),
    validateSettingValue: validateSettingValue,
    invalidateCache: invalidateCache,
    resolveSpreadsheet: resolveSpreadsheet,
    getAllSettings: getAllSettings,
    getSetting: getSetting,
    getBooleanSetting: getBooleanSetting,
    getNumberSetting: getNumberSetting,
    setSetting: setSetting,
    updateSettingsBatch: updateSettingsBatch,
    listUsers: listUsers,
    getUserByEmail: getUserByEmail,
    upsertUser: upsertUser,
    getEffectiveNow: getEffectiveNow,
    isTestMode: isTestMode,
    nextSequenceId: nextSequenceId
  };
})();
