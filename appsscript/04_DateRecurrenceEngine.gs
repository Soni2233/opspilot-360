/**
 * @fileoverview Deterministic Asia/Kolkata (IST) Date & Recurrence Engine.
 * Supports configurable ISO working weekdays (1=Mon..7=Sun) + holiday dates
 * and N-day recurring schedules (7, 15, 30, or custom 1..365 days).
 */

const DateRecurrenceEngine = (function () {
  const TZ = CONFIG.DEFAULT_TIMEZONE; // Asia/Kolkata (UTC+05:30, no DST)

  function formatIstTimestamp(date) {
    if (!(date instanceof Date) || isNaN(date.getTime())) {
      return '';
    }
    return Utilities.formatDate(date, TZ, 'yyyy-MM-dd HH:mm:ss');
  }

  function formatIstDisplay(date) {
    if (!(date instanceof Date) || isNaN(date.getTime())) {
      return '';
    }
    return Utilities.formatDate(date, TZ, 'yyyy-MM-dd HH:mm') + ' IST';
  }

  function getIstDateKey(date) {
    return Utilities.formatDate(date, TZ, 'yyyy-MM-dd');
  }

  /**
   * Returns IST components including ISO weekday (isoDow: 1=Mon .. 7=Sun).
   */
  function getIstParts(date) {
    const str = Utilities.formatDate(date, TZ, 'yyyy-MM-dd-HH-mm-ss-u');
    const p = str.split('-');
    const isoDow = parseInt(p[6], 10);
    return {
      year: parseInt(p[0], 10),
      month: parseInt(p[1], 10),
      day: parseInt(p[2], 10),
      hour: parseInt(p[3], 10),
      minute: parseInt(p[4], 10),
      second: parseInt(p[5], 10),
      isoDow: isoDow,
      dayOfWeek: isoDow === 7 ? 0 : isoDow
    };
  }

  function buildIstDate(year, month, day, hour, minute, second) {
    const utcMs = Date.UTC(year, month - 1, day, hour || 0, minute || 0, second || 0) - (330 * 60 * 1000);
    return new Date(utcMs);
  }

  function addIstDays(baseDate, days, overrideHour, overrideMinute) {
    const parts = getIstParts(baseDate);
    const h = typeof overrideHour === 'number' ? overrideHour : parts.hour;
    const m = typeof overrideMinute === 'number' ? overrideMinute : parts.minute;
    const utcMs = Date.UTC(parts.year, parts.month - 1, parts.day + days, h, m, 0) - (330 * 60 * 1000);
    return new Date(utcMs);
  }

  function parseTimeString(timeVal, defaultHour, defaultMinute) {
    if (timeVal instanceof Date && !isNaN(timeVal.getTime())) {
      const p = getIstParts(timeVal);
      return { hour: p.hour, minute: p.minute };
    }
    const str = String(timeVal || '').trim();
    const match = /^(\d{1,2}):(\d{2})$/.exec(str);
    if (match) {
      return {
        hour: Math.min(23, Math.max(0, parseInt(match[1], 10))),
        minute: Math.min(59, Math.max(0, parseInt(match[2], 10)))
      };
    }
    return {
      hour: typeof defaultHour === 'number' ? defaultHour : 18,
      minute: typeof defaultMinute === 'number' ? defaultMinute : 0
    };
  }

  function isValidCalendarComponents(year, month, day, hour, minute, second) {
    if (year < 1970 || year > 2100 || month < 1 || month > 12 || day < 1 || day > 31) {
      return false;
    }
    if (hour < 0 || hour > 23 || minute < 0 || minute > 59 || second < 0 || second > 59) {
      return false;
    }
    const probe = new Date(Date.UTC(year, month - 1, day, hour, minute, second));
    return (
      probe.getUTCFullYear() === year &&
      probe.getUTCMonth() === month - 1 &&
      probe.getUTCDate() === day &&
      probe.getUTCHours() === hour &&
      probe.getUTCMinutes() === minute &&
      probe.getUTCSeconds() === second
    );
  }

  function parseIsoDate(val) {
    if (val instanceof Date) {
      return isNaN(val.getTime()) ? null : new Date(val.getTime());
    }
    if (typeof val === 'number' || typeof val === 'boolean') {
      return null;
    }
    const str = String(val || '').trim();
    if (!str) {
      return null;
    }
    const plainMatch = /^(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?$/.exec(str);
    if (plainMatch) {
      const y = parseInt(plainMatch[1], 10);
      const m = parseInt(plainMatch[2], 10);
      const d = parseInt(plainMatch[3], 10);
      const hh = parseInt(plainMatch[4], 10);
      const mm = parseInt(plainMatch[5], 10);
      const ss = plainMatch[6] ? parseInt(plainMatch[6], 10) : 0;
      if (!isValidCalendarComponents(y, m, d, hh, mm, ss)) {
        return null;
      }
      return buildIstDate(y, m, d, hh, mm, ss);
    }
    const dateOnlyMatch = /^(\d{4})-(\d{2})-(\d{2})$/.exec(str);
    if (dateOnlyMatch) {
      const y = parseInt(dateOnlyMatch[1], 10);
      const m = parseInt(dateOnlyMatch[2], 10);
      const d = parseInt(dateOnlyMatch[3], 10);
      if (!isValidCalendarComponents(y, m, d, 0, 0, 0)) {
        return null;
      }
      return buildIstDate(y, m, d, 0, 0, 0);
    }
    const tzIsoMatch = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2})(?:\.\d{1,3})?)?(Z|[+\-]\d{2}:?\d{2})$/.exec(str);
    if (tzIsoMatch) {
      const y = parseInt(tzIsoMatch[1], 10);
      const m = parseInt(tzIsoMatch[2], 10);
      const d = parseInt(tzIsoMatch[3], 10);
      const hh = parseInt(tzIsoMatch[4], 10);
      const mm = parseInt(tzIsoMatch[5], 10);
      const ss = tzIsoMatch[6] ? parseInt(tzIsoMatch[6], 10) : 0;
      if (!isValidCalendarComponents(y, m, d, hh, mm, ss)) {
        return null;
      }
      const tzToken = tzIsoMatch[7];
      if (tzToken !== 'Z') {
        const cleanOffset = tzToken.replace(':', '');
        const oh = parseInt(cleanOffset.slice(1, 3), 10);
        const om = parseInt(cleanOffset.slice(3, 5), 10);
        if (oh > 14 || om > 59) {
          return null;
        }
      }
      const parsed = new Date(str);
      return isNaN(parsed.getTime()) ? null : parsed;
    }
    return null;
  }

  function getHolidayMap(rawHolidays) {
    const map = {};
    String(rawHolidays || '')
      .split(/[,;\s]+/)
      .map(function (s) { return s.trim(); })
      .filter(function (s) { return /^\d{4}-\d{2}-\d{2}$/.test(s); })
      .forEach(function (d) { map[d] = true; });
    return map;
  }

  function getWorkingDaysSet(ss) {
    const raw = SettingsService.getSetting('WORKING_DAYS', ss) || '1,2,3,4,5';
    const set = {};
    raw.split(/[,;\s]+/)
      .map(function (s) { return s.trim(); })
      .filter(function (s) { return ['1', '2', '3', '4', '5', '6', '7'].indexOf(s) !== -1; })
      .forEach(function (d) { set[parseInt(d, 10)] = true; });
    if (Object.keys(set).length === 0) {
      [1, 2, 3, 4, 5].forEach(function (d) { set[d] = true; });
    }
    return set;
  }

  function isWorkingDay(date, ss) {
    const workingSet = getWorkingDaysSet(ss);
    const holidays = getHolidayMap(SettingsService.getSetting('HOLIDAY_DATES', ss));
    const parts = getIstParts(date);
    const key = getIstDateKey(date);
    if (holidays[key]) {
      return false;
    }
    return Boolean(workingSet[parts.isoDow]);
  }

  function nextWorkingDay(baseDate, minDays, hour, minute, ss) {
    let candidate = addIstDays(baseDate, minDays, hour, minute);
    let safety = 0;
    while (!isWorkingDay(candidate, ss) && safety < 366) {
      candidate = addIstDays(candidate, 1, hour, minute);
      safety++;
    }
    if (!isWorkingDay(candidate, ss)) {
      throw SecurityService.createPublicError('NO_WORKING_DAY_FOUND', 'Unable to find an upcoming working day within 366 days.');
    }
    return candidate;
  }

  function calculateNextDueDate(task, completionTime, ss) {
    const dueTime = parseTimeString(
      task.dueTime,
      SettingsService.getNumberSetting('PORTAL_DUE_HOUR', 18, 0, 23, ss),
      0
    );
    const anchorMode = SettingsService.getSetting('RECURRENCE_ANCHOR_MODE', ss) || CONFIG.RECURRENCE_ANCHOR_MODE.FROM_COMPLETION;
    const currentDue = parseIsoDate(task.currentDueAt) || completionTime;

    if (task.frequencyType === CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY) {
      const dueKey = getIstDateKey(currentDue);
      const compKey = getIstDateKey(completionTime);
      const anchor = compKey >= dueKey ? completionTime : currentDue;
      return nextWorkingDay(anchor, 1, dueTime.hour, dueTime.minute, ss);
    }

    const intervalDays = Math.max(1, parseInt(task.frequencyDays, 10) || 7);
    let nextDue;

    if (anchorMode === CONFIG.RECURRENCE_ANCHOR_MODE.FIXED_SCHEDULE) {
      nextDue = addIstDays(currentDue, intervalDays, dueTime.hour, dueTime.minute);
      let guard = 0;
      while (nextDue.getTime() <= completionTime.getTime() && guard < 200) {
        nextDue = addIstDays(nextDue, intervalDays, dueTime.hour, dueTime.minute);
        guard++;
      }
      if (nextDue.getTime() <= completionTime.getTime()) {
        throw SecurityService.createPublicError('RECURRENCE_COLLISION_LIMIT', 'Fixed schedule exceeded 200 intervals trying to advance past completion time.');
      }
    } else {
      const dueKey = getIstDateKey(currentDue);
      const compKey = getIstDateKey(completionTime);
      const anchor = compKey >= dueKey ? completionTime : currentDue;
      nextDue = addIstDays(anchor, intervalDays, dueTime.hour, dueTime.minute);
    }

    const rollWorking = SettingsService.getBooleanSetting('PORTAL_ROLL_TO_WORKING_DAY', false, ss);
    if (rollWorking && !isWorkingDay(nextDue, ss)) {
      nextDue = nextWorkingDay(nextDue, 1, dueTime.hour, dueTime.minute, ss);
    }

    return nextDue;
  }

  function calculateInitialDueDate(frequencyType, frequencyDays, dueTimeStr, startRef, ss) {
    const dueTime = parseTimeString(dueTimeStr, 18, 0);
    if (frequencyType === CONFIG.FREQUENCY_TYPES.DAILY_WORKING_DAY) {
      const p = getIstParts(startRef);
      const todayDue = buildIstDate(p.year, p.month, p.day, dueTime.hour, dueTime.minute, 0);
      if (isWorkingDay(todayDue, ss) && startRef.getTime() <= todayDue.getTime()) {
        return todayDue;
      }
      return nextWorkingDay(startRef, 1, dueTime.hour, dueTime.minute, ss);
    }
    const intervalDays = Math.max(1, parseInt(frequencyDays, 10) || 7);
    return addIstDays(startRef, intervalDays, dueTime.hour, dueTime.minute);
  }

  /**
   * Deterministic Recurrence Period Key preventing duplicate cycles within the same period.
   * @param {string} taskId
   * @param {Date} dueAt
   * @return {string}
   */
  function buildPeriodKey(taskId, dueAt) {
    return taskId + '|' + getIstDateKey(dueAt);
  }

  function hoursBetween(start, end) {
    if (!(start instanceof Date) || !(end instanceof Date)) {
      return 0;
    }
    return (end.getTime() - start.getTime()) / (1000 * 60 * 60);
  }

  return {
    formatIstTimestamp: formatIstTimestamp,
    formatIstDisplay: formatIstDisplay,
    getIstDateKey: getIstDateKey,
    getIstParts: getIstParts,
    buildIstDate: buildIstDate,
    addIstDays: addIstDays,
    parseTimeString: parseTimeString,
    parseIsoDate: parseIsoDate,
    isWorkingDay: isWorkingDay,
    nextWorkingDay: nextWorkingDay,
    calculateNextDueDate: calculateNextDueDate,
    calculateInitialDueDate: calculateInitialDueDate,
    buildPeriodKey: buildPeriodKey,
    hoursBetween: hoursBetween
  };
})();
