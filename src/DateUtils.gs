/**
 * Date, time, working-day, and cycle-ID utility helpers.
 * All date calculations operate consistently in the configured operational timezone.
 */
const DateUtils = (function () {
  const WEEKDAY_NAMES = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

  function getTimeZone(settings) {
    return (settings && settings.TIMEZONE) || Session.getScriptTimeZone() || 'Asia/Kolkata';
  }

  function formatDate(date, tz) {
    return Utilities.formatDate(new Date(date), tz || getTimeZone(), 'yyyy-MM-dd');
  }

  function formatDateTime(date, tz) {
    return Utilities.formatDate(new Date(date), tz || getTimeZone(), 'yyyy-MM-dd HH:mm:ss');
  }

  function formatTime(value, tz) {
    if (!value) return '17:00';
    if (value instanceof Date) {
      const hh = String(value.getHours()).padStart(2, '0');
      const mm = String(value.getMinutes()).padStart(2, '0');
      return hh + ':' + mm;
    }
    const m = /(\d{1,2}):(\d{2})/.exec(String(value).trim());
    if (!m) return '17:00';
    return m[1].padStart(2, '0') + ':' + m[2];
  }

  function formatReadableDateTime(date, tz) {
    return Utilities.formatDate(new Date(date), tz || getTimeZone(), 'dd MMM yyyy, hh:mm a');
  }

  /**
   * Parses 'yyyy-MM-dd' or Date object into a Date representing local calendar day at 00:00:00.
   */
  function parseDateOnly(value, tz) {
    if (!value) return null;
    if (value instanceof Date) {
      const str = formatDate(value, tz);
      return parseDateStr(str);
    }
    const str = String(value).trim().slice(0, 10);
    return parseDateStr(str);
  }

  function parseDateStr(dateStr) {
    const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(dateStr);
    if (!match) return null;
    const year = Number(match[1]);
    const month = Number(match[2]) - 1;
    const day = Number(match[3]);
    return new Date(year, month, day, 0, 0, 0, 0);
  }

  /**
   * Combines a date ('yyyy-MM-dd' or Date) and 'HH:mm' into a full Date object.
   */
  function combineDateAndTime(dateVal, timeStr, tz) {
    const dateStr = dateVal instanceof Date ? formatDate(dateVal, tz) : String(dateVal).trim().slice(0, 10);
    const base = parseDateStr(dateStr);
    if (!base) return null;
    const normalizedTime = formatTime(timeStr, tz);
    const timeMatch = /^(\d{1,2}):(\d{2})/.exec(normalizedTime);
    const hours = timeMatch ? Number(timeMatch[1]) : 17;
    const mins = timeMatch ? Number(timeMatch[2]) : 0;
    base.setHours(hours, mins, 0, 0);
    return base;
  }

  function addDays(dateVal, days, tz) {
    const d = parseDateOnly(dateVal, tz);
    if (!d) return null;
    d.setDate(d.getDate() + Number(days));
    return d;
  }

  function addHours(dateVal, hours) {
    const d = new Date(dateVal);
    d.setTime(d.getTime() + Number(hours) * 3600 * 1000);
    return d;
  }

  function parseWorkingDays(workingDaysCsv) {
    const raw = String(workingDaysCsv || 'Mon,Tue,Wed,Thu,Fri');
    return raw
      .split(',')
      .map(function (s) { return s.trim(); })
      .filter(Boolean);
  }

  function isWorkingDay(dateVal, workingDaysCsv, tz) {
    const d = parseDateOnly(dateVal, tz);
    if (!d) return false;
    const allowed = parseWorkingDays(workingDaysCsv);
    const dayName = WEEKDAY_NAMES[d.getDay()];
    return allowed.indexOf(dayName) !== -1;
  }

  /**
   * Advances to the next working day on or after `startDate`.
   */
  function snapToWorkingDay(startDate, workingDaysCsv, tz) {
    let cursor = parseDateOnly(startDate, tz);
    for (let i = 0; i < 14; i++) {
      if (isWorkingDay(cursor, workingDaysCsv, tz)) {
        return cursor;
      }
      cursor = addDays(cursor, 1, tz);
    }
    return cursor;
  }

  /**
   * Computes the next cycle due date from a base date (completion date or current due date).
   */
  function computeNextDueDate(baseDate, cycleDays, workingDaysOnly, workingDaysCsv, tz) {
    const next = addDays(baseDate, Number(cycleDays) || 1, tz);
    if (workingDaysOnly) {
      return snapToWorkingDay(next, workingDaysCsv, tz);
    }
    return next;
  }

  function buildCycleId(taskId, dueDate, tz) {
    const dateStr = dueDate instanceof Date ? formatDate(dueDate, tz) : String(dueDate).trim().slice(0, 10);
    return String(taskId).trim() + '_' + dateStr;
  }

  function diffHours(laterDate, earlierDate) {
    return (new Date(laterDate).getTime() - new Date(earlierDate).getTime()) / (3600 * 1000);
  }

  function diffDays(laterDate, earlierDate, tz) {
    const a = parseDateOnly(laterDate, tz);
    const b = parseDateOnly(earlierDate, tz);
    return Math.round((a.getTime() - b.getTime()) / (86400 * 1000));
  }

  return {
    getTimeZone,
    formatDate,
    formatDateTime,
    formatTime,
    formatReadableDateTime,
    parseDateOnly,
    combineDateAndTime,
    addDays,
    addHours,
    isWorkingDay,
    snapToWorkingDay,
    computeNextDueDate,
    buildCycleId,
    diffHours,
    diffDays
  };
})();
