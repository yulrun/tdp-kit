/**
 * Pure UTC Excel / Google Sheets date & time serial conversion utilities.
 * Zero React / DOM dependencies; completely timezone-independent.
 */

export interface DateParts {
  year: number;
  month: number; // 1..12
  day: number; // 1..31
  hours: number; // 0..23
  minutes: number; // 0..59
  seconds: number; // 0..59
  milliseconds: number; // 0..999
  dayOfWeek: number; // 0=Sun..6=Sat
}

const MS_PER_DAY = 86_400_000;
const EPOCH_1899_12_30 = Date.UTC(1899, 11, 30);
const EPOCH_1904_01_01 = Date.UTC(1904, 0, 1);

const MONTH_NAMES = new Map<string, number>([
  ['jan', 1],
  ['january', 1],
  ['feb', 2],
  ['february', 2],
  ['mar', 3],
  ['march', 3],
  ['apr', 4],
  ['april', 4],
  ['may', 5],
  ['jun', 6],
  ['june', 6],
  ['jul', 7],
  ['july', 7],
  ['aug', 8],
  ['august', 8],
  ['sep', 9],
  ['sept', 9],
  ['september', 9],
  ['oct', 10],
  ['october', 10],
  ['nov', 11],
  ['november', 11],
  ['dec', 12],
  ['december', 12],
]);

/**
 * Converts a calendar date to an Excel serial number.
 * Supports Excel's 1900 leap-year bug (1900-01-01 = 1, 1900-02-28 = 59, 1900-03-01 = 61)
 * and the Mac 1904 date system (1904-01-01 = 0).
 */
export function dateToSerial(
  year: number,
  month: number,
  day: number,
  date1904 = false,
): number {
  const yRaw = Math.trunc(year);
  const m = Math.trunc(month);
  const d = Math.trunc(day);

  const fullYear = !date1904 && yRaw >= 0 && yRaw < 1900 ? 1900 + yRaw : yRaw;

  const ms = Date.UTC(fullYear, m - 1, d);
  if (date1904) {
    return (ms - EPOCH_1904_01_01) / MS_PER_DAY;
  }

  // Handle Excel 1900 leap-year quirk explicitly for exact Jan-Feb 1900 dates
  if (fullYear === 1900 && m === 1 && d >= 1 && d <= 31) {
    return d;
  }
  if (fullYear === 1900 && m === 2 && d >= 1 && d <= 29) {
    return 31 + d;
  }

  const serial = (ms - EPOCH_1899_12_30) / MS_PER_DAY;
  // Dates strictly before 1900-03-01 (serial < 61) aren't shifted by the phantom Feb 29, 1900
  if (serial < 61 && serial > 0) {
    return serial - 1;
  }
  return serial;
}

/** Converts an Excel serial number to UTC date & time components. */
export function serialToDateParts(serial: number, date1904 = false): DateParts {
  // Round to nearest millisecond to avoid 23:59:59.999999 -> 60s drift
  const totalMs = Math.round(serial * MS_PER_DAY);
  const daySerial = Math.floor(totalMs / MS_PER_DAY);
  const timeMs = totalMs - daySerial * MS_PER_DAY;

  const hours = Math.floor(timeMs / 3_600_000);
  const minutes = Math.floor((timeMs % 3_600_000) / 60_000);
  const seconds = Math.floor((timeMs % 60_000) / 1000);
  const milliseconds = timeMs % 1000;

  if (!date1904) {
    if (daySerial === 60) {
      // Phantom leap day 1900-02-29 (Wednesday in Excel)
      return {
        year: 1900,
        month: 2,
        day: 29,
        hours,
        minutes,
        seconds,
        milliseconds,
        dayOfWeek: 3,
      };
    }
    const adjustedDay = daySerial < 60 && daySerial > 0 ? daySerial + 1 : daySerial;
    const dt = new Date(EPOCH_1899_12_30 + adjustedDay * MS_PER_DAY);
    // Align dayOfWeek for Jan-Feb 1900 (shifted by 1 in Excel)
    let dow = dt.getUTCDay();
    if (daySerial === 0) {
      return {
        year: 1900,
        month: 1,
        day: 0,
        hours,
        minutes,
        seconds,
        milliseconds,
        dayOfWeek: 6, // Saturday (1899-12-30)
      };
    }
    if (daySerial > 0 && daySerial < 60) {
      dow = (dow + 6) % 7;
    }
    return {
      year: dt.getUTCFullYear(),
      month: dt.getUTCMonth() + 1,
      day: dt.getUTCDate(),
      hours,
      minutes,
      seconds,
      milliseconds,
      dayOfWeek: dow,
    };
  }

  const dt = new Date(EPOCH_1904_01_01 + daySerial * MS_PER_DAY);
  return {
    year: dt.getUTCFullYear(),
    month: dt.getUTCMonth() + 1,
    day: dt.getUTCDate(),
    hours,
    minutes,
    seconds,
    milliseconds,
    dayOfWeek: dt.getUTCDay(),
  };
}

/** Converts hours, minutes, seconds into a fractional Excel day serial in `[0, 1)`. */
export function timeToSerial(hours: number, minutes: number, seconds: number): number | null {
  const totalSeconds = Math.trunc(hours) * 3600 + Math.trunc(minutes) * 60 + Math.trunc(seconds);
  if (totalSeconds < 0) return null;
  const wrapped = totalSeconds % 86400;
  return wrapped / 86400;
}

/** Parses a time string (`H:MM`, `H:MM:SS`, optional `AM`/`PM`) into a fractional day serial. */
export function parseTimeString(text: string): number | null {
  const trimmed = text.trim();
  if (!trimmed) return null;
  const match = /^(\d{1,2}):(\d{1,2})(?::(\d{1,2}(?:\.\d+)?))?\s*(AM|PM|A|P)?$/i.exec(trimmed);
  if (!match) return null;

  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const seconds = match[3] ? Number(match[3]) : 0;
  const ampm = match[4]?.toUpperCase();

  if (minutes > 59 || seconds >= 60) return null;
  if (ampm === 'AM' || ampm === 'A') {
    if (hours < 1 || hours > 12) return null;
    if (hours === 12) hours = 0;
  } else if (ampm === 'PM' || ampm === 'P') {
    if (hours < 1 || hours > 12) return null;
    if (hours !== 12) hours += 12;
  } else if (hours > 23) {
    return null;
  }

  return (hours * 3600 + minutes * 60 + seconds) / 86400;
}

function expandTwoDigitYear(yy: number): number {
  return yy < 30 ? 2000 + yy : 1900 + yy;
}

/**
 * Parses common ISO, US, and named-month date strings (with optional time suffix)
 * into an Excel serial number. Returns `null` if not recognized.
 */
export function parseDateString(text: string, date1904 = false): number | null {
  const trimmed = text.trim();
  if (!trimmed) return null;

  // Split optional time portion
  let datePart = trimmed;
  let timeSerial = 0;

  const isoDateTime = /^(\d{4}-\d{1,2}-\d{1,2})[T\s]+(.+)$/.exec(trimmed);
  if (isoDateTime) {
    datePart = isoDateTime[1];
    const tRaw = isoDateTime[2].replace(/Z$/i, '').replace(/[+-]\d{2}:\d{2}$/, '').trim();
    const parsedTime = parseTimeString(tRaw);
    if (parsedTime === null) return null;
    timeSerial = parsedTime;
  } else {
    const spaceTime = /^(.+?)\s+(\d{1,2}:\d{1,2}(?::\d{1,2}(?:\.\d+)?)?(?:\s*(?:AM|PM|A|P))?)$/i.exec(
      trimmed,
    );
    if (spaceTime) {
      datePart = spaceTime[1].trim();
      const parsedTime = parseTimeString(spaceTime[2]);
      if (parsedTime === null) return null;
      timeSerial = parsedTime;
    }
  }

  let year: number | null = null;
  let month: number | null = null;
  let day: number | null = null;

  // YYYY-MM-DD or YYYY/MM/DD
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/.exec(datePart);
  if (m) {
    year = Number(m[1]);
    month = Number(m[2]);
    day = Number(m[3]);
  }

  // M/D/YYYY or M/D/YY (or M-D-YYYY)
  if (year === null) {
    m = /^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})$/.exec(datePart);
    if (m) {
      month = Number(m[1]);
      day = Number(m[2]);
      const rawYear = Number(m[3]);
      year = m[3].length === 2 ? expandTwoDigitYear(rawYear) : rawYear;
    }
  }

  // D-MMM-YYYY, D-MMM-YY, D MMM YYYY, D-MMM
  if (year === null) {
    m = /^(\d{1,2})[\s-]+([A-Za-z]+)(?:[\s-]+(\d{2,4}))?$/.exec(datePart);
    if (m) {
      const mNum = MONTH_NAMES.get(m[2].toLowerCase());
      if (mNum) {
        day = Number(m[1]);
        month = mNum;
        year = m[3]
          ? m[3].length === 2
            ? expandTwoDigitYear(Number(m[3]))
            : Number(m[3])
          : new Date().getUTCFullYear();
      }
    }
  }

  // MMM D, YYYY or MMM D YYYY
  if (year === null) {
    m = /^([A-Za-z]+)\s+(\d{1,2})(?:,?\s+(\d{2,4}))?$/.exec(datePart);
    if (m) {
      const mNum = MONTH_NAMES.get(m[1].toLowerCase());
      if (mNum) {
        month = mNum;
        day = Number(m[2]);
        year = m[3]
          ? m[3].length === 2
            ? expandTwoDigitYear(Number(m[3]))
            : Number(m[3])
          : new Date().getUTCFullYear();
      }
    }
  }

  if (year === null || month === null || day === null) {
    return null;
  }
  if (month < 1 || month > 12 || day < 1 || day > 31) {
    return null;
  }
  // Validate actual calendar day (reject Feb 30, etc. — except 1900-02-29 in 1900 system)
  if (!(year === 1900 && month === 2 && day === 29 && !date1904)) {
    const check = new Date(Date.UTC(year, month - 1, day));
    if (
      check.getUTCFullYear() !== year ||
      check.getUTCMonth() + 1 !== month ||
      check.getUTCDate() !== day
    ) {
      return null;
    }
  }

  return dateToSerial(year, month, day, date1904) + timeSerial;
}

/**
 * Checks whether an Excel custom number format string formats a date or time,
 * ignoring quoted literals, `\x` escapes, and `[Color]`/`[$...]` brackets.
 */
export function isDateNumFmt(numFmt: string | undefined): boolean {
  if (!numFmt) return false;
  const trimmed = numFmt.trim();
  if (!trimmed || trimmed.toLowerCase() === 'general' || trimmed === '@') {
    return false;
  }

  let i = 0;
  let hasDateOrTimeToken = false;
  while (i < trimmed.length) {
    const ch = trimmed[i];
    if (ch === ';') {
      // Check first section only (primary format)
      break;
    }
    if (ch === '"') {
      i += 1;
      while (i < trimmed.length && trimmed[i] !== '"') i += 1;
      i += 1;
      continue;
    }
    if (ch === '\\' || ch === '_' || ch === '*') {
      i += 2;
      continue;
    }
    if (ch === '[') {
      const close = trimmed.indexOf(']', i + 1);
      if (close < 0) break;
      const bracket = trimmed.slice(i + 1, close).toLowerCase();
      if (/^(h+|m+|s+)$/.test(bracket)) {
        return true;
      }
      i = close + 1;
      continue;
    }
    const lower = ch.toLowerCase();
    if (lower === 'y' || lower === 'm' || lower === 'd' || lower === 'h' || lower === 's') {
      hasDateOrTimeToken = true;
    }
    if (
      trimmed.slice(i, i + 5).toLowerCase() === 'am/pm' ||
      trimmed.slice(i, i + 3).toLowerCase() === 'a/p'
    ) {
      hasDateOrTimeToken = true;
    }
    i += 1;
  }
  return hasDateOrTimeToken;
}

/** Returns today's date as an integer Excel serial number (UTC). */
export function todaySerial(date1904 = false, now: Date = new Date()): number {
  return dateToSerial(now.getUTCFullYear(), now.getUTCMonth() + 1, now.getUTCDate(), date1904);
}

/** Returns the current date & time as a fractional Excel serial number (UTC). */
export function nowSerial(date1904 = false, now: Date = new Date()): number {
  const d = todaySerial(date1904, now);
  const t =
    (now.getUTCHours() * 3600 +
      now.getUTCMinutes() * 60 +
      now.getUTCSeconds() +
      now.getUTCMilliseconds() / 1000) /
    86400;
  return d + t;
}
