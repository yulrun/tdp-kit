/**
 * Excel custom number, currency, percentage, scientific, fraction, and date/time formatter.
 * Pure TypeScript — zero React / DOM dependencies.
 */

import type {
  SCell,
  SCellStyle,
  SCellValue,
  SCellValueType,
} from '../../types/sheets';
import { isDateNumFmt, serialToDateParts } from './dateSerial';
import { getBuiltinNumFmt } from './formats/xlsx/builtinFormats';

export interface FormattedCellResult {
  text: string;
  color?: string;
  isDate?: boolean;
}

interface ConditionRule {
  op: '>' | '<' | '>=' | '<=' | '=' | '<>';
  value: number;
}

interface ParsedSection {
  raw: string;
  color?: string;
  condition?: ConditionRule;
  isDate: boolean;
}

const NAMED_COLORS: Readonly<Record<string, string>> = {
  black: '#000000',
  white: '#FFFFFF',
  red: '#C00000',
  green: '#107C10',
  blue: '#0078D4',
  yellow: '#B78103',
  magenta: '#B4009E',
  cyan: '#008272',
};

const SHORT_MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const FULL_MONTHS = [
  'January', 'February', 'March', 'April', 'May', 'June',
  'July', 'August', 'September', 'October', 'November', 'December',
];
const SHORT_DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const FULL_DAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];

function splitSections(numFmt: string): string[] {
  const sections: string[] = [];
  let start = 0;
  let inQuote = false;
  let inBracket = false;

  for (let i = 0; i < numFmt.length; i += 1) {
    const ch = numFmt[i];
    if (ch === '\\' && !inQuote) {
      i += 1;
      continue;
    }
    if (ch === '"') {
      inQuote = !inQuote;
      continue;
    }
    if (!inQuote) {
      if (ch === '[') inBracket = true;
      else if (ch === ']') inBracket = false;
      else if (ch === ';' && !inBracket) {
        sections.push(numFmt.slice(start, i));
        start = i + 1;
      }
    }
  }
  sections.push(numFmt.slice(start));
  return sections.slice(0, 4);
}

function parseSectionMeta(raw: string): ParsedSection {
  let color: string | undefined;
  let condition: ConditionRule | undefined;
  let i = 0;
  let inQuote = false;

  while (i < raw.length) {
    const ch = raw[i];
    if (ch === '\\' && !inQuote) {
      i += 2;
      continue;
    }
    if (ch === '"') {
      inQuote = !inQuote;
      i += 1;
      continue;
    }
    if (!inQuote && ch === '[') {
      const close = raw.indexOf(']', i + 1);
      if (close < 0) break;
      const body = raw.slice(i + 1, close);
      const lower = body.toLowerCase();
      if (lower in NAMED_COLORS) {
        color = NAMED_COLORS[lower];
      } else {
        const condMatch = /^(>=|<=|<>|>|<|=)\s*(-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?)$/.exec(
          body.trim(),
        );
        if (condMatch) {
          condition = {
            op: condMatch[1] as ConditionRule['op'],
            value: Number(condMatch[2]),
          };
        }
      }
      i = close + 1;
      continue;
    }
    i += 1;
  }

  return {
    raw,
    color,
    condition,
    isDate: isDateNumFmt(raw),
  };
}

function matchesCondition(n: number, cond: ConditionRule): boolean {
  switch (cond.op) {
    case '>':
      return n > cond.value;
    case '<':
      return n < cond.value;
    case '>=':
      return n >= cond.value;
    case '<=':
      return n <= cond.value;
    case '=':
      return n === cond.value;
    case '<>':
      return n !== cond.value;
  }
}

function formatGeneralNumber(n: number): string {
  if (!Number.isFinite(n)) return '#NUM!';
  const normalized = Object.is(n, -0) || n === 0 ? 0 : n;
  if (normalized === 0) return '0';
  const abs = Math.abs(normalized);
  if (abs >= 1e11 || abs < 1e-9) {
    const exp = normalized.toExponential(6);
    return exp.replace(/(\.\d*?[1-9])0+e/, '$1E').replace(/\.0+e/, 'E').replace('e', 'E');
  }
  const clean = Number(normalized.toPrecision(12));
  return String(Object.is(clean, -0) ? 0 : clean);
}

function extractCurrencyBracket(body: string): string | null {
  if (!body.startsWith('$')) return null;
  const content = body.slice(1);
  const dashIdx = content.indexOf('-');
  return dashIdx >= 0 ? content.slice(0, dashIdx) : content;
}

function stripMetaAndFormatTextSection(section: string, text: string): string {
  let out = '';
  let i = 0;
  let hasAt = false;
  while (i < section.length) {
    const ch = section[i];
    if (ch === '"') {
      i += 1;
      while (i < section.length && section[i] !== '"') {
        out += section[i];
        i += 1;
      }
      i += 1;
      continue;
    }
    if (ch === '\\') {
      if (i + 1 < section.length) out += section[i + 1];
      i += 2;
      continue;
    }
    if (ch === '_') {
      out += ' ';
      i += 2;
      continue;
    }
    if (ch === '*') {
      i += 2;
      continue;
    }
    if (ch === '[') {
      const close = section.indexOf(']', i + 1);
      if (close < 0) break;
      const sym = extractCurrencyBracket(section.slice(i + 1, close));
      if (sym !== null) out += sym;
      i = close + 1;
      continue;
    }
    if (ch === '@') {
      hasAt = true;
      out += text;
      i += 1;
      continue;
    }
    out += ch;
    i += 1;
  }
  return hasAt ? out : text;
}

interface DateToken {
  kind: 'lit' | 'tok';
  value: string;
}

function tokenizeDateSection(section: string): { tokens: DateToken[]; hasAmPm: boolean } {
  const tokens: DateToken[] = [];
  let hasAmPm = false;
  let i = 0;

  while (i < section.length) {
    const ch = section[i];
    if (ch === '"') {
      let lit = '';
      i += 1;
      while (i < section.length && section[i] !== '"') {
        lit += section[i];
        i += 1;
      }
      i += 1;
      tokens.push({ kind: 'lit', value: lit });
      continue;
    }
    if (ch === '\\') {
      tokens.push({ kind: 'lit', value: i + 1 < section.length ? section[i + 1] : '' });
      i += 2;
      continue;
    }
    if (ch === '_') {
      tokens.push({ kind: 'lit', value: ' ' });
      i += 2;
      continue;
    }
    if (ch === '*') {
      i += 2;
      continue;
    }
    if (ch === '[') {
      const close = section.indexOf(']', i + 1);
      if (close < 0) break;
      const body = section.slice(i + 1, close);
      const lower = body.toLowerCase();
      if (/^(h+|m+|s+)$/.test(lower)) {
        tokens.push({ kind: 'tok', value: `[${lower}]` });
      } else {
        const sym = extractCurrencyBracket(body);
        if (sym !== null) tokens.push({ kind: 'lit', value: sym });
      }
      i = close + 1;
      continue;
    }

    const restLower = section.slice(i).toLowerCase();
    if (restLower.startsWith('am/pm')) {
      hasAmPm = true;
      tokens.push({ kind: 'tok', value: section.slice(i, i + 5) });
      i += 5;
      continue;
    }
    if (restLower.startsWith('a/p')) {
      hasAmPm = true;
      tokens.push({ kind: 'tok', value: section.slice(i, i + 3) });
      i += 3;
      continue;
    }

    const lower = ch.toLowerCase();
    if (lower === 'y' || lower === 'm' || lower === 'd' || lower === 'h' || lower === 's') {
      let j = i;
      while (j < section.length && section[j].toLowerCase() === lower) j += 1;
      tokens.push({ kind: 'tok', value: section.slice(i, j).toLowerCase() });
      i = j;
      continue;
    }

    if (ch === '.') {
      let j = i + 1;
      while (j < section.length && section[j] === '0') j += 1;
      if (j > i + 1) {
        tokens.push({ kind: 'tok', value: section.slice(i, j) });
        i = j;
        continue;
      }
    }

    tokens.push({ kind: 'lit', value: ch });
    i += 1;
  }

  return { tokens, hasAmPm };
}

function formatDateSerial(serial: number, section: string, date1904: boolean): string {
  if (!Number.isFinite(serial) || serial < 0) {
    return '###';
  }
  const { tokens, hasAmPm } = tokenizeDateSection(section);

  // Determine fractional second precision if present
  let fracDigits = 0;
  for (const t of tokens) {
    if (t.kind === 'tok' && t.value.startsWith('.')) {
      fracDigits = Math.max(fracDigits, t.value.length - 1);
    }
  }

  // Round serial to appropriate precision to prevent 00:59.999 rounding glitches
  const scale = fracDigits > 0 ? 86400 * Math.pow(10, fracDigits) : 86400;
  const roundedSerial = Math.round(serial * scale) / scale;
  const parts = serialToDateParts(roundedSerial, date1904);

  const totalHoursElapsed = Math.floor(roundedSerial * 24 + 1e-9);
  const totalMinutesElapsed = Math.floor(roundedSerial * 1440 + 1e-9);
  const totalSecondsElapsed = Math.floor(roundedSerial * 86400 + 1e-9);

  // Disambiguate 'm'/'mm' as minutes vs months
  const isMinuteToken = new Array<boolean>(tokens.length).fill(false);
  for (let idx = 0; idx < tokens.length; idx += 1) {
    const t = tokens[idx];
    if (t.kind !== 'tok' || (t.value !== 'm' && t.value !== 'mm')) continue;
    let prevTok: string | null = null;
    let nextTok: string | null = null;
    for (let p = idx - 1; p >= 0; p -= 1) {
      if (tokens[p].kind === 'tok') {
        prevTok = tokens[p].value;
        break;
      }
    }
    for (let n = idx + 1; n < tokens.length; n += 1) {
      if (tokens[n].kind === 'tok') {
        nextTok = tokens[n].value;
        break;
      }
    }
    if (
      prevTok === 'h' ||
      prevTok === 'hh' ||
      prevTok === '[h]' ||
      prevTok === '[hh]' ||
      nextTok === 's' ||
      nextTok === 'ss' ||
      nextTok === '[s]' ||
      nextTok === '[ss]'
    ) {
      isMinuteToken[idx] = true;
    }
  }

  const displayHour = hasAmPm ? parts.hours % 12 || 12 : parts.hours;
  const isPm = parts.hours >= 12;

  let out = '';
  for (let idx = 0; idx < tokens.length; idx += 1) {
    const t = tokens[idx];
    if (t.kind === 'lit') {
      out += t.value;
      continue;
    }
    const v = t.value;
    if (v.startsWith('.')) {
      const d = v.length - 1;
      const frac = Math.floor((roundedSerial * 86400 - Math.floor(roundedSerial * 86400)) * Math.pow(10, d) + 1e-6);
      out += `.${String(Math.max(0, frac)).padStart(d, '0')}`;
    } else if (v === 'yyyy' || v === 'yyy') {
      out += String(parts.year).padStart(4, '0');
    } else if (v === 'yy' || v === 'y') {
      out += String(parts.year % 100).padStart(2, '0');
    } else if (v === 'mmmm') {
      out += FULL_MONTHS[parts.month - 1] ?? '';
    } else if (v === 'mmm') {
      out += SHORT_MONTHS[parts.month - 1] ?? '';
    } else if (v === 'mm') {
      out += isMinuteToken[idx]
        ? String(parts.minutes).padStart(2, '0')
        : String(parts.month).padStart(2, '0');
    } else if (v === 'm') {
      out += isMinuteToken[idx] ? String(parts.minutes) : String(parts.month);
    } else if (v === 'mmmmm') {
      out += (SHORT_MONTHS[parts.month - 1] ?? '')[0] ?? '';
    } else if (v === 'dddd') {
      out += FULL_DAYS[parts.dayOfWeek] ?? '';
    } else if (v === 'ddd') {
      out += SHORT_DAYS[parts.dayOfWeek] ?? '';
    } else if (v === 'dd') {
      out += String(parts.day).padStart(2, '0');
    } else if (v === 'd') {
      out += String(parts.day);
    } else if (v === 'hh') {
      out += String(displayHour).padStart(2, '0');
    } else if (v === 'h') {
      out += String(displayHour);
    } else if (v === 'ss') {
      out += String(parts.seconds).padStart(2, '0');
    } else if (v === 's') {
      out += String(parts.seconds);
    } else if (v.startsWith('[h')) {
      const pad = v.length - 2;
      out += String(totalHoursElapsed).padStart(pad, '0');
    } else if (v.startsWith('[m')) {
      const pad = v.length - 2;
      out += String(totalMinutesElapsed).padStart(pad, '0');
    } else if (v.startsWith('[s')) {
      const pad = v.length - 2;
      out += String(totalSecondsElapsed).padStart(pad, '0');
    } else if (v.toLowerCase() === 'am/pm') {
      const isUpper = v[0] === 'A';
      out += isPm ? (isUpper ? 'PM' : 'pm') : isUpper ? 'AM' : 'am';
    } else if (v.toLowerCase() === 'a/p') {
      const isUpper = v[0] === 'A';
      out += isPm ? (isUpper ? 'P' : 'p') : isUpper ? 'A' : 'a';
    } else {
      out += v;
    }
  }
  return out;
}

function addThousandsCommas(intDigits: string): string {
  return intDigits.replace(/\B(?=(\d{3})+(?!\d))/g, ',');
}

function approximateFraction(value: number, maxDenom: number): { num: number; den: number } {
  if (value === 0) return { num: 0, den: 1 };
  let bestNum = 0;
  let bestDen = 1;
  let bestErr = Math.abs(value);
  for (let den = 1; den <= maxDenom; den += 1) {
    const num = Math.round(value * den);
    const err = Math.abs(value - num / den);
    if (err < bestErr - 1e-12) {
      bestErr = err;
      bestNum = num;
      bestDen = den;
      if (err < 1e-10) break;
    }
  }
  return { num: bestNum, den: bestDen };
}

function renderLiteralPieces(raw: string): string {
  let out = '';
  let i = 0;
  while (i < raw.length) {
    const ch = raw[i];
    if (ch === '"') {
      i += 1;
      while (i < raw.length && raw[i] !== '"') {
        out += raw[i];
        i += 1;
      }
      i += 1;
      continue;
    }
    if (ch === '\\') {
      if (i + 1 < raw.length) out += raw[i + 1];
      i += 2;
      continue;
    }
    if (ch === '_') {
      out += ' ';
      i += 2;
      continue;
    }
    if (ch === '*') {
      i += 2;
      continue;
    }
    if (ch === '[') {
      const close = raw.indexOf(']', i + 1);
      if (close < 0) break;
      const sym = extractCurrencyBracket(raw.slice(i + 1, close));
      if (sym !== null) out += sym;
      i = close + 1;
      continue;
    }
    out += ch;
    i += 1;
  }
  return out;
}

interface ParsedNumPiece {
  kind: 'lit' | 'ph' | 'comma' | 'dot' | 'pct' | 'exp' | 'slash';
  value: string;
}

function tokenizeNumericSection(section: string): ParsedNumPiece[] {
  const pieces: ParsedNumPiece[] = [];
  let i = 0;

  while (i < section.length) {
    const ch = section[i];
    if (ch === '"') {
      let lit = '';
      i += 1;
      while (i < section.length && section[i] !== '"') {
        lit += section[i];
        i += 1;
      }
      i += 1;
      pieces.push({ kind: 'lit', value: lit });
      continue;
    }
    if (ch === '\\') {
      pieces.push({ kind: 'lit', value: i + 1 < section.length ? section[i + 1] : '' });
      i += 2;
      continue;
    }
    if (ch === '_') {
      pieces.push({ kind: 'lit', value: ' ' });
      i += 2;
      continue;
    }
    if (ch === '*') {
      i += 2;
      continue;
    }
    if (ch === '[') {
      const close = section.indexOf(']', i + 1);
      if (close < 0) break;
      const sym = extractCurrencyBracket(section.slice(i + 1, close));
      if (sym !== null) pieces.push({ kind: 'lit', value: sym });
      i = close + 1;
      continue;
    }
    if (ch === '0' || ch === '#' || ch === '?') {
      pieces.push({ kind: 'ph', value: ch });
      i += 1;
      continue;
    }
    if (ch === ',') {
      pieces.push({ kind: 'comma', value: ',' });
      i += 1;
      continue;
    }
    if (ch === '.') {
      pieces.push({ kind: 'dot', value: '.' });
      i += 1;
      continue;
    }
    if (ch === '%') {
      pieces.push({ kind: 'pct', value: '%' });
      i += 1;
      continue;
    }
    if (ch === '/') {
      pieces.push({ kind: 'slash', value: '/' });
      i += 1;
      continue;
    }
    if ((ch === 'E' || ch === 'e') && (section[i + 1] === '+' || section[i + 1] === '-')) {
      pieces.push({ kind: 'exp', value: section.slice(i, i + 2) });
      i += 2;
      continue;
    }
    pieces.push({ kind: 'lit', value: ch });
    i += 1;
  }

  return pieces;
}

function formatPatternDigits(digits: string, placeholders: string[], alignRight: boolean): string {
  if (placeholders.length === 0) return digits;

  if (alignRight) {
    const out = new Array<string>(placeholders.length).fill('');
    let dIdx = digits.length - 1;
    for (let pIdx = placeholders.length - 1; pIdx >= 0; pIdx -= 1) {
      const ph = placeholders[pIdx];
      if (dIdx >= 0) {
        out[pIdx] = digits[dIdx];
        dIdx -= 1;
      } else if (ph === '0') {
        out[pIdx] = '0';
      } else if (ph === '?') {
        out[pIdx] = ' ';
      }
    }
    const overflow = dIdx >= 0 ? digits.slice(0, dIdx + 1) : '';
    return overflow + out.join('');
  }

  // Left-aligned (fractional part)
  let out = '';
  for (let i = 0; i < placeholders.length; i += 1) {
    const ph = placeholders[i];
    if (i < digits.length) {
      out += digits[i];
    } else if (ph === '0') {
      out += '0';
    } else if (ph === '?') {
      out += ' ';
    }
  }
  return out;
}

function formatNumericSection(absValue: number, section: string, prependMinus: boolean): string {
  if (section.trim().toLowerCase() === 'general') {
    const formatted = formatGeneralNumber(absValue);
    return prependMinus && absValue !== 0 ? `-${formatted}` : formatted;
  }

  const pieces = tokenizeNumericSection(section);
  const hasPlaceholder = pieces.some((p) => p.kind === 'ph');
  if (!hasPlaceholder) {
    // Pure literal section (e.g. `"-"`, `"Zero"`)
    const lit = renderLiteralPieces(section);
    return prependMinus ? `-${lit}` : lit;
  }

  // Count percentages
  const pctCount = pieces.filter((p) => p.kind === 'pct').length;
  let val = absValue * Math.pow(100, pctCount);

  // Check fraction format (`# ?/?`, `# ??/??`, `?/?`)
  const slashIdx = pieces.findIndex((p) => p.kind === 'slash');
  if (slashIdx >= 0) {
    const beforeSlash = pieces.slice(0, slashIdx);
    const afterSlash = pieces.slice(slashIdx + 1);
    const denPh = afterSlash.filter((p) => p.kind === 'ph').map((p) => p.value);
    const maxDen = Math.pow(10, Math.max(1, denPh.length)) - 1;

    // Split integer part and numerator placeholders from beforeSlash
    let lastGap = -1;
    let seenPh = false;
    for (let i = beforeSlash.length - 1; i >= 0; i -= 1) {
      if (beforeSlash[i].kind === 'ph') {
        seenPh = true;
      } else if (seenPh) {
        lastGap = i;
        break;
      }
    }
    const hasIntPart = beforeSlash.slice(0, Math.max(0, lastGap)).some((p) => p.kind === 'ph');
    const numPh = beforeSlash
      .slice(Math.max(0, lastGap + 1))
      .filter((p) => p.kind === 'ph')
      .map((p) => p.value);

    const whole = hasIntPart ? Math.floor(val) : 0;
    const rem = hasIntPart ? val - whole : val;
    const { num, den } = approximateFraction(rem, maxDen);

    const prefix = beforeSlash
      .slice(0, beforeSlash.findIndex((p) => p.kind === 'ph'))
      .map((p) => p.value)
      .join('');
    const suffix = afterSlash
      .slice(afterSlash.map((p) => p.kind).lastIndexOf('ph') + 1)
      .map((p) => p.value)
      .join('');

    const sign = prependMinus && (whole !== 0 || num !== 0) ? '-' : '';
    if (hasIntPart && num === 0) {
      return `${sign}${prefix}${whole}${suffix}`;
    }
    const wholeStr = hasIntPart && whole !== 0 ? `${whole} ` : '';
    const numStr = String(num).padStart(numPh.filter((p) => p === '0').length, '0');
    const denStr = String(den).padStart(denPh.filter((p) => p === '0').length, '0');
    return `${sign}${prefix}${wholeStr}${numStr}/${denStr}${suffix}`;
  }

  // Check scientific notation
  const expIdx = pieces.findIndex((p) => p.kind === 'exp');
  if (expIdx >= 0) {
    const mantissaPieces = pieces.slice(0, expIdx);
    const expToken = pieces[expIdx].value; // "E+" or "E-"
    const expTail = pieces.slice(expIdx + 1);

    const firstPh = mantissaPieces.findIndex((p) => p.kind === 'ph');
    const lastPh = mantissaPieces.map((p) => p.kind).lastIndexOf('ph');
    const prefix = mantissaPieces
      .slice(0, firstPh)
      .map((p) => p.value)
      .join('');
    const dotIdx = mantissaPieces.findIndex((p) => p.kind === 'dot');
    const intPh = (dotIdx >= 0 ? mantissaPieces.slice(0, dotIdx) : mantissaPieces)
      .filter((p) => p.kind === 'ph')
      .map((p) => p.value);
    const fracPh =
      dotIdx >= 0
        ? mantissaPieces
            .slice(dotIdx + 1, lastPh + 1)
            .filter((p) => p.kind === 'ph')
            .map((p) => p.value)
        : [];
    const expPh = expTail.filter((p) => p.kind === 'ph').map((p) => p.value);
    const suffix = expTail
      .slice(expTail.map((p) => p.kind).lastIndexOf('ph') + 1)
      .map((p) => p.value)
      .join('');

    let exp = 0;
    let mantissa = val;
    const minIntDigits = Math.max(1, intPh.length);
    if (val !== 0) {
      exp = Math.floor(Math.log10(val));
      const groupShift = minIntDigits > 1 ? Math.floor(exp / minIntDigits) * minIntDigits : exp;
      exp = groupShift;
      mantissa = val / Math.pow(10, exp);
    }

    const fracLen = fracPh.length;
    const rounded = mantissa.toFixed(fracLen);
    const [rawInt, rawFrac = ''] = rounded.split('.');
    const expSign = exp >= 0 ? (expToken.endsWith('+') ? '+' : '') : '-';
    const expDigits = String(Math.abs(exp)).padStart(expPh.length, '0');
    const sign = prependMinus && val !== 0 ? '-' : '';
    const dotStr = dotIdx >= 0 ? '.' : '';
    const intOut = formatPatternDigits(rawInt, intPh, true);
    const fracOut = formatPatternDigits(rawFrac, fracPh, false);
    return `${sign}${prefix}${intOut}${dotStr}${fracOut}${expToken[0]}${expSign}${expDigits}${suffix}`;
  }

  // Standard fixed / decimal / thousands / scaling number format
  const firstPh = pieces.findIndex((p) => p.kind === 'ph');
  const dotIdx = pieces.findIndex((p) => p.kind === 'dot');

  // Determine trailing scaling commas (commas immediately after the last placeholder/dot, before suffix literals)
  let lastNumIdx = pieces.length - 1;
  while (
    lastNumIdx >= 0 &&
    pieces[lastNumIdx].kind !== 'ph' &&
    pieces[lastNumIdx].kind !== 'dot' &&
    pieces[lastNumIdx].kind !== 'comma'
  ) {
    lastNumIdx -= 1;
  }

  let trailingCommas = 0;
  let scan = lastNumIdx;
  while (scan >= 0 && pieces[scan].kind === 'comma') {
    trailingCommas += 1;
    scan -= 1;
  }
  const hasGroupingComma = pieces.slice(Math.max(0, firstPh), scan + 1).some((p) => p.kind === 'comma');
  if (trailingCommas > 0) {
    val /= Math.pow(1000, trailingCommas);
  }

  const intEnd = dotIdx >= 0 ? dotIdx : scan + 1;
  const intPieces = pieces.slice(Math.max(0, firstPh), intEnd);
  const fracPieces = dotIdx >= 0 ? pieces.slice(dotIdx + 1, scan + 1) : [];

  const intPh = intPieces.filter((p) => p.kind === 'ph').map((p) => p.value);
  const fracPh = fracPieces.filter((p) => p.kind === 'ph').map((p) => p.value);

  const prefix = pieces
    .slice(0, firstPh)
    .map((p) => p.value)
    .join('');

  // Keep suffix pieces after the trailing commas
  const suffixPieces = pieces.slice(lastNumIdx + 1);
  const suffix = suffixPieces.map((p) => p.value).join('');

  // Round to fractional precision
  const fracDigits = fracPh.length;
  const roundedStr = val.toFixed(fracDigits);
  const [rawIntPart, rawFracPart = ''] = roundedStr.split('.');
  const isZeroAfterRound = Number(roundedStr) === 0;

  let intDigits = rawIntPart;
  // Suppress leading "0" when the integer pattern has only `#`/`?` and value < 1
  if (intDigits === '0' && !intPh.includes('0')) {
    intDigits = '';
  }

  // Format integer part with placeholders
  let intOut = formatPatternDigits(intDigits, intPh, true);
  if (hasGroupingComma) {
    const trimmedLeadingSpaces = intOut.match(/^(\s*)(.*)$/);
    if (trimmedLeadingSpaces) {
      intOut = trimmedLeadingSpaces[1] + addThousandsCommas(trimmedLeadingSpaces[2]);
    }
  }

  const fracOut = formatPatternDigits(rawFracPart, fracPh, false);
  const showDot = dotIdx >= 0 && (fracPh.length > 0 || rawFracPart.length > 0);
  const sign = prependMinus && !isZeroAfterRound ? '-' : '';

  return `${sign}${prefix}${intOut}${showDot ? '.' : ''}${fracOut}${suffix}`;
}

/**
 * Formats a cell value according to an Excel custom number format string.
 */
export function formatExcelNumber(
  value: SCellValue,
  type: SCellValueType,
  numFmt?: string,
  options?: { date1904?: boolean; numFmtId?: number },
): FormattedCellResult {
  if (type === 'empty' || value === null || value === undefined) {
    return { text: '' };
  }
  if (type === 'boolean') {
    return { text: value ? 'TRUE' : 'FALSE' };
  }
  if (type === 'error') {
    return { text: String(value) };
  }

  const resolvedFmt =
    (numFmt && numFmt.trim()) ||
    (options?.numFmtId !== undefined ? getBuiltinNumFmt(options.numFmtId) : undefined) ||
    'General';

  const date1904 = options?.date1904 ?? false;

  if (type === 'string') {
    const rawSections = splitSections(resolvedFmt);
    if (rawSections.length >= 4) {
      const meta = parseSectionMeta(rawSections[3]);
      return {
        text: stripMetaAndFormatTextSection(rawSections[3], String(value)),
        color: meta.color,
      };
    }
    if (resolvedFmt === '@') {
      return { text: String(value) };
    }
    return { text: String(value) };
  }

  // Numeric value
  const num = typeof value === 'number' ? value : Number(value);
  if (!Number.isFinite(num)) {
    return { text: '#NUM!' };
  }

  if (resolvedFmt.toLowerCase() === 'general' || resolvedFmt === '@') {
    return { text: formatGeneralNumber(num) };
  }

  const sections = splitSections(resolvedFmt).map(parseSectionMeta);
  const hasAnyCondition = sections.some((s) => s.condition !== undefined);

  let chosen: ParsedSection;
  let useAbs = false;
  let prependMinus = false;

  if (hasAnyCondition) {
    const matched = sections.find((s) => s.condition && matchesCondition(num, s.condition));
    if (matched) {
      chosen = matched;
      useAbs = matched.condition?.op === '<' || matched.condition?.op === '<=';
      prependMinus = num < 0 && !useAbs;
    } else {
      const fallback = sections.find((s) => !s.condition) ?? sections[sections.length - 1];
      chosen = fallback;
      prependMinus = num < 0;
    }
  } else if (sections.length === 1) {
    chosen = sections[0];
    if (num < 0) {
      useAbs = true;
      prependMinus = true;
    }
  } else if (sections.length === 2) {
    if (num < 0) {
      chosen = sections[1];
      useAbs = true;
    } else {
      chosen = sections[0];
    }
  } else {
    if (num > 0) {
      chosen = sections[0];
    } else if (num < 0) {
      chosen = sections[1];
      useAbs = true;
    } else {
      chosen = sections[2];
    }
  }

  if (chosen.isDate) {
    return {
      text: formatDateSerial(num, chosen.raw, date1904),
      color: chosen.color,
      isDate: true,
    };
  }

  const numericInput = useAbs ? Math.abs(num) : num;
  return {
    text: formatNumericSection(numericInput, chosen.raw, prependMinus),
    color: chosen.color,
  };
}

/** Formats an `SCell` using its associated style from `styles`. */
export function formatCellValueWithStyle(
  cell: SCell | undefined,
  styles: Record<string, SCellStyle>,
  options?: { date1904?: boolean },
): FormattedCellResult {
  if (!cell) return { text: '' };
  const style = cell.styleId ? styles[cell.styleId] : undefined;
  return formatExcelNumber(cell.value, cell.type, style?.numFmt, {
    date1904: options?.date1904,
    numFmtId: style?.numFmtId,
  });
}
