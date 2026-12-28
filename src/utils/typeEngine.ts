import {
  CellConversionResult,
  ColumnConfig,
  ColumnType,
  DatasetMeta,
  DateOutputFormat,
  DurationOutputFormat,
  ErrorHandlingStrategy,
  FileFormatColumnCheck,
  FileFormatReport,
  TimeRuleContext,
  UniqueWrapupItem,
  WrapupMapping,
} from '../types/schema';

const CURRENCY_PREFIX_RE = /^(?:Rp\.?|IDR|USD|EUR|GBP|SGD|MYR|AUD|CAD|JPY|CNY|INR|CHF|THB|VND|PHP|HKD|KRW|[$€£¥₹₩₱฿])\s*/i;
const CURRENCY_SUFFIX_RE = /\s*(?:IDR|USD|EUR|GBP|SGD|MYR|AUD|CAD|JPY|CNY|INR|CHF|THB|VND|PHP|HKD|KRW|[$€£¥₹₩₱฿])$/i;

const ID_HEADER_HINT_RE = /\b(phone|msisdn|mobile|cell|tel|fax|zip|postal|postcode|nik|ktp|npwp|ssn|ein|iban|bic|swift|sku|upc|ean|barcode|serial|imei|iccid|imsi|card|acct|account|routing|code|id)\b/i;
const DURATION_HEADER_HINT_RE = /\b(duration|dur|talk_?time|elapsed|length|uptime|runtime|call_?len|time_?spent)\b/i;

const TRUTH_VALUES = new Set(['true', '1', 'yes', 'y', 't', 'on']);
const FALSE_VALUES = new Set(['false', '0', 'no', 'n', 'f', 'off']);

const MONTHS: Record<string, number> = {
  jan: 0, january: 0,
  feb: 1, february: 1,
  mar: 2, march: 2,
  apr: 3, april: 3,
  may: 4,
  jun: 5, june: 5,
  jul: 6, july: 6,
  aug: 7, august: 7,
  sep: 8, sept: 8, september: 8,
  oct: 9, october: 9,
  nov: 10, november: 10,
  dec: 11, december: 11,
};

const ISO_DATE_RE =
  /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?$/i;
const DMY_DATE_RE =
  /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?)?$/i;
const NAMED_DMY_RE =
  /^(\d{1,2})[\s\-/]+([A-Za-z]+)[\s\-/,]+(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;
const NAMED_MDY_RE =
  /^([A-Za-z]+)[\s\-]+(\d{1,2}),?\s+(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;
const MONTH_YEAR_ONLY_RE =
  /^(?:([A-Za-z]+)[\s._-]+(\d{2}|\d{4})|(\d{4})[-/](0?[1-9]|1[0-2])|(0?[1-9]|1[0-2])[-/](\d{4}))$/;

function normalizeParsedYear(rawYear: string): number {
  const y = Number(rawYear);
  if (rawYear.length === 2) {
    return y >= 70 ? 1900 + y : 2000 + y;
  }
  return y;
}

export interface FileMonthHint {
  year: number;
  month: number; // 1..12
  key: string; // "YYYY-MM"
}

const FILE_MONTH_YEAR_RE =
  /(?:^|[^a-z])(jan|january|feb|february|mar|march|apr|april|may|jun|june|jul|july|aug|august|sep|sept|september|oct|october|nov|november|dec|december)[\s._-]*(20\d{2}|19\d{2})(?:[^0-9]|$)/i;
const FILE_YEAR_MONTH_NAME_RE =
  /(?:^|[^0-9])(20\d{2}|19\d{2})[\s._-]*(jan|january|feb|february|mar|march|apr|april|may|jun|june|jul|july|aug|august|sep|sept|september|oct|october|nov|november|dec|december)(?:[^a-z]|$)/i;
const FILE_MONTH_YY_RE =
  /(?:^|[^a-z])(jan|january|feb|february|mar|march|apr|april|may|jun|june|jul|july|aug|august|sep|sept|september|oct|october|nov|november|dec|december)[\s._-]*(\d{2})(?:[^0-9]|$)/i;
const FILE_YYYY_MM_RE =
  /(?:^|[^0-9])(20\d{2}|19\d{2})[-_](0?[1-9]|1[0-2])(?:[^0-9]|$)/;
const FILE_MM_YYYY_RE =
  /(?:^|[^0-9])(0?[1-9]|1[0-2])[-_](20\d{2}|19\d{2})(?:[^0-9]|$)/;

export function parseMonthYearFromFileName(fileName?: string | null): FileMonthHint | null {
  if (!fileName) return null;
  const base = fileName.replace(/\.[^/.]+$/, '');

  const m1 = base.match(FILE_MONTH_YEAR_RE);
  if (m1) {
    const mIdx = MONTHS[m1[1].toLowerCase()];
    const year = Number(m1[2]);
    if (mIdx !== undefined && year >= 1900 && year <= 2100) {
      const month = mIdx + 1;
      return { year, month, key: `${year}-${pad2(month)}` };
    }
  }

  const m2 = base.match(FILE_YEAR_MONTH_NAME_RE);
  if (m2) {
    const year = Number(m2[1]);
    const mIdx = MONTHS[m2[2].toLowerCase()];
    if (mIdx !== undefined && year >= 1900 && year <= 2100) {
      const month = mIdx + 1;
      return { year, month, key: `${year}-${pad2(month)}` };
    }
  }

  const m3 = base.match(FILE_MONTH_YY_RE);
  if (m3) {
    const mIdx = MONTHS[m3[1].toLowerCase()];
    const yy = Number(m3[2]);
    if (mIdx !== undefined) {
      const year = yy >= 70 ? 1900 + yy : 2000 + yy;
      const month = mIdx + 1;
      return { year, month, key: `${year}-${pad2(month)}` };
    }
  }

  const m4 = base.match(FILE_YYYY_MM_RE);
  if (m4) {
    const year = Number(m4[1]);
    const month = Number(m4[2]);
    return { year, month, key: `${year}-${pad2(month)}` };
  }

  const m5 = base.match(FILE_MM_YYYY_RE);
  if (m5) {
    const month = Number(m5[1]);
    const year = Number(m5[2]);
    return { year, month, key: `${year}-${pad2(month)}` };
  }

  return null;
}

function parseMonthYearToken(raw: string | undefined | null): string | null {
  if (!raw) return null;
  const s = raw.trim();
  const m = s.match(MONTH_YEAR_ONLY_RE);
  if (!m) return null;
  if (m[1] && m[2]) {
    const mIdx = MONTHS[m[1].toLowerCase()];
    if (mIdx === undefined) return null;
    const y = normalizeParsedYear(m[2]);
    return `${y}-${pad2(mIdx + 1)}`;
  }
  if (m[3] && m[4]) {
    return `${Number(m[3])}-${pad2(Number(m[4]))}`;
  }
  if (m[5] && m[6]) {
    return `${Number(m[6])}-${pad2(Number(m[5]))}`;
  }
  return null;
}

const COLON_DURATION_HMS_RE = /^(-)?(\d+):([0-5]?\d):([0-5]?\d(?:\.\d+)?)$/;
const COLON_DURATION_MS_RE = /^(-)?(\d+):([0-5]?\d(?:\.\d+)?)$/;
const HUMAN_DURATION_TOKEN_RE = /(\d+(?:\.\d+)?)\s*(d|day|days|h|hr|hrs|hour|hours|m|min|mins|minute|minutes|s|sec|secs|second|seconds)\b/gi;
const STRICT_HUMAN_DURATION_RE = /^(-)?\s*(?:\d+(?:\.\d+)?\s*(?:d|days?|h|hrs?|hours?|m|mins?|minutes?|s|secs?|seconds?)\s*)+$/i;

export function normalizeHeaderKey(name: string): string {
  return name.toLowerCase().replace(/[^a-z0-9]/g, '');
}

/**
 * Validates that an MSISDN starts with 13, 14, 15, 16, 17, 18, or 19,
 * contains digits only (after trimming whitespace and optional ".0"),
 * and has length >= 10.
 */
export function isValidMsisdn(raw: string | undefined | null): boolean {
  if (raw === undefined || raw === null) return false;
  let start = 0;
  let end = raw.length;
  while (start < end && raw.charCodeAt(start) <= 32) start++;
  while (end > start && raw.charCodeAt(end - 1) <= 32) end--;
  let dotCheck = end - 1;
  while (dotCheck > start && raw.charCodeAt(dotCheck) === 48) dotCheck--;
  if (dotCheck > start && dotCheck < end - 1 && raw.charCodeAt(dotCheck) === 46) {
    end = dotCheck;
  }
  const len = end - start;
  if (len < 10) return false;
  if (raw.charCodeAt(start) !== 49) return false; // '1'
  const d2 = raw.charCodeAt(start + 1);
  if (d2 < 51 || d2 > 57) return false; // '3'..'9'
  for (let i = start + 2; i < end; i++) {
    const ch = raw.charCodeAt(i);
    if (ch < 48 || ch > 57) return false;
  }
  return true;
}

export function findMsisdnColIndex(headers: string[]): number {
  for (let i = 0; i < headers.length; i++) {
    if (normalizeHeaderKey(headers[i]) === 'msisdn') return i;
  }
  return -1;
}

/**
 * Maps an hour (0..23) to Time_Period labels:
 *   0–4   -> Midnight (12AM-4AM)
 *   5–8   -> Early Morning (5AM-8AM)
 *   9–11  -> Morning (9AM-11AM)
 *   12–14 -> Noon (12PM-2PM)
 *   15–17 -> Afternoon (3PM-5PM)
 *   18–20 -> Evening (6PM-8PM)
 *   21–23 -> Night (9PM-11PM)
 *   other -> "-"
 */
export function hourToTimePeriod(hour: number | null): string {
  if (hour === null || !Number.isInteger(hour)) return '-';
  if (hour >= 0 && hour <= 4) return 'Midnight (12AM-4AM)';
  if (hour >= 5 && hour <= 8) return 'Early Morning (5AM-8AM)';
  if (hour >= 9 && hour <= 11) return 'Morning (9AM-11AM)';
  if (hour >= 12 && hour <= 14) return 'Noon (12PM-2PM)';
  if (hour >= 15 && hour <= 17) return 'Afternoon (3PM-5PM)';
  if (hour >= 18 && hour <= 20) return 'Evening (6PM-8PM)';
  if (hour >= 21 && hour <= 23) return 'Night (9PM-11PM)';
  return '-';
}

/**
 * Maps Talktime_In_Sec (> 0) to duration bucket labels:
 *   1..30      -> "30S"
 *   31..45     -> "30+ S"
 *   46..80     -> "45+ S"
 *   > 80       -> "80+ S"
 *   <= 0/null  -> "-"
 */
export function computeTalktimeMapping(talktimeSec: number | null): string {
  if (talktimeSec === null || !Number.isFinite(talktimeSec) || talktimeSec <= 0) {
    return '-';
  }
  if (talktimeSec <= 30) return '30S';
  if (talktimeSec <= 45) return '30+ S';
  if (talktimeSec <= 80) return '45+ S';
  return '80+ S';
}

interface ColumnPreset {
  type: ColumnType;
  dateFormat?: DateOutputFormat;
  durationFormat?: DurationOutputFormat;
}

/**
 * Exact auto-mapping presets keyed by lowercased alphanumeric header name.
 */
const EXACT_COLUMN_PRESETS: Record<string, ColumnPreset> = {
  universaldatetime: { type: 'date', dateFormat: 'YYYY-MM-DD HH:mm:ss' },
  hour: { type: 'integer' },
  date: { type: 'date', dateFormat: 'YYYY-MM-DD' },
  msisdn: { type: 'integer' },
  status: { type: 'string' },
  campaignid: { type: 'string' },
  agentid: { type: 'integer' },
  agentname: { type: 'string' },
  talktimeinsec: { type: 'integer' },
  wrapupdescription: { type: 'string' },
  talktimemapping: { type: 'talktime_mapping' },
  timeperiod: { type: 'time_period' },
  talktimehis: { type: 'duration', durationFormat: 'HH:mm:ss' },
  leadstatus: { type: 'string' },
  final: { type: 'string' },
};

export function isBlank(raw: string | undefined | null): boolean {
  if (raw === undefined || raw === null) return true;
  if (raw.length === 0) return true;
  return raw.trim().length === 0;
}

export function hasSignificantLeadingZero(s: string): boolean {
  return /^[+-]?0\d+$/.test(s);
}

function looksLikePhoneOrLongId(s: string): boolean {
  if (s.length < 2) return false;
  const first = s.charCodeAt(0);
  if (first === 43 /* + */ && /^\+[\d\s\-()]{6,}$/.test(s)) return true;
  if (first === 48 /* 0 */ && /^0\d+$/.test(s)) return true;
  if (s.length >= 15 && /^\d+$/.test(s)) return true;
  return false;
}

function parseLocalizedNumber(input: string): { valid: boolean; value: number; isIntegerToken: boolean } {
  let s = input.trim();
  if (!s) return { valid: false, value: NaN, isIntegerToken: false };

  // Ultra-fast integer scan (no regex/replace allocation)
  const firstCode = s.charCodeAt(0);
  const startDigit = firstCode === 43 || firstCode === 45 ? 1 : 0;
  if (s.length > startDigit && s.length - startDigit <= 15) {
    let allDigits = true;
    for (let i = startDigit; i < s.length; i++) {
      const c = s.charCodeAt(i);
      if (c < 48 || c > 57) {
        allDigits = false;
        break;
      }
    }
    if (allDigits) {
      const num = Number(s);
      if (Number.isFinite(num)) {
        return { valid: true, value: num, isIntegerToken: true };
      }
    }
  }

  if (/^[+-]?\d+$/.test(s)) {
    const num = Number(s);
    if (Number.isFinite(num)) {
      return { valid: true, value: num, isIntegerToken: true };
    }
  }
  if (/^[+-]?\d+\.\d+$/.test(s)) {
    const num = Number(s);
    if (Number.isFinite(num)) {
      return { valid: true, value: num, isIntegerToken: Number.isInteger(num) };
    }
  }

  s = s.replace(/\u00a0/g, '').replace(/\s+/g, '').replace(/_/g, '');
  if (!s) return { valid: false, value: NaN, isIntegerToken: false };

  let negative = false;
  if (s.charCodeAt(0) === 40 && s.charCodeAt(s.length - 1) === 41) {
    negative = true;
    s = s.slice(1, -1).trim();
  }

  if (s.startsWith('-')) {
    negative = !negative;
    s = s.slice(1);
  } else if (s.startsWith('+')) {
    s = s.slice(1);
  }

  if (!s || !/^\d[\d.,]*$/.test(s)) {
    return { valid: false, value: NaN, isIntegerToken: false };
  }

  const lastComma = s.lastIndexOf(',');
  const lastDot = s.lastIndexOf('.');
  let normalized = s;
  let isIntegerToken = true;

  if (lastComma !== -1 && lastDot !== -1) {
    normalized = lastComma > lastDot ? s.replace(/\./g, '').replace(',', '.') : s.replace(/,/g, '');
    isIntegerToken = false;
  } else if (lastComma !== -1) {
    const firstComma = s.indexOf(',');
    if (firstComma !== lastComma) {
      if (/^\d{1,3}(,\d{3})+$/.test(s)) {
        normalized = s.replace(/,/g, '');
        isIntegerToken = true;
      } else {
        return { valid: false, value: NaN, isIntegerToken: false };
      }
    } else {
      const intLen = lastComma;
      const fracLen = s.length - lastComma - 1;
      if (fracLen === 3 && intLen >= 1 && intLen <= 3 && s[0] !== '0') {
        normalized = s.slice(0, lastComma) + s.slice(lastComma + 1);
        isIntegerToken = true;
      } else {
        normalized = s.slice(0, lastComma) + '.' + s.slice(lastComma + 1);
        isIntegerToken = false;
      }
    }
  } else if (lastDot !== -1) {
    const firstDot = s.indexOf('.');
    if (firstDot !== lastDot) {
      if (/^\d{1,3}(\.\d{3})+$/.test(s)) {
        normalized = s.replace(/\./g, '');
        isIntegerToken = true;
      } else {
        return { valid: false, value: NaN, isIntegerToken: false };
      }
    } else {
      isIntegerToken = lastDot === s.length - 1;
    }
  }

  const num = Number(normalized);
  if (!Number.isFinite(num)) {
    return { valid: false, value: NaN, isIntegerToken: false };
  }

  return { valid: true, value: negative ? -num : num, isIntegerToken };
}

function stripCurrency(input: string): { cleaned: string; symbol?: string; hadCurrency: boolean } {
  let s = input.trim();
  let hadNegativeParens = false;

  if (s.charCodeAt(0) === 40 && s.charCodeAt(s.length - 1) === 41) {
    hadNegativeParens = true;
    s = s.slice(1, -1).trim();
  }

  let leadingSign = '';
  if (s.startsWith('-') || s.startsWith('+')) {
    leadingSign = s[0];
    s = s.slice(1).trim();
  }

  let symbol: string | undefined;
  let hadCurrency = false;

  const prefixMatch = s.match(CURRENCY_PREFIX_RE);
  if (prefixMatch) {
    symbol = prefixMatch[0].trim();
    s = s.slice(prefixMatch[0].length).trim();
    hadCurrency = true;
  }

  const suffixMatch = s.match(CURRENCY_SUFFIX_RE);
  if (suffixMatch) {
    if (!symbol) symbol = suffixMatch[0].trim();
    s = s.slice(0, -suffixMatch[0].length).trim();
    hadCurrency = true;
  }

  if (leadingSign) s = `${leadingSign}${s}`;
  if (hadNegativeParens) s = `(${s})`;

  return { cleaned: s, symbol, hadCurrency };
}

function parseDurationSeconds(raw: string, allowRawNumeric: boolean): number | null {
  const s = raw.trim();
  if (!s) return null;

  const hms = s.match(COLON_DURATION_HMS_RE);
  if (hms) {
    const sign = hms[1] ? -1 : 1;
    return sign * (Number(hms[2]) * 3600 + Number(hms[3]) * 60 + Number(hms[4]));
  }

  const ms = s.match(COLON_DURATION_MS_RE);
  if (ms) {
    const sign = ms[1] ? -1 : 1;
    return sign * (Number(ms[2]) * 60 + Number(ms[3]));
  }

  if (STRICT_HUMAN_DURATION_RE.test(s)) {
    const sign = s.startsWith('-') ? -1 : 1;
    let total = 0;
    let matched = false;
    HUMAN_DURATION_TOKEN_RE.lastIndex = 0;
    let match: RegExpExecArray | null;
    while ((match = HUMAN_DURATION_TOKEN_RE.exec(s)) !== null) {
      matched = true;
      const val = Number(match[1]);
      const unit = match[2].toLowerCase();
      if (unit.startsWith('d')) total += val * 86400;
      else if (unit.startsWith('h')) total += val * 3600;
      else if (unit.startsWith('m')) total += val * 60;
      else total += val;
    }
    return matched ? sign * total : null;
  }

  if (allowRawNumeric) {
    const parsed = parseLocalizedNumber(s);
    if (parsed.valid) return parsed.value;
  }

  return null;
}

function pad2(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

function formatDurationValue(
  totalSeconds: number,
  format: DurationOutputFormat
): { display: string; exportValue: string | number; isNumeric: boolean } {
  const sign = totalSeconds < 0 ? '-' : '';
  const abs = Math.abs(totalSeconds);

  switch (format) {
    case 'seconds': {
      const rounded = Number.isInteger(totalSeconds)
        ? totalSeconds
        : Number(totalSeconds.toFixed(2));
      return { display: String(rounded), exportValue: rounded, isNumeric: true };
    }
    case 'minutes': {
      const mins = Number((totalSeconds / 60).toFixed(2));
      return { display: mins.toFixed(2), exportValue: mins, isNumeric: true };
    }
    case 'hours': {
      const hrs = Number((totalSeconds / 3600).toFixed(2));
      return { display: hrs.toFixed(2), exportValue: hrs, isNumeric: true };
    }
    case 'HH:mm': {
      const totalMins = Math.floor(abs / 60);
      const out = `${sign}${pad2(Math.floor(totalMins / 60))}:${pad2(totalMins % 60)}`;
      return { display: out, exportValue: out, isNumeric: false };
    }
    case 'mm:ss': {
      const rounded = Math.round(abs);
      const out = `${sign}${pad2(Math.floor(rounded / 60))}:${pad2(rounded % 60)}`;
      return { display: out, exportValue: out, isNumeric: false };
    }
    case 'human': {
      const rounded = Math.round(abs);
      const h = Math.floor(rounded / 3600);
      const m = Math.floor((rounded % 3600) / 60);
      const sec = rounded % 60;
      const parts: string[] = [];
      if (h > 0) parts.push(`${h}h`);
      if (m > 0 || h > 0) parts.push(`${m}m`);
      parts.push(`${sec}s`);
      const out = `${sign}${parts.join(' ')}`;
      return { display: out, exportValue: out, isNumeric: false };
    }
    case 'HH:mm:ss':
    default: {
      const rounded = Math.round(abs);
      const h = Math.floor(rounded / 3600);
      const m = Math.floor((rounded % 3600) / 60);
      const sec = rounded % 60;
      const out = `${sign}${pad2(h)}:${pad2(m)}:${pad2(sec)}`;
      return { display: out, exportValue: out, isNumeric: false };
    }
  }
}

const DAYS_IN_MONTH = [0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

function isValidCalendarDate(year: number, month: number, day: number): boolean {
  if (year < 1900 || year > 2200 || month < 1 || month > 12 || day < 1) {
    return false;
  }
  let maxDay = DAYS_IN_MONTH[month];
  if (month === 2 && year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0)) {
    maxDay = 29;
  }
  return day <= maxDay;
}

interface ParsedDateParts {
  year: number;
  month: number;
  day: number;
  hour: number;
  minute: number;
  second: number;
  hasTime: boolean;
}

function twoDigitsAt(s: string, i: number): number {
  const a = s.charCodeAt(i) - 48;
  const b = s.charCodeAt(i + 1) - 48;
  if (a < 0 || a > 9 || b < 0 || b > 9) return -1;
  return a * 10 + b;
}

function fourDigitsAt(s: string, i: number): number {
  const a = s.charCodeAt(i) - 48;
  const b = s.charCodeAt(i + 1) - 48;
  const c = s.charCodeAt(i + 2) - 48;
  const d = s.charCodeAt(i + 3) - 48;
  if (a < 0 || a > 9 || b < 0 || b > 9 || c < 0 || c > 9 || d < 0 || d > 9) return -1;
  return a * 1000 + b * 100 + c * 10 + d;
}

/**
 * Zero-allocation fast parser for common YYYY-MM-DD[ HH:mm:ss] and DD/MM/YYYY[ HH:mm:ss] strings.
 */
function parseDatePartsFast(s: string, orderHint: 'DMY' | 'MDY'): ParsedDateParts | null {
  const len = s.length;
  if (len < 10) return null;

  // Fast ISO: YYYY-MM-DD or YYYY/MM/DD [HH:mm[:ss]]
  const sep4 = s.charCodeAt(4);
  if ((sep4 === 45 || sep4 === 47) && (s.charCodeAt(7) === 45 || s.charCodeAt(7) === 47)) {
    if (len === 10 || ((s.charCodeAt(10) === 32 || s.charCodeAt(10) === 84) && (len === 19 || len === 16))) {
      const year = fourDigitsAt(s, 0);
      const month = twoDigitsAt(s, 5);
      const day = twoDigitsAt(s, 8);
      if (year >= 1900 && isValidCalendarDate(year, month, day)) {
        if (len === 10) {
          return { year, month, day, hour: 0, minute: 0, second: 0, hasTime: false };
        }
        if (s.charCodeAt(13) === 58 && (len === 16 || s.charCodeAt(16) === 58)) {
          const hour = twoDigitsAt(s, 11);
          const minute = twoDigitsAt(s, 14);
          const second = len === 19 ? twoDigitsAt(s, 17) : 0;
          if (hour >= 0 && hour < 24 && minute >= 0 && minute < 60 && second >= 0 && second < 60) {
            return { year, month, day, hour, minute, second, hasTime: true };
          }
        }
      }
    }
  }

  // Fast DMY / MDY with 4-digit year: DD/MM/YYYY or DD-MM-YYYY [HH:mm[:ss]]
  const sep2 = s.charCodeAt(2);
  if ((sep2 === 47 || sep2 === 45 || sep2 === 46) && s.charCodeAt(5) === sep2) {
    if (len === 10 || (s.charCodeAt(10) === 32 && (len === 19 || len === 16))) {
      const a = twoDigitsAt(s, 0);
      const b = twoDigitsAt(s, 3);
      const year = fourDigitsAt(s, 6);
      if (a >= 1 && b >= 1 && year >= 1900) {
        let day = a;
        let month = b;
        if (a > 12 && b <= 12) {
          day = a;
          month = b;
        } else if (b > 12 && a <= 12) {
          month = a;
          day = b;
        } else if (orderHint === 'MDY') {
          month = a;
          day = b;
        }
        if (isValidCalendarDate(year, month, day)) {
          if (len === 10) {
            return { year, month, day, hour: 0, minute: 0, second: 0, hasTime: false };
          }
          if (s.charCodeAt(13) === 58 && (len === 16 || s.charCodeAt(16) === 58)) {
            const hour = twoDigitsAt(s, 11);
            const minute = twoDigitsAt(s, 14);
            const second = len === 19 ? twoDigitsAt(s, 17) : 0;
            if (hour >= 0 && hour < 24 && minute >= 0 && minute < 60 && second >= 0 && second < 60) {
              return { year, month, day, hour, minute, second, hasTime: true };
            }
          }
        }
      }
    }
  }

  return null;
}

function parseDateParts(raw: string, orderHint: 'DMY' | 'MDY' = 'DMY'): ParsedDateParts | null {
  const s = raw.trim();
  if (!s || s.length < 6) return null;

  const fast = parseDatePartsFast(s, orderHint);
  if (fast) return fast;

  const isoMatch = s.match(ISO_DATE_RE);
  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);
    const hour = isoMatch[4] !== undefined ? Number(isoMatch[4]) : 0;
    const minute = isoMatch[5] !== undefined ? Number(isoMatch[5]) : 0;
    const second = isoMatch[6] !== undefined ? Number(isoMatch[6]) : 0;
    if (isValidCalendarDate(year, month, day) && hour < 24 && minute < 60 && second < 60) {
      return { year, month, day, hour, minute, second, hasTime: isoMatch[4] !== undefined };
    }
    return null;
  }

  const dmyMatch = s.match(DMY_DATE_RE);
  if (dmyMatch) {
    const a = Number(dmyMatch[1]);
    const b = Number(dmyMatch[2]);
    const year = normalizeParsedYear(dmyMatch[3]);
    let hour = dmyMatch[4] !== undefined ? Number(dmyMatch[4]) : 0;
    const minute = dmyMatch[5] !== undefined ? Number(dmyMatch[5]) : 0;
    const second = dmyMatch[6] !== undefined ? Number(dmyMatch[6]) : 0;
    const ampm = dmyMatch[7]?.toUpperCase();
    if (ampm === 'PM' && hour < 12) hour += 12;
    if (ampm === 'AM' && hour === 12) hour = 0;

    let day = a;
    let month = b;
    if (a > 12 && b <= 12) {
      day = a;
      month = b;
    } else if (b > 12 && a <= 12) {
      month = a;
      day = b;
    } else if (orderHint === 'MDY') {
      month = a;
      day = b;
    }

    if (isValidCalendarDate(year, month, day) && hour < 24 && minute < 60 && second < 60) {
      return { year, month, day, hour, minute, second, hasTime: dmyMatch[4] !== undefined };
    }
    return null;
  }

  const namedDmy = s.match(NAMED_DMY_RE);
  if (namedDmy) {
    const day = Number(namedDmy[1]);
    const monthIdx = MONTHS[namedDmy[2].toLowerCase()];
    const year = normalizeParsedYear(namedDmy[3]);
    const hour = namedDmy[4] !== undefined ? Number(namedDmy[4]) : 0;
    const minute = namedDmy[5] !== undefined ? Number(namedDmy[5]) : 0;
    const second = namedDmy[6] !== undefined ? Number(namedDmy[6]) : 0;
    if (monthIdx !== undefined && isValidCalendarDate(year, monthIdx + 1, day)) {
      return { year, month: monthIdx + 1, day, hour, minute, second, hasTime: namedDmy[4] !== undefined };
    }
    return null;
  }

  const namedMdy = s.match(NAMED_MDY_RE);
  if (namedMdy) {
    const monthIdx = MONTHS[namedMdy[1].toLowerCase()];
    const day = Number(namedMdy[2]);
    const year = normalizeParsedYear(namedMdy[3]);
    const hour = namedMdy[4] !== undefined ? Number(namedMdy[4]) : 0;
    const minute = namedMdy[5] !== undefined ? Number(namedMdy[5]) : 0;
    const second = namedMdy[6] !== undefined ? Number(namedMdy[6]) : 0;
    if (monthIdx !== undefined && isValidCalendarDate(year, monthIdx + 1, day)) {
      return { year, month: monthIdx + 1, day, hour, minute, second, hasTime: namedMdy[4] !== undefined };
    }
    return null;
  }

  return null;
}

const DATE_PARSE_CACHE = new Map<string, ParsedDateParts | null>();
const MAX_DATE_PARSE_CACHE = 4096;

/**
 * Parses a date string or Excel serial, resolving ambiguous DD/MM vs MM/DD dates
 * in favor of `expectedMonthKey` (e.g. "2023-12") when only one interpretation matches it.
 */
function parseDatePartsSmart(
  raw: string | undefined | null,
  orderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): ParsedDateParts | null {
  if (isBlank(raw)) return null;
  const trimmed = raw!.trim();

  // Zero-cache fast path for standard YYYY-MM-DD / DD/MM/YYYY strings (avoids Map & template key churn on 10M+ timestamps)
  const fast = parseDatePartsFast(trimmed, orderHint);
  if (fast) {
    if (expectedMonthKey) {
      const sep2 = trimmed.charCodeAt(2);
      if (sep2 === 47 || sep2 === 45 || sep2 === 46) {
        const expY = fourDigitsAt(expectedMonthKey, 0);
        const expM = twoDigitsAt(expectedMonthKey, 5);
        if (fast.year !== expY || fast.month !== expM) {
          const alt = parseDatePartsFast(trimmed, orderHint === 'DMY' ? 'MDY' : 'DMY');
          if (alt && alt.year === expY && alt.month === expM) {
            return alt;
          }
        }
      }
    }
    return fast;
  }

  const cacheKey = `${orderHint}|${expectedMonthKey ?? ''}|${trimmed}`;
  const cached = DATE_PARSE_CACHE.get(cacheKey);
  if (cached !== undefined) {
    return cached;
  }

  let result: ParsedDateParts | null =
    parseDateParts(trimmed, orderHint) ?? parseExcelSerialToDateParts(trimmed);

  if (result && expectedMonthKey) {
    const primaryKey = `${result.year}-${pad2(result.month)}`;
    if (primaryKey !== expectedMonthKey) {
      const m = trimmed.match(DMY_DATE_RE);
      if (m) {
        const a = Number(m[1]);
        const b = Number(m[2]);
        if (a <= 12 && b <= 12 && a !== b) {
          const altOrder: 'DMY' | 'MDY' = orderHint === 'DMY' ? 'MDY' : 'DMY';
          const alt = parseDateParts(trimmed, altOrder);
          if (alt && `${alt.year}-${pad2(alt.month)}` === expectedMonthKey) {
            result = alt;
          }
        }
      }
    }
  }

  if (DATE_PARSE_CACHE.size >= MAX_DATE_PARSE_CACHE) {
    DATE_PARSE_CACHE.clear();
  }
  DATE_PARSE_CACHE.set(cacheKey, result);
  return result;
}

function parseExcelSerialToDateParts(raw: string): ParsedDateParts | null {
  const s = raw.trim();
  if (!/^\d{4,5}(\.\d+)?$/.test(s)) return null;
  const serial = Number(s);
  if (!Number.isFinite(serial) || serial < 20000 || serial > 80000) return null;
  const utcDays = Math.floor(serial - 25569);
  const fractionalDay = serial - Math.floor(serial);
  const totalSeconds = Math.round(fractionalDay * 86400);
  const d = new Date(utcDays * 86400 * 1000);
  return {
    year: d.getUTCFullYear(),
    month: d.getUTCMonth() + 1,
    day: d.getUTCDate(),
    hour: Math.floor(totalSeconds / 3600) % 24,
    minute: Math.floor((totalSeconds % 3600) / 60),
    second: totalSeconds % 60,
    hasTime: fractionalDay > 0,
  };
}

function formatDateParts(
  parts: ParsedDateParts,
  format: DateOutputFormat,
  customPattern: string
): string {
  const yyyy = String(parts.year);
  const mm = pad2(parts.month);
  const dd = pad2(parts.day);

  if (format === 'YYYY-MM-DD') return `${yyyy}-${mm}-${dd}`;
  if (format === 'DD/MM/YYYY') return `${dd}/${mm}/${yyyy}`;
  if (format === 'MM/DD/YYYY') return `${mm}/${dd}/${yyyy}`;
  if (format === 'DD-MM-YYYY') return `${dd}-${mm}-${yyyy}`;

  const HH = pad2(parts.hour);
  const min = pad2(parts.minute);
  const ss = pad2(parts.second);

  if (format === 'YYYY-MM-DD HH:mm:ss') return `${yyyy}-${mm}-${dd} ${HH}:${min}:${ss}`;
  if (format === 'ISO') return `${yyyy}-${mm}-${dd}T${HH}:${min}:${ss}Z`;

  const pattern = customPattern.trim() || 'YYYY-MM-DD';
  return pattern
    .replace(/YYYY/g, yyyy)
    .replace(/YY/g, yyyy.slice(-2))
    .replace(/MM/g, mm)
    .replace(/DD/g, dd)
    .replace(/HH/g, HH)
    .replace(/mm/g, min)
    .replace(/ss/g, ss);
}

/**
 * Extracts canonical date string (YYYY-MM-DD) from a date/datetime string or Excel serial number.
 */
export function extractDateOnly(
  raw: string | undefined | null,
  orderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): string | null {
  const parts = parseDatePartsSmart(raw, orderHint, expectedMonthKey);
  if (!parts) return null;
  return `${parts.year}-${pad2(parts.month)}-${pad2(parts.day)}`;
}

/**
 * Extracts hour (0–23) from a datetime64/date string or Excel serial number.
 */
export function extractHourFromDateTime(
  raw: string | undefined | null,
  orderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): number | null {
  if (raw) {
    const s = raw.trim();
    const len = s.length;
    // Ultra-fast path for YYYY-MM-DD HH:mm[:ss] or DD/MM/YYYY HH:mm[:ss] without allocating ParsedDateParts
    if ((len === 19 || len === 16) && (s.charCodeAt(10) === 32 || s.charCodeAt(10) === 84) && s.charCodeAt(13) === 58) {
      const h = twoDigitsAt(s, 11);
      if (h >= 0 && h < 24) return h;
    }
  }
  const parts = parseDatePartsSmart(raw, orderHint, expectedMonthKey);
  if (!parts) return null;
  return parts.hour;
}

/**
 * Extracts integer hour (0–23) from an Hour column value.
 */
export function parseHourValue(raw: string | undefined | null): number | null {
  if (isBlank(raw)) return null;
  const parsed = parseLocalizedNumber(raw!.trim());
  if (!parsed.valid || !parsed.isIntegerToken || !Number.isInteger(parsed.value)) return null;
  const h = Math.trunc(parsed.value);
  return h >= 0 && h <= 23 ? h : null;
}

/**
 * Extracts integer hour (0–23) from any selected Hour source cell:
 * plain integer (0..23), standalone time (HH:mm[:ss] AM/PM), Excel time fraction,
 * or full date/datetime string.
 */
export function extractHourSmart(
  raw: string | undefined | null,
  orderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): number | null {
  if (isBlank(raw)) return null;
  const trimmed = raw!.trim();

  const directHour = parseHourValue(trimmed);
  if (directHour !== null) return directHour;

  const timeMatch = trimmed.match(/^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?\s*(AM|PM)?$/i);
  if (timeMatch) {
    let h = Number(timeMatch[1]);
    const m = Number(timeMatch[2]);
    const sec = timeMatch[3] ? Number(timeMatch[3]) : 0;
    const ampm = timeMatch[4]?.toUpperCase();
    if (m >= 0 && m <= 59 && sec >= 0 && sec <= 59) {
      if (ampm) {
        if (h >= 1 && h <= 12) {
          if (ampm === 'AM' && h === 12) h = 0;
          else if (ampm === 'PM' && h < 12) h += 12;
          return h;
        }
      } else if (h >= 0 && h <= 23) {
        return h;
      }
    }
  }

  if (/^0?\.\d+$/.test(trimmed)) {
    const frac = Number(trimmed);
    if (Number.isFinite(frac) && frac >= 0 && frac < 1) {
      const totalSec = Math.round(frac * 86400);
      return Math.floor(totalSec / 3600) % 24;
    }
  }

  return extractHourFromDateTime(trimmed, orderHint, expectedMonthKey);
}

/**
 * Infers the dominant YYYY-MM from a sample array of Universal_Date_time strings.
 */
export function inferDominantMonthKey(
  values: string[],
  orderHint: 'DMY' | 'MDY' = 'DMY'
): string | null {
  const counts = new Map<string, number>();
  let total = 0;
  for (let i = 0; i < values.length && total < 200; i++) {
    const parts = parseDatePartsSmart(values[i], orderHint);
    if (!parts) continue;
    const key = `${parts.year}-${pad2(parts.month)}`;
    counts.set(key, (counts.get(key) ?? 0) + 1);
    total++;
  }
  if (total === 0) return null;
  let bestKey: string | null = null;
  let bestCount = 0;
  counts.forEach((cnt, k) => {
    if (cnt > bestCount) {
      bestCount = cnt;
      bestKey = k;
    }
  });
  return bestKey && bestCount / total >= 0.45 ? bestKey : null;
}

/**
 * Discovers Universal_Date_time, Date, Hour, Talktime_In_Sec, Status, Wrap-up Description, and Time_Period columns.
 */
export function buildTimeRuleContext(
  columns: ColumnConfig[],
  overrideExpectedMonthKey?: string | null
): TimeRuleContext | null {
  let dtCol: ColumnConfig | null = null;
  let dateCol: ColumnConfig | null = null;
  let hourCol: ColumnConfig | null = null;
  let talktimeCol: ColumnConfig | null = null;
  let statusCol: ColumnConfig | null = null;
  let wrapupCol: ColumnConfig | null = null;
  let periodCol: ColumnConfig | null = null;
  let expectedMonthKey: string | null = overrideExpectedMonthKey ?? null;

  for (const col of columns) {
    if (!expectedMonthKey && col.expectedMonthKey) {
      expectedMonthKey = col.expectedMonthKey;
    }
    if (col.isComputed && col.type === 'time_period') {
      periodCol = col;
      continue;
    }
    const key = normalizeHeaderKey(col.name);
    if (col.index < 0) {
      if (!periodCol && (key === 'timeperiod' || col.type === 'time_period')) {
        periodCol = col;
      }
      continue;
    }
    if (
      !dtCol &&
      (key === 'universaldatetime' ||
        key === 'universaldate' ||
        (key.includes('universal') && (key.includes('date') || key.includes('time'))))
    ) {
      dtCol = col;
    } else if (!dateCol && (key === 'date' || key === 'calldate' || key === 'recorddate')) {
      dateCol = col;
    } else if (!hourCol && (key === 'hour' || key === 'hr' || key === 'callhour')) {
      hourCol = col;
    } else if (!talktimeCol && (key === 'talktimeinsec' || key === 'talktimesec' || key === 'talktime')) {
      talktimeCol = col;
    } else if (!statusCol && key === 'status') {
      statusCol = col;
    } else if (!wrapupCol && (key === 'wrapupdescription' || key === 'wrapupdesc' || key === 'wrapup')) {
      wrapupCol = col;
    } else if (!periodCol && (key === 'timeperiod' || col.type === 'time_period')) {
      periodCol = col;
    }
  }

  if (!dtCol && !dateCol && !hourCol && !talktimeCol && !statusCol && !wrapupCol && !periodCol) {
    return null;
  }
  return {
    dtColIndex: dtCol && dtCol.index >= 0 ? dtCol.index : null,
    dtDateOrderHint: dtCol?.dateOrderHint || 'DMY',
    dateColIndex: dateCol && dateCol.index >= 0 ? dateCol.index : null,
    dateDateOrderHint: dateCol?.dateOrderHint || 'DMY',
    hourColIndex: hourCol && hourCol.index >= 0 ? hourCol.index : null,
    talktimeColIndex: talktimeCol && talktimeCol.index >= 0 ? talktimeCol.index : null,
    statusColIndex: statusCol && statusCol.index >= 0 ? statusCol.index : null,
    wrapupColIndex: wrapupCol && wrapupCol.index >= 0 ? wrapupCol.index : null,
    timePeriodColId: periodCol ? periodCol.id : null,
    expectedMonthKey,
  };
}

export function isNullLikeValue(raw: string | undefined | null): boolean {
  if (raw === undefined || raw === null) return true;
  const trimmed = raw.trim();
  if (trimmed === '' || trimmed === '-') return true;
  const lower = trimmed.toLowerCase();
  return (
    lower === 'null' ||
    lower === 'none' ||
    lower === 'nan' ||
    lower === 'n/a' ||
    lower === 'na'
  );
}

export function isNullLikeWrapup(raw: string | undefined | null): boolean {
  if (raw === undefined || raw === null) return true;
  const trimmed = raw.trim();
  if (trimmed === '') return true;
  const lower = trimmed.toLowerCase();
  return lower === 'null' || lower === 'none' || lower === 'nan';
}

function toTitleCaseClean(input: string): string {
  return input
    .trim()
    .replace(/\s+/g, ' ')
    .split(' ')
    .map((word) => {
      if (!word) return word;
      if (word.includes('-')) {
        return word
          .split('-')
          .map((part) => (part ? part[0].toUpperCase() + part.slice(1).toLowerCase() : part))
          .join('-');
      }
      return word[0].toUpperCase() + word.slice(1).toLowerCase();
    })
    .join(' ');
}

/**
 * Automatically builds a Wrap-up Description standardization mapping from unique values.
 * Groups case/spacing/hyphen variants together and picks the cleanest canonical label.
 */
export function buildAutoWrapupMapping(items: UniqueWrapupItem[]): WrapupMapping {
  const groups = new Map<string, UniqueWrapupItem[]>();

  for (const item of items) {
    if (!item.value || item.value === 'Wrap-up Missing') continue;
    const key = item.value
      .trim()
      .replace(/[\s_-]+/g, ' ')
      .toLowerCase();
    if (!key) continue;
    const list = groups.get(key);
    if (list) list.push(item);
    else groups.set(key, [item]);
  }

  const nextMap: WrapupMapping = {};
  groups.forEach((variants) => {
    // Pick best representative label: prefer mixed/Title Case without extra spaces, then highest count
    let best = variants[0];
    let bestScore = -1;
    for (const v of variants) {
      const clean = v.value.trim().replace(/\s+/g, ' ');
      const hasUpper = /[A-Z]/.test(clean);
      const hasLower = /[a-z]/.test(clean);
      const isMixedCase = hasUpper && hasLower;
      const hasCleanSpacing = v.value === clean;
      const score =
        (isMixedCase ? 1_000_000 : 0) +
        (hasCleanSpacing ? 100_000 : 0) +
        v.count;
      if (score > bestScore) {
        bestScore = score;
        best = v;
      }
    }

    const cleanBest = best.value.trim().replace(/\s+/g, ' ');
    const isAllUpperOrLower =
      cleanBest === cleanBest.toUpperCase() || cleanBest === cleanBest.toLowerCase();
    const canonical = isAllUpperOrLower ? toTitleCaseClean(cleanBest) : cleanBest;

    for (const v of variants) {
      if (v.value !== canonical) {
        nextMap[v.value] = canonical;
      }
    }
  });

  return nextMap;
}

export interface RowEvaluation {
  cells: CellConversionResult[];
  hasError: boolean;
  dateMismatch: boolean;
  hourMismatch: boolean;
  dtDate: string | null;
  colDate: string | null;
  dtHour: number | null;
  colHour: number | null;
}

/**
 * Evaluates a full row with:
 * - Time_Period: Talktime_In_Sec > 0 ? hour bucket : "Dial Only"
 * - Status: strictly "Answered" or "-"
 * - Talktime_In_Sec: null/empty -> 0
 * - Wrap-up Description: Talktime_In_Sec > 0 && null -> "Wrap-up Missing", plus optional WrapupMapping
 * - Wrong-month Date (different month from file/Universal_Date_time) -> auto-fixed from Universal_Date_time
 * - Same-month Universal_Date_time date != Date column -> error flagged on Date cell
 * - Universal_Date_time hour != Hour column -> error flagged on Hour cell
 */
export function evaluateRow(
  srcRow: string[],
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy,
  timeCtx: TimeRuleContext | null,
  wrapupMap?: WrapupMapping
): RowEvaluation {
  let dtParts: ParsedDateParts | null = null;
  let dtDate: string | null = null;
  let colDate: string | null = null;
  let dateMismatch = false;
  let autoFixDateFromDt = false;
  let autoFixedOriginalLabel: string | undefined;
  let dtHour: number | null = null;
  let colHour: number | null = null;
  let hourMismatch = false;
  let effectiveHour: number | null = null;
  let talktimeSec: number | null = null;

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      const rawDt = srcRow[timeCtx.dtColIndex];
      dtParts = parseDatePartsSmart(rawDt, timeCtx.dtDateOrderHint, expMonthKey);
      if (dtParts) {
        dtDate = `${dtParts.year}-${pad2(dtParts.month)}-${pad2(dtParts.day)}`;
        dtHour = dtParts.hour;
      }
    }
    if (timeCtx.dateColIndex !== null) {
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colDate = extractDateOnly(rawDateCell, timeCtx.dateDateOrderHint, expMonthKey);
      const dtMonthKey = dtDate ? dtDate.slice(0, 7) : null;
      const colMonthKey = colDate
        ? colDate.slice(0, 7)
        : parseMonthYearToken(rawDateCell);

      if (dtParts && dtDate && dtMonthKey) {
        // Any Date cell belonging to a DIFFERENT month automatically takes the date from Universal_Date_time!
        const dtMatchesFile = !expMonthKey || dtMonthKey === expMonthKey;
        const dateDiffersByMonth = colMonthKey !== null && colMonthKey !== dtMonthKey;
        const dateOffFileMonth = expMonthKey !== null && colMonthKey !== null && colMonthKey !== expMonthKey;

        if ((dateDiffersByMonth || dateOffFileMonth) && dtMatchesFile) {
          autoFixDateFromDt = true;
          autoFixedOriginalLabel = colDate ?? rawDateCell?.trim();
          colDate = dtDate;
        }
      }
    }
    if (timeCtx.hourColIndex !== null) {
      colHour = extractHourSmart(
        srcRow[timeCtx.hourColIndex],
        timeCtx.dtDateOrderHint,
        timeCtx.expectedMonthKey
      );
    }
    if (timeCtx.talktimeColIndex !== null) {
      const rawTalk = srcRow[timeCtx.talktimeColIndex];
      if (isNullLikeValue(rawTalk)) {
        talktimeSec = 0;
      } else {
        const parsedTalk = parseLocalizedNumber(rawTalk.trim());
        talktimeSec = parsedTalk.valid ? parsedTalk.value : null;
      }
    }
    if (dtDate !== null && colDate !== null && dtDate !== colDate) {
      dateMismatch = true;
    }
    if (dtHour !== null && colHour !== null) {
      if (dtHour !== colHour) {
        hourMismatch = true;
      }
      effectiveHour = dtHour;
    } else if (dtHour !== null) {
      effectiveHour = dtHour;
    } else if (colHour !== null) {
      effectiveHour = colHour;
    }
  }

  const cells: CellConversionResult[] = new Array(columns.length);
  let hasError = false;

  for (let c = 0; c < columns.length; c++) {
    const col = columns[c];

    if (col.type === 'time_period') {
      let period: string;
      if (timeCtx && timeCtx.talktimeColIndex !== null) {
        if (talktimeSec !== null && talktimeSec > 0) {
          period = hourToTimePeriod(effectiveHour);
        } else if (talktimeSec !== null && talktimeSec < 1) {
          period = 'Dial Only';
        } else {
          period = '-';
        }
      } else {
        period = hourToTimePeriod(effectiveHour);
      }
      cells[c] = {
        display: period,
        exportValue: period,
        status: 'ok',
        original: col.index >= 0 ? (srcRow[col.index] ?? '') : '',
      };
      continue;
    }

    if (col.type === 'talktime_mapping' && timeCtx && timeCtx.talktimeColIndex !== null) {
      const mapped = computeTalktimeMapping(talktimeSec);
      cells[c] = {
        display: mapped,
        exportValue: mapped,
        status: 'ok',
        original: col.index >= 0 ? (srcRow[col.index] ?? '') : '',
      };
      continue;
    }

    const rawCell = col.index >= 0 ? srcRow[col.index] : '';

    // Rule: Status strictly "Answered" or "-"
    if (timeCtx && col.index === timeCtx.statusColIndex) {
      const trimmedStatus = (rawCell ?? '').trim().toLowerCase();
      const statusOut =
        trimmedStatus === 'answered' || trimmedStatus === 'answer'
          ? 'Answered'
          : '-';
      cells[c] = {
        display: statusOut,
        exportValue: statusOut,
        status: 'ok',
        original: rawCell ?? '',
      };
      continue;
    }

    // Rule: Talktime_In_Sec is null/blank -> 0
    if (timeCtx && col.index === timeCtx.talktimeColIndex && isNullLikeValue(rawCell)) {
      cells[c] = {
        display: '0',
        exportValue: 0,
        status: 'ok',
        original: rawCell ?? '',
      };
      continue;
    }

    // Rule: Talktime_In_Sec > 0 & Wrap-up Description is null -> "Wrap-up Missing", then apply Wrap-up mapping
    if (timeCtx && col.index === timeCtx.wrapupColIndex) {
      const isMissingWrapup =
        talktimeSec !== null && talktimeSec > 0 && isNullLikeWrapup(rawCell);
      const baseWrapup = isMissingWrapup ? 'Wrap-up Missing' : (rawCell ?? '');
      const hasMapped =
        wrapupMap !== undefined &&
        Object.prototype.hasOwnProperty.call(wrapupMap, baseWrapup);

      if (isMissingWrapup || hasMapped) {
        const finalWrapup = hasMapped ? wrapupMap![baseWrapup] : baseWrapup;
        cells[c] = {
          display: finalWrapup,
          exportValue: finalWrapup === '' ? null : finalWrapup,
          status: finalWrapup === '' ? 'empty' : 'ok',
          original: rawCell ?? '',
          autoFixedFrom:
            hasMapped && finalWrapup !== baseWrapup
              ? baseWrapup || '(Empty)'
              : undefined,
        };
        continue;
      }
    }

    // Auto-fix wrong-month Date column value from Universal_Date_time
    if (timeCtx && col.index === timeCtx.dateColIndex && autoFixDateFromDt && dtParts) {
      const formatted =
        col.type === 'date'
          ? formatDateParts(dtParts, col.dateFormat, col.customDateFormat)
          : `${dtParts.year}-${pad2(dtParts.month)}-${pad2(dtParts.day)}`;
      cells[c] = {
        display: formatted,
        exportValue: formatted,
        status: 'ok',
        original: rawCell ?? '',
        autoFixedFrom: autoFixedOriginalLabel,
      };
      continue;
    }

    const base: CellConversionResult =
      timeCtx &&
      col.index === timeCtx.hourColIndex &&
      col.type === 'integer' &&
      !isBlank(rawCell) &&
      colHour !== null
        ? {
            display: String(colHour),
            exportValue: colHour,
            status: 'ok',
            original: rawCell ?? '',
          }
        : convertCell(rawCell, col, globalStrategy);

    if (timeCtx && col.index === timeCtx.dateColIndex && dateMismatch) {
      const strategy: ErrorHandlingStrategy =
        col.errorHandling === 'global' ? globalStrategy : col.errorHandling;
      const reason = `Date mismatch: Universal Date is ${dtDate}, Date column is ${colDate}`;
      const res: CellConversionResult =
        strategy === 'null'
          ? { display: '', exportValue: null, status: 'error', original: base.original, errorReason: reason, appliedStrategy: strategy }
          : strategy === 'zero'
            ? { display: '0', exportValue: 0, status: 'error', original: base.original, errorReason: reason, appliedStrategy: strategy }
            : { display: base.display, exportValue: base.exportValue, status: 'error', original: base.original, errorReason: reason, appliedStrategy: strategy };
      cells[c] = res;
      hasError = true;
      continue;
    }

    if (timeCtx && col.index === timeCtx.hourColIndex && hourMismatch) {
      const strategy: ErrorHandlingStrategy =
        col.errorHandling === 'global' ? globalStrategy : col.errorHandling;
      const reason = `Hour mismatch: Universal Date hour is ${dtHour}, Hour column is ${colHour}`;
      const res: CellConversionResult =
        strategy === 'null'
          ? { display: '', exportValue: null, status: 'error', original: base.original, errorReason: reason, appliedStrategy: strategy }
          : strategy === 'zero'
            ? { display: '0', exportValue: 0, status: 'error', original: base.original, errorReason: reason, appliedStrategy: strategy }
            : { display: base.display, exportValue: base.exportValue, status: 'error', original: base.original, errorReason: reason, appliedStrategy: strategy };
      cells[c] = res;
      hasError = true;
      continue;
    }

    cells[c] = base;
    if (base.status === 'error') {
      hasError = true;
    }
  }

  return {
    cells,
    hasError,
    dateMismatch,
    hourMismatch,
    dtDate,
    colDate,
    dtHour,
    colHour,
  };
}

function parseYearMonthInts(ym: string | null | undefined): { year: number; month: number } | null {
  if (!ym || ym.length < 7) return null;
  const dash = ym.indexOf('-');
  if (dash <= 0) return null;
  const year = Number(ym.slice(0, dash));
  const month = Number(ym.slice(dash + 1));
  if (!Number.isInteger(year) || !Number.isInteger(month) || month < 1 || month > 12) return null;
  return { year, month };
}

/**
 * Zero-allocation display formatter matching `convertCell(rawValue, col, globalStrategy).display` identically.
 */
export function convertCellDisplayOnly(
  rawValue: string | undefined | null,
  col: ColumnConfig,
  globalStrategy: ErrorHandlingStrategy
): string {
  const original = rawValue ?? '';
  if (isBlank(original)) return '';
  if (col.type === 'string') return original;

  const trimmed = original.trim();
  const strategy: ErrorHandlingStrategy =
    col.errorHandling === 'global' ? globalStrategy : col.errorHandling;

  switch (col.type) {
    case 'time_period': {
      const h = extractHourSmart(trimmed, col.dateOrderHint, col.expectedMonthKey);
      return h !== null ? hourToTimePeriod(h) : trimmed;
    }
    case 'talktime_mapping': {
      if (
        trimmed === '30S' ||
        trimmed === '30+ S' ||
        trimmed === '45+ S' ||
        trimmed === '80+ S' ||
        trimmed === '-'
      ) {
        return trimmed;
      }
      const parsed = parseLocalizedNumber(trimmed);
      return parsed.valid ? computeTalktimeMapping(parsed.value) : trimmed;
    }
    case 'duration': {
      const secs = parseDurationSeconds(trimmed, true);
      if (secs === null) {
        return strategy === 'null' ? '' : strategy === 'zero' ? '0' : original;
      }
      return formatDurationValue(secs, col.durationFormat).display;
    }
    case 'integer': {
      const parsed = parseLocalizedNumber(trimmed);
      if (!parsed.valid || !parsed.isIntegerToken || !Number.isInteger(parsed.value)) {
        return strategy === 'null' ? '' : strategy === 'zero' ? '0' : original;
      }
      return String(Math.trunc(parsed.value));
    }
    case 'decimal': {
      const parsed = parseLocalizedNumber(trimmed);
      if (!parsed.valid) {
        return strategy === 'null' ? '' : strategy === 'zero' ? '0' : original;
      }
      const precision = Math.max(0, Math.min(8, col.decimalPlaces));
      return Number(parsed.value.toFixed(precision)).toFixed(precision);
    }
    case 'currency': {
      const { cleaned } = stripCurrency(trimmed);
      const parsed = parseLocalizedNumber(cleaned);
      if (!parsed.valid) {
        return strategy === 'null' ? '' : strategy === 'zero' ? '0' : original;
      }
      const precision = Math.max(0, Math.min(8, col.decimalPlaces));
      return Number(parsed.value.toFixed(precision)).toFixed(precision);
    }
    case 'boolean': {
      const lower = trimmed.toLowerCase();
      if (TRUTH_VALUES.has(lower)) return 'true';
      if (FALSE_VALUES.has(lower)) return 'false';
      return strategy === 'null' ? '' : strategy === 'zero' ? '0' : original;
    }
    case 'date': {
      const parts = parseDatePartsSmart(trimmed, col.dateOrderHint || 'DMY', col.expectedMonthKey);
      if (!parts) {
        return strategy === 'null' ? '' : strategy === 'zero' ? '0' : original;
      }
      return formatDateParts(parts, col.dateFormat, col.customDateFormat);
    }
  }
}

/**
 * Zero-allocation fast error detector matching `evaluateRow(...).hasError` identically.
 */
export function checkRowHasErrorFast(
  srcRow: string[],
  columns: ColumnConfig[],
  timeCtx: TimeRuleContext | null
): boolean {
  let dtParts: ParsedDateParts | null = null;
  let colParts: ParsedDateParts | null = null;
  let autoFixDateFromDt = false;
  let dateMismatch = false;
  let dtHour: number | null = null;
  let colHour: number | null = null;
  let hourMismatch = false;

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      dtParts = parseDatePartsSmart(srcRow[timeCtx.dtColIndex], timeCtx.dtDateOrderHint, expMonthKey);
      if (dtParts) dtHour = dtParts.hour;
    }
    if (timeCtx.dateColIndex !== null) {
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colParts = parseDatePartsSmart(rawDateCell, timeCtx.dateDateOrderHint, expMonthKey);
      if (dtParts) {
        const expYm = parseYearMonthInts(expMonthKey);
        const dtMatchesFile = !expYm || (dtParts.year === expYm.year && dtParts.month === expYm.month);
        let colYm: { year: number; month: number } | null = colParts
          ? { year: colParts.year, month: colParts.month }
          : parseYearMonthInts(parseMonthYearToken(rawDateCell));
        if (colYm) {
          const dateDiffersByMonth = colYm.year !== dtParts.year || colYm.month !== dtParts.month;
          const dateOffFileMonth = expYm !== null && (colYm.year !== expYm.year || colYm.month !== expYm.month);
          if ((dateDiffersByMonth || dateOffFileMonth) && dtMatchesFile) {
            autoFixDateFromDt = true;
          }
        }
      }
      if (!autoFixDateFromDt && dtParts && colParts) {
        if (
          dtParts.year !== colParts.year ||
          dtParts.month !== colParts.month ||
          dtParts.day !== colParts.day
        ) {
          dateMismatch = true;
        }
      }
    }
    if (dateMismatch) return true;

    if (timeCtx.hourColIndex !== null) {
      colHour = extractHourSmart(
        srcRow[timeCtx.hourColIndex],
        timeCtx.dtDateOrderHint,
        timeCtx.expectedMonthKey
      );
      if (dtHour !== null && colHour !== null && dtHour !== colHour) {
        hourMismatch = true;
      }
    }
    if (hourMismatch) return true;
  }

  for (let c = 0; c < columns.length; c++) {
    const col = columns[c];
    if (
      col.type === 'time_period' ||
      col.type === 'talktime_mapping' ||
      col.type === 'string' ||
      col.index < 0
    ) {
      continue;
    }

    const rawCell = srcRow[col.index];
    if (timeCtx) {
      if (col.index === timeCtx.statusColIndex) continue;
      if (col.index === timeCtx.talktimeColIndex && isNullLikeValue(rawCell)) continue;
      if (col.index === timeCtx.wrapupColIndex) continue;
      if (col.index === timeCtx.dateColIndex && autoFixDateFromDt && dtParts) continue;
    }

    if (isBlank(rawCell)) continue;
    const trimmed = rawCell.trim();

    switch (col.type) {
      case 'duration':
        if (parseDurationSeconds(trimmed, true) === null) return true;
        break;
      case 'integer': {
        if (timeCtx && col.index === timeCtx.hourColIndex && colHour !== null) {
          break;
        }
        const parsed = parseLocalizedNumber(trimmed);
        if (!parsed.valid || !parsed.isIntegerToken || !Number.isInteger(parsed.value)) return true;
        break;
      }
      case 'decimal':
        if (!parseLocalizedNumber(trimmed).valid) return true;
        break;
      case 'currency': {
        const { cleaned } = stripCurrency(trimmed);
        if (!parseLocalizedNumber(cleaned).valid) return true;
        break;
      }
      case 'boolean': {
        const lower = trimmed.toLowerCase();
        if (!TRUTH_VALUES.has(lower) && !FALSE_VALUES.has(lower)) return true;
        break;
      }
      case 'date':
        if (!parseDatePartsSmart(trimmed, col.dateOrderHint || 'DMY', col.expectedMonthKey)) {
          return true;
        }
        break;
    }
  }

  return false;
}

/**
 * Zero-object-allocation display formatter matching `evaluateRow` identically for 10M–30M row CSV export.
 */
export function evaluateRowToDisplayArray(
  srcRow: string[],
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy,
  timeCtx: TimeRuleContext | null,
  outDisplay: string[],
  wrapupMap?: WrapupMapping
): void {
  let dtParts: ParsedDateParts | null = null;
  let colParts: ParsedDateParts | null = null;
  let dateMismatch = false;
  let autoFixDateFromDt = false;
  let dtHour: number | null = null;
  let colHour: number | null = null;
  let hourMismatch = false;
  let effectiveHour: number | null = null;
  let talktimeSec: number | null = null;

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      const rawDt = srcRow[timeCtx.dtColIndex];
      dtParts = parseDatePartsSmart(rawDt, timeCtx.dtDateOrderHint, expMonthKey);
      if (dtParts) {
        dtHour = dtParts.hour;
      }
    }
    if (timeCtx.dateColIndex !== null) {
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colParts = parseDatePartsSmart(rawDateCell, timeCtx.dateDateOrderHint, expMonthKey);

      if (dtParts) {
        const expYm = parseYearMonthInts(expMonthKey);
        const dtMatchesFile = !expYm || (dtParts.year === expYm.year && dtParts.month === expYm.month);
        const colYm = colParts
          ? { year: colParts.year, month: colParts.month }
          : parseYearMonthInts(parseMonthYearToken(rawDateCell));

        if (colYm) {
          const dateDiffersByMonth = colYm.year !== dtParts.year || colYm.month !== dtParts.month;
          const dateOffFileMonth = expYm !== null && (colYm.year !== expYm.year || colYm.month !== expYm.month);

          if ((dateDiffersByMonth || dateOffFileMonth) && dtMatchesFile) {
            autoFixDateFromDt = true;
            colParts = dtParts;
          }
        }
      }
    }
    if (timeCtx.hourColIndex !== null) {
      colHour = extractHourSmart(
        srcRow[timeCtx.hourColIndex],
        timeCtx.dtDateOrderHint,
        timeCtx.expectedMonthKey
      );
    }
    if (timeCtx.talktimeColIndex !== null) {
      const rawTalk = srcRow[timeCtx.talktimeColIndex];
      if (isNullLikeValue(rawTalk)) {
        talktimeSec = 0;
      } else {
        const parsedTalk = parseLocalizedNumber(rawTalk.trim());
        talktimeSec = parsedTalk.valid ? parsedTalk.value : null;
      }
    }
    if (
      dtParts !== null &&
      colParts !== null &&
      (dtParts.year !== colParts.year || dtParts.month !== colParts.month || dtParts.day !== colParts.day)
    ) {
      dateMismatch = true;
    }
    if (dtHour !== null && colHour !== null) {
      if (dtHour !== colHour) hourMismatch = true;
      effectiveHour = dtHour;
    } else if (dtHour !== null) {
      effectiveHour = dtHour;
    } else if (colHour !== null) {
      effectiveHour = colHour;
    }
  }

  for (let c = 0; c < columns.length; c++) {
    const col = columns[c];

    if (col.type === 'time_period') {
      if (timeCtx && timeCtx.talktimeColIndex !== null) {
        if (talktimeSec !== null && talktimeSec > 0) {
          outDisplay[c] = hourToTimePeriod(effectiveHour);
        } else if (talktimeSec !== null && talktimeSec < 1) {
          outDisplay[c] = 'Dial Only';
        } else {
          outDisplay[c] = '-';
        }
      } else {
        outDisplay[c] = hourToTimePeriod(effectiveHour);
      }
      continue;
    }

    if (col.type === 'talktime_mapping' && timeCtx && timeCtx.talktimeColIndex !== null) {
      outDisplay[c] = computeTalktimeMapping(talktimeSec);
      continue;
    }

    const rawCell = col.index >= 0 ? srcRow[col.index] : '';

    if (timeCtx && col.index === timeCtx.statusColIndex) {
      const trimmedStatus = (rawCell ?? '').trim().toLowerCase();
      outDisplay[c] =
        trimmedStatus === 'answered' || trimmedStatus === 'answer'
          ? 'Answered'
          : '-';
      continue;
    }

    if (timeCtx && col.index === timeCtx.talktimeColIndex && isNullLikeValue(rawCell)) {
      outDisplay[c] = '0';
      continue;
    }

    if (timeCtx && col.index === timeCtx.wrapupColIndex) {
      const isMissingWrapup =
        talktimeSec !== null && talktimeSec > 0 && isNullLikeWrapup(rawCell);
      const baseWrapup = isMissingWrapup ? 'Wrap-up Missing' : (rawCell ?? '');
      const hasMapped =
        wrapupMap !== undefined &&
        Object.prototype.hasOwnProperty.call(wrapupMap, baseWrapup);

      if (isMissingWrapup || hasMapped) {
        outDisplay[c] = hasMapped ? wrapupMap![baseWrapup] : baseWrapup;
        continue;
      }
    }

    if (timeCtx && col.index === timeCtx.dateColIndex && autoFixDateFromDt && dtParts) {
      outDisplay[c] =
        col.type === 'date'
          ? formatDateParts(dtParts, col.dateFormat, col.customDateFormat)
          : `${dtParts.year}-${pad2(dtParts.month)}-${pad2(dtParts.day)}`;
      continue;
    }

    if (timeCtx && col.index === timeCtx.dateColIndex && dateMismatch) {
      const strategy: ErrorHandlingStrategy =
        col.errorHandling === 'global' ? globalStrategy : col.errorHandling;
      if (strategy === 'null') outDisplay[c] = '';
      else if (strategy === 'zero') outDisplay[c] = '0';
      else outDisplay[c] = convertCellDisplayOnly(rawCell, col, globalStrategy);
      continue;
    }

    if (timeCtx && col.index === timeCtx.hourColIndex && hourMismatch) {
      const strategy: ErrorHandlingStrategy =
        col.errorHandling === 'global' ? globalStrategy : col.errorHandling;
      if (strategy === 'null') outDisplay[c] = '';
      else if (strategy === 'zero') outDisplay[c] = '0';
      else if (col.type === 'integer' && !isBlank(rawCell) && colHour !== null) {
        outDisplay[c] = String(colHour);
      } else {
        outDisplay[c] = convertCellDisplayOnly(rawCell, col, globalStrategy);
      }
      continue;
    }

    if (
      timeCtx &&
      col.index === timeCtx.hourColIndex &&
      col.type === 'integer' &&
      !isBlank(rawCell) &&
      colHour !== null
    ) {
      outDisplay[c] = String(colHour);
      continue;
    }

    outDisplay[c] = convertCellDisplayOnly(rawCell, col, globalStrategy);
  }
}

export function inferColumnType(
  sampleValues: string[],
  headerName: string,
  expectedMonth?: number
): {
  inferred: ColumnType;
  detectedCurrency?: string;
  dateOrderHint: 'DMY' | 'MDY';
  hasTimeComponent: boolean;
} {
  const key = normalizeHeaderKey(headerName);
  const nonEmpty: string[] = [];
  for (let i = 0; i < sampleValues.length && nonEmpty.length < 200; i++) {
    const v = (sampleValues[i] ?? '').trim();
    if (v) nonEmpty.push(v);
  }

  let dmyVotes = 0;
  let mdyVotes = 0;
  for (let i = 0; i < nonEmpty.length; i++) {
    const m = nonEmpty[i].match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})/);
    if (!m) continue;
    const a = Number(m[1]);
    const b = Number(m[2]);
    if (a > 12 && b <= 12) dmyVotes += 3;
    else if (b > 12 && a <= 12) mdyVotes += 3;
    else if (expectedMonth !== undefined && a !== b) {
      if (a === expectedMonth && b !== expectedMonth) mdyVotes += 2;
      else if (b === expectedMonth && a !== expectedMonth) dmyVotes += 2;
    }
  }
  const dateOrderHint: 'DMY' | 'MDY' = mdyVotes > dmyVotes ? 'MDY' : 'DMY';

  if (key === 'timeperiod') {
    return { inferred: 'time_period', dateOrderHint, hasTimeComponent: false };
  }
  if (key === 'talktimemapping') {
    return { inferred: 'talktime_mapping', dateOrderHint, hasTimeComponent: false };
  }

  if (nonEmpty.length === 0) {
    return { inferred: 'string', dateOrderHint, hasTimeComponent: false };
  }

  const total = nonEmpty.length;
  let leadingZeroOrPhoneCount = 0;
  let durationCount = 0;
  let currencyMatchCount = 0;
  let currencySymbol: string | undefined;
  let boolCount = 0;
  let strictBoolWordCount = 0;
  let dateCount = 0;
  let timePartCount = 0;
  let integerCount = 0;
  let decimalCount = 0;
  let hasDecimalFraction = false;

  for (let i = 0; i < total; i++) {
    const val = nonEmpty[i];
    const lower = val.toLowerCase();

    if (looksLikePhoneOrLongId(val)) {
      leadingZeroOrPhoneCount++;
    }
    if (parseDurationSeconds(val, false) !== null) {
      durationCount++;
    }
    if (TRUTH_VALUES.has(lower) || FALSE_VALUES.has(lower)) {
      boolCount++;
      if (lower !== '0' && lower !== '1') {
        strictBoolWordCount++;
      }
    }
    const parsedDate = parseDateParts(val, dateOrderHint);
    if (parsedDate) {
      dateCount++;
      if (parsedDate.hasTime) timePartCount++;
    }
    const stripped = stripCurrency(val);
    if (stripped.hadCurrency && parseLocalizedNumber(stripped.cleaned).valid) {
      currencyMatchCount++;
      if (!currencySymbol && stripped.symbol) currencySymbol = stripped.symbol;
    }
    const parsedNum = parseLocalizedNumber(val);
    if (parsedNum.valid && !hasSignificantLeadingZero(val)) {
      decimalCount++;
      if (parsedNum.isIntegerToken && Number.isInteger(parsedNum.value)) {
        integerCount++;
      } else {
        hasDecimalFraction = true;
      }
    }
  }

  const ratio = (count: number) => count / total;
  const hasTimeComponent = timePartCount > 0;

  if (durationCount > 0 && ratio(durationCount) >= 0.7) {
    return { inferred: 'duration', dateOrderHint, hasTimeComponent: false };
  }
  if (DURATION_HEADER_HINT_RE.test(headerName) && ratio(decimalCount) >= 0.7) {
    return { inferred: 'duration', dateOrderHint, hasTimeComponent: false };
  }
  if (leadingZeroOrPhoneCount > 0 && ratio(leadingZeroOrPhoneCount) >= 0.2) {
    return { inferred: 'string', dateOrderHint, hasTimeComponent: false };
  }
  if (ID_HEADER_HINT_RE.test(headerName) && ratio(integerCount) >= 0.7 && strictBoolWordCount === 0) {
    return { inferred: 'string', dateOrderHint, hasTimeComponent: false };
  }
  if (currencyMatchCount > 0 && ratio(currencyMatchCount) >= 0.65) {
    return { inferred: 'currency', detectedCurrency: currencySymbol, dateOrderHint, hasTimeComponent: false };
  }
  if (strictBoolWordCount > 0 && ratio(boolCount) >= 0.75) {
    return { inferred: 'boolean', dateOrderHint, hasTimeComponent: false };
  }
  if (boolCount === total && nonEmpty.every((v) => v === '0' || v === '1') && total >= 3) {
    return { inferred: 'boolean', dateOrderHint, hasTimeComponent: false };
  }
  if (dateCount > 0 && ratio(dateCount) >= 0.7) {
    return { inferred: 'date', dateOrderHint, hasTimeComponent };
  }
  if (decimalCount > 0 && ratio(decimalCount) >= 0.75) {
    if (!hasDecimalFraction && ratio(integerCount) >= 0.75) {
      return { inferred: 'integer', dateOrderHint, hasTimeComponent: false };
    }
    return { inferred: 'decimal', dateOrderHint, hasTimeComponent: false };
  }

  return { inferred: 'string', dateOrderHint, hasTimeComponent: false };
}

function applyErrorFallback(
  original: string,
  reason: string,
  strategy: ErrorHandlingStrategy
): CellConversionResult {
  if (strategy === 'null') {
    return { display: '', exportValue: null, status: 'error', original, errorReason: reason, appliedStrategy: strategy };
  }
  if (strategy === 'zero') {
    return { display: '0', exportValue: 0, status: 'error', original, errorReason: reason, appliedStrategy: strategy };
  }
  return { display: original, exportValue: original, status: 'error', original, errorReason: reason, appliedStrategy: strategy };
}

export function convertCell(
  rawValue: string | undefined | null,
  col: ColumnConfig,
  globalStrategy: ErrorHandlingStrategy
): CellConversionResult {
  const original = rawValue ?? '';
  if (isBlank(original)) {
    return { display: '', exportValue: null, status: 'empty', original };
  }

  if (col.type === 'string') {
    return { display: original, exportValue: original, status: 'ok', original };
  }

  const trimmed = original.trim();
  const strategy: ErrorHandlingStrategy =
    col.errorHandling === 'global' ? globalStrategy : col.errorHandling;

  switch (col.type) {
    case 'time_period': {
      // Direct fallback when Time Period column has no row context
      const h = extractHourSmart(trimmed, col.dateOrderHint, col.expectedMonthKey);
      const val = h !== null ? hourToTimePeriod(h) : trimmed;
      return { display: val, exportValue: val, status: 'ok', original };
    }
    case 'talktime_mapping': {
      if (
        trimmed === '30S' ||
        trimmed === '30+ S' ||
        trimmed === '45+ S' ||
        trimmed === '80+ S' ||
        trimmed === '-'
      ) {
        return { display: trimmed, exportValue: trimmed, status: 'ok', original };
      }
      const parsed = parseLocalizedNumber(trimmed);
      const val = parsed.valid ? computeTalktimeMapping(parsed.value) : trimmed;
      return { display: val, exportValue: val, status: 'ok', original };
    }
    case 'duration': {
      const secs = parseDurationSeconds(trimmed, true);
      if (secs === null) {
        return applyErrorFallback(original, 'Invalid duration (use HH:mm:ss, mm:ss, 1h 2m, or seconds)', strategy);
      }
      const formatted = formatDurationValue(secs, col.durationFormat);
      return { display: formatted.display, exportValue: formatted.exportValue, status: 'ok', original };
    }
    case 'integer': {
      const parsed = parseLocalizedNumber(trimmed);
      if (!parsed.valid) {
        return applyErrorFallback(original, 'Not a valid integer', strategy);
      }
      if (!parsed.isIntegerToken || !Number.isInteger(parsed.value)) {
        return applyErrorFallback(original, 'Contains decimal fraction', strategy);
      }
      const intVal = Math.trunc(parsed.value);
      return { display: String(intVal), exportValue: intVal, status: 'ok', original };
    }
    case 'decimal': {
      const parsed = parseLocalizedNumber(trimmed);
      if (!parsed.valid) {
        return applyErrorFallback(original, 'Not a valid decimal', strategy);
      }
      const precision = Math.max(0, Math.min(8, col.decimalPlaces));
      const rounded = Number(parsed.value.toFixed(precision));
      return { display: rounded.toFixed(precision), exportValue: rounded, status: 'ok', original };
    }
    case 'currency': {
      const { cleaned } = stripCurrency(trimmed);
      const parsed = parseLocalizedNumber(cleaned);
      if (!parsed.valid) {
        return applyErrorFallback(original, 'Not a valid currency value', strategy);
      }
      const precision = Math.max(0, Math.min(8, col.decimalPlaces));
      const rounded = Number(parsed.value.toFixed(precision));
      return { display: rounded.toFixed(precision), exportValue: rounded, status: 'ok', original };
    }
    case 'boolean': {
      const lower = trimmed.toLowerCase();
      if (TRUTH_VALUES.has(lower)) {
        return { display: 'true', exportValue: true, status: 'ok', original };
      }
      if (FALSE_VALUES.has(lower)) {
        return { display: 'false', exportValue: false, status: 'ok', original };
      }
      return applyErrorFallback(original, 'Expected true/false, 1/0, or yes/no', strategy);
    }
    case 'date': {
      const parts = parseDatePartsSmart(
        trimmed,
        col.dateOrderHint || 'DMY',
        col.expectedMonthKey
      );
      if (!parts) {
        return applyErrorFallback(original, 'Invalid date', strategy);
      }
      const formatted = formatDateParts(parts, col.dateFormat, col.customDateFormat);
      return { display: formatted, exportValue: formatted, status: 'ok', original };
    }
  }
}

export function createColumnsFromSamples(
  headers: string[],
  sampleRows: string[][],
  fileName?: string
): ColumnConfig[] {
  const fileMonth = parseMonthYearFromFileName(fileName);

  // First determine Universal_Date_time's date order & dominant month so Date column inherits file/universal context
  let dtColIdx = -1;
  for (let i = 0; i < headers.length; i++) {
    const k = normalizeHeaderKey(headers[i]);
    if (
      k === 'universaldatetime' ||
      k === 'universaldate' ||
      (k.includes('universal') && (k.includes('date') || k.includes('time')))
    ) {
      dtColIdx = i;
      break;
    }
  }

  let expectedMonthKey: string | null = fileMonth ? fileMonth.key : null;
  if (!expectedMonthKey && dtColIdx >= 0) {
    const dtSamples = sampleRows.map((r) => r[dtColIdx] ?? '');
    const dtInfo = inferColumnType(dtSamples, headers[dtColIdx]);
    expectedMonthKey = inferDominantMonthKey(dtSamples, dtInfo.dateOrderHint);
  }

  const expectedMonthNum = expectedMonthKey
    ? Number(expectedMonthKey.split('-')[1])
    : undefined;

  const cols: ColumnConfig[] = headers.map((header, index) => {
    const colSamples: string[] = new Array(sampleRows.length);
    for (let r = 0; r < sampleRows.length; r++) {
      colSamples[r] = sampleRows[r][index] ?? '';
    }
    const key = normalizeHeaderKey(header);
    const preset = EXACT_COLUMN_PRESETS[key];
    const { inferred, detectedCurrency, dateOrderHint, hasTimeComponent } = inferColumnType(
      colSamples,
      header,
      expectedMonthNum
    );

    const targetType = preset ? preset.type : inferred;
    const targetDateFormat: DateOutputFormat = preset?.dateFormat
      ? preset.dateFormat
      : hasTimeComponent
        ? 'YYYY-MM-DD HH:mm:ss'
        : 'YYYY-MM-DD';
    const targetDurationFormat: DurationOutputFormat = preset?.durationFormat ?? 'HH:mm:ss';

    return {
      id: `col-${index}`,
      index,
      name: header || `Column ${index + 1}`,
      type: targetType,
      inferredType: targetType,
      decimalPlaces: 2,
      dateFormat: targetDateFormat,
      customDateFormat: 'YYYY-MM-DD HH:mm:ss',
      durationFormat: targetDurationFormat,
      errorHandling: 'global',
      currencySymbol: detectedCurrency,
      dateOrderHint,
      expectedMonthKey: targetType === 'date' ? expectedMonthKey : null,
    };
  });

  // Auto-append computed Time_Period column if Universal_Date_time or Hour exists without a Time_Period column
  const hasDtOrHour = cols.some((c) => {
    const key = normalizeHeaderKey(c.name);
    return (
      key === 'universaldatetime' ||
      key === 'universaldate' ||
      (key.includes('universal') && (key.includes('date') || key.includes('time'))) ||
      key === 'hour' ||
      key === 'hr' ||
      key === 'callhour'
    );
  });
  const hasTimePeriod = cols.some((c) => normalizeHeaderKey(c.name) === 'timeperiod');

  if (hasDtOrHour && !hasTimePeriod) {
    cols.push({
      id: 'col-computed-time-period',
      index: -1,
      name: 'Time_Period',
      type: 'time_period',
      inferredType: 'time_period',
      decimalPlaces: 0,
      dateFormat: 'YYYY-MM-DD',
      customDateFormat: 'YYYY-MM-DD',
      durationFormat: 'HH:mm:ss',
      errorHandling: 'global',
      isComputed: true,
    });
  }

  return cols;
}

const DEFAULT_ORGANIZER_ALIASES: Record<string, string[]> = {
  universaldatetime: ['universaldate', 'datetime', 'calldatetime'],
  hour: ['hr', 'callhour'],
  date: ['calldate', 'recorddate'],
  msisdn: ['mobile', 'mobileno', 'phonenumber', 'phone', 'customer'],
  campaignid: ['campaign'],
  agentid: ['agentcode'],
  talktimeinsec: ['talktimesec', 'talktimeseconds', 'talktime'],
  wrapupdescription: ['wrapupdesc', 'wrapup', 'disposition'],
  talktimehis: ['talktimehms', 'duration'],
};

/**
 * Builds the fixed 15-column default schema in exact canonical order for File Data Organizer,
 * automatically mapping matching columns from the imported file while keeping unmapped columns
 * selectable via source dropdown.
 */
export function createOrganizerDefaultColumns(
  headers: string[],
  sampleRows: string[][],
  fileName?: string
): ColumnConfig[] {
  const fileMonth = parseMonthYearFromFileName(fileName);
  const normSourceKeys = headers.map((h) => normalizeHeaderKey(h));

  // Resolve exact match first, then alias match
  const exactIndexByKey = new Map<string, number>();
  normSourceKeys.forEach((k, idx) => {
    if (k && !exactIndexByKey.has(k)) {
      exactIndexByKey.set(k, idx);
    }
  });

  const findSourceIndex = (fieldKey: string): number => {
    const exact = exactIndexByKey.get(fieldKey);
    if (exact !== undefined) return exact;
    const aliases = DEFAULT_ORGANIZER_ALIASES[fieldKey];
    if (aliases) {
      for (const alias of aliases) {
        const hit = exactIndexByKey.get(alias);
        if (hit !== undefined) return hit;
      }
    }
    return -1;
  };

  const dtIdx = findSourceIndex('universaldatetime');
  let expectedMonthKey: string | null = fileMonth ? fileMonth.key : null;
  if (!expectedMonthKey && dtIdx >= 0) {
    const dtSamples = sampleRows.map((r) => r[dtIdx] ?? '');
    const dtInfo = inferColumnType(dtSamples, headers[dtIdx]);
    expectedMonthKey = inferDominantMonthKey(dtSamples, dtInfo.dateOrderHint);
  }
  const expectedMonthNum = expectedMonthKey
    ? Number(expectedMonthKey.split('-')[1])
    : undefined;

  return STANDARD_ORGANIZED_SCHEMA.map((field, orderIdx) => {
    const srcIdx = findSourceIndex(field.key);
    const preset = EXACT_COLUMN_PRESETS[field.key];
    let dateOrderHint: 'DMY' | 'MDY' = 'DMY';

    if (srcIdx >= 0 && sampleRows.length > 0) {
      const colSamples = new Array<string>(sampleRows.length);
      for (let r = 0; r < sampleRows.length; r++) {
        colSamples[r] = sampleRows[r][srcIdx] ?? '';
      }
      const inf = inferColumnType(colSamples, headers[srcIdx], expectedMonthNum);
      dateOrderHint = inf.dateOrderHint;
    }

    const targetType: ColumnType = preset ? preset.type : 'string';
    const targetDateFormat: DateOutputFormat = preset?.dateFormat ?? 'YYYY-MM-DD';
    const targetDurationFormat: DurationOutputFormat = preset?.durationFormat ?? 'HH:mm:ss';
    const isComputed =
      (field.key === 'timeperiod' || field.key === 'talktimemapping') && srcIdx === -1;

    return {
      id: `default-col-${orderIdx}`,
      index: srcIdx,
      name: field.name,
      type: targetType,
      inferredType: targetType,
      decimalPlaces: 2,
      dateFormat: targetDateFormat,
      customDateFormat: 'YYYY-MM-DD HH:mm:ss',
      durationFormat: targetDurationFormat,
      errorHandling: 'global',
      dateOrderHint,
      expectedMonthKey: targetType === 'date' ? expectedMonthKey : null,
      isComputed,
    };
  });
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

export function buildDefaultOutputName(sourceName: string, format: 'xlsx' | 'csv'): string {
  const base = sourceName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'converted_data';
  return `${base}_formatted.${format}`;
}

export interface StandardSchemaField {
  name: string;
  key: string;
  expectedTypeLabel: string;
  kind: 'datetime64' | 'int' | 'date' | 'str' | 'int_or_str' | 'duration';
  maxInt?: number;
}

export const STANDARD_ORGANIZED_SCHEMA: readonly StandardSchemaField[] = [
  { name: 'Universal_Date_time', key: 'universaldatetime', expectedTypeLabel: 'datetime64', kind: 'datetime64' },
  { name: 'Hour', key: 'hour', expectedTypeLabel: 'int', kind: 'int', maxInt: 23 },
  { name: 'Date', key: 'date', expectedTypeLabel: 'date', kind: 'date' },
  { name: 'MSISDN', key: 'msisdn', expectedTypeLabel: 'int', kind: 'int' },
  { name: 'Status', key: 'status', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Campaign ID', key: 'campaignid', expectedTypeLabel: 'int/str', kind: 'int_or_str' },
  { name: 'Agent Id', key: 'agentid', expectedTypeLabel: 'int', kind: 'int' },
  { name: 'Agent Name', key: 'agentname', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Talktime_In_Sec', key: 'talktimeinsec', expectedTypeLabel: 'int', kind: 'int' },
  { name: 'Wrap-up Description', key: 'wrapupdescription', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'talktime_mapping', key: 'talktimemapping', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Time_Period', key: 'timeperiod', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Talk Time (H:i:s)', key: 'talktimehis', expectedTypeLabel: 'duration', kind: 'duration' },
  { name: 'Lead_Status', key: 'leadstatus', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Final', key: 'final', expectedTypeLabel: 'str', kind: 'str' },
];

const STANDARD_SCHEMA_KEYS = new Set(STANDARD_ORGANIZED_SCHEMA.map((f) => f.key));

/**
 * Enforces canonical 15-column order and exact header naming whenever the combined
 * headers belong to the standard call-details format, while preserving any extra columns
 * afterward (and leaving non-standard arbitrary files in their original header order).
 */
export function canonicalizeUnifiedHeaders(rawHeaders: string[]): string[] {
  const deduped: string[] = [];
  const seenKeys = new Set<string>();
  let standardMatches = 0;

  for (let i = 0; i < rawHeaders.length; i++) {
    const h = rawHeaders[i];
    const k = normalizeHeaderKey(h) || h.toLowerCase();
    if (!seenKeys.has(k)) {
      seenKeys.add(k);
      deduped.push(h);
      if (STANDARD_SCHEMA_KEYS.has(k)) standardMatches++;
    }
  }

  const isCallDetailsSchema =
    standardMatches >= 3 || (seenKeys.has('msisdn') && standardMatches >= 2);
  if (!isCallDetailsSchema) {
    return deduped;
  }

  const ordered = STANDARD_ORGANIZED_SCHEMA.map((f) => f.name);
  for (let i = 0; i < deduped.length; i++) {
    const h = deduped[i];
    const k = normalizeHeaderKey(h) || h.toLowerCase();
    if (!STANDARD_SCHEMA_KEYS.has(k)) {
      ordered.push(h);
    }
  }
  return ordered;
}

function detectFieldSamplesLabel(
  samples: string[],
  field: StandardSchemaField,
  expectedMonthKey: string | null,
  dateOrderHint: 'DMY' | 'MDY'
): { matches: boolean; detectedLabel: string; detail?: string } {
  const nonEmpty: string[] = [];
  for (let i = 0; i < samples.length && nonEmpty.length < 200; i++) {
    const v = (samples[i] ?? '').trim();
    if (v !== '') nonEmpty.push(v);
  }

  if (field.kind === 'str') {
    return { matches: true, detectedLabel: 'str' };
  }

  if (field.kind === 'int_or_str') {
    if (nonEmpty.length === 0) return { matches: true, detectedLabel: 'int/str' };
    let allInt = true;
    for (const v of nonEmpty) {
      if (!/^[+-]?\d+$/.test(v)) {
        const num = parseLocalizedNumber(v);
        if (!num.valid || !num.isIntegerToken) {
          allInt = false;
          break;
        }
      }
    }
    return { matches: true, detectedLabel: allInt ? 'int' : 'str' };
  }

  if (nonEmpty.length === 0) {
    return { matches: true, detectedLabel: `${field.expectedTypeLabel} (empty)` };
  }

  if (field.kind === 'datetime64') {
    let parsedCount = 0;
    let timeCount = 0;
    for (const v of nonEmpty) {
      const parts = parseDatePartsSmart(v, dateOrderHint, expectedMonthKey);
      if (parts) {
        parsedCount++;
        if (parts.hasTime) timeCount++;
      }
    }
    const ratio = parsedCount / nonEmpty.length;
    if (ratio < 0.85) {
      return {
        matches: false,
        detectedLabel: 'str',
        detail: `${nonEmpty.length - parsedCount}/${nonEmpty.length} sample values are not valid datetime`,
      };
    }
    if (timeCount === 0 && nonEmpty.length >= 3) {
      return {
        matches: false,
        detectedLabel: 'date (no time)',
        detail: 'Date parsed without time component',
      };
    }
    return { matches: true, detectedLabel: 'datetime64' };
  }

  if (field.kind === 'date') {
    let parsedCount = 0;
    for (const v of nonEmpty) {
      if (parseDatePartsSmart(v, dateOrderHint, expectedMonthKey)) parsedCount++;
    }
    const ratio = parsedCount / nonEmpty.length;
    if (ratio < 0.85) {
      return {
        matches: false,
        detectedLabel: 'str',
        detail: `${nonEmpty.length - parsedCount}/${nonEmpty.length} sample values are not valid dates`,
      };
    }
    return { matches: true, detectedLabel: 'date' };
  }

  if (field.kind === 'duration') {
    let durCount = 0;
    let effectiveTotal = 0;
    for (const v of nonEmpty) {
      if (isNullLikeValue(v)) continue;
      effectiveTotal++;
      if (parseDurationSeconds(v, false) !== null) durCount++;
    }
    if (effectiveTotal === 0) {
      return { matches: true, detectedLabel: 'duration' };
    }
    if (durCount / effectiveTotal < 0.8) {
      return {
        matches: false,
        detectedLabel: 'str',
        detail: `Expected HH:mm:ss duration (${effectiveTotal - durCount}/${effectiveTotal} non-matching)`,
      };
    }
    return { matches: true, detectedLabel: 'duration' };
  }

  // kind === 'int'
  let intCount = 0;
  let decimalCount = 0;
  let effectiveTotal = 0;
  let outOfHourRange = 0;
  for (const v of nonEmpty) {
    if (field.key === 'talktimeinsec' && isNullLikeValue(v)) {
      continue;
    }
    effectiveTotal++;
    if (/^[+-]?\d+$/.test(v)) {
      intCount++;
      if (field.maxInt !== undefined) {
        const n = Number(v);
        if (!Number.isInteger(n) || n < 0 || n > field.maxInt) outOfHourRange++;
      }
      continue;
    }
    const parsed = parseLocalizedNumber(v);
    if (parsed.valid) {
      if (parsed.isIntegerToken && Number.isInteger(parsed.value)) {
        intCount++;
        if (field.maxInt !== undefined && (parsed.value < 0 || parsed.value > field.maxInt)) {
          outOfHourRange++;
        }
      } else {
        decimalCount++;
      }
    }
  }
  if (effectiveTotal === 0) {
    return { matches: true, detectedLabel: 'int' };
  }
  if (intCount / effectiveTotal < 0.85) {
    const guessed = decimalCount > 0 ? 'decimal' : 'str';
    return {
      matches: false,
      detectedLabel: guessed,
      detail: `${effectiveTotal - intCount}/${effectiveTotal} sample values are not integers`,
    };
  }
  if (outOfHourRange > 0) {
    return {
      matches: false,
      detectedLabel: 'int (out of 0-23)',
      detail: `${outOfHourRange} Hour value(s) outside 0–23`,
    };
  }
  return { matches: true, detectedLabel: 'int' };
}

/**
 * Validates a file's headers and sample rows against the 15-column standard organized format.
 */
export function validateFileAgainstStandardSchema(
  headers: string[],
  sampleRows: string[][],
  fileName?: string
): FileFormatReport {
  const fileMonth = parseMonthYearFromFileName(fileName);
  const headerByKey = new Map<string, { header: string; index: number }>();
  const expectedKeySet = new Set(STANDARD_ORGANIZED_SCHEMA.map((f) => f.key));
  const extraColumns: string[] = [];

  headers.forEach((h, index) => {
    const k = normalizeHeaderKey(h);
    if (!headerByKey.has(k)) {
      headerByKey.set(k, { header: h, index });
    }
    if (!expectedKeySet.has(k)) {
      extraColumns.push(h);
    }
  });

  // Determine date order hint from Universal_Date_time or Date samples
  const dtInfo = headerByKey.get('universaldatetime');
  let dateOrderHint: 'DMY' | 'MDY' = 'DMY';
  let expectedMonthKey: string | null = fileMonth ? fileMonth.key : null;
  if (dtInfo) {
    const dtSamples = sampleRows.map((r) => r[dtInfo.index] ?? '');
    const inf = inferColumnType(dtSamples, dtInfo.header, fileMonth?.month);
    dateOrderHint = inf.dateOrderHint;
    if (!expectedMonthKey) {
      expectedMonthKey = inferDominantMonthKey(dtSamples, dateOrderHint);
    }
  }

  const missingColumns: string[] = [];
  const typeMismatches: string[] = [];
  let matchedCount = 0;

  const columnChecks: FileFormatColumnCheck[] = STANDARD_ORGANIZED_SCHEMA.map((field) => {
    const found = headerByKey.get(field.key);
    if (!found) {
      missingColumns.push(field.name);
      return {
        expectedName: field.name,
        expectedKey: field.key,
        expectedTypeLabel: field.expectedTypeLabel,
        matchedHeader: null,
        detectedTypeLabel: 'Missing',
        status: 'missing',
        detail: 'Column not found in file',
      };
    }

    const colSamples = sampleRows.map((r) => r[found.index] ?? '');
    const det = detectFieldSamplesLabel(colSamples, field, expectedMonthKey, dateOrderHint);
    if (!det.matches) {
      typeMismatches.push(`${field.name} (${det.detectedLabel})`);
      return {
        expectedName: field.name,
        expectedKey: field.key,
        expectedTypeLabel: field.expectedTypeLabel,
        matchedHeader: found.header,
        detectedTypeLabel: det.detectedLabel,
        status: 'type_mismatch',
        detail: det.detail,
      };
    }

    matchedCount++;
    return {
      expectedName: field.name,
      expectedKey: field.key,
      expectedTypeLabel: field.expectedTypeLabel,
      matchedHeader: found.header,
      detectedTypeLabel: det.detectedLabel,
      status: 'match',
    };
  });

  const isMatch =
    missingColumns.length === 0 &&
    typeMismatches.length === 0 &&
    extraColumns.length === 0;

  return {
    isMatch,
    matchedCount,
    totalExpected: STANDARD_ORGANIZED_SCHEMA.length,
    missingColumns,
    typeMismatches,
    extraColumns,
    columnChecks,
  };
}

export function formatDuration(ms: number): string {
  const safeMs = Math.max(0, ms);
  if (safeMs < 60_000) return `${(safeMs / 1000).toFixed(1)}s`;
  const mins = Math.floor(safeMs / 60_000);
  const remSec = (safeMs - mins * 60_000) / 1000;
  return `${mins}m ${remSec.toFixed(1).padStart(4, '0')}s`;
}


