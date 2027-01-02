import {
  CellConversionResult,
  ColumnConfig,
  ColumnType,
  CombinedAutoFixOptions,
  DateOutputFormat,
  DurationOutputFormat,
  ErrorHandlingStrategy,
  FileFormatColumnCheck,
  FileFormatReport,
  TimeRuleContext,
  WrapupMapping,
} from '../types/schema';
import {
  canonicalizeStandardSchemaKey,
  formatBytes,
  formatDuration,
  getUniqueExportName,
  isNullLikeValue,
  isWrapupOrDispositionKey,
  normalizeHeaderKey,
  normalizeWhitespace,
} from './formatters';
import { getDefaultWrapupTarget } from './defaultWrapupMapping';
import { isValidNormalizedMsisdn, normalizeValidMsisdn } from './msisdn';
import {
  MONTHS,
  extractDateOnly,
  isBlank,
  normalizeParsedYear,
  pad2,
  parseDateParts,
  parseDatePartsSmart,
  parseYearMonthInts,
  trimFast,
  twoDigitsAt,
  type ParsedDateParts,
} from './dateOnly';
export {
  canonicalizeStandardSchemaKey,
  extractDateOnly,
  formatBytes,
  formatDuration,
  getUniqueExportName,
  isBlank,
  isNullLikeValue,
  isWrapupOrDispositionKey,
  normalizeHeaderKey,
  parseDatePartsSmart,
};

const CURRENCY_PREFIX_RE = /^(?:Rp\.?|IDR|USD|EUR|GBP|SGD|MYR|AUD|CAD|JPY|CNY|INR|CHF|THB|VND|PHP|HKD|KRW|[$€£¥₹₩₱฿])\s*/i;
const CURRENCY_SUFFIX_RE = /\s*(?:IDR|USD|EUR|GBP|SGD|MYR|AUD|CAD|JPY|CNY|INR|CHF|THB|VND|PHP|HKD|KRW|[$€£¥₹₩₱฿])$/i;

const ID_HEADER_HINT_RE = /\b(phone|msisdn|mobile|cell|tel|fax|zip|postal|postcode|nik|ktp|npwp|ssn|ein|iban|bic|swift|sku|upc|ean|barcode|serial|imei|iccid|imsi|card|acct|account|routing|code|id)\b/i;
const DURATION_HEADER_HINT_RE = /\b(duration|dur|talk_?time|elapsed|length|uptime|runtime|call_?len|time_?spent)\b/i;

const TRUTH_VALUES = new Set(['true', '1', 'yes', 'y', 't', 'on']);
const FALSE_VALUES = new Set(['false', '0', 'no', 'n', 'f', 'off']);

const MONTH_YEAR_ONLY_RE =
  /^(?:([A-Za-z]+)[\s._-]+(\d{2}|\d{4})|(\d{4})[-/](0?[1-9]|1[0-2])|(0?[1-9]|1[0-2])[-/](\d{4}))$/;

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

/**
 * Validates an MSISDN via the global shared rule:
 * strip non-digits, 11-digit -> rightmost 10 digits, reject length != 10,
 * require prefix 13–19.
 */
export function isValidMsisdn(raw: string | undefined | null): boolean {
  return isValidNormalizedMsisdn(raw);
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
 *   <= 0/null  -> ""
 */
export function computeTalktimeMapping(talktimeSec: number | null): string {
  if (talktimeSec === null || !Number.isFinite(talktimeSec) || talktimeSec <= 0) {
    return '';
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
  disposition: { type: 'string' },
  talktimemapping: { type: 'talktime_mapping' },
  timeperiod: { type: 'time_period' },
  talktimehis: { type: 'duration', durationFormat: 'HH:mm:ss' },
  leadstatus: { type: 'string' },
  final: { type: 'string' },
};

interface WrapupLookupTables {
  exact: Map<string, string>;
  norm: Map<string, string>;
}

const WRAPUP_MAP_CACHE = new WeakMap<WrapupMapping, WrapupLookupTables | null>();

function getWrapupLookupMap(wrapupMap?: WrapupMapping): WrapupLookupTables | null {
  if (!wrapupMap) return null;
  const cached = WRAPUP_MAP_CACHE.get(wrapupMap);
  if (cached !== undefined) return cached;
  const keys = Object.keys(wrapupMap);
  if (keys.length === 0) {
    WRAPUP_MAP_CACHE.set(wrapupMap, null);
    return null;
  }
  const exact = new Map<string, string>();
  const norm = new Map<string, string>();
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    const v = wrapupMap[k];
    exact.set(k, v);
    const nk = k.trim().replace(/\s+/g, ' ').toLowerCase();
    if (nk && !norm.has(nk)) {
      norm.set(nk, v);
    }
  }
  const tables: WrapupLookupTables = { exact, norm };
  WRAPUP_MAP_CACHE.set(wrapupMap, tables);
  return tables;
}

function lookupWrapupValue(
  tables: WrapupLookupTables | null,
  raw: string
): string | undefined {
  if (tables !== null) {
    const direct = tables.exact.get(raw);
    if (direct !== undefined) return direct;
    if (raw) {
      const nk = raw.trim().replace(/\s+/g, ' ').toLowerCase();
      if (nk) {
        const normHit = tables.norm.get(nk);
        if (normHit !== undefined) return normHit;
      }
    }
  }
  return raw ? getDefaultWrapupTarget(raw) : undefined;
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
  let s = trimFast(input);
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

export function parseDurationSeconds(raw: string, allowRawNumeric: boolean): number | null {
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

const MAX_DATE_PARSE_CACHE_SIZE = 250_000;
const dateParseCache = new Map<string, number>();

export function parseDateTimeTimestampMs(
  raw: string | undefined | null,
  orderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): number {
  if (!raw) return NaN;
  const key = `${raw}|${orderHint}|${expectedMonthKey ?? ''}`;
  const cached = dateParseCache.get(key);
  if (cached !== undefined) return cached;
  const parts = parseDatePartsSmart(raw, orderHint, expectedMonthKey);
  if (!parts) {
    if (dateParseCache.size >= MAX_DATE_PARSE_CACHE_SIZE) dateParseCache.clear();
    dateParseCache.set(key, NaN);
    return NaN;
  }
  const ms = Date.UTC(parts.year, parts.month - 1, parts.day, parts.hour, parts.minute, parts.second);
  if (dateParseCache.size >= MAX_DATE_PARSE_CACHE_SIZE) dateParseCache.clear();
  dateParseCache.set(key, ms);
  return ms;
}

export function formatTimestampUtc(ms: number): string {
  const d = new Date(ms);
  return `${d.getUTCFullYear()}-${pad2(d.getUTCMonth() + 1)}-${pad2(d.getUTCDate())} ${pad2(d.getUTCHours())}:${pad2(d.getUTCMinutes())}:${pad2(d.getUTCSeconds())}`;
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
  let talktimeHisCol: ColumnConfig | null = null;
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
    } else if (!talktimeHisCol && (key === 'talktimehis' || key === 'talktimehms')) {
      talktimeHisCol = col;
    } else if (!statusCol && key === 'status') {
      statusCol = col;
    } else if (
      !wrapupCol &&
      (key === 'wrapupdescription' || key === 'wrapupdesc' || key === 'wrapup' || key === 'disposition')
    ) {
      wrapupCol = col;
    } else if (!periodCol && (key === 'timeperiod' || col.type === 'time_period')) {
      periodCol = col;
    }
  }

  if (!dtCol && !dateCol && !hourCol && !talktimeCol && !talktimeHisCol && !statusCol && !wrapupCol && !periodCol) {
    return null;
  }
  return {
    dtColIndex: dtCol && dtCol.index >= 0 ? dtCol.index : null,
    dtDateOrderHint: dtCol?.dateOrderHint || 'DMY',
    dateColIndex: dateCol && dateCol.index >= 0 ? dateCol.index : null,
    dateDateOrderHint: dateCol?.dateOrderHint || 'DMY',
    hourColIndex: hourCol && hourCol.index >= 0 ? hourCol.index : null,
    talktimeColIndex: talktimeCol && talktimeCol.index >= 0 ? talktimeCol.index : null,
    talktimeHisColIndex: talktimeHisCol && talktimeHisCol.index >= 0 ? talktimeHisCol.index : null,
    statusColIndex: statusCol && statusCol.index >= 0 ? statusCol.index : null,
    wrapupColIndex: wrapupCol && wrapupCol.index >= 0 ? wrapupCol.index : null,
    timePeriodColId: periodCol ? periodCol.id : null,
    expectedMonthKey,
  };
}

function isZeroDurationValue(raw: string | undefined | null): boolean {
  if (isNullLikeValue(raw)) return true;
  const trimmed = raw!.trim();
  const secs = parseDurationSeconds(trimmed, true);
  return secs !== null && secs === 0;
}

export function isNullLikeWrapup(raw: string | undefined | null): boolean {
  if (raw === undefined || raw === null) return true;
  const trimmed = raw.trim();
  if (trimmed === '') return true;
  const lower = trimmed.toLowerCase();
  return lower === 'null' || lower === 'none' || lower === 'nan';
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
function getEffectiveDateOrderForCol(
  col: ColumnConfig | undefined,
  fallbackOrder: 'DMY' | 'MDY',
  isOverridden: boolean
): 'DMY' | 'MDY' {
  if (!isOverridden || !col || col.type !== 'date') return col?.dateOrderHint || fallbackOrder;
  if (col.dateFormat === 'MM/DD/YYYY') return 'MDY';
  if (col.dateFormat === 'DD/MM/YYYY' || col.dateFormat === 'DD-MM-YYYY') return 'DMY';
  return col.dateOrderHint || fallbackOrder;
}

export function evaluateRow(
  srcRow: string[],
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy,
  timeCtx: TimeRuleContext | null,
  wrapupMap?: WrapupMapping,
  autoFix?: CombinedAutoFixOptions,
  overriddenRow?: Record<number, string>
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
  let autoFixHourFromDt = false;
  let autoFixedHourOriginal: string | undefined;
  let effectiveHour: number | null = null;
  let talktimeSec: number | null = null;

  let dtHint: 'DMY' | 'MDY' = timeCtx?.dtDateOrderHint || 'DMY';
  let dateHint: 'DMY' | 'MDY' = timeCtx?.dateDateOrderHint || 'DMY';
  if (overriddenRow && timeCtx) {
    if (timeCtx.dtColIndex !== null && overriddenRow[timeCtx.dtColIndex] !== undefined) {
      const dtCol = columns.find((col) => col.index === timeCtx.dtColIndex);
      dtHint = getEffectiveDateOrderForCol(dtCol, dtHint, true);
    }
    if (timeCtx.dateColIndex !== null && overriddenRow[timeCtx.dateColIndex] !== undefined) {
      const dateCol = columns.find((col) => col.index === timeCtx.dateColIndex);
      dateHint = getEffectiveDateOrderForCol(dateCol, dateHint, true);
    }
  }

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      const rawDt = srcRow[timeCtx.dtColIndex];
      dtParts = parseDatePartsSmart(rawDt, dtHint, expMonthKey);
      if (dtParts) {
        dtDate = `${dtParts.year}-${pad2(dtParts.month)}-${pad2(dtParts.day)}`;
        dtHour = dtParts.hour;
      }
    }
    if (timeCtx.dateColIndex !== null) {
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colDate = extractDateOnly(rawDateCell, dateHint, expMonthKey);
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
        dtHint,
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
    if (autoFix?.fixDateFromUniversal && timeCtx.dateColIndex !== null && dtParts && dtDate) {
      if (dateMismatch || colDate === null) {
        autoFixDateFromDt = true;
        autoFixedOriginalLabel = colDate ?? (srcRow[timeCtx.dateColIndex]?.trim() || '(Empty)');
        colDate = dtDate;
        dateMismatch = false;
      }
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
    if (autoFix?.fixHourFromUniversal && timeCtx.hourColIndex !== null && dtHour !== null) {
      if (hourMismatch || colHour === null) {
        autoFixHourFromDt = true;
        autoFixedHourOriginal =
          colHour !== null
            ? String(colHour)
            : (srcRow[timeCtx.hourColIndex]?.trim() || '(Empty)');
        colHour = dtHour;
        hourMismatch = false;
      }
    }
  }

  const cells: CellConversionResult[] = new Array(columns.length);
  let hasError = false;

  const wrapLookup = getWrapupLookupMap(wrapupMap);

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
        exportValue: mapped === '' ? null : mapped,
        status: mapped === '' ? 'empty' : 'ok',
        original: col.index >= 0 ? (srcRow[col.index] ?? '') : '',
      };
      continue;
    }

    const rawCell = col.index >= 0 ? srcRow[col.index] : '';

    // Rule: Status strictly "Answered" or "-"
    if (timeCtx && col.index === timeCtx.statusColIndex) {
      const trimmedStatus = trimFast(rawCell ?? '').toLowerCase();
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

    // Rule: Talktime_In_Sec is null/blank or 0 -> blank
    if (
      timeCtx &&
      col.index === timeCtx.talktimeColIndex &&
      (isNullLikeValue(rawCell) || (talktimeSec !== null && talktimeSec === 0))
    ) {
      cells[c] = {
        display: '',
        exportValue: null,
        status: 'empty',
        original: rawCell ?? '',
      };
      continue;
    }

    // Rule: Talk Time (H:i:s) is blank when Talktime_In_Sec is 0 or duration itself is 0
    if (
      timeCtx &&
      col.index === timeCtx.talktimeHisColIndex &&
      ((talktimeSec !== null && talktimeSec === 0) || isZeroDurationValue(rawCell))
    ) {
      cells[c] = {
        display: '',
        exportValue: null,
        status: 'empty',
        original: rawCell ?? '',
      };
      continue;
    }

    // Rule: Talktime_In_Sec > 0 & Wrap-up Description is null -> "Wrap-up Missing", then apply Wrap-up mapping
    if (timeCtx && col.index === timeCtx.wrapupColIndex) {
      const isMissingWrapup =
        talktimeSec !== null && talktimeSec > 0 && isNullLikeWrapup(rawCell);
      const baseWrapup = isMissingWrapup ? 'Wrap-up Missing' : (rawCell ?? '');
      const mappedVal = lookupWrapupValue(wrapLookup, baseWrapup);
      const hasMapped = mappedVal !== undefined;

      if (isMissingWrapup || hasMapped) {
        const finalWrapup = hasMapped ? mappedVal! : baseWrapup;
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

    // Auto-fix wrong-month or all-files synced Date column value from Universal_Date_time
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

    // Auto-fix mismatched or invalid Hour column value from Universal_Date_time
    if (timeCtx && col.index === timeCtx.hourColIndex && autoFixHourFromDt && dtHour !== null) {
      const valStr = String(dtHour);
      cells[c] = {
        display: valStr,
        exportValue: col.type === 'integer' ? dtHour : valStr,
        status: 'ok',
        original: rawCell ?? '',
        autoFixedFrom: autoFixedHourOriginal,
      };
      continue;
    }

    const isHourCol =
      timeCtx !== null &&
      col.index === timeCtx.hourColIndex &&
      col.type === 'integer';
    const isHourFromDt =
      isHourCol &&
      timeCtx !== null &&
      timeCtx.dtColIndex !== null &&
      col.index === timeCtx.dtColIndex;

    const isColOverridden = overriddenRow !== undefined && overriddenRow[col.index] !== undefined;
    const base: CellConversionResult =
      isHourCol && !isBlank(rawCell) && colHour !== null
        ? {
            display: String(colHour),
            exportValue: colHour,
            status: 'ok',
            original: rawCell ?? '',
          }
        : isHourFromDt
          ? {
              display: '',
              exportValue: null,
              status: 'empty',
              original: rawCell ?? '',
            }
          : convertCell(rawCell, col, globalStrategy, isColOverridden);

    if (timeCtx && col.index === timeCtx.dateColIndex && dateMismatch && col.type === 'date') {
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

    if (isHourCol && !isHourFromDt && hourMismatch) {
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

    if (base.status === 'error') {
      if (autoFix?.fixTypeErrors === 'null') {
        cells[c] = {
          display: '',
          exportValue: null,
          status: 'ok',
          original: base.original,
          autoFixedFrom: base.original || '(Invalid)',
        };
        continue;
      }
      if (autoFix?.fixTypeErrors === 'zero') {
        cells[c] = {
          display: '0',
          exportValue: 0,
          status: 'ok',
          original: base.original,
          autoFixedFrom: base.original || '(Invalid)',
        };
        continue;
      }
      hasError = true;
    }
    cells[c] = base;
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



/**
 * Zero-allocation display formatter matching `convertCell(rawValue, col, globalStrategy).display` identically.
 */
export function convertCellDisplayOnly(
  rawValue: string | undefined | null,
  col: ColumnConfig,
  globalStrategy: ErrorHandlingStrategy,
  forceErrorStrategy?: ErrorHandlingStrategy,
  isOverridden = false
): string {
  const original = normalizeWhitespace(rawValue);
  if (isBlank(original)) return '';
  if (col.type === 'string') return original;

  const trimmed = trimFast(original);
  const strategy: ErrorHandlingStrategy =
    forceErrorStrategy ?? (col.errorHandling === 'global' ? globalStrategy : col.errorHandling);

  switch (col.type) {
    case 'time_period': {
      const h = extractHourSmart(trimmed, col.dateOrderHint, col.expectedMonthKey);
      return h !== null ? hourToTimePeriod(h) : trimmed;
    }
    case 'talktime_mapping': {
      if (trimmed === '-') {
        return '';
      }
      if (
        trimmed === '30S' ||
        trimmed === '30+ S' ||
        trimmed === '45+ S' ||
        trimmed === '80+ S'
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
      if (normalizeHeaderKey(col.name) === 'msisdn') {
        const mInt = normalizeValidMsisdn(trimmed);
        if (mInt === null) {
          return strategy === 'null' ? '' : strategy === 'zero' ? '0' : '';
        }
        return String(mInt);
      }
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
      const orderHint = getEffectiveDateOrderForCol(col, col.dateOrderHint || 'DMY', isOverridden);
      const parts = parseDatePartsSmart(trimmed, orderHint, col.expectedMonthKey);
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
  timeCtx: TimeRuleContext | null,
  autoFix?: CombinedAutoFixOptions,
  overriddenRow?: Record<number, string>
): boolean {
  let dtParts: ParsedDateParts | null = null;
  let colParts: ParsedDateParts | null = null;
  let autoFixDateFromDt = false;
  let dateMismatch = false;
  let dtHour: number | null = null;
  let colHour: number | null = null;
  let hourMismatch = false;
  let autoFixHourFromDt = false;

  let dtHint: 'DMY' | 'MDY' = timeCtx?.dtDateOrderHint || 'DMY';
  let dateHint: 'DMY' | 'MDY' = timeCtx?.dateDateOrderHint || 'DMY';
  if (overriddenRow && timeCtx) {
    if (timeCtx.dtColIndex !== null && overriddenRow[timeCtx.dtColIndex] !== undefined) {
      const dtCol = columns.find((col) => col.index === timeCtx.dtColIndex);
      dtHint = getEffectiveDateOrderForCol(dtCol, dtHint, true);
    }
    if (timeCtx.dateColIndex !== null && overriddenRow[timeCtx.dateColIndex] !== undefined) {
      const dateCol = columns.find((col) => col.index === timeCtx.dateColIndex);
      dateHint = getEffectiveDateOrderForCol(dateCol, dateHint, true);
    }
  }

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      dtParts = parseDatePartsSmart(srcRow[timeCtx.dtColIndex], dtHint, expMonthKey);
      if (dtParts) dtHour = dtParts.hour;
    }
    if (timeCtx.dateColIndex !== null) {
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colParts = parseDatePartsSmart(rawDateCell, dateHint, expMonthKey);
      if (dtParts) {
        const expYm = parseYearMonthInts(expMonthKey);
        const dtMatchesFile = !expYm || (dtParts.year === expYm.year && dtParts.month === expYm.month);
        const colYm: { year: number; month: number } | null = colParts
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
      if (autoFix?.fixDateFromUniversal && dtParts && (dateMismatch || !colParts)) {
        autoFixDateFromDt = true;
        dateMismatch = false;
      }
    }
    if (dateMismatch) return true;

    if (timeCtx.hourColIndex !== null) {
      colHour = extractHourSmart(
        srcRow[timeCtx.hourColIndex],
        dtHint,
        timeCtx.expectedMonthKey
      );
      if (dtHour !== null && colHour !== null && dtHour !== colHour) {
        hourMismatch = true;
      }
      if (autoFix?.fixHourFromUniversal && dtHour !== null && (hourMismatch || colHour === null)) {
        autoFixHourFromDt = true;
        hourMismatch = false;
      }
    }
    if (hourMismatch) return true;
  }

  if (autoFix?.fixTypeErrors && autoFix.fixTypeErrors !== 'none') {
    return false;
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
      if (col.index === timeCtx.talktimeHisColIndex && isZeroDurationValue(rawCell)) continue;
      if (col.index === timeCtx.wrapupColIndex) continue;
      if (col.index === timeCtx.dateColIndex && autoFixDateFromDt && dtParts) continue;
      if (col.index === timeCtx.hourColIndex && autoFixHourFromDt && dtHour !== null) continue;
    }

    if (isBlank(rawCell)) continue;
    const trimmed = rawCell.trim();

    switch (col.type) {
      case 'duration':
        if (parseDurationSeconds(trimmed, true) === null) return true;
        break;
      case 'integer': {
        if (
          timeCtx &&
          col.index === timeCtx.hourColIndex &&
          (colHour !== null || (timeCtx.dtColIndex !== null && col.index === timeCtx.dtColIndex))
        ) {
          break;
        }
        if (normalizeHeaderKey(col.name) === 'msisdn') {
          if (normalizeValidMsisdn(trimmed) === null) return true;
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
      case 'date': {
        const isOv = overriddenRow !== undefined && overriddenRow[col.index] !== undefined;
        const orderHint = getEffectiveDateOrderForCol(col, col.dateOrderHint || 'DMY', isOv);
        if (!parseDatePartsSmart(trimmed, orderHint, col.expectedMonthKey)) {
          return true;
        }
        break;
      }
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
  wrapupMap?: WrapupMapping,
  autoFix?: CombinedAutoFixOptions,
  overriddenRow?: Record<number, string>
): void {
  let dtParts: ParsedDateParts | null = null;
  let colParts: ParsedDateParts | null = null;
  let dateMismatch = false;
  let autoFixDateFromDt = false;
  let dtHour: number | null = null;
  let colHour: number | null = null;
  let hourMismatch = false;
  let autoFixHourFromDt = false;
  let effectiveHour: number | null = null;
  let talktimeSec: number | null = null;

  let dtHint: 'DMY' | 'MDY' = timeCtx?.dtDateOrderHint || 'DMY';
  let dateHint: 'DMY' | 'MDY' = timeCtx?.dateDateOrderHint || 'DMY';
  if (overriddenRow && timeCtx) {
    if (timeCtx.dtColIndex !== null && overriddenRow[timeCtx.dtColIndex] !== undefined) {
      const dtCol = columns.find((col) => col.index === timeCtx.dtColIndex);
      dtHint = getEffectiveDateOrderForCol(dtCol, dtHint, true);
    }
    if (timeCtx.dateColIndex !== null && overriddenRow[timeCtx.dateColIndex] !== undefined) {
      const dateCol = columns.find((col) => col.index === timeCtx.dateColIndex);
      dateHint = getEffectiveDateOrderForCol(dateCol, dateHint, true);
    }
  }

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      const rawDt = srcRow[timeCtx.dtColIndex];
      dtParts = parseDatePartsSmart(rawDt, dtHint, expMonthKey);
      if (dtParts) {
        dtHour = dtParts.hour;
      }
    }
    if (timeCtx.dateColIndex !== null) {
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colParts = parseDatePartsSmart(rawDateCell, dateHint, expMonthKey);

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
        dtHint,
        timeCtx.expectedMonthKey
      );
    }
    if (timeCtx.talktimeColIndex !== null) {
      const rawTalk = srcRow[timeCtx.talktimeColIndex];
      if (isNullLikeValue(rawTalk)) {
        talktimeSec = 0;
      } else {
        const parsedTalk = parseLocalizedNumber(rawTalk);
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
    if (autoFix?.fixDateFromUniversal && timeCtx.dateColIndex !== null && dtParts) {
      if (dateMismatch || colParts === null) {
        autoFixDateFromDt = true;
        colParts = dtParts;
        dateMismatch = false;
      }
    }
    if (dtHour !== null && colHour !== null) {
      if (dtHour !== colHour) hourMismatch = true;
      effectiveHour = dtHour;
    } else if (dtHour !== null) {
      effectiveHour = dtHour;
    } else if (colHour !== null) {
      effectiveHour = colHour;
    }
    if (autoFix?.fixHourFromUniversal && timeCtx.hourColIndex !== null && dtHour !== null) {
      if (hourMismatch || colHour === null) {
        autoFixHourFromDt = true;
        colHour = dtHour;
        hourMismatch = false;
      }
    }
  }

  const wrapLookup = getWrapupLookupMap(wrapupMap);
  const forceTypeFixStrategy: ErrorHandlingStrategy | undefined =
    autoFix?.fixTypeErrors && autoFix.fixTypeErrors !== 'none' ? autoFix.fixTypeErrors : undefined;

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
      const trimmedStatus = trimFast(rawCell ?? '').toLowerCase();
      outDisplay[c] =
        trimmedStatus === 'answered' || trimmedStatus === 'answer'
          ? 'Answered'
          : '-';
      continue;
    }

    if (
      timeCtx &&
      col.index === timeCtx.talktimeColIndex &&
      (isNullLikeValue(rawCell) || (talktimeSec !== null && talktimeSec === 0))
    ) {
      outDisplay[c] = '';
      continue;
    }

    if (
      timeCtx &&
      col.index === timeCtx.talktimeHisColIndex &&
      ((talktimeSec !== null && talktimeSec === 0) || isZeroDurationValue(rawCell))
    ) {
      outDisplay[c] = '';
      continue;
    }

    if (timeCtx && col.index === timeCtx.wrapupColIndex) {
      const isMissingWrapup =
        talktimeSec !== null && talktimeSec > 0 && isNullLikeWrapup(rawCell);
      const baseWrapup = isMissingWrapup ? 'Wrap-up Missing' : (rawCell ?? '');
      const mappedVal = lookupWrapupValue(wrapLookup, baseWrapup);
      const hasMapped = mappedVal !== undefined;

      if (isMissingWrapup || hasMapped) {
        outDisplay[c] = hasMapped ? mappedVal! : baseWrapup;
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

    if (timeCtx && col.index === timeCtx.hourColIndex && autoFixHourFromDt && dtHour !== null) {
      outDisplay[c] = String(dtHour);
      continue;
    }

    const isHourCol =
      timeCtx !== null &&
      col.index === timeCtx.hourColIndex &&
      col.type === 'integer';
    const isHourFromDt =
      isHourCol &&
      timeCtx !== null &&
      timeCtx.dtColIndex !== null &&
      col.index === timeCtx.dtColIndex;

    if (timeCtx && col.index === timeCtx.dateColIndex && dateMismatch && col.type === 'date') {
      const strategy: ErrorHandlingStrategy =
        col.errorHandling === 'global' ? globalStrategy : col.errorHandling;
      const isColOv = overriddenRow !== undefined && overriddenRow[col.index] !== undefined;
      if (strategy === 'null') outDisplay[c] = '';
      else if (strategy === 'zero') outDisplay[c] = '0';
      else outDisplay[c] = convertCellDisplayOnly(rawCell, col, globalStrategy, forceTypeFixStrategy, isColOv);
      continue;
    }

    if (isHourCol && !isHourFromDt && hourMismatch) {
      const strategy: ErrorHandlingStrategy =
        col.errorHandling === 'global' ? globalStrategy : col.errorHandling;
      const isColOv = overriddenRow !== undefined && overriddenRow[col.index] !== undefined;
      if (strategy === 'null') outDisplay[c] = '';
      else if (strategy === 'zero') outDisplay[c] = '0';
      else if (!isBlank(rawCell) && colHour !== null) {
        outDisplay[c] = String(colHour);
      } else {
        outDisplay[c] = convertCellDisplayOnly(rawCell, col, globalStrategy, forceTypeFixStrategy, isColOv);
      }
      continue;
    }

    if (isHourCol) {
      if (!isBlank(rawCell) && colHour !== null) {
        outDisplay[c] = String(colHour);
        continue;
      }
      if (isHourFromDt) {
        outDisplay[c] = '';
        continue;
      }
    }

    const isColOv = overriddenRow !== undefined && overriddenRow[col.index] !== undefined;
    outDisplay[c] = convertCellDisplayOnly(rawCell, col, globalStrategy, forceTypeFixStrategy, isColOv);
  }
}

export interface ExcelCellObjectLight {
  t: 's' | 'n' | 'b' | 'z';
  v: string | number | boolean;
  z?: string;
}

export interface PreparedExcelColumnMeta {
  col: ColumnConfig;
  isNumericExport: boolean;
  excelNumFmt: string;
  precision: number;
  strategy: ErrorHandlingStrategy;
}

function datePartsToExcelSerial(parts: ParsedDateParts, includeTime: boolean): number {
  const ms = Date.UTC(
    parts.year,
    parts.month - 1,
    parts.day,
    includeTime ? parts.hour : 0,
    includeTime ? parts.minute : 0,
    includeTime ? parts.second : 0
  );
  return ms / 86_400_000 + 25569;
}

function dateFormatIncludesTime(col: ColumnConfig): boolean {
  if (col.dateFormat === 'YYYY-MM-DD HH:mm:ss' || col.dateFormat === 'ISO') return true;
  if (col.dateFormat === 'custom') {
    const p = col.customDateFormat || '';
    return /H|h|m|s/.test(p.replace(/MM/g, ''));
  }
  return false;
}

function getExcelDateNumFmt(col: ColumnConfig): string {
  switch (col.dateFormat) {
    case 'YYYY-MM-DD':
      return 'yyyy-mm-dd';
    case 'YYYY-MM-DD HH:mm:ss':
      return 'yyyy-mm-dd hh:mm:ss';
    case 'DD/MM/YYYY':
      return 'dd/mm/yyyy';
    case 'MM/DD/YYYY':
      return 'mm/dd/yyyy';
    case 'DD-MM-YYYY':
      return 'dd-mm-yyyy';
    case 'ISO':
      return 'yyyy-mm-dd hh:mm:ss';
    case 'custom': {
      const p = (col.customDateFormat || '').trim();
      if (!p) return 'yyyy-mm-dd';
      return p
        .replace(/YYYY/g, 'yyyy')
        .replace(/YY/g, 'yy')
        .replace(/DD/g, 'dd')
        .replace(/HH/g, 'hh')
        .replace(/MM/g, 'mm');
    }
    default:
      return 'yyyy-mm-dd';
  }
}

function getExcelNumberFormatForCol(col: ColumnConfig): string {
  const precision = Math.max(0, Math.min(8, col.decimalPlaces));
  if (col.type === 'integer') return '0';
  if (col.type === 'decimal') return precision > 0 ? `0.${'0'.repeat(precision)}` : '0';
  if (col.type === 'currency') return precision > 0 ? `#,##0.${'0'.repeat(precision)}` : '#,##0';
  if (col.type === 'date') return getExcelDateNumFmt(col);
  if (col.type === 'duration') {
    if (col.durationFormat === 'seconds') return '0';
    return '0.00';
  }
  return '@';
}

function isNumericExportCol(col: ColumnConfig): boolean {
  if (
    col.type === 'integer' ||
    col.type === 'decimal' ||
    col.type === 'currency' ||
    col.type === 'date'
  ) {
    return true;
  }
  if (col.type === 'duration') {
    return (
      col.durationFormat === 'seconds' ||
      col.durationFormat === 'minutes' ||
      col.durationFormat === 'hours'
    );
  }
  return false;
}

export function prepareExcelColumns(
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy
): PreparedExcelColumnMeta[] {
  return columns.map((col) => ({
    col,
    isNumericExport: isNumericExportCol(col),
    excelNumFmt: getExcelNumberFormatForCol(col),
    precision: Math.max(0, Math.min(8, col.decimalPlaces)),
    strategy: col.errorHandling === 'global' ? globalStrategy : col.errorHandling,
  }));
}

/**
 * Direct zero-intermediate-object Excel cell row builder matching `evaluateRow` + `convertRowToExcelCells` identically.
 */
export function evaluateRowToExcelCells(
  srcRow: string[],
  preparedCols: PreparedExcelColumnMeta[],
  timeCtx: TimeRuleContext | null,
  wrapupMap?: WrapupMapping,
  autoFix?: CombinedAutoFixOptions,
  overriddenRow?: Record<number, string>
): ExcelCellObjectLight[] {
  let dtParts: ParsedDateParts | null = null;
  let colParts: ParsedDateParts | null = null;
  let dateMismatch = false;
  let autoFixDateFromDt = false;
  let dtHour: number | null = null;
  let colHour: number | null = null;
  let hourMismatch = false;
  let autoFixHourFromDt = false;
  let effectiveHour: number | null = null;
  let talktimeSec: number | null = null;

  let dtHint: 'DMY' | 'MDY' = timeCtx?.dtDateOrderHint || 'DMY';
  let dateHint: 'DMY' | 'MDY' = timeCtx?.dateDateOrderHint || 'DMY';
  if (overriddenRow && timeCtx) {
    if (timeCtx.dtColIndex !== null && overriddenRow[timeCtx.dtColIndex] !== undefined) {
      const dtMeta = preparedCols.find((m) => m.col.index === timeCtx.dtColIndex);
      dtHint = getEffectiveDateOrderForCol(dtMeta?.col, dtHint, true);
    }
    if (timeCtx.dateColIndex !== null && overriddenRow[timeCtx.dateColIndex] !== undefined) {
      const dateMeta = preparedCols.find((m) => m.col.index === timeCtx.dateColIndex);
      dateHint = getEffectiveDateOrderForCol(dateMeta?.col, dateHint, true);
    }
  }

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      dtParts = parseDatePartsSmart(srcRow[timeCtx.dtColIndex], dtHint, expMonthKey);
      if (dtParts) dtHour = dtParts.hour;
    }
    if (timeCtx.dateColIndex !== null) {
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colParts = parseDatePartsSmart(rawDateCell, dateHint, expMonthKey);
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
        dtHint,
        timeCtx.expectedMonthKey
      );
    }
    if (timeCtx.talktimeColIndex !== null) {
      const rawTalk = srcRow[timeCtx.talktimeColIndex];
      if (isNullLikeValue(rawTalk)) {
        talktimeSec = 0;
      } else {
        const parsedTalk = parseLocalizedNumber(rawTalk);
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
    if (autoFix?.fixDateFromUniversal && timeCtx.dateColIndex !== null && dtParts) {
      if (dateMismatch || colParts === null) {
        autoFixDateFromDt = true;
        colParts = dtParts;
        dateMismatch = false;
      }
    }
    if (dtHour !== null && colHour !== null) {
      if (dtHour !== colHour) hourMismatch = true;
      effectiveHour = dtHour;
    } else if (dtHour !== null) {
      effectiveHour = dtHour;
    } else if (colHour !== null) {
      effectiveHour = colHour;
    }
    if (autoFix?.fixHourFromUniversal && timeCtx.hourColIndex !== null && dtHour !== null) {
      if (hourMismatch || colHour === null) {
        autoFixHourFromDt = true;
        colHour = dtHour;
        hourMismatch = false;
      }
    }
  }

  const wrapLookup = getWrapupLookupMap(wrapupMap);
  const forceTypeFixStrategy: ErrorHandlingStrategy | undefined =
    autoFix?.fixTypeErrors && autoFix.fixTypeErrors !== 'none' ? autoFix.fixTypeErrors : undefined;
  const outRow: ExcelCellObjectLight[] = new Array(preparedCols.length);

  for (let c = 0; c < preparedCols.length; c++) {
    const meta = preparedCols[c];
    const col = meta.col;

    if (col.type === 'time_period') {
      let period: string;
      if (timeCtx && timeCtx.talktimeColIndex !== null) {
        if (talktimeSec !== null && talktimeSec > 0) period = hourToTimePeriod(effectiveHour);
        else if (talktimeSec !== null && talktimeSec < 1) period = 'Dial Only';
        else period = '-';
      } else {
        period = hourToTimePeriod(effectiveHour);
      }
      outRow[c] = { t: 's', v: period, z: '@' };
      continue;
    }

    if (col.type === 'talktime_mapping' && timeCtx && timeCtx.talktimeColIndex !== null) {
      const mapped = computeTalktimeMapping(talktimeSec);
      outRow[c] = mapped === '' ? { t: 'z', v: '' } : { t: 's', v: mapped, z: '@' };
      continue;
    }

    const rawCell = col.index >= 0 ? srcRow[col.index] : '';

    if (timeCtx && col.index === timeCtx.statusColIndex) {
      const trimmedStatus = trimFast(rawCell ?? '').toLowerCase();
      outRow[c] = {
        t: 's',
        v: trimmedStatus === 'answered' || trimmedStatus === 'answer' ? 'Answered' : '-',
        z: '@',
      };
      continue;
    }

    if (
      timeCtx &&
      col.index === timeCtx.talktimeColIndex &&
      (isNullLikeValue(rawCell) || (talktimeSec !== null && talktimeSec === 0))
    ) {
      outRow[c] = { t: 'z', v: '' };
      continue;
    }

    if (
      timeCtx &&
      col.index === timeCtx.talktimeHisColIndex &&
      ((talktimeSec !== null && talktimeSec === 0) || isZeroDurationValue(rawCell))
    ) {
      outRow[c] = { t: 'z', v: '' };
      continue;
    }

    if (timeCtx && col.index === timeCtx.wrapupColIndex) {
      const isMissingWrapup =
        talktimeSec !== null && talktimeSec > 0 && isNullLikeWrapup(rawCell);
      const baseWrapup = isMissingWrapup ? 'Wrap-up Missing' : (rawCell ?? '');
      const mappedVal = lookupWrapupValue(wrapLookup, baseWrapup);
      if (isMissingWrapup || mappedVal !== undefined) {
        const finalWrapup = mappedVal !== undefined ? mappedVal : baseWrapup;
        outRow[c] =
          finalWrapup === ''
            ? { t: 'z', v: '' }
            : { t: 's', v: finalWrapup, z: '@' };
        continue;
      }
    }

    if (timeCtx && col.index === timeCtx.dateColIndex && autoFixDateFromDt && dtParts) {
      if (col.type === 'date') {
        outRow[c] = {
          t: 'n',
          v: datePartsToExcelSerial(dtParts, dateFormatIncludesTime(col)),
          z: meta.excelNumFmt,
        };
      } else {
        outRow[c] = {
          t: 's',
          v: `${dtParts.year}-${pad2(dtParts.month)}-${pad2(dtParts.day)}`,
          z: '@',
        };
      }
      continue;
    }

    if (timeCtx && col.index === timeCtx.hourColIndex && autoFixHourFromDt && dtHour !== null) {
      outRow[c] =
        col.type === 'integer'
          ? { t: 'n', v: dtHour, z: meta.excelNumFmt }
          : { t: 's', v: String(dtHour), z: '@' };
      continue;
    }

    if (timeCtx && col.index === timeCtx.dateColIndex && dateMismatch) {
      if (meta.strategy === 'null') {
        outRow[c] = { t: 'z', v: '' };
        continue;
      }
      if (meta.strategy === 'zero') {
        outRow[c] = { t: 'n', v: 0, z: '0' };
        continue;
      }
    }

    const isHourCol =
      timeCtx !== null &&
      col.index === timeCtx.hourColIndex &&
      col.type === 'integer';
    const isHourFromDt =
      isHourCol &&
      timeCtx !== null &&
      timeCtx.dtColIndex !== null &&
      col.index === timeCtx.dtColIndex;

    if (isHourCol && !isHourFromDt && hourMismatch) {
      if (meta.strategy === 'null') {
        outRow[c] = { t: 'z', v: '' };
        continue;
      }
      if (meta.strategy === 'zero') {
        outRow[c] = { t: 'n', v: 0, z: '0' };
        continue;
      }
    }

    if (isHourCol) {
      if (!isBlank(rawCell) && colHour !== null) {
        outRow[c] = { t: 'n', v: colHour, z: meta.excelNumFmt };
        continue;
      }
      if (isHourFromDt) {
        outRow[c] = { t: 'z', v: '' };
        continue;
      }
    }

    const original = normalizeWhitespace(rawCell);
    if (isBlank(original)) {
      outRow[c] = { t: 'z', v: '' };
      continue;
    }
    if (col.type === 'string') {
      outRow[c] = { t: 's', v: original, z: '@' };
      continue;
    }

    const trimmed = trimFast(original);
    const strat = forceTypeFixStrategy ?? meta.strategy;
    const errorCell = (): ExcelCellObjectLight =>
      strat === 'null'
        ? { t: 'z', v: '' }
        : strat === 'zero'
          ? { t: 'n', v: 0, z: '0' }
          : { t: 's', v: original, z: '@' };

    switch (col.type) {
      case 'talktime_mapping': {
        if (trimmed === '-') {
          outRow[c] = { t: 'z', v: '' };
        } else if (
          trimmed === '30S' ||
          trimmed === '30+ S' ||
          trimmed === '45+ S' ||
          trimmed === '80+ S'
        ) {
          outRow[c] = { t: 's', v: trimmed, z: '@' };
        } else {
          const parsed = parseLocalizedNumber(trimmed);
          const mapped = parsed.valid ? computeTalktimeMapping(parsed.value) : trimmed;
          outRow[c] = mapped === '' ? { t: 'z', v: '' } : { t: 's', v: mapped, z: '@' };
        }
        break;
      }
      case 'duration': {
        const secs = parseDurationSeconds(trimmed, true);
        if (secs === null) {
          outRow[c] = errorCell();
        } else {
          const fmt = formatDurationValue(secs, col.durationFormat);
          outRow[c] = fmt.isNumeric
            ? { t: 'n', v: Number(fmt.exportValue), z: meta.excelNumFmt }
            : { t: 's', v: String(fmt.exportValue), z: '@' };
        }
        break;
      }
      case 'integer': {
        if (normalizeHeaderKey(col.name) === 'msisdn') {
          const mInt = normalizeValidMsisdn(trimmed);
          if (mInt === null) {
            outRow[c] = { t: 'z', v: '' };
          } else {
            outRow[c] = { t: 'n', v: mInt, z: '0' };
          }
          break;
        }
        const parsed = parseLocalizedNumber(trimmed);
        if (!parsed.valid || !parsed.isIntegerToken || !Number.isInteger(parsed.value)) {
          outRow[c] = errorCell();
        } else {
          outRow[c] = { t: 'n', v: Math.trunc(parsed.value), z: meta.excelNumFmt };
        }
        break;
      }
      case 'decimal': {
        const parsed = parseLocalizedNumber(trimmed);
        if (!parsed.valid) {
          outRow[c] = errorCell();
        } else {
          const rounded = Number(parsed.value.toFixed(meta.precision));
          outRow[c] = { t: 'n', v: rounded, z: meta.excelNumFmt };
        }
        break;
      }
      case 'currency': {
        const { cleaned } = stripCurrency(trimmed);
        const parsed = parseLocalizedNumber(cleaned);
        if (!parsed.valid) {
          outRow[c] = errorCell();
        } else {
          const rounded = Number(parsed.value.toFixed(meta.precision));
          outRow[c] = { t: 'n', v: rounded, z: meta.excelNumFmt };
        }
        break;
      }
      case 'boolean': {
        const lower = trimmed.toLowerCase();
        if (TRUTH_VALUES.has(lower)) outRow[c] = { t: 'b', v: true };
        else if (FALSE_VALUES.has(lower)) outRow[c] = { t: 'b', v: false };
        else outRow[c] = errorCell();
        break;
      }
      case 'date': {
        const isColOv = overriddenRow !== undefined && overriddenRow[col.index] !== undefined;
        const orderHint = getEffectiveDateOrderForCol(col, col.dateOrderHint || 'DMY', isColOv);
        const parts = parseDatePartsSmart(trimmed, orderHint, col.expectedMonthKey);
        if (!parts) {
          outRow[c] = errorCell();
        } else {
          outRow[c] = {
            t: 'n',
            v: datePartsToExcelSerial(parts, dateFormatIncludesTime(col)),
            z: meta.excelNumFmt,
          };
        }
        break;
      }
    }
  }

  return outRow;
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
  globalStrategy: ErrorHandlingStrategy,
  isOverridden = false
): CellConversionResult {
  const original = normalizeWhitespace(rawValue);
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
      if (trimmed === '-') {
        return { display: '', exportValue: null, status: 'empty', original };
      }
      if (
        trimmed === '30S' ||
        trimmed === '30+ S' ||
        trimmed === '45+ S' ||
        trimmed === '80+ S'
      ) {
        return { display: trimmed, exportValue: trimmed, status: 'ok', original };
      }
      const parsed = parseLocalizedNumber(trimmed);
      const val = parsed.valid ? computeTalktimeMapping(parsed.value) : trimmed;
      return {
        display: val,
        exportValue: val === '' ? null : val,
        status: val === '' ? 'empty' : 'ok',
        original,
      };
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
      if (normalizeHeaderKey(col.name) === 'msisdn') {
        const mInt = normalizeValidMsisdn(trimmed);
        if (mInt === null) {
          return applyErrorFallback(original, 'Invalid MSISDN (must be 10 digits starting with 13-19)', strategy);
        }
        return { display: String(mInt), exportValue: mInt, status: 'ok', original };
      }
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
      const orderHint = getEffectiveDateOrderForCol(col, col.dateOrderHint || 'DMY', isOverridden);
      const parts = parseDatePartsSmart(
        trimmed,
        orderHint,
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

export function describeColumnTargetFormat(col: ColumnConfig): string {
  switch (col.type) {
    case 'date':
      return col.dateFormat === 'custom'
        ? col.customDateFormat.trim() || 'YYYY-MM-DD'
        : col.dateFormat;
    case 'duration':
      return col.durationFormat;
    case 'integer':
      return 'Integer';
    case 'decimal':
      return `Decimal (${col.decimalPlaces}dp)`;
    case 'currency':
      return `Currency (${col.decimalPlaces}dp)`;
    case 'boolean':
      return 'Boolean';
    case 'time_period':
      return 'Time Period';
    case 'talktime_mapping':
      return 'Talktime Map';
    default:
      return 'Text';
  }
}

export interface RowCellFix {
  colIndex: number;
  colName: string;
  value: string;
  targetFormat: string;
}

/**
 * Computes concrete cell mutations that eliminate every detectable validation/format error
 * on `srcRow` using the active column target formats and error-handling strategy.
 * Guarantees that applying these mutations leaves zero false-positive errors on re-scan.
 */
export function computeRowErrorFixes(
  srcRow: string[],
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy,
  timeCtx: TimeRuleContext | null,
  overriddenRow?: Record<number, string>
): RowCellFix[] {
  const fixes: RowCellFix[] = [];
  const fixedColSet = new Set<number>();

  let dtParts: ParsedDateParts | null = null;
  let colParts: ParsedDateParts | null = null;
  let autoFixDateFromDt = false;
  let dateMismatch = false;
  let dtHour: number | null = null;
  let colHour: number | null = null;
  let hourMismatch = false;

  let dtHint: 'DMY' | 'MDY' = timeCtx?.dtDateOrderHint || 'DMY';
  let dateHint: 'DMY' | 'MDY' = timeCtx?.dateDateOrderHint || 'DMY';
  if (overriddenRow && timeCtx) {
    if (timeCtx.dtColIndex !== null && overriddenRow[timeCtx.dtColIndex] !== undefined) {
      const dtCol = columns.find((c) => c.index === timeCtx.dtColIndex);
      dtHint = getEffectiveDateOrderForCol(dtCol, dtHint, true);
    }
    if (timeCtx.dateColIndex !== null && overriddenRow[timeCtx.dateColIndex] !== undefined) {
      const dateCol = columns.find((c) => c.index === timeCtx.dateColIndex);
      dateHint = getEffectiveDateOrderForCol(dateCol, dateHint, true);
    }
  }

  if (timeCtx) {
    const expMonthKey = timeCtx.expectedMonthKey ?? null;
    if (timeCtx.dtColIndex !== null) {
      dtParts = parseDatePartsSmart(srcRow[timeCtx.dtColIndex], dtHint, expMonthKey);
      if (dtParts) dtHour = dtParts.hour;
    }

    if (timeCtx.dateColIndex !== null) {
      const dateCol = columns.find((c) => c.index === timeCtx.dateColIndex);
      const rawDateCell = srcRow[timeCtx.dateColIndex];
      colParts = parseDatePartsSmart(rawDateCell, dateHint, expMonthKey);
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
          }
        }
        if (!autoFixDateFromDt && colParts) {
          if (
            dtParts.year !== colParts.year ||
            dtParts.month !== colParts.month ||
            dtParts.day !== colParts.day
          ) {
            dateMismatch = true;
          }
        }
        const dateInvalidNonBlank = !isBlank(rawDateCell) && colParts === null;
        if (dateMismatch || dateInvalidNonBlank || autoFixDateFromDt) {
          const formatted =
            dateCol && dateCol.type === 'date'
              ? formatDateParts(dtParts, dateCol.dateFormat, dateCol.customDateFormat)
              : `${dtParts.year}-${pad2(dtParts.month)}-${pad2(dtParts.day)}`;
          if ((rawDateCell ?? '').trim() !== formatted) {
            fixes.push({
              colIndex: timeCtx.dateColIndex,
              colName: dateCol?.name || 'Date',
              value: formatted,
              targetFormat: dateCol ? describeColumnTargetFormat(dateCol) : 'YYYY-MM-DD',
            });
            fixedColSet.add(timeCtx.dateColIndex);
          }
        }
      }
    }

    if (timeCtx.hourColIndex !== null) {
      const hourCol = columns.find((c) => c.index === timeCtx.hourColIndex);
      const rawHourCell = srcRow[timeCtx.hourColIndex];
      colHour = extractHourSmart(rawHourCell, dtHint, timeCtx.expectedMonthKey);
      if (dtHour !== null && colHour !== null && dtHour !== colHour) {
        hourMismatch = true;
      }
      if (dtHour !== null && (hourMismatch || (colHour === null && !isBlank(rawHourCell)))) {
        const formatted = String(dtHour);
        if ((rawHourCell ?? '').trim() !== formatted) {
          fixes.push({
            colIndex: timeCtx.hourColIndex,
            colName: hourCol?.name || 'Hour',
            value: formatted,
            targetFormat: hourCol ? describeColumnTargetFormat(hourCol) : 'Integer',
          });
          fixedColSet.add(timeCtx.hourColIndex);
        }
      }
    }
  }

  for (let c = 0; c < columns.length; c++) {
    const col = columns[c];
    if (
      col.type === 'time_period' ||
      col.type === 'talktime_mapping' ||
      col.type === 'string' ||
      col.index < 0 ||
      fixedColSet.has(col.index)
    ) {
      continue;
    }

    const rawCell = srcRow[col.index];
    if (timeCtx) {
      if (col.index === timeCtx.statusColIndex) continue;
      if (col.index === timeCtx.talktimeColIndex && isNullLikeValue(rawCell)) continue;
      if (col.index === timeCtx.talktimeHisColIndex && isZeroDurationValue(rawCell)) continue;
      if (col.index === timeCtx.wrapupColIndex) continue;
      if (col.index === timeCtx.dateColIndex && autoFixDateFromDt && dtParts) continue;
    }

    if (isBlank(rawCell)) continue;
    const trimmed = rawCell.trim();
    const strategy: ErrorHandlingStrategy =
      col.errorHandling === 'global' ? globalStrategy : col.errorHandling;
    const fallbackZeroOrBlank = strategy === 'zero' ? '0' : '';

    switch (col.type) {
      case 'duration': {
        if (parseDurationSeconds(trimmed, true) === null) {
          fixes.push({
            colIndex: col.index,
            colName: col.name,
            value: fallbackZeroOrBlank,
            targetFormat: describeColumnTargetFormat(col),
          });
        }
        break;
      }
      case 'integer': {
        if (timeCtx && col.index === timeCtx.hourColIndex && colHour !== null) {
          break;
        }
        const parsed = parseLocalizedNumber(trimmed);
        if (!parsed.valid) {
          fixes.push({
            colIndex: col.index,
            colName: col.name,
            value: fallbackZeroOrBlank,
            targetFormat: describeColumnTargetFormat(col),
          });
        } else if (!parsed.isIntegerToken || !Number.isInteger(parsed.value)) {
          const fixedInt =
            strategy === 'null'
              ? ''
              : strategy === 'zero'
                ? '0'
                : String(Math.round(parsed.value));
          fixes.push({
            colIndex: col.index,
            colName: col.name,
            value: fixedInt,
            targetFormat: describeColumnTargetFormat(col),
          });
        }
        break;
      }
      case 'decimal': {
        const parsed = parseLocalizedNumber(trimmed);
        if (!parsed.valid) {
          const precision = Math.max(0, Math.min(8, col.decimalPlaces));
          fixes.push({
            colIndex: col.index,
            colName: col.name,
            value: strategy === 'zero' ? (0).toFixed(precision) : '',
            targetFormat: describeColumnTargetFormat(col),
          });
        }
        break;
      }
      case 'currency': {
        const { cleaned } = stripCurrency(trimmed);
        const parsed = parseLocalizedNumber(cleaned);
        if (!parsed.valid) {
          const precision = Math.max(0, Math.min(8, col.decimalPlaces));
          fixes.push({
            colIndex: col.index,
            colName: col.name,
            value: strategy === 'zero' ? (0).toFixed(precision) : '',
            targetFormat: describeColumnTargetFormat(col),
          });
        }
        break;
      }
      case 'boolean': {
        const lower = trimmed.toLowerCase();
        if (!TRUTH_VALUES.has(lower) && !FALSE_VALUES.has(lower)) {
          fixes.push({
            colIndex: col.index,
            colName: col.name,
            value: strategy === 'zero' ? 'false' : '',
            targetFormat: describeColumnTargetFormat(col),
          });
        }
        break;
      }
      case 'date': {
        const isOv = overriddenRow !== undefined && overriddenRow[col.index] !== undefined;
        const orderHint = getEffectiveDateOrderForCol(col, col.dateOrderHint || 'DMY', isOv);
        if (!parseDatePartsSmart(trimmed, orderHint, col.expectedMonthKey)) {
          // Date columns cannot safely take '0' (would fail re-scan); clear invalid unrecoverable dates to empty.
          fixes.push({
            colIndex: col.index,
            colName: col.name,
            value: '',
            targetFormat: describeColumnTargetFormat(col),
          });
        }
        break;
      }
    }
  }

  return fixes;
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

/**
 * Merges optional user-customized column formatting rules onto a fresh unified header set.
 */
export function buildMergedUnifiedColumns(
  unifiedHeaders: string[],
  sampleRows: string[][],
  fileName: string | undefined,
  applyRules: boolean,
  customColumns?: ColumnConfig[]
): ColumnConfig[] {
  const defaults: ColumnConfig[] = applyRules
    ? createColumnsFromSamples(unifiedHeaders, sampleRows, fileName)
    : unifiedHeaders.map((name, index) => ({
        id: `col-${index}`,
        index,
        name,
        type: 'string',
        inferredType: 'string',
        decimalPlaces: 2,
        dateFormat: 'YYYY-MM-DD',
        customDateFormat: 'YYYY-MM-DD',
        durationFormat: 'HH:mm:ss',
        errorHandling: 'global',
      }));

  if (!customColumns || customColumns.length === 0) {
    return defaults;
  }

  const customByKey = new Map<string, ColumnConfig>();
  for (const col of customColumns) {
    const k = normalizeHeaderKey(col.name) || col.name.toLowerCase();
    if (!customByKey.has(k)) {
      customByKey.set(k, col);
    }
  }

  const merged = defaults.map((def) => {
    const k = normalizeHeaderKey(def.name) || def.name.toLowerCase();
    const custom = customByKey.get(k);
    if (!custom) return def;
    return {
      ...def,
      type: custom.type,
      decimalPlaces: custom.decimalPlaces,
      dateFormat: custom.dateFormat,
      customDateFormat: custom.customDateFormat,
      durationFormat: custom.durationFormat,
      errorHandling: custom.errorHandling,
      currencySymbol: custom.currencySymbol ?? def.currencySymbol,
    };
  });

  // Preserve computed columns explicitly configured by user if not already present
  for (const col of customColumns) {
    if (!col.isComputed && col.index >= 0) continue;
    const k = normalizeHeaderKey(col.name) || col.name.toLowerCase();
    const alreadyPresent = merged.some(
      (m) => (normalizeHeaderKey(m.name) || m.name.toLowerCase()) === k
    );
    if (!alreadyPresent) {
      merged.push({ ...col, index: -1, isComputed: true });
    }
  }

  return merged;
}

const DEFAULT_ORGANIZER_ALIASES: Record<string, string[]> = {
  universaldatetime: ['universaldate', 'datetime', 'dateandtime', 'calldatetime'],
  hour: ['hr', 'callhour', 'hourname'],
  date: ['calldate', 'recorddate'],
  msisdn: ['mobile', 'mobileno', 'phonenumber', 'phone', 'customer'],
  campaignid: ['campaign', 'skillname', 'skill'],
  agentid: ['agentcode'],
  talktimeinsec: ['talktimesec', 'talktimeseconds', 'talktime'],
  disposition: ['wrapupdescription', 'wrapupdesc', 'wrapup'],
  wrapupdescription: ['wrapupdesc', 'wrapup', 'disposition'],
  talktimehis: ['talktimehms', 'duration'],
  leadstatus: [
    'finalcustomerstatus',
    'finalcustomerstatusdetails',
    'customerstatus',
    'customerstatusdetails',
    'leadstatusfinal',
    'lateststatus',
    'latestleadstatus',
  ],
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
    // Apply default mappings first:
    // - Hour / Hour Name <- extracted hour from "Date & Time" (when no dedicated Hour column exists)
    // - Campaign ID <- "Skill Name" (via DEFAULT_ORGANIZER_ALIASES)
    // - Lead Status <- "Final Customer Status" preferred (keeping legacy Lead_Status / Customer Status fallbacks)
    let srcIdx = -1;
    if (field.key === 'leadstatus') {
      const fcs =
        exactIndexByKey.get('finalcustomerstatus') ??
        exactIndexByKey.get('finalcustomerstatusdetails');
      srcIdx = fcs !== undefined ? fcs : findSourceIndex(field.key);
    } else {
      srcIdx = findSourceIndex(field.key);
    }
    if (field.key === 'hour' && srcIdx === -1 && dtIdx >= 0) {
      srcIdx = dtIdx;
    }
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

export function buildDefaultOutputName(sourceName: string, format: 'xlsx' | 'csv'): string {
  const base = sourceName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'converted_data';
  return `${base}.${format}`;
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
  { name: 'Disposition', key: 'disposition', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'talktime_mapping', key: 'talktimemapping', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Time_Period', key: 'timeperiod', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Talk Time (H:i:s)', key: 'talktimehis', expectedTypeLabel: 'duration', kind: 'duration' },
  { name: 'Lead_Status', key: 'leadstatus', expectedTypeLabel: 'str', kind: 'str' },
  { name: 'Final', key: 'final', expectedTypeLabel: 'str', kind: 'str' },
];

const STANDARD_SCHEMA_KEYS = new Set(STANDARD_ORGANIZED_SCHEMA.map((f) => f.key));

/**
 * Registers a header key inside a unifiedKeyMap, aliasing legacy Wrap-up Description
 * header keys to the canonical Disposition column index (and vice-versa).
 */
export function registerUnifiedHeaderKey(
  map: Map<string, number>,
  rawHeader: string,
  index: number
): void {
  const k = normalizeHeaderKey(rawHeader) || rawHeader.toLowerCase();
  if (!map.has(k)) map.set(k, index);
  if (isWrapupOrDispositionKey(k)) {
    for (const alias of ['disposition', 'wrapupdescription', 'wrapupdesc', 'wrapup']) {
      if (!map.has(alias)) map.set(alias, index);
    }
  }
}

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
    const rawK = normalizeHeaderKey(h) || h.toLowerCase();
    const k = isWrapupOrDispositionKey(rawK) ? 'disposition' : rawK;
    if (!seenKeys.has(k)) {
      seenKeys.add(k);
      deduped.push(k === 'disposition' ? 'Disposition' : h);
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
    const rawK = normalizeHeaderKey(h) || h.toLowerCase();
    const k = isWrapupOrDispositionKey(rawK) ? 'disposition' : rawK;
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

const IGNORABLE_AUXILIARY_SCHEMA_KEYS = new Set([
  'sourcefile',
  'rowindex',
  'globalindex',
  'rowno',
  'rownumber',
  'serial',
  'sl',
  'slno',
  'talktimetosec',
  'talktimeinsec',
  'talktimesec',
  'talktimeseconds',
  'talktimemapping',
  'wrapupdescription',
  'wrapupdesc',
  'wrapup',
  'leadstatusfinal',
]);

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
    const rawK = normalizeHeaderKey(h);
    const k = canonicalizeStandardSchemaKey(h);
    const existing = headerByKey.get(k);
    if (!existing || rawK === k) {
      headerByKey.set(k, { header: h, index });
    }
    if (!expectedKeySet.has(k) && !IGNORABLE_AUXILIARY_SCHEMA_KEYS.has(rawK)) {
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
    const found =
      headerByKey.get(field.key) ??
      (field.key === 'hour' ? dtInfo : undefined);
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

    // When Hour is auto-derived from Date & Time, extract hours gracefully (ignoring missing/unparseable values)
    if (field.key === 'hour' && dtInfo && found.index === dtInfo.index) {
      matchedCount++;
      return {
        expectedName: field.name,
        expectedKey: field.key,
        expectedTypeLabel: field.expectedTypeLabel,
        matchedHeader: found.header,
        detectedTypeLabel: 'int',
        status: 'match',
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


