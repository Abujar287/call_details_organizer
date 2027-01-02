export function normalizeHeaderKey(name: string): string {
  return name.toLowerCase().replace(/[^a-z0-9]/g, '');
}

const MULTI_WS_RE = /\s+/g;
const INVISIBLE_WS_RE = /[\u200B-\u200D\uFEFF]/g;
const NBSP_RE = /\u00A0/g;

/**
 * Strips invisible zero-width characters, normalizes NBSP to space,
 * trims leading/trailing whitespace, and collapses repeated internal whitespace
 * into a single space while preserving legitimate single spaces.
 */
export function normalizeWhitespace(raw: string | null | undefined): string {
  if (raw === null || raw === undefined) return '';
  const s = typeof raw === 'string' ? raw : String(raw);
  const len = s.length;
  if (len === 0) return '';

  // Fast path: check if any trim, double space, tab/newline, NBSP, or zero-width char exists.
  let needsWork = false;
  const first = s.charCodeAt(0);
  const last = s.charCodeAt(len - 1);
  if (
    first <= 32 ||
    first === 160 ||
    first === 0xfeff ||
    (first >= 0x200b && first <= 0x200d) ||
    last <= 32 ||
    last === 160 ||
    last === 0xfeff ||
    (last >= 0x200b && last <= 0x200d)
  ) {
    needsWork = true;
  } else {
    let prevSpace = false;
    for (let i = 0; i < len; i++) {
      const ch = s.charCodeAt(i);
      if (ch === 32) {
        if (prevSpace) {
          needsWork = true;
          break;
        }
        prevSpace = true;
      } else if (
        ch <= 31 ||
        ch === 160 ||
        ch === 0xfeff ||
        (ch >= 0x200b && ch <= 0x200d) ||
        ch >= 127 && /\s/.test(s[i])
      ) {
        needsWork = true;
        break;
      } else {
        prevSpace = false;
      }
    }
  }

  if (!needsWork) return s;
  return s
    .replace(INVISIBLE_WS_RE, '')
    .replace(NBSP_RE, ' ')
    .replace(MULTI_WS_RE, ' ')
    .trim();
}

export function isNullLikeValue(raw: string | number | null | undefined): boolean {
  if (raw === null || raw === undefined) return true;
  if (typeof raw === 'number') return !Number.isFinite(raw);
  const s = raw.trim().toLowerCase();
  return (
    s === '' ||
    s === '-' ||
    s === '--' ||
    s === 'null' ||
    s === 'none' ||
    s === 'nan' ||
    s === 'n/a' ||
    s === 'na' ||
    s === 'nat' ||
    s === 'undefined'
  );
}

/** Returns true if a normalized header key represents the Wrap-Up / Disposition column. */
export function isWrapupOrDispositionKey(key: string): boolean {
  return (
    key === 'wrapupdescription' ||
    key === 'wrapupdesc' ||
    key === 'wrapup' ||
    key === 'disposition'
  );
}

const STANDARD_SCHEMA_HEADER_ALIASES: Record<string, string> = {
  universaldatetime: 'universaldatetime',
  universaldateandtime: 'universaldatetime',
  calldatetime: 'universaldatetime',
  datetime: 'universaldatetime',
  dateandtime: 'universaldatetime',
  hour: 'hour',
  callhour: 'hour',
  hourname: 'hour',
  date: 'date',
  calldate: 'date',
  msisdn: 'msisdn',
  phonenumber: 'msisdn',
  phone: 'msisdn',
  mobile: 'msisdn',
  mobileno: 'msisdn',
  customernumber: 'msisdn',
  customermsisdn: 'msisdn',
  status: 'status',
  callstatus: 'status',
  campaignid: 'campaignid',
  campaigncode: 'campaignid',
  skillname: 'campaignid',
  skill: 'campaignid',
  agentid: 'agentid',
  agentcode: 'agentid',
  agentname: 'agentname',
  agent: 'agentname',
  talktimeinsec: 'talktimeinsec',
  talktimetosec: 'talktimeinsec',
  talktimeinseconds: 'talktimeinsec',
  talktimesec: 'talktimeinsec',
  talktimeseconds: 'talktimeinsec',
  talktimeinsecond: 'talktimeinsec',
  wrapupdescription: 'disposition',
  wrapupdesc: 'disposition',
  wrapup: 'disposition',
  disposition: 'disposition',
  talktimemapping: 'talktimemapping',
  timeperiod: 'timeperiod',
  calltimeperiod: 'timeperiod',
  talktimehis: 'talktimehis',
  talktimehms: 'talktimehis',
  talktimeinhms: 'talktimehis',
  talktimeinhis: 'talktimehis',
  talktime: 'talktimehis',
  leadstatus: 'leadstatus',
  finalcustomerstatus: 'leadstatus',
  finalcustomerstatusdetails: 'leadstatus',
  leadstatusfinal: 'leadstatus',
  lateststatus: 'leadstatus',
  latestleadstatus: 'leadstatus',
  customerstatus: 'leadstatus',
  customerstatusdetails: 'leadstatus',
  final: 'final',
  finalstatus: 'final',
};

/** Canonicalizes a raw column header into its 15-column Call Details schema key. */
export function canonicalizeStandardSchemaKey(rawHeader: string): string {
  const k = normalizeHeaderKey(rawHeader) || rawHeader.toLowerCase().trim();
  if (isWrapupOrDispositionKey(k)) return 'disposition';
  return STANDARD_SCHEMA_HEADER_ALIASES[k] ?? k;
}

function needsFormulaInjectionGuard(str: string): boolean {
  if (str.length === 0) return false;
  const ch = str.charCodeAt(0);
  if (ch === 61 /* = */ || ch === 64 /* @ */ || ch === 9 /* \t */ || ch === 13 /* \r */) {
    return true;
  }
  if (ch === 43 /* + */ || ch === 45 /* - */) {
    // Do not corrupt lone '-' placeholder or valid numeric literals like -42.5 / +5
    if (str.length === 1) return false;
    return !/^[+-]\d+(?:\.\d+)?$/.test(str);
  }
  return false;
}

export function escapeCsvCell(val: string | null | undefined): string {
  if (val === null || val === undefined) return '';
  const raw = typeof val === 'string' ? val : String(val);
  const str = needsFormulaInjectionGuard(raw) ? `'${raw}` : raw;
  const len = str.length;
  let needsQuote = false;
  let hasQuote = false;
  for (let i = 0; i < len; i++) {
    const ch = str.charCodeAt(i);
    if (ch === 34) {
      needsQuote = true;
      hasQuote = true;
      break;
    }
    if (ch === 44 || ch === 10 || ch === 13) {
      needsQuote = true;
    }
  }
  if (!needsQuote) return str;
  return hasQuote ? `"${str.replace(/"/g, '""')}"` : `"${str}"`;
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

export function formatDuration(ms: number): string {
  const safeMs = Math.max(0, ms);
  if (safeMs < 60_000) return `${(safeMs / 1000).toFixed(1)}s`;
  const mins = Math.floor(safeMs / 60_000);
  const remSec = (safeMs - mins * 60_000) / 1000;
  return `${mins}m ${remSec.toFixed(1).padStart(4, '0')}s`;
}

export function formatTalkTimeSeconds(seconds: number): string {
  if (!Number.isFinite(seconds) || seconds <= 0) return '';
  const totalSec = Math.round(seconds);
  if (totalSec <= 0) return '';
  const h = Math.floor(totalSec / 3600);
  const m = Math.floor((totalSec % 3600) / 60);
  const s = totalSec % 60;
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
}

/** Formats non-negative seconds as elapsed HH:MM:SS (preserving 0 -> '00:00:00'). */
export function formatSecondsToElapsedHms(seconds: number): string {
  if (!Number.isFinite(seconds) || seconds < 0) return '';
  const totalSec = Math.round(seconds);
  const h = Math.floor(totalSec / 3600);
  const m = Math.floor((totalSec % 3600) / 60);
  const s = totalSec % 60;
  return `${String(h).padStart(2, '0')}:${String(m).padStart(2, '0')}:${String(s).padStart(2, '0')}`;
}

export function parseDurationToSeconds(raw: string | null | undefined): number {
  if (!raw) return 0;
  const trimmed = raw.trim();
  if (!trimmed) return 0;
  const lower = trimmed.toLowerCase();
  if (lower === '-' || lower === '—' || lower === 'null' || lower === 'n/a' || lower === 'na' || lower === 'none') {
    return 0;
  }
  const direct = Number(trimmed);
  if (Number.isFinite(direct)) return direct;
  if (trimmed.includes(',')) {
    const noComma = Number(trimmed.replace(/,/g, ''));
    if (Number.isFinite(noComma)) return noComma;
  }
  if (trimmed.includes(':')) {
    const parts = trimmed.split(':');
    if (parts.length === 2 || parts.length === 3) {
      let total = 0;
      for (let i = 0; i < parts.length; i++) {
        const p = parts[i].trim();
        if (!p) return NaN;
        const n = Number(p);
        if (!Number.isFinite(n) || n < 0) return NaN;
        total = total * 60 + n;
      }
      return total;
    }
  }
  return NaN;
}

const exportNameCounts = new Map<string, number>();

export function sanitizeExportBaseName(rawName: string): string {
  const withoutExt = rawName.replace(/\.(xlsx|xls|csv)$/i, '').trim();
  const sanitized = withoutExt
    .replace(/[<>:"/\\|?*\u0000-\u001f]+/g, ' ')
    .replace(/\s+/g, ' ')
    .replace(/^[.\s]+|[.\s]+$/g, '')
    .trim();
  return sanitized || 'data';
}

export function sanitizeExportSlug(raw: string, fallback: string): string {
  const cleaned = raw
    .replace(/[<>:"/\\|?*\u0000-\u001f]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
  return cleaned || fallback;
}

export function getUniqueExportName(fileName: string, format: 'csv' | 'xlsx'): string {
  const cleanName = sanitizeExportBaseName(fileName);
  const baseName = cleanName.replace(/\s*\(\d+\)$/, '').trim() || 'data';
  const key = `${baseName.toLowerCase()}.${format}`;

  const count = exportNameCounts.get(key) || 0;
  exportNameCounts.set(key, count + 1);

  if (count === 0) {
    return `${baseName}.${format}`;
  }
  return `${baseName} (${count}).${format}`;
}

const SHORT_MONTH_NAMES = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

export function formatShortUtcDate(ms: number): string {
  const d = new Date(ms);
  const day = d.getUTCDate();
  const mon = SHORT_MONTH_NAMES[d.getUTCMonth()] ?? '';
  const yr = String(d.getUTCFullYear()).slice(-2);
  return `${day} ${mon} ${yr}`;
}

export function formatShortDateRangeLabel(
  minMs: number | null | undefined,
  maxMs: number | null | undefined
): string | null {
  const validMin = minMs != null && Number.isFinite(minMs) && minMs > 0 ? minMs : null;
  const validMax = maxMs != null && Number.isFinite(maxMs) && maxMs > 0 ? maxMs : null;
  if (validMin === null && validMax === null) return null;
  const start = validMin ?? validMax!;
  const end = validMax ?? validMin!;
  const sLabel = formatShortUtcDate(Math.min(start, end));
  const eLabel = formatShortUtcDate(Math.max(start, end));
  return sLabel === eLabel ? sLabel : `${sLabel} - ${eLabel}`;
}

export interface YmdDateParts {
  year: number;
  month: number; // 1-12
  day: number;   // 1-31
}

const ymdPartsCache = new Map<string, YmdDateParts | null>();

export function parseYmdParts(ymd?: string | null): YmdDateParts | null {
  if (!ymd) return null;
  const trimmed = ymd.trim();
  if (!trimmed) return null;
  const cached = ymdPartsCache.get(trimmed);
  if (cached !== undefined) return cached;
  const m = trimmed.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) {
    if (ymdPartsCache.size >= 4096) ymdPartsCache.clear();
    ymdPartsCache.set(trimmed, null);
    return null;
  }
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  if (month < 1 || month > 12 || day < 1 || day > 31 || year < 1900 || year > 2100) {
    if (ymdPartsCache.size >= 4096) ymdPartsCache.clear();
    ymdPartsCache.set(trimmed, null);
    return null;
  }
  const check = new Date(Date.UTC(year, month - 1, day));
  if (
    check.getUTCFullYear() !== year ||
    check.getUTCMonth() !== month - 1 ||
    check.getUTCDate() !== day
  ) {
    if (ymdPartsCache.size >= 4096) ymdPartsCache.clear();
    ymdPartsCache.set(trimmed, null);
    return null;
  }
  const result: YmdDateParts = { year, month, day };
  if (ymdPartsCache.size >= 4096) ymdPartsCache.clear();
  ymdPartsCache.set(trimmed, result);
  return result;
}

export function parseYmdToUtcBounds(
  startYmd?: string | null,
  endYmd?: string | null
): { startDate: string; endDate: string; startMs: number; endMs: number } | null {
  const s = parseYmdParts(startYmd);
  const e = parseYmdParts(endYmd);
  if (!s || !e) return null;

  const sStartMs = Date.UTC(s.year, s.month - 1, s.day, 0, 0, 0, 0);
  const eStartMs = Date.UTC(e.year, e.month - 1, e.day, 0, 0, 0, 0);
  if (sStartMs <= eStartMs) {
    return {
      startDate: startYmd!.trim(),
      endDate: endYmd!.trim(),
      startMs: sStartMs,
      endMs: Date.UTC(e.year, e.month - 1, e.day, 23, 59, 59, 999),
    };
  }
  return {
    startDate: endYmd!.trim(),
    endDate: startYmd!.trim(),
    startMs: eStartMs,
    endMs: Date.UTC(s.year, s.month - 1, s.day, 23, 59, 59, 999),
  };
}

export type CustomerMappingPeriodMode =
  | 'none'
  | 'lastYear'
  | 'thisYear'
  | 'last6Months'
  | 'last3Months'
  | 'last2Months'
  | 'lastMonth'
  | 'monthRange'
  | 'dateRange';

export function formatCustomDateRangeHeaderLabel(
  startYmd?: string | null,
  endYmd?: string | null
): string | null {
  const bounds = parseYmdToUtcBounds(startYmd, endYmd);
  if (!bounds) return null;
  const s = parseYmdParts(bounds.startDate)!;
  const e = parseYmdParts(bounds.endDate)!;
  const sMon = SHORT_MONTH_NAMES[s.month - 1] ?? '';
  const eMon = SHORT_MONTH_NAMES[e.month - 1] ?? '';
  const sYr = String(s.year).slice(-2);
  const eYr = String(e.year).slice(-2);
  if (bounds.startDate === bounds.endDate) {
    return `${s.day} ${sMon} ${sYr}`;
  }
  if (s.year === e.year) {
    return `${s.day} ${sMon} to ${e.day} ${eMon} ${eYr}`;
  }
  return `${s.day} ${sMon} ${sYr} to ${e.day} ${eMon} ${eYr}`;
}

function pad2(n: number): string {
  return String(n).padStart(2, '0');
}

export function getTodayYmd(): string {
  const now = new Date();
  return `${now.getFullYear()}-${pad2(now.getMonth() + 1)}-${pad2(now.getDate())}`;
}

export function normalizeAnchorYmd(anchorMaxYmd?: string | null): string {
  const parsed = parseYmdParts(anchorMaxYmd);
  if (parsed) {
    return `${parsed.year}-${pad2(parsed.month)}-${pad2(parsed.day)}`;
  }
  return getTodayYmd();
}

export function computePresetDateRange(
  mode: 'lastYear' | 'thisYear' | 'last6Months' | 'last3Months' | 'last2Months' | 'lastMonth',
  anchorMaxYmd?: string | null
): { startDate: string; endDate: string } {
  const endDate = normalizeAnchorYmd(anchorMaxYmd);
  const e = parseYmdParts(endDate)!;
  if (mode === 'thisYear') {
    return { startDate: `${e.year}-01-01`, endDate };
  }
  const monthsBack =
    mode === 'lastYear'
      ? 11
      : mode === 'last6Months'
        ? 5
        : mode === 'last3Months'
          ? 2
          : mode === 'last2Months'
            ? 1
            : 0;
  const startUtc = new Date(Date.UTC(e.year, e.month - 1 - monthsBack, 1));
  const startDate = `${startUtc.getUTCFullYear()}-${pad2(startUtc.getUTCMonth() + 1)}-01`;
  return { startDate, endDate };
}

export function parseYmParts(ym?: string | null): { year: number; month: number } | null {
  if (!ym) return null;
  const m = ym.trim().match(/^(\d{4})-(\d{2})$/);
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  if (month < 1 || month > 12) return null;
  return { year, month };
}

export function monthRangeToDateRange(
  startYm?: string | null,
  endYm?: string | null
): { startDate: string; endDate: string } | null {
  const s = parseYmParts(startYm);
  const e = parseYmParts(endYm);
  if (!s || !e) return null;
  const sNum = s.year * 12 + s.month;
  const eNum = e.year * 12 + e.month;
  const first = sNum <= eNum ? s : e;
  const second = sNum <= eNum ? e : s;
  const lastDay = new Date(Date.UTC(second.year, second.month, 0)).getUTCDate();
  return {
    startDate: `${first.year}-${pad2(first.month)}-01`,
    endDate: `${second.year}-${pad2(second.month)}-${pad2(lastDay)}`,
  };
}

export function buildCustomRangeConfig(
  startYmd?: string | null,
  endYmd?: string | null
): {
  startDate: string;
  endDate: string;
  startDateMs: number;
  endDateMs: number;
  label: string;
} | null {
  const bounds = parseYmdToUtcBounds(startYmd, endYmd);
  const label = formatCustomDateRangeHeaderLabel(startYmd, endYmd);
  if (!bounds || !label) return null;
  return {
    startDate: bounds.startDate,
    endDate: bounds.endDate,
    startDateMs: bounds.startMs,
    endDateMs: bounds.endMs,
    label,
  };
}

export function roundProgressPct(value: number, max = 99.99, min = 0): number {
  if (!Number.isFinite(value)) return min;
  const rounded = Math.round(value * 100) / 100;
  return Math.min(max, Math.max(min, rounded));
}

export function formatProgressPct(value?: number | null): string {
  const num = typeof value === 'number' && Number.isFinite(value) ? value : 0;
  const clamped = Math.min(100, Math.max(0, num));
  return `${clamped.toFixed(2)}%`;
}


