import { extractDateOnly, pad2, parseDatePartsSmart } from './dateOnly';
import { resolveConsolidatedDisposition } from './defaultWrapupMapping';
import {
  escapeCsvCell,
  formatSecondsToElapsedHms,
  normalizeHeaderKey,
  normalizeWhitespace,
  parseDurationToSeconds,
} from './formatters';
import {
  CUSTOMER_STATUS_FALLBACK,
} from './customerSource';
import { MSISDN_HEADER_KEYS, getSheetDenseRows } from './customerSourceShared';
import {
  OLD_CUSTOMER_STATUS_SET,
  canonicalizeCohortOrCreateZeroStatus,
  computeFinalCustomerStatusCategory,
  isExplicitCreateZeroStatus,
  isInternalCreateZeroStatus,
  isOldCustomerStatus,
  resolveSharedFinalCustomerStatus,
} from './leadStatusMapping';
import { normalizeValidMsisdn, normalizeValidMsisdnString } from './msisdn';
import { readSavedWrapupMapping } from './wrapupStorage';

export { formatSecondsToElapsedHms, normalizeWhitespace };

export type TsColumnFormat =
  | 'str'
  | 'int'
  | 'number'
  | 'percentage'
  | 'date'
  | 'datetime64'
  | 'duration'
  | 'currency'
  | 'boolean';

export interface TsColumnFormatConfig {
  name: string;
  normalizedKey: string;
  inferredFormat: TsColumnFormat;
  overrideFormat: TsColumnFormat | null; // null = use inferredFormat (or global default)
}

export type TsFileSkipReason =
  | 'temp_or_hidden'
  | 'unsupported_extension'
  | 'pattern_mismatch'
  | 'invalid_date'
  | 'invalid_date_range'
  | 'before_start_date'
  | 'after_end_date';

export interface TsMatchedFileMetadata {
  fileName: string;
  parsedDate: string; // YYYY-MM-DD
  dateLabel: string; // DD-MMM-YYYY
  rowsParsed: number;
}

export interface DiscoveredTsFile {
  id: string;
  file: File;
  fileName: string;
  relativePath: string;
  parsedDate: string | null; // YYYY-MM-DD
  dateLabel: string | null; // DD-MMM-YYYY
  rawDateSuffix: string | null;
  matchedPattern: boolean;
  inRange: boolean;
  skipReason: TsFileSkipReason | null;
  skipDetail: string | null;
  size: number;
  ext: 'xlsx' | 'xls' | 'csv';
}

export interface MissingTsDateEntry {
  isoDate: string; // YYYY-MM-DD
  dateLabel: string; // DD-MMM-YYYY
}

export interface TsDiscoverySummary {
  totalFiles: number;
  matchedFiles: DiscoveredTsFile[];
  skippedFiles: DiscoveredTsFile[];
  allDiscovered: DiscoveredTsFile[];
  matchedCount: number;
  skippedCount: number;
  skippedByReason: Record<string, number>;
  sampleSkipped: Array<{ fileName: string; reason: string; detail: string }>;
  rangeError: string | null;
  effectiveStartDate: string | null;
  effectiveEndDate: string | null;
  missingDates: MissingTsDateEntry[];
}

export interface TsSheetDiagnostic {
  sheetName: string;
  normalizedKey: string;
  rawRowCount: number;
  skippedEmptyRows: number;
  parsedRowCount: number;
  combinedRowCount: number;
  separatorRowCount?: number;
  sourceFileCount: number;
  isTargetStatusSheet: boolean;
}

export interface CombinedSheetData {
  name: string;
  normalizedKey: string;
  headers: string[];
  rows: string[][];
  rawRowCount: number;
  skippedEmptyRows: number;
  parsedRowCount: number;
  separatorRowCount?: number;
  sourceFileCount: number;
  sourceFileNames: string[];
  sourceFiles: TsMatchedFileMetadata[];
  columns: TsColumnFormatConfig[];
  sampleValues: string[][];
}

export interface TsProcessProgress {
  phase: string;
  fileIndex: number;
  totalFiles: number;
  fileName: string;
  percent: number;
  rowsLoaded: number;
}

export interface TsFileProcessStatus {
  percent: number;
  status: 'pending' | 'processing' | 'done' | 'error' | 'cancelled';
  rows?: number;
  error?: string;
}

export interface TsExportResult {
  exportedRows: number;
  duplicatesRemoved: number;
}

const TS_GLOBAL_FORMAT_STORAGE_KEY = 'ts_call_details_global_formats_v1';

/**
 * Built-in Global / Default Column Format Overrides (matched by normalizeHeaderKey).
 */
export const DEFAULT_GLOBAL_COLUMN_FORMATS: Record<string, TsColumnFormat> = {
  final: 'str',
  finalclassification: 'str',
  finalcustomerclassification: 'str',
  customerclassification: 'str',
  finalcustomerstatus: 'str',
  customerstatus: 'str',
  customerstatusdetails: 'str',
  leadstatus: 'str',
  callstatus: 'str',
  talktimetosec: 'int',
  talktime: 'int',
  shift: 'str',
  team: 'str',
  date: 'date',
  datetime: 'datetime64',
  dateandtime: 'datetime64',
  dateetime: 'datetime64',
  skillname: 'str',
  agentid: 'int',
  agentname: 'str',
  msisdn: 'int',
  ringtime: 'int',
  ringtimehis: 'int',
  ringtimehms: 'int',
  talktimehis: 'duration',
  talktimehms: 'duration',
  talktimemapping: 'str',
  timeperiod: 'str',
  status: 'str',
  disposition: 'str',
  pdstatus: 'str',
  pd: 'str',
  conversionratio: 'percentage',
  leadconversionratio: 'percentage',
  answerratio: 'percentage',
  ansratio: 'percentage',
  convratio: 'percentage',
  hitrate: 'percentage',
  successrate: 'percentage',
  percentage: 'percentage',
  percent: 'percentage',
};

export function isCustomerStatusWiseDetailsSheet(sheetName: string, sheetKey?: string): boolean {
  if (sheetKey && (sheetKey === 'customerstatuswisedetails' || sheetKey === 'customerstatusdetails')) {
    return true;
  }
  const norm = normalizeHeaderKey(sheetName);
  return (
    norm === 'customerstatuswisedetails' ||
    norm === 'customerstatusdetails' ||
    getTargetCustomerStatusPriority(sheetName) >= 4
  );
}

export function renameCustomerStatusDetailsHeader(rawHeader: string): string {
  const trimmed = rawHeader.trim();
  const lower = trimmed.toLowerCase();
  const norm = normalizeHeaderKey(trimmed);

  // 1. Final_customer_status / customer_status / customer_status_details -> Final Customer Status
  if (
    norm === 'finalcustomerstatus' ||
    norm === 'customerstatus' ||
    norm === 'customerstatusdetails' ||
    norm === 'customerstatusdetail' ||
    norm === 'customerstatuswise' ||
    lower === 'final_customer_status' ||
    lower === 'final customer status' ||
    lower === 'customer_status' ||
    lower === 'customer status' ||
    lower === 'customer_status_details' ||
    lower === 'customer status details' ||
    lower === 'customer_status_detail' ||
    lower === 'customer status detail' ||
    lower === 'customer_status_wise' ||
    lower === 'customer status wise'
  ) {
    return 'Final Customer Status';
  }

  // 2. call_status -> Call Status
  if (
    norm === 'callstatus' ||
    lower === 'call_status' ||
    lower === 'call status'
  ) {
    return 'Call Status';
  }

  // 3. Talk_time_to_sec -> Talktime (checked before Talk Time)
  if (
    norm === 'talktimetosec' ||
    norm === 'talktimeinsec' ||
    norm === 'talktimesec' ||
    norm === 'talktimeinseconds' ||
    lower === 'talk_time_to_sec' ||
    lower === 'talk time to sec' ||
    lower === 'talktime' ||
    (lower.includes('talk') && (lower.includes('sec') || lower.includes('second')))
  ) {
    return 'Talktime';
  }

  // 4. Shift -> Shift
  if (norm === 'shift' || lower === 'shift') {
    return 'Shift';
  }

  // 5. Team -> Team
  if (norm === 'team' || lower === 'team') {
    return 'Team';
  }

  // 7. DateTime -> Date&Time (checked before Date so Date doesn't match DateTime)
  if (
    norm === 'datetime' ||
    norm === 'dateandtime' ||
    norm === 'dateetime' ||
    norm === 'calldatetime' ||
    norm === 'universaldatetime' ||
    lower === 'datetime' ||
    lower === 'date&time' ||
    lower === 'date time' ||
    lower === 'date_time'
  ) {
    return 'Date&Time';
  }

  // 6. Date -> Date
  if (
    norm === 'date' ||
    norm === 'calldate' ||
    lower === 'date' ||
    lower === 'call date' ||
    lower === 'call_date'
  ) {
    return 'Date';
  }

  // 8. Skill Name -> Skill Name
  if (
    norm === 'skillname' ||
    norm === 'skill' ||
    lower === 'skill name' ||
    lower === 'skill_name'
  ) {
    return 'Skill Name';
  }

  // 9. Agent Id -> Agent Id
  if (
    norm === 'agentid' ||
    norm === 'agentcode' ||
    lower === 'agent id' ||
    lower === 'agent_id' ||
    lower === 'agentid'
  ) {
    return 'Agent Id';
  }

  // 10. Agent Name -> Agent Name
  if (
    norm === 'agentname' ||
    norm === 'agent' ||
    lower === 'agent name' ||
    lower === 'agent_name' ||
    lower === 'agentname'
  ) {
    return 'Agent Name';
  }

  // 11. MSISDN -> MSISDN
  if (
    norm === 'msisdn' ||
    norm === 'phonenumber' ||
    norm === 'phone' ||
    norm === 'mobile' ||
    norm === 'mobileno' ||
    norm === 'customernumber' ||
    norm === 'customermsisdn' ||
    lower === 'msisdn'
  ) {
    return 'MSISDN';
  }

  // 12. Ring Time -> Ring Time (H:i:s)
  if (
    norm === 'ringtime' ||
    norm === 'ringtimehis' ||
    norm === 'ringtimehms' ||
    lower === 'ring time' ||
    lower === 'ring_time' ||
    lower === 'ring time (h:i:s)'
  ) {
    return 'Ring Time (H:i:s)';
  }

  // 13. Talk Time -> Talk Time (H:i:s)
  if (
    norm === 'talktime' ||
    norm === 'talktimehis' ||
    norm === 'talktimehms' ||
    lower === 'talk time' ||
    lower === 'talk_time' ||
    lower === 'talk time (h:i:s)'
  ) {
    return 'Talk Time (H:i:s)';
  }

  // 16. PD_Status -> PD (checked before general status)
  if (
    norm === 'pdstatus' ||
    norm === 'pd' ||
    lower === 'pd_status' ||
    lower === 'pd status' ||
    lower === 'pd'
  ) {
    return 'PD';
  }

  // 14. Status -> Status (only pure Status)
  if (norm === 'status' || lower === 'status') {
    return 'Status';
  }

  // 15. Disposition -> Disposition
  if (
    norm === 'disposition' ||
    norm === 'wrapup' ||
    norm === 'wrapupdesc' ||
    norm === 'wrapupdescription' ||
    lower === 'disposition' ||
    lower === 'wrap up' ||
    lower === 'wrapup' ||
    lower === 'wrapup description'
  ) {
    return 'Disposition';
  }

  // 0. Final -> Final
  if (norm === 'final' || lower === 'final') {
    return 'Final';
  }

  // Unmapped columns left unchanged
  return trimmed;
}

export { OLD_CUSTOMER_STATUS_SET, computeFinalCustomerStatusCategory };

function isCustomerOrLeadStatusHeader(rawHeader: string): boolean {
  const norm = normalizeHeaderKey(rawHeader);
  const lower = rawHeader.trim().toLowerCase();
  return (
    norm === 'customerstatus' ||
    norm === 'finalcustomerstatus' ||
    norm === 'customerstatusdetails' ||
    norm === 'customerstatusdetail' ||
    norm === 'customerstatuswise' ||
    norm === 'statusdetails' ||
    norm === 'leadstatus' ||
    norm === 'leadstatusfinal' ||
    norm === 'latestleadstatus' ||
    lower === 'customer_status' ||
    lower === 'final_customer_status' ||
    lower === 'customer status' ||
    lower === 'final customer status' ||
    lower === 'customer_status_details' ||
    lower === 'customer status details' ||
    lower === 'customer_status_detail' ||
    lower === 'customer status detail' ||
    lower === 'customer_status_wise' ||
    lower === 'customer status wise' ||
    lower === 'status_details' ||
    lower === 'status details' ||
    lower === 'lead_status' ||
    lower === 'lead status'
  );
}

function isFinalClassificationHeader(rawHeader: string): boolean {
  const norm = normalizeHeaderKey(rawHeader);
  const lower = rawHeader.trim().toLowerCase();
  return (
    norm === 'final' ||
    norm === 'finalclassification' ||
    norm === 'finalcustomerclassification' ||
    norm === 'customerclassification' ||
    lower === 'final' ||
    lower === 'final classification' ||
    lower === 'final_classification' ||
    lower === 'final customer classification' ||
    lower === 'final_customer_classification' ||
    lower === 'customer classification' ||
    lower === 'customer_classification'
  );
}

function findAllCustomerStatusColIndices(headers: string[]): number[] {
  const indices: number[] = [];
  for (let c = 0; c < headers.length; c++) {
    if (isCustomerOrLeadStatusHeader(headers[c])) {
      indices.push(c);
    }
  }
  return indices;
}

const ENGLISH_MONTH_TOKEN =
  '(?:jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|june?|july?|aug(?:ust)?|sep(?:t(?:ember)?)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)';
const BANGLA_MONTH_TOKEN =
  '(?:জানুয়ারি|জানুয়ারী|জানুয়ারী|ফেব্রুয়ারি|ফেব্রুয়ারী|ফেব্রুয়ারী|মার্চ|এপ্রিল|মে|জুন|জুলাই|আগস্ট|আগষ্ট|সেপ্টেম্বর|অক্টোবর|নভেম্বর|ডিসেম্বর|বৈশাখ|জ্যৈষ্ঠ|আষাঢ়|আষাঢ়|শ্রাবণ|ভাদ্র|আশ্বিন|কার্তিক|অগ্রহায়ণ|অগ্রহায়ন|পৌষ|মাঘ|ফাল্গুন|চৈত্র)';
const STATUS_MONTH_SUFFIX_RE = new RegExp(
  `(?:^|[\\s\\-_/,\\(\\[])(?:${ENGLISH_MONTH_TOKEN}|${BANGLA_MONTH_TOKEN})(?:\\s*['’\\-_/]?\\s*(?:20\\d{2}|19\\d{2}|\\d{2}|[০-৯]{2,4}))?(?=$|[\\s\\-_/,\\)\\]])`,
  'giu'
);

const STATUS_MONTH_STRIP_CACHE_MAX = 8192;
const statusMonthStripCache = new Map<string, string>();

/**
 * Removes embedded English or Bangla month names (and optional attached years)
 * from status-wise labels/categories while preserving clean normalized text,
 * fallback `'Created=0'`, and exact cohort/classification names.
 */
export function stripMonthNamesFromStatusLabel(raw: string): string {
  if (!raw) return '';
  const cached = statusMonthStripCache.get(raw);
  if (cached !== undefined) return cached;

  const normalized = normalizeWhitespace(raw);
  if (!normalized) {
    if (statusMonthStripCache.size < STATUS_MONTH_STRIP_CACHE_MAX) {
      statusMonthStripCache.set(raw, '');
    }
    return '';
  }
  const lower = normalized.toLowerCase();
  if (isInternalCreateZeroStatus(normalized)) {
    const out = 'Created=0';
    if (statusMonthStripCache.size < STATUS_MONTH_STRIP_CACHE_MAX) {
      statusMonthStripCache.set(raw, out);
    }
    return out;
  }
  if (
    lower === 'old customer' ||
    lower === 'acquisition customer' ||
    OLD_CUSTOMER_STATUS_SET.has(lower) ||
    isOldCustomerStatus(normalized)
  ) {
    const out =
      lower === 'old customer' || lower === 'acquisition customer'
        ? normalized
        : canonicalizeCohortOrCreateZeroStatus(normalized);
    if (statusMonthStripCache.size < STATUS_MONTH_STRIP_CACHE_MAX) {
      statusMonthStripCache.set(raw, out);
    }
    return out;
  }

  let cleaned = normalized;
  for (let pass = 0; pass < 3; pass++) {
    const next = cleaned.replace(STATUS_MONTH_SUFFIX_RE, ' ');
    if (next === cleaned) break;
    cleaned = next;
  }
  cleaned = cleaned
    .replace(/\(\s*\)|\[\s*\]/g, ' ')
    .replace(/(?:^[\s\-_/,:]+|[\s\-_/,:]+$)/g, '')
    .replace(/\s+/g, ' ')
    .trim();

  const out = cleaned || normalized;
  if (statusMonthStripCache.size < STATUS_MONTH_STRIP_CACHE_MAX) {
    statusMonthStripCache.set(raw, out);
  }
  return out;
}

/**
 * Normalizes '80+ S AQN', '45+ S AQN', and 'New Reg' (including combined/variant forms)
 * to '80+ S AQN New Reg'.
 */
export function normalizeAqnNewRegLabel(raw: string): string {
  if (!raw) return '';
  const stripped = stripMonthNamesFromStatusLabel(raw);
  const normalized = normalizeWhitespace(stripped);
  const low = normalized.toLowerCase().replace(/\s+/g, ' ').trim();

  const has80 = low.includes('80+ s aqn');
  const has45 = low.includes('45+ s aqn');
  const hasNewReg = low.includes('new reg') || low.includes('new registration') || low === 'new reg';

  const isTargetMatch =
    (has80 && has45) ||
    (has45 && hasNewReg) ||
    (has80 && hasNewReg) ||
    low === 'new reg' ||
    low === 'new registration' ||
    low.includes('80+ s aqn 45+ s aqn new reg');

  if (isTargetMatch) {
    return '80+ S AQN New Reg';
  }
  return stripped;
}

function isDuplicateCustomerStatusHeader(rawHeader: string): boolean {
  const norm = normalizeHeaderKey(rawHeader);
  return (
    norm === 'customerstatus' ||
    norm === 'customerstatusdetails' ||
    norm === 'customerstatusdetail' ||
    norm === 'customerstatuswise' ||
    norm === 'finalcustomerstatus'
  );
}

function isStatusWiseSheetNameOrKey(sheetName: string, sheetKey?: string): boolean {
  const k = sheetKey ? normalizeHeaderKey(sheetKey) : normalizeHeaderKey(sheetName);
  const n = normalizeHeaderKey(sheetName);
  return (
    k === 'customerstatuswisedetails' ||
    k === 'customerstatuswiseorder' ||
    k === 'previousdaycalldetails' ||
    k === 'statuswisesummary' ||
    k.includes('statuswise') ||
    n.includes('statuswise')
  );
}

function normalizeStatusWiseLabelsInSheet(
  sheetName: string,
  sheetKey: string,
  headers: string[],
  rows: string[][],
  sampleValues: string[][]
): void {
  if (!isStatusWiseSheetNameOrKey(sheetName, sheetKey)) return;
  const targetCols: number[] = [];
  for (let c = 0; c < headers.length; c++) {
    const h = headers[c];
    const norm = normalizeHeaderKey(h);
    if (
      isCustomerOrLeadStatusHeader(h) ||
      norm === 'status' ||
      norm === 'category' ||
      norm === 'label' ||
      norm === 'statusname' ||
      norm === 'statuslabel' ||
      norm === 'rowlabels'
    ) {
      targetCols.push(c);
    }
  }
  if (targetCols.length === 0) return;

  const isStatusWiseSummary =
    sheetKey === 'statuswisesummary' ||
    normalizeHeaderKey(sheetName).includes('statuswisesummary') ||
    (isSummarySheetName(sheetName) && normalizeHeaderKey(sheetName).includes('status'));

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row || isBlankRow(row)) continue;
    for (let i = 0; i < targetCols.length; i++) {
      const c = targetCols[i];
      const cur = row[c] ?? '';
      if (!cur) continue;
      const stripped = stripMonthNamesFromStatusLabel(cur);
      const normalized = isStatusWiseSummary ? normalizeAqnNewRegLabel(stripped) : stripped;
      if (normalized !== cur) {
        row[c] = normalized;
      }
    }
  }

  for (let i = 0; i < targetCols.length; i++) {
    const c = targetCols[i];
    const samples: string[] = [];
    for (let r = 0; r < rows.length && samples.length < 300; r++) {
      const v = (rows[r]?.[c] ?? '').trim();
      if (v) samples.push(v);
    }
    sampleValues[c] = samples;
  }
}

/**
 * Aggregates status_wise_summary rows by `${normalizedDate}__${normalizedStatus}`:
 * - Sums all numeric count columns.
 * - Recomputes derived ratios (Ans_Ratio, Conversion_Ratio, Dialed_Per_Order, Ans_Per_Order) after summation.
 */
function aggregateStatusWiseSummaryRows(headers: string[], rows: string[][]): string[][] {
  const dateColIdx = headers.findIndex((h) => {
    const norm = normalizeHeaderKey(h);
    return norm === 'date' || norm === 'calldate' || norm.includes('date');
  });

  const statusColIdx = headers.findIndex((h) => {
    const norm = normalizeHeaderKey(h);
    return (
      isCustomerOrLeadStatusHeader(h) ||
      norm === 'customerstatusdetails' ||
      norm === 'customerstatus' ||
      norm === 'finalcustomerstatus' ||
      norm === 'status' ||
      norm === 'statusname' ||
      norm === 'statuslabel'
    );
  });

  if (dateColIdx < 0 || statusColIdx < 0 || rows.length === 0) {
    return rows;
  }

  let dialedIdx = -1;
  let ansIdx = -1;
  let orderIdx = -1;

  for (let c = 0; c < headers.length; c++) {
    const normH = normalizeHeaderKey(headers[c]);
    if (normH === 'dialed' || normH === 'totaldialed' || normH === 'calls') dialedIdx = c;
    if (normH === 'ans' || normH === 'answered' || normH === 'connected') ansIdx = c;
    if (normH === 'totalordercount' || normH === 'ordercount' || normH === 'orders' || normH === 'totalorders') orderIdx = c;
  }

  const groupMap = new Map<string, {
    firstRow: string[];
    sums: Map<number, number>;
    count: number;
  }>();

  const normalizeGroupDate = (raw: string): string => {
    const trimmed = (raw ?? '').trim();
    if (!trimmed) return '';
    const iso = normalizeIsoDateInput(trimmed);
    if (iso) return iso;
    const parts = parseDatePartsSmart(trimmed);
    if (parts) {
      return `${parts.year}-${pad2(parts.month)}-${pad2(parts.day)}`;
    }
    return trimmed.toLowerCase();
  };

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row || isBlankRow(row)) continue;

    const rawDate = row[dateColIdx] ?? '';
    const rawStatus = row[statusColIdx] ?? '';
    const normDate = normalizeGroupDate(rawDate);
    const normStatus = normalizeAqnNewRegLabel(rawStatus).toLowerCase().replace(/\s+/g, ' ').trim();

    const groupKey = `${normDate}__${normStatus}`;

    let grp = groupMap.get(groupKey);
    if (!grp) {
      grp = {
        firstRow: [...row],
        sums: new Map<number, number>(),
        count: 0,
      };
      groupMap.set(groupKey, grp);
    }
    grp.count++;

    for (let c = 0; c < headers.length; c++) {
      if (c === dateColIdx || c === statusColIdx) continue;
      const val = row[c] ?? '';
      const normH = normalizeHeaderKey(headers[c]);
      const isRatioCol = /(ratio|percent|percentage|pct|perorder|dialedperorder|ansperorder)/i.test(normH);

      if (!isRatioCol) {
        const num = parseFloat(val.replace(/,/g, '')) || 0;
        const curSum = grp.sums.get(c) ?? 0;
        grp.sums.set(c, curSum + num);
      }
    }
  }

  const aggregatedRows: string[][] = [];

  for (const grp of groupMap.values()) {
    const outRow = [...grp.firstRow];
    if (statusColIdx >= 0) {
      outRow[statusColIdx] = normalizeAqnNewRegLabel(outRow[statusColIdx] ?? '');
    }

    for (const [c, sumVal] of grp.sums.entries()) {
      const orig = outRow[c] ?? '';
      if (Number.isInteger(parseFloat(orig))) {
        outRow[c] = String(Math.round(sumVal));
      } else {
        outRow[c] = String(sumVal);
      }
    }

    const dialedVal = dialedIdx >= 0 ? (grp.sums.get(dialedIdx) ?? (parseFloat(outRow[dialedIdx]?.replace(/,/g, '')) || 0)) : 0;
    const ansVal = ansIdx >= 0 ? (grp.sums.get(ansIdx) ?? (parseFloat(outRow[ansIdx]?.replace(/,/g, '')) || 0)) : 0;
    const orderVal = orderIdx >= 0 ? (grp.sums.get(orderIdx) ?? (parseFloat(outRow[orderIdx]?.replace(/,/g, '')) || 0)) : 0;

    for (let c = 0; c < headers.length; c++) {
      const normH = normalizeHeaderKey(headers[c]);
      if (normH.includes('ansratio') || normH.includes('answerratio') || normH.includes('ans_ratio')) {
        const ratio = dialedVal > 0 ? ansVal / dialedVal : 0;
        outRow[c] = ratio.toFixed(4);
      } else if (normH.includes('conversionratio') || normH.includes('convratio') || normH.includes('conversion_ratio')) {
        const ratio = ansVal > 0 ? orderVal / ansVal : 0;
        outRow[c] = ratio.toFixed(4);
      } else if (normH.includes('dialedperorder') || normH.includes('dialed_per_order')) {
        const ratio = orderVal > 0 ? dialedVal / orderVal : 0;
        outRow[c] = ratio.toFixed(2);
      } else if (normH.includes('ansperorder') || normH.includes('ans_per_order')) {
        const ratio = orderVal > 0 ? ansVal / orderVal : 0;
        outRow[c] = ratio.toFixed(2);
      }
    }

    aggregatedRows.push(outRow);
  }

  return aggregatedRows;
}

function findFinalCustomerStatusColIndex(headers: string[]): number {
  const exactIdx = headers.findIndex((h) => {
    const norm = normalizeHeaderKey(h);
    return norm === 'finalcustomerstatus';
  });
  if (exactIdx >= 0) return exactIdx;
  const detailsIdx = headers.findIndex((h) => {
    const norm = normalizeHeaderKey(h);
    return norm === 'customerstatusdetails';
  });
  if (detailsIdx >= 0) return detailsIdx;
  return headers.findIndex((h) => {
    const norm = normalizeHeaderKey(h);
    return norm === 'customerstatus';
  });
}

/**
 * Syncs any final/classification columns (`Final`, `Final Classification`, etc.)
 * to `'Old Customer'` vs `'Acquisition Customer'` based on the resolved status.
 */
function syncFinalClassificationColumns(
  headers: string[],
  rows: string[][],
  sampleValues: string[][],
  statusColIdx: number,
  fallback = CUSTOMER_STATUS_FALLBACK
): void {
  const finalCols: number[] = [];
  for (let c = 0; c < headers.length; c++) {
    if (isFinalClassificationHeader(headers[c])) {
      finalCols.push(c);
    }
  }
  if (finalCols.length === 0) return;

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row || isBlankRow(row)) continue;
    const rawStatus = statusColIdx >= 0 ? normalizeWhitespace(row[statusColIdx] ?? '') : '';
    const effective = rawStatus || fallback;
    const classified = computeFinalCustomerStatusCategory(effective);
    for (let i = 0; i < finalCols.length; i++) {
      row[finalCols[i]] = classified;
    }
  }
  for (let i = 0; i < finalCols.length; i++) {
    const fc = finalCols[i];
    sampleValues[fc] = ['Old Customer', 'Acquisition Customer'];
  }
}

/**
 * Cross-checks every row's MSISDN against the shared Customer Mapping Data lookup
 * (All City Cold priority > Main Cohort fallback) and populates ALL matching
 * customer/lead status columns plus any final classification columns.
 * Unmatched MSISDNs receive fallback `'Created=0'`.
 */
export function applyCustomerStatusCrossCheck(
  headers: string[],
  rows: string[][],
  sampleValues: string[][],
  lookup: Map<number, string>,
  fallback = CUSTOMER_STATUS_FALLBACK,
  createIfMissing = false,
  allCityColdLookup?: Map<number, string> | null
): number {
  const msisdnColIdx = headers.findIndex(isMsisdnHeader);
  if (msisdnColIdx < 0) return -1;

  const hasColdLookup = Boolean(allCityColdLookup && allCityColdLookup.size > 0);
  const hasMappedLookup = Boolean((lookup && lookup.size > 0) || hasColdLookup);

  let statusColIdxs = findAllCustomerStatusColIndices(headers);
  if (statusColIdxs.length === 0) {
    if (!createIfMissing) {
      // Even without a status column, still refresh any existing final classification columns
      const hasFinalCol = headers.some(isFinalClassificationHeader);
      if (hasFinalCol) {
        const finalCols = headers
          .map((h, i) => (isFinalClassificationHeader(h) ? i : -1))
          .filter((i) => i >= 0);
        for (let r = 0; r < rows.length; r++) {
          const row = rows[r];
          if (!row || isBlankRow(row)) continue;
          const mInt = normalizeValidMsisdn(row[msisdnColIdx] ?? '');
          let rawStatus = fallback;
          if (mInt !== null) {
            if (hasColdLookup && allCityColdLookup!.has(mInt)) {
              rawStatus = normalizeWhitespace(allCityColdLookup!.get(mInt) ?? '') || fallback;
            } else if (lookup && lookup.has(mInt)) {
              rawStatus = normalizeWhitespace(lookup.get(mInt) ?? '') || fallback;
            }
          }
          const nextStatus = stripMonthNamesFromStatusLabel(rawStatus) || fallback;
          const classified = computeFinalCustomerStatusCategory(nextStatus);
          for (let i = 0; i < finalCols.length; i++) {
            row[finalCols[i]] = classified;
          }
        }
        for (let i = 0; i < finalCols.length; i++) {
          sampleValues[finalCols[i]] = ['Old Customer', 'Acquisition Customer'];
        }
      }
      return -1;
    }
    const newIdx = headers.length;
    headers.push('Final Customer Status');
    sampleValues.push([]);
    for (let r = 0; r < rows.length; r++) {
      rows[r].push('');
    }
    statusColIdxs = [newIdx];
  }

  const finalCols = headers
    .map((h, i) => (isFinalClassificationHeader(h) ? i : -1))
    .filter((i) => i >= 0);

  const samples: string[] = [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row || isBlankRow(row)) continue;
    const existingStatuses: string[] = [];
    for (let i = 0; i < statusColIdxs.length; i++) {
      existingStatuses.push(row[statusColIdxs[i]] ?? '');
    }
    const mInt = normalizeValidMsisdn(row[msisdnColIdx] ?? '');
    const outcome = resolveSharedFinalCustomerStatus({
      existingStatuses,
      hasMappedLookup,
      lookupMapped: hasMappedLookup
        ? () => {
            if (mInt !== null && lookup && lookup.has(mInt)) {
              const mapped = normalizeWhitespace(lookup.get(mInt) ?? '');
              return { found: Boolean(mapped), status: mapped || fallback };
            }
            return { found: false, status: fallback };
          }
        : undefined,
      lookupAllCityCold: hasColdLookup
        ? () => {
            if (mInt !== null && allCityColdLookup!.has(mInt)) {
              const lead = normalizeWhitespace(allCityColdLookup!.get(mInt) ?? '');
              return { found: true, status: lead || fallback };
            }
            return { found: false, status: '' };
          }
        : undefined,
      fallback,
      normalizeStatus: stripMonthNamesFromStatusLabel,
    });
    const nextStatus =
      canonicalizeCohortOrCreateZeroStatus(stripMonthNamesFromStatusLabel(outcome.status)) ||
      fallback;
    for (let i = 0; i < statusColIdxs.length; i++) {
      row[statusColIdxs[i]] = nextStatus;
    }
    if (finalCols.length > 0) {
      const classified = computeFinalCustomerStatusCategory(nextStatus);
      for (let i = 0; i < finalCols.length; i++) {
        row[finalCols[i]] = classified;
      }
    }
    if (samples.length < 300) samples.push(nextStatus);
  }
  if (samples.length > 0) {
    for (let i = 0; i < statusColIdxs.length; i++) {
      sampleValues[statusColIdxs[i]] = samples;
    }
  }
  for (let i = 0; i < finalCols.length; i++) {
    sampleValues[finalCols[i]] = ['Old Customer', 'Acquisition Customer'];
  }
  return statusColIdxs[0];
}

/**
 * Ensures column 0 is `'Final'` (`'Old Customer'` vs `'Acquisition Customer'`)
 * and column 1 (immediately after `'Final'`) is the single `'Final Customer Status'` column,
 * populated from the shared Customer Mapping Data lookup (`All City Cold` > `Main Cohort` > `'Created=0'`),
 * removing any duplicate `'Customer Status Details'`, `'Customer Status'`, or extra `'Final Customer Status'` columns.
 */
export function ensureFinalColumnFirstInCustomerStatusDetails(
  headers: string[],
  rows: string[][],
  sampleValues: string[][],
  lookup?: Map<number, string> | null,
  fallback = CUSTOMER_STATUS_FALLBACK,
  allCityColdLookup?: Map<number, string> | null
): void {
  const moveColumn = (fromIdx: number, toIdx: number): void => {
    if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0) return;
    const [hdr] = headers.splice(fromIdx, 1);
    headers.splice(toIdx, 0, hdr);
    while (sampleValues.length < headers.length) sampleValues.push([]);
    const [samp] = sampleValues.splice(fromIdx, 1);
    sampleValues.splice(toIdx, 0, samp ?? []);
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!row) continue;
      while (row.length < headers.length) row.push('');
      const [val] = row.splice(fromIdx, 1);
      row.splice(toIdx, 0, val ?? '');
    }
  };

  // Capture all pre-consolidation status values per row (so conflicts across duplicate columns
  // are detected even after duplicate columns are removed).
  const preStatusCols = findAllCustomerStatusColIndices(headers);
  const preExistingStatusesPerRow: string[][] = rows.map((row) => {
    const vals: string[] = [];
    for (let i = 0; i < preStatusCols.length; i++) {
      const v = normalizeWhitespace(row?.[preStatusCols[i]] ?? '');
      if (v) vals.push(v);
    }
    return vals;
  });

  // 1. Place 'Final' at column 0
  const existingFinalIdx = headers.findIndex((h) => h.trim().toLowerCase() === 'final');
  if (existingFinalIdx === -1) {
    headers.unshift('Final');
    sampleValues.unshift(['Old Customer', 'Acquisition Customer']);
    for (let r = 0; r < rows.length; r++) {
      rows[r].unshift('');
    }
  } else {
    headers[existingFinalIdx] = 'Final';
    if (existingFinalIdx > 0) {
      moveColumn(existingFinalIdx, 0);
    }
  }

  // 2. Consolidate all duplicate customer status columns into a single 'Final Customer Status' at index 1
  const statusCandidateIndices = headers
    .map((h, i) => (i > 0 && isDuplicateCustomerStatusHeader(h) ? i : -1))
    .filter((i) => i >= 0);

  let finalStatusIdx = findFinalCustomerStatusColIndex(headers);
  if (finalStatusIdx <= 0) {
    const fallbackStatusIdxs = findAllCustomerStatusColIndices(headers).filter((i) => i > 0);
    const copyFromIdx = fallbackStatusIdxs.length > 0 ? fallbackStatusIdxs[0] : -1;
    headers.splice(1, 0, 'Final Customer Status');
    sampleValues.splice(1, 0, []);
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      const seedVal = copyFromIdx >= 0 ? (row[copyFromIdx] ?? '') : '';
      row.splice(1, 0, seedVal);
    }
    finalStatusIdx = 1;
  } else {
    // Seed blank cells in the winning column from any duplicate status column before removing duplicates
    if (statusCandidateIndices.length > 1) {
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        if (!row || isBlankRow(row)) continue;
        if (!normalizeWhitespace(row[finalStatusIdx] ?? '')) {
          for (let i = 0; i < statusCandidateIndices.length; i++) {
            const idx = statusCandidateIndices[i];
            if (idx === finalStatusIdx) continue;
            const cand = normalizeWhitespace(row[idx] ?? '');
            if (cand) {
              row[finalStatusIdx] = cand;
              break;
            }
          }
        }
      }
    }
    headers[finalStatusIdx] = 'Final Customer Status';
    if (finalStatusIdx !== 1) {
      moveColumn(finalStatusIdx, 1);
      finalStatusIdx = 1;
    }
  }

  // Remove any remaining duplicate 'Customer Status', 'Customer Status Details', or extra 'Final Customer Status' columns (> 1)
  for (let c = headers.length - 1; c >= 2; c--) {
    if (isDuplicateCustomerStatusHeader(headers[c])) {
      headers.splice(c, 1);
      if (c < sampleValues.length) sampleValues.splice(c, 1);
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        if (row && c < row.length) {
          row.splice(c, 1);
        }
      }
    }
  }

  // 3. Populate 'Final Customer Status' (col 1), sync any remaining lead status columns,
  //    and compute 'Final' (col 0) + any other final classification columns.
  const msisdnColIdx = headers.findIndex(isMsisdnHeader);
  const hasColdLookup = Boolean(allCityColdLookup && allCityColdLookup.size > 0 && msisdnColIdx >= 0);
  const hasLookup = Boolean(
    msisdnColIdx >= 0 && ((lookup && lookup.size > 0) || hasColdLookup)
  );
  const allStatusCols = findAllCustomerStatusColIndices(headers).filter((i) => i > 0);
  const otherFinalCols = headers
    .map((h, i) => (i > 0 && isFinalClassificationHeader(h) ? i : -1))
    .filter((i) => i >= 0);

  const detailSamples: string[] = [];
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row || isBlankRow(row)) continue;

    const existingCandidates = preExistingStatusesPerRow[r] ?? [];
    if (existingCandidates.length === 0) {
      for (let i = 0; i < allStatusCols.length; i++) {
        const cand = normalizeWhitespace(row[allStatusCols[i]] ?? '');
        if (cand) existingCandidates.push(cand);
      }
    }

    const mInt = msisdnColIdx >= 0 ? normalizeValidMsisdn(row[msisdnColIdx] ?? '') : null;

    const outcome = resolveSharedFinalCustomerStatus({
      existingStatuses: existingCandidates,
      hasMappedLookup: hasLookup,
      fallback,
      normalizeStatus: stripMonthNamesFromStatusLabel,
      lookupMapped:
        hasLookup && lookup && lookup.size > 0
          ? () => {
              if (mInt !== null && lookup.has(mInt)) {
                const mapped = normalizeWhitespace(lookup.get(mInt) ?? '');
                return { found: Boolean(mapped), status: mapped || fallback };
              }
              return { found: false, status: fallback };
            }
          : undefined,
      lookupAllCityCold: hasColdLookup
        ? () => {
            if (mInt !== null && allCityColdLookup!.has(mInt)) {
              const lead = normalizeWhitespace(allCityColdLookup!.get(mInt) ?? '');
              return { found: true, status: lead || fallback };
            }
            return { found: false, status: '' };
          }
        : undefined,
    });

    const resolvedStatus = stripMonthNamesFromStatusLabel(outcome.status) || fallback;

    for (let i = 0; i < allStatusCols.length; i++) {
      row[allStatusCols[i]] = resolvedStatus;
    }
    row[finalStatusIdx] = resolvedStatus;

    const finalCategory = computeFinalCustomerStatusCategory(resolvedStatus);
    row[0] = finalCategory;
    for (let i = 0; i < otherFinalCols.length; i++) {
      row[otherFinalCols[i]] = finalCategory;
    }
    if (detailSamples.length < 300) detailSamples.push(resolvedStatus);
  }

  sampleValues[0] = ['Old Customer', 'Acquisition Customer'];
  if (detailSamples.length > 0) {
    for (let i = 0; i < allStatusCols.length; i++) {
      sampleValues[allStatusCols[i]] = detailSamples;
    }
    sampleValues[finalStatusIdx] = detailSamples;
  }
  for (let i = 0; i < otherFinalCols.length; i++) {
    sampleValues[otherFinalCols[i]] = ['Old Customer', 'Acquisition Customer'];
  }
}

const PERCENTAGE_HEADER_KEY_RE =
  /(ratio|percent|percentage|pct|hitrate|successrate|convrate|ansrate|share)/i;

export function loadGlobalColumnFormats(): Record<string, TsColumnFormat> {
  const base: Record<string, TsColumnFormat> = { ...DEFAULT_GLOBAL_COLUMN_FORMATS };
  try {
    if (typeof localStorage === 'undefined') return base;
    const raw = localStorage.getItem(TS_GLOBAL_FORMAT_STORAGE_KEY);
    if (!raw) return base;
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return base;
    const valid = new Set<TsColumnFormat>([
      'str',
      'int',
      'number',
      'percentage',
      'date',
      'datetime64',
      'duration',
      'currency',
      'boolean',
    ]);
    for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
      if (k === '__proto__' || k === 'constructor' || k === 'prototype') continue;
      const normKey = normalizeHeaderKey(k);
      if (normKey === '__proto__' || normKey === 'constructor' || normKey === 'prototype') continue;
      if (typeof v === 'string' && valid.has(v as TsColumnFormat)) {
        // Auto-migrate stale boolean overrides on ratio/percentage columns to true percentage format,
        // and stale non-integer overrides on MSISDN / ms_isdn columns to integer format.
        if (v === 'boolean' && PERCENTAGE_HEADER_KEY_RE.test(normKey)) {
          base[normKey] = 'percentage';
        } else if (normKey === 'msisdn' || normKey.includes('msisdn')) {
          base[normKey] = 'int';
        } else if (isTalkTimeDurationHeader(normKey)) {
          base[normKey] = 'duration';
        } else if (v === 'duration' && isTalkOrRingTimeHeader(normKey)) {
          base[normKey] = 'int';
        } else {
          base[normKey] = v as TsColumnFormat;
        }
      }
    }
  } catch {
    // Ignore storage errors
  }
  return base;
}

export function saveGlobalColumnFormats(map: Record<string, TsColumnFormat>): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(TS_GLOBAL_FORMAT_STORAGE_KEY, JSON.stringify(map));
  } catch {
    // Ignore quota errors
  }
}

export function resetGlobalColumnFormats(): Record<string, TsColumnFormat> {
  const fresh = { ...DEFAULT_GLOBAL_COLUMN_FORMATS };
  saveGlobalColumnFormats(fresh);
  return fresh;
}

const STRICT_MONTH_ABBR_MAP: Record<string, number> = {
  jan: 1,
  feb: 2,
  mar: 3,
  apr: 4,
  may: 5,
  jun: 6,
  jul: 7,
  aug: 8,
  sep: 9,
  oct: 10,
  nov: 11,
  dec: 12,
};

const SHORT_MONTH_LABELS = [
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

// Strictly matches renamed files ending with DD-MMM-YYYY:
//   telesales_call_details_31-Dec-2026.xlsx
//   Telesales_Call_Details_05-jan-2026.csv
//   TELESALES_CALL_DETAILS_1-Feb-2026.xls
// Rejects unrenamed files, missing date suffixes, extra trailing text, full month names,
// numeric months, ISO dates, or invalid extensions/temp/backup files.
const STRICT_TS_CALL_DETAILS_STEM_RE = /^telesales_call_details_(\d{1,2})-([a-z]{3})-(\d{4})$/i;
const STRICT_TS_PREFIX_WITH_DATE_CANDIDATE_RE = /^telesales_call_details_(.+)$/i;
const VALID_EXT_RE = /\.(xlsx|xls|csv)$/i;
const ISO_DATE_INPUT_RE = /^(\d{4})-(\d{2})-(\d{2})$/;

function isValidUtcCalendarDate(year: number, monthIdx: number, day: number): boolean {
  if (
    !Number.isInteger(year) ||
    !Number.isInteger(monthIdx) ||
    !Number.isInteger(day) ||
    year < 1900 ||
    year > 2200 ||
    monthIdx < 1 ||
    monthIdx > 12 ||
    day < 1 ||
    day > 31
  ) {
    return false;
  }
  const check = new Date(Date.UTC(year, monthIdx - 1, day));
  return (
    check.getUTCFullYear() === year &&
    check.getUTCMonth() === monthIdx - 1 &&
    check.getUTCDate() === day
  );
}

/**
 * Validates a YYYY-MM-DD date string strictly via UTC calendar rules so comparisons
 * are immune to local timezone offsets and DST day-boundary shifts.
 */
export function normalizeIsoDateInput(value: string): string | null {
  const trimmed = value.trim();
  if (!trimmed) return null;
  const m = trimmed.match(ISO_DATE_INPUT_RE);
  if (!m) return null;
  const year = Number(m[1]);
  const monthIdx = Number(m[2]);
  const day = Number(m[3]);
  if (!isValidUtcCalendarDate(year, monthIdx, day)) return null;
  return `${year}-${pad2(monthIdx)}-${pad2(day)}`;
}

export interface ParsedTsFileDateResult {
  isoDate: string; // YYYY-MM-DD
  dateLabel: string; // DD-MMM-YYYY
  rawDateSuffix: string; // exact suffix matched in filename
}

export function parseTsCallDetailsFileDate(fileName: string): ParsedTsFileDateResult | null {
  const trimmedName = fileName.trim();
  if (!trimmedName || trimmedName.startsWith('~$') || trimmedName.startsWith('.')) {
    return null;
  }
  if (!VALID_EXT_RE.test(trimmedName)) {
    return null;
  }
  const stem = trimmedName.replace(VALID_EXT_RE, '');
  const match = stem.match(STRICT_TS_CALL_DETAILS_STEM_RE);
  if (!match) return null;

  const day = Number(match[1]);
  const monthToken = match[2].toLowerCase();
  const monthIdx = STRICT_MONTH_ABBR_MAP[monthToken];
  const year = Number(match[3]);

  if (!monthIdx || !isValidUtcCalendarDate(year, monthIdx, day)) {
    return null;
  }

  const isoDate = `${year}-${pad2(monthIdx)}-${pad2(day)}`;
  const dateLabel = `${pad2(day)}-${SHORT_MONTH_LABELS[monthIdx - 1]}-${year}`;
  const rawDateSuffix = `${match[1]}-${match[2]}-${match[3]}`;
  return { isoDate, dateLabel, rawDateSuffix };
}

function classifyTsFile(
  file: File,
  index: number,
  effStart: string | null,
  effEnd: string | null,
  rangeError: string | null
): DiscoveredTsFile {
  const fileName = file?.name ?? '';
  const trimmedName = fileName.trim();
  const rel = (
    (file as File & { webkitRelativePath?: string }).webkitRelativePath || fileName
  ).replace(/\\/g, '/');

  const extMatch = trimmedName.toLowerCase().match(VALID_EXT_RE);
  const ext = (extMatch ? extMatch[1] : 'csv') as 'xlsx' | 'xls' | 'csv';
  const baseObj = {
    id: `${rel}::${file.size}::${file.lastModified}::${index}`,
    file,
    fileName,
    relativePath: rel,
    size: file.size,
    ext,
  };

  if (!trimmedName || trimmedName.startsWith('~$') || trimmedName.startsWith('.')) {
    return {
      ...baseObj,
      parsedDate: null,
      dateLabel: null,
      rawDateSuffix: null,
      matchedPattern: false,
      inRange: false,
      skipReason: 'temp_or_hidden',
      skipDetail: 'Temporary lock file or hidden file',
    };
  }

  if (!extMatch) {
    return {
      ...baseObj,
      parsedDate: null,
      dateLabel: null,
      rawDateSuffix: null,
      matchedPattern: false,
      inRange: false,
      skipReason: 'unsupported_extension',
      skipDetail: 'Unsupported extension (expected .csv, .xlsx, or .xls)',
    };
  }

  const stem = trimmedName.replace(VALID_EXT_RE, '');
  const strictMatch = stem.match(STRICT_TS_CALL_DETAILS_STEM_RE);
  if (!strictMatch) {
    const candidateMatch = stem.match(STRICT_TS_PREFIX_WITH_DATE_CANDIDATE_RE);
    const detail = candidateMatch
      ? `Filename suffix "${candidateMatch[1]}" does not match <DD-MMM-YYYY>`
      : 'Does not match telesales_call_details_<DD-MMM-YYYY>';
    return {
      ...baseObj,
      parsedDate: null,
      dateLabel: null,
      rawDateSuffix: null,
      matchedPattern: false,
      inRange: false,
      skipReason: 'pattern_mismatch',
      skipDetail: detail,
    };
  }

  const parsed = parseTsCallDetailsFileDate(trimmedName);
  if (!parsed) {
    const rawSuffix = `${strictMatch[1]}-${strictMatch[2]}-${strictMatch[3]}`;
    return {
      ...baseObj,
      parsedDate: null,
      dateLabel: null,
      rawDateSuffix: rawSuffix,
      matchedPattern: false,
      inRange: false,
      skipReason: 'invalid_date',
      skipDetail: `Invalid calendar date "${rawSuffix}" (expected valid DD-MMM-YYYY)`,
    };
  }

  if (rangeError) {
    return {
      ...baseObj,
      parsedDate: parsed.isoDate,
      dateLabel: parsed.dateLabel,
      rawDateSuffix: parsed.rawDateSuffix,
      matchedPattern: true,
      inRange: false,
      skipReason: 'invalid_date_range',
      skipDetail: rangeError,
    };
  }

  if (effStart && parsed.isoDate < effStart) {
    return {
      ...baseObj,
      parsedDate: parsed.isoDate,
      dateLabel: parsed.dateLabel,
      rawDateSuffix: parsed.rawDateSuffix,
      matchedPattern: true,
      inRange: false,
      skipReason: 'before_start_date',
      skipDetail: `Date ${parsed.isoDate} is before Start Date ${effStart}`,
    };
  }

  if (effEnd && parsed.isoDate > effEnd) {
    return {
      ...baseObj,
      parsedDate: parsed.isoDate,
      dateLabel: parsed.dateLabel,
      rawDateSuffix: parsed.rawDateSuffix,
      matchedPattern: true,
      inRange: false,
      skipReason: 'after_end_date',
      skipDetail: `Date ${parsed.isoDate} is after End Date ${effEnd}`,
    };
  }

  return {
    ...baseObj,
    parsedDate: parsed.isoDate,
    dateLabel: parsed.dateLabel,
    rawDateSuffix: parsed.rawDateSuffix,
    matchedPattern: true,
    inRange: true,
    skipReason: null,
    skipDetail: null,
  };
}

export function discoverTsCallDetailsFilesWithSummary(
  fileList: File[],
  startDate: string,
  endDate: string,
  sampleSkipLimit = 10
): TsDiscoverySummary {
  const rawStart = startDate.trim();
  const rawEnd = endDate.trim();
  const effStart = rawStart ? normalizeIsoDateInput(rawStart) : null;
  const effEnd = rawEnd ? normalizeIsoDateInput(rawEnd) : null;

  let rangeError: string | null = null;
  if (rawStart && !effStart) {
    rangeError = `Invalid Start Date "${rawStart}" (expected YYYY-MM-DD)`;
  } else if (rawEnd && !effEnd) {
    rangeError = `Invalid End Date "${rawEnd}" (expected YYYY-MM-DD)`;
  } else if (effStart && effEnd && effStart > effEnd) {
    rangeError = `Start Date (${effStart}) is after End Date (${effEnd})`;
  }

  const allDiscovered: DiscoveredTsFile[] = [];
  for (let i = 0; i < fileList.length; i++) {
    const file = fileList[i];
    if (!file) continue;
    allDiscovered.push(classifyTsFile(file, i, effStart, effEnd, rangeError));
  }

  allDiscovered.sort((a, b) => {
    if (a.inRange !== b.inRange) return a.inRange ? -1 : 1;
    if (a.matchedPattern !== b.matchedPattern) return a.matchedPattern ? -1 : 1;
    if (a.parsedDate && b.parsedDate && a.parsedDate !== b.parsedDate) {
      return a.parsedDate.localeCompare(b.parsedDate);
    }
    return a.fileName.localeCompare(b.fileName);
  });

  const matchedFiles = allDiscovered.filter((f) => f.inRange);
  const skippedFiles = allDiscovered.filter((f) => !f.inRange);
  const skippedByReason: Record<string, number> = {};
  for (const s of skippedFiles) {
    const key = s.skipReason ?? 'pattern_mismatch';
    skippedByReason[key] = (skippedByReason[key] ?? 0) + 1;
  }

  const sampleSkipped = skippedFiles.slice(0, sampleSkipLimit).map((s) => ({
    fileName: s.fileName,
    reason: s.skipReason ?? 'pattern_mismatch',
    detail: s.skipDetail ?? 'Did not match required pattern',
  }));

  const missingDates: MissingTsDateEntry[] = [];
  if (!rangeError && effStart && effEnd) {
    const presentIsoDates = new Set<string>();
    for (let i = 0; i < matchedFiles.length; i++) {
      const d = matchedFiles[i].parsedDate;
      if (d) presentIsoDates.add(d);
    }
    const [sy, sm, sd] = effStart.split('-').map(Number);
    const [ey, em, ed] = effEnd.split('-').map(Number);
    let curMs = Date.UTC(sy, sm - 1, sd);
    const endMs = Date.UTC(ey, em - 1, ed);
    const MAX_DAYS = 4000;
    let steps = 0;
    while (curMs <= endMs && steps < MAX_DAYS) {
      const dt = new Date(curMs);
      const y = dt.getUTCFullYear();
      const m = dt.getUTCMonth() + 1;
      const day = dt.getUTCDate();
      const iso = `${y}-${pad2(m)}-${pad2(day)}`;
      if (!presentIsoDates.has(iso)) {
        missingDates.push({
          isoDate: iso,
          dateLabel: `${pad2(day)}-${SHORT_MONTH_LABELS[m - 1]}-${y}`,
        });
      }
      curMs += 86_400_000;
      steps++;
    }
  }

  return {
    totalFiles: allDiscovered.length,
    matchedFiles,
    skippedFiles,
    allDiscovered,
    matchedCount: matchedFiles.length,
    skippedCount: skippedFiles.length,
    skippedByReason,
    sampleSkipped,
    rangeError,
    effectiveStartDate: effStart,
    effectiveEndDate: effEnd,
    missingDates,
  };
}

export function discoverTsCallDetailsFiles(
  fileList: File[],
  startDate: string,
  endDate: string
): DiscoveredTsFile[] {
  return discoverTsCallDetailsFilesWithSummary(fileList, startDate, endDate).allDiscovered;
}

const ZIP_EOCD_SIG = 0x06054b50;
const ZIP_CDH_SIG = 0x02014b50;
const ZIP_LFH_SIG = 0x04034b50;
const utf8Decoder = new TextDecoder('utf-8');

/**
 * Ultra-fast streaming CSV data-row counter using 4 MB binary slices (counts LF bytes
 * without decoding the whole file into a JS string).
 */
async function countCsvDataRowsFast(file: File): Promise<number> {
  const CHUNK_SIZE = 4 * 1024 * 1024;
  let offset = 0;
  let lines = 0;
  let sawContent = false;
  while (offset < file.size) {
    const end = Math.min(file.size, offset + CHUNK_SIZE);
    const bytes = new Uint8Array(await file.slice(offset, end).arrayBuffer());
    for (let i = 0; i < bytes.length; i++) {
      const b = bytes[i];
      if (b === 10 /* \n */) {
        if (sawContent) lines++;
        sawContent = false;
      } else if (b !== 13 && b !== 32 && b !== 9) {
        sawContent = true;
      }
    }
    offset = end;
  }
  if (sawContent) lines++;
  return Math.max(0, lines - 1);
}

interface ZipCentralEntry {
  name: string;
  method: number;
  compressedSize: number;
  localHeaderOffset: number;
}

const NON_DETAILS_SHEET_KEYWORDS = [
  'order',
  'summary',
  'pivot',
  'report',
  'stats',
  'dashboard',
  'mapping',
  'total',
  'count',
];

function isNonDetailsSheetKey(normKey: string): boolean {
  return NON_DETAILS_SHEET_KEYWORDS.some((kw) => normKey.includes(kw));
}

export function getTargetCustomerStatusPriority(sheetName: string): number {
  const k = normalizeHeaderKey(sheetName);
  if (!k || isNonDetailsSheetKey(k)) return 0;
  if (k === 'customerstatuswisedetails') return 5;
  if (k === 'customerstatusdetails') return 4;
  if (k.includes('customerstatuswisedetails')) return 3;
  if (k.includes('customerstatusdetails')) return 2;
  if (k === 'telesalescalldetails' || k === 'calldetails') return 1;
  return 0;
}

export function isCustomerStatusOrderSheet(sheetName: string): boolean {
  const k = normalizeHeaderKey(sheetName);
  return k === 'customerstatuswiseorder' || (k.includes('customerstatus') && k.includes('order'));
}

export function pickTargetStatusSheetName(sheetNames: string[]): string | null {
  let bestName: string | null = null;
  let bestScore = 0;
  for (const name of sheetNames) {
    const score = getTargetCustomerStatusPriority(name);
    if (score > bestScore) {
      bestScore = score;
      bestName = name;
    }
  }
  return bestName;
}

export function isSummarySheetName(sheetName: string): boolean {
  return sheetName.trim().toLowerCase().endsWith('summary');
}

export function isGrandTotalRow(row: string[]): boolean {
  return row.some((cell) => {
    const norm = (cell ?? '').trim().replace(/\s+/g, ' ').toLowerCase();
    return norm === 'grand total' || norm.includes('grand total');
  });
}

export function isRedundantPreviousCallDetailsSheet(nameOrKey: string): boolean {
  return normalizeHeaderKey(nameOrKey) === 'previouscalldetails';
}

export function fixSboTypoInSheetName(rawName: string): string {
  return rawName.replace(/(^|[^a-zA-Z0-9])sbo(?=$|[^a-zA-Z0-9])/gi, '$1SBU');
}

export function canonicalizeTsSheetName(
  rawName: string,
  totalSheetsInFile: number
): { canonicalName: string; canonicalKey: string } {
  const trimmed = rawName.trim() || 'Sheet1';
  const cleanedName = fixSboTypoInSheetName(trimmed);
  const norm = normalizeHeaderKey(cleanedName);

  // Always preserve Customer Status Wise Order as its own dedicated tab.
  if (norm === 'customerstatuswiseorder') {
    return {
      canonicalName: 'Customer Status Wise Order',
      canonicalKey: 'customerstatuswiseorder',
    };
  }

  // Exact/casing/spacing variants of Customer Status Wise Details unify to canonical label.
  if (norm === 'customerstatuswisedetails') {
    return {
      canonicalName: 'Customer Status Wise Details',
      canonicalKey: 'customerstatuswisedetails',
    };
  }

  // Unify SBO/SBU Wise Summary typo strictly under "SBU Wise Summary".
  if (norm === 'sbowisesummary' || norm === 'sbuwisesummary') {
    return {
      canonicalName: 'SBU Wise Summary',
      canonicalKey: 'sbuwisesummary',
    };
  }

  if (norm === 'previousdaycalldetails') {
    return {
      canonicalName: 'Previous Day Call Details',
      canonicalKey: 'previousdaycalldetails',
    };
  }

  if (norm === 'previouscalldetails') {
    return {
      canonicalName: 'Previous Call Details',
      canonicalKey: 'previouscalldetails',
    };
  }

  // For single-sheet files (e.g., daily CSV/XLSX), map generic/details sheets to Details,
  // while keeping explicit Order/Summary/Report names distinct.
  if (totalSheetsInFile === 1 && !isNonDetailsSheetKey(norm)) {
    const prio = getTargetCustomerStatusPriority(cleanedName);
    if (
      prio > 0 ||
      norm === 'sheet1' ||
      norm === 'data' ||
      norm === 'telesales' ||
      norm === 'export'
    ) {
      return {
        canonicalName: 'Customer Status Wise Details',
        canonicalKey: 'customerstatuswisedetails',
      };
    }
  }

  // For multi-sheet workbooks, NEVER merge unrelated sheets (Order, Summary, Sheet1, Data, etc.)
  // into Customer Status Wise Details. Keep every tab distinct under its own name and key.
  return {
    canonicalName: cleanedName,
    canonicalKey: norm || cleanedName.toLowerCase(),
  };
}

async function readZipEntryText(
  file: File,
  entry: ZipCentralEntry,
  maxBytes: number
): Promise<string | null> {
  if (entry.localHeaderOffset < 0 || entry.localHeaderOffset + 30 > file.size) {
    return null;
  }
  const lfhBuf = await file
    .slice(entry.localHeaderOffset, entry.localHeaderOffset + 30)
    .arrayBuffer();
  const lfhView = new DataView(lfhBuf);
  if (lfhView.getUint32(0, true) !== ZIP_LFH_SIG) return null;
  const localNameLen = lfhView.getUint16(26, true);
  const localExtraLen = lfhView.getUint16(28, true);
  const dataStart = entry.localHeaderOffset + 30 + localNameLen + localExtraLen;
  const dataEnd = dataStart + entry.compressedSize;
  if (dataStart < 0 || dataEnd < dataStart || dataEnd > file.size) return null;

  if (entry.method === 0) {
    const readEnd = Math.min(dataEnd, dataStart + maxBytes);
    return utf8Decoder.decode(new Uint8Array(await file.slice(dataStart, readEnd).arrayBuffer()));
  }
  if (entry.method === 8 && typeof DecompressionStream === 'function') {
    const ds = new DecompressionStream('deflate-raw');
    const reader = file.slice(dataStart, dataEnd).stream().pipeThrough(ds).getReader();
    let collected = 0;
    const parts: Uint8Array[] = [];
    try {
      while (collected < maxBytes) {
        const { value, done } = await reader.read();
        if (done) break;
        if (value && value.byteLength > 0) {
          const need = maxBytes - collected;
          const slice = value.byteLength > need ? value.subarray(0, need) : value;
          parts.push(slice);
          collected += slice.byteLength;
        }
      }
    } catch {
      // Closing early while stream still has data is expected
    } finally {
      void reader.cancel().catch(() => {});
    }
    const merged = new Uint8Array(collected);
    let writeOff = 0;
    for (const p of parts) {
      merged.set(p, writeOff);
      writeOff += p.byteLength;
    }
    return utf8Decoder.decode(merged);
  }
  return null;
}

function resolveTargetWorksheetZipPath(
  workbookXml: string,
  relsXml: string | null,
  sheetEntryNames: string[]
): string | null {
  const sheetMatches = Array.from(workbookXml.matchAll(/<sheet\b([^>]*?)(?:\/>|>)/gi));
  if (sheetMatches.length === 0) return null;

  const sheets: { name: string; rId: string }[] = [];
  for (const m of sheetMatches) {
    const attrs = m[1] ?? '';
    const nameMatch = attrs.match(/\bname="([^"]+)"/i);
    const ridMatch = attrs.match(/\br:id="([^"]+)"/i) ?? attrs.match(/\bid="([^"]+)"/i);
    if (nameMatch) {
      const decodedName = nameMatch[1]
        .replace(/&amp;/g, '&')
        .replace(/&lt;/g, '<')
        .replace(/&gt;/g, '>')
        .replace(/&quot;/g, '"')
        .replace(/&apos;/g, "'");
      sheets.push({ name: decodedName, rId: ridMatch?.[1] ?? '' });
    }
  }
  if (sheets.length === 0) return null;

  const targetName = pickTargetStatusSheetName(sheets.map((s) => s.name)) ?? sheets[0].name;
  const targetMeta = sheets.find((s) => s.name === targetName);
  if (!targetMeta) return null;

  if (relsXml && targetMeta.rId) {
    const relMatches = Array.from(relsXml.matchAll(/<Relationship\b([^>]*)\/?>(?:<\/Relationship>)?/gi));
    for (const rm of relMatches) {
      const attrs = rm[1] ?? '';
      const idMatch = attrs.match(/\bId="([^"]+)"/i);
      const tgtMatch = attrs.match(/\bTarget="([^"]+)"/i);
      if (idMatch?.[1] === targetMeta.rId && tgtMatch?.[1]) {
        const normalizedTarget = tgtMatch[1].replace(/^\/+/, '');
        const fullPath = normalizedTarget.startsWith('xl/')
          ? normalizedTarget
          : `xl/${normalizedTarget.replace(/^\.\//, '')}`;
        if (sheetEntryNames.some((n) => n.toLowerCase() === fullPath.toLowerCase())) {
          return fullPath.toLowerCase();
        }
      }
    }
  }

  const targetIdx = sheets.findIndex((s) => s.name === targetName);
  const guessed = `xl/worksheets/sheet${targetIdx + 1}.xml`;
  if (sheetEntryNames.some((n) => n.toLowerCase() === guessed)) {
    return guessed;
  }
  return null;
}

/**
 * Reads only the ZIP central directory + workbook relationships + `<dimension ref="..."/>`
 * of the target sheet (`Customer Status Wise Details`, or `Customer Status Details` fallback)
 * in milliseconds without parsing cell contents via SheetJS. Returns null if unavailable.
 */
async function countXlsxRowsFromDimension(file: File): Promise<number | null> {
  if (file.size < 22) return null;
  try {
    const tailSize = Math.min(file.size, 65_557);
    const tailBuf = await file.slice(file.size - tailSize, file.size).arrayBuffer();
    const tailView = new DataView(tailBuf);
    const minOff = Math.max(0, tailView.byteLength - 65_557);
    let eocdRel = -1;
    for (let i = tailView.byteLength - 22; i >= minOff; i--) {
      if (tailView.getUint32(i, true) === ZIP_EOCD_SIG) {
        eocdRel = i;
        break;
      }
    }
    if (eocdRel < 0) return null;

    const cdSize = tailView.getUint32(eocdRel + 12, true);
    const cdOffset = tailView.getUint32(eocdRel + 16, true);
    if (cdSize === 0 || cdOffset + cdSize > file.size) return null;

    const cdBuf = await file.slice(cdOffset, cdOffset + cdSize).arrayBuffer();
    const cdView = new DataView(cdBuf);
    const cdBytes = new Uint8Array(cdBuf);

    let workbookEntry: ZipCentralEntry | null = null;
    let relsEntry: ZipCentralEntry | null = null;
    const sheetEntryMap = new Map<string, ZipCentralEntry>();

    let pos = 0;
    while (pos + 46 <= cdBytes.byteLength) {
      if (cdView.getUint32(pos, true) !== ZIP_CDH_SIG) break;
      const method = cdView.getUint16(pos + 10, true);
      const compressedSize = cdView.getUint32(pos + 20, true);
      const nameLen = cdView.getUint16(pos + 28, true);
      const extraLen = cdView.getUint16(pos + 30, true);
      const commentLen = cdView.getUint16(pos + 32, true);
      const localHeaderOffset = cdView.getUint32(pos + 42, true);
      const nameStart = pos + 46;
      const nameEnd = nameStart + nameLen;
      if (nameEnd > cdBytes.byteLength) break;
      const name = utf8Decoder.decode(cdBytes.subarray(nameStart, nameEnd));
      const lower = name.toLowerCase();
      const entry: ZipCentralEntry = { name, method, compressedSize, localHeaderOffset };
      if (lower === 'xl/workbook.xml') {
        workbookEntry = entry;
      } else if (lower === 'xl/_rels/workbook.xml.rels') {
        relsEntry = entry;
      } else if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(lower)) {
        sheetEntryMap.set(lower, entry);
      }
      pos = nameEnd + extraLen + commentLen;
    }

    if (sheetEntryMap.size === 0) return null;

    let targetPath: string | null = null;
    if (workbookEntry) {
      const [wbXml, relsXml] = await Promise.all([
        readZipEntryText(file, workbookEntry, 65_536),
        relsEntry ? readZipEntryText(file, relsEntry, 65_536) : Promise.resolve(null),
      ]);
      if (wbXml) {
        targetPath = resolveTargetWorksheetZipPath(
          wbXml,
          relsXml,
          Array.from(sheetEntryMap.keys())
        );
      }
    }

    if (!targetPath) {
      const sorted = Array.from(sheetEntryMap.keys()).sort();
      targetPath = sorted[0] ?? null;
    }
    if (!targetPath) return null;

    const targetEntry = sheetEntryMap.get(targetPath);
    if (!targetEntry) return null;

    const xmlHead = await readZipEntryText(file, targetEntry, 4096);
    if (!xmlHead) return null;

    const dimMatch = xmlHead.match(/<dimension\b[^>]*\bref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"/i);
    if (!dimMatch) return null;
    const startRow = Number(dimMatch[2]);
    const endRow = dimMatch[4] ? Number(dimMatch[4]) : startRow;
    if (!Number.isFinite(startRow) || !Number.isFinite(endRow) || endRow <= startRow) {
      return null;
    }
    return Math.max(0, endRow - startRow);
  } catch {
    return null;
  }
}

/**
 * Ultra-fast metadata/streaming-only row counter (CSV LF scan or XLSX ZIP `<dimension>`).
 * Never runs a full SheetJS workbook parse so dry-run folder selection stays instant.
 */
export async function countFileDataRowsFastOnly(item: {
  ext: string;
  file: File;
}): Promise<number | null> {
  if (item.ext === 'csv') {
    return countCsvDataRowsFast(item.file);
  }
  if (item.ext === 'xlsx') {
    const fastCount = await countXlsxRowsFromDimension(item.file);
    if (fastCount !== null && fastCount > 0) return fastCount;
  }
  return null;
}

/**
 * Quickly counts data rows strictly from `Customer Status Wise Details` (or
 * `Customer Status Details`, falling back to the primary sheet) for display in
 * the Matched Files table.
 */
export async function countFileDataRows(item: { ext: string; file: File }): Promise<number> {
  const fastCount = await countFileDataRowsFastOnly(item);
  if (fastCount !== null) return fastCount;

  const XLSXMod = await import('xlsx');
  const XLSX = (XLSXMod as unknown as { utils?: unknown }).utils
    ? XLSXMod
    : (XLSXMod as unknown as { default: typeof import('xlsx') }).default;

  const buf = await item.file.arrayBuffer();
  const wb = XLSX.read(buf, {
    type: 'array',
    cellDates: false,
    cellText: false,
    cellNF: false,
    cellStyles: false,
    cellFormula: false,
    cellHTML: false,
  });
  const targetName = pickTargetStatusSheetName(wb.SheetNames) ?? wb.SheetNames[0];
  if (!targetName) return 0;
  const ws = wb.Sheets[targetName];
  if (!ws || !ws['!ref']) return 0;
  const range = XLSX.utils.decode_range(ws['!ref']);
  return Math.max(0, range.e.r - range.s.r);
}

const TEXT_HEADER_HINT_RE =
  /\b(phone|mobile|cell|tel|contact|campaign_?id|order_?id|customer_?id|zip|postal|nik|sku|serial|imei|status|wrap_?up|name|description|details|period|note|remark|comment|source|cohort|tag|city|area|zone|category|tier|level|shift|team|skill|disposition)\b/i;

const CURRENCY_HEADER_HINT_RE =
  /\b(price|amount|amt|revenue|rev|cost|fee|charge|total_?bill|bill|sales|gmv|discount|balance|salary|paid|payment|arpu|commission|currency|value_?bdt|value_?usd)\b/i;

const DATE_HEADER_HINT_RE =
  /\b(date|dt|created_?at|updated_?at|called_?at|call_?date|last_?call|order_?date|dob)\b/i;

const DATETIME_HEADER_HINT_RE =
  /\b(datetime|timestamp|date_?time)\b/i;

const DURATION_HEADER_HINT_RE =
  /\b(ring_?time|talk_?time|duration|elapsed|call_?len)\b/i;

const PERCENTAGE_HEADER_HINT_RE =
  /\b(ratio|percent|percentage|pct|rate|conv(?:ersion)?_?ratio|ans(?:wer)?_?ratio|answer_?pct|share)\b|%/i;

const BOOLEAN_TRUE_SET = new Set(['true', 'yes', 'y', 'on']);
const BOOLEAN_FALSE_SET = new Set(['false', 'no', 'n', 'off']);
const PERCENT_VALUE_RE = /^-?[\d,]+(?:\.\d+)?\s*%$/;
const CURRENCY_SYMBOL_RE =
  /^(?:bdt|tk\.?|taka|usd|eur|gbp|inr|idr|sgd|rm|[$€£¥₹৳])\s*-?[\d,]+(?:\.\d+)?$|^-?[\d,]+(?:\.\d+)?\s*(?:bdt|tk\.?|taka|usd|eur|gbp|inr|idr|sgd|rm|[$€£¥₹৳])$/i;
const PLAIN_INT_RE = /^-?(?:\d+|\d{1,3}(?:,\d{3})+)$/;
const PLAIN_NUMBER_RE = /^-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/;
const EXCEL_SERIAL_DATE_RE = /^\d{5}(?:\.\d+)?$/;
const COLON_DURATION_RE = /^\d+:[0-5]?\d(?::[0-5]?\d(?:\.\d+)?)?$/;

export function isMsisdnHeader(header: string): boolean {
  const k = normalizeHeaderKey(header);
  return k === 'msisdn' || k.includes('msisdn') || MSISDN_HEADER_KEYS.has(k);
}

export function isTalkTimeDurationHeader(header: string): boolean {
  const k = normalizeHeaderKey(header);
  return k === 'talktimehis' || k === 'talktimehms';
}

export function isTalkOrRingTimeHeader(header: string): boolean {
  const k = normalizeHeaderKey(header);
  return (
    k === 'ringtime' ||
    k === 'ringtimehis' ||
    k === 'ringtimehms' ||
    k === 'talktime' ||
    k === 'talktimehis' ||
    k === 'talktimehms' ||
    k === 'talktimetosec' ||
    k === 'talktimeinsec' ||
    k === 'talktimesec' ||
    k === 'talktimeseconds'
  );
}

export function inferColumnFormat(
  header: string,
  samples: string[],
  globalFormats?: Record<string, TsColumnFormat>
): TsColumnFormat {
  const normKey = normalizeHeaderKey(header);
  if (isMsisdnHeader(header)) {
    return 'int';
  }
  if (isTalkTimeDurationHeader(header)) {
    return 'duration';
  }
  if (globalFormats && Object.prototype.hasOwnProperty.call(globalFormats, normKey)) {
    if (globalFormats[normKey] === 'duration' && isTalkOrRingTimeHeader(normKey)) {
      return 'int';
    }
    return globalFormats[normKey];
  }
  if (Object.prototype.hasOwnProperty.call(DEFAULT_GLOBAL_COLUMN_FORMATS, normKey)) {
    return DEFAULT_GLOBAL_COLUMN_FORMATS[normKey];
  }
  if (isTalkOrRingTimeHeader(header)) {
    return 'int';
  }

  const nonEmpty: string[] = [];
  for (let i = 0; i < samples.length && nonEmpty.length < 300; i++) {
    const v = samples[i]?.trim();
    if (!v) continue;
    const lower = v.toLowerCase();
    if (lower === 'null' || lower === 'none' || lower === 'nan' || lower === 'n/a' || lower === '-') {
      continue;
    }
    nonEmpty.push(v);
  }

  const headerLower = header.toLowerCase();
  if (PERCENTAGE_HEADER_HINT_RE.test(headerLower) || PERCENTAGE_HEADER_KEY_RE.test(normKey)) {
    return 'percentage';
  }
  if (nonEmpty.length === 0) {
    if (DATETIME_HEADER_HINT_RE.test(header)) return 'datetime64';
    if (DURATION_HEADER_HINT_RE.test(header)) return 'duration';
    if (DATE_HEADER_HINT_RE.test(header)) return 'date';
    if (CURRENCY_HEADER_HINT_RE.test(header)) return 'currency';
    return 'str';
  }

  if (DURATION_HEADER_HINT_RE.test(headerLower) && !headerLower.includes('sec')) {
    return 'duration';
  }
  if (DATETIME_HEADER_HINT_RE.test(headerLower)) {
    return 'datetime64';
  }

  let pctCount = 0;
  let boolCount = 0;
  let currCount = 0;
  let durCount = 0;
  let dtCount = 0;
  let dateCount = 0;
  let intCount = 0;
  let numCount = 0;
  let leadingZeroDigitCount = 0;

  for (let i = 0; i < nonEmpty.length; i++) {
    const v = nonEmpty[i];
    const lower = v.toLowerCase();

    if (PERCENT_VALUE_RE.test(v)) {
      pctCount++;
      continue;
    }
    if (BOOLEAN_TRUE_SET.has(lower) || BOOLEAN_FALSE_SET.has(lower)) {
      boolCount++;
      continue;
    }
    if (CURRENCY_SYMBOL_RE.test(v)) {
      currCount++;
      continue;
    }
    if (COLON_DURATION_RE.test(v)) {
      durCount++;
      continue;
    }
    const hasDateSep = v.includes('-') || v.includes('/') || v.includes(':');
    if (hasDateSep) {
      const parts = parseDatePartsSmart(v, 'DMY');
      if (parts) {
        if (parts.hasTime) dtCount++;
        else dateCount++;
        continue;
      }
    } else if (
      DATE_HEADER_HINT_RE.test(headerLower) &&
      EXCEL_SERIAL_DATE_RE.test(v) &&
      Number(v) >= 25000 &&
      Number(v) <= 65000
    ) {
      dateCount++;
      continue;
    }
    if (/^0\d+$/.test(v)) {
      leadingZeroDigitCount++;
      continue;
    }
    if (PLAIN_INT_RE.test(v)) {
      intCount++;
      numCount++;
      continue;
    }
    if (PLAIN_NUMBER_RE.test(v)) {
      numCount++;
      continue;
    }
  }

  const total = nonEmpty.length;
  const threshold = 0.78;

  if (leadingZeroDigitCount / total >= 0.25) return 'str';
  if (pctCount / total >= threshold) return 'percentage';
  if (boolCount / total >= threshold) return 'boolean';
  if (currCount / total >= threshold) return 'currency';
  if (durCount / total >= threshold) return 'duration';
  if (dtCount / total >= threshold) return 'datetime64';
  if ((dateCount + dtCount) / total >= threshold) {
    return dtCount > dateCount ? 'datetime64' : 'date';
  }
  if (intCount / total >= threshold) {
    if (CURRENCY_HEADER_HINT_RE.test(headerLower)) return 'currency';
    if (
      TEXT_HEADER_HINT_RE.test(headerLower) &&
      !/\b(count|total|sum|dial|answer|order|ratio|avg|duration|sec|talk|month|hour|day|age|year|qty|num|agent_?id)\b/i.test(
        headerLower
      )
    ) {
      return 'str';
    }
    return 'int';
  }
  if (numCount / total >= threshold) {
    if (CURRENCY_HEADER_HINT_RE.test(headerLower)) return 'currency';
    return 'number';
  }
  if ((numCount + currCount) / total >= threshold && currCount > 0) return 'currency';

  return 'str';
}

export function getEffectiveColumnFormat(
  col: TsColumnFormatConfig,
  globalFormats?: Record<string, TsColumnFormat>
): TsColumnFormat {
  if (col.normalizedKey === 'msisdn' || col.normalizedKey.includes('msisdn')) {
    return 'int';
  }
  if (col.overrideFormat !== null) return col.overrideFormat;
  if (isTalkTimeDurationHeader(col.normalizedKey)) {
    return 'duration';
  }
  if (globalFormats && Object.prototype.hasOwnProperty.call(globalFormats, col.normalizedKey)) {
    return globalFormats[col.normalizedKey];
  }
  return col.inferredFormat;
}

/**
 * Ensures every column across all loaded sheets has an entry in globalFormats
 * so Global Formatting is checked/enabled by default on every tab.
 */
export function ensureGlobalFormatsForSheets(
  sheets: CombinedSheetData[],
  existing: Record<string, TsColumnFormat>
): { formats: Record<string, TsColumnFormat>; changed: boolean } {
  const next: Record<string, TsColumnFormat> = { ...existing };
  let changed = false;
  for (const sheet of sheets) {
    for (const col of sheet.columns) {
      if (!Object.prototype.hasOwnProperty.call(next, col.normalizedKey)) {
        next[col.normalizedKey] = col.overrideFormat ?? col.inferredFormat;
        changed = true;
      }
    }
  }
  return { formats: next, changed };
}

export function parseNumericValue(raw: string): number | null {
  const s = raw.trim();
  if (!s) return null;
  const cleaned = s
    .replace(/(?:bdt|tk\.?|taka|usd|eur|gbp|inr|idr|sgd|rm|[$€£¥₹৳])/gi, '')
    .replace(/,/g, '')
    .trim();
  if (!cleaned || !/^-?\d+(?:\.\d+)?$/.test(cleaned)) return null;
  const n = Number(cleaned);
  return Number.isFinite(n) ? n : null;
}

/**
 * Parses a percentage/ratio string into an Excel-standard decimal ratio
 * (where 0.25 represents 25.00% and 1.0 represents 100.00%).
 * - "25%" -> 0.25
 * - "0.25" -> 0.25
 * - "1" -> 1
 * - "42.5" (|n| > 1 without %) -> 0.425
 */
export function parsePercentageValue(raw: string): number | null {
  const s = raw.trim();
  if (!s) return null;
  const hasPercent = s.endsWith('%');
  const cleaned = s.replace(/%/g, '').replace(/,/g, '').trim();
  if (!cleaned || !/^-?\d+(?:\.\d+)?$/.test(cleaned)) return null;
  const n = Number(cleaned);
  if (!Number.isFinite(n)) return null;
  if (hasPercent) return n / 100;
  if (Math.abs(n) > 1) return n / 100;
  return n;
}

export function parseBooleanValue(raw: string): boolean | null {
  const lower = raw.trim().toLowerCase();
  if (lower === 'true' || lower === 'yes' || lower === 'y' || lower === '1' || lower === 'on') {
    return true;
  }
  if (lower === 'false' || lower === 'no' || lower === 'n' || lower === '0' || lower === 'off') {
    return false;
  }
  return null;
}

/**
 * Parses an MSISDN / ms_isdn value via the global shared normalizer
 * (strip non-digits, 11-digit -> slice(-10), drop != 10 digits, prefix 13-19, safe integer).
 */
export function parseMsisdnInteger(raw: string): number | null {
  return normalizeValidMsisdn(raw);
}

/**
 * Formats an MSISDN / ms_isdn cleanly as a 10-digit integer string
 * (or "" if invalid / empty / null).
 */
export function normalizeMsisdnText(raw: string): string {
  return normalizeValidMsisdnString(raw);
}

export function formatDateTimeIso(raw: string): string | null {
  const parts = parseDatePartsSmart(raw, 'DMY');
  if (!parts) return null;
  return `${parts.year}-${pad2(parts.month)}-${pad2(parts.day)} ${pad2(parts.hour)}:${pad2(parts.minute)}:${pad2(parts.second)}`;
}

function isDurationHeaderName(header: string): boolean {
  const trimmed = header.trim();
  const lower = trimmed.toLowerCase();
  if (lower === 'talktime' || lower === 'talktimetosec' || lower.includes('sec')) {
    return false;
  }
  const k = normalizeHeaderKey(trimmed);
  return (
    k === 'ringtime' ||
    k === 'ringtimehis' ||
    k === 'ringtimehms' ||
    k === 'talktime' ||
    k === 'talktimehis' ||
    k === 'talktimehms'
  );
}

export function formatDurationHms(raw: string): { formatted: string; seconds: number } | null {
  const s = raw.trim();
  if (!s) return null;
  const lower = s.toLowerCase();
  if (
    lower === 'null' ||
    lower === 'none' ||
    lower === 'nan' ||
    lower === 'n/a' ||
    lower === 'na' ||
    lower === '-' ||
    lower === '—'
  ) {
    return null;
  }

  // Excel / Python pandas epoch-anchored time strings like "1899-12-30 00:01:23" or "1900-01-01 00:01:23"
  const epochDtMatch = s.match(
    /^(?:1899-12-(?:30|31)|1900-01-0[01])[\sT]+(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?$/
  );
  if (epochDtMatch) {
    const h = Number(epochDtMatch[1]);
    const m = Number(epochDtMatch[2]);
    const secPart = epochDtMatch[3] ? Number(epochDtMatch[3]) : 0;
    if (Number.isFinite(h) && Number.isFinite(m) && Number.isFinite(secPart) && m < 60 && secPart < 60) {
      const totalSec = h * 3600 + m * 60 + secPart;
      return { formatted: formatSecondsToElapsedHms(totalSec), seconds: totalSec };
    }
  }

  // 12-hour AM/PM time formatting from Excel (e.g., "12:01:23 AM" -> 00:01:23)
  const ampmMatch = s.match(/^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)$/i);
  if (ampmMatch) {
    let h = Number(ampmMatch[1]);
    const m = Number(ampmMatch[2]);
    const secPart = ampmMatch[3] ? Number(ampmMatch[3]) : 0;
    const isPm = ampmMatch[4].toUpperCase() === 'PM';
    if (h >= 1 && h <= 12 && m < 60 && secPart < 60) {
      if (isPm) {
        if (h < 12) h += 12;
      } else if (h === 12) {
        h = 0;
      }
      const totalSec = h * 3600 + m * 60 + secPart;
      return { formatted: formatSecondsToElapsedHms(totalSec), seconds: totalSec };
    }
  }

  // Check Excel fractional-day serial (< 1 day or pure decimal like .001)
  if (/^0?\.\d+$/.test(s)) {
    const frac = Number(s);
    if (Number.isFinite(frac) && frac >= 0 && frac < 1) {
      const totalSec = Math.round(frac * 86_400);
      return { formatted: formatSecondsToElapsedHms(totalSec), seconds: totalSec };
    }
  }

  const sec = parseDurationToSeconds(s);
  if (sec !== null && Number.isFinite(sec) && sec >= 0) {
    const rounded = Math.round(sec);
    return { formatted: formatSecondsToElapsedHms(rounded), seconds: rounded };
  }
  return null;
}

function isZeroOrEmptyDuration(raw: string): boolean {
  const s = (raw ?? '').trim();
  if (!s) return true;
  const lower = s.toLowerCase();
  if (
    lower === 'null' ||
    lower === 'none' ||
    lower === 'nan' ||
    lower === 'n/a' ||
    lower === 'na' ||
    s === '-' ||
    s === '—'
  ) {
    return true;
  }
  if (/^0+(?:\.0+)?$/.test(s)) return true;
  if (/^0{1,2}:0{2}(?::0{2}(?:\.0+)?)?$/.test(s)) return true;
  const parsed = formatDurationHms(s);
  return parsed !== null && parsed.seconds === 0;
}

/**
 * Parses a duration string (HH:MM:SS, MM:SS, Excel fraction, epoch datetime)
 * or numeric seconds value and returns rounded integer seconds (or null if invalid/empty).
 */
export function parseDurationOrSecondsInt(raw: string | null | undefined): number | null {
  const s = normalizeWhitespace(raw);
  if (!s) return null;
  const lower = s.toLowerCase();
  if (
    lower === 'null' ||
    lower === 'none' ||
    lower === 'nan' ||
    lower === 'n/a' ||
    lower === 'na' ||
    s === '-' ||
    s === '—'
  ) {
    return null;
  }
  const dur = formatDurationHms(s);
  if (dur !== null && Number.isFinite(dur.seconds)) {
    return Math.round(dur.seconds);
  }
  const n = parseNumericValue(s);
  if (n !== null && Number.isFinite(n) && n >= 0) {
    return Math.round(n);
  }
  return null;
}

/**
 * Buckets Call Status strictly from Talk Time in seconds:
 * - empty, null, NaN, or <= 0 -> ""
 * - 1..30 -> "30S"
 * - 31..45 -> "30+ S"
 * - 46..80 -> "45+ S"
 * - > 80 -> "80+ S"
 */
export function computeCallStatusFromTalkTimeSeconds(
  seconds: number | null | undefined
): string {
  if (seconds === null || seconds === undefined || !Number.isFinite(seconds) || seconds <= 0) {
    return '';
  }
  const s = Math.round(seconds);
  if (s <= 0) return '';
  if (s <= 30) return '30S';
  if (s <= 45) return '30+ S';
  if (s <= 80) return '45+ S';
  return '80+ S';
}

/**
 * Converts Unicode/Bengali/Arabic-Indic/Devanagari/Fullwidth digits to ASCII 0-9
 * and removes invisible zero-width characters / NBSP.
 */
export function normalizeUnicodeDigits(raw: string | null | undefined): string {
  const cleaned = String(raw ?? '').replace(/[\u200B-\u200D\uFEFF]/g, '').replace(/\u00A0/g, ' ');
  if (!cleaned) return '';
  let out = '';
  for (let i = 0; i < cleaned.length; i++) {
    const code = cleaned.charCodeAt(i);
    // Bengali ০-৯ (U+09E6..U+09EF)
    if (code >= 0x09e6 && code <= 0x09ef) {
      out += String(code - 0x09e6);
    } else if (code >= 0x0660 && code <= 0x0669) {
      // Arabic-Indic ٠-٩
      out += String(code - 0x0660);
    } else if (code >= 0x06f0 && code <= 0x06f9) {
      // Extended Arabic-Indic ۰-۹
      out += String(code - 0x06f0);
    } else if (code >= 0x0966 && code <= 0x096f) {
      // Devanagari ०-९
      out += String(code - 0x0966);
    } else if (code >= 0xff10 && code <= 0xff19) {
      // Fullwidth ０-９
      out += String(code - 0xff10);
    } else {
      out += cleaned[i];
    }
  }
  return out;
}

export function isAgentIdHeader(header: string): boolean {
  const k = normalizeHeaderKey(header);
  if (!k || k.includes('name')) return false;
  return (
    k === 'agentid' ||
    k === 'agentcode' ||
    k === 'agentno' ||
    k === 'agentnumber' ||
    k === 'agentempid' ||
    k === 'employeeid' ||
    k === 'empid' ||
    k === 'userid' ||
    (k.includes('agent') && (k.endsWith('id') || k.endsWith('code')))
  );
}

export function isAgentNameHeader(header: string): boolean {
  const k = normalizeHeaderKey(header);
  if (!k) return false;
  return (
    k === 'agentname' ||
    k === 'agent' ||
    k === 'agentfullname' ||
    k === 'agentusername' ||
    (k.includes('agent') && k.includes('name'))
  );
}

/**
 * Extracts numeric digits from Agent Name as a safe integer (supports Bengali/Unicode digits).
 * Prefers trailing digits `/(\d+)\s*$/`, falls back to first `/\d+/`.
 * Examples:
 *  - "জান্নাতুল 21353" -> 21353
 *  - "জান্নাতুল ২১৩৫৩" -> 21353
 *  - "zannatul21353" -> 21353
 * Returns null if no digits exist.
 */
export function extractAgentIdFromName(agentName: string | null | undefined): number | null {
  const s = normalizeUnicodeDigits(agentName).trim();
  if (!s) return null;
  const trailing = s.match(/(\d+)\s*$/);
  const match = trailing ?? s.match(/(\d+)/);
  if (!match) return null;
  const n = parseInt(match[1], 10);
  return Number.isSafeInteger(n) && n >= 0 ? n : null;
}

/**
 * Parses an existing Agent ID value as a positive integer (> 0).
 * Returns null for blank, null, undefined, 0, "0.0", negative, or non-numeric values
 * so those rows trigger extraction from Agent Name.
 */
function parseExistingPositiveAgentId(raw: string | null | undefined): number | null {
  const s = normalizeUnicodeDigits(raw).trim();
  if (!s) return null;
  const lower = s.toLowerCase();
  if (
    lower === 'null' ||
    lower === 'none' ||
    lower === 'nan' ||
    lower === 'n/a' ||
    lower === 'na' ||
    lower === 'nil' ||
    lower === '-' ||
    lower === '—' ||
    lower === '–'
  ) {
    return null;
  }
  const normalized = s.replace(/,/g, '').replace(/\.0+$/, '').trim();
  if (!/^\d+$/.test(normalized)) return null;
  const n = parseInt(normalized, 10);
  if (!Number.isSafeInteger(n) || n <= 0) return null;
  return n;
}

/**
 * Resolves the final Agent ID integer string for a row.
 * Keeps existing valid positive integer Agent IDs; otherwise extracts from Agent Name column(s).
 */
export function resolveAgentIdForRow(
  row: string[],
  agentIdIdx: number,
  agentNameIndices: number[]
): string {
  const existing = agentIdIdx >= 0 ? parseExistingPositiveAgentId(row[agentIdIdx]) : null;
  if (existing !== null) return String(existing);

  for (let i = 0; i < agentNameIndices.length; i++) {
    const idx = agentNameIndices[i];
    if (idx < 0 || idx >= row.length) continue;
    const extracted = extractAgentIdFromName(row[idx]);
    if (extracted !== null) return String(extracted);
  }
  return '';
}

function populateAgentIdsFromNames(
  headers: string[],
  rows: string[][],
  sampleValues?: string[][]
): void {
  const agentIdIdx = headers.findIndex(isAgentIdHeader);
  if (agentIdIdx < 0) return;
  const agentNameIndices: number[] = [];
  for (let i = 0; i < headers.length; i++) {
    if (isAgentNameHeader(headers[i])) agentNameIndices.push(i);
  }
  if (agentNameIndices.length === 0) return;

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row || isBlankRow(row)) continue;
    const resolved = resolveAgentIdForRow(row, agentIdIdx, agentNameIndices);
    if (row[agentIdIdx] !== resolved) {
      row[agentIdIdx] = resolved;
      if (resolved && sampleValues && sampleValues[agentIdIdx] && sampleValues[agentIdIdx].length < 300) {
        sampleValues[agentIdIdx].push(resolved);
      }
    }
  }
}

function resolveTalkTimeSecondsForBucket(
  row: string[],
  talkSecIdx: number,
  talkTimeIdx: number
): number | null {
  if (talkSecIdx >= 0) {
    const rawSec = (row[talkSecIdx] ?? '').trim();
    if (rawSec) {
      const n = parseNumericValue(rawSec);
      if (n !== null && Number.isFinite(n)) return n;
    }
  }
  if (talkTimeIdx >= 0) {
    const rawTalk = (row[talkTimeIdx] ?? '').trim();
    if (rawTalk) {
      const parsed = formatDurationHms(rawTalk);
      if (parsed && Number.isFinite(parsed.seconds)) return parsed.seconds;
      const n = parseNumericValue(rawTalk);
      if (n !== null && Number.isFinite(n)) return n;
    }
  }
  return null;
}

function findTalkAndMetaIndices(headers: string[]) {
  let talkSecIdx = -1;
  let talkTimeIdx = -1;
  let callStatusIdx = -1;
  let agentIdIdx = -1;
  const agentNameIndices: number[] = [];

  for (let i = 0; i < headers.length; i++) {
    const h = headers[i];
    const k = normalizeHeaderKey(h);
    if (callStatusIdx === -1 && k === 'callstatus') callStatusIdx = i;
    if (agentIdIdx === -1 && isAgentIdHeader(h)) agentIdIdx = i;
    if (isAgentNameHeader(h)) agentNameIndices.push(i);
    if (talkTimeIdx === -1 && (k === 'talktimehis' || k === 'talktimehms')) talkTimeIdx = i;
    if (
      talkSecIdx === -1 &&
      (k === 'talktimetosec' || k === 'talktimeinsec' || k === 'talktimesec' || k === 'talktimeseconds')
    ) {
      talkSecIdx = i;
    }
  }
  if (talkSecIdx === -1 && talkTimeIdx !== -1) {
    for (let i = 0; i < headers.length; i++) {
      if (normalizeHeaderKey(headers[i]) === 'talktime' && i !== talkTimeIdx) {
        talkSecIdx = i;
        break;
      }
    }
  }
  if (talkTimeIdx === -1) {
    for (let i = 0; i < headers.length; i++) {
      if (normalizeHeaderKey(headers[i]) === 'talktime' && i !== talkSecIdx) {
        talkTimeIdx = i;
        break;
      }
    }
  }
  const agentNameIdx = agentNameIndices.length > 0 ? agentNameIndices[0] : -1;
  const dispositionIndices: number[] = [];
  for (let i = 0; i < headers.length; i++) {
    if (isDispositionHeader(headers[i])) dispositionIndices.push(i);
  }
  return {
    talkSecIdx,
    talkTimeIdx,
    callStatusIdx,
    agentIdIdx,
    agentNameIdx,
    agentNameIndices,
    dispositionIndices,
  };
}

function isDispositionHeader(header: string): boolean {
  const k = normalizeHeaderKey(header);
  return (
    k === 'disposition' ||
    k === 'wrapup' ||
    k === 'wrapupdesc' ||
    k === 'wrapupdescription'
  );
}

function consolidateDispositionColumns(
  headers: string[],
  rows: string[][],
  customMap: ReturnType<typeof readSavedWrapupMapping>
): boolean {
  const dispIndices: number[] = [];
  for (let i = 0; i < headers.length; i++) {
    if (isDispositionHeader(headers[i])) dispIndices.push(i);
  }
  if (dispIndices.length === 0) return false;
  const dispCache = new Map<string, string>();
  let changed = false;
  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];
    if (!row || isBlankRow(row)) continue;
    for (let d = 0; d < dispIndices.length; d++) {
      const idx = dispIndices[d];
      const raw = row[idx] ?? '';
      if (!raw) continue;
      let consolidated = dispCache.get(raw);
      if (consolidated === undefined) {
        consolidated = resolveConsolidatedDisposition(raw, customMap);
        if (dispCache.size < 16384) {
          dispCache.set(raw, consolidated);
        }
      }
      if (consolidated !== raw) {
        row[idx] = consolidated;
        changed = true;
      }
    }
  }
  return changed;
}

/**
 * Ensures `Talk Time` is converted from integer `Talk_time_to_sec` (whenever blank,
 * raw seconds, or 00:00:00 while seconds > 0), normalizes `Ring Time` & `Talk Time`,
 * buckets `Call Status` from Talk Time, and auto-extracts `Agent Id` from `Agent Name`
 * when `Agent Id` is empty/null/missing.
 */
function populateTalkTimeFromSeconds(
  headers: string[],
  rows: string[][],
  sampleValues: string[][]
): void {
  const { talkSecIdx, talkTimeIdx, callStatusIdx, agentIdIdx, agentNameIndices } =
    findTalkAndMetaIndices(headers);
  let ringTimeIdx = -1;
  const statusColIndices: number[] = [];

  for (let i = 0; i < headers.length; i++) {
    const k = normalizeHeaderKey(headers[i]);
    if (
      ringTimeIdx === -1 &&
      (k === 'ringtime' || k === 'ringtimehis' || k === 'ringtimehms')
    ) {
      ringTimeIdx = i;
    }
    if (
      k === 'callstatus' ||
      k === 'customerstatus' ||
      k === 'finalcustomerstatus' ||
      k === 'status'
    ) {
      statusColIndices.push(i);
    }
  }

  const hasStatusCols = statusColIndices.length > 0;

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];

    let isAnswered = false;
    if (hasStatusCols) {
      for (let s = 0; s < statusColIndices.length; s++) {
        const val = (row[statusColIndices[s]] ?? '').trim().toLowerCase();
        if (val === 'answered') {
          isAnswered = true;
          break;
        }
      }
    }

    if (ringTimeIdx >= 0) {
      const curRing = normalizeWhitespace(row[ringTimeIdx] ?? '');
      if (isZeroOrEmptyDuration(curRing)) {
        row[ringTimeIdx] = '';
      } else {
        const ringSec = parseDurationOrSecondsInt(curRing);
        if (ringSec !== null && ringSec > 0) {
          const ringStr = String(ringSec);
          row[ringTimeIdx] = ringStr;
          if (sampleValues[ringTimeIdx] && sampleValues[ringTimeIdx].length < 300) {
            sampleValues[ringTimeIdx].push(ringStr);
          }
        } else if (ringSec === 0) {
          row[ringTimeIdx] = '';
        }
      }
    }

    if (talkTimeIdx >= 0 && talkSecIdx >= 0 && talkSecIdx !== talkTimeIdx) {
      const rawSec = normalizeWhitespace(row[talkSecIdx] ?? '');
      const n = rawSec ? parseNumericValue(rawSec) : null;
      const curTalk = normalizeWhitespace(row[talkTimeIdx] ?? '');
      const curLower = curTalk.toLowerCase();
      const isEmptyOrNull =
        curTalk === '' ||
        curLower === 'null' ||
        curLower === 'none' ||
        curLower === 'nan' ||
        curLower === 'n/a' ||
        curLower === 'na' ||
        curTalk === '-' ||
        curTalk === '—';

      if (n !== null && Number.isFinite(n) && n >= 0) {
        const parsedCur = curTalk && !isEmptyOrNull ? parseDurationOrSecondsInt(curTalk) : null;
        if (isEmptyOrNull || parsedCur === null || (parsedCur === 0 && n > 0)) {
          const intStr = String(Math.round(n));
          row[talkTimeIdx] = intStr;
          if (sampleValues[talkTimeIdx] && sampleValues[talkTimeIdx].length < 300) {
            sampleValues[talkTimeIdx].push(intStr);
          }
        } else {
          row[talkTimeIdx] = String(parsedCur);
        }
        row[talkSecIdx] = String(Math.round(n));
      } else if (curTalk && !isEmptyOrNull) {
        const parsedTalk = parseDurationOrSecondsInt(curTalk);
        if (parsedTalk !== null) {
          row[talkTimeIdx] = String(parsedTalk);
        }
      }
    } else if (talkTimeIdx >= 0) {
      const curTalk = normalizeWhitespace(row[talkTimeIdx] ?? '');
      if (curTalk) {
        const parsedTalk = parseDurationOrSecondsInt(curTalk);
        if (parsedTalk !== null) {
          row[talkTimeIdx] = String(parsedTalk);
        }
      }
    }

    // Apply Answered vs non-Answered normalization for empty/zero Talk Time & Talktime seconds
    if (hasStatusCols) {
      if (talkTimeIdx >= 0 && isZeroOrEmptyDuration(row[talkTimeIdx] ?? '')) {
        row[talkTimeIdx] = isAnswered ? '0' : '';
      }
      if (talkSecIdx >= 0 && isZeroOrEmptyDuration(row[talkSecIdx] ?? '')) {
        row[talkSecIdx] = isAnswered ? '0' : '';
      }
    }

    // Bucket Call Status strictly from Talk Time seconds
    if (callStatusIdx >= 0) {
      const talkSec = resolveTalkTimeSecondsForBucket(row, talkSecIdx, talkTimeIdx);
      const bucket = computeCallStatusFromTalkTimeSeconds(talkSec);
      row[callStatusIdx] = bucket;
      if (bucket && sampleValues[callStatusIdx] && sampleValues[callStatusIdx].length < 300) {
        sampleValues[callStatusIdx].push(bucket);
      }
    }

    // Auto-extract integer Agent Id from Agent Name when Agent Id is empty/null/0/non-numeric
    if (agentIdIdx >= 0 && agentNameIndices.length > 0 && !isBlankRow(row)) {
      const resolved = resolveAgentIdForRow(row, agentIdIdx, agentNameIndices);
      if (row[agentIdIdx] !== resolved) {
        row[agentIdIdx] = resolved;
        if (resolved && sampleValues[agentIdIdx] && sampleValues[agentIdIdx].length < 300) {
          sampleValues[agentIdIdx].push(resolved);
        }
      }
    }
  }
}

export function formatCellForDisplay(
  raw: string,
  format: TsColumnFormat,
  headerName?: string
): string {
  const trimmed = normalizeWhitespace(raw);
  if (!trimmed) return '';

  if (headerName && isMsisdnHeader(headerName)) {
    const mInt = parseMsisdnInteger(trimmed);
    return mInt === null ? '' : String(mInt);
  }

  if (
    headerName &&
    isTalkOrRingTimeHeader(headerName) &&
    !isTalkTimeDurationHeader(headerName) &&
    format === 'int'
  ) {
    const secs = parseDurationOrSecondsInt(trimmed);
    return secs === null ? '' : String(secs);
  }

  switch (format) {
    case 'int': {
      const n = parseNumericValue(trimmed);
      if (n === null) return trimmed;
      return String(Math.round(n));
    }
    case 'number': {
      const n = parseNumericValue(trimmed);
      if (n === null) return trimmed;
      return Number.isInteger(n)
        ? n.toLocaleString('en-US')
        : n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    case 'currency': {
      const n = parseNumericValue(trimmed);
      if (n === null) return trimmed;
      return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    case 'percentage': {
      const p = parsePercentageValue(trimmed);
      return p === null ? trimmed : `${(p * 100).toFixed(2)}%`;
    }
    case 'date': {
      const iso = extractDateOnly(trimmed, 'DMY');
      return iso ?? trimmed;
    }
    case 'datetime64': {
      const dt = formatDateTimeIso(trimmed);
      return dt ?? trimmed;
    }
    case 'duration': {
      const d = formatDurationHms(trimmed);
      return d ? d.formatted : trimmed;
    }
    case 'boolean': {
      const b = parseBooleanValue(trimmed);
      return b === null ? trimmed : b ? 'TRUE' : 'FALSE';
    }
    case 'str':
    default:
      return trimmed;
  }
}

export function formatCellForCsv(
  raw: string,
  format: TsColumnFormat,
  headerName?: string
): string {
  const trimmed = normalizeWhitespace(raw);
  if (!trimmed) return '';

  if (headerName && isMsisdnHeader(headerName)) {
    const mInt = parseMsisdnInteger(trimmed);
    return mInt === null ? '' : String(mInt);
  }

  if (
    headerName &&
    isTalkOrRingTimeHeader(headerName) &&
    !isTalkTimeDurationHeader(headerName) &&
    format === 'int'
  ) {
    const secs = parseDurationOrSecondsInt(trimmed);
    return secs === null ? '' : String(secs);
  }

  switch (format) {
    case 'int': {
      const n = parseNumericValue(trimmed);
      return n === null ? trimmed : String(Math.round(n));
    }
    case 'number': {
      const n = parseNumericValue(trimmed);
      return n === null ? trimmed : String(n);
    }
    case 'currency': {
      const n = parseNumericValue(trimmed);
      return n === null ? trimmed : n.toFixed(2);
    }
    case 'percentage': {
      const p = parsePercentageValue(trimmed);
      return p === null ? trimmed : `${(p * 100).toFixed(2)}%`;
    }
    case 'date': {
      return extractDateOnly(trimmed, 'DMY') ?? trimmed;
    }
    case 'datetime64': {
      return formatDateTimeIso(trimmed) ?? trimmed;
    }
    case 'duration': {
      const d = formatDurationHms(trimmed);
      return d ? d.formatted : trimmed;
    }
    case 'boolean': {
      const b = parseBooleanValue(trimmed);
      return b === null ? trimmed : b ? 'TRUE' : 'FALSE';
    }
    case 'str':
    default:
      return trimmed;
  }
}

function cellObjectToRawString(val: unknown): string {
  if (val === undefined || val === null) return '';
  if (val instanceof Date) {
    return `${val.getUTCFullYear()}-${pad2(val.getUTCMonth() + 1)}-${pad2(val.getUTCDate())} ${pad2(
      val.getUTCHours()
    )}:${pad2(val.getUTCMinutes())}:${pad2(val.getUTCSeconds())}`;
  }
  return String(val);
}

export interface ParsedTsSheetEntry {
  sheetName: string;
  sheetKey: string;
  rawRows: number;
  skippedEmptyRows: number;
  grid: string[][];
}

type SheetJsCell = { t?: string; v?: unknown; w?: string };

/**
 * Shared pure workbook/CSV parser usable in both Web Workers and main thread.
 * Uses SheetJS `dense: true` mode so rows are read directly without per-cell
 * `encode_cell` string key allocations or wrapper objects.
 */
export async function parseSingleTsWorkbookFile(
  file: File,
  ext: 'xlsx' | 'xls' | 'csv',
  libs: {
    XLSX?: typeof import('xlsx') | null;
    Papa?: typeof import('papaparse') | null;
  },
  onSubProgress?: (percent: number, approxRows?: number) => void,
  signal?: AbortSignal,
  yieldOnMainThread = false
): Promise<ParsedTsSheetEntry[]> {
  const throwIfAborted = () => {
    if (signal?.aborted) {
      throw new DOMException('Processing cancelled by user.', 'AbortError');
    }
  };
  throwIfAborted();

  const sheetsToAdd: ParsedTsSheetEntry[] = [];
  const { XLSX, Papa } = libs;

  if (ext === 'csv' && Papa) {
    const text = await file.text();
    throwIfAborted();
    onSubProgress?.(20, 0);
    if (yieldOnMainThread) {
      await new Promise((r) => setTimeout(r, 0));
      throwIfAborted();
    }
    const parsed = Papa.parse<string[]>(text, {
      header: false,
      skipEmptyLines: false,
      dynamicTyping: false,
    });
    const allRows = parsed.data ?? [];
    onSubProgress?.(40, 0);
    const rawDataRows = Math.max(0, allRows.length - 1);
    const grid: string[][] = [];
    let lastEmit = performance.now();
    for (let r = 0; r < allRows.length; r++) {
      const row = allRows[r];
      if (Array.isArray(row)) {
        const len = row.length;
        const normalizedRow = new Array<string>(len);
        let nonEmpty = false;
        for (let c = 0; c < len; c++) {
          const v = normalizeWhitespace(row[c] ?? '');
          normalizedRow[c] = v;
          if (v !== '') nonEmpty = true;
        }
        if (nonEmpty) {
          grid.push(normalizedRow);
        }
      }
      if ((r & 4095) === 0 && performance.now() - lastEmit >= 75) {
        throwIfAborted();
        lastEmit = performance.now();
        const subPct = 40 + (r / Math.max(1, allRows.length)) * 48;
        onSubProgress?.(subPct, grid.length);
        if (yieldOnMainThread) {
          await new Promise((r) => setTimeout(r, 0));
          throwIfAborted();
        }
      }
    }
    const parsedDataRows = Math.max(0, grid.length - 1);
    const skippedEmpty = Math.max(0, rawDataRows - parsedDataRows);
    sheetsToAdd.push({
      sheetName: 'Customer Status Wise Details',
      sheetKey: 'customerstatuswisedetails',
      rawRows: rawDataRows,
      skippedEmptyRows: skippedEmpty,
      grid,
    });
    onSubProgress?.(92, parsedDataRows);
    return sheetsToAdd;
  }

  if (XLSX) {
    const buf = await file.arrayBuffer();
    throwIfAborted();
    onSubProgress?.(15, 0);
    if (yieldOnMainThread) {
      await new Promise((r) => setTimeout(r, 0));
      throwIfAborted();
    }
    const wb = XLSX.read(buf, {
      type: 'array',
      dense: true,
      cellDates: false,
      cellText: true,
      cellNF: true,
      cellStyles: false,
    });
    throwIfAborted();
    onSubProgress?.(30, 0);
    if (yieldOnMainThread) {
      await new Promise((r) => setTimeout(r, 0));
      throwIfAborted();
    }

    const totalSheets = wb.SheetNames.length;
    const seenKeysInFile = new Set<string>();
    let lastEmit = performance.now();

    for (let si = 0; si < totalSheets; si++) {
      const rawSheetName = wb.SheetNames[si];
      const ws = wb.Sheets[rawSheetName] as Record<string, unknown> | undefined;
      if (!ws || !ws['!ref']) {
        continue;
      }
      const rng = XLSX.utils.decode_range(ws['!ref'] as string);
      const colCount = Math.max(0, rng.e.c - rng.s.c + 1);
      if (colCount === 0 || rng.e.r < rng.s.r) continue;

      const denseTable = getSheetDenseRows(ws) as Array<Array<SheetJsCell | undefined>> | null;
      const readCell = (
        denseRow: Array<SheetJsCell | undefined> | undefined,
        r: number,
        c: number
      ): SheetJsCell | undefined => {
        if (denseTable) return denseRow?.[c];
        const indexedRow = (ws as unknown as Record<number, SheetJsCell[] | undefined>)[r];
        if (Array.isArray(indexedRow)) return indexedRow[c];
        return ws[XLSX.utils.encode_cell({ r, c })] as SheetJsCell | undefined;
      };

      const cellRawText = (cellObj: SheetJsCell | undefined): string => {
        if (!cellObj || (cellObj.v === undefined && !cellObj.w)) return '';
        return cellObj.w !== undefined && cellObj.w !== ''
          ? cellObj.w
          : cellObjectToRawString(cellObj.v);
      };

      // Probe for best header row in the first 4 rows to skip any title or banner metadata
      // without letting a populated data row override a known header row.
      let startR = rng.s.r;
      let bestHeaderRow = startR;
      let bestHeaderScore = -1;
      const HEADER_PROBE_TOKENS = new Set([
        'msisdn',
        'phonenumber',
        'mobile',
        'mobileno',
        'customernumber',
        'date',
        'datetime',
        'dateandtime',
        'agentid',
        'agentname',
        'final',
        'finalcustomerstatus',
        'customerstatus',
        'customerstatusdetails',
        'customerstatusdetail',
        'customerstatuswise',
        'leadstatus',
        'callstatus',
        'talktime',
        'talktimetosec',
        'ringtime',
        'disposition',
        'status',
        'shift',
        'team',
        'skillname',
        'sbu',
        'campaign',
        'mastercity',
        'order',
      ]);
      for (let testR = startR; testR <= Math.min(startR + 3, rng.e.r); testR++) {
        const denseRow = denseTable ? denseTable[testR] : undefined;
        let nonEmpty = 0;
        let keywordHits = 0;
        for (let c = 0; c < colCount; c++) {
          const rawStr = cellRawText(readCell(denseRow, testR, rng.s.c + c)).trim();
          if (rawStr) {
            nonEmpty++;
            const hk = normalizeHeaderKey(rawStr);
            if (hk && HEADER_PROBE_TOKENS.has(hk)) {
              keywordHits++;
            }
          }
        }
        const score = keywordHits * 100 + nonEmpty;
        if (score > bestHeaderScore) {
          bestHeaderScore = score;
          bestHeaderRow = testR;
        }
      }
      startR = bestHeaderRow;

      const headerDenseRow = denseTable ? denseTable[startR] : undefined;
      const headerRowArr = new Array<string>(colCount);
      for (let c = 0; c < colCount; c++) {
        headerRowArr[c] = cellRawText(readCell(headerDenseRow, startR, rng.s.c + c)).trim();
      }
      const colIsDur = headerRowArr.map((h) => isDurationHeaderName(h));
      const colIsMsisdn = headerRowArr.map((h) => isMsisdnHeader(h));

      const rawDataRows = Math.max(0, rng.e.r - startR);
      const grid: string[][] = [headerRowArr];
      let skippedEmpty = 0;
      const startCol = rng.s.c;

      for (let r = startR + 1; r <= rng.e.r; r++) {
        const denseRow = denseTable ? denseTable[r] : undefined;
        const outRow = new Array<string>(colCount);
        let hasVal = false;
        for (let c = 0; c < colCount; c++) {
          const cellObj = denseTable
            ? denseRow?.[startCol + c]
            : readCell(undefined, r, startCol + c);
          if (!cellObj || (cellObj.v === undefined && !cellObj.w)) {
            outRow[c] = '';
            continue;
          }
          const val = cellObj.v;
          const type = cellObj.t;
          const rawStr =
            cellObj.w !== undefined && cellObj.w !== ''
              ? cellObj.w
              : cellObjectToRawString(val);
          let strVal = '';
          if (colIsDur[c] && type === 'n' && typeof val === 'number') {
            if (val >= 0 && val < 1) {
              strVal = String(Math.round(val * 86_400));
            } else if (rawStr && (rawStr.includes(':') || rawStr.includes('-'))) {
              const secs = parseDurationOrSecondsInt(rawStr);
              strVal = secs !== null ? String(secs) : normalizeWhitespace(rawStr);
            } else {
              strVal = normalizeWhitespace(cellObjectToRawString(val));
            }
          } else if (colIsMsisdn[c]) {
            if (type === 'n' && typeof val === 'number') {
              strVal = normalizeValidMsisdnString(val);
            } else {
              strVal = normalizeValidMsisdnString(
                rawStr !== '' ? rawStr : cellObjectToRawString(val)
              );
            }
          } else if (rawStr !== '') {
            strVal = normalizeWhitespace(rawStr);
          } else {
            strVal = normalizeWhitespace(cellObjectToRawString(val));
          }
          if (strVal !== '') hasVal = true;
          outRow[c] = strVal;
        }
        if (hasVal) {
          grid.push(outRow);
        } else {
          skippedEmpty++;
        }
        if ((r & 2047) === 0 && performance.now() - lastEmit >= 75) {
          throwIfAborted();
          lastEmit = performance.now();
          const sheetFrac =
            (si + (r - startR) / Math.max(1, rawDataRows)) / Math.max(1, totalSheets);
          const subPct = Math.min(88, 30 + sheetFrac * 58);
          onSubProgress?.(subPct, grid.length - 1);
          if (yieldOnMainThread) {
            await new Promise((r) => setTimeout(r, 0));
            throwIfAborted();
          }
        }
      }

      const { canonicalName, canonicalKey } = canonicalizeTsSheetName(rawSheetName, totalSheets);
      // Exclude redundant "Previous Call Details" tab (keep "Previous Day Call Details" instead).
      if (canonicalKey === 'previouscalldetails') {
        continue;
      }
      // Deduplicate normalized keys inside the same workbook (e.g., SBO + SBU Wise Summary).
      if (seenKeysInFile.has(canonicalKey)) {
        continue;
      }
      seenKeysInFile.add(canonicalKey);

      sheetsToAdd.push({
        sheetName: canonicalName,
        sheetKey: canonicalKey,
        rawRows: rawDataRows,
        skippedEmptyRows: skippedEmpty,
        grid,
      });
      const sheetPct = 30 + ((si + 1) / Math.max(1, totalSheets)) * 60;
      onSubProgress?.(sheetPct, Math.max(0, grid.length - 1));
      if (yieldOnMainThread) {
        await new Promise((r) => setTimeout(r, 0));
        throwIfAborted();
      }
    }
  }

  return sheetsToAdd;
}

export interface TsFileStat {
  id: string;
  fileName: string;
  parsedDate: string | null;
  dateLabel: string | null;
  rowsParsed: number; // Strictly Customer Status Wise Details row count
  targetSheetName: string | null;
  allSheetsTotalRows: number;
  sheetsFound: string[];
  perSheetCounts: Array<{
    sheetName: string;
    rawRows: number;
    parsedRows: number;
    skippedEmptyRows: number;
  }>;
  status: 'ok' | 'warning' | 'error';
  message?: string;
}

export interface TsCombineDiagnostics {
  totalFiles: number;
  filesProcessed: number;
  skippedInvalidFiles: number;
  targetSheetName: string;
  targetSheetRowCount: number;
  totalRowsParsed: number; // Sum of target sheet rows across files (source-locked)
  totalRowsCombined: number; // Strictly target sheet UI-bound row count (never cross-sheet summed)
  allTabsRowSum: number; // Cross-tab total kept separately for audit diagnostics only
  sheetStats: TsSheetDiagnostic[];
  matchedFileDates: TsMatchedFileMetadata[];
  fileStats: TsFileStat[];
}

export async function processAndCombineTsWorkbooks(
  files: DiscoveredTsFile[],
  globalFormats: Record<string, TsColumnFormat>,
  onProgress?: (progress: TsProcessProgress) => void,
  onFileProgress?: (fileId: string, status: TsFileProcessStatus) => void,
  customerStatusLookup?: Map<number, string>,
  allCityColdLookup?: Map<number, string> | null,
  signal?: AbortSignal
): Promise<{
  sheets: CombinedSheetData[];
  fileRowCounts: Record<string, number>;
  diagnostics: TsCombineDiagnostics;
}> {
  const throwIfAborted = () => {
    if (signal?.aborted) {
      throw new DOMException('Processing cancelled by user.', 'AbortError');
    }
  };
  throwIfAborted();

  if (files.length === 0) {
    return {
      sheets: [],
      fileRowCounts: {},
      diagnostics: {
        totalFiles: 0,
        filesProcessed: 0,
        skippedInvalidFiles: 0,
        targetSheetName: 'Customer Status Wise Details',
        targetSheetRowCount: 0,
        totalRowsParsed: 0,
        totalRowsCombined: 0,
        allTabsRowSum: 0,
        sheetStats: [],
        matchedFileDates: [],
        fileStats: [],
      },
    };
  }

  // Defense-in-depth: strictly enforce renamed filename pattern before reading any file.
  const eligibleFiles: Array<{ item: DiscoveredTsFile; parsed: ParsedTsFileDateResult }> = [];
  const rejectedStats: TsFileStat[] = [];
  for (const item of files) {
    const parsed = parseTsCallDetailsFileDate(item.fileName);
    if (!parsed) {
      rejectedStats.push({
        id: item.id,
        fileName: item.fileName,
        parsedDate: null,
        dateLabel: null,
        rowsParsed: 0,
        targetSheetName: null,
        allSheetsTotalRows: 0,
        sheetsFound: [],
        perSheetCounts: [],
        status: 'warning',
        message: 'Skipped: filename does not match telesales_call_details_<DD-MMM-YYYY>.<ext>',
      });
      onFileProgress?.(item.id, {
        percent: 100,
        status: 'error',
        rows: 0,
        error: 'Filename does not match telesales_call_details_<DD-MMM-YYYY>',
      });
      continue;
    }
    eligibleFiles.push({ item, parsed });
  }

  if (eligibleFiles.length === 0) {
    return {
      sheets: [],
      fileRowCounts: {},
      diagnostics: {
        totalFiles: files.length,
        filesProcessed: 0,
        skippedInvalidFiles: rejectedStats.length,
        targetSheetName: 'Customer Status Wise Details',
        targetSheetRowCount: 0,
        totalRowsParsed: 0,
        totalRowsCombined: 0,
        allTabsRowSum: 0,
        sheetStats: [],
        matchedFileDates: [],
        fileStats: rejectedStats,
      },
    };
  }

  interface Accumulator {
    name: string;
    normalizedKey: string;
    headers: string[];
    headerIndexMap: Map<string, number>;
    rows: string[][];
    rawRowCount: number;
    skippedEmptyRows: number;
    parsedRowCount: number;
    sourceFileNames: Set<string>;
    sourceFileMetaMap: Map<string, TsMatchedFileMetadata>;
    sampleValues: string[][];
  }

  const sheetMap = new Map<string, Accumulator>();
  const sheetOrder: string[] = [];
  const fileRowCounts: Record<string, number> = {};
  const fileStats: TsFileStat[] = [...rejectedStats];
  const matchedFileDates: TsMatchedFileMetadata[] = [];
  let totalTargetRowsLoaded = 0;

  const filePercents = new Float64Array(eligibleFiles.length);
  const fileApproxRows = new Float64Array(eligibleFiles.length);
  const totalBytesAll = Math.max(
    1,
    eligibleFiles.reduce((sum, e) => sum + Math.max(100_000, e.item.size), 0)
  );
  let lastProgressDispatch = 0;
  let activeFileLabel = eligibleFiles[0]?.item.fileName ?? '';
  let filesCompletedCount = 0;

  const emitAggregateProgress = (force = false) => {
    if (signal?.aborted) return;
    const now = performance.now();
    if (!force && now - lastProgressDispatch < 80) return;
    lastProgressDispatch = now;

    let doneWeight = 0;
    let approxTotal = 0;
    for (let i = 0; i < eligibleFiles.length; i++) {
      const w = Math.max(100_000, eligibleFiles[i].item.size);
      doneWeight += (filePercents[i] / 100) * w;
      approxTotal += fileApproxRows[i];
    }
    const overallPct = Math.min(
      95,
      Math.round((doneWeight / totalBytesAll) * 92 * 100) / 100
    );
    onProgress?.({
      phase:
        filesCompletedCount >= eligibleFiles.length
          ? 'Combining & cross-checking sheets…'
          : `Processing ${Math.min(filesCompletedCount + 1, eligibleFiles.length)}/${eligibleFiles.length} files…`,
      fileIndex: Math.min(eligibleFiles.length, Math.max(1, filesCompletedCount + 1)),
      totalFiles: eligibleFiles.length,
      fileName: activeFileLabel,
      percent: overallPct,
      rowsLoaded: Math.max(totalTargetRowsLoaded, Math.round(approxTotal)),
    });
  };

  const mergeParsedFileAt = (
    fi: number,
    sheetsToAdd: ParsedTsSheetEntry[],
    fileError: string | null
  ) => {
    const { item, parsed: parsedFileDate } = eligibleFiles[fi];
    const perSheetCounts: TsFileStat['perSheetCounts'] = [];
    let allSheetsTotalRows = 0;

    for (const { sheetName, sheetKey, rawRows, skippedEmptyRows, grid } of sheetsToAdd) {
      if (grid.length <= 1) {
        perSheetCounts.push({
          sheetName,
          rawRows,
          parsedRows: 0,
          skippedEmptyRows,
        });
        continue;
      }
      const isDetailsTab = isCustomerStatusWiseDetailsSheet(sheetName, sheetKey);
      const rawFileHeaders = (grid[0] ?? []).map((h, idx) => normalizeWhitespace(h) || `Column ${idx + 1}`);
      const fileHeaders = rawFileHeaders.map((raw) =>
        isDetailsTab ? renameCustomerStatusDetailsHeader(raw) : raw
      );
      if (fileHeaders.length === 0) continue;

      let acc = sheetMap.get(sheetKey);
      if (!acc) {
        const headerIndexMap = new Map<string, number>();
        fileHeaders.forEach((h, idx) => {
          const hk = normalizeHeaderKey(h) || `__col_${idx}`;
          if (!headerIndexMap.has(hk)) headerIndexMap.set(hk, idx);
        });
        acc = {
          name: sheetName.trim(),
          normalizedKey: sheetKey,
          headers: [...fileHeaders],
          headerIndexMap,
          rows: [],
          rawRowCount: 0,
          skippedEmptyRows: 0,
          parsedRowCount: 0,
          sourceFileNames: new Set<string>(),
          sourceFileMetaMap: new Map<string, TsMatchedFileMetadata>(),
          sampleValues: fileHeaders.map(() => []),
        };
        sheetMap.set(sheetKey, acc);
        sheetOrder.push(sheetKey);
      }

      const colMapping = new Array<number>(fileHeaders.length);
      for (let c = 0; c < fileHeaders.length; c++) {
        const h = fileHeaders[c];
        const hk = normalizeHeaderKey(h) || `__col_${c}`;
        let targetIdx = acc.headerIndexMap.get(hk);
        if (targetIdx === undefined) {
          targetIdx = acc.headers.length;
          acc.headers.push(h);
          acc.headerIndexMap.set(hk, targetIdx);
          acc.sampleValues.push([]);
        }
        colMapping[c] = targetIdx;
      }

      // Detect whether multiple source columns in this file collide onto the same target index
      // (e.g. 'Customer Status' and 'Customer Status Details' both mapping to 'Final Customer Status').
      const colIsStatus = fileHeaders.map((h) => isCustomerOrLeadStatusHeader(h));
      const destUsedCount = new Map<number, number>();
      let hasDestCollision = false;
      for (let c = 0; c < colMapping.length; c++) {
        const d = colMapping[c];
        const nextCount = (destUsedCount.get(d) ?? 0) + 1;
        destUsedCount.set(d, nextCount);
        if (nextCount > 1) hasDestCollision = true;
      }

      const targetWidth = acc.headers.length;
      const exactMatch =
        !hasDestCollision &&
        fileHeaders.length === targetWidth &&
        colMapping.every((targetIdx, srcIdx) => targetIdx === srcIdx);

      acc.sourceFileNames.add(item.fileName);
      acc.rawRowCount += rawRows;
      acc.skippedEmptyRows += skippedEmptyRows;
      let sheetRowsFromFile = 0;

      for (let r = 1; r < grid.length; r++) {
        const srcRow = grid[r];
        if (!srcRow || srcRow.length === 0) continue;
        if (exactMatch && srcRow.length === targetWidth) {
          // Zero-copy push: srcRow already owns its backing array exclusively for this merge
          let hasAnyValue = false;
          for (let c = 0; c < targetWidth; c++) {
            const v = srcRow[c];
            if (v !== '') {
              hasAnyValue = true;
              if (acc.sampleValues[c].length < 300) acc.sampleValues[c].push(v);
            }
          }
          if (hasAnyValue) {
            acc.rows.push(srcRow);
            acc.parsedRowCount++;
            sheetRowsFromFile++;
            allSheetsTotalRows++;
          } else {
            acc.skippedEmptyRows++;
          }
          continue;
        }

        let hasAnyValue = false;
        const outRow = new Array<string>(targetWidth).fill('');
        if (exactMatch) {
          for (let c = 0; c < srcRow.length && c < targetWidth; c++) {
            const v = srcRow[c] ?? '';
            outRow[c] = v;
            if (v !== '') {
              hasAnyValue = true;
              if (acc.sampleValues[c].length < 300) acc.sampleValues[c].push(v);
            }
          }
        } else {
          for (let c = 0; c < srcRow.length; c++) {
            const v = srcRow[c] ?? '';
            const dest = colMapping[c];
            if (dest === undefined) continue;
            if (outRow[dest] === '') {
              outRow[dest] = v;
            } else if (v !== '') {
              if (colIsStatus[c]) {
                // On colliding status columns, preserve cohort / Created=0 over non-cohort values,
                // otherwise prefer Final Customer Status over earlier columns.
                const curIsProtected =
                  isOldCustomerStatus(outRow[dest]) || isExplicitCreateZeroStatus(outRow[dest]);
                const nextIsProtected = isOldCustomerStatus(v) || isExplicitCreateZeroStatus(v);
                if (!curIsProtected && nextIsProtected) {
                  outRow[dest] = v;
                } else if (
                  normalizeHeaderKey(rawFileHeaders[c] ?? '') === 'finalcustomerstatus' &&
                  curIsProtected === nextIsProtected
                ) {
                  outRow[dest] = v;
                }
              } else {
                outRow[dest] = v;
              }
            }
            if (v !== '') {
              hasAnyValue = true;
              if (acc.sampleValues[dest].length < 300) acc.sampleValues[dest].push(v);
            }
          }
        }
        if (hasAnyValue) {
          acc.rows.push(outRow);
          acc.parsedRowCount++;
          sheetRowsFromFile++;
          allSheetsTotalRows++;
        } else {
          acc.skippedEmptyRows++;
        }
      }

      perSheetCounts.push({
        sheetName,
        rawRows,
        parsedRows: sheetRowsFromFile,
        skippedEmptyRows,
      });

      const prevMeta = acc.sourceFileMetaMap.get(item.id);
      acc.sourceFileMetaMap.set(item.id, {
        fileName: item.fileName,
        parsedDate: parsedFileDate.isoDate,
        dateLabel: parsedFileDate.dateLabel,
        rowsParsed: (prevMeta?.rowsParsed ?? 0) + sheetRowsFromFile,
      });
    }

    // Source-lock this file's Row Count strictly to Customer Status Wise Details (never sum other tabs!)
    const targetNameInFile = pickTargetStatusSheetName(perSheetCounts.map((p) => p.sheetName));
    const targetEntry = targetNameInFile
      ? perSheetCounts.find((p) => p.sheetName === targetNameInFile) ?? null
      : null;
    const thisFileTargetRows = targetEntry ? targetEntry.parsedRows : 0;
    totalTargetRowsLoaded += thisFileTargetRows;
    fileRowCounts[item.id] = thisFileTargetRows;
    fileApproxRows[fi] = thisFileTargetRows;

    const statStatus = fileError
      ? 'error'
      : allSheetsTotalRows === 0 || !targetEntry
        ? 'warning'
        : 'ok';
    const statMsg = fileError
      ? fileError
      : !targetEntry
        ? 'Sheet "Customer Status Wise Details" not found in this file'
        : thisFileTargetRows === 0
          ? '0 data rows in Customer Status Wise Details'
          : undefined;

    fileStats.push({
      id: item.id,
      fileName: item.fileName,
      parsedDate: parsedFileDate.isoDate,
      dateLabel: parsedFileDate.dateLabel,
      rowsParsed: thisFileTargetRows,
      targetSheetName: targetEntry?.sheetName ?? null,
      allSheetsTotalRows,
      sheetsFound: perSheetCounts.map((p) => p.sheetName),
      perSheetCounts,
      status: statStatus,
      message: statMsg,
    });
    matchedFileDates.push({
      fileName: item.fileName,
      parsedDate: parsedFileDate.isoDate,
      dateLabel: parsedFileDate.dateLabel,
      rowsParsed: thisFileTargetRows,
    });

    filePercents[fi] = 100;
    filesCompletedCount++;
    onFileProgress?.(item.id, {
      percent: 100,
      status: statStatus === 'error' ? 'error' : 'done',
      rows: thisFileTargetRows,
      error: fileError ?? undefined,
    });
    emitAggregateProgress(true);
  };

  interface CompletedFilePayload {
    sheetsToAdd: ParsedTsSheetEntry[];
    fileError: string | null;
  }

  const completedQueue = new Array<CompletedFilePayload | undefined>(eligibleFiles.length);
  let nextMergeIdx = 0;

  const flushContiguousMerges = () => {
    while (nextMergeIdx < eligibleFiles.length && completedQueue[nextMergeIdx] !== undefined) {
      const payload = completedQueue[nextMergeIdx]!;
      completedQueue[nextMergeIdx] = undefined;
      mergeParsedFileAt(nextMergeIdx, payload.sheetsToAdd, payload.fileError);
      nextMergeIdx++;
    }
  };

  let workersUsed = false;
  if (typeof Worker !== 'undefined') {
    const cores =
      typeof navigator !== 'undefined' && navigator.hardwareConcurrency
        ? navigator.hardwareConcurrency
        : 4;
    const poolSize =
      eligibleFiles.length === 1
        ? 1
        : Math.max(1, Math.min(Math.max(2, cores - 1), 6, eligibleFiles.length));

    const workers: Worker[] = [];
    try {
      for (let i = 0; i < poolSize; i++) {
        workers.push(
          new Worker(new URL('../workers/tsCallDetailsWorker.ts', import.meta.url), {
            type: 'module',
          })
        );
      }
      workersUsed = true;
    } catch {
      for (const w of workers) {
        try {
          w.terminate();
        } catch {
          // Ignore cleanup errors
        }
      }
      workers.length = 0;
    }

    if (workersUsed && workers.length > 0) {
      const pendingTasks = new Map<
        number,
        {
          fi: number;
          resolve: (res: CompletedFilePayload) => void;
          reject: (err: unknown) => void;
        }
      >();
      let nextTaskId = 1;
      let cursor = 0;

      const terminateAllWorkers = () => {
        for (const w of workers) {
          w.onmessage = null;
          w.onerror = null;
          try {
            w.terminate();
          } catch {
            // Ignore cleanup errors
          }
        }
      };

      const onAbort = () => {
        terminateAllWorkers();
        const abortErr = new DOMException('Processing cancelled by user.', 'AbortError');
        pendingTasks.forEach((entry) => entry.reject(abortErr));
        pendingTasks.clear();
      };
      signal?.addEventListener('abort', onAbort, { once: true });

      for (const worker of workers) {
        worker.onmessage = (e: MessageEvent) => {
          if (signal?.aborted) return;
          const msg = e.data;
          if (!msg) return;
          const taskEntry = pendingTasks.get(msg.taskId);
          if (!taskEntry) return;

          if (msg.type === 'PROGRESS') {
            const { fi } = taskEntry;
            const item = eligibleFiles[fi].item;
            const subPct = Math.min(99, Math.max(2, Number(msg.percent) || 0));
            const approxRows = Math.max(0, Number(msg.approxRows) || 0);
            filePercents[fi] = subPct;
            fileApproxRows[fi] = Math.max(fileApproxRows[fi], approxRows);
            activeFileLabel = item.fileName;
            onFileProgress?.(item.id, {
              percent: Math.round(subPct * 100) / 100,
              status: 'processing',
              rows: approxRows > 0 ? approxRows : undefined,
            });
            emitAggregateProgress(false);
          } else if (msg.type === 'DONE') {
            pendingTasks.delete(msg.taskId);
            taskEntry.resolve({
              sheetsToAdd: (msg.sheetsToAdd as ParsedTsSheetEntry[]) ?? [],
              fileError: (msg.error as string | null) ?? null,
            });
          }
        };
        worker.onerror = (err) => {
          if (signal?.aborted) return;
          const message = err?.message || 'Worker error while reading Call Details file.';
          pendingTasks.forEach((entry, tid) => {
            pendingTasks.delete(tid);
            entry.resolve({ sheetsToAdd: [], fileError: message });
          });
        };
      }

      const runWorkerLoop = async (worker: Worker) => {
        while (!signal?.aborted && cursor < eligibleFiles.length) {
          const fi = cursor++;
          const { item } = eligibleFiles[fi];
          const taskId = nextTaskId++;
          activeFileLabel = item.fileName;
          filePercents[fi] = 4;
          onFileProgress?.(item.id, { percent: 4, status: 'processing' });
          emitAggregateProgress(false);

          const res = await new Promise<CompletedFilePayload>((resolve, reject) => {
            if (signal?.aborted) {
              reject(new DOMException('Processing cancelled by user.', 'AbortError'));
              return;
            }
            pendingTasks.set(taskId, { fi, resolve, reject });
            worker.postMessage({
              type: 'PARSE_TS_FILE',
              taskId,
              file: item.file,
              ext: item.ext,
            });
          });

          throwIfAborted();
          completedQueue[fi] = res;
          flushContiguousMerges();
        }
      };

      try {
        await Promise.all(workers.map((w) => runWorkerLoop(w)));
      } finally {
        signal?.removeEventListener('abort', onAbort);
        terminateAllWorkers();
      }
      throwIfAborted();
    }
  }

  if (!workersUsed) {
    const needsXlsx = eligibleFiles.some(({ item }) => item.ext === 'xlsx' || item.ext === 'xls');
    const needsCsv = eligibleFiles.some(({ item }) => item.ext === 'csv');

    const [XLSXMod, PapaMod] = await Promise.all([
      needsXlsx ? import('xlsx') : Promise.resolve(null),
      needsCsv ? import('papaparse') : Promise.resolve(null),
    ]);

    const XLSX = XLSXMod
      ? (XLSXMod as unknown as { utils?: unknown }).utils
        ? XLSXMod
        : (XLSXMod as unknown as { default: typeof import('xlsx') }).default
      : null;
    const Papa = PapaMod
      ? typeof (PapaMod as unknown as { parse?: unknown }).parse === 'function'
        ? PapaMod
        : (PapaMod as unknown as { default: typeof import('papaparse') }).default
      : null;

    for (let fi = 0; fi < eligibleFiles.length; fi++) {
      throwIfAborted();
      const { item } = eligibleFiles[fi];
      activeFileLabel = item.fileName;
      filePercents[fi] = 5;
      onFileProgress?.(item.id, { percent: 5, status: 'processing' });
      emitAggregateProgress(false);

      let sheetsToAdd: ParsedTsSheetEntry[] = [];
      let fileError: string | null = null;
      try {
        sheetsToAdd = await parseSingleTsWorkbookFile(
          item.file,
          item.ext,
          { XLSX, Papa },
          (subPctRaw, approxRows = 0) => {
            if (signal?.aborted) return;
            const subPct = Math.min(99, Math.max(5, Math.round(subPctRaw * 100) / 100));
            filePercents[fi] = subPct;
            fileApproxRows[fi] = Math.max(fileApproxRows[fi], approxRows);
            onFileProgress?.(item.id, {
              percent: subPct,
              status: 'processing',
              rows: approxRows > 0 ? approxRows : undefined,
            });
            emitAggregateProgress(false);
          },
          signal,
          true
        );
      } catch (err) {
        if ((err instanceof DOMException && err.name === 'AbortError') || signal?.aborted) {
          throw err;
        }
        fileError = err instanceof Error ? err.message : String(err);
        console.error(`[TS Call Details] Error reading file ${item.fileName}:`, err);
      }

      mergeParsedFileAt(fi, sheetsToAdd, fileError);
    }
  }

  // Render ONLY exact imported sheets (no synthetic tabs, no redundant "Previous Call Details",
  // "SBO" normalized to "SBU", and "Grand Total" rows stripped from all "*Summary" tabs).
  const findColIdx = (headers: string[], exactKeys: string[], containsKeys: string[] = []): number => {
    const norms = headers.map((h) => normalizeHeaderKey(h));
    for (const ek of exactKeys) {
      const i = norms.indexOf(ek);
      if (i !== -1) return i;
    }
    for (const ck of containsKeys) {
      const i = norms.findIndex((n) => n.includes(ck));
      if (i !== -1) return i;
    }
    return -1;
  };

  const getSortableDateKey = (val: string): string => {
    const trimmed = val.trim();
    const parts = parseDatePartsSmart(trimmed, 'DMY');
    if (!parts) return trimmed;
    const datePart = `${parts.year}-${pad2(parts.month)}-${pad2(parts.day)}`;
    return parts.hasTime
      ? `${datePart} ${pad2(parts.hour)}:${pad2(parts.minute)}:${pad2(parts.second)}`
      : datePart;
  };


  const buildPreviousCallDetailsLayout = (
    headers: string[],
    rows: string[][]
  ): { rows: string[][]; separatorCount: number; usedTwoBlockLayout: boolean } => {
    const nonBlank = rows.filter((r) => !isBlankRow(r));
    const dateIdx = findColIdx(headers, ['date', 'calldate', 'datetime'], ['date']);
    const statusIdx = findColIdx(
      headers,
      ['status', 'callstatus', 'finalcallstatus', 'finalcustomerstatus'],
      ['callstatus', 'status']
    );

    const sortByDateAsc = (list: string[][]): string[][] => {
      if (dateIdx === -1) return [...list];
      return list
        .map((row, idx) => ({ row, idx, key: getSortableDateKey(row[dateIdx] ?? '') }))
        .sort((a, b) => a.key.localeCompare(b.key) || a.idx - b.idx)
        .map((x) => x.row);
    };

    if (statusIdx === -1) {
      return { rows: sortByDateAsc(nonBlank), separatorCount: 0, usedTwoBlockLayout: false };
    }

    const dashBlock: string[][] = [];
    const answeredBlock: string[][] = [];
    for (const row of nonBlank) {
      const st = (row[statusIdx] ?? '').trim();
      const stLower = st.toLowerCase();
      if (st === '-') {
        dashBlock.push(row);
      } else if (stLower === 'answered') {
        answeredBlock.push(row);
      }
    }

    if (dashBlock.length === 0 && answeredBlock.length === 0) {
      return { rows: sortByDateAsc(nonBlank), separatorCount: 0, usedTwoBlockLayout: false };
    }

    const sortedDash = sortByDateAsc(dashBlock);
    const sortedAnswered = sortByDateAsc(answeredBlock);
    const out: string[][] = [...sortedDash];
    let separatorCount = 0;
    if (sortedDash.length > 0 && sortedAnswered.length > 0) {
      out.push(new Array<string>(headers.length).fill(''));
      separatorCount = 1;
    }
    out.push(...sortedAnswered);
    return { rows: out, separatorCount, usedTwoBlockLayout: true };
  };

  const makeSampleValues = (headers: string[], rows: string[][]): string[][] => {
    const samples: string[][] = headers.map(() => []);
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      for (let c = 0; c < headers.length; c++) {
        const v = (row[c] ?? '').trim();
        if (v && samples[c].length < 300) samples[c].push(v);
      }
    }
    return samples;
  };

  const makeColumns = (headers: string[], samples: string[][]): TsColumnFormatConfig[] =>
    headers.map((h, idx) => ({
      name: h,
      normalizedKey: normalizeHeaderKey(h) || `col_${idx}`,
      inferredFormat: inferColumnFormat(h, samples[idx] ?? [], globalFormats),
      overrideFormat: null,
    }));

  // Build ONLY sheets that actually exist in the imported file(s)
  const builtSheetMap = new Map<string, CombinedSheetData>();
  for (const key of sheetOrder) {
    throwIfAborted();
    const acc = sheetMap.get(key)!;
    // Skip redundant Previous Call Details tab, extra customer_status/customersource tabs, and deduplicate by normalized key
    if (
      isRedundantPreviousCallDetailsSheet(acc.normalizedKey) ||
      acc.normalizedKey === 'customerstatus' ||
      acc.normalizedKey === 'customersource' ||
      builtSheetMap.has(acc.normalizedKey)
    ) {
      continue;
    }
    if (isCustomerStatusWiseDetailsSheet(acc.name, acc.normalizedKey)) {
      acc.headers = acc.headers.map(renameCustomerStatusDetailsHeader);
    }
    const width = acc.headers.length;
    for (let r = 0; r < acc.rows.length; r++) {
      if (acc.rows[r].length < width) {
        const padded = new Array<string>(width).fill('');
        for (let c = 0; c < acc.rows[r].length; c++) padded[c] = acc.rows[r][c];
        acc.rows[r] = padded;
      }
    }
    populateTalkTimeFromSeconds(acc.headers, acc.rows, acc.sampleValues);

    let finalRows = acc.rows;
    let separatorRowCount = 0;
    let parsedCount = acc.parsedRowCount;
    let sampleValues = acc.sampleValues;

    const isDetailsSheet = isCustomerStatusWiseDetailsSheet(acc.name, acc.normalizedKey);
    const hasAnyLookup = Boolean(
      (customerStatusLookup && customerStatusLookup.size > 0) ||
        (allCityColdLookup && allCityColdLookup.size > 0)
    );
    if (isDetailsSheet) {
      ensureFinalColumnFirstInCustomerStatusDetails(
        acc.headers,
        finalRows,
        sampleValues,
        customerStatusLookup,
        CUSTOMER_STATUS_FALLBACK,
        allCityColdLookup
      );
    } else if (hasAnyLookup) {
      applyCustomerStatusCrossCheck(
        acc.headers,
        finalRows,
        sampleValues,
        customerStatusLookup ?? new Map<number, string>(),
        CUSTOMER_STATUS_FALLBACK,
        false,
        allCityColdLookup
      );
    } else {
      const statusCols = findAllCustomerStatusColIndices(acc.headers);
      if (statusCols.length > 0) {
        for (let r = 0; r < finalRows.length; r++) {
          const row = finalRows[r];
          if (!row || isBlankRow(row)) continue;
          for (let i = 0; i < statusCols.length; i++) {
            const sc = statusCols[i];
            const cur = normalizeWhitespace(row[sc] ?? '');
            if (cur) {
              const canon = canonicalizeCohortOrCreateZeroStatus(cur);
              if (canon !== row[sc]) row[sc] = canon;
            }
          }
        }
        if (acc.headers.some(isFinalClassificationHeader)) {
          syncFinalClassificationColumns(
            acc.headers,
            finalRows,
            sampleValues,
            statusCols[0],
            CUSTOMER_STATUS_FALLBACK
          );
        }
      }
    }

    normalizeStatusWiseLabelsInSheet(
      acc.name,
      acc.normalizedKey,
      acc.headers,
      finalRows,
      sampleValues
    );

    if (acc.normalizedKey === 'statuswisesummary') {
      finalRows = aggregateStatusWiseSummaryRows(acc.headers, finalRows);
      parsedCount = finalRows.length;
      sampleValues = makeSampleValues(acc.headers, finalRows);
    }

    if (isSummarySheetName(acc.name)) {
      const before = finalRows.length;
      finalRows = finalRows.filter((row) => !isGrandTotalRow(row));
      const stripped = before - finalRows.length;
      if (stripped > 0) {
        parsedCount = finalRows.length;
        sampleValues = makeSampleValues(acc.headers, finalRows);
      }
    }

    // Globally filter out rows with invalid MSISDN / ms_isdn values and normalize valid ones to 10-digit integers
    {
      const msisdnColIdx = acc.headers.findIndex(isMsisdnHeader);
      if (msisdnColIdx >= 0) {
        const validRows: string[][] = [];
        let droppedMsisdn = 0;
        for (let r = 0; r < finalRows.length; r++) {
          const row = finalRows[r];
          if (isBlankRow(row)) {
            validRows.push(row);
            continue;
          }
          const mInt = normalizeValidMsisdn(row[msisdnColIdx] ?? '');
          if (mInt === null) {
            droppedMsisdn++;
            continue;
          }
          row[msisdnColIdx] = String(mInt);
          validRows.push(row);
        }
        if (droppedMsisdn > 0) {
          finalRows = validRows;
          parsedCount = finalRows.length;
          sampleValues = makeSampleValues(acc.headers, finalRows);
        }
      }
    }

    // Consolidate Disposition / Wrap-Up variants into unified canonical labels before row deduplication
    if (consolidateDispositionColumns(acc.headers, finalRows, readSavedWrapupMapping())) {
      sampleValues = makeSampleValues(acc.headers, finalRows);
    }

    // Automatically deduplicate rows across all combined tabs (preserving first unique occurrence)
    {
      const dedupWidth = acc.headers.length;
      const seenRows = new Set<string>();
      const deduped: string[][] = [];
      let dupCount = 0;
      for (let r = 0; r < finalRows.length; r++) {
        const row = finalRows[r];
        if (isBlankRow(row)) {
          deduped.push(row);
          continue;
        }
        let sig = '';
        for (let c = 0; c < dedupWidth; c++) {
          if (c > 0) sig += '\x1f';
          sig += normalizeWhitespace(row[c] ?? '');
        }
        if (seenRows.has(sig)) {
          dupCount++;
        } else {
          seenRows.add(sig);
          deduped.push(row);
        }
      }
      if (dupCount > 0) {
        finalRows = deduped;
        parsedCount = finalRows.length;
        sampleValues = makeSampleValues(acc.headers, finalRows);
      }
    }

    if (acc.normalizedKey === 'previousdaycalldetails') {
      const laid = buildPreviousCallDetailsLayout(acc.headers, finalRows);
      finalRows = laid.rows;
      separatorRowCount = laid.separatorCount;
      parsedCount = finalRows.length - separatorRowCount;
    }

    // Final guarantee: populate missing/0/non-numeric Agent IDs from Agent Name AFTER all mapping,
    // merging, normalization, deduplication, and layout sorting so nothing can overwrite them.
    populateAgentIdsFromNames(acc.headers, finalRows, sampleValues);

    builtSheetMap.set(acc.normalizedKey, {
      name: acc.name,
      normalizedKey: acc.normalizedKey,
      headers: acc.headers,
      rows: finalRows,
      rawRowCount: acc.rawRowCount,
      skippedEmptyRows: acc.skippedEmptyRows,
      parsedRowCount: parsedCount,
      separatorRowCount,
      sourceFileCount: acc.sourceFileNames.size,
      sourceFileNames: Array.from(acc.sourceFileNames),
      sourceFiles: Array.from(acc.sourceFileMetaMap.values()).sort((a, b) =>
        a.parsedDate.localeCompare(b.parsedDate) || a.fileName.localeCompare(b.fileName)
      ),
      columns: makeColumns(acc.headers, sampleValues),
      sampleValues,
    });
  }

  const TAB_ORDER_RANK: Record<string, number> = {
    customerstatuswisedetails: 1,
    customerstatuswiseorder: 2,
    previousdaycalldetails: 3,
    statuswisesummary: 4,
    sbuwisesummary: 5,
    campaignwisesummary: 6,
    mastercitywisesummary: 7,
  };

  const allBuiltKeys = Array.from(builtSheetMap.keys());
  const orderedKeys = allBuiltKeys.sort((a, b) => {
    const rank = (k: string): number => {
      if (TAB_ORDER_RANK[k] !== undefined) return TAB_ORDER_RANK[k];
      if (getTargetCustomerStatusPriority(k) > 0) return 1.5;
      if (isCustomerStatusOrderSheet(k)) return 2.5;
      return 100;
    };
    const ra = rank(a);
    const rb = rank(b);
    if (ra !== rb) return ra - rb;
    const ia = sheetOrder.indexOf(a);
    const ib = sheetOrder.indexOf(b);
    return (ia === -1 ? 999 : ia) - (ib === -1 ? 999 : ib);
  });

  const combinedSheets: CombinedSheetData[] = orderedKeys.map((k) => builtSheetMap.get(k)!);

  const targetSheetName =
    pickTargetStatusSheetName(combinedSheets.map((s) => s.name)) ??
    combinedSheets[0]?.name ??
    'Customer Status Wise Details';
  const targetSheet = combinedSheets.find((s) => s.name === targetSheetName) ?? null;
  const targetSheetRowCount = targetSheet ? targetSheet.rows.length : 0;

  const sheetStats: TsSheetDiagnostic[] = combinedSheets.map((s) => {
    const isTarget = s.name === targetSheetName;
    const sep = s.separatorRowCount ?? 0;
    if (s.rows.length !== s.parsedRowCount + sep) {
      console.warn(
        `[TS Call Details] ROW MISMATCH in "${s.name}": parsed=${s.parsedRowCount}, separator=${sep}, uiBound=${s.rows.length}`
      );
    }
    return {
      sheetName: s.name,
      normalizedKey: s.normalizedKey,
      rawRowCount: s.rawRowCount,
      skippedEmptyRows: s.skippedEmptyRows,
      parsedRowCount: s.parsedRowCount,
      combinedRowCount: s.rows.length,
      separatorRowCount: sep,
      sourceFileCount: s.sourceFileCount,
      isTargetStatusSheet: isTarget,
    };
  });

  const allTabsRowSum = combinedSheets.reduce((sum, s) => sum + s.rows.length, 0);

  onProgress?.({
    phase: 'Combined successfully',
    fileIndex: eligibleFiles.length,
    totalFiles: eligibleFiles.length,
    fileName: '',
    percent: 100,
    rowsLoaded: targetSheetRowCount,
  });

  const diagnostics: TsCombineDiagnostics = {
    totalFiles: files.length,
    filesProcessed: eligibleFiles.length,
    skippedInvalidFiles: rejectedStats.length,
    targetSheetName,
    targetSheetRowCount,
    totalRowsParsed: totalTargetRowsLoaded,
    totalRowsCombined: targetSheetRowCount,
    allTabsRowSum,
    sheetStats,
    matchedFileDates: matchedFileDates.sort((a, b) =>
      a.parsedDate.localeCompare(b.parsedDate) || a.fileName.localeCompare(b.fileName)
    ),
    fileStats,
  };

  return { sheets: combinedSheets, fileRowCounts, diagnostics };
}

export function pickDefaultCombinedSheet(sheets: CombinedSheetData[]): string {
  if (sheets.length === 0) return '';
  const targetName = pickTargetStatusSheetName(sheets.map((s) => s.name));
  if (targetName) {
    const found = sheets.find((s) => s.name === targetName);
    if (found) return found.normalizedKey;
  }
  return sheets[0].normalizedKey;
}

export function sanitizeTsExportBaseName(name: string): string {
  const cleaned = name
    .replace(/[\\/:*?"<>|\x00-\x1f]+/g, '_')
    .replace(/\s*_\s*/g, '_')
    .replace(/_+/g, '_')
    .replace(/\s+/g, ' ')
    .replace(/^[\s_]+|[\s_]+$/g, '')
    .trim();
  return cleaned || 'combined_output';
}

export const FULL_MONTH_NAMES = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
] as const;

export interface TsExportDefaultNames {
  allSheetsExcel: string;
  activeTabExcel: string;
  activeTabCsv: string;
  dateRangeLabel: string;
}

export function parseExportDateParts(raw?: string | null): { day: number; monthIdx: number; year: number } | null {
  if (!raw) return null;
  const s = raw.trim();
  if (!s) return null;

  // 1. ISO YYYY-MM-DD
  const iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (isValidUtcCalendarDate(y, m, d)) return { day: d, monthIdx: m, year: y };
  }

  // 2. DD-MMM-YYYY or DD-MMM-YY
  const dmy = s.match(/^(\d{1,2})[-/]([a-zA-Z]{3,9})[-/](\d{2,4})$/);
  if (dmy) {
    const d = Number(dmy[1]);
    const mStr = dmy[2].toLowerCase().slice(0, 3);
    const m = STRICT_MONTH_ABBR_MAP[mStr];
    let y = Number(dmy[3]);
    if (y < 100) y += 2000;
    if (m && isValidUtcCalendarDate(y, m, d)) return { day: d, monthIdx: m, year: y };
  }

  // 3. Fallback date parse
  const dt = new Date(s);
  if (!isNaN(dt.getTime())) {
    return {
      day: dt.getDate(),
      monthIdx: dt.getMonth() + 1,
      year: dt.getFullYear(),
    };
  }

  return null;
}

/**
 * Computes default file names for TS exports based on active tab and data dates:
 * - Combined All Sheets Excel: `Combined_TS_Report_<StartDate>_to_<EndDate>` (e.g. `Combined_TS_Report_01-Dec_to_31-Dec`)
 * - Active Tab (CSV/Excel): `<TabName>_1 December 2026` based on start date
 */
export function computeTsExportDefaultNames(
  activeTabName: string,
  startDateInput?: string | null,
  endDateInput?: string | null,
  matchedDates?: Array<{ fileName: string; parsedDate: string }> | null
): TsExportDefaultNames {
  let startParts = parseExportDateParts(startDateInput);
  if (!startParts && matchedDates && matchedDates.length > 0) {
    startParts = parseExportDateParts(matchedDates[0].parsedDate);
  }

  let endParts = parseExportDateParts(endDateInput);
  if (!endParts && matchedDates && matchedDates.length > 0) {
    endParts = parseExportDateParts(matchedDates[matchedDates.length - 1].parsedDate);
  }

  if (!endParts && startParts && matchedDates && matchedDates.length > 1) {
    endParts = parseExportDateParts(matchedDates[matchedDates.length - 1].parsedDate);
  }

  const toShort = (p: { day: number; monthIdx: number }): string =>
    `${pad2(p.day)}-${SHORT_MONTH_LABELS[p.monthIdx - 1]}`;

  const toFullTabDate = (p: { day: number; monthIdx: number; year: number }): string =>
    `${p.day} ${FULL_MONTH_NAMES[p.monthIdx - 1]} ${p.year}`;

  const cleanTab = activeTabName.trim() || 'Sheet';

  let allSheetsExcel = 'Combined_TS_Report';
  let dateRangeLabel = '';

  if (startParts && endParts) {
    const startShort = toShort(startParts);
    const endShort = toShort(endParts);
    allSheetsExcel = `Combined_TS_Report_${startShort}_to_${endShort}`;
    dateRangeLabel = `${startShort}-${startParts.year} to ${endShort}-${endParts.year}`;
  } else if (startParts) {
    const startShort = toShort(startParts);
    allSheetsExcel = `Combined_TS_Report_${startShort}`;
    dateRangeLabel = `${startShort}-${startParts.year}`;
  } else if (endParts) {
    const endShort = toShort(endParts);
    allSheetsExcel = `Combined_TS_Report_${endShort}`;
    dateRangeLabel = `${endShort}-${endParts.year}`;
  }

  let activeTabExcel = cleanTab;
  let activeTabCsv = cleanTab;
  if (startParts) {
    const tabDate = toFullTabDate(startParts);
    activeTabExcel = `${cleanTab}_${tabDate}`;
    activeTabCsv = `${cleanTab}_${tabDate}`;
  } else if (endParts) {
    const tabDate = toFullTabDate(endParts);
    activeTabExcel = `${cleanTab}_${tabDate}`;
    activeTabCsv = `${cleanTab}_${tabDate}`;
  } else {
    activeTabExcel = `${cleanTab}_Export`;
    activeTabCsv = `${cleanTab}_Export`;
  }

  return {
    allSheetsExcel,
    activeTabExcel,
    activeTabCsv,
    dateRangeLabel,
  };
}


function isBlankRow(row: string[]): boolean {
  return row.every((c) => (c ?? '').trim() === '');
}

/**
 * Exports a single combined sheet to CSV with automatic duplicate removal and applied formats.
 */
export async function exportCombinedSheetCsv(
  sheet: CombinedSheetData,
  fileBaseName: string,
  globalFormats?: Record<string, TsColumnFormat>,
  rowIndices?: number[] | null,
  onProgress?: (percent: number, phase?: string) => void
): Promise<TsExportResult> {
  const formats = sheet.columns.map((c) => getEffectiveColumnFormat(c, globalFormats));
  const colCount = sheet.headers.length;
  const chunks: string[] = ['\uFEFF'];
  chunks.push(sheet.headers.map(escapeCsvCell).join(',') + '\r\n');

  const seen = new Set<string>();
  let exportedRows = 0;
  let duplicatesRemoved = 0;

  const totalToProcess = rowIndices ? rowIndices.length : sheet.rows.length;
  const stripGrandTotal = isSummarySheetName(sheet.name);
  const msisdnColIdx = sheet.headers.findIndex(isMsisdnHeader);
  const { talkSecIdx, talkTimeIdx, callStatusIdx, agentIdIdx, agentNameIndices, dispositionIndices } =
    findTalkAndMetaIndices(sheet.headers);
  const activeWrapupMap = dispositionIndices.length > 0 ? readSavedWrapupMapping() : null;
  const BATCH = 5000;
  const YIELD_EVERY = 8000;
  let buf = '';
  onProgress?.(2, 'Exporting');
  for (let i = 0; i < totalToProcess; i++) {
    const rawRow = sheet.rows[rowIndices ? rowIndices[i] : i];
    if (!rawRow) continue;
    if (stripGrandTotal && isGrandTotalRow(rawRow)) continue;
    if (msisdnColIdx >= 0 && !isBlankRow(rawRow) && normalizeValidMsisdn(rawRow[msisdnColIdx] ?? '') === null) {
      continue;
    }
    const row =
      callStatusIdx >= 0 || agentIdIdx >= 0 || dispositionIndices.length > 0
        ? [...rawRow]
        : rawRow;
    if (callStatusIdx >= 0 && !isBlankRow(row)) {
      row[callStatusIdx] = computeCallStatusFromTalkTimeSeconds(
        resolveTalkTimeSecondsForBucket(row, talkSecIdx, talkTimeIdx)
      );
    }
    if (agentIdIdx >= 0 && agentNameIndices.length > 0 && !isBlankRow(row)) {
      row[agentIdIdx] = resolveAgentIdForRow(row, agentIdIdx, agentNameIndices);
    }
    if (dispositionIndices.length > 0 && !isBlankRow(row)) {
      for (let d = 0; d < dispositionIndices.length; d++) {
        const idx = dispositionIndices[d];
        if (row[idx]) row[idx] = resolveConsolidatedDisposition(row[idx], activeWrapupMap);
      }
    }
    let sig = '';
    const formatted = new Array<string>(colCount);
    for (let c = 0; c < colCount; c++) {
      const val = formatCellForCsv(row[c] ?? '', formats[c], sheet.headers[c]);
      formatted[c] = val;
      if (c > 0) sig += '\x1f';
      sig += val;
    }
    if (seen.has(sig)) {
      duplicatesRemoved++;
    } else {
      seen.add(sig);

      let line = '';
      for (let c = 0; c < colCount; c++) {
        if (c > 0) line += ',';
        line += escapeCsvCell(formatted[c]);
      }
      buf += line + '\r\n';
      exportedRows++;
      if (exportedRows % BATCH === 0) {
        chunks.push(buf);
        buf = '';
      }
    }
    if (totalToProcess > 0 && (i + 1) % YIELD_EVERY === 0) {
      const pct = Math.min(
        95,
        Math.max(2, Math.round(((i + 1) / totalToProcess) * 95 * 100) / 100)
      );
      onProgress?.(pct, 'Exporting');
      await new Promise<void>((r) => setTimeout(r, 0));
    }
  }
  if (buf) chunks.push(buf);

  onProgress?.(98, 'Exporting');
  const blob = new Blob(chunks, { type: 'text/csv;charset=utf-8;' });
  const { triggerBlobDownload } = await import('./saveFile');
  triggerBlobDownload(blob, `${sanitizeTsExportBaseName(fileBaseName)}.csv`);
  onProgress?.(100, 'Process Done');
  return { exportedRows, duplicatesRemoved };
}

/**
 * Exports one or more combined sheets to Excel (.xlsx) with automatic duplicate removal
 * and strict Excel column formatting (integer MSISDN with number format '0',
 * int, date, datetime64, duration [h]:mm:ss, currency, boolean).
 */
export async function exportCombinedSheetsXlsx(
  sheets: CombinedSheetData[],
  fileBaseName: string,
  globalFormats?: Record<string, TsColumnFormat>,
  rowIndicesBySheetKey?: Record<string, number[] | null>,
  onProgress?: (percent: number, phase?: string) => void
): Promise<TsExportResult> {
  onProgress?.(2, 'Exporting');
  const [{ FastXlsxWriter, estimateHeaderColWidth }, { triggerBlobDownload }] = await Promise.all([
    import('./fastXlsx'),
    import('./saveFile'),
  ]);

  const writer = new FastXlsxWriter();
  const generalStyle = writer.registerStyle('General');
  const textStyle = writer.registerStyle('@');
  const intStyle = writer.registerStyle('#,##0');
  const idIntStyle = writer.registerStyle('0');
  const numberStyle = writer.registerStyle('#,##0.00');
  const pctStyle = writer.registerStyle('0.00%');
  const dateStyle = writer.registerStyle('yyyy-mm-dd');
  const dateTimeStyle = writer.registerStyle('yyyy-mm-dd hh:mm:ss');
  const durationStyle = writer.registerStyle('[h]:mm:ss');

  const datePartsToExcelSerial = (
    year: number,
    month: number,
    day: number,
    hour = 0,
    minute = 0,
    second = 0
  ): number => Date.UTC(year, month - 1, day, hour, minute, second) / 86_400_000 + 25569;

  let totalExported = 0;
  let totalDuplicatesRemoved = 0;
  const activeSheets = sheets.filter(
    (s) => !isRedundantPreviousCallDetailsSheet(s.normalizedKey || s.name)
  );
  const grandTotalRows = activeSheets.reduce((sum, s) => {
    const sub = rowIndicesBySheetKey?.[s.normalizedKey] ?? null;
    return sum + (sub ? sub.length : s.rows.length);
  }, 0);
  let processedRows = 0;
  const YIELD_EVERY = 8000;

  for (const sheet of activeSheets) {
    const stripGrandTotal = isSummarySheetName(sheet.name);
    const colCount = sheet.headers.length;
    const formats = sheet.columns.map((c) => getEffectiveColumnFormat(c, globalFormats));
    const isMsisdnCol = sheet.headers.map(isMsisdnHeader);
    const isTalkOrRingCol = sheet.headers.map(isTalkOrRingTimeHeader);
    const isIdCol = sheet.headers.map((h) => {
      const k = normalizeHeaderKey(h);
      return isAgentIdHeader(h) || k === 'id' || (k.endsWith('id') && !k.includes('name'));
    });
    const colWidths = sheet.headers.map((h, idx) => {
      let maxLen = h.length;
      const sampleRows = Math.min(sheet.rows.length, 500);
      for (let r = 0; r < sampleRows; r++) {
        const val = formatCellForDisplay(sheet.rows[r]?.[idx] ?? '', formats[idx], h);
        if (val.length > maxLen) maxLen = val.length;
      }
      return Math.min(36, Math.max(6, Math.max(estimateHeaderColWidth(h) - 2, maxLen + 2)));
    });
    writer.beginSheet(sheet.name, sheet.headers, colWidths);

    const seen = new Set<string>();
    const types = new Array<number>(colCount);
    const strVals = new Array<string>(colCount);
    const numVals = new Array<number>(colCount);
    const styles = new Array<number>(colCount);

    const sheetRowIndices = rowIndicesBySheetKey?.[sheet.normalizedKey] ?? null;
    const totalToProcess = sheetRowIndices ? sheetRowIndices.length : sheet.rows.length;
    const { talkSecIdx, talkTimeIdx, callStatusIdx, agentIdIdx, agentNameIndices, dispositionIndices } =
      findTalkAndMetaIndices(sheet.headers);
    const activeWrapupMap = dispositionIndices.length > 0 ? readSavedWrapupMapping() : null;

    for (let i = 0; i < totalToProcess; i++) {
      processedRows++;
      if (grandTotalRows > 0 && processedRows % YIELD_EVERY === 0) {
        const pct = Math.min(
          95,
          Math.max(2, Math.round((processedRows / grandTotalRows) * 95 * 100) / 100)
        );
        onProgress?.(pct, 'Exporting');
        await new Promise<void>((r) => setTimeout(r, 0));
      }
      const rawRow = sheet.rows[sheetRowIndices ? sheetRowIndices[i] : i];
      if (!rawRow) continue;
      if (stripGrandTotal && isGrandTotalRow(rawRow)) continue;
      if (isMsisdnCol.some(Boolean) && !isBlankRow(rawRow)) {
        let msisdnInvalid = false;
        for (let c = 0; c < colCount; c++) {
          if (isMsisdnCol[c] && normalizeValidMsisdn(rawRow[c] ?? '') === null) {
            msisdnInvalid = true;
            break;
          }
        }
        if (msisdnInvalid) continue;
      }
      const row =
        callStatusIdx >= 0 || agentIdIdx >= 0 || dispositionIndices.length > 0
          ? [...rawRow]
          : rawRow;
      if (callStatusIdx >= 0 && !isBlankRow(row)) {
        row[callStatusIdx] = computeCallStatusFromTalkTimeSeconds(
          resolveTalkTimeSecondsForBucket(row, talkSecIdx, talkTimeIdx)
        );
      }
      if (agentIdIdx >= 0 && agentNameIndices.length > 0 && !isBlankRow(row)) {
        row[agentIdIdx] = resolveAgentIdForRow(row, agentIdIdx, agentNameIndices);
      }
      if (dispositionIndices.length > 0 && !isBlankRow(row)) {
        for (let d = 0; d < dispositionIndices.length; d++) {
          const idx = dispositionIndices[d];
          if (row[idx]) row[idx] = resolveConsolidatedDisposition(row[idx], activeWrapupMap);
        }
      }

      // Build canonical dedup signature over formatted values (preserves 1 blank separator row)
      let sig = '';
      for (let c = 0; c < colCount; c++) {
        if (c > 0) sig += '\x1f';
        sig += formatCellForCsv(row[c] ?? '', formats[c], sheet.headers[c]);
      }
      if (seen.has(sig)) {
        totalDuplicatesRemoved++;
        continue;
      }
      seen.add(sig);

      for (let c = 0; c < colCount; c++) {
        const trimmed = normalizeWhitespace(row[c] ?? '');
        const raw = trimmed;
        if (!trimmed) {
          types[c] = 0;
          strVals[c] = '';
          numVals[c] = 0;
          styles[c] = generalStyle;
          continue;
        }

        // MSISDN / ms_isdn: strictly numeric integer cell with number format '0'
        if (isMsisdnCol[c]) {
          const mInt = parseMsisdnInteger(trimmed);
          if (mInt !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = mInt;
            styles[c] = idIntStyle;
          } else {
            types[c] = 0;
            strVals[c] = '';
            numVals[c] = 0;
            styles[c] = generalStyle;
          }
          continue;
        }

        // Agent Id: strictly numeric integer cell with number format '0'
        if (c === agentIdIdx) {
          const idInt = parseExistingPositiveAgentId(trimmed) ?? extractAgentIdFromName(trimmed);
          if (idInt !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = idInt;
            styles[c] = idIntStyle;
          } else {
            types[c] = 0;
            strVals[c] = '';
            numVals[c] = 0;
            styles[c] = generalStyle;
          }
          continue;
        }

        const fmt = formats[c];
        if (fmt === 'percentage') {
          const p = parsePercentageValue(trimmed);
          if (p !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = p;
            styles[c] = pctStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'int') {
          const n = isTalkOrRingCol[c]
            ? parseDurationOrSecondsInt(trimmed)
            : parseNumericValue(trimmed);
          if (n !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = Math.round(n);
            styles[c] = isIdCol[c] || isTalkOrRingCol[c] ? idIntStyle : intStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'number' || fmt === 'currency') {
          const n = parseNumericValue(trimmed);
          if (n !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = n;
            styles[c] = numberStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'date') {
          const parts = parseDatePartsSmart(trimmed, 'DMY');
          if (parts) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = datePartsToExcelSerial(parts.year, parts.month, parts.day);
            styles[c] = dateStyle;
          } else {
            types[c] = 1;
            strVals[c] = extractDateOnly(trimmed, 'DMY') ?? raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'datetime64') {
          const parts = parseDatePartsSmart(trimmed, 'DMY');
          if (parts) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = datePartsToExcelSerial(
              parts.year,
              parts.month,
              parts.day,
              parts.hour,
              parts.minute,
              parts.second
            );
            styles[c] = dateTimeStyle;
          } else {
            types[c] = 1;
            strVals[c] = formatDateTimeIso(trimmed) ?? raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'duration') {
          const dur = formatDurationHms(trimmed);
          if (dur) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = dur.seconds / 86_400;
            styles[c] = durationStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'boolean') {
          const b = parseBooleanValue(trimmed);
          if (b !== null) {
            types[c] = 3;
            strVals[c] = '';
            numVals[c] = b ? 1 : 0;
            styles[c] = generalStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else {
          types[c] = 1;
          strVals[c] = raw;
          numVals[c] = 0;
          styles[c] = textStyle;
        }
      }
      writer.appendTypedRow(types, strVals, numVals, styles, colCount);
      totalExported++;
    }

    await writer.finishSheet();
  }

  const blob = await writer.buildBlob();
  triggerBlobDownload(blob, `${sanitizeTsExportBaseName(fileBaseName)}.xlsx`);
  return { exportedRows: totalExported, duplicatesRemoved: totalDuplicatesRemoved };
}
