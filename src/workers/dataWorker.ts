/// <reference lib="webworker" />
import type PapaTypes from 'papaparse';
import type * as XLSXTypes from 'xlsx';
import {
  CUSTOMER_MAPPING_SHEET_SIZE as CUSTOMER_MAPPING_EXCEL_MAX_ROWS,
  buildCustomerMappingHeaders,
  type AllExportFileKey,
  type ColumnConfig,
  type CombinedAutoFixOptions,
  type CombinedErrorRow,
  type CombinerPreviewCell,
  type CombinerPreviewRow,
  type CustomerMappingLeadSourceCounts,
  type CustomerMappingRecentRangeConfig,
  type CustomerMappingRow,
  type CustomerMappingSummaryStats,
  type DatasetMeta,
  type ErrorColumnSummary,
  type ErrorFileSummary,
  type ErrorHandlingStrategy,
  type ExportFormat,
  type FileFormatReport,
  type FixAllSummary,
  type OrderedCustomerRefMeta,
  type RowOverrideMap,
  type SheetSummary,
  type UniqueLeadStatusItem,
  type UniqueWrapupItem,
  type WrapupMapping,
} from '../types/schema';
import {
  escapeCsvCell,
  formatTalkTimeSeconds,
  parseDurationToSeconds,
} from '../utils/formatters';
import { resolveConsolidatedDisposition } from '../utils/defaultWrapupMapping';
import {
  canonicalizeCohortOrCreateZeroStatus,
  classifyFinalLeadMapping,
  computeBaseAnswerRatioTier,
  computeCustomerLevel,
  computeFinalCustomerStatusCategory,
  deriveCustomerCategorySuffix,
  getCustomerStatusSortPriority,
  getFinalLeadMappingOriginCode,
  isExplicitCreateZeroStatus,
  isInternalCreateZeroStatus,
  isOldCustomerStatus,
  isZeroServeColdCohort,
  normalizeCustomerStatusCompareKey,
  normalizeFinalLeadSource,
  resolveLeadStatusGroup,
  resolveSharedFinalCustomerStatus,
  type LeadStatusMapping,
  type ReferenceFileRole,
} from '../utils/leadStatusMapping';
import {
  buildMergedUnifiedColumns,
  buildTimeRuleContext,
  canonicalizeUnifiedHeaders,
  checkRowHasErrorFast,
  computeRowErrorFixes,
  createColumnsFromSamples,
  describeColumnTargetFormat,
  evaluateRow,
  evaluateRowToDisplayArray,
  evaluateRowToExcelCells,
  extractHourFromDateTime,
  extractHourSmart,
  findMsisdnColIndex,
  formatTimestampUtc,
  isNullLikeValue,
  isNullLikeWrapup,
  isValidMsisdn,
  normalizeHeaderKey,
  registerUnifiedHeaderKey,
  parseDateTimeTimestampMs,
  prepareExcelColumns,
  validateFileAgainstStandardSchema,
  type PreparedExcelColumnMeta,
} from '../utils/typeEngine';
import { FastXlsxWriter, StreamingZipBuilder, estimateHeaderColWidth } from '../utils/fastXlsx';
import {
  isValidMsisdnBytesNormalized,
  normalizeValidMsisdn,
  normalizeValidMsisdnString,
} from '../utils/msisdn';
import type { TimeRuleContext } from '../types/schema';

const EXCEL_MAX_DATA_ROWS = 1_000_000;
const CSV_INITIAL_SAMPLE_BYTES = 262_144; // 256 KB -> instant UI in < 30ms!
const CSV_SCAN_CHUNK_BYTES = 32 * 1024 * 1024; // 32 MB raw byte scan
const CSV_CHECKPOINT_INTERVAL = 10_000; // byte-offset checkpoint every 10k valid rows
const MAX_DISPLAY_ERRORS = 5_000;

let XLSX!: typeof XLSXTypes;
let xlsxLoadPromise: Promise<typeof XLSXTypes> | null = null;

async function ensureXlsx(): Promise<typeof XLSXTypes> {
  if (XLSX) return XLSX;
  if (!xlsxLoadPromise) {
    xlsxLoadPromise = import('xlsx').then((m) => {
      const mod = m as unknown as typeof XLSXTypes & { default?: typeof XLSXTypes };
      XLSX = mod.utils ? mod : (mod.default ?? mod);
      return XLSX;
    });
  }
  return xlsxLoadPromise;
}

let Papa!: typeof PapaTypes;
let papaLoadPromise: Promise<typeof PapaTypes> | null = null;

async function ensurePapa(): Promise<typeof PapaTypes> {
  if (Papa) return Papa;
  if (!papaLoadPromise) {
    papaLoadPromise = import('papaparse').then((m) => {
      const mod = m as unknown as { parse?: typeof PapaTypes.parse; default?: typeof PapaTypes };
      Papa = typeof mod.parse === 'function' ? (m as unknown as typeof PapaTypes) : (mod.default ?? (m as unknown as typeof PapaTypes));
      return Papa;
    });
  }
  return papaLoadPromise;
}

function getDenseRows(sheet: XLSXTypes.WorkSheet | undefined): (XLSXTypes.CellObject | undefined)[][] {
  if (!sheet) return [];
  if (Array.isArray(sheet)) {
    return sheet as unknown as (XLSXTypes.CellObject | undefined)[][];
  }
  return (sheet as unknown as { '!data'?: (XLSXTypes.CellObject | undefined)[][] })['!data'] ?? [];
}

function createDenseSheet(
  rows: XLSXTypes.CellObject[][],
  colCount: number,
  colWidths?: { wch: number }[]
): XLSXTypes.WorkSheet {
  const ws = rows as unknown as XLSXTypes.WorkSheet;
  ws['!ref'] = XLSX.utils.encode_range({
    s: { r: 0, c: 0 },
    e: { r: Math.max(0, rows.length - 1), c: Math.max(0, colCount - 1) },
  });
  if (colWidths) {
    ws['!cols'] = colWidths;
  }
  return ws;
}

type SourceMode = 'none' | 'csv' | 'excel' | 'sample';

let sourceMode: SourceMode = 'none';
let currentMeta: DatasetMeta | null = null;
let currentHeaders: string[] = [];

// CSV: zero-copy disk-backed streaming via File.slice()!
let csvFile: File | null = null;
let csvDataStartByte = 0;
let csvDelimiter = ',';
let csvMsisdnColIndex = -1;
let csvRowCheckpoints: number[] = []; // byte offset of valid row 0, 10000, 20000, ...
let csvCheckpointPhysicalRows: number[] = []; // physical row index at each checkpoint
let csvTotalRows = 0;
let csvCountSessionId = 0;

// Excel: zero-copy dense matrix held directly inside worker
let excelWorkbook: XLSXTypes.WorkBook | null = null;
let excelDenseData: (XLSXTypes.CellObject | undefined)[][] = [];
let excelStartRow = 0; // first data row index (after header)
let excelStartCol = 0;
let excelRowCount = 0; // valid row count (filtered by MSISDN if MSISDN col exists)
let excelColCount = 0;
let excelMsisdnColIndex = -1;
let excelValidRowIndices: number[] | null = null; // null = all rows valid; otherwise raw data indices [0..]

// Sample mode
let sampleMatrix: string[][] = [];

let activePageRequestId = 0;
let activeCombinerPreviewReqId = 0;
let activeSingleErrorScanId = 0;
let activeExportAbortSignal: { aborted: boolean } = { aborted: false };

interface CachedCombinerFileIndex {
  id: string;
  fileName: string;
  fileSize: number;
  ext: 'csv' | 'xlsx' | 'xls';
  headers: string[];
  delimiter: string;
  headerEndByte: number;
  msisdnColIndex: number;
  checkpoints: number[];
  checkpointPhysicalRows: number[];
  rowCount: number;
  sampleRows: string[][];
  formatReport: FileFormatReport;
  minDate?: string | null;
  maxDate?: string | null;
  minTimestamp?: number | null;
  maxTimestamp?: number | null;
}

const combinerFileIndexCache = new Map<string, CachedCombinerFileIndex>();

const THREE_DAYS_MS = 3 * 86_400_000;
const NO_DATE_BUCKET_KEY = 2_147_483_647;

function getChronoBucketKey(tsMs: number): number {
  if (!Number.isFinite(tsMs)) return NO_DATE_BUCKET_KEY;
  return Math.floor(tsMs / THREE_DAYS_MS);
}

interface CombinedPreviewPlanCache {
  sig: string;
  baseSortSig: string;
  unifiedHeaders: string[];
  outHeaders: string[];
  unifiedKeyMap: Map<string, number>;
  alignedFirstSamples: string[][];
  rawSampleValues: string[];
  baseColumns: ColumnConfig[];
  perFileCols: ColumnConfig[][];
  perFileTimeCtx: TimeRuleContext[];
  fileIdxs: Uint16Array;
  offsets: Uint32Array;
  lens: Uint32Array;
  rowIndices: Uint32Array;
  totalUniqueRows: number;
  duplicatesRemoved: number;
  minDate: string | null;
  maxDate: string | null;
  minTimestamp: number | null;
  maxTimestamp: number | null;
}

let combinedPreviewPlanCache: CombinedPreviewPlanCache | null = null;

interface ReferencePreviewExcelSheet {
  sheetName: string;
  headers: string[];
  dense: (XLSXTypes.CellObject | undefined)[][];
  headerRowIdx: number;
  startCol: number;
  colCount: number;
  rowCount: number;
}

interface ReferencePreviewCacheEntry {
  role: ReferenceFileRole;
  file: File;
  fileName: string;
  fileSize: number;
  ext: 'csv' | 'xlsx' | 'xls';
  headers: string[];
  totalRows: number;
  delimiter: string;
  headerEndByte: number;
  checkpoints?: number[];
  checkpointPhysicalRows?: number[];
  excelSheets?: ReferencePreviewExcelSheet[];
}

const referencePreviewCache: Record<ReferenceFileRole, ReferencePreviewCacheEntry | null> = {
  ordered: null,
  mainCohort: null,
  allCityCold: null,
  metabaseDnd: null,
  kamTagged: null,
  manualExclude: null,
  only_telesales_and_kam_order: null,
};

let lastExcelCombinerCache: {
  id: string;
  fileName: string;
  fileSize: number;
  headers: string[];
  dense: (XLSXTypes.CellObject | undefined)[][];
  startRow: number;
  startCol: number;
  colCount: number;
  rawRowCount: number;
  msisdnColIndex: number;
  validRowIndices: number[] | null;
  rowCount: number;
} | null = null;

const dtFallbackDecoder = new TextDecoder('utf-8');

function findCombinerDateTimeCols(headers: string[]): { dtColIndex: number; dateColIndex: number } {
  let dtColIndex = -1;
  let genericDtIdx = -1;
  let dateColIndex = -1;
  for (let i = 0; i < headers.length; i++) {
    const k = normalizeHeaderKey(headers[i]);
    if (dtColIndex === -1 && (k === 'universaldatetime' || k === 'universaldate')) {
      dtColIndex = i;
    } else if (
      dtColIndex === -1 &&
      k.includes('universal') &&
      (k.includes('date') || k.includes('time'))
    ) {
      dtColIndex = i;
    } else if (
      genericDtIdx === -1 &&
      (k === 'datetime' || k === 'calldatetime' || k === 'timestamp' || k === 'calltime')
    ) {
      genericDtIdx = i;
    } else if (
      dateColIndex === -1 &&
      (k === 'date' || k === 'calldate' || k === 'recorddate')
    ) {
      dateColIndex = i;
    }
  }
  if (dtColIndex === -1) dtColIndex = genericDtIdx;
  if (dtColIndex === -1) {
    dtColIndex = dateColIndex;
    dateColIndex = -1;
  }
  return { dtColIndex, dateColIndex };
}

function twoDigitBytesSafe(bytes: Uint8Array, pos: number): number {
  const a = bytes[pos] - 48;
  const b = bytes[pos + 1] - 48;
  if (a < 0 || a > 9 || b < 0 || b > 9) return -1;
  return a * 10 + b;
}

function fourDigitBytesSafe(bytes: Uint8Array, pos: number): number {
  const hi = twoDigitBytesSafe(bytes, pos);
  const lo = twoDigitBytesSafe(bytes, pos + 2);
  if (hi < 0 || lo < 0) return -1;
  return hi * 100 + lo;
}

function extractTimestampMsFromBytes(
  bytes: Uint8Array,
  start: number,
  end: number,
  orderHint: 'DMY' | 'MDY',
  expectedMonthKey?: string | null
): number {
  while (start < end && (bytes[start] <= 32 || bytes[start] === 34)) start++;
  while (end > start && (bytes[end - 1] <= 32 || bytes[end - 1] === 34)) end--;
  const len = end - start;
  if (len === 0) return NaN;

  // Fast path: YYYY-MM-DD HH:mm[:ss] or YYYY/MM/DD HH:mm[:ss] or YYYY-MM-DD
  if (len === 19 || len === 16 || len === 10) {
    const s4 = bytes[start + 4];
    const s7 = bytes[start + 7];
    if ((s4 === 45 || s4 === 47) && (s7 === 45 || s7 === 47)) {
      const y = fourDigitBytesSafe(bytes, start);
      const m = twoDigitBytesSafe(bytes, start + 5);
      const d = twoDigitBytesSafe(bytes, start + 8);
      if (y >= 1900 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        if (len === 10) {
          return Date.UTC(y, m - 1, d, 0, 0, 0);
        }
        const sep = bytes[start + 10];
        if ((sep === 32 || sep === 84) && bytes[start + 13] === 58) {
          const hh = twoDigitBytesSafe(bytes, start + 11);
          const mm = twoDigitBytesSafe(bytes, start + 14);
          const ss = len === 19 && bytes[start + 16] === 58 ? twoDigitBytesSafe(bytes, start + 17) : 0;
          if (hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59 && ss >= 0 && ss <= 59) {
            return Date.UTC(y, m - 1, d, hh, mm, ss);
          }
        }
      }
    }
    // Fast path: DD/MM/YYYY[ HH:mm[:ss]] (or MM/DD/YYYY when orderHint === 'MDY')
    const s2 = bytes[start + 2];
    const s5 = bytes[start + 5];
    if ((s2 === 47 || s2 === 45 || s2 === 46) && s5 === s2) {
      const a = twoDigitBytesSafe(bytes, start);
      const b = twoDigitBytesSafe(bytes, start + 3);
      const y = fourDigitBytesSafe(bytes, start + 6);
      if (y >= 1900 && y <= 2100 && a >= 1 && b >= 1) {
        let day = orderHint === 'MDY' ? b : a;
        let month = orderHint === 'MDY' ? a : b;
        if (month > 12 && day <= 12) {
          const tmp = day;
          day = month;
          month = tmp;
        }
        if (expectedMonthKey && expectedMonthKey.length >= 7) {
          const expM =
            (expectedMonthKey.charCodeAt(5) - 48) * 10 + (expectedMonthKey.charCodeAt(6) - 48);
          if (a === expM && b !== expM && b <= 31) {
            month = a;
            day = b;
          } else if (b === expM && a !== expM && a <= 31) {
            month = b;
            day = a;
          }
        }
        if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
          if (len === 10) {
            return Date.UTC(y, month - 1, day, 0, 0, 0);
          }
          const sep = bytes[start + 10];
          if ((sep === 32 || sep === 84) && bytes[start + 13] === 58) {
            const hh = twoDigitBytesSafe(bytes, start + 11);
            const mm = twoDigitBytesSafe(bytes, start + 14);
            const ss = len === 19 && bytes[start + 16] === 58 ? twoDigitBytesSafe(bytes, start + 17) : 0;
            if (hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59 && ss >= 0 && ss <= 59) {
              return Date.UTC(y, month - 1, day, hh, mm, ss);
            }
          }
        }
      }
    }
  }

  return parseDateTimeTimestampMs(
    dtFallbackDecoder.decode(bytes.subarray(start, end)),
    orderHint,
    expectedMonthKey
  );
}

function pad2(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

const excelFormatKindCache = new Map<string, 'dur' | 'date' | 'other'>();
const excelSerialDayCache = new Map<number, string>();

function isPureDurationFormat(z: string): boolean {
  const clean = z.replace(/"[^"]*"/g, '').replace(/\\./g, '').toLowerCase();
  const hasTime = /\[?h\]?|s/.test(clean) || (clean.includes(':') && clean.includes('m'));
  const hasDate = /y|d/.test(clean);
  return hasTime && !hasDate;
}

function getExcelFormatKind(z: string): 'dur' | 'date' | 'other' {
  const cached = excelFormatKindCache.get(z);
  if (cached !== undefined) return cached;
  const kind: 'dur' | 'date' | 'other' = isPureDurationFormat(z)
    ? 'dur'
    : XLSX.SSF.is_date(z)
      ? 'date'
      : 'other';
  if (excelFormatKindCache.size >= 4096) excelFormatKindCache.clear();
  excelFormatKindCache.set(z, kind);
  return kind;
}

function formatExcelDurationSerial(serial: number): string {
  const sign = serial < 0 ? '-' : '';
  const totalSec = Math.round(Math.abs(serial) * 86400);
  const h = Math.floor(totalSec / 3600);
  const m = Math.floor((totalSec % 3600) / 60);
  const s = totalSec % 60;
  return `${sign}${pad2(h)}:${pad2(m)}:${pad2(s)}`;
}

function cellToRawString(cell: XLSXTypes.CellObject | undefined): string {
  if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null) {
    return '';
  }
  if (cell.t === 's') {
    return typeof cell.v === 'string' ? cell.v : String(cell.v);
  }
  if (cell.t === 'b') {
    return cell.v ? 'true' : 'false';
  }
  if (cell.t === 'n') {
    const z = typeof cell.z === 'string' ? cell.z : '';
    if (z) {
      const kind = getExcelFormatKind(z);
      if (kind === 'dur') {
        return formatExcelDurationSerial(cell.v as number);
      }
      if (kind === 'date') {
        const numVal = cell.v as number;
        if (Number.isInteger(numVal)) {
          const hit = excelSerialDayCache.get(numVal);
          if (hit !== undefined) return hit;
        }
        try {
          const parsed = XLSX.SSF.parse_date_code(numVal);
          if (parsed) {
            const base = `${parsed.y}-${pad2(parsed.m)}-${pad2(parsed.d)}`;
            if (parsed.H || parsed.M || parsed.S) {
              return `${base} ${pad2(parsed.H)}:${pad2(parsed.M)}:${pad2(parsed.S)}`;
            }
            if (Number.isInteger(numVal)) {
              if (excelSerialDayCache.size >= 8192) excelSerialDayCache.clear();
              excelSerialDayCache.set(numVal, base);
            }
            return base;
          }
        } catch {
          // Fallback to raw value
        }
      }
    }
    return String(cell.v);
  }
  if (cell.t === 'd' && cell.v instanceof Date) {
    const d = cell.v;
    const base = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
    if (d.getHours() || d.getMinutes() || d.getSeconds()) {
      return `${base} ${pad2(d.getHours())}:${pad2(d.getMinutes())}:${pad2(d.getSeconds())}`;
    }
    return base;
  }
  return String(cell.v);
}

function readExcelRowLazy(rawDataRowIndex: number): string[] {
  const srcRow = excelDenseData[excelStartRow + rawDataRowIndex];
  const out = new Array<string>(excelColCount);
  if (!srcRow) {
    for (let c = 0; c < excelColCount; c++) out[c] = '';
    return out;
  }
  for (let c = 0; c < excelColCount; c++) {
    out[c] = cellToRawString(srcRow[excelStartCol + c]);
  }
  return out;
}

function excelNumberFormat(col: ColumnConfig): string {
  const precision = Math.max(0, Math.min(8, col.decimalPlaces));
  if (col.type === 'integer') return '0';
  if (col.type === 'decimal') return precision > 0 ? `0.${'0'.repeat(precision)}` : '0';
  if (col.type === 'currency') return precision > 0 ? `#,##0.${'0'.repeat(precision)}` : '#,##0';
  if (col.type === 'duration') {
    if (col.durationFormat === 'seconds') return '0';
    return '0.00';
  }
  return '@';
}

function isNumericExportColumn(col: ColumnConfig): boolean {
  if (col.type === 'integer' || col.type === 'decimal' || col.type === 'currency') {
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

function postProgress(phase: string, rowsLoaded: number, percent?: number) {
  self.postMessage({ type: 'PROGRESS', phase, rowsLoaded, percent });
}

function findHeaderEndAndBom(bytes: Uint8Array): { bomLen: number; hasBom: boolean; headerEndByte: number } {
  let bomLen = 0;
  let hasBom = false;
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    bomLen = 3;
    hasBom = true;
  } else if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    bomLen = 2;
    hasBom = true;
  } else if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    bomLen = 2;
    hasBom = true;
  }

  let inQuotes = false;
  for (let i = bomLen; i < bytes.length; i++) {
    const b = bytes[i];
    if (b === 34) {
      inQuotes = !inQuotes;
    } else if (b === 10 && !inQuotes) {
      return { bomLen, hasBom, headerEndByte: i + 1 };
    }
  }
  return { bomLen, hasBom, headerEndByte: bytes.length };
}

const msisdnByteDecoder = new TextDecoder('utf-8');

function isValidMsisdnBytes(bytes: Uint8Array, start: number, end: number): boolean {
  return isValidMsisdnBytesNormalized(bytes, start, end, msisdnByteDecoder);
}

function splitQuotedSingleLine(
  text: string,
  lineStart: number,
  lineEnd: number,
  delimCode: number,
  colCount: number,
  out: string[]
): boolean {
  let col = 0;
  let i = lineStart;

  while (i <= lineEnd && col < colCount) {
    if (i === lineEnd) {
      out[col++] = '';
      break;
    }
    if (text.charCodeAt(i) === 34) {
      i++;
      const contentStart = i;
      let hasEscaped = false;
      let closed = false;
      while (i < lineEnd) {
        if (text.charCodeAt(i) === 34) {
          if (i + 1 < lineEnd && text.charCodeAt(i + 1) === 34) {
            hasEscaped = true;
            i += 2;
            continue;
          }
          closed = true;
          break;
        }
        i++;
      }
      if (!closed) return false;
      const rawField = text.slice(contentStart, i);
      out[col++] = hasEscaped ? rawField.replace(/""/g, '"') : rawField;
      i++; // skip closing quote
      if (i < lineEnd) {
        if (text.charCodeAt(i) === delimCode) {
          i++;
          if (i === lineEnd && col < colCount) {
            out[col++] = '';
            break;
          }
        } else {
          return false;
        }
      } else {
        break;
      }
    } else {
      const fieldStart = i;
      while (i < lineEnd && text.charCodeAt(i) !== delimCode) {
        if (text.charCodeAt(i) === 34) return false;
        i++;
      }
      out[col++] = text.slice(fieldStart, i);
      if (i < lineEnd) {
        i++; // skip delimiter
        if (i === lineEnd && col < colCount) {
          out[col++] = '';
          break;
        }
      } else {
        break;
      }
    }
  }

  while (col < colCount) out[col++] = '';
  return true;
}

function hasQuoteInRange(text: string, start: number, end: number): boolean {
  for (let i = start; i < end; i++) {
    if (text.charCodeAt(i) === 34) return true;
  }
  return false;
}

function splitCsvLineRangeInto(
  text: string,
  lineStart: number,
  lineEnd: number,
  delimiter: string,
  colCount: number,
  out: string[]
): string[] {
  if (lineEnd > lineStart && text.charCodeAt(lineEnd - 1) === 13) {
    lineEnd--;
  }
  if (delimiter.length === 1) {
    const delimCode = delimiter.charCodeAt(0);
    let col = 0;
    let fieldStart = lineStart;
    let sawQuote = false;
    for (let i = lineStart; i < lineEnd; i++) {
      const ch = text.charCodeAt(i);
      if (ch === 34) {
        sawQuote = true;
        break;
      }
      if (ch === delimCode) {
        if (col < colCount) out[col] = text.slice(fieldStart, i);
        col++;
        fieldStart = i + 1;
        if (col >= colCount) break;
      }
    }
    if (!sawQuote) {
      if (col < colCount) {
        out[col++] = fieldStart <= lineEnd ? text.slice(fieldStart, lineEnd) : '';
        while (col < colCount) out[col++] = '';
      }
      return out;
    }
    if (splitQuotedSingleLine(text, lineStart, lineEnd, delimCode, colCount, out)) {
      return out;
    }
  }
  if (!hasQuoteInRange(text, lineStart, lineEnd)) {
    const parts = text.slice(lineStart, lineEnd).split(delimiter);
    for (let c = 0; c < colCount; c++) out[c] = parts[c] ?? '';
    return out;
  }
  const parsed = Papa.parse<string[]>(text.slice(lineStart, lineEnd), {
    delimiter,
    header: false,
    dynamicTyping: false,
  });
  const row = parsed.data[0] ?? [];
  for (let c = 0; c < colCount; c++) out[c] = row[c] ?? '';
  return out;
}

function splitCsvLineFast(line: string, delimiter: string, colCount: number): string[] {
  const out = new Array<string>(colCount);
  return splitCsvLineRangeInto(line, 0, line.length, delimiter, colCount, out);
}

/**
 * Splits a CSV line but ONLY materializes string slices for columns marked in `neededMask`
 * and exits early once past `maxNeededCol`. Cuts string/GC overhead by ~50–70% on 32M-row scans.
 */
function splitCsvLineSelectedInto(
  text: string,
  lineStart: number,
  lineEnd: number,
  delimiter: string,
  colCount: number,
  neededMask: Uint8Array,
  maxNeededCol: number,
  out: string[]
): string[] {
  if (lineEnd > lineStart && text.charCodeAt(lineEnd - 1) === 13) {
    lineEnd--;
  }
  if (delimiter.length === 1) {
    const delimCode = delimiter.charCodeAt(0);
    let col = 0;
    let fieldStart = lineStart;
    let sawQuote = false;
    for (let i = lineStart; i < lineEnd; i++) {
      const ch = text.charCodeAt(i);
      if (ch === 34) {
        sawQuote = true;
        break;
      }
      if (ch === delimCode) {
        if (col < colCount && neededMask[col]) {
          out[col] = text.slice(fieldStart, i);
        }
        col++;
        if (col > maxNeededCol) return out;
        fieldStart = i + 1;
      }
    }
    if (!sawQuote) {
      if (col <= maxNeededCol && col < colCount) {
        if (neededMask[col]) {
          out[col] = fieldStart <= lineEnd ? text.slice(fieldStart, lineEnd) : '';
        }
        col++;
        while (col <= maxNeededCol && col < colCount) {
          if (neededMask[col]) out[col] = '';
          col++;
        }
      }
      return out;
    }
  }
  return splitCsvLineRangeInto(text, lineStart, lineEnd, delimiter, colCount, out);
}

/**
 * Pure byte-level CSV scanner validating MSISDN (13..19 prefix, len >= 10)
 * and recording byte checkpoints + physical row offsets every 10k valid rows.
 */
async function scanCsvBytesWithCheckpoints(
  file: File,
  startByte: number,
  delimiter: string,
  msisdnColIndex: number,
  onProgress: (validRows: number, byteOffset: number) => void,
  shouldAbort?: () => boolean,
  dtColIndex = -1,
  dateColIndex = -1,
  dtOrderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): Promise<{
  validRows: number;
  checkpoints: number[];
  checkpointPhysicalRows: number[];
  minTimestamp: number | null;
  maxTimestamp: number | null;
  minDate: string | null;
  maxDate: string | null;
}> {
  const checkpoints: number[] = [startByte];
  const checkpointPhysicalRows: number[] = [0];
  let validRows = 0;
  let physicalRows = 0;
  let offset = startByte;
  let lastEmit = performance.now();
  const delimByte = delimiter.length === 1 ? delimiter.charCodeAt(0) : 44;
  const checkMsisdn = msisdnColIndex >= 0;
  const checkDt = dtColIndex >= 0 || dateColIndex >= 0;
  const maxNeededCol = Math.max(msisdnColIndex, dtColIndex, dateColIndex);
  let minTs = Infinity;
  let maxTs = -Infinity;

  while (offset < file.size) {
    if (shouldAbort?.()) {
      return {
        validRows,
        checkpoints,
        checkpointPhysicalRows,
        minTimestamp: Number.isFinite(minTs) ? minTs : null,
        maxTimestamp: Number.isFinite(maxTs) ? maxTs : null,
        minDate: Number.isFinite(minTs) ? formatTimestampUtc(minTs) : null,
        maxDate: Number.isFinite(maxTs) ? formatTimestampUtc(maxTs) : null,
      };
    }
    const end = Math.min(file.size, offset + CSV_SCAN_CHUNK_BYTES);
    const buffer = await file.slice(offset, end).arrayBuffer();
    if (shouldAbort?.()) {
      return {
        validRows,
        checkpoints,
        checkpointPhysicalRows,
        minTimestamp: Number.isFinite(minTs) ? minTs : null,
        maxTimestamp: Number.isFinite(maxTs) ? maxTs : null,
        minDate: Number.isFinite(minTs) ? formatTimestampUtc(minTs) : null,
        maxDate: Number.isFinite(maxTs) ? formatTimestampUtc(maxTs) : null,
      };
    }
    const bytes = new Uint8Array(buffer);
    let scanEnd = bytes.length;

    if (end < file.size) {
      const lastNl = bytes.lastIndexOf(10);
      if (lastNl !== -1) {
        scanEnd = lastNl + 1;
      }
    }

    let pos = 0;
    while (pos < scanEnd) {
      const nlPos = bytes.indexOf(10, pos);
      const lineEnd = nlPos !== -1 && nlPos < scanEnd ? nlPos : scanEnd;

      // Trim check for blank line
      let hasContent = false;
      for (let i = pos; i < lineEnd; i++) {
        const b = bytes[i];
        if (b !== 13 && b !== 32 && b !== 9) {
          hasContent = true;
          break;
        }
      }

      if (hasContent) {
        let valid = true;
        let dtStart = -1;
        let dtEnd = -1;
        let dateStart = -1;
        let dateEnd = -1;

        if (checkMsisdn || checkDt) {
          let col = 0;
          let colStart = pos;
          let inQ = false;
          let msisdnChecked = !checkMsisdn;

          for (let i = pos; i < lineEnd; i++) {
            const b = bytes[i];
            if (b === 34) {
              inQ = !inQ;
            } else if (b === delimByte && !inQ) {
              if (col === msisdnColIndex) {
                valid = isValidMsisdnBytes(bytes, colStart, i);
                msisdnChecked = true;
                if (!valid) break;
              } else if (col === dtColIndex) {
                dtStart = colStart;
                dtEnd = i;
              } else if (col === dateColIndex) {
                dateStart = colStart;
                dateEnd = i;
              }
              if (col >= maxNeededCol && msisdnChecked) {
                break;
              }
              col++;
              colStart = i + 1;
            }
          }
          if (valid && col <= maxNeededCol) {
            let cEnd = lineEnd;
            if (cEnd > colStart && bytes[cEnd - 1] === 13) cEnd--;
            if (col === msisdnColIndex && !msisdnChecked) {
              valid = isValidMsisdnBytes(bytes, colStart, cEnd);
              msisdnChecked = true;
            } else if (col === dtColIndex) {
              dtStart = colStart;
              dtEnd = cEnd;
            } else if (col === dateColIndex) {
              dateStart = colStart;
              dateEnd = cEnd;
            }
          }
          if (checkMsisdn && !msisdnChecked) {
            valid = false;
          }
        }

        if (valid) {
          validRows++;
          if (validRows % CSV_CHECKPOINT_INTERVAL === 0) {
            checkpoints.push(offset + (nlPos !== -1 && nlPos < scanEnd ? nlPos + 1 : scanEnd));
            checkpointPhysicalRows.push(physicalRows + 1);
          }
          if (checkDt) {
            let ts = dtStart >= 0
              ? extractTimestampMsFromBytes(bytes, dtStart, dtEnd, dtOrderHint, expectedMonthKey)
              : NaN;
            if (!Number.isFinite(ts) && dateStart >= 0) {
              ts = extractTimestampMsFromBytes(bytes, dateStart, dateEnd, dtOrderHint, expectedMonthKey);
            }
            if (Number.isFinite(ts)) {
              if (ts < minTs) minTs = ts;
              if (ts > maxTs) maxTs = ts;
            }
          }
        }
        physicalRows++;
      }

      pos = nlPos !== -1 && nlPos < scanEnd ? nlPos + 1 : scanEnd;
    }

    offset += scanEnd;
    const now = performance.now();
    if (now - lastEmit > 140) {
      onProgress(validRows, offset);
      lastEmit = now;
    }
  }

  return {
    validRows,
    checkpoints,
    checkpointPhysicalRows,
    minTimestamp: Number.isFinite(minTs) ? minTs : null,
    maxTimestamp: Number.isFinite(maxTs) ? maxTs : null,
    minDate: Number.isFinite(minTs) ? formatTimestampUtc(minTs) : null,
    maxDate: Number.isFinite(maxTs) ? formatTimestampUtc(maxTs) : null,
  };
}

/**
 * Ultra-fast background byte-scanner for CSV valid row count & 10k-row checkpoints.
 */
async function indexCsvInBackground(file: File, startByte: number, sessionId: number) {
  const result = await scanCsvBytesWithCheckpoints(
    file,
    startByte,
    csvDelimiter,
    csvMsisdnColIndex,
    (validRows, byteOffset) => {
      csvTotalRows = validRows;
      self.postMessage({
        type: 'ROW_COUNT_UPDATE',
        rowCount: validRows,
        percent: Math.min(99, Math.round(((byteOffset / Math.max(1, file.size)) * 100) * 100) / 100),
      });
    },
    () => sessionId !== csvCountSessionId
  );

  if (sessionId !== csvCountSessionId) return;

  csvRowCheckpoints = result.checkpoints;
  csvCheckpointPhysicalRows = result.checkpointPhysicalRows;
  csvTotalRows = result.validRows;
  if (currentMeta) {
    currentMeta = { ...currentMeta, rowCount: result.validRows, isCountingRows: false };
  }
  self.postMessage({
    type: 'ROW_COUNT_DONE',
    rowCount: result.validRows,
  });
}

async function parseCsvInstant(file: File) {
  await ensurePapa();
  sourceMode = 'csv';
  csvFile = file;
  excelWorkbook = null;
  excelDenseData = [];
  excelValidRowIndices = null;
  excelMsisdnColIndex = -1;
  sampleMatrix = [];

  const sessionId = ++csvCountSessionId;

  // Step 1: Read only first 256 KB so the UI opens IMMEDIATELY (< 50ms even for 1GB CSV!)
  const headSize = Math.min(file.size, CSV_INITIAL_SAMPLE_BYTES);
  const headBuf = await file.slice(0, headSize).arrayBuffer();
  const headBytes = new Uint8Array(headBuf);
  const { bomLen, hasBom, headerEndByte } = findHeaderEndAndBom(headBytes);
  csvDataStartByte = headerEndByte;

  const headText = new TextDecoder('utf-8').decode(headBytes.subarray(bomLen));
  const parsed = Papa.parse<string[]>(headText, {
    header: false,
    skipEmptyLines: true,
    dynamicTyping: false,
  });

  if (!parsed.data || parsed.data.length === 0) {
    throw new Error('The CSV file appears to be empty.');
  }

  if (headSize < file.size && parsed.data.length > 1) {
    parsed.data.pop();
  }

  const rawHeader = parsed.data[0];
  csvDelimiter = parsed.meta.delimiter || ',';
  const colCount = rawHeader.length;
  currentHeaders = new Array<string>(colCount);
  for (let c = 0; c < colCount; c++) {
    const h = (rawHeader[c] ?? '').replace(/^\uFEFF/, '').trim();
    currentHeaders[c] = h || `Column ${c + 1}`;
  }
  csvMsisdnColIndex = findMsisdnColIndex(currentHeaders);

  const sampleRows: string[][] = [];
  const rawSampleFallback: string[][] = [];
  const initialPage: { rowIndex: number; data: string[] }[] = [];
  let physicalIdx = 0;
  let validInitialCount = 0;

  for (let i = 1; i < parsed.data.length; i++) {
    const row = parsed.data[i];
    if (!row || row.length === 0) continue;
    const normalized =
      row.length < colCount
        ? [...row, ...new Array<string>(colCount - row.length).fill('')]
        : row.length > colCount
          ? row.slice(0, colCount)
          : row;

    if (rawSampleFallback.length < 200) rawSampleFallback.push(normalized);

    if (csvMsisdnColIndex >= 0 && !isValidMsisdn(normalized[csvMsisdnColIndex])) {
      physicalIdx++;
      continue;
    }

    if (sampleRows.length < 200) sampleRows.push(normalized);
    if (initialPage.length < 50) {
      initialPage.push({ rowIndex: physicalIdx, data: normalized });
    }
    validInitialCount++;
    physicalIdx++;
  }

  const isSmallComplete = headSize >= file.size;
  csvTotalRows = validInitialCount;
  csvRowCheckpoints = [csvDataStartByte];
  csvCheckpointPhysicalRows = [0];

  const meta: DatasetMeta = {
    fileName: file.name,
    fileSize: file.size,
    fileExt: 'csv',
    sheetNames: ['CSV'],
    sheetSummaries: [{ name: 'CSV', rowCount: csvTotalRows, colCount }],
    activeSheet: 'CSV',
    headers: currentHeaders,
    rowCount: csvTotalRows,
    isCountingRows: !isSmallComplete,
    hasBom,
    delimiter: csvDelimiter,
  };
  currentMeta = meta;

  self.postMessage({
    type: 'PARSED',
    meta,
    sampleRows: sampleRows.length > 0 ? sampleRows : rawSampleFallback,
    initialPage,
    needsSheetPicker: false,
  });

  if (!isSmallComplete) {
    void indexCsvInBackground(file, csvDataStartByte, sessionId);
  }
}

async function readCsvPageRows(start: number, count: number): Promise<{ rowIndex: number; data: string[] }[]> {
  if (!csvFile) return [];
  const checkpointIdx = Math.min(
    Math.floor(start / CSV_CHECKPOINT_INTERVAL),
    Math.max(0, csvRowCheckpoints.length - 1)
  );
  let byteOffset = csvRowCheckpoints[checkpointIdx] ?? csvDataStartByte;
  let currentValidRow = checkpointIdx * CSV_CHECKPOINT_INTERVAL;
  let physicalRow = csvCheckpointPhysicalRows[checkpointIdx] ?? 0;

  const decoder = new TextDecoder('utf-8');
  const results: { rowIndex: number; data: string[] }[] = [];
  let leftover = '';
  const colCount = currentHeaders.length;
  const SLICE_SIZE = 4 * 1024 * 1024;
  const checkMsisdn = csvMsisdnColIndex >= 0;
  const scratch = new Array<string>(colCount);

  const handleLineRange = (text: string, lineStart: number, lineEnd: number) => {
    let trimmedEnd = lineEnd;
    if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
    if (trimmedEnd <= lineStart) return;
    splitCsvLineRangeInto(text, lineStart, trimmedEnd, csvDelimiter, colCount, scratch);
    if (checkMsisdn && !isValidMsisdn(scratch[csvMsisdnColIndex])) {
      physicalRow++;
      return;
    }
    if (currentValidRow >= start && results.length < count) {
      results.push({
        rowIndex: physicalRow,
        data: scratch.slice(),
      });
    }
    currentValidRow++;
    physicalRow++;
  };

  while (byteOffset < csvFile.size && results.length < count) {
    const end = Math.min(csvFile.size, byteOffset + SLICE_SIZE);
    const buf = await csvFile.slice(byteOffset, end).arrayBuffer();
    const text = leftover + decoder.decode(buf, { stream: end < csvFile.size });
    let pos = 0;

    while (pos < text.length && results.length < count) {
      const nl = text.indexOf('\n', pos);
      if (nl === -1) break;
      handleLineRange(text, pos, nl);
      pos = nl + 1;
    }

    leftover = end < csvFile.size ? text.slice(pos) : '';
    if (end >= csvFile.size && pos < text.length && results.length < count) {
      handleLineRange(text, pos, text.length);
    }

    byteOffset = end;
  }

  if (results.length < count && leftover) {
    handleLineRange(leftover, 0, leftover.length);
  }

  return results;
}

function applyRowOverride(
  row: string[],
  override?: Record<number, string>
): string[] {
  if (!override) return row;
  const copy = row.slice();
  for (const key in override) {
    const idx = Number(key);
    if (Number.isInteger(idx) && idx >= 0 && idx < copy.length) {
      copy[idx] = override[idx];
    }
  }
  return copy;
}

interface RawColumnFilterSpec {
  colIdx: number;
  values: string[];
}

interface ResolvedColumnFilter {
  colIdx: number;
  allowed: Set<string>;
}

function buildResolvedFilterSets(
  columnFilters: RawColumnFilterSpec[] | undefined,
  colCount: number
): ResolvedColumnFilter[] {
  if (!columnFilters || columnFilters.length === 0) return [];
  const out: ResolvedColumnFilter[] = [];
  for (let i = 0; i < columnFilters.length; i++) {
    const f = columnFilters[i];
    if (!f || f.colIdx < 0 || f.colIdx >= colCount || !Array.isArray(f.values) || f.values.length === 0) {
      continue;
    }
    const allowed = new Set<string>();
    for (let j = 0; j < f.values.length; j++) {
      allowed.add(String(f.values[j]).trim().toLowerCase());
    }
    out.push({ colIdx: f.colIdx, allowed });
  }
  return out;
}

function matchesColumnFilters(displayRow: string[], filters: ResolvedColumnFilter[]): boolean {
  for (let i = 0; i < filters.length; i++) {
    const f = filters[i];
    const rawVal = (displayRow[f.colIdx] ?? '').trim().toLowerCase();
    const key = rawVal === '' ? '(blank)' : rawVal;
    if (!f.allowed.has(key)) return false;
  }
  return true;
}

async function filterCsvPage(
  requestId: number,
  start: number,
  count: number,
  search: string,
  errorsOnly: boolean,
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy,
  overrides?: RowOverrideMap,
  wrapupMap?: WrapupMapping,
  columnFilters?: RawColumnFilterSpec[]
) {
  if (!csvFile) return;
  const q = search.trim().toLowerCase();
  const decoder = new TextDecoder('utf-8');
  const colCount = currentHeaders.length;
  const outColCount = columns.length;
  const resolvedFilters = buildResolvedFilterSets(columnFilters, outColCount);
  const hasColFilters = resolvedFilters.length > 0;
  const pageRows: { rowIndex: number; data: string[] }[] = [];
  let matched = 0;
  let rowIndex = 0;
  let leftover = '';
  let byteOffset = csvDataStartByte;
  const CHUNK = 12 * 1024 * 1024;
  const timeCtx = buildTimeRuleContext(columns);
  const checkMsisdn = csvMsisdnColIndex >= 0;
  const scratch = new Array<string>(colCount);
  const outDisplay = hasColFilters ? new Array<string>(outColCount) : [];

  const processLineRange = (text: string, lineStart: number, lineEnd: number) => {
    let trimmedEnd = lineEnd;
    if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
    if (trimmedEnd <= lineStart) return;

    const ov = overrides ? overrides[String(rowIndex)] : undefined;

    // Fast raw-string search rejection before splitting columns (when no override on row and no computed col filters)
    if (q && !ov && !hasColFilters) {
      const sliceStr = text.slice(lineStart, trimmedEnd);
      if (!sliceStr.toLowerCase().includes(q)) {
        rowIndex++;
        return;
      }
    }

    splitCsvLineRangeInto(text, lineStart, trimmedEnd, csvDelimiter, colCount, scratch);
    const row = ov ? applyRowOverride(scratch, ov) : scratch;

    if (checkMsisdn && !isValidMsisdn(row[csvMsisdnColIndex])) {
      rowIndex++;
      return;
    }

    if (errorsOnly) {
      if (!checkRowHasErrorFast(row, columns, timeCtx, undefined, ov)) {
        rowIndex++;
        return;
      }
    }

    if (hasColFilters) {
      evaluateRowToDisplayArray(
        row,
        columns,
        globalStrategy,
        timeCtx,
        outDisplay,
        wrapupMap,
        undefined,
        ov
      );
      if (!matchesColumnFilters(outDisplay, resolvedFilters)) {
        rowIndex++;
        return;
      }
    }

    if (q && (ov || hasColFilters)) {
      let hit = false;
      for (let c = 0; c < row.length; c++) {
        if ((row[c] ?? '').toLowerCase().includes(q)) {
          hit = true;
          break;
        }
      }
      if (!hit && hasColFilters) {
        for (let c = 0; c < outColCount; c++) {
          if ((outDisplay[c] ?? '').toLowerCase().includes(q)) {
            hit = true;
            break;
          }
        }
      }
      if (!hit) {
        rowIndex++;
        return;
      }
    }

    if (matched >= start && pageRows.length < count) {
      pageRows.push({ rowIndex, data: ov ? row : row.slice() });
    }
    matched++;
    rowIndex++;
  };

  while (byteOffset < csvFile.size) {
    if (requestId !== activePageRequestId) return;

    const end = Math.min(csvFile.size, byteOffset + CHUNK);
    const buf = await csvFile.slice(byteOffset, end).arrayBuffer();
    if (requestId !== activePageRequestId) return;

    const text = leftover + decoder.decode(buf, { stream: end < csvFile.size });
    let pos = 0;
    while (pos < text.length) {
      const nl = text.indexOf('\n', pos);
      if (nl === -1) break;
      processLineRange(text, pos, nl);
      pos = nl + 1;
    }
    if (end < csvFile.size) {
      leftover = text.slice(pos);
    } else {
      leftover = '';
      if (pos < text.length) {
        processLineRange(text, pos, text.length);
      }
    }

    byteOffset = end;
  }

  if (requestId !== activePageRequestId) return;

  self.postMessage({
    type: 'PAGE_DATA',
    requestId,
    totalFiltered: matched,
    rows: pageRows,
  });
}

function loadExcelSheet(
  wb: XLSXTypes.WorkBook,
  sheetName: string | undefined,
  fileName: string,
  fileSize: number,
  fileExt: 'xlsx' | 'xls',
  isInitialOpen: boolean
) {
  const sheetSummaries: SheetSummary[] = wb.SheetNames.map((name) => {
    const s = wb.Sheets[name];
    const ref = s?.['!ref'];
    if (!ref) return { name, rowCount: 0, colCount: 0 };
    const rng = XLSX.utils.decode_range(ref);
    return {
      name,
      rowCount: Math.max(0, rng.e.r - rng.s.r),
      colCount: Math.max(0, rng.e.c - rng.s.c + 1),
    };
  });

  const targetSheet = sheetName && wb.Sheets[sheetName] ? sheetName : wb.SheetNames[0];
  const sheet = wb.Sheets[targetSheet];
  const ref = sheet?.['!ref'];

  if (!sheet || !ref) {
    excelDenseData = [];
    excelRowCount = 0;
    excelColCount = 0;
    excelMsisdnColIndex = -1;
    excelValidRowIndices = null;
    currentHeaders = [];
    const meta: DatasetMeta = {
      fileName,
      fileSize,
      fileExt,
      sheetNames: wb.SheetNames,
      sheetSummaries,
      activeSheet: targetSheet,
      headers: [],
      rowCount: 0,
      hasBom: false,
    };
    currentMeta = meta;
    return { meta, sampleRows: [], initialPage: [], needsSheetPicker: isInitialOpen && wb.SheetNames.length > 1 };
  }

  const range = XLSX.utils.decode_range(ref);
  excelStartRow = range.s.r + 1;
  excelStartCol = range.s.c;
  excelColCount = Math.max(0, range.e.c - range.s.c + 1);
  const rawRowCount = Math.max(0, range.e.r - range.s.r);

  excelDenseData = getDenseRows(sheet);

  const headerRow = excelDenseData[range.s.r] ?? [];
  currentHeaders = new Array<string>(excelColCount);
  for (let c = 0; c < excelColCount; c++) {
    const h = cellToRawString(headerRow[excelStartCol + c]).replace(/^\uFEFF/, '').trim();
    currentHeaders[c] = h || `Column ${c + 1}`;
  }

  excelMsisdnColIndex = findMsisdnColIndex(currentHeaders);
  if (excelMsisdnColIndex >= 0) {
    const validList: number[] = [];
    for (let r = 0; r < rawRowCount; r++) {
      const sRow = excelDenseData[excelStartRow + r];
      if (!sRow) continue;
      const msisdnStr = cellToRawString(sRow[excelStartCol + excelMsisdnColIndex]);
      if (isValidMsisdn(msisdnStr)) {
        validList.push(r);
      }
    }
    excelValidRowIndices = validList;
    excelRowCount = validList.length;
  } else {
    excelValidRowIndices = null;
    excelRowCount = rawRowCount;
  }

  const sampleCount = Math.min(200, excelRowCount);
  const sampleRows: string[][] = new Array(sampleCount);
  for (let r = 0; r < sampleCount; r++) {
    const physIdx = excelValidRowIndices ? excelValidRowIndices[r] : r;
    sampleRows[r] = readExcelRowLazy(physIdx);
  }

  const sampleFallback: string[][] = [];
  if (sampleRows.length === 0 && rawRowCount > 0) {
    for (let r = 0; r < rawRowCount && sampleFallback.length < 200; r++) {
      sampleFallback.push(readExcelRowLazy(r));
    }
  }

  const initCount = Math.min(50, excelRowCount);
  const initialPage: { rowIndex: number; data: string[] }[] = new Array(initCount);
  for (let r = 0; r < initCount; r++) {
    const physIdx = excelValidRowIndices ? excelValidRowIndices[r] : r;
    initialPage[r] = { rowIndex: physIdx, data: sampleRows[r] ?? readExcelRowLazy(physIdx) };
  }

  excelWorkbook = wb.SheetNames.length > 1 ? wb : null;

  const meta: DatasetMeta = {
    fileName,
    fileSize,
    fileExt,
    sheetNames: wb.SheetNames,
    sheetSummaries,
    activeSheet: targetSheet,
    headers: currentHeaders,
    rowCount: excelRowCount,
    hasBom: false,
  };
  currentMeta = meta;

  return {
    meta,
    sampleRows: sampleRows.length > 0 ? sampleRows : sampleFallback,
    initialPage,
    needsSheetPicker: isInitialOpen && wb.SheetNames.length > 1,
  };
}

async function forEachSourceRow(
  onRow: (srcRow: string[], rowIndex: number) => void,
  progressLabel: string,
  overrides?: RowOverrideMap,
  onChunkBoundary?: () => Promise<void>,
  shouldCancel?: () => boolean,
  emitProgress = true
) {
  let lastEmit = performance.now();
  const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);

  if (sourceMode === 'csv' && csvFile) {
    const decoder = new TextDecoder('utf-8');
    const colCount = currentHeaders.length;
    let byteOffset = csvDataStartByte;
    let leftover = '';
    let rowIndex = 0;
    const CHUNK = 16 * 1024 * 1024;
    const checkMsisdn = csvMsisdnColIndex >= 0;
    const scratch = new Array<string>(colCount);
    const totalBytes = Math.max(1, csvFile.size);
    const totalExpectedRows = csvTotalRows > 0 ? csvTotalRows : (currentMeta?.rowCount ?? 0);

    const handleRange = (text: string, lineStart: number, lineEnd: number) => {
      let trimmedEnd = lineEnd;
      if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
      if (trimmedEnd <= lineStart) return;
      splitCsvLineRangeInto(text, lineStart, trimmedEnd, csvDelimiter, colCount, scratch);
      const ov = hasOverrides ? overrides![String(rowIndex)] : undefined;
      const row = ov ? applyRowOverride(scratch, ov) : scratch;
      if (checkMsisdn && !isValidMsisdn(row[csvMsisdnColIndex])) {
        rowIndex++;
        return;
      }
      onRow(row, rowIndex++);

      if (emitProgress && (rowIndex & 2047) === 0) {
        const now = performance.now();
        if (now - lastEmit > 150) {
          const pct = totalExpectedRows > 0
            ? Math.min(99.99, Math.round((rowIndex / totalExpectedRows) * 10000) / 100)
            : Math.min(99.99, Math.round((byteOffset / totalBytes) * 10000) / 100);
          postProgress(progressLabel, rowIndex, pct);
          lastEmit = now;
        }
      }
    };

    while (byteOffset < csvFile.size) {
      if (shouldCancel?.()) return;
      const end = Math.min(csvFile.size, byteOffset + CHUNK);
      const buf = await csvFile.slice(byteOffset, end).arrayBuffer();
      if (shouldCancel?.()) return;
      const text = leftover + decoder.decode(buf, { stream: end < csvFile.size });
      let pos = 0;

      while (pos < text.length) {
        const nl = text.indexOf('\n', pos);
        if (nl === -1) break;
        handleRange(text, pos, nl);
        pos = nl + 1;
      }

      if (end < csvFile.size) {
        leftover = text.slice(pos);
      } else {
        leftover = '';
        if (pos < text.length) {
          handleRange(text, pos, text.length);
        }
      }

      if (onChunkBoundary) await onChunkBoundary();
      if (shouldCancel?.()) return;

      byteOffset = end;
      const now = performance.now();
      if (emitProgress && now - lastEmit > 150) {
        const pct = totalExpectedRows > 0
          ? Math.min(99.99, Math.round((rowIndex / totalExpectedRows) * 10000) / 100)
          : Math.min(99.99, Math.round((byteOffset / totalBytes) * 10000) / 100);
        postProgress(progressLabel, rowIndex, pct);
        lastEmit = now;
      }
    }
    if (leftover) {
      handleRange(leftover, 0, leftover.length);
    }
    if (onChunkBoundary) await onChunkBoundary();
    return;
  }

  if (sourceMode === 'excel') {
    const total = excelRowCount;
    const indices = excelValidRowIndices;
    for (let r = 0; r < total; r++) {
      if ((r & 2047) === 0 && shouldCancel?.()) return;
      const physIdx = indices ? indices[r] : r;
      const raw = readExcelRowLazy(physIdx);
      const ov = hasOverrides ? overrides![String(physIdx)] : undefined;
      const row = ov ? applyRowOverride(raw, ov) : raw;
      if (excelMsisdnColIndex >= 0 && !isValidMsisdn(row[excelMsisdnColIndex])) continue;
      onRow(row, physIdx);
      if ((r & 2047) === 0) {
        if (onChunkBoundary) await onChunkBoundary();
        if (shouldCancel?.()) return;
        const now = performance.now();
        if (emitProgress && now - lastEmit > 150) {
          postProgress(
            progressLabel,
            r + 1,
            Math.min(99.99, Math.round(((r + 1) / Math.max(1, total)) * 10000) / 100)
          );
          lastEmit = now;
        }
      }
    }
    if (onChunkBoundary) await onChunkBoundary();
    return;
  }

  const msisdnIdx = findMsisdnColIndex(currentHeaders);
  const total = sampleMatrix.length;
  for (let r = 0; r < total; r++) {
    if ((r & 1023) === 0 && shouldCancel?.()) return;
    const raw = sampleMatrix[r];
    const ov = hasOverrides ? overrides![String(r)] : undefined;
    const row = ov ? applyRowOverride(raw, ov) : raw;
    if (msisdnIdx >= 0 && !isValidMsisdn(row[msisdnIdx])) continue;
    onRow(row, r);
  }
  if (onChunkBoundary) await onChunkBoundary();
}

function formatCellsToXmlRow(
  cells: { t: 's' | 'n' | 'b' | 'z'; v: string | number | boolean }[],
  rowNum: number,
  colStyleIdxs: number[],
  textStyleIdx: number
): string {
  let xml = '';
  const len = cells.length;
  for (let c = 0; c < len; c++) {
    const cell = cells[c];
    if (!cell || cell.t === 'z') {
      xml += FastXlsxWriter.cellEmpty(c, rowNum, textStyleIdx);
      continue;
    }
    if (cell.t === 's') {
      const s = cell.v as string;
      xml += s
        ? FastXlsxWriter.cellString(c, rowNum, s, textStyleIdx)
        : FastXlsxWriter.cellEmpty(c, rowNum, textStyleIdx);
    } else if (cell.t === 'n') {
      xml += FastXlsxWriter.cellNumber(c, rowNum, cell.v as number, colStyleIdxs[c]);
    } else if (cell.t === 'b') {
      xml += FastXlsxWriter.cellBool(c, rowNum, Boolean(cell.v), textStyleIdx);
    }
  }
  return xml;
}

interface ExportFilterOptions {
  search?: string;
  errorsOnly?: boolean;
  columnFilters?: RawColumnFilterSpec[];
}

async function buildExportBlob(
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy,
  format: ExportFormat,
  includeBom: boolean,
  overrides?: RowOverrideMap,
  wrapupMap?: WrapupMapping,
  filterOpts?: ExportFilterOptions
): Promise<{
  blob: Blob;
  splitSheets: number;
  exportedRows: number;
  duplicatesRemoved: number;
}> {
  const timeCtx = buildTimeRuleContext(columns);
  const totalExpectedRows =
    csvTotalRows > 0 ? csvTotalRows : excelRowCount > 0 ? excelRowCount : currentMeta?.rowCount ?? 0;
  const colCount = columns.length;
  const outDisplay = new Array<string>(colCount);
  const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);
  const q = (filterOpts?.search ?? '').trim().toLowerCase();
  const errorsOnly = Boolean(filterOpts?.errorsOnly);
  const resolvedFilters = buildResolvedFilterSets(filterOpts?.columnFilters, colCount);
  const hasColFilters = resolvedFilters.length > 0;
  const useHashDedup = totalExpectedRows > 250_000;
  const seenKeys = useHashDedup ? null : new Set<string>();
  const seenHashes = useHashDedup ? new Set<bigint>() : null;
  let exportedRows = 0;
  let duplicatesRemoved = 0;

  const isDuplicateRowCells = (cells: string[]): boolean => {
    if (seenHashes) {
      const [h1, h2] = hashCellArray64(cells);
      const h64 = (BigInt(h1 >>> 0) << 32n) | BigInt(h2 >>> 0);
      if (seenHashes.has(h64)) return true;
      seenHashes.add(h64);
      return false;
    }
    let key = cells[0] ?? '';
    for (let c = 1; c < colCount; c++) {
      key += '\x00' + (cells[c] ?? '');
    }
    if (seenKeys!.has(key)) return true;
    seenKeys!.add(key);
    return false;
  };

  if (format === 'csv') {
    const parts: BlobPart[] = [];
    if (includeBom) parts.push('\uFEFF');
    parts.push(columns.map((c) => escapeCsvCell(c.name)).join(',') + '\r\n');

    let buf: string[] = [];
    const flushCsvBuffer = () => {
      if (buf.length === 0) return;
      parts.push(buf.join('\r\n') + '\r\n');
      buf = [];
    };

    await forEachSourceRow(
      (srcRow, rowIndex) => {
        const ov = hasOverrides ? overrides![String(rowIndex)] : undefined;
        if (errorsOnly && !checkRowHasErrorFast(srcRow, columns, timeCtx, undefined, ov)) {
          return;
        }
        evaluateRowToDisplayArray(
          srcRow,
          columns,
          globalStrategy,
          timeCtx,
          outDisplay,
          wrapupMap,
          undefined,
          ov
        );
        if (hasColFilters && !matchesColumnFilters(outDisplay, resolvedFilters)) {
          return;
        }
        if (q) {
          let hit = false;
          for (let c = 0; c < srcRow.length; c++) {
            if ((srcRow[c] ?? '').toLowerCase().includes(q)) {
              hit = true;
              break;
            }
          }
          if (!hit) {
            for (let c = 0; c < colCount; c++) {
              if ((outDisplay[c] ?? '').toLowerCase().includes(q)) {
                hit = true;
                break;
              }
            }
          }
          if (!hit) return;
        }
        if (isDuplicateRowCells(outDisplay)) {
          duplicatesRemoved++;
          return;
        }
        let line = escapeCsvCell(outDisplay[0] ?? '');
        for (let c = 1; c < colCount; c++) {
          line += ',' + escapeCsvCell(outDisplay[c]);
        }
        buf.push(line);
        exportedRows++;
        if (buf.length >= 32_768) {
          flushCsvBuffer();
        }
      },
      'Exporting CSV…',
      overrides
    );

    if (buf.length > 0) {
      parts.push(buf.join('\r\n'));
    }

    postProgress('Exporting CSV…', totalExpectedRows, 100);
    return {
      blob: new Blob(parts, { type: 'text/csv;charset=utf-8;' }),
      splitSheets: 1,
      exportedRows,
      duplicatesRemoved,
    };
  }

  // Fast streaming Excel (.xlsx) writer — bypasses slow SheetJS XLSX.write()
  const writer = new FastXlsxWriter();
  const baseName = 'Sheet';
  const headers = columns.map((c) => c.name);
  const colWidths = columns.map((c) => estimateHeaderColWidth(c.name));
  const preparedExcelCols = prepareExcelColumns(columns, globalStrategy);
  const textStyleIdx = writer.registerStyle('@');
  const colStyleIdxs = preparedExcelCols.map((p) => writer.registerStyle(p.excelNumFmt));
  const excelDedupCells = new Array<string>(colCount);

  let sheetIdx = 1;
  writer.beginSheet(`${baseName}${sheetIdx}`, headers, colWidths);

  await forEachSourceRow(
    (srcRow, rowIndex) => {
      const ov = hasOverrides ? overrides![String(rowIndex)] : undefined;
      if (errorsOnly && !checkRowHasErrorFast(srcRow, columns, timeCtx, undefined, ov)) {
        return;
      }
      if (hasColFilters || q) {
        evaluateRowToDisplayArray(
          srcRow,
          columns,
          globalStrategy,
          timeCtx,
          outDisplay,
          wrapupMap,
          undefined,
          ov
        );
        if (hasColFilters && !matchesColumnFilters(outDisplay, resolvedFilters)) {
          return;
        }
        if (q) {
          let hit = false;
          for (let c = 0; c < srcRow.length; c++) {
            if ((srcRow[c] ?? '').toLowerCase().includes(q)) {
              hit = true;
              break;
            }
          }
          if (!hit) {
            for (let c = 0; c < colCount; c++) {
              if ((outDisplay[c] ?? '').toLowerCase().includes(q)) {
                hit = true;
                break;
              }
            }
          }
          if (!hit) return;
        }
      }
      const rowCells = evaluateRowToExcelCells(
        srcRow,
        preparedExcelCols,
        timeCtx,
        wrapupMap,
        undefined,
        ov
      );
      for (let c = 0; c < colCount; c++) {
        const v = rowCells[c]?.v;
        excelDedupCells[c] = v === null || v === undefined ? '' : String(v);
      }
      if (isDuplicateRowCells(excelDedupCells)) {
        duplicatesRemoved++;
        return;
      }
      const rowNum = writer.getNextRowNum();
      writer.appendRawRow(formatCellsToXmlRow(rowCells, rowNum, colStyleIdxs, textStyleIdx));
      exportedRows++;
      if (writer.getActiveRowCount() >= EXCEL_MAX_DATA_ROWS) {
        // Defer finish/roll only when hitting 1M row limit
        void writer.finishSheet();
        sheetIdx++;
        writer.beginSheet(`${baseName}${sheetIdx}`, headers, colWidths);
      }
    },
    'Building Excel workbook…',
    overrides
  );

  postProgress('Finalizing Excel file…', totalExpectedRows, 96);
  const blob = await writer.buildBlob();
  postProgress('Excel workbook ready', totalExpectedRows, 100);
  return { blob, splitSheets: sheetIdx, exportedRows, duplicatesRemoved };
}

async function exportDataset(
  columns: ColumnConfig[],
  globalStrategy: ErrorHandlingStrategy,
  format: ExportFormat,
  fileName: string,
  includeBom: boolean,
  overrides?: RowOverrideMap,
  fileHandle?: FileSystemFileHandle,
  wrapupMap?: WrapupMapping,
  filterOpts?: ExportFilterOptions
) {
  const finalName = fileName.toLowerCase().endsWith(`.${format}`)
    ? fileName
    : `${fileName}.${format}`;

  const { blob, splitSheets, exportedRows, duplicatesRemoved } = await buildExportBlob(
    columns,
    globalStrategy,
    format,
    includeBom,
    overrides,
    wrapupMap,
    filterOpts
  );

  if (fileHandle) {
    const writable = await fileHandle.createWritable();
    await writable.write(blob);
    await writable.close();
    self.postMessage({
      type: 'EXPORT_READY',
      streamedToDisk: true,
      fileName: finalName,
      splitSheets,
      exportedRows,
      duplicatesRemoved,
    });
    return;
  }

  self.postMessage({
    type: 'EXPORT_READY',
    blob,
    fileName: finalName,
    splitSheets,
    exportedRows,
    duplicatesRemoved,
  });
}

function normKey(name: string): string {
  return normalizeHeaderKey(name);
}

async function readFileHeaderFast(file: File): Promise<{ headers: string[]; delimiter: string; headerEndByte: number; sampleRows: string[][] }> {
  const isCsv = file.name.toLowerCase().endsWith('.csv');
  if (isCsv) {
    await ensurePapa();
    const headSize = Math.min(file.size, CSV_INITIAL_SAMPLE_BYTES);
    const buf = await file.slice(0, headSize).arrayBuffer();
    const bytes = new Uint8Array(buf);
    const { bomLen, headerEndByte } = findHeaderEndAndBom(bytes);
    const text = new TextDecoder('utf-8').decode(bytes.subarray(bomLen));
    const parsed = Papa.parse<string[]>(text, {
      header: false,
      skipEmptyLines: true,
      dynamicTyping: false,
    });
    if (headSize < file.size && parsed.data.length > 1) {
      parsed.data.pop();
    }
    const rawHeader = parsed.data[0] ?? [];
    const headers = rawHeader.map((h, i) => (h ?? '').replace(/^\uFEFF/, '').trim() || `Column ${i + 1}`);
    const sampleRows = parsed.data.slice(1, 100);
    return { headers, delimiter: parsed.meta.delimiter || ',', headerEndByte, sampleRows };
  }

  // Excel: read only first 100 rows for instant header inspection
  await ensureXlsx();
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, {
    type: 'array',
    dense: true,
    sheetRows: 100,
    cellDates: false,
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
    cellText: false,
    cellNF: true,
    raw: true,
  });
  const firstSheet = wb.SheetNames[0];
  const sheet = wb.Sheets[firstSheet];
  const dense = getDenseRows(sheet);
  const headerDense = dense[0] ?? [];
  const headers = headerDense.map((cell, i) => cellToRawString(cell).replace(/^\uFEFF/, '').trim() || `Column ${i + 1}`);
  const sampleRows: string[][] = [];
  for (let r = 1; r < dense.length && r < 100; r++) {
    const src = dense[r];
    if (!src) continue;
    sampleRows.push(headers.map((_, c) => cellToRawString(src[c])));
  }
  return { headers, delimiter: ',', headerEndByte: 0, sampleRows };
}

async function inspectSingleFileWithProgress(
  id: string,
  file: File
): Promise<{
  headers: string[];
  rowCount: number;
  formatReport: FileFormatReport;
  minDate?: string | null;
  maxDate?: string | null;
  minTimestamp?: number | null;
  maxTimestamp?: number | null;
}> {
  const isCsv = file.name.toLowerCase().endsWith('.csv');

  if (isCsv) {
    await ensurePapa();
    self.postMessage({ type: 'FILE_INSPECT_PROGRESS', id, status: 'reading', progress: 5 });
    const headSize = Math.min(file.size, CSV_INITIAL_SAMPLE_BYTES);
    const buf = await file.slice(0, headSize).arrayBuffer();
    const bytes = new Uint8Array(buf);
    const { bomLen, headerEndByte } = findHeaderEndAndBom(bytes);
    const text = new TextDecoder('utf-8').decode(bytes.subarray(bomLen));
    const parsed = Papa.parse<string[]>(text, {
      header: false,
      skipEmptyLines: true,
      dynamicTyping: false,
    });
    if (headSize < file.size && parsed.data.length > 1) {
      parsed.data.pop();
    }
    const rawHeader = parsed.data[0] ?? [];
    const colCount = rawHeader.length;
    const headers = rawHeader.map((h, i) => (h ?? '').replace(/^\uFEFF/, '').trim() || `Column ${i + 1}`);
    const delimiter = parsed.meta.delimiter || ',';
    const msisdnColIndex = findMsisdnColIndex(headers);

    const rawSampleRows = parsed.data.slice(1, 201).map((r) =>
      r.length < colCount
        ? [...r, ...new Array<string>(colCount - r.length).fill('')]
        : r.length > colCount
          ? r.slice(0, colCount)
          : r
    );
    const validSampleRows =
      msisdnColIndex >= 0
        ? rawSampleRows.filter((r) => isValidMsisdn(r[msisdnColIndex]))
        : rawSampleRows;
    const sampleRows = validSampleRows.length > 0 ? validSampleRows : rawSampleRows;
    const formatReport = validateFileAgainstStandardSchema(headers, rawSampleRows, file.name);
    const { dtColIndex, dateColIndex } = findCombinerDateTimeCols(headers);
    const sampleCols = createColumnsFromSamples(headers, rawSampleRows, file.name);
    const dtColCfg = dtColIndex >= 0 ? sampleCols[dtColIndex] : undefined;
    const dtOrderHint: 'DMY' | 'MDY' = dtColCfg?.dateOrderHint ?? 'DMY';
    const expectedMonthKey = dtColCfg?.expectedMonthKey ?? null;

    let checkpoints: number[] = [headerEndByte];
    let checkpointPhysicalRows: number[] = [0];
    let rows = 0;
    let minTimestamp: number | null = null;
    let maxTimestamp: number | null = null;
    let minDate: string | null = null;
    let maxDate: string | null = null;

    if (headSize >= file.size) {
      let minTs = Infinity;
      let maxTs = -Infinity;
      for (let i = 1; i < parsed.data.length; i++) {
        const row = parsed.data[i];
        if (!row) continue;
        if (msisdnColIndex >= 0 && !isValidMsisdn(row[msisdnColIndex])) continue;
        rows++;
        let ts = dtColIndex >= 0
          ? parseDateTimeTimestampMs(row[dtColIndex], dtOrderHint, expectedMonthKey)
          : NaN;
        if (!Number.isFinite(ts) && dateColIndex >= 0) {
          ts = parseDateTimeTimestampMs(row[dateColIndex], dtOrderHint, expectedMonthKey);
        }
        if (Number.isFinite(ts)) {
          if (ts < minTs) minTs = ts;
          if (ts > maxTs) maxTs = ts;
        }
      }
      if (Number.isFinite(minTs)) {
        minTimestamp = minTs;
        minDate = formatTimestampUtc(minTs);
      }
      if (Number.isFinite(maxTs)) {
        maxTimestamp = maxTs;
        maxDate = formatTimestampUtc(maxTs);
      }
    } else {
      const scanned = await scanCsvBytesWithCheckpoints(
        file,
        headerEndByte,
        delimiter,
        msisdnColIndex,
        (validCount, byteOffset) => {
          const pct = Math.min(99.99, Math.round((byteOffset / Math.max(1, file.size)) * 10000) / 100);
          self.postMessage({
            type: 'FILE_INSPECT_PROGRESS',
            id,
            status: 'reading',
            progress: pct,
            rowCount: validCount,
            headers,
          });
        },
        undefined,
        dtColIndex,
        dateColIndex,
        dtOrderHint,
        expectedMonthKey
      );
      rows = scanned.validRows;
      checkpoints = scanned.checkpoints;
      checkpointPhysicalRows = scanned.checkpointPhysicalRows;
      minTimestamp = scanned.minTimestamp;
      maxTimestamp = scanned.maxTimestamp;
      minDate = scanned.minDate;
      maxDate = scanned.maxDate;
    }

    combinerFileIndexCache.set(id, {
      id,
      fileName: file.name,
      fileSize: file.size,
      ext: 'csv',
      headers,
      delimiter,
      headerEndByte,
      msisdnColIndex,
      checkpoints,
      checkpointPhysicalRows,
      rowCount: rows,
      sampleRows,
      formatReport,
      minDate,
      maxDate,
      minTimestamp,
      maxTimestamp,
    });

    self.postMessage({
      type: 'FILE_INSPECT_PROGRESS',
      id,
      status: 'done',
      progress: 100,
      rowCount: rows,
      headers,
      formatReport,
      minDate,
      maxDate,
      minTimestamp,
      maxTimestamp,
    });
    return { headers, rowCount: rows, formatReport, minDate, maxDate, minTimestamp, maxTimestamp };
  }

  // Excel: read header, sampleRows, formatReport & MSISDN-filtered row count + min/max dates
  await ensureXlsx();
  self.postMessage({ type: 'FILE_INSPECT_PROGRESS', id, status: 'reading', progress: 25 });
  const buf = await file.arrayBuffer();
  self.postMessage({ type: 'FILE_INSPECT_PROGRESS', id, status: 'reading', progress: 65 });
  const wb = XLSX.read(buf, {
    type: 'array',
    dense: true,
    cellDates: false,
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
    cellText: false,
    cellNF: true,
    raw: true,
  });
  const firstSheet = wb.SheetNames[0];
  const sheet = wb.Sheets[firstSheet];
  const ref = sheet?.['!ref'];
  let headers: string[] = [];
  let rowCount = 0;
  let msisdnColIndex = -1;
  const rawSampleRows: string[][] = [];
  const validSampleRows: string[][] = [];
  const ext: 'xlsx' | 'xls' = file.name.toLowerCase().endsWith('.xls') ? 'xls' : 'xlsx';
  let minTimestamp: number | null = null;
  let maxTimestamp: number | null = null;
  let minDate: string | null = null;
  let maxDate: string | null = null;

  if (ref) {
    const rng = XLSX.utils.decode_range(ref);
    const dense = getDenseRows(sheet);
    const headerDense = dense[rng.s.r] ?? [];
    const colCount = Math.max(0, rng.e.c - rng.s.c + 1);
    headers = new Array(colCount);
    for (let c = 0; c < colCount; c++) {
      headers[c] = cellToRawString(headerDense[rng.s.c + c]).replace(/^\uFEFF/, '').trim() || `Column ${c + 1}`;
    }
    msisdnColIndex = findMsisdnColIndex(headers);
    const rawRowCount = Math.max(0, rng.e.r - rng.s.r);
    const { dtColIndex, dateColIndex } = findCombinerDateTimeCols(headers);

    for (let r = rng.s.r + 1; r <= rng.e.r && rawSampleRows.length < 200; r++) {
      const sRow = dense[r];
      if (!sRow) continue;
      const arr = new Array<string>(colCount);
      for (let c = 0; c < colCount; c++) arr[c] = cellToRawString(sRow[rng.s.c + c]);
      rawSampleRows.push(arr);
    }

    const sampleCols = createColumnsFromSamples(headers, rawSampleRows, file.name);
    const dtColCfg = dtColIndex >= 0 ? sampleCols[dtColIndex] : undefined;
    const dtOrderHint: 'DMY' | 'MDY' = dtColCfg?.dateOrderHint ?? 'DMY';
    const expectedMonthKey = dtColCfg?.expectedMonthKey ?? null;
    let minTs = Infinity;
    let maxTs = -Infinity;

    let validRowIndices: number[] | null = null;
    if (msisdnColIndex >= 0) {
      validRowIndices = [];
      for (let r = 0; r < rawRowCount; r++) {
        const sRow = dense[rng.s.r + 1 + r];
        if (!sRow) continue;
        const msisdnStr = cellToRawString(sRow[rng.s.c + msisdnColIndex]);
        if (isValidMsisdn(msisdnStr)) {
          validRowIndices.push(r);
          if (validSampleRows.length < 200) {
            const arr = new Array<string>(colCount);
            for (let c = 0; c < colCount; c++) arr[c] = cellToRawString(sRow[rng.s.c + c]);
            validSampleRows.push(arr);
          }
          let ts = dtColIndex >= 0
            ? parseDateTimeTimestampMs(cellToRawString(sRow[rng.s.c + dtColIndex]), dtOrderHint, expectedMonthKey)
            : NaN;
          if (!Number.isFinite(ts) && dateColIndex >= 0) {
            ts = parseDateTimeTimestampMs(cellToRawString(sRow[rng.s.c + dateColIndex]), dtOrderHint, expectedMonthKey);
          }
          if (Number.isFinite(ts)) {
            if (ts < minTs) minTs = ts;
            if (ts > maxTs) maxTs = ts;
          }
        }
      }
      rowCount = validRowIndices.length;
    } else {
      rowCount = rawRowCount;
      for (let r = rng.s.r + 1; r <= rng.e.r; r++) {
        const sRow = dense[r];
        if (!sRow) continue;
        let ts = dtColIndex >= 0
          ? parseDateTimeTimestampMs(cellToRawString(sRow[rng.s.c + dtColIndex]), dtOrderHint, expectedMonthKey)
          : NaN;
        if (!Number.isFinite(ts) && dateColIndex >= 0) {
          ts = parseDateTimeTimestampMs(cellToRawString(sRow[rng.s.c + dateColIndex]), dtOrderHint, expectedMonthKey);
        }
        if (Number.isFinite(ts)) {
          if (ts < minTs) minTs = ts;
          if (ts > maxTs) maxTs = ts;
        }
      }
    }

    if (Number.isFinite(minTs)) {
      minTimestamp = minTs;
      minDate = formatTimestampUtc(minTs);
    }
    if (Number.isFinite(maxTs)) {
      maxTimestamp = maxTs;
      maxDate = formatTimestampUtc(maxTs);
    }

    lastExcelCombinerCache = {
      id,
      fileName: file.name,
      fileSize: file.size,
      headers,
      dense,
      startRow: rng.s.r + 1,
      startCol: rng.s.c,
      colCount,
      rawRowCount,
      msisdnColIndex,
      validRowIndices,
      rowCount,
    };
  }

  const sampleRows = validSampleRows.length > 0 ? validSampleRows : rawSampleRows;
  const formatReport = validateFileAgainstStandardSchema(headers, rawSampleRows, file.name);
  combinerFileIndexCache.set(id, {
    id,
    fileName: file.name,
    fileSize: file.size,
    ext,
    headers,
    delimiter: ',',
    headerEndByte: 0,
    msisdnColIndex,
    checkpoints: [],
    checkpointPhysicalRows: [],
    rowCount,
    sampleRows,
    formatReport,
    minDate,
    maxDate,
    minTimestamp,
    maxTimestamp,
  });

  self.postMessage({
    type: 'FILE_INSPECT_PROGRESS',
    id,
    status: 'done',
    progress: 100,
    rowCount,
    headers,
    formatReport,
    minDate,
    maxDate,
    minTimestamp,
    maxTimestamp,
  });
  return { headers, rowCount, formatReport, minDate, maxDate, minTimestamp, maxTimestamp };
}

interface CombinerFileInput {
  id: string;
  file: File;
}

async function getCombinerCsvMetaFast(
  id: string,
  file: File
): Promise<{ headers: string[]; delimiter: string; headerEndByte: number; msisdnColIndex: number; sampleRows: string[][] }> {
  const cached = combinerFileIndexCache.get(id);
  if (cached && cached.ext === 'csv' && cached.fileSize === file.size && cached.fileName === file.name) {
    return {
      headers: cached.headers,
      delimiter: cached.delimiter,
      headerEndByte: cached.headerEndByte,
      msisdnColIndex: cached.msisdnColIndex,
      sampleRows: cached.sampleRows,
    };
  }
  await ensurePapa();
  const headSize = Math.min(file.size, CSV_INITIAL_SAMPLE_BYTES);
  const headBuf = await file.slice(0, headSize).arrayBuffer();
  const headBytes = new Uint8Array(headBuf);
  const { bomLen, headerEndByte } = findHeaderEndAndBom(headBytes);
  const headText = new TextDecoder('utf-8').decode(headBytes.subarray(bomLen));
  const headParsed = Papa.parse<string[]>(headText, {
    header: false,
    skipEmptyLines: true,
    dynamicTyping: false,
  });
  if (headSize < file.size && headParsed.data.length > 1) {
    headParsed.data.pop();
  }
  const headers = (headParsed.data[0] ?? []).map(
    (h, i) => (h ?? '').replace(/^\uFEFF/, '').trim() || `Column ${i + 1}`
  );
  const delimiter = headParsed.meta.delimiter || ',';
  const msisdnColIndex = findMsisdnColIndex(headers);
  const sampleRows = headParsed.data.slice(1, 121);
  return { headers, delimiter, headerEndByte, msisdnColIndex, sampleRows };
}

async function buildUnifiedSchema(files: CombinerFileInput[]): Promise<{
  unifiedHeaders: string[];
  unifiedKeyMap: Map<string, number>;
  firstSamples: string[][];
}> {
  const rawCollected: string[] = [];
  const rawKeyMap = new Map<string, number>();
  let firstFileHeaders: string[] = [];
  let firstSamples: string[][] = [];

  for (let f = 0; f < files.length; f++) {
    const cached = combinerFileIndexCache.get(files[f].id);
    const hasFreshCache =
      Boolean(cached) &&
      cached!.fileSize === files[f].file.size &&
      cached!.fileName === files[f].file.name;
    const fastHead = hasFreshCache ? null : await readFileHeaderFast(files[f].file);
    const headers = hasFreshCache ? cached!.headers : fastHead!.headers;
    if (f === 0) {
      firstFileHeaders = headers;
      firstSamples = hasFreshCache ? cached!.sampleRows : fastHead!.sampleRows;
    }
    for (const h of headers) {
      const k = normKey(h) || h.toLowerCase();
      if (!rawKeyMap.has(k)) {
        rawKeyMap.set(k, rawCollected.length);
        rawCollected.push(h);
      }
    }
  }

  const unifiedHeaders = canonicalizeUnifiedHeaders(rawCollected);
  const unifiedKeyMap = new Map<string, number>();
  for (let i = 0; i < unifiedHeaders.length; i++) {
    registerUnifiedHeaderKey(unifiedKeyMap, unifiedHeaders[i], i);
  }

  let alignedFirstSamples = firstSamples;
  if (firstSamples.length > 0 && firstFileHeaders.length > 0) {
    const firstToUnified = firstFileHeaders.map(
      (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
    );
    const totalCols = unifiedHeaders.length;
    alignedFirstSamples = firstSamples.map((row) => {
      const out = new Array<string>(totalCols).fill('');
      for (let c = 0; c < firstToUnified.length; c++) {
        const t = firstToUnified[c];
        if (t >= 0) out[t] = row[c] ?? '';
      }
      return out;
    });
  }

  return { unifiedHeaders, unifiedKeyMap, firstSamples: alignedFirstSamples };
}

function buildPerFileColumnsAndContext(
  baseColumns: ColumnConfig[],
  unifiedHeaders: string[],
  fileName: string,
  fileColToUnified: number[],
  rawSamples: string[][]
): { fileColumns: ColumnConfig[]; fileTimeCtx: ReturnType<typeof buildTimeRuleContext> } {
  const totalCols = unifiedHeaders.length;
  const alignedSamples: string[][] = rawSamples.slice(0, 120).map((src) => {
    const out = new Array<string>(totalCols).fill('');
    for (let c = 0; c < fileColToUnified.length; c++) {
      const targetIdx = fileColToUnified[c];
      if (targetIdx >= 0) out[targetIdx] = src[c] ?? '';
    }
    return out;
  });
  const inferredForFile = createColumnsFromSamples(unifiedHeaders, alignedSamples, fileName);
  const fileColumns = baseColumns.map((col, idx) => {
    const inf = inferredForFile[idx];
    if (!inf) return col;
    return {
      ...col,
      dateOrderHint: inf.dateOrderHint,
      expectedMonthKey: inf.expectedMonthKey,
    };
  });
  return {
    fileColumns,
    fileTimeCtx: buildTimeRuleContext(fileColumns),
  };
}

async function scanErrorsForSingleFile(params: {
  fileId: string;
  fileOrder: number;
  file: File;
  cachedMeta?: CachedCombinerFileIndex;
  unifiedHeaders: string[];
  unifiedKeyMap: Map<string, number>;
  baseColumns: ColumnConfig[];
  applyRules: boolean;
  globalStrategy: ErrorHandlingStrategy;
  autoFix?: CombinedAutoFixOptions;
  fileOverrides?: Record<number, Record<number, string>>;
  wrapupMap?: WrapupMapping;
  maxDisplayErrors: number;
  onProgress?: (bytesProcessed: number, rowsScanned: number, errorsFound: number) => void;
}): Promise<{
  fileOrder: number;
  errorRows: CombinedErrorRow[];
  totalErrors: number;
  totalRowsScanned: number;
  columnErrorCounts: number[];
}> {
  const {
    fileId,
    fileOrder,
    file,
    cachedMeta,
    unifiedHeaders,
    unifiedKeyMap,
    baseColumns,
    globalStrategy,
    autoFix,
    fileOverrides,
    wrapupMap,
    maxDisplayErrors,
    onProgress,
  } = params;

  if (cachedMeta) {
    combinerFileIndexCache.set(fileId, cachedMeta);
  }

  const totalColCount = unifiedHeaders.length;
  const unifiedMsisdnIdx = findMsisdnColIndex(unifiedHeaders);
  const hasFileOverrides = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);
  const errorRows: CombinedErrorRow[] = [];
  const columnErrorCounts = new Array<number>(totalColCount).fill(0);
  let totalErrors = 0;
  let totalRowsScanned = 0;
  let lastEmit = performance.now();

  const inspectRow = (
    rowIndex: number,
    alignedRaw: string[],
    fileCols: ColumnConfig[],
    fileTimeCtx: TimeRuleContext | null,
    hasMsisdnCol: boolean
  ) => {
    const ov = hasFileOverrides ? fileOverrides![rowIndex] : undefined;
    const row = ov ? applyRowOverride(alignedRaw, ov) : alignedRaw;
    if (hasMsisdnCol && unifiedMsisdnIdx >= 0 && !isValidMsisdn(row[unifiedMsisdnIdx])) {
      return;
    }
    totalRowsScanned++;

    // Zero-allocation fast error detector — >99% clean rows return immediately!
    if (!checkRowHasErrorFast(row, fileCols, fileTimeCtx, autoFix, ov)) {
      return;
    }

    const ev = evaluateRow(row, fileCols, globalStrategy, fileTimeCtx, wrapupMap, autoFix, ov);
    if (!ev.hasError) return;

    totalErrors++;
    for (let c = 0; c < ev.cells.length && c < totalColCount; c++) {
      if (ev.cells[c].status === 'error') {
        columnErrorCounts[c]++;
      }
    }

    if (errorRows.length < maxDisplayErrors) {
      const errorCols: number[] = [];
      const reasons: string[] = [];
      for (let c = 0; c < ev.cells.length; c++) {
        if (ev.cells[c].status === 'error') {
          errorCols.push(c);
          if (ev.cells[c].errorReason) reasons.push(ev.cells[c].errorReason!);
        }
      }
      const mismatchType: CombinedErrorRow['mismatchType'] =
        ev.dateMismatch && ev.hourMismatch
          ? 'both'
          : ev.dateMismatch
            ? 'date'
            : ev.hourMismatch
              ? 'hour'
              : 'type';

      const snapshot = new Array<string>(totalColCount);
      for (let i = 0; i < totalColCount; i++) snapshot[i] = row[i] ?? '';

      errorRows.push({
        key: `${fileId}:${rowIndex}`,
        fileId,
        fileName: file.name,
        fileOrder,
        rowIndex,
        data: snapshot,
        mismatchType,
        dtDate: ev.dtDate,
        dateColValue: ev.colDate,
        dtHour: ev.dtHour,
        hourColValue: ev.colHour,
        errorCols,
        reasons,
      });
    }
  };

  const isCsv = file.name.toLowerCase().endsWith('.csv');
  if (isCsv) {
    const csvMeta = await getCombinerCsvMetaFast(fileId, file);
    const fileHeaders = csvMeta.headers;
    const delimiter = csvMeta.delimiter;
    const fileMsisdnCol = csvMeta.msisdnColIndex;
    const hasMsisdnCol = fileMsisdnCol >= 0;
    const fileColToUnified = fileHeaders.map(
      (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
    );
    const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
      baseColumns,
      unifiedHeaders,
      file.name,
      fileColToUnified,
      csvMeta.sampleRows
    );

    const decoder = new TextDecoder('utf-8');
    let byteOffset = csvMeta.headerEndByte;
    let leftover = '';
    let rowIndex = 0;
    const CHUNK = 16 * 1024 * 1024;
    const fileColCount = fileHeaders.length;
    const srcScratch = new Array<string>(fileColCount);
    const aligned = new Array<string>(totalColCount);

    const handleErrorRange = (text: string, lineStart: number, lineEnd: number) => {
      let trimmedEnd = lineEnd;
      if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
      if (trimmedEnd <= lineStart) return;
      splitCsvLineRangeInto(text, lineStart, trimmedEnd, delimiter, fileColCount, srcScratch);
      const curIdx = rowIndex++;
      if (hasMsisdnCol && !hasFileOverrides && !isValidMsisdn(srcScratch[fileMsisdnCol])) {
        return;
      }
      for (let k = 0; k < totalColCount; k++) aligned[k] = '';
      for (let c = 0; c < fileColToUnified.length; c++) {
        const targetIdx = fileColToUnified[c];
        if (targetIdx >= 0) aligned[targetIdx] = srcScratch[c] ?? '';
      }
      inspectRow(curIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
    };

    while (byteOffset < file.size) {
      const end = Math.min(file.size, byteOffset + CHUNK);
      const buf = await file.slice(byteOffset, end).arrayBuffer();
      const text = leftover + decoder.decode(buf, { stream: end < file.size });
      let pos = 0;
      while (pos < text.length) {
        const nl = text.indexOf('\n', pos);
        if (nl === -1) break;
        handleErrorRange(text, pos, nl);
        pos = nl + 1;
      }
      if (end < file.size) {
        leftover = text.slice(pos);
      } else {
        leftover = '';
        if (pos < text.length) handleErrorRange(text, pos, text.length);
      }
      byteOffset = end;
      if (onProgress) {
        const now = performance.now();
        if (now - lastEmit > 120) {
          onProgress(byteOffset, totalRowsScanned, totalErrors);
          lastEmit = now;
        }
      }
    }
    if (leftover) handleErrorRange(leftover, 0, leftover.length);
    onProgress?.(file.size, totalRowsScanned, totalErrors);
  } else {
    onProgress?.(Math.round(file.size * 0.2), totalRowsScanned, totalErrors);
    const ex = await ensureExcelLoadedForCombinerPreview(fileId, file);
    if (ex.colCount > 0 && ex.rawRowCount > 0) {
      const fileHeaders = ex.headers;
      const fileColToUnified = fileHeaders.map(
        (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
      );
      const hasMsisdnCol = ex.msisdnColIndex >= 0;

      const excelSamples: string[][] = [];
      const cachedIdx = combinerFileIndexCache.get(fileId);
      if (cachedIdx && cachedIdx.sampleRows.length > 0) {
        for (let i = 0; i < cachedIdx.sampleRows.length && i < 120; i++) {
          excelSamples.push(cachedIdx.sampleRows[i]);
        }
      } else {
        for (let r = 0; r < ex.rawRowCount && excelSamples.length < 120; r++) {
          const sRow = ex.dense[ex.startRow + r];
          if (!sRow) continue;
          const rowArr: string[] = new Array(ex.colCount);
          for (let c = 0; c < ex.colCount; c++) rowArr[c] = cellToRawString(sRow[ex.startCol + c]);
          excelSamples.push(rowArr);
        }
      }
      const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
        baseColumns,
        unifiedHeaders,
        file.name,
        fileColToUnified,
        excelSamples
      );

      const aligned = new Array<string>(totalColCount);
      const useFastValidList = Boolean(ex.validRowIndices && !hasFileOverrides);
      const iterTotal = useFastValidList ? ex.validRowIndices!.length : ex.rawRowCount;

      for (let i = 0; i < iterTotal; i++) {
        const physIdx = useFastValidList ? ex.validRowIndices![i] : i;
        const srcRow = ex.dense[ex.startRow + physIdx];
        if (!srcRow) continue;
        for (let k = 0; k < totalColCount; k++) aligned[k] = '';
        let nonEmpty = false;
        for (let c = 0; c < ex.colCount; c++) {
          const targetIdx = fileColToUnified[c];
          if (targetIdx >= 0) {
            const v = cellToRawString(srcRow[ex.startCol + c]);
            if (v !== '') nonEmpty = true;
            aligned[targetIdx] = v;
          }
        }
        if (nonEmpty) {
          inspectRow(physIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
        }
        if ((i & 16383) === 0 && onProgress) {
          const now = performance.now();
          if (now - lastEmit > 120) {
            const bytesDone = Math.round(
              file.size * (0.25 + 0.75 * ((i + 1) / Math.max(1, iterTotal)))
            );
            onProgress(bytesDone, totalRowsScanned, totalErrors);
            lastEmit = now;
          }
        }
      }
    }
    onProgress?.(file.size, totalRowsScanned, totalErrors);
  }

  return { fileOrder, errorRows, totalErrors, totalRowsScanned, columnErrorCounts };
}

function buildErrorColumnSummaries(
  columns: ColumnConfig[],
  columnErrorCounts: number[]
): ErrorColumnSummary[] {
  const summaries: ErrorColumnSummary[] = [];
  for (let c = 0; c < columns.length && c < columnErrorCounts.length; c++) {
    const cnt = columnErrorCounts[c] ?? 0;
    if (cnt <= 0) continue;
    const col = columns[c];
    summaries.push({
      colIndex: c,
      colName: col.name,
      targetType: col.type,
      targetFormatLabel: describeColumnTargetFormat(col),
      errorCount: cnt,
    });
  }
  summaries.sort((a, b) => b.errorCount - a.errorCount || a.colIndex - b.colIndex);
  return summaries;
}

async function fixErrorsForSingleFile(params: {
  fileId: string;
  fileOrder: number;
  file: File;
  cachedMeta?: CachedCombinerFileIndex;
  unifiedHeaders: string[];
  unifiedKeyMap: Map<string, number>;
  baseColumns: ColumnConfig[];
  applyRules: boolean;
  globalStrategy: ErrorHandlingStrategy;
  fileOverrides?: Record<number, Record<number, string>>;
  wrapupMap?: WrapupMapping;
  maxDisplayErrors: number;
  onProgress?: (bytesProcessed: number, rowsScanned: number, fixedCells: number) => void;
}): Promise<{
  fileId: string;
  fileOrder: number;
  overridesPatch: Array<[number, number, string]>;
  fixedCellsCount: number;
  fixedRowsCount: number;
  columnFixCounts: number[];
  remainingErrorRows: CombinedErrorRow[];
  remainingTotalErrors: number;
  remainingColumnErrorCounts: number[];
  totalRowsScanned: number;
}> {
  const {
    fileId,
    fileOrder,
    file,
    cachedMeta,
    unifiedHeaders,
    unifiedKeyMap,
    baseColumns,
    globalStrategy,
    fileOverrides,
    wrapupMap,
    maxDisplayErrors,
    onProgress,
  } = params;

  if (cachedMeta) {
    combinerFileIndexCache.set(fileId, cachedMeta);
  }

  const totalColCount = unifiedHeaders.length;
  const unifiedMsisdnIdx = findMsisdnColIndex(unifiedHeaders);
  const hasFileOverrides = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);
  const overridesPatch: Array<[number, number, string]> = [];
  const columnFixCounts = new Array<number>(totalColCount).fill(0);
  const remainingColumnErrorCounts = new Array<number>(totalColCount).fill(0);
  const remainingErrorRows: CombinedErrorRow[] = [];
  let fixedCellsCount = 0;
  let fixedRowsCount = 0;
  let remainingTotalErrors = 0;
  let totalRowsScanned = 0;
  let lastEmit = performance.now();

  const processRow = (
    rowIndex: number,
    alignedRaw: string[],
    fileCols: ColumnConfig[],
    fileTimeCtx: TimeRuleContext | null,
    hasMsisdnCol: boolean
  ) => {
    const existingOv = hasFileOverrides ? fileOverrides![rowIndex] : undefined;
    const row = existingOv ? applyRowOverride(alignedRaw, existingOv) : alignedRaw;
    if (hasMsisdnCol && unifiedMsisdnIdx >= 0 && !isValidMsisdn(row[unifiedMsisdnIdx])) {
      return;
    }
    totalRowsScanned++;

    if (!checkRowHasErrorFast(row, fileCols, fileTimeCtx, undefined, existingOv)) {
      return;
    }

    const fixes = computeRowErrorFixes(row, fileCols, globalStrategy, fileTimeCtx, existingOv);
    let nextOv = existingOv;
    if (fixes.length > 0) {
      const patchedRow = row === alignedRaw ? alignedRaw.slice() : row;
      nextOv = existingOv ? { ...existingOv } : {};
      let appliedInRow = 0;
      for (let i = 0; i < fixes.length; i++) {
        const fx = fixes[i];
        if ((patchedRow[fx.colIndex] ?? '') !== fx.value) {
          patchedRow[fx.colIndex] = fx.value;
          nextOv[fx.colIndex] = fx.value;
          overridesPatch.push([rowIndex, fx.colIndex, fx.value]);
          if (fx.colIndex >= 0 && fx.colIndex < totalColCount) {
            columnFixCounts[fx.colIndex]++;
          }
          fixedCellsCount++;
          appliedInRow++;
        }
      }
      if (appliedInRow > 0) fixedRowsCount++;

      // Re-verify remaining errors directly on the mutated row
      if (!checkRowHasErrorFast(patchedRow, fileCols, fileTimeCtx, undefined, nextOv)) {
        return;
      }
      const ev = evaluateRow(patchedRow, fileCols, globalStrategy, fileTimeCtx, wrapupMap, undefined, nextOv);
      if (!ev.hasError) return;

      remainingTotalErrors++;
      for (let c = 0; c < ev.cells.length && c < totalColCount; c++) {
        if (ev.cells[c].status === 'error') remainingColumnErrorCounts[c]++;
      }
      if (remainingErrorRows.length < maxDisplayErrors) {
        const errorCols: number[] = [];
        const reasons: string[] = [];
        for (let c = 0; c < ev.cells.length; c++) {
          if (ev.cells[c].status === 'error') {
            errorCols.push(c);
            if (ev.cells[c].errorReason) reasons.push(ev.cells[c].errorReason!);
          }
        }
        const mismatchType: CombinedErrorRow['mismatchType'] =
          ev.dateMismatch && ev.hourMismatch
            ? 'both'
            : ev.dateMismatch
              ? 'date'
              : ev.hourMismatch
                ? 'hour'
                : 'type';
        const snapshot = new Array<string>(totalColCount);
        for (let i = 0; i < totalColCount; i++) snapshot[i] = patchedRow[i] ?? '';
        remainingErrorRows.push({
          key: `${fileId}:${rowIndex}`,
          fileId,
          fileName: file.name,
          fileOrder,
          rowIndex,
          data: snapshot,
          mismatchType,
          dtDate: ev.dtDate,
          dateColValue: ev.colDate,
          dtHour: ev.dtHour,
          hourColValue: ev.colHour,
          errorCols,
          reasons,
        });
      }
      return;
    }

    // Edge case: row flagged by fast check but no automatic mutation produced
    const ev = evaluateRow(row, fileCols, globalStrategy, fileTimeCtx, wrapupMap, undefined, existingOv);
    if (!ev.hasError) return;
    remainingTotalErrors++;
    for (let c = 0; c < ev.cells.length && c < totalColCount; c++) {
      if (ev.cells[c].status === 'error') remainingColumnErrorCounts[c]++;
    }
    if (remainingErrorRows.length < maxDisplayErrors) {
      const errorCols: number[] = [];
      const reasons: string[] = [];
      for (let c = 0; c < ev.cells.length; c++) {
        if (ev.cells[c].status === 'error') {
          errorCols.push(c);
          if (ev.cells[c].errorReason) reasons.push(ev.cells[c].errorReason!);
        }
      }
      const mismatchType: CombinedErrorRow['mismatchType'] =
        ev.dateMismatch && ev.hourMismatch
          ? 'both'
          : ev.dateMismatch
            ? 'date'
            : ev.hourMismatch
              ? 'hour'
              : 'type';
      const snapshot = new Array<string>(totalColCount);
      for (let i = 0; i < totalColCount; i++) snapshot[i] = row[i] ?? '';
      remainingErrorRows.push({
        key: `${fileId}:${rowIndex}`,
        fileId,
        fileName: file.name,
        fileOrder,
        rowIndex,
        data: snapshot,
        mismatchType,
        dtDate: ev.dtDate,
        dateColValue: ev.colDate,
        dtHour: ev.dtHour,
        hourColValue: ev.colHour,
        errorCols,
        reasons,
      });
    }
  };

  const isCsv = file.name.toLowerCase().endsWith('.csv');
  if (isCsv) {
    const csvMeta = await getCombinerCsvMetaFast(fileId, file);
    const fileHeaders = csvMeta.headers;
    const delimiter = csvMeta.delimiter;
    const fileMsisdnCol = csvMeta.msisdnColIndex;
    const hasMsisdnCol = fileMsisdnCol >= 0;
    const fileColToUnified = fileHeaders.map(
      (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
    );
    const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
      baseColumns,
      unifiedHeaders,
      file.name,
      fileColToUnified,
      csvMeta.sampleRows
    );

    const decoder = new TextDecoder('utf-8');
    let byteOffset = csvMeta.headerEndByte;
    let leftover = '';
    let rowIndex = 0;
    const CHUNK = 16 * 1024 * 1024;
    const fileColCount = fileHeaders.length;
    const srcScratch = new Array<string>(fileColCount);
    const aligned = new Array<string>(totalColCount);

    const handleRange = (text: string, lineStart: number, lineEnd: number) => {
      let trimmedEnd = lineEnd;
      if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
      if (trimmedEnd <= lineStart) return;
      splitCsvLineRangeInto(text, lineStart, trimmedEnd, delimiter, fileColCount, srcScratch);
      const curIdx = rowIndex++;
      if (hasMsisdnCol && !hasFileOverrides && !isValidMsisdn(srcScratch[fileMsisdnCol])) {
        return;
      }
      for (let k = 0; k < totalColCount; k++) aligned[k] = '';
      for (let c = 0; c < fileColToUnified.length; c++) {
        const targetIdx = fileColToUnified[c];
        if (targetIdx >= 0) aligned[targetIdx] = srcScratch[c] ?? '';
      }
      processRow(curIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
    };

    while (byteOffset < file.size) {
      const end = Math.min(file.size, byteOffset + CHUNK);
      const buf = await file.slice(byteOffset, end).arrayBuffer();
      const text = leftover + decoder.decode(buf, { stream: end < file.size });
      let pos = 0;
      while (pos < text.length) {
        const nl = text.indexOf('\n', pos);
        if (nl === -1) break;
        handleRange(text, pos, nl);
        pos = nl + 1;
      }
      if (end < file.size) {
        leftover = text.slice(pos);
      } else {
        leftover = '';
        if (pos < text.length) handleRange(text, pos, text.length);
      }
      byteOffset = end;
      if (onProgress) {
        const now = performance.now();
        if (now - lastEmit > 120) {
          onProgress(byteOffset, totalRowsScanned, fixedCellsCount);
          lastEmit = now;
        }
      }
    }
    if (leftover) handleRange(leftover, 0, leftover.length);
    onProgress?.(file.size, totalRowsScanned, fixedCellsCount);
  } else {
    onProgress?.(Math.round(file.size * 0.2), totalRowsScanned, fixedCellsCount);
    const ex = await ensureExcelLoadedForCombinerPreview(fileId, file);
    if (ex.colCount > 0 && ex.rawRowCount > 0) {
      const fileHeaders = ex.headers;
      const fileColToUnified = fileHeaders.map(
        (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
      );
      const hasMsisdnCol = ex.msisdnColIndex >= 0;

      const excelSamples: string[][] = [];
      const cachedIdx = combinerFileIndexCache.get(fileId);
      if (cachedIdx && cachedIdx.sampleRows.length > 0) {
        for (let i = 0; i < cachedIdx.sampleRows.length && i < 120; i++) {
          excelSamples.push(cachedIdx.sampleRows[i]);
        }
      } else {
        for (let r = 0; r < ex.rawRowCount && excelSamples.length < 120; r++) {
          const sRow = ex.dense[ex.startRow + r];
          if (!sRow) continue;
          const rowArr: string[] = new Array(ex.colCount);
          for (let c = 0; c < ex.colCount; c++) rowArr[c] = cellToRawString(sRow[ex.startCol + c]);
          excelSamples.push(rowArr);
        }
      }
      const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
        baseColumns,
        unifiedHeaders,
        file.name,
        fileColToUnified,
        excelSamples
      );

      const aligned = new Array<string>(totalColCount);
      const useFastValidList = Boolean(ex.validRowIndices && !hasFileOverrides);
      const iterTotal = useFastValidList ? ex.validRowIndices!.length : ex.rawRowCount;

      for (let i = 0; i < iterTotal; i++) {
        const physIdx = useFastValidList ? ex.validRowIndices![i] : i;
        const srcRow = ex.dense[ex.startRow + physIdx];
        if (!srcRow) continue;
        for (let k = 0; k < totalColCount; k++) aligned[k] = '';
        let nonEmpty = false;
        for (let c = 0; c < ex.colCount; c++) {
          const targetIdx = fileColToUnified[c];
          if (targetIdx >= 0) {
            const v = cellToRawString(srcRow[ex.startCol + c]);
            if (v !== '') nonEmpty = true;
            aligned[targetIdx] = v;
          }
        }
        if (nonEmpty) {
          processRow(physIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
        }
        if ((i & 16383) === 0 && onProgress) {
          const now = performance.now();
          if (now - lastEmit > 120) {
            const bytesDone = Math.round(
              file.size * (0.25 + 0.75 * ((i + 1) / Math.max(1, iterTotal)))
            );
            onProgress(bytesDone, totalRowsScanned, fixedCellsCount);
            lastEmit = now;
          }
        }
      }
    }
    onProgress?.(file.size, totalRowsScanned, fixedCellsCount);
  }

  return {
    fileId,
    fileOrder,
    overridesPatch,
    fixedCellsCount,
    fixedRowsCount,
    columnFixCounts,
    remainingErrorRows,
    remainingTotalErrors,
    remainingColumnErrorCounts,
    totalRowsScanned,
  };
}

function extractFileOverrides(
  overrides: RowOverrideMap | undefined,
  fileId: string
): Record<number, Record<number, string>> | undefined {
  if (!overrides) return undefined;
  const prefix = `${fileId}:`;
  let out: Record<number, Record<number, string>> | undefined;
  for (const key in overrides) {
    if (key.startsWith(prefix)) {
      const idx = Number(key.slice(prefix.length));
      if (Number.isInteger(idx)) {
        if (!out) out = {};
        out[idx] = overrides[key];
      }
    }
  }
  return out;
}

function extractRowTimestampMs(
  cells: string[],
  dtColIdx: number,
  dateColIdx: number,
  timeCtx: TimeRuleContext | null
): number {
  const dtOrder = timeCtx?.dtDateOrderHint ?? 'DMY';
  const dateOrder = timeCtx?.dateDateOrderHint ?? dtOrder;
  const expMonth = timeCtx?.expectedMonthKey ?? null;
  let ts = dtColIdx >= 0 ? parseDateTimeTimestampMs(cells[dtColIdx], dtOrder, expMonth) : NaN;
  if (!Number.isFinite(ts) && dateColIdx >= 0) {
    ts = parseDateTimeTimestampMs(cells[dateColIdx], dateOrder, expMonth);
  }
  return ts;
}

function hashCellArray64(cells: string[]): [number, number] {
  let h1 = 0x811c9dc5;
  let h2 = 0x9e3779b1;
  for (let c = 0; c < cells.length; c++) {
    const s = cells[c] ?? '';
    for (let i = 0; i < s.length; i++) {
      const ch = s.charCodeAt(i);
      h1 ^= ch;
      h1 = Math.imul(h1, 0x01000193);
      h2 ^= ch + ((h2 << 6) >>> 0) + (h2 >>> 2);
      h2 = Math.imul(h2, 0x85ebca6b);
    }
    h1 ^= 0x1f;
    h1 = Math.imul(h1, 0x01000193);
    h2 ^= 0x1f + c;
    h2 = Math.imul(h2, 0x85ebca6b);
  }
  return [h1 >>> 0, h2 >>> 0];
}

async function scanCombinedErrors(
  files: CombinerFileInput[],
  applyRules: boolean,
  globalStrategy: ErrorHandlingStrategy,
  overrides?: RowOverrideMap,
  wrapupMap?: WrapupMapping,
  customColumns?: ColumnConfig[],
  autoFix?: CombinedAutoFixOptions
) {
  if (!files || files.length === 0) {
    self.postMessage({
      type: 'COMBINED_ERRORS_READY',
      headers: [],
      columns: [],
      errorRows: [],
      totalErrors: 0,
      totalRowsScanned: 0,
      capped: false,
      fileErrorSummaries: [],
      columnErrorSummaries: [],
    });
    return;
  }

  const { unifiedHeaders, unifiedKeyMap, firstSamples } = await buildUnifiedSchema(files);
  const columns: ColumnConfig[] = buildMergedUnifiedColumns(
    unifiedHeaders,
    firstSamples,
    files[0]?.file.name,
    applyRules,
    customColumns
  );

  const errorRows: CombinedErrorRow[] = [];
  const seenErrorKeys = new Set<string>();
  const fileErrorSummaries: ErrorFileSummary[] = [];
  const totalColCounts = new Array<number>(unifiedHeaders.length).fill(0);
  let totalErrors = 0;
  let totalRowsScanned = 0;
  let capped = false;
  const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
  let completedBytes = 0;

  for (let f = 0; f < files.length; f++) {
    const { id: fileId, file } = files[f];
    const remainingSlots = Math.max(0, MAX_DISPLAY_ERRORS - errorRows.length);
    let res: Awaited<ReturnType<typeof scanErrorsForSingleFile>>;
    try {
      res = await scanErrorsForSingleFile({
        fileId,
        fileOrder: f + 1,
        file,
        unifiedHeaders,
        unifiedKeyMap,
        baseColumns: columns,
        applyRules,
        globalStrategy,
        autoFix,
        fileOverrides: extractFileOverrides(overrides, fileId),
        wrapupMap,
        maxDisplayErrors: remainingSlots,
        onProgress: (bytesDone, rowsInFile, errInFile) => {
          const pct = Math.min(99.99, Math.round(((completedBytes + bytesDone) / totalBytes) * 10000) / 100);
          self.postMessage({
            type: 'COMBINED_ERRORS_PROGRESS',
            phase: `Validating (${f + 1}/${files.length}): ${file.name}`,
            rowsScanned: totalRowsScanned + rowsInFile,
            errorsFound: totalErrors + errInFile,
            percent: pct,
            filesDone: f,
            totalFiles: files.length,
          });
        },
      });
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to scan errors';
      throw new Error(`[${file.name}] ${msg}`);
    }
    completedBytes += file.size;
    totalRowsScanned += res.totalRowsScanned;
    totalErrors += res.totalErrors;
    for (let c = 0; c < totalColCounts.length && c < res.columnErrorCounts.length; c++) {
      totalColCounts[c] += res.columnErrorCounts[c];
    }
    fileErrorSummaries.push({
      fileId,
      fileName: file.name,
      fileOrder: f + 1,
      errorCount: res.totalErrors,
      rowsScanned: res.totalRowsScanned,
    });
    for (let i = 0; i < res.errorRows.length; i++) {
      const er = res.errorRows[i];
      if (seenErrorKeys.has(er.key)) continue;
      seenErrorKeys.add(er.key);
      if (errorRows.length < MAX_DISPLAY_ERRORS) errorRows.push(er);
      else capped = true;
    }
    if (totalErrors > errorRows.length) capped = true;
  }

  const columnErrorSummaries = buildErrorColumnSummaries(columns, totalColCounts);

  self.postMessage({
    type: 'COMBINED_ERRORS_READY',
    headers: unifiedHeaders,
    columns,
    errorRows,
    totalErrors,
    totalRowsScanned,
    capped,
    fileErrorSummaries,
    columnErrorSummaries,
  });
}

async function fixCombinedErrors(
  files: CombinerFileInput[],
  applyRules: boolean,
  globalStrategy: ErrorHandlingStrategy,
  overrides?: RowOverrideMap,
  wrapupMap?: WrapupMapping,
  customColumns?: ColumnConfig[]
) {
  if (!files || files.length === 0) {
    self.postMessage({
      type: 'COMBINED_FIX_DONE',
      headers: [],
      columns: [],
      overridesByFile: [],
      errorRows: [],
      totalErrors: 0,
      totalRowsScanned: 0,
      capped: false,
      fileErrorSummaries: [],
      columnErrorSummaries: [],
      summary: {
        fixedCellsCount: 0,
        fixedRowsCount: 0,
        columnFixCounts: [],
        remainingErrors: 0,
      } satisfies FixAllSummary,
    });
    return;
  }

  const { unifiedHeaders, unifiedKeyMap, firstSamples } = await buildUnifiedSchema(files);
  const columns: ColumnConfig[] = buildMergedUnifiedColumns(
    unifiedHeaders,
    firstSamples,
    files[0]?.file.name,
    applyRules,
    customColumns
  );

  const overridesByFile: Array<{ fileId: string; patches: Array<[number, number, string]> }> = [];
  const remainingErrorRows: CombinedErrorRow[] = [];
  const seenKeys = new Set<string>();
  const fileErrorSummaries: ErrorFileSummary[] = [];
  const totalFixedColCounts = new Array<number>(unifiedHeaders.length).fill(0);
  const totalRemainingColCounts = new Array<number>(unifiedHeaders.length).fill(0);
  let fixedCellsCount = 0;
  let fixedRowsCount = 0;
  let totalErrors = 0;
  let totalRowsScanned = 0;
  let capped = false;
  const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
  let completedBytes = 0;

  for (let f = 0; f < files.length; f++) {
    const { id: fileId, file } = files[f];
    const remainingSlots = Math.max(0, MAX_DISPLAY_ERRORS - remainingErrorRows.length);
    const res = await fixErrorsForSingleFile({
      fileId,
      fileOrder: f + 1,
      file,
      unifiedHeaders,
      unifiedKeyMap,
      baseColumns: columns,
      applyRules,
      globalStrategy,
      fileOverrides: extractFileOverrides(overrides, fileId),
      wrapupMap,
      maxDisplayErrors: remainingSlots,
      onProgress: (bytesDone, rowsInFile, fixedInFile) => {
        const pct = Math.min(99.99, Math.round(((completedBytes + bytesDone) / totalBytes) * 10000) / 100);
        self.postMessage({
          type: 'COMBINED_FIX_PROGRESS',
          phase: `Fixing (${f + 1}/${files.length}): ${file.name}`,
          rowsScanned: totalRowsScanned + rowsInFile,
          fixedCells: fixedCellsCount + fixedInFile,
          percent: pct,
          filesDone: f,
          totalFiles: files.length,
        });
      },
    });
    completedBytes += file.size;
    totalRowsScanned += res.totalRowsScanned;
    fixedCellsCount += res.fixedCellsCount;
    fixedRowsCount += res.fixedRowsCount;
    totalErrors += res.remainingTotalErrors;
    if (res.overridesPatch.length > 0) {
      overridesByFile.push({ fileId, patches: res.overridesPatch });
    }
    for (let c = 0; c < columns.length && c < res.columnFixCounts.length; c++) {
      totalFixedColCounts[c] += res.columnFixCounts[c];
      totalRemainingColCounts[c] += res.remainingColumnErrorCounts[c];
    }
    fileErrorSummaries.push({
      fileId,
      fileName: file.name,
      fileOrder: f + 1,
      errorCount: res.remainingTotalErrors,
      rowsScanned: res.totalRowsScanned,
    });
    for (let i = 0; i < res.remainingErrorRows.length; i++) {
      const er = res.remainingErrorRows[i];
      if (seenKeys.has(er.key)) continue;
      seenKeys.add(er.key);
      if (remainingErrorRows.length < MAX_DISPLAY_ERRORS) remainingErrorRows.push(er);
      else capped = true;
    }
    if (totalErrors > remainingErrorRows.length) capped = true;
  }

  combinedPreviewPlanCache = null;
  customerMappingCache = null;
  allOutputPrecomputedCache = null;
  streamingCustomerBuckets = null;

  const columnErrorSummaries = buildErrorColumnSummaries(columns, totalRemainingColCounts);
  const columnFixCounts: FixAllSummary['columnFixCounts'] = [];
  for (let c = 0; c < columns.length; c++) {
    if (totalFixedColCounts[c] > 0) {
      columnFixCounts.push({
        colIndex: c,
        colName: columns[c].name,
        targetFormatLabel: describeColumnTargetFormat(columns[c]),
        fixedCount: totalFixedColCounts[c],
      });
    }
  }
  columnFixCounts.sort((a, b) => b.fixedCount - a.fixedCount);

  self.postMessage({
    type: 'COMBINED_FIX_DONE',
    headers: unifiedHeaders,
    columns,
    overridesByFile,
    errorRows: remainingErrorRows,
    totalErrors,
    totalRowsScanned,
    capped,
    fileErrorSummaries,
    columnErrorSummaries,
    summary: {
      fixedCellsCount,
      fixedRowsCount,
      columnFixCounts,
      remainingErrors: totalErrors,
    } satisfies FixAllSummary,
  });
}

/**
 * Streams multiple files ONE AT A TIME strictly in custom top-to-bottom order
 * into a single combined CSV (direct-to-disk FileSystemWritableFileStream for 20M–30M rows,
 * or 1-byte Uint8Array Blob fallback) or multi-sheet XLSX (auto-split every 1,000,000 rows).
 */
function computeRawZipColumnIndices(
  headers: string[],
  excludeSourceFile: boolean,
  startAtUniversalDate: boolean
): number[] {
  let startIdx = 0;
  if (startAtUniversalDate) {
    const found = headers.findIndex((h) => {
      const k = normKey(h);
      return (
        k === 'universaldatetime' ||
        k === 'universaldate' ||
        k.startsWith('universaldate')
      );
    });
    if (found >= 0) startIdx = found;
  }
  const indices: number[] = [];
  for (let i = startIdx; i < headers.length; i++) {
    if (excludeSourceFile && normKey(headers[i]) === 'sourcefile') continue;
    indices.push(i);
  }
  if (indices.length > 0) return indices;
  return headers
    .map((h, i) => ({ h, i }))
    .filter(({ h }) => !excludeSourceFile || normKey(h) !== 'sourcefile')
    .map(({ i }) => i);
}

interface RawZipExportConfig {
  excludeSourceFile: boolean;
  startAtUniversalDate: boolean;
  innerFileName: string;
  zipFileName: string;
  emitAllExportKey: AllExportFileKey;
}

type RawZipCellFormatter = (raw: string) => string;

function pad2Zip(n: number): string {
  return n < 10 ? `0${n}` : `${n}`;
}

function formatRawZipDuration(raw: string): string {
  const s = (raw ?? '').trim();
  if (!s) return '';
  const low = s.toLowerCase();
  if (low === 'null' || low === 'nan' || low === 'n/a' || low === 'none' || low === '-') return '';
  // Already HH:MM:SS or H:MM:SS or MM:SS
  const colonParts = s.split(':');
  if (colonParts.length === 3) {
    const h = Number(colonParts[0]);
    const m = Number(colonParts[1]);
    const sec = Number(colonParts[2]);
    if (Number.isFinite(h) && Number.isFinite(m) && Number.isFinite(sec) && h >= 0 && m >= 0 && sec >= 0) {
      const total = Math.round(h * 3600 + m * 60 + sec);
      const fh = Math.floor(total / 3600);
      const fm = Math.floor((total % 3600) / 60);
      const fs = total % 60;
      return `${pad2Zip(fh)}:${pad2Zip(fm)}:${pad2Zip(fs)}`;
    }
    return s;
  }
  if (colonParts.length === 2) {
    const m = Number(colonParts[0]);
    const sec = Number(colonParts[1]);
    if (Number.isFinite(m) && Number.isFinite(sec) && m >= 0 && sec >= 0) {
      const total = Math.round(m * 60 + sec);
      const fh = Math.floor(total / 3600);
      const fm = Math.floor((total % 3600) / 60);
      const fs = total % 60;
      return `${pad2Zip(fh)}:${pad2Zip(fm)}:${pad2Zip(fs)}`;
    }
    return s;
  }
  // Numeric seconds or Excel day fraction (0 < n < 1 with decimal point)
  const cleaned = s.replace(/,/g, '');
  const n = Number(cleaned);
  if (Number.isFinite(n) && n >= 0) {
    const total = n > 0 && n < 1 && cleaned.includes('.') ? Math.round(n * 86_400) : Math.round(n);
    const fh = Math.floor(total / 3600);
    const fm = Math.floor((total % 3600) / 60);
    const fs = total % 60;
    return `${pad2Zip(fh)}:${pad2Zip(fm)}:${pad2Zip(fs)}`;
  }
  return s;
}

function formatRawZipInteger(raw: string): string {
  const s = (raw ?? '').trim();
  if (!s) return '';
  const cleaned = s.replace(/,/g, '');
  const n = Number(cleaned);
  if (Number.isFinite(n)) return String(Math.trunc(n));
  return s;
}

function formatRawZipNumeric(raw: string): string {
  const s = (raw ?? '').trim();
  if (!s) return '';
  const cleaned = s.replace(/,/g, '');
  const n = Number(cleaned);
  if (Number.isFinite(n)) return Number.isInteger(n) ? String(n) : String(n);
  return s;
}

function formatRawZipMsisdn(raw: string): string {
  const s = (raw ?? '').trim();
  if (!s) return '';
  if (/e/i.test(s)) {
    const n = Number(s);
    if (Number.isFinite(n) && n >= 0) return Math.round(n).toFixed(0);
  }
  const stripped = s.replace(/\.0+$/, '').replace(/[^\d]/g, '');
  return stripped || s;
}

function formatRawZipDateTime(raw: string): string {
  const s = (raw ?? '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}$/.test(s)) return s;
  const parsed = parseDateTimeTimestampMs(s);
  if (Number.isFinite(parsed)) {
    return formatTimestampUtc(parsed);
  }
  return s;
}

function formatRawZipDate(raw: string): string {
  const s = (raw ?? '').trim();
  if (!s) return '';
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return `${m[1]}-${pad2Zip(Number(m[2]))}-${pad2Zip(Number(m[3]))}`;
  const parsed = parseDateTimeTimestampMs(s);
  if (Number.isFinite(parsed)) {
    return formatTimestampUtc(parsed).slice(0, 10);
  }
  return s;
}

const formatRawZipString: RawZipCellFormatter = (raw: string) => (raw ?? '').trim();

function buildRawZipColumnFormatters(headers: string[]): RawZipCellFormatter[] {
  return headers.map((h) => {
    const k = normKey(h);
    if (k === 'universaldatetime') return formatRawZipDateTime;
    if (k === 'hour') return formatRawZipInteger;
    if (k === 'date' || k === 'dateglobal' || k === 'globaldate') return formatRawZipDate;
    if (k === 'msisdn') return formatRawZipMsisdn;
    if (k === 'agentid') return formatRawZipInteger;
    if (k === 'talktimeinseconds' || k === 'talktimeseconds') return formatRawZipNumeric;
    if (k === 'talktimesec' || k === 'talktimeinsec' || k === 'talktime') return formatRawZipDuration;
    // String columns: status, campaignid, agentname, wrapupdescription, talktimemapping, timeperiod, leadstatus, final
    return formatRawZipString;
  });
}

/**
 * Quote-aware CSV line finder so embedded newlines inside quoted fields
 * are never split into broken rows or silently dropped across chunk boundaries.
 */
function findNextCsvLineEnd(text: string, start: number): number {
  const len = text.length;
  let inQuotes = false;
  for (let i = start; i < len; i++) {
    const ch = text.charCodeAt(i);
    if (ch === 34 /* " */) {
      inQuotes = !inQuotes;
    } else if (ch === 10 /* \n */ && !inQuotes) {
      return i;
    }
  }
  return -1;
}

async function combineMultipleFiles(
  files: CombinerFileInput[],
  format: ExportFormat,
  fileName: string,
  includeBom: boolean,
  applyRules: boolean,
  globalStrategy: ErrorHandlingStrategy,
  overrides?: RowOverrideMap,
  fileHandle?: FileSystemFileHandle,
  wrapupMap?: WrapupMapping,
  customColumns?: ColumnConfig[],
  autoFix?: CombinedAutoFixOptions,
  rawZipConfig?: RawZipExportConfig
) {
  if (!files || files.length === 0) {
    throw new Error('Please add at least one file to combine.');
  }

  const finalName = fileName.toLowerCase().endsWith(`.${format}`)
    ? fileName
    : `${fileName}.${format}`;

  self.postMessage({
    type: 'COMBINE_PROGRESS',
    phase: 'Aligning column headers…',
    rowsCombined: 0,
    fileIndex: 0,
    totalFiles: files.length,
    percent: 4,
  });

  const { unifiedHeaders, unifiedKeyMap, firstSamples } = await buildUnifiedSchema(files);

  if (unifiedHeaders.length === 0) {
    throw new Error('No columns found in the selected files.');
  }

  const columns: ColumnConfig[] = buildMergedUnifiedColumns(
    unifiedHeaders,
    firstSamples,
    files[0]?.file.name,
    applyRules,
    customColumns
  );

  const totalColCount = unifiedHeaders.length;
  const unifiedMsisdnIdx = findMsisdnColIndex(unifiedHeaders);
  const mappingCols = findCombinerMappingCols(unifiedHeaders);
  const { dtColIndex, dateColIndex } = findCombinerDateTimeCols(unifiedHeaders);
  const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);
  const outDisplay = new Array<string>(totalColCount);
  let lastEmit = performance.now();

  const encoder = new TextEncoder();
  const decoder = new TextDecoder('utf-8');
  let writable: FileSystemWritableFileStream | null = null;
  const csvParts: BlobPart[] = [];
  const pendingWriteChunks: ArrayBuffer[] = [];
  let csvBuf: string[] = [];

  let xlsxWriter: FastXlsxWriter | null = null;
  let xlsxTextStyleIdx = 1;
  let sheetIdx = 0;
  const colWidths = columns.map((c) => estimateHeaderColWidth(c.name));
  const headerNames = columns.map((c) => c.name);
  const styleIdxCache = new WeakMap<PreparedExcelColumnMeta[], number[]>();
  const getPreparedStyleIdxs = (prepared: PreparedExcelColumnMeta[]): number[] => {
    let cached = styleIdxCache.get(prepared);
    if (!cached && xlsxWriter) {
      cached = prepared.map((p) => xlsxWriter!.registerStyle(p.excelNumFmt));
      styleIdxCache.set(prepared, cached);
    }
    return cached ?? [];
  };

  const rawZipKeepIndices = rawZipConfig
    ? computeRawZipColumnIndices(
        columns.map((c) => c.name),
        rawZipConfig.excludeSourceFile,
        rawZipConfig.startAtUniversalDate
      )
    : null;
  const rawZipFormatters =
    rawZipConfig && rawZipKeepIndices
      ? buildRawZipColumnFormatters(rawZipKeepIndices.map((ci) => columns[ci].name))
      : null;
  const zipCsvChunks: Uint8Array[] = [];

  if (format === 'csv') {
    if (rawZipConfig && rawZipKeepIndices) {
      const headerStr =
        rawZipKeepIndices.map((ci) => escapeCsvCell(columns[ci].name)).join(',') + '\r\n';
      if (includeBom) zipCsvChunks.push(new Uint8Array([0xef, 0xbb, 0xbf]));
      zipCsvChunks.push(encoder.encode(headerStr));
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PROGRESS',
        key: rawZipConfig.emitAllExportKey,
        phase: 'Reading & bucketing combined raw data…',
        percent: 8,
        rowsDone: 0,
      });
    } else {
      if (fileHandle) {
        writable = await fileHandle.createWritable();
      }
      const headerStr = columns.map((c) => escapeCsvCell(c.name)).join(',') + '\r\n';
      if (writable) {
        if (includeBom) await writable.write(new Uint8Array([0xef, 0xbb, 0xbf]));
        await writable.write(encoder.encode(headerStr));
      } else {
        if (includeBom) csvParts.push('\uFEFF');
        csvParts.push(headerStr);
      }
    }
  } else {
    xlsxWriter = new FastXlsxWriter();
    xlsxTextStyleIdx = xlsxWriter.registerStyle('@');
    sheetIdx = 1;
    xlsxWriter.beginSheet('Sheet1', headerNames, colWidths);
  }

  // Per-file rule context stored for Phase 2 formatting/dedup
  interface PerFileCombineMeta {
    fileColumns: ColumnConfig[];
    fileTimeCtx: TimeRuleContext | null;
    preparedExcelCols: PreparedExcelColumnMeta[] | null;
  }
  const perFileMetas: PerFileCombineMeta[] = new Array(files.length);

  // Phase 1: 3-day Blob bucket scatter (moves records off V8 heap)
  interface BucketBufState {
    buf: Uint8Array;
    view: DataView;
    off: number;
  }
  const BUCKET_BUF_CAP = 256 * 1024;
  const bucketActive = new Map<number, BucketBufState>();
  const bucketBlobs = new Map<number, Blob[]>();
  let totalInputValidRows = 0;
  let minTs = Infinity;
  let maxTs = -Infinity;

  const flushBucketState = (key: number, st: BucketBufState) => {
    if (st.off === 0) return;
    let arr = bucketBlobs.get(key);
    if (!arr) {
      arr = [];
      bucketBlobs.set(key, arr);
    }
    arr.push(new Blob([st.buf.slice(0, st.off)]));
    st.off = 0;
  };

  const pushBucketRecord = (
    tsMs: number,
    fileIdx: number,
    rowSeq: number,
    aligned: string[]
  ) => {
    if (Number.isFinite(tsMs)) {
      if (tsMs < minTs) minTs = tsMs;
      if (tsMs > maxTs) maxTs = tsMs;
    }
    const payload = encoder.encode(JSON.stringify(aligned));
    const recLen = 18 + payload.byteLength;
    const bKey = getChronoBucketKey(tsMs);

    let st = bucketActive.get(bKey);
    if (!st) {
      const cap = Math.max(BUCKET_BUF_CAP, recLen);
      const buf = new Uint8Array(cap);
      st = { buf, view: new DataView(buf.buffer), off: 0 };
      bucketActive.set(bKey, st);
    } else if (st.off + recLen > st.buf.byteLength) {
      flushBucketState(bKey, st);
      if (recLen > st.buf.byteLength) {
        const buf = new Uint8Array(recLen);
        st.buf = buf;
        st.view = new DataView(buf.buffer);
      }
    }

    st.view.setFloat64(st.off, tsMs, true);
    st.view.setUint16(st.off + 8, fileIdx, true);
    st.view.setUint32(st.off + 10, rowSeq >>> 0, true);
    st.view.setUint32(st.off + 14, payload.byteLength >>> 0, true);
    st.buf.set(payload, st.off + 18);
    st.off += recLen;
  };

  const stageAlignedRow = (
    fileIdx: number,
    fileId: string,
    rowIndex: number,
    alignedRaw: string[],
    fileCols: ColumnConfig[],
    fileTimeCtx: TimeRuleContext | null,
    hasMsisdnCol: boolean
  ) => {
    const ov = hasOverrides ? overrides![`${fileId}:${rowIndex}`] : undefined;
    const aligned = ov ? applyRowOverride(alignedRaw, ov) : alignedRaw;
    if (hasMsisdnCol && unifiedMsisdnIdx >= 0 && !isValidMsisdn(aligned[unifiedMsisdnIdx])) {
      return;
    }
    let tsMs = NaN;
    if (applyRules) {
      evaluateRowToDisplayArray(
        aligned,
        fileCols,
        globalStrategy,
        fileTimeCtx,
        outDisplay,
        wrapupMap,
        autoFix,
        ov
      );
      tsMs = extractRowTimestampMs(outDisplay, dtColIndex, dateColIndex, fileTimeCtx);
      if (!Number.isFinite(tsMs)) {
        tsMs = extractRowTimestampMs(aligned, dtColIndex, dateColIndex, fileTimeCtx);
      }
    } else {
      tsMs = extractRowTimestampMs(aligned, dtColIndex, dateColIndex, fileTimeCtx);
    }
    pushBucketRecord(tsMs, fileIdx, rowIndex, aligned);
    totalInputValidRows++;
  };

  const totalCombineBytes = Math.max(1, files.reduce((s, item) => s + item.file.size, 0));
  let completedCombineBytes = 0;
  let filesProcessed = 0;
  const missingFileNames: string[] = [];

  for (let f = 0; f < files.length; f++) {
    const { id: fileId, file } = files[f];
    const isCsv = file.name.toLowerCase().endsWith('.csv');

    try {
      if (isCsv) {
        const csvMeta = await getCombinerCsvMetaFast(fileId, file);
        const fileHeaders = csvMeta.headers;
        const delimiter = csvMeta.delimiter;
        const fileMsisdnCol = csvMeta.msisdnColIndex;
        const hasMsisdnCol = fileMsisdnCol >= 0;
        const fileColToUnified = fileHeaders.map(
          (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
        );
        const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
          columns,
          unifiedHeaders,
          file.name,
          fileColToUnified,
          csvMeta.sampleRows
        );
        const preparedExcelCols =
          format === 'xlsx' && applyRules ? prepareExcelColumns(fileColumns, globalStrategy) : null;
        perFileMetas[f] = { fileColumns, fileTimeCtx, preparedExcelCols };

        let byteOffset = csvMeta.headerEndByte;
        let leftover = '';
        let rowIndex = 0;
        const CHUNK = 16 * 1024 * 1024;
        const fileColCount = fileHeaders.length;
        const srcScratch = new Array<string>(fileColCount);
        const aligned = new Array<string>(totalColCount);

        const handleCombineRange = (text: string, lineStart: number, lineEnd: number) => {
          let trimmedEnd = lineEnd;
          if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
          if (trimmedEnd <= lineStart) return;
          splitCsvLineRangeInto(text, lineStart, trimmedEnd, delimiter, fileColCount, srcScratch);
          const curIdx = rowIndex++;
          if (hasMsisdnCol && !hasOverrides && !isValidMsisdn(srcScratch[fileMsisdnCol])) {
            return;
          }
          for (let i = 0; i < totalColCount; i++) aligned[i] = '';
          for (let c = 0; c < fileColToUnified.length; c++) {
            const targetIdx = fileColToUnified[c];
            if (targetIdx >= 0) aligned[targetIdx] = srcScratch[c] ?? '';
          }
          stageAlignedRow(f, fileId, curIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
        };

        while (byteOffset < file.size) {
          if (rawZipConfig && activeExportAbortSignal.aborted) {
            throw new DOMException('Export cancelled', 'AbortError');
          }
          const end = Math.min(file.size, byteOffset + CHUNK);
          const buf = await file.slice(byteOffset, end).arrayBuffer();
          const text = leftover + decoder.decode(buf, { stream: end < file.size });
          let pos = 0;
          while (pos < text.length) {
            const nl = findNextCsvLineEnd(text, pos);
            if (nl === -1) break;
            handleCombineRange(text, pos, nl);
            pos = nl + 1;
          }
          if (end < file.size) {
            leftover = text.slice(pos);
          } else {
            leftover = '';
            if (pos < text.length) handleCombineRange(text, pos, text.length);
          }

          byteOffset = end;
          const now = performance.now();
          if (now - lastEmit > 140) {
            const pct = Math.round((5 + ((completedCombineBytes + byteOffset) / totalCombineBytes) * 55) * 100) / 100;
            const phaseMsg = `Reading & bucketing (${f + 1}/${files.length}): ${file.name}`;
            if (rawZipConfig) {
              self.postMessage({
                type: 'ALL_EXPORT_FILES_PROGRESS',
                key: rawZipConfig.emitAllExportKey,
                phase: phaseMsg,
                rowsDone: totalInputValidRows,
                percent: Math.min(56, Math.max(8, Math.round((8 + ((pct - 5) / 55) * 48) * 100) / 100)),
              });
            } else {
              self.postMessage({
                type: 'COMBINE_PROGRESS',
                phase: phaseMsg,
                rowsCombined: totalInputValidRows,
                fileIndex: f + 1,
                totalFiles: files.length,
                percent: Math.min(60, pct),
              });
            }
            lastEmit = now;
          }
        }

        if (leftover) {
          handleCombineRange(leftover, 0, leftover.length);
        }
        completedCombineBytes += file.size;
      } else {
        const startPct = Math.round((5 + (completedCombineBytes / totalCombineBytes) * 55) * 100) / 100;
        const startPhase = `Reading Excel (${f + 1}/${files.length}): ${file.name}`;
        if (rawZipConfig) {
          self.postMessage({
            type: 'ALL_EXPORT_FILES_PROGRESS',
            key: rawZipConfig.emitAllExportKey,
            phase: startPhase,
            rowsDone: totalInputValidRows,
            percent: Math.min(56, Math.max(8, Math.round((8 + ((startPct - 5) / 55) * 48) * 100) / 100)),
          });
        } else {
          self.postMessage({
            type: 'COMBINE_PROGRESS',
            phase: startPhase,
            rowsCombined: totalInputValidRows,
            fileIndex: f + 1,
            totalFiles: files.length,
            percent: Math.min(60, startPct),
          });
        }

        const ex = await ensureExcelLoadedForCombinerPreview(fileId, file);
        const fileHeaders = ex.headers;
        const fileColToUnified = fileHeaders.map(
          (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
        );
        const hasMsisdnCol = ex.msisdnColIndex >= 0;

        const excelSamples: string[][] = [];
        const cachedIdx = combinerFileIndexCache.get(fileId);
        if (cachedIdx && cachedIdx.sampleRows.length > 0) {
          for (let i = 0; i < cachedIdx.sampleRows.length && i < 120; i++) {
            excelSamples.push(cachedIdx.sampleRows[i]);
          }
        } else {
          for (let r = 0; r < ex.rawRowCount && excelSamples.length < 120; r++) {
            const sRow = ex.dense[ex.startRow + r];
            if (!sRow) continue;
            const rowArr: string[] = new Array(ex.colCount);
            for (let c = 0; c < ex.colCount; c++) rowArr[c] = cellToRawString(sRow[ex.startCol + c]);
            excelSamples.push(rowArr);
          }
        }
        const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
          columns,
          unifiedHeaders,
          file.name,
          fileColToUnified,
          excelSamples
        );
        const preparedExcelCols =
          format === 'xlsx' && applyRules ? prepareExcelColumns(fileColumns, globalStrategy) : null;
        perFileMetas[f] = { fileColumns, fileTimeCtx, preparedExcelCols };

        if (ex.colCount > 0 && ex.rawRowCount > 0) {
          const aligned = new Array<string>(totalColCount);
          const useFastValidList = Boolean(ex.validRowIndices && !hasOverrides);
          const iterTotal = useFastValidList ? ex.validRowIndices!.length : ex.rawRowCount;

          for (let i = 0; i < iterTotal; i++) {
            const physIdx = useFastValidList ? ex.validRowIndices![i] : i;
            const srcRow = ex.dense[ex.startRow + physIdx];
            if (!srcRow) continue;
            for (let k = 0; k < totalColCount; k++) aligned[k] = '';
            let nonEmpty = false;
            for (let c = 0; c < ex.colCount; c++) {
              const targetIdx = fileColToUnified[c];
              if (targetIdx >= 0) {
                const v = cellToRawString(srcRow[ex.startCol + c]);
                if (v !== '') nonEmpty = true;
                aligned[targetIdx] = v;
              }
            }
            if (nonEmpty) {
              stageAlignedRow(f, fileId, physIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
            }
            if ((i & 32767) === 0) {
              if (rawZipConfig && activeExportAbortSignal.aborted) {
                throw new DOMException('Export cancelled', 'AbortError');
              }
              const now = performance.now();
              if (now - lastEmit > 140) {
                const bytesFrac = completedCombineBytes + file.size * ((i + 1) / Math.max(1, iterTotal));
                const pct = 5 + Math.round((bytesFrac / totalCombineBytes) * 55 * 100) / 100;
                const phaseMsg = `Reading & bucketing (${f + 1}/${files.length}): ${file.name}`;
                if (rawZipConfig) {
                  self.postMessage({
                    type: 'ALL_EXPORT_FILES_PROGRESS',
                    key: rawZipConfig.emitAllExportKey,
                    phase: phaseMsg,
                    rowsDone: totalInputValidRows,
                    percent: Math.min(
                      56,
                      Math.max(8, Math.round((8 + ((pct - 5) / 55) * 48) * 100) / 100)
                    ),
                  });
                } else {
                  self.postMessage({
                    type: 'COMBINE_PROGRESS',
                    phase: phaseMsg,
                    rowsCombined: totalInputValidRows,
                    fileIndex: f + 1,
                    totalFiles: files.length,
                    percent: Math.min(60, pct),
                  });
                }
                lastEmit = now;
              }
            }
          }
        }
        completedCombineBytes += file.size;
      }
      filesProcessed++;
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        throw err;
      }
      missingFileNames.push(file.name);
      const msg = err instanceof Error ? err.message : 'Unable to read file';
      throw new Error(`[${file.name}] ${msg}`);
    }
  }

  if (filesProcessed !== files.length) {
    throw new Error(
      `Incomplete merge prevented: processed ${filesProcessed}/${files.length} files${
        missingFileNames.length > 0 ? ` (failed: ${missingFileNames.join(', ')})` : ''
      }.`
    );
  }

  for (const [k, st] of bucketActive.entries()) {
    flushBucketState(k, st);
  }
  bucketActive.clear();

  const flushWritableCsvChunks = async () => {
    if (csvBuf.length >= 32_768) {
      const joined = csvBuf.join('\r\n') + '\r\n';
      if (writable) pendingWriteChunks.push(encoder.encode(joined).buffer as ArrayBuffer);
      else csvParts.push(joined);
      csvBuf = [];
    }
    if (writable && pendingWriteChunks.length > 0) {
      for (let i = 0; i < pendingWriteChunks.length; i++) {
        await writable.write(pendingWriteChunks[i]);
      }
      pendingWriteChunks.length = 0;
    }
  };

  // Phase 2: Sort chronologically by 3-day bucket & deduplicate exact rows
  const sortedBucketKeys = Array.from(bucketBlobs.keys()).sort((a, b) => a - b);
  let totalCombinedRows = 0;
  let duplicatesRemoved = 0;
  let processedInputRows = 0;

  interface BucketRecord {
    tsMs: number;
    fileIdx: number;
    rowSeq: number;
    bytes: Uint8Array;
    start: number;
    end: number;
  }

  for (let bi = 0; bi < sortedBucketKeys.length; bi++) {
    if (rawZipConfig && activeExportAbortSignal.aborted) {
      throw new DOMException('Export cancelled', 'AbortError');
    }
    const bKey = sortedBucketKeys[bi];
    const blobs = bucketBlobs.get(bKey) ?? [];
    bucketBlobs.delete(bKey);

    const records: BucketRecord[] = [];
    for (let j = 0; j < blobs.length; j++) {
      const arrBuf = await blobs[j].arrayBuffer();
      const bytes = new Uint8Array(arrBuf);
      const view = new DataView(arrBuf);
      let off = 0;
      while (off + 18 <= bytes.byteLength) {
        const tsMs = view.getFloat64(off, true);
        const fileIdx = view.getUint16(off + 8, true);
        const rowSeq = view.getUint32(off + 10, true);
        const jsonLen = view.getUint32(off + 14, true);
        const start = off + 18;
        const end = start + jsonLen;
        if (end > bytes.byteLength) break;
        records.push({ tsMs, fileIdx, rowSeq, bytes, start, end });
        off = end;
      }
    }

    records.sort((a, b) => {
      const aInf = !Number.isFinite(a.tsMs);
      const bInf = !Number.isFinite(b.tsMs);
      if (aInf !== bInf) return aInf ? 1 : -1;
      if (!aInf && a.tsMs !== b.tsMs) return a.tsMs - b.tsMs;
      if (a.fileIdx !== b.fileIdx) return a.fileIdx - b.fileIdx;
      return a.rowSeq - b.rowSeq;
    });

    const seen = new Set<string>();
    for (let r = 0; r < records.length; r++) {
      if (rawZipConfig && (r & 2047) === 0 && activeExportAbortSignal.aborted) {
        throw new DOMException('Export cancelled', 'AbortError');
      }
      const rec = records[r];
      const aligned = JSON.parse(decoder.decode(rec.bytes.subarray(rec.start, rec.end))) as string[];
      applyCustomerMappingToRowArrays(aligned, mappingCols);
      const fm = perFileMetas[rec.fileIdx];
      const ov = hasOverrides ? overrides![`${files[rec.fileIdx].id}:${rec.rowSeq}`] : undefined;
      let dedupCells: string[];

      if (applyRules) {
        evaluateRowToDisplayArray(
          aligned,
          fm.fileColumns,
          globalStrategy,
          fm.fileTimeCtx,
          outDisplay,
          wrapupMap,
          autoFix,
          ov
        );
        dedupCells = outDisplay;
      } else {
        dedupCells = aligned;
      }

      let dedupKey = dedupCells[0] ?? '';
      for (let c = 1; c < totalColCount; c++) {
        dedupKey += '\x00' + (dedupCells[c] ?? '');
      }
      processedInputRows++;
      if (seen.has(dedupKey)) {
        duplicatesRemoved++;
        continue;
      }
      seen.add(dedupKey);

      if (format === 'csv') {
        let line: string;
        if (rawZipKeepIndices && rawZipKeepIndices.length > 0) {
          const fmts = rawZipFormatters!;
          line = escapeCsvCell(fmts[0](dedupCells[rawZipKeepIndices[0]] ?? ''));
          for (let c = 1; c < rawZipKeepIndices.length; c++) {
            line += ',' + escapeCsvCell(fmts[c](dedupCells[rawZipKeepIndices[c]] ?? ''));
          }
        } else {
          line = escapeCsvCell(dedupCells[0] ?? '');
          for (let c = 1; c < totalColCount; c++) {
            line += ',' + escapeCsvCell(dedupCells[c] ?? '');
          }
        }
        csvBuf.push(line);
        if (csvBuf.length >= 65_536) {
          const joined = csvBuf.join('\r\n') + '\r\n';
          if (rawZipConfig) {
            zipCsvChunks.push(encoder.encode(joined));
          } else if (writable) {
            pendingWriteChunks.push(encoder.encode(joined).buffer as ArrayBuffer);
            await flushWritableCsvChunks();
          } else {
            csvParts.push(joined);
          }
          csvBuf = [];
        }
      } else if (xlsxWriter) {
        if (applyRules && fm.preparedExcelCols) {
          const rowCells = evaluateRowToExcelCells(
            aligned,
            fm.preparedExcelCols,
            fm.fileTimeCtx,
            wrapupMap,
            autoFix,
            ov
          );
          const rowNum = xlsxWriter.getNextRowNum();
          xlsxWriter.appendRawRow(
            formatCellsToXmlRow(
              rowCells,
              rowNum,
              getPreparedStyleIdxs(fm.preparedExcelCols),
              xlsxTextStyleIdx
            )
          );
        } else {
          xlsxWriter.appendStringRow(aligned);
        }
        if (xlsxWriter.getActiveRowCount() >= EXCEL_MAX_DATA_ROWS) {
          void xlsxWriter.finishSheet();
          sheetIdx++;
          xlsxWriter.beginSheet(`Sheet${sheetIdx}`, headerNames, colWidths);
        }
      }
      totalCombinedRows++;
    }

    const now = performance.now();
    if (now - lastEmit > 140 || bi === sortedBucketKeys.length - 1) {
      const ratio = processedInputRows / Math.max(1, totalInputValidRows);
      const phaseMsg = `Sorting by date & removing duplicates… (${totalCombinedRows.toLocaleString()} kept${duplicatesRemoved > 0 ? `, ${duplicatesRemoved.toLocaleString()} dupes removed` : ''})`;
      if (rawZipConfig) {
        self.postMessage({
          type: 'ALL_EXPORT_FILES_PROGRESS',
          key: rawZipConfig.emitAllExportKey,
          phase: phaseMsg,
          rowsDone: totalCombinedRows,
          totalRows: totalInputValidRows,
          percent: Math.min(86, Math.round((56 + ratio * 30) * 100) / 100),
        });
      } else {
        const pct = Math.round((61 + ratio * (format === 'xlsx' ? 33 : 37)) * 100) / 100;
        self.postMessage({
          type: 'COMBINE_PROGRESS',
          phase: phaseMsg,
          rowsCombined: totalCombinedRows,
          fileIndex: files.length,
          totalFiles: files.length,
          percent: Math.min(format === 'xlsx' ? 94 : 98, pct),
        });
      }
      lastEmit = now;
    }
  }

  if (processedInputRows !== totalInputValidRows) {
    throw new Error(
      `Incomplete merge prevented: processed ${processedInputRows.toLocaleString()} of ${totalInputValidRows.toLocaleString()} valid rows.`
    );
  }

  const minDate = Number.isFinite(minTs) ? formatTimestampUtc(minTs) : null;
  const maxDate = Number.isFinite(maxTs) ? formatTimestampUtc(maxTs) : null;

  if (format === 'csv') {
    if (csvBuf.length > 0) {
      const tailStr = csvBuf.join('\r\n') + '\r\n';
      if (rawZipConfig) {
        zipCsvChunks.push(encoder.encode(tailStr));
      } else if (writable) {
        await writable.write(encoder.encode(tailStr));
      } else {
        csvParts.push(tailStr);
      }
    }
    if (rawZipConfig) {
      if (activeExportAbortSignal.aborted) {
        throw new DOMException('Export cancelled', 'AbortError');
      }
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PROGRESS',
        key: rawZipConfig.emitAllExportKey,
        phase: `Checksumming ${rawZipConfig.innerFileName}…`,
        percent: 87,
        rowsDone: totalCombinedRows,
        totalRows: totalCombinedRows,
      });
      const zip = new StreamingZipBuilder();
      await zip.addEntryFromChunks(rawZipConfig.innerFileName, zipCsvChunks, false, {
        signal: activeExportAbortSignal,
        onProgress: (stage, frac) => {
          if (stage === 'crc') {
            self.postMessage({
              type: 'ALL_EXPORT_FILES_PROGRESS',
              key: rawZipConfig.emitAllExportKey,
              phase: `Checksumming ${rawZipConfig.innerFileName}…`,
              percent: Math.min(91, Math.round((87 + frac * 4) * 100) / 100),
              rowsDone: totalCombinedRows,
              totalRows: totalCombinedRows,
            });
          } else {
            self.postMessage({
              type: 'ALL_EXPORT_FILES_PROGRESS',
              key: rawZipConfig.emitAllExportKey,
              phase: `Compressing ${rawZipConfig.zipFileName}…`,
              percent: Math.min(98, Math.round((91 + frac * 7) * 100) / 100),
              rowsDone: totalCombinedRows,
              totalRows: totalCombinedRows,
            });
          }
        },
      });
      if (activeExportAbortSignal.aborted) {
        throw new DOMException('Export cancelled', 'AbortError');
      }
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PROGRESS',
        key: rawZipConfig.emitAllExportKey,
        phase: 'Finalizing ZIP download…',
        percent: 99,
        rowsDone: totalCombinedRows,
        totalRows: totalCombinedRows,
      });
      const blob = zip.buildBlob('application/zip');
      self.postMessage({
        type: 'ALL_EXPORT_FILES_READY',
        key: rawZipConfig.emitAllExportKey,
        blob,
        fileName: rawZipConfig.zipFileName,
        totalRows: totalCombinedRows,
        rowsBeforeDedup: totalInputValidRows,
        duplicatesRemoved,
        sourceFileCount: filesProcessed,
        expectedFileCount: files.length,
        minDate,
        maxDate,
        splitSheets: 1,
      });
      return;
    }
    if (writable) {
      await writable.close();
      self.postMessage({
        type: 'COMBINE_READY',
        streamedToDisk: true,
        fileName: finalName,
        rowsCombined: totalCombinedRows,
        duplicatesRemoved,
        minDate,
        maxDate,
        splitSheets: 1,
      });
      return;
    }
    self.postMessage({
      type: 'COMBINE_PROGRESS',
      phase: 'Preparing CSV download…',
      rowsCombined: totalCombinedRows,
      fileIndex: files.length,
      totalFiles: files.length,
      percent: 99,
    });
    const blob = new Blob(csvParts, { type: 'text/csv;charset=utf-8;' });
    self.postMessage({
      type: 'COMBINE_READY',
      blob,
      fileName: finalName,
      rowsCombined: totalCombinedRows,
      duplicatesRemoved,
      minDate,
      maxDate,
      splitSheets: 1,
    });
  } else {
    self.postMessage({
      type: 'COMBINE_PROGRESS',
      phase: 'Finalizing combined .xlsx…',
      rowsCombined: totalCombinedRows,
      fileIndex: files.length,
      totalFiles: files.length,
      percent: 96,
    });
    const blob = await xlsxWriter!.buildBlob();
    if (fileHandle) {
      const xWritable = await fileHandle.createWritable();
      await xWritable.write(blob);
      await xWritable.close();
      self.postMessage({
        type: 'COMBINE_READY',
        streamedToDisk: true,
        fileName: finalName,
        rowsCombined: totalCombinedRows,
        duplicatesRemoved,
        minDate,
        maxDate,
        splitSheets: sheetIdx,
      });
      return;
    }
    self.postMessage({
      type: 'COMBINE_READY',
      blob,
      fileName: finalName,
      rowsCombined: totalCombinedRows,
      duplicatesRemoved,
      minDate,
      maxDate,
      splitSheets: sheetIdx,
    });
  }
}

function sortUniqueWrapupItems(counts: Map<string, number>): UniqueWrapupItem[] {
  const items: UniqueWrapupItem[] = [];
  counts.forEach((count, value) => {
    items.push({ value, count });
  });
  items.sort((a, b) => b.count - a.count || a.value.localeCompare(b.value));
  return items.slice(0, 5000);
}

function resolveEffectiveWrapupValue(
  rawWrapup: string,
  rawTalktime: string | undefined,
  hasTalktime: boolean,
  applyMissingRule: boolean
): string {
  if (applyMissingRule && hasTalktime) {
    let talkSec = 0;
    if (!isNullLikeValue(rawTalktime)) {
      const n = Number(String(rawTalktime).replace(/,/g, '').trim());
      talkSec = Number.isFinite(n) ? n : 0;
    }
    if (talkSec > 0 && isNullLikeWrapup(rawWrapup)) {
      return 'Wrap-up Missing';
    }
  }
  return rawWrapup;
}

async function getUniqueWrapupsSingle(columns: ColumnConfig[], overrides?: RowOverrideMap) {
  const timeCtx = buildTimeRuleContext(columns);
  const wrapIdx = timeCtx?.wrapupColIndex ?? null;
  const talkIdx = timeCtx?.talktimeColIndex ?? null;
  if (wrapIdx === null || wrapIdx < 0) {
    self.postMessage({
      type: 'UNIQUE_WRAPUPS_READY',
      scope: 'organizer',
      columnName: 'Disposition',
      totalRows: 0,
      items: [],
    });
    return;
  }

  const colName = columns.find((c) => c.index === wrapIdx)?.name || 'Disposition';
  const counts = new Map<string, number>();
  let totalRows = 0;
  const MAX_KEYS = 10_000;

  await forEachSourceRow(
    (row) => {
      const val = resolveEffectiveWrapupValue(
        row[wrapIdx] ?? '',
        talkIdx !== null && talkIdx >= 0 ? row[talkIdx] : undefined,
        talkIdx !== null && talkIdx >= 0,
        true
      );
      totalRows++;
      const existing = counts.get(val);
      if (existing !== undefined) {
        counts.set(val, existing + 1);
      } else if (counts.size < MAX_KEYS) {
        counts.set(val, 1);
      }
    },
    'Scanning unique Wrap-up values…',
    overrides
  );

  self.postMessage({
    type: 'UNIQUE_WRAPUPS_READY',
    scope: 'organizer',
    columnName: colName,
    totalRows,
    items: sortUniqueWrapupItems(counts),
  });
}

async function scanWrapupsForSingleFile(params: {
  fileId: string;
  file: File;
  cachedMeta?: CachedCombinerFileIndex;
  unifiedKeyMap: Map<string, number>;
  unifiedWrapIdx: number;
  unifiedTalkIdx: number;
  unifiedMsisdnIdx: number;
  applyRules: boolean;
  fileOverrides?: Record<number, Record<number, string>>;
  onProgress?: (bytesProcessed: number, rowsScanned: number) => void;
}): Promise<{ counts: Map<string, number>; totalRows: number }> {
  const {
    fileId,
    file,
    cachedMeta,
    unifiedKeyMap,
    unifiedWrapIdx,
    unifiedTalkIdx,
    unifiedMsisdnIdx,
    applyRules,
    fileOverrides,
    onProgress,
  } = params;

  if (cachedMeta) combinerFileIndexCache.set(fileId, cachedMeta);

  const counts = new Map<string, number>();
  let totalRows = 0;
  const MAX_KEYS = 10_000;
  let lastEmit = performance.now();
  const hasFileOverrides = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);

  const recordRow = (
    rowIndex: number,
    rawWrap: string,
    rawTalk: string | undefined,
    hasTalk: boolean,
    rawMsisdn: string | undefined,
    hasMsisdn: boolean
  ) => {
    const ov = hasFileOverrides ? fileOverrides![rowIndex] : undefined;
    if (hasMsisdn) {
      const effMsisdn =
        ov && unifiedMsisdnIdx >= 0 && ov[unifiedMsisdnIdx] !== undefined
          ? ov[unifiedMsisdnIdx]
          : rawMsisdn;
      if (!isValidMsisdn(effMsisdn)) return;
    }
    const effWrap = ov && ov[unifiedWrapIdx] !== undefined ? ov[unifiedWrapIdx] : rawWrap;
    const effTalk =
      hasTalk && ov && unifiedTalkIdx >= 0 && ov[unifiedTalkIdx] !== undefined
        ? ov[unifiedTalkIdx]
        : rawTalk;
    const val = resolveEffectiveWrapupValue(effWrap, effTalk, hasTalk, applyRules);
    totalRows++;
    const existing = counts.get(val);
    if (existing !== undefined) {
      counts.set(val, existing + 1);
    } else if (counts.size < MAX_KEYS) {
      counts.set(val, 1);
    }
  };

  const isCsv = file.name.toLowerCase().endsWith('.csv');
  if (isCsv) {
    const csvMeta = await getCombinerCsvMetaFast(fileId, file);
    const fileHeaders = csvMeta.headers;
    const delimiter = csvMeta.delimiter;
    const fileColToUnified = fileHeaders.map(
      (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
    );
    const fileWrapIdx = fileColToUnified.indexOf(unifiedWrapIdx);
    const fileTalkIdx = unifiedTalkIdx >= 0 ? fileColToUnified.indexOf(unifiedTalkIdx) : -1;
    const fileMsisdnIdx = csvMeta.msisdnColIndex;
    const hasMsisdn = fileMsisdnIdx >= 0;

    const fileColCount = fileHeaders.length;
    const neededMask = new Uint8Array(fileColCount);
    let maxNeededCol = -1;
    for (const cIdx of [fileWrapIdx, fileTalkIdx, fileMsisdnIdx]) {
      if (cIdx >= 0 && cIdx < fileColCount) {
        neededMask[cIdx] = 1;
        if (cIdx > maxNeededCol) maxNeededCol = cIdx;
      }
    }

    const decoder = new TextDecoder('utf-8');
    let byteOffset = csvMeta.headerEndByte;
    let leftover = '';
    let rowIndex = 0;
    const CHUNK = 16 * 1024 * 1024;
    const srcScratch = new Array<string>(fileColCount);

    const handleRange = (text: string, lineStart: number, lineEnd: number) => {
      let trimmedEnd = lineEnd;
      if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
      if (trimmedEnd <= lineStart) return;
      splitCsvLineSelectedInto(
        text,
        lineStart,
        trimmedEnd,
        delimiter,
        fileColCount,
        neededMask,
        maxNeededCol,
        srcScratch
      );
      const curIdx = rowIndex++;
      recordRow(
        curIdx,
        fileWrapIdx >= 0 ? (srcScratch[fileWrapIdx] ?? '') : '',
        fileTalkIdx >= 0 ? (srcScratch[fileTalkIdx] ?? '') : undefined,
        fileTalkIdx >= 0,
        hasMsisdn ? (srcScratch[fileMsisdnIdx] ?? '') : undefined,
        hasMsisdn
      );
    };

    while (byteOffset < file.size) {
      const end = Math.min(file.size, byteOffset + CHUNK);
      const buf = await file.slice(byteOffset, end).arrayBuffer();
      const text = leftover + decoder.decode(buf, { stream: end < file.size });
      let pos = 0;
      while (pos < text.length) {
        const nl = text.indexOf('\n', pos);
        if (nl === -1) break;
        handleRange(text, pos, nl);
        pos = nl + 1;
      }
      if (end < file.size) {
        leftover = text.slice(pos);
      } else {
        leftover = '';
        if (pos < text.length) handleRange(text, pos, text.length);
      }
      byteOffset = end;
      if (onProgress) {
        const now = performance.now();
        if (now - lastEmit > 120) {
          onProgress(byteOffset, totalRows);
          lastEmit = now;
        }
      }
    }
    if (leftover) handleRange(leftover, 0, leftover.length);
    onProgress?.(file.size, totalRows);
  } else {
    onProgress?.(Math.round(file.size * 0.2), totalRows);
    const ex = await ensureExcelLoadedForCombinerPreview(fileId, file);
    if (ex.colCount > 0 && ex.rawRowCount > 0) {
      const fileColToUnified = ex.headers.map(
        (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
      );
      const fileWrapIdx = fileColToUnified.indexOf(unifiedWrapIdx);
      const fileTalkIdx = unifiedTalkIdx >= 0 ? fileColToUnified.indexOf(unifiedTalkIdx) : -1;
      const fileMsisdnIdx = ex.msisdnColIndex;
      const hasMsisdn = fileMsisdnIdx >= 0;

      for (let r = 0; r < ex.rawRowCount; r++) {
        const srcRow = ex.dense[ex.startRow + r];
        if (!srcRow) continue;
        const rawWrap = fileWrapIdx >= 0 ? cellToRawString(srcRow[ex.startCol + fileWrapIdx]) : '';
        const rawTalk = fileTalkIdx >= 0 ? cellToRawString(srcRow[ex.startCol + fileTalkIdx]) : undefined;
        const rawMsisdn = hasMsisdn ? cellToRawString(srcRow[ex.startCol + fileMsisdnIdx]) : undefined;
        recordRow(r, rawWrap, rawTalk, fileTalkIdx >= 0, rawMsisdn, hasMsisdn);
      }
    }
    onProgress?.(file.size, totalRows);
  }

  return { counts, totalRows };
}

async function getCombinedUniqueWrapups(
  files: CombinerFileInput[],
  applyRules: boolean,
  overrides?: RowOverrideMap
) {
  if (!files || files.length === 0) {
    self.postMessage({
      type: 'UNIQUE_WRAPUPS_READY',
      scope: 'combiner',
      columnName: 'Disposition',
      totalRows: 0,
      items: [],
    });
    return;
  }

  const { unifiedHeaders, unifiedKeyMap } = await buildUnifiedSchema(files);
  let unifiedWrapIdx = -1;
  let unifiedTalkIdx = -1;
  let wrapColName = 'Disposition';

  for (let i = 0; i < unifiedHeaders.length; i++) {
    const k = normKey(unifiedHeaders[i]);
    if (
      unifiedWrapIdx === -1 &&
      (k === 'wrapupdescription' || k === 'wrapupdesc' || k === 'wrapup' || k === 'disposition')
    ) {
      unifiedWrapIdx = i;
      wrapColName = unifiedHeaders[i];
    } else if (unifiedTalkIdx === -1 && (k === 'talktimeinsec' || k === 'talktimesec' || k === 'talktime')) {
      unifiedTalkIdx = i;
    }
  }

  if (unifiedWrapIdx === -1) {
    self.postMessage({
      type: 'UNIQUE_WRAPUPS_READY',
      scope: 'combiner',
      columnName: wrapColName,
      totalRows: 0,
      items: [],
    });
    return;
  }

  const counts = new Map<string, number>();
  let totalRows = 0;
  const MAX_KEYS = 10_000;
  const unifiedMsisdnIdx = findMsisdnColIndex(unifiedHeaders);
  const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
  let completedBytes = 0;

  for (let f = 0; f < files.length; f++) {
    const { id: fileId, file } = files[f];
    const res = await scanWrapupsForSingleFile({
      fileId,
      file,
      unifiedKeyMap,
      unifiedWrapIdx,
      unifiedTalkIdx,
      unifiedMsisdnIdx,
      applyRules,
      fileOverrides: extractFileOverrides(overrides, fileId),
      onProgress: (bytesDone, rowsInFile) => {
        postProgress(
          `Scanning unique Wrap-ups (${f + 1}/${files.length}): ${file.name}`,
          totalRows + rowsInFile,
          Math.min(99.99, Math.round(((completedBytes + bytesDone) / totalBytes) * 10000) / 100)
        );
      },
    });
    completedBytes += file.size;
    totalRows += res.totalRows;
    res.counts.forEach((cnt, key) => {
      const existing = counts.get(key);
      if (existing !== undefined) counts.set(key, existing + cnt);
      else if (counts.size < MAX_KEYS) counts.set(key, cnt);
    });
  }

  self.postMessage({
    type: 'UNIQUE_WRAPUPS_READY',
    scope: 'combiner',
    columnName: wrapColName,
    totalRows,
    items: sortUniqueWrapupItems(counts),
  });
}

async function ensureCombinerFileIndexed(id: string, file: File): Promise<CachedCombinerFileIndex> {
  const existing = combinerFileIndexCache.get(id);
  if (existing && existing.fileSize === file.size && existing.fileName === file.name) {
    return existing;
  }
  await inspectSingleFileWithProgress(id, file);
  return combinerFileIndexCache.get(id)!;
}

async function ensureExcelLoadedForCombinerPreview(id: string, file: File) {
  if (
    lastExcelCombinerCache &&
    lastExcelCombinerCache.id === id &&
    lastExcelCombinerCache.fileSize === file.size &&
    lastExcelCombinerCache.fileName === file.name
  ) {
    return lastExcelCombinerCache;
  }
  await ensureXlsx();
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, {
    type: 'array',
    dense: true,
    cellDates: false,
    cellFormula: false,
    cellHTML: false,
    cellStyles: false,
    cellText: false,
    cellNF: true,
    raw: true,
  });
  const firstSheet = wb.SheetNames[0];
  const sheet = wb.Sheets[firstSheet];
  const ref = sheet?.['!ref'];
  const dense = getDenseRows(sheet);
  let headers: string[] = [];
  let startRow = 0;
  let startCol = 0;
  let colCount = 0;
  let rawRowCount = 0;
  let msisdnColIndex = -1;
  let validRowIndices: number[] | null = null;
  let rowCount = 0;
  if (ref) {
    const rng = XLSX.utils.decode_range(ref);
    startRow = rng.s.r + 1;
    startCol = rng.s.c;
    colCount = Math.max(0, rng.e.c - rng.s.c + 1);
    rawRowCount = Math.max(0, rng.e.r - rng.s.r);
    const headerRow = dense[rng.s.r] ?? [];
    headers = new Array(colCount);
    for (let c = 0; c < colCount; c++) {
      headers[c] = cellToRawString(headerRow[startCol + c]).replace(/^\uFEFF/, '').trim() || `Column ${c + 1}`;
    }
    msisdnColIndex = findMsisdnColIndex(headers);
    if (msisdnColIndex >= 0) {
      validRowIndices = [];
      for (let r = 0; r < rawRowCount; r++) {
        const sRow = dense[startRow + r];
        if (!sRow) continue;
        if (isValidMsisdn(cellToRawString(sRow[startCol + msisdnColIndex]))) {
          validRowIndices.push(r);
        }
      }
      rowCount = validRowIndices.length;
    } else {
      rowCount = rawRowCount;
    }
  }
  lastExcelCombinerCache = {
    id,
    fileName: file.name,
    fileSize: file.size,
    headers,
    dense,
    startRow,
    startCol,
    colCount,
    rawRowCount,
    msisdnColIndex,
    validRowIndices,
    rowCount,
  };
  return lastExcelCombinerCache;
}

async function readCombinerFileSlice(
  meta: CachedCombinerFileIndex,
  file: File,
  localStart: number,
  count: number
): Promise<{ rowIndex: number; data: string[] }[]> {
  if (count <= 0 || localStart >= meta.rowCount) return [];

  if (meta.ext !== 'csv') {
    const ex = await ensureExcelLoadedForCombinerPreview(meta.id, file);
    const out: { rowIndex: number; data: string[] }[] = [];
    const end = Math.min(ex.rowCount, localStart + count);
    for (let r = localStart; r < end; r++) {
      const physIdx = ex.validRowIndices ? ex.validRowIndices[r] : r;
      const sRow = ex.dense[ex.startRow + physIdx];
      const arr = new Array<string>(ex.colCount);
      for (let c = 0; c < ex.colCount; c++) {
        arr[c] = sRow ? cellToRawString(sRow[ex.startCol + c]) : '';
      }
      out.push({ rowIndex: physIdx, data: arr });
    }
    return out;
  }

  // O(1) checkpoint seek directly inside multi-million-row CSV!
  const checkpointIdx = Math.min(
    Math.floor(localStart / CSV_CHECKPOINT_INTERVAL),
    Math.max(0, meta.checkpoints.length - 1)
  );
  let byteOffset = meta.checkpoints[checkpointIdx] ?? meta.headerEndByte;
  let validRow = checkpointIdx * CSV_CHECKPOINT_INTERVAL;
  let physicalRow = meta.checkpointPhysicalRows?.[checkpointIdx] ?? validRow;

  const decoder = new TextDecoder('utf-8');
  const results: { rowIndex: number; data: string[] }[] = [];
  let leftover = '';
  const colCount = meta.headers.length;
  const SLICE_SIZE = 2 * 1024 * 1024;
  const checkMsisdn = meta.msisdnColIndex >= 0;
  const scratch = new Array<string>(colCount);

  const handleRange = (text: string, lineStart: number, lineEnd: number) => {
    let trimmedEnd = lineEnd;
    if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
    if (trimmedEnd <= lineStart) return;
    splitCsvLineRangeInto(text, lineStart, trimmedEnd, meta.delimiter, colCount, scratch);
    const curPhys = physicalRow++;
    if (checkMsisdn && !isValidMsisdn(scratch[meta.msisdnColIndex])) {
      return;
    }
    if (validRow >= localStart && results.length < count) {
      results.push({
        rowIndex: curPhys,
        data: scratch.slice(),
      });
    }
    validRow++;
  };

  while (byteOffset < file.size && results.length < count) {
    const end = Math.min(file.size, byteOffset + SLICE_SIZE);
    const buf = await file.slice(byteOffset, end).arrayBuffer();
    const text = leftover + decoder.decode(buf, { stream: end < file.size });
    let pos = 0;
    while (pos < text.length && results.length < count) {
      const nl = text.indexOf('\n', pos);
      if (nl === -1) break;
      handleRange(text, pos, nl);
      pos = nl + 1;
    }
    leftover = end < file.size ? text.slice(pos) : '';
    if (end >= file.size && pos < text.length && results.length < count) {
      handleRange(text, pos, text.length);
    }
    byteOffset = end;
  }

  if (results.length < count && leftover) {
    handleRange(leftover, 0, leftover.length);
  }

  return results;
}

function toPreviewCells(
  srcRow: string[],
  cols: ColumnConfig[],
  applyRules: boolean,
  globalStrategy: ErrorHandlingStrategy,
  timeCtx: ReturnType<typeof buildTimeRuleContext>,
  wrapupMap?: WrapupMapping,
  autoFix?: CombinedAutoFixOptions,
  overriddenRow?: Record<number, string>
): { cells: CombinerPreviewCell[]; hasError: boolean } {
  if (!applyRules) {
    return {
      cells: cols.map((c) => ({
        display: c.index >= 0 ? (srcRow[c.index] ?? '') : '',
        status: 'ok' as const,
      })),
      hasError: false,
    };
  }
  const ev = evaluateRow(srcRow, cols, globalStrategy, timeCtx, wrapupMap, autoFix, overriddenRow);
  return {
    cells: ev.cells.map((cell) => ({
      display: cell.display,
      status: cell.status,
      errorReason: cell.errorReason,
      autoFixedFrom: cell.autoFixedFrom,
    })),
    hasError: ev.hasError,
  };
}

async function getReferencePreviewPage(params: {
  requestId: number;
  role: ReferenceFileRole;
  start: number;
  count: number;
  search: string;
}) {
  const { requestId, role, start, count, search } = params;
  activeCombinerPreviewReqId = requestId;
  const q = search.trim().toLowerCase();
  const entry = referencePreviewCache[role];
  const fileId = `__ref__:${role}`;

  if (!entry) {
    self.postMessage({
      type: 'COMBINER_PREVIEW_DATA',
      requestId,
      mode: 'reference',
      role,
      fileId,
      headers: [],
      rows: [],
      totalRows: 0,
      totalFiltered: 0,
    });
    return;
  }

  const outHeaders = entry.headers;
  const rows: CombinerPreviewRow[] = [];

  if (entry.ext !== 'csv' && entry.excelSheets) {
    if (!q) {
      let globalOffset = 0;
      const targetEnd = start + count;
      for (let si = 0; si < entry.excelSheets.length; si++) {
        const sh = entry.excelSheets[si];
        const shStart = globalOffset;
        const shEnd = globalOffset + sh.rowCount;
        globalOffset = shEnd;
        if (shEnd <= start || shStart >= targetEnd) continue;

        const localStart = Math.max(0, start - shStart);
        const localEnd = Math.min(sh.rowCount, targetEnd - shStart);
        for (let r = localStart; r < localEnd; r++) {
          if (requestId !== activeCombinerPreviewReqId) return;
          const sRow = sh.dense[sh.headerRowIdx + 1 + r];
          const cells: CombinerPreviewCell[] = new Array(outHeaders.length);
          for (let c = 0; c < outHeaders.length; c++) {
            const val = sRow && c < sh.colCount ? cellToRawString(sRow[sh.startCol + c]) : '';
            cells[c] = { display: val, status: val ? 'ok' : 'empty' };
          }
          const gIdx = shStart + r;
          rows.push({
            globalIndex: gIdx,
            fileId,
            fileName: entry.fileName,
            fileOrder: si + 1,
            rowIndex: r,
            cells,
            hasError: false,
          });
        }
      }
      self.postMessage({
        type: 'COMBINER_PREVIEW_DATA',
        requestId,
        mode: 'reference',
        role,
        fileId,
        headers: outHeaders,
        rows,
        totalRows: entry.totalRows,
        totalFiltered: entry.totalRows,
      });
      return;
    }

    let matched = 0;
    let globalOffset = 0;
    for (let si = 0; si < entry.excelSheets.length; si++) {
      const sh = entry.excelSheets[si];
      for (let r = 0; r < sh.rowCount; r++) {
        if (requestId !== activeCombinerPreviewReqId) return;
        const sRow = sh.dense[sh.headerRowIdx + 1 + r];
        if (!sRow) {
          globalOffset++;
          continue;
        }
        let hit = false;
        const vals = new Array<string>(outHeaders.length);
        for (let c = 0; c < outHeaders.length; c++) {
          const val = c < sh.colCount ? cellToRawString(sRow[sh.startCol + c]) : '';
          vals[c] = val;
          if (!hit && val.toLowerCase().includes(q)) hit = true;
        }
        if (hit) {
          if (matched >= start && rows.length < count) {
            rows.push({
              globalIndex: globalOffset,
              fileId,
              fileName: entry.fileName,
              fileOrder: si + 1,
              rowIndex: r,
              cells: vals.map((v) => ({ display: v, status: v ? 'ok' : 'empty' })),
              hasError: false,
            });
          }
          matched++;
        }
        globalOffset++;
      }
    }
    self.postMessage({
      type: 'COMBINER_PREVIEW_DATA',
      requestId,
      mode: 'reference',
      role,
      fileId,
      headers: outHeaders,
      rows,
      totalRows: entry.totalRows,
      totalFiltered: matched,
    });
    return;
  }

  // Reference CSV preview
  const colCount = outHeaders.length;
  const decoder = new TextDecoder('utf-8');
  const scratch = new Array<string>(colCount);

  if (!q) {
    if (start >= CSV_CHECKPOINT_INTERVAL && !entry.checkpoints) {
      const scanned = await scanCsvBytesWithCheckpoints(
        entry.file,
        entry.headerEndByte,
        entry.delimiter,
        -1,
        () => {},
        () => requestId !== activeCombinerPreviewReqId
      );
      if (requestId !== activeCombinerPreviewReqId) return;
      entry.checkpoints = scanned.checkpoints;
      entry.checkpointPhysicalRows = scanned.checkpointPhysicalRows;
      entry.totalRows = scanned.validRows;
    }

    const cpIdx =
      entry.checkpoints && start >= CSV_CHECKPOINT_INTERVAL
        ? Math.min(Math.floor(start / CSV_CHECKPOINT_INTERVAL), entry.checkpoints.length - 1)
        : 0;
    let byteOffset =
      cpIdx > 0 && entry.checkpoints ? entry.checkpoints[cpIdx] : entry.headerEndByte;
    let rowIdx = cpIdx * CSV_CHECKPOINT_INTERVAL;
    let leftover = '';
    const SLICE_SIZE = 2 * 1024 * 1024;

    const handleRange = (text: string, lineStart: number, lineEnd: number) => {
      let trimmedEnd = lineEnd;
      if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
      if (trimmedEnd <= lineStart) return;
      let hasNonSpace = false;
      for (let k = lineStart; k < trimmedEnd; k++) {
        const ch = text.charCodeAt(k);
        if (ch !== 32 && ch !== 9) {
          hasNonSpace = true;
          break;
        }
      }
      if (!hasNonSpace) return;
      const curRow = rowIdx++;
      if (curRow >= start && rows.length < count) {
        splitCsvLineRangeInto(text, lineStart, trimmedEnd, entry.delimiter, colCount, scratch);
        rows.push({
          globalIndex: curRow,
          fileId,
          fileName: entry.fileName,
          fileOrder: 1,
          rowIndex: curRow,
          cells: scratch.map((v) => ({ display: v ?? '', status: v ? 'ok' : 'empty' })),
          hasError: false,
        });
      }
    };

    while (byteOffset < entry.file.size && rows.length < count) {
      if (requestId !== activeCombinerPreviewReqId) return;
      const end = Math.min(entry.file.size, byteOffset + SLICE_SIZE);
      const buf = await entry.file.slice(byteOffset, end).arrayBuffer();
      if (requestId !== activeCombinerPreviewReqId) return;
      const text = leftover + decoder.decode(buf, { stream: end < entry.file.size });
      let pos = 0;
      while (pos < text.length && rows.length < count) {
        const nl = text.indexOf('\n', pos);
        if (nl === -1) break;
        handleRange(text, pos, nl);
        pos = nl + 1;
      }
      leftover = end < entry.file.size ? text.slice(pos) : '';
      if (end >= entry.file.size && pos < text.length && rows.length < count) {
        handleRange(text, pos, text.length);
      }
      byteOffset = end;
    }
    if (rows.length < count && leftover) {
      handleRange(leftover, 0, leftover.length);
    }

    self.postMessage({
      type: 'COMBINER_PREVIEW_DATA',
      requestId,
      mode: 'reference',
      role,
      fileId,
      headers: outHeaders,
      rows,
      totalRows: entry.totalRows,
      totalFiltered: entry.totalRows,
    });
    return;
  }

  // Reference CSV search
  let matched = 0;
  let rIdx = 0;
  let byteOffset = entry.headerEndByte;
  let leftover = '';
  const CHUNK = 8 * 1024 * 1024;

  const handleSearchRange = (text: string, lineStart: number, lineEnd: number) => {
    let trimmedEnd = lineEnd;
    if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
    if (trimmedEnd <= lineStart) return;
    let hasNonSpace = false;
    for (let k = lineStart; k < trimmedEnd; k++) {
      const ch = text.charCodeAt(k);
      if (ch !== 32 && ch !== 9) {
        hasNonSpace = true;
        break;
      }
    }
    if (!hasNonSpace) return;
    const curRow = rIdx++;
    if (!text.slice(lineStart, trimmedEnd).toLowerCase().includes(q)) return;
    splitCsvLineRangeInto(text, lineStart, trimmedEnd, entry.delimiter, colCount, scratch);
    let hit = false;
    for (let c = 0; c < colCount; c++) {
      if ((scratch[c] ?? '').toLowerCase().includes(q)) {
        hit = true;
        break;
      }
    }
    if (!hit) return;
    if (matched >= start && rows.length < count) {
      rows.push({
        globalIndex: curRow,
        fileId,
        fileName: entry.fileName,
        fileOrder: 1,
        rowIndex: curRow,
        cells: scratch.map((v) => ({ display: v ?? '', status: v ? 'ok' : 'empty' })),
        hasError: false,
      });
    }
    matched++;
  };

  while (byteOffset < entry.file.size) {
    if (requestId !== activeCombinerPreviewReqId) return;
    const end = Math.min(entry.file.size, byteOffset + CHUNK);
    const buf = await entry.file.slice(byteOffset, end).arrayBuffer();
    if (requestId !== activeCombinerPreviewReqId) return;
    const text = leftover + decoder.decode(buf, { stream: end < entry.file.size });
    let pos = 0;
    while (pos < text.length) {
      const nl = text.indexOf('\n', pos);
      if (nl === -1) break;
      handleSearchRange(text, pos, nl);
      pos = nl + 1;
    }
    if (end < entry.file.size) {
      leftover = text.slice(pos);
    } else {
      leftover = '';
      if (pos < text.length) handleSearchRange(text, pos, text.length);
    }
    byteOffset = end;
  }
  if (leftover) handleSearchRange(leftover, 0, leftover.length);

  if (requestId !== activeCombinerPreviewReqId) return;
  self.postMessage({
    type: 'COMBINER_PREVIEW_DATA',
    requestId,
    mode: 'reference',
    role,
    fileId,
    headers: outHeaders,
    rows,
    totalRows: entry.totalRows,
    totalFiltered: matched,
  });
}

async function getCombinerPreviewPage(params: {
  requestId: number;
  mode: 'file' | 'combined';
  targetFileId?: string;
  files: CombinerFileInput[];
  start: number;
  count: number;
  search: string;
  columnFilters?: Record<number, string | string[]>;
  applyRules: boolean;
  globalStrategy: ErrorHandlingStrategy;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  customColumns?: ColumnConfig[];
  autoFix?: CombinedAutoFixOptions;
}) {
  const {
    requestId,
    mode,
    targetFileId,
    files,
    start,
    count,
    search,
    columnFilters,
    applyRules,
    globalStrategy,
    overrides,
    wrapupMap,
    customColumns,
    autoFix,
  } = params;

  activeCombinerPreviewReqId = requestId;
  const q = search.trim().toLowerCase();
  const activeColFilters: Array<{ colIdx: number; valuesSet?: Set<string>; textNeedle?: string }> = [];
  if (columnFilters) {
    for (const [k, v] of Object.entries(columnFilters)) {
      const idx = Number(k);
      if (!Number.isInteger(idx) || idx < 0) continue;
      if (Array.isArray(v)) {
        const cleaned = v
          .map((item) => (typeof item === 'string' ? item.trim().toLowerCase() : ''))
          .filter((item) => item !== '');
        if (cleaned.length > 0) {
          activeColFilters.push({ colIdx: idx, valuesSet: new Set(cleaned) });
        }
      } else if (typeof v === 'string') {
        const val = v.trim().toLowerCase();
        if (val) {
          activeColFilters.push({ colIdx: idx, textNeedle: val });
        }
      }
    }
  }

  const matchesActiveColFilters = (rowCells: string[]): boolean => {
    for (let fi = 0; fi < activeColFilters.length; fi++) {
      const flt = activeColFilters[fi];
      const rawCell = rowCells[flt.colIdx] ?? '';
      const normCell = rawCell.trim().toLowerCase();
      if (flt.valuesSet) {
        const checkVal = normCell === '' ? '(blank)' : normCell;
        if (!flt.valuesSet.has(checkVal)) return false;
      } else if (flt.textNeedle) {
        if (!normCell.includes(flt.textNeedle)) return false;
      }
    }
    return true;
  };

  if (!files || files.length === 0) {
    self.postMessage({
      type: 'COMBINER_PREVIEW_DATA',
      requestId,
      mode,
      fileId: targetFileId,
      headers: [],
      rows: [],
      totalRows: 0,
      totalFiltered: 0,
    });
    return;
  }

  if (mode === 'file') {
    const fileOrderIdx = files.findIndex((f) => f.id === targetFileId);
    const targetInput = fileOrderIdx >= 0 ? files[fileOrderIdx] : files[0];
    const fileOrder = fileOrderIdx >= 0 ? fileOrderIdx + 1 : 1;
    const meta = await ensureCombinerFileIndexed(targetInput.id, targetInput.file);
    if (requestId !== activeCombinerPreviewReqId) return;

    const cols: ColumnConfig[] = applyRules
      ? createColumnsFromSamples(meta.headers, meta.sampleRows, meta.fileName)
      : meta.headers.map((name, index) => ({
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
    const timeCtx = buildTimeRuleContext(cols);
    const outHeaders = cols.map((c) => c.name);

    if (!q) {
      const slice = await readCombinerFileSlice(meta, targetInput.file, start, count);
      if (requestId !== activeCombinerPreviewReqId) return;

      const rows: CombinerPreviewRow[] = slice.map((item) => {
        const ov = overrides ? overrides[`${targetInput.id}:${item.rowIndex}`] : undefined;
        const raw = ov ? applyRowOverride(item.data, ov) : item.data;
        const { cells, hasError } = toPreviewCells(
          raw,
          cols,
          applyRules,
          globalStrategy,
          timeCtx,
          wrapupMap,
          autoFix
        );
        return {
          globalIndex: item.rowIndex,
          fileId: targetInput.id,
          fileName: meta.fileName,
          fileOrder,
          rowIndex: item.rowIndex,
          cells,
          hasError,
        };
      });

      self.postMessage({
        type: 'COMBINER_PREVIEW_DATA',
        requestId,
        mode: 'file',
        fileId: targetInput.id,
        headers: outHeaders,
        columns: cols,
        rows,
        totalRows: meta.rowCount,
        totalFiltered: meta.rowCount,
        minDate: meta.minDate ?? null,
        maxDate: meta.maxDate ?? null,
      });
      return;
    }

    const rows: CombinerPreviewRow[] = [];
    let matched = 0;
    const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);

    if (meta.ext !== 'csv') {
      const ex = await ensureExcelLoadedForCombinerPreview(meta.id, targetInput.file);
      const hasMsisdn = ex.msisdnColIndex >= 0;
      const useFastValidList = Boolean(ex.validRowIndices && !hasOverrides);
      const iterTotal = useFastValidList ? ex.validRowIndices!.length : ex.rawRowCount;
      const scratch = new Array<string>(ex.colCount);

      for (let r = 0; r < iterTotal; r++) {
        if (requestId !== activeCombinerPreviewReqId) return;
        const physIdx = useFastValidList ? ex.validRowIndices![r] : r;
        const sRow = ex.dense[ex.startRow + physIdx];
        if (!sRow) continue;
        for (let c = 0; c < ex.colCount; c++) {
          scratch[c] = cellToRawString(sRow[ex.startCol + c]);
        }
        const ov = hasOverrides ? overrides![`${targetInput.id}:${physIdx}`] : undefined;
        const row = ov ? applyRowOverride(scratch, ov) : scratch;
        if (hasMsisdn && !useFastValidList && !isValidMsisdn(row[ex.msisdnColIndex])) {
          continue;
        }
        let hit = false;
        for (let c = 0; c < row.length; c++) {
          if ((row[c] ?? '').toLowerCase().includes(q)) {
            hit = true;
            break;
          }
        }
        if (!hit) continue;
        if (matched >= start && rows.length < count) {
          const { cells, hasError } = toPreviewCells(
            row,
            cols,
            applyRules,
            globalStrategy,
            timeCtx,
            wrapupMap,
            autoFix
          );
          rows.push({
            globalIndex: physIdx,
            fileId: targetInput.id,
            fileName: meta.fileName,
            fileOrder,
            rowIndex: physIdx,
            cells,
            hasError,
          });
        }
        matched++;
      }
    } else {
      const decoder = new TextDecoder('utf-8');
      let byteOffset = meta.headerEndByte;
      let leftover = '';
      let rIdx = 0;
      const CHUNK = 16 * 1024 * 1024;
      const colCount = meta.headers.length;
      const hasMsisdn = meta.msisdnColIndex >= 0;
      const scratch = new Array<string>(colCount);

      const handleSearchRange = (text: string, lineStart: number, lineEnd: number) => {
        let trimmedEnd = lineEnd;
        if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
        if (trimmedEnd <= lineStart) return;
        const curPhys = rIdx++;
        const ov = hasOverrides ? overrides![`${targetInput.id}:${curPhys}`] : undefined;
        splitCsvLineRangeInto(text, lineStart, trimmedEnd, meta.delimiter, colCount, scratch);
        const row = ov ? applyRowOverride(scratch, ov) : scratch;
        if (hasMsisdn && !isValidMsisdn(row[meta.msisdnColIndex])) {
          return;
        }
        let hit = false;
        for (let c = 0; c < row.length; c++) {
          if ((row[c] ?? '').toLowerCase().includes(q)) {
            hit = true;
            break;
          }
        }
        if (!hit) return;
        if (matched >= start && rows.length < count) {
          const { cells, hasError } = toPreviewCells(
            row,
            cols,
            applyRules,
            globalStrategy,
            timeCtx,
            wrapupMap,
            autoFix
          );
          rows.push({
            globalIndex: curPhys,
            fileId: targetInput.id,
            fileName: meta.fileName,
            fileOrder,
            rowIndex: curPhys,
            cells,
            hasError,
          });
        }
        matched++;
      };

      while (byteOffset < targetInput.file.size) {
        if (requestId !== activeCombinerPreviewReqId) return;
        const end = Math.min(targetInput.file.size, byteOffset + CHUNK);
        const buf = await targetInput.file.slice(byteOffset, end).arrayBuffer();
        if (requestId !== activeCombinerPreviewReqId) return;
        const text = leftover + decoder.decode(buf, { stream: end < targetInput.file.size });
        let pos = 0;
        while (pos < text.length) {
          const nl = text.indexOf('\n', pos);
          if (nl === -1) break;
          handleSearchRange(text, pos, nl);
          pos = nl + 1;
        }
        if (end < targetInput.file.size) {
          leftover = text.slice(pos);
        } else {
          leftover = '';
          if (pos < text.length) handleSearchRange(text, pos, text.length);
        }
        byteOffset = end;
      }
      if (leftover) handleSearchRange(leftover, 0, leftover.length);
    }

    if (requestId !== activeCombinerPreviewReqId) return;
    self.postMessage({
      type: 'COMBINER_PREVIEW_DATA',
      requestId,
      mode: 'file',
      fileId: targetInput.id,
      headers: outHeaders,
      columns: cols,
      rows,
      totalRows: meta.rowCount,
      totalFiltered: matched,
      minDate: meta.minDate ?? null,
      maxDate: meta.maxDate ?? null,
    });
    return;
  }

  // COMBINED PREVIEW MODE: Sorted ascending by datetime & deduplicated across all files
  const metas: CachedCombinerFileIndex[] = [];
  for (let f = 0; f < files.length; f++) {
    try {
      const m = await ensureCombinerFileIndexed(files[f].id, files[f].file);
      if (requestId !== activeCombinerPreviewReqId) return;
      metas.push(m);
    } catch (err) {
      const msg = err instanceof Error ? err.message : 'Unable to read file';
      throw new Error(`[${files[f].file.name}] ${msg}`);
    }
  }

  const filesSig = files
    .map((f) => `${f.id}:${f.file.name}:${f.file.size}:${f.file.lastModified}`)
    .join('|');
  const overridesSig = overrides ? JSON.stringify(overrides) : '';
  const wrapupSig = wrapupMap ? JSON.stringify(wrapupMap) : '';
  const customColsSig = customColumns
    ? customColumns
        .map(
          (c) =>
            `${c.name}:${c.type}:${c.decimalPlaces}:${c.dateFormat}:${c.customDateFormat}:${c.durationFormat}:${c.errorHandling}:${c.currencySymbol ?? ''}`
        )
        .join('|')
    : '';
  const autoFixSig = autoFix
    ? `${autoFix.fixDateFromUniversal ? '1' : '0'}:${autoFix.fixHourFromUniversal ? '1' : '0'}:${autoFix.fixTypeErrors}`
    : '';
  const refLookupSig = getReferenceLookupSig();
  const baseSortSig = `${filesSig}::${applyRules ? '1' : '0'}::${overridesSig}::${wrapupSig}::${autoFixSig}::${refLookupSig}`;
  const planSig = `${baseSortSig}::${globalStrategy}::${customColsSig}`;
  const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);

  if (
    combinedPreviewPlanCache &&
    combinedPreviewPlanCache.baseSortSig === baseSortSig &&
    combinedPreviewPlanCache.sig !== planSig
  ) {
    // Fast-path: formatting rules or global error strategy changed without changing source files/sort/dedup.
    // Recompute column configs cleanly in memory (~1ms) so formatting applies automatically in backend.
    const nextBaseCols = buildMergedUnifiedColumns(
      combinedPreviewPlanCache.unifiedHeaders,
      combinedPreviewPlanCache.alignedFirstSamples,
      metas[0]?.fileName,
      applyRules,
      customColumns
    );
    const nextOutHeaders = nextBaseCols.map((c) => c.name);
    const nextPerFileCols: ColumnConfig[][] = new Array(files.length);
    const nextPerFileTimeCtx: TimeRuleContext[] = new Array(files.length);
    for (let f = 0; f < files.length; f++) {
      const m = metas[f];
      const fileColToUnified = m.headers.map(
        (h) => combinedPreviewPlanCache!.unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
      );
      const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
        nextBaseCols,
        combinedPreviewPlanCache.unifiedHeaders,
        m.fileName,
        fileColToUnified,
        m.sampleRows
      );
      nextPerFileCols[f] = fileColumns;
      nextPerFileTimeCtx[f] = fileTimeCtx!;
    }
    combinedPreviewPlanCache = {
      ...combinedPreviewPlanCache,
      sig: planSig,
      outHeaders: nextOutHeaders,
      baseColumns: nextBaseCols,
      perFileCols: nextPerFileCols,
      perFileTimeCtx: nextPerFileTimeCtx,
    };
  } else if (!combinedPreviewPlanCache || combinedPreviewPlanCache.baseSortSig !== baseSortSig) {
    self.postMessage({
      type: 'COMBINER_PREVIEW_PROGRESS',
      phase: 'Preparing chronological sort & deduplication…',
      percent: 4,
    });

    const rawCollected: string[] = [];
    const rawKeyMap = new Map<string, number>();
    for (const m of metas) {
      for (const h of m.headers) {
        const k = normKey(h) || h.toLowerCase();
        if (!rawKeyMap.has(k)) {
          rawKeyMap.set(k, rawCollected.length);
          rawCollected.push(h);
        }
      }
    }
    const unifiedHeaders = canonicalizeUnifiedHeaders(rawCollected);
    const unifiedKeyMap = new Map<string, number>();
    unifiedHeaders.forEach((h, idx) => {
      registerUnifiedHeaderKey(unifiedKeyMap, h, idx);
    });

    const rawFirstSamples = metas[0]?.sampleRows ?? [];
    const firstFileHeaders = metas[0]?.headers ?? [];
    let alignedFirstSamples = rawFirstSamples;
    if (rawFirstSamples.length > 0 && firstFileHeaders.length > 0) {
      const firstToUnified = firstFileHeaders.map(
        (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
      );
      const totalCols = unifiedHeaders.length;
      alignedFirstSamples = rawFirstSamples.map((row) => {
        const out = new Array<string>(totalCols).fill('');
        for (let c = 0; c < firstToUnified.length; c++) {
          const t = firstToUnified[c];
          if (t >= 0) out[t] = row[c] ?? '';
        }
        return out;
      });
    }

    const baseColumns: ColumnConfig[] = buildMergedUnifiedColumns(
      unifiedHeaders,
      alignedFirstSamples,
      metas[0]?.fileName,
      applyRules,
      customColumns
    );

    const rawSampleValues = new Array<string>(unifiedHeaders.length).fill('');
    for (let c = 0; c < unifiedHeaders.length; c++) {
      for (let r = 0; r < alignedFirstSamples.length; r++) {
        const val = (alignedFirstSamples[r]?.[c] ?? '').trim();
        if (val !== '') {
          rawSampleValues[c] = val;
          break;
        }
      }
    }

    const outHeaders = baseColumns.map((c) => c.name);
    const totalColCount = unifiedHeaders.length;
    const unifiedMsisdnIdx = findMsisdnColIndex(unifiedHeaders);
    const { dtColIndex, dateColIndex } = findCombinerDateTimeCols(unifiedHeaders);
    const perFileCols: ColumnConfig[][] = new Array(files.length);
    const perFileTimeCtx: TimeRuleContext[] = new Array(files.length);

    interface BucketBufState {
      buf: Uint8Array;
      view: DataView;
      off: number;
    }
    const BUCKET_RECS = 8_192;
    const REC_SIZE = 32;
    const bucketActive = new Map<number, BucketBufState>();
    const bucketBlobs = new Map<number, Blob[]>();
    let totalValidScanned = 0;
    let minTs = Infinity;
    let maxTs = -Infinity;

    const flushBucketState = (key: number, st: BucketBufState) => {
      if (st.off === 0) return;
      let arr = bucketBlobs.get(key);
      if (!arr) {
        arr = [];
        bucketBlobs.set(key, arr);
      }
      arr.push(new Blob([st.buf.slice(0, st.off)]));
      st.off = 0;
    };

    const pushPreviewRecord = (
      tsMs: number,
      fileIdx: number,
      flags: number,
      physRowIdx: number,
      byteOff: number,
      byteLen: number,
      h1: number,
      h2: number
    ) => {
      if (Number.isFinite(tsMs)) {
        if (tsMs < minTs) minTs = tsMs;
        if (tsMs > maxTs) maxTs = tsMs;
      }
      const bKey = getChronoBucketKey(tsMs);
      let st = bucketActive.get(bKey);
      if (!st) {
        const buf = new Uint8Array(BUCKET_RECS * REC_SIZE);
        st = { buf, view: new DataView(buf.buffer), off: 0 };
        bucketActive.set(bKey, st);
      } else if (st.off + REC_SIZE > st.buf.byteLength) {
        flushBucketState(bKey, st);
      }
      const o = st.off;
      st.view.setFloat64(o, tsMs, true);
      st.view.setUint16(o + 8, fileIdx, true);
      st.view.setUint16(o + 10, flags, true);
      st.view.setUint32(o + 12, physRowIdx >>> 0, true);
      st.view.setUint32(o + 16, byteOff >>> 0, true);
      st.view.setUint32(o + 20, byteLen >>> 0, true);
      st.view.setUint32(o + 24, h1 >>> 0, true);
      st.view.setUint32(o + 28, h2 >>> 0, true);
      st.off = o + REC_SIZE;
      totalValidScanned++;
    };

    const totalPlanBytes = Math.max(1, files.reduce((s, x) => s + x.file.size, 0));
    let completedPlanBytes = 0;
    let lastEmit = performance.now();
    const decoder = new TextDecoder('utf-8');
    const outDisplay = new Array<string>(totalColCount);
    const aligned = new Array<string>(totalColCount);

    for (let f = 0; f < files.length; f++) {
      if (requestId !== activeCombinerPreviewReqId) return;
      const meta = metas[f];
      const fileInput = files[f];
      const fileColToUnified = meta.headers.map(
        (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
      );
      const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
        baseColumns,
        unifiedHeaders,
        meta.fileName,
        fileColToUnified,
        meta.sampleRows
      );
      perFileCols[f] = fileColumns;
      perFileTimeCtx[f] = fileTimeCtx!;
      const hasMsisdn = meta.msisdnColIndex >= 0;

      if (meta.ext !== 'csv') {
        const ex = await ensureExcelLoadedForCombinerPreview(meta.id, fileInput.file);
        if (requestId !== activeCombinerPreviewReqId) return;
        const useFastValidList = Boolean(ex.validRowIndices && !hasOverrides);
        const iterTotal = useFastValidList ? ex.validRowIndices!.length : ex.rawRowCount;

        for (let r = 0; r < iterTotal; r++) {
          if ((r & 4095) === 0 && requestId !== activeCombinerPreviewReqId) return;
          const physIdx = useFastValidList ? ex.validRowIndices![r] : r;
          const sRow = ex.dense[ex.startRow + physIdx];
          if (!sRow) continue;
          for (let k = 0; k < totalColCount; k++) aligned[k] = '';
          let nonEmpty = false;
          for (let c = 0; c < ex.colCount; c++) {
            const targetIdx = fileColToUnified[c];
            if (targetIdx >= 0) {
              const v = cellToRawString(sRow[ex.startCol + c]);
              if (v !== '') nonEmpty = true;
              aligned[targetIdx] = v;
            }
          }
          if (!nonEmpty) continue;
          const ov = hasOverrides ? overrides![`${meta.id}:${physIdx}`] : undefined;
          const row = ov ? applyRowOverride(aligned, ov) : aligned;
          if (hasMsisdn && unifiedMsisdnIdx >= 0 && !isValidMsisdn(row[unifiedMsisdnIdx])) {
            continue;
          }
          let evalCells: string[];
          if (applyRules) {
            evaluateRowToDisplayArray(
              row,
              fileColumns,
              globalStrategy,
              fileTimeCtx,
              outDisplay,
              wrapupMap,
              autoFix,
              ov
            );
            evalCells = outDisplay;
          } else {
            evalCells = row;
          }
          let tsMs = extractRowTimestampMs(evalCells, dtColIndex, dateColIndex, fileTimeCtx);
          if (!Number.isFinite(tsMs) && applyRules) {
            tsMs = extractRowTimestampMs(row, dtColIndex, dateColIndex, fileTimeCtx);
          }
          const [h1, h2] = hashCellArray64(evalCells);
          pushPreviewRecord(tsMs, f, 0, physIdx, physIdx, 0, h1, h2);
        }
        completedPlanBytes += fileInput.file.size;
      } else {
        const fileColCount = meta.headers.length;
        const srcScratch = new Array<string>(fileColCount);
        let byteOffset = meta.headerEndByte;
        let physRowIdx = 0;
        const CHUNK = 24 * 1024 * 1024;

        while (byteOffset < fileInput.file.size) {
          if (requestId !== activeCombinerPreviewReqId) return;
          const end = Math.min(fileInput.file.size, byteOffset + CHUNK);
          const buf = await fileInput.file.slice(byteOffset, end).arrayBuffer();
          if (requestId !== activeCombinerPreviewReqId) return;
          const bytes = new Uint8Array(buf);
          let scanEnd = bytes.length;
          if (end < fileInput.file.size) {
            const lastNl = bytes.lastIndexOf(10);
            if (lastNl !== -1) scanEnd = lastNl + 1;
          }

          let pos = 0;
          while (pos < scanEnd) {
            const nlPos = bytes.indexOf(10, pos);
            const lineEnd = nlPos !== -1 && nlPos < scanEnd ? nlPos : scanEnd;
            let trimEnd = lineEnd;
            if (trimEnd > pos && bytes[trimEnd - 1] === 13) trimEnd--;

            let hasContent = false;
            for (let i = pos; i < trimEnd; i++) {
              const b = bytes[i];
              if (b !== 32 && b !== 9) {
                hasContent = true;
                break;
              }
            }

            if (hasContent) {
              const curPhys = physRowIdx++;
              const lineText = decoder.decode(bytes.subarray(pos, trimEnd));
              splitCsvLineRangeInto(lineText, 0, lineText.length, meta.delimiter, fileColCount, srcScratch);

              if (!(hasMsisdn && !hasOverrides && !isValidMsisdn(srcScratch[meta.msisdnColIndex]))) {
                for (let k = 0; k < totalColCount; k++) aligned[k] = '';
                for (let c = 0; c < fileColToUnified.length; c++) {
                  const targetIdx = fileColToUnified[c];
                  if (targetIdx >= 0) aligned[targetIdx] = srcScratch[c] ?? '';
                }
                const ov = hasOverrides ? overrides![`${meta.id}:${curPhys}`] : undefined;
                const row = ov ? applyRowOverride(aligned, ov) : aligned;
                if (!(hasMsisdn && hasOverrides && unifiedMsisdnIdx >= 0 && !isValidMsisdn(row[unifiedMsisdnIdx]))) {
                  let evalCells: string[];
                  if (applyRules) {
                    evaluateRowToDisplayArray(
                      row,
                      fileColumns,
                      globalStrategy,
                      fileTimeCtx,
                      outDisplay,
                      wrapupMap,
                      autoFix,
                      ov
                    );
                    evalCells = outDisplay;
                  } else {
                    evalCells = row;
                  }
                  let tsMs = extractRowTimestampMs(evalCells, dtColIndex, dateColIndex, fileTimeCtx);
                  if (!Number.isFinite(tsMs) && applyRules) {
                    tsMs = extractRowTimestampMs(row, dtColIndex, dateColIndex, fileTimeCtx);
                  }
                  const [h1, h2] = hashCellArray64(evalCells);
                  pushPreviewRecord(tsMs, f, 1, curPhys, byteOffset + pos, trimEnd - pos, h1, h2);
                }
              }
            }
            pos = nlPos !== -1 && nlPos < scanEnd ? nlPos + 1 : scanEnd;
          }

          byteOffset += scanEnd;
          const now = performance.now();
          if (now - lastEmit > 85) {
            const pct =
              Math.round((8 + ((completedPlanBytes + byteOffset) / totalPlanBytes) * 56) * 100) / 100;
            self.postMessage({
              type: 'COMBINER_PREVIEW_PROGRESS',
              phase: `Indexing & hashing (${f + 1}/${files.length}): ${meta.fileName}`,
              percent: Math.min(64, pct),
            });
            lastEmit = now;
          }
        }
        completedPlanBytes += fileInput.file.size;
      }
    }

    for (const [k, st] of bucketActive.entries()) {
      flushBucketState(k, st);
    }
    bucketActive.clear();

    const sortedBucketKeys = Array.from(bucketBlobs.keys()).sort((a, b) => a - b);
    const OUT_CHUNK_CAP = 65_536;
    const fileIdxChunks: Uint16Array[] = [];
    const rowIdxChunks: Uint32Array[] = [];
    const offChunks: Uint32Array[] = [];
    const lenChunks: Uint32Array[] = [];
    let curF = new Uint16Array(OUT_CHUNK_CAP);
    let curR = new Uint32Array(OUT_CHUNK_CAP);
    let curO = new Uint32Array(OUT_CHUNK_CAP);
    let curL = new Uint32Array(OUT_CHUNK_CAP);
    let curCount = 0;
    let totalUniqueRows = 0;
    let duplicatesRemoved = 0;
    let processedScanned = 0;

    const pushFinalChunk = () => {
      fileIdxChunks.push(curF.subarray(0, curCount));
      rowIdxChunks.push(curR.subarray(0, curCount));
      offChunks.push(curO.subarray(0, curCount));
      lenChunks.push(curL.subarray(0, curCount));
      curCount = 0;
    };

    interface SortRec {
      tsMs: number;
      fileIdx: number;
      physRowIdx: number;
      byteOff: number;
      byteLen: number;
      hashKey: bigint;
    }

    for (let bi = 0; bi < sortedBucketKeys.length; bi++) {
      if (requestId !== activeCombinerPreviewReqId) return;
      const bKey = sortedBucketKeys[bi];
      const blobs = bucketBlobs.get(bKey) ?? [];
      bucketBlobs.delete(bKey);

      const recs: SortRec[] = [];
      for (let j = 0; j < blobs.length; j++) {
        const arrBuf = await blobs[j].arrayBuffer();
        const view = new DataView(arrBuf);
        for (let o = 0; o + REC_SIZE <= arrBuf.byteLength; o += REC_SIZE) {
          const tsMs = view.getFloat64(o, true);
          const fileIdx = view.getUint16(o + 8, true);
          const physRowIdx = view.getUint32(o + 12, true);
          const byteOff = view.getUint32(o + 16, true);
          const byteLen = view.getUint32(o + 20, true);
          const h1 = view.getUint32(o + 24, true);
          const h2 = view.getUint32(o + 28, true);
          const hashKey = (BigInt(h1) << 32n) | BigInt(h2);
          recs.push({ tsMs, fileIdx, physRowIdx, byteOff, byteLen, hashKey });
        }
      }

      recs.sort((a, b) => {
        const aInf = !Number.isFinite(a.tsMs);
        const bInf = !Number.isFinite(b.tsMs);
        if (aInf !== bInf) return aInf ? 1 : -1;
        if (!aInf && a.tsMs !== b.tsMs) return a.tsMs - b.tsMs;
        if (a.fileIdx !== b.fileIdx) return a.fileIdx - b.fileIdx;
        return a.physRowIdx - b.physRowIdx;
      });

      const seen = new Set<bigint>();
      for (let i = 0; i < recs.length; i++) {
        const rec = recs[i];
        processedScanned++;
        if (seen.has(rec.hashKey)) {
          duplicatesRemoved++;
          continue;
        }
        seen.add(rec.hashKey);
        if (curCount === OUT_CHUNK_CAP) {
          pushFinalChunk();
          curF = new Uint16Array(OUT_CHUNK_CAP);
          curR = new Uint32Array(OUT_CHUNK_CAP);
          curO = new Uint32Array(OUT_CHUNK_CAP);
          curL = new Uint32Array(OUT_CHUNK_CAP);
        }
        curF[curCount] = rec.fileIdx;
        curR[curCount] = rec.physRowIdx;
        curO[curCount] = rec.byteOff;
        curL[curCount] = rec.byteLen;
        curCount++;
        totalUniqueRows++;
      }

      const now = performance.now();
      if (now - lastEmit > 140 || bi === sortedBucketKeys.length - 1) {
        const pct =
          Math.round((65 + (processedScanned / Math.max(1, totalValidScanned)) * 31) * 100) / 100;
        self.postMessage({
          type: 'COMBINER_PREVIEW_PROGRESS',
          phase: `Sorting ascending & deduplicating (${totalUniqueRows.toLocaleString()} unique, ${duplicatesRemoved.toLocaleString()} duplicates removed)…`,
          percent: Math.min(96, pct),
        });
        lastEmit = now;
      }
    }

    if (curCount > 0) pushFinalChunk();

    const fileIdxs = new Uint16Array(totalUniqueRows);
    const rowIndices = new Uint32Array(totalUniqueRows);
    const offsets = new Uint32Array(totalUniqueRows);
    const lens = new Uint32Array(totalUniqueRows);
    let writeOff = 0;
    for (let c = 0; c < fileIdxChunks.length; c++) {
      fileIdxs.set(fileIdxChunks[c], writeOff);
      rowIndices.set(rowIdxChunks[c], writeOff);
      offsets.set(offChunks[c], writeOff);
      lens.set(lenChunks[c], writeOff);
      writeOff += fileIdxChunks[c].length;
    }

    combinedPreviewPlanCache = {
      sig: planSig,
      baseSortSig,
      unifiedHeaders,
      outHeaders,
      unifiedKeyMap,
      alignedFirstSamples,
      rawSampleValues,
      baseColumns,
      perFileCols,
      perFileTimeCtx,
      fileIdxs,
      offsets,
      lens,
      rowIndices,
      totalUniqueRows,
      duplicatesRemoved,
      minDate: Number.isFinite(minTs) ? formatTimestampUtc(minTs) : null,
      maxDate: Number.isFinite(maxTs) ? formatTimestampUtc(maxTs) : null,
      minTimestamp: Number.isFinite(minTs) ? minTs : null,
      maxTimestamp: Number.isFinite(maxTs) ? maxTs : null,
    };
  }

  const plan = combinedPreviewPlanCache!;
  const totalColCount = plan.unifiedHeaders.length;
  const mappingCols = findCombinerMappingCols(plan.outHeaders);
  const fileColToUnifieds = metas.map((m) =>
    m.headers.map((h) => plan.unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1)
  );

  const materializeItem = async (
    gIdx: number,
    fIdx: number,
    rIdx: number,
    off: number,
    len: number,
    preloadedText?: string
  ): Promise<CombinerPreviewRow> => {
    const meta = metas[fIdx];
    const fileColToUnified = fileColToUnifieds[fIdx];
    const aligned = new Array<string>(totalColCount).fill('');

    if (meta.ext !== 'csv') {
      const ex = await ensureExcelLoadedForCombinerPreview(meta.id, files[fIdx].file);
      const sRow = ex.dense[ex.startRow + rIdx];
      if (sRow) {
        for (let c = 0; c < ex.colCount; c++) {
          const t = fileColToUnified[c];
          if (t >= 0) aligned[t] = cellToRawString(sRow[ex.startCol + c]);
        }
      }
    } else {
      const text =
        preloadedText ??
        (await files[fIdx].file.slice(off, off + len).text());
      const src = new Array<string>(meta.headers.length);
      splitCsvLineRangeInto(text, 0, text.length, meta.delimiter, meta.headers.length, src);
      for (let c = 0; c < fileColToUnified.length; c++) {
        const t = fileColToUnified[c];
        if (t >= 0) aligned[t] = src[c] ?? '';
      }
    }

    const ov = hasOverrides ? overrides![`${meta.id}:${rIdx}`] : undefined;
    const raw = ov ? applyRowOverride(aligned, ov) : aligned;
    applyCustomerMappingToRowArrays(raw, mappingCols);
    const { cells, hasError } = toPreviewCells(
      raw,
      plan.perFileCols[fIdx],
      applyRules,
      globalStrategy,
      plan.perFileTimeCtx[fIdx],
      wrapupMap,
      autoFix,
      ov
    );
    return {
      globalIndex: gIdx,
      fileId: meta.id,
      fileName: meta.fileName,
      fileOrder: fIdx + 1,
      rowIndex: rIdx,
      cells,
      hasError,
    };
  };

  if (!q && activeColFilters.length === 0) {
    const pageEnd = Math.min(plan.totalUniqueRows, start + count);
    const pageSlicePromises: (Promise<string> | null)[] = [];
    for (let g = start; g < pageEnd; g++) {
      const fIdx = plan.fileIdxs[g];
      if (metas[fIdx].ext === 'csv') {
        const off = plan.offsets[g];
        const len = plan.lens[g];
        pageSlicePromises.push(files[fIdx].file.slice(off, off + len).text());
      } else {
        pageSlicePromises.push(null);
      }
    }
    const resolvedTexts = await Promise.all(pageSlicePromises.map((p) => p ?? Promise.resolve('')));
    if (requestId !== activeCombinerPreviewReqId) return;

    const rows: CombinerPreviewRow[] = [];
    for (let idx = 0, g = start; g < pageEnd; g++, idx++) {
      const row = await materializeItem(
        g,
        plan.fileIdxs[g],
        plan.rowIndices[g],
        plan.offsets[g],
        plan.lens[g],
        metas[plan.fileIdxs[g]].ext === 'csv' ? resolvedTexts[idx] : undefined
      );
      rows.push(row);
    }

    self.postMessage({
      type: 'COMBINER_PREVIEW_DATA',
      requestId,
      mode: 'combined',
      headers: plan.outHeaders,
      columns: plan.baseColumns,
      rawSamples: plan.rawSampleValues,
      rows,
      totalRows: plan.totalUniqueRows,
      totalFiltered: plan.totalUniqueRows,
      duplicatesRemoved: plan.duplicatesRemoved,
      minDate: plan.minDate,
      maxDate: plan.maxDate,
    });
    return;
  }

  // Chronological deduplicated search across surviving global indices
  const matchedGlobals: number[] = [];
  const perFileOffsets = new Map<number, Map<number, number>>();
  for (let g = 0; g < plan.totalUniqueRows; g++) {
    const fIdx = plan.fileIdxs[g];
    let map = perFileOffsets.get(fIdx);
    if (!map) {
      map = new Map<number, number>();
      perFileOffsets.set(fIdx, map);
    }
    const isCsvFile = metas[fIdx].ext === 'csv';
    map.set(isCsvFile ? plan.offsets[g] : plan.rowIndices[g], g);
  }

  const decoder = new TextDecoder('utf-8');
  const outDisplay = new Array<string>(totalColCount);
  const aligned = new Array<string>(totalColCount);

  for (let f = 0; f < files.length; f++) {
    if (requestId !== activeCombinerPreviewReqId) return;
    const surviveMap = perFileOffsets.get(f);
    if (!surviveMap || surviveMap.size === 0) continue;

    const meta = metas[f];
    const fileColToUnified = fileColToUnifieds[f];
    const fileCols = plan.perFileCols[f];
    const fileTimeCtx = plan.perFileTimeCtx[f];

    if (meta.ext !== 'csv') {
      const ex = await ensureExcelLoadedForCombinerPreview(meta.id, files[f].file);
      for (const [physIdx, gIdx] of surviveMap.entries()) {
        if (requestId !== activeCombinerPreviewReqId) return;
        const sRow = ex.dense[ex.startRow + physIdx];
        if (!sRow) continue;
        for (let k = 0; k < totalColCount; k++) aligned[k] = '';
        for (let c = 0; c < ex.colCount; c++) {
          const t = fileColToUnified[c];
          if (t >= 0) aligned[t] = cellToRawString(sRow[ex.startCol + c]);
        }
        const ov = hasOverrides ? overrides![`${meta.id}:${physIdx}`] : undefined;
        const raw = ov ? applyRowOverride(aligned, ov) : aligned;
        applyCustomerMappingToRowArrays(raw, mappingCols);
        let searchCells: string[];
        if (applyRules) {
          evaluateRowToDisplayArray(
            raw,
            fileCols,
            globalStrategy,
            fileTimeCtx,
            outDisplay,
            wrapupMap,
            autoFix,
            ov
          );
          searchCells = outDisplay;
        } else {
          searchCells = raw;
        }
        let matches = true;
        if (q) {
          matches = false;
          for (let c = 0; c < searchCells.length; c++) {
            if ((searchCells[c] ?? '').toLowerCase().includes(q)) {
              matches = true;
              break;
            }
          }
        }
        if (matches && activeColFilters.length > 0 && !matchesActiveColFilters(searchCells)) {
          matches = false;
        }
        if (matches) {
          matchedGlobals.push(gIdx);
        }
      }
    } else {
      const fileColCount = meta.headers.length;
      const srcScratch = new Array<string>(fileColCount);
      let byteOffset = meta.headerEndByte;
      let physRowIdx = 0;
      const CHUNK = 16 * 1024 * 1024;

      while (byteOffset < files[f].file.size) {
        if (requestId !== activeCombinerPreviewReqId) return;
        const end = Math.min(files[f].file.size, byteOffset + CHUNK);
        const buf = await files[f].file.slice(byteOffset, end).arrayBuffer();
        if (requestId !== activeCombinerPreviewReqId) return;
        const bytes = new Uint8Array(buf);
        let scanEnd = bytes.length;
        if (end < files[f].file.size) {
          const lastNl = bytes.lastIndexOf(10);
          if (lastNl !== -1) scanEnd = lastNl + 1;
        }
        let pos = 0;
        while (pos < scanEnd) {
          const nlPos = bytes.indexOf(10, pos);
          const lineEnd = nlPos !== -1 && nlPos < scanEnd ? nlPos : scanEnd;
          let trimEnd = lineEnd;
          if (trimEnd > pos && bytes[trimEnd - 1] === 13) trimEnd--;
          let hasContent = false;
          for (let i = pos; i < trimEnd; i++) {
            const b = bytes[i];
            if (b !== 32 && b !== 9) {
              hasContent = true;
              break;
            }
          }
          if (hasContent) {
            const curPhys = physRowIdx++;
            const gIdx = surviveMap.get(byteOffset + pos);
            if (gIdx !== undefined) {
              const lineText = decoder.decode(bytes.subarray(pos, trimEnd));
              splitCsvLineRangeInto(lineText, 0, lineText.length, meta.delimiter, fileColCount, srcScratch);
              for (let k = 0; k < totalColCount; k++) aligned[k] = '';
              for (let c = 0; c < fileColToUnified.length; c++) {
                const t = fileColToUnified[c];
                if (t >= 0) aligned[t] = srcScratch[c] ?? '';
              }
              const ov = hasOverrides ? overrides![`${meta.id}:${curPhys}`] : undefined;
              const raw = ov ? applyRowOverride(aligned, ov) : aligned;
              applyCustomerMappingToRowArrays(raw, mappingCols);
              let searchCells: string[];
              if (applyRules) {
                evaluateRowToDisplayArray(
                  raw,
                  fileCols,
                  globalStrategy,
                  fileTimeCtx,
                  outDisplay,
                  wrapupMap,
                  autoFix,
                  ov
                );
                searchCells = outDisplay;
              } else {
                searchCells = raw;
              }
              let matches = true;
              if (q) {
                matches = false;
                for (let c = 0; c < searchCells.length; c++) {
                  if ((searchCells[c] ?? '').toLowerCase().includes(q)) {
                    matches = true;
                    break;
                  }
                }
              }
              if (matches && activeColFilters.length > 0 && !matchesActiveColFilters(searchCells)) {
                matches = false;
              }
              if (matches) {
                matchedGlobals.push(gIdx);
              }
            }
          }
          pos = nlPos !== -1 && nlPos < scanEnd ? nlPos + 1 : scanEnd;
        }
        byteOffset += scanEnd;
      }
    }
    perFileOffsets.delete(f);
  }

  matchedGlobals.sort((a, b) => a - b);
  const pageGlobals = matchedGlobals.slice(start, start + count);
  const rows: CombinerPreviewRow[] = [];
  for (let i = 0; i < pageGlobals.length; i++) {
    const g = pageGlobals[i];
    rows.push(
      await materializeItem(
        g,
        plan.fileIdxs[g],
        plan.rowIndices[g],
        plan.offsets[g],
        plan.lens[g]
      )
    );
  }

  if (requestId !== activeCombinerPreviewReqId) return;
  self.postMessage({
    type: 'COMBINER_PREVIEW_DATA',
    requestId,
    mode: 'combined',
    headers: plan.outHeaders,
    columns: plan.baseColumns,
    rawSamples: plan.rawSampleValues,
    rows,
    totalRows: plan.totalUniqueRows,
    totalFiltered: matchedGlobals.length,
    duplicatesRemoved: plan.duplicatesRemoved,
    minDate: plan.minDate,
    maxDate: plan.maxDate,
  });
}

// ============================================================================
// CUSTOMER MAPPING DATA (Exact pandas groupby + crosstab + DND + ratios engine)
// ============================================================================

interface CustomerMappingStore {
  count: number;
  msisdnNums: Float64Array<ArrayBuffer>;
  msisdnStrs: (string | undefined)[];
  dialed: Uint32Array<ArrayBuffer>;
  ans: Uint32Array<ArrayBuffer>;
  s30: Uint32Array<ArrayBuffer>;
  s30Plus: Uint32Array<ArrayBuffer>;
  s45Plus: Uint32Array<ArrayBuffer>;
  s80Plus: Uint32Array<ArrayBuffer>;
  midnight: Uint32Array<ArrayBuffer>;
  earlyMorning: Uint32Array<ArrayBuffer>;
  morning: Uint32Array<ArrayBuffer>;
  noon: Uint32Array<ArrayBuffer>;
  afternoon: Uint32Array<ArrayBuffer>;
  evening: Uint32Array<ArrayBuffer>;
  night: Uint32Array<ArrayBuffer>;
  notRequiredNow: Uint32Array<ArrayBuffer>;
  disconnectedCall: Uint32Array<ArrayBuffer>;
  neverCallAgain: Uint32Array<ArrayBuffer>;
  outOfArea: Uint32Array<ArrayBuffer>;
  notTargetedCustomer: Uint32Array<ArrayBuffer>;
  lastTalkingDateArr: (string | undefined)[];
  lastTalkingDateMsArr: Float64Array; // NaN = no answered call
  foundMonthCountArr: Uint32Array;
  neverAnswerThreshold: number;
  sortedIndices: Int32Array;
  sortBy: string;
  sortDir: 'asc' | 'desc';
  stats: CustomerMappingSummaryStats;
  // Precomputed flat TypedArray join cache (rebuilt once per ref/build change)
  // Eliminates millions of Map lookups and heap allocations during sort/filter/export.
  joinedValid: boolean;
  joinedStrTable: string[];
  orderCountArr: Float64Array; // NaN = missing/null
  tsOrderArr: Float64Array; // NaN = missing/null
  lifetimeServedArr: Float64Array; // NaN = missing/null
  statusDetailsIdArr: Uint32Array; // index into joinedStrTable (0 = '')
  leadOriginArr: Uint8Array; // 0=External Lead, 1=Regular Lead, 2=Internal Lead, 3=other
  leadMappingIdArr: Uint32Array; // index into joinedStrTable (1 = 'Internal Lead')
  categoryIdArr: Uint32Array; // index into joinedStrTable
  recentCategoryIdArr: Uint32Array; // index into joinedStrTable for cached recent category
  dndIdArr: Uint32Array; // index into joinedStrTable
  recentDial: Uint32Array;
  recentAns: Uint32Array;
  recentMidnight: Uint32Array;
  recentEarlyMorning: Uint32Array;
  recentMorning: Uint32Array;
  recentNoon: Uint32Array;
  recentAfternoon: Uint32Array;
  recentEvening: Uint32Array;
  recentNight: Uint32Array;
  recentS30: Uint32Array;
  recentS30Plus: Uint32Array;
  recentS45Plus: Uint32Array;
  recentS80Plus: Uint32Array;
  totalTalkSec: Float64Array;
  recentTotalTalkSec: Float64Array;
  recentRangeLabel: string | null;
  inputStatusIdArr?: Uint32Array; // 0=blank, 1=__CONFLICT__, >=2=inputStatusStrTable index
  inputStatusStrTable?: string[];
}

const ORIGIN_LABELS: readonly ('allCityCold' | 'mainCohort' | 'notFound')[] = [
  'allCityCold',
  'mainCohort',
  'notFound',
  'mainCohort',
];

function buildStringRankById(table: string[]): Uint32Array {
  const len = table.length;
  const ids = new Int32Array(len);
  for (let i = 0; i < len; i++) ids[i] = i;
  ids.sort((a, b) => {
    const sa = table[a];
    const sb = table[b];
    return sa < sb ? -1 : sa > sb ? 1 : 0;
  });
  const rank = new Uint32Array(len);
  for (let r = 0; r < len; r++) {
    rank[ids[r]] = r;
  }
  return rank;
}

function readCachedJoinedRow(store: CustomerMappingStore, idx: number): {
  orderCount: string;
  tsOrder: string;
  lifetimeServed: number | null;
  customerStatusDetails: string;
  category: string;
  finalDndStatus: string;
  finalLeadMapping: string;
  finalLeadSourceOrigin: 'allCityCold' | 'mainCohort' | 'notFound';
  leadStatusRaw: string;
  leadStatusMatched: boolean;
} {
  if (!store.joinedValid) {
    syncOrderedStatsOnStore(store);
  }
  const oc = store.orderCountArr[idx];
  const ts = store.tsOrderArr[idx];
  const ls = store.lifetimeServedArr[idx];
  const originCode = store.leadOriginArr[idx];
  const origin = ORIGIN_LABELS[originCode] ?? 'notFound';
  const finalLeadMapping = store.joinedStrTable[store.leadMappingIdArr[idx]] ?? 'Internal Lead';
  const leadStatusRaw = originCode === 2 ? '' : finalLeadMapping;
  const leadRes = leadStatusRaw ? resolveLeadStatusCached(leadStatusRaw) : { mapped: '', matched: true };
  return {
    orderCount: Number.isNaN(oc) ? '' : String(oc),
    tsOrder: Number.isNaN(ts) ? '' : String(ts),
    lifetimeServed: Number.isNaN(ls) ? null : ls,
    customerStatusDetails: store.joinedStrTable[store.statusDetailsIdArr[idx]] ?? '',
    category: store.joinedStrTable[store.categoryIdArr[idx]] ?? 'No Answer',
    finalDndStatus: store.joinedStrTable[store.dndIdArr[idx]] ?? 'Non DND',
    finalLeadMapping,
    finalLeadSourceOrigin: origin,
    leadStatusRaw,
    leadStatusMatched: leadStatusRaw ? leadRes.matched : true,
  };
}

let customerMappingCache: CustomerMappingStore | null = null;
let activeCustomerPageReqId = 0;
let streamingCustomerBuckets: MutableCustomerBuckets | null = null;
let pendingRecentRangeConfig: CustomerMappingRecentRangeConfig | null = null;
interface Hash64Shard {
  keysHi: Uint32Array;
  keysLo: Uint32Array;
  mask: number;
  size: number;
  growAt: number;
}

/**
 * Zero-BigInt open-addressed 64-bit hash set backed by flat Uint32Array shards.
 * Avoids V8's 16,777,216-entry Set limit and eliminates boxed BigInt GC overhead
 * across 50-60 files x ~800K rows (~48M rows).
 */
class ShardedHash64Set {
  private shards: Hash64Shard[];
  private shardMask: number;

  constructor(shardCount = 16, initialShardCap = 16_384) {
    this.shardMask = shardCount - 1;
    this.shards = new Array<Hash64Shard>(shardCount);
    for (let i = 0; i < shardCount; i++) {
      this.shards[i] = {
        keysHi: new Uint32Array(initialShardCap),
        keysLo: new Uint32Array(initialShardCap),
        mask: initialShardCap - 1,
        size: 0,
        growAt: Math.floor(initialShardCap * 0.68),
      };
    }
  }

  private growShard(s: Hash64Shard): void {
    const oldHi = s.keysHi;
    const oldLo = s.keysLo;
    const oldCap = oldHi.length;
    const nextCap = oldCap * 2;
    const nextHi = new Uint32Array(nextCap);
    const nextLo = new Uint32Array(nextCap);
    const nextMask = nextCap - 1;
    for (let i = 0; i < oldCap; i++) {
      const hi = oldHi[i];
      const lo = oldLo[i];
      if (hi === 0 && lo === 0) continue;
      let idx = (lo ^ Math.imul(hi, 0x9e3779b1)) & nextMask;
      while (nextHi[idx] !== 0 || nextLo[idx] !== 0) {
        idx = (idx + 1) & nextMask;
      }
      nextHi[idx] = hi;
      nextLo[idx] = lo;
    }
    s.keysHi = nextHi;
    s.keysLo = nextLo;
    s.mask = nextMask;
    s.growAt = Math.floor(nextCap * 0.68);
  }

  /** Returns true if inserted (new), false if already present (duplicate). */
  add(rawHi: number, rawLo: number): boolean {
    const hi = rawHi >>> 0;
    let lo = rawLo >>> 0;
    if (hi === 0 && lo === 0) lo = 1;
    const shardIdx = (hi >>> 24) & this.shardMask;
    const s = this.shards[shardIdx];
    const keysHi = s.keysHi;
    const keysLo = s.keysLo;
    const mask = s.mask;
    let idx = (lo ^ Math.imul(hi, 0x9e3779b1)) & mask;
    while (true) {
      const curHi = keysHi[idx];
      const curLo = keysLo[idx];
      if (curHi === 0 && curLo === 0) {
        keysHi[idx] = hi;
        keysLo[idx] = lo;
        s.size++;
        if (s.size >= s.growAt) this.growShard(s);
        return true;
      }
      if (curHi === hi && curLo === lo) {
        return false;
      }
      idx = (idx + 1) & mask;
    }
  }
}

let streamingDuplicateState: { seen: ShardedHash64Set; duplicateRows: number } | null = null;

interface CustomerRowHashCollector {
  seen: ShardedHash64Set;
  uniquePairs: number[];
  duplicates: number;
}

interface ReferenceFileLookup {
  role: ReferenceFileRole;
  fileName: string;
  fileSize: number;
  sheetName?: string;
  columnCount?: number;
  msisdnHeader: string;
  detectedColumns: string[];
  totalRows: number;
  uniqueMsisdns: number;
  strTable: string[];
  strToId: Map<string, number>;
  seenNums: Set<number>;
  seenStrs: Set<string>;
  hasOrderCountCol: boolean;
  orderCountNums: Map<number, number>;
  orderCountStrs: Map<string, number>;
  hasTsOrderCol: boolean;
  tsOrderNums: Map<number, number>;
  tsOrderStrs: Map<string, number>;
  hasLifetimeServedCol: boolean;
  lifetimeServedNums: Map<number, number>;
  lifetimeServedStrs: Map<string, number>;
  hasStatusDetailsCol: boolean;
  statusDetailsNums: Map<number, number>;
  statusDetailsStrs: Map<string, number>;
  hasLeadStatusCol: boolean;
  leadStatusNums: Map<number, number>;
  leadStatusStrs: Map<string, number>;
  hasLeadSourceCol: boolean;
  leadSourceNums: Map<number, number>;
  leadSourceStrs: Map<string, number>;
  hasDndStatusCol: boolean;
  dndStatusNums: Map<number, number>;
  dndStatusStrs: Map<string, number>;
  leadStatusCounts: Map<string, number>;
  orderCountHeader?: string;
  tsOrderHeader?: string;
  lifetimeServedHeader?: string;
  statusDetailsHeader?: string;
  leadSourceHeader?: string;
  orderCountNonNullCount: number;
  tsOrderNonNullCount: number;
  onlyTelesalesMonthlyNums: Map<string, number>;
  onlyTelesalesMonthlyStrs: Map<string, number>;
  onlyTelesalesAllNums: Map<number, number>;
  onlyTelesalesAllStrs: Map<string, number>;
}

const referenceLookups: Record<ReferenceFileRole, ReferenceFileLookup | null> = {
  ordered: null,
  mainCohort: null,
  allCityCold: null,
  metabaseDnd: null,
  kamTagged: null,
  manualExclude: null,
  only_telesales_and_kam_order: null,
};

let activeCustomLeadStatusMap: LeadStatusMapping = {};
let resolvedLeadStatusCache = new Map<string, { mapped: string; matched: boolean }>();

function clearLeadStatusResolveCache() {
  resolvedLeadStatusCache = new Map();
}

function resolveLeadStatusCached(raw: string): { mapped: string; matched: boolean } {
  if (!raw) return { mapped: '', matched: true };
  const cached = resolvedLeadStatusCache.get(raw);
  if (cached) return cached;
  const { group } = resolveLeadStatusGroup(raw, activeCustomLeadStatusMap);
  const res = group
    ? { mapped: group, matched: true }
    : { mapped: raw, matched: false };
  if (resolvedLeadStatusCache.size < 20_000) {
    resolvedLeadStatusCache.set(raw, res);
  }
  return res;
}

interface CombinerMappingCols {
  msisdnIdx: number;
  leadStatusIdxs: number[];
  finalIdxs: number[];
}

function findCombinerMappingCols(headers: string[]): CombinerMappingCols {
  let msisdnIdx = -1;
  const leadStatusIdxs: number[] = [];
  const finalIdxs: number[] = [];
  for (let i = 0; i < headers.length; i++) {
    const k = normKey(headers[i]);
    const lower = headers[i].trim().toLowerCase();
    if (
      msisdnIdx < 0 &&
      (k === 'msisdn' || k === 'phonenumber' || k === 'mobile' || k === 'phone' || k === 'contactnumber')
    ) {
      msisdnIdx = i;
    } else if (
      k === 'leadstatus' ||
      k === 'customerstatusdetails' ||
      k === 'finalcustomerstatus' ||
      k === 'customerstatus' ||
      lower === 'lead_status' ||
      lower === 'lead status' ||
      lower === 'customer_status_details' ||
      lower === 'customer status details' ||
      lower === 'customer_status' ||
      lower === 'customer status' ||
      lower === 'final_customer_status' ||
      lower === 'final customer status'
    ) {
      leadStatusIdxs.push(i);
    } else if (
      k === 'final' ||
      k === 'finalclassification' ||
      k === 'finalcustomerclassification' ||
      k === 'customerclassification' ||
      lower === 'final' ||
      lower === 'final classification' ||
      lower === 'final_classification' ||
      lower === 'final customer classification' ||
      lower === 'final_customer_classification' ||
      lower === 'customer classification' ||
      lower === 'customer_classification'
    ) {
      finalIdxs.push(i);
    }
  }
  return { msisdnIdx, leadStatusIdxs, finalIdxs };
}

function getReferenceLookupSig(): string {
  const acc = referenceLookups.allCityCold;
  const mc = referenceLookups.mainCohort;
  const accSig = acc ? `${acc.fileName}:${acc.fileSize}:${acc.uniqueMsisdns}` : '';
  const mcSig = mc ? `${mc.fileName}:${mc.fileSize}:${mc.uniqueMsisdns}` : '';
  return `${accSig}|${mcSig}`;
}

function resolvePriorityLeadStatusForMsisdn(rawMsisdn: string): {
  inRef: boolean;
  source: 'allCityCold' | 'mainCohort' | 'none';
  status: string;
} {
  const accRef = referenceLookups.allCityCold;
  const mcRef = referenceLookups.mainCohort;
  if (!accRef && !mcRef) return { inRef: false, source: 'none', status: '' };

  const norm = normalizeJoinMsisdn(rawMsisdn);
  const keys = { num: norm.numKey, str: norm.strKey, tail: norm.tail10NumKey };
  if (keys.num === null && keys.str === null) {
    return { inRef: false, source: 'none', status: 'Created=0' };
  }

  // Priority 1: All City Cold (Lead Source). If MSISDN exists in All City Cold, strictly drop Main Cohort.
  if (accRef !== null && hasMsisdnInRef(accRef, keys)) {
    let coldLeadSource = '';
    if (accRef.hasLeadSourceCol) {
      coldLeadSource = lookupRefString(accRef, accRef.leadSourceNums, accRef.leadSourceStrs, keys);
    }
    if ((!coldLeadSource || isNullLikeValue(coldLeadSource)) && accRef.hasLeadStatusCol) {
      coldLeadSource = lookupRefString(accRef, accRef.leadStatusNums, accRef.leadStatusStrs, keys);
    }
    if ((!coldLeadSource || isNullLikeValue(coldLeadSource)) && accRef.hasStatusDetailsCol) {
      coldLeadSource = lookupRefString(accRef, accRef.statusDetailsNums, accRef.statusDetailsStrs, keys);
    }
    const cleanCold = coldLeadSource.trim();
    return {
      inRef: true,
      source: 'allCityCold',
      status:
        cleanCold && !isNullLikeValue(cleanCold)
          ? canonicalizeCohortOrCreateZeroStatus(cleanCold)
          : 'Created=0',
    };
  }

  // Priority 2: Main Cohort (Customer Status Details fallback when MSISDN is NOT in All City Cold).
  if (mcRef !== null && hasMsisdnInRef(mcRef, keys)) {
    let mcStatusDetails = '';
    let mcLeadSource = '';
    if (mcRef.hasStatusDetailsCol) {
      mcStatusDetails = lookupRefString(mcRef, mcRef.statusDetailsNums, mcRef.statusDetailsStrs, keys);
    }
    if (mcRef.hasLeadSourceCol) {
      mcLeadSource = lookupRefString(mcRef, mcRef.leadSourceNums, mcRef.leadSourceStrs, keys);
    }
    if ((!mcLeadSource || isNullLikeValue(mcLeadSource)) && mcRef.hasLeadStatusCol) {
      mcLeadSource = lookupRefString(mcRef, mcRef.leadStatusNums, mcRef.leadStatusStrs, keys);
    }
    const cleanMcStatus = mcStatusDetails.trim();
    const cleanMcLead = mcLeadSource.trim();
    if (cleanMcStatus && !isNullLikeValue(cleanMcStatus)) {
      return {
        inRef: true,
        source: 'mainCohort',
        status: canonicalizeCohortOrCreateZeroStatus(cleanMcStatus),
      };
    }
    if (cleanMcLead && !isNullLikeValue(cleanMcLead)) {
      return {
        inRef: true,
        source: 'mainCohort',
        status: canonicalizeCohortOrCreateZeroStatus(cleanMcLead),
      };
    }
    return { inRef: true, source: 'mainCohort', status: 'Created=0' };
  }

  return { inRef: false, source: 'none', status: 'Created=0' };
}

function applyCustomerMappingToRowArrays(
  row: string[],
  cols: CombinerMappingCols
): void {
  if (cols.leadStatusIdxs.length === 0 && cols.finalIdxs.length === 0) return;

  const hasMappingRef =
    referenceLookups.allCityCold !== null || referenceLookups.mainCohort !== null;

  if (cols.leadStatusIdxs.length === 0) {
    if (hasMappingRef && cols.msisdnIdx >= 0) {
      const resolved = resolvePriorityLeadStatusForMsisdn(row[cols.msisdnIdx] ?? '');
      const classified = computeFinalCustomerStatusCategory(resolved.status);
      for (let i = 0; i < cols.finalIdxs.length; i++) {
        row[cols.finalIdxs[i]] = classified;
      }
    }
    return;
  }

  const existingStatuses: string[] = [];
  for (let i = 0; i < cols.leadStatusIdxs.length; i++) {
    existingStatuses.push(row[cols.leadStatusIdxs[i]] ?? '');
  }

  const canLookup = hasMappingRef && cols.msisdnIdx >= 0;
  let cachedLookup: ReturnType<typeof resolvePriorityLeadStatusForMsisdn> | null = null;
  const getLookup = () => {
    if (!cachedLookup) {
      cachedLookup = resolvePriorityLeadStatusForMsisdn(row[cols.msisdnIdx] ?? '');
    }
    return cachedLookup;
  };
  const outcome = resolveSharedFinalCustomerStatus({
    existingStatuses,
    hasMappedLookup: canLookup,
    lookupAllCityCold: canLookup
      ? () => {
          const r = getLookup();
          return r.source === 'allCityCold'
            ? { found: true, status: r.status }
            : { found: false, status: '' };
        }
      : undefined,
    lookupMainCohort: canLookup
      ? () => {
          const r = getLookup();
          return r.source === 'mainCohort'
            ? { found: true, status: r.status }
            : { found: false, status: '' };
        }
      : undefined,
    fallback: 'Created=0',
  });

  const hasAnyNonBlankInput = existingStatuses.some((s) => {
    const t = s.trim();
    return Boolean(t && !isNullLikeValue(t));
  });
  const effectiveLeadStatus =
    canLookup || hasAnyNonBlankInput || outcome.origin !== 'fallback' ? outcome.status : '';

  if (effectiveLeadStatus) {
    for (let i = 0; i < cols.leadStatusIdxs.length; i++) {
      row[cols.leadStatusIdxs[i]] = effectiveLeadStatus;
    }
  }

  if (cols.finalIdxs.length > 0) {
    const classified = computeFinalCustomerStatusCategory(effectiveLeadStatus);
    for (let i = 0; i < cols.finalIdxs.length; i++) {
      row[cols.finalIdxs[i]] = classified;
    }
  }
}

function buildSharedCustomerStatusLookupPayload(): {
  entries: Array<[number, string]>;
  allCityColdEntries: Array<[number, string]>;
  allCityColdCount: number;
  mainCohortCount: number;
  sourceLabel: string;
} {
  const accRef = referenceLookups.allCityCold;
  const mcRef = referenceLookups.mainCohort;
  if (!accRef && !mcRef) {
    return {
      entries: [],
      allCityColdEntries: [],
      allCityColdCount: 0,
      mainCohortCount: 0,
      sourceLabel: '',
    };
  }

  const map = new Map<number, string>();
  const accMap = new Map<number, string>();
  let allCityColdCount = 0;
  let mainCohortCount = 0;

  // Priority 1: All City Cold (Lead Source). Always claim MSISDN even if blank -> 'Created=0'.
  if (accRef) {
    const addAccKey = (rawKey: number | string) => {
      const mInt = normalizeValidMsisdn(rawKey);
      if (mInt === null) return;
      const norm = normalizeJoinMsisdn(String(rawKey));
      const keys = { num: norm.numKey, str: norm.strKey, tail: norm.tail10NumKey };
      let val = '';
      if (accRef.hasLeadSourceCol) {
        val = lookupRefString(accRef, accRef.leadSourceNums, accRef.leadSourceStrs, keys);
      }
      if ((!val || isNullLikeValue(val)) && accRef.hasLeadStatusCol) {
        val = lookupRefString(accRef, accRef.leadStatusNums, accRef.leadStatusStrs, keys);
      }
      if ((!val || isNullLikeValue(val)) && accRef.hasStatusDetailsCol) {
        val = lookupRefString(accRef, accRef.statusDetailsNums, accRef.statusDetailsStrs, keys);
      }
      const clean = val.trim();
      const resolved =
        clean && !isNullLikeValue(clean)
          ? canonicalizeCohortOrCreateZeroStatus(clean)
          : 'Created=0';
      if (!map.has(mInt)) {
        map.set(mInt, resolved);
        accMap.set(mInt, resolved);
        allCityColdCount++;
      } else if (map.get(mInt) === 'Created=0' && resolved !== 'Created=0') {
        map.set(mInt, resolved);
        accMap.set(mInt, resolved);
      }
    };
    accRef.seenNums.forEach((n) => addAccKey(n));
    accRef.seenStrs.forEach((s) => addAccKey(s));
  }

  // Priority 2: Main Cohort (Customer Status Details fallback when NOT present in All City Cold).
  if (mcRef) {
    const addMcKey = (rawKey: number | string) => {
      const mInt = normalizeValidMsisdn(rawKey);
      if (mInt === null || map.has(mInt)) return;
      const norm = normalizeJoinMsisdn(String(rawKey));
      const keys = { num: norm.numKey, str: norm.strKey, tail: norm.tail10NumKey };
      let statusVal = '';
      let leadVal = '';
      if (mcRef.hasStatusDetailsCol) {
        statusVal = lookupRefString(mcRef, mcRef.statusDetailsNums, mcRef.statusDetailsStrs, keys);
      }
      if (mcRef.hasLeadSourceCol) {
        leadVal = lookupRefString(mcRef, mcRef.leadSourceNums, mcRef.leadSourceStrs, keys);
      }
      if ((!leadVal || isNullLikeValue(leadVal)) && mcRef.hasLeadStatusCol) {
        leadVal = lookupRefString(mcRef, mcRef.leadStatusNums, mcRef.leadStatusStrs, keys);
      }
      const cleanStatus = statusVal.trim();
      const cleanLead = leadVal.trim();
      const resolved =
        cleanStatus && !isNullLikeValue(cleanStatus)
          ? canonicalizeCohortOrCreateZeroStatus(cleanStatus)
          : cleanLead && !isNullLikeValue(cleanLead)
            ? canonicalizeCohortOrCreateZeroStatus(cleanLead)
            : 'Created=0';
      map.set(mInt, resolved);
      mainCohortCount++;
    };
    mcRef.seenNums.forEach((n) => addMcKey(n));
    mcRef.seenStrs.forEach((s) => addMcKey(s));
  }

  const labelParts: string[] = [];
  if (accRef) labelParts.push(accRef.fileName);
  if (mcRef) labelParts.push(mcRef.fileName);

  return {
    entries: Array.from(map.entries()),
    allCityColdEntries: Array.from(accMap.entries()),
    allCityColdCount,
    mainCohortCount,
    sourceLabel: labelParts.join(' + '),
  };
}

function normalizeJoinMsisdn(raw: string): {
  numKey: number | null;
  strKey: string | null;
  tail10NumKey: number | null;
} {
  let s = raw.replace(/[\u200B-\u200D\uFEFF\u00A0]/g, '').trim();
  if (!s) return { numKey: null, strKey: null, tail10NumKey: null };
  s = s.replace(/^['"]+/, '').replace(/['"]+$/, '').trim();
  if (!s) return { numKey: null, strKey: null, tail10NumKey: null };

  if (/^[+-]?\d+(?:\.\d+)?[eE][+-]?\d+$/.test(s)) {
    const numSci = Number(s);
    if (Number.isFinite(numSci) && numSci > 0) {
      s = Math.round(numSci).toFixed(0);
    }
  }

  s = s.replace(/\.0+$/, '');

  const compact = s.replace(/[\s,\-_()+.]/g, '');
  if (!compact) return { numKey: null, strKey: null, tail10NumKey: null };

  if (/^\d+$/.test(compact)) {
    let d = compact;
    if (d.startsWith('0088') && d.length >= 14) d = d.slice(4);
    else if (d.startsWith('880') && d.length >= 13) d = d.slice(3);
    else if (d.startsWith('88') && d.length >= 12) d = d.slice(2);
    while (d.length > 10 && d.charCodeAt(0) === 48) {
      d = d.slice(1);
    }

    let numKey: number | null = null;
    let strKey: string | null = null;
    if (d.length <= 15) {
      const num = Number(d);
      if (Number.isInteger(num) && num > 0) {
        numKey = num;
      } else {
        strKey = d;
      }
    } else {
      strKey = d;
    }

    let tail10NumKey: number | null = null;
    if (compact.length > 10) {
      const tail = compact.slice(-10);
      if (/^1[3-9]\d{8}$/.test(tail)) {
        const tn = Number(tail);
        if (Number.isInteger(tn) && tn > 0 && tn !== numKey) {
          tail10NumKey = tn;
        }
      }
    }
    return { numKey, strKey, tail10NumKey };
  }

  return { numKey: null, strKey: compact, tail10NumKey: null };
}

function getLookupKeysForStoreRow(
  store: CustomerMappingStore,
  idx: number
): { num: number | null; str: string | null; tail: number | null } {
  const numVal = store.msisdnNums[idx];
  if (!Number.isNaN(numVal)) {
    let tail: number | null = null;
    if (numVal >= 8801000000000 && numVal <= 8801999999999) {
      tail = numVal % 10_000_000_000;
    } else if (numVal >= 881000000000 && numVal <= 881999999999) {
      tail = numVal % 10_000_000_000;
    } else if (numVal >= 1000000000 && numVal <= 1999999999) {
      tail = numVal;
    }
    return { num: numVal, str: null, tail };
  }
  const rawStr = store.msisdnStrs[idx] ?? '';
  if (!rawStr) return { num: null, str: null, tail: null };
  const norm = normalizeJoinMsisdn(rawStr);
  return { num: norm.numKey, str: norm.strKey, tail: norm.tail10NumKey };
}

function lookupNumFromRef(
  numMap: Map<number, number>,
  strMap: Map<string, number>,
  keys: { num: number | null; str: string | null; tail: number | null }
): number | undefined {
  if (keys.num !== null) {
    const v = numMap.get(keys.num);
    if (v !== undefined) return v;
    if (keys.tail !== null && keys.tail !== keys.num) {
      const vt = numMap.get(keys.tail);
      if (vt !== undefined) return vt;
    }
  } else if (keys.str !== null) {
    const vs = strMap.get(keys.str);
    if (vs !== undefined) return vs;
    if (keys.tail !== null) {
      const vt = numMap.get(keys.tail);
      if (vt !== undefined) return vt;
    }
  }
  return undefined;
}

function hasMsisdnInRef(
  ref: ReferenceFileLookup,
  keys: { num: number | null; str: string | null; tail: number | null }
): boolean {
  if (keys.num !== null) {
    if (ref.seenNums.has(keys.num)) return true;
    if (keys.tail !== null && keys.tail !== keys.num && ref.seenNums.has(keys.tail)) return true;
  } else if (keys.str !== null) {
    if (ref.seenStrs.has(keys.str)) return true;
    if (keys.tail !== null && ref.seenNums.has(keys.tail)) return true;
  }
  return false;
}

function lookupRefString(
  ref: ReferenceFileLookup,
  numMap: Map<number, number>,
  strMap: Map<string, number>,
  keys: { num: number | null; str: string | null; tail: number | null }
): string {
  const id = lookupNumFromRef(numMap, strMap, keys);
  if (id === undefined || id === 0) return '';
  return ref.strTable[id] ?? '';
}

function normalizeMonthToYYYYMM(raw: string): string {
  if (!raw) return '';
  const s = raw.replace(/[\u200B-\u200D\uFEFF\u00A0]/g, '').trim();
  if (!s) return '';

  // Direct YYYY-MM, YYYY/MM, YYYY.MM, or ISO YYYY-MM-DD / YYYY/MM/DD
  const ymdMatch = s.match(/^(\d{4})[-/.](\d{1,2})(?:[-/.]\d{1,2}(?:[T\s].*)?)?$/);
  if (ymdMatch) {
    const y = Number(ymdMatch[1]);
    const m = Number(ymdMatch[2]);
    if (y >= 1900 && y <= 2100 && m >= 1 && m <= 12) {
      return `${y}-${pad2(m)}`;
    }
    return '';
  }

  // Direct MM-YYYY or MM/YYYY
  const myMatch = s.match(/^(\d{1,2})[-/.](\d{4})$/);
  if (myMatch) {
    const m = Number(myMatch[1]);
    const y = Number(myMatch[2]);
    if (y >= 1900 && y <= 2100 && m >= 1 && m <= 12) {
      return `${y}-${pad2(m)}`;
    }
    return '';
  }

  // Excel serial date (roughly 1982–2119)
  if (/^\d{5}(?:\.\d+)?$/.test(s)) {
    const serial = Number(s);
    if (serial >= 30000 && serial <= 80000) {
      const dt = new Date(Math.round((serial - 25569) * 86400 * 1000));
      if (!isNaN(dt.getTime())) {
        const y = dt.getUTCFullYear();
        const m = dt.getUTCMonth() + 1;
        if (y >= 1900 && y <= 2100) return `${y}-${pad2(m)}`;
      }
    }
    return '';
  }

  const monthsMap: Record<string, string> = {
    jan: '01', january: '01',
    feb: '02', february: '02',
    mar: '03', march: '03',
    apr: '04', april: '04',
    may: '05',
    jun: '06', june: '06',
    jul: '07', july: '07',
    aug: '08', august: '08',
    sep: '09', sept: '09', september: '09',
    oct: '10', october: '10',
    nov: '11', november: '11',
    dec: '12', december: '12',
  };

  // Word-bounded month name with 4-digit or 2-digit year (e.g. Dec-2026, December 2026, Dec-26, 2026-Dec)
  const wordMatch = s.toLowerCase().match(/\b(january|february|march|april|may|june|july|august|september|sept|october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|oct|nov|dec)\b/);
  if (wordMatch) {
    const mm = monthsMap[wordMatch[1]];
    const year4 = s.match(/(?:^|[^0-9])(19\d{2}|20\d{2})(?:[^0-9]|$)/);
    if (year4) {
      return `${year4[1]}-${mm}`;
    }
    const year2 = s.match(/(?:^|[-/\s,])(\d{2})$/) || s.match(/^(\d{2})[-/\s,]/);
    if (year2) {
      const y2 = Number(year2[1]);
      const fullYear = y2 >= 70 ? 1900 + y2 : 2000 + y2;
      return `${fullYear}-${mm}`;
    }
  }

  return '';
}

function getActiveTargetMonthsFromStore(store: CustomerMappingStore): string[] {
  const minYM = normalizeMonthToYYYYMM(store.stats.recentRangeMinDate ?? '');
  const maxYM = normalizeMonthToYYYYMM(store.stats.recentRangeMaxDate ?? '');
  if (!minYM && !maxYM) return [];
  const start = minYM || maxYM;
  const end = maxYM || minYM;
  const [sy, sm] = start.split('-').map(Number);
  const [ey, em] = end.split('-').map(Number);
  if (!sy || !sm || !ey || !em) return [];

  let curY = sy;
  let curM = sm;
  let endY = ey;
  let endM = em;
  if (curY > endY || (curY === endY && curM > endM)) {
    [curY, endY] = [endY, curY];
    [curM, endM] = [endM, curM];
  }

  const months: string[] = [];
  let guard = 0;
  while ((curY < endY || (curY === endY && curM <= endM)) && guard < 240) {
    months.push(`${curY}-${pad2(curM)}`);
    curM++;
    if (curM > 12) {
      curM = 1;
      curY++;
    }
    guard++;
  }
  return months;
}

function lookupNumFromRefMonthly(
  ref: ReferenceFileLookup,
  keys: { num: number | null; str: string | null; tail: number | null },
  yyyymm: string
): number | undefined {
  if (keys.num !== null) {
    const hit = ref.onlyTelesalesMonthlyNums.get(`${keys.num}__${yyyymm}`);
    if (hit !== undefined) return hit;
  }
  if (keys.str !== null) {
    const hit = ref.onlyTelesalesMonthlyStrs.get(`${keys.str}__${yyyymm}`);
    if (hit !== undefined) return hit;
  }
  if (keys.tail !== null) {
    const hit = ref.onlyTelesalesMonthlyNums.get(`${keys.tail}__${yyyymm}`);
    if (hit !== undefined) return hit;
  }
  return undefined;
}

function lookupNumFromRefAllOrders(
  ref: ReferenceFileLookup,
  keys: { num: number | null; str: string | null; tail: number | null }
): number | undefined {
  if (keys.num !== null) {
    const hit = ref.onlyTelesalesAllNums.get(keys.num);
    if (hit !== undefined) return hit;
  }
  if (keys.str !== null) {
    const hit = ref.onlyTelesalesAllStrs.get(keys.str);
    if (hit !== undefined) return hit;
  }
  if (keys.tail !== null) {
    const hit = ref.onlyTelesalesAllNums.get(keys.tail);
    if (hit !== undefined) return hit;
  }
  return undefined;
}

function resolveJoinedFieldsForRow(
  store: CustomerMappingStore,
  idx: number
): {
  orderCount: string;
  orderCountNum: number | null;
  tsOrder: string;
  customerStatusDetails: string;
  category: string;
  finalDndStatus: string;
  leadStatusRaw: string;
  finalLeadMapping: string;
  finalLeadSourceOrigin: 'allCityCold' | 'mainCohort' | 'notFound';
  leadStatusMatched: boolean;
} {
  const dialed = store.dialed[idx];
  const ans = store.ans[idx];
  const ansRatio = dialed > 0 ? Number((ans / dialed).toFixed(6)) : 0;

  const ordRef = referenceLookups.ordered;
  const mcRef = referenceLookups.mainCohort;
  const accRef = referenceLookups.allCityCold;

  const kamOrdRef = referenceLookups.only_telesales_and_kam_order;
  let orderCountNum: number | null = null;
  let tsOrderNum: number | null = null;
  let customerStatusDetails = 'Created=0';
  let mcStatusDetails = '';
  let mcLeadSource = '';
  let coldLeadSource = '';
  let refDndStatus = '';

  const keys = getLookupKeysForStoreRow(store, idx);

  if (kamOrdRef) {
    const activeMonths = getActiveTargetMonthsFromStore(store);
    let tsSum = 0;
    let tsMatched = false;
    for (let m = 0; m < activeMonths.length; m++) {
      const v = lookupNumFromRefMonthly(kamOrdRef, keys, activeMonths[m]);
      if (v !== undefined && v !== null && Number.isFinite(v)) {
        tsSum += v;
        tsMatched = true;
      }
    }
    if (tsMatched) {
      tsOrderNum = tsSum;
    }
    const ordVal = lookupNumFromRefAllOrders(kamOrdRef, keys);
    if (ordVal !== undefined && ordVal !== null && Number.isFinite(ordVal)) {
      orderCountNum = ordVal;
    }
  }

  const hasAnyRef = ordRef !== null || mcRef !== null || accRef !== null || kamOrdRef !== null;
  if (hasAnyRef) {


    // Main Cohort Customer_Status_Details & Lead_Source
    if (mcRef) {
      if (mcRef.hasStatusDetailsCol) {
        mcStatusDetails = lookupRefString(mcRef, mcRef.statusDetailsNums, mcRef.statusDetailsStrs, keys);
      }
      if (mcRef.hasLeadSourceCol) {
        mcLeadSource = lookupRefString(mcRef, mcRef.leadSourceNums, mcRef.leadSourceStrs, keys);
      }
      if ((!mcLeadSource || isNullLikeValue(mcLeadSource)) && mcRef.hasLeadStatusCol) {
        mcLeadSource = lookupRefString(mcRef, mcRef.leadStatusNums, mcRef.leadStatusStrs, keys);
      }
    }

    // All City Cold Lead_Source (fallback per row to Lead_Status / Status_Details for multi-sheet files)
    if (accRef) {
      if (accRef.hasLeadSourceCol) {
        coldLeadSource = lookupRefString(accRef, accRef.leadSourceNums, accRef.leadSourceStrs, keys);
      }
      if ((!coldLeadSource || isNullLikeValue(coldLeadSource)) && accRef.hasLeadStatusCol) {
        coldLeadSource = lookupRefString(accRef, accRef.leadStatusNums, accRef.leadStatusStrs, keys);
      }
      if ((!coldLeadSource || isNullLikeValue(coldLeadSource)) && accRef.hasStatusDetailsCol) {
        coldLeadSource = lookupRefString(accRef, accRef.statusDetailsNums, accRef.statusDetailsStrs, keys);
      }
    }

    const inAllCityCold = accRef !== null && hasMsisdnInRef(accRef, keys);
    const hasPriorityRef = accRef !== null || mcRef !== null;
    const inId = store.inputStatusIdArr?.[idx] ?? 0;
    const inConflict = inId === 1;
    const inVal = inId >= 2 ? (store.inputStatusStrTable?.[inId] ?? '') : '';

    const resolvedOutcome = resolveSharedFinalCustomerStatus({
      existingStatuses: inVal ? [inVal] : [],
      hasConflict: inConflict,
      hasMappedLookup: hasPriorityRef,
      fallback: 'Created=0',
      lookupAllCityCold: accRef !== null
        ? () => {
            if (!inAllCityCold) return { found: false, status: '' };
            const cleanCold = coldLeadSource.trim();
            return {
              found: true,
              status: cleanCold && !isNullLikeValue(cleanCold) ? cleanCold : 'Created=0',
            };
          }
        : undefined,
      lookupMainCohort: mcRef !== null
        ? () => {
            const cleanMcStatus = mcStatusDetails.trim();
            const cleanMcLead = mcLeadSource.trim();
            if (cleanMcStatus && !isNullLikeValue(cleanMcStatus)) {
              return { found: true, status: cleanMcStatus };
            }
            if (cleanMcLead && !isNullLikeValue(cleanMcLead)) {
              return { found: true, status: cleanMcLead };
            }
            return { found: false, status: 'Created=0' };
          }
        : undefined,
    });
    customerStatusDetails = resolvedOutcome.status;

    // DND fallback from reference files
    const dndPriority = [mcRef, ordRef, accRef];
    for (let i = 0; i < dndPriority.length; i++) {
      const ref = dndPriority[i];
      if (!ref || !ref.hasDndStatusCol) continue;
      const s = lookupRefString(ref, ref.dndStatusNums, ref.dndStatusStrs, keys);
      if (s && s.toLowerCase() !== 'non dnd') {
        refDndStatus = s;
        break;
      }
    }
  } else {
    const inId = store.inputStatusIdArr?.[idx] ?? 0;
    if (inId >= 2) {
      const inVal = (store.inputStatusStrTable?.[inId] ?? '').trim();
      if (inVal && !isNullLikeValue(inVal)) {
        customerStatusDetails = canonicalizeCohortOrCreateZeroStatus(inVal);
      }
    }
  }

  const orderCountStr = orderCountNum !== null ? String(orderCountNum) : '';
  const tsOrderStr = tsOrderNum !== null ? String(tsOrderNum) : '';

  const category = computeCustomerLevel(dialed, ans, {
    leadSourceLabel: customerStatusDetails,
  });

  const computedDnd = computeDndStatus(store, idx);
  const finalDndStatus = computedDnd === 'Non DND' && refDndStatus ? refDndStatus : computedDnd;

  // Derive Final_Lead_Mapping directly from the resolved Customer_Status_Details
  const rawFinalLead = normalizeFinalLeadSource(customerStatusDetails);
  const finalLeadMapping = classifyFinalLeadMapping(rawFinalLead);
  const originCode = getFinalLeadMappingOriginCode(finalLeadMapping);
  const finalLeadSourceOrigin: 'allCityCold' | 'mainCohort' | 'notFound' =
    ORIGIN_LABELS[originCode] ?? 'notFound';

  const leadStatusRaw = isInternalCreateZeroStatus(customerStatusDetails) ? '' : rawFinalLead;
  const leadRes = resolveLeadStatusCached(leadStatusRaw);

  return {
    orderCount: orderCountStr,
    orderCountNum,
    tsOrder: tsOrderStr,
    customerStatusDetails,
    category,
    finalDndStatus,
    leadStatusRaw,
    finalLeadMapping,
    finalLeadSourceOrigin,
    leadStatusMatched: leadStatusRaw ? leadRes.matched : true,
  };
}

function collectUniqueLeadStatuses(): UniqueLeadStatusItem[] {
  const agg = new Map<
    string,
    { count: number; sources: Set<'ordered' | 'mainCohort' | 'allCityCold'> }
  >();

  const roles: ('allCityCold' | 'mainCohort' | 'ordered')[] = [
    'allCityCold',
    'mainCohort',
    'ordered',
  ];
  for (const role of roles) {
    const ref = referenceLookups[role];
    if (!ref) continue;
    ref.leadStatusCounts.forEach((cnt, val) => {
      const cleaned = val.trim();
      if (!cleaned) return;
      let entry = agg.get(cleaned);
      if (!entry) {
        entry = { count: 0, sources: new Set() };
        agg.set(cleaned, entry);
      }
      entry.count += cnt;
      entry.sources.add(role);
    });
  }

  const items: UniqueLeadStatusItem[] = [];
  agg.forEach((info, value) => {
    items.push({
      value,
      count: info.count,
      sources: Array.from(info.sources),
    });
  });

  items.sort((a, b) => b.count - a.count || a.value.localeCompare(b.value));
  return items;
}

function countUnmatchedLeadStatuses(items: UniqueLeadStatusItem[]): number {
  let unmatched = 0;
  for (let i = 0; i < items.length; i++) {
    if (!resolveLeadStatusCached(items[i].value).matched) {
      unmatched++;
    }
  }
  return unmatched;
}

function syncOrderedStatsOnStore(store: CustomerMappingStore) {
  const ordRef = referenceLookups.ordered;
  const mcRef = referenceLookups.mainCohort;
  const accRef = referenceLookups.allCityCold;
  const kamOrdRef = referenceLookups.only_telesales_and_kam_order;

  if (ordRef) {
    store.stats.orderedFileName = ordRef.fileName;
    store.stats.orderedJoinHeaders = ordRef.detectedColumns;
    store.stats.orderedTotalRows = ordRef.totalRows;
  } else {
    delete store.stats.orderedFileName;
    delete store.stats.orderedJoinHeaders;
    delete store.stats.orderedTotalRows;
  }

  let orderedMatched = 0;
  let mcMatched = 0;
  let accMatched = 0;

  const leadSourceCounts: CustomerMappingLeadSourceCounts = {
    all: store.count,
    allCityCold: 0,
    mainCohort: 0,
    notFound: 0,
  };

  let neverAnswerCount = 0;
  let neverAnswerFromTimePeriod = 0;
  let finalCallStatus30s = 0;
  let finalCallStatus30Plus = 0;
  let finalCallStatus45Plus = 0;
  let finalCallStatus80Plus = 0;
  let finalCallStatusNoAns = 0;
  let totalTsOrder = 0;
  let totalOrderCount = 0;
  let totalNotRequiredNow = 0;
  let notRequiredNowCustomers = 0;
  let totalDisconnectedCalls = 0;
  let totalS30 = 0;
  let totalS30Plus = 0;
  let totalS45Plus = 0;
  let totalS80Plus = 0;
  let totalMorning = 0;
  let totalNoon = 0;
  let totalEvening = 0;
  let outOfAreaCount = 0;
  let neverCallAgainCount = 0;
  let outOfAreaSum = 0;
  let neverCallAgainSum = 0;
  let outOfAreaUnique = 0;
  let neverCallAgainUnique = 0;
  let notTargetedCustomerSum = 0;
  let notTargetedCustomerUnique = 0;

  // Single-pass breakdown accumulators for Combined Summary tables (no Final Lead summary)
  const timePeriodMap = new Map<string, number>();
  const categoryMap = new Map<string, number>();
  const customerStatusMap = new Map<string, number>();
  const ansRatioBuckets = new Uint32Array(9);
  const ansRatioLabels = [
    '0–20%',
    '21–30%',
    '31–40%',
    '41–50%',
    '51–60%',
    '61–70%',
    '71–80%',
    '81–90%',
    '91–100%',
  ];
  const convRatioBuckets = new Uint32Array(7);
  const convRatioLabels = [
    'Below 0.50%',
    '0.50%\u00A0\u00A0-\u00A0\u00A01.00%',
    '1.00%\u00A0\u00A0-\u00A0\u00A02.00%',
    '2.00%\u00A0\u00A0-\u00A0\u00A03.00%',
    '3.00%\u00A0\u00A0-\u00A0\u00A04.00%',
    '4.00%\u00A0\u00A0-\u00A0\u00A05.00%',
    '5.00%+',
  ];

  const hasRecentSummary = Boolean(store.stats.recentRangeLabel && store.recentDial);
  const rTimePeriodMap = new Map<string, number>();
  const rCategoryMap = new Map<string, number>();
  const rAnsRatioBuckets = new Uint32Array(9);
  let r30s = 0;
  let r30p = 0;
  let r45p = 0;
  let r80p = 0;
  let rNoAns = 0;

  const n = store.count;
  if (store.orderCountArr.length !== n) {
    store.orderCountArr = new Float64Array(n);
    store.tsOrderArr = new Float64Array(n);
    store.lifetimeServedArr = new Float64Array(n);
    store.statusDetailsIdArr = new Uint32Array(n);
    store.leadOriginArr = new Uint8Array(n);
    store.leadMappingIdArr = new Uint32Array(n);
    store.categoryIdArr = new Uint32Array(n);
    store.recentCategoryIdArr = new Uint32Array(n);
    store.dndIdArr = new Uint32Array(n);
  } else if (store.recentCategoryIdArr.length !== n) {
    store.recentCategoryIdArr = new Uint32Array(n);
  }

  const joinedStrTable: string[] = ['', 'Internal Lead', 'Regular Lead', 'External Lead'];
  const joinedStrToId = new Map<string, number>([
    ['', 0],
    ['Internal Lead', 1],
    ['Regular Lead', 2],
    ['External Lead', 3],
  ]);
  const internJoined = (s: string): number => {
    if (!s) return 0;
    const existing = joinedStrToId.get(s);
    if (existing !== undefined) return existing;
    const id = joinedStrTable.length;
    joinedStrTable.push(s);
    joinedStrToId.set(s, id);
    return id;
  };

  const ocArr = store.orderCountArr;
  const tsArr = store.tsOrderArr;
  const lservArr = store.lifetimeServedArr;
  const sdArr = store.statusDetailsIdArr;
  const origArr = store.leadOriginArr;
  const lmArr = store.leadMappingIdArr;
  const catIdArr = store.categoryIdArr;
  const recentCatIdArr = store.recentCategoryIdArr;
  const dndArr = store.dndIdArr;

  const hasAnyRef = ordRef !== null || mcRef !== null || accRef !== null || kamOrdRef !== null;
  const activeTargetMonths = kamOrdRef ? getActiveTargetMonthsFromStore(store) : [];
  const mcHasLifetimeServed = Boolean(
    mcRef && (mcRef.lifetimeServedNums.size > 0 || mcRef.lifetimeServedStrs.size > 0)
  );
  const mcHasStatusDetails = Boolean(mcRef && mcRef.hasStatusDetailsCol);
  const mcHasLeadSource = Boolean(mcRef && mcRef.hasLeadSourceCol);
  const mcHasLeadStatus = Boolean(mcRef && mcRef.hasLeadStatusCol);
  const accHasLeadSource = Boolean(accRef && accRef.hasLeadSourceCol);
  const accHasLeadStatus = Boolean(accRef && accRef.hasLeadStatusCol);
  const accHasStatusDetails = Boolean(accRef && accRef.hasStatusDetailsCol);
  const mcHasDnd = Boolean(mcRef && mcRef.hasDndStatusCol);
  const ordHasDnd = Boolean(ordRef && ordRef.hasDndStatusCol);
  const accHasDnd = Boolean(accRef && accRef.hasDndStatusCol);

  const dialedArr = store.dialed;
  const ansArr = store.ans;
  const msisdnNumsArr = store.msisdnNums;
  const msisdnStrsArr = store.msisdnStrs;

  // Reusable scratch key object eliminates millions of per-row heap allocations
  const rowKeys: { num: number | null; str: string | null; tail: number | null } = {
    num: null,
    str: null,
    tail: null,
  };

  // Per-run memoization caches for low-cardinality label strings
  const cleanStrCache = new Map<string, string>();
  const getCleanNonNull = (raw: string): string => {
    if (!raw) return '';
    const cached = cleanStrCache.get(raw);
    if (cached !== undefined) return cached;
    const t = raw.trim();
    const res = t && !isNullLikeValue(t) ? t : '';
    cleanStrCache.set(raw, res);
    return res;
  };

  const finalLeadCache = new Map<string, { mappedId: number; originCode: 0 | 1 | 2 | 3 }>();
  const zeroServeCache = new Map<string, boolean>();
  const isZeroServeCached = (raw: string): boolean => {
    if (!raw) return false;
    const cached = zeroServeCache.get(raw);
    if (cached !== undefined) return cached;
    const res = isZeroServeColdCohort(raw);
    zeroServeCache.set(raw, res);
    return res;
  };
  const posServedRe = /^(?:[1-9]\d*|20\+|\d+\s*-\s*\d+)\s*served$/i;
  const posServedCache = new Map<string, boolean>();
  const isPosServedCached = (raw: string): boolean => {
    if (!raw) return false;
    const cached = posServedCache.get(raw);
    if (cached !== undefined) return cached;
    const res = posServedRe.test(raw.trim());
    posServedCache.set(raw, res);
    return res;
  };

  const dndStrCache = new Map<string, number>();
  const dndKindCache = new Map<string, 0 | 1 | 2 | 3>();
  const sdIdCache = new Map<string, number>();
  const catIdCache = new Map<string, number>();
  const internCached = (cache: Map<string, number>, s: string): number => {
    if (!s) return 0;
    const c = cache.get(s);
    if (c !== undefined) return c;
    const id = internJoined(s);
    cache.set(s, id);
    return id;
  };

  // Pre-interned Category tier tables eliminate per-customer options objects & string concatenation.
  // Strictly derived into: Regular Lead | Internal Acquisition Lead | External Acquisition Lead
  const noAnswerCatId = internCached(catIdCache, 'No Answer');
  const regularLeadTierIds = [
    noAnswerCatId,
    internCached(catIdCache, 'Ultra Active Regular Lead'),
    internCached(catIdCache, 'High Connected Regular Lead'),
    internCached(catIdCache, 'Steady Connected Regular Lead'),
    internCached(catIdCache, 'Low Connected Regular Lead'),
    internCached(catIdCache, 'Poor Connected Regular Lead'),
  ];
  const internalAcqTierIds = [
    noAnswerCatId,
    internCached(catIdCache, 'Ultra Active Internal Acquisition Lead'),
    internCached(catIdCache, 'High Connected Internal Acquisition Lead'),
    internCached(catIdCache, 'Steady Connected Internal Acquisition Lead'),
    internCached(catIdCache, 'Low Connected Internal Acquisition Lead'),
    internCached(catIdCache, 'Poor Connected Internal Acquisition Lead'),
  ];
  const externalAcqTierIds = [
    noAnswerCatId,
    internCached(catIdCache, 'Ultra Active External Acquisition Lead'),
    internCached(catIdCache, 'High Connected External Acquisition Lead'),
    internCached(catIdCache, 'Steady Connected External Acquisition Lead'),
    internCached(catIdCache, 'Low Connected External Acquisition Lead'),
    internCached(catIdCache, 'Poor Connected External Acquisition Lead'),
  ];
  const noDialCatId = internCached(catIdCache, 'No Dial');
  const catSuffixCodeCache = new Map<string, 0 | 1 | 2>();
  const getCategorySuffixCodeCached = (status: string): 0 | 1 | 2 => {
    const cached = catSuffixCodeCache.get(status);
    if (cached !== undefined) return cached;
    const suffix = deriveCustomerCategorySuffix(status);
    const code: 0 | 1 | 2 =
      suffix === 'Regular Lead' ? 0 : suffix === 'Internal Acquisition Lead' ? 1 : 2;
    catSuffixCodeCache.set(status, code);
    return code;
  };
  const getCategoryIdFast = (
    dialed: number,
    ans: number,
    suffixCode: 0 | 1 | 2
  ): number => {
    if (dialed <= 0 || !Number.isFinite(dialed) || !Number.isFinite(ans)) {
      return noAnswerCatId;
    }
    const safeAns = ans > 0 ? ans : 0;
    const scaled = safeAns * 100;
    let tierIdx: number;
    if (scaled >= 80 * dialed) tierIdx = 1;
    else if (scaled >= 60 * dialed) tierIdx = 2;
    else if (scaled >= 40 * dialed) tierIdx = 3;
    else if (scaled >= 20 * dialed) tierIdx = 4;
    else tierIdx = 5;

    if (suffixCode === 0) return regularLeadTierIds[tierIdx];
    if (suffixCode === 1) return internalAcqTierIds[tierIdx];
    return externalAcqTierIds[tierIdx];
  };
  const categoryIdMap = new Map<number, number>();
  const rCategoryIdMap = new Map<number, number>();

  // Precompute per-unique-input-status Step 1 pass-through values
  // ("0 Served cold".."20+ Served" / Surv variants and "Created=0")
  // and no-ref fallback values (zero heap/regex work inside N-row loop)
  const inStatusArr = store.inputStatusIdArr;
  const inStatusTable = store.inputStatusStrTable;
  const hasPriorityRef = accRef !== null || mcRef !== null;
  const inStatusPreservedRaw: (string | undefined)[] = [];
  const inStatusNoRefRaw: (string | undefined)[] = [];
  if (inStatusArr && inStatusTable && inStatusTable.length > 2) {
    for (let id = 2; id < inStatusTable.length; id++) {
      const raw = (inStatusTable[id] ?? '').trim();
      if (!raw || isNullLikeValue(raw)) continue;
      if (!hasPriorityRef) {
        inStatusNoRefRaw[id] = canonicalizeCohortOrCreateZeroStatus(raw);
      } else if (isExplicitCreateZeroStatus(raw)) {
        inStatusPreservedRaw[id] = 'Created=0';
      } else if (isOldCustomerStatus(raw)) {
        inStatusPreservedRaw[id] = canonicalizeCohortOrCreateZeroStatus(raw);
      }
    }
  }

  for (let i = 0; i < n; i++) {
    let orderCountNum: number | null = null;
    let tsOrderNum: number | null = null;
    let lifetimeServedNum: number | null = null;
    const inId = inStatusArr ? inStatusArr[i] : 0;
    let customerStatusDetails = !hasPriorityRef
      ? (inId >= 2 && inId < inStatusNoRefRaw.length ? inStatusNoRefRaw[inId] : undefined) ?? 'Created=0'
      : 'Created=0';
    let mcStatusDetails = '';
    let mcLeadSource = '';
    let coldLeadSource = '';
    let refDndStatus = '';

    if (hasAnyRef) {
      const numVal = msisdnNumsArr[i];
      if (!Number.isNaN(numVal)) {
        let tail: number | null = null;
        if (numVal >= 8801000000000 && numVal <= 8801999999999) {
          tail = numVal % 10_000_000_000;
        } else if (numVal >= 881000000000 && numVal <= 881999999999) {
          tail = numVal % 10_000_000_000;
        } else if (numVal >= 1000000000 && numVal <= 1999999999) {
          tail = numVal;
        }
        rowKeys.num = numVal;
        rowKeys.str = null;
        rowKeys.tail = tail;
      } else {
        const rawStr = msisdnStrsArr[i] ?? '';
        if (rawStr) {
          const norm = normalizeJoinMsisdn(rawStr);
          rowKeys.num = norm.numKey;
          rowKeys.str = norm.strKey;
          rowKeys.tail = norm.tail10NumKey;
        } else {
          rowKeys.num = null;
          rowKeys.str = null;
          rowKeys.tail = null;
        }
      }

      if (ordRef && hasMsisdnInRef(ordRef, rowKeys)) orderedMatched++;
      if (mcRef && hasMsisdnInRef(mcRef, rowKeys)) mcMatched++;
      if (accRef && hasMsisdnInRef(accRef, rowKeys)) accMatched++;

      // Order_Count & TS_Order: Exclusively from Dedicated Telesales & Campaign Order file
      if (kamOrdRef) {
        if (activeTargetMonths.length > 0) {
          let tsSum = 0;
          let tsMatched = false;
          for (let m = 0; m < activeTargetMonths.length; m++) {
            const v = lookupNumFromRefMonthly(kamOrdRef, rowKeys, activeTargetMonths[m]);
            if (v !== undefined && v !== null && Number.isFinite(v)) {
              tsSum += v;
              tsMatched = true;
            }
          }
          if (tsMatched) {
            tsOrderNum = tsSum;
          }
        }
        const ordVal = lookupNumFromRefAllOrders(kamOrdRef, rowKeys);
        if (ordVal !== undefined && ordVal !== null && Number.isFinite(ordVal)) {
          orderCountNum = ordVal;
        }
      }

      // Lifetime Served: from Main Cohort (Lifetime_Served)
      if (mcHasLifetimeServed) {
        const v = lookupNumFromRef(mcRef!.lifetimeServedNums, mcRef!.lifetimeServedStrs, rowKeys);
        if (v !== undefined) lifetimeServedNum = v;
      }

      if (mcHasStatusDetails) {
        mcStatusDetails = lookupRefString(mcRef!, mcRef!.statusDetailsNums, mcRef!.statusDetailsStrs, rowKeys);
      }
      if (mcHasLeadSource) {
        mcLeadSource = lookupRefString(mcRef!, mcRef!.leadSourceNums, mcRef!.leadSourceStrs, rowKeys);
      }
      if (mcHasLeadStatus && (!mcLeadSource || !getCleanNonNull(mcLeadSource))) {
        mcLeadSource = lookupRefString(mcRef!, mcRef!.leadStatusNums, mcRef!.leadStatusStrs, rowKeys);
      }

      if (accHasLeadSource) {
        coldLeadSource = lookupRefString(accRef!, accRef!.leadSourceNums, accRef!.leadSourceStrs, rowKeys);
      }
      if (accHasLeadStatus && (!coldLeadSource || !getCleanNonNull(coldLeadSource))) {
        coldLeadSource = lookupRefString(accRef!, accRef!.leadStatusNums, accRef!.leadStatusStrs, rowKeys);
      }
      if (accHasStatusDetails && (!coldLeadSource || !getCleanNonNull(coldLeadSource))) {
        coldLeadSource = lookupRefString(accRef!, accRef!.statusDetailsNums, accRef!.statusDetailsStrs, rowKeys);
      }

      if (hasPriorityRef) {
        const preservedStatus =
          inId >= 2 && inId < inStatusPreservedRaw.length ? inStatusPreservedRaw[inId] : undefined;
        if (preservedStatus !== undefined) {
          customerStatusDetails = preservedStatus;
        } else {
          const inAllCityCold = accRef !== null && hasMsisdnInRef(accRef, rowKeys);
          let refStatus = 'Created=0';
          if (inAllCityCold) {
            const cleanCold = coldLeadSource ? getCleanNonNull(coldLeadSource) : '';
            refStatus = cleanCold ? canonicalizeCohortOrCreateZeroStatus(cleanCold) : 'Created=0';
          } else {
            const cleanMcStatus = mcStatusDetails ? getCleanNonNull(mcStatusDetails) : '';
            if (cleanMcStatus) {
              refStatus = canonicalizeCohortOrCreateZeroStatus(cleanMcStatus);
            } else {
              const cleanMcLead = mcLeadSource ? getCleanNonNull(mcLeadSource) : '';
              if (cleanMcLead) {
                refStatus = canonicalizeCohortOrCreateZeroStatus(cleanMcLead);
              }
            }
          }
          customerStatusDetails = refStatus;
        }
      }

      if (mcHasDnd) {
        const s = lookupRefString(mcRef!, mcRef!.dndStatusNums, mcRef!.dndStatusStrs, rowKeys);
        if (s && s.toLowerCase() !== 'non dnd') refDndStatus = s;
      }
      if (!refDndStatus && ordHasDnd) {
        const s = lookupRefString(ordRef!, ordRef!.dndStatusNums, ordRef!.dndStatusStrs, rowKeys);
        if (s && s.toLowerCase() !== 'non dnd') refDndStatus = s;
      }
      if (!refDndStatus && accHasDnd) {
        const s = lookupRefString(accRef!, accRef!.dndStatusNums, accRef!.dndStatusStrs, rowKeys);
        if (s && s.toLowerCase() !== 'non dnd') refDndStatus = s;
      }
    }

    const dialed = dialedArr[i];
    const ans = ansArr[i];

    ocArr[i] = orderCountNum === null ? NaN : orderCountNum;
    tsArr[i] = tsOrderNum === null ? NaN : tsOrderNum;
    lservArr[i] = lifetimeServedNum === null ? NaN : lifetimeServedNum;
    sdArr[i] = internCached(sdIdCache, customerStatusDetails);

    const computedDnd = computeDndStatus(store, i);
    const finalDnd = computedDnd === 'Non DND' && refDndStatus ? refDndStatus : computedDnd;
    dndArr[i] = internCached(dndStrCache, finalDnd);

    // Combined summary aggregations (single pass, zero extra memory)
    if (tsOrderNum !== null && Number.isFinite(tsOrderNum)) {
      totalTsOrder += tsOrderNum;
    }
    if (orderCountNum !== null && Number.isFinite(orderCountNum)) {
      totalOrderCount += orderCountNum;
    }
    totalS30 += store.s30[i];
    totalS30Plus += store.s30Plus[i];
    totalS45Plus += store.s45Plus[i];
    totalS80Plus += store.s80Plus[i];
    totalMorning += store.morning[i];
    totalNoon += store.noon[i];
    totalEvening += store.evening[i];
    totalDisconnectedCalls += store.disconnectedCall[i];
    const nrnCount = store.notRequiredNow[i];
    if (nrnCount > 0) {
      totalNotRequiredNow += nrnCount;
      notRequiredNowCustomers++;
    }
    const ooaVal = store.outOfArea[i];
    if (ooaVal > 0) {
      outOfAreaSum += ooaVal;
      outOfAreaUnique++;
    }
    const ncaVal = store.neverCallAgain[i];
    if (ncaVal > 0) {
      neverCallAgainSum += ncaVal;
      neverCallAgainUnique++;
    }
    const ntgVal = store.notTargetedCustomer[i];
    if (ntgVal > 0) {
      notTargetedCustomerSum += ntgVal;
      notTargetedCustomerUnique++;
    }
    let dndKind = dndKindCache.get(finalDnd);
    if (dndKind === undefined) {
      const dndNorm = finalDnd.trim().toLowerCase().replace(/[\s_-]+/g, '_');
      if (dndNorm === 'never_answer') dndKind = 1;
      else if (dndNorm === 'out_of_area') dndKind = 2;
      else if (dndNorm === 'never_call_again') dndKind = 3;
      else dndKind = 0;
      dndKindCache.set(finalDnd, dndKind);
    }
    if (dndKind === 1) {
      neverAnswerCount++;
    } else if (dndKind === 2) {
      outOfAreaCount++;
    } else if (dndKind === 3) {
      neverCallAgainCount++;
    }
    const fcs = computeFinalCallStatus(store, i);
    if (fcs === '30S') finalCallStatus30s++;
    else if (fcs === '30+ S') finalCallStatus30Plus++;
    else if (fcs === '45+ S') finalCallStatus45Plus++;
    else if (fcs === '80+ S') finalCallStatus80Plus++;
    else finalCallStatusNoAns++;

    // Derive Final_Lead_Mapping directly from the resolved Customer_Status_Details
    // using the existing classification rules (Regular Lead / External Lead / Internal Lead).
    let leadEntry = finalLeadCache.get(customerStatusDetails);
    if (!leadEntry) {
      const rawFinalLead = normalizeFinalLeadSource(customerStatusDetails);
      const mappedFinalLead = classifyFinalLeadMapping(rawFinalLead);
      leadEntry = {
        mappedId: internJoined(mappedFinalLead),
        originCode: getFinalLeadMappingOriginCode(mappedFinalLead),
      };
      finalLeadCache.set(customerStatusDetails, leadEntry);
    }
    const originCode = leadEntry.originCode;
    origArr[i] = originCode;
    lmArr[i] = leadEntry.mappedId;
    if (originCode === 1) {
      leadSourceCounts.mainCohort++;
    } else if (originCode === 0) {
      leadSourceCounts.allCityCold++;
    } else if (originCode === 2) {
      leadSourceCounts.notFound++;
    }

    // Strict Category derivation from resolved Customer_Status_Details:
    // - Regular Lead: "0 Served cold" to "20+ Served" range (incl. legacy Surv/Gold variants)
    // - Internal Acquisition Lead: ONLY when status/fallback is "Created=0" (or empty/legacy Create Zero)
    // - External Acquisition Lead: all remaining statuses
    const catSuffixCode = getCategorySuffixCodeCached(customerStatusDetails);
    const categoryId = getCategoryIdFast(dialed, ans, catSuffixCode);
    catIdArr[i] = categoryId;

    // Breakdown counters (single pass)
    const tpLabel = computeTimePeriodSummary(store, i) || 'Unknown';
    timePeriodMap.set(tpLabel, (timePeriodMap.get(tpLabel) ?? 0) + 1);
    // Source Never Answer directly from time_period enforcing dials > 15 && answer_count == 0
    if (
      ans === 0 &&
      dialed > 15 &&
      (tpLabel.toLowerCase() === 'never answered' || tpLabel.toLowerCase() === 'never answer')
    ) {
      neverAnswerFromTimePeriod++;
    }

    ansRatioBuckets[getAnswerRatioBucketIndex(dialed, ans)]++;

    categoryIdMap.set(categoryId, (categoryIdMap.get(categoryId) ?? 0) + 1);

    if (hasRecentSummary) {
      const rDials = store.recentDial[i] ?? 0;
      const rAns = store.recentAns[i] ?? 0;
      if (rDials > 0) {
        const recentCategoryId = getCategoryIdFast(rDials, rAns, catSuffixCode);
        recentCatIdArr[i] = recentCategoryId;
        rAnsRatioBuckets[getAnswerRatioBucketIndex(rDials, rAns)]++;

        const rTp = computeRecentTimePeriod(store, i);
        if (rTp && rTp !== '-') {
          rTimePeriodMap.set(rTp, (rTimePeriodMap.get(rTp) ?? 0) + 1);
        }

        rCategoryIdMap.set(recentCategoryId, (rCategoryIdMap.get(recentCategoryId) ?? 0) + 1);

        const rFcs = computeRecentFinalCallStatus(store, i);
        if (rFcs === '30S') r30s++;
        else if (rFcs === '30+ S') r30p++;
        else if (rFcs === '45+ S') r45p++;
        else if (rFcs === '80+ S') r80p++;
        else rNoAns++;
      } else {
        recentCatIdArr[i] = noDialCatId;
      }
    }

    const lcr = computeLeadConversionRatio(ans, tsArr[i]);
    if (lcr !== null && Number.isFinite(lcr)) {
      const convPct = lcr * 100;
      if (convPct < 0.5) convRatioBuckets[0]++;
      else if (convPct < 1) convRatioBuckets[1]++;
      else if (convPct < 2) convRatioBuckets[2]++;
      else if (convPct < 3) convRatioBuckets[3]++;
      else if (convPct < 4) convRatioBuckets[4]++;
      else if (convPct < 5) convRatioBuckets[5]++;
      else convRatioBuckets[6]++;
    }

    const csKey = customerStatusDetails.trim() || '(Blank)';
    customerStatusMap.set(csKey, (customerStatusMap.get(csKey) ?? 0) + 1);
  }

  for (const [id, count] of categoryIdMap.entries()) {
    const label = joinedStrTable[id] || 'No Answer';
    categoryMap.set(label, (categoryMap.get(label) ?? 0) + count);
  }
  for (const [id, count] of rCategoryIdMap.entries()) {
    const label = joinedStrTable[id];
    if (label) {
      rCategoryMap.set(label, (rCategoryMap.get(label) ?? 0) + count);
    }
  }

  const getCategorySubPriority = (label: string): number => {
    if (label.endsWith('Regular Lead')) return 0;
    if (label.endsWith('External Acquisition Lead')) return 1;
    if (label.endsWith('Internal Acquisition Lead')) return 2;
    const prio = getCustomerStatusSortPriority(label, activeCustomLeadStatusMap);
    if (prio < 40) return prio + 3;
    return 40;
  };

  const getCategoryTierRank = (label: string): number => {
    if (label.startsWith('Ultra Active')) return 1;
    if (label.startsWith('High Connected')) return 2;
    if (label.startsWith('Steady Connected')) return 3;
    if (label.startsWith('Low Connected')) return 4;
    if (label.startsWith('Poor Connected')) return 5;
    if (label === 'No Answer' || label.startsWith('No Answer')) return 99;
    return 50;
  };

  const getTimePeriodRank = (label: string): number => {
    const idx = TIME_PERIOD_SUMMARY_LABELS.indexOf(
      label as (typeof TIME_PERIOD_SUMMARY_LABELS)[number]
    );
    if (idx >= 0) return idx;
    const lower = label.toLowerCase();
    if (lower.startsWith('midnight')) return 0;
    if (lower.startsWith('early morning')) return 1;
    if (lower.startsWith('morning')) return 2;
    if (lower.startsWith('noon')) return 3;
    if (lower.startsWith('afternoon')) return 4;
    if (lower.startsWith('evening')) return 5;
    if (lower.startsWith('night')) return 6;
    const dialMatch = lower.match(/^(\d+)\s*times?\s*dial/);
    if (dialMatch) return 100 + Number(dialMatch[1]);
    if (lower === 'never answered') return 998;
    return 999;
  };

  const sortTimePeriod = (m: Map<string, number>) =>
    Array.from(m.entries())
      .map(([label, count]) => ({ label, count }))
      .sort((a, b) => getTimePeriodRank(a.label) - getTimePeriodRank(b.label) || b.count - a.count);

  const sortCategory = (m: Map<string, number>) =>
    Array.from(m.entries())
      .map(([label, count]) => ({ label, count }))
      .sort((a, b) => {
        const tierDiff = getCategoryTierRank(a.label) - getCategoryTierRank(b.label);
        if (tierDiff !== 0) return tierDiff;
        const prioDiff = getCategorySubPriority(a.label) - getCategorySubPriority(b.label);
        if (prioDiff !== 0) return prioDiff;
        return b.count - a.count || a.label.localeCompare(b.label);
      });

  const sortCustomerStatus = (m: Map<string, number>) =>
    Array.from(m.entries())
      .map(([label, count]) => ({ label, count }))
      .sort((a, b) => {
        const prioDiff =
          getCustomerStatusSortPriority(a.label, activeCustomLeadStatusMap) -
          getCustomerStatusSortPriority(b.label, activeCustomLeadStatusMap);
        if (prioDiff !== 0) return prioDiff;
        return b.count - a.count || a.label.localeCompare(b.label);
      });

  store.joinedStrTable = joinedStrTable;
  store.joinedValid = true;

  if (ordRef) store.stats.orderedMatchedCount = orderedMatched;
  else delete store.stats.orderedMatchedCount;

  if (mcRef) store.stats.mainCohortMatchedCount = mcMatched;
  else delete store.stats.mainCohortMatchedCount;

  if (accRef) store.stats.allCityColdMatchedCount = accMatched;
  else delete store.stats.allCityColdMatchedCount;

  store.stats.leadSourceCounts = leadSourceCounts;
  store.stats.summary = {
    neverAnswer: neverAnswerFromTimePeriod,
    neverAnswerFromTimePeriod,
    finalCallStatus30s,
    finalCallStatus30Plus,
    finalCallStatus45Plus,
    finalCallStatus80Plus,
    finalCallStatusNoAns,
    totalTsOrder,
    totalNotRequiredNow,
    notRequiredNowCustomers,
    outOfArea: outOfAreaUnique,
    neverCallAgain: neverCallAgainUnique,
    outOfAreaSum,
    neverCallAgainSum,
    outOfAreaUnique,
    neverCallAgainUnique,
    notTargetedCustomer: notTargetedCustomerUnique,
    notTargetedCustomerSum,
    totalS30,
    totalS30Plus,
    totalS45Plus,
    totalS80Plus,
    totalMorning,
    totalNoon,
    totalEvening,
    totalOrderCount,
    totalDisconnectedCalls,
    timePeriodBreakdown: sortTimePeriod(timePeriodMap),
    answerRatioBreakdown: ansRatioLabels.map((label, idx) => ({
      label,
      count: ansRatioBuckets[idx],
    })),
    categoryBreakdown: sortCategory(categoryMap),
    finalCallStatusBreakdown: [
      { label: '30S', count: finalCallStatus30s },
      { label: '30+ S', count: finalCallStatus30Plus },
      { label: '45+ S', count: finalCallStatus45Plus },
      { label: '80+ S', count: finalCallStatus80Plus },
      { label: 'No Ans', count: finalCallStatusNoAns },
    ],
    conversionRatioBreakdown: convRatioLabels.map((label, idx) => ({
      label,
      count: convRatioBuckets[idx],
    })),
    customerStatusBreakdown: sortCustomerStatus(customerStatusMap),
  };

  if (hasRecentSummary) {
    store.stats.recentSummary = {
      neverAnswer: 0,
      finalCallStatus30s: r30s,
      finalCallStatus30Plus: r30p,
      finalCallStatus45Plus: r45p,
      finalCallStatus80Plus: r80p,
      finalCallStatusNoAns: rNoAns,
      totalTsOrder: 0,
      totalNotRequiredNow: 0,
      notRequiredNowCustomers: 0,
      outOfArea: 0,
      neverCallAgain: 0,
      timePeriodBreakdown: sortTimePeriod(rTimePeriodMap),
      answerRatioBreakdown: ansRatioLabels.map((label, idx) => ({
        label,
        count: rAnsRatioBuckets[idx],
      })),
      categoryBreakdown: sortCategory(rCategoryMap),
      finalCallStatusBreakdown: [
        { label: '30S', count: r30s },
        { label: '30+ S', count: r30p },
        { label: '45+ S', count: r45p },
        { label: '80+ S', count: r80p },
        { label: 'No Ans', count: rNoAns },
      ],
    };
  } else {
    delete store.stats.recentSummary;
  }
  const uniques = collectUniqueLeadStatuses();
  store.stats.unmatchedLeadStatusCount = countUnmatchedLeadStatuses(uniques);

  if (
    store.sortBy === 'orderCount' ||
    store.sortBy === 'tsOrder' ||
    store.sortBy === 'category' ||
    store.sortBy === 'recentCategory' ||
    store.sortBy === 'leadConversionRatio' ||
    store.sortBy === 'finalLeadMapping' ||
    store.sortBy === 'finalDndStatus'
  ) {
    const prevSort = store.sortBy;
    store.sortBy = '__unsorted__';
    sortCustomerStore(store, prevSort, store.sortDir);
  }
}

function growUint32(arr: Uint32Array<ArrayBuffer>, newCap: number): Uint32Array<ArrayBuffer> {
  const next = new Uint32Array(newCap);
  next.set(arr);
  return next;
}

function growFloat64(arr: Float64Array<ArrayBuffer>, newCap: number): Float64Array<ArrayBuffer> {
  const next = new Float64Array(newCap);
  next.set(arr);
  return next;
}

function getStoreMsisdnStr(store: CustomerMappingStore, idx: number): string {
  const num = store.msisdnNums[idx];
  return Number.isNaN(num) ? (store.msisdnStrs[idx] ?? '') : String(num);
}

function compareMsisdnStrings(a: string, b: string): number {
  const aDigits = /^\d+$/.test(a);
  const bDigits = /^\d+$/.test(b);
  if (aDigits && bDigits) {
    if (a.length !== b.length) return a.length - b.length;
    return a < b ? -1 : a > b ? 1 : 0;
  }
  return a < b ? -1 : a > b ? 1 : 0;
}

function compareStoreMsisdns(store: CustomerMappingStore, a: number, b: number): number {
  const na = store.msisdnNums[a];
  const nb = store.msisdnNums[b];
  if (!Number.isNaN(na) && !Number.isNaN(nb)) {
    return na < nb ? -1 : na > nb ? 1 : 0;
  }
  return compareMsisdnStrings(getStoreMsisdnStr(store, a), getStoreMsisdnStr(store, b));
}

function computeDndStatus(store: CustomerMappingStore, idx: number): string {
  const a = store.neverCallAgain[idx];
  const b = store.outOfArea[idx];
  if (a + b > 0) {
    return a >= b ? 'Never_Call_Again' : 'Out_Of_Area';
  }
  if (store.ans[idx] === 0 && store.dialed[idx] >= store.neverAnswerThreshold) {
    return 'Never_Answer';
  }
  return 'Non DND';
}

const TIME_PERIOD_SUMMARY_LABELS = [
  'Midnight (0AM-4AM)',
  'Early Morning (5AM-8AM)',
  'Morning (9AM-11AM)',
  'Noon (12PM-2PM)',
  'Afternoon (3PM-5PM)',
  'Evening (6PM-8PM)',
  'Night (9PM-11PM)',
] as const;

function getAnswerRatioBucketIndex(dialed: number, ans: number): number {
  const ansPct = dialed > 0 ? (ans / dialed) * 100 : 0;
  if (ansPct <= 20) return 0;
  if (ansPct <= 30) return 1;
  if (ansPct <= 40) return 2;
  if (ansPct <= 50) return 3;
  if (ansPct <= 60) return 4;
  if (ansPct <= 70) return 5;
  if (ansPct <= 80) return 6;
  if (ansPct <= 90) return 7;
  return 8;
}

function computeTimePeriodFromCounts(
  dialed: number,
  ans: number,
  m: number,
  em: number,
  mo: number,
  n: number,
  af: number,
  ev: number,
  ni: number,
  zeroDialLabel: string
): string {
  if (dialed <= 0) return zeroDialLabel;
  if (ans <= 0) {
    if (dialed > 15) return 'Never answered';
    if (dialed === 1) return '1 time dial but not answered';
    return `${dialed} times dials but not answered`;
  }
  let bestIdx = 0;
  let bestVal = m;
  if (em > bestVal) { bestVal = em; bestIdx = 1; }
  if (mo > bestVal) { bestVal = mo; bestIdx = 2; }
  if (n > bestVal) { bestVal = n; bestIdx = 3; }
  if (af > bestVal) { bestVal = af; bestIdx = 4; }
  if (ev > bestVal) { bestVal = ev; bestIdx = 5; }
  if (ni > bestVal) { bestVal = ni; bestIdx = 6; }
  return TIME_PERIOD_SUMMARY_LABELS[bestIdx] ?? zeroDialLabel;
}

function computeFinalCallStatusFromCounts(
  ans: number,
  c0: number,
  c1: number,
  c2: number,
  c3: number,
  opts: { noAnsLabel: string; preferLongest: boolean }
): string {
  if (ans <= 0) return opts.noAnsLabel;
  if (opts.preferLongest) {
    if (c3 >= c2 && c3 >= c1 && c3 >= c0 && c3 > 0) return '80+ S';
    if (c2 >= c1 && c2 >= c0 && c2 > 0) return '45+ S';
    if (c1 >= c0 && c1 > 0) return '30+ S';
    if (c0 > 0) return '30S';
    return 'No Ans';
  }
  if (c0 >= c1 && c0 >= c2 && c0 >= c3) return '30S';
  if (c1 >= c2 && c1 >= c3) return '30+ S';
  if (c2 >= c3) return '45+ S';
  return '80+ S';
}

function computeTimePeriodSummary(store: CustomerMappingStore, idx: number): string {
  const rawAns = Number(store.ans[idx]);
  const rawDialed = Number(store.dialed[idx]);
  const ans = Number.isFinite(rawAns) && rawAns > 0 ? Math.trunc(rawAns) : 0;
  const dialed = Number.isFinite(rawDialed) && rawDialed > 0 ? Math.trunc(rawDialed) : 0;
  return computeTimePeriodFromCounts(
    dialed,
    ans,
    store.midnight[idx],
    store.earlyMorning[idx],
    store.morning[idx],
    store.noon[idx],
    store.afternoon[idx],
    store.evening[idx],
    store.night[idx],
    ''
  );
}

function computeFinalCallStatus(store: CustomerMappingStore, idx: number): string {
  return computeFinalCallStatusFromCounts(
    store.ans[idx],
    store.s30[idx],
    store.s30Plus[idx],
    store.s45Plus[idx],
    store.s80Plus[idx],
    { noAnsLabel: 'No Ans', preferLongest: false }
  );
}

function computeLeadConversionRatio(ans: number, tsOrderVal: number): number | null {
  if (!(ans > 0) || !Number.isFinite(ans)) return null;
  if (Number.isNaN(tsOrderVal) || !Number.isFinite(tsOrderVal) || tsOrderVal <= 0) return null;
  return Number((tsOrderVal / ans).toFixed(6));
}

function customerLevelRank(dialed: number, ans: number): number {
  const tier = computeBaseAnswerRatioTier(dialed, ans);
  switch (tier) {
    case 'Ultra Active':
      return 5;
    case 'High Connected':
      return 4;
    case 'Steady Connected':
      return 3;
    case 'Low Connected':
      return 2;
    case 'Poor Connected':
      return 1;
    case 'No Answer':
    default:
      return 0;
  }
}

function computeRecentTimePeriod(store: CustomerMappingStore, idx: number): string {
  return computeTimePeriodFromCounts(
    store.recentDial[idx] ?? 0,
    store.recentAns[idx] ?? 0,
    store.recentMidnight[idx] ?? 0,
    store.recentEarlyMorning[idx] ?? 0,
    store.recentMorning[idx] ?? 0,
    store.recentNoon[idx] ?? 0,
    store.recentAfternoon[idx] ?? 0,
    store.recentEvening[idx] ?? 0,
    store.recentNight[idx] ?? 0,
    'No Dial'
  );
}

function computeRecentCategory(
  store: CustomerMappingStore,
  idx: number,
  lifetimeServed: number | null,
  leadMapping: string,
  isZeroServeCold = false
): string {
  const dials = store.recentDial[idx] ?? 0;
  const ans = store.recentAns[idx] ?? 0;
  if (dials === 0) return 'No Dial';
  return computeCustomerLevel(dials, ans, {
    lifetimeServed,
    isZeroServeCold,
    leadSourceLabel: leadMapping,
  });
}

function getCachedRecentCategory(
  store: CustomerMappingStore,
  idx: number,
  lifetimeServed: number | null,
  leadMapping: string
): string {
  if ((store.recentDial[idx] ?? 0) === 0) return 'No Dial';
  const catIdArr = store.recentCategoryIdArr;
  if (catIdArr && catIdArr.length === store.count) {
    const label = store.joinedStrTable[catIdArr[idx]];
    if (label) return label;
  }
  return computeRecentCategory(store, idx, lifetimeServed, leadMapping);
}

function computeRecentFinalCallStatus(store: CustomerMappingStore, idx: number): string {
  if ((store.recentDial[idx] ?? 0) === 0) return '';
  return computeFinalCallStatusFromCounts(
    store.recentAns[idx] ?? 0,
    store.recentS30[idx] ?? 0,
    store.recentS30Plus[idx] ?? 0,
    store.recentS45Plus[idx] ?? 0,
    store.recentS80Plus[idx] ?? 0,
    { noAnsLabel: '-', preferLongest: true }
  );
}

function materializeCustomerRow(store: CustomerMappingStore, idx: number): CustomerMappingRow {
  const dialed = store.dialed[idx];
  const ans = store.ans[idx];
  const notRequiredNow = store.notRequiredNow[idx];
  const disconnectedCall = store.disconnectedCall[idx];

  const ansRatio = dialed > 0 ? Number((ans / dialed).toFixed(6)) : 0;
  const notRequiredNowRatio = ans > 0 ? Number((notRequiredNow / ans).toFixed(6)) : 0;
  const disconnectedCallRatio = ans > 0 ? Number((disconnectedCall / ans).toFixed(6)) : 0;
  const leadConversionRatio = computeLeadConversionRatio(ans, store.tsOrderArr[idx]);

  const joined = readCachedJoinedRow(store, idx);

  return {
    msisdn: getStoreMsisdnStr(store, idx),
    dialed,
    ans,
    s30: store.s30[idx],
    s30Plus: store.s30Plus[idx],
    s45Plus: store.s45Plus[idx],
    s80Plus: store.s80Plus[idx],
    midnight: store.midnight[idx],
    earlyMorning: store.earlyMorning[idx],
    morning: store.morning[idx],
    noon: store.noon[idx],
    afternoon: store.afternoon[idx],
    evening: store.evening[idx],
    night: store.night[idx],
    timePeriod: computeTimePeriodSummary(store, idx),
    ansRatio,
    lastTalkingDate: store.lastTalkingDateArr[idx] ?? '—',
    foundMonthCount: store.foundMonthCountArr[idx],
    category: joined.category,
    lifetimeServed: joined.lifetimeServed,
    finalCallStatus: computeFinalCallStatus(store, idx),
    orderCount: joined.orderCount,
    tsOrder: joined.tsOrder,
    leadConversionRatio,
    customerStatusDetails: joined.customerStatusDetails,
    notRequiredNow,
    disconnectedCall,
    notRequiredNowRatio,
    disconnectedCallRatio,
    finalDndStatus: joined.finalDndStatus,
    finalLeadMapping: joined.finalLeadMapping,
    finalLeadSourceOrigin: joined.finalLeadSourceOrigin,
    leadStatusRaw: joined.leadStatusRaw,
    leadStatusMatched: joined.leadStatusMatched,
    recentDial: store.recentDial[idx] ?? 0,
    recentAns: store.recentAns[idx] ?? 0,
    recentAnsRatio:
      (store.recentDial[idx] ?? 0) > 0
        ? Number(((store.recentAns[idx] ?? 0) / store.recentDial[idx]).toFixed(6))
        : 0,
    recentTimePeriod: computeRecentTimePeriod(store, idx),
    recentCategory: getCachedRecentCategory(
      store,
      idx,
      joined.lifetimeServed,
      joined.customerStatusDetails
    ),
    recentFinalCallStatus: computeRecentFinalCallStatus(store, idx),
    recentTotalTalkTime: Number((store.recentTotalTalkSec[idx] ?? 0).toFixed(2)),
    recentAvgTalkTime:
      (store.recentAns[idx] ?? 0) > 0
        ? Number(((store.recentTotalTalkSec[idx] ?? 0) / store.recentAns[idx]).toFixed(2))
        : 0,
    totalTalkTime: Number((store.totalTalkSec[idx] ?? 0).toFixed(2)),
    avgTalkTime:
      ans > 0 ? Number(((store.totalTalkSec[idx] ?? 0) / ans).toFixed(2)) : 0,
  };
}

function sortCustomerStore(store: CustomerMappingStore, sortBy: string, sortDir: 'asc' | 'desc') {
  if (store.sortBy === sortBy && store.sortDir === sortDir) return;
  if (!store.joinedValid) {
    syncOrderedStatsOnStore(store);
  }
  const dir = sortDir === 'asc' ? 1 : -1;
  const rankById =
    sortBy === 'finalLeadMapping' ||
    sortBy === 'dndStatus' ||
    sortBy === 'finalDndStatus' ||
    sortBy === 'category' ||
    sortBy === 'recentCategory'
      ? buildStringRankById(store.joinedStrTable)
      : null;

  const dialedArr = store.dialed;
  const ansArr = store.ans;
  const ocArr = store.orderCountArr;
  const tsArr = store.tsOrderArr;
  const origArr = store.leadOriginArr;
  const lmArr = store.leadMappingIdArr;
  const catIdArr = store.categoryIdArr;
  const recentCatIdArr = store.recentCategoryIdArr;
  const dndArr = store.dndIdArr;
  const talkMsArr = store.lastTalkingDateMsArr;

  store.sortedIndices.sort((a, b) => {
    let cmp = 0;
    switch (sortBy) {
      case 'dialed':
        cmp = dialedArr[a] - dialedArr[b];
        break;
      case 'ans':
        cmp = ansArr[a] - ansArr[b];
        break;
      case 'ansRatio': {
        const ra = dialedArr[a] > 0 ? ansArr[a] / dialedArr[a] : 0;
        const rb = dialedArr[b] > 0 ? ansArr[b] / dialedArr[b] : 0;
        cmp = ra - rb;
        break;
      }
      case 'recentDial':
        cmp = (store.recentDial[a] ?? 0) - (store.recentDial[b] ?? 0);
        break;
      case 'recentAns':
        cmp = (store.recentAns[a] ?? 0) - (store.recentAns[b] ?? 0);
        break;
      case 'recentAnsRatio': {
        const rda = store.recentDial[a] ?? 0;
        const rdb = store.recentDial[b] ?? 0;
        const ra = rda > 0 ? (store.recentAns[a] ?? 0) / rda : 0;
        const rb = rdb > 0 ? (store.recentAns[b] ?? 0) / rdb : 0;
        cmp = ra - rb;
        break;
      }
      case 'totalTalkTime':
        cmp = (store.totalTalkSec[a] ?? 0) - (store.totalTalkSec[b] ?? 0);
        break;
      case 'avgTalkTime': {
        const aa = ansArr[a] > 0 ? (store.totalTalkSec[a] ?? 0) / ansArr[a] : 0;
        const ab = ansArr[b] > 0 ? (store.totalTalkSec[b] ?? 0) / ansArr[b] : 0;
        cmp = aa - ab;
        break;
      }
      case 'recentTotalTalkTime':
        cmp = (store.recentTotalTalkSec[a] ?? 0) - (store.recentTotalTalkSec[b] ?? 0);
        break;
      case 'recentAvgTalkTime': {
        const raa = store.recentAns[a] ?? 0;
        const rab = store.recentAns[b] ?? 0;
        const aa = raa > 0 ? (store.recentTotalTalkSec[a] ?? 0) / raa : 0;
        const ab = rab > 0 ? (store.recentTotalTalkSec[b] ?? 0) / rab : 0;
        cmp = aa - ab;
        break;
      }
      case 'recentTimePeriod': {
        const ta = computeRecentTimePeriod(store, a);
        const tb = computeRecentTimePeriod(store, b);
        cmp = ta < tb ? -1 : ta > tb ? 1 : 0;
        break;
      }
      case 'recentCategory': {
        const rda = store.recentDial[a] ?? 0;
        const rdb = store.recentDial[b] ?? 0;
        const raa = store.recentAns[a] ?? 0;
        const rba = store.recentAns[b] ?? 0;
        const la = customerLevelRank(rda, raa);
        const lb = customerLevelRank(rdb, rba);
        if (la !== lb) {
          cmp = la - lb;
        } else {
          cmp = rankById![recentCatIdArr[a]] - rankById![recentCatIdArr[b]];
          if (cmp === 0) {
            const ra = rda > 0 ? raa / rda : -1;
            const rb = rdb > 0 ? rba / rdb : -1;
            cmp = ra - rb;
          }
        }
        break;
      }
      case 'recentFinalCallStatus': {
        const sa = computeRecentFinalCallStatus(store, a);
        const sb = computeRecentFinalCallStatus(store, b);
        cmp = sa < sb ? -1 : sa > sb ? 1 : 0;
        break;
      }
      case 'lastTalkingDate': {
        const da = Number.isFinite(talkMsArr[a]) ? talkMsArr[a] : -1;
        const db = Number.isFinite(talkMsArr[b]) ? talkMsArr[b] : -1;
        cmp = da < db ? -1 : da > db ? 1 : 0;
        break;
      }
      case 'foundMonthCount': {
        cmp = store.foundMonthCountArr[a] - store.foundMonthCountArr[b];
        break;
      }
      case 'category': {
        const la = customerLevelRank(dialedArr[a], ansArr[a]);
        const lb = customerLevelRank(dialedArr[b], ansArr[b]);
        if (la !== lb) {
          cmp = la - lb;
        } else {
          cmp = rankById![catIdArr[a]] - rankById![catIdArr[b]];
          if (cmp === 0) {
            const ra = dialedArr[a] > 0 ? ansArr[a] / dialedArr[a] : -1;
            const rb = dialedArr[b] > 0 ? ansArr[b] / dialedArr[b] : -1;
            cmp = ra - rb;
          }
        }
        break;
      }
      case 'finalCallStatus': {
        const sa = computeFinalCallStatus(store, a);
        const sb = computeFinalCallStatus(store, b);
        cmp = sa < sb ? -1 : sa > sb ? 1 : 0;
        break;
      }
      case 'dndStatus':
      case 'finalDndStatus': {
        cmp = rankById![dndArr[a]] - rankById![dndArr[b]];
        break;
      }
      case 'orderCount': {
        const oa = Number.isNaN(ocArr[a]) ? -1 : ocArr[a];
        const ob = Number.isNaN(ocArr[b]) ? -1 : ocArr[b];
        cmp = oa - ob;
        break;
      }
      case 'tsOrder': {
        const ta = Number.isNaN(tsArr[a]) ? -1 : tsArr[a];
        const tb = Number.isNaN(tsArr[b]) ? -1 : tsArr[b];
        cmp = ta - tb;
        break;
      }
      case 'leadConversionRatio': {
        const ra = computeLeadConversionRatio(ansArr[a], tsArr[a]);
        const rb = computeLeadConversionRatio(ansArr[b], tsArr[b]);
        const na = ra === null ? -1 : ra;
        const nb = rb === null ? -1 : rb;
        cmp = na - nb;
        break;
      }
      case 'finalLeadMapping': {
        // Priority order: Regular Lead (1) -> External Lead (0) -> Internal Lead (2) -> other (3)
        const oa = origArr[a];
        const ob = origArr[b];
        const ra = oa === 1 ? 0 : oa === 0 ? 1 : oa === 2 ? 2 : 3;
        const rb = ob === 1 ? 0 : ob === 0 ? 1 : ob === 2 ? 2 : 3;
        if (ra !== rb) {
          cmp = ra - rb;
        } else {
          cmp = rankById![lmArr[a]] - rankById![lmArr[b]];
        }
        break;
      }
      case 'msisdn':
      default:
        cmp = compareStoreMsisdns(store, a, b);
        break;
    }
    if (cmp !== 0) return cmp * dir;
    return compareStoreMsisdns(store, a, b);
  });
  store.sortBy = sortBy;
  store.sortDir = sortDir;
}

function utcHourFromMs(ms: number): number {
  return ((Math.floor(ms / 3_600_000) % 24) + 24) % 24;
}

function hourToPeriodBucket(hour: number | null): number {
  if (hour === null || !Number.isInteger(hour) || hour < 0 || hour > 23) return -1;
  if (hour <= 4) return 0;
  if (hour <= 8) return 1;
  if (hour <= 11) return 2;
  if (hour <= 14) return 3;
  if (hour <= 17) return 4;
  if (hour <= 20) return 5;
  return 6;
}

function periodStringToBucket(raw: string): number {
  const s = raw.trim();
  if (!s) return -1;
  if (s === 'Midnight (0AM-4AM)' || s === 'Midnight (12AM-4AM)') return 0;
  if (s === 'Early Morning (5AM-8AM)') return 1;
  if (s === 'Morning (9AM-11AM)') return 2;
  if (s === 'Noon (12PM-2PM)') return 3;
  if (s === 'Afternoon (3PM-5PM)') return 4;
  if (s === 'Evening (6PM-8PM)') return 5;
  if (s === 'Night (9PM-11PM)') return 6;
  return -1;
}

function hasNonWhitespaceAscii(s: string): boolean {
  for (let i = 0; i < s.length; i++) {
    if (s.charCodeAt(i) > 32) return true;
  }
  return false;
}

function extractTrimmedMsisdnKey(raw: string | undefined): string | null {
  if (raw === undefined || raw === null) return null;
  let start = 0;
  let end = raw.length;
  while (start < end && (raw.charCodeAt(start) <= 32 || raw.charCodeAt(start) === 34 || raw.charCodeAt(start) === 39)) start++;
  while (end > start && (raw.charCodeAt(end - 1) <= 32 || raw.charCodeAt(end - 1) === 34 || raw.charCodeAt(end - 1) === 39)) end--;
  let dotCheck = end - 1;
  while (dotCheck > start && raw.charCodeAt(dotCheck) === 48) dotCheck--;
  if (dotCheck > start && dotCheck < end - 1 && raw.charCodeAt(dotCheck) === 46) {
    end = dotCheck;
  }
  if (start < end && raw.charCodeAt(start) === 43) start++;
  if (end - start >= 14 && raw.slice(start, start + 4) === '0088') start += 4;
  else if (end - start >= 13 && raw.slice(start, start + 3) === '880') start += 3;
  else if (end - start >= 12 && raw.slice(start, start + 2) === '88') start += 2;
  while (end - start > 10 && raw.charCodeAt(start) === 48) start++;

  const len = end - start;
  if (len < 10) return null;
  if (raw.charCodeAt(start) === 49) {
    const d2 = raw.charCodeAt(start + 1);
    if (d2 >= 51 && d2 <= 57) {
      for (let i = start + 2; i < end; i++) {
        const ch = raw.charCodeAt(i);
        if (ch < 48 || ch > 57) return null;
      }
      return start === 0 && end === raw.length ? raw : raw.slice(start, end);
    }
  }
  let allDigits = true;
  for (let i = start; i < end; i++) {
    const ch = raw.charCodeAt(i);
    if (ch < 48 || ch > 57) {
      allDigits = false;
      break;
    }
  }
  if (allDigits && len >= 10 && len <= 15) {
    return raw.slice(start, end);
  }
  return null;
}

function isIgnorableStatusWsCode(code: number): boolean {
  return (
    code <= 32 ||
    code === 160 ||
    code === 0xfeff ||
    (code >= 0x200b && code <= 0x200d)
  );
}

function isStatusAnsweredFast(raw: string): boolean {
  if (!raw) return false;
  let start = 0;
  let end = raw.length;
  while (start < end && isIgnorableStatusWsCode(raw.charCodeAt(start))) start++;
  while (end > start && isIgnorableStatusWsCode(raw.charCodeAt(end - 1))) end--;
  if (end <= start) return false;
  const s =
    start === 0 && end === raw.length
      ? raw.toLowerCase()
      : raw.slice(start, end).toLowerCase();
  return s === 'answered' || s === 'answer' || s === 'ans';
}

interface MutableCustomerBuckets {
  cap: number;
  count: number;
  numToIdx: Map<number, number>;
  strToIdx: Map<string, number>;
  msisdnNums: Float64Array<ArrayBuffer>;
  msisdnStrs: (string | undefined)[];
  dialed: Uint32Array<ArrayBuffer>;
  ans: Uint32Array<ArrayBuffer>;
  s30: Uint32Array<ArrayBuffer>;
  s30Plus: Uint32Array<ArrayBuffer>;
  s45Plus: Uint32Array<ArrayBuffer>;
  s80Plus: Uint32Array<ArrayBuffer>;
  midnight: Uint32Array<ArrayBuffer>;
  earlyMorning: Uint32Array<ArrayBuffer>;
  morning: Uint32Array<ArrayBuffer>;
  noon: Uint32Array<ArrayBuffer>;
  afternoon: Uint32Array<ArrayBuffer>;
  evening: Uint32Array<ArrayBuffer>;
  night: Uint32Array<ArrayBuffer>;
  notRequiredNow: Uint32Array<ArrayBuffer>;
  disconnectedCall: Uint32Array<ArrayBuffer>;
  neverCallAgain: Uint32Array<ArrayBuffer>;
  outOfArea: Uint32Array<ArrayBuffer>;
  notTargetedCustomer: Uint32Array<ArrayBuffer>;
  maxDialDateMs: Float64Array<ArrayBuffer>; // -Infinity or latest dial timestamp ms
  maxTalkingDateMs: Float64Array<ArrayBuffer>; // -Infinity or latest talking timestamp ms
  minObservedDateMs: number;
  maxObservedDateMs: number;
  recentDial: Uint32Array<ArrayBuffer>;
  recentAns: Uint32Array<ArrayBuffer>;
  recentMidnight: Uint32Array<ArrayBuffer>;
  recentEarlyMorning: Uint32Array<ArrayBuffer>;
  recentMorning: Uint32Array<ArrayBuffer>;
  recentNoon: Uint32Array<ArrayBuffer>;
  recentAfternoon: Uint32Array<ArrayBuffer>;
  recentEvening: Uint32Array<ArrayBuffer>;
  recentNight: Uint32Array<ArrayBuffer>;
  recentS30: Uint32Array<ArrayBuffer>;
  recentS30Plus: Uint32Array<ArrayBuffer>;
  recentS45Plus: Uint32Array<ArrayBuffer>;
  recentS80Plus: Uint32Array<ArrayBuffer>;
  totalTalkSec: Float64Array<ArrayBuffer>;
  recentTotalTalkSec: Float64Array<ArrayBuffer>;
  fileMaskLo: Uint32Array<ArrayBuffer>; // files 0..31 (zero-alloc bitmask)
  fileMaskHi: Uint32Array<ArrayBuffer>; // files 32..63 (zero-alloc bitmask)
  fileSets: (Set<number> | undefined)[]; // overflow only for fileIndex >= 64
  inputStatusId: Uint32Array<ArrayBuffer>; // 0=none, 1=conflict, >=2=index in inputStatusStrTable
  inputStatusStrTable: string[];
  inputStatusNormById: string[];
  inputStatusStrToId: Map<string, number>;
}

function createMutableCustomerBuckets(initialCap = 65_536): MutableCustomerBuckets {
  return {
    cap: initialCap,
    count: 0,
    numToIdx: new Map<number, number>(),
    strToIdx: new Map<string, number>(),
    msisdnNums: new Float64Array(initialCap),
    msisdnStrs: [],
    dialed: new Uint32Array(initialCap),
    ans: new Uint32Array(initialCap),
    s30: new Uint32Array(initialCap),
    s30Plus: new Uint32Array(initialCap),
    s45Plus: new Uint32Array(initialCap),
    s80Plus: new Uint32Array(initialCap),
    midnight: new Uint32Array(initialCap),
    earlyMorning: new Uint32Array(initialCap),
    morning: new Uint32Array(initialCap),
    noon: new Uint32Array(initialCap),
    afternoon: new Uint32Array(initialCap),
    evening: new Uint32Array(initialCap),
    night: new Uint32Array(initialCap),
    notRequiredNow: new Uint32Array(initialCap),
    disconnectedCall: new Uint32Array(initialCap),
    neverCallAgain: new Uint32Array(initialCap),
    outOfArea: new Uint32Array(initialCap),
    notTargetedCustomer: new Uint32Array(initialCap),
    maxDialDateMs: new Float64Array(initialCap).fill(-Infinity),
    maxTalkingDateMs: new Float64Array(initialCap).fill(-Infinity),
    minObservedDateMs: Infinity,
    maxObservedDateMs: -Infinity,
    recentDial: new Uint32Array(initialCap),
    recentAns: new Uint32Array(initialCap),
    recentMidnight: new Uint32Array(initialCap),
    recentEarlyMorning: new Uint32Array(initialCap),
    recentMorning: new Uint32Array(initialCap),
    recentNoon: new Uint32Array(initialCap),
    recentAfternoon: new Uint32Array(initialCap),
    recentEvening: new Uint32Array(initialCap),
    recentNight: new Uint32Array(initialCap),
    recentS30: new Uint32Array(initialCap),
    recentS30Plus: new Uint32Array(initialCap),
    recentS45Plus: new Uint32Array(initialCap),
    recentS80Plus: new Uint32Array(initialCap),
    totalTalkSec: new Float64Array(initialCap),
    recentTotalTalkSec: new Float64Array(initialCap),
    fileMaskLo: new Uint32Array(initialCap),
    fileMaskHi: new Uint32Array(initialCap),
    fileSets: [],
    inputStatusId: new Uint32Array(initialCap),
    inputStatusStrTable: ['', '__CONFLICT__'],
    inputStatusNormById: ['', '__CONFLICT__'],
    inputStatusStrToId: new Map<string, number>(),
  };
}

function growBucketsCapacity(b: MutableCustomerBuckets) {
  const nextCap = b.cap * 2;
  b.cap = nextCap;
  b.msisdnNums = growFloat64(b.msisdnNums, nextCap);
  b.dialed = growUint32(b.dialed, nextCap);
  b.ans = growUint32(b.ans, nextCap);
  b.s30 = growUint32(b.s30, nextCap);
  b.s30Plus = growUint32(b.s30Plus, nextCap);
  b.s45Plus = growUint32(b.s45Plus, nextCap);
  b.s80Plus = growUint32(b.s80Plus, nextCap);
  b.midnight = growUint32(b.midnight, nextCap);
  b.earlyMorning = growUint32(b.earlyMorning, nextCap);
  b.morning = growUint32(b.morning, nextCap);
  b.noon = growUint32(b.noon, nextCap);
  b.afternoon = growUint32(b.afternoon, nextCap);
  b.evening = growUint32(b.evening, nextCap);
  b.night = growUint32(b.night, nextCap);
  b.notRequiredNow = growUint32(b.notRequiredNow, nextCap);
  b.disconnectedCall = growUint32(b.disconnectedCall, nextCap);
  b.neverCallAgain = growUint32(b.neverCallAgain, nextCap);
  b.outOfArea = growUint32(b.outOfArea, nextCap);
  b.notTargetedCustomer = growUint32(b.notTargetedCustomer, nextCap);
  const nextDial = new Float64Array(nextCap).fill(-Infinity);
  nextDial.set(b.maxDialDateMs);
  b.maxDialDateMs = nextDial;
  const nextTalk = new Float64Array(nextCap).fill(-Infinity);
  nextTalk.set(b.maxTalkingDateMs);
  b.maxTalkingDateMs = nextTalk;
  b.recentDial = growUint32(b.recentDial, nextCap);
  b.recentAns = growUint32(b.recentAns, nextCap);
  b.recentMidnight = growUint32(b.recentMidnight, nextCap);
  b.recentEarlyMorning = growUint32(b.recentEarlyMorning, nextCap);
  b.recentMorning = growUint32(b.recentMorning, nextCap);
  b.recentNoon = growUint32(b.recentNoon, nextCap);
  b.recentAfternoon = growUint32(b.recentAfternoon, nextCap);
  b.recentEvening = growUint32(b.recentEvening, nextCap);
  b.recentNight = growUint32(b.recentNight, nextCap);
  b.recentS30 = growUint32(b.recentS30, nextCap);
  b.recentS30Plus = growUint32(b.recentS30Plus, nextCap);
  b.recentS45Plus = growUint32(b.recentS45Plus, nextCap);
  b.recentS80Plus = growUint32(b.recentS80Plus, nextCap);
  b.totalTalkSec = growFloat64(b.totalTalkSec, nextCap);
  b.recentTotalTalkSec = growFloat64(b.recentTotalTalkSec, nextCap);
  b.fileMaskLo = growUint32(b.fileMaskLo, nextCap);
  b.fileMaskHi = growUint32(b.fileMaskHi, nextCap);
  b.inputStatusId = growUint32(b.inputStatusId, nextCap);
}

function recordCustomerInputStatus(
  b: MutableCustomerBuckets,
  slot: number,
  raw: string
): void {
  const trimmed = raw.trim();
  if (!trimmed || isNullLikeValue(trimmed)) return;
  const cur = b.inputStatusId[slot];
  if (cur === 1) return;
  let id = b.inputStatusStrToId.get(trimmed);
  if (id === undefined) {
    const norm = normalizeCustomerStatusCompareKey(trimmed);
    if (!norm) return;
    id = b.inputStatusStrTable.length;
    b.inputStatusStrTable.push(trimmed);
    b.inputStatusNormById.push(norm);
    b.inputStatusStrToId.set(trimmed, id);
  }
  if (cur === 0) {
    b.inputStatusId[slot] = id;
  } else if (cur !== id && b.inputStatusNormById[cur] !== b.inputStatusNormById[id]) {
    b.inputStatusId[slot] = 1;
  }
}

function markCustomerFile(b: MutableCustomerBuckets, slot: number, fileIdx: number): void {
  if (fileIdx < 0) return;
  if (fileIdx < 32) {
    b.fileMaskLo[slot] |= 1 << fileIdx;
  } else if (fileIdx < 64) {
    b.fileMaskHi[slot] |= 1 << (fileIdx - 32);
  } else {
    if (!b.fileSets[slot]) b.fileSets[slot] = new Set<number>();
    b.fileSets[slot]!.add(fileIdx);
  }
}

function ensureNumericBucketSlot(b: MutableCustomerBuckets, msisdnNum: number): number {
  const existing = b.numToIdx.get(msisdnNum);
  if (existing !== undefined) return existing;
  if (b.count >= b.cap) growBucketsCapacity(b);
  const idx = b.count++;
  b.numToIdx.set(msisdnNum, idx);
  b.msisdnNums[idx] = msisdnNum;
  return idx;
}

function ensureStringBucketSlot(b: MutableCustomerBuckets, msisdnKey: string): number {
  if (msisdnKey.length <= 15) {
    const num = Number(msisdnKey);
    if (Number.isInteger(num) && num > 0) {
      return ensureNumericBucketSlot(b, num);
    }
  }
  const existing = b.strToIdx.get(msisdnKey);
  if (existing !== undefined) return existing;
  if (b.count >= b.cap) growBucketsCapacity(b);
  const idx = b.count++;
  b.strToIdx.set(msisdnKey, idx);
  b.msisdnNums[idx] = NaN;
  b.msisdnStrs[idx] = msisdnKey;
  return idx;
}

// ============================================================================
// ZERO-ALLOCATION BYTE-LEVEL CSV PARSERS (Runs at native RAM bandwidth!)
// ============================================================================

/**
 * Returns positive finite integer for valid 10..15 digit MSISDN,
 * -2 for valid >=16 digit MSISDN (rare string fallback),
 * or -1 for invalid MSISDN.
 */
function parseValidMsisdnBytesFast(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && (bytes[start] <= 32 || bytes[start] === 34 || bytes[start] === 39)) start++;
  while (end > start && (bytes[end - 1] <= 32 || bytes[end - 1] === 34 || bytes[end - 1] === 39)) end--;
  let dotCheck = end - 1;
  while (dotCheck > start && bytes[dotCheck] === 48) dotCheck--;
  if (dotCheck > start && dotCheck < end - 1 && bytes[dotCheck] === 46) {
    end = dotCheck;
  }
  if (start < end && bytes[start] === 43) start++;
  if (end - start >= 14 && bytes[start] === 48 && bytes[start + 1] === 48 && bytes[start + 2] === 56 && bytes[start + 3] === 56) {
    start += 4;
  } else if (end - start >= 13 && bytes[start] === 56 && bytes[start + 1] === 56 && bytes[start + 2] === 48) {
    start += 3;
  } else if (end - start >= 12 && bytes[start] === 56 && bytes[start + 1] === 56) {
    start += 2;
  }
  while (end - start > 10 && bytes[start] === 48) {
    start++;
  }
  const len = end - start;
  if (len < 10) return -1;
  if (bytes[start] === 49) {
    const d2 = bytes[start + 1];
    if (d2 >= 51 && d2 <= 57) {
      if (len > 15) {
        for (let i = start + 2; i < end; i++) {
          const b = bytes[i];
          if (b < 48 || b > 57) return -1;
        }
        return -2;
      }
      let num = 10 + (d2 - 48);
      for (let i = start + 2; i < end; i++) {
        const d = bytes[i] - 48;
        if (d < 0 || d > 9) return -1;
        num = num * 10 + d;
      }
      return num;
    }
  }
  if (len <= 15) {
    let num = 0;
    for (let i = start; i < end; i++) {
      const d = bytes[i] - 48;
      if (d < 0 || d > 9) return -2;
      num = num * 10 + d;
    }
    return num > 0 ? num : -1;
  }
  return -2;
}

function hasNonWhitespaceBytes(bytes: Uint8Array, start: number, end: number): boolean {
  for (let i = start; i < end; i++) {
    if (bytes[i] > 32) return true;
  }
  return false;
}

function equalsAsciiBytes(bytes: Uint8Array, start: number, end: number, lit: string): boolean {
  const len = lit.length;
  if (end - start !== len) return false;
  for (let i = 0; i < len; i++) {
    if (bytes[start + i] !== lit.charCodeAt(i)) return false;
  }
  return true;
}

function equalsAsciiCaseInsensitiveBytes(
  bytes: Uint8Array,
  start: number,
  end: number,
  lowerLit: string
): boolean {
  const len = lowerLit.length;
  if (end - start !== len) return false;
  for (let i = 0; i < len; i++) {
    let b = bytes[start + i];
    if (b >= 65 && b <= 90) b += 32;
    if (b !== lowerLit.charCodeAt(i)) return false;
  }
  return true;
}

function isNullLikeBytes(bytes: Uint8Array, start: number, end: number): boolean {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 0) return true;
  if (len === 1) return bytes[start] === 45; // '-'
  if (len === 2) return equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'na');
  if (len === 3) {
    return (
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'n/a') ||
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'nil') ||
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'nan')
    );
  }
  if (len === 4) {
    return (
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'null') ||
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'none')
    );
  }
  return false;
}

/**
 * Fast ASCII talktime parser:
 *  - returns 0 for null-like values
 *  - returns finite number for standard ASCII integers/decimals
 *  - returns NaN for invalid non-numeric text (e.g. 'abc')
 *  - returns -1e15 sentinel when complex formatting (commas, currency, parens) needs string fallback
 */
function parseTalktimeBytes(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 0) return 0;
  if (len <= 4 && isNullLikeBytes(bytes, start, end)) return 0;

  let i = start;
  let sign = 1;
  const first = bytes[i];
  if (first === 45) {
    sign = -1;
    i++;
  } else if (first === 43) {
    i++;
  }
  if (i >= end) return NaN;

  let intPart = 0;
  let digits = 0;
  while (i < end) {
    const b = bytes[i];
    if (b >= 48 && b <= 57) {
      intPart = intPart * 10 + (b - 48);
      digits++;
      i++;
    } else if (b === 46) {
      i++;
      let frac = 0;
      let scale = 1;
      while (i < end) {
        const fb = bytes[i];
        if (fb >= 48 && fb <= 57) {
          frac = frac * 10 + (fb - 48);
          scale *= 10;
          digits++;
          i++;
        } else {
          return -1e15;
        }
      }
      return digits > 0 ? sign * (intPart + frac / scale) : NaN;
    } else if (b === 44) {
      return -1e15;
    } else {
      return NaN;
    }
  }
  return digits > 0 ? sign * intPart : NaN;
}

function parseClockDurationBytes(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  if (start >= end) return NaN;
  let total = 0;
  let partVal = 0;
  let partDigits = 0;
  let colons = 0;
  let i = start;
  while (i < end) {
    const b = bytes[i];
    if (b >= 48 && b <= 57) {
      partVal = partVal * 10 + (b - 48);
      partDigits++;
      i++;
    } else if (b === 58) {
      if (partDigits === 0 || colons >= 2) return NaN;
      total = total * 60 + partVal;
      partVal = 0;
      partDigits = 0;
      colons++;
      i++;
    } else if (b === 46 && colons >= 1) {
      i++;
      let frac = 0;
      let scale = 1;
      while (i < end) {
        const fb = bytes[i];
        if (fb >= 48 && fb <= 57) {
          frac = frac * 10 + (fb - 48);
          scale *= 10;
          i++;
        } else {
          return NaN;
        }
      }
      if (partDigits === 0) return NaN;
      return total * 60 + partVal + frac / scale;
    } else {
      return NaN;
    }
  }
  if (colons === 0 || partDigits === 0) return NaN;
  return total * 60 + partVal;
}

function isStatusAnsweredBytes(
  bytes: Uint8Array,
  start: number,
  end: number,
  _applyRules: boolean
): boolean {
  while (start < end) {
    if (bytes[start] <= 32) {
      start++;
    } else if (start + 1 < end && bytes[start] === 0xc2 && bytes[start + 1] === 0xa0) {
      start += 2;
    } else if (
      start + 2 < end &&
      ((bytes[start] === 0xef && bytes[start + 1] === 0xbb && bytes[start + 2] === 0xbf) ||
        (bytes[start] === 0xe2 &&
          bytes[start + 1] === 0x80 &&
          bytes[start + 2] >= 0x8b &&
          bytes[start + 2] <= 0x8d))
    ) {
      start += 3;
    } else {
      break;
    }
  }
  while (end > start) {
    if (bytes[end - 1] <= 32) {
      end--;
    } else if (end - 2 >= start && bytes[end - 2] === 0xc2 && bytes[end - 1] === 0xa0) {
      end -= 2;
    } else if (
      end - 3 >= start &&
      ((bytes[end - 3] === 0xef && bytes[end - 2] === 0xbb && bytes[end - 1] === 0xbf) ||
        (bytes[end - 3] === 0xe2 &&
          bytes[end - 2] === 0x80 &&
          bytes[end - 1] >= 0x8b &&
          bytes[end - 1] <= 0x8d))
    ) {
      end -= 3;
    } else {
      break;
    }
  }
  if (start >= end) return false;
  return (
    equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'answered') ||
    equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'answer') ||
    equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'ans')
  );
}

function matchTalktimeMapBytes(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 3) {
    // '30S'
    return bytes[start] === 51 && bytes[start + 1] === 48 && bytes[start + 2] === 83 ? 0 : -1;
  }
  if (len === 5 && bytes[start + 2] === 43 && bytes[start + 3] === 32 && bytes[start + 4] === 83) {
    const b0 = bytes[start];
    const b1 = bytes[start + 1];
    if (b0 === 51 && b1 === 48) return 1; // '30+ S'
    if (b0 === 52 && b1 === 53) return 2; // '45+ S'
    if (b0 === 56 && b1 === 48) return 3; // '80+ S'
  }
  return -1;
}

function twoDigitBytes(bytes: Uint8Array, pos: number): number {
  const a = bytes[pos] - 48;
  const b = bytes[pos + 1] - 48;
  if (a < 0 || a > 9 || b < 0 || b > 9) return -1;
  return a * 10 + b;
}

/**
 * Extracts hour 0..23 directly from fixed-width YYYY-MM-DD HH:mm[:ss] or DD/MM/YYYY HH:mm[:ss] bytes.
 * Returns:
 *   0..23  -> hour resolved
 *   -1     -> blank / no datetime
 *   -2     -> non-standard pattern (fall back to string parser for this cell)
 */
function extractHourFromDateTimeBytes(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 0) return -1;
  if (len < 6) return -2;

  if (len === 19 || len === 16) {
    const sepTime = bytes[start + 10];
    if ((sepTime === 32 || sepTime === 84) && bytes[start + 13] === 58) {
      const s4 = bytes[start + 4];
      const s7 = bytes[start + 7];
      const s2 = bytes[start + 2];
      const s5 = bytes[start + 5];
      const looksIso = (s4 === 45 || s4 === 47) && (s7 === 45 || s7 === 47);
      const looksDmy = (s2 === 47 || s2 === 45 || s2 === 46) && s5 === s2;
      if (looksIso || looksDmy) {
        const h = twoDigitBytes(bytes, start + 11);
        const m = twoDigitBytes(bytes, start + 14);
        if (h >= 0 && h < 24 && m >= 0 && m < 60) return h;
      }
    }
  } else if (len === 10) {
    const s4 = bytes[start + 4];
    const s7 = bytes[start + 7];
    if ((s4 === 45 || s4 === 47) && (s7 === 45 || s7 === 47)) {
      if (
        twoDigitBytes(bytes, start) >= 19 &&
        twoDigitBytes(bytes, start + 2) >= 0 &&
        twoDigitBytes(bytes, start + 5) >= 1 &&
        twoDigitBytes(bytes, start + 8) >= 1
      ) {
        return 0;
      }
    }
    const s2 = bytes[start + 2];
    if ((s2 === 47 || s2 === 45 || s2 === 46) && bytes[start + 5] === s2) {
      if (
        twoDigitBytes(bytes, start) >= 1 &&
        twoDigitBytes(bytes, start + 3) >= 1 &&
        twoDigitBytes(bytes, start + 6) >= 19 &&
        twoDigitBytes(bytes, start + 8) >= 0
      ) {
        return 0;
      }
    }
  }
  return -2;
}

function parseHourBytes(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 0) return -1;
  if (len === 1) {
    const d = bytes[start] - 48;
    return d >= 0 && d <= 9 ? d : -2;
  }
  if (len === 2) {
    const a = bytes[start] - 48;
    const b = bytes[start + 1] - 48;
    if (a >= 0 && a <= 9 && b >= 0 && b <= 9) {
      const h = a * 10 + b;
      return h <= 23 ? h : -1;
    }
  }
  return -2;
}

function matchTimePeriodBytes(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 0) return -1;
  if (len === 19) {
    if (equalsAsciiBytes(bytes, start, end, 'Morning (9AM-11AM)')) return 2;
    if (equalsAsciiBytes(bytes, start, end, 'Evening (6PM-8PM)')) return 5;
    if (equalsAsciiBytes(bytes, start, end, 'Night (9PM-11PM)')) return 6;
    if (equalsAsciiBytes(bytes, start, end, 'Midnight (0AM-4AM)')) return 0;
    return -1;
  }
  if (len === 16 && equalsAsciiBytes(bytes, start, end, 'Noon (12PM-2PM)')) return 3;
  if (len === 19) return -1;
  if (len === 20) {
    if (equalsAsciiBytes(bytes, start, end, 'Midnight (12AM-4AM)')) return 0;
    if (equalsAsciiBytes(bytes, start, end, 'Afternoon (3PM-5PM)')) return 4;
    return -1;
  }
  if (len === 23 && equalsAsciiBytes(bytes, start, end, 'Early Morning (5AM-8AM)')) return 1;
  return -1;
}

function normalizeWrapupActionKey(raw: string): string {
  return raw
    .trim()
    .toLowerCase()
    .replace(/[_–—-]+/g, ' ')
    .replace(/\s+/g, ' ');
}

function matchDirectWrapupBytes(bytes: Uint8Array, start: number, end: number): number {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 16 && equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'not required now')) return 0;
  if (len === 17 && equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'disconnected call')) return 1;
  if (len === 16 && equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'never call again')) return 2;
  if (len === 11 && equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'out of area')) return 3;
  if (len === 21 && equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'not targeted customer')) return 4;
  if (len === 6 && equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'not tg')) return 4;
  return -1;
}

function isNullLikeWrapupBytes(bytes: Uint8Array, start: number, end: number): boolean {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  const len = end - start;
  if (len === 0) return true;
  if (len === 1) return bytes[start] === 45;
  if (len === 2) return equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'na');
  if (len === 3) {
    return (
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'n/a') ||
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'nil') ||
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'nan')
    );
  }
  if (len === 4) {
    return (
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'null') ||
      equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'none')
    );
  }
  if (len === 15) return equalsAsciiCaseInsensitiveBytes(bytes, start, end, 'wrap-up missing');
  return false;
}

function wrapupLabelToActionCode(label: string): number {
  const norm = normalizeWrapupActionKey(label);
  if (norm === 'not required now') return 0;
  if (norm === 'disconnected call') return 1;
  if (norm === 'never call again') return 2;
  if (norm === 'out of area') return 3;
  if (norm === 'not targeted customer' || norm === 'not tg') return 4;
  return -1;
}

function decodeByteSlice(decoder: TextDecoder, bytes: Uint8Array, start: number, end: number): string {
  const len = end - start;
  if (len <= 0) return '';
  let ascii = true;
  for (let i = start; i < end; i++) {
    if (bytes[i] >= 128) {
      ascii = false;
      break;
    }
  }
  if (ascii && len <= 128) {
    let out = '';
    for (let i = start; i < end; i++) {
      out += String.fromCharCode(bytes[i]);
    }
    return out;
  }
  return decoder.decode(bytes.subarray(start, end));
}

function incrementPeriodBucket(buckets: MutableCustomerBuckets, slot: number, periodBucket: number) {
  switch (periodBucket) {
    case 0:
      buckets.midnight[slot]++;
      break;
    case 1:
      buckets.earlyMorning[slot]++;
      break;
    case 2:
      buckets.morning[slot]++;
      break;
    case 3:
      buckets.noon[slot]++;
      break;
    case 4:
      buckets.afternoon[slot]++;
      break;
    case 5:
      buckets.evening[slot]++;
      break;
    case 6:
      buckets.night[slot]++;
      break;
  }
}

function incrementRecentPeriodBucket(buckets: MutableCustomerBuckets, slot: number, periodBucket: number) {
  switch (periodBucket) {
    case 0:
      buckets.recentMidnight[slot]++;
      break;
    case 1:
      buckets.recentEarlyMorning[slot]++;
      break;
    case 2:
      buckets.recentMorning[slot]++;
      break;
    case 3:
      buckets.recentNoon[slot]++;
      break;
    case 4:
      buckets.recentAfternoon[slot]++;
      break;
    case 5:
      buckets.recentEvening[slot]++;
      break;
    case 6:
      buckets.recentNight[slot]++;
      break;
  }
}

function incrementWrapupAction(buckets: MutableCustomerBuckets, slot: number, action: number) {
  switch (action) {
    case 0:
      buckets.notRequiredNow[slot]++;
      break;
    case 1:
      buckets.disconnectedCall[slot]++;
      break;
    case 2:
      buckets.neverCallAgain[slot]++;
      break;
    case 3:
      buckets.outOfArea[slot]++;
      break;
    case 4:
      buckets.notTargetedCustomer[slot]++;
      break;
  }
}

async function accumulateCustomerMappingSingleFile(params: {
  fileId: string;
  fileIndex?: number;
  file: File;
  cachedMeta?: CachedCombinerFileIndex;
  unifiedHeaders: string[];
  unifiedKeyMap: Map<string, number>;
  baseColumns: ColumnConfig[];
  applyRules: boolean;
  fileOverrides?: Record<number, Record<number, string>>;
  wrapupMap?: WrapupMapping;
  buckets: MutableCustomerBuckets;
  recentStartMs?: number | null;
  recentEndMs?: number | null;
  byteRangeStart?: number;
  byteRangeEnd?: number;
  rowHashes?: CustomerRowHashCollector;
  onProgress?: (bytesDone: number, rowsInFile: number, uniqueInBuckets: number) => void;
}): Promise<number> {
  const {
    fileId,
    fileIndex,
    file,
    cachedMeta,
    unifiedHeaders,
    unifiedKeyMap,
    baseColumns,
    applyRules,
    fileOverrides,
    wrapupMap,
    buckets,
    recentStartMs = null,
    recentEndMs = null,
    byteRangeStart,
    byteRangeEnd,
    rowHashes,
    onProgress,
  } = params;
  const hasRecentRangeFilter =
    recentStartMs !== null &&
    recentEndMs !== null &&
    Number.isFinite(recentStartMs) &&
    Number.isFinite(recentEndMs) &&
    recentEndMs >= recentStartMs;

  if (cachedMeta) combinerFileIndexCache.set(fileId, cachedMeta);

  const hasWrapupMap = Boolean(wrapupMap && Object.keys(wrapupMap).length > 0);
  const hasFileOverrides = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);
  let fileRowsProcessed = 0;
  let lastEmit = performance.now();

  const wrapupActionLookup = new Map<string, number>();
  let missingWrapupAction = -1;
  if (hasWrapupMap && wrapupMap) {
    for (const key in wrapupMap) {
      if (Object.prototype.hasOwnProperty.call(wrapupMap, key)) {
        const code = wrapupLabelToActionCode(wrapupMap[key]);
        wrapupActionLookup.set(key, code);
        const normKeyStr = normalizeWrapupActionKey(key);
        if (normKeyStr && !wrapupActionLookup.has(normKeyStr)) {
          wrapupActionLookup.set(normKeyStr, code);
        }
      }
    }
    const mappedMissing =
      wrapupActionLookup.get('Wrap-up Missing') ?? wrapupActionLookup.get('wrap up missing');
    if (mappedMissing !== undefined) missingWrapupAction = mappedMissing;
  }

  const resolveHeaderIndices = (fileHeaders: string[], rawSamples: string[][]) => {
    let msisdnCol = -1;
    let dtCol = -1;
    let genericDtCol = -1;
    let dateCol = -1;
    let hourCol = -1;
    let statusCol = -1;
    let callStatusCol = -1;
    let fallbackStatusCol = -1;
    let talkMapCol = -1;
    let periodCol = -1;
    let wrapCol = -1;
    let talkSecCol = -1;
    let talkSecPluralCol = -1;
    let durationCol = -1;
    const inputStatusCols: number[] = [];

    fileHeaders.forEach((h, i) => {
      const k = normKey(h);
      if (
        k === 'leadstatus' ||
        k === 'customerstatusdetails' ||
        k === 'customerstatusdetail' ||
        k === 'finalcustomerstatus' ||
        k === 'customerstatus' ||
        k === 'statusdetails'
      ) {
        inputStatusCols.push(i);
      }
      if (
        msisdnCol === -1 &&
        (k === 'msisdn' ||
          k === 'customernumber' ||
          k === 'phonenumber' ||
          k === 'phone' ||
          k === 'mobileno' ||
          k === 'mobile' ||
          k === 'callernumber' ||
          k === 'callingnumber' ||
          k === 'destinationnumber')
      ) {
        msisdnCol = i;
      } else if (
        dtCol === -1 &&
        (k === 'universaldatetime' ||
          k === 'universaldate' ||
          (k.includes('universal') && (k.includes('date') || k.includes('time'))))
      ) {
        dtCol = i;
      } else if (
        genericDtCol === -1 &&
        (k === 'datetime' ||
          k === 'calldatetime' ||
          k === 'timestamp' ||
          k === 'calltime' ||
          k === 'startdatetime' ||
          k === 'starttime' ||
          k === 'callstart')
      ) {
        genericDtCol = i;
      } else if (dateCol === -1 && (k === 'date' || k === 'calldate' || k === 'recorddate')) {
        dateCol = i;
      } else if (hourCol === -1 && (k === 'hour' || k === 'hr' || k === 'callhour')) {
        hourCol = i;
      } else if (statusCol === -1 && k === 'status') {
        statusCol = i;
      } else if (callStatusCol === -1 && k === 'callstatus') {
        callStatusCol = i;
      } else if (
        fallbackStatusCol === -1 &&
        (k === 'leadstatus' || k === 'statusdetails' || k === 'customerstatus')
      ) {
        fallbackStatusCol = i;
      } else if (talkMapCol === -1 && (k === 'talktimemapping' || k === 'talktimemap')) {
        talkMapCol = i;
      } else if (periodCol === -1 && (k === 'timeperiod' || k === 'period')) {
        periodCol = i;
      } else if (
        wrapCol === -1 &&
        (k === 'wrapupdescription' || k === 'wrapupdesc' || k === 'wrapup' || k === 'disposition')
      ) {
        wrapCol = i;
      } else if (
        talkSecCol === -1 &&
        (k === 'talktimeinsec' || k === 'talktimesec' || k === 'talktime')
      ) {
        talkSecCol = i;
      } else if (
        talkSecPluralCol === -1 &&
        (k === 'talktimeinseconds' || k === 'talktimeseconds')
      ) {
        talkSecPluralCol = i;
      } else if (
        durationCol === -1 &&
        (k === 'duration' ||
          k === 'callduration' ||
          k === 'durationinsec' ||
          k === 'durationsec' ||
          k === 'durationinseconds' ||
          k === 'durationseconds')
      ) {
        durationCol = i;
      }
    });

    if (dtCol === -1 && genericDtCol >= 0) {
      dtCol = genericDtCol;
    }
    if (dtCol === -1 && dateCol >= 0) {
      dtCol = dateCol;
      dateCol = -1;
    }
    if (statusCol === -1 && callStatusCol >= 0) {
      statusCol = callStatusCol;
    }
    if (statusCol === -1 && fallbackStatusCol >= 0) {
      statusCol = fallbackStatusCol;
    }

    const fileColToUnified = fileHeaders.map(
      (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
    );
    const unifiedToFileCol = new Map<number, number>();
    fileColToUnified.forEach((uIdx, fIdx) => {
      if (uIdx >= 0) unifiedToFileCol.set(uIdx, fIdx);
    });

    if (msisdnCol === -1) {
      const uMsisdn = unifiedHeaders.findIndex((uh) => {
        const uk = normKey(uh);
        return uk === 'msisdn' || uk === 'customernumber' || uk === 'phonenumber' || uk === 'phone';
      });
      if (uMsisdn >= 0) {
        const f = unifiedToFileCol.get(uMsisdn);
        if (f !== undefined && f >= 0) msisdnCol = f;
      }
    }
    if (dtCol === -1) {
      const uDt = unifiedHeaders.findIndex((uh) => {
        const uk = normKey(uh);
        return uk === 'universaldatetime' || uk === 'universaldate' || uk === 'datetime';
      });
      if (uDt >= 0) {
        const f = unifiedToFileCol.get(uDt);
        if (f !== undefined && f >= 0) dtCol = f;
      }
    }
    if (dateCol === -1) {
      const uDate = unifiedHeaders.findIndex((uh) => {
        const uk = normKey(uh);
        return uk === 'date' || uk === 'calldate';
      });
      if (uDate >= 0) {
        const f = unifiedToFileCol.get(uDate);
        if (f !== undefined && f >= 0) dateCol = f;
      }
    }
    if (statusCol === -1) {
      const uStatus = unifiedHeaders.findIndex((uh) => normKey(uh) === 'status');
      if (uStatus >= 0) {
        const f = unifiedToFileCol.get(uStatus);
        if (f !== undefined && f >= 0) statusCol = f;
      }
    }

    let dtHint: 'DMY' | 'MDY' = 'DMY';
    let expMonthKey: string | null = null;
    if (applyRules && baseColumns.length > 0) {
      const { fileTimeCtx } = buildPerFileColumnsAndContext(
        baseColumns,
        unifiedHeaders,
        file.name,
        fileColToUnified,
        rawSamples
      );
      if (fileTimeCtx) {
        dtHint = fileTimeCtx.dtDateOrderHint;
        expMonthKey = fileTimeCtx.expectedMonthKey ?? null;
      }
    }

    const talkTimeCol =
      talkSecCol >= 0 ? talkSecCol : talkSecPluralCol >= 0 ? talkSecPluralCol : durationCol;

    const neededCols = [
      msisdnCol,
      dtCol,
      dateCol,
      hourCol,
      statusCol,
      talkMapCol,
      periodCol,
      wrapCol,
      talkSecCol,
      talkTimeCol,
      ...inputStatusCols,
    ];
    const neededMask = new Uint8Array(fileHeaders.length);
    let maxNeededCol = -1;
    const uniqueNeededCols: number[] = [];
    for (const cIdx of neededCols) {
      if (cIdx >= 0 && cIdx < fileHeaders.length && neededMask[cIdx] === 0) {
        neededMask[cIdx] = 1;
        uniqueNeededCols.push(cIdx);
        if (cIdx > maxNeededCol) maxNeededCol = cIdx;
      }
    }

    const uLen = unifiedHeaders.length;
    const unifiedColMap = new Int32Array(uLen);
    for (let u = 0; u < uLen; u++) {
      unifiedColMap[u] = unifiedToFileCol.get(u) ?? -1;
    }

    return {
      msisdnCol,
      dtCol,
      dateCol,
      hourCol,
      statusCol,
      talkMapCol,
      periodCol,
      wrapCol,
      talkSecCol,
      talkTimeCol,
      inputStatusCols,
      unifiedToFileCol,
      unifiedColMap,
      fileColCount: fileHeaders.length,
      dtHint,
      expMonthKey,
      neededMask,
      maxNeededCol,
      uniqueNeededCols,
    };
  };

  const recordRowHashFromStrings = (rawRow: string[], uColMap: Int32Array) => {
    if (!rowHashes) return;
    let h1 = 0x811c9dc5;
    let h2 = 0x9e3779b1;
    const uLen = uColMap.length;
    for (let u = 0; u < uLen; u++) {
      const fIdx = uColMap[u];
      const s = fIdx >= 0 ? (rawRow[fIdx] ?? '') : '';
      for (let i = 0; i < s.length; i++) {
        const ch = s.charCodeAt(i);
        h1 ^= ch;
        h1 = Math.imul(h1, 0x01000193);
        h2 ^= ch + ((h2 << 6) >>> 0) + (h2 >>> 2);
        h2 = Math.imul(h2, 0x85ebca6b);
      }
      h1 ^= 0x1f;
      h1 = Math.imul(h1, 0x01000193);
      h2 ^= 0x1f + u;
      h2 = Math.imul(h2, 0x85ebca6b);
    }
    const hi = h1 >>> 0;
    const lo = h2 >>> 0;
    if (rowHashes.seen.add(hi, lo)) {
      rowHashes.uniquePairs.push(hi, lo);
    } else {
      rowHashes.duplicates++;
    }
  };

  const accumulateRawRow = (
    rowIndex: number,
    src: string[],
    idxInfo: ReturnType<typeof resolveHeaderIndices>
  ) => {
    fileRowsProcessed++;

    let rawRow = src;
    const ov = hasFileOverrides ? fileOverrides![rowIndex] : undefined;
    if (ov) {
      rawRow = src.slice();
      for (const uKey in ov) {
        const fIdx = idxInfo.unifiedToFileCol.get(Number(uKey));
        if (fIdx !== undefined) rawRow[fIdx] = ov[uKey];
      }
    }

    if (rowHashes) {
      recordRowHashFromStrings(rawRow, idxInfo.unifiedColMap);
    }

    if (idxInfo.msisdnCol < 0) return;

    const msisdnKey = extractTrimmedMsisdnKey(rawRow[idxInfo.msisdnCol]);
    if (!msisdnKey) return;

    const slot = ensureStringBucketSlot(buckets, msisdnKey);

    if (fileIndex !== undefined && fileIndex >= 0) {
      markCustomerFile(buckets, slot, fileIndex);
    }

    // Dialed = count of non-empty Universal_Date_time
    const rawDt = idxInfo.dtCol >= 0 ? (rawRow[idxInfo.dtCol] ?? '') : '';
    let parsedDtMs: number | null = null;
    let hasDialEvent = false;
    if (rawDt && hasNonWhitespaceAscii(rawDt)) {
      buckets.dialed[slot]++;
      hasDialEvent = true;
      parsedDtMs = parseDateTimeTimestampMs(rawDt, idxInfo.dtHint, idxInfo.expMonthKey);
      if (parsedDtMs !== null && Number.isFinite(parsedDtMs)) {
        if (parsedDtMs > buckets.maxDialDateMs[slot]) {
          buckets.maxDialDateMs[slot] = parsedDtMs;
        }
        if (parsedDtMs < buckets.minObservedDateMs) buckets.minObservedDateMs = parsedDtMs;
        if (parsedDtMs > buckets.maxObservedDateMs) buckets.maxObservedDateMs = parsedDtMs;
      }
    }
    let rangeTsMs: number | null = parsedDtMs;
    if (rangeTsMs === null && idxInfo.dateCol >= 0 && (hasRecentRangeFilter || idxInfo.dtCol < 0)) {
      const rawDateFallback = rawRow[idxInfo.dateCol] ?? '';
      if (rawDateFallback && hasNonWhitespaceAscii(rawDateFallback)) {
        if (idxInfo.dtCol < 0) hasDialEvent = true;
        const fbMs = parseDateTimeTimestampMs(rawDateFallback, idxInfo.dtHint, idxInfo.expMonthKey);
        if (fbMs !== null && Number.isFinite(fbMs)) {
          rangeTsMs = fbMs;
          if (fbMs < buckets.minObservedDateMs) buckets.minObservedDateMs = fbMs;
          if (fbMs > buckets.maxObservedDateMs) buckets.maxObservedDateMs = fbMs;
        }
      }
    }
    const inRecentRange =
      hasRecentRangeFilter &&
      hasDialEvent &&
      rangeTsMs !== null &&
      Number.isFinite(rangeTsMs) &&
      rangeTsMs >= recentStartMs! &&
      rangeTsMs <= recentEndMs!;

    // Talktime_In_Sec (needed only for applyRules checks)
    let talkSec = NaN;
    if (applyRules && idxInfo.talkSecCol >= 0) {
      const rt = rawRow[idxInfo.talkSecCol];
      if (isNullLikeValue(rt)) {
        talkSec = 0;
      } else {
        const trimmedRt = rt.trim();
        const fastNum = Number(trimmedRt);
        if (Number.isFinite(fastNum) && trimmedRt !== '') {
          talkSec = fastNum;
        } else {
          const n = Number(trimmedRt.replace(/,/g, ''));
          talkSec = Number.isFinite(n) ? n : NaN;
        }
      }
    }

    // Total Talk Time value (uses Talktime_In_Sec, falling back to Duration if absent)
    let talkTimeVal = 0;
    if (idxInfo.talkTimeCol >= 0) {
      if (applyRules && idxInfo.talkTimeCol === idxInfo.talkSecCol) {
        if (Number.isFinite(talkSec)) {
          talkTimeVal = talkSec > 0 ? talkSec : 0;
        } else {
          const parsedDur = parseDurationToSeconds(rawRow[idxInfo.talkTimeCol]);
          talkTimeVal = Number.isFinite(parsedDur) && parsedDur > 0 ? parsedDur : 0;
        }
      } else {
        const parsedDur = parseDurationToSeconds(rawRow[idxInfo.talkTimeCol]);
        talkTimeVal = Number.isFinite(parsedDur) && parsedDur > 0 ? parsedDur : 0;
      }
    }
    if (talkTimeVal > 0) {
      buckets.totalTalkSec[slot] += talkTimeVal;
    }

    // Status
    let isAns = false;
    if (idxInfo.statusCol >= 0) {
      const rawStatus = rawRow[idxInfo.statusCol] ?? '';
      if (isStatusAnsweredFast(rawStatus)) {
        buckets.ans[slot]++;
        isAns = true;
      }
    }

    if (isAns && parsedDtMs !== null && Number.isFinite(parsedDtMs)) {
      if (parsedDtMs > buckets.maxTalkingDateMs[slot]) {
        buckets.maxTalkingDateMs[slot] = parsedDtMs;
      }
    }

    // talktime_mapping (auto-computed from Talktime_In_Sec > 0 when rules enabled)
    let talkMapBucket = -1; // 0=s30, 1=s30Plus, 2=s45Plus, 3=s80Plus
    if (applyRules && idxInfo.talkSecCol >= 0 && Number.isFinite(talkSec)) {
      if (talkSec > 80) talkMapBucket = 3;
      else if (talkSec > 45) talkMapBucket = 2;
      else if (talkSec > 30) talkMapBucket = 1;
      else if (talkSec > 0) talkMapBucket = 0;
    } else if (idxInfo.talkMapCol >= 0) {
      const tm = (rawRow[idxInfo.talkMapCol] ?? '').trim();
      if (tm === '30S') talkMapBucket = 0;
      else if (tm === '30+ S') talkMapBucket = 1;
      else if (tm === '45+ S') talkMapBucket = 2;
      else if (tm === '80+ S') talkMapBucket = 3;
    }

    if (talkMapBucket === 0) buckets.s30[slot]++;
    else if (talkMapBucket === 1) buckets.s30Plus[slot]++;
    else if (talkMapBucket === 2) buckets.s45Plus[slot]++;
    else if (talkMapBucket === 3) buckets.s80Plus[slot]++;

    // Time_Period resolved directly to bucket index 0..6 (reusing already-parsed timestamp when available)
    let periodBucket = -1;
    if (applyRules) {
      const hasTalkSecCol = idxInfo.talkSecCol >= 0 && Number.isFinite(talkSec);
      if (hasTalkSecCol ? talkSec > 0 : idxInfo.dtCol >= 0 || idxInfo.hourCol >= 0) {
        let h: number | null =
          parsedDtMs !== null && Number.isFinite(parsedDtMs)
            ? utcHourFromMs(parsedDtMs)
            : idxInfo.dtCol >= 0
              ? extractHourFromDateTime(rawDt, idxInfo.dtHint, idxInfo.expMonthKey)
              : null;
        if (h === null && idxInfo.hourCol >= 0) {
          h = extractHourSmart(rawRow[idxInfo.hourCol], idxInfo.dtHint, idxInfo.expMonthKey);
        }
        periodBucket = hourToPeriodBucket(h);
      } else if (!hasTalkSecCol && idxInfo.periodCol >= 0) {
        periodBucket = periodStringToBucket(rawRow[idxInfo.periodCol] ?? '');
      }
    } else if (idxInfo.periodCol >= 0) {
      periodBucket = periodStringToBucket(rawRow[idxInfo.periodCol] ?? '');
    }
    if (periodBucket >= 0) incrementPeriodBucket(buckets, slot, periodBucket);

    if (inRecentRange) {
      buckets.recentDial[slot]++;
      if (isAns) {
        buckets.recentAns[slot]++;
      }
      if (talkTimeVal > 0) {
        buckets.recentTotalTalkSec[slot] += talkTimeVal;
      }
      if (talkMapBucket === 0) buckets.recentS30[slot]++;
      else if (talkMapBucket === 1) buckets.recentS30Plus[slot]++;
      else if (talkMapBucket === 2) buckets.recentS45Plus[slot]++;
      else if (talkMapBucket === 3) buckets.recentS80Plus[slot]++;
      if (periodBucket >= 0) incrementRecentPeriodBucket(buckets, slot, periodBucket);
    }

    // Wrap-up Description (disposition + DND)
    if (idxInfo.wrapCol >= 0) {
      const rawWrap = rawRow[idxInfo.wrapCol] ?? '';
      const isMissing =
        applyRules &&
        idxInfo.talkSecCol >= 0 &&
        Number.isFinite(talkSec) &&
        talkSec > 0 &&
        isNullLikeWrapup(rawWrap);
      if (isMissing) {
        if (missingWrapupAction >= 0) incrementWrapupAction(buckets, slot, missingWrapupAction);
      } else if (hasWrapupMap) {
        let mappedAct = wrapupActionLookup.get(rawWrap);
        if (mappedAct === undefined) {
          const normRaw = normalizeWrapupActionKey(rawWrap);
          mappedAct = wrapupActionLookup.get(normRaw);
          if (mappedAct === undefined) mappedAct = wrapupLabelToActionCode(normRaw);
        }
        if (mappedAct >= 0) incrementWrapupAction(buckets, slot, mappedAct);
      } else {
        const action = wrapupLabelToActionCode(rawWrap);
        if (action >= 0) incrementWrapupAction(buckets, slot, action);
      }
    }

    // Preserve explicit/known customer/lead status values present in uploaded files
    if (idxInfo.inputStatusCols.length > 0) {
      for (let k = 0; k < idxInfo.inputStatusCols.length; k++) {
        const rawInStat = rawRow[idxInfo.inputStatusCols[k]];
        if (rawInStat) recordCustomerInputStatus(buckets, slot, rawInStat);
      }
    }
  };

  const isCsv = file.name.toLowerCase().endsWith('.csv');
  if (isCsv) {
    const csvMeta = await getCombinerCsvMetaFast(fileId, file);
    const fileHeaders = csvMeta.headers;
    const delimiter = csvMeta.delimiter;
    const idxInfo = resolveHeaderIndices(fileHeaders, csvMeta.sampleRows);
    const fileColCount = fileHeaders.length;
    const srcScratch = new Array<string>(fileColCount).fill('');

    const rangeStart = Math.max(csvMeta.headerEndByte, byteRangeStart ?? csvMeta.headerEndByte);
    const rangeEnd = Math.min(file.size, byteRangeEnd ?? file.size);
    if (rangeStart >= rangeEnd) {
      onProgress?.(0, 0, buckets.count);
      return 0;
    }

    const totalRangeBytes = rangeEnd - rangeStart;
    const utf8Decoder = new TextDecoder('utf-8');
    const delimByte = delimiter.length === 1 ? delimiter.charCodeAt(0) : -1;
    const canUsePureByteScan = delimByte >= 0 && !hasFileOverrides;

    if (canUsePureByteScan) {
      const colStarts = new Int32Array(fileColCount);
      const colEnds = new Int32Array(fileColCount);
      const msisdnC = idxInfo.msisdnCol;
      const dtC = idxInfo.dtCol;
      const dateC = idxInfo.dateCol;
      const hourC = idxInfo.hourCol;
      const statusC = idxInfo.statusCol;
      const talkMapC = idxInfo.talkMapCol;
      const periodC = idxInfo.periodCol;
      const wrapC = idxInfo.wrapCol;
      const talkSecC = idxInfo.talkSecCol;
      const talkTimeC = idxInfo.talkTimeCol;
      const inStatCols = idxInfo.inputStatusCols;
      const inStatLen = inStatCols.length;
      const maxCol = rowHashes ? Math.max(idxInfo.maxNeededCol, fileColCount - 1) : idxInfo.maxNeededCol;
      const uColMap = idxInfo.unifiedColMap;
      const uColLen = uColMap.length;
      const dtHint = idxInfo.dtHint;
      const expMonthKey = idxInfo.expMonthKey;

      const processUnquotedBytesLine = (
        bytes: Uint8Array,
        lineStart: number,
        lineEnd: number
      ): boolean => {
        if (lineEnd > lineStart && bytes[lineEnd - 1] === 13) lineEnd--;
        if (lineEnd <= lineStart) return true;

        let col = 0;
        let fStart = lineStart;
        for (let i = lineStart; i < lineEnd; i++) {
          const b = bytes[i];
          if (b === 34 || (rowHashes && b >= 128)) return false; // Quote or non-ASCII -> fallback string parser
          if (b === delimByte) {
            if (col <= maxCol) {
              colStarts[col] = fStart;
              colEnds[col] = i;
            }
            col++;
            fStart = i + 1;
            if (col > maxCol) break;
          }
        }
        if (col <= maxCol) {
          colStarts[col] = fStart;
          colEnds[col] = lineEnd;
          col++;
          while (col <= maxCol) {
            colStarts[col] = 0;
            colEnds[col] = 0;
            col++;
          }
        }

        fileRowsProcessed++;
        if (rowHashes) {
          let h1 = 0x811c9dc5;
          let h2 = 0x9e3779b1;
          for (let u = 0; u < uColLen; u++) {
            const fCol = uColMap[u];
            if (fCol >= 0 && fCol < fileColCount) {
              const cS = colStarts[fCol];
              const cE = colEnds[fCol];
              for (let k = cS; k < cE; k++) {
                const ch = bytes[k];
                h1 ^= ch;
                h1 = Math.imul(h1, 0x01000193);
                h2 ^= ch + ((h2 << 6) >>> 0) + (h2 >>> 2);
                h2 = Math.imul(h2, 0x85ebca6b);
              }
            }
            h1 ^= 0x1f;
            h1 = Math.imul(h1, 0x01000193);
            h2 ^= 0x1f + u;
            h2 = Math.imul(h2, 0x85ebca6b);
          }
          const hi = h1 >>> 0;
          const lo = h2 >>> 0;
          if (rowHashes.seen.add(hi, lo)) {
            rowHashes.uniquePairs.push(hi, lo);
          } else {
            rowHashes.duplicates++;
          }
        }
        if (msisdnC < 0) return true;

        const mS = colStarts[msisdnC];
        const mE = colEnds[msisdnC];
        const mRes = parseValidMsisdnBytesFast(bytes, mS, mE);
        if (mRes === -1) return true;

        let slot: number;
        if (mRes >= 0) {
          slot = ensureNumericBucketSlot(buckets, mRes);
        } else {
          const key = extractTrimmedMsisdnKey(decodeByteSlice(utf8Decoder, bytes, mS, mE));
          if (!key) return true;
          slot = ensureStringBucketSlot(buckets, key);
        }

        if (fileIndex !== undefined && fileIndex >= 0) {
          markCustomerFile(buckets, slot, fileIndex);
        }

        // Dialed
        let dtS = 0;
        let dtE = 0;
        let hasDt = false;
        let rowTsMs: number | null = null;
        let hasDialForRange = false;
        if (dtC >= 0) {
          dtS = colStarts[dtC];
          dtE = colEnds[dtC];
          hasDt = hasNonWhitespaceBytes(bytes, dtS, dtE);
          if (hasDt) {
            buckets.dialed[slot]++;
            hasDialForRange = true;
            rowTsMs = extractTimestampMsFromBytes(bytes, dtS, dtE, dtHint, expMonthKey);
            if (rowTsMs !== null && Number.isFinite(rowTsMs)) {
              if (rowTsMs > buckets.maxDialDateMs[slot]) {
                buckets.maxDialDateMs[slot] = rowTsMs;
              }
              if (rowTsMs < buckets.minObservedDateMs) buckets.minObservedDateMs = rowTsMs;
              if (rowTsMs > buckets.maxObservedDateMs) buckets.maxObservedDateMs = rowTsMs;
            }
          }
        }
        let rangeTsMs: number | null = rowTsMs;
        if (rangeTsMs === null && dateC >= 0 && (hasRecentRangeFilter || dtC < 0)) {
          const dS = colStarts[dateC];
          const dE = colEnds[dateC];
          if (hasNonWhitespaceBytes(bytes, dS, dE)) {
            if (dtC < 0) hasDialForRange = true;
            const fbMs = extractTimestampMsFromBytes(bytes, dS, dE, dtHint, expMonthKey);
            if (fbMs !== null && Number.isFinite(fbMs)) {
              rangeTsMs = fbMs;
              if (fbMs < buckets.minObservedDateMs) buckets.minObservedDateMs = fbMs;
              if (fbMs > buckets.maxObservedDateMs) buckets.maxObservedDateMs = fbMs;
            }
          }
        }
        const inRecentRange =
          hasRecentRangeFilter &&
          hasDialForRange &&
          rangeTsMs !== null &&
          Number.isFinite(rangeTsMs) &&
          rangeTsMs >= recentStartMs! &&
          rangeTsMs <= recentEndMs!;

        // Talktime_In_Sec
        let talkSec = NaN;
        if (applyRules && talkSecC >= 0) {
          const tsS = colStarts[talkSecC];
          const tsE = colEnds[talkSecC];
          const fastVal = parseTalktimeBytes(bytes, tsS, tsE);
          if (fastVal === -1e15) {
            const trimmedRt = decodeByteSlice(utf8Decoder, bytes, tsS, tsE).trim();
            const n = Number(trimmedRt.replace(/,/g, ''));
            talkSec = Number.isFinite(n) ? n : NaN;
          } else {
            talkSec = fastVal;
          }
        }

        // Total Talk Time value (Talktime_In_Sec with fallback to Duration)
        let talkTimeVal = 0;
        if (talkTimeC >= 0) {
          if (applyRules && talkTimeC === talkSecC) {
            if (Number.isFinite(talkSec)) {
              talkTimeVal = talkSec > 0 ? talkSec : 0;
            } else {
              const clk = parseClockDurationBytes(bytes, colStarts[talkTimeC], colEnds[talkTimeC]);
              talkTimeVal = Number.isFinite(clk) && clk > 0 ? clk : 0;
            }
          } else {
            const ttS = colStarts[talkTimeC];
            const ttE = colEnds[talkTimeC];
            const fastTt = parseTalktimeBytes(bytes, ttS, ttE);
            if (fastTt === -1e15) {
              const parsedDur = parseDurationToSeconds(decodeByteSlice(utf8Decoder, bytes, ttS, ttE));
              talkTimeVal = Number.isFinite(parsedDur) && parsedDur > 0 ? parsedDur : 0;
            } else if (Number.isNaN(fastTt)) {
              const clk = parseClockDurationBytes(bytes, ttS, ttE);
              talkTimeVal = Number.isFinite(clk) && clk > 0 ? clk : 0;
            } else if (fastTt > 0) {
              talkTimeVal = fastTt;
            }
          }
        }
        if (talkTimeVal > 0) {
          buckets.totalTalkSec[slot] += talkTimeVal;
        }

        // Status
        let isAns = false;
        if (statusC >= 0) {
          if (isStatusAnsweredBytes(bytes, colStarts[statusC], colEnds[statusC], applyRules)) {
            buckets.ans[slot]++;
            isAns = true;
          }
        }

        if (isAns && rowTsMs !== null && Number.isFinite(rowTsMs)) {
          if (rowTsMs > buckets.maxTalkingDateMs[slot]) {
            buckets.maxTalkingDateMs[slot] = rowTsMs;
          }
        }

        // talktime_mapping (auto-computed from Talktime_In_Sec > 0 when rules enabled)
        let talkMapBucket = -1; // 0=s30, 1=s30Plus, 2=s45Plus, 3=s80Plus
        if (applyRules && talkSecC >= 0 && Number.isFinite(talkSec)) {
          if (talkSec > 80) talkMapBucket = 3;
          else if (talkSec > 45) talkMapBucket = 2;
          else if (talkSec > 30) talkMapBucket = 1;
          else if (talkSec > 0) talkMapBucket = 0;
        } else if (talkMapC >= 0) {
          const tm = matchTalktimeMapBytes(bytes, colStarts[talkMapC], colEnds[talkMapC]);
          if (tm === 0) talkMapBucket = 0;
          else if (tm === 1) talkMapBucket = 1;
          else if (tm === 2) talkMapBucket = 2;
          else if (tm === 3) talkMapBucket = 3;
        }

        if (talkMapBucket === 0) buckets.s30[slot]++;
        else if (talkMapBucket === 1) buckets.s30Plus[slot]++;
        else if (talkMapBucket === 2) buckets.s45Plus[slot]++;
        else if (talkMapBucket === 3) buckets.s80Plus[slot]++;

        // Time_Period (reusing already-parsed rowTsMs to skip redundant byte/string scanning)
        let periodBucket = -1;
        if (applyRules) {
          const hasTalkSecVal = talkSecC >= 0 && Number.isFinite(talkSec);
          if (hasTalkSecVal ? talkSec > 0 : dtC >= 0 || hourC >= 0) {
            let h = -1;
            if (rowTsMs !== null && Number.isFinite(rowTsMs)) {
              h = utcHourFromMs(rowTsMs);
            } else if (dtC >= 0 && hasDt) {
              const fastH = extractHourFromDateTimeBytes(bytes, dtS, dtE);
              if (fastH >= 0) h = fastH;
              else if (fastH === -2) {
                const sDt = decodeByteSlice(utf8Decoder, bytes, dtS, dtE);
                h = extractHourFromDateTime(sDt, dtHint, expMonthKey) ?? -1;
              }
            }
            if (h === -1 && hourC >= 0) {
              const fh = parseHourBytes(bytes, colStarts[hourC], colEnds[hourC]);
              if (fh >= 0) h = fh;
              else if (fh === -2) {
                const sh = decodeByteSlice(utf8Decoder, bytes, colStarts[hourC], colEnds[hourC]);
                h = extractHourSmart(sh, dtHint, expMonthKey) ?? -1;
              }
            }
            periodBucket = h >= 0 ? hourToPeriodBucket(h) : -1;
          } else if (!hasTalkSecVal && periodC >= 0) {
            periodBucket = matchTimePeriodBytes(bytes, colStarts[periodC], colEnds[periodC]);
          }
        } else if (periodC >= 0) {
          periodBucket = matchTimePeriodBytes(bytes, colStarts[periodC], colEnds[periodC]);
        }
        if (periodBucket >= 0) incrementPeriodBucket(buckets, slot, periodBucket);

        if (inRecentRange) {
          buckets.recentDial[slot]++;
          if (isAns) {
            buckets.recentAns[slot]++;
          }
          if (talkTimeVal > 0) {
            buckets.recentTotalTalkSec[slot] += talkTimeVal;
          }
          if (talkMapBucket === 0) buckets.recentS30[slot]++;
          else if (talkMapBucket === 1) buckets.recentS30Plus[slot]++;
          else if (talkMapBucket === 2) buckets.recentS45Plus[slot]++;
          else if (talkMapBucket === 3) buckets.recentS80Plus[slot]++;
          if (periodBucket >= 0) incrementRecentPeriodBucket(buckets, slot, periodBucket);
        }

        // Wrap-up Description
        if (wrapC >= 0) {
          const wS = colStarts[wrapC];
          const wE = colEnds[wrapC];
          const isMissing =
            applyRules &&
            talkSecC >= 0 &&
            Number.isFinite(talkSec) &&
            talkSec > 0 &&
            isNullLikeWrapupBytes(bytes, wS, wE);
          if (isMissing) {
            if (missingWrapupAction >= 0) incrementWrapupAction(buckets, slot, missingWrapupAction);
          } else if (hasWrapupMap) {
            const rawWrap = decodeByteSlice(utf8Decoder, bytes, wS, wE);
            let mappedAct = wrapupActionLookup.get(rawWrap);
            if (mappedAct === undefined) {
              const normRaw = normalizeWrapupActionKey(rawWrap);
              mappedAct = wrapupActionLookup.get(normRaw);
              if (mappedAct === undefined) mappedAct = wrapupLabelToActionCode(normRaw);
            }
            if (mappedAct >= 0) incrementWrapupAction(buckets, slot, mappedAct);
          } else {
            const action = matchDirectWrapupBytes(bytes, wS, wE);
            if (action >= 0) incrementWrapupAction(buckets, slot, action);
          }
        }

        // Preserve explicit/known customer/lead status values present in uploaded files
        if (inStatLen > 0) {
          for (let k = 0; k < inStatLen; k++) {
            const cIdx = inStatCols[k];
            const iS = colStarts[cIdx];
            const iE = colEnds[cIdx];
            if (hasNonWhitespaceBytes(bytes, iS, iE)) {
              recordCustomerInputStatus(
                buckets,
                slot,
                decodeByteSlice(utf8Decoder, bytes, iS, iE)
              );
            }
          }
        }

        return true;
      };

      const processFallbackLine = (bytes: Uint8Array, lineStart: number, lineEnd: number) => {
        if (lineEnd > lineStart && bytes[lineEnd - 1] === 13) lineEnd--;
        if (lineEnd <= lineStart) return;
        const text = utf8Decoder.decode(bytes.subarray(lineStart, lineEnd));
        if (rowHashes) {
          splitCsvLineRangeInto(text, 0, text.length, delimiter, fileColCount, srcScratch);
        } else {
          splitCsvLineSelectedInto(
            text,
            0,
            text.length,
            delimiter,
            fileColCount,
            idxInfo.neededMask,
            idxInfo.maxNeededCol,
            srcScratch
          );
        }
        accumulateRawRow(0, srcScratch, idxInfo);
      };

      // Check boundary before rangeStart: skip partial line belonging to previous slice
      let readCursor = rangeStart;
      if (rangeStart > csvMeta.headerEndByte) {
        const prevByteArr = new Uint8Array(
          await file.slice(rangeStart - 1, rangeStart).arrayBuffer()
        );
        if (prevByteArr.length > 0 && prevByteArr[0] !== 10) {
          // Previous slice owns the line crossing rangeStart; skip forward to first '\n'
          let skipOffset = rangeStart;
          let foundNl = -1;
          while (skipOffset < rangeEnd) {
            const probeEnd = Math.min(rangeEnd, skipOffset + 65_536);
            const probe = new Uint8Array(await file.slice(skipOffset, probeEnd).arrayBuffer());
            const nl = probe.indexOf(10);
            if (nl !== -1) {
              foundNl = skipOffset + nl + 1;
              break;
            }
            skipOffset = probeEnd;
          }
          if (foundNl === -1) {
            onProgress?.(totalRangeBytes, 0, buckets.count);
            return 0;
          }
          readCursor = foundNl;
        }
      }

      const CHUNK = 32 * 1024 * 1024;
      let leftoverBytes: Uint8Array | null = null;

      while (readCursor < rangeEnd) {
        const end = Math.min(rangeEnd, readCursor + CHUNK);
        const rawBuf = await file.slice(readCursor, end).arrayBuffer();
        const chunkBytes = new Uint8Array(rawBuf);
        let bytes: Uint8Array;
        if (leftoverBytes && leftoverBytes.length > 0) {
          bytes = new Uint8Array(leftoverBytes.length + chunkBytes.length);
          bytes.set(leftoverBytes, 0);
          bytes.set(chunkBytes, leftoverBytes.length);
          leftoverBytes = null;
        } else {
          bytes = chunkBytes;
        }

        let pos = 0;
        const len = bytes.length;
        while (pos < len) {
          const nl = bytes.indexOf(10, pos);
          if (nl === -1) break;
          if (!processUnquotedBytesLine(bytes, pos, nl)) {
            processFallbackLine(bytes, pos, nl);
          }
          pos = nl + 1;
        }

        if (pos < len) {
          leftoverBytes = bytes.slice(pos);
        }
        readCursor = end;

        if (onProgress) {
          const now = performance.now();
          if (now - lastEmit > 100) {
            onProgress(readCursor - rangeStart, fileRowsProcessed, buckets.count);
            lastEmit = now;
          }
        }
      }

      // If a line started inside [rangeStart, rangeEnd) and crosses rangeEnd, complete it from lookahead
      if (leftoverBytes && leftoverBytes.length > 0) {
        if (rangeEnd < file.size) {
          let lookOffset = rangeEnd;
          const tailPieces: Uint8Array[] = [leftoverBytes];
          while (lookOffset < file.size) {
            const lookEnd = Math.min(file.size, lookOffset + 65_536);
            const look = new Uint8Array(await file.slice(lookOffset, lookEnd).arrayBuffer());
            const nl = look.indexOf(10);
            if (nl !== -1) {
              tailPieces.push(look.subarray(0, nl));
              break;
            }
            tailPieces.push(look);
            lookOffset = lookEnd;
          }
          let totalTailLen = 0;
          for (const p of tailPieces) totalTailLen += p.length;
          const mergedTail = new Uint8Array(totalTailLen);
          let off = 0;
          for (const p of tailPieces) {
            mergedTail.set(p, off);
            off += p.length;
          }
          if (!processUnquotedBytesLine(mergedTail, 0, mergedTail.length)) {
            processFallbackLine(mergedTail, 0, mergedTail.length);
          }
        } else {
          if (!processUnquotedBytesLine(leftoverBytes, 0, leftoverBytes.length)) {
            processFallbackLine(leftoverBytes, 0, leftoverBytes.length);
          }
        }
      }

      onProgress?.(totalRangeBytes, fileRowsProcessed, buckets.count);
      return fileRowsProcessed;
    }

    // String fallback path (multi-char delimiter or user manual row overrides active)
    const CHUNK = 16 * 1024 * 1024;
    let byteOffset = csvMeta.headerEndByte;
    let leftover = '';
    let rowIndex = 0;

    const handleRange = (text: string, lineStart: number, lineEnd: number) => {
      let trimmedEnd = lineEnd;
      if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
      if (trimmedEnd <= lineStart) return;
      if (rowHashes) {
        splitCsvLineRangeInto(text, lineStart, trimmedEnd, delimiter, fileColCount, srcScratch);
      } else {
        splitCsvLineSelectedInto(
          text,
          lineStart,
          trimmedEnd,
          delimiter,
          fileColCount,
          idxInfo.neededMask,
          idxInfo.maxNeededCol,
          srcScratch
        );
      }
      accumulateRawRow(rowIndex++, srcScratch, idxInfo);
    };

    while (byteOffset < file.size) {
      const end = Math.min(file.size, byteOffset + CHUNK);
      const buf = await file.slice(byteOffset, end).arrayBuffer();
      const text = leftover + utf8Decoder.decode(buf, { stream: end < file.size });
      let pos = 0;
      while (pos < text.length) {
        const nl = text.indexOf('\n', pos);
        if (nl === -1) break;
        handleRange(text, pos, nl);
        pos = nl + 1;
      }
      if (end < file.size) {
        leftover = text.slice(pos);
      } else {
        leftover = '';
        if (pos < text.length) handleRange(text, pos, text.length);
      }

      byteOffset = end;
      if (onProgress) {
        const now = performance.now();
        if (now - lastEmit > 120) {
          onProgress(byteOffset, fileRowsProcessed, buckets.count);
          lastEmit = now;
        }
      }
    }
    if (leftover) handleRange(leftover, 0, leftover.length);
    onProgress?.(file.size, fileRowsProcessed, buckets.count);
  } else {
    onProgress?.(Math.round(file.size * 0.2), fileRowsProcessed, buckets.count);
    const ex = await ensureExcelLoadedForCombinerPreview(fileId, file);
    if (ex.colCount > 0 && ex.rawRowCount > 0) {
      const excelSamples: string[][] = [];
      const cachedIdx = combinerFileIndexCache.get(fileId);
      if (cachedIdx && cachedIdx.sampleRows.length > 0) {
        for (let i = 0; i < cachedIdx.sampleRows.length && i < 120; i++) {
          excelSamples.push(cachedIdx.sampleRows[i]);
        }
      } else {
        for (let r = 0; r < ex.rawRowCount && excelSamples.length < 120; r++) {
          const sRow = ex.dense[ex.startRow + r];
          if (!sRow) continue;
          const arr = new Array<string>(ex.colCount);
          for (let c = 0; c < ex.colCount; c++) arr[c] = cellToRawString(sRow[ex.startCol + c]);
          excelSamples.push(arr);
        }
      }
      const idxInfo = resolveHeaderIndices(ex.headers, excelSamples);
      const useFastValidList = Boolean(ex.validRowIndices && !hasFileOverrides);
      const iterTotal = useFastValidList ? ex.validRowIndices!.length : ex.rawRowCount;
      const arr = new Array<string>(ex.colCount).fill('');
      const colsToRead = idxInfo.uniqueNeededCols;

      for (let i = 0; i < iterTotal; i++) {
        const physIdx = useFastValidList ? ex.validRowIndices![i] : i;
        const srcRow = ex.dense[ex.startRow + physIdx];
        if (!srcRow) continue;
        let nonEmpty = false;
        if (rowHashes) {
          for (let c = 0; c < ex.colCount; c++) {
            const v = cellToRawString(srcRow[ex.startCol + c]);
            if (v !== '') nonEmpty = true;
            arr[c] = v;
          }
        } else {
          for (let k = 0; k < colsToRead.length; k++) {
            const c = colsToRead[k];
            const v = cellToRawString(srcRow[ex.startCol + c]);
            if (v !== '') nonEmpty = true;
            arr[c] = v;
          }
        }
        if (nonEmpty) {
          accumulateRawRow(physIdx, arr, idxInfo);
        }
        if ((i & 16383) === 0 && onProgress) {
          const now = performance.now();
          if (now - lastEmit > 120) {
            const bytesDone = Math.round(
              file.size * (0.25 + 0.75 * ((i + 1) / Math.max(1, iterTotal)))
            );
            onProgress(bytesDone, fileRowsProcessed, buckets.count);
            lastEmit = now;
          }
        }
      }
    }
    onProgress?.(file.size, fileRowsProcessed, buckets.count);
  }

  return fileRowsProcessed;
}

function countSetBits(n: number): number {
  let count = 0;
  let v = n >>> 0;
  while (v > 0) {
    count += v & 1;
    v >>>= 1;
  }
  return count;
}

function finalizeCustomerStoreFromBuckets(
  buckets: {
    count: number;
    msisdnNums: Float64Array<ArrayBuffer>;
    msisdnStrs: (string | undefined)[];
    dialed: Uint32Array<ArrayBuffer>;
    ans: Uint32Array<ArrayBuffer>;
    s30: Uint32Array<ArrayBuffer>;
    s30Plus: Uint32Array<ArrayBuffer>;
    s45Plus: Uint32Array<ArrayBuffer>;
    s80Plus: Uint32Array<ArrayBuffer>;
    midnight: Uint32Array<ArrayBuffer>;
    earlyMorning: Uint32Array<ArrayBuffer>;
    morning: Uint32Array<ArrayBuffer>;
    noon: Uint32Array<ArrayBuffer>;
    afternoon: Uint32Array<ArrayBuffer>;
    evening: Uint32Array<ArrayBuffer>;
    night: Uint32Array<ArrayBuffer>;
    notRequiredNow: Uint32Array<ArrayBuffer>;
    disconnectedCall: Uint32Array<ArrayBuffer>;
    neverCallAgain: Uint32Array<ArrayBuffer>;
    outOfArea: Uint32Array<ArrayBuffer>;
    notTargetedCustomer: Uint32Array<ArrayBuffer>;
    maxDialDateMs?: Float64Array<ArrayBuffer>;
    maxTalkingDateMs?: Float64Array<ArrayBuffer>;
    maxDateMs?: Float64Array<ArrayBuffer>;
    minObservedDateMs?: number;
    maxObservedDateMs?: number;
    recentDial?: Uint32Array<ArrayBuffer>;
    recentAns?: Uint32Array<ArrayBuffer>;
    recentMidnight?: Uint32Array<ArrayBuffer>;
    recentEarlyMorning?: Uint32Array<ArrayBuffer>;
    recentMorning?: Uint32Array<ArrayBuffer>;
    recentNoon?: Uint32Array<ArrayBuffer>;
    recentAfternoon?: Uint32Array<ArrayBuffer>;
    recentEvening?: Uint32Array<ArrayBuffer>;
    recentNight?: Uint32Array<ArrayBuffer>;
    recentS30?: Uint32Array<ArrayBuffer>;
    recentS30Plus?: Uint32Array<ArrayBuffer>;
    recentS45Plus?: Uint32Array<ArrayBuffer>;
    recentS80Plus?: Uint32Array<ArrayBuffer>;
    totalTalkSec?: Float64Array<ArrayBuffer>;
    recentTotalTalkSec?: Float64Array<ArrayBuffer>;
    fileMaskLo?: Uint32Array<ArrayBuffer>;
    fileMaskHi?: Uint32Array<ArrayBuffer>;
    fileSets?: (Set<number> | undefined)[];
    monthBitmask?: Uint32Array<ArrayBuffer>;
    inputStatusId?: Uint32Array<ArrayBuffer>;
    inputStatusStrTable?: string[];
  },
  options?: {
    recentRangeConfig?: CustomerMappingRecentRangeConfig | null;
    duplicateRows?: number;
  }
) {
  const count = buckets.count;
  let totalDialed = 0;
  let totalAnswered = 0;
  let dndCount = 0;
  let recentTotalDialed = 0;
  let recentTotalAnswered = 0;

  const maxDialArr = buckets.maxDialDateMs ?? buckets.maxDateMs ?? new Float64Array(count);
  const maxTalkArr = buckets.maxTalkingDateMs ?? new Float64Array(count);

  let globalMinTs =
    buckets.minObservedDateMs !== undefined && Number.isFinite(buckets.minObservedDateMs)
      ? buckets.minObservedDateMs
      : Infinity;
  let globalMaxTs =
    buckets.maxObservedDateMs !== undefined && Number.isFinite(buckets.maxObservedDateMs)
      ? buckets.maxObservedDateMs
      : -Infinity;
  for (let i = 0; i < count; i++) {
    const t = maxDialArr[i];
    if (Number.isFinite(t) && t > 0) {
      if (t < globalMinTs) globalMinTs = t;
      if (t > globalMaxTs) globalMaxTs = t;
    }
  }
  let totalDays = 0;
  if (Number.isFinite(globalMinTs) && Number.isFinite(globalMaxTs) && globalMaxTs >= globalMinTs) {
    totalDays = Math.floor((globalMaxTs - globalMinTs) / 86_400_000) + 1;
  } else {
    totalDays = 105;
  }
  // Enforce explicit Never Answer rule: dials > 15 (16+) with answer_count == 0
  const neverAnswerThreshold = 16;

  const rc = options?.recentRangeConfig ?? null;
  const recentRangeLabel = rc?.label && rc.label.trim() ? rc.label.trim() : null;
  const hasExplicitRecent = Boolean(recentRangeLabel && buckets.recentDial && buckets.recentAns);
  const recentDialArr = new Uint32Array(count);
  const recentAnsArr = new Uint32Array(count);

  const sortedIndices = new Int32Array(count);
  const lastTalkingDateArr = new Array<string | undefined>(count);
  const lastTalkingDateMsArr = new Float64Array(count);
  const foundMonthCountArr = new Uint32Array(count);

  for (let i = 0; i < count; i++) {
    sortedIndices[i] = i;
    totalDialed += buckets.dialed[i];
    totalAnswered += buckets.ans[i];

    if (hasExplicitRecent) {
      recentDialArr[i] = buckets.recentDial![i];
      recentAnsArr[i] = buckets.recentAns![i];
    }
    recentTotalDialed += recentDialArr[i];
    recentTotalAnswered += recentAnsArr[i];

    const talkMs = maxTalkArr[i];
    if (buckets.ans[i] > 0 && Number.isFinite(talkMs) && talkMs > 0) {
      lastTalkingDateMsArr[i] = talkMs;
      lastTalkingDateArr[i] = formatTimestampUtc(talkMs).slice(0, 10);
    } else {
      lastTalkingDateMsArr[i] = NaN;
      lastTalkingDateArr[i] = '—';
    }

    const fileBitCount =
      (buckets.fileMaskLo && buckets.fileMaskHi
        ? countSetBits(buckets.fileMaskLo[i]) + countSetBits(buckets.fileMaskHi[i])
        : 0) + (buckets.fileSets && buckets.fileSets[i] ? buckets.fileSets[i]!.size : 0);
    if (fileBitCount > 0) {
      foundMonthCountArr[i] = fileBitCount;
    } else if (buckets.monthBitmask) {
      const bitmask = buckets.monthBitmask[i];
      const bits = countSetBits(bitmask);
      foundMonthCountArr[i] = bits > 0 ? bits : (buckets.dialed[i] > 0 ? 1 : 0);
    } else {
      foundMonthCountArr[i] = buckets.dialed[i] > 0 ? 1 : 0;
    }

    if (
      buckets.neverCallAgain[i] + buckets.outOfArea[i] > 0 ||
      (buckets.ans[i] === 0 && buckets.dialed[i] >= neverAnswerThreshold)
    ) {
      dndCount++;
    }
  }

  const store: CustomerMappingStore = {
    count,
    msisdnNums: buckets.msisdnNums.subarray(0, count),
    msisdnStrs: buckets.msisdnStrs,
    dialed: buckets.dialed.subarray(0, count),
    ans: buckets.ans.subarray(0, count),
    s30: buckets.s30.subarray(0, count),
    s30Plus: buckets.s30Plus.subarray(0, count),
    s45Plus: buckets.s45Plus.subarray(0, count),
    s80Plus: buckets.s80Plus.subarray(0, count),
    midnight: buckets.midnight.subarray(0, count),
    earlyMorning: buckets.earlyMorning.subarray(0, count),
    morning: buckets.morning.subarray(0, count),
    noon: buckets.noon.subarray(0, count),
    afternoon: buckets.afternoon.subarray(0, count),
    evening: buckets.evening.subarray(0, count),
    night: buckets.night.subarray(0, count),
    notRequiredNow: buckets.notRequiredNow.subarray(0, count),
    disconnectedCall: buckets.disconnectedCall.subarray(0, count),
    neverCallAgain: buckets.neverCallAgain.subarray(0, count),
    outOfArea: buckets.outOfArea.subarray(0, count),
    notTargetedCustomer: buckets.notTargetedCustomer.subarray(0, count),
    lastTalkingDateArr,
    lastTalkingDateMsArr,
    foundMonthCountArr,
    neverAnswerThreshold,
    sortedIndices,
    sortBy: '__unsorted__',
    sortDir: 'asc',
    stats: {
      totalCustomers: count,
      totalDialed,
      totalAnswered,
      dndCount,
      recentRangeLabel,
      recentRangeStartDate: rc?.startDate ?? null,
      recentRangeEndDate: rc?.endDate ?? null,
      recentRangeMinDate: Number.isFinite(globalMinTs)
        ? formatTimestampUtc(globalMinTs).slice(0, 10)
        : null,
      recentRangeMaxDate: Number.isFinite(globalMaxTs)
        ? formatTimestampUtc(globalMaxTs).slice(0, 10)
        : null,
      recentTotalDialed,
      recentTotalAnswered,
      duplicateRows: options?.duplicateRows ?? 0,
    },
    joinedValid: false,
    joinedStrTable: ['', 'Internal Lead', 'Regular Lead', 'External Lead'],
    orderCountArr: new Float64Array(0),
    tsOrderArr: new Float64Array(0),
    lifetimeServedArr: new Float64Array(0),
    statusDetailsIdArr: new Uint32Array(0),
    leadOriginArr: new Uint8Array(0),
    leadMappingIdArr: new Uint32Array(0),
    categoryIdArr: new Uint32Array(0),
    recentCategoryIdArr: new Uint32Array(0),
    dndIdArr: new Uint32Array(0),
    recentDial: recentDialArr,
    recentAns: recentAnsArr,
    recentMidnight: buckets.recentMidnight ? buckets.recentMidnight.subarray(0, count) : new Uint32Array(count),
    recentEarlyMorning: buckets.recentEarlyMorning ? buckets.recentEarlyMorning.subarray(0, count) : new Uint32Array(count),
    recentMorning: buckets.recentMorning ? buckets.recentMorning.subarray(0, count) : new Uint32Array(count),
    recentNoon: buckets.recentNoon ? buckets.recentNoon.subarray(0, count) : new Uint32Array(count),
    recentAfternoon: buckets.recentAfternoon ? buckets.recentAfternoon.subarray(0, count) : new Uint32Array(count),
    recentEvening: buckets.recentEvening ? buckets.recentEvening.subarray(0, count) : new Uint32Array(count),
    recentNight: buckets.recentNight ? buckets.recentNight.subarray(0, count) : new Uint32Array(count),
    recentS30: buckets.recentS30 ? buckets.recentS30.subarray(0, count) : new Uint32Array(count),
    recentS30Plus: buckets.recentS30Plus ? buckets.recentS30Plus.subarray(0, count) : new Uint32Array(count),
    recentS45Plus: buckets.recentS45Plus ? buckets.recentS45Plus.subarray(0, count) : new Uint32Array(count),
    recentS80Plus: buckets.recentS80Plus ? buckets.recentS80Plus.subarray(0, count) : new Uint32Array(count),
    totalTalkSec: buckets.totalTalkSec ? buckets.totalTalkSec.subarray(0, count) : new Float64Array(count),
    recentTotalTalkSec: buckets.recentTotalTalkSec ? buckets.recentTotalTalkSec.subarray(0, count) : new Float64Array(count),
    recentRangeLabel,
    inputStatusIdArr: buckets.inputStatusId ? buckets.inputStatusId.subarray(0, count) : undefined,
    inputStatusStrTable: buckets.inputStatusStrTable,
  };

  syncOrderedStatsOnStore(store);
  sortCustomerStore(store, 'finalLeadMapping', 'asc');
  customerMappingCache = store;
  allOutputPrecomputedCache = buildAllOutputPrecomputedCache(store);

  self.postMessage({
    type: 'CUSTOMER_MAPPING_READY',
    stats: store.stats,
    headers: buildCustomerMappingHeaders(recentRangeLabel),
  });
}

async function buildCustomerMapping(
  files: CombinerFileInput[],
  applyRules: boolean,
  overrides?: RowOverrideMap,
  wrapupMap?: WrapupMapping
) {
  customerMappingCache = null;
  allOutputPrecomputedCache = null;
  streamingCustomerBuckets = null;
  if (!files || files.length === 0) {
    throw new Error('Please upload at least one file first.');
  }

  self.postMessage({
    type: 'CUSTOMER_MAPPING_PROGRESS',
    phase: 'Aligning columns for customer mapping…',
    rowsProcessed: 0,
    uniqueCustomers: 0,
    percent: 3,
    filesDone: 0,
    totalFiles: files.length,
  });

  const { unifiedHeaders, unifiedKeyMap, firstSamples } = await buildUnifiedSchema(files);
  const baseColumns: ColumnConfig[] = applyRules
    ? createColumnsFromSamples(unifiedHeaders, firstSamples, files[0]?.file.name)
    : [];

  const buckets = createMutableCustomerBuckets(65_536);
  const rowHashes: CustomerRowHashCollector = {
    seen: new ShardedHash64Set(1, 65_536),
    uniquePairs: [],
    duplicates: 0,
  };
  let rowsProcessed = 0;
  const totalBytes = Math.max(1, files.reduce((s, item) => s + item.file.size, 0));
  let completedBytes = 0;

  for (let f = 0; f < files.length; f++) {
    const { id: fileId, file } = files[f];
    const fileRows = await accumulateCustomerMappingSingleFile({
      fileId,
      fileIndex: f,
      file,
      unifiedHeaders,
      unifiedKeyMap,
      baseColumns,
      applyRules,
      fileOverrides: extractFileOverrides(overrides, fileId),
      wrapupMap,
      buckets,
      rowHashes,
      onProgress: (bytesDone, rowsInFile, uniqueCount) => {
        const pct = Math.min(
          94,
          Math.round((4 + ((completedBytes + bytesDone) / totalBytes) * 90) * 100) / 100
        );
        self.postMessage({
          type: 'CUSTOMER_MAPPING_PROGRESS',
          phase: `Mapping (${f + 1}/${files.length}): ${file.name}`,
          rowsProcessed: rowsProcessed + rowsInFile,
          uniqueCustomers: uniqueCount,
          percent: pct,
          filesDone: f,
          totalFiles: files.length,
        });
      },
    });
    completedBytes += file.size;
    rowsProcessed += fileRows;
  }

  self.postMessage({
    type: 'CUSTOMER_MAPPING_PROGRESS',
    phase: 'Finalizing & sorting customer summary…',
    rowsProcessed,
    uniqueCustomers: buckets.count,
    percent: 96,
    filesDone: files.length,
    totalFiles: files.length,
  });

  finalizeCustomerStoreFromBuckets(buckets, { duplicateRows: rowHashes.duplicates });

  // Precompute mapped Wrap-Up dispositions + Out of Area/Never Call Again right after Customer Mapping
  void computeWrapupDispositionCounts({
    files,
    applyRules,
    overrides,
    wrapupMap,
    key: 'dispositionWise',
    phasePrefix: 'Precomputing dispositions',
  }).catch(() => {});
}

interface CompiledCustomerColFilter {
  header: string;
  valuesLower: Set<string>;
  includeBlank: boolean;
}

interface CustomerMappingFilterSpec {
  active: boolean;
  lsFilterCode: number;
  q: string;
  columnFilters: CompiledCustomerColFilter[];
}

function getCustomerMappingColumnDisplayValue(
  store: CustomerMappingStore,
  idx: number,
  header: string
): string {
  const strTable = store.joinedStrTable;
  switch (header) {
    case 'MSISDN':
      return getStoreMsisdnStr(store, idx);
    case 'Dialed':
      return String(store.dialed[idx]);
    case 'Ans':
      return String(store.ans[idx]);
    case '30S Count':
      return String(store.s30[idx]);
    case '30+ S Count':
      return String(store.s30Plus[idx]);
    case '45+ S Count':
      return String(store.s45Plus[idx]);
    case '80+ S Count':
      return String(store.s80Plus[idx]);
    case 'Midnight (0AM-4AM)':
      return String(store.midnight[idx]);
    case 'Early Morning (5AM-8AM)':
      return String(store.earlyMorning[idx]);
    case 'Morning (9AM-11AM)':
      return String(store.morning[idx]);
    case 'Noon (12PM-2PM)':
      return String(store.noon[idx]);
    case 'Afternoon (3PM-5PM)':
      return String(store.afternoon[idx]);
    case 'Evening (6PM-8PM)':
      return String(store.evening[idx]);
    case 'Night (9PM-11PM)':
      return String(store.night[idx]);
    case 'Time_Period':
      return computeTimePeriodSummary(store, idx);
    case 'Ans_Ratio': {
      const dialed = store.dialed[idx];
      const ans = store.ans[idx];
      if (dialed > 0 && ans > 0) {
        return `${((ans / dialed) * 100).toFixed(2)}%`;
      }
      return '';
    }
    case 'Total Talk Time (Lifetime)':
      return store.dialed[idx] > 0 ? formatTalkTimeSeconds(store.totalTalkSec[idx] ?? 0) : '';
    case 'Average Talk Time (Lifetime)': {
      const ans = store.ans[idx];
      return ans > 0 ? formatTalkTimeSeconds((store.totalTalkSec[idx] ?? 0) / ans) : '';
    }
    case 'Found Month Count':
      return String(store.foundMonthCountArr[idx]);
    case 'Category':
      return strTable[store.categoryIdArr[idx]] ?? 'No Answer';
    case 'Last Talking Date': {
      const talkMs = store.lastTalkingDateMsArr[idx];
      return Number.isFinite(talkMs) && talkMs > 0 ? (store.lastTalkingDateArr[idx] ?? '') : '';
    }
    case 'Final Call Status':
      return computeFinalCallStatus(store, idx);
    case 'Order_Count': {
      const v = store.orderCountArr[idx];
      return Number.isNaN(v) ? '' : String(v);
    }
    case 'TS_Order': {
      const v = store.tsOrderArr[idx];
      return Number.isNaN(v) ? '' : String(v);
    }
    case 'Lead Conversion Ratio': {
      const lcr = computeLeadConversionRatio(store.ans[idx], store.tsOrderArr[idx]);
      return lcr !== null ? `${(lcr * 100).toFixed(2)}%` : '';
    }
    case 'Customer_Status_Details':
      return strTable[store.statusDetailsIdArr[idx]] ?? '';
    case 'not_required_now': {
      const v = store.notRequiredNow[idx];
      return v > 0 ? String(v) : '';
    }
    case 'Disconnected_Call': {
      const v = store.disconnectedCall[idx];
      return v > 0 ? String(v) : '';
    }
    case 'not_required_now_ratio': {
      const ans = store.ans[idx];
      const v = store.notRequiredNow[idx];
      return ans > 0 && v > 0 ? `${((v / ans) * 100).toFixed(2)}%` : '';
    }
    case 'Disconnected_Call_ratio': {
      const ans = store.ans[idx];
      const v = store.disconnectedCall[idx];
      return ans > 0 && v > 0 ? `${((v / ans) * 100).toFixed(2)}%` : '';
    }
    case 'Final_DND_Status':
      return strTable[store.dndIdArr[idx]] ?? 'Non DND';
    case 'Final_Lead_Mapping':
      return strTable[store.leadMappingIdArr[idx]] ?? 'Internal Lead';
    case 'Dial Required': {
      const rDial = store.recentDial[idx] ?? 0;
      return rDial > 0 ? String(rDial) : '';
    }
    case 'Answer Required': {
      const rDial = store.recentDial[idx] ?? 0;
      return rDial > 0 ? String(store.recentAns[idx] ?? 0) : '';
    }
    case 'Answer Ratio Required': {
      const rDial = store.recentDial[idx] ?? 0;
      const rAns = store.recentAns[idx] ?? 0;
      return rDial > 0 && rAns > 0 ? `${((rAns / rDial) * 100).toFixed(2)}%` : '';
    }
    case 'Time Period Required': {
      const rDial = store.recentDial[idx] ?? 0;
      return rDial === 0 ? 'No Dial' : computeRecentTimePeriod(store, idx);
    }
    case 'Category Required': {
      const rDial = store.recentDial[idx] ?? 0;
      if (rDial === 0) return 'No Dial';
      return getCachedRecentCategory(
        store,
        idx,
        Number.isNaN(store.lifetimeServedArr[idx]) ? null : store.lifetimeServedArr[idx],
        strTable[store.statusDetailsIdArr[idx]] ?? ''
      );
    }
    case 'Final Call Status Required': {
      const rDial = store.recentDial[idx] ?? 0;
      return rDial === 0 ? '' : computeRecentFinalCallStatus(store, idx);
    }
    case 'Total Talk Time Required': {
      const rDial = store.recentDial[idx] ?? 0;
      return rDial === 0 ? '' : formatTalkTimeSeconds(store.recentTotalTalkSec[idx] ?? 0);
    }
    case 'Average Talk Time Required': {
      const rDial = store.recentDial[idx] ?? 0;
      const rAns = store.recentAns[idx] ?? 0;
      return rDial === 0 || rAns <= 0
        ? ''
        : formatTalkTimeSeconds((store.recentTotalTalkSec[idx] ?? 0) / rAns);
    }
    default:
      return '';
  }
}

function prepareCustomerMappingFilter(
  leadSourceFilter?: string,
  search?: string,
  rawColumnFilters?: Record<string, string[]>,
  excludeHeader?: string
): CustomerMappingFilterSpec {
  const q = (search ?? '').trim().toLowerCase();
  const lsFilter = leadSourceFilter && leadSourceFilter !== 'all' ? leadSourceFilter : '';
  const lsFilterCode =
    lsFilter === 'allCityCold'
      ? 0
      : lsFilter === 'mainCohort'
        ? 1
        : lsFilter === 'notFound'
          ? 2
          : -1;
  const columnFilters: CompiledCustomerColFilter[] = [];
  if (rawColumnFilters) {
    for (const [header, vals] of Object.entries(rawColumnFilters)) {
      if (excludeHeader && header === excludeHeader) continue;
      if (!Array.isArray(vals) || vals.length === 0) continue;
      const valuesLower = new Set<string>();
      let includeBlank = false;
      for (let i = 0; i < vals.length; i++) {
        const raw = (vals[i] ?? '').trim();
        if (!raw || raw === '(Blank)') {
          includeBlank = true;
        } else {
          valuesLower.add(raw.toLowerCase());
        }
      }
      if (includeBlank || valuesLower.size > 0) {
        columnFilters.push({ header, valuesLower, includeBlank });
      }
    }
  }
  return {
    active: Boolean(q) || lsFilterCode !== -1 || columnFilters.length > 0,
    lsFilterCode,
    q,
    columnFilters,
  };
}

function matchesCustomerMappingFilter(
  store: CustomerMappingStore,
  idx: number,
  filter: CustomerMappingFilterSpec
): boolean {
  if (filter.lsFilterCode !== -1 && store.leadOriginArr[idx] !== filter.lsFilterCode) {
    return false;
  }
  if (filter.columnFilters.length > 0) {
    for (let i = 0; i < filter.columnFilters.length; i++) {
      const cf = filter.columnFilters[i];
      const cellVal = getCustomerMappingColumnDisplayValue(store, idx, cf.header).trim();
      if (!cellVal) {
        if (!cf.includeBlank) return false;
      } else if (!cf.valuesLower.has(cellVal.toLowerCase())) {
        return false;
      }
    }
  }
  if (filter.q) {
    const q = filter.q;
    const strTable = store.joinedStrTable;
    const msisdnLower = getStoreMsisdnStr(store, idx).toLowerCase();
    const tp = computeTimePeriodSummary(store, idx).toLowerCase();
    const fcs = computeFinalCallStatus(store, idx).toLowerCase();
    const custCategory = (strTable[store.categoryIdArr[idx]] ?? '').toLowerCase();
    return (
      msisdnLower.includes(q) ||
      (strTable[store.dndIdArr[idx]] ?? '').toLowerCase().includes(q) ||
      tp.includes(q) ||
      custCategory.includes(q) ||
      fcs.includes(q) ||
      (strTable[store.statusDetailsIdArr[idx]] ?? '').toLowerCase().includes(q) ||
      (strTable[store.leadMappingIdArr[idx]] ?? '').toLowerCase().includes(q)
    );
  }
  return true;
}

function getCustomerMappingColUniqueValues(params: {
  header: string;
  search?: string;
  leadSourceFilter?: string;
  columnFilters?: Record<string, string[]>;
}) {
  const { header, search, leadSourceFilter, columnFilters } = params;
  const store = customerMappingCache;
  if (!store) {
    self.postMessage({
      type: 'CUSTOMER_MAPPING_COL_UNIQUE_VALUES_READY',
      header,
      values: [],
      totalUnique: 0,
      truncated: false,
    });
    return;
  }
  if (!store.joinedValid) {
    syncOrderedStatsOnStore(store);
  }
  const filter = prepareCustomerMappingFilter(leadSourceFilter, search, columnFilters, header);
  const counts = new Map<string, number>();
  const MAX_TRACKED = 1500;
  let truncated = false;
  const n = store.count;
  const sortedIndices = store.sortedIndices;

  for (let pos = 0; pos < n; pos++) {
    const idx = sortedIndices[pos];
    if (filter.active && !matchesCustomerMappingFilter(store, idx, filter)) continue;
    const raw = getCustomerMappingColumnDisplayValue(store, idx, header).trim();
    const key = raw || '(Blank)';
    const existing = counts.get(key);
    if (existing !== undefined) {
      counts.set(key, existing + 1);
    } else if (counts.size < MAX_TRACKED) {
      counts.set(key, 1);
    } else {
      truncated = true;
    }
  }

  const values = Array.from(counts.entries())
    .map(([value, count]) => ({ value, count }))
    .sort((a, b) => {
      if (a.value === '(Blank)') return 1;
      if (b.value === '(Blank)') return -1;
      return a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' });
    });

  self.postMessage({
    type: 'CUSTOMER_MAPPING_COL_UNIQUE_VALUES_READY',
    header,
    values: values.slice(0, 500),
    totalUnique: counts.size,
    truncated: truncated || values.length > 500,
  });
}

function getCustomerMappingPage(params: {
  requestId: number;
  start: number;
  count: number;
  search: string;
  sortBy: string;
  sortDir: 'asc' | 'desc';
  sheetIndex?: number;
  leadSourceFilter?: string;
  columnFilters?: Record<string, string[]>;
}) {
  const {
    requestId,
    start,
    count,
    search,
    sortBy,
    sortDir,
    sheetIndex,
    leadSourceFilter,
    columnFilters,
  } = params;
  activeCustomerPageReqId = requestId;

  if (!customerMappingCache) {
    self.postMessage({
      type: 'CUSTOMER_MAPPING_PAGE',
      requestId,
      rows: [],
      totalFiltered: 0,
    });
    return;
  }

  const store = customerMappingCache;
  sortCustomerStore(store, sortBy, sortDir);

  const rangeStart =
    sheetIndex && sheetIndex >= 1
      ? Math.min(store.count, (sheetIndex - 1) * CUSTOMER_MAPPING_EXCEL_MAX_ROWS)
      : 0;
  const rangeEnd =
    sheetIndex && sheetIndex >= 1
      ? Math.min(store.count, sheetIndex * CUSTOMER_MAPPING_EXCEL_MAX_ROWS)
      : store.count;

  const filter = prepareCustomerMappingFilter(leadSourceFilter, search, columnFilters);
  const rows: CustomerMappingRow[] = [];

  if (!filter.active) {
    const totalInSlice = Math.max(0, rangeEnd - rangeStart);
    const absStart = Math.min(rangeEnd, rangeStart + Math.max(0, start));
    const absEnd = Math.min(rangeEnd, absStart + count);
    for (let pos = absStart; pos < absEnd; pos++) {
      rows.push(materializeCustomerRow(store, store.sortedIndices[pos]));
    }
    self.postMessage({
      type: 'CUSTOMER_MAPPING_PAGE',
      requestId,
      rows,
      totalFiltered: totalInSlice,
    });
    return;
  }

  if (!store.joinedValid) {
    syncOrderedStatsOnStore(store);
  }

  let matched = 0;
  for (let pos = rangeStart; pos < rangeEnd; pos++) {
    if (requestId !== activeCustomerPageReqId) return;
    const idx = store.sortedIndices[pos];
    if (!matchesCustomerMappingFilter(store, idx, filter)) continue;

    if (matched >= start && rows.length < count) {
      rows.push(materializeCustomerRow(store, idx));
    }
    matched++;
  }

  if (requestId !== activeCustomerPageReqId) return;
  self.postMessage({
    type: 'CUSTOMER_MAPPING_PAGE',
    requestId,
    rows,
    totalFiltered: matched,
  });
}

function findOrderedMsisdnColumn(headers: string[]): number {
  const exact = findMsisdnColIndex(headers);
  if (exact >= 0) return exact;
  for (let i = 0; i < headers.length; i++) {
    if (normKey(headers[i]).includes('msisdn')) return i;
  }
  const aliases = new Set([
    'mobile',
    'mobileno',
    'mobilenumber',
    'phone',
    'phoneno',
    'phonenumber',
    'contact',
    'contactno',
    'contactnumber',
    'customermsisdn',
    'customernumber',
    'customerphone',
    'customermobile',
    'custmsisdn',
    'custphone',
    'custmobile',
    'msisdnno',
    'number',
    'cli',
    'ani',
    'subscriber',
    'subscriberid',
  ]);
  for (let i = 0; i < headers.length; i++) {
    if (aliases.has(normKey(headers[i]))) return i;
  }
  for (let i = 0; i < headers.length; i++) {
    const k = normKey(headers[i]);
    if (k.includes('phone') || k.includes('mobile')) return i;
  }
  return -1;
}

function findColByAliases(headers: string[], exactKeys: Set<string>, excludeIdx: number): number {
  for (let i = 0; i < headers.length; i++) {
    if (i === excludeIdx) continue;
    if (exactKeys.has(normKey(headers[i]))) return i;
  }
  return -1;
}

function cellToMsisdnString(cell: XLSXTypes.CellObject | undefined): string {
  if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null) {
    return '';
  }
  if (cell.t === 'n' && typeof cell.v === 'number') {
    return Number.isFinite(cell.v) ? Math.round(cell.v).toFixed(0) : '';
  }
  return String(cell.v);
}

function parseNullableNumber(rawVal: string): number | null {
  const s = rawVal.replace(/[\u200B-\u200D\uFEFF\u00A0,]/g, '').trim();
  if (!s || isNullLikeValue(s)) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function cellToNullableNumber(cell: XLSXTypes.CellObject | undefined): number | null {
  if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null) {
    return null;
  }
  if (cell.t === 'n' && typeof cell.v === 'number') {
    return Number.isFinite(cell.v) ? cell.v : null;
  }
  if (cell.t === 'b') {
    return null;
  }
  return parseNullableNumber(typeof cell.v === 'string' ? cell.v : String(cell.v));
}

const EXCLUDED_COUNT_HEADER_RE =
  /amount|amt|value|val|rev|revenue|gmv|price|cost|spend|bill|date|time|month|day|year|flag|status|ratio|percent|pct|avg|mean|max|min|channel|source|category|type|segment|tier|cohort|name|note|remark|reason|comment/i;

function findColByFuzzyPredicate(
  headers: string[],
  predicate: (rawLower: string, norm: string) => boolean,
  excludeIdx: number,
  alreadyUsed: Set<number>
): number {
  for (let i = 0; i < headers.length; i++) {
    if (i === excludeIdx || alreadyUsed.has(i)) continue;
    const raw = headers[i].trim();
    if (!raw || EXCLUDED_COUNT_HEADER_RE.test(raw)) continue;
    if (predicate(raw.toLowerCase(), normKey(raw))) return i;
  }
  return -1;
}

const LIFETIME_PLACED_ALIASES = new Set([
  'lifetimeplaced',
  'lifetimeplace',
  'lifetimeplacedorder',
  'lifetimeplacedorders',
  'lifetimeplacedcount',
  'lifetimeplacedqty',
  'lifetimeplacedordercount',
  'totallifetimeplaced',
  'lifetimeorder',
  'lifetimeorders',
  'lifetimeordercount',
  'lifetimeorderscount',
  'totallifetimeorder',
  'totallifetimeorders',
  'placedlifetime',
]);

const ORDER_COUNT_ALIASES = new Set([
  'lifetimeplaced',
  'lifetimeplace',
  'ordercount',
  'orderscount',
  'orders',
  'totalorders',
  'totalorder',
  'nooforders',
  'numberoforders',
  'orderqty',
]);

const TS_PLACED_ALIASES = new Set([
  'tsplaced',
  'tsplace',
  'tsplacedorder',
  'tsplacedorders',
  'tsplacedcount',
  'tsplacedqty',
  'tsplacedordercount',
  'totaltsplaced',
  'telesalesplaced',
  'telesalesplacedorder',
  'telesalesplacedorders',
  'telesalesplacedcount',
  'telesalesplacedqty',
  'totaltelesalesplaced',
  'telesaleplaced',
  'telesalesordercount',
  'telesalesorderscount',
]);

const TS_ORDER_ALIASES = new Set([
  'tsplaced',
  'tsorder',
  'tsorders',
  'tsordercount',
  'tsorderscount',
  'totaltsorder',
  'totaltsorders',
  'telesalesorder',
  'telesalesorders',
  'telesalesordercount',
  'telesalesorderscount',
]);

function resolveMainCohortOrderCol(headers: string[], msisdnColIdx: number): number {
  let idx = findColByAliases(headers, LIFETIME_PLACED_ALIASES, msisdnColIdx);
  if (idx >= 0) return idx;
  const used = new Set<number>();
  idx = findColByFuzzyPredicate(
    headers,
    (_raw, norm) => norm.includes('lifetime') && norm.includes('placed'),
    msisdnColIdx,
    used
  );
  if (idx >= 0) return idx;
  idx = findColByFuzzyPredicate(
    headers,
    (_raw, norm) => norm.includes('lifetime') && norm.includes('order'),
    msisdnColIdx,
    used
  );
  if (idx >= 0) return idx;
  return findColByAliases(headers, ORDER_COUNT_ALIASES, msisdnColIdx);
}

const LIFETIME_SERVED_ALIASES = new Set([
  'lifetimeserved',
  'lifetimeserve',
  'lifetimeservedcount',
  'lifetimeservedorder',
  'lifetimeservedorders',
  'totallifetimeserved',
  'servedlifetime',
]);

function resolveMainCohortLifetimeServedCol(
  headers: string[],
  msisdnColIdx: number,
  excludeCols: Set<number>
): number {
  let idx = findColByAliases(headers, LIFETIME_SERVED_ALIASES, msisdnColIdx);
  if (idx >= 0 && !excludeCols.has(idx)) return idx;
  idx = findColByFuzzyPredicate(
    headers,
    (_raw, norm) => norm.includes('lifetime') && norm.includes('serv'),
    msisdnColIdx,
    excludeCols
  );
  return idx;
}

function resolveMainCohortTsCol(
  headers: string[],
  msisdnColIdx: number,
  orderCountColIdx: number
): number {
  const used = new Set<number>();
  if (orderCountColIdx >= 0) used.add(orderCountColIdx);

  let idx = findColByAliases(headers, TS_PLACED_ALIASES, msisdnColIdx);
  if (idx >= 0 && idx !== orderCountColIdx) return idx;
  idx = findColByFuzzyPredicate(
    headers,
    (raw, norm) =>
      (/(?:^|[^a-z0-9])ts(?:[^a-z0-9]|$)/.test(raw) || norm.includes('telesale')) &&
      norm.includes('placed'),
    msisdnColIdx,
    used
  );
  if (idx >= 0) return idx;
  idx = findColByFuzzyPredicate(
    headers,
    (raw, norm) =>
      (/(?:^|[^a-z0-9])ts(?:[^a-z0-9]|$)/.test(raw) || norm.includes('telesale')) &&
      norm.includes('order'),
    msisdnColIdx,
    used
  );
  if (idx >= 0) return idx;
  const fallback = findColByAliases(headers, TS_ORDER_ALIASES, msisdnColIdx);
  return fallback === orderCountColIdx ? -1 : fallback;
}

const STATUS_DETAILS_ALIASES = new Set([
  'customerstatusdetails',
  'customerstatusdetail',
  'custstatusdetails',
  'customerstatus',
  'servedstatus',
  'serveddetails',
  'orderbucket',
  'statusdetails',
]);

const LEAD_SOURCE_ALIASES = new Set([
  'leadsource',
  'leadsources',
]);

const LEAD_STATUS_ALIASES = new Set([
  'leadstatus',
  'finalleadmapping',
  'leadmapping',
  'leadtype',
  'leadcategory',
  'leadgroup',
  'leadsegment',
  'leadsource',
  'aqnstatus',
  'customerstatussegment',
  'status',
]);

const DND_STATUS_ALIASES = new Set([
  'finaldndstatus',
  'dndstatus',
  'dnd',
]);

function formatReferenceReadError(fileName: string, err: unknown): string {
  const name = err instanceof Error ? err.name : '';
  const msg = err instanceof Error ? err.message : String(err);
  const lower = msg.toLowerCase();
  if (
    name === 'NotReadableError' ||
    lower.includes('could not be read') ||
    lower.includes('permission problems')
  ) {
    return `Could not read "${fileName}" because file access expired or it changed on disk (common with Google Drive). Please re-select it using Extra File Folder Select or Replace.`;
  }
  return msg || `Could not read "${fileName}".`;
}

function broadcastReferenceReady(role: ReferenceFileRole, ref: ReferenceFileLookup) {
  const refMeta: OrderedCustomerRefMeta = {
    role,
    fileName: ref.fileName,
    fileSize: ref.fileSize,
    sheetName: ref.sheetName,
    columnCount: ref.columnCount,
    msisdnHeader: ref.msisdnHeader,
    extraHeaders: ref.detectedColumns,
    detectedColumns: ref.detectedColumns,
    totalRows: ref.totalRows,
    uniqueMsisdns: ref.uniqueMsisdns,
    uniqueLeadStatuses: ref.leadStatusCounts.size,
    orderCountHeader: ref.orderCountHeader,
    tsOrderHeader: ref.tsOrderHeader,
    lifetimeServedHeader: ref.lifetimeServedHeader,
    statusDetailsHeader: ref.statusDetailsHeader,
    leadSourceHeader: ref.leadSourceHeader,
    orderCountNonNullCount: ref.orderCountNonNullCount,
    tsOrderNonNullCount: ref.tsOrderNonNullCount,
  };
  const uniqueLeadStatuses = collectUniqueLeadStatuses();
  self.postMessage({
    type: 'REFERENCE_FILE_READY',
    role,
    refMeta,
    stats: customerMappingCache?.stats ?? null,
    uniqueLeadStatuses,
  });
  if (role === 'ordered') {
    self.postMessage({
      type: 'ORDERED_CUSTOMER_READY',
      refMeta,
      stats: customerMappingCache?.stats ?? null,
    });
  }
}

async function loadReferenceFile(role: ReferenceFileRole, file: File) {
  const lower = file.name.toLowerCase();
  const isCsv = lower.endsWith('.csv');
  const isExcel = lower.endsWith('.xlsx') || lower.endsWith('.xls');
  if (!isCsv && !isExcel) {
    throw new Error(`Reference file "${file.name}" must be .xlsx, .xls, or .csv.`);
  }

  let headers: string[] = [];
  let msisdnColIdx = -1;
  let orderCountColIdx = -1;
  let tsOrderColIdx = -1;
  let lifetimeServedColIdx = -1;
  let statusDetailsColIdx = -1;
  let leadStatusColIdx = -1;
  let leadSourceColIdx = -1;
  let dndStatusColIdx = -1;
  const detectedColumns: string[] = [];

  const strTable: string[] = [''];
  const strToId = new Map<string, number>();
  const intern = (raw: string): number => {
    if (!raw) return 0;
    const s = raw.trim();
    if (!s || isNullLikeValue(s)) return 0;
    const existing = strToId.get(s);
    if (existing !== undefined) return existing;
    const id = strTable.length;
    strTable.push(s);
    strToId.set(s, id);
    return id;
  };

  const seenNums = new Set<number>();
  const seenStrs = new Set<string>();
  const orderCountNums = new Map<number, number>();
  const orderCountStrs = new Map<string, number>();
  const tsOrderNums = new Map<number, number>();
  const tsOrderStrs = new Map<string, number>();
  const lifetimeServedNums = new Map<number, number>();
  const lifetimeServedStrs = new Map<string, number>();
  const statusDetailsNums = new Map<number, number>();
  const statusDetailsStrs = new Map<string, number>();
  const leadStatusNums = new Map<number, number>();
  const leadStatusStrs = new Map<string, number>();
  const leadSourceNums = new Map<number, number>();
  const leadSourceStrs = new Map<string, number>();
  const dndStatusNums = new Map<number, number>();
  const dndStatusStrs = new Map<string, number>();
  const leadStatusCounts = new Map<string, number>();

  const MONTH_ALIASES = new Set([
    'month', 'monthname', 'calmonth', 'callmonth', 'ordermonth', 'period', 'date', 'monthyear', 'mth', 'billingmonth',
  ]);
  const ORDER_COUNT_MONTH_PRIMARY_ALIASES = new Set([
    'ordercountmonth', 'tsorder', 'tsorders', 'tsplaced', 'telesalesorder', 'telesalesorders',
  ]);
  const ORDER_COUNT_MONTH_FALLBACK_ALIASES = new Set([
    'ordercount', 'orderscount', 'ordercnt', 'orders', 'order',
  ]);
  const ALL_ORDER_PRIMARY_ALIASES = new Set([
    'allorder', 'allorders', 'totalorder', 'totalorders', 'lifetimeorder', 'lifetimeorders',
  ]);
  const ALL_ORDER_FALLBACK_ALIASES = new Set([
    'ordercount', 'orderscount', 'ordercnt', 'orders',
  ]);

  let monthColIdx = -1;
  let orderCountMonthColIdx = -1;
  let allOrderColIdx = -1;
  const onlyTelesalesMonthlyNums = new Map<string, number>();
  const onlyTelesalesMonthlyStrs = new Map<string, number>();
  const onlyTelesalesAllNums = new Map<number, number>();
  const onlyTelesalesAllStrs = new Map<string, number>();

  let totalRows = 0;
  let uniqueMsisdns = 0;
  let orderCountNonNullCount = 0;
  let tsOrderNonNullCount = 0;

  let orderCountHeader: string | undefined;
  let tsOrderHeader: string | undefined;
  let lifetimeServedHeader: string | undefined;
  let statusDetailsHeader: string | undefined;
  let leadSourceHeader: string | undefined;

  const resolveSchemaForHeaders = (rawHeaders: string[]) => {
    const cleanHeaders = rawHeaders.map(
      (h, i) => h.replace(/^\uFEFF/, '').trim() || `Column ${i + 1}`
    );
    let mIdx = findOrderedMsisdnColumn(cleanHeaders);
    if (
      mIdx < 0 &&
      (role === 'metabaseDnd' ||
        role === 'kamTagged' ||
        role === 'manualExclude' ||
        role === 'only_telesales_and_kam_order') &&
      cleanHeaders.length === 1
    ) {
      mIdx = 0;
    }
    let monthIdx = -1;
    let orderCountMonthIdx = -1;
    let allOrderIdx = -1;
    let ocIdx = -1;
    let tsIdx = -1;
    let lservIdx = -1;
    let sdIdx = -1;
    let lsrcIdx = -1;
    let lstatIdx = -1;
    let dndIdx = -1;
    if (mIdx >= 0) {
      if (role === 'mainCohort') {
        // Legacy TS Placed / Lifetime Placed order extraction removed:
        // Order Count and TS Order are sourced EXCLUSIVELY from only_telesales_and_kam_order.
        ocIdx = -1;
        tsIdx = -1;
        lservIdx = resolveMainCohortLifetimeServedCol(cleanHeaders, mIdx, new Set<number>());
      } else if (role === 'only_telesales_and_kam_order') {
        monthIdx = findColByAliases(cleanHeaders, MONTH_ALIASES, mIdx);
        // Priority 1: strict order_count(month) / all_order headers so they never collide
        orderCountMonthIdx = findColByAliases(cleanHeaders, ORDER_COUNT_MONTH_PRIMARY_ALIASES, mIdx);
        allOrderIdx = findColByAliases(cleanHeaders, ALL_ORDER_PRIMARY_ALIASES, mIdx);
        // Priority 2: fall back to generic order_count if primary alias is absent
        if (orderCountMonthIdx < 0) {
          const candidate = findColByAliases(cleanHeaders, ORDER_COUNT_MONTH_FALLBACK_ALIASES, mIdx);
          if (candidate >= 0 && candidate !== allOrderIdx) {
            orderCountMonthIdx = candidate;
          }
        }
        if (allOrderIdx < 0) {
          const candidate = findColByAliases(cleanHeaders, ALL_ORDER_FALLBACK_ALIASES, mIdx);
          if (candidate >= 0) {
            allOrderIdx = candidate;
          }
        }
      } else {
        // Legacy fallback disabled for non-dedicated files
        ocIdx = -1;
        tsIdx = -1;
        lservIdx = findColByAliases(cleanHeaders, LIFETIME_SERVED_ALIASES, mIdx);
      }
      sdIdx = findColByAliases(cleanHeaders, STATUS_DETAILS_ALIASES, mIdx);
      lsrcIdx = findColByAliases(cleanHeaders, LEAD_SOURCE_ALIASES, mIdx);
      if (lsrcIdx < 0) {
        lsrcIdx = findColByAliases(
          cleanHeaders,
          new Set(['source', 'cohort', 'cohortname', 'leadcohort']),
          mIdx
        );
      }
      lstatIdx = findColByAliases(cleanHeaders, LEAD_STATUS_ALIASES, mIdx);
      if (lstatIdx === sdIdx && sdIdx >= 0) {
        lstatIdx = -1;
      }
      dndIdx = findColByAliases(cleanHeaders, DND_STATUS_ALIASES, mIdx);
    }
    return {
      headers: cleanHeaders,
      msisdnColIdx: mIdx,
      orderCountColIdx: ocIdx,
      tsOrderColIdx: tsIdx,
      lifetimeServedColIdx: lservIdx,
      statusDetailsColIdx: sdIdx,
      leadSourceColIdx: lsrcIdx,
      leadStatusColIdx: lstatIdx,
      dndStatusColIdx: dndIdx,
      monthColIdx: monthIdx,
      orderCountMonthColIdx: orderCountMonthIdx,
      allOrderColIdx: allOrderIdx,
    };
  };

  const setupSchema = (rawHeaders: string[]) => {
    const s = resolveSchemaForHeaders(rawHeaders);
    if (s.msisdnColIdx < 0) {
      throw new Error(
        `No MSISDN column found in "${file.name}". Columns found: ${s.headers.slice(0, 8).join(', ')}`
      );
    }
    headers = s.headers;
    msisdnColIdx = s.msisdnColIdx;
    orderCountColIdx = s.orderCountColIdx;
    tsOrderColIdx = s.tsOrderColIdx;
    lifetimeServedColIdx = s.lifetimeServedColIdx;
    statusDetailsColIdx = s.statusDetailsColIdx;
    leadSourceColIdx = s.leadSourceColIdx;
    leadStatusColIdx = s.leadStatusColIdx;
    dndStatusColIdx = s.dndStatusColIdx;
    monthColIdx = s.monthColIdx;
    orderCountMonthColIdx = s.orderCountMonthColIdx;
    allOrderColIdx = s.allOrderColIdx;

    if (role === 'only_telesales_and_kam_order') {
      orderCountHeader = allOrderColIdx >= 0 ? headers[allOrderColIdx] : undefined;
      tsOrderHeader = orderCountMonthColIdx >= 0 ? headers[orderCountMonthColIdx] : undefined;
    } else {
      orderCountHeader = undefined;
      tsOrderHeader = undefined;
    }
    lifetimeServedHeader = lifetimeServedColIdx >= 0 ? headers[lifetimeServedColIdx] : undefined;
    statusDetailsHeader = statusDetailsColIdx >= 0 ? headers[statusDetailsColIdx] : undefined;
    leadSourceHeader = leadSourceColIdx >= 0 ? headers[leadSourceColIdx] : undefined;

    detectedColumns.length = 0;
    if (role === 'only_telesales_and_kam_order') {
      if (monthColIdx >= 0) detectedColumns.push(headers[monthColIdx]);
      if (orderCountMonthColIdx >= 0) detectedColumns.push(headers[orderCountMonthColIdx]);
      if (allOrderColIdx >= 0 && allOrderColIdx !== orderCountMonthColIdx) {
        detectedColumns.push(headers[allOrderColIdx]);
      }
    }
    if (lifetimeServedColIdx >= 0) detectedColumns.push(headers[lifetimeServedColIdx]);
    if (statusDetailsColIdx >= 0) detectedColumns.push(headers[statusDetailsColIdx]);
    if (leadSourceColIdx >= 0) detectedColumns.push(headers[leadSourceColIdx]);
    if (leadStatusColIdx >= 0 && leadStatusColIdx !== leadSourceColIdx) {
      detectedColumns.push(headers[leadStatusColIdx]);
    }
    if (dndStatusColIdx >= 0) detectedColumns.push(headers[dndStatusColIdx]);
  };

  const insertRow = (
    rawMsisdn: string,
    getCell: (colIdx: number) => string,
    getNumCell?: (colIdx: number) => number | null
  ) => {
    const { numKey, strKey, tail10NumKey } = normalizeJoinMsisdn(rawMsisdn);
    if (numKey === null && strKey === null) return;
    totalRows++;

    if (numKey !== null) {
      if (!seenNums.has(numKey)) {
        uniqueMsisdns++;
        seenNums.add(numKey);
      }
      if (tail10NumKey !== null && tail10NumKey !== numKey) {
        seenNums.add(tail10NumKey);
      }
    } else if (strKey !== null) {
      if (!seenStrs.has(strKey)) {
        uniqueMsisdns++;
        seenStrs.add(strKey);
      }
      if (tail10NumKey !== null) {
        seenNums.add(tail10NumKey);
      }
    }

    if (role === 'only_telesales_and_kam_order') {
      const monthRaw = monthColIdx >= 0 ? getCell(monthColIdx) : '';
      const yyyymm = normalizeMonthToYYYYMM(monthRaw);
      const ocMonth = orderCountMonthColIdx >= 0 ? (getNumCell ? getNumCell(orderCountMonthColIdx) : parseNullableNumber(getCell(orderCountMonthColIdx))) : null;
      const allOrd = allOrderColIdx >= 0 ? (getNumCell ? getNumCell(allOrderColIdx) : parseNullableNumber(getCell(allOrderColIdx))) : null;

      if (yyyymm && ocMonth !== null && Number.isFinite(ocMonth)) {
        tsOrderNonNullCount++;
        if (numKey !== null) {
          const kMonth = `${numKey}__${yyyymm}`;
          onlyTelesalesMonthlyNums.set(kMonth, (onlyTelesalesMonthlyNums.get(kMonth) ?? 0) + ocMonth);
        }
        if (strKey !== null) {
          const kMonth = `${strKey}__${yyyymm}`;
          onlyTelesalesMonthlyStrs.set(kMonth, (onlyTelesalesMonthlyStrs.get(kMonth) ?? 0) + ocMonth);
        }
        if (tail10NumKey !== null && tail10NumKey !== numKey) {
          const tkMonth = `${tail10NumKey}__${yyyymm}`;
          onlyTelesalesMonthlyNums.set(tkMonth, (onlyTelesalesMonthlyNums.get(tkMonth) ?? 0) + ocMonth);
        }
      }
      if (allOrd !== null && Number.isFinite(allOrd)) {
        orderCountNonNullCount++;
        if (numKey !== null) {
          onlyTelesalesAllNums.set(numKey, (onlyTelesalesAllNums.get(numKey) ?? 0) + allOrd);
        }
        if (strKey !== null) {
          onlyTelesalesAllStrs.set(strKey, (onlyTelesalesAllStrs.get(strKey) ?? 0) + allOrd);
        }
        if (tail10NumKey !== null && tail10NumKey !== numKey) {
          onlyTelesalesAllNums.set(tail10NumKey, (onlyTelesalesAllNums.get(tail10NumKey) ?? 0) + allOrd);
        }
      }
    }

    // Legacy Order_Count / TS_Order extraction from non-dedicated files removed:
    // Order Count and TS Order are sourced EXCLUSIVELY from only_telesales_and_kam_order.

    if (lifetimeServedColIdx >= 0) {
      const n = getNumCell
        ? getNumCell(lifetimeServedColIdx)
        : parseNullableNumber(getCell(lifetimeServedColIdx));
      if (n !== null) {
        if (numKey !== null) {
          lifetimeServedNums.set(numKey, (lifetimeServedNums.get(numKey) ?? 0) + n);
        } else if (strKey !== null) {
          lifetimeServedStrs.set(strKey, (lifetimeServedStrs.get(strKey) ?? 0) + n);
          if (tail10NumKey !== null && !lifetimeServedNums.has(tail10NumKey)) {
            lifetimeServedNums.set(tail10NumKey, n);
          }
        }
        if (
          numKey !== null &&
          tail10NumKey !== null &&
          tail10NumKey !== numKey &&
          !lifetimeServedNums.has(tail10NumKey)
        ) {
          lifetimeServedNums.set(tail10NumKey, n);
        }
      }
    }

    if (statusDetailsColIdx >= 0) {
      const raw = getCell(statusDetailsColIdx);
      const id = intern(raw);
      if (id !== 0) {
        if (numKey !== null && !statusDetailsNums.has(numKey)) statusDetailsNums.set(numKey, id);
        else if (strKey !== null && !statusDetailsStrs.has(strKey)) statusDetailsStrs.set(strKey, id);
        if (tail10NumKey !== null && tail10NumKey !== numKey && !statusDetailsNums.has(tail10NumKey)) {
          statusDetailsNums.set(tail10NumKey, id);
        }
        const label = strTable[id];
        if (label) {
          leadStatusCounts.set(label, (leadStatusCounts.get(label) ?? 0) + 1);
        }
      }
    }

    if (leadSourceColIdx >= 0) {
      const raw = getCell(leadSourceColIdx);
      const id = intern(raw);
      if (id !== 0) {
        if (numKey !== null && !leadSourceNums.has(numKey)) leadSourceNums.set(numKey, id);
        else if (strKey !== null && !leadSourceStrs.has(strKey)) leadSourceStrs.set(strKey, id);
        if (tail10NumKey !== null && tail10NumKey !== numKey && !leadSourceNums.has(tail10NumKey)) {
          leadSourceNums.set(tail10NumKey, id);
        }
        const label = strTable[id];
        if (label) {
          leadStatusCounts.set(label, (leadStatusCounts.get(label) ?? 0) + 1);
        }
      }
    }

    if (leadStatusColIdx >= 0) {
      const raw = getCell(leadStatusColIdx);
      const id = intern(raw);
      if (id !== 0) {
        if (numKey !== null && !leadStatusNums.has(numKey)) leadStatusNums.set(numKey, id);
        else if (strKey !== null && !leadStatusStrs.has(strKey)) leadStatusStrs.set(strKey, id);
        if (tail10NumKey !== null && tail10NumKey !== numKey && !leadStatusNums.has(tail10NumKey)) {
          leadStatusNums.set(tail10NumKey, id);
        }
        if (leadStatusColIdx !== leadSourceColIdx) {
          const label = strTable[id];
          if (label) {
            leadStatusCounts.set(label, (leadStatusCounts.get(label) ?? 0) + 1);
          }
        }
      }
    }

    if (dndStatusColIdx >= 0) {
      const raw = getCell(dndStatusColIdx);
      const id = intern(raw);
      if (id !== 0) {
        if (numKey !== null && !dndStatusNums.has(numKey)) dndStatusNums.set(numKey, id);
        else if (strKey !== null && !dndStatusStrs.has(strKey)) dndStatusStrs.set(strKey, id);
        if (tail10NumKey !== null && tail10NumKey !== numKey && !dndStatusNums.has(tail10NumKey)) {
          dndStatusNums.set(tail10NumKey, id);
        }
      }
    }
  };

  let refHeaderEndByte = 0;
  let refDelimiter = ',';
  let refPhysicalDataRows = 0;
  const refExcelSheets: ReferencePreviewExcelSheet[] = [];

  if (isCsv) {
    await ensurePapa();
    // True chunked byte-slice streaming CSV loader: safe for 1GB+ files with low RAM
    const headProbeBuf = await file.slice(0, Math.min(file.size, 65_536)).arrayBuffer();
    refHeaderEndByte = findHeaderEndAndBom(new Uint8Array(headProbeBuf)).headerEndByte;

    const CHUNK_SIZE = 4 * 1024 * 1024; // 4 MB
    const decoder = new TextDecoder('utf-8');
    let offset = 0;
    let leftover = '';
    let schemaReady = false;
    let delimiter = ',';
    let lastEmit = performance.now();

    self.postMessage({
      type: 'REFERENCE_FILE_PROGRESS',
      role,
      percent: 1,
      rowsLoaded: 0,
      bytesRead: 0,
      totalBytes: file.size,
      fileName: file.name,
    });

    while (offset < file.size) {
      const end = Math.min(file.size, offset + CHUNK_SIZE);
      const buf = await file.slice(offset, end).arrayBuffer();
      let chunkStr = decoder.decode(new Uint8Array(buf), { stream: end < file.size });
      if (offset === 0) {
        chunkStr = chunkStr.replace(/^\uFEFF/, '');
      }
      const combined = leftover + chunkStr;

      let processText = combined;
      if (end < file.size) {
        // Find last safe newline outside quotes
        let lastNl = combined.lastIndexOf('\n');
        if (lastNl >= 0) {
          // Ensure we do not cut inside a multi-line quoted CSV field
          let quotes = 0;
          for (let qi = 0; qi < lastNl; qi++) {
            if (combined.charCodeAt(qi) === 34) quotes++;
          }
          if ((quotes & 1) === 1) {
            const prevNl = combined.lastIndexOf('\n', lastNl - 1);
            if (prevNl >= 0) {
              lastNl = prevNl;
            } else {
              leftover = combined;
              offset = end;
              continue;
            }
          }
          processText = combined.slice(0, lastNl);
          leftover = combined.slice(lastNl + 1);
        } else {
          leftover = combined;
          offset = end;
          continue;
        }
      } else {
        leftover = '';
      }

      if (!schemaReady) {
        const firstLineEnd = processText.indexOf('\n');
        const headerLine = firstLineEnd >= 0 ? processText.slice(0, firstLineEnd) : processText;
        const commaCnt = (headerLine.match(/,/g) || []).length;
        const semiCnt = (headerLine.match(/;/g) || []).length;
        const tabCnt = (headerLine.match(/\t/g) || []).length;
        delimiter = tabCnt > commaCnt && tabCnt > semiCnt ? '\t' : semiCnt > commaCnt ? ';' : ',';
        refDelimiter = delimiter;
      }

      const parsed = Papa.parse<string[]>(processText, {
        delimiter,
        skipEmptyLines: true,
        dynamicTyping: false,
      });
      const rows = parsed.data ?? [];
      let startRow = 0;
      if (!schemaReady) {
        if (rows.length === 0) {
          offset = end;
          continue;
        }
        setupSchema(rows[0].map((v) => String(v ?? '')));
        schemaReady = true;
        startRow = 1;
      }

      for (let r = startRow; r < rows.length; r++) {
        const row = rows[r];
        if (!row || row.length === 0) continue;
        refPhysicalDataRows++;
        insertRow(String(row[msisdnColIdx] ?? ''), (c) => String(row[c] ?? '').trim());
      }

      offset = end;
      const now = performance.now();
      if (now - lastEmit > 120 || offset >= file.size) {
        self.postMessage({
          type: 'REFERENCE_FILE_PROGRESS',
          role,
          percent: Math.min(99, Math.round(((offset / Math.max(1, file.size)) * 100) * 100) / 100),
          rowsLoaded: totalRows,
          bytesRead: offset,
          totalBytes: file.size,
          fileName: file.name,
        });
        lastEmit = now;
      }
    }

    if (!schemaReady) {
      throw new Error(`"${file.name}" is empty.`);
    }
  } else {
    self.postMessage({
      type: 'REFERENCE_FILE_PROGRESS',
      role,
      percent: 5,
      rowsLoaded: 0,
      bytesRead: 0,
      totalBytes: file.size,
      fileName: file.name,
    });
    await ensureXlsx();
    const buf = await file.arrayBuffer();
    self.postMessage({
      type: 'REFERENCE_FILE_PROGRESS',
      role,
      percent: 18,
      rowsLoaded: 0,
      bytesRead: file.size,
      totalBytes: file.size,
      fileName: file.name,
    });
    const wb = XLSX.read(new Uint8Array(buf), {
      type: 'array',
      dense: true,
      cellDates: false,
      cellFormula: false,
      cellHTML: false,
      cellStyles: false,
      cellText: false,
      cellNF: true,
      raw: true,
    });
    if (!wb.SheetNames || wb.SheetNames.length === 0) {
      throw new Error(`"${file.name}" has no worksheets.`);
    }
    interface SheetCandidate {
      sheetIdx: number;
      rng: XLSXTypes.Range;
      dense: (XLSXTypes.CellObject | undefined)[][];
      headerRowIdx: number;
      schema: ReturnType<typeof resolveSchemaForHeaders>;
      score: number;
    }
    const candidates: SheetCandidate[] = [];
    for (let s = 0; s < wb.SheetNames.length; s++) {
      const sheet = wb.Sheets[wb.SheetNames[s]];
      const ref = sheet?.['!ref'];
      if (!ref) continue;
      const rng = XLSX.utils.decode_range(ref);
      const dense = getDenseRows(sheet);
      const colCount = Math.max(0, rng.e.c - rng.s.c + 1);

      let bestRow: { headerRowIdx: number; schema: ReturnType<typeof resolveSchemaForHeaders>; score: number } | null = null;
      const maxHeaderProbe = Math.min(rng.e.r, rng.s.r + 10);
      for (let hr = rng.s.r; hr <= maxHeaderProbe; hr++) {
        const candidateRow = dense[hr] ?? [];
        const candidateHeaders: string[] = new Array(colCount);
        for (let c = 0; c < colCount; c++) {
          candidateHeaders[c] = cellToRawString(candidateRow[rng.s.c + c]);
        }
        const schema = resolveSchemaForHeaders(candidateHeaders);
        if (schema.msisdnColIdx < 0) continue;
        let score = 1;
        if (role === 'mainCohort') {
          if (schema.lifetimeServedColIdx >= 0) score += 8;
          if (schema.statusDetailsColIdx >= 0) score += 5;
        } else if (role === 'allCityCold') {
          if (schema.leadSourceColIdx >= 0) score += 10;
          if (schema.leadStatusColIdx >= 0) score += 5;
        } else if (role === 'only_telesales_and_kam_order') {
          if (schema.monthColIdx >= 0) score += 10;
          if (schema.orderCountMonthColIdx >= 0) score += 10;
          if (schema.allOrderColIdx >= 0) score += 10;
        } else {
          if (schema.tsOrderColIdx >= 0) score += 10;
        }
        if (schema.dndStatusColIdx >= 0) score += 1;
        if (!bestRow || score > bestRow.score) {
          bestRow = { headerRowIdx: hr, schema, score };
        }
        if (score >= 21) break;
      }
      if (bestRow) {
        candidates.push({
          sheetIdx: s,
          rng,
          dense,
          headerRowIdx: bestRow.headerRowIdx,
          schema: bestRow.schema,
          score: bestRow.score,
        });
      }
    }

    if (candidates.length === 0) {
      const firstSheet = wb.Sheets[wb.SheetNames[0]];
      const firstRef = firstSheet?.['!ref'];
      if (firstRef) {
        const rng = XLSX.utils.decode_range(firstRef);
        const dense = getDenseRows(firstSheet);
        const colCount = Math.max(0, rng.e.c - rng.s.c + 1);
        const firstHeaders = new Array<string>(colCount);
        for (let c = 0; c < colCount; c++) {
          firstHeaders[c] = cellToRawString(dense[rng.s.r]?.[rng.s.c + c]);
        }
        setupSchema(firstHeaders); // throws descriptive missing-MSISDN error
      }
      throw new Error(`"${file.name}" contains no readable data.`);
    }

    candidates.sort((a, b) => b.score - a.score || a.sheetIdx - b.sheetIdx);
    const primary = candidates[0];
    setupSchema(primary.schema.headers);

    const totalEstimatedRows = candidates.reduce(
      (sum, c) => sum + Math.max(0, c.rng.e.r - c.headerRowIdx),
      0
    );
    let rowsScanned = 0;
    let lastEmit = performance.now();
    self.postMessage({
      type: 'REFERENCE_FILE_PROGRESS',
      role,
      percent: 25,
      rowsLoaded: 0,
      totalRows: totalEstimatedRows,
      bytesRead: file.size,
      totalBytes: file.size,
      fileName: file.name,
    });

    for (let ci = 0; ci < candidates.length; ci++) {
      const cand = candidates[ci];
      // Apply this sheet's own column mapping so multi-tab workbooks never misalign columns
      const sSchema = cand.schema;
      msisdnColIdx = sSchema.msisdnColIdx;
      orderCountColIdx = sSchema.orderCountColIdx;
      tsOrderColIdx = sSchema.tsOrderColIdx;
      lifetimeServedColIdx = sSchema.lifetimeServedColIdx;
      statusDetailsColIdx = sSchema.statusDetailsColIdx;
      leadSourceColIdx = sSchema.leadSourceColIdx;
      leadStatusColIdx = sSchema.leadStatusColIdx;
      dndStatusColIdx = sSchema.dndStatusColIdx;
      monthColIdx = sSchema.monthColIdx;
      orderCountMonthColIdx = sSchema.orderCountMonthColIdx;
      allOrderColIdx = sSchema.allOrderColIdx;
      if (ci > 0) {
        // Record any newly seen key headers on secondary tabs if primary lacked them
        if (role === 'only_telesales_and_kam_order') {
          if (!orderCountHeader && allOrderColIdx >= 0) {
            orderCountHeader = sSchema.headers[allOrderColIdx];
          }
          if (!tsOrderHeader && orderCountMonthColIdx >= 0) {
            tsOrderHeader = sSchema.headers[orderCountMonthColIdx];
          }
        }
        if (!lifetimeServedHeader && lifetimeServedColIdx >= 0) {
          lifetimeServedHeader = sSchema.headers[lifetimeServedColIdx];
        }
        if (!statusDetailsHeader && statusDetailsColIdx >= 0) {
          statusDetailsHeader = sSchema.headers[statusDetailsColIdx];
        }
        if (!leadSourceHeader && leadSourceColIdx >= 0) {
          leadSourceHeader = sSchema.headers[leadSourceColIdx];
        }
      }

      const { rng, dense, headerRowIdx } = cand;
      refExcelSheets.push({
        sheetName: wb.SheetNames[cand.sheetIdx] || `Sheet${ci + 1}`,
        headers: cand.schema.headers,
        dense,
        headerRowIdx,
        startCol: rng.s.c,
        colCount: Math.max(0, rng.e.c - rng.s.c + 1),
        rowCount: Math.max(0, rng.e.r - headerRowIdx),
      });
      for (let r = headerRowIdx + 1; r <= rng.e.r; r++) {
        rowsScanned++;
        const sRow = dense[r];
        if (sRow) {
          insertRow(
            cellToMsisdnString(sRow[rng.s.c + msisdnColIdx]),
            (c) => cellToRawString(sRow[rng.s.c + c]).trim(),
            (c) => cellToNullableNumber(sRow[rng.s.c + c])
          );
        }
        if ((rowsScanned & 16383) === 0) {
          const now = performance.now();
          if (now - lastEmit > 120) {
            const frac = totalEstimatedRows > 0 ? rowsScanned / totalEstimatedRows : 1;
            self.postMessage({
              type: 'REFERENCE_FILE_PROGRESS',
              role,
              percent: Math.min(98, Math.round((25 + frac * 73) * 100) / 100),
              rowsLoaded: totalRows,
              totalRows: totalEstimatedRows,
              bytesRead: file.size,
              totalBytes: file.size,
              fileName: file.name,
            });
            lastEmit = now;
          }
        }
      }
      const frac = totalEstimatedRows > 0 ? rowsScanned / totalEstimatedRows : 1;
      self.postMessage({
        type: 'REFERENCE_FILE_PROGRESS',
        role,
        percent: Math.min(98, Math.round((25 + frac * 73) * 100) / 100),
        rowsLoaded: totalRows,
        totalRows: totalEstimatedRows,
        bytesRead: file.size,
        totalBytes: file.size,
        fileName: file.name,
      });
    }
    // Restore primary schema flags for refObj metadata
    headers = primary.schema.headers;
    msisdnColIdx = primary.schema.msisdnColIdx;
    orderCountColIdx = orderCountHeader ? primary.schema.orderCountColIdx >= 0 ? primary.schema.orderCountColIdx : 0 : -1;
    tsOrderColIdx = tsOrderHeader ? primary.schema.tsOrderColIdx >= 0 ? primary.schema.tsOrderColIdx : 0 : -1;
    lifetimeServedColIdx = lifetimeServedHeader ? primary.schema.lifetimeServedColIdx >= 0 ? primary.schema.lifetimeServedColIdx : 0 : -1;
    statusDetailsColIdx = statusDetailsHeader ? primary.schema.statusDetailsColIdx >= 0 ? primary.schema.statusDetailsColIdx : 0 : -1;
    leadSourceColIdx = leadSourceHeader ? primary.schema.leadSourceColIdx >= 0 ? primary.schema.leadSourceColIdx : 0 : -1;
    monthColIdx = primary.schema.monthColIdx;
    orderCountMonthColIdx = tsOrderHeader ? (primary.schema.orderCountMonthColIdx >= 0 ? primary.schema.orderCountMonthColIdx : 0) : -1;
    allOrderColIdx = orderCountHeader ? (primary.schema.allOrderColIdx >= 0 ? primary.schema.allOrderColIdx : 0) : -1;
  }

  const refObj: ReferenceFileLookup = {
    role,
    fileName: file.name,
    fileSize: file.size,
    sheetName: isCsv ? 'CSV' : refExcelSheets[0]?.sheetName ?? 'Sheet1',
    columnCount: headers.length,
    msisdnHeader: headers[msisdnColIdx],
    detectedColumns,
    totalRows,
    uniqueMsisdns,
    strTable,
    strToId,
    seenNums,
    seenStrs,
    hasOrderCountCol: role === 'only_telesales_and_kam_order' && (allOrderColIdx >= 0 || onlyTelesalesAllNums.size > 0 || onlyTelesalesAllStrs.size > 0),
    orderCountNums,
    orderCountStrs,
    hasTsOrderCol: role === 'only_telesales_and_kam_order' && (orderCountMonthColIdx >= 0 || onlyTelesalesMonthlyNums.size > 0 || onlyTelesalesMonthlyStrs.size > 0),
    tsOrderNums,
    tsOrderStrs,
    hasLifetimeServedCol: lifetimeServedColIdx >= 0 || lifetimeServedNums.size > 0 || lifetimeServedStrs.size > 0,
    lifetimeServedNums,
    lifetimeServedStrs,
    hasStatusDetailsCol: statusDetailsColIdx >= 0 || statusDetailsNums.size > 0 || statusDetailsStrs.size > 0,
    statusDetailsNums,
    statusDetailsStrs,
    hasLeadStatusCol: leadStatusColIdx >= 0 || leadStatusNums.size > 0 || leadStatusStrs.size > 0,
    leadStatusNums,
    leadStatusStrs,
    hasLeadSourceCol: leadSourceColIdx >= 0 || leadSourceNums.size > 0 || leadSourceStrs.size > 0,
    leadSourceNums,
    leadSourceStrs,
    hasDndStatusCol: dndStatusColIdx >= 0 || dndStatusNums.size > 0 || dndStatusStrs.size > 0,
    dndStatusNums,
    dndStatusStrs,
    leadStatusCounts,
    orderCountHeader,
    tsOrderHeader,
    lifetimeServedHeader,
    statusDetailsHeader,
    leadSourceHeader,
    orderCountNonNullCount,
    tsOrderNonNullCount,
    onlyTelesalesMonthlyNums,
    onlyTelesalesMonthlyStrs,
    onlyTelesalesAllNums,
    onlyTelesalesAllStrs,
  };

  referenceLookups[role] = refObj;
  const previewTotalRows = isCsv
    ? refPhysicalDataRows
    : refExcelSheets.reduce((sum, sh) => sum + sh.rowCount, 0);
  referencePreviewCache[role] = {
    role,
    file,
    fileName: file.name,
    fileSize: file.size,
    ext: isCsv ? 'csv' : lower.endsWith('.xls') ? 'xls' : 'xlsx',
    headers,
    totalRows: previewTotalRows,
    delimiter: refDelimiter,
    headerEndByte: refHeaderEndByte,
    excelSheets: isCsv ? undefined : refExcelSheets,
  };
  clearLeadStatusResolveCache();
  combinerColUniqueValuesCache = null;

  if (customerMappingCache) {
    syncOrderedStatsOnStore(customerMappingCache);
  }

  broadcastReferenceReady(role, refObj);
}

function clearReferenceFile(role: ReferenceFileRole) {
  referenceLookups[role] = null;
  referencePreviewCache[role] = null;
  clearLeadStatusResolveCache();
  combinerColUniqueValuesCache = null;
  if (customerMappingCache) {
    syncOrderedStatsOnStore(customerMappingCache);
  }
  self.postMessage({
    type: 'REFERENCE_FILE_CLEARED',
    role,
    stats: customerMappingCache?.stats ?? null,
    uniqueLeadStatuses: collectUniqueLeadStatuses(),
  });
  if (role === 'ordered') {
    self.postMessage({
      type: 'ORDERED_CUSTOMER_CLEARED',
      stats: customerMappingCache?.stats ?? null,
    });
  }
}

async function exportCustomerMapping(
  format: ExportFormat,
  fileName: string,
  includeBom: boolean,
  fileHandle?: FileSystemFileHandle,
  sheetIndex?: number,
  options?: {
    search?: string;
    sortBy?: string;
    sortDir?: 'asc' | 'desc';
    leadSourceFilter?: string;
    columnFilters?: Record<string, string[]>;
    expectedTotalRows?: number;
    emitAllExportKey?: AllExportFileKey;
  }
) {
  if (!customerMappingCache) {
    throw new Error('Generate Customer Mapping Data first before exporting.');
  }
  const store = customerMappingCache;
  if (!store.joinedValid) {
    syncOrderedStatsOnStore(store);
  }
  if (options?.sortBy) {
    sortCustomerStore(store, options.sortBy, options.sortDir ?? 'asc');
  }

  const finalName = fileName.toLowerCase().endsWith(`.${format}`)
    ? fileName
    : `${fileName}.${format}`;

  const exportStart =
    sheetIndex && sheetIndex >= 1
      ? Math.min(store.count, (sheetIndex - 1) * CUSTOMER_MAPPING_EXCEL_MAX_ROWS)
      : 0;
  const exportEnd =
    sheetIndex && sheetIndex >= 1
      ? Math.min(store.count, sheetIndex * CUSTOMER_MAPPING_EXCEL_MAX_ROWS)
      : store.count;
  const scanTotal = Math.max(0, exportEnd - exportStart);
  const filter = prepareCustomerMappingFilter(
    options?.leadSourceFilter,
    options?.search,
    options?.columnFilters
  );
  const progressTotal =
    filter.active && typeof options?.expectedTotalRows === 'number' && options.expectedTotalRows >= 0
      ? options.expectedTotalRows
      : scanTotal;

  const hasRecentCols = Boolean(store.recentRangeLabel && store.recentRangeLabel.trim());
  const exportHeaders = buildCustomerMappingHeaders(store.recentRangeLabel);

  if (format === 'csv') {
    const encoder = new TextEncoder();
    let writable: FileSystemWritableFileStream | null = null;
    const parts: BlobPart[] = [];
    if (fileHandle) writable = await fileHandle.createWritable();

    const headerBytes = encoder.encode(
      exportHeaders.map((h) => escapeCsvCell(h)).join(',') + '\r\n'
    );
    if (writable) {
      if (includeBom) await writable.write(new Uint8Array([0xef, 0xbb, 0xbf]));
      await writable.write(headerBytes);
    } else {
      if (includeBom) parts.push(new Uint8Array([0xef, 0xbb, 0xbf]));
      parts.push(headerBytes);
    }

    const sortedIndices = store.sortedIndices;
    const strTable = store.joinedStrTable;
    const dialedArr = store.dialed;
    const ansArr = store.ans;
    const s30Arr = store.s30;
    const s30PlusArr = store.s30Plus;
    const s45PlusArr = store.s45Plus;
    const s80PlusArr = store.s80Plus;
    const midnightArr = store.midnight;
    const earlyMorningArr = store.earlyMorning;
    const morningArr = store.morning;
    const noonArr = store.noon;
    const afternoonArr = store.afternoon;
    const eveningArr = store.evening;
    const nightArr = store.night;
    const notReqArr = store.notRequiredNow;
    const discArr = store.disconnectedCall;
    const ocArr = store.orderCountArr;
    const tsArr = store.tsOrderArr;
    const sdIdArr = store.statusDetailsIdArr;
    const catIdArr = store.categoryIdArr;
    const dndIdArr = store.dndIdArr;
    const lmIdArr = store.leadMappingIdArr;
    const talkMsArr = store.lastTalkingDateMsArr;
    const talkDateArr = store.lastTalkingDateArr;
    const foundMonthArr = store.foundMonthCountArr;
    const filterActive = filter.active;

    let buf: string[] = [];
    let exportedCount = 0;
    let lastEmit = performance.now();
    for (let pos = exportStart; pos < exportEnd; pos++) {
      const idx = sortedIndices[pos];
      if (filterActive && !matchesCustomerMappingFilter(store, idx, filter)) continue;

      const msisdnInt = normalizeValidMsisdn(getStoreMsisdnStr(store, idx));
      if (msisdnInt === null) continue;
      const msisdn = String(msisdnInt);
      const dialed = dialedArr[idx];
      const ans = ansArr[idx];
      const notRequiredNow = notReqArr[idx];
      const disconnectedCall = discArr[idx];
      const ansRatioCsv = dialed > 0 && ans > 0 ? Number((ans / dialed).toFixed(6)) : '';
      const notReqRatioCsv = ans > 0 && notRequiredNow > 0 ? Number((notRequiredNow / ans).toFixed(6)) : '';
      const discRatioCsv = ans > 0 && disconnectedCall > 0 ? Number((disconnectedCall / ans).toFixed(6)) : '';
      const ocVal = ocArr[idx];
      const tsVal = tsArr[idx];
      const leadConvRatio = computeLeadConversionRatio(ans, tsVal);
      const talkMs = talkMsArr[idx];
      const csvTalkDate =
        Number.isFinite(talkMs) && talkMs > 0 ? (talkDateArr[idx] ?? '') : '';

      const rDial = hasRecentCols ? (store.recentDial[idx] ?? 0) : 0;
      const rAns = hasRecentCols ? (store.recentAns[idx] ?? 0) : 0;
      const rIsNoDial = rDial === 0;
      const rAnsRatioCsv = !rIsNoDial && rAns > 0 ? Number((rAns / rDial).toFixed(6)) : '';
      const rTimePeriod = hasRecentCols ? (rIsNoDial ? 'No Dial' : computeRecentTimePeriod(store, idx)) : '';
      const rCategory = hasRecentCols
        ? rIsNoDial
          ? 'No Dial'
          : getCachedRecentCategory(
              store,
              idx,
              Number.isNaN(store.lifetimeServedArr[idx]) ? null : store.lifetimeServedArr[idx],
              strTable[sdIdArr[idx]] ?? ''
            )
        : '';
      const rFinalCallStatus = hasRecentCols && !rIsNoDial ? computeRecentFinalCallStatus(store, idx) : '';
      const rTotalTalkSec = hasRecentCols && !rIsNoDial ? (store.recentTotalTalkSec[idx] ?? 0) : 0;
      const rAvgTalkSec = hasRecentCols && !rIsNoDial && rAns > 0 ? rTotalTalkSec / rAns : 0;
      const lifetimeTotalTalkSec = dialed > 0 ? (store.totalTalkSec[idx] ?? 0) : 0;
      const lifetimeAvgTalkSec = ans > 0 ? lifetimeTotalTalkSec / ans : 0;
      const recentCsvTail = hasRecentCols
        ? rIsNoDial
          ? ',,,,No Dial,No Dial,,,'
          : `,${rDial},${rAns},${rAnsRatioCsv},${escapeCsvCell(rTimePeriod)},${escapeCsvCell(rCategory)},${escapeCsvCell(rFinalCallStatus)},${escapeCsvCell(formatTalkTimeSeconds(rTotalTalkSec))},${escapeCsvCell(formatTalkTimeSeconds(rAvgTalkSec))}`
        : '';

      const line =
        escapeCsvCell(msisdn) + ',' +
        dialed + ',' +
        ans + ',' +
        s30Arr[idx] + ',' +
        s30PlusArr[idx] + ',' +
        s45PlusArr[idx] + ',' +
        s80PlusArr[idx] + ',' +
        midnightArr[idx] + ',' +
        earlyMorningArr[idx] + ',' +
        morningArr[idx] + ',' +
        noonArr[idx] + ',' +
        afternoonArr[idx] + ',' +
        eveningArr[idx] + ',' +
        nightArr[idx] + ',' +
        escapeCsvCell(computeTimePeriodSummary(store, idx)) + ',' +
        ansRatioCsv + ',' +
        escapeCsvCell(formatTalkTimeSeconds(lifetimeTotalTalkSec)) + ',' +
        escapeCsvCell(formatTalkTimeSeconds(lifetimeAvgTalkSec)) + ',' +
        foundMonthArr[idx] + ',' +
        escapeCsvCell(strTable[catIdArr[idx]] ?? 'No Answer') + ',' +
        escapeCsvCell(csvTalkDate) + ',' +
        escapeCsvCell(computeFinalCallStatus(store, idx)) + ',' +
        (Number.isNaN(ocVal) ? '' : ocVal) + ',' +
        (Number.isNaN(tsVal) ? '' : tsVal) + ',' +
        (leadConvRatio === null ? '' : leadConvRatio) + ',' +
        escapeCsvCell(strTable[sdIdArr[idx]] ?? '') + ',' +
        (notRequiredNow > 0 ? notRequiredNow : '') + ',' +
        (disconnectedCall > 0 ? disconnectedCall : '') + ',' +
        notReqRatioCsv + ',' +
        discRatioCsv + ',' +
        escapeCsvCell(strTable[dndIdArr[idx]] ?? 'Non DND') + ',' +
        escapeCsvCell(strTable[lmIdArr[idx]] ?? 'Internal Lead') +
        recentCsvTail;

      buf.push(line);
      exportedCount++;

      if (buf.length >= 16_384) {
        if (options?.emitAllExportKey && activeExportAbortSignal.aborted) {
          throw new DOMException('Export cancelled', 'AbortError');
        }
        const chunk = encoder.encode(buf.join('\r\n') + '\r\n');
        if (writable) await writable.write(chunk);
        else parts.push(chunk);
        buf = [];
        if (options?.emitAllExportKey) {
          await new Promise<void>((res) => setTimeout(res, 0));
        }
        const now = performance.now();
        if (now - lastEmit > 100) {
          const scanned = pos - exportStart + 1;
          const pct = Math.min(97, Math.round(((scanned / Math.max(1, scanTotal)) * 97) * 100) / 100);
          if (options?.emitAllExportKey) {
            self.postMessage({
              type: 'ALL_EXPORT_FILES_PROGRESS',
              key: options.emitAllExportKey,
              phase: 'Exporting Customer Status CSV…',
              percent: pct,
              rowsDone: exportedCount,
              totalRows: progressTotal,
            });
          } else {
            self.postMessage({
              type: 'CUSTOMER_MAPPING_EXPORT_PROGRESS',
              phase: filter.active ? 'Exporting filtered CSV…' : 'Exporting Customer Mapping CSV…',
              percent: pct,
              rowsDone: exportedCount,
              totalRows: progressTotal,
            });
          }
          lastEmit = now;
        }
      }
    }

    if (buf.length > 0) {
      const tail = encoder.encode(buf.join('\r\n'));
      if (writable) await writable.write(tail);
      else parts.push(tail);
    }

    if (writable) {
      await writable.close();
      if (options?.emitAllExportKey) {
        self.postMessage({
          type: 'ALL_EXPORT_FILES_READY',
          key: options.emitAllExportKey,
          streamedToDisk: true,
          fileName: finalName,
          totalRows: exportedCount,
          splitSheets: 1,
        });
      } else {
        self.postMessage({
          type: 'CUSTOMER_MAPPING_EXPORT_READY',
          streamedToDisk: true,
          fileName: finalName,
          totalRows: exportedCount,
          splitSheets: 1,
        });
      }
      return;
    }

    if (options?.emitAllExportKey) {
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PROGRESS',
        key: options.emitAllExportKey,
        phase: 'Preparing CSV download…',
        percent: 99,
        rowsDone: exportedCount,
        totalRows: exportedCount,
      });
    } else {
      self.postMessage({
        type: 'CUSTOMER_MAPPING_EXPORT_PROGRESS',
        phase: 'Preparing CSV download…',
        percent: 99,
        rowsDone: exportedCount,
        totalRows: exportedCount,
      });
    }

    const blob = new Blob(parts, { type: 'text/csv;charset=utf-8;' });
    if (options?.emitAllExportKey) {
      self.postMessage({
        type: 'ALL_EXPORT_FILES_READY',
        key: options.emitAllExportKey,
        blob,
        fileName: finalName,
        totalRows: exportedCount,
        splitSheets: 1,
      });
    } else {
      self.postMessage({
        type: 'CUSTOMER_MAPPING_EXPORT_READY',
        blob,
        fileName: finalName,
        totalRows: exportedCount,
        splitSheets: 1,
      });
    }
    return;
  }

  // Fast streaming Excel (.xlsx) export with auto-split every 900,000 rows (Sheet1, Sheet2, ...)
  const writer = new FastXlsxWriter();
  const textStyle = writer.registerStyle('@');
  const intStyle = writer.registerStyle('0');
  const dec2Style = writer.registerStyle('0.00');
  const pctStyle = writer.registerStyle('0.00%');
  const dateStyle = writer.registerStyle('yyyy-mm-dd');
  const durationStyle = writer.registerStyle('[h]:mm:ss');
  const colWidths = exportHeaders.map((h) => estimateHeaderColWidth(h));
  let sheetIdx = 1;
  const initialSheetName = sheetIndex && sheetIndex >= 1 ? `Sheet${sheetIndex}` : 'Sheet1';
  writer.beginSheet(initialSheetName, exportHeaders, colWidths);

  const sortedIndices = store.sortedIndices;
  const strTable = store.joinedStrTable;
  const msisdnNumsArr = store.msisdnNums;
  const dialedArr = store.dialed;
  const ansArr = store.ans;
  const s30Arr = store.s30;
  const s30PlusArr = store.s30Plus;
  const s45PlusArr = store.s45Plus;
  const s80PlusArr = store.s80Plus;
  const midnightArr = store.midnight;
  const earlyMorningArr = store.earlyMorning;
  const morningArr = store.morning;
  const noonArr = store.noon;
  const afternoonArr = store.afternoon;
  const eveningArr = store.evening;
  const nightArr = store.night;
  const notReqArr = store.notRequiredNow;
  const discArr = store.disconnectedCall;
  const ocArr = store.orderCountArr;
  const tsArr = store.tsOrderArr;
  const sdIdArr = store.statusDetailsIdArr;
  const catIdArr = store.categoryIdArr;
  const dndIdArr = store.dndIdArr;
  const lmIdArr = store.leadMappingIdArr;
  const talkMsArr = store.lastTalkingDateMsArr;
  const foundMonthArr = store.foundMonthCountArr;
  const filterActive = filter.active;

  let exportedCount = 0;
  let lastXlsxEmit = performance.now();
  for (let pos = exportStart; pos < exportEnd; pos++) {
    const idx = sortedIndices[pos];
    if (filterActive && !matchesCustomerMappingFilter(store, idx, filter)) continue;

    const msisdnRaw = msisdnNumsArr[idx];
    const msisdnInt = normalizeValidMsisdn(
      !Number.isNaN(msisdnRaw) ? msisdnRaw : getStoreMsisdnStr(store, idx)
    );
    if (msisdnInt === null) continue;
    const dialed = dialedArr[idx];
    const ans = ansArr[idx];
    const notRequiredNow = notReqArr[idx];
    const disconnectedCall = discArr[idx];
    const ansRatio = dialed > 0 ? Number((ans / dialed).toFixed(6)) : 0;
    const notRequiredNowRatio = ans > 0 ? Number((notRequiredNow / ans).toFixed(6)) : 0;
    const disconnectedCallRatio = ans > 0 ? Number((disconnectedCall / ans).toFixed(6)) : 0;
    const ocVal = ocArr[idx];
    const tsVal = tsArr[idx];
    const leadConversionRatio = computeLeadConversionRatio(ans, tsVal);
    const talkMs = talkMsArr[idx];
    const statusDetails = strTable[sdIdArr[idx]] ?? '';
    const finalLeadMapping = strTable[lmIdArr[idx]] ?? 'Internal Lead';

    const rDial = hasRecentCols ? (store.recentDial[idx] ?? 0) : 0;
    const rAns = hasRecentCols ? (store.recentAns[idx] ?? 0) : 0;
    const rIsNoDial = rDial === 0;
    const rAnsRatio = !rIsNoDial && rAns > 0 ? Number((rAns / rDial).toFixed(6)) : 0;
    const rTimePeriod = hasRecentCols ? (rIsNoDial ? 'No Dial' : computeRecentTimePeriod(store, idx)) : '';
    const rCategory = hasRecentCols
      ? rIsNoDial
        ? 'No Dial'
        : getCachedRecentCategory(
            store,
            idx,
            Number.isNaN(store.lifetimeServedArr[idx]) ? null : store.lifetimeServedArr[idx],
            statusDetails
          )
      : '';
    const rFinalCallStatus = hasRecentCols && !rIsNoDial ? computeRecentFinalCallStatus(store, idx) : '';
    const rTotalTalkSec = hasRecentCols && !rIsNoDial ? (store.recentTotalTalkSec[idx] ?? 0) : 0;
    const rAvgTalkSec = hasRecentCols && !rIsNoDial && rAns > 0 ? rTotalTalkSec / rAns : 0;
    const lifetimeTotalTalkSec = dialed > 0 ? (store.totalTalkSec[idx] ?? 0) : 0;
    const lifetimeAvgTalkSec = ans > 0 ? lifetimeTotalTalkSec / ans : 0;
    const r = writer.getNextRowNum();
    const rowXml =
      FastXlsxWriter.cellNumber(0, r, msisdnInt, intStyle) +
      FastXlsxWriter.cellNumber(1, r, dialed, intStyle) +
      FastXlsxWriter.cellNumber(2, r, ans, intStyle) +
      FastXlsxWriter.cellNumber(3, r, s30Arr[idx], intStyle) +
      FastXlsxWriter.cellNumber(4, r, s30PlusArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(5, r, s45PlusArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(6, r, s80PlusArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(7, r, midnightArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(8, r, earlyMorningArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(9, r, morningArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(10, r, noonArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(11, r, afternoonArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(12, r, eveningArr[idx], intStyle) +
      FastXlsxWriter.cellNumber(13, r, nightArr[idx], intStyle) +
      FastXlsxWriter.cellString(14, r, computeTimePeriodSummary(store, idx), textStyle) +
      (dialed > 0 && ans > 0 && ansRatio > 0
        ? FastXlsxWriter.cellNumber(15, r, ansRatio, pctStyle)
        : '') +
      (Math.round(lifetimeTotalTalkSec) > 0
        ? FastXlsxWriter.cellNumber(16, r, lifetimeTotalTalkSec / 86_400, durationStyle)
        : '') +
      (ans > 0 && Math.round(lifetimeAvgTalkSec) > 0
        ? FastXlsxWriter.cellNumber(17, r, lifetimeAvgTalkSec / 86_400, durationStyle)
        : '') +
      FastXlsxWriter.cellNumber(18, r, foundMonthArr[idx], intStyle) +
      FastXlsxWriter.cellString(19, r, strTable[catIdArr[idx]] ?? 'No Answer', textStyle) +
      (Number.isFinite(talkMs) && talkMs > 0
        ? FastXlsxWriter.cellNumber(20, r, Math.floor(talkMs / 86_400_000) + 25569, dateStyle)
        : '') +
      FastXlsxWriter.cellString(21, r, computeFinalCallStatus(store, idx), textStyle) +
      (!Number.isNaN(ocVal) && Number.isFinite(ocVal)
        ? FastXlsxWriter.cellNumber(22, r, ocVal, Number.isInteger(ocVal) ? intStyle : dec2Style)
        : '') +
      (!Number.isNaN(tsVal) && Number.isFinite(tsVal)
        ? FastXlsxWriter.cellNumber(23, r, tsVal, Number.isInteger(tsVal) ? intStyle : dec2Style)
        : '') +
      (leadConversionRatio !== null && Number.isFinite(leadConversionRatio)
        ? FastXlsxWriter.cellNumber(24, r, leadConversionRatio, pctStyle)
        : '') +
      (statusDetails ? FastXlsxWriter.cellString(25, r, statusDetails, textStyle) : '') +
      (notRequiredNow > 0 ? FastXlsxWriter.cellNumber(26, r, notRequiredNow, intStyle) : '') +
      (disconnectedCall > 0 ? FastXlsxWriter.cellNumber(27, r, disconnectedCall, intStyle) : '') +
      (ans > 0 && notRequiredNowRatio > 0
        ? FastXlsxWriter.cellNumber(28, r, notRequiredNowRatio, pctStyle)
        : '') +
      (ans > 0 && disconnectedCallRatio > 0
        ? FastXlsxWriter.cellNumber(29, r, disconnectedCallRatio, pctStyle)
        : '') +
      FastXlsxWriter.cellString(30, r, strTable[dndIdArr[idx]] ?? 'Non DND', textStyle) +
      (finalLeadMapping ? FastXlsxWriter.cellString(31, r, finalLeadMapping, textStyle) : '') +
      (hasRecentCols
        ? rIsNoDial
          ? FastXlsxWriter.cellString(35, r, 'No Dial', textStyle) +
            FastXlsxWriter.cellString(36, r, 'No Dial', textStyle)
          : FastXlsxWriter.cellNumber(32, r, rDial, intStyle) +
            FastXlsxWriter.cellNumber(33, r, rAns, intStyle) +
            (rAns > 0 && rAnsRatio > 0
              ? FastXlsxWriter.cellNumber(34, r, rAnsRatio, pctStyle)
              : '') +
            FastXlsxWriter.cellString(35, r, rTimePeriod, textStyle) +
            FastXlsxWriter.cellString(36, r, rCategory, textStyle) +
            (rFinalCallStatus ? FastXlsxWriter.cellString(37, r, rFinalCallStatus, textStyle) : '') +
            (Math.round(rTotalTalkSec) > 0
              ? FastXlsxWriter.cellNumber(38, r, rTotalTalkSec / 86_400, durationStyle)
              : '') +
            (rAns > 0 && Math.round(rAvgTalkSec) > 0
              ? FastXlsxWriter.cellNumber(39, r, rAvgTalkSec / 86_400, durationStyle)
              : '')
        : '');

    writer.appendRawRow(rowXml);
    exportedCount++;

    if (writer.getActiveRowCount() >= CUSTOMER_MAPPING_EXCEL_MAX_ROWS) {
      void writer.finishSheet();
      sheetIdx++;
      writer.beginSheet(`Sheet${sheetIdx}`, exportHeaders, colWidths);
    }

    if ((exportedCount & 4095) === 0) {
      if (options?.emitAllExportKey && activeExportAbortSignal.aborted) {
        throw new DOMException('Export cancelled', 'AbortError');
      }
      const now = performance.now();
      if (now - lastXlsxEmit > 140) {
        if (options?.emitAllExportKey) {
          await new Promise<void>((res) => setTimeout(res, 0));
        }
        const scanned = pos - exportStart + 1;
        const pct = Math.min(95, Math.round(((scanned / Math.max(1, scanTotal)) * 95) * 100) / 100);
        if (options?.emitAllExportKey) {
          self.postMessage({
            type: 'ALL_EXPORT_FILES_PROGRESS',
            key: options.emitAllExportKey,
            phase: `Building Excel (${exportedCount.toLocaleString()} / ${progressTotal.toLocaleString()})…`,
            percent: pct,
            rowsDone: exportedCount,
            totalRows: progressTotal,
          });
        } else {
          self.postMessage({
            type: 'CUSTOMER_MAPPING_EXPORT_PROGRESS',
            phase: `Building Excel (${exportedCount.toLocaleString()} / ${progressTotal.toLocaleString()})…`,
            percent: pct,
            rowsDone: exportedCount,
            totalRows: progressTotal,
          });
        }
        lastXlsxEmit = now;
      }
    }
  }

  if (options?.emitAllExportKey) {
    self.postMessage({
      type: 'ALL_EXPORT_FILES_PROGRESS',
      key: options.emitAllExportKey,
      phase: 'Finalizing Excel workbook…',
      percent: 96,
      rowsDone: exportedCount,
      totalRows: exportedCount,
    });
  } else {
    self.postMessage({
      type: 'CUSTOMER_MAPPING_EXPORT_PROGRESS',
      phase: 'Finalizing Excel workbook…',
      percent: 96,
      rowsDone: exportedCount,
      totalRows: exportedCount,
    });
  }

  const blob = await writer.buildBlob();

  if (fileHandle) {
    const writable = await fileHandle.createWritable();
    await writable.write(blob);
    await writable.close();
    if (options?.emitAllExportKey) {
      self.postMessage({
        type: 'ALL_EXPORT_FILES_READY',
        key: options.emitAllExportKey,
        streamedToDisk: true,
        fileName: finalName,
        totalRows: exportedCount,
        splitSheets: sheetIdx,
      });
    } else {
      self.postMessage({
        type: 'CUSTOMER_MAPPING_EXPORT_READY',
        streamedToDisk: true,
        fileName: finalName,
        totalRows: exportedCount,
        splitSheets: sheetIdx,
      });
    }
    return;
  }

  if (options?.emitAllExportKey) {
    self.postMessage({
      type: 'ALL_EXPORT_FILES_READY',
      key: options.emitAllExportKey,
      blob,
      fileName: finalName,
      totalRows: exportedCount,
      splitSheets: sheetIdx,
    });
  } else {
    self.postMessage({
      type: 'CUSTOMER_MAPPING_EXPORT_READY',
      blob,
      fileName: finalName,
      totalRows: exportedCount,
      splitSheets: sheetIdx,
    });
  }
}

function buildNormalizedWrapupLookup(wrapupMap?: WrapupMapping): Map<string, string> {
  const map = new Map<string, string>();
  if (!wrapupMap) return map;
  for (const [k, v] of Object.entries(wrapupMap)) {
    if (typeof v !== 'string') continue;
    const nk = k.trim().toLowerCase().replace(/\s+/g, ' ');
    if (nk && !map.has(nk)) map.set(nk, v);
  }
  return map;
}

function applyWrapupMap(
  rawLabel: string,
  wrapupMap: WrapupMapping | undefined,
  normMap: Map<string, string>
): string {
  if (!rawLabel) return '';
  if (wrapupMap && Object.prototype.hasOwnProperty.call(wrapupMap, rawLabel)) {
    return wrapupMap[rawLabel];
  }
  const nk = rawLabel.trim().toLowerCase().replace(/\s+/g, ' ');
  const normHit = normMap.get(nk);
  if (normHit !== undefined) return normHit;
  return resolveConsolidatedDisposition(rawLabel, wrapupMap);
}

function formatNormalizedMsisdn(raw: string): string | null {
  const norm = normalizeJoinMsisdn(raw);
  if (norm.numKey !== null) return String(norm.numKey);
  if (norm.strKey !== null) return norm.strKey;
  return null;
}

async function emitAllExportCsvOrXlsx(params: {
  key: AllExportFileKey;
  format: ExportFormat;
  fileBaseName: string;
  headers: string[];
  colWidths: number[];
  sheetName: string;
  totalEstimate: number;
  writeRows: (callbacks: {
    writeCsvRow: (cells: (string | number)[]) => void;
    writeXlsxRow: (rowXmlFn: (r: number, textStyle: number, intStyle: number) => string) => void;
    emitProgress: (phase: string, rowsDone: number, percent: number) => void;
  }) => Promise<number>;
}) {
  const { key, format, fileBaseName, headers, colWidths, sheetName, totalEstimate, writeRows } =
    params;
  const finalName = `${fileBaseName}.${format}`;

  if (format === 'csv') {
    const parts: string[] = ['\uFEFF' + headers.map(escapeCsvCell).join(',') + '\r\n'];
    let batch = '';
    let batchCount = 0;

    const totalRows = await writeRows({
      writeCsvRow: (cells) => {
        batch += cells.map((c) => escapeCsvCell(typeof c === 'number' ? String(c) : c)).join(',') + '\r\n';
        batchCount++;
        if (batchCount >= 8192) {
          parts.push(batch);
          batch = '';
          batchCount = 0;
        }
      },
      writeXlsxRow: () => {},
      emitProgress: (phase, rowsDone, percent) => {
        self.postMessage({
          type: 'ALL_EXPORT_FILES_PROGRESS',
          key,
          phase,
          percent,
          rowsDone,
          totalRows: totalEstimate || rowsDone,
        });
      },
    });
    if (batch) parts.push(batch);

    self.postMessage({
      type: 'ALL_EXPORT_FILES_PROGRESS',
      key,
      phase: `Finalizing ${finalName}…`,
      percent: 98,
      rowsDone: totalRows,
      totalRows,
    });

    const blob = new Blob(parts, { type: 'text/csv;charset=utf-8;' });
    self.postMessage({
      type: 'ALL_EXPORT_FILES_READY',
      key,
      blob,
      fileName: finalName,
      totalRows,
      splitSheets: 1,
    });
    return;
  }

  const writer = new FastXlsxWriter();
  const textStyle = writer.registerStyle('@');
  const intStyle = writer.registerStyle('0');
  let sheetIdx = 1;
  writer.beginSheet(sheetName, headers, colWidths);

  const totalRows = await writeRows({
    writeCsvRow: () => {},
    writeXlsxRow: (rowXmlFn) => {
      const r = writer.getNextRowNum();
      writer.appendRawRow(rowXmlFn(r, textStyle, intStyle));
      if (writer.getActiveRowCount() >= CUSTOMER_MAPPING_EXCEL_MAX_ROWS) {
        void writer.finishSheet();
        sheetIdx++;
        writer.beginSheet(`${sheetName}_${sheetIdx}`, headers, colWidths);
      }
    },
    emitProgress: (phase, rowsDone, percent) => {
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PROGRESS',
        key,
        phase,
        percent,
        rowsDone,
        totalRows: totalEstimate || rowsDone,
      });
    },
  });

  self.postMessage({
    type: 'ALL_EXPORT_FILES_PROGRESS',
    key,
    phase: `Finalizing ${finalName}…`,
    percent: 96,
    rowsDone: totalRows,
    totalRows,
  });

  const blob = await writer.buildBlob();
  self.postMessage({
    type: 'ALL_EXPORT_FILES_READY',
    key,
    blob,
    fileName: finalName,
    totalRows,
    splitSheets: sheetIdx,
  });
}

async function iterateCombinedCallDetailsWrapupRows(params: {
  files: CombinerFileInput[];
  applyRules: boolean;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  key: AllExportFileKey;
  phasePrefix: string;
  requireMsisdn?: boolean;
  onRow: (normMsisdn: string, mappedWrapup: string) => void;
}): Promise<number> {
  const {
    files,
    applyRules,
    overrides,
    wrapupMap,
    key,
    phasePrefix,
    requireMsisdn = true,
    onRow,
  } = params;
  if (!files || files.length === 0) return 0;

  const { unifiedHeaders, unifiedKeyMap } = await buildUnifiedSchema(files);
  let unifiedWrapIdx = -1;
  let unifiedTalkIdx = -1;
  for (let i = 0; i < unifiedHeaders.length; i++) {
    const k = normKey(unifiedHeaders[i]);
    if (
      unifiedWrapIdx === -1 &&
      (k === 'wrapupdescription' || k === 'wrapupdesc' || k === 'wrapup' || k === 'disposition')
    ) {
      unifiedWrapIdx = i;
    } else if (unifiedTalkIdx === -1 && (k === 'talktimeinsec' || k === 'talktimesec' || k === 'talktime')) {
      unifiedTalkIdx = i;
    }
  }
  const unifiedMsisdnIdx = findMsisdnColIndex(unifiedHeaders);
  const normWrapMap = buildNormalizedWrapupLookup(wrapupMap);
  const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
  let completedBytes = 0;
  let rowsProcessed = 0;
  let lastEmit = performance.now();

  for (let f = 0; f < files.length; f++) {
    const { id: fileId, file } = files[f];
    const fileOverrides = extractFileOverrides(overrides, fileId);
    const hasFileOverrides = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);
    const isCsv = file.name.toLowerCase().endsWith('.csv');

    const handleRecord = (
      rowIndex: number,
      rawWrap: string,
      rawTalk: string | undefined,
      hasTalk: boolean,
      rawMsisdn: string
    ) => {
      const ov = hasFileOverrides ? fileOverrides![rowIndex] : undefined;
      const effMsisdn =
        ov && unifiedMsisdnIdx >= 0 && ov[unifiedMsisdnIdx] !== undefined
          ? ov[unifiedMsisdnIdx]
          : rawMsisdn;
      const normMsisdn = formatNormalizedMsisdn(effMsisdn);
      if (requireMsisdn && !normMsisdn) return;
      const effWrap =
        unifiedWrapIdx >= 0 && ov && ov[unifiedWrapIdx] !== undefined
          ? ov[unifiedWrapIdx]
          : rawWrap;
      const effTalk =
        hasTalk && ov && unifiedTalkIdx >= 0 && ov[unifiedTalkIdx] !== undefined
          ? ov[unifiedTalkIdx]
          : rawTalk;
      const resolved =
        unifiedWrapIdx >= 0
          ? resolveEffectiveWrapupValue(effWrap, effTalk, hasTalk, applyRules)
          : '';
      const mapped = resolved ? applyWrapupMap(resolved, wrapupMap, normWrapMap) : '';
      rowsProcessed++;
      onRow(normMsisdn ?? '', mapped);
    };

    if (isCsv) {
      const csvMeta = await getCombinerCsvMetaFast(fileId, file);
      const fileHeaders = csvMeta.headers;
      const delimiter = csvMeta.delimiter;
      const fileColToUnified = fileHeaders.map(
        (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
      );
      const fileWrapIdx = unifiedWrapIdx >= 0 ? fileColToUnified.indexOf(unifiedWrapIdx) : -1;
      const fileTalkIdx = unifiedTalkIdx >= 0 ? fileColToUnified.indexOf(unifiedTalkIdx) : -1;
      const fileMsisdnIdx = csvMeta.msisdnColIndex;
      if (fileMsisdnIdx < 0 && fileWrapIdx < 0) {
        completedBytes += file.size;
        continue;
      }

      const fileColCount = fileHeaders.length;
      const neededMask = new Uint8Array(fileColCount);
      let maxNeededCol = -1;
      for (const cIdx of [fileWrapIdx, fileTalkIdx, fileMsisdnIdx]) {
        if (cIdx >= 0 && cIdx < fileColCount) {
          neededMask[cIdx] = 1;
          if (cIdx > maxNeededCol) maxNeededCol = cIdx;
        }
      }

      const decoder = new TextDecoder('utf-8');
      let byteOffset = csvMeta.headerEndByte;
      let leftover = '';
      let rowIndex = 0;
      const CHUNK = 16 * 1024 * 1024;
      const srcScratch = new Array<string>(fileColCount);

      const handleRange = (text: string, lineStart: number, lineEnd: number) => {
        let trimmedEnd = lineEnd;
        if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
        if (trimmedEnd <= lineStart) return;
        splitCsvLineSelectedInto(
          text,
          lineStart,
          trimmedEnd,
          delimiter,
          fileColCount,
          neededMask,
          maxNeededCol,
          srcScratch
        );
        const curIdx = rowIndex++;
        handleRecord(
          curIdx,
          fileWrapIdx >= 0 ? (srcScratch[fileWrapIdx] ?? '') : '',
          fileTalkIdx >= 0 ? (srcScratch[fileTalkIdx] ?? '') : undefined,
          fileTalkIdx >= 0,
          fileMsisdnIdx >= 0 ? (srcScratch[fileMsisdnIdx] ?? '') : ''
        );
      };

      while (byteOffset < file.size) {
        const end = Math.min(file.size, byteOffset + CHUNK);
        const buf = await file.slice(byteOffset, end).arrayBuffer();
        const text = leftover + decoder.decode(buf, { stream: end < file.size });
        let pos = 0;
        while (pos < text.length) {
          const nl = text.indexOf('\n', pos);
          if (nl === -1) break;
          handleRange(text, pos, nl);
          pos = nl + 1;
        }
        if (end < file.size) {
          leftover = text.slice(pos);
        } else {
          leftover = '';
          if (pos < text.length) handleRange(text, pos, text.length);
        }
        byteOffset = end;
        const now = performance.now();
        if (now - lastEmit > 140) {
          self.postMessage({
            type: 'ALL_EXPORT_FILES_PROGRESS',
            key,
            phase: `${phasePrefix} (${f + 1}/${files.length}): ${file.name}`,
            percent: Math.min(92, Math.round((((completedBytes + byteOffset) / totalBytes) * 90) * 100) / 100),
            rowsDone: rowsProcessed,
          });
          lastEmit = now;
        }
      }
      if (leftover) handleRange(leftover, 0, leftover.length);
    } else {
      const ex = await ensureExcelLoadedForCombinerPreview(fileId, file);
      if (ex.colCount > 0 && ex.rawRowCount > 0) {
        const fileColToUnified = ex.headers.map(
          (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
        );
        const fileWrapIdx = unifiedWrapIdx >= 0 ? fileColToUnified.indexOf(unifiedWrapIdx) : -1;
        const fileTalkIdx = unifiedTalkIdx >= 0 ? fileColToUnified.indexOf(unifiedTalkIdx) : -1;
        const fileMsisdnIdx = ex.msisdnColIndex;
        for (let r = 0; r < ex.rawRowCount; r++) {
          const srcRow = ex.dense[ex.startRow + r];
          if (!srcRow) continue;
          const rawWrap = fileWrapIdx >= 0 ? cellToRawString(srcRow[ex.startCol + fileWrapIdx]) : '';
          const rawTalk = fileTalkIdx >= 0 ? cellToRawString(srcRow[ex.startCol + fileTalkIdx]) : undefined;
          const rawMsisdn = fileMsisdnIdx >= 0 ? cellToRawString(srcRow[ex.startCol + fileMsisdnIdx]) : '';
          handleRecord(r, rawWrap, rawTalk, fileTalkIdx >= 0, rawMsisdn);
        }
      }
    }

    completedBytes += file.size;
    self.postMessage({
      type: 'ALL_EXPORT_FILES_PROGRESS',
      key,
      phase: `${phasePrefix} (${f + 1}/${files.length}): ${file.name}`,
      percent: Math.min(92, Math.round(((completedBytes / totalBytes) * 90) * 100) / 100),
      rowsDone: rowsProcessed,
    });
  }

  return rowsProcessed;
}

function computeAllDndRows(store: CustomerMappingStore): Array<{ msisdn: string; status: string }> {
  const kamRef = referenceLookups.kamTagged;
  const metabaseDndRef = referenceLookups.metabaseDnd;
  const manualExcludeRef = referenceLookups.manualExclude;
  const bestByMsisdn = new Map<string, { msisdn: string; rank: number; status: string }>();

  for (let i = 0; i < store.count; i++) {
    const rawMsisdn = getStoreMsisdnStr(store, i);
    const keys = getLookupKeysForStoreRow(store, i);
    const canonicalInt = normalizeValidMsisdn(keys.num ?? rawMsisdn);
    if (canonicalInt === null) continue;
    const canonical = String(canonicalInt);

    let rank = 0;
    let status = '';
    if (kamRef && hasMsisdnInRef(kamRef, keys)) {
      rank = 1;
      status = 'KAM Tagged';
    } else if (metabaseDndRef && hasMsisdnInRef(metabaseDndRef, keys)) {
      rank = 2;
      status = 'Metabase DND';
    } else if (manualExcludeRef && hasMsisdnInRef(manualExcludeRef, keys)) {
      rank = 3;
      status = 'Manual Exclude';
    } else if (store.neverCallAgain[i] > 0) {
      rank = 4;
      status = 'Never Call Again';
    } else if (store.outOfArea[i] > 0) {
      rank = 5;
      status = 'Out of Area';
    }

    if (rank === 0) continue;
    const existing = bestByMsisdn.get(canonical);
    if (!existing || rank < existing.rank) {
      bestByMsisdn.set(canonical, { msisdn: canonical, rank, status });
    }
  }

  const rows = Array.from(bestByMsisdn.values());
  rows.sort((a, b) => a.rank - b.rank || compareMsisdnStrings(a.msisdn, b.msisdn));
  return rows;
}

let combinerColUniqueValuesCache: {
  sig: string;
  valuesByCol: Map<number, { values: Array<{ value: string; count: number }>; totalUnique: number; truncated: boolean }>;
} | null = null;

async function getCombinerColumnUniqueValues(params: {
  requestId: number;
  colIdx: number;
  files: CombinerFileInput[];
  applyRules: boolean;
  globalStrategy: ErrorHandlingStrategy;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  autoFix?: CombinedAutoFixOptions;
}) {
  const { requestId, colIdx, files, applyRules, globalStrategy, overrides, wrapupMap, autoFix } = params;
  const plan = combinedPreviewPlanCache;
  if (!plan || !files || files.length === 0 || colIdx < 0 || colIdx >= plan.outHeaders.length) {
    self.postMessage({
      type: 'COMBINER_COL_UNIQUE_VALUES_READY',
      requestId,
      colIdx,
      values: [],
      totalUnique: 0,
      truncated: false,
    });
    return;
  }

  const ovCount = overrides ? Object.keys(overrides).length : 0;
  const wrapSig = wrapupMap
    ? Object.entries(wrapupMap)
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([k, v]) => `${k}=>${v}`)
        .join(';')
    : '';
  const autoFixSig = autoFix
    ? `${autoFix.fixDateFromUniversal ? 1 : 0}${autoFix.fixHourFromUniversal ? 1 : 0}:${autoFix.fixTypeErrors}`
    : '';
  const refLookupSig = getReferenceLookupSig();
  const sig = `${plan.sig}::${applyRules ? 1 : 0}::${globalStrategy}::${ovCount}::${wrapSig}::${autoFixSig}::${refLookupSig}`;

  if (!combinerColUniqueValuesCache || combinerColUniqueValuesCache.sig !== sig) {
    combinerColUniqueValuesCache = { sig, valuesByCol: new Map() };
  }

  const cached = combinerColUniqueValuesCache.valuesByCol.get(colIdx);
  if (cached) {
    self.postMessage({
      type: 'COMBINER_COL_UNIQUE_VALUES_READY',
      requestId,
      colIdx,
      ...cached,
    });
    return;
  }

  const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);
  const metas: CachedCombinerFileIndex[] = [];
  for (let f = 0; f < files.length; f++) {
    metas.push(await ensureCombinerFileIndexed(files[f].id, files[f].file));
  }
  const totalColCount = plan.unifiedHeaders.length;
  const mappingCols = findCombinerMappingCols(plan.outHeaders);
  const fileColToUnifieds = metas.map((m) =>
    m.headers.map((h) => plan.unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1)
  );
  const perFileOffsets = new Map<number, Map<number, number>>();
  for (let g = 0; g < plan.totalUniqueRows; g++) {
    const fIdx = plan.fileIdxs[g];
    let map = perFileOffsets.get(fIdx);
    if (!map) {
      map = new Map<number, number>();
      perFileOffsets.set(fIdx, map);
    }
    const isCsvFile = metas[fIdx].ext === 'csv';
    map.set(isCsvFile ? plan.offsets[g] : plan.rowIndices[g], g);
  }

  const counts = new Map<string, number>();
  const MAX_TRACKED_KEYS = 100_000;
  let overflowed = false;
  const decoder = new TextDecoder('utf-8');
  const outDisplay = new Array<string>(totalColCount);
  const aligned = new Array<string>(totalColCount);

  const recordVal = (val: string) => {
    const trimmed = val.trim();
    const key = trimmed === '' ? '(Blank)' : trimmed;
    const prev = counts.get(key);
    if (prev !== undefined) {
      counts.set(key, prev + 1);
    } else if (counts.size < MAX_TRACKED_KEYS) {
      counts.set(key, 1);
    } else {
      overflowed = true;
    }
  };

  for (let f = 0; f < files.length; f++) {
    const surviveMap = perFileOffsets.get(f);
    if (!surviveMap || surviveMap.size === 0) continue;
    const meta = metas[f];
    const fileColToUnified = fileColToUnifieds[f];
    const fileCols = plan.perFileCols[f];
    const fileTimeCtx = plan.perFileTimeCtx[f];

    if (meta.ext !== 'csv') {
      const ex = await ensureExcelLoadedForCombinerPreview(meta.id, files[f].file);
      for (const [physIdx] of surviveMap.entries()) {
        const sRow = ex.dense[ex.startRow + physIdx];
        if (!sRow) continue;
        for (let k = 0; k < totalColCount; k++) aligned[k] = '';
        for (let c = 0; c < ex.colCount; c++) {
          const t = fileColToUnified[c];
          if (t >= 0) aligned[t] = cellToRawString(sRow[ex.startCol + c]);
        }
        const ov = hasOverrides ? overrides![`${meta.id}:${physIdx}`] : undefined;
        const raw = ov ? applyRowOverride(aligned, ov) : aligned;
        applyCustomerMappingToRowArrays(raw, mappingCols);
        if (applyRules) {
          evaluateRowToDisplayArray(raw, fileCols, globalStrategy, fileTimeCtx, outDisplay, wrapupMap, autoFix, ov);
          recordVal(outDisplay[colIdx] ?? '');
        } else {
          recordVal(raw[colIdx] ?? '');
        }
      }
    } else {
      const fileColCount = meta.headers.length;
      const srcScratch = new Array<string>(fileColCount);
      let byteOffset = meta.headerEndByte;
      let physRowIdx = 0;
      const CHUNK = 16 * 1024 * 1024;
      while (byteOffset < files[f].file.size) {
        const end = Math.min(files[f].file.size, byteOffset + CHUNK);
        const buf = await files[f].file.slice(byteOffset, end).arrayBuffer();
        const bytes = new Uint8Array(buf);
        let scanEnd = bytes.length;
        if (end < files[f].file.size) {
          const lastNl = bytes.lastIndexOf(10);
          if (lastNl !== -1) scanEnd = lastNl + 1;
        }
        let pos = 0;
        while (pos < scanEnd) {
          const nlPos = bytes.indexOf(10, pos);
          const lineEnd = nlPos !== -1 && nlPos < scanEnd ? nlPos : scanEnd;
          let trimEnd = lineEnd;
          if (trimEnd > pos && bytes[trimEnd - 1] === 13) trimEnd--;
          let hasContent = false;
          for (let i = pos; i < trimEnd; i++) {
            const b = bytes[i];
            if (b !== 32 && b !== 9) {
              hasContent = true;
              break;
            }
          }
          if (hasContent) {
            const curPhys = physRowIdx++;
            const gMatch = surviveMap.get(byteOffset + pos);
            if (gMatch !== undefined) {
              const lineText = decoder.decode(bytes.subarray(pos, trimEnd));
              splitCsvLineRangeInto(lineText, 0, lineText.length, meta.delimiter, fileColCount, srcScratch);
              for (let k = 0; k < totalColCount; k++) aligned[k] = '';
              for (let c = 0; c < fileColToUnified.length; c++) {
                const t = fileColToUnified[c];
                if (t >= 0) aligned[t] = srcScratch[c] ?? '';
              }
              const ovKeyIdx = plan.rowIndices[gMatch] ?? curPhys;
              const ov = hasOverrides ? overrides![`${meta.id}:${ovKeyIdx}`] : undefined;
              const raw = ov ? applyRowOverride(aligned, ov) : aligned;
              applyCustomerMappingToRowArrays(raw, mappingCols);
              if (applyRules) {
                evaluateRowToDisplayArray(raw, fileCols, globalStrategy, fileTimeCtx, outDisplay, wrapupMap, autoFix, ov);
                recordVal(outDisplay[colIdx] ?? '');
              } else {
                recordVal(raw[colIdx] ?? '');
              }
            }
          }
          pos = nlPos !== -1 && nlPos < scanEnd ? nlPos + 1 : scanEnd;
        }
        byteOffset += scanEnd;
      }
    }
  }

  const values = Array.from(counts.entries())
    .map(([value, count]) => ({ value, count }))
    .sort((a, b) => a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' }));
  const payload = { values, totalUnique: values.length, truncated: overflowed };
  combinerColUniqueValuesCache.valuesByCol.set(colIdx, payload);

  self.postMessage({
    type: 'COMBINER_COL_UNIQUE_VALUES_READY',
    requestId,
    colIdx,
    ...payload,
  });
}

let wrapupDispositionCache: {
  sig: string;
  rows: Array<[string, number]>;
} | null = null;

let outOfAreaNeverCallCache: {
  sig: string;
  outOfAreaRows: Array<[string, string]>;
  neverCallRows: Array<[string, string]>;
} | null = null;

function buildWrapupDispositionSig(
  files: CombinerFileInput[] | undefined,
  applyRules: boolean,
  overrides: RowOverrideMap | undefined,
  wrapupMap: WrapupMapping | undefined
): string {
  const fileSig = (files ?? []).map((f) => `${f.id}:${f.file.size}:${f.file.lastModified}`).join('|');
  const ovCount = overrides ? Object.keys(overrides).length : 0;
  const wrapSig = wrapupMap
    ? Object.entries(wrapupMap)
        .sort(([a], [b]) => a.localeCompare(b))
        .map(([k, v]) => `${k}=>${v}`)
        .join(';')
    : '';
  const planSig = combinedPreviewPlanCache ? String(combinedPreviewPlanCache.totalUniqueRows) : 'noplan';
  const cmSig = customerMappingCache ? String(customerMappingCache.count) : 'nocm';
  return `${fileSig}::${applyRules ? 1 : 0}::${ovCount}::${wrapSig}::${planSig}::${cmSig}`;
}

function normalizeDispositionLabel(raw: string): string {
  return raw.replace(/\s+/g, ' ').trim();
}

async function computeWrapupDispositionCounts(params: {
  files: CombinerFileInput[];
  applyRules: boolean;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  key: AllExportFileKey;
  phasePrefix: string;
}): Promise<Array<[string, number]>> {
  const { files, applyRules, overrides, wrapupMap, key, phasePrefix } = params;
  const sig = buildWrapupDispositionSig(files, applyRules, overrides, wrapupMap);
  if (wrapupDispositionCache && wrapupDispositionCache.sig === sig && outOfAreaNeverCallCache && outOfAreaNeverCallCache.sig === sig) {
    return wrapupDispositionCache.rows;
  }

  const counts = new Map<string, number>();
  const outOfAreaByMsisdn = new Map<string, string>();
  const neverCallByMsisdn = new Map<string, string>();

  const recordSpecialWrapup = (normMsisdn: string, mappedWrapup: string) => {
    if (!normMsisdn || !mappedWrapup) return;
    const normLabel = normalizeWrapupActionKey(mappedWrapup);
    if (normLabel === 'out of area' && !outOfAreaByMsisdn.has(normMsisdn)) {
      outOfAreaByMsisdn.set(normMsisdn, mappedWrapup.trim() || 'Out of Area');
    } else if (normLabel === 'never call again' && !neverCallByMsisdn.has(normMsisdn)) {
      neverCallByMsisdn.set(normMsisdn, mappedWrapup.trim() || 'Never Call Again');
    }
  };

  // If Combined Preview plan cache exists, scan surviving deduplicated rows strictly from Wrap-Up Description
  if (combinedPreviewPlanCache && files.length > 0) {
    const plan = combinedPreviewPlanCache;
    let unifiedWrapIdx = -1;
    let unifiedTalkIdx = -1;
    let unifiedMsisdnIdx = -1;
    for (let i = 0; i < plan.unifiedHeaders.length; i++) {
      const k = normKey(plan.unifiedHeaders[i]);
      if (
        unifiedWrapIdx === -1 &&
        (k === 'wrapupdescription' || k === 'wrapupdesc' || k === 'wrapup' || k === 'disposition')
      ) {
        unifiedWrapIdx = i;
      } else if (unifiedTalkIdx === -1 && (k === 'talktimeinsec' || k === 'talktimesec' || k === 'talktime')) {
        unifiedTalkIdx = i;
      } else if (unifiedMsisdnIdx === -1 && (k === 'msisdn' || k === 'phonenumber' || k === 'phone' || k === 'mobilenumber' || k === 'mobile')) {
        unifiedMsisdnIdx = i;
      }
    }

    if (unifiedWrapIdx >= 0) {
      const normWrapMap = buildNormalizedWrapupLookup(wrapupMap);
      const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);
      const metas: CachedCombinerFileIndex[] = [];
      for (let f = 0; f < files.length; f++) {
        metas.push(await ensureCombinerFileIndexed(files[f].id, files[f].file));
      }
      const perFileOffsets = new Map<number, Map<number, number>>();
      for (let g = 0; g < plan.totalUniqueRows; g++) {
        const fIdx = plan.fileIdxs[g];
        let map = perFileOffsets.get(fIdx);
        if (!map) {
          map = new Map<number, number>();
          perFileOffsets.set(fIdx, map);
        }
        map.set(plan.offsets[g], g);
      }

      const decoder = new TextDecoder('utf-8');
      const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
      let completedBytes = 0;
      let rowsProcessed = 0;
      let lastEmit = performance.now();

      for (let f = 0; f < files.length; f++) {
        const surviveMap = perFileOffsets.get(f);
        if (!surviveMap || surviveMap.size === 0) {
          completedBytes += files[f].file.size;
          continue;
        }
        const meta = metas[f];
        const fileColToUnified = meta.headers.map(
          (h) => plan.unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
        );
        const fileWrapIdx = fileColToUnified.indexOf(unifiedWrapIdx);
        const fileTalkIdx = unifiedTalkIdx >= 0 ? fileColToUnified.indexOf(unifiedTalkIdx) : -1;
        const fileMsisdnIdx =
          unifiedMsisdnIdx >= 0 ? fileColToUnified.indexOf(unifiedMsisdnIdx) : meta.msisdnColIndex;
        if (fileWrapIdx < 0) {
          completedBytes += files[f].file.size;
          continue;
        }

        const recordWrapup = (
          rowIdx: number,
          rawWrap: string,
          rawTalk: string | undefined,
          rawMsisdn: string
        ) => {
          const ov = hasOverrides ? overrides![`${meta.id}:${rowIdx}`] : undefined;
          const effWrap =
            ov && ov[unifiedWrapIdx] !== undefined ? ov[unifiedWrapIdx] : rawWrap;
          const effTalk =
            fileTalkIdx >= 0 && ov && unifiedTalkIdx >= 0 && ov[unifiedTalkIdx] !== undefined
              ? ov[unifiedTalkIdx]
              : rawTalk;
          const effMsisdn =
            ov && unifiedMsisdnIdx >= 0 && ov[unifiedMsisdnIdx] !== undefined
              ? ov[unifiedMsisdnIdx]
              : rawMsisdn;
          const resolved = resolveEffectiveWrapupValue(effWrap, effTalk, fileTalkIdx >= 0, applyRules);
          const mapped = resolved ? applyWrapupMap(resolved, wrapupMap, normWrapMap) : '';
          const label = normalizeDispositionLabel(mapped);
          if (label) {
            counts.set(label, (counts.get(label) ?? 0) + 1);
            if (fileMsisdnIdx >= 0) {
              const normMsisdn = formatNormalizedMsisdn(effMsisdn);
              if (normMsisdn) recordSpecialWrapup(normMsisdn, label);
            }
          }
          rowsProcessed++;
        };

        if (meta.ext !== 'csv') {
          const ex = await ensureExcelLoadedForCombinerPreview(meta.id, files[f].file);
          for (const [physIdx] of surviveMap.entries()) {
            const sRow = ex.dense[ex.startRow + physIdx];
            if (!sRow) continue;
            const rawWrap = cellToRawString(sRow[ex.startCol + fileWrapIdx]);
            const rawTalk = fileTalkIdx >= 0 ? cellToRawString(sRow[ex.startCol + fileTalkIdx]) : undefined;
            const rawMsisdn = fileMsisdnIdx >= 0 ? cellToRawString(sRow[ex.startCol + fileMsisdnIdx]) : '';
            recordWrapup(physIdx, rawWrap, rawTalk, rawMsisdn);
          }
        } else {
          const fileColCount = meta.headers.length;
          const neededMask = new Uint8Array(fileColCount);
          let maxNeededCol = -1;
          for (const cIdx of [fileWrapIdx, fileTalkIdx, fileMsisdnIdx]) {
            if (cIdx >= 0 && cIdx < fileColCount) {
              neededMask[cIdx] = 1;
              if (cIdx > maxNeededCol) maxNeededCol = cIdx;
            }
          }
          const srcScratch = new Array<string>(fileColCount);
          let byteOffset = meta.headerEndByte;
          let physRowIdx = 0;
          const CHUNK = 16 * 1024 * 1024;
          while (byteOffset < files[f].file.size) {
            const end = Math.min(files[f].file.size, byteOffset + CHUNK);
            const buf = await files[f].file.slice(byteOffset, end).arrayBuffer();
            const bytes = new Uint8Array(buf);
            let scanEnd = bytes.length;
            if (end < files[f].file.size) {
              const lastNl = bytes.lastIndexOf(10);
              if (lastNl !== -1) scanEnd = lastNl + 1;
            }
            let pos = 0;
            while (pos < scanEnd) {
              const nlPos = bytes.indexOf(10, pos);
              const lineEnd = nlPos !== -1 && nlPos < scanEnd ? nlPos : scanEnd;
              let trimEnd = lineEnd;
              if (trimEnd > pos && bytes[trimEnd - 1] === 13) trimEnd--;
              let hasContent = false;
              for (let i = pos; i < trimEnd; i++) {
                const b = bytes[i];
                if (b !== 32 && b !== 9) {
                  hasContent = true;
                  break;
                }
              }
              if (hasContent) {
                const curPhys = physRowIdx++;
                if (surviveMap.has(byteOffset + pos)) {
                  const lineText = decoder.decode(bytes.subarray(pos, trimEnd));
                  splitCsvLineSelectedInto(
                    lineText,
                    0,
                    lineText.length,
                    meta.delimiter,
                    fileColCount,
                    neededMask,
                    maxNeededCol,
                    srcScratch
                  );
                  recordWrapup(
                    curPhys,
                    srcScratch[fileWrapIdx] ?? '',
                    fileTalkIdx >= 0 ? (srcScratch[fileTalkIdx] ?? '') : undefined,
                    fileMsisdnIdx >= 0 ? (srcScratch[fileMsisdnIdx] ?? '') : ''
                  );
                }
              }
              pos = nlPos !== -1 && nlPos < scanEnd ? nlPos + 1 : scanEnd;
            }
            byteOffset += scanEnd;
            const now = performance.now();
            if (now - lastEmit > 140) {
              self.postMessage({
                type: 'ALL_EXPORT_FILES_PROGRESS',
                key,
                phase: `${phasePrefix} (${f + 1}/${files.length}): ${meta.fileName}`,
                percent: Math.min(92, Math.round((((completedBytes + byteOffset) / totalBytes) * 90) * 100) / 100),
                rowsDone: rowsProcessed,
              });
              lastEmit = now;
            }
          }
        }
        completedBytes += files[f].file.size;
      }
    }
  } else {
    await iterateCombinedCallDetailsWrapupRows({
      files,
      applyRules,
      overrides,
      wrapupMap,
      key,
      phasePrefix,
      requireMsisdn: false,
      onRow: (normMsisdn, mappedWrapup) => {
        const label = normalizeDispositionLabel(mappedWrapup);
        if (label) {
          counts.set(label, (counts.get(label) ?? 0) + 1);
          recordSpecialWrapup(normMsisdn, label);
        }
      },
    });
  }

  if (customerMappingCache) {
    const store = customerMappingCache;
    for (let i = 0; i < store.count; i++) {
      const canonical = formatNormalizedMsisdn(getStoreMsisdnStr(store, i));
      if (!canonical) continue;
      if (store.outOfArea[i] > 0 && !outOfAreaByMsisdn.has(canonical)) {
        outOfAreaByMsisdn.set(canonical, 'Out of Area');
      }
      if (store.neverCallAgain[i] > 0 && !neverCallByMsisdn.has(canonical)) {
        neverCallByMsisdn.set(canonical, 'Never Call Again');
      }
    }
  }

  const outOfAreaRows = Array.from(outOfAreaByMsisdn.entries()).sort((a, b) =>
    compareMsisdnStrings(a[0], b[0])
  );
  const neverCallRows = Array.from(neverCallByMsisdn.entries()).sort((a, b) =>
    compareMsisdnStrings(a[0], b[0])
  );
  outOfAreaNeverCallCache = { sig, outOfAreaRows, neverCallRows };
  const outOfAreaNeverCallCount = Math.max(outOfAreaRows.length, neverCallRows.length);

  const sorted = Array.from(counts.entries()).sort(
    (a, b) => b[1] - a[1] || a[0].localeCompare(b[0])
  );
  wrapupDispositionCache = { sig, rows: sorted };

  if (allOutputPrecomputedCache) {
    allOutputPrecomputedCache.dispositionWise = sorted;
    allOutputPrecomputedCache.uniqueDisposition = sorted.map(([label]) => label);
    self.postMessage({
      type: 'ALL_OUTPUT_COUNTS_READY',
      counts: {
        allDnd: allOutputPrecomputedCache.allDnd.length,
        dispositionWise: sorted.length,
        uniqueDisposition: sorted.length,
        outOfAreaNeverCallAgain: outOfAreaNeverCallCount,
        allOutputData: allOutputPrecomputedCache.allDnd.length + sorted.length + sorted.length,
      },
    });
  } else {
    self.postMessage({
      type: 'ALL_OUTPUT_COUNTS_READY',
      counts: {
        dispositionWise: sorted.length,
        uniqueDisposition: sorted.length,
        outOfAreaNeverCallAgain: outOfAreaNeverCallCount,
      },
    });
  }

  return sorted;
}

function computeDispositionWiseRows(_store: CustomerMappingStore): Array<[string, number]> {
  return wrapupDispositionCache ? wrapupDispositionCache.rows : [];
}

function computeUniqueDispositionRows(store: CustomerMappingStore): string[] {
  return computeDispositionWiseRows(store).map(([label]) => label);
}

interface AllOutputPrecomputedCache {
  allDnd: Array<{ msisdn: string; status: string }>;
  dispositionWise: Array<[string, number]>;
  uniqueDisposition: string[];
}

let allOutputPrecomputedCache: AllOutputPrecomputedCache | null = null;

function buildAllOutputPrecomputedCache(store: CustomerMappingStore): AllOutputPrecomputedCache {
  const allDnd = computeAllDndRows(store);
  const dispositionWise = computeDispositionWiseRows(store);
  const uniqueDisposition = dispositionWise.map(([label]) => label);
  const result = { allDnd, dispositionWise, uniqueDisposition };
  self.postMessage({
    type: 'ALL_OUTPUT_COUNTS_READY',
    counts: {
      allDnd: allDnd.length,
      dispositionWise: dispositionWise.length,
      uniqueDisposition: uniqueDisposition.length,
      allOutputData: allDnd.length + dispositionWise.length + uniqueDisposition.length,
    },
  });
  return result;
}

function getAllOutputCachedData(store: CustomerMappingStore): AllOutputPrecomputedCache {
  if (!allOutputPrecomputedCache) {
    allOutputPrecomputedCache = buildAllOutputPrecomputedCache(store);
  }
  return allOutputPrecomputedCache;
}

const DND_PIVOT_HEADERS = [
  'Cam Tagged',
  'MetaBiz DND',
  'Manual Exclude',
  'Never Call Again',
  'Out of Area',
] as const;

function buildDndPivotColumns(allDndRows: Array<{ msisdn: string; status: string }>): {
  headers: string[];
  columns: [string[], string[], string[], string[], string[]];
  maxLen: number;
} {
  const camTagged: string[] = [];
  const metaBiz: string[] = [];
  const manualExclude: string[] = [];
  const neverCall: string[] = [];
  const outOfArea: string[] = [];

  for (let i = 0; i < allDndRows.length; i++) {
    const item = allDndRows[i];
    const st = item.status.toLowerCase();
    if (st.includes('kam') || st.includes('cam tag')) {
      camTagged.push(item.msisdn);
    } else if (st.includes('meta')) {
      metaBiz.push(item.msisdn);
    } else if (st.includes('manual')) {
      manualExclude.push(item.msisdn);
    } else if (st.includes('never')) {
      neverCall.push(item.msisdn);
    } else if (st.includes('out')) {
      outOfArea.push(item.msisdn);
    }
  }

  const maxLen = Math.max(
    camTagged.length,
    metaBiz.length,
    manualExclude.length,
    neverCall.length,
    outOfArea.length
  );

  return {
    headers: [...DND_PIVOT_HEADERS],
    columns: [camTagged, metaBiz, manualExclude, neverCall, outOfArea],
    maxLen,
  };
}

function parseDndMsisdnInt(raw: string): number | null {
  return normalizeValidMsisdn(raw);
}

function formatDndMsisdnXlsxCell(
  col: number,
  r: number,
  raw: string,
  intStyle: number
): string {
  const n = parseDndMsisdnInt(raw);
  return n !== null ? FastXlsxWriter.cellNumber(col, r, n, intStyle) : '';
}

async function buildAllOutputDataWorkbook(): Promise<Blob> {
  const store = customerMappingCache;
  if (!store) throw new Error('Customer Mapping Data is not built yet.');
  const cached = getAllOutputCachedData(store);
  const writer = new FastXlsxWriter();
  const textStyle = writer.registerStyle('@');
  const intStyle = writer.registerStyle('0');

  // Sheet 1: all_dnd
  const allDndRows = cached.allDnd;
  writer.beginSheet('all_dnd', ['MSISDN', 'Final DND Status'], [18, 24]);
  for (let i = 0; i < allDndRows.length; i++) {
    const item = allDndRows[i];
    const r = writer.getNextRowNum();
    writer.appendRawRow(
      formatDndMsisdnXlsxCell(0, r, item.msisdn, intStyle) +
      FastXlsxWriter.cellString(1, r, item.status, textStyle)
    );
  }
  await writer.finishSheet();

  // Sheet 2: disposition_wise
  const dispWiseRows = cached.dispositionWise;
  writer.beginSheet('disposition_wise', ['Disposition', 'Count'], [40, 16]);
  for (let i = 0; i < dispWiseRows.length; i++) {
    const [label, count] = dispWiseRows[i];
    const r = writer.getNextRowNum();
    writer.appendRawRow(
      FastXlsxWriter.cellString(0, r, label, textStyle) +
      FastXlsxWriter.cellNumber(1, r, count, intStyle)
    );
  }
  await writer.finishSheet();

  // Sheet 3: unique_disposition
  const uniqueDispRows = cached.uniqueDisposition;
  writer.beginSheet('unique_disposition', ['Disposition'], [42]);
  for (let i = 0; i < uniqueDispRows.length; i++) {
    const label = uniqueDispRows[i];
    const r = writer.getNextRowNum();
    writer.appendRawRow(FastXlsxWriter.cellString(0, r, label, textStyle));
  }
  await writer.finishSheet();

  // Sheet 4: dnd (5 columns A-E pivoted from all_dnd)
  const dndPivot = buildDndPivotColumns(allDndRows);
  writer.beginSheet('dnd', dndPivot.headers, [20, 20, 20, 20, 20]);
  const [c0, c1, c2, c3, c4] = dndPivot.columns;
  for (let i = 0; i < dndPivot.maxLen; i++) {
    const r = writer.getNextRowNum();
    let rowXml = '';
    if (c0[i]) rowXml += formatDndMsisdnXlsxCell(0, r, c0[i], intStyle);
    if (c1[i]) rowXml += formatDndMsisdnXlsxCell(1, r, c1[i], intStyle);
    if (c2[i]) rowXml += formatDndMsisdnXlsxCell(2, r, c2[i], intStyle);
    if (c3[i]) rowXml += formatDndMsisdnXlsxCell(3, r, c3[i], intStyle);
    if (c4[i]) rowXml += formatDndMsisdnXlsxCell(4, r, c4[i], intStyle);
    writer.appendRawRow(rowXml);
  }
  await writer.finishSheet();

  return await writer.buildBlob();
}

async function buildDndWorkbook(): Promise<Blob> {
  const store = customerMappingCache;
  if (!store) throw new Error('Customer Mapping Data is not built yet.');
  const cached = getAllOutputCachedData(store);
  const dndPivot = buildDndPivotColumns(cached.allDnd);
  const writer = new FastXlsxWriter();
  const intStyle = writer.registerStyle('0');

  writer.beginSheet('dnd', dndPivot.headers, [20, 20, 20, 20, 20]);
  const [c0, c1, c2, c3, c4] = dndPivot.columns;
  for (let i = 0; i < dndPivot.maxLen; i++) {
    const r = writer.getNextRowNum();
    let rowXml = '';
    if (c0[i]) rowXml += formatDndMsisdnXlsxCell(0, r, c0[i], intStyle);
    if (c1[i]) rowXml += formatDndMsisdnXlsxCell(1, r, c1[i], intStyle);
    if (c2[i]) rowXml += formatDndMsisdnXlsxCell(2, r, c2[i], intStyle);
    if (c3[i]) rowXml += formatDndMsisdnXlsxCell(3, r, c3[i], intStyle);
    if (c4[i]) rowXml += formatDndMsisdnXlsxCell(4, r, c4[i], intStyle);
    writer.appendRawRow(rowXml);
  }
  await writer.finishSheet();

  return await writer.buildBlob();
}

function buildCustomerMappingPreviewRow(
  store: CustomerMappingStore,
  idx: number,
  hasRecentCols: boolean
): string[] {
  const strTable = store.joinedStrTable;
  const msisdn = normalizeValidMsisdnString(getStoreMsisdnStr(store, idx));
  const dialed = store.dialed[idx];
  const ans = store.ans[idx];
  const notRequiredNow = store.notRequiredNow[idx];
  const disconnectedCall = store.disconnectedCall[idx];
  const ansRatio = dialed > 0 && ans > 0 ? String(Number((ans / dialed).toFixed(6))) : '';
  const notReqRatio = ans > 0 && notRequiredNow > 0 ? String(Number((notRequiredNow / ans).toFixed(6))) : '';
  const discRatio = ans > 0 && disconnectedCall > 0 ? String(Number((disconnectedCall / ans).toFixed(6))) : '';
  const ocVal = store.orderCountArr[idx];
  const tsVal = store.tsOrderArr[idx];
  const leadConvRatio = computeLeadConversionRatio(ans, tsVal);
  const talkMs = store.lastTalkingDateMsArr[idx];
  const talkDate =
    Number.isFinite(talkMs) && talkMs > 0 ? (store.lastTalkingDateArr[idx] ?? '') : '';
  const lifetimeTotalTalkSec = dialed > 0 ? (store.totalTalkSec[idx] ?? 0) : 0;
  const lifetimeAvgTalkSec = ans > 0 ? lifetimeTotalTalkSec / ans : 0;

  const row: string[] = [
    msisdn,
    String(dialed),
    String(ans),
    String(store.s30[idx]),
    String(store.s30Plus[idx]),
    String(store.s45Plus[idx]),
    String(store.s80Plus[idx]),
    String(store.midnight[idx]),
    String(store.earlyMorning[idx]),
    String(store.morning[idx]),
    String(store.noon[idx]),
    String(store.afternoon[idx]),
    String(store.evening[idx]),
    String(store.night[idx]),
    computeTimePeriodSummary(store, idx),
    ansRatio,
    formatTalkTimeSeconds(lifetimeTotalTalkSec),
    formatTalkTimeSeconds(lifetimeAvgTalkSec),
    String(store.foundMonthCountArr[idx]),
    strTable[store.categoryIdArr[idx]] ?? 'No Answer',
    talkDate,
    computeFinalCallStatus(store, idx),
    Number.isNaN(ocVal) ? '' : String(ocVal),
    Number.isNaN(tsVal) ? '' : String(tsVal),
    leadConvRatio === null ? '' : String(leadConvRatio),
    strTable[store.statusDetailsIdArr[idx]] ?? '',
    notRequiredNow > 0 ? String(notRequiredNow) : '',
    disconnectedCall > 0 ? String(disconnectedCall) : '',
    notReqRatio,
    discRatio,
    strTable[store.dndIdArr[idx]] ?? 'Non DND',
    strTable[store.leadMappingIdArr[idx]] ?? 'Internal Lead',
  ];

  if (hasRecentCols) {
    const rDial = store.recentDial[idx] ?? 0;
    const rAns = store.recentAns[idx] ?? 0;
    const rIsNoDial = rDial === 0;
    if (rIsNoDial) {
      row.push('', '', '', 'No Dial', 'No Dial', '', '', '');
    } else {
      const rAnsRatio = rAns > 0 ? String(Number((rAns / rDial).toFixed(6))) : '';
      const rTimePeriod = computeRecentTimePeriod(store, idx);
      const rCategory = getCachedRecentCategory(
        store,
        idx,
        Number.isNaN(store.lifetimeServedArr[idx]) ? null : store.lifetimeServedArr[idx],
        strTable[store.statusDetailsIdArr[idx]] ?? ''
      );
      const rFinalCallStatus = computeRecentFinalCallStatus(store, idx);
      const rTotalTalkSec = store.recentTotalTalkSec[idx] ?? 0;
      const rAvgTalkSec = rAns > 0 ? rTotalTalkSec / rAns : 0;
      row.push(
        String(rDial),
        String(rAns),
        rAnsRatio,
        rTimePeriod,
        rCategory,
        rFinalCallStatus,
        formatTalkTimeSeconds(rTotalTalkSec),
        formatTalkTimeSeconds(rAvgTalkSec)
      );
    }
  }

  return row;
}

async function exportAllFilesItem(params: {
  key: AllExportFileKey;
  format: ExportFormat;
  files: CombinerFileInput[];
  applyRules: boolean;
  globalStrategy?: ErrorHandlingStrategy;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  customColumns?: ColumnConfig[];
  autoFix?: CombinedAutoFixOptions;
}) {
  const {
    key,
    format,
    files,
    applyRules,
    globalStrategy,
    overrides,
    wrapupMap,
    customColumns,
    autoFix,
  } = params;

  if (key === 'allOutputData') {
    if (files && files.length > 0) {
      await computeWrapupDispositionCounts({
        files,
        applyRules,
        overrides,
        wrapupMap,
        key: 'allOutputData',
        phasePrefix: 'Aggregating Wrap-Up Descriptions',
      });
    }
    const blob = await buildAllOutputDataWorkbook();
    if (activeExportAbortSignal.aborted) {
      throw new DOMException('Export cancelled', 'AbortError');
    }
    self.postMessage({
      type: 'ALL_EXPORT_FILES_READY',
      key: 'allOutputData',
      blob,
      fileName: 'all_output_data.xlsx',
      splitSheets: 4,
    });
    return;
  }

  if (key === 'customerStatusCsv') {
    await exportCustomerMapping(
      'csv',
      'customer_status_new.csv',
      true,
      undefined,
      undefined,
      { emitAllExportKey: 'customerStatusCsv' }
    );
    return;
  }

  if (key === 'customerStatusExcel') {
    await exportCustomerMapping(
      'xlsx',
      'Shift Wise Customer Status New.xlsx',
      false,
      undefined,
      undefined,
      { emitAllExportKey: 'customerStatusExcel' }
    );
    return;
  }

  if (key === 'combinedRawZip') {
    await combineMultipleFiles(
      files,
      'csv',
      'all_call_raw_new',
      true,
      applyRules,
      globalStrategy ?? 'keep',
      overrides,
      undefined,
      wrapupMap,
      customColumns,
      autoFix,
      {
        excludeSourceFile: true,
        startAtUniversalDate: true,
        innerFileName: 'all_call_raw_new.csv',
        zipFileName: 'all_call_raw_new.zip',
        emitAllExportKey: 'combinedRawZip',
      }
    );
    return;
  }

  if (key === 'allDnd') {
    const store = customerMappingCache;
    if (!store) {
      throw new Error('Customer Mapping Data is not built yet. Build Customer Mapping Data first.');
    }
    self.postMessage({
      type: 'ALL_EXPORT_FILES_PROGRESS',
      key,
      phase: 'Cross-checking MSISDNs by DND priority…',
      percent: 10,
      rowsDone: 0,
      totalRows: store.count,
    });

    const kamRef = referenceLookups.kamTagged;
    const metabaseDndRef = referenceLookups.metabaseDnd;
    const manualExcludeRef = referenceLookups.manualExclude;
    const bestByMsisdn = new Map<string, { msisdn: string; rank: number; status: string }>();

    let lastEmit = performance.now();
    for (let i = 0; i < store.count; i++) {
      const rawMsisdn = getStoreMsisdnStr(store, i);
      const keys = getLookupKeysForStoreRow(store, i);
      const canonicalInt = normalizeValidMsisdn(keys.num ?? rawMsisdn);
      if (canonicalInt === null) continue;
      const canonical = String(canonicalInt);

      let rank = 0;
      let status = '';
      if (kamRef && hasMsisdnInRef(kamRef, keys)) {
        rank = 1;
        status = 'KAM Tagged';
      } else if (metabaseDndRef && hasMsisdnInRef(metabaseDndRef, keys)) {
        rank = 2;
        status = 'Metabase DND';
      } else if (manualExcludeRef && hasMsisdnInRef(manualExcludeRef, keys)) {
        rank = 3;
        status = 'Manual Exclude';
      } else if (store.neverCallAgain[i] > 0) {
        rank = 4;
        status = 'Never Call Again';
      } else if (store.outOfArea[i] > 0) {
        rank = 5;
        status = 'Out of Area';
      }

      if (rank === 0) continue;
      const existing = bestByMsisdn.get(canonical);
      if (!existing || rank < existing.rank) {
        bestByMsisdn.set(canonical, { msisdn: canonical, rank, status });
      }

      if ((i & 8191) === 0) {
        const now = performance.now();
        if (now - lastEmit > 140) {
          self.postMessage({
            type: 'ALL_EXPORT_FILES_PROGRESS',
            key,
            phase: 'Cross-checking MSISDNs by DND priority…',
            percent: Math.min(70, Math.round((10 + (i / Math.max(1, store.count)) * 60) * 100) / 100),
            rowsDone: i,
            totalRows: store.count,
          });
          lastEmit = now;
        }
      }
    }

    const rows = Array.from(bestByMsisdn.values());
    rows.sort((a, b) => a.rank - b.rank || compareMsisdnStrings(a.msisdn, b.msisdn));

    await emitAllExportCsvOrXlsx({
      key,
      format,
      fileBaseName: 'All_DND',
      headers: ['MSISDN', 'Final DND Status'],
      colWidths: [18, 24],
      sheetName: 'All DND',
      totalEstimate: rows.length,
      writeRows: async ({ writeCsvRow, writeXlsxRow, emitProgress }) => {
        let last = performance.now();
        for (let i = 0; i < rows.length; i++) {
          const item = rows[i];
          if (format === 'csv') {
            const mInt = parseDndMsisdnInt(item.msisdn);
            writeCsvRow([mInt !== null ? String(mInt) : '', item.status]);
          } else {
            writeXlsxRow(
              (r, textStyle, intStyle) =>
                formatDndMsisdnXlsxCell(0, r, item.msisdn, intStyle) +
                FastXlsxWriter.cellString(1, r, item.status, textStyle)
            );
          }
          if ((i & 8191) === 0) {
            const now = performance.now();
            if (now - last > 140) {
              emitProgress(
                `Writing All DND (${i.toLocaleString()} / ${rows.length.toLocaleString()})…`,
                i,
                70 + Math.round((i / Math.max(1, rows.length)) * 25)
              );
              last = now;
            }
          }
        }
        return rows.length;
      },
    });
    return;
  }

  if (key === 'dispositionWise' || key === 'uniqueDisposition') {
    if (!files || files.length === 0) {
      throw new Error('No call-details files loaded.');
    }
    const sorted = await computeWrapupDispositionCounts({
      files,
      applyRules,
      overrides,
      wrapupMap,
      key,
      phasePrefix: 'Aggregating Dispositions',
    });

    if (key === 'dispositionWise') {
      await emitAllExportCsvOrXlsx({
        key,
        format,
        fileBaseName: 'Disposition_Wise',
        headers: ['Disposition', 'Count'],
        colWidths: [40, 16],
        sheetName: 'Disposition Wise',
        totalEstimate: sorted.length,
        writeRows: async ({ writeCsvRow, writeXlsxRow }) => {
          for (let i = 0; i < sorted.length; i++) {
            const [label, count] = sorted[i];
            if (format === 'csv') {
              writeCsvRow([label, count]);
            } else {
              writeXlsxRow(
                (r, textStyle, intStyle) =>
                  FastXlsxWriter.cellString(0, r, label, textStyle) +
                  FastXlsxWriter.cellNumber(1, r, count, intStyle)
              );
            }
          }
          return sorted.length;
        },
      });
    } else {
      await emitAllExportCsvOrXlsx({
        key,
        format,
        fileBaseName: 'Unique_Disposition',
        headers: ['Disposition'],
        colWidths: [42],
        sheetName: 'Unique Disposition',
        totalEstimate: sorted.length,
        writeRows: async ({ writeCsvRow, writeXlsxRow }) => {
          for (let i = 0; i < sorted.length; i++) {
            const [label] = sorted[i];
            if (format === 'csv') {
              writeCsvRow([label]);
            } else {
              writeXlsxRow((r, textStyle) => FastXlsxWriter.cellString(0, r, label, textStyle));
            }
          }
          return sorted.length;
        },
      });
    }
    return;
  }

  if (key === 'outOfAreaNeverCallAgain') {
    const sig = buildWrapupDispositionSig(files, applyRules, overrides, wrapupMap);
    if ((!outOfAreaNeverCallCache || outOfAreaNeverCallCache.sig !== sig) && files && files.length > 0) {
      await computeWrapupDispositionCounts({
        files,
        applyRules,
        overrides,
        wrapupMap,
        key,
        phasePrefix: 'Scanning Out of Area & Never Call Again',
      });
    }
    const outOfAreaRows = outOfAreaNeverCallCache?.outOfAreaRows ?? [];
    const neverCallRows = outOfAreaNeverCallCache?.neverCallRows ?? [];
    const maxLen = Math.max(outOfAreaRows.length, neverCallRows.length);

    await emitAllExportCsvOrXlsx({
      key,
      format,
      fileBaseName: 'Out_Of_Area_DNC',
      headers: [
        'MSISDN',
        'Wrap-up / Disposition',
        '',
        'MSISDN',
        'Wrap-up / Description',
      ],
      colWidths: [18, 28, 6, 18, 28],
      sheetName: 'OOA & NCA',
      totalEstimate: maxLen,
      writeRows: async ({ writeCsvRow, writeXlsxRow, emitProgress }) => {
        let last = performance.now();
        for (let i = 0; i < maxLen; i++) {
          const left = outOfAreaRows[i];
          const right = neverCallRows[i];
          if (format === 'csv') {
            const leftInt = left ? parseDndMsisdnInt(left[0]) : null;
            const rightInt = right ? parseDndMsisdnInt(right[0]) : null;
            writeCsvRow([
              leftInt !== null ? String(leftInt) : '',
              left ? left[1] : '',
              '',
              rightInt !== null ? String(rightInt) : '',
              right ? right[1] : '',
            ]);
          } else {
            writeXlsxRow((r, textStyle, intStyle) => {
              let xml = '';
              if (left) {
                xml += formatDndMsisdnXlsxCell(0, r, left[0], intStyle);
                xml += FastXlsxWriter.cellString(1, r, left[1], textStyle);
              }
              if (right) {
                xml += formatDndMsisdnXlsxCell(3, r, right[0], intStyle);
                xml += FastXlsxWriter.cellString(4, r, right[1], textStyle);
              }
              return xml;
            });
          }
          if ((i & 8191) === 0) {
            const now = performance.now();
            if (now - last > 140) {
              emitProgress(
                `Writing rows (${i.toLocaleString()} / ${maxLen.toLocaleString()})…`,
                i,
                92 + Math.round((i / Math.max(1, maxLen)) * 5)
              );
              last = now;
            }
          }
        }
        return maxLen;
      },
    });
    return;
  }

  throw new Error(`Unknown export file key: ${String(key)}`);
}

const DEFAULT_ALL_EXPORT_PAGE_SIZE = 200;

async function previewAllFilesItem(params: {
  key: AllExportFileKey;
  files: CombinerFileInput[];
  applyRules: boolean;
  globalStrategy?: ErrorHandlingStrategy;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  customColumns?: ColumnConfig[];
  autoFix?: CombinedAutoFixOptions;
  page?: number;
  pageSize?: number;
  sheetName?: string;
}) {
  const {
    key,
    files,
    applyRules,
    globalStrategy,
    overrides,
    wrapupMap,
    autoFix,
  } = params;
  const pageSize = Math.max(1, Math.min(500, Math.floor(Number(params.pageSize) || DEFAULT_ALL_EXPORT_PAGE_SIZE)));
  const requestedPage = Math.max(1, Math.floor(Number(params.page) || 1));

  const getSliceRange = (total: number) => {
    const totalPages = Math.max(1, Math.ceil(total / pageSize));
    const safePage = Math.min(requestedPage, totalPages);
    const start = (safePage - 1) * pageSize;
    const end = Math.min(total, start + pageSize);
    return { safePage, start, end, truncated: end < total };
  };

  if (key === 'customerStatusCsv' || key === 'customerStatusExcel') {
    const store = customerMappingCache;
    if (!store) {
      throw new Error('Customer Mapping Data is not built yet. Build Customer Mapping Data first.');
    }
    if (!store.joinedValid) {
      syncOrderedStatsOnStore(store);
    }
    const hasRecentCols = Boolean(store.recentRangeLabel && store.recentRangeLabel.trim());
    const headers = buildCustomerMappingHeaders(store.recentRangeLabel);
    const { safePage, start, end, truncated } = getSliceRange(store.count);
    const rows: string[][] = [];
    for (let pos = start; pos < end; pos++) {
      rows.push(buildCustomerMappingPreviewRow(store, store.sortedIndices[pos], hasRecentCols));
    }
    const isCsv = key === 'customerStatusCsv';
    self.postMessage({
      type: 'ALL_EXPORT_FILES_PREVIEW_READY',
      key,
      title: isCsv
        ? 'Shift Wise Customer Status New (CSV)'
        : 'Shift Wise Customer Status New (Excel)',
      fileBaseName: isCsv ? 'customer_status_new.csv' : 'Shift Wise Customer Status New.xlsx',
      headers,
      rows,
      totalRows: store.count,
      page: safePage,
      pageSize,
      truncated,
    });
    return;
  }

  if (key === 'combinedRawZip') {
    if (!files || files.length === 0) {
      throw new Error('No call-details files loaded.');
    }
    const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);
    if (combinedPreviewPlanCache) {
      const plan = combinedPreviewPlanCache;
      const keepIndices = computeRawZipColumnIndices(plan.outHeaders, true, true);
      const headers = keepIndices.map((i) => plan.outHeaders[i]);
      const metas: CachedCombinerFileIndex[] = [];
      for (let f = 0; f < files.length; f++) {
        metas.push(await ensureCombinerFileIndexed(files[f].id, files[f].file));
      }
      const fileColToUnifieds = metas.map((m) =>
        m.headers.map((h) => plan.unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1)
      );
      const rawZipMappingCols = findCombinerMappingCols(plan.unifiedHeaders);
      const { safePage, start, end, truncated } = getSliceRange(plan.totalUniqueRows);
      const rows: string[][] = [];
      for (let g = start; g < end; g++) {
        const fIdx = plan.fileIdxs[g];
        const rIdx = plan.rowIndices[g];
        const meta = metas[fIdx];
        const fileColToUnified = fileColToUnifieds[fIdx];
        const aligned = new Array<string>(plan.unifiedHeaders.length).fill('');
        if (meta.ext !== 'csv') {
          const ex = await ensureExcelLoadedForCombinerPreview(meta.id, files[fIdx].file);
          const sRow = ex.dense[ex.startRow + rIdx];
          if (sRow) {
            for (let c = 0; c < ex.colCount; c++) {
              const t = fileColToUnified[c];
              if (t >= 0) aligned[t] = cellToRawString(sRow[ex.startCol + c]);
            }
          }
        } else {
          const text = await files[fIdx].file
            .slice(plan.offsets[g], plan.offsets[g] + plan.lens[g])
            .text();
          const src = new Array<string>(meta.headers.length);
          splitCsvLineRangeInto(text, 0, text.length, meta.delimiter, meta.headers.length, src);
          for (let c = 0; c < fileColToUnified.length; c++) {
            const t = fileColToUnified[c];
            if (t >= 0) aligned[t] = src[c] ?? '';
          }
        }
        const ov = hasOverrides ? overrides![`${meta.id}:${rIdx}`] : undefined;
        const raw = ov ? applyRowOverride(aligned, ov) : aligned;
        applyCustomerMappingToRowArrays(raw, rawZipMappingCols);
        const { cells } = toPreviewCells(
          raw,
          plan.perFileCols[fIdx],
          applyRules,
          globalStrategy ?? 'keep',
          plan.perFileTimeCtx[fIdx],
          wrapupMap,
          autoFix,
          ov
        );
        rows.push(keepIndices.map((ci) => cells[ci]?.display ?? ''));
      }
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PREVIEW_READY',
        key,
        title: 'Combined Raw Data (all_call_raw_new.csv)',
        fileBaseName: 'all_call_raw_new.zip',
        headers,
        rows,
        totalRows: plan.totalUniqueRows,
        page: safePage,
        pageSize,
        rowsBeforeDedup: plan.totalUniqueRows + plan.duplicatesRemoved,
        duplicatesRemoved: plan.duplicatesRemoved,
        sourceFileCount: files.length,
        expectedFileCount: files.length,
        minDateTime: plan.minDate,
        maxDateTime: plan.maxDate,
        truncated,
      });
      return;
    }

    const { unifiedHeaders, unifiedKeyMap } = await buildUnifiedSchema(files);
    const keepIndices = computeRawZipColumnIndices(unifiedHeaders, true, true);
    const headers = keepIndices.map((i) => unifiedHeaders[i]);
    const metas: CachedCombinerFileIndex[] = [];
    let totalRowsEst = 0;
    let minTs = Infinity;
    let maxTs = -Infinity;
    let fallbackMinDate: string | null = null;
    let fallbackMaxDate: string | null = null;
    for (let f = 0; f < files.length; f++) {
      const meta = await ensureCombinerFileIndexed(files[f].id, files[f].file);
      metas.push(meta);
      totalRowsEst += meta.rowCount;
      if (meta.minTimestamp !== undefined && meta.minTimestamp !== null && Number.isFinite(meta.minTimestamp)) {
        if (meta.minTimestamp < minTs) minTs = meta.minTimestamp;
      } else if (meta.minDate && (!fallbackMinDate || meta.minDate < fallbackMinDate)) {
        fallbackMinDate = meta.minDate;
      }
      if (meta.maxTimestamp !== undefined && meta.maxTimestamp !== null && Number.isFinite(meta.maxTimestamp)) {
        if (meta.maxTimestamp > maxTs) maxTs = meta.maxTimestamp;
      } else if (meta.maxDate && (!fallbackMaxDate || meta.maxDate > fallbackMaxDate)) {
        fallbackMaxDate = meta.maxDate;
      }
    }

    const { safePage, start, end, truncated } = getSliceRange(totalRowsEst);
    const rows: string[][] = [];
    let globalCursor = 0;
    const decoder = new TextDecoder('utf-8');

    for (let f = 0; f < files.length && globalCursor < end; f++) {
      const meta = metas[f];
      const fileStart = globalCursor;
      const fileEnd = globalCursor + meta.rowCount;
      globalCursor = fileEnd;
      if (fileEnd <= start) continue;

      const localStart = Math.max(0, start - fileStart);
      const localEnd = Math.min(meta.rowCount, end - fileStart);
      const map = meta.headers.map((h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1);

      if (meta.ext !== 'csv') {
        const ex = await ensureExcelLoadedForCombinerPreview(meta.id, files[f].file);
        for (let r = localStart; r < localEnd; r++) {
          const sRow = ex.dense[ex.startRow + r];
          const aligned = new Array<string>(unifiedHeaders.length).fill('');
          if (sRow) {
            for (let c = 0; c < ex.colCount; c++) {
              const t = map[c];
              if (t >= 0) aligned[t] = cellToRawString(sRow[ex.startCol + c]);
            }
          }
          rows.push(keepIndices.map((ci) => aligned[ci] ?? ''));
        }
      } else {
        let byteOffset = meta.headerEndByte;
        let rowIdx = 0;
        const CHUNK = 8 * 1024 * 1024;
        const src = new Array<string>(meta.headers.length);
        while (byteOffset < files[f].file.size && rowIdx < localEnd) {
          const sliceEnd = Math.min(files[f].file.size, byteOffset + CHUNK);
          const buf = await files[f].file.slice(byteOffset, sliceEnd).arrayBuffer();
          const bytes = new Uint8Array(buf);
          let scanEnd = bytes.length;
          if (sliceEnd < files[f].file.size) {
            const lastNl = bytes.lastIndexOf(10);
            if (lastNl !== -1) scanEnd = lastNl + 1;
          }
          let pos = 0;
          while (pos < scanEnd && rowIdx < localEnd) {
            const nlPos = bytes.indexOf(10, pos);
            const lineEnd = nlPos !== -1 && nlPos < scanEnd ? nlPos : scanEnd;
            let trimEnd = lineEnd;
            if (trimEnd > pos && bytes[trimEnd - 1] === 13) trimEnd--;
            let hasContent = false;
            for (let i = pos; i < trimEnd; i++) {
              const b = bytes[i];
              if (b !== 32 && b !== 9) {
                hasContent = true;
                break;
              }
            }
            if (hasContent) {
              if (rowIdx >= localStart) {
                const line = decoder.decode(bytes.subarray(pos, trimEnd));
                splitCsvLineRangeInto(line, 0, line.length, meta.delimiter, meta.headers.length, src);
                const aligned = new Array<string>(unifiedHeaders.length).fill('');
                for (let c = 0; c < map.length; c++) {
                  const t = map[c];
                  if (t >= 0) aligned[t] = src[c] ?? '';
                }
                rows.push(keepIndices.map((ci) => aligned[ci] ?? ''));
              }
              rowIdx++;
            }
            pos = nlPos !== -1 && nlPos < scanEnd ? nlPos + 1 : scanEnd;
          }
          byteOffset += scanEnd;
        }
      }
    }

    const minDateTime = Number.isFinite(minTs) ? formatTimestampUtc(minTs) : fallbackMinDate;
    const maxDateTime = Number.isFinite(maxTs) ? formatTimestampUtc(maxTs) : fallbackMaxDate;
    self.postMessage({
      type: 'ALL_EXPORT_FILES_PREVIEW_READY',
      key,
      title: 'Combined Raw Data (all_call_raw_new.csv)',
      fileBaseName: 'all_call_raw_new.zip',
      headers,
      rows,
      totalRows: totalRowsEst,
      page: safePage,
      pageSize,
      rowsBeforeDedup: totalRowsEst,
      sourceFileCount: files.length,
      expectedFileCount: files.length,
      minDateTime,
      maxDateTime,
      truncated,
    });
    return;
  }

  if (key === 'allOutputData') {
    const store = customerMappingCache;
    if (!store) {
      throw new Error('Customer Mapping Data is not built yet. Build Customer Mapping Data first.');
    }
    const dispWise =
      files && files.length > 0
        ? await computeWrapupDispositionCounts({
            files,
            applyRules,
            overrides,
            wrapupMap,
            key: 'allOutputData',
            phasePrefix: 'Loading Wrap-Up Description counts',
          })
        : getAllOutputCachedData(store).dispositionWise;
    const uniqueDisp = dispWise.map(([label]) => label);
    const cached = getAllOutputCachedData(store);
    const dndPivot = buildDndPivotColumns(cached.allDnd);

    const activeSheet = params.sheetName || 'all_dnd';
    const allDndRange = getSliceRange(cached.allDnd.length);
    const dispRange = getSliceRange(dispWise.length);
    const uniqRange = getSliceRange(uniqueDisp.length);
    const dndRange = getSliceRange(dndPivot.maxLen);

    const allDndSlice =
      activeSheet === 'all_dnd'
        ? cached.allDnd.slice(allDndRange.start, allDndRange.end)
        : cached.allDnd.slice(0, pageSize);
    const dispWiseSlice =
      activeSheet === 'disposition_wise'
        ? dispWise.slice(dispRange.start, dispRange.end)
        : dispWise.slice(0, pageSize);
    const uniqueDispSlice =
      activeSheet === 'unique_disposition'
        ? uniqueDisp.slice(uniqRange.start, uniqRange.end)
        : uniqueDisp.slice(0, pageSize);

    const dndStart = activeSheet === 'dnd' ? dndRange.start : 0;
    const dndEnd = activeSheet === 'dnd' ? dndRange.end : Math.min(dndPivot.maxLen, pageSize);
    const dndRows: string[][] = [];
    const [d0, d1, d2, d3, d4] = dndPivot.columns;
    for (let i = dndStart; i < dndEnd; i++) {
      dndRows.push([d0[i] ?? '', d1[i] ?? '', d2[i] ?? '', d3[i] ?? '', d4[i] ?? '']);
    }

    const activeRange =
      activeSheet === 'disposition_wise'
        ? dispRange
        : activeSheet === 'unique_disposition'
          ? uniqRange
          : activeSheet === 'dnd'
            ? dndRange
            : allDndRange;

    self.postMessage({
      type: 'ALL_EXPORT_FILES_PREVIEW_READY',
      key,
      title: 'all_output_data.xlsx',
      fileBaseName: 'all_output_data.xlsx',
      headers: ['MSISDN', 'Final DND Status'],
      rows: allDndSlice.map((item) => [item.msisdn, item.status]),
      totalRows: cached.allDnd.length,
      page: activeRange.safePage,
      pageSize,
      truncated: activeRange.truncated,
      activeSheet,
      sheets: [
        {
          sheetName: 'all_dnd',
          headers: ['MSISDN', 'Final DND Status'],
          rows: allDndSlice.map((item) => [item.msisdn, item.status]),
          totalRows: cached.allDnd.length,
        },
        {
          sheetName: 'disposition_wise',
          headers: ['Disposition', 'Count'],
          rows: dispWiseSlice.map(([label, count]) => [label, count.toLocaleString()]),
          totalRows: dispWise.length,
        },
        {
          sheetName: 'unique_disposition',
          headers: ['Disposition'],
          rows: uniqueDispSlice.map((label) => [label]),
          totalRows: uniqueDisp.length,
        },
        {
          sheetName: 'dnd',
          headers: dndPivot.headers,
          rows: dndRows,
          totalRows: dndPivot.maxLen,
        },
      ],
    });
    return;
  }

  if (key === 'allDnd') {
    const store = customerMappingCache;
    if (!store) {
      throw new Error('Customer Mapping Data is not built yet. Build Customer Mapping Data first.');
    }
    const cached = getAllOutputCachedData(store);
    const { safePage, start, end, truncated } = getSliceRange(cached.allDnd.length);
    const slice = cached.allDnd.slice(start, end);

    self.postMessage({
      type: 'ALL_EXPORT_FILES_PREVIEW_READY',
      key,
      title: 'All DND',
      fileBaseName: 'All_DND',
      headers: ['MSISDN', 'Final DND Status'],
      rows: slice.map((item) => [item.msisdn, item.status]),
      totalRows: cached.allDnd.length,
      page: safePage,
      pageSize,
      truncated,
    });
    return;
  }

  if (key === 'dispositionWise' || key === 'uniqueDisposition') {
    if (!files || files.length === 0) {
      throw new Error('No call-details files loaded.');
    }
    const sorted = await computeWrapupDispositionCounts({
      files,
      applyRules,
      overrides,
      wrapupMap,
      key,
      phasePrefix: 'Loading Disposition preview',
    });
    const { safePage, start, end, truncated } = getSliceRange(sorted.length);
    const slice = sorted.slice(start, end);

    if (key === 'dispositionWise') {
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PREVIEW_READY',
        key,
        title: 'Disposition Wise',
        fileBaseName: 'Disposition_Wise',
        headers: ['Disposition', 'Count'],
        rows: slice.map(([label, count]) => [label, count.toLocaleString()]),
        totalRows: sorted.length,
        page: safePage,
        pageSize,
        truncated,
      });
    } else {
      self.postMessage({
        type: 'ALL_EXPORT_FILES_PREVIEW_READY',
        key,
        title: 'Unique Disposition',
        fileBaseName: 'Unique_Disposition',
        headers: ['Disposition'],
        rows: slice.map(([label]) => [label]),
        totalRows: sorted.length,
        page: safePage,
        pageSize,
        truncated,
      });
    }
    return;
  }

  if (key === 'outOfAreaNeverCallAgain') {
    const sig = buildWrapupDispositionSig(files, applyRules, overrides, wrapupMap);
    if ((!outOfAreaNeverCallCache || outOfAreaNeverCallCache.sig !== sig) && files && files.length > 0) {
      await computeWrapupDispositionCounts({
        files,
        applyRules,
        overrides,
        wrapupMap,
        key,
        phasePrefix: 'Loading Out of Area & Never Call Again preview',
      });
    }

    const outOfAreaRows = outOfAreaNeverCallCache?.outOfAreaRows ?? [];
    const neverCallRows = outOfAreaNeverCallCache?.neverCallRows ?? [];
    const maxLen = Math.max(outOfAreaRows.length, neverCallRows.length);
    const { safePage, start, end, truncated } = getSliceRange(maxLen);
    const previewRows: string[][] = [];
    for (let i = start; i < end; i++) {
      const left = outOfAreaRows[i];
      const right = neverCallRows[i];
      previewRows.push([
        left ? left[0] : '',
        left ? left[1] : '',
        '',
        right ? right[0] : '',
        right ? right[1] : '',
      ]);
    }

    self.postMessage({
      type: 'ALL_EXPORT_FILES_PREVIEW_READY',
      key,
      title: 'Out of Area & Never Call Again',
      fileBaseName: 'Out_Of_Area_DNC',
      headers: [
        'MSISDN',
        'Wrap-up / Disposition',
        '',
        'MSISDN',
        'Wrap-up / Description',
      ],
      rows: previewRows,
      totalRows: maxLen,
      page: safePage,
      pageSize,
      truncated,
    });
    return;
  }

  throw new Error(`Unknown preview file key: ${String(key)}`);
}

function hasZeroPrefix(s: string): boolean {
  return s.length > 1 && s.charCodeAt(0) === 48;
}

self.onmessage = async (e: MessageEvent) => {
  const msg = e.data;
  try {
    switch (msg.type) {
      case 'PARSE_FILE': {
        const file: File = msg.file;
        const extMatch = file.name.toLowerCase().match(/\.(xlsx|xls|csv)$/);
        if (!extMatch) {
          throw new Error('Unsupported format. Please upload .xlsx, .xls, or .csv.');
        }
        const fileExt = extMatch[1] as 'xlsx' | 'xls' | 'csv';

        if (fileExt === 'csv') {
          await parseCsvInstant(file);
        } else {
          await ensureXlsx();
          csvCountSessionId++;
          csvFile = null;
          sourceMode = 'excel';
          postProgress('Reading Excel workbook…', 0, 25);
          const buf = await file.arrayBuffer();
          postProgress('Parsing workbook structure…', 0, 65);
          const wb = XLSX.read(buf, {
            type: 'array',
            dense: true,
            cellDates: false,
            cellFormula: false,
            cellHTML: false,
            cellStyles: false,
            cellText: false,
            cellNF: true,
            raw: true,
          });
          if (!wb.SheetNames || wb.SheetNames.length === 0) {
            throw new Error('No worksheets found in this Excel file.');
          }
          const result = loadExcelSheet(wb, undefined, file.name, file.size, fileExt, true);
          self.postMessage({ type: 'PARSED', ...result });
        }
        break;
      }

      case 'LOAD_SAMPLE': {
        csvCountSessionId++;
        sourceMode = 'sample';
        csvFile = null;
        excelWorkbook = null;
        excelDenseData = [];
        currentHeaders = msg.headers;
        const sampleMsisdnCol = findMsisdnColIndex(currentHeaders);
        sampleMatrix =
          sampleMsisdnCol >= 0
            ? (msg.rows as string[][]).filter((r) => isValidMsisdn(r[sampleMsisdnCol]))
            : msg.rows;
        currentMeta = {
          ...msg.meta,
          rowCount: sampleMatrix.length,
        };

        const initialPage = sampleMatrix.slice(0, 50).map((data, rowIndex) => ({ rowIndex, data }));
        self.postMessage({
          type: 'PARSED',
          meta: currentMeta,
          sampleRows: sampleMatrix.slice(0, 200),
          initialPage,
          needsSheetPicker: false,
        });
        break;
      }

      case 'SELECT_SHEET': {
        if (!excelWorkbook || !currentMeta || currentMeta.fileExt === 'csv') {
          throw new Error('Multi-sheet workbook unavailable.');
        }
        const result = loadExcelSheet(
          excelWorkbook,
          msg.sheetName,
          currentMeta.fileName,
          currentMeta.fileSize,
          currentMeta.fileExt,
          false
        );
        self.postMessage({ type: 'PARSED', ...result });
        break;
      }

      case 'GET_PAGE': {
        const {
          requestId,
          start,
          count,
          search,
          columns,
          globalStrategy,
          errorsOnly,
          overrides,
          wrapupMap,
          columnFilters,
        } = msg;
        activePageRequestId = requestId;
        const q = (search ?? '').trim().toLowerCase();
        const resolvedFilters = buildResolvedFilterSets(columnFilters, columns.length);
        const hasColFilters = resolvedFilters.length > 0;

        if (!q && !errorsOnly && !hasColFilters) {
          if (sourceMode === 'csv') {
            const rows = await readCsvPageRows(start, count);
            if (requestId !== activePageRequestId) return;
            const patched = overrides
              ? rows.map((r) => ({ rowIndex: r.rowIndex, data: applyRowOverride(r.data, overrides[String(r.rowIndex)]) }))
              : rows;
            self.postMessage({
              type: 'PAGE_DATA',
              requestId,
              totalFiltered: csvTotalRows,
              rows: patched,
            });
          } else if (sourceMode === 'excel') {
            const end = Math.min(excelRowCount, start + count);
            const rows: { rowIndex: number; data: string[] }[] = [];
            for (let r = start; r < end; r++) {
              const physIdx = excelValidRowIndices ? excelValidRowIndices[r] : r;
              const raw = readExcelRowLazy(physIdx);
              rows.push({
                rowIndex: physIdx,
                data: overrides ? applyRowOverride(raw, overrides[String(physIdx)]) : raw,
              });
            }
            self.postMessage({
              type: 'PAGE_DATA',
              requestId,
              totalFiltered: excelRowCount,
              rows,
            });
          } else {
            const end = Math.min(sampleMatrix.length, start + count);
            const rows: { rowIndex: number; data: string[] }[] = [];
            for (let r = start; r < end; r++) {
              const raw = sampleMatrix[r];
              rows.push({ rowIndex: r, data: overrides ? applyRowOverride(raw, overrides[String(r)]) : raw });
            }
            self.postMessage({
              type: 'PAGE_DATA',
              requestId,
              totalFiltered: sampleMatrix.length,
              rows,
            });
          }
          break;
        }

        if (sourceMode === 'csv') {
          await filterCsvPage(
            requestId,
            start,
            count,
            q,
            errorsOnly,
            columns,
            globalStrategy,
            overrides,
            wrapupMap,
            columnFilters
          );
          break;
        }

        // Excel or Sample filtered scan
        const isExcel = sourceMode === 'excel';
        const total = isExcel ? excelRowCount : sampleMatrix.length;
        const msisdnIdx = isExcel ? excelMsisdnColIndex : findMsisdnColIndex(currentHeaders);
        const pageRows: { rowIndex: number; data: string[] }[] = [];
        const timeCtx = buildTimeRuleContext(columns);
        const outColCount = columns.length;
        const outDisplay = hasColFilters ? new Array<string>(outColCount) : [];
        let matched = 0;

        for (let r = 0; r < total; r++) {
          const physIdx = isExcel && excelValidRowIndices ? excelValidRowIndices[r] : r;
          const raw = isExcel ? readExcelRowLazy(physIdx) : sampleMatrix[r];
          const ov = overrides ? overrides[String(physIdx)] : undefined;
          const row = ov ? applyRowOverride(raw, ov) : raw;
          if (ov && msisdnIdx >= 0 && !isValidMsisdn(row[msisdnIdx])) continue;
          if (errorsOnly && !checkRowHasErrorFast(row, columns, timeCtx, undefined, ov)) {
            continue;
          }
          if (hasColFilters) {
            evaluateRowToDisplayArray(
              row,
              columns,
              globalStrategy,
              timeCtx,
              outDisplay,
              wrapupMap,
              undefined,
              ov
            );
            if (!matchesColumnFilters(outDisplay, resolvedFilters)) continue;
          }
          if (q) {
            let hit = false;
            for (let c = 0; c < row.length; c++) {
              if ((row[c] ?? '').toLowerCase().includes(q)) {
                hit = true;
                break;
              }
            }
            if (!hit && hasColFilters) {
              for (let c = 0; c < outColCount; c++) {
                if ((outDisplay[c] ?? '').toLowerCase().includes(q)) {
                  hit = true;
                  break;
                }
              }
            }
            if (!hit) continue;
          }
          if (matched >= start && pageRows.length < count) {
            pageRows.push({ rowIndex: physIdx, data: row });
          }
          matched++;
        }

        self.postMessage({
          type: 'PAGE_DATA',
          requestId,
          totalFiltered: matched,
          rows: pageRows,
        });
        break;
      }

      case 'GET_SINGLE_COL_UNIQUE_VALUES': {
        const {
          requestId,
          colIdx,
          columns,
          globalStrategy,
          overrides,
          wrapupMap,
        } = msg as {
          requestId: number;
          colIdx: number;
          columns: ColumnConfig[];
          globalStrategy: ErrorHandlingStrategy;
          overrides?: RowOverrideMap;
          wrapupMap?: WrapupMapping;
        };
        const counts = new Map<string, number>();
        const timeCtx = buildTimeRuleContext(columns);
        const outDisplay = new Array<string>(columns.length);
        const hasOverrides = Boolean(overrides && Object.keys(overrides).length > 0);
        await forEachSourceRow(
          (srcRow, rowIndex) => {
            const ov = hasOverrides ? overrides![String(rowIndex)] : undefined;
            evaluateRowToDisplayArray(
              srcRow,
              columns,
              globalStrategy,
              timeCtx,
              outDisplay,
              wrapupMap,
              undefined,
              ov
            );
            const rawVal = (outDisplay[colIdx] ?? '').trim();
            const label = rawVal === '' ? '(Blank)' : rawVal;
            counts.set(label, (counts.get(label) ?? 0) + 1);
          },
          'Loading column filter values…',
          overrides,
          async () => {
            await new Promise((r) => setTimeout(r, 0));
          },
          undefined,
          false
        );
        const sorted = Array.from(counts.entries())
          .map(([value, count]) => ({ value, count }))
          .sort((a, b) => {
            if (a.value === '(Blank)') return 1;
            if (b.value === '(Blank)') return -1;
            return a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' });
          });
        const totalUnique = sorted.length;
        const MAX_UNIQUE = 2000;
        const truncated = totalUnique > MAX_UNIQUE;
        self.postMessage({
          type: 'SINGLE_COL_UNIQUE_VALUES_READY',
          requestId,
          colIdx,
          values: truncated ? sorted.slice(0, MAX_UNIQUE) : sorted,
          totalUnique,
          truncated,
        });
        break;
      }

      case 'SCAN_SINGLE_ERRORS': {
        const { requestId, columns, overrides } = msg;
        activeSingleErrorScanId = requestId;
        const maxPreview = 500;
        const timeCtx = buildTimeRuleContext(columns);
        const totalExpected =
          csvTotalRows > 0
            ? csvTotalRows
            : excelRowCount > 0
              ? excelRowCount
              : currentMeta?.rowCount ?? sampleMatrix.length;

        let errorRowCount = 0;
        let rowsScanned = 0;
        const previewRows: { rowIndex: number; data: string[] }[] = [];
        let lastSent = performance.now();
        let lastPreviewSentCount = 0;

        await forEachSourceRow(
          (srcRow, rowIndex) => {
            rowsScanned++;
            const existingOv = overrides ? overrides[String(rowIndex)] : undefined;
            if (checkRowHasErrorFast(srcRow, columns, timeCtx, undefined, existingOv)) {
              errorRowCount++;
              if (previewRows.length < maxPreview) {
                previewRows.push({ rowIndex, data: srcRow.slice() });
              }
            }
            if ((rowsScanned & 4095) === 0) {
              const now = performance.now();
              if (now - lastSent > 200 && requestId === activeSingleErrorScanId) {
                const percent =
                  totalExpected > 0
                    ? Math.min(99.99, Math.round((rowsScanned / totalExpected) * 10000) / 100)
                    : 50;
                const payload: Record<string, unknown> = {
                  type: 'SINGLE_ERROR_SCAN_PROGRESS',
                  requestId,
                  errorRowCount,
                  rowsScanned,
                  percent,
                };
                if (previewRows.length > lastPreviewSentCount) {
                  payload.previewRows = previewRows.slice();
                  lastPreviewSentCount = previewRows.length;
                }
                self.postMessage(payload);
                lastSent = now;
              }
            }
          },
          'Scanning errors…',
          overrides,
          async () => {
            await new Promise((r) => setTimeout(r, 0));
          },
          () => requestId !== activeSingleErrorScanId,
          false
        );

        if (requestId !== activeSingleErrorScanId) break;
        self.postMessage({
          type: 'SINGLE_ERROR_SCAN_DONE',
          requestId,
          errorRowCount,
          rowsScanned,
          previewRows,
        });
        break;
      }

      case 'FIX_SINGLE_ERRORS': {
        const { requestId, columns, globalStrategy, overrides } = msg;
        const timeCtx = buildTimeRuleContext(columns);
        const maxPreview = 500;
        const totalExpected =
          csvTotalRows > 0
            ? csvTotalRows
            : excelRowCount > 0
              ? excelRowCount
              : currentMeta?.rowCount ?? sampleMatrix.length;

        const patches: Array<[number, number, string]> = [];
        const previewRows: { rowIndex: number; data: string[] }[] = [];
        let fixedCellsCount = 0;
        let fixedRowsCount = 0;
        let remainingErrorRowCount = 0;
        let rowsScanned = 0;
        let lastSent = performance.now();

        await forEachSourceRow(
          (row, rowIndex) => {
            rowsScanned++;
            const existingOv = overrides ? overrides[String(rowIndex)] : undefined;
            if (checkRowHasErrorFast(row, columns, timeCtx, undefined, existingOv)) {
              const fixes = computeRowErrorFixes(row, columns, globalStrategy, timeCtx, existingOv);
              if (fixes.length > 0) {
                const patchedRow = row.slice();
                const nextOv = existingOv ? { ...existingOv } : {};
                let appliedInRow = 0;
                for (let i = 0; i < fixes.length; i++) {
                  const fx = fixes[i];
                  if ((patchedRow[fx.colIndex] ?? '') !== fx.value) {
                    patchedRow[fx.colIndex] = fx.value;
                    nextOv[fx.colIndex] = fx.value;
                    patches.push([rowIndex, fx.colIndex, fx.value]);
                    fixedCellsCount++;
                    appliedInRow++;
                  }
                }
                if (appliedInRow > 0) fixedRowsCount++;
                if (checkRowHasErrorFast(patchedRow, columns, timeCtx, undefined, nextOv)) {
                  remainingErrorRowCount++;
                  if (previewRows.length < maxPreview) {
                    previewRows.push({ rowIndex, data: patchedRow });
                  }
                }
              } else {
                remainingErrorRowCount++;
                if (previewRows.length < maxPreview) {
                  previewRows.push({ rowIndex, data: row.slice() });
                }
              }
            }
            if ((rowsScanned & 4095) === 0) {
              const now = performance.now();
              if (now - lastSent > 200) {
                const percent =
                  totalExpected > 0
                    ? Math.min(99.99, Math.round((rowsScanned / totalExpected) * 10000) / 100)
                    : 50;
                self.postMessage({
                  type: 'SINGLE_FIX_ALL_PROGRESS',
                  requestId,
                  rowsScanned,
                  fixedCellsCount,
                  percent,
                });
                lastSent = now;
              }
            }
          },
          'Fixing errors…',
          overrides,
          async () => {
            await new Promise((r) => setTimeout(r, 0));
          },
          undefined,
          false
        );

        self.postMessage({
          type: 'SINGLE_FIX_ALL_DONE',
          requestId,
          patches,
          fixedCellsCount,
          fixedRowsCount,
          remainingErrorRowCount,
          rowsScanned,
          previewRows,
        });
        break;
      }

      case 'EXPORT': {
        try {
          await exportDataset(
            msg.columns,
            msg.globalStrategy,
            msg.format,
            msg.fileName,
            msg.includeBom,
            msg.overrides,
            msg.fileHandle,
            msg.wrapupMap,
            {
              search: msg.search,
              errorsOnly: msg.errorsOnly,
              columnFilters: msg.columnFilters,
            }
          );
        } catch (err: unknown) {
          const errMessage = err instanceof Error ? err.message : String(err);
          console.error('Export error in worker:', err);
          self.postMessage({
            type: 'ERROR',
            message: `Export failed: ${errMessage}`,
          });
        }
        break;
      }

      case 'PREPARE_EXPORT': {
        try {
          const { blob: csvBlob } = await buildExportBlob(
            msg.columns,
            msg.globalStrategy,
            'csv',
            msg.includeBom ?? true,
            msg.overrides,
            msg.wrapupMap
          );
          let xlsxBlob: Blob | undefined;
          if ((currentMeta?.rowCount ?? 0) <= 200_000) {
            xlsxBlob = (
              await buildExportBlob(
                msg.columns,
                msg.globalStrategy,
                'xlsx',
                false,
                msg.overrides,
                msg.wrapupMap
              )
            ).blob;
          }
          self.postMessage({
            type: 'EXPORT_PREPARED',
            version: msg.version,
            csvBlob,
            xlsxBlob,
          });
        } catch (err) {
          console.warn('PREPARE_EXPORT failed in worker:', err);
        }
        break;
      }

      case 'GET_UNIQUE_WRAPUPS': {
        await getUniqueWrapupsSingle(msg.columns, msg.overrides);
        break;
      }

      case 'GET_COMBINED_UNIQUE_WRAPUPS': {
        await getCombinedUniqueWrapups(msg.files, msg.applyRules, msg.overrides);
        break;
      }

      case 'SYNC_COMBINER_INDEX_CACHE': {
        const items: CachedCombinerFileIndex[] = msg.items ?? [];
        for (const entry of items) {
          if (entry && entry.id) {
            combinerFileIndexCache.set(entry.id, entry);
          }
        }
        break;
      }

      case 'BEGIN_CUSTOMER_MAPPING_MERGE': {
        customerMappingCache = null;
        allOutputPrecomputedCache = null;
        streamingCustomerBuckets = createMutableCustomerBuckets(262_144);
        pendingRecentRangeConfig = (msg.recentRangeConfig as CustomerMappingRecentRangeConfig | null | undefined) ?? null;
        streamingDuplicateState = { seen: new ShardedHash64Set(16, 16_384), duplicateRows: 0 };
        break;
      }

      case 'MERGE_CUSTOMER_MAP_CHUNK': {
        const dupState = streamingDuplicateState;
        if (dupState) {
          dupState.duplicateRows += Number(msg.localDuplicates ?? 0);
          if (msg.uniqueRowHashesBuf) {
            const hashPairs = new Uint32Array(msg.uniqueRowHashesBuf as ArrayBuffer);
            for (let i = 0; i < hashPairs.length; i += 2) {
              if (!dupState.seen.add(hashPairs[i], hashPairs[i + 1])) {
                dupState.duplicateRows++;
              }
            }
          }
        }
        const b = streamingCustomerBuckets;
        if (!b) break;
        const chunkCount = msg.count as number;
        if (chunkCount <= 0) break;
        const fileIdx = typeof msg.fileIndex === 'number' ? msg.fileIndex : -1;
        if (typeof msg.minObservedDateMs === 'number' && Number.isFinite(msg.minObservedDateMs)) {
          if (msg.minObservedDateMs < b.minObservedDateMs) b.minObservedDateMs = msg.minObservedDateMs;
        }
        if (typeof msg.maxObservedDateMs === 'number' && Number.isFinite(msg.maxObservedDateMs)) {
          if (msg.maxObservedDateMs > b.maxObservedDateMs) b.maxObservedDateMs = msg.maxObservedDateMs;
        }
        const mNums = new Float64Array(msg.msisdnNumsBuf as ArrayBuffer);
        const packed = new Uint32Array(msg.packedBuf as ArrayBuffer);
        const overflowIndices = (msg.overflowIndices as number[]) ?? [];
        const overflowStrs = (msg.overflowStrs as string[]) ?? [];
        const dialDates = msg.dialDatesBuf ? new Float64Array(msg.dialDatesBuf as ArrayBuffer) : null;
        const talkingDates = msg.talkingDatesBuf ? new Float64Array(msg.talkingDatesBuf as ArrayBuffer) : null;
        const chunkTotalTalkSec = msg.totalTalkSecBuf ? new Float64Array(msg.totalTalkSecBuf as ArrayBuffer) : null;
        const chunkRecentTotalTalkSec = msg.recentTotalTalkSecBuf
          ? new Float64Array(msg.recentTotalTalkSecBuf as ArrayBuffer)
          : null;
        const chunkInputStatusIds = msg.inputStatusIdsBuf
          ? new Uint32Array(msg.inputStatusIdsBuf as ArrayBuffer)
          : null;
        const chunkInputStatusTable = (msg.inputStatusTable as string[] | undefined) ?? null;
        let ovPtr = 0;

        for (let i = 0; i < chunkCount; i++) {
          const num = mNums[i];
          let slot: number;
          if (!Number.isNaN(num)) {
            slot = ensureNumericBucketSlot(b, num);
          } else {
            let key = '';
            if (ovPtr < overflowIndices.length && overflowIndices[ovPtr] === i) {
              key = overflowStrs[ovPtr++];
            }
            slot = ensureStringBucketSlot(b, key);
          }
          if (fileIdx >= 0) {
            markCustomerFile(b, slot, fileIdx);
          }
          if (dialDates) {
            const dMs = dialDates[i];
            if (Number.isFinite(dMs) && dMs > b.maxDialDateMs[slot]) {
              b.maxDialDateMs[slot] = dMs;
            }
          }
          if (talkingDates) {
            const tMs = talkingDates[i];
            if (Number.isFinite(tMs) && tMs > b.maxTalkingDateMs[slot]) {
              b.maxTalkingDateMs[slot] = tMs;
            }
          }
          if (chunkInputStatusIds) {
            const sid = chunkInputStatusIds[i];
            if (sid === 1) {
              b.inputStatusId[slot] = 1;
            } else if (sid >= 2 && chunkInputStatusTable) {
              const str = chunkInputStatusTable[sid];
              if (str) recordCustomerInputStatus(b, slot, str);
            }
          }
          const off = i * 31;
          b.dialed[slot] += packed[off];
          b.ans[slot] += packed[off + 1];
          b.s30[slot] += packed[off + 2];
          b.s30Plus[slot] += packed[off + 3];
          b.s45Plus[slot] += packed[off + 4];
          b.s80Plus[slot] += packed[off + 5];
          b.midnight[slot] += packed[off + 6];
          b.earlyMorning[slot] += packed[off + 7];
          b.morning[slot] += packed[off + 8];
          b.noon[slot] += packed[off + 9];
          b.afternoon[slot] += packed[off + 10];
          b.evening[slot] += packed[off + 11];
          b.night[slot] += packed[off + 12];
          b.notRequiredNow[slot] += packed[off + 13];
          b.disconnectedCall[slot] += packed[off + 14];
          b.neverCallAgain[slot] += packed[off + 15];
          b.outOfArea[slot] += packed[off + 16];
          b.notTargetedCustomer[slot] += packed[off + 17];
          b.recentDial[slot] += packed[off + 18];
          b.recentAns[slot] += packed[off + 19];
          b.recentMidnight[slot] += packed[off + 20];
          b.recentEarlyMorning[slot] += packed[off + 21];
          b.recentMorning[slot] += packed[off + 22];
          b.recentNoon[slot] += packed[off + 23];
          b.recentAfternoon[slot] += packed[off + 24];
          b.recentEvening[slot] += packed[off + 25];
          b.recentNight[slot] += packed[off + 26];
          b.recentS30[slot] += packed[off + 27];
          b.recentS30Plus[slot] += packed[off + 28];
          b.recentS45Plus[slot] += packed[off + 29];
          b.recentS80Plus[slot] += packed[off + 30];
          if (chunkTotalTalkSec) {
            b.totalTalkSec[slot] += chunkTotalTalkSec[i];
          }
          if (chunkRecentTotalTalkSec) {
            b.recentTotalTalkSec[slot] += chunkRecentTotalTalkSec[i];
          }
        }
        break;
      }

      case 'FINALIZE_CUSTOMER_MAPPING_STORE': {
        const b = streamingCustomerBuckets ?? createMutableCustomerBuckets(16);
        const rc = pendingRecentRangeConfig;
        const dupRows = streamingDuplicateState?.duplicateRows ?? 0;
        streamingCustomerBuckets = null;
        pendingRecentRangeConfig = null;
        streamingDuplicateState = null;
        finalizeCustomerStoreFromBuckets(b, {
          recentRangeConfig: rc,
          duplicateRows: dupRows,
        });
        break;
      }

      case 'LOAD_CUSTOMER_MAPPING_STORE': {
        finalizeCustomerStoreFromBuckets({
          count: msg.count,
          msisdnNums: new Float64Array(msg.msisdnNumsBuf),
          msisdnStrs: msg.msisdnStrs ?? [],
          dialed: new Uint32Array(msg.dialedBuf),
          ans: new Uint32Array(msg.ansBuf),
          s30: new Uint32Array(msg.s30Buf),
          s30Plus: new Uint32Array(msg.s30PlusBuf),
          s45Plus: new Uint32Array(msg.s45PlusBuf),
          s80Plus: new Uint32Array(msg.s80PlusBuf),
          midnight: new Uint32Array(msg.midnightBuf),
          earlyMorning: new Uint32Array(msg.earlyMorningBuf),
          morning: new Uint32Array(msg.morningBuf),
          noon: new Uint32Array(msg.noonBuf),
          afternoon: new Uint32Array(msg.afternoonBuf),
          evening: new Uint32Array(msg.eveningBuf),
          night: new Uint32Array(msg.nightBuf),
          notRequiredNow: new Uint32Array(msg.notRequiredNowBuf),
          disconnectedCall: new Uint32Array(msg.disconnectedCallBuf),
          neverCallAgain: new Uint32Array(msg.neverCallAgainBuf),
          outOfArea: new Uint32Array(msg.outOfAreaBuf),
          notTargetedCustomer: new Uint32Array(msg.notTargetedCustomerBuf),
          maxDateMs: msg.maxDateMsBuf ? new Float64Array(msg.maxDateMsBuf) : new Float64Array(msg.count),
          totalTalkSec: msg.totalTalkSecBuf ? new Float64Array(msg.totalTalkSecBuf) : new Float64Array(msg.count),
          recentTotalTalkSec: msg.recentTotalTalkSecBuf
            ? new Float64Array(msg.recentTotalTalkSecBuf)
            : new Float64Array(msg.count),
          monthBitmask: msg.monthBitmaskBuf ? new Uint32Array(msg.monthBitmaskBuf) : new Uint32Array(msg.count),
        });
        break;
      }

      case 'POOL_INSPECT_FILE': {
        const { taskId, id, file } = msg as { taskId: number; id: string; file: File };
        try {
          await inspectSingleFileWithProgress(id, file);
          const cachedIndex = combinerFileIndexCache.get(id);
          // Release heavy Excel dense sheet from worker memory after inspection so RAM stays bounded across 40 files
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(id);
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: true,
            cachedIndex,
          });
        } catch (err) {
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(id);
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: false,
            error: err instanceof Error ? err.message : 'Unable to read file',
          });
        }
        break;
      }

      case 'POOL_CUSTOMER_MAP_FILE': {
        const {
          taskId,
          fileId,
          fileIndex,
          file,
          cachedMeta,
          unifiedHeaders,
          baseColumns,
          applyRules,
          fileOverrides,
          wrapupMap,
          recentStartMs,
          recentEndMs,
          byteRangeStart,
          byteRangeEnd,
        } = msg as {
          taskId: number;
          fileId: string;
          fileIndex?: number;
          file: File;
          cachedMeta?: CachedCombinerFileIndex;
          unifiedHeaders: string[];
          baseColumns: ColumnConfig[];
          applyRules: boolean;
          fileOverrides?: Record<number, Record<number, string>>;
          wrapupMap?: WrapupMapping;
          recentStartMs?: number | null;
          recentEndMs?: number | null;
          byteRangeStart?: number;
          byteRangeEnd?: number;
        };

        try {
          const unifiedKeyMap = new Map<string, number>();
          unifiedHeaders.forEach((h, i) => {
            registerUnifiedHeaderKey(unifiedKeyMap, h, i);
          });

          const buckets = createMutableCustomerBuckets(32_768);
          const rowHashes: CustomerRowHashCollector = {
            seen: new ShardedHash64Set(1, 65_536),
            uniquePairs: [],
            duplicates: 0,
          };
          const rowsProcessed = await accumulateCustomerMappingSingleFile({
            fileId,
            fileIndex,
            file,
            cachedMeta,
            unifiedHeaders,
            unifiedKeyMap,
            baseColumns,
            applyRules,
            fileOverrides,
            wrapupMap,
            buckets,
            recentStartMs,
            recentEndMs,
            byteRangeStart,
            byteRangeEnd,
            rowHashes,
            onProgress: (bytesDone, rowsInFile, uniqueCount) => {
              self.postMessage({
                type: 'POOL_TASK_PROGRESS',
                taskId,
                bytesDone,
                rowsCount: rowsInFile,
                extraCount: uniqueCount,
              });
            },
          });
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);

          const c = buckets.count;
          const trimmedMsisdnNums = buckets.msisdnNums.slice(0, c);
          const trimmedDialDates = buckets.maxDialDateMs.slice(0, c);
          const trimmedTalkingDates = buckets.maxTalkingDateMs.slice(0, c);
          const trimmedTotalTalkSec = buckets.totalTalkSec.slice(0, c);
          const trimmedRecentTotalTalkSec = buckets.recentTotalTalkSec.slice(0, c);
          const overflowIndices: number[] = [];
          const overflowStrs: string[] = [];
          for (let i = 0; i < c; i++) {
            if (Number.isNaN(trimmedMsisdnNums[i])) {
              overflowIndices.push(i);
              overflowStrs.push(buckets.msisdnStrs[i] ?? '');
            }
          }

          const packed = new Uint32Array(c * 31);
          for (let i = 0; i < c; i++) {
            const off = i * 31;
            packed[off] = buckets.dialed[i];
            packed[off + 1] = buckets.ans[i];
            packed[off + 2] = buckets.s30[i];
            packed[off + 3] = buckets.s30Plus[i];
            packed[off + 4] = buckets.s45Plus[i];
            packed[off + 5] = buckets.s80Plus[i];
            packed[off + 6] = buckets.midnight[i];
            packed[off + 7] = buckets.earlyMorning[i];
            packed[off + 8] = buckets.morning[i];
            packed[off + 9] = buckets.noon[i];
            packed[off + 10] = buckets.afternoon[i];
            packed[off + 11] = buckets.evening[i];
            packed[off + 12] = buckets.night[i];
            packed[off + 13] = buckets.notRequiredNow[i];
            packed[off + 14] = buckets.disconnectedCall[i];
            packed[off + 15] = buckets.neverCallAgain[i];
            packed[off + 16] = buckets.outOfArea[i];
            packed[off + 17] = buckets.notTargetedCustomer[i];
            packed[off + 18] = buckets.recentDial[i];
            packed[off + 19] = buckets.recentAns[i];
            packed[off + 20] = buckets.recentMidnight[i];
            packed[off + 21] = buckets.recentEarlyMorning[i];
            packed[off + 22] = buckets.recentMorning[i];
            packed[off + 23] = buckets.recentNoon[i];
            packed[off + 24] = buckets.recentAfternoon[i];
            packed[off + 25] = buckets.recentEvening[i];
            packed[off + 26] = buckets.recentNight[i];
            packed[off + 27] = buckets.recentS30[i];
            packed[off + 28] = buckets.recentS30Plus[i];
            packed[off + 29] = buckets.recentS45Plus[i];
            packed[off + 30] = buckets.recentS80Plus[i];
          }

          const uniqueRowHashes = new Uint32Array(rowHashes.uniquePairs);
          const hasInputStatusData = buckets.inputStatusStrTable.length > 2;
          const trimmedInputStatusIds = hasInputStatusData
            ? buckets.inputStatusId.slice(0, c)
            : null;
          const transfers: Transferable[] = [
            trimmedMsisdnNums.buffer,
            packed.buffer,
            trimmedDialDates.buffer,
            trimmedTalkingDates.buffer,
            trimmedTotalTalkSec.buffer,
            trimmedRecentTotalTalkSec.buffer,
            uniqueRowHashes.buffer,
          ];
          if (trimmedInputStatusIds) {
            transfers.push(trimmedInputStatusIds.buffer);
          }

          self.postMessage(
            {
              type: 'POOL_TASK_DONE',
              taskId,
              ok: true,
              rowsProcessed,
              count: c,
              msisdnNumsBuf: trimmedMsisdnNums.buffer,
              overflowIndices,
              overflowStrs,
              packedBuf: packed.buffer,
              dialDatesBuf: trimmedDialDates.buffer,
              talkingDatesBuf: trimmedTalkingDates.buffer,
              totalTalkSecBuf: trimmedTotalTalkSec.buffer,
              recentTotalTalkSecBuf: trimmedRecentTotalTalkSec.buffer,
              minObservedDateMs: Number.isFinite(buckets.minObservedDateMs)
                ? buckets.minObservedDateMs
                : null,
              maxObservedDateMs: Number.isFinite(buckets.maxObservedDateMs)
                ? buckets.maxObservedDateMs
                : null,
              localDuplicates: rowHashes.duplicates,
              uniqueRowHashesBuf: uniqueRowHashes.buffer,
              inputStatusIdsBuf: trimmedInputStatusIds?.buffer,
              inputStatusTable: hasInputStatusData ? buckets.inputStatusStrTable : undefined,
            },
            transfers
          );
        } catch (err) {
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: false,
            error: err instanceof Error ? err.message : 'Customer mapping error',
          });
        }
        break;
      }

      case 'POOL_SCAN_ERRORS_FILE': {
        const {
          taskId,
          fileId,
          fileOrder,
          file,
          cachedMeta,
          unifiedHeaders,
          baseColumns,
          applyRules,
          globalStrategy,
          autoFix,
          fileOverrides,
          wrapupMap,
          maxDisplayErrors,
        } = msg;
        try {
          const unifiedKeyMap = new Map<string, number>();
          (unifiedHeaders as string[]).forEach((h, i) => {
            registerUnifiedHeaderKey(unifiedKeyMap, h, i);
          });

          const res = await scanErrorsForSingleFile({
            fileId,
            fileOrder,
            file,
            cachedMeta,
            unifiedHeaders,
            unifiedKeyMap,
            baseColumns,
            applyRules,
            globalStrategy,
            autoFix,
            fileOverrides,
            wrapupMap,
            maxDisplayErrors,
            onProgress: (bytesDone, rowsInFile, errInFile) => {
              self.postMessage({
                type: 'POOL_TASK_PROGRESS',
                taskId,
                bytesDone,
                rowsCount: rowsInFile,
                extraCount: errInFile,
              });
            },
          });
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: true,
            ...res,
          });
        } catch (err) {
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          const msg = err instanceof Error ? err.message : 'Error scan failed';
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: false,
            error: file?.name ? `[${file.name}] ${msg}` : msg,
          });
        }
        break;
      }

      case 'POOL_FIX_ALL_ERRORS_FILE': {
        const {
          taskId,
          fileId,
          fileOrder,
          file,
          cachedMeta,
          unifiedHeaders,
          baseColumns,
          applyRules,
          globalStrategy,
          fileOverrides,
          wrapupMap,
          maxDisplayErrors,
        } = msg;
        try {
          const unifiedKeyMap = new Map<string, number>();
          (unifiedHeaders as string[]).forEach((h, i) => {
            registerUnifiedHeaderKey(unifiedKeyMap, h, i);
          });

          const res = await fixErrorsForSingleFile({
            fileId,
            fileOrder,
            file,
            cachedMeta,
            unifiedHeaders,
            unifiedKeyMap,
            baseColumns,
            applyRules,
            globalStrategy,
            fileOverrides,
            wrapupMap,
            maxDisplayErrors,
            onProgress: (bytesDone, rowsInFile, fixedCells) => {
              self.postMessage({
                type: 'POOL_TASK_PROGRESS',
                taskId,
                bytesDone,
                rowsCount: rowsInFile,
                extraCount: fixedCells,
              });
            },
          });
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: true,
            ...res,
          });
        } catch (err) {
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          const errMsg = err instanceof Error ? err.message : 'Fix all errors failed';
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: false,
            error: file?.name ? `[${file.name}] ${errMsg}` : errMsg,
          });
        }
        break;
      }

      case 'POOL_WRAPUP_FILE': {
        const {
          taskId,
          fileId,
          file,
          cachedMeta,
          unifiedHeaders,
          unifiedWrapIdx,
          unifiedTalkIdx,
          unifiedMsisdnIdx,
          applyRules,
          fileOverrides,
        } = msg;
        try {
          const unifiedKeyMap = new Map<string, number>();
          (unifiedHeaders as string[]).forEach((h, i) => {
            registerUnifiedHeaderKey(unifiedKeyMap, h, i);
          });

          const res = await scanWrapupsForSingleFile({
            fileId,
            file,
            cachedMeta,
            unifiedKeyMap,
            unifiedWrapIdx,
            unifiedTalkIdx,
            unifiedMsisdnIdx,
            applyRules,
            fileOverrides,
            onProgress: (bytesDone, rowsInFile) => {
              self.postMessage({
                type: 'POOL_TASK_PROGRESS',
                taskId,
                bytesDone,
                rowsCount: rowsInFile,
              });
            },
          });
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: true,
            totalRows: res.totalRows,
            entries: Array.from(res.counts.entries()),
          });
        } catch (err) {
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: false,
            error: err instanceof Error ? err.message : 'Wrap-up scan failed',
          });
        }
        break;
      }

      case 'POOL_FORMAT_CSV_FILE': {
        const {
          taskId,
          fileId,
          file,
          cachedMeta,
          unifiedHeaders,
          baseColumns,
          overrideColumns,
          applyRules,
          globalStrategy,
          autoFix,
          fileOverrides,
          wrapupMap,
          byteRangeStart,
          byteRangeEnd,
          bucketMode,
        } = msg as {
          taskId: number;
          fileId: string;
          file: File;
          cachedMeta?: CachedCombinerFileIndex;
          unifiedHeaders: string[];
          baseColumns: ColumnConfig[];
          overrideColumns?: ColumnConfig[];
          applyRules: boolean;
          globalStrategy: ErrorHandlingStrategy;
          autoFix?: CombinedAutoFixOptions;
          fileOverrides?: Record<number, Record<number, string>>;
          wrapupMap?: WrapupMapping;
          byteRangeStart?: number;
          byteRangeEnd?: number;
          bucketMode?: boolean;
        };
        try {
          if (cachedMeta) combinerFileIndexCache.set(fileId, cachedMeta);
          const hasOverrideColumns = Boolean(overrideColumns && overrideColumns.length > 0);
          const unifiedKeyMap = new Map<string, number>();
          if (!hasOverrideColumns) {
            unifiedHeaders.forEach((h, i) => {
              registerUnifiedHeaderKey(unifiedKeyMap, h, i);
            });
          }

          const totalColCount = hasOverrideColumns ? overrideColumns!.length : unifiedHeaders.length;
          const unifiedMsisdnIdx = hasOverrideColumns ? -1 : findMsisdnColIndex(unifiedHeaders);
          const { dtColIndex, dateColIndex } = hasOverrideColumns
            ? { dtColIndex: -1, dateColIndex: -1 }
            : findCombinerDateTimeCols(unifiedHeaders);
          const hasFileOverrides = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);
          const outDisplay = new Array<string>(totalColCount);
          const encoder = new TextEncoder();
          const chunks: Uint8Array[] = [];
          let csvBuf: string[] = [];
          let fileRowsCombined = 0;
          let lastEmit = performance.now();

          interface PoolBucketState {
            parts: Uint8Array[];
            cur: Uint8Array;
            view: DataView;
            off: number;
          }
          const POOL_BUCKET_CAP = 256 * 1024;
          const poolBuckets = bucketMode ? new Map<number, PoolBucketState>() : null;
          let minTs = Infinity;
          let maxTs = -Infinity;

          const pushFormattedRow = (
            rowIndex: number,
            alignedRaw: string[],
            fileCols: ColumnConfig[],
            fileTimeCtx: TimeRuleContext | null,
            hasMsisdnCol: boolean
          ) => {
            const ov = hasFileOverrides ? fileOverrides![rowIndex] : undefined;
            const aligned = ov ? applyRowOverride(alignedRaw, ov) : alignedRaw;
            if (!hasOverrideColumns && hasMsisdnCol && unifiedMsisdnIdx >= 0 && !isValidMsisdn(aligned[unifiedMsisdnIdx])) {
              return;
            }
            let line: string;
            if (applyRules) {
              evaluateRowToDisplayArray(
                aligned,
                fileCols,
                globalStrategy,
                fileTimeCtx,
                outDisplay,
                wrapupMap,
                autoFix,
                ov
              );
              line = escapeCsvCell(outDisplay[0] ?? '');
              for (let c = 1; c < fileCols.length; c++) {
                line += ',' + escapeCsvCell(outDisplay[c]);
              }
            } else {
              line = escapeCsvCell(aligned[0] ?? '');
              for (let c = 1; c < totalColCount; c++) {
                line += ',' + escapeCsvCell(aligned[c] ?? '');
              }
            }

            if (poolBuckets) {
              const cellsForTs = applyRules ? outDisplay : aligned;
              let tsMs = extractRowTimestampMs(cellsForTs, dtColIndex, dateColIndex, fileTimeCtx);
              if (!Number.isFinite(tsMs) && applyRules) {
                tsMs = extractRowTimestampMs(aligned, dtColIndex, dateColIndex, fileTimeCtx);
              }
              if (Number.isFinite(tsMs)) {
                if (tsMs < minTs) minTs = tsMs;
                if (tsMs > maxTs) maxTs = tsMs;
              }
              const lineBytes = encoder.encode(line);
              const recLen = 16 + lineBytes.byteLength;
              const bKey = getChronoBucketKey(tsMs);
              let st = poolBuckets.get(bKey);
              if (!st) {
                const cap = Math.max(POOL_BUCKET_CAP, recLen);
                const cur = new Uint8Array(cap);
                st = { parts: [], cur, view: new DataView(cur.buffer), off: 0 };
                poolBuckets.set(bKey, st);
              } else if (st.off + recLen > st.cur.byteLength) {
                if (st.off > 0) st.parts.push(st.cur.slice(0, st.off));
                const cap = Math.max(POOL_BUCKET_CAP, recLen);
                st.cur = new Uint8Array(cap);
                st.view = new DataView(st.cur.buffer);
                st.off = 0;
              }
              st.view.setFloat64(st.off, tsMs, true);
              st.view.setUint32(st.off + 8, fileRowsCombined >>> 0, true);
              st.view.setUint32(st.off + 12, lineBytes.byteLength >>> 0, true);
              st.cur.set(lineBytes, st.off + 16);
              st.off += recLen;
            } else {
              csvBuf.push(line);
              if (csvBuf.length >= 65_536) {
                chunks.push(encoder.encode(csvBuf.join('\r\n') + '\r\n'));
                csvBuf = [];
              }
            }
            fileRowsCombined++;
          };

          const isCsv = file.name.toLowerCase().endsWith('.csv');
          if (isCsv) {
            const csvMeta = await getCombinerCsvMetaFast(fileId, file);
            const fileHeaders = csvMeta.headers;
            const delimiter = csvMeta.delimiter;
            const fileMsisdnCol = csvMeta.msisdnColIndex;
            const hasMsisdnCol = fileMsisdnCol >= 0;

            let fileColumns: ColumnConfig[];
            let fileTimeCtx: TimeRuleContext | null;
            let fileColToUnified: number[] | null = null;
            if (hasOverrideColumns) {
              fileColumns = overrideColumns!;
              fileTimeCtx = buildTimeRuleContext(fileColumns);
            } else {
              fileColToUnified = fileHeaders.map(
                (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
              );
              const built = buildPerFileColumnsAndContext(
                baseColumns,
                unifiedHeaders,
                file.name,
                fileColToUnified,
                csvMeta.sampleRows
              );
              fileColumns = built.fileColumns;
              fileTimeCtx = built.fileTimeCtx;
            }

            const decoder = new TextDecoder('utf-8');
            const rangeStart = Math.max(
              csvMeta.headerEndByte,
              byteRangeStart ?? csvMeta.headerEndByte
            );
            const rangeEnd = Math.min(file.size, byteRangeEnd ?? file.size);
            const totalRangeBytes = Math.max(1, rangeEnd - rangeStart);
            const isByteSliced = byteRangeStart !== undefined || byteRangeEnd !== undefined;

            const fileColCount = fileHeaders.length;
            const srcScratch = new Array<string>(fileColCount);
            const aligned = new Array<string>(totalColCount);

            const handleRange = (text: string, lineStart: number, lineEnd: number, curIdx: number) => {
              let trimmedEnd = lineEnd;
              if (trimmedEnd > lineStart && text.charCodeAt(trimmedEnd - 1) === 13) trimmedEnd--;
              if (trimmedEnd <= lineStart) return;
              splitCsvLineRangeInto(text, lineStart, trimmedEnd, delimiter, fileColCount, srcScratch);
              if (hasMsisdnCol && !hasFileOverrides && !isValidMsisdn(srcScratch[fileMsisdnCol])) {
                return;
              }
              if (hasOverrideColumns) {
                pushFormattedRow(curIdx, srcScratch, fileColumns, fileTimeCtx, hasMsisdnCol);
                return;
              }
              for (let i = 0; i < totalColCount; i++) aligned[i] = '';
              for (let c = 0; c < fileColToUnified!.length; c++) {
                const targetIdx = fileColToUnified![c];
                if (targetIdx >= 0) aligned[targetIdx] = srcScratch[c] ?? '';
              }
              pushFormattedRow(curIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
            };

            let readCursor = rangeStart;
            let skipDone = false;
            if (isByteSliced && rangeStart > csvMeta.headerEndByte && rangeStart < rangeEnd) {
              const prevByteArr = new Uint8Array(
                await file.slice(rangeStart - 1, rangeStart).arrayBuffer()
              );
              if (prevByteArr.length > 0 && prevByteArr[0] !== 10) {
                let skipOffset = rangeStart;
                let foundNl = -1;
                while (skipOffset < rangeEnd) {
                  const probeEnd = Math.min(rangeEnd, skipOffset + 65_536);
                  const probe = new Uint8Array(await file.slice(skipOffset, probeEnd).arrayBuffer());
                  const nl = probe.indexOf(10);
                  if (nl !== -1) {
                    foundNl = skipOffset + nl + 1;
                    break;
                  }
                  skipOffset = probeEnd;
                }
                if (foundNl === -1) {
                  skipDone = true;
                } else {
                  readCursor = foundNl;
                }
              }
            }

            if (!skipDone && readCursor < rangeEnd) {
              let leftover = '';
              let rowIndex = 0;
              const CHUNK = 24 * 1024 * 1024;

              while (readCursor < rangeEnd) {
                const end = Math.min(rangeEnd, readCursor + CHUNK);
                const buf = await file.slice(readCursor, end).arrayBuffer();
                const isLastInRange = end >= rangeEnd;
                const text =
                  leftover + decoder.decode(buf, { stream: !isLastInRange || (isByteSliced && rangeEnd < file.size) });
                let pos = 0;
                while (pos < text.length) {
                  const nl = text.indexOf('\n', pos);
                  if (nl === -1) break;
                  handleRange(text, pos, nl, rowIndex++);
                  pos = nl + 1;
                }
                leftover = text.slice(pos);
                readCursor = end;
                const now = performance.now();
                if (now - lastEmit > 120) {
                  self.postMessage({
                    type: 'POOL_TASK_PROGRESS',
                    taskId,
                    bytesDone: Math.min(totalRangeBytes, Math.max(0, readCursor - rangeStart)),
                    rowsCount: fileRowsCombined,
                  });
                  lastEmit = now;
                }
              }

              if (leftover.length > 0) {
                if (isByteSliced && rangeEnd < file.size) {
                  let lookOffset = rangeEnd;
                  const tailParts = [leftover];
                  while (lookOffset < file.size) {
                    const lookEnd = Math.min(file.size, lookOffset + 65_536);
                    const lookBuf = await file.slice(lookOffset, lookEnd).arrayBuffer();
                    const lookText = decoder.decode(lookBuf, { stream: lookEnd < file.size });
                    const nl = lookText.indexOf('\n');
                    if (nl !== -1) {
                      tailParts.push(lookText.slice(0, nl));
                      break;
                    }
                    tailParts.push(lookText);
                    lookOffset = lookEnd;
                  }
                  const fullTail = tailParts.join('');
                  handleRange(fullTail, 0, fullTail.length, rowIndex++);
                } else {
                  handleRange(leftover, 0, leftover.length, rowIndex++);
                }
              }
            }
          } else {
            self.postMessage({
              type: 'POOL_TASK_PROGRESS',
              taskId,
              bytesDone: Math.round(file.size * 0.2),
              rowsCount: 0,
            });
            const ex = await ensureExcelLoadedForCombinerPreview(fileId, file);
            if (ex.colCount > 0 && ex.rawRowCount > 0) {
              const fileHeaders = ex.headers;
              const fileColToUnified = fileHeaders.map(
                (h) => unifiedKeyMap.get(normKey(h) || h.toLowerCase()) ?? -1
              );
              const hasMsisdnCol = ex.msisdnColIndex >= 0;
              const excelSamples: string[][] = [];
              const cachedIdx = combinerFileIndexCache.get(fileId);
              if (cachedIdx && cachedIdx.sampleRows.length > 0) {
                for (let i = 0; i < cachedIdx.sampleRows.length && i < 120; i++) {
                  excelSamples.push(cachedIdx.sampleRows[i]);
                }
              } else {
                for (let r = 0; r < ex.rawRowCount && excelSamples.length < 120; r++) {
                  const sRow = ex.dense[ex.startRow + r];
                  if (!sRow) continue;
                  const rowArr: string[] = new Array(ex.colCount);
                  for (let c = 0; c < ex.colCount; c++) rowArr[c] = cellToRawString(sRow[ex.startCol + c]);
                  excelSamples.push(rowArr);
                }
              }
              const { fileColumns, fileTimeCtx } = buildPerFileColumnsAndContext(
                baseColumns,
                unifiedHeaders,
                file.name,
                fileColToUnified,
                excelSamples
              );
              const aligned = new Array<string>(totalColCount);
              const useFastValidList = Boolean(ex.validRowIndices && !hasFileOverrides);
              const iterTotal = useFastValidList ? ex.validRowIndices!.length : ex.rawRowCount;

              for (let i = 0; i < iterTotal; i++) {
                const physIdx = useFastValidList ? ex.validRowIndices![i] : i;
                const srcRow = ex.dense[ex.startRow + physIdx];
                if (!srcRow) continue;
                for (let k = 0; k < totalColCount; k++) aligned[k] = '';
                let nonEmpty = false;
                for (let c = 0; c < ex.colCount; c++) {
                  const targetIdx = fileColToUnified[c];
                  if (targetIdx >= 0) {
                    const v = cellToRawString(srcRow[ex.startCol + c]);
                    if (v !== '') nonEmpty = true;
                    aligned[targetIdx] = v;
                  }
                }
                if (nonEmpty) {
                  pushFormattedRow(physIdx, aligned, fileColumns, fileTimeCtx, hasMsisdnCol);
                }
                if ((i & 32767) === 0) {
                  const now = performance.now();
                  if (now - lastEmit > 120) {
                    self.postMessage({
                      type: 'POOL_TASK_PROGRESS',
                      taskId,
                      bytesDone: Math.round(file.size * (0.25 + 0.75 * ((i + 1) / Math.max(1, iterTotal)))),
                      rowsCount: fileRowsCombined,
                    });
                    lastEmit = now;
                  }
                }
              }
            }
          }

          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);

          if (poolBuckets) {
            const bucketChunks: { key: number; buffer: ArrayBuffer }[] = [];
            const transferBuffers: ArrayBuffer[] = [];
            for (const [bKey, st] of poolBuckets.entries()) {
              let totalLen = st.off;
              for (let p = 0; p < st.parts.length; p++) totalLen += st.parts[p].byteLength;
              if (totalLen === 0) continue;
              const merged = new Uint8Array(totalLen);
              let writeAt = 0;
              for (let p = 0; p < st.parts.length; p++) {
                merged.set(st.parts[p], writeAt);
                writeAt += st.parts[p].byteLength;
              }
              if (st.off > 0) merged.set(st.cur.subarray(0, st.off), writeAt);
              const ab = merged.buffer as ArrayBuffer;
              bucketChunks.push({ key: bKey, buffer: ab });
              transferBuffers.push(ab);
            }
            poolBuckets.clear();
            self.postMessage(
              {
                type: 'POOL_TASK_DONE',
                taskId,
                ok: true,
                rowsCombined: fileRowsCombined,
                bucketChunks,
                minTs: Number.isFinite(minTs) ? minTs : null,
                maxTs: Number.isFinite(maxTs) ? maxTs : null,
              },
              transferBuffers
            );
          } else {
            if (csvBuf.length > 0) {
              chunks.push(encoder.encode(csvBuf.join('\r\n') + '\r\n'));
              csvBuf = [];
            }
            const chunkBuffers = chunks.map((u) => u.buffer as ArrayBuffer);
            self.postMessage(
              {
                type: 'POOL_TASK_DONE',
                taskId,
                ok: true,
                rowsCombined: fileRowsCombined,
                chunkBuffers,
              },
              chunkBuffers
            );
          }
        } catch (err) {
          lastExcelCombinerCache = null;
          combinerFileIndexCache.delete(fileId);
          const msg = err instanceof Error ? err.message : 'Combine formatting error';
          self.postMessage({
            type: 'POOL_TASK_DONE',
            taskId,
            ok: false,
            error: file?.name ? `[${file.name}] ${msg}` : msg,
          });
        }
        break;
      }

      case 'INSPECT_FILES': {
        const items: { id: string; file: File }[] = msg.items;
        let successCount = 0;
        let errorCount = 0;
        let totalRows = 0;
        for (const item of items) {
          try {
            const info = await inspectSingleFileWithProgress(item.id, item.file);
            successCount++;
            totalRows += info.rowCount;
          } catch (err) {
            errorCount++;
            self.postMessage({
              type: 'FILE_INSPECT_PROGRESS',
              id: item.id,
              status: 'error',
              progress: 100,
              error: err instanceof Error ? err.message : 'Unable to read file',
            });
          }
        }
        self.postMessage({
          type: 'ALL_FILES_INSPECTED',
          totalFiles: items.length,
          successCount,
          errorCount,
          totalRows,
        });
        break;
      }

      case 'GET_COMBINER_PREVIEW_PAGE': {
        await getCombinerPreviewPage({
          requestId: msg.requestId,
          mode: msg.mode,
          targetFileId: msg.targetFileId,
          files: msg.files,
          start: msg.start,
          count: msg.count,
          search: msg.search ?? '',
          columnFilters: msg.columnFilters,
          applyRules: Boolean(msg.applyRules),
          globalStrategy: msg.globalStrategy ?? 'keep',
          overrides: msg.overrides,
          wrapupMap: msg.wrapupMap,
          customColumns: msg.customColumns,
          autoFix: msg.autoFix,
        });
        break;
      }

      case 'GET_COMBINER_COLUMN_UNIQUE_VALUES': {
        await getCombinerColumnUniqueValues({
          requestId: msg.requestId,
          colIdx: msg.colIdx,
          files: msg.files ?? [],
          applyRules: Boolean(msg.applyRules),
          globalStrategy: msg.globalStrategy ?? 'keep',
          overrides: msg.overrides,
          wrapupMap: msg.wrapupMap,
          autoFix: msg.autoFix,
        });
        break;
      }

      case 'PRECOMPUTE_ALL_EXPORT_ARTIFACTS': {
        if (Array.isArray(msg.files) && msg.files.length > 0) {
          await computeWrapupDispositionCounts({
            files: msg.files,
            applyRules: Boolean(msg.applyRules),
            overrides: msg.overrides,
            wrapupMap: msg.wrapupMap,
            key: 'dispositionWise',
            phasePrefix: 'Precomputing dispositions',
          });
        }
        break;
      }

      case 'GET_REFERENCE_PREVIEW_PAGE': {
        await getReferencePreviewPage({
          requestId: msg.requestId,
          role: msg.role as ReferenceFileRole,
          start: msg.start,
          count: msg.count,
          search: msg.search ?? '',
        });
        break;
      }

      case 'REMOVE_COMBINER_FILE': {
        combinerFileIndexCache.delete(msg.id);
        if (lastExcelCombinerCache?.id === msg.id) {
          lastExcelCombinerCache = null;
        }
        combinedPreviewPlanCache = null;
        combinerColUniqueValuesCache = null;
        customerMappingCache = null;
        allOutputPrecomputedCache = null;
        wrapupDispositionCache = null;
        outOfAreaNeverCallCache = null;
        streamingCustomerBuckets = null;
        break;
      }

      case 'CLEAR_COMBINER_CACHE': {
        combinerFileIndexCache.clear();
        lastExcelCombinerCache = null;
        combinedPreviewPlanCache = null;
        combinerColUniqueValuesCache = null;
        customerMappingCache = null;
        allOutputPrecomputedCache = null;
        wrapupDispositionCache = null;
        outOfAreaNeverCallCache = null;
        streamingCustomerBuckets = null;
        break;
      }

      case 'INVALIDATE_COMBINER_DERIVED_CACHE': {
        combinedPreviewPlanCache = null;
        combinerColUniqueValuesCache = null;
        customerMappingCache = null;
        allOutputPrecomputedCache = null;
        wrapupDispositionCache = null;
        outOfAreaNeverCallCache = null;
        streamingCustomerBuckets = null;
        break;
      }

      case 'BUILD_CUSTOMER_MAPPING': {
        await buildCustomerMapping(
          msg.files,
          Boolean(msg.applyRules),
          msg.overrides,
          msg.wrapupMap
        );
        break;
      }

      case 'GET_CUSTOMER_MAPPING_PAGE': {
        getCustomerMappingPage({
          requestId: msg.requestId,
          start: msg.start,
          count: msg.count,
          search: msg.search ?? '',
          sortBy: msg.sortBy ?? 'finalLeadMapping',
          sortDir: msg.sortDir ?? 'asc',
          sheetIndex: msg.sheetIndex,
          leadSourceFilter: msg.leadSourceFilter,
          columnFilters: msg.columnFilters,
        });
        break;
      }

      case 'GET_CUSTOMER_MAPPING_COL_UNIQUE_VALUES': {
        getCustomerMappingColUniqueValues({
          header: String(msg.header ?? ''),
          search: msg.search ?? '',
          leadSourceFilter: msg.leadSourceFilter,
          columnFilters: msg.columnFilters,
        });
        break;
      }

      case 'EXPORT_CUSTOMER_MAPPING': {
        await exportCustomerMapping(
          msg.format,
          msg.fileName,
          Boolean(msg.includeBom),
          msg.fileHandle,
          msg.sheetIndex,
          {
            search: msg.search,
            sortBy: msg.sortBy,
            sortDir: msg.sortDir,
            leadSourceFilter: msg.leadSourceFilter,
            columnFilters: msg.columnFilters,
            expectedTotalRows: msg.expectedTotalRows,
          }
        );
        break;
      }

      case 'GET_CUSTOMER_STATUS_LOOKUP': {
        const payload = buildSharedCustomerStatusLookupPayload();
        self.postMessage({
          type: 'CUSTOMER_STATUS_LOOKUP_READY',
          requestId: msg.requestId,
          ...payload,
        });
        break;
      }

      case 'LOAD_ORDERED_CUSTOMER_FILE': {
        try {
          await loadReferenceFile('ordered', msg.file);
        } catch (err) {
          self.postMessage({
            type: 'REFERENCE_FILE_ERROR',
            role: 'ordered',
            message: formatReferenceReadError(msg.file?.name || 'Ordered Customer', err),
          });
        }
        break;
      }

      case 'CLEAR_ORDERED_CUSTOMER_FILE': {
        clearReferenceFile('ordered');
        break;
      }

      case 'LOAD_REFERENCE_FILE': {
        const refRole = msg.role as ReferenceFileRole;
        try {
          await loadReferenceFile(refRole, msg.file);
        } catch (err) {
          self.postMessage({
            type: 'REFERENCE_FILE_ERROR',
            role: refRole,
            message: formatReferenceReadError(msg.file?.name || refRole, err),
          });
        }
        break;
      }

      case 'CLEAR_REFERENCE_FILE': {
        clearReferenceFile(msg.role as ReferenceFileRole);
        break;
      }

      case 'SET_LEAD_STATUS_MAPPING': {
        try {
          activeCustomLeadStatusMap = (msg.mapping as LeadStatusMapping) ?? {};
          clearLeadStatusResolveCache();
          allOutputPrecomputedCache = null;
          if (customerMappingCache) {
            syncOrderedStatsOnStore(customerMappingCache);
          }
          const uniqueLeadStatuses = collectUniqueLeadStatuses();
          self.postMessage({
            type: 'LEAD_STATUS_MAPPING_UPDATED',
            stats: customerMappingCache?.stats ?? null,
            uniqueLeadStatuses,
          });
        } catch (err) {
          self.postMessage({
            type: 'LEAD_STATUS_MAPPING_ERROR',
            message:
              err instanceof Error && err.message
                ? err.message
                : 'Failed to apply lead status mapping.',
          });
        }
        break;
      }

      case 'EXPORT_ALL_OUTPUT_WORKBOOK': {
        try {
          const name = msg.name as 'all_output_data' | 'dnd';
          const blob = name === 'dnd' ? await buildDndWorkbook() : await buildAllOutputDataWorkbook();
          const fileName = `${name}.xlsx`;
          self.postMessage({
            type: 'ALL_EXPORT_WORKBOOK_READY',
            name,
            blob,
            fileName,
          });
        } catch (err) {
          self.postMessage({
            type: 'ALL_EXPORT_FILES_ERROR',
            key: msg.name,
            message: err instanceof Error ? err.message : 'Failed to export workbook.',
          });
        }
        break;
      }

      case 'CANCEL_ALL_EXPORT': {
        activeExportAbortSignal.aborted = true;
        break;
      }

      case 'EXPORT_ALL_FILES_ITEM': {
        activeExportAbortSignal = { aborted: false };
        try {
          await exportAllFilesItem({
            key: msg.key as AllExportFileKey,
            format: (msg.format as ExportFormat) ?? 'xlsx',
            files: (msg.files as CombinerFileInput[]) ?? [],
            applyRules: Boolean(msg.applyRules),
            globalStrategy: msg.globalStrategy as ErrorHandlingStrategy | undefined,
            overrides: msg.overrides as RowOverrideMap | undefined,
            wrapupMap: msg.wrapupMap as WrapupMapping | undefined,
            customColumns: msg.customColumns as ColumnConfig[] | undefined,
            autoFix: msg.autoFix as CombinedAutoFixOptions | undefined,
          });
        } catch (err) {
          if (err instanceof DOMException && err.name === 'AbortError') {
            self.postMessage({
              type: 'ALL_EXPORT_FILES_CANCELLED',
              key: msg.key as AllExportFileKey,
            });
          } else {
            self.postMessage({
              type: 'ALL_EXPORT_FILES_ERROR',
              key: msg.key as AllExportFileKey,
              message:
                err instanceof Error && err.message
                  ? err.message
                  : 'Failed to export requested file.',
            });
          }
        }
        break;
      }

      case 'PREVIEW_ALL_FILES_ITEM': {
        try {
          await previewAllFilesItem({
            key: msg.key as AllExportFileKey,
            files: (msg.files as CombinerFileInput[]) ?? [],
            applyRules: Boolean(msg.applyRules),
            globalStrategy: msg.globalStrategy as ErrorHandlingStrategy | undefined,
            overrides: msg.overrides as RowOverrideMap | undefined,
            wrapupMap: msg.wrapupMap as WrapupMapping | undefined,
            customColumns: msg.customColumns as ColumnConfig[] | undefined,
            autoFix: msg.autoFix as CombinedAutoFixOptions | undefined,
            page: typeof msg.page === 'number' ? msg.page : 1,
            pageSize: typeof msg.pageSize === 'number' ? msg.pageSize : 200,
            sheetName: typeof msg.sheetName === 'string' ? msg.sheetName : undefined,
          });
        } catch (err) {
          self.postMessage({
            type: 'ALL_EXPORT_FILES_ERROR',
            key: msg.key as AllExportFileKey,
            message:
              err instanceof Error && err.message
                ? err.message
                : 'Failed to load preview for requested file.',
          });
        }
        break;
      }

      case 'SCAN_COMBINED_ERRORS': {
        await scanCombinedErrors(
          msg.files,
          msg.applyRules,
          msg.globalStrategy,
          msg.overrides,
          msg.wrapupMap,
          msg.customColumns,
          msg.autoFix
        );
        break;
      }

      case 'FIX_ALL_COMBINED_ERRORS': {
        await fixCombinedErrors(
          msg.files,
          msg.applyRules,
          msg.globalStrategy,
          msg.overrides,
          msg.wrapupMap,
          msg.customColumns
        );
        break;
      }

      case 'COMBINE_FILES': {
        await combineMultipleFiles(
          msg.files,
          msg.format,
          msg.fileName,
          msg.includeBom,
          msg.applyRules,
          msg.globalStrategy,
          msg.overrides,
          msg.fileHandle,
          msg.wrapupMap,
          msg.customColumns,
          msg.autoFix
        );
        break;
      }

      case 'RESET': {
        csvCountSessionId++;
        activeSingleErrorScanId++;
        sourceMode = 'none';
        csvFile = null;
        csvMsisdnColIndex = -1;
        csvRowCheckpoints = [];
        csvCheckpointPhysicalRows = [0];
        csvTotalRows = 0;
        excelWorkbook = null;
        excelDenseData = [];
        excelRowCount = 0;
        excelColCount = 0;
        excelMsisdnColIndex = -1;
        excelValidRowIndices = null;
        sampleMatrix = [];
        currentHeaders = [];
        currentMeta = null;
        combinedPreviewPlanCache = null;
        referencePreviewCache.ordered = null;
        referencePreviewCache.mainCohort = null;
        referencePreviewCache.allCityCold = null;
        referencePreviewCache.metabaseDnd = null;
        referencePreviewCache.kamTagged = null;
        referencePreviewCache.manualExclude = null;
        referencePreviewCache.only_telesales_and_kam_order = null;
        streamingCustomerBuckets = null;
        break;
      }
    }
  } catch (err) {
    self.postMessage({
      type: 'ERROR',
      message: err instanceof Error ? err.message : 'Unexpected processing error.',
    });
  }
};
