import { extractDateOnly, pad2, parseDatePartsSmart } from './dateOnly';
import {
  escapeCsvCell,
  normalizeHeaderKey,
  parseDurationToSeconds,
} from './formatters';

export type TsColumnFormat =
  | 'str'
  | 'int'
  | 'number'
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

export interface DiscoveredTsFile {
  id: string;
  file: File;
  fileName: string;
  relativePath: string;
  parsedDate: string | null; // YYYY-MM-DD
  dateLabel: string | null;
  matchedPattern: boolean;
  inRange: boolean;
  size: number;
  ext: 'xlsx' | 'xls' | 'csv';
}

export interface CombinedSheetData {
  name: string;
  normalizedKey: string;
  headers: string[];
  rows: string[][];
  sourceFileCount: number;
  sourceFileNames: string[];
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
  status: 'pending' | 'processing' | 'done' | 'error';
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
  finalcustomerstatus: 'str',
  callstatus: 'str',
  talktimetosec: 'int',
  shift: 'str',
  team: 'str',
  date: 'date',
  datetime: 'datetime64',
  skillname: 'str',
  agentid: 'int',
  agentname: 'str',
  msisdn: 'int',
  ringtime: 'duration',
  ringtimehis: 'duration',
  ringtimehms: 'duration',
  talktime: 'duration',
  talktimehis: 'duration',
  talktimehms: 'duration',
  talktimemapping: 'str',
  timeperiod: 'str',
  status: 'str',
  disposition: 'str',
  pdstatus: 'str',
};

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
      'date',
      'datetime64',
      'duration',
      'currency',
      'boolean',
    ]);
    for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
      if (typeof v === 'string' && valid.has(v as TsColumnFormat)) {
        base[normalizeHeaderKey(k)] = v as TsColumnFormat;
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

const MONTH_NAME_MAP: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

const FULL_MONTH_LABELS = [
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

// Matches e.g.:
//   Telesales_Call_Details_31-December-2026.xlsx
//   telesales_call_details_31-Dec-2026.xlsx
//   Telesales Call Details 05_Jan_2026.csv
const TS_CALL_DETAILS_FILE_RE =
  /telesales[\s_-]+call[\s_-]+details[\s_-]+(\d{1,2})[\s_-]+([a-zA-Z]+)[\s_-]+(\d{4})/i;

export function parseTsCallDetailsFileDate(fileName: string): {
  isoDate: string;
  dateLabel: string;
} | null {
  const base = fileName.replace(/\.(xlsx|xls|csv)$/i, '');
  const match = base.match(TS_CALL_DETAILS_FILE_RE);
  if (!match) return null;

  const day = Number(match[1]);
  const monthIdx = MONTH_NAME_MAP[match[2].toLowerCase()];
  const year = Number(match[3]);

  if (!monthIdx || !Number.isInteger(day) || day < 1 || day > 31 || year < 1900 || year > 2200) {
    return null;
  }

  const check = new Date(Date.UTC(year, monthIdx - 1, day));
  if (
    check.getUTCFullYear() !== year ||
    check.getUTCMonth() !== monthIdx - 1 ||
    check.getUTCDate() !== day
  ) {
    return null;
  }

  const isoDate = `${year}-${pad2(monthIdx)}-${pad2(day)}`;
  const dateLabel = `${pad2(day)}-${FULL_MONTH_LABELS[monthIdx - 1]}-${year}`;
  return { isoDate, dateLabel };
}

export function discoverTsCallDetailsFiles(
  fileList: File[],
  startDate: string,
  endDate: string
): DiscoveredTsFile[] {
  const normStart = startDate.trim();
  const normEnd = endDate.trim();
  const hasRangeOrder = normStart && normEnd && normStart <= normEnd;
  const effStart = hasRangeOrder ? normStart : normStart && !normEnd ? normStart : normEnd || normStart;
  const effEnd = hasRangeOrder ? normEnd : normEnd && !normStart ? normEnd : normStart || normEnd;

  const discovered: DiscoveredTsFile[] = [];

  for (let i = 0; i < fileList.length; i++) {
    const file = fileList[i];
    if (!file || file.name.startsWith('~$')) continue;
    const lower = file.name.toLowerCase();
    const extMatch = lower.match(/\.(xlsx|xls|csv)$/);
    if (!extMatch) continue;
    const ext = extMatch[1] as 'xlsx' | 'xls' | 'csv';
    const rel = (
      (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name
    ).replace(/\\/g, '/');

    const parsed = parseTsCallDetailsFileDate(file.name);
    const matchedPattern = parsed !== null;
    const parsedDate = parsed?.isoDate ?? null;

    let inRange = false;
    if (matchedPattern && parsedDate) {
      const afterStart = !effStart || parsedDate >= effStart;
      const beforeEnd = !effEnd || parsedDate <= effEnd;
      inRange = afterStart && beforeEnd;
    }

    discovered.push({
      id: `${rel}::${file.size}::${file.lastModified}::${i}`,
      file,
      fileName: file.name,
      relativePath: rel,
      parsedDate,
      dateLabel: parsed?.dateLabel ?? null,
      matchedPattern,
      inRange,
      size: file.size,
      ext,
    });
  }

  discovered.sort((a, b) => {
    if (a.inRange !== b.inRange) return a.inRange ? -1 : 1;
    if (a.matchedPattern !== b.matchedPattern) return a.matchedPattern ? -1 : 1;
    if (a.parsedDate && b.parsedDate && a.parsedDate !== b.parsedDate) {
      return a.parsedDate.localeCompare(b.parsedDate);
    }
    return a.fileName.localeCompare(b.fileName);
  });

  return discovered;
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

export function getTargetCustomerStatusPriority(sheetName: string): number {
  const k = normalizeHeaderKey(sheetName);
  if (k === 'customerstatuswisedetails') return 3;
  if (k === 'customerstatusdetails') return 2;
  if (k.includes('customerstatuswisedetails') || k.includes('customerstatusdetails')) return 1;
  return 0;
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

async function readZipEntryText(
  file: File,
  entry: ZipCentralEntry,
  maxBytes: number
): Promise<string | null> {
  const lfhBuf = await file
    .slice(entry.localHeaderOffset, entry.localHeaderOffset + 30)
    .arrayBuffer();
  const lfhView = new DataView(lfhBuf);
  if (lfhView.getUint32(0, true) !== ZIP_LFH_SIG) return null;
  const localNameLen = lfhView.getUint16(26, true);
  const localExtraLen = lfhView.getUint16(28, true);
  const dataStart = entry.localHeaderOffset + 30 + localNameLen + localExtraLen;
  const dataEnd = dataStart + entry.compressedSize;
  if (dataEnd > file.size) return null;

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
  const sheetMatches = Array.from(workbookXml.matchAll(/<sheet\b([^>]*)\/>/gi));
  if (sheetMatches.length === 0) return null;

  const sheets: { name: string; rId: string }[] = [];
  for (const m of sheetMatches) {
    const attrs = m[1] ?? '';
    const nameMatch = attrs.match(/\bname="([^"]+)"/i);
    const ridMatch = attrs.match(/\br:id="([^"]+)"/i) ?? attrs.match(/\bid="([^"]+)"/i);
    if (nameMatch) {
      sheets.push({ name: nameMatch[1], rId: ridMatch?.[1] ?? '' });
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
    if (!Number.isFinite(startRow) || !Number.isFinite(endRow) || endRow < startRow) {
      return null;
    }
    return Math.max(0, endRow - startRow);
  } catch {
    return null;
  }
}

/**
 * Quickly counts data rows strictly from `Customer Status Wise Details` (or
 * `Customer Status Details`, falling back to the primary sheet) for display in
 * the Matched Files table.
 */
export async function countFileDataRows(item: DiscoveredTsFile): Promise<number> {
  if (item.ext === 'csv') {
    return countCsvDataRowsFast(item.file);
  }

  if (item.ext === 'xlsx') {
    const fastCount = await countXlsxRowsFromDimension(item.file);
    if (fastCount !== null) return fastCount;
  }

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
  /\b(msisdn|phone|mobile|cell|tel|contact|campaign_?id|order_?id|customer_?id|zip|postal|nik|sku|serial|imei|status|wrap_?up|name|description|details|period|note|remark|comment|source|cohort|tag|city|area|zone|category|tier|level|shift|team|skill|disposition)\b/i;

const CURRENCY_HEADER_HINT_RE =
  /\b(price|amount|amt|revenue|rev|cost|fee|charge|total_?bill|bill|sales|gmv|discount|balance|salary|paid|payment|arpu|commission|currency|value_?bdt|value_?usd)\b/i;

const DATE_HEADER_HINT_RE =
  /\b(date|dt|created_?at|updated_?at|called_?at|call_?date|last_?call|order_?date|dob)\b/i;

const DATETIME_HEADER_HINT_RE =
  /\b(datetime|timestamp|date_?time)\b/i;

const DURATION_HEADER_HINT_RE =
  /\b(ring_?time|talk_?time|duration|elapsed|call_?len)\b/i;

const BOOLEAN_TRUE_SET = new Set(['true', 'yes', 'y', 'on']);
const BOOLEAN_FALSE_SET = new Set(['false', 'no', 'n', 'off']);
const CURRENCY_SYMBOL_RE =
  /^(?:bdt|tk\.?|taka|usd|eur|gbp|inr|idr|sgd|rm|[$€£¥₹৳])\s*-?[\d,]+(?:\.\d+)?$|^-?[\d,]+(?:\.\d+)?\s*(?:bdt|tk\.?|taka|usd|eur|gbp|inr|idr|sgd|rm|[$€£¥₹৳])$/i;
const PLAIN_INT_RE = /^-?(?:\d+|\d{1,3}(?:,\d{3})+)$/;
const PLAIN_NUMBER_RE = /^-?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?$/;
const EXCEL_SERIAL_DATE_RE = /^\d{5}(?:\.\d+)?$/;
const COLON_DURATION_RE = /^\d+:[0-5]?\d(?::[0-5]?\d(?:\.\d+)?)?$/;

export function isMsisdnHeader(header: string): boolean {
  const k = normalizeHeaderKey(header);
  return k === 'msisdn' || k.includes('msisdn');
}

export function inferColumnFormat(
  header: string,
  samples: string[],
  globalFormats?: Record<string, TsColumnFormat>
): TsColumnFormat {
  const normKey = normalizeHeaderKey(header);
  if (globalFormats && Object.prototype.hasOwnProperty.call(globalFormats, normKey)) {
    return globalFormats[normKey];
  }
  if (Object.prototype.hasOwnProperty.call(DEFAULT_GLOBAL_COLUMN_FORMATS, normKey)) {
    return DEFAULT_GLOBAL_COLUMN_FORMATS[normKey];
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

  if (nonEmpty.length === 0) {
    if (DATETIME_HEADER_HINT_RE.test(header)) return 'datetime64';
    if (DURATION_HEADER_HINT_RE.test(header)) return 'duration';
    if (DATE_HEADER_HINT_RE.test(header)) return 'date';
    if (CURRENCY_HEADER_HINT_RE.test(header)) return 'currency';
    return 'str';
  }

  const headerLower = header.toLowerCase();
  if (DURATION_HEADER_HINT_RE.test(headerLower) && !headerLower.includes('sec')) {
    return 'duration';
  }
  if (DATETIME_HEADER_HINT_RE.test(headerLower)) {
    return 'datetime64';
  }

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
  if (col.overrideFormat !== null) return col.overrideFormat;
  if (globalFormats && Object.prototype.hasOwnProperty.call(globalFormats, col.normalizedKey)) {
    return globalFormats[col.normalizedKey];
  }
  return col.inferredFormat;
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
 * Formats an MSISDN cleanly as digits without scientific notation or trailing ".0".
 */
export function normalizeMsisdnText(raw: string): string {
  const s = raw.trim();
  if (!s) return '';
  if (/^\d+\.0+$/.test(s)) return s.replace(/\.0+$/, '');
  if (/^\d+(?:\.\d+)?[eE][+-]?\d+$/.test(s)) {
    const n = Number(s);
    if (Number.isFinite(n)) return Math.round(n).toString();
  }
  return s;
}

export function formatDateTimeIso(raw: string): string | null {
  const parts = parseDatePartsSmart(raw, 'DMY');
  if (!parts) return null;
  return `${parts.year}-${pad2(parts.month)}-${pad2(parts.day)} ${pad2(parts.hour)}:${pad2(parts.minute)}:${pad2(parts.second)}`;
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

function isDurationHeaderName(header: string): boolean {
  const k = normalizeHeaderKey(header);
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

/**
 * Ensures `Talk Time` is converted from integer `Talk_time_to_sec` (whenever blank,
 * raw seconds, or 00:00:00 while seconds > 0) and normalizes `Ring Time` into real
 * elapsed HH:MM:SS values so Excel/CSV exports stay cleanly summable.
 */
function populateTalkTimeFromSeconds(
  headers: string[],
  rows: string[][],
  sampleValues: string[][]
): void {
  let talkSecIdx = -1;
  let talkTimeIdx = -1;
  let ringTimeIdx = -1;
  for (let i = 0; i < headers.length; i++) {
    const k = normalizeHeaderKey(headers[i]);
    if (
      talkSecIdx === -1 &&
      (k === 'talktimetosec' || k === 'talktimeinsec' || k === 'talktimesec' || k === 'talktimeseconds')
    ) {
      talkSecIdx = i;
    } else if (
      talkTimeIdx === -1 &&
      (k === 'talktime' || k === 'talktimehis' || k === 'talktimehms')
    ) {
      talkTimeIdx = i;
    } else if (
      ringTimeIdx === -1 &&
      (k === 'ringtime' || k === 'ringtimehis' || k === 'ringtimehms')
    ) {
      ringTimeIdx = i;
    }
  }

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r];

    if (ringTimeIdx >= 0) {
      const curRing = (row[ringTimeIdx] ?? '').trim();
      if (curRing) {
        const parsedRing = formatDurationHms(curRing);
        if (parsedRing && parsedRing.formatted !== curRing) {
          row[ringTimeIdx] = parsedRing.formatted;
          if (sampleValues[ringTimeIdx] && sampleValues[ringTimeIdx].length < 300) {
            sampleValues[ringTimeIdx].push(parsedRing.formatted);
          }
        }
      }
    }

    if (talkTimeIdx >= 0 && talkSecIdx >= 0 && talkSecIdx !== talkTimeIdx) {
      const rawSec = (row[talkSecIdx] ?? '').trim();
      const n = rawSec ? parseNumericValue(rawSec) : null;
      const curTalk = (row[talkTimeIdx] ?? '').trim();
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
        const parsedCur = curTalk && !isEmptyOrNull ? formatDurationHms(curTalk) : null;
        if (
          isEmptyOrNull ||
          !parsedCur ||
          (parsedCur.seconds === 0 && n > 0) ||
          /^\d+(?:\.\d+)?$/.test(curTalk)
        ) {
          const hms = formatSecondsToElapsedHms(n);
          row[talkTimeIdx] = hms;
          if (sampleValues[talkTimeIdx] && sampleValues[talkTimeIdx].length < 300) {
            sampleValues[talkTimeIdx].push(hms);
          }
          continue;
        }
      }
      if (curTalk && !isEmptyOrNull) {
        const parsedTalk = formatDurationHms(curTalk);
        if (parsedTalk && parsedTalk.formatted !== curTalk) {
          row[talkTimeIdx] = parsedTalk.formatted;
        }
      }
    } else if (talkTimeIdx >= 0) {
      const curTalk = (row[talkTimeIdx] ?? '').trim();
      if (curTalk) {
        const parsedTalk = formatDurationHms(curTalk);
        if (parsedTalk && parsedTalk.formatted !== curTalk) {
          row[talkTimeIdx] = parsedTalk.formatted;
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
  const s = raw ?? '';
  const trimmed = s.trim();
  if (!trimmed) return '';

  if (headerName && isMsisdnHeader(headerName)) {
    return normalizeMsisdnText(trimmed);
  }

  switch (format) {
    case 'int': {
      const n = parseNumericValue(trimmed);
      if (n === null) return s;
      return String(Math.round(n));
    }
    case 'number': {
      const n = parseNumericValue(trimmed);
      if (n === null) return s;
      return Number.isInteger(n)
        ? n.toLocaleString('en-US')
        : n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    case 'currency': {
      const n = parseNumericValue(trimmed);
      if (n === null) return s;
      return n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
    case 'date': {
      const iso = extractDateOnly(trimmed, 'DMY');
      return iso ?? s;
    }
    case 'datetime64': {
      const dt = formatDateTimeIso(trimmed);
      return dt ?? s;
    }
    case 'duration': {
      const d = formatDurationHms(trimmed);
      return d ? d.formatted : s;
    }
    case 'boolean': {
      const b = parseBooleanValue(trimmed);
      return b === null ? s : b ? 'TRUE' : 'FALSE';
    }
    case 'str':
    default:
      return s;
  }
}

export function formatCellForCsv(
  raw: string,
  format: TsColumnFormat,
  headerName?: string
): string {
  const s = raw ?? '';
  const trimmed = s.trim();
  if (!trimmed) return '';

  if (headerName && isMsisdnHeader(headerName)) {
    return normalizeMsisdnText(trimmed);
  }

  switch (format) {
    case 'int': {
      const n = parseNumericValue(trimmed);
      return n === null ? s : String(Math.round(n));
    }
    case 'number': {
      const n = parseNumericValue(trimmed);
      return n === null ? s : String(n);
    }
    case 'currency': {
      const n = parseNumericValue(trimmed);
      return n === null ? s : n.toFixed(2);
    }
    case 'date': {
      return extractDateOnly(trimmed, 'DMY') ?? s;
    }
    case 'datetime64': {
      return formatDateTimeIso(trimmed) ?? s;
    }
    case 'duration': {
      const d = formatDurationHms(trimmed);
      return d ? d.formatted : s;
    }
    case 'boolean': {
      const b = parseBooleanValue(trimmed);
      return b === null ? s : b ? 'TRUE' : 'FALSE';
    }
    case 'str':
    default:
      return s;
  }
}

function isoDateToExcelSerial(isoDate: string): number | null {
  const parts = isoDate.split('-');
  if (parts.length !== 3) return null;
  const y = Number(parts[0]);
  const m = Number(parts[1]);
  const d = Number(parts[2]);
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return null;
  const utcMs = Date.UTC(y, m - 1, d);
  if (!Number.isFinite(utcMs)) return null;
  return utcMs / 86_400_000 + 25569;
}

function isoDateTimeToExcelSerial(raw: string): number | null {
  const parts = parseDatePartsSmart(raw, 'DMY');
  if (!parts) return null;
  const utcMs = Date.UTC(parts.year, parts.month - 1, parts.day, parts.hour, parts.minute, parts.second);
  if (!Number.isFinite(utcMs)) return null;
  return utcMs / 86_400_000 + 25569;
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

export async function processAndCombineTsWorkbooks(
  files: DiscoveredTsFile[],
  globalFormats: Record<string, TsColumnFormat>,
  onProgress?: (progress: TsProcessProgress) => void,
  onFileProgress?: (fileId: string, status: TsFileProcessStatus) => void
): Promise<{ sheets: CombinedSheetData[]; fileRowCounts: Record<string, number> }> {
  if (files.length === 0) return { sheets: [], fileRowCounts: {} };

  const needsXlsx = files.some((f) => f.ext === 'xlsx' || f.ext === 'xls');
  const needsCsv = files.some((f) => f.ext === 'csv');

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

  interface Accumulator {
    name: string;
    normalizedKey: string;
    headers: string[];
    headerIndexMap: Map<string, number>;
    rows: string[][];
    sourceFileNames: Set<string>;
    sampleValues: string[][];
  }

  const sheetMap = new Map<string, Accumulator>();
  const sheetOrder: string[] = [];
  const fileRowCounts: Record<string, number> = {};
  let totalRowsLoaded = 0;

  for (let fi = 0; fi < files.length; fi++) {
    const item = files[fi];
    onFileProgress?.(item.id, { percent: 10, status: 'processing' });
    onProgress?.({
      phase: `Reading ${item.fileName}…`,
      fileIndex: fi + 1,
      totalFiles: files.length,
      fileName: item.fileName,
      percent: Math.round((fi / files.length) * 90),
      rowsLoaded: totalRowsLoaded,
    });

    await new Promise((r) => setTimeout(r, 0));

    const sheetsToAdd: { sheetName: string; grid: string[][] }[] = [];

    if (item.ext === 'csv' && Papa) {
      const text = await item.file.text();
      const parsed = Papa.parse<string[]>(text, {
        header: false,
        skipEmptyLines: true,
        dynamicTyping: false,
      });
      const sheetBase = item.fileName.replace(/\.csv$/i, '').trim() || 'Sheet1';
      sheetsToAdd.push({ sheetName: sheetBase, grid: parsed.data ?? [] });
    } else if (XLSX) {
      const buf = await item.file.arrayBuffer();
      const wb = XLSX.read(buf, {
        type: 'array',
        dense: true,
        cellDates: false,
        cellText: true,
        cellNF: false,
        cellStyles: false,
      });
      for (let si = 0; si < wb.SheetNames.length; si++) {
        const sheetName = wb.SheetNames[si];
        const ws = wb.Sheets[sheetName];
        if (!ws || !ws['!ref']) continue;
        const rng = XLSX.utils.decode_range(ws['!ref']);
        const colCount = Math.max(0, rng.e.c - rng.s.c + 1);
        if (colCount === 0 || rng.e.r < rng.s.r) continue;
        const denseData = (ws as unknown as { '!data'?: Array<Array<{ t?: string; v?: unknown; w?: string } | undefined>> })['!data'];
        const headerRowArr: string[] = [];
        for (let c = 0; c < colCount; c++) {
          const cellObj = denseData
            ? denseData[rng.s.r]?.[rng.s.c + c]
            : (ws[XLSX.utils.encode_cell({ r: rng.s.r, c: rng.s.c + c })] as
                | { t?: string; v?: unknown; w?: string }
                | undefined);
          const rawStr = cellObj?.w !== undefined && cellObj.w !== '' ? cellObj.w : cellObjectToRawString(cellObj?.v);
          headerRowArr.push(rawStr);
        }
        const colIsDur = headerRowArr.map((h) => isDurationHeaderName(h));
        const colIsMsisdn = headerRowArr.map((h) => isMsisdnHeader(h));

        const grid: string[][] = [headerRowArr];
        for (let r = rng.s.r + 1; r <= rng.e.r; r++) {
          const denseRow = denseData ? denseData[r] : undefined;
          if (denseData && !denseRow) continue;
          const outRow = new Array<string>(colCount);
          let hasVal = false;
          for (let c = 0; c < colCount; c++) {
            const cellObj = denseData
              ? denseRow![rng.s.c + c]
              : (ws[XLSX.utils.encode_cell({ r, c: rng.s.c + c })] as
                  | { t?: string; v?: unknown; w?: string }
                  | undefined);
            if (!cellObj || (cellObj.v === undefined && !cellObj.w)) {
              outRow[c] = '';
              continue;
            }
            let strVal = '';
            if (colIsDur[c] && cellObj.t === 'n' && typeof cellObj.v === 'number') {
              if (cellObj.v >= 0 && cellObj.v < 1) {
                strVal = formatSecondsToElapsedHms(Math.round(cellObj.v * 86_400));
              } else if (cellObj.w && (cellObj.w.includes(':') || cellObj.w.includes('-'))) {
                const parsed = formatDurationHms(cellObj.w);
                strVal = parsed ? parsed.formatted : cellObj.w;
              } else {
                strVal = cellObjectToRawString(cellObj.v);
              }
            } else if (colIsMsisdn[c] && cellObj.t === 'n' && typeof cellObj.v === 'number') {
              strVal = Math.round(cellObj.v).toString();
            } else if (cellObj.w !== undefined && cellObj.w !== '') {
              strVal = cellObj.w;
            } else {
              strVal = cellObjectToRawString(cellObj.v);
            }
            if (strVal !== '') hasVal = true;
            outRow[c] = strVal;
          }
          if (hasVal) grid.push(outRow);
        }
        sheetsToAdd.push({ sheetName, grid });
        const sheetPct = 20 + Math.round(((si + 1) / Math.max(1, wb.SheetNames.length)) * 65);
        onFileProgress?.(item.id, { percent: sheetPct, status: 'processing' });
      }
    }

    const targetStatusSheet =
      pickTargetStatusSheetName(sheetsToAdd.map((s) => s.sheetName)) ??
      sheetsToAdd[0]?.sheetName ??
      '';
    let thisFileRows = 0;
    for (const { sheetName, grid } of sheetsToAdd) {
      if (grid.length === 0) continue;
      const isTargetCountSheet = sheetName === targetStatusSheet;
      const rawHeaders = (grid[0] ?? []).map(
        (h, idx) => String(h ?? '').replace(/^\uFEFF/, '').trim() || `Column ${idx + 1}`
      );
      if (rawHeaders.length === 0) continue;

      const normSheetKey = normalizeHeaderKey(sheetName) || sheetName.toLowerCase().trim();
      let acc = sheetMap.get(normSheetKey);
      if (!acc) {
        const headerIndexMap = new Map<string, number>();
        rawHeaders.forEach((h, idx) => {
          const hk = normalizeHeaderKey(h) || `__col_${idx}`;
          if (!headerIndexMap.has(hk)) headerIndexMap.set(hk, idx);
        });
        acc = {
          name: sheetName.trim(),
          normalizedKey: normSheetKey,
          headers: [...rawHeaders],
          headerIndexMap,
          rows: [],
          sourceFileNames: new Set<string>(),
          sampleValues: rawHeaders.map(() => []),
        };
        sheetMap.set(normSheetKey, acc);
        sheetOrder.push(normSheetKey);
      }

      const colMapping = new Array<number>(rawHeaders.length);
      for (let c = 0; c < rawHeaders.length; c++) {
        const h = rawHeaders[c];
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

      const targetWidth = acc.headers.length;
      const exactMatch =
        rawHeaders.length === targetWidth &&
        colMapping.every((targetIdx, srcIdx) => targetIdx === srcIdx);

      acc.sourceFileNames.add(item.fileName);

      for (let r = 1; r < grid.length; r++) {
        const srcRow = grid[r];
        if (!srcRow || srcRow.length === 0) continue;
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
            outRow[dest] = v;
            if (v !== '') {
              hasAnyValue = true;
              if (acc.sampleValues[dest].length < 300) acc.sampleValues[dest].push(v);
            }
          }
        }
        if (hasAnyValue) {
          acc.rows.push(outRow);
          totalRowsLoaded++;
          if (isTargetCountSheet) {
            thisFileRows++;
          }
        }
      }
    }

    fileRowCounts[item.id] = thisFileRows;
    onFileProgress?.(item.id, { percent: 100, status: 'done', rows: thisFileRows });

    onProgress?.({
      phase: `Loaded ${item.fileName}`,
      fileIndex: fi + 1,
      totalFiles: files.length,
      fileName: item.fileName,
      percent: Math.round(((fi + 1) / files.length) * 95),
      rowsLoaded: totalRowsLoaded,
    });
  }

  const combinedSheets: CombinedSheetData[] = sheetOrder.map((key) => {
    const acc = sheetMap.get(key)!;
    const width = acc.headers.length;
    for (let r = 0; r < acc.rows.length; r++) {
      if (acc.rows[r].length < width) {
        const padded = new Array<string>(width).fill('');
        for (let c = 0; c < acc.rows[r].length; c++) padded[c] = acc.rows[r][c];
        acc.rows[r] = padded;
      }
    }
    populateTalkTimeFromSeconds(acc.headers, acc.rows, acc.sampleValues);
    const columns: TsColumnFormatConfig[] = acc.headers.map((h, idx) => ({
      name: h,
      normalizedKey: normalizeHeaderKey(h) || `col_${idx}`,
      inferredFormat: inferColumnFormat(h, acc.sampleValues[idx] ?? [], globalFormats),
      overrideFormat: null,
    }));
    return {
      name: acc.name,
      normalizedKey: acc.normalizedKey,
      headers: acc.headers,
      rows: acc.rows,
      sourceFileCount: acc.sourceFileNames.size,
      sourceFileNames: Array.from(acc.sourceFileNames),
      columns,
      sampleValues: acc.sampleValues,
    };
  });

  onProgress?.({
    phase: 'Combined successfully',
    fileIndex: files.length,
    totalFiles: files.length,
    fileName: '',
    percent: 100,
    rowsLoaded: totalRowsLoaded,
  });

  return { sheets: combinedSheets, fileRowCounts };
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
    .replace(/[\\/:*?"<>|]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
  return cleaned || 'combined_output';
}

/**
 * Exports a single combined sheet to CSV with automatic duplicate removal and applied formats.
 */
export async function exportCombinedSheetCsv(
  sheet: CombinedSheetData,
  fileBaseName: string,
  globalFormats?: Record<string, TsColumnFormat>,
  rowIndices?: number[] | null
): Promise<TsExportResult> {
  const formats = sheet.columns.map((c) => getEffectiveColumnFormat(c, globalFormats));
  const colCount = sheet.headers.length;
  const chunks: string[] = ['\uFEFF'];
  chunks.push(sheet.headers.map(escapeCsvCell).join(',') + '\r\n');

  const seen = new Set<string>();
  let exportedRows = 0;
  let duplicatesRemoved = 0;

  const totalToProcess = rowIndices ? rowIndices.length : sheet.rows.length;
  const BATCH = 5000;
  let buf = '';
  for (let i = 0; i < totalToProcess; i++) {
    const row = sheet.rows[rowIndices ? rowIndices[i] : i];
    if (!row) continue;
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
      continue;
    }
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
  if (buf) chunks.push(buf);

  const blob = new Blob(chunks, { type: 'text/csv;charset=utf-8;' });
  const { triggerBlobDownload } = await import('./saveFile');
  triggerBlobDownload(blob, `${sanitizeTsExportBaseName(fileBaseName)}.csv`);
  return { exportedRows, duplicatesRemoved };
}

/**
 * Exports one or more combined sheets to Excel (.xlsx) with automatic duplicate removal
 * and strict Excel column formatting (text-safe MSISDN without scientific notation,
 * int, date, datetime64, duration [h]:mm:ss, currency, boolean).
 */
export async function exportCombinedSheetsXlsx(
  sheets: CombinedSheetData[],
  fileBaseName: string,
  globalFormats?: Record<string, TsColumnFormat>,
  rowIndicesBySheetKey?: Record<string, number[] | null>
): Promise<TsExportResult> {
  const [{ FastXlsxWriter, estimateHeaderColWidth }, { triggerBlobDownload }] = await Promise.all([
    import('./fastXlsx'),
    import('./saveFile'),
  ]);

  const writer = new FastXlsxWriter();
  const textStyle = writer.registerStyle('@');
  const intStyle = writer.registerStyle('0');
  const decStyle = writer.registerStyle('#,##0.00');
  const currStyle = writer.registerStyle('#,##0.00');
  const dateStyle = writer.registerStyle('dd-mmm-yyyy');
  const dateTimeStyle = writer.registerStyle('yyyy-mm-dd hh:mm:ss');
  const durationStyle = writer.registerStyle('[h]:mm:ss');

  let totalExported = 0;
  let totalDuplicatesRemoved = 0;

  for (const sheet of sheets) {
    const colCount = sheet.headers.length;
    const formats = sheet.columns.map((c) => getEffectiveColumnFormat(c, globalFormats));
    const isMsisdnCol = sheet.headers.map(isMsisdnHeader);
    const colWidths = sheet.headers.map((h, idx) => {
      const base = estimateHeaderColWidth(h);
      if (isMsisdnCol[idx]) return Math.max(base, 15);
      if (formats[idx] === 'datetime64') return Math.max(base, 20);
      if (formats[idx] === 'date') return Math.max(base, 13);
      if (formats[idx] === 'duration') return Math.max(base, 12);
      return Math.max(base, 11);
    });
    writer.beginSheet(sheet.name, sheet.headers, colWidths);

    const seen = new Set<string>();
    const types = new Array<number>(colCount);
    const strVals = new Array<string>(colCount);
    const numVals = new Array<number>(colCount);
    const styles = new Array<number>(colCount);

    const sheetRowIndices = rowIndicesBySheetKey?.[sheet.normalizedKey] ?? null;
    const totalToProcess = sheetRowIndices ? sheetRowIndices.length : sheet.rows.length;

    for (let i = 0; i < totalToProcess; i++) {
      const row = sheet.rows[sheetRowIndices ? sheetRowIndices[i] : i];
      if (!row) continue;

      // Build canonical dedup signature over formatted values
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
        const raw = row[c] ?? '';
        const trimmed = raw.trim();
        if (!trimmed) {
          types[c] = 0;
          strVals[c] = '';
          numVals[c] = 0;
          styles[c] = textStyle;
          continue;
        }

        // MSISDN: text-safe without scientific notation or losing leading zeros
        if (isMsisdnCol[c]) {
          const cleanMsisdn = normalizeMsisdnText(trimmed);
          if (
            formats[c] === 'int' &&
            /^[1-9]\d{0,14}$/.test(cleanMsisdn)
          ) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = Number(cleanMsisdn);
            styles[c] = intStyle;
          } else {
            types[c] = 1;
            strVals[c] = cleanMsisdn;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
          continue;
        }

        const fmt = formats[c];
        if (fmt === 'int') {
          const n = parseNumericValue(trimmed);
          if (n !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = Math.round(n);
            styles[c] = intStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'number') {
          const n = parseNumericValue(trimmed);
          if (n !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = n;
            styles[c] = Number.isInteger(n) ? intStyle : decStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'currency') {
          const n = parseNumericValue(trimmed);
          if (n !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = n;
            styles[c] = currStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'date') {
          const iso = extractDateOnly(trimmed, 'DMY');
          const serial = iso ? isoDateToExcelSerial(iso) : null;
          if (serial !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = serial;
            styles[c] = dateStyle;
          } else {
            types[c] = 1;
            strVals[c] = iso ?? raw;
            numVals[c] = 0;
            styles[c] = textStyle;
          }
        } else if (fmt === 'datetime64') {
          const serial = isoDateTimeToExcelSerial(trimmed);
          if (serial !== null) {
            types[c] = 2;
            strVals[c] = '';
            numVals[c] = serial;
            styles[c] = dateTimeStyle;
          } else {
            types[c] = 1;
            strVals[c] = raw;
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
            styles[c] = textStyle;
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
