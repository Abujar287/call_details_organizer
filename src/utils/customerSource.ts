import { escapeCsvCell, normalizeHeaderKey, normalizeWhitespace } from './formatters';
import { normalizeValidMsisdn } from './msisdn';
import {
  CUSTOMER_STATUS_DETAILS_KEYS,
  detectCustomerSourceRoleFromFileName,
  LEAD_SOURCE_HEADER_KEYS,
  MSISDN_HEADER_KEYS,
  scoreCustomerSourceCandidate,
  type CustomerSourceRole,
} from './customerSourceShared';

export type { CustomerSourceRole };
export { detectCustomerSourceRoleFromFileName };

export const ALL_CITY_COLD_PATH =
  'H:\\My Drive\\Python\\Telesales_Lead\\Extra_File\\All City Cold.csv';
export const MAIN_COHORT_PATH =
  'H:\\My Drive\\Python\\Telesales_Lead\\Main Cohort.xlsx';
export const CUSTOMER_STATUS_FALLBACK = 'created = 0';

export interface CustomerSourceSpec {
  role: CustomerSourceRole;
  label: string;
  fileName: string;
  expectedPath: string;
  requiredColumns: [string, string];
  priority: number;
}

export const CUSTOMER_SOURCE_SPECS: Record<CustomerSourceRole, CustomerSourceSpec> = {
  allCityCold: {
    role: 'allCityCold',
    label: 'All City Cold',
    fileName: 'All City Cold.csv',
    expectedPath: ALL_CITY_COLD_PATH,
    requiredColumns: ['MSISDN', 'Lead_Source'],
    priority: 1,
  },
  mainCohort: {
    role: 'mainCohort',
    label: 'Main Cohort',
    fileName: 'Main Cohort.xlsx',
    expectedPath: MAIN_COHORT_PATH,
    requiredColumns: ['MSISDN', 'Customer_Status_Details'],
    priority: 2,
  },
};

export interface CustomerSourceRow {
  msisdn: number;
  sourceValue: string;
}

export interface DiscoveredCustomerSourceFile {
  role: CustomerSourceRole;
  file: File;
  fileName: string;
  relativePath?: string;
  ext: 'csv' | 'xlsx' | 'xls';
  fileSize: number;
}

export interface CustomerSourceFileEntry {
  role: CustomerSourceRole;
  file?: File;
  fileName: string;
  fileSize: number;
  sourceColumnName: string;
  rawRowCount: number;
  validRowCount: number;
  droppedInvalidMsisdn: number;
  rows: CustomerSourceRow[];
}

export interface CustomerSourceParseProgress {
  percent: number;
  rowsLoaded: number;
}

export function discoverCustomerSourceFiles(fileList: FileList | File[]): {
  allCityCold: DiscoveredCustomerSourceFile | null;
  mainCohort: DiscoveredCustomerSourceFile | null;
} {
  let bestAllCity: { entry: DiscoveredCustomerSourceFile; score: number } | null = null;
  let bestMainCohort: { entry: DiscoveredCustomerSourceFile; score: number } | null = null;

  const files = Array.from(fileList);
  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    if (!file || file.name.startsWith('~$') || file.name.startsWith('._') || file.name.startsWith('.')) {
      continue;
    }
    const lower = file.name.toLowerCase();
    const extMatch = lower.match(/\.(xlsx|xls|csv)$/);
    if (!extMatch) continue;
    const ext = extMatch[1] as 'csv' | 'xlsx' | 'xls';
    const role = detectCustomerSourceRoleFromFileName(file.name);
    if (!role) continue;

    const score = scoreCustomerSourceCandidate(file, role);
    const rel = (
      (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name
    ).replace(/\\/g, '/');

    if (role === 'allCityCold') {
      if (!bestAllCity || score > bestAllCity.score) {
        bestAllCity = {
          score,
          entry: {
            role: 'allCityCold',
            file,
            fileName: file.name,
            relativePath: rel,
            ext,
            fileSize: file.size,
          },
        };
      }
    } else if (role === 'mainCohort') {
      if (!bestMainCohort || score > bestMainCohort.score) {
        bestMainCohort = {
          score,
          entry: {
            role: 'mainCohort',
            file,
            fileName: file.name,
            relativePath: rel,
            ext,
            fileSize: file.size,
          },
        };
      }
    }
  }

  return {
    allCityCold: bestAllCity?.entry ?? null,
    mainCohort: bestMainCohort?.entry ?? null,
  };
}

export interface CustomerSourceDataset {
  headers: ['MSISDN', 'customer_status'];
  rows: Array<[number, string]>;
  totalInputRows: number;
  allCityCount: number;
  mainCohortCount: number;
  duplicatesRemoved: number;
  overlapCount: number;
}

function findColumnIndexByKeys(headers: string[], keys: Set<string>): number {
  for (let i = 0; i < headers.length; i++) {
    if (keys.has(normalizeHeaderKey(headers[i]))) return i;
  }
  return -1;
}

function findMsisdnIndex(headers: string[]): number {
  const exact = findColumnIndexByKeys(headers, MSISDN_HEADER_KEYS);
  if (exact >= 0) return exact;
  for (let i = 0; i < headers.length; i++) {
    if (normalizeHeaderKey(headers[i]).includes('msisdn')) return i;
  }
  return -1;
}

function extractRawGridRows(
  grid: string[][],
  roleHint?: CustomerSourceRole,
  fileName = ''
): {
  role: CustomerSourceRole;
  sourceColumnName: string;
  rawRowCount: number;
  droppedInvalidMsisdn: number;
  rows: CustomerSourceRow[];
} {
  if (grid.length === 0) {
    throw new Error(`File "${fileName}" is empty.`);
  }

  let headerIdx = 0;
  let bestCount = 0;
  let matchedHeaderRow = -1;
  const maxProbe = Math.min(10, grid.length);
  for (let r = 0; r < maxProbe; r++) {
    const rowCells = (grid[r] ?? []).map((cell) => normalizeWhitespace(cell));
    if (
      matchedHeaderRow < 0 &&
      findMsisdnIndex(rowCells) >= 0 &&
      (findColumnIndexByKeys(rowCells, LEAD_SOURCE_HEADER_KEYS) >= 0 ||
        findColumnIndexByKeys(rowCells, CUSTOMER_STATUS_DETAILS_KEYS) >= 0)
    ) {
      matchedHeaderRow = r;
      break;
    }
    const count = rowCells.reduce((acc, cell) => acc + (cell ? 1 : 0), 0);
    if (count > bestCount) {
      bestCount = count;
      headerIdx = r;
    }
  }
  if (matchedHeaderRow >= 0) {
    headerIdx = matchedHeaderRow;
  }

  const headers = (grid[headerIdx] ?? []).map((h) => normalizeWhitespace(h));
  const msisdnIdx = findMsisdnIndex(headers);
  const leadSourceIdx = findColumnIndexByKeys(headers, LEAD_SOURCE_HEADER_KEYS);
  const cohortStatusIdx = findColumnIndexByKeys(headers, CUSTOMER_STATUS_DETAILS_KEYS);

  let role: CustomerSourceRole | null =
    roleHint ?? detectCustomerSourceRoleFromFileName(fileName);
  if (!role) {
    if (leadSourceIdx >= 0 && cohortStatusIdx < 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0 && leadSourceIdx < 0) role = 'mainCohort';
    else if (leadSourceIdx >= 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0) role = 'mainCohort';
  }

  if (!role) {
    throw new Error(
      `Could not identify "${fileName}". Expected All City Cold.csv (MSISDN, Lead_Source) or Main Cohort.xlsx (MSISDN, Customer_Status_Details).`
    );
  }

  if (msisdnIdx < 0) {
    throw new Error(`Missing required "MSISDN" column in "${fileName}".`);
  }

  const valueIdx = role === 'allCityCold' ? leadSourceIdx : cohortStatusIdx;
  const expectedColName =
    role === 'allCityCold' ? 'Lead_Source' : 'Customer_Status_Details';
  if (valueIdx < 0) {
    throw new Error(
      `Missing required "${expectedColName}" column in "${fileName}".`
    );
  }

  const rows: CustomerSourceRow[] = [];
  let rawRowCount = 0;
  let droppedInvalidMsisdn = 0;

  for (let r = headerIdx + 1; r < grid.length; r++) {
    const srcRow = grid[r];
    if (!srcRow || srcRow.length === 0) continue;
    const rawMsisdn = normalizeWhitespace(srcRow[msisdnIdx] ?? '');
    const rawVal = normalizeWhitespace(srcRow[valueIdx] ?? '');
    if (!rawMsisdn && !rawVal) continue;
    rawRowCount++;
    const mInt = normalizeValidMsisdn(rawMsisdn);
    if (mInt === null) {
      droppedInvalidMsisdn++;
      continue;
    }
    rows.push({
      msisdn: mInt,
      sourceValue: rawVal,
    });
  }

  return {
    role,
    sourceColumnName: headers[valueIdx] || expectedColName,
    rawRowCount,
    droppedInvalidMsisdn,
    rows,
  };
}

function createAbortError(): DOMException {
  return new DOMException('Processing cancelled by user.', 'AbortError');
}

function parseCustomerSourceFileInWorker(
  file: File,
  roleHint: CustomerSourceRole | undefined,
  onProgress?: (progress: CustomerSourceParseProgress) => void,
  signal?: AbortSignal
): Promise<CustomerSourceFileEntry> {
  return new Promise((resolve, reject) => {
    if (signal?.aborted) {
      reject(createAbortError());
      return;
    }

    let worker: Worker | null = null;
    let settled = false;
    const onAbort = () => {
      if (settled) return;
      settled = true;
      cleanup();
      reject(createAbortError());
    };
    const cleanup = () => {
      signal?.removeEventListener('abort', onAbort);
      if (worker) {
        worker.onmessage = null;
        worker.onerror = null;
        try {
          worker.terminate();
        } catch {
          // Ignore termination error
        }
        worker = null;
      }
    };

    try {
      worker = new Worker(new URL('../workers/customerSourceWorker.ts', import.meta.url), {
        type: 'module',
      });
    } catch (err) {
      settled = true;
      cleanup();
      reject(err instanceof Error ? err : new Error(String(err)));
      return;
    }

    signal?.addEventListener('abort', onAbort, { once: true });

    const requestId = 1;
    worker.onmessage = (e: MessageEvent) => {
      if (settled || signal?.aborted) return;
      const msg = e.data;
      if (!msg || msg.requestId !== requestId) return;
      if (msg.type === 'PROGRESS') {
        onProgress?.({
          percent: typeof msg.percent === 'number' ? msg.percent : 0,
          rowsLoaded: typeof msg.rowsLoaded === 'number' ? msg.rowsLoaded : 0,
        });
      } else if (msg.type === 'DONE') {
        const msisdnArr = new Float64Array(msg.msisdnBuf as ArrayBuffer);
        const vals = (msg.values as string[]) ?? [];
        const rows: CustomerSourceRow[] = new Array(msisdnArr.length);
        for (let i = 0; i < msisdnArr.length; i++) {
          rows[i] = {
            msisdn: msisdnArr[i],
            sourceValue: vals[i] ?? '',
          };
        }
        settled = true;
        cleanup();
        onProgress?.({ percent: 100, rowsLoaded: rows.length });
        resolve({
          role: msg.role as CustomerSourceRole,
          file,
          fileName: file.name,
          fileSize: file.size,
          sourceColumnName: msg.sourceColumnName as string,
          rawRowCount: msg.rawRowCount as number,
          validRowCount: rows.length,
          droppedInvalidMsisdn: msg.droppedInvalidMsisdn as number,
          rows,
        });
      } else if (msg.type === 'ERROR') {
        const errMsg = typeof msg.error === 'string' ? msg.error : `Failed to read "${file.name}".`;
        settled = true;
        cleanup();
        reject(new Error(errMsg));
      }
    };

    worker.onerror = (err) => {
      if (settled) return;
      const message = err?.message || `Worker error while parsing "${file.name}".`;
      settled = true;
      cleanup();
      reject(new Error(message));
    };

    worker.postMessage({
      type: 'PARSE_CUSTOMER_SOURCE',
      requestId,
      file,
      roleHint,
    });
  });
}

async function parseCustomerSourceFileFallback(
  file: File,
  roleHint?: CustomerSourceRole,
  onProgress?: (progress: CustomerSourceParseProgress) => void,
  signal?: AbortSignal
): Promise<CustomerSourceFileEntry> {
  if (signal?.aborted) throw createAbortError();
  const lower = file.name.toLowerCase();
  const isCsv = lower.endsWith('.csv');
  const isExcel = lower.endsWith('.xlsx') || lower.endsWith('.xls');
  if (!isCsv && !isExcel) {
    throw new Error(
      `Unsupported file "${file.name}". Please upload CSV, XLSX, or XLS.`
    );
  }

  onProgress?.({ percent: 10, rowsLoaded: 0 });

  let grid: string[][] = [];
  if (isCsv) {
    const [PapaMod, text] = await Promise.all([import('papaparse'), file.text()]);
    onProgress?.({ percent: 50, rowsLoaded: 0 });
    const Papa = (PapaMod.default ?? PapaMod) as typeof PapaMod;
    const parsed = Papa.parse<string[]>(text, {
      header: false,
      skipEmptyLines: false,
      dynamicTyping: false,
    });
    grid = (parsed.data ?? []).map((row) =>
      Array.isArray(row) ? row.map((c) => normalizeWhitespace(c ?? '')) : []
    );
  } else {
    const [XLSXMod, buf] = await Promise.all([import('xlsx'), file.arrayBuffer()]);
    onProgress?.({ percent: 40, rowsLoaded: 0 });
    const XLSX = (XLSXMod as unknown as { default?: typeof XLSXMod }).default ?? XLSXMod;
    const wb = XLSX.read(buf, {
      type: 'array',
      cellDates: false,
      cellText: true,
      cellNF: false,
      cellStyles: false,
    });
    const sheetNames = wb.SheetNames;
    if (!sheetNames.length) {
      throw new Error(`Workbook "${file.name}" has no sheets.`);
    }

    let extractedResult: ReturnType<typeof extractRawGridRows> | null = null;
    let lastError: Error | null = null;
    for (const sheetName of sheetNames) {
      const ws = wb.Sheets[sheetName];
      if (!ws || !ws['!ref']) continue;
      const rawArr = XLSX.utils.sheet_to_json<unknown[]>(ws, {
        header: 1,
        raw: true,
        defval: '',
      });
      const candidateGrid = rawArr.map((row) =>
        Array.isArray(row)
          ? row.map((cell) => {
              if (cell === null || cell === undefined) return '';
              return normalizeWhitespace(String(cell));
            })
          : []
      );
      try {
        extractedResult = extractRawGridRows(candidateGrid, roleHint, file.name);
        break;
      } catch (err) {
        lastError = err instanceof Error ? err : new Error(String(err));
      }
    }

    if (!extractedResult) {
      throw lastError ?? new Error(`Workbook "${file.name}" has no readable sheets.`);
    }

    onProgress?.({ percent: 100, rowsLoaded: extractedResult.rows.length });
    return {
      role: extractedResult.role,
      file,
      fileName: file.name,
      fileSize: file.size,
      sourceColumnName: extractedResult.sourceColumnName,
      rawRowCount: extractedResult.rawRowCount,
      validRowCount: extractedResult.rows.length,
      droppedInvalidMsisdn: extractedResult.droppedInvalidMsisdn,
      rows: extractedResult.rows,
    };
  }

    if (signal?.aborted) throw createAbortError();
    const extracted = extractRawGridRows(grid, roleHint, file.name);
    onProgress?.({ percent: 100, rowsLoaded: extracted.rows.length });
    return {
      role: extracted.role,
      file,
      fileName: file.name,
      fileSize: file.size,
      sourceColumnName: extracted.sourceColumnName,
      rawRowCount: extracted.rawRowCount,
      validRowCount: extracted.rows.length,
      droppedInvalidMsisdn: extracted.droppedInvalidMsisdn,
      rows: extracted.rows,
    };
}

export async function parseCustomerSourceFile(
  file: File,
  roleHint?: CustomerSourceRole,
  onProgress?: (progress: CustomerSourceParseProgress) => void,
  signal?: AbortSignal
): Promise<CustomerSourceFileEntry> {
  if (signal?.aborted) throw createAbortError();
  if (typeof Worker !== 'undefined') {
    return parseCustomerSourceFileInWorker(file, roleHint, onProgress, signal);
  }
  return parseCustomerSourceFileFallback(file, roleHint, onProgress, signal);
}

/**
 * Builds the single unified `customer_status` table (`MSISDN`, `customer_status`)
 * from:
 * 1. `All City Cold.csv` (`MSISDN`, `Lead_Source`) — Priority 1
 * 2. `Main Cohort.xlsx` (`MSISDN`, `Customer_Status_Details`) — Priority 2
 * Deduplicates by normalized integer `MSISDN`, preserving `All City Cold`'s
 * `Lead_Source` on overlap (and allowing non-empty `Main Cohort` to fill blanks).
 */
export function buildCustomerSourceDataset(
  allCityColdRows: CustomerSourceRow[],
  mainCohortRows: CustomerSourceRow[]
): CustomerSourceDataset {
  const seenMap = new Map<number, { idx: number; val: string }>();
  const allCitySeen = new Set<number>();
  const rows: Array<[number, string]> = [];
  let allCityCount = 0;
  let mainCohortCount = 0;
  let duplicatesRemoved = 0;
  let overlapCount = 0;

  // Priority 1: All City Cold.csv (MSISDN, Lead_Source)
  for (let i = 0; i < allCityColdRows.length; i++) {
    const item = allCityColdRows[i];
    const mInt = normalizeValidMsisdn(item.msisdn);
    if (mInt === null) continue;
    const cleanVal = normalizeWhitespace(item.sourceValue);
    const existing = seenMap.get(mInt);
    if (existing) {
      duplicatesRemoved++;
      if (!existing.val && cleanVal) {
        rows[existing.idx][1] = cleanVal;
        existing.val = cleanVal;
      }
      continue;
    }
    const idx = rows.length;
    seenMap.set(mInt, { idx, val: cleanVal });
    allCitySeen.add(mInt);
    rows.push([mInt, cleanVal]);
    allCityCount++;
  }

  // Priority 2: Main Cohort.xlsx (MSISDN, Customer_Status_Details)
  for (let i = 0; i < mainCohortRows.length; i++) {
    const item = mainCohortRows[i];
    const mInt = normalizeValidMsisdn(item.msisdn);
    if (mInt === null) continue;
    const cleanVal = normalizeWhitespace(item.sourceValue);
    const existing = seenMap.get(mInt);
    if (existing) {
      duplicatesRemoved++;
      if (allCitySeen.has(mInt)) {
        overlapCount++;
        continue;
      }
      if (!existing.val && cleanVal) {
        rows[existing.idx][1] = cleanVal;
        existing.val = cleanVal;
      }
      continue;
    }
    const idx = rows.length;
    seenMap.set(mInt, { idx, val: cleanVal });
    rows.push([mInt, cleanVal]);
    mainCohortCount++;
  }

  // Finalize blanks strictly to CUSTOMER_STATUS_FALLBACK ('created = 0')
  // (All City Cold blanks stayed isolated from Main Cohort via allCitySeen.)
  for (let i = 0; i < rows.length; i++) {
    if (!rows[i][1]) {
      rows[i][1] = CUSTOMER_STATUS_FALLBACK;
    }
  }

  return {
    headers: ['MSISDN', 'customer_status'],
    rows,
    totalInputRows: allCityColdRows.length + mainCohortRows.length,
    allCityCount,
    mainCohortCount,
    duplicatesRemoved,
    overlapCount,
  };
}

/**
 * Converts a deduplicated `CustomerSourceDataset` into an O(1) lookup map
 * from normalized 10-digit integer `MSISDN` to `customer_status`.
 * Preserves every MSISDN using `CUSTOMER_STATUS_FALLBACK` (`'created = 0'`) for blanks.
 */
export function buildCustomerStatusLookup(
  dataset: CustomerSourceDataset
): Map<number, string> {
  const map = new Map<number, string>();
  for (let i = 0; i < dataset.rows.length; i++) {
    const [msisdn, status] = dataset.rows[i];
    const clean = normalizeWhitespace(status);
    if (!map.has(msisdn)) {
      map.set(msisdn, clean || CUSTOMER_STATUS_FALLBACK);
    }
  }
  return map;
}

/**
 * High-speed single-pass lookup builder constructing both unified `csLookup`
 * (`All City Cold` > `Main Cohort` > `'created = 0'`) and `allCityColdLookup`
 * directly without intermediate dataset array allocations.
 */
export function buildCustomerSourceLookupsFast(
  allCityColdRows: CustomerSourceRow[],
  mainCohortRows: CustomerSourceRow[]
): {
  csLookup: Map<number, string>;
  allCityColdLookup: Map<number, string>;
} {
  const csLookup = new Map<number, string>();
  const allCityColdLookup = new Map<number, string>();

  // Priority 1: All City Cold.csv (MSISDN, Lead_Source)
  for (let i = 0; i < allCityColdRows.length; i++) {
    const item = allCityColdRows[i];
    const mInt = normalizeValidMsisdn(item.msisdn);
    if (mInt === null) continue;
    const cleanVal = normalizeWhitespace(item.sourceValue);
    const existing = allCityColdLookup.get(mInt);
    if (existing === undefined) {
      allCityColdLookup.set(mInt, cleanVal);
      csLookup.set(mInt, cleanVal);
    } else if (!existing && cleanVal) {
      allCityColdLookup.set(mInt, cleanVal);
      csLookup.set(mInt, cleanVal);
    }
  }

  // Priority 2: Main Cohort.xlsx (MSISDN, Customer_Status_Details)
  for (let i = 0; i < mainCohortRows.length; i++) {
    const item = mainCohortRows[i];
    const mInt = normalizeValidMsisdn(item.msisdn);
    if (mInt === null) continue;
    // All City Cold claims MSISDN (even when blank, which isolates to 'created = 0')
    if (allCityColdLookup.has(mInt)) continue;
    const cleanVal = normalizeWhitespace(item.sourceValue);
    const existing = csLookup.get(mInt);
    if (existing === undefined) {
      csLookup.set(mInt, cleanVal);
    } else if (!existing && cleanVal) {
      csLookup.set(mInt, cleanVal);
    }
  }

  // Finalize empty values strictly to CUSTOMER_STATUS_FALLBACK ('created = 0')
  allCityColdLookup.forEach((val, key) => {
    if (!val) {
      allCityColdLookup.set(key, CUSTOMER_STATUS_FALLBACK);
    }
  });
  csLookup.forEach((val, key) => {
    if (!val) {
      csLookup.set(key, CUSTOMER_STATUS_FALLBACK);
    }
  });

  return { csLookup, allCityColdLookup };
}

/**
 * Single shared resolver for looking up a normalized MSISDN against the
 * unified Customer Mapping Data lookup, falling back to `'created = 0'`.
 */
export function resolveCustomerStatusFromLookup(
  rawMsisdn: string | number | null | undefined,
  lookup: Map<number, string> | null | undefined,
  fallback = CUSTOMER_STATUS_FALLBACK
): string {
  if (!lookup || lookup.size === 0) return fallback;
  const mInt = normalizeValidMsisdn(rawMsisdn === null || rawMsisdn === undefined ? '' : String(rawMsisdn));
  if (mInt === null) return fallback;
  const mapped = lookup.get(mInt);
  if (mapped === undefined) return fallback;
  const clean = normalizeWhitespace(mapped);
  return clean || fallback;
}

/**
 * Automatically scans a selected folder's file list and maps the required
 * All City Cold.csv and Main Cohort.xlsx files using prioritized path/filename matching first.
 */
export async function autoMapCustomerSourceFolder(
  fileList: FileList | File[]
): Promise<{
  allCityCold: CustomerSourceFileEntry | null;
  mainCohort: CustomerSourceFileEntry | null;
  errors: string[];
}> {
  const discovered = discoverCustomerSourceFiles(fileList);
  const errors: string[] = [];

  const [allCityCold, mainCohort] = await Promise.all([
    discovered.allCityCold
      ? parseCustomerSourceFile(discovered.allCityCold.file, 'allCityCold').catch((err) => {
          errors.push(
            err instanceof Error ? err.message : `Failed to load ${discovered.allCityCold!.fileName}`
          );
          return null;
        })
      : Promise.resolve(null),
    discovered.mainCohort
      ? parseCustomerSourceFile(discovered.mainCohort.file, 'mainCohort').catch((err) => {
          errors.push(
            err instanceof Error ? err.message : `Failed to load ${discovered.mainCohort!.fileName}`
          );
          return null;
        })
      : Promise.resolve(null),
  ]);

  return { allCityCold, mainCohort, errors };
}

export async function exportCustomerSourceCsv(
  dataset: CustomerSourceDataset,
  fileBaseName = 'customer_status'
): Promise<void> {
  const chunks: string[] = ['\uFEFFMSISDN,customer_status\r\n'];
  const BATCH = 5000;
  let buf = '';
  for (let i = 0; i < dataset.rows.length; i++) {
    const [msisdn, status] = dataset.rows[i];
    buf += `${msisdn},${escapeCsvCell(normalizeWhitespace(status))}\r\n`;
    if ((i + 1) % BATCH === 0) {
      chunks.push(buf);
      buf = '';
    }
  }
  if (buf) chunks.push(buf);
  const blob = new Blob(chunks, { type: 'text/csv;charset=utf-8;' });
  const { triggerBlobDownload } = await import('./saveFile');
  triggerBlobDownload(blob, `${fileBaseName}.csv`);
}

export async function exportCustomerSourceXlsx(
  dataset: CustomerSourceDataset,
  fileBaseName = 'customer_status'
): Promise<void> {
  const [{ FastXlsxWriter }, { triggerBlobDownload }] = await Promise.all([
    import('./fastXlsx'),
    import('./saveFile'),
  ]);
  const writer = new FastXlsxWriter();
  const intStyle = writer.registerStyle('0');
  const textStyle = writer.registerStyle('@');
  writer.beginSheet('customer_status', ['MSISDN', 'customer_status'], [16, 32]);
  const types = [2, 1];
  const strVals = ['', ''];
  const numVals = [0, 0];
  const styles = [intStyle, textStyle];
  for (let i = 0; i < dataset.rows.length; i++) {
    const [msisdn, status] = dataset.rows[i];
    numVals[0] = msisdn;
    strVals[1] = normalizeWhitespace(status);
    writer.appendTypedRow(types, strVals, numVals, styles, 2);
  }
  await writer.finishSheet();
  const blob = await writer.buildBlob();
  triggerBlobDownload(blob, `${fileBaseName}.xlsx`);
}
