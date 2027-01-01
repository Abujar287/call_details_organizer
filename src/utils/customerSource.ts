import { escapeCsvCell, normalizeHeaderKey, normalizeWhitespace } from './formatters';
import { normalizeValidMsisdn } from './msisdn';

export const ALL_CITY_COLD_PATH =
  'H:\\My Drive\\Python\\Telesales_Lead\\Extra_File\\All City Cold.csv';
export const MAIN_COHORT_PATH =
  'H:\\My Drive\\Python\\Telesales_Lead\\Main Cohort.xlsx';
export const CUSTOMER_STATUS_FALLBACK = 'Created=0';

export type CustomerSourceRole = 'allCityCold' | 'mainCohort';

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
    requiredColumns: ['ms_isdn', 'lead_source'],
    priority: 1,
  },
  mainCohort: {
    role: 'mainCohort',
    label: 'Main Cohort',
    fileName: 'Main Cohort.xlsx',
    expectedPath: MAIN_COHORT_PATH,
    requiredColumns: ['ms_isdn', 'customer_status_details'],
    priority: 2,
  },
};

export interface CustomerSourceRow {
  msisdn: number;
  sourceValue: string;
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

export interface CustomerSourceDataset {
  headers: ['ms_isdn', 'customer_source'];
  rows: Array<[number, string]>;
  totalInputRows: number;
  allCityCount: number;
  mainCohortCount: number;
  duplicatesRemoved: number;
  overlapCount: number;
}

const MSISDN_HEADER_KEYS = new Set([
  'msisdn',
  'phonenumber',
  'phone',
  'mobile',
  'mobileno',
  'customernumber',
  'customermsisdn',
]);

const LEAD_SOURCE_HEADER_KEYS = new Set(['leadsource', 'source', 'customersource']);

const CUSTOMER_STATUS_DETAILS_KEYS = new Set([
  'customerstatusdetails',
  'customerstatusdetail',
  'leadstatusfinal',
  'leadstatus',
  'latestleadstatus',
  'lateststatus',
  'customerstatus',
]);

export function detectCustomerSourceRoleFromFileName(
  fileName: string
): CustomerSourceRole | null {
  const norm = normalizeWhitespace(fileName).toLowerCase();
  if (norm.startsWith('telesales_call_details') || norm.startsWith('telesales call details')) {
    return null;
  }
  if (
    norm.includes('all city') ||
    norm.includes('allcity') ||
    norm.includes('all_city') ||
    norm.includes('cold')
  ) {
    return 'allCityCold';
  }
  if (
    norm.includes('main cohort') ||
    norm.includes('maincohort') ||
    norm.includes('main_cohort') ||
    norm.includes('cohort') ||
    norm.includes('main code') ||
    norm.includes('maincode') ||
    norm.includes('main_code')
  ) {
    return 'mainCohort';
  }
  return null;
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
  const maxProbe = Math.min(4, grid.length);
  for (let r = 0; r < maxProbe; r++) {
    const count = (grid[r] ?? []).reduce(
      (acc, cell) => acc + (normalizeWhitespace(cell) ? 1 : 0),
      0
    );
    if (count > bestCount) {
      bestCount = count;
      headerIdx = r;
    }
  }

  const headers = (grid[headerIdx] ?? []).map((h) => normalizeWhitespace(h));
  const msisdnIdx = findMsisdnIndex(headers);
  const leadSourceIdx = findColumnIndexByKeys(headers, LEAD_SOURCE_HEADER_KEYS);
  const cohortStatusIdx = findColumnIndexByKeys(headers, CUSTOMER_STATUS_DETAILS_KEYS);

  let role: CustomerSourceRole | null = roleHint ?? detectCustomerSourceRoleFromFileName(fileName);
  if (!role) {
    if (leadSourceIdx >= 0 && cohortStatusIdx < 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0 && leadSourceIdx < 0) role = 'mainCohort';
    else if (leadSourceIdx >= 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0) role = 'mainCohort';
  }

  if (!role) {
    throw new Error(
      `Could not identify "${fileName}". Expected All City Cold.csv (ms_isdn, lead_source) or Main Cohort.xlsx (ms_isdn, customer_status_details).`
    );
  }

  if (msisdnIdx < 0) {
    throw new Error(`Missing required "ms_isdn" column in "${fileName}".`);
  }

  const valueIdx = role === 'allCityCold' ? leadSourceIdx : cohortStatusIdx;
  const expectedColName =
    role === 'allCityCold' ? 'lead_source' : 'customer_status_details';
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

export async function parseCustomerSourceFile(
  file: File,
  roleHint?: CustomerSourceRole
): Promise<CustomerSourceFileEntry> {
  const lower = file.name.toLowerCase();
  const isCsv = lower.endsWith('.csv');
  const isExcel = lower.endsWith('.xlsx') || lower.endsWith('.xls');
  if (!isCsv && !isExcel) {
    throw new Error(
      `Unsupported file "${file.name}". Please upload CSV, XLSX, or XLS.`
    );
  }

  let grid: string[][] = [];
  if (isCsv) {
    const [PapaMod, text] = await Promise.all([import('papaparse'), file.text()]);
    const Papa = PapaMod.default ?? PapaMod;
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
    const XLSX = (XLSXMod as unknown as { default?: typeof XLSXMod }).default ?? XLSXMod;
    const wb = XLSX.read(buf, {
      type: 'array',
      cellDates: false,
      cellText: true,
      cellNF: false,
      cellStyles: false,
    });
    const firstSheetName = wb.SheetNames[0];
    if (!firstSheetName) {
      throw new Error(`Workbook "${file.name}" has no sheets.`);
    }
    const ws = wb.Sheets[firstSheetName];
    if (!ws || !ws['!ref']) {
      throw new Error(`Sheet "${firstSheetName}" in "${file.name}" is empty.`);
    }
    const rawArr = XLSX.utils.sheet_to_json<unknown[]>(ws, {
      header: 1,
      raw: true,
      defval: '',
    });
    grid = rawArr.map((row) =>
      Array.isArray(row)
        ? row.map((cell) => {
            if (cell === null || cell === undefined) return '';
            return normalizeWhitespace(String(cell));
          })
        : []
    );
  }

  const extracted = extractRawGridRows(grid, roleHint, file.name);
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

/**
 * Builds the deduplicated `customer_source` dataset:
 * 1. Stacks `(ms_isdn, lead_source)` from All City Cold.csv FIRST (highest priority).
 * 2. Stacks `(ms_isdn, customer_status_details)` from Main Cohort.xlsx SECOND.
 * 3. Deduplicates by normalized integer `ms_isdn`, keeping the first occurrence so
 *    All City Cold.csv's `lead_source` wins on overlap.
 */
export function buildCustomerSourceDataset(
  allCityColdRows: CustomerSourceRow[],
  mainCohortRows: CustomerSourceRow[]
): CustomerSourceDataset {
  const seen = new Set<number>();
  const allCitySeen = new Set<number>();
  const rows: Array<[number, string]> = [];
  let duplicatesRemoved = 0;
  let overlapCount = 0;

  // Priority 1: All City Cold.csv (lead_source)
  for (let i = 0; i < allCityColdRows.length; i++) {
    const item = allCityColdRows[i];
    const mInt = normalizeValidMsisdn(item.msisdn);
    if (mInt === null) continue;
    const cleanVal = normalizeWhitespace(item.sourceValue);
    if (seen.has(mInt)) {
      duplicatesRemoved++;
      continue;
    }
    seen.add(mInt);
    allCitySeen.add(mInt);
    rows.push([mInt, cleanVal]);
  }
  const allCityCount = rows.length;

  // Priority 2: Main Cohort.xlsx (customer_status_details)
  for (let i = 0; i < mainCohortRows.length; i++) {
    const item = mainCohortRows[i];
    const mInt = normalizeValidMsisdn(item.msisdn);
    if (mInt === null) continue;
    const cleanVal = normalizeWhitespace(item.sourceValue);
    if (seen.has(mInt)) {
      duplicatesRemoved++;
      if (allCitySeen.has(mInt)) overlapCount++;
      continue;
    }
    seen.add(mInt);
    rows.push([mInt, cleanVal]);
  }
  const mainCohortCount = rows.length - allCityCount;

  return {
    headers: ['ms_isdn', 'customer_source'],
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
 * from normalized 10-digit integer `ms_isdn` to `customer_source` status.
 */
export function buildCustomerStatusLookup(
  dataset: CustomerSourceDataset
): Map<number, string> {
  const map = new Map<number, string>();
  for (let i = 0; i < dataset.rows.length; i++) {
    const [msisdn, source] = dataset.rows[i];
    const clean = normalizeWhitespace(source);
    if (!map.has(msisdn) && clean) {
      map.set(msisdn, clean);
    }
  }
  return map;
}

const VALID_EXTRA_EXT_RE = /\.(csv|xlsx|xls)$/i;

/**
 * Automatically scans a selected folder's file list and maps the required
 * All City Cold / All City Code and Main Cohort / Main Code files without manual selection.
 */
export async function autoMapCustomerSourceFolder(
  fileList: FileList | File[]
): Promise<{
  allCityCold: CustomerSourceFileEntry | null;
  mainCohort: CustomerSourceFileEntry | null;
  errors: string[];
}> {
  const candidates = Array.from(fileList).filter(
    (f) => !f.name.startsWith('~$') && VALID_EXTRA_EXT_RE.test(f.name)
  );
  let allCityCold: CustomerSourceFileEntry | null = null;
  let mainCohort: CustomerSourceFileEntry | null = null;
  const errors: string[] = [];

  // Pass 1: match by filename (prioritize exact matches first)
  const unmatched: File[] = [];
  for (const file of candidates) {
    const role = detectCustomerSourceRoleFromFileName(file.name);
    if (role === 'allCityCold' && !allCityCold) {
      try {
        allCityCold = await parseCustomerSourceFile(file, 'allCityCold');
      } catch (err) {
        errors.push(err instanceof Error ? err.message : `Failed to load ${file.name}`);
      }
    } else if (role === 'mainCohort' && !mainCohort) {
      try {
        mainCohort = await parseCustomerSourceFile(file, 'mainCohort');
      } catch (err) {
        errors.push(err instanceof Error ? err.message : `Failed to load ${file.name}`);
      }
    } else if (!role) {
      unmatched.push(file);
    }
  }

  // Pass 2: if either required file wasn't matched by filename, auto-detect by headers
  // (skipping daily telesales_call_details files to avoid unnecessary workbook reads)
  if (!allCityCold || !mainCohort) {
    for (const file of unmatched) {
      if (allCityCold && mainCohort) break;
      const lower = file.name.toLowerCase();
      if (lower.startsWith('telesales_call_details') || lower.startsWith('telesales call details')) {
        continue;
      }
      try {
        const entry = await parseCustomerSourceFile(file);
        if (entry.role === 'allCityCold' && !allCityCold) {
          allCityCold = entry;
        } else if (entry.role === 'mainCohort' && !mainCohort) {
          mainCohort = entry;
        }
      } catch {
        // Ignore unrelated files inside the folder
      }
    }
  }

  return { allCityCold, mainCohort, errors };
}

export async function exportCustomerSourceCsv(
  dataset: CustomerSourceDataset,
  fileBaseName = 'customer_source'
): Promise<void> {
  const chunks: string[] = ['\uFEFFms_isdn,customer_source\r\n'];
  const BATCH = 5000;
  let buf = '';
  for (let i = 0; i < dataset.rows.length; i++) {
    const [msisdn, source] = dataset.rows[i];
    buf += `${msisdn},${escapeCsvCell(normalizeWhitespace(source))}\r\n`;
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
  fileBaseName = 'customer_source'
): Promise<void> {
  const [{ FastXlsxWriter }, { triggerBlobDownload }] = await Promise.all([
    import('./fastXlsx'),
    import('./saveFile'),
  ]);
  const writer = new FastXlsxWriter();
  const intStyle = writer.registerStyle('0');
  const textStyle = writer.registerStyle('@');
  writer.beginSheet('customer_source', ['ms_isdn', 'customer_source'], [16, 30]);
  const types = [2, 1];
  const strVals = ['', ''];
  const numVals = [0, 0];
  const styles = [intStyle, textStyle];
  for (let i = 0; i < dataset.rows.length; i++) {
    const [msisdn, source] = dataset.rows[i];
    numVals[0] = msisdn;
    strVals[1] = normalizeWhitespace(source);
    writer.appendTypedRow(types, strVals, numVals, styles, 2);
  }
  await writer.finishSheet();
  const blob = await writer.buildBlob();
  triggerBlobDownload(blob, `${fileBaseName}.xlsx`);
}
