import { normalizeHeaderKey, normalizeWhitespace } from './formatters';

export type CustomerSourceRole = 'allCityCold' | 'mainCohort';

export const MSISDN_HEADER_KEYS = new Set([
  'msisdn',
  'msisdnno',
  'msisdnnumber',
  'customermsisdn',
  'customernumber',
  'customerphone',
  'customercontact',
  'phonenumber',
  'phoneno',
  'phone',
  'mobilenumber',
  'mobileno',
  'mobile',
  'contactnumber',
  'contactno',
  'subscriberid',
  'subscriberno',
]);

export const LEAD_SOURCE_HEADER_KEYS = new Set([
  'leadsource',
  'leadsourcefinal',
]);

export const CUSTOMER_STATUS_DETAILS_KEYS = new Set([
  'customerstatusdetails',
  'customerstatusdetail',
  'finalcustomerstatus',
  'leadstatusfinal',
  'leadstatus',
  'latestleadstatus',
  'lateststatus',
  'customerstatus',
  'cohortstatus',
  'statusdetails',
]);

export const MAX_CUSTOMER_SOURCE_HEADER_PROBE_ROWS = 30;

export type DenseOrSparseSheetCell = { t?: string; v?: unknown; w?: string };

/**
 * Extracts dense row arrays from a SheetJS worksheet across both
 * `xlsx@0.18.x` (where dense sheets ARE an array of rows `ws[r][c]`)
 * and `xlsx@0.19+` (where dense sheets store rows under `ws['!data']`).
 */
export function getSheetDenseRows(
  ws: Record<string, unknown> | undefined
): Array<Array<DenseOrSparseSheetCell | undefined>> | null {
  if (!ws) return null;
  if (Array.isArray(ws)) {
    return ws as unknown as Array<Array<DenseOrSparseSheetCell | undefined>>;
  }
  const bangData = ws['!data'];
  if (Array.isArray(bangData)) {
    return bangData as Array<Array<DenseOrSparseSheetCell | undefined>>;
  }
  return null;
}

/**
 * Cleans BOM, invisible zero-width chars, NBSP, and repeated whitespace from raw header strings.
 */
export function cleanCustomerSourceHeader(raw: string | null | undefined): string {
  return normalizeWhitespace(raw ?? '')
    .replace(/^[\uFEFF\u200B-\u200D\u2060]+/, '')
    .replace(/[\uFEFF\u200B-\u200D\u2060]+$/g, '')
    .trim();
}

export function normalizeCustomerSourceHeaderKey(raw: string | null | undefined): string {
  return normalizeHeaderKey(cleanCustomerSourceHeader(raw));
}

export function findCustomerSourceColumnIndexByKeys(
  headers: string[],
  keys: Set<string>
): number {
  for (let i = 0; i < headers.length; i++) {
    if (keys.has(normalizeCustomerSourceHeaderKey(headers[i]))) return i;
  }
  return -1;
}

export function findCustomerSourceMsisdnIndex(headers: string[]): number {
  const exact = findCustomerSourceColumnIndexByKeys(headers, MSISDN_HEADER_KEYS);
  if (exact >= 0) return exact;
  for (let i = 0; i < headers.length; i++) {
    const key = normalizeCustomerSourceHeaderKey(headers[i]);
    if (!key) continue;
    if (key.includes('msisdn') || key.includes('mobilenum') || key.includes('phonenum')) {
      return i;
    }
  }
  return -1;
}

export function findCustomerSourceStatusDetailsIndex(headers: string[]): number {
  const exact = findCustomerSourceColumnIndexByKeys(headers, CUSTOMER_STATUS_DETAILS_KEYS);
  if (exact >= 0) return exact;
  for (let i = 0; i < headers.length; i++) {
    const key = normalizeCustomerSourceHeaderKey(headers[i]);
    if (key && key.includes('customerstatus')) return i;
  }
  return -1;
}

export function findCustomerSourceLeadSourceIndex(headers: string[]): number {
  const exact = findCustomerSourceColumnIndexByKeys(headers, LEAD_SOURCE_HEADER_KEYS);
  if (exact >= 0) return exact;
  for (let i = 0; i < headers.length; i++) {
    const key = normalizeCustomerSourceHeaderKey(headers[i]);
    if (key && key.includes('leadsource')) return i;
  }
  return -1;
}

export function pickCustomerSourceHeaderRowIndex(grid: string[][]): number {
  const maxProbe = Math.min(MAX_CUSTOMER_SOURCE_HEADER_PROBE_ROWS, grid.length);
  let firstMsisdnOnly = -1;
  let firstValueOnly = -1;
  let bestCount = 0;
  let bestCountIdx = 0;

  for (let r = 0; r < maxProbe; r++) {
    const rowCells = (grid[r] ?? []).map((cell) => cleanCustomerSourceHeader(cell));
    const hasMsisdn = findCustomerSourceMsisdnIndex(rowCells) >= 0;
    const hasValue =
      findCustomerSourceLeadSourceIndex(rowCells) >= 0 ||
      findCustomerSourceStatusDetailsIndex(rowCells) >= 0;

    if (hasMsisdn && hasValue) {
      return r;
    }
    if (hasMsisdn && firstMsisdnOnly < 0) {
      firstMsisdnOnly = r;
    }
    if (hasValue && firstValueOnly < 0) {
      firstValueOnly = r;
    }
    let nonEmpty = 0;
    for (let c = 0; c < rowCells.length; c++) {
      if (rowCells[c]) nonEmpty++;
    }
    if (nonEmpty > bestCount) {
      bestCount = nonEmpty;
      bestCountIdx = r;
    }
  }

  if (firstMsisdnOnly >= 0) return firstMsisdnOnly;
  if (firstValueOnly >= 0) return firstValueOnly;
  return bestCountIdx;
}

export function resolveCustomerSourceColumns(
  headers: string[],
  roleHint: CustomerSourceRole | undefined,
  fileName: string,
  diagnosticDetail?: string
): {
  role: CustomerSourceRole;
  msisdnIdx: number;
  valueIdx: number;
  sourceColumnName: string;
} {
  const cleanedHeaders = headers.map((h) => cleanCustomerSourceHeader(h));
  const msisdnIdx = findCustomerSourceMsisdnIndex(cleanedHeaders);
  const leadSourceIdx = findCustomerSourceLeadSourceIndex(cleanedHeaders);
  const cohortStatusIdx = findCustomerSourceStatusDetailsIndex(cleanedHeaders);

  let role: CustomerSourceRole | null =
    roleHint ?? detectCustomerSourceRoleFromFileName(fileName);
  if (!role) {
    if (leadSourceIdx >= 0 && cohortStatusIdx < 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0 && leadSourceIdx < 0) role = 'mainCohort';
    else if (leadSourceIdx >= 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0) role = 'mainCohort';
  }

  const suffix = diagnosticDetail ? ` (${diagnosticDetail})` : '';

  if (!role) {
    throw new Error(
      `Could not identify "${fileName}". Expected All City Cold.csv (MSISDN, Lead_Source) or Main Cohort.xlsx (MSISDN, Customer_Status_Details).${suffix}`
    );
  }
  if (msisdnIdx < 0) {
    throw new Error(`Missing required "MSISDN" column in "${fileName}".${suffix}`);
  }

  const valueIdx = role === 'allCityCold' ? leadSourceIdx : cohortStatusIdx;
  const expectedColName =
    role === 'allCityCold' ? 'Lead_Source' : 'Customer_Status_Details';
  if (valueIdx < 0) {
    throw new Error(`Missing required "${expectedColName}" column in "${fileName}".${suffix}`);
  }

  return {
    role,
    msisdnIdx,
    valueIdx,
    sourceColumnName: cleanedHeaders[valueIdx] || expectedColName,
  };
}

export function orderCustomerSourceSheetNames(
  sheetNames: string[],
  roleHint?: CustomerSourceRole
): string[] {
  if (sheetNames.length <= 1) return [...sheetNames];
  const scoreSheet = (name: string, idx: number): number => {
    const n = normalizeCustomerSourceHeaderKey(name);
    let score = 0;
    if (roleHint === 'mainCohort') {
      if (n.includes('maincohort') || n.includes('cohort')) score += 50;
    } else if (roleHint === 'allCityCold') {
      if (n.includes('allcitycold') || n.includes('allcity') || n.includes('cold')) score += 50;
    }
    if (n === 'sheet1' || n === 'data' || n === 'main') score += 10;
    if (
      n.includes('summary') ||
      n.includes('readme') ||
      n.includes('instruction') ||
      n.includes('pivot') ||
      n.includes('note')
    ) {
      score -= 30;
    }
    return score - idx * 0.01;
  };
  return sheetNames
    .map((name, idx) => ({ name, idx, score: scoreSheet(name, idx) }))
    .sort((a, b) => b.score - a.score || a.idx - b.idx)
    .map((entry) => entry.name);
}

const EXT_SUFFIX_RE = /\.(xlsx|xls|csv)$/i;

export function isOnlyTelesalesAndKamOrderFileName(fileName: string): boolean {
  const norm = normalizeWhitespace(fileName).toLowerCase();
  if (!norm) return false;
  return (
    norm.includes('only_telesales_and_kam_order') ||
    norm.includes('only telesales and kam order') ||
    /only[\s_-]*telesales[\s_-]*and[\s_-]*kam[\s_-]*order/i.test(fileName)
  );
}

export function detectCustomerSourceRoleFromFileName(
  fileName: string
): CustomerSourceRole | null {
  const norm = normalizeWhitespace(fileName).toLowerCase();
  if (!norm || norm.startsWith('~$') || norm.startsWith('._') || norm.startsWith('.')) {
    return null;
  }

  // Strictly reserved for File Organizer -> Required Data Folder
  if (isOnlyTelesalesAndKamOrderFileName(fileName)) {
    return null;
  }

  // Never misclassify call details or raw internal cold-call logs as mapping files
  if (
    norm.startsWith('telesales_call_details') ||
    norm.startsWith('telesales call details') ||
    norm.includes('call details') ||
    norm.includes('call_details') ||
    norm.includes('internal cold') ||
    norm.includes('cold call') ||
    norm.includes('cold_call') ||
    norm.includes('call raw') ||
    norm.includes('call_raw')
  ) {
    return null;
  }

  const stem = norm.replace(EXT_SUFFIX_RE, '').trim();

  if (
    stem === 'all city cold' ||
    stem === 'allcitycold' ||
    stem === 'all_city_cold' ||
    norm.includes('all city cold') ||
    norm.includes('allcitycold') ||
    norm.includes('all_city_cold') ||
    norm.includes('all city code') ||
    norm.includes('allcitycode') ||
    norm.includes('all_city_code') ||
    norm.includes('all city') ||
    norm.includes('allcity') ||
    norm.includes('all_city')
  ) {
    return 'allCityCold';
  }

  if (
    stem === 'main cohort' ||
    stem === 'maincohort' ||
    stem === 'main_cohort' ||
    norm.includes('main cohort') ||
    norm.includes('maincohort') ||
    norm.includes('main_cohort') ||
    norm.includes('main code') ||
    norm.includes('maincode') ||
    norm.includes('main_code') ||
    norm.includes('cohort')
  ) {
    return 'mainCohort';
  }

  return null;
}

export function scoreCustomerSourceCandidate(
  file: File,
  role: CustomerSourceRole
): number {
  const nameLower = normalizeWhitespace(file.name).toLowerCase();
  const rel = normalizeWhitespace(
    (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name
  )
    .toLowerCase()
    .replace(/\\/g, '/');
  const stem = nameLower.replace(EXT_SUFFIX_RE, '').trim();
  const isCsv = nameLower.endsWith('.csv');
  const isXlsx = nameLower.endsWith('.xlsx');

  if (role === 'allCityCold') {
    if (rel.endsWith('/extra_file/all city cold.csv')) return 120;
    if (nameLower === 'all city cold.csv') return 110;
    if (stem === 'all city cold' || stem === 'all_city_cold' || stem === 'allcitycold') {
      return isCsv ? 100 : 85;
    }
    if (rel.includes('/extra_file/') && (nameLower.includes('all city') || nameLower.includes('all_city'))) {
      return isCsv ? 80 : 70;
    }
    if (nameLower.includes('all city cold') || nameLower.includes('all_city_cold')) {
      return isCsv ? 75 : 65;
    }
    if (nameLower.includes('all city') || nameLower.includes('all_city') || nameLower.includes('allcity')) {
      return isCsv ? 55 : 45;
    }
    return 0;
  }

  // mainCohort
  if (nameLower === 'main cohort.xlsx') return 120;
  if (stem === 'main cohort' || stem === 'main_cohort' || stem === 'maincohort') {
    return isXlsx ? 105 : 90;
  }
  if (nameLower.includes('main cohort') || nameLower.includes('main_cohort') || nameLower.includes('maincohort')) {
    return isXlsx ? 85 : 75;
  }
  if (nameLower.includes('main code') || nameLower.includes('main_code') || nameLower.includes('maincode')) {
    return isXlsx ? 65 : 55;
  }
  if (nameLower.includes('cohort')) {
    return 40;
  }
  return 0;
}
