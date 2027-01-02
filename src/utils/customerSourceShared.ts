import { normalizeWhitespace } from './formatters';

export type CustomerSourceRole = 'allCityCold' | 'mainCohort';

export const MSISDN_HEADER_KEYS = new Set([
  'msisdn',
  'phonenumber',
  'phone',
  'mobile',
  'mobileno',
  'customernumber',
  'customermsisdn',
]);

export const LEAD_SOURCE_HEADER_KEYS = new Set([
  'leadsource',
]);

export const CUSTOMER_STATUS_DETAILS_KEYS = new Set([
  'customerstatusdetails',
  'customerstatusdetail',
  'leadstatusfinal',
  'leadstatus',
  'latestleadstatus',
  'lateststatus',
  'customerstatus',
]);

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
