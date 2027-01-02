import type { ReferenceFileRole } from './customerMappingConstants';
import { detectCustomerSourceRoleFromFileName } from './customerSourceShared';
import { isNullLikeValue } from './formatters';

export type LeadStatusGroup = 'Acquisition' | 'Old Customer';

export type LeadStatusMapping = Record<string, LeadStatusGroup>;

export {
  LEAD_SOURCE_FILTER_OPTIONS,
  type LeadSourceFilterKey,
  type ReferenceFileRole,
} from './customerMappingConstants';
export { isNullLikeValue };

export type BaseAnswerRatioTier =
  | 'Ultra Active'
  | 'High Connected'
  | 'Steady Connected'
  | 'Low Connected'
  | 'Poor Connected'
  | 'No Answer';

export function isZeroServeColdCohort(raw: string | null | undefined): boolean {
  if (!raw) return false;
  const norm = raw.trim().toLowerCase().replace(/[_-]+/g, ' ').replace(/\s+/g, ' ');
  return (
    norm === 'zero serve cold' ||
    norm === 'zero served cold' ||
    norm === '0 serve cold' ||
    norm === '0 served cold' ||
    norm === '0 serve' ||
    norm === 'zero serve'
  );
}

export function computeBaseAnswerRatioTier(
  dialed: number | null | undefined,
  ans: number | null | undefined
): BaseAnswerRatioTier {
  if (
    dialed === null ||
    dialed === undefined ||
    !Number.isFinite(dialed) ||
    dialed <= 0 ||
    ans === null ||
    ans === undefined ||
    !Number.isFinite(ans)
  ) {
    return 'No Answer';
  }
  const safeAns = Math.max(0, ans);
  const scaled = safeAns * 100;
  if (scaled >= 80 * dialed) return 'Ultra Active';
  if (scaled >= 60 * dialed) return 'High Connected';
  if (scaled >= 40 * dialed) return 'Steady Connected';
  if (scaled >= 20 * dialed) return 'Low Connected';
  return 'Poor Connected';
}

export type CustomerCategorySuffix =
  | 'Regular Lead'
  | 'Internal Acquisition Lead'
  | 'External Acquisition Lead';

export function isExplicitCreateZeroStatus(raw: string | null | undefined): boolean {
  const trimmed = (raw ?? '').trim();
  if (!trimmed || isNullLikeValue(trimmed)) return false;
  const key = normalizeLeadKey(trimmed);
  const collapsed = key.replace(/[_–—-]+/g, ' ').replace(/\s+/g, ' ').trim();
  return INTERNAL_CREATE_ZERO_RE.test(key) || INTERNAL_CREATE_ZERO_RE.test(collapsed);
}

export function isInternalCreateZeroStatus(raw: string | null | undefined): boolean {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) return true;
  const key = normalizeLeadKey(trimmed);
  const collapsed = key.replace(/[_–—-]+/g, ' ').replace(/\s+/g, ' ').trim();
  return INTERNAL_CREATE_ZERO_RE.test(key) || INTERNAL_CREATE_ZERO_RE.test(collapsed);
}

/**
 * Derives the strict Category suffix from the resolved Customer / Lead Status:
 * - 'Regular Lead': records within the "0 Surv Gold" to "20+ Surv" range (and app variants)
 * - 'Internal Acquisition Lead': ONLY when status/fallback is "created = 0" (or empty/legacy Create Zero)
 * - 'External Acquisition Lead': all remaining records/statuses
 */
export function deriveCustomerCategorySuffix(
  rawStatus: string | null | undefined,
  opts?: {
    lifetimeServed?: number | null;
    isZeroServeCold?: boolean;
  }
): CustomerCategorySuffix {
  if (opts?.isZeroServeCold) return 'Regular Lead';

  const trimmed = (rawStatus ?? '').trim();
  if (!trimmed) return 'Internal Acquisition Lead';

  if (trimmed === 'Regular Lead' || isOldCustomerStatus(trimmed)) {
    return 'Regular Lead';
  }
  const key = normalizeLeadKey(trimmed);
  const collapsed = key.replace(/[_–—-]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (
    INTERNAL_CREATE_ZERO_RE.test(key) ||
    INTERNAL_CREATE_ZERO_RE.test(collapsed) ||
    trimmed === 'Internal Lead'
  ) {
    return 'Internal Acquisition Lead';
  }
  if (REGULAR_SERVED_COHORT_RE.test(collapsed)) {
    return 'Regular Lead';
  }

  return 'External Acquisition Lead';
}

export function computeCustomerLevel(
  dialed: number | null | undefined,
  ans: number | null | undefined,
  opts?: {
    lifetimeServed?: number | null;
    isZeroServeCold?: boolean;
    leadSourceLabel?: string | null;
  }
): string {
  const baseTier = computeBaseAnswerRatioTier(dialed, ans);
  if (baseTier === 'No Answer') return 'No Answer';

  const suffix = deriveCustomerCategorySuffix(opts?.leadSourceLabel, {
    lifetimeServed: opts?.lifetimeServed,
    isZeroServeCold: opts?.isZeroServeCold,
  });
  return `${baseTier} ${suffix}`;
}

export const DEFAULT_LEAD_STATUS_MAP: LeadStatusMapping = {
  // Acquisition
  '30+ S AQN Number': 'Acquisition',
  '45+ AQN CTG': 'Acquisition',
  '45+ AQN DHK': 'Acquisition',
  '45+ AQN DHK gp star': 'Acquisition',
  '45+ AQN DHK H&C': 'Acquisition',
  '45+ AQN DHK H&C Female': 'Acquisition',
  '45+ AQN DHK Pathao': 'Acquisition',
  '45+ S AQN Created=0': 'Acquisition',
  '45+ S AQN CTG': 'Acquisition',
  '45+ S AQN DHK': 'Acquisition',
  '45+ S AQN DHK Daraz': 'Acquisition',
  '45+ S AQN DHK gp star': 'Acquisition',
  '45+ S AQN DHK H&C': 'Acquisition',
  '45+ S AQN DHK H&C Female': 'Acquisition',
  '45+ S AQN DHK Pathao': 'Acquisition',
  '45+ S AQN New Reg Apr25': 'Acquisition',
  '45+ S AQN New Reg Aug25': 'Acquisition',
  '45+ S AQN New Reg Dec25': 'Acquisition',
  '45+ S AQN New Reg Feb25': 'Acquisition',
  '45+ S AQN New Reg Jan25': 'Acquisition',
  '45+ S AQN New Reg Jul25': 'Acquisition',
  '45+ S AQN New Reg Jun25': 'Acquisition',
  '45+ S AQN New Reg Mar25': 'Acquisition',
  '45+ S AQN New Reg May25': 'Acquisition',
  '45+ S AQN New Reg Nov25': 'Acquisition',
  '45+ S AQN New Reg Oct25': 'Acquisition',
  '45+ S AQN New Reg Sep25': 'Acquisition',
  '45+AQN DHK': 'Acquisition',
  '45+AQN DHK gp star': 'Acquisition',
  '45+AQN DHK H&C': 'Acquisition',
  '45+AQN DHK H&C Female': 'Acquisition',
  '45+AQN DHK Pathao': 'Acquisition',
  '45+S AQN DHK H&C': 'Acquisition',
  '45+S AQN DHK Pathao': 'Acquisition',
  'BAR': 'Acquisition',
  'created=0': 'Acquisition',
  'CTG': 'Acquisition',
  'CTG Pathao': 'Acquisition',
  'DHK': 'Acquisition',
  'DHK Daraz': 'Acquisition',
  'DHK gp star': 'Acquisition',
  'DHK H & Care Female': 'Acquisition',
  'DHK H&C': 'Acquisition',
  'DHK H&C Female': 'Acquisition',
  'DHK Pathao': 'Acquisition',
  'extra_dnd_list_lead': 'Acquisition',
  'IB called customer but non ordered': 'Acquisition',
  'ib_call_lead': 'Acquisition',
  'IB_called_customer_but_non_ordered': 'Acquisition',
  'Info call lead but non ordred': 'Acquisition',
  'Info_call_lead_but_non_ordred': 'Acquisition',
  'internal_cold': 'Acquisition',
  'JSR': 'Acquisition',
  'out_of_area': 'Acquisition',
  'reg this month': 'Acquisition',
  'reg_this_month': 'Acquisition',
  'Info_call_lead_but_non_ordered': 'Acquisition',
  '80+ S AQN DHK H&C Female': 'Acquisition',
  '80+ S AQN DHK gp star': 'Acquisition',
  '80+ S AQN DHK': 'Acquisition',
  '80+ S AQN DHK H&C': 'Acquisition',
  '80+ S AQN DHK Pathao': 'Acquisition',
  '80+ S AQN Created=0': 'Acquisition',
  '80+ S AQN DHK Daraz': 'Acquisition',
  'external_cold_lead': 'Acquisition',
  'info_call_lead': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg': 'Acquisition',
  '80+ S AQN CTG': 'Acquisition',
  '>30k order amount fahim bhai': 'Acquisition',
  'plus_80_sec_lead': 'Acquisition',
  'reg this month sheba credit': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Jan24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg May25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Aug25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Dec25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg May24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Jun25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Dec24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Jun24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Feb24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Mar24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Jan25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Mar25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Oct24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Oct25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Sep24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Sep25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Jul25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Nov25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Apr24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Aug24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Feb25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Apr25': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Jul24': 'Acquisition',
  '80+ S AQN 45+ S AQN New Reg Nov24': 'Acquisition',
  '80+ S AQN New Reg': 'Acquisition',
  'external_aqn_lead': 'Acquisition',
  '45+ S AQN New Reg': 'Acquisition',
  'From Fahim Bhai2': 'Acquisition',
  'AQN': 'Acquisition',
  'DHK Daraz Lead (Ragib Bhai)': 'Acquisition',
  'CTG Lead (Ragib Bhai)': 'Acquisition',
  'CTG Lead (Ahad Bhai)': 'Acquisition',
  'DHK Lead (Ahad Bhai)': 'Acquisition',
  'DHK Pathao Lead (Ragib Bhai)': 'Acquisition',
  'DHK H&C Lead (Micky Bhai)': 'Acquisition',
  'DHK H&C Female Lead (Micky Bhai)': 'Acquisition',
  'DHK GP Star Lead (Ragib Bhai)': 'Acquisition',
  'DHK Hunting Phase 1 Lead (Micky Bhai)': 'Acquisition',
  'DHK Lead (30k Order Amount From Fahim Bhai1)': 'Acquisition',
  'CTG Lead (30k Order Amount From Fahim Bhai1)': 'Acquisition',
  'DHK Lead (30k Order Amount From Fahim Bhai2)': 'Acquisition',
  'CTG Lead (30k Order Amount From Fahim Bhai2)': 'Acquisition',
  'DHK Lead (30k order amount fahim bha3)': 'Acquisition',
  'DHK Lead (30k order amount From Fahim Bhai3)': 'Acquisition',
  'CTG Lead (30k Order Amount From Fahim Bhai3)': 'Acquisition',

  // Old Customer (ONLY the 6 cohorts matching exact app naming/variants)
  '0 Surv Gold': 'Old Customer',
  '0 Served Gold': 'Old Customer',
  '0 Serve Gold': 'Old Customer',
  '0 Served cold': 'Old Customer',
  '0 Surv cold': 'Old Customer',
  '0 Serve cold': 'Old Customer',
  '1 Surv': 'Old Customer',
  '1 Served': 'Old Customer',
  '2-5 Surv': 'Old Customer',
  '2-5 Served': 'Old Customer',
  '6-10 Surv': 'Old Customer',
  '6-10 Served': 'Old Customer',
  '11-20 Surv': 'Old Customer',
  '11-20 Served': 'Old Customer',
  '20+ Surv': 'Old Customer',
  '20+ Served': 'Old Customer',

  // All other statuses classify as Acquisition Customer
  '0 Served': 'Acquisition',
  'acquisition_add_to_cart': 'Acquisition',
  'avg_order_gap_days_mapping (0-120 days)': 'Acquisition',
  'avg_order_gap_days_mapping (0-120 days) - beauty': 'Acquisition',
  'avg_order_gap_days_mapping (0-120 days) - clea...': 'Acquisition',
  'BAR existing': 'Acquisition',
  'Bucket Size >5000': 'Acquisition',
  'Car rental services lead': 'Acquisition',
  'CTG existing': 'Acquisition',
  'DHK existing': 'Acquisition',
  'existing_add_to_cart': 'Acquisition',
  'extra_regular_lead': 'Acquisition',
  'JSR existing': 'Acquisition',
  'Never_Ans': 'Acquisition',
  'never_ans_lead': 'Acquisition',
  'not_required_now': 'Acquisition',
  'not_required_now_lead': 'Acquisition',
  'regular_lead_but_too_much_poor_connected': 'Acquisition',
  'TS add to cart': 'Acquisition',
};

function normalizeLeadKey(raw: string): string {
  return raw.trim().replace(/\s+/g, ' ').toLowerCase();
}

export const AQN_LEAD_SOURCES: readonly string[] = [
  'DHK Daraz Lead (Ragib Bhai)',
  'CTG Lead (Ragib Bhai)',
  'CTG Lead (Ahad Bhai)',
  'DHK Lead (Ahad Bhai)',
  'DHK Pathao Lead (Ragib Bhai)',
  'DHK H&C Lead (Micky Bhai)',
  'DHK H&C Female Lead (Micky Bhai)',
  'DHK GP Star Lead (Ragib Bhai)',
  'DHK Hunting Phase 1 Lead (Micky Bhai)',
  'DHK Lead (30k Order Amount From Fahim Bhai1)',
  'CTG Lead (30k Order Amount From Fahim Bhai1)',
  'DHK Lead (30k Order Amount From Fahim Bhai2)',
  'CTG Lead (30k Order Amount From Fahim Bhai2)',
  'DHK Lead (30k order amount fahim bha3)',
  'DHK Lead (30k order amount From Fahim Bhai3)',
  'CTG Lead (30k Order Amount From Fahim Bhai3)',
];

const AQN_NORMALIZED_SET = new Set<string>(AQN_LEAD_SOURCES.map(normalizeLeadKey));

/**
 * Maps any of the specified All City Cold Lead_Source labels to 'AQN'.
 * Leaves all other values unchanged (trimmed).
 */
export function normalizeFinalLeadSource(raw: string): string {
  const trimmed = raw.trim();
  if (!trimmed) return '';
  if (AQN_NORMALIZED_SET.has(normalizeLeadKey(trimmed))) {
    return 'AQN';
  }
  return trimmed;
}

export type FinalLeadMappingGroup = 'Regular Lead' | 'External Lead' | 'Internal Lead';

export const OLD_CUSTOMER_STATUS_SET = new Set<string>([
  '0 surv gold',
  '0 serve gold',
  '0 served gold',
  '0 surv cold',
  '0 serve cold',
  '0 served cold',
  'zero surv gold',
  'zero serve gold',
  'zero served gold',
  'zero surv cold',
  'zero serve cold',
  'zero served cold',
  '1 surv',
  '1 serve',
  '1 served',
  'one surv',
  'one serve',
  'one served',
  '2-5 surv',
  '2-5 serve',
  '2-5 served',
  '6-10 surv',
  '6-10 serve',
  '6-10 served',
  '11-20 surv',
  '11-20 serve',
  '11-20 served',
  '20+ surv',
  '20+ serve',
  '20+ served',
]);

const OLD_CUSTOMER_COHORT_RE =
  /^(?:(?:0|zero)\s+s(?:u|e)rv(?:e|ed)?\s+(?:gold|cold)|(?:1|one)\s+s(?:u|e)rv(?:e|ed)?|2\s*(?:-|to)\s*5\s+s(?:u|e)rv(?:e|ed)?|6\s*(?:-|to)\s*10\s+s(?:u|e)rv(?:e|ed)?|11\s*(?:-|to)\s*20\s+s(?:u|e)rv(?:e|ed)?|20\s*(?:\+|plus)\s+s(?:u|e)rv(?:e|ed)?)$/i;

/**
 * Strict Old Customer classification:
 * ONLY "0 Surv Gold" (and app's "0 Served cold"/"0 Serve Gold" variants),
 * "1 Surv", "2-5 Surv", "6-10 Surv", "11-20 Surv", and "20+ Surv"
 * (including app's Serve/Served variants) return true.
 */
export function isOldCustomerStatus(rawStatus: string | null | undefined): boolean {
  if (!rawStatus) return false;
  const cleaned = rawStatus.trim().replace(/\s+/g, ' ').toLowerCase();
  if (!cleaned) return false;
  if (OLD_CUSTOMER_STATUS_SET.has(cleaned)) return true;
  const normalized = cleaned.replace(/[–—_]+/g, ' ').replace(/\s*-\s*/g, '-').replace(/\s+/g, ' ').trim();
  if (OLD_CUSTOMER_STATUS_SET.has(normalized)) return true;
  return OLD_CUSTOMER_COHORT_RE.test(normalized);
}

/**
 * Classifies a raw Lead / Customer Status value into the final customer segment:
 * ONLY the 6 cohorts return 'Old Customer'; everything else returns 'Acquisition Customer'.
 */
export function computeFinalCustomerStatusCategory(
  rawStatus: string | null | undefined
): 'Old Customer' | 'Acquisition Customer' {
  return isOldCustomerStatus(rawStatus) ? 'Old Customer' : 'Acquisition Customer';
}

const REGULAR_SERVED_COHORT_RE =
  /^(?:(?:0|zero)\s+s(?:u|e)rv(?:e|ed)?(?:\s+(?:gold|cold|existing))?|(?:1|one)\s+s(?:u|e)rv(?:e|ed)?(?:\s+(?:cold|existing))?|2\s+(?:to\s+)?5(?:\s+s(?:u|e)rv(?:e|ed)?)?|6\s+(?:to\s+)?10(?:\s+s(?:u|e)rv(?:e|ed)?)?|11\s+(?:to\s+)?20(?:\s+s(?:u|e)rv(?:e|ed)?)?|20\s*(?:\+|plus)(?:\s+s(?:u|e)rv(?:e|ed)?)?)$/i;

const INTERNAL_CREATE_ZERO_RE = /^(?:create|created)\s*=?\s*(?:0|zero)$/i;

/**
 * Classifies a raw Final Lead Mapping source label into:
 * - 'Regular Lead': Zero Serve, 1/One Serve, 2-5 / 2 to 5, 6-10 / 6 to 10, 11-20 / 11 to 20, 20+ / 20 Plus Serve
 * - 'External Lead': any label containing "AQN" (case-insensitive) or matching the 15 AQN source labels
 * - 'Internal Lead': empty / "created = 0" / "Created=0" / "Create Zero"
 * Returns trimmed raw string for any other unrecognized non-empty value.
 */
export function classifyFinalLeadMapping(raw: string | null | undefined): string {
  const trimmed = (raw ?? '').trim();
  if (!trimmed) return 'Internal Lead';

  const key = normalizeLeadKey(trimmed);
  if (AQN_NORMALIZED_SET.has(key) || key.includes('aqn')) {
    return 'External Lead';
  }

  const collapsed = key.replace(/[_–—-]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (INTERNAL_CREATE_ZERO_RE.test(key) || INTERNAL_CREATE_ZERO_RE.test(collapsed)) {
    return 'Internal Lead';
  }

  if (REGULAR_SERVED_COHORT_RE.test(collapsed)) {
    return 'Regular Lead';
  }

  return trimmed;
}

export function getFinalLeadMappingOriginCode(mappedLabel: string): 0 | 1 | 2 | 3 {
  if (mappedLabel === 'External Lead') return 0;
  if (mappedLabel === 'Regular Lead') return 1;
  if (mappedLabel === 'Internal Lead') return 2;
  return 3;
}

/**
 * Normalizes a customer/lead status value for equality & conflict comparison
 * across multiple columns or rows of the same MSISDN.
 */
export function normalizeCustomerStatusCompareKey(raw: string | null | undefined): string {
  const trimmed = (raw ?? '').trim();
  if (!trimmed || isNullLikeValue(trimmed)) return '';
  if (isExplicitCreateZeroStatus(trimmed)) return '__create_zero__';
  return normalizeLeadKey(trimmed).replace(/[–—]/g, '-');
}

/**
 * Returns true if `raw` represents a known valid active status or segment:
 * - Explicit "Created=0" / "created = 0" / "Create Zero"
 * - Any of the 6 Old Customer cohorts ("0 Surv Gold", "1 Surv", "2-5 Surv", "6-10 Surv", "11-20 Surv", "20+ Surv" + Serve/Served variants)
 * - Any status in the active DEFAULT_LEAD_STATUS_MAP or user customMap
 * - Any known AQN Lead Source label (or 'AQN')
 */
export function isKnownValidCustomerStatus(
  raw: string | null | undefined,
  customMap?: LeadStatusMapping
): boolean {
  const trimmed = (raw ?? '').trim();
  if (!trimmed || isNullLikeValue(trimmed)) return false;
  if (isExplicitCreateZeroStatus(trimmed)) return true;
  if (isOldCustomerStatus(trimmed)) return true;
  if (resolveLeadStatusGroup(trimmed, customMap).group !== null) return true;
  const key = normalizeLeadKey(trimmed);
  if (AQN_NORMALIZED_SET.has(key) || key === 'aqn') return true;
  return false;
}

export interface PreservedStatusLookupResult {
  found: boolean;
  status: string;
}

export interface PreservedCustomerStatusOutcome {
  status: string;
  origin:
    | 'preservedCreateZero'
    | 'preservedKnown'
    | 'preservedUnmatched'
    | 'allCityCold'
    | 'reference'
    | 'fallback';
}

/**
 * Dedicated "Final Customer Status" resolver for Daily Call Details (single or multiple files):
 * 1. Direct defaults first:
 *    - If the input file already has "Created=0", set it directly.
 *    - Compare the file's existing customer status against the current mapped file;
 *      if identical (especially known cohort/surv values e.g. 0 Surv Gold through 2-5 Surv / 20+ Surv), keep it directly.
 * 2. Mismatch / conflict fallback to All City Cold (Lead Source):
 *    - If not identical (e.g., mapping falls in 0 Surv Gold..20+ Surv while input had a different
 *      non-"Created=0" status, or conflicting/blank/unmatched status), cross-check MSISDN against
 *      "All City Cold" and return its "Lead Source".
 *    - If not in "All City Cold", use current mapped status (Main Cohort) if present, else fallback ('created = 0').
 */
export function resolveDailyCallDetailsFinalCustomerStatus(params: {
  existingStatuses?: readonly (string | null | undefined)[];
  hasConflict?: boolean;
  hasMappedLookup: boolean;
  lookupMapped?: () => PreservedStatusLookupResult;
  lookupAllCityCold?: () => PreservedStatusLookupResult;
  fallback?: string;
  normalizeStatus?: (val: string) => string;
}): PreservedCustomerStatusOutcome {
  const {
    existingStatuses = [],
    hasConflict = false,
    hasMappedLookup,
    lookupMapped,
    lookupAllCityCold,
    fallback = 'created = 0',
    normalizeStatus,
  } = params;

  let firstVal = '';
  let firstKey = '';
  let multiDistinct = Boolean(hasConflict);

  for (let i = 0; i < existingStatuses.length; i++) {
    const raw = (existingStatuses[i] ?? '').trim();
    if (!raw || isNullLikeValue(raw)) continue;
    const val = normalizeStatus ? normalizeStatus(raw).trim() : raw;
    if (!val || isNullLikeValue(val)) continue;
    const key = normalizeCustomerStatusCompareKey(val);
    if (!key) continue;
    if (!firstKey) {
      firstVal = val;
      firstKey = key;
    } else if (key !== firstKey) {
      multiDistinct = true;
      break;
    }
  }

  // 1a. Direct default: explicit "Created=0" is always set directly
  if (!multiDistinct && firstVal && isExplicitCreateZeroStatus(firstVal)) {
    return { status: firstVal, origin: 'preservedCreateZero' };
  }

  if (!hasMappedLookup) {
    if (!multiDistinct && firstVal) {
      return { status: firstVal, origin: 'preservedKnown' };
    }
    return { status: fallback, origin: 'fallback' };
  }

  const mappedRes = lookupMapped ? lookupMapped() : { found: false, status: '' };
  const mappedNorm =
    mappedRes.found && mappedRes.status
      ? (normalizeStatus ? normalizeStatus(mappedRes.status) : mappedRes.status).trim()
      : '';
  const mappedKey =
    mappedNorm && !isNullLikeValue(mappedNorm)
      ? normalizeCustomerStatusCompareKey(mappedNorm)
      : '';

  // 1b & 2a. Identical match between file's existing status and current mapped file (incl. 0 Surv Gold .. 20+ Surv)
  if (!multiDistinct && firstVal && mappedKey && firstKey === mappedKey) {
    return { status: firstVal, origin: 'preservedKnown' };
  }

  // 2b & 2c. Not identical, conflicting, or blank/unmatched -> cross-check MSISDN against All City Cold (Lead Source)
  if (lookupAllCityCold) {
    const coldRes = lookupAllCityCold();
    const coldNorm =
      coldRes.found && coldRes.status
        ? (normalizeStatus ? normalizeStatus(coldRes.status) : coldRes.status).trim()
        : '';
    if (coldRes.found) {
      return {
        status: coldNorm && !isNullLikeValue(coldNorm) ? coldNorm : fallback,
        origin: 'allCityCold',
      };
    }
  }

  // Fallback to current mapped file (e.g., Main Cohort) if present, else fallback ('created = 0')
  if (mappedNorm && !isNullLikeValue(mappedNorm)) {
    return { status: mappedNorm, origin: 'reference' };
  }
  return { status: fallback, origin: 'fallback' };
}

/**
 * Shared priority & preservation resolver for existing customer/final status values:
 * 1. If existing status values are unambiguous (non-empty and non-conflicting):
 *    - Explicit "Created=0" (and variants) is ALWAYS preserved (never overwritten by "0 Surv Gold" or other mappings).
 *    - Known valid statuses/segments ("0 Surv Gold", "1 Surv", ..., "20+ Surv", active DEFAULT_LEAD_STATUS_MAP / customMap / AQN) are preserved.
 *    - Legacy/unrecognized statuses cross-check MSISDN via All City Cold > Main Cohort (when reference files are available),
 *      otherwise preserved if no reference lookup is loaded.
 * 2. If blank or conflicting (multiple distinct statuses on the same row or across rows for an MSISDN):
 *    - Cross-check MSISDN via All City Cold > Main Cohort > fallback ('created = 0').
 */
export function resolvePreservedOrMappedCustomerStatus(params: {
  existingStatuses?: readonly (string | null | undefined)[];
  hasConflict?: boolean;
  hasReferenceLookup: boolean;
  lookupFromRef?: () => PreservedStatusLookupResult;
  customMap?: LeadStatusMapping;
  fallback?: string;
  normalizeStatus?: (val: string) => string;
}): PreservedCustomerStatusOutcome {
  const {
    existingStatuses = [],
    hasConflict = false,
    hasReferenceLookup,
    lookupFromRef,
    customMap,
    fallback = 'created = 0',
    normalizeStatus,
  } = params;

  let firstVal = '';
  let firstKey = '';
  let multiDistinct = Boolean(hasConflict);

  for (let i = 0; i < existingStatuses.length; i++) {
    const raw = (existingStatuses[i] ?? '').trim();
    if (!raw || isNullLikeValue(raw)) continue;
    const val = normalizeStatus ? normalizeStatus(raw).trim() : raw;
    if (!val || isNullLikeValue(val)) continue;
    const key = normalizeCustomerStatusCompareKey(val);
    if (!key) continue;
    if (!firstKey) {
      firstVal = val;
      firstKey = key;
    } else if (key !== firstKey) {
      multiDistinct = true;
      break;
    }
  }

  if (!multiDistinct && firstVal) {
    if (isExplicitCreateZeroStatus(firstVal)) {
      return { status: firstVal, origin: 'preservedCreateZero' };
    }
    if (isKnownValidCustomerStatus(firstVal, customMap)) {
      return { status: firstVal, origin: 'preservedKnown' };
    }
    // Legacy or unrecognized status not matching current mapping
    if (hasReferenceLookup && lookupFromRef) {
      const refRes = lookupFromRef();
      const refClean = (refRes.status ?? '').trim();
      if (refRes.found && refClean && !isNullLikeValue(refClean)) {
        return { status: refClean, origin: 'reference' };
      }
      return { status: fallback, origin: 'fallback' };
    }
    return { status: firstVal, origin: 'preservedUnmatched' };
  }

  // Blank/null or conflicting statuses -> cross-check via MSISDN (All City Cold > Main Cohort > fallback)
  if (hasReferenceLookup && lookupFromRef) {
    const refRes = lookupFromRef();
    const refClean = (refRes.status ?? '').trim();
    if (refRes.found && refClean && !isNullLikeValue(refClean)) {
      return { status: refClean, origin: 'reference' };
    }
  }
  return { status: fallback, origin: 'fallback' };
}

/**
 * Custom business ordering for Customer Status Details & Lead Status Mapping:
 * Top Buckets / Cohorts:
 *   0 Served cold / 0 Served
 *   1 Served
 *   2-5 Served
 *   6-10 Served
 *   0-4, 4-25, 25-50, 50-60, 60-70
 *   11-20 (11-20 Served)
 *   20+ (20+ Served)
 * Lower Status Grouping Order:
 *   1. All Old Customer statuses together
 *   2. Create 0 (created=0 / Created=0 / Create Zero)
 *   3. All Acquisition statuses together
 *   4. Remaining unmatched statuses
 *   5. Blank / (Blank)
 */
const DEFAULT_STATUS_PRIORITY_CACHE = new Map<string, number>();
const CUSTOM_STATUS_PRIORITY_CACHE = new WeakMap<LeadStatusMapping, Map<string, number>>();
const CUSTOM_NORM_MAP_CACHE = new WeakMap<LeadStatusMapping, Map<string, LeadStatusGroup>>();
const MAX_STATUS_PRIORITY_CACHE = 4096;

function getNormalizedCustomMap(customMap: LeadStatusMapping): Map<string, LeadStatusGroup> {
  let cached = CUSTOM_NORM_MAP_CACHE.get(customMap);
  if (cached) return cached;
  cached = new Map<string, LeadStatusGroup>();
  for (const [k, v] of Object.entries(customMap)) {
    const nk = normalizeLeadKey(k);
    if (!cached.has(nk)) cached.set(nk, v);
  }
  CUSTOM_NORM_MAP_CACHE.set(customMap, cached);
  return cached;
}

export function getCustomerStatusSortPriority(
  raw: string,
  customMap?: LeadStatusMapping
): number {
  const trimmed = (raw ?? '').trim();
  if (!trimmed || trimmed === '(Blank)') return 999;

  let cache: Map<string, number>;
  if (customMap) {
    let c = CUSTOM_STATUS_PRIORITY_CACHE.get(customMap);
    if (!c) {
      c = new Map<string, number>();
      CUSTOM_STATUS_PRIORITY_CACHE.set(customMap, c);
    }
    cache = c;
  } else {
    cache = DEFAULT_STATUS_PRIORITY_CACHE;
  }
  const hit = cache.get(trimmed);
  if (hit !== undefined) return hit;

  const lower = trimmed
    .toLowerCase()
    .replace(/[_–—-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  let priority: number;

  // 1. 0 Surv Gold / 0 Served cold (plain 0 Served immediately after)
  if (/(?:^|\b)(?:zero|0)\s*s(?:u|e)rv(?:e|ed)?\s*(?:gold|cold)(?:\b|$)/.test(lower)) priority = 0;
  else if (/(?:^|\b)(?:zero|0)\s*s(?:u|e)rv(?:e|ed)?(?:\b|$)/.test(lower)) priority = 0.5;
  // 2. 1 Surv / 1 Served
  else if (/(?:^|\b)(?:one|1)\s*s(?:u|e)rv(?:e|ed)?(?:\b|$)/.test(lower)) priority = 1;
  // 3. 2-5 Surv / 2-5 Served
  else if (/(?:^|\b)2(?:\s+to\s+|\s+)5(?:\s+s(?:u|e)rv(?:e|ed)?)?(?:\b|$)/.test(lower)) priority = 2;
  // 4. 6-10 Surv / 6-10 Served
  else if (/(?:^|\b)6(?:\s+to\s+|\s+)10(?:\s+s(?:u|e)rv(?:e|ed)?)?(?:\b|$)/.test(lower)) priority = 3;
  // 4b. Top buckets: 0-4, 4-25, 25-50, 50-60, 60-70 (ordered before 11-20, 20+)
  // QA Note: Notice overlapping ranges 4-25 and 11-20 for manual QA validation
  else if (/^0(?:\s+to\s+|\s+)4(?:\s+s(?:u|e)rv(?:e|ed)?)?$/.test(lower)) priority = 3.1;
  else if (/^4(?:\s+to\s+|\s+)25(?:\s+s(?:u|e)rv(?:e|ed)?)?$/.test(lower)) priority = 3.2;
  else if (/^25(?:\s+to\s+|\s+)50(?:\s+s(?:u|e)rv(?:e|ed)?)?$/.test(lower)) priority = 3.3;
  else if (/^50(?:\s+to\s+|\s+)60(?:\s+s(?:u|e)rv(?:e|ed)?)?$/.test(lower)) priority = 3.4;
  else if (/^60(?:\s+to\s+|\s+)70(?:\s+s(?:u|e)rv(?:e|ed)?)?$/.test(lower)) priority = 3.5;
  // 5. 11-20 / 11-20 Surv / 11-20 Served (also covers 11-12 if present)
  else if (/(?:^|\b)11(?:\s+to\s+|\s+)(?:12|20)(?:\s+s(?:u|e)rv(?:e|ed)?)?(?:\b|$)/.test(lower)) priority = 4;
  // 6. 20+ / 20+ Served
  else if (
    /(?:^|\b)(?:20\s*(?:\+|plus)|21\s*\+|above\s*20|more\s*than\s*20)(?:\s+serv(?:e|ed)?)?(?=\s|$)/.test(
      lower
    )
  ) {
    priority = 5;
  }
  // Lower Status Grouping Order:
  // 2. Create 0 / Created=0 / Create Zero (placed after Old Customer, before Acquisition)
  else if (/^(?:create|created)\s*=?\s*(?:0|zero)$/.test(lower)) priority = 20;
  else {
    // 1. Old Customer statuses together / 3. Acquisition statuses together
    const { group } = resolveLeadStatusGroup(trimmed, customMap);
    if (group === 'Old Customer') priority = 10;
    else if (group === 'Acquisition') priority = 30;
    // 4. All remaining unmatched statuses
    else priority = 40;
  }

  if (cache.size < MAX_STATUS_PRIORITY_CACHE) {
    cache.set(trimmed, priority);
  }
  return priority;
}

const DEFAULT_NORMALIZED_MAP = new Map<string, LeadStatusGroup>();
for (const [k, v] of Object.entries(DEFAULT_LEAD_STATUS_MAP)) {
  DEFAULT_NORMALIZED_MAP.set(normalizeLeadKey(k), v);
}

export function getDefaultLeadStatusMatch(raw: string): LeadStatusGroup | null {
  const trimmed = raw.trim();
  if (!trimmed) return null;
  if (isOldCustomerStatus(trimmed)) return 'Old Customer';
  if (Object.prototype.hasOwnProperty.call(DEFAULT_LEAD_STATUS_MAP, trimmed)) {
    return DEFAULT_LEAD_STATUS_MAP[trimmed];
  }
  const norm = normalizeLeadKey(trimmed);
  const direct = DEFAULT_NORMALIZED_MAP.get(norm);
  if (direct) return direct;
  // Support truncated Excel/display variant like "avg_order_gap_days_mapping (0-120 days) - clea..."
  if (norm.startsWith('avg_order_gap_days_mapping (0-120 days) - clea')) {
    return 'Acquisition';
  }
  return null;
}

export function resolveLeadStatusGroup(
  raw: string,
  customMap?: LeadStatusMapping
): { group: LeadStatusGroup | null; source: 'manual' | 'auto' | 'unmatched' } {
  const trimmed = raw.trim();
  if (!trimmed) return { group: null, source: 'unmatched' };

  if (customMap) {
    if (Object.prototype.hasOwnProperty.call(customMap, trimmed)) {
      return { group: customMap[trimmed], source: 'manual' };
    }
    const normMap = getNormalizedCustomMap(customMap);
    const manualGroup = normMap.get(normalizeLeadKey(trimmed));
    if (manualGroup !== undefined) {
      return { group: manualGroup, source: 'manual' };
    }
  }

  const auto = getDefaultLeadStatusMatch(trimmed);
  if (auto) return { group: auto, source: 'auto' };
  return { group: null, source: 'unmatched' };
}

export function buildEffectiveLeadStatusMap(customMap?: LeadStatusMapping): LeadStatusMapping {
  return {
    ...DEFAULT_LEAD_STATUS_MAP,
    ...(customMap ?? {}),
  };
}

const LEAD_MAP_STORAGE_KEY = 'telesales_lead_status_custom_map_v1';
const ALL_CITY_COLD_FIXED_KEY = 'telesales_all_city_cold_fixed_v1';
const EXTRA_FOLDER_NAME_KEY = 'telesales_extra_folder_name_v1';
const EXTRA_FOLDER_PATHS_KEY = 'telesales_extra_folder_paths_v1';

export type ExtraFolderPathsMap = Partial<Record<ReferenceFileRole, string>>;

export function loadSavedCustomLeadStatusMap(): LeadStatusMapping {
  try {
    if (typeof localStorage === 'undefined') return {};
    const raw = localStorage.getItem(LEAD_MAP_STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    const out: LeadStatusMapping = {};
    for (const [k, v] of Object.entries(parsed)) {
      if (v === 'Acquisition' || v === 'Old Customer') {
        out[k] = v;
      }
    }
    return out;
  } catch {
    return {};
  }
}

export function saveCustomLeadStatusMap(map: LeadStatusMapping): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(LEAD_MAP_STORAGE_KEY, JSON.stringify(map));
  } catch {
    // Ignore storage quota errors
  }
}

export function loadAllCityColdFixedFlag(): boolean {
  try {
    if (typeof localStorage === 'undefined') return true;
    const raw = localStorage.getItem(ALL_CITY_COLD_FIXED_KEY);
    if (raw === null) return true; // Fixed by default as requested
    return raw === 'true';
  } catch {
    return true;
  }
}

export function saveAllCityColdFixedFlag(fixed: boolean): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(ALL_CITY_COLD_FIXED_KEY, fixed ? 'true' : 'false');
  } catch {
    // Ignore
  }
}

export function loadSavedExtraFolderName(): string | null {
  try {
    if (typeof localStorage === 'undefined') return null;
    const raw = localStorage.getItem(EXTRA_FOLDER_NAME_KEY);
    return raw && raw.trim() ? raw.trim() : null;
  } catch {
    return null;
  }
}

export function saveExtraFolderName(name: string | null): void {
  try {
    if (typeof localStorage === 'undefined') return;
    if (!name || !name.trim()) {
      localStorage.removeItem(EXTRA_FOLDER_NAME_KEY);
    } else {
      localStorage.setItem(EXTRA_FOLDER_NAME_KEY, name.trim());
    }
  } catch {
    // Ignore
  }
}

export function loadSavedExtraFolderPaths(): ExtraFolderPathsMap {
  try {
    if (typeof localStorage === 'undefined') return {};
    const raw = localStorage.getItem(EXTRA_FOLDER_PATHS_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    const out: ExtraFolderPathsMap = {};
    if (typeof parsed.ordered === 'string') out.ordered = parsed.ordered;
    if (typeof parsed.mainCohort === 'string') out.mainCohort = parsed.mainCohort;
    if (typeof parsed.allCityCold === 'string') out.allCityCold = parsed.allCityCold;
    if (typeof parsed.metabaseDnd === 'string') out.metabaseDnd = parsed.metabaseDnd;
    if (typeof parsed.kamTagged === 'string') out.kamTagged = parsed.kamTagged;
    if (typeof parsed.manualExclude === 'string') out.manualExclude = parsed.manualExclude;
    if (typeof parsed.only_telesales_and_kam_order === 'string') {
      out.only_telesales_and_kam_order = parsed.only_telesales_and_kam_order;
    }
    return out;
  } catch {
    return {};
  }
}

export function saveExtraFolderPaths(paths: ExtraFolderPathsMap): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(EXTRA_FOLDER_PATHS_KEY, JSON.stringify(paths));
  } catch {
    // Ignore
  }
}

export function extractRootFolderName(fileList: FileList | File[]): string | null {
  const files = Array.from(fileList);
  for (const file of files) {
    const rel = ((file as File & { webkitRelativePath?: string }).webkitRelativePath || '')
      .replace(/\\/g, '/')
      .trim();
    if (rel && rel.includes('/')) {
      const root = rel.split('/')[0]?.trim();
      if (root) return root;
    }
  }
  return null;
}

export function classifyReferenceFileRole(fileName: string): ReferenceFileRole | null {
  const lower = fileName.toLowerCase();
  if (lower.startsWith('~$') || lower.startsWith('._')) return null;
  if (!/\.(xlsx|xls|csv)$/i.test(lower)) return null;

  const csRole = detectCustomerSourceRoleFromFileName(fileName);
  if (csRole) return csRole;

  if (/metabase[\s_-]*dnd(?:[\s_-]*list)?/i.test(fileName)) {
    return 'metabaseDnd';
  }
  if (/(?:k|c)am[\s_-]*tagged(?:[\s_-]*customer)?(?:[\s_-]*list)?/i.test(fileName)) {
    return 'kamTagged';
  }
  if (/manual[\s_-]*exclude(?:[\s_-]*list)?/i.test(fileName)) {
    return 'manualExclude';
  }
  if (/only[\s_-]*telesales[\s_-]*and[\s_-]*kam[\s_-]*order/i.test(fileName)) {
    return 'only_telesales_and_kam_order';
  }
  return null;
}

export function pickThreeReferenceFilesFromList(
  fileList: FileList | File[],
  options?: { keepFixedAllCityCold?: boolean }
): {
  folderName: string | null;
  ordered: File | null;
  mainCohort: File | null;
  allCityCold: File | null;
  metabaseDnd: File | null;
  kamTagged: File | null;
  manualExclude: File | null;
  only_telesales_and_kam_order: File | null;
  matchedPaths: ExtraFolderPathsMap;
  otherFiles: File[];
} {
  const files = Array.from(fileList);
  const folderName = extractRootFolderName(files);
  let ordered: File | null = null;
  let mainCohort: File | null = null;
  let allCityCold: File | null = null;
  let metabaseDnd: File | null = null;
  let kamTagged: File | null = null;
  let manualExclude: File | null = null;
  let only_telesales_and_kam_order: File | null = null;
  const matchedPaths: ExtraFolderPathsMap = {};
  const otherFiles: File[] = [];

  const scorePath = (role: ReferenceFileRole, file: File): number => {
    const rel = ((file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name)
      .toLowerCase()
      .replace(/\\/g, '/');
    const lowerName = file.name.toLowerCase();
    let score = 0;
    if (role === 'allCityCold') {
      if (
        rel.endsWith('/extra_file/all city cold.csv') ||
        rel === 'all city cold.csv' ||
        rel.endsWith('/extra_file/all city cohort.csv') ||
        rel === 'all city cohort.csv' ||
        rel.endsWith('/all city cohort.xlsx') ||
        rel === 'all city cohort.xlsx'
      ) {
        score += 100;
      }
      if (rel.includes('extra_file')) score += 40;
      if (
        lowerName === 'all city cold.csv' ||
        lowerName === 'all city cohort.csv' ||
        lowerName === 'all city cohort.xlsx'
      ) {
        score += 50;
      }
      if (rel.split('/').length <= 2) score += 20;
    } else if (role === 'mainCohort') {
      if (
        rel.endsWith('/main cohort.xlsx') ||
        rel === 'main cohort.xlsx' ||
        rel.endsWith('/main cohort.csv') ||
        rel === 'main cohort.csv'
      ) {
        score += 100;
      }
      if (lowerName === 'main cohort.xlsx' || lowerName === 'main cohort.csv') score += 50;
      if (rel.split('/').length <= 2) score += 20;
    } else if (role === 'ordered') {
      if (/ts[\s_-]*ordered[\s_-]*customer/.test(lowerName)) score += 80;
      if (/ordered[\s_-]*customer/.test(lowerName)) score += 40;
      if (rel.split('/').length <= 2) score += 20;
    } else if (role === 'metabaseDnd') {
      if (
        lowerName === 'metabase dnd list.xlsx' ||
        lowerName === 'metabase dnd list.xls' ||
        lowerName === 'metabase dnd list.csv'
      ) {
        score += 100;
      }
      if (/metabase[\s_-]*dnd[\s_-]*list/.test(lowerName)) score += 60;
      if (rel.split('/').length <= 2) score += 20;
    } else if (role === 'kamTagged') {
      if (
        lowerName === 'kam tagged customer list.xlsx' ||
        lowerName === 'kam tagged customer list.xls' ||
        lowerName === 'kam tagged customer list.csv'
      ) {
        score += 100;
      }
      if (/kam[\s_-]*tagged[\s_-]*customer/.test(lowerName)) score += 60;
      if (rel.split('/').length <= 2) score += 20;
    } else if (role === 'manualExclude') {
      if (
        lowerName === 'manual exclude list.xlsx' ||
        lowerName === 'manual exclude list.xls' ||
        lowerName === 'manual exclude list.csv'
      ) {
        score += 100;
      }
      if (/manual[\s_-]*exclude[\s_-]*list/.test(lowerName)) score += 60;
      if (rel.split('/').length <= 2) score += 20;
    } else if (role === 'only_telesales_and_kam_order') {
      if (rel.endsWith('/telesales_lead/only_telesales_and_kam_order.csv')) score += 120;
      if (lowerName === 'only_telesales_and_kam_order.csv') score += 100;
      if (/only[\s_-]*telesales[\s_-]*and[\s_-]*kam[\s_-]*order/.test(lowerName)) score += 60;
      if (rel.split('/').length <= 2) score += 20;
    }
    return score;
  };

  for (const file of files) {
    const lower = file.name.toLowerCase();
    if (lower.startsWith('~$')) continue;
    if (!/\.(xlsx|xls|csv)$/i.test(lower)) continue;

    const role = classifyReferenceFileRole(file.name);
    if (!role) {
      otherFiles.push(file);
      continue;
    }
    const relPath = (
      (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name
    ).replace(/\\/g, '/');

    if (role === 'ordered') {
      if (!ordered || scorePath('ordered', file) >= scorePath('ordered', ordered)) {
        ordered = file;
        matchedPaths.ordered = relPath;
      }
    } else if (role === 'mainCohort') {
      if (!mainCohort || scorePath('mainCohort', file) >= scorePath('mainCohort', mainCohort)) {
        mainCohort = file;
        matchedPaths.mainCohort = relPath;
      }
    } else if (role === 'allCityCold') {
      if (options?.keepFixedAllCityCold) {
        continue;
      }
      if (!allCityCold || scorePath('allCityCold', file) >= scorePath('allCityCold', allCityCold)) {
        allCityCold = file;
        matchedPaths.allCityCold = relPath;
      }
    } else if (role === 'metabaseDnd') {
      if (!metabaseDnd || scorePath('metabaseDnd', file) >= scorePath('metabaseDnd', metabaseDnd)) {
        metabaseDnd = file;
        matchedPaths.metabaseDnd = relPath;
      }
    } else if (role === 'kamTagged') {
      if (!kamTagged || scorePath('kamTagged', file) >= scorePath('kamTagged', kamTagged)) {
        kamTagged = file;
        matchedPaths.kamTagged = relPath;
      }
    } else if (role === 'manualExclude') {
      if (
        !manualExclude ||
        scorePath('manualExclude', file) >= scorePath('manualExclude', manualExclude)
      ) {
        manualExclude = file;
        matchedPaths.manualExclude = relPath;
      }
    } else if (role === 'only_telesales_and_kam_order') {
      if (
        !only_telesales_and_kam_order ||
        scorePath('only_telesales_and_kam_order', file) >=
          scorePath('only_telesales_and_kam_order', only_telesales_and_kam_order)
      ) {
        only_telesales_and_kam_order = file;
        matchedPaths.only_telesales_and_kam_order = relPath;
      }
    }
  }

  return {
    folderName,
    ordered,
    mainCohort,
    allCityCold,
    metabaseDnd,
    kamTagged,
    manualExclude,
    only_telesales_and_kam_order,
    matchedPaths,
    otherFiles,
  };
}
