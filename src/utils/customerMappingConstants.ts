export type ReferenceFileRole =
  | 'ordered'
  | 'mainCohort'
  | 'allCityCold'
  | 'metabaseDnd'
  | 'kamTagged'
  | 'manualExclude'
  | 'only_telesales_and_kam_order';

export const ONLY_TELESALES_AND_KAM_ORDER_PATH =
  'H:\\My Drive\\Python\\Telesales_Lead\\only_telesales_and_kam_order.csv';

export type ExtraRequiredRole = Exclude<ReferenceFileRole, 'ordered'>;

export interface ExtraRequiredFileSlot {
  role: ExtraRequiredRole;
  title: string;
}

export const EXTRA_REQUIRED_FILE_SLOTS: readonly ExtraRequiredFileSlot[] = [
  { role: 'mainCohort', title: 'Main Cohort' },
  { role: 'allCityCold', title: 'All City Cohort' },
  { role: 'metabaseDnd', title: 'Metabase DND List' },
  { role: 'kamTagged', title: 'KAM Tagged Customer List' },
  { role: 'manualExclude', title: 'Manual Exclude List' },
  { role: 'only_telesales_and_kam_order', title: 'Only Telesales & KAM Order' },
] as const;

export const EXTRA_REQUIRED_ROLE_LABELS: Record<ExtraRequiredRole, string> = {
  mainCohort: 'Main Cohort',
  allCityCold: 'All City Cohort',
  metabaseDnd: 'Metabase DND List',
  kamTagged: 'KAM Tagged Customer List',
  manualExclude: 'Manual Exclude List',
  only_telesales_and_kam_order: 'Only Telesales & KAM Order',
};

export function getFileExtensionLabel(fileName: string): string {
  const match = fileName.match(/\.([^.]+)$/);
  return match ? match[1].toUpperCase() : '—';
}

export const LEAD_SOURCE_FILTER_OPTIONS = [
  { key: 'all', label: 'All' },
  { key: 'mainCohort', label: 'Regular Lead' },
  { key: 'allCityCold', label: 'External Lead' },
  { key: 'notFound', label: 'Internal Lead' },
] as const;

export type LeadSourceFilterKey = (typeof LEAD_SOURCE_FILTER_OPTIONS)[number]['key'];

export const ALL_REFERENCE_ROLES: readonly ReferenceFileRole[] = [
  'ordered',
  'mainCohort',
  'allCityCold',
  'metabaseDnd',
  'kamTagged',
  'manualExclude',
  'only_telesales_and_kam_order',
] as const;

export function createReferenceRoleRecord<T>(fillValue: T): Record<ReferenceFileRole, T> {
  return {
    ordered: fillValue,
    mainCohort: fillValue,
    allCityCold: fillValue,
    metabaseDnd: fillValue,
    kamTagged: fillValue,
    manualExclude: fillValue,
    only_telesales_and_kam_order: fillValue,
  };
}

export function hasAnyReferenceFileLoaded<T>(
  map: Partial<Record<ReferenceFileRole, T | null | undefined>>,
  roles: readonly ReferenceFileRole[] = ALL_REFERENCE_ROLES
): boolean {
  for (const role of roles) {
    if (map[role]) return true;
  }
  return false;
}

