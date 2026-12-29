export type ReferenceFileRole = 'ordered' | 'mainCohort' | 'allCityCold';

export const LEAD_SOURCE_FILTER_OPTIONS = [
  { key: 'all', label: 'All' },
  { key: 'mainCohort', label: 'Regular Lead' },
  { key: 'allCityCold', label: 'External Lead' },
  { key: 'notFound', label: 'Internal Lead' },
] as const;

export type LeadSourceFilterKey = (typeof LEAD_SOURCE_FILTER_OPTIONS)[number]['key'];
