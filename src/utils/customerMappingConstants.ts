export type ReferenceFileRole = 'ordered' | 'mainCohort' | 'allCityCold';

export const CATEGORY_OPTIONS = [
  { key: 'all', label: 'All' },
  {
    key: 'regular_lead_but_too_much_poor_connected',
    label: 'regular_lead_but_too_much_poor_connected',
  },
  {
    key: 'cold_lead_but_too_much_poor_connected',
    label: 'cold_lead_but_too_much_poor_connected',
  },
  { key: 'super_connected_customer', label: 'super_connected_customer' },
  { key: 'avg_connected_customer', label: 'avg_connected_customer' },
  { key: '__empty__', label: 'Uncategorized' },
] as const;

export type CategoryFilterKey = (typeof CATEGORY_OPTIONS)[number]['key'];

export const LEAD_SOURCE_FILTER_OPTIONS = [
  { key: 'all', label: 'All' },
  { key: 'allCityCold', label: 'All City Cold (Lead_Source)' },
  { key: 'mainCohort', label: 'Main Cohort (Customer_Status_Details)' },
  { key: 'notFound', label: 'Created=0' },
] as const;

export type LeadSourceFilterKey = (typeof LEAD_SOURCE_FILTER_OPTIONS)[number]['key'];
