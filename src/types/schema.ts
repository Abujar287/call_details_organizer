export type ColumnType =
  | 'string'
  | 'integer'
  | 'decimal'
  | 'boolean'
  | 'date'
  | 'duration'
  | 'currency'
  | 'time_period'
  | 'talktime_mapping';

export type ErrorHandlingStrategy = 'keep' | 'null' | 'zero';

export type ColumnErrorHandling = ErrorHandlingStrategy | 'global';

export type DateOutputFormat =
  | 'YYYY-MM-DD'
  | 'YYYY-MM-DD HH:mm:ss'
  | 'DD/MM/YYYY'
  | 'MM/DD/YYYY'
  | 'DD-MM-YYYY'
  | 'ISO'
  | 'custom';

export type DurationOutputFormat =
  | 'HH:mm:ss'
  | 'HH:mm'
  | 'mm:ss'
  | 'seconds'
  | 'minutes'
  | 'hours'
  | 'human';

export type ExportFormat = 'xlsx' | 'csv';

export type AppTab = 'organizer' | 'combiner' | 'tsCallCombine';

export interface ColumnConfig {
  id: string;
  index: number; // -1 for auto-appended computed column (e.g. Time_Period)
  name: string;
  type: ColumnType;
  inferredType: ColumnType;
  decimalPlaces: number;
  dateFormat: DateOutputFormat;
  customDateFormat: string;
  durationFormat: DurationOutputFormat;
  errorHandling: ColumnErrorHandling;
  currencySymbol?: string;
  dateOrderHint?: 'DMY' | 'MDY';
  expectedMonthKey?: string | null;
  isComputed?: boolean;
}

export interface TimeRuleContext {
  dtColIndex: number | null;
  dtDateOrderHint: 'DMY' | 'MDY';
  dateColIndex: number | null;
  dateDateOrderHint: 'DMY' | 'MDY';
  hourColIndex: number | null;
  talktimeColIndex: number | null;
  talktimeHisColIndex?: number | null;
  statusColIndex: number | null;
  wrapupColIndex: number | null;
  timePeriodColId: string | null;
  expectedMonthKey?: string | null;
}

export interface CellConversionResult {
  display: string;
  exportValue: string | number | boolean | null;
  status: 'ok' | 'empty' | 'error';
  original: string;
  errorReason?: string;
  appliedStrategy?: ErrorHandlingStrategy;
  autoFixedFrom?: string;
}

export interface SheetSummary {
  name: string;
  rowCount: number;
  colCount: number;
}

export interface DatasetMeta {
  fileName: string;
  fileSize: number;
  fileExt: 'xlsx' | 'xls' | 'csv';
  sheetNames: string[];
  sheetSummaries: SheetSummary[];
  activeSheet: string;
  headers: string[];
  rowCount: number;
  isCountingRows?: boolean;
  hasBom: boolean;
  delimiter?: string;
}

export interface ParseProgress {
  phase: string;
  rowsLoaded: number;
  percent?: number;
}

export type CombinerFileStatus = 'queued' | 'reading' | 'done' | 'error';

export type StandardFormatColumnStatus =
  | 'match'
  | 'type_mismatch'
  | 'missing';

export interface FileFormatColumnCheck {
  expectedName: string;
  expectedKey: string;
  expectedTypeLabel: string; // e.g. 'datetime64', 'int', 'date', 'str', 'int/str', 'duration'
  matchedHeader: string | null;
  detectedTypeLabel: string;
  status: StandardFormatColumnStatus;
  detail?: string;
}

export interface FileFormatReport {
  isMatch: boolean;
  matchedCount: number;
  totalExpected: number; // 15
  missingColumns: string[];
  typeMismatches: string[];
  extraColumns: string[];
  columnChecks: FileFormatColumnCheck[];
}

export interface CombinerFileItem {
  id: string;
  file: File;
  fileExt: 'xlsx' | 'xls' | 'csv';
  status: CombinerFileStatus;
  progress: number;
  rowCount?: number;
  headers?: string[];
  formatReport?: FileFormatReport;
  minDate?: string | null;
  maxDate?: string | null;
  minTimestamp?: number | null;
  maxTimestamp?: number | null;
  error?: string;
}

export interface ErrorFileSummary {
  fileId: string;
  fileName: string;
  fileOrder: number;
  errorCount: number;
  rowsScanned: number;
}

export interface CombinerPreviewCell {
  display: string;
  status: 'ok' | 'empty' | 'error';
  errorReason?: string;
  autoFixedFrom?: string;
}

export interface CombinerPreviewRow {
  globalIndex: number;
  fileId: string;
  fileName: string;
  fileOrder: number;
  rowIndex: number;
  cells: CombinerPreviewCell[];
  hasError: boolean;
}

export const CUSTOMER_MAPPING_HEADERS = [
  'MSISDN',
  'Dialed',
  'Ans',
  '30S Count',
  '30+ S Count',
  '45+ S Count',
  '80+ S Count',
  'Midnight (0AM-4AM)',
  'Early Morning (5AM-8AM)',
  'Morning (9AM-11AM)',
  'Noon (12PM-2PM)',
  'Afternoon (3PM-5PM)',
  'Evening (6PM-8PM)',
  'Night (9PM-11PM)',
  'Time_Period',
  'Ans_Ratio',
  'Total Talk Time (Lifetime)',
  'Average Talk Time (Lifetime)',
  'Found Month Count',
  'Category',
  'Last Talking Date',
  'Final Call Status',
  'Order_Count',
  'TS_Order',
  'Lead Conversion Ratio',
  'Customer_Status_Details',
  'not_required_now',
  'Disconnected_Call',
  'not_required_now_ratio',
  'Disconnected_Call_ratio',
  'Final_DND_Status',
  'Final_Lead_Mapping',
] as const;

export interface CustomerMappingRow {
  msisdn: string;
  dialed: number;
  ans: number;
  s30: number;
  s30Plus: number;
  s45Plus: number;
  s80Plus: number;
  midnight: number;
  earlyMorning: number;
  morning: number;
  noon: number;
  afternoon: number;
  evening: number;
  night: number;
  timePeriod: string;
  ansRatio: number;
  lastTalkingDate: string;
  foundMonthCount: number;
  category: string;
  lifetimeServed?: number | null;
  finalCallStatus: string;
  orderCount: string;
  tsOrder: string;
  leadConversionRatio: number | null;
  customerStatusDetails: string;
  notRequiredNow: number;
  disconnectedCall: number;
  notRequiredNowRatio: number;
  disconnectedCallRatio: number;
  finalDndStatus: string;
  finalLeadMapping: string;
  finalLeadSourceOrigin?: 'allCityCold' | 'mainCohort' | 'notFound';
  leadStatusRaw?: string;
  leadStatusMatched?: boolean;
  recentDial?: number;
  recentAns?: number;
  recentAnsRatio?: number;
  recentTimePeriod?: string;
  recentCategory?: string;
  recentFinalCallStatus?: string;
  recentTotalTalkTime?: number;
  recentAvgTalkTime?: number;
  totalTalkTime?: number;
  avgTalkTime?: number;
}

export interface CustomerMappingRecentRangeConfig {
  startDate: string; // YYYY-MM-DD
  endDate: string;   // YYYY-MM-DD
  startDateMs: number;
  endDateMs: number;
  label: string;
}

export const CUSTOMER_MAPPING_SHEET_SIZE = 900_000;

export type CustomerMappingSortField =
  | 'msisdn'
  | 'dialed'
  | 'ans'
  | 'ansRatio'
  | 'recentDial'
  | 'recentAns'
  | 'recentAnsRatio'
  | 'recentTimePeriod'
  | 'recentCategory'
  | 'recentFinalCallStatus'
  | 'recentTotalTalkTime'
  | 'recentAvgTalkTime'
  | 'totalTalkTime'
  | 'avgTalkTime'
  | 'lastTalkingDate'
  | 'foundMonthCount'
  | 'category'
  | 'finalCallStatus'
  | 'orderCount'
  | 'tsOrder'
  | 'leadConversionRatio'
  | 'finalDndStatus'
  | 'finalLeadMapping';

const BASE_CUSTOMER_MAPPING_SORT_FIELDS: Readonly<Record<string, CustomerMappingSortField>> = {
  MSISDN: 'msisdn',
  Dialed: 'dialed',
  Ans: 'ans',
  Ans_Ratio: 'ansRatio',
  'Last Talking Date': 'lastTalkingDate',
  'Found Month Count': 'foundMonthCount',
  Category: 'category',
  'Final Call Status': 'finalCallStatus',
  Order_Count: 'orderCount',
  TS_Order: 'tsOrder',
  'Lead Conversion Ratio': 'leadConversionRatio',
  Final_DND_Status: 'finalDndStatus',
  Final_Lead_Mapping: 'finalLeadMapping',
  'Total Talk Time (Lifetime)': 'totalTalkTime',
  'Average Talk Time (Lifetime)': 'avgTalkTime',
};

const RECENT_CUSTOMER_MAPPING_SORT_FIELDS: Readonly<Record<string, CustomerMappingSortField>> = {
  'Dial Required': 'recentDial',
  'Answer Required': 'recentAns',
  'Answer Ratio Required': 'recentAnsRatio',
  'Time Period Required': 'recentTimePeriod',
  'Category Required': 'recentCategory',
  'Final Call Status Required': 'recentFinalCallStatus',
  'Total Talk Time Required': 'recentTotalTalkTime',
  'Average Talk Time Required': 'recentAvgTalkTime',
};

const RECENT_SORT_FIELD_SET: ReadonlySet<CustomerMappingSortField> = new Set([
  'recentDial',
  'recentAns',
  'recentAnsRatio',
  'recentTimePeriod',
  'recentCategory',
  'recentFinalCallStatus',
  'recentTotalTalkTime',
  'recentAvgTalkTime',
]);

const NON_NUMERIC_CUSTOMER_MAPPING_HEADERS: ReadonlySet<string> = new Set([
  'MSISDN',
  'Time_Period',
  'Last Talking Date',
  'Category',
  'Final Call Status',
  'Customer_Status_Details',
  'Final_DND_Status',
  'Final_Lead_Mapping',
  'Time Period Required',
  'Category Required',
  'Final Call Status Required',
]);

export function getCustomerMappingSortField(
  header: string,
  hasRecentRange: boolean
): CustomerMappingSortField | undefined {
  return (
    BASE_CUSTOMER_MAPPING_SORT_FIELDS[header] ??
    (hasRecentRange ? RECENT_CUSTOMER_MAPPING_SORT_FIELDS[header] : undefined)
  );
}

export function isCustomerMappingNumericHeader(header: string): boolean {
  return !NON_NUMERIC_CUSTOMER_MAPPING_HEADERS.has(header);
}

export function isRecentPeriodSortField(sortBy: CustomerMappingSortField): boolean {
  return RECENT_SORT_FIELD_SET.has(sortBy);
}

export function buildCustomerMappingHeaders(recentRangeLabel?: string | null): string[] {
  const base: string[] = [...CUSTOMER_MAPPING_HEADERS];
  if (!recentRangeLabel || !recentRangeLabel.trim()) {
    return base;
  }
  const leadMapIdx = base.indexOf('Final_Lead_Mapping');
  const insertAt = leadMapIdx >= 0 ? leadMapIdx + 1 : base.length;
  base.splice(
    insertAt,
    0,
    'Dial Required',
    'Answer Required',
    'Answer Ratio Required',
    'Time Period Required',
    'Category Required',
    'Final Call Status Required',
    'Total Talk Time Required',
    'Average Talk Time Required'
  );
  return base;
}

export type CustomerMappingColumnFilters = Record<string, string[]>;

export interface CustomerMappingColUniqueEntry {
  values: Array<{ value: string; count: number }>;
  totalUnique: number;
  truncated: boolean;
  isLoading: boolean;
}

export interface OrderedCustomerRefMeta {
  fileName: string;
  fileSize: number;
  msisdnHeader: string;
  extraHeaders: string[];
  totalRows: number;
  uniqueMsisdns: number;
  role?:
    | 'ordered'
    | 'mainCohort'
    | 'allCityCold'
    | 'metabaseDnd'
    | 'kamTagged'
    | 'manualExclude'
    | 'only_telesales_and_kam_order';
  detectedColumns?: string[];
  uniqueLeadStatuses?: number;
  orderCountHeader?: string;
  tsOrderHeader?: string;
  lifetimeServedHeader?: string;
  statusDetailsHeader?: string;
  leadSourceHeader?: string;
  orderCountNonNullCount?: number;
  tsOrderNonNullCount?: number;
  sheetName?: string;
  columnCount?: number;
}

export interface ReferenceFilesMetaMap {
  ordered: OrderedCustomerRefMeta | null;
  mainCohort: OrderedCustomerRefMeta | null;
  allCityCold: OrderedCustomerRefMeta | null;
  metabaseDnd: OrderedCustomerRefMeta | null;
  kamTagged: OrderedCustomerRefMeta | null;
  manualExclude: OrderedCustomerRefMeta | null;
  only_telesales_and_kam_order: OrderedCustomerRefMeta | null;
}

export interface UniqueLeadStatusItem {
  value: string;
  count: number;
  sources: ('ordered' | 'mainCohort' | 'allCityCold')[];
}

export interface CustomerMappingLeadSourceCounts {
  all: number;
  allCityCold: number;
  mainCohort: number;
  notFound: number;
}

export interface SummaryBreakdownItem {
  label: string;
  count: number;
}

export interface CustomerMappingCombinedSummary {
  neverAnswer: number;
  neverAnswerFromTimePeriod?: number;
  finalCallStatus30s: number;
  finalCallStatus30Plus: number;
  finalCallStatus45Plus: number;
  finalCallStatus80Plus: number;
  finalCallStatusNoAns: number;
  totalTsOrder: number;
  totalNotRequiredNow: number;
  notRequiredNowCustomers: number;
  outOfArea: number;
  neverCallAgain: number;
  notTargetedCustomer?: number;
  outOfAreaSum?: number;
  neverCallAgainSum?: number;
  notTargetedCustomerSum?: number;
  outOfAreaUnique?: number;
  neverCallAgainUnique?: number;
  totalS30?: number;
  totalS30Plus?: number;
  totalS45Plus?: number;
  totalS80Plus?: number;
  totalMorning?: number;
  totalNoon?: number;
  totalEvening?: number;
  totalOrderCount?: number;
  totalDisconnectedCalls?: number;
  timePeriodBreakdown?: SummaryBreakdownItem[];
  answerRatioBreakdown?: SummaryBreakdownItem[];
  categoryBreakdown?: SummaryBreakdownItem[];
  finalCallStatusBreakdown?: SummaryBreakdownItem[];
  conversionRatioBreakdown?: SummaryBreakdownItem[];
  customerStatusBreakdown?: SummaryBreakdownItem[];
  lifetimeSummary?: LifetimeSummaryBreakdown;
}

export interface LifetimeSegmentMetrics {
  key: string;
  label: string;
  rowCount: number;
  dial: number;
  answer: number;
  tsOrder: number | null;
  neverCallAgain: number;
  outOfArea: number;
}

export interface LifetimeSummaryBreakdown {
  regularSubBuckets: LifetimeSegmentMetrics[];
  regularCustomer: LifetimeSegmentMetrics;
  internalAcquisition: LifetimeSegmentMetrics;
  externalSubBuckets: LifetimeSegmentMetrics[];
  externalAcquisition: LifetimeSegmentMetrics;
  leadTotal: LifetimeSegmentMetrics;
}

export interface CustomerMappingSummaryStats {
  totalCustomers: number;
  totalDialed: number;
  totalAnswered: number;
  dndCount: number;
  orderedFileName?: string;
  orderedJoinHeaders?: string[];
  orderedMatchedCount?: number;
  orderedTotalRows?: number;
  mainCohortMatchedCount?: number;
  allCityColdMatchedCount?: number;
  leadSourceCounts?: CustomerMappingLeadSourceCounts;
  unmatchedLeadStatusCount?: number;
  summary?: CustomerMappingCombinedSummary;
  recentSummary?: CustomerMappingCombinedSummary;
  recentRangeLabel?: string | null;
  recentRangeStartDate?: string | null;
  recentRangeEndDate?: string | null;
  recentRangeMinDate?: string | null;
  recentRangeMaxDate?: string | null;
  recentTotalDialed?: number;
  recentTotalAnswered?: number;
  duplicateRows?: number;
}

export interface StagedImportFile {
  id: string;
  file: File;
  relativePath: string;
  fileExt: 'xlsx' | 'xls' | 'csv';
  role:
    | 'main'
    | 'mainCohort'
    | 'allCityCold'
    | 'metabaseDnd'
    | 'kamTagged'
    | 'manualExclude'
    | 'only_telesales_and_kam_order';
}

export type AllExportFileKey =
  | 'allDnd'
  | 'dispositionWise'
  | 'uniqueDisposition'
  | 'outOfAreaNeverCallAgain'
  | 'allOutputData'
  | 'customerStatusCsv'
  | 'customerStatusExcel'
  | 'combinedRawZip';

export interface AllExportProgressState {
  key: AllExportFileKey;
  phase: string;
  percent: number;
  rowsDone?: number;
  totalRows?: number;
}

export interface AllExportSheetData {
  sheetName: string;
  headers: string[];
  rows: string[][];
  totalRows: number;
}

export interface RawZipExportStats {
  sourceFileCount: number;
  expectedFileCount: number;
  rowsBeforeDedup: number;
  duplicatesRemoved: number;
  rowsAfterDedup: number;
  minDateTime?: string | null;
  maxDateTime?: string | null;
}

export interface AllExportPreviewData {
  key: AllExportFileKey;
  title: string;
  fileBaseName: string;
  headers: string[];
  rows: string[][];
  totalRows: number;
  truncated: boolean;
  page?: number;
  pageSize?: number;
  sheets?: AllExportSheetData[];
  activeSheet?: string;
  minDateTime?: string | null;
  maxDateTime?: string | null;
  sourceFileCount?: number;
  expectedFileCount?: number;
  rowsBeforeDedup?: number;
  duplicatesRemoved?: number;
}

export interface CombinedErrorRow {
  key: string; // `${fileId}:${rowIndex}`
  fileId: string;
  fileName: string;
  fileOrder: number; // 1-based current order
  rowIndex: number; // 0-based data row index within file
  data: string[]; // aligned to unified headers (with overrides applied)
  mismatchType: 'date' | 'hour' | 'both' | 'type';
  dtDate: string | null;
  dateColValue: string | null;
  dtHour: number | null;
  hourColValue: number | null;
  errorCols: number[]; // indices in unified columns
  reasons: string[];
}

export interface ErrorColumnSummary {
  colIndex: number;
  colName: string;
  targetType: ColumnType;
  targetFormatLabel: string;
  errorCount: number;
}

export interface FixAllSummary {
  fixedCellsCount: number;
  fixedRowsCount: number;
  columnFixCounts: Array<{
    colIndex: number;
    colName: string;
    targetFormatLabel: string;
    fixedCount: number;
  }>;
  remainingErrors: number;
}

export type RowOverrideMap = Record<string, Record<number, string>>;

export type WrapupMapping = Record<string, string>;

export type TypeErrorFixStrategy = 'none' | 'null' | 'zero';

export interface CombinedAutoFixOptions {
  fixDateFromUniversal: boolean;
  fixHourFromUniversal: boolean;
  fixTypeErrors: TypeErrorFixStrategy;
}

export interface UniqueWrapupItem {
  value: string;
  count: number;
}

export const COLUMN_TYPE_LABELS: Record<ColumnType, string> = {
  string: 'Text',
  integer: 'Integer',
  decimal: 'Decimal',
  boolean: 'Boolean',
  date: 'Date',
  duration: 'Duration',
  currency: 'Currency',
  time_period: 'Time Period',
  talktime_mapping: 'Talktime Map',
};

export const COLUMN_TYPE_SHORT_LABELS: Record<ColumnType, string> = {
  string: 'Text',
  integer: 'Int',
  decimal: 'Decimal',
  boolean: 'Bool',
  date: 'Date',
  duration: 'Duration',
  currency: 'Currency',
  time_period: 'Period',
  talktime_mapping: 'Map',
};

export const ERROR_HANDLING_LABELS: Record<ErrorHandlingStrategy, string> = {
  keep: 'Keep original',
  null: 'Set to null',
  zero: 'Set to 0',
};

export const DATE_FORMAT_OPTIONS: Array<{ value: DateOutputFormat; label: string }> = [
  { value: 'YYYY-MM-DD', label: 'YYYY-MM-DD' },
  { value: 'YYYY-MM-DD HH:mm:ss', label: 'YYYY-MM-DD HH:mm:ss' },
  { value: 'DD/MM/YYYY', label: 'DD/MM/YYYY' },
  { value: 'MM/DD/YYYY', label: 'MM/DD/YYYY' },
  { value: 'DD-MM-YYYY', label: 'DD-MM-YYYY' },
  { value: 'ISO', label: 'ISO 8601' },
  { value: 'custom', label: 'Custom…' },
];

export const DURATION_FORMAT_OPTIONS: Array<{ value: DurationOutputFormat; label: string }> = [
  { value: 'HH:mm:ss', label: 'HH:mm:ss' },
  { value: 'HH:mm', label: 'HH:mm' },
  { value: 'mm:ss', label: 'mm:ss' },
  { value: 'seconds', label: 'Seconds (number)' },
  { value: 'minutes', label: 'Minutes (number)' },
  { value: 'hours', label: 'Hours (number)' },
  { value: 'human', label: '1h 23m 45s' },
];
