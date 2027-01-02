import React, { lazy, Suspense, useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  BarChart3,
  Calendar,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronsLeft,
  ChevronsRight,
  Clock,
  Download,
  Eye,
  Filter,
  FileSpreadsheet,
  FolderDown,
  FolderOpen,
  GripVertical,
  Layers,
  Loader2,
  RefreshCw,
  Search,
  ShieldAlert,
  ShieldCheck,
  SlidersHorizontal,
  Tag,
  Upload,
  Users,
  Wrench,
  X,
} from 'lucide-react';
import {
  CUSTOMER_MAPPING_SHEET_SIZE,
  buildCustomerMappingHeaders,
  getCustomerMappingSortField,
  isCustomerMappingNumericHeader,
  isRecentPeriodSortField,
  type CustomerMappingSortField,
  AllExportFileKey,
  AllExportPreviewData,
  AllExportProgressState,
  ColumnConfig,
  CombinedAutoFixOptions,
  CombinedErrorRow,
  CombinerFileItem,
  CustomerMappingColumnFilters,
  CustomerMappingColUniqueEntry,
  CombinerPreviewRow,
  CustomerMappingRow,
  CustomerMappingSummaryStats,
  ErrorColumnSummary,
  ErrorFileSummary,
  ErrorHandlingStrategy,
  ExportFormat,
  FixAllSummary,
  OrderedCustomerRefMeta,
  ParseProgress,
  RawZipExportStats,
  ReferenceFilesMetaMap,
  RowOverrideMap,
  StagedImportFile,
  UniqueLeadStatusItem,
  UniqueWrapupItem,
  WrapupMapping,
} from '../types/schema';
import type { OrganizerFolderScanStatus } from './OrganizerWorkspace';
import { getExpectedFormatMismatch } from '../utils/schemaMismatch';
import {
  CustomerMappingFilterHeader,
  buildCustomerMappingPageFallbackValues,
} from './CustomerMappingFilterHeader';

const SchemaPanel = lazy(() =>
  import('./SchemaPanel').then((m) => ({ default: m.SchemaPanel }))
);
const WrapupMappingPanel = lazy(() =>
  import('./WrapupMappingModal').then((m) => ({ default: m.WrapupMappingPanel }))
);
const LeadStatusMappingPanel = lazy(() =>
  import('./LeadStatusMappingModal').then((m) => ({ default: m.LeadStatusMappingPanel }))
);
const CombinedSummaryPanel = lazy(() =>
  import('./CombinedSummaryPanel').then((m) => ({ default: m.CombinedSummaryPanel }))
);
const AllExportFilesPanel = lazy(() =>
  import('./AllExportFilesPanel').then((m) => ({ default: m.AllExportFilesPanel }))
);

const CombinerPanelFallback = (
  <div className="w-full h-full flex items-center justify-center p-8 text-xs text-[#64748b] bg-[#f8fafc]">
    <Loader2 className="h-4 w-4 animate-spin text-[#15803d] mr-2" />
    <span>Loading…</span>
  </div>
);
import {
  ExtraRequiredFilesSection,
} from './RequiredFilesTables';
import { ElapsedTimer } from './ElapsedTimer';
import {
  EXTRA_REQUIRED_FILE_SLOTS,
  EXTRA_REQUIRED_ROLE_LABELS,
  createReferenceRoleRecord,
  type ExtraRequiredRole,
  type LeadSourceFilterKey,
  type ReferenceFileRole,
} from '../utils/customerMappingConstants';
import type { LeadStatusMapping } from '../utils/leadStatusMapping';
import {
  extractDateOnly,
} from '../utils/dateOnly';
import {
  canonicalizeStandardSchemaKey,
  formatBytes,
  formatDuration,
  formatProgressPct,
  sanitizeExportSlug,
  type CustomerMappingPeriodMode,
} from '../utils/formatters';
const CustomerPeriodRangeBar = lazy(() =>
  import('./CustomerPeriodRangeBar').then((m) => ({ default: m.CustomerPeriodRangeBar }))
);
const CustomerMappingLifetimeTalkCells = lazy(() =>
  import('./CustomerMappingRequiredCells').then((m) => ({
    default: m.CustomerMappingLifetimeTalkCells,
  }))
);
const CustomerMappingRequiredCells = lazy(() =>
  import('./CustomerMappingRequiredCells').then((m) => ({
    default: m.CustomerMappingRequiredCells,
  }))
);

export interface CombineProgressState {
  phase: string;
  rowsCombined: number;
  fileIndex: number;
  totalFiles: number;
  percent: number;
  startedAt?: number;
}

export interface ErrorScanProgressState {
  phase: string;
  rowsScanned: number;
  errorsFound: number;
  percent: number;
  filesDone?: number;
  totalFiles?: number;
  startedAt?: number;
}

export interface CombinerPreviewState {
  mode: 'file' | 'combined' | 'reference';
  fileId?: string;
  role?: ReferenceFileRole;
  headers: string[];
  rows: CombinerPreviewRow[];
  totalRows: number;
  totalFiltered: number;
  duplicatesRemoved?: number;
  minDate?: string | null;
  maxDate?: string | null;
  rawSamples?: string[];
}

export interface CustomerMappingProgressState {
  phase: string;
  rowsProcessed: number;
  uniqueCustomers: number;
  percent: number;
  filesDone?: number;
  totalFiles?: number;
  startedAt?: number;
}

export interface InspectBatchProgressState {
  completedFiles: number;
  totalFiles: number;
  rowsLoaded: number;
  percent: number;
  startedAt?: number;
}

export interface CombineAllProgressState {
  phase: string;
  percent: number;
  filesDone?: number;
  totalFiles?: number;
  rowsProcessed?: number;
  startedAt?: number;
}

export interface CustomerMappingExportProgressState {
  phase: string;
  percent: number;
  rowsDone?: number;
  totalRows?: number;
  startedAt?: number;
}

export interface ReferenceProgressState {
  percent: number;
  rowsLoaded: number;
  bytesRead?: number;
  totalBytes?: number;
  totalRows?: number;
  fileName?: string;
}

export type { CustomerMappingSortField };

export type StagedFileInput =
  | FileList
  | File[]
  | Array<{ file: File; relativePath?: string }>;

interface CombinerViewProps {
  files: CombinerFileItem[];
  pendingRequiredFiles?: Partial<Record<ExtraRequiredRole, StagedImportFile>>;
  pendingCallDetailsFiles?: StagedImportFile[];
  onStageFiles?: (
    fileList: StagedFileInput,
    opts?: { referenceOnly?: boolean; mainOnly?: boolean }
  ) => void;
  onRemoveStagedFile?: (id: string) => void;
  rawReferenceFiles?: Partial<Record<ExtraRequiredRole, File>>;
  onPreviewFile?: (file: File, title: string, roleLabel?: string) => void;
  onClearPendingRequiredFiles?: () => void;
  onClearPendingCallDetailsFiles?: () => void;
  onClearStagedFiles?: () => void;
  onUploadStagedFiles?: () => void;
  uploadCompleted?: boolean;
  isCombiningAll?: boolean;
  combineAllProgress?: CombineAllProgressState | null;
  onCombineAllData?: (opts: {
    previewPageSize: number;
    skipPreview: boolean;
    configSig: string;
  }) => void;
  inspectBatchProgress?: InspectBatchProgressState | null;
  onAddFiles: (fileList: FileList | File[]) => void;
  onRemoveFile: (id: string) => void;
  onMoveFile: (id: string, direction: 'up' | 'down') => void;
  onReorderFileToIndex: (id: string, targetIndex: number) => void;
  onClearAll: () => void;
  applyRules: boolean;
  onChangeApplyRules: (val: boolean) => void;
  // Errors Only scanner & manual fixer
  errorRows: CombinedErrorRow[];
  errorHeaders: string[];
  errorColumns: ColumnConfig[];
  totalErrors: number;
  summaryErrorCount?: number;
  totalRowsScanned: number;
  errorsCapped: boolean;
  hasScannedErrors: boolean;
  isScanningErrors: boolean;
  isFixingErrors?: boolean;
  errorScanProgress: ErrorScanProgressState | null;
  errorScanDurationMs?: number | null;
  errorFileSummaries?: ErrorFileSummary[];
  errorColumnSummaries?: ErrorColumnSummary[];
  lastFixSummary?: FixAllSummary | null;
  onScanErrors: (overrideAutoFix?: CombinedAutoFixOptions) => void;
  onFixAllErrors?: () => void;
  overrides: RowOverrideMap;
  overridesVersion?: number;
  onUpdateCellOverride: (rowKey: string, colIndex: number, value: string) => void;
  onBulkUpdateOverrides: (
    updates: { rowKey: string; colIndex: number; value: string }[]
  ) => void;
  onClearOverrides: () => void;
  wrapupMappedCount?: number;
  onOpenWrapupMapping?: () => void;
  combinerWrapupMap?: WrapupMapping;
  wrapupColumnName?: string;
  wrapupTotalRows?: number;
  wrapupItems?: UniqueWrapupItem[];
  isLoadingWrapups?: boolean;
  wrapupProgress?: ParseProgress | null;
  onLoadWrapups?: () => void;
  onApplyWrapupMapping?: (nextMap: WrapupMapping) => void;
  // Post-combine unified column formatting & all-files auto-fix
  combinerColumns?: ColumnConfig[];
  combinerSelectedColId?: string | null;
  onSelectCombinerColumn?: (colId: string | null) => void;
  onUpdateCombinerColumn?: (colId: string, patch: Partial<ColumnConfig>) => void;
  onAutoDetectCombinerColumns?: () => void;
  onSetAllCombinerColumnsText?: () => void;
  globalErrorHandling?: ErrorHandlingStrategy;
  onChangeGlobalErrorHandling?: (strategy: ErrorHandlingStrategy) => void;
  autoFix?: CombinedAutoFixOptions;
  onChangeAutoFix?: (next: CombinedAutoFixOptions) => void;
  // Streaming File & Combined Preview
  previewData: CombinerPreviewState;
  isLoadingPreview: boolean;
  combinePreviewProgress?: { phase: string; percent: number } | null;
  onRequestPreview: (opts: {
    mode: 'file' | 'combined' | 'reference';
    fileId?: string;
    role?: ReferenceFileRole;
    start: number;
    count: number;
    search: string;
    columnFilters?: Record<number, string | string[]>;
  }) => void;
  colUniqueValues?: Record<
    number,
    {
      values: Array<{ value: string; count: number }>;
      totalUnique: number;
      truncated: boolean;
      isLoading: boolean;
    }
  >;
  onRequestColUniqueValues?: (colIdx: number) => void;
  // Customer Mapping Data (MSISDN grouped analytics)
  customerMappingStats: CustomerMappingSummaryStats | null;
  customerMappingRows: CustomerMappingRow[];
  customerMappingTotalFiltered: number;
  customerMappingStale: boolean;
  isBuildingCustomerMapping: boolean;
  customerMappingProgress: CustomerMappingProgressState | null;
  customerMappingDurationMs?: number | null;
  isLoadingCustomerMappingPage: boolean;
  isExportingCustomerMapping: boolean;
  customerMappingExportProgress: CustomerMappingExportProgressState | null;
  onBuildCustomerMapping: () => void;
  periodMode: CustomerMappingPeriodMode;
  dateRangeStart: string;
  dateRangeEnd: string;
  onChangeDateRange: (next: {
    mode: CustomerMappingPeriodMode;
    startDate: string;
    endDate: string;
  }) => void;
  customerMappingColUniqueValues?: Record<string, CustomerMappingColUniqueEntry>;
  onRequestCustomerMappingColUniqueValues?: (opts: {
    header: string;
    search?: string;
    leadSourceFilter?: string;
    columnFilters?: CustomerMappingColumnFilters;
  }) => void;
  onRequestCustomerMappingPage: (opts: {
    start: number;
    count: number;
    search: string;
    sortBy: CustomerMappingSortField;
    sortDir: 'asc' | 'desc';
    sheetIndex?: number;
    leadSourceFilter?: string;
    columnFilters?: CustomerMappingColumnFilters;
  }) => void;
  onExportCustomerMapping: (opts: {
    format: ExportFormat;
    fileName: string;
    includeBom: boolean;
    sheetIndex?: number;
    search?: string;
    sortBy?: CustomerMappingSortField;
    sortDir?: 'asc' | 'desc';
    leadSourceFilter?: string;
    columnFilters?: CustomerMappingColumnFilters;
    expectedTotalRows?: number;
  }) => void;
  orderedCustomerRef?: OrderedCustomerRefMeta | null;
  isLoadingOrderedCustomer?: boolean;
  orderedCustomerError?: string | null;
  onUploadOrderedCustomer?: (file: File) => void;
  onClearOrderedCustomer?: () => void;
  // 3-File Reference Pipeline (Ordered Customer, Main Cohort, All City Cold)
  referenceFiles?: ReferenceFilesMetaMap;
  referenceLoading?: Record<ReferenceFileRole, boolean>;
  referenceProgress?: Record<ReferenceFileRole, ReferenceProgressState | null>;
  referenceErrors?: Record<ReferenceFileRole, string | null>;
  allCityColdFixed?: boolean;
  extraFolderName?: string | null;
  extraFolderPaths?: Partial<Record<ReferenceFileRole, string>>;
  extraFolderStatus?: OrganizerFolderScanStatus | null;
  resetVersion?: number;
  openErrorsSignal?: number;
  onToggleAllCityColdFixed?: () => void;
  onUploadReferenceFile?: (role: ReferenceFileRole, file: File) => void;
  onClearReferenceFile?: (role: ReferenceFileRole) => void;
  onSelectReferenceFolder?: (fileList: FileList | File[]) => void;
  uniqueLeadStatusCount?: number;
  unmatchedLeadStatusCount?: number;
  uniqueLeadStatusItems?: UniqueLeadStatusItem[];
  customLeadStatusMap?: LeadStatusMapping;
  onApplyLeadStatusMapping?: (nextCustomMap: LeadStatusMapping) => void;
  onOpenLeadStatusMapping?: () => void;
  // All Export Files (4 independent exports)
  activeAllExportKey?: AllExportFileKey | null;
  queuedAllExportKeys?: AllExportFileKey[];
  allExportProgress?: AllExportProgressState | null;
  allExportRowCounts?: Partial<Record<AllExportFileKey, number>>;
  rawZipStats?: RawZipExportStats | null;
  activeAllExportPreviewKey?: AllExportFileKey | null;
  isLoadingAllExportPreview?: boolean;
  allExportPreview?: AllExportPreviewData | null;
  allExportError?: string | null;
  onPreviewAllFile?: (
    key: AllExportFileKey,
    opts?: { page?: number; pageSize?: number; sheetName?: string }
  ) => void;
  onCloseAllExportPreview?: () => void;
  onExportAllFile?: (key: AllExportFileKey, format: ExportFormat) => void;
  onExportWorkbook?: (name: 'all_output_data' | 'dnd') => void;
  onCancelAllExport?: () => void;
  onDismissAllExportError?: () => void;
  // Combine & export
  onCombine: (opts: {
    format: ExportFormat;
    fileName: string;
    includeBom: boolean;
    applyRules: boolean;
  }) => void;
  isCombining: boolean;
  combineProgress: CombineProgressState | null;
  error: string | null;
}

type WebkitEntryLike = {
  isFile: boolean;
  isDirectory: boolean;
  name: string;
  fullPath?: string;
  file?: (cb: (f: File) => void, err?: () => void) => void;
  createReader?: () => {
    readEntries: (cb: (entries: WebkitEntryLike[]) => void, err?: () => void) => void;
  };
};

interface ResolvedDroppedFile {
  file: File;
  relativePath: string;
}

async function collectFilesFromEntry(
  entry: WebkitEntryLike,
  parentPath = ''
): Promise<ResolvedDroppedFile[]> {
  const currentPath = entry.fullPath
    ? entry.fullPath.replace(/^\/+/, '')
    : parentPath
      ? `${parentPath}/${entry.name}`
      : entry.name;

  if (entry.isFile && entry.file) {
    return new Promise((resolve) => {
      entry.file!(
        (f) => {
          const rel =
            ((f as File & { webkitRelativePath?: string }).webkitRelativePath || '').trim() ||
            currentPath ||
            f.name;
          resolve([{ file: f, relativePath: rel.replace(/\\/g, '/') }]);
        },
        () => resolve([])
      );
    });
  }
  if (entry.isDirectory && entry.createReader) {
    const reader = entry.createReader();
    const collected: ResolvedDroppedFile[] = [];
    const readBatch = (): Promise<WebkitEntryLike[]> =>
      new Promise((resolve) => {
        reader.readEntries(
          (entries) => resolve(entries),
          () => resolve([])
        );
      });
    let batch = await readBatch();
    while (batch.length > 0) {
      for (const child of batch) {
        const sub = await collectFilesFromEntry(child, currentPath);
        collected.push(...sub);
      }
      batch = await readBatch();
    }
    return collected;
  }
  return [];
}

async function extractDroppedSpreadsheetFiles(dt: DataTransfer): Promise<ResolvedDroppedFile[]> {
  const items = dt.items;
  if (items && items.length > 0) {
    const entries: WebkitEntryLike[] = [];
    for (let i = 0; i < items.length; i++) {
      const item = items[i] as DataTransferItem & {
        webkitGetAsEntry?: () => WebkitEntryLike | null;
      };
      const entry = item.webkitGetAsEntry?.();
      if (entry) entries.push(entry);
    }
    if (entries.length > 0) {
      const nested = await Promise.all(entries.map((entry) => collectFilesFromEntry(entry)));
      const flat = nested.flat();
      const valid = flat.filter(
        (item) => !item.file.name.startsWith('~$') && /\.(xlsx|xls|csv|zip)$/i.test(item.file.name)
      );
      if (valid.length > 0) return valid;
      if (flat.length > 0) return flat;
    }
  }
  return Array.from(dt.files || []).map((file) => ({
    file,
    relativePath: (
      (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name
    ).replace(/\\/g, '/'),
  }));
}

function summarizeFormatMismatch(item: CombinerFileItem): string {
  const rep = item.formatReport;
  if (!rep) return '';
  const parts: string[] = [];
  if (rep.missingColumns.length > 0) parts.push(`${rep.missingColumns.length} missing`);
  if (rep.typeMismatches.length > 0) parts.push(`${rep.typeMismatches.length} type`);
  if (rep.extraColumns.length > 0) parts.push(`+${rep.extraColumns.length} extra`);
  return parts.join(' · ') || 'Mismatch';
}

function formatDateOnlyLabel(val?: string | null): string | null {
  if (!val) return null;
  const trimmed = val.trim();
  if (!trimmed) return null;
  return extractDateOnly(trimmed, 'DMY') ?? trimmed.split(/[\sT]+/)[0] ?? trimmed;
}

const FULL_MONTH_NAMES = [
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

const MONTH_ABBR_TO_INDEX: Record<string, number> = {
  jan: 0,
  january: 0,
  feb: 1,
  february: 1,
  mar: 2,
  march: 2,
  apr: 3,
  april: 3,
  may: 4,
  jun: 5,
  june: 5,
  jul: 6,
  july: 6,
  aug: 7,
  august: 7,
  sep: 8,
  sept: 8,
  september: 8,
  oct: 9,
  october: 9,
  nov: 10,
  november: 10,
  dec: 11,
  december: 11,
};

function extractMonthYearFromString(raw?: string | null): { month: number; year: number } | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;

  const namedMatch = trimmed.match(
    /(january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)[._\-\s]+(19\d{2}|20\d{2})/i
  );
  if (namedMatch) {
    const m = MONTH_ABBR_TO_INDEX[namedMatch[1].toLowerCase()];
    const y = Number(namedMatch[2]);
    if (m !== undefined && Number.isFinite(y)) return { month: m, year: y };
  }

  const isoMatch = trimmed.match(/\b(19\d{2}|20\d{2})[-/_](0?[1-9]|1[0-2])(?:[-/_]\d{1,2})?\b/);
  if (isoMatch) {
    const y = Number(isoMatch[1]);
    const m = Number(isoMatch[2]) - 1;
    if (m >= 0 && m <= 11) return { month: m, year: y };
  }

  const dmyMatch = trimmed.match(/\b\d{1,2}[-/](0?[1-9]|1[0-2])[-/](19\d{2}|20\d{2})\b/);
  if (dmyMatch) {
    const m = Number(dmyMatch[1]) - 1;
    const y = Number(dmyMatch[2]);
    if (m >= 0 && m <= 11) return { month: m, year: y };
  }

  return null;
}

function extractFileMonthYearLabel(
  item: CombinerFileItem | undefined,
  bound: 'min' | 'max'
): string | null {
  if (!item) return null;
  const ts =
    bound === 'min'
      ? (item.minTimestamp ?? item.maxTimestamp)
      : (item.maxTimestamp ?? item.minTimestamp);
  if (ts != null && Number.isFinite(ts)) {
    const d = new Date(ts);
    const m = d.getUTCMonth();
    const y = d.getUTCFullYear();
    if (m >= 0 && m <= 11 && y >= 1900 && y <= 2100) {
      return `${FULL_MONTH_NAMES[m]}_${y}`;
    }
  }
  const dateStr = bound === 'min' ? (item.minDate ?? item.maxDate) : (item.maxDate ?? item.minDate);
  const fromDateStr = extractMonthYearFromString(dateStr);
  if (fromDateStr) {
    return `${FULL_MONTH_NAMES[fromDateStr.month]}_${fromDateStr.year}`;
  }
  const fromName = extractMonthYearFromString(item.file.name);
  if (fromName) {
    return `${FULL_MONTH_NAMES[fromName.month]}_${fromName.year}`;
  }
  return null;
}

function buildDateRangeExportBaseName(files: CombinerFileItem[], fallback: string): string {
  if (files.length === 0) return fallback;
  const firstLabel = extractFileMonthYearLabel(files[0], 'min');
  const lastLabel = extractFileMonthYearLabel(files[files.length - 1], 'max');
  if (firstLabel && lastLabel) {
    const combined = firstLabel === lastLabel ? firstLabel : `${firstLabel}_to_${lastLabel}`;
    return sanitizeExportSlug(combined, fallback);
  }
  const single = firstLabel || lastLabel;
  if (single) return sanitizeExportSlug(single, fallback);
  return fallback;
}

export const CombinerView: React.FC<CombinerViewProps> = ({
  files,
  pendingRequiredFiles = {},
  pendingCallDetailsFiles = [],
  onStageFiles,
  onRemoveStagedFile,
  rawReferenceFiles = {},
  onPreviewFile,
  onClearPendingRequiredFiles,
  onClearPendingCallDetailsFiles,
  onClearStagedFiles,
  onUploadStagedFiles,
  uploadCompleted = false,
  isCombiningAll = false,
  combineAllProgress = null,
  onCombineAllData,
  inspectBatchProgress,
  onAddFiles,
  onRemoveFile: _onRemoveFile,
  onMoveFile,
  onReorderFileToIndex,
  onClearAll,
  applyRules,
  onChangeApplyRules,
  errorRows,
  errorHeaders,
  errorColumns: _errorColumns,
  totalErrors,
  summaryErrorCount,
  totalRowsScanned,
  errorsCapped,
  hasScannedErrors,
  isScanningErrors,
  isFixingErrors = false,
  errorScanProgress,
  errorScanDurationMs = null,
  errorFileSummaries = [],
  errorColumnSummaries = [],
  lastFixSummary = null,
  onScanErrors,
  onFixAllErrors,
  overrides,
  overridesVersion = 0,
  onUpdateCellOverride,
  onBulkUpdateOverrides: _onBulkUpdateOverrides,
  onClearOverrides,
  wrapupMappedCount = 0,
  onOpenWrapupMapping,
  combinerWrapupMap = {},
  wrapupColumnName = 'Disposition',
  wrapupTotalRows = 0,
  wrapupItems = [],
  isLoadingWrapups = false,
  wrapupProgress = null,
  onLoadWrapups,
  onApplyWrapupMapping,
  combinerColumns = [],
  combinerSelectedColId = null,
  onSelectCombinerColumn,
  onUpdateCombinerColumn,
  onAutoDetectCombinerColumns,
  onSetAllCombinerColumnsText,
  globalErrorHandling = 'keep',
  onChangeGlobalErrorHandling,
  autoFix = {
    fixDateFromUniversal: false,
    fixHourFromUniversal: false,
    fixTypeErrors: 'none',
  },
  onChangeAutoFix: _onChangeAutoFix,
  previewData,
  isLoadingPreview,
  combinePreviewProgress = null,
  onRequestPreview,
  colUniqueValues,
  onRequestColUniqueValues,
  customerMappingStats,
  customerMappingRows,
  customerMappingTotalFiltered,
  customerMappingStale,
  isBuildingCustomerMapping,
  customerMappingProgress,
  customerMappingDurationMs = null,
  isLoadingCustomerMappingPage,
  isExportingCustomerMapping,
  customerMappingExportProgress,
  onBuildCustomerMapping,
  periodMode,
  dateRangeStart,
  dateRangeEnd,
  onChangeDateRange,
  customerMappingColUniqueValues,
  onRequestCustomerMappingColUniqueValues,
  onRequestCustomerMappingPage,
  onExportCustomerMapping,
  orderedCustomerRef = null,
  isLoadingOrderedCustomer = false,
  orderedCustomerError = null,
  onUploadOrderedCustomer,
  onClearOrderedCustomer,
  referenceFiles,
  referenceLoading,
  referenceProgress,
  referenceErrors,
  allCityColdFixed: _allCityColdFixed = true,
  extraFolderName = null,
  extraFolderPaths,
  extraFolderStatus = null,
  resetVersion = 0,
  openErrorsSignal = 0,
  onToggleAllCityColdFixed: _onToggleAllCityColdFixed,
  onUploadReferenceFile,
  onClearReferenceFile: _onClearReferenceFile,
  onSelectReferenceFolder,
  uniqueLeadStatusCount = 0,
  unmatchedLeadStatusCount = 0,
  uniqueLeadStatusItems = [],
  customLeadStatusMap = {},
  onApplyLeadStatusMapping,
  onOpenLeadStatusMapping,
  activeAllExportKey = null,
  queuedAllExportKeys = [],
  allExportProgress = null,
  allExportRowCounts,
  rawZipStats = null,
  activeAllExportPreviewKey = null,
  isLoadingAllExportPreview = false,
  allExportPreview = null,
  allExportError = null,
  onPreviewAllFile,
  onCloseAllExportPreview,
  onExportAllFile,
  onExportWorkbook,
  onCancelAllExport,
  onDismissAllExportError,
  onCombine,
  isCombining,
  combineProgress,
  error,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const orderedInputRef = useRef<HTMLInputElement | null>(null);
  const refFolderInputRef = useRef<HTMLInputElement | null>(null);
  const fileNameEditedRef = useRef(false);
  const [subTab, setSubTab] = useState<
    | 'files'
    | 'filePreview'
    | 'mapping'
    | 'combinedPreview'
    | 'customerMapping'
    | 'allExportFiles'
    | 'combinedSummary'
  >('files');
  const filePreviewCacheRef = useRef<Map<string, CombinerPreviewState>>(new Map());
  const combinedPreviewCacheRef = useRef<Map<string, CombinerPreviewState>>(new Map());
  const lastPreviewCacheFilesSigRef = useRef('');
  const lastCombinedCacheSigRef = useRef('');
  const lastCombinedBaseSigRef = useRef('');
  const lastCombinedColsSigRef = useRef('');
  const lastCmQueryKeyRef = useRef('');
  const lastCmStatsRef = useRef<CustomerMappingSummaryStats | null>(null);
  const cmPageCacheRef = useRef<Map<string, { rows: CustomerMappingRow[]; totalFiltered: number }>>(new Map());
  const [preCombinedSig, setPreCombinedSig] = useState<string>('');
  const [combinedRefreshTick, setCombinedRefreshTick] = useState(0);
  const [extraRequiredLocked, setExtraRequiredLocked] = useState(false);
  const autoAppliedWrapupRef = useRef(false);
  useEffect(() => {
    if (resetVersion === 0) return;
    setExtraRequiredLocked(false);
    setSubTab('files');
    setPreCombinedSig('');
    setSelectedFileId(undefined);
    autoAppliedWrapupRef.current = false;
    filePreviewCacheRef.current.clear();
    combinedPreviewCacheRef.current.clear();
    cmPageCacheRef.current.clear();
    lastPreviewCacheFilesSigRef.current = '';
    lastCombinedCacheSigRef.current = '';
    lastCombinedBaseSigRef.current = '';
    lastCombinedColsSigRef.current = '';
    lastCmQueryKeyRef.current = '';
    setPreviewSearch('');
    setDebouncedSearch('');
    setColumnFilters({});
    setDebouncedColumnFilters({});
    setOpenFilterColIdx(null);
    setShowColumnFilters(false);
    lastCmStatsRef.current = null;
  }, [resetVersion]);
  const [isDraggingUpload, setIsDraggingUpload] = useState(false);
  const [draggedFileId, setDraggedFileId] = useState<string | null>(null);
  const [dragOverFileId, setDragOverFileId] = useState<string | null>(null);

  const [format, setFormat] = useState<ExportFormat>('csv');
  const [fileName, setFileName] = useState('combined_organized.csv');
  const [includeBom, setIncludeBom] = useState(true);

  const [showErrorPreview, setShowErrorPreview] = useState(false);
  const [issueFilter, setIssueFilter] = useState<'all' | 'date' | 'hour' | 'type'>('all');
  const [selectedErrorFileId, setSelectedErrorFileId] = useState<string | 'all'>('all');

  // Preview state (shared pagination controls for File Preview and Combined Preview)
  const [selectedFileId, setSelectedFileId] = useState<string | undefined>(undefined);
  const [showCombinerSchemaPanel, setShowCombinerSchemaPanel] = useState(true);
  const [previewPage, setPreviewPage] = useState(1);
  const [previewPageSize, setPreviewPageSize] = useState<number>(200);
  const [previewSearch, setPreviewSearch] = useState('');
  const [debouncedSearch, setDebouncedSearch] = useState('');
  const [showColumnFilters, setShowColumnFilters] = useState(false);
  const [columnFilters, setColumnFilters] = useState<Record<number, string | string[]>>({});
  const [debouncedColumnFilters, setDebouncedColumnFilters] = useState<
    Record<number, string | string[]>
  >({});
  const [openFilterColIdx, setOpenFilterColIdx] = useState<number | null>(null);
  const [filterPopoverSearch, setFilterPopoverSearch] = useState('');
  const [pageJumpInput, setPageJumpInput] = useState('1');

  // Customer Mapping Data UI state
  const [cmPage, setCmPage] = useState(1);
  const [cmPageSize, setCmPageSize] = useState<number>(200);
  const [cmSearch, setCmSearch] = useState('');
  const [cmDebouncedSearch, setCmDebouncedSearch] = useState('');
  const [cmPageJumpInput, setCmPageJumpInput] = useState('1');
  const [cmSortBy, setCmSortBy] = useState<CustomerMappingSortField>('finalLeadMapping');
  const [cmSortDir, setCmSortDir] = useState<'asc' | 'desc'>('asc');
  const [cmLeadSourceFilter, setCmLeadSourceFilter] = useState<LeadSourceFilterKey>('all');
  const [cmColumnFilters, setCmColumnFilters] = useState<CustomerMappingColumnFilters>({});
  const [cmOpenFilterHeader, setCmOpenFilterHeader] = useState<string | null>(null);
  const [cmFormat, setCmFormat] = useState<ExportFormat>('csv');
  const [cmFileName, setCmFileName] = useState('Shift Wise Customer Status New.csv');
  const cmFileNameEditedRef = useRef(false);
  const [cmIncludeBom, setCmIncludeBom] = useState(true);

  const { isInspecting, totalSize, totalRows } = useMemo(() => {
    let inspecting = false;
    let size = 0;
    let rows = 0;
    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      if (f.status === 'queued' || f.status === 'reading') inspecting = true;
      size += f.file.size;
      rows += f.rowCount ?? 0;
    }
    return { isInspecting: inspecting, totalSize: size, totalRows: rows };
  }, [files]);
  const overrideCount = Object.keys(overrides).length;

  const effectiveRefsObj = useMemo<ReferenceFilesMetaMap>(
    () =>
      referenceFiles ?? {
        ...createReferenceRoleRecord(null),
        ordered: orderedCustomerRef,
      },
    [referenceFiles, orderedCustomerRef]
  );
  const effectiveRefLoadingObj = useMemo<Record<ReferenceFileRole, boolean>>(
    () =>
      referenceLoading ?? {
        ...createReferenceRoleRecord(false),
        ordered: Boolean(isLoadingOrderedCustomer),
      },
    [referenceLoading, isLoadingOrderedCustomer]
  );

  const activeRefRolePreview = useMemo<ReferenceFileRole | null>(() => {
    if (!selectedFileId || !selectedFileId.startsWith('__ref__:')) return null;
    const role = selectedFileId.slice(8) as ReferenceFileRole;
    return effectiveRefsObj[role] ? role : null;
  }, [selectedFileId, effectiveRefsObj]);

  const firstLoadedExtraRole = useMemo<ExtraRequiredRole | null>(() => {
    for (const slot of EXTRA_REQUIRED_FILE_SLOTS) {
      if (effectiveRefsObj[slot.role]) return slot.role;
    }
    return null;
  }, [effectiveRefsObj]);

  const hasAnyExtraPreviewFile = firstLoadedExtraRole !== null;

  // Keep selectedFileId valid if files or reference files list changes
  const activePreviewFile = useMemo(() => {
    if (activeRefRolePreview) return undefined;
    if (files.length === 0) return undefined;
    return files.find((f) => f.id === selectedFileId) ?? files[0];
  }, [files, selectedFileId, activeRefRolePreview]);

  useEffect(() => {
    if (selectedFileId?.startsWith('__ref__:')) {
      const role = selectedFileId.slice(8) as ReferenceFileRole;
      if (effectiveRefsObj[role] || effectiveRefLoadingObj[role]) return;
    }
    if (files.length === 0) {
      if (firstLoadedExtraRole) {
        setSelectedFileId(`__ref__:${firstLoadedExtraRole}`);
      } else {
        setSelectedFileId(undefined);
        if (subTab === 'filePreview') setSubTab('files');
      }
      if (
        subTab === 'combinedPreview' ||
        subTab === 'customerMapping' ||
        subTab === 'allExportFiles' ||
        subTab === 'combinedSummary'
      ) {
        setSubTab('files');
      }
    } else if (!selectedFileId || !files.some((f) => f.id === selectedFileId)) {
      setSelectedFileId(files[0].id);
    }
  }, [files, selectedFileId, subTab, effectiveRefsObj, effectiveRefLoadingObj]);

  // Debounce search input for massive-file streaming searches
  useEffect(() => {
    const timer = window.setTimeout(() => {
      setDebouncedSearch(previewSearch);
    }, 240);
    return () => window.clearTimeout(timer);
  }, [previewSearch]);

  // Debounce per-column filter inputs
  useEffect(() => {
    const timer = window.setTimeout(() => {
      setDebouncedColumnFilters(columnFilters);
    }, 220);
    return () => window.clearTimeout(timer);
  }, [columnFilters]);

  const activeColumnFilterCount = useMemo(
    () =>
      Object.values(columnFilters).filter((v) =>
        Array.isArray(v) ? v.length > 0 : v.trim() !== ''
      ).length,
    [columnFilters]
  );

  const columnFiltersSig = useMemo(() => {
    const entries = Object.entries(debouncedColumnFilters)
      .filter(([, v]) => (Array.isArray(v) ? v.length > 0 : v.trim() !== ''))
      .sort(([a], [b]) => Number(a) - Number(b));
    return entries
      .map(([k, v]) =>
        Array.isArray(v)
          ? `${k}=[${[...v].map((s) => s.trim().toLowerCase()).sort().join(',')}]`
          : `${k}=${v.trim().toLowerCase()}`
      )
      .join('|');
  }, [debouncedColumnFilters]);

  const normalizedDebouncedColFilters = useMemo<
    Record<number, string | string[]> | undefined
  >(() => {
    const out: Record<number, string | string[]> = {};
    let hasAny = false;
    for (const [k, v] of Object.entries(debouncedColumnFilters)) {
      if (Array.isArray(v)) {
        const cleaned = v.map((s) => s.trim()).filter(Boolean);
        if (cleaned.length > 0) {
          out[Number(k)] = cleaned;
          hasAny = true;
        }
      } else {
        const trimmed = v.trim();
        if (trimmed) {
          out[Number(k)] = trimmed;
          hasAny = true;
        }
      }
    }
    return hasAny ? out : undefined;
  }, [debouncedColumnFilters]);

  useEffect(() => {
    if (openErrorsSignal <= 0) return;
    setSelectedErrorFileId('all');
    setShowErrorPreview(true);
    setSubTab('filePreview');
    if (files.length > 0 && !hasScannedErrors && !isScanningErrors && !isInspecting) {
      onScanErrors();
    }
  }, [openErrorsSignal, files.length, hasScannedErrors, isScanningErrors, isInspecting, onScanErrors]);

  useEffect(() => {
    const timer = window.setTimeout(() => {
      setCmDebouncedSearch(cmSearch);
    }, 200);
    return () => window.clearTimeout(timer);
  }, [cmSearch]);

  useEffect(() => {
    setPageJumpInput(String(previewPage));
  }, [previewPage]);

  useEffect(() => {
    setCmPageJumpInput(String(cmPage));
  }, [cmPage]);

  // Request active page whenever File Preview or Combined Preview is visible
  const readyFilesSig = useMemo(
    () => files.map((f) => `${f.id}:${f.status}:${f.rowCount ?? 0}`).join('|'),
    [files]
  );

  const combinerColumnsSig = useMemo(
    () =>
      combinerColumns
        .map(
          (c) =>
            `${c.id}:${c.type}:${c.decimalPlaces ?? ''}:${c.dateFormat ?? ''}:${c.customDateFormat ?? ''}:${c.durationFormat ?? ''}:${c.errorHandling ?? ''}`
        )
        .join('|'),
    [combinerColumns]
  );

  const autoFixSig = useMemo(
    () =>
      `${autoFix.fixDateFromUniversal ? 1 : 0}:${autoFix.fixHourFromUniversal ? 1 : 0}:${autoFix.fixTypeErrors}`,
    [autoFix]
  );

  // Clear File Preview cache only when the underlying uploaded file list changes
  useEffect(() => {
    if (lastPreviewCacheFilesSigRef.current !== readyFilesSig) {
      lastPreviewCacheFilesSigRef.current = readyFilesSig;
      filePreviewCacheRef.current.clear();
    }
  }, [readyFilesSig]);

  // Compute cache key for the currently selected File Preview page
  const filePreviewCacheKey = useMemo(() => {
    if (activeRefRolePreview) {
      return `reference:${activeRefRolePreview}:${previewPage}:${previewPageSize}:${debouncedSearch}`;
    }
    if (!activePreviewFile?.id) return '';
    return `file:${activePreviewFile.id}:${previewPage}:${previewPageSize}:${debouncedSearch}`;
  }, [activeRefRolePreview, activePreviewFile?.id, previewPage, previewPageSize, debouncedSearch]);

  // Persist File Preview responses in cache so Refresh / Mapping / other tabs never reload File Preview
  useEffect(() => {
    if (previewData.mode === 'file' && previewData.fileId && previewData.headers.length > 0) {
      const k = `file:${previewData.fileId}:${previewPage}:${previewPageSize}:${debouncedSearch}`;
      filePreviewCacheRef.current.set(k, previewData);
    } else if (previewData.mode === 'reference' && previewData.role && previewData.headers.length > 0) {
      const k = `reference:${previewData.role}:${previewPage}:${previewPageSize}:${debouncedSearch}`;
      filePreviewCacheRef.current.set(k, previewData);
    }
  }, [previewData, previewPage, previewPageSize, debouncedSearch]);

  // Isolated File Preview loader — NEVER depends on Refresh, combine rules, overrides, or mappings
  useEffect(() => {
    if (subTab !== 'filePreview') return;
    if (!filePreviewCacheKey) return;
    if (filePreviewCacheRef.current.has(filePreviewCacheKey)) return;

    if (activeRefRolePreview) {
      if (effectiveRefLoadingObj[activeRefRolePreview]) return;
      onRequestPreview({
        mode: 'reference',
        role: activeRefRolePreview,
        start: (previewPage - 1) * previewPageSize,
        count: previewPageSize,
        search: debouncedSearch,
      });
      return;
    }

    if (files.length === 0 || isInspecting || !activePreviewFile?.id) return;

    onRequestPreview({
      mode: 'file',
      fileId: activePreviewFile.id,
      start: (previewPage - 1) * previewPageSize,
      count: previewPageSize,
      search: debouncedSearch,
    });
  }, [
    subTab,
    filePreviewCacheKey,
    readyFilesSig,
    isInspecting,
    activePreviewFile?.id,
    activeRefRolePreview,
    effectiveRefLoadingObj,
    previewPage,
    previewPageSize,
    debouncedSearch,
    onRequestPreview,
    files.length,
  ]);

  const refMappingSig = useMemo(() => {
    const acc = referenceFiles?.allCityCold;
    const mc = referenceFiles?.mainCohort;
    const accSig = acc ? `${acc.fileName}:${acc.fileSize}:${acc.uniqueMsisdns}` : '';
    const mcSig = mc ? `${mc.fileName}:${mc.fileSize}:${mc.uniqueMsisdns}` : '';
    return `${accSig}|${mcSig}`;
  }, [referenceFiles?.allCityCold, referenceFiles?.mainCohort]);

  const combinedBaseSig = useMemo(
    () =>
      `${readyFilesSig}||${applyRules ? 1 : 0}||${overrideCount}||${overridesVersion}||${wrapupMappedCount}||${globalErrorHandling}||${autoFixSig}||${combinedRefreshTick}||${refMappingSig}`,
    [
      readyFilesSig,
      applyRules,
      overrideCount,
      overridesVersion,
      wrapupMappedCount,
      globalErrorHandling,
      autoFixSig,
      combinedRefreshTick,
      refMappingSig,
    ]
  );

  const combinedConfigSig = useMemo(
    () => `${combinedBaseSig}||${combinerColumnsSig}`,
    [combinedBaseSig, combinerColumnsSig]
  );

  // Preserve Combined Preview cache across initial auto-detected column hydration (empty -> defaults)
  useEffect(() => {
    const prevBase = lastCombinedBaseSigRef.current;
    const prevCols = lastCombinedColsSigRef.current;
    const prevFull = lastCombinedCacheSigRef.current;

    if (prevFull !== combinedConfigSig) {
      const onlyHydratedDefaultCols =
        prevBase === combinedBaseSig && prevCols === '' && combinerColumnsSig !== '';

      if (onlyHydratedDefaultCols && combinedPreviewCacheRef.current.size > 0) {
        const migrated = new Map<string, CombinerPreviewState>();
        const oldPrefix = `${prevFull}::`;
        const newPrefix = `${combinedConfigSig}::`;
        for (const [k, v] of combinedPreviewCacheRef.current.entries()) {
          migrated.set(k.startsWith(oldPrefix) ? `${newPrefix}${k.slice(oldPrefix.length)}` : k, v);
        }
        combinedPreviewCacheRef.current = migrated;
        if (preCombinedSig === prevFull) {
          setPreCombinedSig(combinedConfigSig);
        }
      } else {
        combinedPreviewCacheRef.current.clear();
      }

      lastCombinedBaseSigRef.current = combinedBaseSig;
      lastCombinedColsSigRef.current = combinerColumnsSig;
      lastCombinedCacheSigRef.current = combinedConfigSig;
    }
  }, [combinedBaseSig, combinerColumnsSig, combinedConfigSig, preCombinedSig]);

  const combinedPreviewCacheKey = useMemo(
    () =>
      `${combinedConfigSig}::${previewPage}:${previewPageSize}:${debouncedSearch}::${columnFiltersSig}`,
    [combinedConfigSig, previewPage, previewPageSize, debouncedSearch, columnFiltersSig]
  );

  // Persist Combined Preview responses in cache so switching tabs never re-combines
  useEffect(() => {
    if (previewData.mode === 'combined' && previewData.headers.length > 0) {
      const k = `${combinedConfigSig}::${previewPage}:${previewPageSize}:${debouncedSearch}::${columnFiltersSig}`;
      combinedPreviewCacheRef.current.set(k, previewData);
    }
  }, [
    previewData,
    combinedConfigSig,
    previewPage,
    previewPageSize,
    debouncedSearch,
    columnFiltersSig,
  ]);

  // Isolated Combine Preview loader — skips if already pre-combined or cached
  useEffect(() => {
    if (subTab !== 'combinedPreview') return;
    if (files.length === 0 || isInspecting || isCombiningAll) return;
    if (combinedPreviewCacheRef.current.has(combinedPreviewCacheKey)) return;
    if (
      previewPage === 1 &&
      !debouncedSearch &&
      !columnFiltersSig &&
      previewData.mode === 'combined' &&
      previewData.headers.length > 0 &&
      lastCombinedBaseSigRef.current === combinedBaseSig
    ) {
      combinedPreviewCacheRef.current.set(combinedPreviewCacheKey, previewData);
      return;
    }

    onRequestPreview({
      mode: 'combined',
      start: (previewPage - 1) * previewPageSize,
      count: previewPageSize,
      search: debouncedSearch,
      columnFilters: normalizedDebouncedColFilters,
    });
  }, [
    subTab,
    combinedPreviewCacheKey,
    combinedBaseSig,
    isInspecting,
    isCombiningAll,
    previewPage,
    previewPageSize,
    debouncedSearch,
    columnFiltersSig,
    normalizedDebouncedColFilters,
    previewData,
    onRequestPreview,
    files.length,
  ]);

  // Serve cached File Preview / Combined Preview when switching back so tabs open instantaneously
  const activePreviewData = useMemo<CombinerPreviewState>(() => {
    if (subTab === 'filePreview') {
      const cached = filePreviewCacheKey ? filePreviewCacheRef.current.get(filePreviewCacheKey) : undefined;
      if (cached) return cached;
      if (previewData.mode !== 'combined') return previewData;
      return {
        mode: activeRefRolePreview ? 'reference' : 'file',
        fileId: activePreviewFile?.id,
        role: activeRefRolePreview ?? undefined,
        headers: [],
        rows: [],
        totalRows: 0,
        totalFiltered: 0,
        duplicatesRemoved: 0,
        minDate: null,
        maxDate: null,
      };
    }
    if (subTab === 'combinedPreview') {
      const cached = combinedPreviewCacheRef.current.get(combinedPreviewCacheKey);
      if (cached) return cached;
    }
    return previewData;
  }, [
    subTab,
    filePreviewCacheKey,
    combinedPreviewCacheKey,
    previewData,
    activeRefRolePreview,
    activePreviewFile?.id,
  ]);

  const combinerFormattedSamples = useMemo(() => {
    if (subTab !== 'combinedPreview' || previewData.rows.length === 0) return undefined;
    return previewData.headers.map((_, colIdx) => {
      for (const row of previewData.rows) {
        const val = row.cells[colIdx]?.display ?? '';
        if (val !== '') return val;
      }
      return '';
    });
  }, [subTab, previewData.rows, previewData.headers]);

  const dynamicExportBase = useMemo(
    () => buildDateRangeExportBaseName(files, 'combined_organized'),
    [files]
  );

  const defaultCmBaseName = 'Shift Wise Customer Status New';

  useEffect(() => {
    if (files.length === 0) {
      fileNameEditedRef.current = false;
      cmFileNameEditedRef.current = false;
      setFileName(`combined_organized.${format}`);
      setCmFileName(`Shift Wise Customer Status New.${cmFormat}`);
      setSelectedErrorFileId('all');
      return;
    }
    if (!fileNameEditedRef.current) {
      setFileName(`${dynamicExportBase}.${format}`);
    }
  }, [files.length, dynamicExportBase, format, cmFormat]);

  useEffect(() => {
    if (files.length === 0) return;
    if (!cmFileNameEditedRef.current) {
      setCmFileName(`${defaultCmBaseName}.${cmFormat}`);
    }
  }, [files.length, defaultCmBaseName, cmFormat]);

  // Auto-rebuild Customer Mapping whenever it becomes stale while viewing Customer Mapping or Combined Summary
  useEffect(() => {
    if (
      (subTab === 'customerMapping' || subTab === 'combinedSummary') &&
      customerMappingStale &&
      files.length > 0 &&
      !isBuildingCustomerMapping &&
      !isInspecting &&
      !isFixingErrors
    ) {
      setCmPage(1);
      onBuildCustomerMapping();
    }
  }, [
    subTab,
    customerMappingStale,
    files.length,
    isBuildingCustomerMapping,
    isInspecting,
    isFixingErrors,
    onBuildCustomerMapping,
  ]);

  // Cache & skip redundant Customer Mapping page fetches on tab switch
  useEffect(() => {
    if (lastCmStatsRef.current !== customerMappingStats) {
      lastCmStatsRef.current = customerMappingStats;
      cmPageCacheRef.current.clear();
      lastCmQueryKeyRef.current = '';
      setCmOpenFilterHeader(null);
    }
  }, [customerMappingStats]);

  const cmColumnFiltersSig = useMemo(() => {
    const entries = Object.entries(cmColumnFilters)
      .filter(([, vals]) => vals.length > 0)
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([h, vals]) => `${h}=[${[...vals].sort().join('|')}]`);
    return entries.join(';');
  }, [cmColumnFilters]);
  const cmActiveColFilterCount = useMemo(
    () => Object.values(cmColumnFilters).filter((vals) => vals.length > 0).length,
    [cmColumnFilters]
  );

  const cmQueryKey = `${cmPage}:${cmPageSize}:${cmDebouncedSearch}:${cmSortBy}:${cmSortDir}:${cmLeadSourceFilter}:${cmColumnFiltersSig}`;

  useEffect(() => {
    if (
      customerMappingStats &&
      !customerMappingStale &&
      !isBuildingCustomerMapping &&
      !isLoadingCustomerMappingPage &&
      customerMappingRows.length > 0
    ) {
      const cacheKey = lastCmQueryKeyRef.current || cmQueryKey;
      lastCmQueryKeyRef.current = cacheKey;
      cmPageCacheRef.current.set(cacheKey, {
        rows: customerMappingRows,
        totalFiltered: customerMappingTotalFiltered,
      });
    }
  }, [
    customerMappingStats,
    customerMappingStale,
    isBuildingCustomerMapping,
    isLoadingCustomerMappingPage,
    customerMappingRows,
    customerMappingTotalFiltered,
    cmQueryKey,
  ]);

  useEffect(() => {
    if (subTab !== 'customerMapping') return;
    if (!customerMappingStats || customerMappingStale || isBuildingCustomerMapping || isCombiningAll) return;
    if (lastCmQueryKeyRef.current === cmQueryKey && customerMappingRows.length > 0) return;

    lastCmQueryKeyRef.current = cmQueryKey;
    onRequestCustomerMappingPage({
      start: (cmPage - 1) * cmPageSize,
      count: cmPageSize,
      search: cmDebouncedSearch,
      sortBy: cmSortBy,
      sortDir: cmSortDir,
      sheetIndex: 0,
      leadSourceFilter: cmLeadSourceFilter,
      columnFilters: cmColumnFilters,
    });
  }, [
    subTab,
    customerMappingStats,
    customerMappingStale,
    isBuildingCustomerMapping,
    isCombiningAll,
    cmQueryKey,
    customerMappingRows.length,
    cmPage,
    cmPageSize,
    cmDebouncedSearch,
    cmSortBy,
    cmSortDir,
    cmLeadSourceFilter,
    cmColumnFilters,
    onRequestCustomerMappingPage,
  ]);

  // Compute schema match against the first loaded file
  const baseKeys = useMemo(() => {
    const firstWithHeaders = files.find((f) => f.headers && f.headers.length > 0);
    if (!firstWithHeaders?.headers) return null;
    return new Set(firstWithHeaders.headers.map((h) => canonicalizeStandardSchemaKey(h)));
  }, [files]);

  const getSchemaStatus = (item: CombinerFileItem): { ok: boolean; label: string } => {
    if (!item.headers || !baseKeys) return { ok: true, label: '—' };
    const keys = new Set(item.headers.map((h) => canonicalizeStandardSchemaKey(h)));
    let missing = 0;
    let extra = 0;
    baseKeys.forEach((k) => {
      if (!keys.has(k)) missing++;
    });
    keys.forEach((k) => {
      if (!baseKeys.has(k)) extra++;
    });
    if (missing === 0 && extra === 0) return { ok: true, label: 'Match' };
    const parts: string[] = [];
    if (missing > 0) parts.push(`-${missing}`);
    if (extra > 0) parts.push(`+${extra}`);
    return { ok: false, label: parts.join(' ') };
  };

  // Format match summary across all uploaded files
  const formatSummary = useMemo(() => {
    const inspected = files.filter((f) => f.formatReport);
    const mismatched = inspected.filter((f) => !f.formatReport!.isMatch);
    return {
      inspectedCount: inspected.length,
      mismatchedCount: mismatched.length,
      mismatchedFiles: mismatched.map((f) => ({ id: f.id, name: f.file.name })),
      allMatch: inspected.length > 0 && mismatched.length === 0,
    };
  }, [files]);

  const erroredUploadFiles = useMemo(
    () => files.filter((f) => f.status === 'error'),
    [files]
  );

  const overallDateRange = useMemo(() => {
    let minTs = Infinity;
    let maxTs = -Infinity;
    let minDate: string | null = null;
    let maxDate: string | null = null;
    for (const f of files) {
      if (f.minTimestamp != null && Number.isFinite(f.minTimestamp)) {
        if (f.minTimestamp < minTs) {
          minTs = f.minTimestamp;
          minDate = f.minDate ?? minDate;
        }
      } else if (f.minDate && !minDate) {
        minDate = f.minDate;
      }
      if (f.maxTimestamp != null && Number.isFinite(f.maxTimestamp)) {
        if (f.maxTimestamp > maxTs) {
          maxTs = f.maxTimestamp;
          maxDate = f.maxDate ?? maxDate;
        }
      } else if (f.maxDate && !maxDate) {
        maxDate = f.maxDate;
      }
    }
    return {
      minDate,
      maxDate,
      minYmd: Number.isFinite(minTs) ? new Date(minTs).toISOString().slice(0, 10) : null,
      maxYmd: Number.isFinite(maxTs) ? new Date(maxTs).toISOString().slice(0, 10) : null,
    };
  }, [files]);

  const errorFileSummaryMap = useMemo(() => {
    const map = new Map<string, ErrorFileSummary>();
    for (const s of errorFileSummaries) {
      map.set(s.fileId, s);
    }
    return map;
  }, [errorFileSummaries]);

  const filesWithErrorsList = useMemo(
    () => errorFileSummaries.filter((s) => s.errorCount > 0),
    [errorFileSummaries]
  );

  useEffect(() => {
    if (
      selectedErrorFileId !== 'all' &&
      !files.some((f) => f.id === selectedErrorFileId)
    ) {
      setSelectedErrorFileId('all');
    }
  }, [files, selectedErrorFileId]);

  const filteredErrors = useMemo(() => {
    return errorRows.filter((row) => {
      if (selectedErrorFileId !== 'all' && row.fileId !== selectedErrorFileId) {
        return false;
      }
      if (issueFilter === 'all') return true;
      if (issueFilter === 'date') return row.mismatchType === 'date' || row.mismatchType === 'both';
      if (issueFilter === 'hour') return row.mismatchType === 'hour' || row.mismatchType === 'both';
      return row.mismatchType === 'type';
    });
  }, [errorRows, issueFilter, selectedErrorFileId]);

  const getEffectiveValue = (row: CombinedErrorRow, colIdx: number): string => {
    const ov = overrides[row.key];
    if (ov && ov[colIdx] !== undefined) return ov[colIdx];
    return row.data[colIdx] ?? '';
  };

  const handleFormatChange = (next: ExportFormat) => {
    setFormat(next);
    const rawBase = fileName.replace(/\.(xlsx|xls|csv)$/i, '').trim();
    const base = sanitizeExportSlug(
      rawBase || dynamicExportBase,
      dynamicExportBase || 'combined_organized'
    );
    setFileName(`${base}.${next}`);
  };

  const handleCmFormatChange = (next: ExportFormat) => {
    setCmFormat(next);
    const base =
      cmFileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || defaultCmBaseName;
    setCmFileName(`${base}.${next}`);
  };

  const handleDropUpload = async (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDraggingUpload(false);
    if (isCombining || isScanningErrors || isErrorBlocked) return;
    const extracted = await extractDroppedSpreadsheetFiles(e.dataTransfer);
    if (extracted.length > 0) {
      if (onStageFiles) {
        onStageFiles(extracted);
      } else {
        onAddFiles(extracted.map((it) => it.file));
      }
    }
  };

  const handleOpenFilePreview = (id: string) => {
    setSelectedFileId(id);
    setShowErrorPreview(false);
    setPreviewPage(1);
    setPreviewSearch('');
    setDebouncedSearch('');
    setSubTab('filePreview');
  };

  const handleOpenReferencePreview = (role: ReferenceFileRole) => {
    setSelectedFileId(`__ref__:${role}`);
    setShowErrorPreview(false);
    setPreviewPage(1);
    setPreviewSearch('');
    setDebouncedSearch('');
    setSubTab('filePreview');
  };

  const handleOpenMappingTab = () => {
    setSubTab('mapping');
    if (
      !autoAppliedWrapupRef.current &&
      onApplyWrapupMapping &&
      Object.keys(combinerWrapupMap).length === 0
    ) {
      autoAppliedWrapupRef.current = true;
      void import('../utils/defaultWrapupMapping').then((m) => {
        onApplyWrapupMapping({ ...m.DEFAULT_WRAPUP_MAPPING });
      });
    }
    if (
      files.length > 0 &&
      wrapupItems.length === 0 &&
      !isLoadingWrapups &&
      !isInspecting &&
      onLoadWrapups
    ) {
      onLoadWrapups();
    }
  };

  const handleOpenCombinedPreview = () => {
    setPreviewPage(1);
    setPreviewSearch('');
    setDebouncedSearch('');
    setSubTab('combinedPreview');
  };

  const handleOpenCustomerMappingTab = () => {
    setSubTab('customerMapping');
    if (
      files.length > 0 &&
      (!customerMappingStats || customerMappingStale) &&
      !isBuildingCustomerMapping &&
      !isInspecting
    ) {
      setCmPage(1);
      onBuildCustomerMapping();
    }
  };

  const handleOpenAllExportFilesTab = () => {
    setSubTab('allExportFiles');
    if (
      files.length > 0 &&
      (!customerMappingStats || customerMappingStale) &&
      !isBuildingCustomerMapping &&
      !isInspecting
    ) {
      setCmPage(1);
      onBuildCustomerMapping();
    }
  };

  const handleOpenCombinedSummaryTab = () => {
    setSubTab('combinedSummary');
    if (
      files.length > 0 &&
      (!customerMappingStats || customerMappingStale) &&
      !isBuildingCustomerMapping &&
      !isInspecting
    ) {
      setCmPage(1);
      onBuildCustomerMapping();
    }
    if (files.length > 0 && !hasScannedErrors && !isScanningErrors && !isInspecting) {
      onScanErrors();
    }
  };

  // Refresh ONLY recomputes Combine Preview, Customer Mapping Data, and Combined Summary (never File Preview)
  const handleRefreshCombined = () => {
    if (files.length === 0 || isInspecting) return;
    setCombinedRefreshTick((t) => t + 1);
    onRequestPreview({
      mode: 'combined',
      start: 0,
      count: previewPageSize,
      search: '',
    });
    setCmPage(1);
    onBuildCustomerMapping();
  };

  const handleOpenErrorsTab = (filterFileId?: string) => {
    setSelectedErrorFileId(filterFileId || 'all');
    if (filterFileId) {
      setSelectedFileId(filterFileId);
    }
    setShowErrorPreview(true);
    setSubTab('filePreview');
    if (files.length > 0 && !hasScannedErrors && !isScanningErrors && !isInspecting) {
      onScanErrors();
    }
  };

  const handleToggleErrorPreview = () => {
    const next = !showErrorPreview;
    setShowErrorPreview(next);
    if (next && files.length > 0 && !hasScannedErrors && !isScanningErrors && !isInspecting) {
      onScanErrors();
    }
  };

  const isPreCombining =
    isCombiningAll ||
    (Boolean(preCombinedSig) &&
      (isBuildingCustomerMapping || isScanningErrors || isLoadingWrapups || isLoadingPreview));

  const isAllDataCombined =
    files.length > 0 &&
    !isPreCombining &&
    preCombinedSig === combinedConfigSig &&
    Boolean(customerMappingStats) &&
    !customerMappingStale &&
    hasScannedErrors;

  const handleCombineAllData = () => {
    if (files.length === 0 || isInspecting || isCombining || isPreCombining) return;
    setPreCombinedSig(combinedConfigSig);
    const pageOneKey = `${combinedConfigSig}::1:${previewPageSize}:::`;
    const hasCachedPageOne = combinedPreviewCacheRef.current.has(pageOneKey);
    if (!hasCachedPageOne) {
      setPreviewPage(1);
      setPreviewSearch('');
      setDebouncedSearch('');
    }
    if (onCombineAllData) {
      onCombineAllData({
        previewPageSize,
        skipPreview: hasCachedPageOne,
        configSig: combinedConfigSig,
      });
      return;
    }
    if (wrapupItems.length === 0 && !isLoadingWrapups && onLoadWrapups) {
      onLoadWrapups();
    } else if (!hasScannedErrors && !isScanningErrors) {
      onScanErrors();
    } else if ((!customerMappingStats || customerMappingStale) && !isBuildingCustomerMapping) {
      setCmPage(1);
      onBuildCustomerMapping();
    } else if (!hasCachedPageOne) {
      onRequestPreview({
        mode: 'combined',
        start: 0,
        count: previewPageSize,
        search: '',
      });
    }
  };

  const fileOrderMap = useMemo(() => {
    const map = new Map<string, number>();
    files.forEach((f, idx) => map.set(f.id, idx + 1));
    return map;
  }, [files]);

  const cmTotalCustomers = customerMappingStats?.totalCustomers ?? 0;
  const recentRangeLabel = customerMappingStats?.recentRangeLabel ?? null;
  const cmTableHeaders = useMemo(
    () => buildCustomerMappingHeaders(recentRangeLabel),
    [recentRangeLabel]
  );

  useEffect(() => {
    if (!recentRangeLabel && isRecentPeriodSortField(cmSortBy)) {
      setCmSortBy('finalLeadMapping');
    }
  }, [recentRangeLabel, cmSortBy]);
  const cmHasFilter =
    cmLeadSourceFilter !== 'all' ||
    cmDebouncedSearch.trim() !== '' ||
    cmActiveColFilterCount > 0;
  const cmEffectiveExportCount = cmHasFilter
    ? customerMappingTotalFiltered
    : cmTotalCustomers;
  const cmSheetCount = customerMappingStats
    ? Math.max(1, Math.ceil(cmTotalCustomers / CUSTOMER_MAPPING_SHEET_SIZE))
    : 0;
  const cmExportSheetCount = Math.max(
    1,
    Math.ceil(cmEffectiveExportCount / CUSTOMER_MAPPING_SHEET_SIZE)
  );
  const cmFilterFileSuffix = useMemo(() => {
    const slug = (s: string) =>
      s
        .replace(/[^a-zA-Z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 32);
    const parts: string[] = [];
    if (cmLeadSourceFilter !== 'all') {
      parts.push(
        cmLeadSourceFilter === 'notFound'
          ? 'Internal_Lead'
          : cmLeadSourceFilter === 'allCityCold'
            ? 'External_Lead'
            : cmLeadSourceFilter === 'mainCohort'
              ? 'Regular_Lead'
              : slug(cmLeadSourceFilter)
      );
    }
    if (cmDebouncedSearch.trim()) {
      parts.push(slug(cmDebouncedSearch.trim()));
    }
    if (cmActiveColFilterCount > 0) {
      parts.push('filtered');
    }
    return parts.filter(Boolean).join('_');
  }, [cmLeadSourceFilter, cmDebouncedSearch, cmActiveColFilterCount]);

  const handleChangeCmColFilterValues = (header: string, nextValues: string[]) => {
    setCmColumnFilters((prev) => {
      const next = { ...prev };
      if (nextValues.length > 0) next[header] = nextValues;
      else delete next[header];
      return next;
    });
    setCmPage(1);
  };

  const handleClearAllCmFilters = () => {
    setCmSearch('');
    setCmDebouncedSearch('');
    setCmLeadSourceFilter('all');
    setCmColumnFilters({});
    setCmOpenFilterHeader(null);
    setCmPage(1);
  };

  const cmOpenFilterFallbackValues = useMemo(() => {
    if (!cmOpenFilterHeader) return [];
    return buildCustomerMappingPageFallbackValues(customerMappingRows, cmOpenFilterHeader);
  }, [cmOpenFilterHeader, customerMappingRows]);
  const willSplitXlsx = format === 'xlsx' && totalRows > 1_000_000;
  const willSplitCmXlsx = cmFormat === 'xlsx' && cmEffectiveExportCount > CUSTOMER_MAPPING_SHEET_SIZE;
  const totalPreviewPages = Math.max(1, Math.ceil(activePreviewData.totalFiltered / previewPageSize));
  const totalCmPages = Math.max(1, Math.ceil(customerMappingTotalFiltered / cmPageSize));

  const commitPageJump = () => {
    const num = Number(pageJumpInput);
    if (Number.isFinite(num) && num >= 1) {
      setPreviewPage(Math.min(totalPreviewPages, Math.max(1, Math.trunc(num))));
    } else {
      setPageJumpInput(String(previewPage));
    }
  };

  const commitCmPageJump = () => {
    const num = Number(cmPageJumpInput);
    if (Number.isFinite(num) && num >= 1) {
      setCmPage(Math.min(totalCmPages, Math.max(1, Math.trunc(num))));
    } else {
      setCmPageJumpInput(String(cmPage));
    }
  };

  const toggleCmSort = (field: CustomerMappingSortField) => {
    setCmPage(1);
    if (cmSortBy === field) {
      setCmSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setCmSortBy(field);
      setCmSortDir(field === 'msisdn' ? 'asc' : 'desc');
    }
  };

  const isPreviewTab = subTab === 'filePreview' || subTab === 'combinedPreview';
  const effectiveRefs: ReferenceFilesMetaMap = referenceFiles ?? {
    ordered: orderedCustomerRef,
    mainCohort: null,
    allCityCold: null,
    metabaseDnd: null,
    kamTagged: null,
    manualExclude: null,
    only_telesales_and_kam_order: null,
  };
  const effectiveRefLoading: Record<ReferenceFileRole, boolean> = referenceLoading ?? {
    ordered: Boolean(isLoadingOrderedCustomer),
    mainCohort: false,
    allCityCold: false,
    metabaseDnd: false,
    kamTagged: false,
    manualExclude: false,
    only_telesales_and_kam_order: false,
  };
  const effectiveRefErrors: Record<ReferenceFileRole, string | null> = referenceErrors ?? {
    ordered: orderedCustomerError ?? null,
    mainCohort: null,
    allCityCold: null,
    metabaseDnd: null,
    kamTagged: null,
    manualExclude: null,
    only_telesales_and_kam_order: null,
  };

  const pendingRequiredCount = useMemo(
    () => Object.values(pendingRequiredFiles).filter(Boolean).length,
    [pendingRequiredFiles]
  );
  const totalPendingCount = pendingRequiredCount + pendingCallDetailsFiles.length;
  const isErrorBlocked = files.length > 0 && hasScannedErrors && totalErrors > 0;
  const canFixCombinerErrors =
    files.length > 0 &&
    hasScannedErrors &&
    totalErrors > 0 &&
    !isScanningErrors &&
    !isFixingErrors &&
    !isInspecting &&
    !isCombining;

  const hasAnyRefLoaded =
    Boolean(effectiveRefs.mainCohort) ||
    Boolean(effectiveRefs.allCityCold) ||
    Boolean(effectiveRefs.metabaseDnd) ||
    Boolean(effectiveRefs.kamTagged) ||
    Boolean(effectiveRefs.manualExclude);
  const hasStagedExtra = pendingRequiredCount > 0;
  const hasAnyRefLoading =
    Boolean(effectiveRefLoading.mainCohort) ||
    Boolean(effectiveRefLoading.allCityCold) ||
    Boolean(effectiveRefLoading.metabaseDnd) ||
    Boolean(effectiveRefLoading.kamTagged) ||
    Boolean(effectiveRefLoading.manualExclude);
  const hasAnyRefError =
    Boolean(effectiveRefErrors.mainCohort) ||
    Boolean(effectiveRefErrors.allCityCold) ||
    Boolean(effectiveRefErrors.metabaseDnd) ||
    Boolean(effectiveRefErrors.kamTagged) ||
    Boolean(effectiveRefErrors.manualExclude);
  const hasAnyRefState =
    hasAnyRefLoaded ||
    hasStagedExtra ||
    hasAnyRefLoading ||
    hasAnyRefError ||
    Boolean(extraFolderStatus) ||
    Boolean(extraFolderName);
  const hasAnySelection = files.length > 0 || totalPendingCount > 0 || hasAnyRefState;
  const showSubNav = files.length > 0 || hasAnyExtraPreviewFile || subTab !== 'files';

  const renderExtraFileCards = () => (
    <ExtraRequiredFilesSection
      title="Required Data Folder"
      referenceFiles={effectiveRefs}
      referenceLoading={effectiveRefLoading}
      referenceProgress={referenceProgress}
      referenceErrors={effectiveRefErrors}
      pendingReferenceFiles={pendingRequiredFiles}
      extraFolderPaths={extraFolderPaths}
      rawReferenceFiles={rawReferenceFiles}
      onPreviewFile={onPreviewFile}
      headerRight={
        <div className="flex items-center gap-2 shrink-0">
          {extraFolderName && (
            <span
              className="text-[11px] text-[#64748b] truncate max-w-[260px]"
              title={extraFolderName}
            >
              {extraFolderName}
            </span>
          )}
          {pendingRequiredCount > 0 && onClearPendingRequiredFiles && !isErrorBlocked && (
            <button
              type="button"
              onClick={onClearPendingRequiredFiles}
              className="inline-flex items-center gap-1 rounded border border-[#cbd5e1] bg-white hover:bg-[#fef2f2] hover:border-[#fecaca] hover:text-[#dc2626] px-2 py-0.5 text-[11px] font-medium text-[#475569] cursor-pointer whitespace-nowrap"
            >
              <X className="h-3 w-3" />
              Clear Pending
            </button>
          )}
        </div>
      }
    />
  );

  return (
    <main className="flex-1 w-full flex flex-col min-h-0 bg-[#f8fafc] font-sans text-[#0f172a]">
      {/* Hidden multi-file picker */}
      <input
        ref={inputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv,.zip"
        onChange={(e) => {
          if (e.target.files?.length) {
            const snapshot = Array.from(e.target.files);
            e.target.value = '';
            if (onStageFiles) {
              onStageFiles(snapshot, { mainOnly: true });
            } else {
              onAddFiles(snapshot);
            }
          } else {
            e.target.value = '';
          }
        }}
        className="hidden"
      />
      {/* Hidden Extra File Folder picker (always mounted across tabs) */}
      <input
        ref={refFolderInputRef}
        type="file"
        multiple
        webkitdirectory=""
        className="hidden"
        onChange={(e) => {
          if (e.target.files?.length) {
            const snapshot = Array.from(e.target.files);
            e.target.value = '';
            if (onStageFiles) {
              onStageFiles(snapshot, { referenceOnly: true });
            } else if (onSelectReferenceFolder) {
              onSelectReferenceFolder(snapshot);
            }
          } else {
            e.target.value = '';
          }
        }}
      />
      <input
        ref={orderedInputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) {
            if (onUploadReferenceFile) onUploadReferenceFile('ordered', f);
            else if (onUploadOrderedCustomer) onUploadOrderedCustomer(f);
          }
          e.target.value = '';
        }}
      />

      {/* Edge-to-Edge Sub-Navigation Bar */}
      {showSubNav && (
      <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 border-b border-[#e2e8f0] bg-white shrink-0">
        <nav aria-label="Combined and Organized File sections" className="flex items-center gap-1 overflow-x-auto">
          <button
            type="button"
            disabled={isErrorBlocked}
            onClick={() => setSubTab('files')}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
              subTab === 'files'
                ? 'border-[#15803d] text-[#0f172a]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <FolderOpen
              className={`h-3.5 w-3.5 ${subTab === 'files' ? 'text-[#15803d]' : 'text-[#94a3b8]'}`}
            />
            <span>Files &amp; Folders</span>
          </button>

          <button
            type="button"
            disabled={files.length === 0 && !hasAnyExtraPreviewFile}
            onClick={() => {
              if (activeRefRolePreview) {
                handleOpenReferencePreview(activeRefRolePreview);
              } else if (activePreviewFile) {
                handleOpenFilePreview(activePreviewFile.id);
              } else if (firstLoadedExtraRole) {
                handleOpenReferencePreview(firstLoadedExtraRole);
              }
            }}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
              subTab === 'filePreview'
                ? 'border-[#15803d] text-[#0f172a]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <Eye
              className={`h-3.5 w-3.5 ${subTab === 'filePreview' ? 'text-[#15803d]' : 'text-[#94a3b8]'}`}
            />
            <span>File Preview</span>
          </button>

          <button
            type="button"
            disabled={isErrorBlocked || (files.length === 0 && uniqueLeadStatusItems.length === 0)}
            onClick={handleOpenMappingTab}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
              subTab === 'mapping'
                ? 'border-[#15803d] text-[#0f172a]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <Tag
              className={`h-3.5 w-3.5 ${subTab === 'mapping' ? 'text-[#15803d]' : 'text-[#94a3b8]'}`}
            />
            <span>Mapping</span>
          </button>

          <button
            type="button"
            disabled={isErrorBlocked || files.length === 0}
            onClick={handleOpenCombinedPreview}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
              subTab === 'combinedPreview'
                ? 'border-[#15803d] text-[#0f172a]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <Layers
              className={`h-3.5 w-3.5 ${subTab === 'combinedPreview' ? 'text-[#15803d]' : 'text-[#94a3b8]'}`}
            />
            <span>Combined Preview</span>
          </button>

          <button
            type="button"
            disabled={isErrorBlocked || files.length === 0}
            onClick={handleOpenCustomerMappingTab}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
              subTab === 'customerMapping'
                ? 'border-[#15803d] text-[#0f172a]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <Users
              className={`h-3.5 w-3.5 ${subTab === 'customerMapping' ? 'text-[#15803d]' : 'text-[#94a3b8]'}`}
            />
            <span>Customer Mapping Data</span>
          </button>

          <button
            type="button"
            disabled={isErrorBlocked || files.length === 0}
            onClick={handleOpenAllExportFilesTab}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
              subTab === 'allExportFiles'
                ? 'border-[#15803d] text-[#0f172a]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <FolderDown
              className={`h-3.5 w-3.5 ${subTab === 'allExportFiles' ? 'text-[#15803d]' : 'text-[#94a3b8]'}`}
            />
            <span>All Export Files</span>
          </button>

          <button
            type="button"
            disabled={isErrorBlocked || files.length === 0}
            onClick={handleOpenCombinedSummaryTab}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
              subTab === 'combinedSummary'
                ? 'border-[#15803d] text-[#0f172a]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <BarChart3
              className={`h-3.5 w-3.5 ${subTab === 'combinedSummary' ? 'text-[#15803d]' : 'text-[#94a3b8]'}`}
            />
            <span>Combined Summary</span>
          </button>
        </nav>
      </div>
      )}

      {/* Main Content Viewport */}
      <div className={`flex-1 w-full min-h-0 ${subTab === 'files' ? 'overflow-auto' : 'overflow-hidden'}`}>
        {subTab === 'files' ? (
          <div
            onDragOver={(e) => {
              e.preventDefault();
              if (!isDraggingUpload) setIsDraggingUpload(true);
            }}
            onDragLeave={(e) => {
              if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
              setIsDraggingUpload(false);
            }}
            onDrop={handleDropUpload}
            className={`w-full min-h-full px-6 py-4 space-y-4 transition-colors ${
              isDraggingUpload && !hasAnySelection ? 'bg-[#ecfdf5]/40' : ''
            }`}
          >
            {/* Blocking Error Banner when validation errors exist after combine */}
            {isErrorBlocked && (
              <div
                role="alert"
                className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-[#fecaca] bg-[#fef2f2] px-4 py-3 text-xs text-[#7f1d1d]"
              >
                <div className="flex items-center gap-2 font-semibold">
                  <AlertTriangle className="h-4 w-4 text-[#b91c1c] shrink-0" />
                  <span>
                    {totalErrors.toLocaleString()} validation error{totalErrors === 1 ? '' : 's'} detected. Resolve all errors before continuing.
                  </span>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      if (activePreviewFile) {
                        handleOpenFilePreview(activePreviewFile.id);
                      } else if (files[0]) {
                        handleOpenFilePreview(files[0].id);
                      } else {
                        setSubTab('filePreview');
                      }
                      setShowErrorPreview(true);
                    }}
                    className="btn-error-blink inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold whitespace-nowrap cursor-pointer"
                  >
                    <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                    <span>Error Preview</span>
                  </button>
                  {onFixAllErrors && (
                    <button
                      type="button"
                      disabled={!canFixCombinerErrors}
                      onClick={onFixAllErrors}
                      className="btn-error-blink inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold whitespace-nowrap cursor-pointer disabled:opacity-60"
                    >
                      {isFixingErrors ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <Wrench className="h-3.5 w-3.5" />
                      )}
                      <span>{isFixingErrors ? 'Fixing All Errors…' : 'Fix All Errors'}</span>
                    </button>
                  )}
                </div>
              </div>
            )}

            {/* Single Horizontal Action Bar — Left: Required Data Folder + Select File | Right: Upload + Combine All Data + Cancel */}
            {(() => {
              const isExtraLocked = extraRequiredLocked || hasAnyRefLoaded || hasStagedExtra || isErrorBlocked;
              const hasPendingMainFiles = pendingCallDetailsFiles.length > 0;
              const showCombineAllData =
                files.length > 0 && !isInspecting && !hasPendingMainFiles;

              return (
                <div className="flex flex-wrap items-center justify-between gap-4 pb-0.5">
                  {/* Left Group */}
                  <div className="flex items-center gap-2 shrink-0">
                    <button
                      type="button"
                      disabled={isExtraLocked}
                      onClick={() => {
                        if (isExtraLocked) return;
                        refFolderInputRef.current?.click();
                      }}
                      title={
                        isErrorBlocked
                          ? 'Fix all validation errors before selecting new files'
                          : isExtraLocked
                            ? 'Required Data Folder already selected/loaded for this session'
                            : 'Select Required Data Folder (Main Cohort, All City Cohort, Metabase DND List, KAM Tagged Customer List, Manual Exclude List, Only Telesales & KAM Order)'
                      }
                      className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
                        isExtraLocked
                          ? 'bg-[#e2e8f0] text-[#94a3b8] border border-[#cbd5e1] cursor-not-allowed'
                          : 'bg-[#0f172a] hover:bg-[#1e293b] text-white cursor-pointer'
                      }`}
                    >
                      <FolderOpen className="h-3.5 w-3.5" />
                      <span>Required Data Folder</span>
                    </button>

                    <button
                      type="button"
                      disabled={isErrorBlocked}
                      onClick={() => inputRef.current?.click()}
                      title={
                        isErrorBlocked
                          ? 'Fix all validation errors before adding files'
                          : 'Select individual CSV or Excel files into Call Details'
                      }
                      className="inline-flex items-center gap-1.5 rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-3 py-1.5 text-xs font-semibold text-[#0f172a] transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed"
                    >
                      <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d]" />
                      <span>Select File</span>
                    </button>
                  </div>

                  {/* Right Group (spaced apart with clear horizontal gap) */}
                  <div className="flex items-center gap-2 shrink-0 ml-auto">
                    {uploadCompleted && !isInspecting && !inspectBatchProgress && !isErrorBlocked && (
                      <span
                        role="status"
                        aria-live="polite"
                        className="inline-flex items-center gap-1 text-xs font-medium text-[#15803d] whitespace-nowrap shrink-0 pr-1"
                      >
                        <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                        <span>Uploaded successfully</span>
                      </span>
                    )}

                    <button
                      type="button"
                      disabled={
                        isErrorBlocked ||
                        totalPendingCount === 0 ||
                        isCombining ||
                        isScanningErrors ||
                        isInspecting ||
                        isExportingCustomerMapping
                      }
                      onClick={() => onUploadStagedFiles?.()}
                      title="Upload each section's pending items to its matching destination"
                      className="inline-flex items-center gap-1.5 rounded-md bg-[#15803d] hover:bg-[#166534] px-3.5 py-1.5 text-xs font-semibold text-white transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed shadow-xs"
                    >
                      <Upload className="h-3.5 w-3.5" />
                      <span>
                        {totalPendingCount > 0
                          ? `Upload (${totalPendingCount})`
                          : 'Upload'}
                      </span>
                    </button>

                    {showCombineAllData && (
                      <button
                        type="button"
                        disabled={
                          isErrorBlocked ||
                          isCombining ||
                          isPreCombining ||
                          isExportingCustomerMapping
                        }
                        onClick={handleCombineAllData}
                        title="Pre-combine and pre-index all uploaded detail files once so subsequent tabs open instantly"
                        className={`inline-flex items-center gap-1.5 rounded-md px-3.5 py-1.5 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed shadow-xs ${
                          isAllDataCombined
                            ? 'border border-[#86efac] bg-[#f0fdf4] text-[#15803d] hover:bg-[#dcfce7]'
                            : 'bg-[#0f172a] hover:bg-[#1e293b] text-white'
                        }`}
                      >
                        {isPreCombining ? (
                          <Loader2 className="h-3.5 w-3.5 animate-spin" />
                        ) : isAllDataCombined ? (
                          <CheckCircle2 className="h-3.5 w-3.5" />
                        ) : (
                          <Layers className="h-3.5 w-3.5" />
                        )}
                        <span>
                          {isPreCombining
                            ? `Combining ${formatProgressPct(combineAllProgress?.percent)}`
                            : isAllDataCombined
                              ? 'All Data Combined'
                              : 'Combine All Data'}
                        </span>
                      </button>
                    )}

                    {(totalPendingCount > 0 || files.length > 0) && (
                      <button
                        type="button"
                        disabled={
                          isErrorBlocked ||
                          isCombining ||
                          isScanningErrors ||
                          isInspecting ||
                          isPreCombining ||
                          isExportingCustomerMapping
                        }
                        onClick={() => {
                          if (totalPendingCount > 0) {
                            onClearStagedFiles?.();
                          } else {
                            onClearAll();
                          }
                        }}
                        title={
                          totalPendingCount > 0
                            ? 'Cancel pending selected files'
                            : 'Cancel imported files'
                        }
                        className="inline-flex items-center gap-1.5 rounded-md border border-[#cbd5e1] bg-white hover:bg-[#fef2f2] hover:border-[#fecaca] hover:text-[#dc2626] px-3 py-1.5 text-xs font-semibold text-[#475569] transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed"
                      >
                        <X className="h-3.5 w-3.5" />
                        <span>Cancel</span>
                      </button>
                    )}
                  </div>
                </div>
              );
            })()}

            {isPreCombining && combineAllProgress && (
              <div className="rounded-xl border border-[#bbf7d0] bg-[#f0fdf4] px-4 py-3 space-y-2">
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                  <div className="flex items-center gap-2 font-semibold text-[#0f172a] min-w-0">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d] shrink-0" />
                    <span className="truncate">{combineAllProgress.phase}</span>
                  </div>
                  <div className="flex items-center gap-3 text-[11px] font-mono tabular-nums text-[#334155] shrink-0">
                    {combineAllProgress.totalFiles !== undefined && combineAllProgress.totalFiles > 0 && (
                      <span>
                        Files: {combineAllProgress.filesDone ?? 0}/{combineAllProgress.totalFiles}
                      </span>
                    )}
                    {combineAllProgress.rowsProcessed !== undefined && combineAllProgress.rowsProcessed > 0 && (
                      <span>{combineAllProgress.rowsProcessed.toLocaleString()} rows</span>
                    )}
                    <ElapsedTimer
                      showIcon
                      startedAt={combineAllProgress.startedAt}
                      className="font-mono tabular-nums text-[#334155]"
                    />
                    <span className="font-bold text-[#15803d]">
                      {formatProgressPct(combineAllProgress.percent)}
                    </span>
                  </div>
                </div>
                <div className="h-2 w-full rounded-full bg-[#dcfce7] overflow-hidden">
                  <div
                    className="h-full rounded-full bg-[#15803d] transition-[width] duration-150 ease-out"
                    style={{ width: `${Math.min(100, Math.max(2, combineAllProgress.percent))}%` }}
                  />
                </div>
              </div>
            )}

            {extraFolderStatus && (extraFolderStatus.kind === 'error' || extraFolderStatus.kind === 'warning') && (
              <div
                role="alert"
                className={`flex items-start gap-2 rounded-lg border px-3.5 py-2.5 text-xs ${
                  extraFolderStatus.kind === 'error'
                    ? 'border-[#fecaca] bg-[#fef2f2] text-[#991b1b]'
                    : 'border-[#fde68a] bg-[#fffbeb] text-[#92400e]'
                }`}
              >
                <AlertTriangle
                  className={`h-4 w-4 shrink-0 mt-0.5 ${
                    extraFolderStatus.kind === 'error' ? 'text-[#dc2626]' : 'text-[#d97706]'
                  }`}
                />
                <span className="leading-[1.45]">{extraFolderStatus.message}</span>
              </div>
            )}

            {/* Section 1: Extra Required Files (shared 5-file list & compact Call Details style) */}
            {hasAnyRefState && renderExtraFileCards()}

            {/* Section 2: Main File (Call Details) — displays pending Call Details files independently when none uploaded yet */}
            {files.length === 0 && (
              <section
                onDragOver={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  if (!isDraggingUpload) setIsDraggingUpload(true);
                }}
                onDragLeave={(e) => {
                  if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
                  setIsDraggingUpload(false);
                }}
                onDrop={handleDropUpload}
                className={`w-full rounded-xl border overflow-hidden transition-colors ${
                  isDraggingUpload
                    ? 'border-[#15803d] bg-[#ecfdf5]/50 ring-2 ring-[#15803d]/15'
                    : 'border-[#cbd5e1] bg-white'
                }`}
              >
                <div className="flex items-center justify-between gap-2 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
                  <div className="flex items-center gap-2 min-w-0">
                    <FolderOpen className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                    <span className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                      Main File · Call Details
                    </span>
                    <span className="font-mono text-[11px] text-[#64748b] tabular-nums whitespace-nowrap">
                      {pendingCallDetailsFiles.length}{' '}
                      {pendingCallDetailsFiles.length === 1 ? 'File' : 'Files'}
                      {pendingCallDetailsFiles.length > 0 ? ' · Pending upload' : ''}
                    </span>
                  </div>
                  {pendingCallDetailsFiles.length > 0 && onClearPendingCallDetailsFiles && !isErrorBlocked && (
                    <button
                      type="button"
                      onClick={onClearPendingCallDetailsFiles}
                      className="inline-flex items-center gap-1 rounded border border-[#cbd5e1] bg-white hover:bg-[#fef2f2] hover:border-[#fecaca] hover:text-[#dc2626] px-2 py-0.5 text-[11px] font-medium text-[#475569] cursor-pointer whitespace-nowrap"
                    >
                      <X className="h-3 w-3" />
                      Clear
                    </button>
                  )}
                </div>
                {pendingCallDetailsFiles.length > 0 ? (
                  <div className="overflow-x-auto">
                    <table className="w-full border-collapse text-left text-xs">
                      <thead className="bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[11px] uppercase tracking-wider">
                        <tr>
                          <th className="w-12 px-4 py-2 font-semibold">#</th>
                          <th className="px-4 py-2 font-semibold">File Name</th>
                          <th className="w-24 px-4 py-2 font-semibold">Format</th>
                          <th className="w-28 px-4 py-2 font-semibold text-right">File Size</th>
                          <th className="w-28 px-4 py-2 font-semibold">Status</th>
                          <th className="w-24 px-4 py-2 font-semibold text-center">Preview</th>
                          <th className="w-16 px-4 py-2 font-semibold text-right">Action</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-[#f1f5f9]">
                        {pendingCallDetailsFiles.map((item, idx) => (
                          <tr key={item.id} className="hover:bg-[#f8fafc]">
                            <td className="px-4 py-2.5 font-mono text-[11px] text-[#64748b] tabular-nums">
                              {idx + 1}
                            </td>
                            <td className="px-4 py-2.5 font-medium text-[#0f172a]" title={item.relativePath}>
                              <div className="flex items-center gap-2 min-w-0">
                                <FileSpreadsheet className="h-4 w-4 text-[#15803d] shrink-0" />
                                <span className="truncate max-w-[420px]">{item.file.name}</span>
                              </div>
                            </td>
                            <td className="px-4 py-2.5 font-mono text-[11px] font-semibold uppercase text-[#475569]">
                              {item.fileExt.toUpperCase()}
                            </td>
                            <td className="px-4 py-2.5 text-right font-mono text-[11px] tabular-nums text-[#475569]">
                              {formatBytes(item.file.size)}
                            </td>
                            <td className="px-4 py-2.5">
                              <span className="inline-flex items-center rounded bg-[#fffbeb] border border-[#fde68a] px-2 py-0.5 text-[10.5px] font-semibold text-[#92400e]">
                                Pending
                              </span>
                            </td>
                            <td className="px-4 py-2.5 text-center whitespace-nowrap">
                              {onPreviewFile ? (
                                <button
                                  type="button"
                                  onClick={() => onPreviewFile(item.file, item.file.name, 'Call Details')}
                                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                                  title={`Preview ${item.file.name}`}
                                >
                                  <Eye className="h-3.5 w-3.5" />
                                  <span>Preview</span>
                                </button>
                              ) : (
                                <span className="text-[#cbd5e1]">—</span>
                              )}
                            </td>
                            <td className="px-4 py-2.5 text-right">
                              {onRemoveStagedFile && (
                                <button
                                  type="button"
                                  disabled={isErrorBlocked}
                                  onClick={() => onRemoveStagedFile(item.id)}
                                  aria-label={`Remove ${item.file.name}`}
                                  className="rounded p-1 text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] cursor-pointer disabled:opacity-40"
                                >
                                  <X className="h-3.5 w-3.5" />
                                </button>
                              )}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                ) : (
                  <div className="px-4 py-6 flex flex-col sm:flex-row items-center justify-center gap-2 text-xs text-[#64748b]">
                    <Upload className="h-4 w-4 text-[#94a3b8] shrink-0" />
                    <span>
                      Drag &amp; drop folders or files here, or use{' '}
                      <button
                        type="button"
                        disabled={isCombining || isScanningErrors || isErrorBlocked}
                        onClick={() => inputRef.current?.click()}
                        className="font-semibold text-[#15803d] hover:underline cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed"
                      >
                        Select File
                      </button>
                      , then click <strong className="text-[#0f172a]">Upload</strong>.
                    </span>
                  </div>
                )}
              </section>
            )}

            {/* Batch Indexing Progress Strip */}
            {isInspecting && inspectBatchProgress && (
              <div className="w-full rounded-lg border border-[#bbf7d0] bg-white px-4 py-3">
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-2">
                  <div className="flex items-center gap-2 font-semibold text-[#0f172a]">
                    <Loader2 className="h-3.5 w-3.5 text-[#15803d] animate-spin shrink-0" />
                    <span>
                      Inspecting files ({inspectBatchProgress.completedFiles}/
                      {inspectBatchProgress.totalFiles})
                    </span>
                  </div>
                  <div className="flex items-center gap-4 font-mono tabular-nums text-[#475569]">
                    <span>{inspectBatchProgress.rowsLoaded.toLocaleString()} rows</span>
                    <ElapsedTimer
                      showIcon
                      startedAt={inspectBatchProgress.startedAt}
                      className="font-mono tabular-nums text-[#334155]"
                    />
                    <span className="font-bold text-[#15803d]">
                      {formatProgressPct(inspectBatchProgress.percent)}
                    </span>
                  </div>
                </div>
                <div className="h-2 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
                  <div
                    className="h-full bg-[#15803d] transition-all duration-150"
                    style={{ width: `${Math.max(3, inspectBatchProgress.percent)}%` }}
                  />
                </div>
              </div>
            )}

            {/* Exact Per-File Upload/Inspect Errors Alert */}
            {erroredUploadFiles.length > 0 && (
              <div
                role="alert"
                className="w-full rounded-lg border border-[#fecaca] bg-[#fef2f2] px-4 py-3 text-xs text-[#991b1b] space-y-1.5"
              >
                <div className="flex items-center gap-2 font-semibold">
                  <AlertTriangle className="h-4 w-4 text-[#dc2626] shrink-0" />
                  <span>
                    {erroredUploadFiles.length} file{erroredUploadFiles.length === 1 ? '' : 's'} failed to read:
                  </span>
                </div>
                <ul className="space-y-1 pl-6 list-disc font-mono text-[11px]">
                  {erroredUploadFiles.map((f) => (
                    <li key={f.id}>
                      <span className="font-semibold text-[#7f1d1d]">{f.file.name}</span>
                      {' — '}
                      <span>{f.error || 'Could not inspect file.'}</span>
                    </li>
                  ))}
                </ul>
              </div>
            )}

            {/* Organized File Queue Table (also accepts drag-and-drop to append more files) */}
            {files.length > 0 && (
              <div
                onDragOver={(e) => {
                  e.preventDefault();
                  if (!draggedFileId && !isDraggingUpload) setIsDraggingUpload(true);
                }}
                onDragLeave={(e) => {
                  if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
                  setIsDraggingUpload(false);
                }}
                onDrop={(e) => {
                  if (!draggedFileId) {
                    void handleDropUpload(e);
                  }
                }}
                className={`w-full rounded-xl border overflow-hidden transition-colors ${
                  isDraggingUpload
                    ? 'border-[#15803d] border-dashed bg-[#ecfdf5]/40 ring-2 ring-[#15803d]/15'
                    : 'border-[#e2e8f0] bg-white'
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
                  <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 min-w-0">
                    <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                      <FolderOpen className="h-3.5 w-3.5 text-[#15803d]" />
                      Main File · Call Details ({files.length} {files.length === 1 ? 'file' : 'files'})
                    </span>
                    {(overallDateRange.minDate || overallDateRange.maxDate) && (
                      <span className="inline-flex items-center gap-1.5 font-mono text-[11px] tabular-nums text-[#475569] whitespace-nowrap">
                        <span className="text-[#cbd5e1]" aria-hidden="true">·</span>
                        <span>
                          Min Date:{' '}
                          <strong className="text-[#0f172a]">
                            {formatDateOnlyLabel(overallDateRange.minDate) ?? '—'}
                          </strong>
                        </span>
                        <span className="text-[#cbd5e1]" aria-hidden="true">·</span>
                        <span>
                          Max Date:{' '}
                          <strong className="text-[#0f172a]">
                            {formatDateOnlyLabel(overallDateRange.maxDate) ?? '—'}
                          </strong>
                        </span>
                      </span>
                    )}
                  </div>
                  <span className="font-mono text-[11px] tabular-nums text-[#64748b] whitespace-nowrap shrink-0">
                    {totalRows.toLocaleString()} total rows · {formatBytes(totalSize)}
                  </span>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-max min-w-full border-collapse text-left text-xs">
                    <thead className="bg-white border-b border-[#e2e8f0] text-[#64748b] text-[11px] uppercase tracking-wider">
                      <tr>
                        <th className="w-24 px-4 py-2.5 font-semibold">Order</th>
                        <th className="px-4 py-2.5 font-semibold">File Name</th>
                        <th className="w-16 px-4 py-2.5 font-semibold">Format</th>
                        <th className="w-28 px-4 py-2.5 font-semibold text-right">Rows</th>
                        <th className="w-24 px-4 py-2.5 font-semibold text-right">Size</th>
                        <th className="w-56 px-4 py-2.5 font-semibold">Min / Max Date</th>
                        <th className="w-48 px-4 py-2.5 font-semibold">15-Col Schema</th>
                        <th className="w-28 px-4 py-2.5 font-semibold">Validation</th>
                        <th className="w-24 px-4 py-2.5 font-semibold">Cross-File</th>
                        <th className="w-32 px-4 py-2.5 font-semibold">Read Status</th>
                        <th className="w-28 px-4 py-2.5 font-semibold text-right">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#f1f5f9]">
                      {files.map((item, idx) => {
                        const schema = getSchemaStatus(item);
                        const isDragTarget = dragOverFileId === item.id && draggedFileId !== item.id;
                        const fmt = item.formatReport;
                        const fileErrSummary = errorFileSummaryMap.get(item.id);

                        return (
                          <tr
                            key={item.id}
                            draggable={!isCombining && !isScanningErrors}
                            onDragStart={(e) => {
                              setDraggedFileId(item.id);
                              e.dataTransfer.effectAllowed = 'move';
                            }}
                            onDragOver={(e) => {
                              if (draggedFileId) {
                                e.preventDefault();
                                setDragOverFileId(item.id);
                              }
                            }}
                            onDragLeave={() => {
                              if (dragOverFileId === item.id) setDragOverFileId(null);
                            }}
                            onDrop={(e) => {
                              e.preventDefault();
                              if (draggedFileId && draggedFileId !== item.id) {
                                onReorderFileToIndex(draggedFileId, idx);
                              }
                              setDraggedFileId(null);
                              setDragOverFileId(null);
                            }}
                            onDragEnd={() => {
                              setDraggedFileId(null);
                              setDragOverFileId(null);
                            }}
                            className={`h-11 transition-colors ${
                              item.status === 'error'
                                ? 'bg-[#fef2f2]/60 hover:bg-[#fef2f2]'
                                : isDragTarget
                                  ? 'bg-[#ecfdf5] ring-2 ring-inset ring-[#15803d]'
                                  : draggedFileId === item.id
                                    ? 'opacity-50 bg-[#f8fafc]'
                                    : 'hover:bg-[#f8fafc]'
                            }`}
                          >
                            <td className="px-4 py-2">
                              <div className="flex items-center gap-1.5">
                                <GripVertical className="h-4 w-4 text-[#94a3b8] cursor-grab shrink-0" />
                                <select
                                  aria-label={`Position for ${item.file.name}`}
                                  disabled={isCombining || isScanningErrors}
                                  value={idx}
                                  onChange={(e) =>
                                    onReorderFileToIndex(item.id, Number(e.target.value))
                                  }
                                  className="rounded border border-[#cbd5e1] bg-white px-1.5 py-1 font-mono text-xs font-semibold tabular-nums text-[#0f172a] focus:border-[#15803d] focus:outline-none cursor-pointer"
                                >
                                  {files.map((_, pos) => (
                                    <option key={pos} value={pos}>
                                      #{pos + 1}
                                    </option>
                                  ))}
                                </select>
                              </div>
                            </td>
                            <td className="px-4 py-2 min-w-0">
                              <div className="flex items-center gap-2 min-w-0">
                                <FileSpreadsheet
                                  className={`h-4 w-4 shrink-0 ${
                                    item.status === 'error' ? 'text-[#dc2626]' : 'text-[#15803d]'
                                  }`}
                                />
                                <span
                                  title={item.file.name}
                                  className={`font-semibold truncate max-w-[280px] ${
                                    item.status === 'error'
                                      ? 'text-[#dc2626]'
                                      : 'text-[#0f172a]'
                                  }`}
                                >
                                  {item.file.name}
                                </span>
                              </div>
                            </td>
                            <td className="px-4 py-2 font-mono text-[11px] font-semibold uppercase text-[#475569] whitespace-nowrap">
                              {item.fileExt}
                            </td>
                            <td className="px-4 py-2 text-right font-mono tabular-nums text-[#0f172a] whitespace-nowrap">
                              {item.rowCount !== undefined
                                ? item.rowCount.toLocaleString()
                                : '—'}
                            </td>
                            <td className="px-4 py-2 text-right font-mono tabular-nums text-[#64748b] whitespace-nowrap">
                              {formatBytes(item.file.size)}
                            </td>
                            <td className="px-4 py-2 font-mono text-[11px] tabular-nums text-[#475569] whitespace-nowrap">
                              {item.minDate || item.maxDate ? (
                                <span>
                                  {formatDateOnlyLabel(item.minDate) ?? '—'}{' '}
                                  <span className="text-[#94a3b8]">→</span>{' '}
                                  {formatDateOnlyLabel(item.maxDate) ?? '—'}
                                </span>
                              ) : (
                                <span className="text-[#94a3b8]">—</span>
                              )}
                            </td>
                            <td className="px-4 py-2 whitespace-nowrap">
                              {item.error ? (
                                <span
                                  className="text-[#dc2626] font-medium truncate block max-w-[180px]"
                                  title={item.error}
                                >
                                  {item.error}
                                </span>
                              ) : fmt ? (
                                <span
                                  className={`inline-flex items-center gap-1.5 text-xs font-semibold ${
                                    fmt.isMatch ? 'text-[#15803d]' : 'text-[#dc2626]'
                                  }`}
                                >
                                  {fmt.isMatch ? (
                                    <>
                                      <ShieldCheck className="h-3.5 w-3.5 shrink-0" />
                                      <span>15/15 Verified</span>
                                    </>
                                  ) : (
                                    <>
                                      <ShieldAlert className="h-3.5 w-3.5 shrink-0" />
                                      <span>{summarizeFormatMismatch(item)}</span>
                                    </>
                                  )}
                                </span>
                              ) : (
                                <span className="text-[#94a3b8]">Checking…</span>
                              )}
                            </td>
                            <td className="px-4 py-2 whitespace-nowrap">
                              {item.status === 'error' ? (
                                <span className="inline-flex items-center gap-1 font-semibold text-[#dc2626]">
                                  <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                                  Read error
                                </span>
                              ) : hasScannedErrors && fileErrSummary ? (
                                fileErrSummary.errorCount > 0 ? (
                                  <button
                                    type="button"
                                    onClick={() => handleOpenErrorsTab(item.id)}
                                    className="inline-flex items-center gap-1 rounded border border-[#fcd34d] bg-[#fffbeb] hover:bg-[#fef3c7] px-2 py-0.5 font-mono text-[11px] font-semibold text-[#b45309] cursor-pointer"
                                    title={`View errors in ${item.file.name}`}
                                  >
                                    <AlertTriangle className="h-3 w-3 shrink-0 text-[#d97706]" />
                                    {fileErrSummary.errorCount.toLocaleString()} err
                                  </button>
                                ) : (
                                  <span className="inline-flex items-center gap-1 text-[11px] font-medium text-[#15803d]">
                                    <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                                    0 err
                                  </span>
                                )
                              ) : (
                                <button
                                  type="button"
                                  disabled={isInspecting || isScanningErrors}
                                  onClick={() => handleOpenErrorsTab(item.id)}
                                  className="text-[11px] text-[#64748b] hover:text-[#0f172a] hover:underline cursor-pointer disabled:opacity-40"
                                >
                                  Scan
                                </button>
                              )}
                            </td>
                            <td className="px-4 py-2">
                              {item.headers ? (
                                <span
                                  className={`inline-flex items-center gap-1 font-medium ${
                                    schema.ok ? 'text-[#15803d]' : 'text-[#d97706]'
                                  }`}
                                >
                                  {schema.ok ? (
                                    <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                                  ) : (
                                    <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                                  )}
                                  {schema.label}
                                </span>
                              ) : (
                                <span className="text-[#94a3b8]">Pending</span>
                              )}
                            </td>
                            <td className="px-4 py-2">
                              <div className="flex items-center gap-2">
                                <div className="flex-1 h-1.5 rounded-full bg-[#e2e8f0] overflow-hidden">
                                  <div
                                    className={`h-full transition-all duration-150 ${
                                      item.status === 'error'
                                        ? 'bg-[#dc2626]'
                                        : item.status === 'done'
                                          ? 'bg-[#15803d]'
                                          : 'bg-[#059669]'
                                    }`}
                                    style={{ width: `${item.progress}%` }}
                                  />
                                </div>
                                <span className="w-14 text-right font-mono text-[11px] font-semibold tabular-nums text-[#334155]">
                                  {formatProgressPct(item.progress)}
                                </span>
                              </div>
                            </td>
                            <td className="px-4 py-2 text-right">
                              <div className="inline-flex items-center gap-1">
                                {onPreviewFile && (
                                  <button
                                    type="button"
                                    onClick={() => onPreviewFile(item.file, item.file.name, 'Call Details')}
                                    className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors"
                                    title={`Preview ${item.file.name}`}
                                  >
                                    <Eye className="h-3.5 w-3.5" />
                                    <span>Preview</span>
                                  </button>
                                )}
                                <button
                                  type="button"
                                  disabled={isErrorBlocked || isCombining || idx === 0}
                                  onClick={() => onMoveFile(item.id, 'up')}
                                  aria-label="Move up"
                                  className="rounded p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] disabled:opacity-30 cursor-pointer"
                                >
                                  <ArrowUp className="h-3.5 w-3.5" />
                                </button>
                                <button
                                  type="button"
                                  disabled={isErrorBlocked || isCombining || idx === files.length - 1}
                                  onClick={() => onMoveFile(item.id, 'down')}
                                  aria-label="Move down"
                                  className="rounded p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] disabled:opacity-30 cursor-pointer"
                                >
                                  <ArrowDown className="h-3.5 w-3.5" />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })}
                      {pendingCallDetailsFiles.map((item, pIdx) => (
                        <tr key={item.id} className="bg-[#fffbeb]/40 hover:bg-[#fffbeb]/70">
                          <td className="px-4 py-2 font-mono text-[11px] text-[#92400e] tabular-nums">
                            {files.length + pIdx + 1}
                          </td>
                          <td className="px-4 py-2 font-medium text-[#0f172a]" title={item.relativePath}>
                            <div className="flex items-center gap-2 min-w-0">
                              <FileSpreadsheet className="h-4 w-4 text-[#15803d] shrink-0" />
                              <span className="truncate max-w-[300px]">{item.file.name}</span>
                            </div>
                          </td>
                          <td className="px-4 py-2 font-mono text-[11px] font-semibold uppercase text-[#475569]">
                            {item.fileExt.toUpperCase()}
                          </td>
                          <td className="px-4 py-2 text-right font-mono text-[11px] text-[#94a3b8]">
                            —
                          </td>
                          <td className="px-4 py-2 text-right font-mono text-[11px] tabular-nums text-[#475569]">
                            {formatBytes(item.file.size)}
                          </td>
                          <td className="px-4 py-2 text-[11px] text-[#94a3b8]">—</td>
                          <td className="px-4 py-2 text-[11px] text-[#94a3b8]">—</td>
                          <td className="px-4 py-2">
                            <span className="inline-flex items-center rounded bg-[#fffbeb] border border-[#fde68a] px-2 py-0.5 text-[10.5px] font-semibold text-[#92400e]">
                              Pending
                            </span>
                          </td>
                          <td className="px-4 py-2 text-[11px] text-[#94a3b8]">—</td>
                          <td className="px-4 py-2 text-[11px] text-[#92400e]">
                            Click Upload
                          </td>
                          <td className="px-4 py-2 text-right">
                            <div className="inline-flex items-center gap-1.5 justify-end">
                              {onPreviewFile && (
                                <button
                                  type="button"
                                  onClick={() => onPreviewFile(item.file, item.file.name, 'Call Details')}
                                  className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors"
                                  title={`Preview ${item.file.name}`}
                                >
                                  <Eye className="h-3.5 w-3.5" />
                                  <span>Preview</span>
                                </button>
                              )}
                              {onRemoveStagedFile && (
                                <button
                                  type="button"
                                  disabled={isErrorBlocked}
                                  onClick={() => onRemoveStagedFile(item.id)}
                                  aria-label={`Remove ${item.file.name}`}
                                  className="rounded p-1.5 text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] cursor-pointer disabled:opacity-40"
                                >
                                  <X className="h-3.5 w-3.5" />
                                </button>
                              )}
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        ) : subTab === 'mapping' ? (
          /* MAPPING TAB — Content-Fit 2-Panel Layout (no wasted right-side space) */
          <div className="w-full h-full bg-[#f8fafc] p-2.5 overflow-auto">
            <div className="inline-flex flex-wrap items-stretch justify-start gap-3 max-w-full min-h-0 xl:h-full">
              <div className="w-fit max-w-full min-h-[340px] max-h-[calc(100vh-148px)] xl:max-h-none xl:min-h-0 xl:h-full">
                <Suspense fallback={CombinerPanelFallback}>
                  <WrapupMappingPanel
                    inline
                    columnName={wrapupColumnName}
                    totalRows={wrapupTotalRows}
                    items={wrapupItems}
                    isLoading={isLoadingWrapups}
                    progress={wrapupProgress}
                    activeMapping={combinerWrapupMap}
                    hasFiles={files.length > 0 && !isInspecting}
                    onReload={onLoadWrapups}
                    onApply={(nextMap) => onApplyWrapupMapping?.(nextMap)}
                  />
                </Suspense>
              </div>
              <div className="w-fit max-w-full min-h-[340px] max-h-[calc(100vh-148px)] xl:max-h-none xl:min-h-0 xl:h-full">
                <Suspense fallback={CombinerPanelFallback}>
                  <LeadStatusMappingPanel
                    inline
                    items={uniqueLeadStatusItems}
                    customMapping={customLeadStatusMap}
                    onApply={(nextCustomMap) => onApplyLeadStatusMapping?.(nextCustomMap)}
                  />
                </Suspense>
              </div>
            </div>
          </div>
        ) : isPreviewTab ? (
          /* ORGANIZED FILE PREVIEW + 15-COLUMN VERIFICATION MATRIX OR COMBINED PREVIEW */
          <div className="w-full h-full flex flex-col min-h-0">
            {/* Clean Preview Toolbar */}
            <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 py-2.5 border-b border-[#e2e8f0] bg-white shrink-0">
              <div className="flex flex-wrap items-center gap-3">
                {subTab === 'filePreview' && (activePreviewFile || activeRefRolePreview) ? (
                  <>
                    <button
                      type="button"
                      aria-pressed={showErrorPreview}
                      onClick={handleToggleErrorPreview}
                      title={
                        isErrorBlocked
                          ? 'Validation errors detected — click to inspect errors inside File Preview'
                          : showErrorPreview
                            ? 'Showing error preview — click to return to full file preview'
                            : 'Inspect validation errors directly inside File Preview'
                      }
                      className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-semibold whitespace-nowrap transition-colors cursor-pointer ${
                        isErrorBlocked
                          ? 'btn-error-blink'
                          : showErrorPreview
                            ? 'border-[#d97706] bg-[#d97706] hover:bg-[#b45309] text-white'
                            : 'border-[#cbd5e1] bg-white text-[#475569] hover:bg-[#f1f5f9]'
                      }`}
                    >
                      <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                      <span>Error Preview</span>
                    </button>

                    {onFixAllErrors && (() => {
                      const canFixErrors = canFixCombinerErrors;
                      return (
                        <button
                          type="button"
                          disabled={!canFixErrors}
                          onClick={onFixAllErrors}
                          className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold whitespace-nowrap transition-colors ${
                            isErrorBlocked
                              ? 'btn-error-blink cursor-pointer disabled:opacity-60'
                              : canFixErrors
                                ? 'border-[#15803d] bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer shadow-xs'
                                : 'border-[#e2e8f0] bg-white text-[#94a3b8] cursor-not-allowed shadow-none'
                          }`}
                          title={
                            hasScannedErrors && totalErrors === 0
                              ? 'No errors detected to fix'
                              : 'Automatically fix all detected errors across all affected columns and rows using target column formats'
                          }
                        >
                          {isFixingErrors ? (
                            <Loader2 className="h-3.5 w-3.5 animate-spin" />
                          ) : (
                            <Wrench className="h-3.5 w-3.5" />
                          )}
                          <span>{isFixingErrors ? 'Fixing All Errors…' : 'Fix All Errors'}</span>
                        </button>
                      );
                    })()}

                    {!showErrorPreview && !isErrorBlocked && (
                      <>
                        <select
                          aria-label="Select file to preview"
                          value={
                            activeRefRolePreview
                              ? `__ref__:${activeRefRolePreview}`
                              : activePreviewFile?.id ?? ''
                          }
                          onChange={(e) => {
                            const val = e.target.value;
                            if (val.startsWith('__ref__:')) {
                              handleOpenReferencePreview(val.slice(8) as ReferenceFileRole);
                            } else {
                              handleOpenFilePreview(val);
                            }
                          }}
                          className="max-w-[320px] rounded-lg border border-[#cbd5e1] bg-[#f8fafc] px-3 py-1.5 text-xs font-semibold text-[#0f172a] focus:border-[#15803d] focus:bg-white focus:outline-none cursor-pointer"
                        >
                          {files.length > 0 && (
                            <optgroup label="Call Details">
                              {files.map((f, i) => (
                                <option key={f.id} value={f.id}>
                                  #{i + 1} · {f.file.name} ({(f.rowCount ?? 0).toLocaleString()} rows)
                                </option>
                              ))}
                            </optgroup>
                          )}
                          {hasAnyExtraPreviewFile && (
                            <optgroup label="Required Data Folder">
                              {EXTRA_REQUIRED_FILE_SLOTS.map(({ role, title }) => {
                                const refMeta = effectiveRefs[role];
                                if (!refMeta) return null;
                                return (
                                  <option key={role} value={`__ref__:${role}`}>
                                    {title} · {refMeta.fileName} ({refMeta.totalRows.toLocaleString()} rows)
                                  </option>
                                );
                              })}
                            </optgroup>
                          )}
                        </select>

                        {activeRefRolePreview && effectiveRefs[activeRefRolePreview] ? (
                          <div className="inline-flex flex-wrap items-center gap-2 rounded-lg border border-[#bbf7d0] bg-[#f0fdf4] px-3 py-1.5 font-mono text-[11px] text-[#14532d] tabular-nums">
                            <span className="font-sans font-semibold text-[#15803d]">
                              {activeRefRolePreview === 'ordered'
                                ? 'Ordered Customer'
                                : EXTRA_REQUIRED_ROLE_LABELS[activeRefRolePreview]}
                            </span>
                            <span className="text-[#86efac]">·</span>
                            <span>
                              {effectiveRefs[activeRefRolePreview]!.totalRows.toLocaleString()} rows
                            </span>
                            <span className="text-[#86efac]">·</span>
                            <span>
                              {effectiveRefs[activeRefRolePreview]!.uniqueMsisdns.toLocaleString()} MSISDNs
                            </span>
                          </div>
                        ) : (
                          <>
                            {(activePreviewFile?.minDate ||
                              activePreviewFile?.maxDate ||
                              activePreviewData.minDate ||
                              activePreviewData.maxDate) && (
                              <div className="inline-flex items-center gap-2 rounded-md border border-[#e2e8f0] bg-[#f8fafc] px-2.5 py-1 font-mono text-[11px] text-[#334155] tabular-nums">
                                <Calendar className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                                <span>
                                  Min Date:{' '}
                                  <strong className="text-[#0f172a]">
                                    {formatDateOnlyLabel(
                                      activePreviewFile?.minDate ?? activePreviewData.minDate
                                    ) ?? '—'}
                                  </strong>
                                </span>
                                <span className="text-[#cbd5e1]">·</span>
                                <span>
                                  Max Date:{' '}
                                  <strong className="text-[#0f172a]">
                                    {formatDateOnlyLabel(
                                      activePreviewFile?.maxDate ?? activePreviewData.maxDate
                                    ) ?? '—'}
                                  </strong>
                                </span>
                              </div>
                            )}
                            {activePreviewFile?.error ? (
                              <span
                                title={activePreviewFile.error}
                                className="inline-flex items-center gap-1 rounded-md border border-[#fecaca] bg-[#fef2f2] px-2.5 py-1 text-xs font-semibold text-[#b91c1c]"
                              >
                                <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                                <span className="max-w-[260px] truncate">{activePreviewFile.error}</span>
                              </span>
                            ) : activePreviewFile?.formatReport ? (
                              activePreviewFile.formatReport.isMatch ? (
                                <span className="inline-flex items-center gap-1 rounded-md border border-[#bbf7d0] bg-[#ecfdf5] px-2.5 py-1 text-xs font-semibold text-[#15803d]">
                                  <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                                  <span>OK</span>
                                </span>
                              ) : (
                                <span
                                  title={summarizeFormatMismatch(activePreviewFile)}
                                  className="inline-flex items-center gap-1 rounded-md border border-[#fecaca] bg-[#fef2f2] px-2.5 py-1 text-xs font-semibold text-[#b91c1c]"
                                >
                                  <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                                  <span>{summarizeFormatMismatch(activePreviewFile)}</span>
                                </span>
                              )
                            ) : null}
                          </>
                        )}
                      </>
                    )}
                  </>
                ) : (
                  <div className="flex flex-wrap items-center gap-2.5">
                    <span className="inline-flex items-center gap-1.5 text-xs font-bold text-[#0f172a]">
                      <Layers className="h-4 w-4 text-[#15803d]" />
                      Combined Dataset
                    </span>
                    <span className="text-[#cbd5e1]">·</span>
                    <span className="font-mono text-xs tabular-nums text-[#475569]">
                      {files.length} {files.length === 1 ? 'file' : 'files'} ·{' '}
                      {previewData.totalRows.toLocaleString()} unique rows
                    </span>
                    <span className="inline-flex items-center gap-1 rounded border border-[#bbf7d0] bg-[#ecfdf5] px-2 py-0.5 text-[11px] font-semibold text-[#15803d]">
                      Sorted: Date &amp; Time ↑
                    </span>
                    {(previewData.duplicatesRemoved ?? 0) > 0 && (
                      <span className="inline-flex items-center gap-1 rounded border border-[#bae6fd] bg-[#f0f9ff] px-2 py-0.5 font-mono text-[11px] font-semibold text-[#0369a1] tabular-nums">
                        {previewData.duplicatesRemoved!.toLocaleString()} duplicates removed
                      </span>
                    )}
                    {(previewData.minDate ||
                      previewData.maxDate ||
                      overallDateRange.minDate ||
                      overallDateRange.maxDate) && (
                      <div className="inline-flex items-center gap-2 rounded-md border border-[#e2e8f0] bg-[#f8fafc] px-2.5 py-1 font-mono text-[11px] text-[#334155] tabular-nums">
                        <Calendar className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                        <span>
                          Min Date:{' '}
                          <strong className="text-[#0f172a]">
                            {formatDateOnlyLabel(
                              previewData.minDate ?? overallDateRange.minDate
                            ) ?? '—'}
                          </strong>
                        </span>
                        <span className="text-[#cbd5e1]">·</span>
                        <span>
                          Max Date:{' '}
                          <strong className="text-[#0f172a]">
                            {formatDateOnlyLabel(
                              previewData.maxDate ?? overallDateRange.maxDate
                            ) ?? '—'}
                          </strong>
                        </span>
                      </div>
                    )}
                    {formatSummary.inspectedCount > 0 && (
                      <span
                        className={`inline-flex items-center gap-1 text-xs font-semibold ${
                          formatSummary.allMatch ? 'text-[#15803d]' : 'text-[#d97706]'
                        }`}
                      >
                        {formatSummary.allMatch
                          ? 'Schema Verified'
                          : `${formatSummary.mismatchedCount} mismatch`}
                      </span>
                    )}
                    {combinerColumns.length > 0 && onUpdateCombinerColumn && (
                      <button
                        type="button"
                        onClick={() => setShowCombinerSchemaPanel((v) => !v)}
                        className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1 text-xs font-semibold cursor-pointer transition-colors ${
                          showCombinerSchemaPanel
                            ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d] hover:bg-[#dcfce7]'
                            : 'border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f8fafc]'
                        }`}
                        title="Customize column formatting rules before downloading"
                      >
                        <SlidersHorizontal className="h-3.5 w-3.5 shrink-0" />
                        <span>Format Columns ({combinerColumns.length})</span>
                      </button>
                    )}
                  </div>
                )}

                {/* Search Box */}
                {!(subTab === 'filePreview' && (showErrorPreview || isErrorBlocked)) && (
                <div className="relative">
                  <Search className="h-3.5 w-3.5 text-[#94a3b8] absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={previewSearch}
                    onChange={(e) => {
                      setPreviewSearch(e.target.value);
                      setPreviewPage(1);
                    }}
                    placeholder="Search preview rows…"
                    className="w-44 sm:w-56 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white pl-8 pr-7 py-1.5 text-xs text-[#0f172a] placeholder-[#94a3b8] focus:border-[#15803d] focus:outline-none"
                  />
                  {previewSearch && (
                    <button
                      type="button"
                      onClick={() => {
                        setPreviewSearch('');
                        setPreviewPage(1);
                      }}
                      aria-label="Clear search"
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-[#94a3b8] hover:text-[#0f172a] cursor-pointer"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>
                )}

                {/* Combined Preview Filter Toggle & Clear Filter Buttons */}
                {subTab === 'combinedPreview' && (
                  <div className="inline-flex items-center gap-1.5">
                    <button
                      type="button"
                      onClick={() => {
                        setShowColumnFilters((v) => !v);
                        setOpenFilterColIdx(null);
                      }}
                      className={`inline-flex items-center gap-1.5 rounded-lg border px-2.5 py-1.5 text-xs font-semibold cursor-pointer transition-colors whitespace-nowrap ${
                        showColumnFilters || activeColumnFilterCount > 0
                          ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d] hover:bg-[#dcfce7]'
                          : 'border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f8fafc]'
                      }`}
                      title="Toggle per-column filter row"
                    >
                      <Filter className="h-3.5 w-3.5 shrink-0" />
                      <span>
                        Filter{activeColumnFilterCount > 0 ? ` (${activeColumnFilterCount})` : ''}
                      </span>
                    </button>
                    <button
                      type="button"
                      disabled={activeColumnFilterCount === 0 && !previewSearch}
                      onClick={() => {
                        setColumnFilters({});
                        setDebouncedColumnFilters({});
                        setPreviewSearch('');
                        setDebouncedSearch('');
                        setOpenFilterColIdx(null);
                        setPreviewPage(1);
                      }}
                      className="inline-flex items-center gap-1 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-2.5 py-1.5 text-xs font-semibold text-[#475569] disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
                      title="Clear all column filters and search"
                    >
                      <X className="h-3.5 w-3.5 shrink-0" />
                      <span>Clear Filter</span>
                    </button>
                  </div>
                )}
              </div>

              {/* Pagination Controls (hidden while Error Preview or blocking error state is active) */}
              {!(subTab === 'filePreview' && (showErrorPreview || isErrorBlocked)) && (
              <div className="flex flex-wrap items-center gap-2.5 text-xs">
                {isLoadingPreview && (
                  <span className="inline-flex items-center gap-1 text-[#15803d] font-medium">
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    Loading…
                  </span>
                )}

                <span className="font-mono tabular-nums text-[#64748b] whitespace-nowrap">
                  {activePreviewData.totalFiltered === 0
                    ? activePreviewData.totalRows > 0
                      ? `0 of ${activePreviewData.totalRows.toLocaleString()} rows`
                      : '0 rows'
                    : `Showing ${((previewPage - 1) * previewPageSize + 1).toLocaleString()}–${Math.min(
                        previewPage * previewPageSize,
                        activePreviewData.totalFiltered
                      ).toLocaleString()} of ${activePreviewData.totalFiltered.toLocaleString()}${
                        activePreviewData.totalFiltered !== activePreviewData.totalRows
                          ? ` (filtered from ${activePreviewData.totalRows.toLocaleString()})`
                          : ''
                      }`}
                </span>

                <select
                  aria-label="Rows per page"
                  value={previewPageSize}
                  onChange={(e) => {
                    setPreviewPageSize(Number(e.target.value));
                    setPreviewPage(1);
                  }}
                  className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 font-mono text-xs text-[#0f172a] cursor-pointer"
                >
                  <option value={5}>5 / page</option>
                  <option value={50}>50 / page</option>
                  <option value={100}>100 / page</option>
                  <option value={200}>200 / page</option>
                </select>

                <div className="inline-flex items-center gap-1">
                  <button
                    type="button"
                    disabled={previewPage <= 1 || isLoadingPreview}
                    onClick={() => setPreviewPage(1)}
                    aria-label="First page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronsLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={previewPage <= 1 || isLoadingPreview}
                    onClick={() => setPreviewPage((p) => Math.max(1, p - 1))}
                    aria-label="Previous page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronLeft className="h-3.5 w-3.5" />
                  </button>
                  <form
                    onSubmit={(e) => {
                      e.preventDefault();
                      commitPageJump();
                    }}
                    className="inline-flex items-center gap-1 font-mono px-1"
                  >
                    <input
                      type="text"
                      aria-label="Page number"
                      value={pageJumpInput}
                      onChange={(e) => setPageJumpInput(e.target.value)}
                      onBlur={commitPageJump}
                      className="w-16 rounded-md border border-[#cbd5e1] bg-white px-1.5 py-0.5 text-center text-xs tabular-nums text-[#0f172a] focus:border-[#15803d] focus:outline-none"
                    />
                    <span className="text-[#64748b] tabular-nums">
                      / {totalPreviewPages.toLocaleString()}
                    </span>
                  </form>
                  <button
                    type="button"
                    disabled={previewPage >= totalPreviewPages || isLoadingPreview}
                    onClick={() => setPreviewPage((p) => Math.min(totalPreviewPages, p + 1))}
                    aria-label="Next page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronRight className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={previewPage >= totalPreviewPages || isLoadingPreview}
                    onClick={() => setPreviewPage(totalPreviewPages)}
                    aria-label="Last page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronsRight className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>
              )}
            </div>

            {subTab === 'filePreview' && showErrorPreview ? (
              <div className="flex-1 w-full flex flex-col min-h-0 overflow-hidden">
                <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0">
                  <div className="flex flex-wrap items-center gap-2">
                    <button
                      type="button"
                      disabled={files.length === 0 || isScanningErrors || isFixingErrors || isInspecting}
                      onClick={() => onScanErrors()}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white disabled:opacity-50 cursor-pointer whitespace-nowrap"
                    >
                      <RefreshCw className={`h-3.5 w-3.5 ${isScanningErrors ? 'animate-spin' : ''}`} />
                      {isScanningErrors ? 'Scanning…' : 'Scan Errors'}
                    </button>

                    <div className="flex items-center gap-1 rounded-lg border border-[#e2e8f0] bg-white p-0.5 text-xs">
                      {(['all', 'date', 'hour', 'type'] as const).map((fKey) => (
                        <button
                          key={fKey}
                          type="button"
                          onClick={() => setIssueFilter(fKey)}
                          className={`px-2.5 py-1 rounded-md font-semibold cursor-pointer transition-colors ${
                            issueFilter === fKey
                              ? 'bg-[#fef3c7] text-[#92400e]'
                              : 'text-[#64748b] hover:text-[#0f172a]'
                          }`}
                        >
                          {fKey === 'all'
                            ? 'All'
                            : fKey === 'date'
                              ? 'Date Mismatch'
                              : fKey === 'hour'
                                ? 'Hour Mismatch'
                                : 'Format'}
                        </button>
                      ))}
                    </div>
                  </div>

                  <div className="flex items-center gap-3 text-xs">
                    {overrideCount > 0 && (
                      <>
                        <span className="font-mono tabular-nums text-[#15803d] font-semibold">
                          {overrideCount.toLocaleString()} row{overrideCount === 1 ? '' : 's'} fixed
                        </span>
                        <button
                          type="button"
                          onClick={onClearOverrides}
                          className="text-[#64748b] hover:text-[#dc2626] underline cursor-pointer"
                        >
                          Reset edits
                        </button>
                      </>
                    )}
                    {hasScannedErrors && (
                      <span className="font-mono tabular-nums text-[#64748b]">
                        {totalRowsScanned.toLocaleString()} scanned
                      </span>
                    )}
                    {hasScannedErrors && errorScanDurationMs !== null && !isScanningErrors && !isFixingErrors && (
                      <span className="inline-flex items-center gap-1 font-mono tabular-nums text-[#475569]">
                        <Clock className="h-3 w-3 text-[#64748b]" />
                        {formatDuration(errorScanDurationMs)}
                      </span>
                    )}
                  </div>
                </div>

                {(isScanningErrors || isFixingErrors) && errorScanProgress && (
                  <div className="w-full px-6 py-3 border-b border-[#e2e8f0] bg-white shrink-0">
                    <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
                      <div className="flex items-center gap-2 font-semibold text-[#0f172a]">
                        <Loader2 className={`h-3.5 w-3.5 ${isFixingErrors ? 'text-[#15803d]' : 'text-[#d97706]'} animate-spin shrink-0`} />
                        <span>{errorScanProgress.phase}</span>
                      </div>
                      <div className="flex items-center gap-3 font-mono tabular-nums">
                        {errorScanProgress.totalFiles !== undefined && (
                          <span className="text-[#64748b]">
                            Files: {errorScanProgress.filesDone ?? 0}/
                            {errorScanProgress.totalFiles}
                          </span>
                        )}
                        <span className="text-[#475569]">
                          {errorScanProgress.rowsScanned.toLocaleString()} rows ·{' '}
                          {errorScanProgress.errorsFound.toLocaleString()} {isFixingErrors ? 'fixed' : 'errors'}
                        </span>
                        <ElapsedTimer
                          showIcon
                          startedAt={errorScanProgress.startedAt}
                          className="font-mono tabular-nums text-[#334155]"
                        />
                        <span className={`font-bold ${isFixingErrors ? 'text-[#15803d]' : 'text-[#b45309]'}`}>
                          {formatProgressPct(errorScanProgress.percent)}
                        </span>
                      </div>
                    </div>
                    <div className="h-2 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
                      <div
                        className={`h-full transition-all duration-150 ${isFixingErrors ? 'bg-[#15803d]' : 'bg-[#d97706]'}`}
                        style={{ width: `${Math.max(3, errorScanProgress.percent)}%` }}
                      />
                    </div>
                  </div>
                )}

                {lastFixSummary && !isScanningErrors && !isFixingErrors && (
                  <div className="px-6 py-2 border-b border-[#bbf7d0] bg-[#f0fdf4] shrink-0 flex flex-wrap items-center justify-between gap-2 text-xs text-[#14532d]">
                    <div className="flex flex-wrap items-center gap-2">
                      <CheckCircle2 className="h-4 w-4 text-[#15803d] shrink-0" />
                      <span className="font-semibold">
                        Fixed {lastFixSummary.fixedCellsCount.toLocaleString()} cell
                        {lastFixSummary.fixedCellsCount === 1 ? '' : 's'} across{' '}
                        {lastFixSummary.fixedRowsCount.toLocaleString()} row
                        {lastFixSummary.fixedRowsCount === 1 ? '' : 's'}.
                      </span>
                      {lastFixSummary.columnFixCounts.length > 0 && (
                        <div className="flex flex-wrap items-center gap-1.5">
                          {lastFixSummary.columnFixCounts.map((col) => (
                            <span
                              key={col.colIndex}
                              className="rounded border border-[#bbf7d0] bg-white px-2 py-0.5 font-mono text-[11px] text-[#15803d]"
                            >
                              {col.colName} ({col.targetFormatLabel}): {col.fixedCount.toLocaleString()}
                            </span>
                          ))}
                        </div>
                      )}
                    </div>
                    <span className="font-mono text-[11px] font-semibold tabular-nums">
                      {lastFixSummary.remainingErrors === 0
                        ? '0 remaining errors'
                        : `${lastFixSummary.remainingErrors.toLocaleString()} remaining`}
                    </span>
                  </div>
                )}

                {erroredUploadFiles.length > 0 && (
                  <div className="px-6 py-2 border-b border-[#fecaca] bg-[#fef2f2] text-xs text-[#991b1b] shrink-0 flex flex-wrap items-center gap-2">
                    <AlertTriangle className="h-3.5 w-3.5 text-[#dc2626] shrink-0" />
                    <span className="font-semibold">File read errors:</span>
                    {erroredUploadFiles.map((f) => (
                      <span
                        key={f.id}
                        className="rounded border border-[#fecaca] bg-white px-2 py-0.5 font-mono text-[11px] text-[#991b1b]"
                        title={f.error}
                      >
                        {f.file.name} ({f.error || 'Read failed'})
                      </span>
                    ))}
                  </div>
                )}

                {hasScannedErrors && errorColumnSummaries.length > 0 && (
                  <div className="px-6 py-2 border-b border-[#e2e8f0] bg-white shrink-0 flex flex-wrap items-center gap-1.5 text-xs">
                    <span className="text-[11px] font-semibold uppercase tracking-wide text-[#64748b] mr-1">
                      Affected Columns:
                    </span>
                    {errorColumnSummaries.map((col) => (
                      <span
                        key={col.colIndex}
                        className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-md border border-[#fecaca] bg-[#fef2f2] text-[11px] font-mono text-[#991b1b]"
                        title={`Target format: ${col.targetFormatLabel}`}
                      >
                        <span className="font-semibold">{col.colName}</span>
                        <span className="text-[#64748b] text-[10px]">[{col.targetFormatLabel}]</span>
                        <span className="tabular-nums font-bold">({col.errorCount.toLocaleString()})</span>
                      </span>
                    ))}
                  </div>
                )}

                {hasScannedErrors && filesWithErrorsList.length > 0 && (
                  <div className="px-6 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0 flex flex-wrap items-center gap-1.5 text-xs">
                    <span className="text-[11px] font-semibold uppercase tracking-wide text-[#64748b] mr-1">
                      Files with Errors:
                    </span>
                    <button
                      type="button"
                      onClick={() => setSelectedErrorFileId('all')}
                      className={`px-2.5 py-0.5 rounded-md border text-[11px] font-semibold cursor-pointer whitespace-nowrap transition-colors ${
                        selectedErrorFileId === 'all'
                          ? 'bg-[#0f172a] border-[#0f172a] text-white'
                          : 'border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f1f5f9]'
                      }`}
                    >
                      All Files ({totalErrors.toLocaleString()})
                    </button>
                    {filesWithErrorsList.map((summary) => {
                      const active = selectedErrorFileId === summary.fileId;
                      return (
                        <button
                          key={summary.fileId}
                          type="button"
                          onClick={() =>
                            setSelectedErrorFileId(active ? 'all' : summary.fileId)
                          }
                          className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded-md border text-[11px] font-mono cursor-pointer whitespace-nowrap transition-colors ${
                            active
                              ? 'bg-[#d97706] border-[#d97706] text-white font-semibold'
                              : 'border-[#fcd34d] bg-[#fffbeb] text-[#92400e] hover:bg-[#fef3c7]'
                          }`}
                        >
                          <span>
                            #{summary.fileOrder} {summary.fileName}
                          </span>
                          <span className="tabular-nums font-bold">
                            ({summary.errorCount.toLocaleString()})
                          </span>
                        </button>
                      );
                    })}
                  </div>
                )}

                {errorsCapped && (
                  <div className="px-6 py-2 border-b border-[#fcd34d] bg-[#fffbeb] text-xs text-[#92400e] shrink-0">
                    Showing first {errorRows.length.toLocaleString()} of {totalErrors.toLocaleString()} error rows for fast editing.
                  </div>
                )}

                <div className="flex-1 w-full overflow-auto bg-white">
                  {files.length === 0 ? (
                    <div className="h-full flex items-center justify-center p-12 text-sm text-[#64748b]">
                      Import files in Files &amp; Folders first to validate dates and formats.
                    </div>
                  ) : !hasScannedErrors && !isScanningErrors && !isFixingErrors ? (
                    <div className="h-full flex flex-col items-center justify-center p-12 gap-3 text-center">
                      <p className="text-sm text-[#475569]">
                        Click Scan Errors to validate date, hour, and format consistency across all queued files.
                      </p>
                      <button
                        type="button"
                        onClick={() => onScanErrors()}
                        className="px-4 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer"
                      >
                        Scan Errors
                      </button>
                    </div>
                  ) : filteredErrors.length === 0 && !isScanningErrors && !isFixingErrors ? (
                    <div className="h-full flex flex-col items-center justify-center p-12 gap-2 text-[#15803d] text-center">
                      {selectedErrorFileId !== 'all' &&
                      errorsCapped &&
                      (errorFileSummaryMap.get(selectedErrorFileId)?.errorCount ?? 0) > 0 ? (
                        <>
                          <AlertTriangle className="h-8 w-8 text-[#d97706]" />
                          <p className="text-sm font-semibold text-[#92400e]">
                            {errorFileSummaryMap
                              .get(selectedErrorFileId)!
                              .errorCount.toLocaleString()}{' '}
                            errors in {errorFileSummaryMap.get(selectedErrorFileId)!.fileName}
                          </p>
                          <p className="text-xs text-[#64748b] max-w-md">
                            These error rows occur after the first {errorRows.length.toLocaleString()} capped rows.
                          </p>
                        </>
                      ) : (
                        <>
                          <CheckCircle2 className="h-8 w-8" />
                          <p className="text-sm font-semibold">No validation errors found</p>
                        </>
                      )}
                    </div>
                  ) : (
                    <table className="w-max min-w-full border-collapse text-left text-xs">
                      <thead className="sticky top-0 z-20 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                        <tr>
                          <th className="sticky left-0 z-30 w-56 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-semibold">
                            Source File / Row
                          </th>
                          <th className="w-36 border-r border-[#e2e8f0] px-3 py-2.5 font-semibold">
                            Issue
                          </th>
                          {errorHeaders.map((h, colIdx) => (
                            <th
                              key={`${h}-${colIdx}`}
                              className="min-w-[140px] border-r border-[#e2e8f0] px-3 py-2.5 font-semibold whitespace-nowrap"
                            >
                              {h}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-[#f1f5f9]">
                        {filteredErrors.map((row) => {
                          const rowOv = overrides[row.key];
                          const currentOrder = fileOrderMap.get(row.fileId) ?? row.fileOrder;

                          return (
                            <tr
                              key={row.key}
                              className="hover:bg-[#f8fafc]"
                            >
                              <td className="sticky left-0 z-10 border-r border-[#e2e8f0] bg-white px-3 py-1.5">
                                <div className="flex items-center gap-1.5 min-w-0 max-w-[210px]">
                                  <span className="font-mono text-[11px] font-semibold text-[#64748b] tabular-nums shrink-0">
                                    #{currentOrder}
                                  </span>
                                  <span className="truncate font-medium text-[#0f172a]" title={row.fileName}>
                                    {row.fileName}
                                  </span>
                                </div>
                                <div className="font-mono text-[10px] tabular-nums text-[#64748b] mt-0.5">
                                  Row {(row.rowIndex + 1).toLocaleString()}
                                </div>
                              </td>
                              <td className="border-r border-[#e2e8f0] px-3 py-1.5">
                                <span
                                  title={row.reasons.join(' | ')}
                                  className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#b45309] whitespace-nowrap"
                                >
                                  <AlertTriangle className="h-3 w-3 shrink-0 text-[#d97706]" />
                                  {row.mismatchType === 'both'
                                    ? 'Date + Hour'
                                    : row.mismatchType === 'date'
                                      ? 'Date mismatch'
                                      : row.mismatchType === 'hour'
                                        ? 'Hour mismatch'
                                        : 'Format error'}
                                </span>
                              </td>
                              {errorHeaders.map((_, colIdx) => {
                                const val = getEffectiveValue(row, colIdx);
                                const isErrCol = row.errorCols.includes(colIdx);
                                const isEdited = rowOv && rowOv[colIdx] !== undefined;

                                return (
                                  <td
                                    key={colIdx}
                                    className={`border-r border-[#f1f5f9] p-0 ${
                                      isEdited
                                        ? 'bg-[#dcfce7]'
                                        : isErrCol
                                          ? 'bg-[#fef3c7]'
                                          : ''
                                    }`}
                                  >
                                    <input
                                      type="text"
                                      value={val}
                                      onChange={(e) =>
                                        onUpdateCellOverride(row.key, colIdx, e.target.value)
                                      }
                                      className={`w-full bg-transparent px-2.5 py-1.5 font-mono text-[12px] focus:bg-white focus:outline-none focus:ring-2 focus:ring-inset ${
                                        isEdited
                                          ? 'text-[#14532d] font-medium focus:ring-[#15803d]'
                                          : isErrCol
                                            ? 'text-[#92400e] font-semibold focus:ring-[#d97706]'
                                            : 'text-[#0f172a] focus:ring-[#15803d]'
                                      }`}
                                    />
                                  </td>
                                );
                              })}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  )}
                </div>
              </div>
            ) : (
            <>
            {subTab === 'combinedPreview' && isLoadingPreview && combinePreviewProgress && (
              <div className="w-full px-6 py-2.5 border-b border-[#bbf7d0] bg-[#f0fdf4] shrink-0">
                <div className="flex items-center justify-between gap-2 text-xs mb-1">
                  <span className="inline-flex items-center gap-1.5 font-semibold text-[#14532d]">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d]" />
                    {combinePreviewProgress.phase}
                  </span>
                  <span className="font-mono font-bold tabular-nums text-[#15803d]">
                    {formatProgressPct(combinePreviewProgress.percent)}
                  </span>
                </div>
                <div className="h-1.5 w-full rounded-full bg-[#dcfce7] overflow-hidden">
                  <div
                    className="h-full rounded-full bg-[#15803d] transition-all duration-150"
                    style={{ width: `${Math.max(3, combinePreviewProgress.percent)}%` }}
                  />
                </div>
              </div>
            )}

            {/* Streaming Paginated Preview Data Grid (+ Live Post-Combine Column Formatter) */}
            <div className="flex-1 w-full flex flex-col md:flex-row min-h-0 overflow-hidden bg-white">
              {subTab === 'combinedPreview' &&
                showCombinerSchemaPanel &&
                combinerColumns.length > 0 &&
                onUpdateCombinerColumn &&
                onAutoDetectCombinerColumns &&
                onSetAllCombinerColumnsText &&
                onSelectCombinerColumn && (
                  <div className="w-full md:w-[540px] xl:w-[580px] shrink-0 h-[300px] md:h-full border-b md:border-b-0 md:border-r border-[#e2e8f0] flex flex-col min-h-0 overflow-hidden">
                    <Suspense fallback={CombinerPanelFallback}>
                      <SchemaPanel
                        columns={combinerColumns}
                        selectedColumnId={combinerSelectedColId}
                        wrapupMappedCount={wrapupMappedCount}
                        onOpenWrapupMapping={onOpenWrapupMapping}
                        onSelectColumn={(colId) => onSelectCombinerColumn(colId)}
                        onUpdateColumn={onUpdateCombinerColumn}
                        onAutoDetectAll={onAutoDetectCombinerColumns}
                        onSetAllToText={onSetAllCombinerColumnsText}
                        title="Combined Column Formatting"
                        globalErrorHandling={globalErrorHandling}
                        onChangeGlobalErrorHandling={onChangeGlobalErrorHandling}
                        showColumnErrorHandling
                        fullWidth
                        rawSamples={previewData.rawSamples}
                        formattedSamples={combinerFormattedSamples}
                        onClose={() => setShowCombinerSchemaPanel(false)}
                      />
                    </Suspense>
                  </div>
                )}

              <div className="flex-1 min-w-0 min-h-0 h-full overflow-auto bg-white">
                {activePreviewData.rows.length === 0 && !(isLoadingPreview && !(subTab === 'filePreview' && activePreviewData.headers.length > 0)) ? (
                  <div className="h-full flex items-center justify-center p-12 text-sm text-[#64748b]">
                    {debouncedSearch
                      ? 'No matching rows found.'
                      : isInspecting
                        ? 'Indexing files…'
                        : 'No rows to display.'}
                  </div>
                ) : (
                  <table className="w-max min-w-full border-collapse text-left text-xs">
                    <thead className="sticky top-0 z-20 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                      <tr>
                        <th className="sticky left-0 z-30 w-14 min-w-[56px] max-w-[56px] bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-numeric font-semibold text-right">
                          #
                        </th>
                        {subTab === 'combinedPreview' && (
                          <th className="sticky left-14 z-30 w-44 min-w-[176px] max-w-[176px] bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-semibold whitespace-nowrap">
                            Source File
                          </th>
                        )}
                        {activePreviewData.headers.map((h, colIdx) => {
                          const matchedCol =
                            subTab === 'combinedPreview' ? combinerColumns[colIdx] : undefined;
                          const isSelectedCol =
                            matchedCol && combinerSelectedColId === matchedCol.id;
                          const sampleFmt =
                            subTab === 'combinedPreview'
                              ? combinerFormattedSamples?.[colIdx] ?? ''
                              : '';
                          const mismatchReason = matchedCol
                            ? getExpectedFormatMismatch(matchedCol, sampleFmt)
                            : null;
                          const rawColFilter = columnFilters[colIdx];
                          const selectedValuesArr = Array.isArray(rawColFilter)
                            ? rawColFilter
                            : [];
                          const textFilterVal =
                            typeof rawColFilter === 'string' ? rawColFilter : '';
                          const hasColFilter = Array.isArray(rawColFilter)
                            ? rawColFilter.length > 0
                            : textFilterVal.trim() !== '';
                          const isPopoverOpen = openFilterColIdx === colIdx;
                          const workerEntry = colUniqueValues?.[colIdx];
                          const isLoadingUnique = Boolean(workerEntry?.isLoading);
                          const fallbackPageCounts = new Map<string, number>();
                          if (
                            isPopoverOpen &&
                            subTab === 'combinedPreview' &&
                            !isLoadingUnique &&
                            workerEntry &&
                            workerEntry.values.length === 0
                          ) {
                            for (const r of activePreviewData.rows) {
                              const rawCell = (r.cells[colIdx]?.display ?? '').trim();
                              const k = rawCell === '' ? '(Blank)' : rawCell;
                              fallbackPageCounts.set(k, (fallbackPageCounts.get(k) ?? 0) + 1);
                            }
                          }
                          const sourceUniqueList: Array<{ value: string; count: number }> =
                            workerEntry && workerEntry.values.length > 0
                              ? workerEntry.values
                              : isLoadingUnique
                                ? []
                                : Array.from(fallbackPageCounts.entries())
                                    .map(([value, count]) => ({ value, count }))
                                    .sort((a, b) =>
                                      a.value.localeCompare(b.value, undefined, {
                                        numeric: true,
                                        sensitivity: 'base',
                                      })
                                    );
                          const popQuery = filterPopoverSearch.trim().toLowerCase();
                          const filteredUniqueList = popQuery
                            ? sourceUniqueList.filter((item) =>
                                item.value.toLowerCase().includes(popQuery)
                              )
                            : sourceUniqueList;
                          const selectedLowerSet = new Set(
                            selectedValuesArr.map((s) => s.trim().toLowerCase())
                          );
                          const visibleSelectedCount = filteredUniqueList.filter((item) =>
                            selectedLowerSet.has(item.value.trim().toLowerCase())
                          ).length;

                          return (
                            <th
                              key={`${h}-${colIdx}`}
                              onClick={() => {
                                if (subTab === 'combinedPreview' && matchedCol) {
                                  setShowCombinerSchemaPanel(true);
                                  onSelectCombinerColumn?.(matchedCol.id);
                                }
                              }}
                              title={
                                mismatchReason
                                  ? `${h} — ${mismatchReason}`
                                  : subTab === 'combinedPreview' && matchedCol
                                    ? `Click to format column "${h}" (${matchedCol.type})`
                                    : h
                              }
                              className={`relative border-r border-[#e2e8f0] px-2.5 py-2 font-semibold whitespace-nowrap ${
                                subTab === 'combinedPreview' && matchedCol
                                  ? 'cursor-pointer transition-colors'
                                  : ''
                              } ${
                                mismatchReason
                                  ? 'bg-[#b91c1c] text-white'
                                  : isSelectedCol || hasColFilter
                                    ? 'bg-[#ecfdf5] text-[#15803d]'
                                    : subTab === 'combinedPreview' && matchedCol
                                      ? 'hover:bg-[#ecfdf5]'
                                      : ''
                              }`}
                            >
                              <div className="flex items-center justify-between gap-1.5">
                                <span>{h}</span>
                                {subTab === 'combinedPreview' && (
                                  <button
                                    type="button"
                                    aria-label={`Filter column ${h}`}
                                    title={
                                      hasColFilter
                                        ? Array.isArray(rawColFilter)
                                          ? `Filtered (${rawColFilter.length} selected)`
                                          : `Filtered: "${textFilterVal}"`
                                        : `Filter ${h}`
                                    }
                                    onClick={(e) => {
                                      e.stopPropagation();
                                      if (isPopoverOpen) {
                                        setOpenFilterColIdx(null);
                                      } else {
                                        setOpenFilterColIdx(colIdx);
                                        setFilterPopoverSearch('');
                                        onRequestColUniqueValues?.(colIdx);
                                      }
                                    }}
                                    className={`inline-flex items-center gap-0.5 rounded px-1 py-0.5 transition-colors cursor-pointer shrink-0 ${
                                      mismatchReason
                                        ? 'text-white/90 hover:bg-white/20'
                                        : hasColFilter || isPopoverOpen
                                          ? 'bg-[#15803d] text-white'
                                          : 'text-[#64748b] hover:bg-[#e2e8f0] hover:text-[#0f172a]'
                                    }`}
                                  >
                                    <Filter className="h-3 w-3" />
                                    {selectedValuesArr.length > 0 && (
                                      <span className="text-[9.5px] font-bold leading-none">
                                        {selectedValuesArr.length}
                                      </span>
                                    )}
                                  </button>
                                )}
                              </div>

                              {subTab === 'combinedPreview' && isPopoverOpen && (
                                <div
                                  onClick={(e) => e.stopPropagation()}
                                  className="absolute left-0 top-full mt-1 z-50 w-64 rounded-lg border border-[#cbd5e1] bg-white p-2 shadow-xl text-left font-normal text-[#0f172a]"
                                >
                                  <div className="flex items-center justify-between gap-1 mb-1.5">
                                    <span className="text-[11px] font-semibold truncate" title={h}>
                                      {h}
                                      {workerEntry && !isLoadingUnique && (
                                        <span className="ml-1 font-normal text-[#64748b]">
                                          ({workerEntry.totalUnique.toLocaleString()}
                                          {workerEntry.truncated ? '+' : ''})
                                        </span>
                                      )}
                                    </span>
                                    <button
                                      type="button"
                                      onClick={() => setOpenFilterColIdx(null)}
                                      aria-label="Close filter"
                                      className="rounded p-0.5 text-[#64748b] hover:bg-[#f1f5f9] cursor-pointer"
                                    >
                                      <X className="h-3 w-3" />
                                    </button>
                                  </div>
                                  <input
                                    type="text"
                                    autoFocus
                                    value={filterPopoverSearch}
                                    onChange={(e) => setFilterPopoverSearch(e.target.value)}
                                    placeholder={`Search ${h} values…`}
                                    className="w-full rounded border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white px-2 py-1 text-[11px] focus:border-[#15803d] focus:outline-none mb-1.5"
                                  />
                                  <div className="flex items-center justify-between gap-1 mb-1 text-[10.5px]">
                                    <button
                                      type="button"
                                      disabled={filteredUniqueList.length === 0}
                                      onClick={() => {
                                        const visibleVals = filteredUniqueList.map((it) => it.value);
                                        const allSel =
                                          visibleVals.length > 0 &&
                                          visibleSelectedCount === visibleVals.length;
                                        setColumnFilters((prev) => {
                                          const next = { ...prev };
                                          if (allSel) {
                                            const visSet = new Set(
                                              visibleVals.map((s) => s.toLowerCase())
                                            );
                                            const remain = selectedValuesArr.filter(
                                              (s) => !visSet.has(s.toLowerCase())
                                            );
                                            if (remain.length > 0) next[colIdx] = remain;
                                            else delete next[colIdx];
                                          } else {
                                            const merged = new Map<string, string>();
                                            for (const s of selectedValuesArr) {
                                              merged.set(s.toLowerCase(), s);
                                            }
                                            for (const s of visibleVals) {
                                              merged.set(s.toLowerCase(), s);
                                            }
                                            next[colIdx] = Array.from(merged.values());
                                          }
                                          return next;
                                        });
                                        setPreviewPage(1);
                                      }}
                                      className="font-semibold text-[#15803d] hover:underline disabled:opacity-40 cursor-pointer"
                                    >
                                      {filteredUniqueList.length > 0 &&
                                      visibleSelectedCount === filteredUniqueList.length
                                        ? 'Unselect visible'
                                        : `Select all (${filteredUniqueList.length})`}
                                    </button>
                                    {isLoadingUnique && (
                                      <span className="inline-flex items-center gap-1 text-[#64748b]">
                                        <Loader2 className="h-2.5 w-2.5 animate-spin text-[#15803d]" />
                                        Loading all…
                                      </span>
                                    )}
                                  </div>
                                  <div className="max-h-48 overflow-y-auto border border-[#e2e8f0] rounded divide-y divide-[#f1f5f9] mb-1.5">
                                    {filteredUniqueList.length === 0 ? (
                                      <div className="px-2 py-3 text-center text-[11px] text-[#94a3b8]">
                                        {isLoadingUnique
                                          ? 'Scanning unique values…'
                                          : 'No matching values'}
                                      </div>
                                    ) : (
                                      filteredUniqueList.slice(0, 400).map((item) => {
                                        const isChecked = selectedLowerSet.has(
                                          item.value.trim().toLowerCase()
                                        );
                                        return (
                                          <label
                                            key={item.value}
                                            className={`flex items-center justify-between gap-2 px-2 py-1 text-[11px] cursor-pointer hover:bg-[#ecfdf5] ${
                                              isChecked
                                                ? 'bg-[#dcfce7]/70 font-semibold text-[#14532d]'
                                                : 'text-[#334155]'
                                            }`}
                                          >
                                            <span className="flex items-center gap-1.5 min-w-0">
                                              <input
                                                type="checkbox"
                                                checked={isChecked}
                                                onChange={() => {
                                                  setColumnFilters((prev) => {
                                                    const cur = Array.isArray(prev[colIdx])
                                                      ? (prev[colIdx] as string[])
                                                      : [];
                                                    const lower = item.value.trim().toLowerCase();
                                                    const exists = cur.some(
                                                      (s) => s.trim().toLowerCase() === lower
                                                    );
                                                    const updated = exists
                                                      ? cur.filter(
                                                          (s) => s.trim().toLowerCase() !== lower
                                                        )
                                                      : [...cur, item.value];
                                                    const next = { ...prev };
                                                    if (updated.length > 0) next[colIdx] = updated;
                                                    else delete next[colIdx];
                                                    return next;
                                                  });
                                                  setPreviewPage(1);
                                                }}
                                                className="h-3 w-3 accent-[#15803d] shrink-0 cursor-pointer"
                                              />
                                              <span className="truncate" title={item.value}>
                                                {item.value}
                                              </span>
                                            </span>
                                            <span className="font-mono text-[10px] tabular-nums text-[#64748b] shrink-0">
                                              {item.count.toLocaleString()}
                                            </span>
                                          </label>
                                        );
                                      })
                                    )}
                                  </div>
                                  <div className="flex items-center justify-between gap-1.5">
                                    <button
                                      type="button"
                                      disabled={!hasColFilter}
                                      onClick={() => {
                                        setColumnFilters((prev) => {
                                          const next = { ...prev };
                                          delete next[colIdx];
                                          return next;
                                        });
                                        setFilterPopoverSearch('');
                                        setPreviewPage(1);
                                      }}
                                      className="rounded border border-[#cbd5e1] px-2 py-0.5 text-[11px] font-medium text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                                    >
                                      Clear
                                    </button>
                                    <button
                                      type="button"
                                      onClick={() => setOpenFilterColIdx(null)}
                                      className="rounded bg-[#15803d] hover:bg-[#166534] px-2.5 py-0.5 text-[11px] font-semibold text-white cursor-pointer"
                                    >
                                      Done
                                    </button>
                                  </div>
                                </div>
                              )}
                            </th>
                          );
                        })}
                      </tr>
                      {subTab === 'combinedPreview' && showColumnFilters && (
                        <tr className="bg-[#f1f5f9] border-t border-[#e2e8f0]">
                          <th className="sticky left-0 z-30 bg-[#f1f5f9] border-r border-[#e2e8f0] px-2 py-1" />
                          <th className="sticky left-14 z-30 bg-[#f1f5f9] border-r border-[#e2e8f0] px-2 py-1 text-[10px] font-medium text-[#64748b]">
                            Column Filter
                          </th>
                          {activePreviewData.headers.map((h, colIdx) => {
                            const rawVal = columnFilters[colIdx];
                            const selectedArr = Array.isArray(rawVal) ? rawVal : [];
                            const strVal = typeof rawVal === 'string' ? rawVal : '';
                            return (
                              <th
                                key={`filter-${colIdx}`}
                                className="border-r border-[#e2e8f0] px-1.5 py-1 font-normal"
                              >
                                <div className="flex items-center gap-1">
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setOpenFilterColIdx(colIdx);
                                      setFilterPopoverSearch('');
                                      onRequestColUniqueValues?.(colIdx);
                                    }}
                                    title={`Choose unique values for ${h}`}
                                    className={`inline-flex items-center justify-between gap-1 w-full min-w-[96px] rounded border px-1.5 py-0.5 text-[11px] cursor-pointer ${
                                      selectedArr.length > 0 || strVal
                                        ? 'border-[#15803d] bg-[#ecfdf5] text-[#14532d] font-semibold'
                                        : 'border-[#cbd5e1] bg-white text-[#64748b] hover:border-[#15803d]'
                                    }`}
                                  >
                                    <span className="truncate">
                                      {selectedArr.length > 0
                                        ? selectedArr.length === 1
                                          ? selectedArr[0]
                                          : `${selectedArr.length} selected`
                                        : strVal || 'All values…'}
                                    </span>
                                    <ChevronDown className="h-3 w-3 shrink-0 opacity-70" />
                                  </button>
                                  {(selectedArr.length > 0 || strVal) && (
                                    <button
                                      type="button"
                                      aria-label={`Clear ${h} filter`}
                                      onClick={() => {
                                        setColumnFilters((prev) => {
                                          const next = { ...prev };
                                          delete next[colIdx];
                                          return next;
                                        });
                                        setPreviewPage(1);
                                      }}
                                      className="rounded p-0.5 text-[#94a3b8] hover:text-[#0f172a] hover:bg-[#e2e8f0] cursor-pointer shrink-0"
                                    >
                                      <X className="h-3 w-3" />
                                    </button>
                                  )}
                                </div>
                              </th>
                            );
                          })}
                        </tr>
                      )}
                    </thead>
                    <tbody className="divide-y divide-[#f1f5f9]">
                      {activePreviewData.rows.map((row) => (
                        <tr
                          key={`${row.fileId}:${row.rowIndex}:${row.globalIndex}`}
                          className="hover:bg-[#f8fafc]"
                        >
                          <td className="sticky left-0 z-10 w-14 min-w-[56px] max-w-[56px] bg-white border-r border-[#e2e8f0] px-3 py-2 font-numeric text-[11px] tabular-nums text-[#64748b] text-right">
                            {(row.globalIndex + 1).toLocaleString()}
                          </td>
                          {subTab === 'combinedPreview' && (
                            <td className="sticky left-14 z-10 w-44 min-w-[176px] max-w-[176px] bg-white border-r border-[#e2e8f0] px-3 py-2">
                              <div className="flex items-center gap-2 max-w-[152px]">
                                <span className="font-mono text-[11px] font-semibold text-[#64748b] tabular-nums shrink-0">
                                  #{row.fileOrder}
                                </span>
                                <span className="truncate leading-[1.45] font-medium text-[#0f172a]" title={row.fileName}>
                                  {row.fileName}
                                </span>
                              </div>
                            </td>
                          )}
                          {row.cells.map((cell, cIdx) => {
                            const isErr = cell.status === 'error';
                            const isAutoFixed = Boolean(cell.autoFixedFrom);
                            const headerLabel = activePreviewData.headers[cIdx] ?? '';
                            const isCodeOrPhoneCol =
                              /\b(msisdn|phone|mobile|contact|id|code|ref|sku|cli|number)\b/i.test(
                                headerLabel
                              ) && !/\b(count|total|qty|amount|order|ratio)\b/i.test(headerLabel);
                            const matchedCol =
                              subTab === 'combinedPreview' ? combinerColumns[cIdx] : undefined;
                            const isNumericCol =
                              !isCodeOrPhoneCol &&
                              (matchedCol?.type === 'integer' ||
                                matchedCol?.type === 'decimal' ||
                                matchedCol?.type === 'currency');
                            return (
                              <td
                                key={cIdx}
                                title={
                                  isErr
                                    ? cell.errorReason
                                    : isAutoFixed
                                      ? `Auto-updated from: ${cell.autoFixedFrom}`
                                      : undefined
                                }
                                className={`border-r border-[#f1f5f9] px-3 py-2 text-[12px] whitespace-nowrap ${
                                  isCodeOrPhoneCol
                                    ? 'font-mono'
                                    : isNumericCol
                                      ? 'font-numeric tabular-nums text-right'
                                      : 'font-sans tabular-nums'
                                } ${
                                  isErr
                                    ? 'bg-[#b91c1c] text-white font-semibold'
                                    : isAutoFixed
                                      ? 'bg-[#ecfdf5] text-[#15803d]'
                                      : cell.display === ''
                                        ? 'text-[#cbd5e1]'
                                        : 'text-[#0f172a]'
                                }`}
                              >
                                {cell.display === '' ? '—' : cell.display}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
            </>
            )}
          </div>
        ) : subTab === 'customerMapping' ? (
          /* CUSTOMER MAPPING DATA VIEW (Minimal Summary + Category Counts + Mapped Data Table) */
          <div className="w-full h-full flex flex-col min-h-0">
            {/* Slim Control, Segment Filter & Pagination Bar */}
            <div className="w-full flex flex-wrap items-center justify-between gap-2.5 px-6 py-2 border-b border-[#e2e8f0] bg-white shrink-0">
              <div className="flex flex-wrap items-center gap-2">
                <div className="relative">
                  <Search className="h-3.5 w-3.5 text-[#94a3b8] absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={cmSearch}
                    onChange={(e) => {
                      setCmSearch(e.target.value);
                      setCmPage(1);
                    }}
                    placeholder="Search MSISDN…"
                    aria-label="Search MSISDN"
                    className="w-40 sm:w-48 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white pl-8 pr-7 py-1.5 font-mono text-xs text-[#0f172a] placeholder-[#94a3b8] placeholder:font-sans focus:border-[#15803d] focus:outline-none"
                  />
                  {cmSearch && (
                    <button
                      type="button"
                      onClick={() => {
                        setCmSearch('');
                        setCmPage(1);
                      }}
                      aria-label="Clear MSISDN search"
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-[#94a3b8] hover:text-[#0f172a] cursor-pointer"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>

                {/* Inline Lead Segment Filter Buttons (single source of truth — counts live only in Combine Summary) */}
                <div className="inline-flex items-center gap-1 rounded-lg border border-[#e2e8f0] bg-[#f8fafc] p-0.5 text-xs">
                  {(
                    [
                      { key: 'all' as LeadSourceFilterKey, label: 'Total' },
                      { key: 'mainCohort' as LeadSourceFilterKey, label: 'Regular Lead' },
                      { key: 'allCityCold' as LeadSourceFilterKey, label: 'External Lead' },
                      { key: 'notFound' as LeadSourceFilterKey, label: 'Internal Lead' },
                    ] as const
                  ).map((item) => {
                    const isActive = cmLeadSourceFilter === item.key;
                    return (
                      <button
                        key={item.key}
                        type="button"
                        onClick={() => {
                          setCmLeadSourceFilter((prev) =>
                            item.key !== 'all' && prev === item.key ? 'all' : item.key
                          );
                          setCmPage(1);
                        }}
                        className={`px-2.5 py-1 rounded-md font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                          isActive
                            ? 'bg-[#15803d] text-white shadow-xs'
                            : 'text-[#475569] hover:text-[#0f172a] hover:bg-white/70'
                        }`}
                      >
                        {item.label}
                      </button>
                    );
                  })}
                </div>

                {cmHasFilter && (
                  <button
                    type="button"
                    onClick={handleClearAllCmFilters}
                    className="inline-flex items-center gap-1 rounded-lg border border-[#fecaca] bg-[#fef2f2] hover:bg-[#fee2e2] px-2.5 py-1 text-xs font-semibold text-[#b91c1c] cursor-pointer whitespace-nowrap"
                  >
                    <X className="h-3 w-3" />
                    {cmActiveColFilterCount > 0
                      ? `Clear Filters (${cmActiveColFilterCount})`
                      : 'Reset Filters'}
                  </button>
                )}
              </div>

              {/* Matching Row Count & Pagination Controls */}
              <div className="flex flex-wrap items-center gap-2.5 text-xs">
                {isLoadingCustomerMappingPage && (
                  <span className="inline-flex items-center gap-1 text-[#15803d] font-medium">
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    Loading…
                  </span>
                )}

                <span className="font-numeric tabular-nums text-[#64748b]">
                  {customerMappingTotalFiltered.toLocaleString()} rows
                </span>

                <select
                  aria-label="Customer rows per page"
                  value={cmPageSize}
                  onChange={(e) => {
                    setCmPageSize(Number(e.target.value));
                    setCmPage(1);
                  }}
                  className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 font-numeric tabular-nums text-xs text-[#0f172a] cursor-pointer"
                >
                  <option value={5}>5 / page</option>
                  <option value={50}>50 / page</option>
                  <option value={100}>100 / page</option>
                  <option value={200}>200 / page</option>
                </select>

                <div className="inline-flex items-center gap-1">
                  <button
                    type="button"
                    disabled={cmPage <= 1 || isLoadingCustomerMappingPage}
                    onClick={() => setCmPage(1)}
                    aria-label="First page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronsLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={cmPage <= 1 || isLoadingCustomerMappingPage}
                    onClick={() => setCmPage((p) => Math.max(1, p - 1))}
                    aria-label="Previous page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronLeft className="h-3.5 w-3.5" />
                  </button>
                  <form
                    onSubmit={(e) => {
                      e.preventDefault();
                      commitCmPageJump();
                    }}
                    className="inline-flex items-center gap-1 font-numeric tabular-nums px-1"
                  >
                    <input
                      type="text"
                      aria-label="Customer mapping page number"
                      value={cmPageJumpInput}
                      onChange={(e) => setCmPageJumpInput(e.target.value)}
                      onBlur={commitCmPageJump}
                      className="w-16 rounded-md border border-[#cbd5e1] bg-white px-1.5 py-0.5 text-center text-xs tabular-nums text-[#0f172a] focus:border-[#15803d] focus:outline-none"
                    />
                    <span className="text-[#64748b] tabular-nums">
                      / {totalCmPages.toLocaleString()}
                    </span>
                  </form>
                  <button
                    type="button"
                    disabled={cmPage >= totalCmPages || isLoadingCustomerMappingPage}
                    onClick={() => setCmPage((p) => Math.min(totalCmPages, p + 1))}
                    aria-label="Next page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronRight className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={cmPage >= totalCmPages || isLoadingCustomerMappingPage}
                    onClick={() => setCmPage(totalCmPages)}
                    aria-label="Last page"
                    className="rounded-md border border-[#cbd5e1] bg-white p-1 text-[#475569] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronsRight className="h-3.5 w-3.5" />
                  </button>
                </div>
              </div>
            </div>

            {/* Period & Date-Range Selector Bar (adds 6 Required columns right after Final_Lead_Mapping) */}
            {files.length > 0 && (
              <Suspense fallback={null}>
                <CustomerPeriodRangeBar
                  periodMode={periodMode}
                  dateRangeStart={dateRangeStart}
                  dateRangeEnd={dateRangeEnd}
                  anchorMinDate={customerMappingStats?.recentRangeMinDate ?? overallDateRange.minYmd}
                  anchorMaxDate={customerMappingStats?.recentRangeMaxDate ?? overallDateRange.maxYmd}
                  recentRangeLabel={recentRangeLabel}
                  onChangePeriod={onChangeDateRange}
                  onResetPage={() => setCmPage(1)}
                />
              </Suspense>
            )}

            {isBuildingCustomerMapping && customerMappingProgress && (
              <div className="w-full px-6 py-3 border-b border-[#e2e8f0] bg-white shrink-0">
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
                  <div className="flex items-center gap-2 font-semibold text-[#0f172a]">
                    <Loader2 className="h-3.5 w-3.5 text-[#15803d] animate-spin shrink-0" />
                    <span>{customerMappingProgress.phase}</span>
                  </div>
                  <div className="flex items-center gap-3 font-numeric tabular-nums">
                    {customerMappingProgress.totalFiles !== undefined && (
                      <span className="text-[#64748b]">
                        Files: {customerMappingProgress.filesDone ?? 0}/
                        {customerMappingProgress.totalFiles}
                      </span>
                    )}
                    <span className="text-[#475569]">
                      {customerMappingProgress.rowsProcessed.toLocaleString()} rows ·{' '}
                      {customerMappingProgress.uniqueCustomers.toLocaleString()} MSISDNs
                    </span>
                    <ElapsedTimer
                      showIcon
                      startedAt={customerMappingProgress.startedAt}
                      className="font-mono tabular-nums text-[#334155]"
                    />
                    <span className="font-bold text-[#15803d]">
                      {formatProgressPct(customerMappingProgress.percent)}
                    </span>
                  </div>
                </div>
                <div className="h-2 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
                  <div
                    className="h-full bg-[#15803d] transition-all duration-150"
                    style={{ width: `${Math.max(3, customerMappingProgress.percent)}%` }}
                  />
                </div>
              </div>
            )}

            <div className="flex-1 w-full overflow-auto bg-white">
              {!customerMappingStats && !isBuildingCustomerMapping ? (
                <div className="h-full flex flex-col items-center justify-center p-12 gap-3 text-center">
                  <Users className="h-8 w-8 text-[#15803d]" />
                  <p className="text-sm text-[#475569] max-w-md">
                    Aggregate combined call records by MSISDN (Dialed, Ans, Talktime buckets, Time Period, Ratios, Category, DND, and Main Cohort / All City Cold mapping).
                  </p>
                  <button
                    type="button"
                    disabled={files.length === 0 || isInspecting}
                    onClick={() => {
                      setCmPage(1);
                      onBuildCustomerMapping();
                    }}
                    className="px-4 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white disabled:opacity-50 cursor-pointer"
                  >
                    Generate Customer Mapping Data
                  </button>
                </div>
              ) : customerMappingRows.length === 0 && !isBuildingCustomerMapping && !isLoadingCustomerMappingPage ? (
                <div className="h-full flex items-center justify-center p-12 text-sm text-[#64748b]">
                  {cmDebouncedSearch ? 'No matching customers found.' : 'No MSISDN rows found in uploaded files.'}
                </div>
              ) : (
                <Suspense fallback={CombinerPanelFallback}>
                <table className="w-max min-w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 z-20 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                    <tr>
                      <th className="sticky left-0 z-30 w-14 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-numeric font-semibold text-right">
                        #
                      </th>
                      {cmTableHeaders.map((header) => {
                        const sortField = getCustomerMappingSortField(
                          header,
                          Boolean(recentRangeLabel)
                        );
                        const isStickyMsisdn = header === 'MSISDN';
                        const isNumeric = isCustomerMappingNumericHeader(header);
                        const selectedVals = cmColumnFilters[header] ?? [];
                        const hasColFilter = selectedVals.length > 0;
                        const isPopoverOpen = cmOpenFilterHeader === header;

                        return (
                          <th
                            key={header}
                            className={`border-r border-[#e2e8f0] px-3 py-2.5 font-semibold whitespace-nowrap ${
                              isStickyMsisdn
                                ? 'sticky left-14 z-30 min-w-[140px] bg-[#f8fafc]'
                                : 'relative min-w-[115px]'
                            } ${isNumeric ? 'text-right' : 'text-left'} ${
                              hasColFilter ? 'bg-[#ecfdf5] text-[#15803d]' : ''
                            }`}
                          >
                            <CustomerMappingFilterHeader
                              header={header}
                              sortField={sortField}
                              sortBy={cmSortBy}
                              sortDir={cmSortDir}
                              onToggleSort={toggleCmSort}
                              selectedValues={selectedVals}
                              isPopoverOpen={isPopoverOpen}
                              onTogglePopover={(h) => {
                                if (cmOpenFilterHeader === h) {
                                  setCmOpenFilterHeader(null);
                                } else {
                                  setCmOpenFilterHeader(h);
                                  onRequestCustomerMappingColUniqueValues?.({
                                    header: h,
                                    search: cmDebouncedSearch,
                                    leadSourceFilter: cmLeadSourceFilter,
                                    columnFilters: cmColumnFilters,
                                  });
                                }
                              }}
                              onClosePopover={() => setCmOpenFilterHeader(null)}
                              uniqueEntry={customerMappingColUniqueValues?.[header]}
                              pageFallbackValues={
                                isPopoverOpen ? cmOpenFilterFallbackValues : undefined
                              }
                              onChangeValues={handleChangeCmColFilterValues}
                              alignRight={isNumeric}
                            />
                          </th>
                        );
                      })}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    {customerMappingRows.map((row, idx) => {
                      const rowNum = (cmPage - 1) * cmPageSize + idx + 1;
                      const isUnansweredPeriod =
                        row.timePeriod === 'Never answered' ||
                        row.timePeriod === 'Never_Answer' ||
                        row.timePeriod.endsWith('but not answered');

                      return (
                        <tr key={row.msisdn} className="hover:bg-[#f8fafc]">
                          <td className="sticky left-0 z-10 bg-white border-r border-[#e2e8f0] px-3 py-2 font-numeric text-[11px] tabular-nums text-[#64748b] text-right">
                            {rowNum.toLocaleString()}
                          </td>
                          <td className="sticky left-14 z-10 bg-white border-r border-[#e2e8f0] px-3 py-2 font-mono font-semibold text-[#0f172a] whitespace-nowrap">
                            {row.msisdn}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#0f172a]">
                            {row.dialed.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right font-semibold text-[#15803d]">
                            {row.ans.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]">
                            {row.s30.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]">
                            {row.s30Plus.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]">
                            {row.s45Plus.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]">
                            {row.s80Plus.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#475569]">
                            {row.midnight.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#475569]">
                            {row.earlyMorning.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#475569]">
                            {row.morning.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#475569]">
                            {row.noon.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#475569]">
                            {row.afternoon.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#475569]">
                            {row.evening.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#475569]">
                            {row.night.toLocaleString()}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] whitespace-nowrap ${
                              isUnansweredPeriod ? 'text-[#92400e]' : 'text-[#0f172a]'
                            }`}
                          >
                            {row.timePeriod}
                          </td>
                          <td
                            title={
                              row.dialed > 0 && row.ans > 0 && row.ansRatio > 0
                                ? row.ansRatio.toFixed(6)
                                : ''
                            }
                            className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right font-semibold text-[#0f172a]"
                          >
                            {row.dialed > 0 && row.ans > 0 && row.ansRatio > 0
                              ? `${(row.ansRatio * 100).toFixed(2)}%`
                              : ''}
                          </td>
                          <CustomerMappingLifetimeTalkCells row={row} />
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]">
                            {row.foundMonthCount.toLocaleString()}
                          </td>
                          <td
                            title={
                              row.dialed > 0
                                ? `Answer Ratio: ${(row.ansRatio * 100).toFixed(2)}% (${row.ans}/${row.dialed})${
                                    row.lifetimeServed !== null && row.lifetimeServed !== undefined
                                      ? ` · Lifetime Served: ${row.lifetimeServed.toLocaleString()}`
                                      : ''
                                  }${row.dialed < 5 ? ' · Low sample' : ''}`
                                : 'No calls dialed (denominator 0)'
                            }
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[11px] font-semibold whitespace-nowrap ${
                              row.category.startsWith('Ultra Active')
                                ? 'bg-[#dcfce7] text-[#14532d]'
                                : row.category.startsWith('High Connected')
                                  ? 'bg-[#ecfdf5] text-[#047857]'
                                  : row.category.startsWith('Steady Connected')
                                    ? 'bg-[#f0f9ff] text-[#0369a1]'
                                    : row.category.startsWith('Low Connected')
                                      ? 'bg-[#fffbeb] text-[#b45309]'
                                      : row.category.startsWith('Poor Connected')
                                        ? 'bg-[#fef2f2] text-[#b91c1c]'
                                        : 'text-[#94a3b8]'
                            }`}
                          >
                            <span>{row.category || 'No Answer'}</span>
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono text-center text-[#334155]">
                            {row.lastTalkingDate}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] font-semibold whitespace-nowrap ${
                              row.finalCallStatus === 'No Ans' ? 'text-[#64748b]' : 'text-[#15803d]'
                            }`}
                          >
                            {row.finalCallStatus}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#0f172a]">
                            {row.orderCount || <span className="text-[#cbd5e1]">—</span>}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#0f172a]">
                            {row.tsOrder || <span className="text-[#cbd5e1]">—</span>}
                          </td>
                          <td
                            title={
                              row.leadConversionRatio !== null
                                ? `${row.leadConversionRatio.toFixed(6)} (${row.tsOrder} / ${row.ans})`
                                : ''
                            }
                            className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right font-semibold text-[#0f172a]"
                          >
                            {row.leadConversionRatio !== null
                              ? `${(row.leadConversionRatio * 100).toFixed(2)}%`
                              : ''}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] whitespace-nowrap text-[#334155]">
                            {row.customerStatusDetails || <span className="text-[#cbd5e1]">—</span>}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]">
                            {row.notRequiredNow > 0 ? row.notRequiredNow.toLocaleString() : ''}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]">
                            {row.disconnectedCall > 0 ? row.disconnectedCall.toLocaleString() : ''}
                          </td>
                          <td
                            title={
                              row.ans > 0 && row.notRequiredNowRatio > 0
                                ? row.notRequiredNowRatio.toFixed(6)
                                : ''
                            }
                            className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]"
                          >
                            {row.ans > 0 && row.notRequiredNowRatio > 0
                              ? `${(row.notRequiredNowRatio * 100).toFixed(2)}%`
                              : ''}
                          </td>
                          <td
                            title={
                              row.ans > 0 && row.disconnectedCallRatio > 0
                                ? row.disconnectedCallRatio.toFixed(6)
                                : ''
                            }
                            className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]"
                          >
                            {row.ans > 0 && row.disconnectedCallRatio > 0
                              ? `${(row.disconnectedCallRatio * 100).toFixed(2)}%`
                              : ''}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] whitespace-nowrap ${
                              row.finalDndStatus === 'Non DND'
                                ? 'text-[#475569]'
                                : row.finalDndStatus === 'Never_Answer'
                                  ? 'text-[#b45309] font-semibold'
                                  : row.finalDndStatus
                                    ? 'text-[#dc2626] font-semibold'
                                    : 'text-[#cbd5e1]'
                            }`}
                          >
                            {row.finalDndStatus || '—'}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-sans text-[12px] whitespace-nowrap ${
                              row.finalLeadMapping === 'External Lead'
                                ? 'bg-[#f0f9ff] text-[#0369a1] font-semibold'
                                : row.finalLeadMapping === 'Regular Lead'
                                  ? 'bg-[#f0fdf4] text-[#15803d] font-semibold'
                                  : row.finalLeadMapping === 'Internal Lead'
                                    ? 'bg-[#fef2f2] text-[#dc2626] font-medium'
                                    : 'bg-[#f8fafc] text-[#334155]'
                            }`}
                            title={`Final Lead Mapping: ${row.finalLeadMapping || 'Internal Lead'}`}
                          >
                            {row.finalLeadMapping || 'Internal Lead'}
                          </td>
                          {recentRangeLabel && <CustomerMappingRequiredCells row={row} />}
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
                </Suspense>
              )}
            </div>
          </div>
        ) : subTab === 'allExportFiles' ? (
          <Suspense fallback={CombinerPanelFallback}>
            <AllExportFilesPanel
              fileCount={files.length}
              referenceFiles={effectiveRefsObj}
              customerMappingStats={customerMappingStats}
              customerMappingStale={customerMappingStale}
              isBuildingCustomerMapping={isBuildingCustomerMapping}
              activeExportKey={activeAllExportKey}
              queuedExportKeys={queuedAllExportKeys}
              allExportProgress={allExportProgress}
              rowCounts={allExportRowCounts}
              totalCombinedRows={totalRows}
              rawZipStats={rawZipStats}
              hasErrors={totalErrors > 0}
              blockingErrorCount={totalErrors}
              activePreviewKey={activeAllExportPreviewKey}
              isLoadingPreview={isLoadingAllExportPreview}
              previewData={allExportPreview}
              error={allExportError}
              onBuildCustomerMapping={() => {
                setCmPage(1);
                onBuildCustomerMapping();
              }}
              onPreviewFile={(key, opts) => onPreviewAllFile?.(key, opts)}
              onClosePreview={() => onCloseAllExportPreview?.()}
              onExportFile={(key, fmt) => onExportAllFile?.(key, fmt)}
              onExportWorkbook={(name) => onExportWorkbook?.(name)}
              onCancelExport={onCancelAllExport}
              onDismissError={onDismissAllExportError}
            />
          </Suspense>
        ) : subTab === 'combinedSummary' ? (
          <Suspense fallback={CombinerPanelFallback}>
            <CombinedSummaryPanel
              fileCount={files.length}
              totalRows={totalRows}
              totalErrors={summaryErrorCount ?? totalErrors}
              hasScannedErrors={hasScannedErrors}
              isScanningErrors={isScanningErrors}
              duplicateRows={
                customerMappingStats?.duplicateRows ??
                (previewData.mode === 'combined' ? previewData.duplicatesRemoved : undefined)
              }
              customerMappingStats={customerMappingStats}
              isBuildingCustomerMapping={isBuildingCustomerMapping}
              customerMappingProgress={customerMappingProgress}
              isRefreshDisabled={isInspecting}
              onRefresh={handleRefreshCombined}
              customLeadStatusMap={customLeadStatusMap}
            />
          </Suspense>
        ) : null}
      </div>

      {/* Bottom Edge-to-Edge Export Bar */}
      {subTab === 'combinedSummary' || subTab === 'mapping' || subTab === 'allExportFiles' ? null : subTab === 'customerMapping' ? (
        <div className="w-full border-t border-[#e2e8f0] bg-white px-6 py-3 shrink-0 space-y-2.5">


          {error && (
            <div
              role="alert"
              className="flex items-center gap-2 rounded-lg border border-[#fecaca] bg-[#fef2f2] px-3 py-2 text-xs text-[#991b1b]"
            >
              <AlertTriangle className="h-4 w-4 shrink-0 text-[#dc2626]" />
              <span>{error}</span>
            </div>
          )}

          {willSplitCmXlsx && (
            <div className="flex items-center gap-2 text-xs text-[#92400e]">
              <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-[#d97706]" />
              <span>
                Excel (.xlsx) splits automatically every 900,000 rows into {cmExportSheetCount} tabs
                (Sheet1: 900,000, Sheet2:{' '}
                {Math.min(
                  CUSTOMER_MAPPING_SHEET_SIZE,
                  Math.max(0, cmEffectiveExportCount - CUSTOMER_MAPPING_SHEET_SIZE)
                ).toLocaleString()}
                {cmExportSheetCount > 2 ? `, … Sheet${cmExportSheetCount}` : ''}).
              </span>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3">
              <div className="flex items-center p-0.5 rounded-lg bg-[#f1f5f9] border border-[#e2e8f0]">
                <button
                  type="button"
                  disabled={isExportingCustomerMapping}
                  onClick={() => handleCmFormatChange('csv')}
                  className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                    cmFormat === 'csv'
                      ? 'bg-[#15803d] text-white shadow-xs'
                      : 'text-[#475569] hover:text-[#0f172a]'
                  }`}
                >
                  CSV
                </button>
                <button
                  type="button"
                  disabled={isExportingCustomerMapping}
                  onClick={() => handleCmFormatChange('xlsx')}
                  className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                    cmFormat === 'xlsx'
                      ? 'bg-[#15803d] text-white shadow-xs'
                      : 'text-[#475569] hover:text-[#0f172a]'
                  }`}
                >
                  Excel (.xlsx)
                </button>
              </div>

              <input
                type="text"
                aria-label="Customer mapping output file name"
                disabled={isExportingCustomerMapping}
                value={cmFileName}
                onChange={(e) => {
                  cmFileNameEditedRef.current = true;
                  setCmFileName(e.target.value);
                }}
                placeholder={`${defaultCmBaseName}.${cmFormat}`}
                className="w-56 sm:w-64 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white px-3 py-1.5 text-xs font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
              />

              <label className="flex items-center gap-1.5 text-xs text-[#334155] cursor-pointer select-none whitespace-nowrap">
                <input
                  type="checkbox"
                  disabled={isExportingCustomerMapping || isBuildingCustomerMapping}
                  checked={applyRules}
                  onChange={(e) => onChangeApplyRules(e.target.checked)}
                  className="h-3.5 w-3.5 accent-[#15803d]"
                />
                Apply rules
              </label>

              {cmFormat === 'csv' && (
                <label className="flex items-center gap-1.5 text-xs text-[#334155] cursor-pointer select-none whitespace-nowrap">
                  <input
                    type="checkbox"
                    disabled={isExportingCustomerMapping}
                    checked={cmIncludeBom}
                    onChange={(e) => setCmIncludeBom(e.target.checked)}
                    className="h-3.5 w-3.5 accent-[#15803d]"
                  />
                  UTF-8 BOM
                </label>
              )}
            </div>

            <div className="flex flex-wrap items-center gap-2">
              {cmHasFilter && (
                <button
                  type="button"
                  disabled={
                    !customerMappingStats || isBuildingCustomerMapping || isExportingCustomerMapping
                  }
                  onClick={() =>
                    onExportCustomerMapping({
                      format: cmFormat,
                      fileName: cmFileName.trim() || `${defaultCmBaseName}.${cmFormat}`,
                      includeBom: cmIncludeBom,
                      sortBy: cmSortBy,
                      sortDir: cmSortDir,
                      expectedTotalRows: cmTotalCustomers,
                    })
                  }
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f8fafc] text-[#0f172a] transition-colors disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
                >
                  <Download className="h-3.5 w-3.5 text-[#15803d]" />
                  {`Download All (${cmTotalCustomers.toLocaleString()})`}
                </button>
              )}

              <button
                type="button"
                disabled={
                  !customerMappingStats ||
                  isBuildingCustomerMapping ||
                  isExportingCustomerMapping ||
                  isLoadingCustomerMappingPage ||
                  totalErrors > 0 ||
                  (cmHasFilter && customerMappingTotalFiltered === 0)
                }
                title={totalErrors > 0 ? `Fix ${totalErrors.toLocaleString()} errors before exporting` : undefined}
                onClick={() => {
                  const base =
                    cmFileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() ||
                    defaultCmBaseName;
                  const targetName =
                    cmHasFilter && cmFilterFileSuffix
                      ? `${base}_${cmFilterFileSuffix}.${cmFormat}`
                      : `${base}.${cmFormat}`;
                  onExportCustomerMapping({
                    format: cmFormat,
                    fileName: targetName,
                    includeBom: cmIncludeBom,
                    search: cmDebouncedSearch,
                    sortBy: cmSortBy,
                    sortDir: cmSortDir,
                    leadSourceFilter: cmLeadSourceFilter,
                    columnFilters: cmColumnFilters,
                    expectedTotalRows: cmEffectiveExportCount,
                  });
                }}
                className="inline-flex items-center gap-2 px-5 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
              >
                {isExportingCustomerMapping ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" />
                    <span className="font-mono tabular-nums">
                      {`Downloading… ${formatProgressPct(customerMappingExportProgress?.percent)}`}
                    </span>
                  </>
                ) : (
                  <>
                    <Download className="h-4 w-4" />
                    {cmHasFilter
                      ? cmFormat === 'xlsx' && cmExportSheetCount > 1
                        ? `Download Filtered (${cmEffectiveExportCount.toLocaleString()} · ${cmExportSheetCount} Sheets)`
                        : `Download Filtered (${cmEffectiveExportCount.toLocaleString()})`
                      : cmFormat === 'xlsx' && cmSheetCount > 1
                        ? `Download Customer Mapping (${cmTotalCustomers.toLocaleString()} · ${cmSheetCount} Sheets)`
                        : `Download Customer Mapping (${cmTotalCustomers.toLocaleString()})`}
                  </>
                )}
              </button>
            </div>
          </div>
        </div>
      ) : (
        <div className="w-full border-t border-[#e2e8f0] bg-white px-6 py-3 shrink-0 space-y-2.5">
          {error && (
            <div
              role="alert"
              className="flex items-center gap-2 rounded-lg border border-[#fecaca] bg-[#fef2f2] px-3 py-2 text-xs text-[#991b1b]"
            >
              <AlertTriangle className="h-4 w-4 shrink-0 text-[#dc2626]" />
              <span>{error}</span>
            </div>
          )}

          {willSplitXlsx && (
            <div className="flex items-center gap-2 text-xs text-[#92400e]">
              <AlertTriangle className="h-3.5 w-3.5 shrink-0 text-[#d97706]" />
              <span>
                Excel splits automatically every 1M rows. Use CSV for direct-to-disk streaming.
              </span>
            </div>
          )}

          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3">
              <div className="flex items-center p-0.5 rounded-lg bg-[#f1f5f9] border border-[#e2e8f0]">
                <button
                  type="button"
                  disabled={isCombining}
                  onClick={() => handleFormatChange('csv')}
                  className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                    format === 'csv'
                      ? 'bg-[#15803d] text-white shadow-xs'
                      : 'text-[#475569] hover:text-[#0f172a]'
                  }`}
                >
                  CSV
                </button>
                <button
                  type="button"
                  disabled={isCombining}
                  onClick={() => handleFormatChange('xlsx')}
                  className={`px-3 py-1.5 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                    format === 'xlsx'
                      ? 'bg-[#15803d] text-white shadow-xs'
                      : 'text-[#475569] hover:text-[#0f172a]'
                  }`}
                >
                  Excel (.xlsx)
                </button>
              </div>

              <input
                type="text"
                aria-label="Output file name"
                disabled={isCombining}
                value={fileName}
                onChange={(e) => {
                  fileNameEditedRef.current = true;
                  setFileName(e.target.value);
                }}
                placeholder={`${dynamicExportBase}.${format}`}
                className="w-60 sm:w-72 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white px-3 py-1.5 text-xs font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
              />

              <label className="flex items-center gap-1.5 text-xs text-[#334155] cursor-pointer select-none whitespace-nowrap">
                <input
                  type="checkbox"
                  disabled={isCombining}
                  checked={applyRules}
                  onChange={(e) => onChangeApplyRules(e.target.checked)}
                  className="h-3.5 w-3.5 accent-[#15803d]"
                />
                Apply rules
              </label>

              {format === 'csv' && (
                <label className="flex items-center gap-1.5 text-xs text-[#334155] cursor-pointer select-none whitespace-nowrap">
                  <input
                    type="checkbox"
                    disabled={isCombining}
                    checked={includeBom}
                    onChange={(e) => setIncludeBom(e.target.checked)}
                    className="h-3.5 w-3.5 accent-[#15803d]"
                  />
                  UTF-8 BOM
                </label>
              )}
            </div>

            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={files.length === 0 || isCombining || isInspecting || isScanningErrors || totalErrors > 0}
                title={totalErrors > 0 ? `Fix ${totalErrors.toLocaleString()} errors before exporting` : undefined}
                onClick={() => {
                  const rawBase = fileName.replace(/\.(xlsx|xls|csv)$/i, '').trim();
                  const safeBase = sanitizeExportSlug(
                    rawBase || dynamicExportBase,
                    dynamicExportBase || 'combined_organized'
                  );
                  onCombine({
                    format,
                    fileName: `${safeBase}.${format}`,
                    includeBom,
                    applyRules,
                  });
                }}
                className="inline-flex items-center gap-2 px-5 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
              >
                {isCombining ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" />
                    <span className="font-mono tabular-nums">
                      {`Downloading… ${formatProgressPct(combineProgress?.percent)}`}
                    </span>
                  </>
                ) : (
                  <>
                    <Download className="h-4 w-4" />
                    {`Download (${files.length})`}
                  </>
                )}
              </button>
            </div>
          </div>
        </div>
      )}
    </main>
  );
};
