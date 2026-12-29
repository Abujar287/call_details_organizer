import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  BarChart3,
  Calendar,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ChevronsLeft,
  ChevronsRight,
  Clock,
  Download,
  Eye,
  FileSpreadsheet,
  FolderOpen,
  GripVertical,
  Layers,
  Link2,
  Loader2,
  RefreshCw,
  Search,
  ShieldAlert,
  ShieldCheck,
  SlidersHorizontal,
  Tag,
  Trash2,
  Upload,
  Users,
  Wrench,
  X,
} from 'lucide-react';
import {
  CUSTOMER_MAPPING_HEADERS,
  ColumnConfig,
  CombinedAutoFixOptions,
  CombinedErrorRow,
  CombinerFileItem,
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
  ReferenceFilesMetaMap,
  RowOverrideMap,
  StagedImportFile,
  UniqueLeadStatusItem,
  UniqueWrapupItem,
  WrapupMapping,
} from '../types/schema';
import { SchemaPanel } from './SchemaPanel';
import { WrapupMappingPanel } from './WrapupMappingModal';
import { LeadStatusMappingPanel } from './LeadStatusMappingModal';
import {
  getCustomerStatusSortPriority,
  type LeadStatusMapping,
} from '../utils/leadStatusMapping';
import {
  type LeadSourceFilterKey,
  type ReferenceFileRole,
} from '../utils/customerMappingConstants';
import {
  extractDateOnly,
} from '../utils/typeEngine';
import {
  formatBytes,
  formatDuration,
  normalizeHeaderKey,
} from '../utils/formatters';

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

export type CustomerMappingSortField =
  | 'msisdn'
  | 'dialed'
  | 'ans'
  | 'ansRatio'
  | 'lastTalkingDate'
  | 'foundMonthCount'
  | 'category'
  | 'finalCallStatus'
  | 'orderCount'
  | 'tsOrder'
  | 'leadConversionRatio'
  | 'finalDndStatus'
  | 'finalLeadMapping';

export type StagedFileInput =
  | FileList
  | File[]
  | Array<{ file: File; relativePath?: string }>;

interface CombinerViewProps {
  files: CombinerFileItem[];
  stagedFiles?: StagedImportFile[];
  onStageFiles?: (
    fileList: StagedFileInput,
    opts?: { referenceOnly?: boolean }
  ) => void;
  onRemoveStagedFile?: (id: string) => void;
  onClearStagedFiles?: () => void;
  onUploadStagedFiles?: () => void;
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
  }) => void;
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
  onRequestCustomerMappingPage: (opts: {
    start: number;
    count: number;
    search: string;
    sortBy: CustomerMappingSortField;
    sortDir: 'asc' | 'desc';
    sheetIndex?: number;
    leadSourceFilter?: string;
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
        (item) => !item.file.name.startsWith('~$') && /\.(xlsx|xls|csv)$/i.test(item.file.name)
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

function sanitizeExportBaseName(raw: string, fallback: string): string {
  const cleaned = raw
    .replace(/[<>:"/\\|?*\x00-\x1f]+/g, '_')
    .replace(/\s+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
  return cleaned || fallback;
}

function buildDateRangeExportBaseName(files: CombinerFileItem[], fallback: string): string {
  if (files.length === 0) return fallback;
  const firstLabel = extractFileMonthYearLabel(files[0], 'min');
  const lastLabel = extractFileMonthYearLabel(files[files.length - 1], 'max');
  if (firstLabel && lastLabel) {
    const combined = firstLabel === lastLabel ? firstLabel : `${firstLabel}_to_${lastLabel}`;
    return sanitizeExportBaseName(combined, fallback);
  }
  const single = firstLabel || lastLabel;
  if (single) return sanitizeExportBaseName(single, fallback);
  return fallback;
}

const LiveElapsedTimer: React.FC<{ startedAt?: number }> = ({ startedAt }) => {
  const [now, setNow] = useState(() => Date.now());
  useEffect(() => {
    if (!startedAt) return;
    setNow(Date.now());
    const id = window.setInterval(() => setNow(Date.now()), 250);
    return () => window.clearInterval(id);
  }, [startedAt]);

  if (!startedAt) return null;
  return (
    <span className="inline-flex items-center gap-1 font-mono tabular-nums text-[#334155]">
      <Clock className="h-3 w-3 shrink-0 text-[#64748b]" />
      {formatDuration(now - startedAt)}
    </span>
  );
};

export const CombinerView: React.FC<CombinerViewProps> = ({
  files,
  stagedFiles = [],
  onStageFiles,
  onRemoveStagedFile,
  onClearStagedFiles,
  onUploadStagedFiles,
  inspectBatchProgress,
  onAddFiles,
  onRemoveFile,
  onMoveFile,
  onReorderFileToIndex,
  onClearAll,
  applyRules,
  onChangeApplyRules,
  errorRows,
  errorHeaders,
  errorColumns: _errorColumns,
  totalErrors,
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
  wrapupColumnName = 'Wrap-up Description',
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
    | 'combinedSummary'
    | 'errors'
  >('files');
  const filePreviewCacheRef = useRef<Map<string, CombinerPreviewState>>(new Map());
  const lastPreviewCacheFilesSigRef = useRef('');
  const [combinedRefreshTick, setCombinedRefreshTick] = useState(0);
  const [isDraggingUpload, setIsDraggingUpload] = useState(false);
  const [draggedFileId, setDraggedFileId] = useState<string | null>(null);
  const [dragOverFileId, setDragOverFileId] = useState<string | null>(null);

  const [format, setFormat] = useState<ExportFormat>('csv');
  const [fileName, setFileName] = useState('combined_organized.csv');
  const [includeBom, setIncludeBom] = useState(true);

  const [issueFilter, setIssueFilter] = useState<'all' | 'date' | 'hour' | 'type'>('all');
  const [selectedErrorFileId, setSelectedErrorFileId] = useState<string | 'all'>('all');

  // Preview state (shared pagination controls for File Preview and Combined Preview)
  const [selectedFileId, setSelectedFileId] = useState<string | undefined>(undefined);
  const [showCombinerSchemaPanel, setShowCombinerSchemaPanel] = useState(true);
  const [previewPage, setPreviewPage] = useState(1);
  const [previewPageSize, setPreviewPageSize] = useState<50 | 100>(50);
  const [previewSearch, setPreviewSearch] = useState('');
  const [debouncedSearch, setDebouncedSearch] = useState('');
  const [pageJumpInput, setPageJumpInput] = useState('1');

  // Customer Mapping Data UI state
  const [cmPage, setCmPage] = useState(1);
  const [cmPageSize, setCmPageSize] = useState<50 | 100>(50);
  const [cmSearch, setCmSearch] = useState('');
  const [cmDebouncedSearch, setCmDebouncedSearch] = useState('');
  const [cmPageJumpInput, setCmPageJumpInput] = useState('1');
  const [cmSortBy, setCmSortBy] = useState<CustomerMappingSortField>('finalLeadMapping');
  const [cmSortDir, setCmSortDir] = useState<'asc' | 'desc'>('asc');
  const [cmLeadSourceFilter, setCmLeadSourceFilter] = useState<LeadSourceFilterKey>('all');
  const [cmFormat, setCmFormat] = useState<ExportFormat>('csv');
  const [cmFileName, setCmFileName] = useState('Shift Wise Customer Status.csv');
  const [cmIncludeBom, setCmIncludeBom] = useState(true);

  const isInspecting = files.some((f) => f.status === 'queued' || f.status === 'reading');
  const totalSize = files.reduce((sum, item) => sum + item.file.size, 0);
  const totalRows = files.reduce((sum, item) => sum + (item.rowCount ?? 0), 0);
  const overrideCount = Object.keys(overrides).length;

  const effectiveRefsObj = useMemo<ReferenceFilesMetaMap>(
    () =>
      referenceFiles ?? {
        ordered: orderedCustomerRef,
        mainCohort: null,
        allCityCold: null,
      },
    [referenceFiles, orderedCustomerRef]
  );
  const effectiveRefLoadingObj = useMemo<Record<ReferenceFileRole, boolean>>(
    () =>
      referenceLoading ?? {
        ordered: Boolean(isLoadingOrderedCustomer),
        mainCohort: false,
        allCityCold: false,
      },
    [referenceLoading, isLoadingOrderedCustomer]
  );

  const activeRefRolePreview = useMemo<ReferenceFileRole | null>(() => {
    if (!selectedFileId || !selectedFileId.startsWith('__ref__:')) return null;
    const role = selectedFileId.slice(8) as ReferenceFileRole;
    return effectiveRefsObj[role] ? role : null;
  }, [selectedFileId, effectiveRefsObj]);

  const hasAnyExtraPreviewFile = Boolean(
    effectiveRefsObj.mainCohort || effectiveRefsObj.allCityCold
  );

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
      if (effectiveRefsObj.mainCohort) {
        setSelectedFileId('__ref__:mainCohort');
      } else if (effectiveRefsObj.allCityCold) {
        setSelectedFileId('__ref__:allCityCold');
      } else {
        setSelectedFileId(undefined);
        if (subTab === 'filePreview') setSubTab('files');
      }
      if (
        subTab === 'combinedPreview' ||
        subTab === 'customerMapping' ||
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

  // Isolated Combine Preview loader — runs on Combine Preview tab and Refresh ticks only
  useEffect(() => {
    if (subTab !== 'combinedPreview') return;
    if (files.length === 0 || isInspecting) return;

    onRequestPreview({
      mode: 'combined',
      start: (previewPage - 1) * previewPageSize,
      count: previewPageSize,
      search: debouncedSearch,
    });
  }, [
    subTab,
    readyFilesSig,
    isInspecting,
    previewPage,
    previewPageSize,
    debouncedSearch,
    applyRules,
    overrideCount,
    overridesVersion,
    wrapupMappedCount,
    combinerColumnsSig,
    globalErrorHandling,
    autoFixSig,
    combinedRefreshTick,
    onRequestPreview,
    files.length,
  ]);

  // Serve cached File Preview when viewing File Preview so Refresh updates never touch it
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
    return previewData;
  }, [
    subTab,
    filePreviewCacheKey,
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

  useEffect(() => {
    if (files.length === 0) {
      fileNameEditedRef.current = false;
      setFileName(`combined_organized.${format}`);
      setSelectedErrorFileId('all');
      return;
    }
    if (!fileNameEditedRef.current) {
      setFileName(`${dynamicExportBase}.${format}`);
    }
  }, [files.length, dynamicExportBase, format]);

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

  // Fetch Customer Mapping page whenever pagination, search, sort, or category/source filter changes
  useEffect(() => {
    if (subTab !== 'customerMapping') return;
    if (!customerMappingStats || customerMappingStale || isBuildingCustomerMapping) return;

    onRequestCustomerMappingPage({
      start: (cmPage - 1) * cmPageSize,
      count: cmPageSize,
      search: cmDebouncedSearch,
      sortBy: cmSortBy,
      sortDir: cmSortDir,
      sheetIndex: 0,
      leadSourceFilter: cmLeadSourceFilter,
    });
  }, [
    subTab,
    customerMappingStats,
    customerMappingStale,
    isBuildingCustomerMapping,
    cmPage,
    cmPageSize,
    cmDebouncedSearch,
    cmSortBy,
    cmSortDir,
    cmLeadSourceFilter,
    onRequestCustomerMappingPage,
  ]);

  // Compute schema match against the first loaded file
  const baseKeys = useMemo(() => {
    const firstWithHeaders = files.find((f) => f.headers && f.headers.length > 0);
    if (!firstWithHeaders?.headers) return null;
    return new Set(firstWithHeaders.headers.map((h) => normalizeHeaderKey(h) || h.toLowerCase()));
  }, [files]);

  const getSchemaStatus = (item: CombinerFileItem): { ok: boolean; label: string } => {
    if (!item.headers || !baseKeys) return { ok: true, label: '—' };
    const keys = new Set(item.headers.map((h) => normalizeHeaderKey(h) || h.toLowerCase()));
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
    return { minDate, maxDate };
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
    const base = sanitizeExportBaseName(
      rawBase || dynamicExportBase,
      dynamicExportBase || 'combined_organized'
    );
    setFileName(`${base}.${next}`);
  };

  const handleCmFormatChange = (next: ExportFormat) => {
    setCmFormat(next);
    const base =
      cmFileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'Shift Wise Customer Status';
    setCmFileName(`${base}.${next}`);
  };

  const handleDropUpload = async (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDraggingUpload(false);
    if (isCombining || isScanningErrors) return;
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
    setPreviewPage(1);
    setPreviewSearch('');
    setDebouncedSearch('');
    setSubTab('filePreview');
  };

  const handleOpenReferencePreview = (role: ReferenceFileRole) => {
    setSelectedFileId(`__ref__:${role}`);
    setPreviewPage(1);
    setPreviewSearch('');
    setDebouncedSearch('');
    setSubTab('filePreview');
  };

  const handleOpenMappingTab = () => {
    setSubTab('mapping');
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
    if (filterFileId) {
      setSelectedErrorFileId(filterFileId);
    }
    setSubTab('errors');
    if (files.length > 0 && !hasScannedErrors && !isScanningErrors && !isInspecting) {
      onScanErrors();
    }
  };

  const fileOrderMap = useMemo(() => {
    const map = new Map<string, number>();
    files.forEach((f, idx) => map.set(f.id, idx + 1));
    return map;
  }, [files]);

  const CUSTOMER_MAPPING_SHEET_SIZE = 900_000;
  const cmTotalCustomers = customerMappingStats?.totalCustomers ?? 0;
  const cmHasFilter =
    cmLeadSourceFilter !== 'all' ||
    cmDebouncedSearch.trim() !== '';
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
    return parts.filter(Boolean).join('_');
  }, [cmLeadSourceFilter, cmDebouncedSearch]);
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
  };
  const effectiveRefLoading: Record<ReferenceFileRole, boolean> = referenceLoading ?? {
    ordered: Boolean(isLoadingOrderedCustomer),
    mainCohort: false,
    allCityCold: false,
  };
  const effectiveRefErrors: Record<ReferenceFileRole, string | null> = referenceErrors ?? {
    ordered: orderedCustomerError ?? null,
    mainCohort: null,
    allCityCold: null,
  };
  const effectiveUnmatchedLeadCount =
    customerMappingStats?.unmatchedLeadStatusCount ?? unmatchedLeadStatusCount;

  const renderExtraFileCards = () => (
    <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
      {(
        [
          {
            role: 'mainCohort' as ReferenceFileRole,
            label: 'Main Cohort.xlsx',
          },
          {
            role: 'allCityCold' as ReferenceFileRole,
            label: 'All City Cold.csv',
          },
        ] as const
      ).map((slot) => {
        const meta = effectiveRefs[slot.role];
        const loading = effectiveRefLoading[slot.role];
        const prog = referenceProgress?.[slot.role];
        const errMsg = effectiveRefErrors[slot.role];
        const pct = prog ? Math.min(100, Math.max(0, prog.percent)) : 0;

        return (
          <div
            key={slot.role}
            className={`rounded-lg border px-3.5 py-2.5 text-xs transition-colors min-w-0 ${
              loading
                ? 'border-[#86efac] bg-[#f0fdf4]'
                : meta
                  ? 'border-[#cbd5e1] bg-white'
                  : 'border-dashed border-[#cbd5e1] bg-[#f8fafc]'
            }`}
          >
            {loading ? (
              <div className="space-y-1.5">
                <div className="flex items-center justify-between gap-2 font-mono text-[11px] text-[#14532d] tabular-nums min-w-0">
                  <span className="inline-flex items-center gap-1.5 min-w-0 flex-1">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d] shrink-0" />
                    <span className="font-sans font-semibold text-[#0f172a] truncate">
                      {prog?.fileName || slot.label}
                    </span>
                  </span>
                  <span className="shrink-0 whitespace-nowrap font-bold text-[#15803d]">
                    {pct}%
                  </span>
                </div>
                <div className="h-1.5 w-full rounded-full bg-[#dcfce7] overflow-hidden">
                  <div
                    className="h-full rounded-full bg-[#15803d] transition-all duration-150 ease-out"
                    style={{ width: `${Math.max(2, pct)}%` }}
                  />
                </div>
              </div>
            ) : meta ? (
              <div
                className="flex items-center justify-between gap-3 min-w-0"
                title={extraFolderPaths?.[slot.role] || meta.fileName}
              >
                <div className="flex items-center gap-1.5 min-w-0 flex-1">
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#15803d]" />
                  <span className="font-semibold text-[#0f172a] truncate">
                    {meta.fileName}
                  </span>
                </div>
                <div className="flex items-center gap-1.5 shrink-0 whitespace-nowrap font-mono text-[11px] text-[#475569] tabular-nums">
                  <span>{formatBytes(meta.fileSize)}</span>
                  <span className="text-[#cbd5e1]" aria-hidden="true">·</span>
                  <span>{meta.totalRows.toLocaleString()} rows</span>
                </div>
              </div>
            ) : (
              <div className="flex items-center justify-between gap-2 py-0.5 min-w-0">
                <div className="flex items-center gap-1.5 min-w-0 flex-1">
                  <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#94a3b8]" />
                  <span className="font-semibold text-[#0f172a] truncate">{slot.label}</span>
                </div>
                <span className="text-[11px] text-[#94a3b8] shrink-0 whitespace-nowrap">
                  Not loaded
                </span>
              </div>
            )}
            {errMsg && (
              <div className="mt-1 truncate text-[10.5px] font-medium text-[#dc2626]" title={errMsg}>
                {errMsg}
              </div>
            )}
          </div>
        );
      })}
    </div>
  );

  return (
    <main className="flex-1 w-full flex flex-col min-h-0 bg-[#f8fafc] font-sans text-[#0f172a]">
      {/* Hidden multi-file picker */}
      <input
        ref={inputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        onChange={(e) => {
          if (e.target.files?.length) {
            const snapshot = Array.from(e.target.files);
            e.target.value = '';
            if (onStageFiles) {
              onStageFiles(snapshot);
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
      <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 border-b border-[#e2e8f0] bg-white shrink-0">
        <nav aria-label="Combined workspace sections" className="flex items-center gap-1 overflow-x-auto">
          <button
            type="button"
            onClick={() => setSubTab('files')}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 ${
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
              } else if (effectiveRefs.mainCohort) {
                handleOpenReferencePreview('mainCohort');
              } else if (effectiveRefs.allCityCold) {
                handleOpenReferencePreview('allCityCold');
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
            disabled={files.length === 0 && uniqueLeadStatusItems.length === 0}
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
            disabled={files.length === 0}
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
            <span>Combine Preview</span>
          </button>

          <button
            type="button"
            disabled={files.length === 0}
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
            disabled={files.length === 0}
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

          <button
            type="button"
            onClick={() => handleOpenErrorsTab()}
            className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 ${
              subTab === 'errors'
                ? 'border-[#d97706] text-[#92400e]'
                : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
            }`}
          >
            <AlertTriangle
              className={`h-3.5 w-3.5 ${
                subTab === 'errors' ? 'text-[#d97706]' : hasScannedErrors && totalErrors > 0 ? 'text-[#d97706]' : 'text-[#94a3b8]'
              }`}
            />
            <span>Error Data</span>
          </button>
        </nav>
      </div>

      {/* Main Content Viewport */}
      <div className={`flex-1 w-full min-h-0 ${subTab === 'files' ? 'overflow-auto' : 'overflow-hidden'}`}>
        {subTab === 'files' ? (
          <div className="w-full px-6 py-4 space-y-4">
            {/* Single Horizontal Action Bar */}
            <div className="flex flex-wrap items-center justify-between gap-2 pb-0.5">
              <div className="flex items-center gap-2 overflow-x-auto">
                <button
                  type="button"
                  disabled={isCombining || isScanningErrors || isExportingCustomerMapping}
                  onClick={() => refFolderInputRef.current?.click()}
                  title="Select folder containing Main Cohort.xlsx and All City Cold.csv (stages files until Upload is clicked)"
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#0f172a] hover:bg-[#1e293b] px-3 py-1.5 text-xs font-semibold text-white transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-50"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  <span>Extra Required Files</span>
                </button>

                <button
                  type="button"
                  disabled={isCombining || isScanningErrors}
                  onClick={() => inputRef.current?.click()}
                  title="Select individual CSV or Excel files into the pending queue"
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-3 py-1.5 text-xs font-semibold text-[#0f172a] transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-50"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d]" />
                  <span>Select Files</span>
                </button>

                <button
                  type="button"
                  disabled={
                    stagedFiles.length === 0 ||
                    isCombining ||
                    isScanningErrors ||
                    isInspecting ||
                    isExportingCustomerMapping
                  }
                  onClick={() => onUploadStagedFiles?.()}
                  title="Import and process all staged files in one action"
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#15803d] hover:bg-[#166534] px-3.5 py-1.5 text-xs font-semibold text-white transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed shadow-xs"
                >
                  <Upload className="h-3.5 w-3.5" />
                  <span>
                    {stagedFiles.length > 0 ? `Upload (${stagedFiles.length})` : 'Upload'}
                  </span>
                </button>

                <button
                  type="button"
                  disabled={
                    (stagedFiles.length === 0 && files.length === 0) ||
                    isCombining ||
                    isScanningErrors ||
                    isInspecting ||
                    isExportingCustomerMapping
                  }
                  onClick={() => {
                    if (stagedFiles.length > 0) {
                      onClearStagedFiles?.();
                    } else {
                      onClearAll();
                    }
                  }}
                  title={stagedFiles.length > 0 ? 'Cancel pending selected files' : 'Cancel imported files'}
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#cbd5e1] bg-white hover:bg-[#fef2f2] hover:border-[#fecaca] hover:text-[#dc2626] px-3 py-1.5 text-xs font-semibold text-[#475569] transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-40 disabled:cursor-not-allowed"
                >
                  <X className="h-3.5 w-3.5" />
                  <span>Cancel</span>
                </button>
              </div>
            </div>

            {/* Section 1: Extra File (Main Cohort & All City Cold) */}
            <section className="w-full rounded-xl border border-[#e2e8f0] bg-white overflow-hidden">
              <div className="flex items-center justify-between gap-2 px-4 py-2 border-b border-[#e2e8f0] bg-[#f8fafc]">
                <div className="flex items-center gap-2 min-w-0">
                  <Link2 className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                  <span className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                    Extra File
                  </span>
                  <span className="text-[#cbd5e1]" aria-hidden="true">·</span>
                  <span className="text-xs text-[#64748b] truncate">
                    {extraFolderName
                      ? `${extraFolderName} (Main Cohort & All City Cold)`
                      : 'Main Cohort & All City Cold'}
                  </span>
                </div>
                <span className="font-mono text-[11px] tabular-nums text-[#64748b] whitespace-nowrap shrink-0">
                  {[effectiveRefs.mainCohort, effectiveRefs.allCityCold].filter(Boolean).length}/2 loaded
                </span>
              </div>
              <div className="p-3">{renderExtraFileCards()}</div>
            </section>

            {/* Staged / Pending Selection Queue (Deferred Import before clicking Upload) */}
            {stagedFiles.length > 0 && (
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
                    ? 'border-[#15803d] bg-[#ecfdf5]/40 ring-2 ring-[#15803d]/15'
                    : 'border-[#bbf7d0] bg-white'
                }`}
              >
                <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 border-b border-[#bbf7d0] bg-[#f0fdf4]">
                  <div className="flex flex-wrap items-center gap-2 min-w-0 text-xs">
                    <Clock className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                    <span className="font-semibold text-[#14532d] whitespace-nowrap">
                      Pending Selection ({stagedFiles.length} {stagedFiles.length === 1 ? 'file' : 'files'})
                    </span>
                    <span className="text-[#86efac]" aria-hidden="true">·</span>
                    <span className="font-mono text-[11px] tabular-nums text-[#166534] whitespace-nowrap">
                      {formatBytes(stagedFiles.reduce((sum, s) => sum + s.file.size, 0))}
                    </span>
                    <span className="text-[#166534]/80 text-[11px] whitespace-nowrap">
                      Ready to import — click Upload to process all
                    </span>
                  </div>
                </div>
                <div className="overflow-x-auto max-h-64 overflow-y-auto">
                  <table className="w-max min-w-full border-collapse text-left text-xs">
                    <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[11px] uppercase tracking-wider">
                      <tr>
                        <th className="w-12 px-4 py-2 font-semibold text-right">#</th>
                        <th className="px-4 py-2 font-semibold">File Name</th>
                        <th className="px-4 py-2 font-semibold">Resolved Path</th>
                        <th className="w-32 px-4 py-2 font-semibold">Detected As</th>
                        <th className="w-16 px-4 py-2 font-semibold">Format</th>
                        <th className="w-24 px-4 py-2 font-semibold text-right">Size</th>
                        <th className="w-16 px-4 py-2 font-semibold text-right">Remove</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#f1f5f9]">
                      {stagedFiles.map((item, idx) => (
                        <tr key={item.id} className="hover:bg-[#f8fafc]">
                          <td className="px-4 py-2 font-mono text-[11px] tabular-nums text-[#64748b] text-right">
                            {idx + 1}
                          </td>
                          <td className="px-4 py-2 min-w-0">
                            <div className="flex items-center gap-2 min-w-0">
                              <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#15803d]" />
                              <span
                                className="font-semibold text-[#0f172a] truncate max-w-[260px]"
                                title={item.file.name}
                              >
                                {item.file.name}
                              </span>
                            </div>
                          </td>
                          <td className="px-4 py-2 font-mono text-[11px] text-[#475569]">
                            <span
                              className="block truncate max-w-[380px]"
                              title={item.relativePath}
                            >
                              {item.relativePath}
                            </span>
                          </td>
                          <td className="px-4 py-2 whitespace-nowrap text-[11px] font-semibold">
                            {item.role === 'mainCohort' ? (
                              <span className="text-[#0369a1]">Main Cohort</span>
                            ) : item.role === 'allCityCold' ? (
                              <span className="text-[#7c3aed]">All City Cold</span>
                            ) : (
                              <span className="text-[#15803d]">Call Details</span>
                            )}
                          </td>
                          <td className="px-4 py-2 font-mono text-[11px] font-semibold uppercase text-[#475569] whitespace-nowrap">
                            {item.fileExt}
                          </td>
                          <td className="px-4 py-2 text-right font-mono tabular-nums text-[#64748b] whitespace-nowrap">
                            {formatBytes(item.file.size)}
                          </td>
                          <td className="px-4 py-2 text-right">
                            <button
                              type="button"
                              onClick={() => onRemoveStagedFile?.(item.id)}
                              aria-label={`Remove ${item.file.name} from pending queue`}
                              className="rounded p-1 text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] cursor-pointer"
                            >
                              <Trash2 className="h-3.5 w-3.5" />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </section>
            )}

            {/* Section 2: Main File (Call Details) Empty Dropzone */}
            {files.length === 0 && (
              <section
                onDragOver={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  if (!isDraggingUpload) setIsDraggingUpload(true);
                }}
                onDragLeave={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  setIsDraggingUpload(false);
                }}
                onDrop={handleDropUpload}
                className={`w-full rounded-xl border overflow-hidden transition-colors ${
                  isDraggingUpload
                    ? 'border-[#15803d] bg-[#ecfdf5]/50 ring-2 ring-[#15803d]/15'
                    : 'border-[#e2e8f0] bg-white'
                }`}
              >
                <div className="flex items-center justify-between gap-2 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
                  <div className="flex items-center gap-2 min-w-0">
                    <FolderOpen className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                    <span className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                      Main File · Call Details
                    </span>
                    <span className="font-mono text-[11px] text-[#64748b] tabular-nums whitespace-nowrap">
                      0 Files
                    </span>
                  </div>
                </div>
                <div className="px-4 py-6 flex flex-col sm:flex-row items-center justify-center gap-2 text-xs text-[#64748b]">
                  <Upload className="h-4 w-4 text-[#94a3b8] shrink-0" />
                  <span>
                    Drag &amp; drop folders or files here, or use{' '}
                    <button
                      type="button"
                      disabled={isCombining || isScanningErrors}
                      onClick={() => inputRef.current?.click()}
                      className="font-semibold text-[#15803d] hover:underline cursor-pointer"
                    >
                      Select Files
                    </button>
                    , then click <strong className="text-[#0f172a]">Upload</strong>.
                  </span>
                </div>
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
                    <LiveElapsedTimer startedAt={inspectBatchProgress.startedAt} />
                    <span className="font-bold text-[#15803d]">
                      {inspectBatchProgress.percent}%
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
                                <span className="w-9 text-right font-mono text-[11px] font-semibold tabular-nums text-[#334155]">
                                  {item.progress}%
                                </span>
                              </div>
                            </td>
                            <td className="px-4 py-2 text-right">
                              <div className="inline-flex items-center gap-0.5">
                                <button
                                  type="button"
                                  disabled={isCombining || idx === 0}
                                  onClick={() => onMoveFile(item.id, 'up')}
                                  aria-label="Move up"
                                  className="rounded p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] disabled:opacity-30 cursor-pointer"
                                >
                                  <ArrowUp className="h-3.5 w-3.5" />
                                </button>
                                <button
                                  type="button"
                                  disabled={isCombining || idx === files.length - 1}
                                  onClick={() => onMoveFile(item.id, 'down')}
                                  aria-label="Move down"
                                  className="rounded p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] disabled:opacity-30 cursor-pointer"
                                >
                                  <ArrowDown className="h-3.5 w-3.5" />
                                </button>
                                <button
                                  type="button"
                                  disabled={isCombining}
                                  onClick={() => onRemoveFile(item.id)}
                                  aria-label="Remove file"
                                  className="rounded p-1.5 text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] disabled:opacity-30 cursor-pointer"
                                >
                                  <Trash2 className="h-3.5 w-3.5" />
                                </button>
                              </div>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </div>
        ) : subTab === 'mapping' ? (
          /* MAPPING TAB — Full-Width 2-Column Layout (Wrap Up Mapping | Lead Status Mapping) */
          <div className="w-full h-full bg-[#f8fafc] p-4 overflow-auto lg:overflow-hidden">
            <div className="w-full h-full grid grid-cols-1 xl:grid-cols-2 gap-4 min-h-0">
              <div className="min-h-[420px] xl:min-h-0 xl:h-full">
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
              </div>
              <div className="min-h-[420px] xl:min-h-0 xl:h-full">
                <LeadStatusMappingPanel
                  inline
                  items={uniqueLeadStatusItems}
                  customMapping={customLeadStatusMap}
                  onApply={(nextCustomMap) => onApplyLeadStatusMapping?.(nextCustomMap)}
                />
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
                        <optgroup label="Extra Reference Files">
                          {effectiveRefs.mainCohort && (
                            <option value="__ref__:mainCohort">
                              Main Cohort · {effectiveRefs.mainCohort.fileName} (
                              {effectiveRefs.mainCohort.totalRows.toLocaleString()} rows)
                            </option>
                          )}
                          {effectiveRefs.allCityCold && (
                            <option value="__ref__:allCityCold">
                              All City Cold · {effectiveRefs.allCityCold.fileName} (
                              {effectiveRefs.allCityCold.totalRows.toLocaleString()} rows)
                            </option>
                          )}
                        </optgroup>
                      )}
                    </select>

                    {activeRefRolePreview && effectiveRefs[activeRefRolePreview] ? (
                      <div className="inline-flex flex-wrap items-center gap-2 rounded-lg border border-[#bbf7d0] bg-[#f0fdf4] px-3 py-1.5 font-mono text-[11px] text-[#14532d] tabular-nums">
                        <span className="font-sans font-semibold text-[#15803d]">
                          {activeRefRolePreview === 'mainCohort' ? 'Main Cohort' : 'All City Cold'}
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
                    className="w-48 sm:w-60 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white pl-8 pr-7 py-1.5 text-xs text-[#0f172a] placeholder-[#94a3b8] focus:border-[#15803d] focus:outline-none"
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
              </div>

              {/* Pagination Controls */}
              <div className="flex flex-wrap items-center gap-2.5 text-xs">
                {isLoadingPreview && (
                  <span className="inline-flex items-center gap-1 text-[#15803d] font-medium">
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    Loading…
                  </span>
                )}

                <span className="font-mono tabular-nums text-[#64748b]">
                  {activePreviewData.totalFiltered.toLocaleString()} rows
                </span>

                <select
                  aria-label="Rows per page"
                  value={previewPageSize}
                  onChange={(e) => {
                    setPreviewPageSize(Number(e.target.value) as 50 | 100);
                    setPreviewPage(1);
                  }}
                  className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 font-mono text-xs text-[#0f172a] cursor-pointer"
                >
                  <option value={50}>50 / page</option>
                  <option value={100}>100 / page</option>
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
            </div>

            {subTab === 'combinedPreview' && isLoadingPreview && combinePreviewProgress && (
              <div className="w-full px-6 py-2.5 border-b border-[#bbf7d0] bg-[#f0fdf4] shrink-0">
                <div className="flex items-center justify-between gap-2 text-xs mb-1">
                  <span className="inline-flex items-center gap-1.5 font-semibold text-[#14532d]">
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d]" />
                    {combinePreviewProgress.phase}
                  </span>
                  <span className="font-mono font-bold tabular-nums text-[#15803d]">
                    {combinePreviewProgress.percent}%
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
                                subTab === 'combinedPreview' && matchedCol
                                  ? `Click to format column "${h}" (${matchedCol.type})`
                                  : h
                              }
                              className={`border-r border-[#e2e8f0] px-2.5 py-2 font-semibold whitespace-nowrap ${
                                subTab === 'combinedPreview' && matchedCol
                                  ? 'cursor-pointer hover:bg-[#ecfdf5] transition-colors'
                                  : ''
                              } ${isSelectedCol ? 'bg-[#ecfdf5] text-[#15803d]' : ''}`}
                            >
                              {h}
                            </th>
                          );
                        })}
                      </tr>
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
                                    ? 'bg-[#fef3c7] text-[#92400e] font-semibold'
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
                    setCmPageSize(Number(e.target.value) as 50 | 100);
                    setCmPage(1);
                  }}
                  className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 font-numeric tabular-nums text-xs text-[#0f172a] cursor-pointer"
                >
                  <option value={50}>50 / page</option>
                  <option value={100}>100 / page</option>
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
                    <LiveElapsedTimer startedAt={customerMappingProgress.startedAt} />
                    <span className="font-bold text-[#15803d]">
                      {customerMappingProgress.percent}%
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
                <table className="w-max min-w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 z-20 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                    <tr>
                      <th className="sticky left-0 z-30 w-14 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-numeric font-semibold text-right">
                        #
                      </th>
                      {CUSTOMER_MAPPING_HEADERS.map((header) => {
                        const sortKeyMap: Partial<Record<string, CustomerMappingSortField>> = {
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
                        };
                        const sortField = sortKeyMap[header];
                        const isStickyMsisdn = header === 'MSISDN';
                        const isNumeric =
                          header !== 'MSISDN' &&
                          header !== 'Time_Period' &&
                          header !== 'Last Talking Date' &&
                          header !== 'Category' &&
                          header !== 'Final Call Status' &&
                          header !== 'Customer_Status_Details' &&
                          header !== 'Final_DND_Status' &&
                          header !== 'Final_Lead_Mapping';

                        return (
                          <th
                            key={header}
                            className={`border-r border-[#e2e8f0] px-3 py-2.5 font-semibold whitespace-nowrap ${
                              isStickyMsisdn
                                ? 'sticky left-14 z-30 min-w-[140px] bg-[#f8fafc]'
                                : 'min-w-[105px]'
                            } ${isNumeric ? 'text-right' : 'text-left'}`}
                          >
                            {sortField ? (
                              <button
                                type="button"
                                onClick={() => toggleCmSort(sortField)}
                                className={`inline-flex items-center gap-1 cursor-pointer hover:text-[#0f172a] ${
                                  cmSortBy === sortField ? 'text-[#15803d]' : ''
                                }`}
                              >
                                <span>{header}</span>
                                {cmSortBy === sortField &&
                                  (cmSortDir === 'asc' ? (
                                    <ArrowUp className="h-3 w-3 shrink-0" />
                                  ) : (
                                    <ArrowDown className="h-3 w-3 shrink-0" />
                                  ))}
                              </button>
                            ) : (
                              header
                            )}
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
                            title={row.ansRatio.toFixed(6)}
                            className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right font-semibold text-[#0f172a]"
                          >
                            {row.ansRatio === 0 ? '0%' : `${(row.ansRatio * 100).toFixed(2)}%`}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono text-center text-[#334155]">
                            {row.lastTalkingDate}
                          </td>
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
                                ? 'bg-[#f0fdf4] text-[#15803d]'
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
                            title={row.notRequiredNowRatio.toFixed(6)}
                            className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]"
                          >
                            {row.notRequiredNowRatio === 0
                              ? '0%'
                              : `${(row.notRequiredNowRatio * 100).toFixed(2)}%`}
                          </td>
                          <td
                            title={row.disconnectedCallRatio.toFixed(6)}
                            className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]"
                          >
                            {row.disconnectedCallRatio === 0
                              ? '0%'
                              : `${(row.disconnectedCallRatio * 100).toFixed(2)}%`}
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
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        ) : subTab === 'combinedSummary' ? (
          /* COMBINED SUMMARY TAB (Full-Width 3-Row Color-Coded KPIs + 6 Breakdown Tables) */
          (() => {
            const uniqueCustomers = customerMappingStats?.totalCustomers ?? 0;
            const regularLeads = customerMappingStats?.leadSourceCounts?.mainCohort ?? 0;
            const externalLeads = customerMappingStats?.leadSourceCounts?.allCityCold ?? 0;
            const internalLeads = customerMappingStats?.leadSourceCounts?.notFound ?? 0;
            const totalDialsRaw = customerMappingStats?.totalDialed ?? 0;
            const dialDenominator = totalDialsRaw > 0 ? totalDialsRaw : totalRows;
            const totalAnswered = customerMappingStats?.totalAnswered ?? 0;
            const answerRatioPct =
              dialDenominator > 0 ? `${((totalAnswered / dialDenominator) * 100).toFixed(2)}%` : '0%';
            const sum = customerMappingStats?.summary;
            const neverCallAgain = sum?.neverCallAgain ?? 0;
            const outOfArea = sum?.outOfArea ?? 0;
            const neverAnswered = sum?.neverAnswer ?? 0;
            const totalOrders = sum?.totalTsOrder ?? 0;
            const conversionRatioPct =
              totalAnswered > 0 ? `${((totalOrders / totalAnswered) * 100).toFixed(2)}%` : '0%';
            const errorCountDisplay = isScanningErrors
              ? '…'
              : hasScannedErrors
                ? totalErrors.toLocaleString()
                : '0';

            type KpiCardItem = {
              label: string;
              value: string;
              valueColor?: string;
            };

            const row1: KpiCardItem[] = [
              { label: 'Total Files', value: files.length.toLocaleString() },
              { label: 'Total Rows', value: totalRows.toLocaleString() },
              {
                label: 'Total Error Count',
                value: errorCountDisplay,
                valueColor: hasScannedErrors && totalErrors > 0 ? 'text-[#dc2626]' : undefined,
              },
              { label: 'Regular Lead', value: regularLeads.toLocaleString() },
              { label: 'External Lead', value: externalLeads.toLocaleString() },
              { label: 'Internal Lead', value: internalLeads.toLocaleString() },
            ];

            const row2: KpiCardItem[] = [
              { label: 'Total Calls', value: totalRows.toLocaleString() },
              { label: 'Answer', value: totalAnswered.toLocaleString() },
              { label: 'Answer Ratio', value: answerRatioPct, valueColor: 'text-[#1d4ed8]' },
              { label: 'Total Orders', value: totalOrders.toLocaleString() },
              {
                label: 'Conversion Ratio',
                value: conversionRatioPct,
                valueColor: 'text-[#6d28d9]',
              },
            ];

            const row3: KpiCardItem[] = [
              { label: 'Never Call Again', value: neverCallAgain.toLocaleString() },
              { label: 'Out of Area', value: outOfArea.toLocaleString() },
              { label: 'Never Answer', value: neverAnswered.toLocaleString() },
            ];

            const renderRowCard = (
              card: KpiCardItem,
              tone: 'slate' | 'forest' | 'deepRed'
            ) => {
              const cardClass =
                tone === 'deepRed'
                  ? 'border-[#e2e8f0] bg-white'
                  : tone === 'forest'
                    ? 'border-[#a7f3d0] bg-[#ecfdf5]'
                    : 'border-[#cbd5e1] bg-[#f1f5f9]';
              const labelClass =
                tone === 'deepRed'
                  ? 'text-[#64748b]'
                  : tone === 'forest'
                    ? 'text-[#065f46]'
                    : 'text-[#475569]';
              const valClass =
                card.valueColor ??
                (tone === 'deepRed'
                  ? 'text-[#dc2626]'
                  : tone === 'forest'
                    ? 'text-[#064e3b]'
                    : 'text-[#0f172a]');

              return (
                <div
                  key={card.label}
                  className={`rounded-xl border px-5 py-5 flex flex-col justify-between shadow-xs ${cardClass}`}
                >
                  <div className={`text-xs font-semibold leading-[1.45] truncate ${labelClass}`}>
                    {card.label}
                  </div>
                  <div
                    className={`mt-2 font-numeric text-2xl sm:text-3xl font-bold tabular-nums leading-[1.25] ${valClass}`}
                  >
                    {card.value}
                  </div>
                </div>
              );
            };

            const timePeriodRows = sum?.timePeriodBreakdown ?? [];
            const answerRatioRows = sum?.answerRatioBreakdown ?? [];
            const categoryRows = sum?.categoryBreakdown ?? [];
            const finalCallStatusRows = sum?.finalCallStatusBreakdown ?? [];
            const conversionRatioRows = sum?.conversionRatioBreakdown ?? [];
            const customerStatusRows = [...(sum?.customerStatusBreakdown ?? [])].sort((a, b) => {
              const prioDiff =
                getCustomerStatusSortPriority(a.label) - getCustomerStatusSortPriority(b.label);
              if (prioDiff !== 0) return prioDiff;
              return b.count - a.count || a.label.localeCompare(b.label);
            });

            const renderBreakdownTable = (
              title: string,
              dimensionHeader: string,
              rows: Array<{ label: string; count: number }>,
              emptyNote: string
            ) => {
              const totalCount = rows.reduce((acc, r) => acc + r.count, 0);
              return (
                <section
                  key={title}
                  className="rounded-xl border border-[#94a3b8] bg-white overflow-hidden flex flex-col shadow-xs"
                >
                  <div className="flex items-center justify-between gap-2 px-4 py-2.5 border-b border-[#cbd5e1] bg-[#f1f5f9] shrink-0">
                    <h3 className="text-xs sm:text-sm font-semibold text-[#0f172a] leading-[1.4]">
                      {title}
                    </h3>
                    <span className="font-numeric tabular-nums text-[11px] font-medium text-[#475569]">
                      {rows.length.toLocaleString()} group
                    </span>
                  </div>

                  {rows.length === 0 || totalCount === 0 ? (
                    <div className="px-4 py-8 text-center text-xs text-[#64748b]">
                      {emptyNote}
                    </div>
                  ) : (
                    <div className="overflow-auto max-h-[340px]">
                      <table className="w-full border-collapse text-xs">
                        <thead className="sticky top-0 z-10 bg-[#e2e8f0] text-[#0f172a]">
                          <tr>
                            <th className="border-b border-r border-[#cbd5e1] px-3 py-2 text-center font-semibold whitespace-nowrap">
                              {dimensionHeader}
                            </th>
                            <th className="w-32 border-b border-r border-[#cbd5e1] px-3 py-2 text-center font-semibold whitespace-nowrap">
                              Customer Count
                            </th>
                            <th className="w-24 border-b border-[#cbd5e1] px-3 py-2 text-center font-semibold whitespace-nowrap">
                              Ratio
                            </th>
                          </tr>
                        </thead>
                        <tbody>
                          {rows.map((item) => {
                            const pct =
                              totalCount > 0
                                ? `${((item.count / totalCount) * 100).toFixed(2)}%`
                                : '0%';
                            return (
                              <tr key={item.label} className="hover:bg-[#f8fafc] transition-colors">
                                <td
                                  title={item.label}
                                  className="border-b border-r border-[#cbd5e1] px-3 py-2 text-left font-medium text-[#0f172a] leading-[1.45] max-w-[260px] truncate"
                                >
                                  {item.label}
                                </td>
                                <td className="border-b border-r border-[#cbd5e1] px-3 py-2 text-right font-numeric tabular-nums font-medium text-[#0f172a] whitespace-nowrap">
                                  {item.count.toLocaleString()}
                                </td>
                                <td className="border-b border-[#cbd5e1] px-3 py-2 text-right font-numeric tabular-nums text-[#334155] whitespace-nowrap">
                                  {pct}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                        <tfoot className="sticky bottom-0 bg-[#ecfdf5] text-[#064e3b]">
                          <tr>
                            <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-left font-bold">
                              Total
                            </td>
                            <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold">
                              {totalCount.toLocaleString()}
                            </td>
                            <td className="border-t-2 border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold">
                              100.00%
                            </td>
                          </tr>
                        </tfoot>
                      </table>
                    </div>
                  )}
                </section>
              );
            };

            return (
              <div className="w-full h-full flex flex-col min-h-0">
                {isBuildingCustomerMapping && customerMappingProgress && (
                  <div className="w-full px-6 py-3 border-b border-[#e2e8f0] bg-white shrink-0">
                    <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
                      <div className="flex items-center gap-2 font-semibold text-[#0f172a]">
                        <Loader2 className="h-3.5 w-3.5 text-[#15803d] animate-spin shrink-0" />
                        <span>{customerMappingProgress.phase}</span>
                      </div>
                      <div className="flex items-center gap-3 font-numeric tabular-nums">
                        <span className="text-[#475569]">
                          {customerMappingProgress.rowsProcessed.toLocaleString()} rows ·{' '}
                          {customerMappingProgress.uniqueCustomers.toLocaleString()} MSISDNs
                        </span>
                        <LiveElapsedTimer startedAt={customerMappingProgress.startedAt} />
                        <span className="font-bold text-[#15803d]">
                          {customerMappingProgress.percent}%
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

                <div className="flex-1 w-full overflow-auto bg-[#f8fafc] px-6 py-5">
                  <div className="w-full space-y-5">
                    <div className="flex flex-wrap items-center justify-between gap-3">
                      <div className="flex flex-wrap items-center gap-3 text-xs text-[#64748b]">
                        {customerMappingStats && (
                          <span className="inline-flex items-center gap-1.5 rounded-lg border border-[#cbd5e1] bg-white px-3 py-1.5 font-medium">
                            <span>Unique Customers:</span>
                            <strong className="font-numeric tabular-nums text-[#0f172a]">
                              {uniqueCustomers.toLocaleString()}
                            </strong>
                          </span>
                        )}
                      </div>

                      <button
                        type="button"
                        disabled={files.length === 0 || isBuildingCustomerMapping || isInspecting}
                        onClick={handleRefreshCombined}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-3.5 py-1.5 text-xs font-semibold text-[#0f172a] disabled:opacity-50 cursor-pointer"
                      >
                        <RefreshCw
                          className={`h-3.5 w-3.5 text-[#15803d] ${isBuildingCustomerMapping ? 'animate-spin' : ''}`}
                        />
                        {isBuildingCustomerMapping ? 'Refreshing…' : 'Refresh'}
                      </button>
                    </div>

                    {!customerMappingStats && !isBuildingCustomerMapping ? (
                      <div className="rounded-xl border border-[#e2e8f0] bg-white flex flex-col items-center justify-center p-12 gap-3 text-center">
                        <BarChart3 className="h-8 w-8 text-[#15803d]" />
                        <p className="text-sm text-[#475569] max-w-md">
                          Click Refresh to calculate Combined Summary metrics across the imported Call Details files.
                        </p>
                      </div>
                    ) : (
                      <div className="w-full space-y-5">
                        {/* Row 1: Files & Leads Overview (Neutral Slate Tint) */}
                        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-4">
                          {row1.map((card) => renderRowCard(card, 'slate'))}
                        </div>

                        {/* Row 2: Call, Order & Conversion Performance (Deep Forest / Teal-Green Tint) */}
                        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-4">
                          {row2.map((card) => renderRowCard(card, 'forest'))}
                        </div>

                        {/* Row 3: DND / Call Outcomes (Neutral Card, Red Numeric Value Only) */}
                        <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                          {row3.map((card) => renderRowCard(card, 'deepRed'))}
                        </div>

                        {/* Breakdown Summary Tables — Compact Full-Width 2-Row x 3-Column Grid */}
                        <div className="w-full grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4 pt-1">
                          {/* Row 1: Time Period Wise | Answer Ratio Wise | Category Wise */}
                          {renderBreakdownTable(
                            'Time Period Wise',
                            'Time Period',
                            timePeriodRows,
                            'No time period data available.'
                          )}
                          {renderBreakdownTable(
                            'Answer Ratio Wise',
                            'Answer Ratio',
                            answerRatioRows,
                            'No answer ratio data available.'
                          )}
                          {renderBreakdownTable(
                            'Category Wise',
                            'Category',
                            categoryRows,
                            'No category data available.'
                          )}

                          {/* Row 2: Final Call Status Wise | Lead Conversion Ratio Wise | Customer Status Details Wise */}
                          {renderBreakdownTable(
                            'Final Call Status Wise',
                            'Final Call Status',
                            finalCallStatusRows,
                            'No call status data available.'
                          )}
                          {renderBreakdownTable(
                            'Lead Conversion Ratio Wise',
                            'Conversion Ratio',
                            conversionRatioRows,
                            'No non-blank lead conversion ratio values found.'
                          )}
                          {renderBreakdownTable(
                            'Customer Status Details Wise',
                            'Customer Status',
                            customerStatusRows,
                            'No customer status details available.'
                          )}
                        </div>
                      </div>
                    )}
                  </div>
                </div>
              </div>
            );
          })()
        ) : (
          /* ERRORS ONLY VIEW */
          <div className="w-full h-full flex flex-col min-h-0">
            <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 py-2.5 border-b border-[#e2e8f0] bg-white shrink-0">
              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  disabled={files.length === 0 || isScanningErrors || isFixingErrors || isInspecting}
                  onClick={() => onScanErrors()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white disabled:opacity-50 cursor-pointer whitespace-nowrap"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${isScanningErrors ? 'animate-spin' : ''}`} />
                  {isScanningErrors ? 'Scanning…' : 'Scan Errors'}
                </button>

                {onFixAllErrors && (
                  <button
                    type="button"
                    disabled={
                      files.length === 0 ||
                      isScanningErrors ||
                      isFixingErrors ||
                      isInspecting ||
                      isCombining
                    }
                    onClick={onFixAllErrors}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white disabled:opacity-50 cursor-pointer whitespace-nowrap shadow-xs transition-colors"
                    title="Automatically fix all detected errors across all affected columns and rows using target column formats"
                  >
                    {isFixingErrors ? (
                      <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    ) : (
                      <Wrench className="h-3.5 w-3.5" />
                    )}
                    <span>{isFixingErrors ? 'Fixing All Errors…' : 'Fix All Errors'}</span>
                  </button>
                )}

                <div className="flex items-center gap-1 rounded-lg border border-[#e2e8f0] bg-[#f8fafc] p-0.5 text-xs">
                  {(['all', 'date', 'hour', 'type'] as const).map((fKey) => (
                    <button
                      key={fKey}
                      type="button"
                      onClick={() => setIssueFilter(fKey)}
                      className={`px-2.5 py-1 rounded-md font-semibold cursor-pointer transition-colors ${
                        issueFilter === fKey
                          ? 'bg-white text-[#92400e] shadow-xs'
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
                    <LiveElapsedTimer startedAt={errorScanProgress.startedAt} />
                    <span className={`font-bold ${isFixingErrors ? 'text-[#15803d]' : 'text-[#b45309]'}`}>
                      {errorScanProgress.percent}%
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
                  Import files in Files &amp; Folder first to validate dates and formats.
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
        )}
      </div>

      {/* Bottom Edge-to-Edge Export Bar */}
      {subTab === 'combinedSummary' || subTab === 'mapping' ? null : subTab === 'customerMapping' ? (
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
                onChange={(e) => setCmFileName(e.target.value)}
                placeholder={`Shift Wise Customer Status.${cmFormat}`}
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
                      fileName: cmFileName.trim() || `Shift Wise Customer Status.${cmFormat}`,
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
                  (cmHasFilter && customerMappingTotalFiltered === 0)
                }
                onClick={() => {
                  const base =
                    cmFileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() ||
                    'Shift Wise Customer Status';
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
                    expectedTotalRows: cmEffectiveExportCount,
                  });
                }}
                className="inline-flex items-center gap-2 px-5 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
              >
                {isExportingCustomerMapping ? (
                  <>
                    <Loader2 className="h-4 w-4 animate-spin" />
                    <span className="font-mono tabular-nums">
                      {`Downloading… ${customerMappingExportProgress?.percent ?? 0}%`}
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
                disabled={files.length === 0 || isCombining || isInspecting || isScanningErrors}
                onClick={() => {
                  const rawBase = fileName.replace(/\.(xlsx|xls|csv)$/i, '').trim();
                  const safeBase = sanitizeExportBaseName(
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
                      {`Downloading… ${combineProgress?.percent ?? 0}%`}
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
