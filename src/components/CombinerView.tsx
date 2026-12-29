import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowDown,
  ArrowUp,
  CheckCircle2,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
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
  Lock,
  RefreshCw,
  Search,
  ShieldAlert,
  ShieldCheck,
  Tag,
  Trash2,
  Unlock,
  Upload,
  Users,
  X,
} from 'lucide-react';
import {
  CUSTOMER_MAPPING_HEADERS,
  ColumnConfig,
  CombinedErrorRow,
  CombinerFileItem,
  CombinerPreviewRow,
  CustomerMappingRow,
  CustomerMappingSummaryStats,
  ExportFormat,
  OrderedCustomerRefMeta,
  ReferenceFilesMetaMap,
  RowOverrideMap,
} from '../types/schema';
import {
  CATEGORY_OPTIONS,
  LEAD_SOURCE_FILTER_OPTIONS,
  type CategoryFilterKey,
  type LeadSourceFilterKey,
  type ReferenceFileRole,
} from '../utils/leadStatusMapping';
import {
  extractDateOnly,
  extractHourFromDateTime,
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
  mode: 'file' | 'combined';
  fileId?: string;
  headers: string[];
  rows: CombinerPreviewRow[];
  totalRows: number;
  totalFiltered: number;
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

export type CustomerMappingSortField =
  | 'msisdn'
  | 'dialed'
  | 'ans'
  | 'ansRatio'
  | 'finalCallStatus'
  | 'orderCount'
  | 'tsOrder'
  | 'category'
  | 'finalDndStatus'
  | 'finalLeadMapping';

interface CombinerViewProps {
  files: CombinerFileItem[];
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
  errorScanProgress: ErrorScanProgressState | null;
  errorScanDurationMs?: number | null;
  onScanErrors: () => void;
  overrides: RowOverrideMap;
  onUpdateCellOverride: (rowKey: string, colIndex: number, value: string) => void;
  onBulkUpdateOverrides: (
    updates: { rowKey: string; colIndex: number; value: string }[]
  ) => void;
  onClearOverrides: () => void;
  wrapupMappedCount?: number;
  onOpenWrapupMapping?: () => void;
  // Streaming File & Combined Preview
  previewData: CombinerPreviewState;
  isLoadingPreview: boolean;
  onRequestPreview: (opts: {
    mode: 'file' | 'combined';
    fileId?: string;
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
    categoryFilter?: string;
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
    categoryFilter?: string;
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
  referenceProgress?: Record<ReferenceFileRole, { percent: number; rowsLoaded: number } | null>;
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
  file?: (cb: (f: File) => void, err?: () => void) => void;
  createReader?: () => {
    readEntries: (cb: (entries: WebkitEntryLike[]) => void, err?: () => void) => void;
  };
};

async function collectFilesFromEntry(entry: WebkitEntryLike): Promise<File[]> {
  if (entry.isFile && entry.file) {
    return new Promise((resolve) => {
      entry.file!(
        (f) => resolve([f]),
        () => resolve([])
      );
    });
  }
  if (entry.isDirectory && entry.createReader) {
    const reader = entry.createReader();
    const collected: File[] = [];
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
        const sub = await collectFilesFromEntry(child);
        collected.push(...sub);
      }
      batch = await readBatch();
    }
    return collected;
  }
  return [];
}

async function extractDroppedSpreadsheetFiles(dt: DataTransfer): Promise<File[]> {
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
      const valid = flat.filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));
      if (valid.length > 0) return valid;
      if (flat.length > 0) return flat;
    }
  }
  return Array.from(dt.files || []);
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
  errorColumns,
  totalErrors,
  totalRowsScanned,
  errorsCapped,
  hasScannedErrors,
  isScanningErrors,
  errorScanProgress,
  errorScanDurationMs = null,
  onScanErrors,
  overrides,
  onUpdateCellOverride,
  onBulkUpdateOverrides,
  onClearOverrides,
  wrapupMappedCount = 0,
  onOpenWrapupMapping,
  previewData,
  isLoadingPreview,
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
  allCityColdFixed = true,
  extraFolderName = null,
  extraFolderPaths,
  onToggleAllCityColdFixed,
  onUploadReferenceFile,
  onClearReferenceFile,
  onSelectReferenceFolder,
  uniqueLeadStatusCount = 0,
  unmatchedLeadStatusCount = 0,
  onOpenLeadStatusMapping,
  onCombine,
  isCombining,
  combineProgress,
  error,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const orderedInputRef = useRef<HTMLInputElement | null>(null);
  const mainCohortInputRef = useRef<HTMLInputElement | null>(null);
  const allCityColdInputRef = useRef<HTMLInputElement | null>(null);
  const refFolderInputRef = useRef<HTMLInputElement | null>(null);
  const [subTab, setSubTab] = useState<
    'files' | 'filePreview' | 'combinedPreview' | 'customerMapping' | 'errors'
  >('files');
  const [isDraggingUpload, setIsDraggingUpload] = useState(false);
  const [draggedFileId, setDraggedFileId] = useState<string | null>(null);
  const [dragOverFileId, setDragOverFileId] = useState<string | null>(null);

  const [format, setFormat] = useState<ExportFormat>('csv');
  const [fileName, setFileName] = useState('combined_organized.csv');
  const [includeBom, setIncludeBom] = useState(true);

  const [issueFilter, setIssueFilter] = useState<'all' | 'date' | 'hour' | 'type'>('all');
  const [selectedErrorKeys, setSelectedErrorKeys] = useState<Set<string>>(new Set());

  // Preview state (shared pagination controls for File Preview and Combined Preview)
  const [selectedFileId, setSelectedFileId] = useState<string | undefined>(undefined);
  const [showSchemaDetails, setShowSchemaDetails] = useState(true);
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
  const [cmActiveSheet, setCmActiveSheet] = useState<number>(0);
  const [cmCategoryFilter, setCmCategoryFilter] = useState<CategoryFilterKey>('all');
  const [cmLeadSourceFilter, setCmLeadSourceFilter] = useState<LeadSourceFilterKey>('all');
  const [cmFormat, setCmFormat] = useState<ExportFormat>('csv');
  const [cmFileName, setCmFileName] = useState('customer_mapping_data.csv');
  const [cmIncludeBom, setCmIncludeBom] = useState(true);

  const isInspecting = files.some((f) => f.status === 'queued' || f.status === 'reading');
  const totalSize = files.reduce((sum, item) => sum + item.file.size, 0);
  const totalRows = files.reduce((sum, item) => sum + (item.rowCount ?? 0), 0);
  const overrideCount = Object.keys(overrides).length;

  // Keep selectedFileId valid if files list changes
  const activePreviewFile = useMemo(() => {
    if (files.length === 0) return undefined;
    return files.find((f) => f.id === selectedFileId) ?? files[0];
  }, [files, selectedFileId]);

  useEffect(() => {
    if (files.length === 0) {
      setSelectedFileId(undefined);
      if (subTab === 'filePreview' || subTab === 'combinedPreview' || subTab === 'customerMapping') {
        setSubTab('files');
      }
    } else if (!selectedFileId || !files.some((f) => f.id === selectedFileId)) {
      setSelectedFileId(files[0].id);
    }
  }, [files, selectedFileId, subTab]);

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

  useEffect(() => {
    if (subTab !== 'filePreview' && subTab !== 'combinedPreview') return;
    if (files.length === 0 || isInspecting) return;

    const mode: 'file' | 'combined' = subTab === 'filePreview' ? 'file' : 'combined';
    const targetId = mode === 'file' ? activePreviewFile?.id : undefined;
    if (mode === 'file' && !targetId) return;

    onRequestPreview({
      mode,
      fileId: targetId,
      start: (previewPage - 1) * previewPageSize,
      count: previewPageSize,
      search: debouncedSearch,
    });
  }, [
    subTab,
    readyFilesSig,
    isInspecting,
    activePreviewFile?.id,
    previewPage,
    previewPageSize,
    debouncedSearch,
    applyRules,
    overrideCount,
    wrapupMappedCount,
    onRequestPreview,
    files.length,
  ]);

  // Fetch Customer Mapping page whenever pagination, search, sort, or sheet tab changes
  useEffect(() => {
    if (subTab !== 'customerMapping') return;
    if (!customerMappingStats || isBuildingCustomerMapping) return;

    const sheetCount = Math.max(
      1,
      Math.ceil(customerMappingStats.totalCustomers / 900_000)
    );
    const effectiveSheet = cmActiveSheet > sheetCount ? 0 : cmActiveSheet;
    if (effectiveSheet !== cmActiveSheet) {
      setCmActiveSheet(0);
      setCmPage(1);
      return;
    }

    onRequestCustomerMappingPage({
      start: (cmPage - 1) * cmPageSize,
      count: cmPageSize,
      search: cmDebouncedSearch,
      sortBy: cmSortBy,
      sortDir: cmSortDir,
      sheetIndex: effectiveSheet,
      categoryFilter: cmCategoryFilter,
      leadSourceFilter: cmLeadSourceFilter,
    });
  }, [
    subTab,
    customerMappingStats,
    isBuildingCustomerMapping,
    cmPage,
    cmPageSize,
    cmDebouncedSearch,
    cmSortBy,
    cmSortDir,
    cmActiveSheet,
    cmCategoryFilter,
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
      allMatch: inspected.length > 0 && mismatched.length === 0,
    };
  }, [files]);

  // Identify Universal Date, Date, and Hour column indices in errorHeaders
  const keyCols = useMemo(() => {
    let dtIdx = -1;
    let dateIdx = -1;
    let hourIdx = -1;
    errorHeaders.forEach((h, idx) => {
      const k = normalizeHeaderKey(h);
      if (
        dtIdx === -1 &&
        (k === 'universaldatetime' ||
          k === 'universaldate' ||
          (k.includes('universal') && (k.includes('date') || k.includes('time'))))
      ) {
        dtIdx = idx;
      } else if (dateIdx === -1 && (k === 'date' || k === 'calldate' || k === 'recorddate')) {
        dateIdx = idx;
      } else if (hourIdx === -1 && (k === 'hour' || k === 'hr' || k === 'callhour')) {
        hourIdx = idx;
      }
    });
    return { dtIdx, dateIdx, hourIdx };
  }, [errorHeaders]);

  const filteredErrors = useMemo(() => {
    if (issueFilter === 'all') return errorRows;
    return errorRows.filter((row) => {
      if (issueFilter === 'date') return row.mismatchType === 'date' || row.mismatchType === 'both';
      if (issueFilter === 'hour') return row.mismatchType === 'hour' || row.mismatchType === 'both';
      return row.mismatchType === 'type';
    });
  }, [errorRows, issueFilter]);

  const allVisibleSelected =
    filteredErrors.length > 0 &&
    filteredErrors.every((r) => selectedErrorKeys.has(r.key));

  const toggleSelectAllErrors = () => {
    if (allVisibleSelected) {
      setSelectedErrorKeys(new Set());
    } else {
      setSelectedErrorKeys(new Set(filteredErrors.map((r) => r.key)));
    }
  };

  const toggleRowKey = (key: string) => {
    setSelectedErrorKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) next.delete(key);
      else next.add(key);
      return next;
    });
  };

  const getEffectiveValue = (row: CombinedErrorRow, colIdx: number): string => {
    const ov = overrides[row.key];
    if (ov && ov[colIdx] !== undefined) return ov[colIdx];
    return row.data[colIdx] ?? '';
  };

  const handleBulkFixUseUniversalDate = () => {
    if (keyCols.dtIdx < 0 || keyCols.dateIdx < 0) return;
    const updates: { rowKey: string; colIndex: number; value: string }[] = [];
    for (const row of filteredErrors) {
      if (!selectedErrorKeys.has(row.key)) continue;
      const dtRaw = getEffectiveValue(row, keyCols.dtIdx);
      const hint = errorColumns[keyCols.dtIdx]?.dateOrderHint || 'DMY';
      const dtDate = extractDateOnly(dtRaw, hint);
      if (dtDate) {
        updates.push({ rowKey: row.key, colIndex: keyCols.dateIdx, value: dtDate });
      }
    }
    if (updates.length > 0) {
      onBulkUpdateOverrides(updates);
    }
  };

  const handleBulkFixUseUniversalHour = () => {
    if (keyCols.dtIdx < 0 || keyCols.hourIdx < 0) return;
    const updates: { rowKey: string; colIndex: number; value: string }[] = [];
    for (const row of filteredErrors) {
      if (!selectedErrorKeys.has(row.key)) continue;
      const dtRaw = getEffectiveValue(row, keyCols.dtIdx);
      const hint = errorColumns[keyCols.dtIdx]?.dateOrderHint || 'DMY';
      const dtHour = extractHourFromDateTime(dtRaw, hint);
      if (dtHour !== null) {
        updates.push({ rowKey: row.key, colIndex: keyCols.hourIdx, value: String(dtHour) });
      }
    }
    if (updates.length > 0) {
      onBulkUpdateOverrides(updates);
    }
  };

  const handleFormatChange = (next: ExportFormat) => {
    setFormat(next);
    const base = fileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'combined_organized';
    setFileName(`${base}.${next}`);
  };

  const handleCmFormatChange = (next: ExportFormat) => {
    setCmFormat(next);
    const base = cmFileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'customer_mapping_data';
    setCmFileName(`${base}.${next}`);
  };

  const handleDropUpload = async (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDraggingUpload(false);
    if (isCombining || isScanningErrors) return;
    const extracted = await extractDroppedSpreadsheetFiles(e.dataTransfer);
    if (extracted.length > 0) {
      onAddFiles(extracted);
    }
  };

  const handleOpenFilePreview = (id: string) => {
    setSelectedFileId(id);
    setPreviewPage(1);
    setPreviewSearch('');
    setDebouncedSearch('');
    setShowSchemaDetails(true);
    setSubTab('filePreview');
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

  const handleOpenErrorsTab = () => {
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
    cmCategoryFilter !== 'all' ||
    cmLeadSourceFilter !== 'all' ||
    cmDebouncedSearch.trim() !== '';
  const cmIsSliceActive = cmHasFilter || cmActiveSheet >= 1;
  const cmEffectiveExportCount = cmIsSliceActive
    ? customerMappingTotalFiltered
    : cmTotalCustomers;
  const cmSheetCount = customerMappingStats
    ? Math.max(1, Math.ceil(cmTotalCustomers / CUSTOMER_MAPPING_SHEET_SIZE))
    : 0;
  const cmExportSheetCount = Math.max(
    1,
    Math.ceil(cmEffectiveExportCount / CUSTOMER_MAPPING_SHEET_SIZE)
  );
  const cmFilterLabelParts = useMemo(() => {
    const parts: string[] = [];
    if (cmCategoryFilter !== 'all') {
      const catOpt = CATEGORY_OPTIONS.find((o) => o.key === cmCategoryFilter);
      parts.push(catOpt ? catOpt.label : cmCategoryFilter);
    }
    if (cmLeadSourceFilter !== 'all') {
      const lsOpt = LEAD_SOURCE_FILTER_OPTIONS.find((o) => o.key === cmLeadSourceFilter);
      parts.push(lsOpt ? lsOpt.label : cmLeadSourceFilter);
    }
    if (cmDebouncedSearch.trim()) {
      parts.push(`"${cmDebouncedSearch.trim()}"`);
    }
    if (cmActiveSheet >= 1) {
      parts.push(`Sheet${cmActiveSheet}`);
    }
    return parts;
  }, [cmCategoryFilter, cmLeadSourceFilter, cmDebouncedSearch, cmActiveSheet]);
  const cmFilterFileSuffix = useMemo(() => {
    const slug = (s: string) =>
      s
        .replace(/[^a-zA-Z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '')
        .slice(0, 32);
    const parts: string[] = [];
    if (cmCategoryFilter !== 'all') {
      parts.push(cmCategoryFilter === '__empty__' ? 'Uncategorized' : slug(cmCategoryFilter));
    }
    if (cmLeadSourceFilter !== 'all') {
      parts.push(
        cmLeadSourceFilter === 'notFound'
          ? 'Created0'
          : cmLeadSourceFilter === 'allCityCold'
            ? 'AllCityCold'
            : cmLeadSourceFilter === 'mainCohort'
              ? 'MainCohort'
              : slug(cmLeadSourceFilter)
      );
    }
    if (cmDebouncedSearch.trim()) {
      parts.push(slug(cmDebouncedSearch.trim()));
    }
    if (cmActiveSheet >= 1) {
      parts.push(`Sheet${cmActiveSheet}`);
    }
    return parts.filter(Boolean).join('_');
  }, [cmCategoryFilter, cmLeadSourceFilter, cmDebouncedSearch, cmActiveSheet]);
  const willSplitXlsx = format === 'xlsx' && totalRows > 1_000_000;
  const willSplitCmXlsx = cmFormat === 'xlsx' && cmEffectiveExportCount > CUSTOMER_MAPPING_SHEET_SIZE;
  const totalPreviewPages = Math.max(1, Math.ceil(previewData.totalFiltered / previewPageSize));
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
            onAddFiles(e.target.files);
            e.target.value = '';
          }
        }}
        className="hidden"
      />
      {/* Hidden Extra File Folder picker (always mounted for both Files & Customer Mapping tabs) */}
      <input
        ref={refFolderInputRef}
        type="file"
        multiple
        webkitdirectory=""
        className="hidden"
        onChange={(e) => {
          if (e.target.files?.length && onSelectReferenceFolder) {
            onSelectReferenceFolder(e.target.files);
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
            <span>Files &amp; Folder</span>
            <span className="font-mono text-[11px] tabular-nums text-[#64748b]">
              {files.length}
            </span>
          </button>

          <button
            type="button"
            disabled={files.length === 0}
            onClick={() => {
              if (activePreviewFile) {
                handleOpenFilePreview(activePreviewFile.id);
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
            <span>Combined Preview</span>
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
            {customerMappingStats && (
              <span className="font-mono text-[11px] tabular-nums text-[#15803d]">
                {customerMappingStats.totalCustomers.toLocaleString()}
              </span>
            )}
          </button>

          <button
            type="button"
            onClick={handleOpenErrorsTab}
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
            <span>Errors Only</span>
            {hasScannedErrors && (
              <span
                className={`font-mono text-[11px] tabular-nums ${
                  totalErrors > 0 ? 'text-[#d97706] font-bold' : 'text-[#15803d]'
                }`}
              >
                {totalErrors.toLocaleString()}
              </span>
            )}
          </button>
        </nav>

        {/* Right Context Actions */}
        <div className="flex items-center gap-2.5 py-2 shrink-0">
          {files.length > 0 && (
            <span className="hidden xl:inline font-mono text-xs tabular-nums text-[#64748b]">
              {totalRows.toLocaleString()} rows · {formatBytes(totalSize)}
            </span>
          )}

          {files.length > 0 && (
            <button
              type="button"
              disabled={isCombining || isScanningErrors}
              onClick={() => inputRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white transition-colors disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
              title="Upload additional files or folders to the queue"
            >
              <Upload className="h-3.5 w-3.5" />
              <span>Upload More Files</span>
            </button>
          )}

          {files.length > 0 && onOpenWrapupMapping && (
            <button
              type="button"
              disabled={isInspecting || isCombining}
              onClick={onOpenWrapupMapping}
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md border transition-colors cursor-pointer whitespace-nowrap shrink-0 disabled:opacity-50 ${
                wrapupMappedCount > 0
                  ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d] hover:bg-[#dcfce7]'
                  : 'border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f8fafc]'
              }`}
            >
              <Tag className="h-3.5 w-3.5 text-[#15803d]" />
              <span>Wrap-up Unique</span>
              {wrapupMappedCount > 0 && (
                <span className="font-mono tabular-nums">({wrapupMappedCount})</span>
              )}
            </button>
          )}

          {files.length > 0 && (
            <button
              type="button"
              disabled={isCombining || isScanningErrors}
              onClick={() => {
                onClearAll();
                setSelectedErrorKeys(new Set());
                setSubTab('files');
              }}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border border-[#cbd5e1] bg-white hover:bg-[#fef2f2] hover:border-[#fecaca] hover:text-[#dc2626] text-[#475569] disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0 transition-colors"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Clear All
            </button>
          )}
        </div>
      </div>

      {/* Main Content Viewport */}
      <div className="flex-1 w-full overflow-auto min-h-0">
        {subTab === 'files' ? (
          <div className="w-full px-6 py-5 space-y-4">
            {/* Empty-State Dropzone (when files are loaded, Upload More Files sits right beside the queue header & top bar) */}
            {files.length === 0 && (
              <div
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
                className={`w-full rounded-xl border px-8 py-12 transition-colors ${
                  isDraggingUpload
                    ? 'border-[#15803d] bg-[#ecfdf5] ring-2 ring-[#15803d]/15'
                    : 'border-[#cbd5e1] border-dashed bg-white'
                }`}
              >
                <div className="max-w-xl mx-auto flex flex-col items-center text-center gap-4">
                  <div className="flex h-12 w-12 items-center justify-center rounded-xl bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0]">
                    <FolderOpen className="h-6 w-6" />
                  </div>
                  <div className="space-y-1">
                    <h2 className="text-base font-bold tracking-tight text-[#0f172a]">
                      Files &amp; Folder
                    </h2>
                  </div>
                  <div className="flex flex-wrap items-center justify-center gap-2.5">
                    <button
                      type="button"
                      disabled={isCombining || isScanningErrors}
                      onClick={() => inputRef.current?.click()}
                      className="inline-flex items-center gap-2 px-5 py-2.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors disabled:opacity-50 cursor-pointer whitespace-nowrap"
                    >
                      <Upload className="h-4 w-4" />
                      Upload Files
                    </button>
                    <button
                      type="button"
                      disabled={isCombining || isScanningErrors || isExportingCustomerMapping}
                      onClick={() => refFolderInputRef.current?.click()}
                      title="Select folder (e.g. Telesales_Lead) to auto-pick Main Cohort.xlsx and Extra_File\All City Cold.csv"
                      className="inline-flex items-center gap-2 px-5 py-2.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors disabled:opacity-50 cursor-pointer whitespace-nowrap"
                    >
                      <FolderOpen className="h-4 w-4 text-[#15803d]" />
                      Extra File Folder Select
                    </button>
                  </div>
                </div>
              </div>
            )}

            {/* Extra File Folder Bar (always available so user can pick or inspect auto-selected files) */}
            <div className="w-full flex flex-wrap items-center justify-between gap-2 rounded-lg border border-[#bbf7d0] bg-[#f0fdf4] px-4 py-2 text-xs">
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1.5 min-w-0">
                <button
                  type="button"
                  disabled={isCombining || isScanningErrors || isExportingCustomerMapping}
                  onClick={() => refFolderInputRef.current?.click()}
                  title="Select folder (e.g. Telesales_Lead) to auto-pick Main Cohort.xlsx and Extra_File\All City Cold.csv"
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#0f172a] hover:bg-[#1e293b] px-2.5 py-1 text-[11px] font-semibold text-white cursor-pointer whitespace-nowrap disabled:opacity-50 shrink-0"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  Extra File Folder Select
                </button>
                {extraFolderName && (
                  <span
                    className="inline-flex items-center gap-1 rounded bg-white border border-[#bbf7d0] px-2 py-0.5 font-mono text-[11px] text-[#14532d]"
                    title={`Selected folder: ${extraFolderName}`}
                  >
                    <Link2 className="h-3 w-3 text-[#15803d] shrink-0" />
                    {extraFolderName}
                  </span>
                )}
                {(
                  [
                    { role: 'mainCohort' as ReferenceFileRole, label: 'Main Cohort' },
                    { role: 'allCityCold' as ReferenceFileRole, label: 'All City Cold' },
                  ] as const
                ).map((item) => {
                  const meta = effectiveRefs[item.role];
                  const loading = effectiveRefLoading[item.role];
                  const relPath = extraFolderPaths?.[item.role];
                  if (!meta && !loading) return null;
                  return (
                    <span
                      key={item.role}
                      title={relPath || meta?.fileName}
                      className="inline-flex items-center gap-1.5 font-mono text-[11px] text-[#0f172a]"
                    >
                      <span className="font-sans font-semibold text-[#14532d]">
                        {item.label}:
                      </span>
                      {loading ? (
                        <span className="inline-flex items-center gap-1 text-[#15803d]">
                          <Loader2 className="h-3 w-3 animate-spin" />
                          Loading…
                        </span>
                      ) : meta ? (
                        <span className="tabular-nums">
                          {meta.fileName} ({meta.uniqueMsisdns.toLocaleString()})
                          {item.role === 'allCityCold' && allCityColdFixed && (
                            <Lock className="inline h-2.5 w-2.5 ml-1 text-[#15803d]" />
                          )}
                        </span>
                      ) : null}
                    </span>
                  );
                })}
                {!effectiveRefs.mainCohort &&
                  !effectiveRefs.allCityCold &&
                  !effectiveRefLoading.mainCohort &&
                  !effectiveRefLoading.allCityCold && (
                    <span className="text-[11px] text-[#475569]">
                      Auto-selects Main Cohort.xlsx &amp; Extra_File\All City Cold.csv from the chosen folder
                    </span>
                  )}
              </div>
              {onOpenLeadStatusMapping && (
                <button
                  type="button"
                  onClick={onOpenLeadStatusMapping}
                  className={`inline-flex items-center gap-1 rounded-md border px-2 py-0.5 text-[11px] font-semibold cursor-pointer whitespace-nowrap ${
                    effectiveUnmatchedLeadCount > 0
                      ? 'border-[#fcd34d] bg-[#fffbeb] text-[#92400e]'
                      : 'border-[#bbf7d0] bg-white text-[#15803d]'
                  }`}
                >
                  <Tag className="h-3 w-3" />
                  Lead_Status Map
                  {effectiveUnmatchedLeadCount > 0 ? ` (${effectiveUnmatchedLeadCount})` : ''}
                </button>
              )}
            </div>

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

            {/* Unified 15-Column Verification Summary */}
            {formatSummary.inspectedCount > 0 && (
              <div
                className={`w-full flex flex-wrap items-center justify-between gap-3 rounded-lg border px-4 py-2.5 text-xs ${
                  formatSummary.allMatch
                    ? 'border-[#bbf7d0] bg-white text-[#14532d]'
                    : 'border-[#fecaca] bg-[#fef2f2] text-[#991b1b]'
                }`}
              >
                <div className="flex items-center gap-2.5 font-medium">
                  {formatSummary.allMatch ? (
                    <>
                      <ShieldCheck className="h-4 w-4 text-[#15803d] shrink-0" />
                      <span>
                        All {formatSummary.inspectedCount} file
                        {formatSummary.inspectedCount === 1 ? '' : 's'} verified against the 15-column standard format.
                      </span>
                    </>
                  ) : (
                    <>
                      <ShieldAlert className="h-4 w-4 text-[#dc2626] shrink-0" />
                      <span>
                        {formatSummary.mismatchedCount} of {formatSummary.inspectedCount} file
                        {formatSummary.inspectedCount === 1 ? '' : 's'} differ from the 15-column standard format. Click any file to inspect.
                      </span>
                    </>
                  )}
                </div>
                <button
                  type="button"
                  onClick={handleOpenCombinedPreview}
                  className="inline-flex items-center gap-1.5 rounded-md border border-[#cbd5e1] bg-[#f8fafc] hover:bg-[#f1f5f9] px-3 py-1.5 text-xs font-semibold text-[#0f172a] cursor-pointer whitespace-nowrap"
                >
                  <Layers className="h-3.5 w-3.5 text-[#15803d]" />
                  Open Combined Preview
                </button>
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
                  <span className="text-[11px] font-semibold uppercase tracking-wider text-[#64748b]">
                    Combine Queue · {files.length} {files.length === 1 ? 'File' : 'Files'}
                  </span>
                  <div className="flex items-center gap-3">
                    <span className="font-mono text-[11px] tabular-nums text-[#64748b]">
                      {totalRows.toLocaleString()} total rows · {formatBytes(totalSize)}
                    </span>
                    <button
                      type="button"
                      disabled={isCombining || isScanningErrors}
                      onClick={() => inputRef.current?.click()}
                      className="inline-flex items-center gap-1.5 px-2.5 py-1 text-[11px] font-semibold rounded-md border border-[#15803d]/30 bg-[#ecfdf5] hover:bg-[#dcfce7] text-[#15803d] transition-colors disabled:opacity-50 cursor-pointer whitespace-nowrap shrink-0"
                    >
                      <Upload className="h-3 w-3" />
                      Add Files
                    </button>
                  </div>
                </div>
                <div className="overflow-x-auto">
                  <table className="w-full border-collapse text-left text-xs">
                    <thead className="bg-white border-b border-[#e2e8f0] text-[#64748b] text-[11px] uppercase tracking-wider">
                      <tr>
                        <th className="w-24 px-4 py-2.5 font-semibold">Order</th>
                        <th className="px-4 py-2.5 font-semibold">File Name</th>
                        <th className="w-16 px-4 py-2.5 font-semibold">Format</th>
                        <th className="w-28 px-4 py-2.5 font-semibold text-right">Rows</th>
                        <th className="w-24 px-4 py-2.5 font-semibold text-right">Size</th>
                        <th className="w-52 px-4 py-2.5 font-semibold">15-Col Schema</th>
                        <th className="w-28 px-4 py-2.5 font-semibold">Cross-File</th>
                        <th className="w-36 px-4 py-2.5 font-semibold">Read Status</th>
                        <th className="w-32 px-4 py-2.5 font-semibold text-right">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#f1f5f9]">
                      {files.map((item, idx) => {
                        const schema = getSchemaStatus(item);
                        const isDragTarget = dragOverFileId === item.id && draggedFileId !== item.id;
                        const fmt = item.formatReport;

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
                              isDragTarget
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
                            <td className="px-4 py-2">
                              <button
                                type="button"
                                onClick={() => handleOpenFilePreview(item.id)}
                                className="group flex items-center gap-2 min-w-0 text-left cursor-pointer"
                                title="Click to preview rows and inspect 15-column format"
                              >
                                <FileSpreadsheet className="h-4 w-4 text-[#15803d] shrink-0" />
                                <span className="font-semibold text-[#0f172a] group-hover:text-[#15803d] group-hover:underline truncate max-w-[340px]">
                                  {item.file.name}
                                </span>
                              </button>
                            </td>
                            <td className="px-4 py-2 font-mono text-[11px] font-semibold uppercase text-[#475569]">
                              {item.fileExt}
                            </td>
                            <td className="px-4 py-2 text-right font-mono tabular-nums text-[#0f172a]">
                              {item.rowCount !== undefined
                                ? item.rowCount.toLocaleString()
                                : '—'}
                            </td>
                            <td className="px-4 py-2 text-right font-mono tabular-nums text-[#64748b]">
                              {formatBytes(item.file.size)}
                            </td>
                            <td className="px-4 py-2">
                              {item.error ? (
                                <span
                                  className="text-[#dc2626] font-medium truncate block max-w-[180px]"
                                  title={item.error}
                                >
                                  {item.error}
                                </span>
                              ) : fmt ? (
                                <button
                                  type="button"
                                  onClick={() => handleOpenFilePreview(item.id)}
                                  className={`inline-flex items-center gap-1.5 text-xs font-semibold cursor-pointer hover:underline ${
                                    fmt.isMatch ? 'text-[#15803d]' : 'text-[#dc2626]'
                                  }`}
                                  title="Click to inspect 15-column format details"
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
                                </button>
                              ) : (
                                <span className="text-[#94a3b8]">Checking…</span>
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
                                  onClick={() => handleOpenFilePreview(item.id)}
                                  aria-label={`Preview ${item.file.name}`}
                                  title="Format check & preview"
                                  className="rounded p-1.5 text-[#15803d] hover:bg-[#ecfdf5] cursor-pointer"
                                >
                                  <Eye className="h-3.5 w-3.5" />
                                </button>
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
        ) : isPreviewTab ? (
          /* ORGANIZED FILE PREVIEW + 15-COLUMN VERIFICATION MATRIX OR COMBINED PREVIEW */
          <div className="w-full h-full flex flex-col min-h-0">
            {/* Clean Preview Toolbar */}
            <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 py-2.5 border-b border-[#e2e8f0] bg-white shrink-0">
              <div className="flex flex-wrap items-center gap-3">
                {subTab === 'filePreview' && activePreviewFile ? (
                  <>
                    <select
                      aria-label="Select file to preview"
                      value={activePreviewFile.id}
                      onChange={(e) => handleOpenFilePreview(e.target.value)}
                      className="max-w-[300px] rounded-lg border border-[#cbd5e1] bg-[#f8fafc] px-3 py-1.5 text-xs font-semibold text-[#0f172a] focus:border-[#15803d] focus:bg-white focus:outline-none cursor-pointer"
                    >
                      {files.map((f, i) => (
                        <option key={f.id} value={f.id}>
                          #{i + 1} · {f.file.name} ({(f.rowCount ?? 0).toLocaleString()} rows)
                        </option>
                      ))}
                    </select>

                    {activePreviewFile.formatReport && (
                      <button
                        type="button"
                        onClick={() => setShowSchemaDetails((v) => !v)}
                        className={`inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold cursor-pointer transition-colors ${
                          activePreviewFile.formatReport.isMatch
                            ? 'border-[#bbf7d0] bg-[#ecfdf5] text-[#15803d] hover:bg-[#dcfce7]'
                            : 'border-[#fecaca] bg-[#fef2f2] text-[#b91c1c] hover:bg-[#fee2e2]'
                        }`}
                      >
                        {activePreviewFile.formatReport.isMatch ? (
                          <ShieldCheck className="h-3.5 w-3.5 shrink-0" />
                        ) : (
                          <ShieldAlert className="h-3.5 w-3.5 shrink-0" />
                        )}
                        <span>
                          {activePreviewFile.formatReport.isMatch
                            ? '15/15 Format Verified'
                            : `Format Mismatch (${activePreviewFile.formatReport.matchedCount}/15)`}
                        </span>
                        {showSchemaDetails ? (
                          <ChevronUp className="h-3.5 w-3.5 opacity-75" />
                        ) : (
                          <ChevronDown className="h-3.5 w-3.5 opacity-75" />
                        )}
                      </button>
                    )}
                  </>
                ) : (
                  <div className="flex flex-wrap items-center gap-3">
                    <span className="inline-flex items-center gap-1.5 text-xs font-bold text-[#0f172a]">
                      <Layers className="h-4 w-4 text-[#15803d]" />
                      Combined Dataset
                    </span>
                    <span className="text-[#cbd5e1]">·</span>
                    <span className="font-mono text-xs tabular-nums text-[#475569]">
                      {files.length} {files.length === 1 ? 'file' : 'files'} ·{' '}
                      {previewData.totalRows.toLocaleString()} rows
                    </span>
                    {formatSummary.inspectedCount > 0 && (
                      <>
                        <span className="text-[#cbd5e1]">·</span>
                        <span
                          className={`inline-flex items-center gap-1 text-xs font-semibold ${
                            formatSummary.allMatch ? 'text-[#15803d]' : 'text-[#d97706]'
                          }`}
                        >
                          {formatSummary.allMatch
                            ? 'Schema Verified'
                            : `${formatSummary.mismatchedCount} mismatch`}
                        </span>
                      </>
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
                  {previewData.totalFiltered.toLocaleString()} rows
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

            {/* Organized 15-Column Schema Matrix (Structured Hairline Grid) */}
            {subTab === 'filePreview' && activePreviewFile?.formatReport && showSchemaDetails && (
              <div className="w-full border-b border-[#e2e8f0] bg-[#f8fafc] px-6 py-3 shrink-0 space-y-2.5">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2 text-xs font-semibold text-[#0f172a]">
                    {activePreviewFile.formatReport.isMatch ? (
                      <ShieldCheck className="h-4 w-4 text-[#15803d]" />
                    ) : (
                      <ShieldAlert className="h-4 w-4 text-[#dc2626]" />
                    )}
                    <span>
                      {activePreviewFile.formatReport.isMatch
                        ? '15-Column Standard Schema Verified'
                        : `Schema Differences Detected (${activePreviewFile.formatReport.matchedCount}/15 Matched)`}
                    </span>
                  </div>
                  <button
                    type="button"
                    onClick={() => setShowSchemaDetails(false)}
                    className="text-xs font-medium text-[#64748b] hover:text-[#0f172a] cursor-pointer"
                  >
                    Collapse matrix
                  </button>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 rounded-lg border border-[#e2e8f0] bg-white overflow-hidden">
                  {activePreviewFile.formatReport.columnChecks.map((chk, idx) => {
                    const isOk = chk.status === 'match';
                    const isMissing = chk.status === 'missing';
                    return (
                      <div
                        key={chk.expectedKey}
                        title={chk.detail || `${chk.expectedName} (${chk.expectedTypeLabel})`}
                        className={`px-3 py-2 text-[11px] border-b border-r border-[#f1f5f9] ${
                          isOk
                            ? 'bg-white'
                            : isMissing
                              ? 'bg-[#fef2f2]'
                              : 'bg-[#fffbeb]'
                        }`}
                      >
                        <div className="flex items-center justify-between gap-1.5">
                          <span className="font-semibold text-[#0f172a] truncate">
                            <span className="font-mono text-[10px] text-[#94a3b8] mr-1">
                              {String(idx + 1).padStart(2, '0')}
                            </span>
                            {chk.expectedName}
                          </span>
                          {isOk ? (
                            <CheckCircle2 className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                          ) : (
                            <AlertTriangle
                              className={`h-3.5 w-3.5 shrink-0 ${
                                isMissing ? 'text-[#dc2626]' : 'text-[#d97706]'
                              }`}
                            />
                          )}
                        </div>
                        <div className="mt-1 flex items-center justify-between gap-1 font-mono text-[10px]">
                          <span className="text-[#64748b]">req: {chk.expectedTypeLabel}</span>
                          <span
                            className={`font-semibold ${
                              isOk
                                ? 'text-[#15803d]'
                                : isMissing
                                  ? 'text-[#dc2626]'
                                  : 'text-[#b45309]'
                            }`}
                          >
                            {chk.detectedTypeLabel}
                          </span>
                        </div>
                      </div>
                    );
                  })}
                </div>

                {activePreviewFile.formatReport.extraColumns.length > 0 && (
                  <div className="text-xs text-[#92400e] flex items-center gap-2">
                    <AlertTriangle className="h-3.5 w-3.5 text-[#d97706] shrink-0" />
                    <span>
                      Extra columns ignored during combine:{' '}
                      <span className="font-mono font-semibold">
                        {activePreviewFile.formatReport.extraColumns.join(', ')}
                      </span>
                    </span>
                  </div>
                )}
              </div>
            )}

            {/* Streaming Paginated Preview Data Grid */}
            <div className="flex-1 w-full overflow-auto bg-white">
              {previewData.rows.length === 0 && !isLoadingPreview ? (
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
                      <th className="sticky left-0 z-30 w-16 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-mono font-semibold text-right">
                        #
                      </th>
                      {subTab === 'combinedPreview' && (
                        <th className="sticky left-16 z-30 w-52 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-semibold whitespace-nowrap">
                          Source File
                        </th>
                      )}
                      {previewData.headers.map((h, colIdx) => (
                        <th
                          key={`${h}-${colIdx}`}
                          className="border-r border-[#e2e8f0] px-2.5 py-2 font-semibold whitespace-nowrap"
                        >
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    {previewData.rows.map((row) => (
                      <tr
                        key={`${row.fileId}:${row.rowIndex}:${row.globalIndex}`}
                        className="hover:bg-[#f8fafc]"
                      >
                        <td className="sticky left-0 z-10 bg-white border-r border-[#e2e8f0] px-3 py-2 font-mono text-[11px] tabular-nums text-[#64748b] text-right">
                          {(row.globalIndex + 1).toLocaleString()}
                        </td>
                        {subTab === 'combinedPreview' && (
                          <td className="sticky left-16 z-10 bg-white border-r border-[#e2e8f0] px-3 py-2">
                            <div className="flex items-center gap-2 max-w-[200px]">
                              <span className="font-mono text-[11px] font-semibold text-[#64748b] tabular-nums shrink-0">
                                #{row.fileOrder}
                              </span>
                              <span className="truncate font-medium text-[#0f172a]" title={row.fileName}>
                                {row.fileName}
                              </span>
                            </div>
                          </td>
                        )}
                        {row.cells.map((cell, cIdx) => {
                          const isErr = cell.status === 'error';
                          const isAutoFixed = Boolean(cell.autoFixedFrom);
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
                              className={`border-r border-[#f1f5f9] px-3 py-2 font-mono text-[12px] whitespace-nowrap ${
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
        ) : subTab === 'customerMapping' ? (
          /* CUSTOMER MAPPING DATA VIEW */
          <div className="w-full h-full flex flex-col min-h-0">
            {/* Top Analytics & Pagination Bar */}
            <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 py-2.5 border-b border-[#e2e8f0] bg-white shrink-0">
              <div className="flex flex-wrap items-center gap-4">
                <button
                  type="button"
                  disabled={files.length === 0 || isBuildingCustomerMapping || isInspecting}
                  onClick={() => {
                    setCmPage(1);
                    onBuildCustomerMapping();
                  }}
                  className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg transition-colors disabled:opacity-50 cursor-pointer whitespace-nowrap ${
                    customerMappingStale && customerMappingStats
                      ? 'bg-[#d97706] hover:bg-[#b45309] text-white'
                      : 'bg-[#0f172a] hover:bg-[#1e293b] text-white'
                  }`}
                >
                  <RefreshCw
                    className={`h-3.5 w-3.5 ${isBuildingCustomerMapping ? 'animate-spin' : ''}`}
                  />
                  {isBuildingCustomerMapping
                    ? 'Calculating…'
                    : customerMappingStale && customerMappingStats
                      ? 'Recalculate (Updated)'
                      : 'Recalculate'}
                </button>

                {customerMappingStats && (
                  <div className="flex flex-wrap items-center divide-x divide-[#e2e8f0] text-xs">
                    <div className="pr-3.5">
                      <span className="text-[#64748b] mr-1.5">Customers</span>
                      <strong className="font-mono tabular-nums text-[#0f172a]">
                        {customerMappingStats.totalCustomers.toLocaleString()}
                      </strong>
                    </div>
                    <div className="px-3.5">
                      <span className="text-[#64748b] mr-1.5">Dialed</span>
                      <strong className="font-mono tabular-nums text-[#0f172a]">
                        {customerMappingStats.totalDialed.toLocaleString()}
                      </strong>
                    </div>
                    <div className="px-3.5">
                      <span className="text-[#64748b] mr-1.5">Ans</span>
                      <strong className="font-mono tabular-nums text-[#15803d]">
                        {customerMappingStats.totalAnswered.toLocaleString()}
                      </strong>
                    </div>
                    <div className="px-3.5">
                      <span className="text-[#64748b] mr-1.5">DND</span>
                      <strong className="font-mono tabular-nums text-[#dc2626]">
                        {customerMappingStats.dndCount.toLocaleString()}
                      </strong>
                    </div>
                    {customerMappingDurationMs !== null && !isBuildingCustomerMapping && (
                      <div className="pl-3.5 inline-flex items-center gap-1 font-mono tabular-nums text-[#475569]">
                        <Clock className="h-3 w-3 text-[#64748b]" />
                        {formatDuration(customerMappingDurationMs)}
                      </div>
                    )}
                  </div>
                )}

                <div className="relative">
                  <Search className="h-3.5 w-3.5 text-[#94a3b8] absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={cmSearch}
                    onChange={(e) => {
                      setCmSearch(e.target.value);
                      setCmPage(1);
                    }}
                    placeholder="Search MSISDN / DND / Status…"
                    className="w-48 sm:w-56 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white pl-8 pr-7 py-1.5 text-xs text-[#0f172a] placeholder-[#94a3b8] focus:border-[#15803d] focus:outline-none"
                  />
                  {cmSearch && (
                    <button
                      type="button"
                      onClick={() => {
                        setCmSearch('');
                        setCmPage(1);
                      }}
                      aria-label="Clear customer search"
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-[#94a3b8] hover:text-[#0f172a] cursor-pointer"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>
              </div>

              {/* Pagination Controls */}
              <div className="flex flex-wrap items-center gap-2.5 text-xs">
                {isLoadingCustomerMappingPage && (
                  <span className="inline-flex items-center gap-1 text-[#15803d] font-medium">
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    Loading…
                  </span>
                )}

                <span className="font-mono tabular-nums text-[#64748b]">
                  {customerMappingTotalFiltered.toLocaleString()} rows
                </span>

                <select
                  aria-label="Customer rows per page"
                  value={cmPageSize}
                  onChange={(e) => {
                    setCmPageSize(Number(e.target.value) as 50 | 100);
                    setCmPage(1);
                  }}
                  className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 font-mono text-xs text-[#0f172a] cursor-pointer"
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
                    className="inline-flex items-center gap-1 font-mono px-1"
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

            {/* 3 Reference Files Strip + Auto Folder Selection + Lead_Status Mapping */}
            <div className="w-full px-6 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0 space-y-2">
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
              <input
                ref={mainCohortInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f && onUploadReferenceFile) onUploadReferenceFile('mainCohort', f);
                  e.target.value = '';
                }}
              />
              <input
                ref={allCityColdInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f && onUploadReferenceFile) onUploadReferenceFile('allCityCold', f);
                  e.target.value = '';
                }}
              />
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex flex-wrap items-center gap-2 text-xs">
                  <span className="inline-flex items-center gap-1.5 font-semibold text-[#0f172a]">
                    <Link2 className="h-3.5 w-3.5 text-[#15803d]" />
                    Extra Files (2):
                  </span>
                  <button
                    type="button"
                    disabled={isExportingCustomerMapping}
                    onClick={() => refFolderInputRef.current?.click()}
                    title="Select folder (e.g. Telesales_Lead) to auto-pick Main Cohort.xlsx and Extra_File\All City Cold.csv"
                    className="inline-flex items-center gap-1.5 rounded-md bg-[#0f172a] hover:bg-[#1e293b] px-2.5 py-1 text-[11px] font-semibold text-white cursor-pointer whitespace-nowrap disabled:opacity-50"
                  >
                    <FolderOpen className="h-3.5 w-3.5" />
                    Extra File Folder Select
                  </button>
                  {extraFolderName && (
                    <span
                      className="inline-flex items-center gap-1 rounded border border-[#cbd5e1] bg-white px-2 py-0.5 font-mono text-[10px] text-[#334155]"
                      title={`Selected folder: ${extraFolderName}`}
                    >
                      {extraFolderName}
                    </span>
                  )}
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  {onOpenLeadStatusMapping && (
                    <button
                      type="button"
                      onClick={onOpenLeadStatusMapping}
                      className={`inline-flex items-center gap-1.5 rounded-md border px-2.5 py-1 text-[11px] font-semibold cursor-pointer whitespace-nowrap transition-colors ${
                        effectiveUnmatchedLeadCount > 0
                          ? 'border-[#fcd34d] bg-[#fffbeb] text-[#92400e] hover:bg-[#fef3c7]'
                          : 'border-[#bbf7d0] bg-[#ecfdf5] text-[#15803d] hover:bg-[#dcfce7]'
                      }`}
                    >
                      {effectiveUnmatchedLeadCount > 0 ? (
                        <AlertTriangle className="h-3.5 w-3.5 text-[#d97706]" />
                      ) : (
                        <Tag className="h-3.5 w-3.5" />
                      )}
                      Lead_Status Map
                      {effectiveUnmatchedLeadCount > 0
                        ? ` (${effectiveUnmatchedLeadCount} unmatched)`
                        : uniqueLeadStatusCount > 0
                          ? ` (${uniqueLeadStatusCount} matched)`
                          : ''}
                    </button>
                  )}
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 gap-2">
                {(
                  [
                    {
                      role: 'mainCohort' as ReferenceFileRole,
                      label: 'Main Cohort.xlsx',
                      hint: 'Lifetime_Placed → Order_Count, TS_Placed → TS_Order, Status',
                      matched: customerMappingStats?.mainCohortMatchedCount,
                      inputRef: mainCohortInputRef,
                      isFixed: false,
                    },
                    {
                      role: 'allCityCold' as ReferenceFileRole,
                      label: 'All City Cold.csv',
                      hint: 'Lead_Source (1st priority, AQN mapped, Fixed)',
                      matched: customerMappingStats?.allCityColdMatchedCount,
                      inputRef: allCityColdInputRef,
                      isFixed: allCityColdFixed,
                    },
                  ] as const
                ).map((slot) => {
                  const meta = effectiveRefs[slot.role];
                  const loading = effectiveRefLoading[slot.role];
                  const prog = referenceProgress?.[slot.role];
                  const errMsg = effectiveRefErrors[slot.role];
                  return (
                    <div
                      key={slot.role}
                      className={`flex items-center justify-between gap-2 rounded-lg border px-3 py-1.5 text-xs ${
                        meta
                          ? slot.role === 'allCityCold' && slot.isFixed
                            ? 'border-[#86efac] bg-[#f0fdf4]'
                            : 'border-[#cbd5e1] bg-white'
                          : 'border-dashed border-[#cbd5e1] bg-white/70'
                      }`}
                    >
                      <div className="min-w-0 flex-1">
                        <div className="flex items-center gap-1.5">
                          <span className="font-semibold text-[#0f172a] truncate">
                            {slot.label}
                          </span>
                          {slot.role === 'allCityCold' && onToggleAllCityColdFixed && (
                            <button
                              type="button"
                              onClick={onToggleAllCityColdFixed}
                              title={
                                allCityColdFixed
                                  ? 'Fixed: folder re-selection will keep this file'
                                  : 'Unlocked: folder selection can replace this file'
                              }
                              className={`inline-flex items-center gap-0.5 rounded px-1.5 py-0.5 text-[10px] font-semibold cursor-pointer ${
                                allCityColdFixed
                                  ? 'bg-[#dcfce7] text-[#15803d]'
                                  : 'bg-[#f1f5f9] text-[#64748b]'
                              }`}
                            >
                              {allCityColdFixed ? (
                                <Lock className="h-2.5 w-2.5" />
                              ) : (
                                <Unlock className="h-2.5 w-2.5" />
                              )}
                              {allCityColdFixed ? 'Fixed' : 'Auto'}
                            </button>
                          )}
                        </div>
                        {loading ? (
                          <div className="flex items-center gap-1.5 text-[11px] font-mono text-[#15803d]">
                            <Loader2 className="h-3 w-3 animate-spin shrink-0" />
                            <span>
                              Loading{prog ? ` ${prog.percent}% (${prog.rowsLoaded.toLocaleString()})` : '…'}
                            </span>
                          </div>
                        ) : meta ? (
                          <div className="truncate font-mono text-[10px] text-[#475569] tabular-nums" title={extraFolderPaths?.[slot.role] || meta.fileName}>
                            <span className="text-[#15803d] font-semibold">{meta.fileName}</span>
                            {' · '}
                            {meta.uniqueMsisdns.toLocaleString()} MSISDNs
                            {slot.matched !== undefined && (
                              <span className="text-[#0369a1] font-semibold">
                                {' · '}Match {slot.matched.toLocaleString()}
                              </span>
                            )}
                          </div>
                        ) : (
                          <div className="truncate text-[10px] text-[#94a3b8]">{slot.hint}</div>
                        )}
                        {errMsg && (
                          <div className="truncate text-[10px] font-medium text-[#dc2626]" title={errMsg}>
                            {errMsg}
                          </div>
                        )}
                      </div>
                      <div className="flex items-center gap-1 shrink-0">
                        <button
                          type="button"
                          disabled={loading || isExportingCustomerMapping}
                          onClick={() => slot.inputRef.current?.click()}
                          className="rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-2 py-0.5 text-[10px] font-semibold text-[#334155] disabled:opacity-50 cursor-pointer"
                        >
                          {meta ? 'Replace' : 'Pick'}
                        </button>
                        {meta && (onClearReferenceFile || slot.role === 'ordered') && (
                          <button
                            type="button"
                            disabled={loading || isExportingCustomerMapping}
                            onClick={() => {
                              if (onClearReferenceFile) onClearReferenceFile(slot.role);
                              else if (slot.role === 'ordered' && onClearOrderedCustomer) {
                                onClearOrderedCustomer();
                              }
                            }}
                            aria-label={`Remove ${slot.label}`}
                            className="rounded p-0.5 text-[#dc2626] hover:bg-[#fef2f2] disabled:opacity-50 cursor-pointer"
                          >
                            <X className="h-3 w-3" />
                          </button>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Category Tabs Bar */}
            {customerMappingStats?.categoryCounts && (
              <div className="w-full flex flex-wrap items-center gap-1.5 px-6 py-2 border-b border-[#e2e8f0] bg-white shrink-0">
                <span className="text-[11px] font-semibold text-[#64748b] mr-1">
                  Category:
                </span>
                {CATEGORY_OPTIONS.map((opt) => {
                  const cnt = customerMappingStats.categoryCounts?.[opt.key] ?? 0;
                  const isActive = cmCategoryFilter === opt.key;
                  const isRegularPoor = opt.key === 'regular_lead_but_too_much_poor_connected';
                  const isColdPoor = opt.key === 'cold_lead_but_too_much_poor_connected';
                  const isSuper = opt.key === 'super_connected_customer';
                  const activeCls = isRegularPoor
                    ? 'bg-[#b45309] text-white'
                    : isColdPoor
                      ? 'bg-[#0369a1] text-white'
                      : isSuper
                        ? 'bg-[#15803d] text-white'
                        : 'bg-[#0f172a] text-white';

                  return (
                    <button
                      key={opt.key}
                      type="button"
                      onClick={() => {
                        setCmCategoryFilter(opt.key);
                        setCmPage(1);
                      }}
                      className={`px-2.5 py-1 rounded-md text-[11px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                        isActive
                          ? activeCls
                          : 'bg-[#f1f5f9] text-[#475569] hover:text-[#0f172a] hover:bg-[#e2e8f0]'
                      }`}
                    >
                      {opt.label}{' '}
                      <span className={`font-mono tabular-nums ${isActive ? 'opacity-90' : 'text-[#64748b]'}`}>
                        ({cnt.toLocaleString()})
                      </span>
                    </button>
                  );
                })}
              </div>
            )}

            {customerMappingStats?.leadSourceCounts && (
              <div className="w-full flex flex-wrap items-center gap-1.5 px-6 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0">
                <span className="text-[11px] font-semibold text-[#64748b] mr-1">
                  Final_Lead_Mapping:
                </span>
                {LEAD_SOURCE_FILTER_OPTIONS.map((opt) => {
                  const cnt = customerMappingStats.leadSourceCounts?.[opt.key] ?? 0;
                  const isActive = cmLeadSourceFilter === opt.key;
                  const activeCls =
                    opt.key === 'allCityCold'
                      ? 'bg-[#0369a1] text-white'
                      : opt.key === 'mainCohort'
                        ? 'bg-[#15803d] text-white'
                        : opt.key === 'notFound'
                          ? 'bg-[#dc2626] text-white'
                          : 'bg-[#0f172a] text-white';

                  return (
                    <button
                      key={opt.key}
                      type="button"
                      onClick={() => {
                        setCmLeadSourceFilter(opt.key);
                        setCmPage(1);
                      }}
                      className={`px-2.5 py-1 rounded-md text-[11px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                        isActive
                          ? activeCls
                          : 'bg-white border border-[#e2e8f0] text-[#475569] hover:text-[#0f172a] hover:bg-[#f1f5f9]'
                      }`}
                    >
                      {opt.label}{' '}
                      <span className={`font-mono tabular-nums ${isActive ? 'opacity-90' : 'text-[#64748b]'}`}>
                        ({cnt.toLocaleString()})
                      </span>
                    </button>
                  );
                })}
              </div>
            )}

            {customerMappingStats && cmSheetCount > 1 && (
              <div className="w-full flex flex-wrap items-center gap-1.5 px-6 py-2 border-b border-[#e2e8f0] bg-white shrink-0">
                <span className="text-[11px] font-semibold text-[#64748b] mr-1">
                  Excel Splits (900k / tab):
                </span>
                <button
                  type="button"
                  onClick={() => {
                    setCmActiveSheet(0);
                    setCmPage(1);
                  }}
                  className={`px-2.5 py-1 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                    cmActiveSheet === 0
                      ? 'bg-[#15803d] text-white'
                      : 'bg-[#f1f5f9] text-[#475569] hover:text-[#0f172a]'
                  }`}
                >
                  All ({cmTotalCustomers.toLocaleString()})
                </button>
                {Array.from({ length: cmSheetCount }, (_, i) => {
                  const sheetNum = i + 1;
                  const sheetRowsCount = Math.min(
                    CUSTOMER_MAPPING_SHEET_SIZE,
                    Math.max(0, cmTotalCustomers - i * CUSTOMER_MAPPING_SHEET_SIZE)
                  );
                  return (
                    <button
                      key={sheetNum}
                      type="button"
                      onClick={() => {
                        setCmActiveSheet(sheetNum);
                        setCmPage(1);
                      }}
                      className={`px-2.5 py-1 rounded-md text-xs font-mono transition-colors cursor-pointer ${
                        cmActiveSheet === sheetNum
                          ? 'bg-[#15803d] text-white font-semibold'
                          : 'bg-[#f1f5f9] text-[#334155] hover:bg-[#e2e8f0]'
                      }`}
                    >
                      Sheet{sheetNum} ({sheetRowsCount.toLocaleString()})
                    </button>
                  );
                })}
              </div>
            )}

            {customerMappingStats && cmIsSliceActive && (
              <div className="w-full flex flex-wrap items-center justify-between gap-2 px-6 py-1.5 border-b border-[#bbf7d0] bg-[#f0fdf4] text-[11px] shrink-0">
                <div className="flex flex-wrap items-center gap-1.5 text-[#14532d]">
                  <span className="font-semibold">Active preview:</span>
                  {cmFilterLabelParts.map((label, i) => (
                    <span
                      key={i}
                      className="rounded border border-[#86efac] bg-white px-2 py-0.5 font-semibold text-[#15803d]"
                    >
                      {label}
                    </span>
                  ))}
                  <span className="font-mono tabular-nums font-bold text-[#0f172a] ml-1">
                    {isLoadingCustomerMappingPage
                      ? 'Filtering…'
                      : `${customerMappingTotalFiltered.toLocaleString()} rows`}
                  </span>
                </div>
                <button
                  type="button"
                  onClick={() => {
                    setCmCategoryFilter('all');
                    setCmLeadSourceFilter('all');
                    setCmSearch('');
                    setCmDebouncedSearch('');
                    setCmActiveSheet(0);
                    setCmPage(1);
                  }}
                  className="inline-flex items-center gap-1 rounded border border-[#cbd5e1] bg-white hover:bg-[#f8fafc] px-2 py-0.5 text-[11px] font-semibold text-[#334155] cursor-pointer"
                >
                  <X className="h-3 w-3" />
                  Reset filters
                </button>
              </div>
            )}

            {isBuildingCustomerMapping && customerMappingProgress && (
              <div className="w-full px-6 py-3 border-b border-[#e2e8f0] bg-white shrink-0">
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
                  <div className="flex items-center gap-2 font-semibold text-[#0f172a]">
                    <Loader2 className="h-3.5 w-3.5 text-[#15803d] animate-spin shrink-0" />
                    <span>{customerMappingProgress.phase}</span>
                  </div>
                  <div className="flex items-center gap-3 font-mono tabular-nums">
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
                      <th className="sticky left-0 z-30 w-14 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-mono font-semibold text-right">
                        #
                      </th>
                      {CUSTOMER_MAPPING_HEADERS.map((header) => {
                        const sortKeyMap: Partial<Record<string, CustomerMappingSortField>> = {
                          MSISDN: 'msisdn',
                          Dialed: 'dialed',
                          Ans: 'ans',
                          Ans_Ratio: 'ansRatio',
                          'Final Call Status': 'finalCallStatus',
                          Order_Count: 'orderCount',
                          TS_Order: 'tsOrder',
                          Category: 'category',
                          Final_DND_Status: 'finalDndStatus',
                          Final_Lead_Mapping: 'finalLeadMapping',
                        };
                        const sortField = sortKeyMap[header];
                        const isStickyMsisdn = header === 'MSISDN';
                        const isNumeric =
                          header !== 'MSISDN' &&
                          header !== 'Time_Period' &&
                          header !== 'Final Call Status' &&
                          header !== 'Customer_Status_Details' &&
                          header !== 'Category' &&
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
                        row.timePeriod === 'Never_Answer' ||
                        row.timePeriod.endsWith('_times_dialed_but_not_answered');

                      return (
                        <tr key={row.msisdn} className="hover:bg-[#f8fafc]">
                          <td className="sticky left-0 z-10 bg-white border-r border-[#e2e8f0] px-3 py-2 font-mono text-[11px] tabular-nums text-[#64748b] text-right">
                            {rowNum.toLocaleString()}
                          </td>
                          <td className="sticky left-14 z-10 bg-white border-r border-[#e2e8f0] px-3 py-2 font-mono font-semibold text-[#0f172a] whitespace-nowrap">
                            {row.msisdn}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#0f172a]">
                            {row.dialed.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right font-semibold text-[#15803d]">
                            {row.ans.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]">
                            {row.s30.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]">
                            {row.s30Plus.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]">
                            {row.s45Plus.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]">
                            {row.s80Plus.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#475569]">
                            {row.midnight.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#475569]">
                            {row.earlyMorning.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#475569]">
                            {row.morning.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#475569]">
                            {row.noon.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#475569]">
                            {row.afternoon.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#475569]">
                            {row.evening.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#475569]">
                            {row.night.toLocaleString()}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-mono text-[12px] whitespace-nowrap ${
                              isUnansweredPeriod ? 'text-[#92400e]' : 'text-[#0f172a]'
                            }`}
                          >
                            {row.timePeriod}
                          </td>
                          <td
                            title={`${(row.ansRatio * 100).toFixed(2)}%`}
                            className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right font-semibold text-[#0f172a]"
                          >
                            {row.ansRatio.toFixed(4)}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-mono text-[12px] font-semibold whitespace-nowrap ${
                              row.finalCallStatus === 'No Ans' ? 'text-[#64748b]' : 'text-[#15803d]'
                            }`}
                          >
                            {row.finalCallStatus}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#0f172a]">
                            {row.orderCount || <span className="text-[#cbd5e1]">—</span>}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#0f172a]">
                            {row.tsOrder || <span className="text-[#cbd5e1]">—</span>}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono text-[12px] whitespace-nowrap text-[#334155]">
                            {row.customerStatusDetails || <span className="text-[#cbd5e1]">—</span>}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-mono text-[11px] whitespace-nowrap ${
                              row.category === 'regular_lead_but_too_much_poor_connected'
                                ? 'bg-[#fffbeb] text-[#92400e] font-semibold'
                                : row.category === 'cold_lead_but_too_much_poor_connected'
                                  ? 'bg-[#f0f9ff] text-[#0369a1] font-semibold'
                                  : row.category === 'super_connected_customer'
                                    ? 'bg-[#f0fdf4] text-[#15803d] font-semibold'
                                    : row.category === 'avg_connected_customer'
                                      ? 'text-[#475569] font-medium'
                                      : 'text-[#cbd5e1]'
                            }`}
                          >
                            {row.category || '—'}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]">
                            {row.notRequiredNow.toLocaleString()}
                          </td>
                          <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]">
                            {row.disconnectedCall.toLocaleString()}
                          </td>
                          <td
                            title={`${(row.notRequiredNowRatio * 100).toFixed(2)}%`}
                            className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]"
                          >
                            {row.notRequiredNowRatio.toFixed(4)}
                          </td>
                          <td
                            title={`${(row.disconnectedCallRatio * 100).toFixed(2)}%`}
                            className="border-r border-[#f1f5f9] px-3 py-2 font-mono tabular-nums text-right text-[#334155]"
                          >
                            {row.disconnectedCallRatio.toFixed(4)}
                          </td>
                          <td
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-mono text-[12px] whitespace-nowrap ${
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
                            className={`border-r border-[#f1f5f9] px-3 py-2 font-mono text-[12px] whitespace-nowrap ${
                              row.finalLeadSourceOrigin === 'allCityCold'
                                ? 'bg-[#f0f9ff] text-[#0369a1] font-semibold'
                                : row.finalLeadSourceOrigin === 'mainCohort'
                                  ? 'bg-[#f0fdf4] text-[#15803d] font-semibold'
                                  : 'bg-[#fef2f2] text-[#dc2626] font-medium'
                            }`}
                            title={
                              row.finalLeadSourceOrigin === 'allCityCold'
                                ? 'Source: All City Cold (Lead_Source)'
                                : row.finalLeadSourceOrigin === 'mainCohort'
                                  ? 'Source: Main Cohort (Customer_Status_Details)'
                                  : 'Not matched in All City Cold or Main Cohort (Created=0)'
                            }
                          >
                            {row.finalLeadMapping || 'Created=0'}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        ) : (
          /* ERRORS ONLY VIEW */
          <div className="w-full h-full flex flex-col min-h-0">
            <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 py-2.5 border-b border-[#e2e8f0] bg-white shrink-0">
              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  disabled={files.length === 0 || isScanningErrors || isInspecting}
                  onClick={onScanErrors}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white disabled:opacity-50 cursor-pointer whitespace-nowrap"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${isScanningErrors ? 'animate-spin' : ''}`} />
                  {isScanningErrors ? 'Scanning…' : 'Scan Errors'}
                </button>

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

                {selectedErrorKeys.size > 0 && (
                  <>
                    <span className="text-xs font-mono tabular-nums text-[#475569] pl-1">
                      {selectedErrorKeys.size} selected
                    </span>
                    {keyCols.dtIdx >= 0 && keyCols.dateIdx >= 0 && (
                      <button
                        type="button"
                        onClick={handleBulkFixUseUniversalDate}
                        className="px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap"
                      >
                        Fix: Use Universal Date
                      </button>
                    )}
                    {keyCols.dtIdx >= 0 && keyCols.hourIdx >= 0 && (
                      <button
                        type="button"
                        onClick={handleBulkFixUseUniversalHour}
                        className="px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#15803d] bg-[#ecfdf5] hover:bg-[#dcfce7] text-[#15803d] cursor-pointer whitespace-nowrap"
                      >
                        Fix: Use Universal Hour
                      </button>
                    )}
                  </>
                )}
              </div>

              <div className="flex items-center gap-3 text-xs">
                {overrideCount > 0 && (
                  <>
                    <span className="font-mono tabular-nums text-[#15803d] font-semibold">
                      {overrideCount} row{overrideCount === 1 ? '' : 's'} edited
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
                {hasScannedErrors && errorScanDurationMs !== null && !isScanningErrors && (
                  <span className="inline-flex items-center gap-1 font-mono tabular-nums text-[#475569]">
                    <Clock className="h-3 w-3 text-[#64748b]" />
                    {formatDuration(errorScanDurationMs)}
                  </span>
                )}
              </div>
            </div>

            {isScanningErrors && errorScanProgress && (
              <div className="w-full px-6 py-3 border-b border-[#e2e8f0] bg-white shrink-0">
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
                  <div className="flex items-center gap-2 font-semibold text-[#0f172a]">
                    <Loader2 className="h-3.5 w-3.5 text-[#d97706] animate-spin shrink-0" />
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
                      {errorScanProgress.errorsFound.toLocaleString()} errors
                    </span>
                    <LiveElapsedTimer startedAt={errorScanProgress.startedAt} />
                    <span className="font-bold text-[#b45309]">
                      {errorScanProgress.percent}%
                    </span>
                  </div>
                </div>
                <div className="h-2 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
                  <div
                    className="h-full bg-[#d97706] transition-all duration-150"
                    style={{ width: `${Math.max(3, errorScanProgress.percent)}%` }}
                  />
                </div>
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
              ) : !hasScannedErrors && !isScanningErrors ? (
                <div className="h-full flex flex-col items-center justify-center p-12 gap-3 text-center">
                  <p className="text-sm text-[#475569]">
                    Click Scan Errors to validate date, hour, and format consistency across all queued files.
                  </p>
                  <button
                    type="button"
                    onClick={onScanErrors}
                    className="px-4 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer"
                  >
                    Scan Errors
                  </button>
                </div>
              ) : filteredErrors.length === 0 && !isScanningErrors ? (
                <div className="h-full flex flex-col items-center justify-center p-12 gap-2 text-[#15803d]">
                  <CheckCircle2 className="h-8 w-8" />
                  <p className="text-sm font-semibold">No validation errors found</p>
                </div>
              ) : (
                <table className="w-max min-w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 z-20 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                    <tr>
                      <th className="sticky left-0 z-30 w-10 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 text-center">
                        <input
                          type="checkbox"
                          checked={allVisibleSelected}
                          onChange={toggleSelectAllErrors}
                          aria-label="Select all error rows"
                          className="h-3.5 w-3.5 accent-[#15803d] cursor-pointer"
                        />
                      </th>
                      <th className="sticky left-10 z-30 w-56 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-semibold">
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
                      const isSelected = selectedErrorKeys.has(row.key);
                      const rowOv = overrides[row.key];
                      const currentOrder = fileOrderMap.get(row.fileId) ?? row.fileOrder;

                      return (
                        <tr
                          key={row.key}
                          className={isSelected ? 'bg-[#f0fdf4]' : 'hover:bg-[#f8fafc]'}
                        >
                          <td
                            className={`sticky left-0 z-10 border-r border-[#e2e8f0] px-3 py-1.5 text-center ${
                              isSelected ? 'bg-[#f0fdf4]' : 'bg-white'
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={isSelected}
                              onChange={() => toggleRowKey(row.key)}
                              aria-label={`Select row ${row.rowIndex + 1} from ${row.fileName}`}
                              className="h-3.5 w-3.5 accent-[#15803d] cursor-pointer"
                            />
                          </td>
                          <td
                            className={`sticky left-10 z-10 border-r border-[#e2e8f0] px-3 py-1.5 ${
                              isSelected ? 'bg-[#f0fdf4]' : 'bg-white'
                            }`}
                          >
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
      {subTab === 'customerMapping' ? (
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

          {isExportingCustomerMapping && customerMappingExportProgress && (
            <div
              role="status"
              aria-live="polite"
              className="rounded-lg border border-[#bbf7d0] bg-[#f0fdf4] px-3.5 py-2.5"
            >
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
                <div className="flex items-center gap-2 font-semibold text-[#0f172a] min-w-0">
                  <Loader2 className="h-3.5 w-3.5 text-[#15803d] animate-spin shrink-0" />
                  <span className="truncate">{customerMappingExportProgress.phase}</span>
                </div>
                <div className="flex items-center gap-3 font-mono tabular-nums shrink-0">
                  {customerMappingExportProgress.totalRows !== undefined && (
                    <span className="text-[#475569]">
                      {(customerMappingExportProgress.rowsDone ?? 0).toLocaleString()} /{' '}
                      {customerMappingExportProgress.totalRows.toLocaleString()} rows
                    </span>
                  )}
                  <LiveElapsedTimer startedAt={customerMappingExportProgress.startedAt} />
                  <span className="font-bold text-[#15803d] text-sm">
                    {customerMappingExportProgress.percent}%
                  </span>
                </div>
              </div>
              <div className="h-2 w-full rounded-full bg-[#dcfce7] overflow-hidden">
                <div
                  className="h-full bg-[#15803d] transition-all duration-150 ease-out rounded-full"
                  style={{
                    width: `${Math.min(100, Math.max(3, customerMappingExportProgress.percent))}%`,
                  }}
                />
              </div>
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
                placeholder="customer_mapping_data.csv"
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
              {cmIsSliceActive && (
                <button
                  type="button"
                  disabled={
                    !customerMappingStats || isBuildingCustomerMapping || isExportingCustomerMapping
                  }
                  onClick={() =>
                    onExportCustomerMapping({
                      format: cmFormat,
                      fileName: cmFileName.trim() || `customer_mapping_data.${cmFormat}`,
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
                  (cmIsSliceActive && customerMappingTotalFiltered === 0)
                }
                onClick={() => {
                  const base =
                    cmFileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'customer_mapping_data';
                  const targetName =
                    cmIsSliceActive && cmFilterFileSuffix
                      ? `${base}_${cmFilterFileSuffix}.${cmFormat}`
                      : `${base}.${cmFormat}`;
                  onExportCustomerMapping({
                    format: cmFormat,
                    fileName: targetName,
                    includeBom: cmIncludeBom,
                    sheetIndex: cmActiveSheet >= 1 ? cmActiveSheet : undefined,
                    search: cmDebouncedSearch,
                    sortBy: cmSortBy,
                    sortDir: cmSortDir,
                    categoryFilter: cmCategoryFilter,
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
                    {cmIsSliceActive
                      ? cmFormat === 'xlsx' && cmExportSheetCount > 1
                        ? `Download Preview (${cmEffectiveExportCount.toLocaleString()} · ${cmExportSheetCount} Sheets)`
                        : `Download Preview (${cmEffectiveExportCount.toLocaleString()})`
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

          {isCombining && combineProgress && (
            <div
              role="status"
              aria-live="polite"
              className="rounded-lg border border-[#bbf7d0] bg-[#f0fdf4] px-3.5 py-2.5"
            >
              <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
                <div className="flex items-center gap-2 font-semibold text-[#0f172a] min-w-0">
                  <Loader2 className="h-3.5 w-3.5 text-[#15803d] animate-spin shrink-0" />
                  <span className="truncate">{combineProgress.phase}</span>
                </div>
                <div className="flex items-center gap-3 font-mono tabular-nums shrink-0">
                  <span className="text-[#64748b]">
                    Files: {combineProgress.fileIndex}/{combineProgress.totalFiles}
                  </span>
                  <span className="text-[#475569]">
                    {combineProgress.rowsCombined.toLocaleString()} rows
                  </span>
                  <LiveElapsedTimer startedAt={combineProgress.startedAt} />
                  <span className="font-bold text-[#15803d] text-sm">
                    {combineProgress.percent}%
                  </span>
                </div>
              </div>
              <div className="h-2 w-full rounded-full bg-[#dcfce7] overflow-hidden">
                <div
                  className="h-full bg-[#15803d] transition-all duration-150 ease-out rounded-full"
                  style={{
                    width: `${Math.min(100, Math.max(3, combineProgress.percent))}%`,
                  }}
                />
              </div>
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
                onChange={(e) => setFileName(e.target.value)}
                placeholder="Output filename"
                className="w-52 sm:w-60 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white px-3 py-1.5 text-xs font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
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
                disabled={files.length === 0 || isInspecting || isCombining}
                onClick={handleOpenCombinedPreview}
                className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f8fafc] text-[#0f172a] transition-colors disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
              >
                <Eye className="h-3.5 w-3.5 text-[#15803d]" />
                Preview Combined
              </button>

              <button
                type="button"
                disabled={files.length === 0 || isCombining || isInspecting || isScanningErrors}
                onClick={() =>
                  onCombine({
                    format,
                    fileName: fileName.trim() || `combined_organized.${format}`,
                    includeBom,
                    applyRules,
                  })
                }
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
