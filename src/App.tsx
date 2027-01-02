/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { lazy, Suspense, useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { AlertTriangle, CalendarRange, Check, FileSpreadsheet, Layers, Loader2, RotateCcw } from 'lucide-react';
import type {
  CombineAllProgressState,
  CombineProgressState,
  CombinerPreviewState,
  CustomerMappingExportProgressState,
  CustomerMappingProgressState,
  CustomerMappingSortField,
  ErrorScanProgressState,
  InspectBatchProgressState,
  StagedFileInput,
} from './components/CombinerView';
import { DropzoneView } from './components/DropzoneView';
import { FilePreviewModal } from './components/FilePreviewModal';
import type { PreviewRowItem } from './components/PreviewTable';
import type {
  OrganizerCohortRole,
  OrganizerExportBannerInfo,
  OrganizerFolderScanStatus,
  OrganizerSubTab,
} from './components/OrganizerWorkspace';
import {
  readSavedWrapupMapping,
  saveWrapupMapping,
} from './utils/wrapupStorage';
import {
  AllExportFileKey,
  AllExportPreviewData,
  AllExportProgressState,
  AppTab,
  ColumnConfig,
  CombinedAutoFixOptions,
  CombinedErrorRow,
  CombinerFileItem,
  CustomerMappingColumnFilters,
  CustomerMappingColUniqueEntry,
  CustomerMappingRecentRangeConfig,
  CustomerMappingRow,
  CustomerMappingSummaryStats,
  DatasetMeta,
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
} from './types/schema';
import {
  EXTRA_REQUIRED_FILE_SLOTS,
  EXTRA_REQUIRED_ROLE_LABELS,
  createReferenceRoleRecord,
  hasAnyReferenceFileLoaded,
} from './utils/customerMappingConstants';
import type {
  ExtraFolderPathsMap,
  LeadStatusMapping,
  ReferenceFileRole,
} from './utils/leadStatusMapping';
import { purgeLegacyStoredData } from './utils/orderedCustomerStorage';
import type { SingleErrorPreviewRow } from './components/ErrorRowsPreviewModal';
import {
  buildCustomRangeConfig,
  formatDuration,
  formatProgressPct,
  getUniqueExportName,
  normalizeHeaderKey,
  roundProgressPct,
  sanitizeExportBaseName,
  type CustomerMappingPeriodMode,
} from './utils/formatters';


const CombinerView = lazy(() =>
  import('./components/CombinerView').then((m) => ({ default: m.CombinerView }))
);
const OrganizerWorkspace = lazy(() =>
  import('./components/OrganizerWorkspace').then((m) => ({ default: m.OrganizerWorkspace }))
);
const ExportModal = lazy(() =>
  import('./components/ExportModal').then((m) => ({ default: m.ExportModal }))
);
const SheetPickerModal = lazy(() =>
  import('./components/SheetPickerModal').then((m) => ({ default: m.SheetPickerModal }))
);
const WrapupMappingModal = lazy(() =>
  import('./components/WrapupMappingModal').then((m) => ({ default: m.WrapupMappingModal }))
);
const LeadStatusMappingModal = lazy(() =>
  import('./components/LeadStatusMappingModal').then((m) => ({
    default: m.LeadStatusMappingModal,
  }))
);
const ErrorRowsPreviewModal = lazy(() =>
  import('./components/ErrorRowsPreviewModal').then((m) => ({ default: m.ErrorRowsPreviewModal }))
);
// Start loading the default landing tab immediately in parallel with app boot to avoid a Suspense waterfall
const loadTsCallDetailsCombineView = () =>
  import('./components/TsCallDetailsCombineView').then((m) => ({
    default: m.TsCallDetailsCombineView,
  }));
const tsCallCombineViewInitPromise = loadTsCallDetailsCombineView();
const TsCallDetailsCombineView = lazy(() => tsCallCombineViewInitPromise);

let saveFileModulePromise: Promise<typeof import('./utils/saveFile')> | null = null;
function triggerDownloadLazy(blob: Blob, fileName: string) {
  if (!saveFileModulePromise) {
    saveFileModulePromise = import('./utils/saveFile');
  }
  void saveFileModulePromise.then((m) => m.triggerBlobDownload(blob, fileName));
}

function revokePendingDownloadUrlsLazy() {
  if (!saveFileModulePromise) return;
  void saveFileModulePromise.then((m) => m.revokePendingDownloadUrls());
}

// Lazy-loaded combiner pool (loaded on demand when user interacts with files)

let combinerPoolModulePromise: Promise<typeof import('./utils/combinerPool')> | null = null;
function loadCombinerPool() {
  if (!combinerPoolModulePromise) {
    combinerPoolModulePromise = import('./utils/combinerPool');
  }
  return combinerPoolModulePromise;
}

let typeEngineModuleCache: typeof import('./utils/typeEngine') | null = null;
let typeEngineModulePromise: Promise<typeof import('./utils/typeEngine')> | null = null;
function loadTypeEngine() {
  if (typeEngineModuleCache) return Promise.resolve(typeEngineModuleCache);
  if (!typeEngineModulePromise) {
    typeEngineModulePromise = import('./utils/typeEngine').then((mod) => {
      typeEngineModuleCache = mod;
      return mod;
    });
  }
  return typeEngineModulePromise;
}

let instantExportModulePromise: Promise<typeof import('./utils/instantExport')> | null = null;
function loadInstantExport() {
  if (!instantExportModulePromise) {
    instantExportModulePromise = import('./utils/instantExport');
  }
  return instantExportModulePromise;
}

let organizerPrefetched = false;
function prefetchOrganizerChunks() {
  if (organizerPrefetched) return;
  organizerPrefetched = true;
  void import('./components/OrganizerWorkspace');
  void import('./components/SchemaPanel');
  void import('./components/PreviewTable');
  void loadTypeEngine();
}

let leadStatusModuleCache: typeof import('./utils/leadStatusMapping') | null = null;
let leadStatusModulePromise: Promise<typeof import('./utils/leadStatusMapping')> | null = null;
function loadLeadStatusMapping() {
  if (leadStatusModuleCache) return Promise.resolve(leadStatusModuleCache);
  if (!leadStatusModulePromise) {
    leadStatusModulePromise = import('./utils/leadStatusMapping').then((mod) => {
      leadStatusModuleCache = mod;
      return mod;
    });
  }
  return leadStatusModulePromise;
}

let combinerPrefetched = false;
function prefetchCombinerChunks() {
  if (combinerPrefetched) return;
  combinerPrefetched = true;
  void import('./components/CombinerView');
  void loadCombinerPool();
  void loadLeadStatusMapping();
}

async function computeCombinerColumnsSchema(
  files: CombinerFileItem[],
  applyRules: boolean,
  prevCols?: ColumnConfig[]
): Promise<ColumnConfig[]> {
  const te = typeEngineModuleCache ?? (await loadTypeEngine());
  let sampleRows: string[][] = [];
  let sampleHeaders: string[] = [];
  if (combinerPoolModulePromise && files.length > 0) {
    const pool = await combinerPoolModulePromise;
    const cached = pool.getCachedCombinerMeta(files[0].id);
    if (cached) {
      sampleRows = cached.sampleRows;
      sampleHeaders = cached.headers;
    }
  }
  const rawCollected: string[] = [];
  const seenKeys = new Set<string>();
  for (const f of files) {
    for (const h of f.headers ?? []) {
      const k = normalizeHeaderKey(h) || h.toLowerCase();
      if (!seenKeys.has(k)) {
        seenKeys.add(k);
        rawCollected.push(h);
      }
    }
  }
  if (rawCollected.length === 0) return [];

  const unifiedHeaders = te.canonicalizeUnifiedHeaders(rawCollected);
  const unifiedKeyMap = new Map<string, number>();
  unifiedHeaders.forEach((h, idx) => {
    te.registerUnifiedHeaderKey(unifiedKeyMap, h, idx);
  });

  let alignedSamples: string[][] = [];
  if (sampleRows.length > 0 && sampleHeaders.length > 0) {
    const toUnified = sampleHeaders.map(
      (h) => unifiedKeyMap.get(normalizeHeaderKey(h) || h.toLowerCase()) ?? -1
    );
    alignedSamples = sampleRows.map((r) => {
      const out = new Array<string>(unifiedHeaders.length).fill('');
      for (let c = 0; c < toUnified.length; c++) {
        const t = toUnified[c];
        if (t >= 0) out[t] = r[c] ?? '';
      }
      return out;
    });
  }

  return te.buildMergedUnifiedColumns(
    unifiedHeaders,
    alignedSamples,
    files[0]?.file.name,
    applyRules,
    prevCols
  );
}

interface CustomerMappingPageQueryState {
  count: number;
  search: string;
  sortBy: CustomerMappingSortField;
  sortDir: 'asc' | 'desc';
  sheetIndex?: number;
  leadSourceFilter?: string;
  columnFilters?: CustomerMappingColumnFilters;
}

function postCustomerMappingPageRequest(
  worker: Worker,
  requestId: number,
  qState: CustomerMappingPageQueryState,
  start = 0
) {
  worker.postMessage({
    type: 'GET_CUSTOMER_MAPPING_PAGE',
    requestId,
    start,
    count: qState.count,
    search: qState.search,
    sortBy: qState.sortBy,
    sortDir: qState.sortDir,
    sheetIndex: qState.sheetIndex ?? 0,
    leadSourceFilter: qState.leadSourceFilter ?? 'all',
    columnFilters: qState.columnFilters,
  });
}

function postPrecomputeAllExportArtifacts(
  worker: Worker | null,
  files: CombinerFileItem[],
  applyRules: boolean,
  overrides: RowOverrideMap,
  wrapupMap: WrapupMapping
) {
  if (!worker || files.length === 0) return;
  worker.postMessage({
    type: 'PRECOMPUTE_ALL_EXPORT_ARTIFACTS',
    files: files.map((it) => ({ id: it.id, file: it.file })),
    applyRules,
    overrides,
    wrapupMap,
  });
}

export default function App() {
  const workerRef = useRef<Worker | null>(null);
  const rawZipWorkerRef = useRef<Worker | null>(null);
  const pageReqIdRef = useRef(0);
  const sampleRowsRef = useRef<string[][]>([]);
  const singleFileRef = useRef<File | null>(null);
  const toastTimerRef = useRef<number | null>(null);

  const [activeTab, setActiveTab] = useState<AppTab>('tsCallCombine');
  const [tsCombineResetSignal, setTsCombineResetSignal] = useState(0);
  const [tsCombineHasWork, setTsCombineHasWork] = useState(false);
  const [switchedWithActiveWork, setSwitchedWithActiveWork] = useState(false);
  const [resetConfirmOpen, setResetConfirmOpen] = useState(false);
  const [referenceFilesRaw, setReferenceFilesRaw] = useState<Partial<Record<ReferenceFileRole, File>>>({});
  const [previewModalOpen, setPreviewModalOpen] = useState(false);
  const [previewTarget, setPreviewTarget] = useState<{ file: File | null; title: string; roleLabel?: string }>({
    file: null,
    title: '',
    roleLabel: undefined,
  });
  const handleOpenPreviewFile = useCallback((file: File, title: string, roleLabel?: string) => {
    setPreviewTarget({ file, title, roleLabel });
    setPreviewModalOpen(true);
  }, []);
  const [organizerSubTab, setOrganizerSubTab] = useState<OrganizerSubTab>('filesFolders');
  const [lastOrganizerExport, setLastOrganizerExport] =
    useState<OrganizerExportBannerInfo | null>(null);
  const [singleFileVersion, setSingleFileVersion] = useState(0);
  const [customerMappingSource, setCustomerMappingSource] = useState<
    'combiner' | 'organizer' | null
  >(null);
  const customerMappingSourceRef = useRef<'combiner' | 'organizer' | null>(null);
  customerMappingSourceRef.current = customerMappingSource;

  const [meta, setMeta] = useState<DatasetMeta | null>(null);
  const [columns, setColumns] = useState<ColumnConfig[]>([]);
  const [globalErrorHandling, setGlobalErrorHandling] =
    useState<ErrorHandlingStrategy>('keep');
  const [selectedColumnId, setSelectedColumnId] = useState<string | null>(null);

  // Instant paged preview state (only active 50/100 rows live on main thread)
  const [pageRows, setPageRows] = useState<PreviewRowItem[]>([]);
  const [totalFiltered, setTotalFiltered] = useState(0);
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState<number>(200);
  const [searchQuery, setSearchQuery] = useState('');
  const [errorsOnly, setErrorsOnly] = useState(false);
  const [singleColFilters, setSingleColFilters] = useState<Record<string, string[]>>({});
  const [singleColUniqueValues, setSingleColUniqueValues] = useState<
    Record<
      string,
      {
        loading: boolean;
        values: { value: string; count: number }[];
        totalUnique: number;
        truncated: boolean;
      }
    >
  >({});
  const singleColUniqueReqIdRef = useRef(0);
  const singleColUniqueReqMapRef = useRef<Map<number, string>>(new Map());
  const [openErrorsSignal, setOpenErrorsSignal] = useState(0);
  const [isLoadingPage, setIsLoadingPage] = useState(false);
  const [singleOverrides, setSingleOverrides] = useState<RowOverrideMap>({});
  const [exportToastState, setExportToastState] = useState<{
    phase: string;
    percent: number;
    done?: boolean;
  } | null>(null);
  const exportToastTimerRef = useRef<number | null>(null);

  const [isParsing, setIsParsing] = useState(false);
  const [parseProgress, setParseProgress] = useState<ParseProgress | null>(null);
  const [parseError, setParseError] = useState<string | null>(null);

  const [showSheetPicker, setShowSheetPicker] = useState(false);
  const [exportModalFormat, setExportModalFormat] = useState<ExportFormat | null>(null);
  const [isExporting, setIsExporting] = useState(false);
  const isExportingRef = useRef(false);
  isExportingRef.current = isExporting;
  const [exportProgress, setExportProgress] = useState<ParseProgress | null>(null);
  const [exportError, setExportError] = useState<{
    message: string;
    opts: { format: ExportFormat; fileName: string; includeBom: boolean };
  } | null>(null);
  const lastExportOptsRef = useRef<{
    format: ExportFormat;
    fileName: string;
    includeBom: boolean;
  } | null>(null);

  // Single-file background error row count & preview state
  const [singleErrorRowCount, setSingleErrorRowCount] = useState(0);
  const [initialSingleErrorCount, setInitialSingleErrorCount] = useState<number | null>(null);
  const initialSingleErrorCountRef = useRef<number | null>(null);
  initialSingleErrorCountRef.current = initialSingleErrorCount;
  const [singleErrorRowsScanned, setSingleErrorRowsScanned] = useState(0);
  const [singleErrorScanPct, setSingleErrorScanPct] = useState(0);
  const [isScanningSingleErrors, setIsScanningSingleErrors] = useState(false);
  const [hasScannedSingleErrors, setHasScannedSingleErrors] = useState(false);
  const [singleErrorPreviewRows, setSingleErrorPreviewRows] = useState<SingleErrorPreviewRow[]>([]);
  const [showSingleErrorPreviewModal, setShowSingleErrorPreviewModal] = useState(false);
  const [isFixingSingleErrors, setIsFixingSingleErrors] = useState(false);
  const singleErrorScanIdRef = useRef(0);
  const singleFixAllReqIdRef = useRef(0);
  const skipNextSingleErrorScanRef = useRef(false);

  // Combined Organized File tab state
  const [combinerFiles, setCombinerFiles] = useState<CombinerFileItem[]>([]);
  const [pendingRequiredFiles, setPendingRequiredFiles] = useState<
    Partial<Record<OrganizerCohortRole, StagedImportFile>>
  >({});
  const pendingRequiredFilesRef = useRef<
    Partial<Record<OrganizerCohortRole, StagedImportFile>>
  >(pendingRequiredFiles);
  pendingRequiredFilesRef.current = pendingRequiredFiles;
  const [pendingCallDetailsFiles, setPendingCallDetailsFiles] = useState<StagedImportFile[]>([]);
  const pendingCallDetailsFilesRef = useRef<StagedImportFile[]>(pendingCallDetailsFiles);
  pendingCallDetailsFilesRef.current = pendingCallDetailsFiles;
  const stagedIdCounterRef = useRef(0);
  const [inspectBatchProgress, setInspectBatchProgress] =
    useState<InspectBatchProgressState | null>(null);
  const [uploadCompleted, setUploadCompleted] = useState(false);
  const [organizerUploadTriggered, setOrganizerUploadTriggered] = useState(false);
  const [isCombiningAll, setIsCombiningAll] = useState(false);
  const [combineAllProgress, setCombineAllProgress] =
    useState<CombineAllProgressState | null>(null);
  const combineAllTokenRef = useRef(0);
  const combineAllWrapupWaiterRef = useRef<(() => void) | null>(null);
  const combineAllErrorWaiterRef = useRef<(() => void) | null>(null);
  const combineAllMappingWaiterRef = useRef<(() => void) | null>(null);
  const combineAllPreviewWaiterRef = useRef<(() => void) | null>(null);
  const combineAllPreviewRangeRef = useRef<{
    basePct: number;
    spanPct: number;
    startedAt: number;
    totalFiles: number;
    stageLabel: string;
  } | null>(null);
  const [combinerApplyRules, setCombinerApplyRules] = useState(true);
  const [combinerColumns, setCombinerColumns] = useState<ColumnConfig[]>([]);
  const [combinerSelectedColId, setCombinerSelectedColId] = useState<string | null>(null);
  const [combinerAutoFix, setCombinerAutoFix] = useState<CombinedAutoFixOptions>({
    fixDateFromUniversal: false,
    fixHourFromUniversal: false,
    fixTypeErrors: 'none',
  });

  const [errorRows, setErrorRows] = useState<CombinedErrorRow[]>([]);
  const [errorHeaders, setErrorHeaders] = useState<string[]>([]);
  const [errorColumns, setErrorColumns] = useState<ColumnConfig[]>([]);
  const [totalErrors, setTotalErrors] = useState(0);
  const totalErrorsRef = useRef(0);
  totalErrorsRef.current = totalErrors;
  const [initialCombinerErrorCount, setInitialCombinerErrorCount] = useState<number | null>(null);
  const initialCombinerErrorCountRef = useRef<number | null>(null);
  initialCombinerErrorCountRef.current = initialCombinerErrorCount;
  const [totalRowsScanned, setTotalRowsScanned] = useState(0);
  const [errorsCapped, setErrorsCapped] = useState(false);
  const [hasScannedErrors, setHasScannedErrors] = useState(false);
  const [isScanningErrors, setIsScanningErrors] = useState(false);
  const [errorScanProgress, setErrorScanProgress] =
    useState<ErrorScanProgressState | null>(null);
  const errorScanStartRef = useRef<number>(0);
  const [errorScanDurationMs, setErrorScanDurationMs] = useState<number | null>(null);
  const [errorFileSummaries, setErrorFileSummaries] = useState<ErrorFileSummary[]>([]);
  const [errorColumnSummaries, setErrorColumnSummaries] = useState<ErrorColumnSummary[]>([]);
  const [isFixingErrors, setIsFixingErrors] = useState(false);
  const [lastFixSummary, setLastFixSummary] = useState<FixAllSummary | null>(null);
  const [combinerOverrides, setCombinerOverrides] = useState<RowOverrideMap>({});
  const [combinerOverridesVersion, setCombinerOverridesVersion] = useState(0);

  const [isCombining, setIsCombining] = useState(false);
  const [combineProgress, setCombineProgress] =
    useState<CombineProgressState | null>(null);
  const combineStartRef = useRef<number>(0);
  const [combineError, setCombineError] = useState<string | null>(null);
  const combinerIdCounterRef = useRef(0);

  // Streaming Combiner Preview state (individual file, reference file, OR combined organized dataset)
  const combinerPreviewReqIdRef = useRef(0);
  const [combinerPreviewData, setCombinerPreviewData] = useState<CombinerPreviewState>({
    mode: 'combined',
    headers: [],
    rows: [],
    totalRows: 0,
    totalFiltered: 0,
    duplicatesRemoved: 0,
    minDate: null,
    maxDate: null,
  });
  const [isLoadingCombinerPreview, setIsLoadingCombinerPreview] = useState(false);
  const [combinePreviewProgress, setCombinePreviewProgress] = useState<{
    phase: string;
    percent: number;
  } | null>(null);
  const combinerColUniqueReqIdRef = useRef(0);
  const [combinerColUniqueValues, setCombinerColUniqueValues] = useState<
    Record<
      number,
      {
        values: Array<{ value: string; count: number }>;
        totalUnique: number;
        truncated: boolean;
        isLoading: boolean;
      }
    >
  >({});

  // Customer Mapping Data summary state (MSISDN grouped analytics)
  const customerMappingPageReqIdRef = useRef(0);
  const customerStatusLookupReqIdRef = useRef(0);
  const customerStatusLookupPendingRef = useRef<
    Map<
      number,
      (payload: {
        entries: Array<[number, string]>;
        allCityColdEntries?: Array<[number, string]>;
        allCityColdCount: number;
        mainCohortCount: number;
        sourceLabel: string;
      }) => void
    >
  >(new Map());
  const customerMappingQueryRef = useRef<{
    count: number;
    search: string;
    sortBy: CustomerMappingSortField;
    sortDir: 'asc' | 'desc';
    sheetIndex?: number;
    leadSourceFilter?: string;
    columnFilters?: CustomerMappingColumnFilters;
  }>({
    count: 50,
    search: '',
    sortBy: 'finalLeadMapping',
    sortDir: 'asc',
    sheetIndex: 0,
    leadSourceFilter: 'all',
    columnFilters: {},
  });
  const [customerMappingColUniqueValues, setCustomerMappingColUniqueValues] = useState<
    Record<string, CustomerMappingColUniqueEntry>
  >({});
  const [customerMappingStats, setCustomerMappingStats] =
    useState<CustomerMappingSummaryStats | null>(null);
  const [customerMappingRows, setCustomerMappingRows] = useState<CustomerMappingRow[]>([]);
  const [customerMappingTotalFiltered, setCustomerMappingTotalFiltered] = useState(0);
  const [customerMappingStale, setCustomerMappingStale] = useState(false);
  const [isBuildingCustomerMapping, setIsBuildingCustomerMapping] = useState(false);
  const [customerMappingProgress, setCustomerMappingProgress] =
    useState<CustomerMappingProgressState | null>(null);
  const customerMappingStartRef = useRef<number>(0);
  const [customerMappingDurationMs, setCustomerMappingDurationMs] = useState<number | null>(null);
  const [isLoadingCustomerMappingPage, setIsLoadingCustomerMappingPage] = useState(false);
  const [isExportingCustomerMapping, setIsExportingCustomerMapping] = useState(false);
  const [customerMappingExportProgress, setCustomerMappingExportProgress] =
    useState<CustomerMappingExportProgressState | null>(null);
  const [activeAllExportKey, setActiveAllExportKey] = useState<AllExportFileKey | null>(null);
  const [queuedAllExportKeys, setQueuedAllExportKeys] = useState<AllExportFileKey[]>([]);
  const activeAllExportKeyRef = useRef<AllExportFileKey | null>(null);
  const exportQueueRef = useRef<Array<{ key: AllExportFileKey; format: ExportFormat }>>([]);
  const startNextAllExportRef = useRef<() => void>(() => {});
  const [allExportProgress, setAllExportProgress] = useState<AllExportProgressState | null>(null);
  const [allExportError, setAllExportError] = useState<string | null>(null);
  const [allExportRowCounts, setAllExportRowCounts] = useState<
    Partial<Record<AllExportFileKey, number>>
  >({});
  const [rawZipExportStats, setRawZipExportStats] = useState<RawZipExportStats | null>(null);
  const [combinerResetVersion, setCombinerResetVersion] = useState(0);
  const [activeAllExportPreviewKey, setActiveAllExportPreviewKey] =
    useState<AllExportFileKey | null>(null);
  const [isLoadingAllExportPreview, setIsLoadingAllExportPreview] = useState(false);
  const [allExportPreview, setAllExportPreview] = useState<AllExportPreviewData | null>(null);
  const [orderedCustomerRef, setOrderedCustomerRef] =
    useState<OrderedCustomerRefMeta | null>(null);
  const [isLoadingOrderedCustomer, setIsLoadingOrderedCustomer] = useState(false);
  const [orderedCustomerError, setOrderedCustomerError] = useState<string | null>(null);

  // 5-File Reference Pipeline + Lead_Status Mapping
  const [referenceFiles, setReferenceFiles] = useState<ReferenceFilesMetaMap>(() =>
    createReferenceRoleRecord(null)
  );
  const [referenceLoading, setReferenceLoading] = useState<Record<ReferenceFileRole, boolean>>(() =>
    createReferenceRoleRecord(false)
  );
  const [referenceProgress, setReferenceProgress] = useState<
    Record<
      ReferenceFileRole,
      {
        percent: number;
        rowsLoaded: number;
        bytesRead?: number;
        totalBytes?: number;
        totalRows?: number;
        fileName?: string;
      } | null
    >
  >(() => createReferenceRoleRecord(null));
  const [referenceErrors, setReferenceErrors] = useState<
    Record<ReferenceFileRole, string | null>
  >(() => createReferenceRoleRecord(null));
  const [leadStatusMappingError, setLeadStatusMappingError] = useState<string | null>(null);
  const [allCityColdFixed, setAllCityColdFixed] = useState<boolean>(true);
  const [extraFolderName, setExtraFolderName] = useState<string | null>(null);
  const [extraFolderPaths, setExtraFolderPaths] = useState<ExtraFolderPathsMap>({});
  const [extraFolderStatus, setExtraFolderStatus] = useState<OrganizerFolderScanStatus | null>(null);
  const allCityColdFixedRef = useRef(allCityColdFixed);
  allCityColdFixedRef.current = allCityColdFixed;
  const referenceFilesRef = useRef(referenceFiles);
  referenceFilesRef.current = referenceFiles;

  // Period preset / Start Date / End Date range for the 3 date-range columns after Final_Lead_Mapping
  const [customerMappingDateRange, setCustomerMappingDateRange] = useState<{
    mode: CustomerMappingPeriodMode;
    startDate: string;
    endDate: string;
  }>({ mode: 'none', startDate: '', endDate: '' });
  const customerMappingDateRangeRef = useRef(customerMappingDateRange);
  customerMappingDateRangeRef.current = customerMappingDateRange;

  const [uniqueLeadStatuses, setUniqueLeadStatuses] = useState<UniqueLeadStatusItem[]>([]);
  const [customLeadStatusMap, setCustomLeadStatusMap] = useState<LeadStatusMapping>({});
  const customLeadStatusMapRef = useRef(customLeadStatusMap);
  customLeadStatusMapRef.current = customLeadStatusMap;
  const [showLeadStatusModal, setShowLeadStatusModal] = useState(false);

  const [leadStatusLoaded, setLeadStatusLoaded] = useState(
    () => leadStatusModuleCache !== null
  );

  useEffect(() => {
    if (uniqueLeadStatuses.length > 0 && !leadStatusModuleCache) {
      void loadLeadStatusMapping().then(() => setLeadStatusLoaded(true));
    }
  }, [uniqueLeadStatuses.length]);

  const unmatchedLeadStatusCount = useMemo(() => {
    const mod = leadStatusModuleCache;
    if (!mod || uniqueLeadStatuses.length === 0) return 0;
    let count = 0;
    for (let i = 0; i < uniqueLeadStatuses.length; i++) {
      if (mod.resolveLeadStatusGroup(uniqueLeadStatuses[i].value, customLeadStatusMap).group === null) {
        count++;
      }
    }
    return count;
  }, [uniqueLeadStatuses, customLeadStatusMap, leadStatusLoaded]);

  // Wrap-up Description unique values & shared persisted mapping state
  const hasSavedWrapupRef = useRef<boolean>(false);
  const userEditedWrapupRef = useRef<boolean>(false);
  const [wrapupMap, setWrapupMapState] = useState<WrapupMapping>(() => {
    const saved = readSavedWrapupMapping();
    if (saved !== null) {
      hasSavedWrapupRef.current = true;
      return saved;
    }
    return {};
  });
  const defaultWrapupLoadPromiseRef = useRef<Promise<void> | null>(null);
  const ensureDefaultWrapupMappingLoaded = useCallback(() => {
    if (hasSavedWrapupRef.current || userEditedWrapupRef.current) return Promise.resolve();
    if (!defaultWrapupLoadPromiseRef.current) {
      defaultWrapupLoadPromiseRef.current = import('./utils/defaultWrapupMapping')
        .then((mod) => {
          if (userEditedWrapupRef.current) return;
          setWrapupMapState((prev) =>
            Object.keys(prev).length === 0 ? { ...mod.DEFAULT_WRAPUP_MAPPING } : prev
          );
        })
        .catch(() => {
          defaultWrapupLoadPromiseRef.current = null;
        });
    }
    return defaultWrapupLoadPromiseRef.current;
  }, []);
  const setSharedWrapupMap = useCallback((nextMap: WrapupMapping) => {
    userEditedWrapupRef.current = true;
    setWrapupMapState(nextMap);
    saveWrapupMapping(nextMap);
  }, []);
  const singleWrapupMap = wrapupMap;
  const combinerWrapupMap = wrapupMap;
  const setSingleWrapupMap = setSharedWrapupMap;
  const setCombinerWrapupMap = setSharedWrapupMap;
  const [singleWrapupData, setSingleWrapupData] = useState<{
    columnName: string;
    totalRows: number;
    items: UniqueWrapupItem[];
    isLoading: boolean;
    progress: ParseProgress | null;
  }>({
    columnName: 'Disposition',
    totalRows: 0,
    items: [],
    isLoading: false,
    progress: null,
  });
  const [combinerWrapupData, setCombinerWrapupData] = useState<{
    columnName: string;
    totalRows: number;
    items: UniqueWrapupItem[];
    isLoading: boolean;
    progress: ParseProgress | null;
  }>({
    columnName: 'Disposition',
    totalRows: 0,
    items: [],
    isLoading: false,
    progress: null,
  });
  const [wrapupModal, setWrapupModal] = useState<{
    isOpen: boolean;
    scope: 'organizer' | 'combiner';
    columnName: string;
    totalRows: number;
    items: UniqueWrapupItem[];
    isLoading: boolean;
    progress: ParseProgress | null;
  }>({
    isOpen: false,
    scope: 'organizer',
    columnName: 'Disposition',
    totalRows: 0,
    items: [],
    isLoading: false,
    progress: null,
  });

  const [toastMessage, setToastMessage] = useState<string | null>(null);

  const showToast = useCallback((message: string) => {
    setToastMessage(message);
    if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
    toastTimerRef.current = window.setTimeout(() => setToastMessage(null), 3200);
  }, []);

  const showCompactExportToast = useCallback(
    (next: { phase: string; percent: number; done?: boolean } | null) => {
      if (exportToastTimerRef.current) {
        window.clearTimeout(exportToastTimerRef.current);
        exportToastTimerRef.current = null;
      }
      setExportToastState(next);
      if (next?.done) {
        exportToastTimerRef.current = window.setTimeout(() => {
          setExportToastState(null);
          exportToastTimerRef.current = null;
        }, 1800);
      }
    },
    []
  );

  const resolvedSingleColFilters = useMemo(() => {
    const out: Array<{ colIdx: number; values: string[] }> = [];
    for (let i = 0; i < columns.length; i++) {
      const col = columns[i];
      const vals = singleColFilters[col.id];
      if (vals && vals.length > 0) {
        out.push({ colIdx: i, values: vals });
      }
    }
    return out;
  }, [columns, singleColFilters]);

  const activeTabRef = useRef(activeTab);
  const metaRef = useRef(meta);
  const errorsOnlyRef = useRef(errorsOnly);
  const searchQueryRef = useRef(searchQuery);
  const resolvedSingleColFiltersRef = useRef(resolvedSingleColFilters);
  const combinerFilesRef = useRef(combinerFiles);
  const combinerApplyRulesRef = useRef(combinerApplyRules);
  const combinerOverridesRef = useRef(combinerOverrides);
  const combinerWrapupMapRef = useRef(combinerWrapupMap);
  const globalErrorHandlingRef = useRef(globalErrorHandling);
  const pageRef = useRef(page);
  const pageSizeRef = useRef(pageSize);
  const pageRowsCountRef = useRef(pageRows.length);
  activeTabRef.current = activeTab;
  metaRef.current = meta;
  errorsOnlyRef.current = errorsOnly;
  searchQueryRef.current = searchQuery;
  resolvedSingleColFiltersRef.current = resolvedSingleColFilters;
  combinerFilesRef.current = combinerFiles;
  combinerApplyRulesRef.current = combinerApplyRules;
  combinerOverridesRef.current = combinerOverrides;
  combinerWrapupMapRef.current = combinerWrapupMap;
  globalErrorHandlingRef.current = globalErrorHandling;
  pageRef.current = page;
  pageSizeRef.current = pageSize;
  pageRowsCountRef.current = pageRows.length;

  const parseGenerationRef = useRef(0);

  const resolveCombineAllWaiters = useCallback(() => {
    combineAllTokenRef.current++;
    combineAllPreviewRangeRef.current = null;
    if (combineAllWrapupWaiterRef.current) {
      const resolve = combineAllWrapupWaiterRef.current;
      combineAllWrapupWaiterRef.current = null;
      resolve();
    }
    if (combineAllErrorWaiterRef.current) {
      const resolve = combineAllErrorWaiterRef.current;
      combineAllErrorWaiterRef.current = null;
      resolve();
    }
    if (combineAllMappingWaiterRef.current) {
      const resolve = combineAllMappingWaiterRef.current;
      combineAllMappingWaiterRef.current = null;
      resolve();
    }
    if (combineAllPreviewWaiterRef.current) {
      const resolve = combineAllPreviewWaiterRef.current;
      combineAllPreviewWaiterRef.current = null;
      resolve();
    }
  }, []);

  const terminateAllWorkersAndPools = useCallback(() => {
    parseGenerationRef.current++;
    combinerPreviewReqIdRef.current++;
    customerMappingPageReqIdRef.current++;
    singleErrorScanIdRef.current++;
    singleFixAllReqIdRef.current++;
    resolveCombineAllWaiters();
    if (customerStatusLookupPendingRef.current.size > 0) {
      const emptyLookup = {
        entries: [] as Array<[number, string]>,
        allCityColdEntries: [] as Array<[number, string]>,
        allCityColdCount: 0,
        mainCohortCount: 0,
        sourceLabel: '',
      };
      customerStatusLookupPendingRef.current.forEach((resolve) => {
        try {
          resolve(emptyLookup);
        } catch {
          // ignore
        }
      });
      customerStatusLookupPendingRef.current.clear();
    }
    if (rawZipWorkerRef.current) {
      rawZipWorkerRef.current.terminate();
      rawZipWorkerRef.current = null;
    }
    if (workerRef.current) {
      workerRef.current.terminate();
      workerRef.current = null;
    }
    revokePendingDownloadUrlsLazy();
    if (combinerPoolModulePromise) {
      void combinerPoolModulePromise.then((pool) => {
        pool.destroyCombinerPool();
        pool.clearCombinerPoolCache();
      }).catch(() => {});
    }
  }, [resolveCombineAllWaiters]);

  const clearReferenceAndCustomerMappingState = useCallback(() => {
    referenceFilesRef.current = createReferenceRoleRecord(null);
    setReferenceFiles(createReferenceRoleRecord(null));
    setReferenceFilesRaw({});
    setReferenceLoading(createReferenceRoleRecord(false));
    setReferenceProgress(createReferenceRoleRecord(null));
    setReferenceErrors(createReferenceRoleRecord(null));
    setLeadStatusMappingError(null);
    setOrderedCustomerRef(null);
    setIsLoadingOrderedCustomer(false);
    setOrderedCustomerError(null);
    setExtraFolderName(null);
    setExtraFolderPaths({});
    setExtraFolderStatus(null);
    pendingRequiredFilesRef.current = {};
    setPendingRequiredFiles({});
    pendingCallDetailsFilesRef.current = [];
    setPendingCallDetailsFiles([]);
    setUniqueLeadStatuses([]);
    customLeadStatusMapRef.current = {};
    setCustomLeadStatusMap({});
    setShowLeadStatusModal(false);
    setGlobalErrorHandling('keep');
    globalErrorRef.current = 'keep';
    customerMappingSourceRef.current = null;
    setCustomerMappingSource(null);
    setCustomerMappingStats(null);
    setCustomerMappingRows([]);
    setCustomerMappingTotalFiltered(0);
    setCustomerMappingStale(false);
    setIsBuildingCustomerMapping(false);
    setCustomerMappingProgress(null);
    setCustomerMappingDurationMs(null);
    setIsLoadingCustomerMappingPage(false);
    setIsExportingCustomerMapping(false);
    setCustomerMappingExportProgress(null);
    customerMappingDateRangeRef.current = { mode: 'none', startDate: '', endDate: '' };
    setCustomerMappingDateRange({ mode: 'none', startDate: '', endDate: '' });
  }, []);

  const clearOrganizerOnlyState = useCallback(() => {
    setOrganizerUploadTriggered(false);
    singleFileRef.current = null;
    metaRef.current = null;
    sampleRowsRef.current = [];
    skipNextSingleErrorScanRef.current = false;
    singleOverridesRef.current = {};
    columnsRef.current = [];
    setMeta(null);
    setColumns([]);
    setPageRows([]);
    setTotalFiltered(0);
    setPage(1);
    setSelectedColumnId(null);
    setSingleOverrides({});
    setSingleFileVersion((v) => v + 1);
    setOrganizerSubTab('filesFolders');
    setLastOrganizerExport(null);
    setSingleWrapupData({
      columnName: 'Disposition',
      totalRows: 0,
      items: [],
      isLoading: false,
      progress: null,
    });
    setIsParsing(false);
    setParseProgress(null);
    setParseError(null);
    setIsExporting(false);
    setExportProgress(null);
    setExportError(null);
    lastExportOptsRef.current = null;
    setShowSheetPicker(false);
    setExportModalFormat(null);
    setShowSingleErrorPreviewModal(false);
    initialSingleErrorCountRef.current = null;
    setInitialSingleErrorCount(null);
    setSingleErrorRowCount(0);
    setSingleErrorRowsScanned(0);
    setSingleErrorScanPct(0);
    setIsScanningSingleErrors(false);
    setHasScannedSingleErrors(false);
    setSingleErrorPreviewRows([]);
    setIsFixingSingleErrors(false);
    setErrorsOnly(false);
    setSearchQuery('');
    setSingleColFilters({});
    setSingleColUniqueValues({});
    singleColUniqueReqMapRef.current.clear();
    singleColUniqueReqIdRef.current = 0;
    singleErrorScanIdRef.current = 0;
    singleFixAllReqIdRef.current = 0;
    pageReqIdRef.current = 0;
    setIsLoadingPage(false);
  }, []);

  const clearCombinerOnlyState = useCallback(() => {
    combinerFilesRef.current = [];
    combinerOverridesRef.current = {};
    combinerColumnsRef.current = [];
    combinerAutoFixRef.current = {
      fixDateFromUniversal: false,
      fixHourFromUniversal: false,
      fixTypeErrors: 'none',
    };
    activeAllExportKeyRef.current = null;
    exportQueueRef.current = [];
    combineAllPreviewRangeRef.current = null;
    combineAllTokenRef.current++;
    combinerPreviewReqIdRef.current = 0;
    combinerColUniqueReqIdRef.current = 0;
    customerMappingPageReqIdRef.current = 0;

    setInspectBatchProgress(null);
    setCombinerFiles([]);
    setUploadCompleted(false);
    setIsCombiningAll(false);
    setCombineAllProgress(null);
    setCombinerApplyRules(true);
    setCombinerColumns([]);
    setCombinerSelectedColId(null);
    setCombinerAutoFix({
      fixDateFromUniversal: false,
      fixHourFromUniversal: false,
      fixTypeErrors: 'none',
    });
    setErrorRows([]);
    setErrorHeaders([]);
    setErrorColumns([]);
    setTotalErrors(0);
    initialCombinerErrorCountRef.current = null;
    setInitialCombinerErrorCount(null);
    setTotalRowsScanned(0);
    setIsScanningErrors(false);
    setErrorScanProgress(null);
    setHasScannedErrors(false);
    setErrorScanDurationMs(null);
    setErrorsCapped(false);
    setErrorFileSummaries([]);
    setErrorColumnSummaries([]);
    setIsFixingErrors(false);
    setLastFixSummary(null);
    setCombinerOverrides({});
    setCombinerOverridesVersion((v) => v + 1);
    setCombinerWrapupData({
      columnName: 'Disposition',
      totalRows: 0,
      items: [],
      isLoading: false,
      progress: null,
    });
    setCombinerPreviewData({
      mode: 'combined',
      headers: [],
      rows: [],
      totalRows: 0,
      totalFiltered: 0,
      duplicatesRemoved: 0,
      minDate: null,
      maxDate: null,
    });
    setCombinerColUniqueValues({});
    setIsLoadingCombinerPreview(false);
    setCombinePreviewProgress(null);
    setIsCombining(false);
    setCombineProgress(null);
    setCombineError(null);
    setQueuedAllExportKeys([]);
    setActiveAllExportKey(null);
    setAllExportProgress(null);
    setAllExportError(null);
    setAllExportRowCounts({});
    setRawZipExportStats(null);
    setActiveAllExportPreviewKey(null);
    setIsLoadingAllExportPreview(false);
    setAllExportPreview(null);
    setCombinerResetVersion((v) => v + 1);
  }, []);

  // Create dedicated Web Worker lazily on first use (or when a saved reference file exists)
  const ensureWorker = useCallback((): Worker => {
    void ensureDefaultWrapupMappingLoaded();
    if (workerRef.current) return workerRef.current;

    const worker = new Worker(new URL('./workers/dataWorker.ts', import.meta.url), {
      type: 'module',
    });
    workerRef.current = worker;

    worker.onmessage = (e: MessageEvent) => {
      const msg = e.data;
      switch (msg.type) {
        case 'PROGRESS': {
          const prog: ParseProgress = {
            phase: msg.phase,
            rowsLoaded: msg.rowsLoaded,
            percent: msg.percent,
          };
          setParseProgress(prog);
          setExportProgress(prog);
          setWrapupModal((prev) =>
            prev.isOpen && prev.isLoading ? { ...prev, progress: prog } : prev
          );
          setSingleWrapupData((prev) =>
            prev.isLoading ? { ...prev, progress: prog } : prev
          );
          setCombinerWrapupData((prev) =>
            prev.isLoading ? { ...prev, progress: prog } : prev
          );
          break;
        }
        case 'UNIQUE_WRAPUPS_READY': {
          const scope = msg.scope ?? 'combiner';
          if (scope === 'combiner') {
            setCombinerWrapupData({
              columnName: msg.columnName || 'Disposition',
              totalRows: msg.totalRows ?? 0,
              items: msg.items ?? [],
              isLoading: false,
              progress: null,
            });
          } else {
            setSingleWrapupData({
              columnName: msg.columnName || 'Disposition',
              totalRows: msg.totalRows ?? 0,
              items: msg.items ?? [],
              isLoading: false,
              progress: null,
            });
          }
          setWrapupModal((prev) => ({
            ...prev,
            scope: msg.scope ?? prev.scope,
            columnName: msg.columnName || 'Disposition',
            totalRows: msg.totalRows ?? 0,
            items: msg.items ?? [],
            isLoading: false,
            progress: null,
          }));
          if (scope === 'combiner' && combineAllWrapupWaiterRef.current) {
            const resolve = combineAllWrapupWaiterRef.current;
            combineAllWrapupWaiterRef.current = null;
            resolve();
          }
          break;
        }
        case 'PARSED': {
          const nextMeta: DatasetMeta = msg.meta;
          const samples: string[][] = msg.sampleRows ?? [];
          sampleRowsRef.current = samples;
          const gen = parseGenerationRef.current;

          const applyParsed = (te: typeof import('./utils/typeEngine')) => {
            if (parseGenerationRef.current !== gen) return;
            const nextCols = te.createOrganizerDefaultColumns(
              nextMeta.headers,
              samples,
              nextMeta.fileName
            );
            setMeta(nextMeta);
            setColumns(nextCols);
            setSelectedColumnId(nextCols[0]?.id ?? null);
            setSingleOverrides({});
            setSingleFileVersion((v) => v + 1);
            setOrganizerSubTab('filesFolders');
            setLastOrganizerExport(null);
            setExportError(null);
            setExportModalFormat(null);
            lastExportOptsRef.current = null;
            setSingleWrapupData({
              columnName: 'Disposition',
              totalRows: nextMeta.rowCount,
              items: [],
              isLoading: false,
              progress: null,
            });
            if (customerMappingSourceRef.current === 'organizer') {
              setCustomerMappingStale(true);
            }
            singleErrorScanIdRef.current++;
            initialSingleErrorCountRef.current = null;
            setInitialSingleErrorCount(null);
            setSingleErrorRowCount(0);
            setSingleErrorRowsScanned(0);
            setSingleErrorScanPct(0);
            setIsScanningSingleErrors(false);
            setHasScannedSingleErrors(false);
            setSingleErrorPreviewRows([]);
            setShowSingleErrorPreviewModal(false);

            setPage(1);
            setSearchQuery('');
            setErrorsOnly(false);
            setSingleColFilters({});
            setSingleColUniqueValues({});
            singleColUniqueReqMapRef.current.clear();
            setPageRows(msg.initialPage ?? []);
            setTotalFiltered(nextMeta.rowCount);
            setIsLoadingPage(false);

            setIsParsing(false);
            setParseProgress(null);
            setParseError(null);
          };

          if (typeEngineModuleCache) {
            applyParsed(typeEngineModuleCache);
          } else {
            void loadTypeEngine().then(applyParsed);
          }
          break;
        }
        case 'ROW_COUNT_UPDATE': {
          setMeta((prev) =>
            prev ? { ...prev, rowCount: msg.rowCount, isCountingRows: true } : prev
          );
          if (
            !errorsOnlyRef.current &&
            !searchQueryRef.current.trim() &&
            resolvedSingleColFiltersRef.current.length === 0
          ) {
            setTotalFiltered(msg.rowCount);
          }
          break;
        }
        case 'ROW_COUNT_DONE': {
          setMeta((prev) =>
            prev ? { ...prev, rowCount: msg.rowCount, isCountingRows: false } : prev
          );
          if (
            !errorsOnlyRef.current &&
            !searchQueryRef.current.trim() &&
            resolvedSingleColFiltersRef.current.length === 0
          ) {
            setTotalFiltered(msg.rowCount);
            if (
              pageRef.current === 1 &&
              pageRowsCountRef.current < pageSizeRef.current &&
              msg.rowCount > pageRowsCountRef.current
            ) {
              const reqId = ++pageReqIdRef.current;
              worker.postMessage({
                type: 'GET_PAGE',
                requestId: reqId,
                start: 0,
                count: pageSizeRef.current,
                search: '',
                errorsOnly: false,
                columns: columnsRef.current,
                globalStrategy: globalErrorRef.current,
                overrides: singleOverridesRef.current,
                wrapupMap: singleWrapupMapRef.current,
                columnFilters: resolvedSingleColFiltersRef.current,
              });
            }
          }
          break;
        }
        case 'PAGE_DATA': {
          if (msg.requestId === pageReqIdRef.current) {
            setPageRows(msg.rows);
            setTotalFiltered(msg.totalFiltered);
            setIsLoadingPage(false);
          }
          break;
        }
        case 'SINGLE_COL_UNIQUE_VALUES_READY': {
          const reqId = msg.requestId as number;
          const colId = singleColUniqueReqMapRef.current.get(reqId);
          singleColUniqueReqMapRef.current.delete(reqId);
          if (colId) {
            setSingleColUniqueValues((prev) => ({
              ...prev,
              [colId]: {
                loading: false,
                values: Array.isArray(msg.values) ? msg.values : [],
                totalUnique: Number(msg.totalUnique ?? 0),
                truncated: Boolean(msg.truncated),
              },
            }));
          }
          break;
        }
        case 'SINGLE_ERROR_SCAN_PROGRESS': {
          if (msg.requestId === singleErrorScanIdRef.current) {
            setIsScanningSingleErrors(true);
            setSingleErrorRowCount(msg.errorRowCount ?? 0);
            setSingleErrorRowsScanned(msg.rowsScanned ?? 0);
            setSingleErrorScanPct(msg.percent ?? 0);
            if (Array.isArray(msg.previewRows)) {
              setSingleErrorPreviewRows(msg.previewRows);
            }
          }
          break;
        }
        case 'SINGLE_ERROR_SCAN_DONE': {
          if (msg.requestId === singleErrorScanIdRef.current) {
            const nextErrCount = msg.errorRowCount ?? 0;
            if (initialSingleErrorCountRef.current === null) {
              initialSingleErrorCountRef.current = nextErrCount;
              setInitialSingleErrorCount(nextErrCount);
            }
            setIsScanningSingleErrors(false);
            setHasScannedSingleErrors(true);
            setSingleErrorRowCount(nextErrCount);
            setSingleErrorRowsScanned(msg.rowsScanned ?? 0);
            setSingleErrorScanPct(100);
            setSingleErrorPreviewRows(Array.isArray(msg.previewRows) ? msg.previewRows : []);
          }
          break;
        }
        case 'SINGLE_FIX_ALL_PROGRESS': {
          if (msg.requestId === singleFixAllReqIdRef.current) {
            setIsFixingSingleErrors(true);
          }
          break;
        }
        case 'SINGLE_FIX_ALL_DONE': {
          if (msg.requestId === singleFixAllReqIdRef.current) {
            const patches = Array.isArray(msg.patches)
              ? (msg.patches as Array<[number, number, string]>)
              : [];
            const fixedCellsCount = Number(msg.fixedCellsCount ?? 0);
            const fixedRowsCount = Number(msg.fixedRowsCount ?? 0);
            const remainingErr = Number(msg.remainingErrorRowCount ?? 0);

            if (patches.length > 0) {
              skipNextSingleErrorScanRef.current = true;
              setSingleOverrides((prev) => {
                const next: RowOverrideMap = { ...prev };
                for (const [rowIndex, colIndex, value] of patches) {
                  const key = String(rowIndex);
                  next[key] = {
                    ...(next[key] ?? {}),
                    [colIndex]: value,
                  };
                }
                singleOverridesRef.current = next;
                return next;
              });
              setCustomerMappingStale(true);
            }

            if (initialSingleErrorCountRef.current === null) {
              const snapshot = remainingErr + fixedRowsCount;
              initialSingleErrorCountRef.current = snapshot;
              setInitialSingleErrorCount(snapshot);
            }

            setIsScanningSingleErrors(false);
            setHasScannedSingleErrors(true);
            setSingleErrorRowCount(remainingErr);
            setSingleErrorRowsScanned(Number(msg.rowsScanned ?? 0));
            setSingleErrorScanPct(100);
            setSingleErrorPreviewRows(Array.isArray(msg.previewRows) ? msg.previewRows : []);
            setIsFixingSingleErrors(false);

            if (patches.length > 0 && metaRef.current) {
              const reqId = ++pageReqIdRef.current;
              worker.postMessage({
                type: 'GET_PAGE',
                requestId: reqId,
                start: (pageRef.current - 1) * pageSizeRef.current,
                count: pageSizeRef.current,
                search: searchQueryRef.current,
                errorsOnly: errorsOnlyRef.current,
                columns: columnsRef.current,
                globalStrategy: globalErrorRef.current,
                overrides: singleOverridesRef.current,
                wrapupMap: singleWrapupMapRef.current,
                columnFilters: resolvedSingleColFiltersRef.current,
              });
            }

            showToast(
              fixedCellsCount > 0
                ? `Fixed ${fixedCellsCount.toLocaleString()} cell${fixedCellsCount === 1 ? '' : 's'} across ${fixedRowsCount.toLocaleString()} row${fixedRowsCount === 1 ? '' : 's'}`
                : 'No fixable errors remaining'
            );
          }
          break;
        }
        case 'EXPORT_READY': {
          if (!msg.streamedToDisk && msg.blob) {
            triggerDownloadLazy(msg.blob, msg.fileName);
          }
          setIsExporting(false);
          setExportProgress(null);
          setExportModalFormat(null);
          setExportError(null);
          lastExportOptsRef.current = null;
          if (activeTabRef.current === 'organizer' && metaRef.current) {
            setLastOrganizerExport({
              fileName: msg.fileName,
              rowCount: typeof msg.exportedRows === 'number' ? msg.exportedRows : metaRef.current.rowCount,
              format: msg.fileName.toLowerCase().endsWith('.xlsx') ? 'xlsx' : 'csv',
            });
          }
          showCompactExportToast({ phase: 'Done', percent: 100, done: true });
          const dupRemoved = Number(msg.duplicatesRemoved ?? 0);
          const dupSuffix =
            dupRemoved > 0 ? ` (${dupRemoved.toLocaleString()} duplicates removed)` : '';
          showToast(
            msg.streamedToDisk
              ? `Saved ${msg.fileName} to selected folder${dupSuffix}`
              : msg.splitSheets > 1
                ? `Downloaded ${msg.fileName} (${msg.splitSheets} sheets)${dupSuffix}`
                : `Downloaded ${msg.fileName}${dupSuffix}`
          );
          break;
        }
        case 'FILE_INSPECT_PROGRESS': {
          setCombinerFiles((prev) =>
            prev.map((item) =>
              item.id === msg.id
                ? {
                    ...item,
                    status: msg.status,
                    progress: msg.progress,
                    rowCount: msg.rowCount !== undefined ? msg.rowCount : item.rowCount,
                    headers: msg.headers !== undefined ? msg.headers : item.headers,
                    formatReport:
                      msg.formatReport !== undefined ? msg.formatReport : item.formatReport,
                    minDate: msg.minDate !== undefined ? msg.minDate : item.minDate,
                    maxDate: msg.maxDate !== undefined ? msg.maxDate : item.maxDate,
                    minTimestamp:
                      msg.minTimestamp !== undefined ? msg.minTimestamp : item.minTimestamp,
                    maxTimestamp:
                      msg.maxTimestamp !== undefined ? msg.maxTimestamp : item.maxTimestamp,
                    error: msg.error,
                  }
                : item
            )
          );
          if (msg.status === 'reading' || msg.status === 'done') {
            setInspectBatchProgress((prev) =>
              prev
                ? {
                    ...prev,
                    completedFiles: msg.status === 'done' ? Math.max(prev.completedFiles, 1) : prev.completedFiles,
                    rowsLoaded: msg.rowCount !== undefined ? msg.rowCount : prev.rowsLoaded,
                    percent: msg.progress ?? prev.percent,
                  }
                : prev
            );
          }
          break;
        }
        case 'COMBINER_PREVIEW_PROGRESS': {
          const pct = msg.percent ?? 0;
          const phase = msg.phase || 'Preparing combined preview…';
          setCombinePreviewProgress({
            phase,
            percent: pct,
          });
          const range = combineAllPreviewRangeRef.current;
          if (range) {
            const mappedPct = range.basePct + (Math.min(100, Math.max(0, pct)) / 100) * range.spanPct;
            setCombineAllProgress({
              phase: `${range.stageLabel} · ${phase}`,
              percent: roundProgressPct(mappedPct, 99, 0),
              totalFiles: range.totalFiles,
              startedAt: range.startedAt,
            });
          }
          break;
        }
        case 'COMBINER_PREVIEW_DATA': {
          if (msg.requestId === combinerPreviewReqIdRef.current) {
            if (Array.isArray(msg.columns) && msg.columns.length > 0 && msg.mode === 'combined') {
              setCombinerColumns((prev) => (prev.length > 0 ? prev : msg.columns));
            }
            setCombinerPreviewData({
              mode: msg.mode,
              fileId: msg.fileId,
              role: msg.role,
              headers: msg.headers ?? [],
              rows: msg.rows ?? [],
              rawSamples: msg.rawSamples,
              totalRows: msg.totalRows ?? 0,
              totalFiltered: msg.totalFiltered ?? 0,
              duplicatesRemoved: msg.duplicatesRemoved ?? 0,
              minDate: msg.minDate ?? null,
              maxDate: msg.maxDate ?? null,
            });
            setIsLoadingCombinerPreview(false);
            setCombinePreviewProgress(null);
            if (msg.mode === 'combined' && combineAllPreviewWaiterRef.current) {
              const resolve = combineAllPreviewWaiterRef.current;
              combineAllPreviewWaiterRef.current = null;
              resolve();
            }
          }
          break;
        }
        case 'COMBINER_COL_UNIQUE_VALUES_READY': {
          const colIdx = Number(msg.colIdx);
          if (Number.isInteger(colIdx) && colIdx >= 0) {
            setCombinerColUniqueValues((prev) => ({
              ...prev,
              [colIdx]: {
                values: Array.isArray(msg.values) ? msg.values : [],
                totalUnique: typeof msg.totalUnique === 'number' ? msg.totalUnique : 0,
                truncated: Boolean(msg.truncated),
                isLoading: false,
              },
            }));
          }
          break;
        }
        case 'ALL_FILES_INSPECTED': {
          setInspectBatchProgress(null);
          if (msg.errorCount > 0) {
            setUploadCompleted(false);
            setCombineError(
              `Uploaded ${msg.successCount}/${msg.totalFiles} files (${msg.errorCount} failed)`
            );
          } else {
            setCombineError(null);
            setUploadCompleted(true);
          }
          break;
        }
        case 'COMBINED_ERRORS_PROGRESS': {
          setErrorScanProgress((prev) => ({
            phase: msg.phase,
            rowsScanned: msg.rowsScanned,
            errorsFound: msg.errorsFound,
            percent: msg.percent,
            filesDone: msg.filesDone,
            totalFiles: msg.totalFiles,
            startedAt: prev?.startedAt ?? Date.now(),
          }));
          break;
        }
        case 'COMBINED_ERRORS_READY': {
          const errElapsed =
            errorScanStartRef.current > 0
              ? Math.max(0, performance.now() - errorScanStartRef.current)
              : null;
          const scannedErrTotal = msg.totalErrors ?? 0;
          if (initialCombinerErrorCountRef.current === null) {
            initialCombinerErrorCountRef.current = scannedErrTotal;
            setInitialCombinerErrorCount(scannedErrTotal);
          }
          setErrorHeaders(msg.headers ?? []);
          setErrorColumns(msg.columns ?? []);
          setErrorRows(msg.errorRows ?? []);
          setTotalErrors(scannedErrTotal);
          totalErrorsRef.current = scannedErrTotal;
          setTotalRowsScanned(msg.totalRowsScanned ?? 0);
          setErrorsCapped(Boolean(msg.capped));
          setErrorFileSummaries(msg.fileErrorSummaries ?? []);
          setErrorColumnSummaries(msg.columnErrorSummaries ?? []);
          setHasScannedErrors(true);
          setIsScanningErrors(false);
          setErrorScanProgress(null);
          if (errElapsed !== null) setErrorScanDurationMs(errElapsed);
          if (combineAllErrorWaiterRef.current) {
            const resolve = combineAllErrorWaiterRef.current;
            combineAllErrorWaiterRef.current = null;
            resolve();
          }
          break;
        }
        case 'COMBINED_FIX_PROGRESS': {
          setErrorScanProgress((prev) => ({
            phase: msg.phase,
            rowsScanned: msg.rowsScanned,
            errorsFound: msg.fixedCells ?? 0,
            percent: msg.percent,
            filesDone: msg.filesDone,
            totalFiles: msg.totalFiles,
            startedAt: prev?.startedAt ?? Date.now(),
          }));
          break;
        }
        case 'COMBINED_FIX_DONE': {
          const fixElapsed =
            errorScanStartRef.current > 0
              ? Math.max(0, performance.now() - errorScanStartRef.current)
              : null;
          const overridesByFile = (msg.overridesByFile ?? []) as Array<{
            fileId: string;
            patches: Array<[number, number, string]>;
          }>;
          setCombinerOverrides((prev) => {
            if (overridesByFile.length === 0) return prev;
            const next: RowOverrideMap = { ...prev };
            for (const fEntry of overridesByFile) {
              for (const [rowIdx, colIdx, val] of fEntry.patches) {
                const key = `${fEntry.fileId}:${rowIdx}`;
                next[key] = {
                  ...(next[key] ?? {}),
                  [colIdx]: val,
                };
              }
            }
            return next;
          });
          setCombinerOverridesVersion((v) => v + 1);
          const resetFix: CombinedAutoFixOptions = {
            fixDateFromUniversal: false,
            fixHourFromUniversal: false,
            fixTypeErrors: 'none',
          };
          combinerAutoFixRef.current = resetFix;
          setCombinerAutoFix(resetFix);
          setCustomerMappingStale(true);
          const sum = msg.summary as FixAllSummary | undefined;
          const remainingCombinerErr = msg.totalErrors ?? 0;
          if (initialCombinerErrorCountRef.current === null) {
            const snapshot = remainingCombinerErr + (sum?.fixedCellsCount ?? 0);
            initialCombinerErrorCountRef.current = snapshot;
            setInitialCombinerErrorCount(snapshot);
          }
          setErrorHeaders(msg.headers ?? []);
          setErrorColumns(msg.columns ?? []);
          setErrorRows(msg.errorRows ?? []);
          setTotalErrors(remainingCombinerErr);
          setTotalRowsScanned(msg.totalRowsScanned ?? 0);
          setErrorsCapped(Boolean(msg.capped));
          setErrorFileSummaries(msg.fileErrorSummaries ?? []);
          setErrorColumnSummaries(msg.columnErrorSummaries ?? []);
          setLastFixSummary(msg.summary ?? null);
          setHasScannedErrors(true);
          setIsFixingErrors(false);
          setErrorScanProgress(null);
          if (fixElapsed !== null) setErrorScanDurationMs(fixElapsed);
          if (sum) {
            showToast(
              sum.fixedCellsCount > 0
                ? `Fixed ${sum.fixedCellsCount.toLocaleString()} cell${sum.fixedCellsCount === 1 ? '' : 's'} across ${sum.fixedRowsCount.toLocaleString()} row${sum.fixedRowsCount === 1 ? '' : 's'}`
                : 'No fixable errors remaining'
            );
          }
          break;
        }
        case 'COMBINE_PROGRESS': {
          setCombineProgress((prev) => ({
            phase: msg.phase,
            rowsCombined: msg.rowsCombined,
            fileIndex: msg.fileIndex,
            totalFiles: msg.totalFiles,
            percent: msg.percent,
            startedAt: prev?.startedAt ?? Date.now(),
          }));
          break;
        }
        case 'COMBINE_READY': {
          if (!msg.streamedToDisk && msg.blob) {
            triggerDownloadLazy(msg.blob, msg.fileName);
          }
          const combineElapsed =
            combineStartRef.current > 0
              ? Math.max(0, performance.now() - combineStartRef.current)
              : null;
          const timeSuffix = combineElapsed !== null ? ` in ${formatDuration(combineElapsed)}` : '';
          const dupRemoved = Number(msg.duplicatesRemoved ?? 0);
          const dupSuffix =
            dupRemoved > 0 ? ` (${dupRemoved.toLocaleString()} duplicates removed)` : '';
          setIsCombining(false);
          setCombineProgress(null);
          setCombineError(null);
          showCompactExportToast({ phase: 'Done', percent: 100, done: true });
          showToast(
            msg.streamedToDisk
              ? `Saved ${msg.rowsCombined.toLocaleString()} rows to ${msg.fileName}${dupSuffix}${timeSuffix}`
              : msg.splitSheets > 1
                ? `Downloaded ${msg.fileName} (${msg.splitSheets} sheets)${dupSuffix}${timeSuffix}`
                : `Downloaded ${msg.fileName} (${msg.rowsCombined.toLocaleString()} rows)${dupSuffix}${timeSuffix}`
          );
          break;
        }
        case 'CUSTOMER_MAPPING_PROGRESS': {
          setCustomerMappingProgress((prev) => ({
            phase: msg.phase,
            rowsProcessed: msg.rowsProcessed,
            uniqueCustomers: msg.uniqueCustomers,
            percent: msg.percent,
            filesDone: msg.filesDone,
            totalFiles: msg.totalFiles,
            startedAt: prev?.startedAt ?? Date.now(),
          }));
          break;
        }
        case 'CUSTOMER_MAPPING_READY': {
          const cmElapsed =
            customerMappingStartRef.current > 0
              ? Math.max(0, performance.now() - customerMappingStartRef.current)
              : null;
          setCustomerMappingStats(msg.stats ?? null);
          setCustomerMappingColUniqueValues({});
          setCustomerMappingStale(false);
          setIsBuildingCustomerMapping(false);
          setCustomerMappingProgress(null);
          if (cmElapsed !== null) {
            setCustomerMappingDurationMs(cmElapsed);
            if (msg.stats) {
              showToast(
                `Calculated ${msg.stats.totalCustomers.toLocaleString()} customers in ${formatDuration(cmElapsed)}`
              );
            }
          }
          const reqId = ++customerMappingPageReqIdRef.current;
          setIsLoadingCustomerMappingPage(true);
          postCustomerMappingPageRequest(worker, reqId, customerMappingQueryRef.current, 0);
          postPrecomputeAllExportArtifacts(
            worker,
            combinerFilesRef.current,
            combinerApplyRulesRef.current,
            combinerOverridesRef.current,
            combinerWrapupMapRef.current
          );
          if (combineAllMappingWaiterRef.current) {
            const resolve = combineAllMappingWaiterRef.current;
            combineAllMappingWaiterRef.current = null;
            resolve();
          }
          break;
        }
        case 'CUSTOMER_MAPPING_COL_UNIQUE_VALUES_READY': {
          const header = String(msg.header ?? '');
          if (header) {
            setCustomerMappingColUniqueValues((prev) => ({
              ...prev,
              [header]: {
                values: Array.isArray(msg.values) ? msg.values : [],
                totalUnique: typeof msg.totalUnique === 'number' ? msg.totalUnique : 0,
                truncated: Boolean(msg.truncated),
                isLoading: false,
              },
            }));
          }
          break;
        }
        case 'CUSTOMER_MAPPING_PAGE': {
          if (msg.requestId === customerMappingPageReqIdRef.current) {
            setCustomerMappingRows(msg.rows ?? []);
            setCustomerMappingTotalFiltered(msg.totalFiltered ?? 0);
            setIsLoadingCustomerMappingPage(false);
          }
          break;
        }
        case 'CUSTOMER_STATUS_LOOKUP_READY': {
          const resolve = customerStatusLookupPendingRef.current.get(msg.requestId);
          if (resolve) {
            customerStatusLookupPendingRef.current.delete(msg.requestId);
            resolve({
              entries: Array.isArray(msg.entries) ? msg.entries : [],
              allCityColdEntries: Array.isArray(msg.allCityColdEntries)
                ? msg.allCityColdEntries
                : [],
              allCityColdCount: Number(msg.allCityColdCount) || 0,
              mainCohortCount: Number(msg.mainCohortCount) || 0,
              sourceLabel: typeof msg.sourceLabel === 'string' ? msg.sourceLabel : '',
            });
          }
          break;
        }
        case 'CUSTOMER_MAPPING_EXPORT_PROGRESS': {
          setCustomerMappingExportProgress((prev) => ({
            phase: msg.phase,
            percent: msg.percent,
            rowsDone: msg.rowsDone ?? prev?.rowsDone,
            totalRows: msg.totalRows ?? prev?.totalRows,
            startedAt: prev?.startedAt ?? Date.now(),
          }));
          break;
        }
        case 'CUSTOMER_MAPPING_EXPORT_READY': {
          if (!msg.streamedToDisk && msg.blob) {
            triggerDownloadLazy(msg.blob, msg.fileName);
          }
          setIsExportingCustomerMapping(false);
          setCustomerMappingExportProgress(null);
          showCompactExportToast({ phase: 'Done', percent: 100, done: true });
          showToast(
            msg.streamedToDisk
              ? `Saved ${msg.totalRows.toLocaleString()} customers to ${msg.fileName}`
              : msg.splitSheets > 1
                ? `Downloaded ${msg.fileName} (${msg.splitSheets} sheets)`
                : `Downloaded ${msg.fileName} (${msg.totalRows.toLocaleString()} customers)`
          );
          break;
        }
        case 'ALL_EXPORT_FILES_PROGRESS': {
          setAllExportProgress({
            key: msg.key as AllExportFileKey,
            phase: msg.phase,
            percent: msg.percent ?? 0,
            rowsDone: msg.rowsDone,
            totalRows: msg.totalRows,
          });
          break;
        }
        case 'ALL_EXPORT_WORKBOOK_READY': {
          if (msg.blob) {
            triggerDownloadLazy(msg.blob, msg.fileName);
          }
          activeAllExportKeyRef.current = null;
          setActiveAllExportKey(null);
          setAllExportProgress(null);
          showToast(`Downloaded ${msg.fileName}`);
          if (exportQueueRef.current.length > 0) {
            window.setTimeout(() => startNextAllExportRef.current(), 60);
          }
          break;
        }
        case 'ALL_EXPORT_FILES_READY': {
          if (msg.blob) {
            triggerDownloadLazy(msg.blob, msg.fileName);
          }
          const readyKey = msg.key as AllExportFileKey | undefined;
          if (readyKey && typeof msg.totalRows === 'number') {
            setAllExportRowCounts((prev) => ({ ...prev, [readyKey]: msg.totalRows }));
          }
          activeAllExportKeyRef.current = null;
          setActiveAllExportKey(null);
          setAllExportProgress(null);
          setAllExportError(null);
          showCompactExportToast({ phase: 'Done', percent: 100, done: true });
          showToast(
            msg.splitSheets > 1
              ? `Downloaded ${msg.fileName} (${msg.splitSheets} sheets)`
              : `Downloaded ${msg.fileName} (${(msg.totalRows ?? 0).toLocaleString()} rows)`
          );
          if (exportQueueRef.current.length > 0) {
            window.setTimeout(() => startNextAllExportRef.current(), 60);
          }
          break;
        }
        case 'ALL_EXPORT_FILES_CANCELLED': {
          activeAllExportKeyRef.current = null;
          setActiveAllExportKey(null);
          setAllExportProgress(null);
          showToast('Export cancelled');
          if (exportQueueRef.current.length > 0) {
            window.setTimeout(() => startNextAllExportRef.current(), 60);
          }
          break;
        }
        case 'ALL_OUTPUT_COUNTS_READY': {
          if (msg.counts) {
            setAllExportRowCounts((prev) => ({
              ...prev,
              allDnd: typeof msg.counts.allDnd === 'number' ? msg.counts.allDnd : prev.allDnd,
              dispositionWise:
                typeof msg.counts.dispositionWise === 'number'
                  ? msg.counts.dispositionWise
                  : prev.dispositionWise,
              uniqueDisposition:
                typeof msg.counts.uniqueDisposition === 'number'
                  ? msg.counts.uniqueDisposition
                  : prev.uniqueDisposition,
              outOfAreaNeverCallAgain:
                typeof msg.counts.outOfAreaNeverCallAgain === 'number'
                  ? msg.counts.outOfAreaNeverCallAgain
                  : prev.outOfAreaNeverCallAgain,
              allOutputData:
                typeof msg.counts.allOutputData === 'number'
                  ? msg.counts.allOutputData
                  : prev.allOutputData,
            }));
          }
          break;
        }
        case 'ALL_EXPORT_FILES_PREVIEW_READY': {
          setIsLoadingAllExportPreview(false);
          setAllExportError(null);
          const previewKey = msg.key as AllExportFileKey;
          const previewRowCount =
            previewKey === 'allOutputData' && Array.isArray(msg.sheets) && msg.sheets[0]
              ? typeof msg.sheets[0].totalRows === 'number'
                ? msg.sheets[0].totalRows
                : msg.totalRows
              : msg.totalRows;
          if (typeof previewRowCount === 'number') {
            setAllExportRowCounts((prev) => ({ ...prev, [previewKey]: previewRowCount }));
          }
          if (previewKey === 'combinedRawZip') {
            setRawZipExportStats((prev) => ({
              sourceFileCount:
                typeof msg.sourceFileCount === 'number'
                  ? msg.sourceFileCount
                  : (prev?.sourceFileCount ?? 0),
              expectedFileCount:
                typeof msg.expectedFileCount === 'number'
                  ? msg.expectedFileCount
                  : (prev?.expectedFileCount ?? 0),
              rowsBeforeDedup:
                typeof msg.rowsBeforeDedup === 'number'
                  ? msg.rowsBeforeDedup
                  : (prev?.rowsBeforeDedup ?? msg.totalRows ?? 0),
              duplicatesRemoved:
                typeof msg.duplicatesRemoved === 'number'
                  ? msg.duplicatesRemoved
                  : (prev?.duplicatesRemoved ?? 0),
              rowsAfterDedup:
                typeof msg.totalRows === 'number'
                  ? msg.totalRows
                  : (prev?.rowsAfterDedup ?? 0),
              minDateTime: msg.minDateTime ?? prev?.minDateTime ?? null,
              maxDateTime: msg.maxDateTime ?? prev?.maxDateTime ?? null,
            }));
          }
          setAllExportPreview({
            key: previewKey,
            title: msg.title,
            fileBaseName: msg.fileBaseName,
            headers: msg.headers,
            rows: msg.rows,
            totalRows: msg.totalRows ?? 0,
            truncated: Boolean(msg.truncated),
            page: typeof msg.page === 'number' ? msg.page : 1,
            pageSize: typeof msg.pageSize === 'number' ? msg.pageSize : 200,
            sheets: msg.sheets,
            activeSheet: msg.activeSheet,
            minDateTime: msg.minDateTime ?? null,
            maxDateTime: msg.maxDateTime ?? null,
            sourceFileCount:
              typeof msg.sourceFileCount === 'number' ? msg.sourceFileCount : undefined,
            expectedFileCount:
              typeof msg.expectedFileCount === 'number' ? msg.expectedFileCount : undefined,
            rowsBeforeDedup:
              typeof msg.rowsBeforeDedup === 'number' ? msg.rowsBeforeDedup : undefined,
            duplicatesRemoved:
              typeof msg.duplicatesRemoved === 'number' ? msg.duplicatesRemoved : undefined,
          });
          setActiveAllExportPreviewKey(previewKey);
          break;
        }
        case 'ALL_EXPORT_FILES_ERROR': {
          const message = msg.message || 'Could not export file.';
          activeAllExportKeyRef.current = null;
          setActiveAllExportKey(null);
          setAllExportProgress(null);
          setIsLoadingAllExportPreview(false);
          setAllExportError(message);
          showToast(message);
          if (exportQueueRef.current.length > 0) {
            window.setTimeout(() => startNextAllExportRef.current(), 60);
          }
          break;
        }
        case 'REFERENCE_FILE_PROGRESS': {
          const role = msg.role as ReferenceFileRole;
          setReferenceProgress((prev) => ({
            ...prev,
            [role]: {
              percent: msg.percent ?? 0,
              rowsLoaded: msg.rowsLoaded ?? 0,
              bytesRead: msg.bytesRead ?? prev[role]?.bytesRead,
              totalBytes: msg.totalBytes ?? prev[role]?.totalBytes,
              totalRows: msg.totalRows ?? prev[role]?.totalRows,
              fileName: msg.fileName ?? prev[role]?.fileName,
            },
          }));
          break;
        }
        case 'REFERENCE_FILE_READY': {
          const role = msg.role as ReferenceFileRole;
          setReferenceFiles((prev) => ({ ...prev, [role]: msg.refMeta ?? null }));
          setReferenceLoading((prev) => ({ ...prev, [role]: false }));
          setReferenceProgress((prev) => ({ ...prev, [role]: null }));
          setReferenceErrors((prev) => ({ ...prev, [role]: null }));
          if (role === 'ordered') {
            setOrderedCustomerRef(msg.refMeta ?? null);
            setIsLoadingOrderedCustomer(false);
            setOrderedCustomerError(null);
          }
          if (Array.isArray(msg.uniqueLeadStatuses)) {
            setUniqueLeadStatuses(msg.uniqueLeadStatuses);
          }
          if (msg.stats && activeTabRef.current === customerMappingSourceRef.current) {
            setCustomerMappingStats(msg.stats);
            const reqId = ++customerMappingPageReqIdRef.current;
            setIsLoadingCustomerMappingPage(true);
            postCustomerMappingPageRequest(worker, reqId, customerMappingQueryRef.current, 0);
          } else if (msg.stats) {
            setCustomerMappingStale(true);
          }
          if (msg.refMeta) {
            const label =
              role === 'ordered'
                ? 'Ordered Customer'
                : EXTRA_REQUIRED_ROLE_LABELS[role];
            showToast(
              `Loaded ${label}: ${msg.refMeta.fileName} (${msg.refMeta.uniqueMsisdns.toLocaleString()} MSISDNs)`
            );
          }
          break;
        }
        case 'REFERENCE_FILE_CLEARED': {
          const role = msg.role as ReferenceFileRole;
          setReferenceFiles((prev) => ({ ...prev, [role]: null }));
          setReferenceLoading((prev) => ({ ...prev, [role]: false }));
          setReferenceProgress((prev) => ({ ...prev, [role]: null }));
          setReferenceErrors((prev) => ({ ...prev, [role]: null }));
          if (role === 'ordered') {
            setOrderedCustomerRef(null);
            setIsLoadingOrderedCustomer(false);
            setOrderedCustomerError(null);
          }
          if (Array.isArray(msg.uniqueLeadStatuses)) {
            setUniqueLeadStatuses(msg.uniqueLeadStatuses);
          }
          if (msg.stats && activeTabRef.current === customerMappingSourceRef.current) {
            setCustomerMappingStats(msg.stats);
            const reqId = ++customerMappingPageReqIdRef.current;
            setIsLoadingCustomerMappingPage(true);
            postCustomerMappingPageRequest(worker, reqId, customerMappingQueryRef.current, 0);
          } else if (msg.stats) {
            setCustomerMappingStale(true);
          }
          break;
        }
        case 'LEAD_STATUS_MAPPING_UPDATED': {
          setLeadStatusMappingError(null);
          if (Array.isArray(msg.uniqueLeadStatuses)) {
            setUniqueLeadStatuses(msg.uniqueLeadStatuses);
          }
          if (msg.stats && activeTabRef.current === customerMappingSourceRef.current) {
            setCustomerMappingStats(msg.stats);
            const reqId = ++customerMappingPageReqIdRef.current;
            setIsLoadingCustomerMappingPage(true);
            postCustomerMappingPageRequest(worker, reqId, customerMappingQueryRef.current, 0);
          } else if (msg.stats) {
            setCustomerMappingStale(true);
          }
          break;
        }
        case 'LEAD_STATUS_MAPPING_ERROR': {
          const message = msg.message || 'Failed to apply lead status mapping.';
          setLeadStatusMappingError(message);
          showToast(message);
          break;
        }
        case 'REFERENCE_FILE_ERROR': {
          const role = msg.role as ReferenceFileRole;
          const message = msg.message || 'Could not read reference file.';
          setReferenceLoading((prev) => ({ ...prev, [role]: false }));
          setReferenceProgress((prev) => ({ ...prev, [role]: null }));
          setReferenceErrors((prev) => ({ ...prev, [role]: message }));
          if (role === 'ordered') {
            setIsLoadingOrderedCustomer(false);
            setOrderedCustomerError(message);
          }
          showToast(message);
          break;
        }
        case 'ORDERED_CUSTOMER_READY': {
          setOrderedCustomerRef(msg.refMeta ?? null);
          setIsLoadingOrderedCustomer(false);
          setOrderedCustomerError(null);
          break;
        }
        case 'ORDERED_CUSTOMER_CLEARED': {
          setOrderedCustomerRef(null);
          setIsLoadingOrderedCustomer(false);
          setOrderedCustomerError(null);
          break;
        }
        case 'ERROR': {
          handleWorkerFailure(msg.message || 'Could not process file.', false);
          break;
        }
      }
    };

    const handleWorkerFailure = (message: string, isFatal: boolean) => {
      resolveCombineAllWaiters();
      setIsCombiningAll(false);
      setCombineAllProgress(null);
      const wasOrganizerExporting =
        isExportingRef.current &&
        Boolean(lastExportOptsRef.current) &&
        activeTabRef.current === 'organizer';
      setIsParsing(false);
      setParseProgress(null);
      setIsExporting(false);
      setExportProgress(null);
      if (wasOrganizerExporting && lastExportOptsRef.current) {
        setExportError({ message, opts: lastExportOptsRef.current });
        lastExportOptsRef.current = null;
      }
      setIsLoadingPage(false);
      setIsLoadingCombinerPreview(false);
      setCombinePreviewProgress(null);
      setIsCombining(false);
      setCombineProgress(null);
      setIsScanningErrors(false);
      setErrorScanProgress(null);
      setIsBuildingCustomerMapping(false);
      setCustomerMappingProgress(null);
      setIsLoadingCustomerMappingPage(false);
      setIsExportingCustomerMapping(false);
      setCustomerMappingExportProgress(null);
      activeAllExportKeyRef.current = null;
      exportQueueRef.current = [];
      setQueuedAllExportKeys([]);
      setActiveAllExportKey(null);
      setAllExportProgress(null);
      setIsLoadingAllExportPreview(false);
      if (isFatal) {
        setAllExportError(message);
      }
      setIsLoadingOrderedCustomer(false);
      setIsFixingSingleErrors(false);
      setReferenceLoading(createReferenceRoleRecord(false));
      setReferenceProgress(createReferenceRoleRecord(null));
      setWrapupModal((prev) => ({ ...prev, isLoading: false, progress: null }));
      setCombinerWrapupData((prev) => ({ ...prev, isLoading: false, progress: null }));
      if (activeTabRef.current === 'combiner') {
        setCombineError(message);
        setOrderedCustomerError(message);
      } else {
        setParseError(message);
      }
      showToast(message);
    };

    worker.onerror = (event) => {
      handleWorkerFailure(event.message || 'Background worker failed unexpectedly.', true);
    };

    worker.onmessageerror = () => {
      handleWorkerFailure('Failed to transfer data from background worker.', true);
    };

    return worker;
  }, [showToast, ensureDefaultWrapupMappingLoaded, resolveCombineAllWaiters]);

  // Purge any legacy persisted data on startup and clean up timers/workers on unmount
  useEffect(() => {
    purgeLegacyStoredData();
    return () => {
      if (toastTimerRef.current) window.clearTimeout(toastTimerRef.current);
      if (exportToastTimerRef.current) window.clearTimeout(exportToastTimerRef.current);
      if (combinerPoolModulePromise) {
        void combinerPoolModulePromise.then((pool) => pool.destroyCombinerPool());
      }
      if (rawZipWorkerRef.current) {
        rawZipWorkerRef.current.terminate();
        rawZipWorkerRef.current = null;
      }
      if (workerRef.current) {
        workerRef.current.terminate();
        workerRef.current = null;
      }
    };
  }, []);

  // Store latest columns/strategy/overrides so pagination requests stay fresh
  const columnsRef = useRef(columns);
  const globalErrorRef = useRef(globalErrorHandling);
  const singleOverridesRef = useRef(singleOverrides);
  const singleWrapupMapRef = useRef(singleWrapupMap);
  const combinerColumnsRef = useRef(combinerColumns);
  const combinerAutoFixRef = useRef(combinerAutoFix);
  columnsRef.current = columns;
  globalErrorRef.current = globalErrorHandling;
  singleOverridesRef.current = singleOverrides;
  singleWrapupMapRef.current = singleWrapupMap;
  combinerColumnsRef.current = combinerColumns;
  combinerAutoFixRef.current = combinerAutoFix;

  // Keep combined unified column formatting schema synced when files or Apply rules change
  const combinerHeadersSig = useMemo(
    () =>
      combinerFiles
        .map((f) => `${f.id}:${(f.headers ?? []).join(',')}`)
        .join('|'),
    [combinerFiles]
  );

  useEffect(() => {
    if (combinerFiles.length === 0) {
      setCombinerColumns([]);
      setCombinerSelectedColId(null);
      return;
    }
    let cancelled = false;
    void computeCombinerColumnsSchema(
      combinerFiles,
      combinerApplyRules,
      combinerColumnsRef.current
    ).then((nextCols) => {
      if (!cancelled && nextCols.length > 0) {
        setCombinerColumns(nextCols);
      }
    });
    return () => {
      cancelled = true;
    };
  }, [combinerHeadersSig, combinerApplyRules, combinerFiles.length]);

  // Request active page from worker when pagination or filters change
  useEffect(() => {
    if (!meta || !workerRef.current) return;
    const reqId = ++pageReqIdRef.current;
    const start = (page - 1) * pageSize;

    if (errorsOnly || searchQuery.trim() || resolvedSingleColFilters.length > 0) {
      setIsLoadingPage(true);
    }

    workerRef.current.postMessage({
      type: 'GET_PAGE',
      requestId: reqId,
      start,
      count: pageSize,
      search: searchQuery,
      errorsOnly,
      columns: columnsRef.current,
      globalStrategy: globalErrorRef.current,
      overrides: singleOverridesRef.current,
      wrapupMap: singleWrapupMapRef.current,
      columnFilters: resolvedSingleColFilters,
    });
  }, [meta, page, pageSize, searchQuery, errorsOnly, resolvedSingleColFilters]);

  // Invalidate cached column filter unique values when schema, strategy, overrides, or wrap-up mapping change
  useEffect(() => {
    setSingleColUniqueValues({});
    singleColUniqueReqMapRef.current.clear();
  }, [columns, globalErrorHandling, singleOverrides, singleWrapupMap]);

  // Re-filter in worker when Errors Only or column filters are actively enabled and schema/strategy/wrapupMap changes
  useEffect(() => {
    if (!meta || !workerRef.current || (!errorsOnly && resolvedSingleColFilters.length === 0)) return;
    const reqId = ++pageReqIdRef.current;
    setIsLoadingPage(true);
    workerRef.current.postMessage({
      type: 'GET_PAGE',
      requestId: reqId,
      start: (page - 1) * pageSize,
      count: pageSize,
      search: searchQuery,
      errorsOnly,
      columns,
      globalStrategy: globalErrorHandling,
      overrides: singleOverrides,
      wrapupMap: singleWrapupMap,
      columnFilters: resolvedSingleColFilters,
    });
  }, [columns, globalErrorHandling, singleWrapupMap]); // eslint-disable-line react-hooks/exhaustive-deps

  // Background non-blocking error row count & preview scan for File Data Organizer
  useEffect(() => {
    if (!meta || meta.isCountingRows || columns.length === 0) return;
    if (skipNextSingleErrorScanRef.current) {
      skipNextSingleErrorScanRef.current = false;
      return;
    }
    const worker = workerRef.current;
    if (!worker) return;
    const timer = window.setTimeout(() => {
      const scanId = ++singleErrorScanIdRef.current;
      setIsScanningSingleErrors(true);
      setSingleErrorScanPct(0);
      worker.postMessage({
        type: 'SCAN_SINGLE_ERRORS',
        requestId: scanId,
        columns,
        overrides: singleOverrides,
      });
    }, 250);
    return () => window.clearTimeout(timer);
  }, [meta?.fileName, meta?.activeSheet, meta?.isCountingRows, meta?.rowCount, columns, singleOverrides]); // eslint-disable-line react-hooks/exhaustive-deps

  const handleFileSelected = useCallback(
    (file: File) => {
      try {
        prefetchOrganizerChunks();
        const worker = ensureWorker();
        singleFileRef.current = file;
        setIsParsing(true);
        setParseError(null);
        setParseProgress({ phase: 'Opening file…', rowsLoaded: 0, percent: 2 });
        worker.postMessage({ type: 'PARSE_FILE', file });
      } catch (err) {
        setIsParsing(false);
        setParseProgress(null);
        setParseError(err instanceof Error ? err.message : 'Failed to start file parsing.');
      }
    },
    [ensureWorker]
  );

  const handleLoadSample = useCallback(() => {
    try {
      prefetchOrganizerChunks();
      const worker = ensureWorker();
      singleFileRef.current = null;
      setIsParsing(true);
      setParseError(null);
      void import('./utils/sampleData')
        .then(({ buildSamplePayload }) => {
          if (workerRef.current !== worker) return;
          const payload = buildSamplePayload();
          worker.postMessage({
            type: 'LOAD_SAMPLE',
            meta: payload.meta,
            headers: payload.headers,
            rows: payload.rows,
          });
        })
        .catch((err) => {
          if (workerRef.current !== worker) return;
          setIsParsing(false);
          setParseProgress(null);
          setParseError(err instanceof Error ? err.message : 'Failed to load sample dataset.');
        });
    } catch (err) {
      setIsParsing(false);
      setParseProgress(null);
      setParseError(err instanceof Error ? err.message : 'Failed to load sample dataset.');
    }
  }, [ensureWorker]);

  const handleSelectSheet = useCallback(
    (sheetName: string) => {
      try {
        prefetchOrganizerChunks();
        const worker = ensureWorker();
        setShowSheetPicker(false);
        setIsParsing(true);
        setParseProgress({ phase: `Loading "${sheetName}"…`, rowsLoaded: 0 });
        worker.postMessage({ type: 'SELECT_SHEET', sheetName });
      } catch (err) {
        setIsParsing(false);
        setParseProgress(null);
        setParseError(err instanceof Error ? err.message : `Failed to load sheet "${sheetName}".`);
      }
    },
    [ensureWorker]
  );

  const performExplicitResetAndReload = useCallback(
    (opts?: { scope?: 'all' | 'organizer' | 'combiner' | 'tsCallCombine'; toastMessage?: string }) => {
      const scope = opts?.scope ?? 'all';
      try {
        terminateAllWorkersAndPools();
        if (scope === 'all' || scope === 'organizer') {
          clearOrganizerOnlyState();
        }
        if (scope === 'all' || scope === 'combiner') {
          clearCombinerOnlyState();
        }
        if (scope === 'all' || scope === 'tsCallCombine') {
          setTsCombineResetSignal((s) => s + 1);
          setTsCombineHasWork(false);
        }
        clearReferenceAndCustomerMappingState();
        setPreviewModalOpen(false);
        setPreviewTarget({ file: null, title: '', roleLabel: undefined });
        setSwitchedWithActiveWork(false);
        setResetConfirmOpen(false);
        if (opts?.toastMessage) {
          showToast(opts.toastMessage);
        }
      } catch (err) {
        console.error('Error during clear all:', err);
        setParseError(err instanceof Error ? err.message : 'Failed to clear workspace state.');
      } finally {
        // Ensure no loading flag stays stuck after clearing
        setIsParsing(false);
        setIsExporting(false);
        setIsCombining(false);
        setIsCombiningAll(false);
        setIsScanningErrors(false);
        setIsScanningSingleErrors(false);
        setIsFixingErrors(false);
        setIsFixingSingleErrors(false);
        setIsBuildingCustomerMapping(false);
        setIsExportingCustomerMapping(false);
        setIsLoadingPage(false);
        setIsLoadingCombinerPreview(false);
        setIsLoadingCustomerMappingPage(false);
        setIsLoadingOrderedCustomer(false);
        setIsLoadingAllExportPreview(false);
        setResetConfirmOpen(false);
      }
    },
    [
      terminateAllWorkersAndPools,
      clearOrganizerOnlyState,
      clearCombinerOnlyState,
      clearReferenceAndCustomerMappingState,
      showToast,
    ]
  );

  const handleReset = useCallback(() => {
    performExplicitResetAndReload({
      scope: 'all',
      toastMessage: 'All uploaded files and results cleared.',
    });
  }, [performExplicitResetAndReload]);

  const handleUpdateColumn = useCallback(
    (colId: string, patch: Partial<ColumnConfig>) => {
      setColumns((prev) =>
        prev.map((col) => (col.id === colId ? { ...col, ...patch } : col))
      );
    },
    []
  );

  const handleAutoDetectAll = useCallback(() => {
    if (!meta) return;
    const apply = (te: typeof import('./utils/typeEngine')) => {
      setColumns(te.createOrganizerDefaultColumns(meta.headers, sampleRowsRef.current, meta.fileName));
      showToast('Auto-detected column types');
    };
    if (typeEngineModuleCache) {
      apply(typeEngineModuleCache);
    } else {
      void loadTypeEngine().then(apply);
    }
  }, [meta, showToast]);

  const handleMapColumnSource = useCallback(
    (colId: string, sourceIndex: number) => {
      if (!meta) return;
      const samples = sampleRowsRef.current;
      const apply = (te: typeof import('./utils/typeEngine') | null) => {
        setColumns((prev) =>
          prev.map((col) => {
            if (col.id !== colId) return col;
            const isTimePeriod = normalizeHeaderKey(col.name) === 'timeperiod';
            const isTalktimeMapping = normalizeHeaderKey(col.name) === 'talktimemapping';
            const isAutoComputedField = isTimePeriod || isTalktimeMapping;
            if (sourceIndex < 0) {
              return {
                ...col,
                index: -1,
                isComputed: isAutoComputedField,
                type: isTimePeriod
                  ? 'time_period'
                  : isTalktimeMapping
                    ? 'talktime_mapping'
                    : col.type,
              };
            }
            const srcHeader = meta.headers[sourceIndex] ?? '';
            const colSamples = samples.map((r) => r[sourceIndex] ?? '');
            const inf = te!.inferColumnType(colSamples, srcHeader);
            if (isTimePeriod) {
              const isMatchingTimePeriod = normalizeHeaderKey(srcHeader) === 'timeperiod';
              return {
                ...col,
                index: sourceIndex,
                isComputed: false,
                type: isMatchingTimePeriod ? 'time_period' : 'string',
                dateOrderHint: inf.dateOrderHint,
              };
            }
            if (isTalktimeMapping) {
              const srcKey = normalizeHeaderKey(srcHeader);
              const isMatchingTalkMap =
                srcKey === 'talktimemapping' ||
                srcKey === 'talktimeinsec' ||
                srcKey === 'talktimesec' ||
                srcKey === 'talktime';
              return {
                ...col,
                index: sourceIndex,
                isComputed: false,
                type: isMatchingTalkMap ? 'talktime_mapping' : 'string',
                dateOrderHint: inf.dateOrderHint,
              };
            }
            return {
              ...col,
              index: sourceIndex,
              isComputed: false,
              dateOrderHint: inf.dateOrderHint,
            };
          })
        );
      };

      if (sourceIndex < 0 || typeEngineModuleCache) {
        apply(typeEngineModuleCache);
      } else {
        void loadTypeEngine().then(apply);
      }
    },
    [meta]
  );

  const handleSetAllToText = useCallback(() => {
    setColumns((prev) =>
      prev.map((col) => (col.isComputed ? col : { ...col, type: 'string' }))
    );
    showToast('All columns set to Text');
  }, [showToast]);

  const handleUpdateSingleOverride = useCallback(
    (rowIndex: number, colIndex: number, value: string) => {
      const key = String(rowIndex);
      setSingleOverrides((prev) => ({
        ...prev,
        [key]: {
          ...(prev[key] ?? {}),
          [colIndex]: value,
        },
      }));
    },
    []
  );

  const handleBulkUpdateSingleOverrides = useCallback(
    (updates: { rowIndex: number; colIndex: number; value: string }[]) => {
      setSingleOverrides((prev) => {
        const next: RowOverrideMap = { ...prev };
        for (const u of updates) {
          const key = String(u.rowIndex);
          next[key] = {
            ...(next[key] ?? {}),
            [u.colIndex]: u.value,
          };
        }
        return next;
      });
      showToast(`Updated ${updates.length} cell${updates.length === 1 ? '' : 's'}`);
    },
    [showToast]
  );

  const handleFixAllSingleErrors = useCallback(() => {
    if (!metaRef.current || !workerRef.current) return;
    const reqId = ++singleFixAllReqIdRef.current;
    setIsFixingSingleErrors(true);
    workerRef.current.postMessage({
      type: 'FIX_SINGLE_ERRORS',
      requestId: reqId,
      columns: columnsRef.current,
      globalStrategy: globalErrorRef.current,
      overrides: singleOverridesRef.current,
    });
  }, []);

  const handleExport = useCallback(
    async (opts: {
      format: ExportFormat;
      fileName: string;
      includeBom: boolean;
    }) => {
      if (!meta) return;
      if (singleErrorRowCount > 0) {
        setExportModalFormat(null);
        showToast(`Error found — fix ${singleErrorRowCount.toLocaleString()} error${singleErrorRowCount === 1 ? '' : 's'} before exporting.`);
        return;
      }
      // Close the Rename popup immediately upon confirmation
      setExportModalFormat(null);
      setExportError(null);

      const sanitizedBase = sanitizeExportBaseName(opts.fileName || meta.fileName);
      const sanitizedFileName = `${sanitizedBase}.${opts.format}`;
      const normalizedOpts = { ...opts, fileName: sanitizedFileName };
      lastExportOptsRef.current = normalizedOpts;
      const finalFileName = getUniqueExportName(sanitizedFileName, opts.format);

      // 1. Synchronous client-side generation if dataset is available on main thread
      if (
        sampleRowsRef.current.length > 0 &&
        sampleRowsRef.current.length >= meta.rowCount &&
        opts.format === 'csv'
      ) {
        try {
          const { buildInstantCsvBlob } = await loadInstantExport();
          const instantResult = buildInstantCsvBlob(
            columns,
            sampleRowsRef.current,
            opts.includeBom,
            singleOverrides,
            singleWrapupMap,
            globalErrorHandling,
            {
              search: searchQueryRef.current,
              errorsOnly: errorsOnlyRef.current,
              columnFilters: resolvedSingleColFiltersRef.current,
            }
          );
          triggerDownloadLazy(instantResult.blob, finalFileName);
          lastExportOptsRef.current = null;
          setLastOrganizerExport({
            fileName: finalFileName,
            rowCount: instantResult.exportedRows,
            format: opts.format,
          });
          setOrganizerSubTab((prev) => (prev === 'filePreview' ? 'filePreview' : 'filesFolders'));
          showCompactExportToast({ phase: 'Done', percent: 100, done: true });
          showToast(
            instantResult.duplicatesRemoved > 0
              ? `Downloaded ${finalFileName} (${instantResult.duplicatesRemoved.toLocaleString()} duplicates removed)`
              : `Downloaded ${finalFileName}`
          );
        } catch (err) {
          const message =
            err instanceof Error && err.message ? err.message : 'Failed to export CSV file.';
          setIsExporting(false);
          setExportProgress(null);
          setExportError({ message, opts: normalizedOpts });
          lastExportOptsRef.current = null;
          showToast(message);
        }
        return;
      }

      // 2. High-speed worker streaming export pipeline with single live % progress indicator
      try {
        const worker = ensureWorker();
        setIsExporting(true);
        setExportProgress({
          phase: opts.format === 'csv' ? 'Exporting CSV…' : 'Building Excel workbook…',
          rowsLoaded: 0,
          percent: 1,
        });

        worker.postMessage({
          type: 'EXPORT',
          columns,
          globalStrategy: globalErrorHandling,
          format: opts.format,
          fileName: finalFileName,
          includeBom: opts.includeBom,
          overrides: singleOverrides,
          fileHandle: undefined,
          wrapupMap: singleWrapupMap,
          search: searchQueryRef.current,
          errorsOnly: errorsOnlyRef.current,
          columnFilters: resolvedSingleColFiltersRef.current,
        });
      } catch (err) {
        const message =
          err instanceof Error && err.message ? err.message : 'Failed to start export.';
        setIsExporting(false);
        setExportProgress(null);
        setExportError({ message, opts: normalizedOpts });
        lastExportOptsRef.current = null;
        showToast(message);
      }
    },
    [meta, columns, globalErrorHandling, singleOverrides, singleWrapupMap, singleErrorRowCount, showToast, showCompactExportToast, ensureWorker]
  );

  const handleRequestSingleColUniqueValues = useCallback(
    (colId: string, colIdx: number) => {
      const worker = workerRef.current;
      if (!worker || !metaRef.current) return;
      const existing = singleColUniqueValues[colId];
      if (existing && (existing.loading || existing.values.length > 0)) return;
      const reqId = ++singleColUniqueReqIdRef.current;
      singleColUniqueReqMapRef.current.set(reqId, colId);
      setSingleColUniqueValues((prev) => ({
        ...prev,
        [colId]: { loading: true, values: [], totalUnique: 0, truncated: false },
      }));
      worker.postMessage({
        type: 'GET_SINGLE_COL_UNIQUE_VALUES',
        requestId: reqId,
        colIdx,
        columns: columnsRef.current,
        globalStrategy: globalErrorRef.current,
        overrides: singleOverridesRef.current,
        wrapupMap: singleWrapupMapRef.current,
      });
    },
    [singleColUniqueValues]
  );

  const handleChangeSingleColFilter = useCallback((colId: string, values: string[]) => {
    setSingleColFilters((prev) => {
      if (!values || values.length === 0) {
        if (!(colId in prev)) return prev;
        const next = { ...prev };
        delete next[colId];
        return next;
      }
      return { ...prev, [colId]: values };
    });
    setPage(1);
  }, []);

  const handleClearSingleColFilters = useCallback(() => {
    setSingleColFilters({});
    setPage(1);
  }, []);

  const handleLoadReferenceFile = useCallback(
    (role: ReferenceFileRole, file: File) => {
      setReferenceFilesRaw((prev) => ({ ...prev, [role]: file }));
      const worker = ensureWorker();
      setReferenceLoading((prev) => ({ ...prev, [role]: true }));
      setReferenceProgress((prev) => ({
        ...prev,
        [role]: {
          percent: 0,
          rowsLoaded: 0,
          bytesRead: 0,
          totalBytes: file.size,
          fileName: file.name,
        },
      }));
      setReferenceErrors((prev) => ({ ...prev, [role]: null }));
      if (role === 'ordered') {
        setIsLoadingOrderedCustomer(true);
        setOrderedCustomerError(null);
      }
      if (Object.keys(customLeadStatusMapRef.current).length > 0) {
        worker.postMessage({
          type: 'SET_LEAD_STATUS_MAPPING',
          mapping: customLeadStatusMapRef.current,
        });
      }
      worker.postMessage({ type: 'LOAD_REFERENCE_FILE', role, file });
    },
    [ensureWorker]
  );

  const handleClearReferenceFile = useCallback((role: ReferenceFileRole) => {
    setReferenceFilesRaw((prev) => {
      if (!(role in prev)) return prev;
      const next = { ...prev };
      delete next[role];
      return next;
    });
    setReferenceErrors((prev) => ({ ...prev, [role]: null }));
    setExtraFolderPaths((prev) => {
      if (!(role in prev)) return prev;
      const next = { ...prev };
      delete next[role];
      return next;
    });
    if (role === 'ordered') setOrderedCustomerError(null);
    if (!workerRef.current) {
      setReferenceFiles((prev) => ({ ...prev, [role]: null }));
      if (role === 'ordered') setOrderedCustomerRef(null);
      return;
    }
    workerRef.current.postMessage({ type: 'CLEAR_REFERENCE_FILE', role });
  }, []);

  const handleToggleAllCityColdFixed = useCallback(() => {
    setAllCityColdFixed((prev) => {
      const next = !prev;
      showToast(
        next
          ? 'All City Cold.csv is now Fixed (kept across folder re-selections)'
          : 'All City Cold.csv unlocked (folder selection can update it)'
      );
      return next;
    });
  }, [showToast]);

  const handleSelectReferenceFolder = useCallback(
    async (fileList: FileList | File[]) => {
      const filesSnapshot = Array.from(fileList);
      const spreadsheetCount = filesSnapshot.filter(
        (f) => !f.name.startsWith('~$') && /\.(xlsx|xls|csv)$/i.test(f.name)
      ).length;

      if (filesSnapshot.length === 0) {
        setExtraFolderStatus({
          kind: 'warning',
          folderName: null,
          message: 'No files were returned from the folder selection.',
          missingRoles: [
            'mainCohort',
            'allCityCold',
            'metabaseDnd',
            'kamTagged',
            'manualExclude',
            'only_telesales_and_kam_order',
          ],
          scannedSpreadsheetCount: 0,
        });
        return;
      }

      const { pickThreeReferenceFilesFromList } = await loadLeadStatusMapping();
      const keepFixed =
        allCityColdFixedRef.current && referenceFilesRef.current.allCityCold !== null;
      const picked = pickThreeReferenceFilesFromList(filesSnapshot, {
        keepFixedAllCityCold: keepFixed,
      });

      if (picked.folderName) {
        setExtraFolderName(picked.folderName);
      }

      const loadedNames: string[] = [];
      const updatedPaths: ExtraFolderPathsMap = {};
      if (picked.mainCohort) {
        handleLoadReferenceFile('mainCohort', picked.mainCohort);
        loadedNames.push(`Main Cohort: ${picked.mainCohort.name}`);
        if (picked.matchedPaths.mainCohort) updatedPaths.mainCohort = picked.matchedPaths.mainCohort;
      }
      if (picked.allCityCold) {
        handleLoadReferenceFile('allCityCold', picked.allCityCold);
        loadedNames.push(`All City Cohort: ${picked.allCityCold.name}`);
        if (picked.matchedPaths.allCityCold) {
          updatedPaths.allCityCold = picked.matchedPaths.allCityCold;
        }
      }
      if (picked.metabaseDnd) {
        handleLoadReferenceFile('metabaseDnd', picked.metabaseDnd);
        loadedNames.push(`Metabase DND List: ${picked.metabaseDnd.name}`);
        if (picked.matchedPaths.metabaseDnd) {
          updatedPaths.metabaseDnd = picked.matchedPaths.metabaseDnd;
        }
      }
      if (picked.kamTagged) {
        handleLoadReferenceFile('kamTagged', picked.kamTagged);
        loadedNames.push(`KAM Tagged Customer List: ${picked.kamTagged.name}`);
        if (picked.matchedPaths.kamTagged) {
          updatedPaths.kamTagged = picked.matchedPaths.kamTagged;
        }
      }
      if (picked.manualExclude) {
        handleLoadReferenceFile('manualExclude', picked.manualExclude);
        loadedNames.push(`Manual Exclude List: ${picked.manualExclude.name}`);
        if (picked.matchedPaths.manualExclude) {
          updatedPaths.manualExclude = picked.matchedPaths.manualExclude;
        }
      }
      if (picked.only_telesales_and_kam_order) {
        handleLoadReferenceFile(
          'only_telesales_and_kam_order',
          picked.only_telesales_and_kam_order
        );
        loadedNames.push(
          `Only Telesales & KAM Order: ${picked.only_telesales_and_kam_order.name}`
        );
        if (picked.matchedPaths.only_telesales_and_kam_order) {
          updatedPaths.only_telesales_and_kam_order =
            picked.matchedPaths.only_telesales_and_kam_order;
        }
      }

      if (Object.keys(updatedPaths).length > 0) {
        setExtraFolderPaths((prev) => ({ ...prev, ...updatedPaths }));
      }

      const missingRoles: OrganizerCohortRole[] = [];
      if (!picked.mainCohort && !referenceFilesRef.current.mainCohort) {
        missingRoles.push('mainCohort');
      }
      if (!picked.allCityCold && !keepFixed && !referenceFilesRef.current.allCityCold) {
        missingRoles.push('allCityCold');
      }
      if (!picked.metabaseDnd && !referenceFilesRef.current.metabaseDnd) {
        missingRoles.push('metabaseDnd');
      }
      if (!picked.kamTagged && !referenceFilesRef.current.kamTagged) {
        missingRoles.push('kamTagged');
      }
      if (!picked.manualExclude && !referenceFilesRef.current.manualExclude) {
        missingRoles.push('manualExclude');
      }
      if (
        !picked.only_telesales_and_kam_order &&
        !referenceFilesRef.current.only_telesales_and_kam_order
      ) {
        missingRoles.push('only_telesales_and_kam_order');
      }

      const folderPrefix = picked.folderName ? `[${picked.folderName}] ` : '';
      const roleLabelMap: Record<OrganizerCohortRole, string> = {
        mainCohort: 'Main Cohort',
        allCityCold: 'All City Cohort',
        metabaseDnd: 'Metabase DND List',
        kamTagged: 'KAM Tagged Customer List',
        manualExclude: 'Manual Exclude List',
        only_telesales_and_kam_order: 'Only Telesales & KAM Order',
      };
      const missingLabels = missingRoles.map((r) => roleLabelMap[r]);

      if (loadedNames.length > 0 && missingRoles.length === 0) {
        const message = keepFixed
          ? `${folderPrefix}Loaded ${loadedNames.join(' · ')} (kept fixed All City Cohort).`
          : `${folderPrefix}Auto-detected and loaded ${loadedNames.join(' · ')}.`;
        setExtraFolderStatus({
          kind: 'success',
          folderName: picked.folderName,
          message,
          missingRoles: [],
          scannedSpreadsheetCount: spreadsheetCount,
        });
        showToast(message);
      } else if (loadedNames.length > 0 && missingRoles.length > 0) {
        const message = `${folderPrefix}Loaded ${loadedNames.join(' · ')}. Missing: ${missingLabels.join(', ')} (scanned ${spreadsheetCount} spreadsheet${spreadsheetCount === 1 ? '' : 's'}).`;
        setExtraFolderStatus({
          kind: 'warning',
          folderName: picked.folderName,
          message,
          missingRoles,
          scannedSpreadsheetCount: spreadsheetCount,
        });
        showToast(message);
      } else if (keepFixed) {
        const message = `${folderPrefix}No matching extra required files found among ${spreadsheetCount} spreadsheet${spreadsheetCount === 1 ? '' : 's'} (kept fixed All City Cohort).`;
        setExtraFolderStatus({
          kind: 'warning',
          folderName: picked.folderName,
          message,
          missingRoles,
          scannedSpreadsheetCount: spreadsheetCount,
        });
        showToast(message);
      } else {
        const message =
          spreadsheetCount === 0
            ? `${folderPrefix}No .xlsx, .xls, or .csv files found in that selection.`
            : `${folderPrefix}No matching required data files found among ${spreadsheetCount} spreadsheet${spreadsheetCount === 1 ? '' : 's'}.`;
        setExtraFolderStatus({
          kind: 'error',
          folderName: picked.folderName,
          message,
          missingRoles: [
            'mainCohort',
            'allCityCold',
            'metabaseDnd',
            'kamTagged',
            'manualExclude',
            'only_telesales_and_kam_order',
          ],
          scannedSpreadsheetCount: spreadsheetCount,
        });
        showToast(message);
      }
    },
    [handleLoadReferenceFile, showToast]
  );

  const handleApplyLeadStatusMapping = useCallback(
    (nextCustomMap: LeadStatusMapping) => {
      setLeadStatusMappingError(null);
      setCustomLeadStatusMap(nextCustomMap);
      if (workerRef.current) {
        try {
          workerRef.current.postMessage({
            type: 'SET_LEAD_STATUS_MAPPING',
            mapping: nextCustomMap,
          });
        } catch (err) {
          const message =
            err instanceof Error && err.message
              ? err.message
              : 'Failed to apply lead status mapping.';
          setLeadStatusMappingError(message);
          showToast(message);
          throw err;
        }
      }
    },
    [showToast]
  );

  const handleLoadOrderedCustomerFile = useCallback(
    (file: File) => handleLoadReferenceFile('ordered', file),
    [handleLoadReferenceFile]
  );

  const handleClearOrderedCustomerFile = useCallback(
    () => handleClearReferenceFile('ordered'),
    [handleClearReferenceFile]
  );

  // Combined Organized File handlers
  const handleAddCombinerFiles = useCallback(
    async (fileList: FileList | File[], opts?: { skipReferenceRouting?: boolean }) => {
      const incoming = Array.from(fileList).filter(
        (file) => !file.name.startsWith('~$') && /\.(xlsx|xls|csv)$/i.test(file.name)
      );
      if (incoming.length === 0) {
        setCombineError('Please select .xlsx, .xls, or .csv files.');
        return;
      }

      const { classifyReferenceFileRole } = await loadLeadStatusMapping();
      const regularFiles: File[] = [];
      if (opts?.skipReferenceRouting) {
        regularFiles.push(...incoming);
      } else {
        for (const f of incoming) {
          const refRole = classifyReferenceFileRole(f.name);
          if (refRole) {
            if (
              refRole === 'allCityCold' &&
              allCityColdFixedRef.current &&
              referenceFilesRef.current.allCityCold !== null
            ) {
              continue;
            }
            handleLoadReferenceFile(refRole, f);
          } else {
            regularFiles.push(f);
          }
        }
      }

      if (regularFiles.length === 0) {
        setCombineError(null);
        return;
      }

      setCombineError(null);
      setUploadCompleted(false);
      combineAllTokenRef.current++;
      combineAllPreviewRangeRef.current = null;
      setIsCombiningAll(false);
      setCombineAllProgress(null);
      initialCombinerErrorCountRef.current = null;
      setInitialCombinerErrorCount(null);
      setHasScannedErrors(false);
      setCustomerMappingStale(true);
      const newItems: CombinerFileItem[] = regularFiles.map((file) => {
        const lower = file.name.toLowerCase();
        const fileExt: 'xlsx' | 'xls' | 'csv' = lower.endsWith('.csv')
          ? 'csv'
          : lower.endsWith('.xls')
            ? 'xls'
            : 'xlsx';
        return {
          id: `comb_${++combinerIdCounterRef.current}_${Date.now()}`,
          file,
          fileExt,
          status: 'queued',
          progress: 0,
        };
      });
      setCombinerFiles((prev) =>
        opts?.skipReferenceRouting
          ? [...prev, ...newItems]
          : [...prev.filter((it) => !classifyReferenceFileRole(it.file.name)), ...newItems]
      );

      if (newItems.length > 1) {
        const inspectStartedAt = Date.now();
        setInspectBatchProgress({
          completedFiles: 0,
          totalFiles: newItems.length,
          rowsLoaded: 0,
          percent: 2,
          startedAt: inspectStartedAt,
        });
        void loadCombinerPool().then(({ runPooledInspect }) =>
          runPooledInspect(
            newItems.map((it) => ({ id: it.id, file: it.file })),
          {
            onFileProgress: (upd) => {
              setCombinerFiles((prev) =>
                prev.map((item) =>
                  item.id === upd.id
                    ? {
                        ...item,
                        status: upd.status,
                        progress: upd.progress,
                        rowCount: upd.rowCount !== undefined ? upd.rowCount : item.rowCount,
                        headers: upd.headers !== undefined ? upd.headers : item.headers,
                        formatReport:
                          upd.formatReport !== undefined ? upd.formatReport : item.formatReport,
                        minDate: upd.minDate !== undefined ? upd.minDate : item.minDate,
                        maxDate: upd.maxDate !== undefined ? upd.maxDate : item.maxDate,
                        minTimestamp:
                          upd.minTimestamp !== undefined ? upd.minTimestamp : item.minTimestamp,
                        maxTimestamp:
                          upd.maxTimestamp !== undefined ? upd.maxTimestamp : item.maxTimestamp,
                        error: upd.error,
                      }
                    : item
                )
              );
            },
            onBatchProgress: (prog) => {
              setInspectBatchProgress({ ...prog, startedAt: inspectStartedAt });
            },
            onComplete: (summary) => {
              setInspectBatchProgress(null);
              if (summary.cachedMetas.length > 0) {
                const cachedById = new Map(summary.cachedMetas.map((m) => [m.id, m]));
                setCombinerFiles((prev) =>
                  prev.map((item) => {
                    const m = cachedById.get(item.id);
                    return m
                      ? {
                          ...item,
                          minDate: m.minDate ?? item.minDate,
                          maxDate: m.maxDate ?? item.maxDate,
                          minTimestamp: m.minTimestamp ?? item.minTimestamp,
                          maxTimestamp: m.maxTimestamp ?? item.maxTimestamp,
                        }
                      : item;
                  })
                );
                ensureWorker().postMessage({
                  type: 'SYNC_COMBINER_INDEX_CACHE',
                  items: summary.cachedMetas,
                });
              }
              if (summary.errorCount > 0) {
                setUploadCompleted(false);
                setCombineError(
                  `Uploaded ${summary.successCount}/${summary.totalFiles} files (${summary.errorCount} failed)`
                );
              } else {
                setCombineError(null);
                setUploadCompleted(true);
              }
            },
            onError: (message) => {
              setInspectBatchProgress(null);
              setCombineError(message);
              showToast(message);
            },
          }
        ));
      } else {
        setInspectBatchProgress({
          completedFiles: 0,
          totalFiles: 1,
          rowsLoaded: 0,
          percent: 3,
          startedAt: Date.now(),
        });
        ensureWorker().postMessage({
          type: 'INSPECT_FILES',
          items: newItems.map((it) => ({ id: it.id, file: it.file })),
        });
      }
    },
    [showToast, handleLoadOrderedCustomerFile, ensureWorker]
  );

  // Deferred selection handlers (keep Required Data Folder & Call Details in separate buckets)
  const handleStageCombinerFiles = useCallback(
    async (
      fileList: StagedFileInput,
      opts?: { referenceOnly?: boolean; mainOnly?: boolean }
    ) => {
      const normalizedEntries: Array<{ file: File; relativePath: string }> = Array.from(
        fileList as ArrayLike<File | { file: File; relativePath?: string }>
      ).map((entry) => {
        if (entry instanceof File) {
          const rel = (
            (entry as File & { webkitRelativePath?: string }).webkitRelativePath || entry.name
          ).replace(/\\/g, '/');
          return { file: entry, relativePath: rel };
        }
        const rel = (
          entry.relativePath ||
          (entry.file as File & { webkitRelativePath?: string }).webkitRelativePath ||
          entry.file.name
        ).replace(/\\/g, '/');
        return { file: entry.file, relativePath: rel };
      });

      const validEntries: Array<{ file: File; relativePath: string }> = [];
      const zipEntries: Array<{ file: File; relativePath: string }> = [];
      for (const it of normalizedEntries) {
        if (it.file.name.startsWith('~$')) continue;
        if (/\.(xlsx|xls|csv)$/i.test(it.file.name)) {
          validEntries.push(it);
        } else if (!opts?.referenceOnly && /\.zip$/i.test(it.file.name)) {
          zipEntries.push(it);
        }
      }

      if (zipEntries.length > 0) {
        try {
          const { extractCsvFilesFromZip } = await import('./utils/zipReader');
          for (const ze of zipEntries) {
            const extracted = await extractCsvFilesFromZip(ze.file, (statusMsg) => {
              showToast(statusMsg);
            });
            for (const csvFile of extracted) {
              validEntries.push({
                file: csvFile,
                relativePath: `${ze.relativePath}/${csvFile.name}`,
              });
            }
          }
        } catch (err) {
          const message =
            err instanceof Error && err.message
              ? err.message
              : 'Could not extract CSV from the selected ZIP file.';
          setCombineError(message);
          showToast(message);
          if (validEntries.length === 0) return;
        }
      }

      if (validEntries.length === 0) {
        const message = opts?.referenceOnly
          ? 'Invalid Required Data Folder selection: no .xlsx, .xls, or .csv files found. Expected: Main Cohort, All City Cohort, Metabase DND List, KAM Tagged Customer List, Manual Exclude List, Only Telesales & KAM Order.'
          : 'Please select .xlsx, .xls, .csv, or .zip files.';
        setCombineError(message);
        if (opts?.referenceOnly) {
          setPendingRequiredFiles({});
          setExtraFolderStatus({
            kind: 'error',
            folderName: null,
            message,
            missingRoles: [
              'mainCohort',
              'allCityCold',
              'metabaseDnd',
              'kamTagged',
              'manualExclude',
              'only_telesales_and_kam_order',
            ],
            scannedSpreadsheetCount: 0,
          });
          showToast(message);
        }
        return;
      }

      const toFileExt = (name: string): 'xlsx' | 'xls' | 'csv' => {
        const lower = name.toLowerCase();
        return lower.endsWith('.csv') ? 'csv' : lower.endsWith('.xls') ? 'xls' : 'xlsx';
      };

      const { pickThreeReferenceFilesFromList } = await loadLeadStatusMapping();
      const keepFixed =
        allCityColdFixedRef.current && referenceFilesRef.current.allCityCold !== null;

      const reqIncoming: Array<{
        file: File;
        relativePath: string;
        role: OrganizerCohortRole;
      }> = [];
      const mainIncoming: Array<{
        file: File;
        relativePath: string;
      }> = [];

      if (opts?.referenceOnly) {
        const invalidExtFiles = normalizedEntries.filter(
          (it) => !it.file.name.startsWith('~$') && !/\.(xlsx|xls|csv)$/i.test(it.file.name)
        );
        const pathByFile = new Map<File, string>();
        for (const e of validEntries) pathByFile.set(e.file, e.relativePath);
        const picked = pickThreeReferenceFilesFromList(
          validEntries.map((e) => e.file),
          { keepFixedAllCityCold: keepFixed }
        );
        if (picked.folderName) {
          setExtraFolderName(picked.folderName);
        }
        for (const slot of EXTRA_REQUIRED_FILE_SLOTS) {
          const pickedFile = picked[slot.role];
          if (pickedFile) {
            reqIncoming.push({
              file: pickedFile,
              relativePath:
                pathByFile.get(pickedFile) ||
                picked.matchedPaths[slot.role] ||
                pickedFile.name,
              role: slot.role,
            });
          }
        }
        if (Object.keys(picked.matchedPaths).length > 0) {
          setExtraFolderPaths((prev) => ({ ...prev, ...picked.matchedPaths }));
        }
        if (reqIncoming.length === 0) {
          setPendingRequiredFiles({});
          const sampleBad = [...picked.otherFiles, ...invalidExtFiles.map((e) => e.file)]
            .slice(0, 3)
            .map((f) => f.name)
            .join(', ');
          const message = keepFixed
            ? `Invalid Required Data Folder selection${sampleBad ? ` (${sampleBad})` : ''}. No matching files found (kept fixed All City Cohort). Expected: Main Cohort, Metabase DND List, KAM Tagged Customer List, Manual Exclude List, Only Telesales & KAM Order.`
            : `Invalid Required Data Folder selection${sampleBad ? ` (${sampleBad})` : ''}. Expected: Main Cohort, All City Cohort, Metabase DND List, KAM Tagged Customer List, Manual Exclude List, Only Telesales & KAM Order.`;
          setCombineError(message);
          setExtraFolderStatus({
            kind: 'error',
            folderName: picked.folderName,
            message,
            missingRoles: keepFixed
              ? [
                  'mainCohort',
                  'metabaseDnd',
                  'kamTagged',
                  'manualExclude',
                  'only_telesales_and_kam_order',
                ]
              : [
                  'mainCohort',
                  'allCityCold',
                  'metabaseDnd',
                  'kamTagged',
                  'manualExclude',
                  'only_telesales_and_kam_order',
                ],
            scannedSpreadsheetCount: validEntries.length,
          });
          showToast(message);
          return;
        }

        const stagedRoles = new Set(reqIncoming.map((item) => item.role));
        const missingRoles = EXTRA_REQUIRED_FILE_SLOTS.map((slot) => slot.role).filter(
          (role) =>
            !stagedRoles.has(role) &&
            !(role === 'allCityCold' && keepFixed) &&
            !referenceFilesRef.current[role]
        );
        const totalIgnored = picked.otherFiles.length + invalidExtFiles.length;
        const folderPrefix = picked.folderName ? `[${picked.folderName}] ` : '';

        if (missingRoles.length === 0 && totalIgnored === 0) {
          setExtraFolderStatus({
            kind: 'success',
            folderName: picked.folderName,
            message: `${folderPrefix}Selected ${reqIncoming.length} required data file${reqIncoming.length === 1 ? '' : 's'} — click Upload to import.`,
            missingRoles: [],
            scannedSpreadsheetCount: validEntries.length,
          });
        } else {
          const parts: string[] = [
            `${folderPrefix}Selected ${reqIncoming.length} required data file${reqIncoming.length === 1 ? '' : 's'}`,
          ];
          if (missingRoles.length > 0) {
            parts.push(
              `Missing: ${missingRoles.map((r) => EXTRA_REQUIRED_ROLE_LABELS[r]).join(', ')}`
            );
          }
          if (totalIgnored > 0) {
            parts.push(`Ignored ${totalIgnored} other file${totalIgnored === 1 ? '' : 's'}`);
          }
          setExtraFolderStatus({
            kind: 'warning',
            folderName: picked.folderName,
            message: `${parts.join('. ')} — click Upload to import.`,
            missingRoles,
            scannedSpreadsheetCount: validEntries.length,
          });
        }
      } else {
        // Only explicit "Required Data Folder" selection auto-matches folder roles.
        for (const entry of validEntries) {
          mainIncoming.push(entry);
        }
      }

      if (reqIncoming.length === 0 && mainIncoming.length === 0) {
        showToast('No new eligible files found to add.');
        return;
      }

      setCombineError(null);
      let reqAddedCount = 0;
      if (reqIncoming.length > 0) {
        setPendingRequiredFiles((prev) => {
          const next: Partial<Record<OrganizerCohortRole, StagedImportFile>> = opts?.referenceOnly
            ? {}
            : { ...prev };
          for (const entry of reqIncoming) {
            next[entry.role] = {
              id: `staged_req_${++stagedIdCounterRef.current}_${Date.now()}`,
              file: entry.file,
              relativePath: entry.relativePath,
              fileExt: toFileExt(entry.file.name),
              role: entry.role,
            };
            reqAddedCount++;
          }
          return next;
        });
      }

      let mainAddedCount = 0;
      let skippedDupes = 0;
      if (mainIncoming.length > 0) {
        setPendingCallDetailsFiles((prev) => {
          const base = activeTabRef.current === 'organizer' ? [] : prev;
          const seen = new Set(
            base.map((it) => `${it.relativePath}|${it.file.size}|${it.file.lastModified}`)
          );
          const next = [...base];
          for (const entry of mainIncoming) {
            const sig = `${entry.relativePath}|${entry.file.size}|${entry.file.lastModified}`;
            if (seen.has(sig)) {
              skippedDupes++;
              continue;
            }
            seen.add(sig);
            next.push({
              id: `staged_main_${++stagedIdCounterRef.current}_${Date.now()}`,
              file: entry.file,
              relativePath: entry.relativePath,
              fileExt: toFileExt(entry.file.name),
              role: 'main',
            });
            mainAddedCount++;
          }
          return next;
        });
      }

      if (opts?.referenceOnly) {
        showToast(
          `Selected ${reqAddedCount} required data file${reqAddedCount === 1 ? '' : 's'} — click Upload to import`
        );
      } else if (mainAddedCount > 0 && reqAddedCount > 0) {
        showToast(
          `Selected ${reqAddedCount} required and ${mainAddedCount} Call Details ${mainAddedCount === 1 ? 'file' : 'files'} — click Upload to import`
        );
      } else if (mainAddedCount > 0) {
        showToast(
          `Added ${mainAddedCount} ${mainAddedCount === 1 ? 'file' : 'files'} to Call Details${
            skippedDupes > 0 ? ` (${skippedDupes} duplicate skipped)` : ''
          } — click Upload to import`
        );
      } else if (reqAddedCount > 0) {
        showToast(
          `Added ${reqAddedCount} required data ${reqAddedCount === 1 ? 'file' : 'files'} — click Upload to import`
        );
      } else if (skippedDupes > 0) {
        showToast('Selected file(s) are already in Call Details.');
      }
    },
    [showToast]
  );

  const handleRemoveStagedFile = useCallback((id: string) => {
    setPendingCallDetailsFiles((prev) => prev.filter((it) => it.id !== id));
    setPendingRequiredFiles((prev) => {
      let changed = false;
      const next: Partial<Record<OrganizerCohortRole, StagedImportFile>> = {};
      for (const [role, item] of Object.entries(prev) as Array<
        [OrganizerCohortRole, StagedImportFile | undefined]
      >) {
        if (!item) continue;
        if (item.id === id) {
          changed = true;
          continue;
        }
        next[role] = item;
      }
      return changed ? next : prev;
    });
  }, []);

  const handleClearPendingRequiredFiles = useCallback(() => {
    setPendingRequiredFiles({});
    if (!hasAnyReferenceFileLoaded(referenceFilesRef.current)) {
      setExtraFolderName(null);
      setExtraFolderPaths({});
      setExtraFolderStatus(null);
    }
  }, []);

  const handleClearPendingCallDetailsFiles = useCallback(() => {
    setPendingCallDetailsFiles([]);
  }, []);

  const handleClearStagedFiles = useCallback(() => {
    setPendingRequiredFiles({});
    setPendingCallDetailsFiles([]);
    setCombineError(null);
    if (!hasAnyReferenceFileLoaded(referenceFilesRef.current)) {
      setExtraFolderName(null);
      setExtraFolderPaths({});
      setExtraFolderStatus(null);
    }
  }, []);

  const handleUploadStagedFiles = useCallback(() => {
    const reqSnapshot = pendingRequiredFilesRef.current;
    const mainSnapshot = pendingCallDetailsFilesRef.current;

    const reqEntries = (
      Object.entries(reqSnapshot) as Array<[OrganizerCohortRole, StagedImportFile | undefined]>
    ).filter((entry): entry is [OrganizerCohortRole, StagedImportFile] => Boolean(entry[1]));

    if (reqEntries.length === 0 && mainSnapshot.length === 0) return;

    const keepFixed =
      allCityColdFixedRef.current && referenceFilesRef.current.allCityCold !== null;

    const refToUpload: Array<[OrganizerCohortRole, StagedImportFile]> = [];
    let detectedFolderName: string | null = null;
    const updatedPaths: ExtraFolderPathsMap = {};

    for (const [role, item] of reqEntries) {
      if (role === 'allCityCold' && keepFixed) continue;
      if (!detectedFolderName && item.relativePath.includes('/')) {
        const root = item.relativePath.split('/')[0]?.trim();
        if (root) detectedFolderName = root;
      }
      refToUpload.push([role, item]);
      updatedPaths[role] = item.relativePath;
    }

    const regularFiles = mainSnapshot.map((item) => item.file);

    // Clear each bucket independently before dispatching uploads
    if (reqEntries.length > 0) {
      setPendingRequiredFiles({});
    }
    if (mainSnapshot.length > 0) {
      setPendingCallDetailsFiles([]);
    }

    if (detectedFolderName && refToUpload.length > 0) {
      setExtraFolderName(detectedFolderName);
    }
    if (Object.keys(updatedPaths).length > 0) {
      setExtraFolderPaths((prev) => ({ ...prev, ...updatedPaths }));
    }
    if (activeTabRef.current === 'organizer' && (refToUpload.length > 0 || regularFiles.length > 0)) {
      setOrganizerUploadTriggered(true);
    }
    for (const [role, item] of refToUpload) {
      handleLoadReferenceFile(role, item.file);
    }
    if (regularFiles.length > 0) {
      if (activeTabRef.current === 'organizer') {
        handleFileSelected(regularFiles[0]);
      } else {
        void handleAddCombinerFiles(regularFiles, { skipReferenceRouting: true });
      }
    }
  }, [handleAddCombinerFiles, handleFileSelected, handleLoadReferenceFile]);

  const handleRemoveCombinerFile = useCallback((id: string) => {
    if (combinerPoolModulePromise) {
      void combinerPoolModulePromise.then((pool) => pool.clearCombinerPoolCache(id));
    }
    combineAllTokenRef.current++;
    combineAllPreviewRangeRef.current = null;
    setIsCombiningAll(false);
    setCombineAllProgress(null);
    setUploadCompleted(false);
    workerRef.current?.postMessage({ type: 'REMOVE_COMBINER_FILE', id });
    setCombinerFiles((prev) => prev.filter((it) => it.id !== id));
    initialCombinerErrorCountRef.current = null;
    setInitialCombinerErrorCount(null);
    setHasScannedErrors(false);
    setErrorFileSummaries([]);
    setCustomerMappingStale(true);
  }, []);

  const handleMoveCombinerFile = useCallback(
    (id: string, direction: 'up' | 'down') => {
      setCombinerFiles((prev) => {
        const idx = prev.findIndex((it) => it.id === id);
        if (idx === -1) return prev;
        const target = direction === 'up' ? idx - 1 : idx + 1;
        if (target < 0 || target >= prev.length) return prev;
        const next = [...prev];
        const [moved] = next.splice(idx, 1);
        next.splice(target, 0, moved);
        return next;
      });
    },
    []
  );

  const handleReorderFileToIndex = useCallback((id: string, targetIndex: number) => {
    setCombinerFiles((prev) => {
      const idx = prev.findIndex((it) => it.id === id);
      if (idx === -1 || targetIndex < 0 || targetIndex >= prev.length || idx === targetIndex) {
        return prev;
      }
      const next = [...prev];
      const [moved] = next.splice(idx, 1);
      next.splice(targetIndex, 0, moved);
      return next;
    });
  }, []);

  const handleClearCombinerFiles = useCallback(() => {
    performExplicitResetAndReload({
      scope: 'combiner',
      toastMessage: 'Cleared combiner files and results.',
    });
  }, [performExplicitResetAndReload]);

  const handleClearAllTabs = useCallback(() => {
    performExplicitResetAndReload({
      scope: 'all',
      toastMessage: 'All uploaded files and results cleared.',
    });
  }, [performExplicitResetAndReload]);

  const handleConfirmResetCurrentTab = useCallback(() => {
    const cur = activeTabRef.current;
    if (cur === 'tsCallCombine') {
      performExplicitResetAndReload({
        scope: 'tsCallCombine',
        toastMessage: 'Cleared current tab files.',
      });
    } else if (cur === 'organizer') {
      performExplicitResetAndReload({
        scope: 'organizer',
        toastMessage: 'Cleared File Organizer files.',
      });
    } else {
      performExplicitResetAndReload({
        scope: 'combiner',
        toastMessage: 'Cleared Combined & Organized files.',
      });
    }
  }, [performExplicitResetAndReload]);

  const hasStagedSelections =
    Object.values(pendingRequiredFiles).some(Boolean) || pendingCallDetailsFiles.length > 0;

  const hasOrganizerWork =
    Boolean(meta) ||
    isParsing ||
    Boolean(parseError) ||
    hasStagedSelections ||
    hasAnyReferenceFileLoaded(referenceFiles) ||
    hasAnyReferenceFileLoaded(referenceLoading) ||
    Boolean(extraFolderStatus);

  const hasCombinerWork =
    combinerFiles.length > 0 ||
    hasStagedSelections ||
    hasAnyReferenceFileLoaded(referenceFiles) ||
    hasAnyReferenceFileLoaded(referenceLoading) ||
    Boolean(extraFolderStatus) ||
    Boolean(combineError) ||
    isCombining ||
    isCombiningAll ||
    isScanningErrors ||
    isBuildingCustomerMapping ||
    Boolean(activeAllExportKey);

  const hasAnyActiveWork = tsCombineHasWork || hasOrganizerWork || hasCombinerWork;

  const hasOtherTabWork =
    (activeTab !== 'tsCallCombine' && tsCombineHasWork) ||
    (activeTab !== 'organizer' && hasOrganizerWork) ||
    (activeTab !== 'combiner' && hasCombinerWork);

  const isResetGuardBlinking = switchedWithActiveWork && hasAnyActiveWork;

  useEffect(() => {
    if (!hasAnyActiveWork && switchedWithActiveWork) {
      setSwitchedWithActiveWork(false);
    }
  }, [hasAnyActiveWork, switchedWithActiveWork]);

  const handleSwitchTab = useCallback(
    (nextTab: AppTab) => {
      if (nextTab === activeTabRef.current) return;
      const hadActiveWork =
        tsCombineHasWork ||
        Boolean(meta) ||
        isParsing ||
        Boolean(parseError) ||
        combinerFiles.length > 0 ||
        hasStagedSelections ||
        hasAnyReferenceFileLoaded(referenceFilesRef.current) ||
        Boolean(extraFolderStatus) ||
        isCombining ||
        isCombiningAll ||
        isScanningErrors ||
        isBuildingCustomerMapping;
      activeTabRef.current = nextTab;
      if (hadActiveWork) {
        setSwitchedWithActiveWork(true);
      }
      setActiveTab(nextTab);
    },
    [
      tsCombineHasWork,
      meta,
      isParsing,
      parseError,
      combinerFiles.length,
      hasStagedSelections,
      extraFolderStatus,
      isCombining,
      isCombiningAll,
      isScanningErrors,
      isBuildingCustomerMapping,
    ]
  );

  const handleUpdateCombinerColumn = useCallback(
    (colId: string, patch: Partial<ColumnConfig>) => {
      setCombinerApplyRules(true);
      setCombinerColumns((prev) =>
        prev.map((col) => (col.id === colId ? { ...col, ...patch } : col))
      );
      setCustomerMappingStale(true);
      setLastFixSummary(null);
    },
    []
  );

  const handleAutoDetectCombinerColumns = useCallback(() => {
    if (combinerFiles.length === 0) return;
    setCombinerApplyRules(true);
    void computeCombinerColumnsSchema(combinerFiles, true).then((cols) => {
      setCombinerColumns(cols);
      setCustomerMappingStale(true);
      setLastFixSummary(null);
      showToast('Auto-detected column types');
    });
  }, [combinerFiles, showToast]);

  const handleSetAllCombinerColumnsText = useCallback(() => {
    setCombinerApplyRules(true);
    setCombinerColumns((prev) =>
      prev.map((col) => (col.isComputed ? col : { ...col, type: 'string' }))
    );
    setCustomerMappingStale(true);
    setLastFixSummary(null);
    showToast('All columns set to Text');
  }, [showToast]);

  const handleChangeCombinerAutoFix = useCallback(
    (nextFix: CombinedAutoFixOptions) => {
      combinerAutoFixRef.current = nextFix;
      setCombinerAutoFix(nextFix);
      setCustomerMappingStale(true);
    },
    []
  );

  const handleRequestCombinerPreview = useCallback(
    (opts: {
      mode: 'file' | 'combined' | 'reference';
      fileId?: string;
      role?: ReferenceFileRole;
      start: number;
      count: number;
      search: string;
      columnFilters?: Record<number, string | string[]>;
    }) => {
      if (opts.mode === 'reference') {
        if (!opts.role) return;
        const worker = ensureWorker();
        const reqId = ++combinerPreviewReqIdRef.current;
        setIsLoadingCombinerPreview(true);
        setCombinePreviewProgress(null);
        worker.postMessage({
          type: 'GET_REFERENCE_PREVIEW_PAGE',
          requestId: reqId,
          role: opts.role,
          start: opts.start,
          count: opts.count,
          search: opts.search,
        });
        return;
      }
      if (combinerFiles.length === 0) return;
      const worker = ensureWorker();
      const reqId = ++combinerPreviewReqIdRef.current;
      setIsLoadingCombinerPreview(true);
      const customCols = combinerColumnsRef.current;
      worker.postMessage({
        type: 'GET_COMBINER_PREVIEW_PAGE',
        requestId: reqId,
        mode: opts.mode,
        targetFileId: opts.fileId,
        files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
        start: opts.start,
        count: opts.count,
        search: opts.search,
        columnFilters: opts.columnFilters,
        applyRules: combinerApplyRules,
        globalStrategy: globalErrorHandling,
        overrides: combinerOverrides,
        wrapupMap: combinerWrapupMap,
        customColumns: customCols.length > 0 ? customCols : undefined,
        autoFix: combinerAutoFixRef.current,
      });
    },
    [
      combinerFiles,
      combinerApplyRules,
      globalErrorHandling,
      combinerOverrides,
      combinerWrapupMap,
      combinerColumns,
      combinerAutoFix,
      ensureWorker,
    ]
  );

  const handleRequestCombinerColUniqueValues = useCallback(
    (colIdx: number) => {
      if (combinerFilesRef.current.length === 0) return;
      setCombinerColUniqueValues((prev) => ({
        ...prev,
        [colIdx]: {
          values: prev[colIdx]?.values ?? [],
          totalUnique: prev[colIdx]?.totalUnique ?? 0,
          truncated: prev[colIdx]?.truncated ?? false,
          isLoading: true,
        },
      }));
      const worker = ensureWorker();
      const reqId = ++combinerColUniqueReqIdRef.current;
      worker.postMessage({
        type: 'GET_COMBINER_COLUMN_UNIQUE_VALUES',
        requestId: reqId,
        colIdx,
        files: combinerFilesRef.current.map((it) => ({ id: it.id, file: it.file })),
        applyRules: combinerApplyRulesRef.current,
        globalStrategy: globalErrorHandlingRef.current,
        overrides: combinerOverridesRef.current,
        wrapupMap: combinerWrapupMapRef.current,
        autoFix: combinerAutoFixRef.current,
      });
    },
    [ensureWorker]
  );

  const handleScanCombinedErrors = useCallback(
    (overrideAutoFix?: CombinedAutoFixOptions) => {
      if (combinerFiles.length === 0) return;
      const effectiveAutoFix = overrideAutoFix ?? combinerAutoFixRef.current;
      const customCols = combinerColumnsRef.current;
      const worker = ensureWorker();
      const startedAt = Date.now();
      errorScanStartRef.current = performance.now();
      setErrorScanDurationMs(null);
      setLastFixSummary(null);
      setIsScanningErrors(true);
      setCombineError(null);
      setErrorScanProgress({
        phase: 'Starting validation…',
        rowsScanned: 0,
        errorsFound: 0,
        percent: 2,
        filesDone: 0,
        totalFiles: combinerFiles.length,
        startedAt,
      });

      if (combinerFiles.length > 1) {
        void loadCombinerPool().then(({ runPooledScanErrors }) =>
          runPooledScanErrors({
            files: combinerFiles,
            applyRules: combinerApplyRules,
            globalStrategy: globalErrorHandling,
            customColumns: customCols.length > 0 ? customCols : undefined,
            autoFix: effectiveAutoFix,
            overrides: combinerOverrides,
            wrapupMap: combinerWrapupMap,
            onProgress: (prog) => setErrorScanProgress({ ...prog, startedAt }),
            onComplete: (res) => {
              const errElapsed = Math.max(0, performance.now() - errorScanStartRef.current);
              if (initialCombinerErrorCountRef.current === null) {
                initialCombinerErrorCountRef.current = res.totalErrors;
                setInitialCombinerErrorCount(res.totalErrors);
              }
              setErrorHeaders(res.headers);
              setErrorColumns(res.columns);
              setErrorRows(res.errorRows);
              setTotalErrors(res.totalErrors);
              setTotalRowsScanned(res.totalRowsScanned);
              setErrorsCapped(res.capped);
              setErrorFileSummaries(res.fileErrorSummaries ?? []);
              setErrorColumnSummaries(res.columnErrorSummaries ?? []);
              setHasScannedErrors(true);
              setIsScanningErrors(false);
              setErrorScanProgress(null);
              setErrorScanDurationMs(errElapsed);
            },
            onError: (message) => {
              setIsScanningErrors(false);
              setErrorScanProgress(null);
              setCombineError(message);
              showToast(message);
            },
          })
        );
        return;
      }

      worker.postMessage({
        type: 'SCAN_COMBINED_ERRORS',
        files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
        applyRules: combinerApplyRules,
        globalStrategy: globalErrorHandling,
        overrides: combinerOverrides,
        wrapupMap: combinerWrapupMap,
        customColumns: customCols.length > 0 ? customCols : undefined,
        autoFix: effectiveAutoFix,
      });
    },
    [
      combinerFiles,
      combinerApplyRules,
      globalErrorHandling,
      combinerOverrides,
      combinerWrapupMap,
      showToast,
      ensureWorker,
    ]
  );

  const commitCombinerOverrides = useCallback(
    (nextOverrides: RowOverrideMap, opts?: { resetAutoFix?: boolean }) => {
      combinerOverridesRef.current = nextOverrides;
      setCombinerOverrides(nextOverrides);
      setCombinerOverridesVersion((v) => v + 1);
      if (opts?.resetAutoFix) {
        const resetFix: CombinedAutoFixOptions = {
          fixDateFromUniversal: false,
          fixHourFromUniversal: false,
          fixTypeErrors: 'none',
        };
        combinerAutoFixRef.current = resetFix;
        setCombinerAutoFix(resetFix);
      }
      setCustomerMappingStale(true);
      setLastFixSummary(null);
      setCombinerColUniqueValues({});
      workerRef.current?.postMessage({ type: 'INVALIDATE_COMBINER_DERIVED_CACHE' });
      postPrecomputeAllExportArtifacts(
        workerRef.current,
        combinerFilesRef.current,
        combinerApplyRulesRef.current,
        nextOverrides,
        combinerWrapupMapRef.current
      );
    },
    []
  );

  const handleFixAllCombinerErrors = useCallback(() => {
    if (combinerFiles.length === 0) return;
    const customCols = combinerColumnsRef.current;
    const worker = ensureWorker();
    const startedAt = Date.now();
    errorScanStartRef.current = performance.now();
    setErrorScanDurationMs(null);
    setIsFixingErrors(true);
    setCombineError(null);
    setErrorScanProgress({
      phase: 'Applying target column formats & fixing errors…',
      rowsScanned: 0,
      errorsFound: 0,
      percent: 2,
      filesDone: 0,
      totalFiles: combinerFiles.length,
      startedAt,
    });

    if (combinerFiles.length > 1) {
      void loadCombinerPool().then(({ runPooledFixAllErrors }) =>
        runPooledFixAllErrors({
          files: combinerFiles,
          applyRules: combinerApplyRules,
          globalStrategy: globalErrorHandling,
          customColumns: customCols.length > 0 ? customCols : undefined,
          overrides: combinerOverrides,
          wrapupMap: combinerWrapupMap,
          onProgress: (prog) =>
            setErrorScanProgress({
              phase: prog.phase,
              rowsScanned: prog.rowsScanned,
              errorsFound: prog.fixedCells,
              percent: prog.percent,
              filesDone: prog.filesDone,
              totalFiles: prog.totalFiles,
              startedAt,
            }),
          onComplete: (res) => {
            const fixElapsed = Math.max(0, performance.now() - errorScanStartRef.current);
            const nextOverrides: RowOverrideMap =
              res.overridesByFile.length === 0
                ? combinerOverridesRef.current
                : { ...combinerOverridesRef.current };
            if (res.overridesByFile.length > 0) {
              for (const fEntry of res.overridesByFile) {
                for (const [rowIdx, colIdx, val] of fEntry.patches) {
                  const key = `${fEntry.fileId}:${rowIdx}`;
                  nextOverrides[key] = {
                    ...(nextOverrides[key] ?? {}),
                    [colIdx]: val,
                  };
                }
              }
            }
            commitCombinerOverrides(nextOverrides);

            if (initialCombinerErrorCountRef.current === null) {
              const snapshot = res.totalErrors + (res.summary?.fixedCellsCount ?? 0);
              initialCombinerErrorCountRef.current = snapshot;
              setInitialCombinerErrorCount(snapshot);
            }
            setErrorHeaders(res.headers);
            setErrorColumns(res.columns);
            setErrorRows(res.errorRows);
            setTotalErrors(res.totalErrors);
            setTotalRowsScanned(res.totalRowsScanned);
            setErrorsCapped(res.capped);
            setErrorFileSummaries(res.fileErrorSummaries ?? []);
            setErrorColumnSummaries(res.columnErrorSummaries ?? []);
            setLastFixSummary(res.summary);
            setHasScannedErrors(true);
            setIsFixingErrors(false);
            setErrorScanProgress(null);
            setErrorScanDurationMs(fixElapsed);
            showToast(
              res.summary.fixedCellsCount > 0
                ? `Fixed ${res.summary.fixedCellsCount.toLocaleString()} cell${res.summary.fixedCellsCount === 1 ? '' : 's'} across ${res.summary.fixedRowsCount.toLocaleString()} row${res.summary.fixedRowsCount === 1 ? '' : 's'}`
                : 'No fixable errors remaining'
            );
          },
          onError: (message) => {
            setIsFixingErrors(false);
            setErrorScanProgress(null);
            setCombineError(message);
            showToast(message);
          },
        })
      );
      return;
    }

    worker.postMessage({
      type: 'FIX_ALL_COMBINED_ERRORS',
      files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
      applyRules: combinerApplyRules,
      globalStrategy: globalErrorHandling,
      overrides: combinerOverrides,
      wrapupMap: combinerWrapupMap,
      customColumns: customCols.length > 0 ? customCols : undefined,
    });
  }, [
    combinerFiles,
    combinerApplyRules,
    globalErrorHandling,
    combinerOverrides,
    combinerWrapupMap,
    showToast,
    ensureWorker,
    commitCombinerOverrides,
  ]);

  const handleUpdateCombinerOverride = useCallback(
    (rowKey: string, colIndex: number, value: string) => {
      const nextOverrides: RowOverrideMap = {
        ...combinerOverridesRef.current,
        [rowKey]: {
          ...(combinerOverridesRef.current[rowKey] ?? {}),
          [colIndex]: value,
        },
      };
      commitCombinerOverrides(nextOverrides);
    },
    [commitCombinerOverrides]
  );

  const handleBulkUpdateCombinerOverrides = useCallback(
    (updates: { rowKey: string; colIndex: number; value: string }[]) => {
      const nextOverrides: RowOverrideMap = { ...combinerOverridesRef.current };
      for (const u of updates) {
        nextOverrides[u.rowKey] = {
          ...(nextOverrides[u.rowKey] ?? {}),
          [u.colIndex]: u.value,
        };
      }
      commitCombinerOverrides(nextOverrides);
      showToast(`Fixed ${updates.length} cell${updates.length === 1 ? '' : 's'}`);
    },
    [commitCombinerOverrides, showToast]
  );

  const handleClearCombinerOverrides = useCallback(() => {
    commitCombinerOverrides({});
    showToast('Edits reset');
  }, [commitCombinerOverrides, showToast]);

  const handleLoadSingleWrapups = useCallback(
    (openModal = false) => {
      if (!meta) return;
      const worker = ensureWorker();
      setSingleWrapupData({
        columnName: 'Disposition',
        totalRows: meta.rowCount,
        items: [],
        isLoading: true,
        progress: { phase: 'Scanning unique Disposition values…', rowsLoaded: 0, percent: 5 },
      });
      if (openModal) {
        setWrapupModal({
          isOpen: true,
          scope: 'organizer',
          columnName: 'Disposition',
          totalRows: meta.rowCount,
          items: [],
          isLoading: true,
          progress: { phase: 'Scanning unique Disposition values…', rowsLoaded: 0, percent: 5 },
        });
      }
      worker.postMessage({
        type: 'GET_UNIQUE_WRAPUPS',
        columns,
        overrides: singleOverrides,
      });
    },
    [meta, columns, singleOverrides, ensureWorker]
  );

  const handleOpenSingleWrapupModal = useCallback(
    () => handleLoadSingleWrapups(true),
    [handleLoadSingleWrapups]
  );

  const handleLoadCombinerWrapups = useCallback(
    (openModal = false) => {
      if (combinerFiles.length === 0) return;
      const worker = ensureWorker();
      const initProg: ParseProgress = {
        phase: 'Scanning unique Wrap-up values…',
        rowsLoaded: 0,
        percent: 5,
      };
      setCombinerWrapupData((prev) => ({
        ...prev,
        isLoading: true,
        progress: initProg,
      }));
      if (openModal) {
        setWrapupModal({
          isOpen: true,
          scope: 'combiner',
          columnName: 'Disposition',
          totalRows: 0,
          items: [],
          isLoading: true,
          progress: initProg,
        });
      }

      if (combinerFiles.length > 1) {
        void loadCombinerPool().then(({ runPooledWrapups }) =>
          runPooledWrapups({
            files: combinerFiles,
            applyRules: combinerApplyRules,
            overrides: combinerOverrides,
            onProgress: (prog) => {
              setCombinerWrapupData((prev) =>
                prev.isLoading ? { ...prev, progress: prog } : prev
              );
              if (openModal) {
                setWrapupModal((prev) =>
                  prev.isOpen && prev.isLoading ? { ...prev, progress: prog } : prev
                );
              }
            },
            onComplete: (res) => {
              setCombinerWrapupData({
                columnName: res.columnName,
                totalRows: res.totalRows,
                items: res.items,
                isLoading: false,
                progress: null,
              });
              if (openModal) {
                setWrapupModal((prev) => ({
                  ...prev,
                  scope: res.scope,
                  columnName: res.columnName,
                  totalRows: res.totalRows,
                  items: res.items,
                  isLoading: false,
                  progress: null,
                }));
              }
            },
            onError: (message) => {
              setCombinerWrapupData((prev) => ({ ...prev, isLoading: false, progress: null }));
              if (openModal) {
                setWrapupModal((prev) => ({ ...prev, isLoading: false, progress: null }));
              }
              setCombineError(message);
              showToast(message);
            },
          })
        );
        return;
      }

      worker.postMessage({
        type: 'GET_COMBINED_UNIQUE_WRAPUPS',
        files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
        applyRules: combinerApplyRules,
        overrides: combinerOverrides,
      });
    },
    [combinerFiles, combinerApplyRules, combinerOverrides, showToast, ensureWorker]
  );

  const handleOpenCombinerWrapupModal = useCallback(
    () => handleLoadCombinerWrapups(true),
    [handleLoadCombinerWrapups]
  );

  const handleApplyCombinerWrapupMapping = useCallback(
    (nextMap: WrapupMapping) => {
      setCombinerWrapupMap(nextMap);
      setCustomerMappingStale(true);
      setCombinerColUniqueValues({});
      postPrecomputeAllExportArtifacts(
        workerRef.current,
        combinerFilesRef.current,
        combinerApplyRulesRef.current,
        combinerOverridesRef.current,
        nextMap
      );
      const cnt = Object.keys(nextMap).length;
      showToast(
        cnt === 0
          ? 'Wrap-up values kept as original'
          : `Applied ${cnt} Wrap-up mapping${cnt === 1 ? '' : 's'}`
      );
    },
    [showToast]
  );

  const handleCombineFiles = useCallback(
    async (opts: {
      format: ExportFormat;
      fileName: string;
      includeBom: boolean;
      applyRules: boolean;
    }) => {
      if (combinerFiles.length === 0) return;
      const worker = ensureWorker();
      const finalFileName = getUniqueExportName(opts.fileName, opts.format);

      const startedAt = Date.now();
      combineStartRef.current = performance.now();
      setIsCombining(true);
      setCombineError(null);
      setCombineProgress({
        phase: 'Preparing combined export…',
        rowsCombined: 0,
        fileIndex: 0,
        totalFiles: combinerFiles.length,
        percent: 2,
        startedAt,
      });

      const customCols = combinerColumnsRef.current;
      if (
        opts.format === 'csv' &&
        (combinerFiles.length > 1 ||
          combinerFiles.some((f) => f.fileExt === 'csv' && f.file.size > 12 * 1024 * 1024))
      ) {
        void loadCombinerPool().then(({ runPooledCombineCsv }) =>
          runPooledCombineCsv({
            files: combinerFiles,
            fileName: finalFileName,
            includeBom: opts.includeBom,
            applyRules: opts.applyRules,
            globalStrategy: globalErrorHandling,
            customColumns: customCols.length > 0 ? customCols : undefined,
            autoFix: combinerAutoFixRef.current,
            overrides: combinerOverrides,
            fileHandle: undefined,
            wrapupMap: combinerWrapupMap,
            onProgress: (prog) => setCombineProgress({ ...prog, startedAt }),
            onComplete: (res) => {
              if (res.blob) {
                triggerDownloadLazy(res.blob, res.fileName);
              }
              const combineElapsed = Math.max(0, performance.now() - combineStartRef.current);
              const dupRemoved = Number(res.duplicatesRemoved ?? 0);
              const dupSuffix =
                dupRemoved > 0 ? ` (${dupRemoved.toLocaleString()} duplicates removed)` : '';
              setIsCombining(false);
              setCombineProgress(null);
              setCombineError(null);
              showToast(
                `Downloaded ${res.fileName} (${res.rowsCombined.toLocaleString()} rows)${dupSuffix} in ${formatDuration(combineElapsed)}`
              );
            },
            onError: (message) => {
              setIsCombining(false);
              setCombineProgress(null);
              setCombineError(message);
              showToast(message);
            },
          })
        );
        return;
      }

      worker.postMessage({
        type: 'COMBINE_FILES',
        files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
        format: opts.format,
        fileName: finalFileName,
        includeBom: opts.includeBom,
        applyRules: opts.applyRules,
        globalStrategy: globalErrorHandling,
        overrides: combinerOverrides,
        fileHandle: undefined,
        wrapupMap: combinerWrapupMap,
        customColumns: customCols.length > 0 ? customCols : undefined,
        autoFix: combinerAutoFixRef.current,
      });
    },
    [combinerFiles, totalErrors, globalErrorHandling, combinerOverrides, combinerWrapupMap, showToast, ensureWorker]
  );

  const handleChangeCombinerApplyRules = useCallback((val: boolean) => {
    setCombinerApplyRules(val);
    setCustomerMappingStale(true);
  }, []);

  const handleBuildCustomerMappingForFiles = useCallback(
    (
      targetFiles: CombinerFileItem[],
      source: 'combiner' | 'organizer',
      overridesMap: RowOverrideMap,
      useRules: boolean,
      dateRangeOverride?: { startDate: string; endDate: string }
    ) => {
      if (targetFiles.length === 0) return;
      const worker = ensureWorker();
      const startedAt = Date.now();
      setCustomerMappingSource(source);
      setCustomerMappingStale(false);
      customerMappingStartRef.current = performance.now();
      setCustomerMappingDurationMs(null);
      setIsBuildingCustomerMapping(true);
      setCombineError(null);
      setCustomerMappingProgress({
        phase: 'Grouping calls by MSISDN…',
        rowsProcessed: 0,
        uniqueCustomers: 0,
        percent: 2,
        filesDone: 0,
        totalFiles: targetFiles.length,
        startedAt,
      });

      const effectiveRange = dateRangeOverride ?? customerMappingDateRangeRef.current;
      const recentRangeConfig: CustomerMappingRecentRangeConfig | null = buildCustomRangeConfig(
        effectiveRange.startDate,
        effectiveRange.endDate
      );

      void loadCombinerPool().then(({ runPooledCustomerMapping }) => {
        if (workerRef.current !== worker) return;
        return runPooledCustomerMapping({
          files: targetFiles,
          applyRules: useRules,
          overrides: overridesMap,
          wrapupMap: combinerWrapupMap,
          recentRangeConfig,
          primaryWorker: worker,
          onProgress: (prog) => setCustomerMappingProgress({ ...prog, startedAt }),
          onError: (message) => {
            setIsBuildingCustomerMapping(false);
            setCustomerMappingProgress(null);
            setCombineError(message);
            showToast(message);
          },
        });
      });
    },
    [combinerWrapupMap, showToast, ensureWorker]
  );

  const handleBuildCustomerMapping = useCallback(() => {
    handleBuildCustomerMappingForFiles(
      combinerFiles,
      'combiner',
      combinerOverrides,
      combinerApplyRules
    );
  }, [combinerFiles, combinerOverrides, combinerApplyRules, handleBuildCustomerMappingForFiles]);

  const handleCombineAllData = useCallback(
    async (opts: { previewPageSize: number; skipPreview: boolean; configSig: string }) => {
      if (combinerFiles.length === 0) return;
      const token = ++combineAllTokenRef.current;
      const startedAt = Date.now();
      const totalFiles = combinerFiles.length;
      const worker = ensureWorker();
      const customCols = combinerColumnsRef.current;
      const effectiveAutoFix = combinerAutoFixRef.current;

      const yieldTick = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

      const needWrapups = combinerWrapupData.items.length === 0 && !combinerWrapupData.isLoading;
      const needErrors = !hasScannedErrors && !isScanningErrors;
      const needMapping = (!customerMappingStats || customerMappingStale) && !isBuildingCustomerMapping;
      const needPreview = !opts.skipPreview;

      const stages: Array<{ key: 'wrapups' | 'errors' | 'mapping' | 'preview'; weight: number }> = [];
      if (needWrapups) stages.push({ key: 'wrapups', weight: 12 });
      if (needErrors) stages.push({ key: 'errors', weight: 22 });
      if (needMapping) stages.push({ key: 'mapping', weight: 36 });
      if (needPreview) stages.push({ key: 'preview', weight: 30 });

      if (stages.length === 0) {
        setCombineAllProgress(null);
        setIsCombiningAll(false);
        return;
      }

      const totalWeight = stages.reduce((sum, s) => sum + s.weight, 0);
      const getRange = (key: 'wrapups' | 'errors' | 'mapping' | 'preview') => {
        let cursor = 0;
        for (const s of stages) {
          const span = (s.weight / totalWeight) * 100;
          if (s.key === key) return { base: cursor, span };
          cursor += span;
        }
        return { base: 0, span: 100 };
      };
      const stageCount = stages.length;
      let stageOrdinal = 0;

      setCombineError(null);
      setIsCombiningAll(true);
      setCombineAllProgress({
        phase: `Starting combine pipeline (${stageCount} ${stageCount === 1 ? 'stage' : 'stages'})…`,
        percent: 1,
        filesDone: 0,
        totalFiles,
        rowsProcessed: 0,
        startedAt,
      });

      try {
        if (needWrapups) {
          stageOrdinal++;
          const stageLabel = `Stage ${stageOrdinal}/${stageCount} · Scanning Wrap-up values`;
          const { base, span } = getRange('wrapups');
          setCombineAllProgress({
            phase: `${stageLabel}…`,
            percent: roundProgressPct(base, 99, 0),
            filesDone: 0,
            totalFiles,
            rowsProcessed: 0,
            startedAt,
          });
          await yieldTick();
          if (token !== combineAllTokenRef.current) return;

          setCombinerWrapupData((prev) => ({
            ...prev,
            isLoading: true,
            progress: { phase: 'Scanning unique Wrap-up values…', rowsLoaded: 0, percent: 5 },
          }));

          if (totalFiles > 1) {
            const { runPooledWrapups } = await loadCombinerPool();
            if (token !== combineAllTokenRef.current) return;
            await runPooledWrapups({
              files: combinerFiles,
              applyRules: combinerApplyRules,
              overrides: combinerOverrides,
              onProgress: (prog) => {
                if (token !== combineAllTokenRef.current) return;
                setCombinerWrapupData((prev) =>
                  prev.isLoading ? { ...prev, progress: prog } : prev
                );
                const mapped = base + (Math.min(100, Math.max(0, prog.percent)) / 100) * span;
                setCombineAllProgress({
                  phase: `${stageLabel} · ${prog.phase}`,
                  percent: roundProgressPct(mapped, 99, 0),
                  totalFiles,
                  rowsProcessed: prog.rowsLoaded,
                  startedAt,
                });
              },
              onComplete: (res) => {
                setCombinerWrapupData({
                  columnName: res.columnName,
                  totalRows: res.totalRows,
                  items: res.items,
                  isLoading: false,
                  progress: null,
                });
              },
              onError: (message) => {
                setCombinerWrapupData((prev) => ({ ...prev, isLoading: false, progress: null }));
                setCombineError(message);
                showToast(message);
              },
            });
          } else {
            await new Promise<void>((resolve) => {
              combineAllWrapupWaiterRef.current = resolve;
              worker.postMessage({
                type: 'GET_COMBINED_UNIQUE_WRAPUPS',
                files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
                applyRules: combinerApplyRules,
                overrides: combinerOverrides,
              });
            });
          }
          if (token !== combineAllTokenRef.current) return;
        }

        if (needErrors) {
          stageOrdinal++;
          const stageLabel = `Stage ${stageOrdinal}/${stageCount} · Scanning Error Data`;
          const { base, span } = getRange('errors');
          setCombineAllProgress({
            phase: `${stageLabel}…`,
            percent: roundProgressPct(base, 99, 0),
            filesDone: 0,
            totalFiles,
            rowsProcessed: 0,
            startedAt,
          });
          await yieldTick();
          if (token !== combineAllTokenRef.current) return;

          errorScanStartRef.current = performance.now();
          setErrorScanDurationMs(null);
          setIsScanningErrors(true);
          setLastFixSummary(null);
          setErrorScanProgress({
            phase: 'Scanning files for errors…',
            rowsScanned: 0,
            errorsFound: 0,
            percent: 2,
            filesDone: 0,
            totalFiles,
            startedAt,
          });

          if (totalFiles > 1) {
            const { runPooledScanErrors } = await loadCombinerPool();
            if (token !== combineAllTokenRef.current) return;
            await runPooledScanErrors({
              files: combinerFiles,
              applyRules: combinerApplyRules,
              globalStrategy: globalErrorHandling,
              customColumns: customCols.length > 0 ? customCols : undefined,
              autoFix: effectiveAutoFix,
              overrides: combinerOverrides,
              wrapupMap: combinerWrapupMap,
              onProgress: (prog) => {
                if (token !== combineAllTokenRef.current) return;
                setErrorScanProgress({ ...prog, startedAt });
                const mapped = base + (Math.min(100, Math.max(0, prog.percent)) / 100) * span;
                setCombineAllProgress({
                  phase: `${stageLabel} · ${prog.phase}`,
                  percent: roundProgressPct(mapped, 99, 0),
                  filesDone: prog.filesDone,
                  totalFiles: prog.totalFiles ?? totalFiles,
                  rowsProcessed: prog.rowsScanned,
                  startedAt,
                });
              },
              onComplete: (res) => {
                const errElapsed = Math.max(0, performance.now() - errorScanStartRef.current);
                if (initialCombinerErrorCountRef.current === null) {
                  initialCombinerErrorCountRef.current = res.totalErrors;
                  setInitialCombinerErrorCount(res.totalErrors);
                }
                setErrorHeaders(res.headers);
                setErrorColumns(res.columns);
                setErrorRows(res.errorRows);
                setTotalErrors(res.totalErrors);
                totalErrorsRef.current = res.totalErrors;
                setTotalRowsScanned(res.totalRowsScanned);
                setErrorsCapped(res.capped);
                setErrorFileSummaries(res.fileErrorSummaries ?? []);
                setErrorColumnSummaries(res.columnErrorSummaries ?? []);
                setHasScannedErrors(true);
                setIsScanningErrors(false);
                setErrorScanProgress(null);
                setErrorScanDurationMs(errElapsed);
              },
              onError: (message) => {
                setIsScanningErrors(false);
                setErrorScanProgress(null);
                setCombineError(message);
                showToast(message);
              },
            });
          } else {
            await new Promise<void>((resolve) => {
              combineAllErrorWaiterRef.current = resolve;
              worker.postMessage({
                type: 'SCAN_COMBINED_ERRORS',
                files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
                applyRules: combinerApplyRules,
                globalStrategy: globalErrorHandling,
                overrides: combinerOverrides,
                wrapupMap: combinerWrapupMap,
                customColumns: customCols.length > 0 ? customCols : undefined,
                autoFix: effectiveAutoFix,
              });
            });
          }
          if (token !== combineAllTokenRef.current) return;
        }

        if (needMapping) {
          stageOrdinal++;
          const stageLabel = `Stage ${stageOrdinal}/${stageCount} · Building Customer Mapping & Summary`;
          const { base, span } = getRange('mapping');
          setCombineAllProgress({
            phase: `${stageLabel}…`,
            percent: roundProgressPct(base, 99, 0),
            filesDone: 0,
            totalFiles,
            rowsProcessed: 0,
            startedAt,
          });
          await yieldTick();
          if (token !== combineAllTokenRef.current) return;

          setCustomerMappingSource('combiner');
          setCustomerMappingStale(false);
          customerMappingStartRef.current = performance.now();
          setCustomerMappingDurationMs(null);
          setIsBuildingCustomerMapping(true);
          setCustomerMappingProgress({
            phase: 'Grouping calls by MSISDN…',
            rowsProcessed: 0,
            uniqueCustomers: 0,
            percent: 2,
            filesDone: 0,
            totalFiles,
            startedAt,
          });

          const effectiveRange = customerMappingDateRangeRef.current;
          const recentRangeConfig: CustomerMappingRecentRangeConfig | null = buildCustomRangeConfig(
            effectiveRange.startDate,
            effectiveRange.endDate
          );

          const { runPooledCustomerMapping } = await loadCombinerPool();
          if (token !== combineAllTokenRef.current || workerRef.current !== worker) return;

          let mappingFailed = false;
          const mappingReadyPromise = new Promise<void>((resolve) => {
            combineAllMappingWaiterRef.current = resolve;
          });

          await runPooledCustomerMapping({
            files: combinerFiles,
            applyRules: combinerApplyRules,
            overrides: combinerOverrides,
            wrapupMap: combinerWrapupMap,
            recentRangeConfig,
            primaryWorker: worker,
            onProgress: (prog) => {
              if (token !== combineAllTokenRef.current) return;
              setCustomerMappingProgress({ ...prog, startedAt });
              const mapped = base + (Math.min(100, Math.max(0, prog.percent)) / 100) * span;
              setCombineAllProgress({
                phase: `${stageLabel} · ${prog.phase}`,
                percent: roundProgressPct(mapped, 99, 0),
                filesDone: prog.filesDone,
                totalFiles: prog.totalFiles,
                rowsProcessed: prog.rowsProcessed,
                startedAt,
              });
            },
            onError: (message) => {
              mappingFailed = true;
              setIsBuildingCustomerMapping(false);
              setCustomerMappingProgress(null);
              setCombineError(message);
              showToast(message);
              if (combineAllMappingWaiterRef.current) {
                const resolve = combineAllMappingWaiterRef.current;
                combineAllMappingWaiterRef.current = null;
                resolve();
              }
            },
          });

          if (!mappingFailed && token === combineAllTokenRef.current) {
            await mappingReadyPromise;
          }
          if (token !== combineAllTokenRef.current) return;
        }

        if (needPreview) {
          stageOrdinal++;
          const stageLabel = `Stage ${stageOrdinal}/${stageCount} · Indexing Combined Preview`;
          const { base, span } = getRange('preview');
          combineAllPreviewRangeRef.current = {
            basePct: base,
            spanPct: span,
            startedAt,
            totalFiles,
            stageLabel,
          };
          setCombineAllProgress({
            phase: `${stageLabel}…`,
            percent: roundProgressPct(base, 99, 0),
            totalFiles,
            startedAt,
          });
          await yieldTick();
          if (token !== combineAllTokenRef.current) return;

          const reqId = ++combinerPreviewReqIdRef.current;
          setIsLoadingCombinerPreview(true);
          await new Promise<void>((resolve) => {
            combineAllPreviewWaiterRef.current = resolve;
            worker.postMessage({
              type: 'GET_COMBINER_PREVIEW_PAGE',
              requestId: reqId,
              mode: 'combined',
              files: combinerFiles.map((it) => ({ id: it.id, file: it.file })),
              start: 0,
              count: opts.previewPageSize,
              search: '',
              applyRules: combinerApplyRules,
              globalStrategy: globalErrorHandling,
              overrides: combinerOverrides,
              wrapupMap: combinerWrapupMap,
              customColumns: customCols.length > 0 ? customCols : undefined,
              autoFix: effectiveAutoFix,
            });
          });
          combineAllPreviewRangeRef.current = null;
          if (token !== combineAllTokenRef.current) return;
        }

        // Eagerly precompute All Export Files counts & caches after both mapping & preview plan exist
        if (token === combineAllTokenRef.current) {
          postPrecomputeAllExportArtifacts(
            worker,
            combinerFiles,
            combinerApplyRules,
            combinerOverrides,
            combinerWrapupMap
          );
        }

        setCombineAllProgress({
          phase: 'All data combined and ready',
          percent: 100,
          filesDone: totalFiles,
          totalFiles,
          startedAt,
        });
        if (totalErrorsRef.current > 0) {
          setOpenErrorsSignal((s) => s + 1);
        }
        await yieldTick();
      } finally {
        if (token === combineAllTokenRef.current) {
          combineAllPreviewRangeRef.current = null;
          combineAllWrapupWaiterRef.current = null;
          combineAllErrorWaiterRef.current = null;
          combineAllMappingWaiterRef.current = null;
          combineAllPreviewWaiterRef.current = null;
          setIsCombiningAll(false);
          setCombineAllProgress(null);
        }
      }
    },
    [
      combinerFiles,
      combinerWrapupData.items.length,
      combinerWrapupData.isLoading,
      hasScannedErrors,
      isScanningErrors,
      customerMappingStats,
      customerMappingStale,
      isBuildingCustomerMapping,
      combinerApplyRules,
      combinerOverrides,
      combinerWrapupMap,
      globalErrorHandling,
      ensureWorker,
      showToast,
    ]
  );

  const organizerSourceItems = useMemo<CombinerFileItem[]>(() => {
    const file = singleFileRef.current;
    if (!file || !meta) return [];
    const extMatch = file.name.toLowerCase().match(/\.(xlsx|xls|csv)$/);
    const fileExt = (extMatch?.[1] as 'xlsx' | 'xls' | 'csv') ?? 'csv';
    return [
      {
        id: `organizer_${singleFileVersion}_${file.name}_${file.size}`,
        file,
        fileExt,
        status: 'done',
        progress: 100,
        rowCount: meta.rowCount,
        headers: meta.headers,
      },
    ];
  }, [meta, singleFileVersion]);

  const handleBuildOrganizerCustomerMapping = useCallback(() => {
    if (organizerSourceItems.length === 0) return;
    handleBuildCustomerMappingForFiles(organizerSourceItems, 'organizer', singleOverrides, true);
  }, [organizerSourceItems, singleOverrides, handleBuildCustomerMappingForFiles]);

  const handleChangeCustomerMappingDateRange = useCallback(
    (
      next: { mode: CustomerMappingPeriodMode; startDate: string; endDate: string },
      source: 'combiner' | 'organizer'
    ) => {
      setCustomerMappingDateRange(next);
      customerMappingDateRangeRef.current = next;
      const nextConfig = buildCustomRangeConfig(next.startDate, next.endDate);
      const shouldClearRebuild =
        next.mode === 'none' &&
        next.startDate === '' &&
        next.endDate === '' &&
        customerMappingSourceRef.current === source;

      if (customerMappingSourceRef.current && customerMappingSourceRef.current !== source) {
        setCustomerMappingStale(true);
      }

      if (!nextConfig && !shouldClearRebuild) return;

      if (source === 'organizer') {
        if (organizerSourceItems.length === 0) return;
        handleBuildCustomerMappingForFiles(
          organizerSourceItems,
          'organizer',
          singleOverrides,
          true,
          next
        );
      } else {
        if (combinerFiles.length === 0) return;
        handleBuildCustomerMappingForFiles(
          combinerFiles,
          'combiner',
          combinerOverrides,
          combinerApplyRules,
          next
        );
      }
    },
    [
      organizerSourceItems,
      singleOverrides,
      combinerFiles,
      combinerOverrides,
      combinerApplyRules,
      handleBuildCustomerMappingForFiles,
    ]
  );

  const handleRequestCustomerMappingPage = useCallback(
    (opts: {
      start: number;
      count: number;
      search: string;
      sortBy: CustomerMappingSortField;
      sortDir: 'asc' | 'desc';
      sheetIndex?: number;
      leadSourceFilter?: string;
      columnFilters?: CustomerMappingColumnFilters;
    }) => {
      customerMappingQueryRef.current = {
        count: opts.count,
        search: opts.search,
        sortBy: opts.sortBy,
        sortDir: opts.sortDir,
        sheetIndex: opts.sheetIndex ?? 0,
        leadSourceFilter: opts.leadSourceFilter ?? 'all',
        columnFilters: opts.columnFilters,
      };
      if (!workerRef.current || !customerMappingStats) return;
      const reqId = ++customerMappingPageReqIdRef.current;
      setIsLoadingCustomerMappingPage(true);
      postCustomerMappingPageRequest(
        workerRef.current,
        reqId,
        customerMappingQueryRef.current,
        opts.start
      );
    },
    [customerMappingStats]
  );

  const handleRequestCustomerMappingColUniqueValues = useCallback(
    (opts: {
      header: string;
      search?: string;
      leadSourceFilter?: string;
      columnFilters?: CustomerMappingColumnFilters;
    }) => {
      if (!workerRef.current || !customerMappingStats || !opts.header) return;
      setCustomerMappingColUniqueValues((prev) => ({
        ...prev,
        [opts.header]: {
          values: prev[opts.header]?.values ?? [],
          totalUnique: prev[opts.header]?.totalUnique ?? 0,
          truncated: prev[opts.header]?.truncated ?? false,
          isLoading: true,
        },
      }));
      workerRef.current.postMessage({
        type: 'GET_CUSTOMER_MAPPING_COL_UNIQUE_VALUES',
        header: opts.header,
        search: opts.search ?? '',
        leadSourceFilter: opts.leadSourceFilter ?? 'all',
        columnFilters: opts.columnFilters,
      });
    },
    [customerMappingStats]
  );

  const handleExportCustomerMapping = useCallback(
    async (opts: {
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
    }) => {
      if (!workerRef.current || !customerMappingStats) return;
      if (activeTabRef.current === 'combiner' && totalErrors > 0) {
        showToast(`Error found — fix ${totalErrors.toLocaleString()} error${totalErrors === 1 ? '' : 's'} before exporting.`);
        return;
      }
      if (activeTabRef.current === 'organizer' && singleErrorRowCount > 0) {
        showToast(`Error found — fix ${singleErrorRowCount.toLocaleString()} error${singleErrorRowCount === 1 ? '' : 's'} before exporting.`);
        return;
      }
      const finalFileName = getUniqueExportName(opts.fileName, opts.format);

      setIsExportingCustomerMapping(true);
      setCombineError(null);
      const hasColFilters = Boolean(
        opts.columnFilters &&
          Object.values(opts.columnFilters).some((vals) => Array.isArray(vals) && vals.length > 0)
      );
      const hasFilter =
        (opts.leadSourceFilter && opts.leadSourceFilter !== 'all') ||
        Boolean(opts.search && opts.search.trim()) ||
        hasColFilters;
      setCustomerMappingExportProgress({
        phase:
          opts.format === 'csv'
            ? hasFilter
              ? 'Exporting filtered CSV…'
              : 'Exporting Customer Mapping CSV…'
            : opts.sheetIndex && opts.sheetIndex >= 1
              ? `Building Sheet${opts.sheetIndex} Excel workbook…`
              : hasFilter
                ? 'Building filtered Excel workbook…'
                : 'Building Customer Mapping Excel workbook…',
        percent: 2,
        rowsDone: 0,
        totalRows: opts.expectedTotalRows ?? customerMappingStats.totalCustomers,
        startedAt: Date.now(),
      });
      workerRef.current.postMessage({
        type: 'EXPORT_CUSTOMER_MAPPING',
        format: opts.format,
        fileName: finalFileName,
        includeBom: opts.includeBom,
        fileHandle: undefined,
        sheetIndex: opts.sheetIndex,
        search: opts.search,
        sortBy: opts.sortBy,
        sortDir: opts.sortDir,
        leadSourceFilter: opts.leadSourceFilter,
        columnFilters: opts.columnFilters,
        expectedTotalRows: opts.expectedTotalRows,
      });
    },
    [customerMappingStats]
  );

  const handleRequestSharedCustomerStatusLookup = useCallback(async () => {
    const emptyLookup = {
      entries: [] as Array<[number, string]>,
      allCityColdEntries: [] as Array<[number, string]>,
      allCityColdCount: 0,
      mainCohortCount: 0,
      sourceLabel: '',
    };
    const worker = workerRef.current;
    if (!worker) {
      return emptyLookup;
    }
    const reqId = ++customerStatusLookupReqIdRef.current;
    return new Promise<{
      entries: Array<[number, string]>;
      allCityColdEntries?: Array<[number, string]>;
      allCityColdCount: number;
      mainCohortCount: number;
      sourceLabel: string;
    }>((resolve) => {
      const timeoutId = window.setTimeout(() => {
        if (customerStatusLookupPendingRef.current.has(reqId)) {
          customerStatusLookupPendingRef.current.delete(reqId);
          resolve(emptyLookup);
        }
      }, 30000);
      customerStatusLookupPendingRef.current.set(reqId, (payload) => {
        window.clearTimeout(timeoutId);
        resolve(payload);
      });
      try {
        worker.postMessage({ type: 'GET_CUSTOMER_STATUS_LOOKUP', requestId: reqId });
      } catch {
        window.clearTimeout(timeoutId);
        customerStatusLookupPendingRef.current.delete(reqId);
        resolve(emptyLookup);
      }
    });
  }, []);

  const handleCancelAllExport = useCallback(() => {
    exportQueueRef.current = [];
    setQueuedAllExportKeys([]);
    activeAllExportKeyRef.current = null;
    if (rawZipWorkerRef.current) {
      rawZipWorkerRef.current.terminate();
      rawZipWorkerRef.current = null;
    }
    if (workerRef.current) {
      workerRef.current.postMessage({ type: 'CANCEL_ALL_EXPORT' });
    }
    revokePendingDownloadUrlsLazy();
    setActiveAllExportKey(null);
    setAllExportProgress(null);
    showToast('Export cancelled');
  }, [showToast]);

  const runAllExportItemNow = useCallback(
    (key: AllExportFileKey, format: ExportFormat) => {
      if (combinerFiles.length === 0) return;
      const customCols = combinerColumnsRef.current;
      setAllExportError(null);
      activeAllExportKeyRef.current = key;
      setActiveAllExportKey(key);
      setAllExportProgress({
        key,
        phase: 'Preparing export…',
        percent: 0,
      });

      const payload = {
        type: 'EXPORT_ALL_FILES_ITEM',
        key,
        format,
        files: combinerFiles.map((f) => ({ id: f.id, file: f.file })),
        applyRules: combinerApplyRules,
        globalStrategy: globalErrorHandling,
        overrides: combinerOverrides,
        wrapupMap: combinerWrapupMap,
        customColumns: customCols.length > 0 ? customCols : undefined,
        autoFix: combinerAutoFixRef.current,
      };

      const finishAndDrainQueue = () => {
        activeAllExportKeyRef.current = null;
        setActiveAllExportKey(null);
        setAllExportProgress(null);
        if (exportQueueRef.current.length > 0) {
          window.setTimeout(() => startNextAllExportRef.current(), 60);
        }
      };

      if (key === 'combinedRawZip') {
        if (rawZipWorkerRef.current) {
          rawZipWorkerRef.current.terminate();
          rawZipWorkerRef.current = null;
        }
        const zipWorker = new Worker(new URL('./workers/dataWorker.ts', import.meta.url), {
          type: 'module',
        });
        rawZipWorkerRef.current = zipWorker;
        const cleanupZipWorker = () => {
          if (rawZipWorkerRef.current === zipWorker) {
            rawZipWorkerRef.current = null;
          }
          zipWorker.terminate();
        };
        zipWorker.onmessage = (event: MessageEvent) => {
          const msg = event.data;
          if (!msg || typeof msg !== 'object') return;
          if (msg.type === 'ALL_EXPORT_FILES_PROGRESS') {
            setAllExportProgress({
              key: msg.key as AllExportFileKey,
              phase: msg.phase,
              percent: msg.percent ?? 0,
              rowsDone: msg.rowsDone,
              totalRows: msg.totalRows,
            });
          } else if (msg.type === 'ALL_EXPORT_FILES_READY') {
            cleanupZipWorker();
            if (msg.blob) {
              triggerDownloadLazy(msg.blob, msg.fileName);
            }
            if (typeof msg.totalRows === 'number') {
              setAllExportRowCounts((prev) => ({ ...prev, combinedRawZip: msg.totalRows }));
            }
            const nextStats: RawZipExportStats = {
              sourceFileCount:
                typeof msg.sourceFileCount === 'number'
                  ? msg.sourceFileCount
                  : combinerFiles.length,
              expectedFileCount:
                typeof msg.expectedFileCount === 'number'
                  ? msg.expectedFileCount
                  : combinerFiles.length,
              rowsBeforeDedup:
                typeof msg.rowsBeforeDedup === 'number'
                  ? msg.rowsBeforeDedup
                  : (msg.totalRows ?? 0),
              duplicatesRemoved:
                typeof msg.duplicatesRemoved === 'number' ? msg.duplicatesRemoved : 0,
              rowsAfterDedup: typeof msg.totalRows === 'number' ? msg.totalRows : 0,
              minDateTime: msg.minDate ?? null,
              maxDateTime: msg.maxDate ?? null,
            };
            setRawZipExportStats(nextStats);
            setAllExportError(null);
            showToast(
              `Downloaded ${msg.fileName} · ${nextStats.sourceFileCount}/${nextStats.expectedFileCount} files · ${nextStats.rowsBeforeDedup.toLocaleString()} → ${nextStats.rowsAfterDedup.toLocaleString()} rows${
                nextStats.duplicatesRemoved > 0
                  ? ` (${nextStats.duplicatesRemoved.toLocaleString()} dupes removed)`
                  : ''
              }`
            );
            finishAndDrainQueue();
          } else if (msg.type === 'ALL_EXPORT_FILES_CANCELLED') {
            cleanupZipWorker();
            showToast('Export cancelled');
            finishAndDrainQueue();
          } else if (msg.type === 'ALL_EXPORT_FILES_ERROR') {
            cleanupZipWorker();
            const message = msg.message || 'Could not export Combined Raw Data ZIP.';
            setAllExportError(message);
            showToast(message);
            finishAndDrainQueue();
          }
        };
        zipWorker.onerror = (ev) => {
          cleanupZipWorker();
          const message = ev.message || 'Combined Raw Data ZIP worker failed.';
          setAllExportError(message);
          showToast(message);
          finishAndDrainQueue();
        };
        zipWorker.postMessage(payload);
        return;
      }

      const worker = ensureWorker();
      worker.postMessage(payload);
    },
    [
      combinerFiles,
      combinerApplyRules,
      globalErrorHandling,
      combinerOverrides,
      combinerWrapupMap,
      ensureWorker,
      showToast,
    ]
  );

  startNextAllExportRef.current = () => {
    if (activeAllExportKeyRef.current !== null) return;
    const next = exportQueueRef.current.shift();
    setQueuedAllExportKeys(exportQueueRef.current.map((item) => item.key));
    if (next) {
      runAllExportItemNow(next.key, next.format);
    }
  };

  const handleExportAllFilesItem = useCallback(
    (key: AllExportFileKey, format: ExportFormat) => {
      if (combinerFiles.length === 0) return;
      if (totalErrors > 0) {
        showToast(`Error found — fix ${totalErrors.toLocaleString()} error${totalErrors === 1 ? '' : 's'} before exporting.`);
        return;
      }
      if (
        activeAllExportKeyRef.current === key ||
        exportQueueRef.current.some((item) => item.key === key)
      ) {
        return;
      }
      if (activeAllExportKeyRef.current !== null) {
        exportQueueRef.current.push({ key, format });
        setQueuedAllExportKeys(exportQueueRef.current.map((item) => item.key));
        showToast(`Queued export (${exportQueueRef.current.length} waiting)`);
        return;
      }
      runAllExportItemNow(key, format);
    },
    [combinerFiles.length, totalErrors, runAllExportItemNow, showToast]
  );

  const handleExportWorkbook = useCallback(
    (name: 'all_output_data' | 'dnd') => {
      if (totalErrors > 0) {
        showToast(`Error found — fix ${totalErrors.toLocaleString()} error${totalErrors === 1 ? '' : 's'} before exporting.`);
        return;
      }
      const worker = ensureWorker();
      setAllExportError(null);
      worker.postMessage({
        type: 'EXPORT_ALL_OUTPUT_WORKBOOK',
        name,
      });
    },
    [ensureWorker, totalErrors, showToast]
  );

  const handlePreviewAllFilesItem = useCallback(
    (key: AllExportFileKey, opts?: { page?: number; pageSize?: number; sheetName?: string }) => {
      if (combinerFiles.length === 0) return;
      const worker = ensureWorker();
      const customCols = combinerColumnsRef.current;
      setAllExportError(null);
      setActiveAllExportPreviewKey(key);
      setIsLoadingAllExportPreview(true);
      worker.postMessage({
        type: 'PREVIEW_ALL_FILES_ITEM',
        key,
        page: opts?.page ?? 1,
        pageSize: opts?.pageSize ?? 200,
        sheetName: opts?.sheetName,
        files: combinerFiles.map((f) => ({ id: f.id, file: f.file })),
        applyRules: combinerApplyRules,
        globalStrategy: globalErrorHandling,
        overrides: combinerOverrides,
        wrapupMap: combinerWrapupMap,
        customColumns: customCols.length > 0 ? customCols : undefined,
        autoFix: combinerAutoFixRef.current,
      });
    },
    [
      combinerFiles,
      combinerApplyRules,
      globalErrorHandling,
      combinerOverrides,
      combinerWrapupMap,
      ensureWorker,
    ]
  );

  const handleCloseAllExportPreview = useCallback(() => {
    setActiveAllExportPreviewKey(null);
    setIsLoadingAllExportPreview(false);
    setAllExportPreview(null);
  }, []);

  const hasWrapupColumn = useMemo(
    () =>
      columns.some((col) => {
        if (col.index < 0) return false;
        const k = normalizeHeaderKey(col.name);
        return (
          k === 'wrapupdescription' ||
          k === 'wrapupdesc' ||
          k === 'wrapup' ||
          k === 'disposition'
        );
      }),
    [columns]
  );

  const singleWrapupMappedCount = Object.keys(singleWrapupMap).length;
  const combinerWrapupMappedCount = Object.keys(combinerWrapupMap).length;
  const isTabErrorBlocked =
    (activeTab === 'combiner' && combinerFiles.length > 0 && hasScannedErrors && totalErrors > 0) ||
    (activeTab === 'organizer' && Boolean(meta) && hasScannedSingleErrors && singleErrorRowCount > 0);

  return (
    <div className="h-screen w-full flex flex-col bg-[#f6f8fa] text-[#0f172a] overflow-hidden">
      {/* Edge-to-Edge Top Navigation (unmistakable active tab, no "SheetType" label, no Copy JSON) */}
      <header className="w-full flex items-center gap-4 px-5 h-14 border-b border-[#e2e8f0] bg-white shrink-0">
        <nav aria-label="Workspace pages" className="flex items-center gap-2 shrink-0">
          <button
            type="button"
            disabled={isTabErrorBlocked}
            onPointerEnter={() => {
              void import('./components/TsCallDetailsCombineView');
            }}
            onFocus={() => {
              void import('./components/TsCallDetailsCombineView');
            }}
            onClick={() => handleSwitchTab('tsCallCombine')}
            className={`inline-flex items-center gap-2 px-4 py-2 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
              activeTab === 'tsCallCombine'
                ? 'bg-[#15803d] text-white shadow-sm'
                : 'bg-[#f1f5f9] text-[#475569] hover:bg-[#e2e8f0] hover:text-[#0f172a]'
            }`}
          >
            <CalendarRange className="h-4 w-4" />
            <span>Telesales Daily Call Details Organizer</span>
          </button>

          <button
            type="button"
            disabled={isTabErrorBlocked && activeTab !== 'organizer'}
            onPointerEnter={() => {
              prefetchOrganizerChunks();
              void ensureDefaultWrapupMappingLoaded();
            }}
            onFocus={() => {
              prefetchOrganizerChunks();
              void ensureDefaultWrapupMappingLoaded();
            }}
            onClick={() => {
              prefetchOrganizerChunks();
              void ensureDefaultWrapupMappingLoaded();
              handleSwitchTab('organizer');
            }}
            className={`inline-flex items-center gap-2 px-4 py-2 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
              activeTab === 'organizer'
                ? 'bg-[#15803d] text-white shadow-sm'
                : 'bg-[#f1f5f9] text-[#475569] hover:bg-[#e2e8f0] hover:text-[#0f172a]'
            }`}
          >
            <FileSpreadsheet className="h-4 w-4" />
            <span>File Organizer</span>
          </button>

          <button
            type="button"
            disabled={isTabErrorBlocked && activeTab !== 'combiner'}
            onPointerEnter={() => {
              prefetchCombinerChunks();
            }}
            onFocus={() => {
              prefetchCombinerChunks();
            }}
            onClick={() => {
              prefetchCombinerChunks();
              handleSwitchTab('combiner');
            }}
            className={`inline-flex items-center gap-2 px-4 py-2 text-xs sm:text-sm font-semibold rounded-lg transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
              activeTab === 'combiner'
                ? 'bg-[#15803d] text-white shadow-sm'
                : 'bg-[#f1f5f9] text-[#475569] hover:bg-[#e2e8f0] hover:text-[#0f172a]'
            }`}
          >
            <Layers className="h-4 w-4" />
            <span>Combine and Organized File</span>
          </button>
        </nav>

        <div className="flex-1 flex items-center justify-center min-w-0 px-2">
          {(() => {
            if (activeTab === 'tsCallCombine') return null;
            const blockingCount = activeTab === 'combiner' ? totalErrors : singleErrorRowCount;
            if (blockingCount <= 0) return null;
            return (
              <button
                type="button"
                role="alert"
                aria-live="assertive"
                onClick={() => {
                  if (activeTab === 'combiner') {
                    setOpenErrorsSignal((s) => s + 1);
                  } else {
                    setOrganizerSubTab('filePreview');
                    setErrorsOnly(true);
                    setPage(1);
                  }
                }}
                title="Errors found — click to open Error Preview inside File Preview"
                className="inline-flex items-center gap-1.5 rounded-full bg-[#7f1d1d] hover:bg-[#991b1b] text-white px-3 py-1 text-[11px] font-bold whitespace-nowrap shrink-0 cursor-pointer shadow-sm animate-pulse transition-colors"
              >
                <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                <span>Error Found ({blockingCount.toLocaleString()})</span>
              </button>
            );
          })()}
        </div>

        <div className="flex items-center justify-end gap-2 shrink-0">
          {/* Inline Exporting/Combine Progress Indicator beside Reset button */}
          {(() => {
            const isAllExp = Boolean(activeAllExportKey && allExportProgress);
            const isCmExp = Boolean(isExportingCustomerMapping && customerMappingExportProgress);
            const isComb = Boolean(isCombining && combineProgress);
            const isSingleExp = Boolean(isExporting && exportProgress);
            const hasActiveJob = isAllExp || isCmExp || isComb || isSingleExp;

            if (!hasActiveJob && !exportToastState) return null;

            const isDone = !hasActiveJob && Boolean(exportToastState?.done);
            const pctVal = hasActiveJob
              ? isComb
                ? combineProgress!.percent ?? 0
                : isCmExp
                  ? customerMappingExportProgress!.percent ?? 0
                  : isAllExp
                    ? allExportProgress!.percent ?? 0
                    : exportProgress!.percent ?? 0
              : exportToastState!.percent;

            const labelText = isDone
              ? exportToastState!.phase || 'Done'
              : isComb
                ? `Combining ${formatProgressPct(pctVal)}`
                : exportToastState && !hasActiveJob
                  ? exportToastState.phase === 'Process Done'
                    ? 'Process Done'
                    : `${exportToastState.phase} ${formatProgressPct(pctVal)}`
                  : `Exporting ${formatProgressPct(pctVal)}`;

            return (
              <div
                role="status"
                aria-live="polite"
                className="min-w-[175px] max-w-[280px] shrink-0 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] overflow-hidden shadow-xs"
              >
                <div className="flex items-center gap-2 px-3 py-1 text-xs font-semibold text-[#0f172a]">
                  {isDone ? (
                    <Check className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                  ) : (
                    <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d] shrink-0" />
                  )}
                  <span className="truncate whitespace-nowrap tabular-nums">{labelText}</span>
                  {isAllExp && (
                    <button
                      type="button"
                      onClick={handleCancelAllExport}
                      className="ml-auto text-[10px] font-semibold text-[#dc2626] hover:underline cursor-pointer shrink-0 whitespace-nowrap"
                    >
                      Cancel
                    </button>
                  )}
                </div>
                <div className="w-full h-[3px] bg-[#e2e8f0]">
                  <div
                    className="h-full bg-[#15803d] transition-all duration-150 ease-out"
                    style={{ width: `${Math.min(100, Math.max(isDone ? 100 : 2, pctVal))}%` }}
                  />
                </div>
              </div>
            );
          })()}

          <button
            type="button"
            disabled={isTabErrorBlocked || !hasAnyActiveWork}
            onClick={() => setResetConfirmOpen(true)}
            title={
              isResetGuardBlinking
                ? 'Preserved data from a previous tab is still loaded — click to confirm Reset / Clear All'
                : activeTab === 'tsCallCombine'
                  ? 'Reset Telesales Daily Call Details Organizer tab'
                  : activeTab === 'organizer'
                    ? 'Reset tab & remove uploaded file'
                    : 'Reset tab & remove all uploaded and reference files'
            }
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed disabled:border-[#e2e8f0] disabled:text-[#94a3b8] disabled:hover:bg-white ${
              isResetGuardBlinking
                ? 'btn-reset-guard-blink'
                : 'border-[#fecaca] bg-white hover:bg-[#fef2f2] text-[#dc2626]'
            }`}
          >
            <RotateCcw className="h-3.5 w-3.5" />
            <span>{isResetGuardBlinking && hasOtherTabWork ? 'Clear All' : 'Reset'}</span>
          </button>
        </div>
      </header>

      <div
        className={
          activeTab === 'tsCallCombine'
            ? 'flex-1 flex flex-col min-h-0 overflow-hidden'
            : 'hidden'
        }
      >
        <Suspense
          fallback={
            <div className="flex-1 flex items-center justify-center text-xs text-[#64748b]">
              Loading…
            </div>
          }
        >
          <TsCallDetailsCombineView
            resetSignal={tsCombineResetSignal}
            onShowToast={showToast}
            onExportProgress={showCompactExportToast}
            sharedReferenceLoaded={Boolean(
              referenceFiles.allCityCold || referenceFiles.mainCohort
            )}
            sharedReferenceSummary={[
              referenceFiles.allCityCold?.fileName,
              referenceFiles.mainCohort?.fileName,
            ]
              .filter(Boolean)
              .join(' + ')}
            onRequestSharedCustomerStatusLookup={handleRequestSharedCustomerStatusLookup}
            onWorkStateChange={setTsCombineHasWork}
            onPreviewFile={handleOpenPreviewFile}
          />
        </Suspense>
      </div>

      {activeTab === 'tsCallCombine' ? null : activeTab === 'combiner' ? (
        <Suspense
          fallback={
            <div className="flex-1 flex items-center justify-center text-xs text-[#64748b]">
              Loading…
            </div>
          }
        >
          <CombinerView
            files={combinerFiles}
            pendingRequiredFiles={pendingRequiredFiles}
            pendingCallDetailsFiles={pendingCallDetailsFiles}
            onStageFiles={handleStageCombinerFiles}
            onRemoveStagedFile={handleRemoveStagedFile}
            onClearPendingRequiredFiles={handleClearPendingRequiredFiles}
            onClearPendingCallDetailsFiles={handleClearPendingCallDetailsFiles}
            onClearStagedFiles={handleClearStagedFiles}
            onUploadStagedFiles={handleUploadStagedFiles}
            uploadCompleted={uploadCompleted}
            isCombiningAll={isCombiningAll}
            combineAllProgress={combineAllProgress}
            onCombineAllData={handleCombineAllData}
            inspectBatchProgress={inspectBatchProgress}
            onAddFiles={handleAddCombinerFiles}
            onRemoveFile={handleRemoveCombinerFile}
            onMoveFile={handleMoveCombinerFile}
            onReorderFileToIndex={handleReorderFileToIndex}
            onClearAll={handleClearCombinerFiles}
            applyRules={combinerApplyRules}
            onChangeApplyRules={handleChangeCombinerApplyRules}
            errorRows={errorRows}
            errorHeaders={errorHeaders}
            errorColumns={errorColumns}
            totalErrors={totalErrors}
            summaryErrorCount={initialCombinerErrorCount ?? totalErrors}
            totalRowsScanned={totalRowsScanned}
            errorsCapped={errorsCapped}
            hasScannedErrors={hasScannedErrors}
            isScanningErrors={isScanningErrors}
            errorScanProgress={errorScanProgress}
            errorScanDurationMs={errorScanDurationMs}
            errorFileSummaries={errorFileSummaries}
            errorColumnSummaries={errorColumnSummaries}
            isFixingErrors={isFixingErrors}
            lastFixSummary={lastFixSummary}
            onScanErrors={handleScanCombinedErrors}
            onFixAllErrors={handleFixAllCombinerErrors}
            overrides={combinerOverrides}
            overridesVersion={combinerOverridesVersion}
            onUpdateCellOverride={handleUpdateCombinerOverride}
            onBulkUpdateOverrides={handleBulkUpdateCombinerOverrides}
            onClearOverrides={handleClearCombinerOverrides}
            wrapupMappedCount={combinerWrapupMappedCount}
            onOpenWrapupMapping={handleOpenCombinerWrapupModal}
            combinerWrapupMap={combinerWrapupMap}
            wrapupColumnName={combinerWrapupData.columnName}
            wrapupTotalRows={combinerWrapupData.totalRows}
            wrapupItems={combinerWrapupData.items}
            isLoadingWrapups={combinerWrapupData.isLoading}
            wrapupProgress={combinerWrapupData.progress}
            onLoadWrapups={() => handleLoadCombinerWrapups(false)}
            onApplyWrapupMapping={handleApplyCombinerWrapupMapping}
            previewData={combinerPreviewData}
            isLoadingPreview={isLoadingCombinerPreview}
            combinePreviewProgress={combinePreviewProgress}
            onRequestPreview={handleRequestCombinerPreview}
            colUniqueValues={combinerColUniqueValues}
            onRequestColUniqueValues={handleRequestCombinerColUniqueValues}
            customerMappingStats={
              customerMappingSource === 'combiner' ? customerMappingStats : null
            }
            customerMappingRows={
              customerMappingSource === 'combiner' ? customerMappingRows : []
            }
            customerMappingTotalFiltered={
              customerMappingSource === 'combiner' ? customerMappingTotalFiltered : 0
            }
            customerMappingStale={customerMappingStale}
            isBuildingCustomerMapping={isBuildingCustomerMapping}
            customerMappingProgress={customerMappingProgress}
            customerMappingDurationMs={customerMappingDurationMs}
            isLoadingCustomerMappingPage={isLoadingCustomerMappingPage}
            isExportingCustomerMapping={isExportingCustomerMapping}
            customerMappingExportProgress={customerMappingExportProgress}
            onBuildCustomerMapping={handleBuildCustomerMapping}
            periodMode={customerMappingDateRange.mode}
            dateRangeStart={customerMappingDateRange.startDate}
            dateRangeEnd={customerMappingDateRange.endDate}
            onChangeDateRange={(next) =>
              handleChangeCustomerMappingDateRange(next, 'combiner')
            }
            customerMappingColUniqueValues={customerMappingColUniqueValues}
            onRequestCustomerMappingColUniqueValues={handleRequestCustomerMappingColUniqueValues}
            onRequestCustomerMappingPage={handleRequestCustomerMappingPage}
            onExportCustomerMapping={handleExportCustomerMapping}
            activeAllExportKey={activeAllExportKey}
            queuedAllExportKeys={queuedAllExportKeys}
            allExportProgress={allExportProgress}
            allExportRowCounts={allExportRowCounts}
            rawZipStats={rawZipExportStats}
            activeAllExportPreviewKey={activeAllExportPreviewKey}
            isLoadingAllExportPreview={isLoadingAllExportPreview}
            allExportPreview={allExportPreview}
            allExportError={allExportError}
            onPreviewAllFile={handlePreviewAllFilesItem}
            onCloseAllExportPreview={handleCloseAllExportPreview}
            onExportAllFile={handleExportAllFilesItem}
            onExportWorkbook={handleExportWorkbook}
            onCancelAllExport={handleCancelAllExport}
            onDismissAllExportError={() => setAllExportError(null)}
            orderedCustomerRef={orderedCustomerRef}
            isLoadingOrderedCustomer={isLoadingOrderedCustomer}
            orderedCustomerError={orderedCustomerError}
            onUploadOrderedCustomer={handleLoadOrderedCustomerFile}
            onClearOrderedCustomer={handleClearOrderedCustomerFile}
            referenceFiles={referenceFiles}
            referenceLoading={referenceLoading}
            referenceProgress={referenceProgress}
            referenceErrors={referenceErrors}
            allCityColdFixed={allCityColdFixed}
            extraFolderName={extraFolderName}
            extraFolderPaths={extraFolderPaths}
            rawReferenceFiles={referenceFilesRaw}
            onPreviewFile={handleOpenPreviewFile}
            extraFolderStatus={extraFolderStatus}
            resetVersion={combinerResetVersion}
            openErrorsSignal={openErrorsSignal}
            onToggleAllCityColdFixed={handleToggleAllCityColdFixed}
            onUploadReferenceFile={handleLoadReferenceFile}
            onClearReferenceFile={handleClearReferenceFile}
            onSelectReferenceFolder={handleSelectReferenceFolder}
            uniqueLeadStatusCount={uniqueLeadStatuses.length}
            unmatchedLeadStatusCount={unmatchedLeadStatusCount}
            uniqueLeadStatusItems={uniqueLeadStatuses}
            customLeadStatusMap={customLeadStatusMap}
            onApplyLeadStatusMapping={handleApplyLeadStatusMapping}
            onOpenLeadStatusMapping={() => setShowLeadStatusModal(true)}
            onCombine={handleCombineFiles}
            isCombining={isCombining}
            combineProgress={combineProgress}
            error={combineError}
            combinerColumns={combinerColumns}
            combinerSelectedColId={combinerSelectedColId}
            onSelectCombinerColumn={setCombinerSelectedColId}
            onUpdateCombinerColumn={handleUpdateCombinerColumn}
            onAutoDetectCombinerColumns={handleAutoDetectCombinerColumns}
            onSetAllCombinerColumnsText={handleSetAllCombinerColumnsText}
            globalErrorHandling={globalErrorHandling}
            onChangeGlobalErrorHandling={setGlobalErrorHandling}
            autoFix={combinerAutoFix}
            onChangeAutoFix={handleChangeCombinerAutoFix}
          />
        </Suspense>
      ) : !meta || isParsing ? (
        <div
          className="flex-1 flex flex-col min-h-0"
          onDragEnter={() => {
            prefetchOrganizerChunks();
            ensureWorker();
          }}
        >
          <DropzoneView
            onFileSelected={handleFileSelected}
            onSelectRequiredDataFolder={(files) =>
              void handleStageCombinerFiles(files, { referenceOnly: true })
            }
            pendingRequiredFiles={pendingRequiredFiles}
            pendingCallDetailsFiles={pendingCallDetailsFiles}
            onRemoveStagedFile={handleRemoveStagedFile}
            onStageFiles={handleStageCombinerFiles}
            onUploadStagedFiles={handleUploadStagedFiles}
            onClearStagedFiles={handleClearStagedFiles}
            isParsing={isParsing}
            progress={parseProgress}
            error={parseError}
            referenceFiles={referenceFiles}
            referenceLoading={referenceLoading}
            referenceProgress={referenceProgress}
            referenceErrors={referenceErrors}
            extraFolderName={extraFolderName}
            extraFolderPaths={extraFolderPaths}
            rawReferenceFiles={referenceFilesRaw}
            onPreviewFile={handleOpenPreviewFile}
            extraFolderStatus={extraFolderStatus}
            allCityColdFixed={allCityColdFixed}
            onToggleAllCityColdFixed={handleToggleAllCityColdFixed}
            uploadLocked={
              organizerUploadTriggered &&
              !isParsing &&
              !hasAnyReferenceFileLoaded(referenceLoading) &&
              !parseError &&
              !hasAnyReferenceFileLoaded(referenceErrors) &&
              pendingCallDetailsFiles.length === 0 &&
              Object.keys(pendingRequiredFiles).length === 0 &&
              (Boolean(meta) || hasAnyReferenceFileLoaded(referenceFiles))
            }
          />
        </div>
      ) : (
        <Suspense
          fallback={
            <div className="flex-1 flex items-center justify-center text-xs text-[#64748b]">
              Loading workspace…
            </div>
          }
        >
          <OrganizerWorkspace
            meta={meta}
            columns={columns}
            selectedColumnId={selectedColumnId}
            pageRows={pageRows}
            totalFiltered={totalFiltered}
            page={page}
            pageSize={pageSize}
            searchQuery={searchQuery}
            errorsOnly={errorsOnly}
            isLoadingPage={isLoadingPage}
            globalErrorHandling={globalErrorHandling}
            overrides={singleOverrides}
            wrapupMap={singleWrapupMap}
            hasWrapupColumn={hasWrapupColumn}
            wrapupMappedCount={singleWrapupMappedCount}
            wrapupColumnName={singleWrapupData.columnName}
            wrapupTotalRows={singleWrapupData.totalRows}
            wrapupItems={singleWrapupData.items}
            isLoadingWrapups={singleWrapupData.isLoading}
            wrapupProgress={singleWrapupData.progress}
            singleErrorRowCount={singleErrorRowCount}
            summarySingleErrorCount={initialSingleErrorCount ?? singleErrorRowCount}
            singleErrorScanPct={singleErrorScanPct}
            isScanningSingleErrors={isScanningSingleErrors}
            hasScannedSingleErrors={hasScannedSingleErrors}
            isFixingSingleErrors={isFixingSingleErrors}
            onFixAllSingleErrors={handleFixAllSingleErrors}
            isExporting={isExporting}
            lastExportInfo={lastOrganizerExport}
            hasSourceFile={organizerSourceItems.length > 0}
            activeSubTab={organizerSubTab}
            onChangeSubTab={setOrganizerSubTab}
            onFileSelected={handleFileSelected}
            onLoadSample={handleLoadSample}
            onOpenSheetPicker={() => setShowSheetPicker(true)}
            onOpenErrorPreview={() => setShowSingleErrorPreviewModal(true)}
            onOpenWrapupMappingModal={handleOpenSingleWrapupModal}
            onLoadWrapups={() => handleLoadSingleWrapups(false)}
            onApplyWrapupMapping={handleApplyCombinerWrapupMapping}
            onSelectColumn={setSelectedColumnId}
            onUpdateColumn={handleUpdateColumn}
            onMapColumnSource={handleMapColumnSource}
            onAutoDetectAll={handleAutoDetectAll}
            onSetAllToText={handleSetAllToText}
            onUpdateOverride={handleUpdateSingleOverride}
            onBulkUpdateOverrides={handleBulkUpdateSingleOverrides}
            onChangePage={setPage}
            onChangePageSize={(size) => {
              setPageSize(size);
              setPage(1);
            }}
            onChangeSearch={(q) => {
              setSearchQuery(q);
              setPage(1);
            }}
            onToggleErrorsOnly={() => {
              setErrorsOnly((prev) => !prev);
              setPage(1);
            }}
            onChangeGlobalErrorHandling={setGlobalErrorHandling}
            columnFilters={singleColFilters}
            colUniqueValues={singleColUniqueValues}
            onRequestColUniqueValues={handleRequestSingleColUniqueValues}
            onChangeColumnFilter={handleChangeSingleColFilter}
            onClearColumnFilters={handleClearSingleColFilters}
            onExportCsv={() => setExportModalFormat('csv')}
            onExportXlsx={() => setExportModalFormat('xlsx')}
            exportError={exportError?.message ?? null}
            onRetryExport={() => {
              if (exportError) void handleExport(exportError.opts);
            }}
            onDismissExportError={() => setExportError(null)}
            onReset={handleReset}
            referenceFiles={referenceFiles}
            referenceLoading={referenceLoading}
            referenceProgress={referenceProgress}
            referenceErrors={referenceErrors}
            allCityColdFixed={allCityColdFixed}
            extraFolderName={extraFolderName}
            extraFolderStatus={extraFolderStatus}
            onToggleAllCityColdFixed={handleToggleAllCityColdFixed}
            onUploadReferenceFile={handleLoadReferenceFile}
            onClearReferenceFile={handleClearReferenceFile}
            onSelectReferenceFolder={handleSelectReferenceFolder}
            pendingRequiredFiles={pendingRequiredFiles}
            pendingCallDetailsFiles={pendingCallDetailsFiles}
            onRemoveStagedFile={handleRemoveStagedFile}
            onStageFiles={handleStageCombinerFiles}
            onUploadStagedFiles={handleUploadStagedFiles}
            onClearStagedFiles={handleClearStagedFiles}
            extraFolderPaths={extraFolderPaths}
            rawReferenceFiles={referenceFilesRaw}
            rawMainFile={singleFileRef.current}
            onPreviewFile={handleOpenPreviewFile}
            uploadLocked={
              organizerUploadTriggered &&
              !isParsing &&
              !hasAnyReferenceFileLoaded(referenceLoading) &&
              !parseError &&
              !hasAnyReferenceFileLoaded(referenceErrors) &&
              pendingCallDetailsFiles.length === 0 &&
              Object.keys(pendingRequiredFiles).length === 0 &&
              (Boolean(meta) || hasAnyReferenceFileLoaded(referenceFiles))
            }
            uniqueLeadStatusItems={uniqueLeadStatuses}
            customLeadStatusMap={customLeadStatusMap}
            onApplyLeadStatusMapping={handleApplyLeadStatusMapping}
            leadStatusMappingError={leadStatusMappingError}
            customerMappingStats={
              customerMappingSource === 'organizer' ? customerMappingStats : null
            }
            customerMappingRows={
              customerMappingSource === 'organizer' ? customerMappingRows : []
            }
            customerMappingTotalFiltered={
              customerMappingSource === 'organizer' ? customerMappingTotalFiltered : 0
            }
            customerMappingStale={customerMappingStale}
            isBuildingCustomerMapping={isBuildingCustomerMapping}
            customerMappingProgress={customerMappingProgress}
            isLoadingCustomerMappingPage={isLoadingCustomerMappingPage}
            isExportingCustomerMapping={isExportingCustomerMapping}
            customerMappingExportProgress={customerMappingExportProgress}
            onBuildCustomerMapping={handleBuildOrganizerCustomerMapping}
            periodMode={customerMappingDateRange.mode}
            dateRangeStart={customerMappingDateRange.startDate}
            dateRangeEnd={customerMappingDateRange.endDate}
            onChangeDateRange={(next) =>
              handleChangeCustomerMappingDateRange(next, 'organizer')
            }
            customerMappingColUniqueValues={customerMappingColUniqueValues}
            onRequestCustomerMappingColUniqueValues={handleRequestCustomerMappingColUniqueValues}
            onRequestCustomerMappingPage={handleRequestCustomerMappingPage}
            onExportCustomerMapping={handleExportCustomerMapping}
            error={combineError}
          />

          {showSheetPicker && (
              <SheetPickerModal
                isOpen={showSheetPicker}
                fileName={meta.fileName}
                sheets={meta.sheetSummaries}
                activeSheet={meta.activeSheet}
                onSelectSheet={handleSelectSheet}
                onClose={() => setShowSheetPicker(false)}
              />
            )}

            {exportModalFormat && (
              <ExportModal
                isOpen={Boolean(exportModalFormat)}
                format={exportModalFormat}
                defaultFileName={meta.fileName}
                onExport={handleExport}
                onClose={() => setExportModalFormat(null)}
              />
            )}

            {showSingleErrorPreviewModal && (
              <ErrorRowsPreviewModal
                isOpen={showSingleErrorPreviewModal}
                fileName={meta.fileName}
                totalRows={meta.rowCount}
                totalErrorRows={singleErrorRowCount}
                rowsScanned={singleErrorRowsScanned}
                scanPercent={singleErrorScanPct}
                isScanning={isScanningSingleErrors}
                errorRows={singleErrorPreviewRows}
                columns={columns}
                globalErrorHandling={globalErrorHandling}
                wrapupMap={singleWrapupMap}
                onSwitchToErrorsOnly={() => {
                  setShowSingleErrorPreviewModal(false);
                  setErrorsOnly(true);
                  setPage(1);
                }}
                onClose={() => setShowSingleErrorPreviewModal(false)}
              />
            )}
          </Suspense>
      )}



      {wrapupModal.isOpen && (
        <Suspense fallback={null}>
          <WrapupMappingModal
            isOpen={wrapupModal.isOpen}
            columnName={wrapupModal.columnName}
            totalRows={wrapupModal.totalRows}
            items={wrapupModal.items}
            isLoading={wrapupModal.isLoading}
            progress={wrapupModal.progress}
            activeMapping={
              wrapupModal.scope === 'combiner' ? combinerWrapupMap : singleWrapupMap
            }
            onApply={(nextMap) => {
              if (wrapupModal.scope === 'combiner') {
                setCombinerWrapupMap(nextMap);
                setCustomerMappingStale(true);
              } else {
                setSingleWrapupMap(nextMap);
              }
              const cnt = Object.keys(nextMap).length;
              showToast(
                cnt === 0
                  ? 'Wrap-up values kept as original'
                  : `Applied ${cnt} Wrap-up mapping${cnt === 1 ? '' : 's'}`
              );
            }}
            onClose={() => setWrapupModal((prev) => ({ ...prev, isOpen: false }))}
          />
        </Suspense>
      )}

      {showLeadStatusModal && (
        <Suspense fallback={null}>
          <LeadStatusMappingModal
            isOpen={showLeadStatusModal}
            items={uniqueLeadStatuses}
            customMapping={customLeadStatusMap}
            onApply={handleApplyLeadStatusMapping}
            onClose={() => setShowLeadStatusModal(false)}
          />
        </Suspense>
      )}

      {resetConfirmOpen && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="reset-confirm-title"
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4 backdrop-blur-[1px]"
          onClick={() => setResetConfirmOpen(false)}
        >
          <div
            className="w-full max-w-md rounded-xl border border-[#cbd5e1] bg-white p-5 shadow-xl space-y-4"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start gap-3">
              <div className="h-9 w-9 rounded-full bg-[#fef2f2] border border-[#fecaca] flex items-center justify-center shrink-0">
                <AlertTriangle className="h-4.5 w-4.5 text-[#dc2626]" />
              </div>
              <div className="min-w-0">
                <h2
                  id="reset-confirm-title"
                  className="text-sm font-bold text-[#0f172a]"
                >
                  Confirm Reset / Clear All
                </h2>
                <p className="mt-1 text-xs text-[#475569]">
                  Loaded or in-progress data is preserved across tab switches. Confirm which workspace data you want to clear:
                </p>
                <ul className="mt-2 space-y-1 text-xs text-[#0f172a] font-medium">
                  {tsCombineHasWork && (
                    <li className="flex items-center gap-1.5">
                      <span className="h-1.5 w-1.5 rounded-full bg-[#dc2626]" />
                      <span>Telesales Daily Call Details Organizer</span>
                    </li>
                  )}
                  {hasOrganizerWork && (
                    <li className="flex items-center gap-1.5">
                      <span className="h-1.5 w-1.5 rounded-full bg-[#dc2626]" />
                      <span>File Organizer</span>
                    </li>
                  )}
                  {hasCombinerWork && (
                    <li className="flex items-center gap-1.5">
                      <span className="h-1.5 w-1.5 rounded-full bg-[#dc2626]" />
                      <span>Combined &amp; Organized File</span>
                    </li>
                  )}
                </ul>
              </div>
            </div>

            <div className="flex flex-wrap items-center justify-end gap-2 pt-2 border-t border-[#e2e8f0]">
              <button
                type="button"
                onClick={() => setResetConfirmOpen(false)}
                className="px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#334155] cursor-pointer"
              >
                Cancel
              </button>
              {hasOtherTabWork &&
                ((activeTab === 'tsCallCombine' && tsCombineHasWork) ||
                  (activeTab === 'organizer' && hasOrganizerWork) ||
                  (activeTab === 'combiner' && hasCombinerWork)) && (
                  <button
                    type="button"
                    onClick={handleConfirmResetCurrentTab}
                    className="px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#fecaca] bg-[#fef2f2] hover:bg-[#fee2e2] text-[#b91c1c] cursor-pointer"
                  >
                    Reset Current Tab
                  </button>
                )}
              <button
                type="button"
                onClick={handleClearAllTabs}
                className="px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#dc2626] hover:bg-[#b91c1c] text-white cursor-pointer"
              >
                Clear All Tabs
              </button>
            </div>
          </div>
        </div>
      )}

      <FilePreviewModal
        isOpen={previewModalOpen}
        onClose={() => {
          setPreviewModalOpen(false);
          setPreviewTarget({ file: null, title: '', roleLabel: undefined });
        }}
        file={previewTarget.file}
        title={previewTarget.title}
        roleLabel={previewTarget.roleLabel}
      />

      {toastMessage && (
        <div
          role="status"
          aria-live="polite"
          className="fixed bottom-5 right-5 z-50 flex items-center gap-2 rounded-lg border border-[#cbd5e1] bg-white px-4 py-2.5 text-xs font-medium text-[#0f172a] shadow-lg"
        >
          <Check className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
          <span>{toastMessage}</span>
        </div>
      )}
    </div>
  );
}
