import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ChevronsLeft,
  ChevronsRight,
  Download,
  Eye,
  FileSpreadsheet,
  Filter,
  FolderOpen,
  Globe,
  Layers,
  Loader2,
  Play,
  RotateCcw,
  SlidersHorizontal,
  X,
} from 'lucide-react';
import { formatBytes, formatProgressPct, getTodayYmd, roundProgressPct } from '../utils/formatters';
import {
  buildCustomerSourceLookupsFast,
  detectCustomerSourceRoleFromFileName,
  discoverCustomerSourceFiles,
  parseCustomerSourceFile,
  type CustomerSourceFileEntry,
  type CustomerSourceRow,
  type DiscoveredCustomerSourceFile,
} from '../utils/customerSource';
import { isOnlyTelesalesAndKamOrderFileName } from '../utils/customerSourceShared';
import {
  computeTsExportDefaultNames,
  countFileDataRowsFastOnly,
  DEFAULT_GLOBAL_COLUMN_FORMATS,
  discoverTsCallDetailsFilesWithSummary,
  ensureGlobalFormatsForSheets,
  exportCombinedSheetCsv,
  exportCombinedSheetsXlsx,
  formatCellForDisplay,
  getEffectiveColumnFormat,
  loadGlobalColumnFormats,
  pickDefaultCombinedSheet,
  pickTargetStatusSheetName,
  processAndCombineTsWorkbooks,
  resetGlobalColumnFormats,
  saveGlobalColumnFormats,
  type CombinedSheetData,
  type TsColumnFormat,
  type TsCombineDiagnostics,
  type TsFileProcessStatus,
  type TsProcessProgress,
} from '../utils/tsCallDetailsCombiner';
import { TsExportRenameModal, type TsExportModalConfig } from './TsExportRenameModal';

const SKIP_REASON_LABELS: Record<string, string> = {
  temp_or_hidden: 'Temp / Hidden',
  unsupported_extension: 'Invalid Ext',
  pattern_mismatch: 'Pattern Mismatch',
  invalid_date: 'Invalid Date',
  invalid_date_range: 'Invalid Range',
  before_start_date: 'Before Start',
  after_end_date: 'After End',
};

interface SharedCustomerStatusLookupPayload {
  entries: Array<[number, string]>;
  allCityColdEntries?: Array<[number, string]>;
  allCityColdCount: number;
  mainCohortCount: number;
  sourceLabel: string;
}

interface TsCallDetailsCombineViewProps {
  resetSignal?: number;
  onShowToast?: (message: string) => void;
  onExportProgress?: (
    state: { phase: string; percent: number; done?: boolean } | null
  ) => void;
  sharedReferenceLoaded?: boolean;
  sharedReferenceSummary?: string;
  onRequestSharedCustomerStatusLookup?: () => Promise<SharedCustomerStatusLookupPayload>;
  onWorkStateChange?: (hasWork: boolean) => void;
  onPreviewFile?: (file: File, title: string, roleLabel?: string) => void;
}

type TsSubTab = 'files' | 'combine';

const FORMAT_OPTIONS: { value: TsColumnFormat; label: string }[] = [
  { value: 'str', label: 'str (text)' },
  { value: 'int', label: 'int (integer)' },
  { value: 'number', label: 'number (decimal)' },
  { value: 'percentage', label: 'percentage (0.00%)' },
  { value: 'date', label: 'date (YYYY-MM-DD)' },
  { value: 'datetime64', label: 'datetime64' },
  { value: 'duration', label: 'duration (HH:MM:SS)' },
  { value: 'currency', label: 'currency' },
  { value: 'boolean', label: 'boolean (TRUE/FALSE)' },
];

const FORMAT_BADGE_CLASS: Record<TsColumnFormat, string> = {
  str: 'bg-[#f1f5f9] text-[#334155] border-[#cbd5e1]',
  int: 'bg-[#eff6ff] text-[#1d4ed8] border-[#bfdbfe]',
  number: 'bg-[#e0f2fe] text-[#0369a1] border-[#bae6fd]',
  percentage: 'bg-[#f0fdfa] text-[#0f766e] border-[#99f6e4]',
  date: 'bg-[#fef3c7] text-[#92400e] border-[#fde68a]',
  datetime64: 'bg-[#ffedd5] text-[#9a3412] border-[#fed7aa]',
  duration: 'bg-[#fce7f3] text-[#9d174d] border-[#fbcfe8]',
  currency: 'bg-[#ecfdf5] text-[#15803d] border-[#bbf7d0]',
  boolean: 'bg-[#f3e8ff] text-[#6b21a8] border-[#e9d5ff]',
};

const PAGE_SIZE_OPTIONS = [50, 100, 200] as const;

export const TsCallDetailsCombineView: React.FC<TsCallDetailsCombineViewProps> = ({
  resetSignal = 0,
  onShowToast,
  onExportProgress,
  sharedReferenceLoaded = false,
  sharedReferenceSummary = '',
  onRequestSharedCustomerStatusLookup,
  onWorkStateChange,
  onPreviewFile,
}) => {
  const folderInputRef = useRef<HTMLInputElement | null>(null);
  const filesInputRef = useRef<HTMLInputElement | null>(null);

  const [subTab, setSubTab] = useState<TsSubTab>('files');
  const [startDate, setStartDate] = useState(() => getTodayYmd());
  const [endDate, setEndDate] = useState(() => getTodayYmd());
  const [rawFiles, setRawFiles] = useState<File[]>([]);
  const [isDragging, setIsDragging] = useState(false);

  // Extra Required Files staged metadata (parsed only when Process is clicked)
  const [selectedAllCityCold, setSelectedAllCityCold] =
    useState<DiscoveredCustomerSourceFile | null>(null);
  const [selectedMainCohort, setSelectedMainCohort] =
    useState<DiscoveredCustomerSourceFile | null>(null);
  const [extraFileRowCounts, setExtraFileRowCounts] = useState<{
    mainCohort?: number;
    allCityCold?: number;
  }>({});
  const [extraFileStatus, setExtraFileStatus] = useState<{
    mainCohort?: TsFileProcessStatus;
    allCityCold?: TsFileProcessStatus;
  }>({});

  const [fileRowCounts, setFileRowCounts] = useState<Record<string, number>>({});
  const [countingIds, setCountingIds] = useState<Record<string, boolean>>({});
  const countingActiveRef = useRef<Set<string>>(new Set());

  const [isProcessing, setIsProcessing] = useState(false);
  const [processCancelled, setProcessCancelled] = useState(false);
  const [processProgress, setProcessProgress] = useState<TsProcessProgress | null>(null);
  const [fileProcessMap, setFileProcessMap] = useState<Record<string, TsFileProcessStatus>>({});
  const [error, setError] = useState<string | null>(null);
  const [showMissingDatesModal, setShowMissingDatesModal] = useState(false);
  const [dismissedMissingDatesKey, setDismissedMissingDatesKey] = useState('');

  const [globalFormats, setGlobalFormats] = useState<Record<string, TsColumnFormat>>(() =>
    loadGlobalColumnFormats()
  );
  const [applyGlobally, setApplyGlobally] = useState(true);

  const [combinedSheets, setCombinedSheets] = useState<CombinedSheetData[]>([]);
  const [combineDiagnostics, setCombineDiagnostics] = useState<TsCombineDiagnostics | null>(null);
  const [selectedSheetKey, setSelectedSheetKey] = useState('');
  const [showFormatPanel, setShowFormatPanel] = useState(true);
  const [showSkippedDetails, setShowSkippedDetails] = useState(false);
  const [columnSearch, setColumnSearch] = useState('');

  const [columnFilters, setColumnFilters] = useState<Record<number, string[]>>({});
  const [openFilterColIdx, setOpenFilterColIdx] = useState<number | null>(null);
  const [filterPopoverSearch, setFilterPopoverSearch] = useState('');
  const filterPopoverRef = useRef<HTMLDivElement | null>(null);
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState<number>(200);
  const [isExporting, setIsExporting] = useState(false);
  const [exportModalConfig, setExportModalConfig] = useState<TsExportModalConfig | null>(null);

  useEffect(() => {
    if (openFilterColIdx === null) return;
    const onDown = (e: MouseEvent) => {
      if (filterPopoverRef.current && !filterPopoverRef.current.contains(e.target as Node)) {
        setOpenFilterColIdx(null);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [openFilterColIdx]);

  // Lifecycle, parsed mapping cache, and process run cancellation guard
  const isMountedRef = useRef(true);
  const processRunIdRef = useRef(0);
  const processAbortControllerRef = useRef<AbortController | null>(null);
  const parsedSourceCacheRef = useRef<Map<string, CustomerSourceFileEntry>>(new Map());

  useEffect(() => {
    isMountedRef.current = true;
    return () => {
      isMountedRef.current = false;
      processRunIdRef.current++;
      if (processAbortControllerRef.current) {
        processAbortControllerRef.current.abort();
        processAbortControllerRef.current = null;
      }
    };
  }, []);

  // Reset triggered from header Reset button or tab switch
  const prevResetRef = useRef(resetSignal);
  useEffect(() => {
    if (resetSignal !== prevResetRef.current) {
      prevResetRef.current = resetSignal;
      processRunIdRef.current++;
      if (processAbortControllerRef.current) {
        processAbortControllerRef.current.abort();
        processAbortControllerRef.current = null;
      }
      const today = getTodayYmd();
      setSubTab('files');
      setStartDate(today);
      setEndDate(today);
      setRawFiles([]);
      setSelectedAllCityCold(null);
      setSelectedMainCohort(null);
      setExtraFileRowCounts({});
      setExtraFileStatus({});
      setFileRowCounts({});
      setCountingIds({});
      countingActiveRef.current.clear();
      parsedSourceCacheRef.current.clear();
      setCombinedSheets([]);
      setCombineDiagnostics(null);
      setSelectedSheetKey('');
      setError(null);
      setIsProcessing(false);
      setProcessCancelled(false);
      setProcessProgress(null);
      setFileProcessMap({});
      setShowMissingDatesModal(false);
      setDismissedMissingDatesKey('');
      setColumnFilters({});
      setOpenFilterColIdx(null);
      setColumnSearch('');
      setShowSkippedDetails(false);
      setPage(1);
      setIsExporting(false);
      setExportModalConfig(null);
    }
  }, [resetSignal]);

  const hasActiveWork =
    rawFiles.length > 0 ||
    selectedAllCityCold !== null ||
    selectedMainCohort !== null ||
    combinedSheets.length > 0 ||
    isProcessing;

  useEffect(() => {
    onWorkStateChange?.(hasActiveWork);
  }, [hasActiveWork, onWorkStateChange]);

  const callDetailsCandidateFiles = useMemo(() => {
    const extraFileRefs = new Set<File>();
    if (selectedAllCityCold?.file) extraFileRefs.add(selectedAllCityCold.file);
    if (selectedMainCohort?.file) extraFileRefs.add(selectedMainCohort.file);
    return rawFiles.filter(
      (f) =>
        !extraFileRefs.has(f) &&
        !isOnlyTelesalesAndKamOrderFileName(f.name) &&
        detectCustomerSourceRoleFromFileName(f.name) === null
    );
  }, [rawFiles, selectedAllCityCold, selectedMainCohort]);

  const discoverySummary = useMemo(
    () => discoverTsCallDetailsFilesWithSummary(callDetailsCandidateFiles, startDate, endDate, 12),
    [callDetailsCandidateFiles, startDate, endDate]
  );

  // Strictly filtered list: ONLY pattern-matched files inside Start Date–End Date range
  const inRangeFiles = discoverySummary.matchedFiles;
  const missingDates = discoverySummary.missingDates;
  const missingDatesKey = useMemo(() => {
    if (
      rawFiles.length === 0 ||
      !startDate.trim() ||
      !endDate.trim() ||
      discoverySummary.rangeError ||
      missingDates.length === 0
    ) {
      return '';
    }
    return `${startDate.trim()}|${endDate.trim()}|${missingDates.map((m) => m.isoDate).join(',')}`;
  }, [rawFiles.length, startDate, endDate, discoverySummary.rangeError, missingDates]);

  const showMissingDatesAlert = Boolean(
    missingDatesKey && dismissedMissingDatesKey !== missingDatesKey
  );

  useEffect(() => {
    if (!missingDatesKey && showMissingDatesModal) {
      setShowMissingDatesModal(false);
    }
  }, [missingDatesKey, showMissingDatesModal]);

  const hasBothExtraFiles = selectedMainCohort !== null && selectedAllCityCold !== null;
  const canProcess = inRangeFiles.length > 0;

  // Lightweight dry-run row counting (CSV LF / XLSX dimension metadata only; never full parse)
  useEffect(() => {
    let cancelled = false;

    const countExtra = async () => {
      if (selectedMainCohort && extraFileRowCounts.mainCohort === undefined) {
        const c = await countFileDataRowsFastOnly(selectedMainCohort).catch(() => null);
        if (!cancelled) {
          setExtraFileRowCounts((prev) => ({ ...prev, mainCohort: c ?? -1 }));
        }
      }
      if (selectedAllCityCold && extraFileRowCounts.allCityCold === undefined) {
        const c = await countFileDataRowsFastOnly(selectedAllCityCold).catch(() => null);
        if (!cancelled) {
          setExtraFileRowCounts((prev) => ({ ...prev, allCityCold: c ?? -1 }));
        }
      }
    };
    void countExtra();

    if (inRangeFiles.length === 0) {
      return () => {
        cancelled = true;
      };
    }

    const pending = inRangeFiles.filter(
      (f) => fileRowCounts[f.id] === undefined && !countingActiveRef.current.has(f.id)
    );
    if (pending.length === 0) {
      return () => {
        cancelled = true;
      };
    }

    for (const f of pending) countingActiveRef.current.add(f.id);
    setCountingIds((prev) => {
      const next = { ...prev };
      for (const f of pending) next[f.id] = true;
      return next;
    });

    (async () => {
      for (const f of pending) {
        if (cancelled) break;
        try {
          const count = await countFileDataRowsFastOnly(f);
          if (!cancelled) {
            setFileRowCounts((prev) => ({ ...prev, [f.id]: count ?? -1 }));
          }
        } catch {
          if (!cancelled) {
            setFileRowCounts((prev) => ({ ...prev, [f.id]: -1 }));
          }
        } finally {
          countingActiveRef.current.delete(f.id);
          if (!cancelled) {
            setCountingIds((prev) => {
              const next = { ...prev };
              delete next[f.id];
              return next;
            });
          }
        }
      }
    })();

    return () => {
      cancelled = true;
    };
  }, [inRangeFiles, fileRowCounts, selectedMainCohort, selectedAllCityCold, extraFileRowCounts]);

  const targetStatusSheet = useMemo(() => {
    if (combinedSheets.length === 0) return null;
    const targetName = pickTargetStatusSheetName(combinedSheets.map((s) => s.name));
    if (targetName) {
      return combinedSheets.find((s) => s.name === targetName) ?? null;
    }
    return combinedSheets[0] ?? null;
  }, [combinedSheets]);

  const targetStatusRowCount = targetStatusSheet ? targetStatusSheet.rows.length : 0;

  const activeSheet = useMemo(
    () =>
      combinedSheets.find((s) => s.normalizedKey === selectedSheetKey) ??
      combinedSheets[0] ??
      null,
    [combinedSheets, selectedSheetKey]
  );

  const effectiveFormats = useMemo(
    () =>
      activeSheet
        ? activeSheet.columns.map((c) => getEffectiveColumnFormat(c, globalFormats))
        : [],
    [activeSheet, globalFormats]
  );

  const activeOverrideCount = useMemo(() => {
    if (!activeSheet) return 0;
    return activeSheet.columns.filter(
      (c) =>
        c.overrideFormat !== null ||
        Object.prototype.hasOwnProperty.call(globalFormats, c.normalizedKey)
    ).length;
  }, [activeSheet, globalFormats]);

  const activeColumnFilterCount = useMemo(
    () => Object.values(columnFilters).filter((arr) => arr.length > 0).length,
    [columnFilters]
  );

  const activeColUniqueValues = useMemo(() => {
    if (!activeSheet || openFilterColIdx === null) return [];
    const cIdx = openFilterColIdx;
    const fmt = effectiveFormats[cIdx] ?? 'str';
    const headerName = activeSheet.headers[cIdx];
    const counts = new Map<string, number>();
    for (let r = 0; r < activeSheet.rows.length; r++) {
      const disp = formatCellForDisplay(activeSheet.rows[r][cIdx] ?? '', fmt, headerName).trim();
      const label = disp === '' ? '(Blank)' : disp;
      counts.set(label, (counts.get(label) ?? 0) + 1);
    }
    return Array.from(counts.entries())
      .map(([value, count]) => ({ value, count }))
      .sort((a, b) => a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' }));
  }, [activeSheet, openFilterColIdx, effectiveFormats]);

  const filteredRowIndices = useMemo(() => {
    if (!activeSheet) return null;
    const activeEntries = Object.entries(columnFilters)
      .map(([k, vals]) => ({
        colIdx: Number(k),
        valSet: new Set(vals.map((v) => v.trim().toLowerCase())),
      }))
      .filter((entry) => entry.valSet.size > 0 && entry.colIdx < activeSheet.headers.length);

    if (activeEntries.length === 0) return null;

    const total = activeSheet.rows.length;
    const hits: number[] = [];
    for (let r = 0; r < total; r++) {
      const row = activeSheet.rows[r];
      let matchCols = true;
      for (let e = 0; e < activeEntries.length; e++) {
        const { colIdx, valSet } = activeEntries[e];
        const disp = formatCellForDisplay(
          row[colIdx] ?? '',
          effectiveFormats[colIdx] ?? 'str',
          activeSheet.headers[colIdx]
        ).trim();
        const normalized = (disp === '' ? '(blank)' : disp).toLowerCase();
        if (!valSet.has(normalized)) {
          matchCols = false;
          break;
        }
      }
      if (!matchCols) continue;
      hits.push(r);
    }
    return hits;
  }, [activeSheet, columnFilters, effectiveFormats]);

  const hasAnyRowFilter = filteredRowIndices !== null;
  const totalFilteredRows = activeSheet
    ? filteredRowIndices === null
      ? activeSheet.rows.length
      : filteredRowIndices.length
    : 0;

  const totalPages = Math.max(1, Math.ceil(totalFilteredRows / pageSize));
  const safePage = Math.min(page, totalPages);

  useEffect(() => {
    if (page !== safePage) setPage(safePage);
  }, [page, safePage]);

  const pageRows = useMemo(() => {
    if (!activeSheet) return [];
    const start = (safePage - 1) * pageSize;
    const end = Math.min(start + pageSize, totalFilteredRows);
    const out: { rowNum: number; cells: string[] }[] = [];
    for (let i = start; i < end; i++) {
      const idx = filteredRowIndices === null ? i : filteredRowIndices[i];
      out.push({ rowNum: idx + 1, cells: activeSheet.rows[idx] });
    }
    return out;
  }, [activeSheet, filteredRowIndices, safePage, pageSize, totalFilteredRows]);

  const filteredColumnEntries = useMemo(() => {
    if (!activeSheet) return [];
    const q = columnSearch.trim().toLowerCase();
    return activeSheet.columns
      .map((col, idx) => ({ col, idx }))
      .filter(({ col }) => !q || col.name.toLowerCase().includes(q));
  }, [activeSheet, columnSearch]);

  // Selection / Dry-Run Only on Folder or File Pick (no parsing, uploading, or pipeline run)
  const handleFilesAdded = (fileList: FileList | File[], isFolder: boolean) => {
    const rawArr = Array.from(fileList);
    if (rawArr.length === 0) return;
    // Strictly exclude only_telesales_and_kam_order.csv (reserved for File Organizer -> Required Data Folder)
    const excludedKamOrderCount = rawArr.filter((f) => isOnlyTelesalesAndKamOrderFileName(f.name)).length;
    const arr = rawArr.filter((f) => !isOnlyTelesalesAndKamOrderFileName(f.name));
    if (arr.length === 0) {
      if (excludedKamOrderCount > 0) {
        onShowToast?.(
          'only_telesales_and_kam_order.csv belongs exclusively in File Organizer → Required Data Folder.'
        );
      }
      return;
    }
    setError(null);
    setProcessCancelled(false);
    setDismissedMissingDatesKey('');
    setShowMissingDatesModal(false);
    setRawFiles(arr);
    setFileRowCounts({});
    setCountingIds({});
    setFileProcessMap({});
    setExtraFileRowCounts({});
    setExtraFileStatus({});
    setCombinedSheets([]);
    setSelectedSheetKey('');
    setCombineDiagnostics(null);
    setShowSkippedDetails(false);
    setColumnFilters({});
    setOpenFilterColIdx(null);
    setPage(1);
    countingActiveRef.current.clear();
    parsedSourceCacheRef.current.clear();

    const discovered = discoverCustomerSourceFiles(arr);
    const nextAllCity = discovered.allCityCold ?? (isFolder ? null : selectedAllCityCold);
    const nextMainCohort = discovered.mainCohort ?? (isFolder ? null : selectedMainCohort);
    setSelectedAllCityCold(nextAllCity);
    setSelectedMainCohort(nextMainCohort);

    const extraFileRefs = new Set<File>();
    if (nextAllCity?.file) extraFileRefs.add(nextAllCity.file);
    if (nextMainCohort?.file) extraFileRefs.add(nextMainCohort.file);
    const callCandidates = arr.filter(
      (f) =>
        !extraFileRefs.has(f) &&
        !isOnlyTelesalesAndKamOrderFileName(f.name) &&
        detectCustomerSourceRoleFromFileName(f.name) === null
    );
    const summary = discoverTsCallDetailsFilesWithSummary(callCandidates, startDate, endDate, 5);
    if (excludedKamOrderCount > 0) {
      onShowToast?.(
        'Skipped only_telesales_and_kam_order.csv (use it inside File Organizer → Required Data Folder).'
      );
    }
    if (summary.rangeError && summary.matchedCount === 0 && !(nextAllCity && nextMainCohort)) {
      setError(summary.rangeError);
    } else if (summary.matchedCount > 0) {
      const extraNote =
        nextAllCity && nextMainCohort
          ? 'Main Cohort & All City Cold matched'
          : 'Extra required mapping file(s) pending';
      onShowToast?.(
        `Dry-run ready: ${summary.matchedCount} call detail file(s) matched (${extraNote}). Click Process to start.`
      );
    } else if (nextAllCity && nextMainCohort) {
      onShowToast?.(
        'Main Cohort & All City Cold matched. Select Call Details files in range and click Process.'
      );
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (e.dataTransfer.files?.length) {
      handleFilesAdded(e.dataTransfer.files, false);
    }
  };

  const handleCancelProcess = () => {
    processRunIdRef.current++;
    if (processAbortControllerRef.current) {
      processAbortControllerRef.current.abort();
      processAbortControllerRef.current = null;
    }
    setIsProcessing(false);
    setProcessProgress(null);
    setProcessCancelled(true);
    setExtraFileStatus((prev) => ({
      mainCohort:
        prev.mainCohort &&
        (prev.mainCohort.status === 'processing' || prev.mainCohort.status === 'pending')
          ? { ...prev.mainCohort, status: 'cancelled' }
          : prev.mainCohort,
      allCityCold:
        prev.allCityCold &&
        (prev.allCityCold.status === 'processing' || prev.allCityCold.status === 'pending')
          ? { ...prev.allCityCold, status: 'cancelled' }
          : prev.allCityCold,
    }));
    setFileProcessMap((prev) => {
      const next: Record<string, TsFileProcessStatus> = {};
      for (const [k, v] of Object.entries(prev)) {
        next[k] =
          v.status === 'processing' || v.status === 'pending'
            ? { ...v, status: 'cancelled' }
            : v;
      }
      return next;
    });
    onShowToast?.('Processing cancelled. Output was not committed.');
  };

  // Processing / Parsing / Cross-Checking / Pipeline starts ONLY here when user clicks Process
  const handleProcess = async () => {
    setError(null);
    setProcessCancelled(false);
    const hasSharedSource = Boolean(sharedReferenceLoaded && onRequestSharedCustomerStatusLookup);
    if (rawFiles.length === 0 && !hasSharedSource) {
      setError('Please select Call Details & Required Data Folder or files first.');
      return;
    }
    if (discoverySummary.rangeError && inRangeFiles.length > 0) {
      setError(discoverySummary.rangeError);
      return;
    }
    if (inRangeFiles.length === 0) {
      setError('No matching Call Details files found in the selected date range.');
      return;
    }

    if (processAbortControllerRef.current) {
      processAbortControllerRef.current.abort();
    }
    const abortController = new AbortController();
    processAbortControllerRef.current = abortController;

    const currentRunId = ++processRunIdRef.current;
    const isRunStale = () =>
      !isMountedRef.current ||
      abortController.signal.aborted ||
      processRunIdRef.current !== currentRunId;

    setIsProcessing(true);
    const initialMap: Record<string, TsFileProcessStatus> = {};
    for (const f of inRangeFiles) {
      initialMap[f.id] = { percent: 0, status: 'pending' };
    }
    setFileProcessMap(initialMap);

    let mcState: TsFileProcessStatus = { percent: 0, status: 'pending' };
    let acState: TsFileProcessStatus = { percent: 0, status: 'pending' };
    setExtraFileStatus({ mainCohort: mcState, allCityCold: acState });

    const totalSteps =
      (selectedMainCohort ? 1 : 0) + (selectedAllCityCold ? 1 : 0) + Math.max(1, inRangeFiles.length);
    setProcessProgress({
      phase: 'Preparing files…',
      fileIndex: 0,
      totalFiles: totalSteps,
      fileName: '',
      percent: 1,
      rowsLoaded: 0,
    });

    try {
      // 1. Resolve local Main Cohort.xlsx & All City Cold.csv (if staged)
      let targetAllCity = selectedAllCityCold;
      let targetMainCohort = selectedMainCohort;
      if (!targetAllCity || !targetMainCohort) {
        const fallbackDisc = discoverCustomerSourceFiles(rawFiles);
        if (!targetAllCity && fallbackDisc.allCityCold) {
          targetAllCity = fallbackDisc.allCityCold;
          setSelectedAllCityCold(fallbackDisc.allCityCold);
        }
        if (!targetMainCohort && fallbackDisc.mainCohort) {
          targetMainCohort = fallbackDisc.mainCohort;
          setSelectedMainCohort(fallbackDisc.mainCohort);
        }
      }

      const useSharedFallback = (!targetAllCity || !targetMainCohort) && hasSharedSource;

      if (!targetAllCity && !targetMainCohort && !useSharedFallback) {
        mcState = { percent: 0, status: targetMainCohort ? 'pending' : 'error' };
        acState = { percent: 0, status: targetAllCity ? 'pending' : 'error' };
        setExtraFileStatus({ mainCohort: mcState, allCityCold: acState });
        const missing: string[] = [];
        if (!targetMainCohort) missing.push('Main Cohort.xlsx');
        if (!targetAllCity) missing.push('All City Cold.csv');
        setError(
          `Missing required mapping file(s) in selected folder/files: ${missing.join(', ')}.`
        );
        return;
      }

      // Continuous overall byte-weighted progress model across Main Cohort + All City Cold + Call Details + Merge
      const wMain = targetMainCohort ? Math.max(100_000, targetMainCohort.fileSize) : 0;
      const wAllCity = targetAllCity ? Math.max(100_000, targetAllCity.fileSize) : 0;
      const callWeightMap = new Map<string, number>();
      let wCallsTotal = 0;
      for (const f of inRangeFiles) {
        const w = Math.max(100_000, f.size);
        callWeightMap.set(f.id, w);
        wCallsTotal += w;
      }
      const wMerge =
        inRangeFiles.length > 0
          ? Math.max(100_000, Math.round((wMain + wAllCity + wCallsTotal) * 0.06))
          : Math.max(50_000, Math.round((wMain + wAllCity + 100_000) * 0.04));
      const totalWeight = Math.max(1, wMain + wAllCity + wCallsTotal + wMerge);

      let mainCohortEntry: CustomerSourceFileEntry | null = null;
      let allCityEntry: CustomerSourceFileEntry | null = null;
      const stepIdx = (targetMainCohort ? 1 : 0) + (targetAllCity ? 1 : 0);

      // Step 1 & 2: Parse local Main Cohort.xlsx & All City Cold.csv CONCURRENTLY (with file-keyed cache)
      if (targetMainCohort || targetAllCity) {
        if (isRunStale()) return;
        const getSourceCacheKey = (f: File, role: 'mainCohort' | 'allCityCold') => {
          const rel = (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name;
          return `${role}::${rel}::${f.name}::${f.size}::${f.lastModified}`;
        };
        const isCacheEntryValid = (entry: CustomerSourceFileEntry | undefined, f: File) =>
          Boolean(
            entry &&
              entry.fileName === f.name &&
              entry.fileSize === f.size &&
              entry.sourceColumnName &&
              (f.size === 0 || entry.rawRowCount > 0)
          );
        const rawCachedMain = targetMainCohort
          ? parsedSourceCacheRef.current.get(getSourceCacheKey(targetMainCohort.file, 'mainCohort'))
          : undefined;
        const cachedMain =
          targetMainCohort && isCacheEntryValid(rawCachedMain, targetMainCohort.file)
            ? rawCachedMain!
            : null;
        const rawCachedAllCity = targetAllCity
          ? parsedSourceCacheRef.current.get(getSourceCacheKey(targetAllCity.file, 'allCityCold'))
          : undefined;
        const cachedAllCity =
          targetAllCity && isCacheEntryValid(rawCachedAllCity, targetAllCity.file)
            ? rawCachedAllCity!
            : null;

        let mcFrac = cachedMain ? 1 : 0;
        let acFrac = cachedAllCity ? 1 : 0;
        let mcRows = cachedMain ? cachedMain.validRowCount : 0;
        let acRows = cachedAllCity ? cachedAllCity.validRowCount : 0;
        let lastExtraUiFlush = 0;

        if (targetMainCohort) {
          mcState = cachedMain
            ? { percent: 100, status: 'done', rows: cachedMain.validRowCount }
            : { percent: 2, status: 'processing' };
        }
        if (targetAllCity) {
          acState = cachedAllCity
            ? { percent: 100, status: 'done', rows: cachedAllCity.validRowCount }
            : { percent: 2, status: 'processing' };
        }
        setExtraFileStatus({ mainCohort: mcState, allCityCold: acState });
        if (cachedMain || cachedAllCity) {
          setExtraFileRowCounts((prev) => ({
            ...prev,
            ...(cachedMain ? { mainCohort: cachedMain.validRowCount } : {}),
            ...(cachedAllCity ? { allCityCold: cachedAllCity.validRowCount } : {}),
          }));
        }

        const flushMappingUi = (phaseLabel: string, fileNameLabel: string, force = false) => {
          if (isRunStale()) return;
          const now = performance.now();
          if (!force && now - lastExtraUiFlush < 80) return;
          lastExtraUiFlush = now;

          setExtraFileStatus({ mainCohort: { ...mcState }, allCityCold: { ...acState } });
          if (mcRows > 0 || acRows > 0) {
            setExtraFileRowCounts((prev) => ({
              ...prev,
              ...(mcRows > 0 ? { mainCohort: mcRows } : {}),
              ...(acRows > 0 ? { allCityCold: acRows } : {}),
            }));
          }
          const doneWeight = mcFrac * wMain + acFrac * wAllCity;
          const overallPct = roundProgressPct((doneWeight / totalWeight) * 100, 98, 1);
          setProcessProgress({
            phase: phaseLabel,
            fileIndex: Math.max(1, stepIdx),
            totalFiles: totalSteps,
            fileName: fileNameLabel,
            percent: overallPct,
            rowsLoaded: mcRows + acRows,
          });
        };

        const putSourceCache = (
          f: File,
          role: 'mainCohort' | 'allCityCold',
          entry: CustomerSourceFileEntry
        ) => {
          if (!isCacheEntryValid(entry, f)) return;
          const cache = parsedSourceCacheRef.current;
          const key = getSourceCacheKey(f, role);
          if (cache.size >= 6 && !cache.has(key)) {
            const oldestKey = cache.keys().next().value;
            if (oldestKey !== undefined) cache.delete(oldestKey);
          }
          cache.set(key, entry);
        };

        const mainPromise: Promise<CustomerSourceFileEntry | null> = targetMainCohort
          ? cachedMain
            ? Promise.resolve(cachedMain)
            : parseCustomerSourceFile(
                targetMainCohort.file,
                'mainCohort',
                ({ percent, rowsLoaded }) => {
                  if (isRunStale()) return;
                  const p = Math.max(2, Math.min(99, percent));
                  mcFrac = p / 100;
                  if (rowsLoaded > 0) mcRows = rowsLoaded;
                  mcState = {
                    percent: p,
                    status: 'processing',
                    rows: rowsLoaded > 0 ? rowsLoaded : undefined,
                  };
                  flushMappingUi(
                    targetAllCity ? 'Reading Main Cohort & All City Cold…' : `Reading ${targetMainCohort!.fileName}…`,
                    targetMainCohort!.fileName,
                    false
                  );
                },
                abortController.signal
              ).then(
                (entry) => {
                  if (isRunStale()) return entry;
                  putSourceCache(targetMainCohort!.file, 'mainCohort', entry);
                  mcFrac = 1;
                  mcRows = entry.validRowCount;
                  mcState = { percent: 100, status: 'done', rows: entry.validRowCount };
                  flushMappingUi('Mapping file loaded…', targetMainCohort!.fileName, true);
                  return entry;
                },
                (err) => {
                  if (!isRunStale() && !(err instanceof DOMException && err.name === 'AbortError')) {
                    mcState = { ...mcState, status: 'error' };
                    setExtraFileStatus({ mainCohort: mcState, allCityCold: acState });
                  }
                  throw err;
                }
              )
          : Promise.resolve(null);

        const allCityPromise: Promise<CustomerSourceFileEntry | null> = targetAllCity
          ? cachedAllCity
            ? Promise.resolve(cachedAllCity)
            : parseCustomerSourceFile(
                targetAllCity.file,
                'allCityCold',
                ({ percent, rowsLoaded }) => {
                  if (isRunStale()) return;
                  const p = Math.max(2, Math.min(99, percent));
                  acFrac = p / 100;
                  if (rowsLoaded > 0) acRows = rowsLoaded;
                  acState = {
                    percent: p,
                    status: 'processing',
                    rows: rowsLoaded > 0 ? rowsLoaded : undefined,
                  };
                  flushMappingUi(
                    targetMainCohort ? 'Reading Main Cohort & All City Cold…' : `Reading ${targetAllCity!.fileName}…`,
                    targetAllCity!.fileName,
                    false
                  );
                },
                abortController.signal
              ).then(
                (entry) => {
                  if (isRunStale()) return entry;
                  putSourceCache(targetAllCity!.file, 'allCityCold', entry);
                  acFrac = 1;
                  acRows = entry.validRowCount;
                  acState = { percent: 100, status: 'done', rows: entry.validRowCount };
                  flushMappingUi('Mapping file loaded…', targetAllCity!.fileName, true);
                  return entry;
                },
                (err) => {
                  if (!isRunStale() && !(err instanceof DOMException && err.name === 'AbortError')) {
                    acState = { ...acState, status: 'error' };
                    setExtraFileStatus({ mainCohort: mcState, allCityCold: acState });
                  }
                  throw err;
                }
              )
          : Promise.resolve(null);

        try {
          [mainCohortEntry, allCityEntry] = await Promise.all([mainPromise, allCityPromise]);
          if (isRunStale()) return;
          if (cachedMain || cachedAllCity) {
            flushMappingUi('Mapping data ready…', '', true);
          }
        } catch (err) {
          if (isRunStale() || (err instanceof DOMException && err.name === 'AbortError')) {
            return;
          }
          throw err;
        }
      }

      if (isRunStale()) return;

      // Step 2b: Load shared Customer Mapping Data lookup if local pair is incomplete
      let sharedPayload: SharedCustomerStatusLookupPayload | null = null;
      if (useSharedFallback && onRequestSharedCustomerStatusLookup) {
        setProcessProgress({
          phase: 'Loading shared Customer Mapping Data…',
          fileIndex: Math.max(1, stepIdx),
          totalFiles: totalSteps,
          fileName: sharedReferenceSummary || 'Customer Mapping Data',
          percent: roundProgressPct(((wMain + wAllCity) / totalWeight) * 100, 99, 1),
          rowsLoaded: (mainCohortEntry?.validRowCount ?? 0) + (allCityEntry?.validRowCount ?? 0),
        });
        sharedPayload = await onRequestSharedCustomerStatusLookup();
        if (isRunStale()) return;
      }

      if (!allCityEntry && !mainCohortEntry && (!sharedPayload || sharedPayload.entries.length === 0)) {
        const missing: string[] = [];
        if (!targetMainCohort) missing.push('Main Cohort.xlsx');
        if (!targetAllCity) missing.push('All City Cold.csv');
        setError(
          `Missing required mapping file(s): ${missing.join(', ')}. Load them here or in Combined & Organized File.`
        );
        return;
      }

      const baseExtraRows =
        (mainCohortEntry?.validRowCount ?? 0) +
        (allCityEntry?.validRowCount ?? 0) +
        (sharedPayload?.entries.length ?? 0);
      setProcessProgress({
        phase: 'Preparing Customer Mapping lookup…',
        fileIndex: stepIdx,
        totalFiles: totalSteps,
        fileName: '',
        percent: roundProgressPct(((wMain + wAllCity) / totalWeight) * 100, 99, 1),
        rowsLoaded: baseExtraRows,
      });
      await new Promise((r) => setTimeout(r, 0));
      if (isRunStale()) return;

      let csLookup: Map<number, string>;
      let allCityColdLookup: Map<number, string>;

      if (allCityEntry && mainCohortEntry) {
        const lookups = buildCustomerSourceLookupsFast(allCityEntry.rows, mainCohortEntry.rows);
        csLookup = lookups.csLookup;
        allCityColdLookup = lookups.allCityColdLookup;
      } else {
        const sharedAllCityRows = allCityEntry ? allCityEntry.rows : [];
        const sharedFallbackRows: CustomerSourceRow[] = [];
        if (sharedPayload) {
          for (let i = 0; i < sharedPayload.entries.length; i++) {
            const [m, s] = sharedPayload.entries[i];
            sharedFallbackRows.push({ msisdn: m, sourceValue: s });
          }
        }
        if (mainCohortEntry) {
          for (let i = 0; i < mainCohortEntry.rows.length; i++) {
            sharedFallbackRows.push(mainCohortEntry.rows[i]);
          }
        }
        const lookups = buildCustomerSourceLookupsFast(sharedAllCityRows, sharedFallbackRows);
        csLookup = lookups.csLookup;
        if (sharedAllCityRows.length > 0) {
          allCityColdLookup = lookups.allCityColdLookup;
        } else if (sharedPayload?.allCityColdEntries && sharedPayload.allCityColdEntries.length > 0) {
          allCityColdLookup = new Map<number, string>(sharedPayload.allCityColdEntries);
        } else {
          allCityColdLookup = new Map<number, string>();
        }
      }

      // Step 3..N: Process all matched Call Details workbooks concurrently with throttled UI updates
      const liveCallStates: Record<string, TsFileProcessStatus> = { ...initialMap };
      let maxOverallPct = roundProgressPct(((wMain + wAllCity) / totalWeight) * 100, 99, 1);
      const computeCallOverallPct = (progPercent: number): number => {
        let callsDoneWeight = 0;
        for (const f of inRangeFiles) {
          const pct = liveCallStates[f.id]?.percent ?? 0;
          callsDoneWeight += (pct / 100) * (callWeightMap.get(f.id) ?? 100_000);
        }
        const mergeFrac = progPercent > 90 ? Math.min(1, (progPercent - 90) / 10) : 0;
        const raw = roundProgressPct(
          ((wMain + wAllCity + callsDoneWeight + mergeFrac * wMerge) / totalWeight) * 100,
          100,
          0
        );
        maxOverallPct = Math.max(maxOverallPct, raw);
        return maxOverallPct;
      };

      let lastCallProgFlush = 0;
      const lastFileUiFlush = new Map<string, number>();

      const { sheets, fileRowCounts: exactCounts, diagnostics } = await processAndCombineTsWorkbooks(
        inRangeFiles,
        globalFormats,
        (prog) => {
          if (isRunStale()) return;
          const now = performance.now();
          if (prog.percent < 95 && now - lastCallProgFlush < 80) return;
          lastCallProgFlush = now;
          setProcessProgress({
            phase: prog.phase,
            fileIndex: Math.min(totalSteps, stepIdx + prog.fileIndex),
            totalFiles: totalSteps,
            fileName: prog.fileName,
            percent: computeCallOverallPct(prog.percent),
            rowsLoaded: baseExtraRows + prog.rowsLoaded,
          });
        },
        (fileId, st) => {
          if (isRunStale()) return;
          liveCallStates[fileId] = st;
          const now = performance.now();
          const lastFlush = lastFileUiFlush.get(fileId) ?? 0;
          if (st.status === 'processing' && now - lastFlush < 80) {
            return;
          }
          lastFileUiFlush.set(fileId, now);
          setFileProcessMap((prev) => ({ ...prev, [fileId]: st }));
        },
        csLookup,
        allCityColdLookup,
        abortController.signal
      );

      if (isRunStale()) return;

      if (sheets.length === 0) {
        setError('Matched files did not contain any readable sheets with data.');
        return;
      }

      const filteredSheets = sheets.filter(
        (s) => s.normalizedKey !== 'customerstatus' && s.normalizedKey !== 'customersource'
      );
      if (filteredSheets.length === 0) {
        setError('Matched files did not contain any readable sheets with data.');
        return;
      }

      const { formats: syncedGlobals, changed: globalsChanged } = ensureGlobalFormatsForSheets(
        filteredSheets,
        globalFormats
      );
      if (globalsChanged) {
        setGlobalFormats(syncedGlobals);
        saveGlobalColumnFormats(syncedGlobals);
      }
      setApplyGlobally(true);
      setFileRowCounts((prev) => ({ ...prev, ...exactCounts }));
      setCombinedSheets(filteredSheets);
      setCombineDiagnostics(diagnostics);
      setSelectedSheetKey(pickDefaultCombinedSheet(filteredSheets));
      setColumnFilters({});
      setOpenFilterColIdx(null);
      setColumnSearch('');
      setPage(1);
      setSubTab('combine');
      const targetName =
        pickTargetStatusSheetName(filteredSheets.map((s) => s.name)) ?? filteredSheets[0].name;
      const targetSheet = filteredSheets.find((s) => s.name === targetName) ?? filteredSheets[0];
      onShowToast?.(
        `Processed ${inRangeFiles.length} file(s) across ${filteredSheets.length} tabs · ${targetSheet.name}: ${targetSheet.rows.length.toLocaleString()} rows.`
      );
    } catch (err) {
      if (
        !isMountedRef.current ||
        abortController.signal.aborted ||
        processRunIdRef.current !== currentRunId ||
        (err instanceof DOMException && err.name === 'AbortError')
      ) {
        return;
      }
      setError(err instanceof Error ? err.message : 'Failed to process selected files.');
      setExtraFileStatus((prev) => ({
        mainCohort:
          prev.mainCohort?.status === 'processing'
            ? { ...prev.mainCohort, status: 'error' }
            : prev.mainCohort,
        allCityCold:
          prev.allCityCold?.status === 'processing'
            ? { ...prev.allCityCold, status: 'error' }
            : prev.allCityCold,
      }));
      setFileProcessMap((prev) => {
        const next: Record<string, TsFileProcessStatus> = {};
        for (const [k, v] of Object.entries(prev)) {
          next[k] = v.status === 'done' ? v : { ...v, status: 'error' };
        }
        return next;
      });
    } finally {
      if (processAbortControllerRef.current === abortController) {
        processAbortControllerRef.current = null;
      }
      if (isMountedRef.current && processRunIdRef.current === currentRunId) {
        setIsProcessing(false);
      }
    }
  };

  const handleSetColumnFormat = (colIdx: number, next: TsColumnFormat | null) => {
    if (!activeSheet) return;
    const col = activeSheet.columns[colIdx];
    if (!col) return;

    if (applyGlobally) {
      setGlobalFormats((prev) => {
        const updated = { ...prev };
        if (next === null) {
          if (Object.prototype.hasOwnProperty.call(DEFAULT_GLOBAL_COLUMN_FORMATS, col.normalizedKey)) {
            updated[col.normalizedKey] = DEFAULT_GLOBAL_COLUMN_FORMATS[col.normalizedKey];
          } else {
            delete updated[col.normalizedKey];
          }
        } else {
          updated[col.normalizedKey] = next;
        }
        saveGlobalColumnFormats(updated);
        return updated;
      });
      // Clear local sheet-only override for this normalized column key so global value governs consistently
      setCombinedSheets((prev) =>
        prev.map((s) => ({
          ...s,
          columns: s.columns.map((c) =>
            c.normalizedKey === col.normalizedKey ? { ...c, overrideFormat: null } : c
          ),
        }))
      );
    } else {
      setCombinedSheets((prev) =>
        prev.map((s) => {
          if (s.normalizedKey !== activeSheet.normalizedKey) return s;
          return {
            ...s,
            columns: s.columns.map((c, i) =>
              i === colIdx ? { ...c, overrideFormat: next } : c
            ),
          };
        })
      );
    }
  };

  const handleToggleColumnGlobal = (colIdx: number) => {
    if (!activeSheet) return;
    const col = activeSheet.columns[colIdx];
    if (!col) return;
    const isCurrentlyGlobal = Object.prototype.hasOwnProperty.call(globalFormats, col.normalizedKey);
    const currentFmt = getEffectiveColumnFormat(col, globalFormats);

    if (isCurrentlyGlobal) {
      // Remove from global and keep current format as local sheet override if different from inferred
      setGlobalFormats((prev) => {
        const updated = { ...prev };
        delete updated[col.normalizedKey];
        saveGlobalColumnFormats(updated);
        return updated;
      });
      setCombinedSheets((prev) =>
        prev.map((s) =>
          s.normalizedKey !== activeSheet.normalizedKey
            ? s
            : {
                ...s,
                columns: s.columns.map((c, i) =>
                  i === colIdx ? { ...c, overrideFormat: currentFmt } : c
                ),
              }
        )
      );
    } else {
      // Promote to global override across all sheets + localStorage
      setGlobalFormats((prev) => {
        const updated = { ...prev, [col.normalizedKey]: currentFmt };
        saveGlobalColumnFormats(updated);
        return updated;
      });
      setCombinedSheets((prev) =>
        prev.map((s) => ({
          ...s,
          columns: s.columns.map((c) =>
            c.normalizedKey === col.normalizedKey ? { ...c, overrideFormat: null } : c
          ),
        }))
      );
    }
  };

  const handleSetAllColumnsStr = () => {
    if (!activeSheet) return;
    if (applyGlobally) {
      setGlobalFormats((prev) => {
        const updated = { ...prev };
        for (const c of activeSheet.columns) {
          updated[c.normalizedKey] = 'str';
        }
        saveGlobalColumnFormats(updated);
        return updated;
      });
      setCombinedSheets((prev) =>
        prev.map((s) => ({
          ...s,
          columns: s.columns.map((c) => {
            const existsInActive = activeSheet.columns.some(
              (ac) => ac.normalizedKey === c.normalizedKey
            );
            return existsInActive ? { ...c, overrideFormat: null } : c;
          }),
        }))
      );
    } else {
      setCombinedSheets((prev) =>
        prev.map((s) =>
          s.normalizedKey !== activeSheet.normalizedKey
            ? s
            : {
                ...s,
                columns: s.columns.map((c) => ({ ...c, overrideFormat: 'str' })),
              }
        )
      );
    }
  };

  const handleResetToDefaultGlobals = () => {
    const baseFresh = resetGlobalColumnFormats();
    const { formats: syncedFresh, changed } = ensureGlobalFormatsForSheets(
      combinedSheets,
      baseFresh
    );
    if (changed) saveGlobalColumnFormats(syncedFresh);
    setGlobalFormats(syncedFresh);
    setApplyGlobally(true);
    setCombinedSheets((prev) =>
      prev.map((s) => ({
        ...s,
        columns: s.columns.map((c) => ({ ...c, overrideFormat: null })),
      }))
    );
    onShowToast?.('Restored default global column format overrides.');
  };

  const buildDateRangeSuffix = () => {
    if (startDate && endDate) return `${startDate}_to_${endDate}`;
    return startDate || endDate || 'combined';
  };

  const openExportModal = (type: 'csv_active' | 'xlsx_active' | 'xlsx_all') => {
    if (isExporting) return;
    const isAll = type === 'xlsx_all';
    if (isAll && combinedSheets.length === 0) return;
    if (!isAll && !activeSheet) return;

    const defaultNames = computeTsExportDefaultNames(
      activeSheet?.name ?? 'Combined',
      startDate,
      endDate,
      combineDiagnostics?.matchedFileDates
    );

    const rowCount = isAll
      ? combinedSheets.reduce((sum, s) => sum + s.rows.length, 0)
      : activeSheet?.rows.length ?? 0;

    const filteredCount = !isAll && hasAnyRowFilter ? totalFilteredRows : null;

    let defaultBaseName = defaultNames.allSheetsExcel;
    if (type === 'csv_active') {
      defaultBaseName = defaultNames.activeTabCsv;
    } else if (type === 'xlsx_active') {
      defaultBaseName = defaultNames.activeTabExcel;
    }

    setExportModalConfig({
      type,
      defaultBaseName,
      extension: type === 'csv_active' ? 'csv' : 'xlsx',
      tabName: isAll ? undefined : activeSheet?.name,
      rowCount,
      sheetCount: isAll ? combinedSheets.length : 1,
      filteredCount,
      dateRangeLabel: defaultNames.dateRangeLabel || undefined,
    });
  };

  const handleModalConfirm = (chosenBaseName: string) => {
    if (!exportModalConfig) return;
    const { type } = exportModalConfig;
    setExportModalConfig(null);
    if (type === 'csv_active') {
      void handleExportActiveCsv(chosenBaseName, false);
    } else if (type === 'xlsx_active') {
      void handleExportActiveXlsx(chosenBaseName, false);
    } else if (type === 'xlsx_all') {
      void handleExportAllSheetsXlsx(chosenBaseName);
    }
  };

  const handleExportActiveCsv = async (customBaseName?: string, exportAll = false) => {
    if (!activeSheet || isExporting) return;
    setIsExporting(true);
    const subset = exportAll ? null : filteredRowIndices;
    onExportProgress?.({ phase: 'Exporting', percent: 1 });
    try {
      const suffix = subset ? `${buildDateRangeSuffix()}_filtered` : buildDateRangeSuffix();
      const baseName = customBaseName?.trim() || `${activeSheet.name}_${suffix}`;
      await exportCombinedSheetCsv(activeSheet, baseName, globalFormats, subset, (percent) => {
        onExportProgress?.({ phase: 'Exporting', percent });
      });
      onExportProgress?.({ phase: 'Process Done', percent: 100, done: true });
    } catch (err) {
      onExportProgress?.(null);
      setError(err instanceof Error ? err.message : 'Failed to export CSV.');
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportActiveXlsx = async (customBaseName?: string, exportAll = false) => {
    if (!activeSheet || isExporting) return;
    setIsExporting(true);
    const subset = exportAll ? null : filteredRowIndices;
    onExportProgress?.({ phase: 'Exporting', percent: 1 });
    try {
      const suffix = subset ? `${buildDateRangeSuffix()}_filtered` : buildDateRangeSuffix();
      const baseName = customBaseName?.trim() || `${activeSheet.name}_${suffix}`;
      const rowMap = subset ? { [activeSheet.normalizedKey]: subset } : undefined;
      await exportCombinedSheetsXlsx([activeSheet], baseName, globalFormats, rowMap, (percent) => {
        onExportProgress?.({ phase: 'Exporting', percent });
      });
      onExportProgress?.({ phase: 'Process Done', percent: 100, done: true });
    } catch (err) {
      onExportProgress?.(null);
      setError(err instanceof Error ? err.message : 'Failed to export Excel.');
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportAllSheetsXlsx = async (customBaseName?: string) => {
    if (combinedSheets.length === 0 || isExporting) return;
    setIsExporting(true);
    onExportProgress?.({ phase: 'Exporting', percent: 1 });
    try {
      const defaultNames = computeTsExportDefaultNames(
        activeSheet?.name ?? 'Combined',
        startDate,
        endDate,
        combineDiagnostics?.matchedFileDates
      );
      const baseName = customBaseName?.trim() || defaultNames.allSheetsExcel;
      await exportCombinedSheetsXlsx(combinedSheets, baseName, globalFormats, undefined, (percent) => {
        onExportProgress?.({ phase: 'Exporting', percent });
      });
      onExportProgress?.({ phase: 'Process Done', percent: 100, done: true });
    } catch (err) {
      onExportProgress?.(null);
      setError(err instanceof Error ? err.message : 'Failed to export combined workbook.');
    } finally {
      setIsExporting(false);
    }
  };

  const hasSelection =
    rawFiles.length > 0 ||
    selectedMainCohort !== null ||
    selectedAllCityCold !== null ||
    combinedSheets.length > 0 ||
    isProcessing ||
    subTab !== 'files';

  return (
    <div className="flex-1 flex flex-col min-h-0 bg-[#f6f8fa] overflow-hidden">
      {/* Hidden Folder & File Inputs */}
      <input
        ref={folderInputRef}
        type="file"
        multiple
        {...({ webkitdirectory: '', directory: '' } as React.InputHTMLAttributes<HTMLInputElement>)}
        className="hidden"
        onChange={(e) => {
          if (e.target.files?.length) handleFilesAdded(e.target.files, true);
          e.target.value = '';
        }}
      />
      <input
        ref={filesInputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          if (e.target.files?.length) handleFilesAdded(e.target.files, false);
          e.target.value = '';
        }}
      />

      {/* Sub-navigation bar */}
      {hasSelection && (
      <div className="shrink-0 flex flex-wrap items-center justify-between gap-2 px-5 py-2 border-b border-[#e2e8f0] bg-white">
        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => setSubTab('files')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors cursor-pointer ${
              subTab === 'files'
                ? 'bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0]'
                : 'text-[#475569] hover:bg-[#f1f5f9] border border-transparent'
            }`}
          >
            <FolderOpen className="h-3.5 w-3.5" />
            <span>Folder &amp; Date Range</span>
            {inRangeFiles.length > 0 && (
              <span className="ml-0.5 px-1.5 py-0.5 rounded-full bg-[#15803d] text-white text-[10px] font-mono tabular-nums">
                {inRangeFiles.length}
              </span>
            )}
          </button>

          <button
            type="button"
            disabled={combinedSheets.length === 0}
            onClick={() => setSubTab('combine')}
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed ${
              subTab === 'combine'
                ? 'bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0]'
                : 'text-[#475569] hover:bg-[#f1f5f9] border border-transparent'
            }`}
          >
            <Layers className="h-3.5 w-3.5" />
            <span>Combined</span>
            {combinedSheets.length > 0 && (
              <span className="ml-0.5 px-1.5 py-0.5 rounded-full bg-[#0f172a] text-white text-[10px] font-mono tabular-nums">
                {combinedSheets.length} tabs
              </span>
            )}
          </button>
        </div>

        <div className="flex items-center gap-2">
          {combinedSheets.length > 0 && (
            <button
              type="button"
              disabled={isExporting}
              onClick={() => openExportModal('xlsx_all')}
              title="Export all combined sheets as a single Excel workbook (.xlsx)"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#4338ca] hover:bg-[#3730a3] text-white text-xs font-semibold shadow-sm ring-1 ring-[#6366f1]/40 transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap"
            >
              <Layers className="h-3.5 w-3.5" />
              <span>Combined All Sheet Excel</span>
            </button>
          )}
        </div>
      </div>
      )}

      {/* Inline Error / Cancelled Banner */}
      {error && (
        <div
          role="alert"
          className="shrink-0 mx-5 mt-3 flex items-center justify-between gap-2 rounded-lg border border-[#fecaca] bg-[#fef2f2] px-3.5 py-2 text-xs text-[#991b1b]"
        >
          <div className="flex items-center gap-2 min-w-0">
            <AlertCircle className="h-4 w-4 shrink-0 text-[#dc2626]" />
            <span className="truncate">{error}</span>
          </div>
          <button
            type="button"
            onClick={() => setError(null)}
            className="p-0.5 rounded hover:bg-[#fee2e2] cursor-pointer"
            aria-label="Dismiss error"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}
      {!error && processCancelled && !isProcessing && (
        <div
          role="status"
          className="shrink-0 mx-5 mt-3 flex items-center justify-between gap-2 rounded-lg border border-[#fde68a] bg-[#fffbeb] px-3.5 py-2 text-xs text-[#92400e]"
        >
          <div className="flex items-center gap-2 min-w-0">
            <AlertTriangle className="h-4 w-4 shrink-0 text-[#d97706]" />
            <span className="truncate">
              Processing cancelled. Partial output was discarded and Process is ready.
            </span>
          </div>
          <button
            type="button"
            onClick={() => setProcessCancelled(false)}
            className="p-0.5 rounded hover:bg-[#fef3c7] cursor-pointer"
            aria-label="Dismiss cancelled notice"
          >
            <X className="h-3.5 w-3.5" />
          </button>
        </div>
      )}

      {/* SUB-TAB 1: FOLDER & DATE RANGE */}
      {subTab === 'files' && (
        <div
          onDragOver={(e) => {
            e.preventDefault();
            if (!isDragging) setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={handleDrop}
          className={`flex-1 overflow-y-auto p-5 space-y-3 transition-colors ${
            isDragging ? 'bg-[#ecfdf5]/30' : ''
          }`}
        >
          {/* Unified Single-Row Controls Bar: Files -> Call Details & Required Data Folder -> Missing Dates -> Start Date -> End Date -> Process / Cancel */}
          <section className="w-full rounded-xl border border-[#e2e8f0] bg-white px-3.5 py-2.5">
            <div className="flex flex-nowrap items-center justify-between gap-3 min-w-0 overflow-x-auto">
              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  disabled={isProcessing}
                  onClick={() => filesInputRef.current?.click()}
                  title="Select individual files"
                  className="h-8 px-2.5 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-xs font-medium text-[#475569] inline-flex items-center gap-1 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5" />
                  <span>Files</span>
                </button>

                <button
                  type="button"
                  disabled={isProcessing}
                  onClick={() => folderInputRef.current?.click()}
                  className="h-8 px-3 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] hover:bg-[#f1f5f9] text-xs font-semibold text-[#0f172a] inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
                >
                  <FolderOpen className="h-3.5 w-3.5 text-[#15803d]" />
                  <span>Call Details &amp; Required Data Folder</span>
                </button>

                {showMissingDatesAlert && (
                  <button
                    type="button"
                    disabled={isProcessing}
                    onClick={() => setShowMissingDatesModal(true)}
                    title={`${missingDates.length} daily call detail file(s) missing in ${startDate} to ${endDate}. Click to inspect.`}
                    className="h-8 px-2.5 rounded-lg border text-xs font-semibold inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50 btn-alert-blink"
                  >
                    <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                    <span>Missing Dates ({missingDates.length})</span>
                  </button>
                )}
              </div>

              <div className="flex items-center gap-2.5 shrink-0 ml-auto">
                <div className="flex items-center gap-1.5 shrink-0">
                  <label
                    htmlFor="ts-start-date"
                    className="text-[11px] font-semibold text-[#475569] uppercase tracking-wider whitespace-nowrap"
                  >
                    Start Date
                  </label>
                  <input
                    id="ts-start-date"
                    type="date"
                    disabled={isProcessing}
                    value={startDate}
                    onChange={(e) => setStartDate(e.target.value)}
                    className="h-8 px-2 rounded-lg border border-[#cbd5e1] bg-white text-xs text-[#0f172a] font-mono tabular-nums focus:outline-none focus:ring-2 focus:ring-[#15803d]/30 focus:border-[#15803d] disabled:opacity-50"
                  />
                </div>

                <div className="flex items-center gap-1.5 shrink-0">
                  <label
                    htmlFor="ts-end-date"
                    className="text-[11px] font-semibold text-[#475569] uppercase tracking-wider whitespace-nowrap"
                  >
                    End Date
                  </label>
                  <input
                    id="ts-end-date"
                    type="date"
                    disabled={isProcessing}
                    value={endDate}
                    onChange={(e) => setEndDate(e.target.value)}
                    className="h-8 px-2 rounded-lg border border-[#cbd5e1] bg-white text-xs text-[#0f172a] font-mono tabular-nums focus:outline-none focus:ring-2 focus:ring-[#15803d]/30 focus:border-[#15803d] disabled:opacity-50"
                  />
                </div>

                {isProcessing ? (
                  <button
                    type="button"
                    onClick={handleCancelProcess}
                    className="h-8 px-3.5 rounded-lg bg-[#dc2626] hover:bg-[#b91c1c] text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer transition-colors"
                  >
                    <X className="h-3.5 w-3.5" />
                    <span>Cancel</span>
                  </button>
                ) : (
                  <button
                    type="button"
                    disabled={!canProcess}
                    onClick={() => void handleProcess()}
                    className="h-8 px-3.5 rounded-lg bg-[#15803d] hover:bg-[#166534] text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed transition-colors"
                  >
                    <Play className="h-3.5 w-3.5" />
                    <span>Process{inRangeFiles.length > 0 ? ` (${inRangeFiles.length})` : ''}</span>
                  </button>
                )}
              </div>
            </div>

            {/* Progress Bar */}
            {sharedReferenceLoaded && !hasBothExtraFiles && !isProcessing && (
              <div className="mt-2 pt-2 border-t border-[#e2e8f0] text-[11px] text-[#475569] flex items-center gap-1.5">
                <CheckCircle2 className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                <span>
                  Shared Customer Mapping Data active
                  {sharedReferenceSummary ? ` (${sharedReferenceSummary})` : ''} — will be applied first to Final Customer Status &amp; Final classification.
                </span>
              </div>
            )}

            {isProcessing && processProgress && (
              <div className="mt-2.5 pt-2.5 border-t border-[#e2e8f0]">
                <div className="flex items-center justify-between text-xs mb-1">
                  <span className="font-medium text-[#0f172a] truncate">
                    {processProgress.phase}
                    {processProgress.totalFiles > 0 &&
                      ` (${processProgress.fileIndex}/${processProgress.totalFiles})`}
                  </span>
                  <span className="font-mono text-[11px] tabular-nums text-[#15803d] font-semibold">
                    {processProgress.rowsLoaded.toLocaleString()} rows · {formatProgressPct(processProgress.percent)}
                  </span>
                </div>
                <div className="w-full h-2 rounded-full bg-[#e2e8f0] overflow-hidden">
                  <div
                    className="h-full bg-[#15803d] transition-all duration-150"
                    style={{ width: `${Math.max(4, processProgress.percent)}%` }}
                  />
                </div>
              </div>
            )}
          </section>

          {/* 1. Dry-Run File Discovery Summary */}
          {rawFiles.length > 0 && (callDetailsCandidateFiles.length > 0 || !hasBothExtraFiles) && inRangeFiles.length === 0 ? (
            <div className="w-full rounded-xl border border-[#e2e8f0] bg-white px-4 py-3 text-xs space-y-1">
              <div className="flex flex-wrap items-center gap-2 text-[#0f172a]">
                <span className="font-semibold">Dry-Run Summary:</span>
                <span className="font-mono tabular-nums text-[#334155]">
                  0 matched, {discoverySummary.skippedCount} skipped of {discoverySummary.totalFiles} scanned
                </span>
              </div>
              <p className="text-xs font-medium text-[#64748b]">
                {discoverySummary.rangeError || 'No match / No matching file'}
              </p>
            </div>
          ) : rawFiles.length > 0 && (callDetailsCandidateFiles.length > 0 || !hasBothExtraFiles) ? (
            <div className="w-full rounded-xl border border-[#e2e8f0] bg-white overflow-hidden">
              <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 bg-[#f8fafc] border-b border-[#e2e8f0] text-xs">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-semibold text-[#0f172a]">Dry-Run Summary:</span>
                  <span className="px-2 py-0.5 rounded bg-[#ecfdf5] border border-[#bbf7d0] text-[#15803d] font-mono tabular-nums font-semibold">
                    {discoverySummary.matchedCount} matched
                  </span>
                  <span className="px-2 py-0.5 rounded bg-[#f1f5f9] border border-[#cbd5e1] text-[#475569] font-mono tabular-nums font-semibold">
                    {discoverySummary.skippedCount} skipped
                  </span>
                  <span className="text-[11px] text-[#64748b] font-mono">
                    of {discoverySummary.totalFiles} scanned
                  </span>
                </div>
                {discoverySummary.skippedCount > 0 && (
                  <button
                    type="button"
                    onClick={() => setShowSkippedDetails((v) => !v)}
                    className="text-[11px] font-semibold text-[#15803d] hover:underline cursor-pointer whitespace-nowrap"
                  >
                    {showSkippedDetails ? 'Hide skipped reasons' : 'View skipped reasons'}
                  </button>
                )}
              </div>

              {discoverySummary.skippedCount > 0 && (
                <div className="px-4 py-2 flex flex-wrap items-center gap-1.5 bg-white text-[11px]">
                  {Object.entries(discoverySummary.skippedByReason).map(([reason, count]) => (
                    <span
                      key={reason}
                      className="px-2 py-0.5 rounded border border-[#e2e8f0] bg-[#f8fafc] text-[#475569] font-mono tabular-nums"
                    >
                      {SKIP_REASON_LABELS[reason] ?? reason}: {count}
                    </span>
                  ))}
                </div>
              )}

              {showSkippedDetails && discoverySummary.sampleSkipped.length > 0 && (
                <div className="border-t border-[#e2e8f0] bg-[#fcfcfd] max-h-52 overflow-y-auto">
                  <table className="w-full text-[11px] text-left border-collapse">
                    <thead className="sticky top-0 bg-[#f1f5f9] text-[#475569] border-b border-[#e2e8f0]">
                      <tr>
                        <th className="px-4 py-1.5 font-semibold whitespace-nowrap">Skipped File</th>
                        <th className="px-4 py-1.5 font-semibold whitespace-nowrap">Category</th>
                        <th className="px-4 py-1.5 font-semibold whitespace-nowrap">Reason</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-[#f1f5f9]">
                      {discoverySummary.sampleSkipped.map((item, i) => (
                        <tr key={`${item.fileName}-${i}`}>
                          <td className="px-4 py-1 font-mono text-[#334155] whitespace-nowrap">
                            {item.fileName}
                          </td>
                          <td className="px-4 py-1 whitespace-nowrap text-[#64748b]">
                            {SKIP_REASON_LABELS[item.reason] ?? item.reason}
                          </td>
                          <td className="px-4 py-1 text-[#64748b]">{item.detail}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {discoverySummary.skippedCount > discoverySummary.sampleSkipped.length && (
                    <div className="px-4 py-1.5 text-[10.5px] text-[#64748b] border-t border-[#e2e8f0]">
                      Showing first {discoverySummary.sampleSkipped.length} of{' '}
                      {discoverySummary.skippedCount} skipped file(s).
                    </div>
                  )}
                </div>
              )}
            </div>
          ) : null}

          {/* 2. Extra Required Data Files (Strict Two Rows: Main Cohort + All City Cold) */}
          {(rawFiles.length > 0 || selectedMainCohort || selectedAllCityCold) && (
            <div className="w-full rounded-xl border border-[#e2e8f0] bg-white overflow-hidden">
              <div className="flex items-center justify-between gap-4 px-4 py-2 border-b border-[#e2e8f0] bg-[#f8fafc]">
                <span className="text-xs font-semibold text-[#0f172a]">
                  Extra Required Data Files
                </span>
                <span className="text-[11px] font-mono tabular-nums text-[#475569]">
                  {(selectedMainCohort ? 1 : 0) + (selectedAllCityCold ? 1 : 0)}/2 detected
                </span>
              </div>
              <div className="overflow-x-auto">
                <table className="w-full text-xs text-left border-collapse">
                  <thead className="bg-[#f8fafc] border-b border-[#e2e8f0] text-[11px] font-semibold text-[#475569]">
                    <tr>
                      <th className="px-4 py-2 whitespace-nowrap">File Name</th>
                      <th className="px-4 py-2 whitespace-nowrap">Type</th>
                      <th className="px-4 py-2 whitespace-nowrap text-right">Row Count</th>
                      <th className="px-4 py-2 whitespace-nowrap text-right">Size</th>
                      <th className="px-4 py-2 whitespace-nowrap min-w-[160px]">Processed</th>
                      <th className="px-4 py-2 whitespace-nowrap text-center w-24">Preview</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    {[
                      {
                        key: 'mainCohort' as const,
                        fallbackLabel: 'Main Cohort',
                        entry: selectedMainCohort,
                        rowCount: extraFileRowCounts.mainCohort,
                        st: extraFileStatus.mainCohort,
                      },
                      {
                        key: 'allCityCold' as const,
                        fallbackLabel: 'All City Cold',
                        entry: selectedAllCityCold,
                        rowCount: extraFileRowCounts.allCityCold,
                        st: extraFileStatus.allCityCold,
                      },
                    ].map(({ key, fallbackLabel, entry, rowCount, st }) => {
                      const displayRows =
                        st?.status === 'done' && st.rows !== undefined
                          ? st.rows
                          : st?.status === 'processing' && st.rows !== undefined
                            ? st.rows
                            : rowCount;
                      return (
                        <tr key={key} className="hover:bg-[#f0fdf4]/60">
                          <td className="px-4 py-2 font-medium text-[#0f172a] whitespace-nowrap">
                            {entry ? entry.fileName : `${fallbackLabel} (Not found)`}
                          </td>
                          <td className="px-4 py-2 whitespace-nowrap">
                            {entry ? (
                              <span className="px-1.5 py-0.5 rounded border border-[#e2e8f0] bg-[#f8fafc] font-mono text-[10px] font-semibold uppercase text-[#475569]">
                                {entry.ext.toUpperCase()}
                              </span>
                            ) : (
                              <span className="text-[#94a3b8]">—</span>
                            )}
                          </td>
                          <td className="px-4 py-2 font-mono tabular-nums text-right text-[#0f172a] whitespace-nowrap">
                            {displayRows !== undefined && displayRows >= 0 ? (
                              <span className="font-semibold">
                                {displayRows.toLocaleString()}
                              </span>
                            ) : (
                              '—'
                            )}
                          </td>
                          <td className="px-4 py-2 font-mono tabular-nums text-right text-[#475569] whitespace-nowrap">
                            {entry ? formatBytes(entry.fileSize) : '—'}
                          </td>
                          <td className="px-4 py-2 whitespace-nowrap">
                            {!entry ? (
                              <span className="text-[11px] font-semibold text-[#dc2626]">
                                Missing
                              </span>
                            ) : !st ? (
                              <span className="text-[11px] text-[#94a3b8]">
                                Ready
                              </span>
                            ) : st.status === 'done' ? (
                              <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#15803d]">
                                <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                                <span className="font-mono tabular-nums">{formatProgressPct(100)}</span>
                              </span>
                            ) : st.status === 'error' ? (
                              <span className="text-[11px] font-semibold text-[#dc2626]">
                                Failed
                              </span>
                            ) : st.status === 'cancelled' ? (
                              <span className="text-[11px] font-semibold text-[#d97706]">
                                Cancelled
                              </span>
                            ) : st.status === 'processing' ? (
                              <div className="flex items-center gap-2 min-w-[144px]">
                                <div className="flex-1 h-1.5 rounded-full bg-[#e2e8f0] overflow-hidden">
                                  <div
                                    className="h-full bg-[#15803d] transition-all duration-150"
                                    style={{ width: `${Math.max(4, st.percent)}%` }}
                                  />
                                </div>
                                <span className="font-mono tabular-nums text-[10.5px] font-semibold text-[#15803d] w-14 text-right shrink-0">
                                  {formatProgressPct(st.percent)}
                                </span>
                              </div>
                            ) : (
                              <span className="text-[11px] text-[#64748b] font-mono tabular-nums">
                                {formatProgressPct(0)}
                              </span>
                            )}
                          </td>
                          <td className="px-4 py-2 text-center whitespace-nowrap">
                            {entry?.file && onPreviewFile ? (
                              <button
                                type="button"
                                onClick={() => onPreviewFile(entry.file, entry.fileName, fallbackLabel)}
                                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                                title={`Preview ${entry.fileName}`}
                              >
                                <Eye className="h-3.5 w-3.5" />
                                <span>Preview</span>
                              </button>
                            ) : (
                              <span className="text-[#cbd5e1]">—</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          )}

          {/* 3. Call Details Files (Matched Files Table) */}
          {inRangeFiles.length > 0 ? (
            <div className="w-full rounded-xl border border-[#e2e8f0] bg-white overflow-hidden">
              {combineDiagnostics && (
                <div className="bg-[#f0fdf4] border-b border-[#bbf7d0] text-xs">
                  <div className="flex flex-wrap items-center justify-between gap-3 px-4 py-2.5">
                    <div className="flex flex-wrap items-center gap-2 text-[#15803d] font-semibold">
                      <CheckCircle2 className="h-4 w-4 shrink-0 text-[#16a34a]" />
                      <span>
                        Pipeline Complete: {combineDiagnostics.filesProcessed} of {combineDiagnostics.totalFiles} File(s) Processed
                      </span>
                      <span className="text-[#94a3b8]">|</span>
                      <span className="font-mono tabular-nums text-[#0f172a]">
                        {combineDiagnostics.targetSheetName}: {combineDiagnostics.targetSheetRowCount.toLocaleString()} rows
                      </span>
                      <span className="text-[#94a3b8]">|</span>
                      <span className="font-mono tabular-nums text-[#334155]">
                        {combineDiagnostics.sheetStats.length} tab{combineDiagnostics.sheetStats.length === 1 ? '' : 's'}
                      </span>
                      {combineDiagnostics.matchedFileDates.length > 0 && (
                        <>
                          <span className="text-[#94a3b8]">|</span>
                          <span className="font-mono tabular-nums text-[#334155]">
                            {combineDiagnostics.matchedFileDates[0].dateLabel} –{' '}
                            {combineDiagnostics.matchedFileDates[combineDiagnostics.matchedFileDates.length - 1].dateLabel}
                          </span>
                        </>
                      )}
                    </div>
                    {combineDiagnostics.fileStats.some((s) => s.status === 'warning' || s.status === 'error') && (
                      <span className="inline-flex items-center gap-1 text-[11px] font-medium text-[#b45309] bg-[#fef3c7] px-2 py-0.5 rounded border border-[#fde68a]">
                        <AlertCircle className="h-3 w-3 shrink-0" />
                        <span>
                          {combineDiagnostics.fileStats.filter((s) => s.status !== 'ok').length} file(s) had warnings
                        </span>
                      </span>
                    )}
                  </div>
                  {combineDiagnostics.sheetStats.length > 0 && (
                    <div className="px-4 py-2 border-t border-[#bbf7d0]/70 bg-white/80 flex flex-wrap items-center gap-2 text-[11px]">
                      <span className="font-semibold text-[#475569]">Per-Tab Audit:</span>
                      {combineDiagnostics.sheetStats.map((st) => {
                        const sep = st.separatorRowCount ?? 0;
                        const mismatch = st.combinedRowCount !== st.parsedRowCount + sep;
                        return (
                          <span
                            key={st.normalizedKey}
                            title={`Raw: ${st.rawRowCount.toLocaleString()} · Skipped Empty: ${st.skippedEmptyRows.toLocaleString()} · Parsed: ${st.parsedRowCount.toLocaleString()} · UI Rows: ${st.combinedRowCount.toLocaleString()}`}
                            className={`inline-flex items-center gap-1.5 px-2 py-0.5 rounded border font-mono tabular-nums ${
                              mismatch
                                ? 'bg-[#fef2f2] border-[#fecaca] text-[#b91c1c]'
                                : st.isTargetStatusSheet
                                  ? 'bg-[#ecfdf5] border-[#86efac] text-[#15803d]'
                                  : 'bg-[#f8fafc] border-[#cbd5e1] text-[#334155]'
                            }`}
                          >
                            <span className="font-sans font-semibold">{st.sheetName}</span>
                            <span>{st.combinedRowCount.toLocaleString()}</span>
                            <span className="text-[10px] opacity-75">
                              (raw {st.rawRowCount.toLocaleString()}
                              {st.skippedEmptyRows > 0 ? `, -${st.skippedEmptyRows.toLocaleString()} blank` : ''})
                            </span>
                          </span>
                        );
                      })}
                    </div>
                  )}
                </div>
              )}
              <div className="flex items-center justify-between gap-4 px-4 py-2 border-b border-[#e2e8f0] bg-[#f8fafc]">
                <span className="text-xs font-semibold text-[#0f172a]">
                  Call Details Files ({inRangeFiles.length})
                </span>
                <span className="text-[11px] font-mono tabular-nums text-[#15803d] font-semibold">
                  {startDate || 'any'} – {endDate || 'any'}
                  {combinedSheets.length > 0 &&
                    ` · ${targetStatusSheet?.name ?? 'Customer Status Wise Details'}: ${targetStatusRowCount.toLocaleString()} rows`}
                </span>
              </div>
              <div className="overflow-x-auto max-h-[480px] overflow-y-auto">
                <table className="w-full text-xs text-left border-collapse">
                  <thead className="sticky top-0 bg-[#f8fafc] border-b border-[#e2e8f0] text-[11px] font-semibold text-[#475569]">
                    <tr>
                      <th className="px-4 py-2 whitespace-nowrap">File Name</th>
                      <th className="px-4 py-2 whitespace-nowrap">File Name Date</th>
                      <th className="px-4 py-2 whitespace-nowrap">Type</th>
                      <th
                        className="px-4 py-2 whitespace-nowrap text-right"
                        title="Row count sourced strictly from Customer Status Wise Details"
                      >
                        Row Count
                      </th>
                      <th className="px-4 py-2 whitespace-nowrap text-right">Size</th>
                      <th className="px-4 py-2 whitespace-nowrap min-w-[160px]">Processed</th>
                      <th className="px-4 py-2 whitespace-nowrap text-center w-24">Preview</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    {inRangeFiles.map((f) => {
                      const fp = fileProcessMap[f.id];
                      const rc = fp?.status === 'done' && fp.rows !== undefined ? fp.rows : fileRowCounts[f.id];
                      const isCounting = Boolean(countingIds[f.id]);
                      return (
                        <tr key={f.id} className="hover:bg-[#f0fdf4]/60">
                          <td className="px-4 py-2 font-medium text-[#0f172a] whitespace-nowrap">
                            {f.fileName}
                          </td>
                          <td className="px-4 py-2 font-mono tabular-nums text-[#334155] whitespace-nowrap">
                            {f.dateLabel ? (
                              <span title={`ISO: ${f.parsedDate}`}>{f.dateLabel}</span>
                            ) : (
                              '—'
                            )}
                          </td>
                          <td className="px-4 py-2 whitespace-nowrap">
                            <span className="px-1.5 py-0.5 rounded border border-[#e2e8f0] bg-[#f8fafc] font-mono text-[10px] font-semibold uppercase text-[#475569]">
                              {f.ext.toUpperCase()}
                            </span>
                          </td>
                          <td className="px-4 py-2 font-mono tabular-nums text-right text-[#0f172a] whitespace-nowrap">
                            {rc !== undefined && rc >= 0 ? (
                              <span
                                className={
                                  rc === 0 && fp?.status === 'done'
                                    ? 'text-[#b45309] font-medium'
                                    : 'font-semibold text-[#0f172a]'
                                }
                              >
                                {rc.toLocaleString()}
                              </span>
                            ) : isCounting ? (
                              <span className="inline-flex items-center gap-1 text-[#64748b]">
                                <Loader2 className="h-3 w-3 animate-spin text-[#15803d]" />
                              </span>
                            ) : (
                              '—'
                            )}
                          </td>
                          <td className="px-4 py-2 font-mono tabular-nums text-right text-[#475569] whitespace-nowrap">
                            {formatBytes(f.size)}
                          </td>
                          <td className="px-4 py-2 whitespace-nowrap">
                            {!fp ? (
                              <span className="text-[11px] text-[#94a3b8]">Ready</span>
                            ) : fp.status === 'done' ? (
                              <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#15803d]">
                                <CheckCircle2 className="h-3.5 w-3.5 shrink-0" />
                                <span className="font-mono tabular-nums">{formatProgressPct(100)}</span>
                              </span>
                            ) : fp.status === 'error' ? (
                              <span className="text-[11px] font-semibold text-[#dc2626]">
                                Failed
                              </span>
                            ) : fp.status === 'cancelled' ? (
                              <span className="text-[11px] font-semibold text-[#d97706]">
                                Cancelled
                              </span>
                            ) : fp.status === 'processing' ? (
                              <div className="flex items-center gap-2 min-w-[144px]">
                                <div className="flex-1 h-1.5 rounded-full bg-[#e2e8f0] overflow-hidden">
                                  <div
                                    className="h-full bg-[#15803d] transition-all duration-150"
                                    style={{ width: `${Math.max(8, fp.percent)}%` }}
                                  />
                                </div>
                                <span className="font-mono tabular-nums text-[10.5px] font-semibold text-[#15803d] w-14 text-right shrink-0">
                                  {formatProgressPct(fp.percent)}
                                </span>
                              </div>
                            ) : (
                              <span className="text-[11px] text-[#64748b] font-mono tabular-nums">
                                {formatProgressPct(0)}
                              </span>
                            )}
                          </td>
                          <td className="px-4 py-2 text-center whitespace-nowrap">
                            {f.file && onPreviewFile ? (
                              <button
                                type="button"
                                onClick={() => onPreviewFile(f.file, f.fileName, 'Call Details')}
                                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                                title={`Preview ${f.fileName}`}
                              >
                                <Eye className="h-3.5 w-3.5" />
                                <span>Preview</span>
                              </button>
                            ) : (
                              <span className="text-[#cbd5e1]">—</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </div>
          ) : null}
        </div>
      )}

      {/* SUB-TAB 2: COMBINE (Multi-Sheet Selector + Mapping-Style Column Format Panel + Deduplicated Export) */}
      {subTab === 'combine' && (
        <div className="flex-1 flex flex-col min-h-0 overflow-hidden">
          {!activeSheet ? (
            <div className="flex-1 flex items-center justify-center p-8 text-center">
              <div className="max-w-sm">
                <p className="text-sm font-semibold text-[#0f172a]">No combined sheets yet</p>
                <p className="mt-1 text-xs text-[#64748b]">
                  Select a folder and date range, then click Process to combine matching sheets.
                </p>
              </div>
            </div>
          ) : (
            <>
              {/* Clean Single-Row Horizontal Sheet Tabs Bar (no row counts or file counts) */}
              <div className="shrink-0 px-5 pt-2.5 pb-2 bg-[#f6f8fa] border-b border-[#e2e8f0]">
                <div
                  className="flex flex-nowrap items-center gap-1.5 overflow-x-auto pb-0.5"
                  role="tablist"
                  aria-label="Telesales Daily Call Details Organizer Sheets"
                >
                  {combinedSheets.map((s) => {
                    const isSelected = s.normalizedKey === activeSheet.normalizedKey;
                    return (
                      <button
                        key={s.normalizedKey}
                        type="button"
                        role="tab"
                        aria-selected={isSelected}
                        onClick={() => {
                          setSelectedSheetKey(s.normalizedKey);
                          setColumnFilters({});
                          setOpenFilterColIdx(null);
                          setPage(1);
                        }}
                        className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold border transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
                          isSelected
                            ? 'bg-[#0f172a] text-white border-[#0f172a]'
                            : 'bg-white text-[#334155] border-[#cbd5e1] hover:bg-[#f1f5f9]'
                        }`}
                      >
                        <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                        <span>{s.name}</span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Action Toolbar for Active Single Sheet */}
              <div className="shrink-0 flex flex-wrap items-center justify-between gap-2 px-5 py-2 bg-white border-b border-[#e2e8f0]">
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setShowFormatPanel((v) => !v)}
                    className={`h-8 px-2.5 rounded-lg border text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer transition-colors ${
                      showFormatPanel
                        ? 'bg-[#ecfdf5] border-[#bbf7d0] text-[#15803d]'
                        : 'bg-white border-[#cbd5e1] text-[#334155] hover:bg-[#f1f5f9]'
                    }`}
                  >
                    <SlidersHorizontal className="h-3.5 w-3.5" />
                    <span>Column Mapping ({activeSheet.columns.length})</span>
                    {activeOverrideCount > 0 && (
                      <span className="px-1.5 rounded-full bg-[#15803d] text-white text-[10px] font-mono">
                        {activeOverrideCount}
                      </span>
                    )}
                  </button>

                  {activeColumnFilterCount > 0 && (
                    <button
                      type="button"
                      onClick={() => {
                        setColumnFilters({});
                        setOpenFilterColIdx(null);
                        setPage(1);
                      }}
                      className="h-8 px-2.5 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-xs font-semibold text-[#475569] inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                    >
                      <X className="h-3.5 w-3.5" />
                      <span>Clear Filter ({activeColumnFilterCount})</span>
                    </button>
                  )}
                </div>

                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={isExporting || (hasAnyRowFilter && totalFilteredRows === 0)}
                    onClick={() => openExportModal('csv_active')}
                    title={
                      hasAnyRowFilter
                        ? 'Export active tab (filtered rows) as CSV'
                        : 'Export active tab as CSV'
                    }
                    className="h-8 px-3 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-xs font-semibold text-[#0f172a] inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50 whitespace-nowrap transition-colors"
                  >
                    <Download className="h-3.5 w-3.5 text-[#15803d]" />
                    <span>Export CSV</span>
                  </button>
                  <button
                    type="button"
                    disabled={isExporting || (hasAnyRowFilter && totalFilteredRows === 0)}
                    onClick={() => openExportModal('xlsx_active')}
                    title={
                      hasAnyRowFilter
                        ? 'Export active tab (filtered rows) as Excel (.xlsx)'
                        : 'Export active tab as Excel (.xlsx)'
                    }
                    className="h-8 px-3 rounded-lg bg-[#15803d] hover:bg-[#166534] text-white text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50 whitespace-nowrap transition-colors"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span>Export Excel</span>
                  </button>
                </div>
              </div>

              {/* Workspace Split: Compact Mapping-Style Column Format Panel + Preview Table */}
              <div className="flex-1 flex min-h-0 overflow-hidden">
                {showFormatPanel && (
                  <aside className="w-fit max-w-[400px] shrink-0 border-r border-[#e2e8f0] bg-white flex flex-col min-h-0">
                    <div className="px-3 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] space-y-1.5">
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                          Column Format Mapping
                        </span>
                        <div className="flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => setApplyGlobally((v) => !v)}
                            title={
                              applyGlobally
                                ? 'Global scope ON: format changes persist across all sheets and exports'
                                : 'Sheet-only scope: format changes apply only to this sheet'
                            }
                            className={`px-2 py-0.5 rounded border text-[10px] font-semibold inline-flex items-center gap-1 cursor-pointer whitespace-nowrap transition-colors ${
                              applyGlobally
                                ? 'bg-[#15803d] border-[#15803d] text-white'
                                : 'bg-white border-[#cbd5e1] text-[#475569] hover:bg-[#f1f5f9]'
                            }`}
                          >
                            <Globe className="h-2.5 w-2.5" />
                            <span>{applyGlobally ? 'Global' : 'Sheet'}</span>
                          </button>
                          <button
                            type="button"
                            onClick={handleSetAllColumnsStr}
                            className="px-1.5 py-0.5 rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[10px] font-semibold text-[#334155] cursor-pointer whitespace-nowrap"
                          >
                            All str
                          </button>
                          <button
                            type="button"
                            onClick={handleResetToDefaultGlobals}
                            className="px-1.5 py-0.5 rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[10px] font-semibold text-[#334155] inline-flex items-center gap-0.5 cursor-pointer whitespace-nowrap"
                            title="Restore default global format overrides"
                          >
                            <RotateCcw className="h-2.5 w-2.5" />
                            <span>Default</span>
                          </button>
                        </div>
                      </div>
                      <input
                        type="text"
                        value={columnSearch}
                        onChange={(e) => setColumnSearch(e.target.value)}
                        placeholder="Filter columns…"
                        className="w-full h-7 px-2 rounded border border-[#cbd5e1] bg-white text-[11px] text-[#0f172a] placeholder:text-[#94a3b8] focus:outline-none focus:border-[#15803d]"
                      />
                    </div>

                    <div className="flex-1 overflow-auto">
                      <table className="w-auto text-[11px] border-collapse">
                        <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[10px] font-semibold uppercase text-[#64748b]">
                          <tr>
                            <th className="px-2.5 py-1.5 text-left whitespace-nowrap">Column</th>
                            <th className="px-2 py-1.5 text-left whitespace-nowrap">Format</th>
                            <th
                              className="px-2 py-1.5 text-center whitespace-nowrap"
                              title="Persist format override globally across sheets and exports"
                            >
                              Global
                            </th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-[#f1f5f9]">
                          {filteredColumnEntries.map(({ col, idx }) => {
                            const isGlobal = Object.prototype.hasOwnProperty.call(
                              globalFormats,
                              col.normalizedKey
                            );
                            const isLocalOverride = col.overrideFormat !== null;
                            const activeFmt = getEffectiveColumnFormat(col, globalFormats);
                            return (
                              <tr
                                key={`${col.name}-${idx}`}
                                className={
                                  isGlobal || isLocalOverride
                                    ? 'bg-[#f0fdf4]/50 hover:bg-[#ecfdf5]/70'
                                    : 'bg-white hover:bg-[#f8fafc]'
                                }
                              >
                                <td
                                  className="px-2.5 py-1 font-semibold text-[#0f172a] whitespace-nowrap max-w-[165px] truncate"
                                  title={col.name}
                                >
                                  {col.name}
                                </td>
                                <td className="px-2 py-1 whitespace-nowrap">
                                  <select
                                    aria-label={`Format for ${col.name}`}
                                    value={activeFmt}
                                    onChange={(e) =>
                                      handleSetColumnFormat(
                                        idx,
                                        e.target.value as TsColumnFormat
                                      )
                                    }
                                    className={`h-6 px-1.5 rounded border text-[10.5px] font-mono font-semibold cursor-pointer focus:outline-none focus:ring-1 focus:ring-[#15803d] ${FORMAT_BADGE_CLASS[activeFmt]}`}
                                  >
                                    {FORMAT_OPTIONS.map((opt) => (
                                      <option
                                        key={opt.value}
                                        value={opt.value}
                                        className="bg-white text-[#0f172a]"
                                      >
                                        {opt.label}
                                      </option>
                                    ))}
                                  </select>
                                </td>
                                <td className="px-2 py-1 text-center whitespace-nowrap">
                                  <input
                                    type="checkbox"
                                    checked={isGlobal}
                                    onChange={() => handleToggleColumnGlobal(idx)}
                                    aria-label={`Global format override for ${col.name}`}
                                    className="h-3.5 w-3.5 accent-[#15803d] cursor-pointer rounded"
                                  />
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </aside>
                )}

                {/* Combined Data Preview Table */}
                <div className="flex-1 flex flex-col min-w-0 min-h-0 bg-white">
                  <div className="flex-1 overflow-auto">
                    <table className="w-auto min-w-0 text-xs text-left border-collapse">
                      <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0]">
                        <tr>
                          <th className="px-2 py-1 text-[11px] font-semibold text-[#64748b] border-r border-[#e2e8f0] whitespace-nowrap w-1">
                            #
                          </th>
                          {activeSheet.columns.map((col, idx) => {
                            const selectedVals = columnFilters[idx] ?? [];
                            const hasColFilter = selectedVals.length > 0;
                            const isPopoverOpen = openFilterColIdx === idx;
                            const qPop = filterPopoverSearch.trim().toLowerCase();
                            const visibleUnique = isPopoverOpen
                              ? activeColUniqueValues.filter(
                                  (it) => !qPop || it.value.toLowerCase().includes(qPop)
                                )
                              : [];
                            const selectedLower = new Set(
                              selectedVals.map((s) => s.trim().toLowerCase())
                            );
                            const visibleSelectedCount = visibleUnique.filter((it) =>
                              selectedLower.has(it.value.trim().toLowerCase())
                            ).length;

                            return (
                              <th
                                key={`${col.name}-${idx}`}
                                className={`relative px-2 py-1 border-r border-[#e2e8f0] whitespace-nowrap align-middle ${
                                  hasColFilter ? 'bg-[#ecfdf5]' : ''
                                }`}
                              >
                                <div className="inline-flex items-center gap-1">
                                  <span className="text-[11px] font-semibold text-[#0f172a]">
                                    {col.name}
                                  </span>
                                  <button
                                    type="button"
                                    aria-label={`Filter ${col.name}`}
                                    onClick={(e) => {
                                      e.stopPropagation();
                                      if (isPopoverOpen) {
                                        setOpenFilterColIdx(null);
                                      } else {
                                        setOpenFilterColIdx(idx);
                                        setFilterPopoverSearch('');
                                      }
                                    }}
                                    className={`inline-flex items-center gap-0.5 rounded px-1 py-0.5 cursor-pointer transition-colors shrink-0 ${
                                      hasColFilter || isPopoverOpen
                                        ? 'bg-[#15803d] text-white'
                                        : 'text-[#64748b] hover:bg-[#e2e8f0] hover:text-[#0f172a]'
                                    }`}
                                  >
                                    <Filter className="h-3 w-3" />
                                    {selectedVals.length > 0 && (
                                      <span className="text-[9.5px] font-bold leading-none">
                                        {selectedVals.length}
                                      </span>
                                    )}
                                  </button>
                                </div>

                                {isPopoverOpen && (
                                  <div
                                    ref={filterPopoverRef}
                                    onClick={(e) => e.stopPropagation()}
                                    className="absolute left-0 top-full mt-1 z-50 w-64 rounded-lg border border-[#cbd5e1] bg-white p-2 shadow-xl text-left font-normal text-[#0f172a]"
                                  >
                                    <div className="flex items-center justify-between gap-1 mb-1.5">
                                      <span className="text-[11px] font-semibold truncate">
                                        {col.name} ({activeColUniqueValues.length.toLocaleString()})
                                      </span>
                                      <button
                                        type="button"
                                        onClick={() => setOpenFilterColIdx(null)}
                                        className="rounded p-0.5 text-[#64748b] hover:bg-[#f1f5f9] cursor-pointer"
                                        aria-label="Close filter"
                                      >
                                        <X className="h-3 w-3" />
                                      </button>
                                    </div>
                                    <input
                                      type="text"
                                      autoFocus
                                      value={filterPopoverSearch}
                                      onChange={(e) => setFilterPopoverSearch(e.target.value)}
                                      placeholder={`Search ${col.name}…`}
                                      className="w-full rounded border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white px-2 py-1 text-[11px] focus:border-[#15803d] focus:outline-none mb-1.5"
                                    />
                                    <div className="flex items-center justify-between gap-1 mb-1 text-[10.5px]">
                                      <button
                                        type="button"
                                        disabled={visibleUnique.length === 0}
                                        onClick={() => {
                                          const visibleVals = visibleUnique.map((it) => it.value);
                                          const allSel =
                                            visibleVals.length > 0 &&
                                            visibleSelectedCount === visibleVals.length;
                                          setColumnFilters((prev) => {
                                            const next = { ...prev };
                                            if (allSel) {
                                              const visSet = new Set(
                                                visibleVals.map((s) => s.toLowerCase())
                                              );
                                              const remain = selectedVals.filter(
                                                (s) => !visSet.has(s.toLowerCase())
                                              );
                                              if (remain.length > 0) next[idx] = remain;
                                              else delete next[idx];
                                            } else {
                                              const merged = new Map<string, string>();
                                              for (const s of selectedVals) merged.set(s.toLowerCase(), s);
                                              for (const s of visibleVals) merged.set(s.toLowerCase(), s);
                                              next[idx] = Array.from(merged.values());
                                            }
                                            return next;
                                          });
                                          setPage(1);
                                        }}
                                        className="font-semibold text-[#15803d] hover:underline disabled:opacity-40 cursor-pointer"
                                      >
                                        {visibleUnique.length > 0 &&
                                        visibleSelectedCount === visibleUnique.length
                                          ? 'Unselect visible'
                                          : `Select all (${visibleUnique.length})`}
                                      </button>
                                      {hasColFilter && (
                                        <button
                                          type="button"
                                          onClick={() => {
                                            setColumnFilters((prev) => {
                                              const next = { ...prev };
                                              delete next[idx];
                                              return next;
                                            });
                                            setPage(1);
                                          }}
                                          className="font-semibold text-[#dc2626] hover:underline cursor-pointer"
                                        >
                                          Clear
                                        </button>
                                      )}
                                    </div>
                                    <div className="max-h-48 overflow-y-auto border border-[#e2e8f0] rounded divide-y divide-[#f1f5f9] mb-1.5">
                                      {visibleUnique.length === 0 ? (
                                        <div className="px-2 py-3 text-center text-[11px] text-[#94a3b8]">
                                          No matching values
                                        </div>
                                      ) : (
                                        visibleUnique.slice(0, 400).map((item) => {
                                          const checked = selectedLower.has(
                                            item.value.trim().toLowerCase()
                                          );
                                          return (
                                            <label
                                              key={item.value}
                                              className={`flex items-center justify-between gap-2 px-2 py-1 text-[11px] cursor-pointer hover:bg-[#ecfdf5] ${
                                                checked
                                                  ? 'bg-[#dcfce7]/70 font-semibold text-[#14532d]'
                                                  : 'text-[#334155]'
                                              }`}
                                            >
                                              <span className="flex items-center gap-1.5 min-w-0">
                                                <input
                                                  type="checkbox"
                                                  checked={checked}
                                                  onChange={() => {
                                                    setColumnFilters((prev) => {
                                                      const cur = prev[idx] ?? [];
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
                                                      if (updated.length > 0) next[idx] = updated;
                                                      else delete next[idx];
                                                      return next;
                                                    });
                                                    setPage(1);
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
                                    <div className="flex justify-end">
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
                      </thead>
                      <tbody className="divide-y divide-[#f1f5f9]">
                        {pageRows.length === 0 ? (
                          <tr>
                            <td
                              colSpan={activeSheet.headers.length + 1}
                              className="px-4 py-12 text-center text-xs text-[#64748b]"
                            >
                              No matching rows found.
                            </td>
                          </tr>
                        ) : (
                          pageRows.map((row) => {
                            const isBlankSep = row.cells.every((c) => (c ?? '').trim() === '');
                            if (isBlankSep) {
                              return (
                                <tr key={row.rowNum} className="h-6 bg-[#f8fafc]/60">
                                  <td className="px-2 py-1 border-r border-[#f1f5f9]" />
                                  {activeSheet.headers.map((_, cIdx) => (
                                    <td key={cIdx} className="px-2 py-1 border-r border-[#f1f5f9]" />
                                  ))}
                                </tr>
                              );
                            }
                            return (
                              <tr key={row.rowNum} className="hover:bg-[#f8fafc]">
                                <td className="px-2 py-1 font-mono tabular-nums text-[11px] text-[#94a3b8] border-r border-[#f1f5f9] whitespace-nowrap">
                                  {row.rowNum.toLocaleString()}
                                </td>
                                {activeSheet.headers.map((headerName, cIdx) => {
                                  const fmt = effectiveFormats[cIdx];
                                  const display = formatCellForDisplay(
                                    row.cells[cIdx] ?? '',
                                    fmt,
                                    headerName
                                  );
                                  return (
                                    <td
                                      key={cIdx}
                                      className={`px-2 py-1 border-r border-[#f1f5f9] whitespace-nowrap max-w-[260px] truncate ${
                                        fmt === 'int' ||
                                        fmt === 'number' ||
                                        fmt === 'currency' ||
                                        fmt === 'percentage'
                                          ? 'font-mono tabular-nums text-right text-[#0f172a]'
                                          : fmt === 'date' || fmt === 'datetime64' || fmt === 'duration'
                                            ? 'font-mono tabular-nums text-[#334155]'
                                            : 'text-[#1e293b]'
                                      }`}
                                      title={display}
                                    >
                                      {display}
                                    </td>
                                  );
                                })}
                              </tr>
                            );
                          })
                        )}
                      </tbody>
                    </table>
                  </div>

                  {/* Pagination Footer (200 rows/page default) */}
                  <div className="shrink-0 flex flex-wrap items-center justify-between gap-2 px-4 py-2 border-t border-[#e2e8f0] bg-[#f8fafc] text-xs text-[#475569]">
                    <div className="flex items-center gap-2">
                      <span className="font-mono tabular-nums text-[11px]">
                        {totalFilteredRows === 0
                          ? '0 rows'
                          : `${((safePage - 1) * pageSize + 1).toLocaleString()}–${Math.min(
                              safePage * pageSize,
                              totalFilteredRows
                            ).toLocaleString()} of ${totalFilteredRows.toLocaleString()}`}
                      </span>
                      {(hasAnyRowFilter) && (
                        <span className="text-[11px] text-[#64748b]">
                          (filtered from {activeSheet.rows.length.toLocaleString()})
                        </span>
                      )}
                      <select
                        aria-label="Rows per page"
                        value={pageSize}
                        onChange={(e) => {
                          setPageSize(Number(e.target.value));
                          setPage(1);
                        }}
                        className="h-7 px-2 rounded border border-[#cbd5e1] bg-white text-[11px] font-mono text-[#0f172a] cursor-pointer"
                      >
                        {PAGE_SIZE_OPTIONS.map((size) => (
                          <option key={size} value={size}>
                            {size} / page
                          </option>
                        ))}
                      </select>
                    </div>

                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        disabled={safePage <= 1}
                        onClick={() => setPage(1)}
                        className="h-7 w-7 inline-flex items-center justify-center rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
                        aria-label="First page"
                      >
                        <ChevronsLeft className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        disabled={safePage <= 1}
                        onClick={() => setPage((p) => Math.max(1, p - 1))}
                        className="h-7 w-7 inline-flex items-center justify-center rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
                        aria-label="Previous page"
                      >
                        <ChevronLeft className="h-3.5 w-3.5" />
                      </button>
                      <span className="px-2 font-mono text-[11px] tabular-nums text-[#0f172a]">
                        Page {safePage.toLocaleString()} / {totalPages.toLocaleString()}
                      </span>
                      <button
                        type="button"
                        disabled={safePage >= totalPages}
                        onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                        className="h-7 w-7 inline-flex items-center justify-center rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
                        aria-label="Next page"
                      >
                        <ChevronRight className="h-3.5 w-3.5" />
                      </button>
                      <button
                        type="button"
                        disabled={safePage >= totalPages}
                        onClick={() => setPage(totalPages)}
                        className="h-7 w-7 inline-flex items-center justify-center rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
                        aria-label="Last page"
                      >
                        <ChevronsRight className="h-3.5 w-3.5" />
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            </>
          )}
        </div>
      )}

      {/* Missing Dates Inspection Modal */}
      {showMissingDatesModal && missingDates.length > 0 && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-black/45 p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="missing-dates-modal-title"
          onClick={() => setShowMissingDatesModal(false)}
        >
          <div
            className="w-full max-w-lg rounded-xl border border-[#e2e8f0] bg-white shadow-xl overflow-hidden flex flex-col max-h-[82vh]"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-center justify-between gap-3 px-4 py-3 border-b border-[#e2e8f0] bg-[#fef2f2]">
              <div className="flex items-center gap-2 min-w-0">
                <AlertTriangle className="h-4 w-4 shrink-0 text-[#b91c1c]" />
                <div className="min-w-0">
                  <h3
                    id="missing-dates-modal-title"
                    className="text-sm font-semibold text-[#7f1d1d] truncate"
                  >
                    Missing Daily Call Details ({missingDates.length})
                  </h3>
                  <p className="text-[11px] text-[#991b1b] font-mono tabular-nums">
                    Range: {startDate} to {endDate}
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setShowMissingDatesModal(false)}
                className="p-1 rounded-lg text-[#991b1b] hover:bg-[#fee2e2] cursor-pointer"
                aria-label="Close missing dates modal"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="px-4 py-2.5 text-xs text-[#475569] border-b border-[#e2e8f0] bg-[#f8fafc]">
              No matching file (<span className="font-mono text-[#0f172a]">telesales_call_details_&lt;DD-MMM-YYYY&gt;.xlsx/.csv</span>) was found for the following date(s):
            </div>

            <div className="overflow-y-auto flex-1">
              <table className="w-full text-xs text-left border-collapse">
                <thead className="sticky top-0 bg-[#f8fafc] border-b border-[#e2e8f0] text-[11px] font-semibold text-[#475569]">
                  <tr>
                    <th className="px-4 py-2 w-12 text-right">#</th>
                    <th className="px-4 py-2 whitespace-nowrap">Date Label</th>
                    <th className="px-4 py-2 whitespace-nowrap">ISO Date</th>
                    <th className="px-4 py-2 whitespace-nowrap">Expected File Name</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#f1f5f9]">
                  {missingDates.map((m, idx) => (
                    <tr key={m.isoDate} className="hover:bg-[#fef2f2]/40">
                      <td className="px-4 py-1.5 text-right font-mono tabular-nums text-[#64748b]">
                        {idx + 1}
                      </td>
                      <td className="px-4 py-1.5 font-mono tabular-nums font-semibold text-[#b91c1c] whitespace-nowrap">
                        {m.dateLabel}
                      </td>
                      <td className="px-4 py-1.5 font-mono tabular-nums text-[#475569] whitespace-nowrap">
                        {m.isoDate}
                      </td>
                      <td className="px-4 py-1.5 font-mono text-[11px] text-[#334155] whitespace-nowrap">
                        telesales_call_details_{m.dateLabel}.xlsx
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="flex items-center justify-between gap-2 px-4 py-3 border-t border-[#e2e8f0] bg-[#f8fafc]">
              <button
                type="button"
                onClick={() => {
                  setDismissedMissingDatesKey(missingDatesKey);
                  setShowMissingDatesModal(false);
                }}
                className="px-3 py-1.5 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-xs font-medium text-[#475569] cursor-pointer"
              >
                Hide Alert
              </button>
              <button
                type="button"
                onClick={() => setShowMissingDatesModal(false)}
                className="px-3.5 py-1.5 rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white text-xs font-semibold cursor-pointer"
              >
                Close
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Ts Export Rename / Confirm Modal */}
      <TsExportRenameModal
        isOpen={Boolean(exportModalConfig)}
        config={exportModalConfig}
        onClose={() => setExportModalConfig(null)}
        onConfirm={handleModalConfirm}
      />
    </div>
  );
};
