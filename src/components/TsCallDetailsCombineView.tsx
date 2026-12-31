import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  ChevronsLeft,
  ChevronsRight,
  Download,
  FileSpreadsheet,
  Filter,
  FolderOpen,
  Globe,
  Layers,
  Loader2,
  Play,
  RotateCcw,
  Search,
  SlidersHorizontal,
  X,
} from 'lucide-react';
import { formatBytes } from '../utils/formatters';
import {
  countFileDataRows,
  DEFAULT_GLOBAL_COLUMN_FORMATS,
  discoverTsCallDetailsFilesWithSummary,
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

const SKIP_REASON_LABELS: Record<string, string> = {
  temp_or_hidden: 'Temp / Hidden',
  unsupported_extension: 'Invalid Ext',
  pattern_mismatch: 'Pattern Mismatch',
  invalid_date: 'Invalid Date',
  invalid_date_range: 'Invalid Range',
  before_start_date: 'Before Start',
  after_end_date: 'After End',
};

interface TsCallDetailsCombineViewProps {
  resetSignal?: number;
  onShowToast?: (message: string) => void;
}

type TsSubTab = 'files' | 'combine';

const FORMAT_OPTIONS: { value: TsColumnFormat; label: string }[] = [
  { value: 'str', label: 'str (text)' },
  { value: 'int', label: 'int (integer)' },
  { value: 'number', label: 'number (decimal)' },
  { value: 'date', label: 'date (YYYY-MM-DD)' },
  { value: 'datetime64', label: 'datetime64' },
  { value: 'duration', label: 'duration (HH:MM:SS)' },
  { value: 'currency', label: 'currency' },
  { value: 'boolean', label: 'boolean' },
];

const FORMAT_SHORT_LABEL: Record<TsColumnFormat, string> = {
  str: 'str',
  int: 'int',
  number: 'number',
  date: 'date',
  datetime64: 'datetime64',
  duration: 'duration',
  currency: 'currency',
  boolean: 'boolean',
};

const FORMAT_BADGE_CLASS: Record<TsColumnFormat, string> = {
  str: 'bg-[#f1f5f9] text-[#334155] border-[#cbd5e1]',
  int: 'bg-[#eff6ff] text-[#1d4ed8] border-[#bfdbfe]',
  number: 'bg-[#e0f2fe] text-[#0369a1] border-[#bae6fd]',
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
}) => {
  const folderInputRef = useRef<HTMLInputElement | null>(null);
  const filesInputRef = useRef<HTMLInputElement | null>(null);

  const [subTab, setSubTab] = useState<TsSubTab>('files');
  const [folderPathLabel, setFolderPathLabel] = useState('');
  const [startDate, setStartDate] = useState('2026-12-01');
  const [endDate, setEndDate] = useState('2026-12-31');
  const [rawFiles, setRawFiles] = useState<File[]>([]);
  const [isDragging, setIsDragging] = useState(false);

  const [fileRowCounts, setFileRowCounts] = useState<Record<string, number>>({});
  const [countingIds, setCountingIds] = useState<Record<string, boolean>>({});
  const countingActiveRef = useRef<Set<string>>(new Set());

  const [isProcessing, setIsProcessing] = useState(false);
  const [processProgress, setProcessProgress] = useState<TsProcessProgress | null>(null);
  const [fileProcessMap, setFileProcessMap] = useState<Record<string, TsFileProcessStatus>>({});
  const [error, setError] = useState<string | null>(null);

  const [globalFormats, setGlobalFormats] = useState<Record<string, TsColumnFormat>>(() =>
    loadGlobalColumnFormats()
  );
  const [applyGlobally, setApplyGlobally] = useState(true);

  const [combinedSheets, setCombinedSheets] = useState<CombinedSheetData[]>([]);
  const [processedFileCount, setProcessedFileCount] = useState(0);
  const [combineDiagnostics, setCombineDiagnostics] = useState<TsCombineDiagnostics | null>(null);
  const [selectedSheetKey, setSelectedSheetKey] = useState('');
  const [showFormatPanel, setShowFormatPanel] = useState(true);
  const [showSkippedDetails, setShowSkippedDetails] = useState(false);
  const [columnSearch, setColumnSearch] = useState('');

  const [searchQuery, setSearchQuery] = useState('');
  const [showColumnFilters, setShowColumnFilters] = useState(false);
  const [columnFilters, setColumnFilters] = useState<Record<number, string[]>>({});
  const [openFilterColIdx, setOpenFilterColIdx] = useState<number | null>(null);
  const [filterPopoverSearch, setFilterPopoverSearch] = useState('');
  const filterPopoverRef = useRef<HTMLDivElement | null>(null);
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState<number>(200);
  const [isExporting, setIsExporting] = useState(false);
  const [exportLabel, setExportLabel] = useState<string | null>(null);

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

  // Reset triggered from header Reset button
  const prevResetRef = useRef(resetSignal);
  useEffect(() => {
    if (resetSignal !== prevResetRef.current) {
      prevResetRef.current = resetSignal;
      setSubTab('files');
      setFolderPathLabel('');
      setRawFiles([]);
      setFileRowCounts({});
      setCountingIds({});
      countingActiveRef.current.clear();
      setCombinedSheets([]);
      setProcessedFileCount(0);
      setCombineDiagnostics(null);
      setSelectedSheetKey('');
      setError(null);
      setProcessProgress(null);
      setFileProcessMap({});
      setSearchQuery('');
      setColumnFilters({});
      setOpenFilterColIdx(null);
      setColumnSearch('');
      setShowSkippedDetails(false);
      setPage(1);
    }
  }, [resetSignal]);

  const discoverySummary = useMemo(
    () => discoverTsCallDetailsFilesWithSummary(rawFiles, startDate, endDate, 12),
    [rawFiles, startDate, endDate]
  );

  // Strictly filtered list: ONLY pattern-matched files inside Start Date–End Date range
  const inRangeFiles = discoverySummary.matchedFiles;

  // Lazily count rows for matched in-range files so Row Count column fills accurately
  useEffect(() => {
    if (inRangeFiles.length === 0) return;
    let cancelled = false;
    const pending = inRangeFiles.filter(
      (f) => fileRowCounts[f.id] === undefined && !countingActiveRef.current.has(f.id)
    );
    if (pending.length === 0) return;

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
          const count = await countFileDataRows(f);
          if (!cancelled) {
            setFileRowCounts((prev) => ({ ...prev, [f.id]: count }));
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
  }, [inRangeFiles, fileRowCounts]);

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
    const q = searchQuery.trim().toLowerCase();
    const activeEntries = Object.entries(columnFilters)
      .map(([k, vals]) => ({
        colIdx: Number(k),
        valSet: new Set(vals.map((v) => v.trim().toLowerCase())),
      }))
      .filter((entry) => entry.valSet.size > 0 && entry.colIdx < activeSheet.headers.length);

    if (!q && activeEntries.length === 0) return null;

    const total = activeSheet.rows.length;
    const hits: number[] = [];
    const colCount = activeSheet.headers.length;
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

      if (q) {
        let matchedSearch = false;
        for (let c = 0; c < colCount; c++) {
          const val = row[c];
          if (val && val.toLowerCase().includes(q)) {
            matchedSearch = true;
            break;
          }
        }
        if (!matchedSearch) continue;
      }

      hits.push(r);
    }
    return hits;
  }, [activeSheet, searchQuery, columnFilters, effectiveFormats]);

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

  const handleFilesAdded = (fileList: FileList | File[], isFolder: boolean) => {
    const arr = Array.from(fileList);
    if (arr.length === 0) return;
    setError(null);
    setRawFiles(arr);
    setFileRowCounts({});
    setCountingIds({});
    setFileProcessMap({});
    setCombinedSheets([]);
    setProcessedFileCount(0);
    setSelectedSheetKey('');
    setCombineDiagnostics(null);
    setShowSkippedDetails(false);
    setSearchQuery('');
    setColumnFilters({});
    setOpenFilterColIdx(null);
    setPage(1);
    countingActiveRef.current.clear();

    if (isFolder) {
      const firstRel = (arr[0] as File & { webkitRelativePath?: string }).webkitRelativePath || '';
      const rootName = firstRel.includes('/') ? firstRel.split('/')[0] : '';
      if (rootName) setFolderPathLabel(rootName);
    } else if (!folderPathLabel) {
      setFolderPathLabel(`${arr.length} file${arr.length === 1 ? '' : 's'} selected`);
    }

    const summary = discoverTsCallDetailsFilesWithSummary(arr, startDate, endDate, 5);
    if (summary.rangeError) {
      setError(summary.rangeError);
    } else if (summary.matchedCount === 0) {
      onShowToast?.(
        `0 of ${summary.totalFiles} file(s) matched telesales_call_details_<DD-MMM-YYYY> in the selected date range.`
      );
    } else {
      onShowToast?.(
        `Matched ${summary.matchedCount} file(s); skipped ${summary.skippedCount} file(s).`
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

  const handleProcess = async () => {
    setError(null);
    if (rawFiles.length === 0) {
      setError('Please select a folder or files first.');
      return;
    }
    if (discoverySummary.rangeError) {
      setError(discoverySummary.rangeError);
      return;
    }
    if (inRangeFiles.length === 0) {
      setError(
        '0 files matched telesales_call_details_<DD-MMM-YYYY>.(csv|xlsx|xls) within the selected Start Date–End Date range.'
      );
      return;
    }

    setIsProcessing(true);
    const initialMap: Record<string, TsFileProcessStatus> = {};
    for (const f of inRangeFiles) {
      initialMap[f.id] = { percent: 0, status: 'pending' };
    }
    setFileProcessMap(initialMap);
    setProcessProgress({
      phase: 'Starting…',
      fileIndex: 0,
      totalFiles: inRangeFiles.length,
      fileName: '',
      percent: 0,
      rowsLoaded: 0,
    });

    try {
      const { sheets, fileRowCounts: exactCounts, diagnostics } = await processAndCombineTsWorkbooks(
        inRangeFiles,
        globalFormats,
        setProcessProgress,
        (fileId, st) => {
          setFileProcessMap((prev) => ({ ...prev, [fileId]: st }));
        }
      );
      if (sheets.length === 0) {
        setError('Matched files did not contain any readable sheets with data.');
        return;
      }
      setFileRowCounts((prev) => ({ ...prev, ...exactCounts }));
      setCombinedSheets(sheets);
      setProcessedFileCount(inRangeFiles.length);
      setCombineDiagnostics(diagnostics);
      setSelectedSheetKey(pickDefaultCombinedSheet(sheets));
      setSearchQuery('');
      setColumnFilters({});
      setOpenFilterColIdx(null);
      setColumnSearch('');
      setPage(1);
      setSubTab('combine');
      const targetName = pickTargetStatusSheetName(sheets.map((s) => s.name)) ?? sheets[0].name;
      const targetSheet = sheets.find((s) => s.name === targetName) ?? sheets[0];
      onShowToast?.(
        `Processed ${inRangeFiles.length} file(s) across ${sheets.length} separate tab(s) · ${targetSheet.name}: ${targetSheet.rows.length.toLocaleString()} rows.`
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to process selected files.');
    } finally {
      setIsProcessing(false);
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
    const fresh = resetGlobalColumnFormats();
    setGlobalFormats(fresh);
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

  const formatExportToast = (label: string, exportedRows: number, duplicatesRemoved: number) =>
    duplicatesRemoved > 0
      ? `Exported ${label} (${exportedRows.toLocaleString()} unique rows; ${duplicatesRemoved.toLocaleString()} duplicates removed).`
      : `Exported ${label} (${exportedRows.toLocaleString()} unique rows).`;

  const handleExportActiveCsv = async (exportAll = false) => {
    if (!activeSheet || isExporting) return;
    setIsExporting(true);
    const subset = exportAll ? null : filteredRowIndices;
    setExportLabel(`Exporting ${activeSheet.name}.csv…`);
    try {
      const suffix = subset ? `${buildDateRangeSuffix()}_filtered` : buildDateRangeSuffix();
      const baseName = `${activeSheet.name}_${suffix}`;
      const res = await exportCombinedSheetCsv(activeSheet, baseName, globalFormats, subset);
      onShowToast?.(
        formatExportToast(`${activeSheet.name}.csv`, res.exportedRows, res.duplicatesRemoved)
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to export CSV.');
    } finally {
      setIsExporting(false);
      setExportLabel(null);
    }
  };

  const handleExportActiveXlsx = async (exportAll = false) => {
    if (!activeSheet || isExporting) return;
    setIsExporting(true);
    const subset = exportAll ? null : filteredRowIndices;
    setExportLabel(`Exporting ${activeSheet.name}.xlsx…`);
    try {
      const suffix = subset ? `${buildDateRangeSuffix()}_filtered` : buildDateRangeSuffix();
      const baseName = `${activeSheet.name}_${suffix}`;
      const rowMap = subset ? { [activeSheet.normalizedKey]: subset } : undefined;
      const res = await exportCombinedSheetsXlsx([activeSheet], baseName, globalFormats, rowMap);
      onShowToast?.(
        formatExportToast(`${activeSheet.name}.xlsx`, res.exportedRows, res.duplicatesRemoved)
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to export Excel.');
    } finally {
      setIsExporting(false);
      setExportLabel(null);
    }
  };

  const handleExportAllSheetsXlsx = async () => {
    if (combinedSheets.length === 0 || isExporting) return;
    setIsExporting(true);
    setExportLabel('Exporting all combined sheets (.xlsx)…');
    try {
      const baseName = `Telesales_Call_Details_Combined_${buildDateRangeSuffix()}`;
      const res = await exportCombinedSheetsXlsx(combinedSheets, baseName, globalFormats);
      onShowToast?.(
        formatExportToast(
          `all ${combinedSheets.length} sheets (.xlsx)`,
          res.exportedRows,
          res.duplicatesRemoved
        )
      );
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to export combined workbook.');
    } finally {
      setIsExporting(false);
      setExportLabel(null);
    }
  };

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
          {exportLabel && (
            <div className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-[#ecfdf5] border border-[#bbf7d0] text-[11px] font-semibold text-[#15803d]">
              <Loader2 className="h-3 w-3 animate-spin" />
              <span>{exportLabel}</span>
            </div>
          )}
          {combinedSheets.length > 0 && (
            <button
              type="button"
              disabled={isExporting}
              onClick={handleExportAllSheetsXlsx}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-[#15803d] hover:bg-[#166534] text-white text-xs font-semibold transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              <span>Combine All Sheets (.xlsx)</span>
            </button>
          )}
        </div>
      </div>

      {/* Inline Error Banner */}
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
          {/* Compact Single-Row Left-Aligned Controls Bar */}
          <section className="w-full rounded-xl border border-[#e2e8f0] bg-white px-3.5 py-2.5">
            <div className="flex flex-wrap items-center justify-start gap-2">
              <div className="flex items-center gap-1.5 min-w-0 flex-1 max-w-md">
                <label
                  htmlFor="ts-folder-path"
                  className="text-[11px] font-semibold text-[#475569] uppercase tracking-wider whitespace-nowrap shrink-0"
                >
                  Folder
                </label>
                <input
                  id="ts-folder-path"
                  type="text"
                  value={folderPathLabel}
                  onChange={(e) => setFolderPathLabel(e.target.value)}
                  placeholder="H:\My Drive\Python\Telesales_Lead\Output_All_File\"
                  className="flex-1 min-w-[180px] h-8 px-2.5 rounded-lg border border-[#cbd5e1] bg-white text-xs text-[#0f172a] placeholder:text-[#94a3b8] focus:outline-none focus:ring-2 focus:ring-[#15803d]/30 focus:border-[#15803d]"
                />
              </div>

              <button
                type="button"
                disabled={isProcessing}
                onClick={() => folderInputRef.current?.click()}
                className="h-8 px-2.5 rounded-lg border border-[#cbd5e1] bg-[#f8fafc] hover:bg-[#f1f5f9] text-xs font-semibold text-[#0f172a] inline-flex items-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
              >
                <FolderOpen className="h-3.5 w-3.5 text-[#15803d]" />
                <span>Browse Folder</span>
              </button>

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
                  value={startDate}
                  onChange={(e) => setStartDate(e.target.value)}
                  className="h-8 px-2 rounded-lg border border-[#cbd5e1] bg-white text-xs text-[#0f172a] font-mono tabular-nums focus:outline-none focus:ring-2 focus:ring-[#15803d]/30 focus:border-[#15803d]"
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
                  value={endDate}
                  onChange={(e) => setEndDate(e.target.value)}
                  className="h-8 px-2 rounded-lg border border-[#cbd5e1] bg-white text-xs text-[#0f172a] font-mono tabular-nums focus:outline-none focus:ring-2 focus:ring-[#15803d]/30 focus:border-[#15803d]"
                />
              </div>

              <button
                type="button"
                disabled={isProcessing || inRangeFiles.length === 0}
                onClick={handleProcess}
                className="h-8 px-3.5 rounded-lg bg-[#15803d] hover:bg-[#166534] text-white text-xs font-semibold inline-flex items-center justify-center gap-1.5 whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed transition-colors"
              >
                {isProcessing ? (
                  <>
                    <Loader2 className="h-3.5 w-3.5 animate-spin" />
                    <span>Processing…</span>
                  </>
                ) : (
                  <>
                    <Play className="h-3.5 w-3.5" />
                    <span>Process{inRangeFiles.length > 0 ? ` (${inRangeFiles.length})` : ''}</span>
                  </>
                )}
              </button>
            </div>

            {/* Progress Bar */}
            {isProcessing && processProgress && (
              <div className="mt-2.5 pt-2.5 border-t border-[#e2e8f0]">
                <div className="flex items-center justify-between text-xs mb-1">
                  <span className="font-medium text-[#0f172a] truncate">
                    {processProgress.phase}
                    {processProgress.totalFiles > 0 &&
                      ` (${processProgress.fileIndex}/${processProgress.totalFiles})`}
                  </span>
                  <span className="font-mono text-[11px] tabular-nums text-[#15803d] font-semibold">
                    {processProgress.rowsLoaded.toLocaleString()} rows · {processProgress.percent}%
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

          {/* Dry-Run File Discovery Summary (always shown once a folder/files are selected) */}
          {rawFiles.length > 0 && (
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
          )}

          {/* Filtered Matched Files Table (ONLY files strictly within Start Date–End Date, full-width) */}
          {rawFiles.length > 0 && inRangeFiles.length === 0 ? (
            <div className="w-full rounded-xl border border-[#fde68a] bg-[#fffbeb] px-4 py-3 text-xs font-medium text-[#92400e]">
              {discoverySummary.rangeError ? (
                <span>{discoverySummary.rangeError}. 0 files selected.</span>
              ) : (
                <span>
                  0 files matching{' '}
                  <span className="font-mono">
                    telesales_call_details_&lt;DD-MMM-YYYY&gt;.(csv|xlsx|xls)
                  </span>{' '}
                  found in {startDate || 'any'} to {endDate || 'any'}. All other files were skipped.
                </span>
              )}
            </div>
          ) : inRangeFiles.length > 0 ? (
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
                        const mismatch = st.combinedRowCount !== st.parsedRowCount;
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
                  Matched Files ({inRangeFiles.length})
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
                      <th className="px-4 py-2 whitespace-nowrap">Filename Date</th>
                      <th className="px-4 py-2 whitespace-nowrap">Type</th>
                      <th
                        className="px-4 py-2 whitespace-nowrap text-right"
                        title="Row count sourced strictly from Customer Status Wise Details"
                      >
                        Row Count
                      </th>
                      <th className="px-4 py-2 whitespace-nowrap text-right">Size</th>
                      <th className="px-4 py-2 whitespace-nowrap min-w-[160px]">Process</th>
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
                                <span className="font-mono tabular-nums">100%</span>
                              </span>
                            ) : fp.status === 'error' ? (
                              <span className="text-[11px] font-semibold text-[#dc2626]">
                                Failed
                              </span>
                            ) : fp.status === 'processing' ? (
                              <div className="flex items-center gap-2 min-w-[128px]">
                                <div className="flex-1 h-1.5 rounded-full bg-[#e2e8f0] overflow-hidden">
                                  <div
                                    className="h-full bg-[#15803d] transition-all duration-150"
                                    style={{ width: `${Math.max(8, fp.percent)}%` }}
                                  />
                                </div>
                                <span className="font-mono tabular-nums text-[10.5px] font-semibold text-[#15803d] w-8 text-right">
                                  {fp.percent}%
                                </span>
                              </div>
                            ) : (
                              <span className="text-[11px] text-[#64748b] font-mono tabular-nums">
                                0%
                              </span>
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
              {/* Shared Sheet Tabs Bar */}
              <div className="shrink-0 flex flex-wrap items-center justify-between gap-2 px-5 pt-2.5 pb-2 bg-[#f6f8fa] border-b border-[#e2e8f0]">
                <div className="flex flex-wrap gap-1.5">
                  {combinedSheets.map((s) => {
                    const isSelected = s.normalizedKey === activeSheet.normalizedKey;
                    return (
                      <button
                        key={s.normalizedKey}
                        type="button"
                        onClick={() => {
                          setSelectedSheetKey(s.normalizedKey);
                          setSearchQuery('');
                          setColumnFilters({});
                          setOpenFilterColIdx(null);
                          setPage(1);
                        }}
                        className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-semibold border transition-colors cursor-pointer whitespace-nowrap ${
                          isSelected
                            ? 'bg-[#0f172a] text-white border-[#0f172a]'
                            : 'bg-white text-[#334155] border-[#cbd5e1] hover:bg-[#f1f5f9]'
                        }`}
                      >
                        <FileSpreadsheet className="h-3.5 w-3.5 shrink-0" />
                        <span>{s.name}</span>
                        <span
                          className={`px-1.5 py-0.5 rounded text-[10px] font-mono tabular-nums ${
                            isSelected ? 'bg-white/20 text-white' : 'bg-[#f1f5f9] text-[#475569]'
                          }`}
                        >
                          {s.rows.length.toLocaleString()}
                        </span>
                        <span
                          className={`text-[10px] font-normal ${
                            isSelected ? 'text-white/75' : 'text-[#94a3b8]'
                          }`}
                        >
                          {s.sourceFileCount}/{processedFileCount}
                        </span>
                      </button>
                    );
                  })}
                </div>
                <div className="flex flex-wrap items-center gap-3 text-[11px] font-mono tabular-nums text-[#475569] whitespace-nowrap">
                  <span
                    title={`Raw rows: ${activeSheet.rawRowCount.toLocaleString()} · Skipped blank: ${activeSheet.skippedEmptyRows.toLocaleString()} · Parsed: ${activeSheet.parsedRowCount.toLocaleString()} · UI Rows: ${activeSheet.rows.length.toLocaleString()}`}
                  >
                    {activeSheet.name}: {activeSheet.rows.length.toLocaleString()} rows
                    {activeSheet.skippedEmptyRows > 0
                      ? ` (raw ${activeSheet.rawRowCount.toLocaleString()}, -${activeSheet.skippedEmptyRows.toLocaleString()} blank)`
                      : ''}
                  </span>
                  {activeSheet.sourceFiles.length > 0 && (
                    <span
                      title={activeSheet.sourceFiles
                        .map((sf) => `${sf.fileName} (${sf.dateLabel} · ${sf.rowsParsed} rows)`)
                        .join('\n')}
                    >
                      Matched Dates: {activeSheet.sourceFiles[0].dateLabel} –{' '}
                      {activeSheet.sourceFiles[activeSheet.sourceFiles.length - 1].dateLabel} (
                      {activeSheet.sourceFiles.length} file
                      {activeSheet.sourceFiles.length === 1 ? '' : 's'})
                    </span>
                  )}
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

                  <div className="relative">
                    <Search className="h-3.5 w-3.5 absolute left-2.5 top-1/2 -translate-y-1/2 text-[#94a3b8]" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => {
                        setSearchQuery(e.target.value);
                        setPage(1);
                      }}
                      placeholder={`Search ${activeSheet.name}…`}
                      className="h-8 w-52 pl-8 pr-7 rounded-lg border border-[#cbd5e1] bg-white text-xs text-[#0f172a] placeholder:text-[#94a3b8] focus:outline-none focus:ring-2 focus:ring-[#15803d]/30 focus:border-[#15803d]"
                    />
                    {searchQuery && (
                      <button
                        type="button"
                        onClick={() => {
                          setSearchQuery('');
                          setPage(1);
                        }}
                        className="absolute right-2 top-1/2 -translate-y-1/2 text-[#94a3b8] hover:text-[#475569] cursor-pointer"
                        aria-label="Clear search"
                      >
                        <X className="h-3.5 w-3.5" />
                      </button>
                    )}
                  </div>

                  <button
                    type="button"
                    onClick={() => {
                      setShowColumnFilters((v) => !v);
                      setOpenFilterColIdx(null);
                    }}
                    className={`h-8 px-2.5 rounded-lg border text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer transition-colors whitespace-nowrap ${
                      showColumnFilters || activeColumnFilterCount > 0
                        ? 'bg-[#ecfdf5] border-[#15803d] text-[#15803d]'
                        : 'bg-white border-[#cbd5e1] text-[#334155] hover:bg-[#f1f5f9]'
                    }`}
                  >
                    <Filter className="h-3.5 w-3.5" />
                    <span>
                      Filter{activeColumnFilterCount > 0 ? ` (${activeColumnFilterCount})` : ''}
                    </span>
                  </button>

                  {(activeColumnFilterCount > 0 || searchQuery) && (
                    <button
                      type="button"
                      onClick={() => {
                        setColumnFilters({});
                        setSearchQuery('');
                        setOpenFilterColIdx(null);
                        setPage(1);
                      }}
                      className="h-8 px-2.5 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-xs font-semibold text-[#475569] inline-flex items-center gap-1 cursor-pointer whitespace-nowrap"
                    >
                      <X className="h-3.5 w-3.5" />
                      <span>Clear Filter</span>
                    </button>
                  )}
                </div>

                <div className="flex items-center gap-2">
                  <button
                    type="button"
                    disabled={isExporting || (hasAnyRowFilter && totalFilteredRows === 0)}
                    onClick={() => void handleExportActiveCsv(false)}
                    title={
                      hasAnyRowFilter
                        ? 'Export filtered rows as CSV (duplicates automatically removed)'
                        : 'Automatically removes duplicate rows on export'
                    }
                    className="h-8 px-3 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-xs font-semibold text-[#0f172a] inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50 whitespace-nowrap"
                  >
                    <Download className="h-3.5 w-3.5 text-[#15803d]" />
                    <span>
                      {hasAnyRowFilter
                        ? `Export Filtered CSV (${totalFilteredRows.toLocaleString()})`
                        : 'Export CSV'}
                    </span>
                  </button>
                  <button
                    type="button"
                    disabled={isExporting || (hasAnyRowFilter && totalFilteredRows === 0)}
                    onClick={() => void handleExportActiveXlsx(false)}
                    title={
                      hasAnyRowFilter
                        ? 'Export filtered rows as Excel (.xlsx) with duplicates removed'
                        : 'Automatically removes duplicate rows on export'
                    }
                    className="h-8 px-3 rounded-lg bg-[#15803d] hover:bg-[#166534] text-white text-xs font-semibold inline-flex items-center gap-1.5 cursor-pointer disabled:opacity-50 whitespace-nowrap"
                  >
                    <Download className="h-3.5 w-3.5" />
                    <span>
                      {hasAnyRowFilter
                        ? `Export Filtered (.xlsx) (${totalFilteredRows.toLocaleString()})`
                        : 'Export Excel (.xlsx)'}
                    </span>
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
                    <table className="w-full text-xs text-left border-collapse">
                      <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0]">
                        <tr>
                          <th className="px-2.5 py-2 text-[11px] font-semibold text-[#64748b] border-r border-[#e2e8f0] whitespace-nowrap w-14">
                            #
                          </th>
                          {activeSheet.columns.map((col, idx) => {
                            const fmt = effectiveFormats[idx];
                            const isGlobal = Object.prototype.hasOwnProperty.call(
                              globalFormats,
                              col.normalizedKey
                            );
                            const overridden = isGlobal || col.overrideFormat !== null;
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
                                className={`relative px-3 py-1.5 border-r border-[#e2e8f0] whitespace-nowrap align-bottom ${
                                  hasColFilter ? 'bg-[#ecfdf5]' : ''
                                }`}
                              >
                                <div className="flex items-center justify-between gap-1.5">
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
                                <div
                                  className={`mt-0.5 text-[9px] font-mono font-semibold uppercase ${
                                    overridden ? 'text-[#15803d]' : 'text-[#94a3b8]'
                                  }`}
                                >
                                  {FORMAT_SHORT_LABEL[fmt]}
                                  {isGlobal ? ' (global)' : col.overrideFormat !== null ? ' *' : ''}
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
                        {showColumnFilters && (
                          <tr className="bg-[#f1f5f9] border-t border-[#e2e8f0]">
                            <th className="px-2.5 py-1 text-[10px] font-medium text-[#64748b] border-r border-[#e2e8f0]">
                              Filter
                            </th>
                            {activeSheet.columns.map((col, idx) => {
                              const selectedVals = columnFilters[idx] ?? [];
                              return (
                                <th
                                  key={`filter-row-${idx}`}
                                  className="px-2 py-1 border-r border-[#e2e8f0] font-normal"
                                >
                                  <div className="flex items-center gap-1">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        setOpenFilterColIdx(idx);
                                        setFilterPopoverSearch('');
                                      }}
                                      className={`w-full min-w-[84px] text-left rounded border px-1.5 py-0.5 text-[10.5px] truncate cursor-pointer ${
                                        selectedVals.length > 0
                                          ? 'border-[#15803d] bg-[#ecfdf5] text-[#14532d] font-semibold'
                                          : 'border-[#cbd5e1] bg-white text-[#64748b] hover:border-[#15803d]'
                                      }`}
                                    >
                                      {selectedVals.length === 0
                                        ? `All ${col.name}…`
                                        : selectedVals.length === 1
                                          ? selectedVals[0]
                                          : `${selectedVals.length} selected`}
                                    </button>
                                    {selectedVals.length > 0 && (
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
                                        className="rounded p-0.5 text-[#94a3b8] hover:text-[#0f172a] hover:bg-[#e2e8f0] cursor-pointer shrink-0"
                                        aria-label={`Clear ${col.name} filter`}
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
                          pageRows.map((row) => (
                            <tr key={row.rowNum} className="hover:bg-[#f8fafc]">
                              <td className="px-2.5 py-1.5 font-mono tabular-nums text-[11px] text-[#94a3b8] border-r border-[#f1f5f9] whitespace-nowrap">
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
                                    className={`px-3 py-1.5 border-r border-[#f1f5f9] whitespace-nowrap max-w-[260px] truncate ${
                                      fmt === 'int' || fmt === 'number' || fmt === 'currency'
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
                          ))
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
    </div>
  );
};
