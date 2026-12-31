import React from 'react';
import {
  AlertTriangle,
  Archive,
  Check,
  ChevronLeft,
  ChevronRight,
  ChevronsLeft,
  ChevronsRight,
  Download,
  Eye,
  FileSpreadsheet,
  FolderDown,
  Loader2,
  RefreshCw,
  X,
} from 'lucide-react';
import type {
  AllExportFileKey,
  AllExportPreviewData,
  AllExportProgressState,
  CustomerMappingSummaryStats,
  ExportFormat,
  RawZipExportStats,
  ReferenceFilesMetaMap,
} from '../types/schema';
import { formatProgressPct } from '../utils/formatters';

export interface AllExportFilesPanelProps {
  fileCount: number;
  referenceFiles: ReferenceFilesMetaMap;
  customerMappingStats: CustomerMappingSummaryStats | null;
  customerMappingStale: boolean;
  isBuildingCustomerMapping: boolean;
  activeExportKey: AllExportFileKey | null;
  queuedExportKeys?: AllExportFileKey[];
  allExportProgress?: AllExportProgressState | null;
  rowCounts?: Partial<Record<AllExportFileKey, number>>;
  totalCombinedRows?: number;
  rawZipStats?: RawZipExportStats | null;
  hasErrors?: boolean;
  blockingErrorCount?: number;
  activePreviewKey: AllExportFileKey | null;
  isLoadingPreview: boolean;
  previewData: AllExportPreviewData | null;
  error: string | null;
  onBuildCustomerMapping: () => void;
  onPreviewFile: (
    key: AllExportFileKey,
    opts?: { page?: number; pageSize?: number; sheetName?: string }
  ) => void;
  onClosePreview: () => void;
  onExportFile: (key: AllExportFileKey, format: ExportFormat) => void;
  onExportWorkbook: (name: 'all_output_data' | 'dnd') => void;
  onCancelExport?: () => void;
  onDismissError?: () => void;
}

type ExportFileFormatKind = 'csv' | 'xlsx' | 'zip';

interface ExportFileRowSpec {
  key: AllExportFileKey;
  title: string;
  fileName: string;
  columnsLabel: string;
  requiresCustomerMapping: boolean;
  supportedFormat: ExportFileFormatKind;
}

const EXPORT_FILE_SPECS: readonly ExportFileRowSpec[] = [
  {
    key: 'allDnd',
    title: 'All DND',
    fileName: 'all_dnd.csv',
    columnsLabel: 'MSISDN, Final DND Status',
    requiresCustomerMapping: true,
    supportedFormat: 'csv',
  },
  {
    key: 'dispositionWise',
    title: 'Disposition Wise',
    fileName: 'disposition_wise.csv',
    columnsLabel: 'Wrap-up (Unique), Count',
    requiresCustomerMapping: false,
    supportedFormat: 'csv',
  },
  {
    key: 'uniqueDisposition',
    title: 'Unique Disposition',
    fileName: 'unique_disposition.csv',
    columnsLabel: 'Wrap-up (Unique)',
    requiresCustomerMapping: false,
    supportedFormat: 'csv',
  },
  {
    key: 'outOfAreaNeverCallAgain',
    title: 'Out of Area & Never Call Again',
    fileName: 'Out_Of_Area_DNC.csv',
    columnsLabel: 'A:B Out of Area · C Blank · D:E Never Call Again',
    requiresCustomerMapping: false,
    supportedFormat: 'csv',
  },
  {
    key: 'allOutputData',
    title: 'All Output Data',
    fileName: 'all_output_data.xlsx',
    columnsLabel: '4 sheets: all_dnd, disposition_wise, unique_disposition, dnd',
    requiresCustomerMapping: true,
    supportedFormat: 'xlsx',
  },
  {
    key: 'customerStatusCsv',
    title: 'Shift Price Customer Status New (CSV)',
    fileName: 'customer_status_new.csv',
    columnsLabel: 'Full Customer Status output',
    requiresCustomerMapping: true,
    supportedFormat: 'csv',
  },
  {
    key: 'customerStatusExcel',
    title: 'Shift Price Customer Status New (Excel)',
    fileName: 'Shift Price Customer Status New.xlsx',
    columnsLabel: 'Full Customer Status output',
    requiresCustomerMapping: true,
    supportedFormat: 'xlsx',
  },
  {
    key: 'combinedRawZip',
    title: 'Combined Raw Data (ZIP)',
    fileName: 'all_call_raw_new.zip',
    columnsLabel: 'all_call_raw_new.csv · Universal Date → End',
    requiresCustomerMapping: false,
    supportedFormat: 'zip',
  },
] as const;

const EXPORT_FORMAT_BY_KEY = Object.fromEntries(
  EXPORT_FILE_SPECS.map((s) => [s.key, s.supportedFormat])
) as Record<AllExportFileKey, ExportFileFormatKind>;

const PRIORITY_ITEMS = [
  '1. KAM Tagged',
  '2. Metabase DND',
  '3. Manual Exclude',
  '4. Never Call Again',
  '5. Out of Area',
] as const;

export const AllExportFilesPanel: React.FC<AllExportFilesPanelProps> = ({
  fileCount,
  referenceFiles,
  customerMappingStats,
  customerMappingStale,
  isBuildingCustomerMapping,
  activeExportKey,
  queuedExportKeys = [],
  allExportProgress,
  rowCounts,
  totalCombinedRows = 0,
  rawZipStats,
  hasErrors = false,
  blockingErrorCount = 0,
  activePreviewKey,
  isLoadingPreview,
  previewData,
  error,
  onBuildCustomerMapping,
  onPreviewFile,
  onClosePreview,
  onExportFile,
  onExportWorkbook,
  onCancelExport,
  onDismissError,
}) => {
  const isAnyExporting = activeExportKey !== null;
  const queuedSet = React.useMemo(() => new Set(queuedExportKeys), [queuedExportKeys]);
  const hasCustomerMapping = Boolean(customerMappingStats && !customerMappingStale);

  const refStatus = [
    { label: 'KAM Tagged', loaded: Boolean(referenceFiles.kamTagged) },
    { label: 'Metabase DND', loaded: Boolean(referenceFiles.metabaseDnd) },
    { label: 'Manual Exclude', loaded: Boolean(referenceFiles.manualExclude) },
  ];

  const [selectedSheetName, setSelectedSheetName] = React.useState<string>('');
  const [previewPage, setPreviewPage] = React.useState<number>(1);
  const [previewPageSize, setPreviewPageSize] = React.useState<number>(200);

  React.useEffect(() => {
    if (previewData) {
      if (typeof previewData.page === 'number') setPreviewPage(previewData.page);
      if (typeof previewData.pageSize === 'number') setPreviewPageSize(previewData.pageSize);
    }
    if (previewData?.sheets && previewData.sheets.length > 0) {
      setSelectedSheetName((prev) =>
        previewData.sheets!.some((s) => s.sheetName === prev)
          ? prev
          : previewData.activeSheet || previewData.sheets![0].sheetName
      );
    } else {
      setSelectedSheetName('');
    }
  }, [previewData]);

  const activeSheetObj =
    previewData?.sheets && previewData.sheets.length > 0
      ? previewData.sheets.find((s) => s.sheetName === selectedSheetName) || previewData.sheets[0]
      : null;

  const displayHeaders = activeSheetObj ? activeSheetObj.headers : (previewData?.headers ?? []);
  const displayRows = activeSheetObj ? activeSheetObj.rows : (previewData?.rows ?? []);
  const displayTotalRows = activeSheetObj ? activeSheetObj.totalRows : (previewData?.totalRows ?? 0);
  const effectivePageSize = Math.max(1, previewPageSize || 200);
  const totalPreviewPages = Math.max(1, Math.ceil(displayTotalRows / effectivePageSize));
  const safePreviewPage = Math.min(Math.max(1, previewPage), totalPreviewPages);
  const rowRangeStart = displayTotalRows === 0 ? 0 : (safePreviewPage - 1) * effectivePageSize + 1;
  const rowRangeEnd = Math.min(safePreviewPage * effectivePageSize, displayTotalRows);

  const requestPreviewPage = (nextPage: number, nextSize = effectivePageSize, nextSheet?: string) => {
    const targetKey = previewData?.key ?? activePreviewKey;
    if (!targetKey) return;
    const clampedPage = Math.max(1, nextPage);
    setPreviewPage(clampedPage);
    setPreviewPageSize(nextSize);
    onPreviewFile(targetKey, {
      page: clampedPage,
      pageSize: nextSize,
      sheetName: nextSheet ?? (activeSheetObj ? activeSheetObj.sheetName : undefined),
    });
  };

  const showPreviewCard = isLoadingPreview || Boolean(previewData);

  const resolveRowCountDisplay = (spec: ExportFileRowSpec): string => {
    const direct = rowCounts?.[spec.key];
    if (typeof direct === 'number') return direct.toLocaleString();
    if (spec.key === 'combinedRawZip') {
      if (rawZipStats && rawZipStats.rowsAfterDedup > 0) {
        return rawZipStats.rowsAfterDedup.toLocaleString();
      }
      if (previewData && previewData.key === 'combinedRawZip' && previewData.totalRows > 0) {
        return previewData.totalRows.toLocaleString();
      }
      if (totalCombinedRows > 0) {
        return totalCombinedRows.toLocaleString();
      }
      if (customerMappingStats && customerMappingStats.totalDialed > 0) {
        return customerMappingStats.totalDialed.toLocaleString();
      }
    }
    if (previewData && previewData.key === spec.key) {
      if (spec.key === 'allOutputData' && previewData.sheets && previewData.sheets.length > 0) {
        return previewData.sheets[0].totalRows.toLocaleString();
      }
      return previewData.totalRows.toLocaleString();
    }
    if (
      (spec.key === 'customerStatusCsv' || spec.key === 'customerStatusExcel') &&
      customerMappingStats
    ) {
      return customerMappingStats.totalCustomers.toLocaleString();
    }
    return '—';
  };

  return (
    <div className="w-full h-full overflow-auto bg-[#f8fafc] px-4 py-3 space-y-3">
      {/* Compact Full-Width Export Table */}
      <section className="w-full rounded-lg border border-[#cbd5e1] bg-white overflow-hidden">
        <div className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2 border-b border-[#e2e8f0] bg-[#f8fafc]">
          <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 min-w-0">
            <FolderDown className="h-4 w-4 text-[#15803d] shrink-0" />
            <h2 className="text-xs sm:text-sm font-semibold text-[#0f172a] whitespace-nowrap">
              All Export Files
            </h2>
            <span className="text-[11px] font-mono tabular-nums text-[#64748b] whitespace-nowrap">
              · {EXPORT_FILE_SPECS.length} files
            </span>
            <span className="hidden sm:inline text-[#cbd5e1]">|</span>
            <span
              className={`inline-flex items-center gap-1 text-[11px] font-medium whitespace-nowrap ${
                hasCustomerMapping ? 'text-[#15803d]' : 'text-[#b45309]'
              }`}
            >
              {hasCustomerMapping ? (
                <Check className="h-3 w-3 shrink-0" />
              ) : (
                <AlertTriangle className="h-3 w-3 shrink-0" />
              )}
              Mapping:{' '}
              {hasCustomerMapping && customerMappingStats
                ? customerMappingStats.totalCustomers.toLocaleString()
                : isBuildingCustomerMapping
                  ? 'Building…'
                  : customerMappingStale
                    ? 'Needs refresh'
                    : 'Not built'}
            </span>
            {refStatus.map(({ label, loaded }) => (
              <span
                key={label}
                className={`hidden lg:inline-flex items-center gap-1 text-[11px] whitespace-nowrap ${
                  loaded ? 'text-[#15803d] font-medium' : 'text-[#94a3b8]'
                }`}
              >
                {loaded ? (
                  <Check className="h-3 w-3 shrink-0" />
                ) : (
                  <span className="h-1.5 w-1.5 rounded-full bg-[#cbd5e1]" />
                )}
                {label}
              </span>
            ))}
          </div>

          <div className="flex flex-wrap items-center gap-1.5">
            <button
              type="button"
              disabled={fileCount === 0 || isBuildingCustomerMapping || !hasCustomerMapping || isAnyExporting || hasErrors}
              title={hasErrors ? `Fix ${blockingErrorCount.toLocaleString()} errors before exporting` : undefined}
              onClick={() => onExportWorkbook('all_output_data')}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <FileSpreadsheet className="h-3 w-3" />
              <span>all_output_data.xlsx</span>
            </button>
            <button
              type="button"
              disabled={fileCount === 0 || isBuildingCustomerMapping || !hasCustomerMapping || isAnyExporting || hasErrors}
              title={hasErrors ? `Fix ${blockingErrorCount.toLocaleString()} errors before exporting` : undefined}
              onClick={() => onExportWorkbook('dnd')}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <FileSpreadsheet className="h-3 w-3" />
              <span>dnd.xlsx</span>
            </button>
            <button
              type="button"
              disabled={fileCount === 0 || isBuildingCustomerMapping || isAnyExporting}
              onClick={onBuildCustomerMapping}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] cursor-pointer whitespace-nowrap disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <RefreshCw
                className={`h-3 w-3 text-[#15803d] ${isBuildingCustomerMapping ? 'animate-spin' : ''}`}
              />
              <span>{isBuildingCustomerMapping ? 'Refreshing…' : 'Refresh Mapping'}</span>
            </button>
          </div>
        </div>

        {/* Single-line Priority Order Strip */}
        <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 px-3.5 py-1.5 border-b border-[#e2e8f0] bg-white text-[11px] text-[#475569]">
          <span className="font-semibold text-[#334155]">DND Priority:</span>
          {PRIORITY_ITEMS.map((item, idx) => (
            <React.Fragment key={item}>
              <span className="font-medium text-[#0f172a] whitespace-nowrap">{item}</span>
              {idx < PRIORITY_ITEMS.length - 1 && (
                <span className="text-[#94a3b8]">→</span>
              )}
            </React.Fragment>
          ))}
        </div>

        {/* Live Progress Strip with Cancel */}
        {isAnyExporting && allExportProgress && (
          <div className="px-3.5 py-2 border-b border-[#bbf7d0] bg-[#f0fdf4]">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1">
              <div className="flex items-center gap-2 min-w-0">
                <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d] shrink-0" />
                <span className="font-semibold text-[#0f172a] truncate">
                  {allExportProgress.phase || 'Preparing export…'}
                </span>
              </div>
              <div className="flex items-center gap-2.5 shrink-0">
                <span className="text-[11px] font-mono tabular-nums text-[#334155]">
                  {allExportProgress.totalRows !== undefined
                    ? `${(allExportProgress.rowsDone ?? 0).toLocaleString()} / ${allExportProgress.totalRows.toLocaleString()} rows`
                    : allExportProgress.rowsDone !== undefined
                      ? `${allExportProgress.rowsDone.toLocaleString()} rows`
                      : ''}
                  {queuedExportKeys.length > 0 ? ` · ${queuedExportKeys.length} queued` : ''}
                </span>
                <span className="text-xs font-mono font-bold tabular-nums text-[#15803d]">
                  {formatProgressPct(allExportProgress.percent)}
                </span>
                {onCancelExport && (
                  <button
                    type="button"
                    onClick={onCancelExport}
                    className="inline-flex items-center gap-1 rounded border border-[#fca5a5] bg-white hover:bg-[#fef2f2] px-2 py-0.5 text-[11px] font-semibold text-[#b91c1c] cursor-pointer"
                  >
                    <X className="h-3 w-3" />
                    <span>Cancel{queuedExportKeys.length > 0 ? ' All' : ''}</span>
                  </button>
                )}
              </div>
            </div>
            <div className="h-1.5 w-full rounded-full bg-[#dcfce7] overflow-hidden">
              <div
                className="h-full bg-[#15803d] transition-all duration-150 ease-out rounded-full"
                style={{ width: `${Math.min(100, Math.max(2, allExportProgress.percent ?? 0))}%` }}
              />
            </div>
          </div>
        )}

        {error && (
          <div
            role="alert"
            className="flex items-center justify-between gap-2 border-b border-[#fecaca] bg-[#fef2f2] px-3.5 py-2 text-xs text-[#991b1b]"
          >
            <div className="flex items-center gap-2 font-medium min-w-0">
              <AlertTriangle className="h-3.5 w-3.5 text-[#dc2626] shrink-0" />
              <span className="break-words">{error}</span>
            </div>
            {onDismissError && (
              <button
                type="button"
                onClick={onDismissError}
                className="rounded px-2 py-0.5 text-[11px] font-semibold text-[#b91c1c] hover:bg-[#fee2e2] cursor-pointer shrink-0"
              >
                Dismiss
              </button>
            )}
          </div>
        )}

        {/* Compact Full-Width 8-Column Table (Separated Excel & ZIP Columns) */}
        <div className="w-full overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead className="bg-[#f8fafc] border-b border-[#cbd5e1] text-[#475569] text-[11px] uppercase tracking-wide">
              <tr>
                <th className="px-3 py-2 font-semibold whitespace-nowrap">Export File / Source</th>
                <th className="px-3 py-2 font-semibold whitespace-nowrap">File Name</th>
                <th className="px-3 py-2 font-semibold whitespace-nowrap">Columns</th>
                <th className="w-24 px-3 py-2 font-semibold text-right whitespace-nowrap">Rows</th>
                <th className="w-[82px] px-2 py-2 font-semibold text-center whitespace-nowrap">Preview</th>
                <th className="w-[82px] px-2 py-2 font-semibold text-center whitespace-nowrap">CSV</th>
                <th className="w-[82px] px-2 py-2 font-semibold text-center whitespace-nowrap">Excel</th>
                <th className="w-[82px] px-2 py-2 font-semibold text-center whitespace-nowrap">ZIP</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#e2e8f0]">
              {EXPORT_FILE_SPECS.map((spec) => {
                const isThisExporting = activeExportKey === spec.key;
                const isThisQueued = queuedSet.has(spec.key);
                const isThisPreviewActive = activePreviewKey === spec.key;
                const isThisPreviewLoading = isLoadingPreview && activePreviewKey === spec.key;
                const missingCm = spec.requiresCustomerMapping && !customerMappingStats;
                const previewDisabled =
                  fileCount === 0 || isAnyExporting || isBuildingCustomerMapping || missingCm;
                const exportDisabled =
                  fileCount === 0 || isBuildingCustomerMapping || missingCm || isThisExporting || isThisQueued || hasErrors;
                const IconComp = spec.supportedFormat === 'zip' ? Archive : FileSpreadsheet;

                return (
                  <tr
                    key={spec.key}
                    className={`transition-colors ${
                      isThisPreviewActive ? 'bg-[#f0fdf4]/70' : 'hover:bg-[#f8fafc]'
                    }`}
                  >
                    <td className="px-3 py-2 whitespace-nowrap">
                      <div className="flex items-center gap-1.5 min-w-0">
                        <IconComp
                          className={`h-3.5 w-3.5 shrink-0 ${
                            spec.supportedFormat === 'zip' ? 'text-[#0f766e]' : 'text-[#15803d]'
                          }`}
                        />
                        <span className="font-semibold text-[#0f172a]">{spec.title}</span>
                      </div>
                    </td>
                    <td className="px-3 py-2 font-mono text-[11px] text-[#475569] whitespace-nowrap">
                      <span>{spec.fileName}</span>
                      {missingCm && (
                        <span className="ml-1.5 text-[10px] font-sans font-medium text-[#b45309]">
                          (Build mapping first)
                        </span>
                      )}
                      {spec.key === 'combinedRawZip' && rawZipStats && (
                        <span
                          className={`ml-1.5 text-[10px] font-sans font-semibold ${
                            rawZipStats.sourceFileCount < rawZipStats.expectedFileCount
                              ? 'text-[#dc2626]'
                              : 'text-[#0f766e]'
                          }`}
                        >
                          ({rawZipStats.sourceFileCount}/{rawZipStats.expectedFileCount} files ·{' '}
                          {rawZipStats.rowsBeforeDedup.toLocaleString()} →{' '}
                          {rawZipStats.rowsAfterDedup.toLocaleString()})
                        </span>
                      )}
                    </td>
                    <td className="px-3 py-2 text-[11px] text-[#334155] whitespace-nowrap">
                      {spec.columnsLabel}
                    </td>
                    <td className="px-3 py-2 text-right font-mono text-[11px] tabular-nums text-[#0f172a] whitespace-nowrap">
                      {resolveRowCountDisplay(spec)}
                    </td>
                    <td className="px-2 py-1.5 text-center whitespace-nowrap">
                      <button
                        type="button"
                        disabled={previewDisabled || isLoadingPreview}
                        onClick={() => onPreviewFile(spec.key)}
                        className={`inline-flex w-[74px] items-center justify-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border transition-colors cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed ${
                          isThisPreviewActive
                            ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d]'
                            : 'border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a]'
                        }`}
                      >
                        {isThisPreviewLoading ? (
                          <Loader2 className="h-3 w-3 animate-spin text-[#15803d]" />
                        ) : (
                          <Eye className="h-3 w-3 text-[#15803d]" />
                        )}
                        <span>Preview</span>
                      </button>
                    </td>
                    <td className="px-2 py-1.5 text-center whitespace-nowrap">
                      {spec.supportedFormat === 'csv' ? (
                        <button
                          type="button"
                          disabled={exportDisabled}
                          onClick={() => onExportFile(spec.key, 'csv')}
                          className="inline-flex w-[74px] items-center justify-center gap-1 px-2 py-1 text-[11px] font-semibold rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed"
                        >
                          {isThisExporting ? (
                            <Loader2 className="h-3 w-3 animate-spin text-[#15803d]" />
                          ) : !isThisQueued ? (
                            <Download className="h-3 w-3 text-[#15803d]" />
                          ) : null}
                          <span>{isThisQueued ? 'Queued' : 'CSV'}</span>
                        </button>
                      ) : (
                        <span className="text-[11px] text-[#cbd5e1]">—</span>
                      )}
                    </td>
                    <td className="px-2 py-1.5 text-center whitespace-nowrap">
                      {spec.supportedFormat === 'xlsx' ? (
                        <button
                          type="button"
                          disabled={exportDisabled}
                          onClick={() =>
                            spec.key === 'allOutputData'
                              ? onExportFile(spec.key, 'xlsx')
                              : onExportFile(spec.key, 'xlsx')
                          }
                          className="inline-flex w-[74px] items-center justify-center gap-1 px-2 py-1 text-[11px] font-semibold rounded bg-[#15803d] hover:bg-[#166534] text-white transition-colors cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed"
                        >
                          {isThisExporting ? (
                            <Loader2 className="h-3 w-3 animate-spin" />
                          ) : !isThisQueued ? (
                            <Download className="h-3 w-3" />
                          ) : null}
                          <span>{isThisQueued ? 'Queued' : 'Excel'}</span>
                        </button>
                      ) : (
                        <span className="text-[11px] text-[#cbd5e1]">—</span>
                      )}
                    </td>
                    <td className="px-2 py-1.5 text-center whitespace-nowrap">
                      {spec.supportedFormat === 'zip' ? (
                        <button
                          type="button"
                          disabled={exportDisabled}
                          onClick={() => onExportFile(spec.key, 'csv')}
                          className="inline-flex w-[74px] items-center justify-center gap-1 px-2 py-1 text-[11px] font-semibold rounded bg-[#0f766e] hover:bg-[#115e59] text-white transition-colors cursor-pointer disabled:opacity-55 disabled:cursor-not-allowed"
                        >
                          {isThisExporting ? (
                            <Loader2 className="h-3 w-3 animate-spin" />
                          ) : !isThisQueued ? (
                            <Download className="h-3 w-3" />
                          ) : null}
                          <span>{isThisQueued ? 'Queued' : 'ZIP'}</span>
                        </button>
                      ) : (
                        <span className="text-[11px] text-[#cbd5e1]">—</span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </section>

      {/* Inline Preview Section */}
      {showPreviewCard && (
        <section className="w-full rounded-lg border border-[#cbd5e1] bg-white overflow-hidden flex flex-col max-h-[500px]">
          <div className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0">
            <div className="flex items-center gap-2 min-w-0">
              <Eye className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
              <span className="text-xs font-semibold text-[#0f172a] truncate">
                {previewData ? `Preview: ${previewData.title}` : 'Loading preview…'}
              </span>
              {previewData && (
                <span className="text-[11px] font-mono tabular-nums text-[#64748b] whitespace-nowrap">
                  ·{' '}
                  {displayTotalRows === 0
                    ? '0 rows'
                    : `Showing ${rowRangeStart.toLocaleString()}–${rowRangeEnd.toLocaleString()} of ${displayTotalRows.toLocaleString()} rows`}
                </span>
              )}
            </div>

            <div className="flex items-center gap-1.5 shrink-0">
              {previewData && (() => {
                const previewFmt = EXPORT_FORMAT_BY_KEY[previewData.key] ?? 'csv';
                if (previewFmt === 'csv') {
                  return (
                    <button
                      type="button"
                      disabled={isAnyExporting || isBuildingCustomerMapping || hasErrors}
                      title={hasErrors ? `Fix ${blockingErrorCount.toLocaleString()} errors before exporting` : undefined}
                      onClick={() => onExportFile(previewData.key, 'csv')}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                    >
                      <Download className="h-3 w-3 text-[#15803d]" />
                      <span>Download CSV</span>
                    </button>
                  );
                }
                if (previewFmt === 'zip') {
                  return (
                    <button
                      type="button"
                      disabled={isAnyExporting || isBuildingCustomerMapping || hasErrors}
                      title={hasErrors ? `Fix ${blockingErrorCount.toLocaleString()} errors before exporting` : undefined}
                      onClick={() => onExportFile(previewData.key, 'csv')}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded bg-[#0f766e] hover:bg-[#115e59] text-white cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                    >
                      <Download className="h-3 w-3" />
                      <span>Download ZIP</span>
                    </button>
                  );
                }
                return (
                  <button
                    type="button"
                    disabled={isAnyExporting || isBuildingCustomerMapping || hasErrors}
                    title={hasErrors ? `Fix ${blockingErrorCount.toLocaleString()} errors before exporting` : undefined}
                    onClick={() =>
                      previewData.key === 'allOutputData'
                        ? onExportFile(previewData.key, 'xlsx')
                        : onExportFile(previewData.key, 'xlsx')
                    }
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                  >
                    <Download className="h-3 w-3" />
                    <span>Download Excel</span>
                  </button>
                );
              })()}
              <button
                type="button"
                onClick={onClosePreview}
                aria-label="Close preview"
                className="inline-flex items-center gap-1 rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-2 py-1 text-[11px] font-semibold text-[#475569] cursor-pointer"
              >
                <X className="h-3 w-3" />
                <span>Close</span>
              </button>
            </div>
          </div>

          {/* Combined Raw Data Date Range & File Verification Bar */}
          {previewData?.key === 'combinedRawZip' && (
            <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5 px-3.5 py-2 border-b border-[#e2e8f0] bg-[#f0fdfa] text-[11px] shrink-0">
              <div className="flex items-center gap-1.5">
                <span className="font-semibold text-[#115e59]">Min Universal Date Time:</span>
                <span className="font-mono font-bold tabular-nums text-[#0f172a]">
                  {previewData.minDateTime ?? rawZipStats?.minDateTime ?? '—'}
                </span>
              </div>
              <div className="flex items-center gap-1.5">
                <span className="font-semibold text-[#115e59]">Max Universal Date Time:</span>
                <span className="font-mono font-bold tabular-nums text-[#0f172a]">
                  {previewData.maxDateTime ?? rawZipStats?.maxDateTime ?? '—'}
                </span>
              </div>
              {(previewData.sourceFileCount !== undefined || rawZipStats) && (
                <div className="flex items-center gap-1.5">
                  <span className="font-semibold text-[#115e59]">Source Files:</span>
                  <span className="font-mono font-bold tabular-nums text-[#0f172a]">
                    {(previewData.sourceFileCount ?? rawZipStats?.sourceFileCount ?? 0).toLocaleString()}
                    {' / '}
                    {(previewData.expectedFileCount ?? rawZipStats?.expectedFileCount ?? fileCount).toLocaleString()}
                  </span>
                </div>
              )}
              {(previewData.rowsBeforeDedup !== undefined || rawZipStats) && (
                <div className="flex items-center gap-1.5">
                  <span className="font-semibold text-[#115e59]">Before → After Dedup:</span>
                  <span className="font-mono font-bold tabular-nums text-[#0f172a]">
                    {(previewData.rowsBeforeDedup ?? rawZipStats?.rowsBeforeDedup ?? 0).toLocaleString()}
                    {' → '}
                    {(rawZipStats?.rowsAfterDedup ?? previewData.totalRows).toLocaleString()}
                  </span>
                  {(previewData.duplicatesRemoved ?? rawZipStats?.duplicatesRemoved ?? 0) > 0 && (
                    <span className="font-mono text-[#0369a1] tabular-nums">
                      ({(previewData.duplicatesRemoved ?? rawZipStats?.duplicatesRemoved ?? 0).toLocaleString()} dupes)
                    </span>
                  )}
                </div>
              )}
            </div>
          )}

          {/* Multi-Sheet Tab Switcher for all_output_data.xlsx */}
          {previewData?.sheets && previewData.sheets.length > 0 && (
            <div className="flex items-center gap-1 px-3.5 py-1 border-b border-[#e2e8f0] bg-white shrink-0 overflow-x-auto">
              {previewData.sheets.map((sheet) => {
                const isActive = sheet.sheetName === (activeSheetObj?.sheetName ?? '');
                return (
                  <button
                    key={sheet.sheetName}
                    type="button"
                    onClick={() => {
                      setSelectedSheetName(sheet.sheetName);
                      requestPreviewPage(1, effectivePageSize, sheet.sheetName);
                    }}
                    className={`inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold rounded-t border-b-2 transition-colors cursor-pointer whitespace-nowrap ${
                      isActive
                        ? 'border-[#15803d] bg-[#f0fdf4] text-[#15803d]'
                        : 'border-transparent text-[#64748b] hover:text-[#0f172a] hover:bg-[#f8fafc]'
                    }`}
                  >
                    <span>{sheet.sheetName}</span>
                    <span className="font-mono text-[10px] opacity-75">
                      ({sheet.totalRows.toLocaleString()})
                    </span>
                  </button>
                );
              })}
            </div>
          )}

          {isLoadingPreview ? (
            <div className="py-10 flex flex-col items-center justify-center gap-2 text-xs text-[#64748b]">
              <Loader2 className="h-5 w-5 animate-spin text-[#15803d]" />
              <span>Preparing preview rows…</span>
            </div>
          ) : previewData && displayRows.length === 0 ? (
            <div className="py-8 text-center text-xs text-[#64748b]">
              No matching rows found for this export.
            </div>
          ) : previewData ? (
            <div className="overflow-auto flex-1 min-h-0">
              <table className="w-max min-w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569] text-[11px]">
                  <tr>
                    <th className="w-10 px-2.5 py-1.5 font-semibold text-right border-r border-[#e2e8f0] text-[#94a3b8]">
                      #
                    </th>
                    {displayHeaders.map((header, colIdx) => (
                      <th
                        key={`${header}-${colIdx}`}
                        className={`px-2.5 py-1.5 font-semibold whitespace-nowrap border-r border-[#f1f5f9] last:border-r-0 ${
                          header === '' ? 'w-6 bg-[#f1f5f9]' : ''
                        }`}
                      >
                        {header || ''}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#f1f5f9]">
                  {displayRows.map((row, rowIdx) => (
                    <tr key={rowIdx} className="hover:bg-[#f8fafc]">
                      <td className="px-2.5 py-1 text-right font-mono text-[11px] tabular-nums text-[#94a3b8] border-r border-[#f1f5f9]">
                        {((safePreviewPage - 1) * effectivePageSize + rowIdx + 1).toLocaleString()}
                      </td>
                      {displayHeaders.map((header, colIdx) => (
                        <td
                          key={colIdx}
                          className={`px-2.5 py-1 whitespace-nowrap border-r border-[#f8fafc] last:border-r-0 font-mono text-[11px] text-[#0f172a] ${
                            header === '' ? 'bg-[#f8fafc]' : ''
                          }`}
                        >
                          {row[colIdx] ?? ''}
                        </td>
                      ))}
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : null}

          {/* Full Dataset Pagination Footer */}
          {previewData && (
            <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#e2e8f0] bg-[#f8fafc] px-3.5 py-2 text-[11px] text-[#475569] shrink-0">
              <span className="font-mono tabular-nums">
                {displayTotalRows === 0
                  ? '0 rows'
                  : `Showing ${rowRangeStart.toLocaleString()}–${rowRangeEnd.toLocaleString()} of ${displayTotalRows.toLocaleString()} rows`}
              </span>
              <div className="flex flex-wrap items-center gap-2">
                <select
                  aria-label="Rows per page"
                  value={effectivePageSize}
                  onChange={(e) => {
                    const nextSize = Number(e.target.value);
                    requestPreviewPage(1, nextSize);
                  }}
                  className="rounded border border-[#cbd5e1] bg-white px-2 py-1 font-mono text-[11px] text-[#0f172a] cursor-pointer"
                >
                  <option value={5}>5 / page</option>
                  <option value={50}>50 / page</option>
                  <option value={100}>100 / page</option>
                  <option value={200}>200 / page</option>
                </select>

                <div className="inline-flex items-center gap-1">
                  <button
                    type="button"
                    disabled={safePreviewPage <= 1 || isLoadingPreview}
                    onClick={() => requestPreviewPage(1)}
                    aria-label="First page"
                    className="rounded border border-[#cbd5e1] bg-white p-1 text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronsLeft className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={safePreviewPage <= 1 || isLoadingPreview}
                    onClick={() => requestPreviewPage(safePreviewPage - 1)}
                    aria-label="Previous page"
                    className="rounded border border-[#cbd5e1] bg-white p-1 text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronLeft className="h-3.5 w-3.5" />
                  </button>

                  {(() => {
                    const nums: number[] = [];
                    const s = Math.max(1, safePreviewPage - 2);
                    const e = Math.min(totalPreviewPages, safePreviewPage + 2);
                    for (let p = s; p <= e; p++) nums.push(p);
                    return (
                      <>
                        {s > 1 && <span className="px-1 text-[#94a3b8]">…</span>}
                        {nums.map((p) => (
                          <button
                            key={p}
                            type="button"
                            disabled={isLoadingPreview}
                            onClick={() => requestPreviewPage(p)}
                            className={`min-w-[24px] rounded border px-1.5 py-0.5 font-mono text-[11px] tabular-nums cursor-pointer ${
                              p === safePreviewPage
                                ? 'border-[#15803d] bg-[#15803d] font-bold text-white'
                                : 'border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f1f5f9]'
                            }`}
                          >
                            {p.toLocaleString()}
                          </button>
                        ))}
                        {e < totalPreviewPages && <span className="px-1 text-[#94a3b8]">…</span>}
                      </>
                    );
                  })()}

                  <button
                    type="button"
                    disabled={safePreviewPage >= totalPreviewPages || isLoadingPreview}
                    onClick={() => requestPreviewPage(safePreviewPage + 1)}
                    aria-label="Next page"
                    className="rounded border border-[#cbd5e1] bg-white p-1 text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronRight className="h-3.5 w-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={safePreviewPage >= totalPreviewPages || isLoadingPreview}
                    onClick={() => requestPreviewPage(totalPreviewPages)}
                    aria-label="Last page"
                    className="rounded border border-[#cbd5e1] bg-white p-1 text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  >
                    <ChevronsRight className="h-3.5 w-3.5" />
                  </button>

                  <span className="ml-1 font-mono text-[11px] tabular-nums text-[#64748b] whitespace-nowrap">
                    Page {safePreviewPage.toLocaleString()} / {totalPreviewPages.toLocaleString()}
                  </span>
                </div>
              </div>
            </div>
          )}
        </section>
      )}
    </div>
  );
};
