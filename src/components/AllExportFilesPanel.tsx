import React from 'react';
import {
  AlertTriangle,
  Check,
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
  CustomerMappingSummaryStats,
  ExportFormat,
  ReferenceFilesMetaMap,
} from '../types/schema';

export interface AllExportFilesPanelProps {
  fileCount: number;
  referenceFiles: ReferenceFilesMetaMap;
  customerMappingStats: CustomerMappingSummaryStats | null;
  customerMappingStale: boolean;
  isBuildingCustomerMapping: boolean;
  activeExportKey: AllExportFileKey | null;
  activePreviewKey: AllExportFileKey | null;
  isLoadingPreview: boolean;
  previewData: AllExportPreviewData | null;
  error: string | null;
  onBuildCustomerMapping: () => void;
  onPreviewFile: (key: AllExportFileKey) => void;
  onClosePreview: () => void;
  onExportFile: (key: AllExportFileKey, format: ExportFormat) => void;
  onExportWorkbook: (name: 'all_output_data' | 'dnd') => void;
  onDismissError?: () => void;
}

type ExportFileFormatKind = 'csv' | 'xlsx' | 'zip';

interface ExportFileRowSpec {
  key: AllExportFileKey;
  title: string;
  fileBaseName: string;
  columnsLabel: string;
  requiresCustomerMapping: boolean;
  supportedFormat: ExportFileFormatKind;
}

const EXPORT_FILE_SPECS: readonly ExportFileRowSpec[] = [
  {
    key: 'allDnd',
    title: 'All DND',
    fileBaseName: 'all_dnd',
    columnsLabel: 'MSISDN, Final DND Status',
    requiresCustomerMapping: true,
    supportedFormat: 'csv',
  },
  {
    key: 'dispositionWise',
    title: 'Disposition Wise',
    fileBaseName: 'disposition_wise',
    columnsLabel: 'Wrap-up (Unique), Count',
    requiresCustomerMapping: false,
    supportedFormat: 'csv',
  },
  {
    key: 'uniqueDisposition',
    title: 'Unique Disposition',
    fileBaseName: 'unique_disposition',
    columnsLabel: 'Wrap-up (Unique)',
    requiresCustomerMapping: false,
    supportedFormat: 'csv',
  },
  {
    key: 'outOfAreaNeverCallAgain',
    title: 'Out of Area & Never Call Again',
    fileBaseName: 'out_of_area',
    columnsLabel: 'A:B Out of Area · C Blank · D:E Never Call Again',
    requiresCustomerMapping: false,
    supportedFormat: 'csv',
  },
  {
    key: 'allOutputData',
    title: 'all_output_data.xlsx',
    fileBaseName: 'all_output_data.xlsx',
    columnsLabel: 'Sheets: all_dnd, disposition_wise, unique_disposition, dnd',
    requiresCustomerMapping: true,
    supportedFormat: 'xlsx',
  },
  {
    key: 'customerStatusCsv',
    title: 'Shift Price Customer Status New (CSV)',
    fileBaseName: 'customer_status_new.csv',
    columnsLabel: 'Full Customer Status output (CSV)',
    requiresCustomerMapping: true,
    supportedFormat: 'csv',
  },
  {
    key: 'customerStatusExcel',
    title: 'Shift Price Customer Status New (Excel)',
    fileBaseName: 'Shift Price Customer Status New.xlsx',
    columnsLabel: 'Full Customer Status output (Excel)',
    requiresCustomerMapping: true,
    supportedFormat: 'xlsx',
  },
  {
    key: 'combinedRawZip',
    title: 'Combined Raw Data (ZIP)',
    fileBaseName: 'all_call_raw_new.zip',
    columnsLabel: 'all_call_raw_new.csv · Universal Date → End (no Source File)',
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
  activePreviewKey,
  isLoadingPreview,
  previewData,
  error,
  onBuildCustomerMapping,
  onPreviewFile,
  onClosePreview,
  onExportFile,
  onExportWorkbook,
  onDismissError,
}) => {
  const isAnyExporting = activeExportKey !== null;
  const hasCustomerMapping = Boolean(customerMappingStats && !customerMappingStale);

  const refStatus = [
    { label: 'KAM Tagged', loaded: Boolean(referenceFiles.kamTagged) },
    { label: 'Metabase DND', loaded: Boolean(referenceFiles.metabaseDnd) },
    { label: 'Manual Exclude', loaded: Boolean(referenceFiles.manualExclude) },
  ];

  const [selectedSheetName, setSelectedSheetName] = React.useState<string>('');

  React.useEffect(() => {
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
  const displayTruncated = activeSheetObj
    ? activeSheetObj.totalRows > activeSheetObj.rows.length
    : Boolean(previewData?.truncated);

  const showPreviewCard = isLoadingPreview || Boolean(previewData);

  return (
    <div className="w-full h-full overflow-auto bg-[#f8fafc] px-6 py-4 space-y-4">
      {/* Compact Header & Export Table */}
      <section className="rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
        <div className="flex flex-wrap items-center justify-between gap-3 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
          <div className="flex flex-wrap items-center gap-x-2.5 gap-y-1 min-w-0">
            <FolderDown className="h-4 w-4 text-[#15803d] shrink-0" />
            <h2 className="text-xs sm:text-sm font-semibold text-[#0f172a] whitespace-nowrap">
              All Export Files
            </h2>
            <span className="text-xs font-mono tabular-nums text-[#64748b] whitespace-nowrap">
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
              Customer Mapping:{' '}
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
                className={`hidden md:inline-flex items-center gap-1 text-[11px] whitespace-nowrap ${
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

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              disabled={fileCount === 0 || isBuildingCustomerMapping || !hasCustomerMapping}
              onClick={() => onExportWorkbook('all_output_data')}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <FileSpreadsheet className="h-3 w-3" />
              <span>all_output_data.xlsx</span>
            </button>
            <button
              type="button"
              disabled={fileCount === 0 || isBuildingCustomerMapping || !hasCustomerMapping}
              onClick={() => onExportWorkbook('dnd')}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <FileSpreadsheet className="h-3 w-3" />
              <span>dnd.xlsx</span>
            </button>
            <button
              type="button"
              disabled={fileCount === 0 || isBuildingCustomerMapping || isAnyExporting}
              onClick={onBuildCustomerMapping}
              className="inline-flex items-center gap-1.5 px-2.5 py-1 text-xs font-semibold rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] cursor-pointer whitespace-nowrap disabled:opacity-50 disabled:cursor-not-allowed"
            >
              <RefreshCw
                className={`h-3 w-3 text-[#15803d] ${isBuildingCustomerMapping ? 'animate-spin' : ''}`}
              />
              <span>{isBuildingCustomerMapping ? 'Refreshing…' : 'Refresh Mapping'}</span>
            </button>
          </div>
        </div>

        {/* Single-line Priority Order Strip */}
        <div className="flex flex-wrap items-center gap-x-2 gap-y-1 px-4 py-2 border-b border-[#f1f5f9] bg-white text-[11px] text-[#475569]">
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

        {error && (
          <div
            role="alert"
            className="flex items-center justify-between gap-2 border-b border-[#fecaca] bg-[#fef2f2] px-4 py-2 text-xs text-[#991b1b]"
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

        {/* Scannable 4-File Table */}
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead className="bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[11px] uppercase tracking-wider">
              <tr>
                <th className="w-10 px-4 py-2 font-semibold text-right">#</th>
                <th className="px-4 py-2 font-semibold">Export File</th>
                <th className="px-4 py-2 font-semibold">Columns</th>
                <th className="px-4 py-2 font-semibold text-right">
                  <div className="ml-auto grid grid-cols-[88px_128px_132px] items-center gap-1.5 text-center">
                    <span>Preview</span>
                    <span>CSV</span>
                    <span>Excel / ZIP</span>
                  </div>
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#f1f5f9]">
              {EXPORT_FILE_SPECS.map((spec, idx) => {
                const isThisExporting = activeExportKey === spec.key;
                const isThisPreviewActive = activePreviewKey === spec.key;
                const isThisPreviewLoading = isLoadingPreview && activePreviewKey === spec.key;
                const missingCm = spec.requiresCustomerMapping && !customerMappingStats;
                const actionDisabled =
                  fileCount === 0 || isAnyExporting || isBuildingCustomerMapping || missingCm;

                return (
                  <tr
                    key={spec.key}
                    className={`transition-colors ${
                      isThisPreviewActive ? 'bg-[#f0fdf4]/70' : 'hover:bg-[#f8fafc]'
                    }`}
                  >
                    <td className="px-4 py-2.5 text-right font-mono text-[11px] tabular-nums text-[#64748b]">
                      {idx + 1}
                    </td>
                    <td className="px-4 py-2.5 min-w-[210px]">
                      <div className="flex items-center gap-2 min-w-0">
                        <FileSpreadsheet className="h-4 w-4 text-[#15803d] shrink-0" />
                        <div className="min-w-0">
                          <div className="font-semibold text-[#0f172a] truncate">
                            {spec.title}
                          </div>
                          <div className="text-[11px] font-mono text-[#64748b] truncate">
                            {spec.fileBaseName}
                            {missingCm ? ' · Build Customer Mapping first' : ''}
                          </div>
                        </div>
                      </div>
                    </td>
                    <td className="px-4 py-2.5 font-mono text-[11px] text-[#334155]">
                      {spec.columnsLabel}
                    </td>
                    <td className="px-4 py-2.5">
                      <div className="ml-auto grid grid-cols-[88px_128px_132px] items-center gap-1.5 whitespace-nowrap">
                        <button
                          type="button"
                          disabled={actionDisabled || isLoadingPreview}
                          onClick={() => onPreviewFile(spec.key)}
                          className={`inline-flex w-full items-center justify-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md border transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed ${
                            isThisPreviewActive
                              ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d]'
                              : 'border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a]'
                          }`}
                        >
                          {isThisPreviewLoading ? (
                            <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d]" />
                          ) : (
                            <Eye className="h-3.5 w-3.5 text-[#15803d]" />
                          )}
                          <span>Preview</span>
                        </button>

                        {spec.supportedFormat === 'csv' ? (
                          <button
                            type="button"
                            disabled={actionDisabled}
                            onClick={() => onExportFile(spec.key, 'csv')}
                            className="inline-flex w-full items-center justify-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                          >
                            {isThisExporting ? (
                              <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d]" />
                            ) : (
                              <Download className="h-3.5 w-3.5 text-[#15803d]" />
                            )}
                            <span>Download CSV</span>
                          </button>
                        ) : (
                          <span aria-hidden="true" />
                        )}

                        {spec.supportedFormat === 'xlsx' ? (
                          <button
                            type="button"
                            disabled={actionDisabled}
                            onClick={() =>
                              spec.key === 'allOutputData'
                                ? onExportWorkbook('all_output_data')
                                : onExportFile(spec.key, 'xlsx')
                            }
                            className="inline-flex w-full items-center justify-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                          >
                            {isThisExporting ? (
                              <Loader2 className="h-3.5 w-3.5 animate-spin" />
                            ) : (
                              <Download className="h-3.5 w-3.5" />
                            )}
                            <span>Download Excel</span>
                          </button>
                        ) : spec.supportedFormat === 'zip' ? (
                          <button
                            type="button"
                            disabled={actionDisabled}
                            onClick={() => onExportFile(spec.key, 'csv')}
                            className="inline-flex w-full items-center justify-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md bg-[#0f766e] hover:bg-[#115e59] text-white transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                          >
                            {isThisExporting ? (
                              <Loader2 className="h-3.5 w-3.5 animate-spin" />
                            ) : (
                              <Download className="h-3.5 w-3.5" />
                            )}
                            <span>Download ZIP</span>
                          </button>
                        ) : (
                          <span aria-hidden="true" />
                        )}
                      </div>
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
        <section className="rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs flex flex-col max-h-[520px]">
          <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0">
            <div className="flex items-center gap-2 min-w-0">
              <Eye className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
              <span className="text-xs font-semibold text-[#0f172a] truncate">
                {previewData
                  ? `Preview: ${previewData.title}`
                  : 'Loading preview…'}
              </span>
              {previewData && (
                <span className="text-[11px] font-mono tabular-nums text-[#64748b] whitespace-nowrap">
                  ·{' '}
                  {displayTruncated
                    ? `First ${displayRows.length.toLocaleString()} of ${displayTotalRows.toLocaleString()} rows`
                    : `${displayTotalRows.toLocaleString()} rows`}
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
                      disabled={isAnyExporting || isBuildingCustomerMapping}
                      onClick={() => onExportFile(previewData.key, 'csv')}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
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
                      disabled={isAnyExporting || isBuildingCustomerMapping}
                      onClick={() => onExportFile(previewData.key, 'csv')}
                      className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded-md bg-[#0f766e] hover:bg-[#115e59] text-white cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                    >
                      <Download className="h-3 w-3" />
                      <span>Download ZIP</span>
                    </button>
                  );
                }
                return (
                  <button
                    type="button"
                    disabled={isAnyExporting || isBuildingCustomerMapping}
                    onClick={() =>
                      previewData.key === 'allOutputData'
                        ? onExportWorkbook('all_output_data')
                        : onExportFile(previewData.key, 'xlsx')
                    }
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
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
                className="inline-flex items-center gap-1 rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-2 py-1 text-[11px] font-semibold text-[#475569] cursor-pointer"
              >
                <X className="h-3 w-3" />
                <span>Close</span>
              </button>
            </div>
          </div>

          {/* Multi-Sheet Tab Switcher for all_output_data.xlsx */}
          {previewData?.sheets && previewData.sheets.length > 0 && (
            <div className="flex items-center gap-1 px-4 py-1.5 border-b border-[#e2e8f0] bg-white shrink-0 overflow-x-auto">
              {previewData.sheets.map((sheet) => {
                const isActive = sheet.sheetName === (activeSheetObj?.sheetName ?? '');
                return (
                  <button
                    key={sheet.sheetName}
                    type="button"
                    onClick={() => setSelectedSheetName(sheet.sheetName)}
                    className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-t-md border-b-2 transition-colors cursor-pointer whitespace-nowrap ${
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
            <div className="py-12 flex flex-col items-center justify-center gap-2 text-xs text-[#64748b]">
              <Loader2 className="h-5 w-5 animate-spin text-[#15803d]" />
              <span>Preparing preview rows…</span>
            </div>
          ) : previewData && displayRows.length === 0 ? (
            <div className="py-10 text-center text-xs text-[#64748b]">
              No matching rows found for this export.
            </div>
          ) : previewData ? (
            <div className="overflow-auto flex-1 min-h-0">
              <table className="w-max min-w-full border-collapse text-left text-xs">
                <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569] text-[11px]">
                  <tr>
                    <th className="w-12 px-3 py-2 font-semibold text-right border-r border-[#e2e8f0] text-[#94a3b8]">
                      #
                    </th>
                    {displayHeaders.map((header, colIdx) => (
                      <th
                        key={`${header}-${colIdx}`}
                        className={`px-3 py-2 font-semibold whitespace-nowrap border-r border-[#f1f5f9] last:border-r-0 ${
                          header === '' ? 'w-8 bg-[#f1f5f9]' : ''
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
                      <td className="px-3 py-1.5 text-right font-mono text-[11px] tabular-nums text-[#94a3b8] border-r border-[#f1f5f9]">
                        {rowIdx + 1}
                      </td>
                      {displayHeaders.map((header, colIdx) => (
                        <td
                          key={colIdx}
                          className={`px-3 py-1.5 whitespace-nowrap border-r border-[#f8fafc] last:border-r-0 font-mono text-[11px] text-[#0f172a] ${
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
        </section>
      )}
    </div>
  );
};
