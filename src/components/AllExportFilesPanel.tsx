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
  onDismissError?: () => void;
}

interface ExportFileRowSpec {
  key: AllExportFileKey;
  title: string;
  fileBaseName: string;
  columnsLabel: string;
  requiresCustomerMapping: boolean;
}

const EXPORT_FILE_SPECS: readonly ExportFileRowSpec[] = [
  {
    key: 'allDnd',
    title: 'All DND',
    fileBaseName: 'All_DND',
    columnsLabel: 'MSISDN, Final DND Status',
    requiresCustomerMapping: true,
  },
  {
    key: 'dispositionWise',
    title: 'Disposition Wise',
    fileBaseName: 'Disposition_Wise',
    columnsLabel: 'Wrap-up (Unique), Count',
    requiresCustomerMapping: false,
  },
  {
    key: 'uniqueDisposition',
    title: 'Unique Disposition',
    fileBaseName: 'Unique_Disposition',
    columnsLabel: 'Wrap-up (Unique)',
    requiresCustomerMapping: false,
  },
  {
    key: 'outOfAreaNeverCallAgain',
    title: 'Out of Area & Never Call Again',
    fileBaseName: 'Out_of_Area_and_Never_Call_Again',
    columnsLabel: 'A:B Out of Area · C Blank · D:E Never Call Again',
    requiresCustomerMapping: false,
  },
] as const;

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
  onDismissError,
}) => {
  const isAnyExporting = activeExportKey !== null;
  const hasCustomerMapping = Boolean(customerMappingStats && !customerMappingStale);

  const refStatus = [
    { label: 'KAM Tagged', loaded: Boolean(referenceFiles.kamTagged) },
    { label: 'Metabase DND', loaded: Boolean(referenceFiles.metabaseDnd) },
    { label: 'Manual Exclude', loaded: Boolean(referenceFiles.manualExclude) },
  ];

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
                <th className="px-4 py-2 font-semibold text-right">Actions</th>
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
                      <div className="flex items-center justify-end gap-1.5 whitespace-nowrap">
                        <button
                          type="button"
                          disabled={actionDisabled || isLoadingPreview}
                          onClick={() => onPreviewFile(spec.key)}
                          className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md border transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed ${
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
                        <button
                          type="button"
                          disabled={actionDisabled}
                          onClick={() => onExportFile(spec.key, 'csv')}
                          className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                        >
                          {isThisExporting ? (
                            <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d]" />
                          ) : (
                            <Download className="h-3.5 w-3.5 text-[#15803d]" />
                          )}
                          <span>Download CSV</span>
                        </button>
                        <button
                          type="button"
                          disabled={actionDisabled}
                          onClick={() => onExportFile(spec.key, 'xlsx')}
                          className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-[11px] font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white transition-colors cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                        >
                          {isThisExporting ? (
                            <Loader2 className="h-3.5 w-3.5 animate-spin" />
                          ) : (
                            <Download className="h-3.5 w-3.5" />
                          )}
                          <span>Download XLSX</span>
                        </button>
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
                  {previewData.truncated
                    ? `First ${previewData.rows.length.toLocaleString()} of ${previewData.totalRows.toLocaleString()} rows`
                    : `${previewData.totalRows.toLocaleString()} rows`}
                </span>
              )}
            </div>

            <div className="flex items-center gap-1.5 shrink-0">
              {previewData && (
                <>
                  <button
                    type="button"
                    disabled={isAnyExporting || isBuildingCustomerMapping}
                    onClick={() => onExportFile(previewData.key, 'csv')}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                  >
                    <Download className="h-3 w-3 text-[#15803d]" />
                    <span>CSV</span>
                  </button>
                  <button
                    type="button"
                    disabled={isAnyExporting || isBuildingCustomerMapping}
                    onClick={() => onExportFile(previewData.key, 'xlsx')}
                    className="inline-flex items-center gap-1 px-2.5 py-1 text-[11px] font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer disabled:opacity-45 disabled:cursor-not-allowed"
                  >
                    <Download className="h-3 w-3" />
                    <span>XLSX</span>
                  </button>
                </>
              )}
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

          {isLoadingPreview ? (
            <div className="py-12 flex flex-col items-center justify-center gap-2 text-xs text-[#64748b]">
              <Loader2 className="h-5 w-5 animate-spin text-[#15803d]" />
              <span>Preparing preview rows…</span>
            </div>
          ) : previewData && previewData.rows.length === 0 ? (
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
                    {previewData.headers.map((header, colIdx) => (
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
                  {previewData.rows.map((row, rowIdx) => (
                    <tr key={rowIdx} className="hover:bg-[#f8fafc]">
                      <td className="px-3 py-1.5 text-right font-mono text-[11px] tabular-nums text-[#94a3b8] border-r border-[#f1f5f9]">
                        {rowIdx + 1}
                      </td>
                      {previewData.headers.map((header, colIdx) => (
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
