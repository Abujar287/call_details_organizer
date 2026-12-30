import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  Check,
  Download,
  Eye,
  FileSpreadsheet,
  FolderOpen,
  Layers,
  Loader2,
  RotateCcw,
  SlidersHorizontal,
  Tag,
  Trash2,
  Upload,
  Users,
  Wrench,
} from 'lucide-react';
import type {
  ColumnConfig,
  CustomerMappingRow,
  CustomerMappingSummaryStats,
  DatasetMeta,
  ErrorHandlingStrategy,
  ExportFormat,
  ParseProgress,
  ReferenceFilesMetaMap,
  RowOverrideMap,
  UniqueLeadStatusItem,
  UniqueWrapupItem,
  WrapupMapping,
} from '../types/schema';
import type { LeadStatusMapping } from '../utils/leadStatusMapping';
import { formatBytes, type CustomerMappingPeriodMode } from '../utils/formatters';
import { SchemaPanel } from './SchemaPanel';
import { PreviewTable, type PreviewRowItem } from './PreviewTable';
import { WrapupMappingPanel } from './WrapupMappingModal';
import { LeadStatusMappingPanel } from './LeadStatusMappingModal';
import { CombinedSummaryPanel } from './CombinedSummaryPanel';
import { CustomerMappingPanel } from './CustomerMappingPanel';
import type {
  CustomerMappingExportProgressState,
  CustomerMappingProgressState,
  CustomerMappingSortField,
} from './CombinerView';

export type OrganizerSubTab =
  | 'filesFolders'
  | 'errorsOnly'
  | 'filePreview'
  | 'mapping'
  | 'combinedPreview'
  | 'customerMapping'
  | 'combinedSummary';

export type OrganizerCohortRole = 'mainCohort' | 'allCityCold';

export interface OrganizerFolderScanStatus {
  kind: 'success' | 'warning' | 'error';
  folderName: string | null;
  message: string;
  missingRoles: OrganizerCohortRole[];
  scannedSpreadsheetCount: number;
}

export interface OrganizerExportBannerInfo {
  fileName: string;
  rowCount: number;
  format: ExportFormat;
}

export interface OrganizerWorkspaceProps {
  meta: DatasetMeta;
  columns: ColumnConfig[];
  selectedColumnId: string | null;
  pageRows: PreviewRowItem[];
  totalFiltered: number;
  page: number;
  pageSize: 50 | 100;
  searchQuery: string;
  errorsOnly: boolean;
  isLoadingPage: boolean;
  globalErrorHandling: ErrorHandlingStrategy;
  overrides: RowOverrideMap;
  wrapupMap: WrapupMapping;
  hasWrapupColumn: boolean;
  wrapupMappedCount: number;
  wrapupColumnName: string;
  wrapupTotalRows: number;
  wrapupItems: UniqueWrapupItem[];
  isLoadingWrapups: boolean;
  wrapupProgress: ParseProgress | null;
  singleErrorRowCount: number;
  summarySingleErrorCount?: number;
  singleErrorScanPct: number;
  isScanningSingleErrors: boolean;
  hasScannedSingleErrors: boolean;
  isFixingSingleErrors?: boolean;
  onFixAllSingleErrors?: () => void;
  isExporting: boolean;
  lastExportInfo: OrganizerExportBannerInfo | null;
  hasSourceFile: boolean;
  activeSubTab: OrganizerSubTab;
  onChangeSubTab: (tab: OrganizerSubTab) => void;
  onFileSelected: (file: File) => void;
  onLoadSample: () => void;
  onOpenSheetPicker: () => void;
  onOpenErrorPreview: () => void;
  onOpenWrapupMappingModal: () => void;
  onLoadWrapups: () => void;
  onApplyWrapupMapping: (nextMap: WrapupMapping) => void;
  onSelectColumn: (colId: string | null) => void;
  onUpdateColumn: (colId: string, patch: Partial<ColumnConfig>) => void;
  onMapColumnSource: (colId: string, sourceIndex: number) => void;
  onAutoDetectAll: () => void;
  onSetAllToText: () => void;
  onUpdateOverride: (rowIndex: number, colIndex: number, value: string) => void;
  onBulkUpdateOverrides: (
    updates: { rowIndex: number; colIndex: number; value: string }[]
  ) => void;
  onChangePage: (page: number) => void;
  onChangePageSize: (size: 50 | 100) => void;
  onChangeSearch: (q: string) => void;
  onToggleErrorsOnly: () => void;
  onChangeGlobalErrorHandling: (strategy: ErrorHandlingStrategy) => void;
  onExportCsv: () => void;
  onExportXlsx: () => void;
  onOpenExportModal: () => void;
  onReset: () => void;
  // Reference files & Lead Status mapping (Main Cohort & All City Cohort only)
  referenceFiles: ReferenceFilesMetaMap;
  referenceLoading: Partial<Record<OrganizerCohortRole, boolean>>;
  referenceProgress: Partial<
    Record<
      OrganizerCohortRole,
      {
        percent: number;
        rowsLoaded: number;
        bytesRead?: number;
        totalBytes?: number;
        totalRows?: number;
        fileName?: string;
        phase?: string;
      } | null
    >
  >;
  referenceErrors: Partial<Record<OrganizerCohortRole, string | null>>;
  allCityColdFixed: boolean;
  extraFolderName: string | null;
  extraFolderStatus?: OrganizerFolderScanStatus | null;
  onToggleAllCityColdFixed: (fixed: boolean) => void;
  onUploadReferenceFile: (role: OrganizerCohortRole, file: File) => void;
  onClearReferenceFile: (role: OrganizerCohortRole) => void;
  onSelectReferenceFolder: (files: FileList | File[]) => void;
  uniqueLeadStatusItems: UniqueLeadStatusItem[];
  customLeadStatusMap: LeadStatusMapping;
  onApplyLeadStatusMapping: (nextMap: LeadStatusMapping) => void;
  // Customer Mapping Data & Combined Summary (single-file scoped)
  customerMappingStats: CustomerMappingSummaryStats | null;
  customerMappingRows: CustomerMappingRow[];
  customerMappingTotalFiltered: number;
  customerMappingStale: boolean;
  isBuildingCustomerMapping: boolean;
  customerMappingProgress: CustomerMappingProgressState | null;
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
    search?: string;
    sortBy: CustomerMappingSortField;
    sortDir: 'asc' | 'desc';
    sheetIndex?: number;
    leadSourceFilter?: string;
    expectedTotalRows?: number;
  }) => void;
  error?: string | null;
}

const COHORT_SLOTS: Array<{
  role: OrganizerCohortRole;
  title: string;
  hint: string;
  matchHint: string;
}> = [
  {
    role: 'mainCohort',
    title: 'Main Cohort',
    hint: 'Lifetime Served & Cohort status lookup',
    matchHint: 'Matches filenames containing "Main Cohort" (.xlsx / .xls / .csv)',
  },
  {
    role: 'allCityCold',
    title: 'All City Cohort',
    hint: 'External lead source reference',
    matchHint: 'Matches filenames containing "All City Cohort" or "All City Cold"',
  },
];

export const OrganizerWorkspace: React.FC<OrganizerWorkspaceProps> = ({
  meta,
  columns,
  selectedColumnId,
  pageRows,
  totalFiltered,
  page,
  pageSize,
  searchQuery,
  errorsOnly,
  isLoadingPage,
  globalErrorHandling,
  overrides,
  wrapupMap,
  hasWrapupColumn,
  wrapupMappedCount,
  wrapupColumnName,
  wrapupTotalRows,
  wrapupItems,
  isLoadingWrapups,
  wrapupProgress,
  singleErrorRowCount,
  summarySingleErrorCount,
  singleErrorScanPct,
  isScanningSingleErrors,
  hasScannedSingleErrors,
  isFixingSingleErrors = false,
  onFixAllSingleErrors,
  isExporting,
  lastExportInfo,
  hasSourceFile,
  activeSubTab,
  onChangeSubTab,
  onFileSelected,
  onLoadSample: _onLoadSample,
  onOpenSheetPicker,
  onOpenErrorPreview,
  onOpenWrapupMappingModal,
  onLoadWrapups,
  onApplyWrapupMapping,
  onSelectColumn,
  onUpdateColumn,
  onMapColumnSource,
  onAutoDetectAll,
  onSetAllToText,
  onUpdateOverride,
  onBulkUpdateOverrides,
  onChangePage,
  onChangePageSize,
  onChangeSearch,
  onToggleErrorsOnly,
  onChangeGlobalErrorHandling,
  onExportCsv,
  onExportXlsx,
  onOpenExportModal,
  onReset,
  referenceFiles,
  referenceLoading,
  referenceProgress,
  referenceErrors,
  allCityColdFixed,
  extraFolderName: _extraFolderName,
  extraFolderStatus: _extraFolderStatus = null,
  onToggleAllCityColdFixed,
  onUploadReferenceFile: _onUploadReferenceFile,
  onClearReferenceFile,
  onSelectReferenceFolder,
  uniqueLeadStatusItems,
  customLeadStatusMap,
  onApplyLeadStatusMapping,
  customerMappingStats,
  customerMappingRows,
  customerMappingTotalFiltered,
  customerMappingStale,
  isBuildingCustomerMapping,
  customerMappingProgress,
  isLoadingCustomerMappingPage,
  isExportingCustomerMapping,
  customerMappingExportProgress,
  onBuildCustomerMapping,
  periodMode,
  dateRangeStart,
  dateRangeEnd,
  onChangeDateRange,
  onRequestCustomerMappingPage,
  onExportCustomerMapping,
  error = null,
}) => {
  const replaceFileInputRef = useRef<HTMLInputElement | null>(null);
  const refFolderInputRef = useRef<HTMLInputElement | null>(null);
  const refMultiFileFallbackRef = useRef<HTMLInputElement | null>(null);
  const [showColumnFormatting, setShowColumnFormatting] = useState(false);

  const isDirectoryPickerSupported = useMemo(() => {
    if (typeof document === 'undefined') return false;
    const probe = document.createElement('input');
    return 'webkitdirectory' in probe;
  }, []);

  const loadedCohortCount = useMemo(
    () => COHORT_SLOTS.filter(({ role }) => Boolean(referenceFiles[role])).length,
    [referenceFiles]
  );

  const hasSingleErrors = hasScannedSingleErrors && singleErrorRowCount > 0;

  const handleOpenSubTab = (tab: OrganizerSubTab) => {
    onChangeSubTab(tab);
    if (tab === 'errorsOnly' && !errorsOnly) {
      onToggleErrorsOnly();
    } else if ((tab === 'filePreview' || tab === 'combinedPreview') && errorsOnly) {
      onToggleErrorsOnly();
    }
    if (
      (tab === 'customerMapping' || tab === 'combinedSummary') &&
      hasSourceFile &&
      (!customerMappingStats || customerMappingStale) &&
      !isBuildingCustomerMapping
    ) {
      onBuildCustomerMapping();
    }
    if (tab === 'mapping' && hasWrapupColumn && wrapupItems.length === 0 && !isLoadingWrapups) {
      onLoadWrapups();
    }
  };

  const renderPreviewTable = () => (
    <PreviewTable
      totalRows={meta.rowCount}
      totalFiltered={totalFiltered}
      pageRows={pageRows}
      page={page}
      pageSize={pageSize}
      searchQuery={searchQuery}
      errorsOnly={errorsOnly}
      isLoadingPage={isLoadingPage}
      columns={columns}
      globalErrorHandling={globalErrorHandling}
      selectedColumnId={selectedColumnId}
      overrides={overrides}
      wrapupMap={wrapupMap}
      hasWrapupColumn={hasWrapupColumn}
      wrapupMappedCount={wrapupMappedCount}
      onOpenWrapupMapping={onOpenWrapupMappingModal}
      onUpdateOverride={onUpdateOverride}
      onBulkUpdateOverrides={onBulkUpdateOverrides}
      onSelectColumn={onSelectColumn}
      onChangePage={onChangePage}
      onChangePageSize={onChangePageSize}
      onChangeSearch={onChangeSearch}
      onToggleErrorsOnly={onToggleErrorsOnly}
      onChangeGlobalErrorHandling={onChangeGlobalErrorHandling}
    />
  );

  const renderFilesSubTab = (isFilePreview = false) => (
    <div className="w-full h-full flex flex-col min-h-0">
      <div className="w-full flex flex-wrap items-center justify-between gap-2 px-5 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0">
        <div className="flex flex-wrap items-center gap-x-2 gap-y-1 min-w-0 text-xs">
          <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#15803d]" />
          <span className="font-semibold text-[#0f172a] truncate max-w-[300px]">
            {meta.fileName}
          </span>
          {meta.sheetNames.length > 1 && (
            <>
              <span className="text-[#cbd5e1]">·</span>
              <button
                type="button"
                onClick={onOpenSheetPicker}
                className="text-[#15803d] hover:underline font-medium whitespace-nowrap cursor-pointer"
              >
                {meta.activeSheet}
              </button>
            </>
          )}
          <span className="text-[#cbd5e1]">·</span>
          <span className="font-numeric tabular-nums text-[#475569] whitespace-nowrap">
            {meta.rowCount.toLocaleString()} rows
            {meta.isCountingRows ? ' (indexing…)' : ''}
          </span>
          <span className="text-[#cbd5e1]">·</span>
          <span className="font-numeric tabular-nums text-[#475569] whitespace-nowrap">
            {columns.length} cols
          </span>
          <span className="text-[#cbd5e1]">·</span>
          <span className="font-numeric tabular-nums text-[#64748b] whitespace-nowrap">
            {formatBytes(meta.fileSize)}
          </span>
          <span className="text-[#cbd5e1]">·</span>
          <span
            className={`inline-flex items-center gap-1 font-numeric tabular-nums whitespace-nowrap font-medium ${
              isScanningSingleErrors
                ? 'text-[#64748b]'
                : singleErrorRowCount > 0
                  ? 'text-[#dc2626]'
                  : hasScannedSingleErrors
                    ? 'text-[#15803d]'
                    : 'text-[#64748b]'
            }`}
          >
            {singleErrorRowCount > 0 && !isScanningSingleErrors && (
              <AlertTriangle className="h-3 w-3 shrink-0" />
            )}
            {isScanningSingleErrors
              ? `${singleErrorRowCount.toLocaleString()} error rows (${singleErrorScanPct}%)`
              : hasScannedSingleErrors
                ? `${singleErrorRowCount.toLocaleString()} error row${singleErrorRowCount === 1 ? '' : 's'}`
                : meta.isCountingRows
                  ? 'Indexing errors…'
                  : 'Checking errors…'}
          </span>
          <button
            type="button"
            onClick={onOpenErrorPreview}
            className={`inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[11px] font-semibold whitespace-nowrap transition-colors cursor-pointer ${
              singleErrorRowCount > 0
                ? 'border-[#fecaca] bg-[#fef2f2] text-[#b91c1c] hover:bg-[#fee2e2]'
                : 'border-[#cbd5e1] bg-white text-[#475569] hover:bg-[#f1f5f9]'
            }`}
          >
            <Eye className="h-3 w-3" />
            Error preview
          </button>
          {(isFilePreview || activeSubTab === 'errorsOnly') && onFixAllSingleErrors && (
            <button
              type="button"
              disabled={
                !hasSingleErrors ||
                isFixingSingleErrors ||
                isScanningSingleErrors ||
                meta.isCountingRows
              }
              onClick={onFixAllSingleErrors}
              title={
                hasSingleErrors
                  ? 'Automatically fix all detected errors across rows using target column formats'
                  : 'No errors detected to fix'
              }
              className={`inline-flex items-center gap-1 px-2.5 py-0.5 rounded border text-[11px] font-semibold whitespace-nowrap transition-colors ${
                hasSingleErrors && !isFixingSingleErrors && !isScanningSingleErrors && !meta.isCountingRows
                  ? 'border-[#15803d] bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer'
                  : 'border-[#e2e8f0] bg-white text-[#94a3b8] cursor-not-allowed'
              }`}
            >
              {isFixingSingleErrors ? (
                <Loader2 className="h-3 w-3 animate-spin" />
              ) : (
                <Wrench className="h-3 w-3" />
              )}
              <span>{isFixingSingleErrors ? 'Fixing All Errors…' : 'Fix All Errors'}</span>
            </button>
          )}
          {isFilePreview && (
            <button
              type="button"
              onClick={() => setShowColumnFormatting((v) => !v)}
              className={`inline-flex items-center gap-1 px-2 py-0.5 rounded border text-[11px] font-semibold whitespace-nowrap transition-colors cursor-pointer ${
                showColumnFormatting
                  ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d]'
                  : 'border-[#cbd5e1] bg-white text-[#475569] hover:bg-[#f1f5f9]'
              }`}
            >
              <SlidersHorizontal className="h-3 w-3" />
              Column formatting
            </button>
          )}
        </div>

        <div className="flex flex-wrap items-center gap-2 shrink-0">
          <button
            type="button"
            disabled={isExporting}
            onClick={onOpenExportModal}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors whitespace-nowrap cursor-pointer disabled:opacity-50"
          >
            {isExporting ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <Download className="h-3.5 w-3.5" />
            )}
            Export Dataset…
          </button>
        </div>
      </div>

      {lastExportInfo && (
        <div className="w-full flex flex-wrap items-center justify-between gap-2 px-5 py-2 border-b border-[#bbf7d0] bg-[#ecfdf5] text-xs text-[#065f46] shrink-0">
          <div className="flex items-center gap-2 font-medium">
            <Check className="h-4 w-4 text-[#15803d] shrink-0" />
            <span>
              Exported{' '}
              <strong className="font-mono text-[#064e3b]">{lastExportInfo.fileName}</strong> (
              {lastExportInfo.rowCount.toLocaleString()} rows) — showing exact formatted and mapped
              data layout below.
            </span>
          </div>
        </div>
      )}

      {isFilePreview && showColumnFormatting ? (
        <main className="flex-1 w-full flex flex-col lg:flex-row min-h-0 overflow-hidden">
          <SchemaPanel
            columns={columns}
            sourceHeaders={meta.headers}
            selectedColumnId={selectedColumnId}
            wrapupMappedCount={wrapupMappedCount}
            onOpenWrapupMapping={() => handleOpenSubTab('mapping')}
            onSelectColumn={onSelectColumn}
            onUpdateColumn={onUpdateColumn}
            onMapColumnSource={onMapColumnSource}
            onAutoDetectAll={onAutoDetectAll}
            onSetAllToText={onSetAllToText}
          />
          {renderPreviewTable()}
        </main>
      ) : (
        <div className="flex-1 w-full flex flex-col min-h-0 overflow-hidden">
          {renderPreviewTable()}
        </div>
      )}
    </div>
  );

  return (
    <div className="flex-1 w-full flex flex-col min-h-0 overflow-hidden bg-[#f8fafc]">
      {/* Hidden File Inputs */}
      <input
        ref={replaceFileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={(e) => {
          const f = e.target.files?.[0];
          if (f) onFileSelected(f);
          e.target.value = '';
        }}
      />
      <input
        ref={refFolderInputRef}
        type="file"
        multiple
        webkitdirectory=""
        className="hidden"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            onSelectReferenceFolder(e.target.files);
          }
          e.target.value = '';
        }}
      />
      <input
        ref={refMultiFileFallbackRef}
        type="file"
        multiple
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            onSelectReferenceFolder(e.target.files);
          }
          e.target.value = '';
        }}
      />

      {/* Sub-Navigation Bar (mirrors Combined and Organized File) */}
      <div className="w-full flex flex-wrap items-center justify-between gap-3 px-6 border-b border-[#e2e8f0] bg-white shrink-0">
        <nav
          aria-label="File Data Organizer sections"
          className="flex items-center gap-1 overflow-x-auto"
        >
          {(
            [
              { id: 'filesFolders' as OrganizerSubTab, label: 'Files & Folders', icon: FolderOpen },
              { id: 'errorsOnly' as OrganizerSubTab, label: 'Errors Only', icon: AlertTriangle },
              { id: 'filePreview' as OrganizerSubTab, label: 'File Preview', icon: Eye },
              { id: 'mapping' as OrganizerSubTab, label: 'Mapping', icon: Tag },
              { id: 'combinedPreview' as OrganizerSubTab, label: 'Combined Preview', icon: Layers },
              {
                id: 'customerMapping' as OrganizerSubTab,
                label: 'Customer Mapping Data',
                icon: Users,
              },
              {
                id: 'combinedSummary' as OrganizerSubTab,
                label: 'Combined Summary',
                icon: BarChart3,
              },
            ] as const
          ).map(({ id, label, icon: Icon }) => {
            const isActive = activeSubTab === id;
            const isErrTab = id === 'errorsOnly';
            const disabled =
              (id === 'customerMapping' || id === 'combinedSummary' || id === 'combinedPreview') &&
              !hasSourceFile;
            return (
              <button
                key={id}
                type="button"
                disabled={disabled}
                onClick={() => handleOpenSubTab(id)}
                className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
                  isActive
                    ? isErrTab
                      ? 'border-[#d97706] text-[#92400e]'
                      : 'border-[#15803d] text-[#0f172a]'
                    : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
                }`}
              >
                <Icon
                  className={`h-3.5 w-3.5 ${
                    isActive
                      ? isErrTab
                        ? 'text-[#d97706]'
                        : 'text-[#15803d]'
                      : isErrTab && hasSingleErrors
                        ? 'text-[#d97706]'
                        : 'text-[#94a3b8]'
                  }`}
                />
                <span>{label}</span>
              </button>
            );
          })}
        </nav>
      </div>

      {/* Main Content Viewport */}
      <div
        className={`flex-1 w-full min-h-0 ${
          activeSubTab === 'filesFolders' ? 'overflow-auto' : 'overflow-hidden'
        }`}
      >
        {activeSubTab === 'filesFolders' ? (
          /* FILES & FOLDERS TAB — Top 3 actions & Extra Required Files status */
          <div className="w-full px-6 py-5 space-y-5">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() =>
                    isDirectoryPickerSupported
                      ? refFolderInputRef.current?.click()
                      : refMultiFileFallbackRef.current?.click()
                  }
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white cursor-pointer whitespace-nowrap transition-colors"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  Extra Required Files
                </button>
                <button
                  type="button"
                  onClick={() => replaceFileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] cursor-pointer whitespace-nowrap transition-colors"
                >
                  <Upload className="h-3.5 w-3.5 text-[#15803d]" />
                  Choose Different Files
                </button>
                <button
                  type="button"
                  onClick={onReset}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#fecaca] bg-white hover:bg-[#fef2f2] text-[#dc2626] cursor-pointer whitespace-nowrap"
                >
                  <RotateCcw className="h-3.5 w-3.5" />
                  Reset
                </button>
              </div>
            </div>

            <section className="rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
              <div className="flex flex-wrap items-center justify-between gap-3 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
                <div className="flex items-center gap-2 min-w-0">
                  <FolderOpen className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                  <h3 className="text-xs sm:text-sm font-semibold text-[#0f172a] whitespace-nowrap">
                    Extra Required Files
                  </h3>
                  <span className="text-xs font-numeric tabular-nums text-[#64748b] whitespace-nowrap">
                    · {loadedCohortCount}/2 loaded
                  </span>
                </div>
                <label className="inline-flex items-center gap-1.5 text-xs text-[#334155] cursor-pointer select-none whitespace-nowrap">
                  <input
                    type="checkbox"
                    checked={allCityColdFixed}
                    onChange={(e) => onToggleAllCityColdFixed(e.target.checked)}
                    className="h-3.5 w-3.5 accent-[#15803d]"
                  />
                  Keep All City Cohort fixed
                </label>
              </div>

              <div className="p-4">
                {(() => {
                  const activeSlots = COHORT_SLOTS.filter(({ role }) =>
                    Boolean(referenceFiles[role] || referenceLoading[role] || referenceErrors[role])
                  );
                  if (activeSlots.length === 0) {
                    return (
                      <div className="py-6 text-center text-xs text-[#64748b]">
                        No data found
                      </div>
                    );
                  }
                  return (
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      {activeSlots.map(({ role, title, hint }) => {
                        const refMeta = referenceFiles[role];
                        const loading = Boolean(referenceLoading[role]);
                        const prog = referenceProgress[role];
                        const errMsg = referenceErrors[role];
                        return (
                          <div
                            key={role}
                            className={`rounded-lg border p-3.5 flex flex-col justify-between gap-2.5 transition-colors ${
                              loading
                                ? 'border-[#86efac] bg-[#f0fdf4]'
                                : 'border-[#bbf7d0] bg-[#f0fdf4]/60'
                            }`}
                          >
                            <div className="min-w-0 space-y-1">
                              <div className="flex items-center justify-between gap-2">
                                <div className="flex items-center gap-2 min-w-0">
                                  <span className="text-xs sm:text-sm font-semibold text-[#0f172a] truncate">
                                    {title}
                                  </span>
                                  {loading ? (
                                    <span className="inline-flex items-center gap-1 text-[11px] font-medium text-[#15803d] whitespace-nowrap">
                                      <Loader2 className="h-3 w-3 animate-spin" />
                                      Loading…
                                    </span>
                                  ) : refMeta ? (
                                    <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#15803d] whitespace-nowrap">
                                      <Check className="h-3 w-3" />
                                      Loaded
                                    </span>
                                  ) : null}
                                </div>
                                {refMeta && !loading && (
                                  <button
                                    type="button"
                                    onClick={() => onClearReferenceFile(role)}
                                    aria-label={`Clear ${title}`}
                                    title={`Clear ${title}`}
                                    className="inline-flex items-center gap-1 rounded px-1.5 py-1 text-[11px] font-medium text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] cursor-pointer whitespace-nowrap"
                                  >
                                    <Trash2 className="h-3.5 w-3.5" />
                                    Clear
                                  </button>
                                )}
                              </div>
                              <p className="text-[11px] text-[#64748b]">{hint}</p>
                            </div>

                            {loading ? (
                              <div className="space-y-1">
                                <div className="text-[11px] font-numeric tabular-nums text-[#15803d] flex items-center justify-between gap-2">
                                  <span className="truncate">
                                    {prog?.fileName || prog?.phase || 'Parsing…'}
                                  </span>
                                  <span className="font-semibold shrink-0">{prog?.percent ?? 0}%</span>
                                </div>
                                <div className="w-full h-1.5 rounded-full bg-[#dcfce7] overflow-hidden">
                                  <div
                                    className="h-full bg-[#15803d] transition-all duration-150"
                                    style={{ width: `${Math.min(100, Math.max(4, prog?.percent ?? 0))}%` }}
                                  />
                                </div>
                              </div>
                            ) : refMeta ? (
                              <div className="rounded-md border border-[#dcfce7] bg-white px-2.5 py-2 space-y-0.5">
                                <p
                                  className="text-xs text-[#0f172a] font-medium truncate"
                                  title={refMeta.fileName}
                                >
                                  {refMeta.fileName}
                                </p>
                                <p className="text-[11px] font-numeric tabular-nums text-[#475569]">
                                  {refMeta.totalRows.toLocaleString()} rows
                                  {typeof refMeta.uniqueMsisdns === 'number'
                                    ? ` · ${refMeta.uniqueMsisdns.toLocaleString()} unique MSISDNs`
                                    : ''}
                                </p>
                              </div>
                            ) : null}

                            {errMsg && (
                              <p className="text-[11px] text-[#dc2626] font-medium flex items-start gap-1">
                                <AlertTriangle className="h-3.5 w-3.5 shrink-0 mt-0.5" />
                                <span>{errMsg}</span>
                              </p>
                            )}
                          </div>
                        );
                      })}
                    </div>
                  );
                })()}
              </div>
            </section>

            {/* Uploaded Call Details File Metadata */}
            <section className="rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
              <div className="flex items-center justify-between gap-3 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
                <div className="flex items-center gap-2 min-w-0">
                  <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                  <h3 className="text-xs sm:text-sm font-semibold text-[#0f172a] whitespace-nowrap">
                    Call Details
                  </h3>
                </div>
                {meta.sheetNames.length > 1 && (
                  <button
                    type="button"
                    onClick={onOpenSheetPicker}
                    className="text-xs font-semibold text-[#15803d] hover:underline cursor-pointer whitespace-nowrap"
                  >
                    Sheet: {meta.activeSheet}
                  </button>
                )}
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[11px] uppercase tracking-wider">
                    <tr>
                      <th className="px-4 py-2 font-semibold">File Name</th>
                      <th className="px-4 py-2 font-semibold text-right">File Size</th>
                      <th className="px-4 py-2 font-semibold">Format</th>
                      <th className="px-4 py-2 font-semibold text-right">Row Count</th>
                    </tr>
                  </thead>
                  <tbody>
                    <tr className="hover:bg-[#f8fafc]">
                      <td className="px-4 py-3 font-medium text-[#0f172a]">
                        <div className="flex items-center gap-2 min-w-0">
                          <FileSpreadsheet className="h-4 w-4 text-[#15803d] shrink-0" />
                          <span className="truncate max-w-[420px]" title={meta.fileName}>
                            {meta.fileName}
                          </span>
                        </div>
                      </td>
                      <td className="px-4 py-3 text-right font-numeric tabular-nums text-[#475569] whitespace-nowrap">
                        {formatBytes(meta.fileSize)}
                      </td>
                      <td className="px-4 py-3 font-mono text-[11px] font-semibold uppercase text-[#475569] whitespace-nowrap">
                        {meta.fileExt.toUpperCase()}
                      </td>
                      <td className="px-4 py-3 text-right font-numeric tabular-nums font-semibold text-[#0f172a] whitespace-nowrap">
                        {meta.rowCount.toLocaleString()}
                        {meta.isCountingRows ? ' (indexing…)' : ''}
                      </td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        ) : activeSubTab === 'errorsOnly' ? (
          /* ERRORS ONLY TAB — Filtered error view with Fix All Errors */
          renderFilesSubTab(false)
        ) : activeSubTab === 'filePreview' || activeSubTab === 'combinedPreview' ? (
          /* FILE PREVIEW / COMBINED PREVIEW TAB — Mirrors full Files functionality & actions */
          renderFilesSubTab(true)
        ) : activeSubTab === 'mapping' ? (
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
                  activeMapping={wrapupMap}
                  hasFiles={hasWrapupColumn}
                  onReload={onLoadWrapups}
                  onApply={onApplyWrapupMapping}
                />
              </div>
              <div className="min-h-[420px] xl:min-h-0 xl:h-full">
                <LeadStatusMappingPanel
                  inline
                  items={uniqueLeadStatusItems}
                  customMapping={customLeadStatusMap}
                  onApply={onApplyLeadStatusMapping}
                />
              </div>
            </div>
          </div>
        ) : activeSubTab === 'customerMapping' ? (
          /* CUSTOMER MAPPING DATA TAB */
          <CustomerMappingPanel
            hasSourceFile={hasSourceFile}
            isBusy={isBuildingCustomerMapping}
            defaultFileName={`${meta.fileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'data'}_customer_mapping.csv`}
            error={error}
            customerMappingStats={customerMappingStats}
            customerMappingRows={customerMappingRows}
            customerMappingTotalFiltered={customerMappingTotalFiltered}
            isBuildingCustomerMapping={isBuildingCustomerMapping}
            customerMappingProgress={customerMappingProgress}
            isLoadingCustomerMappingPage={isLoadingCustomerMappingPage}
            isExportingCustomerMapping={isExportingCustomerMapping}
            customerMappingExportProgress={customerMappingExportProgress}
            onBuildCustomerMapping={onBuildCustomerMapping}
            periodMode={periodMode}
            dateRangeStart={dateRangeStart}
            dateRangeEnd={dateRangeEnd}
            anchorMinDate={customerMappingStats?.recentRangeMinDate}
            anchorMaxDate={customerMappingStats?.recentRangeMaxDate}
            onChangeDateRange={onChangeDateRange}
            onRequestCustomerMappingPage={onRequestCustomerMappingPage}
            onExportCustomerMapping={onExportCustomerMapping}
          />
        ) : (
          /* COMBINED SUMMARY TAB */
          <CombinedSummaryPanel
            fileCount={1}
            totalRows={meta.rowCount}
            totalErrors={summarySingleErrorCount ?? singleErrorRowCount}
            hasScannedErrors={hasScannedSingleErrors}
            isScanningErrors={isScanningSingleErrors}
            customerMappingStats={customerMappingStats}
            isBuildingCustomerMapping={isBuildingCustomerMapping}
            customerMappingProgress={customerMappingProgress}
            onRefresh={onBuildCustomerMapping}
            customLeadStatusMap={customLeadStatusMap}
            hideConversionSummary
            emptyMessage="Click Refresh to calculate Combined Summary metrics for the imported file."
          />
        )}
      </div>
    </div>
  );
};
