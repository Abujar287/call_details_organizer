import React, { lazy, Suspense, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  BarChart3,
  CheckCircle2,
  Download,
  Eye,
  FileSpreadsheet,
  FolderOpen,
  Loader2,
  RotateCcw,
  SlidersHorizontal,
  Tag,
  Upload,
  Users,
  Wrench,
  X,
} from 'lucide-react';
import type {
  ColumnConfig,
  CustomerMappingColumnFilters,
  CustomerMappingColUniqueEntry,
  CustomerMappingRow,
  CustomerMappingSummaryStats,
  DatasetMeta,
  ErrorHandlingStrategy,
  ExportFormat,
  ParseProgress,
  ReferenceFilesMetaMap,
  RowOverrideMap,
  StagedImportFile,
  UniqueLeadStatusItem,
  UniqueWrapupItem,
  WrapupMapping,
} from '../types/schema';
import type { LeadStatusMapping } from '../utils/leadStatusMapping';
import {
  formatBytes,
  type CustomerMappingPeriodMode,
} from '../utils/formatters';
import { PreviewTable, type PreviewRowItem } from './PreviewTable';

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
const CustomerMappingPanel = lazy(() =>
  import('./CustomerMappingPanel').then((m) => ({ default: m.CustomerMappingPanel }))
);

const OrganizerPanelFallback = (
  <div className="w-full h-full flex items-center justify-center p-8 text-xs text-[#64748b] bg-[#f8fafc]">
    <Loader2 className="h-4 w-4 animate-spin text-[#15803d] mr-2" />
    <span>Loading…</span>
  </div>
);
import {
  ExtraRequiredFilesSection,
} from './RequiredFilesTables';
import type {
  CustomerMappingExportProgressState,
  CustomerMappingProgressState,
  CustomerMappingSortField,
} from './CombinerView';

export type OrganizerSubTab =
  | 'filesFolders'
  | 'filePreview'
  | 'mapping'
  | 'customerMapping'
  | 'combinedSummary';

export type OrganizerCohortRole =
  | 'mainCohort'
  | 'allCityCold'
  | 'metabaseDnd'
  | 'kamTagged'
  | 'manualExclude'
  | 'only_telesales_and_kam_order';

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
  pageSize: number;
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
  onChangePageSize: (size: number) => void;
  onChangeSearch: (q: string) => void;
  onToggleErrorsOnly: () => void;
  onChangeGlobalErrorHandling: (strategy: ErrorHandlingStrategy) => void;
  columnFilters?: Record<string, string[]>;
  colUniqueValues?: Record<
    string,
    {
      loading: boolean;
      values: { value: string; count: number }[];
      totalUnique: number;
      truncated: boolean;
    }
  >;
  onRequestColUniqueValues?: (colId: string, colIdx: number) => void;
  onChangeColumnFilter?: (colId: string, values: string[]) => void;
  onClearColumnFilters?: () => void;
  onExportCsv: () => void;
  onExportXlsx: () => void;
  exportError?: string | null;
  onRetryExport?: () => void;
  onDismissExportError?: () => void;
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
  pendingRequiredFiles?: Partial<Record<OrganizerCohortRole, StagedImportFile>>;
  pendingCallDetailsFiles?: StagedImportFile[];
  onRemoveStagedFile?: (id: string) => void;
  onStageFiles?: (
    files: FileList | File[],
    opts?: { referenceOnly?: boolean; mainOnly?: boolean }
  ) => void;
  onUploadStagedFiles?: () => void;
  onClearStagedFiles?: () => void;
  extraFolderPaths?: Partial<Record<OrganizerCohortRole, string>>;
  rawReferenceFiles?: Partial<Record<OrganizerCohortRole, File>>;
  rawMainFile?: File | null;
  onPreviewFile?: (file: File, title: string, roleLabel?: string) => void;
  uploadLocked?: boolean;
  uniqueLeadStatusItems: UniqueLeadStatusItem[];
  customLeadStatusMap: LeadStatusMapping;
  onApplyLeadStatusMapping: (nextMap: LeadStatusMapping) => void;
  leadStatusMappingError?: string | null;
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
    search?: string;
    sortBy: CustomerMappingSortField;
    sortDir: 'asc' | 'desc';
    sheetIndex?: number;
    leadSourceFilter?: string;
    columnFilters?: CustomerMappingColumnFilters;
    expectedTotalRows?: number;
  }) => void;
  error?: string | null;
}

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
  singleErrorScanPct: _singleErrorScanPct,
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
  onOpenErrorPreview: _onOpenErrorPreview,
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
  columnFilters,
  colUniqueValues,
  onRequestColUniqueValues,
  onChangeColumnFilter,
  onClearColumnFilters,
  onExportCsv,
  onExportXlsx,
  exportError = null,
  onRetryExport,
  onDismissExportError,
  onReset,
  referenceFiles,
  referenceLoading,
  referenceProgress,
  referenceErrors,
  allCityColdFixed,
  extraFolderName,
  extraFolderStatus = null,
  onToggleAllCityColdFixed,
  onUploadReferenceFile: _onUploadReferenceFile,
  onClearReferenceFile: _onClearReferenceFile,
  onSelectReferenceFolder,
  pendingRequiredFiles = {},
  pendingCallDetailsFiles = [],
  onRemoveStagedFile,
  onStageFiles,
  onUploadStagedFiles,
  extraFolderPaths,
  rawReferenceFiles = {},
  rawMainFile = null,
  onPreviewFile,
  uploadLocked = false,
  uniqueLeadStatusItems,
  customLeadStatusMap,
  onApplyLeadStatusMapping,
  leadStatusMappingError = null,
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
  customerMappingColUniqueValues,
  onRequestCustomerMappingColUniqueValues,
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

  const pendingRequiredCount = useMemo(
    () => Object.values(pendingRequiredFiles).filter(Boolean).length,
    [pendingRequiredFiles]
  );
  const totalPendingCount = pendingRequiredCount + pendingCallDetailsFiles.length;
  const hasSingleErrors = hasScannedSingleErrors && singleErrorRowCount > 0;
  const isErrorBlocked = hasSingleErrors;

  const handleOpenSubTab = (tab: OrganizerSubTab) => {
    onChangeSubTab(tab);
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
      columnFilters={columnFilters}
      colUniqueValues={colUniqueValues}
      onRequestColUniqueValues={onRequestColUniqueValues}
      onChangeColumnFilter={onChangeColumnFilter}
      onClearColumnFilters={onClearColumnFilters}
      hideErrorsOnlyToggle
    />
  );

  const canFixSingleErrors =
    hasSingleErrors &&
    !isFixingSingleErrors &&
    !isScanningSingleErrors &&
    !meta.isCountingRows;

  const renderFilePreviewTab = () => (
    <div className="w-full h-full flex flex-col min-h-0">
      <div className="w-full flex flex-wrap items-center justify-between gap-2 px-5 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0">
        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            aria-pressed={errorsOnly}
            onClick={onToggleErrorsOnly}
            title={
              isErrorBlocked
                ? 'Errors detected — click to inspect error rows inside File Preview'
                : errorsOnly
                  ? 'Showing only rows with errors — click to show all rows'
                  : 'Filter table below to show only rows with errors'
            }
            className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border text-xs font-semibold whitespace-nowrap transition-colors cursor-pointer ${
              isErrorBlocked
                ? 'btn-error-blink'
                : errorsOnly
                  ? 'border-[#d97706] bg-[#d97706] hover:bg-[#b45309] text-white'
                  : 'border-[#cbd5e1] bg-white text-[#475569] hover:bg-[#f1f5f9]'
            }`}
          >
            <AlertTriangle className="h-3.5 w-3.5" />
            <span>Error Preview</span>
          </button>

          {onFixAllSingleErrors && (
            <button
              type="button"
              disabled={!canFixSingleErrors}
              onClick={onFixAllSingleErrors}
              title={
                hasSingleErrors
                  ? 'Automatically fix all detected errors across rows using target column formats'
                  : 'No errors detected to fix'
              }
              className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border text-xs font-semibold whitespace-nowrap transition-colors ${
                isErrorBlocked
                  ? 'btn-error-blink cursor-pointer disabled:opacity-60'
                  : canFixSingleErrors
                    ? 'border-[#15803d] bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer'
                    : 'border-[#e2e8f0] bg-white text-[#94a3b8] cursor-not-allowed'
              }`}
            >
              {isFixingSingleErrors ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <Wrench className="h-3.5 w-3.5" />
              )}
              <span>{isFixingSingleErrors ? 'Fixing All Errors…' : 'Fix All Errors'}</span>
            </button>
          )}

          {!isErrorBlocked && (
            <button
              type="button"
              onClick={() => setShowColumnFormatting((v) => !v)}
              className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border text-xs font-semibold whitespace-nowrap transition-colors cursor-pointer ${
                showColumnFormatting
                  ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d]'
                  : 'border-[#cbd5e1] bg-white text-[#475569] hover:bg-[#f1f5f9]'
              }`}
            >
              <SlidersHorizontal className="h-3.5 w-3.5" />
              <span>Column Formatting</span>
            </button>
          )}
        </div>

        {!isErrorBlocked && (
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={isExporting}
              onClick={onExportCsv}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors whitespace-nowrap cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
            >
              {isExporting ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d]" />
              ) : (
                <Download className="h-3.5 w-3.5 text-[#15803d]" />
              )}
              <span>Export CSV</span>
            </button>
            <button
              type="button"
              disabled={isExporting}
              onClick={onExportXlsx}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors whitespace-nowrap cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed"
            >
              {isExporting ? (
                <Loader2 className="h-3.5 w-3.5 animate-spin" />
              ) : (
                <Download className="h-3.5 w-3.5" />
              )}
              <span>Export Excel</span>
            </button>
          </div>
        )}
      </div>

      {exportError && (
        <div
          role="alert"
          className="w-full flex flex-wrap items-center justify-between gap-2 px-5 py-2 border-b border-[#fecaca] bg-[#fef2f2] text-xs text-[#991b1b] shrink-0"
        >
          <div className="flex items-center gap-2 min-w-0 font-medium">
            <AlertTriangle className="h-4 w-4 text-[#dc2626] shrink-0" />
            <span className="truncate">{exportError}</span>
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {onRetryExport && (
              <button
                type="button"
                disabled={isExporting}
                onClick={onRetryExport}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-[#fca5a5] bg-white hover:bg-[#fee2e2] text-[11px] font-semibold text-[#b91c1c] cursor-pointer disabled:opacity-50"
              >
                <RotateCcw className="h-3 w-3" />
                Retry
              </button>
            )}
            {onDismissExportError && (
              <button
                type="button"
                onClick={onDismissExportError}
                aria-label="Dismiss export error"
                className="rounded p-1 text-[#b91c1c] hover:bg-[#fee2e2] cursor-pointer"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            )}
          </div>
        </div>
      )}

      {showColumnFormatting && !isErrorBlocked ? (
        <main className="flex-1 w-full flex flex-col lg:flex-row min-h-0 overflow-hidden">
          <Suspense fallback={OrganizerPanelFallback}>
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
          </Suspense>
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
      {/* Hidden File Inputs (Select-only — stage in state without auto-uploading) */}
      <input
        ref={replaceFileInputRef}
        type="file"
        accept=".csv,.xlsx,.xls"
        className="hidden"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            const snapshot = Array.from(e.target.files);
            e.target.value = '';
            if (onStageFiles) {
              onStageFiles(snapshot, { mainOnly: true });
            } else if (snapshot[0]) {
              onFileSelected(snapshot[0]);
            }
          } else {
            e.target.value = '';
          }
        }}
      />
      <input
        ref={refFolderInputRef}
        type="file"
        multiple
        {...({ webkitdirectory: '', directory: '' } as React.InputHTMLAttributes<HTMLInputElement>)}
        className="hidden"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            const snapshot = Array.from(e.target.files);
            e.target.value = '';
            if (onStageFiles) {
              onStageFiles(snapshot, { referenceOnly: true });
            } else {
              onSelectReferenceFolder(snapshot);
            }
          } else {
            e.target.value = '';
          }
        }}
      />
      <input
        ref={refMultiFileFallbackRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            const snapshot = Array.from(e.target.files);
            e.target.value = '';
            if (onStageFiles) {
              onStageFiles(snapshot, { referenceOnly: true });
            } else {
              onSelectReferenceFolder(snapshot);
            }
          } else {
            e.target.value = '';
          }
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
              { id: 'mapping' as OrganizerSubTab, label: 'Mapping', icon: Tag },
              { id: 'filePreview' as OrganizerSubTab, label: 'File Preview', icon: Eye },
              {
                id: 'customerMapping' as OrganizerSubTab,
                label: 'Customer Mapping Data',
                icon: Users,
              },
              {
                id: 'combinedSummary' as OrganizerSubTab,
                label: 'Summary',
                icon: BarChart3,
              },
            ] as const
          ).map(({ id, label, icon: Icon }) => {
            const isActive = activeSubTab === id;
            const disabled =
              (isErrorBlocked && id !== 'filePreview') ||
              ((id === 'customerMapping' || id === 'combinedSummary') &&
                !hasSourceFile);
            return (
              <button
                key={id}
                type="button"
                disabled={disabled}
                onClick={() => handleOpenSubTab(id)}
                className={`relative inline-flex items-center gap-2 px-3.5 py-3 text-xs font-semibold transition-colors cursor-pointer whitespace-nowrap shrink-0 border-b-2 disabled:opacity-40 disabled:cursor-not-allowed ${
                  isActive
                    ? 'border-[#15803d] text-[#0f172a]'
                    : 'border-transparent text-[#64748b] hover:text-[#0f172a]'
                }`}
              >
                <Icon
                  className={`h-3.5 w-3.5 ${
                    isActive ? 'text-[#15803d]' : 'text-[#94a3b8]'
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
          /* FILES & FOLDERS TAB — Top actions: Required Data Folder + Choose File (left) | Upload (far right) */
          <div className="w-full px-4 py-3 space-y-3">
            {isErrorBlocked && (
              <div
                role="alert"
                className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-[#fecaca] bg-[#fef2f2] px-4 py-3 text-xs text-[#7f1d1d]"
              >
                <div className="flex items-center gap-2 font-semibold">
                  <AlertTriangle className="h-4 w-4 text-[#b91c1c] shrink-0" />
                  <span>
                    {singleErrorRowCount.toLocaleString()} error row{singleErrorRowCount === 1 ? '' : 's'} detected. Resolve all errors before continuing.
                  </span>
                </div>
                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={() => {
                      onChangeSubTab('filePreview');
                      if (!errorsOnly) onToggleErrorsOnly();
                    }}
                    className="btn-error-blink inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold whitespace-nowrap cursor-pointer"
                  >
                    <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                    <span>Error Preview</span>
                  </button>
                  {onFixAllSingleErrors && (
                    <button
                      type="button"
                      disabled={!canFixSingleErrors}
                      onClick={onFixAllSingleErrors}
                      className="btn-error-blink inline-flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold whitespace-nowrap cursor-pointer disabled:opacity-60"
                    >
                      {isFixingSingleErrors ? (
                        <Loader2 className="h-3.5 w-3.5 animate-spin" />
                      ) : (
                        <Wrench className="h-3.5 w-3.5" />
                      )}
                      <span>{isFixingSingleErrors ? 'Fixing All Errors…' : 'Fix All Errors'}</span>
                    </button>
                  )}
                </div>
              </div>
            )}

            <div className="relative flex flex-wrap items-center justify-between gap-2 rounded-lg">
              {uploadLocked && (
                <div
                  aria-hidden="true"
                  className="absolute -inset-1 z-20 rounded-lg bg-white/65 backdrop-blur-[1px] cursor-not-allowed pointer-events-auto"
                />
              )}
              <div
                className={`flex flex-wrap items-center gap-2 ${
                  uploadLocked ? 'opacity-45 pointer-events-none select-none' : ''
                }`}
              >
                <button
                  type="button"
                  disabled={uploadLocked || isErrorBlocked}
                  onClick={() => {
                    if (uploadLocked || isErrorBlocked) return;
                    if (isDirectoryPickerSupported) {
                      refFolderInputRef.current?.click();
                    } else {
                      refMultiFileFallbackRef.current?.click();
                    }
                  }}
                  title={
                    uploadLocked
                      ? 'Upload completed — click Clear All to upload new files'
                      : 'Select Required Data Folder to auto-detect Main Cohort, All City Cohort, Metabase DND List, KAM Tagged Customer List, Manual Exclude List, and Only Telesales & KAM Order'
                  }
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white cursor-pointer whitespace-nowrap transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  <span>Required Data Folder</span>
                </button>
                <button
                  type="button"
                  disabled={uploadLocked || isErrorBlocked}
                  onClick={() => {
                    if (uploadLocked || isErrorBlocked) return;
                    replaceFileInputRef.current?.click();
                  }}
                  title={
                    uploadLocked
                      ? 'Upload completed — click Clear All to upload new files'
                      : 'Select individual CSV or Excel file'
                  }
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] cursor-pointer whitespace-nowrap transition-colors disabled:opacity-40 disabled:cursor-not-allowed"
                >
                  <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d]" />
                  <span>Select File</span>
                </button>
              </div>

              <div
                className={`flex items-center gap-2 ml-auto shrink-0 ${
                  uploadLocked ? 'opacity-45 pointer-events-none select-none' : ''
                }`}
              >
                <button
                  type="button"
                  disabled={
                    uploadLocked ||
                    isErrorBlocked ||
                    totalPendingCount === 0 ||
                    isExportingCustomerMapping
                  }
                  onClick={() => {
                    if (uploadLocked) return;
                    onUploadStagedFiles?.();
                  }}
                  title={
                    uploadLocked
                      ? 'Upload completed — click Clear All to upload new files'
                      : "Upload each section's pending items to its matching destination"
                  }
                  className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap transition-colors disabled:opacity-40 disabled:cursor-not-allowed shadow-xs ${
                    !uploadLocked && !isErrorBlocked && totalPendingCount > 0 && !isExportingCustomerMapping
                      ? 'ring-2 ring-[#15803d]/25'
                      : ''
                  }`}
                >
                  <Upload className="h-3.5 w-3.5" />
                  <span>
                    {totalPendingCount > 0 ? `Upload (${totalPendingCount})` : 'Upload'}
                  </span>
                </button>
              </div>
            </div>

            {extraFolderStatus && (
              <div
                role={extraFolderStatus.kind === 'error' ? 'alert' : 'status'}
                className={`flex items-start gap-2 rounded-lg border px-3.5 py-2.5 text-xs ${
                  extraFolderStatus.kind === 'success'
                    ? 'border-[#bbf7d0] bg-[#f0fdf4] text-[#14532d]'
                    : extraFolderStatus.kind === 'warning'
                      ? 'border-[#fde68a] bg-[#fffbeb] text-[#92400e]'
                      : 'border-[#fecaca] bg-[#fef2f2] text-[#991b1b]'
                }`}
              >
                {extraFolderStatus.kind === 'success' ? (
                  <CheckCircle2 className="h-4 w-4 shrink-0 mt-0.5 text-[#15803d]" />
                ) : (
                  <AlertTriangle
                    className={`h-4 w-4 shrink-0 mt-0.5 ${
                      extraFolderStatus.kind === 'error' ? 'text-[#dc2626]' : 'text-[#d97706]'
                    }`}
                  />
                )}
                <span className="leading-[1.45]">{extraFolderStatus.message}</span>
              </div>
            )}

            {Object.keys(pendingRequiredFiles).length > 0 ||
            Object.keys(referenceFiles).some((k) => {
              const role = k as OrganizerCohortRole;
              return Boolean(
                referenceFiles[role] || referenceLoading[role] || referenceErrors[role]
              );
            }) ? (
              <ExtraRequiredFilesSection
                title="Required Data Folder"
                folderName={extraFolderName}
                showAllSlots
                referenceFiles={referenceFiles}
                referenceLoading={referenceLoading}
                referenceProgress={referenceProgress}
                referenceErrors={referenceErrors}
                pendingReferenceFiles={pendingRequiredFiles}
                extraFolderPaths={extraFolderPaths}
                rawReferenceFiles={rawReferenceFiles}
                onPreviewFile={onPreviewFile}
                headerRight={
                  <label className="inline-flex items-center gap-1.5 text-xs text-[#334155] cursor-pointer select-none whitespace-nowrap">
                    <input
                      type="checkbox"
                      checked={allCityColdFixed}
                      onChange={(e) => onToggleAllCityColdFixed(e.target.checked)}
                      className="h-3.5 w-3.5 accent-[#15803d]"
                    />
                    Keep All City Cohort fixed
                  </label>
                }
              />
            ) : (
              <section className="w-full rounded-lg border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
                <div className="flex flex-wrap items-center justify-between gap-2 px-3 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
                  <div className="flex items-center gap-1.5 min-w-0">
                    <FolderOpen className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                    <h3 className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                      Required Data Folder
                    </h3>
                  </div>
                  <label className="inline-flex items-center gap-1.5 text-[11px] text-[#334155] cursor-pointer select-none whitespace-nowrap">
                    <input
                      type="checkbox"
                      checked={allCityColdFixed}
                      onChange={(e) => onToggleAllCityColdFixed(e.target.checked)}
                      className="h-3.5 w-3.5 accent-[#15803d]"
                    />
                    Keep All City Cohort fixed
                  </label>
                </div>
                <div className="py-3 px-3 text-center text-xs text-[#64748b]">
                  No folder uploaded yet. Select <span className="font-semibold text-[#334155]">Required Data Folder</span> and click <span className="font-semibold text-[#334155]">Upload</span> to display matched files.
                </div>
              </section>
            )}

            {/* Uploaded Call Details File Metadata */}
            <section className="w-full rounded-lg border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
              <div className="flex items-center justify-between gap-2 px-3 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
                <div className="flex items-center gap-1.5 min-w-0">
                  <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                  <h3 className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                    Call Details
                  </h3>
                </div>
                {meta.sheetNames.length > 1 && (
                  <button
                    type="button"
                    onClick={onOpenSheetPicker}
                    className="text-[11px] font-semibold text-[#15803d] hover:underline cursor-pointer whitespace-nowrap"
                  >
                    Sheet: {meta.activeSheet}
                  </button>
                )}
              </div>

              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[10px] uppercase tracking-wider">
                    <tr>
                      <th className="px-3 py-1.5 font-semibold">File Name</th>
                      <th className="w-px px-3 py-1.5 font-semibold text-right whitespace-nowrap">File Size</th>
                      <th className="w-px px-3 py-1.5 font-semibold whitespace-nowrap">Format</th>
                      <th className="w-px px-3 py-1.5 font-semibold text-right whitespace-nowrap">Row Count</th>
                      <th className="w-px px-3 py-1.5 font-semibold text-center whitespace-nowrap">Preview</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    <tr className="hover:bg-[#f8fafc]">
                      <td className="px-3 py-1.5 font-medium text-[#0f172a] max-w-0 w-full">
                        <div className="flex items-center gap-1.5 min-w-0">
                          <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                          <span className="truncate" title={meta.fileName}>
                            {meta.fileName}
                          </span>
                        </div>
                      </td>
                      <td className="w-px px-3 py-1.5 text-right font-numeric tabular-nums text-[#475569] whitespace-nowrap">
                        {formatBytes(meta.fileSize)}
                      </td>
                      <td className="w-px px-3 py-1.5 font-mono text-[11px] font-semibold uppercase text-[#475569] whitespace-nowrap">
                        {meta.fileExt.toUpperCase()}
                      </td>
                      <td className="w-px px-3 py-1.5 text-right font-numeric tabular-nums font-semibold text-[#0f172a] whitespace-nowrap">
                        {meta.rowCount.toLocaleString()}
                        {meta.isCountingRows ? ' (indexing…)' : ''}
                      </td>
                      <td className="w-px px-3 py-1.5 text-center whitespace-nowrap">
                        {rawMainFile && onPreviewFile ? (
                          <button
                            type="button"
                            onClick={() => onPreviewFile(rawMainFile, meta.fileName, 'Call Details')}
                            className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                            title={`Preview ${meta.fileName}`}
                          >
                            <Eye className="h-3 w-3" />
                            <span>Preview</span>
                          </button>
                        ) : (
                          <span className="text-[#cbd5e1]">—</span>
                        )}
                      </td>
                    </tr>
                    {pendingCallDetailsFiles.map((item) => (
                      <tr key={item.id} className="bg-[#fffbeb]/40 hover:bg-[#fffbeb]/70">
                        <td className="px-3 py-1.5 font-medium text-[#0f172a] max-w-0 w-full" title={item.relativePath}>
                          <div className="flex items-center justify-between gap-2 min-w-0">
                            <div className="flex items-center gap-1.5 min-w-0">
                              <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                              <span className="truncate">{item.file.name}</span>
                              <span className="inline-flex items-center rounded bg-[#fffbeb] border border-[#fde68a] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400e] shrink-0">
                                Pending
                              </span>
                            </div>
                            {onRemoveStagedFile && !isErrorBlocked && (
                              <button
                                type="button"
                                onClick={() => onRemoveStagedFile(item.id)}
                                aria-label={`Remove ${item.file.name}`}
                                className="rounded p-0.5 text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] cursor-pointer shrink-0"
                              >
                                <X className="h-3.5 w-3.5" />
                              </button>
                            )}
                          </div>
                        </td>
                        <td className="w-px px-3 py-1.5 text-right font-numeric tabular-nums text-[#475569] whitespace-nowrap">
                          {formatBytes(item.file.size)}
                        </td>
                        <td className="w-px px-3 py-1.5 font-mono text-[11px] font-semibold uppercase text-[#475569] whitespace-nowrap">
                          {item.fileExt.toUpperCase()}
                        </td>
                        <td className="w-px px-3 py-1.5 text-right font-numeric tabular-nums text-[#92400e] whitespace-nowrap">
                          Click Upload
                        </td>
                        <td className="w-px px-3 py-1.5 text-center whitespace-nowrap">
                          {onPreviewFile ? (
                            <button
                              type="button"
                              onClick={() => onPreviewFile(item.file, item.file.name, 'Call Details')}
                              className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                              title={`Preview ${item.file.name}`}
                            >
                              <Eye className="h-3 w-3" />
                              <span>Preview</span>
                            </button>
                          ) : (
                            <span className="text-[#cbd5e1]">—</span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        ) : activeSubTab === 'filePreview' ? (
          /* FILE PREVIEW TAB — Consolidated preview, Error Preview, Fix All Errors, Column Formatting, and Export actions */
          renderFilePreviewTab()
        ) : activeSubTab === 'mapping' ? (
          /* MAPPING TAB — Full-Width 2-Column Layout (Wrap Up Mapping | Lead Status Mapping) */
          <div className="w-full h-full bg-[#f8fafc] p-4 overflow-auto lg:overflow-hidden">
            <div className="w-full h-full grid grid-cols-1 xl:grid-cols-2 gap-4 min-h-0">
              <div className="min-h-[420px] xl:min-h-0 xl:h-full">
                <Suspense fallback={OrganizerPanelFallback}>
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
                </Suspense>
              </div>
              <div className="min-h-[420px] xl:min-h-0 xl:h-full">
                <Suspense fallback={OrganizerPanelFallback}>
                  <LeadStatusMappingPanel
                    inline
                    items={uniqueLeadStatusItems}
                    customMapping={customLeadStatusMap}
                    onApply={onApplyLeadStatusMapping}
                    error={leadStatusMappingError}
                  />
                </Suspense>
              </div>
            </div>
          </div>
        ) : activeSubTab === 'customerMapping' ? (
          /* CUSTOMER MAPPING DATA TAB */
          <Suspense fallback={OrganizerPanelFallback}>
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
              customerMappingColUniqueValues={customerMappingColUniqueValues}
              onRequestCustomerMappingColUniqueValues={onRequestCustomerMappingColUniqueValues}
              onRequestCustomerMappingPage={onRequestCustomerMappingPage}
              onExportCustomerMapping={onExportCustomerMapping}
              dateBoundsOnly
            />
          </Suspense>
        ) : (
          /* COMBINED SUMMARY TAB */
          <Suspense fallback={OrganizerPanelFallback}>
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
              showLifetimeSummary
              emptyMessage="Click Refresh to calculate Summary metrics for the imported file."
            />
          </Suspense>
        )}
      </div>
    </div>
  );
};
