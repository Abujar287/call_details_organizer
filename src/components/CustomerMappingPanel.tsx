import React, { useEffect, useMemo, useState } from 'react';
import {
  AlertTriangle,
  ChevronLeft,
  ChevronRight,
  ChevronsLeft,
  ChevronsRight,
  Download,
  Loader2,
  Search,
  Users,
  X,
} from 'lucide-react';
import {
  CUSTOMER_MAPPING_SHEET_SIZE,
  buildCustomerMappingHeaders,
  getCustomerMappingSortField,
  isCustomerMappingNumericHeader,
  isRecentPeriodSortField,
  type CustomerMappingColumnFilters,
  type CustomerMappingColUniqueEntry,
  type CustomerMappingRow,
  type CustomerMappingSummaryStats,
  type ExportFormat,
} from '../types/schema';
import type { LeadSourceFilterKey } from '../utils/customerMappingConstants';
import {
  formatProgressPct,
  type CustomerMappingPeriodMode,
} from '../utils/formatters';
import { ElapsedTimer } from './ElapsedTimer';
import { CustomerPeriodRangeBar } from './CustomerPeriodRangeBar';
import {
  CustomerMappingLifetimeTalkCells,
  CustomerMappingRequiredCells,
} from './CustomerMappingRequiredCells';
import {
  CustomerMappingFilterHeader,
  buildCustomerMappingPageFallbackValues,
} from './CustomerMappingFilterHeader';
import type {
  CustomerMappingExportProgressState,
  CustomerMappingProgressState,
  CustomerMappingSortField,
} from './CombinerView';

export interface CustomerMappingPanelProps {
  hasSourceFile: boolean;
  isBusy?: boolean;
  applyRules?: boolean;
  onChangeApplyRules?: (val: boolean) => void;
  showApplyRules?: boolean;
  defaultFileName?: string;
  error?: string | null;
  customerMappingStats: CustomerMappingSummaryStats | null;
  customerMappingRows: CustomerMappingRow[];
  customerMappingTotalFiltered: number;
  isBuildingCustomerMapping: boolean;
  customerMappingProgress: CustomerMappingProgressState | null;
  isLoadingCustomerMappingPage: boolean;
  isExportingCustomerMapping: boolean;
  customerMappingExportProgress: CustomerMappingExportProgressState | null;
  onBuildCustomerMapping: () => void;
  periodMode: CustomerMappingPeriodMode;
  dateRangeStart: string;
  dateRangeEnd: string;
  anchorMinDate?: string | null;
  anchorMaxDate?: string | null;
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
  emptyDescription?: string;
  dateBoundsOnly?: boolean;
}

export const CustomerMappingPanel: React.FC<CustomerMappingPanelProps> = ({
  hasSourceFile,
  isBusy = false,
  applyRules = true,
  onChangeApplyRules,
  showApplyRules = false,
  defaultFileName = 'Shift Wise Customer Status New.csv',
  error = null,
  customerMappingStats,
  customerMappingRows,
  customerMappingTotalFiltered,
  isBuildingCustomerMapping,
  customerMappingProgress,
  isLoadingCustomerMappingPage,
  isExportingCustomerMapping,
  customerMappingExportProgress,
  onBuildCustomerMapping,
  periodMode,
  dateRangeStart,
  dateRangeEnd,
  anchorMinDate,
  anchorMaxDate,
  onChangeDateRange,
  customerMappingColUniqueValues,
  onRequestCustomerMappingColUniqueValues,
  onRequestCustomerMappingPage,
  onExportCustomerMapping,
  emptyDescription = 'Aggregate call records by MSISDN (Dialed, Ans, Talktime buckets, Time Period, Ratios, Category, DND, and Main Cohort / All City Cold mapping).',
  dateBoundsOnly = false,
}) => {
  const [cmSearch, setCmSearch] = useState('');
  const [cmDebouncedSearch, setCmDebouncedSearch] = useState('');
  const [cmLeadSourceFilter, setCmLeadSourceFilter] = useState<LeadSourceFilterKey>('all');
  const [cmColumnFilters, setCmColumnFilters] = useState<CustomerMappingColumnFilters>({});
  const [cmOpenFilterHeader, setCmOpenFilterHeader] = useState<string | null>(null);
  const [cmSortBy, setCmSortBy] = useState<CustomerMappingSortField>('dialed');
  const [cmSortDir, setCmSortDir] = useState<'asc' | 'desc'>('desc');
  const [cmPage, setCmPage] = useState(1);
  const [cmPageSize, setCmPageSize] = useState<number>(200);
  const [cmPageJumpInput, setCmPageJumpInput] = useState('1');
  const [cmFormat, setCmFormat] = useState<ExportFormat>('csv');
  const [cmFileName, setCmFileName] = useState(defaultFileName);
  const [cmIncludeBom, setCmIncludeBom] = useState(true);

  useEffect(() => {
    const t = window.setTimeout(() => setCmDebouncedSearch(cmSearch), 180);
    return () => window.clearTimeout(t);
  }, [cmSearch]);

  useEffect(() => {
    setCmPageJumpInput(String(cmPage));
  }, [cmPage]);

  const cmColumnFiltersSig = useMemo(() => {
    const entries = Object.entries(cmColumnFilters)
      .filter(([, vals]) => vals.length > 0)
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([h, vals]) => `${h}=[${[...vals].sort().join('|')}]`);
    return entries.join(';');
  }, [cmColumnFilters]);
  const activeColFilterCount = useMemo(
    () => Object.values(cmColumnFilters).filter((vals) => vals.length > 0).length,
    [cmColumnFilters]
  );

  const lastStatsRef = React.useRef<CustomerMappingSummaryStats | null>(null);
  const lastQueryKeyRef = React.useRef<string>('');
  const cmQueryKey = `${cmPage}:${cmPageSize}:${cmDebouncedSearch}:${cmSortBy}:${cmSortDir}:${cmLeadSourceFilter}:${cmColumnFiltersSig}`;

  useEffect(() => {
    if (lastStatsRef.current !== customerMappingStats) {
      lastStatsRef.current = customerMappingStats;
      lastQueryKeyRef.current = '';
      setCmOpenFilterHeader(null);
    }
  }, [customerMappingStats]);

  useEffect(() => {
    if (!customerMappingStats || isBuildingCustomerMapping) return;
    if (
      customerMappingRows.length > 0 &&
      (lastQueryKeyRef.current === cmQueryKey ||
        (lastQueryKeyRef.current === '' && !isLoadingCustomerMappingPage))
    ) {
      lastQueryKeyRef.current = cmQueryKey;
      return;
    }
    lastQueryKeyRef.current = cmQueryKey;
    onRequestCustomerMappingPage({
      start: (cmPage - 1) * cmPageSize,
      count: cmPageSize,
      search: cmDebouncedSearch,
      sortBy: cmSortBy,
      sortDir: cmSortDir,
      leadSourceFilter: cmLeadSourceFilter,
      columnFilters: cmColumnFilters,
    });
  }, [
    customerMappingStats,
    isBuildingCustomerMapping,
    isLoadingCustomerMappingPage,
    cmQueryKey,
    customerMappingRows.length,
    cmPage,
    cmPageSize,
    cmDebouncedSearch,
    cmSortBy,
    cmSortDir,
    cmLeadSourceFilter,
    cmColumnFilters,
    onRequestCustomerMappingPage,
  ]);

  const totalCmPages = Math.max(1, Math.ceil(customerMappingTotalFiltered / cmPageSize));
  const cmTotalCustomers = customerMappingStats?.totalCustomers ?? 0;
  const recentRangeLabel = customerMappingStats?.recentRangeLabel ?? null;
  const tableHeaders = useMemo(
    () => buildCustomerMappingHeaders(recentRangeLabel),
    [recentRangeLabel]
  );

  useEffect(() => {
    if (!recentRangeLabel && isRecentPeriodSortField(cmSortBy)) {
      setCmSortBy('dialed');
    }
  }, [recentRangeLabel, cmSortBy]);
  const cmHasFilter =
    cmLeadSourceFilter !== 'all' ||
    cmDebouncedSearch.trim() !== '' ||
    activeColFilterCount > 0;
  const cmEffectiveExportCount = cmHasFilter ? customerMappingTotalFiltered : cmTotalCustomers;
  const cmSheetCount = customerMappingStats
    ? Math.max(1, Math.ceil(cmTotalCustomers / CUSTOMER_MAPPING_SHEET_SIZE))
    : 0;
  const cmExportSheetCount = Math.max(
    1,
    Math.ceil(cmEffectiveExportCount / CUSTOMER_MAPPING_SHEET_SIZE)
  );
  const willSplitCmXlsx = cmFormat === 'xlsx' && cmEffectiveExportCount > CUSTOMER_MAPPING_SHEET_SIZE;

  const cmFilterFileSuffix = useMemo(() => {
    const parts: string[] = [];
    if (cmLeadSourceFilter === 'mainCohort') parts.push('Regular_Lead');
    else if (cmLeadSourceFilter === 'allCityCold') parts.push('External_Lead');
    else if (cmLeadSourceFilter === 'notFound') parts.push('Internal_Lead');
    if (cmDebouncedSearch.trim() || activeColFilterCount > 0) parts.push('filtered');
    return parts.join('_');
  }, [cmLeadSourceFilter, cmDebouncedSearch, activeColFilterCount]);

  const handleChangeColFilterValues = (header: string, nextValues: string[]) => {
    setCmColumnFilters((prev) => {
      const next = { ...prev };
      if (nextValues.length > 0) next[header] = nextValues;
      else delete next[header];
      return next;
    });
    setCmPage(1);
  };

  const handleClearAllCmFilters = () => {
    setCmSearch('');
    setCmDebouncedSearch('');
    setCmLeadSourceFilter('all');
    setCmColumnFilters({});
    setCmOpenFilterHeader(null);
    setCmPage(1);
  };

  const openFilterFallbackValues = useMemo(() => {
    if (!cmOpenFilterHeader) return [];
    return buildCustomerMappingPageFallbackValues(customerMappingRows, cmOpenFilterHeader);
  }, [cmOpenFilterHeader, customerMappingRows]);

  const commitCmPageJump = () => {
    const parsed = Number.parseInt(cmPageJumpInput.trim(), 10);
    if (!Number.isFinite(parsed) || parsed < 1) {
      setCmPageJumpInput(String(cmPage));
      return;
    }
    const clamped = Math.min(totalCmPages, parsed);
    setCmPage(clamped);
    setCmPageJumpInput(String(clamped));
  };

  const toggleCmSort = (field: CustomerMappingSortField) => {
    if (cmSortBy === field) {
      setCmSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setCmSortBy(field);
      setCmSortDir(field === 'msisdn' ? 'asc' : 'desc');
    }
    setCmPage(1);
  };

  const handleCmFormatChange = (nextFmt: ExportFormat) => {
    setCmFormat(nextFmt);
    setCmFileName((prev) => {
      const base =
        prev.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'Shift Wise Customer Status New';
      return `${base}.${nextFmt}`;
    });
  };

  return (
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

          {cmHasFilter && (
            <button
              type="button"
              onClick={handleClearAllCmFilters}
              className="inline-flex items-center gap-1 rounded-lg border border-[#fecaca] bg-[#fef2f2] hover:bg-[#fee2e2] px-2.5 py-1 text-xs font-semibold text-[#b91c1c] cursor-pointer whitespace-nowrap"
            >
              <X className="h-3 w-3" />
              {activeColFilterCount > 0
                ? `Clear Filters (${activeColFilterCount})`
                : 'Reset Filters'}
            </button>
          )}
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
              setCmPageSize(Number(e.target.value));
              setCmPage(1);
            }}
            className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 font-numeric tabular-nums text-xs text-[#0f172a] cursor-pointer"
          >
            <option value={5}>5 / page</option>
            <option value={50}>50 / page</option>
            <option value={100}>100 / page</option>
            <option value={200}>200 / page</option>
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
              <span className="text-[#64748b] tabular-nums">/ {totalCmPages.toLocaleString()}</span>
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

      {/* Period & Date-Range Selector Bar (adds 6 Required columns right after Final_Lead_Mapping) */}
      <CustomerPeriodRangeBar
        periodMode={periodMode}
        dateRangeStart={dateRangeStart}
        dateRangeEnd={dateRangeEnd}
        anchorMinDate={anchorMinDate ?? customerMappingStats?.recentRangeMinDate}
        anchorMaxDate={anchorMaxDate ?? customerMappingStats?.recentRangeMaxDate}
        recentRangeLabel={recentRangeLabel}
        onChangePeriod={onChangeDateRange}
        onResetPage={() => setCmPage(1)}
        dateBoundsOnly={dateBoundsOnly}
      />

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
              <ElapsedTimer startedAt={customerMappingProgress.startedAt} />
              <span className="font-bold text-[#15803d]">
                {formatProgressPct(customerMappingProgress.percent)}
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

      {/* Data Table */}
      <div className="flex-1 w-full overflow-auto bg-white min-h-0">
        {!customerMappingStats && !isBuildingCustomerMapping ? (
          <div className="h-full flex flex-col items-center justify-center p-12 gap-3 text-center">
            <Users className="h-8 w-8 text-[#15803d]" />
            <p className="text-sm text-[#475569] max-w-md">{emptyDescription}</p>
            <button
              type="button"
              disabled={!hasSourceFile || isBusy}
              onClick={() => {
                setCmPage(1);
                onBuildCustomerMapping();
              }}
              className="px-4 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white disabled:opacity-50 cursor-pointer"
            >
              Generate Customer Mapping Data
            </button>
          </div>
        ) : customerMappingRows.length === 0 &&
          !isBuildingCustomerMapping &&
          !isLoadingCustomerMappingPage ? (
          <div className="h-full flex items-center justify-center p-12 text-sm text-[#64748b]">
            {cmDebouncedSearch
              ? 'No matching customers found.'
              : 'No MSISDN rows found in uploaded file.'}
          </div>
        ) : (
          <table className="w-max min-w-full border-collapse text-left text-xs">
            <thead className="sticky top-0 z-20 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
              <tr>
                <th className="sticky left-0 z-30 w-14 bg-[#f8fafc] border-r border-[#e2e8f0] px-3 py-2.5 font-numeric font-semibold text-right">
                  #
                </th>
                {tableHeaders.map((header) => {
                  const sortField = getCustomerMappingSortField(header, Boolean(recentRangeLabel));
                  const isStickyMsisdn = header === 'MSISDN';
                  const isNumeric = isCustomerMappingNumericHeader(header);
                  const selectedVals = cmColumnFilters[header] ?? [];
                  const hasColFilter = selectedVals.length > 0;
                  const isPopoverOpen = cmOpenFilterHeader === header;

                  return (
                    <th
                      key={header}
                      className={`border-r border-[#e2e8f0] px-3 py-2.5 font-semibold whitespace-nowrap ${
                        isStickyMsisdn
                          ? 'sticky left-14 z-30 min-w-[140px] bg-[#f8fafc]'
                          : 'relative min-w-[115px]'
                      } ${isNumeric ? 'text-right' : 'text-left'} ${
                        hasColFilter ? 'bg-[#ecfdf5] text-[#15803d]' : ''
                      }`}
                    >
                      <CustomerMappingFilterHeader
                        header={header}
                        sortField={sortField}
                        sortBy={cmSortBy}
                        sortDir={cmSortDir}
                        onToggleSort={toggleCmSort}
                        selectedValues={selectedVals}
                        isPopoverOpen={isPopoverOpen}
                        onTogglePopover={(h) => {
                          if (cmOpenFilterHeader === h) {
                            setCmOpenFilterHeader(null);
                          } else {
                            setCmOpenFilterHeader(h);
                            onRequestCustomerMappingColUniqueValues?.({
                              header: h,
                              search: cmDebouncedSearch,
                              leadSourceFilter: cmLeadSourceFilter,
                              columnFilters: cmColumnFilters,
                            });
                          }
                        }}
                        onClosePopover={() => setCmOpenFilterHeader(null)}
                        uniqueEntry={customerMappingColUniqueValues?.[header]}
                        pageFallbackValues={isPopoverOpen ? openFilterFallbackValues : undefined}
                        onChangeValues={handleChangeColFilterValues}
                        alignRight={isNumeric}
                      />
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
                      title={row.dialed > 0 && row.ans > 0 && row.ansRatio > 0 ? row.ansRatio.toFixed(6) : ''}
                      className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right font-semibold text-[#0f172a]"
                    >
                      {row.dialed > 0 && row.ans > 0 && row.ansRatio > 0
                        ? `${(row.ansRatio * 100).toFixed(2)}%`
                        : ''}
                    </td>
                    <CustomerMappingLifetimeTalkCells row={row} />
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
                          ? 'bg-[#dcfce7] text-[#14532d]'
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
                    <td className="border-r border-[#f1f5f9] px-3 py-2 font-mono text-center text-[#334155]">
                      {row.lastTalkingDate}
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
                      title={
                        row.ans > 0 && row.notRequiredNowRatio > 0
                          ? row.notRequiredNowRatio.toFixed(6)
                          : ''
                      }
                      className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]"
                    >
                      {row.ans > 0 && row.notRequiredNowRatio > 0
                        ? `${(row.notRequiredNowRatio * 100).toFixed(2)}%`
                        : ''}
                    </td>
                    <td
                      title={
                        row.ans > 0 && row.disconnectedCallRatio > 0
                          ? row.disconnectedCallRatio.toFixed(6)
                          : ''
                      }
                      className="border-r border-[#f1f5f9] px-3 py-2 font-numeric tabular-nums text-right text-[#334155]"
                    >
                      {row.ans > 0 && row.disconnectedCallRatio > 0
                        ? `${(row.disconnectedCallRatio * 100).toFixed(2)}%`
                        : ''}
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
                    {recentRangeLabel && <CustomerMappingRequiredCells row={row} />}
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>

      {/* Bottom Export Bar */}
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
              Excel (.xlsx) splits automatically every 900,000 rows into {cmExportSheetCount} tabs.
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

            {showApplyRules && onChangeApplyRules && (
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
            )}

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
                  'Shift Wise Customer Status New';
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
                  columnFilters: cmColumnFilters,
                  expectedTotalRows: cmEffectiveExportCount,
                });
              }}
              className="inline-flex items-center gap-2 px-5 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors disabled:opacity-50 disabled:cursor-not-allowed cursor-pointer whitespace-nowrap"
            >
              {isExportingCustomerMapping ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  <span className="font-mono tabular-nums">
                    {`Downloading… ${formatProgressPct(customerMappingExportProgress?.percent)}`}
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
    </div>
  );
};
