import React, { useEffect, useMemo, useRef, useState } from 'react';
import { BarChart3, Check, Copy, Download, Filter, Loader2, RefreshCw, X } from 'lucide-react';
import type { CustomerMappingSummaryStats } from '../types/schema';
import { extractDateOnly } from '../utils/dateOnly';
import {
  getCustomerStatusSortPriority,
  type LeadStatusMapping,
} from '../utils/leadStatusMapping';
import { formatProgressPct } from '../utils/formatters';
import { ElapsedTimer } from './ElapsedTimer';

export interface CombinedSummaryProgress {
  phase: string;
  rowsProcessed: number;
  uniqueCustomers: number;
  percent: number;
  filesDone?: number;
  totalFiles?: number;
  startedAt?: number;
}

export interface CombinedSummaryPanelProps {
  fileCount: number;
  totalRows: number;
  totalErrors: number;
  hasScannedErrors: boolean;
  isScanningErrors: boolean;
  duplicateRows?: number;
  customerMappingStats: CustomerMappingSummaryStats | null;
  isBuildingCustomerMapping: boolean;
  customerMappingProgress: CombinedSummaryProgress | null;
  isRefreshDisabled?: boolean;
  onRefresh: () => void;
  emptyMessage?: string;
  hideConversionSummary?: boolean;
  showLifetimeSummary?: boolean;
  customLeadStatusMap?: LeadStatusMapping;
  recentRangeLabel?: string | null;
  recentTotalDialed?: number;
  recentTotalAnswered?: number;
  timePeriodBreakdown?: Array<{ label: string; count: number }>;
  answerRatioBreakdown?: Array<{ label: string; count: number }>;
  categoryBreakdown?: Array<{ label: string; count: number }>;
  finalCallStatusBreakdown?: Array<{ label: string; count: number }>;
}

const MONTH_NAMES = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
] as const;

function formatMonthYearFromIsoDate(raw?: string | null): string | null {
  if (!raw) return null;
  const m = raw.trim().match(/^(\d{4})-(\d{1,2})/);
  if (!m) return raw.trim() || null;
  const year = m[1];
  const monthIdx = Number(m[2]) - 1;
  if (monthIdx < 0 || monthIdx > 11) return raw.trim() || null;
  return `${MONTH_NAMES[monthIdx]} ${year}`;
}

function isoDateToExcelSerial(isoDate: string): number | null {
  const parts = isoDate.split('-');
  if (parts.length !== 3) return null;
  const y = Number(parts[0]);
  const m = Number(parts[1]);
  const d = Number(parts[2]);
  if (!Number.isInteger(y) || !Number.isInteger(m) || !Number.isInteger(d)) return null;
  const utcMs = Date.UTC(y, m - 1, d);
  return Number.isFinite(utcMs) ? utcMs / 86_400_000 + 25569 : null;
}

interface BreakdownSummaryTableProps {
  title: string;
  dimensionHeader: string;
  rows: Array<{ label: string; count: number }>;
  emptyNote: string;
}

const BreakdownSummaryTable: React.FC<BreakdownSummaryTableProps> = ({
  title,
  dimensionHeader,
  rows,
  emptyNote,
}) => {
  const [selectedLabels, setSelectedLabels] = useState<Set<string> | null>(null);
  const [selectedCounts, setSelectedCounts] = useState<Set<number> | null>(null);
  const [selectedRatios, setSelectedRatios] = useState<Set<string> | null>(null);
  const [openCol, setOpenCol] = useState<'label' | 'count' | 'ratio' | null>(null);
  const [filterSearch, setFilterSearch] = useState('');
  const [isExporting, setIsExporting] = useState(false);
  const popoverRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!openCol) return;
    const onDown = (e: MouseEvent) => {
      if (popoverRef.current && !popoverRef.current.contains(e.target as Node)) {
        setOpenCol(null);
      }
    };
    document.addEventListener('mousedown', onDown);
    return () => document.removeEventListener('mousedown', onDown);
  }, [openCol]);

  const totalSourceCount = useMemo(() => rows.reduce((acc, r) => acc + r.count, 0), [rows]);

  const formatRatioPct = (count: number) =>
    totalSourceCount > 0 ? `${((count / totalSourceCount) * 100).toFixed(2)}%` : '0.00%';

  const uniqueLabels = useMemo(
    () => Array.from(new Set(rows.map((r) => r.label))).sort((a, b) => a.localeCompare(b)),
    [rows]
  );
  const uniqueCounts = useMemo(
    () => Array.from(new Set(rows.map((r) => r.count))).sort((a, b) => b - a),
    [rows]
  );
  const uniqueRatios = useMemo(
    () =>
      Array.from(new Set(rows.map((r) => formatRatioPct(r.count)))).sort(
        (a, b) => parseFloat(b) - parseFloat(a)
      ),
    [rows, totalSourceCount]
  );

  const filteredRows = useMemo(() => {
    return rows.filter((r) => {
      if (selectedLabels !== null && !selectedLabels.has(r.label)) return false;
      if (selectedCounts !== null && !selectedCounts.has(r.count)) return false;
      if (selectedRatios !== null && !selectedRatios.has(formatRatioPct(r.count))) return false;
      return true;
    });
  }, [rows, selectedLabels, selectedCounts, selectedRatios, totalSourceCount]);

  const hasFilter =
    selectedLabels !== null || selectedCounts !== null || selectedRatios !== null;
  const totalFilteredCount = useMemo(
    () => filteredRows.reduce((acc, r) => acc + r.count, 0),
    [filteredRows]
  );

  const toggleLabel = (val: string) => {
    setSelectedLabels((prev) => {
      const next = new Set(prev ?? uniqueLabels);
      if (next.has(val)) next.delete(val);
      else next.add(val);
      return next.size === uniqueLabels.length ? null : next;
    });
  };

  const toggleCount = (val: number) => {
    setSelectedCounts((prev) => {
      const next = new Set(prev ?? uniqueCounts);
      if (next.has(val)) next.delete(val);
      else next.add(val);
      return next.size === uniqueCounts.length ? null : next;
    });
  };

  const toggleRatio = (val: string) => {
    setSelectedRatios((prev) => {
      const next = new Set(prev ?? uniqueRatios);
      if (next.has(val)) next.delete(val);
      else next.add(val);
      return next.size === uniqueRatios.length ? null : next;
    });
  };

  const handleExportFilteredXlsx = async () => {
    if (filteredRows.length === 0 || isExporting) return;
    setIsExporting(true);
    try {
      const [{ FastXlsxWriter, estimateHeaderColWidth }, { triggerBlobDownload }] =
        await Promise.all([import('../utils/fastXlsx'), import('../utils/saveFile')]);
      const writer = new FastXlsxWriter();
      const textStyle = writer.registerStyle('@');
      const intStyle = writer.registerStyle('#,##0');
      const pctStyle = writer.registerStyle('0.00%');
      const dateStyle = writer.registerStyle('dd-mmm-yyyy');

      const headers = [dimensionHeader, 'Customer Count', 'Ratio'];
      const colWidths = [
        Math.max(24, estimateHeaderColWidth(dimensionHeader)),
        18,
        14,
      ];
      writer.beginSheet(title.slice(0, 31), headers, colWidths);

      const denom = totalFilteredCount > 0 ? totalFilteredCount : 1;
      for (const item of filteredRows) {
        const isoDate = extractDateOnly(item.label, 'DMY');
        const dateSerial = isoDate && /^\d{4}-\d{2}-\d{2}$/.test(item.label.trim())
          ? isoDateToExcelSerial(isoDate)
          : isoDate && /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/.test(item.label.trim())
            ? isoDateToExcelSerial(isoDate)
            : null;
        const r = writer.getNextRowNum();
        const labelXml =
          dateSerial !== null
            ? FastXlsxWriter.cellNumber(0, r, dateSerial, dateStyle)
            : FastXlsxWriter.cellString(0, r, item.label, textStyle);
        writer.appendRawRow(
          labelXml +
            FastXlsxWriter.cellNumber(1, r, Math.round(item.count), intStyle) +
            FastXlsxWriter.cellNumber(2, r, totalFilteredCount > 0 ? item.count / denom : 0, pctStyle)
        );
      }

      const tr = writer.getNextRowNum();
      writer.appendRawRow(
        FastXlsxWriter.cellString(0, tr, 'Total', textStyle) +
          FastXlsxWriter.cellNumber(1, tr, Math.round(totalFilteredCount), intStyle) +
          FastXlsxWriter.cellNumber(2, tr, totalFilteredCount > 0 ? 1 : 0, pctStyle)
      );

      await writer.finishSheet();
      const blob = await writer.buildBlob();
      const safeName = title
        .replace(/[^a-zA-Z0-9]+/g, '_')
        .replace(/^_+|_+$/g, '') || 'status_summary';
      triggerBlobDownload(blob, `${safeName}${hasFilter ? '_filtered' : ''}.xlsx`);
    } finally {
      setIsExporting(false);
    }
  };

  const renderFilterPopover = (col: 'label' | 'count' | 'ratio') => {
    const q = filterSearch.trim().toLowerCase();
    const labelItems = uniqueLabels.filter((v) => !q || v.toLowerCase().includes(q));
    const countItems = uniqueCounts.filter((v) => !q || String(v).includes(q));
    const ratioItems = uniqueRatios.filter((v) => !q || v.toLowerCase().includes(q));
    return (
      <div
        ref={popoverRef}
        onClick={(e) => e.stopPropagation()}
        className="absolute right-0 top-full mt-1 z-30 w-56 rounded-lg border border-[#cbd5e1] bg-white shadow-lg p-2 text-left font-normal text-[#0f172a]"
      >
        <input
          type="text"
          value={filterSearch}
          onChange={(e) => setFilterSearch(e.target.value)}
          placeholder="Search values…"
          className="w-full h-7 px-2 mb-1.5 rounded border border-[#cbd5e1] text-[11px] focus:outline-none focus:border-[#15803d]"
        />
        <div className="flex items-center justify-between gap-1 mb-1.5 text-[10.5px]">
          <button
            type="button"
            onClick={() =>
              col === 'label'
                ? setSelectedLabels(null)
                : col === 'count'
                  ? setSelectedCounts(null)
                  : setSelectedRatios(null)
            }
            className="text-[#15803d] font-semibold hover:underline cursor-pointer"
          >
            Select All
          </button>
          <button
            type="button"
            onClick={() =>
              col === 'label'
                ? setSelectedLabels(new Set())
                : col === 'count'
                  ? setSelectedCounts(new Set())
                  : setSelectedRatios(new Set())
            }
            className="text-[#dc2626] font-semibold hover:underline cursor-pointer"
          >
            Clear
          </button>
        </div>
        <div className="max-h-44 overflow-y-auto divide-y divide-[#f1f5f9]">
          {col === 'label'
            ? labelItems.map((val) => {
                const checked = selectedLabels === null || selectedLabels.has(val);
                return (
                  <label
                    key={val}
                    className="flex items-center gap-2 px-1 py-1 hover:bg-[#f8fafc] cursor-pointer text-[11px]"
                  >
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleLabel(val)}
                      className="h-3.5 w-3.5 accent-[#15803d] shrink-0"
                    />
                    <span className="truncate" title={val}>
                      {val}
                    </span>
                  </label>
                );
              })
            : col === 'count'
              ? countItems.map((val) => {
                  const checked = selectedCounts === null || selectedCounts.has(val);
                  return (
                    <label
                      key={val}
                      className="flex items-center gap-2 px-1 py-1 hover:bg-[#f8fafc] cursor-pointer text-[11px] font-numeric tabular-nums"
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleCount(val)}
                        className="h-3.5 w-3.5 accent-[#15803d] shrink-0"
                      />
                      <span>{val.toLocaleString()}</span>
                    </label>
                  );
                })
              : ratioItems.map((val) => {
                  const checked = selectedRatios === null || selectedRatios.has(val);
                  return (
                    <label
                      key={val}
                      className="flex items-center gap-2 px-1 py-1 hover:bg-[#f8fafc] cursor-pointer text-[11px] font-numeric tabular-nums"
                    >
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => toggleRatio(val)}
                        className="h-3.5 w-3.5 accent-[#15803d] shrink-0"
                      />
                      <span>{val}</span>
                    </label>
                  );
                })}
        </div>
      </div>
    );
  };

  return (
    <section className="rounded-xl border border-[#94a3b8] bg-white overflow-hidden flex flex-col shadow-xs">
      <div className="flex items-center justify-between gap-2 px-3.5 py-2 border-b border-[#cbd5e1] bg-[#f1f5f9] shrink-0">
        <h3 className="text-xs sm:text-sm font-semibold text-[#0f172a] leading-[1.35] truncate">
          {title}
        </h3>
        <div className="flex items-center gap-1.5 shrink-0">
          {hasFilter && (
            <button
              type="button"
              onClick={() => {
                setSelectedLabels(null);
                setSelectedCounts(null);
                setSelectedRatios(null);
              }}
              className="inline-flex items-center gap-0.5 px-1.5 py-0.5 rounded border border-[#fecaca] bg-[#fef2f2] text-[10.5px] font-semibold text-[#dc2626] hover:bg-[#fee2e2] cursor-pointer"
              title="Clear table filters"
            >
              <X className="h-2.5 w-2.5" />
              Clear
            </button>
          )}
          <span className="font-numeric tabular-nums text-[11px] font-medium text-[#475569]">
            {hasFilter
              ? `${filteredRows.length}/${rows.length}`
              : `${rows.length.toLocaleString()} group`}
          </span>
          {rows.length > 0 && (
            <button
              type="button"
              disabled={filteredRows.length === 0 || isExporting}
              onClick={() => void handleExportFilteredXlsx()}
              title={hasFilter ? 'Export filtered rows (.xlsx)' : 'Export table (.xlsx)'}
              className="inline-flex items-center gap-1 px-2 py-0.5 rounded border border-[#bbf7d0] bg-[#ecfdf5] hover:bg-[#dcfce7] text-[10.5px] font-semibold text-[#15803d] disabled:opacity-45 cursor-pointer"
            >
              <Download className="h-2.5 w-2.5" />
              <span>Export</span>
            </button>
          )}
        </div>
      </div>

      {rows.length === 0 || totalSourceCount === 0 ? (
        <div className="px-4 py-8 text-center text-xs text-[#64748b]">{emptyNote}</div>
      ) : (
        <div className="overflow-auto max-h-[340px]">
          <table className="w-full border-collapse text-xs">
            <thead className="sticky top-0 z-10 bg-[#e2e8f0] text-[#0f172a]">
              <tr>
                <th className="relative border-b border-r border-[#cbd5e1] px-2.5 py-2 text-center font-semibold whitespace-nowrap">
                  <div className="flex items-center justify-center gap-1.5">
                    <span>{dimensionHeader}</span>
                    <button
                      type="button"
                      onClick={() => {
                        setFilterSearch('');
                        setOpenCol((c) => (c === 'label' ? null : 'label'));
                      }}
                      className={`p-0.5 rounded cursor-pointer ${
                        selectedLabels !== null
                          ? 'bg-[#15803d] text-white'
                          : 'text-[#475569] hover:bg-[#cbd5e1]/70'
                      }`}
                      aria-label={`Filter ${dimensionHeader}`}
                    >
                      <Filter className="h-3 w-3" />
                    </button>
                  </div>
                  {openCol === 'label' && renderFilterPopover('label')}
                </th>
                <th className="relative w-32 border-b border-r border-[#cbd5e1] px-2.5 py-2 text-center font-semibold whitespace-nowrap">
                  <div className="flex items-center justify-center gap-1.5">
                    <span>Customer Count</span>
                    <button
                      type="button"
                      onClick={() => {
                        setFilterSearch('');
                        setOpenCol((c) => (c === 'count' ? null : 'count'));
                      }}
                      className={`p-0.5 rounded cursor-pointer ${
                        selectedCounts !== null
                          ? 'bg-[#15803d] text-white'
                          : 'text-[#475569] hover:bg-[#cbd5e1]/70'
                      }`}
                      aria-label="Filter Customer Count"
                    >
                      <Filter className="h-3 w-3" />
                    </button>
                  </div>
                  {openCol === 'count' && renderFilterPopover('count')}
                </th>
                <th className="relative w-28 border-b border-[#cbd5e1] px-2.5 py-2 text-center font-semibold whitespace-nowrap">
                  <div className="flex items-center justify-center gap-1.5">
                    <span>Ratio</span>
                    <button
                      type="button"
                      onClick={() => {
                        setFilterSearch('');
                        setOpenCol((c) => (c === 'ratio' ? null : 'ratio'));
                      }}
                      className={`p-0.5 rounded cursor-pointer ${
                        selectedRatios !== null
                          ? 'bg-[#15803d] text-white'
                          : 'text-[#475569] hover:bg-[#cbd5e1]/70'
                      }`}
                      aria-label="Filter Ratio"
                    >
                      <Filter className="h-3 w-3" />
                    </button>
                  </div>
                  {openCol === 'ratio' && renderFilterPopover('ratio')}
                </th>
              </tr>
            </thead>
            <tbody>
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={3} className="px-4 py-6 text-center text-xs text-[#64748b]">
                    No rows match active filter.
                  </td>
                </tr>
              ) : (
                filteredRows.map((item) => {
                  const pct =
                    totalFilteredCount > 0
                      ? `${((item.count / totalFilteredCount) * 100).toFixed(2)}%`
                      : '0.00%';
                  return (
                    <tr key={item.label} className="hover:bg-[#f8fafc] transition-colors">
                      <td
                        title={item.label}
                        className="border-b border-r border-[#cbd5e1] px-3 py-2 text-left font-medium text-[#0f172a] leading-[1.45] max-w-[260px] truncate"
                      >
                        {item.label}
                      </td>
                      <td className="border-b border-r border-[#cbd5e1] px-3 py-2 text-right font-numeric tabular-nums font-medium text-[#0f172a] whitespace-nowrap">
                        {item.count.toLocaleString()}
                      </td>
                      <td className="border-b border-[#cbd5e1] px-3 py-2 text-right font-numeric tabular-nums text-[#334155] whitespace-nowrap">
                        {pct}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
            <tfoot className="sticky bottom-0 bg-[#ecfdf5] text-[#064e3b]">
              <tr>
                <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-left font-bold">
                  Total{hasFilter ? ' (Filtered)' : ''}
                </td>
                <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold">
                  {totalFilteredCount.toLocaleString()}
                </td>
                <td className="border-t-2 border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold">
                  {totalFilteredCount > 0 ? '100.00%' : '0.00%'}
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      )}
    </section>
  );
};

export const CombinedSummaryPanel: React.FC<CombinedSummaryPanelProps> = ({
  fileCount,
  totalRows,
  totalErrors,
  hasScannedErrors,
  isScanningErrors,
  duplicateRows,
  customerMappingStats,
  isBuildingCustomerMapping,
  customerMappingProgress,
  isRefreshDisabled = false,
  onRefresh,
  emptyMessage = 'Click Refresh to calculate Combined Summary metrics across the imported Call Details files.',
  hideConversionSummary = false,
  showLifetimeSummary = false,
  customLeadStatusMap,
  recentRangeLabel,
  recentTotalDialed = 0,
  recentTotalAnswered = 0,
  timePeriodBreakdown,
  answerRatioBreakdown,
  categoryBreakdown,
  finalCallStatusBreakdown,
}) => {
  const uniqueCustomers = customerMappingStats?.totalCustomers ?? 0;
  const regularLeads = customerMappingStats?.leadSourceCounts?.mainCohort ?? 0;
  const externalLeads = customerMappingStats?.leadSourceCounts?.allCityCold ?? 0;
  const internalLeads = customerMappingStats?.leadSourceCounts?.notFound ?? 0;
  const totalDialsRaw = customerMappingStats?.totalDialed ?? 0;
  const dialDenominator = totalDialsRaw > 0 ? totalDialsRaw : totalRows;
  const totalAnswered = customerMappingStats?.totalAnswered ?? 0;
  const answerRatioPct =
    dialDenominator > 0 ? `${((totalAnswered / dialDenominator) * 100).toFixed(2)}%` : '0%';

  const recentDialCount = recentTotalDialed || customerMappingStats?.recentTotalDialed || 0;
  const recentAnsCount = recentTotalAnswered || customerMappingStats?.recentTotalAnswered || 0;
  const recentAnsRatioPct =
    recentDialCount > 0 && recentAnsCount > 0
      ? `${((recentAnsCount / recentDialCount) * 100).toFixed(2)}%`
      : '';
  const sum = customerMappingStats?.summary;

  // --- Upper Summary (sum/total aggregation) ---
  const neverCallAgainTotal = sum?.neverCallAgainSum ?? sum?.neverCallAgain ?? 0;
  const outOfAreaTotal = sum?.outOfAreaSum ?? sum?.outOfArea ?? 0;
  // Never Answer sourced from time_period enforcing dials > 15 && answer_count == 0
  const neverAnsweredTotal = sum?.neverAnswerFromTimePeriod ?? sum?.neverAnswer ?? 0;
  const totalOrders = sum?.totalTsOrder ?? 0;
  const conversionRatioPct =
    totalAnswered > 0 ? `${((totalOrders / totalAnswered) * 100).toFixed(2)}%` : '0.00%';
  const [copiedSummary, setCopiedSummary] = useState(false);
  const [copiedAcqRetSummary, setCopiedAcqRetSummary] = useState(false);

  // --- Lower "Telesales Lead Performance Summary" (separate logic using UNIQUE counts) ---
  const perfEndLabel = formatMonthYearFromIsoDate(customerMappingStats?.recentRangeMaxDate);
  const perfTitleLine = 'Telesales Lead Performance Summary';
  const perfPeriodLine = perfEndLabel
    ? `December 2023 to ${perfEndLabel}`
    : 'December 2023';

  const perfNotRecordNowUnique = sum?.notRequiredNowCustomers ?? 0;
  const perfOutOfAreaUnique = sum?.outOfAreaUnique ?? sum?.outOfArea ?? 0;
  const perfNeverCallAgainUnique = sum?.neverCallAgainUnique ?? sum?.neverCallAgain ?? 0;
  const perfNotRecordNowRatioPct =
    uniqueCustomers > 0
      ? `${((perfNotRecordNowUnique / uniqueCustomers) * 100).toFixed(2)}%`
      : '0.00%';
  const perfOutOfAreaRatioPct =
    uniqueCustomers > 0
      ? `${((perfOutOfAreaUnique / uniqueCustomers) * 100).toFixed(2)}%`
      : '0.00%';
  const perfNeverCallAgainRatioPct =
    uniqueCustomers > 0
      ? `${((perfNeverCallAgainUnique / uniqueCustomers) * 100).toFixed(2)}%`
      : '0.00%';

  type PerfRow = {
    metric: string;
    value: string;
    highlight?: 'answer' | 'conversion' | 'danger';
  };

  const perfSummaryRows = useMemo<PerfRow[]>(
    () => [
      { metric: 'Total Unique Customer Calls', value: uniqueCustomers.toLocaleString() },
      { metric: 'Total Dials', value: dialDenominator.toLocaleString() },
      { metric: 'Total Answered', value: totalAnswered.toLocaleString() },
      { metric: 'Answer Ratio', value: answerRatioPct, highlight: 'answer' },
      { metric: '30s+ Count', value: (sum?.totalS30Plus ?? 0).toLocaleString() },
      { metric: '45s+ Count', value: (sum?.totalS45Plus ?? 0).toLocaleString() },
      { metric: '80s+ Count', value: (sum?.totalS80Plus ?? 0).toLocaleString() },
      { metric: 'Morning', value: (sum?.totalMorning ?? 0).toLocaleString() },
      { metric: 'Noon', value: (sum?.totalNoon ?? 0).toLocaleString() },
      { metric: 'Evening', value: (sum?.totalEvening ?? 0).toLocaleString() },
      { metric: 'Order Count', value: (sum?.totalOrderCount ?? 0).toLocaleString() },
      { metric: 'TS Order Total', value: totalOrders.toLocaleString() },
      { metric: 'Conversion Ratio', value: conversionRatioPct, highlight: 'conversion' },
      { metric: 'Not Record Now', value: perfNotRecordNowUnique.toLocaleString() },
      { metric: 'Not Record Now Ratio', value: perfNotRecordNowRatioPct },
      { metric: 'Out of Area', value: perfOutOfAreaUnique.toLocaleString(), highlight: 'danger' },
      { metric: 'Out of Area Ratio', value: perfOutOfAreaRatioPct, highlight: 'danger' },
      { metric: 'Never Call Again', value: perfNeverCallAgainUnique.toLocaleString(), highlight: 'danger' },
      { metric: 'Never Call Again Ratio', value: perfNeverCallAgainRatioPct, highlight: 'danger' },
    ],
    [
      uniqueCustomers,
      dialDenominator,
      totalAnswered,
      answerRatioPct,
      sum?.totalS30Plus,
      sum?.totalS45Plus,
      sum?.totalS80Plus,
      sum?.totalMorning,
      sum?.totalNoon,
      sum?.totalEvening,
      sum?.totalOrderCount,
      totalOrders,
      conversionRatioPct,
      perfNotRecordNowUnique,
      perfNotRecordNowRatioPct,
      perfOutOfAreaUnique,
      perfOutOfAreaRatioPct,
      perfNeverCallAgainUnique,
      perfNeverCallAgainRatioPct,
    ]
  );

  const renderPerfSummaryPngBlob = (): Promise<Blob | null> => {
    return new Promise((resolve) => {
      try {
        const dpr = Math.max(2, Math.min(3, window.devicePixelRatio || 2));
        const fontFamily =
          'Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif';
        const measureCanvas = document.createElement('canvas');
        const mCtx = measureCanvas.getContext('2d');
        if (!mCtx) {
          resolve(null);
          return;
        }

        mCtx.font = `700 13px ${fontFamily}`;
        const titleW = mCtx.measureText(perfTitleLine).width;
        mCtx.font = `500 11px ${fontFamily}`;
        const periodW = mCtx.measureText(perfPeriodLine).width;

        mCtx.font = `600 11.5px ${fontFamily}`;
        let maxMetricW = mCtx.measureText('Metric').width;
        let maxValW = mCtx.measureText('Value').width;
        for (const r of perfSummaryRows) {
          const mw = mCtx.measureText(r.metric).width;
          if (mw > maxMetricW) maxMetricW = mw;
          const vw = mCtx.measureText(r.value).width;
          if (vw > maxValW) maxValW = vw;
        }

        const padX = 14;
        const col1W = Math.ceil(maxMetricW + padX * 2);
        const col2W = Math.max(92, Math.ceil(maxValW + padX * 2));
        const minTotalW = Math.ceil(Math.max(titleW, periodW) + 32);
        const totalW = Math.max(col1W + col2W, minTotalW);
        const finalCol1W =
          totalW > col1W + col2W ? col1W + Math.floor((totalW - (col1W + col2W)) * 0.6) : col1W;
        const finalCol2W = totalW - finalCol1W;

        const bannerH = 44;
        const theadH = 26;
        const rowH = 22;
        const totalH = bannerH + theadH + perfSummaryRows.length * rowH;
        const outerPad = 8;

        const canvas = document.createElement('canvas');
        canvas.width = (totalW + outerPad * 2) * dpr;
        canvas.height = (totalH + outerPad * 2) * dpr;
        const ctx = canvas.getContext('2d');
        if (!ctx) {
          resolve(null);
          return;
        }
        ctx.scale(dpr, dpr);

        // White sheet backdrop
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, totalW + outerPad * 2, totalH + outerPad * 2);

        const ox = outerPad;
        const oy = outerPad;

        // Dark banner header
        const grad = ctx.createLinearGradient(ox, oy, ox + totalW, oy);
        grad.addColorStop(0, '#0f172a');
        grad.addColorStop(1, '#1e3a5f');
        ctx.fillStyle = grad;
        ctx.fillRect(ox, oy, totalW, bannerH);

        ctx.textAlign = 'center';
        ctx.textBaseline = 'middle';
        ctx.fillStyle = '#ffffff';
        ctx.font = `700 13px ${fontFamily}`;
        ctx.fillText(perfTitleLine, ox + totalW / 2, oy + 16);
        ctx.fillStyle = '#cbd5e1';
        ctx.font = `500 11px ${fontFamily}`;
        ctx.fillText(perfPeriodLine, ox + totalW / 2, oy + 32);

        // Column headers (distinct highlighted colors, centered)
        const ty = oy + bannerH;
        ctx.fillStyle = '#1e3a5f';
        ctx.fillRect(ox, ty, finalCol1W, theadH);
        ctx.fillStyle = '#15803d';
        ctx.fillRect(ox + finalCol1W, ty, finalCol2W, theadH);

        ctx.fillStyle = '#ffffff';
        ctx.font = `700 11px ${fontFamily}`;
        ctx.textAlign = 'center';
        ctx.fillText('METRIC', ox + finalCol1W / 2, ty + theadH / 2);
        ctx.fillText('VALUE', ox + finalCol1W + finalCol2W / 2, ty + theadH / 2);

        // Header borders
        ctx.strokeStyle = '#64748b';
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(ox, ty + 0.5);
        ctx.lineTo(ox + totalW, ty + 0.5);
        ctx.moveTo(ox + finalCol1W + 0.5, ty);
        ctx.lineTo(ox + finalCol1W + 0.5, ty + theadH);
        ctx.moveTo(ox, ty + theadH + 0.5);
        ctx.lineTo(ox + totalW, ty + theadH + 0.5);
        ctx.stroke();

        // Data rows
        for (let i = 0; i < perfSummaryRows.length; i++) {
          const row = perfSummaryRows[i];
          const ry = ty + theadH + i * rowH;

          const labelBg =
            row.highlight === 'answer'
              ? '#dbeafe'
              : row.highlight === 'conversion'
                ? '#ede9fe'
                : row.highlight === 'danger'
                  ? '#fee2e2'
                  : i % 2 === 0
                    ? '#f1f5f9'
                    : '#e2e8f0';
          const valBg =
            row.highlight === 'answer'
              ? '#bfdbfe'
              : row.highlight === 'conversion'
                ? '#ddd6fe'
                : row.highlight === 'danger'
                  ? '#fecaca'
                  : i % 2 === 0
                    ? '#ecfdf5'
                    : '#dcfce7';
          const labelColor =
            row.highlight === 'answer'
              ? '#1e3a8a'
              : row.highlight === 'conversion'
                ? '#4c1d95'
                : row.highlight === 'danger'
                  ? '#991b1b'
                  : '#0f172a';
          const valColor =
            row.highlight === 'answer'
              ? '#1d4ed8'
              : row.highlight === 'conversion'
                ? '#6d28d9'
                : row.highlight === 'danger'
                  ? '#dc2626'
                  : '#065f46';

          ctx.fillStyle = labelBg;
          ctx.fillRect(ox, ry, finalCol1W, rowH);
          ctx.fillStyle = valBg;
          ctx.fillRect(ox + finalCol1W, ry, finalCol2W, rowH);

          // Metric label (left-aligned with crisp compact padding)
          ctx.textAlign = 'left';
          ctx.fillStyle = labelColor;
          ctx.font = `${row.highlight ? '700' : '600'} 11.5px ${fontFamily}`;
          ctx.fillText(row.metric, ox + 10, ry + rowH / 2);

          // Value (center-aligned)
          ctx.textAlign = 'center';
          ctx.fillStyle = valColor;
          ctx.font = `700 11.5px ${fontFamily}`;
          ctx.fillText(row.value, ox + finalCol1W + finalCol2W / 2, ry + rowH / 2);

          // Full cell grid borders
          ctx.strokeStyle = '#94a3b8';
          ctx.lineWidth = 1;
          ctx.beginPath();
          ctx.moveTo(ox, ry + rowH - 0.5);
          ctx.lineTo(ox + totalW, ry + rowH - 0.5);
          ctx.moveTo(ox + finalCol1W + 0.5, ry);
          ctx.lineTo(ox + finalCol1W + 0.5, ry + rowH);
          ctx.stroke();
        }

        // Crisp outer reporting border
        ctx.strokeStyle = '#475569';
        ctx.lineWidth = 1.5;
        ctx.strokeRect(ox + 0.5, oy + 0.5, totalW - 1, totalH - 1);

        canvas.toBlob((blob) => resolve(blob), 'image/png');
      } catch {
        resolve(null);
      }
    });
  };

  const handleCopyPerformanceSummary = async () => {
    const blob = await renderPerfSummaryPngBlob();
    if (!blob) return;

    let copiedAsImage = false;
    try {
      if (
        typeof ClipboardItem !== 'undefined' &&
        navigator.clipboard &&
        typeof navigator.clipboard.write === 'function'
      ) {
        await navigator.clipboard.write([new ClipboardItem({ 'image/png': blob })]);
        copiedAsImage = true;
      }
    } catch {
      copiedAsImage = false;
    }

    if (!copiedAsImage) {
      // Fallback: download the crisp PNG screenshot if clipboard image API is blocked
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = 'Telesales_Lead_Performance_Summary.png';
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    }

    setCopiedSummary(true);
    window.setTimeout(() => setCopiedSummary(false), 2000);
  };
  const errorCountDisplay = isScanningErrors
    ? '…'
    : hasScannedErrors
      ? totalErrors.toLocaleString()
      : '0';

  type KpiCardItem = {
    label: string;
    value: string;
    valueColor?: string;
    tone?: 'slate' | 'forest' | 'deepRed' | 'answerBlue' | 'conversionPurple';
  };

  const duplicateRowsCount = duplicateRows ?? customerMappingStats?.duplicateRows ?? 0;

  const row1: KpiCardItem[] = hideConversionSummary
    ? [
        { label: 'Total Row Count', value: totalRows.toLocaleString() },
        { label: 'Total Lead Count', value: uniqueCustomers.toLocaleString() },
        {
          label: 'Duplicate Row',
          value: duplicateRowsCount.toLocaleString(),
          valueColor: duplicateRowsCount > 0 ? 'text-[#0369a1]' : undefined,
        },
        { label: 'Regular Lead', value: regularLeads.toLocaleString() },
        { label: 'External Lead', value: externalLeads.toLocaleString() },
        { label: 'Internal Lead', value: internalLeads.toLocaleString() },
      ]
    : [
        { label: 'Total Files', value: fileCount.toLocaleString() },
        {
          label: 'Total Error Count',
          value: errorCountDisplay,
          valueColor: hasScannedErrors && totalErrors > 0 ? 'text-[#dc2626]' : undefined,
        },
        {
          label: 'Duplicate Rows',
          value: duplicateRowsCount.toLocaleString(),
          valueColor: duplicateRowsCount > 0 ? 'text-[#0369a1]' : undefined,
        },
        { label: 'Regular Lead', value: regularLeads.toLocaleString() },
        { label: 'External Lead', value: externalLeads.toLocaleString() },
        { label: 'Internal Lead', value: internalLeads.toLocaleString() },
      ];

  const notTargetedTotal = sum?.notTargetedCustomerSum ?? sum?.notTargetedCustomer ?? 0;

  const combinerRow1: KpiCardItem[] = [
    { label: 'Total Files', value: fileCount.toLocaleString() },
    { label: 'Total Row Count', value: totalRows.toLocaleString() },
    {
      label: 'Total Error',
      value: errorCountDisplay,
      valueColor: hasScannedErrors && totalErrors > 0 ? 'text-[#dc2626]' : undefined,
    },
    {
      label: 'Duplicate Row',
      value: duplicateRowsCount.toLocaleString(),
      valueColor: duplicateRowsCount > 0 ? 'text-[#0369a1]' : undefined,
    },
    { label: 'Regular Lead', value: regularLeads.toLocaleString() },
    { label: 'External Lead', value: externalLeads.toLocaleString() },
    { label: 'Internal Lead', value: internalLeads.toLocaleString() },
  ];

  const combinerRow2: KpiCardItem[] = [
    { label: 'Total Calls', value: totalRows.toLocaleString(), tone: 'forest' },
    { label: 'Answered Call', value: totalAnswered.toLocaleString(), tone: 'forest' },
    { label: 'Answer Ratio', value: answerRatioPct, tone: 'answerBlue' },
    { label: 'Total Order', value: totalOrders.toLocaleString(), tone: 'forest' },
    { label: 'Conversion Ratio', value: conversionRatioPct, tone: 'conversionPurple' },
  ];

  const combinerRow3: KpiCardItem[] = [
    { label: 'Never Call Again', value: neverCallAgainTotal.toLocaleString(), tone: 'deepRed' },
    { label: 'Out of Area', value: outOfAreaTotal.toLocaleString(), tone: 'deepRed' },
    { label: 'Never Answered', value: neverAnsweredTotal.toLocaleString(), tone: 'deepRed' },
    { label: 'Not Targeted Customer', value: notTargetedTotal.toLocaleString(), tone: 'deepRed' },
  ];

  const topKpiBar: KpiCardItem[] = [
    { label: 'Total Calls', value: totalRows.toLocaleString(), tone: 'forest' },
    { label: 'Answered', value: totalAnswered.toLocaleString(), tone: 'forest' },
    { label: 'Answer Ratio', value: answerRatioPct, tone: 'answerBlue' },
    { label: 'Never Call Again', value: neverCallAgainTotal.toLocaleString(), tone: 'deepRed' },
    { label: 'Out of Area', value: outOfAreaTotal.toLocaleString(), tone: 'deepRed' },
    { label: 'Never Answered', value: neverAnsweredTotal.toLocaleString(), tone: 'deepRed' },
    { label: 'Not Targeted Customer', value: notTargetedTotal.toLocaleString(), tone: 'deepRed' },
  ];

  const renderRowCard = (
    card: KpiCardItem,
    defaultTone: 'slate' | 'forest' | 'deepRed',
    compact = false
  ) => {
    const tone = card.tone ?? defaultTone;
    const cardClass =
      tone === 'answerBlue'
        ? 'border-[#93c5fd] bg-[#eff6ff]'
        : tone === 'conversionPurple'
          ? 'border-[#c4b5fd] bg-[#f5f3ff]'
          : tone === 'deepRed'
            ? 'border-[#fecaca] bg-[#fef2f2]'
            : tone === 'forest'
              ? 'border-[#a7f3d0] bg-[#ecfdf5]'
              : 'border-[#cbd5e1] bg-[#f1f5f9]';
    const labelClass =
      tone === 'answerBlue'
        ? 'text-[#1e40af]'
        : tone === 'conversionPurple'
          ? 'text-[#5b21b6]'
          : tone === 'deepRed'
            ? 'text-[#991b1b]'
            : tone === 'forest'
              ? 'text-[#065f46]'
              : 'text-[#475569]';
    const valClass =
      card.valueColor ??
      (tone === 'answerBlue'
        ? 'text-[#1d4ed8]'
        : tone === 'conversionPurple'
          ? 'text-[#7c3aed]'
          : tone === 'deepRed'
            ? 'text-[#dc2626]'
            : tone === 'forest'
              ? 'text-[#064e3b]'
              : 'text-[#0f172a]');

    return (
      <div
        key={card.label}
        className={`rounded-xl border flex flex-col justify-between shadow-xs min-w-0 ${
          compact ? 'px-3.5 py-3' : 'px-4 py-3.5'
        } ${cardClass}`}
      >
        <div
          title={card.label}
          className={`text-[11px] font-semibold leading-[1.35] truncate ${labelClass}`}
        >
          {card.label}
        </div>
        <div
          className={`mt-1.5 font-numeric font-bold tabular-nums leading-[1.2] truncate ${
            compact ? 'text-xl xl:text-2xl' : 'text-xl sm:text-2xl'
          } ${valClass}`}
        >
          {card.value}
        </div>
      </div>
    );
  };

  const timePeriodRows = timePeriodBreakdown ?? sum?.timePeriodBreakdown ?? [];
  const answerRatioRows = answerRatioBreakdown ?? sum?.answerRatioBreakdown ?? [];
  const categoryRows = categoryBreakdown ?? sum?.categoryBreakdown ?? [];
  const finalCallStatusRows = finalCallStatusBreakdown ?? sum?.finalCallStatusBreakdown ?? [];
  const conversionRatioRows = sum?.conversionRatioBreakdown ?? [];
  const customerStatusRows = useMemo(
    () =>
      [...(sum?.customerStatusBreakdown ?? [])].sort((a, b) => {
        const prioDiff =
          getCustomerStatusSortPriority(a.label, customLeadStatusMap) -
          getCustomerStatusSortPriority(b.label, customLeadStatusMap);
        if (prioDiff !== 0) return prioDiff;
        return b.count - a.count || a.label.localeCompare(b.label);
      }),
    [sum?.customerStatusBreakdown, customLeadStatusMap]
  );

  const renderBreakdownTable = (
    title: string,
    dimensionHeader: string,
    rows: Array<{ label: string; count: number }>,
    emptyNote: string
  ) => (
    <BreakdownSummaryTable
      key={title}
      title={title}
      dimensionHeader={dimensionHeader}
      rows={rows}
      emptyNote={emptyNote}
    />
  );

  return (
    <div className="w-full h-full flex flex-col min-h-0">
      {isBuildingCustomerMapping && customerMappingProgress && (
        <div className="w-full px-6 py-3 border-b border-[#e2e8f0] bg-white shrink-0">
          <div className="flex flex-wrap items-center justify-between gap-2 text-xs mb-1.5">
            <div className="flex items-center gap-2 font-semibold text-[#0f172a]">
              <Loader2 className="h-3.5 w-3.5 text-[#15803d] animate-spin shrink-0" />
              <span>{customerMappingProgress.phase}</span>
            </div>
            <div className="flex items-center gap-3 font-numeric tabular-nums">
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
              style={{ width: `${Math.min(100, Math.max(2, customerMappingProgress.percent))}%` }}
            />
          </div>
        </div>
      )}

      <div className="flex-1 w-full overflow-auto bg-[#f8fafc] px-6 py-5">
        <div className="w-full space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-3 text-xs text-[#64748b]">
              {customerMappingStats && (
                <span className="inline-flex items-center gap-1.5 rounded-lg border border-[#cbd5e1] bg-white px-3 py-1.5 font-medium">
                  <span>Unique Customers:</span>
                  <strong className="font-numeric tabular-nums text-[#0f172a]">
                    {uniqueCustomers.toLocaleString()}
                  </strong>
                </span>
              )}
            </div>

            <button
              type="button"
              disabled={fileCount === 0 || isBuildingCustomerMapping || isRefreshDisabled}
              onClick={onRefresh}
              className="inline-flex items-center gap-1.5 rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-3.5 py-1.5 text-xs font-semibold text-[#0f172a] disabled:opacity-50 cursor-pointer"
            >
              <RefreshCw
                className={`h-3.5 w-3.5 text-[#15803d] ${isBuildingCustomerMapping ? 'animate-spin' : ''}`}
              />
              {isBuildingCustomerMapping ? 'Refreshing…' : 'Refresh'}
            </button>
          </div>

          {!customerMappingStats && !isBuildingCustomerMapping ? (
            <div className="rounded-xl border border-[#e2e8f0] bg-white flex flex-col items-center justify-center p-12 gap-3 text-center">
              <BarChart3 className="h-8 w-8 text-[#15803d]" />
              <p className="text-sm text-[#475569] max-w-md">{emptyMessage}</p>
            </div>
          ) : (
            <div className="w-full space-y-5">
              {hideConversionSummary ? (
                <div className="w-full space-y-3">
                  <div className="w-full grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-3">
                    {row1.map((card) => renderRowCard(card, 'slate'))}
                    <div className="invisible pointer-events-none rounded-xl border border-transparent p-4" aria-hidden="true" />
                  </div>
                  <div className="w-full grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-3">
                    {topKpiBar.map((card) => renderRowCard(card, 'forest'))}
                  </div>
                </div>
              ) : (
                /* Telesales Lead Performance Summary on the left + 3 segmented KPI rows on the right */
                <div className="w-full flex flex-col lg:flex-row items-start gap-5">
                  {/* Copyable / Screenshot-Ready Telesales Lead Performance Summary (Left Side) */}
                  {customerMappingStats && (
                    <div className="inline-flex flex-col w-fit max-w-full space-y-1.5 shrink-0">
                      <div className="flex items-center justify-end">
                        <button
                          type="button"
                          onClick={() => void handleCopyPerformanceSummary()}
                          title="Copy summary as PNG screenshot image"
                          className="inline-flex items-center gap-1.5 rounded-md border border-[#94a3b8] bg-white hover:bg-[#f1f5f9] px-2.5 py-1 text-[11px] font-semibold text-[#0f172a] cursor-pointer shadow-xs transition-colors"
                        >
                          {copiedSummary ? (
                            <>
                              <Check className="h-3 w-3 text-[#15803d]" />
                              <span className="text-[#15803d]">Copied Image</span>
                            </>
                          ) : (
                            <>
                              <Copy className="h-3 w-3 text-[#475569]" />
                              <span>Copy Image</span>
                            </>
                          )}
                        </button>
                      </div>
                      <section className="w-fit max-w-full border border-[#475569] bg-white overflow-hidden shadow-xs">
                        <div className="px-4 py-2 bg-gradient-to-r from-[#0f172a] to-[#1e3a5f] text-white text-center border-b border-[#475569]">
                          <h3 className="text-[13px] font-bold tracking-tight leading-[1.25] whitespace-nowrap">
                            {perfTitleLine}
                          </h3>
                          <p className="text-[11px] font-medium text-[#cbd5e1] leading-[1.25] mt-0.5 whitespace-nowrap">
                            {perfPeriodLine}
                          </p>
                        </div>
                        <table className="w-full border-collapse text-[11.5px] leading-[1.25]">
                          <thead>
                            <tr>
                              <th className="border-b border-r border-[#64748b] bg-[#1e3a5f] text-white px-3 py-1.5 text-center text-[11px] font-bold uppercase tracking-wide whitespace-nowrap">
                                Metric
                              </th>
                              <th className="min-w-[96px] border-b border-[#64748b] bg-[#15803d] text-white px-3 py-1.5 text-center text-[11px] font-bold uppercase tracking-wide whitespace-nowrap">
                                Value
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            {perfSummaryRows.map((row, idx) => {
                              const labelBg =
                                row.highlight === 'answer'
                                  ? 'bg-[#dbeafe]'
                                  : row.highlight === 'conversion'
                                    ? 'bg-[#ede9fe]'
                                    : row.highlight === 'danger'
                                      ? 'bg-[#fee2e2]'
                                      : idx % 2 === 0
                                        ? 'bg-[#f1f5f9]'
                                        : 'bg-[#e2e8f0]';
                              const valBg =
                                row.highlight === 'answer'
                                  ? 'bg-[#bfdbfe]'
                                  : row.highlight === 'conversion'
                                    ? 'bg-[#ddd6fe]'
                                    : row.highlight === 'danger'
                                      ? 'bg-[#fecaca]'
                                      : idx % 2 === 0
                                        ? 'bg-[#ecfdf5]'
                                        : 'bg-[#dcfce7]';
                              const labelColor =
                                row.highlight === 'answer'
                                  ? 'text-[#1e3a8a] font-bold'
                                  : row.highlight === 'conversion'
                                    ? 'text-[#4c1d95] font-bold'
                                    : row.highlight === 'danger'
                                      ? 'text-[#991b1b] font-bold'
                                      : 'text-[#0f172a] font-semibold';
                              const valColor =
                                row.highlight === 'answer'
                                  ? 'text-[#1d4ed8] font-bold'
                                  : row.highlight === 'conversion'
                                    ? 'text-[#6d28d9] font-bold'
                                    : row.highlight === 'danger'
                                      ? 'text-[#dc2626] font-bold'
                                      : 'text-[#065f46] font-bold';
                              return (
                                <tr key={row.metric}>
                                  <td
                                    className={`border-b border-r border-[#94a3b8] px-3 py-1 text-left whitespace-nowrap ${labelBg} ${labelColor}`}
                                  >
                                    {row.metric}
                                  </td>
                                  <td
                                    className={`border-b border-[#94a3b8] px-3 py-1 text-center font-numeric tabular-nums whitespace-nowrap ${valBg} ${valColor}`}
                                  >
                                    {row.value}
                                  </td>
                                </tr>
                              );
                            })}
                          </tbody>
                        </table>
                      </section>
                    </div>
                  )}

                  {/* Segmented Summary Metrics (Right Side) */}
                  <div className="flex-1 min-w-0 w-full space-y-3.5">
                    {/* First Segment / Row — 7 items */}
                    <section className="w-full rounded-xl border border-[#e2e8f0] bg-white p-3.5 shadow-xs">
                      <div className="w-full grid grid-cols-2 sm:grid-cols-4 xl:grid-cols-7 gap-3">
                        {combinerRow1.map((card) => renderRowCard(card, 'slate', true))}
                      </div>
                    </section>

                    {/* Second Segment / Row — 5 items + 1 empty slot */}
                    <section className="w-full rounded-xl border border-[#e2e8f0] bg-white p-3.5 shadow-xs">
                      <div className="w-full grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-6 gap-3">
                        {combinerRow2.map((card) => renderRowCard(card, 'forest', true))}
                        <div
                          className="hidden sm:block invisible pointer-events-none rounded-xl border border-transparent px-3.5 py-3"
                          aria-hidden="true"
                        />
                      </div>
                    </section>

                    {/* Third / Lower Segment / Row — 4 items + 2 empty slots */}
                    <section className="w-full rounded-xl border border-[#e2e8f0] bg-white p-3.5 shadow-xs">
                      <div className="w-full grid grid-cols-2 sm:grid-cols-3 xl:grid-cols-6 gap-3">
                        {combinerRow3.map((card) => renderRowCard(card, 'deepRed', true))}
                        <div
                          className="hidden sm:block invisible pointer-events-none rounded-xl border border-transparent px-3.5 py-3"
                          aria-hidden="true"
                        />
                        <div
                          className="hidden sm:block invisible pointer-events-none rounded-xl border border-transparent px-3.5 py-3"
                          aria-hidden="true"
                        />
                      </div>
                    </section>
                  </div>
                </div>
              )}

              {/* Period Summary Section (4 Period-Scoped Required Summaries) */}
              {(() => {
                const rcLabel = recentRangeLabel ?? customerMappingStats?.recentRangeLabel;
                const rcStartDate = customerMappingStats?.recentRangeStartDate ?? '';
                const rcEndDate = customerMappingStats?.recentRangeEndDate ?? '';
                const rSummary = customerMappingStats?.recentSummary;
                if (!rcLabel) return null;
                return (
                  <div className="w-full space-y-4 pt-2">
                    <div className="rounded-xl border border-[#a7f3d0] bg-[#ecfdf5] px-5 py-3.5 flex flex-wrap items-center justify-between gap-3 shadow-xs">
                      <div className="flex flex-wrap items-center gap-2 text-xs sm:text-sm font-bold text-[#065f46]">
                        <span>Period Summary ({rcLabel}):</span>
                        <span className="font-numeric tabular-nums text-[#047857]">
                          {rcStartDate || 'Start'} to {rcEndDate || 'End'}
                        </span>
                      </div>
                      <div className="flex flex-wrap items-center gap-2 text-[11px] font-semibold text-[#047857]">
                        <span className="bg-white px-2.5 py-1 rounded-lg border border-[#a7f3d0] font-numeric tabular-nums">
                          Dial Required: {recentDialCount.toLocaleString()}
                        </span>
                        <span className="bg-white px-2.5 py-1 rounded-lg border border-[#a7f3d0] font-numeric tabular-nums">
                          Answer Required: {recentAnsCount.toLocaleString()}
                        </span>
                        {recentAnsRatioPct && (
                          <span className="bg-white px-2.5 py-1 rounded-lg border border-[#a7f3d0] font-numeric tabular-nums text-[#1d4ed8]">
                            Answer Ratio Required: {recentAnsRatioPct}
                          </span>
                        )}
                      </div>
                    </div>

                    <div className="w-full grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
                      {renderBreakdownTable(
                        'Time Period Wise Summary (Required)',
                        'Time Period Required',
                        rSummary?.timePeriodBreakdown ?? [],
                        'No period time period data available.'
                      )}
                      {renderBreakdownTable(
                        'Answer Ratio Wise Summary (Required)',
                        'Answer Ratio Required',
                        rSummary?.answerRatioBreakdown ?? [],
                        'No period answer ratio data available.'
                      )}
                      {renderBreakdownTable(
                        'Category Wise Summary (Required)',
                        'Category Required',
                        rSummary?.categoryBreakdown ?? [],
                        'No period category data available.'
                      )}
                    </div>
                    <div className="w-full grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
                      {renderBreakdownTable(
                        'Final Call Status Wise Summary (Required)',
                        'Final Call Status Required',
                        rSummary?.finalCallStatusBreakdown ?? [],
                        'No period call status data available.'
                      )}
                    </div>
                  </div>
                );
              })()}

              {/* Lifetime / Total Date Range Section */}
              <div className="w-full space-y-4 pt-2">
                <div className="rounded-xl border border-[#cbd5e1] bg-[#f1f5f9] px-5 py-3 flex flex-wrap items-center justify-between gap-3 shadow-xs">
                  <div className="flex flex-wrap items-center gap-2 text-xs sm:text-sm font-bold text-[#0f172a]">
                    <span>Lifetime / Total Date Range</span>
                    {customerMappingStats?.recentRangeMinDate &&
                      customerMappingStats?.recentRangeMaxDate && (
                        <span className="font-numeric tabular-nums text-[#475569]">
                          ({customerMappingStats.recentRangeMinDate} to{' '}
                          {customerMappingStats.recentRangeMaxDate})
                        </span>
                      )}
                  </div>
                  <span className="text-[11px] font-semibold text-[#475569] bg-white px-2.5 py-1 rounded-lg border border-[#cbd5e1]">
                    All-time dataset summary
                  </span>
                </div>

                <div className="w-full grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
                  {renderBreakdownTable(
                    'Time Period Wise',
                    'Time Period',
                    timePeriodRows,
                    'No time period data available.'
                  )}
                  {renderBreakdownTable(
                    'Answer Ratio Wise',
                    'Answer Ratio',
                    answerRatioRows,
                    'No answer ratio data available.'
                  )}
                  {renderBreakdownTable(
                    'Category Wise',
                    'Category',
                    categoryRows,
                    'No category data available.'
                  )}
                </div>
                <div className="w-full grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
                  {renderBreakdownTable(
                    'Final Call Status Wise',
                    'Final Call Status',
                    finalCallStatusRows,
                    'No call status data available.'
                  )}
                  {!hideConversionSummary &&
                    renderBreakdownTable(
                      'Lead Conversion Ratio Wise',
                      'Conversion Ratio',
                      conversionRatioRows,
                      'No non-blank lead conversion ratio values found.'
                    )}
                  {renderBreakdownTable(
                    'Customer Status Details Wise',
                    'Customer Status',
                    customerStatusRows,
                    'No customer status details available.'
                  )}
                </div>
              </div>

              {showLifetimeSummary && customerMappingStats?.summary?.lifetimeSummary && (() => {
                const lt = customerMappingStats.summary.lifetimeSummary;
                const extBuckets = lt.externalSubBuckets ?? [];
                const monthLabel = formatMonthYearFromIsoDate(
                  customerMappingStats?.recentRangeMaxDate ||
                    customerMappingStats?.recentRangeEndDate ||
                    customerMappingStats?.recentRangeMinDate
                );
                const acqRetTitle = monthLabel
                  ? `${monthLabel} — Customer Acquisition vs Retention Customer Performance Summary`
                  : 'Customer Acquisition vs Retention Customer Performance Summary';

                const formatCount = (rowCount: number, val: number) =>
                  rowCount > 0 ? val.toLocaleString() : '';
                const formatNcaOoa = (rowCount: number, val: number) =>
                  rowCount > 0 && val > 0 ? val.toLocaleString() : '';
                const formatAnsRatio = (rowCount: number, dial: number, answer: number) =>
                  rowCount > 0 && dial > 0 ? `${((answer / dial) * 100).toFixed(2)}%` : '';
                const formatTsOrder = (rowCount: number, tsOrder: number | null) =>
                  rowCount > 0 && tsOrder !== null ? tsOrder.toLocaleString() : '';
                const formatConvRatio = (
                  rowCount: number,
                  answer: number,
                  tsOrder: number | null
                ) =>
                  rowCount > 0 && answer > 0 && tsOrder !== null
                    ? `${((tsOrder / answer) * 100).toFixed(2)}%`
                    : '';

                const grandRowCount =
                  lt.regularCustomer.rowCount +
                  lt.internalAcquisition.rowCount +
                  lt.externalAcquisition.rowCount;
                const grandDial =
                  lt.regularCustomer.dial +
                  lt.internalAcquisition.dial +
                  lt.externalAcquisition.dial;
                const grandAnswer =
                  lt.regularCustomer.answer +
                  lt.internalAcquisition.answer +
                  lt.externalAcquisition.answer;
                const grandHasTs =
                  lt.regularCustomer.tsOrder !== null ||
                  lt.internalAcquisition.tsOrder !== null ||
                  lt.externalAcquisition.tsOrder !== null;
                const grandTsOrder = grandHasTs
                  ? (lt.regularCustomer.tsOrder ?? 0) +
                    (lt.internalAcquisition.tsOrder ?? 0) +
                    (lt.externalAcquisition.tsOrder ?? 0)
                  : null;
                const grandNcaOoa =
                  lt.regularCustomer.neverCallAgainOutOfArea +
                  lt.internalAcquisition.neverCallAgainOutOfArea +
                  lt.externalAcquisition.neverCallAgainOutOfArea;

                const handleCopyAcqRetSummary = async () => {
                  const rowToTsv = (
                    category: string,
                    segment: string,
                    rowCount: number,
                    dial: number,
                    answer: number,
                    tsOrder: number | null,
                    ncaOoa: number
                  ) =>
                    [
                      category,
                      segment,
                      formatCount(rowCount, dial),
                      formatCount(rowCount, answer),
                      formatAnsRatio(rowCount, dial, answer),
                      formatTsOrder(rowCount, tsOrder),
                      formatConvRatio(rowCount, answer, tsOrder),
                      formatNcaOoa(rowCount, ncaOoa),
                    ].join('\t');

                  const lines: string[] = [
                    acqRetTitle,
                    [
                      'Category',
                      'Segment',
                      'Dial',
                      'Answer',
                      'Answer Ratio',
                      'TS Order',
                      'Conversion Ratio',
                      'Never Call Again / Out of Area',
                    ].join('\t'),
                    ...lt.regularSubBuckets.map((b) =>
                      rowToTsv(
                        'Retention Customer',
                        b.label,
                        b.rowCount,
                        b.dial,
                        b.answer,
                        b.tsOrder,
                        b.neverCallAgainOutOfArea
                      )
                    ),
                    rowToTsv(
                      'Retention Customer',
                      'Subtotal',
                      lt.regularCustomer.rowCount,
                      lt.regularCustomer.dial,
                      lt.regularCustomer.answer,
                      lt.regularCustomer.tsOrder,
                      lt.regularCustomer.neverCallAgainOutOfArea
                    ),
                    rowToTsv(
                      'Internal Acquisition Customer',
                      'Created=0',
                      lt.internalAcquisition.rowCount,
                      lt.internalAcquisition.dial,
                      lt.internalAcquisition.answer,
                      lt.internalAcquisition.tsOrder,
                      lt.internalAcquisition.neverCallAgainOutOfArea
                    ),
                    ...extBuckets.map((b) =>
                      rowToTsv(
                        'External Acquisition Customer',
                        b.label,
                        b.rowCount,
                        b.dial,
                        b.answer,
                        b.tsOrder,
                        b.neverCallAgainOutOfArea
                      )
                    ),
                    ...(extBuckets.length > 0
                      ? [
                          rowToTsv(
                            'External Acquisition Customer',
                            'Subtotal',
                            lt.externalAcquisition.rowCount,
                            lt.externalAcquisition.dial,
                            lt.externalAcquisition.answer,
                            lt.externalAcquisition.tsOrder,
                            lt.externalAcquisition.neverCallAgainOutOfArea
                          ),
                        ]
                      : []),
                    rowToTsv(
                      'Grand Total',
                      'All Customers',
                      grandRowCount,
                      grandDial,
                      grandAnswer,
                      grandTsOrder,
                      grandNcaOoa
                    ),
                  ];
                  const tsv = lines.join('\n');
                  try {
                    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
                      await navigator.clipboard.writeText(tsv);
                    } else {
                      const ta = document.createElement('textarea');
                      ta.value = tsv;
                      ta.style.position = 'fixed';
                      ta.style.opacity = '0';
                      document.body.appendChild(ta);
                      ta.select();
                      document.execCommand('copy');
                      document.body.removeChild(ta);
                    }
                    setCopiedAcqRetSummary(true);
                    window.setTimeout(() => setCopiedAcqRetSummary(false), 2000);
                  } catch {
                    // Ignore clipboard errors silently
                  }
                };

                const renderMetricCells = (
                  rowCount: number,
                  dial: number,
                  answer: number,
                  tsOrder: number | null,
                  ncaOoa: number,
                  bold = false
                ) => {
                  const numCls = `border-b border-r border-[#e2e8f0] px-3 py-1.5 text-right font-numeric tabular-nums whitespace-nowrap ${
                    bold ? 'font-bold text-[#0f172a]' : 'text-[#334155]'
                  }`;
                  const lastCls = `border-b border-[#e2e8f0] px-3 py-1.5 text-right font-numeric tabular-nums whitespace-nowrap ${
                    bold ? 'font-bold text-[#0f172a]' : 'text-[#334155]'
                  }`;
                  return (
                    <>
                      <td className={numCls}>{formatCount(rowCount, dial)}</td>
                      <td className={numCls}>{formatCount(rowCount, answer)}</td>
                      <td className={numCls}>{formatAnsRatio(rowCount, dial, answer)}</td>
                      <td className={numCls}>{formatTsOrder(rowCount, tsOrder)}</td>
                      <td className={numCls}>{formatConvRatio(rowCount, answer, tsOrder)}</td>
                      <td className={lastCls}>{formatNcaOoa(rowCount, ncaOoa)}</td>
                    </>
                  );
                };

                return (
                  <div className="w-full pt-2">
                    <div className="w-full rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
                      <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2.5 border-b border-[#cbd5e1] bg-[#f1f5f9]">
                        <div className="flex flex-wrap items-center gap-2 text-xs sm:text-sm font-bold text-[#0f172a]">
                          <span>{acqRetTitle}</span>
                          {customerMappingStats?.recentRangeMinDate &&
                            customerMappingStats?.recentRangeMaxDate && (
                              <span className="font-numeric tabular-nums font-medium text-[#475569]">
                                ({customerMappingStats.recentRangeMinDate} to{' '}
                                {customerMappingStats.recentRangeMaxDate})
                              </span>
                            )}
                        </div>
                        <button
                          type="button"
                          onClick={() => void handleCopyAcqRetSummary()}
                          title="Copy full summary table (tab-separated for Excel / Sheets)"
                          className="inline-flex items-center gap-1.5 rounded-md border border-[#94a3b8] bg-white hover:bg-[#f8fafc] px-2.5 py-1 text-[11px] font-semibold text-[#0f172a] cursor-pointer shadow-xs transition-colors shrink-0"
                        >
                          {copiedAcqRetSummary ? (
                            <>
                              <Check className="h-3 w-3 text-[#15803d]" />
                              <span className="text-[#15803d]">Copied</span>
                            </>
                          ) : (
                            <>
                              <Copy className="h-3 w-3 text-[#475569]" />
                              <span>Copy</span>
                            </>
                          )}
                        </button>
                      </div>

                      <div className="overflow-x-auto">
                        <table className="w-full border-collapse text-xs">
                          <thead className="bg-[#e2e8f0] text-[#0f172a]">
                            <tr>
                              <th className="w-px border-b border-r border-[#cbd5e1] px-3 py-2 text-left font-semibold whitespace-nowrap">
                                Category
                              </th>
                              <th className="border-b border-r border-[#cbd5e1] px-3 py-2 text-left font-semibold whitespace-nowrap">
                                Segment
                              </th>
                              <th className="w-px border-b border-r border-[#cbd5e1] px-3 py-2 text-right font-semibold whitespace-nowrap">
                                Dial
                              </th>
                              <th className="w-px border-b border-r border-[#cbd5e1] px-3 py-2 text-right font-semibold whitespace-nowrap">
                                Answer
                              </th>
                              <th className="w-px border-b border-r border-[#cbd5e1] px-3 py-2 text-right font-semibold whitespace-nowrap">
                                Answer Ratio
                              </th>
                              <th className="w-px border-b border-r border-[#cbd5e1] px-3 py-2 text-right font-semibold whitespace-nowrap">
                                TS Order
                              </th>
                              <th className="w-px border-b border-r border-[#cbd5e1] px-3 py-2 text-right font-semibold whitespace-nowrap">
                                Conversion Ratio
                              </th>
                              <th className="w-px border-b border-[#cbd5e1] px-3 py-2 text-right font-semibold whitespace-nowrap">
                                Never Call Again / Out of Area
                              </th>
                            </tr>
                          </thead>
                          <tbody>
                            {/* Retention Customer — merged Category cell spanning its 6 exact segments */}
                            {lt.regularSubBuckets.map((bucket, idx) => (
                              <tr key={bucket.key} className="hover:bg-[#f8fafc]">
                                {idx === 0 && (
                                  <td
                                    rowSpan={lt.regularSubBuckets.length}
                                    className="border-b border-r border-[#cbd5e1] bg-[#f8fafc] px-3 py-1.5 align-middle font-bold text-[#0f172a] whitespace-nowrap"
                                  >
                                    Retention Customer
                                  </td>
                                )}
                                <td className="border-b border-r border-[#e2e8f0] px-3 py-1.5 text-[#334155] whitespace-nowrap">
                                  {bucket.label}
                                </td>
                                {renderMetricCells(
                                  bucket.rowCount,
                                  bucket.dial,
                                  bucket.answer,
                                  bucket.tsOrder,
                                  bucket.neverCallAgainOutOfArea
                                )}
                              </tr>
                            ))}

                            {/* Retention Customer Subtotal */}
                            <tr className="bg-[#f1f5f9]/80">
                              <td className="border-b border-r border-[#cbd5e1] px-3 py-1.5 font-semibold text-[#0f172a] whitespace-nowrap">
                                Retention Customer
                              </td>
                              <td className="border-b border-r border-[#e2e8f0] px-3 py-1.5 font-semibold text-[#475569] whitespace-nowrap">
                                Subtotal
                              </td>
                              {renderMetricCells(
                                lt.regularCustomer.rowCount,
                                lt.regularCustomer.dial,
                                lt.regularCustomer.answer,
                                lt.regularCustomer.tsOrder,
                                lt.regularCustomer.neverCallAgainOutOfArea,
                                true
                              )}
                            </tr>

                            {/* Internal Acquisition Customer (Created=0 only) */}
                            <tr className="bg-[#eff6ff]/40 hover:bg-[#eff6ff]/70">
                              <td className="border-b border-r border-[#cbd5e1] px-3 py-1.5 font-bold text-[#0f172a] whitespace-nowrap">
                                Internal Acquisition Customer
                              </td>
                              <td className="border-b border-r border-[#e2e8f0] px-3 py-1.5 font-medium text-[#334155] whitespace-nowrap">
                                Created=0
                              </td>
                              {renderMetricCells(
                                lt.internalAcquisition.rowCount,
                                lt.internalAcquisition.dial,
                                lt.internalAcquisition.answer,
                                lt.internalAcquisition.tsOrder,
                                lt.internalAcquisition.neverCallAgainOutOfArea,
                                true
                              )}
                            </tr>

                            {/* External Acquisition Customer — dynamically populated from remaining unique Lead_Status values */}
                            {extBuckets.length === 0 ? (
                              <tr className="hover:bg-[#f8fafc]">
                                <td className="border-b border-r border-[#cbd5e1] bg-[#f8fafc] px-3 py-1.5 font-bold text-[#0f172a] whitespace-nowrap">
                                  External Acquisition Customer
                                </td>
                                <td className="border-b border-r border-[#e2e8f0] px-3 py-1.5 text-[#94a3b8] italic whitespace-nowrap">
                                  No external Lead_Status values
                                </td>
                                {renderMetricCells(0, 0, 0, null, 0)}
                              </tr>
                            ) : (
                              <>
                                {extBuckets.map((bucket, idx) => (
                                  <tr key={bucket.key} className="hover:bg-[#f8fafc]">
                                    {idx === 0 && (
                                      <td
                                        rowSpan={extBuckets.length}
                                        className="border-b border-r border-[#cbd5e1] bg-[#f8fafc] px-3 py-1.5 align-middle font-bold text-[#0f172a] whitespace-nowrap"
                                      >
                                        External Acquisition Customer
                                      </td>
                                    )}
                                    <td className="border-b border-r border-[#e2e8f0] px-3 py-1.5 text-[#334155] whitespace-nowrap">
                                      {bucket.label}
                                    </td>
                                    {renderMetricCells(
                                      bucket.rowCount,
                                      bucket.dial,
                                      bucket.answer,
                                      bucket.tsOrder,
                                      bucket.neverCallAgainOutOfArea
                                    )}
                                  </tr>
                                ))}
                                <tr className="bg-[#f1f5f9]/80">
                                  <td className="border-b border-r border-[#cbd5e1] px-3 py-1.5 font-semibold text-[#0f172a] whitespace-nowrap">
                                    External Acquisition Customer
                                  </td>
                                  <td className="border-b border-r border-[#e2e8f0] px-3 py-1.5 font-semibold text-[#475569] whitespace-nowrap">
                                    Subtotal
                                  </td>
                                  {renderMetricCells(
                                    lt.externalAcquisition.rowCount,
                                    lt.externalAcquisition.dial,
                                    lt.externalAcquisition.answer,
                                    lt.externalAcquisition.tsOrder,
                                    lt.externalAcquisition.neverCallAgainOutOfArea,
                                    true
                                  )}
                                </tr>
                              </>
                            )}
                          </tbody>
                          <tfoot className="bg-[#ecfdf5] text-[#064e3b]">
                            <tr>
                              <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 font-bold whitespace-nowrap">
                                Grand Total
                              </td>
                              <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 font-semibold whitespace-nowrap">
                                All Customers
                              </td>
                              <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold whitespace-nowrap">
                                {formatCount(grandRowCount, grandDial)}
                              </td>
                              <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold whitespace-nowrap">
                                {formatCount(grandRowCount, grandAnswer)}
                              </td>
                              <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold whitespace-nowrap">
                                {formatAnsRatio(grandRowCount, grandDial, grandAnswer)}
                              </td>
                              <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold whitespace-nowrap">
                                {formatTsOrder(grandRowCount, grandTsOrder)}
                              </td>
                              <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold whitespace-nowrap">
                                {formatConvRatio(grandRowCount, grandAnswer, grandTsOrder)}
                              </td>
                              <td className="border-t-2 border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold whitespace-nowrap">
                                {formatNcaOoa(grandRowCount, grandNcaOoa)}
                              </td>
                            </tr>
                          </tfoot>
                        </table>
                      </div>
                    </div>
                  </div>
                );
              })()}
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
