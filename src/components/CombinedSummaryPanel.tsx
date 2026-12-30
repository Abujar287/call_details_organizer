import React, { useEffect, useMemo, useState } from 'react';
import { BarChart3, Loader2, RefreshCw } from 'lucide-react';
import type { CustomerMappingSummaryStats } from '../types/schema';
import {
  getCustomerStatusSortPriority,
  type LeadStatusMapping,
} from '../utils/leadStatusMapping';
import { formatDuration } from '../utils/formatters';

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
  customLeadStatusMap?: LeadStatusMapping;
  recentRangeLabel?: string | null;
  recentTotalDialed?: number;
  recentTotalAnswered?: number;
  timePeriodBreakdown?: Array<{ label: string; count: number }>;
  answerRatioBreakdown?: Array<{ label: string; count: number }>;
  categoryBreakdown?: Array<{ label: string; count: number }>;
  finalCallStatusBreakdown?: Array<{ label: string; count: number }>;
}

const SummaryElapsedTimer: React.FC<{ startedAt?: number }> = ({ startedAt }) => {
  const [now, setNow] = useState(() => Date.now());
  useEffect(() => {
    if (!startedAt) return;
    const id = window.setInterval(() => setNow(Date.now()), 250);
    return () => window.clearInterval(id);
  }, [startedAt]);
  if (!startedAt) return null;
  const elapsed = Math.max(0, now - startedAt);
  return <span className="font-numeric tabular-nums text-[#64748b]">{formatDuration(elapsed)}</span>;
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
  const neverCallAgain = sum?.neverCallAgain ?? 0;
  const outOfArea = sum?.outOfArea ?? 0;
  const neverAnswered = sum?.neverAnswer ?? 0;
  const totalOrders = sum?.totalTsOrder ?? 0;
  const conversionRatioPct =
    totalAnswered > 0 ? `${((totalOrders / totalAnswered) * 100).toFixed(2)}%` : '0%';
  const errorCountDisplay = isScanningErrors
    ? '…'
    : hasScannedErrors
      ? totalErrors.toLocaleString()
      : '0';

  type KpiCardItem = {
    label: string;
    value: string;
    valueColor?: string;
    tone?: 'slate' | 'forest' | 'deepRed';
  };

  const duplicateRowsCount = duplicateRows ?? customerMappingStats?.duplicateRows ?? 0;

  const row1: KpiCardItem[] = [
    { label: 'Total Files', value: fileCount.toLocaleString() },
    { label: 'Total Rows', value: totalRows.toLocaleString() },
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

  const statusCards: KpiCardItem[] = [
    { label: 'Never Call Again', value: neverCallAgain.toLocaleString(), tone: 'deepRed' },
    { label: 'Out of Area', value: outOfArea.toLocaleString(), tone: 'deepRed' },
    { label: 'Never Answer', value: neverAnswered.toLocaleString(), tone: 'deepRed' },
  ];

  const callMetricCards: KpiCardItem[] = hideConversionSummary
    ? [
        { label: 'Total Calls', value: totalRows.toLocaleString(), tone: 'forest' },
        { label: 'Answer', value: totalAnswered.toLocaleString(), tone: 'forest' },
        {
          label: 'Answer Ratio',
          value: answerRatioPct,
          valueColor: 'text-[#1d4ed8]',
          tone: 'forest',
        },
        ...statusCards,
      ]
    : [
        { label: 'Total Calls', value: totalRows.toLocaleString(), tone: 'forest' },
        { label: 'Answer', value: totalAnswered.toLocaleString(), tone: 'forest' },
        {
          label: 'Answer Ratio',
          value: answerRatioPct,
          valueColor: 'text-[#1d4ed8]',
          tone: 'forest',
        },
        {
          label: 'Total Orders',
          value: totalOrders.toLocaleString(),
          tone: 'forest',
        },
        {
          label: 'Conversion Ratio',
          value: conversionRatioPct,
          valueColor: 'text-[#1d4ed8]',
          tone: 'forest',
        },
      ];

  const renderRowCard = (
    card: KpiCardItem,
    defaultTone: 'slate' | 'forest' | 'deepRed'
  ) => {
    const tone = card.tone ?? defaultTone;
    const cardClass =
      tone === 'deepRed'
        ? 'border-[#e2e8f0] bg-white'
        : tone === 'forest'
          ? 'border-[#a7f3d0] bg-[#ecfdf5]'
          : 'border-[#cbd5e1] bg-[#f1f5f9]';
    const labelClass =
      tone === 'deepRed'
        ? 'text-[#64748b]'
        : tone === 'forest'
          ? 'text-[#065f46]'
          : 'text-[#475569]';
    const valClass =
      card.valueColor ??
      (tone === 'deepRed'
        ? 'text-[#dc2626]'
        : tone === 'forest'
          ? 'text-[#064e3b]'
          : 'text-[#0f172a]');

    return (
      <div
        key={card.label}
        className={`rounded-xl border px-5 py-5 flex flex-col justify-between shadow-xs ${cardClass}`}
      >
        <div className={`text-xs font-semibold leading-[1.45] truncate ${labelClass}`}>
          {card.label}
        </div>
        <div
          className={`mt-2 font-numeric text-2xl sm:text-3xl font-bold tabular-nums leading-[1.25] ${valClass}`}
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
  ) => {
    const totalCount = rows.reduce((acc, r) => acc + r.count, 0);
    return (
      <section
        key={title}
        className="rounded-xl border border-[#94a3b8] bg-white overflow-hidden flex flex-col shadow-xs"
      >
        <div className="flex items-center justify-between gap-2 px-4 py-2.5 border-b border-[#cbd5e1] bg-[#f1f5f9] shrink-0">
          <h3 className="text-xs sm:text-sm font-semibold text-[#0f172a] leading-[1.4]">
            {title}
          </h3>
          <span className="font-numeric tabular-nums text-[11px] font-medium text-[#475569]">
            {rows.length.toLocaleString()} group
          </span>
        </div>

        {rows.length === 0 || totalCount === 0 ? (
          <div className="px-4 py-8 text-center text-xs text-[#64748b]">
            {emptyNote}
          </div>
        ) : (
          <div className="overflow-auto max-h-[340px]">
            <table className="w-full border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-[#e2e8f0] text-[#0f172a]">
                <tr>
                  <th className="border-b border-r border-[#cbd5e1] px-3 py-2 text-center font-semibold whitespace-nowrap">
                    {dimensionHeader}
                  </th>
                  <th className="w-32 border-b border-r border-[#cbd5e1] px-3 py-2 text-center font-semibold whitespace-nowrap">
                    Customer Count
                  </th>
                  <th className="w-24 border-b border-[#cbd5e1] px-3 py-2 text-center font-semibold whitespace-nowrap">
                    Ratio
                  </th>
                </tr>
              </thead>
              <tbody>
                {rows.map((item) => {
                  const pct =
                    totalCount > 0
                      ? `${((item.count / totalCount) * 100).toFixed(2)}%`
                      : '0%';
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
                })}
              </tbody>
              <tfoot className="sticky bottom-0 bg-[#ecfdf5] text-[#064e3b]">
                <tr>
                  <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-left font-bold">
                    Total
                  </td>
                  <td className="border-t-2 border-r border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold">
                    {totalCount.toLocaleString()}
                  </td>
                  <td className="border-t-2 border-[#6ee7b7] px-3 py-2 text-right font-numeric tabular-nums font-bold">
                    100.00%
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </section>
    );
  };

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
              <SummaryElapsedTimer startedAt={customerMappingProgress.startedAt} />
              <span className="font-bold text-[#15803d]">
                {customerMappingProgress.percent}%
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
              {/* Row 1: Files, Duplicates & Leads Overview (Neutral Slate Tint) */}
              <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-4">
                {row1.map((card) => renderRowCard(card, 'slate'))}
              </div>

              {/* Row 2: Call Performance (+ Total Orders & Conversion Ratio for Combined and Organized File only) */}
              <div
                className={`grid gap-4 ${
                  hideConversionSummary
                    ? 'grid-cols-2 sm:grid-cols-3 lg:grid-cols-6'
                    : 'grid-cols-2 sm:grid-cols-3 lg:grid-cols-5'
                }`}
              >
                {callMetricCards.map((card) => renderRowCard(card, 'forest'))}
              </div>

              {/* Status Outcomes Row (Combined and Organized File only — rendered ONCE above Period Summary, no duplicate below) */}
              {!hideConversionSummary && (
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-4">
                  {statusCards.map((card) => renderRowCard(card, 'deepRed'))}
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
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
