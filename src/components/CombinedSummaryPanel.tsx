import React, { useEffect, useMemo, useState } from 'react';
import { BarChart3, Check, Copy, Loader2, RefreshCw } from 'lucide-react';
import type { CustomerMappingSummaryStats } from '../types/schema';
import {
  getCustomerStatusSortPriority,
  type LeadStatusMapping,
} from '../utils/leadStatusMapping';
import { formatDuration, formatProgressPct } from '../utils/formatters';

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

  // --- Upper Summary (sum/total aggregation) ---
  const neverCallAgainTotal = sum?.neverCallAgainSum ?? sum?.neverCallAgain ?? 0;
  const outOfAreaTotal = sum?.outOfAreaSum ?? sum?.outOfArea ?? 0;
  // Never Answer sourced from time_period enforcing dials > 15 && answer_count == 0
  const neverAnsweredTotal = sum?.neverAnswerFromTimePeriod ?? sum?.neverAnswer ?? 0;
  const totalOrders = sum?.totalTsOrder ?? 0;
  const conversionRatioPct =
    totalAnswered > 0 ? `${((totalOrders / totalAnswered) * 100).toFixed(2)}%` : '0.00%';
  const [copiedSummary, setCopiedSummary] = useState(false);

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

  const row1: KpiCardItem[] = [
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

  const topKpiBar: KpiCardItem[] = hideConversionSummary
    ? [
        { label: 'Total Calls', value: totalRows.toLocaleString(), tone: 'forest' },
        { label: 'Answered', value: totalAnswered.toLocaleString(), tone: 'forest' },
        { label: 'Answer Ratio', value: answerRatioPct, tone: 'answerBlue' },
        { label: 'Never Call Again', value: neverCallAgainTotal.toLocaleString(), tone: 'deepRed' },
        { label: 'Out of Area', value: outOfAreaTotal.toLocaleString(), tone: 'deepRed' },
        { label: 'Never Answered', value: neverAnsweredTotal.toLocaleString(), tone: 'deepRed' },
        { label: 'Not Targeted Customer', value: notTargetedTotal.toLocaleString(), tone: 'deepRed' },
      ]
    : [
        { label: 'Total Calls', value: totalRows.toLocaleString(), tone: 'forest' },
        { label: 'Answered', value: totalAnswered.toLocaleString(), tone: 'forest' },
        { label: 'Answer Ratio', value: answerRatioPct, tone: 'answerBlue' },
        { label: 'Total Orders', value: totalOrders.toLocaleString(), tone: 'forest' },
        { label: 'Conversion Ratio', value: conversionRatioPct, tone: 'conversionPurple' },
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
              {/* Left-aligned stacked top summary metrics + Telesales Lead Performance Summary */}
              <div className="flex flex-wrap items-start justify-start gap-5">
                <section className="w-fit max-w-full min-w-[260px] rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
                  <div className="px-3.5 py-2 bg-[#f1f5f9] border-b border-[#cbd5e1] text-[11px] font-bold uppercase tracking-wide text-[#334155]">
                    Summary Overview
                  </div>
                  <div className="divide-y divide-[#e2e8f0]">
                    {[...row1, ...topKpiBar].map((card) => {
                      const tone = card.tone ?? 'slate';
                      const rowBg =
                        tone === 'answerBlue'
                          ? 'bg-[#eff6ff]'
                          : tone === 'conversionPurple'
                            ? 'bg-[#f5f3ff]'
                            : tone === 'deepRed'
                              ? 'bg-[#fef2f2]'
                              : tone === 'forest'
                                ? 'bg-[#ecfdf5]/70'
                                : 'bg-white';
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
                          className={`flex items-center justify-between gap-6 px-3.5 py-1.5 ${rowBg}`}
                        >
                          <span className={`text-[11.5px] font-semibold whitespace-nowrap ${labelClass}`}>
                            {card.label}
                          </span>
                          <span className={`font-numeric tabular-nums text-[12px] font-bold whitespace-nowrap ${valClass}`}>
                            {card.value}
                          </span>
                        </div>
                      );
                    })}
                  </div>
                </section>

                {/* Copyable / Screenshot-Ready Telesales Lead Performance Summary */}
                {customerMappingStats && (
                  <div className="inline-flex flex-col w-fit max-w-full space-y-1.5">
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
              </div>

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
