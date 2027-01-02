import React, { useEffect, useMemo, useState } from 'react';
import { Calendar, Check, X } from 'lucide-react';
import {
  computePresetDateRange,
  formatCustomDateRangeHeaderLabel,
  monthRangeToDateRange,
  parseYmdParts,
  type CustomerMappingPeriodMode,
} from '../utils/formatters';

export interface CustomerPeriodChangePayload {
  mode: CustomerMappingPeriodMode;
  startDate: string;
  endDate: string;
}

export interface CustomerPeriodRangeBarProps {
  periodMode: CustomerMappingPeriodMode;
  dateRangeStart: string;
  dateRangeEnd: string;
  anchorMinDate?: string | null;
  anchorMaxDate?: string | null;
  recentRangeLabel?: string | null;
  onChangePeriod: (next: CustomerPeriodChangePayload) => void;
  onResetPage?: () => void;
  dateBoundsOnly?: boolean;
}

const PERIOD_OPTIONS: ReadonlyArray<{
  mode: CustomerMappingPeriodMode;
  label: string;
}> = [
  { mode: 'none', label: 'Select Period' },
  { mode: 'lastYear', label: 'Last Year' },
  { mode: 'thisYear', label: 'This Year' },
  { mode: 'last6Months', label: 'Last 6 Months' },
  { mode: 'last3Months', label: 'Last 3 Months' },
  { mode: 'last2Months', label: 'Last 2 Months' },
  { mode: 'lastMonth', label: 'Last Month' },
  { mode: 'monthRange', label: 'Month Range' },
  { mode: 'dateRange', label: 'Date Range' },
];

export const CustomerPeriodRangeBar: React.FC<CustomerPeriodRangeBarProps> = ({
  periodMode,
  dateRangeStart,
  dateRangeEnd,
  anchorMinDate,
  anchorMaxDate,
  recentRangeLabel,
  onChangePeriod,
  onResetPage,
  dateBoundsOnly = false,
}) => {
  const { minYmd, maxYmd, minYm, maxYm } = useMemo(() => {
    const validMin = parseYmdParts(anchorMinDate) ? anchorMinDate!.trim() : '';
    const validMax = parseYmdParts(anchorMaxDate) ? anchorMaxDate!.trim() : '';
    const resolvedMin =
      validMin && validMax ? (validMin <= validMax ? validMin : validMax) : validMin || validMax;
    const resolvedMax =
      validMin && validMax ? (validMin <= validMax ? validMax : validMin) : validMax || validMin;
    return {
      minYmd: resolvedMin,
      maxYmd: resolvedMax,
      minYm: resolvedMin ? resolvedMin.slice(0, 7) : '',
      maxYm: resolvedMax ? resolvedMax.slice(0, 7) : '',
    };
  }, [anchorMinDate, anchorMaxDate]);

  // Local draft state prevents parent re-renders/reloads while typing dates/months
  // or switching into Month Range / Date Range before confirming with Apply.
  const [draftMode, setDraftMode] = useState<CustomerMappingPeriodMode>(periodMode);
  const [draftStartMonth, setDraftStartMonth] = useState<string>(() =>
    dateRangeStart ? dateRangeStart.slice(0, 7) : minYm
  );
  const [draftEndMonth, setDraftEndMonth] = useState<string>(() =>
    dateRangeEnd ? dateRangeEnd.slice(0, 7) : maxYm
  );
  const [draftStartDate, setDraftStartDate] = useState<string>(() => dateRangeStart || minYmd);
  const [draftEndDate, setDraftEndDate] = useState<string>(() => dateRangeEnd || maxYmd);

  useEffect(() => {
    setDraftMode(periodMode);
    setDraftStartDate(dateRangeStart);
    setDraftEndDate(dateRangeEnd);
    if (dateRangeStart && dateRangeStart.length >= 7) {
      setDraftStartMonth(dateRangeStart.slice(0, 7));
    } else if (periodMode === 'none') {
      setDraftStartMonth('');
    }
    if (dateRangeEnd && dateRangeEnd.length >= 7) {
      setDraftEndMonth(dateRangeEnd.slice(0, 7));
    } else if (periodMode === 'none') {
      setDraftEndMonth('');
    }
  }, [periodMode, dateRangeStart, dateRangeEnd]);

  const activeRangeLabel = useMemo(
    () => formatCustomDateRangeHeaderLabel(dateRangeStart, dateRangeEnd) || recentRangeLabel || null,
    [dateRangeStart, dateRangeEnd, recentRangeLabel]
  );

  const handleDropdownChange = (nextMode: CustomerMappingPeriodMode) => {
    setDraftMode(nextMode);

    if (nextMode === 'none') {
      setDraftStartMonth('');
      setDraftEndMonth('');
      setDraftStartDate('');
      setDraftEndDate('');
      if (periodMode !== 'none' || dateRangeStart || dateRangeEnd || recentRangeLabel) {
        onResetPage?.();
        onChangePeriod({ mode: 'none', startDate: '', endDate: '' });
      }
      return;
    }

    if (
      nextMode === 'lastYear' ||
      nextMode === 'thisYear' ||
      nextMode === 'last6Months' ||
      nextMode === 'last3Months' ||
      nextMode === 'last2Months' ||
      nextMode === 'lastMonth'
    ) {
      const range = computePresetDateRange(nextMode, maxYmd || anchorMaxDate);
      setDraftStartDate(range.startDate);
      setDraftEndDate(range.endDate);
      setDraftStartMonth(range.startDate.slice(0, 7));
      setDraftEndMonth(range.endDate.slice(0, 7));
      if (
        periodMode === nextMode &&
        dateRangeStart === range.startDate &&
        dateRangeEnd === range.endDate
      ) {
        return;
      }
      onResetPage?.();
      onChangePeriod({
        mode: nextMode,
        startDate: range.startDate,
        endDate: range.endDate,
      });
      return;
    }

    // For monthRange / dateRange, auto-populate detected dataset Min/Max bounds locally
    // without triggering recalculation until the user clicks Apply.
    if (nextMode === 'monthRange') {
      setDraftStartMonth(minYm || (dateRangeStart.length >= 7 ? dateRangeStart.slice(0, 7) : ''));
      setDraftEndMonth(maxYm || (dateRangeEnd.length >= 7 ? dateRangeEnd.slice(0, 7) : ''));
    } else if (nextMode === 'dateRange') {
      setDraftStartDate(minYmd || dateRangeStart);
      setDraftEndDate(maxYmd || dateRangeEnd);
    }
  };

  const resolvedMonthRange = useMemo(
    () =>
      draftMode === 'monthRange'
        ? monthRangeToDateRange(draftStartMonth, draftEndMonth)
        : null,
    [draftMode, draftStartMonth, draftEndMonth]
  );

  const canApplyMonthRange = Boolean(resolvedMonthRange);
  const canApplyDateRange = Boolean(draftStartDate && draftEndDate);

  const handleApplyMonthRange = () => {
    if (!resolvedMonthRange) return;
    if (
      periodMode === 'monthRange' &&
      dateRangeStart === resolvedMonthRange.startDate &&
      dateRangeEnd === resolvedMonthRange.endDate
    ) {
      return;
    }
    onResetPage?.();
    onChangePeriod({
      mode: 'monthRange',
      startDate: resolvedMonthRange.startDate,
      endDate: resolvedMonthRange.endDate,
    });
  };

  const handleApplyDateRange = () => {
    if (!draftStartDate || !draftEndDate) return;
    if (
      periodMode === 'dateRange' &&
      dateRangeStart === draftStartDate &&
      dateRangeEnd === draftEndDate
    ) {
      return;
    }
    onResetPage?.();
    onChangePeriod({
      mode: 'dateRange',
      startDate: draftStartDate,
      endDate: draftEndDate,
    });
  };

  const hasAppliedOrDraft =
    draftMode !== 'none' ||
    periodMode !== 'none' ||
    Boolean(dateRangeStart || dateRangeEnd || recentRangeLabel);

  if (dateBoundsOnly) {
    if (!minYmd && !maxYmd) return null;
    return (
      <div className="w-full flex flex-wrap items-center gap-3 px-6 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0 text-xs">
        <div className="inline-flex items-center gap-1.5 whitespace-nowrap">
          <Calendar className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
          <span className="font-semibold text-[#475569]">Minimum Date:</span>
          <strong className="font-mono font-semibold text-[#0f172a]">{minYmd || '—'}</strong>
        </div>
        <div className="inline-flex items-center gap-1.5 whitespace-nowrap">
          <span className="font-semibold text-[#475569]">Maximum Date:</span>
          <strong className="font-mono font-semibold text-[#0f172a]">{maxYmd || '—'}</strong>
        </div>
      </div>
    );
  }

  return (
    <div className="w-full flex flex-wrap items-center justify-between gap-2.5 px-6 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] shrink-0 text-xs">
      <div className="flex flex-wrap items-center gap-2">
        <label className="inline-flex items-center gap-1.5 font-semibold text-[#334155] whitespace-nowrap">
          <Calendar className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
          <span>Period:</span>
          <select
            aria-label="Select time period"
            value={draftMode}
            onChange={(e) => handleDropdownChange(e.target.value as CustomerMappingPeriodMode)}
            className="rounded-md border border-[#cbd5e1] bg-white px-2.5 py-1 text-xs font-semibold text-[#0f172a] focus:border-[#15803d] focus:outline-none cursor-pointer"
          >
            {PERIOD_OPTIONS.map((opt) => (
              <option key={opt.mode} value={opt.mode}>
                {opt.label}
              </option>
            ))}
          </select>
        </label>

        {minYmd && maxYmd && (
          <span
            className="inline-flex items-center gap-1.5 rounded-md border border-[#cbd5e1] bg-white px-2 py-1 text-[11px] font-medium text-[#475569] whitespace-nowrap"
            title={`Detected dataset range: ${minYmd} to ${maxYmd} (${minYm} to ${maxYm})`}
          >
            <span>Min:</span>
            <strong className="font-mono font-semibold text-[#0f172a]">{minYmd}</strong>
            <span className="text-[#94a3b8]">({minYm})</span>
            <span className="text-[#94a3b8]">–</span>
            <span>Max:</span>
            <strong className="font-mono font-semibold text-[#0f172a]">{maxYmd}</strong>
            <span className="text-[#94a3b8]">({maxYm})</span>
          </span>
        )}

        {draftMode === 'monthRange' && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              handleApplyMonthRange();
            }}
            className="flex flex-wrap items-center gap-2 pl-1"
          >
            <label className="inline-flex items-center gap-1.5 text-[#475569] whitespace-nowrap">
              <span className="font-medium">Start Month</span>
              <input
                type="month"
                aria-label="Customer mapping start month"
                value={draftStartMonth}
                onChange={(e) => setDraftStartMonth(e.target.value)}
                className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 text-xs font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
              />
            </label>
            <label className="inline-flex items-center gap-1.5 text-[#475569] whitespace-nowrap">
              <span className="font-medium">End Month</span>
              <input
                type="month"
                aria-label="Customer mapping end month"
                value={draftEndMonth}
                onChange={(e) => setDraftEndMonth(e.target.value)}
                className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 text-xs font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
              />
            </label>
            <button
              type="submit"
              disabled={!canApplyMonthRange}
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-[#15803d] hover:bg-[#166534] text-white text-[11px] font-semibold cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap"
            >
              <Check className="h-3 w-3" />
              Apply
            </button>
          </form>
        )}

        {draftMode === 'dateRange' && (
          <form
            onSubmit={(e) => {
              e.preventDefault();
              handleApplyDateRange();
            }}
            className="flex flex-wrap items-center gap-2 pl-1"
          >
            <label className="inline-flex items-center gap-1.5 text-[#475569] whitespace-nowrap">
              <span className="font-medium">Start Date</span>
              <input
                type="date"
                aria-label="Customer mapping start date"
                value={draftStartDate}
                onChange={(e) => setDraftStartDate(e.target.value)}
                className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 text-xs font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
              />
            </label>
            <label className="inline-flex items-center gap-1.5 text-[#475569] whitespace-nowrap">
              <span className="font-medium">End Date</span>
              <input
                type="date"
                aria-label="Customer mapping end date"
                value={draftEndDate}
                onChange={(e) => setDraftEndDate(e.target.value)}
                className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1 text-xs font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
              />
            </label>
            <button
              type="submit"
              disabled={!canApplyDateRange}
              className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md bg-[#15803d] hover:bg-[#166534] text-white text-[11px] font-semibold cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed whitespace-nowrap"
            >
              <Check className="h-3 w-3" />
              Apply
            </button>
          </form>
        )}

        {hasAppliedOrDraft && (
          <button
            type="button"
            onClick={() => {
              setDraftMode('none');
              setDraftStartMonth('');
              setDraftEndMonth('');
              setDraftStartDate('');
              setDraftEndDate('');
              if (periodMode !== 'none' || dateRangeStart || dateRangeEnd || recentRangeLabel) {
                onResetPage?.();
                onChangePeriod({ mode: 'none', startDate: '', endDate: '' });
              }
            }}
            className="inline-flex items-center gap-1 px-2 py-1 rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[11px] font-semibold text-[#475569] cursor-pointer whitespace-nowrap"
          >
            <X className="h-3 w-3" />
            Clear
          </button>
        )}
      </div>

      <div className="flex items-center gap-2 shrink-0">
        {activeRangeLabel ? (
          <span className="inline-flex items-center gap-1.5 rounded-md border border-[#bbf7d0] bg-[#f0fdf4] px-2.5 py-0.5 text-[11px] font-semibold text-[#14532d] whitespace-nowrap">
            <span className="font-mono">
              {activeRangeLabel}: Dial · Answer · Answer Ratio · Time Period · Category · Final Call Status · Total Talk Time · Average Talk Time (Required)
            </span>
          </span>
        ) : (
          <span className="text-[11px] text-[#64748b] whitespace-nowrap">
            Select a period to add the 8 Required columns after Final_Lead_Mapping
          </span>
        )}
      </div>
    </div>
  );
};
