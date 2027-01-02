import React, { useMemo, useState } from 'react';
import { ArrowDown, ArrowUp, Filter, Loader2, X } from 'lucide-react';
import type { CustomerMappingColUniqueEntry, CustomerMappingRow } from '../types/schema';
import { formatTalkTimeSeconds } from '../utils/formatters';
import type { CustomerMappingSortField } from './CombinerView';

export function getCustomerMappingRowDisplayValue(
  row: CustomerMappingRow,
  header: string
): string {
  switch (header) {
    case 'MSISDN':
      return row.msisdn;
    case 'Dialed':
      return String(row.dialed);
    case 'Ans':
      return String(row.ans);
    case '30S Count':
      return String(row.s30);
    case '30+ S Count':
      return String(row.s30Plus);
    case '45+ S Count':
      return String(row.s45Plus);
    case '80+ S Count':
      return String(row.s80Plus);
    case 'Midnight (0AM-4AM)':
      return String(row.midnight);
    case 'Early Morning (5AM-8AM)':
      return String(row.earlyMorning);
    case 'Morning (9AM-11AM)':
      return String(row.morning);
    case 'Noon (12PM-2PM)':
      return String(row.noon);
    case 'Afternoon (3PM-5PM)':
      return String(row.afternoon);
    case 'Evening (6PM-8PM)':
      return String(row.evening);
    case 'Night (9PM-11PM)':
      return String(row.night);
    case 'Time_Period':
      return row.timePeriod;
    case 'Ans_Ratio':
      return row.dialed > 0 && row.ans > 0 && row.ansRatio > 0
        ? `${(row.ansRatio * 100).toFixed(2)}%`
        : '';
    case 'Total Talk Time (Lifetime)':
      return row.dialed > 0 ? formatTalkTimeSeconds(row.totalTalkTime ?? 0) : '';
    case 'Average Talk Time (Lifetime)':
      return row.ans > 0 ? formatTalkTimeSeconds(row.avgTalkTime ?? 0) : '';
    case 'Found Month Count':
      return String(row.foundMonthCount);
    case 'Category':
      return row.category || 'No Answer';
    case 'Last Talking Date':
      return row.lastTalkingDate === '—' ? '' : row.lastTalkingDate;
    case 'Final Call Status':
      return row.finalCallStatus;
    case 'Order_Count':
      return row.orderCount || '';
    case 'TS_Order':
      return row.tsOrder || '';
    case 'Lead Conversion Ratio':
      return row.leadConversionRatio !== null
        ? `${(row.leadConversionRatio * 100).toFixed(2)}%`
        : '';
    case 'Customer_Status_Details':
      return row.customerStatusDetails || '';
    case 'not_required_now':
      return row.notRequiredNow > 0 ? String(row.notRequiredNow) : '';
    case 'Disconnected_Call':
      return row.disconnectedCall > 0 ? String(row.disconnectedCall) : '';
    case 'not_required_now_ratio':
      return row.ans > 0 && row.notRequiredNowRatio > 0
        ? `${(row.notRequiredNowRatio * 100).toFixed(2)}%`
        : '';
    case 'Disconnected_Call_ratio':
      return row.ans > 0 && row.disconnectedCallRatio > 0
        ? `${(row.disconnectedCallRatio * 100).toFixed(2)}%`
        : '';
    case 'Final_DND_Status':
      return row.finalDndStatus || 'Non DND';
    case 'Final_Lead_Mapping':
      return row.finalLeadMapping || 'Internal Lead';
    case 'Dial Required':
      return (row.recentDial ?? 0) > 0 ? String(row.recentDial ?? 0) : '';
    case 'Answer Required':
      return (row.recentDial ?? 0) > 0 ? String(row.recentAns ?? 0) : '';
    case 'Answer Ratio Required': {
      const rDial = row.recentDial ?? 0;
      const rAns = row.recentAns ?? 0;
      const rRatio = row.recentAnsRatio ?? 0;
      return rDial > 0 && rAns > 0 && rRatio > 0 ? `${(rRatio * 100).toFixed(2)}%` : '';
    }
    case 'Time Period Required':
      return (row.recentDial ?? 0) === 0 ? 'No Dial' : row.recentTimePeriod || '';
    case 'Category Required':
      return (row.recentDial ?? 0) === 0 ? 'No Dial' : row.recentCategory || '';
    case 'Final Call Status Required':
      return (row.recentDial ?? 0) === 0 ? '' : row.recentFinalCallStatus || '';
    case 'Total Talk Time Required':
      return (row.recentDial ?? 0) === 0
        ? ''
        : formatTalkTimeSeconds(row.recentTotalTalkTime ?? 0);
    case 'Average Talk Time Required':
      return (row.recentDial ?? 0) === 0 || (row.recentAns ?? 0) <= 0
        ? ''
        : formatTalkTimeSeconds(row.recentAvgTalkTime ?? 0);
    default:
      return '';
  }
}

export function buildCustomerMappingPageFallbackValues(
  rows: CustomerMappingRow[],
  header: string
): Array<{ value: string; count: number }> {
  const counts = new Map<string, number>();
  for (let i = 0; i < rows.length; i++) {
    const raw = getCustomerMappingRowDisplayValue(rows[i], header).trim();
    const key = raw || '(Blank)';
    counts.set(key, (counts.get(key) ?? 0) + 1);
  }
  return Array.from(counts.entries())
    .map(([value, count]) => ({ value, count }))
    .sort((a, b) => {
      if (a.value === '(Blank)') return 1;
      if (b.value === '(Blank)') return -1;
      return a.value.localeCompare(b.value, undefined, { numeric: true, sensitivity: 'base' });
    });
}

export interface CustomerMappingFilterHeaderProps {
  header: string;
  sortField?: CustomerMappingSortField;
  sortBy: CustomerMappingSortField;
  sortDir: 'asc' | 'desc';
  onToggleSort: (field: CustomerMappingSortField) => void;
  selectedValues: string[];
  isPopoverOpen: boolean;
  onTogglePopover: (header: string) => void;
  onClosePopover: () => void;
  uniqueEntry?: CustomerMappingColUniqueEntry;
  pageFallbackValues?: Array<{ value: string; count: number }>;
  onChangeValues: (header: string, nextValues: string[]) => void;
  alignRight?: boolean;
}

export const CustomerMappingFilterHeader: React.FC<CustomerMappingFilterHeaderProps> = ({
  header,
  sortField,
  sortBy,
  sortDir,
  onToggleSort,
  selectedValues,
  isPopoverOpen,
  onTogglePopover,
  onClosePopover,
  uniqueEntry,
  pageFallbackValues = [],
  onChangeValues,
  alignRight = false,
}) => {
  const [popoverSearch, setPopoverSearch] = useState('');

  const hasFilter = selectedValues.length > 0;
  const isLoadingUnique = Boolean(uniqueEntry?.isLoading);

  const sourceList = useMemo<Array<{ value: string; count: number }>>(() => {
    if (uniqueEntry && uniqueEntry.values.length > 0) return uniqueEntry.values;
    if (isLoadingUnique) return [];
    return pageFallbackValues;
  }, [uniqueEntry, isLoadingUnique, pageFallbackValues]);

  const filteredList = useMemo(() => {
    const q = popoverSearch.trim().toLowerCase();
    if (!q) return sourceList;
    return sourceList.filter((item) => item.value.toLowerCase().includes(q));
  }, [sourceList, popoverSearch]);

  const selectedLowerSet = useMemo(
    () => new Set(selectedValues.map((s) => s.trim().toLowerCase())),
    [selectedValues]
  );

  const visibleSelectedCount = useMemo(
    () =>
      filteredList.filter((item) => selectedLowerSet.has(item.value.trim().toLowerCase())).length,
    [filteredList, selectedLowerSet]
  );

  const handleToggleAllVisible = () => {
    const visibleVals = filteredList.map((it) => it.value);
    const allSel = visibleVals.length > 0 && visibleSelectedCount === visibleVals.length;
    if (allSel) {
      const visSet = new Set(visibleVals.map((s) => s.trim().toLowerCase()));
      onChangeValues(
        header,
        selectedValues.filter((s) => !visSet.has(s.trim().toLowerCase()))
      );
    } else {
      const merged = new Map<string, string>();
      for (const s of selectedValues) merged.set(s.trim().toLowerCase(), s);
      for (const s of visibleVals) merged.set(s.trim().toLowerCase(), s);
      onChangeValues(header, Array.from(merged.values()));
    }
  };

  const handleToggleValue = (value: string) => {
    const lower = value.trim().toLowerCase();
    const exists = selectedValues.some((s) => s.trim().toLowerCase() === lower);
    if (exists) {
      onChangeValues(
        header,
        selectedValues.filter((s) => s.trim().toLowerCase() !== lower)
      );
    } else {
      onChangeValues(header, [...selectedValues, value]);
    }
  };

  return (
    <div
      className={`flex items-center gap-1.5 ${alignRight ? 'justify-end' : 'justify-between'}`}
    >
      {sortField ? (
        <button
          type="button"
          onClick={() => onToggleSort(sortField)}
          className={`inline-flex items-center gap-1 cursor-pointer hover:text-[#0f172a] ${
            sortBy === sortField ? 'text-[#15803d]' : ''
          }`}
        >
          <span>{header}</span>
          {sortBy === sortField &&
            (sortDir === 'asc' ? (
              <ArrowUp className="h-3 w-3 shrink-0" />
            ) : (
              <ArrowDown className="h-3 w-3 shrink-0" />
            ))}
        </button>
      ) : (
        <span>{header}</span>
      )}

      <button
        type="button"
        aria-label={`Filter column ${header}`}
        title={
          hasFilter ? `Filtered (${selectedValues.length} selected)` : `Filter ${header}`
        }
        onClick={(e) => {
          e.stopPropagation();
          if (!isPopoverOpen) setPopoverSearch('');
          onTogglePopover(header);
        }}
        className={`inline-flex items-center gap-0.5 rounded px-1 py-0.5 transition-colors cursor-pointer shrink-0 ${
          hasFilter || isPopoverOpen
            ? 'bg-[#15803d] text-white'
            : 'text-[#64748b] hover:bg-[#e2e8f0] hover:text-[#0f172a]'
        }`}
      >
        <Filter className="h-3 w-3" />
        {selectedValues.length > 0 && (
          <span className="text-[9.5px] font-bold leading-none">{selectedValues.length}</span>
        )}
      </button>

      {isPopoverOpen && (
        <div
          onClick={(e) => e.stopPropagation()}
          className={`absolute top-full mt-1 z-50 w-64 rounded-lg border border-[#cbd5e1] bg-white p-2 shadow-xl text-left font-normal text-[#0f172a] ${
            alignRight ? 'right-0' : 'left-0'
          }`}
        >
          <div className="flex items-center justify-between gap-1 mb-1.5">
            <span className="text-[11px] font-semibold truncate" title={header}>
              {header}
              {uniqueEntry && !isLoadingUnique && (
                <span className="ml-1 font-normal text-[#64748b]">
                  ({uniqueEntry.totalUnique.toLocaleString()}
                  {uniqueEntry.truncated ? '+' : ''})
                </span>
              )}
            </span>
            <button
              type="button"
              onClick={onClosePopover}
              aria-label="Close filter"
              className="rounded p-0.5 text-[#64748b] hover:bg-[#f1f5f9] cursor-pointer"
            >
              <X className="h-3 w-3" />
            </button>
          </div>

          <input
            type="text"
            autoFocus
            value={popoverSearch}
            onChange={(e) => setPopoverSearch(e.target.value)}
            placeholder={`Search ${header} values…`}
            className="w-full rounded border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white px-2 py-1 text-[11px] focus:border-[#15803d] focus:outline-none mb-1.5"
          />

          <div className="flex items-center justify-between gap-1 mb-1 text-[10.5px]">
            <button
              type="button"
              disabled={filteredList.length === 0}
              onClick={handleToggleAllVisible}
              className="font-semibold text-[#15803d] hover:underline disabled:opacity-40 cursor-pointer"
            >
              {filteredList.length > 0 && visibleSelectedCount === filteredList.length
                ? 'Unselect visible'
                : `Select all (${filteredList.length})`}
            </button>
            {isLoadingUnique && (
              <span className="inline-flex items-center gap-1 text-[#64748b]">
                <Loader2 className="h-2.5 w-2.5 animate-spin text-[#15803d]" />
                Loading…
              </span>
            )}
          </div>

          <div className="max-h-48 overflow-y-auto border border-[#e2e8f0] rounded divide-y divide-[#f1f5f9] mb-1.5">
            {filteredList.length === 0 ? (
              <div className="px-2 py-3 text-center text-[11px] text-[#94a3b8]">
                {isLoadingUnique ? 'Scanning unique values…' : 'No matching values'}
              </div>
            ) : (
              filteredList.slice(0, 400).map((item) => {
                const isChecked = selectedLowerSet.has(item.value.trim().toLowerCase());
                return (
                  <label
                    key={item.value}
                    className={`flex items-center justify-between gap-2 px-2 py-1 text-[11px] cursor-pointer hover:bg-[#ecfdf5] ${
                      isChecked
                        ? 'bg-[#dcfce7]/70 font-semibold text-[#14532d]'
                        : 'text-[#334155]'
                    }`}
                  >
                    <span className="flex items-center gap-1.5 min-w-0">
                      <input
                        type="checkbox"
                        checked={isChecked}
                        onChange={() => handleToggleValue(item.value)}
                        className="h-3 w-3 accent-[#15803d] shrink-0 cursor-pointer"
                      />
                      <span className="truncate" title={item.value}>
                        {item.value}
                      </span>
                    </span>
                    <span className="font-mono text-[10px] tabular-nums text-[#64748b] shrink-0">
                      {item.count.toLocaleString()}
                    </span>
                  </label>
                );
              })
            )}
          </div>

          <div className="flex items-center justify-between gap-1.5">
            <button
              type="button"
              disabled={!hasFilter}
              onClick={() => onChangeValues(header, [])}
              className="text-[11px] font-medium text-[#b91c1c] hover:underline disabled:opacity-40 cursor-pointer"
            >
              Clear filter
            </button>
            <button
              type="button"
              onClick={onClosePopover}
              className="rounded bg-[#15803d] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#166534] cursor-pointer"
            >
              Done
            </button>
          </div>
        </div>
      )}
    </div>
  );
};
