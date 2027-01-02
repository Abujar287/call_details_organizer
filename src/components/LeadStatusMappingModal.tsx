import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Check,
  Plus,
  RotateCcw,
  Search,
  Sparkles,
  Tag,
  X,
} from 'lucide-react';
import type { UniqueLeadStatusItem } from '../types/schema';
import {
  DEFAULT_LEAD_STATUS_MAP,
  type LeadStatusGroup,
  type LeadStatusMapping,
  getCustomerStatusSortPriority,
  getDefaultLeadStatusMatch,
  resolveLeadStatusGroup,
} from '../utils/leadStatusMapping';

export interface LeadStatusMappingPanelProps {
  items: UniqueLeadStatusItem[];
  customMapping: LeadStatusMapping;
  onApply: (nextCustomMapping: LeadStatusMapping) => void;
  error?: string | null;
  onClose?: () => void;
  inline?: boolean;
}

interface LeadStatusMappingModalProps {
  isOpen: boolean;
  items: UniqueLeadStatusItem[];
  customMapping: LeadStatusMapping;
  onApply: (nextCustomMapping: LeadStatusMapping) => void;
  error?: string | null;
  onClose: () => void;
}

const SOURCE_LABELS: Record<'ordered' | 'mainCohort' | 'allCityCold', string> = {
  ordered: 'Ordered',
  mainCohort: 'Main Cohort',
  allCityCold: 'All City Cold',
};

export const LeadStatusMappingPanel: React.FC<LeadStatusMappingPanelProps> = ({
  items,
  customMapping,
  onApply,
  error = null,
  onClose,
  inline = false,
}) => {
  const [draft, setDraft] = useState<LeadStatusMapping>(() => ({ ...customMapping }));
  const [search, setSearch] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'unmatched' | 'Acquisition' | 'Old Customer'>('all');
  const [selectedValues, setSelectedValues] = useState<Set<string>>(new Set());
  const [newStatusName, setNewStatusName] = useState('');
  const [newStatusGroup, setNewStatusGroup] = useState<LeadStatusGroup>('Acquisition');
  const [applyError, setApplyError] = useState<string | null>(null);
  const autoSwitchedItemsRef = useRef<UniqueLeadStatusItem[] | null>(null);

  useEffect(() => {
    setDraft({ ...customMapping });
  }, [customMapping]);

  useEffect(() => {
    if (autoSwitchedItemsRef.current === items) return;
    autoSwitchedItemsRef.current = items;
    const hasUnmatched = items.some(
      (it) => resolveLeadStatusGroup(it.value, customMapping).group === null
    );
    if (hasUnmatched) setFilterMode('unmatched');
  }, [items, customMapping]);

  useEffect(() => {
    if (inline || !onClose) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [inline, onClose]);

  const combinedItems = useMemo(() => {
    const map = new Map<
      string,
      {
        value: string;
        count: number;
        sources: ('ordered' | 'mainCohort' | 'allCityCold')[];
        isFromFile: boolean;
      }
    >();

    for (const it of items) {
      const val = it.value.trim();
      if (!val) continue;
      map.set(val, {
        value: val,
        count: it.count,
        sources: it.sources,
        isFromFile: true,
      });
    }

    // Include custom entries added manually
    for (const k of Object.keys(draft)) {
      const val = k.trim();
      if (!val || map.has(val)) continue;
      map.set(val, { value: val, count: 0, sources: [], isFromFile: false });
    }

    // Include defaults when searching or when no files loaded yet
    if (items.length === 0 || search.trim().length > 0) {
      for (const k of Object.keys(DEFAULT_LEAD_STATUS_MAP)) {
        if (!map.has(k)) {
          map.set(k, { value: k, count: 0, sources: [], isFromFile: false });
        }
      }
    }

    const list = Array.from(map.values());
    list.sort((a, b) => {
      const pa = getCustomerStatusSortPriority(a.value, draft);
      const pb = getCustomerStatusSortPriority(b.value, draft);
      if (pa !== pb) return pa - pb;
      if (b.count !== a.count) return b.count - a.count;
      return a.value.localeCompare(b.value);
    });
    return list;
  }, [items, draft, search]);

  const counts = useMemo(() => {
    let unmatched = 0;
    let acq = 0;
    let old = 0;
    for (const it of combinedItems) {
      const { group } = resolveLeadStatusGroup(it.value, draft);
      if (group === 'Acquisition') acq++;
      else if (group === 'Old Customer') old++;
      else unmatched++;
    }
    return { total: combinedItems.length, unmatched, acq, old };
  }, [combinedItems, draft]);

  const filteredItems = useMemo(() => {
    const q = search.trim().toLowerCase();
    return combinedItems.filter((it) => {
      const { group } = resolveLeadStatusGroup(it.value, draft);
      if (filterMode === 'unmatched' && group !== null) return false;
      if (filterMode === 'Acquisition' && group !== 'Acquisition') return false;
      if (filterMode === 'Old Customer' && group !== 'Old Customer') return false;
      if (q) {
        const hitVal = it.value.toLowerCase().includes(q);
        const displayGroup =
          group === 'Acquisition' ? 'acquisition customer' : group ? group.toLowerCase() : '';
        const hitGrp = displayGroup ? displayGroup.includes(q) : false;
        if (!hitVal && !hitGrp) return false;
      }
      return true;
    });
  }, [combinedItems, draft, filterMode, search]);

  const commitMapping = (next: LeadStatusMapping) => {
    setDraft(next);
    try {
      setApplyError(null);
      onApply(next);
    } catch (err) {
      setApplyError(
        err instanceof Error && err.message ? err.message : 'Failed to apply lead status mapping.'
      );
    }
  };

  const setMappingForValue = (val: string, group: LeadStatusGroup) => {
    const next = { ...draft };
    const defaultMatch = getDefaultLeadStatusMatch(val);
    if (defaultMatch === group) {
      delete next[val];
    } else {
      next[val] = group;
    }
    commitMapping(next);
  };

  const handleBulkAssign = (group: LeadStatusGroup) => {
    if (selectedValues.size === 0) return;
    const next = { ...draft };
    selectedValues.forEach((val) => {
      const defaultMatch = getDefaultLeadStatusMatch(val);
      if (defaultMatch === group) {
        delete next[val];
      } else {
        next[val] = group;
      }
    });
    commitMapping(next);
    setSelectedValues(new Set());
  };

  const handleAddManualRule = (e: React.FormEvent) => {
    e.preventDefault();
    const cleaned = newStatusName.trim();
    if (!cleaned) return;
    setMappingForValue(cleaned, newStatusGroup);
    setNewStatusName('');
  };

  const allVisibleSelected =
    filteredItems.length > 0 && filteredItems.every((it) => selectedValues.has(it.value));

  return (
    <div
      className={
        inline
          ? 'w-fit max-w-full h-full flex flex-col rounded-xl border border-[#e2e8f0] bg-white overflow-hidden min-h-0'
          : 'w-full max-w-4xl max-h-[88vh] flex flex-col rounded-xl border border-[#e2e8f0] bg-white shadow-2xl overflow-hidden'
      }
      onClick={inline ? undefined : (e) => e.stopPropagation()}
    >
        {/* Header */}
        <div className="flex items-center justify-between gap-2 border-b border-[#e2e8f0] px-2.5 py-1.5 shrink-0">
          <div className="flex items-center gap-2 min-w-0">
            <div className="flex h-6 w-6 items-center justify-center rounded-md bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0] shrink-0">
              <Tag className="h-3 w-3" />
            </div>
            <div className="min-w-0 leading-tight">
              <h2
                id={inline ? undefined : 'lead-status-modal-title'}
                className="text-[12px] font-semibold text-[#0f172a] truncate"
              >
                {inline ? 'Lead Status Mapping' : 'Lead_Status Mapping (Acquisition Customer / Old Customer)'}
              </h2>
              <p className="text-[10.5px] font-numeric tabular-nums text-[#64748b] truncate">
                {items.length > 0
                  ? `${items.length.toLocaleString()} unique · ${counts.acq} Acquisition Customer · ${counts.old} Old Customer`
                  : `${Object.keys(DEFAULT_LEAD_STATUS_MAP).length} default auto-match rules active`}
                {counts.unmatched > 0 && (
                  <span className="ml-1.5 font-semibold text-[#dc2626]">
                    · {counts.unmatched} unmatched
                  </span>
                )}
              </p>
            </div>
          </div>

          {!inline && onClose && (
            <button
              type="button"
              onClick={onClose}
              aria-label="Close"
              className="rounded-md p-1 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] cursor-pointer"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          )}
        </div>

        {/* Error Feedback (shown only when an error occurs during mapping) */}
        {(applyError || error) && (
          <div
            role="alert"
            className="flex items-center justify-between gap-2 border-b border-[#fecaca] bg-[#fef2f2] px-2.5 py-1 text-[11px] text-[#991b1b] shrink-0"
          >
            <div className="flex items-center gap-1.5 font-medium min-w-0">
              <AlertTriangle className="h-3.5 w-3.5 text-[#dc2626] shrink-0" />
              <span className="truncate">{applyError || error}</span>
            </div>
            {applyError && (
              <button
                type="button"
                onClick={() => setApplyError(null)}
                aria-label="Dismiss error"
                className="rounded p-0.5 text-[#b91c1c] hover:bg-[#fee2e2] cursor-pointer shrink-0"
              >
                <X className="h-3 w-3" />
              </button>
            )}
          </div>
        )}

        {/* Unmatched Warning Strip */}
        {counts.unmatched > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#fecaca] bg-[#fef2f2] px-2.5 py-1 text-[11px] text-[#991b1b] shrink-0">
            <div className="flex items-center gap-1.5 font-medium">
              <AlertTriangle className="h-3.5 w-3.5 text-[#dc2626] shrink-0" />
              <span>
                {counts.unmatched} unique Lead_Status value{counts.unmatched === 1 ? '' : 's'} did not auto-match.
              </span>
            </div>
            <button
              type="button"
              onClick={() => setFilterMode('unmatched')}
              className="rounded-md bg-[#dc2626] px-2.5 py-1 text-[11px] font-semibold text-white hover:bg-[#b91c1c] cursor-pointer whitespace-nowrap"
            >
              Show Unmatched ({counts.unmatched})
            </button>
          </div>
        )}

        {/* Controls */}
        <div className="flex flex-wrap items-center justify-between gap-1.5 border-b border-[#e2e8f0] bg-[#f8fafc] px-2.5 py-1.5 shrink-0">
          <div className="flex flex-wrap items-center gap-1.5">
            <div className="relative">
              <Search className="pointer-events-none h-3 w-3 text-[#64748b] absolute left-2 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={search}
                onChange={(e) => setSearch(e.target.value)}
                placeholder="Search Lead_Status…"
                className="w-36 sm:w-40 rounded-md border border-[#cbd5e1] bg-white pl-6 pr-5 py-0.5 text-[11px] text-[#0f172a] placeholder:text-[#94a3b8] focus:border-[#15803d] focus:outline-none"
              />
              {search && (
                <button
                  type="button"
                  onClick={() => setSearch('')}
                  aria-label="Clear search"
                  className="absolute right-1.5 top-1/2 -translate-y-1/2 text-[#64748b] hover:text-[#0f172a] cursor-pointer"
                >
                  <X className="h-3 w-3" />
                </button>
              )}
            </div>

            <div className="flex flex-wrap items-center rounded-md border border-[#cbd5e1] bg-white p-0.5 text-[11px]">
              <button
                type="button"
                onClick={() => setFilterMode('all')}
                className={`px-1.5 py-0.5 rounded font-medium cursor-pointer whitespace-nowrap ${
                  filterMode === 'all'
                    ? 'bg-[#0f172a] text-white'
                    : 'text-[#64748b] hover:text-[#0f172a]'
                }`}
              >
                All ({counts.total})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('unmatched')}
                className={`px-1.5 py-0.5 rounded font-medium cursor-pointer whitespace-nowrap ${
                  filterMode === 'unmatched'
                    ? 'bg-[#dc2626] text-white'
                    : counts.unmatched > 0
                      ? 'text-[#dc2626] hover:bg-[#fef2f2] font-semibold'
                      : 'text-[#64748b] hover:text-[#0f172a]'
                }`}
              >
                Unmatched ({counts.unmatched})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('Acquisition')}
                className={`px-1.5 py-0.5 rounded font-medium cursor-pointer whitespace-nowrap ${
                  filterMode === 'Acquisition'
                    ? 'bg-[#0369a1] text-white'
                    : 'text-[#64748b] hover:text-[#0f172a]'
                }`}
              >
                Acquisition Customer ({counts.acq})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('Old Customer')}
                className={`px-1.5 py-0.5 rounded font-medium cursor-pointer whitespace-nowrap ${
                  filterMode === 'Old Customer'
                    ? 'bg-[#15803d] text-white'
                    : 'text-[#64748b] hover:text-[#0f172a]'
                }`}
              >
                Old ({counts.old})
              </button>
            </div>
          </div>

          <div className="flex items-center gap-1.5">
            <button
              type="button"
              onClick={() => commitMapping({})}
              className="inline-flex items-center gap-1 px-2 py-1 text-[11px] font-medium rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#334155] transition-colors cursor-pointer whitespace-nowrap"
            >
              <RotateCcw className="h-3 w-3 text-[#64748b]" />
              Reset Defaults
            </button>
          </div>
        </div>

        {/* Add Custom Rule */}
        <form
          onSubmit={handleAddManualRule}
          className="flex flex-wrap items-center gap-1.5 border-b border-[#e2e8f0] bg-white px-2.5 py-1 text-[11px] shrink-0"
        >
          <span className="font-medium text-[#475569] whitespace-nowrap">Add rule:</span>
          <input
            type="text"
            value={newStatusName}
            onChange={(e) => setNewStatusName(e.target.value)}
            placeholder="Exact Lead_Status value…"
            className="w-40 rounded-md border border-[#cbd5e1] bg-[#f8fafc] focus:bg-white px-1.5 py-0.5 text-[11px] text-[#0f172a] focus:border-[#15803d] focus:outline-none"
          />
          <select
            value={newStatusGroup}
            onChange={(e) => setNewStatusGroup(e.target.value as LeadStatusGroup)}
            className="rounded-md border border-[#cbd5e1] bg-white px-2 py-0.5 text-[11px] text-[#0f172a] cursor-pointer"
          >
            <option value="Acquisition">Acquisition Customer</option>
            <option value="Old Customer">Old Customer</option>
          </select>
          <button
            type="submit"
            disabled={!newStatusName.trim()}
            className="inline-flex items-center gap-1 rounded-md bg-[#0f172a] hover:bg-[#1e293b] px-2 py-0.5 text-[11px] font-semibold text-white disabled:opacity-40 cursor-pointer"
          >
            <Plus className="h-3 w-3" />
            Add
          </button>
        </form>

        {/* Bulk bar */}
        {selectedValues.size > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#bbf7d0] bg-[#ecfdf5] px-2.5 py-1 text-[11px] shrink-0">
            <span className="font-mono font-semibold text-[#15803d]">
              {selectedValues.size} selected
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                onClick={() => handleBulkAssign('Acquisition')}
                className="px-3 py-1 text-xs font-semibold rounded-md bg-[#0369a1] hover:bg-[#075985] text-white cursor-pointer"
              >
                Set Acquisition Customer
              </button>
              <button
                type="button"
                onClick={() => handleBulkAssign('Old Customer')}
                className="px-3 py-1 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer"
              >
                Set Old Customer
              </button>
              <button
                type="button"
                onClick={() => setSelectedValues(new Set())}
                className="px-2.5 py-1 text-xs font-medium rounded-md border border-[#cbd5e1] bg-white text-[#475569] cursor-pointer"
              >
                Clear
              </button>
            </div>
          </div>
        )}

        {/* Table */}
        <div className="flex-1 overflow-y-auto min-h-0 bg-white">
          {filteredItems.length === 0 ? (
            <div className="py-12 text-center text-xs text-[#64748b]">
              {filterMode === 'unmatched'
                ? 'All Lead_Status values are matched!'
                : 'No Lead_Status values match your filter.'}
            </div>
          ) : (
            <table className="w-auto border-collapse text-left text-xs">
              <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                <tr className="text-[10.5px]">
                  <th className="w-px px-2 py-1 text-center whitespace-nowrap">
                    <input
                      type="checkbox"
                      checked={allVisibleSelected}
                      onChange={() =>
                        setSelectedValues(
                          allVisibleSelected
                            ? new Set()
                            : new Set(filteredItems.map((it) => it.value))
                        )
                      }
                      aria-label="Select all visible Lead_Status values"
                      className="h-3 w-3 accent-[#15803d] cursor-pointer"
                    />
                  </th>
                  <th className="px-2 py-1 font-semibold whitespace-nowrap">Lead_Status</th>
                  <th className="w-px px-1.5 py-1 font-semibold whitespace-nowrap">Match</th>
                  <th className="w-px px-1.5 py-1 font-semibold text-right whitespace-nowrap">Rows</th>
                  <th className="w-px px-2 py-1 font-semibold text-right whitespace-nowrap">Final_Lead_Mapping</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#f1f5f9]">
                {filteredItems.map((item) => {
                  const { group, source } = resolveLeadStatusGroup(item.value, draft);
                  const isUnmatched = group === null;
                  const isChecked = selectedValues.has(item.value);

                  return (
                    <tr
                      key={item.value}
                      className={
                        isUnmatched
                          ? 'bg-[#fef2f2] border-l-4 border-l-[#dc2626]'
                          : isChecked
                            ? 'bg-[#f8fafc]'
                            : 'hover:bg-[#f8fafc]'
                      }
                    >
                      <td className="w-px px-2 py-1 text-center whitespace-nowrap">
                        <input
                          type="checkbox"
                          checked={isChecked}
                          onChange={() =>
                            setSelectedValues((prev) => {
                              const next = new Set(prev);
                              if (next.has(item.value)) next.delete(item.value);
                              else next.add(item.value);
                              return next;
                            })
                          }
                          aria-label={`Select ${item.value}`}
                          className="h-3 w-3 accent-[#15803d] cursor-pointer"
                        />
                      </td>
                      <td className="px-2 py-1 whitespace-nowrap">
                        <div className="inline-flex items-center gap-1 whitespace-nowrap">
                          <span
                            title={item.value}
                            className={`max-w-[260px] truncate text-[11px] font-medium ${
                              isUnmatched ? 'text-[#b91c1c] font-semibold' : 'text-[#0f172a]'
                            }`}
                          >
                            {item.value}
                          </span>
                          {item.sources.map((src) => (
                            <span
                              key={src}
                              className="rounded bg-[#f1f5f9] border border-[#e2e8f0] px-1 py-0 text-[9.5px] font-mono text-[#475569] shrink-0 whitespace-nowrap"
                            >
                              {SOURCE_LABELS[src]}
                            </span>
                          ))}
                        </div>
                      </td>
                      <td className="w-px px-1.5 py-1 whitespace-nowrap">
                        {isUnmatched ? (
                          <span className="inline-flex items-center gap-0.5 rounded bg-[#fee2e2] border border-[#fecaca] px-1 py-0 text-[10px] font-semibold text-[#b91c1c]">
                            <AlertTriangle className="h-2.5 w-2.5" />
                            Unmatched
                          </span>
                        ) : source === 'manual' ? (
                          <span className="inline-flex items-center gap-0.5 rounded bg-[#e0f2fe] border border-[#7dd3fc] px-1 py-0 text-[10px] font-semibold text-[#0369a1]">
                            Manual
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-0.5 rounded bg-[#ecfdf5] border border-[#bbf7d0] px-1 py-0 text-[10px] font-semibold text-[#15803d]">
                            <Sparkles className="h-2.5 w-2.5" />
                            Auto
                          </span>
                        )}
                      </td>
                      <td className="w-px px-1.5 py-1 text-right font-mono text-[10.5px] tabular-nums text-[#64748b] whitespace-nowrap">
                        {item.count > 0 ? item.count.toLocaleString() : '—'}
                      </td>
                      <td className="w-px px-2 py-0.5 text-right whitespace-nowrap">
                        <div className="inline-flex items-center rounded border border-[#cbd5e1] bg-white p-0.5">
                          <button
                            type="button"
                            onClick={() => setMappingForValue(item.value, 'Acquisition')}
                            className={`inline-flex items-center gap-0.5 rounded px-1.5 py-0.5 text-[10.5px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                              group === 'Acquisition'
                                ? 'bg-[#0369a1] text-white'
                                : 'text-[#475569] hover:text-[#0369a1] hover:bg-[#f0f9ff]'
                            }`}
                          >
                            {group === 'Acquisition' && <Check className="h-2.5 w-2.5" />}
                            Acquisition Customer
                          </button>
                          <button
                            type="button"
                            onClick={() => setMappingForValue(item.value, 'Old Customer')}
                            className={`inline-flex items-center gap-0.5 rounded px-1.5 py-0.5 text-[10.5px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                              group === 'Old Customer'
                                ? 'bg-[#15803d] text-white'
                                : 'text-[#475569] hover:text-[#15803d] hover:bg-[#f0fdf4]'
                            }`}
                          >
                            {group === 'Old Customer' && <Check className="h-2.5 w-2.5" />}
                            Old Customer
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#e2e8f0] bg-[#f8fafc] px-2.5 py-1.5 shrink-0">
          <span className={`text-[10.5px] font-mono ${counts.unmatched > 0 ? 'font-semibold text-[#dc2626]' : 'text-[#475569]'}`}>
            {counts.unmatched > 0
              ? `${counts.unmatched} unmatched value${counts.unmatched === 1 ? '' : 's'} highlighted`
              : 'All values matched · Auto-applied'}
          </span>
          {!inline && onClose && (
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer"
            >
              Done
            </button>
          )}
        </div>
    </div>
  );
};

export const LeadStatusMappingModal: React.FC<LeadStatusMappingModalProps> = ({
  isOpen,
  items,
  customMapping,
  onApply,
  error = null,
  onClose,
}) => {
  if (!isOpen) return null;
  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/45 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="lead-status-modal-title"
      onClick={onClose}
    >
      <LeadStatusMappingPanel
        items={items}
        customMapping={customMapping}
        onApply={onApply}
        error={error}
        onClose={onClose}
      />
    </div>
  );
};
