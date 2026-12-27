import React, { useEffect, useId, useMemo, useState } from 'react';
import {
  ArrowRight,
  Check,
  RotateCcw,
  Search,
  Sparkles,
  Tag,
  X,
} from 'lucide-react';
import { ParseProgress, UniqueWrapupItem, WrapupMapping } from '../types/schema';
import { buildAutoWrapupMapping } from '../utils/typeEngine';

interface WrapupMappingModalProps {
  isOpen: boolean;
  columnName: string;
  totalRows: number;
  items: UniqueWrapupItem[];
  isLoading: boolean;
  progress: ParseProgress | null;
  activeMapping: WrapupMapping;
  onApply: (nextMapping: WrapupMapping) => void;
  onClose: () => void;
}

export const WrapupMappingModal: React.FC<WrapupMappingModalProps> = ({
  isOpen,
  columnName,
  totalRows,
  items,
  isLoading,
  progress,
  activeMapping,
  onApply,
  onClose,
}) => {
  const datalistId = useId();
  const [draft, setDraft] = useState<WrapupMapping>({});
  const [search, setSearch] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'changed' | 'same'>('all');
  const [selectedValues, setSelectedValues] = useState<Set<string>>(new Set());
  const [bulkTarget, setBulkTarget] = useState('');

  useEffect(() => {
    if (isOpen) {
      setDraft({ ...activeMapping });
      setSearch('');
      setFilterMode('all');
      setSelectedValues(new Set());
      setBulkTarget('');
    }
  }, [isOpen, activeMapping]);

  useEffect(() => {
    if (!isOpen) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [isOpen, onClose]);

  const getTarget = (source: string): string => {
    return Object.prototype.hasOwnProperty.call(draft, source) ? draft[source] : source;
  };

  const setTarget = (source: string, target: string) => {
    setDraft((prev) => {
      const next = { ...prev };
      if (target === source) {
        delete next[source];
      } else {
        next[source] = target;
      }
      return next;
    });
  };

  const uniqueSuggestions = useMemo(() => {
    const set = new Set<string>();
    for (const it of items) {
      if (it.value) set.add(it.value);
    }
    Object.values(draft).forEach((v) => {
      if (v) set.add(v);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [items, draft]);

  const changedCount = useMemo(() => {
    let count = 0;
    for (const it of items) {
      if (getTarget(it.value) !== it.value) count++;
    }
    return count;
  }, [items, draft]); // eslint-disable-line react-hooks/exhaustive-deps

  const filteredItems = useMemo(() => {
    const q = search.trim().toLowerCase();
    return items.filter((it) => {
      const target = getTarget(it.value);
      const isChanged = target !== it.value;
      if (filterMode === 'changed' && !isChanged) return false;
      if (filterMode === 'same' && isChanged) return false;
      if (q) {
        const srcMatch = it.value.toLowerCase().includes(q);
        const tgtMatch = target.toLowerCase().includes(q);
        if (!srcMatch && !tgtMatch) return false;
      }
      return true;
    });
  }, [items, search, filterMode, draft]); // eslint-disable-line react-hooks/exhaustive-deps

  if (!isOpen) return null;

  const allVisibleSelected =
    filteredItems.length > 0 && filteredItems.every((it) => selectedValues.has(it.value));

  const handleAutoMap = () => {
    const auto = buildAutoWrapupMapping(items);
    setDraft(auto);
  };

  const handleAllSame = () => {
    setDraft({});
  };

  const handleApplyBulk = () => {
    if (selectedValues.size === 0) return;
    setDraft((prev) => {
      const next = { ...prev };
      selectedValues.forEach((src) => {
        if (bulkTarget === src) {
          delete next[src];
        } else {
          next[src] = bulkTarget;
        }
      });
      return next;
    });
    setSelectedValues(new Set());
  };

  const handleBulkSame = () => {
    if (selectedValues.size === 0) return;
    setDraft((prev) => {
      const next = { ...prev };
      selectedValues.forEach((src) => {
        delete next[src];
      });
      return next;
    });
    setSelectedValues(new Set());
  };

  const handleSave = () => {
    const cleaned: WrapupMapping = {};
    for (const key in draft) {
      if (draft[key] !== key) {
        cleaned[key] = draft[key];
      }
    }
    onApply(cleaned);
    onClose();
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/45 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="wrapup-modal-title"
      onClick={onClose}
    >
      <div
        className="w-full max-w-4xl max-h-[88vh] flex flex-col rounded-xl border border-[#e2e8f0] bg-white shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <datalist id={datalistId}>
          {uniqueSuggestions.map((val) => (
            <option key={val} value={val} />
          ))}
        </datalist>

        {/* Modal Header */}
        <div className="flex items-start justify-between gap-4 border-b border-[#e2e8f0] px-5 py-4 shrink-0">
          <div className="flex items-center gap-2.5">
            <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0] shrink-0">
              <Tag className="h-4 w-4" />
            </div>
            <div>
              <h2 id="wrapup-modal-title" className="text-base font-semibold text-[#0f172a]">
                {columnName} · Unique Values &amp; Mapping
              </h2>
              <p className="text-xs font-mono tabular-nums text-[#64748b]">
                {isLoading
                  ? 'Scanning unique values…'
                  : `${items.length.toLocaleString()} unique · ${totalRows.toLocaleString()} rows`}
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            aria-label="Close"
            className="rounded-md p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Loading State */}
        {isLoading ? (
          <div className="p-8 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
              <span className="font-semibold text-[#0f172a]">
                {progress?.phase || 'Extracting unique values…'}
              </span>
              <div className="flex items-center gap-2.5 font-mono tabular-nums">
                {progress?.rowsLoaded ? (
                  <span className="text-[#475569]">
                    {progress.rowsLoaded.toLocaleString()} rows
                  </span>
                ) : null}
                {progress?.percent !== undefined && (
                  <span className="rounded bg-[#ecfdf5] border border-[#bbf7d0] px-2 py-0.5 font-bold text-[#15803d]">
                    {progress.percent}%
                  </span>
                )}
              </div>
            </div>
            <div className="h-2.5 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
              <div
                className="h-full bg-[#15803d] transition-all duration-150"
                style={{ width: `${Math.max(4, progress?.percent ?? 35)}%` }}
              />
            </div>
          </div>
        ) : (
          <>
            {/* Top Controls: Search, Filter Tabs, Auto Map & All Same */}
            <div className="flex flex-wrap items-center justify-between gap-2.5 border-b border-[#e2e8f0] bg-[#f8fafc] px-5 py-2.5 shrink-0">
              <div className="flex flex-wrap items-center gap-2">
                <div className="relative">
                  <Search className="pointer-events-none h-3.5 w-3.5 text-[#64748b] absolute left-2.5 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={search}
                    onChange={(e) => setSearch(e.target.value)}
                    placeholder="Filter unique values…"
                    className="w-48 sm:w-56 rounded-md border border-[#cbd5e1] bg-white pl-8 pr-7 py-1.5 text-xs text-[#0f172a] placeholder:text-[#94a3b8] focus:border-[#15803d] focus:outline-none"
                  />
                  {search && (
                    <button
                      type="button"
                      onClick={() => setSearch('')}
                      aria-label="Clear search"
                      className="absolute right-2 top-1/2 -translate-y-1/2 text-[#64748b] hover:text-[#0f172a] cursor-pointer"
                    >
                      <X className="h-3 w-3" />
                    </button>
                  )}
                </div>

                <div className="flex items-center rounded-md border border-[#cbd5e1] bg-white p-0.5 text-xs">
                  <button
                    type="button"
                    onClick={() => setFilterMode('all')}
                    className={`px-2 py-1 rounded font-medium cursor-pointer ${
                      filterMode === 'all'
                        ? 'bg-[#0f172a] text-white'
                        : 'text-[#64748b] hover:text-[#0f172a]'
                    }`}
                  >
                    All ({items.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setFilterMode('changed')}
                    className={`px-2 py-1 rounded font-medium cursor-pointer ${
                      filterMode === 'changed'
                        ? 'bg-[#15803d] text-white'
                        : 'text-[#64748b] hover:text-[#0f172a]'
                    }`}
                  >
                    Mapped ({changedCount})
                  </button>
                  <button
                    type="button"
                    onClick={() => setFilterMode('same')}
                    className={`px-2 py-1 rounded font-medium cursor-pointer ${
                      filterMode === 'same'
                        ? 'bg-[#334155] text-white'
                        : 'text-[#64748b] hover:text-[#0f172a]'
                    }`}
                  >
                    Same ({items.length - changedCount})
                  </button>
                </div>
              </div>

              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handleAutoMap}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white transition-colors cursor-pointer whitespace-nowrap"
                >
                  <Sparkles className="h-3.5 w-3.5" />
                  Auto Map
                </button>
                <button
                  type="button"
                  onClick={handleAllSame}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#334155] transition-colors cursor-pointer whitespace-nowrap"
                >
                  <RotateCcw className="h-3.5 w-3.5 text-[#64748b]" />
                  All Same
                </button>
              </div>
            </div>

            {/* Bulk Mapping Bar when rows checked */}
            {selectedValues.size > 0 && (
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#bbf7d0] bg-[#ecfdf5] px-5 py-2 text-xs shrink-0">
                <span className="font-mono font-semibold text-[#15803d]">
                  {selectedValues.size} selected
                </span>
                <div className="flex flex-wrap items-center gap-2">
                  <input
                    type="text"
                    list={datalistId}
                    value={bulkTarget}
                    onChange={(e) => setBulkTarget(e.target.value)}
                    placeholder="Map selected to…"
                    className="w-48 sm:w-56 rounded-md border border-[#86efac] bg-white px-2.5 py-1 text-xs text-[#0f172a] focus:border-[#15803d] focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={handleApplyBulk}
                    className="px-3 py-1 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer"
                  >
                    Apply to Selected
                  </button>
                  <button
                    type="button"
                    onClick={handleBulkSame}
                    className="px-2.5 py-1 text-xs font-medium rounded-md border border-[#86efac] bg-white hover:bg-[#dcfce7] text-[#15803d] cursor-pointer"
                  >
                    Keep Same
                  </button>
                </div>
              </div>
            )}

            {/* Unique Values Table */}
            <div className="flex-1 overflow-y-auto min-h-0 bg-white">
              {filteredItems.length === 0 ? (
                <div className="py-12 text-center text-xs text-[#64748b]">
                  No Wrap-up Description values match your filter.
                </div>
              ) : (
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                    <tr>
                      <th className="w-10 px-4 py-2 text-center">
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
                          aria-label="Select all visible unique values"
                          className="h-3.5 w-3.5 accent-[#15803d] cursor-pointer"
                        />
                      </th>
                      <th className="px-3 py-2 font-semibold">Unique Value</th>
                      <th className="w-24 px-3 py-2 font-semibold text-right">Rows</th>
                      <th className="w-8 px-1 py-2 text-center" aria-hidden="true" />
                      <th className="px-3 py-2 font-semibold">Mapped Output (Manual or Same)</th>
                      <th className="w-28 px-4 py-2 font-semibold text-right">Quick Option</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    {filteredItems.map((item) => {
                      const target = getTarget(item.value);
                      const isSame = target === item.value;
                      const isChecked = selectedValues.has(item.value);
                      const isEmptySource = item.value === '';

                      return (
                        <tr
                          key={item.value || '__empty__'}
                          className={
                            !isSame
                              ? 'bg-[#f0fdf4]/70'
                              : isChecked
                                ? 'bg-[#f8fafc]'
                                : 'hover:bg-[#f8fafc]'
                          }
                        >
                          <td className="px-4 py-2 text-center">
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
                              aria-label={`Select ${item.value || '(Empty)'}`}
                              className="h-3.5 w-3.5 accent-[#15803d] cursor-pointer"
                            />
                          </td>

                          <td className="px-3 py-2 max-w-[240px]">
                            {isEmptySource ? (
                              <span className="inline-block rounded bg-[#f1f5f9] px-2 py-0.5 font-mono text-[11px] text-[#64748b] italic">
                                (Empty)
                              </span>
                            ) : (
                              <span
                                title={item.value}
                                className="font-medium text-[#0f172a] break-words"
                              >
                                {item.value}
                              </span>
                            )}
                          </td>

                          <td className="px-3 py-2 text-right font-mono tabular-nums text-[#64748b]">
                            {item.count.toLocaleString()}
                          </td>

                          <td className="px-1 py-2 text-center text-[#94a3b8]">
                            <ArrowRight className="h-3.5 w-3.5 inline" />
                          </td>

                          <td className="px-3 py-1.5">
                            <input
                              type="text"
                              list={datalistId}
                              value={target}
                              placeholder={isEmptySource ? '(Empty)' : item.value}
                              onChange={(e) => setTarget(item.value, e.target.value)}
                              aria-label={`Map value for ${item.value || '(Empty)'}`}
                              className={`w-full rounded-md border px-2.5 py-1.5 text-xs focus:outline-none ${
                                !isSame
                                  ? 'border-[#15803d] bg-white font-semibold text-[#14532d] focus:ring-1 focus:ring-[#15803d]'
                                  : 'border-[#cbd5e1] bg-white text-[#0f172a] focus:border-[#15803d]'
                              }`}
                            />
                          </td>

                          <td className="px-4 py-1.5 text-right">
                            <button
                              type="button"
                              onClick={() => setTarget(item.value, item.value)}
                              className={`inline-flex items-center gap-1 rounded-md border px-2.5 py-1 text-[11px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                                isSame
                                  ? 'border-[#86efac] bg-[#dcfce7] text-[#15803d]'
                                  : 'border-[#cbd5e1] bg-white text-[#475569] hover:border-[#15803d] hover:text-[#15803d]'
                              }`}
                            >
                              {isSame && <Check className="h-3 w-3" />}
                              Same
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              )}
            </div>

            {/* Footer */}
            <div className="flex flex-wrap items-center justify-between gap-3 border-t border-[#e2e8f0] bg-[#f8fafc] px-5 py-3 shrink-0">
              <span className="text-xs font-mono text-[#475569]">
                {changedCount === 0
                  ? 'All values kept same'
                  : `${changedCount} value${changedCount === 1 ? '' : 's'} mapped`}
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={onClose}
                  className="px-3.5 py-1.5 text-xs font-medium rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#334155] cursor-pointer"
                >
                  Cancel
                </button>
                <button
                  type="button"
                  onClick={handleSave}
                  className="px-4 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer"
                >
                  Apply Mapping
                </button>
              </div>
            </div>
          </>
        )}
      </div>
    </div>
  );
};
