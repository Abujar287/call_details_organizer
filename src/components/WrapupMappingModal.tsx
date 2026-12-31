import React, { useEffect, useId, useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  Check,
  Download,
  FileSpreadsheet,
  FileText,
  RotateCcw,
  Search,
  Sparkles,
  Tag,
  X,
} from 'lucide-react';
import { ParseProgress, UniqueWrapupItem, WrapupMapping } from '../types/schema';
import {
  buildAutoWrapupMapping,
  DEFAULT_WRAPUP_CANONICAL_RULES,
  DEFAULT_WRAPUP_MAPPING,
} from '../utils/defaultWrapupMapping';
import { formatProgressPct } from '../utils/formatters';

export interface WrapupMappingPanelProps {
  columnName: string;
  totalRows: number;
  items: UniqueWrapupItem[];
  isLoading: boolean;
  progress: ParseProgress | null;
  activeMapping: WrapupMapping;
  onApply: (nextMapping: WrapupMapping) => void;
  onClose?: () => void;
  onReload?: () => void;
  hasFiles?: boolean;
  inline?: boolean;
}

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

export const WrapupMappingPanel: React.FC<WrapupMappingPanelProps> = ({
  columnName,
  totalRows,
  items,
  isLoading,
  progress,
  activeMapping,
  onApply,
  onClose,
  onReload,
  hasFiles = true,
  inline = false,
}) => {
  const datalistId = useId();
  const [draft, setDraft] = useState<WrapupMapping>({});
  const [search, setSearch] = useState('');
  const [filterMode, setFilterMode] = useState<'all' | 'changed' | 'same'>('all');
  const [selectedValues, setSelectedValues] = useState<Set<string>>(new Set());
  const [bulkTarget, setBulkTarget] = useState('');
  const [exportMenuOpen, setExportMenuOpen] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const exportMenuRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    setDraft({ ...activeMapping });
  }, [activeMapping]);

  useEffect(() => {
    if (!exportMenuOpen) return;
    const handleOutside = (e: MouseEvent) => {
      if (exportMenuRef.current && !exportMenuRef.current.contains(e.target as Node)) {
        setExportMenuOpen(false);
      }
    };
    window.addEventListener('mousedown', handleOutside);
    return () => window.removeEventListener('mousedown', handleOutside);
  }, [exportMenuOpen]);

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

  const effectiveItems = useMemo<UniqueWrapupItem[]>(() => {
    if (items.length > 0) return items;
    const keys = new Set<string>([
      ...Object.keys(DEFAULT_WRAPUP_CANONICAL_RULES),
      ...Object.keys(activeMapping),
      ...Object.keys(draft),
    ]);
    return Array.from(keys)
      .sort((a, b) => a.localeCompare(b))
      .map((value) => ({ value, count: 0 }));
  }, [items, activeMapping, draft]);

  const uniqueSuggestions = useMemo(() => {
    const set = new Set<string>();
    for (const it of effectiveItems) {
      if (it.value) set.add(it.value);
    }
    Object.values(DEFAULT_WRAPUP_CANONICAL_RULES).forEach((v) => {
      if (v) set.add(v);
    });
    Object.values(draft).forEach((v) => {
      if (v) set.add(v);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [effectiveItems, draft]);

  const changedCount = useMemo(() => {
    let count = 0;
    for (const it of effectiveItems) {
      if (getTarget(it.value) !== it.value) count++;
    }
    return count;
  }, [effectiveItems, draft]); // eslint-disable-line react-hooks/exhaustive-deps

  const hasUserChanges = useMemo(() => {
    const clean = (m: WrapupMapping): Record<string, string> => {
      const out: Record<string, string> = {};
      for (const k of Object.keys(m)) {
        if (m[k] !== k) out[k] = m[k];
      }
      return out;
    };
    const d = clean(draft);
    const a = clean(activeMapping);
    const dKeys = Object.keys(d);
    const aKeys = Object.keys(a);
    if (dKeys.length !== aKeys.length) return true;
    for (const k of dKeys) {
      if (a[k] !== d[k]) return true;
    }
    return false;
  }, [draft, activeMapping]);

  const filteredItems = useMemo(() => {
    const q = search.trim().toLowerCase();
    return effectiveItems.filter((it) => {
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
  }, [effectiveItems, search, filterMode, draft]); // eslint-disable-line react-hooks/exhaustive-deps

  const allVisibleSelected =
    filteredItems.length > 0 && filteredItems.every((it) => selectedValues.has(it.value));

  const handleAutoMap = () => {
    if (items.length === 0) {
      setDraft({ ...DEFAULT_WRAPUP_MAPPING });
      return;
    }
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
    if (!inline && onClose) onClose();
  };

  const buildExportRows = () => {
    return effectiveItems.map((it) => {
      const target = getTarget(it.value);
      return {
        uniqueValue: it.value === '' ? '(Empty)' : it.value,
        rows: it.count,
        mappedOutput: target === '' ? '(Empty)' : target,
        status: target === it.value ? 'Same' : 'Mapped',
      };
    });
  };

  const canExport = effectiveItems.length > 0 && !isLoading && !isExporting;

  const handleExportCsv = async () => {
    const rows = buildExportRows();
    if (rows.length === 0) return;
    setExportMenuOpen(false);
    const esc = (val: string | number) => {
      const s = String(val);
      return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
    };
    const lines = [
      ['Unique Value', 'Rows', 'Mapped Output', 'Status'].map(esc).join(','),
      ...rows.map((r) => [r.uniqueValue, r.rows, r.mappedOutput, r.status].map(esc).join(',')),
    ];
    const blob = new Blob(['\uFEFF', lines.join('\r\n')], {
      type: 'text/csv;charset=utf-8;',
    });
    const { triggerBlobDownload } = await import('../utils/saveFile');
    triggerBlobDownload(blob, 'wrapup_mapping.csv');
  };

  const handleExportXlsx = async () => {
    const rows = buildExportRows();
    if (rows.length === 0) return;
    setExportMenuOpen(false);
    setIsExporting(true);
    try {
      const [{ FastXlsxWriter }, { triggerBlobDownload }] = await Promise.all([
        import('../utils/fastXlsx'),
        import('../utils/saveFile'),
      ]);
      const writer = new FastXlsxWriter();
      writer.beginSheet(
        'Sheet1',
        ['Unique Value', 'Rows', 'Mapped Output', 'Status'],
        [36, 12, 36, 12]
      );
      const types = [1, 2, 1, 1];
      const styles = [1, 2, 1, 1];
      for (const r of rows) {
        writer.appendTypedRow(
          types,
          [r.uniqueValue, '', r.mappedOutput, r.status],
          [0, r.rows, 0, 0],
          styles,
          4
        );
      }
      await writer.finishSheet();
      const blob = await writer.buildBlob();
      triggerBlobDownload(blob, 'wrapup_mapping.xlsx');
    } finally {
      setIsExporting(false);
    }
  };

  return (
    <div
      className={
        inline
          ? 'w-fit max-w-full h-full flex flex-col rounded-xl border border-[#e2e8f0] bg-white overflow-hidden min-h-0'
          : 'w-full max-w-4xl max-h-[88vh] flex flex-col rounded-xl border border-[#e2e8f0] bg-white shadow-2xl overflow-hidden'
      }
      onClick={inline ? undefined : (e) => e.stopPropagation()}
    >
        <datalist id={datalistId}>
          {uniqueSuggestions.map((val) => (
            <option key={val} value={val} />
          ))}
        </datalist>

        {/* Header */}
        <div className="flex flex-wrap items-center gap-2 border-b border-[#e2e8f0] px-2 py-1 shrink-0">
          <div className="flex items-center gap-1.5 min-w-0">
            <div className="flex h-5 w-5 items-center justify-center rounded bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0] shrink-0">
              <Tag className="h-2.5 w-2.5" />
            </div>
            <div className="min-w-0 leading-tight">
              <h2
                id={inline ? undefined : 'wrapup-modal-title'}
                className="text-[11.5px] font-semibold text-[#0f172a] whitespace-nowrap"
              >
                {inline ? 'Wrap Up Mapping' : `${columnName} · Unique Values & Mapping`}
              </h2>
              <p className="text-[10px] font-numeric tabular-nums text-[#64748b] whitespace-nowrap">
                {isLoading
                  ? 'Scanning unique values…'
                  : items.length > 0
                    ? `${items.length.toLocaleString()} unique · ${totalRows.toLocaleString()} rows · ${changedCount.toLocaleString()} mapped`
                    : `${effectiveItems.length.toLocaleString()} default rules · ${changedCount.toLocaleString()} mapped`}
              </p>
            </div>
          </div>

          <div className="flex items-center gap-1 ml-auto shrink-0">
            <div className="relative" ref={exportMenuRef}>
              <button
                type="button"
                disabled={!canExport}
                onClick={() => setExportMenuOpen((prev) => !prev)}
                className="inline-flex items-center gap-1 rounded border border-[#86efac] bg-[#ecfdf5] hover:bg-[#dcfce7] px-1.5 py-0.5 text-[10.5px] font-semibold text-[#15803d] disabled:opacity-40 cursor-pointer whitespace-nowrap shrink-0"
                title="Export Wrap-up Mapping only"
              >
                <Download className="h-2.5 w-2.5" />
                {isExporting ? 'Exporting…' : 'Export'}
              </button>
              {exportMenuOpen && (
                <div className="absolute right-0 top-full mt-1 z-30 min-w-[152px] rounded-lg border border-[#cbd5e1] bg-white py-1 shadow-lg">
                  <button
                    type="button"
                    onClick={() => void handleExportXlsx()}
                    className="w-full flex items-center gap-2 px-2.5 py-1.5 text-left text-[11px] font-medium text-[#0f172a] hover:bg-[#f1f5f9] cursor-pointer"
                  >
                    <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d]" />
                    Excel (.xlsx)
                  </button>
                  <button
                    type="button"
                    onClick={handleExportCsv}
                    className="w-full flex items-center gap-2 px-2.5 py-1.5 text-left text-[11px] font-medium text-[#0f172a] hover:bg-[#f1f5f9] cursor-pointer"
                  >
                    <FileText className="h-3.5 w-3.5 text-[#475569]" />
                    CSV (.csv)
                  </button>
                </div>
              )}
            </div>

            {inline ? (
              onReload ? (
                <button
                  type="button"
                  disabled={!hasFiles || isLoading}
                  onClick={onReload}
                  className="inline-flex items-center gap-1 rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] px-1.5 py-0.5 text-[10.5px] font-semibold text-[#334155] disabled:opacity-40 cursor-pointer whitespace-nowrap shrink-0"
                >
                  <RotateCcw className={`h-2.5 w-2.5 text-[#15803d] ${isLoading ? 'animate-spin' : ''}`} />
                  {items.length > 0 ? 'Rescan' : 'Scan Values'}
                </button>
              ) : null
            ) : (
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
                    {formatProgressPct(progress.percent)}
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
            <div className="flex flex-wrap items-center gap-1.5 border-b border-[#e2e8f0] bg-[#f8fafc] px-2 py-1 shrink-0">
              <div className="flex flex-wrap items-center gap-1">
                <div className="relative">
                  <Search className="pointer-events-none h-2.5 w-2.5 text-[#64748b] absolute left-1.5 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={search}
                    onChange={(e) => setSearch(e.target.value)}
                    placeholder="Filter values…"
                    className="w-32 rounded border border-[#cbd5e1] bg-white pl-5 pr-4 py-0.5 text-[10.5px] text-[#0f172a] placeholder:text-[#94a3b8] focus:border-[#15803d] focus:outline-none"
                  />
                  {search && (
                    <button
                      type="button"
                      onClick={() => setSearch('')}
                      aria-label="Clear search"
                      className="absolute right-1 top-1/2 -translate-y-1/2 text-[#64748b] hover:text-[#0f172a] cursor-pointer"
                    >
                      <X className="h-2.5 w-2.5" />
                    </button>
                  )}
                </div>

                <div className="flex items-center rounded border border-[#cbd5e1] bg-white p-0.5 text-[10.5px]">
                  <button
                    type="button"
                    onClick={() => setFilterMode('all')}
                    className={`px-1.5 py-0.5 rounded font-medium cursor-pointer whitespace-nowrap ${
                      filterMode === 'all'
                        ? 'bg-[#0f172a] text-white'
                        : 'text-[#64748b] hover:text-[#0f172a]'
                    }`}
                  >
                    All ({effectiveItems.length})
                  </button>
                  <button
                    type="button"
                    onClick={() => setFilterMode('changed')}
                    className={`px-1.5 py-0.5 rounded font-medium cursor-pointer whitespace-nowrap ${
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
                    className={`px-1.5 py-0.5 rounded font-medium cursor-pointer whitespace-nowrap ${
                      filterMode === 'same'
                        ? 'bg-[#334155] text-white'
                        : 'text-[#64748b] hover:text-[#0f172a]'
                    }`}
                  >
                    Same ({effectiveItems.length - changedCount})
                  </button>
                </div>
              </div>

              <div className="flex items-center gap-1 ml-auto shrink-0">
                <button
                  type="button"
                  onClick={handleAutoMap}
                  className="inline-flex items-center gap-1 px-1.5 py-0.5 text-[10.5px] font-semibold rounded bg-[#15803d] hover:bg-[#166534] text-white transition-colors cursor-pointer whitespace-nowrap"
                >
                  <Sparkles className="h-2.5 w-2.5" />
                  Auto Map
                </button>
                <button
                  type="button"
                  onClick={handleAllSame}
                  className="inline-flex items-center gap-1 px-1.5 py-0.5 text-[10.5px] font-medium rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#334155] transition-colors cursor-pointer whitespace-nowrap"
                >
                  <RotateCcw className="h-2.5 w-2.5 text-[#64748b]" />
                  All Same
                </button>
              </div>
            </div>

            {/* Bulk Mapping Bar when rows checked */}
            {selectedValues.size > 0 && (
              <div className="flex flex-wrap items-center justify-between gap-2 border-b border-[#bbf7d0] bg-[#ecfdf5] px-2.5 py-1 text-[11px] shrink-0">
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
                          aria-label="Select all visible unique values"
                          className="h-3 w-3 accent-[#15803d] cursor-pointer"
                        />
                      </th>
                      <th className="px-2 py-1 font-semibold whitespace-nowrap">Unique Value</th>
                      <th className="w-px px-1.5 py-1 font-semibold text-right whitespace-nowrap">Rows</th>
                      <th className="w-px px-0.5 py-1 text-center whitespace-nowrap" aria-hidden="true" />
                      <th className="px-2 py-1 font-semibold whitespace-nowrap">Mapped Output</th>
                      <th className="w-px px-2 py-1 font-semibold text-right whitespace-nowrap">Action</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    {filteredItems.map((item) => {
                      const target = getTarget(item.value);
                      const isSame = target === item.value;
                      const isChecked = selectedValues.has(item.value);
                      const isEmptySource = item.value === '';
                      const inputSize = Math.min(
                        44,
                        Math.max(12, Math.max(target.length, item.value.length || 7) + 2)
                      );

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
                              aria-label={`Select ${item.value || '(Empty)'}`}
                              className="h-3 w-3 accent-[#15803d] cursor-pointer"
                            />
                          </td>

                          <td className="px-2 py-1 whitespace-nowrap">
                            {isEmptySource ? (
                              <span className="inline-block rounded bg-[#f1f5f9] px-1 py-0.5 font-mono text-[10.5px] text-[#64748b] italic">
                                (Empty)
                              </span>
                            ) : (
                              <span
                                title={item.value}
                                className="inline-block max-w-[260px] truncate align-middle font-medium text-[11px] text-[#0f172a]"
                              >
                                {item.value}
                              </span>
                            )}
                          </td>

                          <td className="w-px px-1.5 py-1 text-right font-mono text-[10.5px] tabular-nums text-[#64748b] whitespace-nowrap">
                            {items.length > 0 || item.count > 0 ? item.count.toLocaleString() : '—'}
                          </td>

                          <td className="w-px px-0.5 py-1 text-center text-[#94a3b8] whitespace-nowrap">
                            <ArrowRight className="h-2.5 w-2.5 inline" />
                          </td>

                          <td className="px-2 py-0.5 whitespace-nowrap">
                            <input
                              type="text"
                              size={inputSize}
                              list={datalistId}
                              value={target}
                              placeholder={isEmptySource ? '(Empty)' : item.value}
                              onChange={(e) => setTarget(item.value, e.target.value)}
                              aria-label={`Map value for ${item.value || '(Empty)'}`}
                              className={`w-auto max-w-[280px] rounded border px-1.5 py-0.5 text-[11px] focus:outline-none ${
                                !isSame
                                  ? 'border-[#15803d] bg-white font-semibold text-[#14532d] focus:ring-1 focus:ring-[#15803d]'
                                  : 'border-[#cbd5e1] bg-white text-[#0f172a] focus:border-[#15803d]'
                              }`}
                            />
                          </td>

                          <td className="w-px px-2 py-0.5 text-right whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => setTarget(item.value, item.value)}
                              className={`inline-flex items-center gap-0.5 rounded border px-1.5 py-0.5 text-[10.5px] font-semibold transition-colors cursor-pointer whitespace-nowrap ${
                                isSame
                                  ? 'border-[#86efac] bg-[#dcfce7] text-[#15803d]'
                                  : 'border-[#cbd5e1] bg-white text-[#475569] hover:border-[#15803d] hover:text-[#15803d]'
                              }`}
                            >
                              {isSame && <Check className="h-2.5 w-2.5" />}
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

            {/* Footer — Apply Mapping hidden until user changes a value */}
            <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#e2e8f0] bg-[#f8fafc] px-2.5 py-1.5 shrink-0">
              <span className="text-[10.5px] font-mono text-[#475569]">
                {changedCount === 0
                  ? 'All values kept same'
                  : hasUserChanges
                    ? `${changedCount} mapped · unsaved changes`
                    : `${changedCount} value${changedCount === 1 ? '' : 's'} applied by default`}
              </span>
              <div className="flex items-center gap-2">
                {!inline && onClose && (
                  <button
                    type="button"
                    onClick={onClose}
                    className="px-3 py-1 text-xs font-medium rounded-md border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#334155] cursor-pointer"
                  >
                    Cancel
                  </button>
                )}
                {hasUserChanges && (
                  <button
                    type="button"
                    onClick={handleSave}
                    className="px-3.5 py-1 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer"
                  >
                    Apply Mapping
                  </button>
                )}
              </div>
            </div>
          </>
        )}
    </div>
  );
};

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
  if (!isOpen) return null;
  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/45 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="wrapup-modal-title"
      onClick={onClose}
    >
      <WrapupMappingPanel
        columnName={columnName}
        totalRows={totalRows}
        items={items}
        isLoading={isLoading}
        progress={progress}
        activeMapping={activeMapping}
        onApply={onApply}
        onClose={onClose}
      />
    </div>
  );
};
