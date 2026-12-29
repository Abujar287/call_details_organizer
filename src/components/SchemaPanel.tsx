import React, { useEffect, useMemo, useRef, useState } from 'react';
import { RotateCcw, Search, Tag, Type, X } from 'lucide-react';
import {
  COLUMN_TYPE_LABELS,
  ColumnConfig,
  ColumnType,
  DATE_FORMAT_OPTIONS,
  DURATION_FORMAT_OPTIONS,
  DateOutputFormat,
  DurationOutputFormat,
  ErrorHandlingStrategy,
} from '../types/schema';
import { normalizeHeaderKey } from '../utils/formatters';

interface SchemaPanelProps {
  columns: ColumnConfig[];
  sourceHeaders?: string[];
  selectedColumnId: string | null;
  wrapupMappedCount?: number;
  onOpenWrapupMapping?: () => void;
  onSelectColumn: (colId: string) => void;
  onUpdateColumn: (colId: string, patch: Partial<ColumnConfig>) => void;
  onMapColumnSource?: (colId: string, sourceIndex: number) => void;
  onAutoDetectAll: () => void;
  onSetAllToText: () => void;
  title?: string;
  globalErrorHandling?: ErrorHandlingStrategy;
  onChangeGlobalErrorHandling?: (strategy: ErrorHandlingStrategy) => void;
  showColumnErrorHandling?: boolean;
  onClose?: () => void;
  rawSamples?: string[];
  formattedSamples?: string[];
  fullWidth?: boolean;
}

const COLUMN_TYPE_OPTIONS: ColumnType[] = [
  'string',
  'integer',
  'decimal',
  'boolean',
  'date',
  'duration',
  'currency',
  'time_period',
  'talktime_mapping',
];

export const SchemaPanel: React.FC<SchemaPanelProps> = ({
  columns,
  sourceHeaders = [],
  selectedColumnId,
  wrapupMappedCount = 0,
  onOpenWrapupMapping,
  onSelectColumn,
  onUpdateColumn,
  onMapColumnSource,
  onAutoDetectAll,
  onSetAllToText,
  title,
  globalErrorHandling,
  onChangeGlobalErrorHandling,
  showColumnErrorHandling = false,
  onClose,
  rawSamples,
  formattedSamples,
  fullWidth = false,
}) => {
  const [searchQuery, setSearchQuery] = useState('');
  const searchInputRef = useRef<HTMLInputElement | null>(null);
  const rowRefs = useRef<Record<string, HTMLDivElement | null>>({});

  useEffect(() => {
    const onKeyDown = (e: KeyboardEvent) => {
      if (
        e.key === '/' &&
        document.activeElement?.tagName !== 'INPUT' &&
        document.activeElement?.tagName !== 'TEXTAREA' &&
        document.activeElement?.tagName !== 'SELECT'
      ) {
        e.preventDefault();
        searchInputRef.current?.focus();
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  useEffect(() => {
    if (selectedColumnId && rowRefs.current[selectedColumnId]) {
      rowRefs.current[selectedColumnId]?.scrollIntoView({
        block: 'nearest',
        behavior: 'smooth',
      });
    }
  }, [selectedColumnId]);

  const filteredColumns = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return columns;
    return columns.filter((col) => {
      const mappedSource = col.index >= 0 ? (sourceHeaders[col.index] ?? '').toLowerCase() : '';
      return col.name.toLowerCase().includes(q) || mappedSource.includes(q);
    });
  }, [columns, sourceHeaders, searchQuery]);

  const mappedCount = useMemo(
    () =>
      columns.filter((c) => {
        const k = normalizeHeaderKey(c.name);
        return c.index >= 0 || c.isComputed || k === 'timeperiod' || k === 'talktimemapping';
      }).length,
    [columns]
  );

  const unmatchedCount = columns.length - mappedCount;

  const activePreviewColIdx = useMemo(() => {
    if (!formattedSamples || columns.length === 0) return -1;
    if (selectedColumnId) {
      const idx = columns.findIndex((c) => c.id === selectedColumnId);
      if (idx >= 0) return idx;
    }
    const firstWithSample = columns.findIndex(
      (_, idx) => (formattedSamples[idx] ?? '').trim() !== '' || (rawSamples?.[idx] ?? '').trim() !== ''
    );
    return firstWithSample >= 0 ? firstWithSample : 0;
  }, [columns, selectedColumnId, formattedSamples, rawSamples]);

  const activePreviewCol = activePreviewColIdx >= 0 ? columns[activePreviewColIdx] : null;
  const activeRawSample = activePreviewColIdx >= 0 ? (rawSamples?.[activePreviewColIdx] ?? '') : '';
  const activeFmtSample = activePreviewColIdx >= 0 ? (formattedSamples?.[activePreviewColIdx] ?? '') : '';

  return (
    <aside
      className={
        fullWidth
          ? 'flex flex-col w-full h-full bg-white min-h-0'
          : 'flex flex-col w-full lg:w-[440px] xl:w-[470px] shrink-0 border-b lg:border-b-0 lg:border-r border-[#e2e8f0] bg-white min-h-0 max-h-[45vh] lg:max-h-none'
      }
    >
      {(title || onClose) && (
        <div className="px-3 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] flex items-center justify-between gap-2 shrink-0">
          <span className="text-xs font-semibold text-[#0f172a]">
            {title || 'Column Formatting'}
          </span>
          {onClose && (
            <button
              type="button"
              onClick={onClose}
              aria-label="Hide column formatting panel"
              className="rounded p-1 text-[#64748b] hover:bg-[#e2e8f0] hover:text-[#0f172a] transition-colors cursor-pointer"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          )}
        </div>
      )}

      {/* Compact Search & Bulk Actions */}
      <div className="px-3 py-2 border-b border-[#e2e8f0] flex items-center gap-2 shrink-0">
        <div className="relative flex-1 min-w-0">
          <Search className="pointer-events-none h-3.5 w-3.5 text-[#64748b] absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            ref={searchInputRef}
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Search column…"
            aria-label="Search column"
            className="w-full rounded-md border border-[#cbd5e1] bg-[#f8fafc] pl-8 pr-7 py-1 text-xs text-[#0f172a] placeholder:text-[#94a3b8] focus:bg-white focus:border-[#15803d] focus:outline-none"
          />
          {searchQuery && (
            <button
              type="button"
              onClick={() => setSearchQuery('')}
              aria-label="Clear search"
              className="absolute right-2 top-1/2 -translate-y-1/2 text-[#64748b] hover:text-[#0f172a] cursor-pointer"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          )}
        </div>

        <button
          type="button"
          onClick={onAutoDetectAll}
          className="inline-flex items-center justify-center gap-1 px-2.5 py-1 text-xs font-medium rounded-md border border-[#e2e8f0] bg-[#f8fafc] hover:bg-[#f1f5f9] text-[#334155] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <RotateCcw className="h-3 w-3 text-[#15803d]" />
          Auto
        </button>
        <button
          type="button"
          onClick={onSetAllToText}
          className="inline-flex items-center justify-center gap-1 px-2.5 py-1 text-xs font-medium rounded-md border border-[#e2e8f0] bg-[#f8fafc] hover:bg-[#f1f5f9] text-[#334155] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <Type className="h-3 w-3 text-[#64748b]" />
          Text
        </button>
      </div>

      {globalErrorHandling && onChangeGlobalErrorHandling && (
        <div className="px-3 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc] flex items-center justify-between gap-2 text-[11px] shrink-0">
          <span className="font-medium text-[#475569]">Default error handling</span>
          <select
            aria-label="Default error handling"
            value={globalErrorHandling}
            onChange={(e) => onChangeGlobalErrorHandling(e.target.value as ErrorHandlingStrategy)}
            className="rounded border border-[#cbd5e1] bg-white px-2 py-0.5 text-[11px] font-medium text-[#0f172a] focus:border-[#15803d] focus:outline-none cursor-pointer"
          >
            <option value="keep">Keep original (highlight)</option>
            <option value="null">Convert errors to null</option>
            <option value="zero">Convert errors to 0</option>
          </select>
        </div>
      )}

      {formattedSamples && activePreviewCol && (
        <div className="px-3 py-2 border-b border-[#bbf7d0] bg-[#f0fdf4] shrink-0 space-y-1">
          <div className="flex items-center justify-between gap-2 text-[11px]">
            <span className="font-semibold text-[#14532d] truncate">
              {activePreviewCol.name}
            </span>
            <span className="font-mono text-[10px] text-[#15803d] uppercase shrink-0">
              {COLUMN_TYPE_LABELS[activePreviewCol.type]}
            </span>
          </div>
          <div className="grid grid-cols-2 gap-2 text-[11px]">
            <div className="rounded border border-[#dcfce7] bg-white px-2 py-1 min-w-0">
              <div className="text-[10px] text-[#64748b]">Original</div>
              <div className="font-mono text-[#475569] truncate" title={activeRawSample || '—'}>
                {activeRawSample || '—'}
              </div>
            </div>
            <div className="rounded border border-[#86efac] bg-white px-2 py-1 min-w-0">
              <div className="text-[10px] font-semibold text-[#15803d]">After Formatting</div>
              <div className="font-mono font-semibold text-[#0f172a] truncate" title={activeFmtSample || '—'}>
                {activeFmtSample || '—'}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Header Row */}
      <div className="flex items-center gap-1.5 px-3 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc] text-[11px] font-semibold text-[#475569] shrink-0">
        <span className="w-[126px] shrink-0">
          Column{' '}
          <span className="font-mono font-normal text-[#64748b] tabular-nums">
            ({mappedCount}/{columns.length})
          </span>
          {unmatchedCount > 0 && (
            <span className="ml-1 font-mono font-semibold text-[#dc2626] tabular-nums">
              {unmatchedCount}!
            </span>
          )}
        </span>
        {sourceHeaders.length > 0 && <span className="flex-1 min-w-0">Select Option</span>}
        <span className={sourceHeaders.length > 0 ? 'shrink-0' : 'flex-1 text-right'}>Format</span>
      </div>

      {/* Single-Row Column | Source Selector | Format Controls */}
      <div className="flex-1 overflow-y-auto divide-y divide-[#f1f5f9]">
        {filteredColumns.length === 0 ? (
          <div className="px-4 py-8 text-center text-xs text-[#64748b]">
            No column matches &ldquo;{searchQuery}&rdquo;
          </div>
        ) : (
          filteredColumns.map((col, visibleIdx) => {
            const colIdx = columns.indexOf(col);
            const effectiveIdx = colIdx >= 0 ? colIdx : visibleIdx;
            const rawVal = rawSamples?.[effectiveIdx] ?? '';
            const fmtVal = formattedSamples?.[effectiveIdx] ?? '';
            const hasLivePreview = Boolean(formattedSamples && (rawVal !== '' || fmtVal !== ''));
            const isSelected = selectedColumnId === col.id;
            const needsPrecision = col.type === 'decimal' || col.type === 'currency';
            const needsDateFormat = col.type === 'date';
            const needsDurationFormat = col.type === 'duration';
            const normName = normalizeHeaderKey(col.name);
            const isAutoComputedCol =
              normName === 'timeperiod' || normName === 'talktimemapping';
            const isWrapupCol =
              col.index >= 0 &&
              (normName === 'wrapupdescription' ||
                normName === 'wrapupdesc' ||
                normName === 'wrapup');
            const isMapped = col.index >= 0 || col.isComputed;
            const isUnmatched = col.index < 0 && !col.isComputed && !isAutoComputedCol;

            return (
              <div
                key={col.id}
                ref={(el) => {
                  rowRefs.current[col.id] = el;
                }}
                onClick={() => onSelectColumn(col.id)}
                className={`px-3 py-1.5 flex flex-col gap-1 transition-colors ${
                  isUnmatched
                    ? isSelected
                      ? 'bg-[#fee2e2] border-l-2 border-l-[#dc2626]'
                      : 'bg-[#fef2f2] hover:bg-[#fee2e2] border-l-2 border-l-[#dc2626]'
                    : isSelected
                      ? 'bg-[#ecfdf5]'
                      : 'hover:bg-[#f8fafc]'
                }`}
              >
                <div className="flex items-center gap-1.5 min-w-0">
                <span
                  title={isUnmatched ? `${col.name} (unmatched — select source column)` : col.name}
                  className={`${
                    sourceHeaders.length > 0 ? 'w-[126px] shrink-0' : 'min-w-0 flex-1'
                  } text-[12px] truncate cursor-pointer ${
                    isUnmatched
                      ? 'font-semibold text-[#dc2626]'
                      : isSelected
                        ? 'font-semibold text-[#0f172a]'
                        : isMapped
                          ? 'font-medium text-[#334155]'
                          : 'font-medium text-[#94a3b8]'
                  }`}
                >
                  {col.name}
                </span>

                {sourceHeaders.length > 0 && (
                  <select
                    aria-label={`Source column for ${col.name}`}
                    value={col.index}
                    onClick={(e) => e.stopPropagation()}
                    onChange={(e) => {
                      const nextIdx = Number(e.target.value);
                      if (onMapColumnSource) {
                        onMapColumnSource(col.id, nextIdx);
                      } else {
                        onUpdateColumn(col.id, { index: nextIdx });
                      }
                    }}
                    className={`min-w-0 flex-1 rounded border px-1.5 py-1 text-[11px] focus:outline-none cursor-pointer ${
                      col.index >= 0
                        ? 'border-[#cbd5e1] bg-white font-medium text-[#0f172a] focus:border-[#15803d]'
                        : col.isComputed || isAutoComputedCol
                          ? 'border-[#bbf7d0] bg-[#f0fdf4] font-medium text-[#15803d] focus:border-[#15803d]'
                          : 'border-[#ef4444] bg-white font-semibold text-[#dc2626] focus:border-[#dc2626]'
                    }`}
                  >
                    <option value={-1}>
                      {isAutoComputedCol ? 'Auto' : '— Select —'}
                    </option>
                    {sourceHeaders.map((srcHeader, srcIdx) => (
                      <option key={`${srcIdx}-${srcHeader}`} value={srcIdx}>
                        {srcHeader}
                      </option>
                    ))}
                  </select>
                )}

                <div className="flex items-center gap-1 shrink-0">
                  <select
                    aria-label={`Type for ${col.name}`}
                    value={col.type}
                    onClick={(e) => e.stopPropagation()}
                    onChange={(e) =>
                      onUpdateColumn(col.id, { type: e.target.value as ColumnType })
                    }
                    className="w-[82px] rounded border border-[#cbd5e1] bg-white px-1.5 py-1 text-[11px] text-[#0f172a] focus:border-[#15803d] focus:outline-none cursor-pointer"
                  >
                    {COLUMN_TYPE_OPTIONS.map((t) => (
                      <option key={t} value={t}>
                        {COLUMN_TYPE_LABELS[t]}
                      </option>
                    ))}
                  </select>

                  {needsPrecision && (
                    <input
                      type="number"
                      min={0}
                      max={8}
                      value={col.decimalPlaces}
                      title="Decimal places (0–8)"
                      aria-label={`${col.name} decimal places`}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) => {
                        const parsed = Number.parseInt(e.target.value, 10);
                        if (!Number.isNaN(parsed)) {
                          onUpdateColumn(col.id, {
                            decimalPlaces: Math.max(0, Math.min(8, parsed)),
                          });
                        }
                      }}
                      className="w-10 rounded border border-[#cbd5e1] bg-white px-1 py-1 text-center font-mono text-[11px] tabular-nums text-[#0f172a] focus:border-[#15803d] focus:outline-none"
                    />
                  )}

                  {needsDateFormat && (
                    <>
                      <select
                        aria-label={`Date format for ${col.name}`}
                        value={col.dateFormat}
                        onClick={(e) => e.stopPropagation()}
                        onChange={(e) =>
                          onUpdateColumn(col.id, {
                            dateFormat: e.target.value as DateOutputFormat,
                          })
                        }
                        className="w-[92px] rounded border border-[#cbd5e1] bg-white px-1 py-1 text-[11px] font-mono text-[#334155] focus:border-[#15803d] focus:outline-none cursor-pointer"
                      >
                        {DATE_FORMAT_OPTIONS.map((opt) => (
                          <option key={opt.value} value={opt.value}>
                            {opt.label}
                          </option>
                        ))}
                      </select>
                      {col.dateFormat === 'custom' && (
                        <input
                          type="text"
                          value={col.customDateFormat}
                          onClick={(e) => e.stopPropagation()}
                          onChange={(e) =>
                            onUpdateColumn(col.id, { customDateFormat: e.target.value })
                          }
                          placeholder="DD/MM/YYYY"
                          aria-label={`Custom date format for ${col.name}`}
                          className="w-20 rounded border border-[#cbd5e1] bg-white px-1.5 py-1 text-[11px] font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
                        />
                      )}
                    </>
                  )}

                  {needsDurationFormat && (
                    <select
                      aria-label={`Duration format for ${col.name}`}
                      value={col.durationFormat}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) =>
                        onUpdateColumn(col.id, {
                          durationFormat: e.target.value as DurationOutputFormat,
                        })
                      }
                      className="w-[74px] rounded border border-[#cbd5e1] bg-white px-1 py-1 text-[11px] font-mono text-[#334155] focus:border-[#15803d] focus:outline-none cursor-pointer"
                    >
                      {DURATION_FORMAT_OPTIONS.map((opt) => (
                        <option key={opt.value} value={opt.value}>
                          {opt.label}
                        </option>
                      ))}
                    </select>
                  )}

                  {isWrapupCol && onOpenWrapupMapping && (
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        onOpenWrapupMapping();
                      }}
                      title="Map Wrap-up values"
                      className="inline-flex items-center gap-1 rounded border border-[#bbf7d0] bg-[#ecfdf5] hover:bg-[#dcfce7] px-1.5 py-1 text-[10px] font-semibold text-[#15803d] transition-colors cursor-pointer shrink-0"
                    >
                      <Tag className="h-3 w-3" />
                      <span>Map</span>
                      {wrapupMappedCount > 0 && (
                        <span className="font-mono text-[10px] text-[#14532d]">
                          ({wrapupMappedCount})
                        </span>
                      )}
                    </button>
                  )}

                  {showColumnErrorHandling && (
                    <select
                      aria-label={`Error handling for ${col.name}`}
                      value={col.errorHandling}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) =>
                        onUpdateColumn(col.id, {
                          errorHandling: e.target.value as 'global' | ErrorHandlingStrategy,
                        })
                      }
                      title="Per-column error handling rule"
                      className="w-[66px] rounded border border-[#cbd5e1] bg-white px-1 py-1 text-[10.5px] text-[#475569] focus:border-[#15803d] focus:outline-none cursor-pointer"
                    >
                      <option value="global">Global</option>
                      <option value="keep">Keep</option>
                      <option value="null">Null</option>
                      <option value="zero">Zero</option>
                    </select>
                  )}
                </div>
                </div>
                {hasLivePreview && (
                  <div className="grid grid-cols-[1fr_auto_1fr] items-center gap-1.5 font-mono text-[10.5px] leading-tight text-[#475569] pl-0.5 min-w-0">
                    <span className="truncate text-[#64748b]" title={rawVal || '—'}>
                      {rawVal || '—'}
                    </span>
                    <span className="text-[#94a3b8] shrink-0" aria-hidden="true">→</span>
                    <span className="truncate font-semibold text-[#15803d]" title={fmtVal || '—'}>
                      {fmtVal || '—'}
                    </span>
                  </div>
                )}
              </div>
            );
          })
        )}
      </div>
    </aside>
  );
};
