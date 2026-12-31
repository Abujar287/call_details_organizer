import React, { useEffect, useMemo, useRef, useState } from 'react';
import { CheckCircle2, RotateCcw, Search, Tag, Type, X } from 'lucide-react';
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
import {
  STANDARD_ORGANIZED_SCHEMA,
  parseDatePartsSmart,
  parseDurationSeconds,
  isNullLikeValue,
} from '../utils/typeEngine';

const EXPECTED_SCHEMA_MAP = new Map(STANDARD_ORGANIZED_SCHEMA.map((f) => [f.key, f]));

export function getExpectedFormatMismatch(
  col: ColumnConfig,
  sampleValue?: string
): string | null {
  const key = normalizeHeaderKey(col.name);
  const spec = EXPECTED_SCHEMA_MAP.get(key);
  if (!spec) return null;

  const val = (sampleValue ?? '').trim();

  if (spec.kind === 'datetime64') {
    if (col.type !== 'date') {
      return `Expected datetime64 (Date), got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (
      col.dateFormat !== 'YYYY-MM-DD HH:mm:ss' &&
      col.dateFormat !== 'ISO' &&
      col.dateFormat !== 'custom'
    ) {
      return `Expected date+time format, got ${col.dateFormat}`;
    }
    if (val !== '' && !isNullLikeValue(val) && !parseDatePartsSmart(val, 'DMY', null)) {
      return `Sample "${val}" is not a valid datetime`;
    }
    return null;
  }

  if (spec.kind === 'date') {
    if (col.type !== 'date') {
      return `Expected date, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (val !== '' && !isNullLikeValue(val) && !parseDatePartsSmart(val, 'DMY', null)) {
      return `Sample "${val}" is not a valid date`;
    }
    return null;
  }

  if (spec.kind === 'duration') {
    if (col.type !== 'duration') {
      return `Expected duration, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (val !== '' && !isNullLikeValue(val) && parseDurationSeconds(val, false) === null) {
      return `Sample "${val}" is not a valid duration`;
    }
    return null;
  }

  if (spec.kind === 'int') {
    if (col.type !== 'integer') {
      return `Expected integer, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (val !== '' && !isNullLikeValue(val)) {
      const num = Number(val);
      if (!/^[+-]?\d+$/.test(val) || !Number.isInteger(num)) {
        return `Sample "${val}" is not an integer`;
      }
      if (spec.maxInt !== undefined && (num < 0 || num > spec.maxInt)) {
        return `Sample "${val}" outside 0–${spec.maxInt}`;
      }
    }
    return null;
  }

  if (spec.kind === 'int_or_str') {
    if (col.type !== 'integer' && col.type !== 'string') {
      return `Expected int/str, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    return null;
  }

  // kind === 'str'
  if (col.type !== 'string' && col.type !== 'time_period' && col.type !== 'talktime_mapping') {
    return `Expected text, got ${COLUMN_TYPE_LABELS[col.type]}`;
  }
  return null;
}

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
  const rowRefs = useRef<Record<string, HTMLElement | null>>({});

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
  const isCompactCombinedMode = sourceHeaders.length === 0 && showColumnErrorHandling;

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
          <div className="flex items-center gap-2 min-w-0">
            <span className="text-xs font-semibold text-[#0f172a] truncate">
              {title || 'Column Formatting'}
            </span>
            {isCompactCombinedMode && (
              <span className="inline-flex items-center gap-1 text-[11px] font-medium text-[#15803d] whitespace-nowrap shrink-0">
                <CheckCircle2 className="h-3 w-3 shrink-0" />
                <span>{columns.length} cols</span>
              </span>
            )}
          </div>
          {onClose && (
            <button
              type="button"
              onClick={onClose}
              aria-label="Hide column formatting panel"
              className="rounded p-1 text-[#64748b] hover:bg-[#e2e8f0] hover:text-[#0f172a] transition-colors cursor-pointer shrink-0"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          )}
        </div>
      )}

      {/* Compact Single-Row Toolbar: Search + Auto + Text + Global Mode */}
      <div className="px-3 py-2 border-b border-[#e2e8f0] flex items-center gap-1.5 shrink-0">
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
          className="inline-flex items-center justify-center gap-1 px-2 py-1 text-xs font-medium rounded-md border border-[#e2e8f0] bg-[#f8fafc] hover:bg-[#f1f5f9] text-[#334155] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <RotateCcw className="h-3 w-3 text-[#15803d]" />
          Auto
        </button>
        <button
          type="button"
          onClick={onSetAllToText}
          className="inline-flex items-center justify-center gap-1 px-2 py-1 text-xs font-medium rounded-md border border-[#e2e8f0] bg-[#f8fafc] hover:bg-[#f1f5f9] text-[#334155] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
        >
          <Type className="h-3 w-3 text-[#64748b]" />
          Text
        </button>
        {globalErrorHandling && onChangeGlobalErrorHandling && (
          <select
            aria-label="Default mode"
            title="Default mode for columns set to Global"
            value={globalErrorHandling}
            onChange={(e) => onChangeGlobalErrorHandling(e.target.value as ErrorHandlingStrategy)}
            className="rounded-md border border-[#cbd5e1] bg-[#f8fafc] px-2 py-1 text-[11px] font-medium text-[#0f172a] focus:border-[#15803d] focus:bg-white focus:outline-none cursor-pointer shrink-0"
          >
            <option value="keep">Global: Keep</option>
            <option value="null">Global: None</option>
            <option value="zero">Global: Zero</option>
          </select>
        )}
      </div>

      {isCompactCombinedMode ? (
        /* Compact Single-Row Table (Column Name | Target Format | Sample/Preview | Mode) — no frozen column rows */
        <div className="flex-1 min-h-0 overflow-auto bg-white">
          {filteredColumns.length === 0 ? (
            <div className="px-4 py-8 text-center text-xs text-[#64748b]">
              No column matches &ldquo;{searchQuery}&rdquo;
            </div>
          ) : (
            <table className="w-full border-collapse text-left text-xs">
              <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[11px] font-semibold text-[#475569]">
                <tr>
                  <th className="px-3 py-2 whitespace-nowrap">Column Name</th>
                  <th className="px-2 py-2 whitespace-nowrap">Target Format</th>
                  <th className="px-2 py-2 whitespace-nowrap">Sample/Preview</th>
                  <th className="px-3 py-2 whitespace-nowrap text-right">Mode</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#f1f5f9]">
                {filteredColumns.map((col, visibleIdx) => {
                  const colIdx = columns.indexOf(col);
                  const effectiveIdx = colIdx >= 0 ? colIdx : visibleIdx;
                  const rawVal = rawSamples?.[effectiveIdx] ?? '';
                  const fmtVal = formattedSamples?.[effectiveIdx] ?? rawVal;
                  const isSelected = selectedColumnId === col.id;
                  const needsPrecision = col.type === 'decimal' || col.type === 'currency';
                  const needsDateFormat = col.type === 'date';
                  const needsDurationFormat = col.type === 'duration';
                  const normName = normalizeHeaderKey(col.name);
                  const isWrapupCol =
                    col.index >= 0 &&
                    (normName === 'wrapupdescription' ||
                      normName === 'wrapupdesc' ||
                      normName === 'wrapup');
                  const mismatchReason = getExpectedFormatMismatch(col, fmtVal);
                  const isMismatch = Boolean(mismatchReason);

                  return (
                    <tr
                      key={col.id}
                      ref={(el) => {
                        rowRefs.current[col.id] = el;
                      }}
                      title={mismatchReason ?? undefined}
                      onClick={() => onSelectColumn(col.id)}
                      className={`h-9 transition-colors cursor-pointer ${
                        isMismatch
                          ? 'bg-[#b91c1c] text-white'
                          : isSelected
                            ? 'bg-[#ecfdf5]'
                            : 'hover:bg-[#f8fafc]'
                      }`}
                    >
                      <td className="px-3 py-1.5 max-w-[140px]">
                        <div
                          title={mismatchReason ? `${col.name} — ${mismatchReason}` : col.name}
                          className={`truncate text-[12px] ${
                            isMismatch
                              ? 'font-semibold text-white'
                              : isSelected
                                ? 'font-semibold text-[#0f172a]'
                                : 'font-medium text-[#334155]'
                          }`}
                        >
                          {col.name}
                        </div>
                      </td>

                      <td className="px-2 py-1.5 whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          <select
                            aria-label={`Type for ${col.name}`}
                            value={col.type}
                            onClick={(e) => e.stopPropagation()}
                            onChange={(e) =>
                              onUpdateColumn(col.id, { type: e.target.value as ColumnType })
                            }
                            className="w-[84px] rounded border border-[#cbd5e1] bg-white px-1.5 py-1 text-[11px] text-[#0f172a] focus:border-[#15803d] focus:outline-none cursor-pointer"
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
                        </div>
                      </td>

                      <td className="px-2 py-1.5 max-w-[140px]">
                        <div
                          title={
                            mismatchReason
                              ? `${mismatchReason}${fmtVal ? ` (Sample: ${fmtVal})` : ''}`
                              : rawVal && fmtVal && rawVal !== fmtVal
                                ? `Original: ${rawVal} → Formatted: ${fmtVal}`
                                : fmtVal || '—'
                          }
                          className={`truncate font-mono text-[11px] tabular-nums ${
                            isMismatch
                              ? 'text-white font-semibold'
                              : fmtVal
                                ? 'text-[#15803d] font-medium'
                                : 'text-[#94a3b8]'
                          }`}
                        >
                          {fmtVal || '—'}
                        </div>
                      </td>

                      <td className="px-3 py-1.5 whitespace-nowrap text-right">
                        <select
                          aria-label={`Mode for ${col.name}`}
                          value={col.errorHandling}
                          onClick={(e) => e.stopPropagation()}
                          onChange={(e) =>
                            onUpdateColumn(col.id, {
                              errorHandling: e.target.value as 'global' | ErrorHandlingStrategy,
                            })
                          }
                          title="Column error handling mode"
                          className="w-[70px] rounded border border-[#cbd5e1] bg-white px-1.5 py-1 text-[11px] text-[#334155] focus:border-[#15803d] focus:outline-none cursor-pointer"
                        >
                          <option value="global">Global</option>
                          <option value="keep">Keep</option>
                          <option value="null">None</option>
                          <option value="zero">Zero</option>
                        </select>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>
      ) : (
        /* File Data Organizer Schema Mapping List */
        <>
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

          <div className="flex-1 overflow-y-auto divide-y divide-[#f1f5f9]">
            {filteredColumns.length === 0 ? (
              <div className="px-4 py-8 text-center text-xs text-[#64748b]">
                No column matches &ldquo;{searchQuery}&rdquo;
              </div>
            ) : (
              filteredColumns.map((col) => {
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
                    className={`px-3 py-1.5 flex items-center gap-1.5 min-w-0 transition-colors ${
                      isUnmatched
                        ? isSelected
                          ? 'bg-[#fee2e2]'
                          : 'bg-[#fef2f2] hover:bg-[#fee2e2]'
                        : isSelected
                          ? 'bg-[#ecfdf5]'
                          : 'hover:bg-[#f8fafc]'
                    }`}
                  >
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
                    </div>
                  </div>
                );
              })
            )}
          </div>
        </>
      )}
    </aside>
  );
};
