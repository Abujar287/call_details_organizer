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
} from '../types/schema';
import { normalizeHeaderKey } from '../utils/typeEngine';

interface SchemaPanelProps {
  columns: ColumnConfig[];
  selectedColumnId: string | null;
  wrapupMappedCount?: number;
  onOpenWrapupMapping?: () => void;
  onSelectColumn: (colId: string) => void;
  onUpdateColumn: (colId: string, patch: Partial<ColumnConfig>) => void;
  onAutoDetectAll: () => void;
  onSetAllToText: () => void;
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
];

export const SchemaPanel: React.FC<SchemaPanelProps> = ({
  columns,
  selectedColumnId,
  wrapupMappedCount = 0,
  onOpenWrapupMapping,
  onSelectColumn,
  onUpdateColumn,
  onAutoDetectAll,
  onSetAllToText,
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
    return columns.filter((col) => col.name.toLowerCase().includes(q));
  }, [columns, searchQuery]);

  return (
    <aside className="flex flex-col w-full lg:w-[340px] xl:w-[360px] shrink-0 border-b lg:border-b-0 lg:border-r border-[#e2e8f0] bg-white min-h-0 max-h-[42vh] lg:max-h-none">
      {/* Compact Search & Bulk Actions */}
      <div className="px-3.5 py-2.5 border-b border-[#e2e8f0] space-y-2 shrink-0">
        <div className="relative">
          <Search className="pointer-events-none h-3.5 w-3.5 text-[#64748b] absolute left-2.5 top-1/2 -translate-y-1/2" />
          <input
            ref={searchInputRef}
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Search column…"
            aria-label="Search column"
            className="w-full rounded-md border border-[#cbd5e1] bg-[#f8fafc] pl-8 pr-7 py-1.5 text-xs text-[#0f172a] placeholder:text-[#94a3b8] focus:bg-white focus:border-[#15803d] focus:outline-none"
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

        <div className="flex items-center gap-2">
          <button
            type="button"
            onClick={onAutoDetectAll}
            className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded-md border border-[#e2e8f0] bg-[#f8fafc] hover:bg-[#f1f5f9] text-[#334155] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <RotateCcw className="h-3 w-3 text-[#15803d]" />
            Auto-detect
          </button>
          <button
            type="button"
            onClick={onSetAllToText}
            className="flex-1 inline-flex items-center justify-center gap-1.5 px-2.5 py-1.5 text-xs font-medium rounded-md border border-[#e2e8f0] bg-[#f8fafc] hover:bg-[#f1f5f9] text-[#334155] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Type className="h-3 w-3 text-[#64748b]" />
            All Text
          </button>
        </div>
      </div>

      {/* Minimal Header Row */}
      <div className="flex items-center justify-between px-3.5 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] text-[11px] font-semibold text-[#475569] shrink-0">
        <span>Column Name</span>
        <span>Type</span>
      </div>

      {/* Ultra-Clean Column Name | Type List */}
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
            const isWrapupCol =
              normName === 'wrapupdescription' ||
              normName === 'wrapupdesc' ||
              normName === 'wrapup';

            return (
              <div
                key={col.id}
                ref={(el) => {
                  rowRefs.current[col.id] = el;
                }}
                onClick={() => onSelectColumn(col.id)}
                className={`px-3.5 py-2 transition-colors ${
                  isSelected ? 'bg-[#ecfdf5]' : 'hover:bg-[#f8fafc]'
                }`}
              >
                <div className="flex items-center justify-between gap-2.5">
                  <span
                    title={col.name}
                    className={`min-w-0 flex-1 text-[13px] truncate cursor-pointer ${
                      isSelected ? 'font-semibold text-[#0f172a]' : 'font-medium text-[#334155]'
                    }`}
                  >
                    {col.name}
                  </span>

                  <div className="flex items-center gap-1.5 shrink-0">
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
                        className="w-11 rounded border border-[#cbd5e1] bg-white px-1.5 py-1 text-center font-mono text-[11px] tabular-nums text-[#0f172a] focus:border-[#15803d] focus:outline-none"
                      />
                    )}

                    <select
                      aria-label={`Type for ${col.name}`}
                      value={col.type}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) =>
                        onUpdateColumn(col.id, { type: e.target.value as ColumnType })
                      }
                      className="w-[108px] rounded-md border border-[#cbd5e1] bg-white px-2 py-1 text-xs text-[#0f172a] focus:border-[#15803d] focus:outline-none cursor-pointer"
                    >
                      {COLUMN_TYPE_OPTIONS.map((t) => (
                        <option key={t} value={t}>
                          {COLUMN_TYPE_LABELS[t]}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                {needsDateFormat && (
                  <div className="mt-1.5 flex items-center justify-end gap-1.5">
                    <select
                      aria-label={`Date format for ${col.name}`}
                      value={col.dateFormat}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) =>
                        onUpdateColumn(col.id, {
                          dateFormat: e.target.value as DateOutputFormat,
                        })
                      }
                      className="rounded border border-[#cbd5e1] bg-white px-2 py-1 text-[11px] font-mono text-[#334155] focus:border-[#15803d] focus:outline-none cursor-pointer"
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
                        className="w-28 rounded border border-[#cbd5e1] bg-white px-2 py-1 text-[11px] font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none"
                      />
                    )}
                  </div>
                )}

                {needsDurationFormat && (
                  <div className="mt-1.5 flex items-center justify-end gap-1.5">
                    <select
                      aria-label={`Duration format for ${col.name}`}
                      value={col.durationFormat}
                      onClick={(e) => e.stopPropagation()}
                      onChange={(e) =>
                        onUpdateColumn(col.id, {
                          durationFormat: e.target.value as DurationOutputFormat,
                        })
                      }
                      className="rounded border border-[#cbd5e1] bg-white px-2 py-1 text-[11px] font-mono text-[#334155] focus:border-[#15803d] focus:outline-none cursor-pointer"
                    >
                      {DURATION_FORMAT_OPTIONS.map((opt) => (
                        <option key={opt.value} value={opt.value}>
                          {opt.label}
                        </option>
                      ))}
                    </select>
                  </div>
                )}

                {isWrapupCol && onOpenWrapupMapping && (
                  <div className="mt-1.5 flex items-center justify-end">
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        onOpenWrapupMapping();
                      }}
                      className="inline-flex items-center gap-1.5 rounded border border-[#bbf7d0] bg-[#ecfdf5] hover:bg-[#dcfce7] px-2.5 py-1 text-[11px] font-semibold text-[#15803d] transition-colors cursor-pointer"
                    >
                      <Tag className="h-3 w-3" />
                      <span>Unique &amp; Map</span>
                      {wrapupMappedCount > 0 && (
                        <span className="font-mono text-[10px] text-[#14532d]">
                          ({wrapupMappedCount})
                        </span>
                      )}
                    </button>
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
