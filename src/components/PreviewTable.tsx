import React, { useEffect, useMemo, useRef, useState } from 'react';
import { AlertTriangle, ChevronLeft, ChevronRight, Filter, Loader2, Search, Tag, X } from 'lucide-react';
import {
  CellConversionResult,
  ColumnConfig,
  ERROR_HANDLING_LABELS,
  ErrorHandlingStrategy,
  RowOverrideMap,
  WrapupMapping,
} from '../types/schema';
import {
  buildTimeRuleContext,
  evaluateRow,
  extractDateOnly,
  extractHourFromDateTime,
  normalizeHeaderKey,
} from '../utils/typeEngine';

export interface PreviewRowItem {
  rowIndex: number;
  data: string[];
}

const MONO_NAME_RE = /\b(msisdn|phone|mobile|contact|id|code|ref|sku|cli|number)\b/i;
const COUNT_NAME_RE = /\b(count|total|qty|amount|order|ratio)\b/i;

function isRightAlignedColumn(col: ColumnConfig): boolean {
  return (
    col.type === 'integer' ||
    col.type === 'decimal' ||
    col.type === 'currency' ||
    (col.type === 'duration' &&
      (col.durationFormat === 'seconds' ||
        col.durationFormat === 'minutes' ||
        col.durationFormat === 'hours'))
  );
}

interface PreviewTableProps {
  totalRows: number;
  totalFiltered: number;
  pageRows: PreviewRowItem[];
  page: number;
  pageSize: number;
  searchQuery: string;
  errorsOnly: boolean;
  isLoadingPage: boolean;
  columns: ColumnConfig[];
  globalErrorHandling: ErrorHandlingStrategy;
  selectedColumnId: string | null;
  overrides: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  hasWrapupColumn?: boolean;
  wrapupMappedCount?: number;
  onOpenWrapupMapping?: () => void;
  onUpdateOverride: (rowIndex: number, colIndex: number, value: string) => void;
  onBulkUpdateOverrides: (
    updates: { rowIndex: number; colIndex: number; value: string }[]
  ) => void;
  onSelectColumn: (colId: string) => void;
  onChangePage: (nextPage: number) => void;
  onChangePageSize: (size: number) => void;
  onChangeSearch: (q: string) => void;
  onToggleErrorsOnly: () => void;
  onChangeGlobalErrorHandling: (strategy: ErrorHandlingStrategy) => void;
  columnFilters?: Record<string, string[]>;
  colUniqueValues?: Record<
    string,
    {
      loading: boolean;
      values: { value: string; count: number }[];
      totalUnique: number;
      truncated: boolean;
    }
  >;
  onRequestColUniqueValues?: (colId: string, colIdx: number) => void;
  onChangeColumnFilter?: (colId: string, values: string[]) => void;
  onClearColumnFilters?: () => void;
  hideToolbar?: boolean;
  hideErrorsOnlyToggle?: boolean;
  disableColumnFilters?: boolean;
}

interface HoveredErrorTooltip {
  x: number;
  y: number;
  colName: string;
  original: string;
  reason: string;
  appliedStrategy: ErrorHandlingStrategy;
}

export const PreviewTable: React.FC<PreviewTableProps> = ({
  totalRows,
  totalFiltered,
  pageRows,
  page,
  pageSize,
  searchQuery,
  errorsOnly,
  isLoadingPage,
  columns,
  globalErrorHandling,
  selectedColumnId,
  overrides,
  wrapupMap,
  hasWrapupColumn = false,
  wrapupMappedCount = 0,
  onOpenWrapupMapping,
  onUpdateOverride,
  onBulkUpdateOverrides,
  onSelectColumn,
  onChangePage,
  onChangePageSize,
  onChangeSearch,
  onToggleErrorsOnly,
  onChangeGlobalErrorHandling,
  columnFilters = {},
  colUniqueValues = {},
  onRequestColUniqueValues,
  onChangeColumnFilter,
  onClearColumnFilters,
  hideToolbar = false,
  hideErrorsOnlyToggle = false,
  disableColumnFilters = false,
}) => {
  const [tooltip, setTooltip] = useState<HoveredErrorTooltip | null>(null);
  const [selectedRows, setSelectedRows] = useState<Set<number>>(new Set());
  const headerRefs = useRef<Record<string, HTMLTableCellElement | null>>({});
  const [openFilter, setOpenFilter] = useState<{
    colId: string;
    colIdx: number;
    colName: string;
    left: number;
    top: number;
  } | null>(null);
  const [filterSearch, setFilterSearch] = useState('');
  const popoverRef = useRef<HTMLDivElement | null>(null);

  const activeColumnFilterCount = useMemo(
    () => Object.values(columnFilters).filter((arr) => arr && arr.length > 0).length,
    [columnFilters]
  );

  useEffect(() => {
    if (!openFilter) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenFilter(null);
    };
    const onDown = (e: MouseEvent) => {
      const target = e.target as Node | null;
      if (popoverRef.current && target && popoverRef.current.contains(target)) return;
      if (target instanceof Element && target.closest('[data-col-filter-trigger="true"]')) return;
      setOpenFilter(null);
    };
    document.addEventListener('keydown', onKey);
    document.addEventListener('mousedown', onDown);
    return () => {
      document.removeEventListener('keydown', onKey);
      document.removeEventListener('mousedown', onDown);
    };
  }, [openFilter]);

  const openColFilterPopover = (
    e: React.MouseEvent<HTMLButtonElement>,
    col: ColumnConfig,
    colIdx: number
  ) => {
    e.stopPropagation();
    if (openFilter && openFilter.colId === col.id) {
      setOpenFilter(null);
      return;
    }
    const rect = e.currentTarget.getBoundingClientRect();
    const popWidth = 256;
    const left = Math.min(
      Math.max(8, window.innerWidth - popWidth - 8),
      Math.max(8, rect.right - popWidth)
    );
    const maxTop = window.innerHeight - 360;
    const top = Math.min(Math.max(8, maxTop), rect.bottom + 4);
    setFilterSearch('');
    setOpenFilter({ colId: col.id, colIdx, colName: col.name, left, top });
    onRequestColUniqueValues?.(col.id, colIdx);
  };

  const activePopoverEntry = openFilter ? colUniqueValues[openFilter.colId] : undefined;
  const activePopoverSelectedSet = useMemo(() => {
    if (!openFilter) return new Set<string>();
    return new Set(columnFilters[openFilter.colId] ?? []);
  }, [openFilter, columnFilters]);

  const visibleFilterItems = useMemo(() => {
    if (!activePopoverEntry || !activePopoverEntry.values) return [];
    const fq = filterSearch.trim().toLowerCase();
    if (!fq) return activePopoverEntry.values;
    return activePopoverEntry.values.filter((it) => it.value.toLowerCase().includes(fq));
  }, [activePopoverEntry, filterSearch]);

  useEffect(() => {
    if (selectedColumnId && headerRefs.current[selectedColumnId]) {
      headerRefs.current[selectedColumnId]?.scrollIntoView({
        inline: 'nearest',
        block: 'nearest',
        behavior: 'smooth',
      });
    }
  }, [selectedColumnId]);

  const showSelection = errorsOnly && !hideToolbar;

  useEffect(() => {
    if (!showSelection) setSelectedRows(new Set());
  }, [showSelection]);

  useEffect(() => {
    if (disableColumnFilters && openFilter) setOpenFilter(null);
  }, [disableColumnFilters, openFilter]);

  const colMeta = useMemo(
    () =>
      columns.map((col) => ({
        alignRight: isRightAlignedColumn(col),
        isMono: MONO_NAME_RE.test(col.name) && !COUNT_NAME_RE.test(col.name),
      })),
    [columns]
  );

  const keyCols = useMemo(() => {
    let dtColIdx = -1;
    let dateColIdx = -1;
    let hourColIdx = -1;
    columns.forEach((col) => {
      if (col.index < 0) return;
      const k = normalizeHeaderKey(col.name);
      if (
        dtColIdx === -1 &&
        (k === 'universaldatetime' ||
          k === 'universaldate' ||
          (k.includes('universal') && (k.includes('date') || k.includes('time'))))
      ) {
        dtColIdx = col.index;
      } else if (dateColIdx === -1 && (k === 'date' || k === 'calldate' || k === 'recorddate')) {
        dateColIdx = col.index;
      } else if (hourColIdx === -1 && (k === 'hour' || k === 'hr' || k === 'callhour')) {
        hourColIdx = col.index;
      }
    });
    return { dtColIdx, dateColIdx, hourColIdx };
  }, [columns]);

  const convertedRows = useMemo(() => {
    const timeCtx = buildTimeRuleContext(columns);
    return pageRows.map((item) => {
      const rowOv = overrides[String(item.rowIndex)];
      let effectiveData = item.data;
      if (rowOv) {
        effectiveData = item.data.slice();
        for (const k in rowOv) {
          const ci = Number(k);
          if (Number.isInteger(ci) && ci >= 0 && ci < effectiveData.length) {
            effectiveData[ci] = rowOv[ci];
          }
        }
      }
      return {
        rowIndex: item.rowIndex,
        rawData: effectiveData,
        cells: evaluateRow(
          effectiveData,
          columns,
          globalErrorHandling,
          timeCtx,
          wrapupMap,
          undefined,
          rowOv
        ).cells,
      };
    });
  }, [pageRows, columns, globalErrorHandling, overrides, wrapupMap]);

  const totalPages = Math.max(1, Math.ceil(totalFiltered / pageSize));
  const safePage = Math.min(page, totalPages);
  const startNum = totalFiltered === 0 ? 0 : (safePage - 1) * pageSize + 1;
  const endNum = Math.min(safePage * pageSize, totalFiltered);

  const showTooltip = (
    el: HTMLElement,
    colName: string,
    cell: CellConversionResult
  ) => {
    if (cell.status !== 'error') return;
    const rect = el.getBoundingClientRect();
    setTooltip({
      x: Math.min(window.innerWidth - 300, Math.max(12, rect.left)),
      y: rect.bottom + 8 > window.innerHeight - 120 ? rect.top - 102 : rect.bottom + 6,
      colName,
      original: cell.original,
      reason: cell.errorReason || 'Conversion failed',
      appliedStrategy: cell.appliedStrategy || globalErrorHandling,
    });
  };

  const allSelected =
    convertedRows.length > 0 && convertedRows.every((r) => selectedRows.has(r.rowIndex));

  const handleBulkFixDate = () => {
    if (keyCols.dtColIdx < 0 || keyCols.dateColIdx < 0) return;
    const dtCol = columns.find((c) => c.index === keyCols.dtColIdx);
    const updates: { rowIndex: number; colIndex: number; value: string }[] = [];
    for (const r of convertedRows) {
      if (!selectedRows.has(r.rowIndex)) continue;
      const dtDate = extractDateOnly(r.rawData[keyCols.dtColIdx], dtCol?.dateOrderHint || 'DMY');
      if (dtDate) updates.push({ rowIndex: r.rowIndex, colIndex: keyCols.dateColIdx, value: dtDate });
    }
    if (updates.length > 0) onBulkUpdateOverrides(updates);
  };

  const handleBulkFixHour = () => {
    if (keyCols.dtColIdx < 0 || keyCols.hourColIdx < 0) return;
    const dtCol = columns.find((c) => c.index === keyCols.dtColIdx);
    const updates: { rowIndex: number; colIndex: number; value: string }[] = [];
    for (const r of convertedRows) {
      if (!selectedRows.has(r.rowIndex)) continue;
      const dtHour = extractHourFromDateTime(r.rawData[keyCols.dtColIdx], dtCol?.dateOrderHint || 'DMY');
      if (dtHour !== null) updates.push({ rowIndex: r.rowIndex, colIndex: keyCols.hourColIdx, value: String(dtHour) });
    }
    if (updates.length > 0) onBulkUpdateOverrides(updates);
  };

  return (
    <section className="flex-1 min-w-0 flex flex-col bg-[#f6f8fa] min-h-0">
      {/* Compact Toolbar */}
      {!hideToolbar && (
      <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2 border-b border-[#e2e8f0] bg-white shrink-0">
        <div className="flex flex-wrap items-center gap-2">
          {!hideErrorsOnlyToggle && (
            <button
              type="button"
              onClick={onToggleErrorsOnly}
              className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                errorsOnly
                  ? 'border-[#d97706] bg-[#d97706] text-white'
                  : 'border-[#cbd5e1] bg-[#f8fafc] text-[#475569] hover:bg-[#f1f5f9] hover:text-[#0f172a]'
              }`}
            >
              <AlertTriangle className="h-3.5 w-3.5" />
              Errors Only
            </button>
          )}

          <div className="relative">
            <Search className="pointer-events-none h-3.5 w-3.5 text-[#64748b] absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchQuery}
              onChange={(e) => onChangeSearch(e.target.value)}
              placeholder="Search…"
              aria-label="Search rows"
              className="w-36 sm:w-44 rounded-md border border-[#cbd5e1] bg-[#f8fafc] pl-8 pr-7 py-1.5 text-xs text-[#0f172a] placeholder:text-[#94a3b8] focus:bg-white focus:border-[#15803d] focus:outline-none"
            />
            {searchQuery && (
              <button
                type="button"
                onClick={() => onChangeSearch('')}
                aria-label="Clear search"
                className="absolute right-2 top-1/2 -translate-y-1/2 text-[#64748b] hover:text-[#0f172a] cursor-pointer"
              >
                <X className="h-3 w-3" />
              </button>
            )}
          </div>

          {activeColumnFilterCount > 0 && onClearColumnFilters && (
            <button
              type="button"
              onClick={() => {
                setOpenFilter(null);
                onClearColumnFilters();
              }}
              className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold rounded-md border border-[#15803d] bg-[#ecfdf5] text-[#15803d] hover:bg-[#dcfce7] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <X className="h-3 w-3" />
              <span>Clear Filters ({activeColumnFilterCount})</span>
            </button>
          )}

          {hasWrapupColumn && onOpenWrapupMapping && (
            <button
              type="button"
              onClick={onOpenWrapupMapping}
              className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-semibold rounded-md border transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                wrapupMappedCount > 0
                  ? 'border-[#15803d] bg-[#ecfdf5] text-[#15803d] hover:bg-[#dcfce7]'
                  : 'border-[#cbd5e1] bg-[#f8fafc] text-[#334155] hover:bg-[#f1f5f9]'
              }`}
            >
              <Tag className="h-3.5 w-3.5 text-[#15803d]" />
              <span>Disposition</span>
              {wrapupMappedCount > 0 && (
                <span className="font-mono text-[11px]">({wrapupMappedCount})</span>
              )}
            </button>
          )}

          {errorsOnly && selectedRows.size > 0 && (
            <>
              <span className="font-mono text-xs text-[#475569]">
                {selectedRows.size} selected
              </span>
              {keyCols.dtColIdx >= 0 && keyCols.dateColIdx >= 0 && (
                <button
                  type="button"
                  onClick={handleBulkFixDate}
                  className="px-2.5 py-1.5 text-xs font-semibold rounded-md bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap"
                >
                  Use Universal Date
                </button>
              )}
              {keyCols.dtColIdx >= 0 && keyCols.hourColIdx >= 0 && (
                <button
                  type="button"
                  onClick={handleBulkFixHour}
                  className="px-2.5 py-1.5 text-xs font-semibold rounded-md border border-[#15803d] bg-[#ecfdf5] hover:bg-[#dcfce7] text-[#15803d] cursor-pointer whitespace-nowrap"
                >
                  Use Universal Hour
                </button>
              )}
            </>
          )}
        </div>

        <div className="flex items-center gap-2">
          <label
            htmlFor="global-error-strategy"
            className="text-xs text-[#64748b] whitespace-nowrap"
          >
            On error:
          </label>
          <select
            id="global-error-strategy"
            value={globalErrorHandling}
            onChange={(e) =>
              onChangeGlobalErrorHandling(e.target.value as ErrorHandlingStrategy)
            }
            className="rounded-md border border-[#cbd5e1] bg-white px-2 py-1.5 text-xs text-[#0f172a] focus:border-[#15803d] focus:outline-none cursor-pointer"
          >
            <option value="keep">{ERROR_HANDLING_LABELS.keep}</option>
            <option value="null">{ERROR_HANDLING_LABELS.null}</option>
            <option value="zero">{ERROR_HANDLING_LABELS.zero}</option>
          </select>
        </div>
      </div>
      )}

      {/* Scrollable Table */}
      <div className="flex-1 overflow-auto relative min-h-0 bg-white">
        {isLoadingPage ? (
          <div className="h-full flex items-center justify-center text-xs text-[#64748b]">
            Filtering…
          </div>
        ) : convertedRows.length === 0 ? (
          <div className="h-full flex flex-col items-center justify-center px-6 py-16 text-center">
            <p className="text-sm font-medium text-[#334155]">
              {errorsOnly ? 'No errors found' : 'No matching rows'}
            </p>
            {!hideToolbar && (errorsOnly || searchQuery || activeColumnFilterCount > 0) && (
              <button
                type="button"
                onClick={() => {
                  if (errorsOnly) onToggleErrorsOnly();
                  if (searchQuery) onChangeSearch('');
                  if (activeColumnFilterCount > 0) onClearColumnFilters?.();
                }}
                className="mt-3 px-3.5 py-1.5 text-xs font-medium rounded-md border border-[#cbd5e1] bg-white text-[#0f172a] hover:bg-[#f1f5f9] cursor-pointer"
              >
                Show all rows
              </button>
            )}
          </div>
        ) : (
          <table className="w-max min-w-full border-collapse text-left">
            <thead className="sticky top-0 z-20 bg-[#f8fafc]">
              <tr>
                {showSelection && (
                  <th className="sticky left-0 z-30 w-10 min-w-10 border-b border-r border-[#e2e8f0] bg-[#f8fafc] px-2 py-2 text-center">
                    <input
                      type="checkbox"
                      checked={allSelected}
                      onChange={() =>
                        setSelectedRows(
                          allSelected
                            ? new Set()
                            : new Set(convertedRows.map((r) => r.rowIndex))
                        )
                      }
                      aria-label="Select all rows"
                      className="h-3.5 w-3.5 accent-[#15803d] cursor-pointer"
                    />
                  </th>
                )}
                <th
                  className={`sticky z-30 w-16 min-w-16 border-b border-r border-[#e2e8f0] bg-[#f8fafc] px-3 py-2 text-right font-mono text-[11px] font-medium text-[#64748b] ${
                    showSelection ? 'left-10' : 'left-0'
                  }`}
                >
                  #
                </th>
                {columns.map((col, colIdx) => {
                  const isSelected = selectedColumnId === col.id;
                  const alignRight = colMeta[colIdx]?.alignRight ?? false;
                  const activeCount = disableColumnFilters ? 0 : (columnFilters[col.id]?.length ?? 0);
                  const isFiltered = activeCount > 0;

                  return (
                    <th
                      key={col.id}
                      ref={(el) => {
                        headerRefs.current[col.id] = el;
                      }}
                      onClick={() => onSelectColumn(col.id)}
                      className={`max-w-[260px] border-b border-r border-[#e2e8f0] px-2.5 py-2 whitespace-nowrap transition-colors cursor-pointer select-none ${
                        alignRight ? 'text-right' : 'text-left'
                      } ${
                        isSelected
                          ? 'bg-[#ecfdf5] text-[#0f172a]'
                          : isFiltered
                            ? 'bg-[#f0fdf4] text-[#14532d]'
                            : 'hover:bg-[#f1f5f9] text-[#334155]'
                      }`}
                    >
                      <div
                        className={`flex items-center gap-1.5 ${
                          alignRight ? 'justify-end' : 'justify-between'
                        }`}
                      >
                        <span className="text-xs font-semibold truncate">{col.name}</span>
                        {!disableColumnFilters && onRequestColUniqueValues && onChangeColumnFilter && (
                          <button
                            type="button"
                            data-col-filter-trigger="true"
                            aria-label={`Filter ${col.name}`}
                            title={
                              isFiltered
                                ? `Filtered (${activeCount} selected)`
                                : `Filter ${col.name}`
                            }
                            onClick={(e) => openColFilterPopover(e, col, colIdx)}
                            className={`inline-flex items-center justify-center rounded p-0.5 shrink-0 transition-colors cursor-pointer ${
                              isFiltered
                                ? 'bg-[#15803d] text-white'
                                : 'text-[#94a3b8] hover:bg-[#e2e8f0] hover:text-[#334155]'
                            }`}
                          >
                            <Filter className="h-3 w-3" />
                          </button>
                        )}
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>
            <tbody className="divide-y divide-[#f1f5f9]">
              {convertedRows.map(({ rowIndex, rawData, cells }) => {
                const rowChecked = selectedRows.has(rowIndex);
                const rowOv = overrides[String(rowIndex)];

                return (
                  <tr
                    key={rowIndex}
                    className={rowChecked ? 'bg-[#f0fdf4]' : 'hover:bg-[#f8fafc]'}
                  >
                    {showSelection && (
                      <td className="sticky left-0 z-10 border-r border-[#e2e8f0] bg-inherit px-2 py-1.5 text-center">
                        <input
                          type="checkbox"
                          checked={rowChecked}
                          onChange={() =>
                            setSelectedRows((prev) => {
                              const next = new Set(prev);
                              if (next.has(rowIndex)) next.delete(rowIndex);
                              else next.add(rowIndex);
                              return next;
                            })
                          }
                          aria-label={`Select row ${rowIndex + 1}`}
                          className="h-3.5 w-3.5 accent-[#15803d] cursor-pointer"
                        />
                      </td>
                    )}
                    <td
                      className={`sticky z-10 border-r border-[#e2e8f0] bg-[#f8fafc] px-3 py-1.5 text-right font-mono text-[11px] tabular-nums text-[#64748b] ${
                        showSelection ? 'left-10' : 'left-0'
                      }`}
                    >
                      {(rowIndex + 1).toLocaleString()}
                    </td>
                    {cells.map((cell, colIdx) => {
                      const col = columns[colIdx];
                      const meta = colMeta[colIdx];
                      const isSelected = selectedColumnId === col.id;
                      const alignRight = meta?.alignRight ?? false;
                      const isMono = meta?.isMono ?? false;
                      const isError = cell.status === 'error';
                      const isEmpty = cell.status === 'empty';
                      const isNullFallback = isError && cell.appliedStrategy === 'null';
                      const isEdited = col.index >= 0 && rowOv && rowOv[col.index] !== undefined;
                      const isAutoFixed = Boolean(cell.autoFixedFrom);
                      const isEditable = errorsOnly && col.index >= 0 && (isError || isEdited);

                      if (isEditable) {
                        return (
                          <td
                            key={col.id}
                            onMouseEnter={(e) => {
                              if (isError) showTooltip(e.currentTarget, col.name, cell);
                            }}
                            onMouseLeave={() => {
                              if (isError) setTooltip(null);
                            }}
                            className={`border-r border-[#f1f5f9] p-0 ${
                              isEdited ? 'bg-[#dcfce7]' : 'bg-[#fef3c7]'
                            }`}
                          >
                            <input
                              type="text"
                              value={rawData[col.index] ?? ''}
                              onChange={(e) =>
                                onUpdateOverride(rowIndex, col.index, e.target.value)
                              }
                              className={`w-full bg-transparent px-2.5 py-1.5 font-mono text-[12px] font-semibold focus:bg-white focus:outline-none focus:ring-2 focus:ring-inset ${
                                isEdited
                                  ? 'text-[#14532d] focus:ring-[#15803d]'
                                  : 'text-[#92400e] focus:ring-[#d97706]'
                              }`}
                            />
                          </td>
                        );
                      }

                      return (
                        <td
                          key={col.id}
                          tabIndex={isError ? 0 : undefined}
                          title={
                            isAutoFixed
                              ? `Auto-fixed from Universal Date (was "${cell.autoFixedFrom}")`
                              : undefined
                          }
                          onMouseEnter={(e) => {
                            if (isError) showTooltip(e.currentTarget, col.name, cell);
                          }}
                          onMouseLeave={() => {
                            if (isError) setTooltip(null);
                          }}
                          onFocus={(e) => {
                            if (isError) showTooltip(e.currentTarget, col.name, cell);
                          }}
                          onBlur={() => {
                            if (isError) setTooltip(null);
                          }}
                          className={`max-w-[240px] border-r border-[#f1f5f9] px-2.5 py-1.5 text-[12px] leading-[1.45] whitespace-nowrap overflow-hidden text-ellipsis ${
                            isMono
                              ? 'font-mono'
                              : alignRight
                                ? 'font-numeric tabular-nums'
                                : 'font-sans tabular-nums'
                          } ${
                            alignRight ? 'text-right' : 'text-left'
                          } ${
                            isEdited || isAutoFixed
                              ? 'bg-[#dcfce7]/70 text-[#14532d]'
                              : isError
                                ? isNullFallback || cell.appliedStrategy === 'zero'
                                  ? 'bg-[#fef2f2] text-[#991b1b] focus:outline-none focus:ring-1 focus:ring-inset focus:ring-[#dc2626]'
                                  : 'bg-[#fef3c7] text-[#92400e] focus:outline-none focus:ring-1 focus:ring-inset focus:ring-[#d97706]'
                                : isSelected
                                  ? 'bg-[#f0fdf4]/70 text-[#0f172a]'
                                  : isEmpty
                                    ? 'text-[#94a3b8]'
                                    : col.type === 'boolean'
                                      ? cell.exportValue === true
                                        ? 'text-[#15803d] font-medium'
                                        : 'text-[#64748b]'
                                      : 'text-[#0f172a]'
                          }`}
                        >
                          {isError ? (
                            <span
                              className={`inline-flex items-center gap-1 max-w-full ${
                                alignRight ? 'flex-row-reverse' : ''
                              }`}
                            >
                              <AlertTriangle
                                className={`h-3 w-3 shrink-0 ${
                                  isNullFallback || cell.appliedStrategy === 'zero'
                                    ? 'text-[#dc2626]'
                                    : 'text-[#d97706]'
                                }`}
                              />
                              <span className="truncate">
                                {isNullFallback ? 'null' : cell.display}
                              </span>
                            </span>
                          ) : isEmpty ? (
                            '—'
                          ) : (
                            cell.display
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })}
            </tbody>
          </table>
        )}
      </div>

      {/* Pagination Footer */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-t border-[#e2e8f0] bg-white px-4 py-2 text-xs text-[#475569] shrink-0">
        <div className="font-mono tabular-nums">
          {totalFiltered === 0
            ? '0 rows'
            : `${startNum.toLocaleString()}–${endNum.toLocaleString()} of ${totalFiltered.toLocaleString()}`}
          {!hideToolbar && (errorsOnly || searchQuery || activeColumnFilterCount > 0) && totalFiltered !== totalRows && (
            <span className="ml-2 text-[#64748b]">
              ({totalRows.toLocaleString()} total)
            </span>
          )}
        </div>

        <div className="flex items-center gap-2.5">
          <select
            aria-label="Rows per page"
            value={pageSize}
            onChange={(e) => onChangePageSize(Number(e.target.value))}
            className="rounded border border-[#cbd5e1] bg-white px-2 py-1 text-xs font-mono text-[#334155] focus:border-[#15803d] focus:outline-none cursor-pointer"
          >
            <option value={5}>5 / page</option>
            <option value={50}>50 / page</option>
            <option value={100}>100 / page</option>
            <option value={200}>200 / page</option>
          </select>

          <div className="flex items-center gap-1">
            <button
              type="button"
              disabled={safePage <= 1 || isLoadingPage}
              onClick={() => onChangePage(1)}
              aria-label="First page"
              className="rounded border border-[#cbd5e1] bg-white px-1.5 py-1 text-[11px] font-medium text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
            >
              First
            </button>
            <button
              type="button"
              disabled={safePage <= 1 || isLoadingPage}
              onClick={() => onChangePage(Math.max(1, safePage - 1))}
              aria-label="Previous page"
              className="rounded border border-[#cbd5e1] bg-white p-1 text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
            >
              <ChevronLeft className="h-4 w-4" />
            </button>
            {(() => {
              const pages: number[] = [];
              const startP = Math.max(1, safePage - 2);
              const endP = Math.min(totalPages, safePage + 2);
              for (let p = startP; p <= endP; p++) pages.push(p);
              return (
                <>
                  {startP > 1 && <span className="px-1 text-[#94a3b8]">…</span>}
                  {pages.map((p) => (
                    <button
                      key={p}
                      type="button"
                      disabled={isLoadingPage}
                      onClick={() => onChangePage(p)}
                      className={`min-w-[26px] rounded border px-1.5 py-0.5 font-mono text-[11px] tabular-nums cursor-pointer ${
                        p === safePage
                          ? 'border-[#15803d] bg-[#15803d] font-bold text-white'
                          : 'border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f1f5f9]'
                      }`}
                    >
                      {p.toLocaleString()}
                    </button>
                  ))}
                  {endP < totalPages && <span className="px-1 text-[#94a3b8]">…</span>}
                </>
              );
            })()}
            <button
              type="button"
              disabled={safePage >= totalPages || isLoadingPage}
              onClick={() => onChangePage(Math.min(totalPages, safePage + 1))}
              aria-label="Next page"
              className="rounded border border-[#cbd5e1] bg-white p-1 text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
            >
              <ChevronRight className="h-4 w-4" />
            </button>
            <button
              type="button"
              disabled={safePage >= totalPages || isLoadingPage}
              onClick={() => onChangePage(totalPages)}
              aria-label="Last page"
              className="rounded border border-[#cbd5e1] bg-white px-1.5 py-1 text-[11px] font-medium text-[#334155] hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
            >
              Last
            </button>
            <span className="ml-1 font-mono text-[11px] tabular-nums text-[#64748b]">
              ({totalPages.toLocaleString()} pages)
            </span>
          </div>
        </div>
      </div>

      {/* Error Tooltip */}
      {tooltip && (
        <div
          role="tooltip"
          style={{ left: `${tooltip.x}px`, top: `${tooltip.y}px` }}
          className="fixed z-50 w-72 rounded-lg border border-[#cbd5e1] bg-white p-3 text-xs shadow-lg pointer-events-none"
        >
          <div className="font-semibold text-[#92400e] flex items-start gap-1.5">
            <AlertTriangle className="h-3.5 w-3.5 mt-0.5 shrink-0 text-[#d97706]" />
            <span className="leading-snug">{tooltip.reason}</span>
          </div>
          <div className="mt-2 space-y-1 text-[11px]">
            <div className="flex justify-between gap-2">
              <span className="text-[#64748b]">Original</span>
              <span className="font-mono text-[#0f172a] truncate">
                &ldquo;{tooltip.original}&rdquo;
              </span>
            </div>
            <div className="flex justify-between gap-2">
              <span className="text-[#64748b]">Action</span>
              <span className="text-[#334155]">
                {ERROR_HANDLING_LABELS[tooltip.appliedStrategy]}
              </span>
            </div>
          </div>
        </div>
      )}
      {/* Column Filter Popover (full-dataset unique values) */}
      {!disableColumnFilters && openFilter && onChangeColumnFilter && (
        <div
          ref={popoverRef}
          role="dialog"
          aria-label={`Filter ${openFilter.colName}`}
          style={{ left: `${openFilter.left}px`, top: `${openFilter.top}px` }}
          className="fixed z-50 w-64 rounded-lg border border-[#cbd5e1] bg-white shadow-xl flex flex-col text-xs"
        >
          <div className="flex items-center justify-between gap-2 px-3 py-2 border-b border-[#e2e8f0] bg-[#f8fafc] rounded-t-lg">
            <span className="font-semibold text-[#0f172a] truncate" title={openFilter.colName}>
              Filter: {openFilter.colName}
            </span>
            <button
              type="button"
              onClick={() => setOpenFilter(null)}
              aria-label="Close filter"
              className="text-[#64748b] hover:text-[#0f172a] cursor-pointer"
            >
              <X className="h-3.5 w-3.5" />
            </button>
          </div>

          <div className="p-2 border-b border-[#e2e8f0]">
            <div className="relative">
              <Search className="pointer-events-none h-3.5 w-3.5 text-[#94a3b8] absolute left-2 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                autoFocus
                value={filterSearch}
                onChange={(e) => setFilterSearch(e.target.value)}
                placeholder="Search values…"
                className="w-full rounded border border-[#cbd5e1] bg-[#f8fafc] pl-7 pr-6 py-1 text-xs text-[#0f172a] focus:bg-white focus:border-[#15803d] focus:outline-none"
              />
              {filterSearch && (
                <button
                  type="button"
                  onClick={() => setFilterSearch('')}
                  className="absolute right-1.5 top-1/2 -translate-y-1/2 text-[#94a3b8] hover:text-[#0f172a] cursor-pointer"
                >
                  <X className="h-3 w-3" />
                </button>
              )}
            </div>
            <div className="mt-1.5 flex items-center justify-between gap-2 text-[11px]">
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => {
                    const next = new Set(activePopoverSelectedSet);
                    for (const it of visibleFilterItems) next.add(it.value);
                    onChangeColumnFilter(openFilter.colId, Array.from(next));
                  }}
                  className="font-medium text-[#15803d] hover:underline cursor-pointer"
                >
                  Select all
                </button>
                <button
                  type="button"
                  onClick={() => {
                    if (!filterSearch.trim()) {
                      onChangeColumnFilter(openFilter.colId, []);
                    } else {
                      const vis = new Set(visibleFilterItems.map((it) => it.value));
                      const next = Array.from(activePopoverSelectedSet).filter((v) => !vis.has(v));
                      onChangeColumnFilter(openFilter.colId, next);
                    }
                  }}
                  className="font-medium text-[#64748b] hover:underline cursor-pointer"
                >
                  Unselect
                </button>
              </div>
              {activePopoverSelectedSet.size > 0 && (
                <button
                  type="button"
                  onClick={() => onChangeColumnFilter(openFilter.colId, [])}
                  className="font-medium text-[#dc2626] hover:underline cursor-pointer"
                >
                  Clear
                </button>
              )}
            </div>
          </div>

          <div className="max-h-56 overflow-y-auto p-1.5">
            {!activePopoverEntry || activePopoverEntry.loading ? (
              <div className="flex items-center justify-center gap-2 py-6 text-[#64748b]">
                <Loader2 className="h-3.5 w-3.5 animate-spin text-[#15803d]" />
                <span>Scanning all rows…</span>
              </div>
            ) : visibleFilterItems.length === 0 ? (
              <div className="py-5 text-center text-[#94a3b8]">No matching values</div>
            ) : (
              visibleFilterItems.map((it) => {
                const checked = activePopoverSelectedSet.has(it.value);
                return (
                  <label
                    key={it.value}
                    className="flex items-center justify-between gap-2 rounded px-2 py-1 hover:bg-[#f1f5f9] cursor-pointer"
                  >
                    <span className="flex items-center gap-2 min-w-0">
                      <input
                        type="checkbox"
                        checked={checked}
                        onChange={() => {
                          const next = new Set(activePopoverSelectedSet);
                          if (checked) next.delete(it.value);
                          else next.add(it.value);
                          onChangeColumnFilter(openFilter.colId, Array.from(next));
                        }}
                        className="h-3.5 w-3.5 accent-[#15803d] shrink-0 cursor-pointer"
                      />
                      <span
                        className={`truncate ${
                          it.value === '(Blank)' ? 'italic text-[#94a3b8]' : 'text-[#0f172a]'
                        }`}
                        title={it.value}
                      >
                        {it.value}
                      </span>
                    </span>
                    <span className="font-mono text-[10px] tabular-nums text-[#64748b] shrink-0">
                      {it.count.toLocaleString()}
                    </span>
                  </label>
                );
              })
            )}
          </div>

          <div className="flex items-center justify-between gap-2 px-3 py-2 border-t border-[#e2e8f0] bg-[#f8fafc] rounded-b-lg">
            <span className="text-[10px] text-[#64748b]">
              {activePopoverEntry && !activePopoverEntry.loading
                ? `${activePopoverEntry.totalUnique.toLocaleString()} unique${
                    activePopoverEntry.truncated ? ' (first 2,000)' : ''
                  }`
                : 'All rows'}
            </span>
            <button
              type="button"
              onClick={() => setOpenFilter(null)}
              className="rounded bg-[#15803d] hover:bg-[#166534] px-2.5 py-1 text-[11px] font-semibold text-white cursor-pointer"
            >
              Done
            </button>
          </div>
        </div>
      )}
    </section>
  );
};
