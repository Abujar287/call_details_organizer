import React, { useEffect, useMemo, useRef, useState } from 'react';
import { AlertTriangle, ChevronLeft, ChevronRight, Search, Tag, X } from 'lucide-react';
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
}) => {
  const [tooltip, setTooltip] = useState<HoveredErrorTooltip | null>(null);
  const [selectedRows, setSelectedRows] = useState<Set<number>>(new Set());
  const headerRefs = useRef<Record<string, HTMLTableCellElement | null>>({});

  useEffect(() => {
    if (selectedColumnId && headerRefs.current[selectedColumnId]) {
      headerRefs.current[selectedColumnId]?.scrollIntoView({
        inline: 'nearest',
        block: 'nearest',
        behavior: 'smooth',
      });
    }
  }, [selectedColumnId]);

  useEffect(() => {
    if (!errorsOnly) setSelectedRows(new Set());
  }, [errorsOnly]);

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

  const isRightAligned = (col: ColumnConfig) =>
    col.type === 'integer' ||
    col.type === 'decimal' ||
    col.type === 'currency' ||
    (col.type === 'duration' &&
      (col.durationFormat === 'seconds' ||
        col.durationFormat === 'minutes' ||
        col.durationFormat === 'hours'));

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
      <div className="flex flex-wrap items-center justify-between gap-2 px-4 py-2 border-b border-[#e2e8f0] bg-white shrink-0">
        <div className="flex flex-wrap items-center gap-2">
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
              <span>Wrap-up Unique</span>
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
            {(errorsOnly || searchQuery) && (
              <button
                type="button"
                onClick={() => {
                  if (errorsOnly) onToggleErrorsOnly();
                  if (searchQuery) onChangeSearch('');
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
                {errorsOnly && (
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
                    errorsOnly ? 'left-10' : 'left-0'
                  }`}
                >
                  #
                </th>
                {columns.map((col) => {
                  const isSelected = selectedColumnId === col.id;
                  const alignRight = isRightAligned(col);

                  return (
                    <th
                      key={col.id}
                      ref={(el) => {
                        headerRefs.current[col.id] = el;
                      }}
                      onClick={() => onSelectColumn(col.id)}
                      className={`max-w-[240px] border-b border-r border-[#e2e8f0] px-2.5 py-2 whitespace-nowrap transition-colors cursor-pointer select-none ${
                        alignRight ? 'text-right' : 'text-left'
                      } ${
                        isSelected
                          ? 'bg-[#ecfdf5] text-[#0f172a]'
                          : 'hover:bg-[#f1f5f9] text-[#334155]'
                      }`}
                    >
                      <span className="text-xs font-semibold">{col.name}</span>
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
                    {errorsOnly && (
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
                        errorsOnly ? 'left-10' : 'left-0'
                      }`}
                    >
                      {(rowIndex + 1).toLocaleString()}
                    </td>
                    {cells.map((cell, colIdx) => {
                      const col = columns[colIdx];
                      const isSelected = selectedColumnId === col.id;
                      const alignRight = isRightAligned(col);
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
                            /\b(msisdn|phone|mobile|contact|id|code|ref|sku|cli|number)\b/i.test(
                              col.name
                            ) && !/\b(count|total|qty|amount|order|ratio)\b/i.test(col.name)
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
          {(errorsOnly || searchQuery) && totalFiltered !== totalRows && (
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
    </section>
  );
};
