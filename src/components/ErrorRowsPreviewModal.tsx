import React, { useEffect, useMemo, useState } from 'react';
import { AlertTriangle, ChevronLeft, ChevronRight, Filter, Loader2, Wrench, X } from 'lucide-react';
import {
  ColumnConfig,
  ErrorHandlingStrategy,
  WrapupMapping,
} from '../types/schema';
import { buildTimeRuleContext, evaluateRow } from '../utils/typeEngine';

export interface SingleErrorPreviewRow {
  rowIndex: number;
  data: string[];
}

interface ErrorRowsPreviewModalProps {
  isOpen: boolean;
  fileName: string;
  totalRows: number;
  totalErrorRows: number;
  rowsScanned: number;
  scanPercent: number;
  isScanning: boolean;
  errorRows: SingleErrorPreviewRow[];
  columns: ColumnConfig[];
  globalErrorHandling: ErrorHandlingStrategy;
  wrapupMap?: WrapupMapping;
  onSwitchToErrorsOnly: () => void;
  isFixing?: boolean;
  onFixAllErrors?: () => void;
  onClose: () => void;
}

const MODAL_PAGE_SIZE = 50;

export const ErrorRowsPreviewModal: React.FC<ErrorRowsPreviewModalProps> = ({
  isOpen,
  fileName,
  totalRows,
  totalErrorRows,
  rowsScanned,
  scanPercent,
  isScanning,
  errorRows,
  columns,
  globalErrorHandling,
  wrapupMap,
  onSwitchToErrorsOnly,
  isFixing = false,
  onFixAllErrors,
  onClose,
}) => {
  const [page, setPage] = useState(1);

  useEffect(() => {
    if (isOpen) setPage(1);
  }, [isOpen, errorRows.length]);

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

  const timeCtx = useMemo(() => buildTimeRuleContext(columns), [columns]);
  const totalPages = Math.max(1, Math.ceil(errorRows.length / MODAL_PAGE_SIZE));
  const safePage = Math.min(page, totalPages);

  const visibleEntries = useMemo(() => {
    if (!isOpen || errorRows.length === 0) return [];
    const start = (safePage - 1) * MODAL_PAGE_SIZE;
    const slice = errorRows.slice(start, start + MODAL_PAGE_SIZE);
    return slice.map((item) => {
      const evaluated = evaluateRow(
        item.data,
        columns,
        globalErrorHandling,
        timeCtx,
        wrapupMap
      );
      const issues: { colName: string; rawValue: string; reason: string }[] = [];
      for (let c = 0; c < columns.length; c++) {
        const cell = evaluated.cells[c];
        if (cell && cell.status === 'error') {
          issues.push({
            colName: columns[c].name,
            rawValue: cell.original ?? '',
            reason: cell.errorReason || 'Invalid value',
          });
        }
      }
      return {
        rowNumber: item.rowIndex + 1,
        issues,
      };
    });
  }, [isOpen, errorRows, safePage, columns, globalErrorHandling, timeCtx, wrapupMap]);

  if (!isOpen) return null;

  const startNum = errorRows.length === 0 ? 0 : (safePage - 1) * MODAL_PAGE_SIZE + 1;
  const endNum = Math.min(errorRows.length, safePage * MODAL_PAGE_SIZE);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/45 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="error-preview-modal-title"
      onClick={onClose}
    >
      <div
        className="w-full max-w-4xl max-h-[85vh] flex flex-col rounded-xl border border-[#e2e8f0] bg-white shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-start justify-between gap-4 border-b border-[#e2e8f0] px-5 py-3.5 bg-[#fef2f2]">
          <div className="min-w-0">
            <div className="flex items-center gap-2">
              <AlertTriangle className="h-4 w-4 text-[#dc2626] shrink-0" />
              <h2
                id="error-preview-modal-title"
                className="text-sm font-semibold text-[#7f1d1d] truncate"
              >
                Error Row Preview — {fileName}
              </h2>
            </div>
            <p className="mt-0.5 text-xs text-[#991b1b] font-mono tabular-nums">
              {totalErrorRows.toLocaleString()} error row{totalErrorRows === 1 ? '' : 's'}
              {' · '}
              {totalRows.toLocaleString()} total rows
              {isScanning ? ` · Scanning ${scanPercent}% (${rowsScanned.toLocaleString()} checked)` : ''}
              {totalErrorRows > errorRows.length && errorRows.length > 0
                ? ` · Previewing first ${errorRows.length.toLocaleString()}`
                : ''}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close error preview"
            className="rounded-md p-1.5 text-[#991b1b] hover:bg-[#fee2e2] cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-auto min-h-[220px]">
          {errorRows.length === 0 ? (
            <div className="h-full min-h-[220px] flex flex-col items-center justify-center p-8 text-center">
              {isScanning ? (
                <>
                  <div className="h-6 w-6 rounded-full border-2 border-[#e2e8f0] border-t-[#15803d] animate-spin mb-3" />
                  <p className="text-sm font-medium text-[#0f172a]">
                    Scanning rows for errors… ({scanPercent}%)
                  </p>
                  <p className="mt-1 text-xs text-[#64748b] font-mono tabular-nums">
                    {rowsScanned.toLocaleString()} / {totalRows.toLocaleString()} rows checked
                  </p>
                </>
              ) : (
                <>
                  <p className="text-sm font-semibold text-[#15803d]">
                    No error rows found
                  </p>
                  <p className="mt-1 text-xs text-[#64748b]">
                    All {totalRows.toLocaleString()} rows match the current column rules.
                  </p>
                </>
              )}
            </div>
          ) : (
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#475569]">
                <tr>
                  <th className="py-2 px-3 font-semibold w-20 text-right">Row #</th>
                  <th className="py-2 px-3 font-semibold w-44">Error Column</th>
                  <th className="py-2 px-3 font-semibold w-52">Value</th>
                  <th className="py-2 px-3 font-semibold">Reason</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#f1f5f9]">
                {visibleEntries.map((entry) =>
                  entry.issues.length === 0 ? (
                    <tr key={entry.rowNumber} className="hover:bg-[#f8fafc]">
                      <td className="py-2 px-3 font-mono tabular-nums text-right text-[#64748b]">
                        {entry.rowNumber.toLocaleString()}
                      </td>
                      <td className="py-2 px-3 text-[#64748b]" colSpan={3}>
                        Row flagged during fast scan
                      </td>
                    </tr>
                  ) : (
                    entry.issues.map((issue, idx) => (
                      <tr
                        key={`${entry.rowNumber}-${idx}`}
                        className="hover:bg-[#fef2f2]/50 align-top"
                      >
                        <td className="py-2 px-3 font-mono tabular-nums text-right text-[#0f172a] whitespace-nowrap">
                          {idx === 0 ? entry.rowNumber.toLocaleString() : ''}
                        </td>
                        <td className="py-2 px-3 font-medium text-[#b91c1c] whitespace-nowrap">
                          {issue.colName}
                        </td>
                        <td className="py-2 px-3 font-mono text-[#0f172a] break-all max-w-[240px]">
                          {issue.rawValue === '' ? (
                            <span className="text-[#94a3b8] italic">(blank)</span>
                          ) : (
                            issue.rawValue
                          )}
                        </td>
                        <td className="py-2 px-3 text-[#475569]">{issue.reason}</td>
                      </tr>
                    ))
                  )
                )}
              </tbody>
            </table>
          )}
        </div>

        {/* Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-[#e2e8f0] px-5 py-3 bg-[#f8fafc]">
          <div className="flex items-center gap-2 text-xs text-[#64748b] font-mono tabular-nums">
            {errorRows.length > 0 && (
              <>
                <span>
                  {startNum.toLocaleString()}–{endNum.toLocaleString()} of{' '}
                  {errorRows.length.toLocaleString()} previewed
                </span>
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="p-1 rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  aria-label="Previous error preview page"
                >
                  <ChevronLeft className="h-3.5 w-3.5" />
                </button>
                <span className="text-[#0f172a] font-medium">
                  {safePage} / {totalPages}
                </span>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="p-1 rounded border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] disabled:opacity-40 cursor-pointer"
                  aria-label="Next error preview page"
                >
                  <ChevronRight className="h-3.5 w-3.5" />
                </button>
              </>
            )}
          </div>

          <div className="flex items-center gap-2">
            {totalErrorRows > 0 && onFixAllErrors && (
              <button
                type="button"
                disabled={isFixing || isScanning}
                onClick={onFixAllErrors}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer disabled:opacity-50"
              >
                {isFixing ? (
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                ) : (
                  <Wrench className="h-3.5 w-3.5" />
                )}
                {isFixing ? 'Fixing Errors…' : 'Fix All Errors'}
              </button>
            )}
            {totalErrorRows > 0 && (
              <button
                type="button"
                onClick={onSwitchToErrorsOnly}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#dc2626] hover:bg-[#b91c1c] text-white cursor-pointer"
              >
                <Filter className="h-3.5 w-3.5" />
                Show Errors Only in table
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="px-3 py-1.5 text-xs font-medium rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#334155] cursor-pointer"
            >
              Close
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
