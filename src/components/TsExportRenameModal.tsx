import React, { useEffect, useRef, useState } from 'react';
import { Calendar, Download, FileSpreadsheet, Layers, X } from 'lucide-react';
import { sanitizeTsExportBaseName } from '../utils/tsCallDetailsCombiner';

export interface TsExportModalConfig {
  type: 'csv_active' | 'xlsx_active' | 'xlsx_all';
  defaultBaseName: string;
  extension: 'csv' | 'xlsx';
  tabName?: string;
  rowCount: number;
  sheetCount?: number;
  filteredCount?: number | null;
  dateRangeLabel?: string;
}

interface TsExportRenameModalProps {
  isOpen: boolean;
  config: TsExportModalConfig | null;
  onConfirm: (finalBaseName: string) => void;
  onClose: () => void;
}

export const TsExportRenameModal: React.FC<TsExportRenameModalProps> = ({
  isOpen,
  config,
  onConfirm,
  onClose,
}) => {
  const [inputVal, setInputVal] = useState('');
  const inputRef = useRef<HTMLInputElement | null>(null);
  const mouseDownOnBackdropRef = useRef(false);

  useEffect(() => {
    if (isOpen && config) {
      setInputVal(config.defaultBaseName);
      requestAnimationFrame(() => {
        inputRef.current?.focus();
        inputRef.current?.select();
      });
    }
  }, [isOpen, config]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, onClose]);

  if (!isOpen || !config) return null;

  const handleSubmit = (e?: React.FormEvent) => {
    if (e) {
      e.preventDefault();
      e.stopPropagation();
    }
    const raw = inputVal.trim();
    // Strip user-typed extension if present so it doesn't double-extend (e.g. .xlsx.xlsx)
    const cleanWithoutExt = raw
      .replace(new RegExp(`\\.${config.extension}$`, 'i'), '')
      .replace(/\.(xlsx|xls|csv)$/i, '')
      .trim();
    const finalBaseName = sanitizeTsExportBaseName(cleanWithoutExt || config.defaultBaseName);
    onClose();
    onConfirm(finalBaseName);
  };

  const isAllSheets = config.type === 'xlsx_all';
  const isCsv = config.extension === 'csv';

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/45 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="ts-export-modal-title"
      onMouseDown={(e) => {
        mouseDownOnBackdropRef.current = e.target === e.currentTarget;
      }}
      onClick={(e) => {
        const shouldClose = mouseDownOnBackdropRef.current && e.target === e.currentTarget;
        mouseDownOnBackdropRef.current = false;
        if (shouldClose) onClose();
      }}
    >
      <form
        onSubmit={handleSubmit}
        className="w-full max-w-md rounded-2xl border border-[#cbd5e1] bg-white shadow-2xl overflow-hidden"
        onMouseDown={(e) => {
          mouseDownOnBackdropRef.current = false;
          e.stopPropagation();
        }}
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="flex items-center justify-between gap-3 border-b border-[#e2e8f0] px-5 py-3.5 bg-[#f8fafc]">
          <div className="flex items-center gap-2 min-w-0">
            <div
              className={`p-1.5 rounded-lg shrink-0 ${
                isAllSheets
                  ? 'bg-indigo-50 text-indigo-700'
                  : isCsv
                    ? 'bg-emerald-50 text-emerald-700'
                    : 'bg-emerald-50 text-emerald-700'
              }`}
            >
              {isAllSheets ? (
                <Layers className="h-4 w-4" />
              ) : (
                <FileSpreadsheet className="h-4 w-4" />
              )}
            </div>
            <div className="min-w-0">
              <h2
                id="ts-export-modal-title"
                className="text-sm font-semibold text-[#0f172a] truncate"
              >
                {isAllSheets
                  ? 'Combined All Sheet Excel'
                  : isCsv
                    ? 'Export CSV'
                    : 'Export Excel'}
              </h2>
              <p className="text-[11px] text-[#64748b] truncate">
                {isAllSheets
                  ? `Workbook with all ${config.sheetCount ?? 1} combined sheets`
                  : `Exporting active tab: ${config.tabName ?? 'Sheet'}`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close dialog"
            className="rounded-lg p-1 text-[#64748b] hover:bg-[#e2e8f0] hover:text-[#0f172a] transition-colors cursor-pointer shrink-0"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-4 bg-white">
          {/* Target Metadata Banner */}
          <div className="rounded-xl border border-[#e2e8f0] bg-[#f8fafc] p-3 text-xs space-y-1.5">
            <div className="flex items-center justify-between text-[#334155]">
              <span className="font-medium text-[#64748b]">Scope:</span>
              <span className="font-semibold text-[#0f172a]">
                {isAllSheets ? `All Sheets (${config.sheetCount ?? 1} tabs)` : config.tabName}
              </span>
            </div>
            <div className="flex items-center justify-between text-[#334155]">
              <span className="font-medium text-[#64748b]">Rows:</span>
              <span className="font-mono tabular-nums font-semibold text-[#0f172a]">
                {config.rowCount.toLocaleString()} unique rows
                {config.filteredCount !== null && config.filteredCount !== undefined && (
                  <span className="ml-1 text-[11px] text-[#15803d] font-sans font-medium">
                    (filtered subset)
                  </span>
                )}
              </span>
            </div>
            {config.dateRangeLabel && (
              <div className="flex items-center justify-between text-[#334155]">
                <span className="font-medium text-[#64748b] flex items-center gap-1">
                  <Calendar className="h-3 w-3" />
                  <span>Date Range:</span>
                </span>
                <span className="font-mono tabular-nums text-[11.5px] font-semibold text-[#15803d]">
                  {config.dateRangeLabel}
                </span>
              </div>
            )}
          </div>

          {/* File Name Input Field */}
          <div>
            <label
              htmlFor="ts-export-filename-input"
              className="block text-xs font-semibold text-[#334155] mb-1.5"
            >
              File Name
            </label>
            <div className="flex items-stretch rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs focus-within:border-[#15803d] focus-within:ring-2 focus-within:ring-[#15803d]/20 transition-all">
              <input
                ref={inputRef}
                id="ts-export-filename-input"
                type="text"
                value={inputVal}
                onChange={(e) => setInputVal(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') {
                    handleSubmit(e);
                  }
                }}
                placeholder="Enter file name"
                className="flex-1 min-w-0 bg-transparent px-3.5 py-2 text-sm font-medium text-[#0f172a] focus:outline-none"
              />
              <span className="inline-flex items-center px-3 bg-[#f1f5f9] border-l border-[#e2e8f0] text-xs font-mono font-bold text-[#475569] select-none shrink-0">
                .{config.extension}
              </span>
            </div>
            <p className="mt-1.5 text-[11px] text-[#64748b]">
              The file extension (<span className="font-mono font-semibold">.{config.extension}</span>) is preserved automatically.
            </p>
          </div>
        </div>

        {/* Footer Actions */}
        <div className="flex items-center justify-end gap-2.5 border-t border-[#e2e8f0] px-5 py-3.5 bg-[#f8fafc]">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-semibold rounded-xl border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#475569] transition-colors cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="submit"
            className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-xl text-white shadow-sm transition-colors cursor-pointer whitespace-nowrap shrink-0 ${
              isAllSheets
                ? 'bg-[#4338ca] hover:bg-[#3730a3] ring-1 ring-[#6366f1]/40'
                : 'bg-[#15803d] hover:bg-[#166534]'
            }`}
          >
            <Download className="h-3.5 w-3.5" />
            <span>Download</span>
          </button>
        </div>
      </form>
    </div>
  );
};
