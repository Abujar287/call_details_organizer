import React, { useEffect, useRef, useState } from 'react';
import { AlertTriangle, Download, X } from 'lucide-react';
import {
  ColumnConfig,
  DatasetMeta,
  ERROR_HANDLING_LABELS,
  ErrorHandlingStrategy,
  ExportFormat,
  ParseProgress,
} from '../types/schema';

interface ExportModalProps {
  isOpen: boolean;
  meta: DatasetMeta;
  columns: ColumnConfig[];
  globalErrorHandling: ErrorHandlingStrategy;
  isExporting?: boolean;
  exportProgress?: ParseProgress | null;
  onExport: (opts: {
    format: ExportFormat;
    fileName: string;
    includeBom: boolean;
  }) => void;
  onClose: () => void;
  prebuiltBlobs?: {
    csv?: Blob | null;
    xlsx?: Blob | null;
  };
}

export const ExportModal: React.FC<ExportModalProps> = ({
  isOpen,
  meta,
  columns,
  globalErrorHandling,
  isExporting = false,
  exportProgress,
  onExport,
  onClose,
}) => {
  const [format, setFormat] = useState<ExportFormat>('xlsx');

  const getCleanBaseName = (rawName: string) => {
    return rawName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'data';
  };

  const getInitialFileName = (fmt: ExportFormat) => {
    return `${getCleanBaseName(meta.fileName)}.${fmt}`;
  };

  const [fileName, setFileName] = useState(() => getInitialFileName('xlsx'));
  const [includeBom, setIncludeBom] = useState(true);
  const [isDebounced, setIsDebounced] = useState(false);
  const fileNameInputRef = useRef<HTMLInputElement | null>(null);
  const mouseDownOnBackdropRef = useRef(false);

  useEffect(() => {
    if (isOpen) {
      const nextName = getInitialFileName(format);
      setFileName(nextName);
      requestAnimationFrame(() => {
        const input = fileNameInputRef.current;
        if (!input) return;
        input.focus();
        const dotIdx = nextName.lastIndexOf('.');
        input.setSelectionRange(0, dotIdx > 0 ? dotIdx : nextName.length);
      });
    }
  }, [isOpen, meta.fileName]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !isExporting) {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [isOpen, isExporting, onClose]);

  const handleFormatChange = (next: ExportFormat) => {
    setFormat(next);
    const base = getCleanBaseName(fileName);
    setFileName(`${base}.${next}`);
  };

  const handleDownload = (e?: React.MouseEvent | React.KeyboardEvent) => {
    if (e) {
      e.preventDefault();
      e.stopPropagation();
    }
    if (isDebounced || isExporting) return;
    setIsDebounced(true);
    setTimeout(() => setIsDebounced(false), 300);

    const targetName = fileName.trim() || getInitialFileName(format);

    // Invoke onExport handler (App.tsx applies getUniqueExportName once and triggers worker)
    onExport({
      format,
      fileName: targetName,
      includeBom,
    });
  };

  if (!isOpen) return null;

  const willSplitSheets = format === 'xlsx' && meta.rowCount > 1_000_000;
  const splitSheetCount = Math.ceil(meta.rowCount / 1_000_000);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/40 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="export-modal-title"
      onMouseDown={(e) => {
        mouseDownOnBackdropRef.current = e.target === e.currentTarget;
      }}
      onClick={(e) => {
        const shouldClose =
          mouseDownOnBackdropRef.current &&
          e.target === e.currentTarget &&
          !isExporting;
        mouseDownOnBackdropRef.current = false;
        if (shouldClose) onClose();
      }}
    >
      <div
        className="w-full max-w-md rounded-xl border border-[#e2e8f0] bg-white shadow-xl overflow-hidden"
        onMouseDown={(e) => {
          mouseDownOnBackdropRef.current = false;
          e.stopPropagation();
        }}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-start justify-between gap-4 border-b border-[#e2e8f0] px-5 py-4">
          <div>
            <h2 id="export-modal-title" className="text-base font-semibold text-[#0f172a]">
              Export
            </h2>
            <p className="mt-0.5 text-xs text-[#64748b] font-mono tabular-nums">
              {meta.rowCount.toLocaleString()} rows · {columns.length} cols
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="rounded-md p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-5 space-y-4">
          <div className="grid grid-cols-2 gap-1 p-1 rounded-lg bg-[#f1f5f9] border border-[#e2e8f0]">
            <button
              type="button"
              disabled={isExporting}
              onClick={() => handleFormatChange('csv')}
              className={`py-2 px-3 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                format === 'csv'
                  ? 'bg-[#15803d] text-white shadow-sm'
                  : 'text-[#475569] hover:text-[#0f172a]'
              } ${isExporting ? 'opacity-60 cursor-not-allowed' : ''}`}
            >
              CSV (.csv)
            </button>
            <button
              type="button"
              disabled={isExporting}
              onClick={() => handleFormatChange('xlsx')}
              className={`py-2 px-3 rounded-md text-xs font-semibold transition-colors cursor-pointer ${
                format === 'xlsx'
                  ? 'bg-[#15803d] text-white shadow-sm'
                  : 'text-[#475569] hover:text-[#0f172a]'
              } ${isExporting ? 'opacity-60 cursor-not-allowed' : ''}`}
            >
              Excel (.xlsx)
            </button>
          </div>

          <div>
            <label htmlFor="export-file-name" className="block text-xs font-medium text-[#334155] mb-1.5">
              File name
            </label>
            <input
              ref={fileNameInputRef}
              id="export-file-name"
              type="text"
              disabled={isExporting}
              value={fileName}
              onChange={(e) => setFileName(e.target.value)}
              onKeyDown={(e) => {
                if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a') {
                  e.stopPropagation();
                } else if (e.key === 'Enter') {
                  handleDownload(e);
                }
              }}
              className="w-full rounded-lg border border-[#cbd5e1] bg-white px-3 py-2 text-sm font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none disabled:bg-[#f8fafc] disabled:text-[#64748b]"
            />
          </div>

          {format === 'csv' && (
            <div className="space-y-2">
              <label className="flex items-center gap-2 text-xs text-[#334155] cursor-pointer select-none">
                <input
                  type="checkbox"
                  disabled={isExporting}
                  checked={includeBom}
                  onChange={(e) => setIncludeBom(e.target.checked)}
                  className="h-4 w-4 rounded border-[#cbd5e1] accent-[#15803d]"
                />
                UTF-8 BOM
              </label>
              <p className="text-[11px] text-[#b45309] bg-[#fffbeb] border border-[#fde68a] rounded-md px-2.5 py-1.5 leading-snug">
                CSV is plain text and cannot save bold headers, font size, borders, column widths, or B2 freeze panes. Use Excel (.xlsx) for formatted output.
              </p>
            </div>
          )}

          {willSplitSheets && (
            <div className="flex items-start gap-2 rounded-lg border border-[#fcd34d] bg-[#fffbeb] px-3 py-2 text-xs text-[#92400e]">
              <AlertTriangle className="h-4 w-4 mt-0.5 shrink-0 text-[#d97706]" />
              <span>
                Splits into {splitSheetCount} Excel sheets (~1M rows/sheet). Use CSV for a single file.
              </span>
            </div>
          )}

          {isExporting && (
            <div className="rounded-lg border border-[#bbf7d0] bg-[#f0fdf4] p-3.5 space-y-2 animate-in fade-in duration-200">
              <div className="flex items-center justify-between text-xs font-semibold text-[#166534]">
                <span className="flex items-center gap-2">
                  <span className="h-2 w-2 rounded-full bg-[#15803d] animate-pulse" />
                  {exportProgress?.phase || (format === 'csv' ? 'Exporting CSV…' : 'Building Excel workbook…')}
                </span>
                <span className="font-mono text-sm font-bold text-[#15803d] tabular-nums">
                  {exportProgress?.percent ?? 0}%
                </span>
              </div>
              <div className="w-full h-2 rounded-full bg-[#dcfce7] overflow-hidden">
                <div
                  className="h-full bg-[#15803d] transition-all duration-200 rounded-full"
                  style={{ width: `${Math.min(100, Math.max(3, exportProgress?.percent ?? 0))}%` }}
                />
              </div>
              <div className="flex items-center justify-between text-[11px] text-[#166534]">
                <span className="font-mono tabular-nums">
                  {(exportProgress?.rowsLoaded ?? 0).toLocaleString()} / {meta.rowCount.toLocaleString()} rows
                </span>
                <span>Saving to Downloads folder</span>
              </div>
            </div>
          )}

          <div className="flex items-center justify-between text-xs text-[#64748b] pt-2 border-t border-[#e2e8f0]">
            <span>On error</span>
            <span className="text-[#0f172a] font-medium">{ERROR_HANDLING_LABELS[globalErrorHandling]}</span>
          </div>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-[#e2e8f0] px-5 py-3.5 bg-[#f8fafc]">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-2 text-xs font-medium rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#475569] cursor-pointer"
          >
            {isExporting ? 'Close window' : 'Cancel'}
          </button>
          <button
            type="button"
            disabled={isDebounced || isExporting}
            onClick={(e) => handleDownload(e)}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white disabled:opacity-60 whitespace-nowrap shrink-0 cursor-pointer"
          >
            {isExporting ? (
              <>
                <div className="h-3.5 w-3.5 rounded-full border-2 border-white/30 border-t-white animate-spin shrink-0" />
                <span>Exporting ({exportProgress?.percent ?? 0}%)</span>
              </>
            ) : (
              <>
                <Download className="h-3.5 w-3.5" />
                <span>Download</span>
              </>
            )}
          </button>
        </div>
      </div>
    </div>
  );
};
