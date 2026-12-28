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
import { buildDefaultOutputName } from '../utils/typeEngine';

interface ExportModalProps {
  isOpen: boolean;
  meta: DatasetMeta;
  columns: ColumnConfig[];
  globalErrorHandling: ErrorHandlingStrategy;
  isExporting: boolean;
  exportProgress: ParseProgress | null;
  onExport: (opts: {
    format: ExportFormat;
    fileName: string;
    includeBom: boolean;
  }) => void;
  onClose: () => void;
}

export const ExportModal: React.FC<ExportModalProps> = ({
  isOpen,
  meta,
  columns,
  globalErrorHandling,
  isExporting,
  exportProgress,
  onExport,
  onClose,
}) => {
  const [format, setFormat] = useState<ExportFormat>('csv');
  const [fileName, setFileName] = useState(buildDefaultOutputName(meta.fileName, 'csv'));
  const [includeBom, setIncludeBom] = useState(true);
  const fileNameInputRef = useRef<HTMLInputElement | null>(null);
  const mouseDownOnBackdropRef = useRef(false);

  useEffect(() => {
    if (isOpen) {
      const nextName = buildDefaultOutputName(meta.fileName, format);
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
    if (!isOpen || isExporting) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [isOpen, isExporting, onClose]);

  const handleFormatChange = (next: ExportFormat) => {
    setFormat(next);
    const stripped = fileName.replace(/\.(xlsx|xls|csv)$/i, '').trim() || 'converted_data';
    setFileName(`${stripped}.${next}`);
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
          !isExporting &&
          mouseDownOnBackdropRef.current &&
          e.target === e.currentTarget;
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
            disabled={isExporting}
            onClick={onClose}
            aria-label="Close modal"
            className="rounded-md p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] disabled:opacity-40 cursor-pointer"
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
              }`}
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
              }`}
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
                } else if (e.key === 'Enter' && !isExporting) {
                  e.preventDefault();
                  onExport({
                    format,
                    fileName: fileName.trim() || `converted_data.${format}`,
                    includeBom,
                  });
                }
              }}
              className="w-full rounded-lg border border-[#cbd5e1] bg-white px-3 py-2 text-sm font-mono text-[#0f172a] focus:border-[#15803d] focus:outline-none disabled:opacity-60"
            />
          </div>

          {format === 'csv' && (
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
          )}

          {willSplitSheets && (
            <div className="flex items-start gap-2 rounded-lg border border-[#fcd34d] bg-[#fffbeb] px-3 py-2 text-xs text-[#92400e]">
              <AlertTriangle className="h-4 w-4 mt-0.5 shrink-0 text-[#d97706]" />
              <span>
                Splits into {splitSheetCount} Excel sheets (~1M rows/sheet). Use CSV for a single file.
              </span>
            </div>
          )}

          <div className="flex items-center justify-between text-xs text-[#64748b] pt-2 border-t border-[#e2e8f0]">
            <span>On error</span>
            <span className="text-[#0f172a] font-medium">{ERROR_HANDLING_LABELS[globalErrorHandling]}</span>
          </div>

          {isExporting && (
            <div className="pt-1">
              <div className="flex items-center justify-between text-xs mb-1.5">
                <span className="text-[#0f172a]">{exportProgress?.phase || 'Exporting…'}</span>
                <span className="font-mono tabular-nums text-[#15803d]">
                  {exportProgress?.percent !== undefined ? `${exportProgress.percent}%` : ''}
                </span>
              </div>
              <div className="h-1.5 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
                <div
                  className="h-full bg-[#15803d] transition-all duration-150"
                  style={{ width: `${Math.max(5, exportProgress?.percent ?? 15)}%` }}
                />
              </div>
            </div>
          )}
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-[#e2e8f0] px-5 py-3.5 bg-[#f8fafc]">
          <button
            type="button"
            disabled={isExporting}
            onClick={() =>
              onExport({
                format,
                fileName: fileName.trim() || `converted_data.${format}`,
                includeBom,
              })
            }
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white disabled:opacity-50 whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" />
            {isExporting ? 'Exporting…' : 'Download'}
          </button>
        </div>
      </div>
    </div>
  );
};
