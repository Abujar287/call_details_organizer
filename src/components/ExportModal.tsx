import React, { useEffect, useRef, useState } from 'react';
import { Download, X } from 'lucide-react';
import { ExportFormat } from '../types/schema';
import { sanitizeExportBaseName } from '../utils/formatters';

interface ExportModalProps {
  isOpen: boolean;
  format: ExportFormat;
  defaultFileName: string;
  onExport: (opts: {
    format: ExportFormat;
    fileName: string;
    includeBom: boolean;
  }) => void;
  onClose: () => void;
}

export const ExportModal: React.FC<ExportModalProps> = ({
  isOpen,
  format,
  defaultFileName,
  onExport,
  onClose,
}) => {
  const [baseName, setBaseName] = useState(() => sanitizeExportBaseName(defaultFileName));
  const fileNameInputRef = useRef<HTMLInputElement | null>(null);
  const mouseDownOnBackdropRef = useRef(false);
  const submittedRef = useRef(false);

  useEffect(() => {
    if (isOpen) {
      submittedRef.current = false;
      setBaseName(sanitizeExportBaseName(defaultFileName));
      requestAnimationFrame(() => {
        fileNameInputRef.current?.focus();
        fileNameInputRef.current?.select();
      });
    }
  }, [isOpen, format, defaultFileName]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [isOpen, onClose]);

  const handleDownload = (e?: React.MouseEvent | React.KeyboardEvent | React.FormEvent) => {
    if (e) {
      e.preventDefault();
      e.stopPropagation();
    }
    if (submittedRef.current) return;
    submittedRef.current = true;

    const cleanBase = sanitizeExportBaseName(baseName || defaultFileName);
    const targetName = `${cleanBase}.${format}`;

    // Close the Rename popup immediately before starting download/export
    onClose();
    onExport({
      format,
      fileName: targetName,
      includeBom: true,
    });
  };

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/40 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="export-rename-modal-title"
      onMouseDown={(e) => {
        mouseDownOnBackdropRef.current = e.target === e.currentTarget;
      }}
      onClick={(e) => {
        const shouldClose =
          mouseDownOnBackdropRef.current && e.target === e.currentTarget;
        mouseDownOnBackdropRef.current = false;
        if (shouldClose) onClose();
      }}
    >
      <form
        onSubmit={handleDownload}
        className="w-full max-w-sm rounded-xl border border-[#e2e8f0] bg-white shadow-xl overflow-hidden"
        onMouseDown={(e) => {
          mouseDownOnBackdropRef.current = false;
          e.stopPropagation();
        }}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between gap-3 border-b border-[#e2e8f0] px-4 py-3">
          <h2 id="export-rename-modal-title" className="text-sm font-semibold text-[#0f172a]">
            Rename File
          </h2>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="rounded-md p-1 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="p-4">
          <label
            htmlFor="export-file-name"
            className="block text-xs font-medium text-[#334155] mb-1.5"
          >
            File name
          </label>
          <div className="flex items-stretch rounded-lg border border-[#cbd5e1] bg-white overflow-hidden focus-within:border-[#15803d]">
            <input
              ref={fileNameInputRef}
              id="export-file-name"
              type="text"
              value={baseName}
              onChange={(e) => setBaseName(e.target.value)}
              onKeyDown={(e) => {
                if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a') {
                  e.stopPropagation();
                } else if (e.key === 'Enter') {
                  handleDownload(e);
                }
              }}
              placeholder="Enter file name"
              className="flex-1 min-w-0 bg-transparent px-3 py-2 text-sm font-mono text-[#0f172a] focus:outline-none"
            />
            <span className="inline-flex items-center px-2.5 bg-[#f8fafc] border-l border-[#e2e8f0] text-xs font-mono font-semibold text-[#475569] select-none shrink-0">
              .{format}
            </span>
          </div>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-[#e2e8f0] px-4 py-3 bg-[#f8fafc]">
          <button
            type="button"
            onClick={onClose}
            className="px-3 py-1.5 text-xs font-medium rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#475569] cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="submit"
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" />
            <span>Download</span>
          </button>
        </div>
      </form>
    </div>
  );
};
