import React, { useEffect, useState } from 'react';
import { FileSpreadsheet, X } from 'lucide-react';
import { SheetSummary } from '../types/schema';

interface SheetPickerModalProps {
  isOpen: boolean;
  fileName: string;
  sheets: SheetSummary[];
  activeSheet: string;
  onSelectSheet: (sheetName: string) => void;
  onClose: () => void;
}

export const SheetPickerModal: React.FC<SheetPickerModalProps> = ({
  isOpen,
  fileName,
  sheets,
  activeSheet,
  onSelectSheet,
  onClose,
}) => {
  const [selected, setSelected] = useState(activeSheet || sheets[0]?.name || '');

  useEffect(() => {
    if (isOpen) {
      setSelected(activeSheet || sheets[0]?.name || '');
    }
  }, [isOpen, activeSheet, sheets]);

  useEffect(() => {
    if (!isOpen) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        onClose();
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        const idx = sheets.findIndex((s) => s.name === selected);
        const next = sheets[(idx + 1) % sheets.length];
        if (next) setSelected(next.name);
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        const idx = sheets.findIndex((s) => s.name === selected);
        const prev = sheets[(idx - 1 + sheets.length) % sheets.length];
        if (prev) setSelected(prev.name);
      } else if (e.key === 'Enter' && selected) {
        e.preventDefault();
        onSelectSheet(selected);
      }
    };
    window.addEventListener('keydown', handleKey);
    return () => window.removeEventListener('keydown', handleKey);
  }, [isOpen, selected, sheets, onSelectSheet, onClose]);

  if (!isOpen) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/40 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="sheet-picker-title"
      onClick={onClose}
    >
      <div
        className="w-full max-w-md rounded-xl border border-[#e2e8f0] bg-white shadow-xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-start justify-between gap-4 border-b border-[#e2e8f0] px-5 py-4">
          <div className="min-w-0">
            <h2 id="sheet-picker-title" className="text-base font-semibold text-[#0f172a]">
              Select worksheet
            </h2>
            <p className="mt-0.5 text-xs text-[#64748b] truncate">{fileName}</p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close modal"
            className="rounded-md p-1.5 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] transition-colors cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="max-h-72 overflow-y-auto divide-y divide-[#f1f5f9]">
          {sheets.map((sheet) => {
            const isSelected = sheet.name === selected;
            return (
              <button
                key={sheet.name}
                type="button"
                onClick={() => setSelected(sheet.name)}
                onDoubleClick={() => onSelectSheet(sheet.name)}
                className={`w-full flex items-center justify-between gap-3 px-5 py-3 text-left transition-colors cursor-pointer ${
                  isSelected
                    ? 'bg-[#ecfdf5] text-[#0f172a]'
                    : 'hover:bg-[#f8fafc] text-[#334155]'
                }`}
              >
                <span className="flex items-center gap-2.5 min-w-0">
                  <FileSpreadsheet
                    className={`h-4 w-4 shrink-0 ${
                      isSelected ? 'text-[#15803d]' : 'text-[#94a3b8]'
                    }`}
                  />
                  <span className="text-sm font-medium truncate">{sheet.name}</span>
                </span>
                <span className="text-xs font-mono tabular-nums text-[#64748b] whitespace-nowrap shrink-0">
                  {sheet.rowCount.toLocaleString()} rows · {sheet.colCount} cols
                </span>
              </button>
            );
          })}
        </div>

        <div className="flex items-center justify-end gap-2.5 border-t border-[#e2e8f0] px-5 py-3.5 bg-[#f8fafc]">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-medium rounded-lg border border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f1f5f9] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={!selected}
            onClick={() => onSelectSheet(selected)}
            className="px-4 py-2 text-xs font-medium rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
          >
            Load sheet
          </button>
        </div>
      </div>
    </div>
  );
};
