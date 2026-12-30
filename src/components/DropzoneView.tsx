import React, { useRef, useState } from 'react';
import { AlertCircle, FileSpreadsheet, Upload } from 'lucide-react';
import { ParseProgress } from '../types/schema';

interface DropzoneViewProps {
  onFileSelected: (file: File) => void;
  onLoadSample: () => void;
  isParsing: boolean;
  progress: ParseProgress | null;
  error: string | null;
}

export const DropzoneView: React.FC<DropzoneViewProps> = ({
  onFileSelected,
  onLoadSample,
  isParsing,
  progress,
  error,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (!isDragging) setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file && !isParsing) {
      onFileSelected(file);
    }
  };

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file && !isParsing) {
      onFileSelected(file);
      e.target.value = '';
    }
  };

  return (
    <main className="flex-1 w-full flex flex-col items-center justify-center px-6 py-10 bg-[#f6f8fa]">
      <div className="w-full max-w-2xl">
        <div
          role="button"
          tabIndex={0}
          aria-label="Drop an Excel or CSV file here, or press Enter to browse"
          onClick={() => !isParsing && inputRef.current?.click()}
          onKeyDown={(e) => {
            if (!isParsing && (e.key === 'Enter' || e.key === ' ')) {
              e.preventDefault();
              inputRef.current?.click();
            }
          }}
          onDragOver={handleDragOver}
          onDragLeave={handleDragLeave}
          onDrop={handleDrop}
          className={`group rounded-xl border-2 border-dashed px-8 py-14 text-center transition-colors ${
            isParsing ? 'cursor-wait' : 'cursor-pointer'
          } focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#15803d] focus-visible:ring-offset-2 ${
            isDragging
              ? 'border-[#15803d] bg-[#ecfdf5]'
              : 'border-[#cbd5e1] bg-white hover:border-[#15803d]/60 hover:bg-[#f8fafc]'
          }`}
        >
          <input
            ref={inputRef}
            type="file"
            accept=".xlsx,.xls,.csv"
            onChange={handleInputChange}
            className="hidden"
          />

          <div className="mx-auto mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0]">
            {isDragging ? (
              <FileSpreadsheet className="h-6 w-6" />
            ) : (
              <Upload className="h-6 w-6" />
            )}
          </div>

          {isParsing ? (
            <div className="max-w-xs mx-auto">
              <p className="text-sm font-semibold text-[#0f172a]">
                {progress?.phase || 'Reading…'}
              </p>
              <p className="mt-1 font-mono text-xs tabular-nums text-[#15803d]">
                {progress ? `${progress.rowsLoaded.toLocaleString()} rows` : 'Starting…'}
              </p>
              <div className="mt-4 h-2 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
                <div
                  className="h-full bg-[#15803d] transition-all duration-150"
                  style={{
                    width:
                      progress?.percent !== undefined
                        ? `${Math.max(6, progress.percent)}%`
                        : '35%',
                  }}
                />
              </div>
            </div>
          ) : (
            <>
              <p className="text-lg font-semibold text-[#0f172a]">
                {isDragging ? 'Release to load' : 'Import .xlsx, .xls, or .csv'}
              </p>

              <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    inputRef.current?.click();
                  }}
                  className="px-5 py-2.5 text-sm font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  Choose File
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onLoadSample();
                  }}
                  className="px-4 py-2.5 text-sm font-medium rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  Sample Data
                </button>
              </div>
            </>
          )}
        </div>

        {error && (
          <div
            role="alert"
            className="mt-4 flex items-start gap-2.5 rounded-lg border border-[#fecaca] bg-[#fef2f2] px-4 py-3 text-sm text-[#991b1b]"
          >
            <AlertCircle className="h-4 w-4 mt-0.5 shrink-0 text-[#dc2626]" />
            <span>{error}</span>
          </div>
        )}
      </div>
    </main>
  );
};
