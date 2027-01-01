import React, { useEffect, useRef, useState } from 'react';
import { AlertCircle, CheckCircle2, FileSpreadsheet, Upload, X } from 'lucide-react';
import { ParseProgress } from '../types/schema';
import { formatBytes } from '../utils/formatters';

const VALID_SPREADSHEET_RE = /\.(xlsx|xls|csv)$/i;

function getFileExtLabel(name: string): string {
  const m = name.match(/\.([a-zA-Z0-9]+)$/);
  return m ? m[1].toUpperCase() : 'FILE';
}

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
  const uploadBtnRef = useRef<HTMLButtonElement | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [selectedFiles, setSelectedFiles] = useState<File[]>([]);
  const [selectionNote, setSelectionNote] = useState<string | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);

  useEffect(() => {
    if (selectedFiles.length > 0 && !isParsing) {
      uploadBtnRef.current?.focus();
    }
  }, [selectedFiles, isParsing]);

  const stageFiles = (incoming: File[]) => {
    if (isParsing || incoming.length === 0) return;

    const valid = incoming.filter(
      (f) => !f.name.startsWith('~$') && VALID_SPREADSHEET_RE.test(f.name)
    );

    if (valid.length === 0) {
      setLocalError('Please choose a valid .xlsx, .xls, or .csv file.');
      setSelectionNote(null);
      return;
    }

    setLocalError(null);
    setSelectedFiles([valid[0]]);
    if (valid.length > 1) {
      setSelectionNote(
        `File Organizer processes one workbook at a time. Selected "${valid[0].name}" — use Combine and Organized File to merge multiple files.`
      );
    } else if (incoming.length > valid.length) {
      setSelectionNote('Ignored unsupported or temporary file(s).');
    } else {
      setSelectionNote(null);
    }
  };

  const handleClearSelection = () => {
    setSelectedFiles([]);
    setSelectionNote(null);
    setLocalError(null);
    if (inputRef.current) {
      inputRef.current.value = '';
    }
  };

  const handleConfirmUpload = () => {
    if (isParsing || selectedFiles.length === 0) return;
    setLocalError(null);
    onFileSelected(selectedFiles[0]);
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (!isDragging) setIsDragging(true);
  };

  const handleDragLeave = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.currentTarget.contains(e.relatedTarget as Node | null)) return;
    setIsDragging(false);
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    const files = Array.from(e.dataTransfer.files ?? []);
    if (files.length > 0 && !isParsing) {
      stageFiles(files);
    }
  };

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length > 0 && !isParsing) {
      stageFiles(files);
    }
  };

  const hasSelection = selectedFiles.length > 0;
  const activeError = localError || error;

  return (
    <main className="flex-1 w-full flex flex-col items-center justify-center px-6 py-10 bg-[#f6f8fa]">
      <div className="w-full max-w-2xl">
        <input
          ref={inputRef}
          type="file"
          accept=".xlsx,.xls,.csv"
          onChange={handleInputChange}
          className="hidden"
        />

        {isParsing ? (
          <div className="rounded-xl border-2 border-dashed border-[#cbd5e1] bg-white px-8 py-14 text-center cursor-wait">
            <div className="mx-auto mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0]">
              <Upload className="h-6 w-6" />
            </div>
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
          </div>
        ) : hasSelection ? (
          <div
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            className={`rounded-xl border-2 px-6 py-7 transition-colors bg-white shadow-xs ${
              isDragging ? 'border-[#15803d] bg-[#ecfdf5]' : 'border-[#86efac]'
            }`}
          >
            <div className="flex items-center justify-between gap-3 mb-4">
              <div className="flex items-center gap-2.5 min-w-0">
                <div className="flex h-9 w-9 items-center justify-center rounded-lg bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0] shrink-0">
                  <CheckCircle2 className="h-5 w-5" />
                </div>
                <div className="min-w-0">
                  <h2 className="text-sm font-semibold text-[#0f172a]">
                    Selected File — Ready to Upload
                  </h2>
                  <p className="text-xs text-[#64748b]">
                    Review your selection and click <strong className="text-[#0f172a]">Upload</strong> to start processing.
                  </p>
                </div>
              </div>
            </div>

            <div className="space-y-2">
              {selectedFiles.map((file, idx) => (
                <div
                  key={`${file.name}-${file.size}-${file.lastModified}-${idx}`}
                  className="flex items-center justify-between gap-3 rounded-lg border border-[#bbf7d0] bg-[#f0fdf4] px-4 py-3"
                >
                  <div className="flex items-center gap-3 min-w-0">
                    <FileSpreadsheet className="h-5 w-5 text-[#15803d] shrink-0" />
                    <div className="min-w-0">
                      <p
                        className="text-sm font-semibold text-[#0f172a] truncate"
                        title={file.name}
                      >
                        {file.name}
                      </p>
                      <div className="mt-0.5 flex flex-wrap items-center gap-2 text-xs text-[#166534]">
                        <span className="font-mono font-semibold uppercase">
                          {getFileExtLabel(file.name)}
                        </span>
                        <span aria-hidden="true">·</span>
                        <span className="font-mono tabular-nums">
                          {formatBytes(file.size)}
                        </span>
                        <span aria-hidden="true">·</span>
                        <span>Pending upload</span>
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={handleClearSelection}
                    aria-label="Clear selected file"
                    title="Clear selected file"
                    className="p-1.5 rounded-md text-[#64748b] hover:text-[#dc2626] hover:bg-[#fee2e2]/60 transition-colors cursor-pointer shrink-0"
                  >
                    <X className="h-4 w-4" />
                  </button>
                </div>
              ))}
            </div>

            {selectionNote && (
              <p className="mt-3 text-xs text-[#92400e] bg-[#fffbeb] border border-[#fde68a] rounded-lg px-3 py-2">
                {selectionNote}
              </p>
            )}

            <div className="mt-5 flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => inputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-sm font-medium rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <FileSpreadsheet className="h-4 w-4 text-[#15803d]" />
                  <span>Change File</span>
                </button>
                <button
                  type="button"
                  onClick={handleClearSelection}
                  className="inline-flex items-center gap-1.5 px-4 py-2 text-sm font-medium rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#fef2f2] hover:border-[#fecaca] hover:text-[#dc2626] text-[#475569] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
                >
                  <X className="h-4 w-4" />
                  <span>Clear</span>
                </button>
              </div>

              <button
                ref={uploadBtnRef}
                type="button"
                onClick={handleConfirmUpload}
                className="inline-flex items-center gap-2 px-6 py-2.5 text-sm font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white shadow-sm ring-2 ring-[#15803d]/20 transition-colors whitespace-nowrap shrink-0 cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#15803d] focus-visible:ring-offset-2"
              >
                <Upload className="h-4 w-4" />
                <span>Upload</span>
              </button>
            </div>
          </div>
        ) : (
          <div
            role="button"
            tabIndex={0}
            aria-label="Drop an Excel or CSV file here, or press Enter to browse"
            onClick={() => inputRef.current?.click()}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                inputRef.current?.click();
              }
            }}
            onDragOver={handleDragOver}
            onDragLeave={handleDragLeave}
            onDrop={handleDrop}
            className={`group rounded-xl border-2 border-dashed px-8 py-14 text-center transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#15803d] focus-visible:ring-offset-2 ${
              isDragging
                ? 'border-[#15803d] bg-[#ecfdf5]'
                : 'border-[#cbd5e1] bg-white hover:border-[#15803d]/60 hover:bg-[#f8fafc]'
            }`}
          >
            <div className="mx-auto mb-4 flex h-12 w-12 items-center justify-center rounded-xl bg-[#ecfdf5] text-[#15803d] border border-[#bbf7d0]">
              {isDragging ? (
                <FileSpreadsheet className="h-6 w-6" />
              ) : (
                <Upload className="h-6 w-6" />
              )}
            </div>

            <p className="text-lg font-semibold text-[#0f172a]">
              {isDragging ? 'Release to select file' : 'Import .xlsx, .xls, or .csv'}
            </p>
            <p className="mt-1.5 text-xs text-[#64748b]">
              Choose a file to review its name and size, then click <strong className="text-[#0f172a]">Upload</strong> to process.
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
          </div>
        )}

        {activeError && (
          <div
            role="alert"
            className="mt-4 flex items-start gap-2.5 rounded-lg border border-[#fecaca] bg-[#fef2f2] px-4 py-3 text-sm text-[#991b1b]"
          >
            <AlertCircle className="h-4 w-4 mt-0.5 shrink-0 text-[#dc2626]" />
            <span>{activeError}</span>
          </div>
        )}
      </div>
    </main>
  );
};
