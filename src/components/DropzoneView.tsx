import React, { useRef, useState } from 'react';
import { AlertCircle, FileSpreadsheet, FolderOpen, Upload } from 'lucide-react';
import { ParseProgress } from '../types/schema';

const VALID_SPREADSHEET_RE = /\.(xlsx|xls|csv)$/i;

interface DropzoneViewProps {
  onFileSelected: (file: File) => void;
  onSelectExtraRequiredFiles?: (files: FileList | File[]) => void;
  isParsing: boolean;
  progress: ParseProgress | null;
  error: string | null;
}

export const DropzoneView: React.FC<DropzoneViewProps> = ({
  onFileSelected,
  onSelectExtraRequiredFiles,
  isParsing,
  progress,
  error,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const extraInputRef = useRef<HTMLInputElement | null>(null);
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);

  const handleChooseFiles = (incoming: File[]) => {
    if (isParsing || incoming.length === 0) return;

    const valid = incoming.filter(
      (f) => !f.name.startsWith('~$') && VALID_SPREADSHEET_RE.test(f.name)
    );

    if (valid.length === 0) {
      setLocalError('Please choose a valid XLSX, XLS, or CSV file.');
      return;
    }

    setLocalError(null);
    setSelectedFile(valid[0]);
  };

  const handleUploadClick = () => {
    if (isParsing || !selectedFile) return;
    setLocalError(null);
    const fileToUpload = selectedFile;
    setSelectedFile(null);
    onFileSelected(fileToUpload);
  };

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length > 0 && !isParsing) {
      handleChooseFiles(files);
    }
  };

  const handleExtraInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length > 0 && onSelectExtraRequiredFiles) {
      setLocalError(null);
      onSelectExtraRequiredFiles(files);
    }
  };

  const activeError = localError || error;

  return (
    <main className="flex-1 w-full flex flex-col px-6 py-5 bg-[#f6f8fa]">
      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleInputChange}
        className="hidden"
      />
      <input
        ref={extraInputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        onChange={handleExtraInputChange}
        className="hidden"
      />

      <div className="flex flex-wrap items-center gap-2">
        <button
          type="button"
          disabled={isParsing}
          onClick={() => inputRef.current?.click()}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
        >
          <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d]" />
          <span>Choose file</span>
        </button>

        <button
          type="button"
          disabled={isParsing}
          onClick={() => extraInputRef.current?.click()}
          className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
        >
          <FolderOpen className="h-3.5 w-3.5" />
          <span>Extra required file</span>
        </button>

        <button
          type="button"
          disabled={isParsing || !selectedFile}
          onClick={handleUploadClick}
          className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed shadow-xs"
        >
          <Upload className="h-3.5 w-3.5" />
          <span>Upload</span>
        </button>

        {selectedFile && !isParsing && (
          <span className="text-xs font-mono text-[#475569] truncate max-w-[260px]" title={selectedFile.name}>
            {selectedFile.name}
          </span>
        )}
      </div>

      {isParsing && (
        <div className="mt-4 max-w-md rounded-xl border border-[#cbd5e1] bg-white px-4 py-3">
          <div className="flex items-center justify-between text-xs mb-1.5">
            <span className="font-semibold text-[#0f172a]">
              {progress?.phase || 'Reading…'}
            </span>
            <span className="font-mono tabular-nums text-[#15803d]">
              {progress ? `${progress.rowsLoaded.toLocaleString()} rows` : 'Starting…'}
            </span>
          </div>
          <div className="h-2 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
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
      )}

      {activeError && (
        <div
          role="alert"
          className="mt-4 max-w-xl flex items-start gap-2.5 rounded-lg border border-[#fecaca] bg-[#fef2f2] px-4 py-3 text-sm text-[#991b1b]"
        >
          <AlertCircle className="h-4 w-4 mt-0.5 shrink-0 text-[#dc2626]" />
          <span>{activeError}</span>
        </div>
      )}
    </main>
  );
};
