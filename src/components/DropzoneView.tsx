import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  FileSpreadsheet,
  FolderOpen,
  Upload,
} from 'lucide-react';
import { ParseProgress, ReferenceFilesMetaMap } from '../types/schema';
import type { ExtraRequiredRole } from '../utils/customerMappingConstants';
import {
  ExtraRequiredFilesSection,
  type ExtraRequiredProgressLike,
} from './RequiredFilesTables';
import type { OrganizerFolderScanStatus } from './OrganizerWorkspace';

const VALID_SPREADSHEET_RE = /\.(xlsx|xls|csv)$/i;

interface DropzoneViewProps {
  onFileSelected: (file: File) => void;
  onSelectRequiredDataFolder?: (files: FileList | File[]) => void;
  isParsing: boolean;
  progress: ParseProgress | null;
  error: string | null;
  referenceFiles?: ReferenceFilesMetaMap;
  referenceLoading?: Partial<Record<ExtraRequiredRole, boolean>>;
  referenceProgress?: Partial<Record<ExtraRequiredRole, ExtraRequiredProgressLike | null>>;
  referenceErrors?: Partial<Record<ExtraRequiredRole, string | null>>;
  extraFolderName?: string | null;
  extraFolderPaths?: Partial<Record<ExtraRequiredRole, string>>;
  extraFolderStatus?: OrganizerFolderScanStatus | null;
  allCityColdFixed?: boolean;
  onToggleAllCityColdFixed?: (fixed: boolean) => void;
}

const EMPTY_REF_FILES: ReferenceFilesMetaMap = {
  ordered: null,
  mainCohort: null,
  allCityCold: null,
  metabaseDnd: null,
  kamTagged: null,
  manualExclude: null,
};

export const DropzoneView: React.FC<DropzoneViewProps> = ({
  onFileSelected,
  onSelectRequiredDataFolder,
  isParsing,
  progress,
  error,
  referenceFiles = EMPTY_REF_FILES,
  referenceLoading = {},
  referenceProgress = {},
  referenceErrors = {},
  extraFolderName = null,
  extraFolderPaths,
  extraFolderStatus = null,
  allCityColdFixed = true,
  onToggleAllCityColdFixed,
}) => {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const folderInputRef = useRef<HTMLInputElement | null>(null);
  const folderFallbackRef = useRef<HTMLInputElement | null>(null);
  const [selectedFile, setSelectedFile] = useState<File | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);

  const isDirectoryPickerSupported = useMemo(() => {
    if (typeof document === 'undefined') return false;
    const probe = document.createElement('input');
    return 'webkitdirectory' in probe;
  }, []);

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

  const handleFolderInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files ?? []);
    e.target.value = '';
    if (files.length > 0 && onSelectRequiredDataFolder) {
      setLocalError(null);
      onSelectRequiredDataFolder(files);
    }
  };

  const activeError = localError || error;
  const hasAnyRefState = Boolean(
    extraFolderStatus ||
      extraFolderName ||
      referenceFiles.mainCohort ||
      referenceFiles.allCityCold ||
      referenceFiles.metabaseDnd ||
      referenceFiles.kamTagged ||
      referenceFiles.manualExclude ||
      referenceLoading.mainCohort ||
      referenceLoading.allCityCold ||
      referenceLoading.metabaseDnd ||
      referenceLoading.kamTagged ||
      referenceLoading.manualExclude
  );

  return (
    <main className="flex-1 w-full flex flex-col px-6 py-5 space-y-4 bg-[#f6f8fa] overflow-auto">
      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xls,.csv"
        onChange={handleInputChange}
        className="hidden"
      />
      <input
        ref={folderInputRef}
        type="file"
        multiple
        {...({ webkitdirectory: '', directory: '' } as React.InputHTMLAttributes<HTMLInputElement>)}
        onChange={handleFolderInputChange}
        className="hidden"
      />
      <input
        ref={folderFallbackRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        onChange={handleFolderInputChange}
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
          onClick={() =>
            isDirectoryPickerSupported
              ? folderInputRef.current?.click()
              : folderFallbackRef.current?.click()
          }
          title="Select Required Data Folder to auto-detect Main Cohort, All City Cohort, Metabase DND List, KAM Tagged Customer List, and Manual Exclude List"
          className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
        >
          <FolderOpen className="h-3.5 w-3.5" />
          <span>Required Data Folder</span>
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
          <span
            className="text-xs font-mono text-[#475569] truncate max-w-[260px]"
            title={selectedFile.name}
          >
            {selectedFile.name}
          </span>
        )}
      </div>

      {isParsing && (
        <div className="max-w-md rounded-xl border border-[#cbd5e1] bg-white px-4 py-3">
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
          className="max-w-xl flex items-start gap-2.5 rounded-lg border border-[#fecaca] bg-[#fef2f2] px-4 py-3 text-sm text-[#991b1b]"
        >
          <AlertCircle className="h-4 w-4 mt-0.5 shrink-0 text-[#dc2626]" />
          <span>{activeError}</span>
        </div>
      )}

      {extraFolderStatus && (
        <div
          role={extraFolderStatus.kind === 'error' ? 'alert' : 'status'}
          className={`flex items-start gap-2 rounded-lg border px-3.5 py-2.5 text-xs ${
            extraFolderStatus.kind === 'success'
              ? 'border-[#bbf7d0] bg-[#f0fdf4] text-[#14532d]'
              : extraFolderStatus.kind === 'warning'
                ? 'border-[#fde68a] bg-[#fffbeb] text-[#92400e]'
                : 'border-[#fecaca] bg-[#fef2f2] text-[#991b1b]'
          }`}
        >
          {extraFolderStatus.kind === 'success' ? (
            <CheckCircle2 className="h-4 w-4 shrink-0 mt-0.5 text-[#15803d]" />
          ) : (
            <AlertTriangle
              className={`h-4 w-4 shrink-0 mt-0.5 ${
                extraFolderStatus.kind === 'error' ? 'text-[#dc2626]' : 'text-[#d97706]'
              }`}
            />
          )}
          <span className="leading-[1.45]">{extraFolderStatus.message}</span>
        </div>
      )}

      {hasAnyRefState && (
        <ExtraRequiredFilesSection
          title="Required Data Folder"
          folderName={extraFolderName}
          showAllSlots
          referenceFiles={referenceFiles}
          referenceLoading={referenceLoading}
          referenceProgress={referenceProgress}
          referenceErrors={referenceErrors}
          extraFolderPaths={extraFolderPaths}
          headerRight={
            onToggleAllCityColdFixed ? (
              <label className="inline-flex items-center gap-1.5 text-xs text-[#334155] cursor-pointer select-none whitespace-nowrap">
                <input
                  type="checkbox"
                  checked={allCityColdFixed}
                  onChange={(e) => onToggleAllCityColdFixed(e.target.checked)}
                  className="h-3.5 w-3.5 accent-[#15803d]"
                />
                Keep All City Cohort fixed
              </label>
            ) : undefined
          }
        />
      )}
    </main>
  );
};
