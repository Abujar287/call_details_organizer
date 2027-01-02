import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  FileSpreadsheet,
  FolderOpen,
  Upload,
  X,
} from 'lucide-react';
import type { ParseProgress, ReferenceFilesMetaMap, StagedImportFile } from '../types/schema';
import {
  createReferenceRoleRecord,
  type ExtraRequiredRole,
} from '../utils/customerMappingConstants';
import { formatProgressPct } from '../utils/formatters';
import {
  ExtraRequiredFilesSection,
  type ExtraRequiredProgressLike,
} from './RequiredFilesTables';
import type { OrganizerFolderScanStatus } from './OrganizerWorkspace';

const VALID_SPREADSHEET_RE = /\.(xlsx|xls|csv)$/i;

interface DropzoneViewProps {
  onFileSelected: (file: File) => void;
  onSelectRequiredDataFolder?: (files: FileList | File[]) => void;
  pendingRequiredFiles?: Partial<Record<ExtraRequiredRole, StagedImportFile>>;
  pendingCallDetailsFiles?: StagedImportFile[];
  onRemoveStagedFile?: (id: string) => void;
  onStageFiles?: (
    files: FileList | File[],
    opts?: { referenceOnly?: boolean; mainOnly?: boolean }
  ) => void;
  onUploadStagedFiles?: () => void;
  onClearStagedFiles?: () => void;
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

const EMPTY_REF_FILES: ReferenceFilesMetaMap = createReferenceRoleRecord(null);

export const DropzoneView: React.FC<DropzoneViewProps> = ({
  onFileSelected,
  onSelectRequiredDataFolder,
  pendingRequiredFiles = {},
  pendingCallDetailsFiles = [],
  onRemoveStagedFile,
  onStageFiles,
  onUploadStagedFiles,
  onClearStagedFiles,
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
  const [localSelectedFile, setLocalSelectedFile] = useState<File | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);

  const isDirectoryPickerSupported = useMemo(() => {
    if (typeof document === 'undefined') return false;
    const probe = document.createElement('input');
    return 'webkitdirectory' in probe;
  }, []);

  const stagedMainFile = pendingCallDetailsFiles[0]?.file ?? null;
  const pendingRequiredCount = useMemo(
    () => Object.values(pendingRequiredFiles).filter(Boolean).length,
    [pendingRequiredFiles]
  );

  const effectiveMainFile = stagedMainFile ?? localSelectedFile;
  const hasStagedRefFiles = pendingRequiredCount > 0;
  const totalPendingCount = pendingRequiredCount + pendingCallDetailsFiles.length;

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
    if (onStageFiles) {
      onStageFiles([valid[0]], { mainOnly: true });
    } else {
      setLocalSelectedFile(valid[0]);
    }
  };

  const handleUploadClick = () => {
    if (isParsing || (!effectiveMainFile && !hasStagedRefFiles)) return;
    setLocalError(null);
    if (onUploadStagedFiles && (stagedMainFile || hasStagedRefFiles)) {
      if (!stagedMainFile && localSelectedFile && onStageFiles) {
        onStageFiles([localSelectedFile], { mainOnly: true });
      }
      setLocalSelectedFile(null);
      onUploadStagedFiles();
      return;
    }
    const fileToUpload = localSelectedFile;
    if (!fileToUpload) return;
    setLocalSelectedFile(null);
    onFileSelected(fileToUpload);
  };

  const handleClearClick = () => {
    setLocalSelectedFile(null);
    setLocalError(null);
    onClearStagedFiles?.();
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
    if (files.length > 0 && !isParsing) {
      setLocalError(null);
      if (onSelectRequiredDataFolder) {
        onSelectRequiredDataFolder(files);
      } else if (onStageFiles) {
        onStageFiles(files, { referenceOnly: true });
      }
    }
  };

  const activeError = localError || error;
  const hasAnyRefState = Boolean(
    extraFolderStatus ||
      extraFolderName ||
      hasStagedRefFiles ||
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

  const hasAnyPending = Boolean(effectiveMainFile) || hasStagedRefFiles;
  const canUpload = hasAnyPending && !isParsing;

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

      <div className="w-full flex flex-wrap items-center justify-between gap-2">
        <div className="flex flex-wrap items-center gap-2 min-w-0">
          <button
            type="button"
            disabled={isParsing}
            onClick={() =>
              isDirectoryPickerSupported
                ? folderInputRef.current?.click()
                : folderFallbackRef.current?.click()
            }
            title="Select Required Data Folder to auto-detect Main Cohort, All City Cohort, Metabase DND List, KAM Tagged Customer List, Manual Exclude List, and Only Telesales & KAM Order"
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
          >
            <FolderOpen className="h-3.5 w-3.5" />
            <span>Required Data Folder</span>
          </button>

          <button
            type="button"
            disabled={isParsing}
            onClick={() => inputRef.current?.click()}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-50"
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d]" />
            <span>Choose File</span>
          </button>

          {effectiveMainFile && !isParsing && (
            <span
              className="text-xs font-mono text-[#475569] truncate max-w-[280px]"
              title={effectiveMainFile.name}
            >
              {effectiveMainFile.name}
            </span>
          )}
        </div>

        <div className="flex items-center gap-2 ml-auto shrink-0">
          <button
            type="button"
            disabled={!canUpload}
            onClick={handleUploadClick}
            title={
              canUpload
                ? 'Upload each section\'s pending items to its matching destination'
                : 'Select a Required Data Folder or Call Details file before clicking Upload'
            }
            className="inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors whitespace-nowrap shrink-0 cursor-pointer disabled:opacity-40 disabled:cursor-not-allowed shadow-xs"
          >
            <Upload className="h-3.5 w-3.5" />
            <span>
              {totalPendingCount > 0 ? `Upload (${totalPendingCount})` : 'Upload'}
            </span>
          </button>

          {hasAnyPending && !isParsing && (
            <button
              type="button"
              onClick={handleClearClick}
              title="Clear selected file and pending folder selection"
              className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#fef2f2] hover:border-[#fecaca] hover:text-[#dc2626] text-[#475569] transition-colors whitespace-nowrap shrink-0 cursor-pointer"
            >
              <X className="h-3.5 w-3.5" />
              <span>Clear</span>
            </button>
          )}
        </div>
      </div>

      {isParsing && (
        <div className="max-w-md rounded-xl border border-[#cbd5e1] bg-white px-4 py-3">
          <div className="flex items-center justify-between gap-3 text-xs mb-1.5">
            <span className="font-semibold text-[#0f172a] truncate">
              {progress?.phase || 'Reading…'}
            </span>
            <span className="font-mono tabular-nums text-[#15803d] whitespace-nowrap shrink-0">
              {progress
                ? `${progress.rowsLoaded.toLocaleString()} rows${
                    progress.percent !== undefined
                      ? ` · ${formatProgressPct(progress.percent)}`
                      : ''
                  }`
                : 'Starting…'}
            </span>
          </div>
          <div className="h-2 w-full rounded-full bg-[#e2e8f0] overflow-hidden">
            <div
              className="h-full bg-[#15803d] transition-all duration-150"
              style={{
                width:
                  progress?.percent !== undefined
                    ? `${Math.max(4, progress.percent)}%`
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
          pendingReferenceFiles={pendingRequiredFiles}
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

      {pendingCallDetailsFiles.length > 0 && (
        <section className="w-full rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
          <div className="flex items-center justify-between gap-2 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
            <div className="flex items-center gap-2 min-w-0">
              <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
              <h3 className="text-xs sm:text-sm font-semibold text-[#0f172a] whitespace-nowrap">
                Call Details
              </h3>
              <span className="text-xs font-numeric tabular-nums text-[#64748b] whitespace-nowrap">
                · {pendingCallDetailsFiles.length} pending
              </span>
            </div>
          </div>
          <div className="divide-y divide-[#f1f5f9]">
            {pendingCallDetailsFiles.map((item) => (
              <div key={item.id} className="flex items-center justify-between gap-3 px-4 py-2.5 text-xs">
                <div className="flex items-center gap-2 min-w-0">
                  <FileSpreadsheet className="h-4 w-4 text-[#15803d] shrink-0" />
                  <span className="font-medium text-[#0f172a] truncate" title={item.relativePath}>
                    {item.file.name}
                  </span>
                  <span className="inline-flex items-center rounded bg-[#fffbeb] border border-[#fde68a] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400e]">
                    Pending
                  </span>
                </div>
                {onRemoveStagedFile && (
                  <button
                    type="button"
                    onClick={() => onRemoveStagedFile(item.id)}
                    aria-label={`Remove ${item.file.name}`}
                    className="rounded p-1 text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] cursor-pointer shrink-0"
                  >
                    <X className="h-3.5 w-3.5" />
                  </button>
                )}
              </div>
            ))}
          </div>
        </section>
      )}
    </main>
  );
};
