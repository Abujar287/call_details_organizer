import React, { useState } from 'react';
import {
  Upload,
  FolderOpen,
  FileSpreadsheet,
  AlertTriangle,
  CheckCircle2,
  X,
  Eye,
  Loader2,
} from 'lucide-react';
import type {
  ParseProgress,
  ReferenceFilesMetaMap,
  StagedImportFile,
} from '../types/schema';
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
  rawReferenceFiles?: Partial<Record<ExtraRequiredRole, File>>;
  extraFolderStatus?: OrganizerFolderScanStatus | null;
  allCityColdFixed?: boolean;
  onToggleAllCityColdFixed?: (fixed: boolean) => void;
  onPreviewFile?: (file: File, title: string, roleLabel?: string) => void;
  uploadLocked?: boolean;
}

const EMPTY_REF_FILES: ReferenceFilesMetaMap = {
  ordered: null,
  mainCohort: null,
  allCityCold: null,
  metabaseDnd: null,
  kamTagged: null,
  manualExclude: null,
  only_telesales_and_kam_order: null,
};

export const DropzoneView: React.FC<DropzoneViewProps> = ({
  onFileSelected,
  onSelectRequiredDataFolder,
  pendingRequiredFiles = {},
  pendingCallDetailsFiles = [],
  onRemoveStagedFile,
  onStageFiles,
  onUploadStagedFiles,
  isParsing,
  progress,
  error,
  referenceFiles = EMPTY_REF_FILES,
  referenceLoading = {},
  referenceProgress = {},
  referenceErrors = {},
  extraFolderName,
  extraFolderPaths = {},
  rawReferenceFiles = {},
  extraFolderStatus,
  allCityColdFixed = false,
  onToggleAllCityColdFixed,
  onPreviewFile,
  uploadLocked = false,
}) => {
  const [isDragging, setIsDragging] = useState(false);

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(true);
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

    const droppedFiles = Array.from(e.dataTransfer.files || []).filter((f) =>
      VALID_SPREADSHEET_RE.test(f.name)
    );
    if (droppedFiles.length === 0) return;

    if (onStageFiles) {
      onStageFiles(droppedFiles, { mainOnly: true });
    } else if (droppedFiles[0]) {
      onFileSelected(droppedFiles[0]);
    }
  };

  const handleFileInputChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []).filter((f) =>
      VALID_SPREADSHEET_RE.test(f.name)
    );
    e.target.value = '';
    if (files.length === 0) return;

    if (onStageFiles) {
      onStageFiles(files, { mainOnly: true });
    } else if (files[0]) {
      onFileSelected(files[0]);
    }
  };

  const handleFolderInput = (e: React.ChangeEvent<HTMLInputElement>) => {
    const files = Array.from(e.target.files || []);
    e.target.value = '';
    if (files.length === 0) return;
    if (onSelectRequiredDataFolder) {
      onSelectRequiredDataFolder(files);
    } else if (onStageFiles) {
      onStageFiles(files);
    }
  };

  const pendingRequiredCount = Object.keys(pendingRequiredFiles).length;
  const totalPendingCount = pendingCallDetailsFiles.length + pendingRequiredCount;
  const hasStaged = totalPendingCount > 0;

  return (
    <main
      className={`w-full px-4 py-3 space-y-3 animate-fadeIn transition-colors ${
        isDragging ? 'bg-[#ecfdf5]/40 ring-2 ring-inset ring-[#15803d]/40' : ''
      }`}
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      {/* Hidden inputs for Required Data Folder and Select File */}
      <input
        id="dropzone-required-folder-input"
        type="file"
        disabled={uploadLocked || isParsing}
        {...({ webkitdirectory: '', directory: '' } as any)}
        onChange={handleFolderInput}
        className="hidden"
      />
      <input
        id="dropzone-select-file-input"
        type="file"
        accept=".csv,.xlsx,.xls"
        multiple
        disabled={uploadLocked || isParsing}
        onChange={handleFileInputChange}
        className="hidden"
      />

      {/* Single Horizontal Upload Bar — Left: Required Data Folder + Select File | Right: Upload */}
      <div className="relative flex flex-wrap items-center justify-between gap-2 rounded-lg">
        {uploadLocked && (
          <div
            aria-hidden="true"
            className="absolute -inset-1 z-20 rounded-lg bg-white/65 backdrop-blur-[1px] cursor-not-allowed pointer-events-auto"
          />
        )}
        <div
          className={`flex items-center gap-2 shrink-0 ${
            uploadLocked ? 'opacity-45 pointer-events-none select-none' : ''
          }`}
        >
          <label
            htmlFor={uploadLocked ? undefined : 'dropzone-required-folder-input'}
            aria-disabled={uploadLocked || isParsing}
            title={
              uploadLocked
                ? 'Upload completed — click Clear All to upload new files'
                : 'Select Required Data Folder to auto-detect Main Cohort, All City Cohort, Metabase DND List, KAM Tagged Customer List, Manual Exclude List, and Only Telesales & KAM Order'
            }
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg bg-[#0f172a] hover:bg-[#1e293b] text-white whitespace-nowrap shrink-0 transition-colors ${
              uploadLocked || isParsing
                ? 'opacity-40 pointer-events-none cursor-not-allowed'
                : 'cursor-pointer'
            }`}
          >
            <FolderOpen className="h-3.5 w-3.5" />
            <span>Required Data Folder</span>
          </label>

          <label
            htmlFor={uploadLocked ? undefined : 'dropzone-select-file-input'}
            aria-disabled={uploadLocked || isParsing}
            title={
              uploadLocked
                ? 'Upload completed — click Clear All to upload new files'
                : 'Select individual CSV or Excel files into Call Details'
            }
            className={`inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold rounded-lg border border-[#cbd5e1] bg-white hover:bg-[#f1f5f9] text-[#0f172a] whitespace-nowrap shrink-0 transition-colors ${
              uploadLocked || isParsing
                ? 'opacity-40 pointer-events-none cursor-not-allowed'
                : 'cursor-pointer'
            }`}
          >
            <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d]" />
            <span>Select File</span>
          </label>
        </div>

        <div
          className={`flex items-center gap-2 ml-auto shrink-0 ${
            uploadLocked ? 'opacity-45 pointer-events-none select-none' : ''
          }`}
        >
          <button
            type="button"
            disabled={uploadLocked || !hasStaged || isParsing}
            onClick={() => {
              if (uploadLocked) return;
              onUploadStagedFiles?.();
            }}
            title={
              uploadLocked
                ? 'Upload completed — click Clear All to upload new files'
                : "Upload each section's pending items to its matching destination"
            }
            className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white cursor-pointer whitespace-nowrap transition-colors disabled:opacity-40 disabled:cursor-not-allowed shadow-xs ${
              !uploadLocked && hasStaged && !isParsing ? 'ring-2 ring-[#15803d]/25' : ''
            }`}
          >
            <Upload className="h-3.5 w-3.5" />
            <span>{totalPendingCount > 0 ? `Upload (${totalPendingCount})` : 'Upload'}</span>
          </button>
        </div>
      </div>

      {isParsing && (
        <div className="w-full rounded-xl border border-[#bbf7d0] bg-[#f0fdf4] p-4 flex items-center gap-3 text-xs text-[#14532d]">
          <Loader2 className="h-4 w-4 animate-spin text-[#15803d] shrink-0" />
          <div className="min-w-0 flex-1">
            <div className="flex items-center justify-between gap-2 font-semibold">
              <span className="truncate">{progress?.phase || 'Parsing file…'}</span>
              {progress?.rowsLoaded ? (
                <span className="font-mono tabular-nums shrink-0">
                  {progress.rowsLoaded.toLocaleString()} rows
                </span>
              ) : null}
            </div>
            {progress?.percent !== undefined && (
              <div className="mt-1.5 h-1.5 w-full rounded-full bg-[#dcfce7] overflow-hidden">
                <div
                  className="h-full bg-[#15803d] transition-all duration-150"
                  style={{ width: `${Math.min(100, Math.max(4, progress.percent))}%` }}
                />
              </div>
            )}
          </div>
        </div>
      )}

      {error && (
        <div
          role="alert"
          className="w-full rounded-xl border border-[#fecaca] bg-[#fef2f2] p-3.5 text-xs text-[#7f1d1d] flex items-start gap-2.5"
        >
          <AlertTriangle className="h-4 w-4 text-[#dc2626] shrink-0 mt-0.5" />
          <span className="leading-[1.45]">{error}</span>
        </div>
      )}

      {extraFolderStatus && (
        <div
          role={extraFolderStatus.kind === 'error' ? 'alert' : 'status'}
          className={`w-full rounded-lg border px-3.5 py-2.5 text-xs flex items-start gap-2 ${
            extraFolderStatus.kind === 'success'
              ? 'bg-[#f0fdf4] border-[#bbf7d0] text-[#14532d]'
              : extraFolderStatus.kind === 'error'
                ? 'bg-[#fef2f2] border-[#fecaca] text-[#991b1b]'
                : 'bg-[#fffbeb] border-[#fde68a] text-[#92400e]'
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

      {Object.keys(pendingRequiredFiles).length > 0 ||
      Object.keys(referenceFiles).some((k) => {
        const role = k as ExtraRequiredRole;
        return Boolean(referenceFiles[role] || referenceLoading[role] || referenceErrors[role]);
      }) ? (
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
          rawReferenceFiles={rawReferenceFiles}
          onPreviewFile={onPreviewFile}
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
      ) : (
        <section className="w-full rounded-lg border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
          <div className="flex flex-wrap items-center justify-between gap-2 px-3 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
            <div className="flex items-center gap-1.5 min-w-0">
              <FolderOpen className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
              <h3 className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
                Required Data Folder
              </h3>
            </div>
            {onToggleAllCityColdFixed && (
              <label className="inline-flex items-center gap-1.5 text-[11px] text-[#334155] cursor-pointer select-none whitespace-nowrap">
                <input
                  type="checkbox"
                  checked={allCityColdFixed}
                  onChange={(e) => onToggleAllCityColdFixed(e.target.checked)}
                  className="h-3.5 w-3.5 accent-[#15803d]"
                />
                Keep All City Cohort fixed
              </label>
            )}
          </div>
          <div className="py-3 px-3 text-center text-xs text-[#64748b]">
            No folder uploaded yet. Select <span className="font-semibold text-[#334155]">Required Data Folder</span> and click <span className="font-semibold text-[#334155]">Upload</span> to display matched files.
          </div>
        </section>
      )}

      {/* Call Details Section */}
      <section className="w-full rounded-lg border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
        <div className="flex items-center justify-between gap-2 px-3 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
          <div className="flex items-center gap-1.5 min-w-0">
            <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
            <h3 className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
              Call Details
            </h3>
            {pendingCallDetailsFiles.length > 0 && (
              <span className="text-[11px] font-numeric tabular-nums text-[#64748b] whitespace-nowrap">
                · {pendingCallDetailsFiles.length} pending
              </span>
            )}
          </div>
        </div>
        {pendingCallDetailsFiles.length === 0 ? (
          <div className="py-3 px-3 text-center text-xs text-[#64748b]">
            No file selected yet. Use <span className="font-semibold text-[#334155]">Select File</span> or drag and drop Excel (.xlsx, .xls) or CSV files here.
          </div>
        ) : (
          <div className="divide-y divide-[#f1f5f9]">
            {pendingCallDetailsFiles.map((item) => (
              <div key={item.id} className="flex items-center justify-between gap-2 px-3 py-1.5 text-xs hover:bg-[#f8fafc]">
                <div className="flex items-center gap-1.5 min-w-0">
                  <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
                  <span className="font-medium text-[#0f172a] truncate" title={item.relativePath}>
                    {item.file.name}
                  </span>
                  <span className="inline-flex items-center rounded bg-[#fffbeb] border border-[#fde68a] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400e] shrink-0">
                    Pending
                  </span>
                </div>
                <div className="flex items-center gap-1.5 shrink-0">
                  {onPreviewFile && (
                    <button
                      type="button"
                      onClick={() => onPreviewFile(item.file, item.file.name, 'Call Details')}
                      className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                      title={`Preview ${item.file.name}`}
                    >
                      <Eye className="h-3 w-3" />
                      <span>Preview</span>
                    </button>
                  )}
                  {onRemoveStagedFile && (
                    <button
                      type="button"
                      onClick={() => onRemoveStagedFile(item.id)}
                      aria-label={`Remove ${item.file.name}`}
                      className="rounded p-0.5 text-[#64748b] hover:bg-[#fef2f2] hover:text-[#dc2626] cursor-pointer shrink-0"
                    >
                      <X className="h-3.5 w-3.5" />
                    </button>
                  )}
                </div>
              </div>
            ))}
          </div>
        )}
      </section>
    </main>
  );
};
