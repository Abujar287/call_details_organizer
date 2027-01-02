import React, { useState } from 'react';
import {
  Upload,
  FolderOpen,
  FileSpreadsheet,
  AlertTriangle,
  CheckCircle2,
  Clock,
  ArrowRight,
  Sparkles,
  Trash2,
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
import { formatBytes } from '../utils/formatters';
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
  onClearStagedFiles,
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
      onStageFiles(droppedFiles);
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
      onStageFiles(files);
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

  const hasAnyRefState =
    Object.keys(referenceFiles).some((k) => referenceFiles[k as ExtraRequiredRole] !== null) ||
    Object.keys(pendingRequiredFiles).length > 0 ||
    Boolean(extraFolderName) ||
    Boolean(extraFolderStatus);

  const hasStaged = pendingCallDetailsFiles.length > 0 || Object.keys(pendingRequiredFiles).length > 0;

  return (
    <main
      className="max-w-4xl mx-auto px-4 py-8 flex flex-col items-center justify-center min-h-[80vh] animate-fadeIn"
      onDragOver={handleDragOver}
      onDragLeave={handleDragLeave}
      onDrop={handleDrop}
    >
      <div className="w-full text-center mb-8">
        <div className="inline-flex items-center justify-center w-14 h-14 rounded-2xl bg-[#ecfdf5] border border-[#bbf7d0] text-[#15803d] mb-4 shadow-xs">
          <FileSpreadsheet className="h-7 w-7" />
        </div>
        <h1 className="text-xl sm:text-2xl font-bold text-[#0f172a] tracking-tight mb-2">
          Call Details & Data Organizer
        </h1>
        <p className="text-xs sm:text-sm text-[#475569] max-w-xl mx-auto">
          Import Call Details, Telesales Orders, and reference data folders to automatically combine, validate, and export organized reports.
        </p>
      </div>

      <div
        className={`w-full rounded-2xl border-2 border-dashed p-8 text-center transition-all duration-200 bg-white shadow-sm mb-6 ${
          isDragging
            ? 'border-[#15803d] bg-[#ecfdf5]/50 scale-[1.01]'
            : 'border-[#cbd5e1] hover:border-[#15803d]/50'
        }`}
      >
        <Upload className="h-10 w-10 text-[#15803d] mx-auto mb-3" />
        <h3 className="text-sm font-semibold text-[#0f172a] mb-1">
          Drag &amp; drop your Excel (.xlsx, .xls) or CSV files here
        </h3>
        <p className="text-xs text-[#64748b] mb-6">
          Supports Call Details files, Telesales orders, or complete folder structures
        </p>

        <div className="flex flex-wrap items-center justify-center gap-3">
          <label className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-[#15803d] text-white text-xs font-semibold shadow-sm hover:bg-[#166534] transition-colors cursor-pointer">
            <FileSpreadsheet className="h-4 w-4" />
            <span>Select Files</span>
            <input
              type="file"
              accept=".csv,.xlsx,.xls"
              multiple
              onChange={handleFileInputChange}
              className="hidden"
            />
          </label>

          <label className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-white text-[#334155] border border-[#cbd5e1] text-xs font-semibold shadow-xs hover:bg-[#f8fafc] transition-colors cursor-pointer">
            <FolderOpen className="h-4 w-4 text-[#15803d]" />
            <span>Select Data Folder</span>
            <input
              type="file"
              {...({ webkitdirectory: '', directory: '' } as any)}
              onChange={handleFolderInput}
              className="hidden"
            />
          </label>

          {hasStaged && (
            <button
              type="button"
              onClick={onUploadStagedFiles}
              className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-[#0369a1] text-white text-xs font-semibold shadow-sm hover:bg-[#0284c7] transition-colors cursor-pointer animate-pulse"
            >
              <ArrowRight className="h-4 w-4" />
              <span>Upload Staged Files</span>
            </button>
          )}

          {hasStaged && onClearStagedFiles && (
            <button
              type="button"
              onClick={onClearStagedFiles}
              className="inline-flex items-center gap-1.5 px-3 py-2.5 rounded-xl bg-[#fef2f2] text-[#dc2626] border border-[#fecaca] text-xs font-semibold hover:bg-[#fee2e2] transition-colors cursor-pointer"
              title="Clear staged files"
            >
              <Trash2 className="h-4 w-4" />
              <span>Clear</span>
            </button>
          )}
        </div>
      </div>

      {isParsing && (
        <div className="w-full mb-6 rounded-xl border border-[#bbf7d0] bg-[#f0fdf4] p-4 flex items-center gap-3 text-xs text-[#14532d]">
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
          className="w-full mb-6 rounded-xl border border-[#fecaca] bg-[#fef2f2] p-3.5 text-xs text-[#7f1d1d] flex items-start gap-2.5"
        >
          <AlertTriangle className="h-4 w-4 text-[#dc2626] shrink-0 mt-0.5" />
          <span className="leading-[1.45]">{error}</span>
        </div>
      )}

      {extraFolderStatus && (
        <div
          className={`w-full mb-6 rounded-xl border p-3.5 text-xs flex items-start gap-2.5 ${
            extraFolderStatus.kind === 'success'
              ? 'bg-[#f0fdf4] border-[#bbf7d0] text-[#14532d]'
              : extraFolderStatus.kind === 'error'
                ? 'bg-[#fef2f2] border-[#fecaca] text-[#7f1d1d]'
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
      )}

      {pendingCallDetailsFiles.length > 0 && (
        <section className="w-full mt-6 rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
          <div className="flex items-center justify-between gap-2 px-4 py-2.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
            <div className="flex items-center gap-2 min-w-0">
              <FileSpreadsheet className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
              <h3 className="text-xs sm:text-sm font-semibold text-[#0f172a] whitespace-nowrap">
                Call Details (Pending Upload)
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
                  <span className="font-medium text-[#0f172a] truncate max-w-[360px]" title={item.relativePath}>
                    {item.file.name}
                  </span>
                  <span className="inline-flex items-center rounded bg-[#fffbeb] border border-[#fde68a] px-1.5 py-0.5 text-[10px] font-semibold text-[#92400e]">
                    Pending
                  </span>
                </div>
                <div className="flex items-center gap-2">
                  {onPreviewFile && (
                    <button
                      type="button"
                      onClick={() => onPreviewFile(item.file, item.file.name, 'Call Details')}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors"
                      title={`Preview ${item.file.name}`}
                    >
                      <Eye className="h-3.5 w-3.5" />
                      <span>Preview</span>
                    </button>
                  )}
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
              </div>
            ))}
          </div>
        </section>
      )}
    </main>
  );
};
