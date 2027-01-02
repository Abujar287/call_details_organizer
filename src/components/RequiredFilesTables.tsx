import React from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Clock,
  FileSpreadsheet,
  FolderOpen,
  Loader2,
  Eye,
} from 'lucide-react';
import type {
  ReferenceFilesMetaMap,
  StagedImportFile,
} from '../types/schema';
import {
  EXTRA_REQUIRED_FILE_SLOTS,
  EXTRA_REQUIRED_ROLE_LABELS,
  getFileExtensionLabel,
  type ExtraRequiredRole,
} from '../utils/customerMappingConstants';
import { formatBytes, formatProgressPct } from '../utils/formatters';

export interface ExtraRequiredProgressLike {
  percent: number;
  fileName?: string;
}

export interface ExtraRequiredFilesSectionProps {
  referenceFiles: ReferenceFilesMetaMap;
  referenceLoading: Partial<Record<ExtraRequiredRole, boolean>>;
  referenceProgress?: Partial<Record<ExtraRequiredRole, ExtraRequiredProgressLike | null>>;
  referenceErrors: Partial<Record<ExtraRequiredRole, string | null>>;
  pendingReferenceFiles?: Partial<Record<ExtraRequiredRole, StagedImportFile>>;
  extraFolderPaths?: Partial<Record<ExtraRequiredRole, string>>;
  rawReferenceFiles?: Partial<Record<ExtraRequiredRole, File>>;
  title?: string;
  folderName?: string | null;
  showAllSlots?: boolean;
  headerRight?: React.ReactNode;
  onPreviewFile?: (file: File, title: string, roleLabel?: string) => void;
}

export const ExtraRequiredFilesSection: React.FC<ExtraRequiredFilesSectionProps> = ({
  referenceFiles,
  referenceLoading,
  referenceProgress,
  referenceErrors,
  pendingReferenceFiles,
  extraFolderPaths,
  rawReferenceFiles,
  title = 'Required Data Folder',
  folderName,
  showAllSlots = false,
  headerRight,
  onPreviewFile,
}) => {
  const loadedCount = EXTRA_REQUIRED_FILE_SLOTS.filter((slot) =>
    Boolean(pendingReferenceFiles?.[slot.role] || referenceFiles[slot.role])
  ).length;
  const activeSlots = showAllSlots
    ? EXTRA_REQUIRED_FILE_SLOTS
    : EXTRA_REQUIRED_FILE_SLOTS.filter(({ role }) =>
        Boolean(
          pendingReferenceFiles?.[role] ||
            referenceFiles[role] ||
            referenceLoading[role] ||
            referenceErrors[role]
        )
      );

  return (
    <section className="w-full rounded-lg border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
      <div className="flex flex-wrap items-center justify-between gap-2 px-3 py-1.5 border-b border-[#e2e8f0] bg-[#f8fafc]">
        <div className="flex items-center gap-1.5 min-w-0">
          <FolderOpen className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
          <h3 className="text-xs font-semibold text-[#0f172a] whitespace-nowrap">
            {title}
          </h3>
          <span className="text-[11px] font-numeric tabular-nums text-[#64748b] whitespace-nowrap">
            · {loadedCount}/{EXTRA_REQUIRED_FILE_SLOTS.length} {showAllSlots ? 'matched' : 'loaded'}
          </span>
          {folderName && (
            <span
              className="text-[11px] font-mono text-[#475569] truncate max-w-[260px]"
              title={folderName}
            >
              · {folderName}
            </span>
          )}
        </div>
        {headerRight}
      </div>

      {activeSlots.length === 0 ? (
        <div className="py-3 text-center text-xs text-[#64748b]">No data found</div>
      ) : (
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead className="bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[10px] uppercase tracking-wider">
              <tr>
                {showAllSlots && (
                  <th className="w-px px-3 py-1.5 font-semibold whitespace-nowrap">Required File</th>
                )}
                <th className="px-3 py-1.5 font-semibold">File Name</th>
                {showAllSlots && (
                  <th className="w-px px-3 py-1.5 font-semibold whitespace-nowrap">Status</th>
                )}
                <th className="w-px px-3 py-1.5 font-semibold text-right whitespace-nowrap">File Size</th>
                <th className="w-px px-3 py-1.5 font-semibold whitespace-nowrap">Format</th>
                <th className="w-px px-3 py-1.5 font-semibold text-right whitespace-nowrap">Row Count</th>
                <th className="w-px px-3 py-1.5 font-semibold text-center whitespace-nowrap">Preview</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#f1f5f9]">
              {activeSlots.map(({ role, title: slotTitle }) => {
                const refMeta = referenceFiles[role];
                const pendingMeta = pendingReferenceFiles?.[role];
                const loading = Boolean(referenceLoading[role]);
                const prog = referenceProgress?.[role];
                const errMsg = referenceErrors[role];
                const pct = prog ? Math.min(100, Math.max(0, prog.percent)) : 0;

                if (loading) {
                  return (
                    <tr key={role} className="bg-[#f0fdf4]/50">
                      <td colSpan={showAllSlots ? 7 : 5} className="px-3 py-1.5">
                        <div className="space-y-1">
                          <div className="flex items-center justify-between gap-2 text-[11px] text-[#15803d]">
                            <span className="inline-flex items-center gap-1.5 min-w-0 font-medium">
                              <Loader2 className="h-3 w-3 animate-spin shrink-0" />
                              <span className="truncate text-[#0f172a]">
                                {showAllSlots ? `${slotTitle}: ` : ''}
                                {prog?.fileName || slotTitle}
                              </span>
                            </span>
                            <span className="font-mono text-[11px] font-semibold tabular-nums shrink-0">
                              {formatProgressPct(pct)}
                            </span>
                          </div>
                          <div className="w-full h-1 rounded-full bg-[#dcfce7] overflow-hidden">
                            <div
                              className="h-full bg-[#15803d] transition-all duration-150"
                              style={{ width: `${Math.max(4, pct)}%` }}
                            />
                          </div>
                        </div>
                      </td>
                    </tr>
                  );
                }

                const activeName = pendingMeta?.file.name ?? refMeta?.fileName;
                const activeSize = pendingMeta ? undefined : refMeta?.fileSize;
                const activeFormat = pendingMeta
                  ? null
                  : refMeta
                    ? getFileExtensionLabel(refMeta.fileName)
                    : null;
                const rawFile = pendingMeta?.file || rawReferenceFiles?.[role];

                return (
                  <tr key={role} className="hover:bg-[#f8fafc]">
                    {showAllSlots && (
                      <td className="w-px px-3 py-1.5 font-semibold text-[#334155] whitespace-nowrap">
                        {slotTitle}
                      </td>
                    )}
                    <td
                      className="px-3 py-1.5 font-medium text-[#0f172a] max-w-0 w-full"
                      title={
                        pendingMeta?.relativePath ||
                        extraFolderPaths?.[role] ||
                        refMeta?.fileName ||
                        slotTitle
                      }
                    >
                      <div className="flex items-center gap-1.5 min-w-0">
                        <FileSpreadsheet
                          className={`h-3.5 w-3.5 shrink-0 ${
                            pendingMeta || refMeta ? 'text-[#15803d]' : 'text-[#94a3b8]'
                          }`}
                        />
                        <span
                          className={`truncate ${
                            pendingMeta || refMeta ? 'text-[#0f172a]' : 'text-[#94a3b8] font-normal'
                          }`}
                        >
                          {activeName || (showAllSlots ? 'Not detected' : slotTitle)}
                        </span>
                      </div>
                      {errMsg && (
                        <p className="mt-0.5 text-[11px] leading-tight text-[#dc2626] font-medium flex items-start gap-1">
                          <AlertTriangle className="h-3 w-3 shrink-0 mt-0.5" />
                          <span className="truncate">{errMsg}</span>
                        </p>
                      )}
                    </td>
                    {showAllSlots && (
                      <td className="w-px px-3 py-1.5 whitespace-nowrap">
                        {errMsg ? (
                          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#dc2626]">
                            <AlertTriangle className="h-3 w-3 shrink-0" />
                            Error
                          </span>
                        ) : pendingMeta ? (
                          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#0369a1]">
                            <Clock className="h-3 w-3 shrink-0" />
                            Pending
                          </span>
                        ) : refMeta ? (
                          <span className="inline-flex items-center gap-1 text-[11px] font-semibold text-[#15803d]">
                            <CheckCircle2 className="h-3 w-3 shrink-0" />
                            Loaded
                          </span>
                        ) : (
                          <span className="text-[11px] font-medium text-[#94a3b8]">
                            {folderName ? 'Missing' : 'Pending'}
                          </span>
                        )}
                      </td>
                    )}
                    <td className="w-px px-3 py-1.5 text-right font-numeric tabular-nums text-[#475569] whitespace-nowrap">
                      {activeSize !== undefined ? formatBytes(activeSize) : '—'}
                    </td>
                    <td className="w-px px-3 py-1.5 font-mono text-[11px] font-semibold uppercase text-[#475569] whitespace-nowrap">
                      {activeFormat ?? '—'}
                    </td>
                    <td className="w-px px-3 py-1.5 text-right font-numeric tabular-nums font-semibold text-[#0f172a] whitespace-nowrap">
                      {pendingMeta ? (
                        '—'
                      ) : refMeta ? (
                        refMeta.totalRows.toLocaleString()
                      ) : (
                        '—'
                      )}
                    </td>
                    <td className="w-px px-3 py-1.5 text-center whitespace-nowrap">
                      {rawFile ? (
                        <button
                          type="button"
                          onClick={() => onPreviewFile?.(rawFile, slotTitle, EXTRA_REQUIRED_ROLE_LABELS[role])}
                          className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                          title={`Preview ${slotTitle}`}
                        >
                          <Eye className="h-3 w-3" />
                          <span>Preview</span>
                        </button>
                      ) : (
                        <span className="text-[#cbd5e1]">—</span>
                      )}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      )}
    </section>
  );
};

export interface PendingSelectionSectionProps {
  stagedFiles: StagedImportFile[];
  isDragging?: boolean;
  onDragOver?: (e: React.DragEvent) => void;
  onDragLeave?: (e: React.DragEvent) => void;
  onDrop?: (e: React.DragEvent) => void;
  onPreviewFile?: (file: File, title: string, roleLabel?: string) => void;
}

export const PendingSelectionSection: React.FC<PendingSelectionSectionProps> = ({
  stagedFiles,
  isDragging = false,
  onDragOver,
  onDragLeave,
  onDrop,
  onPreviewFile,
}) => {
  if (stagedFiles.length === 0) return null;

  return (
    <section
      onDragOver={onDragOver}
      onDragLeave={onDragLeave}
      onDrop={onDrop}
      className={`w-full rounded-lg border overflow-hidden transition-colors ${
        isDragging
          ? 'border-[#15803d] bg-[#ecfdf5]/40 ring-2 ring-[#15803d]/15'
          : 'border-[#bbf7d0] bg-white'
      }`}
    >
      <div className="flex flex-wrap items-center justify-between gap-2 px-3 py-1.5 border-b border-[#bbf7d0] bg-[#f0fdf4]">
        <div className="flex flex-wrap items-center gap-1.5 min-w-0 text-xs">
          <Clock className="h-3.5 w-3.5 text-[#15803d] shrink-0" />
          <span className="font-semibold text-[#14532d] whitespace-nowrap">
            Pending Selection ({stagedFiles.length}{' '}
            {stagedFiles.length === 1 ? 'file' : 'files'})
          </span>
          <span className="text-[#86efac]" aria-hidden="true">
            ·
          </span>
          <span className="font-mono text-[11px] tabular-nums text-[#166534] whitespace-nowrap">
            {formatBytes(stagedFiles.reduce((sum, s) => sum + s.file.size, 0))}
          </span>
          <span className="text-[#166534]/80 text-[11px] whitespace-nowrap">
            Selected only — click Upload to process
          </span>
        </div>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full border-collapse text-left text-xs">
          <thead className="bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[10px] uppercase tracking-wider">
            <tr>
              <th className="w-px px-3 py-1.5 font-semibold text-right whitespace-nowrap">#</th>
              <th className="px-3 py-1.5 font-semibold">File Name</th>
              <th className="px-3 py-1.5 font-semibold">Resolved Path</th>
              <th className="w-px px-3 py-1.5 font-semibold whitespace-nowrap">Detected As</th>
              <th className="w-px px-3 py-1.5 font-semibold whitespace-nowrap">Format</th>
              <th className="w-px px-3 py-1.5 font-semibold text-right whitespace-nowrap">Size</th>
              <th className="w-px px-3 py-1.5 font-semibold text-center whitespace-nowrap">Preview</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-[#f1f5f9]">
            {stagedFiles.map((item, idx) => {
              const roleLabel =
                item.role === 'main'
                  ? 'Call Details'
                  : EXTRA_REQUIRED_ROLE_LABELS[item.role as ExtraRequiredRole] || item.role;
              return (
                <tr key={item.id} className="hover:bg-[#f8fafc]">
                  <td className="w-px px-3 py-1.5 font-mono text-[11px] tabular-nums text-[#64748b] text-right whitespace-nowrap">
                    {idx + 1}
                  </td>
                  <td className="px-3 py-1.5 min-w-0 max-w-[260px]">
                    <div className="flex items-center gap-1.5 min-w-0">
                      <FileSpreadsheet className="h-3.5 w-3.5 shrink-0 text-[#15803d]" />
                      <span
                        className="font-semibold text-[#0f172a] truncate"
                        title={item.file.name}
                      >
                        {item.file.name}
                      </span>
                    </div>
                  </td>
                  <td className="px-3 py-1.5 font-mono text-[11px] text-[#475569] max-w-0 w-full">
                    <span className="block truncate" title={item.relativePath}>
                      {item.relativePath}
                    </span>
                  </td>
                  <td className="w-px px-3 py-1.5 whitespace-nowrap text-[11px] font-semibold">
                    {item.role === 'main' ? (
                      <span className="text-[#15803d]">Call Details</span>
                    ) : (
                      <span className="text-[#0369a1]">{roleLabel}</span>
                    )}
                  </td>
                  <td className="w-px px-3 py-1.5 font-mono text-[11px] font-semibold uppercase text-[#475569] whitespace-nowrap">
                    {item.fileExt}
                  </td>
                  <td className="w-px px-3 py-1.5 text-right font-mono tabular-nums text-[#64748b] whitespace-nowrap">
                    {formatBytes(item.file.size)}
                  </td>
                  <td className="w-px px-3 py-1.5 text-center whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => onPreviewFile?.(item.file, item.file.name, roleLabel)}
                      className="inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-medium bg-[#f0fdf4] text-[#15803d] border border-[#bbf7d0] hover:bg-[#dcfce7] transition-colors cursor-pointer"
                      title={`Preview ${item.file.name}`}
                    >
                      <Eye className="h-3 w-3" />
                      <span>Preview</span>
                    </button>
                  </td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </section>
  );
};
