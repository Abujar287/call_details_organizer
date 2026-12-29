import React, { useEffect } from 'react';
import { CheckCircle2, AlertTriangle, X } from 'lucide-react';

export interface UploadSummaryModalData {
  totalFiles: number;
  successCount: number;
  errorCount: number;
  totalRows: number;
  schemaMatched: boolean;
  failedFiles?: { fileName: string; error: string }[];
}

interface UploadCompleteModalProps {
  summary: UploadSummaryModalData | null;
  onClose: () => void;
}

export const UploadCompleteModal: React.FC<UploadCompleteModalProps> = ({
  summary,
  onClose,
}) => {
  useEffect(() => {
    if (!summary) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' || e.key === 'Enter') {
        e.preventDefault();
        onClose();
      }
    };
    window.addEventListener('keydown', onKey);
    return () => window.removeEventListener('keydown', onKey);
  }, [summary, onClose]);

  if (!summary) return null;

  const hasErrors = summary.errorCount > 0;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-[#0f172a]/40 p-4 backdrop-blur-[2px]"
      role="dialog"
      aria-modal="true"
      aria-labelledby="upload-done-title"
      onClick={onClose}
    >
      <div
        className="w-full max-w-md rounded-xl border border-[#e2e8f0] bg-white shadow-2xl overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-start justify-between gap-3 px-5 pt-5">
          <div className="flex items-center gap-3">
            <div
              className={`flex h-10 w-10 items-center justify-center rounded-full shrink-0 ${
                hasErrors
                  ? 'bg-[#fef3c7] text-[#d97706]'
                  : 'bg-[#dcfce7] text-[#15803d]'
              }`}
            >
              {hasErrors ? (
                <AlertTriangle className="h-5 w-5" />
              ) : (
                <CheckCircle2 className="h-5 w-5" />
              )}
            </div>
            <div>
              <h2
                id="upload-done-title"
                className="text-base font-semibold text-[#0f172a]"
              >
                {hasErrors ? 'Upload Finished' : 'All Files Uploaded'}
              </h2>
              <p className="text-xs text-[#64748b]">
                {hasErrors
                  ? `${summary.successCount} loaded, ${summary.errorCount} failed`
                  : `${summary.successCount} ${summary.successCount === 1 ? 'file' : 'files'} ready`}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close"
            className="rounded-md p-1 text-[#64748b] hover:bg-[#f1f5f9] hover:text-[#0f172a] cursor-pointer"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <div className="mx-5 my-4 grid grid-cols-2 gap-3 rounded-lg border border-[#e2e8f0] bg-[#f8fafc] p-3 text-xs">
          <div>
            <div className="text-[#64748b]">Files</div>
            <div className="mt-0.5 font-mono text-sm font-semibold tabular-nums text-[#0f172a]">
              {summary.successCount} / {summary.totalFiles}
            </div>
          </div>
          <div>
            <div className="text-[#64748b]">Total Rows</div>
            <div className="mt-0.5 font-mono text-sm font-semibold tabular-nums text-[#0f172a]">
              {summary.totalRows.toLocaleString()}
            </div>
          </div>
        </div>

        {hasErrors && summary.failedFiles && summary.failedFiles.length > 0 && (
          <div className="mx-5 mb-4 rounded-lg border border-[#fecaca] bg-[#fef2f2] p-3 text-xs text-[#991b1b]">
            <div className="font-semibold mb-1.5">
              Failed File{summary.failedFiles.length === 1 ? '' : 's'}:
            </div>
            <ul className="space-y-1 max-h-36 overflow-y-auto">
              {summary.failedFiles.map((f, idx) => (
                <li key={idx} className="break-words">
                  <span className="font-mono font-semibold">{f.fileName}</span>:{' '}
                  <span>{f.error}</span>
                </li>
              ))}
            </ul>
          </div>
        )}

        <div className="flex justify-end border-t border-[#e2e8f0] bg-[#f8fafc] px-5 py-3">
          <button
            type="button"
            onClick={onClose}
            className="px-4 py-2 text-xs font-semibold rounded-lg bg-[#15803d] hover:bg-[#166534] text-white transition-colors cursor-pointer"
          >
            Continue
          </button>
        </div>
      </div>
    </div>
  );
};
