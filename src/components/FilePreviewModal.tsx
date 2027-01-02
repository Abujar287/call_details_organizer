import React, { useEffect, useState } from 'react';
import {
  X,
  FileSpreadsheet,
  Loader2,
  AlertTriangle,
  Layers,
  ChevronLeft,
  ChevronRight,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import { formatBytes } from '../utils/formatters';

export interface FilePreviewModalProps {
  isOpen: boolean;
  onClose: () => void;
  file?: File | null;
  title?: string;
  roleLabel?: string;
}

interface ParsedSheetPreview {
  headers: string[];
  rows: string[][];
  isTruncated: boolean;
}

const PREVIEW_ROW_LIMIT = 100;
const PAGE_SIZE = 50;
const PREVIEW_TIMEOUT_MS = 20000;

export const FilePreviewModal: React.FC<FilePreviewModalProps> = ({
  isOpen,
  onClose,
  file,
  title,
  roleLabel,
}) => {
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [sheetNames, setSheetNames] = useState<string[]>([]);
  const [activeSheet, setActiveSheet] = useState<string>('');
  const [sheetData, setSheetData] = useState<ParsedSheetPreview>({
    headers: [],
    rows: [],
    isTruncated: false,
  });
  const [workbookData, setWorkbookData] = useState<Record<string, ParsedSheetPreview>>({});
  const [page, setPage] = useState(1);

  useEffect(() => {
    if (!isOpen) return;
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, onClose]);

  useEffect(() => {
    if (!isOpen || !file) {
      setIsLoading(false);
      setError(null);
      setSheetNames([]);
      setActiveSheet('');
      setSheetData({ headers: [], rows: [], isTruncated: false });
      setWorkbookData({});
      setPage(1);
      return;
    }

    let cancelled = false;
    let parserHandle: { abort?: () => void } | null = null;
    let timedOut = false;

    setIsLoading(true);
    setError(null);
    setPage(1);

    const timeoutId = window.setTimeout(() => {
      if (cancelled) return;
      timedOut = true;
      cancelled = true;
      try {
        parserHandle?.abort?.();
      } catch {
        // ignore abort errors
      }
      setError('Preview timed out while reading this file. Try opening a smaller sheet or exporting as CSV.');
      setIsLoading(false);
    }, PREVIEW_TIMEOUT_MS);

    const finishSuccess = (
      sheets: string[],
      parsed: Record<string, ParsedSheetPreview>
    ) => {
      if (cancelled || timedOut) return;
      const firstSheet = sheets[0] ?? '';
      setSheetNames(sheets);
      setActiveSheet(firstSheet);
      setWorkbookData(parsed);
      setSheetData(parsed[firstSheet] ?? { headers: [], rows: [], isTruncated: false });
      setPage(1);
    };

    const loadFilePreview = async () => {
      try {
        const lowerName = file.name.toLowerCase();
        const isCsv = lowerName.endsWith('.csv') || file.type === 'text/csv';

        if (isCsv) {
          await new Promise<void>((resolve, reject) => {
            const collected: string[][] = [];
            let finished = false;
            const settle = () => {
              if (finished) return;
              finished = true;
              if (cancelled || timedOut) {
                resolve();
                return;
              }
              const rawHeaders = collected[0] || [];
              const headers = rawHeaders.map(
                (h, i) => String(h ?? `Column ${i + 1}`).trim() || `Column ${i + 1}`
              );
              const dataRows = collected.slice(1);
              const isTruncated = dataRows.length > PREVIEW_ROW_LIMIT;
              const rows = dataRows
                .slice(0, PREVIEW_ROW_LIMIT)
                .map((r) => r.map((c) => String(c ?? '')));

              finishSuccess(['CSV Data'], {
                'CSV Data': { headers, rows, isTruncated },
              });
              resolve();
            };

            Papa.parse<string[]>(file, {
              skipEmptyLines: true,
              step: (results, parser) => {
                parserHandle = parser;
                if (cancelled || timedOut) {
                  parser.abort();
                  settle();
                  return;
                }
                if (Array.isArray(results.data)) {
                  collected.push(results.data);
                }
                if (collected.length >= PREVIEW_ROW_LIMIT + 2) {
                  parser.abort();
                  settle();
                }
              },
              complete: () => {
                settle();
              },
              error: (err) => {
                if (!finished) {
                  finished = true;
                  reject(new Error(err?.message || 'Failed to parse CSV file.'));
                }
              },
            });
          });
        } else {
          // Slice sheet rows during XLSX.read so large multi-hundred-MB workbooks stay responsive
          const buffer = await file.arrayBuffer();
          if (cancelled || timedOut) return;

          const wb = XLSX.read(new Uint8Array(buffer), {
            type: 'array',
            dense: true,
            sheetRows: PREVIEW_ROW_LIMIT + 2,
            cellDates: true,
            cellFormula: false,
            cellHTML: false,
            cellStyles: false,
          });
          if (cancelled || timedOut) return;

          const sheets = wb.SheetNames || [];
          if (sheets.length === 0) {
            throw new Error('No sheets found in workbook.');
          }

          const parsedSheets: Record<string, ParsedSheetPreview> = {};
          for (const sName of sheets) {
            const ws = wb.Sheets[sName];
            if (!ws) {
              parsedSheets[sName] = { headers: [], rows: [], isTruncated: false };
              continue;
            }
            const json = XLSX.utils.sheet_to_json<unknown[]>(ws, {
              header: 1,
              defval: '',
              raw: false,
            });
            const rawHeaders = (json[0] as unknown[]) || [];
            const headers = rawHeaders.map(
              (h, i) => String(h ?? `Column ${i + 1}`).trim() || `Column ${i + 1}`
            );
            const dataRows = json.slice(1);
            const isTruncated = dataRows.length > PREVIEW_ROW_LIMIT;
            const rows = dataRows
              .slice(0, PREVIEW_ROW_LIMIT)
              .map((r) => (Array.isArray(r) ? r.map((c) => String(c ?? '')) : []));
            parsedSheets[sName] = { headers, rows, isTruncated };
          }

          finishSuccess(sheets, parsedSheets);
        }
      } catch (err) {
        if (!cancelled && !timedOut) {
          setError(err instanceof Error ? err.message : 'Failed to read file for preview.');
        }
      } finally {
        window.clearTimeout(timeoutId);
        if (!cancelled && !timedOut) {
          setIsLoading(false);
        }
      }
    };

    void loadFilePreview();

    return () => {
      cancelled = true;
      window.clearTimeout(timeoutId);
      try {
        parserHandle?.abort?.();
      } catch {
        // ignore abort errors
      }
    };
  }, [isOpen, file]);

  const handleSelectSheet = (sName: string) => {
    setActiveSheet(sName);
    setPage(1);
    if (workbookData[sName]) {
      setSheetData(workbookData[sName]);
    }
  };

  if (!isOpen) return null;

  const fileExt = file?.name.split('.').pop()?.toUpperCase() || '';
  const totalPreviewRows = sheetData.rows.length;
  const totalPages = Math.max(1, Math.ceil(totalPreviewRows / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const startIdx = (safePage - 1) * PAGE_SIZE;
  const visibleRows = sheetData.rows.slice(startIdx, startIdx + PAGE_SIZE);

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/50 backdrop-blur-xs p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="file-preview-title"
      onClick={onClose}
    >
      <div
        className="bg-white rounded-2xl shadow-2xl border border-[#cbd5e1] w-full max-w-5xl max-h-[85vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Modal Header */}
        <div className="flex items-center justify-between px-6 py-4 border-b border-[#e2e8f0] bg-[#f8fafc]">
          <div className="flex items-center gap-3 min-w-0">
            <div className="w-10 h-10 rounded-xl bg-[#ecfdf5] border border-[#bbf7d0] flex items-center justify-center text-[#15803d] shrink-0">
              <FileSpreadsheet className="h-5 w-5" />
            </div>
            <div className="min-w-0">
              <h3 id="file-preview-title" className="text-sm font-bold text-[#0f172a] truncate">
                {title || file?.name || 'File Preview'}
              </h3>
              <p className="text-xs text-[#64748b] flex items-center gap-2 flex-wrap">
                {roleLabel && <span className="font-semibold text-[#15803d]">{roleLabel}</span>}
                {file && (
                  <>
                    <span>·</span>
                    <span className="font-mono">{file.name}</span>
                    <span>·</span>
                    <span className="font-mono">{formatBytes(file.size)}</span>
                  </>
                )}
                {fileExt && (
                  <>
                    <span>·</span>
                    <span className="font-mono font-semibold">{fileExt}</span>
                  </>
                )}
                {sheetNames.length > 0 && (
                  <>
                    <span>·</span>
                    <span>
                      {sheetNames.length} {sheetNames.length === 1 ? 'sheet' : 'sheets'}
                    </span>
                  </>
                )}
                {!isLoading && !error && (
                  <>
                    <span>·</span>
                    <span className="font-numeric">
                      {totalPreviewRows.toLocaleString()} preview rows
                      {sheetData.isTruncated ? ` (first ${PREVIEW_ROW_LIMIT})` : ''}
                    </span>
                  </>
                )}
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="w-8 h-8 rounded-lg text-[#64748b] hover:text-[#0f172a] hover:bg-[#e2e8f0] transition-colors flex items-center justify-center cursor-pointer"
            aria-label="Close preview"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Sheet Selector (if multiple sheets) */}
        {sheetNames.length > 1 && (
          <div className="flex items-center gap-2 px-6 py-2.5 bg-[#f1f5f9] border-b border-[#e2e8f0] overflow-x-auto">
            <Layers className="h-4 w-4 text-[#475569] shrink-0" />
            <span className="text-xs font-semibold text-[#475569] whitespace-nowrap">Sheets:</span>
            {sheetNames.map((sName) => (
              <button
                key={sName}
                type="button"
                onClick={() => handleSelectSheet(sName)}
                className={`px-3 py-1 rounded-lg text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                  activeSheet === sName
                    ? 'bg-[#15803d] text-white shadow-xs'
                    : 'bg-white text-[#334155] border border-[#cbd5e1] hover:bg-[#f8fafc]'
                }`}
              >
                {sName}
              </button>
            ))}
          </div>
        )}

        {/* Modal Body */}
        <div className="flex-1 overflow-auto p-6 bg-[#f8fafc]">
          {isLoading ? (
            <div className="py-20 flex flex-col items-center justify-center gap-3 text-[#15803d]">
              <Loader2 className="h-8 w-8 animate-spin" />
              <span className="text-xs font-semibold text-[#475569]">Loading fast file preview…</span>
            </div>
          ) : error ? (
            <div className="py-16 flex flex-col items-center justify-center gap-2 text-center">
              <div className="w-12 h-12 rounded-full bg-[#fef2f2] border border-[#fecaca] flex items-center justify-center text-[#dc2626]">
                <AlertTriangle className="h-6 w-6" />
              </div>
              <p className="text-xs font-semibold text-[#0f172a]">Failed to generate preview</p>
              <p className="text-xs text-[#dc2626] max-w-md">{error}</p>
            </div>
          ) : sheetData.rows.length === 0 ? (
            <div className="py-20 text-center text-xs text-[#64748b]">No data rows found in this file/sheet.</div>
          ) : (
            <div className="rounded-xl border border-[#cbd5e1] bg-white overflow-hidden shadow-xs">
              <div className="overflow-x-auto max-h-[50vh]">
                <table className="w-full border-collapse text-left text-xs">
                  <thead className="sticky top-0 z-10 bg-[#f8fafc] border-b border-[#e2e8f0] text-[#64748b] text-[11px] uppercase tracking-wider">
                    <tr>
                      <th className="w-12 px-3 py-2.5 font-semibold text-right border-r border-[#e2e8f0] bg-[#f8fafc]">#</th>
                      {sheetData.headers.map((h, i) => (
                        <th key={i} className="px-4 py-2.5 font-semibold text-[#334155] whitespace-nowrap">
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-[#f1f5f9]">
                    {visibleRows.map((row, rIdx) => (
                      <tr key={startIdx + rIdx} className="hover:bg-[#f8fafc]">
                        <td className="px-3 py-2 font-mono text-[11px] tabular-nums text-[#94a3b8] text-right border-r border-[#f1f5f9] bg-[#f8fafc]">
                          {startIdx + rIdx + 1}
                        </td>
                        {sheetData.headers.map((_, cIdx) => (
                          <td
                            key={cIdx}
                            className="px-4 py-2 font-mono text-[11px] text-[#0f172a] whitespace-nowrap truncate max-w-[280px]"
                            title={row[cIdx] ?? ''}
                          >
                            {row[cIdx] ?? ''}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>

        {/* Modal Footer */}
        <div className="flex flex-wrap items-center justify-between gap-3 px-6 py-3 border-t border-[#e2e8f0] bg-white text-xs text-[#64748b]">
          <span>
            {totalPreviewRows === 0
              ? 'No rows to display'
              : `Showing rows ${startIdx + 1}–${Math.min(startIdx + PAGE_SIZE, totalPreviewRows)} of ${totalPreviewRows}${sheetData.isTruncated ? ` (fast preview capped at first ${PREVIEW_ROW_LIMIT} rows)` : ''}`}
          </span>

          <div className="flex items-center gap-3">
            {totalPages > 1 && (
              <div className="inline-flex items-center gap-1.5">
                <button
                  type="button"
                  disabled={safePage <= 1}
                  onClick={() => setPage((p) => Math.max(1, p - 1))}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f8fafc] disabled:opacity-40 cursor-pointer"
                >
                  <ChevronLeft className="h-3.5 w-3.5" />
                  Prev
                </button>
                <span className="font-mono text-[11px] tabular-nums text-[#334155] px-1">
                  {safePage} / {totalPages}
                </span>
                <button
                  type="button"
                  disabled={safePage >= totalPages}
                  onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg border border-[#cbd5e1] bg-white text-[#334155] hover:bg-[#f8fafc] disabled:opacity-40 cursor-pointer"
                >
                  Next
                  <ChevronRight className="h-3.5 w-3.5" />
                </button>
              </div>
            )}
            <button
              type="button"
              onClick={onClose}
              className="px-4 py-2 rounded-xl bg-[#0f172a] text-white font-medium hover:bg-[#1e293b] transition-colors shadow-xs cursor-pointer"
            >
              Close Preview
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
