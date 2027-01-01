import { ColumnConfig, ErrorHandlingStrategy, RowOverrideMap, WrapupMapping } from '../types/schema';
import {
  buildTimeRuleContext,
  checkRowHasErrorFast,
  evaluateRowToDisplayArray,
} from './typeEngine';
import { escapeCsvCell } from './formatters';

export interface InstantCsvExportResult {
  blob: Blob;
  exportedRows: number;
  duplicatesRemoved: number;
}

export interface InstantCsvFilterOpts {
  search?: string;
  errorsOnly?: boolean;
  columnFilters?: Array<{ colIdx: number; values: string[] }>;
}

export function buildInstantCsvBlob(
  columns: ColumnConfig[],
  rows: string[][],
  includeBom = true,
  overrides?: RowOverrideMap,
  wrapupMap?: WrapupMapping,
  globalStrategy: ErrorHandlingStrategy = 'keep',
  filterOpts?: InstantCsvFilterOpts
): InstantCsvExportResult {
  const parts: BlobPart[] = [];
  if (includeBom) {
    parts.push('\uFEFF');
  }

  const headerLine = columns.map((c) => escapeCsvCell(c.name)).join(',') + '\r\n';
  parts.push(headerLine);

  const timeCtx = buildTimeRuleContext(columns);
  const colCount = columns.length;
  const outDisplay = new Array<string>(colCount);
  const lines: string[] = [];
  const seen = new Set<string>();
  let exportedRows = 0;
  let duplicatesRemoved = 0;

  const q = (filterOpts?.search ?? '').trim().toLowerCase();
  const errorsOnly = Boolean(filterOpts?.errorsOnly);
  const resolvedFilters = (filterOpts?.columnFilters ?? [])
    .filter((f) => f && f.colIdx >= 0 && f.colIdx < colCount && Array.isArray(f.values) && f.values.length > 0)
    .map((f) => ({
      colIdx: f.colIdx,
      allowed: new Set(f.values.map((v) => String(v).trim().toLowerCase())),
    }));

  for (let r = 0; r < rows.length; r++) {
    const raw = rows[r];
    const ov = overrides ? overrides[String(r)] : undefined;
    const row = ov
      ? raw.map((cell, idx) => (ov[idx] !== undefined ? ov[idx] : cell))
      : raw;

    if (errorsOnly && !checkRowHasErrorFast(row, columns, timeCtx, undefined, ov)) {
      continue;
    }

    evaluateRowToDisplayArray(
      row,
      columns,
      globalStrategy,
      timeCtx,
      outDisplay,
      wrapupMap,
      undefined,
      ov
    );

    if (resolvedFilters.length > 0) {
      let colOk = true;
      for (let i = 0; i < resolvedFilters.length; i++) {
        const f = resolvedFilters[i];
        const rawVal = (outDisplay[f.colIdx] ?? '').trim().toLowerCase();
        const key = rawVal === '' ? '(blank)' : rawVal;
        if (!f.allowed.has(key)) {
          colOk = false;
          break;
        }
      }
      if (!colOk) continue;
    }

    if (q) {
      let hit = false;
      for (let c = 0; c < row.length; c++) {
        if ((row[c] ?? '').toLowerCase().includes(q)) {
          hit = true;
          break;
        }
      }
      if (!hit) {
        for (let c = 0; c < colCount; c++) {
          if ((outDisplay[c] ?? '').toLowerCase().includes(q)) {
            hit = true;
            break;
          }
        }
      }
      if (!hit) continue;
    }

    let dedupKey = outDisplay[0] ?? '';
    for (let c = 1; c < colCount; c++) {
      dedupKey += '\x00' + (outDisplay[c] ?? '');
    }
    if (seen.has(dedupKey)) {
      duplicatesRemoved++;
      continue;
    }
    seen.add(dedupKey);

    let line = escapeCsvCell(outDisplay[0] ?? '');
    for (let c = 1; c < colCount; c++) {
      line += ',' + escapeCsvCell(outDisplay[c]);
    }
    lines.push(line);
    exportedRows++;

    if (lines.length >= 5000) {
      parts.push(lines.join('\r\n') + '\r\n');
      lines.length = 0;
    }
  }

  if (lines.length > 0) {
    parts.push(lines.join('\r\n'));
  }

  return {
    blob: new Blob(parts, { type: 'text/csv;charset=utf-8;' }),
    exportedRows,
    duplicatesRemoved,
  };
}
