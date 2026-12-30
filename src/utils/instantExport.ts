import { ColumnConfig, ErrorHandlingStrategy, RowOverrideMap, WrapupMapping } from '../types/schema';
import {
  buildTimeRuleContext,
  evaluateRowToDisplayArray,
} from './typeEngine';
import { escapeCsvCell } from './formatters';

export interface InstantCsvExportResult {
  blob: Blob;
  exportedRows: number;
  duplicatesRemoved: number;
}

export function buildInstantCsvBlob(
  columns: ColumnConfig[],
  rows: string[][],
  includeBom = true,
  overrides?: RowOverrideMap,
  wrapupMap?: WrapupMapping,
  globalStrategy: ErrorHandlingStrategy = 'keep'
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

  for (let r = 0; r < rows.length; r++) {
    const raw = rows[r];
    const ov = overrides ? overrides[String(r)] : undefined;
    const row = ov
      ? raw.map((cell, idx) => (ov[idx] !== undefined ? ov[idx] : cell))
      : raw;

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
