/// <reference lib="webworker" />
import { normalizeHeaderKey, normalizeWhitespace } from '../utils/formatters';
import { normalizeValidMsisdn } from '../utils/msisdn';
import {
  CUSTOMER_STATUS_DETAILS_KEYS,
  detectCustomerSourceRoleFromFileName,
  LEAD_SOURCE_HEADER_KEYS,
  MSISDN_HEADER_KEYS,
  type CustomerSourceRole,
} from '../utils/customerSourceShared';

interface ParseRequestMsg {
  type: 'PARSE_CUSTOMER_SOURCE';
  requestId: number;
  file: File;
  roleHint?: CustomerSourceRole;
}

function findColumnIndexByKeys(headers: string[], keys: Set<string>): number {
  for (let i = 0; i < headers.length; i++) {
    if (keys.has(normalizeHeaderKey(headers[i]))) return i;
  }
  return -1;
}

function findMsisdnIndex(headers: string[]): number {
  const exact = findColumnIndexByKeys(headers, MSISDN_HEADER_KEYS);
  if (exact >= 0) return exact;
  for (let i = 0; i < headers.length; i++) {
    if (normalizeHeaderKey(headers[i]).includes('msisdn')) return i;
  }
  return -1;
}

function resolveColumnsFromHeaderRow(
  headers: string[],
  roleHint: CustomerSourceRole | undefined,
  fileName: string
): {
  role: CustomerSourceRole;
  msisdnIdx: number;
  valueIdx: number;
  sourceColumnName: string;
} {
  const msisdnIdx = findMsisdnIndex(headers);
  const leadSourceIdx = findColumnIndexByKeys(headers, LEAD_SOURCE_HEADER_KEYS);
  const cohortStatusIdx = findColumnIndexByKeys(headers, CUSTOMER_STATUS_DETAILS_KEYS);

  let role: CustomerSourceRole | null =
    roleHint ?? detectCustomerSourceRoleFromFileName(fileName);
  if (!role) {
    if (leadSourceIdx >= 0 && cohortStatusIdx < 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0 && leadSourceIdx < 0) role = 'mainCohort';
    else if (leadSourceIdx >= 0) role = 'allCityCold';
    else if (cohortStatusIdx >= 0) role = 'mainCohort';
  }

  if (!role) {
    throw new Error(
      `Could not identify "${fileName}". Expected All City Cold.csv (MSISDN, Lead_Source) or Main Cohort.xlsx (MSISDN, Customer_Status_Details).`
    );
  }
  if (msisdnIdx < 0) {
    throw new Error(`Missing required "MSISDN" column in "${fileName}".`);
  }

  const valueIdx = role === 'allCityCold' ? leadSourceIdx : cohortStatusIdx;
  const expectedColName =
    role === 'allCityCold' ? 'Lead_Source' : 'Customer_Status_Details';
  if (valueIdx < 0) {
    throw new Error(`Missing required "${expectedColName}" column in "${fileName}".`);
  }

  return {
    role,
    msisdnIdx,
    valueIdx,
    sourceColumnName: headers[valueIdx] || expectedColName,
  };
}

function pickBestHeaderRowIndex(grid: string[][]): number {
  let headerIdx = 0;
  let bestCount = 0;
  const maxProbe = Math.min(10, grid.length);
  for (let r = 0; r < maxProbe; r++) {
    const rowCells = (grid[r] ?? []).map((cell) => normalizeWhitespace(cell));
    if (
      findMsisdnIndex(rowCells) >= 0 &&
      (findColumnIndexByKeys(rowCells, LEAD_SOURCE_HEADER_KEYS) >= 0 ||
        findColumnIndexByKeys(rowCells, CUSTOMER_STATUS_DETAILS_KEYS) >= 0)
    ) {
      return r;
    }
    const count = rowCells.reduce((acc, cell) => acc + (cell ? 1 : 0), 0);
    if (count > bestCount) {
      bestCount = count;
      headerIdx = r;
    }
  }
  return headerIdx;
}

async function parseCsvInWorker(
  file: File,
  roleHint: CustomerSourceRole | undefined,
  postProgress: (percent: number, rowsLoaded: number) => void
) {
  const PapaMod = await import('papaparse');
  const Papa = (PapaMod.default ?? PapaMod) as typeof PapaMod;

  return new Promise<{
    role: CustomerSourceRole;
    sourceColumnName: string;
    rawRowCount: number;
    droppedInvalidMsisdn: number;
    msisdns: number[];
    values: string[];
  }>((resolve, reject) => {
    let settled = false;
    let headerBuffer: string[][] = [];
    let resolvedMeta: {
      role: CustomerSourceRole;
      msisdnIdx: number;
      valueIdx: number;
      sourceColumnName: string;
    } | null = null;
    let rawRowCount = 0;
    let droppedInvalidMsisdn = 0;
    const msisdns: number[] = [];
    const values: string[] = [];
    let lastEmit = 0;
    let chunkCount = 0;
    const CHUNK_SIZE = 256 * 1024;
    const totalSize = Math.max(1, file.size);

    const processDataRow = (srcRow: string[]) => {
      if (!resolvedMeta || !srcRow || srcRow.length === 0) return;
      const rawMsisdn = normalizeWhitespace(srcRow[resolvedMeta.msisdnIdx] ?? '');
      const rawVal = normalizeWhitespace(srcRow[resolvedMeta.valueIdx] ?? '');
      if (!rawMsisdn && !rawVal) return;
      rawRowCount++;
      const mInt = normalizeValidMsisdn(rawMsisdn);
      if (mInt === null) {
        droppedInvalidMsisdn++;
        return;
      }
      msisdns.push(mInt);
      values.push(rawVal);
    };

    const fail = (err: Error, parser?: { abort: () => void }) => {
      if (settled) return;
      settled = true;
      try {
        parser?.abort();
      } catch {
        // Ignore abort errors
      }
      reject(err);
    };

    postProgress(5, 0);

    Papa.parse<string[]>(file, {
      header: false,
      skipEmptyLines: false,
      dynamicTyping: false,
      chunkSize: CHUNK_SIZE,
      chunk: (results, parser) => {
        if (settled) return;
        chunkCount++;
        const rows = results.data ?? [];
        let startIdx = 0;

        if (!resolvedMeta) {
          for (let i = 0; i < rows.length; i++) {
            const row = Array.isArray(rows[i])
              ? rows[i].map((c) => normalizeWhitespace(c ?? ''))
              : [];
            headerBuffer.push(row);
            startIdx = i + 1;
            const hasPair =
              findMsisdnIndex(row) >= 0 &&
              (findColumnIndexByKeys(row, LEAD_SOURCE_HEADER_KEYS) >= 0 ||
                findColumnIndexByKeys(row, CUSTOMER_STATUS_DETAILS_KEYS) >= 0);
            if (hasPair || headerBuffer.length >= 10) {
              break;
            }
          }

          if (headerBuffer.length === 0) {
            fail(new Error(`File "${file.name}" is empty.`), parser);
            return;
          }

          const headerRowIdx = pickBestHeaderRowIndex(headerBuffer);
          const headers = (headerBuffer[headerRowIdx] ?? []).map((h) =>
            normalizeWhitespace(h)
          );
          try {
            resolvedMeta = resolveColumnsFromHeaderRow(headers, roleHint, file.name);
          } catch (err) {
            fail(err instanceof Error ? err : new Error(String(err)), parser);
            return;
          }

          for (let r = headerRowIdx + 1; r < headerBuffer.length; r++) {
            processDataRow(headerBuffer[r]);
          }
          headerBuffer = [];
        }

        for (let i = startIdx; i < rows.length; i++) {
          const row = rows[i];
          if (Array.isArray(row)) {
            processDataRow(row);
          }
        }

        const now = performance.now();
        if (now - lastEmit >= 60) {
          lastEmit = now;
          const approxBytes = Math.min(totalSize, chunkCount * CHUNK_SIZE);
          const pct = Math.min(
            96,
            Math.max(8, Math.round((approxBytes / totalSize) * 94 * 100) / 100)
          );
          postProgress(pct, msisdns.length);
        }
      },
      complete: () => {
        if (settled) return;
        if (!resolvedMeta) {
          if (headerBuffer.length === 0) {
            fail(new Error(`File "${file.name}" is empty.`));
            return;
          }
          const headerRowIdx = pickBestHeaderRowIndex(headerBuffer);
          const headers = (headerBuffer[headerRowIdx] ?? []).map((h) =>
            normalizeWhitespace(h)
          );
          try {
            resolvedMeta = resolveColumnsFromHeaderRow(headers, roleHint, file.name);
          } catch (err) {
            fail(err instanceof Error ? err : new Error(String(err)));
            return;
          }
          for (let r = headerRowIdx + 1; r < headerBuffer.length; r++) {
            processDataRow(headerBuffer[r]);
          }
        }

        settled = true;
        postProgress(98, msisdns.length);
        resolve({
          role: resolvedMeta.role,
          sourceColumnName: resolvedMeta.sourceColumnName,
          rawRowCount,
          droppedInvalidMsisdn,
          msisdns,
          values,
        });
      },
      error: (err) => {
        fail(new Error(err?.message || `Failed to read "${file.name}".`));
      },
    });
  });
}

async function readFileBufferWithProgress(
  file: File,
  onFraction: (fraction: number) => void
): Promise<ArrayBuffer> {
  if (typeof file.stream !== 'function' || file.size <= 0) {
    return file.arrayBuffer();
  }
  const total = file.size;
  const out = new Uint8Array(total);
  const reader = file.stream().getReader();
  let offset = 0;
  let lastEmit = performance.now();
  const extraParts: Uint8Array[] = [];

  while (true) {
    const { value, done } = await reader.read();
    if (done) break;
    if (!value || value.byteLength === 0) continue;
    if (offset + value.byteLength <= total) {
      out.set(value, offset);
      offset += value.byteLength;
    } else {
      extraParts.push(value);
      offset += value.byteLength;
    }
    const now = performance.now();
    if (now - lastEmit >= 60) {
      lastEmit = now;
      onFraction(Math.min(1, offset / total));
    }
  }

  if (extraParts.length === 0 && offset === total) {
    return out.buffer;
  }
  // Fallback if browser stream length differed from file.size
  return file.arrayBuffer();
}

async function parseExcelInWorker(
  file: File,
  roleHint: CustomerSourceRole | undefined,
  postProgress: (percent: number, rowsLoaded: number) => void
) {
  postProgress(5, 0);
  const [XLSXMod, buf] = await Promise.all([
    import('xlsx'),
    readFileBufferWithProgress(file, (frac) => {
      postProgress(Math.round((5 + frac * 20) * 100) / 100, 0);
    }),
  ]);
  const XLSX = (XLSXMod as unknown as { default?: typeof XLSXMod }).default ?? XLSXMod;
  postProgress(30, 0);

  const wb = XLSX.read(buf, {
    type: 'array',
    dense: true,
    cellDates: false,
    cellText: false,
    cellNF: false,
    cellStyles: false,
  });

  if (!wb.SheetNames.length) {
    throw new Error(`Workbook "${file.name}" has no sheets.`);
  }

  postProgress(50, 0);

  let lastError: Error | null = null;
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) continue;

    const rng = XLSX.utils.decode_range(ws['!ref']);
    const colCount = Math.max(0, rng.e.c - rng.s.c + 1);
    if (colCount === 0 || rng.e.r < rng.s.r) continue;

    const denseData = (
      ws as { '!data'?: Array<Array<{ t?: string; v?: unknown; w?: string } | undefined>> }
    )['!data'];
    const readCell = (r: number, c: number): { v?: unknown; w?: string } | undefined => {
      if (denseData) {
        return denseData[r]?.[c];
      }
      return ws[XLSX.utils.encode_cell({ r, c })];
    };

    const probeLimit = Math.min(rng.e.r, rng.s.r + 9);
    const probeGrid: string[][] = [];
    for (let r = rng.s.r; r <= probeLimit; r++) {
      const rowArr: string[] = [];
      for (let c = 0; c < colCount; c++) {
        const cell = readCell(r, rng.s.c + c);
        const raw =
          cell && cell.v !== undefined && cell.v !== null
            ? String(cell.v)
            : cell?.w ?? '';
        rowArr.push(normalizeWhitespace(raw));
      }
      probeGrid.push(rowArr);
    }

    const relHeaderIdx = pickBestHeaderRowIndex(probeGrid);
    const headers = probeGrid[relHeaderIdx] ?? [];
    let resolvedMeta: {
      role: CustomerSourceRole;
      msisdnIdx: number;
      valueIdx: number;
      sourceColumnName: string;
    };
    try {
      resolvedMeta = resolveColumnsFromHeaderRow(headers, roleHint, file.name);
    } catch (err) {
      lastError = err instanceof Error ? err : new Error(String(err));
      continue;
    }

    const absHeaderRow = rng.s.r + relHeaderIdx;
    const absMsisdnCol = rng.s.c + resolvedMeta.msisdnIdx;
    const absValueCol = rng.s.c + resolvedMeta.valueIdx;

    const msisdns: number[] = [];
    const values: string[] = [];
    let rawRowCount = 0;
    let droppedInvalidMsisdn = 0;
    const totalRows = Math.max(1, rng.e.r - absHeaderRow);
    let lastEmit = performance.now();

    for (let r = absHeaderRow + 1; r <= rng.e.r; r++) {
      const denseRow = denseData ? denseData[r] : undefined;
      const mCell = denseData
        ? denseRow?.[absMsisdnCol]
        : ws[XLSX.utils.encode_cell({ r, c: absMsisdnCol })];
      const vCell = denseData
        ? denseRow?.[absValueCol]
        : ws[XLSX.utils.encode_cell({ r, c: absValueCol })];

      const rawMVal =
        mCell && mCell.v !== undefined && mCell.v !== null ? mCell.v : mCell?.w ?? '';
      const rawVStr =
        vCell && vCell.v !== undefined && vCell.v !== null
          ? normalizeWhitespace(String(vCell.v))
          : normalizeWhitespace(vCell?.w ?? '');

      const hasM = typeof rawMVal === 'number' || normalizeWhitespace(String(rawMVal)) !== '';
      if (!hasM && !rawVStr) continue;

      rawRowCount++;
      const mInt = normalizeValidMsisdn(
        typeof rawMVal === 'number' || typeof rawMVal === 'string'
          ? rawMVal
          : String(rawMVal)
      );
      if (mInt === null) {
        droppedInvalidMsisdn++;
      } else {
        msisdns.push(mInt);
        values.push(rawVStr);
      }

      if ((r & 511) === 0) {
        const now = performance.now();
        if (now - lastEmit >= 60) {
          lastEmit = now;
          const pct = Math.min(
            98,
            Math.round((50 + ((r - absHeaderRow) / totalRows) * 48) * 100) / 100
          );
          postProgress(pct, msisdns.length);
        }
      }
    }

    postProgress(99, msisdns.length);
    return {
      role: resolvedMeta.role,
      sourceColumnName: resolvedMeta.sourceColumnName,
      rawRowCount,
      droppedInvalidMsisdn,
      msisdns,
      values,
    };
  }

  throw lastError ?? new Error(`Workbook "${file.name}" has no matching columns.`);
}

self.onmessage = async (e: MessageEvent<ParseRequestMsg>) => {
  const msg = e.data;
  if (!msg || msg.type !== 'PARSE_CUSTOMER_SOURCE') return;

  const { requestId, file, roleHint } = msg;
  const postProgress = (percent: number, rowsLoaded: number) => {
    self.postMessage({
      type: 'PROGRESS',
      requestId,
      percent,
      rowsLoaded,
    });
  };

  try {
    const lower = file.name.toLowerCase();
    const isCsv = lower.endsWith('.csv');
    const isExcel = lower.endsWith('.xlsx') || lower.endsWith('.xls');
    if (!isCsv && !isExcel) {
      throw new Error(
        `Unsupported file "${file.name}". Please upload CSV, XLSX, or XLS.`
      );
    }

    const result = isCsv
      ? await parseCsvInWorker(file, roleHint, postProgress)
      : await parseExcelInWorker(file, roleHint, postProgress);

    const msisdnArray = new Float64Array(result.msisdns);
    self.postMessage(
      {
        type: 'DONE',
        requestId,
        role: result.role,
        sourceColumnName: result.sourceColumnName,
        rawRowCount: result.rawRowCount,
        droppedInvalidMsisdn: result.droppedInvalidMsisdn,
        msisdnBuf: msisdnArray.buffer,
        values: result.values,
      },
      [msisdnArray.buffer]
    );
  } catch (err) {
    self.postMessage({
      type: 'ERROR',
      requestId,
      error: err instanceof Error ? err.message : String(err),
    });
  }
};
