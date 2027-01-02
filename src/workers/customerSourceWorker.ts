/// <reference lib="webworker" />
import { normalizeWhitespace } from '../utils/formatters';
import { normalizeValidMsisdn } from '../utils/msisdn';
import {
  cleanCustomerSourceHeader,
  findCustomerSourceLeadSourceIndex,
  findCustomerSourceMsisdnIndex,
  findCustomerSourceStatusDetailsIndex,
  getSheetDenseRows,
  MAX_CUSTOMER_SOURCE_HEADER_PROBE_ROWS,
  orderCustomerSourceSheetNames,
  pickCustomerSourceHeaderRowIndex,
  resolveCustomerSourceColumns,
  type CustomerSourceRole,
  type DenseOrSparseSheetCell,
} from '../utils/customerSourceShared';

interface ParseRequestMsg {
  type: 'PARSE_CUSTOMER_SOURCE';
  requestId: number;
  file: File;
  roleHint?: CustomerSourceRole;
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
              ? rows[i].map((c) => cleanCustomerSourceHeader(c ?? ''))
              : [];
            headerBuffer.push(row);
            startIdx = i + 1;
            const hasPair =
              findCustomerSourceMsisdnIndex(row) >= 0 &&
              (findCustomerSourceLeadSourceIndex(row) >= 0 ||
                findCustomerSourceStatusDetailsIndex(row) >= 0);
            if (hasPair || headerBuffer.length >= MAX_CUSTOMER_SOURCE_HEADER_PROBE_ROWS) {
              break;
            }
          }

          if (headerBuffer.length === 0) {
            fail(new Error(`File "${file.name}" is empty.`), parser);
            return;
          }

          const headerRowIdx = pickCustomerSourceHeaderRowIndex(headerBuffer);
          const headers = (headerBuffer[headerRowIdx] ?? []).map((h) =>
            cleanCustomerSourceHeader(h)
          );
          try {
            resolvedMeta = resolveCustomerSourceColumns(
              headers,
              roleHint,
              file.name,
              `headers: ${headers.filter(Boolean).slice(0, 12).join(', ') || 'none'}`
            );
          } catch (err) {
            console.warn('[customerSourceWorker] CSV column validation failed', {
              fileName: file.name,
              roleHint,
              headerRow: headerRowIdx + 1,
              detectedHeaders: headers.filter(Boolean).slice(0, 20),
            });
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
          const headerRowIdx = pickCustomerSourceHeaderRowIndex(headerBuffer);
          const headers = (headerBuffer[headerRowIdx] ?? []).map((h) =>
            cleanCustomerSourceHeader(h)
          );
          try {
            resolvedMeta = resolveCustomerSourceColumns(
              headers,
              roleHint,
              file.name,
              `headers: ${headers.filter(Boolean).slice(0, 12).join(', ') || 'none'}`
            );
          } catch (err) {
            console.warn('[customerSourceWorker] CSV column validation failed on complete', {
              fileName: file.name,
              roleHint,
              headerRow: headerRowIdx + 1,
              detectedHeaders: headers.filter(Boolean).slice(0, 20),
            });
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

  const orderedSheets = orderCustomerSourceSheetNames(wb.SheetNames, roleHint);
  const sheetDiagnostics: Array<{
    sheetName: string;
    ref: string;
    headerRow: number;
    headers: string[];
    reason: string;
  }> = [];
  let lastError: Error | null = null;

  for (const sheetName of orderedSheets) {
    const ws = wb.Sheets[sheetName] as Record<string, unknown> | undefined;
    if (!ws) continue;

    const denseData = getSheetDenseRows(ws);
    let startR = 0;
    let endR = -1;
    let startC = 0;
    let endC = -1;

    if (ws['!ref'] && typeof ws['!ref'] === 'string') {
      const rng = XLSX.utils.decode_range(ws['!ref']);
      startR = rng.s.r;
      endR = rng.e.r;
      startC = rng.s.c;
      endC = rng.e.c;
    } else if (denseData && denseData.length > 0) {
      endR = denseData.length - 1;
      for (let r = 0; r < Math.min(denseData.length, MAX_CUSTOMER_SOURCE_HEADER_PROBE_ROWS); r++) {
        const len = denseData[r]?.length ?? 0;
        if (len - 1 > endC) endC = len - 1;
      }
    } else {
      sheetDiagnostics.push({
        sheetName,
        ref: 'none',
        headerRow: 0,
        headers: [],
        reason: 'Empty sheet / missing range',
      });
      continue;
    }

    if (denseData && denseData.length - 1 > endR) {
      endR = denseData.length - 1;
    }

    const probeLimit = Math.min(endR, startR + MAX_CUSTOMER_SOURCE_HEADER_PROBE_ROWS - 1);
    let maxProbeCol = endC;
    if (denseData) {
      for (let r = startR; r <= probeLimit; r++) {
        const rowLen = denseData[r]?.length ?? 0;
        if (rowLen - 1 > maxProbeCol) maxProbeCol = rowLen - 1;
      }
    }

    const colCount = Math.max(0, maxProbeCol - startC + 1);
    if (colCount === 0 || endR < startR) {
      sheetDiagnostics.push({
        sheetName,
        ref: typeof ws['!ref'] === 'string' ? ws['!ref'] : 'dense',
        headerRow: 0,
        headers: [],
        reason: '0 columns or rows',
      });
      continue;
    }

    const readCell = (r: number, c: number): DenseOrSparseSheetCell | undefined => {
      if (denseData) {
        return denseData[r]?.[c];
      }
      return ws[XLSX.utils.encode_cell({ r, c })] as DenseOrSparseSheetCell | undefined;
    };

    const probeGrid: string[][] = [];
    for (let r = startR; r <= probeLimit; r++) {
      const rowArr: string[] = [];
      for (let c = 0; c < colCount; c++) {
        const cell = readCell(r, startC + c);
        const raw =
          cell && cell.v !== undefined && cell.v !== null
            ? String(cell.v)
            : cell?.w ?? '';
        rowArr.push(cleanCustomerSourceHeader(raw));
      }
      probeGrid.push(rowArr);
    }

    const relHeaderIdx = pickCustomerSourceHeaderRowIndex(probeGrid);
    const headers = probeGrid[relHeaderIdx] ?? [];
    let resolvedMeta: {
      role: CustomerSourceRole;
      msisdnIdx: number;
      valueIdx: number;
      sourceColumnName: string;
    };
    try {
      resolvedMeta = resolveCustomerSourceColumns(headers, roleHint, file.name);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      lastError = err instanceof Error ? err : new Error(msg);
      sheetDiagnostics.push({
        sheetName,
        ref: typeof ws['!ref'] === 'string' ? ws['!ref'] : 'dense',
        headerRow: startR + relHeaderIdx + 1,
        headers: headers.filter(Boolean).slice(0, 15),
        reason: msg,
      });
      continue;
    }

    const absHeaderRow = startR + relHeaderIdx;
    const absMsisdnCol = startC + resolvedMeta.msisdnIdx;
    const absValueCol = startC + resolvedMeta.valueIdx;

    const msisdns: number[] = [];
    const values: string[] = [];
    let rawRowCount = 0;
    let droppedInvalidMsisdn = 0;
    const totalRows = Math.max(1, endR - absHeaderRow);
    let lastEmit = performance.now();

    for (let r = absHeaderRow + 1; r <= endR; r++) {
      const denseRow = denseData ? denseData[r] : undefined;
      const mCell = denseData
        ? denseRow?.[absMsisdnCol]
        : (ws[XLSX.utils.encode_cell({ r, c: absMsisdnCol })] as DenseOrSparseSheetCell | undefined);
      const vCell = denseData
        ? denseRow?.[absValueCol]
        : (ws[XLSX.utils.encode_cell({ r, c: absValueCol })] as DenseOrSparseSheetCell | undefined);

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

  console.warn('[customerSourceWorker] Failed to locate required columns in workbook', {
    fileName: file.name,
    roleHint,
    sheetNames: wb.SheetNames,
    sheetDiagnostics,
  });

  const diagSummary = sheetDiagnostics
    .map(
      (d) =>
        `${d.sheetName} [row ${d.headerRow}]: ${d.headers.length > 0 ? d.headers.slice(0, 8).join(', ') : d.reason}`
    )
    .join(' | ');
  if (lastError) {
    throw new Error(
      diagSummary ? `${lastError.message} (Sheets scanned: ${diagSummary})` : lastError.message
    );
  }
  throw new Error(
    `Workbook "${file.name}" has no matching columns.${diagSummary ? ` (Sheets scanned: ${diagSummary})` : ''}`
  );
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
