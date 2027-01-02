/// <reference lib="webworker" />
import {
  parseSingleTsWorkbookFile,
  type ParsedTsSheetEntry,
} from '../utils/tsCallDetailsCombiner';

interface ParseTsFileRequest {
  type: 'PARSE_TS_FILE';
  taskId: number;
  file: File;
  ext: 'xlsx' | 'xls' | 'csv';
}

let cachedXlsx: typeof import('xlsx') | null = null;
let cachedPapa: typeof import('papaparse') | null = null;

async function ensureXlsx(): Promise<typeof import('xlsx')> {
  if (cachedXlsx) return cachedXlsx;
  const mod = await import('xlsx');
  cachedXlsx = (mod as unknown as { utils?: unknown }).utils
    ? mod
    : (mod as unknown as { default: typeof import('xlsx') }).default;
  return cachedXlsx;
}

async function ensurePapa(): Promise<typeof import('papaparse')> {
  if (cachedPapa) return cachedPapa;
  const mod = await import('papaparse');
  cachedPapa =
    typeof (mod as unknown as { parse?: unknown }).parse === 'function'
      ? mod
      : (mod as unknown as { default: typeof import('papaparse') }).default;
  return cachedPapa;
}

self.onmessage = async (e: MessageEvent<ParseTsFileRequest>) => {
  const msg = e.data;
  if (!msg || msg.type !== 'PARSE_TS_FILE') return;

  const { taskId, file, ext } = msg;
  let lastProgressEmit = 0;

  try {
    const libs =
      ext === 'csv'
        ? { XLSX: null, Papa: await ensurePapa() }
        : { XLSX: await ensureXlsx(), Papa: null };

    const sheetsToAdd: ParsedTsSheetEntry[] = await parseSingleTsWorkbookFile(
      file,
      ext,
      libs,
      (percent, approxRows = 0) => {
        const now = performance.now();
        if (percent < 99 && now - lastProgressEmit < 80) return;
        lastProgressEmit = now;
        self.postMessage({
          type: 'PROGRESS',
          taskId,
          percent,
          approxRows,
        });
      },
      undefined,
      false
    );

    self.postMessage({
      type: 'DONE',
      taskId,
      sheetsToAdd,
      error: null,
    });
  } catch (err) {
    self.postMessage({
      type: 'DONE',
      taskId,
      sheetsToAdd: [],
      error: err instanceof Error ? err.message : String(err),
    });
  }
};
