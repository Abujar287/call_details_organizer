import {
  ColumnConfig,
  CombinedAutoFixOptions,
  CombinedErrorRow,
  CombinerFileItem,
  CustomerMappingRecentRangeConfig,
  ErrorColumnSummary,
  ErrorFileSummary,
  ErrorHandlingStrategy,
  FileFormatReport,
  FixAllSummary,
  RowOverrideMap,
  UniqueWrapupItem,
  WrapupMapping,
} from '../types/schema';
import {
  buildMergedUnifiedColumns,
  canonicalizeUnifiedHeaders,
  describeColumnTargetFormat,
  formatTimestampUtc,
  normalizeHeaderKey,
} from './typeEngine';
import { escapeCsvCell } from './formatters';

export interface CachedCombinerMeta {
  id: string;
  fileName: string;
  fileSize: number;
  ext: 'csv' | 'xlsx' | 'xls';
  headers: string[];
  delimiter: string;
  headerEndByte: number;
  msisdnColIndex: number;
  checkpoints: number[];
  checkpointPhysicalRows: number[];
  rowCount: number;
  sampleRows: string[][];
  formatReport: FileFormatReport;
  minDate?: string | null;
  maxDate?: string | null;
  minTimestamp?: number | null;
  maxTimestamp?: number | null;
}

export interface InspectBatchProgress {
  completedFiles: number;
  totalFiles: number;
  rowsLoaded: number;
  percent: number;
}

export interface InspectFileUpdate {
  id: string;
  status: 'queued' | 'reading' | 'done' | 'error';
  progress: number;
  rowCount?: number;
  headers?: string[];
  formatReport?: FileFormatReport;
  minDate?: string | null;
  maxDate?: string | null;
  minTimestamp?: number | null;
  maxTimestamp?: number | null;
  error?: string;
}

const combinerIndexCache = new Map<string, CachedCombinerMeta>();

let activeRunToken = 0;
let isPoolBusy = false;
let warmWorkers: Worker[] = [];

function getConcurrencyLimit(taskCount: number, maxCap = 12): number {
  const cores = typeof navigator !== 'undefined' && navigator.hardwareConcurrency
    ? navigator.hardwareConcurrency
    : 4;
  const target = Math.min(Math.max(2, cores - 1), maxCap);
  return Math.max(1, Math.min(target, taskCount));
}

function createPoolWorker(): Worker {
  return new Worker(new URL('../workers/dataWorker.ts', import.meta.url), {
    type: 'module',
  });
}

function terminatePoolWorkers(workers: Worker[]) {
  for (const w of workers) {
    try {
      w.onmessage = null;
      w.onerror = null;
      w.terminate();
    } catch {
      // Ignore termination errors
    }
  }
}

export function clearCombinerPoolCache(id?: string) {
  if (id) {
    combinerIndexCache.delete(id);
  } else {
    combinerIndexCache.clear();
  }
}

export function destroyCombinerPool() {
  activeRunToken++;
  isPoolBusy = false;
  if (warmWorkers.length > 0) {
    terminatePoolWorkers(warmWorkers);
    warmWorkers = [];
  }
}

export function getCachedCombinerMeta(id: string): CachedCombinerMeta | undefined {
  return combinerIndexCache.get(id);
}

function beginPoolToken(): number {
  if (isPoolBusy) {
    destroyCombinerPool();
  }
  isPoolBusy = true;
  return ++activeRunToken;
}

function getWarmWorkers(count: number): Worker[] {
  while (warmWorkers.length < count) {
    warmWorkers.push(createPoolWorker());
  }
  return warmWorkers.slice(0, count);
}

function releasePoolWorkers(token: number, workers: Worker[]) {
  for (const w of workers) {
    w.onmessage = null;
    w.onerror = null;
  }
  if (token === activeRunToken) {
    isPoolBusy = false;
  }
}

async function readCsvHeaderEndByteQuick(file: File): Promise<number> {
  const probeSize = Math.min(file.size, 262_144);
  if (probeSize <= 0) return 0;
  const bytes = new Uint8Array(await file.slice(0, probeSize).arrayBuffer());
  let bomLen = 0;
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    bomLen = 3;
  } else if (
    bytes.length >= 2 &&
    ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff))
  ) {
    bomLen = 2;
  }
  let inQuotes = false;
  for (let i = bomLen; i < bytes.length; i++) {
    const b = bytes[i];
    if (b === 34) inQuotes = !inQuotes;
    else if (b === 10 && !inQuotes) return i + 1;
  }
  return bytes.length;
}

function extractFileOverrides(
  overrides: RowOverrideMap | undefined,
  fileId: string
): Record<number, Record<number, string>> | undefined {
  if (!overrides) return undefined;
  const prefix = `${fileId}:`;
  let out: Record<number, Record<number, string>> | undefined;
  for (const key in overrides) {
    if (key.startsWith(prefix)) {
      const idx = Number(key.slice(prefix.length));
      if (Number.isInteger(idx)) {
        if (!out) out = {};
        out[idx] = overrides[key];
      }
    }
  }
  return out;
}

function sampleRowsHaveNewlines(sampleRows?: string[][]): boolean {
  if (!sampleRows || sampleRows.length === 0) return false;
  for (let r = 0; r < sampleRows.length; r++) {
    const row = sampleRows[r];
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (cell && (cell.includes('\n') || cell.includes('\r'))) return true;
    }
  }
  return false;
}

async function readCsvHeadQuick(file: File): Promise<{ headers: string[]; sampleRows: string[][] }> {
  const slice = await file.slice(0, Math.min(file.size, 262_144)).arrayBuffer();
  const bytes = new Uint8Array(slice);
  let bomLen = 0;
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    bomLen = 3;
  } else if (
    bytes.length >= 2 &&
    ((bytes[0] === 0xff && bytes[1] === 0xfe) || (bytes[0] === 0xfe && bytes[1] === 0xff))
  ) {
    bomLen = 2;
  }
  const text = new TextDecoder('utf-8').decode(bytes.subarray(bomLen));
  const PapaMod = await import('papaparse');
  const Papa = (PapaMod.default ?? PapaMod) as typeof PapaMod;
  const parsed = Papa.parse<string[]>(text, {
    header: false,
    skipEmptyLines: true,
    dynamicTyping: false,
  });
  if (file.size > 262_144 && parsed.data.length > 1) {
    parsed.data.pop();
  }
  const headers = (parsed.data[0] ?? []).map(
    (h, i) => (h ?? '').replace(/^\uFEFF/, '').trim() || `Column ${i + 1}`
  );
  return {
    headers,
    sampleRows: parsed.data.slice(1, 121),
  };
}

async function buildUnifiedHeaderPlan(
  files: CombinerFileItem[],
  applyRules: boolean,
  customColumns?: ColumnConfig[]
): Promise<{
  unifiedHeaders: string[];
  baseColumns: ColumnConfig[];
}> {
  const rawCollected: string[] = [];
  const rawKeyMap = new Map<string, number>();
  let firstFileHeaders: string[] = [];
  let firstSamples: string[][] = [];

  for (let i = 0; i < files.length; i++) {
    const item = files[i];
    const cached = combinerIndexCache.get(item.id);
    let headers: string[] | undefined =
      cached && cached.fileSize === item.file.size && cached.fileName === item.file.name
        ? cached.headers
        : item.headers;

    if (!headers || headers.length === 0) {
      if (item.fileExt === 'csv') {
        const quick = await readCsvHeadQuick(item.file);
        headers = quick.headers;
        if (i === 0) firstSamples = quick.sampleRows;
      } else {
        headers = [];
      }
    } else if (i === 0 && cached) {
      firstSamples = cached.sampleRows;
    }

    if (i === 0) {
      firstFileHeaders = headers;
    }

    for (const h of headers) {
      const k = normalizeHeaderKey(h) || h.toLowerCase();
      if (!rawKeyMap.has(k)) {
        rawKeyMap.set(k, rawCollected.length);
        rawCollected.push(h);
      }
    }
  }

  const unifiedHeaders = canonicalizeUnifiedHeaders(rawCollected);
  let alignedFirstSamples = firstSamples;
  if (firstSamples.length > 0 && firstFileHeaders.length > 0) {
    const unifiedKeyToIndex = new Map<string, number>();
    unifiedHeaders.forEach((h, idx) => {
      const k = normalizeHeaderKey(h) || h.toLowerCase();
      if (!unifiedKeyToIndex.has(k)) unifiedKeyToIndex.set(k, idx);
    });
    const firstToUnified = firstFileHeaders.map(
      (h) => unifiedKeyToIndex.get(normalizeHeaderKey(h) || h.toLowerCase()) ?? -1
    );
    const totalCols = unifiedHeaders.length;
    alignedFirstSamples = firstSamples.map((row) => {
      const out = new Array<string>(totalCols).fill('');
      for (let c = 0; c < firstToUnified.length; c++) {
        const t = firstToUnified[c];
        if (t >= 0) out[t] = row[c] ?? '';
      }
      return out;
    });
  }

  const baseColumns: ColumnConfig[] = buildMergedUnifiedColumns(
    unifiedHeaders,
    alignedFirstSamples,
    files[0]?.file.name,
    applyRules,
    customColumns
  );

  return { unifiedHeaders, baseColumns };
}

/**
 * Parallel batch file inspection (row count + 15-col format check + CSV checkpoints)
 * across a worker pool, with accurate byte-weighted aggregate progress %.
 */
export async function runPooledInspect(
  items: { id: string; file: File }[],
  callbacks: {
    onFileProgress: (update: InspectFileUpdate) => void;
    onBatchProgress: (progress: InspectBatchProgress) => void;
    onComplete: (summary: {
      totalFiles: number;
      successCount: number;
      errorCount: number;
      totalRows: number;
      cachedMetas: CachedCombinerMeta[];
      failedFiles: { fileName: string; error: string }[];
    }) => void;
    onError: (message: string) => void;
  }
): Promise<void> {
  if (items.length === 0) return;

  const token = beginPoolToken();
  const poolSize = getConcurrencyLimit(items.length, 10);
  const workers = getWarmWorkers(poolSize);

  const totalBytes = Math.max(1, items.reduce((s, it) => s + it.file.size, 0));
  const fileBytesDone = new Float64Array(items.length);
  const fileRowsCount = new Float64Array(items.length);
  const idToIndex = new Map<string, number>();
  items.forEach((it, idx) => idToIndex.set(it.id, idx));

  const taskMeta = new Map<
    number,
    {
      index: number;
      resolve: (res: { ok: boolean; cachedIndex?: CachedCombinerMeta; error?: string }) => void;
    }
  >();

  let nextTaskId = 1;
  let completedFiles = 0;
  let successCount = 0;
  let errorCount = 0;
  let totalRows = 0;
  let maxPct = 0;
  let lastEmit = 0;
  const cachedMetas: CachedCombinerMeta[] = [];
  const failedFiles: { fileName: string; error: string }[] = [];

  const emitBatch = (force = false) => {
    if (token !== activeRunToken) return;
    const now = performance.now();
    if (!force && now - lastEmit < 80) return;
    lastEmit = now;

    let bytesSum = 0;
    let rowsSum = 0;
    for (let i = 0; i < items.length; i++) {
      bytesSum += fileBytesDone[i];
      rowsSum += fileRowsCount[i];
    }
    const rawPct = Math.round(((bytesSum / totalBytes) * 100) * 100) / 100;
    const pct = completedFiles >= items.length ? 100 : Math.min(99, Math.max(maxPct, rawPct));
    maxPct = pct;

    callbacks.onBatchProgress({
      completedFiles,
      totalFiles: items.length,
      rowsLoaded: rowsSum,
      percent: pct,
    });
  };

  for (const worker of workers) {
    worker.onmessage = (e: MessageEvent) => {
      if (token !== activeRunToken) return;
      const msg = e.data;
      if (msg.type === 'FILE_INSPECT_PROGRESS') {
        const idx = idToIndex.get(msg.id);
        if (idx !== undefined) {
          const item = items[idx];
          const frac = Math.max(0, Math.min(1, (msg.progress ?? 0) / 100));
          const estBytes = msg.status === 'done' || msg.status === 'error'
            ? item.file.size
            : Math.round(frac * item.file.size);
          if (estBytes > fileBytesDone[idx]) fileBytesDone[idx] = estBytes;
          if (msg.rowCount !== undefined) fileRowsCount[idx] = msg.rowCount;
          emitBatch(false);
        }
        callbacks.onFileProgress({
          id: msg.id,
          status: msg.status,
          progress: msg.progress,
          rowCount: msg.rowCount,
          headers: msg.headers,
          formatReport: msg.formatReport,
          minDate: msg.minDate,
          maxDate: msg.maxDate,
          minTimestamp: msg.minTimestamp,
          maxTimestamp: msg.maxTimestamp,
          error: msg.error,
        });
      } else if (msg.type === 'POOL_TASK_DONE') {
        const entry = taskMeta.get(msg.taskId);
        if (entry) {
          taskMeta.delete(msg.taskId);
          entry.resolve({
            ok: Boolean(msg.ok),
            cachedIndex: msg.cachedIndex,
            error: msg.error,
          });
        }
      }
    };

    worker.onerror = (err) => {
      if (token !== activeRunToken) return;
      callbacks.onError(err.message || 'Worker error while inspecting files.');
    };
  }

  emitBatch(true);

  let cursor = 0;
  const runWorkerLoop = async (worker: Worker) => {
    while (token === activeRunToken && cursor < items.length) {
      const idx = cursor++;
      const item = items[idx];
      const taskId = nextTaskId++;

      const res = await new Promise<{
        ok: boolean;
        cachedIndex?: CachedCombinerMeta;
        error?: string;
      }>((resolve) => {
        taskMeta.set(taskId, { index: idx, resolve });
        worker.postMessage({
          type: 'POOL_INSPECT_FILE',
          taskId,
          id: item.id,
          file: item.file,
        });
      });

      if (token !== activeRunToken) return;
      completedFiles++;
      fileBytesDone[idx] = item.file.size;

      if (res.ok && res.cachedIndex) {
        successCount++;
        totalRows += res.cachedIndex.rowCount;
        fileRowsCount[idx] = res.cachedIndex.rowCount;
        combinerIndexCache.set(item.id, res.cachedIndex);
        cachedMetas.push(res.cachedIndex);
      } else {
        errorCount++;
        const errMsg = res.error || 'Unable to read file';
        failedFiles.push({ fileName: item.file.name, error: errMsg });
        callbacks.onFileProgress({
          id: item.id,
          status: 'error',
          progress: 100,
          error: errMsg,
        });
      }
      emitBatch(true);
    }
  };

  try {
    await Promise.all(workers.map((w) => runWorkerLoop(w)));
    if (token !== activeRunToken) return;
    callbacks.onComplete({
      totalFiles: items.length,
      successCount,
      errorCount,
      totalRows,
      cachedMetas,
      failedFiles,
    });
  } catch (err) {
    if (token !== activeRunToken) return;
    callbacks.onError(err instanceof Error ? err.message : 'Inspection failed.');
  } finally {
    releasePoolWorkers(token, workers);
  }
}

/**
 * Multi-core Customer Mapping aggregation across up to 40+ large files (~32M rows).
 * Each worker computes partial MSISDN buckets in parallel and transfers packed Uint32Arrays
 * back zero-copy; merged store is then transferred once to primaryWorker for sorting/paging/export.
 */
export async function runPooledCustomerMapping(params: {
  files: CombinerFileItem[];
  applyRules: boolean;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  primaryWorker: Worker;
  recentRangeConfig?: CustomerMappingRecentRangeConfig | null;
  onProgress: (prog: {
    phase: string;
    rowsProcessed: number;
    uniqueCustomers: number;
    percent: number;
    filesDone: number;
    totalFiles: number;
  }) => void;
  onError: (message: string) => void;
}): Promise<void> {
  const {
    files,
    applyRules,
    overrides,
    wrapupMap,
    primaryWorker,
    recentRangeConfig = null,
    onProgress,
    onError,
  } = params;
  if (files.length === 0) return;

  const token = beginPoolToken();
  let workers: Worker[] = [];

  try {
    onProgress({
      phase: 'Preparing parallel slices…',
      rowsProcessed: 0,
      uniqueCustomers: 0,
      percent: 2,
      filesDone: 0,
      totalFiles: files.length,
    });

    const { unifiedHeaders, baseColumns } = await buildUnifiedHeaderPlan(files, applyRules);
    if (token !== activeRunToken) return;

    const cores = typeof navigator !== 'undefined' && navigator.hardwareConcurrency
      ? navigator.hardwareConcurrency
      : 4;
    const maxWorkers = Math.min(Math.max(2, cores - 1), 12);

    let totalCsvBytes = 0;
    for (let i = 0; i < files.length; i++) {
      if (files[i].fileExt === 'csv') totalCsvBytes += files[i].file.size;
    }

    // With many files (e.g. 60 files × 800k+ rows), assign 1 whole file per worker task to avoid
    // doubling merge chunks & IPC overhead. Only byte-slice when there are fewer files than 2× threads.
    const shouldSplitLargeCsv = files.length < maxWorkers * 2;
    const MIN_SPLIT_SIZE = 12 * 1024 * 1024; // 12 MB
    const MAX_SLICE_BYTES = 48 * 1024 * 1024; // 48 MB
    const targetSliceBytes = Math.max(
      MIN_SPLIT_SIZE,
      Math.min(MAX_SLICE_BYTES, Math.ceil(totalCsvBytes / Math.max(1, maxWorkers * 2)))
    );

    interface MapSliceTask {
      taskIdx: number;
      fileIdx: number;
      item: CombinerFileItem;
      cachedMeta?: CachedCombinerMeta;
      fileOverrides?: Record<number, Record<number, string>>;
      byteRangeStart?: number;
      byteRangeEnd?: number;
      rangeBytes: number;
    }

    const tasks: MapSliceTask[] = [];
    const fileTotalSlices = new Int32Array(files.length);
    const fileDoneSlices = new Int32Array(files.length);

    for (let fIdx = 0; fIdx < files.length; fIdx++) {
      const item = files[fIdx];
      const cachedMeta = combinerIndexCache.get(item.id);
      const fileOverrides = extractFileOverrides(overrides, item.id);
      const hasFileOv = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);

      if (shouldSplitLargeCsv && item.fileExt === 'csv' && !hasFileOv && item.file.size > targetSliceBytes * 1.15) {
        const headerEnd =
          cachedMeta && cachedMeta.fileSize === item.file.size && cachedMeta.fileName === item.file.name
            ? cachedMeta.headerEndByte
            : await readCsvHeaderEndByteQuick(item.file);
        if (token !== activeRunToken) return;

        const dataBytes = Math.max(0, item.file.size - headerEnd);
        const sliceCount = Math.max(1, Math.min(32, Math.ceil(dataBytes / targetSliceBytes)));
        if (sliceCount > 1 && dataBytes > 0) {
          const step = Math.ceil(dataBytes / sliceCount);
          let created = 0;
          for (let s = 0; s < sliceCount; s++) {
            const start = headerEnd + s * step;
            const end = s === sliceCount - 1 ? item.file.size : Math.min(item.file.size, headerEnd + (s + 1) * step);
            if (start >= end) continue;
            created++;
            tasks.push({
              taskIdx: tasks.length,
              fileIdx: fIdx,
              item,
              cachedMeta,
              fileOverrides,
              byteRangeStart: start,
              byteRangeEnd: end,
              rangeBytes: end - start,
            });
          }
          fileTotalSlices[fIdx] = Math.max(1, created);
          continue;
        }
      }

      fileTotalSlices[fIdx] = 1;
      tasks.push({
        taskIdx: tasks.length,
        fileIdx: fIdx,
        item,
        cachedMeta,
        fileOverrides,
        rangeBytes: Math.max(1, item.file.size),
      });
    }

    const poolSize = getConcurrencyLimit(tasks.length, 12);
    workers = getWarmWorkers(poolSize);

    // Initialize off-main-thread streaming accumulator on primaryWorker
    primaryWorker.postMessage({
      type: 'BEGIN_CUSTOMER_MAPPING_MERGE',
      recentRangeConfig,
    });

    const totalTaskBytes = Math.max(1, tasks.reduce((s, t) => s + t.rangeBytes, 0));
    const taskBytesDone = new Float64Array(tasks.length);
    const taskRowsDone = new Float64Array(tasks.length);
    let maxUniqueHint = 0;

    interface TaskResult {
      ok: boolean;
      error?: string;
      rowsProcessed?: number;
      count?: number;
      fileIndex?: number;
      msisdnNumsBuf?: ArrayBuffer;
      overflowIndices?: number[];
      overflowStrs?: string[];
      packedBuf?: ArrayBuffer;
      dialDatesBuf?: ArrayBuffer;
      talkingDatesBuf?: ArrayBuffer;
      totalTalkSecBuf?: ArrayBuffer;
      recentTotalTalkSecBuf?: ArrayBuffer;
      minObservedDateMs?: number | null;
      maxObservedDateMs?: number | null;
      localDuplicates?: number;
      uniqueRowHashesBuf?: ArrayBuffer;
      inputStatusIdsBuf?: ArrayBuffer;
      inputStatusTable?: string[];
    }

    const pending = new Map<
      number,
      { taskIdx: number; resolve: (res: TaskResult) => void }
    >();
    let nextTaskId = 1;
    let filesDone = 0;
    let slicesDone = 0;
    let maxPct = 2;
    let lastEmit = 0;

    const emitProgress = (label: string, force = false) => {
      if (token !== activeRunToken) return;
      const now = performance.now();
      if (!force && now - lastEmit < 80) return;
      lastEmit = now;

      let bytesSum = 0;
      let rowsSum = 0;
      for (let i = 0; i < tasks.length; i++) {
        bytesSum += taskBytesDone[i];
        rowsSum += taskRowsDone[i];
      }
      const rawPct = Math.round((3 + (bytesSum / totalTaskBytes) * 91) * 100) / 100;
      const pct = Math.min(95, Math.max(maxPct, rawPct));
      maxPct = pct;

      onProgress({
        phase: label,
        rowsProcessed: rowsSum,
        uniqueCustomers: maxUniqueHint,
        percent: pct,
        filesDone,
        totalFiles: files.length,
      });
    };

    for (const worker of workers) {
      worker.onmessage = (e: MessageEvent) => {
        if (token !== activeRunToken) return;
        const msg = e.data;
        if (msg.type === 'POOL_TASK_PROGRESS') {
          const entry = pending.get(msg.taskId);
          if (entry) {
            const tIdx = entry.taskIdx;
            const maxBytes = tasks[tIdx].rangeBytes;
            const bd = Math.min(maxBytes, msg.bytesDone ?? 0);
            if (bd > taskBytesDone[tIdx]) taskBytesDone[tIdx] = bd;
            if ((msg.rowsCount ?? 0) > taskRowsDone[tIdx]) {
              taskRowsDone[tIdx] = msg.rowsCount;
            }
            if ((msg.extraCount ?? 0) > maxUniqueHint) {
              maxUniqueHint = msg.extraCount;
            }
            emitProgress(
              files.length === 1
                ? `Scanning ${files[0].file.name} (${slicesDone}/${tasks.length} slices · ${poolSize} threads)…`
                : `Analyzing (${filesDone}/${files.length} files · ${poolSize} threads)…`
            );
          }
        } else if (msg.type === 'POOL_TASK_DONE') {
          const entry = pending.get(msg.taskId);
          if (entry) {
            pending.delete(msg.taskId);
            entry.resolve(msg as TaskResult);
          }
        }
      };
      worker.onerror = (err) => {
        if (token !== activeRunToken) return;
        onError(err.message || 'Worker error during Customer Mapping.');
      };
    }

    let cursor = 0;
    let firstError: string | null = null;

    const runWorkerLoop = async (worker: Worker) => {
      while (token === activeRunToken && !firstError && cursor < tasks.length) {
        const taskIdx = cursor++;
        const task = tasks[taskIdx];
        const taskId = nextTaskId++;

        const res = await new Promise<TaskResult>((resolve) => {
          pending.set(taskId, { taskIdx, resolve });
          worker.postMessage({
            type: 'POOL_CUSTOMER_MAP_FILE',
            taskId,
            fileId: task.item.id,
            fileIndex: task.fileIdx,
            file: task.item.file,
            cachedMeta: task.cachedMeta,
            unifiedHeaders,
            baseColumns,
            applyRules,
            fileOverrides: task.fileOverrides,
            wrapupMap,
            recentStartMs: recentRangeConfig?.startDateMs ?? null,
            recentEndMs: recentRangeConfig?.endDateMs ?? null,
            byteRangeStart: task.byteRangeStart,
            byteRangeEnd: task.byteRangeEnd,
          });
        });

        if (token !== activeRunToken) return;
        if (!res.ok) {
          const rawErr = res.error || 'Failed mapping file';
          firstError = rawErr.startsWith('[') ? rawErr : `[${task.item.file.name}] ${rawErr}`;
          return;
        }

        taskBytesDone[taskIdx] = task.rangeBytes;
        taskRowsDone[taskIdx] = res.rowsProcessed ?? taskRowsDone[taskIdx];

        const localCount = res.count ?? 0;
        if (localCount > maxUniqueHint) maxUniqueHint = localCount;

        // Immediately forward zero-copy Float64 + Uint32 + row-hash buffers to primaryWorker background reducer
        if (
          (localCount > 0 && res.msisdnNumsBuf && res.packedBuf) ||
          (res.localDuplicates ?? 0) > 0 ||
          res.uniqueRowHashesBuf
        ) {
          const transferList: Transferable[] = [];
          if (res.msisdnNumsBuf) transferList.push(res.msisdnNumsBuf);
          if (res.packedBuf) transferList.push(res.packedBuf);
          if (res.dialDatesBuf) transferList.push(res.dialDatesBuf);
          if (res.talkingDatesBuf) transferList.push(res.talkingDatesBuf);
          if (res.totalTalkSecBuf) transferList.push(res.totalTalkSecBuf);
          if (res.recentTotalTalkSecBuf) transferList.push(res.recentTotalTalkSecBuf);
          if (res.uniqueRowHashesBuf) transferList.push(res.uniqueRowHashesBuf);
          if (res.inputStatusIdsBuf) transferList.push(res.inputStatusIdsBuf);
          primaryWorker.postMessage(
            {
              type: 'MERGE_CUSTOMER_MAP_CHUNK',
              count: localCount,
              fileIndex: task.fileIdx,
              msisdnNumsBuf: res.msisdnNumsBuf,
              overflowIndices: res.overflowIndices ?? [],
              overflowStrs: res.overflowStrs ?? [],
              packedBuf: res.packedBuf,
              dialDatesBuf: res.dialDatesBuf,
              talkingDatesBuf: res.talkingDatesBuf,
              totalTalkSecBuf: res.totalTalkSecBuf,
              recentTotalTalkSecBuf: res.recentTotalTalkSecBuf,
              minObservedDateMs: res.minObservedDateMs,
              maxObservedDateMs: res.maxObservedDateMs,
              localDuplicates: res.localDuplicates ?? 0,
              uniqueRowHashesBuf: res.uniqueRowHashesBuf,
              inputStatusIdsBuf: res.inputStatusIdsBuf,
              inputStatusTable: res.inputStatusTable,
            },
            transferList
          );
        }

        slicesDone++;
        fileDoneSlices[task.fileIdx]++;
        if (fileDoneSlices[task.fileIdx] >= fileTotalSlices[task.fileIdx]) {
          filesDone++;
        }

        emitProgress(
          files.length === 1
            ? `Scanning ${files[0].file.name} (${slicesDone}/${tasks.length} slices · ${poolSize} threads)…`
            : `Processed ${filesDone}/${files.length} files (${slicesDone}/${tasks.length} slices · ${poolSize} threads)`,
          true
        );
      }
    };

    await Promise.all(workers.map((w) => runWorkerLoop(w)));
    if (token !== activeRunToken) return;

    if (firstError) {
      onError(firstError);
      return;
    }

    let totalRowsSum = 0;
    for (let i = 0; i < tasks.length; i++) totalRowsSum += taskRowsDone[i];

    onProgress({
      phase: 'Finalizing & sorting customer summary…',
      rowsProcessed: totalRowsSum,
      uniqueCustomers: maxUniqueHint,
      percent: 96,
      filesDone: files.length,
      totalFiles: files.length,
    });

    primaryWorker.postMessage({ type: 'FINALIZE_CUSTOMER_MAPPING_STORE' });
  } catch (err) {
    if (token !== activeRunToken) return;
    onError(err instanceof Error ? err.message : 'Customer mapping failed.');
  } finally {
    releasePoolWorkers(token, workers);
  }
}

/**
 * Multi-core Errors Only validation scanner across all combined files.
 */
export async function runPooledScanErrors(params: {
  files: CombinerFileItem[];
  applyRules: boolean;
  globalStrategy: ErrorHandlingStrategy;
  customColumns?: ColumnConfig[];
  autoFix?: CombinedAutoFixOptions;
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  maxDisplayErrors?: number;
  onProgress: (prog: {
    phase: string;
    rowsScanned: number;
    errorsFound: number;
    percent: number;
    filesDone: number;
    totalFiles: number;
  }) => void;
  onComplete: (result: {
    headers: string[];
    columns: ColumnConfig[];
    errorRows: CombinedErrorRow[];
    totalErrors: number;
    totalRowsScanned: number;
    capped: boolean;
    fileErrorSummaries: ErrorFileSummary[];
    columnErrorSummaries: ErrorColumnSummary[];
  }) => void;
  onError: (message: string) => void;
}): Promise<void> {
  const {
    files,
    applyRules,
    globalStrategy,
    customColumns,
    autoFix,
    overrides,
    wrapupMap,
    maxDisplayErrors = 5_000,
    onProgress,
    onComplete,
    onError,
  } = params;

  if (files.length === 0) {
    onComplete({
      headers: [],
      columns: [],
      errorRows: [],
      totalErrors: 0,
      totalRowsScanned: 0,
      capped: false,
      fileErrorSummaries: [],
      columnErrorSummaries: [],
    });
    return;
  }

  const token = beginPoolToken();
  let workers: Worker[] = [];
  onProgress({
    phase: 'Starting multi-core validation…',
    rowsScanned: 0,
    errorsFound: 0,
    percent: 2,
    filesDone: 0,
    totalFiles: files.length,
  });

  const { unifiedHeaders, baseColumns } = await buildUnifiedHeaderPlan(
    files,
    applyRules,
    customColumns
  );
  if (token !== activeRunToken) {
    releasePoolWorkers(token, workers);
    return;
  }

  const poolSize = getConcurrencyLimit(files.length, 10);
  workers = getWarmWorkers(poolSize);

  const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
  const fileBytesDone = new Float64Array(files.length);
  const fileRowsDone = new Float64Array(files.length);
  const fileErrsDone = new Float64Array(files.length);

  interface ScanTaskResult {
    ok: boolean;
    error?: string;
    fileOrder: number;
    errorRows: CombinedErrorRow[];
    totalErrors: number;
    totalRowsScanned: number;
    columnErrorCounts?: number[];
  }

  const pending = new Map<
    number,
    { fileIdx: number; resolve: (res: ScanTaskResult) => void }
  >();
  let nextTaskId = 1;
  let filesDone = 0;
  let maxPct = 2;
  let lastEmit = 0;

  const emitProgress = (label: string, force = false) => {
    if (token !== activeRunToken) return;
    const now = performance.now();
    if (!force && now - lastEmit < 80) return;
    lastEmit = now;

    let bytesSum = 0;
    let rowsSum = 0;
    let errSum = 0;
    for (let i = 0; i < files.length; i++) {
      bytesSum += fileBytesDone[i];
      rowsSum += fileRowsDone[i];
      errSum += fileErrsDone[i];
    }
    const rawPct = Math.round((3 + (bytesSum / totalBytes) * 96) * 100) / 100;
    const pct = filesDone >= files.length ? 100 : Math.min(99, Math.max(maxPct, rawPct));
    maxPct = pct;

    onProgress({
      phase: label,
      rowsScanned: rowsSum,
      errorsFound: errSum,
      percent: pct,
      filesDone,
      totalFiles: files.length,
    });
  };

  for (const worker of workers) {
    worker.onmessage = (e: MessageEvent) => {
      if (token !== activeRunToken) return;
      const msg = e.data;
      if (msg.type === 'POOL_TASK_PROGRESS') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          const fIdx = entry.fileIdx;
          const fileSize = files[fIdx].file.size;
          const bd = Math.min(fileSize, msg.bytesDone ?? 0);
          if (bd > fileBytesDone[fIdx]) fileBytesDone[fIdx] = bd;
          if ((msg.rowsCount ?? 0) > fileRowsDone[fIdx]) fileRowsDone[fIdx] = msg.rowsCount;
          if ((msg.extraCount ?? 0) > fileErrsDone[fIdx]) fileErrsDone[fIdx] = msg.extraCount;
          emitProgress(`Validating (${filesDone}/${files.length} files · ${poolSize} threads)…`);
        }
      } else if (msg.type === 'POOL_TASK_DONE') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          pending.delete(msg.taskId);
          entry.resolve(msg as ScanTaskResult);
        }
      }
    };
    worker.onerror = (err) => {
      if (token !== activeRunToken) return;
      onError(err.message || 'Worker error while scanning errors.');
    };
  }

  let cursor = 0;
  let firstError: string | null = null;
  const perFileResults: ScanTaskResult[] = new Array(files.length);

  const runWorkerLoop = async (worker: Worker) => {
    while (token === activeRunToken && !firstError && cursor < files.length) {
      const fIdx = cursor++;
      const item = files[fIdx];
      const taskId = nextTaskId++;

      const res = await new Promise<ScanTaskResult>((resolve) => {
        pending.set(taskId, { fileIdx: fIdx, resolve });
        worker.postMessage({
          type: 'POOL_SCAN_ERRORS_FILE',
          taskId,
          fileId: item.id,
          fileOrder: fIdx + 1,
          file: item.file,
          cachedMeta: combinerIndexCache.get(item.id),
          unifiedHeaders,
          baseColumns,
          applyRules,
          globalStrategy,
          autoFix,
          fileOverrides: extractFileOverrides(overrides, item.id),
          wrapupMap,
          maxDisplayErrors,
        });
      });

      if (token !== activeRunToken) return;
      if (!res.ok) {
        const rawErr = res.error || 'Error scan failed';
        firstError = rawErr.startsWith('[') ? rawErr : `[${item.file.name}] ${rawErr}`;
        return;
      }

      fileBytesDone[fIdx] = item.file.size;
      fileRowsDone[fIdx] = res.totalRowsScanned;
      fileErrsDone[fIdx] = res.totalErrors;
      perFileResults[fIdx] = res;
      filesDone++;
      emitProgress(`Validated ${filesDone}/${files.length} files (${item.file.name})`, true);
    }
  };

  try {
    await Promise.all(workers.map((w) => runWorkerLoop(w)));
    if (token !== activeRunToken) return;
    if (firstError) {
      onError(firstError);
      return;
    }

    const errorRows: CombinedErrorRow[] = [];
    const seenKeys = new Set<string>();
    const fileErrorSummaries: ErrorFileSummary[] = [];
    const totalColCounts = new Array<number>(unifiedHeaders.length).fill(0);
    let totalErrors = 0;
    let totalRowsScanned = 0;
    let capped = false;

    for (let i = 0; i < files.length; i++) {
      const r = perFileResults[i];
      if (!r) continue;
      totalRowsScanned += r.totalRowsScanned;
      totalErrors += r.totalErrors;
      if (r.columnErrorCounts) {
        for (let c = 0; c < totalColCounts.length && c < r.columnErrorCounts.length; c++) {
          totalColCounts[c] += r.columnErrorCounts[c] ?? 0;
        }
      }
      fileErrorSummaries.push({
        fileId: files[i].id,
        fileName: files[i].file.name,
        fileOrder: i + 1,
        errorCount: r.totalErrors,
        rowsScanned: r.totalRowsScanned,
      });
      for (let j = 0; j < r.errorRows.length; j++) {
        const er = r.errorRows[j];
        if (seenKeys.has(er.key)) continue;
        seenKeys.add(er.key);
        if (errorRows.length < maxDisplayErrors) {
          errorRows.push(er);
        } else {
          capped = true;
          break;
        }
      }
      if (totalErrors > errorRows.length) capped = true;
    }

    const columnErrorSummaries: ErrorColumnSummary[] = [];
    for (let c = 0; c < baseColumns.length && c < totalColCounts.length; c++) {
      if (totalColCounts[c] > 0) {
        columnErrorSummaries.push({
          colIndex: c,
          colName: baseColumns[c].name,
          targetType: baseColumns[c].type,
          targetFormatLabel: describeColumnTargetFormat(baseColumns[c]),
          errorCount: totalColCounts[c],
        });
      }
    }
    columnErrorSummaries.sort((a, b) => b.errorCount - a.errorCount || a.colIndex - b.colIndex);

    onComplete({
      headers: unifiedHeaders,
      columns: baseColumns,
      errorRows,
      totalErrors,
      totalRowsScanned,
      capped,
      fileErrorSummaries,
      columnErrorSummaries,
    });
  } catch (err) {
    if (token !== activeRunToken) return;
    onError(err instanceof Error ? err.message : 'Validation failed.');
  } finally {
    releasePoolWorkers(token, workers);
  }
}

/**
 * Multi-core automatic Fix All Errors pass across all files in the combiner.
 * Mutates row cells using each column's configured target format & error strategy
 * and returns override patches + re-verified remaining errors.
 */
export async function runPooledFixAllErrors(params: {
  files: CombinerFileItem[];
  applyRules: boolean;
  globalStrategy: ErrorHandlingStrategy;
  customColumns?: ColumnConfig[];
  overrides?: RowOverrideMap;
  wrapupMap?: WrapupMapping;
  maxDisplayErrors?: number;
  onProgress: (prog: {
    phase: string;
    rowsScanned: number;
    fixedCells: number;
    percent: number;
    filesDone: number;
    totalFiles: number;
  }) => void;
  onComplete: (result: {
    headers: string[];
    columns: ColumnConfig[];
    overridesByFile: Array<{ fileId: string; patches: Array<[number, number, string]> }>;
    errorRows: CombinedErrorRow[];
    totalErrors: number;
    totalRowsScanned: number;
    capped: boolean;
    fileErrorSummaries: ErrorFileSummary[];
    columnErrorSummaries: ErrorColumnSummary[];
    summary: FixAllSummary;
  }) => void;
  onError: (message: string) => void;
}): Promise<void> {
  const {
    files,
    applyRules,
    globalStrategy,
    customColumns,
    overrides,
    wrapupMap,
    maxDisplayErrors = 5_000,
    onProgress,
    onComplete,
    onError,
  } = params;

  if (files.length === 0) {
    onComplete({
      headers: [],
      columns: [],
      overridesByFile: [],
      errorRows: [],
      totalErrors: 0,
      totalRowsScanned: 0,
      capped: false,
      fileErrorSummaries: [],
      columnErrorSummaries: [],
      summary: {
        fixedCellsCount: 0,
        fixedRowsCount: 0,
        columnFixCounts: [],
        remainingErrors: 0,
      },
    });
    return;
  }

  const token = beginPoolToken();
  let workers: Worker[] = [];
  onProgress({
    phase: 'Starting Fix All Errors across files…',
    rowsScanned: 0,
    fixedCells: 0,
    percent: 2,
    filesDone: 0,
    totalFiles: files.length,
  });

  const { unifiedHeaders, baseColumns } = await buildUnifiedHeaderPlan(
    files,
    applyRules,
    customColumns
  );
  if (token !== activeRunToken) {
    releasePoolWorkers(token, workers);
    return;
  }

  const poolSize = getConcurrencyLimit(files.length, 10);
  workers = getWarmWorkers(poolSize);

  const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
  const fileBytesDone = new Float64Array(files.length);
  const fileRowsDone = new Float64Array(files.length);
  const fileFixedDone = new Float64Array(files.length);

  interface FixTaskResult {
    ok: boolean;
    error?: string;
    fileId: string;
    fileOrder: number;
    overridesPatch: Array<[number, number, string]>;
    fixedCellsCount: number;
    fixedRowsCount: number;
    columnFixCounts: number[];
    remainingErrorRows: CombinedErrorRow[];
    remainingTotalErrors: number;
    remainingColumnErrorCounts: number[];
    totalRowsScanned: number;
  }

  const pending = new Map<
    number,
    { fileIdx: number; resolve: (res: FixTaskResult) => void }
  >();
  let nextTaskId = 1;
  let filesDone = 0;
  let maxPct = 2;
  let lastEmit = 0;

  const emitProgress = (label: string, force = false) => {
    if (token !== activeRunToken) return;
    const now = performance.now();
    if (!force && now - lastEmit < 80) return;
    lastEmit = now;

    let bytesSum = 0;
    let rowsSum = 0;
    let fixedSum = 0;
    for (let i = 0; i < files.length; i++) {
      bytesSum += fileBytesDone[i];
      rowsSum += fileRowsDone[i];
      fixedSum += fileFixedDone[i];
    }
    const rawPct = Math.round((3 + (bytesSum / totalBytes) * 96) * 100) / 100;
    const pct = filesDone >= files.length ? 100 : Math.min(99, Math.max(maxPct, rawPct));
    maxPct = pct;

    onProgress({
      phase: label,
      rowsScanned: rowsSum,
      fixedCells: fixedSum,
      percent: pct,
      filesDone,
      totalFiles: files.length,
    });
  };

  for (const worker of workers) {
    worker.onmessage = (e: MessageEvent) => {
      if (token !== activeRunToken) return;
      const msg = e.data;
      if (msg.type === 'POOL_TASK_PROGRESS') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          const fIdx = entry.fileIdx;
          const fileSize = files[fIdx].file.size;
          const bd = Math.min(fileSize, msg.bytesDone ?? 0);
          if (bd > fileBytesDone[fIdx]) fileBytesDone[fIdx] = bd;
          if ((msg.rowsCount ?? 0) > fileRowsDone[fIdx]) fileRowsDone[fIdx] = msg.rowsCount;
          if ((msg.extraCount ?? 0) > fileFixedDone[fIdx]) fileFixedDone[fIdx] = msg.extraCount;
          emitProgress(`Fixing (${filesDone}/${files.length} files · ${poolSize} threads)…`);
        }
      } else if (msg.type === 'POOL_TASK_DONE') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          pending.delete(msg.taskId);
          entry.resolve(msg as FixTaskResult);
        }
      }
    };
    worker.onerror = (err) => {
      if (token !== activeRunToken) return;
      onError(err.message || 'Worker error while fixing errors.');
    };
  }

  let cursor = 0;
  let firstError: string | null = null;
  const perFileResults: FixTaskResult[] = new Array(files.length);

  const runWorkerLoop = async (worker: Worker) => {
    while (token === activeRunToken && !firstError && cursor < files.length) {
      const fIdx = cursor++;
      const item = files[fIdx];
      const taskId = nextTaskId++;

      const res = await new Promise<FixTaskResult>((resolve) => {
        pending.set(taskId, { fileIdx: fIdx, resolve });
        worker.postMessage({
          type: 'POOL_FIX_ALL_ERRORS_FILE',
          taskId,
          fileId: item.id,
          fileOrder: fIdx + 1,
          file: item.file,
          cachedMeta: combinerIndexCache.get(item.id),
          unifiedHeaders,
          baseColumns,
          applyRules,
          globalStrategy,
          fileOverrides: extractFileOverrides(overrides, item.id),
          wrapupMap,
          maxDisplayErrors,
        });
      });

      if (token !== activeRunToken) return;
      if (!res.ok) {
        const rawErr = res.error || 'Fix all errors failed';
        firstError = rawErr.startsWith('[') ? rawErr : `[${item.file.name}] ${rawErr}`;
        return;
      }

      fileBytesDone[fIdx] = item.file.size;
      fileRowsDone[fIdx] = res.totalRowsScanned;
      fileFixedDone[fIdx] = res.fixedCellsCount;
      perFileResults[fIdx] = res;
      filesDone++;
      emitProgress(`Fixed ${filesDone}/${files.length} files (${item.file.name})`, true);
    }
  };

  try {
    await Promise.all(workers.map((w) => runWorkerLoop(w)));
    if (token !== activeRunToken) return;
    if (firstError) {
      onError(firstError);
      return;
    }

    const overridesByFile: Array<{ fileId: string; patches: Array<[number, number, string]> }> = [];
    const remainingErrorRows: CombinedErrorRow[] = [];
    const seenKeys = new Set<string>();
    const fileErrorSummaries: ErrorFileSummary[] = [];
    const totalFixedColCounts = new Array<number>(unifiedHeaders.length).fill(0);
    const totalRemainingColCounts = new Array<number>(unifiedHeaders.length).fill(0);
    let fixedCellsCount = 0;
    let fixedRowsCount = 0;
    let totalErrors = 0;
    let totalRowsScanned = 0;
    let capped = false;

    for (let i = 0; i < files.length; i++) {
      const r = perFileResults[i];
      if (!r) continue;
      totalRowsScanned += r.totalRowsScanned;
      fixedCellsCount += r.fixedCellsCount;
      fixedRowsCount += r.fixedRowsCount;
      totalErrors += r.remainingTotalErrors;
      if (r.overridesPatch.length > 0) {
        overridesByFile.push({ fileId: files[i].id, patches: r.overridesPatch });
      }
      for (let c = 0; c < unifiedHeaders.length; c++) {
        totalFixedColCounts[c] += r.columnFixCounts[c] ?? 0;
        totalRemainingColCounts[c] += r.remainingColumnErrorCounts[c] ?? 0;
      }
      fileErrorSummaries.push({
        fileId: files[i].id,
        fileName: files[i].file.name,
        fileOrder: i + 1,
        errorCount: r.remainingTotalErrors,
        rowsScanned: r.totalRowsScanned,
      });
      for (let j = 0; j < r.remainingErrorRows.length; j++) {
        const er = r.remainingErrorRows[j];
        if (seenKeys.has(er.key)) continue;
        seenKeys.add(er.key);
        if (remainingErrorRows.length < maxDisplayErrors) {
          remainingErrorRows.push(er);
        } else {
          capped = true;
          break;
        }
      }
      if (totalErrors > remainingErrorRows.length) capped = true;
    }

    const columnErrorSummaries: ErrorColumnSummary[] = [];
    const columnFixCounts: FixAllSummary['columnFixCounts'] = [];
    for (let c = 0; c < baseColumns.length && c < unifiedHeaders.length; c++) {
      if (totalRemainingColCounts[c] > 0) {
        columnErrorSummaries.push({
          colIndex: c,
          colName: baseColumns[c].name,
          targetType: baseColumns[c].type,
          targetFormatLabel: describeColumnTargetFormat(baseColumns[c]),
          errorCount: totalRemainingColCounts[c],
        });
      }
      if (totalFixedColCounts[c] > 0) {
        columnFixCounts.push({
          colIndex: c,
          colName: baseColumns[c].name,
          targetFormatLabel: describeColumnTargetFormat(baseColumns[c]),
          fixedCount: totalFixedColCounts[c],
        });
      }
    }
    columnErrorSummaries.sort((a, b) => b.errorCount - a.errorCount || a.colIndex - b.colIndex);
    columnFixCounts.sort((a, b) => b.fixedCount - a.fixedCount || a.colIndex - b.colIndex);

    onComplete({
      headers: unifiedHeaders,
      columns: baseColumns,
      overridesByFile,
      errorRows: remainingErrorRows,
      totalErrors,
      totalRowsScanned,
      capped,
      fileErrorSummaries,
      columnErrorSummaries,
      summary: {
        fixedCellsCount,
        fixedRowsCount,
        columnFixCounts,
        remainingErrors: totalErrors,
      },
    });
  } catch (err) {
    if (token !== activeRunToken) return;
    onError(err instanceof Error ? err.message : 'Fix all errors failed.');
  } finally {
    releasePoolWorkers(token, workers);
  }
}

/**
 * Multi-core unique Wrap-up Description scan across all combined files.
 */
export async function runPooledWrapups(params: {
  files: CombinerFileItem[];
  applyRules: boolean;
  overrides?: RowOverrideMap;
  onProgress: (prog: { phase: string; rowsLoaded: number; percent: number }) => void;
  onComplete: (result: {
    scope: 'combiner';
    columnName: string;
    totalRows: number;
    items: UniqueWrapupItem[];
  }) => void;
  onError: (message: string) => void;
}): Promise<void> {
  const { files, applyRules, overrides, onProgress, onComplete, onError } = params;
  if (files.length === 0) {
    onComplete({
      scope: 'combiner',
      columnName: 'Disposition',
      totalRows: 0,
      items: [],
    });
    return;
  }

  const token = beginPoolToken();
  let workers: Worker[] = [];
  onProgress({ phase: 'Scanning unique Wrap-ups…', rowsLoaded: 0, percent: 3 });

  const { unifiedHeaders } = await buildUnifiedHeaderPlan(files, applyRules);
  if (token !== activeRunToken) {
    releasePoolWorkers(token, workers);
    return;
  }

  let unifiedWrapIdx = -1;
  let unifiedTalkIdx = -1;
  let unifiedMsisdnIdx = -1;
  let wrapColName = 'Disposition';

  for (let i = 0; i < unifiedHeaders.length; i++) {
    const k = normalizeHeaderKey(unifiedHeaders[i]);
    if (
      unifiedWrapIdx === -1 &&
      (k === 'wrapupdescription' || k === 'wrapupdesc' || k === 'wrapup' || k === 'disposition')
    ) {
      unifiedWrapIdx = i;
      wrapColName = unifiedHeaders[i];
    } else if (unifiedTalkIdx === -1 && (k === 'talktimeinsec' || k === 'talktimesec' || k === 'talktime')) {
      unifiedTalkIdx = i;
    } else if (unifiedMsisdnIdx === -1 && (k === 'msisdn' || k === 'customernumber' || k === 'phonenumber' || k === 'mobileno' || k === 'mobile')) {
      unifiedMsisdnIdx = i;
    }
  }

  if (unifiedWrapIdx === -1) {
    releasePoolWorkers(token, workers);
    onComplete({
      scope: 'combiner',
      columnName: wrapColName,
      totalRows: 0,
      items: [],
    });
    return;
  }

  const poolSize = getConcurrencyLimit(files.length, 10);
  workers = getWarmWorkers(poolSize);

  const totalBytes = Math.max(1, files.reduce((s, f) => s + f.file.size, 0));
  const fileBytesDone = new Float64Array(files.length);
  const fileRowsDone = new Float64Array(files.length);

  interface WrapTaskResult {
    ok: boolean;
    error?: string;
    totalRows: number;
    entries: [string, number][];
  }

  const pending = new Map<
    number,
    { fileIdx: number; resolve: (res: WrapTaskResult) => void }
  >();
  let nextTaskId = 1;
  let filesDone = 0;
  let maxPct = 3;
  let lastEmit = 0;

  const emitProgress = (force = false) => {
    if (token !== activeRunToken) return;
    const now = performance.now();
    if (!force && now - lastEmit < 80) return;
    lastEmit = now;

    let bytesSum = 0;
    let rowsSum = 0;
    for (let i = 0; i < files.length; i++) {
      bytesSum += fileBytesDone[i];
      rowsSum += fileRowsDone[i];
    }
    const rawPct = Math.round((3 + (bytesSum / totalBytes) * 96) * 100) / 100;
    const pct = filesDone >= files.length ? 100 : Math.min(99, Math.max(maxPct, rawPct));
    maxPct = pct;

    onProgress({
      phase: `Scanning unique Wrap-ups (${filesDone}/${files.length} files · ${poolSize} threads)…`,
      rowsLoaded: rowsSum,
      percent: pct,
    });
  };

  for (const worker of workers) {
    worker.onmessage = (e: MessageEvent) => {
      if (token !== activeRunToken) return;
      const msg = e.data;
      if (msg.type === 'POOL_TASK_PROGRESS') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          const fIdx = entry.fileIdx;
          const fileSize = files[fIdx].file.size;
          const bd = Math.min(fileSize, msg.bytesDone ?? 0);
          if (bd > fileBytesDone[fIdx]) fileBytesDone[fIdx] = bd;
          if ((msg.rowsCount ?? 0) > fileRowsDone[fIdx]) fileRowsDone[fIdx] = msg.rowsCount;
          emitProgress(false);
        }
      } else if (msg.type === 'POOL_TASK_DONE') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          pending.delete(msg.taskId);
          entry.resolve(msg as WrapTaskResult);
        }
      }
    };
    worker.onerror = (err) => {
      if (token !== activeRunToken) return;
      onError(err.message || 'Worker error scanning Wrap-up values.');
    };
  }

  let cursor = 0;
  let firstError: string | null = null;
  const counts = new Map<string, number>();
  let totalRows = 0;
  const MAX_KEYS = 10_000;

  const runWorkerLoop = async (worker: Worker) => {
    while (token === activeRunToken && !firstError && cursor < files.length) {
      const fIdx = cursor++;
      const item = files[fIdx];
      const taskId = nextTaskId++;

      const res = await new Promise<WrapTaskResult>((resolve) => {
        pending.set(taskId, { fileIdx: fIdx, resolve });
        worker.postMessage({
          type: 'POOL_WRAPUP_FILE',
          taskId,
          fileId: item.id,
          file: item.file,
          cachedMeta: combinerIndexCache.get(item.id),
          unifiedHeaders,
          unifiedWrapIdx,
          unifiedTalkIdx,
          unifiedMsisdnIdx,
          applyRules,
          fileOverrides: extractFileOverrides(overrides, item.id),
        });
      });

      if (token !== activeRunToken) return;
      if (!res.ok) {
        const rawErr = res.error || 'Wrap-up scan failed';
        firstError = rawErr.startsWith('[') ? rawErr : `[${item.file.name}] ${rawErr}`;
        return;
      }

      fileBytesDone[fIdx] = item.file.size;
      fileRowsDone[fIdx] = res.totalRows;
      totalRows += res.totalRows;
      for (const [val, cnt] of res.entries) {
        const existing = counts.get(val);
        if (existing !== undefined) counts.set(val, existing + cnt);
        else if (counts.size < MAX_KEYS) counts.set(val, cnt);
      }
      filesDone++;
      emitProgress(true);
    }
  };

  try {
    await Promise.all(workers.map((w) => runWorkerLoop(w)));
    if (token !== activeRunToken) return;
    if (firstError) {
      onError(firstError);
      return;
    }

    const items: UniqueWrapupItem[] = [];
    counts.forEach((count, value) => items.push({ value, count }));
    items.sort((a, b) => b.count - a.count || a.value.localeCompare(b.value));

    onComplete({
      scope: 'combiner',
      columnName: wrapColName,
      totalRows,
      items: items.slice(0, 5000),
    });
  } catch (err) {
    if (token !== activeRunToken) return;
    onError(err instanceof Error ? err.message : 'Wrap-up scan failed.');
  } finally {
    releasePoolWorkers(token, workers);
  }
}

/**
 * Multi-core pipelined ordered CSV combine across 40+ large files.
 * Uses bounded sliding-window concurrency so formatted UTF-8 chunks are written
 * strictly in top-to-bottom order without unbounded memory spikes.
 */
export async function runPooledCombineCsv(params: {
  files: CombinerFileItem[];
  fileName: string;
  includeBom: boolean;
  applyRules: boolean;
  globalStrategy: ErrorHandlingStrategy;
  customColumns?: ColumnConfig[];
  autoFix?: CombinedAutoFixOptions;
  overrides?: RowOverrideMap;
  fileHandle?: FileSystemFileHandle;
  wrapupMap?: WrapupMapping;
  onProgress: (prog: {
    phase: string;
    rowsCombined: number;
    fileIndex: number;
    totalFiles: number;
    percent: number;
  }) => void;
  onComplete: (result: {
    streamedToDisk: boolean;
    blob?: Blob;
    fileName: string;
    rowsCombined: number;
    duplicatesRemoved: number;
    minDate?: string | null;
    maxDate?: string | null;
  }) => void;
  onError: (message: string) => void;
}): Promise<void> {
  const {
    files,
    fileName,
    includeBom,
    applyRules,
    globalStrategy,
    customColumns,
    autoFix,
    overrides,
    fileHandle,
    wrapupMap,
    onProgress,
    onComplete,
    onError,
  } = params;

  if (files.length === 0) {
    onError('Please add at least one file to combine.');
    return;
  }

  const finalName = fileName.toLowerCase().endsWith('.csv') ? fileName : `${fileName}.csv`;
  const token = beginPoolToken();
  let workers: Worker[] = [];

  onProgress({
    phase: 'Aligning column headers…',
    rowsCombined: 0,
    fileIndex: 0,
    totalFiles: files.length,
    percent: 3,
  });

  const { unifiedHeaders, baseColumns } = await buildUnifiedHeaderPlan(
    files,
    applyRules,
    customColumns
  );
  if (token !== activeRunToken) {
    releasePoolWorkers(token, workers);
    return;
  }
  if (unifiedHeaders.length === 0) {
    releasePoolWorkers(token, workers);
    onError('No columns found in the selected files.');
    return;
  }

  let writable: FileSystemWritableFileStream | null = null;
  const csvParts: BlobPart[] = [];
  const encoder = new TextEncoder();
  const decoder = new TextDecoder('utf-8');

  if (fileHandle) {
    writable = await fileHandle.createWritable();
  }
  const headerBytes = encoder.encode(
    baseColumns.map((c) => escapeCsvCell(c.name)).join(',') + '\r\n'
  );
  if (writable) {
    if (includeBom) await writable.write(new Uint8Array([0xef, 0xbb, 0xbf]));
    await writable.write(headerBytes);
  } else {
    if (includeBom) csvParts.push(new Uint8Array([0xef, 0xbb, 0xbf]));
    csvParts.push(headerBytes);
  }

  const cores = typeof navigator !== 'undefined' && navigator.hardwareConcurrency
    ? navigator.hardwareConcurrency
    : 4;
  const maxWorkers = Math.min(Math.max(2, cores - 1), 12);

  let totalCsvBytes = 0;
  for (let i = 0; i < files.length; i++) {
    if (files[i].fileExt === 'csv') totalCsvBytes += files[i].file.size;
  }
  const shouldSplitLargeCsv = files.length < maxWorkers * 2;
  const targetSliceBytes = Math.max(
    12 * 1024 * 1024,
    Math.min(40 * 1024 * 1024, Math.ceil(totalCsvBytes / Math.max(1, maxWorkers * 2)))
  );

  interface CombineSliceTask {
    taskIdx: number;
    fileIdx: number;
    item: CombinerFileItem;
    cachedMeta?: CachedCombinerMeta;
    fileOverrides?: Record<number, Record<number, string>>;
    byteRangeStart?: number;
    byteRangeEnd?: number;
    rangeBytes: number;
  }

  const tasks: CombineSliceTask[] = [];
  const fileTotalSlices = new Int32Array(files.length);
  const fileDoneSlices = new Int32Array(files.length);

  for (let fIdx = 0; fIdx < files.length; fIdx++) {
    const item = files[fIdx];
    const cachedMeta = combinerIndexCache.get(item.id);
    const fileOverrides = extractFileOverrides(overrides, item.id);
    const hasFileOv = Boolean(fileOverrides && Object.keys(fileOverrides).length > 0);

    if (
      shouldSplitLargeCsv &&
      item.fileExt === 'csv' &&
      !hasFileOv &&
      !sampleRowsHaveNewlines(cachedMeta?.sampleRows) &&
      item.file.size > targetSliceBytes * 1.15
    ) {
      const headerEnd =
        cachedMeta && cachedMeta.fileSize === item.file.size && cachedMeta.fileName === item.file.name
          ? cachedMeta.headerEndByte
          : await readCsvHeaderEndByteQuick(item.file);
      if (token !== activeRunToken) {
        if (writable) await writable.abort().catch(() => {});
        releasePoolWorkers(token, workers);
        return;
      }

      const dataBytes = Math.max(0, item.file.size - headerEnd);
      const sliceCount = Math.max(1, Math.min(24, Math.ceil(dataBytes / targetSliceBytes)));
      if (sliceCount > 1 && dataBytes > 0) {
        const step = Math.ceil(dataBytes / sliceCount);
        let created = 0;
        for (let s = 0; s < sliceCount; s++) {
          const start = headerEnd + s * step;
          const end = s === sliceCount - 1 ? item.file.size : Math.min(item.file.size, headerEnd + (s + 1) * step);
          if (start >= end) continue;
          created++;
          tasks.push({
            taskIdx: tasks.length,
            fileIdx: fIdx,
            item,
            cachedMeta,
            fileOverrides,
            byteRangeStart: start,
            byteRangeEnd: end,
            rangeBytes: end - start,
          });
        }
        fileTotalSlices[fIdx] = Math.max(1, created);
        continue;
      }
    }

    fileTotalSlices[fIdx] = 1;
    tasks.push({
      taskIdx: tasks.length,
      fileIdx: fIdx,
      item,
      cachedMeta,
      fileOverrides,
      rangeBytes: Math.max(1, item.file.size),
    });
  }

  const poolSize = getConcurrencyLimit(tasks.length, 12);
  workers = getWarmWorkers(poolSize);

  const totalBytes = Math.max(1, tasks.reduce((s, t) => s + t.rangeBytes, 0));
  const taskBytesDone = new Float64Array(tasks.length);
  const taskRowsDone = new Float64Array(tasks.length);

  interface FormatResult {
    ok: boolean;
    error?: string;
    rowsCombined: number;
    bucketChunks?: { key: number; buffer: ArrayBuffer }[];
    minTs?: number | null;
    maxTs?: number | null;
  }

  const pending = new Map<
    number,
    { taskIdx: number; resolve: (res: FormatResult) => void }
  >();
  const bucketBlobs = new Map<number, { taskIdx: number; blob: Blob }[]>();

  let nextTaskId = 1;
  let filesScannedCount = 0;
  let totalValidScanned = 0;
  let globalMinTs = Infinity;
  let globalMaxTs = -Infinity;
  let maxPct = 4;
  let lastEmit = 0;

  const emitPhase1Progress = (label: string, force = false) => {
    if (token !== activeRunToken) return;
    const now = performance.now();
    if (!force && now - lastEmit < 80) return;
    lastEmit = now;

    let bytesSum = 0;
    let rowsSum = 0;
    for (let i = 0; i < tasks.length; i++) {
      bytesSum += taskBytesDone[i];
      rowsSum += taskRowsDone[i];
    }
    const rawPct = Math.round((4 + (bytesSum / totalBytes) * 68) * 100) / 100;
    const pct = Math.min(72, Math.max(maxPct, rawPct));
    maxPct = pct;

    onProgress({
      phase: label,
      rowsCombined: Math.max(totalValidScanned, rowsSum),
      fileIndex: filesScannedCount,
      totalFiles: files.length,
      percent: pct,
    });
  };

  for (const worker of workers) {
    worker.onmessage = (e: MessageEvent) => {
      if (token !== activeRunToken) return;
      const msg = e.data;
      if (msg.type === 'POOL_TASK_PROGRESS') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          const tIdx = entry.taskIdx;
          const rangeSize = tasks[tIdx].rangeBytes;
          const bd = Math.min(rangeSize, msg.bytesDone ?? 0);
          if (bd > taskBytesDone[tIdx]) taskBytesDone[tIdx] = bd;
          if ((msg.rowsCount ?? 0) > taskRowsDone[tIdx]) taskRowsDone[tIdx] = msg.rowsCount;
          emitPhase1Progress(
            `Formatting & bucketing (${filesScannedCount}/${files.length} files · ${poolSize} threads)…`
          );
        }
      } else if (msg.type === 'POOL_TASK_DONE') {
        const entry = pending.get(msg.taskId);
        if (entry) {
          pending.delete(msg.taskId);
          entry.resolve(msg as FormatResult);
        }
      }
    };
    worker.onerror = (err) => {
      if (token !== activeRunToken) return;
      onError(err.message || 'Worker error during CSV combine.');
    };
  }

  let cursor = 0;
  let firstError: string | null = null;

  const runWorkerLoop = async (worker: Worker) => {
    while (token === activeRunToken && !firstError && cursor < tasks.length) {
      const tIdx = cursor++;
      const task = tasks[tIdx];
      const item = task.item;
      const taskId = nextTaskId++;

      const res = await new Promise<FormatResult>((resolve) => {
        pending.set(taskId, { taskIdx: tIdx, resolve });
        worker.postMessage({
          type: 'POOL_FORMAT_CSV_FILE',
          taskId,
          fileId: item.id,
          file: item.file,
          cachedMeta: task.cachedMeta,
          unifiedHeaders,
          baseColumns,
          applyRules,
          globalStrategy,
          autoFix,
          fileOverrides: task.fileOverrides,
          wrapupMap,
          byteRangeStart: task.byteRangeStart,
          byteRangeEnd: task.byteRangeEnd,
          bucketMode: true,
        });
      });

      if (token !== activeRunToken) return;
      if (!res.ok) {
        const rawErr = res.error || 'Failed formatting file';
        firstError = rawErr.startsWith('[') ? rawErr : `[${item.file.name}] ${rawErr}`;
        return;
      }

      taskBytesDone[tIdx] = task.rangeBytes;
      taskRowsDone[tIdx] = res.rowsCombined;
      totalValidScanned += res.rowsCombined;
      if (typeof res.minTs === 'number' && Number.isFinite(res.minTs) && res.minTs < globalMinTs) {
        globalMinTs = res.minTs;
      }
      if (typeof res.maxTs === 'number' && Number.isFinite(res.maxTs) && res.maxTs > globalMaxTs) {
        globalMaxTs = res.maxTs;
      }
      if (res.bucketChunks) {
        for (let i = 0; i < res.bucketChunks.length; i++) {
          const ch = res.bucketChunks[i];
          let arr = bucketBlobs.get(ch.key);
          if (!arr) {
            arr = [];
            bucketBlobs.set(ch.key, arr);
          }
          arr.push({ taskIdx: tIdx, blob: new Blob([ch.buffer]) });
        }
      }

      fileDoneSlices[task.fileIdx]++;
      if (fileDoneSlices[task.fileIdx] >= fileTotalSlices[task.fileIdx]) {
        filesScannedCount++;
      }
      emitPhase1Progress(
        `Formatted & bucketed (${filesScannedCount}/${files.length} files · ${poolSize} threads)…`,
        true
      );
    }
  };

  try {
    await Promise.all(workers.map((w) => runWorkerLoop(w)));
    if (token !== activeRunToken) {
      if (writable) await writable.abort().catch(() => {});
      return;
    }
    if (firstError) {
      if (writable) await writable.abort().catch(() => {});
      onError(firstError);
      return;
    }

    // Phase 2: Sort each 3-day bucket ascending by datetime & remove exact duplicates
    const sortedKeys = Array.from(bucketBlobs.keys()).sort((a, b) => a - b);
    let totalRowsWritten = 0;
    let duplicatesRemoved = 0;
    let processedScanned = 0;

    const OUT_CHUNK_SIZE = 512 * 1024;
    let outBuf = new Uint8Array(OUT_CHUNK_SIZE);
    let outOff = 0;

    const flushOutBuf = async () => {
      if (outOff === 0) return;
      const chunk = outBuf.slice(0, outOff);
      outOff = 0;
      if (writable) {
        await writable.write(chunk);
      } else {
        csvParts.push(new Blob([chunk]));
      }
    };

    const appendBytesToOut = async (src: Uint8Array, withCrlf: boolean) => {
      const needed = src.byteLength + (withCrlf ? 2 : 0);
      if (needed > OUT_CHUNK_SIZE) {
        await flushOutBuf();
        const combined = new Uint8Array(needed);
        combined.set(src, 0);
        if (withCrlf) {
          combined[src.byteLength] = 13;
          combined[src.byteLength + 1] = 10;
        }
        if (writable) await writable.write(combined);
        else csvParts.push(new Blob([combined]));
        return;
      }
      if (outOff + needed > OUT_CHUNK_SIZE) {
        await flushOutBuf();
      }
      outBuf.set(src, outOff);
      outOff += src.byteLength;
      if (withCrlf) {
        outBuf[outOff++] = 13;
        outBuf[outOff++] = 10;
      }
    };

    interface PoolBucketRec {
      tsMs: number;
      taskIdx: number;
      seq: number;
      bytes: Uint8Array;
      start: number;
      end: number;
    }

    for (let bi = 0; bi < sortedKeys.length; bi++) {
      if (token !== activeRunToken) {
        if (writable) await writable.abort().catch(() => {});
        return;
      }
      const bKey = sortedKeys[bi];
      const entries = bucketBlobs.get(bKey) ?? [];
      bucketBlobs.delete(bKey);

      const recs: PoolBucketRec[] = [];
      for (let j = 0; j < entries.length; j++) {
        const entry = entries[j];
        const arrBuf = await entry.blob.arrayBuffer();
        const bytes = new Uint8Array(arrBuf);
        const view = new DataView(arrBuf);
        let off = 0;
        while (off + 16 <= bytes.byteLength) {
          const tsMs = view.getFloat64(off, true);
          const seq = view.getUint32(off + 8, true);
          const lineLen = view.getUint32(off + 12, true);
          const start = off + 16;
          const end = start + lineLen;
          if (end > bytes.byteLength) break;
          recs.push({ tsMs, taskIdx: entry.taskIdx, seq, bytes, start, end });
          off = end;
        }
      }

      recs.sort((a, b) => {
        const aInf = !Number.isFinite(a.tsMs);
        const bInf = !Number.isFinite(b.tsMs);
        if (aInf !== bInf) return aInf ? 1 : -1;
        if (!aInf && a.tsMs !== b.tsMs) return a.tsMs - b.tsMs;
        if (a.taskIdx !== b.taskIdx) return a.taskIdx - b.taskIdx;
        return a.seq - b.seq;
      });

      const seen = new Set<string>();
      for (let i = 0; i < recs.length; i++) {
        const rec = recs[i];
        processedScanned++;
        const lineStr = decoder.decode(rec.bytes.subarray(rec.start, rec.end));
        if (seen.has(lineStr)) {
          duplicatesRemoved++;
          continue;
        }
        seen.add(lineStr);
        await appendBytesToOut(rec.bytes.subarray(rec.start, rec.end), true);
        totalRowsWritten++;
      }

      const now = performance.now();
      if (now - lastEmit > 80 || bi === sortedKeys.length - 1) {
        lastEmit = now;
        const pct = Math.min(
          98,
          Math.max(maxPct, Math.round((72 + (processedScanned / Math.max(1, totalValidScanned)) * 26) * 100) / 100)
        );
        maxPct = pct;
        onProgress({
          phase: `Sorting ascending & removing duplicates (${totalRowsWritten.toLocaleString()} kept${duplicatesRemoved > 0 ? `, ${duplicatesRemoved.toLocaleString()} dupes removed` : ''})…`,
          rowsCombined: totalRowsWritten,
          fileIndex: files.length,
          totalFiles: files.length,
          percent: pct,
        });
      }
    }

    await flushOutBuf();

    const minDate = Number.isFinite(globalMinTs) ? formatTimestampUtc(globalMinTs) : null;
    const maxDate = Number.isFinite(globalMaxTs) ? formatTimestampUtc(globalMaxTs) : null;

    onProgress({
      phase: writable ? 'Finalizing saved file…' : 'Preparing CSV download…',
      rowsCombined: totalRowsWritten,
      fileIndex: files.length,
      totalFiles: files.length,
      percent: 99,
    });

    if (writable) {
      await writable.close();
      onComplete({
        streamedToDisk: true,
        fileName: finalName,
        rowsCombined: totalRowsWritten,
        duplicatesRemoved,
        minDate,
        maxDate,
      });
    } else {
      const blob = new Blob(csvParts, { type: 'text/csv;charset=utf-8;' });
      onComplete({
        streamedToDisk: false,
        blob,
        fileName: finalName,
        rowsCombined: totalRowsWritten,
        duplicatesRemoved,
        minDate,
        maxDate,
      });
    }
  } catch (err) {
    if (writable) await writable.abort().catch(() => {});
    if (token !== activeRunToken) return;
    onError(err instanceof Error ? err.message : 'Combine export failed.');
  } finally {
    releasePoolWorkers(token, workers);
  }
}

export async function runPooledSingleCsvExport(params: {
  file: File;
  columns: ColumnConfig[];
  fileName: string;
  includeBom: boolean;
  globalStrategy: ErrorHandlingStrategy;
  fileHandle?: FileSystemFileHandle;
  wrapupMap?: WrapupMapping;
  onProgress: (prog: { phase: string; rowsLoaded: number; percent: number }) => void;
  onComplete: (result: {
    streamedToDisk: boolean;
    blob?: Blob;
    fileName: string;
  }) => void;
  onError: (message: string) => void;
}): Promise<void> {
  const {
    file,
    columns,
    fileName,
    includeBom,
    globalStrategy,
    fileHandle,
    wrapupMap,
    onProgress,
    onComplete,
    onError,
  } = params;

  const finalName = fileName.toLowerCase().endsWith('.csv') ? fileName : `${fileName}.csv`;
  const token = beginPoolToken();
  let workers: Worker[] = [];
  let writable: FileSystemWritableFileStream | null = null;

  try {
    const encoder = new TextEncoder();
    const csvParts: BlobPart[] = [];
    if (fileHandle) {
      writable = await fileHandle.createWritable();
    }
    const headerBytes = encoder.encode(
      columns.map((c) => escapeCsvCell(c.name)).join(',') + '\r\n'
    );
    if (writable) {
      if (includeBom) await writable.write(new Uint8Array([0xef, 0xbb, 0xbf]));
      await writable.write(headerBytes);
    } else {
      if (includeBom) csvParts.push(new Uint8Array([0xef, 0xbb, 0xbf]));
      csvParts.push(headerBytes);
    }

    const headerEnd = await readCsvHeaderEndByteQuick(file);
    if (token !== activeRunToken) {
      if (writable) await writable.abort().catch(() => {});
      releasePoolWorkers(token, workers);
      return;
    }

    const cores = typeof navigator !== 'undefined' && navigator.hardwareConcurrency
      ? navigator.hardwareConcurrency
      : 4;
    const maxWorkers = Math.min(Math.max(2, cores - 1), 8);
    const dataBytes = Math.max(0, file.size - headerEnd);
    const targetSliceBytes = Math.max(
      12 * 1024 * 1024,
      Math.min(36 * 1024 * 1024, Math.ceil(dataBytes / Math.max(1, maxWorkers * 2)))
    );
    const sliceCount = Math.max(1, Math.min(24, Math.ceil(dataBytes / targetSliceBytes)));

    const ranges: { start: number; end: number; rangeBytes: number }[] = [];
    if (dataBytes > 0) {
      const step = Math.ceil(dataBytes / sliceCount);
      for (let s = 0; s < sliceCount; s++) {
        const start = headerEnd + s * step;
        const end = s === sliceCount - 1 ? file.size : Math.min(file.size, headerEnd + (s + 1) * step);
        if (start < end) {
          ranges.push({ start, end, rangeBytes: end - start });
        }
      }
    }

    if (ranges.length === 0) {
      if (writable) {
        await writable.close();
        onComplete({ streamedToDisk: true, fileName: finalName });
      } else {
        onComplete({
          streamedToDisk: false,
          blob: new Blob(csvParts, { type: 'text/csv;charset=utf-8;' }),
          fileName: finalName,
        });
      }
      releasePoolWorkers(token, workers);
      return;
    }

    const poolSize = getConcurrencyLimit(ranges.length, 8);
    workers = getWarmWorkers(poolSize);

    const totalBytes = Math.max(1, ranges.reduce((s, r) => s + r.rangeBytes, 0));
    const taskBytesDone = new Float64Array(ranges.length);
    const taskRowsDone = new Float64Array(ranges.length);

    interface SliceResult {
      ok: boolean;
      error?: string;
      rowsCombined: number;
      chunkBuffers?: ArrayBuffer[];
    }

    const pending = new Map<number, { sliceIdx: number; resolve: (res: SliceResult) => void }>();
    const completedBuffers = new Map<number, SliceResult>();

    let nextTaskId = 1;
    let nextToWrite = 0;
    let totalRowsWritten = 0;
    let maxPct = 4;
    let lastEmit = 0;
    let writeChain = Promise.resolve();
    let windowWaiters: (() => void)[] = [];
    const wakeWindowWaiters = () => {
      if (windowWaiters.length === 0) return;
      const list = windowWaiters;
      windowWaiters = [];
      for (let i = 0; i < list.length; i++) list[i]();
    };

    const emitProgress = (force = false) => {
      if (token !== activeRunToken) return;
      const now = performance.now();
      if (!force && now - lastEmit < 80) return;
      lastEmit = now;

      let bytesSum = 0;
      let rowsSum = 0;
      for (let i = 0; i < ranges.length; i++) {
        bytesSum += taskBytesDone[i];
        rowsSum += taskRowsDone[i];
      }
      const rawPct = Math.round((4 + (bytesSum / totalBytes) * 94) * 100) / 100;
      const pct = nextToWrite >= ranges.length ? 99 : Math.min(98, Math.max(maxPct, rawPct));
      maxPct = pct;

      onProgress({
        phase: writable
          ? `Streaming CSV (${poolSize} threads)…`
          : `Exporting CSV (${poolSize} threads)…`,
        rowsLoaded: Math.max(totalRowsWritten, rowsSum),
        percent: pct,
      });
    };

    const flushOrderedResults = () => {
      writeChain = writeChain.then(async () => {
        while (token === activeRunToken && completedBuffers.has(nextToWrite)) {
          const res = completedBuffers.get(nextToWrite)!;
          completedBuffers.delete(nextToWrite);
          const bufs = res.chunkBuffers ?? [];
          for (let i = 0; i < bufs.length; i++) {
            const u8 = new Uint8Array(bufs[i]);
            if (writable) await writable.write(u8);
            else csvParts.push(u8);
          }
          totalRowsWritten += res.rowsCombined;
          nextToWrite++;
          wakeWindowWaiters();
          emitProgress(true);
        }
      });
      return writeChain;
    };

    for (const worker of workers) {
      worker.onmessage = (e: MessageEvent) => {
        if (token !== activeRunToken) return;
        const msg = e.data;
        if (msg.type === 'POOL_TASK_PROGRESS') {
          const entry = pending.get(msg.taskId);
          if (entry) {
            const sIdx = entry.sliceIdx;
            const bd = Math.min(ranges[sIdx].rangeBytes, msg.bytesDone ?? 0);
            if (bd > taskBytesDone[sIdx]) taskBytesDone[sIdx] = bd;
            if ((msg.rowsCount ?? 0) > taskRowsDone[sIdx]) taskRowsDone[sIdx] = msg.rowsCount;
            emitProgress();
          }
        } else if (msg.type === 'POOL_TASK_DONE') {
          const entry = pending.get(msg.taskId);
          if (entry) {
            pending.delete(msg.taskId);
            entry.resolve(msg as SliceResult);
          }
        }
      };
      worker.onerror = (err) => {
        if (token !== activeRunToken) return;
        onError(err.message || 'Worker error during CSV export.');
        wakeWindowWaiters();
      };
    }

    let cursor = 0;
    let firstError: string | null = null;
    const maxAheadWindow = poolSize + 3;
    const fileId = `single_${file.name}_${file.size}`;

    const runWorkerLoop = async (worker: Worker) => {
      while (token === activeRunToken && !firstError && cursor < ranges.length) {
        while (
          token === activeRunToken &&
          !firstError &&
          cursor - nextToWrite >= maxAheadWindow
        ) {
          await new Promise<void>((r) => windowWaiters.push(r));
        }
        if (token !== activeRunToken || firstError || cursor >= ranges.length) break;

        const sIdx = cursor++;
        const range = ranges[sIdx];
        const taskId = nextTaskId++;

        const res = await new Promise<SliceResult>((resolve) => {
          pending.set(taskId, { sliceIdx: sIdx, resolve });
          worker.postMessage({
            type: 'POOL_FORMAT_CSV_FILE',
            taskId,
            fileId,
            file,
            unifiedHeaders: [],
            baseColumns: [],
            overrideColumns: columns,
            applyRules: true,
            globalStrategy,
            wrapupMap,
            byteRangeStart: range.start,
            byteRangeEnd: range.end,
          });
        });

        if (token !== activeRunToken) return;
        if (!res.ok) {
          firstError = res.error || `Failed exporting ${file.name}`;
          wakeWindowWaiters();
          return;
        }

        taskBytesDone[sIdx] = range.rangeBytes;
        taskRowsDone[sIdx] = res.rowsCombined;
        completedBuffers.set(sIdx, res);
        await flushOrderedResults();
      }
    };

    await Promise.all(workers.map((w) => runWorkerLoop(w)));
    await writeChain;
    if (token !== activeRunToken) {
      if (writable) await writable.abort().catch(() => {});
      return;
    }
    if (firstError) {
      if (writable) await writable.abort().catch(() => {});
      onError(firstError);
      return;
    }

    onProgress({
      phase: writable ? 'Finalizing saved file…' : 'Preparing CSV download…',
      rowsLoaded: totalRowsWritten,
      percent: 99,
    });

    if (writable) {
      await writable.close();
      onComplete({ streamedToDisk: true, fileName: finalName });
    } else {
      onComplete({
        streamedToDisk: false,
        blob: new Blob(csvParts, { type: 'text/csv;charset=utf-8;' }),
        fileName: finalName,
      });
    }
  } catch (err) {
    if (writable) await writable.abort().catch(() => {});
    if (token !== activeRunToken) return;
    onError(err instanceof Error ? err.message : 'CSV export failed.');
  } finally {
    releasePoolWorkers(token, workers);
  }
}
