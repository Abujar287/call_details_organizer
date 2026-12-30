export function normalizeHeaderKey(name: string): string {
  return name.toLowerCase().replace(/[^a-z0-9]/g, '');
}

export function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  if (bytes < 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
  return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GB`;
}

export function formatDuration(ms: number): string {
  const safeMs = Math.max(0, ms);
  if (safeMs < 60_000) return `${(safeMs / 1000).toFixed(1)}s`;
  const mins = Math.floor(safeMs / 60_000);
  const remSec = (safeMs - mins * 60_000) / 1000;
  return `${mins}m ${remSec.toFixed(1).padStart(4, '0')}s`;
}

const exportNameCounts = new Map<string, number>();

export function getUniqueExportName(fileName: string, format: 'csv' | 'xlsx'): string {
  const ext = `.${format}`;
  const cleanName = fileName.replace(new RegExp(`\\${ext}$`, 'i'), '').trim() || 'data';
  const baseName = cleanName.replace(/\s*\(\d+\)$/, '').trim();
  const key = `${baseName.toLowerCase()}.${format}`;

  const count = exportNameCounts.get(key) || 0;
  exportNameCounts.set(key, count + 1);

  if (count === 0) {
    return `${baseName}.${format}`;
  }
  return `${baseName} (${count}).${format}`;
}

const SHORT_MONTH_NAMES = [
  'Jan',
  'Feb',
  'Mar',
  'Apr',
  'May',
  'Jun',
  'Jul',
  'Aug',
  'Sep',
  'Oct',
  'Nov',
  'Dec',
] as const;

const MONTH_NAME_TO_IDX: Record<string, number> = {
  jan: 0,
  january: 0,
  feb: 1,
  february: 1,
  mar: 2,
  march: 2,
  apr: 3,
  april: 3,
  may: 4,
  jun: 5,
  june: 5,
  jul: 6,
  july: 6,
  aug: 7,
  august: 7,
  sep: 8,
  sept: 8,
  september: 8,
  oct: 9,
  october: 9,
  nov: 10,
  november: 10,
  dec: 11,
  december: 11,
};

function parseDateStringToUtcMs(raw?: string | null): number | null {
  if (!raw) return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;

  // ISO: YYYY-MM-DD (optionally with time)
  const iso = trimmed.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]) - 1;
    const d = Number(iso[3]);
    if (m >= 0 && m <= 11 && d >= 1 && d <= 31 && y >= 1900 && y <= 2100) {
      return Date.UTC(y, m, d);
    }
  }

  // DMY: DD/MM/YYYY or DD-MM-YYYY
  const dmy = trimmed.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})/);
  if (dmy) {
    const d = Number(dmy[1]);
    const m = Number(dmy[2]) - 1;
    const y = Number(dmy[3]);
    if (m >= 0 && m <= 11 && d >= 1 && d <= 31 && y >= 1900 && y <= 2100) {
      return Date.UTC(y, m, d);
    }
  }

  return null;
}

function parseMonthRangeFromName(name: string): { minMs: number; maxMs: number } | null {
  const named = name.match(
    /(january|february|march|april|may|june|july|august|september|october|november|december|jan|feb|mar|apr|jun|jul|aug|sep|sept|oct|nov|dec)[._\-\s]*(\d{2}|\d{4})/i
  );
  if (named) {
    const m = MONTH_NAME_TO_IDX[named[1].toLowerCase()];
    let y = Number(named[2]);
    if (y < 100) y += 2000;
    if (m !== undefined && y >= 1900 && y <= 2100) {
      const minMs = Date.UTC(y, m, 1);
      const maxMs = Date.UTC(y, m + 1, 0);
      return { minMs, maxMs };
    }
  }

  const isoYm = name.match(/\b(19\d{2}|20\d{2})[-/_](0?[1-9]|1[0-2])\b/);
  if (isoYm) {
    const y = Number(isoYm[1]);
    const m = Number(isoYm[2]) - 1;
    if (m >= 0 && m <= 11) {
      return { minMs: Date.UTC(y, m, 1), maxMs: Date.UTC(y, m + 1, 0) };
    }
  }

  return null;
}

export function formatShortUtcDate(ms: number): string {
  const d = new Date(ms);
  const day = d.getUTCDate();
  const mon = SHORT_MONTH_NAMES[d.getUTCMonth()] ?? '';
  const yr = String(d.getUTCFullYear()).slice(-2);
  return `${day} ${mon} ${yr}`;
}

export function formatShortDateRangeLabel(
  minMs: number | null | undefined,
  maxMs: number | null | undefined
): string | null {
  const validMin = minMs != null && Number.isFinite(minMs) && minMs > 0 ? minMs : null;
  const validMax = maxMs != null && Number.isFinite(maxMs) && maxMs > 0 ? maxMs : null;
  if (validMin === null && validMax === null) return null;
  const start = validMin ?? validMax!;
  const end = validMax ?? validMin!;
  const sLabel = formatShortUtcDate(Math.min(start, end));
  const eLabel = formatShortUtcDate(Math.max(start, end));
  return sLabel === eLabel ? sLabel : `${sLabel} - ${eLabel}`;
}

export interface FileDateBoundsInput {
  id: string;
  file: { name: string };
  minDate?: string | null;
  maxDate?: string | null;
  minTimestamp?: number | null;
  maxTimestamp?: number | null;
}

export function extractFileDateBoundsMs(item: FileDateBoundsInput): {
  minMs: number | null;
  maxMs: number | null;
} {
  let minMs =
    item.minTimestamp != null && Number.isFinite(item.minTimestamp) && item.minTimestamp > 0
      ? item.minTimestamp
      : parseDateStringToUtcMs(item.minDate);
  let maxMs =
    item.maxTimestamp != null && Number.isFinite(item.maxTimestamp) && item.maxTimestamp > 0
      ? item.maxTimestamp
      : parseDateStringToUtcMs(item.maxDate);

  if (minMs === null && maxMs === null) {
    const fromName = parseMonthRangeFromName(item.file.name);
    if (fromName) {
      minMs = fromName.minMs;
      maxMs = fromName.maxMs;
    }
  } else if (minMs === null) {
    minMs = maxMs;
  } else if (maxMs === null) {
    maxMs = minMs;
  }

  return { minMs, maxMs };
}

export function getDefaultLastNFileIds(
  files: FileDateBoundsInput[],
  n = 3
): string[] {
  if (files.length === 0) return [];
  const annotated = files.map((item, idx) => {
    const bounds = extractFileDateBoundsMs(item);
    return {
      id: item.id,
      idx,
      sortMax: bounds.maxMs ?? bounds.minMs ?? -Infinity,
      sortMin: bounds.minMs ?? bounds.maxMs ?? -Infinity,
    };
  });
  annotated.sort((a, b) => {
    if (a.sortMax !== b.sortMax) return a.sortMax - b.sortMax;
    if (a.sortMin !== b.sortMin) return a.sortMin - b.sortMin;
    return a.idx - b.idx;
  });
  return annotated.slice(-Math.max(1, n)).map((x) => x.id);
}

export function computeDateRangeForSelectedFiles(
  files: FileDateBoundsInput[],
  selectedIds: string[]
): {
  selectedIds: string[];
  fileIndices: number[];
  fileNames: string[];
  minMs: number | null;
  maxMs: number | null;
  label: string | null;
} {
  const idSet = new Set(selectedIds);
  const fileIndices: number[] = [];
  const fileNames: string[] = [];
  const keptIds: string[] = [];
  let minMs: number | null = null;
  let maxMs: number | null = null;

  files.forEach((f, idx) => {
    if (!idSet.has(f.id)) return;
    keptIds.push(f.id);
    fileIndices.push(idx);
    fileNames.push(f.file.name);
    const bounds = extractFileDateBoundsMs(f);
    if (bounds.minMs !== null) {
      minMs = minMs === null ? bounds.minMs : Math.min(minMs, bounds.minMs);
    }
    if (bounds.maxMs !== null) {
      maxMs = maxMs === null ? bounds.maxMs : Math.max(maxMs, bounds.maxMs);
    }
  });

  return {
    selectedIds: keptIds,
    fileIndices,
    fileNames,
    minMs,
    maxMs,
    label: formatShortDateRangeLabel(minMs, maxMs),
  };
}

