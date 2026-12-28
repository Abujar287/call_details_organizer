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
