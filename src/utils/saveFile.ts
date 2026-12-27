export interface PickedSaveTarget {
  mode: 'handle' | 'fallback' | 'cancelled';
  fileHandle?: FileSystemFileHandle;
}

interface SavePickerWindow {
  showSaveFilePicker?: (options?: {
    suggestedName?: string;
    types?: { description: string; accept: Record<string, string[]> }[];
  }) => Promise<FileSystemFileHandle>;
  showDirectoryPicker?: (options?: { mode?: 'read' | 'readwrite' }) => Promise<FileSystemDirectoryHandle>;
}

export function isRunningInIframe(): boolean {
  if (typeof window === 'undefined') return false;
  try {
    return window.self !== window.top;
  } catch {
    return true;
  }
}

/**
 * Prompts the OS "Save As" path/folder picker (showSaveFilePicker, or showDirectoryPicker fallback)
 * when allowed by the browser context, and cleanly falls back to standard browser download
 * inside sandboxed/cross-origin iframes.
 */
export async function pickSaveTarget(
  fileName: string,
  format: 'csv' | 'xlsx'
): Promise<PickedSaveTarget> {
  const w = window as unknown as SavePickerWindow;
  const finalName = fileName.toLowerCase().endsWith(`.${format}`)
    ? fileName
    : `${fileName}.${format}`;

  if (isRunningInIframe()) {
    return { mode: 'fallback' };
  }

  if (typeof w.showSaveFilePicker === 'function') {
    try {
      const mime: Record<string, string[]> =
        format === 'csv'
          ? { 'text/csv': ['.csv'] }
          : {
              'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
            };
      const fileHandle = await w.showSaveFilePicker({
        suggestedName: finalName,
        types: [
          {
            description: format === 'csv' ? 'CSV File' : 'Excel Workbook',
            accept: mime,
          },
        ],
      });
      return { mode: 'handle', fileHandle };
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        return { mode: 'cancelled' };
      }
    }
  }

  if (typeof w.showDirectoryPicker === 'function') {
    try {
      const dirHandle = await w.showDirectoryPicker({ mode: 'readwrite' });
      const fileHandle = await dirHandle.getFileHandle(finalName, { create: true });
      return { mode: 'handle', fileHandle };
    } catch (err) {
      if (err instanceof DOMException && err.name === 'AbortError') {
        return { mode: 'cancelled' };
      }
    }
  }

  return { mode: 'fallback' };
}

/**
 * Standard browser download fallback when no FileSystemFileHandle is available.
 */
export function triggerBlobDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = fileName;
  link.style.display = 'none';
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 2000);
}
