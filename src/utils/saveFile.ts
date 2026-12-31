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
 * Hardened against detached elements, prematurely revoked URLs, display:none suppression,
 * and sandbox iframe download restrictions.
 */
const activeDownloadUrls = new Set<string>();

export function revokePendingDownloadUrls(): void {
  for (const url of activeDownloadUrls) {
    try {
      URL.revokeObjectURL(url);
    } catch {
      // Ignore already revoked URLs
    }
  }
  activeDownloadUrls.clear();
}

export function triggerBlobDownload(blob: Blob, fileName: string): boolean {
  try {
    if (!blob || !(blob instanceof Blob)) {
      console.error('triggerBlobDownload: invalid blob received', blob);
      return false;
    }

    // 1. IE / legacy Edge support
    const nav = window.navigator as unknown as {
      msSaveOrOpenBlob?: (b: Blob, name: string) => boolean;
    };
    if (typeof nav.msSaveOrOpenBlob === 'function') {
      return nav.msSaveOrOpenBlob(blob, fileName);
    }

    // 2. Create Object URL
    const url = URL.createObjectURL(blob);
    activeDownloadUrls.add(url);
    const link = document.createElement('a');

    // Set attributes for maximum cross-browser compliance
    link.href = url;
    link.download = fileName;
    link.setAttribute('download', fileName);
    link.setAttribute('href', url);
    link.setAttribute('target', '_self');
    link.rel = 'noopener noreferrer';

    // Must be in DOM and renderable (not display: none) so synthetic clicks are honored in iframe/sandbox contexts
    link.style.position = 'fixed';
    link.style.top = '-9999px';
    link.style.left = '-9999px';
    link.style.width = '1px';
    link.style.height = '1px';
    link.style.opacity = '0';
    link.style.pointerEvents = 'none';
    link.tabIndex = -1;
    link.setAttribute('aria-hidden', 'true');

    document.body.appendChild(link);

    // Dispatch click event via MouseEvent and fallback to .click()
    try {
      const clickEvent = new MouseEvent('click', {
        bubbles: true,
        cancelable: true,
        view: window,
      });
      link.dispatchEvent(clickEvent);
    } catch {
      link.click();
    }

    // Retain link in DOM and do NOT revoke URL for 60 seconds so browser download manager finishes saving file
    setTimeout(() => {
      try {
        if (link.parentNode) {
          link.parentNode.removeChild(link);
        }
      } catch {}
      try {
        URL.revokeObjectURL(url);
      } catch {}
      activeDownloadUrls.delete(url);
    }, 60000);

    return true;
  } catch (err) {
    console.error('triggerBlobDownload error:', err);
    return false;
  }
}
