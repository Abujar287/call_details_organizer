const EOCD_SIG = 0x06054b50;
const CDH_SIG = 0x02014b50;
const LFH_SIG = 0x04034b50;

const textDecoder = new TextDecoder('utf-8');

interface ZipCentralEntry {
  name: string;
  method: number;
  compressedSize: number;
  uncompressedSize: number;
  localHeaderOffset: number;
}

function findEocdOffset(view: DataView): number {
  const minOffset = Math.max(0, view.byteLength - 65_557);
  for (let i = view.byteLength - 22; i >= minOffset; i--) {
    if (view.getUint32(i, true) === EOCD_SIG) {
      return i;
    }
  }
  return -1;
}

async function inflateRawToBlob(
  compressedBlob: Blob,
  mimeType: string,
  onProgress?: (bytesRead: number) => void
): Promise<Blob> {
  if (typeof DecompressionStream !== 'function') {
    throw new Error('This browser does not support streaming ZIP decompression.');
  }
  const ds = new DecompressionStream('deflate-raw');
  const reader = compressedBlob.stream().pipeThrough(ds).getReader();
  const parts: BlobPart[] = [];
  let bytesRead = 0;
  let lastEmit = performance.now();

  const MAX_UNCOMPRESSED_ENTRY_BYTES = 1_536 * 1024 * 1024; // 1.5 GiB safety guard

  while (true) {
    const { value, done } = await reader.read();
    if (done) break;
    if (value && value.byteLength > 0) {
      bytesRead += value.byteLength;
      if (bytesRead > MAX_UNCOMPRESSED_ENTRY_BYTES) {
        try {
          await reader.cancel();
        } catch {
          // ignore cancel errors
        }
        throw new Error('ZIP entry exceeds safe decompression size limit (1.5 GB).');
      }
      parts.push(value);
      const now = performance.now();
      if (onProgress && now - lastEmit > 120) {
        onProgress(bytesRead);
        lastEmit = now;
      }
    }
  }
  if (onProgress) onProgress(bytesRead);
  return new Blob(parts, { type: mimeType });
}

function getBaseName(entryName: string): string {
  const normalized = entryName.replace(/\\/g, '/');
  const idx = normalized.lastIndexOf('/');
  return idx >= 0 ? normalized.slice(idx + 1) : normalized;
}

/**
 * Extracts CSV file(s) from a .zip archive (prioritizing all_call_raw_new.csv).
 * Supports STORE (method 0) and DEFLATE (method 8) using native browser streams
 * without loading the entire archive into memory at once.
 */
export async function extractCsvFilesFromZip(
  zipFile: File,
  onProgress?: (message: string) => void
): Promise<File[]> {
  if (zipFile.size < 22) {
    throw new Error(`${zipFile.name} is not a valid ZIP file.`);
  }

  // Read trailing EOCD window (up to 64 KB + 22 bytes)
  const tailSize = Math.min(zipFile.size, 65_557);
  const tailBuf = await zipFile.slice(zipFile.size - tailSize, zipFile.size).arrayBuffer();
  const tailView = new DataView(tailBuf);
  const eocdRel = findEocdOffset(tailView);
  if (eocdRel < 0) {
    throw new Error(`Could not locate ZIP directory inside ${zipFile.name}.`);
  }

  const cdSize = tailView.getUint32(eocdRel + 12, true);
  const cdOffset = tailView.getUint32(eocdRel + 16, true);
  if (cdOffset + cdSize > zipFile.size || cdSize === 0) {
    throw new Error(`ZIP directory is empty or invalid in ${zipFile.name}.`);
  }

  const cdBuf = await zipFile.slice(cdOffset, cdOffset + cdSize).arrayBuffer();
  const cdView = new DataView(cdBuf);
  const cdBytes = new Uint8Array(cdBuf);
  const entries: ZipCentralEntry[] = [];

  let pos = 0;
  while (pos + 46 <= cdBytes.byteLength) {
    if (cdView.getUint32(pos, true) !== CDH_SIG) break;
    const method = cdView.getUint16(pos + 10, true);
    const compressedSize = cdView.getUint32(pos + 20, true);
    const uncompressedSize = cdView.getUint32(pos + 24, true);
    const nameLen = cdView.getUint16(pos + 28, true);
    const extraLen = cdView.getUint16(pos + 30, true);
    const commentLen = cdView.getUint16(pos + 32, true);
    const localHeaderOffset = cdView.getUint32(pos + 42, true);
    const nameStart = pos + 46;
    const nameEnd = nameStart + nameLen;
    if (nameEnd > cdBytes.byteLength) break;

    const name = textDecoder.decode(cdBytes.subarray(nameStart, nameEnd));
    if (
      !name.endsWith('/') &&
      !name.startsWith('__MACOSX/') &&
      !getBaseName(name).startsWith('._') &&
      /\.csv$/i.test(name)
    ) {
      entries.push({
        name,
        method,
        compressedSize,
        uncompressedSize,
        localHeaderOffset,
      });
    }

    pos = nameEnd + extraLen + commentLen;
  }

  if (entries.length === 0) {
    throw new Error(`No CSV file found inside ${zipFile.name}.`);
  }

  // Prefer all_call_raw_new.csv if present
  const preferred = entries.find(
    (e) => getBaseName(e.name).toLowerCase() === 'all_call_raw_new.csv'
  );
  const targetEntries = preferred ? [preferred] : entries;
  const extracted: File[] = [];

  for (const entry of targetEntries) {
    const baseName = getBaseName(entry.name);
    onProgress?.(`Extracting ${baseName} from ${zipFile.name}…`);

    if (entry.localHeaderOffset < 0 || entry.localHeaderOffset + 30 > zipFile.size) {
      throw new Error(`Invalid local header offset for ${baseName} inside ${zipFile.name}.`);
    }
    const lfhBuf = await zipFile
      .slice(entry.localHeaderOffset, entry.localHeaderOffset + 30)
      .arrayBuffer();
    const lfhView = new DataView(lfhBuf);
    if (lfhView.getUint32(0, true) !== LFH_SIG) {
      throw new Error(`Corrupt entry header for ${baseName} inside ${zipFile.name}.`);
    }
    const localNameLen = lfhView.getUint16(26, true);
    const localExtraLen = lfhView.getUint16(28, true);
    const dataStart = entry.localHeaderOffset + 30 + localNameLen + localExtraLen;
    const dataEnd = dataStart + entry.compressedSize;
    if (dataEnd > zipFile.size) {
      throw new Error(`Entry ${baseName} is truncated inside ${zipFile.name}.`);
    }

    const compressedSlice = zipFile.slice(dataStart, dataEnd);
    let csvBlob: Blob;
    if (entry.method === 0) {
      csvBlob = new Blob([compressedSlice], { type: 'text/csv;charset=utf-8;' });
    } else if (entry.method === 8) {
      csvBlob = await inflateRawToBlob(
        compressedSlice,
        'text/csv;charset=utf-8;',
        (bytesDone) => {
          if (entry.uncompressedSize > 0) {
            const pct = Math.min(99.99, Math.round((bytesDone / entry.uncompressedSize) * 10000) / 100);
            onProgress?.(`Extracting ${baseName} (${pct.toFixed(2)}%)…`);
          }
        }
      );
    } else {
      throw new Error(`Unsupported compression method (${entry.method}) for ${baseName}.`);
    }

    extracted.push(
      new File([csvBlob], baseName, {
        type: 'text/csv',
        lastModified: zipFile.lastModified || Date.now(),
      })
    );
  }

  return extracted;
}
