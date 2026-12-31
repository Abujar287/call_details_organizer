/**
 * Ultra-fast streaming OOXML (.xlsx) writer with native CompressionStream('deflate-raw')
 * compression (and zero-dependency STORE fallback).
 *
 * Replaces SheetJS XLSX.write() on export paths to avoid millions of CellObject allocations
 * and single-threaded JS DEFLATE bottlenecks. Produces standards-compliant .xlsx archives
 * readable by Microsoft Excel, Google Sheets, LibreOffice, openpyxl, and SheetJS.
 */

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

const BUILTIN_NUM_FMTS: Record<string, number> = {
  General: 0,
  '0': 1,
  '0.00': 2,
  '#,##0': 3,
  '#,##0.00': 4,
  '0%': 9,
  '0.00%': 10,
  'dd-mmm-yyyy': 15,
  '@': 49,
};

const CRC32_TABLE = new Uint32Array(256);
for (let i = 0; i < 256; i++) {
  let c = i;
  for (let j = 0; j < 8; j++) {
    c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  }
  CRC32_TABLE[i] = c >>> 0;
}

function updateCrc32(crc: number, bytes: Uint8Array): number {
  let c = crc;
  for (let i = 0; i < bytes.length; i++) {
    c = CRC32_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  }
  return c;
}

function finalizeCrc32(crc: number): number {
  return (crc ^ 0xffffffff) >>> 0;
}

const COL_LETTERS_CACHE: string[] = [];
function getColLetters(colIdx: number): string {
  if (colIdx < COL_LETTERS_CACHE.length) return COL_LETTERS_CACHE[colIdx];
  let n = colIdx;
  let letters = '';
  while (n >= 0) {
    letters = String.fromCharCode((n % 26) + 65) + letters;
    n = Math.floor(n / 26) - 1;
  }
  if (colIdx < 2048) {
    COL_LETTERS_CACHE[colIdx] = letters;
  }
  return letters;
}

// Pre-warm first 64 column letters
for (let i = 0; i < 64; i++) getColLetters(i);

export function escapeXml(val: string): string {
  let out = '';
  let last = 0;
  const len = val.length;
  for (let i = 0; i < len; i++) {
    const ch = val.charCodeAt(i);
    if (ch === 38 /* & */) {
      out += val.slice(last, i) + '&amp;';
      last = i + 1;
    } else if (ch === 60 /* < */) {
      out += val.slice(last, i) + '&lt;';
      last = i + 1;
    } else if (ch === 62 /* > */) {
      out += val.slice(last, i) + '&gt;';
      last = i + 1;
    } else if (
      (ch < 32 && ch !== 9 && ch !== 10 && ch !== 13) ||
      ch === 0xfffe ||
      ch === 0xffff
    ) {
      out += val.slice(last, i);
      last = i + 1;
    }
  }
  if (last === 0) return val;
  return out + val.slice(last);
}

export function escapeXmlAttr(val: string): string {
  const escaped = escapeXml(val);
  return escaped.includes('"') ? escaped.replace(/"/g, '&quot;') : escaped;
}

function sanitizeSheetName(raw: string, usedNames: Set<string>): string {
  let cleaned = (raw || 'Sheet1')
    .replace(/[:\\/?*[\]]/g, ' ')
    .replace(/^'+|'+$/g, '')
    .trim();
  if (!cleaned) cleaned = 'Sheet1';
  if (cleaned.length > 31) cleaned = cleaned.slice(0, 31).trim() || 'Sheet1';

  let candidate = cleaned;
  let suffix = 2;
  while (usedNames.has(candidate.toLowerCase())) {
    const tail = `_${suffix}`;
    candidate = `${cleaned.slice(0, 31 - tail.length)}${tail}`;
    suffix++;
  }
  usedNames.add(candidate.toLowerCase());
  return candidate;
}

/**
 * Estimates Excel column width (in Calibri 10pt character units) tightly fitted
 * to the header label while preventing ##### or scientific notation on key columns.
 */
export function estimateHeaderColWidth(header: string): number {
  let w = 0;
  for (let i = 0; i < header.length; i++) {
    const ch = header[i];
    if (
      ch === 'i' ||
      ch === 'l' ||
      ch === 'j' ||
      ch === 'I' ||
      ch === 't' ||
      ch === 'r' ||
      ch === 'f' ||
      ch === '.' ||
      ch === ',' ||
      ch === ':' ||
      ch === ';' ||
      ch === '(' ||
      ch === ')' ||
      ch === '!' ||
      ch === '|' ||
      ch === ' '
    ) {
      w += 0.55;
    } else if (ch === 'm' || ch === 'w' || ch === 'M' || ch === 'W') {
      w += 1.25;
    } else if (ch >= 'A' && ch <= 'Z') {
      w += 1.08;
    } else if (ch === '_') {
      w += 0.9;
    } else if (ch === '-') {
      w += 0.6;
    } else {
      w += 0.92;
    }
  }
  const base = Math.max(5.5, Math.round((w * 1.06 + 1.6) * 100) / 100);
  const norm = header.toLowerCase().replace(/[^a-z0-9]/g, '');
  if (norm === 'universaldatetime') return Math.max(base, 19.5);
  if (norm === 'date') return Math.max(base, 10.5);
  if (norm === 'msisdn') return Math.max(base, 11.5);
  if (norm === 'status') return Math.max(base, 9.5);
  if (norm === 'timeperiod') return Math.max(base, 20);
  return base;
}

function writeXmlCellString(
  colIdx: number,
  rowNum: number,
  val: string,
  styleIdx: number
): string {
  if (!val) return '';
  const ref = getColLetters(colIdx) + rowNum;
  const escaped = escapeXml(val);
  const first = val.charCodeAt(0);
  const last = val.charCodeAt(val.length - 1);
  const preserve = first <= 32 || last <= 32 || val.includes('\n') || val.includes('\r') || val.includes('\t');
  const sAttr = styleIdx > 0 ? ` s="${styleIdx}"` : '';
  return preserve
    ? `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${escaped}</t></is></c>`
    : `<c r="${ref}"${sAttr} t="inlineStr"><is><t>${escaped}</t></is></c>`;
}

function writeXmlCellNumber(
  colIdx: number,
  rowNum: number,
  val: number,
  styleIdx: number
): string {
  if (!Number.isFinite(val)) return '';
  const ref = getColLetters(colIdx) + rowNum;
  const sAttr = styleIdx > 0 ? ` s="${styleIdx}"` : '';
  return `<c r="${ref}"${sAttr}><v>${val}</v></c>`;
}

function writeXmlCellBool(
  colIdx: number,
  rowNum: number,
  val: boolean,
  styleIdx = 0
): string {
  const ref = getColLetters(colIdx) + rowNum;
  return `<c r="${ref}" s="${styleIdx}" t="b"><v>${val ? 1 : 0}</v></c>`;
}

function writeXmlCellEmpty(colIdx: number, rowNum: number, styleIdx = 1): string {
  const ref = getColLetters(colIdx) + rowNum;
  return `<c r="${ref}" s="${styleIdx}"/>`;
}

const CAN_DEFLATE_NATIVE = typeof CompressionStream === 'function';

interface ZipEntryRecord {
  nameBytes: Uint8Array;
  method: number; // 0 = STORE, 8 = DEFLATE
  crc32: number;
  compressedSize: number;
  uncompressedSize: number;
  offset: number;
}

const encoder = new TextEncoder();

const DEFLATE_SLICE_BYTES = 1024 * 1024; // 1 MB slices keep CompressionStream responsive

async function compressDeflateRawChunks(
  rawChunks: Uint8Array[],
  totalBytes: number,
  onProgress?: (fraction: number) => void,
  signal?: { aborted: boolean }
): Promise<Uint8Array[]> {
  const cs = new CompressionStream('deflate-raw');
  const writer = cs.writable.getWriter();
  const reader = cs.readable.getReader();

  const out: Uint8Array[] = [];
  let readErr: unknown = null;
  const readPromise = (async () => {
    try {
      while (true) {
        const { value, done } = await reader.read();
        if (done) break;
        if (value && value.byteLength > 0) {
          out.push(value);
        }
      }
    } catch (err) {
      readErr = err;
    }
  })();

  let written = 0;
  let lastEmit = performance.now();
  try {
    for (let i = 0; i < rawChunks.length; i++) {
      if (signal?.aborted) {
        try {
          await writer.abort();
        } catch {}
        try {
          await reader.cancel();
        } catch {}
        throw new DOMException('Export cancelled', 'AbortError');
      }
      const chunk = rawChunks[i];
      if (chunk.byteLength <= DEFLATE_SLICE_BYTES) {
        await writer.write(chunk as BufferSource);
        written += chunk.byteLength;
      } else {
        for (let off = 0; off < chunk.byteLength; off += DEFLATE_SLICE_BYTES) {
          if (signal?.aborted) {
            try {
              await writer.abort();
            } catch {}
            try {
              await reader.cancel();
            } catch {}
            throw new DOMException('Export cancelled', 'AbortError');
          }
          const slice = chunk.subarray(off, Math.min(chunk.byteLength, off + DEFLATE_SLICE_BYTES));
          await writer.write(slice as BufferSource);
          written += slice.byteLength;
        }
      }
      if (onProgress && totalBytes > 0) {
        const now = performance.now();
        if (now - lastEmit > 120 || written >= totalBytes) {
          onProgress(Math.min(1, written / totalBytes));
          lastEmit = now;
        }
      }
    }
    await writer.close();
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      throw err;
    }
    try {
      await writer.abort();
    } catch {}
    try {
      await reader.cancel();
    } catch {}
    throw err;
  }
  await readPromise;
  if (readErr) throw readErr;
  return out;
}

function getDosDateTime(date: Date): { dosTime: number; dosDate: number } {
  const year = Math.max(1980, date.getFullYear());
  const dosTime =
    (date.getHours() << 11) |
    (date.getMinutes() << 5) |
    (date.getSeconds() >> 1);
  const dosDate =
    ((year - 1980) << 9) |
    ((date.getMonth() + 1) << 5) |
    date.getDate();
  return { dosTime, dosDate };
}

export class StreamingZipBuilder {
  private parts: BlobPart[] = [];
  private entries: ZipEntryRecord[] = [];
  private offset = 0;
  private dosTime: number;
  private dosDate: number;

  constructor() {
    const dt = getDosDateTime(new Date());
    this.dosTime = dt.dosTime;
    this.dosDate = dt.dosDate;
  }

  async addEntryFromChunks(
    name: string,
    rawChunks: Uint8Array[],
    forceStore = false,
    options?: {
      onProgress?: (stage: 'crc' | 'deflate', fraction: number) => void;
      signal?: { aborted: boolean };
    }
  ): Promise<void> {
    const nameBytes = encoder.encode(name);
    let crc = 0xffffffff;
    let uncompressedSize = 0;
    let lastCrcEmit = performance.now();
    for (let i = 0; i < rawChunks.length; i++) {
      if (options?.signal?.aborted) {
        throw new DOMException('Export cancelled', 'AbortError');
      }
      const chunk = rawChunks[i];
      uncompressedSize += chunk.byteLength;
      crc = updateCrc32(crc, chunk);
      if (options?.onProgress) {
        const now = performance.now();
        if (now - lastCrcEmit > 120 || i === rawChunks.length - 1) {
          options.onProgress('crc', (i + 1) / Math.max(1, rawChunks.length));
          lastCrcEmit = now;
        }
      }
    }
    const finalCrc = finalizeCrc32(crc);

    let method = 0;
    let payloadChunks = rawChunks;
    let compressedSize = uncompressedSize;

    if (CAN_DEFLATE_NATIVE && !forceStore && uncompressedSize > 1024) {
      try {
        const deflated = await compressDeflateRawChunks(
          rawChunks,
          uncompressedSize,
          options?.onProgress
            ? (frac) => options.onProgress!('deflate', frac)
            : undefined,
          options?.signal
        );
        let dSize = 0;
        for (let i = 0; i < deflated.length; i++) dSize += deflated[i].byteLength;
        if (dSize < uncompressedSize) {
          method = 8;
          payloadChunks = deflated;
          compressedSize = dSize;
        }
      } catch (err) {
        if (err instanceof DOMException && err.name === 'AbortError') {
          throw err;
        }
        // Fallback to STORE silently
      }
    }

    const entryOffset = this.offset;
    const localHeader = new Uint8Array(30 + nameBytes.length);
    const dv = new DataView(localHeader.buffer);
    dv.setUint32(0, 0x04034b50, true); // Local file header signature
    dv.setUint16(4, 20, true); // Version needed
    dv.setUint16(6, 0x0800, true); // UTF-8 flag
    dv.setUint16(8, method, true);
    dv.setUint16(10, this.dosTime, true);
    dv.setUint16(12, this.dosDate, true);
    dv.setUint32(14, finalCrc, true);
    dv.setUint32(18, compressedSize, true);
    dv.setUint32(22, uncompressedSize, true);
    dv.setUint16(26, nameBytes.length, true);
    dv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    this.parts.push(localHeader);
    this.offset += localHeader.byteLength;
    for (let i = 0; i < payloadChunks.length; i++) {
      const c = payloadChunks[i];
      this.parts.push(c as BlobPart);
      this.offset += c.byteLength;
    }

    this.entries.push({
      nameBytes,
      method,
      crc32: finalCrc,
      compressedSize,
      uncompressedSize,
      offset: entryOffset,
    });
  }

  async addTextEntry(name: string, content: string): Promise<void> {
    await this.addEntryFromChunks(name, [encoder.encode(content)]);
  }

  buildBlob(mimeType: string): Blob {
    const cdStart = this.offset;
    let cdSize = 0;

    for (let i = 0; i < this.entries.length; i++) {
      const entry = this.entries[i];
      const header = new Uint8Array(46 + entry.nameBytes.length);
      const dv = new DataView(header.buffer);
      dv.setUint32(0, 0x02014b50, true); // Central directory file header signature
      dv.setUint16(4, 20, true); // Version made by
      dv.setUint16(6, 20, true); // Version needed
      dv.setUint16(8, 0x0800, true); // UTF-8 flag
      dv.setUint16(10, entry.method, true);
      dv.setUint16(12, this.dosTime, true);
      dv.setUint16(14, this.dosDate, true);
      dv.setUint32(16, entry.crc32, true);
      dv.setUint32(20, entry.compressedSize, true);
      dv.setUint32(24, entry.uncompressedSize, true);
      dv.setUint16(28, entry.nameBytes.length, true);
      dv.setUint16(30, 0, true); // Extra field length
      dv.setUint16(32, 0, true); // File comment length
      dv.setUint16(34, 0, true); // Disk number start
      dv.setUint16(36, 0, true); // Internal file attributes
      dv.setUint32(38, 0, true); // External file attributes
      dv.setUint32(42, entry.offset, true);
      header.set(entry.nameBytes, 46);
      this.parts.push(header);
      cdSize += header.byteLength;
    }

    const eocd = new Uint8Array(22);
    const dv = new DataView(eocd.buffer);
    dv.setUint32(0, 0x06054b50, true); // EOCD signature
    dv.setUint16(4, 0, true);
    dv.setUint16(6, 0, true);
    dv.setUint16(8, this.entries.length, true);
    dv.setUint16(10, this.entries.length, true);
    dv.setUint32(12, cdSize, true);
    dv.setUint32(16, cdStart, true);
    dv.setUint16(20, 0, true);
    this.parts.push(eocd);

    return new Blob(this.parts, { type: mimeType });
  }
}

export class FastXlsxWriter {
  private zip = new StreamingZipBuilder();
  private sheetNames: string[] = [];
  private usedSheetNames = new Set<string>();
  private numFmtToId = new Map<string, number>();
  private customNumFmts: { id: number; code: string }[] = [];
  private nextCustomFmtId = 164;
  private formatToStyleIdx = new Map<string, number>();
  private xfNumFmtIds: number[] = [];
  private headerStyleIdx = 0;

  // Active sheet streaming state
  private activeSheetName: string | null = null;
  private activeSheetRowNum = 0;
  private activeSheetChunks: Uint8Array[] = [];
  private activeXmlBuf: string[] = [];
  private activeXmlBufLen = 0;
  private activeColCount = 0;
  private sheetWriteChain: Promise<void> = Promise.resolve();

  constructor() {
    // Style 0: General
    this.registerStyle('General');
    // Style 1: Text (@)
    this.registerStyle('@');
    // Style 2: Integer (0)
    this.registerStyle('0');
    // Style 3: Decimal (0.00)
    this.registerStyle('0.00');
    // Style 4: Currency (#,##0.00)
    this.registerStyle('#,##0.00');
    // Style 5: Ratio (0.0000)
    this.registerStyle('0.0000');
    // Dedicated header style: Bold 10pt, horizontally & vertically centered
    this.headerStyleIdx = this.xfNumFmtIds.length;
    this.xfNumFmtIds.push(49);
  }

  registerStyle(numFmt: string): number {
    const code = numFmt || 'General';
    const existing = this.formatToStyleIdx.get(code);
    if (existing !== undefined) return existing;

    let fmtId: number | undefined = BUILTIN_NUM_FMTS[code];
    if (fmtId === undefined) {
      fmtId = this.numFmtToId.get(code);
      if (fmtId === undefined) {
        fmtId = this.nextCustomFmtId++;
        this.numFmtToId.set(code, fmtId);
        this.customNumFmts.push({ id: fmtId, code });
      }
    }
    const styleIdx = this.xfNumFmtIds.length;
    this.xfNumFmtIds.push(fmtId);
    this.formatToStyleIdx.set(code, styleIdx);
    return styleIdx;
  }

  getActiveRowCount(): number {
    return Math.max(0, this.activeSheetRowNum - 1);
  }

  private pushXml(xml: string): void {
    this.activeXmlBuf.push(xml);
    this.activeXmlBufLen += xml.length;
    if (this.activeXmlBufLen >= 524_288) {
      this.flushXmlBuffer();
    }
  }

  private flushXmlBuffer(): void {
    if (this.activeXmlBuf.length === 0) return;
    this.activeSheetChunks.push(encoder.encode(this.activeXmlBuf.join('')));
    this.activeXmlBuf = [];
    this.activeXmlBufLen = 0;
  }

  beginSheet(rawName: string, headers: string[], colWidths?: number[]): void {
    if (this.activeSheetName !== null) {
      throw new Error('Close active sheet with finishSheet() before starting a new sheet.');
    }
    const safeName = sanitizeSheetName(rawName, this.usedSheetNames);
    this.activeSheetName = safeName;
    this.activeSheetRowNum = 0;
    this.activeSheetChunks = [];
    this.activeXmlBuf = [];
    this.activeXmlBufLen = 0;
    this.activeColCount = headers.length;

    const isFirstSheet = this.sheetNames.length === 0;
    let intro =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<sheetViews><sheetView${isFirstSheet ? ' tabSelected="1"' : ''} workbookViewId="0">` +
      '<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>' +
      '<selection pane="topRight" activeCell="B1" sqref="B1"/>' +
      '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>' +
      '<selection pane="bottomRight" activeCell="B2" sqref="B2"/>' +
      '</sheetView></sheetViews>' +
      '<sheetFormatPr defaultRowHeight="14.4"/>';

    if (headers.length > 0) {
      intro += '<cols>';
      for (let c = 0; c < headers.length; c++) {
        const w = colWidths?.[c] ?? estimateHeaderColWidth(headers[c]);
        intro += `<col min="${c + 1}" max="${c + 1}" width="${w}" customWidth="1"/>`;
      }
      intro += '</cols>';
    }
    intro += '<sheetData>';
    this.pushXml(intro);

    // Header row (row 1): Bold 10pt, middle aligned (horizontal & vertical center)
    this.activeSheetRowNum = 1;
    let headerRowXml = '<row r="1" ht="16" customHeight="1">';
    for (let c = 0; c < headers.length; c++) {
      headerRowXml += writeXmlCellString(c, 1, headers[c], this.headerStyleIdx);
    }
    headerRowXml += '</row>';
    this.pushXml(headerRowXml);
  }

  appendRawRow(cellsXml: string): void {
    this.activeSheetRowNum++;
    this.pushXml(`<row r="${this.activeSheetRowNum}">${cellsXml}</row>`);
  }

  appendStringRow(values: string[]): void {
    const r = ++this.activeSheetRowNum;
    let rowXml = `<row r="${r}">`;
    const len = values.length;
    for (let c = 0; c < len; c++) {
      const v = values[c];
      if (v) rowXml += writeXmlCellString(c, r, v, 1);
    }
    rowXml += '</row>';
    this.pushXml(rowXml);
  }

  appendTypedRow(
    types: number[], // 0 = empty, 1 = string, 2 = number, 3 = bool
    strVals: string[],
    numVals: number[],
    styleIdxs: number[],
    colCount: number
  ): void {
    const r = ++this.activeSheetRowNum;
    let rowXml = `<row r="${r}">`;
    for (let c = 0; c < colCount; c++) {
      const t = types[c];
      if (t === 1) {
        const s = strVals[c];
        if (s) rowXml += writeXmlCellString(c, r, s, styleIdxs[c]);
      } else if (t === 2) {
        rowXml += writeXmlCellNumber(c, r, numVals[c], styleIdxs[c]);
      } else if (t === 3) {
        rowXml += writeXmlCellBool(c, r, numVals[c] !== 0);
      }
    }
    rowXml += '</row>';
    this.pushXml(rowXml);
  }

  finishSheet(): Promise<void> {
    if (this.activeSheetName === null) return this.sheetWriteChain;
    this.pushXml('</sheetData></worksheet>');
    this.flushXmlBuffer();

    const sheetIndex = this.sheetNames.length + 1;
    this.sheetNames.push(this.activeSheetName);
    const chunks = this.activeSheetChunks;
    this.activeSheetName = null;
    this.activeSheetChunks = [];
    this.activeXmlBuf = [];
    this.activeXmlBufLen = 0;

    this.sheetWriteChain = this.sheetWriteChain.then(() =>
      this.zip.addEntryFromChunks(`xl/worksheets/sheet${sheetIndex}.xml`, chunks)
    );
    return this.sheetWriteChain;
  }

  getSheetCount(): number {
    return this.sheetNames.length;
  }

  getActiveColCount(): number {
    return this.activeColCount;
  }

  getNextRowNum(): number {
    return this.activeSheetRowNum + 1;
  }

  static cellString(colIdx: number, rowNum: number, val: string, styleIdx = 1): string {
    return writeXmlCellString(colIdx, rowNum, val, styleIdx);
  }

  static cellNumber(colIdx: number, rowNum: number, val: number, styleIdx = 2): string {
    return writeXmlCellNumber(colIdx, rowNum, val, styleIdx);
  }

  static cellBool(colIdx: number, rowNum: number, val: boolean, styleIdx = 0): string {
    return writeXmlCellBool(colIdx, rowNum, val, styleIdx);
  }

  static cellEmpty(colIdx: number, rowNum: number, styleIdx = 1): string {
    return writeXmlCellEmpty(colIdx, rowNum, styleIdx);
  }

  private buildStylesXml(): string {
    let xml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">';

    if (this.customNumFmts.length > 0) {
      xml += `<numFmts count="${this.customNumFmts.length}">`;
      for (const f of this.customNumFmts) {
        xml += `<numFmt numFmtId="${f.id}" formatCode="${escapeXmlAttr(f.code)}"/>`;
      }
      xml += '</numFmts>';
    }

    xml +=
      '<fonts count="2">' +
      '<font><sz val="10"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>' +
      '<font><b/><sz val="10"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>' +
      '</fonts>' +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
      '<borders count="2">' +
      '<border><left/><right/><top/><bottom/><diagonal/></border>' +
      '<border>' +
      '<left style="thin"><color rgb="FF000000"/></left>' +
      '<right style="thin"><color rgb="FF000000"/></right>' +
      '<top style="thin"><color rgb="FF000000"/></top>' +
      '<bottom style="thin"><color rgb="FF000000"/></bottom>' +
      '<diagonal/>' +
      '</border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      `<cellXfs count="${this.xfNumFmtIds.length}">`;

    for (let i = 0; i < this.xfNumFmtIds.length; i++) {
      const fmtId = this.xfNumFmtIds[i];
      if (i === this.headerStyleIdx) {
        xml +=
          `<xf numFmtId="${fmtId}" fontId="1" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1">` +
          '<alignment horizontal="center" vertical="center"/>' +
          '</xf>';
      } else {
        xml +=
          fmtId === 0
            ? '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1"/>'
            : `<xf numFmtId="${fmtId}" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1"/>`;
      }
    }

    xml +=
      '</cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
      '</styleSheet>';
    return xml;
  }

  async buildBlob(): Promise<Blob> {
    if (this.activeSheetName !== null) {
      this.finishSheet();
    }
    await this.sheetWriteChain;

    const sheetCount = this.sheetNames.length;
    let contentTypes =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>';
    for (let i = 1; i <= sheetCount; i++) {
      contentTypes += `<Override PartName="/xl/worksheets/sheet${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
    }
    contentTypes += '</Types>';

    const rootRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    let workbookXml =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<bookViews><workbookView xWindow="0" yWindow="0"/></bookViews>' +
      '<sheets>';
    for (let i = 0; i < sheetCount; i++) {
      workbookXml += `<sheet name="${escapeXmlAttr(this.sheetNames[i])}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`;
    }
    workbookXml += '</sheets></workbook>';

    let workbookRels =
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">';
    for (let i = 0; i < sheetCount; i++) {
      workbookRels += `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`;
    }
    workbookRels += `<Relationship Id="rId${sheetCount + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`;
    workbookRels += '</Relationships>';

    await this.zip.addTextEntry('[Content_Types].xml', contentTypes);
    await this.zip.addTextEntry('_rels/.rels', rootRels);
    await this.zip.addTextEntry('xl/workbook.xml', workbookXml);
    await this.zip.addTextEntry('xl/_rels/workbook.xml.rels', workbookRels);
    await this.zip.addTextEntry('xl/styles.xml', this.buildStylesXml());

    return this.zip.buildBlob(XLSX_MIME);
  }
}
