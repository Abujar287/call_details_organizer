const NULL_LIKE_TOKENS = new Set(['null', 'none', 'nan', 'n/a', 'na', 'nil', '-', '—', '–']);

/**
 * Global shared MSISDN / ms_isdn normalizer & validator.
 *
 * Rules enforced across all tabs, previews, CSV exports, and Excel exports:
 *  a) Expand scientific notation and drop trailing ".0+", then strip all non-digits.
 *  b) If digit length is 11 (e.g., "017xxxxxxxx"), take the rightmost 10 digits (slice(-10)).
 *  c) If digit length is less than 10 or greater than 11, return null (row dropped by default).
 *  d) The 10-digit value MUST start with 13, 14, 15, 16, 17, 18, or 19; otherwise return null.
 *  e) Return the valid value as a safe integer Number (for numeric Excel format `0`).
 */
export function normalizeValidMsisdn(raw: string | number | null | undefined): number | null {
  if (raw === null || raw === undefined) return null;

  let s: string;
  if (typeof raw === 'number') {
    if (!Number.isFinite(raw) || raw < 0) return null;
    if (Number.isInteger(raw)) {
      if (raw >= 1_300_000_000 && raw <= 1_999_999_999) {
        return raw;
      }
      if (raw < 1_000_000_000 || raw >= 100_000_000_000) {
        return null;
      }
      s = String(raw);
    } else {
      s = Math.round(raw).toFixed(0);
    }
  } else {
    const len = raw.length;
    if (len === 10) {
      // Fast O(1) path for clean 10-digit strings like "1712345678"
      const c0 = raw.charCodeAt(0);
      const c1 = raw.charCodeAt(1);
      if (c0 === 49 && c1 >= 51 && c1 <= 57) {
        let allDigits = true;
        for (let i = 2; i < 10; i++) {
          const ch = raw.charCodeAt(i);
          if (ch < 48 || ch > 57) {
            allDigits = false;
            break;
          }
        }
        if (allDigits) return Number(raw);
      }
    } else if (len === 11) {
      // Fast O(1) path for clean 11-digit strings like "01712345678"
      const c0 = raw.charCodeAt(0);
      const c1 = raw.charCodeAt(1);
      const c2 = raw.charCodeAt(2);
      if (c0 >= 48 && c0 <= 57 && c1 === 49 && c2 >= 51 && c2 <= 57) {
        let allDigits = true;
        for (let i = 3; i < 11; i++) {
          const ch = raw.charCodeAt(i);
          if (ch < 48 || ch > 57) {
            allDigits = false;
            break;
          }
        }
        if (allDigits) return Number(raw.slice(1));
      }
    }

    s = raw.trim();
    if (!s) return null;
    if (NULL_LIKE_TOKENS.has(s.toLowerCase())) return null;

    if (/^[+-]?\d+(?:\.\d+)?[eE][+-]?\d+$/.test(s)) {
      const n = Number(s);
      if (!Number.isFinite(n) || n < 0) return null;
      s = Math.round(n).toFixed(0);
    } else {
      s = s.replace(/\.0+$/, '');
    }
  }

  let digits = s.replace(/\D+/g, '');
  if (!digits) return null;

  if (digits.length === 11) {
    digits = digits.slice(-10);
  } else if (digits.length !== 10) {
    return null;
  }

  // Must start with 13, 14, 15, 16, 17, 18, or 19
  if (digits.charCodeAt(0) !== 49) return null; // '1'
  const second = digits.charCodeAt(1);
  if (second < 51 || second > 57) return null; // '3'..'9'

  const num = Number(digits);
  return Number.isSafeInteger(num) ? num : null;
}

/**
 * Returns the normalized 10-digit integer string (e.g. "1712345678"),
 * or "" if the MSISDN is invalid.
 */
export function normalizeValidMsisdnString(raw: string | number | null | undefined): string {
  const n = normalizeValidMsisdn(raw);
  return n === null ? '' : String(n);
}

/**
 * Returns true iff the value normalizes to a valid 10-digit MSISDN starting with 13–19.
 */
export function isValidNormalizedMsisdn(raw: string | number | null | undefined): boolean {
  return normalizeValidMsisdn(raw) !== null;
}

/**
 * Fast zero-allocation UTF-8 byte-slice equivalent of `isValidNormalizedMsisdn`
 * for high-speed CSV streaming in Web Workers.
 * Falls back to full string normalization when scientific notation is detected.
 */
export function isValidMsisdnBytesNormalized(
  bytes: Uint8Array,
  start: number,
  end: number,
  decoder: TextDecoder
): boolean {
  while (start < end && bytes[start] <= 32) start++;
  while (end > start && bytes[end - 1] <= 32) end--;
  if (end - start >= 2 && bytes[start] === 34 && bytes[end - 1] === 34) {
    start++;
    end--;
    while (start < end && bytes[start] <= 32) start++;
    while (end > start && bytes[end - 1] <= 32) end--;
  }
  if (start >= end) return false;

  // Check for scientific notation ('e'/'E') — rare, fall back to full parser
  for (let i = start; i < end; i++) {
    const b = bytes[i];
    if (b === 101 || b === 69) {
      return normalizeValidMsisdn(decoder.decode(bytes.subarray(start, end))) !== null;
    }
  }

  // Strip trailing ".0+" before counting digits
  let dotCheck = end - 1;
  while (dotCheck > start && bytes[dotCheck] === 48) dotCheck--;
  if (dotCheck > start && dotCheck < end - 1 && bytes[dotCheck] === 46) {
    end = dotCheck;
  }

  // Collect up to 12 digit bytes while ignoring non-digits
  let dCount = 0;
  let d0 = 0;
  let d1 = 0;
  let d2 = 0;
  for (let i = start; i < end; i++) {
    const b = bytes[i];
    if (b >= 48 && b <= 57) {
      if (dCount === 0) d0 = b;
      else if (dCount === 1) d1 = b;
      else if (dCount === 2) d2 = b;
      dCount++;
      if (dCount > 11) return false;
    }
  }

  if (dCount === 10) {
    return d0 === 49 && d1 >= 51 && d1 <= 57;
  }
  if (dCount === 11) {
    return d1 === 49 && d2 >= 51 && d2 <= 57;
  }
  return false;
}
