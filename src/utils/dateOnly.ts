const MONTHS: Record<string, number> = {
  jan: 0, january: 0,
  feb: 1, february: 1,
  mar: 2, march: 2,
  apr: 3, april: 3,
  may: 4,
  jun: 5, june: 5,
  jul: 6, july: 6,
  aug: 7, august: 7,
  sep: 8, sept: 8, september: 8,
  oct: 9, october: 9,
  nov: 10, november: 10,
  dec: 11, december: 11,
};

const ISO_DATE_RE =
  /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s](\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?$/i;
const DMY_DATE_RE =
  /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\s*(AM|PM))?)?$/i;
const NAMED_DMY_RE =
  /^(\d{1,2})[\s\-/]+([A-Za-z]+)[\s\-/,]+(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;
const NAMED_MDY_RE =
  /^([A-Za-z]+)[\s\-]+(\d{1,2}),?\s+(\d{2}|\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/;

const DAYS_IN_MONTH = [0, 31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];

export interface ParsedDateParts {
  year: number;
  month: number;
  day: number;
  hour: number;
  minute: number;
  second: number;
  hasTime: boolean;
}

export function pad2(n: number): string {
  return n < 10 ? `0${n}` : String(n);
}

export function isBlank(raw: string | undefined | null): boolean {
  if (raw === undefined || raw === null) return true;
  const len = raw.length;
  if (len === 0) return true;
  if (raw.charCodeAt(0) > 32 && raw.charCodeAt(len - 1) > 32) return false;
  return raw.trim().length === 0;
}

export function trimFast(s: string): string {
  const len = s.length;
  if (len === 0) return s;
  if (s.charCodeAt(0) > 32 && s.charCodeAt(len - 1) > 32) return s;
  return s.trim();
}

function normalizeParsedYear(rawYear: string): number {
  const y = Number(rawYear);
  if (rawYear.length === 2) {
    return y >= 70 ? 1900 + y : 2000 + y;
  }
  return y;
}

function isValidCalendarDate(year: number, month: number, day: number): boolean {
  if (year < 1900 || year > 2200 || month < 1 || month > 12 || day < 1) {
    return false;
  }
  let maxDay = DAYS_IN_MONTH[month];
  if (month === 2 && year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0)) {
    maxDay = 29;
  }
  return day <= maxDay;
}

export function twoDigitsAt(s: string, i: number): number {
  const a = s.charCodeAt(i) - 48;
  const b = s.charCodeAt(i + 1) - 48;
  if (a < 0 || a > 9 || b < 0 || b > 9) return -1;
  return a * 10 + b;
}

function fourDigitsAt(s: string, i: number): number {
  const a = s.charCodeAt(i) - 48;
  const b = s.charCodeAt(i + 1) - 48;
  const c = s.charCodeAt(i + 2) - 48;
  const d = s.charCodeAt(i + 3) - 48;
  if (a < 0 || a > 9 || b < 0 || b > 9 || c < 0 || c > 9 || d < 0 || d > 9) return -1;
  return a * 1000 + b * 100 + c * 10 + d;
}

function read1Or2Digits(s: string, pos: number, len: number): { val: number; next: number } | null {
  if (pos >= len) return null;
  const d1 = s.charCodeAt(pos) - 48;
  if (d1 < 0 || d1 > 9) return null;
  if (pos + 1 < len) {
    const d2 = s.charCodeAt(pos + 1) - 48;
    if (d2 >= 0 && d2 <= 9) {
      return { val: d1 * 10 + d2, next: pos + 2 };
    }
  }
  return { val: d1, next: pos + 1 };
}

let lastYmKey = '';
let lastYmVal: { year: number; month: number } | null = null;

export function parseYearMonthInts(ym: string | null | undefined): { year: number; month: number } | null {
  if (!ym || ym.length < 7) return null;
  if (ym === lastYmKey) return lastYmVal;
  const dash = ym.indexOf('-');
  if (dash <= 0) return null;
  const year = Number(ym.slice(0, dash));
  const month = Number(ym.slice(dash + 1));
  if (!Number.isInteger(year) || !Number.isInteger(month) || month < 1 || month > 12) {
    lastYmKey = ym;
    lastYmVal = null;
    return null;
  }
  const res = { year, month };
  lastYmKey = ym;
  lastYmVal = res;
  return res;
}

/**
 * Zero-allocation fast parser for ISO (YYYY[-/]M[M][-/]D[D][ ...]) and DMY/MDY
 * (D[D][-/.]M[M][-/.]YY[YY][ H[H]:mm[:ss][ AM|PM]]) strings. Matches ISO_DATE_RE and DMY_DATE_RE identically.
 */
function parseDatePartsFast(s: string, orderHint: 'DMY' | 'MDY'): ParsedDateParts | null {
  const len = s.length;
  if (len < 6) return null;

  // 1) Try ISO-order: 4-digit year followed by '-' or '/'
  if (len >= 8) {
    const c4 = s.charCodeAt(4);
    if (c4 === 45 || c4 === 47) {
      const year = fourDigitsAt(s, 0);
      if (year >= 1900) {
        const mInfo = read1Or2Digits(s, 5, len);
        if (mInfo && mInfo.next < len) {
          const sep2 = s.charCodeAt(mInfo.next);
          if (sep2 === 45 || sep2 === 47) {
            const dInfo = read1Or2Digits(s, mInfo.next + 1, len);
            if (dInfo) {
              const month = mInfo.val;
              const day = dInfo.val;
              let idx = dInfo.next;
              if (idx === len) {
                return isValidCalendarDate(year, month, day)
                  ? { year, month, day, hour: 0, minute: 0, second: 0, hasTime: false }
                  : null;
              }
              const tSep = s.charCodeAt(idx);
              if (tSep === 84 || tSep === 116 || tSep === 32) {
                idx++;
                const hInfo = read1Or2Digits(s, idx, len);
                if (hInfo && hInfo.next < len && s.charCodeAt(hInfo.next) === 58) {
                  const minStart = hInfo.next + 1;
                  if (minStart + 1 < len) {
                    const minute = twoDigitsAt(s, minStart);
                    if (minute >= 0 && minute < 60) {
                      idx = minStart + 2;
                      let second = 0;
                      if (idx < len && s.charCodeAt(idx) === 58) {
                        if (idx + 2 < len) {
                          second = twoDigitsAt(s, idx + 1);
                          if (second < 0 || second >= 60) return null;
                          idx += 3;
                        } else {
                          return null;
                        }
                      }
                      // Optional .fraction
                      if (idx < len && s.charCodeAt(idx) === 46) {
                        idx++;
                        if (idx >= len || s.charCodeAt(idx) < 48 || s.charCodeAt(idx) > 57) return null;
                        while (idx < len && s.charCodeAt(idx) >= 48 && s.charCodeAt(idx) <= 57) idx++;
                      }
                      // Optional Z or +/-HH:?MM
                      if (idx < len) {
                        const tz = s.charCodeAt(idx);
                        if ((tz === 90 || tz === 122) && idx + 1 === len) {
                          idx++;
                        } else if ((tz === 43 || tz === 45) && idx + 4 < len) {
                          const tzh = twoDigitsAt(s, idx + 1);
                          if (tzh < 0) return null;
                          const off = s.charCodeAt(idx + 3) === 58 ? idx + 4 : idx + 3;
                          if (off + 2 !== len) return null;
                          if (twoDigitsAt(s, off) < 0) return null;
                          idx = len;
                        }
                      }
                      if (
                        idx === len &&
                        hInfo.val >= 0 &&
                        hInfo.val < 24 &&
                        isValidCalendarDate(year, month, day)
                      ) {
                        return { year, month, day, hour: hInfo.val, minute, second, hasTime: true };
                      }
                    }
                  }
                }
              }
            }
          }
        }
      }
    }
  }

  // 2) Try DMY / MDY: D[D][-/.]M[M][-/.](YY|YYYY)[ H[H]:mm[:ss][ AM|PM]]
  const p1 = read1Or2Digits(s, 0, len);
  if (p1 && p1.next < len) {
    const sep1 = s.charCodeAt(p1.next);
    if (sep1 === 47 || sep1 === 45 || sep1 === 46) {
      const p2 = read1Or2Digits(s, p1.next + 1, len);
      if (p2 && p2.next < len) {
        const sep2 = s.charCodeAt(p2.next);
        if (sep2 === 47 || sep2 === 45 || sep2 === 46) {
          const yStart = p2.next + 1;
          let year = -1;
          let idx = yStart;
          if (yStart + 4 <= len) {
            const y4 = fourDigitsAt(s, yStart);
            if (y4 >= 0) {
              year = y4;
              idx = yStart + 4;
            }
          }
          if (year < 0 && yStart + 2 <= len) {
            const y2 = twoDigitsAt(s, yStart);
            if (y2 >= 0) {
              // Ensure 3rd char is not a digit
              if (yStart + 2 === len || s.charCodeAt(yStart + 2) < 48 || s.charCodeAt(yStart + 2) > 57) {
                year = y2 >= 70 ? 1900 + y2 : 2000 + y2;
                idx = yStart + 2;
              }
            }
          }
          if (year >= 1900) {
            const a = p1.val;
            const b = p2.val;
            let day = a;
            let month = b;
            if (a > 12 && b <= 12) {
              day = a;
              month = b;
            } else if (b > 12 && a <= 12) {
              month = a;
              day = b;
            } else if (orderHint === 'MDY') {
              month = a;
              day = b;
            }

            if (idx === len) {
              return isValidCalendarDate(year, month, day)
                ? { year, month, day, hour: 0, minute: 0, second: 0, hasTime: false }
                : null;
            }

            if (s.charCodeAt(idx) <= 32) {
              while (idx < len && s.charCodeAt(idx) <= 32) idx++;
              const hInfo = read1Or2Digits(s, idx, len);
              if (hInfo && hInfo.next < len && s.charCodeAt(hInfo.next) === 58) {
                const minStart = hInfo.next + 1;
                if (minStart + 1 < len) {
                  const minute = twoDigitsAt(s, minStart);
                  if (minute >= 0 && minute < 60) {
                    idx = minStart + 2;
                    let second = 0;
                    if (idx < len && s.charCodeAt(idx) === 58) {
                      if (idx + 2 < len) {
                        second = twoDigitsAt(s, idx + 1);
                        if (second < 0 || second >= 60) return null;
                        idx += 3;
                      } else {
                        return null;
                      }
                    }
                    let hour = hInfo.val;
                    if (idx < len) {
                      while (idx < len && s.charCodeAt(idx) <= 32) idx++;
                      if (idx + 2 === len && (s.charCodeAt(idx + 1) === 77 || s.charCodeAt(idx + 1) === 109)) {
                        const c0 = s.charCodeAt(idx);
                        if (c0 === 80 || c0 === 112) {
                          if (hour < 12) hour += 12;
                          idx += 2;
                        } else if (c0 === 65 || c0 === 97) {
                          if (hour === 12) hour = 0;
                          idx += 2;
                        }
                      }
                    }
                    if (idx === len && hour >= 0 && hour < 24 && isValidCalendarDate(year, month, day)) {
                      return { year, month, day, hour, minute, second, hasTime: true };
                    }
                  }
                }
              }
            }
          }
        }
      }
    }
  }

  return null;
}

export function parseDateParts(raw: string, orderHint: 'DMY' | 'MDY' = 'DMY'): ParsedDateParts | null {
  const s = trimFast(raw);
  if (!s || s.length < 6) return null;

  const fast = parseDatePartsFast(s, orderHint);
  if (fast) return fast;

  const isoMatch = s.match(ISO_DATE_RE);
  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);
    const hour = isoMatch[4] !== undefined ? Number(isoMatch[4]) : 0;
    const minute = isoMatch[5] !== undefined ? Number(isoMatch[5]) : 0;
    const second = isoMatch[6] !== undefined ? Number(isoMatch[6]) : 0;
    if (isValidCalendarDate(year, month, day) && hour < 24 && minute < 60 && second < 60) {
      return { year, month, day, hour, minute, second, hasTime: isoMatch[4] !== undefined };
    }
    return null;
  }

  const dmyMatch = s.match(DMY_DATE_RE);
  if (dmyMatch) {
    const a = Number(dmyMatch[1]);
    const b = Number(dmyMatch[2]);
    const year = normalizeParsedYear(dmyMatch[3]);
    let hour = dmyMatch[4] !== undefined ? Number(dmyMatch[4]) : 0;
    const minute = dmyMatch[5] !== undefined ? Number(dmyMatch[5]) : 0;
    const second = dmyMatch[6] !== undefined ? Number(dmyMatch[6]) : 0;
    const ampm = dmyMatch[7]?.toUpperCase();
    if (ampm === 'PM' && hour < 12) hour += 12;
    if (ampm === 'AM' && hour === 12) hour = 0;

    let day = a;
    let month = b;
    if (a > 12 && b <= 12) {
      day = a;
      month = b;
    } else if (b > 12 && a <= 12) {
      month = a;
      day = b;
    } else if (orderHint === 'MDY') {
      month = a;
      day = b;
    }

    if (isValidCalendarDate(year, month, day) && hour < 24 && minute < 60 && second < 60) {
      return { year, month, day, hour, minute, second, hasTime: dmyMatch[4] !== undefined };
    }
    return null;
  }

  const namedDmy = s.match(NAMED_DMY_RE);
  if (namedDmy) {
    const day = Number(namedDmy[1]);
    const monthIdx = MONTHS[namedDmy[2].toLowerCase()];
    const year = normalizeParsedYear(namedDmy[3]);
    const hour = namedDmy[4] !== undefined ? Number(namedDmy[4]) : 0;
    const minute = namedDmy[5] !== undefined ? Number(namedDmy[5]) : 0;
    const second = namedDmy[6] !== undefined ? Number(namedDmy[6]) : 0;
    if (monthIdx !== undefined && isValidCalendarDate(year, monthIdx + 1, day)) {
      return { year, month: monthIdx + 1, day, hour, minute, second, hasTime: namedDmy[4] !== undefined };
    }
    return null;
  }

  const namedMdy = s.match(NAMED_MDY_RE);
  if (namedMdy) {
    const monthIdx = MONTHS[namedMdy[1].toLowerCase()];
    const day = Number(namedMdy[2]);
    const year = normalizeParsedYear(namedMdy[3]);
    const hour = namedMdy[4] !== undefined ? Number(namedMdy[4]) : 0;
    const minute = namedMdy[5] !== undefined ? Number(namedMdy[5]) : 0;
    const second = namedMdy[6] !== undefined ? Number(namedMdy[6]) : 0;
    if (monthIdx !== undefined && isValidCalendarDate(year, monthIdx + 1, day)) {
      return { year, month: monthIdx + 1, day, hour, minute, second, hasTime: namedMdy[4] !== undefined };
    }
    return null;
  }

  return null;
}

function parseExcelSerialToDateParts(raw: string): ParsedDateParts | null {
  const s = raw.trim();
  if (!/^\d{4,5}(\.\d+)?$/.test(s)) return null;
  const serial = Number(s);
  if (!Number.isFinite(serial) || serial < 20000 || serial > 80000) return null;
  const utcDays = Math.floor(serial - 25569);
  const fractionalDay = serial - Math.floor(serial);
  const totalSeconds = Math.round(fractionalDay * 86400);
  const d = new Date(utcDays * 86400 * 1000);
  return {
    year: d.getUTCFullYear(),
    month: d.getUTCMonth() + 1,
    day: d.getUTCDate(),
    hour: Math.floor(totalSeconds / 3600) % 24,
    minute: Math.floor((totalSeconds % 3600) / 60),
    second: totalSeconds % 60,
    hasTime: fractionalDay > 0,
  };
}

const DATE_PARSE_CACHE = new Map<string, ParsedDateParts | null>();
const MAX_DATE_PARSE_CACHE = 4096;

/**
 * Parses a date string or Excel serial, resolving ambiguous DD/MM vs MM/DD dates
 * in favor of `expectedMonthKey` (e.g. "2023-12") when only one interpretation matches it.
 */
export function parseDatePartsSmart(
  raw: string | undefined | null,
  orderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): ParsedDateParts | null {
  if (isBlank(raw)) return null;
  const trimmed = trimFast(raw!);

  // Zero-cache fast path for standard date/time strings (avoids Map & template key churn on 10M+ timestamps)
  const fast = parseDatePartsFast(trimmed, orderHint);
  if (fast) {
    if (expectedMonthKey) {
      const expYm = parseYearMonthInts(expectedMonthKey);
      if (expYm && (fast.year !== expYm.year || fast.month !== expYm.month)) {
        // Only swap DMY/MDY if input was DMY/MDY-ordered (first field <= 2 digits)
        const c1 = trimmed.charCodeAt(1);
        const c2 = trimmed.charCodeAt(2);
        if (c1 === 47 || c1 === 45 || c1 === 46 || c2 === 47 || c2 === 45 || c2 === 46) {
          const alt = parseDatePartsFast(trimmed, orderHint === 'DMY' ? 'MDY' : 'DMY');
          if (alt && alt.year === expYm.year && alt.month === expYm.month) {
            return alt;
          }
        }
      }
    }
    return fast;
  }

  const cacheKey = `${orderHint}|${expectedMonthKey ?? ''}|${trimmed}`;
  const cached = DATE_PARSE_CACHE.get(cacheKey);
  if (cached !== undefined) {
    return cached;
  }

  let result: ParsedDateParts | null =
    parseDateParts(trimmed, orderHint) ?? parseExcelSerialToDateParts(trimmed);

  if (result && expectedMonthKey) {
    const primaryKey = `${result.year}-${pad2(result.month)}`;
    if (primaryKey !== expectedMonthKey) {
      const m = trimmed.match(DMY_DATE_RE);
      if (m) {
        const a = Number(m[1]);
        const b = Number(m[2]);
        if (a <= 12 && b <= 12 && a !== b) {
          const altOrder: 'DMY' | 'MDY' = orderHint === 'DMY' ? 'MDY' : 'DMY';
          const alt = parseDateParts(trimmed, altOrder);
          if (alt && `${alt.year}-${pad2(alt.month)}` === expectedMonthKey) {
            result = alt;
          }
        }
      }
    }
  }

  if (DATE_PARSE_CACHE.size >= MAX_DATE_PARSE_CACHE) {
    DATE_PARSE_CACHE.clear();
  }
  DATE_PARSE_CACHE.set(cacheKey, result);
  return result;
}

/**
 * Extracts canonical date string (YYYY-MM-DD) from a date/datetime string or Excel serial number.
 */
export function extractDateOnly(
  raw: string | undefined | null,
  orderHint: 'DMY' | 'MDY' = 'DMY',
  expectedMonthKey?: string | null
): string | null {
  const parts = parseDatePartsSmart(raw, orderHint, expectedMonthKey);
  if (!parts) return null;
  return `${parts.year}-${pad2(parts.month)}-${pad2(parts.day)}`;
}

export { MONTHS, normalizeParsedYear };
