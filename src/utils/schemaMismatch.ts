import { COLUMN_TYPE_LABELS, type ColumnConfig } from '../types/schema';
import { canonicalizeStandardSchemaKey } from './formatters';
import {
  STANDARD_ORGANIZED_SCHEMA,
  isNullLikeValue,
  parseDatePartsSmart,
  parseDurationSeconds,
} from './typeEngine';

const EXPECTED_SCHEMA_MAP = new Map(STANDARD_ORGANIZED_SCHEMA.map((f) => [f.key, f]));

export function getExpectedFormatMismatch(
  col: ColumnConfig,
  sampleValue?: string
): string | null {
  const key = canonicalizeStandardSchemaKey(col.name);
  const spec = EXPECTED_SCHEMA_MAP.get(key);
  if (!spec) return null;

  const val = (sampleValue ?? '').trim();

  if (spec.kind === 'datetime64') {
    if (col.type !== 'date') {
      return `Expected datetime64 (Date), got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (
      col.dateFormat !== 'YYYY-MM-DD HH:mm:ss' &&
      col.dateFormat !== 'ISO' &&
      col.dateFormat !== 'custom'
    ) {
      return `Expected date+time format, got ${col.dateFormat}`;
    }
    if (val !== '' && !isNullLikeValue(val) && !parseDatePartsSmart(val, 'DMY', null)) {
      return `Sample "${val}" is not a valid datetime`;
    }
    return null;
  }

  if (spec.kind === 'date') {
    if (col.type !== 'date') {
      return `Expected date, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (val !== '' && !isNullLikeValue(val) && !parseDatePartsSmart(val, 'DMY', null)) {
      return `Sample "${val}" is not a valid date`;
    }
    return null;
  }

  if (spec.kind === 'duration') {
    if (col.type !== 'duration') {
      return `Expected duration, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (val !== '' && !isNullLikeValue(val) && parseDurationSeconds(val, false) === null) {
      return `Sample "${val}" is not a valid duration`;
    }
    return null;
  }

  if (spec.kind === 'int') {
    if (col.type !== 'integer') {
      return `Expected integer, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    if (val !== '' && !isNullLikeValue(val)) {
      const num = Number(val);
      if (!/^[+-]?\d+$/.test(val) || !Number.isInteger(num)) {
        return `Sample "${val}" is not an integer`;
      }
      if (spec.maxInt !== undefined && (num < 0 || num > spec.maxInt)) {
        return `Sample "${val}" outside 0–${spec.maxInt}`;
      }
    }
    return null;
  }

  if (spec.kind === 'int_or_str') {
    if (col.type !== 'integer' && col.type !== 'string') {
      return `Expected int/str, got ${COLUMN_TYPE_LABELS[col.type]}`;
    }
    return null;
  }

  // kind === 'str'
  if (col.type !== 'string' && col.type !== 'time_period' && col.type !== 'talktime_mapping') {
    return `Expected text, got ${COLUMN_TYPE_LABELS[col.type]}`;
  }
  return null;
}
