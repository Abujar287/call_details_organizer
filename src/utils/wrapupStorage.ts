import type { WrapupMapping } from '../types/schema';

const WRAPUP_MAP_STORAGE_KEY = 'telesales_wrapup_custom_map_v1';

/**
 * Synchronously reads a saved Wrap-up mapping from localStorage.
 * Returns null if no valid saved mapping exists so callers can lazily load DEFAULT_WRAPUP_MAPPING.
 */
export function readSavedWrapupMapping(): WrapupMapping | null {
  try {
    if (typeof localStorage === 'undefined') return null;
    const raw = localStorage.getItem(WRAPUP_MAP_STORAGE_KEY);
    if (raw === null) return null;
    const parsed = JSON.parse(raw) as unknown;
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      return null;
    }
    const out: WrapupMapping = {};
    for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
      if (k === '__proto__' || k === 'constructor' || k === 'prototype') continue;
      if (typeof v === 'string' && v !== k) {
        out[k] = v;
      }
    }
    return out;
  } catch {
    return null;
  }
}

export function saveWrapupMapping(map: WrapupMapping): void {
  try {
    if (typeof localStorage === 'undefined') return;
    localStorage.setItem(WRAPUP_MAP_STORAGE_KEY, JSON.stringify(map));
  } catch {
    // Ignore storage quota errors
  }
}
