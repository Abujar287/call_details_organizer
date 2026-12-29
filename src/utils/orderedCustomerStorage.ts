// No uploaded file data is persisted in IndexedDB or localStorage.
// Everything runs purely in memory after the user selects a folder or files.

const LEGACY_DB_NAME = 'sheettype_ordered_ref_db';
const LEGACY_LOCAL_KEYS = [
  'telesales_lead_status_custom_map_v1',
  'telesales_all_city_cold_fixed_v1',
  'telesales_extra_folder_name_v1',
  'telesales_extra_folder_paths_v1',
] as const;

export function purgeLegacyStoredData(): void {
  try {
    if (typeof indexedDB !== 'undefined') {
      indexedDB.deleteDatabase(LEGACY_DB_NAME);
    }
  } catch {
    // Ignore
  }
  try {
    if (typeof localStorage !== 'undefined') {
      for (const key of LEGACY_LOCAL_KEYS) {
        localStorage.removeItem(key);
      }
    }
  } catch {
    // Ignore
  }
}
