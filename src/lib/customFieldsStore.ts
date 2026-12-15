export type CustomFieldEntityType =
  | 'material'
  | 'employee'
  | 'equipmentVehicle'
  | 'diesel';

export interface SavedCustomFieldsEntry {
  entityType: CustomFieldEntityType;
  recordKey: string;
  label: string;
  fields: Record<string, string>;
  updatedAt: string;
}

const LEGACY_STORAGE_KEY = 'manual_inventory_custom_fields_v1';

function storageKeyForUid(uid?: string): string {
  return uid ? `${LEGACY_STORAGE_KEY}_${uid}` : LEGACY_STORAGE_KEY;
}

function readStorageMap(key: string): Record<string, SavedCustomFieldsEntry> {
  if (typeof window === 'undefined') return {};
  try {
    const raw = window.localStorage.getItem(key);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, SavedCustomFieldsEntry>;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function loadAllCustomFields(
  uid?: string,
  includeLegacy = false
): Record<string, SavedCustomFieldsEntry> {
  const scoped = readStorageMap(storageKeyForUid(uid));
  if (!uid || !includeLegacy) return scoped;
  const legacy = readStorageMap(LEGACY_STORAGE_KEY);
  return { ...legacy, ...scoped };
}

export function buildCustomFieldStorageId(
  entityType: CustomFieldEntityType,
  recordKey: string
): string {
  return `${entityType}:${recordKey}`;
}

export function saveCustomFieldsBatch(
  entries: SavedCustomFieldsEntry[],
  uid?: string
): void {
  if (typeof window === 'undefined' || entries.length === 0) return;
  try {
    const key = storageKeyForUid(uid);
    const current = readStorageMap(key);
    for (const entry of entries) {
      if (Object.keys(entry.fields).length === 0) continue;
      const storageId = buildCustomFieldStorageId(
        entry.entityType,
        entry.recordKey
      );
      const prevFields = current[storageId]?.fields || {};
      current[storageId] = {
        ...entry,
        fields: { ...prevFields, ...entry.fields },
      };
    }
    window.localStorage.setItem(key, JSON.stringify(current));
  } catch {
    // Ignore localStorage quota failures so Firestore imports never fail
  }
}

export function getCustomFieldsForRecord(
  entityType: CustomFieldEntityType,
  recordKey: string,
  uid?: string,
  includeLegacy = false
): Record<string, string> | null {
  const all = loadAllCustomFields(uid, includeLegacy);
  const entry = all[buildCustomFieldStorageId(entityType, recordKey)];
  if (!entry || Object.keys(entry.fields).length === 0) return null;
  return entry.fields;
}
