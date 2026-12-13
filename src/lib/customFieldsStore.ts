export type CustomFieldEntityType =
  | 'material'
  | 'employee'
  | 'equipmentVehicle';

export interface SavedCustomFieldsEntry {
  entityType: CustomFieldEntityType;
  recordKey: string;
  label: string;
  fields: Record<string, string>;
  updatedAt: string;
}

const STORAGE_KEY = 'manual_inventory_custom_fields_v1';

export function loadAllCustomFields(): Record<string, SavedCustomFieldsEntry> {
  if (typeof window === 'undefined') return {};
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return {};
    const parsed = JSON.parse(raw) as Record<string, SavedCustomFieldsEntry>;
    return parsed && typeof parsed === 'object' ? parsed : {};
  } catch {
    return {};
  }
}

export function buildCustomFieldStorageId(
  entityType: CustomFieldEntityType,
  recordKey: string
): string {
  return `${entityType}:${recordKey}`;
}

export function saveCustomFieldsBatch(entries: SavedCustomFieldsEntry[]): void {
  if (typeof window === 'undefined' || entries.length === 0) return;
  try {
    const current = loadAllCustomFields();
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
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(current));
  } catch {
    // Ignore localStorage quota failures so Firestore imports never fail
  }
}

export function getCustomFieldsForRecord(
  entityType: CustomFieldEntityType,
  recordKey: string
): Record<string, string> | null {
  const all = loadAllCustomFields();
  const entry = all[buildCustomFieldStorageId(entityType, recordKey)];
  if (!entry || Object.keys(entry.fields).length === 0) return null;
  return entry.fields;
}
