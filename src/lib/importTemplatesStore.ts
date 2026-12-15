import type { SharedImportTemplate } from '../types/inventory';
import type { ImportModule, TargetFieldKey } from './universalImporter';

export interface TemplateColumnRule {
  colIndex: number;
  headerText: string;
  mappedTo: TargetFieldKey;
}

export type TemplateScope = 'shared' | 'personal' | 'builtin';

export interface SavedImportTemplate {
  id: string;
  name: string;
  module: ImportModule;
  headerMode: 'row' | 'none';
  headerRowIndex: number;
  columns: TemplateColumnRule[];
  options: {
    defaultUom?: string;
    defaultDepartment?: string;
    stockMode?: 'opening' | 'addition';
    dieselImportMode?: 'auto' | 'issue' | 'addition' | 'opening' | 'adjustment';
    appendCustomToText?: boolean;
  };
  scope?: TemplateScope;
  published?: boolean;
  builtIn?: boolean;
  createdByUid?: string;
  createdByEmail: string;
  updatedAt: string;
}

const STORAGE_KEY_PREFIX = 'manual_inventory_import_templates_v1';

function storageKeyForUid(uid?: string): string {
  return uid ? `${STORAGE_KEY_PREFIX}_${uid}` : STORAGE_KEY_PREFIX;
}

export const BUILTIN_IMPORT_TEMPLATES: SavedImportTemplate[] = [
  {
    id: 'builtin_diesel_issue_register',
    name: 'Standard Diesel Issue Register (Equipment / Vehicle)',
    module: 'diesel',
    headerMode: 'row',
    headerRowIndex: 0,
    columns: [
      { colIndex: 0, headerText: 'Date', mappedTo: 'transactionDate' },
      { colIndex: 1, headerText: 'Equipment No', mappedTo: 'equipmentNumber' },
      { colIndex: 2, headerText: 'Vehicle No', mappedTo: 'vehicleNumber' },
      { colIndex: 3, headerText: 'Diesel Qty (L)', mappedTo: 'dieselLitres' },
      { colIndex: 4, headerText: 'HMR / KM', mappedTo: 'meterReading' },
      { colIndex: 5, headerText: 'Remarks', mappedTo: 'remarks' },
    ],
    options: {
      dieselImportMode: 'issue',
      appendCustomToText: false,
    },
    scope: 'builtin',
    builtIn: true,
    createdByEmail: 'system',
    updatedAt: '2026-01-01',
  },
  {
    id: 'builtin_diesel_tank_receipt',
    name: 'Diesel Tanker Receipt / Fuel Addition Log',
    module: 'diesel',
    headerMode: 'row',
    headerRowIndex: 0,
    columns: [
      { colIndex: 0, headerText: 'Date', mappedTo: 'transactionDate' },
      { colIndex: 1, headerText: 'Entry Type', mappedTo: 'dieselEntryKind' },
      { colIndex: 2, headerText: 'Quantity (L)', mappedTo: 'dieselLitres' },
      { colIndex: 3, headerText: 'Tanker / Invoice Ref', mappedTo: 'supplierOrRef' },
      { colIndex: 4, headerText: 'Remarks', mappedTo: 'remarks' },
    ],
    options: {
      dieselImportMode: 'addition',
      appendCustomToText: false,
    },
    scope: 'builtin',
    builtIn: true,
    createdByEmail: 'system',
    updatedAt: '2026-01-01',
  },
];

export function sharedTemplateToSavedTemplate(
  tpl: SharedImportTemplate
): SavedImportTemplate {
  return {
    id: tpl.id,
    name: tpl.name,
    module: tpl.module,
    headerMode: tpl.headerMode,
    headerRowIndex: tpl.headerRowIndex,
    columns: (tpl.columns || []).map((c) => ({
      colIndex: c.colIndex,
      headerText: c.headerText,
      mappedTo: c.mappedTo as TargetFieldKey,
    })),
    options: tpl.options || {},
    scope: 'shared',
    published: tpl.published,
    builtIn: false,
    createdByUid: tpl.createdByUid,
    createdByEmail: tpl.createdByEmail,
    updatedAt:
      tpl.updatedAt && typeof tpl.updatedAt.toDate === 'function'
        ? tpl.updatedAt.toDate().toISOString().slice(0, 10)
        : 'shared',
  };
}

export function loadCustomImportTemplates(uid?: string): SavedImportTemplate[] {
  if (typeof window === 'undefined') return [];
  try {
    const raw = window.localStorage.getItem(storageKeyForUid(uid));
    if (!raw) return [];
    const parsed = JSON.parse(raw) as SavedImportTemplate[];
    return Array.isArray(parsed)
      ? parsed.map((t) => ({ ...t, scope: 'personal' as const }))
      : [];
  } catch {
    return [];
  }
}

export function getTemplatesForModule(
  module: ImportModule,
  uid?: string,
  sharedTemplates: SharedImportTemplate[] = []
): SavedImportTemplate[] {
  const shared = sharedTemplates
    .filter((t) => t.module === module)
    .map(sharedTemplateToSavedTemplate);
  const personal = loadCustomImportTemplates(uid).filter(
    (t) => t.module === module
  );
  const builtins = BUILTIN_IMPORT_TEMPLATES.filter((t) => t.module === module);
  return [...shared, ...personal, ...builtins];
}

export function saveCustomImportTemplate(
  template: SavedImportTemplate,
  uid?: string
): SavedImportTemplate[] {
  const current = loadCustomImportTemplates(uid);
  const cleanTemplate: SavedImportTemplate = {
    ...template,
    scope: 'personal',
    builtIn: false,
  };
  const idx = current.findIndex((t) => t.id === cleanTemplate.id);
  const next =
    idx >= 0
      ? current.map((t, i) => (i === idx ? cleanTemplate : t))
      : [cleanTemplate, ...current];
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(storageKeyForUid(uid), JSON.stringify(next));
    } catch {
      // Ignore quota errors
    }
  }
  return next;
}

export function deleteCustomImportTemplate(
  templateId: string,
  uid?: string
): SavedImportTemplate[] {
  const next = loadCustomImportTemplates(uid).filter((t) => t.id !== templateId);
  if (typeof window !== 'undefined') {
    try {
      window.localStorage.setItem(storageKeyForUid(uid), JSON.stringify(next));
    } catch {
      // Ignore quota errors
    }
  }
  return next;
}
