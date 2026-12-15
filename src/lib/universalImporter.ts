import * as XLSX from 'xlsx';
import { normalizeCodeKey, roundQty } from './dateFilter';
import type {
  Employee,
  EquipmentVehicleMapping,
  Material,
} from '../types/inventory';
import type { SavedImportTemplate } from './importTemplatesStore';

export type ImportModule =
  | 'material_master'
  | 'material_stock'
  | 'diesel'
  | 'employees'
  | 'equipment_vehicles';

export type TargetFieldKey =
  | '__custom__'
  | 'materialCode'
  | 'description'
  | 'uom'
  | 'storageLocation'
  | 'unitRate'
  | 'openingStock'
  | 'transactionDate'
  | 'remarks'
  | 'employeeCode'
  | 'employeeName'
  | 'department'
  | 'equipmentNumber'
  | 'vehicleNumber'
  | 'dieselEntryKind'
  | 'dieselLitres'
  | 'meterReading'
  | 'supplierOrRef';

export type MappingConfidence = 'high' | 'medium' | 'uncertain' | 'custom';

export interface TargetFieldSpec {
  key: Exclude<TargetFieldKey, '__custom__'>;
  label: string;
  required: boolean;
  dataType: 'text' | 'number' | 'date';
  allowMultiColumn: boolean;
  hint: string;
}

export interface ModuleConfig {
  id: ImportModule;
  label: string;
  shortLabel: string;
  description: string;
  fields: TargetFieldSpec[];
}

export const IMPORT_MODULE_CONFIGS: Record<ImportModule, ModuleConfig> = {
  material_master: {
    id: 'material_master',
    label: 'Material Master',
    shortLabel: 'Materials',
    description:
      'Create or update Material Master items. Existing stock balances are never overwritten here; optional opening stock is applied only to brand-new items via audited stock movements.',
    fields: [
      {
        key: 'materialCode',
        label: 'Material Code',
        required: true,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Unique item code / SKU / सामग्री कोड',
      },
      {
        key: 'description',
        label: 'Description',
        required: true,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Item name, specs, size (multi-column merge supported) / विवरण',
      },
      {
        key: 'uom',
        label: 'UOM / Unit',
        required: true,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Bags, MT, Kg, Nos, Ltr (or fallback default) / इकाई',
      },
      {
        key: 'storageLocation',
        label: 'Storage Location',
        required: false,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Yard, Rack, Bay, Store / स्थान (part of composite key)',
      },
      {
        key: 'unitRate',
        label: 'Unit Rate',
        required: false,
        dataType: 'number',
        allowMultiColumn: false,
        hint: 'Non-negative price per unit / दर',
      },
      {
        key: 'openingStock',
        label: 'Opening Stock (New Items Only)',
        required: false,
        dataType: 'number',
        allowMultiColumn: true,
        hint: 'Optional initial stock for brand-new materials / प्रारंभिक स्टॉक',
      },
    ],
  },
  material_stock: {
    id: 'material_stock',
    label: 'Material Stock',
    shortLabel: 'Stock',
    description:
      'Import opening balances or stock additions using Material Code + Storage Location composite matching. Always writes immutable stock movement audit records.',
    fields: [
      {
        key: 'materialCode',
        label: 'Material Code',
        required: true,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Must match Material Master code / सामग्री कोड',
      },
      {
        key: 'openingStock',
        label: 'Stock / Opening Quantity',
        required: true,
        dataType: 'number',
        allowMultiColumn: true,
        hint: 'Non-negative stock quantity / मात्रा',
      },
      {
        key: 'uom',
        label: 'UOM / Unit',
        required: true,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Uses Material Master UOM automatically if blank / इकाई',
      },
      {
        key: 'storageLocation',
        label: 'Storage Location',
        required: false,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Bay / Yard / Rack (composite key with Material Code) / स्थान',
      },
      {
        key: 'transactionDate',
        label: 'Stock Date',
        required: false,
        dataType: 'date',
        allowMultiColumn: false,
        hint: 'Row date (YYYY-MM-DD, DD/MM/YYYY, or Excel date) / दिनांक',
      },
      {
        key: 'remarks',
        label: 'Remarks / Reference',
        required: false,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Audit note or voucher ref / टिप्पणी',
      },
    ],
  },
  diesel: {
    id: 'diesel',
    label: 'Diesel Log & Stock',
    shortLabel: 'Diesel',
    description:
      'Import Diesel Issues (Equipment / Vehicle) or Diesel Tank Receipts / Opening / Adjustments using saved custom templates or dynamic mapping. Prevents negative diesel balance.',
    fields: [
      {
        key: 'transactionDate',
        label: 'Date',
        required: false,
        dataType: 'date',
        allowMultiColumn: false,
        hint: 'Issue or receipt date (YYYY-MM-DD, DD/MM/YYYY, or Excel date) / दिनांक',
      },
      {
        key: 'dieselEntryKind',
        label: 'Entry Type (Issue / Add / Open / Adj)',
        required: false,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Issue, Addition, Opening, or Adjustment (used in Auto-detect mode)',
      },
      {
        key: 'dieselLitres',
        label: 'Diesel Quantity (Litres)',
        required: true,
        dataType: 'number',
        allowMultiColumn: true,
        hint: 'Quantity in Litres / डीजल मात्रा (लीटर)',
      },
      {
        key: 'equipmentNumber',
        label: 'Equipment Number',
        required: false,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Required for Diesel Issue rows (auto-matches 1-to-1 Vehicle)',
      },
      {
        key: 'vehicleNumber',
        label: 'Vehicle Number',
        required: false,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Required for Diesel Issue rows if Equipment No. is blank',
      },
      {
        key: 'meterReading',
        label: 'HMR / KM Reading',
        required: false,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Hour meter or odometer reading / मीटर रीडिंग',
      },
      {
        key: 'supplierOrRef',
        label: 'Tanker / Invoice Ref',
        required: false,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Tanker / Slip / Invoice ref (for Tank Stock) / चालान नंबर',
      },
      {
        key: 'remarks',
        label: 'Remarks',
        required: false,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Operator note, dip reading, or work site / टिप्पणी',
      },
    ],
  },
  employees: {
    id: 'employees',
    label: 'Employees',
    shortLabel: 'Employees',
    description:
      'Bulk import site staff into Employee Master with automatic duplicate Employee Code protection.',
    fields: [
      {
        key: 'employeeCode',
        label: 'Employee Code',
        required: true,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Unique employee / token / staff ID / कर्मचारी कोड',
      },
      {
        key: 'employeeName',
        label: 'Employee Name',
        required: true,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Full name (can merge First + Last columns) / नाम',
      },
      {
        key: 'department',
        label: 'Department',
        required: true,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Civil, Mechanical, Store (or fallback default) / विभाग',
      },
    ],
  },
  equipment_vehicles: {
    id: 'equipment_vehicles',
    label: 'Equipment & Vehicles',
    shortLabel: 'Equip & Vehicles',
    description:
      'Bulk import 1-to-1 Equipment Number ↔ Vehicle Number pairs for diesel tracking.',
    fields: [
      {
        key: 'equipmentNumber',
        label: 'Equipment Number',
        required: true,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Unique machine / plant / equipment ID / उपकरण नंबर',
      },
      {
        key: 'vehicleNumber',
        label: 'Vehicle Number',
        required: true,
        dataType: 'text',
        allowMultiColumn: false,
        hint: 'Unique registration / vehicle no. / वाहन नंबर',
      },
      {
        key: 'description',
        label: 'Asset Description',
        required: false,
        dataType: 'text',
        allowMultiColumn: true,
        hint: 'Optional make, model, capacity / विवरण',
      },
    ],
  },
};

export interface ParsedSheetGrid {
  name: string;
  rows: unknown[][];
  maxCols: number;
  detectedHeaderRowIndex: number; // 0-based
}

export interface DetectedColumn {
  colIndex: number;
  columnLetter: string;
  headerText: string;
  sampleValues: string[];
  mappedTo: TargetFieldKey;
  confidence: MappingConfidence;
  matchReason: string;
}

export type PreviewRowStatus =
  | 'new'
  | 'update'
  | 'existing-protected'
  | 'duplicate-in-file'
  | 'missing-master'
  | 'invalid';

export type DieselResolvedKind = 'issue' | 'opening' | 'addition' | 'adjustment';

export interface EvaluatedDieselMeta {
  entryKind: DieselResolvedKind;
  mappingId?: string;
  equipmentNumber?: string;
  vehicleNumber?: string;
  projectedBalanceAfter?: number;
}

export interface EvaluatedImportRow {
  excelRowNumber: number; // 1-based row number in Excel sheet
  compositeKey: string;
  compositeKeyLabel: string;
  targetDocId?: string;
  cellsByCol: Record<number, string>;
  values: Partial<Record<Exclude<TargetFieldKey, '__custom__'>, string>>;
  numericValues: Partial<Record<'openingStock' | 'unitRate' | 'dieselLitres', number>>;
  dateValue?: string;
  customFields: Record<string, string>;
  status: PreviewRowStatus;
  warnings: string[];
  errors: string[];
  actionNote: string;
  existingSummary?: string;
  dieselMeta?: EvaluatedDieselMeta;
}

export interface MaterialLookupMatch {
  matched: Material | null;
  targetDocId: string;
  isCompositeVariant: boolean;
  compositeKey: string;
}

const DEVANAGARI_DIGITS = '०१२३४५६७८९';

export function toWesternDigits(input: string): string {
  return input.replace(/[०-९]/g, (ch) => {
    const idx = DEVANAGARI_DIGITS.indexOf(ch);
    return idx >= 0 ? String(idx) : ch;
  });
}

export function columnIndexToLetter(index: number): string {
  let num = index + 1;
  let letters = '';
  while (num > 0) {
    const mod = (num - 1) % 26;
    letters = String.fromCharCode(65 + mod) + letters;
    num = Math.floor((num - 1) / 26);
  }
  return letters || 'A';
}

export function normalizeUnicodeHeader(raw: string): string {
  return toWesternDigits(raw)
    .toLowerCase()
    .replace(/[^\p{L}\p{M}\p{N}\s]+/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

export function cellToCleanString(cell: unknown): string {
  if (cell === null || cell === undefined) return '';
  if (cell instanceof Date && !Number.isNaN(cell.getTime())) {
    const y = cell.getFullYear();
    const m = String(cell.getMonth() + 1).padStart(2, '0');
    const d = String(cell.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  if (typeof cell === 'number') {
    if (!Number.isFinite(cell)) return '';
    return String(cell);
  }
  return String(cell).trim();
}

export function parseFlexibleNumber(raw: string): {
  value: number | null;
  warning?: string;
} {
  const trimmed = toWesternDigits(raw).trim();
  if (!trimmed) return { value: null };

  // Detect accounting parentheses e.g. "(25)" -> negative
  const parenMatch = /^\((.+)\)$/.exec(trimmed);
  const candidate = parenMatch ? `-${parenMatch[1]}` : trimmed;

  // Strip currency signs & spaces & thousands commas
  const strippedCurrency = candidate
    .replace(/[₹$€£]/g, '')
    .replace(/\b(rs\.?|inr|usd)\b/gi, '')
    .replace(/\s+/g, '')
    .replace(/,/g, '');

  if (/^[+-]?\d+(\.\d+)?$/.test(strippedCurrency)) {
    const num = Number(strippedCurrency);
    if (Number.isFinite(num)) {
      return { value: roundQty(num) };
    }
  }

  // Try extracting leading numeric portion when units are appended e.g. "50.5 Kg"
  const unitSuffixMatch = /^([+-]?\d+(?:\.\d+)?)\s*([a-zA-Z\p{L}%./]+)$/u.exec(
    candidate.replace(/,/g, '').trim()
  );
  if (unitSuffixMatch) {
    const num = Number(unitSuffixMatch[1]);
    if (Number.isFinite(num)) {
      return {
        value: roundQty(num),
        warning: `Parsed number ${num} from "${trimmed}"`,
      };
    }
  }

  return { value: null, warning: `Not a valid number: "${trimmed}"` };
}

const MONTH_MAP: Record<string, number> = {
  jan: 1,
  january: 1,
  feb: 2,
  february: 2,
  mar: 3,
  march: 3,
  apr: 4,
  april: 4,
  may: 5,
  jun: 6,
  june: 6,
  jul: 7,
  july: 7,
  aug: 8,
  august: 8,
  sep: 9,
  sept: 9,
  september: 9,
  oct: 10,
  october: 10,
  nov: 11,
  november: 11,
  dec: 12,
  december: 12,
};

function formatIsoDate(y: number, m: number, d: number): string | null {
  if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return null;
  const check = new Date(Date.UTC(y, m - 1, d));
  if (
    check.getUTCFullYear() !== y ||
    check.getUTCMonth() !== m - 1 ||
    check.getUTCDate() !== d
  ) {
    return null;
  }
  return `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
}

export function parseFlexibleDate(raw: unknown): {
  iso: string | null;
  warning?: string;
} {
  if (raw === null || raw === undefined) return { iso: null };

  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const iso = formatIsoDate(
      raw.getFullYear(),
      raw.getMonth() + 1,
      raw.getDate()
    );
    return { iso };
  }

  if (typeof raw === 'number' && Number.isFinite(raw)) {
    // Excel serial date (typically between 20000 and 80000 for 1954-2119)
    if (raw > 1000 && raw < 100000) {
      const parsed = XLSX.SSF.parse_date_code(raw);
      if (parsed && parsed.y && parsed.m && parsed.d) {
        const iso = formatIsoDate(parsed.y, parsed.m, parsed.d);
        if (iso) return { iso };
      }
    }
    return { iso: null, warning: `Unrecognized numeric date "${raw}"` };
  }

  const text = toWesternDigits(String(raw)).trim();
  if (!text) return { iso: null };

  // ISO: YYYY-MM-DD or YYYY/MM/DD
  let match = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(text);
  if (match) {
    const iso = formatIsoDate(
      Number(match[1]),
      Number(match[2]),
      Number(match[3])
    );
    if (iso) return { iso };
  }

  // DD/MM/YYYY or DD-MM-YYYY or DD.MM.YYYY (common Indian/international format)
  match = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})$/.exec(text);
  if (match) {
    let p1 = Number(match[1]);
    let p2 = Number(match[2]);
    let year = Number(match[3]);
    if (year < 100) year += year >= 70 ? 1900 : 2000;
    // If middle value > 12, assume MM/DD/YYYY
    if (p2 > 12 && p1 <= 12) {
      const tmp = p1;
      p1 = p2;
      p2 = tmp;
    }
    const iso = formatIsoDate(year, p2, p1);
    if (iso) return { iso };
  }

  // DD-MMM-YYYY or DD MMM YYYY
  match = /^(\d{1,2})[\s/-]+([A-Za-z]+)[\s/-]+(\d{2,4})$/.exec(text);
  if (match) {
    const day = Number(match[1]);
    const month = MONTH_MAP[match[2].toLowerCase()];
    let year = Number(match[3]);
    if (year < 100) year += year >= 70 ? 1900 : 2000;
    if (month) {
      const iso = formatIsoDate(year, month, day);
      if (iso) return { iso };
    }
  }

  return { iso: null, warning: `Invalid date format "${text}"` };
}

export async function readWorkbookSheets(file: File): Promise<ParsedSheetGrid[]> {
  const buffer = await file.arrayBuffer();
  const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
  return wb.SheetNames.map((name) => {
    const sheet = wb.Sheets[name];
    const rows = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: '',
      raw: true,
    });
    const maxCols = rows.reduce((max, r) => Math.max(max, r.length), 0);
    const detectedHeaderRowIndex = detectBestHeaderRow(rows);
    return {
      name,
      rows,
      maxCols,
      detectedHeaderRowIndex,
    };
  });
}

const ALL_HEADER_SYNONYMS: Record<
  Exclude<TargetFieldKey, '__custom__'>,
  { exact: string[]; partial: string[] }
> = {
  materialCode: {
    exact: [
      'material code',
      'mat code',
      'matcode',
      'item code',
      'itemcode',
      'part code',
      'part no',
      'part number',
      'sku',
      'sku code',
      'product code',
      'material id',
      'item id',
      'm code',
      'code',
      'सामग्री कोड',
      'सामान कोड',
      'मटेरियल कोड',
      'आइटम कोड',
      'कोड',
      'मद कोड',
    ],
    partial: ['material code', 'mat code', 'item code', 'part no', 'sku', 'सामग्री कोड', 'सामान कोड'],
  },
  description: {
    exact: [
      'description',
      'desc',
      'mat desc',
      'mat name',
      'material description',
      'item description',
      'item name',
      'material name',
      'material',
      'item',
      'product name',
      'particulars',
      'material details',
      'details',
      'spec',
      'specification',
      'asset description',
      'equipment name',
      'vehicle name',
      'model',
      'विवरण',
      'सामग्री विवरण',
      'सामान का नाम',
      'वस्तु का नाम',
      'नाम',
      'विस्तार',
      'मद',
    ],
    partial: ['description', 'particular', 'item name', 'material name', 'spec', 'विवरण', 'सामान', 'सामग्री'],
  },
  uom: {
    exact: [
      'uom',
      'unit',
      'units',
      'unit of measure',
      'unit of measurement',
      'measure',
      'measuring unit',
      'pack',
      'packing unit',
      'इकाई',
      'मात्रक',
      'यूनिट',
      'माप',
      'नाप',
    ],
    partial: ['uom', 'unit of meas', 'इकाई', 'मात्रक', 'यूनिट'],
  },
  storageLocation: {
    exact: [
      'storage location',
      'storage loc',
      'store loc',
      'location',
      'loc',
      'store location',
      'bin',
      'bin no',
      'rack',
      'rack no',
      'bay',
      'yard',
      'godown',
      'godown name',
      'warehouse',
      'store',
      'shelf',
      'section',
      'स्थान',
      'भंडारण स्थान',
      'गोदाम',
      'रैक',
      'जगह',
      'स्टोर',
    ],
    partial: ['location', 'storage', 'rack', 'godown', 'warehouse', 'bay', 'yard', 'स्थान', 'गोदाम'],
  },
  unitRate: {
    exact: [
      'unit rate',
      'rate',
      'unit price',
      'price',
      'cost',
      'unit cost',
      'mrp',
      'basic rate',
      'purchase rate',
      'दर',
      'मूल्य',
      'रेट',
      'कीमत',
      'भाव',
      'दाम',
    ],
    partial: ['rate', 'price', 'cost', 'mrp', 'दर', 'मूल्य', 'कीमत'],
  },
  openingStock: {
    exact: [
      'opening stock',
      'open stock',
      'op stock',
      'op bal',
      'op qty',
      'opening balance',
      'opening qty',
      'opening quantity',
      'opening',
      'stock',
      'qty',
      'quantity',
      'qty in hand',
      'available stock',
      'current stock',
      'closing stock',
      'closing bal',
      'balance',
      'in stock',
      'physical stock',
      'ओपनिंग स्टॉक',
      'प्रारंभिक स्टॉक',
      'स्टॉक',
      'मात्रा',
      'शेष',
      'उपलब्ध स्टॉक',
      'संख्या',
    ],
    partial: ['opening', 'stock', 'qty', 'quantity', 'balance', 'स्टॉक', 'मात्रा', 'शेष'],
  },
  transactionDate: {
    exact: [
      'date',
      'stock date',
      'opening date',
      'transaction date',
      'txn date',
      'entry date',
      'as on date',
      'as on',
      'dt',
      'तारीख',
      'दिनांक',
      'तिथि',
    ],
    partial: ['date', 'तारीख', 'दिनांक', 'तिथि'],
  },
  remarks: {
    exact: [
      'remarks',
      'remark',
      'note',
      'notes',
      'comment',
      'comments',
      'reference',
      'ref',
      'ref no',
      'voucher no',
      'टिप्पणी',
      'रिमार्क',
      'संदर्भ',
    ],
    partial: ['remark', 'note', 'comment', 'reference', 'टिप्पणी'],
  },
  employeeCode: {
    exact: [
      'employee code',
      'emp code',
      'empcode',
      'employee id',
      'emp id',
      'empid',
      'staff code',
      'staff id',
      'worker id',
      'worker code',
      'token no',
      'badge no',
      'id',
      'code',
      'कर्मचारी कोड',
      'कर्मचारी आईडी',
      'एम्प्लॉई कोड',
      'टोकन नंबर',
      'कोड',
    ],
    partial: ['emp code', 'employee code', 'emp id', 'employee id', 'staff', 'token', 'कर्मचारी कोड'],
  },
  employeeName: {
    exact: [
      'employee name',
      'emp name',
      'empname',
      'full name',
      'name',
      'staff name',
      'worker name',
      'person name',
      'first name',
      'कर्मचारी नाम',
      'कर्मचारी का नाम',
      'नाम',
      'पूरा नाम',
    ],
    partial: ['employee name', 'emp name', 'full name', 'staff name', 'नाम'],
  },
  department: {
    exact: [
      'department',
      'dept',
      'division',
      'section',
      'trade',
      'team',
      'work area',
      'designation',
      'विभाग',
      'डिपार्टमेंट',
      'अनुभाग',
      'शाखा',
    ],
    partial: ['department', 'dept', 'division', 'trade', 'विभाग'],
  },
  equipmentNumber: {
    exact: [
      'equipment number',
      'equipment no',
      'equip no',
      'equip code',
      'equipment code',
      'equipment id',
      'eq no',
      'eq id',
      'equipment',
      'machine no',
      'machine number',
      'machine',
      'asset no',
      'asset id',
      'plant no',
      'उपकरण नंबर',
      'उपकरण कोड',
      'मशीन नंबर',
      'इक्विपमेंट नंबर',
    ],
    partial: ['equipment', 'equip', 'machine', 'asset no', 'उपकरण', 'मशीन'],
  },
  vehicleNumber: {
    exact: [
      'vehicle number',
      'vehicle no',
      'veh no',
      'reg no',
      'registration no',
      'registration number',
      'truck no',
      'lorry no',
      'van no',
      'vehicle',
      'number plate',
      'regn no',
      'वाहन नंबर',
      'गाड़ी नंबर',
      'गाडी नंबर',
      'रजिस्ट्रेशन नंबर',
      'व्हीकल नंबर',
    ],
    partial: ['vehicle', 'reg no', 'registration', 'truck', 'वाहन', 'गाड़ी', 'व्हीकल'],
  },
  dieselEntryKind: {
    exact: [
      'entry type',
      'type',
      'txn type',
      'transaction type',
      'diesel type',
      'movement type',
      'mode',
      'प्रकार',
      'एंट्री प्रकार',
    ],
    partial: ['entry type', 'txn type', 'transaction type', 'movement type', 'प्रकार'],
  },
  dieselLitres: {
    exact: [
      'diesel qty',
      'diesel qty l',
      'diesel quantity',
      'diesel litres',
      'diesel liters',
      'fuel qty',
      'fuel quantity',
      'litres',
      'liters',
      'ltr',
      'ltrs',
      'qty l',
      'quantity l',
      'qty',
      'quantity',
      'डीजल मात्रा',
      'डीजल लीटर',
      'मात्रा',
      'लीटर',
    ],
    partial: ['diesel', 'fuel', 'litre', 'liter', 'ltr', 'डीजल', 'लीटर'],
  },
  meterReading: {
    exact: [
      'hmr',
      'km',
      'hmr km',
      'meter reading',
      'hour meter',
      'odometer',
      'hours',
      'reading',
      'मीटर रीडिंग',
      'घंटे',
      'किमी',
    ],
    partial: ['hmr', 'meter', 'odometer', 'reading', 'मीटर'],
  },
  supplierOrRef: {
    exact: [
      'tanker ref',
      'tanker invoice ref',
      'invoice ref',
      'invoice no',
      'challan no',
      'bill no',
      'supplier',
      'vendor',
      'slip no',
      'receipt no',
      'चालान नंबर',
      'बिल नंबर',
      'टैंकर',
      'सप्लायर',
    ],
    partial: ['tanker', 'invoice', 'challan', 'supplier', 'vendor', 'slip', 'चालान'],
  },
};

function getAllKeywordList(): string[] {
  const set = new Set<string>();
  for (const spec of Object.values(ALL_HEADER_SYNONYMS)) {
    for (const kw of spec.exact) set.add(kw);
  }
  return Array.from(set);
}

const KNOWN_HEADER_SET = new Set(getAllKeywordList());

export function detectBestHeaderRow(rows: unknown[][]): number {
  const limit = Math.min(rows.length, 25);
  let bestIdx = 0;
  let bestScore = -1;

  for (let r = 0; r < limit; r++) {
    const row = rows[r] || [];
    const nonEmpty = row
      .map(cellToCleanString)
      .filter((v) => v.length > 0);
    if (nonEmpty.length === 0) continue;

    let score = 0;
    let keywordHits = 0;
    let textCells = 0;

    for (const val of nonEmpty) {
      const norm = normalizeUnicodeHeader(val);
      if (!norm) continue;
      if (KNOWN_HEADER_SET.has(norm)) {
        score += 10;
        keywordHits += 1;
      } else {
        for (const kw of KNOWN_HEADER_SET) {
          if (kw.length >= 3 && norm.includes(kw)) {
            score += 4;
            keywordHits += 1;
            break;
          }
        }
      }
      if (!/^[+-]?\d+([.,]\d+)?$/.test(val.replace(/,/g, ''))) {
        textCells += 1;
        score += 1;
      }
    }

    // Prefer rows with multiple columns and header keyword hits
    if (nonEmpty.length >= 2) score += 2;
    if (keywordHits === 0 && textCells < nonEmpty.length) score -= 2;

    if (score > bestScore) {
      bestScore = score;
      bestIdx = r;
    }
  }

  return bestIdx;
}

const COMMON_UOMS = new Set([
  'nos',
  'no',
  'pcs',
  'pc',
  'piece',
  'pieces',
  'bag',
  'bags',
  'kg',
  'kgs',
  'mt',
  'ton',
  'tons',
  'ltr',
  'ltrs',
  'liter',
  'liters',
  'litre',
  'litres',
  'mtr',
  'mtrs',
  'meter',
  'meters',
  'ft',
  'sqft',
  'cum',
  'cft',
  'box',
  'boxes',
  'set',
  'sets',
  'roll',
  'rolls',
  'pkt',
  'pair',
  'pairs',
  'drum',
  'drums',
  'can',
  'cans',
  'sheet',
  'sheets',
  'bundle',
  'bundles',
]);

function guessFieldFromSamples(
  samples: string[],
  allowedFields: TargetFieldSpec[]
): { field: TargetFieldKey; confidence: MappingConfidence; reason: string } | null {
  if (samples.length === 0) return null;
  const allowedKeys = new Set(allowedFields.map((f) => f.key));

  // Check UOM ratio
  const uomMatches = samples.filter((s) =>
    COMMON_UOMS.has(s.trim().toLowerCase())
  ).length;
  if (allowedKeys.has('uom') && uomMatches / samples.length >= 0.6) {
    return {
      field: 'uom',
      confidence: 'uncertain',
      reason: 'Values look like UOM units',
    };
  }

  // Check Indian vehicle registration patterns e.g. PB21GK8080 or MH-12-AB-1234
  const vehMatches = samples.filter((s) =>
    /^[A-Z]{2}[-\s]?\d{1,2}[-\s]?[A-Z]{1,3}[-\s]?\d{3,4}$/i.test(s.trim())
  ).length;
  if (allowedKeys.has('vehicleNumber') && vehMatches / samples.length >= 0.5) {
    return {
      field: 'vehicleNumber',
      confidence: 'uncertain',
      reason: 'Values look like vehicle registrations',
    };
  }

  // Check Dates
  const dateMatches = samples.filter((s) => parseFlexibleDate(s).iso !== null).length;
  if (allowedKeys.has('transactionDate') && dateMatches / samples.length >= 0.7) {
    return {
      field: 'transactionDate',
      confidence: 'uncertain',
      reason: 'Values look like dates',
    };
  }

  // Check Numbers
  const numMatches = samples.filter((s) => parseFlexibleNumber(s).value !== null).length;
  if (numMatches / samples.length >= 0.75) {
    if (allowedKeys.has('dieselLitres')) {
      return {
        field: 'dieselLitres',
        confidence: 'uncertain',
        reason: 'Numeric values detected (Litres)',
      };
    }
    if (allowedKeys.has('openingStock')) {
      return {
        field: 'openingStock',
        confidence: 'uncertain',
        reason: 'Numeric values detected',
      };
    }
    if (allowedKeys.has('unitRate')) {
      return {
        field: 'unitRate',
        confidence: 'uncertain',
        reason: 'Numeric values detected',
      };
    }
  }

  return null;
}

export function detectColumnsAndAutoMap(
  grid: ParsedSheetGrid,
  module: ImportModule,
  headerMode: 'row' | 'none',
  headerRowIndex: number
): DetectedColumn[] {
  const config = IMPORT_MODULE_CONFIGS[module];
  const allowedKeys = new Set(config.fields.map((f) => f.key));
  const headerRow = headerMode === 'row' ? grid.rows[headerRowIndex] || [] : [];
  const dataStart = headerMode === 'row' ? headerRowIndex + 1 : 0;

  // Determine active column count across header and non-empty data rows
  let colCount = headerRow.length;
  for (let r = dataStart; r < Math.min(grid.rows.length, dataStart + 200); r++) {
    const row = grid.rows[r] || [];
    for (let c = row.length - 1; c >= 0; c--) {
      if (cellToCleanString(row[c]) !== '') {
        colCount = Math.max(colCount, c + 1);
        break;
      }
    }
  }

  const usedSingleTargets = new Set<string>();
  const detected: DetectedColumn[] = [];

  for (let c = 0; c < colCount; c++) {
    const letter = columnIndexToLetter(c);
    const rawHeader = headerMode === 'row' ? cellToCleanString(headerRow[c]) : '';
    const headerText = rawHeader || `Column ${letter}`;

    const samples: string[] = [];
    for (let r = dataStart; r < grid.rows.length && samples.length < 15; r++) {
      const val = cellToCleanString((grid.rows[r] || [])[c]);
      if (val) samples.push(val);
    }

    // Skip trailing ghost column that has neither header nor any non-empty values
    if (!rawHeader && samples.length === 0) {
      continue;
    }

    let mappedTo: TargetFieldKey = '__custom__';
    let confidence: MappingConfidence = 'custom';
    let matchReason = 'Preserved as Custom Field';

    if (headerMode === 'row' && rawHeader) {
      const norm = normalizeUnicodeHeader(rawHeader);
      let bestScore = 0;
      let bestField: Exclude<TargetFieldKey, '__custom__'> | null = null;
      let bestMatchType: 'exact' | 'partial' = 'partial';

      for (const spec of config.fields) {
        if (!spec.allowMultiColumn && usedSingleTargets.has(spec.key)) continue;
        const syn = ALL_HEADER_SYNONYMS[spec.key];
        if (!syn) continue;

        if (syn.exact.includes(norm)) {
          const score = 100 + norm.length;
          if (score > bestScore) {
            bestScore = score;
            bestField = spec.key;
            bestMatchType = 'exact';
          }
          continue;
        }

        for (const p of syn.partial) {
          if (norm.includes(p)) {
            const score = 50 + p.length;
            if (score > bestScore) {
              bestScore = score;
              bestField = spec.key;
              bestMatchType = 'partial';
            }
          }
        }
      }

      if (bestField && allowedKeys.has(bestField)) {
        mappedTo = bestField;
        confidence = bestMatchType === 'exact' ? 'high' : 'medium';
        matchReason =
          bestMatchType === 'exact'
            ? 'Matched header name'
            : 'Matched partial / multilingual header';
        const fieldSpec = config.fields.find((f) => f.key === bestField);
        if (fieldSpec && !fieldSpec.allowMultiColumn) {
          usedSingleTargets.add(bestField);
        }
      }
    }

    // Fallback to value-pattern heuristics if unmapped
    if (mappedTo === '__custom__' && samples.length > 0) {
      const guess = guessFieldFromSamples(
        samples,
        config.fields.filter(
          (f) => f.allowMultiColumn || !usedSingleTargets.has(f.key)
        )
      );
      if (guess) {
        mappedTo = guess.field;
        confidence = guess.confidence;
        matchReason = guess.reason;
        const fieldSpec = config.fields.find((f) => f.key === guess.field);
        if (fieldSpec && !fieldSpec.allowMultiColumn) {
          usedSingleTargets.add(guess.field);
        }
      }
    }

    detected.push({
      colIndex: c,
      columnLetter: letter,
      headerText,
      sampleValues: samples.slice(0, 3),
      mappedTo,
      confidence,
      matchReason,
    });
  }

  return detected;
}

export function resolveMaterialLookup(
  materialCode: string,
  storageLocation: string,
  existingMaterials: Material[],
  ownerUid?: string
): MaterialLookupMatch {
  const codeKey = normalizeCodeKey(materialCode);
  const cleanLoc = storageLocation.trim();
  const locKey = cleanLoc ? normalizeCodeKey(cleanLoc) : '';
  const compositeKey = `${codeKey}::${locKey}`;
  const idPrefix = ownerUid ? `${ownerUid}__` : '';
  const defaultId = `${idPrefix}MAT_${codeKey}`.slice(0, 128);

  const scopedMaterials = ownerUid
    ? existingMaterials.filter((m) => m.ownerUid === ownerUid)
    : existingMaterials;

  // 1. Exact composite match (Material Code + Storage Location)
  const exact = scopedMaterials.find(
    (m) =>
      normalizeCodeKey(m.materialCode) === codeKey &&
      (m.storageLocation.trim()
        ? normalizeCodeKey(m.storageLocation)
        : '') === locKey
  );
  if (exact) {
    return {
      matched: exact,
      targetDocId: exact.id,
      isCompositeVariant: exact.id !== defaultId && exact.id !== `MAT_${codeKey}`.slice(0, 128),
      compositeKey,
    };
  }

  // 2. If incoming row specifies a storageLocation, match an existing material with blank location
  if (locKey) {
    const blankLocMatch = scopedMaterials.find(
      (m) =>
        normalizeCodeKey(m.materialCode) === codeKey &&
        m.storageLocation.trim() === ''
    );
    if (blankLocMatch) {
      return {
        matched: blankLocMatch,
        targetDocId: blankLocMatch.id,
        isCompositeVariant: false,
        compositeKey,
      };
    }
  } else {
    // Incoming row has blank location: match single existing item with same code if only one exists
    const sameCodeMatches = scopedMaterials.filter(
      (m) => normalizeCodeKey(m.materialCode) === codeKey
    );
    if (sameCodeMatches.length === 1) {
      return {
        matched: sameCodeMatches[0],
        targetDocId: sameCodeMatches[0].id,
        isCompositeVariant: false,
        compositeKey,
      };
    }
  }

  // 3. New material (or new location variant for an existing material code)
  const defaultOccupiedByOtherLoc = scopedMaterials.some(
    (m) => m.id === defaultId
  );

  if (defaultOccupiedByOtherLoc && locKey) {
    const compositeId = `${idPrefix}MAT_${codeKey}__${locKey}`.slice(0, 128);
    return {
      matched: null,
      targetDocId: compositeId,
      isCompositeVariant: true,
      compositeKey,
    };
  }

  return {
    matched: null,
    targetDocId: defaultId,
    isCompositeVariant: false,
    compositeKey,
  };
}

export function applySavedTemplateToColumns(
  detected: DetectedColumn[],
  template: SavedImportTemplate,
  headerMode: 'row' | 'none'
): DetectedColumn[] {
  const byHeader = new Map<string, TargetFieldKey>();
  const byColIndex = new Map<number, TargetFieldKey>();

  for (const rule of template.columns) {
    byColIndex.set(rule.colIndex, rule.mappedTo);
    const normHeader = normalizeUnicodeHeader(rule.headerText);
    if (normHeader && !/^column [a-z]+$/.test(normHeader)) {
      byHeader.set(normHeader, rule.mappedTo);
    }
  }

  return detected.map((col) => {
    const normColHeader = normalizeUnicodeHeader(col.headerText);
    const headerMatch =
      headerMode === 'row' &&
      normColHeader &&
      !/^column [a-z]+$/.test(normColHeader)
        ? byHeader.get(normColHeader)
        : undefined;
    const matchedTarget =
      headerMatch !== undefined ? headerMatch : byColIndex.get(col.colIndex);

    if (matchedTarget === undefined) {
      return col;
    }

    return {
      ...col,
      mappedTo: matchedTarget,
      confidence: matchedTarget === '__custom__' ? 'custom' : 'high',
      matchReason: `Saved Template: ${template.name}`,
    };
  });
}

export interface EvaluationOptions {
  module: ImportModule;
  headerMode: 'row' | 'none';
  headerRowIndex: number;
  defaultUom: string;
  defaultDepartment: string;
  defaultStockDate: string;
  stockMode: 'opening' | 'addition';
  dieselImportMode?: 'auto' | 'issue' | 'addition' | 'opening' | 'adjustment';
  overwriteExistingStock: boolean;
  updateExistingMasters: boolean;
  appendCustomToText: boolean;
  ownerUid?: string;
}

export interface EvaluationResult {
  rows: EvaluatedImportRow[];
  blankRowsSkipped: number;
  missingRequiredMappings: string[];
}

function resolveDieselEntryKind(
  mode: EvaluationOptions['dieselImportMode'],
  rawKind: string,
  hasAssetIdentifier: boolean
): { kind: DieselResolvedKind; warning?: string } {
  if (mode && mode !== 'auto') {
    return { kind: mode };
  }
  const norm = normalizeUnicodeHeader(rawKind);
  if (norm) {
    if (/\b(open|opening|init|initial)\b|प्रारंभ|ओपनिंग/.test(norm)) {
      return { kind: 'opening' };
    }
    if (/\b(add|addition|receipt|in|purchase|tanker|refill|topup)\b|जमा|खरीद/.test(norm)) {
      return { kind: 'addition' };
    }
    if (/\b(adj|adjust|adjustment|corr|correction|reconcil|diff)\b|सुधार/.test(norm)) {
      return { kind: 'adjustment' };
    }
    if (/\b(issue|issued|dispense|out|consum|fueling)\b|निर्गम/.test(norm)) {
      return { kind: 'issue' };
    }
  }
  if (hasAssetIdentifier) {
    return {
      kind: 'issue',
      warning: rawKind ? `Unrecognized Entry Type "${rawKind}" — treated as Diesel Issue` : undefined,
    };
  }
  return {
    kind: 'addition',
    warning: rawKind
      ? `Unrecognized Entry Type "${rawKind}" — treated as Fuel Addition`
      : 'No Entry Type or Equipment/Vehicle — treated as Fuel Addition',
  };
}

export function evaluateDynamicImport(
  grid: ParsedSheetGrid,
  columns: DetectedColumn[],
  options: EvaluationOptions,
  existing: {
    materials: Material[];
    employees: Employee[];
    mappings: EquipmentVehicleMapping[];
    currentDieselBalance?: number;
    currentDieselOpening?: number;
  }
): EvaluationResult {
  const dataStart = options.headerMode === 'row' ? options.headerRowIndex + 1 : 0;
  const config = IMPORT_MODULE_CONFIGS[options.module];

  // Determine missing required mappings (allowing fallbacks where available)
  const mappedSet = new Set(columns.map((c) => c.mappedTo));
  const missingRequiredMappings: string[] = [];
  for (const spec of config.fields) {
    if (!spec.required) continue;
    if (mappedSet.has(spec.key)) continue;
    if (spec.key === 'uom' && options.defaultUom.trim()) continue;
    if (spec.key === 'uom' && options.module === 'material_stock') continue; // can inherit from matched Material Master
    if (spec.key === 'department' && options.defaultDepartment.trim()) continue;
    missingRequiredMappings.push(spec.label);
  }
  if (
    options.module === 'diesel' &&
    options.dieselImportMode === 'issue' &&
    !mappedSet.has('equipmentNumber') &&
    !mappedSet.has('vehicleNumber')
  ) {
    missingRequiredMappings.push('Equipment Number or Vehicle Number');
  }

  // Build existing lookup indexes (scoped to target ownerUid when provided)
  const targetOwner = options.ownerUid;
  const scopedEmployees = targetOwner
    ? existing.employees.filter((e) => e.ownerUid === targetOwner)
    : existing.employees;
  const scopedMappings = targetOwner
    ? existing.mappings.filter((m) => m.ownerUid === targetOwner)
    : existing.mappings;

  const existingEmpByKey = new Map<string, Employee>();
  for (const emp of scopedEmployees) {
    existingEmpByKey.set(emp.employeeKey || normalizeCodeKey(emp.employeeCode), emp);
  }

  const existingEqByKey = new Map<string, EquipmentVehicleMapping>();
  const existingVehByKey = new Map<string, EquipmentVehicleMapping>();
  for (const m of scopedMappings) {
    existingEqByKey.set(m.equipmentKey || normalizeCodeKey(m.equipmentNumber), m);
    existingVehByKey.set(m.vehicleKey || normalizeCodeKey(m.vehicleNumber), m);
  }

  const seenCompositeKeys = new Set<string>();
  const seenSecondaryKeys = new Set<string>(); // e.g., vehicleKey in equipment_vehicles
  const workingMaterials = targetOwner
    ? existing.materials.filter((m) => m.ownerUid === targetOwner)
    : [...existing.materials];
  let simDieselBalance = roundQty(existing.currentDieselBalance ?? 0);
  let simDieselOpening = roundQty(existing.currentDieselOpening ?? 0);
  const rows: EvaluatedImportRow[] = [];
  let blankRowsSkipped = 0;

  for (let r = dataStart; r < grid.rows.length; r++) {
    const rawRow = grid.rows[r] || [];
    const excelRowNumber = r + 1;

    // Skip completely empty rows
    const hasAnyValue = columns.some(
      (col) => cellToCleanString(rawRow[col.colIndex]) !== ''
    );
    if (!hasAnyValue) {
      blankRowsSkipped += 1;
      continue;
    }

    const groupedText = new Map<Exclude<TargetFieldKey, '__custom__'>, string[]>();
    const groupedRawCells = new Map<Exclude<TargetFieldKey, '__custom__'>, unknown[]>();
    const cellsByCol: Record<number, string> = {};
    const customFields: Record<string, string> = {};
    const warnings: string[] = [];
    const errors: string[] = [];

    for (const col of columns) {
      const rawCell = rawRow[col.colIndex];
      const strVal = cellToCleanString(rawCell);
      cellsByCol[col.colIndex] = strVal;
      if (col.mappedTo === '__custom__') {
        if (strVal !== '') {
          // Ensure unique custom field key if two unmapped columns share header name
          let key = col.headerText;
          if (key in customFields) {
            key = `${col.headerText} (${col.columnLetter})`;
          }
          customFields[key] = strVal;
        }
        continue;
      }

      if (strVal !== '') {
        const prev = groupedText.get(col.mappedTo) || [];
        prev.push(strVal);
        groupedText.set(col.mappedTo, prev);

        const prevRaw = groupedRawCells.get(col.mappedTo) || [];
        prevRaw.push(rawCell);
        groupedRawCells.set(col.mappedTo, prevRaw);
      }
    }

    const values: Partial<Record<Exclude<TargetFieldKey, '__custom__'>, string>> = {};
    const numericValues: Partial<Record<'openingStock' | 'unitRate' | 'dieselLitres', number>> = {};

    // Combine text & numeric fields
    for (const spec of config.fields) {
      const parts = groupedText.get(spec.key) || [];
      if (spec.dataType === 'text') {
        values[spec.key] = parts.join(' · ').trim();
      } else if (spec.dataType === 'number') {
        if (parts.length > 0) {
          let sum = 0;
          let validCount = 0;
          for (const part of parts) {
            const parsed = parseFlexibleNumber(part);
            if (parsed.warning) {
              if (parsed.value === null) errors.push(`${spec.label}: ${parsed.warning}`);
              else warnings.push(`${spec.label}: ${parsed.warning}`);
            }
            if (parsed.value !== null) {
              sum = roundQty(sum + parsed.value);
              validCount += 1;
            }
          }
          if (validCount > 0) {
            if (parts.length > 1) {
              warnings.push(`${spec.label}: summed ${parts.length} mapped columns (${sum})`);
            }
            if (sum < 0 && spec.key !== 'dieselLitres') {
              errors.push(`${spec.label} cannot be negative (${sum}).`);
            }
            if (
              spec.key === 'openingStock' ||
              spec.key === 'unitRate' ||
              spec.key === 'dieselLitres'
            ) {
              numericValues[spec.key] = sum;
              values[spec.key] = String(sum);
            }
          }
        }
      } else if (spec.dataType === 'date') {
        const rawList = groupedRawCells.get(spec.key) || [];
        if (rawList.length > 0) {
          const parsedDate = parseFlexibleDate(rawList[0]);
          if (parsedDate.iso) {
            values.transactionDate = parsedDate.iso;
          } else if (parsedDate.warning) {
            warnings.push(`${spec.label}: ${parsedDate.warning} (using default ${options.defaultStockDate})`);
          }
        }
      }
    }

    // Optionally append customFields into description or remarks (within schema limits)
    const customSummary = Object.entries(customFields)
      .map(([k, v]) => `${k}: ${v}`)
      .join(' | ');
    if (options.appendCustomToText && customSummary) {
      if (options.module === 'material_master' || options.module === 'equipment_vehicles') {
        values.description = values.description
          ? `${values.description} | ${customSummary}`
          : customSummary;
      } else if (options.module === 'material_stock' || options.module === 'diesel') {
        values.remarks = values.remarks
          ? `${values.remarks} | ${customSummary}`
          : customSummary;
      }
    }

    let compositeKey = `ROW_${excelRowNumber}`;
    let compositeKeyLabel = `Row ${excelRowNumber}`;
    let targetDocId: string | undefined;
    let status: PreviewRowStatus = 'new';
    let actionNote = '';
    let existingSummary: string | undefined;
    let dateValue: string | undefined;
    let dieselMeta: EvaluatedDieselMeta | undefined;

    if (options.module === 'material_master') {
      const code = values.materialCode || '';
      const desc = values.description || '';
      const uom = values.uom || options.defaultUom.trim();
      values.uom = uom;
      const loc = values.storageLocation || '';

      if (!code) errors.push('Missing Material Code');
      if (!desc) errors.push('Missing Description');
      if (!uom) errors.push('Missing UOM (map a UOM column or set Default UOM)');

      compositeKeyLabel = `${code || '(Missing Code)'} + ${loc || '(Default / No Location)'}`;
      const match = code
        ? resolveMaterialLookup(code, loc, workingMaterials, options.ownerUid)
        : null;
      if (match) {
        compositeKey = match.compositeKey;
        targetDocId = match.targetDocId;
      }

      if (errors.length > 0) {
        status = 'invalid';
        actionNote = errors[0];
      } else if (seenCompositeKeys.has(compositeKey)) {
        status = 'duplicate-in-file';
        actionNote = 'Duplicate Material Code + Storage Location in file (skipped)';
      } else if (match?.matched) {
        seenCompositeKeys.add(compositeKey);
        existingSummary = `${match.matched.materialCode} (${match.matched.storageLocation || 'No location'}) · Bal ${match.matched.currentStock} ${match.matched.uom}`;
        if (options.updateExistingMasters) {
          status = 'update';
          actionNote =
            numericValues.openingStock !== undefined
              ? 'Update metadata only (existing stock protected)'
              : 'Update Material Master metadata';
          if (numericValues.openingStock !== undefined) {
            warnings.push(
              'Opening Stock column ignored for existing item (use Material Stock import to adjust stock).'
            );
          }
        } else {
          status = 'existing-protected';
          actionNote = 'Existing Material Master preserved (skipped)';
        }
      } else {
        seenCompositeKeys.add(compositeKey);
        status = 'new';
        const initQty = numericValues.openingStock || 0;
        if (targetDocId) {
          workingMaterials.push({
            id: targetDocId,
            materialCode: code,
            description: desc,
            uom,
            storageLocation: loc,
            openingStock: initQty,
            currentStock: initQty,
            ownerUid: options.ownerUid || '',
            createdBy: '',
          });
        }
        actionNote =
          initQty > 0
            ? `Create new item + audited Opening Stock (${initQty} ${uom})`
            : match?.isCompositeVariant
              ? `Create location variant (${loc})`
              : 'Create new Material Master';
      }
    } else if (options.module === 'material_stock') {
      const code = values.materialCode || '';
      const loc = values.storageLocation || '';
      const qty = numericValues.openingStock;
      dateValue = values.transactionDate || options.defaultStockDate;

      if (!code) errors.push('Missing Material Code');
      if (qty === undefined) {
        errors.push('Missing Stock / Opening Quantity');
      } else if (qty < 0) {
        errors.push('Negative stock is not allowed');
      } else if (options.stockMode === 'addition' && qty <= 0) {
        errors.push('Addition quantity must be greater than 0');
      }

      compositeKeyLabel = `${code || '(Missing Code)'} + ${loc || '(Default / No Location)'}`;
      const match = code
        ? resolveMaterialLookup(code, loc, workingMaterials, options.ownerUid)
        : null;
      if (match) {
        compositeKey = match.compositeKey;
        targetDocId = match.targetDocId;
      }

      if (match?.matched && !values.uom) {
        values.uom = match.matched.uom || options.defaultUom.trim();
      } else if (!values.uom) {
        values.uom = options.defaultUom.trim();
      }

      if (!values.uom) {
        errors.push('Missing UOM');
      }

      if (errors.length > 0) {
        status = 'invalid';
        actionNote = errors[0];
      } else if (seenCompositeKeys.has(compositeKey)) {
        status = 'duplicate-in-file';
        actionNote = 'Duplicate Material Code + Storage Location in file (skipped)';
      } else if (!match?.matched) {
        seenCompositeKeys.add(compositeKey);
        status = 'missing-master';
        actionNote = `Material "${code}" not in Material Master (import Material Master first)`;
      } else {
        seenCompositeKeys.add(compositeKey);
        const ex = match.matched;
        existingSummary = `Prev: ${ex.currentStock} ${ex.uom}${ex.storageLocation ? ` · ${ex.storageLocation}` : ''}`;
        if (options.stockMode === 'addition') {
          status = 'update';
          actionNote = `Add +${qty} ${values.uom} via audited stock movement (New bal: ${roundQty(ex.currentStock + (qty || 0))})`;
        } else if (ex.openingStock > 0 || ex.currentStock > 0) {
          if (options.overwriteExistingStock) {
            status = 'update';
            actionNote = `Overwrite opening/current stock to ${qty} ${values.uom} (audited movement)`;
          } else {
            status = 'existing-protected';
            actionNote = `Existing stock (${ex.currentStock} ${ex.uom}) protected — skipped`;
          }
        } else {
          status = 'new';
          actionNote = `Set initial opening stock = ${qty} ${values.uom} (audited movement)`;
        }
      }
    } else if (options.module === 'employees') {
      const code = values.employeeCode || '';
      const name = values.employeeName || '';
      const dept = values.department || options.defaultDepartment.trim();
      values.department = dept;

      if (!code) errors.push('Missing Employee Code');
      if (!name) errors.push('Missing Employee Name');
      if (!dept) errors.push('Missing Department (map a column or set Default Department)');

      const empKey = code ? normalizeCodeKey(code) : '';
      compositeKey = empKey || `ROW_${excelRowNumber}`;
      compositeKeyLabel = code || `Row ${excelRowNumber}`;

      if (errors.length > 0) {
        status = 'invalid';
        actionNote = errors[0];
      } else if (seenCompositeKeys.has(empKey)) {
        status = 'duplicate-in-file';
        actionNote = 'Duplicate Employee Code in uploaded file (skipped)';
      } else {
        seenCompositeKeys.add(empKey);
        const ex = existingEmpByKey.get(empKey);
        if (ex) {
          targetDocId = ex.id;
          existingSummary = `${ex.employeeCode} · ${ex.employeeName} (${ex.department})`;
          if (options.updateExistingMasters) {
            status = 'update';
            actionNote = 'Update existing Employee record';
          } else {
            status = 'existing-protected';
            actionNote = 'Existing Employee preserved (skipped)';
          }
        } else {
          status = 'new';
          actionNote = 'Create new Employee record';
        }
      }
    } else if (options.module === 'equipment_vehicles') {
      const eqNo = values.equipmentNumber || '';
      const vehNo = values.vehicleNumber || '';

      if (!eqNo) errors.push('Missing Equipment Number');
      if (!vehNo) errors.push('Missing Vehicle Number');

      const eqKey = eqNo ? normalizeCodeKey(eqNo) : '';
      const vehKey = vehNo ? normalizeCodeKey(vehNo) : '';
      compositeKey = `${eqKey}::${vehKey}`;
      compositeKeyLabel = `${eqNo || '(Missing Eq)'} ↔ ${vehNo || '(Missing Veh)'}`;

      if (errors.length > 0) {
        status = 'invalid';
        actionNote = errors[0];
      } else if (seenCompositeKeys.has(eqKey) || seenSecondaryKeys.has(vehKey)) {
        status = 'duplicate-in-file';
        actionNote = 'Duplicate Equipment Number or Vehicle Number in file (skipped)';
      } else {
        seenCompositeKeys.add(eqKey);
        seenSecondaryKeys.add(vehKey);
        const exEq = existingEqByKey.get(eqKey);
        const exVeh = existingVehByKey.get(vehKey);
        if (exEq && exVeh && exEq.id === exVeh.id) {
          targetDocId = exEq.id;
          existingSummary = `${exEq.equipmentNumber} ↔ ${exEq.vehicleNumber}`;
          if (options.updateExistingMasters) {
            status = 'update';
            actionNote = 'Update existing Equipment–Vehicle pair';
          } else {
            status = 'existing-protected';
            actionNote = 'Existing Equipment–Vehicle pair preserved (skipped)';
          }
        } else if (exEq || exVeh) {
          status = 'invalid';
          actionNote = exEq
            ? `Equipment "${eqNo}" is already paired with ${exEq.vehicleNumber}`
            : `Vehicle "${vehNo}" is already paired with ${exVeh?.equipmentNumber}`;
          errors.push(actionNote);
        } else {
          status = 'new';
          actionNote = 'Create new 1-to-1 Equipment–Vehicle pair';
        }
      }
    } else if (options.module === 'diesel') {
      dateValue = values.transactionDate || options.defaultStockDate;
      const eqInput = (values.equipmentNumber || '').trim();
      const vehInput = (values.vehicleNumber || '').trim();
      const hasAssetIdentifier = Boolean(eqInput || vehInput);
      const { kind: entryKind, warning: kindWarn } = resolveDieselEntryKind(
        options.dieselImportMode,
        values.dieselEntryKind || '',
        hasAssetIdentifier
      );
      if (kindWarn) warnings.push(kindWarn);

      const qty = numericValues.dieselLitres;
      if (qty === undefined) {
        errors.push('Missing Diesel Quantity (Litres)');
      } else if (entryKind === 'adjustment') {
        if (qty === 0) errors.push('Adjustment quantity cannot be 0');
      } else if (qty <= 0) {
        errors.push('Diesel quantity must be greater than 0 L');
      }

      if (entryKind === 'issue') {
        const eqKey = eqInput ? normalizeCodeKey(eqInput) : '';
        const vehKey = vehInput ? normalizeCodeKey(vehInput) : '';
        const exEq = eqKey ? existingEqByKey.get(eqKey) : undefined;
        const exVeh = vehKey ? existingVehByKey.get(vehKey) : undefined;

        if (!eqInput && !vehInput) {
          errors.push('Equipment Number or Vehicle Number is required for Diesel Issue');
        } else if (eqInput && vehInput && exEq && exVeh && exEq.id !== exVeh.id) {
          errors.push(
            `Pair mismatch: ${eqInput} is paired with ${exEq.vehicleNumber}, not ${vehInput}`
          );
        } else if (eqInput && vehInput && exEq && !exVeh) {
          errors.push(
            `Vehicle "${vehInput}" does not match ${eqInput} (${exEq.vehicleNumber})`
          );
        } else if (eqInput && vehInput && !exEq && exVeh) {
          errors.push(
            `Equipment "${eqInput}" does not match ${vehInput} (${exVeh.equipmentNumber})`
          );
        }

        const matchedMapping = exEq || exVeh;
        compositeKey = `${dateValue}::ISSUE::${matchedMapping ? matchedMapping.id : eqKey || vehKey || excelRowNumber}::${qty ?? ''}`;
        compositeKeyLabel = matchedMapping
          ? `${matchedMapping.equipmentNumber} ↔ ${matchedMapping.vehicleNumber}`
          : `${eqInput || '?'} ↔ ${vehInput || '?'}`;

        if (errors.length > 0) {
          status = 'invalid';
          actionNote = errors[0];
        } else if (!matchedMapping) {
          status = 'missing-master';
          actionNote = `Equipment/Vehicle (${eqInput || vehInput}) not registered in master`;
        } else {
          targetDocId = matchedMapping.id;
          const nextBal = roundQty(simDieselBalance - (qty || 0));
          if (nextBal < 0) {
            status = 'invalid';
            errors.push(
              `Insufficient simulated diesel balance (${simDieselBalance} L available, need ${qty} L)`
            );
            actionNote = errors[0];
          } else {
            simDieselBalance = nextBal;
            if (seenCompositeKeys.has(compositeKey)) {
              warnings.push('Identical Date + Equipment + Litres row appears earlier in file');
            }
            seenCompositeKeys.add(compositeKey);
            status = 'new';
            actionNote = `Issue ${qty} L to ${matchedMapping.equipmentNumber} (Proj. tank: ${nextBal} L)`;
            dieselMeta = {
              entryKind: 'issue',
              mappingId: matchedMapping.id,
              equipmentNumber: matchedMapping.equipmentNumber,
              vehicleNumber: matchedMapping.vehicleNumber,
              projectedBalanceAfter: nextBal,
            };
          }
        }
      } else {
        // Opening, Addition, or Signed Adjustment to Tank Stock
        const refText = (values.supplierOrRef || '').trim();
        compositeKey = `${dateValue}::${entryKind.toUpperCase()}::${refText || excelRowNumber}::${qty ?? ''}`;
        compositeKeyLabel = `${entryKind.toUpperCase()} · ${dateValue}${refText ? ` · ${refText}` : ''}`;

        if (errors.length > 0) {
          status = 'invalid';
          actionNote = errors[0];
        } else if (entryKind === 'opening' && simDieselOpening > 0) {
          status = 'existing-protected';
          existingSummary = `Existing Opening: ${simDieselOpening} L`;
          actionNote = 'Opening diesel stock already set — skipped (use Addition or Adjustment)';
        } else {
          const nextBal = roundQty(simDieselBalance + (qty || 0));
          if (nextBal < 0) {
            status = 'invalid';
            errors.push(
              `Tank balance would become negative (${nextBal} L from ${simDieselBalance} L)`
            );
            actionNote = errors[0];
          } else {
            simDieselBalance = nextBal;
            if (entryKind === 'opening') {
              simDieselOpening = qty || 0;
            }
            seenCompositeKeys.add(compositeKey);
            status = entryKind === 'opening' ? 'new' : 'update';
            actionNote =
              entryKind === 'opening'
                ? `Initialize Opening Diesel Stock = ${qty} L (Proj. tank: ${nextBal} L)`
                : entryKind === 'addition'
                  ? `Add +${qty} L diesel stock (Proj. tank: ${nextBal} L)`
                  : `Adjust diesel stock ${qty && qty >= 0 ? `+${qty}` : qty} L (Proj. tank: ${nextBal} L)`;
            dieselMeta = {
              entryKind,
              projectedBalanceAfter: nextBal,
            };
          }
        }
      }
    }

    rows.push({
      excelRowNumber,
      compositeKey,
      compositeKeyLabel,
      targetDocId,
      cellsByCol,
      values,
      numericValues,
      dateValue,
      customFields,
      status,
      warnings,
      errors,
      actionNote,
      existingSummary,
      dieselMeta,
    });
  }

  return {
    rows,
    blankRowsSkipped,
    missingRequiredMappings,
  };
}
