import ExcelJS from 'exceljs';
import { generateId, normalizeCodeKey, roundQty, todayISO } from './dateFilter';
import {
  SCHEMA_LIMITS,
  type CanonicalSheetKey,
  type ColumnMatchConfidence,
  type CreditNoteEffect,
  type DieselCreditNoteRecord,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type DieselWorkbookSession,
  type EquipmentVehicleMapping,
  type MatrixLayoutConfig,
  type MatrixSummaryInfo,
  type SessionRememberedMapping,
  type SheetColumnOption,
  type SheetFieldDefinition,
  type SheetFormatMode,
  type SheetMappingConfig,
  type SheetMappingInspection,
  type SheetValidationIssue,
  type UniversalWorkbookMappingConfig,
  type WorkbookInspectionPreview,
  type WorkbookSheetDetection,
} from '../types/inventory';

const SUMMARY_KEYWORDS = [
  'total consumption',
  'grand total',
  'sub total',
  'subtotal',
  'closing balance',
  'closing stock',
  'balance c/f',
  'total diesel',
  'net total',
  'net balance',
  'कुल योग',
  'कुल खपत',
  'अंतिम शेष',
];

export const SHEET_FIELD_DEFINITIONS: Record<
  CanonicalSheetKey,
  SheetFieldDefinition[]
> = {
  receipt: [
    { key: 'date', label: 'Receipt Date', required: true },
    { key: 'quantity', label: 'Diesel Quantity (Litres)', required: true },
    { key: 'invoice', label: 'Receipt Ref / Invoice No.', required: false },
    { key: 'supplier', label: 'Supplier / Party', required: false },
    {
      key: 'entryType',
      label: 'Entry Type / Description',
      required: false,
      hint: 'Detects Opening Stock vs Receipt',
    },
    { key: 'remarks', label: 'Remarks / Notes', required: false },
  ],
  issue: [
    { key: 'date', label: 'Issue Date', required: true },
    { key: 'quantity', label: 'Diesel Quantity (Litres)', required: true },
    {
      key: 'combinedEqVeh',
      label: 'Equipment / Vehicle (Combined)',
      required: true,
      requiredGroup: 'asset',
      hint: 'Map either Combined Eq/Veh OR Equipment / Vehicle columns',
    },
    {
      key: 'equipment',
      label: 'Equipment Number',
      required: true,
      requiredGroup: 'asset',
    },
    {
      key: 'vehicle',
      label: 'Vehicle Number',
      required: true,
      requiredGroup: 'asset',
    },
    { key: 'meter', label: 'HMR / KM Reading', required: false },
    { key: 'remarks', label: 'Remarks / Work Location', required: false },
  ],
  creditNote: [
    { key: 'date', label: 'Credit Note Date', required: true },
    {
      key: 'quantity',
      label: 'Quantity (Litres)',
      required: true,
      requiredGroup: 'value',
      hint: 'Map Quantity or Amount',
    },
    {
      key: 'amount',
      label: 'Amount',
      required: true,
      requiredGroup: 'value',
    },
    { key: 'cnNumber', label: 'Credit Note Number', required: false },
    {
      key: 'receiptRef',
      label: 'Linked Receipt Ref / Invoice No.',
      required: false,
    },
    { key: 'supplier', label: 'Supplier / Party', required: false },
    { key: 'effectType', label: 'Adjustment / Effect Type', required: false },
    { key: 'remarks', label: 'Remarks / Reason', required: false },
  ],
};

export function createEmptySessionRememberedMapping(): SessionRememberedMapping {
  return {
    receipt: { preferredSheetNames: [], headerToField: {} },
    issue: { preferredSheetNames: [], headerToField: {} },
    creditNote: { preferredSheetNames: [], headerToField: {} },
  };
}

export function columnNumberToLetter(col: number): string {
  let num = Math.max(1, Math.floor(col));
  let letters = '';
  while (num > 0) {
    const rem = (num - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    num = Math.floor((num - 1) / 26);
  }
  return letters;
}

function unwrapCellPrimitive(raw: ExcelJS.CellValue): {
  value: string | number | Date | null;
  formula?: string;
  formulaResult?: string | number;
} {
  if (raw === null || raw === undefined) {
    return { value: null };
  }
  if (raw instanceof Date) {
    return { value: raw };
  }
  if (
    typeof raw === 'number' ||
    typeof raw === 'string' ||
    typeof raw === 'boolean'
  ) {
    return { value: typeof raw === 'boolean' ? (raw ? 'TRUE' : 'FALSE') : raw };
  }
  if (typeof raw === 'object') {
    const obj = raw as unknown as Record<string, unknown>;
    if ('formula' in obj || 'sharedFormula' in obj) {
      const formulaStr =
        typeof obj.formula === 'string'
          ? obj.formula
          : typeof obj.sharedFormula === 'string'
            ? `SHARED:${obj.sharedFormula}`
            : undefined;
      const resultVal = obj.result as ExcelJS.CellValue | undefined;
      const inner =
        resultVal !== undefined ? unwrapCellPrimitive(resultVal) : { value: null };
      const formulaResult =
        typeof inner.value === 'number' || typeof inner.value === 'string'
          ? inner.value
          : undefined;
      return {
        value: inner.value,
        formula: formulaStr,
        formulaResult,
      };
    }
    if ('richText' in obj && Array.isArray(obj.richText)) {
      const text = (obj.richText as { text?: string }[])
        .map((r) => r.text || '')
        .join('');
      return { value: text };
    }
    if ('text' in obj && typeof obj.text === 'string') {
      return { value: obj.text };
    }
    if ('result' in obj) {
      return unwrapCellPrimitive(obj.result as ExcelJS.CellValue);
    }
  }
  return { value: String(raw) };
}

function cellToString(raw: ExcelJS.CellValue): string {
  const { value } = unwrapCellPrimitive(raw);
  if (value === null || value === undefined) return '';
  if (value instanceof Date) return formatDateUTC(value);
  return String(value).trim();
}

function cellToNumber(raw: ExcelJS.CellValue): number | null {
  const { value } = unwrapCellPrimitive(raw);
  if (typeof value === 'number') {
    return Number.isFinite(value) ? roundQty(value) : null;
  }
  if (typeof value === 'string') {
    const cleaned = value
      .replace(/,/g, '')
      .replace(/\b(ltrs?|litres?|liters?|l|rs\.?|inr)\b/gi, '')
      .replace(/लीटर|लिटर/g, '')
      .trim();
    if (!cleaned || cleaned === '-' || cleaned === '—') return null;
    const num = Number(cleaned);
    return Number.isFinite(num) ? roundQty(num) : null;
  }
  return null;
}

function formatDateUTC(d: Date): string {
  const y = d.getUTCFullYear();
  const m = String(d.getUTCMonth() + 1).padStart(2, '0');
  const day = String(d.getUTCDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export function normalizeExcelDate(
  raw: ExcelJS.CellValue,
  fallbackDate?: string
): string {
  const { value } = unwrapCellPrimitive(raw);
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return formatDateUTC(value);
  }
  if (typeof value === 'number' && value > 20000 && value < 90000) {
    const utcMs = Math.round((value - 25569) * 86400 * 1000);
    const d = new Date(utcMs);
    if (!Number.isNaN(d.getTime())) {
      return formatDateUTC(d);
    }
  }
  const str = String(value ?? '').trim();
  if (!str) return fallbackDate ?? '';
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.slice(0, 10);
  }
  const dmyMatch = str.match(/^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{2,4})$/);
  if (dmyMatch) {
    const day = Number(dmyMatch[1]);
    const month = Number(dmyMatch[2]);
    let year = Number(dmyMatch[3]);
    if (year < 100) year += 2000;
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return `${year}-${String(month).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }
  const monMap: Record<string, number> = {
    jan: 1,
    feb: 2,
    mar: 3,
    apr: 4,
    may: 5,
    jun: 6,
    jul: 7,
    aug: 8,
    sep: 9,
    oct: 10,
    nov: 11,
    dec: 12,
  };
  const dMonMatch = str.match(/^(\d{1,2})[/.\-\s]([a-zA-Z]{3,})[/.\-\s](\d{2,4})$/);
  if (dMonMatch) {
    const day = Number(dMonMatch[1]);
    const mon = monMap[dMonMatch[2].slice(0, 3).toLowerCase()];
    let year = Number(dMonMatch[3]);
    if (year < 100) year += 2000;
    if (mon && day >= 1 && day <= 31) {
      return `${year}-${String(mon).padStart(2, '0')}-${String(day).padStart(2, '0')}`;
    }
  }
  if (/^\d+(\.\d+)?$/.test(str)) {
    return fallbackDate ?? '';
  }
  const parsed = new Date(str);
  if (!Number.isNaN(parsed.getTime())) {
    return formatDateUTC(parsed);
  }
  return fallbackDate ?? '';
}

// Unicode-aware normalization preserving Hindi Devanagari letters + matras (\p{L}\p{M}\p{N})
export function normHeader(text: string): string {
  return text
    .normalize('NFC')
    .toLowerCase()
    .replace(/[^\p{L}\p{M}\p{N}]+/gu, ' ')
    .trim();
}

function levenshtein(a: string, b: string): number {
  if (a === b) return 0;
  if (!a.length) return b.length;
  if (!b.length) return a.length;
  const dp: number[] = Array.from({ length: b.length + 1 }, (_, i) => i);
  for (let i = 1; i <= a.length; i += 1) {
    let prev = dp[0];
    dp[0] = i;
    for (let j = 1; j <= b.length; j += 1) {
      const tmp = dp[j];
      dp[j] =
        a[i - 1] === b[j - 1]
          ? prev
          : 1 + Math.min(prev, dp[j], dp[j - 1]);
      prev = tmp;
    }
  }
  return dp[b.length];
}

function isSummaryRowText(cells: string[]): boolean {
  const joined = cells.map((c) => c.toLowerCase()).join(' ').trim();
  if (!joined) return false;
  if (SUMMARY_KEYWORDS.some((kw) => joined.includes(kw))) return true;
  return cells.some((c) => /^(?:total|कुल)$/i.test(c.trim()));
}

const SHEET_NAME_KEYWORDS: Record<CanonicalSheetKey, string[]> = {
  receipt: [
    'receipt',
    'receipts',
    'rcpt',
    'reciept',
    'inward',
    'purchase',
    'tanker',
    'stock in',
    'प्राप्ति',
    'रसीद',
    'आवक',
  ],
  issue: [
    'issue',
    'issues',
    'consumption',
    'usage',
    'outward',
    'dispatch',
    'fuel out',
    'निर्गम',
    'खपत',
    'इशू',
    'निकासी',
  ],
  creditNote: [
    'credit note',
    'credit notes',
    'creditnote',
    'credit',
    'cn',
    'return',
    'क्रेडिट नोट',
    'क्रेडिट',
    'वापसी',
  ],
};

// Note: order of combinedEqVeh before equipment/vehicle breaks ties cleanly
const SHEET_HEADER_SYNONYMS: Record<CanonicalSheetKey, Record<string, string[]>> = {
  receipt: {
    date: [
      'receipt date',
      'rcpt date',
      'reciept date',
      'transaction date',
      'tx date',
      'inward date',
      'received on',
      'received date',
      'date',
      'dt',
      'dated',
      'तारीख',
      'दिनांक',
      'प्राप्ति तारीख',
      'प्राप्ति दिनांक',
      'डीजल प्राप्ति तारीख',
      'tarikh',
      'dinank',
    ],
    invoice: [
      'receipt reference',
      'invoice number',
      'invoice no',
      'invoce no',
      'inv no',
      'inv',
      'bill no',
      'bill number',
      'challan no',
      'challan number',
      'challan',
      'tanker ref',
      'slip no',
      'voucher no',
      'reference',
      'ref no',
      'ref',
      'बिल नंबर',
      'बिल नं',
      'चालान',
      'चालान नंबर',
      'रसीद नंबर',
      'इनवॉइस',
    ],
    supplier: [
      'supplier name',
      'supplier',
      'suplier',
      'vendor name',
      'vendor',
      'party name',
      'party',
      'pump name',
      'pump',
      'petrol pump',
      'dealer',
      'source',
      'आपूर्तिकर्ता',
      'सप्लायर',
      'पार्टी',
      'पंप',
      'विक्रेता',
    ],
    quantity: [
      'diesel quantity',
      'diesel qty',
      'receipt qty',
      'received qty',
      'inward qty',
      'quantity litres',
      'qty litres',
      'quantity liters',
      'qty liters',
      'quantity',
      'qunatity',
      'quantiy',
      'qnty',
      'qty',
      'litres',
      'liters',
      'litre',
      'liter',
      'ltr',
      'ltrs',
      'diesel',
      'fuel qty',
      'fuel',
      'मात्रा',
      'डीजल मात्रा',
      'प्राप्त मात्रा',
      'लीटर',
      'लिटर',
      'डीजल',
      'matra',
    ],
    entryType: [
      'entry type',
      'movement type',
      'type',
      'description',
      'category',
      'particulars',
      'head',
      'विवरण',
      'प्रकार',
      'श्रेणी',
    ],
    remarks: [
      'remarks',
      'remark',
      'notes',
      'note',
      'narration',
      'comment',
      'comments',
      'टिप्पणी',
      'नोट',
    ],
  },
  issue: {
    date: [
      'issue date',
      'diesel issue date',
      'issued on',
      'issued date',
      'transaction date',
      'tx date',
      'date',
      'dt',
      'dated',
      'तारीख',
      'दिनांक',
      'इशू तारीख',
      'निर्गम तारीख',
      'डीजल इशू तारीख',
      'जारी तारीख',
      'tarikh',
      'dinank',
    ],
    combinedEqVeh: [
      'equipment no vehicle no',
      'equipment no/vehicle no',
      'equipment vehicle',
      'equipment / vehicle',
      'eq veh',
      'eqpt veh',
      'machine vehicle',
      'उपकरण वाहन',
    ],
    equipment: [
      'equipment number',
      'equipment no',
      'eqpt no',
      'equip no',
      'eqp no',
      'eq no',
      'equipment code',
      'equipment id',
      'equipment',
      'equpment',
      'machine no',
      'machine number',
      'machine id',
      'machine',
      'asset no',
      'asset',
      'उपकरण',
      'उपकरण नंबर',
      'मशीन',
      'मशीन नंबर',
    ],
    vehicle: [
      'vehicle number',
      'vehicle no',
      'veh no',
      'veh number',
      'reg no',
      'registration no',
      'registration number',
      'truck no',
      'tipper no',
      'vehicle',
      'vehical',
      'वाहन',
      'वाहन नंबर',
      'गाड़ी नंबर',
      'गाड़ी',
    ],
    quantity: [
      'diesel quantity',
      'diesel issued',
      'issue qty',
      'issued qty',
      'issued quantity',
      'issue quantity',
      'quantity litres',
      'qty litres',
      'quantity liters',
      'qty liters',
      'quantity',
      'qunatity',
      'quantiy',
      'qnty',
      'qty',
      'litres',
      'liters',
      'litre',
      'liter',
      'ltr',
      'ltrs',
      'diesel',
      'consumption',
      'fuel qty',
      'fuel issued',
      'मात्रा',
      'डीजल मात्रा',
      'जारी मात्रा',
      'खपत',
      'लीटर',
      'लिटर',
      'डीजल',
      'matra',
    ],
    meter: [
      'hmr km reading',
      'hmr km',
      'hmr reading',
      'hmr',
      'km reading',
      'hour meter',
      'hours',
      'meter reading',
      'meter',
      'reading',
      'odometer',
      'मीटर',
      'मीटर रीडिंग',
      'किलोमीटर',
      'घंटे',
    ],
    remarks: [
      'remarks',
      'remark',
      'notes',
      'note',
      'operator',
      'driver',
      'work location',
      'site',
      'location',
      'description',
      'purpose',
      'टिप्पणी',
      'नोट',
      'कार्य स्थल',
      'स्थान',
    ],
  },
  creditNote: {
    date: [
      'credit note date',
      'cn date',
      'note date',
      'transaction date',
      'date',
      'dt',
      'तारीख',
      'दिनांक',
      'क्रेडिट नोट तारीख',
    ],
    cnNumber: [
      'credit note no',
      'credit note number',
      'cn no',
      'cn number',
      'note no',
      'credit no',
      'क्रेडिट नोट नंबर',
      'सीएन नंबर',
    ],
    receiptRef: [
      'receipt reference',
      'invoice number',
      'invoice no',
      'inv no',
      'ref invoice',
      'against invoice',
      'bill no',
      'reference',
      'ref no',
      'ref',
      'बिल नंबर',
      'रसीद नंबर',
      'संदर्भ',
    ],
    supplier: [
      'supplier',
      'supplier name',
      'vendor',
      'party',
      'आपूर्तिकर्ता',
      'सप्लायर',
      'पार्टी',
    ],
    quantity: [
      'quantity litres',
      'diesel quantity',
      'credit qty',
      'return qty',
      'adjustment qty',
      'quantity',
      'qnty',
      'qty',
      'litres',
      'liters',
      'ltr',
      'ltrs',
      'मात्रा',
      'डीजल मात्रा',
      'वापसी मात्रा',
      'लीटर',
      'लिटर',
    ],
    amount: [
      'amount',
      'credit amount',
      'value',
      'total amount',
      'rs',
      'inr',
      'राशि',
      'रकम',
      'अमाउंट',
    ],
    effectType: [
      'type',
      'effect',
      'adjustment type',
      'category',
      'particulars',
      'action',
      'प्रकार',
      'विवरण',
    ],
    remarks: [
      'remarks',
      'remark',
      'reason',
      'notes',
      'note',
      'description',
      'टिप्पणी',
      'कारण',
    ],
  },
};

function scoreSynonymMatch(
  cleanHeader: string,
  synList: string[]
): { score: number; confidence: ColumnMatchConfidence } {
  if (!cleanHeader) return { score: 0, confidence: 'missing' };
  const headerWords = cleanHeader.split(' ').filter(Boolean);
  let bestScore = 0;
  let bestConfidence: ColumnMatchConfidence = 'missing';

  for (const rawSyn of synList) {
    const syn = normHeader(rawSyn);
    if (!syn) continue;
    if (cleanHeader === syn) {
      return { score: 6, confidence: 'exact' };
    }
    const paddedHeader = ` ${cleanHeader} `;
    const paddedSyn = ` ${syn} `;
    if (paddedHeader.includes(paddedSyn)) {
      if (bestScore < 4) {
        bestScore = 4;
        bestConfidence = 'synonym';
      }
      continue;
    }
    if (syn.length >= 4 && cleanHeader.includes(syn)) {
      if (bestScore < 2) {
        bestScore = 2;
        bestConfidence = 'synonym';
      }
      continue;
    }
    if (!syn.includes(' ') && /^[a-z]+$/.test(syn) && syn.length >= 5) {
      for (const hw of headerWords) {
        if (/^[a-z]+$/.test(hw) && Math.abs(hw.length - syn.length) <= 1) {
          if (levenshtein(hw, syn) <= 1 && bestScore < 2) {
            bestScore = 2;
            bestConfidence = 'synonym';
          }
        }
      }
    }
  }

  return { score: bestScore, confidence: bestConfidence };
}

interface ColumnMapResult {
  headerRowNumber: number;
  cols: Record<string, number>;
  colLabels: Record<string, string>;
  confidenceByField: Record<string, ColumnMatchConfidence>;
  score: number;
}

function getRowMaxCol(ws: ExcelJS.Worksheet, rowIdx?: number): number {
  const rowCountCols = rowIdx ? ws.getRow(rowIdx).cellCount || 0 : 0;
  return Math.min(100, Math.max(ws.columnCount || 0, rowCountCols, 20));
}

function extractAvailableColumns(
  ws: ExcelJS.Worksheet,
  headerRowNumber: number
): SheetColumnOption[] {
  const row = ws.getRow(headerRowNumber);
  const maxCol = Math.min(100, Math.max(ws.columnCount || 0, row.cellCount || 0));
  const options: SheetColumnOption[] = [];

  for (let c = 1; c <= maxCol; c += 1) {
    const rawHeader = cellToString(row.getCell(c).value);
    const samples: string[] = [];
    const maxSampleRow = Math.min(ws.rowCount || 0, headerRowNumber + 25);
    for (let r = headerRowNumber + 1; r <= maxSampleRow && samples.length < 2; r += 1) {
      const sampleVal = cellToString(ws.getRow(r).getCell(c).value);
      if (sampleVal && !isSummaryRowText([sampleVal])) {
        samples.push(sampleVal.slice(0, 32));
      }
    }
    // Include column if it has header text OR any non-empty data below it
    if (rawHeader || samples.length > 0) {
      options.push({
        colIndex: c,
        colLetter: columnNumberToLetter(c),
        headerText: rawHeader || `(Column ${columnNumberToLetter(c)} — No Header)`,
        sampleValues: samples,
      });
    }
  }
  return options;
}

function detectColumnsAtRow(
  ws: ExcelJS.Worksheet,
  headerRowNumber: number,
  sheetKey: CanonicalSheetKey,
  rememberedMappings?: SessionRememberedMapping
): ColumnMapResult {
  const synonyms = SHEET_HEADER_SYNONYMS[sheetKey];
  const fieldOrder = Object.keys(synonyms);
  const rememberedHeaderMap = rememberedMappings?.[sheetKey]?.headerToField || {};
  const row = ws.getRow(headerRowNumber);
  const maxCol = getRowMaxCol(ws, headerRowNumber);

  interface CandidateMatch {
    field: string;
    fieldOrderIdx: number;
    col: number;
    label: string;
    score: number;
    confidence: ColumnMatchConfidence;
  }

  const candidates: CandidateMatch[] = [];

  for (let c = 1; c <= maxCol; c += 1) {
    const rawText = cellToString(row.getCell(c).value);
    if (!rawText) continue;
    const clean = normHeader(rawText);
    if (!clean) continue;

    // 1. Browser-session remembered manual mapping takes highest precedence
    const rememberedField = rememberedHeaderMap[clean];
    if (rememberedField && fieldOrder.includes(rememberedField)) {
      candidates.push({
        field: rememberedField,
        fieldOrderIdx: fieldOrder.indexOf(rememberedField),
        col: c,
        label: rawText,
        score: 7,
        confidence: 'remembered',
      });
    }

    // 2. Multilingual & fuzzy synonym scoring
    fieldOrder.forEach((field, idx) => {
      const res = scoreSynonymMatch(clean, synonyms[field]);
      if (res.score > 0) {
        candidates.push({
          field,
          fieldOrderIdx: idx,
          col: c,
          label: rawText,
          score: res.score,
          confidence: res.confidence,
        });
      }
    });
  }

  // Sort by highest score first, then canonical field order, then leftmost column
  candidates.sort((a, b) => {
    if (b.score !== a.score) return b.score - a.score;
    if (a.fieldOrderIdx !== b.fieldOrderIdx) return a.fieldOrderIdx - b.fieldOrderIdx;
    return a.col - b.col;
  });

  const cols: Record<string, number> = {};
  const colLabels: Record<string, string> = {};
  const confidenceByField: Record<string, ColumnMatchConfidence> = {};
  const usedCols = new Set<number>();
  let totalScore = 0;

  for (const cand of candidates) {
    if (cols[cand.field] || usedCols.has(cand.col)) continue;
    cols[cand.field] = cand.col;
    colLabels[cand.field] = cand.label;
    confidenceByField[cand.field] = cand.confidence;
    usedCols.add(cand.col);
    totalScore += cand.score;
  }

  return {
    headerRowNumber,
    cols,
    colLabels,
    confidenceByField,
    score: totalScore,
  };
}

function findFallbackHeaderRow(ws: ExcelJS.Worksheet): number {
  const maxScan = Math.min(30, ws.rowCount || 30);
  let bestRow = 1;
  let bestCount = 0;
  for (let r = 1; r <= maxScan; r += 1) {
    const row = ws.getRow(r);
    let nonEmptyText = 0;
    const texts: string[] = [];
    const maxCol = Math.min(60, Math.max(ws.columnCount || 0, row.cellCount || 0, 20));
    for (let c = 1; c <= maxCol; c += 1) {
      const val = cellToString(row.getCell(c).value);
      texts.push(val);
      if (val && !/^\d+(\.\d+)?$/.test(val)) {
        nonEmptyText += 1;
      }
    }
    if (isSummaryRowText(texts)) continue;
    if (nonEmptyText >= 2 && nonEmptyText > bestCount) {
      bestCount = nonEmptyText;
      bestRow = r;
    }
  }
  return bestRow;
}

function detectHeaderRowAndColumns(
  ws: ExcelJS.Worksheet,
  sheetKey: CanonicalSheetKey,
  rememberedMappings?: SessionRememberedMapping
): ColumnMapResult {
  const maxScan = Math.min(50, ws.rowCount || 50);
  let best: ColumnMapResult | null = null;

  for (let r = 1; r <= maxScan; r += 1) {
    const res = detectColumnsAtRow(ws, r, sheetKey, rememberedMappings);
    if (!best || res.score > best.score) {
      best = res;
    }
  }

  if (!best || best.score < 4) {
    const fallbackRow = findFallbackHeaderRow(ws);
    return detectColumnsAtRow(ws, fallbackRow, sheetKey, rememberedMappings);
  }

  return best;
}

function matchWorksheetByCanonical(
  worksheets: ExcelJS.Worksheet[],
  key: CanonicalSheetKey,
  rememberedMappings?: SessionRememberedMapping
): { ws: ExcelJS.Worksheet | null; uncertain: boolean } {
  // 1. Check session-remembered sheet name alias first
  const preferredNames = rememberedMappings?.[key]?.preferredSheetNames || [];
  for (const pref of preferredNames) {
    const found = worksheets.find(
      (ws) => normHeader(ws.name) === normHeader(pref)
    );
    if (found) return { ws: found, uncertain: false };
  }

  const normalized = worksheets.map((ws) => ({
    ws,
    clean: normHeader(ws.name),
  }));

  const keywords = SHEET_NAME_KEYWORDS[key].map((k) => normHeader(k));
  // Exact match
  for (const kw of keywords) {
    const exact = normalized.find((n) => n.clean === kw);
    if (exact) return { ws: exact.ws, uncertain: false };
  }
  // Substring match
  for (const kw of keywords) {
    if (kw.length < 2) continue;
    const partial = normalized.find((n) => n.clean.includes(kw));
    if (partial) return { ws: partial.ws, uncertain: false };
  }

  return { ws: null, uncertain: false };
}

function collectSheetFormulas(ws: ExcelJS.Worksheet): {
  cell: string;
  formula: string;
  result?: string | number;
}[] {
  const formulas: { cell: string; formula: string; result?: string | number }[] = [];
  ws.eachRow((row) => {
    row.eachCell((cell) => {
      const unwrapped = unwrapCellPrimitive(cell.value);
      if (unwrapped.formula) {
        formulas.push({
          cell: cell.address,
          formula: unwrapped.formula,
          result: unwrapped.formulaResult,
        });
      }
    });
  });
  return formulas;
}

function splitCombinedEqVeh(combined: string): {
  equipmentNumber: string;
  vehicleNumber: string;
} {
  const clean = combined.trim();
  if (!clean) return { equipmentNumber: '', vehicleNumber: '' };
  const arrowSplit = clean.split(/\s*(?:↔|<->|\||::)\s*/);
  if (arrowSplit.length === 2 && arrowSplit[0] && arrowSplit[1]) {
    return {
      equipmentNumber: arrowSplit[0].trim(),
      vehicleNumber: arrowSplit[1].trim(),
    };
  }
  return { equipmentNumber: clean, vehicleNumber: '' };
}

function inferCreditNoteEffect(
  rawQty: number,
  typeText: string,
  formulaText: string | undefined,
  sheetFormulas: { cell: string; formula: string }[],
  allWorkbookFormulas: { sheet: string; formula: string }[]
): CreditNoteEffect {
  if (rawQty < 0) return 'deduction';

  const typeNorm = typeText.toLowerCase();
  if (
    typeNorm.includes('return') ||
    typeNorm.includes('deduct') ||
    typeNorm.includes('less') ||
    typeNorm.includes('shortage') ||
    typeNorm.includes('debit') ||
    typeNorm.includes('reduce') ||
    typeNorm.includes('वापसी') ||
    typeNorm.includes('कटौती')
  ) {
    return 'deduction';
  }
  if (
    typeNorm.includes('add') ||
    typeNorm.includes('credit fuel') ||
    typeNorm.includes('plus')
  ) {
    return 'addition';
  }

  if (formulaText) {
    if (formulaText.trim().startsWith('-')) return 'deduction';
  }

  const cnRefs = allWorkbookFormulas.filter((f) =>
    /credit\s*note|creditnote/i.test(f.formula)
  );
  for (const ref of cnRefs) {
    if (/-\s*(?:SUM\s*\()?\s*'?credit\s*_?\s*note/i.test(ref.formula)) {
      return 'deduction';
    }
    if (/\+\s*(?:SUM\s*\()?\s*'?credit\s*_?\s*note/i.test(ref.formula)) {
      return 'addition';
    }
  }

  if (sheetFormulas.some((f) => /-\s*1|\*\s*-1/.test(f.formula))) {
    return 'deduction';
  }

  return 'neutral';
}

function computeMissingRequiredFields(
  sheetKey: CanonicalSheetKey,
  cols: Record<string, number | null>
): string[] {
  const missing: string[] = [];
  if (sheetKey === 'receipt') {
    if (!cols.date) missing.push('Receipt Date');
    if (!cols.quantity) missing.push('Diesel Quantity');
  } else if (sheetKey === 'issue') {
    if (!cols.date) missing.push('Issue Date');
    if (!cols.quantity) missing.push('Diesel Quantity');
    if (!cols.equipment && !cols.vehicle && !cols.combinedEqVeh) {
      missing.push('Equipment / Vehicle Number');
    }
  } else {
    if (!cols.date) missing.push('Credit Note Date');
    if (!cols.quantity && !cols.amount) {
      missing.push('Quantity or Amount');
    }
  }
  return missing;
}

function getRowTexts(row: ExcelJS.Row, colCount: number): string[] {
  const limitCols = Math.min(100, Math.max(colCount, row.cellCount || 0));
  const texts: string[] = [];
  for (let c = 1; c <= limitCols; c += 1) {
    texts.push(cellToString(row.getCell(c).value));
  }
  return texts;
}

function parseReceiptWorksheetRows(
  ws: ExcelJS.Worksheet,
  headerRowNumber: number,
  cols: Record<string, number | null>,
  actor: { uid: string; email: string }
): {
  receipts: DieselStockEntry[];
  previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[];
  validationErrors: SheetValidationIssue[];
  totalCandidateRows: number;
} {
  const receipts: DieselStockEntry[] = [];
  const previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[] = [];
  const validationErrors: SheetValidationIssue[] = [];
  let totalCandidateRows = 0;

  for (let r = headerRowNumber + 1; r <= ws.rowCount; r += 1) {
    const row = ws.getRow(r);
    const allText = getRowTexts(row, ws.columnCount);
    if (allText.every((t) => !t)) continue;
    if (isSummaryRowText(allText)) continue;

    totalCandidateRows += 1;

    const rawDateStr = cols.date ? cellToString(row.getCell(cols.date).value) : '';
    const txDate = cols.date ? normalizeExcelDate(row.getCell(cols.date).value, '') : '';
    const rawQtyStr = cols.quantity ? cellToString(row.getCell(cols.quantity).value) : '';
    const rawQty = cols.quantity ? cellToNumber(row.getCell(cols.quantity).value) : null;

    if (!cols.quantity) {
      continue;
    }

    if (rawQty === null) {
      if (allText.some(Boolean)) {
        validationErrors.push({
          rowNumber: r,
          severity: 'error',
          message: `Row ${r}: Invalid or missing Diesel Quantity${rawQtyStr ? ` ("${rawQtyStr}")` : ''}.`,
        });
      }
      continue;
    }

    if (rawQty === 0) {
      continue;
    }

    if (!cols.date) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Receipt Date column is not mapped.`,
      });
      continue;
    }

    if (!txDate) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Missing or invalid Receipt Date${rawDateStr ? ` ("${rawDateStr}")` : ''}.`,
      });
      continue;
    }

    const invoiceNumber = cols.invoice
      ? cellToString(row.getCell(cols.invoice).value).slice(0, SCHEMA_LIMITS.INVOICE_MAX)
      : '';
    const supplier = cols.supplier
      ? cellToString(row.getCell(cols.supplier).value).slice(0, SCHEMA_LIMITS.SUPPLIER_MAX)
      : '';
    const typeStr = cols.entryType
      ? cellToString(row.getCell(cols.entryType).value).toLowerCase()
      : '';
    const remarks = cols.remarks
      ? cellToString(row.getCell(cols.remarks).value).slice(0, SCHEMA_LIMITS.REMARKS_MAX)
      : '';

    const combinedTypeCheck = [typeStr, invoiceNumber.toLowerCase(), remarks.toLowerCase()]
      .join(' ')
      .trim();
    if (
      /^(?:issue|issued|diesel issue|total issue|consumption|total consumption|closing balance|closing stock)$/.test(
        typeStr.trim()
      ) ||
      combinedTypeCheck.includes('total issue') ||
      combinedTypeCheck.includes('total consumption') ||
      combinedTypeCheck.includes('closing balance')
    ) {
      continue;
    }

    const isOpening =
      typeStr.includes('opening') ||
      typeStr.includes('ओपनिंग') ||
      invoiceNumber.toLowerCase().includes('opening') ||
      remarks.toLowerCase().includes('opening');
    const entryType = isOpening ? 'opening' : rawQty < 0 ? 'adjustment' : 'addition';
    const supplierOrRef = [supplier, invoiceNumber]
      .filter(Boolean)
      .join(' · ')
      .slice(0, SCHEMA_LIMITS.SUPPLIER_MAX);

    const entryLabel =
      entryType === 'opening'
        ? 'Opening Stock'
        : entryType === 'addition'
          ? 'Receipt'
          : 'Adjustment';

    receipts.push({
      id: generateId('tmp_dse'),
      transactionDate: txDate,
      entryType,
      quantity: roundQty(rawQty),
      balanceAfter: 0,
      supplierOrRef,
      supplier,
      invoiceNumber,
      remarks,
      entryLabel,
      sourceRowNumber: r,
      ownerUid: actor.uid,
      performedByUid: actor.uid,
      performedByEmail: actor.email,
    });

    if (previewRows.length < 8) {
      previewRows.push({
        sourceRowNumber: r,
        values: {
          date: txDate,
          invoice: invoiceNumber || '—',
          supplier: supplier || '—',
          entryType: entryLabel,
          quantity: roundQty(rawQty),
        },
      });
    }
  }

  return { receipts, previewRows, validationErrors, totalCandidateRows };
}

function parseIssueWorksheetRows(
  ws: ExcelJS.Worksheet,
  headerRowNumber: number,
  cols: Record<string, number | null>,
  actor: { uid: string; email: string },
  existingMapByEq: Map<string, EquipmentVehicleMapping>,
  existingMapByVeh: Map<string, EquipmentVehicleMapping>
): {
  issues: DieselIssue[];
  discoveredMappings: EquipmentVehicleMapping[];
  previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[];
  validationErrors: SheetValidationIssue[];
  totalCandidateRows: number;
} {
  const issues: DieselIssue[] = [];
  const discoveredMappings: EquipmentVehicleMapping[] = [];
  const previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[] = [];
  const validationErrors: SheetValidationIssue[] = [];
  let totalCandidateRows = 0;

  for (let r = headerRowNumber + 1; r <= ws.rowCount; r += 1) {
    const row = ws.getRow(r);
    const allText = getRowTexts(row, ws.columnCount);
    if (allText.every((t) => !t)) continue;
    if (isSummaryRowText(allText)) continue;

    totalCandidateRows += 1;

    if (!cols.quantity) {
      continue;
    }

    const rawQtyStr = cellToString(row.getCell(cols.quantity).value);
    const rawQty = cellToNumber(row.getCell(cols.quantity).value);

    if (rawQty === null || rawQty <= 0) {
      if (rawQty === 0 && !rawQtyStr) continue;
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Diesel Quantity must be greater than 0${rawQtyStr ? ` (got "${rawQtyStr}")` : ''}.`,
      });
      continue;
    }

    if (!cols.date) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Issue Date column is not mapped.`,
      });
      continue;
    }

    const rawDateStr = cellToString(row.getCell(cols.date).value);
    const txDate = normalizeExcelDate(row.getCell(cols.date).value, '');
    if (!txDate) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Missing or invalid Issue Date${rawDateStr ? ` ("${rawDateStr}")` : ''}.`,
      });
      continue;
    }

    let eq = cols.equipment ? cellToString(row.getCell(cols.equipment).value) : '';
    let veh = cols.vehicle ? cellToString(row.getCell(cols.vehicle).value) : '';

    if ((!eq || !veh) && cols.combinedEqVeh) {
      const split = splitCombinedEqVeh(
        cellToString(row.getCell(cols.combinedEqVeh).value)
      );
      if (!eq) eq = split.equipmentNumber;
      if (!veh) veh = split.vehicleNumber;
    }

    if (!eq && !veh) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Missing Equipment or Vehicle identifier.`,
      });
      continue;
    }

    let matchedMap: EquipmentVehicleMapping | undefined;
    if (eq) matchedMap = existingMapByEq.get(normalizeCodeKey(eq));
    if (!matchedMap && veh) matchedMap = existingMapByVeh.get(normalizeCodeKey(veh));

    if (!eq && matchedMap) eq = matchedMap.equipmentNumber;
    if (!veh && matchedMap) veh = matchedMap.vehicleNumber;

    if (eq && veh && !matchedMap) {
      const eqK = normalizeCodeKey(eq);
      const vehK = normalizeCodeKey(veh);
      if (!existingMapByEq.has(eqK) && !existingMapByVeh.has(vehK)) {
        matchedMap = {
          id: generateId('tmp_eqv'),
          equipmentNumber: eq.slice(0, SCHEMA_LIMITS.CODE_MAX),
          vehicleNumber: veh.slice(0, SCHEMA_LIMITS.CODE_MAX),
          equipmentKey: eqK,
          vehicleKey: vehK,
          description: '',
          ownerUid: actor.uid,
          createdBy: actor.uid,
        };
        existingMapByEq.set(eqK, matchedMap);
        existingMapByVeh.set(vehK, matchedMap);
        discoveredMappings.push(matchedMap);
      }
    }

    const meter = cols.meter
      ? cellToString(row.getCell(cols.meter).value).slice(0, SCHEMA_LIMITS.METER_MAX)
      : '';
    const remarks = cols.remarks
      ? cellToString(row.getCell(cols.remarks).value).slice(0, SCHEMA_LIMITS.REMARKS_MAX)
      : '';

    const eqSafe = eq.slice(0, SCHEMA_LIMITS.CODE_MAX);
    const vehSafe = veh.slice(0, SCHEMA_LIMITS.CODE_MAX);

    issues.push({
      id: generateId('tmp_di'),
      transactionDate: txDate,
      mappingId: matchedMap?.id || `tmp_asset_${generateId('map')}`,
      equipmentNumber: eqSafe,
      vehicleNumber: vehSafe,
      quantity: roundQty(rawQty),
      balanceAfter: 0,
      meterReading: meter,
      remarks,
      entryLabel: 'Issue',
      sourceRowNumber: r,
      ownerUid: actor.uid,
      issuedByUid: actor.uid,
      issuedByEmail: actor.email,
    });

    if (previewRows.length < 8) {
      previewRows.push({
        sourceRowNumber: r,
        values: {
          date: txDate,
          equipment: eqSafe || '—',
          vehicle: vehSafe || '—',
          quantity: roundQty(rawQty),
          meter: meter || '—',
        },
      });
    }
  }

  return { issues, discoveredMappings, previewRows, validationErrors, totalCandidateRows };
}

const MONTH_NAME_INDEX: Record<string, number> = {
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

function inferWorkbookMonthYear(
  ws: ExcelJS.Worksheet,
  fileName: string
): { year: number; month: number } | null {
  const candidates: string[] = [fileName, ws.name];
  for (let r = 1; r <= Math.min(8, ws.rowCount || 8); r += 1) {
    const row = ws.getRow(r);
    for (let c = 1; c <= Math.min(20, ws.columnCount || 20); c += 1) {
      const { value } = unwrapCellPrimitive(row.getCell(c).value);
      if (value instanceof Date && !Number.isNaN(value.getTime())) {
        return {
          year: value.getUTCFullYear(),
          month: value.getUTCMonth() + 1,
        };
      }
      if (typeof value === 'number' && value > 20000 && value < 90000) {
        const d = new Date(Math.round((value - 25569) * 86400 * 1000));
        if (!Number.isNaN(d.getTime())) {
          return { year: d.getUTCFullYear(), month: d.getUTCMonth() + 1 };
        }
      }
      const str = cellToString(row.getCell(c).value);
      if (str) candidates.push(str);
    }
  }

  for (const text of candidates) {
    const monYearMatch = text.match(
      /\b(jan(?:uary)?|feb(?:ruary)?|mar(?:ch)?|apr(?:il)?|may|jun(?:e)?|jul(?:y)?|aug(?:ust)?|sep(?:t|tember)?|oct(?:ober)?|nov(?:ember)?|dec(?:ember)?)\s*[\-'’\s,]*(\d{2,4})\b/i
    );
    if (monYearMatch) {
      const m = MONTH_NAME_INDEX[monYearMatch[1].toLowerCase()];
      let y = Number(monYearMatch[2]);
      if (y < 100) y += 2000;
      if (m && y >= 2000 && y <= 2100) {
        return { year: y, month: m };
      }
    }
    const isoMonthMatch = text.match(/\b(20\d{2})[/\-](0?[1-9]|1[0-2])\b/);
    if (isoMonthMatch) {
      return { year: Number(isoMonthMatch[1]), month: Number(isoMonthMatch[2]) };
    }
  }
  return null;
}

function addUtcDaysISO(isoDate: string, days: number): string | null {
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return null;
  const dt = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + days));
  return Number.isNaN(dt.getTime()) ? null : formatDateUTC(dt);
}

function getMergedMasterInfo(cell: ExcelJS.Cell): {
  isSlave: boolean;
  masterCol: number;
  masterRow: number;
} {
  const cellCol = Number(cell.col);
  const cellRow = Number(cell.row);
  if (!cell.isMerged || !cell.master) {
    return { isSlave: false, masterCol: cellCol, masterRow: cellRow };
  }
  const mCol = Number(cell.master.col);
  const mRow = Number(cell.master.row);
  return {
    isSlave: mCol !== cellCol || mRow !== cellRow,
    masterCol: mCol,
    masterRow: mRow,
  };
}

function getEffectiveRowCellValue(
  row: ExcelJS.Row,
  colIndex: number
): ExcelJS.CellValue {
  const cell = row.getCell(colIndex);
  const merge = getMergedMasterInfo(cell);
  if (merge.isSlave && merge.masterCol < colIndex) {
    return null;
  }
  return cell.value;
}

function parseMatrixDateCell(
  raw: ExcelJS.CellValue,
  inferredMonthYear: { year: number; month: number } | null
): { isoDate: string; kind: 'calendar' | 'dayNumber' } | null {
  const { value, formula } = unwrapCellPrimitive(raw);

  // Handle Excel DATE(y, m, d) formulas even if cached result is missing
  if ((value === null || value === undefined) && formula) {
    const dateFn = formula.match(/DATE\s*\(\s*(\d{4})\s*,\s*(\d{1,2})\s*,\s*(\d{1,2})\s*\)/i);
    if (dateFn) {
      const y = Number(dateFn[1]);
      const m = Number(dateFn[2]);
      const d = Number(dateFn[3]);
      if (y >= 2000 && y <= 2100 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        return {
          isoDate: `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`,
          kind: 'calendar',
        };
      }
    }
    return null;
  }

  if (value === null || value === undefined) return null;

  if (typeof value === 'number') {
    if (value > 20000 && value < 90000) {
      const iso = normalizeExcelDate(value, '');
      return iso ? { isoDate: iso, kind: 'calendar' } : null;
    }
    if (Number.isInteger(value) && value >= 1 && value <= 31) {
      const base = inferredMonthYear || {
        year: Number(todayISO().slice(0, 4)),
        month: Number(todayISO().slice(5, 7)),
      };
      return {
        isoDate: `${base.year}-${String(base.month).padStart(2, '0')}-${String(value).padStart(2, '0')}`,
        kind: 'dayNumber',
      };
    }
    return null;
  }

  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return { isoDate: formatDateUTC(value), kind: 'calendar' };
  }

  const fullStr = String(value).trim();
  if (!fullStr) return null;

  // Support multi-line date headers like "01-Dec-26\nTue" or "1\nMon"
  const candidates = fullStr.includes('\n')
    ? [fullStr.split(/\r?\n/)[0].trim(), fullStr.replace(/\r?\n/g, ' ').trim()]
    : [fullStr];

  for (const str of candidates) {
    if (!str) continue;
    if (/^\d{1,2}$/.test(str)) {
      const day = Number(str);
      if (day >= 1 && day <= 31) {
        const base = inferredMonthYear || {
          year: Number(todayISO().slice(0, 4)),
          month: Number(todayISO().slice(5, 7)),
        };
        return {
          isoDate: `${base.year}-${String(base.month).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
          kind: 'dayNumber',
        };
      }
      continue;
    }

    // DD-MMM / DD MMM (without year)
    const dMonNoYear = str.match(
      /^(\d{1,2})[/\-.\s]+(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*$/i
    );
    if (dMonNoYear) {
      const day = Number(dMonNoYear[1]);
      const m = MONTH_NAME_INDEX[dMonNoYear[2].toLowerCase().slice(0, 3)];
      const y = inferredMonthYear?.year || Number(todayISO().slice(0, 4));
      if (m && day >= 1 && day <= 31) {
        return {
          isoDate: `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
          kind: 'calendar',
        };
      }
    }

    // Month-first: "Dec-01", "Dec 1", "Dec-01-2026", "Dec 1, 26"
    const monFirst = str.match(
      /^(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*[/\-.\s,]+(\d{1,2})(?:[/\-.\s,]+(\d{2,4}))?$/i
    );
    if (monFirst) {
      const m = MONTH_NAME_INDEX[monFirst[1].toLowerCase().slice(0, 3)];
      const day = Number(monFirst[2]);
      let y = monFirst[3]
        ? Number(monFirst[3])
        : inferredMonthYear?.year || Number(todayISO().slice(0, 4));
      if (y < 100) y += 2000;
      if (m && day >= 1 && day <= 31) {
        return {
          isoDate: `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
          kind: 'calendar',
        };
      }
    }

    // DD/MM or DD-MM without year (e.g. "01/12", "1-12")
    const dmNoYear = str.match(/^(\d{1,2})[/.\-](\d{1,2})$/);
    if (dmNoYear) {
      const day = Number(dmNoYear[1]);
      const m = Number(dmNoYear[2]);
      const y = inferredMonthYear?.year || Number(todayISO().slice(0, 4));
      if (m >= 1 && m <= 12 && day >= 1 && day <= 31) {
        return {
          isoDate: `${y}-${String(m).padStart(2, '0')}-${String(day).padStart(2, '0')}`,
          kind: 'calendar',
        };
      }
    }

    // Standard full dates: YYYY-MM-DD, DD/MM/YYYY, DD-MMM-YY(YY)
    if (
      /^\d{4}[/\-.]\d{1,2}[/\-.]\d{1,2}/.test(str) ||
      /^\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}$/.test(str) ||
      /^\d{1,2}[/\-.\s][a-zA-Z]{3,}[/\-.\s]\d{2,4}/.test(str)
    ) {
      const iso = normalizeExcelDate(str, '');
      if (iso) return { isoDate: iso, kind: 'calendar' };
    }
  }

  return null;
}

interface DetectedIssueMatrix {
  config: MatrixLayoutConfig;
  dateColumns: { colIndex: number; colLetter: string; isoDate: string }[];
}

function detectIssueMatrixLayout(
  ws: ExcelJS.Worksheet,
  fileName: string,
  overrideMatrix?: MatrixLayoutConfig
): DetectedIssueMatrix | null {
  const inferredMonthYear = inferWorkbookMonthYear(ws, fileName);
  const maxColScan = Math.min(80, Math.max(ws.columnCount || 0, 40));

  interface ParsedColDate {
    colIndex: number;
    colLetter: string;
    isoDate: string;
    kind: 'calendar' | 'dayNumber';
  }

  const extractDateColsAtRow = (
    r: number,
    startCol = 5
  ): {
    cols: ParsedColDate[];
    calendarCount: number;
    dayNumCount: number;
  } => {
    const row = ws.getRow(r);
    const resolvedByCol = new Map<number, ParsedColDate>();

    for (let c = startCol; c <= maxColScan; c += 1) {
      const cell = row.getCell(c);
      const merge = getMergedMasterInfo(cell);
      if (merge.isSlave) continue;

      let parsed = parseMatrixDateCell(cell.value, inferredMonthYear);

      // Handle formula sequence like G5 = F5 + 1 without cached formula result
      if (!parsed && c > startCol) {
        const { formula } = unwrapCellPrimitive(cell.value);
        if (formula) {
          const plusMatch = formula.match(/\$?([A-Z]+)\$?\d+\s*\+\s*(\d+)/i);
          if (plusMatch) {
            const prevColEntry = resolvedByCol.get(c - 1);
            const offsetDays = Number(plusMatch[2]);
            if (prevColEntry && Number.isFinite(offsetDays) && offsetDays >= 1 && offsetDays <= 7) {
              const nextIso = addUtcDaysISO(prevColEntry.isoDate, offsetDays);
              if (nextIso) {
                parsed = { isoDate: nextIso, kind: 'calendar' };
              }
            }
          }
        }
      }

      if (parsed) {
        resolvedByCol.set(c, {
          colIndex: c,
          colLetter: columnNumberToLetter(c),
          isoDate: parsed.isoDate,
          kind: parsed.kind,
        });
      }
    }

    const rawCols = Array.from(resolvedByCol.values()).sort(
      (a, b) => a.colIndex - b.colIndex
    );
    if (rawCols.length === 0) {
      return { cols: [], calendarCount: 0, dayNumCount: 0 };
    }

    // Extract longest strictly increasing contiguous/near-contiguous run so trailing total columns never break detection
    let bestRun: ParsedColDate[] = [];
    let currentRun: ParsedColDate[] = [rawCols[0]];

    for (let i = 1; i < rawCols.length; i += 1) {
      const prev = currentRun[currentRun.length - 1];
      const curr = rawCols[i];
      if (curr.colIndex - prev.colIndex <= 2 && curr.isoDate > prev.isoDate) {
        currentRun.push(curr);
      } else {
        if (currentRun.length > bestRun.length) bestRun = currentRun;
        currentRun = [curr];
      }
    }
    if (currentRun.length > bestRun.length) bestRun = currentRun;

    const calendarCount = bestRun.filter((c) => c.kind === 'calendar').length;
    const dayNumCount = bestRun.filter((c) => c.kind === 'dayNumber').length;
    return { cols: bestRun, calendarCount, dayNumCount };
  };

  let dateRowNumber = overrideMatrix?.dateRowNumber ?? 0;
  let dateColumns: { colIndex: number; colLetter: string; isoDate: string }[] = [];

  if (overrideMatrix) {
    const res = extractDateColsAtRow(
      overrideMatrix.dateRowNumber,
      Math.max(2, overrideMatrix.dateStartCol || 5)
    );
    dateColumns = res.cols.map(({ colIndex, colLetter, isoDate }) => ({
      colIndex,
      colLetter,
      isoDate,
    }));
  } else {
    const maxRowScan = Math.min(25, ws.rowCount || 25);
    let bestScore = 0;
    for (let r = 1; r <= maxRowScan; r += 1) {
      const res = extractDateColsAtRow(r, 5);
      const qualifies = res.calendarCount >= 5 || res.dayNumCount >= 10;
      if (!qualifies) continue;

      const score =
        res.calendarCount * 4 +
        res.dayNumCount * 2 +
        (r === 5 ? 4 : 0);
      if (score > bestScore) {
        bestScore = score;
        dateRowNumber = r;
        dateColumns = res.cols.map(({ colIndex, colLetter, isoDate }) => ({
          colIndex,
          colLetter,
          isoDate,
        }));
      }
    }
  }

  if (!dateRowNumber || dateColumns.length === 0) {
    return null;
  }

  const dateStartCol = dateColumns[0].colIndex;
  const dateEndCol = dateColumns[dateColumns.length - 1].colIndex;

  if (overrideMatrix) {
    return {
      config: {
        dateRowNumber,
        dateStartCol,
        dateEndCol,
        descriptionCol: overrideMatrix.descriptionCol,
        equipmentVehicleCol: overrideMatrix.equipmentVehicleCol,
        equipmentCodeCol: overrideMatrix.equipmentCodeCol,
      },
      dateColumns,
    };
  }

  // Detect Col B (Description), Col C (Equipment No/Vehicle No), Col D (Equipment Code)
  // across header rows 1..20 (including Row 11 headers below summary rows 6..10).
  let descriptionCol: number | null = dateStartCol > 2 ? 2 : null;
  let equipmentVehicleCol: number | null = dateStartCol > 3 ? 3 : null;
  let equipmentCodeCol: number | null = dateStartCol > 4 ? 4 : null;

  let foundDescByHeader = false;
  let foundEqVehByHeader = false;
  let foundEqCodeByHeader = false;

  const headerScanStart = 1;
  const headerScanEnd = Math.min(ws.rowCount || 20, Math.max(dateRowNumber + 10, 20));

  for (let r = headerScanStart; r <= headerScanEnd; r += 1) {
    const row = ws.getRow(r);
    for (let c = 1; c < dateStartCol; c += 1) {
      const clean = normHeader(cellToString(row.getCell(c).value));
      if (!clean) continue;

      if (
        !foundEqCodeByHeader &&
        (clean === 'equipment code' ||
          clean === 'eqpt code' ||
          clean === 'eq code' ||
          clean.includes('equipment code'))
      ) {
        equipmentCodeCol = c;
        foundEqCodeByHeader = true;
        continue;
      }

      if (
        !foundEqVehByHeader &&
        !clean.includes('code') &&
        (clean === 'equipment no vehicle no' ||
          clean === 'equipment no/vehicle no' ||
          clean === 'equipment vehicle' ||
          clean.includes('equipment no') ||
          clean.includes('vehicle no'))
      ) {
        equipmentVehicleCol = c;
        foundEqVehByHeader = true;
        continue;
      }

      if (
        !foundDescByHeader &&
        (clean === 'description' ||
          clean === 'particulars' ||
          clean === 'equipment description' ||
          clean === 'desc')
      ) {
        descriptionCol = c;
        foundDescByHeader = true;
      }
    }
  }

  // Safeguard Requirement 10: never let equipmentCodeCol equal equipmentVehicleCol
  if (equipmentCodeCol && equipmentCodeCol === equipmentVehicleCol) {
    equipmentCodeCol = dateStartCol > 4 && equipmentVehicleCol !== 4 ? 4 : null;
  }

  return {
    config: {
      dateRowNumber,
      dateStartCol,
      dateEndCol,
      descriptionCol,
      equipmentVehicleCol,
      equipmentCodeCol,
    },
    dateColumns,
  };
}

const MATRIX_IGNORED_ROW_PATTERNS: RegExp[] = [
  /\bopening\s*(?:balance|stock|qty)?\b/i,
  /\breceipts?\b/i,
  /\badditions?\b/i,
  /\btotal\s*consumption\b/i,
  /\btotal\s*issues?\b/i,
  /\btotal\s*diesel\b/i,
  /\bclosing\s*(?:balance|stock|qty)?\b/i,
  /\bsub\s*[-]?\s*totals?\b/i,
  /\bgrand\s*totals?\b/i,
  /\bpage\s*totals?\b/i,
  /\bnet\s*(?:total|balance)\b/i,
  /\bcredit\s*notes?\b/i,
  /\bbalance\s*[cb]\/f\b/i,
  /\bcarry\s*forward\b/i,
  /\bbrought\s*forward\b/i,
];

function isMatrixSummaryText(text: string): boolean {
  const clean = text.trim();
  if (!clean) return false;
  if (/^(?:total|totals|sub\s*total|issue|issues|diesel issue|balance)$/i.test(clean)) {
    return true;
  }
  return MATRIX_IGNORED_ROW_PATTERNS.some((re) => re.test(clean));
}

function isMatrixSubHeaderRow(
  colA: string,
  desc: string,
  eqVeh: string,
  eqCode: string,
  extraMeta?: string
): boolean {
  const joined = [colA, desc, eqVeh, eqCode, extraMeta || '']
    .map((s) => normHeader(s))
    .filter(Boolean);
  if (joined.length === 0) return false;
  const headerMatches = joined.filter(
    (s) =>
      s === 'description' ||
      s === 'particulars' ||
      s === 'equipment description' ||
      s === 'sl no' ||
      s === 'sl' ||
      s === 'sr no' ||
      s === 's no' ||
      s === 'equipment no vehicle no' ||
      s === 'equipment vehicle' ||
      s === 'equipment no' ||
      s === 'vehicle no' ||
      s === 'equipment code' ||
      s === 'eqpt code' ||
      s === 'unit' ||
      s === 'uom' ||
      s.includes('equipment no') ||
      s.includes('equipment code')
  );
  return headerMatches.length >= 2 || joined.some((s) => s === 'equipment no vehicle no');
}

function parseIssueMatrixCellValue(raw: ExcelJS.CellValue): {
  kind: 'empty' | 'valid' | 'invalid';
  qty?: number;
  rawText?: string;
} {
  const { value } = unwrapCellPrimitive(raw);
  if (value === null || value === undefined) return { kind: 'empty' };
  if (typeof value === 'number') {
    if (!Number.isFinite(value) || value === 0) return { kind: 'empty' };
    if (value < 0) return { kind: 'invalid', rawText: String(value) };
    return { kind: 'valid', qty: roundQty(value) };
  }
  const str = String(value).trim();
  if (!str || /^[-—–]+$/.test(str) || /^(?:nil|na|n\/a|0+(?:\.0+)?)$/i.test(str)) {
    return { kind: 'empty' };
  }
  const num = cellToNumber(raw);
  if (num === null) {
    return { kind: 'invalid', rawText: str };
  }
  if (num === 0) return { kind: 'empty' };
  if (num < 0) return { kind: 'invalid', rawText: str };
  return { kind: 'valid', qty: roundQty(num) };
}

function parseIssueMatrixRows(
  ws: ExcelJS.Worksheet,
  matrix: DetectedIssueMatrix,
  actor: { uid: string; email: string },
  existingMapByEq: Map<string, EquipmentVehicleMapping>,
  existingMapByVeh: Map<string, EquipmentVehicleMapping>
): {
  issues: DieselIssue[];
  discoveredMappings: EquipmentVehicleMapping[];
  previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[];
  validationErrors: SheetValidationIssue[];
  totalCandidateRows: number;
  summary: MatrixSummaryInfo;
} {
  const issues: DieselIssue[] = [];
  const discoveredMappings: EquipmentVehicleMapping[] = [];
  const previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[] = [];
  const validationErrors: SheetValidationIssue[] = [];
  const categoriesDetected: string[] = [];
  const categorySet = new Set<string>();

  let currentCategory = '';
  let ignoredRowsCount = 0;
  let totalCandidateRows = 0;
  let totalQuantity = 0;

  const {
    dateRowNumber,
    descriptionCol,
    equipmentVehicleCol,
    equipmentCodeCol,
  } = matrix.config;

  for (let r = dateRowNumber + 1; r <= ws.rowCount; r += 1) {
    const row = ws.getRow(r);
    const colA = cellToString(row.getCell(1).value);
    const desc = descriptionCol
      ? cellToString(getEffectiveRowCellValue(row, descriptionCol))
      : '';
    const eqVehRaw = equipmentVehicleCol
      ? cellToString(getEffectiveRowCellValue(row, equipmentVehicleCol))
      : '';
    const eqCode = equipmentCodeCol
      ? cellToString(getEffectiveRowCellValue(row, equipmentCodeCol)).slice(
          0,
          SCHEMA_LIMITS.CODE_MAX
        )
      : '';
    const colE =
      matrix.config.dateStartCol > 5
        ? cellToString(getEffectiveRowCellValue(row, 5))
        : '';

    // Skip sub-header row (e.g. Row 11 table headers below Row 5 date row)
    if (isMatrixSubHeaderRow(colA, desc, eqVehRaw, eqCode, colE)) {
      ignoredRowsCount += 1;
      continue;
    }

    const dailyValues: { colIndex: number; colLetter: string; isoDate: string; qty: number }[] = [];
    const invalidDailyCells: { colLetter: string; isoDate: string; rawText: string }[] = [];

    for (const dCol of matrix.dateColumns) {
      const cell = row.getCell(dCol.colIndex);
      const merge = getMergedMasterInfo(cell);
      // Merged banner across metadata cols (e.g. A10:AL10 section heading) is never a daily quantity
      if (merge.isSlave && merge.masterCol < matrix.config.dateStartCol) {
        continue;
      }

      const parsed = parseIssueMatrixCellValue(cell.value);
      if (parsed.kind === 'valid' && parsed.qty !== undefined) {
        dailyValues.push({
          colIndex: dCol.colIndex,
          colLetter: dCol.colLetter,
          isoDate: dCol.isoDate,
          qty: parsed.qty,
        });
      } else if (parsed.kind === 'invalid' && parsed.rawText) {
        invalidDailyCells.push({
          colLetter: dCol.colLetter,
          isoDate: dCol.isoDate,
          rawText: parsed.rawText,
        });
      }
    }

    const rowHasAnyMeta = Boolean(colA || desc || eqVehRaw || eqCode);
    if (!rowHasAnyMeta && dailyValues.length === 0 && invalidDailyCells.length === 0) {
      continue;
    }

    // Ignore non-issue ledger rows, totals, subtotals, closing/opening balance rows
    if (
      isMatrixSummaryText(colA) ||
      isMatrixSummaryText(desc) ||
      isMatrixSummaryText(eqVehRaw) ||
      isMatrixSummaryText(eqCode) ||
      isMatrixSummaryText(colE)
    ) {
      ignoredRowsCount += 1;
      continue;
    }

    // Section heading detection: row with heading text and no Col C equipment & no daily quantities
    if (
      dailyValues.length === 0 &&
      invalidDailyCells.length === 0 &&
      !eqCode &&
      (!eqVehRaw || eqVehRaw === desc || eqVehRaw === colA)
    ) {
      const heading = (desc || colA || eqVehRaw).trim();
      if (heading && !/^\d+$/.test(heading)) {
        currentCategory = heading;
        if (!categorySet.has(heading)) {
          categorySet.add(heading);
          categoriesDetected.push(heading);
        }
      }
      ignoredRowsCount += 1;
      continue;
    }

    totalCandidateRows += 1;

    if (!eqVehRaw) {
      if (dailyValues.length > 0) {
        validationErrors.push({
          rowNumber: r,
          severity: 'error',
          message: `Row ${r}: Missing Equipment/Vehicle identifier in Column ${columnNumberToLetter(equipmentVehicleCol || 3)}.`,
        });
      } else {
        ignoredRowsCount += 1;
      }
      continue;
    }

    for (const inv of invalidDailyCells) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}, Col ${inv.colLetter} (${inv.isoDate}): Invalid quantity "${inv.rawText}".`,
      });
    }

    if (dailyValues.length === 0) {
      ignoredRowsCount += 1;
      continue;
    }

    const split = splitCombinedEqVeh(eqVehRaw);
    let eq = split.equipmentNumber;
    let veh = split.vehicleNumber;

    let matchedMap: EquipmentVehicleMapping | undefined;
    if (eq) matchedMap = existingMapByEq.get(normalizeCodeKey(eq));
    if (!matchedMap && veh) matchedMap = existingMapByVeh.get(normalizeCodeKey(veh));

    if (!eq && matchedMap) eq = matchedMap.equipmentNumber;
    if (!veh && matchedMap) veh = matchedMap.vehicleNumber;

    if (eq && veh && !matchedMap) {
      const eqK = normalizeCodeKey(eq);
      const vehK = normalizeCodeKey(veh);
      if (!existingMapByEq.has(eqK) && !existingMapByVeh.has(vehK)) {
        matchedMap = {
          id: generateId('tmp_eqv'),
          equipmentNumber: eq.slice(0, SCHEMA_LIMITS.CODE_MAX),
          vehicleNumber: veh.slice(0, SCHEMA_LIMITS.CODE_MAX),
          equipmentKey: eqK,
          vehicleKey: vehK,
          description: desc.slice(0, SCHEMA_LIMITS.SHORT_DESC_MAX),
          ownerUid: actor.uid,
          createdBy: actor.uid,
        };
        existingMapByEq.set(eqK, matchedMap);
        existingMapByVeh.set(vehK, matchedMap);
        discoveredMappings.push(matchedMap);
      }
    }

    const eqSafe = eq.slice(0, SCHEMA_LIMITS.CODE_MAX);
    const vehSafe = veh.slice(0, SCHEMA_LIMITS.CODE_MAX);
    const descSafe = desc.slice(0, SCHEMA_LIMITS.SHORT_DESC_MAX);
    const remarksText = [
      currentCategory,
      descSafe,
      eqCode ? `Code: ${eqCode}` : '',
    ]
      .filter(Boolean)
      .join(' · ')
      .slice(0, SCHEMA_LIMITS.REMARKS_MAX);

    for (const d of dailyValues) {
      totalQuantity = roundQty(totalQuantity + d.qty);
      issues.push({
        id: generateId('tmp_di'),
        transactionDate: d.isoDate,
        mappingId: matchedMap?.id || `tmp_asset_${generateId('map')}`,
        equipmentNumber: eqSafe,
        vehicleNumber: vehSafe,
        equipmentCode: eqCode || undefined,
        category: currentCategory || undefined,
        assetDescription: descSafe || undefined,
        quantity: d.qty,
        balanceAfter: 0,
        meterReading: '',
        remarks: remarksText,
        entryLabel: 'Issue',
        sourceRowNumber: r,
        ownerUid: actor.uid,
        issuedByUid: actor.uid,
        issuedByEmail: actor.email,
      });

      if (previewRows.length < 25) {
        previewRows.push({
          sourceRowNumber: r,
          values: {
            date: d.isoDate,
            category: currentCategory || '—',
            description: descSafe || '—',
            equipment: eqSafe,
            vehicle: vehSafe || '—',
            equipmentCode: eqCode || '—',
            quantity: d.qty,
          },
        });
      }
    }
  }

  const startDate = matrix.dateColumns[0]?.isoDate || '';
  const endDate = matrix.dateColumns[matrix.dateColumns.length - 1]?.isoDate || '';
  const dateRangeLabel = `${columnNumberToLetter(matrix.config.dateStartCol)}:${columnNumberToLetter(matrix.config.dateEndCol)}`;

  return {
    issues,
    discoveredMappings,
    previewRows,
    validationErrors,
    totalCandidateRows,
    summary: {
      dateRowNumber: matrix.config.dateRowNumber,
      dateRangeLabel,
      dateColumnsCount: matrix.dateColumns.length,
      startDate,
      endDate,
      equipmentVehicleColLetter: columnNumberToLetter(equipmentVehicleCol || 3),
      equipmentCodeColLetter: equipmentCodeCol ? columnNumberToLetter(equipmentCodeCol) : '—',
      descriptionColLetter: descriptionCol ? columnNumberToLetter(descriptionCol) : '—',
      categoriesDetected,
      ignoredRowsCount,
      totalQuantity,
    },
  };
}

function parseCreditNoteWorksheetRows(
  ws: ExcelJS.Worksheet,
  headerRowNumber: number,
  cols: Record<string, number | null>,
  receipts: DieselStockEntry[],
  sheetFormulas: { cell: string; formula: string; result?: string | number }[],
  allWorkbookFormulas: { sheet: string; formula: string }[]
): {
  creditNotes: DieselCreditNoteRecord[];
  previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[];
  validationErrors: SheetValidationIssue[];
  totalCandidateRows: number;
  hasAmbiguousPositiveCn: boolean;
} {
  const creditNotes: DieselCreditNoteRecord[] = [];
  const previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[] = [];
  const validationErrors: SheetValidationIssue[] = [];
  let totalCandidateRows = 0;
  let hasAmbiguousPositiveCn = false;

  for (let r = headerRowNumber + 1; r <= ws.rowCount; r += 1) {
    const row = ws.getRow(r);
    const allText = getRowTexts(row, ws.columnCount);
    if (allText.every((t) => !t)) continue;
    if (isSummaryRowText(allText)) continue;

    totalCandidateRows += 1;

    if (!cols.quantity && !cols.amount) {
      continue;
    }

    const qtyCell = cols.quantity ? row.getCell(cols.quantity) : null;
    const rawQty = qtyCell ? cellToNumber(qtyCell.value) : null;
    const rawAmount = cols.amount ? cellToNumber(row.getCell(cols.amount).value) : null;

    if ((rawQty === null || rawQty === 0) && (rawAmount === null || rawAmount === 0)) {
      if (allText.some(Boolean)) {
        validationErrors.push({
          rowNumber: r,
          severity: 'error',
          message: `Row ${r}: Credit Note row has no numeric Quantity or Amount.`,
        });
      }
      continue;
    }

    if (!cols.date) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Credit Note Date column is not mapped.`,
      });
      continue;
    }

    const rawDateStr = cellToString(row.getCell(cols.date).value);
    const txDate = normalizeExcelDate(row.getCell(cols.date).value, '');
    if (!txDate) {
      validationErrors.push({
        rowNumber: r,
        severity: 'error',
        message: `Row ${r}: Missing or invalid Credit Note Date${rawDateStr ? ` ("${rawDateStr}")` : ''}.`,
      });
      continue;
    }

    const creditNoteNumber = cols.cnNumber
      ? cellToString(row.getCell(cols.cnNumber).value).slice(0, 60)
      : '';
    const linkedReceiptRef = cols.receiptRef
      ? cellToString(row.getCell(cols.receiptRef).value).slice(0, 60)
      : '';
    const supplier = cols.supplier
      ? cellToString(row.getCell(cols.supplier).value).slice(0, 120)
      : '';
    const typeText = cols.effectType ? cellToString(row.getCell(cols.effectType).value) : '';
    const remarks = cols.remarks
      ? cellToString(row.getCell(cols.remarks).value).slice(0, SCHEMA_LIMITS.REMARKS_MAX)
      : '';

    const formulaInfo = qtyCell ? unwrapCellPrimitive(qtyCell.value).formula : undefined;
    const qtyVal = rawQty ?? 0;

    const effect =
      qtyVal === 0
        ? 'neutral'
        : inferCreditNoteEffect(
            qtyVal,
            `${typeText} ${remarks}`,
            formulaInfo,
            sheetFormulas,
            allWorkbookFormulas
          );

    if (qtyVal > 0 && effect === 'neutral') {
      hasAmbiguousPositiveCn = true;
    }

    const absQty = roundQty(Math.abs(qtyVal));
    const signedQuantity =
      effect === 'deduction' ? -absQty : effect === 'addition' ? absQty : 0;

    const refNorm = linkedReceiptRef ? linkedReceiptRef.trim().toUpperCase() : '';
    let matchedReceipt: DieselStockEntry | undefined;
    if (refNorm) {
      matchedReceipt = receipts.find(
        (rec) =>
          (rec.invoiceNumber && rec.invoiceNumber.trim().toUpperCase() === refNorm) ||
          (rec.supplierOrRef && rec.supplierOrRef.trim().toUpperCase().includes(refNorm))
      );
    }

    const matchStatus = !refNorm
      ? 'missing_reference'
      : matchedReceipt
        ? 'matched'
        : 'unmatched';

    if (matchStatus === 'unmatched') {
      validationErrors.push({
        rowNumber: r,
        severity: 'warning',
        message: `Row ${r}: Linked receipt "${linkedReceiptRef}" was not found in RECEIPT.`,
      });
    }

    creditNotes.push({
      id: generateId('tmp_cn'),
      transactionDate: txDate,
      creditNoteNumber,
      linkedReceiptRef,
      supplier,
      quantity: absQty,
      amount: rawAmount ?? undefined,
      effect,
      signedQuantity,
      formulaText: formulaInfo,
      matchedReceiptId: matchedReceipt?.id,
      matchStatus,
      remarks,
      sourceRowNumber: r,
    });

    if (previewRows.length < 8) {
      previewRows.push({
        sourceRowNumber: r,
        values: {
          date: txDate,
          cnNumber: creditNoteNumber || '—',
          receiptRef: linkedReceiptRef || '—',
          quantity: signedQuantity,
          effect,
        },
      });
    }
  }

  return {
    creditNotes,
    previewRows,
    validationErrors,
    totalCandidateRows,
    hasAmbiguousPositiveCn,
  };
}

function buildSheetInspection(
  workbook: ExcelJS.Workbook,
  sheetKey: CanonicalSheetKey,
  canonicalName: 'RECEIPT' | 'ISSUE' | 'CREDIT NOTE',
  config: SheetMappingConfig,
  isSheetUncertain: boolean,
  confidenceByField: Record<string, ColumnMatchConfidence>,
  detectedHeaderRowNumber: number | null,
  formulasFound: { cell: string; formula: string; result?: string | number }[],
  parsedResult: {
    validRowCount: number;
    totalCandidateRows: number;
    sheetTotalQuantity: number;
    matrixSummary?: MatrixSummaryInfo;
    previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[];
    validationErrors: SheetValidationIssue[];
  }
): SheetMappingInspection {
  const ws = config.sheetName ? workbook.getWorksheet(config.sheetName) : undefined;
  const detectedFormat: SheetFormatMode = config.format || 'table';
  const availableColumns = ws
    ? extractAvailableColumns(ws, Math.max(1, config.headerRowNumber))
    : [];

  const detectedColumnLabels: Record<string, string> = {};
  if (detectedFormat === 'matrix' && config.matrixConfig) {
    if (config.matrixConfig.equipmentVehicleCol) {
      detectedColumnLabels.combinedEqVeh = `Col ${columnNumberToLetter(config.matrixConfig.equipmentVehicleCol)}`;
    }
    if (config.matrixConfig.descriptionCol) {
      detectedColumnLabels.remarks = `Col ${columnNumberToLetter(config.matrixConfig.descriptionCol)}`;
    }
  } else {
    for (const [field, colIdx] of Object.entries(config.cols)) {
      if (!colIdx || !ws) continue;
      const raw = cellToString(ws.getRow(config.headerRowNumber).getCell(colIdx).value);
      detectedColumnLabels[field] =
        raw || `Column ${columnNumberToLetter(colIdx)}`;
    }
  }

  const missingRequiredFields =
    !ws || detectedFormat === 'matrix'
      ? []
      : computeMissingRequiredFields(sheetKey, config.cols);

  const hasLowConfidenceRequired =
    ws && detectedFormat !== 'matrix'
      ? SHEET_FIELD_DEFINITIONS[sheetKey].some((def) => {
          if (!def.required) return false;
          const mappedCol = config.cols[def.key];
          if (!mappedCol) return false;
          const conf = confidenceByField[def.key];
          return conf === 'missing';
        })
      : false;

  const isUncertain =
    Boolean(ws) &&
    (isSheetUncertain ||
      missingRequiredFields.length > 0 ||
      hasLowConfidenceRequired);

  return {
    canonicalName,
    sheetKey,
    detectedFormat,
    matrixSummary: parsedResult.matrixSummary,
    matchedSheetName: ws ? ws.name : null,
    isSheetUncertain,
    headerRowNumber: config.headerRowNumber,
    detectedHeaderRowNumber,
    availableColumns,
    fieldMappings: { ...config.cols },
    detectedColumnLabels,
    confidenceByField: { ...confidenceByField },
    missingRequiredFields,
    isUncertain,
    totalCandidateRows: parsedResult.totalCandidateRows,
    validRowCount: parsedResult.validRowCount,
    sheetTotalQuantity: parsedResult.sheetTotalQuantity,
    previewRows: parsedResult.previewRows,
    validationErrors: parsedResult.validationErrors,
    formulasFound,
  };
}

export async function inspectDieselWorkbook(
  arrayBuffer: ArrayBuffer,
  fileName: string,
  rememberedMappings?: SessionRememberedMapping,
  overrideConfig?: Partial<UniversalWorkbookMappingConfig>,
  existingMappings: EquipmentVehicleMapping[] = []
): Promise<WorkbookInspectionPreview> {
  const sourceBuffer = arrayBuffer.slice(0);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(sourceBuffer);

  const worksheetNames = workbook.worksheets.map((ws) => ws.name);
  const worksheetRowCounts: Record<string, number> = {};
  const allWorkbookFormulas: { sheet: string; formula: string }[] = [];
  const sheetFormulasMap = new Map<
    string,
    { cell: string; formula: string; result?: string | number }[]
  >();

  for (const ws of workbook.worksheets) {
    worksheetRowCounts[ws.name] = ws.rowCount;
    const fList = collectSheetFormulas(ws);
    sheetFormulasMap.set(ws.name, fList);
    for (const f of fList) {
      allWorkbookFormulas.push({ sheet: ws.name, formula: f.formula });
    }
  }

  const canonicalKeys: CanonicalSheetKey[] = ['receipt', 'issue', 'creditNote'];
  const assignedSheetMap: Record<CanonicalSheetKey, ExcelJS.Worksheet | null> = {
    receipt: null,
    issue: null,
    creditNote: null,
  };
  const sheetUncertainMap: Record<CanonicalSheetKey, boolean> = {
    receipt: false,
    issue: false,
    creditNote: false,
  };
  const usedWorksheets = new Set<string>();

  // Step 1: Explicit override or keyword/remembered worksheet assignment
  for (const key of canonicalKeys) {
    const ov = overrideConfig?.[key];
    if (ov !== undefined) {
      const ws = ov.sheetName ? workbook.getWorksheet(ov.sheetName) || null : null;
      assignedSheetMap[key] = ws;
      if (ws) usedWorksheets.add(ws.name);
      continue;
    }
    const matched = matchWorksheetByCanonical(
      workbook.worksheets.filter((w) => !usedWorksheets.has(w.name)),
      key,
      rememberedMappings
    );
    assignedSheetMap[key] = matched.ws;
    sheetUncertainMap[key] = matched.uncertain;
    if (matched.ws) usedWorksheets.add(matched.ws.name);
  }

  // Step 2: Detect any Diesel Matrix worksheet for ISSUE first so receipt/CN never steal it
  if (overrideConfig?.issue === undefined && !assignedSheetMap.issue) {
    const remainingForMatrix = workbook.worksheets.filter((w) => !usedWorksheets.has(w.name));
    for (const ws of remainingForMatrix) {
      if (detectIssueMatrixLayout(ws, fileName)) {
        assignedSheetMap.issue = ws;
        sheetUncertainMap.issue = false;
        usedWorksheets.add(ws.name);
        break;
      }
    }
  }

  // Step 2b: Content-based assignment for any remaining unallocated non-standard sheet names
  for (const key of canonicalKeys) {
    if (overrideConfig?.[key] !== undefined || assignedSheetMap[key]) continue;
    const remaining = workbook.worksheets.filter((w) => !usedWorksheets.has(w.name));
    if (remaining.length === 0) continue;

    let bestWs: ExcelJS.Worksheet | null = null;
    let bestScore = 0;
    for (const ws of remaining) {
      if (key === 'issue' && detectIssueMatrixLayout(ws, fileName)) {
        bestWs = ws;
        bestScore = 999;
        break;
      }
      const det = detectHeaderRowAndColumns(ws, key, rememberedMappings);
      const matchedFieldCount = Object.keys(det.cols).length;
      if (matchedFieldCount >= 2 && det.score >= 8 && det.score > bestScore) {
        bestScore = det.score;
        bestWs = ws;
      }
    }
    if (bestWs) {
      assignedSheetMap[key] = bestWs;
      sheetUncertainMap[key] = bestScore < 999;
      usedWorksheets.add(bestWs.name);
    }
  }

  const detectedIssueMatrix = assignedSheetMap.issue
    ? overrideConfig?.issue?.format === 'table'
      ? null
      : detectIssueMatrixLayout(
          assignedSheetMap.issue,
          fileName,
          overrideConfig?.issue?.matrixConfig
        )
    : null;

  const buildConfigAndConfidence = (
    key: CanonicalSheetKey
  ): {
    config: SheetMappingConfig;
    confidenceByField: Record<string, ColumnMatchConfidence>;
    detectedHeaderRowNumber: number | null;
  } => {
    const ws = assignedSheetMap[key];
    const ov = overrideConfig?.[key];
    if (!ws) {
      return {
        config: { sheetName: null, headerRowNumber: 1, cols: {}, format: 'table' },
        confidenceByField: {},
        detectedHeaderRowNumber: null,
      };
    }

    if (key === 'issue' && detectedIssueMatrix) {
      return {
        config: {
          sheetName: ws.name,
          headerRowNumber: detectedIssueMatrix.config.dateRowNumber,
          cols: {},
          format: 'matrix',
          matrixConfig: detectedIssueMatrix.config,
        },
        confidenceByField: {
          date: 'exact',
          quantity: 'exact',
          combinedEqVeh: 'exact',
        },
        detectedHeaderRowNumber: detectedIssueMatrix.config.dateRowNumber,
      };
    }

    const autoDet = detectHeaderRowAndColumns(ws, key, rememberedMappings);
    if (ov) {
      const headerRow = Math.max(1, Math.min(ws.rowCount || 1, ov.headerRowNumber || autoDet.headerRowNumber));
      const rowAuto = detectColumnsAtRow(ws, headerRow, key, rememberedMappings);
      const mergedCols: Record<string, number | null> = {};
      const confidence: Record<string, ColumnMatchConfidence> = {};

      for (const def of SHEET_FIELD_DEFINITIONS[key]) {
        if (Object.prototype.hasOwnProperty.call(ov.cols, def.key)) {
          const val = ov.cols[def.key];
          mergedCols[def.key] = val ?? null;
          confidence[def.key] = val ? 'manual' : 'missing';
        } else {
          mergedCols[def.key] = rowAuto.cols[def.key] ?? null;
          confidence[def.key] = rowAuto.cols[def.key]
            ? rowAuto.confidenceByField[def.key]
            : 'missing';
        }
      }

      return {
        config: { sheetName: ws.name, headerRowNumber: headerRow, cols: mergedCols, format: 'table' },
        confidenceByField: confidence,
        detectedHeaderRowNumber: autoDet.headerRowNumber,
      };
    }

    const cols: Record<string, number | null> = {};
    const confidence: Record<string, ColumnMatchConfidence> = {};
    for (const def of SHEET_FIELD_DEFINITIONS[key]) {
      cols[def.key] = autoDet.cols[def.key] ?? null;
      confidence[def.key] = autoDet.cols[def.key]
        ? autoDet.confidenceByField[def.key]
        : 'missing';
    }

    return {
      config: {
        sheetName: ws.name,
        headerRowNumber: autoDet.headerRowNumber,
        cols,
        format: 'table',
      },
      confidenceByField: confidence,
      detectedHeaderRowNumber: autoDet.headerRowNumber,
    };
  };

  const rCfg = buildConfigAndConfidence('receipt');
  const iCfg = buildConfigAndConfidence('issue');
  const cCfg = buildConfigAndConfidence('creditNote');

  const dummyActor = { uid: 'preview', email: '' };
  const eqMap = new Map<string, EquipmentVehicleMapping>();
  const vehMap = new Map<string, EquipmentVehicleMapping>();
  for (const m of existingMappings) {
    if (m.equipmentNumber) eqMap.set(normalizeCodeKey(m.equipmentNumber), m);
    if (m.vehicleNumber) vehMap.set(normalizeCodeKey(m.vehicleNumber), m);
  }

  const rParsed = assignedSheetMap.receipt
    ? parseReceiptWorksheetRows(
        assignedSheetMap.receipt,
        rCfg.config.headerRowNumber,
        rCfg.config.cols,
        dummyActor
      )
    : { receipts: [], previewRows: [], validationErrors: [], totalCandidateRows: 0 };

  let issueMatrixSummary: MatrixSummaryInfo | undefined;
  const iParsed = assignedSheetMap.issue
    ? detectedIssueMatrix
      ? (() => {
          const mat = parseIssueMatrixRows(
            assignedSheetMap.issue!,
            detectedIssueMatrix,
            dummyActor,
            eqMap,
            vehMap
          );
          issueMatrixSummary = mat.summary;
          return mat;
        })()
      : parseIssueWorksheetRows(
          assignedSheetMap.issue,
          iCfg.config.headerRowNumber,
          iCfg.config.cols,
          dummyActor,
          eqMap,
          vehMap
        )
    : {
        issues: [],
        discoveredMappings: [],
        previewRows: [],
        validationErrors: [],
        totalCandidateRows: 0,
      };

  const cnFormulas = assignedSheetMap.creditNote
    ? sheetFormulasMap.get(assignedSheetMap.creditNote.name) || []
    : [];
  const cParsed = assignedSheetMap.creditNote
    ? parseCreditNoteWorksheetRows(
        assignedSheetMap.creditNote,
        cCfg.config.headerRowNumber,
        cCfg.config.cols,
        rParsed.receipts,
        cnFormulas,
        allWorkbookFormulas
      )
    : {
        creditNotes: [],
        previewRows: [],
        validationErrors: [],
        totalCandidateRows: 0,
        hasAmbiguousPositiveCn: false,
      };

  const receiptTotalQty = roundQty(
    rParsed.receipts.reduce((s, r) => s + Number(r.quantity || 0), 0)
  );
  const issueTotalQty = roundQty(
    iParsed.issues.reduce((s, i) => s + Number(i.quantity || 0), 0)
  );
  const cnTotalQty = roundQty(
    cParsed.creditNotes.reduce((s, c) => s + Number(c.signedQuantity || 0), 0)
  );

  const previewReconcile = recomputeWorkbookReconciliation(
    rParsed.receipts,
    iParsed.issues,
    cParsed.creditNotes,
    'preview'
  );

  const receiptInspection = buildSheetInspection(
    workbook,
    'receipt',
    'RECEIPT',
    rCfg.config,
    sheetUncertainMap.receipt,
    rCfg.confidenceByField,
    rCfg.detectedHeaderRowNumber,
    assignedSheetMap.receipt
      ? sheetFormulasMap.get(assignedSheetMap.receipt.name) || []
      : [],
    {
      validRowCount: rParsed.receipts.length,
      totalCandidateRows: rParsed.totalCandidateRows,
      sheetTotalQuantity: receiptTotalQty,
      previewRows: rParsed.previewRows,
      validationErrors: rParsed.validationErrors,
    }
  );

  const issueInspection = buildSheetInspection(
    workbook,
    'issue',
    'ISSUE',
    iCfg.config,
    sheetUncertainMap.issue,
    iCfg.confidenceByField,
    iCfg.detectedHeaderRowNumber,
    assignedSheetMap.issue
      ? sheetFormulasMap.get(assignedSheetMap.issue.name) || []
      : [],
    {
      validRowCount: iParsed.issues.length,
      totalCandidateRows: iParsed.totalCandidateRows,
      sheetTotalQuantity: issueTotalQty,
      matrixSummary: issueMatrixSummary,
      previewRows: iParsed.previewRows,
      validationErrors: iParsed.validationErrors,
    }
  );

  const creditNoteInspection = buildSheetInspection(
    workbook,
    'creditNote',
    'CREDIT NOTE',
    cCfg.config,
    sheetUncertainMap.creditNote,
    cCfg.confidenceByField,
    cCfg.detectedHeaderRowNumber,
    cnFormulas,
    {
      validRowCount: cParsed.creditNotes.length,
      totalCandidateRows: cParsed.totalCandidateRows,
      sheetTotalQuantity: cnTotalQty,
      previewRows: cParsed.previewRows,
      validationErrors: cParsed.validationErrors,
    }
  );

  const noSheetsMatched =
    !receiptInspection.matchedSheetName &&
    !issueInspection.matchedSheetName &&
    !creditNoteInspection.matchedSheetName;

  const hasUncertainty =
    noSheetsMatched ||
    receiptInspection.isUncertain ||
    issueInspection.isUncertain ||
    creditNoteInspection.isUncertain;

  const totalValidationErrors =
    receiptInspection.validationErrors.filter((v) => v.severity === 'error').length +
    issueInspection.validationErrors.filter((v) => v.severity === 'error').length +
    creditNoteInspection.validationErrors.filter((v) => v.severity === 'error').length;

  const totalValidRows =
    receiptInspection.validRowCount +
    issueInspection.validRowCount +
    creditNoteInspection.validRowCount;

  return {
    fileName,
    sourceBuffer,
    worksheetNames,
    worksheetRowCounts,
    sheets: {
      receipt: receiptInspection,
      issue: issueInspection,
      creditNote: creditNoteInspection,
    },
    mappingConfig: {
      receipt: rCfg.config,
      issue: iCfg.config,
      creditNote: cCfg.config,
    },
    workbookFormat: issueInspection.detectedFormat,
    detectedFormatLabel:
      issueInspection.detectedFormat === 'matrix'
        ? 'Diesel Matrix Format'
        : 'Transaction Table Format',
    summaryTotals: previewReconcile.summary,
    hasUncertainty,
    totalValidationErrors,
    totalValidRows,
  };
}

export async function reInspectWithManualMapping(
  sourceBuffer: ArrayBuffer,
  fileName: string,
  manualConfig: UniversalWorkbookMappingConfig,
  existingMappings: EquipmentVehicleMapping[] = []
): Promise<WorkbookInspectionPreview> {
  return inspectDieselWorkbook(
    sourceBuffer,
    fileName,
    undefined,
    manualConfig,
    existingMappings
  );
}

export function extractSessionRememberedMapping(
  prev: SessionRememberedMapping,
  preview: WorkbookInspectionPreview
): SessionRememberedMapping {
  const next: SessionRememberedMapping = {
    receipt: {
      preferredSheetNames: [...prev.receipt.preferredSheetNames],
      headerToField: { ...prev.receipt.headerToField },
    },
    issue: {
      preferredSheetNames: [...prev.issue.preferredSheetNames],
      headerToField: { ...prev.issue.headerToField },
    },
    creditNote: {
      preferredSheetNames: [...prev.creditNote.preferredSheetNames],
      headerToField: { ...prev.creditNote.headerToField },
    },
  };

  (['receipt', 'issue', 'creditNote'] as CanonicalSheetKey[]).forEach((key) => {
    const sheetInfo = preview.sheets[key];
    if (!sheetInfo.matchedSheetName || sheetInfo.missingRequiredFields.length > 0) {
      return;
    }

    const cleanSheet = sheetInfo.matchedSheetName.trim();
    if (
      cleanSheet &&
      !next[key].preferredSheetNames.some(
        (s) => normHeader(s) === normHeader(cleanSheet)
      )
    ) {
      next[key].preferredSheetNames.unshift(cleanSheet);
    }

    for (const [fieldKey, colIdx] of Object.entries(sheetInfo.fieldMappings)) {
      if (!colIdx) continue;
      const colOpt = sheetInfo.availableColumns.find((c) => c.colIndex === colIdx);
      if (!colOpt || colOpt.headerText.startsWith('(Column ')) continue;
      const normalizedColHeader = normHeader(colOpt.headerText);
      if (normalizedColHeader) {
        next[key].headerToField[normalizedColHeader] = fieldKey;
      }
    }
  });

  return next;
}

export interface ParsedDieselWorkbookResult {
  session: DieselWorkbookSession;
  ledger: DieselLedger;
  receipts: DieselStockEntry[];
  issues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  discoveredMappings: EquipmentVehicleMapping[];
}

export async function applyMappedDieselWorkbook(
  arrayBuffer: ArrayBuffer,
  fileName: string,
  mappingConfig: UniversalWorkbookMappingConfig,
  actor: { uid: string; email: string },
  existingMappings: EquipmentVehicleMapping[] = []
): Promise<ParsedDieselWorkbookResult> {
  const sourceBuffer = arrayBuffer.slice(0);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(sourceBuffer);

  const warnings: string[] = [];
  const allWorkbookFormulas: { sheet: string; formula: string }[] = [];
  for (const ws of workbook.worksheets) {
    for (const f of collectSheetFormulas(ws)) {
      allWorkbookFormulas.push({ sheet: ws.name, formula: f.formula });
    }
  }

  const existingMapByEq = new Map<string, EquipmentVehicleMapping>();
  const existingMapByVeh = new Map<string, EquipmentVehicleMapping>();
  for (const m of existingMappings) {
    if (m.equipmentNumber) existingMapByEq.set(normalizeCodeKey(m.equipmentNumber), m);
    if (m.vehicleNumber) existingMapByVeh.set(normalizeCodeKey(m.vehicleNumber), m);
  }

  const buildLabelMap = (ws: ExcelJS.Worksheet, headerRow: number, cols: Record<string, number | null>) => {
    const labels: Record<string, string> = {};
    for (const [f, colIdx] of Object.entries(cols)) {
      if (!colIdx) continue;
      labels[f] =
        cellToString(ws.getRow(headerRow).getCell(colIdx).value) ||
        `Column ${columnNumberToLetter(colIdx)}`;
    }
    return labels;
  };

  // 1. RECEIPT
  const rCfg = mappingConfig.receipt;
  const rWs = rCfg.sheetName ? workbook.getWorksheet(rCfg.sheetName) : undefined;
  let receipts: DieselStockEntry[] = [];
  const receiptMeta: WorkbookSheetDetection = {
    canonicalName: 'RECEIPT',
    actualSheetName: rWs ? rWs.name : null,
    found: Boolean(rWs),
    headerRowNumber: rWs ? rCfg.headerRowNumber : null,
    rowCount: 0,
    detectedColumns: {},
    missingRequiredFields: [],
    formulasFound: rWs ? collectSheetFormulas(rWs) : [],
  };

  if (!rWs) {
    warnings.push('Worksheet "RECEIPT" was not found or excluded.');
  } else {
    receiptMeta.detectedColumns = buildLabelMap(rWs, rCfg.headerRowNumber, rCfg.cols);
    receiptMeta.missingRequiredFields = computeMissingRequiredFields('receipt', rCfg.cols);
    if (receiptMeta.missingRequiredFields.length > 0) {
      warnings.push(
        `RECEIPT sheet missing required column(s): ${receiptMeta.missingRequiredFields.join(', ')}.`
      );
    }
    const rRes = parseReceiptWorksheetRows(rWs, rCfg.headerRowNumber, rCfg.cols, actor);
    receipts = rRes.receipts;
    receiptMeta.rowCount = receipts.length;
    for (const v of rRes.validationErrors) {
      warnings.push(`RECEIPT ${v.message}`);
    }
  }

  // 2. ISSUE (Matrix or Conventional Table)
  const iCfg = mappingConfig.issue;
  const iWs = iCfg.sheetName ? workbook.getWorksheet(iCfg.sheetName) : undefined;
  let issues: DieselIssue[] = [];
  let discoveredMappings: EquipmentVehicleMapping[] = [];
  const issueFormat: SheetFormatMode = iCfg.format || 'table';
  const issueMeta: WorkbookSheetDetection = {
    canonicalName: 'ISSUE',
    actualSheetName: iWs ? iWs.name : null,
    found: Boolean(iWs),
    detectedFormat: issueFormat,
    headerRowNumber: iWs ? iCfg.headerRowNumber : null,
    rowCount: 0,
    detectedColumns: {},
    missingRequiredFields: [],
    formulasFound: iWs ? collectSheetFormulas(iWs) : [],
  };

  if (!iWs) {
    warnings.push('Worksheet "ISSUE" was not found or excluded.');
  } else if (issueFormat === 'matrix') {
    const matrixDet = detectIssueMatrixLayout(iWs, fileName, iCfg.matrixConfig);
    if (!matrixDet) {
      warnings.push(`Could not detect daily date columns in "${iWs.name}" matrix.`);
    } else {
      issueMeta.detectedColumns = {
        dateRow: `Row ${matrixDet.config.dateRowNumber} (${columnNumberToLetter(matrixDet.config.dateStartCol)}:${columnNumberToLetter(matrixDet.config.dateEndCol)})`,
        equipmentVehicle: matrixDet.config.equipmentVehicleCol
          ? `Col ${columnNumberToLetter(matrixDet.config.equipmentVehicleCol)}`
          : 'Col C',
        equipmentCode: matrixDet.config.equipmentCodeCol
          ? `Col ${columnNumberToLetter(matrixDet.config.equipmentCodeCol)}`
          : 'Col D',
        description: matrixDet.config.descriptionCol
          ? `Col ${columnNumberToLetter(matrixDet.config.descriptionCol)}`
          : 'Col B',
      };
      const iRes = parseIssueMatrixRows(
        iWs,
        matrixDet,
        actor,
        existingMapByEq,
        existingMapByVeh
      );
      issues = iRes.issues;
      discoveredMappings = iRes.discoveredMappings;
      issueMeta.rowCount = issues.length;
      for (const v of iRes.validationErrors) {
        warnings.push(`ISSUE ${v.message}`);
      }
    }
  } else {
    issueMeta.detectedColumns = buildLabelMap(iWs, iCfg.headerRowNumber, iCfg.cols);
    issueMeta.missingRequiredFields = computeMissingRequiredFields('issue', iCfg.cols);
    if (issueMeta.missingRequiredFields.length > 0) {
      warnings.push(
        `ISSUE sheet missing required column(s): ${issueMeta.missingRequiredFields.join(', ')}.`
      );
    }
    const iRes = parseIssueWorksheetRows(
      iWs,
      iCfg.headerRowNumber,
      iCfg.cols,
      actor,
      existingMapByEq,
      existingMapByVeh
    );
    issues = iRes.issues;
    discoveredMappings = iRes.discoveredMappings;
    issueMeta.rowCount = issues.length;
    for (const v of iRes.validationErrors) {
      warnings.push(`ISSUE ${v.message}`);
    }
  }

  // 3. CREDIT NOTE
  const cCfg = mappingConfig.creditNote;
  const cWs = cCfg.sheetName ? workbook.getWorksheet(cCfg.sheetName) : undefined;
  let creditNotes: DieselCreditNoteRecord[] = [];
  const cnMeta: WorkbookSheetDetection = {
    canonicalName: 'CREDIT NOTE',
    actualSheetName: cWs ? cWs.name : null,
    found: Boolean(cWs),
    headerRowNumber: cWs ? cCfg.headerRowNumber : null,
    rowCount: 0,
    detectedColumns: {},
    missingRequiredFields: [],
    formulasFound: cWs ? collectSheetFormulas(cWs) : [],
  };

  if (!cWs) {
    warnings.push('Worksheet "CREDIT NOTE" was not found or excluded.');
  } else {
    cnMeta.detectedColumns = buildLabelMap(cWs, cCfg.headerRowNumber, cCfg.cols);
    cnMeta.missingRequiredFields = computeMissingRequiredFields('creditNote', cCfg.cols);
    if (cnMeta.missingRequiredFields.length > 0) {
      warnings.push(
        `CREDIT NOTE sheet missing column(s): ${cnMeta.missingRequiredFields.join(', ')}.`
      );
    }
    const cRes = parseCreditNoteWorksheetRows(
      cWs,
      cCfg.headerRowNumber,
      cCfg.cols,
      receipts,
      cnMeta.formulasFound,
      allWorkbookFormulas
    );
    creditNotes = cRes.creditNotes;
    cnMeta.rowCount = creditNotes.length;
    for (const v of cRes.validationErrors) {
      warnings.push(`CREDIT NOTE ${v.message}`);
    }
    if (cRes.hasAmbiguousPositiveCn) {
      warnings.push(
        'CREDIT NOTE contains positive litre values without an explicit workbook subtraction/addition formula or return label. Net fuel impact defaulted to 0 L until verified in the Credit Note table.'
      );
    }
  }

  const reconciliation = recomputeWorkbookReconciliation(
    receipts,
    issues,
    creditNotes,
    actor.uid
  );

  const session: DieselWorkbookSession = {
    fileName,
    uploadedAt: new Date().toISOString(),
    sourceBuffer,
    mappingConfig,
    sheets: {
      receipt: receiptMeta,
      issue: issueMeta,
      creditNote: cnMeta,
    },
    warnings: Array.from(new Set(warnings)),
    creditNotes,
    ...reconciliation.summary,
  };

  return {
    session,
    ledger: reconciliation.ledger,
    receipts: reconciliation.receiptsWithBalances,
    issues: reconciliation.issuesWithBalances,
    creditNotes,
    discoveredMappings,
  };
}

export async function inspectAndParseDieselWorkbook(
  arrayBuffer: ArrayBuffer,
  fileName: string,
  actor: { uid: string; email: string },
  existingMappings: EquipmentVehicleMapping[] = [],
  rememberedMappings?: SessionRememberedMapping
): Promise<ParsedDieselWorkbookResult> {
  const preview = await inspectDieselWorkbook(
    arrayBuffer,
    fileName,
    rememberedMappings,
    undefined,
    existingMappings
  );
  return applyMappedDieselWorkbook(
    preview.sourceBuffer,
    fileName,
    preview.mappingConfig,
    actor,
    existingMappings
  );
}

export function recomputeWorkbookReconciliation(
  receipts: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  actorUid: string
): {
  ledger: DieselLedger;
  receiptsWithBalances: DieselStockEntry[];
  issuesWithBalances: DieselIssue[];
  summary: {
    openingBalance: number;
    totalReceipts: number;
    creditNoteAdjustment: number;
    totalIssues: number;
    closingBalance: number;
  };
} {
  let openingBalance = 0;
  let totalReceipts = 0;
  let totalStockAdjustments = 0;

  for (const r of receipts) {
    const q = roundQty(Number(r.quantity || 0));
    if (r.entryType === 'opening') {
      openingBalance = roundQty(openingBalance + q);
    } else if (r.entryType === 'addition') {
      totalReceipts = roundQty(totalReceipts + q);
    } else {
      totalStockAdjustments = roundQty(totalStockAdjustments + q);
    }
  }

  const creditNoteAdjustment = roundQty(
    creditNotes.reduce((sum, cn) => sum + Number(cn.signedQuantity || 0), 0)
  );
  const totalIssues = roundQty(
    issues.reduce((sum, i) => sum + Number(i.quantity || 0), 0)
  );

  const closingBalance = roundQty(
    openingBalance + totalReceipts + totalStockAdjustments + creditNoteAdjustment - totalIssues
  );

  type TimelineNode =
    | { kind: 'receipt'; item: DieselStockEntry; delta: number; order: number }
    | { kind: 'issue'; item: DieselIssue; delta: number; order: number };

  const nodes: TimelineNode[] = [
    ...receipts.map((item, idx) => ({
      kind: 'receipt' as const,
      item,
      delta: Number(item.quantity || 0),
      order: item.entryType === 'opening' ? idx : 10000 + idx,
    })),
    ...issues.map((item, idx) => ({
      kind: 'issue' as const,
      item,
      delta: -Number(item.quantity || 0),
      order: 20000 + idx,
    })),
  ].sort((a, b) =>
    a.item.transactionDate !== b.item.transactionDate
      ? a.item.transactionDate.localeCompare(b.item.transactionDate)
      : a.order - b.order
  );

  let running = 0;
  const receiptBalMap = new Map<string, number>();
  const issueBalMap = new Map<string, number>();

  for (const node of nodes) {
    running = roundQty(running + node.delta);
    if (node.kind === 'receipt') receiptBalMap.set(node.item.id, running);
    else issueBalMap.set(node.item.id, running);
  }

  const receiptsWithBalances = receipts.map((r) => ({
    ...r,
    balanceAfter: receiptBalMap.get(r.id) ?? r.balanceAfter,
  }));
  const issuesWithBalances = issues.map((i) => ({
    ...i,
    balanceAfter: issueBalMap.get(i.id) ?? i.balanceAfter,
  }));

  const ledger: DieselLedger = {
    id: `tmp_diesel_${actorUid}`,
    openingStock: openingBalance,
    totalAdded: roundQty(
      totalReceipts + Math.max(0, totalStockAdjustments + creditNoteAdjustment)
    ),
    totalIssued: totalIssues,
    availableBalance: Math.max(0, closingBalance),
    ownerUid: actorUid,
    updatedBy: actorUid,
  };

  return {
    ledger,
    receiptsWithBalances,
    issuesWithBalances,
    summary: {
      openingBalance,
      totalReceipts,
      creditNoteAdjustment: roundQty(creditNoteAdjustment + totalStockAdjustments),
      totalIssues,
      closingBalance,
    },
  };
}

function writeRowsPreservingSheetLayout(
  ws: ExcelJS.Worksheet,
  headerRow: number,
  cols: Record<string, number>,
  rows: Record<string, string | number | null | undefined>[]
) {
  const firstDataRow = headerRow + 1;

  let summaryRowIdx: number | null = null;
  for (let r = firstDataRow; r <= ws.rowCount; r += 1) {
    const row = ws.getRow(r);
    const texts = getRowTexts(row, ws.columnCount);
    if (isSummaryRowText(texts)) {
      summaryRowIdx = r;
      break;
    }
  }

  const existingDataCapacity =
    summaryRowIdx !== null
      ? Math.max(0, summaryRowIdx - firstDataRow)
      : Math.max(0, ws.rowCount - headerRow);

  if (summaryRowIdx !== null && rows.length > existingDataCapacity) {
    const extraNeeded = rows.length - existingDataCapacity;
    const templateStyleRow = ws.getRow(firstDataRow);
    const emptyRows = Array.from({ length: extraNeeded }, () => []);
    ws.spliceRows(summaryRowIdx, 0, ...emptyRows);
    for (let i = 0; i < extraNeeded; i += 1) {
      const targetRow = ws.getRow(summaryRowIdx + i);
      targetRow.height = templateStyleRow.height;
      for (let c = 1; c <= ws.columnCount; c += 1) {
        targetRow.getCell(c).style = { ...templateStyleRow.getCell(c).style };
      }
    }
    summaryRowIdx += extraNeeded;
  }

  const totalClearRows = Math.max(rows.length, existingDataCapacity);
  for (let idx = 0; idx < totalClearRows; idx += 1) {
    const targetRowIdx = firstDataRow + idx;
    const targetRow = ws.getRow(targetRowIdx);
    const rowData = rows[idx];

    if (!rowData) {
      for (const colIdx of Object.values(cols)) {
        const cell = targetRow.getCell(colIdx);
        cell.value = null;
      }
      continue;
    }

    for (const [field, colIdx] of Object.entries(cols)) {
      if (!(field in rowData)) continue;
      const val = rowData[field];
      const cell = targetRow.getCell(colIdx);
      const unwrapped = unwrapCellPrimitive(cell.value);
      if (unwrapped.formula) {
        if (typeof val === 'number' && unwrapped.formulaResult === val) {
          cell.value = { formula: unwrapped.formula, result: val };
        } else {
          cell.value = val ?? null;
        }
      } else {
        cell.value = val ?? null;
      }
    }
  }

  if (summaryRowIdx !== null) {
    const sumRow = ws.getRow(summaryRowIdx);
    const endDataRow = Math.max(firstDataRow, firstDataRow + rows.length - 1);
    sumRow.eachCell((cell) => {
      const unwrapped = unwrapCellPrimitive(cell.value);
      if (unwrapped.formula) {
        const updatedFormula = unwrapped.formula.replace(
          /SUM\(([A-Z]+)(\d+):([A-Z]+)(\d+)\)/gi,
          (_m, colA, startR, colB) =>
            `SUM(${colA}${Math.min(Number(startR), firstDataRow)}:${colB}${endDataRow})`
        );
        cell.value = { formula: updatedFormula };
      }
    });
  }
}

function resolveSheetWriteTarget(
  workbook: ExcelJS.Workbook,
  session: DieselWorkbookSession,
  key: CanonicalSheetKey
): { ws: ExcelJS.Worksheet; headerRowNumber: number; cols: Record<string, number> } | null {
  const cfg = session.mappingConfig?.[key];
  let ws: ExcelJS.Worksheet | undefined;
  if (cfg?.sheetName) {
    ws = workbook.getWorksheet(cfg.sheetName);
  }
  if (!ws) {
    ws = matchWorksheetByCanonical(workbook.worksheets, key).ws || undefined;
  }
  if (!ws) return null;

  if (cfg && cfg.sheetName === ws.name) {
    const cleanCols: Record<string, number> = {};
    for (const [k, v] of Object.entries(cfg.cols)) {
      if (typeof v === 'number' && v > 0) cleanCols[k] = v;
    }
    if (Object.keys(cleanCols).length > 0) {
      return {
        ws,
        headerRowNumber: cfg.headerRowNumber || 1,
        cols: cleanCols,
      };
    }
  }

  const det = detectHeaderRowAndColumns(ws, key);
  if (Object.keys(det.cols).length === 0) return null;
  return {
    ws,
    headerRowNumber: det.headerRowNumber,
    cols: det.cols,
  };
}

export async function buildUpdatedDieselWorkbook(
  session: DieselWorkbookSession,
  receipts: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[]
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(session.sourceBuffer.slice(0));

  const rTarget = resolveSheetWriteTarget(workbook, session, 'receipt');
  if (rTarget) {
    const sorted = [...receipts].sort((a, b) =>
      a.transactionDate.localeCompare(b.transactionDate)
    );
    writeRowsPreservingSheetLayout(
      rTarget.ws,
      rTarget.headerRowNumber,
      rTarget.cols,
      sorted.map((r) => ({
        date: r.transactionDate,
        invoice: r.invoiceNumber || r.supplierOrRef || '',
        supplier: r.supplier || r.supplierOrRef || '',
        quantity: r.quantity,
        entryType:
          r.entryType === 'opening'
            ? 'Opening Stock'
            : r.entryType === 'addition'
              ? 'Receipt'
              : 'Adjustment',
        remarks: r.remarks || '',
      }))
    );
  }

  const iCfg = session.mappingConfig?.issue;
  if (iCfg?.format === 'matrix' && iCfg.matrixConfig) {
    const iWs =
      (iCfg.sheetName ? workbook.getWorksheet(iCfg.sheetName) : undefined) ||
      matchWorksheetByCanonical(workbook.worksheets, 'issue').ws;
    if (iWs) {
      const matrixDet = detectIssueMatrixLayout(iWs, session.fileName, iCfg.matrixConfig);
      if (matrixDet) {
        const qtyByAssetDate = new Map<string, number>();
        for (const iss of issues) {
          const k = `${normalizeCodeKey(iss.equipmentNumber)}__${iss.transactionDate}`;
          qtyByAssetDate.set(k, roundQty((qtyByAssetDate.get(k) || 0) + Number(iss.quantity || 0)));
        }

        const eqCol = matrixDet.config.equipmentVehicleCol || 3;
        const descCol = matrixDet.config.descriptionCol || 2;
        for (let r = matrixDet.config.dateRowNumber + 1; r <= iWs.rowCount; r += 1) {
          const row = iWs.getRow(r);
          const colA = cellToString(row.getCell(1).value);
          const desc = cellToString(row.getCell(descCol).value);
          const eqVeh = cellToString(row.getCell(eqCol).value);
          if (!eqVeh || isMatrixSummaryText(colA) || isMatrixSummaryText(desc) || isMatrixSummaryText(eqVeh)) {
            continue;
          }
          const eqKey = normalizeCodeKey(splitCombinedEqVeh(eqVeh).equipmentNumber);
          for (const dCol of matrixDet.dateColumns) {
            const cell = row.getCell(dCol.colIndex);
            const unwrapped = unwrapCellPrimitive(cell.value);
            if (unwrapped.formula) continue; // Preserve formula cells untouched
            const updatedQty = qtyByAssetDate.get(`${eqKey}__${dCol.isoDate}`);
            cell.value = updatedQty && updatedQty > 0 ? updatedQty : null;
          }
        }
      }
    }
  } else {
    const iTarget = resolveSheetWriteTarget(workbook, session, 'issue');
    if (iTarget) {
      const sorted = [...issues].sort((a, b) =>
        a.transactionDate.localeCompare(b.transactionDate)
      );
      writeRowsPreservingSheetLayout(
        iTarget.ws,
        iTarget.headerRowNumber,
        iTarget.cols,
        sorted.map((i) => ({
          date: i.transactionDate,
          equipment: i.equipmentNumber,
          vehicle: i.vehicleNumber || '',
          combinedEqVeh: i.vehicleNumber
            ? `${i.equipmentNumber} / ${i.vehicleNumber}`
            : i.equipmentNumber,
          quantity: i.quantity,
          meter: i.meterReading || '',
          remarks: i.remarks || '',
        }))
      );
    }
  }

  const cTarget = resolveSheetWriteTarget(workbook, session, 'creditNote');
  if (cTarget) {
    const sorted = [...creditNotes].sort((a, b) =>
      a.transactionDate.localeCompare(b.transactionDate)
    );
    writeRowsPreservingSheetLayout(
      cTarget.ws,
      cTarget.headerRowNumber,
      cTarget.cols,
      sorted.map((c) => ({
        date: c.transactionDate,
        cnNumber: c.creditNoteNumber,
        receiptRef: c.linkedReceiptRef,
        supplier: c.supplier,
        quantity: c.effect === 'deduction' ? -Math.abs(c.quantity) : c.quantity,
        amount: c.amount ?? null,
        effectType:
          c.effect === 'deduction'
            ? 'Fuel Return / Deduction'
            : c.effect === 'addition'
              ? 'Fuel Addition'
              : 'Credit Note',
        remarks: c.remarks || '',
      }))
    );
  }

  const outBuf = await workbook.xlsx.writeBuffer();
  const baseName = session.fileName.replace(/\.xlsx?$/i, '');
  return {
    buffer: outBuf as ArrayBuffer,
    fileName: `Updated_${baseName}_${todayISO()}.xlsx`,
  };
}

function styleHeaderRow(row: ExcelJS.Row) {
  row.height = 24;
  row.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF1D4ED8' },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
    cell.border = {
      top: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      bottom: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      left: { style: 'thin', color: { argb: 'FFCBD5E1' } },
      right: { style: 'thin', color: { argb: 'FFCBD5E1' } },
    };
  });
}

export async function buildReceiptDataWorkbook(
  entries: DieselStockEntry[]
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('RECEIPT');
  ws.columns = [
    { header: 'Receipt Date', key: 'date', width: 14 },
    { header: 'Receipt Reference / Invoice Number', key: 'invoice', width: 32 },
    { header: 'Supplier', key: 'supplier', width: 26 },
    { header: 'Entry Type', key: 'type', width: 16 },
    { header: 'Diesel Quantity (Litres)', key: 'qty', width: 22 },
    { header: 'Balance After (Litres)', key: 'bal', width: 20 },
    { header: 'Remarks', key: 'remarks', width: 34 },
  ];
  styleHeaderRow(ws.getRow(1));

  const sorted = [...entries].sort((a, b) =>
    a.transactionDate.localeCompare(b.transactionDate)
  );
  for (const r of sorted) {
    ws.addRow({
      date: r.transactionDate,
      invoice: r.invoiceNumber || r.supplierOrRef || '',
      supplier: r.supplier || r.supplierOrRef || '',
      type:
        r.entryType === 'opening'
          ? 'Opening Stock'
          : r.entryType === 'addition'
            ? 'Receipt'
            : 'Adjustment',
      qty: r.quantity,
      bal: r.balanceAfter,
      remarks: r.remarks || '',
    });
  }
  const lastDataRow = Math.max(2, sorted.length + 1);
  const totalRow = ws.addRow({
    date: 'TOTAL',
    qty: sorted.length > 0 ? { formula: `SUM(E2:E${lastDataRow})` } : 0,
  });
  totalRow.font = { bold: true };

  return {
    buffer: (await wb.xlsx.writeBuffer()) as ArrayBuffer,
    fileName: `Diesel_Receipts_${todayISO()}.xlsx`,
  };
}

export async function buildIssueDataWorkbook(
  issues: DieselIssue[]
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('ISSUE');
  ws.columns = [
    { header: 'Issue Date', key: 'date', width: 14 },
    { header: 'Equipment Number', key: 'eq', width: 20 },
    { header: 'Vehicle Number', key: 'veh', width: 20 },
    { header: 'Diesel Quantity (Litres)', key: 'qty', width: 22 },
    { header: 'Balance After (Litres)', key: 'bal', width: 20 },
    { header: 'HMR / KM Reading', key: 'meter', width: 18 },
    { header: 'Remarks', key: 'remarks', width: 34 },
  ];
  styleHeaderRow(ws.getRow(1));

  const sorted = [...issues].sort((a, b) =>
    a.transactionDate.localeCompare(b.transactionDate)
  );
  for (const i of sorted) {
    ws.addRow({
      date: i.transactionDate,
      eq: i.equipmentNumber,
      veh: i.vehicleNumber || '',
      qty: i.quantity,
      bal: i.balanceAfter,
      meter: i.meterReading || '',
      remarks: i.remarks || '',
    });
  }
  const lastDataRow = Math.max(2, sorted.length + 1);
  const totalRow = ws.addRow({
    date: 'TOTAL',
    qty: sorted.length > 0 ? { formula: `SUM(D2:D${lastDataRow})` } : 0,
  });
  totalRow.font = { bold: true };

  return {
    buffer: (await wb.xlsx.writeBuffer()) as ArrayBuffer,
    fileName: `Diesel_Issues_${todayISO()}.xlsx`,
  };
}

export async function buildEquipmentMasterWorkbook(
  mappings: EquipmentVehicleMapping[]
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('EQUIPMENT MASTER');
  ws.columns = [
    { header: 'Equipment Number', key: 'eq', width: 22 },
    { header: 'Vehicle Number', key: 'veh', width: 22 },
    { header: 'Description', key: 'desc', width: 36 },
  ];
  styleHeaderRow(ws.getRow(1));

  const sorted = [...mappings].sort((a, b) =>
    a.equipmentNumber.localeCompare(b.equipmentNumber)
  );
  for (const m of sorted) {
    ws.addRow({
      eq: m.equipmentNumber,
      veh: m.vehicleNumber,
      desc: m.description || '',
    });
  }

  return {
    buffer: (await wb.xlsx.writeBuffer()) as ArrayBuffer,
    fileName: `Equipment_Master_${todayISO()}.xlsx`,
  };
}

export async function buildThreeSheetTemplateWorkbook(): Promise<{
  buffer: ArrayBuffer;
  fileName: string;
}> {
  const wb = new ExcelJS.Workbook();

  const receiptWs = wb.addWorksheet('RECEIPT');
  receiptWs.columns = [
    { header: 'Receipt Date', key: 'date', width: 14 },
    { header: 'Receipt Reference / Invoice Number', key: 'invoice', width: 32 },
    { header: 'Supplier', key: 'supplier', width: 26 },
    { header: 'Type', key: 'type', width: 16 },
    { header: 'Diesel Quantity (Litres)', key: 'qty', width: 22 },
    { header: 'Remarks', key: 'remarks', width: 30 },
  ];
  styleHeaderRow(receiptWs.getRow(1));
  receiptWs.addRow({
    date: todayISO(),
    invoice: 'OPENING-001',
    supplier: 'Opening Tank Balance',
    type: 'Opening Stock',
    qty: 5000,
    remarks: 'Initial diesel tank stock',
  });
  receiptWs.addRow({
    date: todayISO(),
    invoice: 'INV-2026-001',
    supplier: 'IndianOil Bulk Depot',
    type: 'Receipt',
    qty: 2000,
    remarks: 'Tanker delivery',
  });
  const rTotal = receiptWs.addRow({
    date: 'TOTAL',
    qty: { formula: 'SUM(E2:E3)' },
  });
  rTotal.font = { bold: true };

  const issueWs = wb.addWorksheet('ISSUE');
  issueWs.columns = [
    { header: 'Issue Date', key: 'date', width: 14 },
    { header: 'Equipment Number', key: 'eq', width: 20 },
    { header: 'Vehicle Number', key: 'veh', width: 20 },
    { header: 'Diesel Quantity (Litres)', key: 'qty', width: 22 },
    { header: 'HMR / KM Reading', key: 'meter', width: 18 },
    { header: 'Remarks', key: 'remarks', width: 30 },
  ];
  styleHeaderRow(issueWs.getRow(1));
  issueWs.addRow({
    date: todayISO(),
    eq: 'EQ-EXC-01',
    veh: 'KA-01-MN-1001',
    qty: 180,
    meter: '4520 HRS',
    remarks: 'Earthwork excavation',
  });
  const iTotal = issueWs.addRow({
    date: 'TOTAL',
    qty: { formula: 'SUM(D2:D2)' },
  });
  iTotal.font = { bold: true };

  const cnWs = wb.addWorksheet('CREDIT NOTE');
  cnWs.columns = [
    { header: 'Credit Note Date', key: 'date', width: 16 },
    { header: 'Credit Note Number', key: 'cn', width: 22 },
    { header: 'Receipt Reference / Invoice Number', key: 'ref', width: 32 },
    { header: 'Supplier', key: 'supplier', width: 24 },
    { header: 'Adjustment Type', key: 'type', width: 22 },
    { header: 'Diesel Quantity (Litres)', key: 'qty', width: 22 },
    { header: 'Remarks', key: 'remarks', width: 30 },
  ];
  styleHeaderRow(cnWs.getRow(1));
  cnWs.addRow({
    date: todayISO(),
    cn: 'CN-2026-01',
    ref: 'INV-2026-001',
    supplier: 'IndianOil Bulk Depot',
    type: 'Fuel Return / Deduction',
    qty: -50,
    remarks: 'Short delivery adjustment linked to INV-2026-001',
  });
  const cTotal = cnWs.addRow({
    date: 'TOTAL',
    qty: { formula: 'SUM(F2:F2)' },
  });
  cTotal.font = { bold: true };

  const eqWs = wb.addWorksheet('EQUIPMENT MASTER');
  eqWs.columns = [
    { header: 'Equipment Number', key: 'eq', width: 22 },
    { header: 'Vehicle Number', key: 'veh', width: 22 },
    { header: 'Description', key: 'desc', width: 36 },
  ];
  styleHeaderRow(eqWs.getRow(1));
  eqWs.addRow({
    eq: 'EQ-EXC-01',
    veh: 'KA-01-MN-1001',
    desc: '20T Hydraulic Excavator',
  });

  return {
    buffer: (await wb.xlsx.writeBuffer()) as ArrayBuffer,
    fileName: 'Diesel_Management_Template.xlsx',
  };
}

export async function parseEquipmentExcelFile(arrayBuffer: ArrayBuffer): Promise<{
  rows: { equipmentNumber: string; vehicleNumber: string; description: string }[];
  warnings: string[];
}> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(arrayBuffer.slice(0));
  const warnings: string[] = [];
  const rows: { equipmentNumber: string; vehicleNumber: string; description: string }[] = [];

  const targetWs =
    wb.worksheets.find((ws) => /equipment|उपकरण/i.test(ws.name)) || wb.worksheets[0];
  if (!targetWs) {
    return { rows: [], warnings: ['No worksheet found in uploaded Excel file.'] };
  }

  let headerRow = 1;
  let eqCol = 0;
  let vehCol = 0;
  let descCol = 0;
  let bestScore = 0;

  for (let r = 1; r <= Math.min(25, targetWs.rowCount || 25); r += 1) {
    const row = targetWs.getRow(r);
    let score = 0;
    let cEq = 0;
    let cVeh = 0;
    let cDesc = 0;
    for (let c = 1; c <= Math.min(40, targetWs.columnCount || 25); c += 1) {
      const clean = normHeader(cellToString(row.getCell(c).value));
      if (!clean) continue;
      if (
        !cEq &&
        (clean === 'equipment number' ||
          clean === 'equipment no' ||
          clean.includes('equipment') ||
          clean.includes('उपकरण'))
      ) {
        cEq = c;
        score += 3;
      } else if (
        !cVeh &&
        (clean === 'vehicle number' ||
          clean === 'vehicle no' ||
          clean.includes('vehicle') ||
          clean.includes('वाहन'))
      ) {
        cVeh = c;
        score += 3;
      } else if (
        !cDesc &&
        (clean.includes('desc') ||
          clean.includes('model') ||
          clean.includes('remarks') ||
          clean.includes('विवरण'))
      ) {
        cDesc = c;
        score += 1;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      headerRow = r;
      eqCol = cEq;
      vehCol = cVeh;
      descCol = cDesc;
    }
  }

  if (!eqCol || !vehCol) {
    warnings.push(
      'Could not find both Equipment Number and Vehicle Number columns in the Excel sheet.'
    );
    return { rows: [], warnings };
  }

  for (let r = headerRow + 1; r <= targetWs.rowCount; r += 1) {
    const row = targetWs.getRow(r);
    const eq = cellToString(row.getCell(eqCol).value).slice(0, SCHEMA_LIMITS.CODE_MAX);
    const veh = cellToString(row.getCell(vehCol).value).slice(0, SCHEMA_LIMITS.CODE_MAX);
    const desc = descCol
      ? cellToString(row.getCell(descCol).value).slice(0, SCHEMA_LIMITS.SHORT_DESC_MAX)
      : '';
    if (!eq && !veh) continue;
    if (isSummaryRowText([eq, veh])) continue;
    if (!eq || !veh) {
      warnings.push(
        `Row ${r} skipped: requires both Equipment Number and Vehicle Number.`
      );
      continue;
    }
    rows.push({ equipmentNumber: eq, vehicleNumber: veh, description: desc });
  }

  return { rows, warnings };
}
