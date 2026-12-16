import ExcelJS from 'exceljs';
import { generateId, normalizeCodeKey, roundQty, todayISO } from './dateFilter';
import {
  SCHEMA_LIMITS,
  type CreditNoteEffect,
  type DieselCreditNoteRecord,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type DieselWorkbookSession,
  type EquipmentVehicleMapping,
  type WorkbookSheetDetection,
} from '../types/inventory';

type CanonicalSheetKey = 'receipt' | 'issue' | 'creditNote';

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
];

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
  if (typeof raw === 'number' || typeof raw === 'string' || typeof raw === 'boolean') {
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
      const inner = resultVal !== undefined ? unwrapCellPrimitive(resultVal) : { value: null };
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

export function normalizeExcelDate(raw: ExcelJS.CellValue, fallbackDate?: string): string {
  const { value } = unwrapCellPrimitive(raw);
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return formatDateUTC(value);
  }
  if (typeof value === 'number' && value > 20000 && value < 90000) {
    // Excel serial date (epoch 1899-12-30 UTC)
    const utcMs = Math.round((value - 25569) * 86400 * 1000);
    const d = new Date(utcMs);
    if (!Number.isNaN(d.getTime())) {
      return formatDateUTC(d);
    }
  }
  const str = String(value ?? '').trim();
  if (!str) return fallbackDate || '';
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
    jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
    jul: 7, aug: 8, sep: 9, oct: 10, nov: 11, dec: 12,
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
  const parsed = new Date(str);
  if (!Number.isNaN(parsed.getTime())) {
    return formatDateUTC(parsed);
  }
  return fallbackDate || '';
}

function normHeader(text: string): string {
  return text
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function isSummaryRowText(cells: string[]): boolean {
  const joined = cells.map((c) => c.toLowerCase()).join(' ').trim();
  if (!joined) return false;
  if (SUMMARY_KEYWORDS.some((kw) => joined.includes(kw))) return true;
  return cells.some((c) => /^total$/i.test(c.trim()));
}

function matchWorksheetByCanonical(
  worksheets: ExcelJS.Worksheet[],
  key: CanonicalSheetKey
): ExcelJS.Worksheet | null {
  const normalized = worksheets.map((ws) => ({
    ws,
    clean: ws.name.trim().toUpperCase().replace(/[_\s]+/g, ' '),
  }));

  if (key === 'receipt') {
    return (
      normalized.find((n) => n.clean === 'RECEIPT')?.ws ||
      normalized.find((n) => n.clean === 'RECEIPTS')?.ws ||
      normalized.find((n) => n.clean.includes('RECEIPT'))?.ws ||
      null
    );
  }
  if (key === 'issue') {
    return (
      normalized.find((n) => n.clean === 'ISSUE')?.ws ||
      normalized.find((n) => n.clean === 'ISSUES')?.ws ||
      normalized.find((n) => n.clean.includes('ISSUE'))?.ws ||
      null
    );
  }
  return (
    normalized.find((n) => n.clean === 'CREDIT NOTE')?.ws ||
    normalized.find((n) => n.clean === 'CREDIT NOTES')?.ws ||
    normalized.find((n) => n.clean === 'CREDITNOTE')?.ws ||
    normalized.find((n) => n.clean.includes('CREDIT'))?.ws ||
    null
  );
}

interface ColumnMapResult {
  headerRowNumber: number;
  cols: Record<string, number>; // semantic field -> 1-based column index
  colLabels: Record<string, string>;
}

const SHEET_HEADER_SYNONYMS: Record<CanonicalSheetKey, Record<string, string[]>> = {
  receipt: {
    date: ['receipt date', 'transaction date', 'date', 'dt'],
    invoice: [
      'receipt reference',
      'invoice number',
      'invoice no',
      'inv no',
      'bill no',
      'challan no',
      'tanker ref',
      'reference',
      'ref no',
      'ref',
    ],
    supplier: ['supplier', 'supplier name', 'vendor', 'party', 'pump', 'source'],
    quantity: [
      'diesel quantity',
      'quantity litres',
      'qty litres',
      'quantity',
      'qty',
      'litres',
      'liters',
      'diesel',
      'receipt qty',
      'inward qty',
    ],
    entryType: ['entry type', 'type', 'description', 'category', 'particulars'],
    remarks: ['remarks', 'remark', 'notes', 'note', 'narration'],
  },
  issue: {
    date: ['issue date', 'transaction date', 'date', 'dt'],
    combinedEqVeh: [
      'equipment no vehicle no',
      'equipment vehicle',
      'eq veh',
      'equipment no/vehicle no',
      'equipment / vehicle',
    ],
    equipment: ['equipment number', 'equipment no', 'eqpt no', 'equip no', 'equipment'],
    vehicle: ['vehicle number', 'vehicle no', 'veh no', 'reg no', 'vehicle'],
    quantity: [
      'diesel quantity',
      'quantity litres',
      'qty litres',
      'issued qty',
      'quantity',
      'qty',
      'litres',
      'liters',
      'diesel',
      'consumption',
    ],
    meter: ['hmr km reading', 'hmr km', 'hmr', 'km reading', 'hour meter', 'meter reading', 'km'],
    remarks: ['remarks', 'remark', 'notes', 'note', 'operator', 'work location'],
  },
  creditNote: {
    date: ['credit note date', 'cn date', 'date', 'dt'],
    cnNumber: ['credit note no', 'credit note number', 'cn no', 'cn number', 'note no', 'credit no'],
    receiptRef: [
      'receipt reference',
      'invoice number',
      'invoice no',
      'inv no',
      'ref invoice',
      'against invoice',
      'reference',
      'ref no',
    ],
    supplier: ['supplier', 'vendor', 'party'],
    quantity: [
      'quantity litres',
      'diesel quantity',
      'credit qty',
      'return qty',
      'quantity',
      'qty',
      'litres',
      'liters',
    ],
    amount: ['amount', 'credit amount', 'value', 'total amount', 'rs'],
    effectType: ['type', 'effect', 'adjustment type', 'category', 'particulars', 'action'],
    remarks: ['remarks', 'remark', 'reason', 'notes', 'note', 'description'],
  },
};

function detectHeaderRowAndColumns(
  ws: ExcelJS.Worksheet,
  sheetKey: CanonicalSheetKey
): ColumnMapResult | null {
  const synonyms = SHEET_HEADER_SYNONYMS[sheetKey];
  const maxScan = Math.min(35, ws.rowCount || 35);
  let bestScore = 0;
  let bestRow = 1;
  let bestCols: Record<string, number> = {};
  let bestLabels: Record<string, string> = {};

  for (let r = 1; r <= maxScan; r += 1) {
    const row = ws.getRow(r);
    const cols: Record<string, number> = {};
    const labels: Record<string, string> = {};
    let score = 0;
    const maxCol = Math.min(60, row.cellCount || ws.columnCount || 30);

    for (let c = 1; c <= maxCol; c += 1) {
      const rawText = cellToString(row.getCell(c).value);
      if (!rawText) continue;
      const clean = normHeader(rawText);
      if (!clean) continue;

      for (const [field, synList] of Object.entries(synonyms)) {
        if (cols[field]) continue;
        // Exact match scores 4, includes match scores 2
        const exact = synList.some((s) => clean === s);
        const partial = !exact && synList.some((s) => clean.includes(s));
        if (exact || partial) {
          cols[field] = c;
          labels[field] = rawText;
          score += exact ? 4 : 2;
          break;
        }
      }
    }

    if (score > bestScore) {
      bestScore = score;
      bestRow = r;
      bestCols = cols;
      bestLabels = labels;
    }
  }

  if (bestScore < 4) {
    return null;
  }

  return {
    headerRowNumber: bestRow,
    cols: bestCols,
    colLabels: bestLabels,
  };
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
  // Never invent a vehicle number when the string is a single asset code like "KPTL/DW102"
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
    typeNorm.includes('reduce')
  ) {
    return 'deduction';
  }
  if (typeNorm.includes('add') || typeNorm.includes('credit fuel') || typeNorm.includes('plus')) {
    return 'addition';
  }

  if (formulaText) {
    if (formulaText.trim().startsWith('-')) return 'deduction';
  }

  // Inspect workbook summary formulas referencing CREDIT NOTE sheet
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

  // Check if any formula inside CREDIT NOTE explicitly multiplies by -1 or negates quantity
  if (sheetFormulas.some((f) => /-\s*1|\*\s*-1/.test(f.formula))) {
    return 'deduction';
  }

  return 'neutral';
}

export interface ParsedDieselWorkbookResult {
  session: DieselWorkbookSession;
  ledger: DieselLedger;
  receipts: DieselStockEntry[];
  issues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  discoveredMappings: EquipmentVehicleMapping[];
}

export async function inspectAndParseDieselWorkbook(
  arrayBuffer: ArrayBuffer,
  fileName: string,
  actor: { uid: string; email: string },
  existingMappings: EquipmentVehicleMapping[] = []
): Promise<ParsedDieselWorkbookResult> {
  const sourceBuffer = arrayBuffer.slice(0);
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(sourceBuffer);

  const warnings: string[] = [];
  const receipts: DieselStockEntry[] = [];
  const issues: DieselIssue[] = [];
  const creditNotes: DieselCreditNoteRecord[] = [];
  const discoveredMappings: EquipmentVehicleMapping[] = [];
  const existingMapByEq = new Map<string, EquipmentVehicleMapping>();
  const existingMapByVeh = new Map<string, EquipmentVehicleMapping>();

  for (const m of existingMappings) {
    if (m.equipmentNumber) existingMapByEq.set(normalizeCodeKey(m.equipmentNumber), m);
    if (m.vehicleNumber) existingMapByVeh.set(normalizeCodeKey(m.vehicleNumber), m);
  }

  const allWorkbookFormulas: { sheet: string; formula: string }[] = [];
  for (const ws of workbook.worksheets) {
    for (const f of collectSheetFormulas(ws)) {
      allWorkbookFormulas.push({ sheet: ws.name, formula: f.formula });
    }
  }

  const receiptWs = matchWorksheetByCanonical(workbook.worksheets, 'receipt');
  const issueWs = matchWorksheetByCanonical(workbook.worksheets, 'issue');
  const cnWs = matchWorksheetByCanonical(workbook.worksheets, 'creditNote');

  const emptyDetection = (
    canonicalName: 'RECEIPT' | 'ISSUE' | 'CREDIT NOTE'
  ): WorkbookSheetDetection => ({
    canonicalName,
    actualSheetName: null,
    found: false,
    headerRowNumber: null,
    rowCount: 0,
    detectedColumns: {},
    missingRequiredFields: [],
    formulasFound: [],
  });

  const receiptMeta = emptyDetection('RECEIPT');
  const issueMeta = emptyDetection('ISSUE');
  const cnMeta = emptyDetection('CREDIT NOTE');

  // 1. Parse RECEIPT worksheet
  if (!receiptWs) {
    warnings.push('Worksheet "RECEIPT" was not found in this Excel workbook.');
  } else {
    receiptMeta.found = true;
    receiptMeta.actualSheetName = receiptWs.name;
    receiptMeta.formulasFound = collectSheetFormulas(receiptWs);

    const detected = detectHeaderRowAndColumns(receiptWs, 'receipt');
    if (!detected) {
      warnings.push(
        `Could not auto-detect header columns in "${receiptWs.name}" worksheet.`
      );
    } else {
      receiptMeta.headerRowNumber = detected.headerRowNumber;
      receiptMeta.detectedColumns = detected.colLabels;
      if (!detected.cols.date) receiptMeta.missingRequiredFields.push('Receipt Date');
      if (!detected.cols.quantity) receiptMeta.missingRequiredFields.push('Diesel Quantity');
      if (receiptMeta.missingRequiredFields.length > 0) {
        warnings.push(
          `RECEIPT sheet missing required column(s): ${receiptMeta.missingRequiredFields.join(', ')}.`
        );
      }

      for (let r = detected.headerRowNumber + 1; r <= receiptWs.rowCount; r += 1) {
        const row = receiptWs.getRow(r);
        const allText = [];
        for (let c = 1; c <= Math.min(20, receiptWs.columnCount); c += 1) {
          allText.push(cellToString(row.getCell(c).value));
        }
        if (allText.every((t) => !t)) continue;
        if (isSummaryRowText(allText)) continue;

        const rawQty = detected.cols.quantity
          ? cellToNumber(row.getCell(detected.cols.quantity).value)
          : null;
        if (rawQty === null || rawQty === 0) continue;

        const txDate = detected.cols.date
          ? normalizeExcelDate(row.getCell(detected.cols.date).value, todayISO())
          : todayISO();
        const invoiceNumber = detected.cols.invoice
          ? cellToString(row.getCell(detected.cols.invoice).value).slice(
              0,
              SCHEMA_LIMITS.INVOICE_MAX
            )
          : '';
        const supplier = detected.cols.supplier
          ? cellToString(row.getCell(detected.cols.supplier).value).slice(
              0,
              SCHEMA_LIMITS.SUPPLIER_MAX
            )
          : '';
        const typeStr = detected.cols.entryType
          ? cellToString(row.getCell(detected.cols.entryType).value).toLowerCase()
          : '';
        const remarks = detected.cols.remarks
          ? cellToString(row.getCell(detected.cols.remarks).value).slice(
              0,
              SCHEMA_LIMITS.REMARKS_MAX
            )
          : '';

        const isOpening =
          typeStr.includes('opening') ||
          invoiceNumber.toLowerCase().includes('opening') ||
          remarks.toLowerCase().includes('opening');
        const entryType = isOpening ? 'opening' : rawQty < 0 ? 'adjustment' : 'addition';
        const supplierOrRef = [supplier, invoiceNumber].filter(Boolean).join(' · ').slice(0, SCHEMA_LIMITS.SUPPLIER_MAX);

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
          entryLabel:
            entryType === 'opening'
              ? 'Opening Stock'
              : entryType === 'addition'
                ? 'Receipt'
                : 'Adjustment',
          sourceRowNumber: r,
          ownerUid: actor.uid,
          performedByUid: actor.uid,
          performedByEmail: actor.email,
        });
      }
      receiptMeta.rowCount = receipts.length;
    }
  }

  // 2. Parse ISSUE worksheet
  if (!issueWs) {
    warnings.push('Worksheet "ISSUE" was not found in this Excel workbook.');
  } else {
    issueMeta.found = true;
    issueMeta.actualSheetName = issueWs.name;
    issueMeta.formulasFound = collectSheetFormulas(issueWs);

    const detected = detectHeaderRowAndColumns(issueWs, 'issue');
    if (!detected) {
      warnings.push(
        `Could not auto-detect header columns in "${issueWs.name}" worksheet.`
      );
    } else {
      issueMeta.headerRowNumber = detected.headerRowNumber;
      issueMeta.detectedColumns = detected.colLabels;
      if (!detected.cols.date) issueMeta.missingRequiredFields.push('Issue Date');
      if (!detected.cols.quantity) issueMeta.missingRequiredFields.push('Diesel Quantity');
      if (!detected.cols.equipment && !detected.cols.vehicle && !detected.cols.combinedEqVeh) {
        issueMeta.missingRequiredFields.push('Equipment / Vehicle Number');
      }
      if (issueMeta.missingRequiredFields.length > 0) {
        warnings.push(
          `ISSUE sheet missing required column(s): ${issueMeta.missingRequiredFields.join(', ')}.`
        );
      }

      for (let r = detected.headerRowNumber + 1; r <= issueWs.rowCount; r += 1) {
        const row = issueWs.getRow(r);
        const allText = [];
        for (let c = 1; c <= Math.min(20, issueWs.columnCount); c += 1) {
          allText.push(cellToString(row.getCell(c).value));
        }
        if (allText.every((t) => !t)) continue;
        if (isSummaryRowText(allText)) continue;

        const rawQty = detected.cols.quantity
          ? cellToNumber(row.getCell(detected.cols.quantity).value)
          : null;
        if (rawQty === null || rawQty <= 0) continue;

        const txDate = detected.cols.date
          ? normalizeExcelDate(row.getCell(detected.cols.date).value, todayISO())
          : todayISO();

        let eq = detected.cols.equipment
          ? cellToString(row.getCell(detected.cols.equipment).value)
          : '';
        let veh = detected.cols.vehicle
          ? cellToString(row.getCell(detected.cols.vehicle).value)
          : '';

        if ((!eq || !veh) && detected.cols.combinedEqVeh) {
          const split = splitCombinedEqVeh(
            cellToString(row.getCell(detected.cols.combinedEqVeh).value)
          );
          if (!eq) eq = split.equipmentNumber;
          if (!veh) veh = split.vehicleNumber;
        }

        if (!eq && !veh) {
          warnings.push(`ISSUE row ${r} skipped: missing Equipment/Vehicle identifier.`);
          continue;
        }

        // Resolve 1-to-1 pair from master if one side is present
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

        const meter = detected.cols.meter
          ? cellToString(row.getCell(detected.cols.meter).value).slice(
              0,
              SCHEMA_LIMITS.METER_MAX
            )
          : '';
        const remarks = detected.cols.remarks
          ? cellToString(row.getCell(detected.cols.remarks).value).slice(
              0,
              SCHEMA_LIMITS.REMARKS_MAX
            )
          : '';

        issues.push({
          id: generateId('tmp_di'),
          transactionDate: txDate,
          mappingId: matchedMap?.id || `tmp_asset_${generateId('map')}`,
          equipmentNumber: eq.slice(0, SCHEMA_LIMITS.CODE_MAX),
          vehicleNumber: veh.slice(0, SCHEMA_LIMITS.CODE_MAX),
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
      }
      issueMeta.rowCount = issues.length;
    }
  }

  // 3. Parse CREDIT NOTE worksheet
  if (!cnWs) {
    warnings.push('Worksheet "CREDIT NOTE" was not found in this Excel workbook.');
  } else {
    cnMeta.found = true;
    cnMeta.actualSheetName = cnWs.name;
    cnMeta.formulasFound = collectSheetFormulas(cnWs);

    const detected = detectHeaderRowAndColumns(cnWs, 'creditNote');
    if (!detected) {
      warnings.push(
        `Could not auto-detect header columns in "${cnWs.name}" worksheet.`
      );
    } else {
      cnMeta.headerRowNumber = detected.headerRowNumber;
      cnMeta.detectedColumns = detected.colLabels;
      if (!detected.cols.date) cnMeta.missingRequiredFields.push('Credit Note Date');
      if (!detected.cols.quantity && !detected.cols.amount) {
        cnMeta.missingRequiredFields.push('Quantity or Amount');
      }
      if (cnMeta.missingRequiredFields.length > 0) {
        warnings.push(
          `CREDIT NOTE sheet missing column(s): ${cnMeta.missingRequiredFields.join(', ')}.`
        );
      }

      let hasAmbiguousPositiveCn = false;

      for (let r = detected.headerRowNumber + 1; r <= cnWs.rowCount; r += 1) {
        const row = cnWs.getRow(r);
        const allText = [];
        for (let c = 1; c <= Math.min(20, cnWs.columnCount); c += 1) {
          allText.push(cellToString(row.getCell(c).value));
        }
        if (allText.every((t) => !t)) continue;
        if (isSummaryRowText(allText)) continue;

        const qtyCell = detected.cols.quantity ? row.getCell(detected.cols.quantity) : null;
        const rawQty = qtyCell ? cellToNumber(qtyCell.value) : null;
        const rawAmount = detected.cols.amount
          ? cellToNumber(row.getCell(detected.cols.amount).value)
          : null;

        if ((rawQty === null || rawQty === 0) && (rawAmount === null || rawAmount === 0)) {
          continue;
        }

        const txDate = detected.cols.date
          ? normalizeExcelDate(row.getCell(detected.cols.date).value, todayISO())
          : todayISO();
        const creditNoteNumber = detected.cols.cnNumber
          ? cellToString(row.getCell(detected.cols.cnNumber).value).slice(0, 60)
          : '';
        const linkedReceiptRef = detected.cols.receiptRef
          ? cellToString(row.getCell(detected.cols.receiptRef).value).slice(0, 60)
          : '';
        const supplier = detected.cols.supplier
          ? cellToString(row.getCell(detected.cols.supplier).value).slice(0, 120)
          : '';
        const typeText = detected.cols.effectType
          ? cellToString(row.getCell(detected.cols.effectType).value)
          : '';
        const remarks = detected.cols.remarks
          ? cellToString(row.getCell(detected.cols.remarks).value).slice(
              0,
              SCHEMA_LIMITS.REMARKS_MAX
            )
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
                cnMeta.formulasFound,
                allWorkbookFormulas
              );

        if (qtyVal > 0 && effect === 'neutral') {
          hasAmbiguousPositiveCn = true;
        }

        const absQty = roundQty(Math.abs(qtyVal));
        const signedQuantity =
          effect === 'deduction'
            ? -absQty
            : effect === 'addition'
              ? absQty
              : 0;

        // Match against RECEIPT rows strictly by normalized reference/invoice number (no double counting)
        const refNorm = linkedReceiptRef
          ? linkedReceiptRef.trim().toUpperCase()
          : '';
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
          warnings.push(
            `Credit Note row ${r} (${creditNoteNumber || 'No CN#'}) references receipt "${linkedReceiptRef}" which was not found in RECEIPT.`
          );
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
      }

      if (hasAmbiguousPositiveCn) {
        warnings.push(
          'CREDIT NOTE contains positive litre values without an explicit workbook subtraction/addition formula or return label. Net fuel impact defaulted to 0 L until verified in the Credit Note table.'
        );
      }
      cnMeta.rowCount = creditNotes.length;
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

  // Formula: Opening Balance + Receipts + Credit Note Adjustment (+ Stock Adj) - Issues
  const closingBalance = roundQty(
    openingBalance + totalReceipts + totalStockAdjustments + creditNoteAdjustment - totalIssues
  );

  // Assign chronological running balances cleanly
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
    totalAdded: roundQty(totalReceipts + Math.max(0, totalStockAdjustments + creditNoteAdjustment)),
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
  detected: ColumnMapResult,
  rows: Record<string, string | number | null | undefined>[]
) {
  const headerRow = detected.headerRowNumber;
  const firstDataRow = headerRow + 1;

  // Locate first summary row after headerRow so we don't clobber totals/formulas
  let summaryRowIdx: number | null = null;
  for (let r = firstDataRow; r <= ws.rowCount; r += 1) {
    const row = ws.getRow(r);
    const texts: string[] = [];
    for (let c = 1; c <= Math.min(20, ws.columnCount); c += 1) {
      texts.push(cellToString(row.getCell(c).value));
    }
    if (isSummaryRowText(texts)) {
      summaryRowIdx = r;
      break;
    }
  }

  const existingDataCapacity =
    summaryRowIdx !== null
      ? Math.max(0, summaryRowIdx - firstDataRow)
      : Math.max(0, ws.rowCount - headerRow);

  // If new data exceeds capacity before summary row, insert rows and preserve template style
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
      for (const colIdx of Object.values(detected.cols)) {
        const cell = targetRow.getCell(colIdx);
        cell.value = null;
      }
      continue;
    }

    for (const [field, colIdx] of Object.entries(detected.cols)) {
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

  // Update simple SUM(ColStart:ColEnd) formulas on summaryRowIdx if it exists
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

export async function buildUpdatedDieselWorkbook(
  session: DieselWorkbookSession,
  receipts: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[]
): Promise<{ buffer: ArrayBuffer; fileName: string }> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(session.sourceBuffer.slice(0));

  const receiptWs = matchWorksheetByCanonical(workbook.worksheets, 'receipt');
  if (receiptWs) {
    const det = detectHeaderRowAndColumns(receiptWs, 'receipt');
    if (det) {
      const sorted = [...receipts].sort((a, b) =>
        a.transactionDate.localeCompare(b.transactionDate)
      );
      writeRowsPreservingSheetLayout(
        receiptWs,
        det,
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
  }

  const issueWs = matchWorksheetByCanonical(workbook.worksheets, 'issue');
  if (issueWs) {
    const det = detectHeaderRowAndColumns(issueWs, 'issue');
    if (det) {
      const sorted = [...issues].sort((a, b) =>
        a.transactionDate.localeCompare(b.transactionDate)
      );
      writeRowsPreservingSheetLayout(
        issueWs,
        det,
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

  const cnWs = matchWorksheetByCanonical(workbook.worksheets, 'creditNote');
  if (cnWs) {
    const det = detectHeaderRowAndColumns(cnWs, 'creditNote');
    if (det) {
      const sorted = [...creditNotes].sort((a, b) =>
        a.transactionDate.localeCompare(b.transactionDate)
      );
      writeRowsPreservingSheetLayout(
        cnWs,
        det,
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

  const sorted = [...entries].sort((a, b) => a.transactionDate.localeCompare(b.transactionDate));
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

  const sorted = [...issues].sort((a, b) => a.transactionDate.localeCompare(b.transactionDate));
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
    wb.worksheets.find((ws) => /equipment/i.test(ws.name)) || wb.worksheets[0];
  if (!targetWs) {
    return { rows: [], warnings: ['No worksheet found in uploaded Excel file.'] };
  }

  let headerRow = 1;
  let eqCol = 0;
  let vehCol = 0;
  let descCol = 0;
  let bestScore = 0;

  for (let r = 1; r <= Math.min(20, targetWs.rowCount || 20); r += 1) {
    const row = targetWs.getRow(r);
    let score = 0;
    let cEq = 0;
    let cVeh = 0;
    let cDesc = 0;
    for (let c = 1; c <= Math.min(30, targetWs.columnCount || 20); c += 1) {
      const clean = normHeader(cellToString(row.getCell(c).value));
      if (!clean) continue;
      if (!cEq && (clean === 'equipment number' || clean === 'equipment no' || clean.includes('equipment'))) {
        cEq = c;
        score += 3;
      } else if (!cVeh && (clean === 'vehicle number' || clean === 'vehicle no' || clean.includes('vehicle'))) {
        cVeh = c;
        score += 3;
      } else if (!cDesc && (clean.includes('desc') || clean.includes('model') || clean.includes('remarks'))) {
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
      warnings.push(`Row ${r} skipped: requires both Equipment Number and Vehicle Number.`);
      continue;
    }
    rows.push({ equipmentNumber: eq, vehicleNumber: veh, description: desc });
  }

  return { rows, warnings };
}
