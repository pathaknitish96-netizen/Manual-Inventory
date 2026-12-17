import { generateId, normalizeCodeKey, roundQty } from './dateFilter';
import { recomputeWorkbookReconciliation } from './dieselWorkbookProcessor';
import {
  SCHEMA_LIMITS,
  type CreditNoteEffect,
  type DieselCreditNoteRecord,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type DieselWorkbookSession,
  type EquipmentVehicleMapping,
  type StockMovementType,
} from '../types/inventory';

export interface TemporaryDieselState {
  sessionMode: 'temporary' | 'permanent';
  dieselActive: boolean;
  dieselLedger: DieselLedger | null;
  dieselStockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  workbookSession: DieselWorkbookSession | null;
  mappingsActive: boolean;
  mappings: EquipmentVehicleMapping[];
}

export function createEmptyTemporaryState(
  sessionMode: 'temporary' | 'permanent' = 'permanent'
): TemporaryDieselState {
  return {
    sessionMode,
    dieselActive: false,
    dieselLedger: null,
    dieselStockEntries: [],
    dieselIssues: [],
    creditNotes: [],
    workbookSession: null,
    mappingsActive: false,
    mappings: [],
  };
}

export function hasAnyTemporaryData(state: TemporaryDieselState): boolean {
  return state.dieselActive || state.mappingsActive || state.workbookSession !== null;
}

export function recomputeDieselLedgerFromRecords(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  actorUid: string
): {
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
} {
  const res = recomputeWorkbookReconciliation(entries, issues, creditNotes, actorUid);
  return {
    ledger: res.ledger,
    entries: res.receiptsWithBalances,
    issues: res.issuesWithBalances,
  };
}

export function aggregateDieselLedgers(
  ledgers: DieselLedger[],
  preferredOwnerUid?: string
): DieselLedger | null {
  const operational = ledgers.filter((l) => l.id !== 'main');
  if (operational.length === 0) return null;
  if (operational.length === 1) return operational[0];

  let openingStock = 0;
  let totalAdded = 0;
  let totalIssued = 0;
  let availableBalance = 0;
  for (const l of operational) {
    openingStock = roundQty(openingStock + Number(l.openingStock || 0));
    totalAdded = roundQty(totalAdded + Number(l.totalAdded || 0));
    totalIssued = roundQty(totalIssued + Number(l.totalIssued || 0));
    availableBalance = roundQty(availableBalance + Number(l.availableBalance || 0));
  }

  const preferred = preferredOwnerUid
    ? operational.find((l) => l.id === preferredOwnerUid || l.ownerUid === preferredOwnerUid)
    : undefined;

  return {
    id: preferred?.id || operational[0].id,
    openingStock,
    totalAdded,
    totalIssued,
    availableBalance,
    ownerUid: preferredOwnerUid || preferred?.ownerUid || operational[0].ownerUid,
    updatedBy: preferred?.updatedBy || operational[0].updatedBy,
    updatedAt: preferred?.updatedAt || operational[0].updatedAt,
  };
}

export function calculateDieselBalanceFormula(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  _fallbackLedger?: DieselLedger | null
): {
  openingStock: number;
  totalReceipts: number;
  creditNoteAdjustment: number;
  totalIssued: number;
  closingBalance: number;
} {
  void _fallbackLedger;

  let openingStock = 0;
  let totalReceipts = 0;
  let totalStockAdj = 0;
  for (const e of entries) {
    const q = Number(e.quantity || 0);
    if (!Number.isFinite(q)) continue;
    if (e.entryType === 'opening') {
      if (q > 0) openingStock = roundQty(openingStock + q);
    } else if (e.entryType === 'addition') {
      totalReceipts = roundQty(totalReceipts + q);
    } else {
      totalStockAdj = roundQty(totalStockAdj + q);
    }
  }
  const creditNet = roundQty(
    creditNotes.reduce((sum, cn) => sum + Number(cn.signedQuantity || 0), 0)
  );
  const creditNoteAdjustment = roundQty(creditNet + totalStockAdj);
  const totalIssued = roundQty(
    issues.reduce((sum, i) => sum + Number(i.quantity || 0), 0)
  );
  const closingBalance = roundQty(
    openingStock + totalReceipts + creditNoteAdjustment - totalIssued
  );

  return {
    openingStock,
    totalReceipts,
    creditNoteAdjustment,
    totalIssued,
    closingBalance,
  };
}

export interface OpeningBalanceAuditSummary {
  openingEntries: DieselStockEntry[];
  totalAuthorizedOpening: number;
  unbackedLedgers: DieselLedger[];
}

export interface DieselLedgerDiscrepancy {
  ledger: DieselLedger;
  unbackedOpening: boolean;
  unbackedAdded: boolean;
  unbackedIssued: boolean;
  unbackedBalance: boolean;
}

export function auditDieselLedgerDiscrepancies(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  ledgers: DieselLedger[],
  isTemporaryMode: boolean
): DieselLedgerDiscrepancy[] {
  if (isTemporaryMode) return [];

  const discrepancies: DieselLedgerDiscrepancy[] = [];
  for (const l of ledgers) {
    const ownerId = l.ownerUid || l.id || '';
    const isMain = l.id === 'main';
    const ownerOpeningEntries = entries.filter(
      (e) =>
        e.entryType === 'opening' &&
        Number(e.quantity || 0) > 0 &&
        !!e.performedByUid &&
        (isMain ? false : !e.ownerUid || !ownerId || e.ownerUid === ownerId)
    );
    const ownerReceipts = entries.filter(
      (e) =>
        e.entryType !== 'opening' &&
        (isMain ? false : !e.ownerUid || !ownerId || e.ownerUid === ownerId)
    );
    const ownerIssues = issues.filter((i) =>
      isMain ? false : !i.ownerUid || !ownerId || i.ownerUid === ownerId
    );

    const ledgerOpening = roundQty(Number(l.openingStock || 0));
    const ledgerAdded = roundQty(Number(l.totalAdded || 0));
    const ledgerIssued = roundQty(Number(l.totalIssued || 0));
    const ledgerBalance = roundQty(Number(l.availableBalance || 0));

    const savedOpening = roundQty(
      ownerOpeningEntries.reduce((sum, e) => sum + Number(e.quantity || 0), 0)
    );
    const savedAdded = roundQty(
      ownerReceipts.reduce(
        (sum, e) => sum + (Number(e.quantity || 0) > 0 ? Number(e.quantity || 0) : 0),
        0
      )
    );
    const savedIssued = roundQty(
      ownerIssues.reduce((sum, i) => sum + Number(i.quantity || 0), 0)
    );

    const unbackedOpening = ledgerOpening > 0 && (isMain || savedOpening === 0);
    const unbackedAdded = ledgerAdded > 0 && (isMain || savedAdded === 0);
    const unbackedIssued = ledgerIssued > 0 && (isMain || savedIssued === 0);
    const unbackedBalance =
      ledgerBalance > 0 && (isMain || (savedOpening === 0 && savedAdded === 0));

    if (unbackedOpening || unbackedAdded || unbackedIssued || unbackedBalance) {
      discrepancies.push({
        ledger: l,
        unbackedOpening,
        unbackedAdded,
        unbackedIssued,
        unbackedBalance,
      });
    }
  }
  return discrepancies;
}

export function auditOpeningBalanceSources(
  entries: DieselStockEntry[],
  ledgers: DieselLedger[],
  isTemporaryMode: boolean
): OpeningBalanceAuditSummary {
  const openingEntries = entries.filter(
    (e) =>
      e.entryType === 'opening' &&
      Number.isFinite(Number(e.quantity)) &&
      Number(e.quantity) > 0 &&
      (isTemporaryMode || !!e.performedByUid)
  );

  const totalAuthorizedOpening = roundQty(
    openingEntries.reduce((sum, e) => sum + Number(e.quantity || 0), 0)
  );

  if (isTemporaryMode) {
    return { openingEntries, totalAuthorizedOpening, unbackedLedgers: [] };
  }

  const unbackedLedgers = auditDieselLedgerDiscrepancies(
    entries,
    [],
    ledgers,
    isTemporaryMode
  )
    .filter((d) => d.unbackedOpening)
    .map((d) => d.ledger);

  return { openingEntries, totalAuthorizedOpening, unbackedLedgers };
}

export function resyncCreditNotesWithReceipts(
  entries: DieselStockEntry[],
  creditNotes: DieselCreditNoteRecord[]
): DieselCreditNoteRecord[] {
  return creditNotes.map((cn) => {
    const refNorm = (cn.linkedReceiptRef || '').trim().toUpperCase();
    if (!refNorm) {
      return { ...cn, matchedReceiptId: undefined, matchStatus: 'missing_reference' };
    }
    const matched = entries.find(
      (rec) =>
        (rec.invoiceNumber && rec.invoiceNumber.trim().toUpperCase() === refNorm) ||
        (rec.supplierOrRef && rec.supplierOrRef.trim().toUpperCase().includes(refNorm))
    );
    return {
      ...cn,
      matchedReceiptId: matched?.id,
      matchStatus: matched ? 'matched' : 'unmatched',
    };
  });
}

export function recordDieselStockInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  input: {
    transactionDate: string;
    entryType: StockMovementType;
    quantity: number;
    supplier?: string;
    invoiceNumber?: string;
    supplierOrRef?: string;
    remarks: string;
  },
  actor: { uid: string; email: string }
): {
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  availableBalance: number;
} {
  const qty = roundQty(input.quantity);
  if (!Number.isFinite(qty) || (input.entryType !== 'adjustment' && qty <= 0) || qty === 0) {
    throw new Error('Enter a valid diesel quantity.');
  }

  const existingOpening = entries.some((e) => e.entryType === 'opening');
  if (input.entryType === 'opening' && existingOpening) {
    throw new Error('Opening Diesel Stock is already entered in this session.');
  }

  const supplier = (input.supplier || '').trim().slice(0, SCHEMA_LIMITS.SUPPLIER_MAX);
  const invoiceNumber = (input.invoiceNumber || '').trim().slice(0, SCHEMA_LIMITS.INVOICE_MAX);
  const supplierOrRef =
    (input.supplierOrRef || [supplier, invoiceNumber].filter(Boolean).join(' · ')).trim();

  const entry: DieselStockEntry = {
    id: generateId('tmp_dse'),
    transactionDate: input.transactionDate,
    entryType: input.entryType,
    quantity: qty,
    balanceAfter: 0,
    supplierOrRef,
    supplier,
    invoiceNumber,
    remarks: input.remarks.trim(),
    entryLabel:
      input.entryType === 'opening'
        ? 'Opening Stock'
        : input.entryType === 'addition'
          ? 'Receipt'
          : 'Adjustment',
    ownerUid: actor.uid,
    performedByUid: actor.uid,
    performedByEmail: actor.email,
  };

  const nextEntries = [entry, ...entries];
  const syncedCns = resyncCreditNotesWithReceipts(nextEntries, creditNotes);
  const recomputed = recomputeWorkbookReconciliation(
    nextEntries,
    issues,
    syncedCns,
    actor.uid
  );
  if (recomputed.summary.closingBalance < 0) {
    throw new Error('Diesel balance cannot become negative.');
  }

  return {
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    creditNotes: syncedCns,
    availableBalance: recomputed.ledger.availableBalance,
  };
}

export function updateDieselStockInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  entryId: string,
  updates: {
    transactionDate: string;
    quantity: number;
    supplier?: string;
    invoiceNumber?: string;
    remarks: string;
  },
  actorUid: string
): {
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  availableBalance: number;
} {
  const target = entries.find((e) => e.id === entryId);
  if (!target) throw new Error('Receipt record not found.');
  const qty = roundQty(updates.quantity);
  if (!Number.isFinite(qty) || (target.entryType !== 'adjustment' && qty <= 0) || qty === 0) {
    throw new Error('Enter a valid diesel quantity.');
  }

  const supplier = (updates.supplier || '').trim().slice(0, SCHEMA_LIMITS.SUPPLIER_MAX);
  const invoiceNumber = (updates.invoiceNumber || '').trim().slice(0, SCHEMA_LIMITS.INVOICE_MAX);
  const supplierOrRef = [supplier, invoiceNumber].filter(Boolean).join(' · ');

  const nextEntries = entries.map((e) =>
    e.id === entryId
      ? {
          ...e,
          transactionDate: updates.transactionDate,
          quantity: qty,
          supplier,
          invoiceNumber,
          supplierOrRef,
          remarks: updates.remarks.trim(),
        }
      : e
  );

  const syncedCns = resyncCreditNotesWithReceipts(nextEntries, creditNotes);
  const recomputed = recomputeWorkbookReconciliation(
    nextEntries,
    issues,
    syncedCns,
    actorUid
  );
  if (recomputed.summary.closingBalance < 0) {
    throw new Error(
      `Cannot reduce receipt quantity: resulting Diesel balance (${recomputed.summary.closingBalance} L) would be negative.`
    );
  }
  return {
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    creditNotes: syncedCns,
    availableBalance: recomputed.ledger.availableBalance,
  };
}

export function deleteDieselStockInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  entryId: string,
  actorUid: string
): {
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  availableBalance: number;
} {
  const nextEntries = entries.filter((e) => e.id !== entryId);
  const syncedCns = resyncCreditNotesWithReceipts(nextEntries, creditNotes);
  const recomputed = recomputeWorkbookReconciliation(
    nextEntries,
    issues,
    syncedCns,
    actorUid
  );
  if (recomputed.summary.closingBalance < 0) {
    throw new Error(
      `Cannot delete receipt: resulting Diesel balance (${recomputed.summary.closingBalance} L) would be negative.`
    );
  }
  return {
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    creditNotes: syncedCns,
    availableBalance: recomputed.ledger.availableBalance,
  };
}

export function issueDieselInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  input: {
    transactionDate: string;
    mapping?: EquipmentVehicleMapping;
    equipmentNumber?: string;
    vehicleNumber?: string;
    quantity: number;
    meterReading: string;
    remarks: string;
  },
  actor: { uid: string; email: string }
): {
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  balanceAfter: number;
} {
  const qty = roundQty(input.quantity);
  if (!Number.isFinite(qty) || qty <= 0) {
    throw new Error('Diesel quantity must be greater than 0 L.');
  }

  const eq = (input.mapping?.equipmentNumber || input.equipmentNumber || '').trim();
  const veh = (input.mapping?.vehicleNumber ?? input.vehicleNumber ?? '').trim();
  if (!eq && !veh) {
    throw new Error('Equipment or Vehicle Number is required.');
  }

  const issue: DieselIssue = {
    id: generateId('tmp_di'),
    transactionDate: input.transactionDate,
    mappingId: input.mapping?.id || `tmp_asset_${generateId('map')}`,
    equipmentNumber: eq,
    vehicleNumber: veh,
    quantity: qty,
    balanceAfter: 0,
    meterReading: input.meterReading.trim(),
    remarks: input.remarks.trim(),
    entryLabel: 'Issue',
    ownerUid: actor.uid,
    issuedByUid: actor.uid,
    issuedByEmail: actor.email,
  };

  const nextIssues = [issue, ...issues];
  const recomputed = recomputeWorkbookReconciliation(
    entries,
    nextIssues,
    creditNotes,
    actor.uid
  );
  if (recomputed.summary.closingBalance < 0) {
    throw new Error(
      `Insufficient diesel balance. Requested ${qty} L exceeds available stock.`
    );
  }

  return {
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    balanceAfter: recomputed.ledger.availableBalance,
  };
}

export function updateDieselIssueInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  issueId: string,
  updates: {
    transactionDate: string;
    mapping?: EquipmentVehicleMapping;
    quantity: number;
    meterReading: string;
    remarks: string;
  },
  actorUid: string
): {
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  balanceAfter: number;
} {
  const qty = roundQty(updates.quantity);
  if (!Number.isFinite(qty) || qty <= 0) {
    throw new Error('Diesel quantity must be greater than 0 L.');
  }

  const nextIssues = issues.map((iss) =>
    iss.id === issueId
      ? {
          ...iss,
          transactionDate: updates.transactionDate,
          mappingId: updates.mapping ? updates.mapping.id : iss.mappingId,
          equipmentNumber: updates.mapping
            ? updates.mapping.equipmentNumber
            : iss.equipmentNumber,
          vehicleNumber: updates.mapping
            ? updates.mapping.vehicleNumber
            : iss.vehicleNumber,
          quantity: qty,
          meterReading: updates.meterReading.trim(),
          remarks: updates.remarks.trim(),
        }
      : iss
  );

  const recomputed = recomputeWorkbookReconciliation(
    entries,
    nextIssues,
    creditNotes,
    actorUid
  );
  if (recomputed.summary.closingBalance < 0) {
    throw new Error('Insufficient diesel balance for updated issue quantity.');
  }
  return {
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    balanceAfter: recomputed.ledger.availableBalance,
  };
}

export function deleteDieselIssueInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  issueId: string,
  actorUid: string
): {
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  balanceAfter: number;
} {
  const nextIssues = issues.filter((iss) => iss.id !== issueId);
  const recomputed = recomputeWorkbookReconciliation(
    entries,
    nextIssues,
    creditNotes,
    actorUid
  );
  return {
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    balanceAfter: recomputed.ledger.availableBalance,
  };
}

export function updateCreditNoteEffectInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  cnId: string,
  effect: CreditNoteEffect,
  actorUid: string
): {
  creditNotes: DieselCreditNoteRecord[];
  ledger: DieselLedger;
  availableBalance: number;
} {
  const nextCns = creditNotes.map((cn) => {
    if (cn.id !== cnId) return cn;
    const absQty = roundQty(Math.abs(cn.quantity));
    const signedQuantity =
      effect === 'deduction' ? -absQty : effect === 'addition' ? absQty : 0;
    return { ...cn, effect, signedQuantity };
  });
  const recomputed = recomputeWorkbookReconciliation(entries, issues, nextCns, actorUid);
  if (recomputed.summary.closingBalance < 0) {
    throw new Error(
      `Cannot apply Credit Note effect: resulting Diesel balance (${recomputed.summary.closingBalance} L) would be negative.`
    );
  }
  return {
    creditNotes: nextCns,
    ledger: recomputed.ledger,
    availableBalance: recomputed.ledger.availableBalance,
  };
}

export function updateCreditNoteInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  cnId: string,
  updates: {
    transactionDate: string;
    creditNoteNumber: string;
    linkedReceiptRef: string;
    supplier: string;
    quantity: number;
    amount?: number;
    effect: CreditNoteEffect;
    remarks: string;
  },
  actorUid: string
): {
  creditNotes: DieselCreditNoteRecord[];
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  availableBalance: number;
} {
  const absQty = roundQty(Math.abs(Number(updates.quantity)));
  if (!Number.isFinite(absQty) || absQty < 0) {
    throw new Error('Enter a valid non-negative Credit Note quantity in Litres.');
  }
  const signedQuantity =
    updates.effect === 'deduction'
      ? -absQty
      : updates.effect === 'addition'
        ? absQty
        : 0;

  const rawNextCns = creditNotes.map((cn) =>
    cn.id === cnId
      ? {
          ...cn,
          transactionDate: updates.transactionDate,
          creditNoteNumber: updates.creditNoteNumber.trim().slice(0, 60),
          linkedReceiptRef: updates.linkedReceiptRef.trim().slice(0, 60),
          supplier: updates.supplier.trim().slice(0, SCHEMA_LIMITS.SUPPLIER_MAX),
          quantity: absQty,
          amount:
            updates.amount !== undefined && Number.isFinite(updates.amount)
              ? roundQty(updates.amount)
              : undefined,
          effect: updates.effect,
          signedQuantity,
          remarks: updates.remarks.trim().slice(0, SCHEMA_LIMITS.REMARKS_MAX),
        }
      : cn
  );

  const syncedCns = resyncCreditNotesWithReceipts(entries, rawNextCns);
  const recomputed = recomputeWorkbookReconciliation(
    entries,
    issues,
    syncedCns,
    actorUid
  );
  if (recomputed.summary.closingBalance < 0) {
    throw new Error(
      `Cannot update Credit Note: resulting Diesel balance (${recomputed.summary.closingBalance} L) would be negative.`
    );
  }
  return {
    creditNotes: syncedCns,
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    availableBalance: recomputed.ledger.availableBalance,
  };
}

export function deleteCreditNoteInMemory(
  entries: DieselStockEntry[],
  issues: DieselIssue[],
  creditNotes: DieselCreditNoteRecord[],
  cnId: string,
  actorUid: string
): {
  creditNotes: DieselCreditNoteRecord[];
  ledger: DieselLedger;
  entries: DieselStockEntry[];
  issues: DieselIssue[];
  availableBalance: number;
} {
  const nextCns = creditNotes.filter((cn) => cn.id !== cnId);
  const recomputed = recomputeWorkbookReconciliation(entries, issues, nextCns, actorUid);
  if (recomputed.summary.closingBalance < 0) {
    throw new Error(
      `Cannot delete Credit Note: resulting Diesel balance (${recomputed.summary.closingBalance} L) would be negative.`
    );
  }
  return {
    creditNotes: nextCns,
    ledger: recomputed.ledger,
    entries: recomputed.receiptsWithBalances,
    issues: recomputed.issuesWithBalances,
    availableBalance: recomputed.ledger.availableBalance,
  };
}

export function upsertMappingsInMemory(
  baseMappings: EquipmentVehicleMapping[],
  incoming: { equipmentNumber: string; vehicleNumber: string; description: string }[],
  actorUid: string
): { mappings: EquipmentVehicleMapping[]; created: number; updated: number; conflicts: string[] } {
  const list = [...baseMappings];
  let created = 0;
  let updated = 0;
  const conflicts: string[] = [];

  for (const row of incoming) {
    const eq = row.equipmentNumber.trim().slice(0, SCHEMA_LIMITS.CODE_MAX);
    const veh = row.vehicleNumber.trim().slice(0, SCHEMA_LIMITS.CODE_MAX);
    const desc = row.description.trim().slice(0, SCHEMA_LIMITS.SHORT_DESC_MAX);
    if (!eq || !veh) continue;
    const eqKey = normalizeCodeKey(eq);
    const vehKey = normalizeCodeKey(veh);

    const byEq = list.findIndex((m) => normalizeCodeKey(m.equipmentNumber) === eqKey);
    const byVeh = list.findIndex((m) => normalizeCodeKey(m.vehicleNumber) === vehKey);

    if (byEq >= 0 && byEq === byVeh) {
      list[byEq] = { ...list[byEq], equipmentNumber: eq, vehicleNumber: veh, description: desc };
      updated += 1;
    } else if (byEq < 0 && byVeh < 0) {
      list.push({
        id: generateId('tmp_eqv'),
        equipmentNumber: eq,
        vehicleNumber: veh,
        equipmentKey: eqKey,
        vehicleKey: vehKey,
        description: desc,
        ownerUid: actorUid,
        createdBy: actorUid,
      });
      created += 1;
    } else {
      conflicts.push(`${eq} ↔ ${veh} conflicts with an existing 1-to-1 pair.`);
    }
  }

  return { mappings: list, created, updated, conflicts };
}
