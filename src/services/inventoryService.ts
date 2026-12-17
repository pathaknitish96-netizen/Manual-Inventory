import type { User } from 'firebase/auth';
import {
  deleteDoc,
  doc,
  getDoc,
  getDocFromServer,
  runTransaction,
  serverTimestamp,
  setDoc,
  updateDoc,
} from 'firebase/firestore';
import { generateId, normalizeCodeKey, roundQty } from '../lib/dateFilter';
import {
  BOOTSTRAPPED_ADMIN_EMAIL,
  db,
  handleFirestoreError,
  OperationType,
} from '../lib/firebase';
import {
  SCHEMA_LIMITS,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type EquipmentVehicleMapping,
  type StockMovementType,
  type UserAccountStatus,
  type UserProfile,
  type UserRole,
} from '../types/inventory';

function clampStr(val: string, max: number): string {
  return val.trim().slice(0, max);
}

export function scopedIndexId(ownerUid: string, codeKey: string): string {
  return `${ownerUid}__${codeKey}`.slice(0, 128);
}

export async function ensureUserProfile(user: User): Promise<UserProfile> {
  const userRef = doc(db, 'users', user.uid);
  try {
    let snap;
    try {
      snap = await getDocFromServer(userRef);
    } catch {
      snap = await getDoc(userRef);
    }

    if (snap.exists()) {
      const data = snap.data() as UserProfile;
      if (user.emailVerified) {
        void updateDoc(userRef, {
          lastActiveAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        }).catch(() => {
          // Ignore if live rules have not yet enabled self lastActiveAt updates
        });
      }
      return data;
    }

    const isBootstrap =
      user.emailVerified &&
      user.email?.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL.toLowerCase();
    const profilePayload = {
      uid: user.uid,
      email: clampStr(user.email || 'unknown@example.com', SCHEMA_LIMITS.EMAIL_MAX),
      displayName: clampStr(
        user.displayName || user.email?.split('@')[0] || 'Site Staff',
        SCHEMA_LIMITS.NAME_MAX
      ),
      role: (isBootstrap ? 'master_admin' : 'pending') as UserRole,
      active: isBootstrap,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    };
    await setDoc(userRef, profilePayload);
    const createdSnap = await getDocFromServer(userRef);
    return createdSnap.data() as UserProfile;
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, `users/${user.uid}`);
  }
}

export async function updateUserRoleAndStatus(
  uid: string,
  role: UserRole,
  active: boolean,
  displayName: string,
  status?: UserAccountStatus,
  allowedOwnerUids?: string[]
): Promise<void> {
  const userRef = doc(db, 'users', uid);
  const resolvedActive = role === 'pending' ? false : active;
  const resolvedStatus: UserAccountStatus =
    status ||
    (role === 'pending'
      ? 'pending'
      : resolvedActive
        ? 'approved'
        : 'inactive');

  const scopedAllowed =
    role === 'admin' || role === 'viewer'
      ? Array.from(
          new Set(
            (allowedOwnerUids || [])
              .map((id) => id.trim())
              .filter((id) => id && id !== uid && SCHEMA_LIMITS.KEY_PATTERN.test(id))
          )
        ).slice(0, SCHEMA_LIMITS.ALLOWED_OWNERS_MAX)
      : [];

  try {
    await updateDoc(userRef, {
      role,
      active: resolvedActive,
      status: resolvedStatus,
      displayName: clampStr(displayName, SCHEMA_LIMITS.NAME_MAX),
      allowedOwnerUids: scopedAllowed,
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, `users/${uid}`);
  }
}

export async function addEquipmentVehicleMapping(
  input: { equipmentNumber: string; vehicleNumber: string; description?: string },
  uid: string,
  ownerUidOverride?: string
): Promise<void> {
  const equipmentNumber = clampStr(input.equipmentNumber, SCHEMA_LIMITS.CODE_MAX);
  const vehicleNumber = clampStr(input.vehicleNumber, SCHEMA_LIMITS.CODE_MAX);
  const description = clampStr(input.description || '', SCHEMA_LIMITS.SHORT_DESC_MAX);
  if (!equipmentNumber || !vehicleNumber) {
    throw new Error('Both Equipment Number and Vehicle Number are required.');
  }

  const ownerUid = ownerUidOverride || uid;
  const equipmentKey = normalizeCodeKey(equipmentNumber);
  const vehicleKey = normalizeCodeKey(vehicleNumber);
  const mappingId = generateId('eqv');

  const mappingRef = doc(db, 'equipmentVehicles', mappingId);
  const eqIdxRef = doc(db, 'equipmentIndex', scopedIndexId(ownerUid, equipmentKey));
  const vehIdxRef = doc(db, 'vehicleIndex', scopedIndexId(ownerUid, vehicleKey));

  try {
    await runTransaction(db, async (tx) => {
      const [eqSnap, vehSnap] = await Promise.all([tx.get(eqIdxRef), tx.get(vehIdxRef)]);
      if (eqSnap.exists()) {
        throw new Error(`Equipment Number "${equipmentNumber}" is already mapped.`);
      }
      if (vehSnap.exists()) {
        throw new Error(`Vehicle Number "${vehicleNumber}" is already mapped.`);
      }

      tx.set(mappingRef, {
        equipmentNumber,
        vehicleNumber,
        equipmentKey,
        vehicleKey,
        description,
        ownerUid,
        createdBy: uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      tx.set(eqIdxRef, {
        mappingId,
        code: equipmentNumber,
        ownerUid,
        updatedAt: serverTimestamp(),
      });
      tx.set(vehIdxRef, {
        mappingId,
        code: vehicleNumber,
        ownerUid,
        updatedAt: serverTimestamp(),
      });
    });
  } catch (error) {
    if (error instanceof Error && error.message.includes('already mapped')) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, 'equipmentVehicles');
  }
}

export async function updateEquipmentVehicleMapping(
  existing: EquipmentVehicleMapping,
  input: { equipmentNumber: string; vehicleNumber: string; description?: string }
): Promise<void> {
  const equipmentNumber = clampStr(input.equipmentNumber, SCHEMA_LIMITS.CODE_MAX);
  const vehicleNumber = clampStr(input.vehicleNumber, SCHEMA_LIMITS.CODE_MAX);
  const description = clampStr(input.description || '', SCHEMA_LIMITS.SHORT_DESC_MAX);
  if (!equipmentNumber || !vehicleNumber) {
    throw new Error('Both Equipment Number and Vehicle Number are required.');
  }
  if (!existing.ownerUid) {
    throw new Error(
      'This legacy equipment mapping is missing an owner ID (ownerUid). Delete and re-add the pair to update it.'
    );
  }

  const ownerUid = existing.ownerUid;
  const newEqKey = normalizeCodeKey(equipmentNumber);
  const newVehKey = normalizeCodeKey(vehicleNumber);
  const mappingRef = doc(db, 'equipmentVehicles', existing.id);
  const oldEqIdxRef = doc(db, 'equipmentIndex', scopedIndexId(ownerUid, existing.equipmentKey));
  const newEqIdxRef = doc(db, 'equipmentIndex', scopedIndexId(ownerUid, newEqKey));
  const oldVehIdxRef = doc(db, 'vehicleIndex', scopedIndexId(ownerUid, existing.vehicleKey));
  const newVehIdxRef = doc(db, 'vehicleIndex', scopedIndexId(ownerUid, newVehKey));

  try {
    await runTransaction(db, async (tx) => {
      if (newEqKey !== existing.equipmentKey) {
        const newEqIdxSnap = await tx.get(newEqIdxRef);
        if (newEqIdxSnap.exists()) {
          throw new Error(`Equipment Number "${equipmentNumber}" is already mapped.`);
        }
      }
      if (newVehKey !== existing.vehicleKey) {
        const newVehIdxSnap = await tx.get(newVehIdxRef);
        if (newVehIdxSnap.exists()) {
          throw new Error(`Vehicle Number "${vehicleNumber}" is already mapped.`);
        }
      }

      if (newEqKey !== existing.equipmentKey) {
        tx.delete(oldEqIdxRef);
        tx.set(newEqIdxRef, {
          mappingId: existing.id,
          code: equipmentNumber,
          ownerUid,
          updatedAt: serverTimestamp(),
        });
      } else {
        tx.set(newEqIdxRef, {
          mappingId: existing.id,
          code: equipmentNumber,
          ownerUid,
          updatedAt: serverTimestamp(),
        });
      }

      if (newVehKey !== existing.vehicleKey) {
        tx.delete(oldVehIdxRef);
        tx.set(newVehIdxRef, {
          mappingId: existing.id,
          code: vehicleNumber,
          ownerUid,
          updatedAt: serverTimestamp(),
        });
      } else {
        tx.set(newVehIdxRef, {
          mappingId: existing.id,
          code: vehicleNumber,
          ownerUid,
          updatedAt: serverTimestamp(),
        });
      }

      tx.update(mappingRef, {
        equipmentNumber,
        vehicleNumber,
        equipmentKey: newEqKey,
        vehicleKey: newVehKey,
        description,
        updatedAt: serverTimestamp(),
      });
    });
  } catch (error) {
    if (error instanceof Error && error.message.includes('already mapped')) {
      throw error;
    }
    handleFirestoreError(error, OperationType.UPDATE, `equipmentVehicles/${existing.id}`);
  }
}

export async function deleteEquipmentVehicleMapping(
  mapping: EquipmentVehicleMapping
): Promise<void> {
  const eqIdxId = mapping.ownerUid
    ? scopedIndexId(mapping.ownerUid, mapping.equipmentKey)
    : mapping.equipmentKey;
  const vehIdxId = mapping.ownerUid
    ? scopedIndexId(mapping.ownerUid, mapping.vehicleKey)
    : mapping.vehicleKey;

  try {
    await runTransaction(db, async (tx) => {
      tx.delete(doc(db, 'equipmentVehicles', mapping.id));
      tx.delete(doc(db, 'equipmentIndex', eqIdxId));
      tx.delete(doc(db, 'vehicleIndex', vehIdxId));
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, `equipmentVehicles/${mapping.id}`);
  }
}

export async function importEquipmentVehicleMappingsBulk(
  rows: { equipmentNumber: string; vehicleNumber: string; description: string }[],
  user: User,
  ownerUidOverride?: string
): Promise<{ created: number; updated: number; skipped: number; errors: string[] }> {
  const summary = { created: 0, updated: 0, skipped: 0, errors: [] as string[] };
  const ownerUid = ownerUidOverride || user.uid;
  const seenPairs = new Set<string>();

  for (const row of rows) {
    const equipmentNumber = clampStr(row.equipmentNumber, SCHEMA_LIMITS.CODE_MAX);
    const vehicleNumber = clampStr(row.vehicleNumber, SCHEMA_LIMITS.CODE_MAX);
    const description = clampStr(row.description || '', SCHEMA_LIMITS.SHORT_DESC_MAX);
    if (!equipmentNumber || !vehicleNumber) {
      summary.skipped += 1;
      continue;
    }

    const eqKey = normalizeCodeKey(equipmentNumber);
    const vehKey = normalizeCodeKey(vehicleNumber);
    const pairKey = `${eqKey}__${vehKey}`;
    if (seenPairs.has(pairKey)) {
      summary.skipped += 1;
      continue;
    }
    seenPairs.add(pairKey);

    const eqIdxRef = doc(db, 'equipmentIndex', scopedIndexId(ownerUid, eqKey));
    const vehIdxRef = doc(db, 'vehicleIndex', scopedIndexId(ownerUid, vehKey));
    const newMapId = generateId('eqv');

    try {
      const status = await runTransaction(db, async (tx) => {
        const [eqSnap, vehSnap] = await Promise.all([tx.get(eqIdxRef), tx.get(vehIdxRef)]);
        if (eqSnap.exists() || vehSnap.exists()) {
          const eqId = eqSnap.exists() ? (eqSnap.data().mappingId as string) : null;
          const vehId = vehSnap.exists() ? (vehSnap.data().mappingId as string) : null;
          if (eqId && vehId && eqId === vehId) {
            tx.update(doc(db, 'equipmentVehicles', eqId), {
              equipmentNumber,
              vehicleNumber,
              equipmentKey: eqKey,
              vehicleKey: vehKey,
              description,
              updatedAt: serverTimestamp(),
            });
            tx.update(eqIdxRef, { code: equipmentNumber, updatedAt: serverTimestamp() });
            tx.update(vehIdxRef, { code: vehicleNumber, updatedAt: serverTimestamp() });
            return 'updated' as const;
          }
          return 'conflict' as const;
        }

        tx.set(doc(db, 'equipmentVehicles', newMapId), {
          equipmentNumber,
          vehicleNumber,
          equipmentKey: eqKey,
          vehicleKey: vehKey,
          description,
          ownerUid,
          createdBy: user.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(eqIdxRef, {
          mappingId: newMapId,
          code: equipmentNumber,
          ownerUid,
          updatedAt: serverTimestamp(),
        });
        tx.set(vehIdxRef, {
          mappingId: newMapId,
          code: vehicleNumber,
          ownerUid,
          updatedAt: serverTimestamp(),
        });
        return 'created' as const;
      });

      if (status === 'created') summary.created += 1;
      else if (status === 'updated') summary.updated += 1;
      else {
        summary.skipped += 1;
        summary.errors.push(
          `Conflict: ${equipmentNumber} ↔ ${vehicleNumber} collides with an existing 1-to-1 pair.`
        );
      }
    } catch (error) {
      summary.skipped += 1;
      summary.errors.push(
        `${equipmentNumber}: ${error instanceof Error ? error.message : 'Failed'}`
      );
    }
  }

  return summary;
}

export async function recordDieselStockEntry(
  input: {
    txId: string;
    transactionDate: string;
    entryType: StockMovementType;
    quantity: number;
    supplierOrRef?: string;
    supplier?: string;
    invoiceNumber?: string;
    remarks: string;
  },
  user: User,
  targetOwnerUid?: string
): Promise<{ availableBalance: number }> {
  const qty = roundQty(input.quantity);
  if (!Number.isFinite(qty) || (input.entryType !== 'adjustment' && qty <= 0) || qty === 0) {
    throw new Error('Enter a valid diesel quantity.');
  }
  if (!SCHEMA_LIMITS.DATE_PATTERN.test(input.transactionDate)) {
    throw new Error('Invalid transaction date.');
  }

  const ownerUid = targetOwnerUid || user.uid;
  const ledgerRef = doc(db, 'dieselLedger', ownerUid);
  const entryRef = doc(db, 'dieselStockEntries', input.txId);

  const supplier = clampStr(input.supplier || '', SCHEMA_LIMITS.SUPPLIER_MAX);
  const invoiceNumber = clampStr(input.invoiceNumber || '', SCHEMA_LIMITS.INVOICE_MAX);
  const supplierOrRef = clampStr(
    input.supplierOrRef || [supplier, invoiceNumber].filter(Boolean).join(' · '),
    SCHEMA_LIMITS.SUPPLIER_MAX
  );

  try {
    return await runTransaction(db, async (tx) => {
      const [ledgerSnap, entrySnap] = await Promise.all([
        tx.get(ledgerRef),
        tx.get(entryRef),
      ]);
      if (entrySnap.exists()) {
        throw new Error('Duplicate diesel stock submission blocked.');
      }

      const current: DieselLedger = ledgerSnap.exists()
        ? (ledgerSnap.data() as DieselLedger)
        : {
            openingStock: 0,
            totalAdded: 0,
            totalIssued: 0,
            availableBalance: 0,
            ownerUid,
            updatedBy: user.uid,
          };

      let openingStock = Number(current.openingStock || 0);
      let totalAdded = Number(current.totalAdded || 0);
      const totalIssued = Number(current.totalIssued || 0);
      let availableBalance = Number(current.availableBalance || 0);

      if (input.entryType === 'opening') {
        if (ledgerSnap.exists() && current.openingStock > 0) {
          throw new Error(
            'Opening diesel stock is already initialized. Use Receipt or Adjustment instead.'
          );
        }
        openingStock = qty;
        availableBalance = roundQty(availableBalance + qty);
      } else if (input.entryType === 'addition') {
        totalAdded = roundQty(totalAdded + qty);
        availableBalance = roundQty(availableBalance + qty);
      } else {
        availableBalance = roundQty(availableBalance + qty);
        if (qty >= 0) {
          totalAdded = roundQty(totalAdded + qty);
        }
      }

      if (availableBalance < 0) {
        throw new Error(
          `Diesel balance cannot become negative (${availableBalance} L). Current balance: ${current.availableBalance} L.`
        );
      }

      const ledgerPayload = {
        openingStock,
        totalAdded,
        totalIssued,
        availableBalance,
        lastTxId: input.txId,
        lastOp: 'create',
        lastTargetId: input.txId,
        ownerUid,
        updatedBy: user.uid,
        updatedAt: serverTimestamp(),
      };

      if (ledgerSnap.exists()) {
        tx.update(ledgerRef, ledgerPayload);
      } else {
        tx.set(ledgerRef, ledgerPayload);
      }

      tx.set(entryRef, {
        transactionDate: input.transactionDate,
        entryType: input.entryType,
        quantity: qty,
        balanceAfter: availableBalance,
        supplierOrRef,
        supplier,
        invoiceNumber,
        remarks: clampStr(input.remarks || '', SCHEMA_LIMITS.REMARKS_MAX),
        ownerUid,
        performedByUid: user.uid,
        performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
        createdAt: serverTimestamp(),
      });

      return { availableBalance };
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('Opening diesel stock') ||
        error.message.includes('negative') ||
        error.message.includes('Duplicate'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, `dieselLedger/${ownerUid}`);
  }
}

export async function updateDieselStockEntry(
  existing: DieselStockEntry,
  input: {
    transactionDate: string;
    quantity: number;
    supplier?: string;
    invoiceNumber?: string;
    remarks: string;
  },
  user: User
): Promise<{ availableBalance: number }> {
  const newQty = roundQty(input.quantity);
  if (!Number.isFinite(newQty) || (existing.entryType !== 'adjustment' && newQty <= 0) || newQty === 0) {
    throw new Error('Enter a valid diesel quantity.');
  }
  if (!SCHEMA_LIMITS.DATE_PATTERN.test(input.transactionDate)) {
    throw new Error('Invalid transaction date.');
  }
  if (!existing.ownerUid) {
    throw new Error(
      'This legacy receipt record is missing an owner ID (ownerUid) and cannot update a ledger.'
    );
  }

  const ownerUid = existing.ownerUid;
  const ledgerRef = doc(db, 'dieselLedger', ownerUid);
  const entryRef = doc(db, 'dieselStockEntries', existing.id);

  const supplier = clampStr(input.supplier || '', SCHEMA_LIMITS.SUPPLIER_MAX);
  const invoiceNumber = clampStr(input.invoiceNumber || '', SCHEMA_LIMITS.INVOICE_MAX);
  const supplierOrRef = clampStr(
    [supplier, invoiceNumber].filter(Boolean).join(' · '),
    SCHEMA_LIMITS.SUPPLIER_MAX
  );

  try {
    return await runTransaction(db, async (tx) => {
      const [ledgerSnap, entrySnap] = await Promise.all([
        tx.get(ledgerRef),
        tx.get(entryRef),
      ]);
      if (!entrySnap.exists()) {
        throw new Error('Diesel receipt record no longer exists.');
      }
      if (!ledgerSnap.exists()) {
        throw new Error('Diesel ledger not found for this record.');
      }

      const liveEntry = entrySnap.data() as DieselStockEntry;
      const liveLedger = ledgerSnap.data() as DieselLedger;
      const qtyDelta = roundQty(newQty - Number(liveEntry.quantity || 0));

      let openingStock = Number(liveLedger.openingStock || 0);
      let totalAdded = Number(liveLedger.totalAdded || 0);
      if (liveEntry.entryType === 'opening') {
        openingStock = roundQty(openingStock + qtyDelta);
      } else if (liveEntry.entryType === 'addition') {
        totalAdded = roundQty(totalAdded + qtyDelta);
      } else {
        const oldPos = liveEntry.quantity >= 0 ? Number(liveEntry.quantity) : 0;
        const newPos = newQty >= 0 ? newQty : 0;
        totalAdded = roundQty(totalAdded + (newPos - oldPos));
      }

      const availableBalance = roundQty(Number(liveLedger.availableBalance || 0) + qtyDelta);
      if (availableBalance < 0 || openingStock < 0 || totalAdded < 0) {
        throw new Error(
          `Cannot reduce quantity: resulting Diesel balance (${availableBalance} L) would be negative.`
        );
      }

      const txAuditId = generateId('upd_dse');
      tx.update(ledgerRef, {
        openingStock,
        totalAdded,
        availableBalance,
        lastTxId: txAuditId,
        lastOp: 'update',
        lastTargetId: existing.id,
        updatedBy: user.uid,
        updatedAt: serverTimestamp(),
      });

      tx.update(entryRef, {
        transactionDate: input.transactionDate,
        quantity: newQty,
        balanceAfter: availableBalance,
        supplierOrRef,
        supplier,
        invoiceNumber,
        remarks: clampStr(input.remarks || '', SCHEMA_LIMITS.REMARKS_MAX),
        updatedAt: serverTimestamp(),
        updatedByUid: user.uid,
        updatedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
      });

      return { availableBalance };
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('negative') || error.message.includes('no longer exists'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.UPDATE, `dieselStockEntries/${existing.id}`);
  }
}

export async function deleteDieselStockEntry(
  existing: DieselStockEntry,
  user: User
): Promise<{ availableBalance: number }> {
  if (!existing.ownerUid) {
    try {
      await deleteDoc(doc(db, 'dieselStockEntries', existing.id));
      return { availableBalance: 0 };
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `dieselStockEntries/${existing.id}`);
    }
  }

  const ownerUid = existing.ownerUid;
  const ledgerRef = doc(db, 'dieselLedger', ownerUid);
  const entryRef = doc(db, 'dieselStockEntries', existing.id);

  try {
    return await runTransaction(db, async (tx) => {
      const [ledgerSnap, entrySnap] = await Promise.all([
        tx.get(ledgerRef),
        tx.get(entryRef),
      ]);
      if (!entrySnap.exists()) {
        throw new Error('Diesel receipt record no longer exists.');
      }
      if (!ledgerSnap.exists()) {
        throw new Error('Diesel ledger not found for this record.');
      }

      const liveEntry = entrySnap.data() as DieselStockEntry;
      const liveLedger = ledgerSnap.data() as DieselLedger;
      const oldQty = Number(liveEntry.quantity || 0);

      let openingStock = Number(liveLedger.openingStock || 0);
      let totalAdded = Number(liveLedger.totalAdded || 0);
      if (liveEntry.entryType === 'opening') {
        openingStock = roundQty(openingStock - oldQty);
      } else if (liveEntry.entryType === 'addition') {
        totalAdded = roundQty(totalAdded - oldQty);
      } else if (oldQty >= 0) {
        totalAdded = roundQty(totalAdded - oldQty);
      }

      const availableBalance = roundQty(Number(liveLedger.availableBalance || 0) - oldQty);
      if (availableBalance < 0 || openingStock < 0 || totalAdded < 0) {
        throw new Error(
          `Cannot delete this receipt: removing ${oldQty} L would drop the Diesel balance below zero (${availableBalance} L).`
        );
      }

      const txAuditId = generateId('del_dse');
      tx.update(ledgerRef, {
        openingStock,
        totalAdded,
        availableBalance,
        lastTxId: txAuditId,
        lastOp: 'delete',
        lastTargetId: existing.id,
        updatedBy: user.uid,
        updatedAt: serverTimestamp(),
      });
      tx.delete(entryRef);

      return { availableBalance };
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('below zero') || error.message.includes('no longer exists'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.DELETE, `dieselStockEntries/${existing.id}`);
  }
}

export async function issueDieselAtomic(
  input: {
    txId: string;
    transactionDate: string;
    mappingId: string;
    quantity: number;
    meterReading: string;
    remarks: string;
  },
  user: User
): Promise<{ balanceAfter: number }> {
  const qty = roundQty(input.quantity);
  if (!Number.isFinite(qty) || qty <= 0) {
    throw new Error('Diesel quantity must be greater than zero.');
  }
  if (!SCHEMA_LIMITS.DATE_PATTERN.test(input.transactionDate)) {
    throw new Error('Invalid transaction date.');
  }

  const issueRef = doc(db, 'dieselIssues', input.txId);
  const mappingRef = doc(db, 'equipmentVehicles', input.mappingId);

  try {
    return await runTransaction(db, async (tx) => {
      const [issueSnap, mappingSnap] = await Promise.all([
        tx.get(issueRef),
        tx.get(mappingRef),
      ]);

      if (issueSnap.exists()) {
        throw new Error('Duplicate diesel issue submission blocked.');
      }
      if (!mappingSnap.exists()) {
        throw new Error('Equipment & Vehicle mapping does not exist.');
      }

      const mapping = mappingSnap.data() as EquipmentVehicleMapping;
      if (!mapping.ownerUid) {
        throw new Error('Equipment-Vehicle mapping is missing ownerUid.');
      }

      const ownerUid = mapping.ownerUid;
      const ledgerRef = doc(db, 'dieselLedger', ownerUid);
      const ledgerSnap = await tx.get(ledgerRef);

      if (!ledgerSnap.exists()) {
        throw new Error(
          'Diesel stock has not been initialized yet. Add Opening Stock or a Diesel Receipt first.'
        );
      }

      const ledger = ledgerSnap.data() as DieselLedger;
      const available = Number(ledger.availableBalance || 0);

      if (qty > available) {
        throw new Error(
          `Insufficient diesel balance. Available: ${available} L, Requested: ${qty} L.`
        );
      }

      const balanceAfter = roundQty(available - qty);
      const totalIssued = roundQty(Number(ledger.totalIssued || 0) + qty);

      tx.update(ledgerRef, {
        totalIssued,
        availableBalance: balanceAfter,
        lastTxId: input.txId,
        lastOp: 'create',
        lastTargetId: input.txId,
        updatedBy: user.uid,
        updatedAt: serverTimestamp(),
      });

      tx.set(issueRef, {
        transactionDate: input.transactionDate,
        mappingId: input.mappingId,
        equipmentNumber: mapping.equipmentNumber,
        vehicleNumber: mapping.vehicleNumber,
        quantity: qty,
        balanceAfter,
        meterReading: clampStr(input.meterReading || '', SCHEMA_LIMITS.METER_MAX),
        remarks: clampStr(input.remarks || '', SCHEMA_LIMITS.REMARKS_MAX),
        ownerUid,
        issuedByUid: user.uid,
        issuedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
        createdAt: serverTimestamp(),
      });

      return { balanceAfter };
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('Insufficient diesel') ||
        error.message.includes('Duplicate') ||
        error.message.includes('mapping') ||
        error.message.includes('initialized'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, `dieselIssues/${input.txId}`);
  }
}

export async function updateDieselIssue(
  existing: DieselIssue,
  input: {
    transactionDate: string;
    mappingId: string;
    quantity: number;
    meterReading: string;
    remarks: string;
  },
  user: User
): Promise<{ balanceAfter: number }> {
  const newQty = roundQty(input.quantity);
  if (!Number.isFinite(newQty) || newQty <= 0) {
    throw new Error('Diesel quantity must be greater than zero.');
  }
  if (!SCHEMA_LIMITS.DATE_PATTERN.test(input.transactionDate)) {
    throw new Error('Invalid transaction date.');
  }
  if (!existing.ownerUid) {
    throw new Error(
      'This legacy diesel issue record is missing an owner ID (ownerUid) and cannot update a ledger.'
    );
  }

  const ownerUid = existing.ownerUid;
  const issueRef = doc(db, 'dieselIssues', existing.id);
  const ledgerRef = doc(db, 'dieselLedger', ownerUid);
  const mappingChanged = input.mappingId !== existing.mappingId;
  const mappingRef = doc(db, 'equipmentVehicles', input.mappingId);

  try {
    return await runTransaction(db, async (tx) => {
      const [issueSnap, ledgerSnap, mappingSnap] = await Promise.all([
        tx.get(issueRef),
        tx.get(ledgerRef),
        mappingChanged ? tx.get(mappingRef) : Promise.resolve(null),
      ]);

      if (!issueSnap.exists()) {
        throw new Error('Diesel issue record no longer exists.');
      }
      if (!ledgerSnap.exists()) {
        throw new Error('Diesel ledger not found for this issue.');
      }

      const liveIssue = issueSnap.data() as DieselIssue;
      const liveLedger = ledgerSnap.data() as DieselLedger;

      let equipmentNumber = liveIssue.equipmentNumber;
      let vehicleNumber = liveIssue.vehicleNumber;
      if (mappingChanged) {
        if (!mappingSnap || !mappingSnap.exists()) {
          throw new Error('Selected Equipment & Vehicle mapping does not exist.');
        }
        const mData = mappingSnap.data() as EquipmentVehicleMapping;
        if (mData.ownerUid !== ownerUid) {
          throw new Error('Selected mapping belongs to a different inventory owner.');
        }
        equipmentNumber = mData.equipmentNumber;
        vehicleNumber = mData.vehicleNumber;
      }

      const qtyDelta = roundQty(newQty - Number(liveIssue.quantity || 0));
      const balanceAfter = roundQty(Number(liveLedger.availableBalance || 0) - qtyDelta);
      const totalIssued = roundQty(Number(liveLedger.totalIssued || 0) + qtyDelta);

      if (balanceAfter < 0) {
        throw new Error(
          `Insufficient diesel balance for this edit. Resulting balance would be ${balanceAfter} L.`
        );
      }

      const txAuditId = generateId('upd_di');
      tx.update(ledgerRef, {
        totalIssued,
        availableBalance: balanceAfter,
        lastTxId: txAuditId,
        lastOp: 'update',
        lastTargetId: existing.id,
        updatedBy: user.uid,
        updatedAt: serverTimestamp(),
      });

      tx.update(issueRef, {
        transactionDate: input.transactionDate,
        mappingId: input.mappingId,
        equipmentNumber,
        vehicleNumber,
        quantity: newQty,
        balanceAfter,
        meterReading: clampStr(input.meterReading || '', SCHEMA_LIMITS.METER_MAX),
        remarks: clampStr(input.remarks || '', SCHEMA_LIMITS.REMARKS_MAX),
        updatedAt: serverTimestamp(),
        updatedByUid: user.uid,
        updatedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
      });

      return { balanceAfter };
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('Insufficient diesel') ||
        error.message.includes('no longer exists') ||
        error.message.includes('mapping'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.UPDATE, `dieselIssues/${existing.id}`);
  }
}

export async function deleteDieselIssue(
  existing: DieselIssue,
  user: User
): Promise<{ balanceAfter: number }> {
  if (!existing.ownerUid) {
    try {
      await deleteDoc(doc(db, 'dieselIssues', existing.id));
      return { balanceAfter: 0 };
    } catch (error) {
      handleFirestoreError(error, OperationType.DELETE, `dieselIssues/${existing.id}`);
    }
  }

  const ownerUid = existing.ownerUid;
  const issueRef = doc(db, 'dieselIssues', existing.id);
  const ledgerRef = doc(db, 'dieselLedger', ownerUid);

  try {
    return await runTransaction(db, async (tx) => {
      const [issueSnap, ledgerSnap] = await Promise.all([
        tx.get(issueRef),
        tx.get(ledgerRef),
      ]);
      if (!issueSnap.exists()) {
        throw new Error('Diesel issue record no longer exists.');
      }
      if (!ledgerSnap.exists()) {
        throw new Error('Diesel ledger not found.');
      }

      const liveIssue = issueSnap.data() as DieselIssue;
      const liveLedger = ledgerSnap.data() as DieselLedger;
      const qty = Number(liveIssue.quantity || 0);
      const balanceAfter = roundQty(Number(liveLedger.availableBalance || 0) + qty);
      const totalIssued = roundQty(Math.max(0, Number(liveLedger.totalIssued || 0) - qty));

      const txAuditId = generateId('del_di');
      tx.update(ledgerRef, {
        totalIssued,
        availableBalance: balanceAfter,
        lastTxId: txAuditId,
        lastOp: 'delete',
        lastTargetId: existing.id,
        updatedBy: user.uid,
        updatedAt: serverTimestamp(),
      });
      tx.delete(issueRef);

      return { balanceAfter };
    });
  } catch (error) {
    if (error instanceof Error && error.message.includes('no longer exists')) {
      throw error;
    }
    handleFirestoreError(error, OperationType.DELETE, `dieselIssues/${existing.id}`);
  }
}
