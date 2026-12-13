import type { User } from 'firebase/auth';
import {
  collection,
  doc,
  getDoc,
  getDocs,
  limit,
  query,
  runTransaction,
  serverTimestamp,
  setDoc,
  updateDoc,
  writeBatch,
  type Timestamp,
} from 'firebase/firestore';
import { generateId, normalizeCodeKey, roundQty, todayISO } from '../lib/dateFilter';
import {
  saveCustomFieldsBatch,
  type SavedCustomFieldsEntry,
} from '../lib/customFieldsStore';
import { resolveMaterialLookup } from '../lib/universalImporter';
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
  type Employee,
  type EquipmentVehicleMapping,
  type Material,
  type MaterialIssue,
  type StockMovement,
  type StockMovementType,
  type UserProfile,
  type UserRole,
} from '../types/inventory';

function clampStr(val: string, max: number): string {
  return val.trim().slice(0, max);
}

export async function ensureUserProfile(user: User): Promise<UserProfile> {
  const userRef = doc(db, 'users', user.uid);
  try {
    const snap = await getDoc(userRef);
    if (snap.exists()) {
      return snap.data() as UserProfile;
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
    const createdSnap = await getDoc(userRef);
    return createdSnap.data() as UserProfile;
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, `users/${user.uid}`);
  }
}

export async function updateUserRoleAndStatus(
  uid: string,
  role: UserRole,
  active: boolean,
  displayName: string
): Promise<void> {
  const userRef = doc(db, 'users', uid);
  try {
    await updateDoc(userRef, {
      role,
      active,
      displayName: clampStr(displayName, SCHEMA_LIMITS.NAME_MAX),
      updatedAt: serverTimestamp(),
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, `users/${uid}`);
  }
}

export async function addEmployee(
  input: { employeeCode: string; employeeName: string; department: string },
  uid: string
): Promise<void> {
  const employeeCode = clampStr(input.employeeCode, SCHEMA_LIMITS.CODE_MAX);
  const employeeName = clampStr(input.employeeName, SCHEMA_LIMITS.NAME_MAX);
  const department = clampStr(input.department, SCHEMA_LIMITS.DEPT_MAX);
  if (!employeeCode || !employeeName || !department) {
    throw new Error('Employee Code, Name, and Department are required.');
  }

  const employeeKey = normalizeCodeKey(employeeCode);
  const employeeId = generateId('emp');
  const empRef = doc(db, 'employees', employeeId);
  const idxRef = doc(db, 'employeeIndex', employeeKey);

  try {
    await runTransaction(db, async (tx) => {
      const idxSnap = await tx.get(idxRef);
      if (idxSnap.exists()) {
        throw new Error(`Duplicate Employee Code "${employeeCode}" already exists.`);
      }
      tx.set(empRef, {
        employeeCode,
        employeeKey,
        employeeName,
        department,
        createdBy: uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      tx.set(idxRef, {
        mappingId: employeeId,
        code: employeeCode,
        updatedAt: serverTimestamp(),
      });
    });
  } catch (error) {
    if (error instanceof Error && error.message.includes('Duplicate Employee Code')) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, 'employees');
  }
}

export async function updateEmployee(
  existing: Employee,
  input: { employeeCode: string; employeeName: string; department: string }
): Promise<void> {
  const employeeCode = clampStr(input.employeeCode, SCHEMA_LIMITS.CODE_MAX);
  const employeeName = clampStr(input.employeeName, SCHEMA_LIMITS.NAME_MAX);
  const department = clampStr(input.department, SCHEMA_LIMITS.DEPT_MAX);
  if (!employeeCode || !employeeName || !department) {
    throw new Error('Employee Code, Name, and Department are required.');
  }

  const newKey = normalizeCodeKey(employeeCode);
  const empRef = doc(db, 'employees', existing.id);
  const oldIdxRef = doc(db, 'employeeIndex', existing.employeeKey);
  const newIdxRef = doc(db, 'employeeIndex', newKey);

  try {
    await runTransaction(db, async (tx) => {
      if (newKey !== existing.employeeKey) {
        const newIdxSnap = await tx.get(newIdxRef);
        if (newIdxSnap.exists()) {
          throw new Error(`Duplicate Employee Code "${employeeCode}" already exists.`);
        }
        tx.delete(oldIdxRef);
        tx.set(newIdxRef, {
          mappingId: existing.id,
          code: employeeCode,
          updatedAt: serverTimestamp(),
        });
      } else {
        tx.update(newIdxRef, {
          code: employeeCode,
          updatedAt: serverTimestamp(),
        });
      }
      tx.update(empRef, {
        employeeCode,
        employeeKey: newKey,
        employeeName,
        department,
        updatedAt: serverTimestamp(),
      });
    });
  } catch (error) {
    if (error instanceof Error && error.message.includes('Duplicate Employee Code')) {
      throw error;
    }
    handleFirestoreError(error, OperationType.UPDATE, `employees/${existing.id}`);
  }
}

export async function deleteEmployee(employee: Employee): Promise<void> {
  const empRef = doc(db, 'employees', employee.id);
  const idxRef = doc(db, 'employeeIndex', employee.employeeKey);
  try {
    await runTransaction(db, async (tx) => {
      tx.delete(empRef);
      tx.delete(idxRef);
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, `employees/${employee.id}`);
  }
}

export function materialDocId(materialCode: string): string {
  return `MAT_${normalizeCodeKey(materialCode)}`.slice(0, 128);
}

export async function addMaterial(
  input: {
    materialCode: string;
    description: string;
    uom: string;
    storageLocation?: string;
    unitRate?: number;
    openingStock?: number;
  },
  user: User,
  isAdmin: boolean
): Promise<void> {
  const materialCode = clampStr(input.materialCode, SCHEMA_LIMITS.CODE_MAX);
  const description = clampStr(input.description, SCHEMA_LIMITS.DESC_MAX);
  const uom = clampStr(input.uom, SCHEMA_LIMITS.UOM_MAX);
  const storageLocation = clampStr(input.storageLocation || '', SCHEMA_LIMITS.LOCATION_MAX);
  if (!materialCode || !description || !uom) {
    throw new Error('Material Code, Description, and UOM are required.');
  }

  const openingStock = isAdmin ? roundQty(Math.max(0, Number(input.openingStock || 0))) : 0;
  const matId = materialDocId(materialCode);
  const matRef = doc(db, 'materials', matId);

  try {
    await runTransaction(db, async (tx) => {
      const existingSnap = await tx.get(matRef);
      if (existingSnap.exists()) {
        throw new Error(`Duplicate Material Code "${materialCode}" already exists.`);
      }
      const movId = isAdmin && openingStock > 0 ? generateId('mov') : undefined;
      const payload: Record<string, unknown> = {
        materialCode,
        description,
        uom,
        storageLocation,
        openingStock,
        currentStock: openingStock,
        createdBy: user.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      };
      if (movId) {
        payload.lastTxId = movId;
      }
      if (input.unitRate !== undefined && Number.isFinite(input.unitRate) && input.unitRate >= 0) {
        payload.unitRate = roundQty(input.unitRate);
      }
      tx.set(matRef, payload);

      if (movId) {
        tx.set(doc(db, 'stockMovements', movId), {
          transactionDate: todayISO(),
          materialId: matId,
          materialCode,
          materialDescription: description,
          uom,
          movementType: 'opening',
          quantityDelta: openingStock,
          previousStock: 0,
          newStock: openingStock,
          storageLocation,
          remarks: 'Initial opening stock',
          performedByUid: user.uid,
          performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
          createdAt: serverTimestamp(),
        });
      }
    });
  } catch (error) {
    if (error instanceof Error && error.message.includes('Duplicate Material Code')) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, `materials/${matId}`);
  }
}

export async function updateMaterialMaster(
  material: Material,
  input: {
    description: string;
    uom: string;
    storageLocation: string;
    unitRate?: number;
  }
): Promise<void> {
  const description = clampStr(input.description, SCHEMA_LIMITS.DESC_MAX);
  const uom = clampStr(input.uom, SCHEMA_LIMITS.UOM_MAX);
  const storageLocation = clampStr(input.storageLocation || '', SCHEMA_LIMITS.LOCATION_MAX);
  if (!description || !uom) {
    throw new Error('Description and UOM are required.');
  }

  const matRef = doc(db, 'materials', material.id);
  const payload: Record<string, unknown> = {
    materialCode: material.materialCode,
    description,
    uom,
    storageLocation,
    updatedAt: serverTimestamp(),
  };
  if (input.unitRate !== undefined && Number.isFinite(input.unitRate) && input.unitRate >= 0) {
    payload.unitRate = roundQty(input.unitRate);
  }

  try {
    await updateDoc(matRef, payload);
  } catch (error) {
    handleFirestoreError(error, OperationType.UPDATE, `materials/${material.id}`);
  }
}

export async function deleteMaterial(materialId: string): Promise<void> {
  try {
    await runTransaction(db, async (tx) => {
      tx.delete(doc(db, 'materials', materialId));
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, `materials/${materialId}`);
  }
}

export async function adjustMaterialStock(
  input: {
    materialId: string;
    movementType: StockMovementType;
    quantityDelta: number;
    transactionDate: string;
    storageLocation?: string;
    remarks: string;
  },
  user: User
): Promise<number> {
  if (!SCHEMA_LIMITS.DATE_PATTERN.test(input.transactionDate)) {
    throw new Error('Invalid transaction date format.');
  }
  const matRef = doc(db, 'materials', input.materialId);
  const movId = generateId('mov');
  const movRef = doc(db, 'stockMovements', movId);

  try {
    return await runTransaction(db, async (tx) => {
      const matSnap = await tx.get(matRef);
      if (!matSnap.exists()) {
        throw new Error('Material record not found.');
      }
      const mat = matSnap.data() as Material;
      const previousStock = Number(mat.currentStock || 0);
      const delta = roundQty(input.quantityDelta);
      const newStock = roundQty(previousStock + delta);

      if (newStock < 0) {
        throw new Error(
          `Adjustment would result in negative stock (${newStock} ${mat.uom}). Available: ${previousStock} ${mat.uom}.`
        );
      }

      const nextLocation =
        input.storageLocation !== undefined
          ? clampStr(input.storageLocation, SCHEMA_LIMITS.LOCATION_MAX)
          : mat.storageLocation;

      const updateFields: Record<string, unknown> = {
        currentStock: newStock,
        storageLocation: nextLocation,
        lastTxId: movId,
        updatedAt: serverTimestamp(),
      };
      if (input.movementType === 'opening') {
        updateFields.openingStock = newStock;
      }

      tx.update(matRef, updateFields);
      tx.set(movRef, {
        transactionDate: input.transactionDate,
        materialId: input.materialId,
        materialCode: mat.materialCode,
        materialDescription: mat.description,
        uom: mat.uom,
        movementType: input.movementType,
        quantityDelta: delta,
        previousStock,
        newStock,
        storageLocation: nextLocation,
        remarks: clampStr(input.remarks || 'Stock adjustment', SCHEMA_LIMITS.REMARKS_MAX),
        performedByUid: user.uid,
        performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
        createdAt: serverTimestamp(),
      });

      return newStock;
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('negative stock') || error.message.includes('not found'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, `materials/${input.materialId}`);
  }
}

export async function issueMaterialAtomic(
  input: {
    txId: string;
    transactionDate: string;
    employeeId: string;
    materialId: string;
    quantity: number;
    remarks: string;
  },
  user: User
): Promise<{ balanceAfter: number }> {
  const qty = roundQty(input.quantity);
  if (!Number.isFinite(qty) || qty <= 0) {
    throw new Error('Issue quantity must be greater than zero.');
  }
  if (!SCHEMA_LIMITS.DATE_PATTERN.test(input.transactionDate)) {
    throw new Error('Invalid transaction date.');
  }

  const issueRef = doc(db, 'materialIssues', input.txId);
  const empRef = doc(db, 'employees', input.employeeId);
  const matRef = doc(db, 'materials', input.materialId);

  try {
    return await runTransaction(db, async (tx) => {
      const [issueSnap, empSnap, matSnap] = await Promise.all([
        tx.get(issueRef),
        tx.get(empRef),
        tx.get(matRef),
      ]);

      if (issueSnap.exists()) {
        throw new Error('Duplicate material issue submission blocked.');
      }
      if (!empSnap.exists()) {
        throw new Error('Selected employee no longer exists.');
      }
      if (!matSnap.exists()) {
        throw new Error('Selected material no longer exists.');
      }

      const emp = empSnap.data() as Employee;
      const mat = matSnap.data() as Material;
      const available = Number(mat.currentStock || 0);

      if (qty > available) {
        throw new Error(
          `Insufficient stock for ${mat.materialCode}. Available: ${available} ${mat.uom}, Requested: ${qty} ${mat.uom}.`
        );
      }

      const balanceAfter = roundQty(available - qty);

      tx.update(matRef, {
        currentStock: balanceAfter,
        lastTxId: input.txId,
        updatedAt: serverTimestamp(),
      });

      tx.set(issueRef, {
        transactionDate: input.transactionDate,
        employeeId: input.employeeId,
        employeeCode: emp.employeeCode,
        employeeName: emp.employeeName,
        department: emp.department,
        materialId: input.materialId,
        materialCode: mat.materialCode,
        materialDescription: mat.description,
        uom: mat.uom,
        quantity: qty,
        balanceAfter,
        remarks: clampStr(input.remarks || '', SCHEMA_LIMITS.REMARKS_MAX),
        issuedByUid: user.uid,
        issuedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
        createdAt: serverTimestamp(),
      });

      return { balanceAfter };
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('Insufficient stock') ||
        error.message.includes('Duplicate') ||
        error.message.includes('no longer exists'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, `materialIssues/${input.txId}`);
  }
}

export async function addEquipmentVehicleMapping(
  input: { equipmentNumber: string; vehicleNumber: string; description?: string },
  uid: string
): Promise<void> {
  const equipmentNumber = clampStr(input.equipmentNumber, SCHEMA_LIMITS.CODE_MAX);
  const vehicleNumber = clampStr(input.vehicleNumber, SCHEMA_LIMITS.CODE_MAX);
  const description = clampStr(input.description || '', SCHEMA_LIMITS.SHORT_DESC_MAX);
  if (!equipmentNumber || !vehicleNumber) {
    throw new Error('Both Equipment Number and Vehicle Number are required.');
  }

  const equipmentKey = normalizeCodeKey(equipmentNumber);
  const vehicleKey = normalizeCodeKey(vehicleNumber);
  const mappingId = generateId('eqv');

  const mappingRef = doc(db, 'equipmentVehicles', mappingId);
  const eqIdxRef = doc(db, 'equipmentIndex', equipmentKey);
  const vehIdxRef = doc(db, 'vehicleIndex', vehicleKey);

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
        createdBy: uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      tx.set(eqIdxRef, {
        mappingId,
        code: equipmentNumber,
        updatedAt: serverTimestamp(),
      });
      tx.set(vehIdxRef, {
        mappingId,
        code: vehicleNumber,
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

  const newEqKey = normalizeCodeKey(equipmentNumber);
  const newVehKey = normalizeCodeKey(vehicleNumber);
  const mappingRef = doc(db, 'equipmentVehicles', existing.id);

  try {
    await runTransaction(db, async (tx) => {
      if (newEqKey !== existing.equipmentKey) {
        const newEqIdxSnap = await tx.get(doc(db, 'equipmentIndex', newEqKey));
        if (newEqIdxSnap.exists()) {
          throw new Error(`Equipment Number "${equipmentNumber}" is already mapped.`);
        }
      }
      if (newVehKey !== existing.vehicleKey) {
        const newVehIdxSnap = await tx.get(doc(db, 'vehicleIndex', newVehKey));
        if (newVehIdxSnap.exists()) {
          throw new Error(`Vehicle Number "${vehicleNumber}" is already mapped.`);
        }
      }

      if (newEqKey !== existing.equipmentKey) {
        tx.delete(doc(db, 'equipmentIndex', existing.equipmentKey));
        tx.set(doc(db, 'equipmentIndex', newEqKey), {
          mappingId: existing.id,
          code: equipmentNumber,
          updatedAt: serverTimestamp(),
        });
      } else {
        tx.update(doc(db, 'equipmentIndex', newEqKey), {
          code: equipmentNumber,
          updatedAt: serverTimestamp(),
        });
      }

      if (newVehKey !== existing.vehicleKey) {
        tx.delete(doc(db, 'vehicleIndex', existing.vehicleKey));
        tx.set(doc(db, 'vehicleIndex', newVehKey), {
          mappingId: existing.id,
          code: vehicleNumber,
          updatedAt: serverTimestamp(),
        });
      } else {
        tx.update(doc(db, 'vehicleIndex', newVehKey), {
          code: vehicleNumber,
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
  try {
    await runTransaction(db, async (tx) => {
      tx.delete(doc(db, 'equipmentVehicles', mapping.id));
      tx.delete(doc(db, 'equipmentIndex', mapping.equipmentKey));
      tx.delete(doc(db, 'vehicleIndex', mapping.vehicleKey));
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, `equipmentVehicles/${mapping.id}`);
  }
}

export async function recordDieselStockEntry(
  input: {
    txId: string;
    transactionDate: string;
    entryType: StockMovementType;
    quantity: number;
    supplierOrRef: string;
    remarks: string;
  },
  user: User
): Promise<{ availableBalance: number }> {
  const qty = roundQty(input.quantity);
  if (!Number.isFinite(qty) || (input.entryType !== 'adjustment' && qty <= 0) || qty === 0) {
    throw new Error('Enter a valid diesel quantity.');
  }
  if (!SCHEMA_LIMITS.DATE_PATTERN.test(input.transactionDate)) {
    throw new Error('Invalid transaction date.');
  }

  const ledgerRef = doc(db, 'dieselLedger', 'main');
  const entryRef = doc(db, 'dieselStockEntries', input.txId);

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
            updatedBy: user.uid,
          };

      let openingStock = Number(current.openingStock || 0);
      let totalAdded = Number(current.totalAdded || 0);
      const totalIssued = Number(current.totalIssued || 0);
      let availableBalance = Number(current.availableBalance || 0);

      if (input.entryType === 'opening') {
        if (ledgerSnap.exists() && current.openingStock > 0) {
          throw new Error(
            'Opening diesel stock is already initialized. Use "Add Diesel Stock" or "Stock Adjustment" instead.'
          );
        }
        openingStock = qty;
        availableBalance = roundQty(openingStock + totalAdded - totalIssued);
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
        supplierOrRef: clampStr(input.supplierOrRef || '', SCHEMA_LIMITS.SUPPLIER_MAX),
        remarks: clampStr(input.remarks || '', SCHEMA_LIMITS.REMARKS_MAX),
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
    handleFirestoreError(error, OperationType.WRITE, 'dieselLedger/main');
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
  const ledgerRef = doc(db, 'dieselLedger', 'main');

  try {
    return await runTransaction(db, async (tx) => {
      const [issueSnap, mappingSnap, ledgerSnap] = await Promise.all([
        tx.get(issueRef),
        tx.get(mappingRef),
        tx.get(ledgerRef),
      ]);

      if (issueSnap.exists()) {
        throw new Error('Duplicate diesel issue submission blocked.');
      }
      if (!mappingSnap.exists()) {
        throw new Error('Equipment & Vehicle mapping does not exist.');
      }
      if (!ledgerSnap.exists()) {
        throw new Error('Diesel stock has not been initialized yet. Ask an Admin to enter Opening Diesel Stock.');
      }

      const mapping = mappingSnap.data() as EquipmentVehicleMapping;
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

export interface ImportSummary {
  created: number;
  updated: number;
  skipped: number;
  errors: string[];
}

export interface UniversalMaterialMasterRow {
  materialCode: string;
  description: string;
  uom: string;
  storageLocation: string;
  unitRate?: number;
  openingStock?: number;
  targetDocId?: string;
  customFields?: Record<string, string>;
}

export async function universalImportMaterials(
  rows: UniversalMaterialMasterRow[],
  options: { updateExisting: boolean; transactionDate: string },
  existingMaterials: Material[],
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const workingList = [...existingMaterials];
  const seenKeys = new Set<string>();

  for (const row of rows) {
    const code = clampStr(row.materialCode, SCHEMA_LIMITS.CODE_MAX);
    const desc = clampStr(row.description, SCHEMA_LIMITS.DESC_MAX);
    const uom = clampStr(row.uom, SCHEMA_LIMITS.UOM_MAX);
    const storageLocation = clampStr(row.storageLocation || '', SCHEMA_LIMITS.LOCATION_MAX);
    const initStock =
      row.openingStock !== undefined && Number.isFinite(row.openingStock)
        ? roundQty(Math.max(0, row.openingStock))
        : 0;

    if (!code || !desc || !uom) {
      summary.errors.push(`Skipped invalid material row (${code || 'missing code'}).`);
      summary.skipped += 1;
      continue;
    }

    const match = resolveMaterialLookup(code, storageLocation, workingList);
    if (seenKeys.has(match.compositeKey)) {
      summary.skipped += 1;
      continue;
    }
    seenKeys.add(match.compositeKey);

    const matId = match.targetDocId;
    const matRef = doc(db, 'materials', matId);

    try {
      const outcome = await runTransaction(db, async (tx) => {
        const snap = await tx.get(matRef);
        if (snap.exists()) {
          if (!options.updateExisting) {
            return 'skipped' as const;
          }
          const updatePayload: Record<string, unknown> = {
            materialCode: code,
            description: desc,
            uom,
            storageLocation: storageLocation || (snap.data() as Material).storageLocation || '',
            updatedAt: serverTimestamp(),
          };
          if (row.unitRate !== undefined && Number.isFinite(row.unitRate) && row.unitRate >= 0) {
            updatePayload.unitRate = roundQty(row.unitRate);
          }
          tx.update(matRef, updatePayload);
          return 'updated' as const;
        }

        const movId = initStock > 0 ? generateId('mov') : undefined;
        const createPayload: Record<string, unknown> = {
          materialCode: code,
          description: desc,
          uom,
          storageLocation,
          openingStock: initStock,
          currentStock: initStock,
          createdBy: user.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        };
        if (movId) {
          createPayload.lastTxId = movId;
        }
        if (row.unitRate !== undefined && Number.isFinite(row.unitRate) && row.unitRate >= 0) {
          createPayload.unitRate = roundQty(row.unitRate);
        }
        tx.set(matRef, createPayload);

        if (movId) {
          tx.set(doc(db, 'stockMovements', movId), {
            transactionDate: SCHEMA_LIMITS.DATE_PATTERN.test(options.transactionDate)
              ? options.transactionDate
              : todayISO(),
            materialId: matId,
            materialCode: code,
            materialDescription: desc,
            uom,
            movementType: 'opening',
            quantityDelta: initStock,
            previousStock: 0,
            newStock: initStock,
            storageLocation,
            remarks: 'Universal import initial opening stock',
            performedByUid: user.uid,
            performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
            createdAt: serverTimestamp(),
          });
        }
        return 'created' as const;
      });

      if (outcome === 'created') {
        summary.created += 1;
        workingList.push({
          id: matId,
          materialCode: code,
          description: desc,
          uom,
          storageLocation,
          openingStock: initStock,
          currentStock: initStock,
          createdBy: user.uid,
        });
      } else if (outcome === 'updated') {
        summary.updated += 1;
      } else {
        summary.skipped += 1;
      }

      if (outcome !== 'skipped' && row.customFields && Object.keys(row.customFields).length > 0) {
        customEntries.push({
          entityType: 'material',
          recordKey: matId,
          label: `${code}${storageLocation ? ` (${storageLocation})` : ''}`,
          fields: row.customFields,
          updatedAt: todayISO(),
        });
      }
    } catch (error) {
      summary.errors.push(
        `${code}: ${error instanceof Error ? error.message : 'Write failed'}`
      );
    }
  }

  saveCustomFieldsBatch(customEntries);
  return summary;
}

export interface UniversalMaterialStockRow {
  materialCode: string;
  quantity: number;
  uom: string;
  storageLocation: string;
  transactionDate: string;
  remarks: string;
  targetDocId?: string;
  customFields?: Record<string, string>;
}

export async function universalImportMaterialStock(
  rows: UniversalMaterialStockRow[],
  options: {
    stockMode: 'opening' | 'addition';
    overwriteExisting: boolean;
    fallbackDate: string;
  },
  existingMaterials: Material[],
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const seenKeys = new Set<string>();

  for (const row of rows) {
    const code = clampStr(row.materialCode, SCHEMA_LIMITS.CODE_MAX);
    const storageLocation = clampStr(row.storageLocation || '', SCHEMA_LIMITS.LOCATION_MAX);
    const qty = roundQty(row.quantity);
    const txDate = SCHEMA_LIMITS.DATE_PATTERN.test(row.transactionDate)
      ? row.transactionDate
      : options.fallbackDate;

    if (!code || !Number.isFinite(qty) || qty < 0 || (options.stockMode === 'addition' && qty <= 0)) {
      summary.errors.push(`Invalid stock quantity for "${code || 'unknown'}".`);
      summary.skipped += 1;
      continue;
    }

    const match = resolveMaterialLookup(code, storageLocation, existingMaterials);
    if (seenKeys.has(match.compositeKey)) {
      summary.skipped += 1;
      continue;
    }
    seenKeys.add(match.compositeKey);

    if (!match.matched) {
      summary.errors.push(`Material "${code}" not found in Material Master.`);
      summary.skipped += 1;
      continue;
    }

    const matId = row.targetDocId || match.targetDocId;
    const matRef = doc(db, 'materials', matId);
    const movId = generateId('mov');
    const movRef = doc(db, 'stockMovements', movId);

    try {
      const outcome = await runTransaction(db, async (tx) => {
        const snap = await tx.get(matRef);
        if (!snap.exists()) return 'missing' as const;

        const liveMat = snap.data() as Material;
        const prevStock = Number(liveMat.currentStock || 0);
        const finalUom = clampStr(row.uom || liveMat.uom, SCHEMA_LIMITS.UOM_MAX);
        const nextLocation = storageLocation || liveMat.storageLocation || '';

        if (options.stockMode === 'opening') {
          if ((liveMat.openingStock > 0 || prevStock > 0) && !options.overwriteExisting) {
            return 'skipped' as const;
          }
          tx.update(matRef, {
            uom: finalUom,
            storageLocation: nextLocation,
            openingStock: qty,
            currentStock: qty,
            lastTxId: movId,
            updatedAt: serverTimestamp(),
          });
          tx.set(movRef, {
            transactionDate: txDate,
            materialId: matId,
            materialCode: liveMat.materialCode,
            materialDescription: liveMat.description,
            uom: finalUom,
            movementType: 'opening',
            quantityDelta: roundQty(qty - prevStock),
            previousStock: prevStock,
            newStock: qty,
            storageLocation: nextLocation,
            remarks: clampStr(
              row.remarks || 'Universal opening stock import',
              SCHEMA_LIMITS.REMARKS_MAX
            ),
            performedByUid: user.uid,
            performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
            createdAt: serverTimestamp(),
          });
          return 'updated' as const;
        }

        // Addition mode (always > 0)
        const nextStock = roundQty(prevStock + qty);
        tx.update(matRef, {
          uom: finalUom,
          storageLocation: nextLocation,
          openingStock: liveMat.openingStock,
          currentStock: nextStock,
          lastTxId: movId,
          updatedAt: serverTimestamp(),
        });
        tx.set(movRef, {
          transactionDate: txDate,
          materialId: matId,
          materialCode: liveMat.materialCode,
          materialDescription: liveMat.description,
          uom: finalUom,
          movementType: 'addition',
          quantityDelta: qty,
          previousStock: prevStock,
          newStock: nextStock,
          storageLocation: nextLocation,
          remarks: clampStr(
            row.remarks || 'Universal stock receipt import',
            SCHEMA_LIMITS.REMARKS_MAX
          ),
          performedByUid: user.uid,
          performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
          createdAt: serverTimestamp(),
        });
        return 'updated' as const;
      });

      if (outcome === 'missing') {
        summary.errors.push(`Material "${code}" not found in Material Master.`);
        summary.skipped += 1;
      } else if (outcome === 'skipped') {
        summary.skipped += 1;
      } else {
        summary.updated += 1;
        if (row.customFields && Object.keys(row.customFields).length > 0) {
          customEntries.push({
            entityType: 'material',
            recordKey: matId,
            label: `${code}${storageLocation ? ` (${storageLocation})` : ''}`,
            fields: row.customFields,
            updatedAt: todayISO(),
          });
        }
      }
    } catch (error) {
      summary.errors.push(
        `${code}: ${error instanceof Error ? error.message : 'Stock import failed'}`
      );
    }
  }

  saveCustomFieldsBatch(customEntries);
  return summary;
}

export interface UniversalEmployeeRow {
  employeeCode: string;
  employeeName: string;
  department: string;
  customFields?: Record<string, string>;
}

export async function universalImportEmployees(
  rows: UniversalEmployeeRow[],
  options: { updateExisting: boolean },
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const seenKeys = new Set<string>();

  for (const row of rows) {
    const employeeCode = clampStr(row.employeeCode, SCHEMA_LIMITS.CODE_MAX);
    const employeeName = clampStr(row.employeeName, SCHEMA_LIMITS.NAME_MAX);
    const department = clampStr(row.department, SCHEMA_LIMITS.DEPT_MAX);

    if (!employeeCode || !employeeName || !department) {
      summary.errors.push(`Skipped invalid employee row (${employeeCode || 'missing code'}).`);
      summary.skipped += 1;
      continue;
    }

    const employeeKey = normalizeCodeKey(employeeCode);
    if (seenKeys.has(employeeKey)) {
      summary.skipped += 1;
      continue;
    }
    seenKeys.add(employeeKey);

    const idxRef = doc(db, 'employeeIndex', employeeKey);
    const newEmpId = generateId('emp');

    try {
      const outcome = await runTransaction(db, async (tx) => {
        const idxSnap = await tx.get(idxRef);
        if (idxSnap.exists()) {
          if (!options.updateExisting) {
            return { status: 'skipped' as const, id: '' };
          }
          const existingId = String(idxSnap.data().mappingId || '');
          if (!existingId) return { status: 'skipped' as const, id: '' };
          tx.update(doc(db, 'employees', existingId), {
            employeeCode,
            employeeKey,
            employeeName,
            department,
            updatedAt: serverTimestamp(),
          });
          tx.update(idxRef, {
            code: employeeCode,
            updatedAt: serverTimestamp(),
          });
          return { status: 'updated' as const, id: existingId };
        }

        tx.set(doc(db, 'employees', newEmpId), {
          employeeCode,
          employeeKey,
          employeeName,
          department,
          createdBy: user.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(idxRef, {
          mappingId: newEmpId,
          code: employeeCode,
          updatedAt: serverTimestamp(),
        });
        return { status: 'created' as const, id: newEmpId };
      });

      if (outcome.status === 'created') summary.created += 1;
      else if (outcome.status === 'updated') summary.updated += 1;
      else summary.skipped += 1;

      if (
        outcome.status !== 'skipped' &&
        row.customFields &&
        Object.keys(row.customFields).length > 0
      ) {
        customEntries.push({
          entityType: 'employee',
          recordKey: outcome.id || employeeKey,
          label: `${employeeCode} · ${employeeName}`,
          fields: row.customFields,
          updatedAt: todayISO(),
        });
      }
    } catch (error) {
      summary.errors.push(
        `${employeeCode}: ${error instanceof Error ? error.message : 'Employee import failed'}`
      );
    }
  }

  saveCustomFieldsBatch(customEntries);
  return summary;
}

export interface UniversalEquipmentVehicleRow {
  equipmentNumber: string;
  vehicleNumber: string;
  description: string;
  customFields?: Record<string, string>;
}

export async function universalImportEquipmentVehicles(
  rows: UniversalEquipmentVehicleRow[],
  options: { updateExisting: boolean },
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const seenEqKeys = new Set<string>();
  const seenVehKeys = new Set<string>();

  for (const row of rows) {
    const equipmentNumber = clampStr(row.equipmentNumber, SCHEMA_LIMITS.CODE_MAX);
    const vehicleNumber = clampStr(row.vehicleNumber, SCHEMA_LIMITS.CODE_MAX);
    const description = clampStr(row.description || '', SCHEMA_LIMITS.SHORT_DESC_MAX);

    if (!equipmentNumber || !vehicleNumber) {
      summary.errors.push(
        `Skipped invalid Equipment–Vehicle row (${equipmentNumber || '?'} / ${vehicleNumber || '?'}).`
      );
      summary.skipped += 1;
      continue;
    }

    const eqKey = normalizeCodeKey(equipmentNumber);
    const vehKey = normalizeCodeKey(vehicleNumber);
    if (seenEqKeys.has(eqKey) || seenVehKeys.has(vehKey)) {
      summary.skipped += 1;
      continue;
    }
    seenEqKeys.add(eqKey);
    seenVehKeys.add(vehKey);

    const eqIdxRef = doc(db, 'equipmentIndex', eqKey);
    const vehIdxRef = doc(db, 'vehicleIndex', vehKey);
    const newMapId = generateId('eqv');

    try {
      const outcome = await runTransaction(db, async (tx) => {
        const [eqSnap, vehSnap] = await Promise.all([
          tx.get(eqIdxRef),
          tx.get(vehIdxRef),
        ]);
        const eqExists = eqSnap.exists();
        const vehExists = vehSnap.exists();

        if (eqExists || vehExists) {
          const eqId = eqExists ? String(eqSnap.data().mappingId || '') : '';
          const vehId = vehExists ? String(vehSnap.data().mappingId || '') : '';
          if (eqExists && vehExists && eqId && eqId === vehId) {
            if (!options.updateExisting) {
              return { status: 'skipped' as const, id: eqId };
            }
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
            return { status: 'updated' as const, id: eqId };
          }
          return { status: 'conflict' as const, id: '' };
        }

        tx.set(doc(db, 'equipmentVehicles', newMapId), {
          equipmentNumber,
          vehicleNumber,
          equipmentKey: eqKey,
          vehicleKey: vehKey,
          description,
          createdBy: user.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(eqIdxRef, {
          mappingId: newMapId,
          code: equipmentNumber,
          updatedAt: serverTimestamp(),
        });
        tx.set(vehIdxRef, {
          mappingId: newMapId,
          code: vehicleNumber,
          updatedAt: serverTimestamp(),
        });
        return { status: 'created' as const, id: newMapId };
      });

      if (outcome.status === 'created') summary.created += 1;
      else if (outcome.status === 'updated') summary.updated += 1;
      else if (outcome.status === 'conflict') {
        summary.errors.push(
          `Conflict for ${equipmentNumber} ↔ ${vehicleNumber}: already paired differently.`
        );
        summary.skipped += 1;
      } else {
        summary.skipped += 1;
      }

      if (
        (outcome.status === 'created' || outcome.status === 'updated') &&
        row.customFields &&
        Object.keys(row.customFields).length > 0
      ) {
        customEntries.push({
          entityType: 'equipmentVehicle',
          recordKey: outcome.id,
          label: `${equipmentNumber} ↔ ${vehicleNumber}`,
          fields: row.customFields,
          updatedAt: todayISO(),
        });
      }
    } catch (error) {
      summary.errors.push(
        `${equipmentNumber}: ${error instanceof Error ? error.message : 'Equipment import failed'}`
      );
    }
  }

  saveCustomFieldsBatch(customEntries);
  return summary;
}

export interface BackupBundle {
  version: string;
  exportedAt: string;
  employees: Omit<Employee, 'createdAt' | 'updatedAt'>[];
  materials: Omit<Material, 'createdAt' | 'updatedAt'>[];
  equipmentVehicles: Omit<EquipmentVehicleMapping, 'createdAt' | 'updatedAt'>[];
  materialIssues: Omit<MaterialIssue, 'createdAt'>[];
  stockMovements: Omit<StockMovement, 'createdAt'>[];
  dieselLedger: Omit<DieselLedger, 'updatedAt'> | null;
  dieselStockEntries: Omit<DieselStockEntry, 'createdAt'>[];
  dieselIssues: Omit<DieselIssue, 'createdAt'>[];
}

export function stripTimestamps<T extends { createdAt?: Timestamp; updatedAt?: Timestamp }>(
  item: T
): Omit<T, 'createdAt' | 'updatedAt'> {
  const { createdAt: _c, updatedAt: _u, ...rest } = item;
  return rest;
}

export async function restoreBackupBundle(
  bundle: BackupBundle,
  user: User
): Promise<{ restoredCounts: Record<string, number> }> {
  const counts: Record<string, number> = {
    employees: 0,
    materials: 0,
    equipmentVehicles: 0,
  };

  // Restore master collections safely without breaking existing issued ledger integrity
  const existingEmps = await getDocs(query(collection(db, 'employees'), limit(2000)));
  const existingEmpIds = new Set(existingEmps.docs.map((d) => d.id));

  for (const emp of bundle.employees || []) {
    if (!emp.id || !emp.employeeCode || !emp.employeeName || !emp.department) continue;
    const empKey = normalizeCodeKey(emp.employeeCode);
    const empRef = doc(db, 'employees', emp.id);
    const idxRef = doc(db, 'employeeIndex', empKey);
    await runTransaction(db, async (tx) => {
      if (!existingEmpIds.has(emp.id)) {
        const idxSnap = await tx.get(idxRef);
        if (idxSnap.exists()) return;
        tx.set(empRef, {
          employeeCode: clampStr(emp.employeeCode, SCHEMA_LIMITS.CODE_MAX),
          employeeKey: empKey,
          employeeName: clampStr(emp.employeeName, SCHEMA_LIMITS.NAME_MAX),
          department: clampStr(emp.department, SCHEMA_LIMITS.DEPT_MAX),
          createdBy: user.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(idxRef, {
          mappingId: emp.id,
          code: clampStr(emp.employeeCode, SCHEMA_LIMITS.CODE_MAX),
          updatedAt: serverTimestamp(),
        });
        counts.employees += 1;
      }
    });
  }

  for (const mat of bundle.materials || []) {
    if (!mat.materialCode || !mat.description || !mat.uom) continue;
    const matId = materialDocId(mat.materialCode);
    const matRef = doc(db, 'materials', matId);
    const openingStock = roundQty(Math.max(0, Number(mat.openingStock || 0)));
    const currentStock = roundQty(Math.max(0, Number(mat.currentStock || 0)));
    const storageLocation = clampStr(mat.storageLocation || '', SCHEMA_LIMITS.LOCATION_MAX);

    await runTransaction(db, async (tx) => {
      const snap = await tx.get(matRef);
      if (snap.exists()) return;
      const needsAudit = openingStock > 0 || currentStock > 0;
      const movId = needsAudit ? generateId('mov') : undefined;
      const payload: Record<string, unknown> = {
        materialCode: clampStr(mat.materialCode, SCHEMA_LIMITS.CODE_MAX),
        description: clampStr(mat.description, SCHEMA_LIMITS.DESC_MAX),
        uom: clampStr(mat.uom, SCHEMA_LIMITS.UOM_MAX),
        storageLocation,
        openingStock,
        currentStock,
        createdBy: user.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      };
      if (movId) {
        payload.lastTxId = movId;
      }
      if (mat.unitRate !== undefined && Number.isFinite(mat.unitRate) && mat.unitRate >= 0) {
        payload.unitRate = roundQty(mat.unitRate);
      }
      tx.set(matRef, payload);
      if (movId) {
        tx.set(doc(db, 'stockMovements', movId), {
          transactionDate: todayISO(),
          materialId: matId,
          materialCode: clampStr(mat.materialCode, SCHEMA_LIMITS.CODE_MAX),
          materialDescription: clampStr(mat.description, SCHEMA_LIMITS.DESC_MAX),
          uom: clampStr(mat.uom, SCHEMA_LIMITS.UOM_MAX),
          movementType: 'opening',
          quantityDelta: currentStock,
          previousStock: 0,
          newStock: currentStock,
          storageLocation,
          remarks: 'Restored from JSON backup',
          performedByUid: user.uid,
          performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
          createdAt: serverTimestamp(),
        });
      }
      counts.materials += 1;
    });
  }

  for (const eqv of bundle.equipmentVehicles || []) {
    if (!eqv.id || !eqv.equipmentNumber || !eqv.vehicleNumber) continue;
    const eqKey = normalizeCodeKey(eqv.equipmentNumber);
    const vehKey = normalizeCodeKey(eqv.vehicleNumber);
    const eqIdxRef = doc(db, 'equipmentIndex', eqKey);
    const vehIdxRef = doc(db, 'vehicleIndex', vehKey);
    const mapRef = doc(db, 'equipmentVehicles', eqv.id);

    await runTransaction(db, async (tx) => {
      const [mSnap, eSnap, vSnap] = await Promise.all([
        tx.get(mapRef),
        tx.get(eqIdxRef),
        tx.get(vehIdxRef),
      ]);
      if (mSnap.exists() || eSnap.exists() || vSnap.exists()) return;
      tx.set(mapRef, {
        equipmentNumber: clampStr(eqv.equipmentNumber, SCHEMA_LIMITS.CODE_MAX),
        vehicleNumber: clampStr(eqv.vehicleNumber, SCHEMA_LIMITS.CODE_MAX),
        equipmentKey: eqKey,
        vehicleKey: vehKey,
        description: clampStr(eqv.description || '', SCHEMA_LIMITS.SHORT_DESC_MAX),
        createdBy: user.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      tx.set(eqIdxRef, {
        mappingId: eqv.id,
        code: clampStr(eqv.equipmentNumber, SCHEMA_LIMITS.CODE_MAX),
        updatedAt: serverTimestamp(),
      });
      tx.set(vehIdxRef, {
        mappingId: eqv.id,
        code: clampStr(eqv.vehicleNumber, SCHEMA_LIMITS.CODE_MAX),
        updatedAt: serverTimestamp(),
      });
      counts.equipmentVehicles += 1;
    });
  }

  return { restoredCounts: counts };
}
