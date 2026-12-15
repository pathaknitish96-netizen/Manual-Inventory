import type { User } from 'firebase/auth';
import {
  collection,
  deleteDoc,
  doc,
  getDoc,
  getDocFromServer,
  getDocs,
  limit,
  query,
  runTransaction,
  serverTimestamp,
  setDoc,
  updateDoc,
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
  type ImportModuleKey,
  type Material,
  type MaterialIssue,
  type SharedImportTemplate,
  type StockMovement,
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

export function materialDocId(materialCode: string, ownerUid?: string): string {
  const prefix = ownerUid ? `${ownerUid}__` : '';
  return `${prefix}MAT_${normalizeCodeKey(materialCode)}`.slice(0, 128);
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

export async function publishSharedImportTemplate(
  input: {
    id?: string;
    name: string;
    module: ImportModuleKey;
    headerMode: 'row' | 'none';
    headerRowIndex: number;
    columns: { colIndex: number; headerText: string; mappedTo: string }[];
    options: {
      defaultUom?: string;
      defaultDepartment?: string;
      stockMode?: 'opening' | 'addition';
      dieselImportMode?: 'auto' | 'issue' | 'addition' | 'opening' | 'adjustment';
      appendCustomToText?: boolean;
    };
    published: boolean;
  },
  user: User,
  existingTemplate?: SharedImportTemplate | null
): Promise<string> {
  const cleanName = clampStr(input.name, SCHEMA_LIMITS.TEMPLATE_NAME_MAX);
  if (!cleanName) {
    throw new Error('Template name is required.');
  }
  if (!input.columns || input.columns.length === 0) {
    throw new Error('At least one mapped column is required.');
  }

  const tplId = existingTemplate?.id || input.id || generateId('stpl');
  const tplRef = doc(db, 'sharedImportTemplates', tplId);

  const sanitizedColumns = input.columns
    .slice(0, SCHEMA_LIMITS.TEMPLATE_COLS_MAX)
    .map((c) => ({
      colIndex: Math.max(0, Math.min(200, Math.floor(c.colIndex))),
      headerText: clampStr(c.headerText || `Column ${c.colIndex + 1}`, 120) || 'Column',
      mappedTo: clampStr(c.mappedTo || '__custom__', 40) || '__custom__',
    }));

  const sanitizedOptions: Record<string, unknown> = {};
  if (input.options.defaultUom !== undefined) {
    sanitizedOptions.defaultUom = clampStr(input.options.defaultUom, SCHEMA_LIMITS.UOM_MAX);
  }
  if (input.options.defaultDepartment !== undefined) {
    sanitizedOptions.defaultDepartment = clampStr(
      input.options.defaultDepartment,
      SCHEMA_LIMITS.DEPT_MAX
    );
  }
  if (input.options.stockMode === 'opening' || input.options.stockMode === 'addition') {
    sanitizedOptions.stockMode = input.options.stockMode;
  }
  if (
    input.options.dieselImportMode &&
    ['auto', 'issue', 'addition', 'opening', 'adjustment'].includes(
      input.options.dieselImportMode
    )
  ) {
    sanitizedOptions.dieselImportMode = input.options.dieselImportMode;
  }
  if (input.options.appendCustomToText !== undefined) {
    sanitizedOptions.appendCustomToText = Boolean(input.options.appendCustomToText);
  }

  try {
    if (existingTemplate) {
      await updateDoc(tplRef, {
        name: cleanName,
        module: input.module,
        headerMode: input.headerMode,
        headerRowIndex: Math.max(0, Math.min(100, Math.floor(input.headerRowIndex))),
        columns: sanitizedColumns,
        options: sanitizedOptions,
        published: Boolean(input.published),
        updatedAt: serverTimestamp(),
      });
    } else {
      await setDoc(tplRef, {
        id: tplId,
        name: cleanName,
        module: input.module,
        headerMode: input.headerMode,
        headerRowIndex: Math.max(0, Math.min(100, Math.floor(input.headerRowIndex))),
        columns: sanitizedColumns,
        options: sanitizedOptions,
        published: Boolean(input.published),
        createdByUid: user.uid,
        createdByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
    }
    return tplId;
  } catch (error) {
    handleFirestoreError(error, OperationType.WRITE, `sharedImportTemplates/${tplId}`);
  }
}

export async function deleteSharedImportTemplate(templateId: string): Promise<void> {
  try {
    await deleteDoc(doc(db, 'sharedImportTemplates', templateId));
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, `sharedImportTemplates/${templateId}`);
  }
}

export async function addEmployee(
  input: { employeeCode: string; employeeName: string; department: string },
  uid: string,
  ownerUidOverride?: string
): Promise<void> {
  const employeeCode = clampStr(input.employeeCode, SCHEMA_LIMITS.CODE_MAX);
  const employeeName = clampStr(input.employeeName, SCHEMA_LIMITS.NAME_MAX);
  const department = clampStr(input.department, SCHEMA_LIMITS.DEPT_MAX);
  if (!employeeCode || !employeeName || !department) {
    throw new Error('Employee Code, Name, and Department are required.');
  }

  const ownerUid = ownerUidOverride || uid;
  const employeeKey = normalizeCodeKey(employeeCode);
  const employeeId = generateId('emp');
  const empRef = doc(db, 'employees', employeeId);
  const idxRef = doc(db, 'employeeIndex', scopedIndexId(ownerUid, employeeKey));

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
        ownerUid,
        createdBy: uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      tx.set(idxRef, {
        mappingId: employeeId,
        code: employeeCode,
        ownerUid,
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
  if (!existing.ownerUid) {
    throw new Error(
      'This legacy employee record does not have an owner yet. Run Safe Ownership Migration in Upload & Backup first.'
    );
  }

  const ownerUid = existing.ownerUid;
  const newKey = normalizeCodeKey(employeeCode);
  const empRef = doc(db, 'employees', existing.id);
  const oldIdxRef = doc(db, 'employeeIndex', scopedIndexId(ownerUid, existing.employeeKey));
  const newIdxRef = doc(db, 'employeeIndex', scopedIndexId(ownerUid, newKey));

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
          ownerUid,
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
  const idxRef = doc(
    db,
    'employeeIndex',
    employee.ownerUid
      ? scopedIndexId(employee.ownerUid, employee.employeeKey)
      : employee.employeeKey
  );
  try {
    await runTransaction(db, async (tx) => {
      tx.delete(empRef);
      tx.delete(idxRef);
    });
  } catch (error) {
    handleFirestoreError(error, OperationType.DELETE, `employees/${employee.id}`);
  }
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
  isAdmin: boolean,
  ownerUidOverride?: string
): Promise<void> {
  const materialCode = clampStr(input.materialCode, SCHEMA_LIMITS.CODE_MAX);
  const description = clampStr(input.description, SCHEMA_LIMITS.DESC_MAX);
  const uom = clampStr(input.uom, SCHEMA_LIMITS.UOM_MAX);
  const storageLocation = clampStr(input.storageLocation || '', SCHEMA_LIMITS.LOCATION_MAX);
  if (!materialCode || !description || !uom) {
    throw new Error('Material Code, Description, and UOM are required.');
  }

  const ownerUid = ownerUidOverride || user.uid;
  const openingStock = isAdmin ? roundQty(Math.max(0, Number(input.openingStock || 0))) : 0;
  const matId = materialDocId(materialCode, ownerUid);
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
        ownerUid,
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
          ownerUid,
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
  if (!material.ownerUid) {
    throw new Error(
      'This legacy material record does not have an owner yet. Run Safe Ownership Migration in Upload & Backup first.'
    );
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
      if (!mat.ownerUid) {
        throw new Error(
          'This legacy material record requires Safe Ownership Migration before stock updates.'
        );
      }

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
        ownerUid: mat.ownerUid,
        performedByUid: user.uid,
        performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
        createdAt: serverTimestamp(),
      });

      return newStock;
    });
  } catch (error) {
    if (
      error instanceof Error &&
      (error.message.includes('negative stock') ||
        error.message.includes('not found') ||
        error.message.includes('Ownership Migration'))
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
      if (!emp.ownerUid || !mat.ownerUid) {
        throw new Error(
          'Legacy employee or material requires Safe Ownership Migration before issuing.'
        );
      }
      if (emp.ownerUid !== mat.ownerUid) {
        throw new Error(
          'Employee and Material belong to different inventory owners and cannot be combined.'
        );
      }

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
        ownerUid: mat.ownerUid,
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
        error.message.includes('no longer exists') ||
        error.message.includes('different inventory owners') ||
        error.message.includes('Ownership Migration'))
    ) {
      throw error;
    }
    handleFirestoreError(error, OperationType.WRITE, `materialIssues/${input.txId}`);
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
      'This legacy Equipment-Vehicle record does not have an owner yet. Run Safe Ownership Migration first.'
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
        tx.update(newEqIdxRef, {
          code: equipmentNumber,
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
        tx.update(newVehIdxRef, {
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

export async function recordDieselStockEntry(
  input: {
    txId: string;
    transactionDate: string;
    entryType: StockMovementType;
    quantity: number;
    supplierOrRef: string;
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
            'Opening diesel stock is already initialized. Use "Add Diesel Stock" or "Stock Adjustment" instead.'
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
        supplierOrRef: clampStr(input.supplierOrRef || '', SCHEMA_LIMITS.SUPPLIER_MAX),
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
        throw new Error(
          'This legacy Equipment-Vehicle mapping requires Safe Ownership Migration before issuing diesel.'
        );
      }

      const ownerUid = mapping.ownerUid;
      const ledgerRef = doc(db, 'dieselLedger', ownerUid);
      const ledgerSnap = await tx.get(ledgerRef);

      if (!ledgerSnap.exists()) {
        throw new Error(
          'Diesel stock has not been initialized yet for this inventory scope. Enter Opening Diesel Stock first.'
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
        error.message.includes('initialized') ||
        error.message.includes('Ownership Migration'))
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
  options: { updateExisting: boolean; transactionDate: string; ownerUid?: string },
  existingMaterials: Material[],
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const ownerUid = options.ownerUid || user.uid;
  const workingList = existingMaterials.filter((m) => m.ownerUid === ownerUid);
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

    const match = resolveMaterialLookup(code, storageLocation, workingList, ownerUid);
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
          ownerUid,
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
            ownerUid,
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
          ownerUid,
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

  saveCustomFieldsBatch(customEntries, ownerUid);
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
    ownerUid?: string;
  },
  existingMaterials: Material[],
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const ownerUid = options.ownerUid || user.uid;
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

    const match = resolveMaterialLookup(code, storageLocation, existingMaterials, ownerUid);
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
        const matOwnerUid = liveMat.ownerUid || ownerUid;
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
            ownerUid: matOwnerUid,
            performedByUid: user.uid,
            performedByEmail: clampStr(user.email || '', SCHEMA_LIMITS.EMAIL_MAX),
            createdAt: serverTimestamp(),
          });
          return 'updated' as const;
        }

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
          ownerUid: matOwnerUid,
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

  saveCustomFieldsBatch(customEntries, ownerUid);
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
  options: { updateExisting: boolean; ownerUid?: string },
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const ownerUid = options.ownerUid || user.uid;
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

    const idxRef = doc(db, 'employeeIndex', scopedIndexId(ownerUid, employeeKey));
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
          ownerUid,
          createdBy: user.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(idxRef, {
          mappingId: newEmpId,
          code: employeeCode,
          ownerUid,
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

  saveCustomFieldsBatch(customEntries, ownerUid);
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
  options: { updateExisting: boolean; ownerUid?: string },
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const ownerUid = options.ownerUid || user.uid;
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

    const eqIdxRef = doc(db, 'equipmentIndex', scopedIndexId(ownerUid, eqKey));
    const vehIdxRef = doc(db, 'vehicleIndex', scopedIndexId(ownerUid, vehKey));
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

  saveCustomFieldsBatch(customEntries, ownerUid);
  return summary;
}

export interface UniversalDieselImportRow {
  entryKind: 'issue' | 'opening' | 'addition' | 'adjustment';
  transactionDate: string;
  quantity: number;
  mappingId?: string;
  equipmentNumber?: string;
  vehicleNumber?: string;
  meterReading?: string;
  supplierOrRef?: string;
  remarks?: string;
  customFields?: Record<string, string>;
}

export async function universalImportDiesel(
  rows: UniversalDieselImportRow[],
  options: { fallbackDate: string; ownerUid?: string },
  mappings: EquipmentVehicleMapping[],
  user: User
): Promise<ImportSummary> {
  const summary: ImportSummary = { created: 0, updated: 0, skipped: 0, errors: [] };
  const customEntries: SavedCustomFieldsEntry[] = [];
  const ownerUid = options.ownerUid || user.uid;
  const scopedMappings = mappings.filter((m) => m.ownerUid === ownerUid);

  const mapById = new Map(scopedMappings.map((m) => [m.id, m]));
  const mapByEq = new Map(
    scopedMappings.map((m) => [m.equipmentKey || normalizeCodeKey(m.equipmentNumber), m])
  );
  const mapByVeh = new Map(
    scopedMappings.map((m) => [m.vehicleKey || normalizeCodeKey(m.vehicleNumber), m])
  );

  for (const row of rows) {
    const qty = roundQty(row.quantity);
    const txDate = SCHEMA_LIMITS.DATE_PATTERN.test(row.transactionDate)
      ? row.transactionDate
      : options.fallbackDate;

    if (
      !Number.isFinite(qty) ||
      (row.entryKind === 'adjustment' ? qty === 0 : qty <= 0)
    ) {
      summary.errors.push(`Invalid diesel quantity (${row.quantity}).`);
      summary.skipped += 1;
      continue;
    }

    const txId = generateId(row.entryKind === 'issue' ? 'di' : 'dse');

    try {
      if (row.entryKind === 'issue') {
        const eqKey = row.equipmentNumber ? normalizeCodeKey(row.equipmentNumber) : '';
        const vehKey = row.vehicleNumber ? normalizeCodeKey(row.vehicleNumber) : '';
        const mapping =
          (row.mappingId ? mapById.get(row.mappingId) : undefined) ||
          (eqKey ? mapByEq.get(eqKey) : undefined) ||
          (vehKey ? mapByVeh.get(vehKey) : undefined);

        if (!mapping) {
          summary.errors.push(
            `Equipment/Vehicle (${row.equipmentNumber || row.vehicleNumber || 'unknown'}) not found in master.`
          );
          summary.skipped += 1;
          continue;
        }

        await issueDieselAtomic(
          {
            txId,
            transactionDate: txDate,
            mappingId: mapping.id,
            quantity: qty,
            meterReading: row.meterReading || '',
            remarks: row.remarks || 'Universal diesel import',
          },
          user
        );
        summary.created += 1;

        if (row.customFields && Object.keys(row.customFields).length > 0) {
          customEntries.push({
            entityType: 'diesel',
            recordKey: txId,
            label: `${mapping.equipmentNumber} ↔ ${mapping.vehicleNumber} (${txDate})`,
            fields: row.customFields,
            updatedAt: todayISO(),
          });
        }
      } else {
        await recordDieselStockEntry(
          {
            txId,
            transactionDate: txDate,
            entryType: row.entryKind,
            quantity: qty,
            supplierOrRef: row.supplierOrRef || '',
            remarks: row.remarks || 'Universal diesel stock import',
          },
          user,
          ownerUid
        );
        if (row.entryKind === 'opening') summary.created += 1;
        else summary.updated += 1;

        if (row.customFields && Object.keys(row.customFields).length > 0) {
          customEntries.push({
            entityType: 'diesel',
            recordKey: txId,
            label: `Diesel ${row.entryKind} (${txDate})`,
            fields: row.customFields,
            updatedAt: todayISO(),
          });
        }
      }
    } catch (error) {
      summary.errors.push(
        `${txDate} (${row.entryKind}): ${error instanceof Error ? error.message : 'Diesel import failed'}`
      );
      summary.skipped += 1;
    }
  }

  saveCustomFieldsBatch(customEntries, ownerUid);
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
  user: User,
  ownerUidOverride?: string
): Promise<{ restoredCounts: Record<string, number> }> {
  const ownerUid = ownerUidOverride || user.uid;
  const counts: Record<string, number> = {
    employees: 0,
    materials: 0,
    equipmentVehicles: 0,
  };

  for (const emp of bundle.employees || []) {
    if (!emp.id || !emp.employeeCode || !emp.employeeName || !emp.department) continue;
    const empKey = normalizeCodeKey(emp.employeeCode);
    const targetEmpId = emp.id.startsWith(`${ownerUid}__`)
      ? emp.id.slice(0, 128)
      : `${ownerUid}__${emp.id}`.slice(0, 128);
    const empRef = doc(db, 'employees', targetEmpId);
    const idxRef = doc(db, 'employeeIndex', scopedIndexId(ownerUid, empKey));
    await runTransaction(db, async (tx) => {
      const [empSnap, idxSnap] = await Promise.all([tx.get(empRef), tx.get(idxRef)]);
      if (empSnap.exists() || idxSnap.exists()) return;
      tx.set(empRef, {
        employeeCode: clampStr(emp.employeeCode, SCHEMA_LIMITS.CODE_MAX),
        employeeKey: empKey,
        employeeName: clampStr(emp.employeeName, SCHEMA_LIMITS.NAME_MAX),
        department: clampStr(emp.department, SCHEMA_LIMITS.DEPT_MAX),
        ownerUid,
        createdBy: user.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      tx.set(idxRef, {
        mappingId: targetEmpId,
        code: clampStr(emp.employeeCode, SCHEMA_LIMITS.CODE_MAX),
        ownerUid,
        updatedAt: serverTimestamp(),
      });
      counts.employees += 1;
    });
  }

  for (const mat of bundle.materials || []) {
    if (!mat.materialCode || !mat.description || !mat.uom) continue;
    const matId = materialDocId(mat.materialCode, ownerUid);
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
        ownerUid,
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
          ownerUid,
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
    const targetMapId = eqv.id.startsWith(`${ownerUid}__`)
      ? eqv.id.slice(0, 128)
      : `${ownerUid}__${eqv.id}`.slice(0, 128);
    const eqIdxRef = doc(db, 'equipmentIndex', scopedIndexId(ownerUid, eqKey));
    const vehIdxRef = doc(db, 'vehicleIndex', scopedIndexId(ownerUid, vehKey));
    const mapRef = doc(db, 'equipmentVehicles', targetMapId);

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
        ownerUid,
        createdBy: user.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      });
      tx.set(eqIdxRef, {
        mappingId: targetMapId,
        code: clampStr(eqv.equipmentNumber, SCHEMA_LIMITS.CODE_MAX),
        ownerUid,
        updatedAt: serverTimestamp(),
      });
      tx.set(vehIdxRef, {
        mappingId: targetMapId,
        code: clampStr(eqv.vehicleNumber, SCHEMA_LIMITS.CODE_MAX),
        ownerUid,
        updatedAt: serverTimestamp(),
      });
      counts.equipmentVehicles += 1;
    });
  }

  return { restoredCounts: counts };
}

export interface OwnershipMigrationExecutionInput {
  employees: {
    id: string;
    ownerUid: string;
    employeeCode: string;
    employeeKey: string;
  }[];
  materials: { id: string; ownerUid: string }[];
  equipmentVehicles: {
    id: string;
    ownerUid: string;
    equipmentNumber: string;
    equipmentKey: string;
    vehicleNumber: string;
    vehicleKey: string;
  }[];
  materialIssues: { id: string; ownerUid: string }[];
  stockMovements: { id: string; ownerUid: string }[];
  dieselStockEntries: { id: string; ownerUid: string }[];
  dieselIssues: { id: string; ownerUid: string }[];
  dieselLedgerCopy: {
    targetOwnerUid: string;
  } | null;
}

export interface OwnershipMigrationExecutionResult {
  migratedCount: number;
  skippedCount: number;
  logs: string[];
}

export async function executeConfidentOwnershipMigration(
  plan: OwnershipMigrationExecutionInput
): Promise<OwnershipMigrationExecutionResult> {
  const logs: string[] = [];
  let migratedCount = 0;
  let skippedCount = 0;

  // 1. Employees + additive scoped employeeIndex
  for (const item of plan.employees) {
    const empRef = doc(db, 'employees', item.id);
    const idxRef = doc(db, 'employeeIndex', scopedIndexId(item.ownerUid, item.employeeKey));
    const didMigrate = await runTransaction(db, async (tx) => {
      const [empSnap, idxSnap] = await Promise.all([tx.get(empRef), tx.get(idxRef)]);
      if (!empSnap.exists() || 'ownerUid' in empSnap.data()) {
        return false;
      }
      tx.update(empRef, { ownerUid: item.ownerUid });
      if (!idxSnap.exists()) {
        tx.set(idxRef, {
          mappingId: item.id,
          code: item.employeeCode,
          ownerUid: item.ownerUid,
          updatedAt: serverTimestamp(),
        });
      }
      return true;
    });
    if (didMigrate) {
      migratedCount += 1;
      logs.push(`employees/${item.id} -> ownerUid=${item.ownerUid} (+ scoped index)`);
    } else {
      skippedCount += 1;
    }
  }

  // 2. Materials
  for (const item of plan.materials) {
    const matRef = doc(db, 'materials', item.id);
    const snap = await getDoc(matRef);
    if (!snap.exists() || 'ownerUid' in snap.data()) {
      skippedCount += 1;
      continue;
    }
    await updateDoc(matRef, { ownerUid: item.ownerUid });
    migratedCount += 1;
    logs.push(`materials/${item.id} -> ownerUid=${item.ownerUid}`);
  }

  // 3. Equipment-Vehicles + additive scoped equipmentIndex & vehicleIndex
  for (const item of plan.equipmentVehicles) {
    const mapRef = doc(db, 'equipmentVehicles', item.id);
    const eqIdxRef = doc(
      db,
      'equipmentIndex',
      scopedIndexId(item.ownerUid, item.equipmentKey)
    );
    const vehIdxRef = doc(
      db,
      'vehicleIndex',
      scopedIndexId(item.ownerUid, item.vehicleKey)
    );
    const didMigrate = await runTransaction(db, async (tx) => {
      const [mapSnap, eqSnap, vehSnap] = await Promise.all([
        tx.get(mapRef),
        tx.get(eqIdxRef),
        tx.get(vehIdxRef),
      ]);
      if (!mapSnap.exists() || 'ownerUid' in mapSnap.data()) {
        return false;
      }
      tx.update(mapRef, { ownerUid: item.ownerUid });
      if (!eqSnap.exists()) {
        tx.set(eqIdxRef, {
          mappingId: item.id,
          code: item.equipmentNumber,
          ownerUid: item.ownerUid,
          updatedAt: serverTimestamp(),
        });
      }
      if (!vehSnap.exists()) {
        tx.set(vehIdxRef, {
          mappingId: item.id,
          code: item.vehicleNumber,
          ownerUid: item.ownerUid,
          updatedAt: serverTimestamp(),
        });
      }
      return true;
    });
    if (didMigrate) {
      migratedCount += 1;
      logs.push(
        `equipmentVehicles/${item.id} -> ownerUid=${item.ownerUid} (+ scoped indexes)`
      );
    } else {
      skippedCount += 1;
    }
  }

  // 4. Material Issues, Stock Movements, Diesel Stock Entries, Diesel Issues (one-time stamp)
  const simpleStampCollections: {
    name:
      | 'materialIssues'
      | 'stockMovements'
      | 'dieselStockEntries'
      | 'dieselIssues';
    items: { id: string; ownerUid: string }[];
  }[] = [
    { name: 'materialIssues', items: plan.materialIssues },
    { name: 'stockMovements', items: plan.stockMovements },
    { name: 'dieselStockEntries', items: plan.dieselStockEntries },
    { name: 'dieselIssues', items: plan.dieselIssues },
  ];

  for (const colGroup of simpleStampCollections) {
    for (const item of colGroup.items) {
      const ref = doc(db, colGroup.name, item.id);
      const snap = await getDoc(ref);
      if (!snap.exists() || 'ownerUid' in snap.data()) {
        skippedCount += 1;
        continue;
      }
      await updateDoc(ref, { ownerUid: item.ownerUid });
      migratedCount += 1;
      logs.push(`${colGroup.name}/${item.id} -> ownerUid=${item.ownerUid}`);
    }
  }

  // 5. Additive copy of dieselLedger/main -> dieselLedger/{targetOwnerUid}
  if (plan.dieselLedgerCopy) {
    const targetUid = plan.dieselLedgerCopy.targetOwnerUid;
    const mainRef = doc(db, 'dieselLedger', 'main');
    const targetRef = doc(db, 'dieselLedger', targetUid);
    const copied = await runTransaction(db, async (tx) => {
      const [mainSnap, targetSnap] = await Promise.all([
        tx.get(mainRef),
        tx.get(targetRef),
      ]);
      if (!mainSnap.exists() || targetSnap.exists()) {
        return false;
      }
      const mainData = mainSnap.data() as DieselLedger;
      const copyPayload: Record<string, unknown> = {
        openingStock: mainData.openingStock,
        totalAdded: mainData.totalAdded,
        totalIssued: mainData.totalIssued,
        availableBalance: mainData.availableBalance,
        ownerUid: targetUid,
        updatedBy: mainData.updatedBy,
        updatedAt: mainData.updatedAt,
      };
      if (mainData.lastTxId) {
        copyPayload.lastTxId = mainData.lastTxId;
      }
      tx.set(targetRef, copyPayload);
      return true;
    });
    if (copied) {
      migratedCount += 1;
      logs.push(
        `dieselLedger/${targetUid} <- additive copy from dieselLedger/main (main preserved)`
      );
    } else {
      skippedCount += 1;
    }
  }

  // Keep unused import check clean if query/collection/getDocs not needed here
  void query;
  void collection;
  void getDocs;
  void limit;

  return { migratedCount, skippedCount, logs };
}
