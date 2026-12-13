/// <reference types="node" />
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { after, before, beforeEach, describe, it } from 'node:test';
import {
  assertFails,
  assertSucceeds,
  initializeTestEnvironment,
  type RulesTestContext,
  type RulesTestEnvironment,
} from '@firebase/rules-unit-testing';
import firebase from 'firebase/compat/app';
import 'firebase/compat/firestore';

const PROJECT_ID = 'demo-manual-inventory';
const RULES_PATH = resolve(process.cwd(), 'firestore.rules');
const MASTER_EMAIL = 'pathaknitish96@gmail.com';

const USERS = {
  master: { uid: 'uid_master', email: MASTER_EMAIL, displayName: 'Master Admin' },
  admin: { uid: 'uid_admin', email: 'admin@site.example', displayName: 'Site Admin' },
  admin2: { uid: 'uid_admin2', email: 'admin2@site.example', displayName: 'Second Admin' },
  operator: { uid: 'uid_operator', email: 'operator@site.example', displayName: 'Store Operator' },
  viewer: { uid: 'uid_viewer', email: 'viewer@site.example', displayName: 'Project Viewer' },
  pending: { uid: 'uid_pending', email: 'pending@site.example', displayName: 'Pending Staff' },
} as const;

const serverTimestamp = () => firebase.firestore.FieldValue.serverTimestamp();

function roundQty(value: number): number {
  return Math.round(value * 1000) / 1000;
}

function parseFirestoreHostAndPort(): { host: string; port: number } | undefined {
  const raw = process.env.FIRESTORE_EMULATOR_HOST;
  if (!raw) return undefined;
  const parsed = new URL(`http://${raw}`);
  return {
    host: parsed.hostname,
    port: Number(parsed.port || 8080),
  };
}

function dbOf(ctx: RulesTestContext): firebase.firestore.Firestore {
  return ctx.firestore();
}

function authedDb(
  testEnv: RulesTestEnvironment,
  user: { uid: string; email: string },
  emailVerified = true
): firebase.firestore.Firestore {
  return testEnv
    .authenticatedContext(user.uid, {
      email: user.email,
      email_verified: emailVerified,
    })
    .firestore();
}

async function seedBaseState(testEnv: RulesTestEnvironment): Promise<void> {
  await testEnv.withSecurityRulesDisabled(async (ctx) => {
    const db = dbOf(ctx);
    const now = firebase.firestore.Timestamp.now();

    await Promise.all([
      db.doc(`users/${USERS.master.uid}`).set({
        uid: USERS.master.uid,
        email: USERS.master.email,
        displayName: USERS.master.displayName,
        role: 'master_admin',
        active: true,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.admin.uid}`).set({
        uid: USERS.admin.uid,
        email: USERS.admin.email,
        displayName: USERS.admin.displayName,
        role: 'admin',
        active: true,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.admin2.uid}`).set({
        uid: USERS.admin2.uid,
        email: USERS.admin2.email,
        displayName: USERS.admin2.displayName,
        role: 'admin',
        active: true,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.operator.uid}`).set({
        uid: USERS.operator.uid,
        email: USERS.operator.email,
        displayName: USERS.operator.displayName,
        role: 'operator',
        active: true,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.viewer.uid}`).set({
        uid: USERS.viewer.uid,
        email: USERS.viewer.email,
        displayName: USERS.viewer.displayName,
        role: 'viewer',
        active: true,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.pending.uid}`).set({
        uid: USERS.pending.uid,
        email: USERS.pending.email,
        displayName: USERS.pending.displayName,
        role: 'pending',
        active: false,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('employees/emp_1').set({
        employeeCode: 'EMP-001',
        employeeKey: 'EMP_001',
        employeeName: 'Ramesh Verma',
        department: 'Civil',
        createdBy: USERS.master.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('employeeIndex/EMP_001').set({
        mappingId: 'emp_1',
        code: 'EMP-001',
        updatedAt: now,
      }),
      db.doc('materials/MAT_CEM_01').set({
        materialCode: 'CEM-01',
        description: 'OPC Cement 53 Grade',
        uom: 'BAG',
        storageLocation: 'Yard-A',
        unitRate: 420,
        openingStock: 100,
        currentStock: 100,
        lastTxId: 'mov_hist_1',
        createdBy: USERS.master.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('stockMovements/mov_hist_1').set({
        transactionDate: '2026-01-10',
        materialId: 'MAT_CEM_01',
        materialCode: 'CEM-01',
        materialDescription: 'OPC Cement 53 Grade',
        uom: 'BAG',
        movementType: 'opening',
        quantityDelta: 100,
        previousStock: 0,
        newStock: 100,
        storageLocation: 'Yard-A',
        remarks: 'Initial opening stock',
        performedByUid: USERS.master.uid,
        performedByEmail: USERS.master.email,
        createdAt: now,
      }),
      db.doc('materialIssues/mi_hist_1').set({
        transactionDate: '2026-01-11',
        employeeId: 'emp_1',
        employeeCode: 'EMP-001',
        employeeName: 'Ramesh Verma',
        department: 'Civil',
        materialId: 'MAT_CEM_01',
        materialCode: 'CEM-01',
        materialDescription: 'OPC Cement 53 Grade',
        uom: 'BAG',
        quantity: 10,
        balanceAfter: 100,
        remarks: 'Historical record',
        issuedByUid: USERS.operator.uid,
        issuedByEmail: USERS.operator.email,
        createdAt: now,
      }),
      db.doc('equipmentVehicles/eqv_1').set({
        equipmentNumber: 'EQ-101',
        vehicleNumber: 'MH-12-AB-1001',
        equipmentKey: 'EQ_101',
        vehicleKey: 'MH_12_AB_1001',
        description: 'Excavator CAT 320',
        createdBy: USERS.master.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('equipmentIndex/EQ_101').set({
        mappingId: 'eqv_1',
        code: 'EQ-101',
        updatedAt: now,
      }),
      db.doc('vehicleIndex/MH_12_AB_1001').set({
        mappingId: 'eqv_1',
        code: 'MH-12-AB-1001',
        updatedAt: now,
      }),
      db.doc('dieselLedger/main').set({
        openingStock: 500,
        totalAdded: 0,
        totalIssued: 0,
        availableBalance: 500,
        lastTxId: 'dse_init_1',
        updatedBy: USERS.master.uid,
        updatedAt: now,
      }),
      db.doc('dieselStockEntries/dse_init_1').set({
        transactionDate: '2026-01-10',
        entryType: 'opening',
        quantity: 500,
        balanceAfter: 500,
        supplierOrRef: 'IOCL-01',
        remarks: 'Initial tank stock',
        performedByUid: USERS.master.uid,
        performedByEmail: USERS.master.email,
        createdAt: now,
      }),
      db.doc('dieselIssues/di_hist_1').set({
        transactionDate: '2026-01-11',
        mappingId: 'eqv_1',
        equipmentNumber: 'EQ-101',
        vehicleNumber: 'MH-12-AB-1001',
        quantity: 20,
        balanceAfter: 500,
        meterReading: '1240',
        remarks: 'Historical diesel issue',
        issuedByUid: USERS.operator.uid,
        issuedByEmail: USERS.operator.email,
        createdAt: now,
      }),
    ]);
  });
}

async function runAtomicMaterialIssue(
  db: firebase.firestore.Firestore,
  params: {
    txId: string;
    materialId: string;
    employeeId: string;
    quantity: number;
    actorUid: string;
    actorEmail: string;
    transactionDate?: string;
    remarks?: string;
  }
): Promise<void> {
  const issueRef = db.doc(`materialIssues/${params.txId}`);
  const empRef = db.doc(`employees/${params.employeeId}`);
  const matRef = db.doc(`materials/${params.materialId}`);

  await db.runTransaction(async (tx) => {
    const [empSnap, matSnap] = await Promise.all([tx.get(empRef), tx.get(matRef)]);
    const emp = empSnap.data()!;
    const mat = matSnap.data()!;
    const balanceAfter = roundQty(Number(mat.currentStock) - params.quantity);

    tx.update(matRef, {
      currentStock: balanceAfter,
      lastTxId: params.txId,
      updatedAt: serverTimestamp(),
    });
    tx.set(issueRef, {
      transactionDate: params.transactionDate || '2026-02-01',
      employeeId: params.employeeId,
      employeeCode: emp.employeeCode,
      employeeName: emp.employeeName,
      department: emp.department,
      materialId: params.materialId,
      materialCode: mat.materialCode,
      materialDescription: mat.description,
      uom: mat.uom,
      quantity: params.quantity,
      balanceAfter,
      remarks: params.remarks || 'Site work issue',
      issuedByUid: params.actorUid,
      issuedByEmail: params.actorEmail,
      createdAt: serverTimestamp(),
    });
  });
}

async function runAtomicDieselIssue(
  db: firebase.firestore.Firestore,
  params: {
    txId: string;
    mappingId: string;
    quantity: number;
    actorUid: string;
    actorEmail: string;
    transactionDate?: string;
    meterReading?: string;
    remarks?: string;
  }
): Promise<void> {
  const issueRef = db.doc(`dieselIssues/${params.txId}`);
  const mapRef = db.doc(`equipmentVehicles/${params.mappingId}`);
  const ledgerRef = db.doc('dieselLedger/main');

  await db.runTransaction(async (tx) => {
    const [mapSnap, ledgerSnap] = await Promise.all([tx.get(mapRef), tx.get(ledgerRef)]);
    const map = mapSnap.data()!;
    const ledger = ledgerSnap.data()!;
    const balanceAfter = roundQty(Number(ledger.availableBalance) - params.quantity);
    const totalIssued = roundQty(Number(ledger.totalIssued) + params.quantity);

    tx.update(ledgerRef, {
      totalIssued,
      availableBalance: balanceAfter,
      lastTxId: params.txId,
      updatedBy: params.actorUid,
      updatedAt: serverTimestamp(),
    });
    tx.set(issueRef, {
      transactionDate: params.transactionDate || '2026-02-01',
      mappingId: params.mappingId,
      equipmentNumber: map.equipmentNumber,
      vehicleNumber: map.vehicleNumber,
      quantity: params.quantity,
      balanceAfter,
      meterReading: params.meterReading || '1255',
      remarks: params.remarks || 'Fueling shift A',
      issuedByUid: params.actorUid,
      issuedByEmail: params.actorEmail,
      createdAt: serverTimestamp(),
    });
  });
}

describe('Manual Inventory — Firestore Security Rules Suite (10 Scenarios)', () => {
  let testEnv: RulesTestEnvironment;

  before(async () => {
    const rules = readFileSync(RULES_PATH, 'utf8');
    const hostPort = parseFirestoreHostAndPort();
    testEnv = await initializeTestEnvironment({
      projectId: PROJECT_ID,
      firestore: hostPort
        ? { rules, host: hostPort.host, port: hostPort.port }
        : { rules, host: '127.0.0.1', port: 8080 },
    });
  });

  beforeEach(async () => {
    await testEnv.clearFirestore();
    await seedBaseState(testEnv);
  });

  after(async () => {
    await testEnv.cleanup();
  });

  it('Test 1: Master Admin access (bootstrap, add/adjust stock, issue stock, manage users)', async () => {
    await testEnv.clearFirestore();
    const masterDb = authedDb(testEnv, USERS.master);
    await assertSucceeds(
      masterDb.doc(`users/${USERS.master.uid}`).set({
        uid: USERS.master.uid,
        email: USERS.master.email,
        displayName: USERS.master.displayName,
        role: 'master_admin',
        active: true,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    await testEnv.clearFirestore();
    await seedBaseState(testEnv);

    await assertSucceeds(
      masterDb.runTransaction(async (tx) => {
        tx.set(masterDb.doc('materials/MAT_STL_12'), {
          materialCode: 'STL-12',
          description: 'TMT Rebar 12mm',
          uom: 'MT',
          storageLocation: 'Steel-Yard',
          openingStock: 40,
          currentStock: 40,
          lastTxId: 'mov_stl_open',
          createdBy: USERS.master.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(masterDb.doc('stockMovements/mov_stl_open'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_STL_12',
          materialCode: 'STL-12',
          materialDescription: 'TMT Rebar 12mm',
          uom: 'MT',
          movementType: 'opening',
          quantityDelta: 40,
          previousStock: 0,
          newStock: 40,
          storageLocation: 'Steel-Yard',
          remarks: 'Initial steel stock',
          performedByUid: USERS.master.uid,
          performedByEmail: USERS.master.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    await assertSucceeds(
      masterDb.runTransaction(async (tx) => {
        const matRef = masterDb.doc('materials/MAT_CEM_01');
        const snap = await tx.get(matRef);
        const prev = Number(snap.data()!.currentStock);
        const next = prev + 50;
        tx.update(matRef, {
          currentStock: next,
          lastTxId: 'mov_adj_1',
          storageLocation: 'Yard-A',
          uom: 'BAG',
          updatedAt: serverTimestamp(),
        });
        tx.set(masterDb.doc('stockMovements/mov_adj_1'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_CEM_01',
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'addition',
          quantityDelta: 50,
          previousStock: prev,
          newStock: next,
          storageLocation: 'Yard-A',
          remarks: 'New cement receipt',
          performedByUid: USERS.master.uid,
          performedByEmail: USERS.master.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    await assertSucceeds(
      runAtomicMaterialIssue(masterDb, {
        txId: 'mi_master_1',
        materialId: 'MAT_CEM_01',
        employeeId: 'emp_1',
        quantity: 25,
        actorUid: USERS.master.uid,
        actorEmail: USERS.master.email,
      })
    );

    await assertSucceeds(
      runAtomicDieselIssue(masterDb, {
        txId: 'di_master_1',
        mappingId: 'eqv_1',
        quantity: 60,
        actorUid: USERS.master.uid,
        actorEmail: USERS.master.email,
      })
    );

    await assertSucceeds(
      masterDb.doc(`users/${USERS.pending.uid}`).update({
        role: 'admin',
        active: true,
        displayName: 'Promoted Admin',
        updatedAt: serverTimestamp(),
      })
    );
    await assertSucceeds(
      masterDb.doc(`users/${USERS.admin2.uid}`).update({
        role: 'operator',
        active: true,
        displayName: 'Demoted Admin2',
        updatedAt: serverTimestamp(),
      })
    );
  });

  it('Test 2: Administrator permissions (approve operator/viewer, manage stock/masters, block Master Admin/peer escalation)', async () => {
    const adminDb = authedDb(testEnv, USERS.admin);

    await assertSucceeds(
      adminDb.doc(`users/${USERS.pending.uid}`).update({
        role: 'operator',
        active: true,
        displayName: USERS.pending.displayName,
        updatedAt: serverTimestamp(),
      })
    );

    // Admin can perform authorized stock addition
    await assertSucceeds(
      adminDb.runTransaction(async (tx) => {
        const matRef = adminDb.doc('materials/MAT_CEM_01');
        const snap = await tx.get(matRef);
        const prev = Number(snap.data()!.currentStock);
        const next = prev + 25;
        tx.update(matRef, {
          currentStock: next,
          lastTxId: 'mov_admin_add_1',
          storageLocation: 'Yard-A',
          uom: 'BAG',
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_admin_add_1'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_CEM_01',
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'addition',
          quantityDelta: 25,
          previousStock: prev,
          newStock: next,
          storageLocation: 'Yard-A',
          remarks: 'Admin receipt',
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Admin cannot modify Master Admin or peer Admin
    await assertFails(
      adminDb.doc(`users/${USERS.master.uid}`).update({
        role: 'viewer',
        active: false,
        displayName: 'Hijacked',
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      adminDb.doc(`users/${USERS.admin2.uid}`).update({
        role: 'operator',
        active: false,
        displayName: USERS.admin2.displayName,
        updatedAt: serverTimestamp(),
      })
    );

    // Admin cannot promote anyone to admin or master_admin
    await assertFails(
      adminDb.doc(`users/${USERS.operator.uid}`).update({
        role: 'admin',
        active: true,
        displayName: USERS.operator.displayName,
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      adminDb.doc(`users/${USERS.operator.uid}`).update({
        role: 'master_admin',
        active: true,
        displayName: USERS.operator.displayName,
        updatedAt: serverTimestamp(),
      })
    );

    // User deletion is forbidden even for Master Admin
    const masterDb = authedDb(testEnv, USERS.master);
    await assertFails(masterDb.doc(`users/${USERS.operator.uid}`).delete());
  });

  it('Test 3: Store Operator permissions (zero-stock create & safe metadata edits; block stock, materialCode, delete, users)', async () => {
    const opDb = authedDb(testEnv, USERS.operator);

    await assertSucceeds(
      opDb.doc('materials/MAT_BRK_01').set({
        materialCode: 'BRK-01',
        description: 'Clay Bricks',
        uom: 'NOS',
        storageLocation: 'Yard-B',
        openingStock: 0,
        currentStock: 0,
        createdBy: USERS.operator.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    await assertSucceeds(
      opDb.doc('materials/MAT_CEM_01').update({
        materialCode: 'CEM-01',
        description: 'OPC Cement 53 Grade (Updated)',
        uom: 'BAG',
        storageLocation: 'Yard-A2',
        unitRate: 430,
        updatedAt: serverTimestamp(),
      })
    );

    await assertFails(
      opDb.doc('materials/MAT_CEM_01').update({
        materialCode: 'CEM-RENAMED',
        description: 'OPC Cement 53 Grade',
        uom: 'BAG',
        storageLocation: 'Yard-A',
        updatedAt: serverTimestamp(),
      })
    );

    await assertFails(
      opDb.doc('materials/MAT_SAND_01').set({
        materialCode: 'SAND-01',
        description: 'River Sand',
        uom: 'CUM',
        storageLocation: 'Yard-C',
        openingStock: 25,
        currentStock: 25,
        createdBy: USERS.operator.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    await assertFails(
      opDb.runTransaction(async (tx) => {
        tx.update(opDb.doc('materials/MAT_CEM_01'), {
          currentStock: 150,
          lastTxId: 'mov_op_illegal',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('stockMovements/mov_op_illegal'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_CEM_01',
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'addition',
          quantityDelta: 50,
          previousStock: 100,
          newStock: 150,
          storageLocation: 'Yard-A',
          remarks: 'Operator unauthorized stock add',
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    await assertFails(
      opDb.runTransaction(async (tx) => {
        tx.update(opDb.doc('dieselLedger/main'), {
          openingStock: 500,
          totalAdded: 100,
          totalIssued: 0,
          availableBalance: 600,
          lastTxId: 'dse_op_illegal',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('dieselStockEntries/dse_op_illegal'), {
          transactionDate: '2026-02-01',
          entryType: 'addition',
          quantity: 100,
          balanceAfter: 600,
          supplierOrRef: 'Unauthorized',
          remarks: 'Illegal diesel add',
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    await assertFails(opDb.doc('materials/MAT_CEM_01').delete());
    await assertFails(opDb.doc('employees/emp_1').delete());
    await assertFails(opDb.doc('equipmentVehicles/eqv_1').delete());
    await assertFails(opDb.collection('users').limit(10).get());
  });

  it('Test 4: View Only restrictions (bounded reads allowed; create, edit, delete, and issues denied)', async () => {
    const viewerDb = authedDb(testEnv, USERS.viewer);

    await assertSucceeds(viewerDb.collection('materials').limit(50).get());
    await assertSucceeds(viewerDb.collection('employees').limit(50).get());
    await assertSucceeds(viewerDb.collection('equipmentVehicles').limit(50).get());
    await assertSucceeds(viewerDb.collection('materialIssues').limit(50).get());
    await assertSucceeds(viewerDb.collection('dieselIssues').limit(50).get());
    await assertSucceeds(viewerDb.doc('dieselLedger/main').get());

    await assertFails(
      viewerDb.doc('materials/MAT_VIEW_1').set({
        materialCode: 'VIEW-1',
        description: 'Blocked',
        uom: 'NOS',
        storageLocation: '',
        openingStock: 0,
        currentStock: 0,
        createdBy: USERS.viewer.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      viewerDb.doc('materials/MAT_CEM_01').update({
        description: 'Tampered',
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(viewerDb.doc('materials/MAT_CEM_01').delete());
    await assertFails(
      runAtomicMaterialIssue(viewerDb, {
        txId: 'mi_viewer_1',
        materialId: 'MAT_CEM_01',
        employeeId: 'emp_1',
        quantity: 5,
        actorUid: USERS.viewer.uid,
        actorEmail: USERS.viewer.email,
      })
    );
    await assertFails(
      runAtomicDieselIssue(viewerDb, {
        txId: 'di_viewer_1',
        mappingId: 'eqv_1',
        quantity: 10,
        actorUid: USERS.viewer.uid,
        actorEmail: USERS.viewer.email,
      })
    );
    await assertFails(viewerDb.collection('users').limit(10).get());
  });

  it('Test 5: Unauthenticated, unverified, and pending user access denial', async () => {
    const unauthDb = testEnv.unauthenticatedContext().firestore();
    await assertFails(unauthDb.doc('materials/MAT_CEM_01').get());
    await assertFails(unauthDb.collection('materials').limit(10).get());
    await assertFails(unauthDb.collection('employees').limit(10).get());
    await assertFails(unauthDb.doc('dieselLedger/main').get());
    await assertFails(unauthDb.doc(`users/${USERS.master.uid}`).get());

    // Unverified user cannot create even a pending profile
    const unverifiedDb = authedDb(testEnv, { uid: 'uid_unv', email: 'unv@site.example' }, false);
    await assertFails(
      unverifiedDb.doc('users/uid_unv').set({
        uid: 'uid_unv',
        email: 'unv@site.example',
        displayName: 'Unverified',
        role: 'pending',
        active: false,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    // Pending user can only read own profile, denied access to all store collections
    const pendingDb = authedDb(testEnv, USERS.pending);
    await assertSucceeds(pendingDb.doc(`users/${USERS.pending.uid}`).get());
    await assertFails(pendingDb.doc('materials/MAT_CEM_01').get());
    await assertFails(pendingDb.collection('materials').limit(20).get());
    await assertFails(pendingDb.collection('employees').limit(20).get());
    await assertFails(pendingDb.collection('equipmentVehicles').limit(20).get());
    await assertFails(pendingDb.collection('materialIssues').limit(20).get());
    await assertFails(pendingDb.doc('dieselLedger/main').get());
    await assertFails(pendingDb.collection('dieselIssues').limit(20).get());
    await assertFails(pendingDb.doc('employeeIndex/EMP_001').get());
  });

  it('Test 6: Self-promotion to Admin or Master Admin prevention', async () => {
    const newVerifiedDb = authedDb(testEnv, { uid: 'uid_new', email: 'new@site.example' }, true);

    // Cannot self-register with elevated role or active: true
    await assertFails(
      newVerifiedDb.doc('users/uid_new').set({
        uid: 'uid_new',
        email: 'new@site.example',
        displayName: 'Self Admin',
        role: 'admin',
        active: true,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      newVerifiedDb.doc('users/uid_new').set({
        uid: 'uid_new',
        email: 'new@site.example',
        displayName: 'Self Master Admin',
        role: 'master_admin',
        active: true,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      newVerifiedDb.doc('users/uid_new').set({
        uid: 'uid_new',
        email: 'new@site.example',
        displayName: 'Pending Active Spoof',
        role: 'pending',
        active: true,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertSucceeds(
      newVerifiedDb.doc('users/uid_new').set({
        uid: 'uid_new',
        email: 'new@site.example',
        displayName: 'New Site Staff',
        role: 'pending',
        active: false,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    // Pending user, Operator, and Admin cannot update their own role/active status
    const pendingDb = authedDb(testEnv, USERS.pending);
    await assertFails(
      pendingDb.doc(`users/${USERS.pending.uid}`).update({
        role: 'admin',
        active: true,
        displayName: USERS.pending.displayName,
        updatedAt: serverTimestamp(),
      })
    );

    const opDb = authedDb(testEnv, USERS.operator);
    await assertFails(
      opDb.doc(`users/${USERS.operator.uid}`).update({
        role: 'master_admin',
        active: true,
        displayName: USERS.operator.displayName,
        updatedAt: serverTimestamp(),
      })
    );

    const adminDb = authedDb(testEnv, USERS.admin);
    await assertFails(
      adminDb.doc(`users/${USERS.admin.uid}`).update({
        role: 'master_admin',
        active: true,
        displayName: USERS.admin.displayName,
        updatedAt: serverTimestamp(),
      })
    );
  });

  it('Test 7: Material issue atomic stock deduction (anti-bypass, master validation, duplicate txId rejection)', async () => {
    const opDb = authedDb(testEnv, USERS.operator);

    // Valid atomic issue succeeds and deducts 15 BAG (100 -> 85)
    await assertSucceeds(
      runAtomicMaterialIssue(opDb, {
        txId: 'mi_dup_1',
        materialId: 'MAT_CEM_01',
        employeeId: 'emp_1',
        quantity: 15,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    const matSnap = await opDb.doc('materials/MAT_CEM_01').get();
    assert.equal(matSnap.data()!.currentStock, 85);

    // Duplicate transaction ID is rejected and stock stays at 85
    await assertFails(
      runAtomicMaterialIssue(opDb, {
        txId: 'mi_dup_1',
        materialId: 'MAT_CEM_01',
        employeeId: 'emp_1',
        quantity: 15,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );
    const matSnapAfter = await opDb.doc('materials/MAT_CEM_01').get();
    assert.equal(matSnapAfter.data()!.currentStock, 85);

    // Direct stock decrement without materialIssues/{lastTxId} fails
    await assertFails(
      opDb.doc('materials/MAT_CEM_01').update({
        currentStock: 70,
        lastTxId: 'mi_ghost_tx',
        updatedAt: serverTimestamp(),
      })
    );

    // Orphan issue document without updating materials/{id} fails
    await assertFails(
      opDb.doc('materialIssues/mi_orphan_1').set({
        transactionDate: '2026-02-01',
        employeeId: 'emp_1',
        employeeCode: 'EMP-001',
        employeeName: 'Ramesh Verma',
        department: 'Civil',
        materialId: 'MAT_CEM_01',
        materialCode: 'CEM-01',
        materialDescription: 'OPC Cement 53 Grade',
        uom: 'BAG',
        quantity: 10,
        balanceAfter: 75,
        remarks: 'Orphan issue',
        issuedByUid: USERS.operator.uid,
        issuedByEmail: USERS.operator.email,
        createdAt: serverTimestamp(),
      })
    );

    // Forged balanceAfter fails
    await assertFails(
      opDb.runTransaction(async (tx) => {
        tx.update(opDb.doc('materials/MAT_CEM_01'), {
          currentStock: 75,
          lastTxId: 'mi_forged_bal',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('materialIssues/mi_forged_bal'), {
          transactionDate: '2026-02-01',
          employeeId: 'emp_1',
          employeeCode: 'EMP-001',
          employeeName: 'Ramesh Verma',
          department: 'Civil',
          materialId: 'MAT_CEM_01',
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          quantity: 10,
          balanceAfter: 999,
          remarks: 'Forged balance',
          issuedByUid: USERS.operator.uid,
          issuedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Forged employeeCode mismatch vs master fails
    await assertFails(
      opDb.runTransaction(async (tx) => {
        tx.update(opDb.doc('materials/MAT_CEM_01'), {
          currentStock: 75,
          lastTxId: 'mi_forged_master',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('materialIssues/mi_forged_master'), {
          transactionDate: '2026-02-01',
          employeeId: 'emp_1',
          employeeCode: 'EMP-FAKE',
          employeeName: 'Ramesh Verma',
          department: 'Civil',
          materialId: 'MAT_CEM_01',
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          quantity: 10,
          balanceAfter: 75,
          remarks: 'Fake employee code',
          issuedByUid: USERS.operator.uid,
          issuedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Spoofed issuedByEmail != token.email fails
    await assertFails(
      runAtomicMaterialIssue(opDb, {
        txId: 'mi_spoof_email',
        materialId: 'MAT_CEM_01',
        employeeId: 'emp_1',
        quantity: 10,
        actorUid: USERS.operator.uid,
        actorEmail: MASTER_EMAIL,
      })
    );
  });

  it('Test 8: Diesel issue atomic stock deduction (anti-bypass, master validation, duplicate txId rejection)', async () => {
    const opDb = authedDb(testEnv, USERS.operator);

    // Valid atomic diesel issue succeeds and deducts 40 L (500 -> 460)
    await assertSucceeds(
      runAtomicDieselIssue(opDb, {
        txId: 'di_dup_1',
        mappingId: 'eqv_1',
        quantity: 40,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    const ledgerSnap = await opDb.doc('dieselLedger/main').get();
    assert.equal(ledgerSnap.data()!.availableBalance, 460);

    // Duplicate diesel transaction ID fails and balance stays at 460
    await assertFails(
      runAtomicDieselIssue(opDb, {
        txId: 'di_dup_1',
        mappingId: 'eqv_1',
        quantity: 40,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );
    const ledgerSnapAfter = await opDb.doc('dieselLedger/main').get();
    assert.equal(ledgerSnapAfter.data()!.availableBalance, 460);

    // Direct dieselLedger decrement without dieselIssues/{lastTxId} fails
    await assertFails(
      opDb.doc('dieselLedger/main').update({
        totalIssued: 90,
        availableBalance: 410,
        lastTxId: 'di_ghost_1',
        updatedBy: USERS.operator.uid,
        updatedAt: serverTimestamp(),
      })
    );

    // Forged vehicleNumber mismatch against equipmentVehicles master fails
    await assertFails(
      opDb.runTransaction(async (tx) => {
        tx.update(opDb.doc('dieselLedger/main'), {
          totalIssued: 65,
          availableBalance: 435,
          lastTxId: 'di_forged_veh',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('dieselIssues/di_forged_veh'), {
          transactionDate: '2026-02-01',
          mappingId: 'eqv_1',
          equipmentNumber: 'EQ-101',
          vehicleNumber: 'FAKE-9999',
          quantity: 25,
          balanceAfter: 435,
          meterReading: '1250',
          remarks: 'Forged vehicle',
          issuedByUid: USERS.operator.uid,
          issuedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Spoofed issuedByEmail != token.email fails
    await assertFails(
      runAtomicDieselIssue(opDb, {
        txId: 'di_spoof_email',
        mappingId: 'eqv_1',
        quantity: 10,
        actorUid: USERS.operator.uid,
        actorEmail: MASTER_EMAIL,
      })
    );
  });

  it('Test 9: Negative stock prevention (Material issue, Diesel issue, and Admin adjustment below zero)', async () => {
    const opDb = authedDb(testEnv, USERS.operator);
    const adminDb = authedDb(testEnv, USERS.admin);

    await assertFails(
      runAtomicMaterialIssue(opDb, {
        txId: 'mi_neg_mat',
        materialId: 'MAT_CEM_01',
        employeeId: 'emp_1',
        quantity: 101,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    await assertFails(
      runAtomicDieselIssue(opDb, {
        txId: 'di_neg_diesel',
        mappingId: 'eqv_1',
        quantity: 501,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    await assertFails(
      adminDb.runTransaction(async (tx) => {
        tx.update(adminDb.doc('materials/MAT_CEM_01'), {
          currentStock: -5,
          lastTxId: 'mov_neg_admin',
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_neg_admin'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_CEM_01',
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'adjustment',
          quantityDelta: -105,
          previousStock: 100,
          newStock: -5,
          storageLocation: 'Yard-A',
          remarks: 'Negative stock test',
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Invalid stock movement math fails
    await assertFails(
      adminDb.runTransaction(async (tx) => {
        tx.update(adminDb.doc('materials/MAT_CEM_01'), {
          currentStock: 120,
          lastTxId: 'mov_bad_math',
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_bad_math'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_CEM_01',
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'addition',
          quantityDelta: 5,
          previousStock: 100,
          newStock: 120,
          storageLocation: 'Yard-A',
          remarks: 'Bad math check',
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );
  });

  it('Test 10: Historical transaction update/delete prevention and app workflow compatibility', async () => {
    const adminDb = authedDb(testEnv, USERS.admin);
    const opDb = authedDb(testEnv, USERS.operator);
    const masterDb = authedDb(testEnv, USERS.master);

    // Historical issue and movement records are immutable even for Master Admin
    await assertFails(masterDb.doc('materialIssues/mi_hist_1').update({ quantity: 99 }));
    await assertFails(masterDb.doc('materialIssues/mi_hist_1').delete());
    await assertFails(masterDb.doc('stockMovements/mov_hist_1').update({ quantityDelta: 999 }));
    await assertFails(masterDb.doc('stockMovements/mov_hist_1').delete());
    await assertFails(masterDb.doc('dieselIssues/di_hist_1').update({ quantity: 1 }));
    await assertFails(masterDb.doc('dieselIssues/di_hist_1').delete());
    await assertFails(masterDb.doc('dieselStockEntries/dse_init_1').update({ quantity: 999 }));
    await assertFails(masterDb.doc('dieselStockEntries/dse_init_1').delete());

    // Bounded query limits succeed while unbounded / over-limit queries fail
    await assertSucceeds(opDb.collection('materials').limit(2000).get());
    await assertSucceeds(adminDb.collection('users').limit(500).get());
    await assertSucceeds(opDb.collection('dieselLedger').limit(10).get());

    await assertFails(opDb.collection('materials').get());
    await assertFails(opDb.collection('materials').limit(2001).get());
    await assertFails(adminDb.collection('users').limit(501).get());
    await assertFails(opDb.collection('dieselLedger').limit(11).get());

    // Bulk master import batch compatibility
    const masterBatch = adminDb.batch();
    masterBatch.set(adminDb.doc('materials/MAT_AGG_20'), {
      materialCode: 'AGG-20',
      description: '20mm Aggregate',
      uom: 'MT',
      storageLocation: '',
      openingStock: 0,
      currentStock: 0,
      createdBy: USERS.admin.uid,
      createdAt: serverTimestamp(),
      updatedAt: serverTimestamp(),
    });
    masterBatch.update(adminDb.doc('materials/MAT_CEM_01'), {
      materialCode: 'CEM-01',
      description: 'OPC Cement 53G',
      uom: 'BAG',
      unitRate: 425,
      updatedAt: serverTimestamp(),
    });
    await assertSucceeds(masterBatch.commit());

    // Bulk opening stock atomic transaction compatibility
    await assertSucceeds(
      adminDb.runTransaction(async (tx) => {
        const ref = adminDb.doc('materials/MAT_AGG_20');
        const snap = await tx.get(ref);
        const live = snap.data()!;
        const prev = Number(live.currentStock);
        const next = 300;
        tx.update(ref, {
          uom: 'MT',
          storageLocation: 'Crusher-Bin',
          openingStock: next,
          currentStock: next,
          lastTxId: 'mov_bulk_1',
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_bulk_1'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_AGG_20',
          materialCode: live.materialCode,
          materialDescription: live.description,
          uom: 'MT',
          movementType: 'opening',
          quantityDelta: next - prev,
          previousStock: prev,
          newStock: next,
          storageLocation: 'Crusher-Bin',
          remarks: 'Bulk opening stock upload',
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Backup restore compatibility for partially-issued material
    await assertSucceeds(
      adminDb.runTransaction(async (tx) => {
        tx.set(adminDb.doc('materials/MAT_RESTORE_PARTIAL'), {
          materialCode: 'REST-1',
          description: 'Restored Partial Stock',
          uom: 'NOS',
          storageLocation: 'Store-2',
          openingStock: 100,
          currentStock: 60,
          lastTxId: 'mov_restore_1',
          createdBy: USERS.admin.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_restore_1'), {
          transactionDate: '2026-02-01',
          materialId: 'MAT_RESTORE_PARTIAL',
          materialCode: 'REST-1',
          materialDescription: 'Restored Partial Stock',
          uom: 'NOS',
          movementType: 'opening',
          quantityDelta: 60,
          previousStock: 0,
          newStock: 60,
          storageLocation: 'Store-2',
          remarks: 'Restored from JSON backup',
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Employee index atomic key swap
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        tx.delete(opDb.doc('employeeIndex/EMP_001'));
        tx.set(opDb.doc('employeeIndex/EMP_001A'), {
          mappingId: 'emp_1',
          code: 'EMP-001A',
          updatedAt: serverTimestamp(),
        });
        tx.update(opDb.doc('employees/emp_1'), {
          employeeCode: 'EMP-001A',
          employeeKey: 'EMP_001A',
          employeeName: 'Ramesh Verma',
          department: 'Mechanical',
          updatedAt: serverTimestamp(),
        });
      })
    );

    // Negative signed diesel adjustment
    await assertSucceeds(
      adminDb.runTransaction(async (tx) => {
        const ledgerRef = adminDb.doc('dieselLedger/main');
        const snap = await tx.get(ledgerRef);
        const cur = snap.data()!;
        const nextBal = Number(cur.availableBalance) - 25;
        tx.update(ledgerRef, {
          openingStock: cur.openingStock,
          totalAdded: cur.totalAdded,
          totalIssued: cur.totalIssued,
          availableBalance: nextBal,
          lastTxId: 'dse_adj_neg',
          updatedBy: USERS.admin.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('dieselStockEntries/dse_adj_neg'), {
          transactionDate: '2026-02-01',
          entryType: 'adjustment',
          quantity: -25,
          balanceAfter: nextBal,
          supplierOrRef: 'Calibration-Loss',
          remarks: 'Tank dip reconciliation',
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );
  });
});
