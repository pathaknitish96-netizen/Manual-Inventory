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
  admin2: { uid: 'uid_admin2', email: 'admin2@site.example', displayName: 'Scoped Admin' },
  operator: { uid: 'uid_operator', email: 'operator@site.example', displayName: 'Store Operator 1' },
  operator2: { uid: 'uid_operator2', email: 'operator2@site.example', displayName: 'Store Operator 2' },
  viewer: { uid: 'uid_viewer', email: 'viewer@site.example', displayName: 'Project Viewer' },
  viewerScoped: { uid: 'uid_viewer_scoped', email: 'viewer2@site.example', displayName: 'Scoped Viewer' },
  pending: { uid: 'uid_pending', email: 'pathaknitish70@gmail.com', displayName: 'Pending Staff' },
  rejected: { uid: 'uid_rejected', email: 'rejected@site.example', displayName: 'Rejected Staff' },
  inactive: { uid: 'uid_inactive', email: 'inactive@site.example', displayName: 'Inactive Staff' },
} as const;

const OP1_MAT_ID = `${USERS.operator.uid}__MAT_CEM_01`;
const OP2_MAT_ID = `${USERS.operator2.uid}__MAT_CEM_01`;
const ADMIN_MAT_ID = `${USERS.admin.uid}__MAT_CEM_01`;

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
      // User Profiles
      db.doc(`users/${USERS.master.uid}`).set({
        uid: USERS.master.uid,
        email: USERS.master.email,
        displayName: USERS.master.displayName,
        role: 'master_admin',
        active: true,
        status: 'approved',
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.admin.uid}`).set({
        uid: USERS.admin.uid,
        email: USERS.admin.email,
        displayName: USERS.admin.displayName,
        role: 'admin',
        active: true,
        status: 'approved',
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.admin2.uid}`).set({
        uid: USERS.admin2.uid,
        email: USERS.admin2.email,
        displayName: USERS.admin2.displayName,
        role: 'admin',
        active: true,
        status: 'approved',
        allowedOwnerUids: [USERS.operator.uid],
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.operator.uid}`).set({
        uid: USERS.operator.uid,
        email: USERS.operator.email,
        displayName: USERS.operator.displayName,
        role: 'operator',
        active: true,
        status: 'approved',
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.operator2.uid}`).set({
        uid: USERS.operator2.uid,
        email: USERS.operator2.email,
        displayName: USERS.operator2.displayName,
        role: 'operator',
        active: true,
        status: 'approved',
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.viewer.uid}`).set({
        uid: USERS.viewer.uid,
        email: USERS.viewer.email,
        displayName: USERS.viewer.displayName,
        role: 'viewer',
        active: true,
        status: 'approved',
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.viewerScoped.uid}`).set({
        uid: USERS.viewerScoped.uid,
        email: USERS.viewerScoped.email,
        displayName: USERS.viewerScoped.displayName,
        role: 'viewer',
        active: true,
        status: 'approved',
        allowedOwnerUids: [USERS.operator.uid],
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.pending.uid}`).set({
        uid: USERS.pending.uid,
        email: USERS.pending.email,
        displayName: USERS.pending.displayName,
        role: 'pending',
        active: false,
        status: 'pending',
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.rejected.uid}`).set({
        uid: USERS.rejected.uid,
        email: USERS.rejected.email,
        displayName: USERS.rejected.displayName,
        role: 'pending',
        active: false,
        status: 'rejected',
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`users/${USERS.inactive.uid}`).set({
        uid: USERS.inactive.uid,
        email: USERS.inactive.email,
        displayName: USERS.inactive.displayName,
        role: 'operator',
        active: false,
        status: 'inactive',
        createdAt: now,
        updatedAt: now,
      }),

      // Operator 1 Scoped Inventory
      db.doc('employees/emp_op1').set({
        employeeCode: 'EMP-001',
        employeeKey: 'EMP_001',
        employeeName: 'Ramesh Verma',
        department: 'Civil',
        ownerUid: USERS.operator.uid,
        createdBy: USERS.operator.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`employeeIndex/${USERS.operator.uid}__EMP_001`).set({
        mappingId: 'emp_op1',
        code: 'EMP-001',
        ownerUid: USERS.operator.uid,
        updatedAt: now,
      }),
      db.doc(`materials/${OP1_MAT_ID}`).set({
        materialCode: 'CEM-01',
        description: 'OPC Cement 53 Grade',
        uom: 'BAG',
        storageLocation: 'Yard-A',
        unitRate: 420,
        openingStock: 100,
        currentStock: 100,
        lastTxId: 'mov_op1_hist_1',
        ownerUid: USERS.operator.uid,
        createdBy: USERS.operator.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('stockMovements/mov_op1_hist_1').set({
        transactionDate: '2026-01-10',
        materialId: OP1_MAT_ID,
        materialCode: 'CEM-01',
        materialDescription: 'OPC Cement 53 Grade',
        uom: 'BAG',
        movementType: 'opening',
        quantityDelta: 100,
        previousStock: 0,
        newStock: 100,
        storageLocation: 'Yard-A',
        remarks: 'Initial opening stock',
        ownerUid: USERS.operator.uid,
        performedByUid: USERS.operator.uid,
        performedByEmail: USERS.operator.email,
        createdAt: now,
      }),
      db.doc('materialIssues/mi_op1_hist_1').set({
        transactionDate: '2026-01-11',
        employeeId: 'emp_op1',
        employeeCode: 'EMP-001',
        employeeName: 'Ramesh Verma',
        department: 'Civil',
        materialId: OP1_MAT_ID,
        materialCode: 'CEM-01',
        materialDescription: 'OPC Cement 53 Grade',
        uom: 'BAG',
        quantity: 10,
        balanceAfter: 100,
        remarks: 'Historical record',
        ownerUid: USERS.operator.uid,
        issuedByUid: USERS.operator.uid,
        issuedByEmail: USERS.operator.email,
        createdAt: now,
      }),
      db.doc('equipmentVehicles/eqv_op1').set({
        equipmentNumber: 'EQ-101',
        vehicleNumber: 'MH-12-AB-1001',
        equipmentKey: 'EQ_101',
        vehicleKey: 'MH_12_AB_1001',
        description: 'Excavator CAT 320',
        ownerUid: USERS.operator.uid,
        createdBy: USERS.operator.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`equipmentIndex/${USERS.operator.uid}__EQ_101`).set({
        mappingId: 'eqv_op1',
        code: 'EQ-101',
        ownerUid: USERS.operator.uid,
        updatedAt: now,
      }),
      db.doc(`vehicleIndex/${USERS.operator.uid}__MH_12_AB_1001`).set({
        mappingId: 'eqv_op1',
        code: 'MH-12-AB-1001',
        ownerUid: USERS.operator.uid,
        updatedAt: now,
      }),
      db.doc(`dieselLedger/${USERS.operator.uid}`).set({
        openingStock: 500,
        totalAdded: 0,
        totalIssued: 0,
        availableBalance: 500,
        lastTxId: 'dse_op1_init_1',
        ownerUid: USERS.operator.uid,
        updatedBy: USERS.operator.uid,
        updatedAt: now,
      }),
      db.doc('dieselStockEntries/dse_op1_init_1').set({
        transactionDate: '2026-01-10',
        entryType: 'opening',
        quantity: 500,
        balanceAfter: 500,
        supplierOrRef: 'IOCL-01',
        remarks: 'Initial tank stock',
        ownerUid: USERS.operator.uid,
        performedByUid: USERS.operator.uid,
        performedByEmail: USERS.operator.email,
        createdAt: now,
      }),
      db.doc('dieselIssues/di_op1_hist_1').set({
        transactionDate: '2026-01-11',
        mappingId: 'eqv_op1',
        equipmentNumber: 'EQ-101',
        vehicleNumber: 'MH-12-AB-1001',
        quantity: 20,
        balanceAfter: 500,
        meterReading: '1240',
        remarks: 'Historical diesel issue',
        ownerUid: USERS.operator.uid,
        issuedByUid: USERS.operator.uid,
        issuedByEmail: USERS.operator.email,
        createdAt: now,
      }),

      // Operator 2 Scoped Inventory (same business codes in isolated UID namespace)
      db.doc('employees/emp_op2').set({
        employeeCode: 'EMP-001',
        employeeKey: 'EMP_001',
        employeeName: 'Vikram Singh',
        department: 'Mechanical',
        ownerUid: USERS.operator2.uid,
        createdBy: USERS.operator2.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`employeeIndex/${USERS.operator2.uid}__EMP_001`).set({
        mappingId: 'emp_op2',
        code: 'EMP-001',
        ownerUid: USERS.operator2.uid,
        updatedAt: now,
      }),
      db.doc(`materials/${OP2_MAT_ID}`).set({
        materialCode: 'CEM-01',
        description: 'OPC Cement 53 Grade (Op2)',
        uom: 'BAG',
        storageLocation: 'Yard-Op2',
        unitRate: 415,
        openingStock: 75,
        currentStock: 75,
        lastTxId: 'mov_op2_init',
        ownerUid: USERS.operator2.uid,
        createdBy: USERS.operator2.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`dieselLedger/${USERS.operator2.uid}`).set({
        openingStock: 300,
        totalAdded: 0,
        totalIssued: 0,
        availableBalance: 300,
        lastTxId: 'dse_op2_init',
        ownerUid: USERS.operator2.uid,
        updatedBy: USERS.operator2.uid,
        updatedAt: now,
      }),

      // Admin's Own Scoped Inventory
      db.doc(`materials/${ADMIN_MAT_ID}`).set({
        materialCode: 'CEM-01',
        description: 'OPC Cement 53 Grade (Admin Own)',
        uom: 'BAG',
        storageLocation: 'Yard-Admin',
        unitRate: 420,
        openingStock: 100,
        currentStock: 100,
        lastTxId: 'mov_adm_init',
        ownerUid: USERS.admin.uid,
        createdBy: USERS.admin.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc(`dieselLedger/${USERS.admin.uid}`).set({
        openingStock: 400,
        totalAdded: 0,
        totalIssued: 0,
        availableBalance: 400,
        lastTxId: 'dse_adm_init',
        ownerUid: USERS.admin.uid,
        updatedBy: USERS.admin.uid,
        updatedAt: now,
      }),

      // Viewer's Own Scoped Record (readable only by Viewer / Master Admin)
      db.doc(`materials/${USERS.viewer.uid}__MAT_VIEW_OWN`).set({
        materialCode: 'VIEW-OWN',
        description: 'Viewer Own Scope Item',
        uom: 'NOS',
        storageLocation: 'Yard-V',
        openingStock: 10,
        currentStock: 10,
        ownerUid: USERS.viewer.uid,
        createdBy: USERS.master.uid,
        createdAt: now,
        updatedAt: now,
      }),

      // Pre-Migration Legacy Documents (missing ownerUid + dieselLedger/main)
      db.doc('employees/emp_legacy').set({
        employeeCode: 'LEG-EMP-1',
        employeeKey: 'LEG_EMP_1',
        employeeName: 'Legacy Operator Staff',
        department: 'Store',
        createdBy: USERS.operator.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('materials/MAT_LEGACY_1').set({
        materialCode: 'LEG-01',
        description: 'Legacy Pre-Isolation Material',
        uom: 'NOS',
        storageLocation: 'Legacy-Yard',
        openingStock: 50,
        currentStock: 50,
        lastTxId: 'mov_legacy_1',
        createdBy: USERS.operator.uid,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('stockMovements/mov_legacy_1').set({
        transactionDate: '2026-01-05',
        materialId: 'MAT_LEGACY_1',
        materialCode: 'LEG-01',
        materialDescription: 'Legacy Pre-Isolation Material',
        uom: 'NOS',
        movementType: 'opening',
        quantityDelta: 50,
        previousStock: 0,
        newStock: 50,
        storageLocation: 'Legacy-Yard',
        remarks: 'Legacy stock upload',
        performedByUid: USERS.operator.uid,
        performedByEmail: USERS.operator.email,
        createdAt: now,
      }),
      db.doc('dieselLedger/main').set({
        openingStock: 250,
        totalAdded: 0,
        totalIssued: 0,
        availableBalance: 250,
        lastTxId: 'dse_legacy_1',
        updatedBy: USERS.master.uid,
        updatedAt: now,
      }),

      // Shared Import Templates (one published, one unpublished draft)
      db.doc('sharedImportTemplates/tpl_diesel_published').set({
        id: 'tpl_diesel_published',
        name: 'Standard Diesel Sheet',
        module: 'diesel',
        headerMode: 'row',
        headerRowIndex: 0,
        columns: [
          { colIndex: 0, headerText: 'Date', mappedTo: 'transactionDate' },
          { colIndex: 1, headerText: 'Equipment No', mappedTo: 'equipmentNumber' },
          { colIndex: 2, headerText: 'Qty (L)', mappedTo: 'quantity' },
        ],
        options: { dieselImportMode: 'issue', appendCustomToText: true },
        published: true,
        createdByUid: USERS.master.uid,
        createdByEmail: USERS.master.email,
        createdAt: now,
        updatedAt: now,
      }),
      db.doc('sharedImportTemplates/tpl_diesel_draft').set({
        id: 'tpl_diesel_draft',
        name: 'Draft Diesel Sheet',
        module: 'diesel',
        headerMode: 'row',
        headerRowIndex: 0,
        columns: [
          { colIndex: 0, headerText: 'Date', mappedTo: 'transactionDate' },
          { colIndex: 1, headerText: 'Qty (L)', mappedTo: 'quantity' },
        ],
        options: { dieselImportMode: 'addition' },
        published: false,
        createdByUid: USERS.master.uid,
        createdByEmail: USERS.master.email,
        createdAt: now,
        updatedAt: now,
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
    ownerUid: string;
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
      ownerUid: params.ownerUid,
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
    ownerUid: string;
    actorUid: string;
    actorEmail: string;
    transactionDate?: string;
    meterReading?: string;
    remarks?: string;
  }
): Promise<void> {
  const issueRef = db.doc(`dieselIssues/${params.txId}`);
  const mapRef = db.doc(`equipmentVehicles/${params.mappingId}`);
  const ledgerRef = db.doc(`dieselLedger/${params.ownerUid}`);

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
      ownerUid: params.ownerUid,
      issuedByUid: params.actorUid,
      issuedByEmail: params.actorEmail,
      createdAt: serverTimestamp(),
    });
  });
}

describe('Manual Inventory — Firestore Security Rules & UID Isolation Suite (14 Scenarios)', () => {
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

  it('Test 1: Master Admin unrestricted access (bootstrap, cross-operator inventory, manage users & scopes)', async () => {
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

    // Master Admin can read all operators' docs & legacy docs globally
    await assertSucceeds(masterDb.collection('materials').limit(2000).get());
    await assertSucceeds(masterDb.collection('employees').limit(2000).get());
    await assertSucceeds(masterDb.collection('dieselLedger').limit(50).get());
    await assertSucceeds(masterDb.doc('dieselLedger/main').get());
    await assertSucceeds(masterDb.doc('materials/MAT_LEGACY_1').get());

    // Master Admin creates material + opening movement for operator scope
    await assertSucceeds(
      masterDb.runTransaction(async (tx) => {
        const matId = `${USERS.master.uid}__MAT_STL_12`;
        tx.set(masterDb.doc(`materials/${matId}`), {
          materialCode: 'STL-12',
          description: 'TMT Rebar 12mm',
          uom: 'MT',
          storageLocation: 'Steel-Yard',
          openingStock: 40,
          currentStock: 40,
          lastTxId: 'mov_stl_open',
          ownerUid: USERS.master.uid,
          createdBy: USERS.master.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(masterDb.doc('stockMovements/mov_stl_open'), {
          transactionDate: '2026-02-01',
          materialId: matId,
          materialCode: 'STL-12',
          materialDescription: 'TMT Rebar 12mm',
          uom: 'MT',
          movementType: 'opening',
          quantityDelta: 40,
          previousStock: 0,
          newStock: 40,
          storageLocation: 'Steel-Yard',
          remarks: 'Initial steel stock',
          ownerUid: USERS.master.uid,
          performedByUid: USERS.master.uid,
          performedByEmail: USERS.master.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Master Admin can issue stock on operator's inventory without restriction
    await assertSucceeds(
      runAtomicMaterialIssue(masterDb, {
        txId: 'mi_master_1',
        materialId: OP1_MAT_ID,
        employeeId: 'emp_op1',
        quantity: 25,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.master.uid,
        actorEmail: USERS.master.email,
      })
    );

    await assertSucceeds(
      runAtomicDieselIssue(masterDb, {
        txId: 'di_master_1',
        mappingId: 'eqv_op1',
        quantity: 60,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.master.uid,
        actorEmail: USERS.master.email,
      })
    );

    // Master Admin user lifecycle management
    await assertSucceeds(
      masterDb.doc(`users/${USERS.pending.uid}`).update({
        role: 'admin',
        active: true,
        status: 'approved',
        displayName: 'Promoted Admin',
        allowedOwnerUids: [USERS.operator.uid],
        updatedAt: serverTimestamp(),
      })
    );
    await assertSucceeds(
      masterDb.doc(`users/${USERS.rejected.uid}`).update({
        role: 'viewer',
        active: false,
        status: 'rejected',
        displayName: USERS.rejected.displayName,
        updatedAt: serverTimestamp(),
      })
    );
    await assertSucceeds(
      masterDb.doc(`users/${USERS.inactive.uid}`).update({
        role: 'operator',
        active: true,
        status: 'approved',
        displayName: USERS.inactive.displayName,
        updatedAt: serverTimestamp(),
      })
    );
  });

  it('Test 2: Administrator permissions within own/assigned scope; block user approvals and Master Admin/peer modification', async () => {
    const adminDb = authedDb(testEnv, USERS.admin);

    await assertFails(adminDb.collection('users').limit(10).get());
    await assertFails(
      adminDb.doc(`users/${USERS.pending.uid}`).update({
        role: 'operator',
        active: true,
        status: 'approved',
        displayName: USERS.pending.displayName,
        updatedAt: serverTimestamp(),
      })
    );

    // Admin can manage & overwrite opening stock & adjust stock on own scope
    await assertSucceeds(
      adminDb.runTransaction(async (tx) => {
        const matRef = adminDb.doc(`materials/${ADMIN_MAT_ID}`);
        const snap = await tx.get(matRef);
        const prev = Number(snap.data()!.currentStock);
        const next = prev + 25;
        tx.update(matRef, {
          currentStock: next,
          lastTxId: 'mov_admin_add_1',
          storageLocation: 'Yard-Admin',
          uom: 'BAG',
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_admin_add_1'), {
          transactionDate: '2026-02-01',
          materialId: ADMIN_MAT_ID,
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade (Admin Own)',
          uom: 'BAG',
          movementType: 'addition',
          quantityDelta: 25,
          previousStock: prev,
          newStock: next,
          storageLocation: 'Yard-Admin',
          remarks: 'Admin receipt',
          ownerUid: USERS.admin.uid,
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    await assertSucceeds(
      adminDb.runTransaction(async (tx) => {
        const matRef = adminDb.doc(`materials/${ADMIN_MAT_ID}`);
        const snap = await tx.get(matRef);
        const prev = Number(snap.data()!.currentStock);
        const next = prev - 10;
        tx.update(matRef, {
          uom: 'BAG',
          storageLocation: 'Yard-Admin',
          openingStock: snap.data()!.openingStock,
          currentStock: next,
          lastTxId: 'mov_admin_adj_1',
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_admin_adj_1'), {
          transactionDate: '2026-02-01',
          materialId: ADMIN_MAT_ID,
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade (Admin Own)',
          uom: 'BAG',
          movementType: 'adjustment',
          quantityDelta: -10,
          previousStock: prev,
          newStock: next,
          storageLocation: 'Yard-Admin',
          remarks: 'Admin reconciliation',
          ownerUid: USERS.admin.uid,
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Admin cannot modify Master Admin or peer Admin or promote anyone
    await assertFails(
      adminDb.doc(`users/${USERS.master.uid}`).update({
        role: 'viewer',
        active: false,
        status: 'inactive',
        displayName: 'Hijacked',
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      adminDb.doc(`users/${USERS.admin2.uid}`).update({
        role: 'operator',
        active: false,
        status: 'inactive',
        displayName: USERS.admin2.displayName,
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      adminDb.doc(`users/${USERS.operator.uid}`).update({
        role: 'admin',
        active: true,
        status: 'approved',
        displayName: USERS.operator.displayName,
        updatedAt: serverTimestamp(),
      })
    );

    const masterDb = authedDb(testEnv, USERS.master);
    await assertFails(masterDb.doc(`users/${USERS.operator.uid}`).delete());
  });

  it('Test 3: Store Operator permissions in own UID scope (uploads, stock add, diesel, masters; block non-zero overwrite, negative adj, delete, users)', async () => {
    const opDb = authedDb(testEnv, USERS.operator);
    const brkId = `${USERS.operator.uid}__MAT_BRK_01`;
    const sandId = `${USERS.operator.uid}__MAT_SAND_01`;

    // Operator can create zero-stock & opening-stock material in own UID scope
    await assertSucceeds(
      opDb.doc(`materials/${brkId}`).set({
        materialCode: 'BRK-01',
        description: 'Clay Bricks',
        uom: 'NOS',
        storageLocation: 'Yard-B',
        openingStock: 0,
        currentStock: 0,
        ownerUid: USERS.operator.uid,
        createdBy: USERS.operator.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        tx.set(opDb.doc(`materials/${sandId}`), {
          materialCode: 'SAND-01',
          description: 'River Sand',
          uom: 'CUM',
          storageLocation: 'Yard-C',
          openingStock: 25,
          currentStock: 25,
          lastTxId: 'mov_op_new_open',
          ownerUid: USERS.operator.uid,
          createdBy: USERS.operator.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('stockMovements/mov_op_new_open'), {
          transactionDate: '2026-02-01',
          materialId: sandId,
          materialCode: 'SAND-01',
          materialDescription: 'River Sand',
          uom: 'CUM',
          movementType: 'opening',
          quantityDelta: 25,
          previousStock: 0,
          newStock: 25,
          storageLocation: 'Yard-C',
          remarks: 'Universal import initial opening stock',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Set initial opening stock on zero-stock material
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        tx.update(opDb.doc(`materials/${brkId}`), {
          uom: 'NOS',
          storageLocation: 'Yard-B',
          openingStock: 1000,
          currentStock: 1000,
          lastTxId: 'mov_op_zero_open',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('stockMovements/mov_op_zero_open'), {
          transactionDate: '2026-02-01',
          materialId: brkId,
          materialCode: 'BRK-01',
          materialDescription: 'Clay Bricks',
          uom: 'NOS',
          movementType: 'opening',
          quantityDelta: 1000,
          previousStock: 0,
          newStock: 1000,
          storageLocation: 'Yard-B',
          remarks: 'Initial opening import',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Add material stock
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        const matRef = opDb.doc(`materials/${OP1_MAT_ID}`);
        const snap = await tx.get(matRef);
        const prev = Number(snap.data()!.currentStock);
        const next = prev + 50;
        tx.update(matRef, {
          uom: 'BAG',
          storageLocation: 'Yard-A',
          openingStock: snap.data()!.openingStock,
          currentStock: next,
          lastTxId: 'mov_op_add_1',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('stockMovements/mov_op_add_1'), {
          transactionDate: '2026-02-01',
          materialId: OP1_MAT_ID,
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'addition',
          quantityDelta: 50,
          previousStock: prev,
          newStock: next,
          storageLocation: 'Yard-A',
          remarks: 'Operator stock receipt upload',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Add diesel stock & negative diesel adjustment (remaining >= 0) on own dieselLedger/{uid}
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        const ledgerRef = opDb.doc(`dieselLedger/${USERS.operator.uid}`);
        const snap = await tx.get(ledgerRef);
        const cur = snap.data()!;
        const nextBal = Number(cur.availableBalance) + 100;
        tx.update(ledgerRef, {
          openingStock: cur.openingStock,
          totalAdded: Number(cur.totalAdded) + 100,
          totalIssued: cur.totalIssued,
          availableBalance: nextBal,
          lastTxId: 'dse_op_add_1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('dieselStockEntries/dse_op_add_1'), {
          transactionDate: '2026-02-01',
          entryType: 'addition',
          quantity: 100,
          balanceAfter: nextBal,
          supplierOrRef: 'IOCL-Tanker-2',
          remarks: 'Operator diesel template upload',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // Scoped Employee & Equipment-Vehicle creation + index update
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        tx.set(opDb.doc(`employeeIndex/${USERS.operator.uid}__EMP_002`), {
          mappingId: 'emp_op1_2',
          code: 'EMP-002',
          ownerUid: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('employees/emp_op1_2'), {
          employeeCode: 'EMP-002',
          employeeKey: 'EMP_002',
          employeeName: 'Suresh Nair',
          department: 'Electrical',
          ownerUid: USERS.operator.uid,
          createdBy: USERS.operator.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      })
    );
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        tx.set(opDb.doc(`equipmentIndex/${USERS.operator.uid}__EQ_102`), {
          mappingId: 'eqv_op1_2',
          code: 'EQ-102',
          ownerUid: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc(`vehicleIndex/${USERS.operator.uid}__MH_12_CD_2002`), {
          mappingId: 'eqv_op1_2',
          code: 'MH-12-CD-2002',
          ownerUid: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('equipmentVehicles/eqv_op1_2'), {
          equipmentNumber: 'EQ-102',
          vehicleNumber: 'MH-12-CD-2002',
          equipmentKey: 'EQ_102',
          vehicleKey: 'MH_12_CD_2002',
          description: 'Transit Mixer',
          ownerUid: USERS.operator.uid,
          createdBy: USERS.operator.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        });
      })
    );
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        tx.delete(opDb.doc(`vehicleIndex/${USERS.operator.uid}__MH_12_CD_2002`));
        tx.set(opDb.doc(`vehicleIndex/${USERS.operator.uid}__MH_12_CD_2009`), {
          mappingId: 'eqv_op1_2',
          code: 'MH-12-CD-2009',
          ownerUid: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.update(opDb.doc('equipmentVehicles/eqv_op1_2'), {
          equipmentNumber: 'EQ-102',
          vehicleNumber: 'MH-12-CD-2009',
          equipmentKey: 'EQ_102',
          vehicleKey: 'MH_12_CD_2009',
          description: 'Transit Mixer 6CUM',
          updatedAt: serverTimestamp(),
        });
      })
    );

    // Operator CANNOT rename materialCode, overwrite non-zero openingStock, perform negative material adj, delete masters, or manage users
    await assertFails(
      opDb.doc(`materials/${OP1_MAT_ID}`).update({
        materialCode: 'CEM-RENAMED',
        description: 'OPC Cement 53 Grade',
        uom: 'BAG',
        storageLocation: 'Yard-A',
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      opDb.runTransaction(async (tx) => {
        const matRef = opDb.doc(`materials/${OP1_MAT_ID}`);
        const snap = await tx.get(matRef);
        const prev = Number(snap.data()!.currentStock);
        tx.update(matRef, {
          uom: 'BAG',
          storageLocation: 'Yard-A',
          openingStock: 10,
          currentStock: 10,
          lastTxId: 'mov_op_overwrite_fail',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('stockMovements/mov_op_overwrite_fail'), {
          transactionDate: '2026-02-01',
          materialId: OP1_MAT_ID,
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'opening',
          quantityDelta: 10 - prev,
          previousStock: prev,
          newStock: 10,
          storageLocation: 'Yard-A',
          remarks: 'Unauthorized overwrite',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );
    await assertFails(
      opDb.runTransaction(async (tx) => {
        const matRef = opDb.doc(`materials/${OP1_MAT_ID}`);
        const snap = await tx.get(matRef);
        const prev = Number(snap.data()!.currentStock);
        const next = prev - 5;
        tx.update(matRef, {
          uom: 'BAG',
          storageLocation: 'Yard-A',
          openingStock: snap.data()!.openingStock,
          currentStock: next,
          lastTxId: 'mov_op_neg_adj',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('stockMovements/mov_op_neg_adj'), {
          transactionDate: '2026-02-01',
          materialId: OP1_MAT_ID,
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          movementType: 'adjustment',
          quantityDelta: -5,
          previousStock: prev,
          newStock: next,
          storageLocation: 'Yard-A',
          remarks: 'Operator negative adj blocked',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );
    await assertFails(opDb.doc(`materials/${OP1_MAT_ID}`).delete());
    await assertFails(opDb.doc('employees/emp_op1').delete());
    await assertFails(authedDb(testEnv, USERS.operator2).doc('equipmentVehicles/eqv_op1').delete());
    await assertFails(opDb.collection('users').limit(10).get());
  });

  it('Test 4: View Only restrictions (own/assigned bounded reads allowed; global reads, creates, edits, deletes, and issues denied)', async () => {
    const viewerDb = authedDb(testEnv, USERS.viewer);

    await assertSucceeds(
      viewerDb.collection('materials').where('ownerUid', '==', USERS.viewer.uid).limit(50).get()
    );
    await assertSucceeds(viewerDb.doc(`materials/${USERS.viewer.uid}__MAT_VIEW_OWN`).get());

    // Viewer CANNOT read unscoped / other operator data unless assigned
    await assertFails(viewerDb.collection('materials').limit(50).get());
    await assertFails(viewerDb.doc(`materials/${OP1_MAT_ID}`).get());
    await assertFails(viewerDb.doc(`dieselLedger/${USERS.operator.uid}`).get());
    await assertFails(viewerDb.doc('dieselLedger/main').get());

    // Viewer CANNOT write even to own ownerUid
    await assertFails(
      viewerDb.doc(`materials/${USERS.viewer.uid}__MAT_VIEW_2`).set({
        materialCode: 'VIEW-2',
        description: 'Blocked',
        uom: 'NOS',
        storageLocation: '',
        openingStock: 0,
        currentStock: 0,
        ownerUid: USERS.viewer.uid,
        createdBy: USERS.viewer.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      viewerDb.doc(`materials/${USERS.viewer.uid}__MAT_VIEW_OWN`).update({
        description: 'Tampered',
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(viewerDb.doc(`materials/${USERS.viewer.uid}__MAT_VIEW_OWN`).delete());
    await assertFails(viewerDb.collection('users').limit(10).get());
  });

  it('Test 5: Unauthenticated, unverified, pending (pathaknitish70@gmail.com), rejected, and inactive user access denial', async () => {
    const unauthDb = testEnv.unauthenticatedContext().firestore();
    await assertFails(unauthDb.doc(`materials/${OP1_MAT_ID}`).get());
    await assertFails(unauthDb.collection('materials').limit(10).get());
    await assertFails(unauthDb.doc('dieselLedger/main').get());
    await assertFails(unauthDb.doc(`users/${USERS.master.uid}`).get());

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

    for (const deniedUser of [USERS.pending, USERS.rejected, USERS.inactive]) {
      const deniedDb = authedDb(testEnv, deniedUser);
      await assertSucceeds(deniedDb.doc(`users/${deniedUser.uid}`).get());
      await assertFails(deniedDb.collection('users').limit(10).get());
      await assertFails(deniedDb.doc(`materials/${OP1_MAT_ID}`).get());
      await assertFails(
        deniedDb.collection('materials').where('ownerUid', '==', deniedUser.uid).limit(20).get()
      );
      await assertFails(
        deniedDb.collection('employees').where('ownerUid', '==', deniedUser.uid).limit(20).get()
      );
      await assertFails(deniedDb.doc(`dieselLedger/${deniedUser.uid}`).get());
      await assertFails(deniedDb.doc('dieselLedger/main').get());
      await assertFails(
        deniedDb.collection('sharedImportTemplates').where('published', '==', true).limit(10).get()
      );

      await assertFails(
        deniedDb.doc(`materials/${deniedUser.uid}__MAT_DENIED`).set({
          materialCode: 'DEN-1',
          description: 'Denied Material',
          uom: 'NOS',
          storageLocation: 'Yard-X',
          openingStock: 0,
          currentStock: 0,
          ownerUid: deniedUser.uid,
          createdBy: deniedUser.uid,
          createdAt: serverTimestamp(),
          updatedAt: serverTimestamp(),
        })
      );
      await assertFails(
        runAtomicMaterialIssue(deniedDb, {
          txId: `mi_denied_${deniedUser.uid}`,
          materialId: OP1_MAT_ID,
          employeeId: 'emp_op1',
          quantity: 1,
          ownerUid: USERS.operator.uid,
          actorUid: deniedUser.uid,
          actorEmail: deniedUser.email,
        })
      );
    }
  });

  it('Test 6: Self-promotion, self-allowedOwnerUids tampering prevention, and safe activity heartbeat', async () => {
    const newVerifiedDb = authedDb(testEnv, { uid: 'uid_new', email: 'new@site.example' }, true);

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
        displayName: 'Scope Spoof',
        role: 'pending',
        active: false,
        allowedOwnerUids: [USERS.operator.uid],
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

    const pendingDb = authedDb(testEnv, USERS.pending);
    await assertSucceeds(
      pendingDb.doc(`users/${USERS.pending.uid}`).update({
        lastActiveAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      pendingDb.doc(`users/${USERS.pending.uid}`).update({
        displayName: 'Master Admin',
        lastActiveAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    const adminDb = authedDb(testEnv, USERS.admin);
    await assertFails(
      adminDb.doc(`users/${USERS.admin.uid}`).update({
        allowedOwnerUids: [USERS.operator.uid],
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      adminDb.doc(`users/${USERS.admin.uid}`).update({
        role: 'master_admin',
        updatedAt: serverTimestamp(),
      })
    );
  });

  it('Test 7: Material issue atomic stock deduction (anti-bypass, master validation, duplicate txId rejection)', async () => {
    const opDb = authedDb(testEnv, USERS.operator);

    await assertSucceeds(
      runAtomicMaterialIssue(opDb, {
        txId: 'mi_dup_1',
        materialId: OP1_MAT_ID,
        employeeId: 'emp_op1',
        quantity: 15,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    const matSnap = await opDb.doc(`materials/${OP1_MAT_ID}`).get();
    assert.equal(matSnap.data()!.currentStock, 85);

    // Duplicate transaction ID rejected
    await assertFails(
      runAtomicMaterialIssue(opDb, {
        txId: 'mi_dup_1',
        materialId: OP1_MAT_ID,
        employeeId: 'emp_op1',
        quantity: 15,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    // Direct stock decrement without materialIssues/{lastTxId} fails
    await assertFails(
      opDb.doc(`materials/${OP1_MAT_ID}`).update({
        currentStock: 70,
        lastTxId: 'mi_ghost_tx',
        updatedAt: serverTimestamp(),
      })
    );

    // Cross-owner material / employee spoofing fails
    await assertFails(
      opDb.runTransaction(async (tx) => {
        tx.update(opDb.doc(`materials/${OP1_MAT_ID}`), {
          currentStock: 75,
          lastTxId: 'mi_cross_emp',
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('materialIssues/mi_cross_emp'), {
          transactionDate: '2026-02-01',
          employeeId: 'emp_op2',
          employeeCode: 'EMP-001',
          employeeName: 'Vikram Singh',
          department: 'Mechanical',
          materialId: OP1_MAT_ID,
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade',
          uom: 'BAG',
          quantity: 10,
          balanceAfter: 75,
          remarks: 'Cross owner link',
          ownerUid: USERS.operator.uid,
          issuedByUid: USERS.operator.uid,
          issuedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );
  });

  it('Test 8: Diesel issue atomic stock deduction (anti-bypass, master validation, duplicate txId rejection)', async () => {
    const opDb = authedDb(testEnv, USERS.operator);

    await assertSucceeds(
      runAtomicDieselIssue(opDb, {
        txId: 'di_dup_1',
        mappingId: 'eqv_op1',
        quantity: 40,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    const ledgerSnap = await opDb.doc(`dieselLedger/${USERS.operator.uid}`).get();
    assert.equal(ledgerSnap.data()!.availableBalance, 460);

    await assertFails(
      runAtomicDieselIssue(opDb, {
        txId: 'di_dup_1',
        mappingId: 'eqv_op1',
        quantity: 40,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    await assertFails(
      opDb.doc(`dieselLedger/${USERS.operator.uid}`).update({
        totalIssued: 90,
        availableBalance: 410,
        lastTxId: 'di_ghost_1',
        updatedBy: USERS.operator.uid,
        updatedAt: serverTimestamp(),
      })
    );

    await assertFails(
      runAtomicDieselIssue(opDb, {
        txId: 'di_spoof_email',
        mappingId: 'eqv_op1',
        quantity: 10,
        ownerUid: USERS.operator.uid,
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
        materialId: OP1_MAT_ID,
        employeeId: 'emp_op1',
        quantity: 101,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    await assertFails(
      runAtomicDieselIssue(opDb, {
        txId: 'di_neg_diesel',
        mappingId: 'eqv_op1',
        quantity: 501,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.operator.uid,
        actorEmail: USERS.operator.email,
      })
    );

    await assertFails(
      adminDb.runTransaction(async (tx) => {
        tx.update(adminDb.doc(`materials/${ADMIN_MAT_ID}`), {
          currentStock: -5,
          lastTxId: 'mov_neg_admin',
          updatedAt: serverTimestamp(),
        });
        tx.set(adminDb.doc('stockMovements/mov_neg_admin'), {
          transactionDate: '2026-02-01',
          materialId: ADMIN_MAT_ID,
          materialCode: 'CEM-01',
          materialDescription: 'OPC Cement 53 Grade (Admin Own)',
          uom: 'BAG',
          movementType: 'adjustment',
          quantityDelta: -105,
          previousStock: 100,
          newStock: -5,
          storageLocation: 'Yard-Admin',
          remarks: 'Negative stock test',
          ownerUid: USERS.admin.uid,
          performedByUid: USERS.admin.uid,
          performedByEmail: USERS.admin.email,
          createdAt: serverTimestamp(),
        });
      })
    );
  });

  it('Test 10: Historical transaction immutability, bounded query limits, and negative diesel adjustment', async () => {
    const opDb = authedDb(testEnv, USERS.operator);
    const admin2Db = authedDb(testEnv, USERS.admin2);
    const masterDb = authedDb(testEnv, USERS.master);

    // Historical transaction updates remain immutable to ALL users including Master Admin
    await assertFails(masterDb.doc('materialIssues/mi_op1_hist_1').update({ quantity: 99 }));
    await assertFails(masterDb.doc('stockMovements/mov_op1_hist_1').update({ quantityDelta: 999 }));
    await assertFails(masterDb.doc('dieselIssues/di_op1_hist_1').update({ quantity: 1 }));
    await assertFails(masterDb.doc('dieselStockEntries/dse_op1_init_1').update({ quantity: 999 }));

    // Non-Master-Admin roles (Admin, Operator, Viewer) CANNOT delete transaction history or ledgers
    await assertFails(admin2Db.doc('materialIssues/mi_op1_hist_1').delete());
    await assertFails(admin2Db.doc('stockMovements/mov_op1_hist_1').delete());
    await assertFails(admin2Db.doc('dieselIssues/di_op1_hist_1').delete());
    await assertFails(admin2Db.doc('dieselStockEntries/dse_op1_init_1').delete());
    await assertFails(admin2Db.doc(`dieselLedger/${USERS.operator.uid}`).delete());
    await assertFails(opDb.doc('materialIssues/mi_op1_hist_1').delete());
    await assertFails(opDb.doc('stockMovements/mov_op1_hist_1').delete());
    await assertFails(opDb.doc('dieselIssues/di_op1_hist_1').delete());
    await assertFails(opDb.doc('dieselStockEntries/dse_op1_init_1').delete());
    await assertFails(opDb.doc(`dieselLedger/${USERS.operator.uid}`).delete());

    // Bounded query limits succeed; over-limit fails
    await assertSucceeds(
      opDb.collection('materials').where('ownerUid', '==', USERS.operator.uid).limit(2000).get()
    );
    await assertSucceeds(masterDb.collection('users').limit(500).get());
    await assertSucceeds(
      opDb.collection('dieselLedger').where('ownerUid', '==', USERS.operator.uid).limit(15).get()
    );

    await assertFails(
      opDb.collection('materials').where('ownerUid', '==', USERS.operator.uid).get()
    );
    await assertFails(
      opDb.collection('materials').where('ownerUid', '==', USERS.operator.uid).limit(2001).get()
    );
    await assertFails(masterDb.collection('users').limit(501).get());
    await assertFails(
      opDb.collection('dieselLedger').where('ownerUid', '==', USERS.operator.uid).limit(16).get()
    );

    // Valid negative signed diesel adjustment by operator within remaining balance
    await assertSucceeds(
      opDb.runTransaction(async (tx) => {
        const ledgerRef = opDb.doc(`dieselLedger/${USERS.operator.uid}`);
        const snap = await tx.get(ledgerRef);
        const cur = snap.data()!;
        const nextBal = Number(cur.availableBalance) - 25;
        tx.update(ledgerRef, {
          openingStock: cur.openingStock,
          totalAdded: cur.totalAdded,
          totalIssued: cur.totalIssued,
          availableBalance: nextBal,
          lastTxId: 'dse_adj_neg',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(opDb.doc('dieselStockEntries/dse_adj_neg'), {
          transactionDate: '2026-02-01',
          entryType: 'adjustment',
          quantity: -25,
          balanceAfter: nextBal,
          supplierOrRef: 'Calibration-Loss',
          remarks: 'Tank dip reconciliation',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );
  });

  it('Test 11: Multi-Operator strict UID isolation and identical code / Diesel tank non-collision', async () => {
    const op1Db = authedDb(testEnv, USERS.operator);
    const op2Db = authedDb(testEnv, USERS.operator2);

    // Each operator sees ONLY their own scoped queries
    const op1Mats = await assertSucceeds(
      op1Db.collection('materials').where('ownerUid', '==', USERS.operator.uid).limit(100).get()
    );
    assert.equal(op1Mats.size, 1);
    assert.equal(op1Mats.docs[0].id, OP1_MAT_ID);

    const op2Mats = await assertSucceeds(
      op2Db.collection('materials').where('ownerUid', '==', USERS.operator2.uid).limit(100).get()
    );
    assert.equal(op2Mats.size, 1);
    assert.equal(op2Mats.docs[0].id, OP2_MAT_ID);

    // Operator 1 CANNOT read, list, write, or issue Operator 2's inventory or legacy data
    await assertFails(op1Db.collection('materials').limit(100).get());
    await assertFails(
      op1Db.collection('materials').where('ownerUid', '==', USERS.operator2.uid).limit(100).get()
    );
    await assertFails(op1Db.doc(`materials/${OP2_MAT_ID}`).get());
    await assertFails(op1Db.doc('employees/emp_op2').get());
    await assertFails(op1Db.doc(`dieselLedger/${USERS.operator2.uid}`).get());
    await assertFails(op1Db.doc('dieselLedger/main').get());
    await assertFails(op1Db.doc('materials/MAT_LEGACY_1').get());
    await assertFails(op1Db.doc('employees/emp_legacy').get());

    // Operator 1 cannot spoof ownerUid as Operator 2 or Master Admin
    await assertFails(
      op1Db.doc(`materials/${USERS.operator2.uid}__MAT_SPOOF`).set({
        materialCode: 'SPOOF-1',
        description: 'Spoofed Owner',
        uom: 'NOS',
        storageLocation: '',
        openingStock: 0,
        currentStock: 0,
        ownerUid: USERS.operator2.uid,
        createdBy: USERS.operator.uid,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );

    // Both operators create the same Employee code (EMP-99) and Equipment-Vehicle in their own UID namespaces without collision
    for (const op of [USERS.operator, USERS.operator2]) {
      const db = authedDb(testEnv, op);
      await assertSucceeds(
        db.runTransaction(async (tx) => {
          tx.set(db.doc(`employeeIndex/${op.uid}__EMP_99`), {
            mappingId: `emp_99_${op.uid}`,
            code: 'EMP-99',
            ownerUid: op.uid,
            updatedAt: serverTimestamp(),
          });
          tx.set(db.doc(`employees/emp_99_${op.uid}`), {
            employeeCode: 'EMP-99',
            employeeKey: 'EMP_99',
            employeeName: `Same Code Staff (${op.uid})`,
            department: 'Civil',
            ownerUid: op.uid,
            createdBy: op.uid,
            createdAt: serverTimestamp(),
            updatedAt: serverTimestamp(),
          });
        })
      );
    }
  });

  it('Test 12: Admin & Viewer default-self isolation and Master Admin allowedOwnerUids scope enforcement', async () => {
    const adminDb = authedDb(testEnv, USERS.admin);
    const admin2Db = authedDb(testEnv, USERS.admin2);
    const viewerDb = authedDb(testEnv, USERS.viewer);
    const viewerScopedDb = authedDb(testEnv, USERS.viewerScoped);
    const masterDb = authedDb(testEnv, USERS.master);

    // Default Admin & Default Viewer have NO global access and cannot read Operator 1/2
    await assertFails(adminDb.collection('materials').limit(100).get());
    await assertFails(adminDb.doc(`materials/${OP1_MAT_ID}`).get());
    await assertFails(adminDb.doc(`dieselLedger/${USERS.operator.uid}`).get());
    await assertFails(adminDb.doc('dieselLedger/main').get());
    await assertFails(viewerDb.doc(`materials/${OP1_MAT_ID}`).get());

    // Admin2 (assigned [uid_operator]) CAN read/write Operator 1, CANNOT read/write Operator 2 or legacy
    await assertSucceeds(
      admin2Db
        .collection('materials')
        .where('ownerUid', 'in', [USERS.admin2.uid, USERS.operator.uid])
        .limit(100)
        .get()
    );
    await assertSucceeds(admin2Db.doc(`dieselLedger/${USERS.operator.uid}`).get());
    await assertSucceeds(
      runAtomicMaterialIssue(admin2Db, {
        txId: 'mi_admin2_scoped',
        materialId: OP1_MAT_ID,
        employeeId: 'emp_op1',
        quantity: 5,
        ownerUid: USERS.operator.uid,
        actorUid: USERS.admin2.uid,
        actorEmail: USERS.admin2.email,
      })
    );
    await assertFails(admin2Db.doc(`materials/${OP2_MAT_ID}`).get());
    await assertFails(admin2Db.doc('dieselLedger/main').get());

    // Scoped Viewer (assigned [uid_operator]) CAN read Operator 1, CANNOT read Operator 2, CANNOT write anywhere
    await assertSucceeds(
      viewerScopedDb
        .collection('materials')
        .where('ownerUid', 'in', [USERS.viewerScoped.uid, USERS.operator.uid])
        .limit(100)
        .get()
    );
    await assertSucceeds(viewerScopedDb.doc(`dieselLedger/${USERS.operator.uid}`).get());
    await assertFails(viewerScopedDb.doc(`materials/${OP2_MAT_ID}`).get());
    await assertFails(
      viewerScopedDb.doc(`materials/${OP1_MAT_ID}`).update({
        description: 'Viewer edit denied',
        updatedAt: serverTimestamp(),
      })
    );

    // Master Admin cannot assign allowedOwnerUids to Operator role, CAN update Admin scope
    await assertFails(
      masterDb.doc(`users/${USERS.operator.uid}`).update({
        role: 'operator',
        active: true,
        status: 'approved',
        displayName: USERS.operator.displayName,
        allowedOwnerUids: [USERS.operator2.uid],
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      masterDb.doc(`users/${USERS.admin.uid}`).update({
        role: 'admin',
        active: true,
        status: 'approved',
        displayName: USERS.admin.displayName,
        allowedOwnerUids: [USERS.operator.uid, 'bad/uid', USERS.operator2.uid],
        updatedAt: serverTimestamp(),
      })
    );
    await assertSucceeds(
      masterDb.doc(`users/${USERS.admin.uid}`).update({
        role: 'admin',
        active: true,
        status: 'approved',
        displayName: USERS.admin.displayName,
        allowedOwnerUids: [USERS.operator.uid],
        updatedAt: serverTimestamp(),
      })
    );
  });

  it('Test 13: Shared Diesel & Module Import Templates RBAC (Firestore cross-device sync)', async () => {
    const masterDb = authedDb(testEnv, USERS.master);
    const adminDb = authedDb(testEnv, USERS.admin);
    const opDb = authedDb(testEnv, USERS.operator);
    const viewerDb = authedDb(testEnv, USERS.viewerScoped);

    // Master Admin lists all (draft + published), creates, updates, deletes
    const allForMaster = await assertSucceeds(
      masterDb.collection('sharedImportTemplates').limit(100).get()
    );
    assert.equal(allForMaster.size, 2);

    await assertSucceeds(
      masterDb.doc('sharedImportTemplates/tpl_new_diesel').set({
        id: 'tpl_new_diesel',
        name: 'Site B Diesel Template',
        module: 'diesel',
        headerMode: 'row',
        headerRowIndex: 1,
        columns: [
          { colIndex: 0, headerText: 'Entry Date', mappedTo: 'transactionDate' },
          { colIndex: 2, headerText: 'Litres', mappedTo: 'quantity' },
        ],
        options: { dieselImportMode: 'auto', appendCustomToText: false },
        published: true,
        createdByUid: USERS.master.uid,
        createdByEmail: USERS.master.email,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertSucceeds(
      masterDb.doc('sharedImportTemplates/tpl_new_diesel').update({
        name: 'Site B Diesel Template v2',
        published: false,
        updatedAt: serverTimestamp(),
      })
    );
    await assertSucceeds(masterDb.doc('sharedImportTemplates/tpl_new_diesel').delete());

    // Operator & Admin can read ONLY published templates
    const opPublished = await assertSucceeds(
      opDb.collection('sharedImportTemplates').where('published', '==', true).limit(100).get()
    );
    assert.equal(opPublished.size, 1);
    assert.equal(opPublished.docs[0].id, 'tpl_diesel_published');

    await assertSucceeds(adminDb.doc('sharedImportTemplates/tpl_diesel_published').get());
    await assertFails(opDb.doc('sharedImportTemplates/tpl_diesel_draft').get());
    await assertFails(opDb.collection('sharedImportTemplates').limit(100).get());

    // Operator & Admin CANNOT create, edit, or delete shared templates
    await assertFails(
      adminDb.doc('sharedImportTemplates/tpl_admin_hack').set({
        id: 'tpl_admin_hack',
        name: 'Admin Created',
        module: 'diesel',
        headerMode: 'row',
        headerRowIndex: 0,
        columns: [{ colIndex: 0, headerText: 'Date', mappedTo: 'transactionDate' }],
        options: {},
        published: true,
        createdByUid: USERS.admin.uid,
        createdByEmail: USERS.admin.email,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(
      opDb.doc('sharedImportTemplates/tpl_diesel_published').update({
        name: 'Hijacked',
        updatedAt: serverTimestamp(),
      })
    );
    await assertFails(adminDb.doc('sharedImportTemplates/tpl_diesel_published').delete());

    // Viewer has ZERO access to sharedImportTemplates
    await assertFails(viewerDb.doc('sharedImportTemplates/tpl_diesel_published').get());
    await assertFails(
      viewerDb.collection('sharedImportTemplates').where('published', '==', true).limit(100).get()
    );
  });

  it('Test 14: Safe non-destructive one-time ownership migration & dieselLedger additive copy', async () => {
    const masterDb = authedDb(testEnv, USERS.master);
    const admin2Db = authedDb(testEnv, USERS.admin2);
    const opDb = authedDb(testEnv, USERS.operator);

    // Non-Master-Admin CANNOT perform one-time ownership stamp or dieselLedger migration copy
    await assertFails(
      admin2Db.doc('materials/MAT_LEGACY_1').update({ ownerUid: USERS.operator.uid })
    );
    await assertFails(
      opDb.doc('materials/MAT_LEGACY_1').update({ ownerUid: USERS.operator.uid })
    );

    // Master Admin CAN stamp ownerUid once without modifying balances/quantities/timestamps
    await assertSucceeds(
      masterDb.doc('materials/MAT_LEGACY_1').update({ ownerUid: USERS.operator.uid })
    );
    await assertSucceeds(
      masterDb.doc('stockMovements/mov_legacy_1').update({ ownerUid: USERS.operator.uid })
    );
    await assertSucceeds(
      masterDb.runTransaction(async (tx) => {
        tx.update(masterDb.doc('employees/emp_legacy'), { ownerUid: USERS.operator.uid });
        tx.set(masterDb.doc(`employeeIndex/${USERS.operator.uid}__LEG_EMP_1`), {
          mappingId: 'emp_legacy',
          code: 'LEG-EMP-1',
          ownerUid: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
      })
    );

    // Once stamped, Master Admin CANNOT overwrite ownerUid or mutate stock via migration path
    await assertFails(
      masterDb.doc('materials/MAT_LEGACY_1').update({ ownerUid: USERS.operator2.uid })
    );
    await assertFails(
      masterDb.doc(`materials/${OP1_MAT_ID}`).update({
        ownerUid: USERS.operator2.uid,
        currentStock: 999,
      })
    );

    // Safe additive dieselLedger/main -> dieselLedger/{uid_master} copy preserving exact fields
    const mainSnap = await masterDb.doc('dieselLedger/main').get();
    const mainData = mainSnap.data()!;
    await assertSucceeds(
      masterDb.doc(`dieselLedger/${USERS.master.uid}`).set({
        openingStock: mainData.openingStock,
        totalAdded: mainData.totalAdded,
        totalIssued: mainData.totalIssued,
        availableBalance: mainData.availableBalance,
        lastTxId: mainData.lastTxId,
        ownerUid: USERS.master.uid,
        updatedBy: mainData.updatedBy,
        updatedAt: mainData.updatedAt,
      })
    );

    // Legacy dieselLedger/main remains intact, and tampered migration copy fails
    const mainAfterSnap = await masterDb.doc('dieselLedger/main').get();
    assert.equal(mainAfterSnap.data()!.availableBalance, 250);

    await assertFails(
      masterDb.doc(`dieselLedger/${USERS.pending.uid}`).set({
        openingStock: 9999,
        totalAdded: mainData.totalAdded,
        totalIssued: mainData.totalIssued,
        availableBalance: 9999,
        lastTxId: mainData.lastTxId,
        ownerUid: USERS.pending.uid,
        updatedBy: mainData.updatedBy,
        updatedAt: mainData.updatedAt,
      })
    );
  });

  it('Test 15: Data Management — Master Admin-only operational cleanup deletes & user/template protection', async () => {
    const masterDb = authedDb(testEnv, USERS.master);
    const adminDb = authedDb(testEnv, USERS.admin);
    const opDb = authedDb(testEnv, USERS.operator);
    const viewerDb = authedDb(testEnv, USERS.viewerScoped);

    // Master Admin can delete verified demo/operational records in Delete Demo Data / Delete All Main Data
    await assertSucceeds(masterDb.doc('materialIssues/mi_op1_hist_1').delete());
    await assertSucceeds(masterDb.doc('stockMovements/mov_op1_hist_1').delete());
    await assertSucceeds(masterDb.doc('dieselIssues/di_op1_hist_1').delete());
    await assertSucceeds(masterDb.doc('dieselStockEntries/dse_op1_init_1').delete());
    await assertSucceeds(masterDb.doc(`dieselLedger/${USERS.operator.uid}`).delete());

    // Nobody (not even Master Admin) can delete user accounts/profiles
    await assertFails(masterDb.doc(`users/${USERS.operator.uid}`).delete());
    await assertFails(adminDb.doc(`users/${USERS.operator.uid}`).delete());
    await assertFails(opDb.doc(`users/${USERS.operator.uid}`).delete());
    await assertFails(viewerDb.doc(`users/${USERS.operator.uid}`).delete());
  });

  it('Test 16: Individual/Batch Material deletion RBAC preserves isolation and blocks Operators/Viewers', async () => {
    const masterDb = authedDb(testEnv, USERS.master);
    const adminDb = authedDb(testEnv, USERS.admin);
    const admin2Db = authedDb(testEnv, USERS.admin2);
    const opDb = authedDb(testEnv, USERS.operator);
    const viewerDb = authedDb(testEnv, USERS.viewerScoped);

    // Operator and Viewer cannot delete permanent Firestore materials
    await assertFails(opDb.doc(`materials/${OP1_MAT_ID}`).delete());
    await assertFails(viewerDb.doc(`materials/${OP1_MAT_ID}`).delete());

    // Out-of-scope Admin cannot delete another operator's material
    await assertFails(adminDb.doc(`materials/${OP1_MAT_ID}`).delete());

    // Scoped Admin2 CAN delete authorized operator material while legacy issue/movement history stays untouched
    await assertSucceeds(admin2Db.doc(`materials/${OP1_MAT_ID}`).delete());

    // Master Admin can delete any scoped or legacy material
    await assertSucceeds(masterDb.doc(`materials/${OP2_MAT_ID}`).delete());
    await assertSucceeds(masterDb.doc('materials/MAT_LEGACY_1').delete());
  });

  it('Test 17: Diesel Receipt & Issue Edit/Delete atomic ledger rules and Operator Equipment Master deletion', async () => {
    const op1Db = authedDb(testEnv, USERS.operator);
    const op2Db = authedDb(testEnv, USERS.operator2);
    const viewerDb = authedDb(testEnv, USERS.viewerScoped);

    const ledgerRef = op1Db.doc(`dieselLedger/${USERS.operator.uid}`);
    const rcRef = op1Db.doc('dieselStockEntries/dse_op1_rc1');

    // 1. Operator 1 records a Diesel Receipt (+300 L) with supplier & invoiceNumber
    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        const lSnap = await tx.get(ledgerRef);
        const l = lSnap.data()!;
        const nextBal = roundQty(l.availableBalance + 300);
        tx.update(ledgerRef, {
          openingStock: l.openingStock,
          totalAdded: roundQty(l.totalAdded + 300),
          totalIssued: l.totalIssued,
          availableBalance: nextBal,
          lastTxId: 'dse_op1_rc1',
          lastOp: 'create',
          lastTargetId: 'dse_op1_rc1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(rcRef, {
          transactionDate: '2026-03-10',
          entryType: 'addition',
          quantity: 300,
          balanceAfter: nextBal,
          supplierOrRef: 'IOCL · INV-300',
          supplier: 'IOCL',
          invoiceNumber: 'INV-300',
          remarks: 'Tanker delivery',
          ownerUid: USERS.operator.uid,
          performedByUid: USERS.operator.uid,
          performedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // 2. Operator 1 edits the Receipt (300 -> 450 L) atomically -> availableBalance = 950
    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        const lSnap = await tx.get(ledgerRef);
        const l = lSnap.data()!;
        const delta = 450 - 300;
        const nextBal = roundQty(l.availableBalance + delta);
        tx.update(ledgerRef, {
          openingStock: l.openingStock,
          totalAdded: roundQty(l.totalAdded + delta),
          availableBalance: nextBal,
          lastTxId: 'upd_rc1',
          lastOp: 'update',
          lastTargetId: 'dse_op1_rc1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.update(rcRef, {
          transactionDate: '2026-03-10',
          quantity: 450,
          balanceAfter: nextBal,
          supplierOrRef: 'IOCL · INV-300R',
          supplier: 'IOCL',
          invoiceNumber: 'INV-300R',
          remarks: 'Corrected tanker qty',
          updatedAt: serverTimestamp(),
          updatedByUid: USERS.operator.uid,
          updatedByEmail: USERS.operator.email,
        });
      })
    );

    // Standalone receipt edit without atomic ledger update MUST fail
    await assertFails(
      rcRef.update({
        quantity: 999,
        balanceAfter: 1499,
        updatedAt: serverTimestamp(),
        updatedByUid: USERS.operator.uid,
        updatedByEmail: USERS.operator.email,
      })
    );

    // 3. Operator 1 issues 150 L Diesel -> availableBalance = 800
    const diRef = op1Db.doc('dieselIssues/di_op1_tx1');
    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        const lSnap = await tx.get(ledgerRef);
        const l = lSnap.data()!;
        const nextBal = roundQty(l.availableBalance - 150);
        tx.update(ledgerRef, {
          totalIssued: roundQty(l.totalIssued + 150),
          availableBalance: nextBal,
          lastTxId: 'di_op1_tx1',
          lastOp: 'create',
          lastTargetId: 'di_op1_tx1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.set(diRef, {
          transactionDate: '2026-03-11',
          mappingId: 'eqv_op1',
          equipmentNumber: 'EQ-101',
          vehicleNumber: 'MH-12-AB-1001',
          quantity: 150,
          balanceAfter: nextBal,
          meterReading: '1300 HRS',
          remarks: 'Shift 1',
          ownerUid: USERS.operator.uid,
          issuedByUid: USERS.operator.uid,
          issuedByEmail: USERS.operator.email,
          createdAt: serverTimestamp(),
        });
      })
    );

    // 4. Operator 1 edits the Issue (150 -> 200 L) -> availableBalance = 750
    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        const lSnap = await tx.get(ledgerRef);
        const l = lSnap.data()!;
        const delta = 200 - 150;
        const nextBal = roundQty(l.availableBalance - delta);
        tx.update(ledgerRef, {
          totalIssued: roundQty(l.totalIssued + delta),
          availableBalance: nextBal,
          lastTxId: 'upd_di1',
          lastOp: 'update',
          lastTargetId: 'di_op1_tx1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.update(diRef, {
          transactionDate: '2026-03-11',
          mappingId: 'eqv_op1',
          equipmentNumber: 'EQ-101',
          vehicleNumber: 'MH-12-AB-1001',
          quantity: 200,
          balanceAfter: nextBal,
          meterReading: '1310 HRS',
          remarks: 'Shift 1 edited',
          updatedAt: serverTimestamp(),
          updatedByUid: USERS.operator.uid,
          updatedByEmail: USERS.operator.email,
        });
      })
    );

    // 5. Operator 1 deletes Equipment Mapping eqv_op1 atomically with its index docs
    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        tx.delete(op1Db.doc('equipmentVehicles/eqv_op1'));
        tx.delete(op1Db.doc(`equipmentIndex/${USERS.operator.uid}__EQ_101`));
        tx.delete(op1Db.doc(`vehicleIndex/${USERS.operator.uid}__MH_12_AB_1001`));
      })
    );

    // Historical issue can STILL be edited while preserving historical equipmentNumber/vehicleNumber
    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        const lSnap = await tx.get(ledgerRef);
        const l = lSnap.data()!;
        const delta = 100 - 200;
        const nextBal = roundQty(l.availableBalance - delta);
        tx.update(ledgerRef, {
          totalIssued: roundQty(l.totalIssued + delta),
          availableBalance: nextBal,
          lastTxId: 'upd_di2',
          lastOp: 'update',
          lastTargetId: 'di_op1_tx1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.update(diRef, {
          transactionDate: '2026-03-11',
          mappingId: 'eqv_op1',
          equipmentNumber: 'EQ-101',
          vehicleNumber: 'MH-12-AB-1001',
          quantity: 100,
          balanceAfter: nextBal,
          meterReading: '1315 HRS',
          remarks: 'Edited after master deletion',
          updatedAt: serverTimestamp(),
          updatedByUid: USERS.operator.uid,
          updatedByEmail: USERS.operator.email,
        });
      })
    );

    // 6. Operator 2 & Viewer CANNOT edit/delete Operator 1 diesel records
    await assertFails(op2Db.doc('dieselStockEntries/dse_op1_rc1').delete());
    await assertFails(viewerDb.doc('dieselIssues/di_op1_tx1').delete());

    // 7. Operator 1 deletes issue (+100 -> 950 L) and deletes receipt (-450 -> 500 L)
    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        const lSnap = await tx.get(ledgerRef);
        const l = lSnap.data()!;
        tx.update(ledgerRef, {
          totalIssued: roundQty(l.totalIssued - 100),
          availableBalance: roundQty(l.availableBalance + 100),
          lastTxId: 'del_di1',
          lastOp: 'delete',
          lastTargetId: 'di_op1_tx1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.delete(diRef);
      })
    );

    await assertSucceeds(
      op1Db.runTransaction(async (tx) => {
        const lSnap = await tx.get(ledgerRef);
        const l = lSnap.data()!;
        tx.update(ledgerRef, {
          openingStock: l.openingStock,
          totalAdded: roundQty(l.totalAdded - 450),
          availableBalance: roundQty(l.availableBalance - 450),
          lastTxId: 'del_rc1',
          lastOp: 'delete',
          lastTargetId: 'dse_op1_rc1',
          updatedBy: USERS.operator.uid,
          updatedAt: serverTimestamp(),
        });
        tx.delete(rcRef);
      })
    );

    const finalLedgerSnap = await ledgerRef.get();
    assert.equal(finalLedgerSnap.data()!.availableBalance, 500);
    assert.equal(finalLedgerSnap.data()!.totalIssued, 0);
    assert.equal(finalLedgerSnap.data()!.totalAdded, 0);
  });
});
