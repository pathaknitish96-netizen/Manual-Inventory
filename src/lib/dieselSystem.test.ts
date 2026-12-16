/// <reference types="node" />
import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import ExcelJS from 'exceljs';
import {
  buildEquipmentMasterWorkbook,
  buildIssueDataWorkbook,
  buildReceiptDataWorkbook,
  buildThreeSheetTemplateWorkbook,
  buildUpdatedDieselWorkbook,
  inspectAndParseDieselWorkbook,
  parseEquipmentExcelFile,
} from './dieselWorkbookProcessor';
import {
  calculateDieselBalanceFormula,
  deleteCreditNoteInMemory,
  deleteDieselIssueInMemory,
  deleteDieselStockInMemory,
  issueDieselInMemory,
  recordDieselStockInMemory,
  updateCreditNoteEffectInMemory,
  updateCreditNoteInMemory,
  updateDieselIssueInMemory,
  updateDieselStockInMemory,
  upsertMappingsInMemory,
} from './temporaryInventory';
import type { EquipmentVehicleMapping } from '../types/inventory';

const ACTOR = { uid: 'uid_op_test', email: 'operator@site.example' };

async function makeThreeSheetSampleWorkbook(): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();

  // 1. RECEIPT with title rows above header (header on row 4)
  const rSheet = wb.addWorksheet('RECEIPT');
  rSheet.getCell('A1').value = 'SITE DIESEL RECEIPT REGISTER';
  rSheet.getRow(4).values = [
    null,
    'Receipt Date',
    'Invoice No',
    'Supplier',
    'Description',
    'Diesel Quantity',
    'Remarks',
  ];
  rSheet.getRow(5).values = [
    null,
    '2026-03-01',
    'OPEN-MAR',
    'Tank Opening',
    'Opening Balance',
    1000,
    'Opening tank dip',
  ];
  rSheet.getRow(6).values = [
    null,
    '2026-03-05',
    'INV-1001',
    'IndianOil Corp',
    'Receipt',
    2500,
    'Tanker 1',
  ];
  rSheet.getRow(7).values = [
    null,
    'TOTAL',
    null,
    null,
    null,
    { formula: 'SUM(F5:F6)', result: 3500 },
    null,
  ];

  // 2. ISSUE with combined "Equipment No/Vehicle No" column + summary row
  const iSheet = wb.addWorksheet('ISSUE');
  iSheet.getRow(1).values = [
    null,
    'Issue Date',
    'Equipment No/Vehicle No',
    'Issued Qty',
    'HMR / KM',
    'Remarks',
  ];
  iSheet.getRow(2).values = [
    null,
    '2026-03-06',
    'KPTL/DW102',
    150,
    '4120 HRS',
    'Excavation',
  ];
  iSheet.getRow(3).values = [
    null,
    '2026-03-07',
    'EQ-200 ↔ KA-01-TR-2000',
    200,
    '85000 KM',
    'Haulage',
  ];
  iSheet.getRow(4).values = [
    null,
    'Total Consumption',
    null,
    { formula: 'SUM(D2:D3)', result: 350 },
    null,
    null,
  ];

  // 3. CREDIT NOTE linked to INV-1001 with negative deduction formula
  const cSheet = wb.addWorksheet('CREDIT NOTE');
  cSheet.getRow(1).values = [
    null,
    'Credit Note Date',
    'CN Number',
    'Invoice Number',
    'Supplier',
    'Adjustment Type',
    'Quantity',
    'Amount',
    'Remarks',
  ];
  cSheet.getRow(2).values = [
    null,
    '2026-03-08',
    'CN-MAR-01',
    'INV-1001',
    'IndianOil Corp',
    'Shortage Deduction',
    { formula: '-50', result: -50 },
    4500,
    'Shortage claim on INV-1001',
  ];

  return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
}

describe('Diesel Workbook Processor & Reconciliation Suite', () => {
  it('parses 3-sheet workbook, non-row-1 headers, combined Eq/Veh without inventing vehicle, and matches Credit Note', async () => {
    const buf = await makeThreeSheetSampleWorkbook();
    const parsed = await inspectAndParseDieselWorkbook(buf, 'Diesel_Mar.xlsx', ACTOR, []);

    assert.equal(parsed.session.sheets.receipt.found, true);
    assert.equal(parsed.session.sheets.receipt.headerRowNumber, 4);
    assert.equal(parsed.receipts.length, 2);
    assert.equal(parsed.receipts[0].entryType, 'opening');
    assert.equal(parsed.receipts[0].quantity, 1000);
    assert.equal(parsed.receipts[1].invoiceNumber, 'INV-1001');

    // Summary row must be ignored, only 2 issue rows parsed
    assert.equal(parsed.issues.length, 2);
    assert.equal(parsed.issues[0].equipmentNumber, 'KPTL/DW102');
    assert.equal(parsed.issues[0].vehicleNumber, ''); // never invented
    assert.equal(parsed.issues[1].equipmentNumber, 'EQ-200');
    assert.equal(parsed.issues[1].vehicleNumber, 'KA-01-TR-2000');

    // Credit Note linked to INV-1001 without double-counting receipt
    assert.equal(parsed.creditNotes.length, 1);
    assert.equal(parsed.creditNotes[0].matchStatus, 'matched');
    assert.equal(parsed.creditNotes[0].effect, 'deduction');
    assert.equal(parsed.creditNotes[0].signedQuantity, -50);

    // Balance formula: Opening(1000) + Receipts(2500) + CN(-50) - Issues(350) = 3100
    assert.equal(parsed.session.openingBalance, 1000);
    assert.equal(parsed.session.totalReceipts, 2500);
    assert.equal(parsed.session.creditNoteAdjustment, -50);
    assert.equal(parsed.session.totalIssues, 350);
    assert.equal(parsed.session.closingBalance, 3100);
  });

  it('flags missing worksheets/columns explicitly and defaults ambiguous positive Credit Notes to 0 L until verified', async () => {
    const wb = new ExcelJS.Workbook();
    const cn = wb.addWorksheet('CREDIT NOTE');
    cn.getRow(1).values = ['Date', 'CN No', 'Reference', 'Quantity', 'Amount'];
    cn.getRow(2).values = ['2026-03-10', 'CN-99', 'INV-MISSING', 40, 3600];
    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;

    const parsed = await inspectAndParseDieselWorkbook(buf, 'Partial.xlsx', ACTOR, []);
    assert.equal(parsed.session.sheets.receipt.found, false);
    assert.equal(parsed.session.sheets.issue.found, false);
    assert.equal(parsed.creditNotes.length, 1);
    assert.equal(parsed.creditNotes[0].matchStatus, 'unmatched');
    assert.equal(parsed.creditNotes[0].effect, 'neutral');
    assert.equal(parsed.creditNotes[0].signedQuantity, 0);
    assert.ok(parsed.session.warnings.length >= 3);
  });

  it('supports Temporary In-Memory CRUD (add/edit/delete receipts, issues, CN override) with live reconciliation', async () => {
    const buf = await makeThreeSheetSampleWorkbook();
    const parsed = await inspectAndParseDieselWorkbook(buf, 'Diesel_Mar.xlsx', ACTOR, []);

    const eqMap: EquipmentVehicleMapping = {
      id: 'tmp_eqv_1',
      equipmentNumber: 'EQ-999',
      vehicleNumber: 'KA-05-ZZ-9999',
      equipmentKey: 'EQ_999',
      vehicleKey: 'KA_05_ZZ_9999',
      description: 'Tipper',
      ownerUid: ACTOR.uid,
      createdBy: ACTOR.uid,
    };

    // Add receipt (+500 L -> 3600 L)
    const addRec = recordDieselStockInMemory(
      parsed.receipts,
      parsed.issues,
      parsed.creditNotes,
      {
        transactionDate: '2026-03-09',
        entryType: 'addition',
        quantity: 500,
        supplier: 'BPCL',
        invoiceNumber: 'INV-2002',
        remarks: 'Extra tanker',
      },
      ACTOR
    );
    assert.equal(addRec.availableBalance, 3600);

    // Edit newly added receipt (+500 -> +800 => 3900 L)
    const addedEntry = addRec.entries.find((e) => e.invoiceNumber === 'INV-2002')!;
    const updRec = updateDieselStockInMemory(
      addRec.entries,
      addRec.issues,
      parsed.creditNotes,
      addedEntry.id,
      {
        transactionDate: '2026-03-09',
        quantity: 800,
        supplier: 'BPCL',
        invoiceNumber: 'INV-2002',
        remarks: 'Corrected tanker',
      },
      ACTOR.uid
    );
    assert.equal(updRec.availableBalance, 3900);

    // Add diesel issue (-300 -> 3600 L)
    const addIss = issueDieselInMemory(
      updRec.entries,
      updRec.issues,
      parsed.creditNotes,
      {
        transactionDate: '2026-03-10',
        mapping: eqMap,
        quantity: 300,
        meterReading: '1050 HRS',
        remarks: 'Shift A',
      },
      ACTOR
    );
    assert.equal(addIss.balanceAfter, 3600);

    // Edit issue (300 -> 100 => 3800 L)
    const createdIssue = addIss.issues.find((i) => i.equipmentNumber === 'EQ-999')!;
    const updIss = updateDieselIssueInMemory(
      addIss.entries,
      addIss.issues,
      parsed.creditNotes,
      createdIssue.id,
      {
        transactionDate: '2026-03-10',
        mapping: eqMap,
        quantity: 100,
        meterReading: '1055 HRS',
        remarks: 'Shift A updated',
      },
      ACTOR.uid
    );
    assert.equal(updIss.balanceAfter, 3800);

    // Delete issue (+100 -> 3900 L) & Delete receipt (-800 -> 3100 L)
    const delIss = deleteDieselIssueInMemory(
      updIss.entries,
      updIss.issues,
      parsed.creditNotes,
      createdIssue.id,
      ACTOR.uid
    );
    assert.equal(delIss.balanceAfter, 3900);

    const delRec = deleteDieselStockInMemory(
      delIss.entries,
      delIss.issues,
      parsed.creditNotes,
      addedEntry.id,
      ACTOR.uid
    );
    assert.equal(delRec.availableBalance, 3100);

    // Override Credit Note effect from deduction (-50) to neutral (0) => 3150 L
    const cnRes = updateCreditNoteEffectInMemory(
      delRec.entries,
      delRec.issues,
      parsed.creditNotes,
      parsed.creditNotes[0].id,
      'neutral',
      ACTOR.uid
    );
    assert.equal(cnRes.ledger.availableBalance, 3150);

    const formula = calculateDieselBalanceFormula(
      delRec.entries,
      delRec.issues,
      cnRes.creditNotes,
      cnRes.ledger
    );
    assert.equal(formula.closingBalance, 3150);
  });

  it('preserves 3-sheet workbook layout, headers, and formulas on Download Updated Diesel Excel and builds all export workbooks', async () => {
    const buf = await makeThreeSheetSampleWorkbook();
    const parsed = await inspectAndParseDieselWorkbook(buf, 'Diesel_Mar.xlsx', ACTOR, []);

    const { buffer: updatedBuf, fileName } = await buildUpdatedDieselWorkbook(
      parsed.session,
      parsed.receipts,
      parsed.issues,
      parsed.creditNotes
    );
    assert.ok(fileName.startsWith('Updated_Diesel_Mar_'));

    const checkWb = new ExcelJS.Workbook();
    await checkWb.xlsx.load(updatedBuf);
    assert.deepEqual(
      checkWb.worksheets.map((w) => w.name),
      ['RECEIPT', 'ISSUE', 'CREDIT NOTE']
    );
    const rWs = checkWb.getWorksheet('RECEIPT')!;
    assert.equal(rWs.getCell('A1').value, 'SITE DIESEL RECEIPT REGISTER');
    assert.equal(rWs.getCell('B4').value, 'Receipt Date');
    const sumVal = rWs.getCell('F7').value as { formula?: string };
    assert.equal(sumVal.formula, 'SUM(F5:F6)');

    const [recExport, issExport, eqExport, tplExport] = await Promise.all([
      buildReceiptDataWorkbook(parsed.receipts),
      buildIssueDataWorkbook(parsed.issues),
      buildEquipmentMasterWorkbook(parsed.discoveredMappings),
      buildThreeSheetTemplateWorkbook(),
    ]);
    assert.ok(recExport.buffer.byteLength > 1000);
    assert.ok(issExport.buffer.byteLength > 1000);
    assert.ok(eqExport.buffer.byteLength > 1000);
    assert.ok(tplExport.buffer.byteLength > 1000);
  });

  it('enforces 1-to-1 Equipment-Vehicle uniqueness and parses Equipment Master Excel uploads', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('EQUIPMENT');
    ws.addRow(['Equipment Number', 'Vehicle Number', 'Description']);
    ws.addRow(['EQ-10', 'MH-01-AA-1010', 'Loader']);
    ws.addRow(['EQ-11', 'MH-01-AA-1010', 'Conflict vehicle']);
    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;

    const parsedEq = await parseEquipmentExcelFile(buf);
    assert.equal(parsedEq.rows.length, 2);

    const res = upsertMappingsInMemory([], parsedEq.rows, ACTOR.uid);
    assert.equal(res.created, 1);
    assert.equal(res.conflicts.length, 1);
    assert.equal(res.mappings.length, 1);
  });

  it('supports Opening Balance Edit/Delete, Credit Note Edit/Delete, and cleans deleted formula rows on export', async () => {
    const buf = await makeThreeSheetSampleWorkbook();
    const parsed = await inspectAndParseDieselWorkbook(buf, 'Diesel_Mar.xlsx', ACTOR, []);

    // Starting balance: Opening(1000) + Receipt(2500) + CN(-50) - Issues(350) = 3100
    assert.equal(parsed.session.closingBalance, 3100);

    // 1. Edit Opening Balance (1000 -> 1500 => 3600 L)
    const openEntry = parsed.receipts.find((r) => r.entryType === 'opening')!;
    const updOpen = updateDieselStockInMemory(
      parsed.receipts,
      parsed.issues,
      parsed.creditNotes,
      openEntry.id,
      {
        transactionDate: openEntry.transactionDate,
        quantity: 1500,
        supplier: 'Tank Opening',
        invoiceNumber: 'OPEN-MAR',
        remarks: 'Corrected opening dip',
      },
      ACTOR.uid
    );
    assert.equal(updOpen.ledger.openingStock, 1500);
    assert.equal(updOpen.availableBalance, 3600);

    // 2. Edit Credit Note quantity (-50 -> -120 => 3530 L) and re-link receipt ref
    const cnRow = parsed.creditNotes[0];
    const updCn = updateCreditNoteInMemory(
      updOpen.entries,
      updOpen.issues,
      updOpen.creditNotes,
      cnRow.id,
      {
        transactionDate: '2026-03-08',
        creditNoteNumber: 'CN-MAR-01',
        linkedReceiptRef: 'INV-1001',
        supplier: 'IndianOil Corp',
        quantity: 120,
        amount: 10800,
        effect: 'deduction',
        remarks: 'Updated shortage claim',
      },
      ACTOR.uid
    );
    assert.equal(updCn.creditNotes[0].signedQuantity, -120);
    assert.equal(updCn.creditNotes[0].matchStatus, 'matched');
    assert.equal(updCn.availableBalance, 3530);

    // Export updated workbook and ensure edited CN quantity (-120) is written
    const { buffer: editedBuf } = await buildUpdatedDieselWorkbook(
      parsed.session,
      updCn.entries,
      updCn.issues,
      updCn.creditNotes
    );
    const editedWb = new ExcelJS.Workbook();
    await editedWb.xlsx.load(editedBuf);
    const cnCellVal = editedWb.getWorksheet('CREDIT NOTE')!.getCell('G2').value;
    assert.equal(cnCellVal, -120);

    // 3. Delete Credit Note (-(-120) => 3650 L) and verify deleted row is cleared in export
    const delCn = deleteCreditNoteInMemory(
      updCn.entries,
      updCn.issues,
      updCn.creditNotes,
      cnRow.id,
      ACTOR.uid
    );
    assert.equal(delCn.creditNotes.length, 0);
    assert.equal(delCn.availableBalance, 3650);

    const { buffer: clearedBuf } = await buildUpdatedDieselWorkbook(
      parsed.session,
      delCn.entries,
      delCn.issues,
      delCn.creditNotes
    );
    const clearedWb = new ExcelJS.Workbook();
    await clearedWb.xlsx.load(clearedBuf);
    assert.equal(clearedWb.getWorksheet('CREDIT NOTE')!.getCell('G2').value, null);

    // 4. Delete Opening Balance (-1500 => 2150 L)
    const delOpen = deleteDieselStockInMemory(
      delCn.entries,
      delCn.issues,
      delCn.creditNotes,
      openEntry.id,
      ACTOR.uid
    );
    assert.equal(delOpen.ledger.openingStock, 0);
    assert.equal(delOpen.availableBalance, 2150);
  });
});
