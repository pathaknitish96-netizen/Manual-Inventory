/// <reference types="node" />
import assert from 'node:assert/strict';
import { describe, it } from 'node:test';
import ExcelJS from 'exceljs';
import {
  applyMappedDieselWorkbook,
  buildEquipmentMasterWorkbook,
  buildIssueDataWorkbook,
  buildReceiptDataWorkbook,
  buildThreeSheetTemplateWorkbook,
  buildUpdatedDieselWorkbook,
  createEmptySessionRememberedMapping,
  extractSessionRememberedMapping,
  inspectAndParseDieselWorkbook,
  inspectDieselWorkbook,
  parseEquipmentExcelFile,
  reInspectWithManualMapping,
} from './dieselWorkbookProcessor';
import {
  aggregateDieselLedgers,
  auditDieselLedgerDiscrepancies,
  auditOpeningBalanceSources,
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
import { formatFirestoreError } from './firebase';
import type { DieselIssue, DieselLedger, DieselStockEntry, EquipmentVehicleMapping } from '../types/inventory';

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

  it('auto-detects Hindi/English synonyms, abbreviations, reordered & extra columns, non-row-1 headers, and custom worksheet names', async () => {
    const wb = new ExcelJS.Workbook();

    // Custom Hindi worksheet name, header on row 5, reordered columns + extra ignored column
    const rWs = wb.addWorksheet('प्राप्ति_रजिस्टर');
    rWs.getCell('A1').value = 'Monthly Diesel Statement';
    rWs.getRow(5).values = [
      'टिप्पणी',
      'डीजल मात्रा',
      'सप्लायर',
      'Extra_Site_Ref',
      'तारीख',
      'चालान नंबर',
    ];
    rWs.getRow(6).values = [
      'Opening stock',
      2000,
      'Tank Balance',
      'IGNORED-COL',
      '2026-04-01',
      'OPEN-APR',
    ];
    rWs.getRow(7).values = [
      'Tanker inward',
      3000,
      'BPCL Depot',
      'IGNORED-COL',
      '2026-04-03',
      'CH-501',
    ];

    // Custom worksheet name matched by content, header on row 3, mixed English/Hindi synonyms
    const iWs = wb.addWorksheet('Site_Dispatch_Out');
    iWs.getRow(3).values = [
      'Issued On',
      'Machine ID',
      'Reg No',
      'Driver Shift',
      'मात्रा',
      'HMR',
    ];
    iWs.getRow(4).values = [
      '2026-04-04',
      'EX-401',
      'MH-12-DT-4001',
      'Morning',
      250,
      '3100 HRS',
    ];
    iWs.getRow(5).values = [
      '2026-04-05',
      'EX-402',
      'MH-12-DT-4002',
      'Evening',
      150,
      '1200 HRS',
    ];

    // Custom CN sheet name, header on row 2, abbreviated columns
    const cWs = wb.addWorksheet('CN_Adj');
    cWs.getRow(2).values = ['CN Date', 'CN No', 'Bill No', 'Type', 'Ltr', 'Reason'];
    cWs.getRow(3).values = [
      '2026-04-06',
      'CN-APR-01',
      'CH-501',
      'Return Deduction',
      -40,
      'Short supply',
    ];

    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    const preview = await inspectDieselWorkbook(buf, 'Bilingual_Site.xlsx');

    assert.equal(preview.sheets.receipt.matchedSheetName, 'प्राप्ति_रजिस्टर');
    assert.equal(preview.sheets.receipt.headerRowNumber, 5);
    assert.equal(preview.sheets.receipt.missingRequiredFields.length, 0);
    assert.equal(preview.sheets.receipt.validRowCount, 2);

    assert.equal(preview.sheets.issue.matchedSheetName, 'Site_Dispatch_Out');
    assert.equal(preview.sheets.issue.headerRowNumber, 3);
    assert.equal(preview.sheets.issue.missingRequiredFields.length, 0);
    assert.equal(preview.sheets.issue.validRowCount, 2);

    assert.equal(preview.sheets.creditNote.matchedSheetName, 'CN_Adj');
    assert.equal(preview.sheets.creditNote.headerRowNumber, 2);
    assert.equal(preview.sheets.creditNote.validRowCount, 1);

    const applied = await applyMappedDieselWorkbook(
      preview.sourceBuffer,
      preview.fileName,
      preview.mappingConfig,
      ACTOR,
      []
    );
    assert.equal(applied.receipts[0].entryType, 'opening');
    assert.equal(applied.receipts[1].invoiceNumber, 'CH-501');
    assert.equal(applied.issues[0].quantity, 250);
    assert.equal(applied.issues[1].equipmentNumber, 'EX-402');
    assert.equal(applied.creditNotes[0].matchStatus, 'matched');
    // Closing balance: 2000 + 3000 - 40 - 400 = 4560
    assert.equal(applied.session.closingBalance, 4560);
  });

  it('never rejects unknown headers/sheets, surfaces row validation errors, supports manual mapping & session memory reuse, and exports using manual map', async () => {
    const makeCustomWorkbook = async () => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Tab_Alpha');
      ws.getCell('A1').value = 'Custom Site Sheet';
      ws.getRow(6).values = ['Col_X', 'Col_Y', 'Col_Z', 'Col_W'];
      ws.getRow(7).values = ['2026-05-01', 'EXC-900', 175, '500 HRS'];
      ws.getRow(8).values = ['NOT-A-DATE', 'EXC-901', 120, '510 HRS']; // invalid date
      ws.getRow(9).values = ['2026-05-02', 'EXC-902', 'bad-qty', '520 HRS']; // invalid qty
      ws.getRow(10).values = ['2026-05-03', '', 90, '530 HRS']; // missing asset
      return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    };

    const buf1 = await makeCustomWorkbook();
    const initialPreview = await inspectDieselWorkbook(buf1, 'Unknown_Cols.xlsx');

    // Never rejected; surfaced as uncertain for manual confirmation
    assert.equal(initialPreview.hasUncertainty, true);
    assert.deepEqual(initialPreview.worksheetNames, ['Tab_Alpha']);

    // User maps Tab_Alpha -> ISSUE at Header Row 6 with Col_X..Col_W
    const manualPreview = await reInspectWithManualMapping(
      initialPreview.sourceBuffer,
      initialPreview.fileName,
      {
        ...initialPreview.mappingConfig,
        issue: {
          sheetName: 'Tab_Alpha',
          headerRowNumber: 6,
          cols: {
            date: 1,
            equipment: 2,
            quantity: 3,
            meter: 4,
          },
        },
      }
    );

    assert.equal(manualPreview.sheets.issue.missingRequiredFields.length, 0);
    assert.equal(manualPreview.sheets.issue.validRowCount, 1);
    // All 3 invalid rows reported explicitly by Excel row number — never silently guessed
    assert.equal(manualPreview.sheets.issue.validationErrors.length, 3);
    assert.equal(manualPreview.sheets.issue.validationErrors[0].rowNumber, 8);
    assert.equal(manualPreview.sheets.issue.validationErrors[1].rowNumber, 9);
    assert.equal(manualPreview.sheets.issue.validationErrors[2].rowNumber, 10);

    // Confirm import and verify custom mapping works end-to-end including Updated Excel export
    const applied = await applyMappedDieselWorkbook(
      manualPreview.sourceBuffer,
      manualPreview.fileName,
      manualPreview.mappingConfig,
      ACTOR,
      []
    );
    assert.equal(applied.issues.length, 1);
    assert.equal(applied.issues[0].equipmentNumber, 'EXC-900');
    assert.equal(applied.issues[0].quantity, 175);

    const { buffer: exportedBuf } = await buildUpdatedDieselWorkbook(
      applied.session,
      applied.receipts,
      [
        ...applied.issues,
        {
          id: 'new_iss_1',
          transactionDate: '2026-05-05',
          mappingId: 'm1',
          equipmentNumber: 'EXC-905',
          vehicleNumber: '',
          quantity: 225,
          balanceAfter: 0,
          meterReading: '900 HRS',
          remarks: '',
          issuedByUid: ACTOR.uid,
          issuedByEmail: ACTOR.email,
        },
      ],
      applied.creditNotes
    );
    const exportWb = new ExcelJS.Workbook();
    await exportWb.xlsx.load(exportedBuf);
    const outSheet = exportWb.getWorksheet('Tab_Alpha')!;
    assert.equal(outSheet.getCell('B8').value, 'EXC-905');
    assert.equal(outSheet.getCell('C8').value, 225);

    // Browser-session memory learns Tab_Alpha & Col_X..Col_W for repeated uploads in same session
    const remembered = extractSessionRememberedMapping(
      createEmptySessionRememberedMapping(),
      manualPreview
    );
    const buf2 = await makeCustomWorkbook();
    const repeatPreview = await inspectDieselWorkbook(
      buf2,
      'Repeat_Unknown_Cols.xlsx',
      remembered
    );

    assert.equal(repeatPreview.sheets.issue.matchedSheetName, 'Tab_Alpha');
    assert.equal(repeatPreview.sheets.issue.headerRowNumber, 6);
    assert.equal(repeatPreview.sheets.issue.confidenceByField.date, 'remembered');
    assert.equal(repeatPreview.sheets.issue.confidenceByField.equipment, 'remembered');
    assert.equal(repeatPreview.sheets.issue.confidenceByField.quantity, 'remembered');
    assert.equal(repeatPreview.sheets.issue.validRowCount, 1);
  });

  it('auto-detects 38-column Dec-26 Diesel Issue matrix (F:AJ Row 5 dates, Col B/C/D, categories), ignores summary/ledger rows, reconciles totals, and exports back to matrix', async () => {
    const wb = new ExcelJS.Workbook();

    // 1. RECEIPT sheet with header on row 11 + non-receipt ledger lines that must be ignored
    const rWs = wb.addWorksheet('RECEIPT');
    rWs.getCell('A1').value = 'DIESEL RECEIPT & STOCK LEDGER - DEC-26';
    rWs.getRow(11).values = [
      null,
      'Date',
      'Ref / Invoice No',
      'Supplier',
      'DESCRIPTION',
      'Qty (Ltrs)',
      'Remarks',
    ];
    rWs.getRow(12).values = [
      null,
      '2026-12-01',
      'OB-DEC26',
      'Tank Dip',
      'Opening Balance',
      5000,
      'Opening Tank Stock',
    ];
    rWs.getRow(13).values = [
      null,
      '2026-12-03',
      'IOCL-901',
      'IndianOil',
      'Receipt',
      3000,
      'Tanker Delivery',
    ];
    rWs.getRow(14).values = [
      null,
      '2026-12-10',
      'ADD-902',
      'IndianOil',
      'Addition',
      2000,
      'Supplementary Tanker',
    ];
    // Summary/non-receipt lines that must NEVER be counted as receipts
    rWs.getRow(15).values = [null, '2026-12-31', 'SUM-1', '', 'Issue', 620, ''];
    rWs.getRow(16).values = [null, '2026-12-31', 'SUM-2', '', 'Total Consumption', 620, ''];
    rWs.getRow(17).values = [null, '2026-12-31', 'SUM-3', '', 'Closing Balance', 9380, ''];

    // 2. ISSUE sheet: 38 columns (A..AL), dates horizontally on Row 5 across F:AJ (Dec 1..31)
    const iWs = wb.addWorksheet('ISSUE');
    iWs.getCell('A1').value = 'DIESEL ISSUE CONSUMPTION MATRIX - DEC-26';
    iWs.getRow(4).values = [
      'Sl No',
      'Description',
      'Equipment No/Vehicle No',
      'Equipment Code',
      'Unit',
    ];
    const row5: (string | Date | null)[] = [
      null,
      'Description',
      'Equipment No/Vehicle No',
      'Equipment Code',
      'Unit',
    ];
    for (let day = 1; day <= 31; day += 1) {
      row5.push(new Date(Date.UTC(2026, 11, day))); // Col 6 (F) .. Col 36 (AJ)
    }
    row5.push('Total Consumption'); // Col 37 (AK)
    row5.push('Remarks'); // Col 38 (AL)
    iWs.getRow(5).values = row5;

    // Tank summary / ledger header rows inside ISSUE sheet (must be ignored)
    iWs.getRow(6).values = [null, 'Opening Balance', null, null, 'Ltr', 5000];
    iWs.getRow(7).values = [null, 'Receipt', null, null, 'Ltr', 3000];
    iWs.getRow(8).values = [null, 'Addition', null, null, 'Ltr', 2000];
    iWs.getRow(9).values = [null, 'Closing Balance', null, null, 'Ltr', 9380];

    // Section Heading 1: OWN EQUIPMENT
    iWs.getRow(10).values = [null, 'OWN EQUIPMENT'];
    // Col B=Description, Col C=KPTL/DW102, Col D=DW102; Day 1 (F=col 6)=120, Day 5 (J=col 10)=80, Day 2 dash
    const asset1 = iWs.getRow(11);
    asset1.getCell(1).value = 1;
    asset1.getCell(2).value = 'Dump Truck';
    asset1.getCell(3).value = 'KPTL/DW102';
    asset1.getCell(4).value = 'DW102';
    asset1.getCell(5).value = 'Ltr';
    asset1.getCell(6).value = 120; // 2026-12-01
    asset1.getCell(7).value = '-'; // Ignored dash
    asset1.getCell(10).value = { formula: '50+30', result: 80 }; // 2026-12-05
    asset1.getCell(37).value = { formula: 'SUM(F11:AJ11)', result: 200 };

    // Subtotal row (must be ignored)
    iWs.getRow(12).values = [null, 'Sub Total - OWN EQUIPMENT', null, null, 'Ltr', 120, null, null, null, 80];

    // Section Heading 2: HIRED EQUIPMENT
    iWs.getRow(13).values = [null, 'HIRED EQUIPMENT'];
    const asset2 = iWs.getRow(14);
    asset2.getCell(1).value = 2;
    asset2.getCell(2).value = 'Hydraulic Excavator';
    asset2.getCell(3).value = 'KPTL/EX201';
    asset2.getCell(4).value = 'EX201';
    asset2.getCell(5).value = 'Ltr';
    asset2.getCell(15).value = 250; // 2026-12-10
    asset2.getCell(37).value = { formula: 'SUM(F14:AJ14)', result: 250 };

    // Section Heading 3: DG SETS
    iWs.getRow(15).values = [null, 'DG SETS'];
    const asset3 = iWs.getRow(16);
    asset3.getCell(1).value = 3;
    asset3.getCell(2).value = 'DG Set 125 KVA';
    asset3.getCell(3).value = 'DG-125';
    asset3.getCell(4).value = 'DG01';
    asset3.getCell(5).value = 'Ltr';
    asset3.getCell(20).value = 170; // 2026-12-15
    asset3.getCell(37).value = { formula: 'SUM(F16:AJ16)', result: 170 };

    // Grand Total / Total Consumption bottom row (must be ignored)
    iWs.getRow(17).values = [null, 'Total Consumption', null, null, 'Ltr', 120, null, null, null, 80];

    // 3. CREDIT NOTE sheet
    const cWs = wb.addWorksheet('CREDIT NOTE');
    cWs.getRow(1).values = ['Date', 'CN No', 'Invoice Ref', 'Type', 'Qty (L)'];
    cWs.getRow(2).values = ['2026-12-12', 'CN-DEC-01', 'IOCL-901', 'Shortage Deduction', -20];

    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    const preview = await inspectDieselWorkbook(buf, 'Diesel Data Dec-26.xlsx');

    // No manual mapping blockage or uncertainty!
    assert.equal(preview.workbookFormat, 'matrix');
    assert.equal(preview.detectedFormatLabel, 'Diesel Matrix Format');
    assert.equal(preview.hasUncertainty, false);
    assert.equal(preview.sheets.issue.detectedFormat, 'matrix');
    assert.equal(preview.sheets.issue.missingRequiredFields.length, 0);
    assert.equal(preview.sheets.issue.validRowCount, 4);
    assert.equal(preview.sheets.issue.sheetTotalQuantity, 620);

    // Conventional table workbook still reports Transaction Table Format
    const flatBuf = await makeThreeSheetSampleWorkbook();
    const flatPreview = await inspectDieselWorkbook(flatBuf, 'Flat_Mar.xlsx');
    assert.equal(flatPreview.workbookFormat, 'table');
    assert.equal(flatPreview.detectedFormatLabel, 'Transaction Table Format');

    const ms = preview.sheets.issue.matrixSummary!;
    assert.equal(ms.dateRowNumber, 5);
    assert.equal(ms.dateRangeLabel, 'F:AJ');
    assert.equal(ms.dateColumnsCount, 31);
    assert.equal(ms.startDate, '2026-12-01');
    assert.equal(ms.endDate, '2026-12-31');
    assert.equal(ms.equipmentVehicleColLetter, 'C');
    assert.equal(ms.equipmentCodeColLetter, 'D');
    assert.equal(ms.descriptionColLetter, 'B');
    assert.deepEqual(ms.categoriesDetected, ['OWN EQUIPMENT', 'HIRED EQUIPMENT', 'DG SETS']);

    // Pre-import totals: Opening(5000) + Receipts(5000) + CN(-20) - Issues(620) = 9360
    assert.equal(preview.summaryTotals.openingBalance, 5000);
    assert.equal(preview.summaryTotals.totalReceipts, 5000);
    assert.equal(preview.summaryTotals.creditNoteAdjustment, -20);
    assert.equal(preview.summaryTotals.totalIssues, 620);
    assert.equal(preview.summaryTotals.closingBalance, 9360);

    // Apply mapped workbook and verify individual generated issues & metadata
    const applied = await applyMappedDieselWorkbook(
      preview.sourceBuffer,
      preview.fileName,
      preview.mappingConfig,
      ACTOR,
      []
    );
    assert.equal(applied.receipts.length, 3); // Summary/Closing rows excluded from RECEIPT
    assert.equal(applied.issues.length, 4);
    assert.equal(applied.issues[0].transactionDate, '2026-12-01');
    assert.equal(applied.issues[0].equipmentNumber, 'KPTL/DW102'); // NOT 'DW102'!
    assert.equal(applied.issues[0].equipmentCode, 'DW102');
    assert.equal(applied.issues[0].assetDescription, 'Dump Truck');
    assert.equal(applied.issues[0].category, 'OWN EQUIPMENT');
    assert.equal(applied.issues[0].vehicleNumber, ''); // never fabricated
    assert.equal(applied.issues[0].quantity, 120);

    assert.equal(applied.issues[1].transactionDate, '2026-12-05');
    assert.equal(applied.issues[1].quantity, 80);
    assert.equal(applied.issues[2].category, 'HIRED EQUIPMENT');
    assert.equal(applied.issues[2].equipmentNumber, 'KPTL/EX201');
    assert.equal(applied.issues[3].category, 'DG SETS');
    assert.equal(applied.issues[3].equipmentNumber, 'DG-125');

    // Edit an issue quantity (120 -> 145) and verify Updated Excel export writes to F11 while preserving AK11 formula & headings
    const updatedIssues = applied.issues.map((iss, idx) =>
      idx === 0 ? { ...iss, quantity: 145 } : iss
    );
    const { buffer: updatedMatrixBuf } = await buildUpdatedDieselWorkbook(
      applied.session,
      applied.receipts,
      updatedIssues,
      applied.creditNotes
    );
    const checkWb = new ExcelJS.Workbook();
    await checkWb.xlsx.load(updatedMatrixBuf);
    const outIssueWs = checkWb.getWorksheet('ISSUE')!;
    assert.equal(outIssueWs.getCell('F11').value, 145);
    assert.equal(outIssueWs.getCell('B10').value, 'OWN EQUIPMENT');
    assert.equal((outIssueWs.getCell('AK11').value as { formula?: string }).formula, 'SUM(F11:AJ11)');
  });

  it('handles Row 11 sub-headers below Row 5 formula date chain, trailing day numbers, merged section headings, and non-ISSUE tab name without falling back to Row 11 table mapping', async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Diesel Sheet Dec-26'); // Custom sheet name (does not contain "ISSUE")
    ws.getCell('A1').value = 'DIESEL CONSUMPTION DEC 2026';

    // Row 5 dates: F5 = 2026-12-01, G5..AJ5 = formula chain =F5+1 without cached result, AK5 = 31 (trailing day count!)
    ws.getCell('F5').value = new Date(Date.UTC(2026, 11, 1));
    for (let col = 7; col <= 36; col += 1) {
      const prevLetter = String.fromCharCode(64 + col - 1).replace(/./g, () => '');
      void prevLetter;
      const colRef =
        col - 1 <= 26
          ? String.fromCharCode(64 + col - 1)
          : `A${String.fromCharCode(64 + col - 1 - 26)}`;
      ws.getCell(5, col).value = { formula: `${colRef}5+1` };
    }
    ws.getCell(5, 37).value = 31; // Trailing numeric cell AK5 must NOT break sequence

    // Ledger summary rows 6..10
    ws.getRow(6).values = [null, 'Opening Balance', null, null, 'Ltr', 4000];
    ws.getRow(7).values = [null, 'Receipt', null, null, 'Ltr', 1000];
    ws.getRow(8).values = [null, 'Addition', null, null, 'Ltr', 0];
    ws.getRow(9).values = [null, 'Total Consumption', null, null, 'Ltr', 150];
    ws.getRow(10).values = [null, 'Closing Balance', null, null, 'Ltr', 4850];

    // Row 11 headers BELOW Row 5 date row — must NOT be used as transaction header row!
    ws.getRow(11).values = [
      'Sl No',
      'Description',
      'Equipment No/Vehicle No',
      'Equipment Code',
      'Unit',
    ];

    // Row 12 merged section heading across A12:AL12 (would break naive cell readers without merge check)
    ws.getCell('A12').value = 'OWN EQUIPMENT';
    ws.mergeCells('A12:AL12');

    // Row 13 valid equipment row
    const r13 = ws.getRow(13);
    r13.getCell(1).value = 1;
    r13.getCell(2).value = 'Tipper Truck';
    r13.getCell(3).value = 'KPTL/DW102';
    r13.getCell(4).value = 'DW102';
    r13.getCell(5).value = 'Ltr';
    r13.getCell(6).value = 95; // 2026-12-01
    r13.getCell(8).value = 55; // 2026-12-03

    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    const preview = await inspectDieselWorkbook(buf, 'Diesel Data Dec-26.xlsx');

    assert.equal(preview.workbookFormat, 'matrix');
    assert.equal(preview.detectedFormatLabel, 'Diesel Matrix Format');
    assert.equal(preview.sheets.issue.matchedSheetName, 'Diesel Sheet Dec-26');
    assert.equal(preview.sheets.issue.headerRowNumber, 5); // Row 5, NOT Row 11!
    assert.equal(preview.sheets.issue.validationErrors.length, 0);
    assert.equal(preview.sheets.issue.validRowCount, 2);
    assert.equal(preview.sheets.issue.sheetTotalQuantity, 150);

    const applied = await applyMappedDieselWorkbook(
      preview.sourceBuffer,
      preview.fileName,
      preview.mappingConfig,
      ACTOR,
      []
    );
    assert.equal(applied.issues.length, 2);
    assert.equal(applied.issues[0].category, 'OWN EQUIPMENT');
    assert.equal(applied.issues[0].equipmentNumber, 'KPTL/DW102');
    assert.equal(applied.issues[0].equipmentCode, 'DW102');
    assert.equal(applied.issues[0].transactionDate, '2026-12-01');
    assert.equal(applied.issues[1].transactionDate, '2026-12-03');
    assert.equal(applied.issues[1].quantity, 55);
  });

  it('recalculates dashboard totals from saved records even when a stale or zeroed ledger document is passed, and aggregates multi-owner ledgers', () => {
    const entries: DieselStockEntry[] = [
      {
        id: 'dse_open',
        transactionDate: '2026-12-01',
        entryType: 'opening',
        quantity: 1200,
        balanceAfter: 1200,
        supplierOrRef: 'Opening Tank',
        remarks: 'Initial dip',
        ownerUid: 'op_1',
        performedByUid: 'op_1',
        performedByEmail: 'op1@site.example',
      },
      {
        id: 'dse_add',
        transactionDate: '2026-12-02',
        entryType: 'addition',
        quantity: 3000,
        balanceAfter: 4200,
        supplierOrRef: 'IOCL',
        supplier: 'IndianOil',
        invoiceNumber: 'INV-881',
        remarks: 'Tanker',
        ownerUid: 'op_1',
        performedByUid: 'op_1',
        performedByEmail: 'op1@site.example',
      },
    ];

    const zeroedMasterLedger: DieselLedger = {
      id: 'master_uid',
      openingStock: 0,
      totalAdded: 0,
      totalIssued: 0,
      availableBalance: 0,
      ownerUid: 'master_uid',
      updatedBy: 'master_uid',
    };

    // Previously a 0 L fallbackLedger overwrote closingBalance with 0 L!
    const stats = calculateDieselBalanceFormula(entries, [], [], zeroedMasterLedger);
    assert.equal(stats.openingStock, 1200);
    assert.equal(stats.totalReceipts, 3000);
    assert.equal(stats.totalIssued, 0);
    assert.equal(stats.closingBalance, 4200);

    // When all saved transaction arrays are empty, NO fallback ledger balance may leak through (must be 0 L)
    const fallbackOnly = calculateDieselBalanceFormula([], [], [], {
      id: 'main',
      openingStock: 100,
      totalAdded: 0,
      totalIssued: 0,
      availableBalance: 100,
      ownerUid: 'legacy_uid',
      updatedBy: 'legacy_uid',
    });
    assert.equal(fallbackOnly.openingStock, 0);
    assert.equal(fallbackOnly.totalReceipts, 0);
    assert.equal(fallbackOnly.totalIssued, 0);
    assert.equal(fallbackOnly.closingBalance, 0);

    // Multi-owner ledger aggregation preserves sums, prefers caller ownerUid, and excludes legacy dieselLedger/main
    const combined = aggregateDieselLedgers(
      [
        {
          id: 'main',
          openingStock: 100,
          totalAdded: 0,
          totalIssued: 0,
          availableBalance: 100,
          ownerUid: 'main',
          updatedBy: 'legacy_migration',
        },
        zeroedMasterLedger,
        {
          id: 'op_1',
          openingStock: 1200,
          totalAdded: 3000,
          totalIssued: 400,
          availableBalance: 3800,
          ownerUid: 'op_1',
          updatedBy: 'op_1',
        },
      ],
      'master_uid'
    );
    assert.ok(combined);
    assert.equal(combined.id, 'master_uid');
    assert.equal(combined.ownerUid, 'master_uid');
    assert.equal(combined.openingStock, 1200);
    assert.equal(combined.totalAdded, 3000);
    assert.equal(combined.totalIssued, 400);
    assert.equal(combined.availableBalance, 3800);
  });

  it('audits opening balance sources and flags unbacked 100 L summary ledgers without displaying phantom balances', () => {
    const phantomLedgers: DieselLedger[] = [
      {
        id: 'main',
        openingStock: 100,
        totalAdded: 0,
        totalIssued: 0,
        availableBalance: 100,
        ownerUid: 'legacy_uid',
        updatedBy: 'legacy_uid',
      },
      {
        id: 'op_unbacked',
        openingStock: 100,
        totalAdded: 0,
        totalIssued: 0,
        availableBalance: 100,
        ownerUid: 'op_unbacked',
        updatedBy: 'op_unbacked',
      },
    ];

    // No saved dieselStockEntries => 0 L authorized opening, both unbacked ledgers surfaced
    const unbackedAudit = auditOpeningBalanceSources([], phantomLedgers, false);
    assert.equal(unbackedAudit.totalAuthorizedOpening, 0);
    assert.equal(unbackedAudit.openingEntries.length, 0);
    assert.equal(unbackedAudit.unbackedLedgers.length, 2);

    // Unauthorized entry missing performedByUid in permanent mode must not count as authorized opening
    const unauthEntry: DieselStockEntry = {
      id: 'dse_unauth',
      transactionDate: '2026-12-01',
      entryType: 'opening',
      quantity: 100,
      balanceAfter: 100,
      supplierOrRef: 'Unverified',
      remarks: 'Missing performedByUid',
      ownerUid: 'op_unbacked',
      performedByUid: '',
      performedByEmail: '',
    };
    const unauthAudit = auditOpeningBalanceSources([unauthEntry], phantomLedgers, false);
    assert.equal(unauthAudit.totalAuthorizedOpening, 0);
    assert.equal(unauthAudit.openingEntries.length, 0);

    // Genuine saved opening record with actor authorization counts accurately
    const genuineEntry: DieselStockEntry = {
      id: 'dse_open_real',
      transactionDate: '2026-12-01',
      entryType: 'opening',
      quantity: 500,
      balanceAfter: 500,
      supplierOrRef: 'Opening Tank Dip',
      remarks: 'Verified physical dip',
      ownerUid: 'op_unbacked',
      performedByUid: 'op_unbacked',
      performedByEmail: 'operator@site.example',
    };
    const backedAudit = auditOpeningBalanceSources([genuineEntry], phantomLedgers, false);
    assert.equal(backedAudit.totalAuthorizedOpening, 500);
    assert.equal(backedAudit.openingEntries.length, 1);
    assert.equal(backedAudit.openingEntries[0].id, 'dse_open_real');
    assert.equal(backedAudit.openingEntries[0].performedByEmail, 'operator@site.example');
    // dieselLedger/main is still flagged as unbacked legacy doc even when user ledger has a real entry
    assert.equal(backedAudit.unbackedLedgers.length, 1);
    assert.equal(backedAudit.unbackedLedgers[0].id, 'main');
  });

  it('formats JSON-serialized Firestore permission and offline errors cleanly and keeps receipt + equipment creation idempotent without duplicates', () => {
    const permJson = JSON.stringify({
      error: 'Missing or insufficient permissions.',
      code: 'permission-denied',
      operationType: 'list',
      path: 'dieselStockEntries',
      authInfo: { userId: 'u1' },
    });
    const permMsg = formatFirestoreError(new Error(permJson));
    assert.match(permMsg, /Permission denied on dieselStockEntries/i);

    const offlineJson = JSON.stringify({
      error: 'Failed to get document because the client is offline.',
      code: 'unavailable',
      operationType: 'get',
      path: 'dieselLedger/u1',
      authInfo: { userId: 'u1' },
    });
    const offlineMsg = formatFirestoreError(new Error(offlineJson));
    assert.match(offlineMsg, /temporarily unreachable/i);

    // Re-upserting the exact same Equipment-Vehicle pair updates cleanly with 0 duplicates
    const firstMap = upsertMappingsInMemory(
      [],
      [{ equipmentNumber: 'EX-55', vehicleNumber: 'PB-10-EX-55', description: 'Crawler' }],
      ACTOR.uid
    );
    assert.equal(firstMap.mappings.length, 1);
    const repeatMap = upsertMappingsInMemory(
      firstMap.mappings,
      [{ equipmentNumber: 'EX-55', vehicleNumber: 'PB-10-EX-55', description: 'Crawler Updated' }],
      ACTOR.uid
    );
    assert.equal(repeatMap.mappings.length, 1);
    assert.equal(repeatMap.updated, 1);
    assert.equal(repeatMap.created, 0);
  });

  it('detects unbacked 100 L opening / 20.01 L issued summary ledgers and keeps Add/Edit/Delete balance formulas consistent', () => {
    const staleLedger: DieselLedger = {
      id: 'op_stale',
      openingStock: 100,
      totalAdded: 0,
      totalIssued: 20.01,
      availableBalance: 0,
      ownerUid: 'op_stale',
      updatedBy: 'op_stale',
    };

    const discrepancies = auditDieselLedgerDiscrepancies([], [], [staleLedger], false);
    assert.equal(discrepancies.length, 1);
    assert.equal(discrepancies[0].unbackedOpening, true);
    assert.equal(discrepancies[0].unbackedAdded, false);
    assert.equal(discrepancies[0].unbackedIssued, true);
    assert.equal(discrepancies[0].unbackedBalance, false);

    // Formula stays 0 L across all dashboard cards when no verified records exist
    const emptyBalance = calculateDieselBalanceFormula([], [], [], staleLedger);
    assert.deepEqual(emptyBalance, {
      openingStock: 0,
      totalReceipts: 0,
      creditNoteAdjustment: 0,
      totalIssued: 0,
      closingBalance: 0,
    });

    // Add receipt -> Add issue -> Edit issue -> Delete issue -> Delete receipt recalculates consistently
    let entries: DieselStockEntry[] = [];
    let issues: DieselIssue[] = [];
    let creditNotes = [] as ReturnType<typeof recordDieselStockInMemory>['creditNotes'];

    const afterReceipt = recordDieselStockInMemory(
      entries,
      issues,
      creditNotes,
      {
        transactionDate: '2026-12-10',
        entryType: 'addition',
        quantity: 250,
        supplierOrRef: 'INV-900',
        remarks: 'Tanker receipt',
      },
      { uid: 'op_stale', email: 'operator@site.example' }
    );
    entries = afterReceipt.entries;
    issues = afterReceipt.issues;
    creditNotes = afterReceipt.creditNotes;

    const afterIssue = issueDieselInMemory(
      entries,
      issues,
      creditNotes,
      {
        transactionDate: '2026-12-11',
        equipmentNumber: 'EX-55',
        vehicleNumber: 'PB-10-EX-55',
        quantity: 40,
        meterReading: '1010',
        remarks: 'Shift A',
      },
      { uid: 'op_stale', email: 'operator@site.example' }
    );
    entries = afterIssue.entries;
    issues = afterIssue.issues;

    let balance = calculateDieselBalanceFormula(entries, issues, creditNotes, staleLedger);
    assert.equal(balance.openingStock, 0);
    assert.equal(balance.totalReceipts, 250);
    assert.equal(balance.totalIssued, 40);
    assert.equal(balance.closingBalance, 210);

    const issueId = issues[0].id;
    const afterUpdate = updateDieselIssueInMemory(
      entries,
      issues,
      creditNotes,
      issueId,
      {
        transactionDate: '2026-12-11',
        quantity: 55.5,
        meterReading: '1012',
        remarks: 'Corrected dip',
      },
      'op_stale'
    );
    entries = afterUpdate.entries;
    issues = afterUpdate.issues;

    balance = calculateDieselBalanceFormula(entries, issues, creditNotes, staleLedger);
    assert.equal(balance.totalIssued, 55.5);
    assert.equal(balance.closingBalance, 194.5);

    const afterDelIssue = deleteDieselIssueInMemory(
      entries,
      issues,
      creditNotes,
      issueId,
      'op_stale'
    );
    entries = afterDelIssue.entries;
    issues = afterDelIssue.issues;

    const afterDelReceipt = deleteDieselStockInMemory(
      entries,
      issues,
      creditNotes,
      entries[0].id,
      'op_stale'
    );
    entries = afterDelReceipt.entries;
    issues = afterDelReceipt.issues;
    creditNotes = afterDelReceipt.creditNotes;

    const postDelete = calculateDieselBalanceFormula(entries, issues, creditNotes, staleLedger);
    assert.deepEqual(postDelete, {
      openingStock: 0,
      totalReceipts: 0,
      creditNoteAdjustment: 0,
      totalIssued: 0,
      closingBalance: 0,
    });
  });
});


