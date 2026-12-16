import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  Clock,
  Download,
  FileSpreadsheet,
  Info,
  RotateCcw,
  Upload,
} from 'lucide-react';
import { formatCurrency, formatQty } from '../lib/dateFilter';
import {
  buildEquipmentMasterWorkbook,
  buildIssueDataWorkbook,
  buildReceiptDataWorkbook,
  buildThreeSheetTemplateWorkbook,
  buildUpdatedDieselWorkbook,
} from '../lib/dieselWorkbookProcessor';
import { calculateDieselBalanceFormula } from '../lib/temporaryInventory';
import {
  isOperatorOrAboveRole,
  type CreditNoteEffect,
  type DieselCreditNoteRecord,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type DieselWorkbookSession,
  type EquipmentVehicleMapping,
  type UserRole,
} from '../types/inventory';

interface DataDownloadViewProps {
  workbookSession: DieselWorkbookSession | null;
  receipts: DieselStockEntry[];
  issues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  mappings: EquipmentVehicleMapping[];
  ledger: DieselLedger | null;
  isTemporaryMode: boolean;
  role: UserRole;
  onUploadWorkbook: (fileBuffer: ArrayBuffer, fileName: string) => Promise<void>;
  onClearTemporarySession: () => void;
  onCreditNoteEffectChange: (cnId: string, effect: CreditNoteEffect) => void;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

function downloadArrayBuffer(buffer: ArrayBuffer, fileName: string) {
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  URL.revokeObjectURL(url);
}

export const DataDownloadView: React.FC<DataDownloadViewProps> = ({
  workbookSession,
  receipts,
  issues,
  creditNotes,
  mappings,
  ledger,
  isTemporaryMode,
  role,
  onUploadWorkbook,
  onClearTemporarySession,
  onCreditNoteEffectChange,
  onNotify,
}) => {
  const canEdit = isOperatorOrAboveRole(role);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [uploading, setUploading] = useState(false);
  const [downloadingKey, setDownloadingKey] = useState<string | null>(null);

  const formulaStats = useMemo(
    () => calculateDieselBalanceFormula(receipts, issues, creditNotes, ledger),
    [receipts, issues, creditNotes, ledger]
  );

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setUploading(true);
    try {
      const buffer = await file.arrayBuffer();
      await onUploadWorkbook(buffer, file.name);
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Unable to parse Excel workbook.',
      });
    } finally {
      setUploading(false);
    }
  };

  const handleDownloadUpdatedWorkbook = async () => {
    if (!workbookSession) {
      onNotify({
        type: 'error',
        text: 'Upload a 3-sheet Diesel Excel workbook first to download an updated copy preserving its layout.',
      });
      return;
    }
    setDownloadingKey('updated');
    try {
      const { buffer, fileName } = await buildUpdatedDieselWorkbook(
        workbookSession,
        receipts,
        issues,
        creditNotes
      );
      downloadArrayBuffer(buffer, fileName);
      onNotify({ type: 'success', text: `Downloaded ${fileName}.` });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to build updated workbook.',
      });
    } finally {
      setDownloadingKey(null);
    }
  };

  const handleDownloadReceipts = async () => {
    setDownloadingKey('receipts');
    try {
      const { buffer, fileName } = await buildReceiptDataWorkbook(receipts);
      downloadArrayBuffer(buffer, fileName);
      onNotify({ type: 'success', text: `Downloaded ${fileName}.` });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to export Receipt data.',
      });
    } finally {
      setDownloadingKey(null);
    }
  };

  const handleDownloadIssues = async () => {
    setDownloadingKey('issues');
    try {
      const { buffer, fileName } = await buildIssueDataWorkbook(issues);
      downloadArrayBuffer(buffer, fileName);
      onNotify({ type: 'success', text: `Downloaded ${fileName}.` });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to export Issue data.',
      });
    } finally {
      setDownloadingKey(null);
    }
  };

  const handleDownloadEquipment = async () => {
    setDownloadingKey('equipment');
    try {
      const { buffer, fileName } = await buildEquipmentMasterWorkbook(mappings);
      downloadArrayBuffer(buffer, fileName);
      onNotify({ type: 'success', text: `Downloaded ${fileName}.` });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to export Equipment Master.',
      });
    } finally {
      setDownloadingKey(null);
    }
  };

  const handleDownloadTemplate = async () => {
    setDownloadingKey('template');
    try {
      const { buffer, fileName } = await buildThreeSheetTemplateWorkbook();
      downloadArrayBuffer(buffer, fileName);
      onNotify({ type: 'success', text: `Downloaded ${fileName}.` });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to build Excel template.',
      });
    } finally {
      setDownloadingKey(null);
    }
  };

  const sheetList = workbookSession
    ? [
        workbookSession.sheets.receipt,
        workbookSession.sheets.issue,
        workbookSession.sheets.creditNote,
      ]
    : [];

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">
            Excel Upload, Reconciliation &amp; Data Download
          </h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Upload 3-sheet Diesel workbooks (RECEIPT, ISSUE, CREDIT NOTE) in temporary memory or export clean Excel files
          </p>
        </div>

        {isTemporaryMode && (
          <button
            type="button"
            onClick={onClearTemporarySession}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-2 text-sm font-medium text-slate-700 whitespace-nowrap shrink-0"
          >
            <RotateCcw className="w-4 h-4 text-blue-700" />
            <span>Clear Temporary Session</span>
          </button>
        )}
      </div>

      {/* Temporary Session Mode Notice */}
      <div
        className={`rounded-xl border p-4 text-sm flex items-start gap-3 ${
          isTemporaryMode
            ? 'border-blue-300 bg-blue-50 text-blue-950'
            : 'border-slate-200 bg-white text-slate-700'
        }`}
      >
        <Clock className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
        <div className="space-y-1">
          <p className="font-semibold text-slate-900">
            {isTemporaryMode
              ? `Temporary Excel Session Active${workbookSession ? ` — ${workbookSession.fileName}` : ''}`
              : 'Permanent Cloud Mode Active'}
          </p>
          <p className="text-xs leading-relaxed text-slate-600">
            {isTemporaryMode
              ? 'Uploaded workbook data stays strictly in browser memory for fast editing, reconciliation, reports, and Excel export. Your permanent Firestore records are never overwritten and temporary data automatically resets on browser refresh.'
              : 'Uploading a 3-sheet Diesel Excel file automatically opens an isolated Temporary Session in browser memory without altering permanent Firestore records.'}
          </p>
        </div>
      </div>

      {/* 6 Primary Excel Action Buttons */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 space-y-3">
        <h3 className="text-sm font-semibold text-slate-900">Diesel Excel Actions</h3>
        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls"
          onChange={handleFileChange}
          className="hidden"
        />

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3">
          <button
            type="button"
            disabled={uploading || !canEdit}
            onClick={() => fileInputRef.current?.click()}
            className="min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 disabled:text-slate-500 px-4 py-2.5 text-sm font-semibold text-white transition-colors"
          >
            <Upload className="w-4 h-4 shrink-0" />
            <span>{uploading ? 'Reading Workbook...' : 'Upload Diesel Excel'}</span>
          </button>

          <button
            type="button"
            disabled={!workbookSession || downloadingKey === 'updated'}
            onClick={handleDownloadUpdatedWorkbook}
            className="min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl border border-blue-200 bg-blue-50 hover:bg-blue-100 disabled:border-slate-200 disabled:bg-slate-100 disabled:text-slate-400 px-4 py-2.5 text-sm font-semibold text-blue-800 transition-colors"
          >
            <Download className="w-4 h-4 shrink-0" />
            <span>
              {downloadingKey === 'updated'
                ? 'Preparing...'
                : 'Download Updated Diesel Excel'}
            </span>
          </button>

          <button
            type="button"
            disabled={downloadingKey === 'receipts'}
            onClick={handleDownloadReceipts}
            className="min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-800 transition-colors"
          >
            <Download className="w-4 h-4 text-blue-700 shrink-0" />
            <span>
              {downloadingKey === 'receipts' ? 'Exporting...' : 'Download Receipt Data'}
            </span>
          </button>

          <button
            type="button"
            disabled={downloadingKey === 'issues'}
            onClick={handleDownloadIssues}
            className="min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-800 transition-colors"
          >
            <Download className="w-4 h-4 text-blue-700 shrink-0" />
            <span>
              {downloadingKey === 'issues' ? 'Exporting...' : 'Download Issue Data'}
            </span>
          </button>

          <button
            type="button"
            disabled={downloadingKey === 'equipment'}
            onClick={handleDownloadEquipment}
            className="min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-800 transition-colors"
          >
            <Download className="w-4 h-4 text-blue-700 shrink-0" />
            <span>
              {downloadingKey === 'equipment' ? 'Exporting...' : 'Download Equipment Master'}
            </span>
          </button>

          <button
            type="button"
            disabled={downloadingKey === 'template'}
            onClick={handleDownloadTemplate}
            className="min-h-[48px] inline-flex items-center justify-center gap-2 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 px-4 py-2.5 text-sm font-medium text-slate-800 transition-colors"
          >
            <FileSpreadsheet className="w-4 h-4 text-blue-700 shrink-0" />
            <span>
              {downloadingKey === 'template' ? 'Building...' : 'Download Excel Template'}
            </span>
          </button>
        </div>

        {!canEdit && (
          <p className="text-xs text-slate-500 flex items-center gap-1.5 pt-1">
            <Info className="w-3.5 h-3.5 text-blue-700 shrink-0" />
            <span>View Only users can download datasets and reports, while uploads require Store Operator or Administrator permissions.</span>
          </p>
        )}
      </div>

      {/* Diesel Reconciliation Formula Strip */}
      <div className="bg-white border border-slate-200 rounded-xl p-4 sm:p-5 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h3 className="text-sm font-semibold text-slate-900">
            Diesel Tank Reconciliation
          </h3>
          <span className="text-xs text-slate-500">
            Opening Balance + Receipts + Credit Note Adjustments − Issues = Closing Balance
          </span>
        </div>

        <div className="grid grid-cols-2 md:grid-cols-5 gap-3">
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
            <p className="text-[11px] font-medium text-slate-500">Opening Balance</p>
            <p className="text-lg font-bold tabular-nums text-slate-900 mt-0.5">
              {formatQty(formulaStats.openingStock)} L
            </p>
          </div>
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
            <p className="text-[11px] font-medium text-slate-500">+ Receipts</p>
            <p className="text-lg font-bold tabular-nums text-emerald-700 mt-0.5">
              +{formatQty(formulaStats.totalReceipts)} L
            </p>
          </div>
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
            <p className="text-[11px] font-medium text-slate-500">+/- Credit Notes</p>
            <p
              className={`text-lg font-bold tabular-nums mt-0.5 ${
                formulaStats.creditNoteAdjustment < 0
                  ? 'text-red-700'
                  : formulaStats.creditNoteAdjustment > 0
                    ? 'text-emerald-700'
                    : 'text-slate-700'
              }`}
            >
              {formulaStats.creditNoteAdjustment > 0 ? '+' : ''}
              {formatQty(formulaStats.creditNoteAdjustment)} L
            </p>
          </div>
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
            <p className="text-[11px] font-medium text-slate-500">− Issues</p>
            <p className="text-lg font-bold tabular-nums text-red-700 mt-0.5">
              {formatQty(formulaStats.totalIssued)} L
            </p>
          </div>
          <div className="rounded-lg border border-blue-700 bg-blue-700 text-white p-3 col-span-2 md:col-span-1">
            <p className="text-[11px] font-medium text-blue-100">= Closing Balance</p>
            <p className="text-lg font-bold tabular-nums mt-0.5">
              {formatQty(formulaStats.closingBalance)} L
            </p>
          </div>
        </div>
      </div>

      {/* Explicit Workbook Warnings */}
      {workbookSession && workbookSession.warnings.length > 0 && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 space-y-2">
          <div className="flex items-center gap-2 text-sm font-semibold text-amber-900">
            <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0" />
            <span>Workbook Inspection Warnings ({workbookSession.warnings.length})</span>
          </div>
          <ul className="list-disc list-inside space-y-1 text-xs text-amber-900">
            {workbookSession.warnings.map((w, idx) => (
              <li key={idx}>{w}</li>
            ))}
          </ul>
        </div>
      )}

      {/* Worksheet & Formula Detection Summary */}
      {workbookSession && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-2">
            <h3 className="text-sm font-semibold text-slate-900">
              Detected Worksheets &amp; Formula Structure
            </h3>
            <span className="text-xs text-slate-500 font-mono">
              {workbookSession.fileName}
            </span>
          </div>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-sm">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                  <th className="py-2.5 px-4">Expected Sheet</th>
                  <th className="py-2.5 px-4">Matched Tab</th>
                  <th className="py-2.5 px-4">Status</th>
                  <th className="py-2.5 px-4 text-right">Header Row</th>
                  <th className="py-2.5 px-4 text-right">Parsed Rows</th>
                  <th className="py-2.5 px-4">Detected Formulas</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-xs">
                {sheetList.map((s) => (
                  <tr key={s.canonicalName} className="hover:bg-slate-50/80">
                    <td className="py-2.5 px-4 font-mono font-semibold text-slate-900">
                      {s.canonicalName}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-slate-700">
                      {s.actualSheetName || '—'}
                    </td>
                    <td className="py-2.5 px-4 whitespace-nowrap">
                      {s.found && s.missingRequiredFields.length === 0 ? (
                        <span className="inline-flex items-center gap-1 font-medium text-emerald-700">
                          <CheckCircle2 className="w-3.5 h-3.5" />
                          Ready
                        </span>
                      ) : s.found ? (
                        <span className="inline-flex items-center gap-1 font-medium text-amber-700">
                          <AlertCircle className="w-3.5 h-3.5" />
                          Missing: {s.missingRequiredFields.join(', ')}
                        </span>
                      ) : (
                        <span className="inline-flex items-center gap-1 font-medium text-red-700">
                          <AlertCircle className="w-3.5 h-3.5" />
                          Not Found
                        </span>
                      )}
                    </td>
                    <td className="py-2.5 px-4 text-right tabular-nums text-slate-700">
                      {s.headerRowNumber ? `Row ${s.headerRowNumber}` : '—'}
                    </td>
                    <td className="py-2.5 px-4 text-right tabular-nums font-semibold text-slate-900">
                      {s.rowCount}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-slate-600">
                      {s.formulasFound.length === 0
                        ? 'None'
                        : `${s.formulasFound.length} (${s.formulasFound
                            .slice(0, 2)
                            .map((f) => `${f.cell}:=${f.formula}`)
                            .join(', ')}${s.formulasFound.length > 2 ? '…' : ''})`}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Interactive Credit Note Verification Table */}
      {(creditNotes.length > 0 || workbookSession?.sheets.creditNote.found) && (
        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                Credit Note Verification &amp; Fuel Impact ({creditNotes.length})
              </h3>
              <p className="text-xs text-slate-500">
                Credit Notes are matched by Receipt Reference/Invoice without double-counting receipts. Verify or override the diesel effect per row.
              </p>
            </div>
          </div>

          {creditNotes.length === 0 ? (
            <div className="p-8 text-center text-sm text-slate-500">
              No Credit Note rows found in the uploaded workbook.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">CN No.</th>
                    <th className="py-3 px-4">Linked Receipt Ref</th>
                    <th className="py-3 px-4">Receipt Match</th>
                    <th className="py-3 px-4">Supplier</th>
                    <th className="py-3 px-4 text-right">Qty (L)</th>
                    <th className="py-3 px-4 text-right">Amount</th>
                    <th className="py-3 px-4">Formula</th>
                    <th className="py-3 px-4">Fuel Effect</th>
                    <th className="py-3 px-4 text-right">Net Impact (L)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {creditNotes.map((cn) => (
                    <tr key={cn.id} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 tabular-nums text-xs text-slate-700 whitespace-nowrap">
                        {cn.transactionDate}
                      </td>
                      <td className="py-3 px-4 font-mono text-xs font-semibold text-slate-900 whitespace-nowrap">
                        {cn.creditNoteNumber || '—'}
                      </td>
                      <td className="py-3 px-4 font-mono text-xs text-blue-800 whitespace-nowrap">
                        {cn.linkedReceiptRef || '—'}
                      </td>
                      <td className="py-3 px-4 text-xs whitespace-nowrap">
                        {cn.matchStatus === 'matched' ? (
                          <span className="font-medium text-emerald-700">Matched</span>
                        ) : cn.matchStatus === 'unmatched' ? (
                          <span className="font-medium text-amber-700">Unmatched</span>
                        ) : (
                          <span className="text-slate-500">Missing Ref</span>
                        )}
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-700">
                        {cn.supplier || '—'}
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-xs text-slate-800 whitespace-nowrap">
                        {formatQty(cn.quantity)} L
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-xs text-slate-600 whitespace-nowrap">
                        {cn.amount !== undefined ? formatCurrency(cn.amount) : '—'}
                      </td>
                      <td className="py-3 px-4 font-mono text-[11px] text-slate-500">
                        {cn.formulaText ? `=${cn.formulaText}` : '—'}
                      </td>
                      <td className="py-3 px-4 whitespace-nowrap">
                        <select
                          aria-label={`Fuel effect for ${cn.creditNoteNumber || cn.id}`}
                          disabled={!canEdit}
                          value={cn.effect}
                          onChange={(e) =>
                            onCreditNoteEffectChange(
                              cn.id,
                              e.target.value as CreditNoteEffect
                            )
                          }
                          className="min-h-[34px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800 disabled:bg-slate-100"
                        >
                          <option value="deduction">Deduct (-)</option>
                          <option value="addition">Add (+)</option>
                          <option value="neutral">Info Only (0 L)</option>
                        </select>
                      </td>
                      <td
                        className={`py-3 px-4 text-right tabular-nums text-xs font-semibold whitespace-nowrap ${
                          cn.signedQuantity < 0
                            ? 'text-red-700'
                            : cn.signedQuantity > 0
                              ? 'text-emerald-700'
                              : 'text-slate-500'
                        }`}
                      >
                        {cn.signedQuantity > 0 ? '+' : ''}
                        {formatQty(cn.signedQuantity)} L
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
