import React, { useState } from 'react';
import {
  AlertCircle,
  CheckCircle2,
  FileSpreadsheet,
  Grid,
  Info,
  Table2,
  X,
} from 'lucide-react';
import { formatQty } from '../lib/dateFilter';
import { SHEET_FIELD_DEFINITIONS } from '../lib/dieselWorkbookProcessor';
import type {
  CanonicalSheetKey,
  UniversalWorkbookMappingConfig,
  WorkbookInspectionPreview,
} from '../types/inventory';

interface DieselMatrixPreviewModalProps {
  preview: WorkbookInspectionPreview;
  updating: boolean;
  confirming: boolean;
  onUpdateMapping: (nextConfig: UniversalWorkbookMappingConfig) => Promise<void>;
  onConfirmImport: () => Promise<void>;
  onCancel: () => void;
}

const SHEET_TABS: { key: CanonicalSheetKey; label: string }[] = [
  { key: 'issue', label: 'ISSUE' },
  { key: 'receipt', label: 'RECEIPT' },
  { key: 'creditNote', label: 'CREDIT NOTE' },
];

export const DieselMatrixPreviewModal: React.FC<DieselMatrixPreviewModalProps> = ({
  preview,
  updating,
  confirming,
  onUpdateMapping,
  onConfirmImport,
  onCancel,
}) => {
  const [activeTab, setActiveTab] = useState<CanonicalSheetKey>('issue');
  const sheet = preview.sheets[activeTab];
  const issueSheet = preview.sheets.issue;
  const matrixSummary = issueSheet.matrixSummary;

  const blockingMissingOtherSheets = (['receipt', 'creditNote'] as CanonicalSheetKey[]).filter(
    (k) =>
      preview.sheets[k].matchedSheetName !== null &&
      preview.sheets[k].missingRequiredFields.length > 0
  );

  const handleSwitchIssueToTable = () => {
    const currentIssue = preview.mappingConfig.issue;
    void onUpdateMapping({
      ...preview.mappingConfig,
      issue: {
        sheetName: currentIssue.sheetName,
        headerRowNumber: 1,
        cols: {},
        format: 'table',
      },
    });
  };

  const handleSecondarySheetChange = (nextSheetName: string) => {
    if (activeTab === 'issue') return;
    void onUpdateMapping({
      ...preview.mappingConfig,
      [activeTab]: {
        sheetName: nextSheetName || null,
        headerRowNumber: 1,
        cols: {},
        format: 'table',
      },
    });
  };

  const handleSecondaryFieldChange = (fieldKey: string, colVal: string) => {
    if (activeTab === 'issue') return;
    const currentCols = { ...preview.mappingConfig[activeTab].cols };
    currentCols[fieldKey] = colVal ? Number(colVal) : null;
    void onUpdateMapping({
      ...preview.mappingConfig,
      [activeTab]: {
        ...preview.mappingConfig[activeTab],
        format: 'table',
        cols: currentCols,
      },
    });
  };

  const { summaryTotals } = preview;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-2 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="diesel-matrix-preview-title"
    >
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-5xl max-h-[94vh] flex flex-col overflow-hidden">
        {/* Header */}
        <div className="px-4 sm:px-6 py-4 border-b border-slate-200 flex items-start justify-between gap-3 bg-slate-50/80">
          <div className="flex items-start gap-3 min-w-0">
            <div className="w-10 h-10 rounded-lg bg-blue-700 text-white flex items-center justify-center shrink-0">
              <Grid className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <div className="flex flex-wrap items-center gap-2">
                <h3
                  id="diesel-matrix-preview-title"
                  className="text-base sm:text-lg font-bold text-slate-900"
                >
                  Diesel Matrix Import Preview
                </h3>
                <span
                  data-testid="detected-format-indicator"
                  className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-md border border-blue-200 bg-blue-50 text-xs font-semibold text-blue-800"
                >
                  <Grid className="w-3.5 h-3.5" />
                  <span>Detected Format: {preview.detectedFormatLabel}</span>
                </span>
              </div>
              <p className="text-xs text-slate-600 mt-1 truncate">
                <span className="font-mono font-medium text-slate-800">
                  {preview.fileName}
                </span>{' '}
                ·{' '}
                <span className="tabular-nums font-semibold text-emerald-700">
                  {preview.totalValidRows} generated records
                </span>
                {preview.totalValidationErrors > 0 && (
                  <>
                    {' '}
                    ·{' '}
                    <span className="tabular-nums font-semibold text-red-700">
                      {preview.totalValidationErrors} error(s)
                    </span>
                  </>
                )}
              </p>
            </div>
          </div>

          <button
            type="button"
            onClick={onCancel}
            disabled={confirming}
            className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg text-slate-500 hover:bg-slate-200/70 hover:text-slate-900 shrink-0"
            aria-label="Close matrix preview"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Auto-Detection Confirmation & Workbook Totals */}
        <div className="px-4 sm:px-6 pt-3 space-y-3">
          <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs text-emerald-950 flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-start gap-2.5">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              <div>
                <span className="font-semibold">
                  Routed directly to Diesel Matrix Parser.
                </span>{' '}
                Daily quantities under horizontal date headers ({matrixSummary?.dateRangeLabel || 'F:AJ'} on Row {matrixSummary?.dateRowNumber || 5}) were converted into {issueSheet.validRowCount} issue transactions automatically.
              </div>
            </div>
            <button
              type="button"
              disabled={updating || confirming}
              onClick={handleSwitchIssueToTable}
              className="min-h-[30px] inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white hover:bg-slate-50 px-2.5 py-1 text-[11px] font-medium text-slate-700 shrink-0"
            >
              <Table2 className="w-3.5 h-3.5" />
              <span>Use Transaction Table Instead</span>
            </button>
          </div>

          {/* Pre-Import Reconciliation Totals */}
          <div className="grid grid-cols-2 sm:grid-cols-5 gap-2">
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2">
              <p className="text-[11px] font-medium text-slate-500">Opening Balance</p>
              <p className="text-sm sm:text-base font-bold tabular-nums text-slate-900">
                {formatQty(summaryTotals.openingBalance)} L
              </p>
            </div>
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2">
              <p className="text-[11px] font-medium text-slate-500">+ Receipts</p>
              <p className="text-sm sm:text-base font-bold tabular-nums text-emerald-700">
                +{formatQty(summaryTotals.totalReceipts)} L
              </p>
            </div>
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2">
              <p className="text-[11px] font-medium text-slate-500">+/- Credit Notes</p>
              <p
                className={`text-sm sm:text-base font-bold tabular-nums ${
                  summaryTotals.creditNoteAdjustment < 0
                    ? 'text-red-700'
                    : summaryTotals.creditNoteAdjustment > 0
                      ? 'text-emerald-700'
                      : 'text-slate-700'
                }`}
              >
                {summaryTotals.creditNoteAdjustment > 0 ? '+' : ''}
                {formatQty(summaryTotals.creditNoteAdjustment)} L
              </p>
            </div>
            <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2">
              <p className="text-[11px] font-medium text-slate-500">
                − Issued ({issueSheet.validRowCount} tx)
              </p>
              <p className="text-sm sm:text-base font-bold tabular-nums text-red-700">
                {formatQty(summaryTotals.totalIssues)} L
              </p>
            </div>
            <div className="rounded-lg border border-blue-700 bg-blue-700 text-white px-3 py-2 col-span-2 sm:col-span-1">
              <p className="text-[11px] font-medium text-blue-100">= Closing Balance</p>
              <p className="text-sm sm:text-base font-bold tabular-nums">
                {formatQty(summaryTotals.closingBalance)} L
              </p>
            </div>
          </div>
        </div>

        {/* Sheet Tabs */}
        <div className="px-4 sm:px-6 pt-3 border-b border-slate-200 flex items-center gap-2 overflow-x-auto">
          {SHEET_TABS.map((t) => {
            const info = preview.sheets[t.key];
            const active = activeTab === t.key;
            const errCount = info.validationErrors.filter((v) => v.severity === 'error').length;
            return (
              <button
                key={t.key}
                type="button"
                onClick={() => setActiveTab(t.key)}
                className={`min-h-[42px] px-4 py-2 text-xs sm:text-sm font-semibold border-b-2 whitespace-nowrap flex items-center gap-2 transition-colors ${
                  active
                    ? 'border-blue-700 text-blue-800 bg-blue-50/40'
                    : 'border-transparent text-slate-600 hover:text-slate-900 hover:bg-slate-50'
                }`}
              >
                <span>{t.label}</span>
                {info.matchedSheetName ? (
                  <span className="text-[11px] font-normal tabular-nums text-slate-600">
                    ({info.validRowCount} tx · {formatQty(info.sheetTotalQuantity)} L)
                  </span>
                ) : (
                  <span className="text-[11px] font-normal text-slate-400">(Not Found)</span>
                )}
                {(info.missingRequiredFields.length > 0 || errCount > 0) && (
                  <AlertCircle className="w-3.5 h-3.5 text-red-600 shrink-0" />
                )}
              </button>
            );
          })}
        </div>

        {/* Modal Body */}
        <div className="flex-1 overflow-y-auto px-4 sm:px-6 py-4 space-y-4">
          {activeTab === 'issue' && matrixSummary && (
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 rounded-xl border border-blue-200 bg-blue-50/40 p-4 text-xs">
              <div>
                <span className="text-[11px] text-slate-500 block">Date Grid (Row {matrixSummary.dateRowNumber})</span>
                <span className="font-semibold text-slate-900 tabular-nums">
                  {matrixSummary.dateRangeLabel} ({matrixSummary.dateColumnsCount} days)
                </span>
                <span className="block text-[11px] text-slate-500 tabular-nums">
                  {matrixSummary.startDate} to {matrixSummary.endDate}
                </span>
              </div>
              <div>
                <span className="text-[11px] text-slate-500 block">Equipment / Vehicle</span>
                <span className="font-semibold font-mono text-slate-900">
                  Col {matrixSummary.equipmentVehicleColLetter}
                </span>
                <span className="block text-[11px] text-slate-500">
                  Code: Col {matrixSummary.equipmentCodeColLetter} · Desc: Col {matrixSummary.descriptionColLetter}
                </span>
              </div>
              <div>
                <span className="text-[11px] text-slate-500 block">Categories &amp; Ignored Rows</span>
                <span className="font-semibold text-slate-900">
                  {matrixSummary.categoriesDetected.length > 0
                    ? matrixSummary.categoriesDetected.join(', ')
                    : 'General'}
                </span>
                <span className="block text-[11px] text-slate-500 tabular-nums">
                  {matrixSummary.ignoredRowsCount} heading/summary/blank rows skipped
                </span>
              </div>
              <div>
                <span className="text-[11px] text-slate-500 block">Generated Issue Total</span>
                <span className="font-bold text-sm text-blue-800 tabular-nums">
                  {formatQty(matrixSummary.totalQuantity)} L
                </span>
                <span className="block text-[11px] text-slate-500 tabular-nums">
                  {issueSheet.validRowCount} transactions ready
                </span>
              </div>
            </div>
          )}

          {/* Missing columns warning for secondary RECEIPT / CREDIT NOTE tabs only */}
          {activeTab !== 'issue' && !sheet.matchedSheetName && (
            <div className="rounded-xl border border-slate-200 bg-slate-50 p-4 space-y-2">
              <p className="text-xs font-semibold text-slate-700">
                No {sheet.canonicalName} worksheet matched automatically. Select a worksheet or leave skipped:
              </p>
              <select
                aria-label={`Select worksheet for ${sheet.canonicalName}`}
                disabled={updating || confirming}
                value=""
                onChange={(e) => handleSecondarySheetChange(e.target.value)}
                className="w-full max-w-sm min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs text-slate-900"
              >
                <option value="">(Skip {sheet.canonicalName})</option>
                {preview.worksheetNames.map((name) => (
                  <option key={name} value={name}>
                    {name} ({preview.worksheetRowCounts[name] ?? 0} rows)
                  </option>
                ))}
              </select>
            </div>
          )}

          {activeTab !== 'issue' &&
            sheet.matchedSheetName &&
            sheet.missingRequiredFields.length > 0 && (
              <div className="rounded-xl border border-amber-300 bg-amber-50 p-4 space-y-3">
                <p className="text-xs font-semibold text-amber-950">
                  Confirm missing column(s) for {sheet.canonicalName} (&ldquo;{sheet.matchedSheetName}&rdquo;, Row {sheet.headerRowNumber}):
                </p>
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                  {SHEET_FIELD_DEFINITIONS[activeTab]
                    .filter((def) => def.required)
                    .map((def) => (
                      <div key={def.key}>
                        <label className="block text-[11px] font-semibold text-slate-700 mb-1">
                          {def.label}
                        </label>
                        <select
                          disabled={updating || confirming}
                          value={sheet.fieldMappings[def.key] ?? ''}
                          onChange={(e) => handleSecondaryFieldChange(def.key, e.target.value)}
                          className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900"
                        >
                          <option value="">(Not Mapped)</option>
                          {sheet.availableColumns.map((col) => (
                            <option key={col.colIndex} value={col.colIndex}>
                              Col {col.colLetter}: {col.headerText}
                            </option>
                          ))}
                        </select>
                      </div>
                    ))}
                </div>
              </div>
            )}

          {sheet.validationErrors.length > 0 && (
            <div className="border border-red-200 bg-red-50/70 rounded-xl p-3.5 space-y-2">
              <div className="flex items-center gap-2 text-xs font-bold text-red-900">
                <AlertCircle className="w-4 h-4 text-red-700 shrink-0" />
                <span>
                  Skipped Cells / Validation Notes ({sheet.validationErrors.length})
                </span>
              </div>
              <ul className="max-h-32 overflow-y-auto space-y-1 text-xs text-red-900 list-disc list-inside">
                {sheet.validationErrors.map((err, idx) => (
                  <li key={idx}>{err.message}</li>
                ))}
              </ul>
            </div>
          )}

          {/* Generated Records Table */}
          {sheet.matchedSheetName && (
            <div className="border border-slate-200 rounded-xl overflow-hidden">
              <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                <h4 className="text-xs font-bold uppercase tracking-wide text-slate-700 flex items-center gap-2">
                  <FileSpreadsheet className="w-3.5 h-3.5 text-blue-700" />
                  <span>
                    Generated {sheet.canonicalName} Transactions (Showing {sheet.previewRows.length} of{' '}
                    <span className="tabular-nums">{sheet.validRowCount}</span>)
                  </span>
                </h4>
                <span className="text-xs font-semibold tabular-nums text-blue-800">
                  Total: {formatQty(sheet.sheetTotalQuantity)} L
                </span>
              </div>

              {sheet.previewRows.length === 0 ? (
                <div className="p-6 text-center text-xs text-slate-500">
                  No transactions generated on &ldquo;{sheet.matchedSheetName}&rdquo;.
                </div>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="border-b border-slate-200 bg-slate-50/70 text-slate-600 font-semibold">
                        <th className="py-2 px-3">Row</th>
                        {activeTab === 'issue' && (
                          <>
                            <th className="py-2 px-3">Date</th>
                            <th className="py-2 px-3">Category</th>
                            <th className="py-2 px-3">Description</th>
                            <th className="py-2 px-3">Equipment / Vehicle</th>
                            <th className="py-2 px-3">Eq. Code</th>
                            <th className="py-2 px-3 text-right">Quantity (L)</th>
                          </>
                        )}
                        {activeTab === 'receipt' && (
                          <>
                            <th className="py-2 px-3">Date</th>
                            <th className="py-2 px-3">Invoice / Ref</th>
                            <th className="py-2 px-3">Supplier</th>
                            <th className="py-2 px-3">Entry Type</th>
                            <th className="py-2 px-3 text-right">Quantity (L)</th>
                          </>
                        )}
                        {activeTab === 'creditNote' && (
                          <>
                            <th className="py-2 px-3">Date</th>
                            <th className="py-2 px-3">CN Number</th>
                            <th className="py-2 px-3">Receipt Ref</th>
                            <th className="py-2 px-3">Effect</th>
                            <th className="py-2 px-3 text-right">Net Qty (L)</th>
                          </>
                        )}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {sheet.previewRows.map((row, idx) => (
                        <tr key={`${row.sourceRowNumber}-${idx}`} className="hover:bg-slate-50/80">
                          <td className="py-2 px-3 tabular-nums text-slate-500">
                            #{row.sourceRowNumber}
                          </td>
                          {activeTab === 'issue' && (
                            <>
                              <td className="py-2 px-3 tabular-nums text-slate-800 whitespace-nowrap">
                                {row.values.date}
                              </td>
                              <td className="py-2 px-3 text-slate-700">
                                {row.values.category}
                              </td>
                              <td className="py-2 px-3 text-slate-700">
                                {row.values.description}
                              </td>
                              <td className="py-2 px-3 font-mono font-semibold text-slate-900">
                                {row.values.equipment}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-600">
                                {row.values.equipmentCode}
                              </td>
                              <td className="py-2 px-3 text-right tabular-nums font-semibold text-slate-900">
                                {formatQty(Number(row.values.quantity || 0))} L
                              </td>
                            </>
                          )}
                          {activeTab === 'receipt' && (
                            <>
                              <td className="py-2 px-3 tabular-nums text-slate-800 whitespace-nowrap">
                                {row.values.date}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-800">
                                {row.values.invoice}
                              </td>
                              <td className="py-2 px-3 text-slate-700">
                                {row.values.supplier}
                              </td>
                              <td className="py-2 px-3 text-slate-700">
                                {row.values.entryType}
                              </td>
                              <td className="py-2 px-3 text-right tabular-nums font-semibold text-slate-900">
                                {formatQty(Number(row.values.quantity || 0))} L
                              </td>
                            </>
                          )}
                          {activeTab === 'creditNote' && (
                            <>
                              <td className="py-2 px-3 tabular-nums text-slate-800 whitespace-nowrap">
                                {row.values.date}
                              </td>
                              <td className="py-2 px-3 font-mono text-slate-800">
                                {row.values.cnNumber}
                              </td>
                              <td className="py-2 px-3 font-mono text-blue-800">
                                {row.values.receiptRef}
                              </td>
                              <td className="py-2 px-3 text-slate-700 capitalize">
                                {row.values.effect}
                              </td>
                              <td className="py-2 px-3 text-right tabular-nums font-semibold text-slate-900">
                                {formatQty(Number(row.values.quantity || 0))} L
                              </td>
                            </>
                          )}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-4 sm:px-6 py-3.5 border-t border-slate-200 bg-slate-50/70 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div className="text-xs text-slate-600 flex items-start gap-2">
            <Info className="w-4 h-4 text-blue-700 shrink-0 mt-0.5" />
            {blockingMissingOtherSheets.length > 0 ? (
              <span className="text-red-700 font-medium">
                Select missing column(s) on{' '}
                {blockingMissingOtherSheets.map((k) => preview.sheets[k].canonicalName).join(', ')} tab to proceed.
              </span>
            ) : (
              <span>
                Data loads into temporary browser memory only (cleared on refresh). Permanent Firestore records remain untouched.
              </span>
            )}
          </div>

          <div className="flex items-center justify-end gap-2.5 shrink-0">
            <button
              type="button"
              onClick={onCancel}
              disabled={confirming}
              className="min-h-[42px] px-4 py-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 text-sm font-medium text-slate-700"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={confirming || updating || blockingMissingOtherSheets.length > 0}
              onClick={() => void onConfirmImport()}
              className="min-h-[42px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 disabled:text-slate-500 text-sm font-semibold text-white transition-colors"
            >
              {confirming
                ? 'Loading Session...'
                : `Import ${preview.totalValidRows} Generated Record${preview.totalValidRows === 1 ? '' : 's'}`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
