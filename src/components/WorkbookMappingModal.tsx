import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  FileSpreadsheet,
  Info,
  X,
} from 'lucide-react';
import { formatQty } from '../lib/dateFilter';
import { SHEET_FIELD_DEFINITIONS } from '../lib/dieselWorkbookProcessor';
import type {
  CanonicalSheetKey,
  ColumnMatchConfidence,
  UniversalWorkbookMappingConfig,
  WorkbookInspectionPreview,
} from '../types/inventory';

interface WorkbookMappingModalProps {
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

function formatConfidenceLabel(conf: ColumnMatchConfidence): string {
  switch (conf) {
    case 'exact':
      return 'Exact Header Match';
    case 'synonym':
      return 'Auto-Detected (Synonym / Language)';
    case 'remembered':
      return 'Remembered (This Session)';
    case 'manual':
      return 'Manually Selected';
    case 'missing':
      return 'Not Detected';
  }
}

export const WorkbookMappingModal: React.FC<WorkbookMappingModalProps> = ({
  preview,
  updating,
  confirming,
  onUpdateMapping,
  onConfirmImport,
  onCancel,
}) => {
  // Default to the first tab that is uncertain or has errors, else ISSUE if present, else RECEIPT
  const defaultTab = useMemo<CanonicalSheetKey>(() => {
    const order: CanonicalSheetKey[] = ['issue', 'receipt', 'creditNote'];
    const uncertainTab = order.find((k) => preview.sheets[k].isUncertain);
    if (uncertainTab) return uncertainTab;
    const errorTab = order.find(
      (k) => preview.sheets[k].validationErrors.some((v) => v.severity === 'error')
    );
    if (errorTab) return errorTab;
    const matchedTab = order.find((k) => preview.sheets[k].matchedSheetName);
    return matchedTab || 'issue';
  }, [preview.fileName]); // eslint-disable-line react-hooks/exhaustive-deps

  const [activeTab, setActiveTab] = useState<CanonicalSheetKey>(defaultTab);
  const sheet = preview.sheets[activeTab];
  const fieldDefs = SHEET_FIELD_DEFINITIONS[activeTab];

  const blockingMissingSheets = SHEET_TABS.filter(
    (t) =>
      preview.sheets[t.key].matchedSheetName !== null &&
      preview.sheets[t.key].missingRequiredFields.length > 0
  );

  const handleSheetChange = (nextSheetName: string) => {
    const nextConfig: UniversalWorkbookMappingConfig = {
      ...preview.mappingConfig,
      [activeTab]: {
        sheetName: nextSheetName || null,
        headerRowNumber: 1,
        cols: {},
      },
    };
    if (nextSheetName) {
      (['receipt', 'issue', 'creditNote'] as CanonicalSheetKey[]).forEach((k) => {
        if (
          k !== activeTab &&
          nextConfig[k].sheetName === nextSheetName &&
          (preview.sheets[k].isSheetUncertain ||
            preview.sheets[k].missingRequiredFields.length > 0)
        ) {
          nextConfig[k] = { sheetName: null, headerRowNumber: 1, cols: {} };
        }
      });
    }
    void onUpdateMapping(nextConfig);
  };

  const handleHeaderRowChange = (nextRow: number) => {
    if (!Number.isFinite(nextRow) || nextRow < 1) return;
    const nextConfig: UniversalWorkbookMappingConfig = {
      ...preview.mappingConfig,
      [activeTab]: {
        ...preview.mappingConfig[activeTab],
        headerRowNumber: Math.floor(nextRow),
        cols: {}, // Re-auto-detect columns at the new header row
      },
    };
    void onUpdateMapping(nextConfig);
  };

  const handleFieldColumnChange = (fieldKey: string, colVal: string) => {
    const colIdx = colVal ? Number(colVal) : null;
    const currentCols = { ...preview.mappingConfig[activeTab].cols };
    currentCols[fieldKey] = colIdx;

    const nextConfig: UniversalWorkbookMappingConfig = {
      ...preview.mappingConfig,
      [activeTab]: {
        ...preview.mappingConfig[activeTab],
        cols: currentCols,
      },
    };
    void onUpdateMapping(nextConfig);
  };

  const isFieldRequiredSatisfied = (fieldKey: string, required: boolean, requiredGroup?: string) => {
    if (!required) return true;
    if (requiredGroup === 'asset') {
      return Boolean(
        sheet.fieldMappings.combinedEqVeh ||
          sheet.fieldMappings.equipment ||
          sheet.fieldMappings.vehicle
      );
    }
    if (requiredGroup === 'value') {
      return Boolean(sheet.fieldMappings.quantity || sheet.fieldMappings.amount);
    }
    return Boolean(sheet.fieldMappings[fieldKey]);
  };

  const sheetMaxRows = sheet.matchedSheetName
    ? preview.worksheetRowCounts[sheet.matchedSheetName] || 50
    : 50;

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/60 flex items-center justify-center p-2 sm:p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="universal-mapping-title"
    >
      <div className="bg-white border border-slate-200 rounded-xl shadow-2xl w-full max-w-5xl max-h-[94vh] flex flex-col overflow-hidden">
        {/* Modal Header */}
        <div className="px-4 sm:px-6 py-4 border-b border-slate-200 flex items-start justify-between gap-3 bg-slate-50/70">
          <div className="flex items-start gap-3 min-w-0">
            <div className="w-10 h-10 rounded-lg bg-blue-50 border border-blue-200 text-blue-700 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div className="min-w-0">
              <h3
                id="universal-mapping-title"
                className="text-base sm:text-lg font-bold text-slate-900 truncate"
              >
                Verify Excel Column Mapping &amp; Preview
              </h3>
              <p className="text-xs text-slate-600 mt-0.5 truncate">
                <span className="font-mono font-medium text-slate-800">
                  {preview.fileName}
                </span>{' '}
                · <span className="tabular-nums font-semibold text-emerald-700">{preview.totalValidRows} valid records</span>
                {preview.totalValidationErrors > 0 && (
                  <>
                    {' '}
                    ·{' '}
                    <span className="tabular-nums font-semibold text-red-700">
                      {preview.totalValidationErrors} row error(s)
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
            aria-label="Close mapping preview"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Status Callout */}
        <div className="px-4 sm:px-6 pt-3">
          {preview.hasUncertainty ? (
            <div className="rounded-lg border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-950 flex items-start gap-2.5">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <div>
                <span className="font-semibold">
                  Automatic detection needs your confirmation.
                </span>{' '}
                Select the worksheet tab, header row, or missing columns below. Manual selections are remembered for this browser session only.
              </div>
            </div>
          ) : (
            <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs text-emerald-950 flex items-start gap-2.5">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              <div>
                <span className="font-semibold">
                  Columns matched automatically.
                </span>{' '}
                Review the mapped records and any validation messages below before loading into your temporary browser session.
              </div>
            </div>
          )}
        </div>

        {/* Sheet Selector Tabs */}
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
                <span className="text-[11px] font-normal tabular-nums text-slate-500">
                  {info.matchedSheetName
                    ? `(${info.validRowCount} valid)`
                    : '(Skipped)'}
                </span>
                {(info.isUncertain || errCount > 0) && (
                  <AlertCircle
                    className={`w-3.5 h-3.5 shrink-0 ${
                      info.missingRequiredFields.length > 0 || errCount > 0
                        ? 'text-red-600'
                        : 'text-amber-600'
                    }`}
                  />
                )}
              </button>
            );
          })}
        </div>

        {/* Modal Body */}
        <div className="flex-1 overflow-y-auto px-4 sm:px-6 py-4 space-y-5">
          {/* Worksheet & Header Row Controls */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5 bg-slate-50 border border-slate-200 rounded-xl p-3.5">
            <div>
              <label
                htmlFor="map-worksheet-select"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Excel Worksheet for {sheet.canonicalName}
              </label>
              <select
                id="map-worksheet-select"
                disabled={updating || confirming}
                value={sheet.matchedSheetName || ''}
                onChange={(e) => handleSheetChange(e.target.value)}
                className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm font-medium text-slate-900 focus:border-blue-600 focus:outline-none"
              >
                <option value="">(Not Included — Skip {sheet.canonicalName})</option>
                {preview.worksheetNames.map((name) => (
                  <option key={name} value={name}>
                    {name} ({preview.worksheetRowCounts[name] ?? 0} rows)
                  </option>
                ))}
              </select>
              {sheet.isSheetUncertain && sheet.matchedSheetName && (
                <p className="text-[11px] text-amber-800 mt-1">
                  Matched tab "{sheet.matchedSheetName}" by column content — verify this is the right sheet.
                </p>
              )}
            </div>

            <div>
              <label
                htmlFor="map-header-row-input"
                className="block text-xs font-semibold text-slate-700 mb-1"
              >
                Header Row Position (Row #)
              </label>
              <div className="flex items-center gap-2">
                <input
                  id="map-header-row-input"
                  type="number"
                  min={1}
                  max={Math.max(1, sheetMaxRows)}
                  disabled={!sheet.matchedSheetName || updating || confirming}
                  value={sheet.headerRowNumber}
                  onChange={(e) => handleHeaderRowChange(Number(e.target.value))}
                  className="w-28 min-h-[42px] rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm tabular-nums font-semibold text-slate-900 focus:border-blue-600 focus:outline-none disabled:bg-slate-100"
                />
                <span className="text-xs text-slate-500">
                  {sheet.detectedHeaderRowNumber
                    ? `Auto-detected at Row ${sheet.detectedHeaderRowNumber}`
                    : 'Adjust if headers start on another row'}
                </span>
              </div>
            </div>
          </div>

          {!sheet.matchedSheetName ? (
            <div className="rounded-xl border border-slate-200 bg-slate-50/50 p-6 text-center text-sm text-slate-600">
              No worksheet is currently assigned to <strong>{sheet.canonicalName}</strong>. Choose a sheet above if this workbook contains {sheet.canonicalName.toLowerCase()} records, or leave skipped.
            </div>
          ) : (
            <>
              {/* Column Mapping Table (Required Field | Detected Excel Column | Dropdown) */}
              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between gap-2">
                  <h4 className="text-xs font-bold uppercase tracking-wide text-slate-700">
                    Column Mapping ({sheet.availableColumns.length} columns found on Row {sheet.headerRowNumber})
                  </h4>
                  {updating && (
                    <span className="text-xs text-blue-700 font-medium">
                      Refreshing preview...
                    </span>
                  )}
                </div>

                {/* Mobile Cards for Field Mapping */}
                <div className="md:hidden divide-y divide-slate-100">
                  {fieldDefs.map((def) => {
                    const mappedColIdx = sheet.fieldMappings[def.key] ?? null;
                    const conf = sheet.confidenceByField[def.key] || 'missing';
                    const satisfied = isFieldRequiredSatisfied(
                      def.key,
                      def.required,
                      def.requiredGroup
                    );
                    const label = sheet.detectedColumnLabels[def.key];

                    return (
                      <div key={def.key} className="p-3.5 space-y-2">
                        <div className="flex items-start justify-between gap-2">
                          <div>
                            <p className="text-sm font-semibold text-slate-900">
                              {def.label}{' '}
                              {def.required && (
                                <span className="text-red-600 text-xs font-bold">*</span>
                              )}
                            </p>
                            {def.hint && (
                              <p className="text-[11px] text-slate-500">{def.hint}</p>
                            )}
                          </div>
                          <span
                            className={`text-[11px] font-medium ${
                              mappedColIdx
                                ? 'text-emerald-700'
                                : satisfied
                                  ? 'text-slate-500'
                                  : 'text-red-700'
                            }`}
                          >
                            {label ? `Mapped: ${label}` : 'Not Mapped'}
                          </span>
                        </div>

                        <select
                          aria-label={`Excel column for ${def.label}`}
                          disabled={updating || confirming}
                          value={mappedColIdx ?? ''}
                          onChange={(e) =>
                            handleFieldColumnChange(def.key, e.target.value)
                          }
                          className={`w-full min-h-[42px] rounded-lg border px-3 py-2 text-sm bg-white focus:outline-none ${
                            !satisfied
                              ? 'border-red-400 text-slate-900 focus:border-red-600'
                              : 'border-slate-300 text-slate-900 focus:border-blue-600'
                          }`}
                        >
                          <option value="">(Not Mapped)</option>
                          {sheet.availableColumns.map((col) => (
                            <option key={col.colIndex} value={col.colIndex}>
                              Col {col.colLetter}: {col.headerText}
                              {col.sampleValues.length > 0
                                ? ` — e.g. "${col.sampleValues[0]}"`
                                : ''}
                            </option>
                          ))}
                        </select>
                        <p className="text-[11px] text-slate-500">
                          {formatConfidenceLabel(conf)}
                        </p>
                      </div>
                    );
                  })}
                </div>

                {/* Desktop Table for Field Mapping */}
                <div className="hidden md:block overflow-x-auto">
                  <table className="w-full text-left border-collapse text-sm">
                    <thead>
                      <tr className="border-b border-slate-200 bg-slate-50/70 text-xs font-semibold text-slate-600">
                        <th className="py-2.5 px-4">Required / Target Field</th>
                        <th className="py-2.5 px-4">Detected Excel Column</th>
                        <th className="py-2.5 px-4 w-[44%]">Select Correct Column</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {fieldDefs.map((def) => {
                        const mappedColIdx = sheet.fieldMappings[def.key] ?? null;
                        const conf = sheet.confidenceByField[def.key] || 'missing';
                        const satisfied = isFieldRequiredSatisfied(
                          def.key,
                          def.required,
                          def.requiredGroup
                        );
                        const detectedLabel = sheet.detectedColumnLabels[def.key];

                        return (
                          <tr
                            key={def.key}
                            className={!satisfied ? 'bg-red-50/40' : 'hover:bg-slate-50/70'}
                          >
                            <td className="py-2.5 px-4">
                              <div className="font-semibold text-slate-900">
                                {def.label}{' '}
                                {def.required && (
                                  <span className="text-red-600 font-bold">*</span>
                                )}
                              </div>
                              {def.hint && (
                                <div className="text-[11px] text-slate-500 mt-0.5">
                                  {def.hint}
                                </div>
                              )}
                            </td>

                            <td className="py-2.5 px-4">
                              {mappedColIdx ? (
                                <div>
                                  <div className="font-mono font-semibold text-slate-900">
                                    {detectedLabel}
                                  </div>
                                  <div className="text-[11px] text-emerald-700 mt-0.5">
                                    {formatConfidenceLabel(conf)}
                                  </div>
                                </div>
                              ) : (
                                <span
                                  className={`font-medium ${
                                    satisfied ? 'text-slate-500' : 'text-red-700'
                                  }`}
                                >
                                  {satisfied ? 'Optional (Not Mapped)' : 'Missing Required Column'}
                                </span>
                              )}
                            </td>

                            <td className="py-2.5 px-4">
                              <select
                                aria-label={`Excel column for ${def.label}`}
                                disabled={updating || confirming}
                                value={mappedColIdx ?? ''}
                                onChange={(e) =>
                                  handleFieldColumnChange(def.key, e.target.value)
                                }
                                className={`w-full min-h-[38px] rounded-lg border px-2.5 py-1.5 text-xs bg-white focus:outline-none ${
                                  !satisfied
                                    ? 'border-red-400 focus:border-red-600'
                                    : 'border-slate-300 focus:border-blue-600'
                                }`}
                              >
                                <option value="">(Not Mapped)</option>
                                {sheet.availableColumns.map((col) => (
                                  <option key={col.colIndex} value={col.colIndex}>
                                    Col {col.colLetter}: {col.headerText}
                                    {col.sampleValues.length > 0
                                      ? ` — e.g. "${col.sampleValues[0]}"`
                                      : ''}
                                  </option>
                                ))}
                              </select>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>

              {/* Validation Errors / Warnings Before Processing */}
              {sheet.validationErrors.length > 0 && (
                <div className="border border-red-200 bg-red-50/70 rounded-xl p-3.5 space-y-2">
                  <div className="flex items-center gap-2 text-xs font-bold text-red-900">
                    <AlertCircle className="w-4 h-4 text-red-700 shrink-0" />
                    <span>
                      Validation Issues on {sheet.canonicalName} ({sheet.validationErrors.length}) — invalid rows will be skipped, never guessed
                    </span>
                  </div>
                  <ul className="max-h-36 overflow-y-auto space-y-1 text-xs text-red-900 list-disc list-inside">
                    {sheet.validationErrors.map((err, idx) => (
                      <li key={idx}>{err.message}</li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Preview Mapped Records */}
              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                  <h4 className="text-xs font-bold uppercase tracking-wide text-slate-700">
                    Mapped Records Preview (Showing {sheet.previewRows.length} of{' '}
                    <span className="tabular-nums">{sheet.validRowCount}</span> valid rows)
                  </h4>
                  <span className="text-[11px] text-slate-500">
                    Non-empty rows scanned: <strong className="tabular-nums">{sheet.totalCandidateRows}</strong>
                  </span>
                </div>

                {sheet.previewRows.length === 0 ? (
                  <div className="p-6 text-center text-xs text-slate-500">
                    No valid {sheet.canonicalName.toLowerCase()} records matched with the current column mapping and header row.
                  </div>
                ) : (
                  <div className="overflow-x-auto">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead>
                        <tr className="border-b border-slate-200 bg-slate-50/70 text-slate-600 font-semibold">
                          <th className="py-2 px-3">Excel Row</th>
                          {activeTab === 'receipt' && (
                            <>
                              <th className="py-2 px-3">Date</th>
                              <th className="py-2 px-3">Invoice / Ref</th>
                              <th className="py-2 px-3">Supplier</th>
                              <th className="py-2 px-3">Type</th>
                              <th className="py-2 px-3 text-right">Quantity (L)</th>
                            </>
                          )}
                          {activeTab === 'issue' && (
                            <>
                              <th className="py-2 px-3">Date</th>
                              <th className="py-2 px-3">Equipment No.</th>
                              <th className="py-2 px-3">Vehicle No.</th>
                              <th className="py-2 px-3">Meter</th>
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
                        {sheet.previewRows.map((row) => (
                          <tr key={row.sourceRowNumber} className="hover:bg-slate-50/80">
                            <td className="py-2 px-3 tabular-nums text-slate-500">
                              #{row.sourceRowNumber}
                            </td>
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
                            {activeTab === 'issue' && (
                              <>
                                <td className="py-2 px-3 tabular-nums text-slate-800 whitespace-nowrap">
                                  {row.values.date}
                                </td>
                                <td className="py-2 px-3 font-mono font-semibold text-slate-900">
                                  {row.values.equipment}
                                </td>
                                <td className="py-2 px-3 font-mono text-slate-700">
                                  {row.values.vehicle}
                                </td>
                                <td className="py-2 px-3 text-slate-600">
                                  {row.values.meter}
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
            </>
          )}
        </div>

        {/* Footer */}
        <div className="px-4 sm:px-6 py-3.5 border-t border-slate-200 bg-slate-50/70 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
          <div className="text-xs text-slate-600 flex items-start gap-2">
            <Info className="w-4 h-4 text-blue-700 shrink-0 mt-0.5" />
            {blockingMissingSheets.length > 0 ? (
              <span className="text-red-700 font-medium">
                Map missing required column(s) in{' '}
                {blockingMissingSheets.map((s) => s.label).join(', ')} — or set the worksheet dropdown to (Not Included) to skip it.
              </span>
            ) : (
              <span>
                Data loads into temporary browser memory only (cleared on page refresh). Manual column choices are remembered for this session.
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
              disabled={confirming || updating || blockingMissingSheets.length > 0}
              onClick={() => void onConfirmImport()}
              className="min-h-[42px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 disabled:text-slate-500 text-sm font-semibold text-white transition-colors"
            >
              {confirming
                ? 'Loading Session...'
                : `Import ${preview.totalValidRows} Valid Record${preview.totalValidRows === 1 ? '' : 's'}`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
