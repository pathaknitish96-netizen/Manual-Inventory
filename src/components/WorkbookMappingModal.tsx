import React, { useMemo, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  FileSpreadsheet,
  Grid,
  Info,
  Settings2,
  Table2,
  X,
} from 'lucide-react';
import { formatQty } from '../lib/dateFilter';
import { SHEET_FIELD_DEFINITIONS } from '../lib/dieselWorkbookProcessor';
import type {
  CanonicalSheetKey,
  ColumnMatchConfidence,
  MatrixLayoutConfig,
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

const METADATA_COLUMN_CHOICES: { value: number; label: string }[] = [
  { value: 1, label: 'Col A' },
  { value: 2, label: 'Col B' },
  { value: 3, label: 'Col C' },
  { value: 4, label: 'Col D' },
  { value: 5, label: 'Col E' },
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
  const defaultTab = useMemo<CanonicalSheetKey>(() => {
    const order: CanonicalSheetKey[] = ['issue', 'receipt', 'creditNote'];
    const uncertainTab = order.find((k) => preview.sheets[k].isUncertain);
    if (uncertainTab) return uncertainTab;
    const errorTab = order.find((k) =>
      preview.sheets[k].validationErrors.some((v) => v.severity === 'error')
    );
    if (errorTab) return errorTab;
    const matchedTab = order.find((k) => preview.sheets[k].matchedSheetName);
    return matchedTab || 'issue';
  }, [preview.fileName]); // eslint-disable-line react-hooks/exhaustive-deps

  const [activeTab, setActiveTab] = useState<CanonicalSheetKey>(defaultTab);
  const [showAdvancedMatrix, setShowAdvancedMatrix] = useState(false);
  const [showTableMapperForTab, setShowTableMapperForTab] = useState<
    Record<CanonicalSheetKey, boolean>
  >({
    receipt: false,
    issue: false,
    creditNote: false,
  });

  const sheet = preview.sheets[activeTab];
  const fieldDefs = SHEET_FIELD_DEFINITIONS[activeTab];
  const isMatrixSheet =
    sheet.detectedFormat === 'matrix' && Boolean(sheet.matrixSummary);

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
        format: 'table',
        headerRowNumber: Math.floor(nextRow),
        cols: {},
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
        format: 'table',
        cols: currentCols,
      },
    };
    void onUpdateMapping(nextConfig);
  };

  const handleMatrixConfigPatch = (patch: Partial<MatrixLayoutConfig>) => {
    const baseMatrix = preview.mappingConfig.issue.matrixConfig;
    if (!baseMatrix) return;
    const nextMatrix: MatrixLayoutConfig = {
      ...baseMatrix,
      ...patch,
    };
    const nextConfig: UniversalWorkbookMappingConfig = {
      ...preview.mappingConfig,
      issue: {
        ...preview.mappingConfig.issue,
        format: 'matrix',
        headerRowNumber: nextMatrix.dateRowNumber,
        matrixConfig: nextMatrix,
      },
    };
    void onUpdateMapping(nextConfig);
  };

  const handleSwitchFormatMode = (nextMode: 'matrix' | 'table') => {
    const currentIssue = preview.mappingConfig.issue;
    const nextConfig: UniversalWorkbookMappingConfig = {
      ...preview.mappingConfig,
      issue:
        nextMode === 'table'
          ? {
              sheetName: currentIssue.sheetName,
              headerRowNumber: 1,
              cols: {},
              format: 'table',
            }
          : {
              sheetName: currentIssue.sheetName,
              headerRowNumber: currentIssue.matrixConfig?.dateRowNumber || 5,
              cols: {},
              format: 'matrix',
            },
    };
    void onUpdateMapping(nextConfig);
  };

  const isFieldRequiredSatisfied = (
    fieldKey: string,
    required: boolean,
    requiredGroup?: string
  ) => {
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

  const mustShowTableMapper =
    !isMatrixSheet &&
    (sheet.isUncertain ||
      sheet.missingRequiredFields.length > 0 ||
      showTableMapperForTab[activeTab]);

  const { summaryTotals } = preview;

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
              <div className="flex flex-wrap items-center gap-2">
                <h3
                  id="universal-mapping-title"
                  className="text-base sm:text-lg font-bold text-slate-900"
                >
                  Transaction Table Import &amp; Verification
                </h3>
                <span
                  data-testid="detected-format-indicator"
                  className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-md border border-slate-300 bg-slate-100 text-xs font-semibold text-slate-800"
                >
                  <Table2 className="w-3.5 h-3.5" />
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
            aria-label="Close workbook preview"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        {/* Pre-Import Totals & Status Strip */}
        <div className="px-4 sm:px-6 pt-3 space-y-3">
          {preview.hasUncertainty ? (
            <div className="rounded-lg border border-amber-300 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-950 flex items-start gap-2.5">
              <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
              <div>
                <span className="font-semibold">
                  Confirmation needed on one or more sheets.
                </span>{' '}
                Review the highlighted tab below to assign missing worksheets or columns before importing.
              </div>
            </div>
          ) : (
            <div className="rounded-lg border border-emerald-200 bg-emerald-50 px-3.5 py-2.5 text-xs text-emerald-950 flex items-start gap-2.5">
              <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              <div>
                <span className="font-semibold">
                  {preview.sheets.issue.detectedFormat === 'matrix'
                    ? 'Monthly Diesel Issue matrix & workbook sheets recognized automatically.'
                    : 'Workbook sheets and columns detected automatically.'}
                </span>{' '}
                Review the totals and generated transactions below, then click Import to load into your temporary session.
              </div>
            </div>
          )}

          {/* Workbook Pre-Import Totals Grid */}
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
                − Issued ({preview.sheets.issue.validRowCount} tx)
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

        {/* Sheet Selector Tabs */}
        <div className="px-4 sm:px-6 pt-3 border-b border-slate-200 flex items-center gap-2 overflow-x-auto">
          {SHEET_TABS.map((t) => {
            const info = preview.sheets[t.key];
            const active = activeTab === t.key;
            const errCount = info.validationErrors.filter(
              (v) => v.severity === 'error'
            ).length;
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
                    ({info.detectedFormat === 'matrix' ? 'Matrix · ' : ''}
                    {info.validRowCount} rows · {formatQty(info.sheetTotalQuantity)} L)
                  </span>
                ) : (
                  <span className="text-[11px] font-normal text-slate-400">
                    (Skipped)
                  </span>
                )}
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
        <div className="flex-1 overflow-y-auto px-4 sm:px-6 py-4 space-y-4">
          {!sheet.matchedSheetName ? (
            <div className="rounded-xl border border-slate-200 bg-slate-50/60 p-5 space-y-3">
              <p className="text-sm text-slate-700 font-medium">
                No worksheet is currently assigned to <strong>{sheet.canonicalName}</strong>.
              </p>
              <div className="max-w-sm">
                <label
                  htmlFor="map-missing-sheet-select"
                  className="block text-xs font-semibold text-slate-700 mb-1"
                >
                  Select Excel Worksheet (Optional)
                </label>
                <select
                  id="map-missing-sheet-select"
                  disabled={updating || confirming}
                  value=""
                  onChange={(e) => handleSheetChange(e.target.value)}
                  className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm text-slate-900"
                >
                  <option value="">(Skip {sheet.canonicalName})</option>
                  {preview.worksheetNames.map((name) => (
                    <option key={name} value={name}>
                      {name} ({preview.worksheetRowCounts[name] ?? 0} rows)
                    </option>
                  ))}
                </select>
              </div>
            </div>
          ) : (
            <>
              {/* Matrix Issue Auto-Detection Card OR Flat Table Summary/Mapper */}
              {isMatrixSheet && sheet.matrixSummary ? (
                <div className="border border-blue-200 bg-blue-50/40 rounded-xl overflow-hidden">
                  <div className="px-4 py-3 border-b border-blue-200/80 flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2.5">
                      <Grid className="w-4 h-4 text-blue-700 shrink-0" />
                      <div>
                        <h4 className="text-xs sm:text-sm font-bold text-slate-900">
                          Monthly Diesel Issue Matrix Detected — Tab &ldquo;{sheet.matchedSheetName}&rdquo;
                        </h4>
                        <p className="text-[11px] text-slate-600">
                          Dates read horizontally from Row {sheet.matrixSummary.dateRowNumber} ({sheet.matrixSummary.dateRangeLabel}); valid daily cells convert directly into issue transactions without requiring separate Date/Quantity dropdowns.
                        </p>
                      </div>
                    </div>

                    <button
                      type="button"
                      onClick={() => setShowAdvancedMatrix((v) => !v)}
                      className="min-h-[34px] inline-flex items-center gap-1.5 rounded-lg border border-blue-200 bg-white hover:bg-blue-50 px-3 py-1 text-xs font-semibold text-blue-800"
                    >
                      <Settings2 className="w-3.5 h-3.5" />
                      <span>Adjust Matrix Options</span>
                      {showAdvancedMatrix ? (
                        <ChevronUp className="w-3.5 h-3.5" />
                      ) : (
                        <ChevronDown className="w-3.5 h-3.5" />
                      )}
                    </button>
                  </div>

                  {/* Detected Matrix Layout Facts */}
                  <div className="p-4 grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs bg-white/70">
                    <div>
                      <span className="text-[11px] text-slate-500 block">Horizontal Date Row</span>
                      <span className="font-semibold text-slate-900 tabular-nums">
                        Row {sheet.matrixSummary.dateRowNumber} ({sheet.matrixSummary.dateRangeLabel} · {sheet.matrixSummary.dateColumnsCount} days)
                      </span>
                      <span className="block text-[11px] text-slate-500 tabular-nums">
                        {sheet.matrixSummary.startDate} to {sheet.matrixSummary.endDate}
                      </span>
                    </div>
                    <div>
                      <span className="text-[11px] text-slate-500 block">Equipment / Vehicle</span>
                      <span className="font-semibold font-mono text-slate-900">
                        Col {sheet.matrixSummary.equipmentVehicleColLetter}
                      </span>
                      <span className="block text-[11px] text-slate-500">
                        Eq. Code: Col {sheet.matrixSummary.equipmentCodeColLetter} · Desc: Col {sheet.matrixSummary.descriptionColLetter}
                      </span>
                    </div>
                    <div>
                      <span className="text-[11px] text-slate-500 block">Categories &amp; Filtering</span>
                      <span className="font-semibold text-slate-900">
                        {sheet.matrixSummary.categoriesDetected.length > 0
                          ? sheet.matrixSummary.categoriesDetected.join(', ')
                          : 'Unsectioned'}
                      </span>
                      <span className="block text-[11px] text-slate-500 tabular-nums">
                        {sheet.matrixSummary.ignoredRowsCount} heading/summary/blank rows ignored
                      </span>
                    </div>
                    <div>
                      <span className="text-[11px] text-slate-500 block">Generated Issue Total</span>
                      <span className="font-bold text-sm text-blue-800 tabular-nums">
                        {formatQty(sheet.matrixSummary.totalQuantity)} L
                      </span>
                      <span className="block text-[11px] text-slate-500 tabular-nums">
                        {sheet.validRowCount} daily issue transactions
                      </span>
                    </div>
                  </div>

                  {/* Collapsed Matrix Adjustment Drawer */}
                  {showAdvancedMatrix && (
                    <div className="p-4 border-t border-blue-200/80 bg-slate-50 space-y-3">
                      <div className="grid grid-cols-1 sm:grid-cols-3 lg:grid-cols-5 gap-3 text-xs">
                        <div>
                          <label
                            htmlFor="matrix-sheet-select"
                            className="block font-semibold text-slate-700 mb-1"
                          >
                            Worksheet Tab
                          </label>
                          <select
                            id="matrix-sheet-select"
                            disabled={updating || confirming}
                            value={sheet.matchedSheetName || ''}
                            onChange={(e) => handleSheetChange(e.target.value)}
                            className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900"
                          >
                            <option value="">(Skip ISSUE)</option>
                            {preview.worksheetNames.map((name) => (
                              <option key={name} value={name}>
                                {name}
                              </option>
                            ))}
                          </select>
                        </div>

                        <div>
                          <label
                            htmlFor="matrix-date-row"
                            className="block font-semibold text-slate-700 mb-1"
                          >
                            Date Row #
                          </label>
                          <input
                            id="matrix-date-row"
                            type="number"
                            min={1}
                            max={Math.max(1, sheetMaxRows)}
                            disabled={updating || confirming}
                            value={preview.mappingConfig.issue.matrixConfig?.dateRowNumber || 5}
                            onChange={(e) =>
                              handleMatrixConfigPatch({
                                dateRowNumber: Math.max(1, Number(e.target.value) || 5),
                              })
                            }
                            className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs tabular-nums font-semibold text-slate-900"
                          />
                        </div>

                        <div>
                          <label
                            htmlFor="matrix-desc-col"
                            className="block font-semibold text-slate-700 mb-1"
                          >
                            Description Col
                          </label>
                          <select
                            id="matrix-desc-col"
                            disabled={updating || confirming}
                            value={preview.mappingConfig.issue.matrixConfig?.descriptionCol ?? 2}
                            onChange={(e) =>
                              handleMatrixConfigPatch({
                                descriptionCol: e.target.value ? Number(e.target.value) : null,
                              })
                            }
                            className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900"
                          >
                            <option value="">(None)</option>
                            {METADATA_COLUMN_CHOICES.map((opt) => (
                              <option key={opt.value} value={opt.value}>
                                {opt.label}
                              </option>
                            ))}
                          </select>
                        </div>

                        <div>
                          <label
                            htmlFor="matrix-eqveh-col"
                            className="block font-semibold text-slate-700 mb-1"
                          >
                            Equipment / Vehicle Col
                          </label>
                          <select
                            id="matrix-eqveh-col"
                            disabled={updating || confirming}
                            value={preview.mappingConfig.issue.matrixConfig?.equipmentVehicleCol ?? 3}
                            onChange={(e) =>
                              handleMatrixConfigPatch({
                                equipmentVehicleCol: Number(e.target.value) || 3,
                              })
                            }
                            className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900"
                          >
                            {METADATA_COLUMN_CHOICES.map((opt) => (
                              <option key={opt.value} value={opt.value}>
                                {opt.label}
                              </option>
                            ))}
                          </select>
                        </div>

                        <div>
                          <label
                            htmlFor="matrix-eqcode-col"
                            className="block font-semibold text-slate-700 mb-1"
                          >
                            Equipment Code Col
                          </label>
                          <select
                            id="matrix-eqcode-col"
                            disabled={updating || confirming}
                            value={preview.mappingConfig.issue.matrixConfig?.equipmentCodeCol ?? 4}
                            onChange={(e) =>
                              handleMatrixConfigPatch({
                                equipmentCodeCol: e.target.value ? Number(e.target.value) : null,
                              })
                            }
                            className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-900"
                          >
                            <option value="">(None)</option>
                            {METADATA_COLUMN_CHOICES.map((opt) => (
                              <option key={opt.value} value={opt.value}>
                                {opt.label}
                              </option>
                            ))}
                          </select>
                        </div>
                      </div>

                      <div className="flex items-center justify-between gap-2 pt-1">
                        <span className="text-[11px] text-slate-500">
                          Need row-by-row transaction columns instead of daily date columns?
                        </span>
                        <button
                          type="button"
                          disabled={updating || confirming}
                          onClick={() => handleSwitchFormatMode('table')}
                          className="min-h-[34px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 px-3 py-1 text-xs font-medium text-slate-700"
                        >
                          <Table2 className="w-3.5 h-3.5" />
                          <span>Switch to Flat Transaction Table</span>
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              ) : (
                <>
                  {/* Compact Auto-Detected Table Banner (or expanded when uncertain/user requests) */}
                  <div className="border border-slate-200 rounded-xl bg-slate-50/70 px-4 py-3 flex flex-wrap items-center justify-between gap-3">
                    <div className="flex items-center gap-2.5 min-w-0">
                      <Table2 className="w-4 h-4 text-blue-700 shrink-0" />
                      <div className="min-w-0">
                        <p className="text-xs sm:text-sm font-semibold text-slate-900 truncate">
                          Transaction Table — Tab &ldquo;{sheet.matchedSheetName}&rdquo; (Header Row {sheet.headerRowNumber})
                        </p>
                        <p className="text-[11px] text-slate-600 truncate">
                          {Object.entries(sheet.detectedColumnLabels).length > 0
                            ? Object.entries(sheet.detectedColumnLabels)
                                .map(([k, v]) => `${k}: ${v}`)
                                .join(' · ')
                            : 'Select columns below'}
                        </p>
                      </div>
                    </div>

                    <div className="flex items-center gap-2">
                      {activeTab === 'issue' && (
                        <button
                          type="button"
                          disabled={updating || confirming}
                          onClick={() => handleSwitchFormatMode('matrix')}
                          className="min-h-[34px] inline-flex items-center gap-1.5 rounded-lg border border-blue-200 bg-blue-50 hover:bg-blue-100 px-3 py-1 text-xs font-semibold text-blue-800"
                        >
                          <Grid className="w-3.5 h-3.5" />
                          <span>Auto-Detect Daily Matrix</span>
                        </button>
                      )}
                      {!sheet.isUncertain && sheet.missingRequiredFields.length === 0 && (
                        <button
                          type="button"
                          onClick={() =>
                            setShowTableMapperForTab((prev) => ({
                              ...prev,
                              [activeTab]: !prev[activeTab],
                            }))
                          }
                          className="min-h-[34px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3 py-1 text-xs font-medium text-slate-700"
                        >
                          <Settings2 className="w-3.5 h-3.5" />
                          <span>
                            {mustShowTableMapper ? 'Hide Column Mapping' : 'Adjust Column Mapping'}
                          </span>
                        </button>
                      )}
                    </div>
                  </div>

                  {/* Manual Column Mapping Panel — Only Shown When Uncertain OR User Toggled It Open */}
                  {mustShowTableMapper && (
                    <div className="space-y-4">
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
                            <option value="">
                              (Not Included — Skip {sheet.canonicalName})
                            </option>
                            {preview.worksheetNames.map((name) => (
                              <option key={name} value={name}>
                                {name} ({preview.worksheetRowCounts[name] ?? 0} rows)
                              </option>
                            ))}
                          </select>
                          {sheet.isSheetUncertain && sheet.matchedSheetName && (
                            <p className="text-[11px] text-amber-800 mt-1">
                              Matched tab &ldquo;{sheet.matchedSheetName}&rdquo; by column content — verify this is the right sheet.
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
                              onChange={(e) =>
                                handleHeaderRowChange(Number(e.target.value))
                              }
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
                                    className={
                                      !satisfied ? 'bg-red-50/40' : 'hover:bg-slate-50/70'
                                    }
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
                                          {satisfied
                                            ? 'Optional (Not Mapped)'
                                            : 'Missing Required Column'}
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
                    </div>
                  )}
                </>
              )}

              {/* Validation Errors / Warnings Before Processing */}
              {sheet.validationErrors.length > 0 && (
                <div className="border border-red-200 bg-red-50/70 rounded-xl p-3.5 space-y-2">
                  <div className="flex items-center gap-2 text-xs font-bold text-red-900">
                    <AlertCircle className="w-4 h-4 text-red-700 shrink-0" />
                    <span>
                      Validation Issues on {sheet.canonicalName} ({sheet.validationErrors.length}) — invalid cells/rows will be skipped
                    </span>
                  </div>
                  <ul className="max-h-36 overflow-y-auto space-y-1 text-xs text-red-900 list-disc list-inside">
                    {sheet.validationErrors.map((err, idx) => (
                      <li key={idx}>{err.message}</li>
                    ))}
                  </ul>
                </div>
              )}

              {/* Generated Records & Sheet Total Preview */}
              <div className="border border-slate-200 rounded-xl overflow-hidden">
                <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2">
                  <h4 className="text-xs font-bold uppercase tracking-wide text-slate-700">
                    Generated {sheet.canonicalName} Records (Showing {sheet.previewRows.length} of{' '}
                    <span className="tabular-nums">{sheet.validRowCount}</span> valid transactions)
                  </h4>
                  <span className="text-xs font-semibold tabular-nums text-blue-800">
                    Sheet Total: {formatQty(sheet.sheetTotalQuantity)} L
                  </span>
                </div>

                {sheet.previewRows.length === 0 ? (
                  <div className="p-6 text-center text-xs text-slate-500">
                    No valid {sheet.canonicalName.toLowerCase()} records generated from &ldquo;{sheet.matchedSheetName}&rdquo;.
                  </div>
                ) : (
                  <div className="overflow-x-auto">
                    <table className="w-full text-left border-collapse text-xs">
                      <thead>
                        <tr className="border-b border-slate-200 bg-slate-50/70 text-slate-600 font-semibold">
                          <th className="py-2 px-3">Row</th>
                          {activeTab === 'receipt' && (
                            <>
                              <th className="py-2 px-3">Date</th>
                              <th className="py-2 px-3">Invoice / Ref</th>
                              <th className="py-2 px-3">Supplier</th>
                              <th className="py-2 px-3">Entry Type</th>
                              <th className="py-2 px-3 text-right">Quantity (L)</th>
                            </>
                          )}
                          {activeTab === 'issue' && isMatrixSheet && (
                            <>
                              <th className="py-2 px-3">Date</th>
                              <th className="py-2 px-3">Category</th>
                              <th className="py-2 px-3">Description</th>
                              <th className="py-2 px-3">Equipment / Vehicle</th>
                              <th className="py-2 px-3">Eq. Code</th>
                              <th className="py-2 px-3 text-right">Quantity (L)</th>
                            </>
                          )}
                          {activeTab === 'issue' && !isMatrixSheet && (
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
                        {sheet.previewRows.map((row, idx) => (
                          <tr
                            key={`${row.sourceRowNumber}-${idx}`}
                            className="hover:bg-slate-50/80"
                          >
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
                            {activeTab === 'issue' && isMatrixSheet && (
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
                            {activeTab === 'issue' && !isMatrixSheet && (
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
                Data loads into temporary browser memory only (cleared on refresh). Permanent Firestore records are not modified.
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
                : `Import ${preview.totalValidRows} Generated Record${preview.totalValidRows === 1 ? '' : 's'}`}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
