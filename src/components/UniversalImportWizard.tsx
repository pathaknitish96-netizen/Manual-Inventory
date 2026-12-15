import React, { useEffect, useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertTriangle,
  BookmarkCheck,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Info,
  Layers,
  Save,
  ShieldCheck,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { generateId, todayISO } from '../lib/dateFilter';
import {
  deleteCustomImportTemplate,
  getTemplatesForModule,
  saveCustomImportTemplate,
  type SavedImportTemplate,
} from '../lib/importTemplatesStore';
import {
  applySavedTemplateToColumns,
  cellToCleanString,
  detectColumnsAndAutoMap,
  evaluateDynamicImport,
  IMPORT_MODULE_CONFIGS,
  readWorkbookSheets,
  type DetectedColumn,
  type EvaluatedImportRow,
  type ImportModule,
  type ParsedSheetGrid,
  type TargetFieldKey,
} from '../lib/universalImporter';
import {
  deleteSharedImportTemplate,
  publishSharedImportTemplate,
  universalImportDiesel,
  universalImportEmployees,
  universalImportEquipmentVehicles,
  universalImportMaterials,
  universalImportMaterialStock,
  type ImportSummary,
} from '../services/inventoryService';
import type {
  DieselLedger,
  Employee,
  EquipmentVehicleMapping,
  Material,
  SharedImportTemplate,
} from '../types/inventory';

interface UniversalImportWizardProps {
  materials: Material[];
  employees: Employee[];
  mappings: EquipmentVehicleMapping[];
  dieselLedger?: DieselLedger | null;
  sharedTemplates?: SharedImportTemplate[];
  user: User;
  canImport: boolean;
  isAdmin: boolean;
  isMasterAdmin?: boolean;
  initialModule?: ImportModule;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

type PreviewFilter = 'all' | 'ready' | 'flagged' | 'protected';

export const UniversalImportWizard: React.FC<UniversalImportWizardProps> = ({
  materials,
  employees,
  mappings,
  dieselLedger = null,
  sharedTemplates = [],
  user,
  canImport,
  isAdmin,
  isMasterAdmin = false,
  initialModule = 'material_master',
  onNotify,
}) => {
  const [selectedModule, setSelectedModule] =
    useState<ImportModule>(initialModule);
  const [fileName, setFileName] = useState<string>('');
  const [sheets, setSheets] = useState<ParsedSheetGrid[]>([]);
  const [sheetIndex, setSheetIndex] = useState<number>(0);
  const [headerMode, setHeaderMode] = useState<'row' | 'none'>('row');
  const [headerRowIndex, setHeaderRowIndex] = useState<number>(0);
  const [columns, setColumns] = useState<DetectedColumn[]>([]);

  // Safe defaults & protection options (never auto-overwrite existing stock)
  const [defaultUom, setDefaultUom] = useState<string>('');
  const [defaultDepartment, setDefaultDepartment] = useState<string>('General');
  const [defaultStockDate, setDefaultStockDate] = useState<string>(todayISO());
  const [stockMode, setStockMode] = useState<'opening' | 'addition'>('opening');
  const [dieselImportMode, setDieselImportMode] = useState<
    'auto' | 'issue' | 'addition' | 'opening' | 'adjustment'
  >('auto');
  const [overwriteExistingStock, setOverwriteExistingStock] = useState(false);
  const [updateExistingMasters, setUpdateExistingMasters] = useState(false);
  const [appendCustomToText, setAppendCustomToText] = useState(false);

  // Saved & Shared Custom Templates
  const [templatesVersion, setTemplatesVersion] = useState(0);
  const [selectedTemplateId, setSelectedTemplateId] = useState<string>('');
  const [newTemplateName, setNewTemplateName] = useState<string>('');
  const [saveAsShared, setSaveAsShared] = useState<boolean>(isMasterAdmin);
  const [sharedPublished, setSharedPublished] = useState<boolean>(true);
  const [savingTemplate, setSavingTemplate] = useState(false);
  const [showSaveTemplateBox, setShowSaveTemplateBox] = useState(false);

  const [previewFilter, setPreviewFilter] = useState<PreviewFilter>('all');
  const [confirmedImpact, setConfirmedImpact] = useState(false);
  const [importing, setImporting] = useState(false);
  const [importSummary, setImportSummary] = useState<ImportSummary | null>(null);

  const activeSheet = sheets[sheetIndex] || null;
  const moduleConfig = IMPORT_MODULE_CONFIGS[selectedModule];

  const availableTemplates = useMemo(
    () => getTemplatesForModule(selectedModule, user.uid, sharedTemplates),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [selectedModule, templatesVersion, user.uid, sharedTemplates]
  );

  const selectedTemplate = useMemo(
    () => availableTemplates.find((t) => t.id === selectedTemplateId) || null,
    [availableTemplates, selectedTemplateId]
  );

  const selectedSharedDoc = useMemo(
    () => sharedTemplates.find((t) => t.id === selectedTemplateId) || null,
    [sharedTemplates, selectedTemplateId]
  );

  useEffect(() => {
    setSelectedModule(initialModule);
    setSelectedTemplateId('');
    setImportSummary(null);
    setConfirmedImpact(false);
    if (activeSheet) {
      setColumns(
        detectColumnsAndAutoMap(
          activeSheet,
          initialModule,
          headerMode,
          headerRowIndex
        )
      );
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [initialModule]);

  const recomputeMappings = (
    sheet: ParsedSheetGrid,
    mod: ImportModule,
    hMode: 'row' | 'none',
    hRowIdx: number,
    templateToApply?: SavedImportTemplate | null
  ) => {
    const detected = detectColumnsAndAutoMap(sheet, mod, hMode, hRowIdx);
    const mapped = templateToApply
      ? applySavedTemplateToColumns(detected, templateToApply, hMode)
      : detected;
    setColumns(mapped);
    setConfirmedImpact(false);
  };

  const handleModuleSwitch = (mod: ImportModule) => {
    setSelectedModule(mod);
    setSelectedTemplateId('');
    setShowSaveTemplateBox(false);
    setImportSummary(null);
    setConfirmedImpact(false);
    if (activeSheet) {
      recomputeMappings(activeSheet, mod, headerMode, headerRowIndex);
    }
  };

  const handleApplyTemplate = (templateId: string) => {
    setSelectedTemplateId(templateId);
    const tpl = availableTemplates.find((t) => t.id === templateId);
    if (!tpl) return;

    if (tpl.options.defaultUom !== undefined) setDefaultUom(tpl.options.defaultUom);
    if (tpl.options.defaultDepartment !== undefined) {
      setDefaultDepartment(tpl.options.defaultDepartment);
    }
    if (tpl.options.stockMode) setStockMode(tpl.options.stockMode);
    if (tpl.options.dieselImportMode) setDieselImportMode(tpl.options.dieselImportMode);
    if (tpl.options.appendCustomToText !== undefined) {
      setAppendCustomToText(tpl.options.appendCustomToText);
    }

    if (activeSheet) {
      const nextMode = tpl.headerMode;
      const nextRowIdx = Math.min(
        tpl.headerRowIndex,
        Math.max(0, activeSheet.rows.length - 1)
      );
      setHeaderMode(nextMode);
      setHeaderRowIndex(nextRowIdx);
      recomputeMappings(activeSheet, selectedModule, nextMode, nextRowIdx, tpl);
    }
    onNotify({
      type: 'success',
      text: `Applied template "${tpl.name}". Verify column mappings below before importing.`,
    });
  };

  const buildCurrentTemplateOptions = () => ({
    defaultUom,
    defaultDepartment,
    stockMode,
    dieselImportMode,
    appendCustomToText,
  });

  const handleSaveCurrentTemplate = async (e: React.FormEvent) => {
    e.preventDefault();
    const cleanName = newTemplateName.trim();
    if (!cleanName || columns.length === 0 || savingTemplate) return;

    const mappedColumns = columns.map((c) => ({
      colIndex: c.colIndex,
      headerText: c.headerText,
      mappedTo: c.mappedTo,
    }));

    if (isMasterAdmin && saveAsShared) {
      setSavingTemplate(true);
      try {
        const newId = await publishSharedImportTemplate(
          {
            name: cleanName,
            module: selectedModule,
            headerMode,
            headerRowIndex,
            columns: mappedColumns,
            options: buildCurrentTemplateOptions(),
            published: sharedPublished,
          },
          user
        );
        setSelectedTemplateId(newId);
        setNewTemplateName('');
        setShowSaveTemplateBox(false);
        onNotify({
          type: 'success',
          text: sharedPublished
            ? `Published shared template "${cleanName}" in Firestore for all Store Operators across devices.`
            : `Saved shared draft template "${cleanName}" in Firestore.`,
        });
      } catch (err) {
        onNotify({
          type: 'error',
          text:
            err instanceof Error
              ? err.message
              : 'Failed to save shared template to Firestore.',
        });
      } finally {
        setSavingTemplate(false);
      }
      return;
    }

    const id = generateId('tpl');
    saveCustomImportTemplate(
      {
        id,
        name: cleanName,
        module: selectedModule,
        headerMode,
        headerRowIndex,
        columns: mappedColumns,
        options: buildCurrentTemplateOptions(),
        createdByEmail: user.email || '',
        updatedAt: todayISO(),
      },
      user.uid
    );
    setTemplatesVersion((v) => v + 1);
    setSelectedTemplateId(id);
    setNewTemplateName('');
    setShowSaveTemplateBox(false);
    onNotify({
      type: 'success',
      text: `Saved personal template "${cleanName}" for your account on this device.`,
    });
  };

  const handleUpdateSharedTemplate = async (nextPublished?: boolean) => {
    if (!isMasterAdmin || !selectedSharedDoc || savingTemplate) return;
    setSavingTemplate(true);
    try {
      const targetPublished =
        nextPublished !== undefined ? nextPublished : selectedSharedDoc.published;
      const mappedColumns =
        columns.length > 0
          ? columns.map((c) => ({
              colIndex: c.colIndex,
              headerText: c.headerText,
              mappedTo: c.mappedTo,
            }))
          : selectedSharedDoc.columns;
      await publishSharedImportTemplate(
        {
          id: selectedSharedDoc.id,
          name: selectedSharedDoc.name,
          module: selectedModule,
          headerMode,
          headerRowIndex,
          columns: mappedColumns,
          options: buildCurrentTemplateOptions(),
          published: targetPublished,
        },
        user,
        selectedSharedDoc
      );
      onNotify({
        type: 'success',
        text: `Updated shared template "${selectedSharedDoc.name}" (${targetPublished ? 'Published to all operators' : 'Unpublished draft'}).`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'Failed to update shared template.',
      });
    } finally {
      setSavingTemplate(false);
    }
  };

  const handleDeleteSelectedTemplate = async () => {
    if (!selectedTemplate || selectedTemplate.builtIn || savingTemplate) return;
    if (selectedTemplate.scope === 'shared') {
      if (!isMasterAdmin) return;
      setSavingTemplate(true);
      try {
        await deleteSharedImportTemplate(selectedTemplate.id);
        setSelectedTemplateId('');
        onNotify({
          type: 'success',
          text: `Removed shared template "${selectedTemplate.name}" from Firestore.`,
        });
      } catch (err) {
        onNotify({
          type: 'error',
          text:
            err instanceof Error
              ? err.message
              : 'Failed to delete shared template.',
        });
      } finally {
        setSavingTemplate(false);
      }
      return;
    }

    deleteCustomImportTemplate(selectedTemplate.id, user.uid);
    setTemplatesVersion((v) => v + 1);
    setSelectedTemplateId('');
    onNotify({
      type: 'success',
      text: `Removed personal template "${selectedTemplate.name}".`,
    });
  };

  const handleFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportSummary(null);
    setConfirmedImpact(false);
    try {
      const parsedSheets = await readWorkbookSheets(file);
      if (parsedSheets.length === 0) {
        onNotify({ type: 'error', text: 'No readable sheets found in file.' });
        return;
      }
      const firstNonEmptyIdx = Math.max(
        0,
        parsedSheets.findIndex((s) => s.rows.length > 0)
      );
      const chosen = parsedSheets[firstNonEmptyIdx];
      setFileName(file.name);
      setSheets(parsedSheets);
      setSheetIndex(firstNonEmptyIdx);
      setHeaderMode('row');
      setHeaderRowIndex(chosen.detectedHeaderRowIndex);
      recomputeMappings(
        chosen,
        selectedModule,
        'row',
        chosen.detectedHeaderRowIndex
      );
    } catch {
      onNotify({
        type: 'error',
        text: 'Unable to parse spreadsheet. Supported formats: .xlsx, .xls, .csv, .ods.',
      });
    } finally {
      e.target.value = '';
    }
  };

  const handleSheetChange = (nextIdx: number) => {
    const chosen = sheets[nextIdx];
    if (!chosen) return;
    setSheetIndex(nextIdx);
    setHeaderMode('row');
    setHeaderRowIndex(chosen.detectedHeaderRowIndex);
    setImportSummary(null);
    recomputeMappings(
      chosen,
      selectedModule,
      'row',
      chosen.detectedHeaderRowIndex
    );
  };

  const handleHeaderConfigChange = (
    nextMode: 'row' | 'none',
    nextRowIdx: number
  ) => {
    setHeaderMode(nextMode);
    setHeaderRowIndex(nextRowIdx);
    if (activeSheet) {
      recomputeMappings(activeSheet, selectedModule, nextMode, nextRowIdx);
    }
  };

  const handleColumnMappingChange = (
    colIndex: number,
    nextTarget: TargetFieldKey
  ) => {
    setColumns((prev) =>
      prev.map((col) =>
        col.colIndex === colIndex
          ? {
              ...col,
              mappedTo: nextTarget,
              confidence: nextTarget === '__custom__' ? 'custom' : 'high',
              matchReason:
                nextTarget === '__custom__'
                  ? 'Preserved as Custom Field'
                  : 'Manually mapped',
            }
          : col
      )
    );
    setConfirmedImpact(false);
  };

  const evaluation = useMemo(() => {
    if (!activeSheet || columns.length === 0) {
      return {
        rows: [] as EvaluatedImportRow[],
        blankRowsSkipped: 0,
        missingRequiredMappings: [] as string[],
      };
    }
    return evaluateDynamicImport(
      activeSheet,
      columns,
      {
        module: selectedModule,
        headerMode,
        headerRowIndex,
        defaultUom,
        defaultDepartment,
        defaultStockDate,
        stockMode,
        dieselImportMode,
        overwriteExistingStock: isAdmin ? overwriteExistingStock : false,
        updateExistingMasters,
        appendCustomToText,
        ownerUid: user.uid,
      },
      {
        materials,
        employees,
        mappings,
        currentDieselBalance: dieselLedger?.availableBalance ?? 0,
        currentDieselOpening: dieselLedger?.openingStock ?? 0,
      }
    );
  }, [
    activeSheet,
    columns,
    selectedModule,
    headerMode,
    headerRowIndex,
    defaultUom,
    defaultDepartment,
    defaultStockDate,
    stockMode,
    dieselImportMode,
    overwriteExistingStock,
    isAdmin,
    updateExistingMasters,
    appendCustomToText,
    materials,
    employees,
    mappings,
    dieselLedger,
    user.uid,
  ]);

  const stats = useMemo(() => {
    let createCount = 0;
    let updateCount = 0;
    let protectedCount = 0;
    let duplicateCount = 0;
    let missingMasterCount = 0;
    let invalidCount = 0;
    let warningRowCount = 0;
    let customFieldRowCount = 0;

    for (const r of evaluation.rows) {
      if (r.status === 'new') createCount += 1;
      else if (r.status === 'update') updateCount += 1;
      else if (r.status === 'existing-protected') protectedCount += 1;
      else if (r.status === 'duplicate-in-file') duplicateCount += 1;
      else if (r.status === 'missing-master') missingMasterCount += 1;
      else if (r.status === 'invalid') invalidCount += 1;

      if (r.warnings.length > 0) warningRowCount += 1;
      if (Object.keys(r.customFields).length > 0) customFieldRowCount += 1;
    }

    return {
      total: evaluation.rows.length,
      readyCount: createCount + updateCount,
      createCount,
      updateCount,
      protectedCount,
      duplicateCount,
      missingMasterCount,
      invalidCount,
      flaggedCount: duplicateCount + missingMasterCount + invalidCount,
      warningRowCount,
      customFieldRowCount,
    };
  }, [evaluation.rows]);

  const filteredPreviewRows = useMemo(() => {
    switch (previewFilter) {
      case 'ready':
        return evaluation.rows.filter(
          (r) => r.status === 'new' || r.status === 'update'
        );
      case 'flagged':
        return evaluation.rows.filter(
          (r) =>
            r.status === 'invalid' ||
            r.status === 'duplicate-in-file' ||
            r.status === 'missing-master' ||
            r.warnings.length > 0
        );
      case 'protected':
        return evaluation.rows.filter(
          (r) => r.status === 'existing-protected'
        );
      default:
        return evaluation.rows;
    }
  }, [evaluation.rows, previewFilter]);

  const customColumns = useMemo(
    () => columns.filter((c) => c.mappedTo === '__custom__'),
    [columns]
  );

  const multiMappedTargets = useMemo(() => {
    const counts = new Map<string, number>();
    for (const c of columns) {
      if (c.mappedTo !== '__custom__') {
        counts.set(c.mappedTo, (counts.get(c.mappedTo) || 0) + 1);
      }
    }
    return Array.from(counts.entries())
      .filter(([, count]) => count > 1)
      .map(([key]) => key);
  }, [columns]);

  const fieldLabelMap = useMemo(() => {
    const map = new Map<string, string>();
    for (const f of moduleConfig.fields) {
      map.set(f.key, f.label);
    }
    return map;
  }, [moduleConfig]);

  const mappedTargetSet = useMemo(
    () => new Set(columns.map((c) => c.mappedTo)),
    [columns]
  );

  const downloadSampleTemplate = () => {
    let rows: Record<string, unknown>[] = [];
    let sheetName = 'Sample';
    let outName = 'Template.xlsx';

    if (selectedModule === 'material_master') {
      sheetName = 'Material Master';
      outName = 'Universal_Material_Master_Sample.xlsx';
      rows = [
        {
          'Material Code': 'MAT-1001',
          'Material Description': 'OPC 53 Grade Cement (50kg Bag)',
          UOM: 'Bags',
          'Storage Location': 'Cement Shed Bay 1',
          'Unit Rate': 395,
          'Opening Stock': 0,
        },
        {
          'Material Code': 'MAT-1002',
          'Material Description': 'TMT Steel Bar Fe500D 12mm',
          UOM: 'MT',
          'Storage Location': 'Steel Yard B',
          'Unit Rate': 62500,
          'Opening Stock': 0,
        },
      ];
    } else if (selectedModule === 'material_stock') {
      sheetName = 'Material Stock';
      outName = 'Universal_Material_Stock_Sample.xlsx';
      rows = [
        {
          'Material Code': 'MAT-1001',
          'Opening Stock': 500,
          UOM: 'Bags',
          'Storage Location': 'Cement Shed Bay 1',
          Date: todayISO(),
          Remarks: 'Physical store count',
        },
      ];
    } else if (selectedModule === 'diesel') {
      sheetName = 'Diesel Log';
      outName = 'Universal_Diesel_Template_Sample.xlsx';
      rows = [
        {
          Date: todayISO(),
          'Entry Type': 'Addition',
          'Equipment No': '',
          'Vehicle No': '',
          'Diesel Qty (L)': 1000,
          'HMR / KM': '',
          'Tanker / Invoice Ref': 'IOCL Tanker #882',
          Remarks: 'Fuel tanker unloading',
        },
        {
          Date: todayISO(),
          'Entry Type': 'Issue',
          'Equipment No': 'EQ-001',
          'Vehicle No': 'PB21GK8080',
          'Diesel Qty (L)': 45.5,
          'HMR / KM': '4520 HRS',
          'Tanker / Invoice Ref': '',
          Remarks: 'Day shift fueling',
        },
      ];
    } else if (selectedModule === 'employees') {
      sheetName = 'Employees';
      outName = 'Universal_Employees_Sample.xlsx';
      rows = [
        {
          'Employee Code': 'EMP-101',
          'Employee Name': 'Rajesh Kumar',
          Department: 'Civil',
        },
      ];
    } else {
      sheetName = 'Equipment Vehicles';
      outName = 'Universal_Equipment_Sample.xlsx';
      rows = [
        {
          'Equipment Number': 'EQ-001',
          'Vehicle Number': 'PB21GK8080',
          Description: '20T Hydraulic Excavator',
        },
      ];
    }

    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, outName);
  };

  const handleDownloadPreviewJson = () => {
    const payload = {
      exportedAt: new Date().toISOString(),
      fileName,
      sheetName: activeSheet?.name || '',
      module: selectedModule,
      columnMappings: columns.map((c) => ({
        column: c.columnLetter,
        header: c.headerText,
        mappedTo: c.mappedTo,
        confidence: c.confidence,
      })),
      rows: evaluation.rows,
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: 'application/json',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Import_Preview_${selectedModule}_${todayISO()}.json`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleExecuteImport = async () => {
    if (!canImport || importing || !confirmedImpact || stats.readyCount === 0) {
      return;
    }
    const readyRows = evaluation.rows.filter(
      (r) => r.status === 'new' || r.status === 'update'
    );
    if (readyRows.length === 0) return;

    setImporting(true);
    try {
      let summary: ImportSummary;

      if (selectedModule === 'material_master') {
        summary = await universalImportMaterials(
          readyRows.map((r) => ({
            materialCode: r.values.materialCode || '',
            description: r.values.description || '',
            uom: r.values.uom || '',
            storageLocation: r.values.storageLocation || '',
            unitRate: r.numericValues.unitRate,
            openingStock: r.numericValues.openingStock,
            targetDocId: r.targetDocId,
            customFields: r.customFields,
          })),
          {
            updateExisting: updateExistingMasters,
            transactionDate: defaultStockDate,
            ownerUid: user.uid,
          },
          materials,
          user
        );
      } else if (selectedModule === 'material_stock') {
        summary = await universalImportMaterialStock(
          readyRows.map((r) => ({
            materialCode: r.values.materialCode || '',
            quantity: r.numericValues.openingStock ?? 0,
            uom: r.values.uom || '',
            storageLocation: r.values.storageLocation || '',
            transactionDate: r.dateValue || defaultStockDate,
            remarks: r.values.remarks || '',
            targetDocId: r.targetDocId,
            customFields: r.customFields,
          })),
          {
            stockMode,
            overwriteExisting: isAdmin ? overwriteExistingStock : false,
            fallbackDate: defaultStockDate,
            ownerUid: user.uid,
          },
          materials,
          user
        );
      } else if (selectedModule === 'diesel') {
        summary = await universalImportDiesel(
          readyRows.map((r) => ({
            entryKind: r.dieselMeta?.entryKind || 'addition',
            transactionDate: r.dateValue || defaultStockDate,
            quantity: r.numericValues.dieselLitres ?? 0,
            mappingId: r.dieselMeta?.mappingId || r.targetDocId,
            equipmentNumber: r.dieselMeta?.equipmentNumber || r.values.equipmentNumber || '',
            vehicleNumber: r.dieselMeta?.vehicleNumber || r.values.vehicleNumber || '',
            meterReading: r.values.meterReading || '',
            supplierOrRef: r.values.supplierOrRef || '',
            remarks: r.values.remarks || '',
            customFields: r.customFields,
          })),
          { fallbackDate: defaultStockDate, ownerUid: user.uid },
          mappings,
          user
        );
      } else if (selectedModule === 'employees') {
        summary = await universalImportEmployees(
          readyRows.map((r) => ({
            employeeCode: r.values.employeeCode || '',
            employeeName: r.values.employeeName || '',
            department: r.values.department || defaultDepartment,
            customFields: r.customFields,
          })),
          { updateExisting: updateExistingMasters, ownerUid: user.uid },
          user
        );
      } else {
        summary = await universalImportEquipmentVehicles(
          readyRows.map((r) => ({
            equipmentNumber: r.values.equipmentNumber || '',
            vehicleNumber: r.values.vehicleNumber || '',
            description: r.values.description || '',
            customFields: r.customFields,
          })),
          { updateExisting: updateExistingMasters, ownerUid: user.uid },
          user
        );
      }

      setImportSummary(summary);
      setConfirmedImpact(false);
      onNotify({
        type: 'success',
        text: `${moduleConfig.label} import completed: ${summary.created} created, ${summary.updated} updated, ${summary.skipped} skipped.`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Universal import failed.',
      });
    } finally {
      setImporting(false);
    }
  };

  const maxHeaderScanRows = activeSheet
    ? Math.min(activeSheet.rows.length, 25)
    : 0;

  return (
    <section className="bg-white border border-slate-200 rounded-xl p-4 sm:p-6 space-y-5">
      {/* Header */}
      <div className="flex flex-col sm:flex-row sm:items-start sm:justify-between gap-3 border-b border-slate-100 pb-4">
        <div className="flex items-start gap-3">
          <Sparkles className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
          <div>
            <h3 className="text-base font-semibold text-slate-900">
              1. Universal Dynamic Excel / CSV Importer
            </h3>
            <p className="text-xs text-slate-600 mt-0.5">
              Upload any Excel or CSV file regardless of column names, order,
              count, sheet count, or Hindi/English headers. Extra columns are
              preserved as custom fields.
            </p>
          </div>
        </div>

        <button
          type="button"
          onClick={downloadSampleTemplate}
          className="min-h-[40px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap self-start"
        >
          <Download className="w-3.5 h-3.5" />
          <span>Sample ({moduleConfig.shortLabel})</span>
        </button>
      </div>

      {/* Module Selector Tabs */}
      <div className="space-y-2">
        <label className="block text-xs font-semibold uppercase tracking-wide text-slate-500">
          Select Target Module
        </label>
        <div className="grid grid-cols-2 lg:grid-cols-5 gap-2">
          {(Object.keys(IMPORT_MODULE_CONFIGS) as ImportModule[]).map((mod) => {
            const cfg = IMPORT_MODULE_CONFIGS[mod];
            const active = selectedModule === mod;
            return (
              <button
                key={mod}
                type="button"
                onClick={() => handleModuleSwitch(mod)}
                className={`min-h-[44px] rounded-lg border px-3 py-2 text-left transition-colors ${
                  active
                    ? 'border-blue-700 bg-blue-50 text-blue-900'
                    : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                }`}
              >
                <span className="block text-xs font-semibold">{cfg.label}</span>
                <span className="block text-[11px] text-slate-500">
                  {cfg.fields.filter((f) => f.required).length} required ·{' '}
                  {cfg.fields.length} mappable fields
                </span>
              </button>
            );
          })}
        </div>
        <p className="text-xs text-slate-600 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2">
          {moduleConfig.description}
        </p>
      </div>

      {/* Saved & Shared Custom Import Templates Bar */}
      <div className="rounded-xl border border-slate-200 bg-slate-50/70 p-3.5 space-y-2.5">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5">
          <div className="space-y-0.5">
            <div className="flex items-center gap-2 text-xs font-semibold text-slate-800">
              <BookmarkCheck className="w-4 h-4 text-blue-700 shrink-0" />
              <span>
                Import Templates ({moduleConfig.shortLabel})
              </span>
            </div>
            <p className="text-[11px] text-slate-500">
              Shared templates are synced via Firestore across all devices; uploaded inventory data remains strictly isolated per operator.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              value={selectedTemplateId}
              onChange={(e) => handleApplyTemplate(e.target.value)}
              className="min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 min-w-[240px]"
            >
              <option value="">
                {availableTemplates.length > 0
                  ? 'Select saved / shared template...'
                  : 'No saved templates yet'}
              </option>
              {availableTemplates.map((tpl) => (
                <option key={tpl.id} value={tpl.id}>
                  {tpl.name}
                  {tpl.builtIn
                    ? ' (Standard)'
                    : tpl.scope === 'shared'
                      ? tpl.published === false
                        ? ' (Shared Draft · Master Admin)'
                        : ' (Shared · Master Admin)'
                      : ' (Personal)'}
                </option>
              ))}
            </select>

            {columns.length > 0 && canImport && (
              <button
                type="button"
                onClick={() => setShowSaveTemplateBox((prev) => !prev)}
                className="min-h-[38px] inline-flex items-center gap-1.5 rounded-lg border border-blue-200 bg-blue-50 hover:bg-blue-100 px-3 py-1.5 text-xs font-semibold text-blue-800"
              >
                <Save className="w-3.5 h-3.5" />
                <span>
                  {isMasterAdmin ? 'Save / Publish Template' : 'Save Personal Mapping'}
                </span>
              </button>
            )}

            {isMasterAdmin && selectedSharedDoc && (
              <>
                {columns.length > 0 && (
                  <button
                    type="button"
                    disabled={savingTemplate}
                    onClick={() => handleUpdateSharedTemplate()}
                    className="min-h-[38px] inline-flex items-center gap-1 rounded-lg border border-emerald-300 bg-emerald-50 hover:bg-emerald-100 px-2.5 py-1.5 text-xs font-semibold text-emerald-800 disabled:opacity-50"
                    title="Update shared Firestore mapping with current columns"
                  >
                    Update Shared
                  </button>
                )}
                <button
                  type="button"
                  disabled={savingTemplate}
                  onClick={() =>
                    handleUpdateSharedTemplate(!selectedSharedDoc.published)
                  }
                  className="min-h-[38px] inline-flex items-center gap-1 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 px-2.5 py-1.5 text-xs font-medium text-slate-700 disabled:opacity-50"
                >
                  {selectedSharedDoc.published ? 'Unpublish' : 'Publish'}
                </button>
              </>
            )}

            {selectedTemplate &&
              !selectedTemplate.builtIn &&
              (selectedTemplate.scope !== 'shared' || isMasterAdmin) &&
              canImport && (
                <button
                  type="button"
                  disabled={savingTemplate}
                  onClick={handleDeleteSelectedTemplate}
                  className="min-h-[38px] inline-flex items-center gap-1 rounded-lg border border-red-200 bg-white hover:bg-red-50 px-2.5 py-1.5 text-xs font-medium text-red-700 disabled:opacity-50"
                  title={
                    selectedTemplate.scope === 'shared'
                      ? 'Delete shared template from Firestore'
                      : 'Delete saved personal template'
                  }
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              )}
          </div>
        </div>

        {showSaveTemplateBox && canImport && (
          <form
            onSubmit={handleSaveCurrentTemplate}
            className="space-y-2.5 pt-2.5 border-t border-slate-200"
          >
            <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
              <input
                type="text"
                required
                maxLength={80}
                value={newTemplateName}
                onChange={(e) => setNewTemplateName(e.target.value)}
                placeholder={`Template name (e.g. Site ${moduleConfig.shortLabel} Excel Format)`}
                className="flex-1 min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs"
              />
              <button
                type="submit"
                disabled={savingTemplate}
                className="min-h-[38px] px-4 py-1.5 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 text-xs font-semibold text-white whitespace-nowrap"
              >
                {savingTemplate
                  ? 'Saving...'
                  : isMasterAdmin && saveAsShared
                    ? sharedPublished
                      ? 'Publish Shared Template'
                      : 'Save Shared Draft'
                    : 'Save Personal Template'}
              </button>
            </div>

            {isMasterAdmin && (
              <div className="flex flex-wrap items-center gap-x-5 gap-y-1.5 text-xs text-slate-700">
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={saveAsShared}
                    onChange={(e) => setSaveAsShared(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  <span>
                    Save in Firestore as Shared Template (synced across devices for all approved operators)
                  </span>
                </label>
                {saveAsShared && (
                  <label className="inline-flex items-center gap-2 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={sharedPublished}
                      onChange={(e) => setSharedPublished(e.target.checked)}
                      className="rounded border-slate-300"
                    />
                    <span>Published immediately</span>
                  </label>
                )}
              </div>
            )}
          </form>
        )}
      </div>

      {/* File Upload + Sheet / Header Controls */}
      <div className="rounded-xl border border-dashed border-slate-300 bg-slate-50/70 p-4 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <label
            className={`min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg px-4 py-2 text-sm font-medium text-white transition-colors ${
              canImport
                ? 'bg-blue-700 hover:bg-blue-800 cursor-pointer'
                : 'bg-slate-300 text-slate-500 cursor-not-allowed'
            }`}
          >
            <Upload className="w-4 h-4" />
            <span>
              {fileName ? 'Choose Different File' : 'Select Excel / CSV / ODS File'}
            </span>
            <input
              type="file"
              accept=".xlsx,.xls,.csv,.tsv,.ods"
              disabled={!canImport}
              onChange={handleFileChange}
              className="hidden"
            />
          </label>

          {fileName && activeSheet && (
            <div className="flex items-center gap-2 text-xs text-slate-700">
              <FileSpreadsheet className="w-4 h-4 text-emerald-700 shrink-0" />
              <span className="font-medium truncate max-w-[220px] sm:max-w-xs">
                {fileName}
              </span>
              <span className="text-slate-400">·</span>
              <span className="tabular-nums">
                {activeSheet.rows.length} rows × {columns.length} cols
              </span>
            </div>
          )}
        </div>

        {sheets.length > 0 && activeSheet && (
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3 pt-1 border-t border-slate-200">
            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Worksheet ({sheets.length} available)
              </label>
              <select
                value={sheetIndex}
                onChange={(e) => handleSheetChange(Number(e.target.value))}
                className="w-full min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800"
              >
                {sheets.map((s, idx) => (
                  <option key={s.name} value={idx}>
                    {s.name} ({s.rows.length} rows)
                  </option>
                ))}
              </select>
            </div>

            <div>
              <label className="block text-xs font-medium text-slate-700 mb-1">
                Header Detection
              </label>
              <select
                value={headerMode}
                onChange={(e) =>
                  handleHeaderConfigChange(
                    e.target.value as 'row' | 'none',
                    headerRowIndex
                  )
                }
                className="w-full min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800"
              >
                <option value="row">File has a header row</option>
                <option value="none">
                  No header row (Row 1 is data · Column A, B, C...)
                </option>
              </select>
            </div>

            {headerMode === 'row' && (
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Header Row Number
                </label>
                <select
                  value={headerRowIndex}
                  onChange={(e) =>
                    handleHeaderConfigChange('row', Number(e.target.value))
                  }
                  className="w-full min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800"
                >
                  {Array.from({ length: maxHeaderScanRows }, (_, idx) => {
                    const previewCells = (activeSheet.rows[idx] || [])
                      .map(cellToCleanString)
                      .filter(Boolean)
                      .slice(0, 3)
                      .join(' | ');
                    return (
                      <option key={idx} value={idx}>
                        Row {idx + 1}
                        {idx === activeSheet.detectedHeaderRowIndex
                          ? ' (Auto-detected)'
                          : ''}
                        {previewCells ? ` — ${previewCells.slice(0, 36)}` : ''}
                      </option>
                    );
                  })}
                </select>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Step 2: Intelligent Column Mapping Table */}
      {columns.length > 0 && (
        <div className="space-y-3">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2">
              <Layers className="w-4 h-4 text-blue-700" />
              <h4 className="text-sm font-semibold text-slate-900">
                2. Detected Columns &amp; Field Mapping ({columns.length} columns)
              </h4>
            </div>
            <span className="text-xs text-slate-500">
              {customColumns.length} custom field
              {customColumns.length === 1 ? '' : 's'} preserved
              {multiMappedTargets.length > 0 &&
                ` · Multi-column merge active on: ${multiMappedTargets.join(', ')}`}
            </span>
          </div>

          <div className="flex flex-wrap items-center gap-1.5 text-[11px]">
            <span className="font-semibold text-slate-500 mr-1">
              Target Fields:
            </span>
            {moduleConfig.fields.map((f) => {
              const isMapped = mappedTargetSet.has(f.key);
              return (
                <span
                  key={f.key}
                  className={`inline-flex items-center gap-1 rounded px-2 py-0.5 font-medium border ${
                    isMapped
                      ? 'border-emerald-200 bg-emerald-50 text-emerald-800'
                      : f.required
                        ? 'border-amber-200 bg-amber-50 text-amber-900'
                        : 'border-slate-200 bg-slate-50 text-slate-600'
                  }`}
                >
                  <span>{f.label}</span>
                  <span>{isMapped ? '✓' : f.required ? '(Req)' : '(Optional)'}</span>
                </span>
              );
            })}
          </div>

          <div className="overflow-x-auto border border-slate-200 rounded-lg">
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                  <th className="py-2 px-3">Col</th>
                  <th className="py-2 px-3">Detected Header</th>
                  <th className="py-2 px-3">Sample Data</th>
                  <th className="py-2 px-3">Confidence</th>
                  <th className="py-2 px-3 min-w-[210px]">Map To Field</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {columns.map((col) => (
                  <tr
                    key={col.colIndex}
                    className={
                      col.confidence === 'uncertain'
                        ? 'bg-amber-50/40'
                        : undefined
                    }
                  >
                    <td className="py-2 px-3 font-mono text-slate-500">
                      {col.columnLetter}
                    </td>
                    <td className="py-2 px-3 font-medium text-slate-900">
                      {col.headerText}
                    </td>
                    <td className="py-2 px-3 text-slate-600 max-w-xs truncate">
                      {col.sampleValues.length > 0
                        ? col.sampleValues.join(' · ')
                        : '—'}
                    </td>
                    <td className="py-2 px-3 whitespace-nowrap">
                      <span
                        className={`inline-block rounded px-1.5 py-0.5 text-[10px] font-semibold ${
                          col.confidence === 'high'
                            ? 'bg-emerald-100 text-emerald-800'
                            : col.confidence === 'medium'
                              ? 'bg-blue-100 text-blue-800'
                              : col.confidence === 'uncertain'
                                ? 'bg-amber-100 text-amber-900'
                                : 'bg-slate-100 text-slate-700'
                        }`}
                        title={col.matchReason}
                      >
                        {col.confidence === 'high'
                          ? 'Auto (High)'
                          : col.confidence === 'medium'
                            ? 'Auto (Fuzzy)'
                            : col.confidence === 'uncertain'
                              ? 'Verify'
                              : 'Custom Field'}
                      </span>
                    </td>
                    <td className="py-2 px-3">
                      <select
                        value={col.mappedTo}
                        onChange={(e) =>
                          handleColumnMappingChange(
                            col.colIndex,
                            e.target.value as TargetFieldKey
                          )
                        }
                        className="w-full min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800"
                      >
                        <option value="__custom__">
                          Custom Field (Preserve — Do Not Discard)
                        </option>
                        {moduleConfig.fields.map((f) => (
                          <option key={f.key} value={f.key}>
                            {f.label}
                            {f.required ? ' *' : ''}
                            {f.allowMultiColumn ? ' (Multi-Col)' : ''}
                          </option>
                        ))}
                      </select>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          {/* Module Safety & Default Fallback Controls */}
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-3.5 space-y-3">
            <div className="flex items-center gap-2 text-xs font-semibold text-slate-800">
              <ShieldCheck className="w-4 h-4 text-emerald-700" />
              <span>Import Safety &amp; Fallback Settings</span>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-3 text-xs">
              {(selectedModule === 'material_master' ||
                selectedModule === 'material_stock') && (
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    Default UOM (if unmapped/blank)
                  </label>
                  <input
                    type="text"
                    value={defaultUom}
                    onChange={(e) => setDefaultUom(e.target.value)}
                    placeholder={
                      selectedModule === 'material_stock'
                        ? 'Auto from Material Master'
                        : 'e.g. Nos, Bags, Kg'
                    }
                    className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs"
                  />
                </div>
              )}

              {(selectedModule === 'material_master' ||
                selectedModule === 'material_stock' ||
                selectedModule === 'diesel') && (
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    {selectedModule === 'material_stock'
                      ? 'Fallback Stock Date'
                      : selectedModule === 'diesel'
                        ? 'Fallback Diesel Date'
                        : 'Opening Stock Date (if qty > 0)'}
                  </label>
                  <input
                    type="date"
                    value={defaultStockDate}
                    onChange={(e) => setDefaultStockDate(e.target.value)}
                    className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs tabular-nums"
                  />
                </div>
              )}

              {selectedModule === 'material_stock' && (
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    Stock Audit Mode
                  </label>
                  <select
                    value={stockMode}
                    onChange={(e) =>
                      setStockMode(e.target.value as 'opening' | 'addition')
                    }
                    className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium"
                  >
                    <option value="opening">
                      Opening Stock (Protects existing stock)
                    </option>
                    <option value="addition">
                      Stock Addition (+) (Increments existing balance)
                    </option>
                  </select>
                </div>
              )}

              {selectedModule === 'diesel' && (
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    Diesel Import Mode (Tank Balance: {dieselLedger?.availableBalance ?? 0} L)
                  </label>
                  <select
                    value={dieselImportMode}
                    onChange={(e) =>
                      setDieselImportMode(
                        e.target.value as
                          | 'auto'
                          | 'issue'
                          | 'addition'
                          | 'opening'
                          | 'adjustment'
                      )
                    }
                    className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium"
                  >
                    <option value="auto">
                      Auto-detect (from Entry Type / Equipment)
                    </option>
                    <option value="issue">
                      All Rows = Diesel Issues (Deduct Tank)
                    </option>
                    <option value="addition">
                      All Rows = Fuel Additions (+)
                    </option>
                    <option value="opening">
                      Opening Diesel Stock (if uninitialized)
                    </option>
                    <option value="adjustment">
                      Signed Tank Adjustments (+/-)
                    </option>
                  </select>
                </div>
              )}

              {selectedModule === 'employees' && (
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    Default Department (if blank/unmapped)
                  </label>
                  <input
                    type="text"
                    value={defaultDepartment}
                    onChange={(e) => setDefaultDepartment(e.target.value)}
                    placeholder="e.g. General"
                    className="w-full min-h-[38px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs"
                  />
                </div>
              )}
            </div>

            <div className="flex flex-wrap gap-x-6 gap-y-2 text-xs text-slate-700 pt-1">
              {selectedModule === 'material_stock' &&
                stockMode === 'opening' &&
                isAdmin && (
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={overwriteExistingStock}
                    onChange={(e) =>
                      setOverwriteExistingStock(e.target.checked)
                    }
                    className="rounded border-slate-300"
                  />
                  <span>
                    Allow overwriting existing non-zero stock (Admin only · off by default)
                  </span>
                </label>
              )}

              {selectedModule !== 'material_stock' &&
                selectedModule !== 'diesel' && (
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={updateExistingMasters}
                    onChange={(e) =>
                      setUpdateExistingMasters(e.target.checked)
                    }
                    className="rounded border-slate-300"
                  />
                  <span>
                    Update existing {moduleConfig.shortLabel} metadata on match
                    (stock &amp; history untouched)
                  </span>
                </label>
              )}

              {customColumns.length > 0 && (
                <label className="inline-flex items-center gap-2 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={appendCustomToText}
                    onChange={(e) => setAppendCustomToText(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  <span>
                    Also append custom field values to{' '}
                    {selectedModule === 'material_stock' ||
                    selectedModule === 'diesel'
                      ? 'Remarks'
                      : 'Description'}{' '}
                    in Firestore
                  </span>
                </label>
              )}
            </div>

            {customColumns.length > 0 && (
              <div className="flex items-start gap-2 text-[11px] text-slate-600 bg-white border border-slate-200 rounded-md px-3 py-2">
                <Info className="w-3.5 h-3.5 text-blue-700 shrink-0 mt-0.5" />
                <span>
                  Firestore security rules enforce strict field schemas on live
                  documents, so {customColumns.length} unmapped column
                  {customColumns.length === 1 ? '' : 's'} (
                  {customColumns.map((c) => c.headerText).join(', ')}) are
                  preserved in Custom Fields storage + exportable JSON without
                  discarding any data.
                </span>
              </div>
            )}
          </div>
        </div>
      )}

      {/* Missing Required Mappings Alert */}
      {columns.length > 0 && evaluation.missingRequiredMappings.length > 0 && (
        <div className="rounded-lg border border-amber-300 bg-amber-50 p-3 text-xs text-amber-900 flex items-start gap-2">
          <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
          <span>
            Map or provide defaults for:{' '}
            <strong>{evaluation.missingRequiredMappings.join(', ')}</strong>
          </span>
        </div>
      )}

      {/* Step 3: Live Impact Summary & Preview Table */}
      {columns.length > 0 && (
        <div className="space-y-3 pt-1 border-t border-slate-200">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="text-xs text-slate-700 space-y-0.5">
              <h4 className="text-sm font-semibold text-slate-900">
                3. Import Impact Preview (Zero Live Writes Until Confirmed)
              </h4>
              <p className="tabular-nums">
                Parsed <strong>{stats.total}</strong> rows
                {evaluation.blankRowsSkipped > 0 &&
                  ` (${evaluation.blankRowsSkipped} blank skipped)`}{' '}
                · <strong className="text-emerald-700">{stats.createCount}</strong>{' '}
                new ·{' '}
                <strong className="text-blue-700">{stats.updateCount}</strong>{' '}
                update ·{' '}
                <strong className="text-slate-700">{stats.protectedCount}</strong>{' '}
                existing protected ·{' '}
                <strong className="text-amber-700">{stats.duplicateCount}</strong>{' '}
                duplicate ·{' '}
                <strong className="text-red-700">{stats.flaggedCount}</strong>{' '}
                flagged/invalid
              </p>
            </div>

            <button
              type="button"
              onClick={handleDownloadPreviewJson}
              className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Export Preview + Custom Fields JSON</span>
            </button>
          </div>

          {/* Preview Filters */}
          <div className="flex flex-wrap items-center gap-1.5 text-xs">
            {(
              [
                ['all', `All (${stats.total})`],
                ['ready', `Ready to Import (${stats.readyCount})`],
                [
                  'flagged',
                  `Duplicates / Warnings (${stats.flaggedCount + stats.warningRowCount})`,
                ],
                ['protected', `Existing Protected (${stats.protectedCount})`],
              ] as [PreviewFilter, string][]
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                onClick={() => setPreviewFilter(key)}
                className={`min-h-[34px] rounded-lg px-3 py-1 font-medium transition-colors ${
                  previewFilter === key
                    ? 'bg-slate-900 text-white'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                {label}
              </button>
            ))}
          </div>

          <div className="max-h-80 overflow-auto border border-slate-200 rounded-lg">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200 text-slate-700">
                <tr>
                  <th className="py-2 px-3 whitespace-nowrap">Row</th>
                  <th className="py-2 px-3 whitespace-nowrap">
                    {selectedModule === 'material_master' ||
                    selectedModule === 'material_stock'
                      ? 'Composite Key (Code + Location)'
                      : 'Record Key'}
                  </th>
                  {columns.map((col) => (
                    <th
                      key={col.colIndex}
                      className="py-2 px-3 whitespace-nowrap min-w-[120px]"
                    >
                      <span className="block font-semibold text-slate-900">
                        {col.headerText}
                      </span>
                      <span
                        className={`inline-block mt-0.5 rounded px-1.5 py-0.2 text-[10px] font-medium ${
                          col.mappedTo === '__custom__'
                            ? 'bg-slate-200/70 text-slate-600'
                            : 'bg-blue-100 text-blue-800'
                        }`}
                      >
                        {col.mappedTo === '__custom__'
                          ? 'Custom Field'
                          : `→ ${fieldLabelMap.get(col.mappedTo) || col.mappedTo}`}
                      </span>
                    </th>
                  ))}
                  <th className="py-2 px-3 whitespace-nowrap min-w-[210px]">
                    Status &amp; Validation
                  </th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredPreviewRows.slice(0, 250).map((r) => (
                  <tr key={`${r.excelRowNumber}-${r.compositeKey}`}>
                    <td className="py-2 px-3 tabular-nums text-slate-500 whitespace-nowrap">
                      {r.excelRowNumber}
                    </td>
                    <td className="py-2 px-3 whitespace-nowrap">
                      <span className="block font-semibold text-[11px] text-slate-900">
                        {r.compositeKeyLabel}
                      </span>
                      <span className="block font-mono text-[10px] text-slate-500">
                        {r.compositeKey}
                      </span>
                      {r.existingSummary && (
                        <span className="block text-[10px] text-blue-700">
                          {r.existingSummary}
                        </span>
                      )}
                    </td>
                    {columns.map((col) => {
                      const rawVal = r.cellsByCol[col.colIndex] || '';
                      return (
                        <td
                          key={col.colIndex}
                          className="py-2 px-3 text-slate-800 max-w-[200px] truncate"
                          title={rawVal}
                        >
                          {rawVal || <span className="text-slate-300">—</span>}
                        </td>
                      );
                    })}
                    <td className="py-2 px-3">
                      <span
                        className={`font-medium ${
                          r.status === 'new'
                            ? 'text-emerald-700'
                            : r.status === 'update'
                              ? 'text-blue-700'
                              : r.status === 'existing-protected'
                                ? 'text-slate-600'
                                : 'text-red-700'
                        }`}
                      >
                        {r.actionNote}
                      </span>
                      {r.warnings.length > 0 && (
                        <span className="block text-[10px] text-amber-700 mt-0.5">
                          {r.warnings.join(' · ')}
                        </span>
                      )}
                    </td>
                  </tr>
                ))}
                {filteredPreviewRows.length === 0 && (
                  <tr>
                    <td
                      colSpan={columns.length + 3}
                      className="py-6 px-3 text-center text-slate-500"
                    >
                      No rows match the selected filter.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
          {filteredPreviewRows.length > 250 && (
            <p className="text-[11px] text-slate-500">
              Showing first 250 of {filteredPreviewRows.length} rows in preview;
              all {stats.readyCount} valid rows will be processed on
              confirmation.
            </p>
          )}

          {/* Step 4: Explicit Final Confirmation Gate */}
          <div className="rounded-lg border border-slate-300 bg-slate-50 p-4 space-y-3">
            <label className="flex items-start gap-2.5 text-xs text-slate-800 cursor-pointer">
              <input
                type="checkbox"
                checked={confirmedImpact}
                onChange={(e) => setConfirmedImpact(e.target.checked)}
                className="mt-0.5 rounded border-slate-300"
              />
              <span>
                I have reviewed the column mappings, validation warnings, and
                impact summary ({stats.createCount} new, {stats.updateCount}{' '}
                updates, {stats.protectedCount} existing preserved,{' '}
                {stats.flaggedCount} skipped). Approve writing{' '}
                <strong>{stats.readyCount}</strong> record
                {stats.readyCount === 1 ? '' : 's'} to Firestore.
              </span>
            </label>

            <div className="flex flex-wrap items-center gap-3">
              <button
                type="button"
                disabled={
                  !canImport ||
                  importing ||
                  !confirmedImpact ||
                  stats.readyCount === 0
                }
                onClick={handleExecuteImport}
                className="min-h-[44px] inline-flex items-center gap-2 rounded-lg bg-emerald-700 hover:bg-emerald-800 disabled:bg-slate-300 px-5 py-2 text-xs font-semibold text-white transition-colors"
              >
                <CheckCircle2 className="w-4 h-4" />
                <span>
                  {importing
                    ? 'Importing Validated Records...'
                    : `Confirm & Import ${stats.readyCount} Record${stats.readyCount === 1 ? '' : 's'}`}
                </span>
              </button>
            </div>
          </div>
        </div>
      )}

      {importSummary && (
        <div className="rounded-lg border border-emerald-200 bg-emerald-50 p-4 space-y-2 text-xs text-emerald-950">
          <div className="flex items-center gap-2 font-semibold">
            <CheckCircle2 className="w-4 h-4 text-emerald-700" />
            <span>Universal Import Complete ({moduleConfig.label})</span>
          </div>
          <p className="tabular-nums">
            Created: <strong>{importSummary.created}</strong> · Updated:{' '}
            <strong>{importSummary.updated}</strong> · Skipped:{' '}
            <strong>{importSummary.skipped}</strong>
          </p>
          {importSummary.errors.length > 0 && (
            <ul className="list-disc list-inside text-red-700 max-h-28 overflow-auto">
              {importSummary.errors.slice(0, 20).map((err, i) => (
                <li key={i}>{err}</li>
              ))}
            </ul>
          )}
        </div>
      )}
    </section>
  );
};
