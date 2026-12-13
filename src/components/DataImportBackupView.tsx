import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertTriangle,
  CheckCircle2,
  DatabaseBackup,
  Download,
  FileSpreadsheet,
  ShieldAlert,
  Upload,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import { todayISO } from '../lib/dateFilter';
import {
  bulkImportMaterialMasters,
  bulkImportMaterialStock,
  materialDocId,
  restoreBackupBundle,
  stripTimestamps,
  type BackupBundle,
  type ImportSummary,
  type MaterialMasterImportRow,
  type MaterialStockImportRow,
} from '../services/inventoryService';
import {
  formatRoleLabel,
  isAdminOrAboveRole,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type Employee,
  type EquipmentVehicleMapping,
  type Material,
  type MaterialIssue,
  type StockMovement,
  type UserRole,
} from '../types/inventory';

interface DataImportBackupViewProps {
  materials: Material[];
  employees: Employee[];
  mappings: EquipmentVehicleMapping[];
  materialIssues: MaterialIssue[];
  stockMovements: StockMovement[];
  dieselLedger: DieselLedger | null;
  dieselStockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  user: User;
  role: UserRole;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

interface ParsedMasterPreview {
  rowNum: number;
  materialCode: string;
  description: string;
  uom: string;
  unitRate?: number;
  status: 'new' | 'existing' | 'duplicate-in-file' | 'invalid';
  note: string;
}

interface ParsedStockPreview {
  rowNum: number;
  materialCode: string;
  openingStock: number;
  uom: string;
  storageLocation: string;
  status: 'ready' | 'overwrite' | 'missing-master' | 'duplicate-in-file' | 'invalid';
  note: string;
}

function readField(row: Record<string, unknown>, candidates: string[]): string {
  const keys = Object.keys(row);
  for (const candidate of candidates) {
    const match = keys.find(
      (k) => k.trim().toLowerCase().replace(/[^a-z0-9]/g, '') === candidate
    );
    if (match && row[match] !== undefined && row[match] !== null) {
      return String(row[match]).trim();
    }
  }
  return '';
}

export const DataImportBackupView: React.FC<DataImportBackupViewProps> = ({
  materials,
  employees,
  mappings,
  materialIssues,
  stockMovements,
  dieselLedger,
  dieselStockEntries,
  dieselIssues,
  user,
  role,
  onNotify,
}) => {
  const isAdmin = isAdminOrAboveRole(role);
  const existingMaterialMap = useMemo(() => {
    const map = new Map<string, Material>();
    for (const m of materials) {
      map.set(m.id, m);
    }
    return map;
  }, [materials]);

  // Material Master upload state
  const [masterPreview, setMasterPreview] = useState<ParsedMasterPreview[]>([]);
  const [updateExistingMaster, setUpdateExistingMaster] = useState(true);
  const [importingMaster, setImportingMaster] = useState(false);
  const [masterSummary, setMasterSummary] = useState<ImportSummary | null>(null);

  // Material Stock upload state
  const [stockPreview, setStockPreview] = useState<ParsedStockPreview[]>([]);
  const [stockDate, setStockDate] = useState(todayISO());
  const [updateExistingStock, setUpdateExistingStock] = useState(true);
  const [importingStock, setImportingStock] = useState(false);
  const [stockSummary, setStockSummary] = useState<ImportSummary | null>(null);

  // JSON Backup restore state
  const [restoringBackup, setRestoringBackup] = useState(false);

  const downloadMasterTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([
      {
        'Material Code': 'MAT-1001',
        'Material Description': 'OPC 53 Grade Cement (50kg Bag)',
        UOM: 'Bags',
        'Unit Rate': 395,
      },
      {
        'Material Code': 'MAT-1002',
        'Material Description': 'TMT Steel Bar Fe500D 12mm',
        UOM: 'MT',
        'Unit Rate': 62500,
      },
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Material Master');
    XLSX.writeFile(wb, 'Material_Master_Template.xlsx');
  };

  const downloadStockTemplate = () => {
    const ws = XLSX.utils.json_to_sheet([
      {
        'Material Code': 'MAT-1001',
        'Opening Stock': 500,
        UOM: 'Bags',
        'Storage Location': 'Cement Shed Bay 1',
      },
      {
        'Material Code': 'MAT-1002',
        'Opening Stock': 25.5,
        UOM: 'MT',
        'Storage Location': 'Steel Yard B',
      },
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Material Stock');
    XLSX.writeFile(wb, 'Material_Stock_Template.xlsx');
  };

  const handleMasterFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setMasterSummary(null);
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });

      const seenIds = new Set<string>();
      const parsed: ParsedMasterPreview[] = rawRows.map((row, idx) => {
        const materialCode = readField(row, ['materialcode', 'code', 'matcode']);
        const description = readField(row, ['materialdescription', 'description', 'desc', 'name']);
        const uom = readField(row, ['uom', 'unit', 'unitofmeasure']);
        const rateStr = readField(row, ['unitrate', 'rate', 'price']);
        const parsedRate = rateStr !== '' ? Number(rateStr) : undefined;

        if (!materialCode || !description || !uom) {
          return {
            rowNum: idx + 2,
            materialCode,
            description,
            uom,
            unitRate: parsedRate,
            status: 'invalid',
            note: 'Missing Material Code, Description, or UOM',
          };
        }
        if (parsedRate !== undefined && (!Number.isFinite(parsedRate) || parsedRate < 0)) {
          return {
            rowNum: idx + 2,
            materialCode,
            description,
            uom,
            status: 'invalid',
            note: 'Invalid Unit Rate',
          };
        }
        const matId = materialDocId(materialCode);
        if (seenIds.has(matId)) {
          return {
            rowNum: idx + 2,
            materialCode,
            description,
            uom,
            unitRate: parsedRate,
            status: 'duplicate-in-file',
            note: 'Duplicate Material Code in uploaded file',
          };
        }
        seenIds.add(matId);
        const exists = existingMaterialMap.has(matId);
        return {
          rowNum: idx + 2,
          materialCode,
          description,
          uom,
          unitRate: parsedRate,
          status: exists ? 'existing' : 'new',
          note: exists ? 'Matches existing Material Master' : 'Ready to create',
        };
      });

      setMasterPreview(parsed);
    } catch {
      onNotify({ type: 'error', text: 'Failed to parse Material Master Excel/CSV file.' });
    }
    e.target.value = '';
  };

  const handleConfirmMasterImport = async () => {
    if (!isAdmin || importingMaster) return;
    const validRows: MaterialMasterImportRow[] = masterPreview
      .filter((r) => r.status === 'new' || r.status === 'existing')
      .map((r) => ({
        materialCode: r.materialCode,
        description: r.description,
        uom: r.uom,
        unitRate: r.unitRate,
      }));
    if (validRows.length === 0) {
      onNotify({ type: 'error', text: 'No valid Material Master rows to import.' });
      return;
    }

    setImportingMaster(true);
    try {
      const summary = await bulkImportMaterialMasters(
        validRows,
        updateExistingMaster,
        existingMaterialMap,
        user
      );
      setMasterSummary(summary);
      setMasterPreview([]);
      onNotify({
        type: 'success',
        text: `Material Master upload complete: ${summary.created} created, ${summary.updated} updated, ${summary.skipped} skipped.`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Bulk Material Master import failed.',
      });
    } finally {
      setImportingMaster(false);
    }
  };

  const handleStockFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setStockSummary(null);
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      const rawRows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '' });

      const seenIds = new Set<string>();
      const parsed: ParsedStockPreview[] = rawRows.map((row, idx) => {
        const materialCode = readField(row, ['materialcode', 'code', 'matcode']);
        const stockStr = readField(row, ['openingstock', 'stock', 'qty', 'quantity']);
        const uom = readField(row, ['uom', 'unit', 'unitofmeasure']);
        const storageLocation = readField(row, ['storagelocation', 'location', 'rack', 'yard']);
        const stockNum = Number(stockStr);

        if (!materialCode || !uom || stockStr === '' || !Number.isFinite(stockNum) || stockNum < 0) {
          return {
            rowNum: idx + 2,
            materialCode,
            openingStock: Number.isFinite(stockNum) ? stockNum : 0,
            uom,
            storageLocation,
            status: 'invalid',
            note: 'Requires Material Code, valid Opening Stock (>= 0), and UOM',
          };
        }

        const matId = materialDocId(materialCode);
        if (seenIds.has(matId)) {
          return {
            rowNum: idx + 2,
            materialCode,
            openingStock: stockNum,
            uom,
            storageLocation,
            status: 'duplicate-in-file',
            note: 'Duplicate Material Code in uploaded file',
          };
        }
        seenIds.add(matId);

        const existing = existingMaterialMap.get(matId);
        if (!existing) {
          return {
            rowNum: idx + 2,
            materialCode,
            openingStock: stockNum,
            uom,
            storageLocation,
            status: 'missing-master',
            note: 'Material Code not found in Material Master',
          };
        }

        const hasExistingOpening = existing.openingStock > 0;
        return {
          rowNum: idx + 2,
          materialCode,
          openingStock: stockNum,
          uom,
          storageLocation,
          status: hasExistingOpening ? 'overwrite' : 'ready',
          note: hasExistingOpening
            ? `Current opening stock: ${existing.openingStock} ${existing.uom}`
            : 'Ready to set opening stock',
        };
      });

      setStockPreview(parsed);
    } catch {
      onNotify({ type: 'error', text: 'Failed to parse Material Stock Excel/CSV file.' });
    }
    e.target.value = '';
  };

  const handleConfirmStockImport = async () => {
    if (!isAdmin || importingStock) return;
    const validRows: MaterialStockImportRow[] = stockPreview
      .filter((r) => r.status === 'ready' || r.status === 'overwrite')
      .map((r) => ({
        materialCode: r.materialCode,
        openingStock: r.openingStock,
        uom: r.uom,
        storageLocation: r.storageLocation,
      }));
    if (validRows.length === 0) {
      onNotify({ type: 'error', text: 'No valid Material Stock rows to upload.' });
      return;
    }

    setImportingStock(true);
    try {
      const summary = await bulkImportMaterialStock(
        validRows,
        updateExistingStock,
        stockDate,
        existingMaterialMap,
        user
      );
      setStockSummary(summary);
      setStockPreview([]);
      onNotify({
        type: 'success',
        text: `Material Stock upload complete: ${summary.updated} updated, ${summary.skipped} skipped.`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Bulk Material Stock upload failed.',
      });
    } finally {
      setImportingStock(false);
    }
  };

  const handleDownloadBackup = () => {
    const bundle: BackupBundle = {
      version: '1.0',
      exportedAt: new Date().toISOString(),
      employees: employees.map(stripTimestamps),
      materials: materials.map(stripTimestamps),
      equipmentVehicles: mappings.map(stripTimestamps),
      materialIssues: materialIssues.map(stripTimestamps),
      stockMovements: stockMovements.map(stripTimestamps),
      dieselLedger: dieselLedger ? stripTimestamps(dieselLedger) : null,
      dieselStockEntries: dieselStockEntries.map(stripTimestamps),
      dieselIssues: dieselIssues.map(stripTimestamps),
    };
    const blob = new Blob([JSON.stringify(bundle, null, 2)], {
      type: 'application/json',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Manual_Inventory_Backup_${todayISO()}.json`;
    a.click();
    URL.revokeObjectURL(url);
    onNotify({ type: 'success', text: 'Full JSON backup downloaded.' });
  };

  const handleRestoreBackup = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !isAdmin || restoringBackup) return;
    setRestoringBackup(true);
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as BackupBundle;
      if (!parsed || typeof parsed !== 'object' || !Array.isArray(parsed.materials)) {
        throw new Error('Invalid Manual Inventory JSON backup format.');
      }
      const { restoredCounts } = await restoreBackupBundle(parsed, user);
      onNotify({
        type: 'success',
        text: `Restore finished: ${restoredCounts.employees} employees, ${restoredCounts.materials} materials, ${restoredCounts.equipmentVehicles} equipment pairs added.`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to restore JSON backup.',
      });
    } finally {
      setRestoringBackup(false);
      e.target.value = '';
    }
  };

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-xl font-bold text-slate-900">Data Upload &amp; Backup</h2>
        <p className="text-sm text-slate-500 mt-0.5">
          Separate Excel/CSV imports for Material Master &amp; Material Stock · Employee and Equipment–Vehicle masters remain manual entry only
        </p>
      </div>

      {!isAdmin && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900 flex items-start gap-2.5">
          <ShieldAlert className="w-5 h-5 shrink-0 text-amber-700 mt-0.5" />
          <span>
            You are signed in with <strong>{formatRoleLabel(role)}</strong> access. Bulk Excel uploads and JSON restore require <strong>Administrator</strong> permissions. You can still download a JSON backup snapshot below.
          </span>
        </div>
      )}

      {/* Section 1: Material Master Upload */}
      <section className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 border-b border-slate-100 pb-4">
          <div className="flex items-start gap-3">
            <FileSpreadsheet className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                1. Material Master Bulk Upload (Excel / CSV)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Columns: Material Code, Material Description, UOM, Unit Rate (optional)
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={downloadMasterTemplate}
            className="min-h-[40px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap self-start"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Sample Template</span>
          </button>
        </div>

        <div className="flex flex-col sm:flex-row sm:items-center gap-4">
          <label
            className={`min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg px-4 py-2 text-sm font-medium text-white transition-colors ${
              isAdmin
                ? 'bg-blue-700 hover:bg-blue-800 cursor-pointer'
                : 'bg-slate-300 text-slate-500 cursor-not-allowed'
            }`}
          >
            <Upload className="w-4 h-4" />
            <span>Select Excel / CSV File</span>
            <input
              type="file"
              accept=".xlsx,.xls,.csv"
              disabled={!isAdmin}
              onChange={handleMasterFile}
              className="hidden"
            />
          </label>

          <label className="inline-flex items-center gap-2 text-sm text-slate-700 cursor-pointer">
            <input
              type="checkbox"
              checked={updateExistingMaster}
              onChange={(e) => setUpdateExistingMaster(e.target.checked)}
              className="w-4 h-4 rounded border-slate-300 text-blue-700"
            />
            <span>Update existing Material Master records on duplicate code</span>
          </label>
        </div>

        {masterPreview.length > 0 && (
          <div className="space-y-3 pt-2">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
              <span>
                Parsed <strong>{masterPreview.length}</strong> rows ·{' '}
                {masterPreview.filter((r) => r.status === 'new').length} new ·{' '}
                {masterPreview.filter((r) => r.status === 'existing').length} existing ·{' '}
                {masterPreview.filter((r) => r.status === 'duplicate-in-file' || r.status === 'invalid').length} flagged
              </span>
              <button
                type="button"
                disabled={!isAdmin || importingMaster}
                onClick={handleConfirmMasterImport}
                className="min-h-[40px] px-4 py-2 rounded-lg bg-emerald-700 hover:bg-emerald-800 disabled:bg-slate-300 text-white text-xs font-semibold"
              >
                {importingMaster ? 'Uploading...' : 'Confirm Material Master Upload'}
              </button>
            </div>

            <div className="max-h-60 overflow-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <th className="py-2 px-3">Row</th>
                    <th className="py-2 px-3">Code</th>
                    <th className="py-2 px-3">Description</th>
                    <th className="py-2 px-3">UOM</th>
                    <th className="py-2 px-3">Validation</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {masterPreview.map((r) => (
                    <tr key={`${r.rowNum}-${r.materialCode}`}>
                      <td className="py-2 px-3 tabular-nums">{r.rowNum}</td>
                      <td className="py-2 px-3 font-mono font-medium">{r.materialCode || '—'}</td>
                      <td className="py-2 px-3">{r.description || '—'}</td>
                      <td className="py-2 px-3">{r.uom || '—'}</td>
                      <td
                        className={`py-2 px-3 font-medium ${
                          r.status === 'invalid' || r.status === 'duplicate-in-file'
                            ? 'text-red-700'
                            : r.status === 'existing'
                              ? 'text-amber-700'
                              : 'text-emerald-700'
                        }`}
                      >
                        {r.note}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {masterSummary && <ImportSummaryBox summary={masterSummary} />}
      </section>

      {/* Section 2: Material Stock Upload */}
      <section className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6 space-y-4">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 border-b border-slate-100 pb-4">
          <div className="flex items-start gap-3">
            <FileSpreadsheet className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                2. Material Stock Bulk Upload (Excel / CSV)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Columns: Material Code, Opening Stock, UOM, Storage Location (optional)
              </p>
            </div>
          </div>
          <button
            type="button"
            onClick={downloadStockTemplate}
            className="min-h-[40px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap self-start"
          >
            <Download className="w-3.5 h-3.5" />
            <span>Sample Template</span>
          </button>
        </div>

        <div className="flex flex-wrap items-center gap-4">
          <div>
            <label className="block text-xs font-medium text-slate-600 mb-1">
              Stock Opening Date
            </label>
            <input
              type="date"
              value={stockDate}
              onChange={(e) => setStockDate(e.target.value)}
              className="min-h-[42px] rounded-lg border border-slate-300 px-3 py-1.5 text-sm tabular-nums"
            />
          </div>

          <div className="pt-4">
            <label
              className={`min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg px-4 py-2 text-sm font-medium text-white transition-colors ${
                isAdmin
                  ? 'bg-blue-700 hover:bg-blue-800 cursor-pointer'
                  : 'bg-slate-300 text-slate-500 cursor-not-allowed'
              }`}
            >
              <Upload className="w-4 h-4" />
              <span>Select Stock Excel / CSV</span>
              <input
                type="file"
                accept=".xlsx,.xls,.csv"
                disabled={!isAdmin}
                onChange={handleStockFile}
                className="hidden"
              />
            </label>
          </div>

          <label className="inline-flex items-center gap-2 text-sm text-slate-700 cursor-pointer pt-4">
            <input
              type="checkbox"
              checked={updateExistingStock}
              onChange={(e) => setUpdateExistingStock(e.target.checked)}
              className="w-4 h-4 rounded border-slate-300 text-blue-700"
            />
            <span>Overwrite existing opening stock</span>
          </label>
        </div>

        {stockPreview.length > 0 && (
          <div className="space-y-3 pt-2">
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
              <span>
                Parsed <strong>{stockPreview.length}</strong> rows ·{' '}
                {stockPreview.filter((r) => r.status === 'ready' || r.status === 'overwrite').length} valid ·{' '}
                {stockPreview.filter((r) => r.status === 'missing-master' || r.status === 'invalid' || r.status === 'duplicate-in-file').length} errors/skipped
              </span>
              <button
                type="button"
                disabled={!isAdmin || importingStock}
                onClick={handleConfirmStockImport}
                className="min-h-[40px] px-4 py-2 rounded-lg bg-emerald-700 hover:bg-emerald-800 disabled:bg-slate-300 text-white text-xs font-semibold"
              >
                {importingStock ? 'Uploading...' : 'Confirm Material Stock Upload'}
              </button>
            </div>

            <div className="max-h-60 overflow-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                    <th className="py-2 px-3">Row</th>
                    <th className="py-2 px-3">Material Code</th>
                    <th className="py-2 px-3 text-right">Opening Stock</th>
                    <th className="py-2 px-3">UOM</th>
                    <th className="py-2 px-3">Location</th>
                    <th className="py-2 px-3">Validation</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {stockPreview.map((r) => (
                    <tr key={`${r.rowNum}-${r.materialCode}`}>
                      <td className="py-2 px-3 tabular-nums">{r.rowNum}</td>
                      <td className="py-2 px-3 font-mono font-medium">{r.materialCode || '—'}</td>
                      <td className="py-2 px-3 text-right tabular-nums">{r.openingStock}</td>
                      <td className="py-2 px-3">{r.uom || '—'}</td>
                      <td className="py-2 px-3">{r.storageLocation || '—'}</td>
                      <td
                        className={`py-2 px-3 font-medium ${
                          r.status === 'ready'
                            ? 'text-emerald-700'
                            : r.status === 'overwrite'
                              ? 'text-amber-700'
                              : 'text-red-700'
                        }`}
                      >
                        {r.note}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {stockSummary && <ImportSummaryBox summary={stockSummary} />}
      </section>

      {/* Section 3: JSON Backup & Restore */}
      <section className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6 space-y-4">
        <div className="flex items-start gap-3 border-b border-slate-100 pb-4">
          <DatabaseBackup className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
          <div>
            <h3 className="text-base font-semibold text-slate-900">
              3. JSON Backup &amp; Restore
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Export a complete JSON archive of masters, stocks, and transactions, or restore master records from a backup file.
            </p>
          </div>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          <button
            type="button"
            onClick={handleDownloadBackup}
            className="min-h-[44px] inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-4 py-2 text-sm font-medium text-slate-800 transition-colors"
          >
            <Download className="w-4 h-4 text-blue-700" />
            <span>Download Full JSON Backup</span>
          </button>

          {isAdmin && (
            <label className="min-h-[44px] inline-flex items-center gap-2 rounded-lg bg-slate-900 hover:bg-slate-800 px-4 py-2 text-sm font-medium text-white cursor-pointer transition-colors">
              <Upload className="w-4 h-4" />
              <span>{restoringBackup ? 'Restoring...' : 'Restore Masters from JSON'}</span>
              <input
                type="file"
                accept=".json"
                disabled={restoringBackup}
                onChange={handleRestoreBackup}
                className="hidden"
              />
            </label>
          )}
        </div>
      </section>
    </div>
  );
};

const ImportSummaryBox: React.FC<{ summary: ImportSummary }> = ({ summary }) => (
  <div className="rounded-lg border border-slate-200 bg-slate-50 p-4 space-y-2 text-xs">
    <div className="flex items-center gap-2 font-semibold text-slate-900">
      <CheckCircle2 className="w-4 h-4 text-emerald-700" />
      <span>Upload Summary</span>
    </div>
    <p className="text-slate-700 tabular-nums">
      Created: <strong>{summary.created}</strong> · Updated: <strong>{summary.updated}</strong> · Skipped: <strong>{summary.skipped}</strong>
    </p>
    {summary.errors.length > 0 && (
      <div className="text-red-700 space-y-1 pt-1">
        <div className="flex items-center gap-1 font-medium">
          <AlertTriangle className="w-3.5 h-3.5" />
          <span>Warnings / Errors ({summary.errors.length})</span>
        </div>
        <ul className="list-disc list-inside max-h-28 overflow-auto">
          {summary.errors.slice(0, 20).map((err, i) => (
            <li key={i}>{err}</li>
          ))}
        </ul>
      </div>
    )}
  </div>
);
