import React, { useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertCircle,
  AlertTriangle,
  ArrowLeftRight,
  Download,
  Edit2,
  FileSpreadsheet,
  Plus,
  Search,
  Trash2,
  Truck,
  Upload,
  X,
} from 'lucide-react';
import {
  buildEquipmentMasterWorkbook,
  buildThreeSheetTemplateWorkbook,
  parseEquipmentExcelFile,
} from '../lib/dieselWorkbookProcessor';
import { formatFirestoreError } from '../lib/firebase';
import {
  addEquipmentVehicleMapping,
  deleteEquipmentVehicleMapping,
  importEquipmentVehicleMappingsBulk,
  updateEquipmentVehicleMapping,
} from '../services/inventoryService';
import {
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type EquipmentVehicleMapping,
  type UserRole,
} from '../types/inventory';

interface EquipmentVehicleMasterProps {
  mappings: EquipmentVehicleMapping[];
  isLoadingCloud?: boolean;
  user: User;
  role: UserRole;
  isTemporaryMode: boolean;
  onTemporaryAdd: (input: {
    equipmentNumber: string;
    vehicleNumber: string;
    description: string;
  }) => void;
  onTemporaryUpdate: (
    item: EquipmentVehicleMapping,
    updates: { equipmentNumber: string; vehicleNumber: string; description: string }
  ) => void;
  onTemporaryDelete: (item: EquipmentVehicleMapping) => void;
  onTemporaryBulkImport: (
    rows: { equipmentNumber: string; vehicleNumber: string; description: string }[]
  ) => { created: number; updated: number; conflicts: string[] };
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

export const EquipmentVehicleMaster: React.FC<EquipmentVehicleMasterProps> = ({
  mappings,
  isLoadingCloud = false,
  user,
  role,
  isTemporaryMode,
  onTemporaryAdd,
  onTemporaryUpdate,
  onTemporaryDelete,
  onTemporaryBulkImport,
  onNotify,
}) => {
  const canEdit = isOperatorOrAboveRole(role);
  const [search, setSearch] = useState('');
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState<EquipmentVehicleMapping | null>(null);
  const [confirmDelete, setConfirmDelete] = useState<EquipmentVehicleMapping | null>(null);

  const [equipmentNumber, setEquipmentNumber] = useState('');
  const [vehicleNumber, setVehicleNumber] = useState('');
  const [description, setDescription] = useState('');
  const [submitting, setSubmitting] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const [uploadingExcel, setUploadingExcel] = useState(false);
  const [formError, setFormError] = useState<string | null>(null);
  const [importError, setImportError] = useState<string | null>(null);
  const [deleteError, setDeleteError] = useState<string | null>(null);
  const [importPreview, setImportPreview] = useState<{
    fileName: string;
    rows: { equipmentNumber: string; vehicleNumber: string; description: string }[];
    warnings: string[];
  } | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const sorted = [...mappings].sort((a, b) =>
      (a.equipmentNumber || '').localeCompare(b.equipmentNumber || '')
    );
    if (!q) return sorted;
    return sorted.filter(
      (m) =>
        (m.equipmentNumber || '').toLowerCase().includes(q) ||
        (m.vehicleNumber || '').toLowerCase().includes(q) ||
        (m.description || '').toLowerCase().includes(q)
    );
  }, [mappings, search]);

  const openAdd = () => {
    setFormError(null);
    setEditing(null);
    setEquipmentNumber('');
    setVehicleNumber('');
    setDescription('');
    setShowForm(true);
  };

  const openEdit = (item: EquipmentVehicleMapping) => {
    setFormError(null);
    setEditing(item);
    setEquipmentNumber(item.equipmentNumber);
    setVehicleNumber(item.vehicleNumber);
    setDescription(item.description || '');
    setShowForm(true);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;
    setFormError(null);
    setSubmitting(true);
    try {
      if (editing) {
        if (isTemporaryMode) {
          onTemporaryUpdate(editing, { equipmentNumber, vehicleNumber, description });
        } else {
          await updateEquipmentVehicleMapping(editing, {
            equipmentNumber,
            vehicleNumber,
            description,
          });
        }
        onNotify({
          type: 'success',
          text: `Updated 1-to-1 pair: ${equipmentNumber.trim()} ↔ ${vehicleNumber.trim()}.`,
        });
      } else {
        if (isTemporaryMode) {
          onTemporaryAdd({ equipmentNumber, vehicleNumber, description });
        } else {
          await addEquipmentVehicleMapping(
            { equipmentNumber, vehicleNumber, description },
            user.uid
          );
        }
        onNotify({
          type: 'success',
          text: `Mapped ${equipmentNumber.trim()} ↔ ${vehicleNumber.trim()}.`,
        });
      }
      setShowForm(false);
      setEditing(null);
      setFormError(null);
    } catch (err) {
      const msg = formatFirestoreError(err);
      setFormError(msg);
      onNotify({
        type: 'error',
        text: msg,
      });
    } finally {
      setSubmitting(false);
    }
  };

  const handleConfirmDelete = async () => {
    if (!confirmDelete || deleting) return;
    setDeleting(true);
    setDeleteError(null);
    try {
      if (isTemporaryMode) {
        onTemporaryDelete(confirmDelete);
      } else {
        await deleteEquipmentVehicleMapping(confirmDelete);
      }
      onNotify({
        type: 'success',
        text: `Deleted mapping ${confirmDelete.equipmentNumber} ↔ ${confirmDelete.vehicleNumber}. Historical diesel issues remain intact.`,
      });
      setConfirmDelete(null);
      setDeleteError(null);
    } catch (err) {
      const msg = formatFirestoreError(err);
      setDeleteError(msg);
      onNotify({
        type: 'error',
        text: msg,
      });
    } finally {
      setDeleting(false);
    }
  };

  const handleExcelPick = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const parsed = await parseEquipmentExcelFile(buf);
      setImportPreview({
        fileName: file.name,
        rows: parsed.rows,
        warnings: parsed.warnings,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: formatFirestoreError(err),
      });
    }
  };

  const handleConfirmExcelImport = async () => {
    if (!importPreview || importPreview.rows.length === 0 || uploadingExcel) return;
    setUploadingExcel(true);
    setImportError(null);
    try {
      if (isTemporaryMode) {
        const res = onTemporaryBulkImport(importPreview.rows);
        onNotify({
          type: res.conflicts.length > 0 && res.created + res.updated === 0 ? 'error' : 'success',
          text: `Imported ${res.created} new, updated ${res.updated}${
            res.conflicts.length > 0 ? `, ${res.conflicts.length} conflict(s) skipped` : ''
          } (Temporary Session).`,
        });
      } else {
        const res = await importEquipmentVehicleMappingsBulk(importPreview.rows, user);
        if (res.created + res.updated === 0 && res.errors.length > 0) {
          const msg = res.errors.slice(0, 3).join(' | ');
          setImportError(msg);
          onNotify({ type: 'error', text: msg });
          return;
        }
        onNotify({
          type: res.created + res.updated > 0 ? 'success' : 'error',
          text: `Saved ${res.created} new, updated ${res.updated}, skipped ${res.skipped} pair(s).`,
        });
      }
      setImportPreview(null);
      setImportError(null);
    } catch (err) {
      const msg = formatFirestoreError(err);
      setImportError(msg);
      onNotify({
        type: 'error',
        text: msg,
      });
    } finally {
      setUploadingExcel(false);
    }
  };

  const handleDownloadEquipmentMaster = async () => {
    const { buffer, fileName } = await buildEquipmentMasterWorkbook(mappings);
    downloadArrayBuffer(buffer, fileName);
    onNotify({ type: 'success', text: `Downloaded ${fileName}.` });
  };

  const handleDownloadTemplate = async () => {
    const { buffer, fileName } = await buildThreeSheetTemplateWorkbook();
    downloadArrayBuffer(buffer, fileName);
    onNotify({ type: 'success', text: `Downloaded ${fileName}.` });
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Equipment Master</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Strict 1-to-1 Equipment Number ↔ Vehicle Number pairs · {mappings.length} active
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            onClick={handleDownloadEquipmentMaster}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-2 text-sm font-medium text-slate-700 whitespace-nowrap"
          >
            <Download className="w-4 h-4 text-blue-700" />
            <span>Download Equipment Master</span>
          </button>
          <button
            type="button"
            onClick={handleDownloadTemplate}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-2 text-sm font-medium text-slate-700 whitespace-nowrap"
          >
            <FileSpreadsheet className="w-4 h-4 text-blue-700" />
            <span>Download Excel Template</span>
          </button>
          {canEdit && (
            <>
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls"
                onChange={handleExcelPick}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-blue-200 bg-blue-50 hover:bg-blue-100 px-3.5 py-2 text-sm font-medium text-blue-800 whitespace-nowrap"
              >
                <Upload className="w-4 h-4" />
                <span>Upload Excel</span>
              </button>
              <button
                type="button"
                onClick={openAdd}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-sm font-semibold text-white whitespace-nowrap"
              >
                <Plus className="w-4 h-4" />
                <span>Add Pair</span>
              </button>
            </>
          )}
        </div>
      </div>

      {/* Excel Import Preview Panel */}
      {importPreview && canEdit && (
        <div className="bg-white border border-blue-300 rounded-xl p-5 space-y-4 shadow-xs">
          <div className="flex items-start justify-between gap-3">
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                Equipment Excel Preview · {importPreview.fileName}
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                {importPreview.rows.length} valid pair(s) ready to import
              </p>
            </div>
            <button
              type="button"
              onClick={() => setImportPreview(null)}
              className="p-1.5 rounded-lg text-slate-400 hover:bg-slate-100"
            >
              <X className="w-4 h-4" />
            </button>
          </div>

          {importPreview.warnings.length > 0 && (
            <div className="rounded-lg border border-amber-200 bg-amber-50 p-3 text-xs text-amber-900 space-y-1">
              {importPreview.warnings.slice(0, 5).map((w, i) => (
                <p key={i} className="flex items-center gap-1.5">
                  <AlertCircle className="w-3.5 h-3.5 shrink-0" />
                  <span>{w}</span>
                </p>
              ))}
            </div>
          )}

          {importPreview.rows.length > 0 && (
            <div className="max-h-56 overflow-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-50 border-b border-slate-200">
                  <tr>
                    <th className="py-2 px-3">Equipment Number</th>
                    <th className="py-2 px-3">Vehicle Number</th>
                    <th className="py-2 px-3">Description</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {importPreview.rows.slice(0, 30).map((r, i) => (
                    <tr key={i}>
                      <td className="py-2 px-3 font-mono font-semibold text-blue-800">
                        {r.equipmentNumber}
                      </td>
                      <td className="py-2 px-3 font-mono text-slate-900">{r.vehicleNumber}</td>
                      <td className="py-2 px-3 text-slate-600">{r.description || '—'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}

          {importError && (
            <div
              role="alert"
              className="rounded-lg border border-red-300 bg-red-50 px-3.5 py-2.5 text-xs text-red-800 break-words"
            >
              <strong>Import failed:</strong> {importError}
            </div>
          )}

          <div className="flex justify-end gap-2.5">
            <button
              type="button"
              onClick={() => {
                setImportPreview(null);
                setImportError(null);
              }}
              className="min-h-[42px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700"
            >
              Cancel
            </button>
            <button
              type="button"
              disabled={uploadingExcel || importPreview.rows.length === 0}
              onClick={handleConfirmExcelImport}
              className="min-h-[42px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 text-sm font-semibold text-white"
            >
              {uploadingExcel
                ? 'Importing...'
                : `Import ${importPreview.rows.length} Pair(s)`}
            </button>
          </div>
        </div>
      )}

      {/* Manual Add / Edit Form */}
      {showForm && canEdit && (
        <form
          onSubmit={handleSubmit}
          className="bg-white border border-blue-200 rounded-xl p-5 space-y-4 shadow-xs"
        >
          <div className="flex items-center justify-between border-b border-slate-100 pb-3">
            <h3 className="text-base font-semibold text-slate-900">
              {editing ? 'Edit Equipment–Vehicle Pair' : 'New Equipment–Vehicle Pair'}
            </h3>
            <button
              type="button"
              onClick={() => setShowForm(false)}
              className="p-2 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
              aria-label="Close form"
            >
              <X className="w-4 h-4" />
            </button>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div>
              <label htmlFor="eq-num" className="block text-sm font-medium text-slate-700 mb-1">
                Equipment Number <span className="text-red-600">*</span>
              </label>
              <input
                id="eq-num"
                type="text"
                required
                maxLength={SCHEMA_LIMITS.CODE_MAX}
                value={equipmentNumber}
                onChange={(e) => setEquipmentNumber(e.target.value)}
                placeholder="e.g. EQ-001"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm font-mono focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="veh-num" className="block text-sm font-medium text-slate-700 mb-1">
                Vehicle Number <span className="text-red-600">*</span>
              </label>
              <input
                id="veh-num"
                type="text"
                required
                maxLength={SCHEMA_LIMITS.CODE_MAX}
                value={vehicleNumber}
                onChange={(e) => setVehicleNumber(e.target.value)}
                placeholder="e.g. PB-XX-1234"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm font-mono focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="eq-desc" className="block text-sm font-medium text-slate-700 mb-1">
                Description (optional)
              </label>
              <input
                id="eq-desc"
                type="text"
                maxLength={SCHEMA_LIMITS.SHORT_DESC_MAX}
                value={description}
                onChange={(e) => setDescription(e.target.value)}
                placeholder="e.g. 20T Hydraulic Excavator"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>
          </div>

          {formError && (
            <div
              role="alert"
              className="rounded-lg border border-red-300 bg-red-50 px-3.5 py-2.5 text-xs text-red-800 break-words"
            >
              <strong>Save failed:</strong> {formError}
            </div>
          )}

          <div className="flex items-center justify-end gap-3 pt-1">
            <button
              type="button"
              onClick={() => {
                setShowForm(false);
                setFormError(null);
              }}
              className="min-h-[44px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={submitting}
              className="min-h-[44px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 text-sm font-semibold text-white"
            >
              {submitting ? 'Saving...' : editing ? 'Save Mapping' : 'Create Mapping'}
            </button>
          </div>
        </form>
      )}

      {/* Search & List */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="p-3.5 border-b border-slate-200 bg-slate-50/70">
          <div className="relative max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search Equipment Number or Vehicle Number..."
              className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white pl-10 pr-4 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none"
            />
          </div>
        </div>

        {filtered.length === 0 ? (
          <div className="p-10 text-center">
            <Truck className="w-9 h-9 text-slate-300 mx-auto mb-2.5" />
            <p className="text-sm font-medium text-slate-700">
              {isLoadingCloud && !isTemporaryMode && mappings.length === 0
                ? 'Loading Equipment–Vehicle pairs from Firestore...'
                : mappings.length === 0
                  ? 'No Equipment–Vehicle pairs registered yet'
                  : 'No matching equipment or vehicles'}
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Add 1-to-1 pairs manually or via Excel upload so Diesel Issue auto-fills matching numbers.
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                  <th className="py-3 px-4">Equipment Number</th>
                  <th className="py-3 px-4 text-center w-10">Pair</th>
                  <th className="py-3 px-4">Vehicle Number</th>
                  <th className="py-3 px-4">Description</th>
                  {canEdit && <th className="py-3 px-4 text-right">Actions</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {filtered.map((item) => (
                  <tr key={item.id} className="hover:bg-slate-50/80">
                    <td className="py-3 px-4 font-mono font-semibold text-blue-800 whitespace-nowrap">
                      {item.equipmentNumber}
                    </td>
                    <td className="py-3 px-4 text-center text-slate-400">
                      <ArrowLeftRight className="w-4 h-4 inline" />
                    </td>
                    <td className="py-3 px-4 font-mono font-semibold text-slate-900 whitespace-nowrap">
                      {item.vehicleNumber}
                    </td>
                    <td className="py-3 px-4 text-slate-600">{item.description || '—'}</td>
                    {canEdit && (
                      <td className="py-3 px-4 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => openEdit(item)}
                            className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-slate-200 text-xs font-medium text-slate-700 hover:bg-blue-50 hover:text-blue-700"
                            title="Edit pair"
                          >
                            <Edit2 className="w-3.5 h-3.5" />
                            <span>Edit</span>
                          </button>
                          <button
                            type="button"
                            onClick={() => setConfirmDelete(item)}
                            className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-red-200 text-xs font-medium text-red-700 hover:bg-red-50"
                            title="Delete pair"
                          >
                            <Trash2 className="w-3.5 h-3.5" />
                            <span>Delete</span>
                          </button>
                        </div>
                      </td>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Confirmation Modal */}
      {confirmDelete && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="max-w-md w-full bg-white rounded-xl border border-slate-200 p-5 shadow-xl space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-lg bg-red-50 text-red-700 flex items-center justify-center shrink-0">
                <AlertTriangle className="w-5 h-5" />
              </div>
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  Delete Equipment Mapping?
                </h3>
                <p className="text-sm text-slate-600 mt-1">
                  Removing <strong className="font-mono">{confirmDelete.equipmentNumber}</strong> ↔{' '}
                  <strong className="font-mono">{confirmDelete.vehicleNumber}</strong> will NOT delete historical Diesel Issue records.
                </p>
              </div>
            </div>
            {deleteError && (
              <div
                role="alert"
                className="rounded-lg border border-red-300 bg-red-50 px-3 py-2 text-xs text-red-800 break-words"
              >
                <strong>Delete failed:</strong> {deleteError}
              </div>
            )}
            <div className="flex items-center justify-end gap-2.5 pt-2 border-t border-slate-100">
              <button
                type="button"
                disabled={deleting}
                onClick={() => {
                  setConfirmDelete(null);
                  setDeleteError(null);
                }}
                className="min-h-[42px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="button"
                disabled={deleting}
                onClick={handleConfirmDelete}
                className="min-h-[42px] px-4 py-2 rounded-lg bg-red-600 hover:bg-red-700 text-sm font-semibold text-white"
              >
                {deleting ? 'Deleting...' : 'Delete Mapping'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
