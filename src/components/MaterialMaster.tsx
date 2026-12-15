import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import { Edit2, History, Package, Plus, Search, Sliders, Trash2, Upload, X } from 'lucide-react';
import { formatCurrency, formatQty, todayISO } from '../lib/dateFilter';
import {
  addMaterial,
  adjustMaterialStock,
  deleteMaterial,
  updateMaterialMaster,
} from '../services/inventoryService';
import {
  isAdminOrAboveRole,
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type Material,
  type StockMovement,
  type StockMovementType,
  type UserRole,
} from '../types/inventory';

interface MaterialMasterProps {
  materials: Material[];
  stockMovements: StockMovement[];
  user: User;
  role: UserRole;
  onGoToImport: () => void;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const MaterialMaster: React.FC<MaterialMasterProps> = ({
  materials,
  stockMovements,
  user,
  role,
  onGoToImport,
  onNotify,
}) => {
  const isAdmin = isAdminOrAboveRole(role);
  const canEdit = isOperatorOrAboveRole(role);
  const [viewMode, setViewMode] = useState<'catalog' | 'history'>('catalog');
  const [search, setSearch] = useState('');
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState<Material | null>(null);

  const [materialCode, setMaterialCode] = useState('');
  const [description, setDescription] = useState('');
  const [uom, setUom] = useState('');
  const [storageLocation, setStorageLocation] = useState('');
  const [unitRate, setUnitRate] = useState('');
  const [openingStock, setOpeningStock] = useState('0');
  const [submitting, setSubmitting] = useState(false);

  // Admin stock adjustment modal
  const [adjustTarget, setAdjustTarget] = useState<Material | null>(null);
  const [adjustType, setAdjustType] = useState<StockMovementType>('addition');
  const [adjustDate, setAdjustDate] = useState(todayISO());
  const [adjustQty, setAdjustQty] = useState('');
  const [adjustLocation, setAdjustLocation] = useState('');
  const [adjustRemarks, setAdjustRemarks] = useState('');
  const [adjusting, setAdjusting] = useState(false);

  const filteredMaterials = useMemo(() => {
    const q = search.trim().toLowerCase();
    const sorted = [...materials].sort((a, b) =>
      a.materialCode.localeCompare(b.materialCode)
    );
    if (!q) return sorted;
    return sorted.filter(
      (m) =>
        m.materialCode.toLowerCase().includes(q) ||
        m.description.toLowerCase().includes(q) ||
        m.storageLocation.toLowerCase().includes(q)
    );
  }, [materials, search]);

  const filteredMovements = useMemo(() => {
    const q = search.trim().toLowerCase();
    const sorted = [...stockMovements].sort((a, b) =>
      b.transactionDate.localeCompare(a.transactionDate)
    );
    if (!q) return sorted;
    return sorted.filter(
      (m) =>
        m.materialCode.toLowerCase().includes(q) ||
        m.materialDescription.toLowerCase().includes(q) ||
        m.remarks.toLowerCase().includes(q)
    );
  }, [stockMovements, search]);

  const openAdd = () => {
    setEditing(null);
    setMaterialCode('');
    setDescription('');
    setUom('');
    setStorageLocation('');
    setUnitRate('');
    setOpeningStock('0');
    setShowForm(true);
  };

  const openEdit = (mat: Material) => {
    setEditing(mat);
    setMaterialCode(mat.materialCode);
    setDescription(mat.description);
    setUom(mat.uom);
    setStorageLocation(mat.storageLocation || '');
    setUnitRate(mat.unitRate !== undefined ? String(mat.unitRate) : '');
    setOpeningStock(String(mat.openingStock));
    setShowForm(true);
  };

  const openAdjust = (mat: Material) => {
    setAdjustTarget(mat);
    setAdjustType('addition');
    setAdjustDate(todayISO());
    setAdjustQty('');
    setAdjustLocation(mat.storageLocation || '');
    setAdjustRemarks('');
  };

  const handleSaveMaterial = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;
    setSubmitting(true);
    try {
      const parsedRate = unitRate.trim() !== '' ? Number(unitRate) : undefined;
      if (parsedRate !== undefined && (!Number.isFinite(parsedRate) || parsedRate < 0)) {
        throw new Error('Unit rate must be a non-negative number.');
      }

      if (editing) {
        await updateMaterialMaster(editing, {
          description,
          uom,
          storageLocation,
          unitRate: parsedRate,
        });
        onNotify({ type: 'success', text: `Updated material ${editing.materialCode}.` });
      } else {
        const parsedOpening = Number(openingStock || 0);
        if (!Number.isFinite(parsedOpening) || parsedOpening < 0) {
          throw new Error('Opening stock cannot be negative.');
        }
        await addMaterial(
          {
            materialCode,
            description,
            uom,
            storageLocation,
            unitRate: parsedRate,
            openingStock: parsedOpening,
          },
          user,
          canEdit
        );
        onNotify({ type: 'success', text: `Added material ${materialCode.trim()}.` });
      }
      setShowForm(false);
      setEditing(null);
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to save material.',
      });
    } finally {
      setSubmitting(false);
    }
  };

  const handleDelete = async (mat: Material) => {
    if (!isAdmin) {
      onNotify({ type: 'error', text: 'Only Administrators can delete materials.' });
      return;
    }
    try {
      await deleteMaterial(mat.id);
      onNotify({ type: 'success', text: `Deleted material ${mat.materialCode}.` });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to delete material.',
      });
    }
  };

  const handleAdjustSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!adjustTarget || adjusting) return;
    const rawQty = Number(adjustQty);
    if (!Number.isFinite(rawQty) || (adjustType === 'addition' && rawQty <= 0) || (adjustType !== 'opening' && rawQty === 0)) {
      onNotify({ type: 'error', text: 'Enter a valid adjustment quantity.' });
      return;
    }

    let delta = rawQty;
    if (adjustType === 'opening') {
      if (rawQty < 0) {
        onNotify({ type: 'error', text: 'Opening stock cannot be negative.' });
        return;
      }
      delta = rawQty - adjustTarget.currentStock;
    }

    setAdjusting(true);
    try {
      const nextStock = await adjustMaterialStock(
        {
          materialId: adjustTarget.id,
          movementType: adjustType,
          quantityDelta: delta,
          transactionDate: adjustDate,
          storageLocation: adjustLocation,
          remarks: adjustRemarks || (adjustType === 'addition' ? 'Authorized stock receipt' : 'Authorized stock adjustment'),
        },
        user
      );
      onNotify({
        type: 'success',
        text: `Updated ${adjustTarget.materialCode} stock to ${formatQty(nextStock)} ${adjustTarget.uom}.`,
      });
      setAdjustTarget(null);
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to adjust stock.',
      });
    } finally {
      setAdjusting(false);
    }
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Material Master &amp; Stock</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Live balances · Negative stock prevented atomically · {materials.length} items
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {canEdit && (
            <button
              type="button"
              onClick={onGoToImport}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-2 text-sm font-medium text-slate-700 transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4" />
              <span>Excel Import</span>
            </button>
          )}
          {canEdit && (
            <button
              type="button"
              onClick={openAdd}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-sm font-medium text-white transition-colors whitespace-nowrap shrink-0"
            >
              <Plus className="w-4 h-4" />
              <span>Add Material</span>
            </button>
          )}
        </div>
      </div>

      {showForm && canEdit && (
        <form
          onSubmit={handleSaveMaterial}
          className="bg-white border border-blue-200 rounded-xl p-5 space-y-4 shadow-xs"
        >
          <div className="flex items-center justify-between">
            <h3 className="text-base font-semibold text-slate-900">
              {editing ? `Edit Material (${editing.materialCode})` : 'New Material Item'}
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
              <label htmlFor="mat-code" className="block text-sm font-medium text-slate-700 mb-1">
                Material Code <span className="text-red-600">*</span>
              </label>
              <input
                id="mat-code"
                type="text"
                required
                disabled={!!editing}
                maxLength={SCHEMA_LIMITS.CODE_MAX}
                value={materialCode}
                onChange={(e) => setMaterialCode(e.target.value)}
                placeholder="e.g. MAT-1001"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 disabled:bg-slate-100 px-3.5 py-2 text-sm font-mono focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div className="md:col-span-2">
              <label htmlFor="mat-desc" className="block text-sm font-medium text-slate-700 mb-1">
                Material Description <span className="text-red-600">*</span>
              </label>
              <input
                id="mat-desc"
                type="text"
                required
                maxLength={SCHEMA_LIMITS.DESC_MAX}
                value={description}
                onChange={(e) => setDescription(e.target.value)}
                placeholder="e.g. OPC 53 Grade Cement (50kg Bag)"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="mat-uom" className="block text-sm font-medium text-slate-700 mb-1">
                UOM <span className="text-red-600">*</span>
              </label>
              <input
                id="mat-uom"
                type="text"
                required
                maxLength={SCHEMA_LIMITS.UOM_MAX}
                value={uom}
                onChange={(e) => setUom(e.target.value)}
                placeholder="e.g. Nos, Bags, MT, Kg, Mtr"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="mat-loc" className="block text-sm font-medium text-slate-700 mb-1">
                Storage Location
              </label>
              <input
                id="mat-loc"
                type="text"
                maxLength={SCHEMA_LIMITS.LOCATION_MAX}
                value={storageLocation}
                onChange={(e) => setStorageLocation(e.target.value)}
                placeholder="e.g. Yard A / Bay 2"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="mat-rate" className="block text-sm font-medium text-slate-700 mb-1">
                Unit Rate (optional)
              </label>
              <input
                id="mat-rate"
                type="number"
                step="any"
                min="0"
                value={unitRate}
                onChange={(e) => setUnitRate(e.target.value)}
                placeholder="Leave blank if unavailable"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
              />
            </div>

            {!editing && canEdit && (
              <div>
                <label htmlFor="mat-opening" className="block text-sm font-medium text-slate-700 mb-1">
                  Opening Stock
                </label>
                <input
                  id="mat-opening"
                  type="number"
                  step="any"
                  min="0"
                  value={openingStock}
                  onChange={(e) => setOpeningStock(e.target.value)}
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
                />
              </div>
            )}
          </div>

          <div className="flex items-center justify-end gap-3 pt-1">
            <button
              type="button"
              onClick={() => setShowForm(false)}
              className="min-h-[44px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={submitting}
              className="min-h-[44px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 text-sm font-semibold text-white transition-colors"
            >
              {submitting ? 'Saving...' : editing ? 'Save Changes' : 'Create Material'}
            </button>
          </div>
        </form>
      )}

      {adjustTarget && canEdit && (
        <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4">
          <form
            onSubmit={handleAdjustSubmit}
            className="max-w-lg w-full bg-white rounded-2xl border border-slate-200 p-6 shadow-xl space-y-4"
          >
            <div className="flex items-center justify-between">
              <div>
                <h3 className="text-base font-bold text-slate-900">Authorized Stock Update</h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  {adjustTarget.materialCode} · Current Balance: {formatQty(adjustTarget.currentStock)} {adjustTarget.uom}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setAdjustTarget(null)}
                className="p-2 rounded-lg text-slate-400 hover:bg-slate-100"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
              <div>
                <label className="block text-sm font-medium text-slate-700 mb-1">Movement Type</label>
                <select
                  value={adjustType}
                  onChange={(e) => setAdjustType(e.target.value as StockMovementType)}
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-600 focus:outline-none"
                >
                  <option value="addition">Add Received Stock (+)</option>
                  {(isAdmin || (adjustTarget.openingStock === 0 && adjustTarget.currentStock === 0)) && (
                    <option value="opening">
                      {isAdmin ? 'Set Exact Balance' : 'Set Initial Opening Stock'}
                    </option>
                  )}
                  {isAdmin && (
                    <option value="adjustment">Signed Adjustment (+/-)</option>
                  )}
                </select>
              </div>

              <div>
                <label className="block text-sm font-medium text-slate-700 mb-1">Transaction Date</label>
                <input
                  type="date"
                  required
                  value={adjustDate}
                  onChange={(e) => setAdjustDate(e.target.value)}
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-slate-700 mb-1">
                  {adjustType === 'opening'
                    ? `New Stock (${adjustTarget.uom})`
                    : adjustType === 'addition'
                      ? `Quantity Added (${adjustTarget.uom})`
                      : `Quantity Change (+/- ${adjustTarget.uom})`}
                </label>
                <input
                  type="number"
                  step="any"
                  required
                  value={adjustQty}
                  onChange={(e) => setAdjustQty(e.target.value)}
                  placeholder={adjustType === 'adjustment' ? 'e.g. -5 or 10' : 'e.g. 50'}
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
                />
              </div>

              <div>
                <label className="block text-sm font-medium text-slate-700 mb-1">Storage Location</label>
                <input
                  type="text"
                  maxLength={SCHEMA_LIMITS.LOCATION_MAX}
                  value={adjustLocation}
                  onChange={(e) => setAdjustLocation(e.target.value)}
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
                />
              </div>
            </div>

            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">Remarks / Reference</label>
              <input
                type="text"
                required
                maxLength={SCHEMA_LIMITS.REMARKS_MAX}
                value={adjustRemarks}
                onChange={(e) => setAdjustRemarks(e.target.value)}
                placeholder="e.g. PO-4421 receipt or physical audit reconciliation"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div className="flex items-center justify-end gap-3 pt-2">
              <button
                type="button"
                onClick={() => setAdjustTarget(null)}
                className="min-h-[44px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={adjusting}
                className="min-h-[44px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 text-sm font-semibold text-white"
              >
                {adjusting ? 'Applying...' : 'Apply Stock Update'}
              </button>
            </div>
          </form>
        </div>
      )}

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="p-3.5 border-b border-slate-200 bg-slate-50/70 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          <div className="relative flex-1 max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search material code, description, or location..."
              className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white pl-10 pr-4 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none"
            />
          </div>

          <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg self-start">
            <button
              type="button"
              onClick={() => setViewMode('catalog')}
              className={`min-h-[36px] px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                viewMode === 'catalog'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Stock Balances
            </button>
            <button
              type="button"
              onClick={() => setViewMode('history')}
              className={`min-h-[36px] inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                viewMode === 'history'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <History className="w-3.5 h-3.5" />
              <span>Stock Movements ({stockMovements.length})</span>
            </button>
          </div>
        </div>

        {viewMode === 'catalog' ? (
          filteredMaterials.length === 0 ? (
            <div className="p-10 text-center">
              <Package className="w-9 h-9 text-slate-300 mx-auto mb-2.5" />
              <p className="text-sm font-medium text-slate-700">
                {materials.length === 0 ? 'No materials registered yet' : 'No matching materials'}
              </p>
              <p className="text-xs text-slate-500 mt-1">
                Add items manually or bulk import via Excel/CSV.
              </p>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Code</th>
                    <th className="py-3 px-4">Description</th>
                    <th className="py-3 px-4">UOM</th>
                    <th className="py-3 px-4">Location</th>
                    <th className="py-3 px-4 text-right">Opening</th>
                    <th className="py-3 px-4 text-right">Available</th>
                    <th className="py-3 px-4 text-right">Rate / Value</th>
                    {canEdit && <th className="py-3 px-4 text-right">Actions</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredMaterials.map((mat) => {
                    const lowStock = mat.currentStock <= 0;
                    const value =
                      mat.unitRate !== undefined ? mat.currentStock * mat.unitRate : null;
                    return (
                      <tr key={mat.id} className="hover:bg-slate-50/80">
                        <td className="py-3 px-4 font-mono font-medium text-blue-800 whitespace-nowrap">
                          {mat.materialCode}
                        </td>
                        <td className="py-3 px-4 text-slate-900 font-medium max-w-xs">
                          {mat.description}
                        </td>
                        <td className="py-3 px-4 text-slate-600 whitespace-nowrap">{mat.uom}</td>
                        <td className="py-3 px-4 text-slate-600">
                          {mat.storageLocation || '—'}
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                          {formatQty(mat.openingStock)}
                        </td>
                        <td
                          className={`py-3 px-4 text-right tabular-nums font-semibold ${
                            lowStock ? 'text-red-700' : 'text-slate-900'
                          }`}
                        >
                          {formatQty(mat.currentStock)}
                          {lowStock && (
                            <span className="block text-[11px] font-normal text-red-600">
                              Out of stock
                            </span>
                          )}
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                          {value !== null ? (
                            <>
                              <span className="font-medium text-slate-900">{formatCurrency(value)}</span>
                              <span className="block text-[11px] text-slate-400">
                                @{formatCurrency(mat.unitRate || 0)}
                              </span>
                            </>
                          ) : (
                            '—'
                          )}
                        </td>
                        {canEdit && (
                          <td className="py-3 px-4 text-right whitespace-nowrap">
                            <div className="inline-flex items-center gap-1">
                              {canEdit && (
                                <button
                                  type="button"
                                  onClick={() => openAdjust(mat)}
                                  className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg text-blue-700 hover:bg-blue-50 transition-colors"
                                  title={isAdmin ? 'Add or adjust stock' : 'Add received stock'}
                                >
                                  <Sliders className="w-4 h-4" />
                                </button>
                              )}
                              <button
                                type="button"
                                onClick={() => openEdit(mat)}
                                className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg text-slate-600 hover:bg-slate-100 transition-colors"
                                title="Edit material"
                              >
                                <Edit2 className="w-4 h-4" />
                              </button>
                              {isAdmin && (
                                <button
                                  type="button"
                                  onClick={() => handleDelete(mat)}
                                  className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg text-slate-500 hover:bg-red-50 hover:text-red-700 transition-colors"
                                  title="Delete material"
                                >
                                  <Trash2 className="w-4 h-4" />
                                </button>
                              )}
                            </div>
                          </td>
                        )}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )
        ) : filteredMovements.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            No stock movement records found.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                  <th className="py-3 px-4">Date</th>
                  <th className="py-3 px-4">Material</th>
                  <th className="py-3 px-4">Type</th>
                  <th className="py-3 px-4 text-right">Prev</th>
                  <th className="py-3 px-4 text-right">Change</th>
                  <th className="py-3 px-4 text-right">New Stock</th>
                  <th className="py-3 px-4">Remarks</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {filteredMovements.map((mov) => (
                  <tr key={mov.id} className="hover:bg-slate-50/80">
                    <td className="py-3 px-4 tabular-nums text-slate-700 whitespace-nowrap">
                      {mov.transactionDate}
                    </td>
                    <td className="py-3 px-4">
                      <span className="font-mono font-medium text-blue-800">{mov.materialCode}</span>
                      <span className="block text-xs text-slate-500">{mov.materialDescription}</span>
                    </td>
                    <td className="py-3 px-4 capitalize text-slate-700">{mov.movementType}</td>
                    <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                      {formatQty(mov.previousStock)}
                    </td>
                    <td
                      className={`py-3 px-4 text-right tabular-nums font-medium ${
                        mov.quantityDelta >= 0 ? 'text-emerald-700' : 'text-red-700'
                      }`}
                    >
                      {mov.quantityDelta >= 0 ? `+${formatQty(mov.quantityDelta)}` : formatQty(mov.quantityDelta)}
                    </td>
                    <td className="py-3 px-4 text-right tabular-nums font-semibold text-slate-900">
                      {formatQty(mov.newStock)} {mov.uom}
                    </td>
                    <td className="py-3 px-4 text-slate-600 text-xs">{mov.remarks}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};
