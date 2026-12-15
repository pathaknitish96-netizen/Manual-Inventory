import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import { ArrowLeftRight, Edit2, Plus, Search, Trash2, Truck, Upload, X } from 'lucide-react';
import {
  addEquipmentVehicleMapping,
  deleteEquipmentVehicleMapping,
  updateEquipmentVehicleMapping,
} from '../services/inventoryService';
import {
  isAdminOrAboveRole,
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type EquipmentVehicleMapping,
  type UserRole,
} from '../types/inventory';

interface EquipmentVehicleMasterProps {
  mappings: EquipmentVehicleMapping[];
  user: User;
  role: UserRole;
  onGoToImport?: () => void;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const EquipmentVehicleMaster: React.FC<EquipmentVehicleMasterProps> = ({
  mappings,
  user,
  role,
  onGoToImport,
  onNotify,
}) => {
  const isAdmin = isAdminOrAboveRole(role);
  const canEdit = isOperatorOrAboveRole(role);
  const [search, setSearch] = useState('');
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState<EquipmentVehicleMapping | null>(null);

  const [equipmentNumber, setEquipmentNumber] = useState('');
  const [vehicleNumber, setVehicleNumber] = useState('');
  const [description, setDescription] = useState('');
  const [submitting, setSubmitting] = useState(false);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const sorted = [...mappings].sort((a, b) =>
      a.equipmentNumber.localeCompare(b.equipmentNumber)
    );
    if (!q) return sorted;
    return sorted.filter(
      (m) =>
        m.equipmentNumber.toLowerCase().includes(q) ||
        m.vehicleNumber.toLowerCase().includes(q) ||
        m.description.toLowerCase().includes(q)
    );
  }, [mappings, search]);

  const openAdd = () => {
    setEditing(null);
    setEquipmentNumber('');
    setVehicleNumber('');
    setDescription('');
    setShowForm(true);
  };

  const openEdit = (item: EquipmentVehicleMapping) => {
    setEditing(item);
    setEquipmentNumber(item.equipmentNumber);
    setVehicleNumber(item.vehicleNumber);
    setDescription(item.description || '');
    setShowForm(true);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;
    setSubmitting(true);
    try {
      if (editing) {
        await updateEquipmentVehicleMapping(editing, {
          equipmentNumber,
          vehicleNumber,
          description,
        });
        onNotify({
          type: 'success',
          text: `Updated 1-to-1 mapping: ${equipmentNumber.trim()} ↔ ${vehicleNumber.trim()}.`,
        });
      } else {
        await addEquipmentVehicleMapping(
          { equipmentNumber, vehicleNumber, description },
          user.uid
        );
        onNotify({
          type: 'success',
          text: `Mapped ${equipmentNumber.trim()} ↔ ${vehicleNumber.trim()}.`,
        });
      }
      setShowForm(false);
      setEditing(null);
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to save mapping.',
      });
    } finally {
      setSubmitting(false);
    }
  };

  const handleDelete = async (item: EquipmentVehicleMapping) => {
    if (!isAdmin) {
      onNotify({ type: 'error', text: 'Only Administrators can delete equipment mappings.' });
      return;
    }
    try {
      await deleteEquipmentVehicleMapping(item);
      onNotify({
        type: 'success',
        text: `Deleted mapping ${item.equipmentNumber} ↔ ${item.vehicleNumber}.`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to delete mapping.',
      });
    }
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Equipment &amp; Vehicle Master</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Strict 1-to-1 paired mapping · {mappings.length} active pairs
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {canEdit && onGoToImport && (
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
              <span>Add Mapping</span>
            </button>
          )}
        </div>
      </div>

      {showForm && canEdit && (
        <form
          onSubmit={handleSubmit}
          className="bg-white border border-blue-200 rounded-xl p-5 space-y-4 shadow-xs"
        >
          <div className="flex items-center justify-between">
            <h3 className="text-base font-semibold text-slate-900">
              {editing ? 'Edit Equipment–Vehicle Pair' : 'New Equipment–Vehicle Mapping'}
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
                Asset Description (optional)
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
              {submitting ? 'Saving...' : editing ? 'Save Mapping' : 'Create Mapping'}
            </button>
          </div>
        </form>
      )}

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
              {mappings.length === 0
                ? 'No Equipment–Vehicle mappings created yet'
                : 'No matching equipment or vehicles'}
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Add 1-to-1 pairs here so Diesel Issue auto-matches Equipment and Vehicle numbers.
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
                    <td className="py-3 px-4 text-slate-600">
                      {item.description || '—'}
                    </td>
                    {canEdit && (
                      <td className="py-3 px-4 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => openEdit(item)}
                            className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg text-slate-600 hover:bg-blue-50 hover:text-blue-700 transition-colors"
                            title="Edit mapping"
                          >
                            <Edit2 className="w-4 h-4" />
                          </button>
                          {isAdmin && (
                            <button
                              type="button"
                              onClick={() => handleDelete(item)}
                              className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg text-slate-500 hover:bg-red-50 hover:text-red-700 transition-colors"
                              title="Delete mapping"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          )}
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
    </div>
  );
};
