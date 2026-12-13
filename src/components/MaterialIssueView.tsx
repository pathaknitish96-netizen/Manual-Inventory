import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import { AlertCircle, CheckCircle2, ClipboardCheck, Eye } from 'lucide-react';
import {
  createDefaultDateFilter,
  formatQty,
  generateId,
  matchesDateFilter,
  todayISO,
} from '../lib/dateFilter';
import { issueMaterialAtomic } from '../services/inventoryService';
import {
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type DateFilterState,
  type Employee,
  type Material,
  type MaterialIssue,
  type UserRole,
} from '../types/inventory';
import { DateFilterBar } from './DateFilterBar';
import { SearchableSelect, type SelectOption } from './SearchableSelect';

interface MaterialIssueViewProps {
  employees: Employee[];
  materials: Material[];
  materialIssues: MaterialIssue[];
  user: User;
  role: UserRole;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const MaterialIssueView: React.FC<MaterialIssueViewProps> = ({
  employees,
  materials,
  materialIssues,
  user,
  role,
  onNotify,
}) => {
  const canIssue = isOperatorOrAboveRole(role);
  const [transactionDate, setTransactionDate] = useState(todayISO());
  const [employeeId, setEmployeeId] = useState('');
  const [materialId, setMaterialId] = useState('');
  const [quantity, setQuantity] = useState('');
  const [remarks, setRemarks] = useState('');
  const [txId, setTxId] = useState(() => generateId('mi'));
  const [submitting, setSubmitting] = useState(false);

  const [dateFilter, setDateFilter] = useState<DateFilterState>(() =>
    createDefaultDateFilter()
  );

  const employeeOptions: SelectOption[] = useMemo(
    () =>
      [...employees]
        .sort((a, b) => a.employeeCode.localeCompare(b.employeeCode))
        .map((e) => ({
          value: e.id,
          label: `${e.employeeCode} — ${e.employeeName}`,
          sublabel: e.department,
          searchText: `${e.employeeCode} ${e.employeeName} ${e.department}`,
        })),
    [employees]
  );

  const materialOptions: SelectOption[] = useMemo(
    () =>
      [...materials]
        .sort((a, b) => a.materialCode.localeCompare(b.materialCode))
        .map((m) => ({
          value: m.id,
          label: `${m.materialCode} — ${m.description}`,
          sublabel: `Available: ${formatQty(m.currentStock)} ${m.uom}${
            m.storageLocation ? ` · ${m.storageLocation}` : ''
          }`,
          searchText: `${m.materialCode} ${m.description} ${m.uom} ${m.storageLocation}`,
        })),
    [materials]
  );

  const selectedEmployee = useMemo(
    () => employees.find((e) => e.id === employeeId) || null,
    [employees, employeeId]
  );

  const selectedMaterial = useMemo(
    () => materials.find((m) => m.id === materialId) || null,
    [materials, materialId]
  );

  const parsedQty = Number(quantity);
  const insufficientStock =
    !!selectedMaterial &&
    Number.isFinite(parsedQty) &&
    parsedQty > selectedMaterial.currentStock;

  const filteredIssues = useMemo(
    () =>
      materialIssues
        .filter((item) => matchesDateFilter(item.transactionDate, dateFilter))
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [materialIssues, dateFilter]
  );

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;

    if (!selectedEmployee) {
      onNotify({ type: 'error', text: 'Please select an Employee.' });
      return;
    }
    if (!selectedMaterial) {
      onNotify({ type: 'error', text: 'Please select a Material.' });
      return;
    }
    if (!Number.isFinite(parsedQty) || parsedQty <= 0) {
      onNotify({ type: 'error', text: 'Enter a valid Issue Quantity greater than 0.' });
      return;
    }
    if (parsedQty > selectedMaterial.currentStock) {
      onNotify({
        type: 'error',
        text: `Insufficient stock. Available balance is ${formatQty(selectedMaterial.currentStock)} ${selectedMaterial.uom}.`,
      });
      return;
    }

    setSubmitting(true);
    try {
      const { balanceAfter } = await issueMaterialAtomic(
        {
          txId,
          transactionDate,
          employeeId: selectedEmployee.id,
          materialId: selectedMaterial.id,
          quantity: parsedQty,
          remarks,
        },
        user
      );

      onNotify({
        type: 'success',
        text: `Issued ${formatQty(parsedQty)} ${selectedMaterial.uom} of ${selectedMaterial.materialCode} to ${selectedEmployee.employeeName}. Remaining stock: ${formatQty(balanceAfter)} ${selectedMaterial.uom}.`,
      });

      // Reset issue quantities & generate fresh idempotency txId for next entry
      setQuantity('');
      setRemarks('');
      setTxId(generateId('mi'));
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Material issue failed.',
      });
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-xl font-bold text-slate-900">Material Issue</h2>
        <p className="text-sm text-slate-500 mt-0.5">
          Atomic stock deduction · Real-time conflict protection · Prevents negative balances
        </p>
      </div>

      {!canIssue ? (
        <div className="rounded-xl border border-slate-200 bg-white p-4 text-sm text-slate-700 flex items-center gap-2.5">
          <Eye className="w-4 h-4 text-blue-700 shrink-0" />
          <span>
            You have <strong>View Only</strong> access. You can inspect the Material Issue Register below, while issuing materials requires Store Operator or Administrator permissions.
          </span>
        </div>
      ) : (
        <form
          onSubmit={handleSubmit}
          className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6 space-y-5"
        >
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          <div>
            <label htmlFor="mi-date" className="block text-sm font-medium text-slate-700 mb-1.5">
              Transaction Date <span className="text-red-600">*</span>
            </label>
            <input
              id="mi-date"
              type="date"
              required
              value={transactionDate}
              onChange={(e) => setTransactionDate(e.target.value)}
              className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
            />
          </div>

          <SearchableSelect
            id="mi-emp"
            label="Employee Code"
            placeholder="Select Employee Code..."
            options={employeeOptions}
            value={employeeId}
            onChange={setEmployeeId}
            required
            emptyMessage="No employees found. Add employees in Employee Master first."
          />

          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1.5">
              Employee Name &amp; Department
            </label>
            <div className="min-h-[44px] rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2 flex items-center text-sm">
              {selectedEmployee ? (
                <span className="text-slate-900 font-medium truncate">
                  {selectedEmployee.employeeName}{' '}
                  <span className="text-slate-500 font-normal">· {selectedEmployee.department}</span>
                </span>
              ) : (
                <span className="text-slate-400">Auto-populated on employee selection</span>
              )}
            </div>
          </div>

          <div className="md:col-span-2">
            <SearchableSelect
              id="mi-mat"
              label="Material Code / Description"
              placeholder="Search by Material Code or Description..."
              options={materialOptions}
              value={materialId}
              onChange={setMaterialId}
              required
              emptyMessage="No materials found. Add materials in Material Master first."
            />
          </div>

          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1.5">
              Available Stock
            </label>
            <div
              className={`min-h-[44px] rounded-lg border px-3.5 py-2 flex items-center justify-between text-sm tabular-nums ${
                selectedMaterial && selectedMaterial.currentStock <= 0
                  ? 'border-red-200 bg-red-50 text-red-800'
                  : 'border-slate-200 bg-slate-50 text-slate-900'
              }`}
            >
              {selectedMaterial ? (
                <>
                  <span className="font-semibold">
                    {formatQty(selectedMaterial.currentStock)} {selectedMaterial.uom}
                  </span>
                  {selectedMaterial.storageLocation && (
                    <span className="text-xs text-slate-500 truncate ml-2">
                      {selectedMaterial.storageLocation}
                    </span>
                  )}
                </>
              ) : (
                <span className="text-slate-400">—</span>
              )}
            </div>
          </div>

          <div>
            <label htmlFor="mi-qty" className="block text-sm font-medium text-slate-700 mb-1.5">
              Issue Quantity {selectedMaterial ? `(${selectedMaterial.uom})` : ''}{' '}
              <span className="text-red-600">*</span>
            </label>
            <input
              id="mi-qty"
              type="number"
              step="any"
              min="0.0001"
              required
              value={quantity}
              onChange={(e) => setQuantity(e.target.value)}
              placeholder="0.00"
              className={`w-full min-h-[44px] rounded-lg border px-3.5 py-2 text-sm tabular-nums focus:outline-none ${
                insufficientStock
                  ? 'border-red-400 bg-red-50 text-red-900 focus:border-red-600'
                  : 'border-slate-300 bg-white focus:border-blue-600'
              }`}
            />
          </div>

          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1.5">
              UOM
            </label>
            <div className="min-h-[44px] rounded-lg border border-slate-200 bg-slate-50 px-3.5 py-2 flex items-center text-sm text-slate-800">
              {selectedMaterial ? selectedMaterial.uom : '—'}
            </div>
          </div>

          <div>
            <label htmlFor="mi-remarks" className="block text-sm font-medium text-slate-700 mb-1.5">
              Remarks
            </label>
            <input
              id="mi-remarks"
              type="text"
              maxLength={SCHEMA_LIMITS.REMARKS_MAX}
              value={remarks}
              onChange={(e) => setRemarks(e.target.value)}
              placeholder="Location, work order, or site purpose"
              className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
            />
          </div>
        </div>

        {insufficientStock && selectedMaterial && (
          <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 flex items-center gap-2.5">
            <AlertCircle className="w-4 h-4 shrink-0 text-red-600" />
            <span>
              Insufficient stock: requested {formatQty(parsedQty)} {selectedMaterial.uom}, but only{' '}
              <strong>
                {formatQty(selectedMaterial.currentStock)} {selectedMaterial.uom}
              </strong>{' '}
              is available.
            </span>
          </div>
        )}

        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3 pt-2 border-t border-slate-100">
          <div className="text-xs text-slate-500 flex items-center gap-1.5">
            <CheckCircle2 className="w-4 h-4 text-blue-700 shrink-0" />
            <span>Stock is verified and deducted atomically in Firestore on submission.</span>
          </div>
          <button
            type="submit"
            disabled={submitting || insufficientStock || !selectedEmployee || !selectedMaterial}
            className="min-h-[46px] inline-flex items-center justify-center gap-2 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 disabled:text-slate-500 px-6 py-2.5 text-sm font-semibold text-white transition-colors whitespace-nowrap"
          >
            <ClipboardCheck className="w-4 h-4" />
            <span>{submitting ? 'Recording Issue...' : 'Submit Material Issue'}</span>
          </button>
        </div>
      </form>
      )}

      <div className="space-y-3">
        <div className="flex items-center justify-between">
          <h3 className="text-base font-semibold text-slate-900">
            Material Issue Register ({filteredIssues.length})
          </h3>
        </div>

        <DateFilterBar filter={dateFilter} onChange={setDateFilter} />

        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          {filteredIssues.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              No material issue transactions match the selected date filter.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">Employee</th>
                    <th className="py-3 px-4">Material</th>
                    <th className="py-3 px-4 text-right">Issued Qty</th>
                    <th className="py-3 px-4 text-right">Balance After</th>
                    <th className="py-3 px-4">Remarks</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredIssues.map((row) => (
                    <tr key={row.id} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 tabular-nums text-slate-700 whitespace-nowrap">
                        {row.transactionDate}
                      </td>
                      <td className="py-3 px-4">
                        <span className="font-medium text-slate-900">{row.employeeName}</span>
                        <span className="block text-xs text-slate-500 font-mono">
                          {row.employeeCode} · {row.department}
                        </span>
                      </td>
                      <td className="py-3 px-4">
                        <span className="font-mono font-medium text-blue-800">{row.materialCode}</span>
                        <span className="block text-xs text-slate-600">{row.materialDescription}</span>
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums font-semibold text-slate-900 whitespace-nowrap">
                        {formatQty(row.quantity)} {row.uom}
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-600 whitespace-nowrap">
                        {formatQty(row.balanceAfter)} {row.uom}
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-600">{row.remarks || '—'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>
    </div>
  );
};
