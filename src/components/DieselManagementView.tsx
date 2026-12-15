import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertCircle,
  ArrowLeftRight,
  Droplets,
  Eye,
  Fuel,
  PlusCircle,
  Upload,
} from 'lucide-react';
import {
  createDefaultDateFilter,
  formatQty,
  generateId,
  matchesDateFilter,
  roundQty,
  todayISO,
} from '../lib/dateFilter';
import { issueDieselAtomic, recordDieselStockEntry } from '../services/inventoryService';
import {
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type DateFilterState,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type EquipmentVehicleMapping,
  type StockMovementType,
  type UserRole,
} from '../types/inventory';
import { DateFilterBar } from './DateFilterBar';
import { SearchableSelect, type SelectOption } from './SearchableSelect';

interface DieselManagementViewProps {
  mappings: EquipmentVehicleMapping[];
  ledger: DieselLedger | null;
  stockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  user: User;
  role: UserRole;
  onGoToImport?: () => void;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const DieselManagementView: React.FC<DieselManagementViewProps> = ({
  mappings,
  ledger,
  stockEntries,
  dieselIssues,
  user,
  role,
  onGoToImport,
  onNotify,
}) => {
  const canIssue = isOperatorOrAboveRole(role);
  // Diesel Issue form state
  const [issueDate, setIssueDate] = useState(todayISO());
  const [selectedMappingId, setSelectedMappingId] = useState('');
  const [issueQty, setIssueQty] = useState('');
  const [meterReading, setMeterReading] = useState('');
  const [issueRemarks, setIssueRemarks] = useState('');
  const [issueTxId, setIssueTxId] = useState(() => generateId('di'));
  const [issuing, setIssuing] = useState(false);

  // Admin Diesel Stock entry state
  const [showStockForm, setShowStockForm] = useState(false);
  const [stockDate, setStockDate] = useState(todayISO());
  const [entryType, setEntryType] = useState<StockMovementType>(
    ledger ? 'addition' : 'opening'
  );
  const [stockQty, setStockQty] = useState('');
  const [supplierOrRef, setSupplierOrRef] = useState('');
  const [stockRemarks, setStockRemarks] = useState('');
  const [stockTxId, setStockTxId] = useState(() => generateId('ds'));
  const [savingStock, setSavingStock] = useState(false);

  // Register view state
  const [registerTab, setRegisterTab] = useState<'issues' | 'stock'>('issues');
  const [dateFilter, setDateFilter] = useState<DateFilterState>(() =>
    createDefaultDateFilter()
  );

  // Both dropdowns bind to the exact 1-to-1 mappingId so selecting either automatically selects its linked partner!
  const equipmentOptions: SelectOption[] = useMemo(
    () =>
      [...mappings]
        .sort((a, b) => a.equipmentNumber.localeCompare(b.equipmentNumber))
        .map((m) => ({
          value: m.id,
          label: m.equipmentNumber,
          sublabel: `Linked Vehicle: ${m.vehicleNumber}${
            m.description ? ` · ${m.description}` : ''
          }`,
          searchText: `${m.equipmentNumber} ${m.vehicleNumber} ${m.description}`,
        })),
    [mappings]
  );

  const vehicleOptions: SelectOption[] = useMemo(
    () =>
      [...mappings]
        .sort((a, b) => a.vehicleNumber.localeCompare(b.vehicleNumber))
        .map((m) => ({
          value: m.id,
          label: m.vehicleNumber,
          sublabel: `Linked Equipment: ${m.equipmentNumber}${
            m.description ? ` · ${m.description}` : ''
          }`,
          searchText: `${m.vehicleNumber} ${m.equipmentNumber} ${m.description}`,
        })),
    [mappings]
  );

  const selectedMapping = useMemo(
    () => mappings.find((m) => m.id === selectedMappingId) || null,
    [mappings, selectedMappingId]
  );

  const availableBalance = Number(ledger?.availableBalance ?? 0);
  const netAdjustmentDelta = ledger
    ? roundQty(
        availableBalance -
          (Number(ledger.openingStock || 0) +
            Number(ledger.totalAdded || 0) -
            Number(ledger.totalIssued || 0))
      )
    : 0;
  const parsedIssueQty = Number(issueQty);
  const insufficientDiesel =
    !ledger ||
    (Number.isFinite(parsedIssueQty) && parsedIssueQty > availableBalance);

  const filteredIssues = useMemo(
    () =>
      dieselIssues
        .filter((d) => matchesDateFilter(d.transactionDate, dateFilter))
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [dieselIssues, dateFilter]
  );

  const filteredStockEntries = useMemo(
    () =>
      stockEntries
        .filter((s) => matchesDateFilter(s.transactionDate, dateFilter))
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [stockEntries, dateFilter]
  );

  const handleIssueSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (issuing) return;

    if (!selectedMapping) {
      onNotify({
        type: 'error',
        text: 'Select a valid paired Equipment Number or Vehicle Number first.',
      });
      return;
    }
    if (!ledger) {
      onNotify({
        type: 'error',
        text: 'Opening Diesel Stock has not been entered yet. Ask an Admin to initialize Diesel Stock.',
      });
      return;
    }
    if (!Number.isFinite(parsedIssueQty) || parsedIssueQty <= 0) {
      onNotify({ type: 'error', text: 'Enter a valid Diesel Quantity in Litres.' });
      return;
    }
    if (parsedIssueQty > availableBalance) {
      onNotify({
        type: 'error',
        text: `Insufficient diesel balance. Available: ${formatQty(availableBalance)} L.`,
      });
      return;
    }

    setIssuing(true);
    try {
      const { balanceAfter } = await issueDieselAtomic(
        {
          txId: issueTxId,
          transactionDate: issueDate,
          mappingId: selectedMapping.id,
          quantity: parsedIssueQty,
          meterReading,
          remarks: issueRemarks,
        },
        user
      );

      onNotify({
        type: 'success',
        text: `Issued ${formatQty(parsedIssueQty)} L to ${selectedMapping.equipmentNumber} (${selectedMapping.vehicleNumber}). Remaining balance: ${formatQty(balanceAfter)} L.`,
      });

      setIssueQty('');
      setMeterReading('');
      setIssueRemarks('');
      setIssueTxId(generateId('di'));
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Diesel issue failed.',
      });
    } finally {
      setIssuing(false);
    }
  };

  const handleStockEntrySubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (savingStock) return;
    const qty = Number(stockQty);
    if (!Number.isFinite(qty) || (entryType !== 'adjustment' && qty <= 0) || qty === 0) {
      onNotify({ type: 'error', text: 'Enter a valid diesel quantity in Litres.' });
      return;
    }

    setSavingStock(true);
    try {
      const targetTankOwnerUid = ledger?.ownerUid || user.uid;
      const { availableBalance: nextBal } = await recordDieselStockEntry(
        {
          txId: stockTxId,
          transactionDate: stockDate,
          entryType,
          quantity: qty,
          supplierOrRef,
          remarks: stockRemarks,
        },
        user,
        targetTankOwnerUid
      );
      onNotify({
        type: 'success',
        text: `Diesel stock updated. Available balance: ${formatQty(nextBal)} L.`,
      });
      setStockQty('');
      setSupplierOrRef('');
      setStockRemarks('');
      setStockTxId(generateId('ds'));
      setShowStockForm(false);
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to update diesel stock.',
      });
    } finally {
      setSavingStock(false);
    }
  };

  return (
    <div className="space-y-6">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Diesel Management</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Paired Equipment–Vehicle auto-matching · Atomic tank balance deduction
          </p>
        </div>

        {canIssue && (
          <div className="flex flex-wrap items-center gap-2">
            {onGoToImport && (
              <button
                type="button"
                onClick={onGoToImport}
                className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-2 text-sm font-medium text-slate-700 transition-colors whitespace-nowrap shrink-0"
              >
                <Upload className="w-4 h-4" />
                <span>Excel Import</span>
              </button>
            )}
            <button
              type="button"
              onClick={() => {
                setEntryType(ledger && ledger.openingStock > 0 ? 'addition' : 'opening');
                setShowStockForm((prev) => !prev);
              }}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-sm font-medium text-white transition-colors whitespace-nowrap shrink-0"
            >
              <PlusCircle className="w-4 h-4" />
              <span>
                {ledger && ledger.openingStock > 0 ? 'Add / Adjust Diesel Stock' : 'Enter Opening Diesel Stock'}
              </span>
            </button>
          </div>
        )}
      </div>

      {ledger && !ledger.ownerUid && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 text-xs text-amber-950 flex items-start gap-2.5">
          <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-amber-700" />
          <span>
            Showing legacy shared tank <code className="bg-amber-100 px-1 rounded">dieselLedger/main</code> ({formatQty(availableBalance)} L). Run <strong>Safe Ownership Migration</strong> in <strong>Upload &amp; Backup</strong> before adding or issuing diesel so this exact balance is copied to your scoped tank.
          </span>
        </div>
      )}

      {/* Diesel Tank KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Available Diesel Balance</p>
          <p
            className={`text-2xl font-bold tabular-nums mt-1 ${
              availableBalance <= 0 ? 'text-red-700' : 'text-blue-800'
            }`}
          >
            {formatQty(availableBalance)} L
          </p>
          {Math.abs(netAdjustmentDelta) >= 0.001 && (
            <p className="text-[11px] text-amber-700 mt-1 tabular-nums">
              Includes {netAdjustmentDelta > 0 ? `+${formatQty(netAdjustmentDelta)}` : formatQty(netAdjustmentDelta)} L stock adjustment
            </p>
          )}
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Opening Stock</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1">
            {formatQty(ledger?.openingStock ?? 0)} L
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Total Fuel Added</p>
          <p className="text-2xl font-bold tabular-nums text-emerald-700 mt-1">
            +{formatQty(ledger?.totalAdded ?? 0)} L
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Total Issued</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1">
            {formatQty(ledger?.totalIssued ?? 0)} L
          </p>
        </div>
      </div>

      {showStockForm && canIssue && (
        <form
          onSubmit={handleStockEntrySubmit}
          className="bg-white border border-blue-200 rounded-xl p-5 space-y-4 shadow-xs"
        >
          <h3 className="text-base font-semibold text-slate-900">
            Authorized Diesel Tank Entry
          </h3>
          <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">Entry Type</label>
              <select
                value={entryType}
                onChange={(e) => setEntryType(e.target.value as StockMovementType)}
                className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-600 focus:outline-none"
              >
                {(!ledger || ledger.openingStock === 0) && (
                  <option value="opening">Opening Stock</option>
                )}
                <option value="addition">Add Diesel Stock (+)</option>
                <option value="adjustment">Signed Adjustment (+/-)</option>
              </select>
            </div>
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">Date</label>
              <input
                type="date"
                required
                value={stockDate}
                onChange={(e) => setStockDate(e.target.value)}
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">
                Quantity (Litres)
              </label>
              <input
                type="number"
                step="any"
                required
                value={stockQty}
                onChange={(e) => setStockQty(e.target.value)}
                placeholder={entryType === 'adjustment' ? 'e.g. -50 or 100' : 'e.g. 2000'}
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
              />
            </div>
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">
                Tanker / Invoice Ref
              </label>
              <input
                type="text"
                maxLength={SCHEMA_LIMITS.SUPPLIER_MAX}
                value={supplierOrRef}
                onChange={(e) => setSupplierOrRef(e.target.value)}
                placeholder="e.g. IOCL Tanker #882"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>
          </div>
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-1">Remarks</label>
            <input
              type="text"
              maxLength={SCHEMA_LIMITS.REMARKS_MAX}
              value={stockRemarks}
              onChange={(e) => setStockRemarks(e.target.value)}
              placeholder="Dip reading / delivery note"
              className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
            />
          </div>
          <div className="flex justify-end gap-3">
            <button
              type="button"
              onClick={() => setShowStockForm(false)}
              className="min-h-[44px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={savingStock}
              className="min-h-[44px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 text-sm font-semibold text-white"
            >
              {savingStock ? 'Saving...' : 'Save Diesel Stock'}
            </button>
          </div>
        </form>
      )}

      {/* Diesel Issue Form */}
      {!canIssue ? (
        <div className="rounded-xl border border-slate-200 bg-white p-4 text-sm text-slate-700 flex items-center gap-2.5">
          <Eye className="w-4 h-4 text-blue-700 shrink-0" />
          <span>
            You have <strong>View Only</strong> access. You can inspect Diesel Tank balances and registers below, while issuing diesel requires Store Operator or Administrator permissions.
          </span>
        </div>
      ) : (
        <form
          onSubmit={handleIssueSubmit}
          className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6 space-y-5"
        >
        <div className="flex items-center justify-between border-b border-slate-100 pb-3">
          <div className="flex items-center gap-2">
            <Fuel className="w-5 h-5 text-blue-700" />
            <h3 className="text-base font-semibold text-slate-900">Issue Diesel</h3>
          </div>
          <span className="text-xs font-medium text-slate-500 tabular-nums">
            Available: <strong className="text-slate-900">{formatQty(availableBalance)} L</strong>
          </span>
        </div>

        {mappings.length === 0 && (
          <div className="rounded-lg border border-amber-200 bg-amber-50 p-3.5 text-sm text-amber-900 flex items-start gap-2.5">
            <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-amber-700" />
            <span>
              No Equipment–Vehicle mapping exists yet. Please add 1-to-1 pairs in{' '}
              <strong>Equipment &amp; Vehicle Master</strong> before issuing diesel.
            </span>
          </div>
        )}

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
          <div>
            <label htmlFor="di-date" className="block text-sm font-medium text-slate-700 mb-1.5">
              Transaction Date <span className="text-red-600">*</span>
            </label>
            <input
              id="di-date"
              type="date"
              required
              value={issueDate}
              onChange={(e) => setIssueDate(e.target.value)}
              className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
            />
          </div>

          <SearchableSelect
            id="di-eq"
            label="Equipment Number"
            placeholder="Search Equipment Number..."
            options={equipmentOptions}
            value={selectedMappingId}
            onChange={setSelectedMappingId}
            required
            emptyMessage="Mapping not found. Register this Equipment in Equipment & Vehicle Master."
          />

          <SearchableSelect
            id="di-veh"
            label="Vehicle Number"
            placeholder="Search Vehicle Number..."
            options={vehicleOptions}
            value={selectedMappingId}
            onChange={setSelectedMappingId}
            required
            emptyMessage="Mapping not found. Register this Vehicle in Equipment & Vehicle Master."
          />

          <div>
            <label htmlFor="di-qty" className="block text-sm font-medium text-slate-700 mb-1.5">
              Diesel Quantity (Litres) <span className="text-red-600">*</span>
            </label>
            <input
              id="di-qty"
              type="number"
              step="any"
              min="0.01"
              required
              value={issueQty}
              onChange={(e) => setIssueQty(e.target.value)}
              placeholder="0.00"
              className={`w-full min-h-[44px] rounded-lg border px-3.5 py-2 text-sm tabular-nums focus:outline-none ${
                ledger && Number.isFinite(parsedIssueQty) && parsedIssueQty > availableBalance
                  ? 'border-red-400 bg-red-50 text-red-900 focus:border-red-600'
                  : 'border-slate-300 bg-white focus:border-blue-600'
              }`}
            />
          </div>

          <div>
            <label htmlFor="di-meter" className="block text-sm font-medium text-slate-700 mb-1.5">
              Hour Meter / KM Reading (optional)
            </label>
            <input
              id="di-meter"
              type="text"
              maxLength={SCHEMA_LIMITS.METER_MAX}
              value={meterReading}
              onChange={(e) => setMeterReading(e.target.value)}
              placeholder="e.g. 4,520 HRS or 82,110 KM"
              className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
            />
          </div>

          <div>
            <label htmlFor="di-remarks" className="block text-sm font-medium text-slate-700 mb-1.5">
              Remarks
            </label>
            <input
              id="di-remarks"
              type="text"
              maxLength={SCHEMA_LIMITS.REMARKS_MAX}
              value={issueRemarks}
              onChange={(e) => setIssueRemarks(e.target.value)}
              placeholder="Operator name or work location"
              className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
            />
          </div>
        </div>

        {selectedMapping && (
          <div className="rounded-lg border border-blue-200 bg-blue-50/70 px-4 py-2.5 text-xs text-blue-900 flex flex-wrap items-center gap-2">
            <ArrowLeftRight className="w-4 h-4 text-blue-700 shrink-0" />
            <span>
              Matched 1-to-1 Pair:{' '}
              <strong className="font-mono">{selectedMapping.equipmentNumber}</strong> ↔{' '}
              <strong className="font-mono">{selectedMapping.vehicleNumber}</strong>
              {selectedMapping.description ? ` · ${selectedMapping.description}` : ''}
            </span>
          </div>
        )}

        {ledger && Number.isFinite(parsedIssueQty) && parsedIssueQty > availableBalance && (
          <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 flex items-center gap-2.5">
            <AlertCircle className="w-4 h-4 shrink-0 text-red-600" />
            <span>
              Insufficient diesel stock. Available tank balance is{' '}
              <strong>{formatQty(availableBalance)} L</strong>.
            </span>
          </div>
        )}

        <div className="flex justify-end pt-2 border-t border-slate-100">
          <button
            type="submit"
            disabled={issuing || !selectedMapping || insufficientDiesel || !ledger}
            className="min-h-[46px] inline-flex items-center justify-center gap-2 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 disabled:text-slate-500 px-6 py-2.5 text-sm font-semibold text-white transition-colors whitespace-nowrap"
          >
            <Droplets className="w-4 h-4" />
            <span>{issuing ? 'Recording Diesel Issue...' : 'Submit Diesel Issue'}</span>
          </button>
        </div>
      </form>
      )}

      {/* Diesel History */}
      <div className="space-y-3">
        <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2">
          <div className="flex items-center gap-1 p-1 bg-slate-200/70 rounded-lg self-start">
            <button
              type="button"
              onClick={() => setRegisterTab('issues')}
              className={`min-h-[36px] px-3.5 py-1.5 text-xs font-medium rounded-md transition-colors ${
                registerTab === 'issues'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Diesel Issue History ({filteredIssues.length})
            </button>
            <button
              type="button"
              onClick={() => setRegisterTab('stock')}
              className={`min-h-[36px] px-3.5 py-1.5 text-xs font-medium rounded-md transition-colors ${
                registerTab === 'stock'
                  ? 'bg-white text-slate-900 shadow-xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Tank Stock Entries ({filteredStockEntries.length})
            </button>
          </div>
        </div>

        <DateFilterBar filter={dateFilter} onChange={setDateFilter} />

        <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
          {registerTab === 'issues' ? (
            filteredIssues.length === 0 ? (
              <div className="p-10 text-center text-sm text-slate-500">
                No diesel issue transactions match the selected date filter.
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                      <th className="py-3 px-4">Date</th>
                      <th className="py-3 px-4">Equipment No.</th>
                      <th className="py-3 px-4">Vehicle No.</th>
                      <th className="py-3 px-4 text-right">Qty (L)</th>
                      <th className="py-3 px-4 text-right">Balance After</th>
                      <th className="py-3 px-4">Meter / KM</th>
                      <th className="py-3 px-4">Remarks</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {filteredIssues.map((row) => (
                      <tr key={row.id} className="hover:bg-slate-50/80">
                        <td className="py-3 px-4 tabular-nums text-slate-700 whitespace-nowrap">
                          {row.transactionDate}
                        </td>
                        <td className="py-3 px-4 font-mono font-semibold text-blue-800 whitespace-nowrap">
                          {row.equipmentNumber}
                        </td>
                        <td className="py-3 px-4 font-mono font-medium text-slate-900 whitespace-nowrap">
                          {row.vehicleNumber}
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums font-semibold text-slate-900 whitespace-nowrap">
                          {formatQty(row.quantity)} L
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums text-slate-600 whitespace-nowrap">
                          {formatQty(row.balanceAfter)} L
                        </td>
                        <td className="py-3 px-4 tabular-nums text-slate-600">
                          {row.meterReading || '—'}
                        </td>
                        <td className="py-3 px-4 text-xs text-slate-600">{row.remarks || '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )
          ) : filteredStockEntries.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              No diesel stock entries match the selected date filter.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">Type</th>
                    <th className="py-3 px-4 text-right">Quantity (L)</th>
                    <th className="py-3 px-4 text-right">Balance After</th>
                    <th className="py-3 px-4">Reference</th>
                    <th className="py-3 px-4">Remarks</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredStockEntries.map((row) => (
                    <tr key={row.id} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 tabular-nums text-slate-700 whitespace-nowrap">
                        {row.transactionDate}
                      </td>
                      <td className="py-3 px-4 capitalize text-slate-700">{row.entryType}</td>
                      <td className="py-3 px-4 text-right tabular-nums font-semibold text-emerald-700 whitespace-nowrap">
                        {row.quantity >= 0 ? `+${formatQty(row.quantity)}` : formatQty(row.quantity)} L
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-900 whitespace-nowrap">
                        {formatQty(row.balanceAfter)} L
                      </td>
                      <td className="py-3 px-4 text-slate-700">{row.supplierOrRef || '—'}</td>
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
