import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  AlertCircle,
  AlertTriangle,
  ArrowLeftRight,
  Droplets,
  Edit2,
  Eye,
  Fuel,
  Search,
  Trash2,
  X,
} from 'lucide-react';
import {
  createDefaultDateFilter,
  formatQty,
  generateId,
  matchesDateFilter,
  roundQty,
  todayISO,
} from '../lib/dateFilter';
import { firebaseProjectMeta, formatFirestoreError } from '../lib/firebase';
import {
  auditDieselLedgerDiscrepancies,
  calculateDieselBalanceFormula,
} from '../lib/temporaryInventory';
import {
  deleteDieselIssue,
  issueDieselAtomic,
  updateDieselIssue,
} from '../services/inventoryService';
import {
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type DateFilterState,
  type DieselCreditNoteRecord,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type EquipmentVehicleMapping,
  type UserRole,
} from '../types/inventory';
import { DateFilterBar } from './DateFilterBar';
import { SearchableSelect, type SelectOption } from './SearchableSelect';

interface DieselManagementViewProps {
  mappings: EquipmentVehicleMapping[];
  ledger: DieselLedger | null;
  ledgers?: DieselLedger[];
  isLoadingCloud?: boolean;
  stockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  user: User;
  role: UserRole;
  isTemporaryMode: boolean;
  onTemporaryIssueAdd: (input: {
    transactionDate: string;
    mapping: EquipmentVehicleMapping;
    quantity: number;
    meterReading: string;
    remarks: string;
  }) => number;
  onTemporaryIssueUpdate: (
    issueId: string,
    updates: {
      transactionDate: string;
      mapping?: EquipmentVehicleMapping;
      quantity: number;
      meterReading: string;
      remarks: string;
    }
  ) => number;
  onTemporaryIssueDelete: (issueId: string) => number;
  onGoToEquipmentMaster?: () => void;
  onGoToReceipt?: () => void;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const DieselManagementView: React.FC<DieselManagementViewProps> = ({
  mappings,
  ledger,
  ledgers = [],
  isLoadingCloud = false,
  stockEntries,
  dieselIssues,
  creditNotes,
  user,
  role,
  isTemporaryMode,
  onTemporaryIssueAdd,
  onTemporaryIssueUpdate,
  onTemporaryIssueDelete,
  onGoToEquipmentMaster,
  onGoToReceipt,
  onNotify,
}) => {
  const canIssue = isOperatorOrAboveRole(role);
  const [editingIssue, setEditingIssue] = useState<DieselIssue | null>(null);
  const [confirmDelete, setConfirmDelete] = useState<DieselIssue | null>(null);
  const [formError, setFormError] = useState<string | null>(null);
  const [deleteError, setDeleteError] = useState<string | null>(null);

  const [issueDate, setIssueDate] = useState(todayISO());
  const [selectedMappingId, setSelectedMappingId] = useState('');
  const [issueQty, setIssueQty] = useState('');
  const [meterReading, setMeterReading] = useState('');
  const [issueRemarks, setIssueRemarks] = useState('');
  const [issueTxId, setIssueTxId] = useState(() => generateId('di'));
  const [submitting, setSubmitting] = useState(false);
  const [deleting, setDeleting] = useState(false);

  const [search, setSearch] = useState('');
  const [dateFilter, setDateFilter] = useState<DateFilterState>(() =>
    createDefaultDateFilter()
  );

  // Bidirectional 1-to-1 Equipment <-> Vehicle options
  const equipmentOptions: SelectOption[] = useMemo(
    () =>
      [...mappings]
        .sort((a, b) => (a.equipmentNumber || '').localeCompare(b.equipmentNumber || ''))
        .map((m) => ({
          value: m.id,
          label: m.equipmentNumber,
          sublabel: `Vehicle: ${m.vehicleNumber}${m.description ? ` · ${m.description}` : ''}`,
          searchText: `${m.equipmentNumber} ${m.vehicleNumber} ${m.description}`,
        })),
    [mappings]
  );

  const vehicleOptions: SelectOption[] = useMemo(
    () =>
      [...mappings]
        .sort((a, b) => (a.vehicleNumber || '').localeCompare(b.vehicleNumber || ''))
        .map((m) => ({
          value: m.id,
          label: m.vehicleNumber,
          sublabel: `Equipment: ${m.equipmentNumber}${m.description ? ` · ${m.description}` : ''}`,
          searchText: `${m.vehicleNumber} ${m.equipmentNumber} ${m.description}`,
        })),
    [mappings]
  );

  const selectedMapping = useMemo(
    () => mappings.find((m) => m.id === selectedMappingId) || null,
    [mappings, selectedMappingId]
  );

  const targetOwnerLedger = useMemo(() => {
    if (isTemporaryMode) return ledger;
    const ownerUid = editingIssue?.ownerUid || selectedMapping?.ownerUid;
    if (!ownerUid) return ledger;
    return (
      ledgers.find((l) => l.id === ownerUid || l.ownerUid === ownerUid) ||
      (ledger && (ledger.id === ownerUid || ledger.ownerUid === ownerUid) ? ledger : null)
    );
  }, [isTemporaryMode, ledger, ledgers, editingIssue?.ownerUid, selectedMapping?.ownerUid]);

  const formulaStats = useMemo(
    () => calculateDieselBalanceFormula(stockEntries, dieselIssues, creditNotes),
    [stockEntries, dieselIssues, creditNotes]
  );

  const ledgerDiscrepancies = useMemo(() => {
    const inspectLedgers =
      ledgers && ledgers.length > 0 ? ledgers : ledger ? [ledger] : [];
    return auditDieselLedgerDiscrepancies(
      stockEntries,
      dieselIssues,
      inspectLedgers,
      isTemporaryMode
    ).filter((d) => d.unbackedIssued || d.unbackedBalance || d.unbackedAdded);
  }, [stockEntries, dieselIssues, ledgers, ledger, isTemporaryMode]);

  const availableBalance = formulaStats.closingBalance;
  const activeLedgerBalance = useMemo(() => {
    if (isTemporaryMode) return availableBalance;
    const ownerUid = editingIssue?.ownerUid || selectedMapping?.ownerUid;
    if (!ownerUid) return availableBalance;
    const ownerEntries = stockEntries.filter((e) => !e.ownerUid || e.ownerUid === ownerUid);
    const ownerIssues = dieselIssues.filter((i) => !i.ownerUid || i.ownerUid === ownerUid);
    const ownerComputedBalance = calculateDieselBalanceFormula(
      ownerEntries,
      ownerIssues,
      creditNotes
    ).closingBalance;
    if (targetOwnerLedger) {
      return Math.max(
        0,
        Math.min(ownerComputedBalance, roundQty(Number(targetOwnerLedger.availableBalance || 0)))
      );
    }
    return Math.max(0, ownerComputedBalance);
  }, [
    isTemporaryMode,
    availableBalance,
    editingIssue?.ownerUid,
    selectedMapping?.ownerUid,
    stockEntries,
    dieselIssues,
    creditNotes,
    targetOwnerLedger,
  ]);

  const maxEditableBalance = editingIssue
    ? roundQty(activeLedgerBalance + Number(editingIssue.quantity || 0))
    : activeLedgerBalance;

  const missingOwnerLedger =
    !isTemporaryMode && !!selectedMapping && !editingIssue && !targetOwnerLedger;
  const parsedIssueQty = Number(issueQty);
  const insufficientDiesel =
    missingOwnerLedger ||
    (!isTemporaryMode && !editingIssue && !ledger && ledgers.length === 0) ||
    (Number.isFinite(parsedIssueQty) && parsedIssueQty > maxEditableBalance);

  const showSyncingPlaceholder =
    isLoadingCloud && !isTemporaryMode && dieselIssues.length === 0 && !ledger;

  const filteredIssues = useMemo(() => {
    const q = search.trim().toLowerCase();
    return dieselIssues
      .filter((d) => matchesDateFilter(d.transactionDate, dateFilter))
      .filter((d) => {
        if (!q) return true;
        return (
          (d.equipmentNumber || '').toLowerCase().includes(q) ||
          (d.vehicleNumber || '').toLowerCase().includes(q) ||
          (d.meterReading || '').toLowerCase().includes(q) ||
          (d.remarks || '').toLowerCase().includes(q) ||
          (d.transactionDate || '').includes(q)
        );
      })
      .sort((a, b) => (b.transactionDate || '').localeCompare(a.transactionDate || ''));
  }, [dieselIssues, dateFilter, search]);

  const periodIssuedTotal = useMemo(
    () =>
      roundQty(
        filteredIssues.reduce((sum, item) => sum + Number(item.quantity || 0), 0)
      ),
    [filteredIssues]
  );

  const equipmentSummary = useMemo(() => {
    const map = new Map<
      string,
      { equipmentNumber: string; vehicleNumber: string; litres: number; count: number }
    >();
    for (const row of filteredIssues) {
      const key = row.equipmentNumber || row.vehicleNumber || 'Unknown';
      const cur = map.get(key) || {
        equipmentNumber: row.equipmentNumber,
        vehicleNumber: row.vehicleNumber,
        litres: 0,
        count: 0,
      };
      cur.litres = roundQty(cur.litres + Number(row.quantity || 0));
      cur.count += 1;
      map.set(key, cur);
    }
    return Array.from(map.values()).sort((a, b) => b.litres - a.litres);
  }, [filteredIssues]);

  const startEdit = (issue: DieselIssue) => {
    setFormError(null);
    setEditingIssue(issue);
    setIssueDate(issue.transactionDate);
    setSelectedMappingId(
      mappings.some((m) => m.id === issue.mappingId) ? issue.mappingId : ''
    );
    setIssueQty(String(issue.quantity));
    setMeterReading(issue.meterReading || '');
    setIssueRemarks(issue.remarks || '');
  };

  const cancelEdit = () => {
    setFormError(null);
    setEditingIssue(null);
    setIssueDate(todayISO());
    setSelectedMappingId('');
    setIssueQty('');
    setMeterReading('');
    setIssueRemarks('');
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;
    setFormError(null);

    if (!editingIssue && !selectedMapping) {
      const msg = 'Select a valid paired Equipment Number or Vehicle Number first.';
      setFormError(msg);
      onNotify({
        type: 'error',
        text: msg,
      });
      return;
    }
    if (!Number.isFinite(parsedIssueQty) || parsedIssueQty <= 0) {
      const msg = 'Enter a valid Diesel Quantity in Litres.';
      setFormError(msg);
      onNotify({ type: 'error', text: msg });
      return;
    }
    if (parsedIssueQty > maxEditableBalance) {
      const msg = `Insufficient diesel balance. Available: ${formatQty(maxEditableBalance)} L.`;
      setFormError(msg);
      onNotify({
        type: 'error',
        text: msg,
      });
      return;
    }

    setSubmitting(true);
    try {
      if (editingIssue) {
        const nextMappingId = selectedMapping ? selectedMapping.id : editingIssue.mappingId;
        const balanceAfter = isTemporaryMode
          ? onTemporaryIssueUpdate(editingIssue.id, {
              transactionDate: issueDate,
              mapping: selectedMapping || undefined,
              quantity: parsedIssueQty,
              meterReading,
              remarks: issueRemarks,
            })
          : (
              await updateDieselIssue(
                editingIssue,
                {
                  transactionDate: issueDate,
                  mappingId: nextMappingId,
                  quantity: parsedIssueQty,
                  meterReading,
                  remarks: issueRemarks,
                },
                user
              )
            ).balanceAfter;

        onNotify({
          type: 'success',
          text: `Updated diesel issue (${formatQty(parsedIssueQty)} L). Remaining balance: ${formatQty(balanceAfter)} L.`,
        });
        cancelEdit();
      } else if (selectedMapping) {
        if (!isTemporaryMode && !targetOwnerLedger) {
          onNotify({
            type: 'error',
            text: 'Add Opening Stock or a Diesel Receipt first before issuing diesel.',
          });
          setSubmitting(false);
          return;
        }
        const balanceAfter = isTemporaryMode
          ? onTemporaryIssueAdd({
              transactionDate: issueDate,
              mapping: selectedMapping,
              quantity: parsedIssueQty,
              meterReading,
              remarks: issueRemarks,
            })
          : (
              await issueDieselAtomic(
                {
                  txId: issueTxId,
                  transactionDate: issueDate,
                  mappingId: selectedMapping.id,
                  quantity: parsedIssueQty,
                  meterReading,
                  remarks: issueRemarks,
                },
                user
              )
            ).balanceAfter;

        onNotify({
          type: 'success',
          text: `Issued ${formatQty(parsedIssueQty)} L to ${selectedMapping.equipmentNumber} (${selectedMapping.vehicleNumber}). Remaining balance: ${formatQty(balanceAfter)} L.`,
        });
        setIssueQty('');
        setMeterReading('');
        setIssueRemarks('');
        setIssueTxId(generateId('di'));
      }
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
      const nextBal = isTemporaryMode
        ? onTemporaryIssueDelete(confirmDelete.id)
        : (await deleteDieselIssue(confirmDelete, user)).balanceAfter;
      onNotify({
        type: 'success',
        text:
          !isTemporaryMode && !confirmDelete.ownerUid
            ? `Deleted legacy diesel issue (${formatQty(confirmDelete.quantity)} L).`
            : `Deleted diesel issue (${formatQty(confirmDelete.quantity)} L). Available balance restored to ${formatQty(nextBal)} L.`,
      });
      if (editingIssue?.id === confirmDelete.id) {
        cancelEdit();
      }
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

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Diesel Issue</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Bidirectional 1-to-1 Equipment ↔ Vehicle autofill · Automatic balance deduction
          </p>
        </div>
        {onGoToReceipt && availableBalance <= 0 && (
          <button
            type="button"
            onClick={onGoToReceipt}
            className="min-h-[42px] inline-flex items-center justify-center gap-2 rounded-lg border border-blue-200 bg-blue-50 hover:bg-blue-100 px-3.5 py-2 text-sm font-medium text-blue-800 whitespace-nowrap"
          >
            Add Diesel Receipt First
          </button>
        )}
      </div>

      {/* Summary KPI Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
        <div className="bg-blue-700 text-white rounded-xl p-4">
          <p className="text-xs font-medium text-blue-100">Available Diesel</p>
          <p className="text-2xl font-bold tabular-nums mt-1">
            {showSyncingPlaceholder ? 'Syncing...' : `${formatQty(availableBalance)} L`}
          </p>
          <p className="text-[11px] text-blue-100 mt-0.5">
            Current tank balance
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Total Issued (All)</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1">
            {showSyncingPlaceholder ? 'Syncing...' : `${formatQty(formulaStats.totalIssued)} L`}
          </p>
          <p className="text-[11px] text-slate-500 mt-0.5">
            {dieselIssues.length} issue record(s)
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Filtered Issued</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1">
            {formatQty(periodIssuedTotal)} L
          </p>
          <p className="text-[11px] text-slate-500 mt-0.5">
            {filteredIssues.length} matching issue(s)
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Top Equipment</p>
          <p className="text-lg font-bold font-mono text-blue-800 truncate mt-1">
            {equipmentSummary[0]?.equipmentNumber || '—'}
          </p>
          <p className="text-[11px] text-slate-500 tabular-nums mt-0.5">
            {equipmentSummary[0]
              ? `${formatQty(equipmentSummary[0].litres)} L (${equipmentSummary[0].count}x)`
              : 'No issues yet'}
          </p>
        </div>
      </div>

      {!isTemporaryMode && ledgerDiscrepancies.length > 0 && (
        <div className="rounded-xl border border-amber-300 bg-amber-50 p-4 text-xs text-amber-950 space-y-2">
          <div className="flex items-start gap-2.5">
            <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
            <div className="space-y-1">
              <p className="font-semibold text-sm text-amber-950">
                Unbacked Summary Ledger Excluded — Totals Computed From Verified Records Only
              </p>
              <p className="text-amber-900 leading-relaxed">
                Found a Firestore{' '}
                <code className="bg-white/80 px-1 py-0.5 rounded border border-amber-200">dieselLedger</code>{' '}
                summary document whose counters do not have matching saved records in{' '}
                <code className="bg-white/80 px-1 py-0.5 rounded border border-amber-200">dieselIssues</code> or{' '}
                <code className="bg-white/80 px-1 py-0.5 rounded border border-amber-200">dieselStockEntries</code>.
                Dashboard KPIs exclude unbacked summary counters so Total Issued and Available Diesel reflect saved transactions only.
              </p>
            </div>
          </div>
          <div className="space-y-1.5 pl-6">
            {ledgerDiscrepancies.map(({ ledger: l }) => (
              <div
                key={l.id || l.ownerUid}
                className="rounded-lg border border-amber-200 bg-white/90 px-3 py-2 font-mono text-[11px] text-slate-800 space-y-0.5"
              >
                <p>
                  Project: <strong>{firebaseProjectMeta.projectId || '—'}</strong> · DB:{' '}
                  <strong>{firebaseProjectMeta.firestoreDatabaseId || '—'}</strong>
                </p>
                <p>
                  Doc: <strong>dieselLedger/{l.id || 'unknown'}</strong> ·{' '}
                  <code>openingStock</code>: <strong>{formatQty(l.openingStock)} L</strong> ·{' '}
                  <code>totalAdded</code>: <strong>{formatQty(l.totalAdded)} L</strong> ·{' '}
                  <code>totalIssued</code>: <strong>{formatQty(l.totalIssued)} L</strong> ·{' '}
                  <code>availableBalance</code>: <strong>{formatQty(l.availableBalance)} L</strong>
                </p>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Diesel Issue Entry / Edit Form */}
      {!canIssue ? (
        <div className="rounded-xl border border-slate-200 bg-white p-4 text-sm text-slate-700 flex items-center gap-2.5">
          <Eye className="w-4 h-4 text-blue-700 shrink-0" />
          <span>
            You have <strong>View Only</strong> access. Issuing or editing diesel entries requires Store Operator or Administrator permissions.
          </span>
        </div>
      ) : (
        <form
          onSubmit={handleSubmit}
          className={`bg-white border rounded-xl p-5 space-y-4 ${
            editingIssue ? 'border-blue-400 shadow-xs' : 'border-slate-200'
          }`}
        >
          <div className="flex items-center justify-between border-b border-slate-100 pb-3">
            <div className="flex items-center gap-2">
              <Fuel className="w-5 h-5 text-blue-700" />
              <h3 className="text-base font-semibold text-slate-900">
                {editingIssue ? 'Edit Diesel Issue' : 'Record Diesel Issue'}
              </h3>
            </div>
            <div className="flex items-center gap-3">
              <span className="text-xs font-medium text-slate-500 tabular-nums">
                Max Allowed: <strong className="text-slate-900">{formatQty(maxEditableBalance)} L</strong>
              </span>
              {editingIssue && (
                <button
                  type="button"
                  onClick={cancelEdit}
                  className="p-1.5 rounded-lg text-slate-400 hover:bg-slate-100 hover:text-slate-700"
                  aria-label="Cancel edit"
                >
                  <X className="w-4 h-4" />
                </button>
              )}
            </div>
          </div>

          {mappings.length === 0 && !editingIssue && (
            <div className="rounded-lg border border-amber-200 bg-amber-50 p-3.5 text-sm text-amber-900 flex flex-wrap items-center justify-between gap-2">
              <div className="flex items-start gap-2">
                <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-amber-700" />
                <span>
                  No Equipment–Vehicle pairs exist yet. Register pairs in <strong>Equipment Master</strong> before issuing diesel.
                </span>
              </div>
              {onGoToEquipmentMaster && (
                <button
                  type="button"
                  onClick={onGoToEquipmentMaster}
                  className="text-xs font-semibold text-blue-800 underline"
                >
                  Open Equipment Master
                </button>
              )}
            </div>
          )}

          {editingIssue && !selectedMapping && (
            <div className="rounded-lg border border-blue-200 bg-blue-50 px-3.5 py-2.5 text-xs text-blue-900">
              Historical Equipment–Vehicle pair preserved:{' '}
              <strong className="font-mono">{editingIssue.equipmentNumber}</strong> ↔{' '}
              <strong className="font-mono">{editingIssue.vehicleNumber || '—'}</strong>. Leave Equipment/Vehicle unselected to keep this historical pair, or pick a current mapping to reassign.
            </div>
          )}

          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
            <div>
              <label htmlFor="di-date" className="block text-sm font-medium text-slate-700 mb-1.5">
                Issue Date <span className="text-red-600">*</span>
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
              placeholder={
                editingIssue
                  ? `${editingIssue.equipmentNumber} (Keep or change)`
                  : 'Search Equipment Number...'
              }
              options={equipmentOptions}
              value={selectedMappingId}
              onChange={setSelectedMappingId}
              required={!editingIssue}
              emptyMessage="Not found. Add in Equipment Master."
            />

            <SearchableSelect
              id="di-veh"
              label="Vehicle Number"
              placeholder={
                editingIssue
                  ? `${editingIssue.vehicleNumber || 'None'} (Keep or change)`
                  : 'Search Vehicle Number...'
              }
              options={vehicleOptions}
              value={selectedMappingId}
              onChange={setSelectedMappingId}
              required={!editingIssue}
              emptyMessage="Not found. Add in Equipment Master."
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
                  Number.isFinite(parsedIssueQty) && parsedIssueQty > maxEditableBalance
                    ? 'border-red-400 bg-red-50 text-red-900 focus:border-red-600'
                    : 'border-slate-300 bg-white focus:border-blue-600'
                }`}
              />
            </div>

            <div>
              <label htmlFor="di-meter" className="block text-sm font-medium text-slate-700 mb-1.5">
                HMR / KM Reading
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
                placeholder="Operator or work location"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>
          </div>

          {selectedMapping && (
            <div className="rounded-lg border border-blue-200 bg-blue-50/70 px-4 py-2.5 text-xs text-blue-900 flex flex-wrap items-center gap-2">
              <ArrowLeftRight className="w-4 h-4 text-blue-700 shrink-0" />
              <span>
                1-to-1 Match:{' '}
                <strong className="font-mono">{selectedMapping.equipmentNumber}</strong> ↔{' '}
                <strong className="font-mono">{selectedMapping.vehicleNumber}</strong>
                {selectedMapping.description ? ` · ${selectedMapping.description}` : ''}
              </span>
            </div>
          )}

          {missingOwnerLedger && (
            <div className="rounded-lg border border-amber-200 bg-amber-50 px-4 py-3 text-xs text-amber-900 flex flex-wrap items-center justify-between gap-2">
              <span>
                No Diesel Tank Ledger is initialized yet for this Equipment&apos;s owner account. Record an Opening Stock or Diesel Receipt first.
              </span>
              {onGoToReceipt && (
                <button
                  type="button"
                  onClick={onGoToReceipt}
                  className="font-semibold text-blue-800 underline"
                >
                  Go to Diesel Receipt
                </button>
              )}
            </div>
          )}

          {Number.isFinite(parsedIssueQty) && parsedIssueQty > maxEditableBalance && (
            <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-sm text-red-800 flex items-center gap-2.5">
              <AlertCircle className="w-4 h-4 shrink-0 text-red-600" />
              <span>
                Insufficient diesel balance. Maximum allowed for this transaction is{' '}
                <strong>{formatQty(maxEditableBalance)} L</strong>.
              </span>
            </div>
          )}

          {formError && (
            <div
              role="alert"
              className="rounded-lg border border-red-300 bg-red-50 px-4 py-3 text-xs text-red-800 break-words"
            >
              <strong>Save failed:</strong> {formError}
            </div>
          )}

          <div className="flex items-center justify-end gap-3 pt-2 border-t border-slate-100">
            {editingIssue && (
              <button
                type="button"
                onClick={cancelEdit}
                className="min-h-[44px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
              >
                Cancel Edit
              </button>
            )}
            <button
              type="submit"
              disabled={
                submitting ||
                (!editingIssue && !selectedMapping) ||
                insufficientDiesel
              }
              className="min-h-[46px] inline-flex items-center justify-center gap-2 rounded-xl bg-blue-700 hover:bg-blue-800 disabled:bg-slate-300 disabled:text-slate-500 px-6 py-2.5 text-sm font-semibold text-white transition-colors whitespace-nowrap"
            >
              <Droplets className="w-4 h-4" />
              <span>
                {submitting
                  ? 'Saving...'
                  : editingIssue
                    ? 'Update Diesel Issue'
                    : 'Submit Diesel Issue'}
              </span>
            </button>
          </div>
        </form>
      )}

      {/* Search & Date Filters */}
      <div className="space-y-3">
        <div className="bg-white border border-slate-200 rounded-xl p-3.5">
          <div className="relative max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search by Equipment Number, Vehicle Number, or Remarks..."
              className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white pl-10 pr-4 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none"
            />
          </div>
        </div>

        <DateFilterBar filter={dateFilter} onChange={setDateFilter} />

        {/* Equipment-wise Consumption Compact Breakdown */}
        {equipmentSummary.length > 0 && (
          <div className="bg-white border border-slate-200 rounded-xl p-4">
            <h3 className="text-xs font-semibold uppercase tracking-wide text-slate-500 mb-3">
              Equipment-wise Consumption ({equipmentSummary.length})
            </h3>
            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-2.5">
              {equipmentSummary.slice(0, 10).map((item) => (
                <div
                  key={item.equipmentNumber}
                  className="rounded-lg border border-slate-200 bg-slate-50/70 p-2.5"
                >
                  <p className="font-mono text-xs font-semibold text-blue-800 truncate">
                    {item.equipmentNumber}
                  </p>
                  <p className="font-mono text-[11px] text-slate-500 truncate">
                    {item.vehicleNumber || '—'}
                  </p>
                  <p className="text-sm font-bold tabular-nums text-slate-900 mt-1">
                    {formatQty(item.litres)} L
                  </p>
                </div>
              ))}
            </div>
          </div>
        )}

        {/* Mobile Cards */}
        <div className="md:hidden space-y-2.5">
          {filteredIssues.length === 0 ? (
            <div className="bg-white border border-slate-200 rounded-xl p-8 text-center text-sm text-slate-500">
              No diesel issue records match the selected filters.
            </div>
          ) : (
            filteredIssues.map((row) => (
              <div
                key={row.id}
                className="bg-white border border-slate-200 rounded-xl p-4 space-y-2"
              >
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <p className="text-xs text-slate-500 tabular-nums">{row.transactionDate}</p>
                    <p className="font-mono text-sm font-semibold text-blue-800 mt-0.5">
                      {row.equipmentNumber}
                    </p>
                    <p className="font-mono text-xs text-slate-700">
                      Vehicle: {row.vehicleNumber || '—'}
                    </p>
                  </div>
                  <div className="text-right shrink-0">
                    <p className="text-base font-bold tabular-nums text-slate-900">
                      {formatQty(row.quantity)} L
                    </p>
                    <p className="text-[11px] text-slate-500 tabular-nums">
                      Bal: {formatQty(row.balanceAfter)} L
                    </p>
                  </div>
                </div>
                {(row.meterReading || row.remarks) && (
                  <p className="text-xs text-slate-600 border-t border-slate-100 pt-2">
                    {row.meterReading ? `HMR/KM: ${row.meterReading}` : ''}
                    {row.meterReading && row.remarks ? ' · ' : ''}
                    {row.remarks}
                  </p>
                )}
                {canIssue && (
                  <div className="flex items-center justify-end gap-2 pt-1 border-t border-slate-100">
                    <button
                      type="button"
                      onClick={() => startEdit(row)}
                      className="min-h-[38px] inline-flex items-center gap-1.5 px-3 py-1 rounded-lg border border-slate-200 text-xs font-medium text-slate-700 hover:bg-blue-50 hover:text-blue-700"
                    >
                      <Edit2 className="w-3.5 h-3.5" />
                      Edit
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmDelete(row)}
                      className="min-h-[38px] inline-flex items-center gap-1.5 px-3 py-1 rounded-lg border border-red-200 text-xs font-medium text-red-700 hover:bg-red-50"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      Delete
                    </button>
                  </div>
                )}
              </div>
            ))
          )}
        </div>

        {/* Desktop Table */}
        <div className="hidden md:block bg-white border border-slate-200 rounded-xl overflow-hidden">
          {filteredIssues.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              No diesel issue records match the selected filters.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">Equipment No.</th>
                    <th className="py-3 px-4">Vehicle No.</th>
                    <th className="py-3 px-4 text-right">Quantity (L)</th>
                    <th className="py-3 px-4 text-right">Balance After (L)</th>
                    <th className="py-3 px-4">HMR / KM</th>
                    <th className="py-3 px-4">Remarks</th>
                    {canIssue && <th className="py-3 px-4 text-right">Actions</th>}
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
                        {row.vehicleNumber || '—'}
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
                      {canIssue && (
                        <td className="py-3 px-4 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => startEdit(row)}
                              className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-slate-200 text-xs font-medium text-slate-700 hover:bg-blue-50 hover:text-blue-700"
                              title="Edit diesel issue"
                            >
                              <Edit2 className="w-3.5 h-3.5" />
                              <span>Edit</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDelete(row)}
                              className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-red-200 text-xs font-medium text-red-700 hover:bg-red-50"
                              title="Delete diesel issue"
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
      </div>

      {/* Confirmation Dialog */}
      {confirmDelete && (
        <div className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4">
          <div className="max-w-md w-full bg-white rounded-xl border border-slate-200 p-5 shadow-xl space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-lg bg-red-50 text-red-700 flex items-center justify-center shrink-0">
                <AlertTriangle className="w-5 h-5" />
              </div>
              <div>
                <h3 className="text-base font-semibold text-slate-900">
                  Delete Diesel Issue?
                </h3>
                <p className="text-sm text-slate-600 mt-1">
                  This will delete the{' '}
                  <strong>{formatQty(confirmDelete.quantity)} L</strong> issue for{' '}
                  <strong className="font-mono">{confirmDelete.equipmentNumber}</strong> and add{' '}
                  <strong>{formatQty(confirmDelete.quantity)} L</strong> back to your available diesel balance.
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
                {deleting ? 'Deleting...' : 'Delete Issue'}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
