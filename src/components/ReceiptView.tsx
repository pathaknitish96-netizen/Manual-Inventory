import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import type { Timestamp } from 'firebase/firestore';
import {
  AlertTriangle,
  Edit2,
  Eye,
  Plus,
  Search,
  ShieldCheck,
  Trash2,
  X,
} from 'lucide-react';
import {
  createDefaultDateFilter,
  formatQty,
  generateId,
  matchesDateFilter,
  todayISO,
} from '../lib/dateFilter';
import { firebaseProjectMeta, formatFirestoreError } from '../lib/firebase';
import {
  auditOpeningBalanceSources,
  calculateDieselBalanceFormula,
} from '../lib/temporaryInventory';
import {
  deleteDieselStockEntry,
  recordDieselStockEntry,
  updateDieselStockEntry,
} from '../services/inventoryService';
import {
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type DateFilterState,
  type DieselCreditNoteRecord,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type StockMovementType,
  type UserRole,
} from '../types/inventory';
import { DateFilterBar } from './DateFilterBar';

function formatAuditTimestamp(ts?: Timestamp): string {
  if (!ts || typeof ts.toDate !== 'function') return '—';
  return ts.toDate().toLocaleString('en-IN', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
    hour: '2-digit',
    minute: '2-digit',
  });
}

interface ReceiptViewProps {
  ledger: DieselLedger | null;
  ownLedger?: DieselLedger | null;
  ledgers?: DieselLedger[];
  writeOwnerUid?: string;
  isLoadingCloud?: boolean;
  stockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  user: User;
  role: UserRole;
  isTemporaryMode: boolean;
  onTemporaryAdd: (input: {
    transactionDate: string;
    entryType: StockMovementType;
    quantity: number;
    supplier: string;
    invoiceNumber: string;
    remarks: string;
  }) => number;
  onTemporaryUpdate: (
    entryId: string,
    updates: {
      transactionDate: string;
      quantity: number;
      supplier: string;
      invoiceNumber: string;
      remarks: string;
    }
  ) => number;
  onTemporaryDelete: (entryId: string) => number;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const ReceiptView: React.FC<ReceiptViewProps> = ({
  ledger,
  ownLedger,
  ledgers,
  writeOwnerUid,
  isLoadingCloud = false,
  stockEntries,
  dieselIssues,
  creditNotes,
  user,
  role,
  isTemporaryMode,
  onTemporaryAdd,
  onTemporaryUpdate,
  onTemporaryDelete,
  onNotify,
}) => {
  const canWrite = isOperatorOrAboveRole(role);
  const effectiveWriteOwnerUid = writeOwnerUid || user.uid;
  const ownLedgerOpeningBlocked =
    !isTemporaryMode && Number(ownLedger?.openingStock || 0) > 0;
  const [showForm, setShowForm] = useState(false);
  const [editing, setEditing] = useState<DieselStockEntry | null>(null);
  const [confirmDelete, setConfirmDelete] = useState<DieselStockEntry | null>(null);
  const [formError, setFormError] = useState<string | null>(null);
  const [deleteError, setDeleteError] = useState<string | null>(null);

  const [txDate, setTxDate] = useState(todayISO());
  const [entryType, setEntryType] = useState<StockMovementType>('addition');
  const [invoiceNumber, setInvoiceNumber] = useState('');
  const [supplier, setSupplier] = useState('');
  const [quantity, setQuantity] = useState('');
  const [remarks, setRemarks] = useState('');
  const [txId, setTxId] = useState(() => generateId('dse'));
  const [submitting, setSubmitting] = useState(false);
  const [deleting, setDeleting] = useState(false);

  const [search, setSearch] = useState('');
  const [dateFilter, setDateFilter] = useState<DateFilterState>(() =>
    createDefaultDateFilter()
  );

  const hasOpening = useMemo(() => {
    if (isTemporaryMode) {
      return stockEntries.some((e) => e.entryType === 'opening');
    }
    return stockEntries.some(
      (e) =>
        e.entryType === 'opening' &&
        (!e.ownerUid || e.ownerUid === effectiveWriteOwnerUid)
    );
  }, [isTemporaryMode, stockEntries, effectiveWriteOwnerUid]);

  const formulaStats = useMemo(
    () => calculateDieselBalanceFormula(stockEntries, dieselIssues, creditNotes),
    [stockEntries, dieselIssues, creditNotes]
  );

  const openingAudit = useMemo(() => {
    const inspectLedgers =
      ledgers && ledgers.length > 0 ? ledgers : ledger ? [ledger] : [];
    return auditOpeningBalanceSources(stockEntries, inspectLedgers, isTemporaryMode);
  }, [stockEntries, ledgers, ledger, isTemporaryMode]);

  const showSyncingPlaceholder =
    isLoadingCloud && !isTemporaryMode && stockEntries.length === 0 && !ledger;

  const filteredEntries = useMemo(() => {
    const q = search.trim().toLowerCase();
    return stockEntries
      .filter((e) => matchesDateFilter(e.transactionDate, dateFilter))
      .filter((e) => {
        if (!q) return true;
        return (
          (e.invoiceNumber || '').toLowerCase().includes(q) ||
          (e.supplier || '').toLowerCase().includes(q) ||
          (e.supplierOrRef || '').toLowerCase().includes(q) ||
          (e.remarks || '').toLowerCase().includes(q) ||
          (e.transactionDate || '').includes(q)
        );
      })
      .sort((a, b) => (b.transactionDate || '').localeCompare(a.transactionDate || ''));
  }, [stockEntries, dateFilter, search]);

  const filteredTotalQty = useMemo(
    () =>
      filteredEntries.reduce(
        (sum, item) => sum + Number(item.quantity || 0),
        0
      ),
    [filteredEntries]
  );

  const openAddForm = () => {
    setEditing(null);
    setFormError(null);
    setTxDate(todayISO());
    setEntryType(hasOpening || ownLedgerOpeningBlocked ? 'addition' : 'opening');
    setInvoiceNumber('');
    setSupplier('');
    setQuantity('');
    setRemarks('');
    setTxId(generateId('dse'));
    setShowForm(true);
  };

  const openEditForm = (entry: DieselStockEntry) => {
    setEditing(entry);
    setFormError(null);
    setTxDate(entry.transactionDate);
    setEntryType(entry.entryType);
    setInvoiceNumber(entry.invoiceNumber || '');
    setSupplier(entry.supplier || entry.supplierOrRef || '');
    setQuantity(String(entry.quantity));
    setRemarks(entry.remarks || '');
    setShowForm(true);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;
    setFormError(null);
    const qty = Number(quantity);
    if (!Number.isFinite(qty) || (entryType !== 'adjustment' && qty <= 0) || qty === 0) {
      const msg = 'Enter a valid Diesel Quantity in Litres.';
      setFormError(msg);
      onNotify({ type: 'error', text: msg });
      return;
    }

    setSubmitting(true);
    try {
      let nextBal = 0;
      if (editing) {
        if (isTemporaryMode) {
          nextBal = onTemporaryUpdate(editing.id, {
            transactionDate: txDate,
            quantity: qty,
            supplier,
            invoiceNumber,
            remarks,
          });
        } else {
          const res = await updateDieselStockEntry(
            editing,
            {
              transactionDate: txDate,
              quantity: qty,
              supplier,
              invoiceNumber,
              remarks,
            },
            user
          );
          nextBal = res.availableBalance;
        }
        onNotify({
          type: 'success',
          text: `Updated diesel receipt (${formatQty(qty)} L). Available balance: ${formatQty(nextBal)} L.`,
        });
      } else {
        if (isTemporaryMode) {
          nextBal = onTemporaryAdd({
            transactionDate: txDate,
            entryType,
            quantity: qty,
            supplier,
            invoiceNumber,
            remarks,
          });
        } else {
          const res = await recordDieselStockEntry(
            {
              txId,
              transactionDate: txDate,
              entryType,
              quantity: qty,
              supplier,
              invoiceNumber,
              remarks,
            },
            user,
            effectiveWriteOwnerUid
          );
          nextBal = res.availableBalance;
        }
        onNotify({
          type: 'success',
          text: `Saved ${entryType === 'opening' ? 'Opening Stock' : entryType === 'addition' ? 'Diesel Receipt' : 'Adjustment'} (${formatQty(qty)} L). Available balance: ${formatQty(nextBal)} L.`,
        });
      }
      setShowForm(false);
      setEditing(null);
      setFormError(null);
      setTxId(generateId('dse'));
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
        ? onTemporaryDelete(confirmDelete.id)
        : (await deleteDieselStockEntry(confirmDelete, user)).availableBalance;
      onNotify({
        type: 'success',
        text:
          !isTemporaryMode && !confirmDelete.ownerUid
            ? `Deleted legacy receipt (${formatQty(confirmDelete.quantity)} L).`
            : `Deleted receipt (${formatQty(confirmDelete.quantity)} L). Available balance: ${formatQty(nextBal)} L.`,
      });
      if (editing?.id === confirmDelete.id) {
        setShowForm(false);
        setEditing(null);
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
          <h2 className="text-xl font-bold text-slate-900">Diesel Receipts</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Inward fuel tankers, opening balance &amp; automatic tank balance calculation
          </p>
        </div>

        {canWrite && (
          <button
            type="button"
            onClick={openAddForm}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-sm font-semibold text-white transition-colors whitespace-nowrap shrink-0"
          >
            <Plus className="w-4 h-4" />
            <span>{hasOpening ? 'Add Diesel Receipt' : 'Add Opening / Receipt'}</span>
          </button>
        )}
      </div>

      {/* KPI Summary Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Opening Balance</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1">
            {showSyncingPlaceholder ? 'Syncing...' : `${formatQty(formulaStats.openingStock)} L`}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Total Receipts</p>
          <p className="text-2xl font-bold tabular-nums text-emerald-700 mt-1">
            {showSyncingPlaceholder ? 'Syncing...' : `+${formatQty(formulaStats.totalReceipts)} L`}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Filtered Total</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1">
            {showSyncingPlaceholder ? 'Syncing...' : `${formatQty(filteredTotalQty)} L`}
          </p>
          <p className="text-[11px] text-slate-500 mt-0.5">
            {filteredEntries.length} receipt(s)
          </p>
        </div>
        <div className="bg-blue-700 text-white rounded-xl p-4">
          <p className="text-xs font-medium text-blue-100">Available Diesel</p>
          <p className="text-2xl font-bold tabular-nums mt-1">
            {showSyncingPlaceholder ? 'Syncing...' : `${formatQty(formulaStats.closingBalance)} L`}
          </p>
          <p className="text-[11px] text-blue-100 mt-0.5">
            After issues &amp; credit notes
          </p>
        </div>
      </div>

      {/* Unbacked Ledger Discrepancy Inspection (Read-Only, never displays unverified balance as 100 L) */}
      {!isTemporaryMode && openingAudit.unbackedLedgers.length > 0 && (
        <div className="rounded-xl border border-amber-300 bg-amber-50 p-4 text-xs text-amber-950 space-y-2">
          <div className="flex items-start gap-2.5">
            <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
            <div className="space-y-1">
              <p className="font-semibold text-sm text-amber-950">
                Unbacked Summary Ledger Excluded — Opening Balance Set to 0 L
              </p>
              <p className="text-amber-900 leading-relaxed">
                Found a legacy or unbacked summary document in Firestore{' '}
                <code className="bg-white/80 px-1 py-0.5 rounded border border-amber-200">
                  dieselLedger
                </code>{' '}
                with no corresponding saved Opening Balance record in{' '}
                <code className="bg-white/80 px-1 py-0.5 rounded border border-amber-200">
                  dieselStockEntries
                </code>
                . Per policy, unbacked ledger summaries are excluded so Opening Balance reflects only verified saved records (0 L if none exist).
              </p>
            </div>
          </div>
          <div className="space-y-1.5 pl-6">
            {openingAudit.unbackedLedgers.map((l) => (
              <div
                key={l.id || l.ownerUid}
                className="rounded-lg border border-amber-200 bg-white/90 px-3 py-2 font-mono text-[11px] text-slate-800 space-y-0.5"
              >
                <p>
                  Project: <strong>{firebaseProjectMeta.projectId || '—'}</strong> · DB:{' '}
                  <strong>{firebaseProjectMeta.firestoreDatabaseId || '—'}</strong>
                </p>
                <p>
                  Doc: <strong>dieselLedger/{l.id || 'unknown'}</strong> · Ledger{' '}
                  <code>openingStock</code>: <strong>{formatQty(l.openingStock)} L</strong> ·{' '}
                  <code>availableBalance</code>: <strong>{formatQty(l.availableBalance)} L</strong>
                </p>
                <p>
                  ownerUid: {l.ownerUid || '—'} · updatedBy: {l.updatedBy || '—'} · updatedAt:{' '}
                  {formatAuditTimestamp(l.updatedAt)}
                </p>
              </div>
            ))}
          </div>
        </div>
      )}

      {/* Saved Opening Balance Records & Audit Trail */}
      {openingAudit.openingEntries.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
          <div className="flex items-center gap-2">
            <ShieldCheck className="w-4 h-4 text-blue-700 shrink-0" />
            <h3 className="text-sm font-semibold text-slate-900">
              Authorized Opening Balance &amp; Audit Trail ({openingAudit.openingEntries.length})
            </h3>
          </div>
          <div className="divide-y divide-slate-100">
            {openingAudit.openingEntries.map((row) => (
              <div
                key={row.id}
                className="py-2.5 first:pt-0 last:pb-0 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-2.5"
              >
                <div className="space-y-0.5 min-w-0">
                  <div className="flex flex-wrap items-center gap-2 text-sm">
                    <span className="font-bold tabular-nums text-emerald-700">
                      +{formatQty(row.quantity)} L
                    </span>
                    <span className="text-slate-500 tabular-nums text-xs">
                      Date: {row.transactionDate}
                    </span>
                    {row.invoiceNumber && (
                      <span className="font-mono text-xs text-blue-800">{row.invoiceNumber}</span>
                    )}
                    {row.supplier && (
                      <span className="text-xs text-slate-700">· {row.supplier}</span>
                    )}
                  </div>
                  <p className="text-[11px] font-mono text-slate-500 break-all">
                    Doc: dieselStockEntries/{row.id} · Owner: {row.ownerUid || 'legacy'} · Recorded by:{' '}
                    {row.performedByEmail || row.performedByUid || '—'} ({formatAuditTimestamp(row.createdAt)})
                    {row.updatedByEmail
                      ? ` · Updated by: ${row.updatedByEmail} (${formatAuditTimestamp(row.updatedAt)})`
                      : ''}
                  </p>
                </div>
                {canWrite && (
                  <div className="flex items-center gap-1.5 shrink-0">
                    <button
                      type="button"
                      onClick={() => openEditForm(row)}
                      className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-slate-200 text-xs font-medium text-slate-700 hover:bg-blue-50 hover:text-blue-700"
                    >
                      <Edit2 className="w-3.5 h-3.5" />
                      <span>Edit</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setConfirmDelete(row)}
                      className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-red-200 text-xs font-medium text-red-700 hover:bg-red-50"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      <span>Delete</span>
                    </button>
                  </div>
                )}
              </div>
            ))}
          </div>
        </div>
      )}

      {!canWrite && (
        <div className="rounded-xl border border-slate-200 bg-white p-4 text-sm text-slate-700 flex items-center gap-2.5">
          <Eye className="w-4 h-4 text-blue-700 shrink-0" />
          <span>
            You have <strong>View Only</strong> access. Editing or deleting Diesel Receipts requires Store Operator or Administrator permissions.
          </span>
        </div>
      )}

      {showForm && canWrite && (
        <form
          onSubmit={handleSubmit}
          className="bg-white border border-blue-200 rounded-xl p-5 space-y-4 shadow-xs"
        >
          <div className="flex items-center justify-between border-b border-slate-100 pb-3">
            <h3 className="text-base font-semibold text-slate-900">
              {editing
                ? editing.entryType === 'opening'
                  ? 'Edit Opening Balance'
                  : editing.entryType === 'adjustment'
                    ? 'Edit Manual Adjustment'
                    : 'Edit Diesel Receipt'
                : 'New Diesel Receipt'}
            </h3>
              <button
                type="button"
                onClick={() => {
                  setShowForm(false);
                  setEditing(null);
                  setFormError(null);
                }}
                className="p-2 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
                aria-label="Close receipt form"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            {!editing && !hasOpening && ownLedgerOpeningBlocked && (
              <div className="rounded-lg border border-amber-200 bg-amber-50 px-3.5 py-2.5 text-xs text-amber-900">
                Note: Your server summary document (<code className="font-mono">dieselLedger/{ownLedger?.id}</code>) currently has{' '}
                <strong>openingStock: {formatQty(Number(ownLedger?.openingStock || 0))} L</strong> without a matching saved opening record, so Firestore rules block creating a new Opening Stock entry on this ledger. Use{' '}
                <strong>Diesel Receipt</strong> to record fuel receipts.
              </div>
            )}

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
              <div>
                <label htmlFor="rc-date" className="block text-sm font-medium text-slate-700 mb-1">
                  Receipt Date <span className="text-red-600">*</span>
                </label>
                <input
                  id="rc-date"
                  type="date"
                  required
                  value={txDate}
                  onChange={(e) => setTxDate(e.target.value)}
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
                />
              </div>

              {!editing && (
                <div>
                  <label htmlFor="rc-type" className="block text-sm font-medium text-slate-700 mb-1">
                    Entry Type <span className="text-red-600">*</span>
                  </label>
                  <select
                    id="rc-type"
                    value={entryType}
                    onChange={(e) => setEntryType(e.target.value as StockMovementType)}
                    className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3 py-2 text-sm focus:border-blue-600 focus:outline-none"
                  >
                    {!hasOpening && !ownLedgerOpeningBlocked && (
                      <option value="opening">Opening Stock</option>
                    )}
                    <option value="addition">Diesel Receipt</option>
                    <option value="adjustment">Stock Adjustment (+/-)</option>
                  </select>
                </div>
              )}

              <div>
                <label htmlFor="rc-qty" className="block text-sm font-medium text-slate-700 mb-1">
                  Diesel Quantity (Litres) <span className="text-red-600">*</span>
                </label>
                <input
                  id="rc-qty"
                  type="number"
                  step="any"
                  required
                  value={quantity}
                  onChange={(e) => setQuantity(e.target.value)}
                  placeholder={entryType === 'adjustment' ? 'e.g. -50 or 100' : 'e.g. 2000'}
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm tabular-nums focus:border-blue-600 focus:outline-none"
                />
              </div>

              <div>
                <label htmlFor="rc-inv" className="block text-sm font-medium text-slate-700 mb-1">
                  Receipt Reference / Invoice No.
                </label>
                <input
                  id="rc-inv"
                  type="text"
                  maxLength={SCHEMA_LIMITS.INVOICE_MAX}
                  value={invoiceNumber}
                  onChange={(e) => setInvoiceNumber(e.target.value)}
                  placeholder="e.g. INV-2026-084"
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm font-mono focus:border-blue-600 focus:outline-none"
                />
              </div>

              <div>
                <label htmlFor="rc-sup" className="block text-sm font-medium text-slate-700 mb-1">
                  Supplier
                </label>
                <input
                  id="rc-sup"
                  type="text"
                  maxLength={SCHEMA_LIMITS.SUPPLIER_MAX}
                  value={supplier}
                  onChange={(e) => setSupplier(e.target.value)}
                  placeholder="e.g. IndianOil Bulk Depot"
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
                />
              </div>

              <div>
                <label htmlFor="rc-rem" className="block text-sm font-medium text-slate-700 mb-1">
                  Remarks
                </label>
                <input
                  id="rc-rem"
                  type="text"
                  maxLength={SCHEMA_LIMITS.REMARKS_MAX}
                  value={remarks}
                  onChange={(e) => setRemarks(e.target.value)}
                  placeholder="Tanker number, dip reading, or notes"
                  className="w-full min-h-[44px] rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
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

            <div className="flex items-center justify-end gap-3 pt-2 border-t border-slate-100">
              <button
                type="button"
                onClick={() => {
                  setShowForm(false);
                  setEditing(null);
                  setFormError(null);
                }}
                className="min-h-[44px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="submit"
                disabled={submitting}
                className="min-h-[44px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 text-sm font-semibold text-white transition-colors"
              >
                {submitting ? 'Saving...' : editing ? 'Update Receipt' : 'Save Receipt'}
              </button>
            </div>
          </form>
      )}

      {/* Search & Date Filter */}
      <div className="space-y-3">
        <div className="bg-white border border-slate-200 rounded-xl p-3.5">
          <div className="relative max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search Invoice Ref, Supplier, or Remarks..."
              className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white pl-10 pr-4 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none"
            />
          </div>
        </div>

        <DateFilterBar filter={dateFilter} onChange={setDateFilter} />

        {/* Mobile Cards */}
        <div className="md:hidden space-y-2.5">
          {filteredEntries.length === 0 ? (
            <div className="bg-white border border-slate-200 rounded-xl p-8 text-center text-sm text-slate-500">
              No diesel receipts match the selected filters.
            </div>
          ) : (
            filteredEntries.map((row) => (
              <div
                key={row.id}
                className="bg-white border border-slate-200 rounded-xl p-4 space-y-2"
              >
                <div className="flex items-start justify-between gap-2">
                  <div>
                    <p className="text-xs font-medium text-slate-500 tabular-nums">
                      {row.transactionDate} ·{' '}
                      {row.entryType === 'opening'
                        ? 'Opening Stock'
                        : row.entryType === 'addition'
                          ? 'Receipt'
                          : 'Adjustment'}
                    </p>
                    <p className="text-sm font-semibold text-slate-900 mt-0.5">
                      {row.supplier || row.supplierOrRef || '—'}
                    </p>
                    {row.invoiceNumber && (
                      <p className="text-xs font-mono text-blue-800">{row.invoiceNumber}</p>
                    )}
                  </div>
                  <div className="text-right shrink-0">
                    <p
                      className={`text-base font-bold tabular-nums ${
                        row.quantity >= 0 ? 'text-emerald-700' : 'text-red-700'
                      }`}
                    >
                      {row.quantity >= 0 ? `+${formatQty(row.quantity)}` : formatQty(row.quantity)} L
                    </p>
                    <p className="text-[11px] text-slate-500 tabular-nums">
                      Bal: {formatQty(row.balanceAfter)} L
                    </p>
                  </div>
                </div>
                {row.remarks && (
                  <p className="text-xs text-slate-600 border-t border-slate-100 pt-2">
                    {row.remarks}
                  </p>
                )}
                <p className="text-[11px] font-mono text-slate-400 break-all">
                  ID: {row.id} · By: {row.performedByEmail || row.performedByUid || '—'}
                  {row.createdAt ? ` · ${formatAuditTimestamp(row.createdAt)}` : ''}
                </p>
                {canWrite && (
                  <div className="flex items-center justify-end gap-2 pt-1 border-t border-slate-100">
                    <button
                      type="button"
                      onClick={() => openEditForm(row)}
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
          {filteredEntries.length === 0 ? (
            <div className="p-10 text-center text-sm text-slate-500">
              No diesel receipts match the selected filters.
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">Type</th>
                    <th className="py-3 px-4">Invoice / Ref</th>
                    <th className="py-3 px-4">Supplier</th>
                    <th className="py-3 px-4 text-right">Quantity (L)</th>
                    <th className="py-3 px-4 text-right">Balance After (L)</th>
                    <th className="py-3 px-4">Remarks &amp; Audit Trail</th>
                    {canWrite && <th className="py-3 px-4 text-right">Actions</th>}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredEntries.map((row) => (
                    <tr key={row.id} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 tabular-nums text-slate-700 whitespace-nowrap">
                        {row.transactionDate}
                      </td>
                      <td className="py-3 px-4 text-slate-700 whitespace-nowrap">
                        {row.entryType === 'opening'
                          ? 'Opening Stock'
                          : row.entryType === 'addition'
                            ? 'Receipt'
                            : 'Adjustment'}
                      </td>
                      <td className="py-3 px-4 font-mono text-xs text-blue-800 whitespace-nowrap">
                        {row.invoiceNumber || '—'}
                      </td>
                      <td className="py-3 px-4 text-slate-800">
                        {row.supplier || row.supplierOrRef || '—'}
                      </td>
                      <td
                        className={`py-3 px-4 text-right tabular-nums font-semibold whitespace-nowrap ${
                          row.quantity >= 0 ? 'text-emerald-700' : 'text-red-700'
                        }`}
                      >
                        {row.quantity >= 0 ? `+${formatQty(row.quantity)}` : formatQty(row.quantity)} L
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-900 whitespace-nowrap">
                        {formatQty(row.balanceAfter)} L
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-600">
                        <div>{row.remarks || '—'}</div>
                        <div className="text-[11px] font-mono text-slate-400 mt-0.5">
                          ID: {row.id} · By: {row.updatedByEmail || row.performedByEmail || row.performedByUid || '—'}
                          {(row.updatedAt || row.createdAt)
                            ? ` · ${formatAuditTimestamp(row.updatedAt || row.createdAt)}`
                            : ''}
                        </div>
                      </td>
                      {canWrite && (
                        <td className="py-3 px-4 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => openEditForm(row)}
                              className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-slate-200 text-xs font-medium text-slate-700 hover:bg-blue-50 hover:text-blue-700"
                              title="Edit record"
                            >
                              <Edit2 className="w-3.5 h-3.5" />
                              <span>Edit</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmDelete(row)}
                              className="min-h-[34px] inline-flex items-center gap-1 px-2.5 py-1 rounded-lg border border-red-200 text-xs font-medium text-red-700 hover:bg-red-50"
                              title="Delete record"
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
                  {confirmDelete.entryType === 'opening'
                    ? 'Delete Opening Balance?'
                    : confirmDelete.entryType === 'adjustment'
                      ? 'Delete Manual Adjustment?'
                      : 'Delete Diesel Receipt?'}
                </h3>
                <p className="text-sm text-slate-600 mt-1">
                  This will remove the {formatQty(confirmDelete.quantity)} L entry from{' '}
                  <strong className="tabular-nums">{confirmDelete.transactionDate}</strong> and recalculate the available diesel balance automatically.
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
                  {deleting ? 'Deleting...' : 'Delete Receipt'}
                </button>
              </div>
            </div>
          </div>
        )}
    </div>
  );
};
