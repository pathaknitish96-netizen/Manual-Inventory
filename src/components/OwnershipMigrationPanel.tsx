import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Database,
  Lock,
  RefreshCw,
  ShieldCheck,
  Users,
} from 'lucide-react';
import {
  buildOwnershipDryRunReport,
  type MigrationBucket,
  type MigrationCollectionName,
} from '../lib/ownershipMigration';
import { executeConfidentOwnershipMigration } from '../services/inventoryService';
import {
  isMasterAdminRole,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type Employee,
  type EquipmentVehicleMapping,
  type Material,
  type MaterialIssue,
  type StockMovement,
  type UserProfile,
  type UserRole,
} from '../types/inventory';

interface OwnershipMigrationPanelProps {
  users: UserProfile[];
  employees: Employee[];
  materials: Material[];
  mappings: EquipmentVehicleMapping[];
  materialIssues: MaterialIssue[];
  stockMovements: StockMovement[];
  dieselStockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  dieselLedgers: DieselLedger[];
  role: UserRole;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

const CONFIRM_PHRASE = 'MIGRATE CONFIDENT RECORDS';

const COLLECTION_SHORT_LABELS: Record<MigrationCollectionName, string> = {
  employees: 'Employees',
  materials: 'Materials',
  equipmentVehicles: 'Equip/Veh',
  materialIssues: 'Mat Issues',
  stockMovements: 'Stock Mov',
  dieselStockEntries: 'Diesel Stock',
  dieselIssues: 'Diesel Issues',
  dieselLedger: 'Diesel Ledger',
};

const BUCKET_META: {
  key: MigrationBucket;
  label: string;
  badgeClass: string;
}[] = [
  {
    key: 'conflicting',
    label: 'Conflicting (Skipped)',
    badgeClass: 'bg-red-100 text-red-900 border-red-200',
  },
  {
    key: 'unresolved',
    label: 'Unresolved (Skipped)',
    badgeClass: 'bg-amber-100 text-amber-900 border-amber-200',
  },
  {
    key: 'confident',
    label: 'Confident (Ready)',
    badgeClass: 'bg-emerald-100 text-emerald-900 border-emerald-200',
  },
  {
    key: 'alreadyScoped',
    label: 'Already Scoped',
    badgeClass: 'bg-slate-100 text-slate-700 border-slate-200',
  },
];

export const OwnershipMigrationPanel: React.FC<OwnershipMigrationPanelProps> = ({
  users,
  employees,
  materials,
  mappings,
  materialIssues,
  stockMovements,
  dieselStockEntries,
  dieselIssues,
  dieselLedgers,
  role,
  onNotify,
}) => {
  const [scanVersion, setScanVersion] = useState(0);
  const [activeBucket, setActiveBucket] = useState<MigrationBucket>('confident');
  const [showAllRecords, setShowAllRecords] = useState(false);
  const [acknowledged, setAcknowledged] = useState(false);
  const [confirmText, setConfirmText] = useState('');
  const [executing, setExecuting] = useState(false);
  const [executionResult, setExecutionResult] = useState<{
    migratedCount: number;
    skippedCount: number;
    logs: string[];
  } | null>(null);

  const report = useMemo(() => {
    void scanVersion;
    return buildOwnershipDryRunReport({
      users,
      employees,
      materials,
      mappings,
      materialIssues,
      stockMovements,
      dieselStockEntries,
      dieselIssues,
      dieselLedgers,
    });
  }, [
    scanVersion,
    users,
    employees,
    materials,
    mappings,
    materialIssues,
    stockMovements,
    dieselStockEntries,
    dieselIssues,
    dieselLedgers,
  ]);

  if (!isMasterAdminRole(role)) {
    return null;
  }

  const filteredRecords = report.records.filter((r) => r.bucket === activeBucket);
  const visibleRecords = showAllRecords
    ? filteredRecords
    : filteredRecords.slice(0, 50);

  const phraseMatches =
    confirmText.trim().toUpperCase() === CONFIRM_PHRASE;
  const canExecute =
    !executing &&
    report.totals.confident > 0 &&
    acknowledged &&
    phraseMatches;

  const handleRefreshScan = () => {
    setScanVersion((v) => v + 1);
    setAcknowledged(false);
    setConfirmText('');
    onNotify({
      type: 'success',
      text: `Dry-Run ownership scan refreshed: ${report.totals.confident} confident, ${report.totals.unresolved} unresolved, ${report.totals.conflicting} conflicting.`,
    });
  };

  const handleExecuteMigration = async () => {
    if (!canExecute) return;
    setExecuting(true);
    try {
      const res = await executeConfidentOwnershipMigration(report.executionPlan);
      setExecutionResult(res);
      setAcknowledged(false);
      setConfirmText('');
      setScanVersion((v) => v + 1);
      onNotify({
        type: 'success',
        text: `Safe ownership migration complete: ${res.migratedCount} confident record${res.migratedCount === 1 ? '' : 's'} assigned (${res.skippedCount} skipped).`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text:
          err instanceof Error
            ? err.message
            : 'Safe ownership migration failed.',
      });
    } finally {
      setExecuting(false);
    }
  };

  return (
    <section className="bg-white border border-blue-200 rounded-xl p-5 sm:p-6 space-y-5">
      {/* Header */}
      <div className="flex flex-wrap items-start justify-between gap-3 border-b border-blue-100 pb-4">
        <div className="flex items-start gap-3">
          <Database className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h3 className="text-base font-semibold text-slate-900">
                3. Safe Ownership Migration (Dry-Run &amp; Additive Assignment)
              </h3>
              <span className="inline-flex items-center gap-1 rounded-md bg-blue-100 px-2 py-0.5 text-[11px] font-semibold text-blue-900">
                <Lock className="w-3 h-3" />
                Master Admin Only
              </span>
            </div>
            <p className="text-xs text-slate-600 mt-0.5">
              Inspects legacy records missing <code className="bg-slate-100 px-1 rounded">ownerUid</code> and classifies each record before any database write.
            </p>
          </div>
        </div>

        <button
          type="button"
          onClick={handleRefreshScan}
          disabled={executing}
          className="min-h-[38px] inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-1.5 text-xs font-semibold text-slate-700 transition-colors disabled:opacity-50"
        >
          <RefreshCw className="w-3.5 h-3.5 text-blue-700" />
          <span>Refresh Dry-Run Scan</span>
        </button>
      </div>

      {/* Non-destructive Safety Guarantees */}
      <div className="rounded-lg border border-emerald-200 bg-emerald-50/70 p-3.5 text-xs text-emerald-950 flex items-start gap-2.5">
        <ShieldCheck className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
        <div className="space-y-1">
          <p className="font-semibold">
            Non-Destructive Additive Migration Guarantees
          </p>
          <ul className="list-disc pl-4 space-y-0.5 text-emerald-900">
            <li>
              <strong>Zero automatic fallback:</strong> Records whose creator/performer UID cannot be verified (Unresolved) or whose links disagree (Conflicting) are <strong>never</strong> auto-assigned to Master Admin UID and are skipped.
            </li>
            <li>
              <strong>Preserves all state:</strong> Only sets <code className="bg-white/80 px-1 rounded">ownerUid</code> once on legacy docs plus additive scoped indexes and additive <code className="bg-white/80 px-1 rounded">dieselLedger/&#123;uid&#125;</code> copy. Existing quantities, balances, timestamps, immutable audit history, and <code className="bg-white/80 px-1 rounded">dieselLedger/main</code> remain untouched.
            </li>
          </ul>
        </div>
      </div>

      {/* Summary KPIs */}
      <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
        <div className="rounded-lg border border-slate-200 bg-slate-50 p-3">
          <p className="text-[11px] font-medium text-slate-500">Total Scanned</p>
          <p className="text-xl font-bold text-slate-900 tabular-nums mt-0.5">
            {report.totals.total}
          </p>
        </div>
        <div className="rounded-lg border border-slate-200 bg-white p-3">
          <p className="text-[11px] font-medium text-slate-500">Already Scoped</p>
          <p className="text-xl font-bold text-slate-700 tabular-nums mt-0.5">
            {report.totals.alreadyScoped}
          </p>
        </div>
        <div className="rounded-lg border border-emerald-200 bg-emerald-50/60 p-3">
          <p className="text-[11px] font-semibold text-emerald-800">
            Confident (Ready)
          </p>
          <p className="text-xl font-bold text-emerald-900 tabular-nums mt-0.5">
            {report.totals.confident}
          </p>
        </div>
        <div className="rounded-lg border border-amber-200 bg-amber-50/60 p-3">
          <p className="text-[11px] font-semibold text-amber-800">
            Unresolved (Skipped)
          </p>
          <p className="text-xl font-bold text-amber-900 tabular-nums mt-0.5">
            {report.totals.unresolved}
          </p>
        </div>
        <div className="rounded-lg border border-red-200 bg-red-50/60 p-3">
          <p className="text-[11px] font-semibold text-red-800">
            Conflicting (Skipped)
          </p>
          <p className="text-xl font-bold text-red-900 tabular-nums mt-0.5">
            {report.totals.conflicting}
          </p>
        </div>
      </div>

      {/* Collection-by-Collection Dry-Run Table */}
      <div className="space-y-2">
        <h4 className="text-xs font-semibold uppercase tracking-wider text-slate-500">
          Collection Dry-Run Classification ({new Date(report.generatedAt).toLocaleTimeString()})
        </h4>
        <div className="overflow-x-auto rounded-lg border border-slate-200">
          <table className="w-full text-xs text-left">
            <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
              <tr>
                <th className="px-3 py-2 font-semibold">Collection</th>
                <th className="px-3 py-2 font-semibold text-right">Total</th>
                <th className="px-3 py-2 font-semibold text-right">Already Scoped</th>
                <th className="px-3 py-2 font-semibold text-right text-emerald-800">
                  Confident
                </th>
                <th className="px-3 py-2 font-semibold text-right text-amber-800">
                  Unresolved
                </th>
                <th className="px-3 py-2 font-semibold text-right text-red-800">
                  Conflicting
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {report.collectionSummaries.map((row) => (
                <tr key={row.collection} className="hover:bg-slate-50/60">
                  <td className="px-3 py-2 font-medium text-slate-900">
                    {row.label}
                  </td>
                  <td className="px-3 py-2 text-right tabular-nums text-slate-700">
                    {row.total}
                  </td>
                  <td className="px-3 py-2 text-right tabular-nums text-slate-600">
                    {row.alreadyScoped}
                  </td>
                  <td className="px-3 py-2 text-right tabular-nums font-semibold text-emerald-700">
                    {row.confident}
                  </td>
                  <td className="px-3 py-2 text-right tabular-nums font-semibold text-amber-700">
                    {row.unresolved}
                  </td>
                  <td className="px-3 py-2 text-right tabular-nums font-semibold text-red-700">
                    {row.conflicting}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Proposed Ownership Breakdown */}
      <div className="space-y-2">
        <div className="flex items-center gap-2">
          <Users className="w-4 h-4 text-blue-700" />
          <h4 className="text-xs font-semibold uppercase tracking-wider text-slate-500">
            Proposed Ownership Breakdown (Confident Records Only)
          </h4>
        </div>

        {report.proposedOwners.length === 0 ? (
          <p className="text-xs text-slate-500 rounded-lg border border-slate-200 bg-slate-50 p-3">
            No pending legacy records with verified ownership require migration.
          </p>
        ) : (
          <div className="overflow-x-auto rounded-lg border border-slate-200">
            <table className="w-full text-xs text-left">
              <thead className="bg-slate-50 text-slate-600 border-b border-slate-200">
                <tr>
                  <th className="px-3 py-2 font-semibold">Proposed Owner</th>
                  <th className="px-3 py-2 font-semibold">Verified UID</th>
                  <th className="px-3 py-2 font-semibold text-right">Records</th>
                  <th className="px-3 py-2 font-semibold">Breakdown by Collection</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {report.proposedOwners.map((owner) => (
                  <tr key={owner.ownerUid}>
                    <td className="px-3 py-2">
                      <p className="font-semibold text-slate-900">
                        {owner.displayName}
                      </p>
                      <p className="text-[11px] text-slate-500">{owner.email}</p>
                    </td>
                    <td className="px-3 py-2 font-mono text-[11px] text-slate-600">
                      {owner.ownerUid}
                    </td>
                    <td className="px-3 py-2 text-right font-bold tabular-nums text-emerald-800">
                      {owner.totalRecords}
                    </td>
                    <td className="px-3 py-2 text-slate-700">
                      <div className="flex flex-wrap gap-1.5">
                        {Object.entries(owner.byCollection).map(([col, cnt]) => (
                          <span
                            key={col}
                            className="inline-flex items-center rounded bg-slate-100 px-2 py-0.5 text-[11px] font-medium text-slate-800"
                          >
                            {COLLECTION_SHORT_LABELS[col as MigrationCollectionName] || col}:{' '}
                            {cnt}
                          </span>
                        ))}
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {/* Record-level Diagnostic Inspector */}
      <div className="space-y-2.5">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h4 className="text-xs font-semibold uppercase tracking-wider text-slate-500">
            Record-Level Diagnostic Inspector
          </h4>
          <div className="flex flex-wrap gap-1.5">
            {BUCKET_META.map((b) => {
              const count = report.totals[b.key];
              const active = activeBucket === b.key;
              return (
                <button
                  key={b.key}
                  type="button"
                  onClick={() => {
                    setActiveBucket(b.key);
                    setShowAllRecords(false);
                  }}
                  className={`min-h-[32px] rounded-lg border px-2.5 py-1 text-xs font-medium transition-colors ${
                    active
                      ? 'border-blue-700 bg-blue-700 text-white'
                      : 'border-slate-200 bg-white text-slate-700 hover:bg-slate-50'
                  }`}
                >
                  {b.label} ({count})
                </button>
              );
            })}
          </div>
        </div>

        {filteredRecords.length === 0 ? (
          <p className="text-xs text-slate-500 rounded-lg border border-slate-200 bg-slate-50 p-3">
            No records in the <strong>{BUCKET_META.find((b) => b.key === activeBucket)?.label}</strong> bucket.
          </p>
        ) : (
          <div className="rounded-lg border border-slate-200 overflow-hidden">
            <div className="max-h-64 overflow-y-auto overflow-x-auto">
              <table className="w-full text-xs text-left">
                <thead className="bg-slate-50 text-slate-600 border-b border-slate-200 sticky top-0">
                  <tr>
                    <th className="px-3 py-2 font-semibold">Collection / ID</th>
                    <th className="px-3 py-2 font-semibold">Record Label</th>
                    <th className="px-3 py-2 font-semibold">Proposed Owner</th>
                    <th className="px-3 py-2 font-semibold">Diagnostic Reason</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {visibleRecords.map((rec) => (
                    <tr key={`${rec.collection}-${rec.id}`}>
                      <td className="px-3 py-2 whitespace-nowrap">
                        <span className="font-semibold text-slate-800">
                          {COLLECTION_SHORT_LABELS[rec.collection]}
                        </span>
                        <p className="font-mono text-[10px] text-slate-500">
                          {rec.id}
                        </p>
                      </td>
                      <td className="px-3 py-2 text-slate-800 max-w-xs truncate">
                        {rec.label}
                      </td>
                      <td className="px-3 py-2 text-slate-700">
                        {rec.proposedOwnerEmail ? (
                          <div>
                            <p className="font-medium text-emerald-800">
                              {rec.proposedOwnerEmail}
                            </p>
                            <p className="font-mono text-[10px] text-slate-500">
                              {rec.proposedOwnerUid}
                            </p>
                          </div>
                        ) : (
                          <span className="text-slate-400">— (Skipped)</span>
                        )}
                      </td>
                      <td className="px-3 py-2 text-slate-600">{rec.reason}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {filteredRecords.length > 50 && (
              <div className="bg-slate-50 border-t border-slate-200 px-3 py-2 flex items-center justify-between text-xs text-slate-600">
                <span>
                  Showing {visibleRecords.length} of {filteredRecords.length} records
                </span>
                <button
                  type="button"
                  onClick={() => setShowAllRecords((v) => !v)}
                  className="font-semibold text-blue-700 hover:text-blue-800"
                >
                  {showAllRecords ? 'Show First 50' : 'Show All'}
                </button>
              </div>
            )}
          </div>
        )}
      </div>

      {/* Warning if unresolved or conflicting records exist */}
      {(report.totals.unresolved > 0 || report.totals.conflicting > 0) && (
        <div className="rounded-lg border border-amber-200 bg-amber-50 p-3.5 text-xs text-amber-950 flex items-start gap-2.5">
          <AlertTriangle className="w-4 h-4 text-amber-700 shrink-0 mt-0.5" />
          <span>
            <strong>{report.totals.unresolved}</strong> unresolved and{' '}
            <strong>{report.totals.conflicting}</strong> conflicting legacy records were detected. They will{' '}
            <strong>not</strong> be modified during migration and remain accessible only to Master Admin until reconciled.
          </span>
        </div>
      )}

      {/* Explicit Confirmation & Execution Gate */}
      <div className="rounded-xl border border-slate-200 bg-slate-50 p-4 space-y-3">
        <h4 className="text-sm font-semibold text-slate-900">
          Explicit Master Admin Confirmation
        </h4>

        <label className="flex items-start gap-2.5 text-xs text-slate-700 cursor-pointer">
          <input
            type="checkbox"
            checked={acknowledged}
            onChange={(e) => setAcknowledged(e.target.checked)}
            disabled={report.totals.confident === 0 || executing}
            className="mt-0.5 rounded border-slate-300 text-blue-700 focus:ring-blue-600"
          />
          <span>
            I have reviewed the Dry-Run classification above. Proceed to stamp{' '}
            <strong>{report.totals.confident}</strong> confidently identified legacy record
            {report.totals.confident === 1 ? '' : 's'} with verified{' '}
            <code className="bg-white px-1 rounded">ownerUid</code> (skipping{' '}
            {report.totals.unresolved} unresolved and {report.totals.conflicting} conflicting records, with zero deletions or balance changes).
          </span>
        </label>

        <div className="flex flex-col sm:flex-row sm:items-center gap-3">
          <input
            type="text"
            value={confirmText}
            onChange={(e) => setConfirmText(e.target.value)}
            disabled={report.totals.confident === 0 || executing}
            placeholder={`Type ${CONFIRM_PHRASE}`}
            className="flex-1 min-h-[42px] rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs font-mono text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none disabled:bg-slate-100"
          />
          <button
            type="button"
            onClick={handleExecuteMigration}
            disabled={!canExecute}
            className="min-h-[42px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-xs font-semibold text-white transition-colors disabled:bg-slate-300 disabled:cursor-not-allowed whitespace-nowrap"
          >
            <CheckCircle2 className="w-4 h-4" />
            <span>
              {executing
                ? 'Migrating Confident Records...'
                : `Execute Confident Migration (${report.totals.confident})`}
            </span>
          </button>
        </div>
      </div>

      {/* Execution Audit Log */}
      {executionResult && (
        <div className="rounded-lg border border-emerald-200 bg-emerald-50 p-4 space-y-2">
          <p className="text-xs font-semibold text-emerald-900">
            Last Migration Run: {executionResult.migratedCount} migrated,{' '}
            {executionResult.skippedCount} skipped
          </p>
          {executionResult.logs.length > 0 && (
            <ul className="max-h-40 overflow-y-auto text-[11px] font-mono text-emerald-900 space-y-1 bg-white/80 rounded p-2.5 border border-emerald-200">
              {executionResult.logs.map((line, i) => (
                <li key={`${line}-${i}`}>{line}</li>
              ))}
            </ul>
          )}
        </div>
      )}
    </section>
  );
};
