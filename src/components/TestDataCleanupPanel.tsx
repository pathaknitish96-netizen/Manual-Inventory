import React, { useEffect, useMemo, useRef, useState } from 'react';
import type { User } from 'firebase/auth';
import {
  CheckCircle2,
  Database,
  Fuel,
  Lock,
  Package,
  ShieldCheck,
  Trash2,
  Truck,
  Users,
} from 'lucide-react';
import { formatQty, generateId, roundQty, todayISO } from '../lib/dateFilter';
import {
  adjustMaterialStock,
  deleteEmployee,
  deleteEquipmentVehicleMapping,
  deleteMaterial,
  recordDieselStockEntry,
} from '../services/inventoryService';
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
  type UserRole,
} from '../types/inventory';

interface TestDataCleanupPanelProps {
  materials: Material[];
  stockMovements: StockMovement[];
  materialIssues: MaterialIssue[];
  dieselLedger: DieselLedger | null;
  dieselStockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  employees: Employee[];
  mappings: EquipmentVehicleMapping[];
  user: User;
  role: UserRole;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

type TestMaterialAction = 'delete' | 'zero' | 'skip';

function normalizeCode(value?: string): string {
  return (value || '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function isTargetTestMaterial(m: Material): boolean {
  return (
    normalizeCode(m.materialCode) === 'M123' ||
    m.id.toUpperCase() === 'MAT_M123' ||
    m.id.toUpperCase().endsWith('__MAT_M123')
  );
}

function isTargetTestDieselIssue(d: DieselIssue): boolean {
  return (
    normalizeCode(d.equipmentNumber) === 'HIRED001' &&
    normalizeCode(d.vehicleNumber) === 'PB21GK8080' &&
    Math.abs(Number(d.quantity || 0) - 20.01) < 0.001
  );
}

function isLinkedDieselEntryMatch(entry: DieselStockEntry): boolean {
  const combined = `${entry.supplierOrRef || ''} ${entry.remarks || ''}`;
  return /hired\s*-?\s*001|pb\s*-?\s*21\s*-?\s*gk\s*-?\s*8080/i.test(combined);
}

export const TestDataCleanupPanel: React.FC<TestDataCleanupPanelProps> = ({
  materials,
  stockMovements,
  materialIssues,
  dieselLedger,
  dieselStockEntries,
  dieselIssues,
  employees,
  mappings,
  user,
  role,
  onNotify,
}) => {
  const sortedMaterials = useMemo(
    () =>
      [...materials].sort((a, b) =>
        a.materialCode.localeCompare(b.materialCode)
      ),
    [materials]
  );

  const otherMaterials = useMemo(
    () => sortedMaterials.filter((m) => !isTargetTestMaterial(m)),
    [sortedMaterials]
  );

  const sortedDieselEntries = useMemo(
    () =>
      [...dieselStockEntries].sort((a, b) =>
        b.transactionDate.localeCompare(a.transactionDate)
      ),
    [dieselStockEntries]
  );

  const sortedDieselIssues = useMemo(
    () =>
      [...dieselIssues].sort((a, b) =>
        b.transactionDate.localeCompare(a.transactionDate)
      ),
    [dieselIssues]
  );

  const [materialAction, setMaterialAction] =
    useState<TestMaterialAction>('delete');
  const [selectedMaterialIds, setSelectedMaterialIds] = useState<Set<string>>(
    () => new Set()
  );
  const [showOtherMaterials, setShowOtherMaterials] = useState(false);

  const [selectedDieselEntryIds, setSelectedDieselEntryIds] = useState<
    Set<string>
  >(() => new Set());
  const [selectedDieselIssueIds, setSelectedDieselIssueIds] = useState<
    Set<string>
  >(() => new Set());
  const [selectedEmployeeIds, setSelectedEmployeeIds] = useState<Set<string>>(
    () => new Set()
  );
  const [selectedMappingIds, setSelectedMappingIds] = useState<Set<string>>(
    () => new Set()
  );
  const [showMasterReview, setShowMasterReview] = useState(false);

  const [acknowledgedPreview, setAcknowledgedPreview] = useState(false);
  const [confirmPhrase, setConfirmPhrase] = useState('');
  const [executing, setExecuting] = useState(false);
  const [executionLog, setExecutionLog] = useState<string[]>([]);

  const didInitMaterials = useRef(false);
  const didInitDieselEntries = useRef(false);
  const didInitDieselIssues = useRef(false);

  // Auto-select ONLY M123 – CHALK on initial load (never TEST001 or genuine inventory)
  useEffect(() => {
    if (didInitMaterials.current || sortedMaterials.length === 0) return;
    didInitMaterials.current = true;
    const detected = sortedMaterials
      .filter(isTargetTestMaterial)
      .map((m) => m.id);
    setSelectedMaterialIds(new Set(detected));
  }, [sortedMaterials]);

  // Auto-select ONLY HIRED001 – PB21GK8080 (20.01 L) diesel issue on initial load
  useEffect(() => {
    if (didInitDieselIssues.current || sortedDieselIssues.length === 0) return;
    didInitDieselIssues.current = true;
    const detected = sortedDieselIssues
      .filter(isTargetTestDieselIssue)
      .map((d) => d.id);
    setSelectedDieselIssueIds(new Set(detected));
  }, [sortedDieselIssues]);

  // Auto-select dieselStockEntries only if explicitly referencing HIRED001 / PB21GK8080
  useEffect(() => {
    if (didInitDieselEntries.current || sortedDieselEntries.length === 0) return;
    didInitDieselEntries.current = true;
    const detected = sortedDieselEntries
      .filter(isLinkedDieselEntryMatch)
      .map((e) => e.id);
    setSelectedDieselEntryIds(new Set(detected));
  }, [sortedDieselEntries]);

  const toggleId = (
    setter: React.Dispatch<React.SetStateAction<Set<string>>>,
    id: string
  ) => {
    setter((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const selectedMaterials = useMemo(
    () => sortedMaterials.filter((m) => selectedMaterialIds.has(m.id)),
    [sortedMaterials, selectedMaterialIds]
  );

  const linkedMaterialMovements = useMemo(
    () =>
      stockMovements
        .filter(
          (mv) =>
            normalizeCode(mv.materialCode) === 'M123' ||
            mv.materialId.toUpperCase() === 'MAT_M123' ||
            mv.materialId.toUpperCase().endsWith('__MAT_M123') ||
            selectedMaterialIds.has(mv.materialId) ||
            selectedMaterials.some(
              (m) =>
                normalizeCode(m.materialCode) === normalizeCode(mv.materialCode)
            )
        )
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [stockMovements, selectedMaterialIds, selectedMaterials]
  );

  const linkedMaterialIssues = useMemo(
    () =>
      materialIssues
        .filter(
          (iss) =>
            normalizeCode(iss.materialCode) === 'M123' ||
            iss.materialId.toUpperCase() === 'MAT_M123' ||
            iss.materialId.toUpperCase().endsWith('__MAT_M123') ||
            selectedMaterialIds.has(iss.materialId) ||
            selectedMaterials.some(
              (m) =>
                normalizeCode(m.materialCode) ===
                normalizeCode(iss.materialCode)
            )
        )
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [materialIssues, selectedMaterialIds, selectedMaterials]
  );

  const selectedDieselEntries = useMemo(
    () => sortedDieselEntries.filter((e) => selectedDieselEntryIds.has(e.id)),
    [sortedDieselEntries, selectedDieselEntryIds]
  );

  const selectedDieselIssues = useMemo(
    () => sortedDieselIssues.filter((d) => selectedDieselIssueIds.has(d.id)),
    [sortedDieselIssues, selectedDieselIssueIds]
  );

  const targetDieselIssueDates = useMemo(
    () => new Set(selectedDieselIssues.map((d) => d.transactionDate)),
    [selectedDieselIssues]
  );

  const selectedEmployees = useMemo(
    () => employees.filter((e) => selectedEmployeeIds.has(e.id)),
    [employees, selectedEmployeeIds]
  );

  const selectedMappings = useMemo(
    () => mappings.filter((m) => selectedMappingIds.has(m.id)),
    [mappings, selectedMappingIds]
  );

  const dieselMath = useMemo(() => {
    const testAdded = roundQty(
      selectedDieselEntries.reduce((sum, e) => sum + Number(e.quantity || 0), 0)
    );
    const testIssued = roundQty(
      selectedDieselIssues.reduce((sum, d) => sum + Number(d.quantity || 0), 0)
    );
    const netTestImpact = roundQty(testAdded - testIssued);
    const offsettingDelta = roundQty(-netTestImpact);
    const currentBalance = Number(dieselLedger?.availableBalance ?? 0);
    const restoredBalance = roundQty(currentBalance + offsettingDelta);

    return {
      testAdded,
      testIssued,
      netTestImpact,
      offsettingDelta,
      currentBalance,
      restoredBalance,
      isValid:
        offsettingDelta === 0 || (!!dieselLedger && restoredBalance >= 0),
    };
  }, [selectedDieselEntries, selectedDieselIssues, dieselLedger]);

  const hasMaterialMutation =
    selectedMaterials.length > 0 &&
    (materialAction === 'delete' ||
      (materialAction === 'zero' &&
        selectedMaterials.some((m) => m.currentStock > 0)));

  const hasDieselMutation =
    dieselMath.offsettingDelta !== 0 &&
    !!dieselLedger &&
    dieselMath.restoredBalance >= 0;

  const totalPendingMutations =
    (hasMaterialMutation
      ? materialAction === 'delete'
        ? selectedMaterials.length
        : selectedMaterials.filter((m) => m.currentStock > 0).length
      : 0) +
    (hasDieselMutation ? 1 : 0) +
    selectedEmployees.length +
    selectedMappings.length;

  const totalPreviewAuditRecords =
    linkedMaterialIssues.length +
    linkedMaterialMovements.length +
    selectedDieselIssues.length +
    selectedDieselEntries.length;

  const canExecute =
    !executing &&
    totalPendingMutations > 0 &&
    dieselMath.isValid &&
    acknowledgedPreview &&
    confirmPhrase.trim().toUpperCase() === 'CLEAN TEST DATA';

  const handleExecuteCleanup = async () => {
    if (!canExecute) return;
    setExecuting(true);
    const logs: string[] = [];

    try {
      // 1. Clean selected test material (default: M123 – CHALK) while preserving immutable history
      if (hasMaterialMutation) {
        for (const mat of selectedMaterials) {
          if (materialAction === 'delete') {
            await deleteMaterial(mat.id);
            logs.push(
              `Deleted test material ${mat.materialCode} – ${mat.description} (${mat.id}, previous stock: ${formatQty(mat.currentStock)} ${mat.uom}).`
            );
          } else if (materialAction === 'zero' && mat.currentStock > 0) {
            const nextStock = await adjustMaterialStock(
              {
                materialId: mat.id,
                movementType: 'adjustment',
                quantityDelta: -mat.currentStock,
                transactionDate: todayISO(),
                remarks: `Test data cleanup: zeroed ${mat.materialCode} prior to production import`,
              },
              user
            );
            logs.push(
              `Zeroed ${mat.materialCode} – ${mat.description} (${mat.id}) stock from ${formatQty(mat.currentStock)} to ${formatQty(nextStock)} ${mat.uom}.`
            );
          }
        }
      }

      // 2. Restore Diesel Balance via verified atomic adjustment transaction (never deletes historical diesel entries)
      if (hasDieselMutation) {
        const issueSummary = selectedDieselIssues
          .map(
            (d) =>
              `${d.id} (${d.equipmentNumber}/${d.vehicleNumber} ${formatQty(d.quantity)} L)`
          )
          .slice(0, 4)
          .join(', ');
        const entrySummary = selectedDieselEntries
          .map((e) => `${e.id} (${formatQty(e.quantity)} L)`)
          .slice(0, 4)
          .join(', ');

        const targetLedgerOwner = dieselLedger?.ownerUid || user.uid;
        const result = await recordDieselStockEntry(
          {
            txId: generateId('dse'),
            transactionDate: todayISO(),
            entryType: 'adjustment',
            quantity: dieselMath.offsettingDelta,
            supplierOrRef: 'CLEANUP-HIRED001-PB21GK8080',
            remarks: `Master Admin diesel restoration (${dieselMath.offsettingDelta >= 0 ? '+' : ''}${dieselMath.offsettingDelta} L) for issues [${issueSummary || 'none'}] & ledger entries [${entrySummary || 'none'}].`,
          },
          user,
          targetLedgerOwner
        );
        logs.push(
          `Recorded atomic dieselLedger/${targetLedgerOwner} adjustment (${dieselMath.offsettingDelta >= 0 ? '+' : ''}${formatQty(dieselMath.offsettingDelta)} L). Restored balance: ${formatQty(result.availableBalance)} L.`
        );
      }

      // 3. Delete only explicitly approved test Employee records
      for (const emp of selectedEmployees) {
        await deleteEmployee(emp);
        logs.push(
          `Deleted explicitly approved test employee ${emp.employeeCode} (${emp.id} · ${emp.employeeName}).`
        );
      }

      // 4. Delete only explicitly approved test Equipment-Vehicle records
      for (const map of selectedMappings) {
        await deleteEquipmentVehicleMapping(map);
        logs.push(
          `Deleted explicitly approved test equipment-vehicle ${map.equipmentNumber} / ${map.vehicleNumber} (${map.id}).`
        );
      }

      setExecutionLog(logs);
      setSelectedEmployeeIds(new Set());
      setSelectedMappingIds(new Set());
      setAcknowledgedPreview(false);
      setConfirmPhrase('');
      onNotify({
        type: 'success',
        text: `Test data cleanup completed (${logs.length} approved operation${logs.length === 1 ? '' : 's'}). Immutable issue history preserved.`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Test data cleanup failed.',
      });
    } finally {
      setExecuting(false);
    }
  };

  if (!isMasterAdminRole(role)) {
    return null;
  }

  return (
    <section className="bg-white border border-amber-200 rounded-xl p-5 sm:p-6 space-y-5">
      <div className="flex flex-wrap items-start justify-between gap-3 border-b border-amber-100 pb-4">
        <div className="flex items-start gap-3">
          <ShieldCheck className="w-5 h-5 text-amber-700 shrink-0 mt-0.5" />
          <div>
            <div className="flex flex-wrap items-center gap-2">
              <h3 className="text-base font-semibold text-slate-900">
                4. Master Admin Test Data Cleanup (Preview First)
              </h3>
              <span className="inline-flex items-center gap-1 rounded-md bg-amber-100 px-2 py-0.5 text-[11px] font-semibold text-amber-900">
                <Lock className="w-3 h-3" />
                Master Admin Only
              </span>
            </div>
            <p className="text-xs text-slate-600 mt-0.5">
              Targets test material{' '}
              <code className="bg-slate-100 px-1 rounded">M123 – CHALK</code>{' '}
              and test diesel issue{' '}
              <code className="bg-slate-100 px-1 rounded">
                HIRED001 – PB21GK8080 (20.01 L)
              </code>
              . Excludes <code className="bg-slate-100 px-1 rounded">TEST001</code>{' '}
              and all genuine inventory records unless explicitly selected, and
              preserves immutable audit logs.
            </p>
          </div>
        </div>
      </div>

      {/* Section A: M123 – CHALK Material & Linked Issue/Movement History */}
      <div className="rounded-lg border border-slate-200 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <Package className="w-4 h-4 text-blue-700" />
            <h4 className="text-sm font-semibold text-slate-900">
              A. Test Material (M123 – CHALK) &amp; Linked Material Issue Records
            </h4>
          </div>
          {selectedMaterials.length > 0 && (
            <select
              value={materialAction}
              onChange={(e) =>
                setMaterialAction(e.target.value as TestMaterialAction)
              }
              className="min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800"
            >
              <option value="delete">
                Delete selected test material master (Recommended)
              </option>
              <option value="zero">Zero stock only via adjustment</option>
              <option value="skip">Leave material master untouched</option>
            </select>
          )}
        </div>

        {selectedMaterials.length === 0 &&
        linkedMaterialIssues.length === 0 &&
        linkedMaterialMovements.length === 0 ? (
          <p className="text-xs text-slate-500">
            No <code className="bg-slate-100 px-1 rounded">M123 – CHALK</code>{' '}
            material or linked material issue records are currently selected.
          </p>
        ) : (
          <div className="overflow-x-auto border border-slate-200 rounded-lg">
            <table className="w-full text-left text-xs border-collapse">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-slate-600">
                  <th className="py-2 px-3">Record ID</th>
                  <th className="py-2 px-3">Collection / Type</th>
                  <th className="py-2 px-3">Date</th>
                  <th className="py-2 px-3 text-right">Quantity</th>
                  <th className="py-2 px-3">Disposition</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {selectedMaterials.map((m) => (
                  <tr key={m.id} className="bg-amber-50/40">
                    <td className="py-2 px-3 font-mono text-slate-900">{m.id}</td>
                    <td className="py-2 px-3">
                      Material Master ({m.materialCode} – {m.description})
                    </td>
                    <td className="py-2 px-3 text-slate-500">—</td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums">
                      Open: {formatQty(m.openingStock)} / Bal:{' '}
                      {formatQty(m.currentStock)} {m.uom}
                    </td>
                    <td className="py-2 px-3 font-semibold text-amber-800">
                      {materialAction === 'delete'
                        ? 'DELETE Master Doc'
                        : materialAction === 'zero'
                          ? m.currentStock > 0
                            ? `ADJUST to 0 ${m.uom}`
                            : 'Already 0 (No change)'
                          : 'SKIP (Untouched)'}
                    </td>
                  </tr>
                ))}
                {linkedMaterialIssues.map((iss) => (
                  <tr key={iss.id}>
                    <td className="py-2 px-3 font-mono text-slate-700">
                      {iss.id}
                    </td>
                    <td className="py-2 px-3">
                      Material Issue ({iss.materialCode} · Emp{' '}
                      {iss.employeeCode} – {iss.employeeName})
                    </td>
                    <td className="py-2 px-3 font-mono">
                      {iss.transactionDate}
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums text-red-700">
                      -{formatQty(iss.quantity)} {iss.uom}
                    </td>
                    <td className="py-2 px-3 text-emerald-700 font-medium">
                      PRESERVED (Immutable Audit Log)
                    </td>
                  </tr>
                ))}
                {linkedMaterialMovements.map((mv) => (
                  <tr key={mv.id}>
                    <td className="py-2 px-3 font-mono text-slate-700">
                      {mv.id}
                    </td>
                    <td className="py-2 px-3">
                      Stock Movement ({mv.materialCode} · {mv.movementType})
                    </td>
                    <td className="py-2 px-3 font-mono">
                      {mv.transactionDate}
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums">
                      {mv.quantityDelta >= 0 ? '+' : ''}
                      {formatQty(mv.quantityDelta)} {mv.uom}
                    </td>
                    <td className="py-2 px-3 text-emerald-700 font-medium">
                      PRESERVED (Immutable Audit Log)
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}

        {/* Explicit opt-in only for any other material (keeps TEST001 & genuine inventory protected) */}
        <div className="pt-1">
          <button
            type="button"
            onClick={() => setShowOtherMaterials((s) => !s)}
            className="text-xs font-semibold text-blue-700 hover:underline"
          >
            {showOtherMaterials
              ? 'Hide Other Materials List'
              : `Review Other Materials (${otherMaterials.length} — TEST001 & genuine inventory excluded unless checked)`}
          </button>

          {showOtherMaterials && (
            <div className="mt-2 max-h-48 overflow-auto border border-slate-200 rounded-lg">
              <table className="w-full text-left text-xs border-collapse">
                <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 text-slate-600">
                  <tr>
                    <th className="py-1.5 px-2.5 w-10">Select</th>
                    <th className="py-1.5 px-2.5">Record ID</th>
                    <th className="py-1.5 px-2.5">Material</th>
                    <th className="py-1.5 px-2.5 text-right">Current Stock</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {otherMaterials.map((m) => (
                    <tr key={m.id}>
                      <td className="py-1.5 px-2.5">
                        <input
                          type="checkbox"
                          checked={selectedMaterialIds.has(m.id)}
                          onChange={() =>
                            toggleId(setSelectedMaterialIds, m.id)
                          }
                        />
                      </td>
                      <td className="py-1.5 px-2.5 font-mono">{m.id}</td>
                      <td className="py-1.5 px-2.5">
                        {m.materialCode} – {m.description}
                      </td>
                      <td className="py-1.5 px-2.5 text-right font-mono tabular-nums">
                        {formatQty(m.currentStock)} {m.uom}
                      </td>
                    </tr>
                  ))}
                  {otherMaterials.length === 0 && (
                    <tr>
                      <td
                        colSpan={4}
                        className="py-3 px-3 text-center text-slate-500"
                      >
                        No other materials found.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>

      {/* Section B: HIRED001 – PB21GK8080 (20.01 L) & Linked Diesel Ledger Entries */}
      <div className="rounded-lg border border-slate-200 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <Fuel className="w-4 h-4 text-blue-700" />
            <h4 className="text-sm font-semibold text-slate-900">
              B. Test Diesel Issue (HIRED001 – PB21GK8080 · 20.01 L) &amp;
              Linked Diesel Ledger
            </h4>
          </div>
          <span className="text-xs text-slate-600 tabular-nums">
            <code className="bg-slate-100 px-1 rounded">
              dieselLedger/{dieselLedger?.ownerUid || dieselLedger?.id || user.uid}
            </code>{' '}
            Balance:{' '}
            <strong className="text-slate-900">
              {formatQty(dieselMath.currentBalance)} L
            </strong>
          </span>
        </div>

        <p className="text-xs text-slate-500">
          Historical diesel issues and stock entries are immutable and will not
          be deleted. Check only the test diesel issue(s) and any test diesel
          stock entries (if created during testing); an atomic{' '}
          <code className="bg-slate-100 px-1 rounded">adjustment</code>{' '}
          transaction will restore{' '}
          <code className="bg-slate-100 px-1 rounded">
            dieselLedger/{dieselLedger?.ownerUid || dieselLedger?.id || user.uid}
          </code>.
        </p>

        {dieselLedger && (
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 text-xs bg-slate-50 border border-slate-200 rounded-lg p-3 tabular-nums">
            <div>
              <span className="text-slate-500 block">Opening Stock</span>
              <strong className="text-slate-900">
                {formatQty(dieselLedger.openingStock)} L
              </strong>
            </div>
            <div>
              <span className="text-slate-500 block">Total Added</span>
              <strong className="text-slate-900">
                {formatQty(dieselLedger.totalAdded)} L
              </strong>
            </div>
            <div>
              <span className="text-slate-500 block">Total Issued</span>
              <strong className="text-slate-900">
                {formatQty(dieselLedger.totalIssued)} L
              </strong>
            </div>
            <div>
              <span className="text-slate-500 block">Available Balance</span>
              <strong className="text-blue-700">
                {formatQty(dieselLedger.availableBalance)} L
              </strong>
            </div>
          </div>
        )}

        {sortedDieselIssues.length === 0 && sortedDieselEntries.length === 0 ? (
          <p className="text-xs text-slate-500">
            No diesel records found in Firestore.
          </p>
        ) : (
          <div className="max-h-64 overflow-auto border border-slate-200 rounded-lg">
            <table className="w-full text-left text-xs border-collapse">
              <thead className="sticky top-0 bg-slate-50 border-b border-slate-200 text-slate-600">
                <tr>
                  <th className="py-2 px-3 w-10">Test?</th>
                  <th className="py-2 px-3">Record ID</th>
                  <th className="py-2 px-3">Collection / Type &amp; Details</th>
                  <th className="py-2 px-3">Date</th>
                  <th className="py-2 px-3 text-right">Quantity</th>
                  <th className="py-2 px-3">Audit Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {sortedDieselIssues.map((d) => {
                  const checked = selectedDieselIssueIds.has(d.id);
                  const isTarget = isTargetTestDieselIssue(d);
                  return (
                    <tr
                      key={d.id}
                      className={
                        checked
                          ? 'bg-amber-50/60'
                          : isTarget
                            ? 'bg-amber-50/25'
                            : undefined
                      }
                    >
                      <td className="py-2 px-3">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() =>
                            toggleId(setSelectedDieselIssueIds, d.id)
                          }
                        />
                      </td>
                      <td className="py-2 px-3 font-mono text-slate-800">
                        {d.id}
                      </td>
                      <td className="py-2 px-3">
                        <span className="font-medium text-slate-900">
                          Diesel Issue · {d.equipmentNumber} – {d.vehicleNumber}
                        </span>
                        {isTarget && (
                          <span className="ml-2 inline-block rounded bg-amber-100 px-1.5 py-0.5 text-[10px] font-semibold text-amber-900">
                            Matched Test Issue
                          </span>
                        )}
                        {d.remarks && (
                          <span className="block text-[11px] text-slate-500">
                            {d.remarks}
                          </span>
                        )}
                      </td>
                      <td className="py-2 px-3 font-mono">
                        {d.transactionDate}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-red-700">
                        -{formatQty(d.quantity)} L
                      </td>
                      <td className="py-2 px-3 text-emerald-700 font-medium">
                        PRESERVED (Immutable)
                      </td>
                    </tr>
                  );
                })}
                {sortedDieselEntries.map((e) => {
                  const checked = selectedDieselEntryIds.has(e.id);
                  const sameDateAsTarget = targetDieselIssueDates.has(
                    e.transactionDate
                  );
                  return (
                    <tr
                      key={e.id}
                      className={checked ? 'bg-amber-50/60' : undefined}
                    >
                      <td className="py-2 px-3">
                        <input
                          type="checkbox"
                          checked={checked}
                          onChange={() =>
                            toggleId(setSelectedDieselEntryIds, e.id)
                          }
                        />
                      </td>
                      <td className="py-2 px-3 font-mono text-slate-800">
                        {e.id}
                      </td>
                      <td className="py-2 px-3">
                        <span>
                          Diesel Ledger Entry ({e.entryType}) ·{' '}
                          {e.supplierOrRef || e.remarks || '—'}
                        </span>
                        {sameDateAsTarget && (
                          <span className="ml-2 inline-block rounded bg-slate-100 px-1.5 py-0.5 text-[10px] font-medium text-slate-700">
                            Same date as selected issue
                          </span>
                        )}
                      </td>
                      <td className="py-2 px-3 font-mono">
                        {e.transactionDate}
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums text-emerald-700">
                        {e.quantity >= 0 ? '+' : ''}
                        {formatQty(e.quantity)} L
                      </td>
                      <td className="py-2 px-3 text-emerald-700 font-medium">
                        PRESERVED (Immutable)
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}

        <div className="rounded-lg bg-slate-50 border border-slate-200 p-3 flex flex-wrap items-center justify-between gap-3 text-xs tabular-nums">
          <div className="space-y-0.5 text-slate-700">
            <p>
              Selected Test Stock Added:{' '}
              <strong>+{formatQty(dieselMath.testAdded)} L</strong> · Selected
              Test Diesel Issued:{' '}
              <strong>-{formatQty(dieselMath.testIssued)} L</strong>
            </p>
            <p>
              Verified Restoration Adjustment Transaction:{' '}
              <strong
                className={
                  dieselMath.offsettingDelta === 0
                    ? 'text-slate-600'
                    : 'text-blue-700'
                }
              >
                {dieselMath.offsettingDelta >= 0 ? '+' : ''}
                {formatQty(dieselMath.offsettingDelta)} L
              </strong>
            </p>
          </div>
          <div className="text-right">
            <p className="text-slate-500">Projected Restored Balance</p>
            <p
              className={`text-sm font-bold ${
                dieselMath.restoredBalance < 0
                  ? 'text-red-700'
                  : 'text-emerald-700'
              }`}
            >
              {formatQty(dieselMath.restoredBalance)} L
            </p>
          </div>
        </div>

        {!dieselMath.isValid && (
          <p className="text-xs text-red-700 font-medium">
            Selected diesel records would result in a negative diesel balance (
            {formatQty(dieselMath.restoredBalance)} L). Adjust your selection
            above.
          </p>
        )}
      </div>

      {/* Section C: Employee & Equipment-Vehicle Masters (Protected Unless Checked) */}
      <div className="rounded-lg border border-slate-200 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <Users className="w-4 h-4 text-slate-700" />
            <Truck className="w-4 h-4 text-slate-700" />
            <h4 className="text-sm font-semibold text-slate-900">
              C. Employee &amp; Equipment-Vehicle Masters (Protected Unless
              Explicitly Checked)
            </h4>
          </div>
          <button
            type="button"
            onClick={() => setShowMasterReview((s) => !s)}
            className="text-xs font-semibold text-blue-700 hover:underline"
          >
            {showMasterReview
              ? 'Hide Master Review'
              : `Review Masters (${employees.length} Emp / ${mappings.length} Equip)`}
          </button>
        </div>

        {showMasterReview && (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-3">
            <div className="border border-slate-200 rounded-lg max-h-48 overflow-auto">
              <table className="w-full text-left text-xs border-collapse">
                <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                  <tr>
                    <th className="py-1.5 px-2.5 w-8">Del</th>
                    <th className="py-1.5 px-2.5">ID</th>
                    <th className="py-1.5 px-2.5">Employee</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {employees.map((emp) => (
                    <tr key={emp.id}>
                      <td className="py-1.5 px-2.5">
                        <input
                          type="checkbox"
                          checked={selectedEmployeeIds.has(emp.id)}
                          onChange={() =>
                            toggleId(setSelectedEmployeeIds, emp.id)
                          }
                        />
                      </td>
                      <td className="py-1.5 px-2.5 font-mono">{emp.id}</td>
                      <td className="py-1.5 px-2.5">
                        {emp.employeeCode} · {emp.employeeName}
                      </td>
                    </tr>
                  ))}
                  {employees.length === 0 && (
                    <tr>
                      <td
                        colSpan={3}
                        className="py-3 px-3 text-slate-500 text-center"
                      >
                        No employees
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>

            <div className="border border-slate-200 rounded-lg max-h-48 overflow-auto">
              <table className="w-full text-left text-xs border-collapse">
                <thead className="bg-slate-50 border-b border-slate-200 text-slate-600 sticky top-0">
                  <tr>
                    <th className="py-1.5 px-2.5 w-8">Del</th>
                    <th className="py-1.5 px-2.5">ID</th>
                    <th className="py-1.5 px-2.5">Equipment / Vehicle</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {mappings.map((map) => (
                    <tr key={map.id}>
                      <td className="py-1.5 px-2.5">
                        <input
                          type="checkbox"
                          checked={selectedMappingIds.has(map.id)}
                          onChange={() =>
                            toggleId(setSelectedMappingIds, map.id)
                          }
                        />
                      </td>
                      <td className="py-1.5 px-2.5 font-mono">{map.id}</td>
                      <td className="py-1.5 px-2.5">
                        {map.equipmentNumber} · {map.vehicleNumber}
                      </td>
                    </tr>
                  ))}
                  {mappings.length === 0 && (
                    <tr>
                      <td
                        colSpan={3}
                        className="py-3 px-3 text-slate-500 text-center"
                      >
                        No equipment-vehicle mappings
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>

      {/* Section D: Consolidated Preview of ALL Affected Records & Immutable Audit Logs */}
      <div className="rounded-lg border border-slate-300 bg-slate-50 p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div className="flex items-center gap-2">
            <Database className="w-4 h-4 text-slate-800" />
            <h4 className="text-sm font-semibold text-slate-900">
              D. Complete Affected Records Preview ({totalPendingMutations}{' '}
              Planned Write{totalPendingMutations === 1 ? '' : 's'} ·{' '}
              {totalPreviewAuditRecords} Preserved Audit Record
              {totalPreviewAuditRecords === 1 ? '' : 's'})
            </h4>
          </div>
        </div>

        {totalPendingMutations === 0 && totalPreviewAuditRecords === 0 ? (
          <p className="text-xs text-slate-600">
            No cleanup operations or linked records currently selected. Genuine
            inventory, TEST001, employees, and equipment records remain untouched.
          </p>
        ) : (
          <div className="overflow-x-auto bg-white border border-slate-200 rounded-lg">
            <table className="w-full text-left text-xs border-collapse">
              <thead>
                <tr className="bg-slate-100 border-b border-slate-200 text-slate-700">
                  <th className="py-2 px-3">Record ID</th>
                  <th className="py-2 px-3">Type</th>
                  <th className="py-2 px-3 text-right">
                    Quantity / Balance Impact
                  </th>
                  <th className="py-2 px-3">Action / Disposition</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {hasMaterialMutation &&
                  selectedMaterials.map((m) => (
                    <tr key={`preview-mat-${m.id}`} className="bg-red-50/30">
                      <td className="py-2 px-3 font-mono">{m.id}</td>
                      <td className="py-2 px-3">
                        Material Master ({m.materialCode} – {m.description})
                      </td>
                      <td className="py-2 px-3 text-right font-mono tabular-nums">
                        {formatQty(m.currentStock)} {m.uom} →{' '}
                        {materialAction === 'delete'
                          ? 'Removed'
                          : `0 ${m.uom}`}
                      </td>
                      <td className="py-2 px-3 font-semibold text-red-700">
                        {materialAction === 'delete'
                          ? 'DELETE MASTER DOC'
                          : 'ADJUST STOCK TO 0'}
                      </td>
                    </tr>
                  ))}

                {hasDieselMutation && (
                  <tr className="bg-blue-50/40">
                    <td className="py-2 px-3 font-mono">
                      dieselLedger/{dieselLedger?.ownerUid || user.uid} + new dieselStockEntries/dse_*
                    </td>
                    <td className="py-2 px-3">
                      Diesel Ledger Balance Restoration (entryType: adjustment)
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums">
                      {formatQty(dieselMath.currentBalance)} L →{' '}
                      {formatQty(dieselMath.restoredBalance)} L (
                      {dieselMath.offsettingDelta >= 0 ? '+' : ''}
                      {formatQty(dieselMath.offsettingDelta)} L)
                    </td>
                    <td className="py-2 px-3 font-semibold text-blue-700">
                      VERIFIED ADJUSTMENT TX
                    </td>
                  </tr>
                )}

                {selectedEmployees.map((emp) => (
                  <tr key={`preview-emp-${emp.id}`} className="bg-red-50/30">
                    <td className="py-2 px-3 font-mono">{emp.id}</td>
                    <td className="py-2 px-3">
                      Employee Master ({emp.employeeCode} · {emp.employeeName})
                    </td>
                    <td className="py-2 px-3 text-right font-mono">
                      1 master doc
                    </td>
                    <td className="py-2 px-3 font-semibold text-red-700">
                      DELETE (Approved)
                    </td>
                  </tr>
                ))}

                {selectedMappings.map((map) => (
                  <tr key={`preview-map-${map.id}`} className="bg-red-50/30">
                    <td className="py-2 px-3 font-mono">{map.id}</td>
                    <td className="py-2 px-3">
                      Equipment-Vehicle ({map.equipmentNumber} /{' '}
                      {map.vehicleNumber})
                    </td>
                    <td className="py-2 px-3 text-right font-mono">
                      1 mapping doc
                    </td>
                    <td className="py-2 px-3 font-semibold text-red-700">
                      DELETE (Approved)
                    </td>
                  </tr>
                ))}

                {/* Linked Immutable Audit Records in Scope (Preserved Untouched) */}
                {linkedMaterialIssues.map((iss) => (
                  <tr key={`preview-iss-${iss.id}`}>
                    <td className="py-2 px-3 font-mono text-slate-700">
                      {iss.id}
                    </td>
                    <td className="py-2 px-3">
                      Material Issue ({iss.materialCode} · {iss.employeeCode} ·{' '}
                      {iss.transactionDate})
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums">
                      -{formatQty(iss.quantity)} {iss.uom}
                    </td>
                    <td className="py-2 px-3 font-medium text-emerald-700">
                      PRESERVED (Immutable History)
                    </td>
                  </tr>
                ))}

                {linkedMaterialMovements.map((mv) => (
                  <tr key={`preview-mv-${mv.id}`}>
                    <td className="py-2 px-3 font-mono text-slate-700">
                      {mv.id}
                    </td>
                    <td className="py-2 px-3">
                      Stock Movement ({mv.materialCode} · {mv.movementType} ·{' '}
                      {mv.transactionDate})
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums">
                      {mv.quantityDelta >= 0 ? '+' : ''}
                      {formatQty(mv.quantityDelta)} {mv.uom}
                    </td>
                    <td className="py-2 px-3 font-medium text-emerald-700">
                      PRESERVED (Immutable History)
                    </td>
                  </tr>
                ))}

                {selectedDieselIssues.map((d) => (
                  <tr key={`preview-diss-${d.id}`}>
                    <td className="py-2 px-3 font-mono text-slate-700">
                      {d.id}
                    </td>
                    <td className="py-2 px-3">
                      Diesel Issue ({d.equipmentNumber} – {d.vehicleNumber} ·{' '}
                      {d.transactionDate})
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums">
                      -{formatQty(d.quantity)} L
                    </td>
                    <td className="py-2 px-3 font-medium text-emerald-700">
                      PRESERVED (Immutable History)
                    </td>
                  </tr>
                ))}

                {selectedDieselEntries.map((e) => (
                  <tr key={`preview-dse-${e.id}`}>
                    <td className="py-2 px-3 font-mono text-slate-700">
                      {e.id}
                    </td>
                    <td className="py-2 px-3">
                      Diesel Ledger Entry ({e.entryType} ·{' '}
                      {e.supplierOrRef || e.transactionDate})
                    </td>
                    <td className="py-2 px-3 text-right font-mono tabular-nums">
                      {e.quantity >= 0 ? '+' : ''}
                      {formatQty(e.quantity)} L
                    </td>
                    <td className="py-2 px-3 font-medium text-emerald-700">
                      PRESERVED (Immutable History)
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}

        {/* Final Explicit Confirmation Gate */}
        <div className="pt-2 space-y-3 border-t border-slate-200">
          <label className="flex items-start gap-2.5 text-xs text-slate-800 cursor-pointer">
            <input
              type="checkbox"
              checked={acknowledgedPreview}
              onChange={(e) => setAcknowledgedPreview(e.target.checked)}
              className="mt-0.5 rounded border-slate-300"
            />
            <span>
              I have verified every record ID, type, and quantity in the preview
              above, and confirm that genuine inventory (including TEST001),
              employee/equipment masters unless checked, and immutable audit
              history will be preserved.
            </span>
          </label>

          <div className="flex flex-wrap items-center gap-3">
            <input
              type="text"
              value={confirmPhrase}
              onChange={(e) => setConfirmPhrase(e.target.value)}
              placeholder='Type "CLEAN TEST DATA" to confirm'
              className="min-h-[40px] w-64 rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-xs font-mono text-slate-900"
            />
            <button
              type="button"
              disabled={!canExecute}
              onClick={handleExecuteCleanup}
              className="min-h-[40px] inline-flex items-center gap-2 rounded-lg bg-red-700 hover:bg-red-800 disabled:bg-slate-300 px-4 py-2 text-xs font-semibold text-white transition-colors"
            >
              <Trash2 className="w-4 h-4" />
              <span>
                {executing
                  ? 'Cleaning Test Data...'
                  : 'Execute Approved Cleanup'}
              </span>
            </button>
          </div>
        </div>
      </div>

      {executionLog.length > 0 && (
        <div className="rounded-lg border border-emerald-200 bg-emerald-50 p-4 space-y-1.5 text-xs text-emerald-900">
          <div className="flex items-center gap-1.5 font-semibold">
            <CheckCircle2 className="w-4 h-4 text-emerald-700" />
            <span>Cleanup Execution Log</span>
          </div>
          <ul className="list-disc list-inside space-y-0.5">
            {executionLog.map((entry, idx) => (
              <li key={idx}>{entry}</li>
            ))}
          </ul>
        </div>
      )}
    </section>
  );
};
