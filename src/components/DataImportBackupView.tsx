import React, { useState } from 'react';
import type { User } from 'firebase/auth';
import {
  DatabaseBackup,
  Download,
  ShieldAlert,
  Upload,
} from 'lucide-react';
import { todayISO } from '../lib/dateFilter';
import type { ImportModule } from '../lib/universalImporter';
import {
  restoreBackupBundle,
  stripTimestamps,
  type BackupBundle,
} from '../services/inventoryService';
import {
  formatRoleLabel,
  isAdminOrAboveRole,
  isMasterAdminRole,
  isOperatorOrAboveRole,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type Employee,
  type EquipmentVehicleMapping,
  type Material,
  type MaterialIssue,
  type SharedImportTemplate,
  type StockMovement,
  type UserProfile,
  type UserRole,
} from '../types/inventory';
import { OwnershipMigrationPanel } from './OwnershipMigrationPanel';
import { TestDataCleanupPanel } from './TestDataCleanupPanel';
import { UniversalImportWizard } from './UniversalImportWizard';

interface DataImportBackupViewProps {
  materials: Material[];
  employees: Employee[];
  mappings: EquipmentVehicleMapping[];
  materialIssues: MaterialIssue[];
  stockMovements: StockMovement[];
  dieselLedger: DieselLedger | null;
  dieselLedgers?: DieselLedger[];
  dieselStockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  usersList?: UserProfile[];
  sharedTemplates?: SharedImportTemplate[];
  user: User;
  role: UserRole;
  initialModule?: ImportModule;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const DataImportBackupView: React.FC<DataImportBackupViewProps> = ({
  materials,
  employees,
  mappings,
  materialIssues,
  stockMovements,
  dieselLedger,
  dieselLedgers = [],
  dieselStockEntries,
  dieselIssues,
  usersList = [],
  sharedTemplates = [],
  user,
  role,
  initialModule = 'material_master',
  onNotify,
}) => {
  const isAdmin = isAdminOrAboveRole(role);
  const canImport = isOperatorOrAboveRole(role);
  const isMasterAdmin = isMasterAdminRole(role);
  const [restoringBackup, setRestoringBackup] = useState(false);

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
    onNotify({ type: 'success', text: 'Operational JSON backup downloaded.' });
  };

  const handleRestoreBackup = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file || !isAdmin || restoringBackup) return;
    setRestoringBackup(true);
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as BackupBundle;
      if (
        !parsed ||
        typeof parsed !== 'object' ||
        !Array.isArray(parsed.materials)
      ) {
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
        text:
          err instanceof Error ? err.message : 'Failed to restore JSON backup.',
      });
    } finally {
      setRestoringBackup(false);
      e.target.value = '';
    }
  };

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-xl font-bold text-slate-900">
          Data Upload &amp; Backup
        </h2>
        <p className="text-sm text-slate-500 mt-0.5">
          Universal Dynamic Excel/CSV Importer (Materials, Stock, Diesel, Employees, Equipment) · Operational Backup
        </p>
      </div>

      {!canImport && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900 flex items-start gap-2.5">
          <ShieldAlert className="w-5 h-5 shrink-0 text-amber-700 mt-0.5" />
          <span>
            You are signed in with <strong>{formatRoleLabel(role)}</strong>{' '}
            access. Bulk Excel/CSV imports require{' '}
            <strong>Store Operator</strong> or{' '}
            <strong>Administrator</strong> permissions.
          </span>
        </div>
      )}

      {canImport && !isAdmin && (
        <div className="rounded-xl border border-blue-200 bg-blue-50/70 p-3.5 text-xs text-blue-900 flex items-start gap-2.5">
          <ShieldAlert className="w-4 h-4 shrink-0 text-blue-700 mt-0.5" />
          <span>
            <strong>Store Operator Access:</strong> You can upload Material Master, Material Stock, Diesel (with saved custom templates), Employees, and Equipment–Vehicle files after preview confirmation, and download operational JSON backups. Master JSON Restore and Data Cleanup require Administrator / Master Admin privileges.
          </span>
        </div>
      )}

      {/* Section 1: Universal Dynamic Excel / CSV Importer */}
      <UniversalImportWizard
        materials={materials}
        employees={employees}
        mappings={mappings}
        dieselLedger={dieselLedger}
        sharedTemplates={sharedTemplates}
        user={user}
        canImport={canImport}
        isAdmin={isAdmin}
        isMasterAdmin={isMasterAdmin}
        initialModule={initialModule}
        onNotify={onNotify}
      />

      {/* Section 2: JSON Backup & Restore */}
      <section className="bg-white border border-slate-200 rounded-xl p-5 sm:p-6 space-y-4">
        <div className="flex items-start gap-3 border-b border-slate-100 pb-4">
          <DatabaseBackup className="w-5 h-5 text-blue-700 shrink-0 mt-0.5" />
          <div>
            <h3 className="text-base font-semibold text-slate-900">
              2. Full JSON Backup &amp; Restore
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Export a complete JSON archive of masters, stocks, and
              transactions, or restore master records from a backup file.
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
              <span>
                {restoringBackup
                  ? 'Restoring...'
                  : 'Restore Masters from JSON'}
              </span>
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

      {isMasterAdmin && (
        <OwnershipMigrationPanel
          users={usersList}
          employees={employees}
          materials={materials}
          mappings={mappings}
          materialIssues={materialIssues}
          stockMovements={stockMovements}
          dieselStockEntries={dieselStockEntries}
          dieselIssues={dieselIssues}
          dieselLedgers={dieselLedgers}
          role={role}
          onNotify={onNotify}
        />
      )}

      {isMasterAdmin && (
        <TestDataCleanupPanel
          materials={materials}
          stockMovements={stockMovements}
          materialIssues={materialIssues}
          dieselLedger={dieselLedger}
          dieselStockEntries={dieselStockEntries}
          dieselIssues={dieselIssues}
          employees={employees}
          mappings={mappings}
          user={user}
          role={role}
          onNotify={onNotify}
        />
      )}
    </div>
  );
};
