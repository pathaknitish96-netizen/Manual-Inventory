import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import { onAuthStateChanged, signOut, type User } from 'firebase/auth';
import {
  collection,
  doc,
  limit,
  onSnapshot,
  query,
  where,
} from 'firebase/firestore';
import {
  AlertCircle,
  BarChart3,
  CheckCircle2,
  ClipboardList,
  DatabaseBackup,
  Fuel,
  LayoutDashboard,
  LogOut,
  Menu,
  Package,
  Shield,
  Truck,
  Users,
  X,
} from 'lucide-react';
import { AuthGate } from './components/AuthGate';
import { DashboardView } from './components/DashboardView';
import { DataImportBackupView } from './components/DataImportBackupView';
import { DieselManagementView } from './components/DieselManagementView';
import { EmployeeMaster } from './components/EmployeeMaster';
import { EquipmentVehicleMaster } from './components/EquipmentVehicleMaster';
import { ErrorBoundary } from './components/ErrorBoundary';
import { MaterialIssueView } from './components/MaterialIssueView';
import { MaterialMaster } from './components/MaterialMaster';
import { OfflineIndicator } from './components/OfflineIndicator';
import { PWAInstallButton } from './components/PWAInstallButton';
import { ReportsView } from './components/ReportsView';
import { UserManagement } from './components/UserManagement';
import {
  auth,
  BOOTSTRAPPED_ADMIN_EMAIL,
  db,
  handleFirestoreError,
  isFirebaseConfigured,
  OperationType,
  testConnection,
} from './lib/firebase';
import { ensureUserProfile } from './services/inventoryService';
import type { ImportModule } from './lib/universalImporter';
import {
  formatRoleLabel,
  isMasterAdminRole,
  isOperatorOrAboveRole,
  type AppTab,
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
} from './types/inventory';

const NAV_ITEMS: {
  id: AppTab;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
  masterAdminOnly?: boolean;
  operatorOrAboveOnly?: boolean;
}[] = [
  { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
  { id: 'material-issue', label: 'Material Issue', icon: ClipboardList },
  { id: 'diesel', label: 'Diesel Issue', icon: Fuel },
  { id: 'materials', label: 'Material Master', icon: Package },
  { id: 'employees', label: 'Employee Master', icon: Users },
  { id: 'equipment', label: 'Equip & Vehicles', icon: Truck },
  { id: 'reports', label: 'Reports', icon: BarChart3 },
  {
    id: 'import-backup',
    label: 'Upload & Backup',
    icon: DatabaseBackup,
    operatorOrAboveOnly: true,
  },
  { id: 'users', label: 'User Roles', icon: Shield, masterAdminOnly: true },
];

const MOBILE_BOTTOM_TABS: {
  id: AppTab;
  label: string;
  icon: React.ComponentType<{ className?: string }>;
}[] = [
  { id: 'dashboard', label: 'Home', icon: LayoutDashboard },
  { id: 'material-issue', label: 'Issue', icon: ClipboardList },
  { id: 'diesel', label: 'Diesel', icon: Fuel },
  { id: 'materials', label: 'Stock', icon: Package },
  { id: 'reports', label: 'Reports', icon: BarChart3 },
];

function AppShell() {
  const [authReady, setAuthReady] = useState(false);
  const [firebaseOffline, setFirebaseOffline] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [profile, setProfile] = useState<UserProfile | null>(null);
  const [authError, setAuthError] = useState<string | null>(null);
  const lastUidRef = useRef<string | null>(null);

  const [activeTab, setActiveTab] = useState<AppTab>('dashboard');
  const [importModuleHint, setImportModuleHint] =
    useState<ImportModule>('material_master');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [toast, setToast] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  // Live Firestore states
  const [employees, setEmployees] = useState<Employee[]>([]);
  const [materials, setMaterials] = useState<Material[]>([]);
  const [materialIssues, setMaterialIssues] = useState<MaterialIssue[]>([]);
  const [stockMovements, setStockMovements] = useState<StockMovement[]>([]);
  const [mappings, setMappings] = useState<EquipmentVehicleMapping[]>([]);
  const [dieselLedgers, setDieselLedgers] = useState<DieselLedger[]>([]);
  const [dieselStockEntries, setDieselStockEntries] = useState<DieselStockEntry[]>([]);
  const [dieselIssues, setDieselIssues] = useState<DieselIssue[]>([]);
  const [usersList, setUsersList] = useState<UserProfile[]>([]);
  const [sharedTemplates, setSharedTemplates] = useState<SharedImportTemplate[]>([]);

  const clearStoreState = useCallback(() => {
    setEmployees([]);
    setMaterials([]);
    setMaterialIssues([]);
    setStockMovements([]);
    setMappings([]);
    setDieselLedgers([]);
    setDieselStockEntries([]);
    setDieselIssues([]);
    setUsersList([]);
    setSharedTemplates([]);
  }, []);

  const notify = useCallback((msg: { type: 'success' | 'error'; text: string }) => {
    setToast(msg);
  }, []);

  useEffect(() => {
    if (!toast) return;
    const t = setTimeout(() => setToast(null), 5000);
    return () => clearTimeout(t);
  }, [toast]);

  const loadProfile = useCallback(async (currentUser: User) => {
    setAuthError(null);
    try {
      const p = await ensureUserProfile(currentUser);
      // Guard against stale async resolution after account switch or sign-out
      if (lastUidRef.current === currentUser.uid) {
        setProfile(p);
      }
    } catch (err) {
      if (lastUidRef.current === currentUser.uid) {
        setProfile(null);
        setAuthError(
          err instanceof Error ? err.message : 'Unable to load user profile.'
        );
      }
    }
  }, []);

  useEffect(() => {
    testConnection().then((res) => {
      if (res.offline) setFirebaseOffline(true);
    });

    if (!isFirebaseConfigured) {
      setAuthReady(true);
      return;
    }

    const unsub = onAuthStateChanged(auth, async (nextUser) => {
      const prevUid = lastUidRef.current;
      const nextUid = nextUser?.uid || null;
      lastUidRef.current = nextUid;

      // Immediately clear previous user's profile and store data on any account transition
      if (prevUid !== nextUid || !nextUser) {
        setProfile(null);
        clearStoreState();
        setActiveTab('dashboard');
      }

      setUser(nextUser);
      if (nextUser) {
        await loadProfile(nextUser);
      } else {
        setProfile(null);
        clearStoreState();
      }
      setAuthReady(true);
    });
    return unsub;
  }, [loadProfile, clearStoreState]);

  const isVerifiedUser = !!user?.emailVerified;
  const isBootstrappedMasterAdmin =
    isVerifiedUser &&
    user?.email?.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL.toLowerCase();
  const effectiveRole: UserRole = isBootstrappedMasterAdmin
    ? 'master_admin'
    : profile?.role || 'pending';
  const isApprovedStatus =
    !profile?.status || profile.status === 'approved';
  const isMasterAdmin = isMasterAdminRole(effectiveRole);
  const canIssue = isOperatorOrAboveRole(effectiveRole);
  const canReadStore =
    authReady &&
    isVerifiedUser &&
    !!user &&
    !!profile &&
    profile.uid === user.uid &&
    (isBootstrappedMasterAdmin ||
      (profile.active === true &&
        isApprovedStatus &&
        effectiveRole !== 'pending'));

  const allowedOwnersKey = JSON.stringify(profile?.allowedOwnerUids || []);
  const authorizedOwnerUids = useMemo(() => {
    if (!user?.uid || isMasterAdmin) return [];
    if (effectiveRole === 'admin' || effectiveRole === 'viewer') {
      const assigned = Array.isArray(profile?.allowedOwnerUids)
        ? profile.allowedOwnerUids
        : [];
      return Array.from(new Set([user.uid, ...assigned])).slice(0, 10);
    }
    return [user.uid];
  }, [user?.uid, isMasterAdmin, effectiveRole, allowedOwnersKey, profile?.allowedOwnerUids]);

  const dieselLedger = useMemo(() => {
    if (!user?.uid || dieselLedgers.length === 0) return null;
    return (
      dieselLedgers.find((l) => l.id === user.uid || l.ownerUid === user.uid) ||
      (isMasterAdmin ? dieselLedgers.find((l) => l.id === 'main') : null) ||
      dieselLedgers[0] ||
      null
    );
  }, [dieselLedgers, user?.uid, isMasterAdmin]);

  // Live Firestore subscriptions gated strictly on auth readiness, approved active staff profile, and UID scope
  useEffect(() => {
    if (!canReadStore || !user || (!isMasterAdmin && authorizedOwnerUids.length === 0)) {
      clearStoreState();
      return;
    }

    const buildScopedQuery = (colName: string, maxLimit: number) => {
      const colRef = collection(db, colName);
      if (isMasterAdmin) {
        return query(colRef, limit(maxLimit));
      }
      if (authorizedOwnerUids.length === 1) {
        return query(
          colRef,
          where('ownerUid', '==', authorizedOwnerUids[0]),
          limit(maxLimit)
        );
      }
      return query(
        colRef,
        where('ownerUid', 'in', authorizedOwnerUids),
        limit(maxLimit)
      );
    };

    const unsubEmployees = onSnapshot(
      buildScopedQuery('employees', 1000),
      (snap) => {
        setEmployees(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<Employee, 'id'>) }))
        );
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'employees')
    );

    const unsubMaterials = onSnapshot(
      buildScopedQuery('materials', 2000),
      (snap) => {
        setMaterials(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<Material, 'id'>) }))
        );
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'materials')
    );

    const unsubMatIssues = onSnapshot(
      buildScopedQuery('materialIssues', 2000),
      (snap) => {
        setMaterialIssues(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<MaterialIssue, 'id'>) }))
        );
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'materialIssues')
    );

    const unsubMovements = onSnapshot(
      buildScopedQuery('stockMovements', 2000),
      (snap) => {
        setStockMovements(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<StockMovement, 'id'>) }))
        );
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'stockMovements')
    );

    const unsubMappings = onSnapshot(
      buildScopedQuery('equipmentVehicles', 1000),
      (snap) => {
        setMappings(
          snap.docs.map((d) => ({
            id: d.id,
            ...(d.data() as Omit<EquipmentVehicleMapping, 'id'>),
          }))
        );
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'equipmentVehicles')
    );

    let unsubLedger: () => void;
    if (isMasterAdmin) {
      unsubLedger = onSnapshot(
        query(collection(db, 'dieselLedger'), limit(50)),
        (snap) => {
          setDieselLedgers(
            snap.docs.map((d) => ({
              id: d.id,
              ...(d.data() as Omit<DieselLedger, 'id'>),
            }))
          );
        },
        (err) => handleFirestoreError(err, OperationType.LIST, 'dieselLedger')
      );
    } else if (authorizedOwnerUids.length === 1) {
      const targetUid = authorizedOwnerUids[0];
      unsubLedger = onSnapshot(
        doc(db, 'dieselLedger', targetUid),
        (snap) => {
          setDieselLedgers(
            snap.exists()
              ? [{ id: snap.id, ...(snap.data() as Omit<DieselLedger, 'id'>) }]
              : []
          );
        },
        (err) =>
          handleFirestoreError(err, OperationType.GET, `dieselLedger/${targetUid}`)
      );
    } else {
      unsubLedger = onSnapshot(
        query(
          collection(db, 'dieselLedger'),
          where('ownerUid', 'in', authorizedOwnerUids),
          limit(15)
        ),
        (snap) => {
          setDieselLedgers(
            snap.docs.map((d) => ({
              id: d.id,
              ...(d.data() as Omit<DieselLedger, 'id'>),
            }))
          );
        },
        (err) => handleFirestoreError(err, OperationType.LIST, 'dieselLedger')
      );
    }

    const unsubDieselEntries = onSnapshot(
      buildScopedQuery('dieselStockEntries', 1000),
      (snap) => {
        setDieselStockEntries(
          snap.docs.map((d) => ({
            id: d.id,
            ...(d.data() as Omit<DieselStockEntry, 'id'>),
          }))
        );
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'dieselStockEntries')
    );

    const unsubDieselIssues = onSnapshot(
      buildScopedQuery('dieselIssues', 2000),
      (snap) => {
        setDieselIssues(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<DieselIssue, 'id'>) }))
        );
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'dieselIssues')
    );

    return () => {
      unsubEmployees();
      unsubMaterials();
      unsubMatIssues();
      unsubMovements();
      unsubMappings();
      unsubLedger();
      unsubDieselEntries();
      unsubDieselIssues();
    };
  }, [canReadStore, user, isMasterAdmin, authorizedOwnerUids, clearStoreState]);

  // Shared Import Templates subscription (active Operator+ only; Viewer denied in Rules)
  useEffect(() => {
    if (!canReadStore || !canIssue) {
      setSharedTemplates([]);
      return;
    }
    const q = isMasterAdmin
      ? query(collection(db, 'sharedImportTemplates'), limit(100))
      : query(
          collection(db, 'sharedImportTemplates'),
          where('published', '==', true),
          limit(100)
        );
    const unsubTemplates = onSnapshot(
      q,
      (snap) => {
        setSharedTemplates(
          snap.docs.map((d) => ({
            id: d.id,
            ...(d.data() as Omit<SharedImportTemplate, 'id'>),
          }))
        );
      },
      (err) =>
        handleFirestoreError(err, OperationType.LIST, 'sharedImportTemplates')
    );
    return unsubTemplates;
  }, [canReadStore, canIssue, isMasterAdmin]);

  // Master Admin-only Users list subscription
  useEffect(() => {
    if (!canReadStore || !isMasterAdmin) {
      setUsersList([]);
      return;
    }
    const unsubUsers = onSnapshot(
      query(collection(db, 'users'), limit(200)),
      (snap) => {
        setUsersList(snap.docs.map((d) => d.data() as UserProfile));
      },
      (err) => handleFirestoreError(err, OperationType.LIST, 'users')
    );
    return unsubUsers;
  }, [canReadStore, isMasterAdmin]);

  if (!isFirebaseConfigured || !authReady || !user || !profile || !canReadStore) {
    return (
      <>
        <AuthGate
          authReady={authReady}
          firebaseOffline={firebaseOffline}
          userEmail={user?.email || null}
          emailVerified={!!user?.emailVerified}
          profile={profile}
          authError={authError}
          onRetryProfile={() => user && loadProfile(user)}
        />
        <OfflineIndicator />
      </>
    );
  }

  const visibleNav = NAV_ITEMS.filter((item) => {
    if (item.masterAdminOnly && !isMasterAdmin) return false;
    if (item.operatorOrAboveOnly && !canIssue) return false;
    return true;
  });

  const navigate = (tab: AppTab) => {
    if (tab === 'users' && !isMasterAdmin) return;
    if (tab === 'import-backup' && !canIssue) return;
    setActiveTab(tab);
    setMobileMenuOpen(false);
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col md:flex-row">
      {/* Desktop Sidebar */}
      <aside className="hidden md:flex md:w-64 md:flex-col md:fixed md:inset-y-0 bg-white border-r border-slate-200 z-30">
        <div className="h-16 px-5 border-b border-slate-200 flex items-center gap-3">
          <img src={`${import.meta.env.BASE_URL}icon.svg`} alt="Manual Inventory" className="w-8 h-8 rounded-lg shrink-0" />
          <span className="font-display text-base font-bold text-slate-900 whitespace-nowrap truncate">
            Manual Inventory
          </span>
        </div>

        <nav className="flex-1 px-3 py-4 space-y-1 overflow-y-auto">
          {visibleNav.map((item) => {
            const Icon = item.icon;
            const active = activeTab === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => navigate(item.id)}
                className={`w-full min-h-[42px] flex items-center gap-3 px-3.5 py-2 rounded-lg text-sm font-medium transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-blue-700 text-white'
                    : 'text-slate-700 hover:bg-slate-100 hover:text-slate-900'
                }`}
              >
                <Icon className={`w-4 h-4 shrink-0 ${active ? 'text-white' : 'text-slate-500'}`} />
                <span className="truncate">{item.label}</span>
              </button>
            );
          })}
        </nav>

        <div className="p-4 border-t border-slate-200 space-y-3">
          <PWAInstallButton />
          <div className="flex items-center justify-between gap-2">
            <div className="min-w-0">
              <p className="text-xs font-semibold text-slate-900 truncate">
                {profile.displayName}
              </p>
              <p className="text-[11px] text-slate-500 truncate">
                {formatRoleLabel(effectiveRole)} · {profile.email}
              </p>
            </div>
            <button
              type="button"
              onClick={() => signOut(auth)}
              title="Sign out"
              className="p-2 rounded-lg text-slate-500 hover:bg-slate-100 hover:text-slate-900 shrink-0"
            >
              <LogOut className="w-4 h-4" />
            </button>
          </div>
        </div>
      </aside>

      {/* Mobile Top Bar (compact 52px to obey <=15% sticky height cap) */}
      <header className="md:hidden sticky top-0 z-30 h-[52px] bg-white border-b border-slate-200 px-4 flex items-center justify-between gap-3">
        <div className="flex items-center gap-2.5 min-w-0">
          <img src={`${import.meta.env.BASE_URL}icon.svg`} alt="Manual Inventory" className="w-7 h-7 rounded-lg shrink-0" />
          <span className="font-display text-sm font-bold text-slate-900 truncate whitespace-nowrap">
            Manual Inventory
          </span>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          <PWAInstallButton compact />
          <button
            type="button"
            onClick={() => setMobileMenuOpen(true)}
            aria-label="Open menu"
            className="min-h-[40px] min-w-[40px] inline-flex items-center justify-center rounded-lg border border-slate-200 text-slate-700 hover:bg-slate-50"
          >
            <Menu className="w-5 h-5" />
          </button>
        </div>
      </header>

      {/* Mobile Full Navigation Drawer */}
      {mobileMenuOpen && (
        <div className="md:hidden fixed inset-0 z-50 bg-slate-900/50 flex justify-end">
          <div className="w-72 max-w-[85vw] bg-white h-full flex flex-col shadow-xl">
            <div className="h-14 px-4 border-b border-slate-200 flex items-center justify-between">
              <span className="font-display font-bold text-slate-900">Site Store Menu</span>
              <button
                type="button"
                onClick={() => setMobileMenuOpen(false)}
                className="p-2 rounded-lg text-slate-500 hover:bg-slate-100"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <nav className="flex-1 p-3 space-y-1 overflow-y-auto">
              {visibleNav.map((item) => {
                const Icon = item.icon;
                const active = activeTab === item.id;
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => navigate(item.id)}
                    className={`w-full min-h-[44px] flex items-center gap-3 px-3.5 py-2.5 rounded-lg text-sm font-medium transition-colors ${
                      active
                        ? 'bg-blue-700 text-white'
                        : 'text-slate-700 hover:bg-slate-100'
                    }`}
                  >
                    <Icon className="w-4 h-4 shrink-0" />
                    <span>{item.label}</span>
                  </button>
                );
              })}
            </nav>

            <div className="p-4 border-t border-slate-200 space-y-3">
              <div>
                <p className="text-xs font-semibold text-slate-900 truncate">{profile.displayName}</p>
                <p className="text-xs text-slate-500 truncate">
                  {formatRoleLabel(effectiveRole)} · {profile.email}
                </p>
              </div>
              <button
                type="button"
                onClick={() => signOut(auth)}
                className="w-full min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
              >
                <LogOut className="w-4 h-4" />
                <span>Sign Out</span>
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Main Content Area */}
      <div className="flex-1 md:pl-64 flex flex-col min-w-0">
        {/* Desktop Top Header */}
        <header className="hidden md:flex h-16 bg-white border-b border-slate-200 px-6 items-center justify-between gap-8 sticky top-0 z-20">
          <span className="text-sm font-semibold text-slate-800 whitespace-nowrap">
            {NAV_ITEMS.find((i) => i.id === activeTab)?.label || 'Dashboard'}
          </span>

          <div className="flex items-center gap-4 text-xs text-slate-500 whitespace-nowrap">
            <span>{formatRoleLabel(effectiveRole)}</span>
            <span aria-hidden="true">·</span>
            <span className="tabular-nums">
              Diesel: <strong className="text-slate-900">{dieselLedger?.availableBalance ?? 0} L</strong>
            </span>
          </div>

          {canIssue && (
            <div className="flex items-center gap-2 shrink-0">
              <button
                type="button"
                onClick={() => navigate('material-issue')}
                className="min-h-[40px] px-4 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 text-white text-xs font-semibold transition-colors whitespace-nowrap shrink-0"
              >
                Quick Material Issue
              </button>
            </div>
          )}
        </header>

        {/* Global Notification Toast */}
        {toast && (
          <div className="px-4 sm:px-6 pt-4">
            <div
              role="alert"
              className={`rounded-xl border px-4 py-3 text-sm flex items-center justify-between gap-3 ${
                toast.type === 'success'
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                  : 'border-red-200 bg-red-50 text-red-900'
              }`}
            >
              <div className="flex items-center gap-2.5 min-w-0">
                {toast.type === 'success' ? (
                  <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0" />
                ) : (
                  <AlertCircle className="w-4 h-4 text-red-700 shrink-0" />
                )}
                <span className="break-words">{toast.text}</span>
              </div>
              <button
                type="button"
                onClick={() => setToast(null)}
                className="p-1 rounded hover:bg-black/5 shrink-0"
                aria-label="Dismiss notification"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          </div>
        )}

        <main className="flex-1 p-4 sm:p-6 pb-24 md:pb-8 max-w-7xl w-full mx-auto">
          {activeTab === 'dashboard' && (
            <DashboardView
              materials={materials}
              materialIssues={materialIssues}
              dieselIssues={dieselIssues}
              dieselLedger={dieselLedger}
              employees={employees}
              mappings={mappings}
              role={effectiveRole}
              onNavigate={navigate}
            />
          )}

          {activeTab === 'material-issue' && (
            <MaterialIssueView
              employees={employees}
              materials={materials}
              materialIssues={materialIssues}
              user={user}
              role={effectiveRole}
              onNotify={notify}
            />
          )}

          {activeTab === 'diesel' && (
            <DieselManagementView
              mappings={mappings}
              ledger={dieselLedger}
              stockEntries={dieselStockEntries}
              dieselIssues={dieselIssues}
              user={user}
              role={effectiveRole}
              onGoToImport={() => {
                setImportModuleHint('diesel');
                navigate('import-backup');
              }}
              onNotify={notify}
            />
          )}

          {activeTab === 'materials' && (
            <MaterialMaster
              materials={materials}
              stockMovements={stockMovements}
              user={user}
              role={effectiveRole}
              onGoToImport={() => {
                setImportModuleHint('material_master');
                navigate('import-backup');
              }}
              onNotify={notify}
            />
          )}

          {activeTab === 'employees' && (
            <EmployeeMaster
              employees={employees}
              user={user}
              role={effectiveRole}
              onGoToImport={() => {
                setImportModuleHint('employees');
                navigate('import-backup');
              }}
              onNotify={notify}
            />
          )}

          {activeTab === 'equipment' && (
            <EquipmentVehicleMaster
              mappings={mappings}
              user={user}
              role={effectiveRole}
              onGoToImport={() => {
                setImportModuleHint('equipment_vehicles');
                navigate('import-backup');
              }}
              onNotify={notify}
            />
          )}

          {activeTab === 'reports' && (
            <ReportsView
              materials={materials}
              materialIssues={materialIssues}
              stockMovements={stockMovements}
              dieselIssues={dieselIssues}
            />
          )}

          {activeTab === 'import-backup' && canIssue && (
            <DataImportBackupView
              materials={materials}
              employees={employees}
              mappings={mappings}
              materialIssues={materialIssues}
              stockMovements={stockMovements}
              dieselLedger={dieselLedger}
              dieselLedgers={dieselLedgers}
              dieselStockEntries={dieselStockEntries}
              dieselIssues={dieselIssues}
              usersList={usersList}
              sharedTemplates={sharedTemplates}
              user={user}
              role={effectiveRole}
              initialModule={importModuleHint}
              onNotify={notify}
            />
          )}

          {activeTab === 'users' && isMasterAdmin && (
            <UserManagement
              users={usersList}
              currentUid={user.uid}
              currentRole={effectiveRole}
              onNotify={notify}
            />
          )}
        </main>
      </div>

      {/* Mobile Fixed Bottom Navigation (compact 58px height) */}
      <nav className="md:hidden fixed bottom-0 left-0 right-0 z-30 bg-white/95 backdrop-blur-md border-t border-slate-200 pb-safe">
        <div className="grid grid-cols-5 h-[58px]">
          {MOBILE_BOTTOM_TABS.map((tab) => {
            const Icon = tab.icon;
            const active = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                type="button"
                onClick={() => navigate(tab.id)}
                className={`flex flex-col items-center justify-center gap-0.5 transition-colors ${
                  active ? 'text-blue-700 font-semibold' : 'text-slate-500'
                }`}
              >
                <Icon className="w-5 h-5" />
                <span className="text-[10px] leading-none">{tab.label}</span>
              </button>
            );
          })}
        </div>
      </nav>

      <OfflineIndicator />
    </div>
  );
}

export default function App() {
  return (
    <ErrorBoundary>
      <AppShell />
    </ErrorBoundary>
  );
}
