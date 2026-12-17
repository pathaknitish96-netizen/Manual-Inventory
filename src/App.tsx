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
  Clock,
  Download,
  Droplets,
  Fuel,
  LogOut,
  Menu,
  RefreshCw,
  RotateCcw,
  Shield,
  Truck,
  X,
} from 'lucide-react';
import { AuthGate } from './components/AuthGate';
import { DataDownloadView } from './components/DataDownloadView';
import { DieselManagementView } from './components/DieselManagementView';
import { EquipmentVehicleMaster } from './components/EquipmentVehicleMaster';
import { ErrorBoundary } from './components/ErrorBoundary';
import { OfflineIndicator } from './components/OfflineIndicator';
import { PWAInstallButton } from './components/PWAInstallButton';
import { ReceiptView } from './components/ReceiptView';
import { ReportsView } from './components/ReportsView';
import { UserManagement } from './components/UserManagement';
import { normalizeCodeKey } from './lib/dateFilter';
import {
  applyMappedDieselWorkbook,
  createEmptySessionRememberedMapping,
  extractSessionRememberedMapping,
  inspectDieselWorkbook,
  reInspectWithManualMapping,
} from './lib/dieselWorkbookProcessor';
import {
  auth,
  BOOTSTRAPPED_ADMIN_EMAIL,
  db,
  formatFirestoreError,
  isFirebaseConfigured,
  OperationType,
  recordFirestoreError,
  testConnection,
} from './lib/firebase';
import {
  aggregateDieselLedgers,
  createEmptyTemporaryState,
  deleteCreditNoteInMemory,
  deleteDieselIssueInMemory,
  deleteDieselStockInMemory,
  hasAnyTemporaryData,
  issueDieselInMemory,
  recordDieselStockInMemory,
  updateCreditNoteEffectInMemory,
  updateCreditNoteInMemory,
  updateDieselIssueInMemory,
  updateDieselStockInMemory,
  upsertMappingsInMemory,
  type TemporaryDieselState,
} from './lib/temporaryInventory';
import { ensureUserProfile } from './services/inventoryService';
import {
  formatRoleLabel,
  isMasterAdminRole,
  type AppTab,
  type CreditNoteEffect,
  type DieselIssue,
  type DieselLedger,
  type DieselStockEntry,
  type EquipmentVehicleMapping,
  type SessionRememberedMapping,
  type StockMovementType,
  type UniversalWorkbookMappingConfig,
  type UserProfile,
  type UserRole,
  type WorkbookInspectionPreview,
} from './types/inventory';

const NAV_ITEMS: {
  id: AppTab;
  label: string;
  mobileLabel: string;
  icon: React.ComponentType<{ className?: string }>;
  masterAdminOnly?: boolean;
}[] = [
  { id: 'receipt', label: 'Diesel Receipt', mobileLabel: 'Receipt', icon: Droplets },
  { id: 'issue', label: 'Diesel Issue', mobileLabel: 'Issue', icon: Fuel },
  { id: 'equipment', label: 'Equipment Master', mobileLabel: 'Equipment', icon: Truck },
  { id: 'data-download', label: 'Data Download', mobileLabel: 'Download', icon: Download },
  { id: 'reports', label: 'Diesel Reports', mobileLabel: 'Reports', icon: BarChart3 },
  { id: 'users', label: 'User Roles', mobileLabel: 'Users', icon: Shield, masterAdminOnly: true },
];

const MOBILE_BOTTOM_TABS = NAV_ITEMS.filter((item) => !item.masterAdminOnly);

function AppShell() {
  const [authReady, setAuthReady] = useState(false);
  const [firebaseOffline, setFirebaseOffline] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const [profile, setProfile] = useState<UserProfile | null>(null);
  const [authError, setAuthError] = useState<string | null>(null);
  const lastUidRef = useRef<string | null>(null);

  const [activeTab, setActiveTab] = useState<AppTab>('receipt');
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [toast, setToast] = useState<{ type: 'success' | 'error'; text: string } | null>(null);

  // Live Firestore states (Diesel + Equipment + Users only; legacy Material docs remain untouched in Firestore)
  const [mappings, setMappings] = useState<EquipmentVehicleMapping[]>([]);
  const [dieselLedgers, setDieselLedgers] = useState<DieselLedger[]>([]);
  const [dieselStockEntries, setDieselStockEntries] = useState<DieselStockEntry[]>([]);
  const [dieselIssues, setDieselIssues] = useState<DieselIssue[]>([]);
  const [usersList, setUsersList] = useState<UserProfile[]>([]);
  const [firestoreLoading, setFirestoreLoading] = useState(false);
  const [firestoreErrors, setFirestoreErrors] = useState<
    Record<string, { path: string; message: string; code: string }>
  >({});
  const [syncRetryNonce, setSyncRetryNonce] = useState(0);

  // Strict Temporary In-Memory Session State (never persisted to localStorage — resets on refresh)
  const [tempState, setTempState] = useState<TemporaryDieselState>(() =>
    createEmptyTemporaryState('permanent')
  );
  // Browser-session-only remembered column/sheet mappings (memory-only, never saved permanently)
  const [rememberedMappings, setRememberedMappings] = useState<SessionRememberedMapping>(() =>
    createEmptySessionRememberedMapping()
  );

  const clearStoreState = useCallback(() => {
    setMappings([]);
    setDieselLedgers([]);
    setDieselStockEntries([]);
    setDieselIssues([]);
    setUsersList([]);
    setFirestoreErrors({});
    setFirestoreLoading(false);
  }, []);

  const clearTemporaryState = useCallback(() => {
    setTempState(createEmptyTemporaryState('permanent'));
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
      if (lastUidRef.current === currentUser.uid) {
        setProfile(p);
      }
    } catch (err) {
      if (lastUidRef.current === currentUser.uid) {
        setProfile(null);
        setAuthError(formatFirestoreError(err));
      }
    }
  }, []);

  const handleRetrySync = useCallback(async () => {
    setFirestoreErrors({});
    const res = await testConnection();
    setFirebaseOffline(res.offline);
    setSyncRetryNonce((n) => n + 1);
  }, []);

  useEffect(() => {
    testConnection().then((res) => {
      setFirebaseOffline(res.offline);
    });

    const handleOnline = () => {
      testConnection().then((res) => {
        setFirebaseOffline(res.offline);
        if (!res.offline) {
          setSyncRetryNonce((n) => n + 1);
        }
      });
    };
    const handleOffline = () => {
      setFirebaseOffline(true);
    };

    window.addEventListener('online', handleOnline);
    window.addEventListener('offline', handleOffline);

    if (!isFirebaseConfigured) {
      setAuthReady(true);
      return () => {
        window.removeEventListener('online', handleOnline);
        window.removeEventListener('offline', handleOffline);
      };
    }

    const unsub = onAuthStateChanged(auth, async (nextUser) => {
      const prevUid = lastUidRef.current;
      const nextUid = nextUser?.uid || null;
      lastUidRef.current = nextUid;

      if (prevUid !== nextUid || !nextUser) {
        setProfile(null);
        clearStoreState();
        clearTemporaryState();
        setRememberedMappings(createEmptySessionRememberedMapping());
        setActiveTab('receipt');
      }

      setUser(nextUser);
      if (nextUser) {
        await loadProfile(nextUser);
      } else {
        setProfile(null);
        clearStoreState();
        clearTemporaryState();
        setRememberedMappings(createEmptySessionRememberedMapping());
      }
      setAuthReady(true);
    });
    return () => {
      window.removeEventListener('online', handleOnline);
      window.removeEventListener('offline', handleOffline);
      unsub();
    };
  }, [loadProfile, clearStoreState, clearTemporaryState]);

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

  const ownDieselLedger = useMemo(() => {
    if (!user?.uid || dieselLedgers.length === 0) return null;
    return (
      dieselLedgers.find((l) => l.id === user.uid || l.ownerUid === user.uid) || null
    );
  }, [dieselLedgers, user?.uid]);

  const firestoreDieselLedger = useMemo(
    () => aggregateDieselLedgers(dieselLedgers, user?.uid),
    [dieselLedgers, user?.uid]
  );

  // Live Firestore subscriptions
  useEffect(() => {
    if (!canReadStore || !user || (!isMasterAdmin && authorizedOwnerUids.length === 0)) {
      clearStoreState();
      return;
    }

    let active = true;
    const settled = { mappings: false, ledgers: false, entries: false, issues: false };
    setFirestoreLoading(true);
    setFirestoreErrors({});

    const markSettled = (key: keyof typeof settled) => {
      if (!active) return;
      settled[key] = true;
      if (settled.mappings && settled.ledgers && settled.entries && settled.issues) {
        setFirestoreLoading(false);
      }
    };

    const handleListenerSuccess = (key: string) => {
      if (!active) return;
      setFirebaseOffline(false);
      setFirestoreErrors((prev) => {
        if (!(key in prev)) return prev;
        const next = { ...prev };
        delete next[key];
        return next;
      });
    };

    const handleListenerError = (
      err: unknown,
      op: OperationType,
      path: string,
      key: keyof typeof settled
    ) => {
      if (!active) return;
      const recorded = recordFirestoreError(err, op, path);
      setFirestoreErrors((prev) => ({
        ...prev,
        [key]: {
          path,
          message: recorded.message,
          code: recorded.code,
        },
      }));
      if (
        recorded.code === 'unavailable' ||
        recorded.message.toLowerCase().includes('unreachable')
      ) {
        setFirebaseOffline(true);
      }
      markSettled(key);
    };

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

    const unsubMappings = onSnapshot(
      buildScopedQuery('equipmentVehicles', 1000),
      (snap) => {
        if (!active) return;
        setMappings(
          snap.docs.map((d) => ({
            id: d.id,
            ...(d.data() as Omit<EquipmentVehicleMapping, 'id'>),
          }))
        );
        handleListenerSuccess('mappings');
        markSettled('mappings');
      },
      (err) => handleListenerError(err, OperationType.LIST, 'equipmentVehicles', 'mappings')
    );

    let unsubLedger: () => void;
    if (isMasterAdmin) {
      unsubLedger = onSnapshot(
        query(collection(db, 'dieselLedger'), limit(50)),
        (snap) => {
          if (!active) return;
          setDieselLedgers(
            snap.docs.map((d) => ({
              id: d.id,
              ...(d.data() as Omit<DieselLedger, 'id'>),
            }))
          );
          handleListenerSuccess('ledgers');
          markSettled('ledgers');
        },
        (err) => handleListenerError(err, OperationType.LIST, 'dieselLedger', 'ledgers')
      );
    } else if (authorizedOwnerUids.length === 1) {
      const targetUid = authorizedOwnerUids[0];
      unsubLedger = onSnapshot(
        doc(db, 'dieselLedger', targetUid),
        (snap) => {
          if (!active) return;
          setDieselLedgers(
            snap.exists()
              ? [{ id: snap.id, ...(snap.data() as Omit<DieselLedger, 'id'>) }]
              : []
          );
          handleListenerSuccess('ledgers');
          markSettled('ledgers');
        },
        (err) =>
          handleListenerError(err, OperationType.GET, `dieselLedger/${targetUid}`, 'ledgers')
      );
    } else {
      unsubLedger = onSnapshot(
        query(
          collection(db, 'dieselLedger'),
          where('ownerUid', 'in', authorizedOwnerUids),
          limit(15)
        ),
        (snap) => {
          if (!active) return;
          setDieselLedgers(
            snap.docs.map((d) => ({
              id: d.id,
              ...(d.data() as Omit<DieselLedger, 'id'>),
            }))
          );
          handleListenerSuccess('ledgers');
          markSettled('ledgers');
        },
        (err) => handleListenerError(err, OperationType.LIST, 'dieselLedger', 'ledgers')
      );
    }

    const unsubDieselEntries = onSnapshot(
      buildScopedQuery('dieselStockEntries', 1000),
      (snap) => {
        if (!active) return;
        setDieselStockEntries(
          snap.docs.map((d) => ({
            id: d.id,
            ...(d.data() as Omit<DieselStockEntry, 'id'>),
          }))
        );
        handleListenerSuccess('entries');
        markSettled('entries');
      },
      (err) => handleListenerError(err, OperationType.LIST, 'dieselStockEntries', 'entries')
    );

    const unsubDieselIssues = onSnapshot(
      buildScopedQuery('dieselIssues', 2000),
      (snap) => {
        if (!active) return;
        setDieselIssues(
          snap.docs.map((d) => ({ id: d.id, ...(d.data() as Omit<DieselIssue, 'id'>) }))
        );
        handleListenerSuccess('issues');
        markSettled('issues');
      },
      (err) => handleListenerError(err, OperationType.LIST, 'dieselIssues', 'issues')
    );

    return () => {
      active = false;
      unsubMappings();
      unsubLedger();
      unsubDieselEntries();
      unsubDieselIssues();
    };
  }, [canReadStore, user, isMasterAdmin, authorizedOwnerUids, clearStoreState, syncRetryNonce]);

  useEffect(() => {
    if (!canReadStore || !isMasterAdmin) {
      setUsersList([]);
      return;
    }
    const unsubUsers = onSnapshot(
      query(collection(db, 'users'), limit(200)),
      (snap) => {
        setUsersList(snap.docs.map((d) => d.data() as UserProfile));
        setFirestoreErrors((prev) => {
          if (!('users' in prev)) return prev;
          const next = { ...prev };
          delete next.users;
          return next;
        });
      },
      (err) => {
        const recorded = recordFirestoreError(err, OperationType.LIST, 'users');
        setFirestoreErrors((prev) => ({
          ...prev,
          users: { path: 'users', message: recorded.message, code: recorded.code },
        }));
      }
    );
    return unsubUsers;
  }, [canReadStore, isMasterAdmin, syncRetryNonce]);

  const isTemporaryMode = tempState.sessionMode === 'temporary';
  const hasTemporaryData = hasAnyTemporaryData(tempState);

  const effectiveMappings = useMemo(
    () =>
      isTemporaryMode && tempState.mappingsActive ? tempState.mappings : mappings,
    [isTemporaryMode, tempState.mappingsActive, tempState.mappings, mappings]
  );

  const effectiveDieselLedger = useMemo(
    () =>
      isTemporaryMode && tempState.dieselActive
        ? tempState.dieselLedger
        : firestoreDieselLedger,
    [isTemporaryMode, tempState.dieselActive, tempState.dieselLedger, firestoreDieselLedger]
  );

  const effectiveOwnDieselLedger = useMemo(
    () =>
      isTemporaryMode && tempState.dieselActive
        ? tempState.dieselLedger
        : ownDieselLedger,
    [isTemporaryMode, tempState.dieselActive, tempState.dieselLedger, ownDieselLedger]
  );

  const effectiveDieselLedgers = useMemo(
    () =>
      isTemporaryMode && tempState.dieselActive
        ? tempState.dieselLedger
          ? [tempState.dieselLedger]
          : []
        : dieselLedgers,
    [isTemporaryMode, tempState.dieselActive, tempState.dieselLedger, dieselLedgers]
  );

  const effectiveDieselEntries = useMemo(
    () =>
      isTemporaryMode && tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries,
    [isTemporaryMode, tempState.dieselActive, tempState.dieselStockEntries, dieselStockEntries]
  );

  const effectiveDieselIssues = useMemo(
    () =>
      isTemporaryMode && tempState.dieselActive ? tempState.dieselIssues : dieselIssues,
    [isTemporaryMode, tempState.dieselActive, tempState.dieselIssues, dieselIssues]
  );

  const effectiveCreditNotes = useMemo(
    () => (isTemporaryMode && tempState.dieselActive ? tempState.creditNotes : []),
    [isTemporaryMode, tempState.dieselActive, tempState.creditNotes]
  );

  const actorInfo = useMemo(
    () => ({
      uid: user?.uid || 'local',
      email: user?.email || '',
    }),
    [user?.uid, user?.email]
  );

  // Universal Workbook Inspection, Live Remapping & Confirmation Handlers
  const handleInspectDieselWorkbook = useCallback(
    async (fileBuffer: ArrayBuffer, fileName: string) => {
      const baseMaps = tempState.mappingsActive ? tempState.mappings : mappings;
      return inspectDieselWorkbook(
        fileBuffer,
        fileName,
        rememberedMappings,
        undefined,
        baseMaps
      );
    },
    [tempState.mappingsActive, tempState.mappings, mappings, rememberedMappings]
  );

  const handleReinspectDieselWorkbook = useCallback(
    async (
      fileBuffer: ArrayBuffer,
      fileName: string,
      mappingConfig: UniversalWorkbookMappingConfig
    ) => {
      const baseMaps = tempState.mappingsActive ? tempState.mappings : mappings;
      return reInspectWithManualMapping(
        fileBuffer,
        fileName,
        mappingConfig,
        baseMaps
      );
    },
    [tempState.mappingsActive, tempState.mappings, mappings]
  );

  const handleConfirmMappedWorkbook = useCallback(
    async (preview: WorkbookInspectionPreview) => {
      const baseMaps = tempState.mappingsActive ? tempState.mappings : mappings;
      setRememberedMappings((prev) => extractSessionRememberedMapping(prev, preview));

      const parsed = await applyMappedDieselWorkbook(
        preview.sourceBuffer,
        preview.fileName,
        preview.mappingConfig,
        actorInfo,
        baseMaps
      );

      const mergedMaps =
        parsed.discoveredMappings.length > 0
          ? upsertMappingsInMemory(
              baseMaps,
              parsed.discoveredMappings.map((m) => ({
                equipmentNumber: m.equipmentNumber,
                vehicleNumber: m.vehicleNumber,
                description: m.description,
              })),
              actorInfo.uid
            ).mappings
          : baseMaps;

      setTempState({
        sessionMode: 'temporary',
        dieselActive: true,
        dieselLedger: parsed.ledger,
        dieselStockEntries: parsed.receipts,
        dieselIssues: parsed.issues,
        creditNotes: parsed.creditNotes,
        workbookSession: parsed.session,
        mappingsActive: parsed.discoveredMappings.length > 0 || tempState.mappingsActive,
        mappings: mergedMaps,
      });

      notify({
        type: 'success',
        text: `Loaded "${preview.fileName}" into Temporary Session (${parsed.receipts.length} receipts, ${parsed.issues.length} issues, ${parsed.creditNotes.length} credit notes).`,
      });
    },
    [tempState.mappingsActive, tempState.mappings, mappings, actorInfo, notify]
  );

  // Temporary In-Memory Receipt CRUD
  const handleTemporaryReceiptAdd = useCallback(
    (input: {
      transactionDate: string;
      entryType: StockMovementType;
      quantity: number;
      supplier: string;
      invoiceNumber: string;
      remarks: string;
    }) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const baseCns = tempState.dieselActive ? tempState.creditNotes : [];
      const res = recordDieselStockInMemory(
        baseEntries,
        baseIssues,
        baseCns,
        input,
        actorInfo
      );
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        dieselActive: true,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
        creditNotes: res.creditNotes,
      }));
      return res.availableBalance;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo]
  );

  const handleTemporaryReceiptUpdate = useCallback(
    (
      entryId: string,
      updates: {
        transactionDate: string;
        quantity: number;
        supplier: string;
        invoiceNumber: string;
        remarks: string;
      }
    ) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const baseCns = tempState.dieselActive ? tempState.creditNotes : [];
      const res = updateDieselStockInMemory(
        baseEntries,
        baseIssues,
        baseCns,
        entryId,
        updates,
        actorInfo.uid
      );
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        dieselActive: true,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
        creditNotes: res.creditNotes,
      }));
      return res.availableBalance;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo.uid]
  );

  const handleTemporaryReceiptDelete = useCallback(
    (entryId: string) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const baseCns = tempState.dieselActive ? tempState.creditNotes : [];
      const res = deleteDieselStockInMemory(
        baseEntries,
        baseIssues,
        baseCns,
        entryId,
        actorInfo.uid
      );
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        dieselActive: true,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
        creditNotes: res.creditNotes,
      }));
      return res.availableBalance;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo.uid]
  );

  // Temporary In-Memory Issue CRUD
  const handleTemporaryIssueAdd = useCallback(
    (input: {
      transactionDate: string;
      mapping: EquipmentVehicleMapping;
      quantity: number;
      meterReading: string;
      remarks: string;
    }) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const baseCns = tempState.dieselActive ? tempState.creditNotes : [];
      const res = issueDieselInMemory(
        baseEntries,
        baseIssues,
        baseCns,
        input,
        actorInfo
      );
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        dieselActive: true,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
      }));
      return res.balanceAfter;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo]
  );

  const handleTemporaryIssueUpdate = useCallback(
    (
      issueId: string,
      updates: {
        transactionDate: string;
        mapping?: EquipmentVehicleMapping;
        quantity: number;
        meterReading: string;
        remarks: string;
      }
    ) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const baseCns = tempState.dieselActive ? tempState.creditNotes : [];
      const res = updateDieselIssueInMemory(
        baseEntries,
        baseIssues,
        baseCns,
        issueId,
        updates,
        actorInfo.uid
      );
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        dieselActive: true,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
      }));
      return res.balanceAfter;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo.uid]
  );

  const handleTemporaryIssueDelete = useCallback(
    (issueId: string) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const baseCns = tempState.dieselActive ? tempState.creditNotes : [];
      const res = deleteDieselIssueInMemory(
        baseEntries,
        baseIssues,
        baseCns,
        issueId,
        actorInfo.uid
      );
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        dieselActive: true,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
      }));
      return res.balanceAfter;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo.uid]
  );

  // Temporary Credit Note Effect Override, Edit & Delete
  const handleCreditNoteEffectChange = useCallback(
    (cnId: string, effect: CreditNoteEffect) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      try {
        const res = updateCreditNoteEffectInMemory(
          baseEntries,
          baseIssues,
          tempState.creditNotes,
          cnId,
          effect,
          actorInfo.uid
        );
        setTempState((prev) => ({
          ...prev,
          creditNotes: res.creditNotes,
          dieselLedger: res.ledger,
        }));
      } catch (err) {
        notify({
          type: 'error',
          text: err instanceof Error ? err.message : 'Unable to update Credit Note effect.',
        });
      }
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo.uid, notify]
  );

  const handleCreditNoteUpdate = useCallback(
    (
      cnId: string,
      updates: {
        transactionDate: string;
        creditNoteNumber: string;
        linkedReceiptRef: string;
        supplier: string;
        quantity: number;
        amount?: number;
        effect: CreditNoteEffect;
        remarks: string;
      }
    ) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const res = updateCreditNoteInMemory(
        baseEntries,
        baseIssues,
        tempState.creditNotes,
        cnId,
        updates,
        actorInfo.uid
      );
      setTempState((prev) => ({
        ...prev,
        creditNotes: res.creditNotes,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
      }));
      return res.availableBalance;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo.uid]
  );

  const handleCreditNoteDelete = useCallback(
    (cnId: string) => {
      const baseEntries = tempState.dieselActive
        ? tempState.dieselStockEntries
        : dieselStockEntries;
      const baseIssues = tempState.dieselActive ? tempState.dieselIssues : dieselIssues;
      const res = deleteCreditNoteInMemory(
        baseEntries,
        baseIssues,
        tempState.creditNotes,
        cnId,
        actorInfo.uid
      );
      setTempState((prev) => ({
        ...prev,
        creditNotes: res.creditNotes,
        dieselLedger: res.ledger,
        dieselStockEntries: res.entries,
        dieselIssues: res.issues,
      }));
      return res.availableBalance;
    },
    [tempState, dieselStockEntries, dieselIssues, actorInfo.uid]
  );

  // Temporary Equipment-Vehicle Master CRUD
  const handleTemporaryMappingAdd = useCallback(
    (input: { equipmentNumber: string; vehicleNumber: string; description: string }) => {
      const base = tempState.mappingsActive ? tempState.mappings : mappings;
      const res = upsertMappingsInMemory(base, [input], actorInfo.uid);
      if (res.conflicts.length > 0) {
        throw new Error(res.conflicts[0]);
      }
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        mappingsActive: true,
        mappings: res.mappings,
      }));
    },
    [tempState.mappingsActive, tempState.mappings, mappings, actorInfo.uid]
  );

  const handleTemporaryMappingUpdate = useCallback(
    (
      item: EquipmentVehicleMapping,
      updates: { equipmentNumber: string; vehicleNumber: string; description: string }
    ) => {
      const base = tempState.mappingsActive ? tempState.mappings : mappings;
      const eq = updates.equipmentNumber.trim();
      const veh = updates.vehicleNumber.trim();
      const eqKey = normalizeCodeKey(eq);
      const vehKey = normalizeCodeKey(veh);

      if (
        base.some(
          (m) =>
            m.id !== item.id &&
            (normalizeCodeKey(m.equipmentNumber) === eqKey ||
              normalizeCodeKey(m.vehicleNumber) === vehKey)
        )
      ) {
        throw new Error(`Equipment "${eq}" or Vehicle "${veh}" is already paired.`);
      }

      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        mappingsActive: true,
        mappings: base.map((m) =>
          m.id === item.id
            ? {
                ...m,
                equipmentNumber: eq,
                vehicleNumber: veh,
                equipmentKey: eqKey,
                vehicleKey: vehKey,
                description: updates.description.trim(),
              }
            : m
        ),
      }));
    },
    [tempState.mappingsActive, tempState.mappings, mappings]
  );

  const handleTemporaryMappingDelete = useCallback(
    (item: EquipmentVehicleMapping) => {
      const base = tempState.mappingsActive ? tempState.mappings : mappings;
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        mappingsActive: true,
        mappings: base.filter((m) => m.id !== item.id),
      }));
    },
    [tempState.mappingsActive, tempState.mappings, mappings]
  );

  const handleTemporaryMappingBulk = useCallback(
    (rows: { equipmentNumber: string; vehicleNumber: string; description: string }[]) => {
      const base = tempState.mappingsActive ? tempState.mappings : mappings;
      const res = upsertMappingsInMemory(base, rows, actorInfo.uid);
      setTempState((prev) => ({
        ...prev,
        sessionMode: 'temporary',
        mappingsActive: true,
        mappings: res.mappings,
      }));
      return {
        created: res.created,
        updated: res.updated,
        conflicts: res.conflicts,
      };
    },
    [tempState.mappingsActive, tempState.mappings, mappings, actorInfo.uid]
  );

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
    return true;
  });

  const navigate = (tab: AppTab) => {
    if (tab === 'users' && !isMasterAdmin) return;
    setActiveTab(tab);
    setMobileMenuOpen(false);
  };

  return (
    <div className="min-h-screen bg-slate-50 flex flex-col md:flex-row">
      {/* Desktop Sidebar */}
      <aside className="hidden md:flex md:w-64 md:flex-col md:fixed md:inset-y-0 bg-white border-r border-slate-200 z-30">
        <div className="h-16 px-5 border-b border-slate-200 flex items-center gap-3">
          <img
            src={`${import.meta.env.BASE_URL}icon.svg`}
            alt="Diesel Management System"
            className="w-8 h-8 rounded-lg shrink-0"
          />
          <div className="min-w-0">
            <span className="font-display text-sm font-bold text-slate-900 block truncate">
              Manual Inventory
            </span>
            <span className="text-[11px] font-medium text-blue-700 block truncate">
              Diesel Management
            </span>
          </div>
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
                className={`w-full min-h-[44px] flex items-center gap-3 px-3.5 py-2 rounded-lg text-sm font-medium transition-colors whitespace-nowrap ${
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

      {/* Mobile Top Bar (compact 52px) */}
      <header className="md:hidden sticky top-0 z-30 h-[52px] bg-white border-b border-slate-200 px-4 flex items-center justify-between gap-3">
        <div className="flex items-center gap-2.5 min-w-0">
          <img
            src={`${import.meta.env.BASE_URL}icon.svg`}
            alt="Manual Inventory"
            className="w-7 h-7 rounded-lg shrink-0"
          />
          <span className="font-display text-sm font-bold text-slate-900 truncate whitespace-nowrap">
            Diesel Management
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
              <span className="font-display font-bold text-slate-900">Diesel Menu</span>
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
              <div className="text-xs">
                <p className="font-semibold text-slate-900">{profile.displayName}</p>
                <p className="text-slate-500 truncate">
                  {formatRoleLabel(effectiveRole)} · {profile.email}
                </p>
              </div>
              <button
                type="button"
                onClick={() => signOut(auth)}
                className="w-full min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
              >
                <LogOut className="w-4 h-4" />
                Sign Out
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Main Content */}
      <div className="flex-1 md:pl-64 pb-20 md:pb-8">
        <main className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-5 sm:py-6">
          {/* Permanent Cloud vs Temporary Excel Session Switcher */}
          <div className="mb-4 rounded-xl border border-slate-200 bg-white px-4 py-2.5 flex flex-wrap items-center justify-between gap-2.5 text-xs">
            <div className="flex items-center gap-2 text-slate-700">
              <Clock className="w-4 h-4 text-blue-700 shrink-0" />
              <span>
                <strong>{isTemporaryMode ? 'Temporary Excel Session' : 'Permanent Cloud Data'}</strong>
                {isTemporaryMode
                  ? ' — in-memory editing (resets on browser refresh; permanent Firestore untouched)'
                  : ' — synced to Firestore by your account'}
              </span>
            </div>

            <div className="flex items-center gap-2">
              {hasTemporaryData && (
                <button
                  type="button"
                  onClick={() => {
                    clearTemporaryState();
                    notify({
                      type: 'success',
                      text: 'Cleared temporary Excel session and returned to Permanent Cloud Data.',
                    });
                  }}
                  className="min-h-[34px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3 py-1 font-medium text-slate-700"
                >
                  <RotateCcw className="w-3.5 h-3.5 text-blue-700" />
                  <span>Reset Temporary</span>
                </button>
              )}
              <button
                type="button"
                onClick={() =>
                  setTempState((prev) => ({
                    ...prev,
                    sessionMode: prev.sessionMode === 'temporary' ? 'permanent' : 'temporary',
                  }))
                }
                className={`min-h-[34px] inline-flex items-center rounded-lg px-3 py-1 font-semibold transition-colors ${
                  isTemporaryMode
                    ? 'bg-blue-700 text-white hover:bg-blue-800'
                    : 'border border-blue-200 bg-blue-50 text-blue-800 hover:bg-blue-100'
                }`}
              >
                {isTemporaryMode ? 'Switch to Permanent Data' : 'Switch to Temporary Mode'}
              </button>
            </div>
          </div>

          {!isTemporaryMode && Object.keys(firestoreErrors).length > 0 && (
            <div
              role="alert"
              className="mb-4 rounded-xl border border-red-300 bg-red-50 p-3.5 text-sm text-red-900 space-y-2"
            >
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2 font-semibold">
                  <AlertCircle className="w-4 h-4 shrink-0 text-red-700" />
                  <span>
                    Firestore Read Error ({Object.keys(firestoreErrors).length} collection
                    {Object.keys(firestoreErrors).length > 1 ? 's' : ''})
                  </span>
                </div>
                <button
                  type="button"
                  onClick={handleRetrySync}
                  className="min-h-[34px] inline-flex items-center gap-1.5 rounded-lg border border-red-300 bg-white hover:bg-red-100 px-3 py-1 text-xs font-semibold text-red-800 shrink-0"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  <span>Retry Sync</span>
                </button>
              </div>
              <div className="space-y-1 pl-6 text-xs text-red-800">
                {Object.entries(firestoreErrors).map(([key, item]) => (
                  <p key={key} className="break-words">
                    <strong className="font-mono">{item.path}</strong>: {item.message}
                  </p>
                ))}
              </div>
            </div>
          )}

          {!isTemporaryMode && Object.keys(firestoreErrors).length === 0 && firebaseOffline && (
            <div
              role="status"
              className="mb-4 rounded-xl border border-amber-300 bg-amber-50 p-3.5 text-sm text-amber-900 flex flex-wrap items-center justify-between gap-3"
            >
              <div className="flex items-center gap-2.5">
                <AlertCircle className="w-4 h-4 shrink-0 text-amber-700" />
                <span>
                  Firestore connection appears offline. Displayed records may be cached locally until connection recovers.
                </span>
              </div>
              <button
                type="button"
                onClick={handleRetrySync}
                className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg border border-amber-300 bg-white hover:bg-amber-100 px-3 py-1.5 text-xs font-semibold text-amber-900 shrink-0"
              >
                <RefreshCw className="w-3.5 h-3.5" />
                <span>Retry Connection</span>
              </button>
            </div>
          )}

          {!isTemporaryMode && Object.keys(firestoreErrors).length === 0 && !firebaseOffline && firestoreLoading && (
            <div className="mb-4 rounded-xl border border-blue-200 bg-blue-50 px-4 py-2.5 text-xs font-medium text-blue-900 flex items-center gap-2">
              <RefreshCw className="w-3.5 h-3.5 animate-spin text-blue-700 shrink-0" />
              <span>Syncing live records from Cloud Firestore...</span>
            </div>
          )}

          {toast && (
            <div
              role="status"
              className={`mb-5 rounded-xl border p-3.5 text-sm flex items-start justify-between gap-3 ${
                toast.type === 'success'
                  ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                  : 'border-red-200 bg-red-50 text-red-900'
              }`}
            >
              <div className="flex items-start gap-2.5">
                {toast.type === 'success' ? (
                  <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-emerald-700" />
                ) : (
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-red-700" />
                )}
                <span>{toast.text}</span>
              </div>
              <button
                type="button"
                onClick={() => setToast(null)}
                className="text-slate-500 hover:text-slate-800"
                aria-label="Dismiss notification"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
          )}

          {activeTab === 'receipt' && (
            <ReceiptView
              ledger={effectiveDieselLedger}
              ownLedger={effectiveOwnDieselLedger}
              ledgers={effectiveDieselLedgers}
              writeOwnerUid={user.uid}
              isLoadingCloud={firestoreLoading}
              stockEntries={effectiveDieselEntries}
              dieselIssues={effectiveDieselIssues}
              creditNotes={effectiveCreditNotes}
              user={user}
              role={effectiveRole}
              isTemporaryMode={isTemporaryMode}
              onTemporaryAdd={handleTemporaryReceiptAdd}
              onTemporaryUpdate={handleTemporaryReceiptUpdate}
              onTemporaryDelete={handleTemporaryReceiptDelete}
              onNotify={notify}
            />
          )}

          {activeTab === 'issue' && (
            <DieselManagementView
              mappings={effectiveMappings}
              ledger={effectiveDieselLedger}
              ledgers={effectiveDieselLedgers}
              isLoadingCloud={firestoreLoading}
              stockEntries={effectiveDieselEntries}
              dieselIssues={effectiveDieselIssues}
              creditNotes={effectiveCreditNotes}
              user={user}
              role={effectiveRole}
              isTemporaryMode={isTemporaryMode}
              onTemporaryIssueAdd={handleTemporaryIssueAdd}
              onTemporaryIssueUpdate={handleTemporaryIssueUpdate}
              onTemporaryIssueDelete={handleTemporaryIssueDelete}
              onGoToEquipmentMaster={() => navigate('equipment')}
              onGoToReceipt={() => navigate('receipt')}
              onNotify={notify}
            />
          )}

          {activeTab === 'equipment' && (
            <EquipmentVehicleMaster
              mappings={effectiveMappings}
              isLoadingCloud={firestoreLoading}
              user={user}
              role={effectiveRole}
              isTemporaryMode={isTemporaryMode}
              onTemporaryAdd={handleTemporaryMappingAdd}
              onTemporaryUpdate={handleTemporaryMappingUpdate}
              onTemporaryDelete={handleTemporaryMappingDelete}
              onTemporaryBulkImport={handleTemporaryMappingBulk}
              onNotify={notify}
            />
          )}

          {activeTab === 'data-download' && (
            <DataDownloadView
              workbookSession={tempState.workbookSession}
              receipts={effectiveDieselEntries}
              issues={effectiveDieselIssues}
              creditNotes={effectiveCreditNotes}
              mappings={effectiveMappings}
              ledger={effectiveDieselLedger}
              isTemporaryMode={isTemporaryMode}
              role={effectiveRole}
              onInspectWorkbook={handleInspectDieselWorkbook}
              onReinspectWorkbook={handleReinspectDieselWorkbook}
              onConfirmMappedWorkbook={handleConfirmMappedWorkbook}
              onClearTemporarySession={() => {
                clearTemporaryState();
                notify({
                  type: 'success',
                  text: 'Temporary Excel session cleared. Viewing Permanent Cloud Data.',
                });
              }}
              onCreditNoteEffectChange={handleCreditNoteEffectChange}
              onCreditNoteUpdate={handleCreditNoteUpdate}
              onCreditNoteDelete={handleCreditNoteDelete}
              onNotify={notify}
            />
          )}

          {activeTab === 'reports' && (
            <ReportsView
              dieselLedger={effectiveDieselLedger}
              dieselStockEntries={effectiveDieselEntries}
              dieselIssues={effectiveDieselIssues}
              creditNotes={effectiveCreditNotes}
              mappings={effectiveMappings}
              isTemporaryMode={isTemporaryMode}
              hasTemporaryData={hasTemporaryData}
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

      {/* Mobile Fixed Bottom Navigation — 5 Primary Tabs */}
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
                <span className="text-[10px] leading-none">{tab.mobileLabel}</span>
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
