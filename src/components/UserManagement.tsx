import React, { useMemo, useState } from 'react';
import type { Timestamp } from 'firebase/firestore';
import {
  Ban,
  Clock,
  Lock,
  Search,
  Shield,
  SlidersHorizontal,
  UserCheck,
  UserX,
} from 'lucide-react';
import { BOOTSTRAPPED_ADMIN_EMAIL } from '../lib/firebase';
import { updateUserRoleAndStatus } from '../services/inventoryService';
import {
  formatRoleLabel,
  isMasterAdminRole,
  SCHEMA_LIMITS,
  type UserAccountStatus,
  type UserProfile,
  type UserRole,
} from '../types/inventory';

interface UserManagementProps {
  users: UserProfile[];
  currentUid: string;
  currentRole: UserRole;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

type StatusFilter = 'all' | 'pending' | 'active' | 'inactive';

function formatTimestamp(ts?: Timestamp): string {
  if (!ts || typeof ts.toDate !== 'function') return '—';
  const d = ts.toDate();
  return d.toLocaleDateString('en-IN', {
    day: '2-digit',
    month: 'short',
    year: 'numeric',
  });
}

function formatActivity(ts?: Timestamp): string {
  if (!ts || typeof ts.toDate !== 'function') return '—';
  const d = ts.toDate();
  return d.toLocaleString('en-IN', {
    day: '2-digit',
    month: 'short',
    hour: '2-digit',
    minute: '2-digit',
  });
}

function resolveUserStatus(u: UserProfile): UserAccountStatus {
  if (u.status === 'rejected') return 'rejected';
  if (u.role === 'pending' || u.status === 'pending') return 'pending';
  if (u.active) return 'approved';
  return 'inactive';
}

export const UserManagement: React.FC<UserManagementProps> = ({
  users,
  currentUid,
  currentRole,
  onNotify,
}) => {
  const [updatingUid, setUpdatingUid] = useState<string | null>(null);
  const [search, setSearch] = useState('');
  const [statusFilter, setStatusFilter] = useState<StatusFilter>('all');
  const [pendingRoleSelection, setPendingRoleSelection] = useState<
    Record<string, UserRole>
  >({});
  const [editingScopeUid, setEditingScopeUid] = useState<string | null>(null);
  const [scopeDraftUids, setScopeDraftUids] = useState<string[]>([]);
  const viewerIsMaster = isMasterAdminRole(currentRole);

  const scopeCandidateUsers = useMemo(
    () =>
      users
        .filter((u) => u.role !== 'pending' && resolveUserStatus(u) !== 'rejected')
        .sort((a, b) => a.email.localeCompare(b.email)),
    [users]
  );

  const userEmailMap = useMemo(
    () => new Map(users.map((u) => [u.uid, u])),
    [users]
  );

  const counts = useMemo(() => {
    let pending = 0;
    let active = 0;
    let inactive = 0;
    for (const u of users) {
      const st = resolveUserStatus(u);
      if (st === 'pending') pending += 1;
      else if (st === 'approved') active += 1;
      else inactive += 1;
    }
    return { total: users.length, pending, active, inactive };
  }, [users]);

  const sortedAndFilteredUsers = useMemo(() => {
    const q = search.trim().toLowerCase();
    const rank = (u: UserProfile) => {
      const st = resolveUserStatus(u);
      if (st === 'pending') return 0;
      if (u.role === 'master_admin') return 1;
      if (u.role === 'admin') return 2;
      if (u.role === 'operator') return 3;
      if (u.role === 'viewer') return 4;
      return 5;
    };

    return [...users]
      .filter((u) => {
        const st = resolveUserStatus(u);
        if (statusFilter === 'pending' && st !== 'pending') return false;
        if (statusFilter === 'active' && st !== 'approved') return false;
        if (
          statusFilter === 'inactive' &&
          st !== 'inactive' &&
          st !== 'rejected'
        ) {
          return false;
        }
        if (!q) return true;
        return (
          u.displayName.toLowerCase().includes(q) ||
          u.email.toLowerCase().includes(q) ||
          formatRoleLabel(u.role).toLowerCase().includes(q)
        );
      })
      .sort((a, b) => {
        const diff = rank(a) - rank(b);
        return diff !== 0 ? diff : a.email.localeCompare(b.email);
      });
  }, [users, search, statusFilter]);

  const canManageTarget = (target: UserProfile): boolean => {
    if (!viewerIsMaster) return false;
    if (target.uid === currentUid) return false;
    const isTargetBootstrap =
      target.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL.toLowerCase();
    if (target.role === 'master_admin' || isTargetBootstrap) return false;
    return true;
  };

  const handleUpdate = async (
    target: UserProfile,
    nextRole: UserRole,
    nextActive: boolean,
    nextStatus: UserAccountStatus
  ) => {
    if (!canManageTarget(target)) {
      onNotify({
        type: 'error',
        text: 'Only the Master Admin can modify other user accounts. Self-modification is blocked.',
      });
      return;
    }
    if (nextRole === 'master_admin') {
      onNotify({
        type: 'error',
        text: 'Cannot assign Master Admin role via User Management.',
      });
      return;
    }

    const resolvedActive = nextRole === 'pending' ? false : nextActive;
    const resolvedAllowedUids =
      nextRole === 'admin' || nextRole === 'viewer'
        ? (target.allowedOwnerUids || []).filter((id) => id !== target.uid)
        : [];
    setUpdatingUid(target.uid);
    try {
      await updateUserRoleAndStatus(
        target.uid,
        nextRole,
        resolvedActive,
        target.displayName,
        nextStatus,
        resolvedAllowedUids
      );
      if (editingScopeUid === target.uid && nextRole !== 'admin' && nextRole !== 'viewer') {
        setEditingScopeUid(null);
      }
      onNotify({
        type: 'success',
        text: `Updated ${target.email}: ${formatRoleLabel(nextRole)} (${
          nextStatus === 'rejected'
            ? 'Rejected'
            : resolvedActive
              ? 'Active'
              : nextStatus === 'pending'
                ? 'Pending'
                : 'Inactive'
        }).`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to update user account.',
      });
    } finally {
      setUpdatingUid(null);
    }
  };

  const openScopeEditor = (target: UserProfile) => {
    setEditingScopeUid(target.uid);
    setScopeDraftUids((target.allowedOwnerUids || []).filter((id) => id !== target.uid));
  };

  const toggleScopeCandidate = (ownerUid: string) => {
    setScopeDraftUids((prev) => {
      if (prev.includes(ownerUid)) {
        return prev.filter((id) => id !== ownerUid);
      }
      if (prev.length >= SCHEMA_LIMITS.ALLOWED_OWNERS_MAX) {
        onNotify({
          type: 'error',
          text: `Maximum ${SCHEMA_LIMITS.ALLOWED_OWNERS_MAX} assigned data owner UIDs allowed per Admin / Viewer.`,
        });
        return prev;
      }
      return [...prev, ownerUid];
    });
  };

  const handleSaveScope = async (target: UserProfile) => {
    if (!canManageTarget(target)) return;
    if (target.role !== 'admin' && target.role !== 'viewer') return;
    const targetStatus = resolveUserStatus(target);
    setUpdatingUid(target.uid);
    try {
      await updateUserRoleAndStatus(
        target.uid,
        target.role,
        target.active,
        target.displayName,
        targetStatus,
        scopeDraftUids
      );
      setEditingScopeUid(null);
      onNotify({
        type: 'success',
        text:
          scopeDraftUids.length === 0
            ? `Reset ${target.email} data scope to Self Only (Default).`
            : `Updated ${target.email} assigned scope (${scopeDraftUids.length} additional owner${scopeDraftUids.length === 1 ? '' : 's'}).`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to update data scope.',
      });
    } finally {
      setUpdatingUid(null);
    }
  };

  if (!viewerIsMaster) {
    return (
      <div className="rounded-xl border border-red-200 bg-red-50 p-6 text-sm text-red-900">
        Access denied. User approval, rejection, deactivation, and role assignment are restricted exclusively to the Master Admin.
      </div>
    );
  }

  return (
    <div className="space-y-5">
      <div>
        <h2 className="text-xl font-bold text-slate-900">
          Master Admin — User Management
        </h2>
        <p className="text-sm text-slate-500 mt-0.5">
          Approve or reject new Google sign-ins, assign RBAC roles, configure Admin/Viewer data scopes, and activate or deactivate staff access
        </p>
      </div>

      {/* Unboxed KPI Summary Strip */}
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Registered Accounts</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1">
            {counts.total}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Pending Approval</p>
          <p
            className={`text-2xl font-bold tabular-nums mt-1 ${
              counts.pending > 0 ? 'text-amber-700' : 'text-slate-900'
            }`}
          >
            {counts.pending}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Active Approved</p>
          <p className="text-2xl font-bold tabular-nums text-emerald-700 mt-1">
            {counts.active}
          </p>
        </div>
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Inactive / Rejected</p>
          <p className="text-2xl font-bold tabular-nums text-slate-700 mt-1">
            {counts.inactive}
          </p>
        </div>
      </div>

      {counts.pending > 0 && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900 flex items-center gap-2.5">
          <Clock className="w-5 h-5 text-amber-700 shrink-0" />
          <span>
            <strong>{counts.pending}</strong>{' '}
            {counts.pending === 1 ? 'account is' : 'accounts are'} waiting in{' '}
            <strong>Pending</strong> state with zero inventory access until approved.
          </span>
        </div>
      )}

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        {/* Search & Filter Toolbar */}
        <div className="p-3.5 border-b border-slate-200 bg-slate-50/70 flex flex-col md:flex-row md:items-center md:justify-between gap-3">
          <div className="relative flex-1 max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search by staff name, email, or role..."
              className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white pl-10 pr-4 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none"
            />
          </div>

          <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-200/70 rounded-lg self-start">
            {(
              [
                ['all', `All (${counts.total})`],
                ['pending', `Pending (${counts.pending})`],
                ['active', `Active (${counts.active})`],
                ['inactive', `Inactive (${counts.inactive})`],
              ] as [StatusFilter, string][]
            ).map(([key, label]) => (
              <button
                key={key}
                type="button"
                onClick={() => setStatusFilter(key)}
                className={`min-h-[34px] px-3 py-1 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                  statusFilter === key
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>

        {sortedAndFilteredUsers.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            No user profiles match the selected filter.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                  <th className="py-3 px-4">Staff Member</th>
                  <th className="py-3 px-4">Email</th>
                  <th className="py-3 px-4 whitespace-nowrap">Registered</th>
                  <th className="py-3 px-4 whitespace-nowrap">Last Activity</th>
                  <th className="py-3 px-4">Assigned Role</th>
                  <th className="py-3 px-4">Data Scope</th>
                  <th className="py-3 px-4">Status</th>
                  <th className="py-3 px-4 text-right">Actions</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {sortedAndFilteredUsers.map((u) => {
                  const busy = updatingUid === u.uid;
                  const isSelf = u.uid === currentUid;
                  const manageable = canManageTarget(u);
                  const isBootstrap =
                    u.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL.toLowerCase();
                  const effectiveTargetRole: UserRole = isBootstrap
                    ? 'master_admin'
                    : u.role;
                  const accountStatus = isBootstrap
                    ? 'approved'
                    : resolveUserStatus(u);
                  const chosenApprovalRole =
                    pendingRoleSelection[u.uid] || 'operator';
                  const assignedOwners = u.allowedOwnerUids || [];
                  const isEditingThisScope = editingScopeUid === u.uid;

                  return (
                    <React.Fragment key={u.uid}>
                    <tr className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-medium text-slate-900 whitespace-nowrap">
                        {u.displayName}
                        {isSelf && (
                          <span className="ml-2 text-xs text-blue-700 font-normal">
                            (You)
                          </span>
                        )}
                      </td>
                      <td className="py-3 px-4 text-slate-600 font-mono text-xs whitespace-nowrap">
                        {u.email}
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-600 tabular-nums whitespace-nowrap">
                        {formatTimestamp(u.createdAt)}
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-500 tabular-nums whitespace-nowrap">
                        {formatActivity(u.lastActiveAt || u.updatedAt)}
                      </td>
                      <td className="py-3 px-4">
                        {manageable ? (
                          accountStatus === 'pending' || accountStatus === 'rejected' ? (
                            <select
                              disabled={busy}
                              value={chosenApprovalRole}
                              onChange={(e) =>
                                setPendingRoleSelection((prev) => ({
                                  ...prev,
                                  [u.uid]: e.target.value as UserRole,
                                }))
                              }
                              aria-label={`Select role to approve ${u.email}`}
                              className="min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800 disabled:bg-slate-100"
                            >
                              <option value="operator">Store Operator</option>
                              <option value="viewer">View Only</option>
                              <option value="admin">Administrator</option>
                            </select>
                          ) : (
                            <select
                              disabled={busy}
                              value={u.role}
                              onChange={(e) => {
                                const nextRole = e.target.value as UserRole;
                                const nextActive = nextRole !== 'pending' && u.active;
                                const nextSt: UserAccountStatus =
                                  nextRole === 'pending'
                                    ? 'pending'
                                    : nextActive
                                      ? 'approved'
                                      : 'inactive';
                                handleUpdate(u, nextRole, nextActive, nextSt);
                              }}
                              aria-label={`Change role for ${u.email}`}
                              className="min-h-[36px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800 disabled:bg-slate-100"
                            >
                              <option value="operator">Store Operator</option>
                              <option value="viewer">View Only</option>
                              <option value="admin">Administrator</option>
                              <option value="pending">Pending Approval</option>
                            </select>
                          )
                        ) : (
                          <span className="text-xs font-medium text-slate-800 whitespace-nowrap">
                            {formatRoleLabel(effectiveTargetRole)}
                          </span>
                        )}
                      </td>
                      <td className="py-3 px-4 text-xs whitespace-nowrap">
                        {effectiveTargetRole === 'master_admin' ? (
                          <span className="inline-flex items-center gap-1 rounded bg-blue-50 border border-blue-200 px-2 py-0.5 font-semibold text-blue-800">
                            Global (All Owners)
                          </span>
                        ) : effectiveTargetRole === 'operator' ? (
                          <span className="inline-flex items-center gap-1 text-slate-600">
                            <Lock className="w-3 h-3 text-slate-400" />
                            Own UID only
                          </span>
                        ) : effectiveTargetRole === 'admin' ||
                          effectiveTargetRole === 'viewer' ? (
                          <div className="flex items-center gap-2">
                            <span
                              className="text-slate-700 font-medium"
                              title={assignedOwners
                                .map((id) => userEmailMap.get(id)?.email || id)
                                .join(', ')}
                            >
                              {assignedOwners.length > 0
                                ? `Self + ${assignedOwners.length} assigned`
                                : 'Self only (Default)'}
                            </span>
                            {manageable && (
                              <button
                                type="button"
                                disabled={busy}
                                onClick={() =>
                                  isEditingThisScope
                                    ? setEditingScopeUid(null)
                                    : openScopeEditor(u)
                                }
                                className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white hover:bg-slate-100 px-2 py-1 text-[11px] font-medium text-slate-700"
                              >
                                <SlidersHorizontal className="w-3 h-3" />
                                <span>{isEditingThisScope ? 'Close' : 'Scope'}</span>
                              </button>
                            )}
                          </div>
                        ) : (
                          <span className="text-slate-400">None</span>
                        )}
                      </td>
                      <td className="py-3 px-4 whitespace-nowrap">
                        {accountStatus === 'pending' ? (
                          <span className="inline-flex items-center gap-1 text-xs font-medium text-amber-700">
                            <Clock className="w-3.5 h-3.5" />
                            Pending
                          </span>
                        ) : accountStatus === 'rejected' ? (
                          <span className="inline-flex items-center gap-1 text-xs font-medium text-red-700">
                            <Ban className="w-3.5 h-3.5" />
                            Rejected
                          </span>
                        ) : accountStatus === 'approved' ? (
                          <span className="inline-flex items-center gap-1 text-xs font-medium text-emerald-700">
                            <UserCheck className="w-3.5 h-3.5" />
                            Active
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1 text-xs font-medium text-red-700">
                            <UserX className="w-3.5 h-3.5" />
                            Deactivated
                          </span>
                        )}
                      </td>
                      <td className="py-3 px-4 text-right whitespace-nowrap">
                        {!manageable ? (
                          <span className="text-xs text-slate-400">
                            {isSelf ? 'Self-locked' : 'Protected'}
                          </span>
                        ) : accountStatus === 'pending' ? (
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              disabled={busy}
                              onClick={() =>
                                handleUpdate(
                                  u,
                                  chosenApprovalRole,
                                  true,
                                  'approved'
                                )
                              }
                              className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg bg-blue-700 hover:bg-blue-800 px-3 py-1.5 text-xs font-semibold text-white disabled:opacity-40"
                            >
                              <UserCheck className="w-3.5 h-3.5" />
                              Approve
                            </button>
                            <button
                              type="button"
                              disabled={busy}
                              onClick={() =>
                                handleUpdate(u, 'pending', false, 'rejected')
                              }
                              className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg border border-red-300 text-red-700 hover:bg-red-50 px-3 py-1.5 text-xs font-medium disabled:opacity-40"
                            >
                              <Ban className="w-3.5 h-3.5" />
                              Reject
                            </button>
                          </div>
                        ) : accountStatus === 'rejected' ? (
                          <button
                            type="button"
                            disabled={busy}
                            onClick={() =>
                              handleUpdate(
                                u,
                                chosenApprovalRole,
                                true,
                                'approved'
                              )
                            }
                            className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg bg-blue-700 hover:bg-blue-800 px-3 py-1.5 text-xs font-semibold text-white disabled:opacity-40"
                          >
                            <UserCheck className="w-3.5 h-3.5" />
                            Approve &amp; Activate
                          </button>
                        ) : u.active ? (
                          <button
                            type="button"
                            disabled={busy}
                            onClick={() =>
                              handleUpdate(u, u.role, false, 'inactive')
                            }
                            className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg border border-red-300 text-red-700 hover:bg-red-50 px-3 py-1.5 text-xs font-medium disabled:opacity-40"
                          >
                            <UserX className="w-3.5 h-3.5" />
                            Deactivate
                          </button>
                        ) : (
                          <button
                            type="button"
                            disabled={busy}
                            onClick={() =>
                              handleUpdate(
                                u,
                                u.role === 'pending' ? 'operator' : u.role,
                                true,
                                'approved'
                              )
                            }
                            className="min-h-[36px] inline-flex items-center gap-1.5 rounded-lg border border-emerald-300 text-emerald-700 hover:bg-emerald-50 px-3 py-1.5 text-xs font-medium disabled:opacity-40"
                          >
                            <Shield className="w-3.5 h-3.5" />
                            Reactivate
                          </button>
                        )}
                      </td>
                    </tr>
                    {isEditingThisScope && manageable && (
                      <tr className="bg-blue-50/40">
                        <td colSpan={8} className="px-4 py-3.5">
                          <div className="rounded-lg border border-blue-200 bg-white p-3.5 space-y-3">
                            <div className="flex flex-wrap items-center justify-between gap-2">
                              <div>
                                <p className="text-xs font-semibold text-slate-900">
                                  Assigned Data Scope for {u.displayName} ({formatRoleLabel(u.role)})
                                </p>
                                <p className="text-[11px] text-slate-500">
                                  By default, Admins and Viewers only see their own data ({u.email}). Select up to {SCHEMA_LIMITS.ALLOWED_OWNERS_MAX} additional owner accounts to include in their scope.
                                </p>
                              </div>
                              <span className="text-[11px] font-mono text-slate-600 tabular-nums">
                                {scopeDraftUids.length}/{SCHEMA_LIMITS.ALLOWED_OWNERS_MAX} selected
                              </span>
                            </div>

                            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-2 max-h-44 overflow-auto">
                              {scopeCandidateUsers
                                .filter((cand) => cand.uid !== u.uid)
                                .map((cand) => {
                                  const checked = scopeDraftUids.includes(cand.uid);
                                  return (
                                    <label
                                      key={cand.uid}
                                      className={`flex items-start gap-2 rounded-lg border px-2.5 py-2 text-xs cursor-pointer ${
                                        checked
                                          ? 'border-blue-400 bg-blue-50/70'
                                          : 'border-slate-200 hover:bg-slate-50'
                                      }`}
                                    >
                                      <input
                                        type="checkbox"
                                        checked={checked}
                                        onChange={() => toggleScopeCandidate(cand.uid)}
                                        className="mt-0.5 rounded border-slate-300"
                                      />
                                      <span className="min-w-0">
                                        <span className="block font-medium text-slate-900 truncate">
                                          {cand.displayName}
                                        </span>
                                        <span className="block font-mono text-[10px] text-slate-500 truncate">
                                          {cand.email} ({formatRoleLabel(cand.role)})
                                        </span>
                                      </span>
                                    </label>
                                  );
                                })}
                            </div>

                            <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
                              <button
                                type="button"
                                onClick={() => setScopeDraftUids([])}
                                className="min-h-[34px] rounded-lg border border-slate-300 px-3 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50"
                              >
                                Reset to Self Only
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingScopeUid(null)}
                                className="min-h-[34px] rounded-lg border border-slate-300 px-3 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50"
                              >
                                Cancel
                              </button>
                              <button
                                type="button"
                                disabled={busy}
                                onClick={() => handleSaveScope(u)}
                                className="min-h-[34px] rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 px-3.5 py-1 text-xs font-semibold text-white"
                              >
                                {busy ? 'Saving...' : 'Save Scope'}
                              </button>
                            </div>
                          </div>
                        </td>
                      </tr>
                    )}
                    </React.Fragment>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};
