import React, { useMemo, useState } from 'react';
import { Clock, Shield, UserCheck, UserX } from 'lucide-react';
import { BOOTSTRAPPED_ADMIN_EMAIL } from '../lib/firebase';
import { updateUserRoleAndStatus } from '../services/inventoryService';
import {
  formatRoleLabel,
  isMasterAdminRole,
  type UserProfile,
  type UserRole,
} from '../types/inventory';

interface UserManagementProps {
  users: UserProfile[];
  currentUid: string;
  currentRole: UserRole;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const UserManagement: React.FC<UserManagementProps> = ({
  users,
  currentUid,
  currentRole,
  onNotify,
}) => {
  const [updatingUid, setUpdatingUid] = useState<string | null>(null);
  const viewerIsMaster = isMasterAdminRole(currentRole);

  const sortedUsers = useMemo(() => {
    const rank = (u: UserProfile) => {
      if (u.role === 'pending') return 0;
      if (u.role === 'master_admin') return 1;
      if (u.role === 'admin') return 2;
      if (u.role === 'operator') return 3;
      return 4;
    };
    return [...users].sort((a, b) => {
      const diff = rank(a) - rank(b);
      return diff !== 0 ? diff : a.email.localeCompare(b.email);
    });
  }, [users]);

  const pendingCount = useMemo(
    () => users.filter((u) => u.role === 'pending').length,
    [users]
  );

  const canManageTarget = (target: UserProfile): boolean => {
    if (target.uid === currentUid) return false;
    const isTargetBootstrap =
      target.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL.toLowerCase();
    if (target.role === 'master_admin' || isTargetBootstrap) return false;
    if (!viewerIsMaster && target.role === 'admin') return false;
    return true;
  };

  const handleUpdate = async (
    target: UserProfile,
    nextRole: UserRole,
    nextActive: boolean
  ) => {
    if (!canManageTarget(target)) {
      onNotify({
        type: 'error',
        text: 'You do not have permission to modify this account.',
      });
      return;
    }
    if (!viewerIsMaster && (nextRole === 'admin' || nextRole === 'master_admin')) {
      onNotify({
        type: 'error',
        text: 'Only the Master Admin can assign Administrator permissions.',
      });
      return;
    }

    const resolvedActive = nextRole === 'pending' ? false : nextActive;
    setUpdatingUid(target.uid);
    try {
      await updateUserRoleAndStatus(
        target.uid,
        nextRole,
        resolvedActive,
        target.displayName
      );
      onNotify({
        type: 'success',
        text: `Updated ${target.email} (${formatRoleLabel(nextRole)}, ${
          resolvedActive ? 'Active' : 'Disabled'
        }).`,
      });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to update user role.',
      });
    } finally {
      setUpdatingUid(null);
    }
  };

  return (
    <div className="space-y-5">
      <div>
        <h2 className="text-xl font-bold text-slate-900">User Roles &amp; Approval</h2>
        <p className="text-sm text-slate-500 mt-0.5">
          Approve pending sign-ins and assign Master Admin, Administrator, Store Operator, or View Only roles · {users.length} accounts
        </p>
      </div>

      {pendingCount > 0 && (
        <div className="rounded-xl border border-amber-200 bg-amber-50 p-4 text-sm text-amber-900 flex items-center gap-2.5">
          <Clock className="w-5 h-5 text-amber-700 shrink-0" />
          <span>
            <strong>{pendingCount}</strong> {pendingCount === 1 ? 'user is' : 'users are'} awaiting approval. Assign a role below to grant store access.
          </span>
        </div>
      )}

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        {sortedUsers.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            No user profiles loaded yet.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                  <th className="py-3 px-4">Staff Member</th>
                  <th className="py-3 px-4">Email</th>
                  <th className="py-3 px-4">Role</th>
                  <th className="py-3 px-4">Status</th>
                  <th className="py-3 px-4 text-right">Access Control</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {sortedUsers.map((u) => {
                  const busy = updatingUid === u.uid;
                  const isSelf = u.uid === currentUid;
                  const manageable = canManageTarget(u);
                  const isBootstrap =
                    u.email.toLowerCase() === BOOTSTRAPPED_ADMIN_EMAIL.toLowerCase();
                  const effectiveTargetRole: UserRole = isBootstrap ? 'master_admin' : u.role;

                  return (
                    <tr key={u.uid} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-medium text-slate-900">
                        {u.displayName}
                        {isSelf && (
                          <span className="ml-2 text-xs text-blue-700 font-normal">(You)</span>
                        )}
                      </td>
                      <td className="py-3 px-4 text-slate-600 font-mono text-xs">{u.email}</td>
                      <td className="py-3 px-4">
                        {manageable ? (
                          <select
                            disabled={busy}
                            value={u.role}
                            onChange={(e) => {
                              const nextRole = e.target.value as UserRole;
                              const nextActive =
                                nextRole === 'pending'
                                  ? false
                                  : u.role === 'pending'
                                    ? true
                                    : u.active;
                              handleUpdate(u, nextRole, nextActive);
                            }}
                            className="min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800 disabled:bg-slate-100"
                          >
                            <option value="pending">Pending Approval</option>
                            <option value="viewer">View Only</option>
                            <option value="operator">Store Operator</option>
                            {viewerIsMaster && <option value="admin">Administrator</option>}
                          </select>
                        ) : (
                          <span className="inline-flex items-center px-2.5 py-1 rounded-md bg-slate-100 text-slate-700 text-xs font-medium">
                            {formatRoleLabel(effectiveTargetRole)}
                          </span>
                        )}
                      </td>
                      <td className="py-3 px-4">
                        {u.role === 'pending' ? (
                          <span className="inline-flex items-center gap-1 text-xs font-medium text-amber-700">
                            <Clock className="w-3.5 h-3.5" />
                            Pending
                          </span>
                        ) : (
                          <span
                            className={`inline-flex items-center gap-1 text-xs font-medium ${
                              u.active ? 'text-emerald-700' : 'text-red-700'
                            }`}
                          >
                            {u.active ? (
                              <UserCheck className="w-3.5 h-3.5" />
                            ) : (
                              <UserX className="w-3.5 h-3.5" />
                            )}
                            {u.active ? 'Active' : 'Disabled'}
                          </span>
                        )}
                      </td>
                      <td className="py-3 px-4 text-right">
                        {u.role === 'pending' && manageable ? (
                          <button
                            type="button"
                            disabled={busy}
                            onClick={() => handleUpdate(u, 'operator', true)}
                            className="min-h-[38px] inline-flex items-center gap-1.5 rounded-lg bg-blue-700 hover:bg-blue-800 px-3 py-1.5 text-xs font-semibold text-white disabled:opacity-40"
                          >
                            <UserCheck className="w-3.5 h-3.5" />
                            Approve as Operator
                          </button>
                        ) : (
                          <button
                            type="button"
                            disabled={busy || !manageable}
                            onClick={() => handleUpdate(u, u.role, !u.active)}
                            className="min-h-[38px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40"
                          >
                            <Shield className="w-3.5 h-3.5" />
                            {u.active ? 'Disable' : 'Activate'}
                          </button>
                        )}
                      </td>
                    </tr>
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
