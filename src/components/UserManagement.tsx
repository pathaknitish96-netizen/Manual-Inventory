import React, { useState } from 'react';
import { Shield, UserCheck, UserX } from 'lucide-react';
import { updateUserRoleAndStatus } from '../services/inventoryService';
import type { UserProfile, UserRole } from '../types/inventory';

interface UserManagementProps {
  users: UserProfile[];
  currentUid: string;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const UserManagement: React.FC<UserManagementProps> = ({
  users,
  currentUid,
  onNotify,
}) => {
  const [updatingUid, setUpdatingUid] = useState<string | null>(null);

  const handleUpdate = async (
    target: UserProfile,
    nextRole: UserRole,
    nextActive: boolean
  ) => {
    if (target.uid === currentUid && (!nextActive || nextRole !== 'admin')) {
      onNotify({
        type: 'error',
        text: 'You cannot deactivate or demote your own active Admin account.',
      });
      return;
    }
    setUpdatingUid(target.uid);
    try {
      await updateUserRoleAndStatus(
        target.uid,
        nextRole,
        nextActive,
        target.displayName
      );
      onNotify({
        type: 'success',
        text: `Updated ${target.email} (${nextRole}, ${nextActive ? 'Active' : 'Disabled'}).`,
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
        <h2 className="text-xl font-bold text-slate-900">User Roles &amp; Access</h2>
        <p className="text-sm text-slate-500 mt-0.5">
          Manage Admin and Store Operator permissions · {users.length} registered accounts
        </p>
      </div>

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        {users.length === 0 ? (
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
                {users.map((u) => {
                  const busy = updatingUid === u.uid;
                  const isSelf = u.uid === currentUid;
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
                        <select
                          disabled={busy || isSelf}
                          value={u.role}
                          onChange={(e) =>
                            handleUpdate(u, e.target.value as UserRole, u.active)
                          }
                          className="min-h-[38px] rounded-lg border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-800 disabled:bg-slate-100"
                        >
                          <option value="operator">Store Operator</option>
                          <option value="admin">Admin</option>
                        </select>
                      </td>
                      <td className="py-3 px-4">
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
                      </td>
                      <td className="py-3 px-4 text-right">
                        <button
                          type="button"
                          disabled={busy || isSelf}
                          onClick={() => handleUpdate(u, u.role, !u.active)}
                          className="min-h-[38px] inline-flex items-center gap-1.5 rounded-lg border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40"
                        >
                          <Shield className="w-3.5 h-3.5" />
                          {u.active ? 'Disable' : 'Activate'}
                        </button>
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
