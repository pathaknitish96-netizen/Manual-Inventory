import React, { useMemo, useState } from 'react';
import type { User } from 'firebase/auth';
import { Edit2, Plus, Search, Trash2, Upload, Users, X } from 'lucide-react';
import { addEmployee, deleteEmployee, updateEmployee } from '../services/inventoryService';
import {
  isAdminOrAboveRole,
  isOperatorOrAboveRole,
  SCHEMA_LIMITS,
  type Employee,
  type UserRole,
} from '../types/inventory';

interface EmployeeMasterProps {
  employees: Employee[];
  user: User;
  role: UserRole;
  onGoToImport?: () => void;
  onNotify: (msg: { type: 'success' | 'error'; text: string }) => void;
}

export const EmployeeMaster: React.FC<EmployeeMasterProps> = ({
  employees,
  user,
  role,
  onGoToImport,
  onNotify,
}) => {
  const isAdmin = isAdminOrAboveRole(role);
  const canEdit = isOperatorOrAboveRole(role);
  const [search, setSearch] = useState('');
  const [editing, setEditing] = useState<Employee | null>(null);
  const [showForm, setShowForm] = useState(false);

  const [employeeCode, setEmployeeCode] = useState('');
  const [employeeName, setEmployeeName] = useState('');
  const [department, setDepartment] = useState('');
  const [submitting, setSubmitting] = useState(false);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    const sorted = [...employees].sort((a, b) =>
      a.employeeCode.localeCompare(b.employeeCode)
    );
    if (!q) return sorted;
    return sorted.filter(
      (e) =>
        e.employeeCode.toLowerCase().includes(q) ||
        e.employeeName.toLowerCase().includes(q) ||
        e.department.toLowerCase().includes(q)
    );
  }, [employees, search]);

  const openAdd = () => {
    setEditing(null);
    setEmployeeCode('');
    setEmployeeName('');
    setDepartment('');
    setShowForm(true);
  };

  const openEdit = (emp: Employee) => {
    setEditing(emp);
    setEmployeeCode(emp.employeeCode);
    setEmployeeName(emp.employeeName);
    setDepartment(emp.department);
    setShowForm(true);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (submitting) return;
    setSubmitting(true);
    try {
      if (editing) {
        await updateEmployee(editing, { employeeCode, employeeName, department });
        onNotify({ type: 'success', text: `Updated employee ${employeeCode.trim()}.` });
      } else {
        await addEmployee({ employeeCode, employeeName, department }, user.uid);
        onNotify({ type: 'success', text: `Added employee ${employeeCode.trim()}.` });
      }
      setShowForm(false);
      setEditing(null);
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to save employee.',
      });
    } finally {
      setSubmitting(false);
    }
  };

  const handleDelete = async (emp: Employee) => {
    if (!isAdmin) {
      onNotify({ type: 'error', text: 'Only Administrators can delete employee records.' });
      return;
    }
    try {
      await deleteEmployee(emp);
      onNotify({ type: 'success', text: `Deleted employee ${emp.employeeCode}.` });
    } catch (err) {
      onNotify({
        type: 'error',
        text: err instanceof Error ? err.message : 'Failed to delete employee.',
      });
    }
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Employee Master</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            Duplicate Employee Codes are automatically blocked · {employees.length} records
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2">
          {canEdit && onGoToImport && (
            <button
              type="button"
              onClick={onGoToImport}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-slate-300 bg-white hover:bg-slate-50 px-3.5 py-2 text-sm font-medium text-slate-700 transition-colors whitespace-nowrap shrink-0"
            >
              <Upload className="w-4 h-4" />
              <span>Excel Import</span>
            </button>
          )}
          {canEdit && (
            <button
              type="button"
              onClick={openAdd}
              className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-sm font-medium text-white transition-colors whitespace-nowrap shrink-0"
            >
              <Plus className="w-4 h-4" />
              <span>Add Employee</span>
            </button>
          )}
        </div>
      </div>

      {showForm && canEdit && (
        <form
          onSubmit={handleSubmit}
          className="bg-white border border-blue-200 rounded-xl p-5 space-y-4 shadow-xs"
        >
          <div className="flex items-center justify-between">
            <h3 className="text-base font-semibold text-slate-900">
              {editing ? `Edit Employee (${editing.employeeCode})` : 'New Employee Record'}
            </h3>
            <button
              type="button"
              onClick={() => setShowForm(false)}
              className="p-2 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
              aria-label="Close form"
            >
              <X className="w-4 h-4" />
            </button>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
            <div>
              <label htmlFor="emp-code" className="block text-sm font-medium text-slate-700 mb-1">
                Employee Code <span className="text-red-600">*</span>
              </label>
              <input
                id="emp-code"
                type="text"
                required
                maxLength={SCHEMA_LIMITS.CODE_MAX}
                value={employeeCode}
                onChange={(e) => setEmployeeCode(e.target.value)}
                placeholder="e.g. EMP-101"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm font-mono focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="emp-name" className="block text-sm font-medium text-slate-700 mb-1">
                Employee Name <span className="text-red-600">*</span>
              </label>
              <input
                id="emp-name"
                type="text"
                required
                maxLength={SCHEMA_LIMITS.NAME_MAX}
                value={employeeName}
                onChange={(e) => setEmployeeName(e.target.value)}
                placeholder="Full name"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>

            <div>
              <label htmlFor="emp-dept" className="block text-sm font-medium text-slate-700 mb-1">
                Department <span className="text-red-600">*</span>
              </label>
              <input
                id="emp-dept"
                type="text"
                required
                maxLength={SCHEMA_LIMITS.DEPT_MAX}
                value={department}
                onChange={(e) => setDepartment(e.target.value)}
                placeholder="e.g. Civil / Mechanical / Piping"
                className="w-full min-h-[44px] rounded-lg border border-slate-300 px-3.5 py-2 text-sm focus:border-blue-600 focus:outline-none"
              />
            </div>
          </div>

          <div className="flex items-center justify-end gap-3 pt-1">
            <button
              type="button"
              onClick={() => setShowForm(false)}
              className="min-h-[44px] px-4 py-2 rounded-lg border border-slate-300 text-sm font-medium text-slate-700 hover:bg-slate-50"
            >
              Cancel
            </button>
            <button
              type="submit"
              disabled={submitting}
              className="min-h-[44px] px-5 py-2 rounded-lg bg-blue-700 hover:bg-blue-800 disabled:bg-blue-400 text-sm font-semibold text-white transition-colors"
            >
              {submitting ? 'Saving...' : editing ? 'Save Changes' : 'Create Employee'}
            </button>
          </div>
        </form>
      )}

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="p-3.5 border-b border-slate-200 bg-slate-50/70">
          <div className="relative max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Search by employee code, name, or department..."
              className="w-full min-h-[42px] rounded-lg border border-slate-300 bg-white pl-10 pr-4 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none"
            />
          </div>
        </div>

        {filtered.length === 0 ? (
          <div className="p-10 text-center">
            <Users className="w-9 h-9 text-slate-300 mx-auto mb-2.5" />
            <p className="text-sm font-medium text-slate-700">
              {employees.length === 0 ? 'No employees recorded yet' : 'No matching employees'}
            </p>
            <p className="text-xs text-slate-500 mt-1">
              {employees.length === 0
                ? 'Add site staff manually to enable Employee selection during Material Issue.'
                : 'Try adjusting your search query.'}
            </p>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                  <th className="py-3 px-4">Employee Code</th>
                  <th className="py-3 px-4">Employee Name</th>
                  <th className="py-3 px-4">Department</th>
                  {canEdit && <th className="py-3 px-4 text-right">Actions</th>}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 text-sm">
                {filtered.map((emp) => (
                  <tr key={emp.id} className="hover:bg-slate-50/80">
                    <td className="py-3 px-4 font-mono font-medium text-blue-800 whitespace-nowrap">
                      {emp.employeeCode}
                    </td>
                    <td className="py-3 px-4 font-medium text-slate-900">{emp.employeeName}</td>
                    <td className="py-3 px-4 text-slate-600">{emp.department}</td>
                    {canEdit && (
                      <td className="py-3 px-4 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => openEdit(emp)}
                            className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg text-slate-600 hover:bg-blue-50 hover:text-blue-700 transition-colors"
                            title="Edit employee"
                          >
                            <Edit2 className="w-4 h-4" />
                          </button>
                          {isAdmin && (
                            <button
                              type="button"
                              onClick={() => handleDelete(emp)}
                              className="min-h-[38px] min-w-[38px] inline-flex items-center justify-center rounded-lg text-slate-500 hover:bg-red-50 hover:text-red-700 transition-colors"
                              title="Delete employee"
                            >
                              <Trash2 className="w-4 h-4" />
                            </button>
                          )}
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
  );
};
