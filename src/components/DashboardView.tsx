import React, { useMemo } from 'react';
import {
  ArrowRight,
  BarChart3,
  ClipboardList,
  Fuel,
  Package,
  Truck,
  Users,
} from 'lucide-react';
import { formatCurrency, formatQty } from '../lib/dateFilter';
import {
  isOperatorOrAboveRole,
  type AppTab,
  type DieselIssue,
  type DieselLedger,
  type Employee,
  type EquipmentVehicleMapping,
  type Material,
  type MaterialIssue,
  type UserRole,
} from '../types/inventory';

interface DashboardViewProps {
  materials: Material[];
  materialIssues: MaterialIssue[];
  dieselIssues: DieselIssue[];
  dieselLedger: DieselLedger | null;
  employees: Employee[];
  mappings: EquipmentVehicleMapping[];
  role: UserRole;
  onNavigate: (tab: AppTab) => void;
}

export const DashboardView: React.FC<DashboardViewProps> = ({
  materials,
  materialIssues,
  dieselIssues,
  dieselLedger,
  employees,
  mappings,
  role,
  onNavigate,
}) => {
  const canIssue = isOperatorOrAboveRole(role);
  const stockValuation = useMemo(() => {
    const rated = materials.filter(
      (m) => m.unitRate !== undefined && Number.isFinite(m.unitRate)
    );
    if (rated.length === 0) return null;
    const total = rated.reduce(
      (sum, m) => sum + m.currentStock * (m.unitRate || 0),
      0
    );
    return { total, ratedCount: rated.length };
  }, [materials]);

  const totalDieselLitresIssued = useMemo(
    () => dieselIssues.reduce((sum, d) => sum + d.quantity, 0),
    [dieselIssues]
  );

  const recentTransactions = useMemo(() => {
    const matItems = materialIssues.map((m) => ({
      id: m.id,
      kind: 'Material Issue' as const,
      date: m.transactionDate,
      title: `${m.materialCode} · ${m.materialDescription}`,
      party: `${m.employeeCode} (${m.employeeName})`,
      qtyText: `${formatQty(m.quantity)} ${m.uom}`,
      sortMs: m.createdAt?.toMillis?.() ?? 0,
    }));
    const dieselItems = dieselIssues.map((d) => ({
      id: d.id,
      kind: 'Diesel Issue' as const,
      date: d.transactionDate,
      title: `${d.equipmentNumber} · ${d.vehicleNumber}`,
      party: d.meterReading ? `Meter: ${d.meterReading}` : 'Fuel Issue',
      qtyText: `${formatQty(d.quantity)} L`,
      sortMs: d.createdAt?.toMillis?.() ?? 0,
    }));

    return [...matItems, ...dieselItems]
      .sort((a, b) => {
        if (b.date !== a.date) return b.date.localeCompare(a.date);
        return b.sortMs - a.sortMs;
      })
      .slice(0, 10);
  }, [materialIssues, dieselIssues]);

  return (
    <div className="space-y-6">
      <div>
        <h2 className="text-xl font-bold text-slate-900">Site Store Overview</h2>
        <p className="text-sm text-slate-500 mt-0.5">
          Live EPC site inventory, material issues, and diesel tank balances
        </p>
      </div>

      {/* Primary KPI Grid */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-5 gap-4">
        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Total Material Items</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1.5">
            {materials.length.toLocaleString('en-IN')}
          </p>
          <p className="text-xs text-slate-500 mt-1">
            {materials.filter((m) => m.currentStock > 0).length} in stock
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Material Stock Value</p>
          {stockValuation ? (
            <>
              <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1.5">
                {formatCurrency(stockValuation.total)}
              </p>
              <p className="text-xs text-slate-500 mt-1">
                From {stockValuation.ratedCount} rated items
              </p>
            </>
          ) : (
            <>
              <p className="text-lg font-semibold text-slate-700 mt-2">Rates Not Set</p>
              <p className="text-xs text-slate-500 mt-1">Add unit rates to calculate value</p>
            </>
          )}
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Total Material Issues</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1.5">
            {materialIssues.length.toLocaleString('en-IN')}
          </p>
          <p className="text-xs text-slate-500 mt-1">Recorded issue slips</p>
        </div>

        <div className="bg-white border border-slate-200 rounded-xl p-4">
          <p className="text-xs font-medium text-slate-500">Total Diesel Issues</p>
          <p className="text-2xl font-bold tabular-nums text-slate-900 mt-1.5">
            {dieselIssues.length.toLocaleString('en-IN')}
          </p>
          <p className="text-xs text-slate-500 mt-1 tabular-nums">
            {formatQty(totalDieselLitresIssued)} L dispensed
          </p>
        </div>

        <div className="bg-blue-700 text-white rounded-xl p-4 sm:col-span-2 lg:col-span-1">
          <p className="text-xs font-medium text-blue-100">Available Diesel Balance</p>
          <p className="text-2xl font-bold tabular-nums mt-1.5">
            {formatQty(dieselLedger?.availableBalance ?? 0)} L
          </p>
          <p className="text-xs text-blue-100 mt-1">
            {dieselLedger ? 'Live tank balance' : 'Awaiting opening stock'}
          </p>
        </div>
      </div>

      {/* Quick Access Actions */}
      <div className="bg-white border border-slate-200 rounded-xl p-5">
        <h3 className="text-sm font-semibold text-slate-900 mb-3.5">Quick Access</h3>
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
          {[
            {
              tab: 'material-issue' as AppTab,
              label: canIssue ? 'Issue Material' : 'Material Issues',
              icon: ClipboardList,
              primary: true,
            },
            {
              tab: 'diesel' as AppTab,
              label: canIssue ? 'Issue Diesel' : 'Diesel Ledger',
              icon: Fuel,
              primary: true,
            },
            { tab: 'materials' as AppTab, label: 'Materials', sub: `${materials.length}`, icon: Package },
            { tab: 'employees' as AppTab, label: 'Employees', sub: `${employees.length}`, icon: Users },
            { tab: 'equipment' as AppTab, label: 'Equip & Vehicles', sub: `${mappings.length}`, icon: Truck },
            { tab: 'reports' as AppTab, label: 'Reports & Excel', icon: BarChart3 },
          ].map((item) => {
            const Icon = item.icon;
            return (
              <button
                key={item.tab}
                type="button"
                onClick={() => onNavigate(item.tab)}
                className={`min-h-[68px] rounded-xl border p-3.5 text-left flex flex-col justify-between transition-colors ${
                  item.primary
                    ? 'border-blue-200 bg-blue-50/70 hover:bg-blue-100/70 text-blue-900'
                    : 'border-slate-200 bg-white hover:bg-slate-50 text-slate-900'
                }`}
              >
                <div className="flex items-center justify-between w-full">
                  <Icon className={`w-4 h-4 ${item.primary ? 'text-blue-700' : 'text-slate-600'}`} />
                  <ArrowRight className="w-3.5 h-3.5 text-slate-400" />
                </div>
                <div className="mt-2">
                  <span className="text-xs font-semibold block truncate">{item.label}</span>
                  {item.sub && (
                    <span className="text-[11px] text-slate-500 tabular-nums">{item.sub} records</span>
                  )}
                </div>
              </button>
            );
          })}
        </div>
      </div>

      {/* Recent Transactions */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
          <h3 className="text-base font-semibold text-slate-900">Recent Transactions</h3>
          <button
            type="button"
            onClick={() => onNavigate('reports')}
            className="text-xs font-semibold text-blue-700 hover:text-blue-800 whitespace-nowrap"
          >
            View All Reports
          </button>
        </div>

        {recentTransactions.length === 0 ? (
          <div className="p-10 text-center text-sm text-slate-500">
            No transactions recorded yet. Issue material or diesel to see live activity here.
          </div>
        ) : (
          <div className="divide-y divide-slate-100">
            {recentTransactions.map((tx) => (
              <div
                key={tx.id}
                className="px-5 py-3.5 flex flex-col sm:flex-row sm:items-center sm:justify-between gap-1.5 hover:bg-slate-50/70"
              >
                <div className="min-w-0">
                  <p className="text-sm font-medium text-slate-900 truncate">{tx.title}</p>
                  <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 mt-0.5">
                    <span>{tx.kind}</span>
                    <span aria-hidden="true">·</span>
                    <span className="tabular-nums">{tx.date}</span>
                    <span aria-hidden="true">·</span>
                    <span className="truncate">{tx.party}</span>
                  </div>
                </div>
                <span className="text-sm font-semibold tabular-nums text-blue-800 whitespace-nowrap">
                  {tx.qtyText}
                </span>
              </div>
            ))}
          </div>
        )}
      </div>
    </div>
  );
};
