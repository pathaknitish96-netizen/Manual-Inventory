import React, { useMemo, useState } from 'react';
import { Download, FileSpreadsheet } from 'lucide-react';
import * as XLSX from 'xlsx';
import {
  createDefaultDateFilter,
  describeDateFilter,
  formatCurrency,
  formatQty,
  matchesDateFilter,
  todayISO,
} from '../lib/dateFilter';
import type {
  DateFilterState,
  DieselIssue,
  Material,
  MaterialIssue,
  StockMovement,
} from '../types/inventory';
import { DateFilterBar } from './DateFilterBar';

type ReportKind =
  | 'material-issue'
  | 'diesel-issue'
  | 'material-stock'
  | 'employee-issue'
  | 'equipment-diesel'
  | 'vehicle-diesel';

interface ReportsViewProps {
  materials: Material[];
  materialIssues: MaterialIssue[];
  stockMovements: StockMovement[];
  dieselIssues: DieselIssue[];
}

const REPORT_TABS: { id: ReportKind; label: string }[] = [
  { id: 'material-issue', label: 'Material Issue' },
  { id: 'diesel-issue', label: 'Diesel Issue' },
  { id: 'material-stock', label: 'Material Stock' },
  { id: 'employee-issue', label: 'Employee-wise Issue' },
  { id: 'equipment-diesel', label: 'Equipment-wise Diesel' },
  { id: 'vehicle-diesel', label: 'Vehicle-wise Diesel' },
];

export const ReportsView: React.FC<ReportsViewProps> = ({
  materials,
  materialIssues,
  stockMovements,
  dieselIssues,
}) => {
  const [reportKind, setReportKind] = useState<ReportKind>('material-issue');
  const [dateFilter, setDateFilter] = useState<DateFilterState>(() =>
    createDefaultDateFilter()
  );

  const filteredMatIssues = useMemo(
    () =>
      materialIssues
        .filter((r) => matchesDateFilter(r.transactionDate, dateFilter))
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [materialIssues, dateFilter]
  );

  const filteredDieselIssues = useMemo(
    () =>
      dieselIssues
        .filter((r) => matchesDateFilter(r.transactionDate, dateFilter))
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [dieselIssues, dateFilter]
  );

  const materialStockRows = useMemo(() => {
    return [...materials]
      .sort((a, b) => a.materialCode.localeCompare(b.materialCode))
      .map((mat) => {
        const periodIssued = filteredMatIssues
          .filter((i) => i.materialId === mat.id)
          .reduce((sum, i) => sum + i.quantity, 0);
        const periodAdded = stockMovements
          .filter(
            (m) =>
              m.materialId === mat.id &&
              matchesDateFilter(m.transactionDate, dateFilter)
          )
          .reduce((sum, m) => sum + m.quantityDelta, 0);
        return {
          materialCode: mat.materialCode,
          description: mat.description,
          uom: mat.uom,
          storageLocation: mat.storageLocation || '',
          openingStock: mat.openingStock,
          periodAdditions: periodAdded,
          periodIssued,
          currentStock: mat.currentStock,
          unitRate: mat.unitRate,
          stockValue:
            mat.unitRate !== undefined ? mat.currentStock * mat.unitRate : undefined,
        };
      });
  }, [materials, filteredMatIssues, stockMovements, dateFilter]);

  const employeeIssueRows = useMemo(() => {
    const map = new Map<
      string,
      {
        employeeCode: string;
        employeeName: string;
        department: string;
        issueCount: number;
        totalQty: number;
        uomBreakdown: Map<string, number>;
        lastDate: string;
      }
    >();

    for (const row of filteredMatIssues) {
      const existing = map.get(row.employeeId) || {
        employeeCode: row.employeeCode,
        employeeName: row.employeeName,
        department: row.department,
        issueCount: 0,
        totalQty: 0,
        uomBreakdown: new Map<string, number>(),
        lastDate: row.transactionDate,
      };
      existing.issueCount += 1;
      existing.totalQty += row.quantity;
      existing.uomBreakdown.set(
        row.uom,
        (existing.uomBreakdown.get(row.uom) || 0) + row.quantity
      );
      if (row.transactionDate > existing.lastDate) {
        existing.lastDate = row.transactionDate;
      }
      map.set(row.employeeId, existing);
    }

    return Array.from(map.values())
      .map((e) => ({
        ...e,
        summaryText: Array.from(e.uomBreakdown.entries())
          .map(([uom, qty]) => `${formatQty(qty)} ${uom}`)
          .join(', '),
      }))
      .sort((a, b) => a.employeeCode.localeCompare(b.employeeCode));
  }, [filteredMatIssues]);

  const equipmentDieselRows = useMemo(() => {
    const map = new Map<
      string,
      {
        equipmentNumber: string;
        vehicleNumber: string;
        issueCount: number;
        totalLitres: number;
        lastDate: string;
        lastMeter: string;
      }
    >();

    for (const row of filteredDieselIssues) {
      const existing = map.get(row.equipmentNumber) || {
        equipmentNumber: row.equipmentNumber,
        vehicleNumber: row.vehicleNumber,
        issueCount: 0,
        totalLitres: 0,
        lastDate: row.transactionDate,
        lastMeter: row.meterReading || '',
      };
      existing.issueCount += 1;
      existing.totalLitres += row.quantity;
      if (row.transactionDate >= existing.lastDate) {
        existing.lastDate = row.transactionDate;
        if (row.meterReading) existing.lastMeter = row.meterReading;
      }
      map.set(row.equipmentNumber, existing);
    }

    return Array.from(map.values()).sort((a, b) =>
      a.equipmentNumber.localeCompare(b.equipmentNumber)
    );
  }, [filteredDieselIssues]);

  const vehicleDieselRows = useMemo(() => {
    const map = new Map<
      string,
      {
        vehicleNumber: string;
        equipmentNumber: string;
        issueCount: number;
        totalLitres: number;
        lastDate: string;
        lastMeter: string;
      }
    >();

    for (const row of filteredDieselIssues) {
      const existing = map.get(row.vehicleNumber) || {
        vehicleNumber: row.vehicleNumber,
        equipmentNumber: row.equipmentNumber,
        issueCount: 0,
        totalLitres: 0,
        lastDate: row.transactionDate,
        lastMeter: row.meterReading || '',
      };
      existing.issueCount += 1;
      existing.totalLitres += row.quantity;
      if (row.transactionDate >= existing.lastDate) {
        existing.lastDate = row.transactionDate;
        if (row.meterReading) existing.lastMeter = row.meterReading;
      }
      map.set(row.vehicleNumber, existing);
    }

    return Array.from(map.values()).sort((a, b) =>
      a.vehicleNumber.localeCompare(b.vehicleNumber)
    );
  }, [filteredDieselIssues]);

  const handleDownloadExcel = () => {
    let rows: Record<string, string | number>[] = [];
    let sheetName = 'Report';

    switch (reportKind) {
      case 'material-issue':
        sheetName = 'Material Issues';
        rows = filteredMatIssues.map((r) => ({
          'Transaction Date': r.transactionDate,
          'Employee Code': r.employeeCode,
          'Employee Name': r.employeeName,
          Department: r.department,
          'Material Code': r.materialCode,
          'Material Description': r.materialDescription,
          'Issued Quantity': r.quantity,
          UOM: r.uom,
          'Balance After': r.balanceAfter,
          Remarks: r.remarks,
          'Issued By': r.issuedByEmail,
        }));
        break;
      case 'diesel-issue':
        sheetName = 'Diesel Issues';
        rows = filteredDieselIssues.map((r) => ({
          'Transaction Date': r.transactionDate,
          'Equipment Number': r.equipmentNumber,
          'Vehicle Number': r.vehicleNumber,
          'Diesel Quantity (L)': r.quantity,
          'Balance After (L)': r.balanceAfter,
          'Meter / KM Reading': r.meterReading,
          Remarks: r.remarks,
          'Issued By': r.issuedByEmail,
        }));
        break;
      case 'material-stock':
        sheetName = 'Material Stock';
        rows = materialStockRows.map((r) => ({
          'Material Code': r.materialCode,
          Description: r.description,
          UOM: r.uom,
          'Storage Location': r.storageLocation,
          'Opening Stock': r.openingStock,
          'Period Adjustments': r.periodAdditions,
          'Period Issued': r.periodIssued,
          'Current Available Stock': r.currentStock,
          'Unit Rate': r.unitRate ?? '',
          'Stock Value': r.stockValue ?? '',
        }));
        break;
      case 'employee-issue':
        sheetName = 'Employee Wise Issues';
        rows = employeeIssueRows.map((r) => ({
          'Employee Code': r.employeeCode,
          'Employee Name': r.employeeName,
          Department: r.department,
          'Total Issue Slips': r.issueCount,
          'Quantity Summary': r.summaryText,
          'Last Issue Date': r.lastDate,
        }));
        break;
      case 'equipment-diesel':
        sheetName = 'Equipment Wise Diesel';
        rows = equipmentDieselRows.map((r) => ({
          'Equipment Number': r.equipmentNumber,
          'Linked Vehicle Number': r.vehicleNumber,
          'Total Issues': r.issueCount,
          'Total Diesel (L)': r.totalLitres,
          'Last Meter / KM': r.lastMeter,
          'Last Issue Date': r.lastDate,
        }));
        break;
      case 'vehicle-diesel':
        sheetName = 'Vehicle Wise Diesel';
        rows = vehicleDieselRows.map((r) => ({
          'Vehicle Number': r.vehicleNumber,
          'Linked Equipment Number': r.equipmentNumber,
          'Total Issues': r.issueCount,
          'Total Diesel (L)': r.totalLitres,
          'Last Meter / KM': r.lastMeter,
          'Last Issue Date': r.lastDate,
        }));
        break;
    }

    const ws = XLSX.utils.json_to_sheet(rows.length > 0 ? rows : [{ Status: 'No records found for selected filter' }]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, `Manual_Inventory_${reportKind}_${todayISO()}.xlsx`);
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Reports &amp; Excel Export</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            {describeDateFilter(dateFilter)} · Real-time store ledgers
          </p>
        </div>

        <button
          type="button"
          onClick={handleDownloadExcel}
          className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-sm font-medium text-white transition-colors whitespace-nowrap shrink-0"
        >
          <Download className="w-4 h-4" />
          <span>Download Excel (.xlsx)</span>
        </button>
      </div>

      {/* Report Type Selector */}
      <div className="flex flex-wrap items-center gap-1.5 p-1.5 bg-white border border-slate-200 rounded-xl">
        {REPORT_TABS.map((tab) => (
          <button
            key={tab.id}
            type="button"
            onClick={() => setReportKind(tab.id)}
            className={`min-h-[38px] px-3.5 py-1.5 text-xs font-medium rounded-lg transition-colors whitespace-nowrap shrink-0 ${
              reportKind === tab.id
                ? 'bg-blue-700 text-white'
                : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
            }`}
          >
            {tab.label}
          </button>
        ))}
      </div>

      <DateFilterBar filter={dateFilter} onChange={setDateFilter} />

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        {reportKind === 'material-issue' && (
          <div className="overflow-x-auto">
            {filteredMatIssues.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">Employee</th>
                    <th className="py-3 px-4">Material</th>
                    <th className="py-3 px-4 text-right">Qty</th>
                    <th className="py-3 px-4 text-right">Balance After</th>
                    <th className="py-3 px-4">Remarks</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredMatIssues.map((r) => (
                    <tr key={r.id} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 tabular-nums whitespace-nowrap">{r.transactionDate}</td>
                      <td className="py-3 px-4">
                        <span className="font-medium text-slate-900">{r.employeeName}</span>
                        <span className="block text-xs text-slate-500 font-mono">
                          {r.employeeCode} · {r.department}
                        </span>
                      </td>
                      <td className="py-3 px-4">
                        <span className="font-mono font-medium text-blue-800">{r.materialCode}</span>
                        <span className="block text-xs text-slate-600">{r.materialDescription}</span>
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums font-semibold">
                        {formatQty(r.quantity)} {r.uom}
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                        {formatQty(r.balanceAfter)} {r.uom}
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-600">{r.remarks || '—'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'diesel-issue' && (
          <div className="overflow-x-auto">
            {filteredDieselIssues.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">Equipment</th>
                    <th className="py-3 px-4">Vehicle</th>
                    <th className="py-3 px-4 text-right">Qty (L)</th>
                    <th className="py-3 px-4 text-right">Balance After (L)</th>
                    <th className="py-3 px-4">Meter / KM</th>
                    <th className="py-3 px-4">Remarks</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredDieselIssues.map((r) => (
                    <tr key={r.id} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 tabular-nums whitespace-nowrap">{r.transactionDate}</td>
                      <td className="py-3 px-4 font-mono font-semibold text-blue-800">{r.equipmentNumber}</td>
                      <td className="py-3 px-4 font-mono font-medium text-slate-900">{r.vehicleNumber}</td>
                      <td className="py-3 px-4 text-right tabular-nums font-semibold">{formatQty(r.quantity)} L</td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-600">{formatQty(r.balanceAfter)} L</td>
                      <td className="py-3 px-4 tabular-nums text-slate-600">{r.meterReading || '—'}</td>
                      <td className="py-3 px-4 text-xs text-slate-600">{r.remarks || '—'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'material-stock' && (
          <div className="overflow-x-auto">
            {materialStockRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Material Code</th>
                    <th className="py-3 px-4">Description</th>
                    <th className="py-3 px-4">Location</th>
                    <th className="py-3 px-4 text-right">Opening</th>
                    <th className="py-3 px-4 text-right">Period Adj.</th>
                    <th className="py-3 px-4 text-right">Period Issued</th>
                    <th className="py-3 px-4 text-right">Available</th>
                    <th className="py-3 px-4 text-right">Value</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {materialStockRows.map((r) => (
                    <tr key={r.materialCode} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-medium text-blue-800 whitespace-nowrap">
                        {r.materialCode}
                      </td>
                      <td className="py-3 px-4 text-slate-900">{r.description}</td>
                      <td className="py-3 px-4 text-slate-600">{r.storageLocation || '—'}</td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                        {formatQty(r.openingStock)} {r.uom}
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                        {r.periodAdditions >= 0 ? `+${formatQty(r.periodAdditions)}` : formatQty(r.periodAdditions)}
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                        {formatQty(r.periodIssued)} {r.uom}
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums font-semibold text-slate-900">
                        {formatQty(r.currentStock)} {r.uom}
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-700">
                        {r.stockValue !== undefined ? formatCurrency(r.stockValue) : '—'}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'employee-issue' && (
          <div className="overflow-x-auto">
            {employeeIssueRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Employee Code</th>
                    <th className="py-3 px-4">Employee Name</th>
                    <th className="py-3 px-4">Department</th>
                    <th className="py-3 px-4 text-right">Issue Slips</th>
                    <th className="py-3 px-4">Issued Quantities</th>
                    <th className="py-3 px-4">Last Issue Date</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {employeeIssueRows.map((r) => (
                    <tr key={r.employeeCode} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-medium text-blue-800">{r.employeeCode}</td>
                      <td className="py-3 px-4 font-medium text-slate-900">{r.employeeName}</td>
                      <td className="py-3 px-4 text-slate-600">{r.department}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{r.issueCount}</td>
                      <td className="py-3 px-4 tabular-nums font-medium text-slate-900">{r.summaryText}</td>
                      <td className="py-3 px-4 tabular-nums text-slate-600">{r.lastDate}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'equipment-diesel' && (
          <div className="overflow-x-auto">
            {equipmentDieselRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Equipment Number</th>
                    <th className="py-3 px-4">Linked Vehicle</th>
                    <th className="py-3 px-4 text-right">Issues</th>
                    <th className="py-3 px-4 text-right">Total Diesel (L)</th>
                    <th className="py-3 px-4">Last Meter / KM</th>
                    <th className="py-3 px-4">Last Issue Date</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {equipmentDieselRows.map((r) => (
                    <tr key={r.equipmentNumber} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-semibold text-blue-800">{r.equipmentNumber}</td>
                      <td className="py-3 px-4 font-mono text-slate-900">{r.vehicleNumber}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{r.issueCount}</td>
                      <td className="py-3 px-4 text-right tabular-nums font-semibold text-slate-900">
                        {formatQty(r.totalLitres)} L
                      </td>
                      <td className="py-3 px-4 tabular-nums text-slate-600">{r.lastMeter || '—'}</td>
                      <td className="py-3 px-4 tabular-nums text-slate-600">{r.lastDate}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'vehicle-diesel' && (
          <div className="overflow-x-auto">
            {vehicleDieselRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Vehicle Number</th>
                    <th className="py-3 px-4">Linked Equipment</th>
                    <th className="py-3 px-4 text-right">Issues</th>
                    <th className="py-3 px-4 text-right">Total Diesel (L)</th>
                    <th className="py-3 px-4">Last Meter / KM</th>
                    <th className="py-3 px-4">Last Issue Date</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {vehicleDieselRows.map((r) => (
                    <tr key={r.vehicleNumber} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-semibold text-blue-800">{r.vehicleNumber}</td>
                      <td className="py-3 px-4 font-mono text-slate-900">{r.equipmentNumber}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{r.issueCount}</td>
                      <td className="py-3 px-4 text-right tabular-nums font-semibold text-slate-900">
                        {formatQty(r.totalLitres)} L
                      </td>
                      <td className="py-3 px-4 tabular-nums text-slate-600">{r.lastMeter || '—'}</td>
                      <td className="py-3 px-4 tabular-nums text-slate-600">{r.lastDate}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}
      </div>
    </div>
  );
};

const EmptyReport: React.FC = () => (
  <div className="p-10 text-center">
    <FileSpreadsheet className="w-9 h-9 text-slate-300 mx-auto mb-2" />
    <p className="text-sm font-medium text-slate-700">No records for this date filter</p>
    <p className="text-xs text-slate-500 mt-1">Try switching to Show All or selecting a wider date range.</p>
  </div>
);
