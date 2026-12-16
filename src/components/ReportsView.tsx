import React, { useMemo, useState } from 'react';
import ExcelJS from 'exceljs';
import { Clock, Download, Filter, Layers } from 'lucide-react';
import {
  createDefaultDateFilter,
  describeDateFilter,
  formatCurrency,
  formatQty,
  matchesDateFilter,
  roundQty,
  todayISO,
} from '../lib/dateFilter';
import { calculateDieselBalanceFormula } from '../lib/temporaryInventory';
import type {
  DateFilterState,
  DieselCreditNoteRecord,
  DieselIssue,
  DieselLedger,
  DieselStockEntry,
  EquipmentVehicleMapping,
} from '../types/inventory';
import { DateFilterBar } from './DateFilterBar';

type DieselReportKind =
  | 'daily-receipt'
  | 'daily-issue'
  | 'equipment-consumption'
  | 'vehicle-consumption'
  | 'monthly-receipt'
  | 'monthly-issue'
  | 'credit-note'
  | 'balance-summary';

interface ReportsViewProps {
  dieselLedger: DieselLedger | null;
  dieselStockEntries: DieselStockEntry[];
  dieselIssues: DieselIssue[];
  creditNotes: DieselCreditNoteRecord[];
  mappings: EquipmentVehicleMapping[];
  isTemporaryMode: boolean;
  hasTemporaryData: boolean;
}

const REPORT_TABS: { id: DieselReportKind; label: string }[] = [
  { id: 'daily-receipt', label: 'Daily Receipt Report' },
  { id: 'daily-issue', label: 'Daily Issue Report' },
  { id: 'equipment-consumption', label: 'Equipment-wise Consumption' },
  { id: 'vehicle-consumption', label: 'Vehicle-wise Consumption' },
  { id: 'monthly-receipt', label: 'Monthly Receipt Summary' },
  { id: 'monthly-issue', label: 'Monthly Issue Summary' },
  { id: 'credit-note', label: 'Credit Note Summary' },
  { id: 'balance-summary', label: 'Diesel Balance Summary' },
];

function styleReportHeader(row: ExcelJS.Row) {
  row.height = 24;
  row.eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, size: 11 };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF1D4ED8' },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
  });
}

function appendSheetFromObjects(
  wb: ExcelJS.Workbook,
  sheetName: string,
  rows: Record<string, string | number>[]
) {
  const ws = wb.addWorksheet(sheetName.slice(0, 31));
  if (rows.length === 0) {
    ws.columns = [{ header: 'Status', key: 'status', width: 34 }];
    styleReportHeader(ws.getRow(1));
    ws.addRow({ status: 'No records found for selected filters' });
    return;
  }
  const headers = Object.keys(rows[0]);
  ws.columns = headers.map((h) => ({
    header: h,
    key: h,
    width: Math.max(14, Math.min(34, h.length + 6)),
  }));
  styleReportHeader(ws.getRow(1));
  for (const r of rows) {
    ws.addRow(r);
  }
}

async function saveWorkbookFile(wb: ExcelJS.Workbook, fileName: string) {
  const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
  const blob = new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  URL.revokeObjectURL(url);
}

export const ReportsView: React.FC<ReportsViewProps> = ({
  dieselLedger,
  dieselStockEntries,
  dieselIssues,
  creditNotes,
  mappings,
  isTemporaryMode,
  hasTemporaryData,
}) => {
  const [reportKind, setReportKind] = useState<DieselReportKind>('daily-receipt');
  const [dateFilter, setDateFilter] = useState<DateFilterState>(() =>
    createDefaultDateFilter()
  );
  const [equipmentFilter, setEquipmentFilter] = useState('ALL');
  const [exporting, setExporting] = useState(false);

  const equipmentOptions = useMemo(() => {
    const set = new Set<string>();
    for (const m of mappings) {
      if (m.equipmentNumber) set.add(m.equipmentNumber);
    }
    for (const i of dieselIssues) {
      if (i.equipmentNumber) set.add(i.equipmentNumber);
    }
    return Array.from(set).sort((a, b) => a.localeCompare(b));
  }, [mappings, dieselIssues]);

  const filteredEntries = useMemo(
    () =>
      dieselStockEntries
        .filter((e) => matchesDateFilter(e.transactionDate, dateFilter))
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [dieselStockEntries, dateFilter]
  );

  const filteredIssues = useMemo(
    () =>
      dieselIssues
        .filter((i) => matchesDateFilter(i.transactionDate, dateFilter))
        .filter((i) => equipmentFilter === 'ALL' || i.equipmentNumber === equipmentFilter)
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [dieselIssues, dateFilter, equipmentFilter]
  );

  const filteredCreditNotes = useMemo(
    () =>
      creditNotes
        .filter((c) => matchesDateFilter(c.transactionDate, dateFilter))
        .sort((a, b) => b.transactionDate.localeCompare(a.transactionDate)),
    [creditNotes, dateFilter]
  );

  const balanceFormula = useMemo(
    () =>
      calculateDieselBalanceFormula(
        filteredEntries,
        filteredIssues,
        filteredCreditNotes,
        dateFilter.mode === 'all' && equipmentFilter === 'ALL' ? dieselLedger : null
      ),
    [
      filteredEntries,
      filteredIssues,
      filteredCreditNotes,
      dateFilter.mode,
      equipmentFilter,
      dieselLedger,
    ]
  );

  // 1. Daily Receipt totals by date
  const dailyReceiptGroups = useMemo(() => {
    const map = new Map<
      string,
      { date: string; count: number; totalQty: number; openingQty: number; receiptQty: number }
    >();
    for (const e of filteredEntries) {
      const cur = map.get(e.transactionDate) || {
        date: e.transactionDate,
        count: 0,
        totalQty: 0,
        openingQty: 0,
        receiptQty: 0,
      };
      cur.count += 1;
      cur.totalQty = roundQty(cur.totalQty + Number(e.quantity || 0));
      if (e.entryType === 'opening') {
        cur.openingQty = roundQty(cur.openingQty + Number(e.quantity || 0));
      } else {
        cur.receiptQty = roundQty(cur.receiptQty + Number(e.quantity || 0));
      }
      map.set(e.transactionDate, cur);
    }
    return Array.from(map.values()).sort((a, b) => b.date.localeCompare(a.date));
  }, [filteredEntries]);

  // 2. Daily Issue totals by date
  const dailyIssueGroups = useMemo(() => {
    const map = new Map<
      string,
      { date: string; count: number; equipmentCount: number; totalLitres: number; _eqs: Set<string> }
    >();
    for (const i of filteredIssues) {
      const cur = map.get(i.transactionDate) || {
        date: i.transactionDate,
        count: 0,
        equipmentCount: 0,
        totalLitres: 0,
        _eqs: new Set<string>(),
      };
      cur.count += 1;
      cur.totalLitres = roundQty(cur.totalLitres + Number(i.quantity || 0));
      if (i.equipmentNumber) cur._eqs.add(i.equipmentNumber);
      cur.equipmentCount = cur._eqs.size;
      map.set(i.transactionDate, cur);
    }
    return Array.from(map.values())
      .map(({ _eqs: _, ...rest }) => rest)
      .sort((a, b) => b.date.localeCompare(a.date));
  }, [filteredIssues]);

  // 3. Equipment-wise Consumption
  const equipmentConsumptionRows = useMemo(() => {
    const map = new Map<
      string,
      {
        equipmentNumber: string;
        vehicleNumber: string;
        issueCount: number;
        totalLitres: number;
        lastMeter: string;
        lastDate: string;
      }
    >();
    for (const row of filteredIssues) {
      const key = row.equipmentNumber || 'Unknown';
      const cur = map.get(key) || {
        equipmentNumber: row.equipmentNumber,
        vehicleNumber: row.vehicleNumber || '—',
        issueCount: 0,
        totalLitres: 0,
        lastMeter: row.meterReading || '',
        lastDate: row.transactionDate,
      };
      cur.issueCount += 1;
      cur.totalLitres = roundQty(cur.totalLitres + Number(row.quantity || 0));
      if (row.transactionDate >= cur.lastDate) {
        cur.lastDate = row.transactionDate;
        if (row.meterReading) cur.lastMeter = row.meterReading;
        if (row.vehicleNumber) cur.vehicleNumber = row.vehicleNumber;
      }
      map.set(key, cur);
    }
    return Array.from(map.values()).sort((a, b) => b.totalLitres - a.totalLitres);
  }, [filteredIssues]);

  // 4. Vehicle-wise Consumption
  const vehicleConsumptionRows = useMemo(() => {
    const map = new Map<
      string,
      {
        vehicleNumber: string;
        equipmentNumber: string;
        issueCount: number;
        totalLitres: number;
        lastMeter: string;
        lastDate: string;
      }
    >();
    for (const row of filteredIssues) {
      const key = row.vehicleNumber || `UNLINKED:${row.equipmentNumber}`;
      const cur = map.get(key) || {
        vehicleNumber: row.vehicleNumber || '—',
        equipmentNumber: row.equipmentNumber,
        issueCount: 0,
        totalLitres: 0,
        lastMeter: row.meterReading || '',
        lastDate: row.transactionDate,
      };
      cur.issueCount += 1;
      cur.totalLitres = roundQty(cur.totalLitres + Number(row.quantity || 0));
      if (row.transactionDate >= cur.lastDate) {
        cur.lastDate = row.transactionDate;
        if (row.meterReading) cur.lastMeter = row.meterReading;
      }
      map.set(key, cur);
    }
    return Array.from(map.values()).sort((a, b) => b.totalLitres - a.totalLitres);
  }, [filteredIssues]);

  // 5. Monthly Receipt Summary
  const monthlyReceiptRows = useMemo(() => {
    const map = new Map<
      string,
      { month: string; entryCount: number; openingLitres: number; receiptLitres: number; adjLitres: number; netLitres: number }
    >();
    for (const e of filteredEntries) {
      const month = (e.transactionDate || '').slice(0, 7) || 'Unknown';
      const cur = map.get(month) || {
        month,
        entryCount: 0,
        openingLitres: 0,
        receiptLitres: 0,
        adjLitres: 0,
        netLitres: 0,
      };
      const q = Number(e.quantity || 0);
      cur.entryCount += 1;
      if (e.entryType === 'opening') cur.openingLitres = roundQty(cur.openingLitres + q);
      else if (e.entryType === 'addition') cur.receiptLitres = roundQty(cur.receiptLitres + q);
      else cur.adjLitres = roundQty(cur.adjLitres + q);
      cur.netLitres = roundQty(cur.netLitres + q);
      map.set(month, cur);
    }
    return Array.from(map.values()).sort((a, b) => b.month.localeCompare(a.month));
  }, [filteredEntries]);

  // 6. Monthly Issue Summary
  const monthlyIssueRows = useMemo(() => {
    const map = new Map<
      string,
      { month: string; issueCount: number; equipmentCount: number; totalLitres: number; _eqs: Set<string> }
    >();
    for (const i of filteredIssues) {
      const month = (i.transactionDate || '').slice(0, 7) || 'Unknown';
      const cur = map.get(month) || {
        month,
        issueCount: 0,
        equipmentCount: 0,
        totalLitres: 0,
        _eqs: new Set<string>(),
      };
      cur.issueCount += 1;
      cur.totalLitres = roundQty(cur.totalLitres + Number(i.quantity || 0));
      if (i.equipmentNumber) cur._eqs.add(i.equipmentNumber);
      cur.equipmentCount = cur._eqs.size;
      map.set(month, cur);
    }
    return Array.from(map.values())
      .map(({ _eqs: _, ...rest }) => rest)
      .sort((a, b) => b.month.localeCompare(a.month));
  }, [filteredIssues]);

  // 8. Diesel Balance Chronological Timeline
  const balanceTimeline = useMemo(() => {
    type TimelineRow = {
      id: string;
      date: string;
      type: string;
      ref: string;
      inQty: number | '';
      cnQty: number | '';
      outQty: number | '';
      balance: number;
      remarks: string;
    };

    const raw = [
      ...filteredEntries.map((e, idx) => ({
        date: e.transactionDate,
        order: e.entryType === 'opening' ? idx : 10000 + idx,
        id: e.id,
        type:
          e.entryType === 'opening'
            ? 'Opening Balance'
            : e.entryType === 'addition'
              ? 'Receipt'
              : 'Stock Adjustment',
        ref: e.invoiceNumber || e.supplier || e.supplierOrRef || '',
        inQty: e.quantity,
        cnQty: '' as const,
        outQty: '' as const,
        delta: e.quantity,
        remarks: e.remarks,
      })),
      ...filteredCreditNotes
        .filter((c) => c.signedQuantity !== 0)
        .map((c, idx) => ({
          date: c.transactionDate,
          order: 20000 + idx,
          id: c.id,
          type: `Credit Note (${c.effect})`,
          ref: c.creditNoteNumber || c.linkedReceiptRef || '',
          inQty: '' as const,
          cnQty: c.signedQuantity,
          outQty: '' as const,
          delta: c.signedQuantity,
          remarks: c.remarks,
        })),
      ...filteredIssues.map((i, idx) => ({
        date: i.transactionDate,
        order: 30000 + idx,
        id: i.id,
        type: 'Diesel Issue',
        ref: i.vehicleNumber
          ? `${i.equipmentNumber} / ${i.vehicleNumber}`
          : i.equipmentNumber,
        inQty: '' as const,
        cnQty: '' as const,
        outQty: i.quantity,
        delta: -i.quantity,
        remarks: i.remarks,
      })),
    ].sort((a, b) => (a.date !== b.date ? a.date.localeCompare(b.date) : a.order - b.order));

    let running = 0;
    const out: TimelineRow[] = [];
    for (const item of raw) {
      running = roundQty(running + item.delta);
      out.push({
        id: item.id,
        date: item.date,
        type: item.type,
        ref: item.ref,
        inQty: item.inQty,
        cnQty: item.cnQty,
        outQty: item.outQty,
        balance: Math.max(0, running),
        remarks: item.remarks,
      });
    }
    return out;
  }, [filteredEntries, filteredCreditNotes, filteredIssues]);

  const buildReportRows = (kind: DieselReportKind): Record<string, string | number>[] => {
    switch (kind) {
      case 'daily-receipt':
        return filteredEntries.map((r) => ({
          'Receipt Date': r.transactionDate,
          Type:
            r.entryType === 'opening'
              ? 'Opening Stock'
              : r.entryType === 'addition'
                ? 'Receipt'
                : 'Adjustment',
          'Invoice / Ref': r.invoiceNumber || '',
          Supplier: r.supplier || r.supplierOrRef || '',
          'Quantity (L)': r.quantity,
          'Balance After (L)': r.balanceAfter,
          Remarks: r.remarks || '',
        }));
      case 'daily-issue':
        return filteredIssues.map((i) => ({
          'Issue Date': i.transactionDate,
          'Equipment Number': i.equipmentNumber,
          'Vehicle Number': i.vehicleNumber || '',
          'Quantity (L)': i.quantity,
          'Balance After (L)': i.balanceAfter,
          'HMR / KM': i.meterReading || '',
          Remarks: i.remarks || '',
        }));
      case 'equipment-consumption':
        return equipmentConsumptionRows.map((r) => ({
          'Equipment Number': r.equipmentNumber,
          'Vehicle Number': r.vehicleNumber,
          'Total Issues': r.issueCount,
          'Total Diesel (L)': r.totalLitres,
          'Last HMR / KM': r.lastMeter,
          'Last Issue Date': r.lastDate,
        }));
      case 'vehicle-consumption':
        return vehicleConsumptionRows.map((r) => ({
          'Vehicle Number': r.vehicleNumber,
          'Equipment Number': r.equipmentNumber,
          'Total Issues': r.issueCount,
          'Total Diesel (L)': r.totalLitres,
          'Last HMR / KM': r.lastMeter,
          'Last Issue Date': r.lastDate,
        }));
      case 'monthly-receipt':
        return monthlyReceiptRows.map((m) => ({
          Month: m.month,
          Entries: m.entryCount,
          'Opening (L)': m.openingLitres,
          'Receipts (L)': m.receiptLitres,
          'Adjustments (L)': m.adjLitres,
          'Net Inward (L)': m.netLitres,
        }));
      case 'monthly-issue':
        return monthlyIssueRows.map((m) => ({
          Month: m.month,
          'Total Issues': m.issueCount,
          'Equipment Count': m.equipmentCount,
          'Total Issued (L)': m.totalLitres,
        }));
      case 'credit-note':
        return filteredCreditNotes.map((c) => ({
          Date: c.transactionDate,
          'Credit Note No.': c.creditNoteNumber,
          'Linked Receipt Ref': c.linkedReceiptRef,
          'Match Status': c.matchStatus,
          Supplier: c.supplier,
          'Effect': c.effect,
          'Net Diesel Impact (L)': c.signedQuantity,
          Amount: c.amount ?? '',
          Formula: c.formulaText || '',
          Remarks: c.remarks || '',
        }));
      case 'balance-summary':
        return balanceTimeline.map((t) => ({
          Date: t.date,
          Type: t.type,
          Reference: t.ref,
          'Inward (L)': t.inQty,
          'Credit Note (L)': t.cnQty,
          'Issued (L)': t.outQty,
          'Running Balance (L)': t.balance,
          Remarks: t.remarks,
        }));
    }
  };

  const handleDownloadCurrent = async () => {
    setExporting(true);
    try {
      const wb = new ExcelJS.Workbook();
      const tabMeta = REPORT_TABS.find((t) => t.id === reportKind);
      appendSheetFromObjects(wb, tabMeta?.label || 'Diesel Report', buildReportRows(reportKind));
      await saveWorkbookFile(wb, `Diesel_${reportKind}_${todayISO()}.xlsx`);
    } finally {
      setExporting(false);
    }
  };

  const handleDownloadAllEight = async () => {
    setExporting(true);
    try {
      const wb = new ExcelJS.Workbook();
      appendSheetFromObjects(wb, 'Balance Summary KPI', [
        {
          Period: describeDateFilter(dateFilter),
          'Equipment Filter': equipmentFilter,
          'Data Mode': isTemporaryMode ? 'Temporary Excel Session' : 'Permanent Firestore',
          'Opening Balance (L)': balanceFormula.openingStock,
          'Total Receipts (L)': balanceFormula.totalReceipts,
          'Credit Note Adj (L)': balanceFormula.creditNoteAdjustment,
          'Total Issues (L)': balanceFormula.totalIssued,
          'Closing Balance (L)': balanceFormula.closingBalance,
        },
      ]);
      for (const t of REPORT_TABS) {
        appendSheetFromObjects(wb, t.label, buildReportRows(t.id));
      }
      const tag = dateFilter.mode === 'month' ? dateFilter.month : todayISO();
      await saveWorkbookFile(wb, `Diesel_All_Reports_${tag}.xlsx`);
    } finally {
      setExporting(false);
    }
  };

  return (
    <div className="space-y-5">
      <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-3">
        <div>
          <h2 className="text-xl font-bold text-slate-900">Diesel Reports</h2>
          <p className="text-sm text-slate-500 mt-0.5">
            {describeDateFilter(dateFilter)} · Equipment: {equipmentFilter} ·{' '}
            {isTemporaryMode ? 'Temporary Session' : 'Live Cloud Data'}
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <button
            type="button"
            disabled={exporting}
            onClick={handleDownloadAllEight}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg border border-blue-200 bg-blue-50 hover:bg-blue-100 px-3.5 py-2 text-sm font-semibold text-blue-800 whitespace-nowrap"
          >
            <Layers className="w-4 h-4" />
            <span>Download All 8 Reports (.xlsx)</span>
          </button>
          <button
            type="button"
            disabled={exporting}
            onClick={handleDownloadCurrent}
            className="min-h-[44px] inline-flex items-center justify-center gap-2 rounded-lg bg-blue-700 hover:bg-blue-800 px-4 py-2 text-sm font-semibold text-white whitespace-nowrap"
          >
            <Download className="w-4 h-4" />
            <span>Download Current Report</span>
          </button>
        </div>
      </div>

      {isTemporaryMode && hasTemporaryData && (
        <div className="rounded-xl border border-blue-200 bg-blue-50 px-4 py-2.5 text-xs text-blue-900 flex items-center gap-2">
          <Clock className="w-4 h-4 text-blue-700 shrink-0" />
          <span>
            Reports reflect your active <strong>Temporary Session</strong> data in browser memory. Permanent Firestore records remain untouched.
          </span>
        </div>
      )}

      {/* 8 Diesel Report Switcher */}
      <div className="flex flex-wrap items-center gap-1.5 p-1.5 bg-white border border-slate-200 rounded-xl">
        {REPORT_TABS.map((tab) => (
          <button
            key={tab.id}
            type="button"
            onClick={() => setReportKind(tab.id)}
            className={`min-h-[38px] px-3 py-1.5 text-xs font-medium rounded-lg transition-colors whitespace-nowrap shrink-0 ${
              reportKind === tab.id
                ? 'bg-blue-700 text-white'
                : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
            }`}
          >
            {tab.label}
          </button>
        ))}
      </div>

      {/* Filters: Date Filter + Quick Month + Equipment Filter */}
      <div className="space-y-3">
        <DateFilterBar filter={dateFilter} onChange={setDateFilter} />

        <div className="bg-white border border-slate-200 rounded-xl p-3.5 flex flex-col sm:flex-row sm:items-center gap-3">
          <div className="flex items-center gap-2 text-xs font-semibold text-slate-600 shrink-0">
            <Filter className="w-4 h-4 text-blue-700" />
            <span>Quick Filters:</span>
          </div>

          <div className="flex flex-wrap items-center gap-3 flex-1">
            <div className="flex items-center gap-2">
              <label htmlFor="rep-eq-filter" className="text-xs font-medium text-slate-600">
                Equipment
              </label>
              <select
                id="rep-eq-filter"
                value={equipmentFilter}
                onChange={(e) => setEquipmentFilter(e.target.value)}
                className="min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm font-mono text-slate-800 focus:border-blue-600 focus:outline-none"
              >
                <option value="ALL">All Equipment ({equipmentOptions.length})</option>
                {equipmentOptions.map((eq) => (
                  <option key={eq} value={eq}>
                    {eq}
                  </option>
                ))}
              </select>
            </div>

            <div className="flex items-center gap-2">
              <label htmlFor="rep-month-quick" className="text-xs font-medium text-slate-600">
                Month
              </label>
              <input
                id="rep-month-quick"
                type="month"
                value={dateFilter.mode === 'month' ? dateFilter.month : ''}
                onChange={(e) => {
                  if (!e.target.value) {
                    setDateFilter((prev) => ({ ...prev, mode: 'all' }));
                  } else {
                    setDateFilter((prev) => ({
                      ...prev,
                      mode: 'month',
                      month: e.target.value,
                    }));
                  }
                }}
                className="min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm tabular-nums text-slate-800 focus:border-blue-600 focus:outline-none"
              />
            </div>

            {(equipmentFilter !== 'ALL' || dateFilter.mode !== 'all') && (
              <button
                type="button"
                onClick={() => {
                  setEquipmentFilter('ALL');
                  setDateFilter(createDefaultDateFilter());
                }}
                className="min-h-[38px] px-3 py-1 rounded-lg border border-slate-200 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                Reset Filters
              </button>
            )}
          </div>
        </div>
      </div>

      {/* Report Content Table */}
      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        {reportKind === 'daily-receipt' && (
          <div className="space-y-4">
            {dailyReceiptGroups.length > 0 && (
              <div className="p-4 border-b border-slate-200 bg-slate-50/70 grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                {dailyReceiptGroups.slice(0, 8).map((g) => (
                  <div key={g.date} className="rounded-lg border border-slate-200 bg-white p-2.5">
                    <p className="text-[11px] text-slate-500 tabular-nums">{g.date}</p>
                    <p className="text-sm font-bold tabular-nums text-emerald-700 mt-0.5">
                      +{formatQty(g.totalQty)} L
                    </p>
                    <p className="text-[11px] text-slate-500">{g.count} entry(s)</p>
                  </div>
                ))}
              </div>
            )}
            {filteredEntries.length === 0 ? (
              <EmptyReport />
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                      <th className="py-3 px-4">Date</th>
                      <th className="py-3 px-4">Type</th>
                      <th className="py-3 px-4">Invoice / Ref</th>
                      <th className="py-3 px-4">Supplier</th>
                      <th className="py-3 px-4 text-right">Quantity (L)</th>
                      <th className="py-3 px-4 text-right">Balance After (L)</th>
                      <th className="py-3 px-4">Remarks</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {filteredEntries.map((r) => (
                      <tr key={r.id} className="hover:bg-slate-50/80">
                        <td className="py-3 px-4 tabular-nums whitespace-nowrap">{r.transactionDate}</td>
                        <td className="py-3 px-4 whitespace-nowrap">
                          {r.entryType === 'opening' ? 'Opening Stock' : r.entryType === 'addition' ? 'Receipt' : 'Adjustment'}
                        </td>
                        <td className="py-3 px-4 font-mono text-xs text-blue-800">{r.invoiceNumber || '—'}</td>
                        <td className="py-3 px-4 text-slate-800">{r.supplier || r.supplierOrRef || '—'}</td>
                        <td className={`py-3 px-4 text-right tabular-nums font-semibold ${r.quantity >= 0 ? 'text-emerald-700' : 'text-red-700'}`}>
                          {r.quantity >= 0 ? `+${formatQty(r.quantity)}` : formatQty(r.quantity)} L
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums text-slate-700">
                          {formatQty(r.balanceAfter)} L
                        </td>
                        <td className="py-3 px-4 text-xs text-slate-600">{r.remarks || '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        {reportKind === 'daily-issue' && (
          <div className="space-y-4">
            {dailyIssueGroups.length > 0 && (
              <div className="p-4 border-b border-slate-200 bg-slate-50/70 grid grid-cols-2 sm:grid-cols-4 gap-2.5">
                {dailyIssueGroups.slice(0, 8).map((g) => (
                  <div key={g.date} className="rounded-lg border border-slate-200 bg-white p-2.5">
                    <p className="text-[11px] text-slate-500 tabular-nums">{g.date}</p>
                    <p className="text-sm font-bold tabular-nums text-blue-800 mt-0.5">
                      {formatQty(g.totalLitres)} L
                    </p>
                    <p className="text-[11px] text-slate-500">
                      {g.count} issue(s) · {g.equipmentCount} eqpt
                    </p>
                  </div>
                ))}
              </div>
            )}
            {filteredIssues.length === 0 ? (
              <EmptyReport />
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                      <th className="py-3 px-4">Issue Date</th>
                      <th className="py-3 px-4">Equipment No.</th>
                      <th className="py-3 px-4">Vehicle No.</th>
                      <th className="py-3 px-4 text-right">Quantity (L)</th>
                      <th className="py-3 px-4 text-right">Balance After (L)</th>
                      <th className="py-3 px-4">HMR / KM</th>
                      <th className="py-3 px-4">Remarks</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {filteredIssues.map((i) => (
                      <tr key={i.id} className="hover:bg-slate-50/80">
                        <td className="py-3 px-4 tabular-nums whitespace-nowrap">{i.transactionDate}</td>
                        <td className="py-3 px-4 font-mono font-semibold text-blue-800 whitespace-nowrap">{i.equipmentNumber}</td>
                        <td className="py-3 px-4 font-mono text-slate-900 whitespace-nowrap">{i.vehicleNumber || '—'}</td>
                        <td className="py-3 px-4 text-right tabular-nums font-semibold text-slate-900">
                          {formatQty(i.quantity)} L
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                          {formatQty(i.balanceAfter)} L
                        </td>
                        <td className="py-3 px-4 tabular-nums text-slate-600">{i.meterReading || '—'}</td>
                        <td className="py-3 px-4 text-xs text-slate-600">{i.remarks || '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}

        {reportKind === 'equipment-consumption' && (
          <div className="overflow-x-auto">
            {equipmentConsumptionRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Equipment Number</th>
                    <th className="py-3 px-4">Vehicle Number</th>
                    <th className="py-3 px-4 text-right">Issue Count</th>
                    <th className="py-3 px-4 text-right">Total Consumption (L)</th>
                    <th className="py-3 px-4">Last HMR / KM</th>
                    <th className="py-3 px-4">Last Issue Date</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {equipmentConsumptionRows.map((r) => (
                    <tr key={r.equipmentNumber} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-semibold text-blue-800">{r.equipmentNumber}</td>
                      <td className="py-3 px-4 font-mono text-slate-800">{r.vehicleNumber}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{r.issueCount}</td>
                      <td className="py-3 px-4 text-right tabular-nums font-bold text-slate-900">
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

        {reportKind === 'vehicle-consumption' && (
          <div className="overflow-x-auto">
            {vehicleConsumptionRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Vehicle Number</th>
                    <th className="py-3 px-4">Linked Equipment</th>
                    <th className="py-3 px-4 text-right">Issue Count</th>
                    <th className="py-3 px-4 text-right">Total Consumption (L)</th>
                    <th className="py-3 px-4">Last HMR / KM</th>
                    <th className="py-3 px-4">Last Issue Date</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {vehicleConsumptionRows.map((r) => (
                    <tr key={`${r.vehicleNumber}_${r.equipmentNumber}`} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-semibold text-slate-900">{r.vehicleNumber}</td>
                      <td className="py-3 px-4 font-mono text-blue-800">{r.equipmentNumber}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{r.issueCount}</td>
                      <td className="py-3 px-4 text-right tabular-nums font-bold text-slate-900">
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

        {reportKind === 'monthly-receipt' && (
          <div className="overflow-x-auto">
            {monthlyReceiptRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Month</th>
                    <th className="py-3 px-4 text-right">Entries</th>
                    <th className="py-3 px-4 text-right">Opening (L)</th>
                    <th className="py-3 px-4 text-right">Receipts (L)</th>
                    <th className="py-3 px-4 text-right">Adjustments (L)</th>
                    <th className="py-3 px-4 text-right">Net Inward (L)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {monthlyReceiptRows.map((m) => (
                    <tr key={m.month} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-semibold text-slate-900">{m.month}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{m.entryCount}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{formatQty(m.openingLitres)} L</td>
                      <td className="py-3 px-4 text-right tabular-nums text-emerald-700 font-semibold">
                        +{formatQty(m.receiptLitres)} L
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-amber-700">
                        {m.adjLitres > 0 ? '+' : ''}
                        {formatQty(m.adjLitres)} L
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums font-bold text-blue-900">
                        {formatQty(m.netLitres)} L
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'monthly-issue' && (
          <div className="overflow-x-auto">
            {monthlyIssueRows.length === 0 ? (
              <EmptyReport />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Month</th>
                    <th className="py-3 px-4 text-right">Total Issues</th>
                    <th className="py-3 px-4 text-right">Active Equipment</th>
                    <th className="py-3 px-4 text-right">Total Consumption (L)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {monthlyIssueRows.map((m) => (
                    <tr key={m.month} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 font-mono font-semibold text-slate-900">{m.month}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{m.issueCount}</td>
                      <td className="py-3 px-4 text-right tabular-nums">{m.equipmentCount}</td>
                      <td className="py-3 px-4 text-right tabular-nums font-bold text-blue-900">
                        {formatQty(m.totalLitres)} L
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'credit-note' && (
          <div className="overflow-x-auto">
            {filteredCreditNotes.length === 0 ? (
              <EmptyReport message="No Credit Note records found. Upload a 3-sheet Diesel Excel containing a CREDIT NOTE tab in Data Download to view Credit Note analysis." />
            ) : (
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                    <th className="py-3 px-4">Date</th>
                    <th className="py-3 px-4">CN Number</th>
                    <th className="py-3 px-4">Receipt Ref</th>
                    <th className="py-3 px-4">Match</th>
                    <th className="py-3 px-4">Supplier</th>
                    <th className="py-3 px-4">Effect</th>
                    <th className="py-3 px-4 text-right">Net Impact (L)</th>
                    <th className="py-3 px-4 text-right">Amount</th>
                    <th className="py-3 px-4">Remarks</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {filteredCreditNotes.map((c) => (
                    <tr key={c.id} className="hover:bg-slate-50/80">
                      <td className="py-3 px-4 tabular-nums whitespace-nowrap">{c.transactionDate}</td>
                      <td className="py-3 px-4 font-mono text-xs font-semibold">{c.creditNoteNumber || '—'}</td>
                      <td className="py-3 px-4 font-mono text-xs text-blue-800">{c.linkedReceiptRef || '—'}</td>
                      <td className="py-3 px-4 text-xs capitalize">{c.matchStatus.replace('_', ' ')}</td>
                      <td className="py-3 px-4 text-slate-700">{c.supplier || '—'}</td>
                      <td className="py-3 px-4 text-xs capitalize">{c.effect}</td>
                      <td
                        className={`py-3 px-4 text-right tabular-nums font-semibold ${
                          c.signedQuantity < 0
                            ? 'text-red-700'
                            : c.signedQuantity > 0
                              ? 'text-emerald-700'
                              : 'text-slate-500'
                        }`}
                      >
                        {c.signedQuantity > 0 ? '+' : ''}
                        {formatQty(c.signedQuantity)} L
                      </td>
                      <td className="py-3 px-4 text-right tabular-nums text-slate-600">
                        {c.amount !== undefined ? formatCurrency(c.amount) : '—'}
                      </td>
                      <td className="py-3 px-4 text-xs text-slate-600">{c.remarks || '—'}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            )}
          </div>
        )}

        {reportKind === 'balance-summary' && (
          <div className="space-y-4">
            <div className="p-4 border-b border-slate-200 bg-blue-50/70 grid grid-cols-2 sm:grid-cols-5 gap-3 text-xs tabular-nums">
              <div>
                <span className="text-slate-500 block">Opening Balance</span>
                <strong className="text-slate-900 text-sm">
                  {formatQty(balanceFormula.openingStock)} L
                </strong>
              </div>
              <div>
                <span className="text-slate-500 block">+ Receipts</span>
                <strong className="text-emerald-700 text-sm">
                  +{formatQty(balanceFormula.totalReceipts)} L
                </strong>
              </div>
              <div>
                <span className="text-slate-500 block">+/- Credit Notes</span>
                <strong className="text-amber-800 text-sm">
                  {balanceFormula.creditNoteAdjustment > 0 ? '+' : ''}
                  {formatQty(balanceFormula.creditNoteAdjustment)} L
                </strong>
              </div>
              <div>
                <span className="text-slate-500 block">− Issues</span>
                <strong className="text-red-700 text-sm">
                  {formatQty(balanceFormula.totalIssued)} L
                </strong>
              </div>
              <div>
                <span className="text-slate-500 block">= Closing Balance</span>
                <strong className="text-blue-900 text-sm">
                  {formatQty(balanceFormula.closingBalance)} L
                </strong>
              </div>
            </div>

            {balanceTimeline.length === 0 ? (
              <EmptyReport />
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full text-left border-collapse">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                      <th className="py-3 px-4">Date</th>
                      <th className="py-3 px-4">Type</th>
                      <th className="py-3 px-4">Reference</th>
                      <th className="py-3 px-4 text-right">Inward (L)</th>
                      <th className="py-3 px-4 text-right">Credit Note (L)</th>
                      <th className="py-3 px-4 text-right">Issued (L)</th>
                      <th className="py-3 px-4 text-right">Running Bal (L)</th>
                      <th className="py-3 px-4">Remarks</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-sm">
                    {balanceTimeline.map((row) => (
                      <tr key={row.id} className="hover:bg-slate-50/80">
                        <td className="py-3 px-4 tabular-nums whitespace-nowrap">{row.date}</td>
                        <td className="py-3 px-4 font-medium text-slate-900 whitespace-nowrap">{row.type}</td>
                        <td className="py-3 px-4 font-mono text-xs text-slate-700">{row.ref || '—'}</td>
                        <td className="py-3 px-4 text-right tabular-nums text-emerald-700">
                          {row.inQty !== '' ? `${row.inQty > 0 ? '+' : ''}${formatQty(row.inQty)}` : '—'}
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums text-amber-700">
                          {row.cnQty !== '' ? `${row.cnQty > 0 ? '+' : ''}${formatQty(row.cnQty)}` : '—'}
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums text-red-700">
                          {row.outQty !== '' ? formatQty(row.outQty) : '—'}
                        </td>
                        <td className="py-3 px-4 text-right tabular-nums font-bold text-blue-900">
                          {formatQty(row.balance)} L
                        </td>
                        <td className="py-3 px-4 text-xs text-slate-600">{row.remarks || '—'}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
};

function EmptyReport({ message }: { message?: string }) {
  return (
    <div className="p-10 text-center text-sm text-slate-500">
      {message || 'No Diesel records found for the selected filters.'}
    </div>
  );
}
