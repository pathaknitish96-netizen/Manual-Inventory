import React from 'react';
import type { DateFilterMode, DateFilterState } from '../types/inventory';

interface DateFilterBarProps {
  filter: DateFilterState;
  onChange: (next: DateFilterState) => void;
}

const MODES: { id: DateFilterMode; label: string }[] = [
  { id: 'all', label: 'Show All' },
  { id: 'single', label: 'Single Date' },
  { id: 'range', label: 'Date Range' },
  { id: 'month', label: 'Monthly' },
  { id: 'year', label: 'Yearly' },
];

export const DateFilterBar: React.FC<DateFilterBarProps> = ({ filter, onChange }) => {
  return (
    <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-3 bg-white border border-slate-200 rounded-xl p-3.5">
      <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
        {MODES.map((m) => (
          <button
            key={m.id}
            type="button"
            onClick={() => onChange({ ...filter, mode: m.id })}
            className={`min-h-[36px] px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              filter.mode === m.id
                ? 'bg-blue-700 text-white shadow-xs'
                : 'text-slate-600 hover:text-slate-900 hover:bg-white/60'
            }`}
          >
            {m.label}
          </button>
        ))}
      </div>

      <div className="flex flex-wrap items-center gap-2.5">
        {filter.mode === 'single' && (
          <div className="flex items-center gap-2">
            <label htmlFor="filter-single-date" className="text-xs font-medium text-slate-600 whitespace-nowrap">
              Date
            </label>
            <input
              id="filter-single-date"
              type="date"
              value={filter.singleDate}
              onChange={(e) => onChange({ ...filter, singleDate: e.target.value })}
              className="min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 tabular-nums focus:border-blue-600 focus:outline-none"
            />
          </div>
        )}

        {filter.mode === 'range' && (
          <div className="flex flex-wrap items-center gap-2">
            <label htmlFor="filter-start-date" className="text-xs font-medium text-slate-600 whitespace-nowrap">
              From
            </label>
            <input
              id="filter-start-date"
              type="date"
              value={filter.startDate}
              onChange={(e) => onChange({ ...filter, startDate: e.target.value })}
              className="min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 tabular-nums focus:border-blue-600 focus:outline-none"
            />
            <label htmlFor="filter-end-date" className="text-xs font-medium text-slate-600 whitespace-nowrap">
              To
            </label>
            <input
              id="filter-end-date"
              type="date"
              value={filter.endDate}
              onChange={(e) => onChange({ ...filter, endDate: e.target.value })}
              className="min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 tabular-nums focus:border-blue-600 focus:outline-none"
            />
          </div>
        )}

        {filter.mode === 'month' && (
          <div className="flex items-center gap-2">
            <label htmlFor="filter-month" className="text-xs font-medium text-slate-600 whitespace-nowrap">
              Month
            </label>
            <input
              id="filter-month"
              type="month"
              value={filter.month}
              onChange={(e) => onChange({ ...filter, month: e.target.value })}
              className="min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 tabular-nums focus:border-blue-600 focus:outline-none"
            />
          </div>
        )}

        {filter.mode === 'year' && (
          <div className="flex items-center gap-2">
            <label htmlFor="filter-year" className="text-xs font-medium text-slate-600 whitespace-nowrap">
              Year
            </label>
            <input
              id="filter-year"
              type="number"
              min="2000"
              max="2099"
              step="1"
              value={filter.year}
              onChange={(e) => onChange({ ...filter, year: e.target.value })}
              className="w-28 min-h-[40px] rounded-lg border border-slate-300 bg-white px-3 py-1.5 text-sm text-slate-900 tabular-nums focus:border-blue-600 focus:outline-none"
            />
          </div>
        )}

        {filter.mode === 'all' && (
          <span className="text-xs text-slate-500">Showing all recorded dates</span>
        )}
      </div>
    </div>
  );
};
