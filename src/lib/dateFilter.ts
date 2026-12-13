import type { DateFilterState } from '../types/inventory';

export function todayISO(): string {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, '0');
  const d = String(now.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function currentMonthISO(): string {
  return todayISO().slice(0, 7);
}

export function currentYearISO(): string {
  return todayISO().slice(0, 4);
}

export function createDefaultDateFilter(): DateFilterState {
  return {
    mode: 'all',
    singleDate: todayISO(),
    startDate: todayISO().slice(0, 8) + '01',
    endDate: todayISO(),
    month: currentMonthISO(),
    year: currentYearISO(),
  };
}

export function matchesDateFilter(dateStr: string, filter: DateFilterState): boolean {
  if (!dateStr) return false;
  switch (filter.mode) {
    case 'all':
      return true;
    case 'single':
      return !filter.singleDate || dateStr === filter.singleDate;
    case 'range': {
      const afterStart = !filter.startDate || dateStr >= filter.startDate;
      const beforeEnd = !filter.endDate || dateStr <= filter.endDate;
      return afterStart && beforeEnd;
    }
    case 'month':
      return !filter.month || dateStr.startsWith(filter.month);
    case 'year':
      return !filter.year || dateStr.startsWith(filter.year);
    default:
      return true;
  }
}

export function describeDateFilter(filter: DateFilterState): string {
  switch (filter.mode) {
    case 'all':
      return 'All Records';
    case 'single':
      return `Date: ${filter.singleDate}`;
    case 'range':
      return `${filter.startDate || 'Start'} to ${filter.endDate || 'End'}`;
    case 'month':
      return `Month: ${filter.month}`;
    case 'year':
      return `Year: ${filter.year}`;
  }
}

export function normalizeCodeKey(code: string): string {
  const sanitized = code
    .trim()
    .toUpperCase()
    .replace(/[^A-Z0-9_-]+/g, '_')
    .replace(/^_+|_+$/g, '');
  if (sanitized.length > 0) {
    return sanitized.slice(0, 64);
  }
  // Fallback deterministic alphanumeric hex key if input has only symbols
  const hex = Array.from(code.trim())
    .map((c) => c.charCodeAt(0).toString(16))
    .join('');
  return `KEY_${hex.slice(0, 56) || 'EMPTY'}`;
}

export function generateId(prefix = 'id'): string {
  if (typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function') {
    return `${prefix}_${crypto.randomUUID().replace(/-/g, '')}`;
  }
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
}

export function formatQty(val: number): string {
  if (!Number.isFinite(val)) return '0';
  return Number.isInteger(val)
    ? val.toLocaleString('en-IN')
    : val.toLocaleString('en-IN', { minimumFractionDigits: 0, maximumFractionDigits: 3 });
}

export function formatCurrency(val: number): string {
  if (!Number.isFinite(val)) return '0.00';
  return val.toLocaleString('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
}

export function roundQty(val: number): number {
  return Math.round(val * 10000) / 10000;
}
