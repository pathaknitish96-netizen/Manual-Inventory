import type { Timestamp } from 'firebase/firestore';

export type UserRole =
  | 'master_admin'
  | 'admin'
  | 'operator'
  | 'viewer'
  | 'pending';

export const SCHEMA_LIMITS = {
  CODE_MAX: 40,
  KEY_MAX: 64,
  NAME_MAX: 120,
  DEPT_MAX: 80,
  DESC_MAX: 250,
  SHORT_DESC_MAX: 160,
  UOM_MAX: 24,
  LOCATION_MAX: 80,
  REMARKS_MAX: 300,
  SUPPLIER_MAX: 120,
  METER_MAX: 40,
  EMAIL_MAX: 200,
  ALLOWED_OWNERS_MAX: 10,
  TEMPLATE_NAME_MAX: 80,
  TEMPLATE_COLS_MAX: 60,
  KEY_PATTERN: /^[a-zA-Z0-9_\-]+$/,
  DATE_PATTERN: /^\d{4}-\d{2}-\d{2}$/,
} as const;

export type UserAccountStatus = 'pending' | 'approved' | 'rejected' | 'inactive';

export interface UserProfile {
  uid: string;
  email: string;
  displayName: string;
  role: UserRole;
  active: boolean;
  status?: UserAccountStatus;
  allowedOwnerUids?: string[];
  lastActiveAt?: Timestamp;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

export interface Employee {
  id: string;
  employeeCode: string;
  employeeKey: string;
  employeeName: string;
  department: string;
  ownerUid?: string;
  createdBy: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

export interface Material {
  id: string;
  materialCode: string;
  description: string;
  uom: string;
  storageLocation: string;
  unitRate?: number;
  openingStock: number;
  currentStock: number;
  lastTxId?: string;
  ownerUid?: string;
  createdBy: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

export interface MaterialIssue {
  id: string;
  transactionDate: string; // YYYY-MM-DD
  employeeId: string;
  employeeCode: string;
  employeeName: string;
  department: string;
  materialId: string;
  materialCode: string;
  materialDescription: string;
  uom: string;
  quantity: number;
  balanceAfter: number;
  remarks: string;
  ownerUid?: string;
  issuedByUid: string;
  issuedByEmail: string;
  createdAt?: Timestamp;
}

export type StockMovementType = 'opening' | 'addition' | 'adjustment';

export interface StockMovement {
  id: string;
  transactionDate: string;
  materialId: string;
  materialCode: string;
  materialDescription: string;
  uom: string;
  movementType: StockMovementType;
  quantityDelta: number;
  previousStock: number;
  newStock: number;
  storageLocation: string;
  remarks: string;
  ownerUid?: string;
  performedByUid: string;
  performedByEmail: string;
  createdAt?: Timestamp;
}

export interface EquipmentVehicleMapping {
  id: string;
  equipmentNumber: string;
  vehicleNumber: string;
  equipmentKey: string;
  vehicleKey: string;
  description: string;
  ownerUid?: string;
  createdBy: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

export interface DieselLedger {
  id?: string;
  openingStock: number;
  totalAdded: number;
  totalIssued: number;
  availableBalance: number;
  lastTxId?: string;
  ownerUid?: string;
  updatedBy: string;
  updatedAt?: Timestamp;
}

export interface DieselStockEntry {
  id: string;
  transactionDate: string;
  entryType: StockMovementType;
  quantity: number;
  balanceAfter: number;
  supplierOrRef: string;
  remarks: string;
  ownerUid?: string;
  performedByUid: string;
  performedByEmail: string;
  createdAt?: Timestamp;
}

export interface DieselIssue {
  id: string;
  transactionDate: string;
  mappingId: string;
  equipmentNumber: string;
  vehicleNumber: string;
  quantity: number;
  balanceAfter: number;
  meterReading: string;
  remarks: string;
  ownerUid?: string;
  issuedByUid: string;
  issuedByEmail: string;
  createdAt?: Timestamp;
}

export type ImportModuleKey =
  | 'material_master'
  | 'material_stock'
  | 'diesel'
  | 'employees'
  | 'equipment_vehicles';

export interface SharedImportTemplate {
  id: string;
  name: string;
  module: ImportModuleKey;
  headerMode: 'row' | 'none';
  headerRowIndex: number;
  columns: {
    colIndex: number;
    headerText: string;
    mappedTo: string;
  }[];
  options: {
    defaultUom?: string;
    defaultDepartment?: string;
    stockMode?: 'opening' | 'addition';
    dieselImportMode?: 'auto' | 'issue' | 'addition' | 'opening' | 'adjustment';
    appendCustomToText?: boolean;
  };
  published: boolean;
  createdByUid: string;
  createdByEmail: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
}

export type DateFilterMode = 'all' | 'single' | 'range' | 'month' | 'year';

export interface DateFilterState {
  mode: DateFilterMode;
  singleDate: string;
  startDate: string;
  endDate: string;
  month: string; // YYYY-MM
  year: string; // YYYY
}

export type AppTab =
  | 'dashboard'
  | 'material-issue'
  | 'diesel'
  | 'materials'
  | 'employees'
  | 'equipment'
  | 'reports'
  | 'import-backup'
  | 'users';

export function isMasterAdminRole(role: UserRole): boolean {
  return role === 'master_admin';
}

export function isAdminOrAboveRole(role: UserRole): boolean {
  return role === 'master_admin' || role === 'admin';
}

export function isOperatorOrAboveRole(role: UserRole): boolean {
  return role === 'master_admin' || role === 'admin' || role === 'operator';
}

export function formatRoleLabel(role: UserRole): string {
  switch (role) {
    case 'master_admin':
      return 'Master Admin';
    case 'admin':
      return 'Administrator';
    case 'operator':
      return 'Store Operator';
    case 'viewer':
      return 'View Only';
    case 'pending':
      return 'Pending Approval';
  }
}

