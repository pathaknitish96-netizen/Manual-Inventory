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
  INVOICE_MAX: 60,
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

export type StockMovementType = 'opening' | 'addition' | 'adjustment';

export interface DieselLedger {
  id?: string;
  openingStock: number;
  totalAdded: number;
  totalIssued: number;
  availableBalance: number;
  lastTxId?: string;
  lastOp?: 'create' | 'update' | 'delete';
  lastTargetId?: string;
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
  supplier?: string;
  invoiceNumber?: string;
  remarks: string;
  entryLabel?: string;
  sourceRowNumber?: number;
  ownerUid?: string;
  performedByUid: string;
  performedByEmail: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
  updatedByUid?: string;
  updatedByEmail?: string;
}

export interface DieselIssue {
  id: string;
  transactionDate: string;
  mappingId: string;
  equipmentNumber: string;
  vehicleNumber: string;
  equipmentCode?: string;
  category?: string;
  assetDescription?: string;
  quantity: number;
  balanceAfter: number;
  meterReading: string;
  remarks: string;
  entryLabel?: string;
  sourceRowNumber?: number;
  ownerUid?: string;
  issuedByUid: string;
  issuedByEmail: string;
  createdAt?: Timestamp;
  updatedAt?: Timestamp;
  updatedByUid?: string;
  updatedByEmail?: string;
}

export type CreditNoteEffect = 'deduction' | 'addition' | 'neutral';

export type CreditNoteMatchStatus = 'matched' | 'unmatched' | 'missing_reference';

export interface DieselCreditNoteRecord {
  id: string;
  transactionDate: string;
  creditNoteNumber: string;
  linkedReceiptRef: string;
  supplier: string;
  quantity: number;
  amount?: number;
  effect: CreditNoteEffect;
  signedQuantity: number;
  formulaText?: string;
  matchedReceiptId?: string;
  matchStatus: CreditNoteMatchStatus;
  remarks: string;
  sourceRowNumber?: number;
}

export type CanonicalSheetKey = 'receipt' | 'issue' | 'creditNote';

export type ColumnMatchConfidence =
  | 'exact'
  | 'synonym'
  | 'remembered'
  | 'manual'
  | 'missing';

export interface SheetFieldDefinition {
  key: string;
  label: string;
  required: boolean;
  requiredGroup?: string;
  hint?: string;
}

export interface SheetColumnOption {
  colIndex: number;
  colLetter: string;
  headerText: string;
  sampleValues: string[];
}

export interface SheetValidationIssue {
  rowNumber: number;
  message: string;
  severity: 'error' | 'warning';
}

export type SheetFormatMode = 'table' | 'matrix';

export interface MatrixLayoutConfig {
  dateRowNumber: number;
  dateStartCol: number;
  dateEndCol: number;
  descriptionCol: number | null;
  equipmentVehicleCol: number | null;
  equipmentCodeCol: number | null;
}

export interface MatrixSummaryInfo {
  dateRowNumber: number;
  dateRangeLabel: string;
  dateColumnsCount: number;
  startDate: string;
  endDate: string;
  equipmentVehicleColLetter: string;
  equipmentCodeColLetter: string;
  descriptionColLetter: string;
  categoriesDetected: string[];
  ignoredRowsCount: number;
  totalQuantity: number;
}

export interface SheetMappingConfig {
  sheetName: string | null;
  headerRowNumber: number;
  cols: Record<string, number | null>;
  format?: SheetFormatMode;
  matrixConfig?: MatrixLayoutConfig;
}

export interface UniversalWorkbookMappingConfig {
  receipt: SheetMappingConfig;
  issue: SheetMappingConfig;
  creditNote: SheetMappingConfig;
}

export interface SessionRememberedSheetHint {
  preferredSheetNames: string[];
  headerToField: Record<string, string>;
  preferredHeaderRow?: number;
}

export type SessionRememberedMapping = Record<
  CanonicalSheetKey,
  SessionRememberedSheetHint
>;

export interface SheetMappingInspection {
  canonicalName: 'RECEIPT' | 'ISSUE' | 'CREDIT NOTE';
  sheetKey: CanonicalSheetKey;
  detectedFormat: SheetFormatMode;
  matrixSummary?: MatrixSummaryInfo;
  matchedSheetName: string | null;
  isSheetUncertain: boolean;
  headerRowNumber: number;
  detectedHeaderRowNumber: number | null;
  availableColumns: SheetColumnOption[];
  fieldMappings: Record<string, number | null>;
  detectedColumnLabels: Record<string, string>;
  confidenceByField: Record<string, ColumnMatchConfidence>;
  missingRequiredFields: string[];
  isUncertain: boolean;
  totalCandidateRows: number;
  validRowCount: number;
  sheetTotalQuantity: number;
  previewRows: { sourceRowNumber: number; values: Record<string, string | number> }[];
  validationErrors: SheetValidationIssue[];
  formulasFound: { cell: string; formula: string; result?: string | number }[];
}

export interface WorkbookInspectionPreview {
  fileName: string;
  sourceBuffer: ArrayBuffer;
  worksheetNames: string[];
  worksheetRowCounts: Record<string, number>;
  sheets: {
    receipt: SheetMappingInspection;
    issue: SheetMappingInspection;
    creditNote: SheetMappingInspection;
  };
  mappingConfig: UniversalWorkbookMappingConfig;
  workbookFormat: SheetFormatMode;
  detectedFormatLabel: 'Diesel Matrix Format' | 'Transaction Table Format';
  summaryTotals: {
    openingBalance: number;
    totalReceipts: number;
    creditNoteAdjustment: number;
    totalIssues: number;
    closingBalance: number;
  };
  hasUncertainty: boolean;
  totalValidationErrors: number;
  totalValidRows: number;
}

export interface WorkbookSheetDetection {
  canonicalName: 'RECEIPT' | 'ISSUE' | 'CREDIT NOTE';
  actualSheetName: string | null;
  found: boolean;
  detectedFormat?: SheetFormatMode;
  headerRowNumber: number | null;
  rowCount: number;
  detectedColumns: Record<string, string>;
  missingRequiredFields: string[];
  formulasFound: { cell: string; formula: string; result?: string | number }[];
}

export interface DieselWorkbookSession {
  fileName: string;
  uploadedAt: string;
  sourceBuffer: ArrayBuffer;
  mappingConfig?: UniversalWorkbookMappingConfig;
  sheets: {
    receipt: WorkbookSheetDetection;
    issue: WorkbookSheetDetection;
    creditNote: WorkbookSheetDetection;
  };
  warnings: string[];
  creditNotes: DieselCreditNoteRecord[];
  openingBalance: number;
  totalReceipts: number;
  creditNoteAdjustment: number;
  totalIssues: number;
  closingBalance: number;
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
  | 'receipt'
  | 'issue'
  | 'equipment'
  | 'data-download'
  | 'reports'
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
