export const SHEET_NAME = "Transacciones";

export const DEFAULT_HEADERS = [
  "id",
  "type",
  "amount",
  "category",
  "description",
  "date",
  "createdAt",
  "dueDate"
] as const;

export const CARD_SHEET_NAME = "Tarjetas";
export const CARD_HEADERS = [
  "cardId",
  "issuer",
  "brand",
  "bank",
  "holder",
  "last4",
  "closeDay",
  "dueDay",
  "active",
  "createdAt",
  "creditLimit",
  "cardType"
] as const;

export const CARD_SUMMARY_SHEET_NAME = "ResumenesTarjeta";
export const CARD_SUMMARY_HEADERS = [
  "summaryId",
  "cardId",
  "issuer",
  "brand",
  "bank",
  "holder",
  "fileName",
  "sourceType",
  "statementDate",
  "closingDate",
  "dueDate",
  "nextDueDate",
  "totalAmountARS",
  "totalAmountUSD",
  "minimumPaymentARS",
  "minimumPaymentUSD",
  "totalAmount",
  "minimumPayment",
  "currency",
  "rawText",
  "rawDetectedData",
  "warnings",
  "parseStatus",
  "paidAmount",
  "status",
  "createdAt"
] as const;

export const INSTALLMENT_PROJECTION_SHEET_NAME = "CuotasProyectadas";
export const INSTALLMENT_PROJECTION_HEADERS = [
  "projectionId",
  "summaryId",
  "cardId",
  "issuer",
  "monthLabel",
  "yearMonth",
  "amount",
  "sourceType",
  "confirmed",
  "createdAt"
] as const;

export const INSTALLMENT_DETAIL_SHEET_NAME = "CuotasDetalle";
export const INSTALLMENT_DETAIL_HEADERS = [
  "installmentId",
  "summaryId",
  "cardId",
  "purchaseDate",
  "merchant",
  "installmentNumber",
  "installmentTotal",
  "amount",
  "currency",
  "dueMonth",
  "dueDate",
  "ownerType",
  "businessPercent",
  "businessAmount",
  "personalAmount",
  "reimbursementStatus",
  "notes",
  "createdAt"
] as const;

export const ACCOUNTS_PAYABLE_SHEET_NAME = "CuentasPorPagar";
export const ACCOUNTS_PAYABLE_HEADERS = [
  "id",
  "description",
  "amount",
  "currency",
  "dueDate",
  "paidAmount",
  "status",
  "ownerType",
  "createdBy",
  "createdAt",
  "account",
  "paymentReceipts"
] as const;

export const BUDGET_SHEET_NAME = "Presupuestos";
export const BUDGET_HEADERS = [
  "id",
  "category",
  "monthlyLimit",
  "monthYear",
  "ownerType",
  "createdAt"
] as const;

export const PERSONAL_GOAL_SHEET_NAME = "ObjetivosPersonales";
export const PERSONAL_GOAL_HEADERS = [
  "id", "ownerId", "name", "currency", "targetAmount", "savedAmount", "targetDate", "createdAt", "updatedAt",
  "kind", "spentAmount", "progressPercent", "completed"
] as const;
export const PERSONAL_GOAL_KINDS = ["saving", "spending", "personal"] as const;

export const PERSONAL_TASK_SHEET_NAME = "TareasPersonales";
export const PERSONAL_TASK_HEADERS = [
  "id", "ownerId", "title", "notes", "dueDate", "completedAt", "createdAt", "updatedAt",
  "dueTime", "reminderMinutes", "notifiedAt", "deletedAt", "assigneeId", "priority"
] as const;
export const TASK_PRIORITIES = ["baja", "normal", "alta", "urgente"] as const;

export const APP_USER_SHEET_NAME = "Usuarios";
export const APP_USER_HEADERS = [
  "userId",
  "username",
  "displayName",
  "role",
  "passwordHash",
  "passwordSalt",
  "active",
  "createdAt",
  "updatedAt"
] as const;

export const APP_SETTINGS_SHEET_NAME = "AppSettings";
export const APP_SETTINGS_HEADERS = [
  "settingKey",
  "settingValue",
  "updatedAt"
] as const;

export const BUSINESS_REIMBURSEMENT_SHEET_NAME = "ReintegrosNegocio";
export const BUSINESS_REIMBURSEMENT_HEADERS = [
  "reimbursementId",
  "sourceType",
  "sourceId",
  "cardId",
  "concept",
  "totalPaid",
  "businessAmount",
  "personalAmount",
  "reimbursementStatus",
  "reimbursementDueDate",
  "reimbursedAmount",
  "reimbursedDate",
  "notes",
  "createdAt"
] as const;

export type TransactionType = "income" | "expense";
export type OwnerType = "personal" | "business" | "mixed" | "Leandro" | "Johana" | "Hogar" | "Negocio";
export type ReimbursementStatus = "pending" | "partial" | "paid";
export type CurrencyCode = "ARS" | "USD";
export type PayableStatus = "PENDING" | "PARTIAL" | "PAID";
export type AppUserRole = "superadmin" | "user";
export type AppErrorStep =
  | "env"
  | "jwt"
  | "google-token"
  | "form-data"
  | "validate"
  | "sheet-read"
  | "sheet-write"
  | "sheet-delete"
  | "parse-pdf"
  | "detect-issuer"
  | "parse"
  | "setup";

export interface AssetFetcher {
  fetch(input: Request | string | URL, init?: RequestInit): Promise<Response>;
}

export interface Env {
  SPREADSHEET_ID: string;
  SERVICE_ACCOUNT_EMAIL: string;
  PRIVATE_KEY: string;
  GEMINI_API_KEY?: string;
  SESSION_SECRET?: string;
  DOT_API_TOKEN?: string;
  DOT_TASK_USER_ID?: string;
  OAUTH_KV?: KVNamespace;
  MERCADO_PAGO_WRITES: DurableObjectNamespace<import("./mercado-pago-writes").MercadoPagoWriteCoordinator>;
  HOUSEHOLD_NOTIFICATIONS: DurableObjectNamespace<import("./notifications").HouseholdNotifications>;
  HOUSEHOLD_VAULT: DurableObjectNamespace<import("./vault").HouseholdVault>;
  MERCADO_PAGO_LEANDRO_TOKEN?: string;
  MERCADO_PAGO_LEANDRO_USER_ID?: string;
  MERCADO_PAGO_JOHANA_TOKEN?: string;
  MERCADO_PAGO_JOHANA_USER_ID?: string;
  cardAuditActor?: string;
  ASSETS: AssetFetcher;
}

export interface AppUserRecord extends Record<string, string | number | boolean> {
  userId: string;
  username: string;
  displayName: string;
  role: AppUserRole;
  passwordHash: string;
  passwordSalt: string;
  active: boolean;
  createdAt: string;
  updatedAt: string;
}

export interface SessionUser {
  userId: string;
  username: string;
  displayName: string;
  role: AppUserRole;
}

export interface AppBrandingSettings {
  appName: string;
  logoUrl: string;
}

export interface AppSettingsRecord extends Record<string, string> {
  settingKey: string;
  settingValue: string;
  updatedAt: string;
}

export const PAYMENT_METHODS = ["cash", "transfer", "mercado_pago", "credit_card", "debit_card", "prepaid_card", "other"] as const;
export type PaymentMethod = typeof PAYMENT_METHODS[number];

export interface MovementPayment {
  paymentMethod: PaymentMethod | "";
  paymentCardId: string;
  paymentAccountId?: string;
}

export function isPaymentMethod(value: string): value is PaymentMethod {
  return PAYMENT_METHODS.some((method) => method === value);
}

export function isCardPaymentMethod(value: string): boolean {
  return value === "credit_card" || value === "debit_card" || value === "prepaid_card";
}

export interface Transaction extends MovementPayment {
  id: string;
  type: TransactionType;
  amount: number;
  category: string;
  title: string;
  description: string;
  date: string;
  createdAt: string;
  dueDate: string;
  assignedUserId: string;
}

export type TransactionRecord = Transaction & Record<string, string | number>;

export interface CreateTransactionInput extends Partial<MovementPayment> {
  type: TransactionType;
  amount: number;
  category: string;
  title?: string;
  description: string;
  date: string;
  dueDate: string;
  assignedUserId?: string;
}

export interface UpdateTransactionInput extends Partial<MovementPayment> {
  id: string;
  assignedUserId?: string;
  type?: TransactionType;
  amount?: number;
  category?: string;
  title?: string;
  description?: string;
  date?: string;
  dueDate?: string;
}

export interface CardRecord extends Record<string, string | number | boolean> {
  cardId: string;
  issuer: string;
  brand: string;
  bank: string;
  holder: string;
  last4: string;
  closeDay: number;
  dueDay: number;
  creditLimit: number;
  cardType: string;
  active: boolean;
  createdAt: string;
}

export interface CardSummaryRecord extends Record<string, string | number | boolean> {
  summaryId: string;
  cardId: string;
  issuer: string;
  brand: string;
  bank: string;
  holder: string;
  fileName: string;
  sourceType: string;
  statementDate: string;
  closingDate: string;
  dueDate: string;
  nextDueDate: string;
  totalAmountARS: number;
  totalAmountUSD: number;
  minimumPaymentARS: number;
  minimumPaymentUSD: number;
  totalAmount: number;
  minimumPayment: number;
  currency: string;
  rawText: string;
  rawDetectedData: string;
  warnings: string;
  parseStatus: string;
  paidAmount: number;
  status: "PENDING" | "PARTIAL" | "PAID";
  createdAt: string;
}

export interface InstallmentProjectionRecord extends Record<string, string | number | boolean> {
  projectionId: string;
  summaryId: string;
  cardId: string;
  issuer: string;
  monthLabel: string;
  yearMonth: string;
  amount: number;
  sourceType: string;
  confirmed: boolean;
  createdAt: string;
}

export interface InstallmentDetailRecord extends Record<string, string | number | boolean> {
  installmentId: string;
  summaryId: string;
  cardId: string;
  purchaseDate: string;
  merchant: string;
  installmentNumber: number;
  installmentTotal: number;
  amount: number;
  currency: CurrencyCode;
  dueMonth: string;
  dueDate: string;
  ownerType: OwnerType;
  businessPercent: number;
  businessAmount: number;
  personalAmount: number;
  reimbursementStatus: ReimbursementStatus;
  notes: string;
  createdAt: string;
}

export interface AccountPayableRecord extends Record<string, string | number | boolean> {
  id: string;
  description: string;
  amount: number;
  currency: CurrencyCode;
  dueDate: string;
  paidAmount: number;
  status: PayableStatus;
  ownerType: OwnerType;
  account: string;
  createdBy: string;
  createdAt: string;
}

export interface BudgetRecord extends Record<string, string | number | boolean> {
  id: string;
  category: string;
  monthlyLimit: number;
  monthYear: string;
  ownerType: OwnerType;
  createdAt: string;
}

export interface BudgetSummaryItem {
  budget: BudgetRecord;
  spent: number;
  available: number;
  percentUsed: number;
  exceeded: boolean;
}

export interface BudgetSummaryResponse {
  monthYear: string;
  items: BudgetSummaryItem[];
}

export interface PersonalGoalInput {
  kind: typeof PERSONAL_GOAL_KINDS[number];
  name: string;
  currency: "ARS" | "USD" | "";
  targetAmount: number;
  savedAmount: number;
  spentAmount: number;
  progressPercent: number;
  completed: boolean;
  targetDate: string;
}

export interface PersonalGoalRecord extends PersonalGoalInput {
  id: string;
  ownerId: string;
  createdAt: string;
  updatedAt: string;
}

export type PersonalGoalUpdate = Partial<Omit<PersonalGoalInput, "currency" | "kind">>;

export interface PersonalTaskInput {
  dueTime: string;
  reminderMinutes: string;
  title: string;
  notes: string;
  dueDate: string;
  assigneeId?: string;
  priority?: typeof TASK_PRIORITIES[number];
}

export interface PersonalTaskRecord extends PersonalTaskInput {
  notifiedAt: string;
  id: string;
  assigneeId: string;
  priority: typeof TASK_PRIORITIES[number];
  completedAt: string;
  createdAt: string;
  updatedAt: string;
}

export type PersonalTaskUpdate = Partial<PersonalTaskInput & { completed: boolean; deleted: true; acknowledge: string }>;

export interface BusinessReimbursementRecord extends Record<string, string | number | boolean> {
  reimbursementId: string;
  sourceType: string;
  sourceId: string;
  cardId: string;
  concept: string;
  totalPaid: number;
  businessAmount: number;
  personalAmount: number;
  reimbursementStatus: ReimbursementStatus;
  reimbursementDueDate: string;
  reimbursedAmount: number;
  reimbursedDate: string;
  notes: string;
  createdAt: string;
}

export interface ModuleSheetSetupStatus {
  sheetName: string;
  created: boolean;
  addedHeaders: string[];
  headers: string[];
}

export interface FinanceModuleSetupResult {
  ok: true;
  sheets: ModuleSheetSetupStatus[];
}

export interface CardSummaryImportResult {
  summary: CardSummaryRecord;
  installments: InstallmentDetailRecord[];
  projections: InstallmentProjectionRecord[];
}

export interface InstallmentOutlook {
  currentMonth: {
    yearMonth: string;
    projections: InstallmentProjectionRecord[];
    details: InstallmentDetailRecord[];
  };
  nextMonth: {
    yearMonth: string;
    projections: InstallmentProjectionRecord[];
    details: InstallmentDetailRecord[];
  };
  followingMonth: {
    yearMonth: string;
    projections: InstallmentProjectionRecord[];
    details: InstallmentDetailRecord[];
  };
}

export interface InstallmentFilters {
  cardId?: string;
  ownerType?: OwnerType;
  reimbursementStatus?: ReimbursementStatus;
}

export interface InstallmentForecastBucket {
  yearMonth: string;
  totalAmount: number;
  items: InstallmentDetailRecord[];
}

export interface InstallmentForecastResponse {
  thisMonth: InstallmentForecastBucket;
  nextMonth: InstallmentForecastBucket;
  thirdMonth: InstallmentForecastBucket;
  totalPending: number;
  businessPending: number;
  personalPending: number;
  filters: InstallmentFilters;
}

export interface CardsDashboardResponse {
  yearMonth: string;
  activeCards: number;
  inactiveCards: number;
  statementCount: number;
  statementsTotal: number;
  statementsTotalForMonth: number;
  statementsPaidForMonth: number;
  statementsRemainingForMonth: number;
  minimumPaymentsTotal: number;
  pendingInstallmentsThisMonth: number;
  pendingInstallmentsNextMonth: number;
  pendingInstallmentsThirdMonth: number;
  businessPending: number;
  personalPending: number;
  reimbursementsPending: number;
  reimbursementsPartial: number;
  reimbursementsPaid: number;
  reimbursableAmountPending: number;
  statementPayments: CardStatementPaymentDashboardItem[];
}

export interface CardStatementPaymentDashboardItem {
  summaryId: string;
  cardId: string;
  cardLabel: string;
  issuer: string;
  bank: string;
  holder: string;
  last4: string;
  closingDate: string;
  dueDate: string;
  totalAmount: number;
  minimumPayment: number;
  paidAmount: number;
  remainingAmount: number;
  status: "PENDING" | "PARTIAL" | "PAID";
}

export interface CardStatementProjectionPreview {
  monthLabel: string;
  yearMonth: string;
  amount: number;
}

export interface CardStatementInstallmentPreview {
  purchaseDate?: string;
  merchant: string;
  installmentNumber: number;
  installmentTotal: number;
  amount: number;
  currency?: CurrencyCode;
  remainingInstallments: number;
}

export interface ParsedCardStatementPreview {
  issuer: string;
  brand: string;
  bank: string;
  holder: string;
  closingDate: string;
  dueDate: string;
  nextDueDate: string;
  totalAmount: number;
  totalAmountARS?: number;
  totalAmountUSD?: number;
  minimumPayment: number;
  minimumPaymentARS?: number;
  minimumPaymentUSD?: number;
  projections: CardStatementProjectionPreview[];
  installmentsDetail: CardStatementInstallmentPreview[];
  rawDetectedData: Record<string, unknown>;
  warnings: string[];
}

export interface UploadedCardStatementResult {
  ok: true;
  fileName: string;
  preview: ParsedCardStatementPreview;
  summary: CardSummaryRecord | null;
  projections: InstallmentProjectionRecord[];
  installmentsDetail: InstallmentDetailRecord[];
}

export interface CardStatementUploadDebugResult {
  ok: true;
  fileName: string;
  mimeType: string;
  size: number;
  textExtractedLength: number;
  detectedIssuer: string;
  parseWarnings: string[];
  saveAttempted: boolean;
  preview: ParsedCardStatementPreview | null;
}

export interface DebugCardStatementResult {
  ok: true;
  summary: CardSummaryRecord;
  projections: InstallmentProjectionRecord[];
  installments: InstallmentDetailRecord[];
  parsed: ParsedCardStatementPreview;
  parserDebug: Record<string, unknown>;
}

export interface CardStatementDetailResult {
  ok: true;
  summary: CardSummaryRecord;
  projections: InstallmentProjectionRecord[];
  installmentsDetail: InstallmentDetailRecord[];
  warnings: string[];
  parseSource: string | null;
  confidenceScore: number | null;
  parsed: ParsedCardStatementPreview;
  parserDebug: Record<string, unknown>;
}

export interface GoogleTokenResponse {
  access_token: string;
  expires_in: number;
  token_type: string;
}

export interface GoogleValuesResponse {
  range?: string;
  majorDimension?: string;
  values?: string[][];
}

export interface GoogleSpreadsheetResponse {
  sheets?: Array<{
    properties?: {
      sheetId?: number;
      title?: string;
    };
  }>;
}

export interface SheetSnapshot {
  headers: string[];
  rows: string[][];
}

export interface DebugSheetsResult {
  spreadsheetId: string;
  sheetName: string;
  expectedHeaders: readonly string[];
  detectedHeaders: string[];
  rowCount: number;
  firstRecord: TransactionRecord | null;
}

export class AppError extends Error {
  readonly step: AppErrorStep;
  readonly details?: string;
  readonly status: number;

  constructor(step: AppErrorStep, message: string, details?: string, status = 500) {
    super(message);
    this.name = "AppError";
    this.step = step;
    this.details = details;
    this.status = status;
  }
}
