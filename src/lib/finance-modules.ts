import { reminderAt, validateSchedule } from "./task-schedule";
import { getGoogleAccessToken } from "./google-auth";
import { parseNaranjaWithGemini } from "./gemini";
import { detectIssuerFromText, extractPdfText, parseDetectedStatement } from "./pdf-statements";
import { generateSalt, hashPassword } from "./auth";
import { isMissingSheetRange, prefetchedValues } from "./sheets";
import {
  ACCOUNTS_PAYABLE_HEADERS,
  ACCOUNTS_PAYABLE_SHEET_NAME,
  APP_SETTINGS_HEADERS,
  APP_SETTINGS_SHEET_NAME,
  APP_USER_HEADERS,
  APP_USER_SHEET_NAME,
  AppError,
  type AppBrandingSettings,
  type AppSettingsRecord,
  type AppUserRecord,
  type AppUserRole,
  BUDGET_HEADERS,
  BUDGET_SHEET_NAME,
  BUSINESS_REIMBURSEMENT_HEADERS,
  BUSINESS_REIMBURSEMENT_SHEET_NAME,
  CARD_HEADERS,
  CARD_SHEET_NAME,
  CARD_SUMMARY_HEADERS,
  CARD_SUMMARY_SHEET_NAME,
  INSTALLMENT_DETAIL_HEADERS,
  INSTALLMENT_DETAIL_SHEET_NAME,
  INSTALLMENT_PROJECTION_HEADERS,
  INSTALLMENT_PROJECTION_SHEET_NAME,
  PERSONAL_GOAL_HEADERS,
  PERSONAL_GOAL_SHEET_NAME,
  PERSONAL_TASK_HEADERS,
  PERSONAL_TASK_SHEET_NAME,
  TASK_PRIORITIES,
  type AppErrorStep,
  type AccountPayableRecord,
  type BudgetRecord,
  type BudgetSummaryResponse,
  type BusinessReimbursementRecord,
  type CardStatementUploadDebugResult,
  type CardStatementDetailResult,
  type CardsDashboardResponse,
  type CardRecord,
  type CardStatementPaymentDashboardItem,
  type CardSummaryImportResult,
  type CardSummaryRecord,
  type DebugCardStatementResult,
  type Env,
  type FinanceModuleSetupResult,
  type GoogleSpreadsheetResponse,
  type GoogleValuesResponse,
  type InstallmentDetailRecord,
  type InstallmentFilters,
  type InstallmentForecastResponse,
  type InstallmentOutlook,
  type InstallmentProjectionRecord,
  type ModuleSheetSetupStatus,
  type OwnerType,
  type PayableStatus,
  type PersonalGoalInput,
  type PersonalGoalRecord,
  type PersonalGoalUpdate,
  type PersonalTaskInput,
  type PersonalTaskRecord,
  type PersonalTaskUpdate,
  type ParsedCardStatementPreview,
  type ReimbursementStatus,
  type SessionUser,
  type SheetSnapshot,
  type TransactionRecord,
  type UploadedCardStatementResult
} from "./types";

const GOOGLE_SHEETS_API = "https://sheets.googleapis.com/v4/spreadsheets";
const DEFAULT_SHEET_RANGE_SUFFIX = "!A:Z";

type ModuleSheetConfig = {
  sheetName: string;
  headers: readonly string[];
};

type CacheEntry<T> = {
  expiresAt: number;
  value?: T;
};

const MODULE_SETUP_CACHE_TTL_MS = 5 * 60 * 1000;
const SHEET_SNAPSHOT_CACHE_TTL_MS = 8 * 1000;
const SPREADSHEET_SHEETS_CACHE_TTL_MS = 30 * 1000;

const moduleSetupCache = new Map<string, CacheEntry<ModuleSheetSetupStatus>>();
const sheetSnapshotCache = new Map<string, CacheEntry<SheetSnapshot>>();
const spreadsheetSheetsCache = new Map<string, CacheEntry<Array<{ sheetId: number; title: string }>>>();

type ParsedSummaryImport = {
  statementDate: string;
  closingDate: string;
  dueDate: string;
  totalAmount: number;
  minimumPayment: number;
  currency: string;
  parseStatus: string;
  installments: Array<{
    merchant: string;
    installmentNumber: number;
    installmentTotal: number;
    amount: number;
    purchaseDate: string;
  }>;
};

const MODULE_SHEETS: ModuleSheetConfig[] = [
  { sheetName: CARD_SHEET_NAME, headers: CARD_HEADERS },
  { sheetName: CARD_SUMMARY_SHEET_NAME, headers: CARD_SUMMARY_HEADERS },
  { sheetName: INSTALLMENT_PROJECTION_SHEET_NAME, headers: INSTALLMENT_PROJECTION_HEADERS },
  { sheetName: INSTALLMENT_DETAIL_SHEET_NAME, headers: INSTALLMENT_DETAIL_HEADERS },
  { sheetName: BUSINESS_REIMBURSEMENT_SHEET_NAME, headers: BUSINESS_REIMBURSEMENT_HEADERS },
  { sheetName: ACCOUNTS_PAYABLE_SHEET_NAME, headers: ACCOUNTS_PAYABLE_HEADERS },
  { sheetName: BUDGET_SHEET_NAME, headers: BUDGET_HEADERS },
  { sheetName: PERSONAL_GOAL_SHEET_NAME, headers: PERSONAL_GOAL_HEADERS },
  { sheetName: PERSONAL_TASK_SHEET_NAME, headers: PERSONAL_TASK_HEADERS },
  { sheetName: APP_USER_SHEET_NAME, headers: APP_USER_HEADERS },
  { sheetName: APP_SETTINGS_SHEET_NAME, headers: APP_SETTINGS_HEADERS }
];

export async function initializeFinanceModuleSheets(env: Env): Promise<FinanceModuleSetupResult> {
  const statuses: ModuleSheetSetupStatus[] = [];

  for (const config of MODULE_SHEETS) {
    statuses.push(await ensureModuleSheet(env, config));
  }

  return {
    ok: true,
    sheets: statuses
  };
}

export async function listCards(env: Env): Promise<CardRecord[]> {
  const snapshot = await readModuleSheet(env, CARD_SHEET_NAME, CARD_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToCard(snapshot.headers, row))
    .sort((left, right) => right.createdAt.localeCompare(left.createdAt));
}

export async function getCard(env: Env, cardId: string): Promise<CardRecord | null> {
  return getCardById(env, cardId);
}

export async function createCard(env: Env, input: Record<string, unknown>, requestId?: string): Promise<CardRecord> {
  const snapshot = await readModuleSheet(env, CARD_SHEET_NAME, CARD_HEADERS);
  const key = requestId ? await cardWriteKey(`card:${requestId}`) : null;
  const record: CardRecord = {
    cardId: key ? `card-${key.id}` : generateId("card"),
    issuer: stringValue(input.issuer),
    brand: stringValue(input.brand),
    bank: stringValue(input.bank),
    holder: stringValue(input.holder),
    last4: stringValue(input.last4).slice(-4),
    closeDay: boundedDay(input.closeDay),
    dueDay: boundedDay(input.dueDay),
    creditLimit: numberValue(input.creditLimit),
    cardType: stringValue(input.cardType),
    active: booleanValue(input.active, true),
    createdAt: new Date().toISOString()
  };

  if (!key) {
    await appendRow(env, CARD_SHEET_NAME, snapshot.headers, record);
    return record;
  }
  const prior = findRowByKey(snapshot, "cardId", record.cardId);
  if (!prior) {
    try {
      await appendUniqueCardRows(env, CARD_SHEET_NAME, snapshot.headers, key, [record]);
      return record;
    } catch (error) {
      invalidateSheetCaches(env, CARD_SHEET_NAME);
      const existing = await getCardById(env, record.cardId);
      if (!existing) throw error;
      return checkCardReplay(record, existing);
    }
  }
  return checkCardReplay(record, rowToCard(snapshot.headers, prior.row));
}

function checkCardReplay(record: CardRecord, existing: CardRecord): CardRecord {
  if (["issuer", "brand", "bank", "holder", "last4", "cardType", "closeDay", "dueDay", "creditLimit", "active"]
    .some((key) => existing[key] !== record[key])) {
    throw new AppError("validate", "El identificador de operación ya pertenece a otra tarjeta.", undefined, 409);
  }
  return existing;
}

export async function updateCard(env: Env, input: Record<string, unknown>): Promise<CardRecord | null> {
  const snapshot = await readModuleSheet(env, CARD_SHEET_NAME, CARD_HEADERS);
  const cardId = stringValue(input.cardId);
  const match = findRowByKey(snapshot, "cardId", cardId);

  if (!match) {
    return null;
  }

  const current = rowToCard(snapshot.headers, match.row);
  const updated: CardRecord = {
    ...current,
    issuer: "issuer" in input ? stringValue(input.issuer) : current.issuer,
    brand: "brand" in input ? stringValue(input.brand) : current.brand,
    bank: "bank" in input ? stringValue(input.bank) : current.bank,
    holder: "holder" in input ? stringValue(input.holder) : current.holder,
    last4: "last4" in input ? stringValue(input.last4).slice(-4) : current.last4,
    closeDay: "closeDay" in input ? boundedDay(input.closeDay) : current.closeDay,
    dueDay: "dueDay" in input ? boundedDay(input.dueDay) : current.dueDay,
    creditLimit: "creditLimit" in input ? numberValue(input.creditLimit) : current.creditLimit,
    cardType: "cardType" in input ? stringValue(input.cardType) : current.cardType,
    active: "active" in input ? booleanValue(input.active, current.active) : current.active
  };

  await updateRow(env, CARD_SHEET_NAME, snapshot.headers, match.index, updated);
  return updated;
}

export async function deleteCard(env: Env, cardId: string): Promise<boolean> {
  const snapshot = await readModuleSheet(env, CARD_SHEET_NAME, CARD_HEADERS);
  const match = findRowByKey(snapshot, "cardId", cardId);

  if (!match) {
    return false;
  }

  await deleteSheetRow(env, CARD_SHEET_NAME, match.index);
  return true;
}

export async function listCardSummaries(env: Env): Promise<CardSummaryRecord[]> {
  const snapshot = await readModuleSheet(env, CARD_SUMMARY_SHEET_NAME, CARD_SUMMARY_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToCardSummary(snapshot.headers, row))
    .sort((left, right) => right.createdAt.localeCompare(left.createdAt));
}

export async function getCardStatement(env: Env, summaryId: string): Promise<CardSummaryRecord | null> {
  const snapshot = await readModuleSheet(env, CARD_SUMMARY_SHEET_NAME, CARD_SUMMARY_HEADERS);
  const match = findRowByKey(snapshot, "summaryId", summaryId);
  return match ? rowToCardSummary(snapshot.headers, match.row) : null;
}

export async function createCardSummary(env: Env, input: Record<string, unknown>): Promise<CardSummaryRecord> {
  const snapshot = await readModuleSheet(env, CARD_SUMMARY_SHEET_NAME, CARD_SUMMARY_HEADERS);
  const card = stringValue(input.cardId) ? await getCardById(env, stringValue(input.cardId)) : null;
  const closingDate = normalizeIsoDateValue(stringValue(input.closingDate));
  const dueDate = normalizeIsoDateValue(stringValue(input.dueDate)) || guessDueDateFromCard(card, closingDate);
  const nextDueDate =
    normalizeIsoDateValue(stringValue(input.nextDueDate)) || addMonthsToDateString(dueDate, 1);

  const record: CardSummaryRecord = {
    summaryId: generateId("summary"),
    cardId: stringValue(input.cardId),
    issuer: stringValue(input.issuer) || card?.issuer || "",
    brand: stringValue(input.brand) || card?.brand || "",
    bank: stringValue(input.bank) || card?.bank || "",
    holder: stringValue(input.holder) || card?.holder || "",
    fileName: stringValue(input.fileName),
    sourceType: stringValue(input.sourceType) || "manual",
    statementDate: normalizeIsoDateValue(stringValue(input.statementDate)),
    closingDate,
    dueDate,
    nextDueDate,
    totalAmountARS: numberValue(input.totalAmountARS) || numberValue(input.totalAmount),
    totalAmountUSD: numberValue(input.totalAmountUSD),
    minimumPaymentARS: numberValue(input.minimumPaymentARS) || numberValue(input.minimumPayment),
    minimumPaymentUSD: numberValue(input.minimumPaymentUSD),
    totalAmount: numberValue(input.totalAmountARS) || numberValue(input.totalAmount),
    minimumPayment: numberValue(input.minimumPaymentARS) || numberValue(input.minimumPayment),
    currency: stringValue(input.currency) || "ARS",
    rawText: stringValue(input.rawText),
    rawDetectedData: stringifyJsonField(input.rawDetectedData),
    warnings: stringifyJsonField(input.warnings),
    parseStatus: stringValue(input.parseStatus) || "manual",
    paidAmount: numberValue(input.paidAmount),
    status: normalizeStatementPaymentStatus(input.status, numberValue(input.paidAmount), numberValue(input.totalAmount)),
    createdAt: new Date().toISOString()
  };

  await appendRow(env, CARD_SUMMARY_SHEET_NAME, snapshot.headers, record);
  return record;
}

export async function updateCardStatement(
  env: Env,
  summaryId: string,
  input: Record<string, unknown>
): Promise<CardSummaryRecord | null> {
  const snapshot = await readModuleSheet(env, CARD_SUMMARY_SHEET_NAME, CARD_SUMMARY_HEADERS);
  const match = findRowByKey(snapshot, "summaryId", summaryId);

  if (!match) {
    return null;
  }

  const current = rowToCardSummary(snapshot.headers, match.row);
  const card = current.cardId ? await getCardById(env, current.cardId) : null;
  const closingDate = "closingDate" in input
    ? normalizeIsoDateValue(stringValue(input.closingDate))
    : current.closingDate;
  const dueDate =
    "dueDate" in input
      ? normalizeIsoDateValue(stringValue(input.dueDate))
      : current.dueDate || guessDueDateFromCard(card, closingDate);

  const updated: CardSummaryRecord = {
    ...current,
    cardId: "cardId" in input ? stringValue(input.cardId) : current.cardId,
    issuer: "issuer" in input ? stringValue(input.issuer) : current.issuer,
    brand: "brand" in input ? stringValue(input.brand) : current.brand,
    bank: "bank" in input ? stringValue(input.bank) : current.bank,
    holder: "holder" in input ? stringValue(input.holder) : current.holder,
    fileName: "fileName" in input ? stringValue(input.fileName) : current.fileName,
    sourceType: "sourceType" in input ? stringValue(input.sourceType) : current.sourceType,
    statementDate:
      "statementDate" in input ? normalizeIsoDateValue(stringValue(input.statementDate)) : current.statementDate,
    closingDate,
    dueDate,
    nextDueDate:
      "nextDueDate" in input
        ? normalizeIsoDateValue(stringValue(input.nextDueDate))
        : current.nextDueDate || addMonthsToDateString(dueDate, 1),
    totalAmount: "totalAmount" in input ? numberValue(input.totalAmount) : current.totalAmount,
    minimumPayment: "minimumPayment" in input ? numberValue(input.minimumPayment) : current.minimumPayment,
    currency: "currency" in input ? stringValue(input.currency) : current.currency,
    rawText: "rawText" in input ? stringValue(input.rawText) : current.rawText,
    rawDetectedData: "rawDetectedData" in input ? stringifyJsonField(input.rawDetectedData) : current.rawDetectedData,
    warnings: "warnings" in input ? stringifyJsonField(input.warnings) : current.warnings,
    parseStatus: "parseStatus" in input ? stringValue(input.parseStatus) : current.parseStatus,
    paidAmount: "paidAmount" in input ? numberValue(input.paidAmount) : current.paidAmount,
    status: "status" in input
      ? normalizeStatementPaymentStatus(input.status, current.paidAmount, current.totalAmount)
      : normalizeStatementPaymentStatus(current.status, current.paidAmount, current.totalAmount)
  };

  await updateRow(env, CARD_SUMMARY_SHEET_NAME, snapshot.headers, match.index, updated);
  return updated;
}

export async function registerCardStatementPayment(
  env: Env,
  input: { summaryId: string; amount: number }
): Promise<CardSummaryRecord | null> {
  const snapshot = await readModuleSheet(env, CARD_SUMMARY_SHEET_NAME, CARD_SUMMARY_HEADERS);
  const match = findRowByKey(snapshot, "summaryId", input.summaryId);

  if (!match) {
    return null;
  }

  const current = rowToCardSummary(snapshot.headers, match.row);
  const nextPaidAmount = roundCurrency(current.paidAmount + Math.max(0, numberValue(input.amount)));
  const updated: CardSummaryRecord = {
    ...current,
    paidAmount: nextPaidAmount,
    status: normalizeStatementPaymentStatus(undefined, nextPaidAmount, current.totalAmount)
  };

  await updateRow(env, CARD_SUMMARY_SHEET_NAME, snapshot.headers, match.index, updated);
  return updated;
}

export async function uploadCardStatementPdf(
  env: Env,
  input: {
    fileName: string;
    pdfBytes: ArrayBuffer;
    cardId?: string;
    previewOnly?: boolean;
  }
): Promise<UploadedCardStatementResult> {
  const fileName = input.fileName.trim();
  const cardId = input.cardId?.trim() ?? "";
  logUploadStage("start", {
    fileName,
    cardId,
    previewOnly: Boolean(input.previewOnly),
    bytes: input.pdfBytes.byteLength
  });

  if (!fileName) {
    throw new AppError("validate", 'Field "fileName" is required.', undefined, 400);
  }

  if (input.pdfBytes.byteLength === 0) {
    throw new AppError("validate", "The uploaded PDF is empty.", undefined, 400);
  }

  const setupResult = await initializeFinanceModuleSheets(env);
  logUploadStage("setup-complete", {
    sheets: setupResult.sheets.map((sheet) => ({
      sheetName: sheet.sheetName,
      created: sheet.created,
      headers: sheet.headers.length
    }))
  });

  const analysis = await analyzeUploadedCardStatement(env, fileName, input.pdfBytes);

  if (input.previewOnly) {
    logUploadStage("preview-return", {
      fileName,
      detectedIssuer: analysis.detectedIssuer,
      warnings: analysis.preview.warnings.length,
      textExtractedLength: analysis.textExtractedLength
    });
    return {
      ok: true,
      fileName,
      preview: analysis.preview,
      summary: null,
      projections: [],
      installmentsDetail: []
    };
  }

  const card = cardId ? await getCardById(env, cardId) : null;
  if (cardId && !card) {
    throw new AppError("validate", `Card "${cardId}" was not found.`, undefined, 400);
  }

  const dueDate =
    normalizeIsoDateValue(analysis.preview.dueDate) ||
    guessDueDateFromCard(card, normalizeIsoDateValue(analysis.preview.closingDate));
  const nextDueDate =
    normalizeIsoDateValue(analysis.preview.nextDueDate) || addMonthsToDateString(dueDate, 1);

  if (!analysis.canSave) {
    throw new AppError(
      "parse-pdf",
      "No se pudo extraer suficiente información del PDF para guardarlo.",
      JSON.stringify({
        warnings: analysis.preview.warnings,
        detectedIssuer: analysis.detectedIssuer,
        textExtractedLength: analysis.textExtractedLength
      }),
      400
    );
  }

  logUploadStage("save-summary-start", {
    fileName,
    cardId,
    dueDate,
    nextDueDate,
    detectedIssuer: analysis.detectedIssuer,
    warnings: analysis.preview.warnings.length
  });

  const summarySheet = await readModuleSheet(env, CARD_SUMMARY_SHEET_NAME, CARD_SUMMARY_HEADERS);

  const summary = await appendCardSummaryFromUpload(env, summarySheet.headers, {
    cardId,
    card,
    fileName,
    rawText: analysis.rawText,
    preview: analysis.preview,
    dueDate,
    nextDueDate
  });

  let projections: InstallmentProjectionRecord[] = [];
  let installmentsDetail: InstallmentDetailRecord[] = [];

  try {
    const projectionSheet = await readModuleSheet(
      env,
      INSTALLMENT_PROJECTION_SHEET_NAME,
      INSTALLMENT_PROJECTION_HEADERS
    );
    const installmentSheet = await readModuleSheet(env, INSTALLMENT_DETAIL_SHEET_NAME, INSTALLMENT_DETAIL_HEADERS);

    projections = buildProjectionRecordsFromPreview(summary, analysis.preview);
    const historicalInstallments = installmentSheet.rows
      .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
      .map((row) => rowToInstallmentDetail(installmentSheet.headers, row));
    installmentsDetail = inheritInstallmentClassifications(
      buildInstallmentDetailRecordsFromPreview(summary, analysis.preview),
      historicalInstallments
    );

    if (projections.length > 0) {
      logUploadStage("save-projections-start", {
        summaryId: summary.summaryId,
        count: projections.length
      });
      await appendRows(env, INSTALLMENT_PROJECTION_SHEET_NAME, projectionSheet.headers, projections);
    }

    if (installmentsDetail.length > 0) {
      logUploadStage("save-installments-detail-start", {
        summaryId: summary.summaryId,
        count: installmentsDetail.length
      });
      await appendRows(env, INSTALLMENT_DETAIL_SHEET_NAME, installmentSheet.headers, installmentsDetail);
      await Promise.all(installmentsDetail.map((installment) => syncInstallmentReimbursement(env, installment)));
    }
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    const warning = "El resumen se guardó, pero falló el guardado de cuotas/proyecciones.";
    analysis.preview.warnings.push(`${warning} ${message}`);
    logUploadStage("save-related-data-failed", {
      summaryId: summary.summaryId,
      error: message
    });
  }

  logUploadStage("save-complete", {
    fileName,
    summaryId: summary.summaryId,
    projections: projections.length,
    installmentsDetail: installmentsDetail.length
  });

  return {
    ok: true,
    fileName,
    preview: analysis.preview,
    summary,
    projections,
    installmentsDetail
  };
}

export async function debugUploadCardStatementPdf(
  env: Env,
  input: {
    fileName: string;
    mimeType: string;
    pdfBytes: ArrayBuffer;
    cardId?: string;
  }
): Promise<CardStatementUploadDebugResult> {
  const setupResult = await initializeFinanceModuleSheets(env);
  logUploadStage("debug-setup-complete", {
    fileName: input.fileName,
    sheetsReady: setupResult.sheets.length
  });

  const analysis = await analyzeUploadedCardStatement(env, input.fileName, input.pdfBytes);

  return {
    ok: true,
    fileName: input.fileName.trim(),
    mimeType: input.mimeType.trim(),
    size: input.pdfBytes.byteLength,
    textExtractedLength: analysis.textExtractedLength,
    detectedIssuer: analysis.detectedIssuer,
    parseWarnings: analysis.preview.warnings,
    saveAttempted: false,
    preview: analysis.preview
  };
}

export async function getCardStatementDetail(
  env: Env,
  summaryId: string
): Promise<CardStatementDetailResult | null> {
  const normalizedSummaryId = summaryId.trim();
  const snapshot = await readModuleSheet(env, CARD_SUMMARY_SHEET_NAME, CARD_SUMMARY_HEADERS);
  const match = findRowByKey(snapshot, "summaryId", normalizedSummaryId);
  console.log(
    "[card-statements/detail]",
    JSON.stringify({
      stage: "lookup-summary",
      summaryId: normalizedSummaryId,
      found: Boolean(match),
      rowIndex: match ? match.index + 2 : null
    })
  );

  if (!match) {
    return null;
  }

  const summary = rowToCardSummary(snapshot.headers, match.row);
  const projections = (await listInstallmentProjections(env)).filter((item) => item.summaryId === summary.summaryId);
  const installments = (await listInstallments(env)).filter((item) => item.summaryId === summary.summaryId);
  const storedParserDebug = parseStoredRecord(summary.rawDetectedData);
  const reparsed =
    summary.rawText && (summary.totalAmount <= 0 || summary.minimumPayment <= 0 || !summary.nextDueDate || projections.length === 0)
      ? parseDetectedStatement(summary.rawText, summary.fileName)
      : null;
  const parserDebug = reparsed
    ? {
        ...storedParserDebug,
        reparsedFromRawText: true,
        reparsedPreview: reparsed.rawDetectedData
      }
    : storedParserDebug;
  const parsedWarnings = Array.from(
    new Set([...parseStoredStringArray(summary.warnings), ...(reparsed?.warnings ?? [])].filter(Boolean))
  );
  const parsedProjections =
    projections.length > 0
      ? projections.map((item) => ({
          monthLabel: item.monthLabel,
          yearMonth: item.yearMonth,
          amount: item.amount
        }))
      : reparsed?.projections ?? [];
  const installmentsDetail =
    installments.length > 0
      ? installments
      : reparsed
        ? buildInstallmentDetailRecordsFromPreview(summary, reparsed)
        : [];
  const parsed: ParsedCardStatementPreview = {
    issuer: reparsed?.issuer || summary.issuer,
    brand: reparsed?.brand || summary.brand,
    bank: reparsed?.bank || summary.bank,
    holder: reparsed?.holder || summary.holder,
    closingDate: summary.closingDate,
    dueDate: summary.dueDate,
    nextDueDate: summary.nextDueDate || reparsed?.nextDueDate || "",
    totalAmount: summary.totalAmount > 0 ? summary.totalAmount : reparsed?.totalAmount ?? 0,
    minimumPayment: summary.minimumPayment > 0 ? summary.minimumPayment : reparsed?.minimumPayment ?? 0,
    projections: parsedProjections,
    installmentsDetail: reparsed?.installmentsDetail ?? [],
    rawDetectedData: parserDebug,
    warnings: parsedWarnings
  };

  console.log(
    "[card-statements/detail]",
    JSON.stringify({
      stage: "detail-built",
      summaryId: summary.summaryId,
      projections: projections.length,
      installmentsDetail: installmentsDetail.length,
      reparsedFromRawText: Boolean(reparsed),
      warnings: parsedWarnings.length
    })
  );

  return {
    ok: true,
    summary,
    projections,
    installmentsDetail,
    warnings: parsedWarnings,
    parseSource: reparsed ? "rawText-reparsed" : summary.parseStatus || "stored-summary",
    confidenceScore:
      reparsed
        ? parsed.totalAmount > 0 || parsed.minimumPayment > 0 || parsed.projections.length > 0
          ? 0.75
          : 0.35
        : summary.parseStatus === "parsed"
          ? 0.9
          : summary.parseStatus === "parsed-with-warnings"
            ? 0.7
            : null,
    parsed,
    parserDebug
  };
}

export async function debugCardStatement(env: Env, summaryId: string): Promise<CardStatementDetailResult | null> {
  return getCardStatementDetail(env, summaryId);
}

async function analyzeUploadedCardStatement(
  env: Env,
  fileName: string,
  pdfBytes: ArrayBuffer
): Promise<{
  rawText: string;
  preview: ParsedCardStatementPreview;
  detectedIssuer: string;
  textExtractedLength: number;
  canSave: boolean;
}> {
  let rawText = "";
  let detectedIssuer = "unknown";

  logUploadStage("extract-text-start", { fileName, bytes: pdfBytes.byteLength });
  try {
    rawText = await extractPdfText(pdfBytes);
    logUploadStage("extract-text-success", { fileName, chars: rawText.length });
  } catch (error) {
    const appError = error instanceof AppError ? error : new AppError("parse-pdf", "No se pudo extraer texto del PDF.", String(error), 400);
    const fallbackIssuer = safeDetectIssuerFromUpload(fileName);
    logUploadStage("extract-text-failed", {
      fileName,
      detectedIssuer: fallbackIssuer,
      error: appError.message,
      details: appError.details ?? ""
    });
    const fallbackPreview = fallbackIssuer === "naranja-x"
      ? await tryParseNaranjaWithGemini(env, pdfBytes, buildPdfFallbackPreview(fileName, appError.message, fallbackIssuer))
      : buildPdfFallbackPreview(fileName, appError.message, fallbackIssuer);
    return buildAnalysisResult("", fallbackPreview, fallbackIssuer, 0);
  }

  try {
    detectedIssuer = detectIssuerFromText(rawText, fileName);
    logUploadStage("detect-issuer-success", { fileName, detectedIssuer });
  } catch (error) {
    const appError = error instanceof AppError ? error : new AppError("detect-issuer", "No se pudo detectar el emisor.", String(error), 400);
    logUploadStage("detect-issuer-warning", {
      fileName,
      error: appError.message
    });
  }

  let preview: ParsedCardStatementPreview;
  try {
    preview = parseDetectedStatement(rawText, fileName);
    logUploadStage("parse-success", {
      fileName,
      detectedIssuer,
      warnings: preview.warnings.length,
      dueDate: preview.dueDate,
      totalAmount: preview.totalAmount
    });
  } catch (error) {
    const appError = error instanceof AppError ? error : new AppError("parse", "No se pudo parsear el PDF.", String(error), 400);
    logUploadStage("parse-failed", {
      fileName,
      error: appError.message,
      details: appError.details ?? ""
    });
    preview = buildPdfFallbackPreview(fileName, appError.message, detectedIssuer);
  }

  if (detectedIssuer === "naranja-x" && shouldUseGeminiForNaranja(preview)) {
    preview = await tryParseNaranjaWithGemini(env, pdfBytes, preview);
  }

  return buildAnalysisResult(rawText, preview, detectedIssuer, rawText.length);
}

async function appendCardSummaryFromUpload(
  env: Env,
  headers: string[],
  input: {
    cardId: string;
    card: CardRecord | null;
    fileName: string;
    rawText: string;
    preview: ParsedCardStatementPreview;
    dueDate: string;
    nextDueDate: string;
  }
): Promise<CardSummaryRecord> {
  const record: CardSummaryRecord = {
    summaryId: generateId("summary"),
    cardId: input.cardId,
    issuer: input.preview.issuer || input.card?.issuer || "",
    brand: input.preview.brand || input.card?.brand || "",
    bank: input.preview.bank || input.card?.bank || "",
    holder: input.preview.holder || input.card?.holder || "",
    fileName: input.fileName,
    sourceType: "pdf-upload",
    statementDate: input.preview.closingDate || input.dueDate,
    closingDate: input.preview.closingDate,
    dueDate: input.dueDate,
    nextDueDate: input.nextDueDate,
    totalAmountARS: numberValue(input.preview.totalAmountARS) || input.preview.totalAmount,
    totalAmountUSD: numberValue(input.preview.totalAmountUSD),
    minimumPaymentARS: numberValue(input.preview.minimumPaymentARS) || input.preview.minimumPayment,
    minimumPaymentUSD: numberValue(input.preview.minimumPaymentUSD),
    totalAmount: numberValue(input.preview.totalAmountARS) || input.preview.totalAmount,
    minimumPayment: numberValue(input.preview.minimumPaymentARS) || input.preview.minimumPayment,
    currency: "ARS",
    rawText: input.rawText,
    rawDetectedData: stringifyJsonField(input.preview.rawDetectedData),
    warnings: stringifyJsonField(input.preview.warnings),
    parseStatus: input.preview.warnings.length > 0 ? "parsed-with-warnings" : "parsed",
    paidAmount: 0,
    status: "PENDING",
    createdAt: new Date().toISOString()
  };

  await appendRow(env, CARD_SUMMARY_SHEET_NAME, headers, record);
  return record;
}

function buildPdfFallbackPreview(fileName: string, message: string, detectedIssuer = "unknown"): ParsedCardStatementPreview {
  const issuerLabel = detectedIssuer === "naranja-x"
    ? "Naranja X"
    : detectedIssuer === "mastercard-bna"
      ? "Mastercard BNA"
      : detectedIssuer === "visa-bna"
        ? "VISA BNA"
        : detectedIssuer === "visa-santander"
          ? "VISA Santander"
          : "Desconocido";
  return {
    issuer: issuerLabel,
    brand: detectedIssuer === "naranja-x" ? "Naranja X" : "",
    bank: detectedIssuer === "naranja-x" ? "Naranja X" : "",
    holder: "",
    closingDate: "",
    dueDate: "",
    nextDueDate: "",
    totalAmount: 0,
    minimumPayment: 0,
    projections: [],
    installmentsDetail: [],
    rawDetectedData: {
      parser: "fallback",
      fileName,
      failure: message,
      detectedIssuer,
      parseSource: "fallback-manual-required",
      textState: detectedIssuer === "naranja-x" ? "not-legible-or-image-based" : "not-legible"
    },
    warnings: [
      "No se pudo parsear automáticamente este PDF.",
      detectedIssuer === "naranja-x"
        ? "El PDF de Naranja X requiere un fallback especial porque no expone texto legible con el extractor actual."
        : "No se detectó una tabla confiable de cuotas futuras.",
      message,
      "Podés continuar con la carga manual."
    ]
  };
}

async function tryParseNaranjaWithGemini(
  env: Env,
  pdfBytes: ArrayBuffer,
  fallbackPreview: ParsedCardStatementPreview
): Promise<ParsedCardStatementPreview> {
  logUploadStage("gemini-naranja-start", {
    fallbackWarnings: fallbackPreview.warnings.length
  });

  try {
    const geminiPreview = await parseNaranjaWithGemini(pdfBytes, env);
    logUploadStage("gemini-naranja-success", {
      dueDate: geminiPreview.dueDate,
      totalAmount: geminiPreview.totalAmount,
      projections: geminiPreview.projections.length,
      installmentsDetail: geminiPreview.installmentsDetail.length,
      warnings: geminiPreview.warnings.length
    });

    return {
      ...geminiPreview,
      rawDetectedData: {
        ...geminiPreview.rawDetectedData,
        parseSource: "gemini",
        fallbackWarnings: fallbackPreview.warnings
      },
      warnings: Array.from(new Set([...geminiPreview.warnings, ...fallbackPreview.warnings])).filter(
        (warning) => !/continuar|carga manual|fallback especial|no expone texto legible/i.test(warning)
      )
    };
  } catch (error) {
    const appError = error instanceof AppError
      ? error
      : new AppError("parse", "Gemini fallback failed.", String(error), 400);
    logUploadStage("gemini-naranja-failed", {
      error: appError.message,
      details: appError.details ?? ""
    });

    return {
      ...fallbackPreview,
      rawDetectedData: {
        ...fallbackPreview.rawDetectedData,
        geminiFallbackAttempted: true,
        geminiFallbackError: appError.message,
        parseSource: "fallback-manual-required"
      },
      warnings: Array.from(
        new Set([
          ...fallbackPreview.warnings,
          "Fallback Gemini para Naranja no disponible. Podés continuar con la carga manual.",
          appError.message
        ])
      )
    };
  }
}

function shouldUseGeminiForNaranja(preview: ParsedCardStatementPreview): boolean {
  const source = String(preview.rawDetectedData.parseSource ?? "");
  const isNaranja = preview.issuer.toLowerCase().includes("naranja") || preview.brand.toLowerCase().includes("naranja");
  const hasUsefulData = Boolean(preview.dueDate || preview.totalAmount > 0 || preview.projections.length > 0);
  const hasExtractorWarning = preview.warnings.some((warning) =>
    /no readable text|no expone texto|fallback especial|carga manual|no se pudo parsear/i.test(warning)
  );

  return isNaranja && (!hasUsefulData || source === "fallback-manual-required" || hasExtractorWarning);
}

function buildAnalysisResult(
  rawText: string,
  preview: ParsedCardStatementPreview,
  detectedIssuer: string,
  textExtractedLength: number
): {
  rawText: string;
  preview: ParsedCardStatementPreview;
  detectedIssuer: string;
  textExtractedLength: number;
  canSave: boolean;
} {
  return {
    rawText,
    preview,
    detectedIssuer,
    textExtractedLength,
    canSave: Boolean(preview.dueDate || preview.totalAmount > 0 || preview.projections.length > 0)
  };
}

function safeDetectIssuerFromUpload(fileName: string): string {
  try {
    return detectIssuerFromText("", fileName);
  } catch {
    return "unknown";
  }
}

function logUploadStage(stage: string, payload: Record<string, unknown>): void {
  console.log("[card-statements/upload]", JSON.stringify({ stage, ...payload }));
}

export async function importCardSummaryFromText(
  env: Env,
  input: Record<string, unknown>
): Promise<CardSummaryImportResult> {
  await initializeFinanceModuleSheets(env);

  const cardId = stringValue(input.cardId);
  const card = cardId ? await getCardById(env, cardId) : null;
  const rawText = stringValue(input.rawText);

  if (!rawText) {
    throw new AppError("parse", 'Field "rawText" is required to import a card statement.', undefined, 400);
  }

  const parsed = parseCardSummaryText(rawText, {
    statementDate: stringValue(input.statementDate),
    closingDate: stringValue(input.closingDate),
    dueDate: stringValue(input.dueDate),
    currency: stringValue(input.currency) || "ARS"
  });

  const summary = await createCardSummary(env, {
    cardId,
    issuer: stringValue(input.issuer) || card?.issuer || "",
    bank: stringValue(input.bank) || card?.bank || "",
    holder: stringValue(input.holder) || card?.holder || "",
    fileName: stringValue(input.fileName),
    statementDate: parsed.statementDate,
    closingDate: parsed.closingDate,
    dueDate: parsed.dueDate || guessDueDateFromCard(card, parsed.closingDate),
    nextDueDate: addMonthsToDateString(parsed.dueDate || guessDueDateFromCard(card, parsed.closingDate), 1),
    totalAmount: parsed.totalAmount,
    minimumPayment: parsed.minimumPayment,
    currency: parsed.currency,
    rawText,
    parseStatus: parsed.parseStatus
  });

  const installmentSnapshot = await readModuleSheet(env, INSTALLMENT_DETAIL_SHEET_NAME, INSTALLMENT_DETAIL_HEADERS);
  const projectionSnapshot = await readModuleSheet(
    env,
    INSTALLMENT_PROJECTION_SHEET_NAME,
    INSTALLMENT_PROJECTION_HEADERS
  );
  const installments = buildInstallmentDetails(summary, parsed.installments);
  const projections = buildInstallmentProjections(summary, installments);

  if (installments.length > 0) {
    await appendRows(env, INSTALLMENT_DETAIL_SHEET_NAME, installmentSnapshot.headers, installments);
  }

  if (projections.length > 0) {
    await appendRows(env, INSTALLMENT_PROJECTION_SHEET_NAME, projectionSnapshot.headers, projections);
  }

  return {
    summary,
    installments,
    projections
  };
}

export async function listInstallmentProjections(env: Env): Promise<InstallmentProjectionRecord[]> {
  const snapshot = await readModuleSheet(env, INSTALLMENT_PROJECTION_SHEET_NAME, INSTALLMENT_PROJECTION_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToInstallmentProjection(snapshot.headers, row))
    .sort((left, right) => left.yearMonth.localeCompare(right.yearMonth) || left.issuer.localeCompare(right.issuer));
}

export async function listInstallmentDetails(env: Env): Promise<InstallmentDetailRecord[]> {
  const snapshot = await readModuleSheet(env, INSTALLMENT_DETAIL_SHEET_NAME, INSTALLMENT_DETAIL_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToInstallmentDetail(snapshot.headers, row))
    .sort((left, right) => left.dueMonth.localeCompare(right.dueMonth) || left.createdAt.localeCompare(right.createdAt));
}

export async function listInstallments(env: Env, filters: InstallmentFilters = {}): Promise<InstallmentDetailRecord[]> {
  const details = await listInstallmentDetails(env);
  return applyInstallmentFilters(details, filters);
}

export async function createManualInstallment(
  env: Env,
  input: Record<string, unknown>
): Promise<InstallmentDetailRecord> {
  const snapshot = await readModuleSheet(env, INSTALLMENT_DETAIL_SHEET_NAME, INSTALLMENT_DETAIL_HEADERS);
  const ownerType = parseOwnerType(input.ownerType) ?? "personal";
  const amount = numberValue(input.amount);
  const businessPercent = normalizeBusinessPercent(numberValue(input.businessPercent), ownerType);
  const businessAmount =
    "businessAmount" in input ? numberValue(input.businessAmount) : roundCurrency(amount * (businessPercent / 100));
  const personalAmount =
    "personalAmount" in input ? numberValue(input.personalAmount) : roundCurrency(amount - businessAmount);
  const reimbursementStatus = deriveReimbursementStatus(
    parseReimbursementStatus(input.reimbursementStatus) ?? "pending",
    0,
    businessAmount
  );
  const dueDate = normalizeIsoDateValue(stringValue(input.dueDate));
  const dueMonth = normalizeYearMonthValue(stringValue(input.dueMonth) || dueDate.slice(0, 7));

  const record: InstallmentDetailRecord = {
    installmentId: generateId("installment"),
    summaryId: stringValue(input.summaryId),
    cardId: stringValue(input.cardId),
    purchaseDate: stringValue(input.purchaseDate),
    merchant: stringValue(input.merchant),
    installmentNumber: positiveInteger(input.installmentNumber, 1),
    installmentTotal: positiveInteger(input.installmentTotal, 1),
    amount,
    currency: normalizeCurrency(input.currency),
    dueMonth,
    dueDate,
    ownerType,
    businessPercent,
    businessAmount,
    personalAmount,
    reimbursementStatus,
    notes: normalizeOwnerNotes(stringValue(input.notes), ownerType),
    createdAt: new Date().toISOString()
  };

  await appendRow(env, INSTALLMENT_DETAIL_SHEET_NAME, snapshot.headers, record);
  await syncInstallmentReimbursement(env, record);
  return record;
}

export async function updateInstallmentDetail(
  env: Env,
  input: Record<string, unknown>
): Promise<InstallmentDetailRecord | null> {
  const snapshot = await readModuleSheet(env, INSTALLMENT_DETAIL_SHEET_NAME, INSTALLMENT_DETAIL_HEADERS);
  const installmentId = stringValue(input.installmentId);
  const match = findRowByKey(snapshot, "installmentId", installmentId);

  if (!match) {
    return null;
  }

  const current = rowToInstallmentDetail(snapshot.headers, match.row);
  const ownerType = parseOwnerType(input.ownerType) ?? current.ownerType;
  const nextAmount = "amount" in input ? numberValue(input.amount) : current.amount;
  const businessPercent = normalizeBusinessPercent(
    "businessPercent" in input ? numberValue(input.businessPercent) : current.businessPercent,
    ownerType
  );
  const businessAmount =
    "businessAmount" in input ? numberValue(input.businessAmount) : roundCurrency(nextAmount * (businessPercent / 100));
  const personalAmount =
    "personalAmount" in input ? numberValue(input.personalAmount) : roundCurrency(nextAmount - businessAmount);
  const reimbursementStatus =
    parseReimbursementStatus(input.reimbursementStatus) ?? current.reimbursementStatus;

  const updated: InstallmentDetailRecord = {
    ...current,
    summaryId: "summaryId" in input ? stringValue(input.summaryId) : current.summaryId,
    cardId: "cardId" in input ? stringValue(input.cardId) : current.cardId,
    purchaseDate: "purchaseDate" in input ? stringValue(input.purchaseDate) : current.purchaseDate,
    merchant: "merchant" in input ? stringValue(input.merchant) : current.merchant,
    installmentNumber:
      "installmentNumber" in input ? positiveInteger(input.installmentNumber, current.installmentNumber) : current.installmentNumber,
    installmentTotal:
      "installmentTotal" in input ? positiveInteger(input.installmentTotal, current.installmentTotal) : current.installmentTotal,
    amount: nextAmount,
    dueMonth:
      "dueMonth" in input
        ? normalizeYearMonthValue(stringValue(input.dueMonth))
        : ("dueDate" in input
          ? normalizeYearMonthValue(normalizeIsoDateValue(stringValue(input.dueDate)).slice(0, 7))
          : current.dueMonth),
    dueDate: "dueDate" in input ? normalizeIsoDateValue(stringValue(input.dueDate)) : current.dueDate,
    ownerType,
    businessPercent,
    businessAmount,
    personalAmount,
    reimbursementStatus,
    notes: normalizeOwnerNotes("notes" in input ? stringValue(input.notes) : current.notes, ownerType)
  };

  await updateRow(env, INSTALLMENT_DETAIL_SHEET_NAME, snapshot.headers, match.index, updated);
  await syncInstallmentReimbursement(env, updated);
  return updated;
}

export async function getInstallment(env: Env, installmentId: string): Promise<InstallmentDetailRecord | null> {
  const details = await listInstallmentDetails(env);
  return details.find((item) => item.installmentId === installmentId) ?? null;
}

export async function getInstallmentForecast(
  env: Env,
  filters: InstallmentFilters = {}
): Promise<InstallmentForecastResponse> {
  const items = (await listInstallments(env, filters)).flatMap((item) => expandInstallmentDetail(item));
  const baseYearMonth = currentYearMonthString();
  const nextYearMonth = addMonthsToYearMonth(baseYearMonth, 1);
  const thirdYearMonth = addMonthsToYearMonth(baseYearMonth, 2);
  const thisMonthItems = items.filter((item) => item.dueMonth === baseYearMonth);
  const nextMonthItems = items.filter((item) => item.dueMonth === nextYearMonth);
  const thirdMonthItems = items.filter((item) => item.dueMonth === thirdYearMonth);
  const totalPending = roundCurrency(items.reduce((sum, item) => sum + item.amount, 0));
  const businessPending = roundCurrency(items.reduce((sum, item) => sum + item.businessAmount, 0));
  const personalPending = roundCurrency(items.reduce((sum, item) => sum + item.personalAmount, 0));

  return {
    thisMonth: buildForecastBucket(baseYearMonth, thisMonthItems),
    nextMonth: buildForecastBucket(nextYearMonth, nextMonthItems),
    thirdMonth: buildForecastBucket(thirdYearMonth, thirdMonthItems),
    totalPending,
    businessPending,
    personalPending,
    filters
  };
}

export async function getInstallmentOutlook(env: Env, baseYearMonth?: string): Promise<InstallmentOutlook> {
  const projections = await listInstallmentProjections(env);
  const details = await listInstallmentDetails(env);
  const currentYearMonth = baseYearMonth || currentYearMonthString();
  const nextYearMonth = addMonthsToYearMonth(currentYearMonth, 1);
  const followingYearMonth = addMonthsToYearMonth(currentYearMonth, 2);

  return {
    currentMonth: {
      yearMonth: currentYearMonth,
      projections: projections.filter((item) => item.yearMonth === currentYearMonth),
      details: details.filter((item) => item.dueMonth === currentYearMonth)
    },
    nextMonth: {
      yearMonth: nextYearMonth,
      projections: projections.filter((item) => item.yearMonth === nextYearMonth),
      details: details.filter((item) => item.dueMonth === nextYearMonth)
    },
    followingMonth: {
      yearMonth: followingYearMonth,
      projections: projections.filter((item) => item.yearMonth === followingYearMonth),
      details: details.filter((item) => item.dueMonth === followingYearMonth)
    }
  };
}

export async function listBusinessReimbursements(env: Env): Promise<BusinessReimbursementRecord[]> {
  const snapshot = await readModuleSheet(env, BUSINESS_REIMBURSEMENT_SHEET_NAME, BUSINESS_REIMBURSEMENT_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToBusinessReimbursement(snapshot.headers, row))
    .sort((left, right) => right.createdAt.localeCompare(left.createdAt));
}

export async function getBusinessReimbursement(
  env: Env,
  reimbursementId: string
): Promise<BusinessReimbursementRecord | null> {
  const reimbursements = await listBusinessReimbursements(env);
  return reimbursements.find((item) => item.reimbursementId === reimbursementId) ?? null;
}

export async function createBusinessReimbursement(
  env: Env,
  input: Record<string, unknown>
): Promise<BusinessReimbursementRecord> {
  const snapshot = await readModuleSheet(env, BUSINESS_REIMBURSEMENT_SHEET_NAME, BUSINESS_REIMBURSEMENT_HEADERS);
  const totalPaid = numberValue(input.totalPaid);
  const businessAmount = numberValue(input.businessAmount);
  const reimbursedAmount = numberValue(input.reimbursedAmount);
  const reimbursementStatus = deriveReimbursementStatus(
    parseReimbursementStatus(input.reimbursementStatus) ?? "pending",
    reimbursedAmount,
    businessAmount
  );

  const record: BusinessReimbursementRecord = {
    reimbursementId: generateId("reimbursement"),
    sourceType: stringValue(input.sourceType),
    sourceId: stringValue(input.sourceId),
    cardId: stringValue(input.cardId),
    concept: stringValue(input.concept),
    totalPaid,
    businessAmount,
    personalAmount: "personalAmount" in input ? numberValue(input.personalAmount) : roundCurrency(totalPaid - businessAmount),
    reimbursementStatus,
    reimbursementDueDate: normalizeIsoDateValue(stringValue(input.reimbursementDueDate)),
    reimbursedAmount,
    reimbursedDate: normalizeIsoDateValue(stringValue(input.reimbursedDate)),
    notes: stringValue(input.notes),
    createdAt: new Date().toISOString()
  };

  await appendRow(env, BUSINESS_REIMBURSEMENT_SHEET_NAME, snapshot.headers, record);
  return record;
}

export async function updateBusinessReimbursement(
  env: Env,
  input: Record<string, unknown>
): Promise<BusinessReimbursementRecord | null> {
  const snapshot = await readModuleSheet(env, BUSINESS_REIMBURSEMENT_SHEET_NAME, BUSINESS_REIMBURSEMENT_HEADERS);
  const reimbursementId = stringValue(input.reimbursementId);
  const match = findRowByKey(snapshot, "reimbursementId", reimbursementId);

  if (!match) {
    return null;
  }

  const current = rowToBusinessReimbursement(snapshot.headers, match.row);
  const reimbursedAmount = "reimbursedAmount" in input ? numberValue(input.reimbursedAmount) : current.reimbursedAmount;
  const businessAmount = "businessAmount" in input ? numberValue(input.businessAmount) : current.businessAmount;
  const reimbursementStatus = deriveReimbursementStatus(
    parseReimbursementStatus(input.reimbursementStatus) ?? current.reimbursementStatus,
    reimbursedAmount,
    businessAmount
  );

  const updated: BusinessReimbursementRecord = {
    ...current,
    sourceType: "sourceType" in input ? stringValue(input.sourceType) : current.sourceType,
    sourceId: "sourceId" in input ? stringValue(input.sourceId) : current.sourceId,
    cardId: "cardId" in input ? stringValue(input.cardId) : current.cardId,
    concept: "concept" in input ? stringValue(input.concept) : current.concept,
    totalPaid: "totalPaid" in input ? numberValue(input.totalPaid) : current.totalPaid,
    businessAmount,
    personalAmount:
      "personalAmount" in input
        ? numberValue(input.personalAmount)
        : roundCurrency(("totalPaid" in input ? numberValue(input.totalPaid) : current.totalPaid) - businessAmount),
    reimbursementStatus,
    reimbursementDueDate:
      "reimbursementDueDate" in input
        ? normalizeIsoDateValue(stringValue(input.reimbursementDueDate))
        : current.reimbursementDueDate,
    reimbursedAmount,
    reimbursedDate:
      "reimbursedDate" in input ? normalizeIsoDateValue(stringValue(input.reimbursedDate)) : current.reimbursedDate,
    notes: "notes" in input ? stringValue(input.notes) : current.notes
  };

  await updateRow(env, BUSINESS_REIMBURSEMENT_SHEET_NAME, snapshot.headers, match.index, updated);
  return updated;
}

export async function registerReimbursementPayment(
  env: Env,
  input: Record<string, unknown>
): Promise<BusinessReimbursementRecord | null> {
  const reimbursementId = stringValue(input.reimbursementId);
  const reimbursement = await getBusinessReimbursement(env, reimbursementId);

  if (!reimbursement) {
    return null;
  }

  const paymentAmount = numberValue(input.paymentAmount);
  const updatedReimbursedAmount = roundCurrency(reimbursement.reimbursedAmount + paymentAmount);

  return updateBusinessReimbursement(env, {
    reimbursementId,
    reimbursedAmount: updatedReimbursedAmount,
    reimbursedDate: stringValue(input.reimbursedDate) || new Date().toISOString().slice(0, 10)
  });
}

export async function listAccountsPayable(env: Env): Promise<AccountPayableRecord[]> {
  const snapshot = await readModuleSheet(env, ACCOUNTS_PAYABLE_SHEET_NAME, ACCOUNTS_PAYABLE_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToAccountPayable(snapshot.headers, row))
    .sort((left, right) => left.dueDate.localeCompare(right.dueDate));
}

function readAccountsForWrite(env: Env) {
  sheetSnapshotCache.delete(sheetCacheKey(env, ACCOUNTS_PAYABLE_SHEET_NAME));
  return readModuleSheet(env, ACCOUNTS_PAYABLE_SHEET_NAME, ACCOUNTS_PAYABLE_HEADERS);
}

export async function createAccountPayable(env: Env, input: Record<string, unknown>): Promise<AccountPayableRecord> {
  const snapshot = await readAccountsForWrite(env);
  const key = input.requestId ? await cardWriteKey(`account-payable:${input.requestId}`) : undefined;
  const id = key ? "ap_" + key.id : generateId("ap");
  const amount = roundCurrency(numberValue(input.amount));
  const paidAmount = roundCurrency(numberValue(input.paidAmount));
  const record: AccountPayableRecord = {
    id,
    description: stringValue(input.description),
    amount,
    currency: normalizeCurrency(input.currency),
    dueDate: stringValue(input.dueDate),
    paidAmount,
    status: normalizePayableStatus(input.status, paidAmount, amount),
    ownerType: parseOwnerType(input.ownerType) ?? "Hogar",
    account: stringValue(input.account),
    createdBy: stringValue(input.createdBy) || "worker",
    createdAt: new Date().toISOString()
  };
  if (!key) {
    await appendRow(env, ACCOUNTS_PAYABLE_SHEET_NAME, snapshot.headers, record);
    return record;
  }
  const existing = findRowByKey(snapshot, "id", id);
  if (existing) return rowToAccountPayable(snapshot.headers, existing.row);
  try {
    await appendUniqueCardRows(env, ACCOUNTS_PAYABLE_SHEET_NAME, snapshot.headers, key, [record]);
  } catch (error) {
    const after = await readAccountsForWrite(env);
    const saved = findRowByKey(after, "id", id);
    if (saved) return rowToAccountPayable(after.headers, saved.row);
    throw error;
  }
  return record;
}

export async function updateAccountPayable(
  env: Env,
  id: string,
  input: Record<string, unknown>
): Promise<AccountPayableRecord | null> {
  const snapshot = await readAccountsForWrite(env);
  const match = findRowByKey(snapshot, "id", id);

  if (!match) {
    return null;
  }

  const current = rowToAccountPayable(snapshot.headers, match.row);
  const amount = "amount" in input ? roundCurrency(numberValue(input.amount)) : current.amount;
  const paidAmount = "paidAmount" in input ? roundCurrency(numberValue(input.paidAmount)) : current.paidAmount;
  const currency = "currency" in input ? normalizeCurrency(input.currency) : current.currency;
  const financialChange = "amount" in input || "paidAmount" in input || "currency" in input;
  if (financialChange && (amount <= 0 || paidAmount < 0 || paidAmount > amount || (current.paidAmount > 0 && current.currency !== currency))) {
    throw new AppError("validate", "El total no puede quedar por debajo de lo pagado ni cambiar de moneda después de un pago.", undefined, 409);
  }
  const updated: AccountPayableRecord = {
    ...current,
    description: "description" in input ? stringValue(input.description) : current.description,
    amount,
    currency,
    dueDate: "dueDate" in input ? stringValue(input.dueDate) : current.dueDate,
    paidAmount,
    status: normalizePayableStatus(input.status ?? (amount === current.amount && paidAmount === current.paidAmount ? current.status : undefined), paidAmount, amount),
    ownerType: "ownerType" in input ? parseOwnerType(input.ownerType) ?? current.ownerType : current.ownerType,
    account: "account" in input ? stringValue(input.account) : current.account,
    createdBy: "createdBy" in input ? stringValue(input.createdBy) : current.createdBy
  };

  await updateRow(env, ACCOUNTS_PAYABLE_SHEET_NAME, snapshot.headers, match.index,
    { ...updated, paymentReceipts: paymentReceipts(snapshot, match.row) }, "RAW");
  return updated;
}

export async function payAccountPayable(
  env: Env,
  input: { id: string; amount?: number; requestId?: string; currency?: "ARS" | "USD"; date?: string }
) {
  const snapshot = await readAccountsForWrite(env);
  const match = findRowByKey(snapshot, "id", input.id);

  if (!match) {
    return null;
  }

  const current = rowToAccountPayable(snapshot.headers, match.row);
  const receipts = JSON.parse(paymentReceipts(snapshot, match.row) || "[]") as
    Array<{ id: string; requested: number | null; amount: number; date: string; currency: string; recordedAt: string }>;
  if (input.currency && input.currency !== current.currency) {
    throw new AppError("validate", "La moneda del pago debe coincidir con la del vencimiento.", undefined, 409);
  }
  const requested = input.amount === undefined ? null : roundCurrency(input.amount);
  const receipt = input.requestId ? receipts.find(row => row.id === input.requestId) : undefined;
  if (receipt) {
    if (receipt.requested !== requested || receipt.date !== (input.date ?? "") || receipt.currency !== current.currency) {
      throw new AppError("validate", "Ese ID de pago ya se usó con otros datos.", undefined, 409);
    }
    return { item: current, applied: false };
  }
  if (input.requestId && snapshot.rows.some(row => paymentReceipts(snapshot, row).includes(`"id":"${input.requestId}"`))) {
    throw new AppError("validate", "Ese ID ya corresponde a un pago de otro vencimiento.", undefined, 409);
  }
  const outstanding = roundCurrency(current.amount - current.paidAmount);
  const delta = requested ?? outstanding;
  if (current.status === "PAID" || !Number.isFinite(delta) || delta <= 0 || delta > outstanding) {
    throw new AppError("validate", "El vencimiento ya está pagado o el importe supera su saldo.", undefined, 409);
  }
  const paidAmount = roundCurrency(current.paidAmount + delta);
  const updated: AccountPayableRecord = {
    ...current,
    paidAmount,
    status: normalizePayableStatus(undefined, paidAmount, current.amount)
  };

  if (input.requestId) receipts.push({ id: input.requestId, requested, amount: delta, date: input.date ?? "",
    currency: current.currency, recordedAt: new Date().toISOString() });
  const savedReceipts = JSON.stringify(receipts);
  if (savedReceipts.length > 49000) throw new AppError("validate", "El vencimiento llegó al límite de pagos registrados.", undefined, 409);
  await updateRow(env, ACCOUNTS_PAYABLE_SHEET_NAME, snapshot.headers, match.index, { ...updated, paymentReceipts: savedReceipts }, "RAW");
  return { item: updated, applied: true };
}

function paymentReceipts(snapshot: SheetSnapshot, row: string[]) {
  return normalizeCell(row[snapshot.headers.indexOf("paymentReceipts")]);
}

export async function summarizeBudgets(
  env: Env,
  transactions: TransactionRecord[],
  monthYear: string
): Promise<BudgetSummaryResponse> {
  const snapshot = await readModuleSheet(env, BUDGET_SHEET_NAME, BUDGET_HEADERS);
  const budgets = snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToBudget(snapshot.headers, row))
    .filter((budget) => budget.monthYear === monthYear);

  const spendingByCategory = new Map<string, number>();
  for (const transaction of transactions) {
    if (transaction.type !== "expense" || transaction.date.slice(0, 7) !== monthYear) continue;
    const category = normalizeForMatch(transaction.category);
    spendingByCategory.set(category, (spendingByCategory.get(category) ?? 0) + Number(transaction.amount || 0));
  }

  const items = budgets.map((budget) => {
    const spent = roundCurrency(spendingByCategory.get(normalizeForMatch(budget.category)) ?? 0);
    const available = roundCurrency(budget.monthlyLimit - spent);
    const percentUsed = budget.monthlyLimit > 0 ? Math.round((spent / budget.monthlyLimit) * 10000) / 100 : 0;

    return {
      budget,
      spent,
      available,
      percentUsed,
      exceeded: spent > budget.monthlyLimit
    };
  });

  return { monthYear, items };
}

export async function listBudgets(env: Env, monthYear?: string): Promise<BudgetRecord[]> {
  const snapshot = await readModuleSheet(env, BUDGET_SHEET_NAME, BUDGET_HEADERS);
  const budgets = snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToBudget(snapshot.headers, row));

  return (monthYear ? budgets.filter((budget) => budget.monthYear === monthYear) : budgets)
    .sort((left, right) =>
      left.monthYear.localeCompare(right.monthYear) ||
      left.ownerType.localeCompare(right.ownerType) ||
      left.category.localeCompare(right.category)
    );
}

export async function createBudget(env: Env, input: Record<string, unknown>): Promise<BudgetRecord> {
  const snapshot = await readModuleSheet(env, BUDGET_SHEET_NAME, BUDGET_HEADERS);
  const record: BudgetRecord = {
    id: generateId("budget"),
    category: stringValue(input.category),
    monthlyLimit: numberValue(input.monthlyLimit),
    monthYear: stringValue(input.monthYear),
    ownerType: parseOwnerType(input.ownerType) ?? "Hogar",
    createdAt: new Date().toISOString()
  };

  await appendRow(env, BUDGET_SHEET_NAME, snapshot.headers, record);
  return record;
}

export async function updateBudget(
  env: Env,
  id: string,
  input: Record<string, unknown>
): Promise<BudgetRecord | null> {
  const snapshot = await readModuleSheet(env, BUDGET_SHEET_NAME, BUDGET_HEADERS);
  const match = findRowByKey(snapshot, "id", id);

  if (!match) {
    return null;
  }

  const current = rowToBudget(snapshot.headers, match.row);
  const updated: BudgetRecord = {
    ...current,
    category: "category" in input ? stringValue(input.category) : current.category,
    monthlyLimit: "monthlyLimit" in input ? numberValue(input.monthlyLimit) : current.monthlyLimit,
    monthYear: "monthYear" in input ? stringValue(input.monthYear) : current.monthYear,
    ownerType: "ownerType" in input ? parseOwnerType(input.ownerType) ?? current.ownerType : current.ownerType
  };

  await updateRow(env, BUDGET_SHEET_NAME, snapshot.headers, match.index, updated);
  return updated;
}

export async function saveBudgetTargets(
  env: Env, monthYear: string,
  targets: Pick<BudgetRecord, "category" | "monthlyLimit" | "ownerType">[]
): Promise<{ items: BudgetRecord[]; created: number; updated: number }> {
  const keyFor = (budget: Pick<BudgetRecord, "category" | "ownerType">) =>
    JSON.stringify([monthYear, budget.ownerType, normalizeForMatch(budget.category)]);
  if (new Set(targets.map(keyFor)).size !== targets.length) {
    throw new AppError("validate", "Hay metas repetidas para la misma categoría y titular.", undefined, 400);
  }
  for (let attempt = 0; attempt < 2; attempt++) {
    invalidateSheetCaches(env, BUDGET_SHEET_NAME);
    const snapshot = await readModuleSheet(env, BUDGET_SHEET_NAME, BUDGET_HEADERS);
    const byCategory = new Map<string, { budget: BudgetRecord; index: number }[]>();
    for (const [index, row] of snapshot.rows.entries()) {
      const budget = rowToBudget(snapshot.headers, row);
      if (!budget.id || budget.monthYear !== monthYear) continue;
      const key = keyFor(budget);
      const matches = byCategory.get(key) ?? [];
      matches.push({ budget, index });
      byCategory.set(key, matches);
    }
    const sheetId = await getSheetIdByName(env, BUDGET_SHEET_NAME);
    const amountColumn = snapshot.headers.indexOf("monthlyLimit");
    const requests: object[] = [];
    const newRows: { values: { userEnteredValue: { stringValue: string } }[] }[] = [];
    const items: BudgetRecord[] = [];
    let updated = 0;
    for (const target of targets) {
      const key = keyFor(target);
      const matches = byCategory.get(key) ?? [];
      if (matches.length > 1) {
        throw new AppError("validate", `Hay más de una meta para ${target.category}. Revisá esas metas antes de guardar.`, undefined, 409);
      }
      const previous = matches[0];
      if (previous) {
        items.push({ ...previous.budget, monthlyLimit: target.monthlyLimit });
        if (target.monthlyLimit === previous.budget.monthlyLimit) continue;
        requests.push({ updateCells: {
          start: { sheetId, rowIndex: previous.index + 1, columnIndex: amountColumn },
          fields: "userEnteredValue", rows: [{ values: [{ userEnteredValue: { numberValue: target.monthlyLimit } }] }]
        } });
        updated++;
      } else {
        const unique = await cardWriteKey(`budget-target:${key}`);
        const budget = {
          ...target, monthYear, id: `budget-${unique.id}`, createdAt: new Date().toISOString()
        };
        items.push(budget);
        newRows.push({ values: buildRowValues(snapshot.headers, budget).map((stringValue) => ({ userEnteredValue: { stringValue } })) });
        requests.push({ createDeveloperMetadata: { developerMetadata: {
          metadataId: unique.metadataId, metadataKey: "finanzas_hogar_budget_target", metadataValue: budget.id,
          location: { spreadsheet: true }, visibility: "PROJECT"
        } } });
      }
    }
    if (newRows.length) requests.push({ appendCells: { sheetId, fields: "userEnteredValue", rows: newRows } });
    if (requests.length) {
      try {
        await sheetsRequest(env, ":batchUpdate", "sheet-write", { method: "POST", body: JSON.stringify({ requests }) });
      } catch (error) {
        if (attempt || !newRows.length) throw error;
        continue;
      } finally {
        invalidateSheetCaches(env, BUDGET_SHEET_NAME);
      }
    }
    return { items, created: newRows.length, updated };
  }
  throw new AppError("sheet-write", "No se pudieron guardar las metas de presupuesto.");
}

export async function duplicateBudgetsFromMonth(
  env: Env,
  input: { sourceMonthYear: string; targetMonthYear: string }
): Promise<{ sourceMonthYear: string; targetMonthYear: string; created: BudgetRecord[]; skipped: BudgetRecord[] }> {
  const existing = await listBudgets(env);
  const source = existing.filter((budget) => budget.monthYear === input.sourceMonthYear);
  const target = existing.filter((budget) => budget.monthYear === input.targetMonthYear);
  const created: BudgetRecord[] = [];
  const skipped: BudgetRecord[] = [];

  for (const budget of source) {
    const alreadyExists = target.some((item) =>
      normalizeForMatch(item.category) === normalizeForMatch(budget.category) &&
      item.ownerType === budget.ownerType
    );

    if (alreadyExists) {
      skipped.push(budget);
      continue;
    }

    created.push(
      await createBudget(env, {
        category: budget.category,
        monthlyLimit: budget.monthlyLimit,
        monthYear: input.targetMonthYear,
        ownerType: budget.ownerType
      })
    );
  }

  return { sourceMonthYear: input.sourceMonthYear, targetMonthYear: input.targetMonthYear, created, skipped };
}

export async function listPersonalGoals(env: Env, ownerId: string): Promise<PersonalGoalRecord[]> {
  const snapshot = await readModuleSheet(env, PERSONAL_GOAL_SHEET_NAME, PERSONAL_GOAL_HEADERS);
  return snapshot.rows
    .map((row) => rowToPersonalGoal(snapshot.headers, row))
    .filter((goal) => goal.ownerId === ownerId && goal.id && (goal.kind === "personal" || goal.targetAmount > 0))
    .sort((left, right) => right.createdAt.localeCompare(left.createdAt));
}

export async function createPersonalGoal(
  env: Env,
  ownerId: string,
  id: string,
  input: PersonalGoalInput
): Promise<{ goal: PersonalGoalRecord; created: boolean }> {
  validatePersonalGoal(input);
  const snapshot = await readModuleSheet(env, PERSONAL_GOAL_SHEET_NAME, PERSONAL_GOAL_HEADERS);
  const existing = findPersonalGoal(snapshot, ownerId, id);
  if (existing) return replayPersonalGoal(existing.goal, input);

  const now = new Date().toISOString();
  const goal = { ...input, id, ownerId, createdAt: now, updatedAt: now };
  const sheetId = await getSheetIdByName(env, PERSONAL_GOAL_SHEET_NAME);
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`personal-goal:${ownerId}:${id}`));
  const metadataId = (new DataView(digest).getUint32(0) & 0x7fffffff) || 1;

  try {
    // The unique marker and row are written together, including when Sheets retries the request.
    await sheetsRequest(env, ":batchUpdate", "sheet-write", {
      method: "POST",
      body: JSON.stringify({
        requests: [
          {
            createDeveloperMetadata: {
              developerMetadata: {
                metadataId,
                metadataKey: "finanzas_hogar_personal_goal",
                metadataValue: id,
                location: { spreadsheet: true },
                visibility: "PROJECT"
              }
            }
          },
          {
            appendCells: {
              sheetId,
              fields: "userEnteredValue",
              rows: [{
                values: buildRowValues(snapshot.headers, goal).map((value) => ({
                  userEnteredValue: { stringValue: value }
                }))
              }]
            }
          }
        ]
      })
    });
  } catch (error) {
    invalidateSheetCaches(env, PERSONAL_GOAL_SHEET_NAME);
    const latest = await readModuleSheet(env, PERSONAL_GOAL_SHEET_NAME, PERSONAL_GOAL_HEADERS);
    const prior = findPersonalGoal(latest, ownerId, id);
    if (prior) return replayPersonalGoal(prior.goal, input);
    throw error;
  }

  invalidateSheetCaches(env, PERSONAL_GOAL_SHEET_NAME);
  return { goal, created: true };
}

function replayPersonalGoal(goal: PersonalGoalRecord, input: PersonalGoalInput) {
  if (Object.entries(input).some(([field, value]) => goal[field as keyof PersonalGoalInput] !== value)) {
    throw new AppError("validate", "El objetivo ya existe con otros valores. Actualizá la lista para editarlo.", undefined, 409);
  }
  return { goal, created: false };
}

function validatePersonalGoal(goal: PersonalGoalInput) {
  const invalid = goal.kind === "personal"
    ? goal.currency || goal.targetAmount || goal.savedAmount || goal.spentAmount || goal.completed
    : !goal.currency || goal.targetAmount <= 0 || goal.progressPercent ||
      (goal.kind === "saving" ? goal.spentAmount || goal.completed : goal.savedAmount);
  if (invalid) {
    throw new AppError("validate", "Revisá los campos correspondientes al tipo de objetivo.", undefined, 400);
  }
}

export async function updatePersonalGoal(
  env: Env,
  ownerId: string,
  id: string,
  patch: PersonalGoalUpdate
): Promise<PersonalGoalRecord | null> {
  const snapshot = await readModuleSheet(env, PERSONAL_GOAL_SHEET_NAME, PERSONAL_GOAL_HEADERS);
  const match = findPersonalGoal(snapshot, ownerId, id);
  if (!match) return null;
  validatePersonalGoal({ ...match.goal, ...patch });

  const changes = { ...patch, updatedAt: new Date().toISOString() };
  const data = Object.entries(changes).map(([header, value]) => {
    const column = columnNumberToLetter(snapshot.headers.indexOf(header) + 1);
    return {
      range: `${PERSONAL_GOAL_SHEET_NAME}!${column}${match.index + 2}`,
      values: [[stringifyCellValue(value)]]
    };
  });

  await sheetsRequest(env, "/values:batchUpdate", "sheet-write", {
    method: "POST",
    body: JSON.stringify({ valueInputOption: "RAW", data })
  });
  invalidateSheetCaches(env, PERSONAL_GOAL_SHEET_NAME);
  return { ...match.goal, ...changes };
}

function findPersonalGoal(snapshot: SheetSnapshot, ownerId: string, id: string) {
  const ownerColumn = snapshot.headers.indexOf("ownerId");
  const idColumn = snapshot.headers.indexOf("id");
  const index = snapshot.rows.findIndex((row) => normalizeCell(row[ownerColumn]) === ownerId && normalizeCell(row[idColumn]) === id);
  return index < 0 ? null : { index, goal: rowToPersonalGoal(snapshot.headers, snapshot.rows[index]) };
}

async function readTaskSheet(env: Env): Promise<SheetSnapshot> {
  // Refresh between app and MCP requests, which can run in different isolates.
  sheetSnapshotCache.delete(sheetCacheKey(env, PERSONAL_TASK_SHEET_NAME));
  return readModuleSheet(env, PERSONAL_TASK_SHEET_NAME, PERSONAL_TASK_HEADERS);
}

function personalTaskRows(snapshot: SheetSnapshot, ownerId: string, includeDeleted = false) {
  const ownerColumn = snapshot.headers.indexOf("ownerId");
  const idColumn = snapshot.headers.indexOf("id");
  return snapshot.rows.flatMap((row, index) => {
    if (row[ownerColumn] !== ownerId || !row[idColumn]) return [];
    const values = rowToObject(snapshot.headers, row);
    if (values.deletedAt && !includeDeleted) return [];
    const task: PersonalTaskRecord = {
      dueTime: stringValue(values.dueTime), reminderMinutes: stringValue(values.reminderMinutes), notifiedAt: stringValue(values.notifiedAt),
      id: stringValue(values.id), title: stringValue(values.title), notes: stringValue(values.notes),
      dueDate: stringValue(values.dueDate), completedAt: stringValue(values.completedAt),
      createdAt: stringValue(values.createdAt), updatedAt: stringValue(values.updatedAt),
      assigneeId: stringValue(values.assigneeId) || ownerId,
      priority: TASK_PRIORITIES.find(value => value === values.priority) ?? "normal"
    };
    return [{ index, task, deleted: Boolean(values.deletedAt) }];
  });
}

export async function listPersonalTasks(env: Env, ownerId: string): Promise<PersonalTaskRecord[]> {
  return personalTaskRows(await readTaskSheet(env), ownerId).map(({ task }) => task).sort((left, right) => {
    if (left.completedAt || right.completedAt) return right.completedAt.localeCompare(left.completedAt);
    return (left.dueDate || "9999-12-31").localeCompare(right.dueDate || "9999-12-31") ||
      right.createdAt.localeCompare(left.createdAt);
  });
}

export async function createPersonalTask(env: Env, ownerId: string, id: string, input: PersonalTaskInput) {
  const snapshot = await readTaskSheet(env);
  validateSchedule(input);
  const existing = personalTaskRows(snapshot, ownerId, true).find(({ task }) => task.id === id);
  if (existing?.deleted) throw new AppError("validate", "La tarea ya fue eliminada.", undefined, 409);
  if (existing) return { task: existing.task, created: false };

  const now = new Date().toISOString();
  const assigneeId = input.assigneeId || ownerId;
  if (assigneeId !== ownerId && !(await getAppUserById(env, assigneeId))?.active) {
    throw new AppError("validate", "El responsable debe ser un usuario activo.", undefined, 400);
  }
  let task: PersonalTaskRecord = { ...input, assigneeId, priority: input.priority ?? "normal", id,
    createdAt: now, updatedAt: now, completedAt: "", notifiedAt: "" };
  const sheetId = await getSheetIdByName(env, PERSONAL_TASK_SHEET_NAME);
  const key = await cardWriteKey(`personal-task:${ownerId}:${id}`);
  const marker = { metadataId: key.metadataId, metadataKey: "fh_personal_task", metadataValue: key.id, visibility: "PROJECT" };
  const batch = (requests: unknown[]) => sheetsRequest(env, ":batchUpdate", "sheet-write", {
    method: "POST", body: JSON.stringify({ requests })
  });

  let created = true;
  try {
    await batch([
      { createDeveloperMetadata: { developerMetadata: { ...marker, location: { sheetId } } } },
      { appendCells: { sheetId, fields: "userEnteredValue", rows: [{
        values: buildRowValues(snapshot.headers, { ...task, ownerId }).map((stringValue) => ({ userEnteredValue: { stringValue } }))
      }] } }
    ]);
  } catch (error) {
    const saved = personalTaskRows(await readTaskSheet(env), ownerId).find((row) => row.task.id === id);
    if (!saved) throw error;
    task = saved.task;
    created = false;
  }
  // The coordinator still owns the write slot. Only keep the marker during the Sheets write and its retries.
  try {
    await batch([{ deleteDeveloperMetadata: { dataFilter: { developerMetadataLookup: marker } } }]);
  } catch {
    console.warn("[tareas] No se pudo liberar la marca temporal de creación.");
  }
  return { task, created };
}

export async function updatePersonalTask(env: Env, ownerId: string, id: string, patch: PersonalTaskUpdate) {
  const snapshot = await readTaskSheet(env);
  const match = personalTaskRows(snapshot, ownerId).find(({ task }) => task.id === id);
  if (!match) return null;

  const { completed, deleted, acknowledge, ...fields } = patch;
  if (fields.assigneeId !== undefined) {
    fields.assigneeId ||= ownerId;
    if (fields.assigneeId !== ownerId && fields.assigneeId !== match.task.assigneeId &&
        !(await getAppUserById(env, fields.assigneeId))?.active) {
      throw new AppError("validate", "El responsable debe ser un usuario activo.", undefined, 400);
    }
  }
  const now = new Date().toISOString();
  const completedAt = completed === undefined ? match.task.completedAt : completed ? match.task.completedAt || now : "";
  const merged = { ...match.task, ...fields };
  if (fields.dueDate === "" && fields.dueTime === undefined) merged.dueTime = "";
  if (!merged.dueTime && fields.reminderMinutes === undefined) merged.reminderMinutes = "";
  validateSchedule(merged);
  const scheduled = reminderAt(merged);
  if (acknowledge && (completedAt || !scheduled || scheduled !== acknowledge || scheduled > now)) {
    throw new AppError("validate", "Ese aviso cambió o todavía no corresponde. Consultá los recordatorios.", undefined, 409);
  }
  const rescheduled = scheduled !== reminderAt(match.task) || Boolean(match.task.completedAt && !completedAt);
  const notifiedAt = rescheduled ? "" : acknowledge ? match.task.notifiedAt || now : match.task.notifiedAt;
  const changes = deleted ? { title: "", notes: "", dueDate: "", dueTime: "", reminderMinutes: "", notifiedAt: "",
    assigneeId: "", priority: "normal" as const, deletedAt: now } :
    { ...fields, dueTime: merged.dueTime, reminderMinutes: merged.reminderMinutes, completedAt, notifiedAt };
  if (!deleted && Object.entries(changes).every(([field, value]) => match.task[field as keyof PersonalTaskRecord] === value)) return match.task;

  const updated = { ...match.task, ...changes, updatedAt: now };
  const data = Object.entries({ ...changes, updatedAt: now }).map(([header, value]) => ({
    range: `${PERSONAL_TASK_SHEET_NAME}!${columnNumberToLetter(snapshot.headers.indexOf(header) + 1)}${match.index + 2}`,
    values: [[value]]
  }));
  await sheetsRequest(env, "/values:batchUpdate", "sheet-write", {
    method: "POST", body: JSON.stringify({ valueInputOption: "RAW", data })
  });
  return deleted ? null : updated;
}

export async function listAppUsers(env: Env): Promise<AppUserRecord[]> {
  const snapshot = await readModuleSheet(env, APP_USER_SHEET_NAME, APP_USER_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToAppUser(snapshot.headers, row))
    .sort((left, right) => left.displayName.localeCompare(right.displayName));
}

export async function listActiveAssignees(env: Env): Promise<Array<Pick<AppUserRecord, "userId" | "displayName">>> {
  const users = await listAppUsers(env);
  return users.filter((user) => user.active).map(({ userId, displayName }) => ({ userId, displayName }));
}

export async function getAppUserByUsername(env: Env, username: string): Promise<AppUserRecord | null> {
  const normalized = normalizeForMatch(username);
  const users = await listAppUsers(env);
  return users.find((user) => normalizeForMatch(user.username) === normalized) ?? null;
}

export async function getAppUserById(env: Env, userId: string): Promise<AppUserRecord | null> {
  const snapshot = await readModuleSheet(env, APP_USER_SHEET_NAME, APP_USER_HEADERS);
  const match = findRowByKey(snapshot, "userId", userId.trim());
  return match ? rowToAppUser(snapshot.headers, match.row) : null;
}

export async function verifyAppUserCredentials(
  env: Env,
  username: string,
  password: string
): Promise<SessionUser | null> {
  const user = await getAppUserByUsername(env, username);

  if (!user || !user.active) {
    return null;
  }

  const computedHash = await hashPassword(password, user.passwordSalt);
  if (computedHash !== user.passwordHash) {
    return null;
  }

  return toSessionUser(user);
}

export async function bootstrapDefaultUsers(
  env: Env,
  input: {
    leandroPassword: string;
    johanaPassword: string;
    leandroDisplayName?: string;
    johanaDisplayName?: string;
  }
): Promise<AppUserRecord[]> {
  const existing = await listAppUsers(env);
  if (existing.length > 0) {
    throw new AppError("validate", "Bootstrap already completed.", undefined, 409);
  }

  const users: AppUserRecord[] = [];
  users.push(
    await createAppUser(env, {
      username: "leandro",
      displayName: input.leandroDisplayName || "Leandro",
      role: "superadmin",
      password: input.leandroPassword,
      active: true
    })
  );
  users.push(
    await createAppUser(env, {
      username: "johana",
      displayName: input.johanaDisplayName || "Johana",
      role: "user",
      password: input.johanaPassword,
      active: true
    })
  );

  return users;
}

export async function createAppUser(
  env: Env,
  input: {
    username: string;
    displayName: string;
    role?: AppUserRole;
    password: string;
    active?: boolean;
  }
): Promise<AppUserRecord> {
  const snapshot = await readModuleSheet(env, APP_USER_SHEET_NAME, APP_USER_HEADERS);
  const username = stringValue(input.username);
  if (!username) {
    throw new AppError("validate", 'Field "username" is required.', undefined, 400);
  }

  const exists = snapshot.rows
    .map((row) => rowToAppUser(snapshot.headers, row))
    .some((user) => normalizeForMatch(user.username) === normalizeForMatch(username));

  if (exists) {
    throw new AppError("validate", "Username already exists.", undefined, 409);
  }

  const salt = generateSalt();
  const now = new Date().toISOString();
  const record: AppUserRecord = {
    userId: generateId("user"),
    username,
    displayName: stringValue(input.displayName) || username,
    role: normalizeUserRole(input.role),
    passwordHash: await hashPassword(input.password, salt),
    passwordSalt: salt,
    active: booleanValue(input.active, true),
    createdAt: now,
    updatedAt: now
  };

  await appendRow(env, APP_USER_SHEET_NAME, snapshot.headers, record);
  return record;
}

export async function updateAppUser(
  env: Env,
  userId: string,
  input: {
    username?: string;
    displayName?: string;
    role?: AppUserRole;
    password?: string;
    active?: boolean;
  }
): Promise<AppUserRecord | null> {
  const snapshot = await readModuleSheet(env, APP_USER_SHEET_NAME, APP_USER_HEADERS);
  const match = findRowByKey(snapshot, "userId", userId.trim());

  if (!match) {
    return null;
  }

  const current = rowToAppUser(snapshot.headers, match.row);
  let nextSalt = current.passwordSalt;
  let nextHash = current.passwordHash;

  if (input.password && stringValue(input.password)) {
    nextSalt = generateSalt();
    nextHash = await hashPassword(input.password, nextSalt);
  }

  const updated: AppUserRecord = {
    ...current,
    username: input.username ? stringValue(input.username) : current.username,
    displayName: input.displayName ? stringValue(input.displayName) : current.displayName,
    role: input.role ? normalizeUserRole(input.role) : current.role,
    passwordHash: nextHash,
    passwordSalt: nextSalt,
    active: typeof input.active === "boolean" ? input.active : current.active,
    updatedAt: new Date().toISOString()
  };

  await updateRow(env, APP_USER_SHEET_NAME, snapshot.headers, match.index, updated);
  return updated;
}

export async function getBrandingSettings(env: Env): Promise<AppBrandingSettings> {
  const records = await listAppSettings(env);
  const map = records.reduce<Record<string, string>>((acc, item) => {
    acc[item.settingKey] = item.settingValue;
    return acc;
  }, {});

  return {
    appName: map.appName || "FinanzasHogar",
    logoUrl: map.logoUrl || ""
  };
}

export async function updateBrandingSettings(
  env: Env,
  input: { appName?: string; logoUrl?: string }
): Promise<AppBrandingSettings> {
  const snapshot = await readModuleSheet(env, APP_SETTINGS_SHEET_NAME, APP_SETTINGS_HEADERS);

  if ("appName" in input) {
    await upsertAppSettingWithSnapshot(env, snapshot, "appName", stringValue(input.appName));
  }

  if ("logoUrl" in input) {
    await upsertAppSettingWithSnapshot(env, snapshot, "logoUrl", stringValue(input.logoUrl));
  }

  const nextMap = snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToAppSetting(snapshot.headers, row))
    .reduce<Record<string, string>>((acc, item) => {
      acc[item.settingKey] = item.settingValue;
      return acc;
    }, {});

  if ("appName" in input) {
    nextMap.appName = stringValue(input.appName);
  }

  if ("logoUrl" in input) {
    nextMap.logoUrl = stringValue(input.logoUrl);
  }

  return {
    appName: nextMap.appName || "FinanzasHogar",
    logoUrl: nextMap.logoUrl || ""
  };
}

async function listAppSettings(env: Env): Promise<AppSettingsRecord[]> {
  const snapshot = await readModuleSheet(env, APP_SETTINGS_SHEET_NAME, APP_SETTINGS_HEADERS);
  return snapshot.rows
    .filter((row) => row.some((cell) => normalizeCell(cell) !== ""))
    .map((row) => rowToAppSetting(snapshot.headers, row));
}

async function upsertAppSetting(env: Env, settingKey: string, settingValue: string): Promise<void> {
  const snapshot = await readModuleSheet(env, APP_SETTINGS_SHEET_NAME, APP_SETTINGS_HEADERS);
  await upsertAppSettingWithSnapshot(env, snapshot, settingKey, settingValue);
}

async function upsertAppSettingWithSnapshot(
  env: Env,
  snapshot: SheetSnapshot,
  settingKey: string,
  settingValue: string
): Promise<void> {
  const match = findRowByKey(snapshot, "settingKey", settingKey);
  const record: AppSettingsRecord = {
    settingKey,
    settingValue,
    updatedAt: new Date().toISOString()
  };

  if (match) {
    await updateRow(env, APP_SETTINGS_SHEET_NAME, snapshot.headers, match.index, record);
    return;
  }

  await appendRow(env, APP_SETTINGS_SHEET_NAME, snapshot.headers, record);
}

export async function getCardsDashboard(env: Env, yearMonth = currentYearMonthString()): Promise<CardsDashboardResponse> {
  const [cards, statements, forecast, reimbursements] = await Promise.all([
    listCards(env),
    listCardSummaries(env),
    getInstallmentForecast(env).catch((error) => {
      console.error("[cards-dashboard] forecast-failed", error);
      return emptyInstallmentForecast();
    }),
    listBusinessReimbursements(env).catch((error) => {
      console.error("[cards-dashboard] reimbursements-failed", error);
      return [] as BusinessReimbursementRecord[];
    })
  ]);
  const statementsForMonth = statements
    .filter((statement) => statementYearMonth(statement) === yearMonth)
    .sort((left, right) => left.dueDate.localeCompare(right.dueDate));
  const statementPayments = buildStatementPaymentDashboardItems(statementsForMonth, cards);

  return {
    yearMonth,
    activeCards: cards.filter((card) => card.active).length,
    inactiveCards: cards.filter((card) => !card.active).length,
    statementCount: statements.length,
    statementsTotal: roundCurrency(statements.reduce((sum, item) => sum + item.totalAmount, 0)),
    statementsTotalForMonth: roundCurrency(statementPayments.reduce((sum, item) => sum + item.totalAmount, 0)),
    statementsPaidForMonth: roundCurrency(statementPayments.reduce((sum, item) => sum + item.paidAmount, 0)),
    statementsRemainingForMonth: roundCurrency(statementPayments.reduce((sum, item) => sum + item.remainingAmount, 0)),
    minimumPaymentsTotal: roundCurrency(statements.reduce((sum, item) => sum + item.minimumPayment, 0)),
    pendingInstallmentsThisMonth: forecast.thisMonth.items.length,
    pendingInstallmentsNextMonth: forecast.nextMonth.items.length,
    pendingInstallmentsThirdMonth: forecast.thirdMonth.items.length,
    businessPending: forecast.businessPending,
    personalPending: forecast.personalPending,
    reimbursementsPending: reimbursements.filter((item) => item.reimbursementStatus === "pending").length,
    reimbursementsPartial: reimbursements.filter((item) => item.reimbursementStatus === "partial").length,
    reimbursementsPaid: reimbursements.filter((item) => item.reimbursementStatus === "paid").length,
    reimbursableAmountPending: roundCurrency(
      reimbursements
        .filter((item) => item.reimbursementStatus !== "paid")
        .reduce((sum, item) => sum + Math.max(0, item.businessAmount - item.reimbursedAmount), 0)
    ),
    statementPayments
  };
}

function emptyInstallmentForecast(): InstallmentForecastResponse {
  const baseYearMonth = currentYearMonthString();
  return {
    thisMonth: { yearMonth: baseYearMonth, totalAmount: 0, items: [] },
    nextMonth: { yearMonth: addMonthsToYearMonth(baseYearMonth, 1), totalAmount: 0, items: [] },
    thirdMonth: { yearMonth: addMonthsToYearMonth(baseYearMonth, 2), totalAmount: 0, items: [] },
    totalPending: 0,
    businessPending: 0,
    personalPending: 0,
    filters: {}
  };
}

function applyInstallmentFilters(
  installments: InstallmentDetailRecord[],
  filters: InstallmentFilters
): InstallmentDetailRecord[] {
  return installments.filter((item) => {
    if (filters.cardId && item.cardId !== filters.cardId) {
      return false;
    }

    if (filters.ownerType && item.ownerType !== filters.ownerType) {
      return false;
    }

    if (filters.reimbursementStatus && item.reimbursementStatus !== filters.reimbursementStatus) {
      return false;
    }

    return true;
  });
}

function buildForecastBucket(yearMonth: string, items: InstallmentDetailRecord[]) {
  return {
    yearMonth,
    totalAmount: roundCurrency(items.reduce((sum, item) => sum + item.amount, 0)),
    items
  };
}

function expandInstallmentDetail(installment: InstallmentDetailRecord): InstallmentDetailRecord[] {
  const remainingCount = Math.max(1, installment.installmentTotal - installment.installmentNumber + 1);
  const expanded: InstallmentDetailRecord[] = [];

  for (let offset = 0; offset < remainingCount; offset += 1) {
    const dueDate = addMonthsToDateString(installment.dueDate, offset);

    expanded.push({
      ...installment,
      dueDate,
      dueMonth: dueDate.slice(0, 7)
    });
  }

  return expanded;
}

async function syncInstallmentReimbursement(env: Env, installment: InstallmentDetailRecord): Promise<void> {
  const existing = await getReimbursementBySource(env, "installment", installment.installmentId);

  if (installment.businessAmount <= 0 || installment.ownerType === "personal") {
    if (existing) {
      await updateBusinessReimbursement(env, {
        reimbursementId: existing.reimbursementId,
        businessAmount: 0,
        personalAmount: installment.amount,
        reimbursementStatus: "paid",
        notes: installment.notes
      });
    }

    return;
  }

  const reimbursementPayload = {
    sourceType: "installment",
    sourceId: installment.installmentId,
    cardId: installment.cardId,
    concept: installment.merchant || `Cuota ${installment.installmentNumber}/${installment.installmentTotal}`,
    totalPaid: installment.amount,
    businessAmount: installment.businessAmount,
    personalAmount: installment.personalAmount,
    reimbursementStatus: installment.reimbursementStatus,
    reimbursementDueDate: installment.dueDate,
    notes: installment.notes
  };

  if (existing) {
    await updateBusinessReimbursement(env, {
      reimbursementId: existing.reimbursementId,
      ...reimbursementPayload
    });
    return;
  }

  await createBusinessReimbursement(env, reimbursementPayload);
}

async function getReimbursementBySource(
  env: Env,
  sourceType: string,
  sourceId: string
): Promise<BusinessReimbursementRecord | null> {
  const reimbursements = await listBusinessReimbursements(env);
  return (
    reimbursements.find((item) => item.sourceType === sourceType && item.sourceId === sourceId) ?? null
  );
}

async function getCardById(env: Env, cardId: string): Promise<CardRecord | null> {
  const cards = await listCards(env);
  return cards.find((card) => card.cardId === cardId) ?? null;
}

function sheetCacheKey(env: Env, sheetName: string): string {
  return `${getSanitizedSpreadsheetId(env)}::${sheetName}`;
}

function spreadsheetCacheKey(env: Env): string {
  return getSanitizedSpreadsheetId(env);
}

function cloneSheetSnapshot(snapshot: SheetSnapshot): SheetSnapshot {
  return {
    headers: [...snapshot.headers],
    rows: snapshot.rows.map((row) => [...row])
  };
}

function readCacheEntryValue<T>(cache: Map<string, CacheEntry<T>>, key: string): T | null {
  const entry = cache.get(key);
  if (!entry) return null;
  if (entry.expiresAt <= Date.now()) {
    cache.delete(key);
    return null;
  }
  return entry.value ?? null;
}

async function resolveCached<T>(
  cache: Map<string, CacheEntry<T>>,
  key: string,
  ttlMs: number,
  loader: () => Promise<T>
): Promise<T> {
  const cached = readCacheEntryValue(cache, key);
  if (cached !== null) return cached;

  // Cloudflare binds pending I/O to the request that started it. Share completed values only.
  const entry = cache.get(key) ?? { expiresAt: Date.now() + ttlMs };
  cache.set(key, entry);
  const value = await loader();
  if (cache.get(key) === entry) cache.set(key, { value, expiresAt: Date.now() + ttlMs });
  return value;
}

function invalidateSheetCaches(env: Env, sheetName: string): void {
  const key = sheetCacheKey(env, sheetName);
  moduleSetupCache.delete(key);
  sheetSnapshotCache.delete(key);
}

function invalidateSpreadsheetSheetList(env: Env): void {
  spreadsheetSheetsCache.delete(spreadsheetCacheKey(env));
}

const CARD_LEDGER = { sheetName: "OperacionesTarjeta", headers: ["eventId", "part", "payload", "recordedAt", "actor"] };

export async function readCardLedgerEvents(env: Env, fresh = false): Promise<Map<string, string[]>> {
  if (fresh) invalidateSheetCaches(env, CARD_LEDGER.sheetName);
  const snapshot = await readModuleSheet(env, CARD_LEDGER.sheetName, CARD_LEDGER.headers);
  const events = new Map<string, string[]>();
  for (const row of snapshot.rows) {
    const { eventId, part, payload } = rowToObject(snapshot.headers, row);
    if (!eventId || !payload) continue;
    const entries = events.get(eventId) ?? [];
    entries[Number(part)] = payload;
    events.set(eventId, entries);
  }
  return events;
}

export async function appendCardLedgerEvent(env: Env, requestId: string, parts: string[]): Promise<boolean> {
  const snapshot = await readModuleSheet(env, CARD_LEDGER.sheetName, CARD_LEDGER.headers);
  const recordedAt = new Date().toISOString();
  try {
    await appendUniqueCardRows(env, CARD_LEDGER.sheetName, snapshot.headers, await cardWriteKey(`ledger:${requestId}`),
      parts.map((payload, part) => ({ eventId: requestId, part, payload, recordedAt, actor: env.cardAuditActor ?? "app" })));
  } catch (error) {
    const prior = (await readCardLedgerEvents(env, true)).get(requestId);
    if (!prior) throw error;
    if (JSON.stringify(prior) !== JSON.stringify(parts)) {
      throw new AppError("validate", "El identificador de operación ya se usó con otros datos.", undefined, 409);
    }
    return false;
  }
  return true;
}

async function cardWriteKey(requestId: string) {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`finanzas-hogar:${requestId}`));
  return {
    id: Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join(""),
    metadataId: (new DataView(digest).getUint32(0) & 0x7fffffff) || 1
  };
}

async function appendUniqueCardRows(env: Env, sheetName: string, headers: string[],
  key: { id: string; metadataId: number }, records: Array<Record<string, string | number | boolean>>
): Promise<void> {
  const sheetId = await getSheetIdByName(env, sheetName);
  const rows = records.map((record) => ({ values: buildRowValues(headers, record)
    .map((stringValue) => ({ userEnteredValue: { stringValue } })) }));
  await sheetsRequest(env, ":batchUpdate", "sheet-write", {
    method: "POST",
    body: JSON.stringify({ requests: [
      { createDeveloperMetadata: { developerMetadata: {
        metadataId: key.metadataId, metadataKey: "finanzas_hogar_card_event", metadataValue: key.id,
        location: { spreadsheet: true }, visibility: "PROJECT"
      } } },
      { appendCells: { sheetId, fields: "userEnteredValue", rows } }
    ] })
  });
  invalidateSheetCaches(env, sheetName);
}

async function ensureModuleSheet(env: Env, config: ModuleSheetConfig): Promise<ModuleSheetSetupStatus> {
  const key = sheetCacheKey(env, config.sheetName);

  return resolveCached(moduleSetupCache, key, MODULE_SETUP_CACHE_TTL_MS, async () => {
    const existingSheets = await getSpreadsheetSheets(env);
    const existingSheet = existingSheets.find((sheet) => sheet.title === config.sheetName);
    let created = false;
    let addedHeaders: string[] = [];

    if (!existingSheet) {
      try {
        await addSheet(env, config.sheetName);
        created = true;
      } catch (error) {
        if (!(error instanceof AppError) || !error.details?.startsWith("status=400")) throw error;
        invalidateSpreadsheetSheetList(env);
        const sheets = await getSpreadsheetSheets(env);
        if (!sheets.some((sheet) => sheet.title === config.sheetName)) throw error;
      }
    }

    const currentHeaders = await readHeaders(env, config.sheetName);

    if (currentHeaders.length === 0) {
      await writeHeaders(env, config.sheetName, config.headers);
      return {
        sheetName: config.sheetName,
        created,
        addedHeaders: [...config.headers],
        headers: [...config.headers]
      };
    }

    const missingHeaders = config.headers.filter((header) => !currentHeaders.includes(header));
    if (missingHeaders.length > 0) {
      await appendHeaders(env, config.sheetName, currentHeaders.length + 1, missingHeaders);
      addedHeaders = [...missingHeaders];
    }

    return {
      sheetName: config.sheetName,
      created,
      addedHeaders,
      headers: [...currentHeaders, ...addedHeaders]
    };
  });
}

async function readModuleSheet(
  env: Env,
  sheetName: string,
  headers: readonly string[]
): Promise<SheetSnapshot> {
  const prefetched = prefetchedValues(env, sheetName);
  if (prefetched) {
    const snapshot = completeModuleSnapshot(prefetched, headers);
    if (snapshot) return snapshot;
  }

  const cached = readCacheEntryValue(sheetSnapshotCache, sheetCacheKey(env, sheetName));
  if (cached) {
    return cloneSheetSnapshot(cached);
  }

  const snapshot = await resolveCached(
    sheetSnapshotCache,
    sheetCacheKey(env, sheetName),
    SHEET_SNAPSHOT_CACHE_TTL_MS,
    async () => {
      const readValues = async () => {
        const response = await sheetsRequest(
          env,
          `/values/${encodeURIComponent(`${sheetName}${DEFAULT_SHEET_RANGE_SUFFIX}`)}?majorDimension=ROWS`,
          "sheet-read"
        );
        return ((await response.json()) as GoogleValuesResponse).values ?? [];
      };

      try {
        const snapshot = completeModuleSnapshot(await readValues(), headers);
        if (snapshot) return snapshot;
      } catch (error) {
        if (!isMissingSheetRange(error)) throw error;
      }

      await ensureModuleSheet(env, { sheetName, headers });
      const values = await readValues();
      const detectedHeaders = values[0]?.map((header) => normalizeCell(header)).filter(Boolean) ?? [...headers];

      return {
        headers: detectedHeaders,
        rows: values.slice(1)
      };
    }
  );

  return cloneSheetSnapshot(snapshot);
}

function completeModuleSnapshot(values: string[][], requiredHeaders: readonly string[]): SheetSnapshot | null {
  const headers = values[0]?.map((header) => normalizeCell(header)).filter(Boolean) ?? [];
  if (!requiredHeaders.every((header) => headers.includes(header))) return null;
  return { headers, rows: values.slice(1) };
}

async function appendRow(
  env: Env,
  sheetName: string,
  headers: string[],
  record: Record<string, string | number | boolean>
): Promise<void> {
  await appendRows(env, sheetName, headers, [record]);
}

async function appendRows(
  env: Env,
  sheetName: string,
  headers: string[],
  records: Array<Record<string, string | number | boolean>>
): Promise<void> {
  if (records.length === 0) {
    return;
  }

  await sheetsRequest(
    env,
    `/values/${encodeURIComponent(`${sheetName}!A1:Z1`)}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    "sheet-write",
    {
      method: "POST",
      body: JSON.stringify({
        majorDimension: "ROWS",
        values: records.map((record) => buildRowValues(headers, record))
      })
    }
  );

  invalidateSheetCaches(env, sheetName);
}

async function updateRow(
  env: Env,
  sheetName: string,
  headers: string[],
  rowIndex: number,
  record: Record<string, string | number | boolean>,
  valueInputOption: "RAW" | "USER_ENTERED" = "USER_ENTERED"
): Promise<void> {
  const rowNumber = rowIndex + 2;
  const endColumn = columnNumberToLetter(headers.length);

  await sheetsRequest(
    env,
    `/values/${encodeURIComponent(`${sheetName}!A${rowNumber}:${endColumn}${rowNumber}`)}?valueInputOption=${valueInputOption}`,
    "sheet-write",
    {
      method: "PUT",
      body: JSON.stringify({
        majorDimension: "ROWS",
        values: [buildRowValues(headers, record)]
      })
    }
  );

  invalidateSheetCaches(env, sheetName);
}

async function deleteSheetRow(env: Env, sheetName: string, rowIndex: number): Promise<void> {
  const sheetId = await getSheetIdByName(env, sheetName);
  const startIndex = rowIndex + 1;

  await sheetsRequest(env, ":batchUpdate", "sheet-delete", {
    method: "POST",
    body: JSON.stringify({
      requests: [
        {
          deleteDimension: {
            range: {
              sheetId,
              dimension: "ROWS",
              startIndex,
              endIndex: startIndex + 1
            }
          }
        }
      ]
    })
  });

  invalidateSheetCaches(env, sheetName);
}

async function getSpreadsheetSheets(env: Env): Promise<Array<{ sheetId: number; title: string }>> {
  return resolveCached(
    spreadsheetSheetsCache,
    spreadsheetCacheKey(env),
    SPREADSHEET_SHEETS_CACHE_TTL_MS,
    async () => {
      const response = await sheetsRequest(
        env,
        `?fields=${encodeURIComponent("sheets(properties(sheetId,title))")}`,
        "sheet-read"
      );
      const data = (await response.json()) as GoogleSpreadsheetResponse;

      return (data.sheets ?? [])
        .map((sheet) => ({
          sheetId: sheet.properties?.sheetId ?? -1,
          title: sheet.properties?.title ?? ""
        }))
        .filter((sheet) => sheet.sheetId >= 0 && sheet.title);
    }
  );
}

async function getSheetIdByName(env: Env, sheetName: string): Promise<number> {
  const sheets = await getSpreadsheetSheets(env);
  const match = sheets.find((sheet) => sheet.title === sheetName);

  if (!match) {
    throw new AppError("sheet-read", `Sheet "${sheetName}" was not found in the configured spreadsheet.`);
  }

  return match.sheetId;
}

async function addSheet(env: Env, sheetName: string): Promise<void> {
  await sheetsRequest(env, ":batchUpdate", "setup", {
    method: "POST",
    body: JSON.stringify({
      requests: [
        {
          addSheet: {
            properties: {
              title: sheetName,
              gridProperties: {
                frozenRowCount: 1
              }
            }
          }
        }
      ]
    })
  });

  invalidateSpreadsheetSheetList(env);
  invalidateSheetCaches(env, sheetName);
}

async function readHeaders(env: Env, sheetName: string): Promise<string[]> {
  const response = await sheetsRequest(env, `/values/${encodeURIComponent(`${sheetName}!1:1`)}?majorDimension=ROWS`, "sheet-read");
  const data = (await response.json()) as GoogleValuesResponse;
  return data.values?.[0]?.map((header) => normalizeCell(header)).filter(Boolean) ?? [];
}

async function writeHeaders(env: Env, sheetName: string, headers: readonly string[]): Promise<void> {
  const range = `${sheetName}!A1:${columnNumberToLetter(headers.length)}1`;

  await sheetsRequest(env, `/values/${encodeURIComponent(range)}?valueInputOption=RAW`, "sheet-write", {
    method: "PUT",
    body: JSON.stringify({
      majorDimension: "ROWS",
      values: [headers]
    })
  });

  invalidateSheetCaches(env, sheetName);
}

async function appendHeaders(
  env: Env,
  sheetName: string,
  startColumnNumber: number,
  headers: readonly string[]
): Promise<void> {
  const startColumn = columnNumberToLetter(startColumnNumber);
  const endColumn = columnNumberToLetter(startColumnNumber + headers.length - 1);
  const range = `${sheetName}!${startColumn}1:${endColumn}1`;

  await sheetsRequest(env, `/values/${encodeURIComponent(range)}?valueInputOption=RAW`, "sheet-write", {
    method: "PUT",
    body: JSON.stringify({
      majorDimension: "ROWS",
      values: [headers]
    })
  });

  invalidateSheetCaches(env, sheetName);
}

async function sheetsRequest(
  env: Env,
  path: string,
  step: AppErrorStep,
  init?: RequestInit
): Promise<Response> {
  const accessToken = await getGoogleAccessToken(env);
  const spreadsheetId = getSanitizedSpreadsheetId(env);
  const url = `${GOOGLE_SHEETS_API}/${spreadsheetId}${path}`;

  const response = await fetchSheetsWithRetry(url, {
    ...init,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
      ...(init?.headers ?? {})
    }
  });

  if (!response.ok) {
    const body = await response.text();
    if (response.status === 429) {
      throw new AppError(
        step,
        "Google Sheets alcanzó un límite temporal de lecturas. Esperá unos segundos y probá de nuevo.",
        `status=${response.status} body=${body}`,
        429
      );
    }

    throw new AppError(step, "Google Sheets module request failed.", `status=${response.status} body=${body}`);
  }

  return response;
}

async function fetchSheetsWithRetry(url: string, init: RequestInit): Promise<Response> {
  const maxAttempts = 4;

  for (let attempt = 1; attempt <= maxAttempts; attempt += 1) {
    const response = await fetch(url, init);

    if (response.ok || !shouldRetrySheetsResponse(response.status) || attempt === maxAttempts) {
      return response;
    }

    const retryAfterHeader = response.headers.get("retry-after");
    const retryAfterMilliseconds = retryAfterHeader ? Number(retryAfterHeader) * 1000 : 0;
    response.body?.cancel().catch(() => undefined);
    await sleep(Math.max(retryAfterMilliseconds, 600 * attempt));
  }

  return fetch(url, init);
}

function shouldRetrySheetsResponse(status: number): boolean {
  return status === 429 || status === 500 || status === 502 || status === 503 || status === 504;
}

function sleep(milliseconds: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}

function parseCardSummaryText(
  rawText: string,
  fallback: { statementDate: string; closingDate: string; dueDate: string; currency: string }
): ParsedSummaryImport {
  const normalizedText = rawText.replace(/\r/g, "");
  const lines = normalizedText
    .split("\n")
    .map((line) => line.trim())
    .filter(Boolean);
  const referenceYear = currentYear();
  const closingDate =
    detectLabeledDate(normalizedText, [/fecha de cierre/i, /\bcierre\b/i], referenceYear) || fallback.closingDate;
  const dueDate =
    detectLabeledDate(normalizedText, [/fecha de vencimiento/i, /\bvencimiento\b/i, /pago hasta/i], referenceYear) ||
    fallback.dueDate;
  const statementDate =
    detectLabeledDate(normalizedText, [/fecha del resumen/i, /\bresumen\b/i, /periodo/i], referenceYear) ||
    fallback.statementDate ||
    closingDate;
  const totalAmount =
    detectLabeledAmount(normalizedText, [/total a pagar/i, /saldo total/i, /\btotal\b/i]) ?? 0;
  const minimumPayment =
    detectLabeledAmount(normalizedText, [/pago minimo/i, /minimo a pagar/i, /\bminimo\b/i]) ?? 0;
  const currency = /u\$s|usd/i.test(normalizedText) ? "USD" : fallback.currency || "ARS";
  const installments = parseInstallmentLines(lines, statementDate || closingDate, dueDate);

  return {
    statementDate,
    closingDate,
    dueDate,
    totalAmount,
    minimumPayment,
    currency,
    parseStatus: installments.length > 0 || totalAmount > 0 || dueDate ? "parsed" : "partial",
    installments
  };
}

function parseInstallmentLines(
  lines: string[],
  purchaseDate: string,
  dueDate: string
): ParsedSummaryImport["installments"] {
  const parsed: ParsedSummaryImport["installments"] = [];

  for (const line of lines) {
    const installmentMatch = line.match(/(.+?)(?:\s+|-)(?:cuota\s*)?(\d{1,2})\/(\d{1,2})/i);
    if (!installmentMatch) {
      continue;
    }

    const amount = extractLastAmount(line);
    if (amount === null || amount <= 0) {
      continue;
    }

    parsed.push({
      merchant: cleanupMerchant(installmentMatch[1]),
      installmentNumber: Number(installmentMatch[2]),
      installmentTotal: Number(installmentMatch[3]),
      amount,
      purchaseDate: purchaseDate || dueDate || ""
    });
  }

  return parsed;
}

function buildInstallmentDetails(
  summary: CardSummaryRecord,
  parsedInstallments: ParsedSummaryImport["installments"]
): InstallmentDetailRecord[] {
  return parsedInstallments.map((item) => ({
    installmentId: generateId("installment"),
    summaryId: summary.summaryId,
    cardId: summary.cardId,
    purchaseDate: item.purchaseDate,
    merchant: item.merchant,
    installmentNumber: item.installmentNumber,
    installmentTotal: item.installmentTotal,
    amount: item.amount,
    currency: "ARS",
    dueMonth: summary.dueDate.slice(0, 7),
    dueDate: summary.dueDate,
    ownerType: "personal",
    businessPercent: 0,
    businessAmount: 0,
    personalAmount: item.amount,
    reimbursementStatus: "pending",
    notes: "",
    createdAt: new Date().toISOString()
  }));
}

function buildInstallmentProjections(
  summary: CardSummaryRecord,
  installments: InstallmentDetailRecord[]
): InstallmentProjectionRecord[] {
  const projections: InstallmentProjectionRecord[] = [];
  const createdAt = new Date().toISOString();

  if (installments.length === 0 && summary.totalAmount > 0 && summary.dueDate) {
    projections.push({
      projectionId: generateId("projection"),
      summaryId: summary.summaryId,
      cardId: summary.cardId,
      issuer: summary.issuer,
      monthLabel: formatMonthLabel(summary.dueDate.slice(0, 7)),
      yearMonth: summary.dueDate.slice(0, 7),
      amount: summary.totalAmount,
      sourceType: "statement-total",
      confirmed: true,
      createdAt
    });

    return projections;
  }

  for (const installment of installments) {
    for (let offset = 0; offset <= installment.installmentTotal - installment.installmentNumber; offset += 1) {
      const projectedDueDate = addMonthsToDateString(installment.dueDate, offset);
      const yearMonth = projectedDueDate.slice(0, 7);

      projections.push({
        projectionId: generateId("projection"),
        summaryId: summary.summaryId,
        cardId: summary.cardId,
        issuer: summary.issuer,
        monthLabel: formatMonthLabel(yearMonth),
        yearMonth,
        amount: installment.amount,
        sourceType: "installment",
        confirmed: offset === 0,
        createdAt
      });
    }
  }

  return projections;
}

function buildProjectionRecordsFromPreview(
  summary: CardSummaryRecord,
  preview: ParsedCardStatementPreview
): InstallmentProjectionRecord[] {
  const createdAt = new Date().toISOString();
  const previewProjections = preview.projections
    .filter((item) => item.yearMonth && item.amount > 0)
    .map((item) => ({
      projectionId: generateId("projection"),
      summaryId: summary.summaryId,
      cardId: summary.cardId,
      issuer: summary.issuer,
      monthLabel: item.monthLabel || formatMonthLabel(normalizeYearMonthValue(item.yearMonth)),
      yearMonth: normalizeYearMonthValue(item.yearMonth),
      amount: roundCurrency(item.amount),
      sourceType: "pdf-upload",
      confirmed: true,
      createdAt
    }))
    .filter((item) => item.yearMonth !== "");

  if (previewProjections.length > 0) {
    return previewProjections;
  }

  if (summary.totalAmount > 0 && summary.dueDate) {
    return [
      {
        projectionId: generateId("projection"),
        summaryId: summary.summaryId,
        cardId: summary.cardId,
        issuer: summary.issuer,
        monthLabel: formatMonthLabel(summary.dueDate.slice(0, 7)),
        yearMonth: summary.dueDate.slice(0, 7),
        amount: summary.totalAmount,
        sourceType: "statement-total",
        confirmed: true,
        createdAt
      }
    ];
  }

  return [];
}

function buildInstallmentDetailRecordsFromPreview(
  summary: CardSummaryRecord,
  preview: ParsedCardStatementPreview
): InstallmentDetailRecord[] {
  const createdAt = new Date().toISOString();
  const dueDate = summary.dueDate || preview.dueDate;
  const dueMonth = dueDate ? dueDate.slice(0, 7) : "";

  return preview.installmentsDetail
    .filter((item) => item.merchant && item.amount > 0 && item.installmentTotal >= 1)
    .map((item) => ({
      installmentId: generateId("installment"),
      summaryId: summary.summaryId,
      cardId: summary.cardId,
      purchaseDate: normalizeIsoDateValue(item.purchaseDate ?? ""),
      merchant: item.merchant,
      installmentNumber: item.installmentNumber,
      installmentTotal: item.installmentTotal,
      amount: roundCurrency(item.amount),
      currency: item.currency ?? "ARS",
      dueMonth,
      dueDate,
      ownerType: "Leandro" as const,
      businessPercent: 0,
      businessAmount: 0,
      personalAmount: roundCurrency(item.amount),
      reimbursementStatus: "pending" as const,
      notes: `Cuota ${item.installmentNumber}/${item.installmentTotal}. Restantes: ${item.remainingInstallments}`,
      createdAt
    }));
}

function inheritInstallmentClassifications(
  newInstallments: InstallmentDetailRecord[],
  historicalInstallments: InstallmentDetailRecord[]
): InstallmentDetailRecord[] {
  return newInstallments.map((installment) => {
    const previous = findPreviousInstallmentMatch(installment, historicalInstallments);

    if (!previous) {
      return installment;
    }

    return {
      ...installment,
      ownerType: previous.ownerType,
      businessPercent: previous.businessPercent,
      businessAmount: previous.businessAmount,
      personalAmount: previous.personalAmount,
      reimbursementStatus: previous.reimbursementStatus === "paid" ? "pending" : previous.reimbursementStatus,
      notes: previous.notes
    };
  });
}

export function findPreviousInstallmentMatch(
  newInstallment: InstallmentDetailRecord,
  historicalInstallments: InstallmentDetailRecord[]
): InstallmentDetailRecord | null {
  const normalizedMerchant = normalizeInstallmentMerchantForMatch(newInstallment.merchant);

  if (!normalizedMerchant || newInstallment.amount <= 0 || newInstallment.installmentTotal <= 1) {
    return null;
  }

  return historicalInstallments
    .filter((candidate) => {
      const candidateMerchant = normalizeInstallmentMerchantForMatch(candidate.merchant);
      const merchantMatches =
        candidateMerchant === normalizedMerchant ||
        (candidateMerchant.length >= 5 &&
          normalizedMerchant.length >= 5 &&
          (candidateMerchant.includes(normalizedMerchant) || normalizedMerchant.includes(candidateMerchant)));

      return (
        candidate.installmentId !== newInstallment.installmentId &&
        candidate.installmentTotal === newInstallment.installmentTotal &&
        candidate.installmentNumber < newInstallment.installmentNumber &&
        roundCurrency(candidate.amount) === roundCurrency(newInstallment.amount) &&
        merchantMatches
      );
    })
    .sort(
      (left, right) =>
        right.installmentNumber - left.installmentNumber || right.createdAt.localeCompare(left.createdAt)
    )[0] ?? null;
}

function normalizeInstallmentMerchantForMatch(value: string): string {
  return stringValue(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^A-Za-z0-9]/g, "")
    .toUpperCase();
}

function normalizeForMatch(value: string): string {
  return stringValue(value)
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .trim()
    .toLowerCase();
}

function rowToCard(headers: string[], row: string[]): CardRecord {
  const record = rowToObject(headers, row);
  return {
    ...record,
    cardId: stringValue(record.cardId),
    issuer: stringValue(record.issuer),
    brand: stringValue(record.brand),
    bank: stringValue(record.bank),
    holder: stringValue(record.holder),
    last4: stringValue(record.last4),
    closeDay: numberValue(record.closeDay),
    dueDay: numberValue(record.dueDay),
    creditLimit: numberValue(record.creditLimit),
    cardType: stringValue(record.cardType),
    active: booleanValue(record.active, true),
    createdAt: stringValue(record.createdAt)
  };
}

function rowToCardSummary(headers: string[], row: string[]): CardSummaryRecord {
  const record = rowToObject(headers, row);
  const totalAmount = numberValue(record.totalAmount);
  const minimumPayment = numberValue(record.minimumPayment);
  const totalAmountARS = numberValue(record.totalAmountARS) || totalAmount;
  const minimumPaymentARS = numberValue(record.minimumPaymentARS) || minimumPayment;
  return {
    ...record,
    summaryId: stringValue(record.summaryId),
    cardId: stringValue(record.cardId),
    issuer: stringValue(record.issuer),
    brand: stringValue(record.brand),
    bank: stringValue(record.bank),
    holder: stringValue(record.holder),
    fileName: stringValue(record.fileName),
    sourceType: stringValue(record.sourceType),
    statementDate: stringValue(record.statementDate),
    closingDate: stringValue(record.closingDate),
    dueDate: stringValue(record.dueDate),
    nextDueDate: stringValue(record.nextDueDate),
    totalAmountARS,
    totalAmountUSD: numberValue(record.totalAmountUSD),
    minimumPaymentARS,
    minimumPaymentUSD: numberValue(record.minimumPaymentUSD),
    totalAmount: totalAmount || totalAmountARS,
    minimumPayment: minimumPayment || minimumPaymentARS,
    currency: stringValue(record.currency),
    rawText: stringValue(record.rawText),
    rawDetectedData: stringValue(record.rawDetectedData),
    warnings: stringValue(record.warnings),
    parseStatus: stringValue(record.parseStatus),
    paidAmount: numberValue(record.paidAmount),
    status: normalizeStatementPaymentStatus(record.status, numberValue(record.paidAmount), numberValue(record.totalAmount)),
    createdAt: stringValue(record.createdAt)
  };
}

function buildStatementPaymentDashboardItems(
  statements: CardSummaryRecord[],
  cards: CardRecord[]
): CardStatementPaymentDashboardItem[] {
  return statements.map((statement) => {
    const card = cards.find((item) => item.cardId === statement.cardId);
    const issuer = statement.issuer || card?.issuer || "Tarjeta";
    const bank = statement.bank || card?.bank || "";
    const last4 = card?.last4 ?? "";
    const paidAmount = roundCurrency(Math.min(statement.paidAmount, Math.max(statement.totalAmount, statement.paidAmount)));
    const remainingAmount = roundCurrency(Math.max(0, statement.totalAmount - paidAmount));
    const status = normalizeStatementPaymentStatus(statement.status, paidAmount, statement.totalAmount);

    return {
      summaryId: statement.summaryId,
      cardId: statement.cardId,
      cardLabel: [issuer, bank, last4 ? `**** ${last4}` : ""].filter(Boolean).join(" · "),
      issuer,
      bank,
      holder: statement.holder || card?.holder || "",
      last4,
      closingDate: statement.closingDate,
      dueDate: statement.dueDate,
      totalAmount: statement.totalAmount,
      minimumPayment: statement.minimumPayment,
      paidAmount,
      remainingAmount,
      status
    };
  });
}

function statementYearMonth(statement: CardSummaryRecord): string {
  return (statement.dueDate || statement.closingDate || statement.statementDate || statement.createdAt).slice(0, 7);
}

function rowToInstallmentProjection(headers: string[], row: string[]): InstallmentProjectionRecord {
  const record = rowToObject(headers, row);
  return {
    ...record,
    projectionId: stringValue(record.projectionId),
    summaryId: stringValue(record.summaryId),
    cardId: stringValue(record.cardId),
    issuer: stringValue(record.issuer),
    monthLabel: stringValue(record.monthLabel),
    yearMonth: stringValue(record.yearMonth),
    amount: numberValue(record.amount),
    sourceType: stringValue(record.sourceType),
    confirmed: booleanValue(record.confirmed, false),
    createdAt: stringValue(record.createdAt)
  };
}

function rowToInstallmentDetail(headers: string[], row: string[]): InstallmentDetailRecord {
  const record = rowToObject(headers, row);
  return {
    ...record,
    installmentId: stringValue(record.installmentId),
    summaryId: stringValue(record.summaryId),
    cardId: stringValue(record.cardId),
    purchaseDate: stringValue(record.purchaseDate),
    merchant: stringValue(record.merchant),
    installmentNumber: numberValue(record.installmentNumber),
    installmentTotal: numberValue(record.installmentTotal),
    amount: numberValue(record.amount),
    currency: normalizeCurrency(record.currency),
    dueMonth: stringValue(record.dueMonth),
    dueDate: stringValue(record.dueDate),
    ownerType: parseOwnerType(record.ownerType) ?? "personal",
    businessPercent: numberValue(record.businessPercent),
    businessAmount: numberValue(record.businessAmount),
    personalAmount: numberValue(record.personalAmount),
    reimbursementStatus: parseReimbursementStatus(record.reimbursementStatus) ?? "pending",
    notes: stringValue(record.notes),
    createdAt: stringValue(record.createdAt)
  };
}

function rowToBusinessReimbursement(headers: string[], row: string[]): BusinessReimbursementRecord {
  const record = rowToObject(headers, row);
  return {
    ...record,
    reimbursementId: stringValue(record.reimbursementId),
    sourceType: stringValue(record.sourceType),
    sourceId: stringValue(record.sourceId),
    cardId: stringValue(record.cardId),
    concept: stringValue(record.concept),
    totalPaid: numberValue(record.totalPaid),
    businessAmount: numberValue(record.businessAmount),
    personalAmount: numberValue(record.personalAmount),
    reimbursementStatus: parseReimbursementStatus(record.reimbursementStatus) ?? "pending",
    reimbursementDueDate: stringValue(record.reimbursementDueDate),
    reimbursedAmount: numberValue(record.reimbursedAmount),
    reimbursedDate: stringValue(record.reimbursedDate),
    notes: stringValue(record.notes),
    createdAt: stringValue(record.createdAt)
  };
}

function rowToAccountPayable(headers: string[], row: string[]): AccountPayableRecord {
  const { paymentReceipts: _receipts, ...record } = rowToObject(headers, row);
  const amount = numberValue(record.amount);
  const paidAmount = numberValue(record.paidAmount);
  return {
    ...record,
    id: stringValue(record.id),
    description: stringValue(record.description),
    amount,
    currency: normalizeCurrency(record.currency),
    dueDate: stringValue(record.dueDate),
    paidAmount,
    status: normalizePayableStatus(record.status, paidAmount, amount),
    ownerType: parseOwnerType(record.ownerType) ?? "Hogar",
    account: stringValue(record.account),
    createdBy: stringValue(record.createdBy),
    createdAt: stringValue(record.createdAt)
  };
}

function rowToBudget(headers: string[], row: string[]): BudgetRecord {
  const record = rowToObject(headers, row);
  return {
    ...record,
    id: stringValue(record.id),
    category: stringValue(record.category),
    monthlyLimit: numberValue(record.monthlyLimit),
    monthYear: stringValue(record.monthYear),
    ownerType: parseOwnerType(record.ownerType) ?? "Hogar",
    createdAt: stringValue(record.createdAt)
  };
}

function rowToPersonalGoal(headers: string[], row: string[]): PersonalGoalRecord {
  const record = rowToObject(headers, row);
  const kind = record.kind === "personal" || record.kind === "spending" ? record.kind : "saving";
  return {
    id: stringValue(record.id),
    ownerId: stringValue(record.ownerId),
    name: stringValue(record.name),
    kind,
    currency: kind === "personal" ? "" : normalizeCurrency(record.currency),
    targetAmount: numberValue(record.targetAmount),
    savedAmount: numberValue(record.savedAmount),
    spentAmount: numberValue(record.spentAmount),
    progressPercent: numberValue(record.progressPercent),
    completed: booleanValue(record.completed, false),
    targetDate: stringValue(record.targetDate),
    createdAt: stringValue(record.createdAt),
    updatedAt: stringValue(record.updatedAt)
  };
}

function rowToAppUser(headers: string[], row: string[]): AppUserRecord {
  const record = rowToObject(headers, row);
  return {
    ...record,
    userId: stringValue(record.userId),
    username: stringValue(record.username),
    displayName: stringValue(record.displayName),
    role: normalizeUserRole(record.role),
    passwordHash: stringValue(record.passwordHash),
    passwordSalt: stringValue(record.passwordSalt),
    active: booleanValue(record.active, true),
    createdAt: stringValue(record.createdAt),
    updatedAt: stringValue(record.updatedAt)
  };
}

function rowToAppSetting(headers: string[], row: string[]): AppSettingsRecord {
  const record = rowToObject(headers, row);
  return {
    ...record,
    settingKey: stringValue(record.settingKey),
    settingValue: stringValue(record.settingValue),
    updatedAt: stringValue(record.updatedAt)
  };
}

function toSessionUser(user: AppUserRecord): SessionUser {
  return {
    userId: user.userId,
    username: user.username,
    displayName: user.displayName,
    role: user.role
  };
}

function rowToObject(headers: string[], row: string[]): Record<string, string> {
  return headers.reduce<Record<string, string>>((result, header, index) => {
    result[header] = normalizeCell(row[index]);
    return result;
  }, {});
}

function findRowByKey(snapshot: SheetSnapshot, key: string, value: string): { row: string[]; index: number } | null {
  const keyIndex = snapshot.headers.indexOf(key);

  if (keyIndex === -1) {
    throw new AppError("parse", `Header "${key}" was not found in sheet snapshot.`);
  }

  for (let index = 0; index < snapshot.rows.length; index += 1) {
    if (normalizeCell(snapshot.rows[index]?.[keyIndex]) === value) {
      return { row: snapshot.rows[index] ?? [], index };
    }
  }

  return null;
}

function buildRowValues(headers: string[], record: Record<string, string | number | boolean>): string[] {
  return headers.map((header) => stringifyCellValue(record[header]));
}

function stringifyCellValue(value: string | number | boolean | undefined): string {
  if (value === undefined || value === null) {
    return "";
  }

  if (typeof value === "boolean") {
    return value ? "true" : "false";
  }

  if (typeof value === "number") {
    return Number.isFinite(value) ? String(value) : "";
  }

  return String(value).trim();
}

function stringifyJsonField(value: unknown): string {
  if (typeof value === "string") {
    return value.trim();
  }

  if (Array.isArray(value) || (typeof value === "object" && value !== null)) {
    try {
      return JSON.stringify(value);
    } catch {
      return "";
    }
  }

  return "";
}

function parseStoredRecord(value: string): Record<string, string | number | boolean | string[]> {
  if (!value) {
    return {};
  }

  try {
    const parsed = JSON.parse(value);
    if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
      return parsed as Record<string, string | number | boolean | string[]>;
    }
  } catch {
    return { raw: value };
  }

  return {};
}

function parseStoredStringArray(value: string): string[] {
  if (!value) {
    return [];
  }

  try {
    const parsed = JSON.parse(value);
    if (Array.isArray(parsed)) {
      return parsed.map(stringifyUnknownArrayItem).filter(Boolean);
    }
    if (parsed && typeof parsed === "object") {
      return Object.entries(parsed)
        .map(([key, item]) => `${key}: ${stringifyUnknownArrayItem(item)}`.trim())
        .filter(Boolean);
    }
    if (typeof parsed === "string") {
      return [parsed.trim()].filter(Boolean);
    }
  } catch {
    return [value.trim()].filter(Boolean);
  }

  return [];
}

function stringifyUnknownArrayItem(value: unknown): string {
  if (typeof value === "string") {
    return value.trim();
  }

  if (typeof value === "number" || typeof value === "boolean") {
    return String(value);
  }

  if (value && typeof value === "object") {
    return Object.entries(value as Record<string, unknown>)
      .map(([key, item]) => `${key}: ${stringifyUnknownArrayItem(item)}`.trim())
      .filter(Boolean)
      .join(", ");
  }

  return "";
}

function normalizeIsoDateValue(value: string): string {
  if (!value) {
    return "";
  }

  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);

  if (!match) {
    return "";
  }

  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);

  if (!Number.isFinite(year) || !Number.isFinite(month) || !Number.isFinite(day) || month < 1 || month > 12 || day < 1 || day > 31) {
    return "";
  }

  return `${match[1]}-${match[2]}-${match[3]}`;
}

function normalizeYearMonthValue(value: string): string {
  if (!value) {
    return "";
  }

  const match = value.match(/^(\d{4})-(\d{2})$/);
  if (!match) {
    return "";
  }

  const month = Number(match[2]);
  if (!Number.isFinite(month) || month < 1 || month > 12) {
    return "";
  }

  return `${match[1]}-${match[2]}`;
}

function detectLabeledDate(text: string, labels: RegExp[], fallbackYear: number): string {
  for (const label of labels) {
    const index = text.search(label);

    if (index === -1) {
      continue;
    }

    const window = text.slice(index, index + 120);
    const isoMatch = window.match(/\b(\d{4})[-/](\d{2})[-/](\d{2})\b/);

    if (isoMatch) {
      return `${isoMatch[1]}-${isoMatch[2]}-${isoMatch[3]}`;
    }

    const shortMatch = window.match(/\b(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?\b/);

    if (shortMatch) {
      return normalizeDate(shortMatch[0], fallbackYear);
    }
  }

  return "";
}

function detectLabeledAmount(text: string, labels: RegExp[]): number | null {
  for (const label of labels) {
    const index = text.search(label);

    if (index === -1) {
      continue;
    }

    const window = text.slice(index, index + 160);
    const amount = extractLastAmount(window);

    if (amount !== null) {
      return amount;
    }
  }

  return null;
}

function extractLastAmount(text: string): number | null {
  const matches = Array.from(text.matchAll(/-?\$?\s*\d[\d.\s,]*/g));

  for (let index = matches.length - 1; index >= 0; index -= 1) {
    const amount = parseLocalizedNumber(matches[index]?.[0] ?? "");

    if (amount !== null) {
      return amount;
    }
  }

  return null;
}

function parseLocalizedNumber(value: string): number | null {
  const cleaned = value.replace(/[^\d,.-]/g, "").trim();

  if (!cleaned) {
    return null;
  }

  const lastComma = cleaned.lastIndexOf(",");
  const lastDot = cleaned.lastIndexOf(".");

  if (lastComma > lastDot) {
    const normalized = cleaned.replace(/\./g, "").replace(",", ".");
    const parsed = Number(normalized);
    return Number.isFinite(parsed) ? roundCurrency(parsed) : null;
  }

  const normalized = cleaned.replace(/,/g, "");
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? roundCurrency(parsed) : null;
}

function normalizeDate(value: string, fallbackYear: number): string {
  const isoMatch = value.match(/\b(\d{4})[-/](\d{1,2})[-/](\d{1,2})\b/);

  if (isoMatch) {
    const year = Number(isoMatch[1]);
    const month = Number(isoMatch[2]);
    const day = Number(isoMatch[3]);

    if (year > 0 && month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return `${year.toString().padStart(4, "0")}-${month.toString().padStart(2, "0")}-${day
        .toString()
        .padStart(2, "0")}`;
    }
  }

  const shortMatch = value.match(/\b(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?\b/);

  if (!shortMatch) {
    return "";
  }

  const day = Number(shortMatch[1]);
  const month = Number(shortMatch[2]);
  const rawYear = shortMatch[3];
  const year = rawYear ? (rawYear.length === 2 ? 2000 + Number(rawYear) : Number(rawYear)) : fallbackYear;

  if (month < 1 || month > 12 || day < 1 || day > 31 || !Number.isFinite(year)) {
    return "";
  }

  return `${year.toString().padStart(4, "0")}-${month.toString().padStart(2, "0")}-${day
    .toString()
    .padStart(2, "0")}`;
}

function guessDueDateFromCard(card: CardRecord | null, closingDate: string): string {
  if (!closingDate) {
    return "";
  }

  if (!card || card.dueDay <= 0) {
    return closingDate;
  }

  const [yearValue, monthValue] = closingDate.slice(0, 7).split("-");
  const year = Number(yearValue);
  const month = Number(monthValue);

  if (!Number.isFinite(year) || !Number.isFinite(month)) {
    return closingDate;
  }

  const closingDay = Number(closingDate.slice(8, 10));
  const targetMonth = closingDay > card.dueDay ? month + 1 : month;
  const targetDate = new Date(Date.UTC(year, targetMonth - 1, 1));
  const safeDay = Math.min(card.dueDay, daysInMonth(targetDate.getUTCFullYear(), targetDate.getUTCMonth() + 1));

  return `${targetDate.getUTCFullYear().toString().padStart(4, "0")}-${(targetDate.getUTCMonth() + 1)
    .toString()
    .padStart(2, "0")}-${safeDay.toString().padStart(2, "0")}`;
}

function addMonthsToDateString(dateValue: string, monthsToAdd: number): string {
  if (!dateValue) {
    return "";
  }

  const [yearValue, monthValue, dayValue] = dateValue.split("-");
  const year = Number(yearValue);
  const month = Number(monthValue);
  const day = Number(dayValue);

  if (!Number.isFinite(year) || !Number.isFinite(month) || !Number.isFinite(day)) {
    return dateValue;
  }

  const target = new Date(Date.UTC(year, month - 1 + monthsToAdd, 1));
  const safeDay = Math.min(day, daysInMonth(target.getUTCFullYear(), target.getUTCMonth() + 1));

  return `${target.getUTCFullYear().toString().padStart(4, "0")}-${(target.getUTCMonth() + 1)
    .toString()
    .padStart(2, "0")}-${safeDay.toString().padStart(2, "0")}`;
}

function addMonthsToYearMonth(yearMonth: string, monthsToAdd: number): string {
  const [yearValue, monthValue] = yearMonth.split("-");
  const year = Number(yearValue);
  const month = Number(monthValue);

  if (!Number.isFinite(year) || !Number.isFinite(month)) {
    return yearMonth;
  }

  const target = new Date(Date.UTC(year, month - 1 + monthsToAdd, 1));
  return `${target.getUTCFullYear().toString().padStart(4, "0")}-${(target.getUTCMonth() + 1)
    .toString()
    .padStart(2, "0")}`;
}

function formatMonthLabel(yearMonth: string): string {
  const [yearValue, monthValue] = yearMonth.split("-");
  const year = Number(yearValue);
  const month = Number(monthValue);

  if (!Number.isFinite(year) || !Number.isFinite(month) || month < 1 || month > 12) {
    return yearMonth;
  }

  return new Intl.DateTimeFormat("es-AR", { month: "long", year: "numeric", timeZone: "UTC" }).format(
    new Date(Date.UTC(year, month - 1, 1))
  );
}

function currentYearMonthString(): string {
  const now = new Date();
  return `${now.getUTCFullYear().toString().padStart(4, "0")}-${(now.getUTCMonth() + 1)
    .toString()
    .padStart(2, "0")}`;
}

function daysInMonth(year: number, month: number): number {
  return new Date(Date.UTC(year, month, 0)).getUTCDate();
}

function currentYear(): number {
  return new Date().getUTCFullYear();
}

function cleanupMerchant(value: string): string {
  return value
    .replace(/\s{2,}/g, " ")
    .replace(/\bcuota\s+\d+\s*\/\s*\d+\b/i, "")
    .trim();
}

function deriveReimbursementStatus(
  preferredStatus: ReimbursementStatus,
  reimbursedAmount: number,
  businessAmount: number
): ReimbursementStatus {
  if (businessAmount <= 0) {
    return "paid";
  }

  if (reimbursedAmount >= businessAmount) {
    return "paid";
  }

  if (reimbursedAmount > 0) {
    return "partial";
  }

  return preferredStatus === "paid" ? "pending" : preferredStatus;
}

function normalizeBusinessPercent(value: number, ownerType: OwnerType): number {
  if (ownerType === "personal" || ownerType === "Leandro" || ownerType === "Johana" || ownerType === "Hogar") {
    return 0;
  }

  if (ownerType === "business" || ownerType === "Negocio") {
    return 100;
  }

  if (!Number.isFinite(value)) {
    return 50;
  }

  return Math.max(0, Math.min(100, roundCurrency(value)));
}

function parseOwnerType(value: unknown): OwnerType | null {
  const raw = stringValue(value);
  const normalized = raw.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  const aliases: Record<string, OwnerType> = {
    personal: "personal",
    business: "business",
    mixed: "mixed",
    leandro: "Leandro",
    johana: "Johana",
    hogar: "Hogar",
    negocio: "Negocio"
  };

  return aliases[normalized] ?? null;
}

function normalizeOwnerNotes(notes: string, ownerType: OwnerType): string {
  if (ownerType !== "Hogar" || /50\s*\/\s*50|hogar/i.test(notes)) {
    return notes;
  }

  return notes ? `${notes} | Hogar 50/50` : "Hogar 50/50";
}

function normalizeStatementPaymentStatus(
  value: unknown,
  paidAmount: number,
  totalAmount: number
): CardSummaryRecord["status"] {
  const explicit = stringValue(value).toUpperCase();
  if (explicit === "PENDING" || explicit === "PARTIAL" || explicit === "PAID") {
    return explicit;
  }

  if (totalAmount > 0 && paidAmount >= totalAmount) {
    return "PAID";
  }

  if (paidAmount > 0) {
    return "PARTIAL";
  }

  return "PENDING";
}

function normalizePayableStatus(value: unknown, paidAmount: number, totalAmount: number): PayableStatus {
  const explicit = stringValue(value).toUpperCase();
  if (explicit === "PENDING" || explicit === "PARTIAL" || explicit === "PAID") {
    return explicit;
  }

  if (totalAmount > 0 && paidAmount >= totalAmount) {
    return "PAID";
  }

  if (paidAmount > 0) {
    return "PARTIAL";
  }

  return "PENDING";
}

function normalizeCurrency(value: unknown): "ARS" | "USD" {
  return stringValue(value).toUpperCase() === "USD" ? "USD" : "ARS";
}

function parseReimbursementStatus(value: unknown): ReimbursementStatus | null {
  return value === "pending" || value === "partial" || value === "paid" ? value : null;
}

function normalizeUserRole(value: unknown): AppUserRole {
  return stringValue(value).toLowerCase() === "superadmin" ? "superadmin" : "user";
}

function boundedDay(value: unknown): number {
  const parsed = Math.floor(numberValue(value));
  return Math.max(1, Math.min(31, parsed || 1));
}

function positiveInteger(value: unknown, fallback: number): number {
  const parsed = Math.floor(numberValue(value));
  return parsed > 0 ? parsed : fallback;
}

function booleanValue(value: unknown, fallback: boolean): boolean {
  if (typeof value === "boolean") {
    return value;
  }

  if (typeof value === "string") {
    const normalized = value.trim().toLowerCase();

    if (normalized === "true") {
      return true;
    }

    if (normalized === "false") {
      return false;
    }
  }

  return fallback;
}

function numberValue(value: unknown): number {
  if (typeof value === "number") {
    return Number.isFinite(value) ? value : 0;
  }

  const parsed = parseLocalizedNumber(stringValue(value));
  return parsed ?? 0;
}

function stringValue(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function normalizeCell(value: string | undefined): string {
  return typeof value === "string" ? value.trim() : "";
}

function roundCurrency(value: number): number {
  return Math.round(value * 100) / 100;
}

function columnNumberToLetter(columnNumber: number): string {
  let current = columnNumber;
  let letter = "";

  while (current > 0) {
    const remainder = (current - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    current = Math.floor((current - remainder) / 26);
  }

  return letter || "A";
}

function generateId(prefix: string): string {
  return `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

function getSanitizedSpreadsheetId(env: Env): string {
  return env.SPREADSHEET_ID.trim().replace(/\/+$/, "");
}
