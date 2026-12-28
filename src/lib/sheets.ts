import { getGoogleAccessToken } from "./google-auth";
import { isPaymentAccountId, type PaymentAccountId } from "./payment-accounts";
import {
  AppError,
  DEFAULT_HEADERS,
  isPaymentMethod,
  SHEET_NAME,
  type DebugSheetsResult,
  type CreateTransactionInput,
  type Env,
  type GoogleSpreadsheetResponse,
  type GoogleValuesResponse,
  type MovementPayment,
  type SheetSnapshot,
  type TransactionRecord,
  type UpdateTransactionInput
} from "./types";

const GOOGLE_SHEETS_API = "https://sheets.googleapis.com/v4/spreadsheets";
const READ_RANGE = SHEET_NAME;
const ASSIGNEE_HEADER = "assignedUserId";

type SheetReadEnv = Env & { prefetchedSheetValues?: ReadonlyMap<string, string[][]> };

export function prefetchedValues(env: SheetReadEnv, sheetName: string): string[][] | undefined {
  return env.prefetchedSheetValues?.get(sheetName);
}

export function isMissingSheetRange(error: unknown): boolean {
  return error instanceof AppError && /status=400\b.*unable to parse range/is.test(error.details ?? "");
}

export async function prefetchSheets(env: Env, sheetNames: readonly string[]): Promise<SheetReadEnv> {
  async function readBatch(names: readonly string[]): Promise<SheetReadEnv> {
    if (names.length === 0) return env;
    const params = new URLSearchParams({ majorDimension: "ROWS" });
    for (const name of names) params.append("ranges", name === SHEET_NAME ? READ_RANGE : `${name}!A:Z`);
    const response = await sheetsRequest(env, `/values:batchGet?${params}`, "sheet-read");
    const data = (await response.json()) as { valueRanges?: GoogleValuesResponse[] };
    if (data.valueRanges?.length !== names.length) return env;

    return {
      ...env,
      prefetchedSheetValues: new Map(names.map((name, index) => [name, data.valueRanges?.[index]?.values ?? []]))
    };
  }

  try {
    return await readBatch(sheetNames);
  } catch (error) {
    if (!isMissingSheetRange(error)) throw error;
  }

  const response = await sheetsRequest(env, `?fields=${encodeURIComponent("sheets(properties(title))")}`, "sheet-read");
  const metadata = (await response.json()) as GoogleSpreadsheetResponse;
  const existing = new Set(metadata.sheets?.map((item) => item.properties?.title) ?? []);
  const names = sheetNames.filter((name) => existing.has(name));
  return names.length === sheetNames.length ? env : readBatch(names);
}

export async function listTransactions(env: Env): Promise<TransactionRecord[]> {
  const snapshot = await getSheetSnapshot(env);
  const transactions: TransactionRecord[] = [];

  try {
    for (const row of snapshot.rows.filter((candidate) => candidate.some((cell) => normalizeCell(cell) !== ""))) {
      transactions.push(rowToTransaction(snapshot.headers, row));
    }
  } catch (error) {
    console.error("[sheets] Failed to parse transaction rows", error);
    throw new AppError(
      "parse",
      "Unable to parse rows from Google Sheets.",
      error instanceof Error ? error.message : String(error)
    );
  }

  return transactions;
}

export async function createTransaction(
  env: Env,
  transaction: CreateTransactionInput & { id: string; createdAt: string }
): Promise<TransactionRecord> {
  const snapshot = await getSheetSnapshot(env);
  const headers = await transactionWriteHeaders(env, snapshot.headers, transaction);
  const rowValues = buildRowValues(headers, transaction);
  const headerRange = `${SHEET_NAME}!A1:${columnNumberToLetter(headers.length)}1`;

  await sheetsRequest(
    env,
    `/values/${encodeURIComponent(headerRange)}:append?valueInputOption=USER_ENTERED&insertDataOption=INSERT_ROWS`,
    "sheet-write",
    {
      method: "POST",
      body: JSON.stringify({
        majorDimension: "ROWS",
        values: [escapeTransactionTitle(headers, rowValues)]
      })
    }
  );

  return rowToTransaction(headers, rowValues);
}

export async function createAgentTransaction(
  env: Env,
  input: CreateTransactionInput,
  requestId: string
): Promise<TransactionRecord> {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`finanzas-hogar:${requestId}`));
  const id = `dot-${Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("")}`;
  const metadataId = (new DataView(digest).getUint32(0) & 0x7fffffff) || 1;
  const snapshot = await getSheetSnapshot(env);
  const existing = findRowById(snapshot, id);
  if (existing) return validateAgentRetry(rowToTransaction(snapshot.headers, existing.row), input);

  const [headers, sheetId] = await Promise.all([
    transactionWriteHeaders(env, snapshot.headers, input),
    getSheetId(env)
  ]);
  const row = buildRowValues(headers, { ...input, id, createdAt: new Date().toISOString() });

  try {
    await sheetsRequest(env, ":batchUpdate", "sheet-write", {
      method: "POST",
      body: JSON.stringify({
        requests: [
          {
            createDeveloperMetadata: {
              developerMetadata: {
                metadataId,
                metadataKey: "finanzas_hogar_dot_request",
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
              rows: [{ values: row.map((value, index) => ({
                userEnteredValue: headers[index] === "amount" ? { numberValue: input.amount } : { stringValue: value }
              })) }]
            }
          }
        ]
      })
    });
  } catch (error) {
    // Sheets applies the marker and row atomically. A lost response or a repeated request can only reuse that row.
    const latest = await getSheetSnapshot(env);
    const prior = findRowById(latest, id);
    if (prior) return validateAgentRetry(rowToTransaction(latest.headers, prior.row), input);
    throw error;
  }

  return rowToTransaction(headers, row);
}

export async function importTransactions(env: Env, records: (CreateTransactionInput & { id: string })[]) {
  return importMercadoPagoRows(env, records, () => getSheetSnapshot(env), async (snapshot, record) => ({
    headers: await transactionWriteHeaders(env, snapshot.headers, record),
    sheetId: await getSheetId(env)
  }));
}

const MP_TRANSFER_SHEET = "TransferenciasMercadoPago";
const MP_TRANSFER_HEADERS = ["id", "paymentAccountId", "sourceId", "title", "date", "amount", "createdAt"];
const MP_INBOX_SHEET = "BandejaMercadoPago";
const MP_INBOX_HEADERS = ["id", "eventType", "paymentAccountId", "operationId", "date", "amount", "title", "payload", "createdAt"];

type MercadoPagoSheetRecord = { id: string; amount?: number };

export type MercadoPagoInboxRecord = MercadoPagoSheetRecord & {
  eventType: "operation" | "decision" | "report-detail" | "receipt-detail" | "statement-detail";
  paymentAccountId: PaymentAccountId;
  operationId: string;
  date: string;
  title: string;
  payload: string;
};

export type MercadoPagoTransfer = {
  id: string;
  paymentAccountId: PaymentAccountId;
  sourceId: string;
  title: string;
  date: string;
  amount: number;
  createdAt: string;
};

async function mercadoPagoSheetSnapshot(env: Env, sheetName: string) {
  try {
    const range = encodeURIComponent(sheetName + "!A:Z");
    const response = await sheetsRequest(env, "/values/" + range + "?valueRenderOption=UNFORMATTED_VALUE", "sheet-read");
    const { values = [] } = await response.json() as { values?: unknown[][] };
    const [headers = [], ...rows] = values.map((row) => row.map(stringifyCellValue));
    return { headers, rows };
  } catch (error) {
    if (!isMissingSheetRange(error)) throw error;
    return { headers: [], rows: [] };
  }
}

export async function listMercadoPagoTransfers(env: Env): Promise<MercadoPagoTransfer[]> {
  const { headers, rows } = await mercadoPagoSheetSnapshot(env, MP_TRANSFER_SHEET);
  return rows.flatMap((row) => {
    const { id, paymentAccountId, sourceId, title, date, amount, createdAt } = rowToObject(headers, row);
    if (!id || !isPaymentAccountId(paymentAccountId) || !Number.isFinite(Number(amount)) || Number(amount) <= 0) return [];
    return [{ id, paymentAccountId, sourceId, title, date, amount: Number(amount), createdAt }];
  });
}

export async function importMercadoPagoTransfers(env: Env, records: Omit<MercadoPagoTransfer, "createdAt">[]) {
  return importMercadoPagoRows(env, records, () => mercadoPagoSheetSnapshot(env, MP_TRANSFER_SHEET),
    () => prepareMercadoPagoSheet(env, MP_TRANSFER_SHEET, MP_TRANSFER_HEADERS));
}

export async function readMercadoPagoInbox(env: Env) {
  const { headers, rows } = await mercadoPagoSheetSnapshot(env, MP_INBOX_SHEET);
  return rows.map((row) => rowToObject(headers, row));
}

export async function importMercadoPagoInbox(env: Env, records: MercadoPagoInboxRecord[]) {
  return importMercadoPagoRows(env, records, () => mercadoPagoSheetSnapshot(env, MP_INBOX_SHEET),
    () => prepareMercadoPagoSheet(env, MP_INBOX_SHEET, MP_INBOX_HEADERS));
}

export async function writeMercadoPagoDecisions(
  env: Env, decisions: MercadoPagoInboxRecord[], payments: (CreateTransactionInput & { id: string })[],
  transfers: Omit<MercadoPagoTransfer, "createdAt">[]
) {
  if (!decisions.length) return { expenses: 0, transfers: 0 };
  const [inbox, paymentSheet, transferSheet] = await Promise.all([
    prepareMercadoPagoSheet(env, MP_INBOX_SHEET, MP_INBOX_HEADERS),
    payments.length ? getSheetSnapshot(env).then(async (snapshot) => ({
      headers: await transactionWriteHeaders(env, snapshot.headers, payments[0]), sheetId: await getSheetId(env),
      saved: existingMercadoPagoIds(snapshot)
    })) : null,
    transfers.length ? prepareMercadoPagoSheet(env, MP_TRANSFER_SHEET, MP_TRANSFER_HEADERS).then(async (sheet) => ({
      ...sheet, saved: existingMercadoPagoIds(await mercadoPagoSheetSnapshot(env, MP_TRANSFER_SHEET))
    })) : null
  ]);
  const newPayments = payments.filter((row) => !paymentSheet?.saved.has(row.id));
  const newTransfers = transfers.filter((row) => !transferSheet?.saved.has(row.id));
  // Apply the decision and any resulting ledger entry in the same spreadsheet batch.
  const requests = [
    ...mercadoPagoWriteRequests(inbox, decisions),
    ...(paymentSheet ? mercadoPagoWriteRequests(paymentSheet, newPayments) : []),
    ...(transferSheet ? mercadoPagoWriteRequests(transferSheet, newTransfers) : [])
  ];
  await writeMercadoPagoBatch(env, inbox.sheetId, decisions, requests);
  return { expenses: newPayments.length, transfers: newTransfers.length };
}

async function prepareMercadoPagoSheet(env: Env, name: string, required: string[]) {
  const sheetId = await ensureLogSheet(env, name, required);
  const { headers } = await mercadoPagoSheetSnapshot(env, name);
  if (required.some((header) => !headers.includes(header))) {
    throw new AppError("sheet-write", `Faltan columnas en la hoja ${name}.`);
  }
  return { headers, sheetId };
}

function existingMercadoPagoIds(snapshot: Pick<SheetSnapshot, "headers" | "rows">) {
  const idColumn = snapshot.headers.indexOf("id");
  return new Set(snapshot.rows.map((row) => row[idColumn]));
}

function mercadoPagoWriteRequests<T extends MercadoPagoSheetRecord>(
  { headers, sheetId }: { headers: string[]; sheetId: number }, records: T[]
) {
  if (!records.length) return [];
  const createdAt = new Date().toISOString();
  const rows = records.map((record) => ({
    values: buildRowValues(headers, { ...record, createdAt }).map((value, index) => ({
      userEnteredValue: headers[index] === "amount" && typeof record.amount === "number"
        ? { numberValue: record.amount } : { stringValue: value }
    }))
  }));
  return [{ appendCells: { sheetId, fields: "userEnteredValue", rows } }];
}

async function writeMercadoPagoBatch(
  env: Env, sheetId: number, records: MercadoPagoSheetRecord[], requests: ReturnType<typeof mercadoPagoWriteRequests>
) {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(JSON.stringify([
    sheetId, records.map(({ id }) => id).sort()
  ])));
  const metadataId = (new DataView(digest).getUint32(0) & 0x7fffffff) || 1;
  const metadataKey = "fh_mercado_pago_batch";
  const metadataValue = Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
  // Sheets applies the marker and rows atomically. A replay after a lost response cannot append twice.
  await sheetsRequest(env, ":batchUpdate", "sheet-write", { method: "POST", body: JSON.stringify({ requests: [
    { createDeveloperMetadata: { developerMetadata: { metadataId, metadataKey, metadataValue, location: { sheetId }, visibility: "PROJECT" } } },
    ...requests
  ] }) });
  // The coordinator still holds the write slot. The rows become the durable record once the batch is acknowledged.
  try {
    await sheetsRequest(env, ":batchUpdate", "sheet-write", { method: "POST", body: JSON.stringify({ requests: [
      { deleteDeveloperMetadata: { dataFilter: { developerMetadataLookup: { metadataId, metadataKey, metadataValue, visibility: "PROJECT" } } } }
    ] }) });
  } catch (error) {
    console.warn("[mercado-pago] No se pudo liberar la marca temporal del lote", error instanceof AppError ? error.status : undefined);
  }
}

async function importMercadoPagoRows<T extends MercadoPagoSheetRecord>(
  env: Env, records: T[], read: () => Promise<Pick<SheetSnapshot, "headers" | "rows">>,
  prepare: (snapshot: Pick<SheetSnapshot, "headers" | "rows">, first: T) => Promise<{ headers: string[]; sheetId: number }>
) {
  if (!records.length) return { imported: 0, skipped: 0 };
  for (let attempt = 0; attempt < 2; attempt += 1) {
    const snapshot = await read();
    const existing = existingMercadoPagoIds(snapshot);
    const pending = records.filter((record) => !existing.has(record.id));
    if (!pending.length) return { imported: 0, skipped: records.length };

    const sheet = await prepare(snapshot, pending[0]);
    try {
      await writeMercadoPagoBatch(env, sheet.sheetId, pending, mercadoPagoWriteRequests(sheet, pending));
      return { imported: pending.length, skipped: records.length - pending.length };
    } catch (error) {
      const saved = existingMercadoPagoIds(await read());
      if (pending.every((record) => saved.has(record.id))) return { imported: 0, skipped: records.length };
      if (attempt || !pending.some((record) => saved.has(record.id))) throw error;
    }
  }
  throw new AppError("sheet-write", "No se pudo completar la importación. Volvé a abrir la vista previa.");
}

function validateAgentRetry(record: TransactionRecord, input: CreateTransactionInput): TransactionRecord {
  if (record.type !== input.type || record.amount !== input.amount || record.category !== input.category ||
      (input.title !== undefined && record.title !== input.title) ||
      (input.paymentMethod !== undefined && record.paymentMethod !== input.paymentMethod) ||
      (input.paymentCardId !== undefined && record.paymentCardId !== input.paymentCardId) ||
      record.description !== input.description || record.date !== input.date || record.dueDate !== input.dueDate ||
      record.assignedUserId !== (input.assignedUserId ?? "")) {
    throw new AppError("validate", "Este identificador ya se usó para otro movimiento o el movimiento fue editado.", undefined, 409);
  }
  return record;
}

const MOVEMENT_AUDIT_SHEET = "AuditoriaMovimientos";

export async function updateAgentTransactionAudited(env: Env, patch: UpdateTransactionInput, requestId: string) {
  const snapshot = await getSheetSnapshot(env);
  const match = findRowById(snapshot, patch.id);
  if (!match) return null;
  const current = rowToTransaction(snapshot.headers, match.row);
  const changes = { ...patch };
  delete (changes as Partial<UpdateTransactionInput>).id;
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode("finanzas-hogar:movement-edit:" + requestId));
  const auditId = Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
  const metadataId = (new DataView(digest).getUint32(0) & 0x7fffffff) || 1;
  const serialized = JSON.stringify(changes);
  const replay = async () => {
    let rows: string[][];
    try {
      const range = encodeURIComponent(MOVEMENT_AUDIT_SHEET + "!A:F");
      rows = ((await (await sheetsRequest(env, "/values/" + range, "sheet-read")).json()) as GoogleValuesResponse).values ?? [];
    } catch (error) {
      if (isMissingSheetRange(error)) return null;
      throw error;
    }
    const row = rows.find((value) => value[0] === auditId);
    if (!row) return null;
    if (row[1] !== patch.id || row[4] !== serialized) {
      throw new AppError("validate", "El identificador de edición ya se usó con otros datos.", undefined, 409);
    }
    return { movement: JSON.parse(row[5]) as TransactionRecord, auditId, applied: false };
  };

  const saved = await replay();
  if (saved) return saved;
  const effective = Object.entries(changes).filter(([field,value]) => value !== current[field]);
  if (!effective.length) return { movement: current, auditId: null, applied: false };
  const [sheetId, auditSheetId, headers] = await Promise.all([
    getSheetId(env), getMovementAuditSheet(env), transactionWriteHeaders(env, snapshot.headers, patch)
  ]);
  const updated = { ...current, ...changes };
  const before = Object.fromEntries(effective.map(([field]) => [field, current[field]]));
  const edits = effective.map(([field, value]) => {
    const columnIndex = headers.indexOf(field);
    if (columnIndex < 0) throw new AppError("validate", "La columna " + field + " no está disponible.", undefined, 400);
    return { updateCells: { start: { sheetId, rowIndex: match.index + 1, columnIndex },
      fields: "userEnteredValue", rows: [{ values: [{ userEnteredValue:
        typeof value === "number" ? { numberValue: value } : { stringValue: value } }] }]
    } };
  });
  const log = [auditId, patch.id, new Date().toISOString(), JSON.stringify(before), serialized, JSON.stringify(updated)];
  try {
    await sheetsRequest(env, ":batchUpdate", "sheet-write", { method: "POST", body: JSON.stringify({ requests: [
      { createDeveloperMetadata: { developerMetadata: { metadataId, metadataKey: "finanzas_hogar_movement_edit",
        metadataValue: auditId, location: { spreadsheet: true }, visibility: "PROJECT" } } },
      ...edits,
      { appendCells: { sheetId: auditSheetId, fields: "userEnteredValue",
        rows: [{ values: log.map((stringValue) => ({ userEnteredValue: { stringValue } })) }] } }
    ] }) });
  } catch (error) {
    const prior = await replay();
    if (prior) return prior;
    throw error;
  }
  return { movement: updated, auditId, applied: true };
}

function getMovementAuditSheet(env: Env): Promise<number> {
  return ensureLogSheet(env, MOVEMENT_AUDIT_SHEET, ["auditId", "movementId", "updatedAt", "before", "request", "after"]);
}

async function ensureLogSheet(env: Env, sheetName: string, columns: string[]): Promise<number> {
  const find = async () => {
    const response = await sheetsRequest(env, "?fields=" + encodeURIComponent("sheets(properties(sheetId,title))"), "sheet-read");
    const data = await response.json() as GoogleSpreadsheetResponse;
    return data.sheets?.find((sheet) => sheet.properties?.title === sheetName)?.properties?.sheetId;
  };
  let id = await find();
  if (id === undefined) {
    try {
      await sheetsRequest(env, ":batchUpdate", "sheet-write", { method: "POST",
        body: JSON.stringify({ requests: [{ addSheet: { properties: { title: sheetName, gridProperties: { frozenRowCount: 1 } } } }] })
      });
    } catch (error) {
      if (!(error instanceof AppError) || !error.details?.startsWith("status=400")) throw error;
    }
    id = await find();
  }
  if (id === undefined) throw new AppError("sheet-write", `No se pudo iniciar la hoja ${sheetName}.`);
  const range = encodeURIComponent(sheetName + `!A1:${columnNumberToLetter(columns.length)}1`);
  const response = await sheetsRequest(env, "/values/" + range, "sheet-read");
  const headers = (await response.json() as GoogleValuesResponse).values?.[0];
  if (!headers?.length) {
    await sheetsRequest(env, "/values/" + range + "?valueInputOption=RAW", "sheet-write", {
      method: "PUT", body: JSON.stringify({ values: [columns] })
    });
  }
  return id;
}


export async function updateTransaction(
  env: Env,
  patch: UpdateTransactionInput
): Promise<TransactionRecord | null> {
  const snapshot = await getSheetSnapshot(env);
  const match = findRowById(snapshot, patch.id);

  if (!match) {
    return null;
  }

  const currentRecord = rowToObject(snapshot.headers, match.row);
  const mergedRecord = {
    ...currentRecord,
    ...patch
  };
  const headers = await transactionWriteHeaders(env, snapshot.headers, patch);
  const updatedRowValues = buildRowValues(headers, mergedRecord, match.row);
  const endColumn = columnNumberToLetter(headers.length);
  const rowNumber = match.index + 2;

  await sheetsRequest(
    env,
    `/values/${encodeURIComponent(`${SHEET_NAME}!A${rowNumber}:${endColumn}${rowNumber}`)}?valueInputOption=USER_ENTERED`,
    "sheet-write",
    {
      method: "PUT",
      body: JSON.stringify({
        majorDimension: "ROWS",
        values: [escapeTransactionTitle(headers, updatedRowValues)]
      })
    }
  );

  return rowToTransaction(headers, updatedRowValues);
}

async function transactionWriteHeaders(env: Env, headers: string[], input: Partial<MovementPayment> & { assignedUserId?: string; title?: string }): Promise<string[]> {
  if (!input.assignedUserId && !input.title && !input.paymentMethod && !input.paymentAccountId) return headers;
  const optional = input.paymentMethod || input.paymentAccountId
    ? [ASSIGNEE_HEADER, "title", "paymentMethod", "paymentCardId", ...(input.paymentAccountId ? ["paymentAccountId"] : [])]
    : [ASSIGNEE_HEADER, "title"];
  const missing = optional.filter((header) => !headers.includes(header));
  for (const [index, header] of missing.entries()) await appendHeader(env, headers.length + index + 1, header);
  return [...headers, ...missing];
}

function escapeTransactionTitle(headers: string[], values: string[]): string[] {
  return values.map((value, index) => headers[index] === "title" && value ? `'${value}` : value);
}

export async function deleteTransaction(env: Env, id: string): Promise<boolean> {
  const snapshot = await getSheetSnapshot(env);
  const match = findRowById(snapshot, id);

  if (!match) {
    return false;
  }

  const sheetId = await getSheetId(env);
  const startIndex = match.index + 1;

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

  return true;
}

export async function debugSheets(env: Env): Promise<DebugSheetsResult> {
  const snapshot = await getSheetSnapshot(env);
  const transactions = await listTransactions(env);

  return {
    spreadsheetId: getSanitizedSpreadsheetId(env),
    sheetName: SHEET_NAME,
    expectedHeaders: DEFAULT_HEADERS,
    detectedHeaders: snapshot.headers,
    rowCount: snapshot.rows.filter((row) => row.some((cell) => normalizeCell(cell) !== "")).length,
    firstRecord: transactions[0] ?? null
  };
}

async function getSheetSnapshot(env: Env): Promise<SheetSnapshot> {
  const values = await getSheetValues(env);

  try {
    const rawHeaders = values[0]?.map((header) => normalizeCell(header)) ?? [];
    console.log("[sheets] Snapshot loaded", {
      spreadsheetId: env.SPREADSHEET_ID,
      sheetName: SHEET_NAME,
      range: READ_RANGE,
      rawRowCount: values.length,
      detectedHeaders: rawHeaders
    });

    if (rawHeaders.some(Boolean)) {
      if (!rawHeaders.includes("dueDate")) {
        console.log("[sheets] dueDate header missing, migrating sheet", {
          spreadsheetId: env.SPREADSHEET_ID,
          sheetName: SHEET_NAME,
          detectedHeaders: rawHeaders
        });

        await appendHeader(env, rawHeaders.length + 1, "dueDate");
        rawHeaders.push("dueDate");
      }

      const missingHeaders = DEFAULT_HEADERS.filter((header) => !rawHeaders.includes(header));

      if (missingHeaders.length > 0) {
        console.error("[sheets] Required headers are missing", {
          spreadsheetId: env.SPREADSHEET_ID,
          sheetName: SHEET_NAME,
          detectedHeaders: rawHeaders,
          missingHeaders
        });
        throw new AppError(
          "parse",
          "The Google Sheet is missing required headers.",
          `Missing headers: ${missingHeaders.join(", ")}`
        );
      }

      return {
        headers: rawHeaders,
        rows: values.slice(1)
      };
    }

    console.log("[sheets] Sheet is empty, initializing headers", {
      spreadsheetId: env.SPREADSHEET_ID,
      sheetName: SHEET_NAME,
      headers: DEFAULT_HEADERS
    });

    await initializeHeaders(env);

    return {
      headers: [...DEFAULT_HEADERS],
      rows: []
    };
  } catch (error) {
    if (error instanceof AppError) {
      throw error;
    }

    console.error("[sheets] Failed to build sheet snapshot", error);
    throw new AppError(
      "parse",
      "Unable to build sheet snapshot from Google Sheets response.",
      error instanceof Error ? error.message : String(error)
    );
  }
}

async function initializeHeaders(env: Env): Promise<void> {
  const range = `${SHEET_NAME}!A1:${columnNumberToLetter(DEFAULT_HEADERS.length)}1`;

  await sheetsRequest(env, `/values/${encodeURIComponent(range)}?valueInputOption=RAW`, "sheet-write", {
    method: "PUT",
    body: JSON.stringify({
      majorDimension: "ROWS",
      values: [DEFAULT_HEADERS]
    })
  });
}

async function appendHeader(env: Env, columnNumber: number, header: string): Promise<void> {
  const range = `${SHEET_NAME}!${columnNumberToLetter(columnNumber)}1`;

  await sheetsRequest(env, `/values/${encodeURIComponent(range)}?valueInputOption=RAW`, "sheet-write", {
    method: "PUT",
    body: JSON.stringify({
      majorDimension: "ROWS",
      values: [[header]]
    })
  });
}

async function getSheetValues(env: Env): Promise<string[][]> {
  const prefetched = prefetchedValues(env, SHEET_NAME);
  if (prefetched) return prefetched;

  console.log("[sheets] Reading values", {
    spreadsheetId: env.SPREADSHEET_ID,
    sheetName: SHEET_NAME,
    range: READ_RANGE
  });

  const response = await sheetsRequest(env, `/values/${encodeURIComponent(READ_RANGE)}?majorDimension=ROWS`, "sheet-read");

  try {
    const data = (await response.json()) as GoogleValuesResponse;
    return data.values ?? [];
  } catch (error) {
    console.error("[sheets] Failed to parse sheet values JSON", error);
    throw new AppError(
      "parse",
      "Unable to parse Google Sheets values response.",
      error instanceof Error ? error.message : String(error)
    );
  }
}

async function getSheetId(env: Env): Promise<number> {
  const response = await sheetsRequest(
    env,
    `?fields=${encodeURIComponent("sheets(properties(sheetId,title))")}`,
    "sheet-read"
  );
  let data: GoogleSpreadsheetResponse;

  try {
    data = (await response.json()) as GoogleSpreadsheetResponse;
  } catch (error) {
    throw new AppError(
      "parse",
      "Unable to parse Google Sheets metadata response.",
      error instanceof Error ? error.message : String(error)
    );
  }

  const matchingSheet = data.sheets?.find(
    (sheet) => sheet.properties?.title === SHEET_NAME && typeof sheet.properties.sheetId === "number"
  );

  if (typeof matchingSheet?.properties?.sheetId !== "number") {
    throw new AppError(
      "sheet-read",
      `Sheet "${SHEET_NAME}" was not found in the configured spreadsheet.`,
      `spreadsheetId=${env.SPREADSHEET_ID}`
    );
  }

  return matchingSheet.properties.sheetId;
}

async function sheetsRequest(
  env: Env,
  path: string,
  step: "sheet-read" | "sheet-write" | "sheet-delete" = "sheet-read",
  init?: RequestInit
): Promise<Response> {
  const accessToken = await getGoogleAccessToken(env);
  const spreadsheetId = getSanitizedSpreadsheetId(env);
  const url = `${GOOGLE_SHEETS_API}/${spreadsheetId}${path}`;

  console.log("[sheets] Requesting Google Sheets API", {
    step,
    method: init?.method ?? "GET",
    url
  });

  const response = await fetchSheetsWithRetry(url, {
    ...init,
    headers: {
      Authorization: `Bearer ${accessToken}`,
      "Content-Type": "application/json",
      ...(init?.headers ?? {})
    }
  });

  if (!response.ok) {
    const errorText = await response.text();
    console.error("[sheets] Google Sheets API request failed", {
      step,
      status: response.status,
      body: errorText
    });
    throw new AppError(
      step,
      response.status === 429 ? "Google Sheets alcanzó un límite temporal. Esperá unos segundos y probá de nuevo." : "Google Sheets API request failed.",
      `status=${response.status} body=${errorText}`,
      response.status === 429 ? 429 : undefined
    );
  }

  return response;
}

async function fetchSheetsWithRetry(url: string, init: RequestInit): Promise<Response> {
  const maxAttempts = 3;

  for (let attempt = 1; attempt <= maxAttempts; attempt += 1) {
    const response = await fetch(url, init);

    if (response.ok || !shouldRetrySheetsResponse(response.status) || attempt === maxAttempts) {
      return response;
    }

    response.body?.cancel().catch(() => undefined);
    await sleep(250 * attempt);
  }

  return fetch(url, init);
}

function shouldRetrySheetsResponse(status: number): boolean {
  return status === 429 || status === 500 || status === 502 || status === 503 || status === 504;
}

function sleep(milliseconds: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}

function findRowById(snapshot: SheetSnapshot, id: string): { row: string[]; index: number } | null {
  const idColumnIndex = snapshot.headers.indexOf("id");

  if (idColumnIndex === -1) {
    throw new Error('The sheet is missing the "id" header.');
  }

  for (let index = 0; index < snapshot.rows.length; index += 1) {
    const row = snapshot.rows[index] ?? [];
    if (normalizeCell(row[idColumnIndex]) === id) {
      return { row, index };
    }
  }

  return null;
}

function rowToTransaction(headers: string[], row: string[]): TransactionRecord {
  if (!headers.length) {
    throw new Error("No headers detected in the Google Sheet.");
  }

  const record = rowToObject(headers, row);

  return {
    ...record,
    id: stringValue(record.id),
    type: stringValue(record.type) === "income" ? "income" : "expense",
    amount: toNumber(record.amount),
    category: stringValue(record.category),
    title: stringValue(record.title),
    description: stringValue(record.description),
    date: stringValue(record.date),
    createdAt: stringValue(record.createdAt),
    dueDate: stringValue(record.dueDate),
    assignedUserId: stringValue(record.assignedUserId),
    paymentMethod: isPaymentMethod(record.paymentMethod) ? record.paymentMethod : "",
    paymentCardId: stringValue(record.paymentCardId),
    paymentAccountId: stringValue(record.paymentAccountId)
  };
}

function rowToObject(headers: string[], row: string[]): Record<string, string> {
  return headers.reduce<Record<string, string>>((result, header, index) => {
    if (header) result[header] = normalizeCell(row[index]);
    return result;
  }, {});
}

function buildRowValues<T extends object>(headers: string[], record: T, originalRow: string[] = []): string[] {
  return headers.map((header, index) => header ? stringifyCellValue(record[header as keyof T]) : originalRow[index] ?? "");
}

function stringifyCellValue(value: unknown): string {
  if (value === null || value === undefined) {
    return "";
  }

  if (typeof value === "number") {
    return Number.isFinite(value) ? value.toString() : "";
  }

  return String(value).trim();
}

function normalizeCell(value: string | undefined): string {
  return typeof value === "string" ? value.trim() : "";
}

function stringValue(value: unknown): string {
  return typeof value === "string" ? value : "";
}

function toNumber(value: unknown): number {
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : 0;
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

function getSanitizedSpreadsheetId(env: Env): string {
  return env.SPREADSHEET_ID.trim().replace(/\/+$/, "");
}
