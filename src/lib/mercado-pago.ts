import { z } from "zod";
import { isPaymentAccountId, mercadoPagoAccountCredentials, type PaymentAccountId } from "./payment-accounts";
import { importMercadoPagoTransfers, importTransactions, listMercadoPagoTransfers, listTransactions, type MercadoPagoTransfer } from "./sheets";
import { AppError, type Env, type TransactionRecord, type TransactionType } from "./types";

const reportEndpoint = "https://api.mercadopago.com/v1/account/settlement_report";
const withdrawalsEndpoint = "https://api.mercadopago.com/v1/reporting/operations/activities_withdraw/statements";
const maxReportBytes = 2 * 1024 * 1024;
const maxRows = 5000;
export const maxMercadoPagoRequestBytes = maxReportBytes * 2 + 32_768;
export const maxMercadoPagoSelection = 100;

export const mercadoPagoReportName = z.string().regex(/^[a-z0-9_-][a-z0-9_.-]{0,179}\.csv$/i);
export const mercadoPagoCsvInput = z.string().min(1).max(maxReportBytes);
const importSource = z.discriminatedUnion("kind", [
  z.object({ kind: z.literal("csv"), csv: mercadoPagoCsvInput }),
  z.object({ kind: z.literal("report"), fileName: mercadoPagoReportName })
]);
export const mercadoPagoAccountInput = z.custom<PaymentAccountId>(isPaymentAccountId);
export const mercadoPagoPreviewInput = z.object({ source: importSource, accountId: mercadoPagoAccountInput });
export const mercadoPagoCommitInput = mercadoPagoPreviewInput.extend({
  selection: z.array(z.object({
    id: z.string().regex(/^mp-[a-f0-9]{64}$/),
    category: z.string().trim().min(1).max(70),
    confirmSimilar: z.boolean().optional()
  })).min(1).max(maxMercadoPagoSelection)
});

const reportItem = z.object({
  file_name: mercadoPagoReportName,
  begin_date: z.string().optional(),
  end_date: z.string().optional(),
  status: z.string().optional(),
  is_test: z.boolean().optional(),
  currency_id: z.string().optional()
});
const requiredHeaders = [
  "SOURCE_ID", "TRANSACTION_TYPE", "PAYMENT_METHOD_TYPE", "SETTLEMENT_NET_AMOUNT", "SETTLEMENT_CURRENCY", "SETTLEMENT_DATE"
];
const excludedTypes = new Set(["WITHDRAWAL", "WITHDRAWAL_CANCEL", "PAYOUT", "TRANSFER", "MONEY_TRANSFER", "DEPOSIT", "TOPUP", "CASH_IN", "CASH_OUT"]);
const excludedMethods = new Set(["money_transfer", "payout", "withdrawal", "topup", "cash_in", "cash_out"]);
const outgoingTransferTypes = new Set(["WITHDRAWAL", "TRANSFER", "MONEY_TRANSFER", "PAYOUT", "PAYOUTS"]);
const argentinaDate = new Intl.DateTimeFormat("en-CA", {
  timeZone: "America/Argentina/Buenos_Aires", year: "numeric", month: "2-digit", day: "2-digit"
});
const categoryDefaults = { income: "Otro ingreso", expense: "Otro gasto" };

type Source = z.infer<typeof importSource>;
type Candidate = {
  id: string;
  sourceId: string;
  title: string;
  date: string;
  amount: number;
  type: TransactionType;
  kind: "payment" | "transfer";
  detail?: string;
  reference?: string;
  channel?: string;
};

function mercadoPagoConnected(env: Env, accountId: PaymentAccountId) {
  const { token, userId } = mercadoPagoAccountCredentials(env, accountId);
  return Boolean(token && /^\d{1,19}$/.test(userId ?? ""));
}

const mercadoPagoIdentity = z.object({ id: z.union([z.string(), z.number()]), site_id: z.string(), tags: z.array(z.string()).optional() });

async function mercadoPagoRequest(url: string, token: string, body?: object): Promise<Response> {
  let response: Response;
  try {
    response = await fetch(url, {
      method: body ? "POST" : "GET",
      headers: { Authorization: `Bearer ${token}`, ...(body ? { "Content-Type": "application/json" } : {}) },
      body: body ? JSON.stringify(body) : undefined,
      // Older Workers compatibility dates reject "error" before sending the request.
      // Leave redirects unfollowed so the Bearer token stays with the configured API host.
      redirect: "manual",
      signal: AbortSignal.timeout(10_000)
    });
  } catch {
    throw new AppError("sheet-read", "Mercado Pago no respondió. Volvé a intentar o subí el CSV.", undefined, 502);
  }
  if (!response.ok && !(body && response.status === 409)) {
    const error = response.status === 401 || response.status === 403
      ? "Mercado Pago rechazó el acceso a los reportes. Revisá la credencial y los permisos de la cuenta."
      : "Mercado Pago no pudo entregar el reporte. Volvé a intentar o subí el CSV.";
    throw new AppError("sheet-read", error, undefined, 502);
  }
  return response;
}

async function verifiedMercadoPagoToken(env: Env, accountId: PaymentAccountId) {
  const { token, userId } = mercadoPagoAccountCredentials(env, accountId);
  if (!token || !mercadoPagoConnected(env, accountId)) {
    throw new AppError("env", "La consulta por API todavía no está conectada para esta cuenta.", undefined, 503);
  }
  const response = await mercadoPagoRequest("https://api.mercadopago.com/users/me", token);
  const identity = mercadoPagoIdentity.safeParse(await response.json().catch(() => null));
  if (!identity.success || String(identity.data.id) !== userId || identity.data.site_id !== "MLA" || identity.data.tags?.includes("test_user")) {
    throw new AppError("validate", "La credencial de Mercado Pago no corresponde a la cuenta argentina configurada.", undefined, 409);
  }
  return token;
}

export async function listMercadoPagoReports(env: Env, accountId: PaymentAccountId) {
  const connected = mercadoPagoConnected(env, accountId);
  if (!connected) return { connected, reports: [] };
  return { connected, reports: await listSettlementReports(await verifiedMercadoPagoToken(env, accountId)) };
}

async function listSettlementReports(token: string) {
  const response = await mercadoPagoRequest(reportEndpoint + "/list", token);
  const data: unknown = await response.json().catch(() => null);
  if (!Array.isArray(data)) {
    throw new AppError("parse", "Mercado Pago devolvió un listado de reportes inesperado.", undefined, 502);
  }
  const reports = data.flatMap((item) => {
    const parsed = reportItem.safeParse(item);
    if (!parsed.success) return [];
    const report = parsed.data;
    if (report.is_test || (report.currency_id && report.currency_id !== "ARS") ||
        (report.status && !["processed", "generated"].includes(report.status))) return [];
    return [{ fileName: report.file_name, beginDate: report.begin_date ?? "", endDate: report.end_date ?? "" }];
  });
  reports.sort((a, b) => b.endDate.localeCompare(a.endDate) || b.fileName.localeCompare(a.fileName));
  return reports.slice(0, 30);
}

async function reportText(env: Env, accountId: PaymentAccountId, source: Source) {
  if (source.kind === "csv") return source.csv;
  const token = await verifiedMercadoPagoToken(env, accountId);
  return readReportText(await mercadoPagoRequest(reportEndpoint + "/" + encodeURIComponent(source.fileName), token));
}

async function readReportText(response: Response) {
  if (/zip/i.test(response.headers.get("Content-Type") ?? "")) {
    throw new AppError("parse", "Mercado Pago devolvió un reporte comprimido. Usá un período más corto.");
  }
  if (!response.body) return "";
  const reader = response.body.getReader();
  const decoder = new TextDecoder();
  let csv = "";
  let size = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      size += value.byteLength;
      if (size > maxReportBytes) {
        await reader.cancel();
        throw new AppError("validate", "El CSV supera 2 MB. Generá un reporte para un período más corto.", undefined, 413);
      }
      csv += decoder.decode(value, { stream: true });
    }
    return csv + decoder.decode();
  } finally {
    reader.releaseLock();
  }
}

function parseCsv(csv: string) {
  const text = csv.replace(/^\uFEFF/, "").trim();
  const firstLine = text.split(/\r?\n/, 1)[0];
  const delimiter = firstLine.includes(";") ? ";" : ",";
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let quoted = false;
  let quoteClosed = false;
  for (let index = 0; index < text.length; index += 1) {
    const char = text[index];
    if (quoted) {
      if (char !== '"') field += char;
      else if (text[index + 1] === '"') {
        field += '"';
        index += 1;
      } else {
        quoted = false;
        quoteClosed = true;
      }
    } else if (char === delimiter || char === "\n" || char === "\r") {
      row.push(field.trim());
      field = "";
      quoteClosed = false;
      if (char !== delimiter) {
        if (row.some(Boolean)) rows.push(row);
        if (rows.length > maxRows) throw new AppError("validate", "El CSV supera 5.000 movimientos. Dividí el período.", undefined, 413);
        row = [];
        if (char === "\r" && text[index + 1] === "\n") index += 1;
      }
    } else if (char === '"' && field === "" && !quoteClosed) quoted = true;
    else if (quoteClosed) {
      if (char !== " " && char !== "\t") throw new AppError("parse", "El CSV tiene una celda con comillas inválidas.", undefined, 400);
    } else field += char;
  }
  if (quoted) throw new AppError("parse", "El CSV tiene una celda sin cerrar.", undefined, 400);
  row.push(field.trim());
  if (row.some(Boolean)) rows.push(row);
  return rows;
}

const operationNames = {
  SETTLEMENT: { income: "Cobro Mercado Pago", expense: "Pago Mercado Pago" },
  REFUND: { income: "Devolución recibida", expense: "Devolución emitida" }
} satisfies Record<string, Record<TransactionType, string>>;

function reportField(value: string | undefined) {
  const text = value?.replace(/\s+/g, " ").trim().slice(0, 200);
  return text && !/^(?:null|n\/a|undefined|-+)$/i.test(text) ? text : undefined;
}

function reportAmount(value: string) {
  return /^[+-]?\d{1,12}([.,]\d{1,2})?$/.test(value) ? Number(value.replace(",", ".")) : NaN;
}

export function parseMercadoPagoAccountStatement(csv: string) {
  if (new TextEncoder().encode(csv).byteLength > maxReportBytes) {
    throw new AppError("validate", "El resumen supera 2 MB. Exportá un período más corto.", undefined, 413);
  }
  const table = parseCsv(csv);
  const required = ["RELEASE_DATE", "TRANSACTION_TYPE", "REFERENCE_ID", "TRANSACTION_NET_AMOUNT", "PARTIAL_BALANCE"];
  const headerRow = table.findIndex((row) => required.every((name) => row.includes(name)));
  if (headerRow < 0) {
    throw new AppError("validate", "Subí el CSV descargado desde Resumen de cuenta de Mercado Pago.", undefined, 400);
  }
  const columns = new Map(table[headerRow].map((field, index) => [field, index]));
  let otrosEgresos = 0;
  const rows = table.slice(headerRow + 1).flatMap((cells) => {
    const field = (key: string) => cells[columns.get(key)!] ?? "";
    const rawAmount = field("TRANSACTION_NET_AMOUNT");
    if (!/^-(?:\d{1,3}(?:\.\d{3})+|\d{1,12}),\d{2}$/.test(rawAmount)) return [];
    const [, day, month, year] = field("RELEASE_DATE").match(/^(\d{2})-(\d{2})-(\d{4})$/) ?? [];
    const date = `${year}-${month}-${day}`;
    const sourceId = field("REFERENCE_ID");
    const description = reportField(field("TRANSACTION_TYPE"));
    const type = description?.match(/^(transferencia enviada|retiro|pago|compra)\b/i)?.[1]?.toLowerCase();
    const amount = Math.abs(reportAmount(rawAmount.replace(/\./g, "")));
    if (!z.iso.date().safeParse(date).success || !/^[a-z0-9_-]{1,100}$/i.test(sourceId) ||
        !type || !description || !amount || !Number.isFinite(amount)) {
      otrosEgresos++;
      return [];
    }
    const kind = type === "transferencia enviada" || type === "retiro" ? "transfer" as const : "payment" as const;
    return [{ sourceId, date, amount, description, kind }];
  });
  return { rows, otrosEgresos };
}

async function financialId(identity: string) {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(identity));
  return "mp-" + Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
}

export function mercadoPagoOutgoingId(accountId: PaymentAccountId, sourceId: string, kind: Candidate["kind"]) {
  return financialId(JSON.stringify(kind === "transfer" ? [accountId, sourceId, "transfer-out"] : [sourceId, "SETTLEMENT", "expense"]));
}

const withdrawalStatements = z.object({ results: z.array(z.object({
  id: z.string().regex(/^[a-z0-9_-]{1,128}$/i), status: z.string(),
  date_start: z.string().nullish(), date_end: z.string().nullish()
})) });

function withdrawalActivityUrl(value: string) {
  try {
    const url = new URL(value);
    if (url.origin === "https://www.mercadopago.com.ar" && url.pathname.startsWith("/activities/") && url.pathname.length <= 450) {
      return url.origin + url.pathname;
    }
  } catch { /* El campo puede venir vacío. */ }
  return undefined;
}

export function parseMercadoPagoWithdrawals(csv: string) {
  const [headers = [], ...rows] = parseCsv(csv);
  const columns = new Map(headers.map((header, index) => [header.toLowerCase(), index]));
  if (!columns.has("withdraw_id") || !columns.has("amount")) {
    throw new AppError("parse", "El reporte de Retiros no incluye el ID y el importe.");
  }
  return rows.flatMap((cells) => {
    const field = (key: string) => cells[columns.get(key) ?? -1] ?? "";
    const sourceId = field("withdraw_id");
    const amount = Math.abs(reportAmount(field("amount")));
    if (!/^[a-z0-9_-]{1,100}$/i.test(sourceId) || !amount || !Number.isFinite(amount) ||
        /reject|cancel|pend|fail|revert|revers/i.test(field("status"))) return [];
    const destination = reportField(field("bank_account_holder"));
    const bank = reportField(field("bank_name"));
    const lastFour = field("bank_account_number").match(/\d{4}$/)?.[0];
    const reason = reportField(field("payout_desc"));
    const activityUrl = withdrawalActivityUrl(field("activity_url"));
    return [{ sourceId, amount, destination, bank, lastFour, reason, activityUrl }];
  });
}

export async function syncMercadoPagoWithdrawals(env: Env, accountId: PaymentAccountId, from: string, at: Date) {
  const token = await verifiedMercadoPagoToken(env, accountId);
  const response = await mercadoPagoRequest(withdrawalsEndpoint + "?size=15&page=1", token);
  const { results } = withdrawalStatements.parse(await response.json());
  const yesterday = argentinaDate.format(new Date(at.getTime() - 86_400_000));
  const start = `${yesterday}T00:00:00.000-03:00`;
  const end = `${yesterday}T23:59:59.999-03:00`;
  const covered = results.some((row) => ["pending", "available", "empty"].includes(row.status) &&
    Date.parse(row.date_start ?? "") <= Date.parse(start) && Date.parse(row.date_end ?? "") >= Date.parse(end) - 999);

  const recent = results.filter((row) => row.status === "available" &&
    Date.parse(row.date_end ?? "") >= Date.parse(`${from}T00:00:00-03:00`))
    .sort((a, b) => Date.parse(b.date_end ?? "") - Date.parse(a.date_end ?? "")).slice(0, 3);
  const files = await Promise.allSettled(recent.map(async ({ id }) => parseMercadoPagoWithdrawals(await readReportText(
    await mercadoPagoRequest(`${withdrawalsEndpoint}/${encodeURIComponent(id)}/download?format=CSV`, token)
  )).map((row) => ({ ...row, reportId: id }))));

  let requested = false;
  let requestError: string | undefined;
  if (!covered) {
    try {
      const request = await mercadoPagoRequest(withdrawalsEndpoint, token, {
        file_format: "application/csv", filters: { creation_date: { range: { gte: start, lte: end } } }
      });
      requested = request.ok || request.status === 409;
    } catch (error) {
      requestError = error instanceof AppError ? error.message : "No se pudo solicitar el reporte de Retiros.";
    }
  }
  return {
    rows: files.flatMap((file) => file.status === "fulfilled" ? file.value : []),
    unreadable: files.filter((file) => file.status === "rejected").length,
    pending: requested || results.some((row) => row.status === "pending" && Date.parse(row.date_end ?? "") >= Date.parse(start)),
    requestError
  };
}

export async function parseMercadoPagoReport(csv: string, expectedUserId?: string, outgoingAccount?: PaymentAccountId) {
  if (new TextEncoder().encode(csv).byteLength > maxReportBytes) {
    throw new AppError("validate", "El CSV supera 2 MB. Generá un reporte para un período más corto.", undefined, 413);
  }
  const [headers = [], ...rows] = parseCsv(csv);
  const columns = new Map(headers.map((header, index) => [header.toUpperCase(), index]));
  const missingHeaders = requiredHeaders.filter((header) => !columns.has(header));
  if (missingHeaders.length) {
    throw new AppError("validate", `Subí el CSV de Todas las transacciones. Faltan las columnas ${missingHeaders.join(", ")}.`, undefined, 400);
  }
  const candidates = new Map<string, Candidate>();
  const excluded = { transfers: 0, card: 0, currency: 0, unsupported: 0, invalid: 0, duplicateRows: 0 };
  if (expectedUserId && columns.has("USER_ID")) {
    const userColumn = columns.get("USER_ID")!;
    if (rows.some((cells) => cells[userColumn] && cells[userColumn] !== expectedUserId)) {
      throw new AppError("validate", "El reporte pertenece a otra cuenta de Mercado Pago.", undefined, 409);
    }
  }
  const cancelledWithdrawals = new Set(outgoingAccount ? rows
    .filter((row) => row[columns.get("TRANSACTION_TYPE")!]?.toUpperCase() === "WITHDRAWAL_CANCEL")
    .map((row) => row[columns.get("SOURCE_ID")!]) : []);
  for (const cells of rows) {
    const column = (name: string) => cells[columns.get(name) ?? -1] ?? "";
    const operation = column("TRANSACTION_TYPE").toUpperCase();
    const method = column("PAYMENT_METHOD").toLowerCase();
    const methodType = column("PAYMENT_METHOD_TYPE").toLowerCase();
    const transfer = Boolean(outgoingAccount && (outgoingTransferTypes.has(operation) ||
      (operation === "SETTLEMENT" && (method === "money_transfer" || methodType === "money_transfer"))));
    if (!transfer && (excludedTypes.has(operation) || excludedMethods.has(method) || excludedMethods.has(methodType))) {
      excluded.transfers += 1;
      continue;
    }
    if (column("SETTLEMENT_CURRENCY").toUpperCase() !== "ARS" || (column("SITE") && column("SITE") !== "MLA")) {
      excluded.currency += 1;
      continue;
    }
    if (!transfer && operation !== "SETTLEMENT" && operation !== "REFUND") {
      excluded.unsupported += 1;
      continue;
    }
    const sourceId = column("SOURCE_ID");
    const money = column("SETTLEMENT_NET_AMOUNT");
    const amount = reportAmount(money);
    const timestamp = column("SETTLEMENT_DATE");
    const recordedDate = /^\d{4}-\d{2}-\d{2}T.+(?:Z|[+-]\d{2}:?\d{2})$/i.test(timestamp) ? new Date(timestamp) : new Date(NaN);
    if (!/^[a-z0-9_-]{1,100}$/i.test(sourceId) || !amount || !Number.isFinite(amount) || !Number.isFinite(recordedDate.getTime())) {
      excluded.invalid += 1;
      continue;
    }
    if (outgoingAccount && (amount > 0 || operation === "REFUND" || (operation === "WITHDRAWAL" && cancelledWithdrawals.has(sourceId)))) {
      continue;
    }
    // Outgoing card entries already belong in the card ledger. A merchant's incoming card settlement is wallet money.
    if (((operation === "SETTLEMENT" && amount < 0) || (operation === "REFUND" && amount > 0)) &&
        ["credit_card", "debit_card", "prepaid_card"].includes(methodType)) {
      excluded.card += 1;
      continue;
    }
    const type: TransactionType = amount > 0 ? "income" : "expense";
    const refundId = operation === "REFUND" ? column("REFUND_ID") : "";
    const eventId = operation === "REFUND" ? refundId || recordedDate.toISOString() + "/" + amount : type;
    const identity = JSON.stringify(transfer ? [outgoingAccount, sourceId, "transfer-out"] : [sourceId, operation, eventId]);
    if (candidates.has(identity)) {
      excluded.duplicateRows += 1;
      continue;
    }
    candidates.set(identity, {
      id: "",
      sourceId,
      title: transfer ? "Transferencia saliente" : operationNames[operation as keyof typeof operationNames][type],
      date: argentinaDate.format(recordedDate),
      amount: Math.abs(amount),
      type,
      kind: transfer ? "transfer" : "payment",
      detail: reportField(column("DESCRIPTION")),
      reference: reportField(column("EXTERNAL_REFERENCE")),
      channel: reportField([column("BUSINESS_UNIT"), column("SUB_UNIT")].filter(Boolean).join(" · "))
    });
  }
  for (const [identity, candidate] of candidates) {
    candidate.id = await financialId(identity);
  }
  return { candidates: [...candidates.values()].sort((a, b) => b.date.localeCompare(a.date)), excluded };
}

export function comparableMercadoPagoKey(movement: Pick<TransactionRecord, "date" | "type" | "amount">) {
  return `${movement.date}/${movement.type}/${Math.round(movement.amount * 100)}`;
}

export async function previewMercadoPagoImport(env: Env, { source, accountId }: z.infer<typeof mercadoPagoPreviewInput>, outgoingOnly = false) {
  const { userId } = mercadoPagoAccountCredentials(env, accountId);
  const parsed = await parseMercadoPagoReport(await reportText(env, accountId, source), userId, outgoingOnly ? accountId : undefined);
  return { rows: await describeImport(env, accountId, parsed.candidates), excluded: parsed.excluded };
}

async function describeImport(env: Env, accountId: PaymentAccountId, candidates: Candidate[]) {
  const [movements, transfers] = await Promise.all([
    candidates.some((row) => row.kind === "payment") ? listTransactions(env) : [],
    candidates.some((row) => row.kind === "transfer") ? listMercadoPagoTransfers(env) : []
  ]);
  const imported = new Set(movements.map((item) => item.id));
  const importedTransfers = new Set(transfers.map((item) => item.id));
  const similarKeys = new Set(movements.filter((item) => !item.id.startsWith("mp-") &&
    (!item.paymentAccountId || item.paymentAccountId === accountId)).map(comparableMercadoPagoKey));
  return candidates.map((row) => ({
    ...row,
    category: row.kind === "transfer" ? "Transferencias" : categoryDefaults[row.type],
    imported: row.kind === "transfer" ? importedTransfers.has(row.id) : imported.has(row.id),
    similar: row.kind === "payment" && similarKeys.has(comparableMercadoPagoKey(row))
  }));
}

export async function commitMercadoPagoImport(env: Env, input: z.infer<typeof mercadoPagoCommitInput>, outgoingOnly = false) {
  const preview = await previewMercadoPagoImport(env, input, outgoingOnly);
  const selected = new Map(input.selection.map((row) => [row.id, row]));
  const byId = new Map(preview.rows.map((row) => [row.id, row]));
  let alreadyImported = 0;
  const transfers: Omit<MercadoPagoTransfer, "createdAt">[] = [];
  const transactions = [...selected.values()].flatMap((choice) => {
    const row = byId.get(choice.id);
    if (!row || (!row.imported && row.similar && !choice.confirmSimilar)) {
      throw new AppError("validate", "El reporte o los movimientos cambiaron. Volvé a revisar la vista previa.", undefined, 409);
    }
    if (row.imported) {
      alreadyImported += 1;
      return [];
    }
    if (row.kind === "transfer") {
      transfers.push({
        id: row.id, paymentAccountId: input.accountId, sourceId: row.sourceId, title: row.detail || row.title,
        date: row.date, amount: row.amount
      });
      return [];
    }
    return [{
      id: row.id, type: row.type, amount: row.amount, category: choice.category,
      title: row.detail?.slice(0, 60) || row.title, description: `Mercado Pago · Operación ${row.sourceId}`, date: row.date,
      dueDate: "", paymentMethod: "mercado_pago" as const, paymentAccountId: input.accountId
    }];
  });
  const result = await importTransactions(env, transactions);
  const savedTransfers = await importMercadoPagoTransfers(env, transfers);
  return {
    imported: result.imported, alreadyImported: alreadyImported + result.skipped + savedTransfers.skipped,
    ...(outgoingOnly ? { transfersImported: savedTransfers.imported } : {})
  };
}

export async function reviewMercadoPagoOutgoing(env: Env, accountId: PaymentAccountId, fileName?: string, reportLimit = 3) {
  if (fileName) {
    const preview = await previewMercadoPagoImport(env, { accountId, source: { kind: "report", fileName } }, true);
    return { connected: true, reports: [], rows: preview.rows.map((row) => ({ ...row, fileName })), unreadableReports: [] };
  }

  if (!mercadoPagoConnected(env, accountId)) return { connected: false, reports: [], rows: [], unreadableReports: [] };
  const token = await verifiedMercadoPagoToken(env, accountId);
  const reports = await listSettlementReports(token);
  const { userId } = mercadoPagoAccountCredentials(env, accountId);
  const newest = reports.slice(0, reportLimit);
  const parsed = await Promise.allSettled(newest.map(async ({ fileName }) =>
    parseMercadoPagoReport(await readReportText(await mercadoPagoRequest(reportEndpoint + "/" + encodeURIComponent(fileName), token)), userId, accountId)));
  const byId = new Map<string, Candidate & { fileName: string }>();
  const unreadableReports: string[] = [];
  for (const [index, result] of parsed.entries()) {
    const { fileName } = newest[index];
    if (result.status === "rejected") {
      unreadableReports.push(fileName);
      continue;
    }
    for (const row of result.value.candidates) {
      const previous = byId.get(row.id);
      if (!previous) byId.set(row.id, { ...row, fileName });
      else {
        previous.detail ??= row.detail;
        previous.reference ??= row.reference;
        previous.channel ??= row.channel;
      }
    }
  }
  const candidates = [...byId.values()];
  candidates.sort((a, b) => b.date.localeCompare(a.date) || a.id.localeCompare(b.id));
  const rows = await describeImport(env, accountId, candidates);
  return {
    connected: true, reports, unreadableReports,
    rows: rows.map((row) => ({ ...row, fileName: byId.get(row.id)!.fileName }))
  };
}
