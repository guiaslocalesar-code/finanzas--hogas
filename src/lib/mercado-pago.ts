import { z } from "zod";
import { isPaymentAccountId, mercadoPagoAccountCredentials, type PaymentAccountId } from "./payment-accounts";
import { importTransactions, listTransactions } from "./sheets";
import { AppError, type Env, type TransactionRecord, type TransactionType } from "./types";

const reportEndpoint = "https://api.mercadopago.com/v1/account/settlement_report";
const maxReportBytes = 2 * 1024 * 1024;
const maxRows = 5000;
export const maxMercadoPagoRequestBytes = maxReportBytes * 2 + 32_768;
export const maxMercadoPagoSelection = 100;

const reportName = z.string().regex(/^[a-z0-9_-][a-z0-9_.-]{0,179}\.csv$/i);
const importSource = z.discriminatedUnion("kind", [
  z.object({ kind: z.literal("csv"), csv: z.string().min(1).max(maxReportBytes) }),
  z.object({ kind: z.literal("report"), fileName: reportName })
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
  file_name: reportName,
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
};

function mercadoPagoConnected(env: Env, accountId: PaymentAccountId) {
  const { token, userId } = mercadoPagoAccountCredentials(env, accountId);
  return Boolean(token && /^\d{1,19}$/.test(userId ?? ""));
}

const mercadoPagoIdentity = z.object({ id: z.union([z.string(), z.number()]), site_id: z.string(), tags: z.array(z.string()).optional() });

async function mercadoPagoRequest(url: string, token: string): Promise<Response> {
  let response: Response;
  try {
    response = await fetch(url, {
      headers: { Authorization: `Bearer ${token}` },
      redirect: "error",
      signal: AbortSignal.timeout(10_000)
    });
  } catch {
    throw new AppError("sheet-read", "Mercado Pago no respondió. Volvé a intentar o subí el CSV.", undefined, 502);
  }
  if (!response.ok) {
    const error = response.status === 401 || response.status === 403
      ? "Mercado Pago rechazó el acceso a los reportes. Revisá la credencial y los permisos de la cuenta."
      : "Mercado Pago no pudo entregar el reporte. Volvé a intentar o subí el CSV.";
    throw new AppError("sheet-read", error, undefined, 502);
  }
  return response;
}

async function reportRequest(env: Env, accountId: PaymentAccountId, path: string): Promise<Response> {
  const { token, userId } = mercadoPagoAccountCredentials(env, accountId);
  if (!token || !mercadoPagoConnected(env, accountId)) {
    throw new AppError("env", "La consulta por API todavía no está conectada para esta cuenta.", undefined, 503);
  }
  const response = await mercadoPagoRequest("https://api.mercadopago.com/users/me", token);
  const identity = mercadoPagoIdentity.safeParse(await response.json().catch(() => null));
  if (!identity.success || String(identity.data.id) !== userId || identity.data.site_id !== "MLA" || identity.data.tags?.includes("test_user")) {
    throw new AppError("validate", "La credencial de Mercado Pago no corresponde a la cuenta argentina configurada.", undefined, 409);
  }
  return mercadoPagoRequest(reportEndpoint + path, token);
}

export async function listMercadoPagoReports(env: Env, accountId: PaymentAccountId) {
  const connected = mercadoPagoConnected(env, accountId);
  if (!connected) return { connected, reports: [] };
  const response = await reportRequest(env, accountId, "/list");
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
  return { connected, reports: reports.slice(0, 30) };
}

async function reportText(env: Env, accountId: PaymentAccountId, source: Source) {
  if (source.kind === "csv") return source.csv;
  const response = await reportRequest(env, accountId, "/" + encodeURIComponent(source.fileName));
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

export async function parseMercadoPagoReport(csv: string, expectedUserId?: string) {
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
  for (const cells of rows) {
    const column = (name: string) => cells[columns.get(name) ?? -1] ?? "";
    const operation = column("TRANSACTION_TYPE").toUpperCase();
    const method = column("PAYMENT_METHOD").toLowerCase();
    const methodType = column("PAYMENT_METHOD_TYPE").toLowerCase();
    if (excludedTypes.has(operation) || excludedMethods.has(method) || excludedMethods.has(methodType)) {
      excluded.transfers += 1;
      continue;
    }
    if (column("SETTLEMENT_CURRENCY").toUpperCase() !== "ARS" || (column("SITE") && column("SITE") !== "MLA")) {
      excluded.currency += 1;
      continue;
    }
    if (operation !== "SETTLEMENT" && operation !== "REFUND") {
      excluded.unsupported += 1;
      continue;
    }
    const sourceId = column("SOURCE_ID");
    const money = column("SETTLEMENT_NET_AMOUNT");
    const amount = /^[+-]?\d{1,12}([.,]\d{1,2})?$/.test(money) ? Number(money.replace(",", ".")) : NaN;
    const timestamp = column("SETTLEMENT_DATE");
    const recordedDate = /^\d{4}-\d{2}-\d{2}T.+(?:Z|[+-]\d{2}:?\d{2})$/i.test(timestamp) ? new Date(timestamp) : new Date(NaN);
    if (!/^[a-z0-9_-]{1,100}$/i.test(sourceId) || !amount || !Number.isFinite(amount) || !Number.isFinite(recordedDate.getTime())) {
      excluded.invalid += 1;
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
    const identity = JSON.stringify([sourceId, operation, eventId]);
    if (candidates.has(identity)) {
      excluded.duplicateRows += 1;
      continue;
    }
    candidates.set(identity, {
      id: "",
      sourceId,
      title: operationNames[operation][type],
      date: argentinaDate.format(recordedDate),
      amount: Math.abs(amount),
      type
    });
  }
  for (const [identity, candidate] of candidates) {
    const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(identity));
    candidate.id = "mp-" + Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
  }
  return { candidates: [...candidates.values()].sort((a, b) => b.date.localeCompare(a.date)), excluded };
}

function comparableKey(movement: Pick<TransactionRecord, "date" | "type" | "amount">) {
  return `${movement.date}/${movement.type}/${Math.round(movement.amount * 100)}`;
}

export async function previewMercadoPagoImport(env: Env, { source, accountId }: z.infer<typeof mercadoPagoPreviewInput>) {
  const { userId } = mercadoPagoAccountCredentials(env, accountId);
  const parsed = await parseMercadoPagoReport(await reportText(env, accountId, source), userId);
  const movements = parsed.candidates.length ? await listTransactions(env) : [];
  const imported = new Set(movements.map((item) => item.id));
  const similarKeys = new Set(movements.filter((item) => !item.id.startsWith("mp-") &&
    (!item.paymentAccountId || item.paymentAccountId === accountId)).map(comparableKey));
  const rows = parsed.candidates.map((row) => ({
    ...row,
    category: categoryDefaults[row.type],
    imported: imported.has(row.id),
    similar: similarKeys.has(comparableKey(row))
  }));
  return { rows, excluded: parsed.excluded };
}

export async function commitMercadoPagoImport(env: Env, input: z.infer<typeof mercadoPagoCommitInput>) {
  const preview = await previewMercadoPagoImport(env, input);
  const selected = new Map(input.selection.map((row) => [row.id, row]));
  const byId = new Map(preview.rows.map((row) => [row.id, row]));
  let alreadyImported = 0;
  const transactions = [...selected.values()].flatMap((choice) => {
    const row = byId.get(choice.id);
    if (!row || (!row.imported && row.similar && !choice.confirmSimilar)) {
      throw new AppError("validate", "El reporte o los movimientos cambiaron. Volvé a revisar la vista previa.", undefined, 409);
    }
    if (row.imported) {
      alreadyImported += 1;
      return [];
    }
    return [{
      id: row.id, type: row.type, amount: row.amount, category: choice.category,
      title: row.title, description: `Mercado Pago · Operación ${row.sourceId}`, date: row.date,
      dueDate: "", paymentMethod: "mercado_pago" as const, paymentAccountId: input.accountId
    }];
  });
  const result = await importTransactions(env, transactions);
  return { imported: result.imported, alreadyImported: alreadyImported + result.skipped };
}
