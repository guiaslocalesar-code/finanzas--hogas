import { z } from "zod";
import { appendCardLedgerEvent, getCard, getCardsDashboard, listCards, listCardSummaries, listInstallmentDetails, readCardLedgerEvents } from "./finance-modules";
import { extractPdfText, parseDetectedStatement } from "./pdf-statements";
import { listTransactions } from "./sheets";
import { AppError, isCardPaymentMethod, isPaymentMethod, type CardStatementPaymentDashboardItem, type CardSummaryRecord, type Env, type InstallmentDetailRecord, type MovementPayment } from "./types";

export const cardRef = z.string().trim().min(1).max(160);
export const cardRequestId = z.string().trim().min(8).max(128);
export const cardMonth = z.string().regex(/^[12]\d{3}-(0[1-9]|1[0-2])$/);
const currencies = new Set(Intl.supportedValuesOf("currency"));
export const cardCurrency = z.string().trim().toUpperCase().refine((value) => currencies.has(value), "Ingresá una moneda ISO válida, por ejemplo ARS o USD.");
const amount = z.number().finite().min(-1e12).max(1e12).transform(round);
const nonnegative = amount.refine((value) => value >= 0);
const positive = amount.refine((value) => value > 0);
const shortText = z.string().trim().max(160);
export const cardClassification = z.enum(["home", "guias", "business", "pending"]);
const kind = z.enum(["purchase", "interest", "loan", "refinancing", "recurring", "refund", "payment", "transfer", "balance", "fee"]);
const installment = z.number().int().min(1).max(360);
export const paymentState = z.enum(["unconfirmed", "unpaid", "paid"]);

export const cardAllocations = z.array(z.object({
  role: cardClassification, company: shortText.optional(), percent: z.number().finite().gt(0).max(100)
})).min(1).max(20).superRefine((rows, ctx) => {
  const keys = rows.map((row) => row.role === "business" ? normalize(row.company ?? "") : row.role);
  if (rows.some((row) => row.role === "business" && !normalize(row.company ?? ""))) {
    ctx.addIssue({ code: "custom", message: "Ingresá el nombre de cada empresa." });
  }
  if (Math.abs(rows.reduce((sum, row) => sum + row.percent, 0) - 100) > 1e-7) {
    ctx.addIssue({ code: "custom", message: "La distribución tiene que sumar 100%." });
  }
  if (new Set(keys).size !== keys.length || keys.some((key, index) => rows[index].role === "business" && key === "guias locales")) {
    ctx.addIssue({ code: "custom", message: "Usá una sola fila para cada parte y la opción Guías Locales cuando corresponda." });
  }
}).transform((rows) => rows.map((row) => ({
  role: row.role, percent: row.percent, ...(row.role === "business" ? { company: row.company } : {})
})));
type Allocation = z.output<typeof cardAllocations>[number];

const bankBalance = z.object({
  currency: cardCurrency, total: amount.nullable(), minimum: nonnegative.nullable().optional(),
  previousBalance: amount.nullable().optional(), interest: nonnegative.nullable().optional(), taxes: nonnegative.nullable().optional()
});
export const cardStatementFields = z.object({
  dueDate: z.iso.date().optional(), closingDate: z.iso.date().nullable().optional(),
  balances: z.array(bankBalance).min(1).max(12).optional(),
  partial: z.boolean().optional(), status: z.enum(["open", "closed"]).optional()
}).superRefine((data, ctx) => {
  if (data.closingDate && data.dueDate && data.closingDate > data.dueDate) {
    ctx.addIssue({ code: "custom", message: "La fecha de cierre no puede ser posterior al vencimiento." });
  }
  if (data.balances && new Set(data.balances.map((row) => row.currency)).size !== data.balances.length) {
    ctx.addIssue({ code: "custom", message: "Ingresá un total por moneda." });
  }
});
type StatementFields = z.output<typeof cardStatementFields>;

export const cardLineInput = z.object({
  reference: cardRef.optional(), planReference: cardRef.optional(), merchant: shortText.min(1),
  title: shortText.optional(), date: z.iso.date().optional(), currency: cardCurrency.default("ARS"),
  kind: kind.default("purchase"), amount, number: installment.default(1), total: installment.default(1),
  allocations: cardAllocations.optional(), payment: paymentState.optional()
}).superRefine((line, ctx) => {
  if (line.number > line.total) ctx.addIssue({ code: "custom", message: "La cuota actual supera la cantidad total." });
  if (!line.amount) ctx.addIssue({ code: "custom", message: "El importe tiene que ser distinto de cero." });
  if (line.amount < 0 && !["refund", "payment", "transfer", "balance"].includes(line.kind)) {
    ctx.addIssue({ code: "custom", message: "Usá el tipo Devolución para un crédito por un consumo." });
  }
});
type InputLine = z.output<typeof cardLineInput>;
type LedgerLine = InputLine & { id: string; cardId: string; period: string; source: string; legacy?: boolean };
type BankBalance = z.output<typeof bankBalance>;
type Statement = {
  id: string; cardId: string; period: string; dueDate: string; closingDate: string;
  balances: BankBalance[]; partial: boolean; sources: string[]; warnings: string[];
  status?: "open" | "closed"; fileName?: string; legacyId?: string; legacyPaid?: number; legacyPaidInFull?: boolean;
};

type LedgerLink = { movementId: string; remove: boolean };

type Event =
  | { type: "import"; cardId: string; period: string; source: string; fileName?: string; warnings: string[]; fields: StatementFields }
  | { type: "update"; cardId: string; period: string; fields: StatementFields }
  | { type: "classify"; id: string; allocations?: Allocation[]; payment?: z.output<typeof paymentState>; link?: LedgerLink }
  | ({ type: "link"; id: string } & LedgerLink)
  | { type: "payment"; id: string; currency: string; amount: number; date: string };

export const cardImportInput = {
  requestId: cardRequestId, cardId: cardRef, period: cardMonth,
  fields: cardStatementFields.optional(), entries: z.array(cardLineInput).max(700).optional(),
  csv: z.string().max(500000).optional(), pdfBase64: z.string().max(5600000).optional(),
  fileName: shortText.optional(), previewOnly: z.boolean().default(false)
};

export const cardUpdateInput = z.object({ requestId: cardRequestId, cardId: cardRef, period: cardMonth, fields: cardStatementFields });
const linkFields = { movementId: cardRef, remove: z.boolean().default(false) };
export const cardClassificationInput = z.object({ requestId: cardRequestId, id: cardRef,
  allocations: cardAllocations.optional(), payment: paymentState.optional(), link: z.object(linkFields).optional() });
export const cardLinkInput = z.object({ requestId: cardRequestId, id: cardRef, ...linkFields });

function fail(message: string, status = 400): never {
  throw new AppError("validate", message, undefined, status);
}

export function parseCardInput<T extends z.ZodType>(schema: T, data: unknown): z.output<T> {
  const result = schema.safeParse(data);
  if (result.success) return result.data;
  const issue = result.error.issues[0];
  return fail(issue.path.length ? issue.path.join(".") + " · " + issue.message : issue.message);
}

function normalize(text: string): string {
  return text.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase().replace(/[^a-z0-9]+/g, " ").trim();
}

function round(value: number): number {
  return Math.round((value + Math.sign(value) * Number.EPSILON) * 100) / 100;
}

function periodKey(cardId: string, period: string): string {
  return cardId + ":" + period;
}

function localDate(): string {
  return new Intl.DateTimeFormat("sv-SE", { timeZone: "America/Argentina/Buenos_Aires" }).format(new Date());
}

export function nextCardMonth(period: string, offset: number): string {
  const [year, month] = period.split("-").map(Number);
  const date = new Date(Date.UTC(year, month - 1 + offset, 1));
  return date.toISOString().slice(0, 7);
}

function dateForMonth(period: string, day: number): string {
  const [year, month] = period.split("-").map(Number);
  const last = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return period + "-" + String(Math.min(last, day || last)).padStart(2, "0");
}

async function digest(value: string): Promise<string> {
  const bytes = new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(value)));
  return Array.from(bytes.slice(0, 16), (byte) => byte.toString(16).padStart(2, "0")).join("");
}

function lineFingerprint(line: InputLine): string {
  return JSON.stringify([normalize(line.merchant), line.date ?? "", line.currency, line.kind, line.amount, line.number, line.total]);
}

function bankAmount(line: InputLine): number {
  return ["refund", "payment"].includes(line.kind) ? -Math.abs(line.amount) : line.amount;
}

function countsAsCharge(line: InputLine): boolean {
  return !["payment", "transfer", "balance"].includes(line.kind);
}

function mergeStatement(previous: Statement | undefined, event: Extract<Event, { type: "import" | "update" }>): Statement {
  const prior = previous ?? {
    id: periodKey(event.cardId, event.period), cardId: event.cardId, period: event.period,
    dueDate: "", closingDate: "", balances: [], partial: true, sources: [], warnings: []
  };
  const balances = new Map(prior.balances.map((row) => [row.currency, row]));
  for (const row of event.fields.balances ?? []) {
    const priorBalance = balances.get(row.currency);
    balances.set(row.currency, { ...priorBalance, ...row, total: row.total ?? priorBalance?.total ?? null });
  }
  return {
    ...prior, dueDate: event.fields.dueDate ?? prior.dueDate,
    closingDate: event.fields.closingDate === undefined ? prior.closingDate : event.fields.closingDate ?? "",
    partial: event.fields.partial ?? prior.partial, status: event.fields.status ?? prior.status, balances: [...balances.values()],
    ...(event.type === "import" ? {
      sources: [...new Set([...prior.sources, event.source])], fileName: event.fileName ?? prior.fileName,
      warnings: [...new Set([...prior.warnings, ...event.warnings])]
    } : {})
  };
}

function legacyStatement(row: CardSummaryRecord): Statement | null {
  const period = (row.dueDate || row.closingDate || row.statementDate).slice(0, 7);
  if (!row.cardId || !cardMonth.safeParse(period).success) return null;
  const balances: BankBalance[] = [{ currency: "ARS", total: row.totalAmountARS, minimum: row.minimumPaymentARS || null }];
  if (row.totalAmountUSD || row.minimumPaymentUSD) balances.push({ currency: "USD", total: row.totalAmountUSD, minimum: row.minimumPaymentUSD || null });
  return {
    id: periodKey(row.cardId, period), cardId: row.cardId, period, closingDate: row.closingDate,
    dueDate: row.dueDate, balances, partial: true, sources: [row.sourceType || "manual"],
    warnings: ["Resumen anterior. El detalle disponible puede estar incompleto."],
    legacyId: row.summaryId, legacyPaid: row.paidAmount, legacyPaidInFull: row.status === "PAID"
  };
}

function legacyLine(row: InstallmentDetailRecord): LedgerLine | null {
  const period = row.dueMonth || row.dueDate.slice(0, 7);
  if (!row.cardId || !row.amount || !cardMonth.safeParse(period).success) return null;
  const business = Math.min(100, Math.max(0, row.businessPercent || 0));
  const pending = !!row.summaryId && !business && /^Cuota \d+\/\d+\. Restantes: \d+$/i.test(row.notes) && row.ownerType === "Leandro";
  const allocations: Allocation[] = [];
  if (business) allocations.push(/guias locales/.test(normalize(row.notes)) ? { role: "guias", percent: business } :
    { role: "business", company: "Negocio sin identificar", percent: business });
  if (business < 100) allocations.push({ role: pending ? "pending" : "home", percent: 100 - business });
  return { id: row.installmentId, cardId: row.cardId, period, date: row.purchaseDate || undefined,
    merchant: row.merchant || "Compra en cuotas", amount: row.amount, currency: row.currency, kind: "purchase",
    number: row.installmentNumber || 1, total: Math.max(row.installmentNumber, row.installmentTotal, 1),
    allocations: pending ? undefined : allocations, source: "CuotasDetalle", legacy: true };
}

async function ledgerState(env: Env, fresh = false) {
  const [legacyStatements, legacyLines, stored] = await Promise.all([
    listCardSummaries(env), listInstallmentDetails(env), readCardLedgerEvents(env, fresh)
  ]);
  const statements = new Map<string, Statement>();
  const latestLegacy = new Map<string, string>();
  for (const row of legacyStatements) {
    const statement = legacyStatement(row);
    if (!statement) continue;
    latestLegacy.set(row.summaryId, statement.id);
    if (!statements.has(statement.id)) statements.set(statement.id, statement);
  }
  const lines = new Map<string, LedgerLine>();
  for (const row of legacyLines) {
    if (row.summaryId && latestLegacy.get(row.summaryId) && statements.get(latestLegacy.get(row.summaryId)!)?.legacyId !== row.summaryId) continue;
    const line = legacyLine(row);
    if (line) lines.set(line.id, line);
  }
  const overrides = new Map<string, Pick<LedgerLine, "allocations" | "payment">>();
  const linksByMovement = new Map<string, string>();
  const payments = new Map<string, Map<string, number>>();
  for (const parts of stored.values()) {
    const event = JSON.parse(parts[0]) as Event;
    if (event.type === "import" || event.type === "update") {
      const id = periodKey(event.cardId, event.period);
      statements.set(id, mergeStatement(statements.get(id), event));
      for (const part of parts.slice(1)) {
        const line = JSON.parse(part) as LedgerLine;
        const previous = lines.get(line.id);
        lines.set(line.id, { ...previous, ...line });
      }
    } else if (event.type === "classify") {
      const override = { ...(overrides.get(event.id) ?? {}) };
      if (event.allocations) override.allocations = event.allocations;
      if (event.payment) override.payment = event.payment;
      overrides.set(event.id, override);
      if (event.link) applyLedgerLink(linksByMovement, event.id, event.link);
    } else if (event.type === "link") {
      applyLedgerLink(linksByMovement, event.id, event);
    } else {
      const amounts = payments.get(event.id) ?? new Map();
      amounts.set(event.currency, round((amounts.get(event.currency) ?? 0) + event.amount));
      payments.set(event.id, amounts);
    }
  }
  for (const [id, override] of overrides) {
    const line = lines.get(id);
    if (line) lines.set(id, { ...line, ...override });
  }
  return { statements, lines, latestLegacy, linksByMovement, payments, stored };
}

function applyLedgerLink(links: Map<string, string>, id: string, link: LedgerLink) {
  if (link.remove) {
    if (links.get(link.movementId) === id) links.delete(link.movementId);
    return;
  }
  for (const [movement, line] of links) if (line === id) links.delete(movement);
  links.set(link.movementId, id);
}

function selectExisting(state: Awaited<ReturnType<typeof ledgerState>>, requestId: string, event: Event) {
  const prior = state.stored.get(requestId);
  if (!prior) return null;
  if (prior[0] !== JSON.stringify(event)) return fail("El identificador de operación ya se usó con otros datos.", 409);
  return prior;
}

export async function importCardLedger(env: Env, input: z.output<z.ZodObject<typeof cardImportInput>>) {
  const card = await getCard(env, input.cardId);
  if (!card) return fail("No encontré esa tarjeta.", 404);
  if ([input.csv !== undefined, input.pdfBase64 !== undefined, input.entries !== undefined].filter(Boolean).length > 1) {
    return fail("Elegí PDF, CSV o datos estructurados para cada importación.");
  }
  if (input.fields?.dueDate && !input.fields.dueDate.startsWith(input.period + "-")) return fail("El vencimiento debe corresponder al período seleccionado.");
  const source = input.pdfBase64 !== undefined ? "pdf" : input.csv !== undefined ? "csv" : "structured";
  const parsed = source === "pdf" ? await readCardPdf(input.pdfBase64!, input.fileName || "Resumen.pdf", input.period) :
    source === "csv" ? readCardCsv(input.csv!) : { fields: {}, entries: input.entries ?? [], warnings: [] };
  const fields = parseCardInput(cardStatementFields, { ...parsed.fields, ...input.fields,
    ...(source === "pdf" ? { partial: true } : {})
  });
  if (input.period > localDate().slice(0,7) && parsed.entries.some((line) => line.payment === "paid")) {
    return fail("Las cuotas futuras deben quedar pendientes de confirmación.");
  }
  if (fields.dueDate && !fields.dueDate.startsWith(input.period + "-")) return fail("El vencimiento debe corresponder al período seleccionado.");
  if (!parsed.entries.length && !fields.balances?.some((row) => row.total !== null) && !input.previewOnly) {
    return fail("El archivo no contiene consumos ni totales reconocidos. Completá los datos o importá un CSV.");
  }
  const { cardId, period, fileName, requestId } = input;
  const event: Event = { type: "import", cardId, period, source, fileName, warnings: parsed.warnings, fields };
  if (input.previewOnly) return { id: periodKey(cardId, period), fields, warnings: parsed.warnings, entries: parsed.entries, preview: true };
  const state = await ledgerState(env, true);
  const prior = selectExisting(state, requestId, event);
  const matches = [...state.lines.values()].filter((line) => line.cardId === cardId && line.period === period);
  const seen = new Map<string, number>();
  const entries = await Promise.all(parsed.entries.map(async (line, index) => {
    const key = lineFingerprint(line);
    const ordinal = (seen.get(key) ?? 0) + 1;
    seen.set(key, ordinal);
    const fingerprintId = await digest(JSON.stringify([cardId, period, key, ordinal]));
    const referenceId = line.reference ? await digest(JSON.stringify([cardId, period, line.reference])) : "";
    const exact = matches.filter((match) => lineFingerprint(match) === key &&
      (!line.reference || !match.reference || line.reference === match.reference));
    const existing = line.reference && matches.find((match) => match.reference === line.reference || match.id === referenceId) ||
      exact[ordinal - 1];
    const original = prior ? JSON.parse(prior[index + 1] || "null") as LedgerLine | null : null;
    return { ...line, id: original?.id ?? existing?.id ?? (referenceId || fingerprintId), cardId, period, source };
  }));
  if (new Set(entries.map((line) => line.id)).size !== entries.length) return fail("Hay referencias de consumo repetidas en el archivo.");
  const parts = [JSON.stringify(event), ...entries.map((entry) => JSON.stringify(entry))];
  if (prior && JSON.stringify(prior) !== JSON.stringify(parts)) return fail("El identificador ya se usó con otros consumos.", 409);
  const applied = prior ? false : await appendCardLedgerEvent(env, requestId, parts);
  return { id: periodKey(cardId, period), imported: entries.length, applied, warnings: parsed.warnings, preview: false };
}

export async function updateCardLedger(env: Env, input: { requestId: string; cardId: string; period: string; fields: StatementFields }) {
  const id = periodKey(input.cardId, input.period);
  const { statements } = await ledgerState(env, true);
  if (!statements.has(id)) return fail("No encontré ese resumen.", 404);
  if (input.fields.dueDate && !input.fields.dueDate.startsWith(input.period + "-")) return fail("El vencimiento debe corresponder al período seleccionado.");
  const event: Event = { type: "update", cardId: input.cardId, period: input.period, fields: input.fields };
  const updated = mergeStatement(statements.get(id), event);
  if (updated.closingDate && updated.dueDate && updated.closingDate > updated.dueDate) return fail("La fecha de cierre no puede ser posterior al vencimiento.");
  return { id, applied: await appendCardLedgerEvent(env, input.requestId, [JSON.stringify(event)]) };
}

export async function classifyCardLine(env: Env, input: z.output<typeof cardClassificationInput>) {
  const state = await ledgerState(env, true);
  const line = state.lines.get(input.id);
  if (!line) return fail("No encontré ese consumo.", 404);
  if (!input.allocations && !input.payment && !input.link) return fail("Ingresá una distribución, un estado de pago o un vínculo.");
  if (input.allocations && !countsAsCharge(line)) return fail("Los pagos, saldos y transferencias no se clasifican como gastos.");
  if (input.payment === "paid" && line.period > localDate().slice(0, 7)) return fail("Una cuota futura no se registra como pagada. Registrá un pago bancario confirmado cuando corresponda.");
  const event: Event = { type: "classify", id: input.id, allocations: input.allocations, payment: input.payment, link: input.link };
  if (selectExisting(state, input.requestId, event)) return { id: line.id, applied: false };
  if (input.link) await validateLedgerLink(env, state.linksByMovement, line, input.link);
  return { id: input.id, applied: await appendCardLedgerEvent(env, input.requestId, [JSON.stringify(event)]) };
}

export async function matchCardLine(env: Env, id: string) {
  const [{ lines, linksByMovement }, movements] = await Promise.all([ledgerState(env), listTransactions(env)]);
  const line = lines.get(id);
  if (!line) return fail("No encontré ese consumo.", 404);
  const movementId = [...linksByMovement].find(([, operation]) => operation === id)?.[0];
  const candidates = movements.filter((movement) => isMatchingMovement(line, movement) &&
    (!linksByMovement.has(movement.id) || linksByMovement.get(movement.id) === id) &&
    (!line.date || movement.date === line.date || movement.date.startsWith(line.period + "-"))
  ).sort((a, b) => Number(b.date === line.date) - Number(a.date === line.date)).slice(0, 30);
  return { movementId, candidates: candidates.map(({ id, title, description, date, amount }) => ({ id, title, description, date, amount })) };
}

function isMatchingMovement(line: LedgerLine, movement: Awaited<ReturnType<typeof listTransactions>>[number]) {
  return (movement.currency || "ARS") === line.currency && round(movement.amount) === Math.abs(line.amount) &&
    movement.type === (line.kind === "refund" ? "income" : "expense") && line.kind !== "balance";
}

export async function reconcileCardLine(env: Env, input: { requestId: string; id: string; movementId: string; remove: boolean }) {
  const { requestId, ...fields } = input;
  const event: Event = { type: "link", ...fields };
  const state = await ledgerState(env, true);
  if (selectExisting(state, requestId, event)) return { id: input.id, applied: false };
  const line = state.lines.get(input.id);
  if (!line) return fail("No encontré la operación de tarjeta.", 404);
  await validateLedgerLink(env, state.linksByMovement, line, input);
  return { id: line.id, applied: await appendCardLedgerEvent(env, requestId, [JSON.stringify(event)]) };
}

async function validateLedgerLink(env: Env, links: Map<string, string>, line: LedgerLine, input: LedgerLink) {
  const current = links.get(input.movementId);
  if (input.remove) {
    if (current !== line.id) return fail("El movimiento no está vinculado a esta operación.", 409);
  } else {
    if (current && current !== line.id) return fail("El movimiento ya está vinculado a otra operación.", 409);
    const movement = (await listTransactions(env)).find((item) => item.id === input.movementId);
    if (!movement || !isMatchingMovement(line, movement)) return fail("El movimiento tiene que coincidir en importe, moneda y tipo.");
  }
}

export async function confirmCardPayment(env: Env, input: { requestId: string; id: string; currency: string; amount: number; date: string }) {
  const state = await ledgerState(env, true);
  const id = state.latestLegacy.get(input.id) ?? input.id;
  const statement = state.statements.get(id);
  if (!statement) return fail("No encontré ese resumen.", 404);
  if (input.date > localDate()) return fail("La fecha debe corresponder a un pago que ya ocurrió.");
  const event: Event = { type: "payment", id, currency: input.currency, amount: input.amount, date: input.date };
  if (!selectExisting(state, input.requestId, event)) {
    if (!statement.balances.some((row) => row.currency === input.currency)) return fail("El resumen no tiene saldo en esa moneda.");
    await appendCardLedgerEvent(env, input.requestId, [JSON.stringify(event)]);
  }
  return { ok: true, id };
}

export const cardPaymentInput = z.object({
  requestId: cardRequestId, id: cardRef, currency: cardCurrency.default("ARS"), amount: positive, date: z.iso.date()
});

function csvRows(text: string, separator: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [], cell = "", quoted = false;
  for (let index = 0; index < text.length; index++) {
    const char = text[index];
    if (char === '"') {
      if (quoted && text[index + 1] === '"') { cell += '"'; index++; }
      else if (quoted || !cell) quoted = !quoted;
      else cell += char;
    } else if (!quoted && char === separator) {
      row.push(cell.trim());
      cell = "";
    } else if (!quoted && (char === "\n" || char === "\r")) {
      if (char === "\r" && text[index + 1] === "\n") index++;
      row.push(cell.trim());
      if (row.some(Boolean)) rows.push(row);
      row = [];
      cell = "";
    } else cell += char;
  }
  if (quoted) return fail("El CSV contiene un campo entre comillas sin cerrar.");
  row.push(cell.trim());
  if (row.some(Boolean)) rows.push(row);
  return rows;
}

function parsedDate(value: string, year = ""): string | undefined {
  if (z.iso.date().safeParse(value).success) return value;
  const match = value.match(/^(\d{1,2})[./-](\d{1,2})(?:[./-](\d{2}|\d{4}))?$/);
  if (!match) return undefined;
  const currentYear = match[3]?.length === 2 ? "20" + match[3] : match[3] || year;
  const date = [currentYear, match[2].padStart(2, "0"), match[1].padStart(2, "0")].join("-");
  return z.iso.date().safeParse(date).success ? date : undefined;
}

function localizedAmount(value: string) {
  const clean = value.replace(/\s|ARS|USD|U\$S|\$/gi, "").replace(/^\((.+)\)$/, "-$1");
  const decimal = Math.max(clean.lastIndexOf(","), clean.lastIndexOf("."));
  if (!/^-?\d[\d.,]*$/.test(clean)) return Number.NaN;
  return Number(decimal >= 0 && clean.length - decimal < 4 ?
    clean.slice(0, decimal).replace(/[.,]/g, "") + "." + clean.slice(decimal + 1) : clean.replace(/[.,]/g, ""));
}

const kindAliases: Record<string, InputLine["kind"]> = {
  consumo: "purchase", compra: "purchase", devolucion: "refund", pago: "payment", transferencia: "transfer",
  saldo: "balance", interes: "interest", intereses: "interest", prestamo: "loan", refinanciacion: "refinancing",
  recurrente: "recurring", comision: "fee", impuesto: "fee"
};

function inferCardKind(text: string): InputLine["kind"] {
  const clean = normalize(text);
  if (/^(?:su )?pago\b|^abono\b/.test(clean)) return "payment";
  if (/^saldo (?:anterior|previo)\b/.test(clean)) return "balance";
  if (/\b(?:devolucion|reintegro|anulacion|bonificacion)\b/.test(clean)) return "refund";
  if (/\b(?:interes|intereses)\b/.test(clean)) return "interest";
  if (/\b(?:plan v|refinanciacion|refinanciado)\b/.test(clean)) return "refinancing";
  if (/\bprestamo\b/.test(clean)) return "loan";
  if (/\b(?:iva|impuesto|sellado|comision)\b/.test(clean)) return "fee";
  if (/\btransferencia\b/.test(clean)) return "transfer";
  return "purchase";
}

function readCardCsv(text: string): { fields: StatementFields; entries: InputLine[]; warnings: string[] } {
  const headerLine = text.replace(/^\uFEFF/, "").split(/\r?\n/, 1)[0];
  const separator = headerLine.includes("\t") ? "\t" : headerLine.includes(";") ? ";" : ",";
  const [headers = [], ...rows] = csvRows(text, separator);
  const names = headers.map(normalize);
  const indexOf = (...options: string[]) => names.findIndex((key) => options.includes(key));
  const commerce = indexOf("comercio", "merchant", "descripcion", "description", "concepto");
  const money = indexOf("importe", "amount", "monto", "importe cuota");
  if (commerce < 0 || money < 0) return fail("El CSV debe incluir las columnas comercio e importe.");
  if (!rows.length || rows.length > 700) return fail("El CSV debe tener entre 1 y 700 operaciones.");
  const dateCol = indexOf("fecha", "date", "fecha compra");
  const currencyCol = indexOf("moneda", "currency");
  const titleCol = indexOf("titulo", "title", "producto");
  const referenceCol = indexOf("referencia", "reference", "id");
  const planCol = indexOf("compra id", "plan reference", "plan id", "planreference");
  const numberCol = indexOf("cuota", "number", "cuota actual");
  const totalCol = indexOf("cuotas", "total cuotas", "installment total", "total");
  const kindCol = indexOf("tipo", "kind");
  const dueCol = indexOf("vencimiento", "due date");
  const closeCol = indexOf("cierre", "closing date");
  const bankCol = indexOf("total resumen", "total a pagar", "statement total");
  const minCol = indexOf("pago minimo", "minimum payment");
  const balances = new Map<string, BankBalance>();
  let dueDate: string | undefined, closingDate: string | undefined;
  const entries: InputLine[] = [];
  for (const [index, row] of rows.entries()) {
    const currency = (row[currencyCol] || "ARS").toUpperCase();
    const due = parsedDate(row[dueCol] || ""), close = parsedDate(row[closeCol] || "");
    if ((row[dueCol] && !due) || (row[closeCol] && !close)) return fail("Cierre o vencimiento inválido en fila " + (index + 2) + ".");
    if ((due && dueDate && due !== dueDate) || (close && closingDate && close !== closingDate)) return fail("Importá un período por archivo.");
    dueDate = due ?? dueDate;
    closingDate = close ?? closingDate;
    if (row[bankCol] || row[minCol]) {
      const prior = balances.get(currency);
      const total = row[bankCol] ? localizedAmount(row[bankCol]) : prior?.total ?? null;
      const minimum = row[minCol] ? localizedAmount(row[minCol]) : prior?.minimum;
      if ((prior?.total != null && total !== prior.total) || (prior?.minimum != null && minimum !== prior.minimum)) {
        return fail("El CSV declara totales distintos para una misma moneda.");
      }
      balances.set(currency, { currency, total, minimum });
    }
    if (!row[commerce] && !row[money] && (row[bankCol] || row[minCol])) continue;
    const date = parsedDate(row[dateCol] || "");
    if (row[dateCol] && !date) return fail("Fecha de operación inválida en fila " + (index + 2) + ".");
    const value = localizedAmount(row[money] || "");
    const encoded = normalize(row[kindCol] || "");
    const type = encoded ? kindAliases[encoded] ?? encoded : inferCardKind(row[commerce] || "");
    const quota = (row[numberCol] || "").match(/^(\d+)\s*\/\s*(\d+)$/);
    const line = cardLineInput.safeParse({ merchant: row[commerce], amount: value, currency,
      kind: type === "purchase" && !encoded && value < 0 ? "refund" : type,
      date, title: row[titleCol] || undefined, reference: row[referenceCol] || undefined,
      planReference: row[planCol] || undefined, number: quota ? +quota[1] : Number(row[numberCol] || 1),
      total: quota ? +quota[2] : Number(row[totalCol] || 1) });
    if (!line.success) return fail("Revisá la fila " + (index + 2) + " del CSV. " + line.error.issues[0].message);
    entries.push(line.data);
  }
  return { entries, fields: { dueDate, closingDate, balances: balances.size ? [...balances.values()] : undefined, partial: true }, warnings: [] };
}

async function readCardPdf(encoded: string, name: string, period: string): Promise<{ fields: StatementFields; entries: InputLine[]; warnings: string[] }> {
  let bytes: Uint8Array<ArrayBuffer>;
  try { bytes = Uint8Array.from(atob(encoded), (char) => char.charCodeAt(0)); }
  catch { return fail("El contenido PDF no se pudo leer."); }
  if (bytes.length > 4_000_000 || new TextDecoder().decode(bytes.slice(0, 5)) !== "%PDF-") {
    return fail("Seleccioná un archivo PDF de hasta 4 MB.");
  }
  let text = "";
  try { text = await extractPdfText(bytes.buffer); } catch { /* The user can still enter verified amounts. */ }
  const parsed = parseDetectedStatement(text, name);
  const warnings = ["Revisá el detalle contra el PDF. Algunos formatos de banco o documentos escaneados requieren un CSV o datos estructurados.", ...parsed.warnings];
  const balances: BankBalance[] = [];
  const ars = parsed.totalAmountARS ?? (parsed.totalAmount || null);
  if (ars || parsed.minimumPayment) balances.push({ currency: "ARS", total: ars || null, minimum: parsed.minimumPaymentARS || parsed.minimumPayment || null });
  if (parsed.totalAmountUSD || parsed.minimumPaymentUSD) balances.push({ currency: "USD", total: parsed.totalAmountUSD || null, minimum: parsed.minimumPaymentUSD || null });
  const quotaEntries = parsed.installmentsDetail.map((item) => ({
    merchant: item.merchant.slice(0, 160), date: parsedDate(item.purchaseDate || "", period.slice(0, 4)),
    number: item.installmentNumber, total: item.installmentTotal, amount: item.amount, currency: item.currency ?? "ARS", kind: "purchase"
  }));
  const known = new Set(quotaEntries.map((entry) => normalize(entry.merchant) + "|" + entry.amount));
  const entries: InputLine[] = [];
  for (const row of text.split(/\r?\n/)) {
    const match = row.trim().match(/^(?<day>\d{1,2}[./-]\d{1,2}(?:[./-]\d{2,4})?)\s+(?<name>.+?)\s+(?:(?<currency>ARS|USD|U\$S)\s*)?\$?\s*(?<value>-?\d[\d.,]*[.,]\d{2}-?)$/i);
    if (!match?.groups) continue;
    const { day, name, currency, value } = match.groups;
    const date = parsedDate(day, period.slice(0, 4));
    const valueNumber = value.endsWith("-") ? -localizedAmount(value.slice(0, -1)) : localizedAmount(value);
    const quota = name.match(/(?:^|\s)(?:C\.?\s*)?(\d{1,3})\/(\d{1,3})$/);
    const merchant = (quota ? name.slice(0, quota.index).trim() : name).slice(0, 160);
    if (!date || /^(?:vencimiento|cierre|total|pago minimo)\b/.test(normalize(merchant)) ||
      (quota && known.has(normalize(merchant) + "|" + valueNumber))) continue;
    const inferred = inferCardKind(merchant);
    const line = cardLineInput.safeParse({ merchant, date, amount: valueNumber,
      kind: inferred === "purchase" && valueNumber < 0 ? "refund" : inferred,
      currency: /USD|U\$S/i.test(currency || "") ? "USD" : "ARS", number: quota ? +quota[1] : 1, total: quota ? +quota[2] : 1 });
    if (line.success) entries.push(line.data);
  }
  for (const entry of quotaEntries) {
    const line = cardLineInput.safeParse(entry);
    if (line.success) entries.push(line.data);
  }
  if (entries.length > 700) return fail("El PDF supera las 700 operaciones. Importá el resumen en lotes CSV.");
  if (parsed.dueDate && !parsed.dueDate.startsWith(period + "-")) warnings.push("El vencimiento detectado no coincide con el mes elegido.");
  return { entries, warnings, fields: {
    partial: true, dueDate: parsed.dueDate.startsWith(period + "-") ? parsed.dueDate : undefined,
    closingDate: parsed.closingDate || undefined, balances: balances.length ? balances : undefined
  } };
}

type Breakdown = { home: number; company: number; pending: number; companies: Record<string, number> };
const emptyBreakdown = (): Breakdown => ({ home: 0, company: 0, pending: 0, companies: Object.create(null) });

function breakdownFor(line: InputLine): Breakdown {
  const breakdown = emptyBreakdown();
  if (!countsAsCharge(line)) return breakdown;
  const cents = Math.round(bankAmount(line) * 100);
  const rows = line.allocations || [{ role: "pending" as const, percent: 100 }];
  let allocated = 0, percent = 0;
  rows.forEach((row, index) => {
    percent += row.percent;
    const cumulative = index === rows.length - 1 ? cents : Math.sign(cents) * Math.round(Math.abs(cents) * percent / 100);
    const value = (cumulative - allocated) / 100;
    allocated = cumulative;
    if (row.role === "home") breakdown.home = round(breakdown.home + value);
    else if (row.role === "pending") breakdown.pending = round(breakdown.pending + value);
    else {
      const name = row.role === "guias" ? "Guías Locales" : row.company!;
      breakdown.company = round(breakdown.company + value);
      breakdown.companies[name] = round((breakdown.companies[name] ?? 0) + value);
    }
  });
  return breakdown;
}

function byCurrency(lines: Array<{ currency: string; breakdown: Breakdown }>) {
  const totals = new Map<string, Breakdown>();
  for (const { currency, breakdown } of lines) {
    const target = totals.get(currency) ?? emptyBreakdown();
    target.home = round(target.home + breakdown.home);
    target.company = round(target.company + breakdown.company);
    target.pending = round(target.pending + breakdown.pending);
    for (const [name, value] of Object.entries(breakdown.companies)) {
      target.companies[name] = round((target.companies[name] ?? 0) + value);
    }
    totals.set(currency, target);
  }
  return Object.fromEntries(totals);
}

function linePlanKey(line: LedgerLine): string {
  const origin = nextCardMonth(line.period, 1 - line.number);
  return JSON.stringify(line.planReference ? [line.cardId, line.currency, line.planReference] :
    [line.cardId, line.currency, normalize(line.merchant), line.date ?? "", origin, line.total, line.date ? 0 : line.amount]);
}

function groupByPeriod<T extends { period: string }>(rows: T[]): Map<string, T[]> {
  const byPeriod = new Map<string, T[]>();
  for (const row of rows) {
    const group = byPeriod.get(row.period) ?? [];
    group.push(row);
    byPeriod.set(row.period, group);
  }
  return byPeriod;
}

function statementPayments(state: Awaited<ReturnType<typeof ledgerState>>, statement: Statement) {
  const paid = state.payments.get(statement.id);
  return statement.balances.map((row) => {
    const confirmed = round((paid?.get(row.currency) ?? 0) + (row.currency === "ARS" ? statement.legacyPaid ?? 0 : 0));
    const paidInFull = !!(row.currency === "ARS" && statement.legacyPaidInFull) ||
      (row.total !== null && row.total > 0 && confirmed >= row.total);
    return { ...row, confirmed, paidInFull, remaining: row.total === null ? null : paidInFull ? 0 : Math.max(0, round(row.total - confirmed)) };
  });
}

export async function validateMovementPayment(env: Env, rawMethod: unknown, rawCard: unknown): Promise<Partial<MovementPayment>> {
  if (rawMethod === undefined && rawCard === undefined) return {};
  if (typeof rawMethod !== "string" || (rawCard !== undefined && typeof rawCard !== "string")) return fail("Ingresá un medio de pago válido.");
  const paymentMethod = rawMethod.trim();
  const paymentCardId = String(rawCard ?? "").trim();
  if (paymentMethod && !isPaymentMethod(paymentMethod)) return fail("Ingresá un medio de pago válido.");
  if (paymentCardId) {
    if (!isCardPaymentMethod(paymentMethod)) return fail("Elegí un medio de pago con tarjeta para vincularla.");
    const card = await getCard(env, parseCardInput(cardRef,paymentCardId));
    if (!card) return fail("No encontré esa tarjeta.", 404);
    if (card.cardType && paymentMethod !== `${card.cardType}_card`) return fail("El tipo de tarjeta no coincide con el medio de pago elegido.");
  }
  return { paymentMethod: isPaymentMethod(paymentMethod) ? paymentMethod : "", paymentCardId };
}

export async function getCardBankPeriods(env: Env, period: string) {
  const [state, storedCards] = await Promise.all([ledgerState(env), listCards(env)]);
  const cards = new Map(storedCards.map((card) => [card.cardId, card]));
  const periods = [...state.statements.values()].filter((row) => row.period === period).map((row) => {
    const card = cards.get(row.cardId);
    return { ...row, label: [card?.issuer || card?.bank || card?.brand || "Tarjeta", card?.last4 ? "•••• " + card.last4 : ""].filter(Boolean).join(" "),
      balances: statementPayments(state, row) };
  });
  const movementPayments = Object.create(null) as Record<string, { cardId: string; summary: "paid" | "partial" | "pending" | "unknown" }>;
  for (const [movementId, lineId] of state.linksByMovement) {
    const line = state.lines.get(lineId);
    if (!line || !countsAsCharge(line)) continue;
    const statement = state.statements.get(periodKey(line.cardId,line.period));
    const balance = statement && statementPayments(state,statement).find((row) => row.currency === line.currency);
    movementPayments[movementId] = { cardId:line.cardId, summary:balance?.paidInFull ? "paid"
      : balance && balance.confirmed > 0 ? "partial" : balance?.remaining && balance.remaining > 0 ? "pending" : "unknown" };
  }
  return { periods, movementPayments, paymentCards:storedCards.map(({cardId,issuer,brand,bank,last4,cardType,active}) =>
    ({cardId, label:[issuer || bank || brand || "Tarjeta",last4 ? "•••• " + last4 : ""].filter(Boolean).join(" "),cardType,active})) };
}

export async function getLedgerDashboard(env: Env, period?: string) {
  const yearMonth = period ?? localDate().slice(0, 7);
  const [dashboard, bank] = await Promise.all([getCardsDashboard(env, yearMonth), getCardBankPeriods(env, yearMonth).catch((error) => {
    console.error("[card-ledger] dashboard", error instanceof AppError ? error.step : "unexpected");
    return null;
  })]);
  if (bank === null) return dashboard;
  const statementPayments: CardStatementPaymentDashboardItem[] = bank.periods.flatMap((statement) => {
    const ars = statement.balances.find((row) => row.currency === "ARS");
    if (!ars || ars.total == null) return [];
    return [{ summaryId: statement.id, cardId: statement.cardId, cardLabel: statement.label,
      issuer: statement.label, bank: "", holder: "", last4: "", closingDate: statement.closingDate,
      dueDate: statement.dueDate, totalAmount: ars.total, minimumPayment: ars.minimum ?? 0,
      paidAmount: ars.confirmed, remainingAmount: ars.remaining ?? 0,
      status: ars.paidInFull ? "PAID" : ars.confirmed ? "PARTIAL" : "PENDING" }];
  });
  return { ...dashboard, statementPayments, movementPayments:bank.movementPayments, paymentCards:bank.paymentCards,
    statementsTotalForMonth: round(statementPayments.reduce((sum, row) => sum + row.totalAmount, 0)),
    statementsPaidForMonth: round(statementPayments.reduce((sum, row) => sum + row.paidAmount, 0)),
    statementsRemainingForMonth: round(statementPayments.reduce((sum, row) => sum + row.remainingAmount, 0)) };
}

export async function getCardWorkspace(env: Env, options: { cardIds?: string[]; anchor?: string } = {}) {
  const [state, cards] = await Promise.all([ledgerState(env), listCards(env)]);
  const chosen = options.cardIds ? new Set(options.cardIds) : null;
  const include = (cardId: string) => !chosen || chosen.has(cardId);
  const today = localDate();
  const current = today.slice(0, 7);
  const anchor = options.anchor ?? current;
  if (Math.abs(+anchor.slice(0, 4) - +current.slice(0, 4)) > 40) return fail("Elegí un período dentro de los últimos o próximos 40 años.");
  const cardById = new Map(cards.map((card) => [card.cardId, card]));
  const allLines = [...state.lines.values()].filter((line) => include(line.cardId));
  const statementRows = [...state.statements.values()].filter((statement) => include(statement.cardId));
  const payments = new Map(statementRows.map((statement) => [statement.id, statementPayments(state, statement)]));
  const linkedByLine = new Map([...state.linksByMovement].map(([id, line]) => [line, id]));
  const lines = allLines.map((line) => {
    const key = periodKey(line.cardId, line.period);
    const confirmed = payments.get(key)?.find((row) => row.currency === line.currency)?.paidInFull;
    const payment: z.output<typeof paymentState> = line.payment === "paid" || (!line.payment && confirmed) ? "paid" : line.payment || "unconfirmed";
    return { ...line, payment, amount: bankAmount(line), breakdown: breakdownFor(line), movementId: linkedByLine.get(line.id),
      dueDate: state.statements.get(key)?.dueDate || dateForMonth(line.period, cardById.get(line.cardId)?.dueDay || 0) };
  });
  const plans = new Map<string, typeof lines>();
  const occurrences = new Map<string, number>();
  for (const line of lines.filter((item) => item.total > 1 && countsAsCharge(item)).sort((a, b) => a.id.localeCompare(b.id))) {
    const key = linePlanKey(line);
    const distinct = key + "|" + line.number;
    const ordinal = (occurrences.get(distinct) ?? 0) + 1;
    occurrences.set(distinct, ordinal);
    const id = key + "|" + ordinal;
    const prior = plans.get(id) ?? [];
    prior.push(line);
    plans.set(id, prior);
  }
  const projected: Array<(typeof lines)[number] & { estimated: true }> = [];
  const purchases = await Promise.all([...plans].map(async ([key, recorded]) => {
    recorded.sort((a, b) => a.number - b.number || a.period.localeCompare(b.period));
    let previousAllocation: Allocation[] | undefined;
    for (const line of recorded) {
      if (line.allocations) previousAllocation = line.allocations;
      else if (previousAllocation) {
        line.allocations = previousAllocation;
        line.breakdown = breakdownFor(line);
      }
    }
    const latest = recorded[recorded.length - 1];
    const planId = await digest(key);
    const lastPeriod = nextCardMonth(latest.period, latest.total - latest.number);
    const day = cardById.get(latest.cardId)?.dueDay || Number(latest.dueDate.slice(-2));
    const lastDueDate = latest.period === lastPeriod ? latest.dueDate : dateForMonth(lastPeriod, day);
    const newestClassification = [...recorded].reverse().find((line) => line.allocations)?.allocations;
    const recurringBase = { ...latest, allocations: newestClassification, breakdown: breakdownFor({ ...latest, allocations: newestClassification }) };
    const estimates: typeof projected = [];
    for (let number = latest.number + 1; number <= latest.total; number++) {
      const period = nextCardMonth(latest.period, number - latest.number);
      estimates.push({ ...recurringBase, period, id: planId + "-" + number, number, estimated: true, movementId: undefined,
        payment: "unconfirmed", dueDate: dateForMonth(period, day) });
    }
    projected.push(...estimates);
    const unpaid = recorded.filter((line) => line.payment !== "paid");
    const futureCount = estimates.length;
    return { id: planId, entryId: latest.id, cardId: latest.cardId, merchant: latest.merchant, title: latest.title,
      date: latest.date, amount: latest.amount, currency: latest.currency, kind: latest.kind,
      number: latest.number, total: latest.total, remaining: unpaid.length + futureCount, futureCount,
      pending: round(unpaid.reduce((sum, line) => sum + line.amount, futureCount * latest.amount)),
      firstPeriod: nextCardMonth(latest.period, 1 - latest.number), lastPeriod, lastDueDate,
      estimated: futureCount > 0 || !state.statements.get(periodKey(latest.cardId, latest.period))?.dueDate,
      breakdown: recurringBase.breakdown, breakdownPending: byCurrency([...unpaid, ...estimates])[latest.currency] || emptyBreakdown(),
      payment: latest.payment, allocations: newestClassification };
  }));
  purchases.sort((a,b) => a.lastDueDate.localeCompare(b.lastDueDate) || a.id.localeCompare(b.id));
  const scheduled = [...lines.filter((line) => line.total > 1 && countsAsCharge(line)), ...projected];
  const keepHistory = nextCardMonth(current, -480);
  const historyStart = [nextCardMonth(anchor, -5), ...statementRows.map((row) => row.period), ...lines.map((row) => row.period)]
    .filter((period) => period >= keepHistory).sort()[0] ?? anchor;
  const forecastEnd = [nextCardMonth(current, 11), anchor, ...statementRows.map((row) => row.period), ...purchases.map((item) => item.lastPeriod)].sort().at(-1)!;
  const chartRows = groupByPeriod(scheduled);
  const byPeriod = groupByPeriod(lines);
  const statementsByPeriod = groupByPeriod(statementRows);
  const endingByPeriod = groupByPeriod(purchases.filter((row) => row.remaining > 0 && row.kind === "purchase").map((row) => ({ ...row, period: row.lastPeriod })));
  const months = [];
  for (let period = historyStart; period <= forecastEnd; period = nextCardMonth(period, 1)) {
    const rows = chartRows.get(period) ?? [];
    const contracted = rows.filter((row) => row.kind === "purchase");
    const ending = endingByPeriod.get(period) ?? [];
    const booked = byPeriod.get(period) ?? [];
    const bank = (statementsByPeriod.get(period) ?? []).map((row) => {
      const bankLines = booked.filter((line) => line.cardId === row.cardId);
      const balances = payments.get(row.id)!.map((balance) => {
        const currencyLines = bankLines.filter((line) => line.currency === balance.currency && line.kind !== "transfer");
        const types = new Set(currencyLines.map((line) => line.kind));
        const identified = round(currencyLines.reduce((total, line) => total + line.amount, 0) +
          (types.has("balance") ? 0 : balance.previousBalance ?? 0) +
          (types.has("interest") ? 0 : balance.interest ?? 0) +
          (types.has("fee") ? 0 : balance.taxes ?? 0));
        return { ...balance, difference: balance.total === null ? null : round(balance.total - identified) };
      });
      return { ...row, balances, closed: row.status === "closed" || (row.status !== "open" && !!row.closingDate && row.closingDate <= today),
        partial: row.partial || balances.some((row) => row.difference === null || row.difference !== 0),
        breakdown: byCurrency(bankLines) };
    });
    const otherCommitments = [...booked, ...rows.filter((line) => "estimated" in line)]
      .filter((line) => ["interest", "loan", "refinancing", "recurring", "fee"].includes(line.kind));
    months.push({ period, statements: bank, contracted: byCurrency(contracted), unpaid: byCurrency(contracted.filter((line) => line.payment !== "paid")),
      otherCommitments: byCurrency(otherCommitments),
      breakdown: byCurrency(booked), ending: ending.map((row) => row.id), released: byCurrency(ending),
      projected: rows.filter((line) => "estimated" in line), lines: booked });
  }
  const active = purchases.filter((purchase) => purchase.remaining > 0 && purchase.kind === "purchase");
  const pending = byCurrency(scheduled.filter((line) => line.kind === "purchase" && line.payment !== "paid"));
  return { current, cards, months, purchases, pending, lastInstallment: active.map((row) => row.lastDueDate).sort().at(-1) || "",
    unconfirmedPast: active.some((row) => row.lastPeriod < current) };
}
