import { z } from "zod";
import {
  comparableMercadoPagoKey, mercadoPagoOutgoingId, parseMercadoPagoAccountStatement, reviewMercadoPagoOutgoing, syncMercadoPagoWithdrawals
} from "./mercado-pago";
import { isPaymentAccountId, paymentAccounts, type PaymentAccountId } from "./payment-accounts";
import {
  importMercadoPagoInbox, listMercadoPagoTransfers, listTransactions, readMercadoPagoInbox, writeMercadoPagoDecisions,
  type MercadoPagoInboxRecord, type MercadoPagoTransfer
} from "./sheets";
import { AppError, type CreateTransactionInput, type Env } from "./types";

const mpId = z.string().regex(/^mp-[a-f0-9]{64}$/);
export const mercadoPagoClassification = z.enum(["hogar", "aparte", "descartar", "transferencia_interna"]);
const internalDestination = z.discriminatedUnion("tipo", [
  z.strictObject({ tipo: z.literal("efectivo") }),
  z.strictObject({ tipo: z.literal("cuenta_propia"), cuenta: z.string().trim().min(1).max(120) })
]);
const decisionFields = {
  clasificacion: mercadoPagoClassification,
  concepto: z.string().trim().min(1).max(160).optional(),
  categoria: z.string().trim().min(1).max(70).optional(),
  registrarComo: z.enum(["gasto", "transferencia"]).optional(),
  destinoInterno: internalDestination.optional()
};
export const mercadoPagoInboxSelection = z.array(z.object({
  id: mpId,
  ...decisionFields,
  confirmarDistinto: z.boolean().optional()
}).refine(row => row.clasificacion === "transferencia_interna"
  ? Boolean(row.destinoInterno) && row.registrarComo !== "gasto" && !row.categoria
  : !row.destinoInterno,
  { message: "Indicá un destino interno sin categoría de gasto, solo para transferencia interna." })).min(1).max(50);

const savedDecision = z.object(decisionFields);
const reportText = z.string().min(1).max(200);
const optionalText = reportText.optional();
const reportDetail = z.object({
  detail: optionalText, reference: optionalText, channel: optionalText,
  withdrawal: z.object({
    reportId: z.string().min(1).max(128), destination: optionalText, bank: optionalText, lastFour: z.string().regex(/^\d{4}$/).optional(),
    reason: optionalText, activityUrl: z.url().max(500).optional()
  }).optional()
});
const statementDetail = z.object({ description: reportText, kind: z.enum(["payment", "transfer"]) });
const savedOperation = z.object({
  financialId: mpId,
  sourceId: z.string().min(1),
  kind: z.enum(["payment", "transfer"]),
  detail: z.string().max(200).optional(),
  fileName: z.string().min(1),
  report: reportDetail.optional(),
  statement: statementDetail.optional()
});
const receiptDetail = z.object({
  destinatario: z.string().trim().min(1).max(160),
  concepto: z.string().trim().min(1).max(160).optional(),
  tipo: z.enum(["pago", "transferencia"]).optional()
});
export const mercadoPagoReceipts = z.array(receiptDetail.extend({
  cuentaId: z.enum(paymentAccounts.map(({ id }) => id)),
  operacionId: z.string().trim().regex(/^[a-z0-9_-]{1,100}$/i),
  monto: z.number().finite().min(0.01).max(1e12)
})).min(1).max(50);
const argentinaDate = new Intl.DateTimeFormat("en-CA", {
  timeZone: "America/Argentina/Buenos_Aires", year: "numeric", month: "2-digit", day: "2-digit"
});
const lookbackDays = 7;

function storedPayload<T>(text: string, schema: z.ZodType<T>): T {
  try {
    return schema.parse(JSON.parse(text));
  } catch {
    throw new AppError("parse", "Hay un registro de Mercado Pago que no se pudo leer.");
  }
}

async function inboxEventId(event: string, key: string) {
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(`finanzas-hogar:mp-inbox:${event}:${key}`));
  return "mp-" + Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, "0")).join("");
}

function operationKey(sourceId: string, amount: number) {
  return JSON.stringify([sourceId, Math.round(amount * 100)]);
}

async function inboxDetailEvent(
  operation: Pick<MercadoPagoInboxRecord, "id" | "paymentAccountId" | "date" | "title" | "amount">,
  eventType: "report-detail" | "receipt-detail" | "statement-detail",
  detail: z.infer<typeof reportDetail> | z.infer<typeof receiptDetail> | z.infer<typeof statementDetail>
): Promise<MercadoPagoInboxRecord> {
  const payload = JSON.stringify(detail);
  return {
    id: await inboxEventId(eventType, JSON.stringify([operation.id, detail])), eventType,
    operationId: operation.id, paymentAccountId: operation.paymentAccountId,
    date: operation.date, amount: operation.amount, title: operation.title, payload
  };
}

function comparableReportDetail(detail: z.infer<typeof reportDetail> | undefined) {
  if (!detail?.withdrawal) return JSON.stringify(detail);
  const { reportId: _reportId, ...withdrawal } = detail.withdrawal;
  return JSON.stringify({ ...detail, withdrawal });
}

export async function syncMercadoPagoInbox(env: Env, accountId?: PaymentAccountId, at = new Date()) {
  const from = argentinaDate.format(new Date(at.getTime() - (lookbackDays - 1) * 86_400_000));
  const accounts = paymentAccounts.filter(({ id }) => !accountId || id === accountId);
  const stagedRows = await inboxState(env);
  const results = await Promise.all(accounts.map(async ({ id, holder }) => {
    try {
      const review = await reviewMercadoPagoOutgoing(env, id, undefined, lookbackDays);
      const withdrawals = review.connected ? await syncMercadoPagoWithdrawals(env, id, from, at).catch((error) => ({
        rows: [], unreadable: 0, pending: false,
        requestError: error instanceof AppError ? error.message : "No se pudo consultar el reporte de Retiros."
      })) : { rows: [], unreadable: 0, pending: false, requestError: undefined };
      const withdrawalsByKey = new Map(withdrawals.rows.slice().reverse().map(({ sourceId, amount, ...detail }) =>
        [operationKey(sourceId, amount), detail]));
      const staged = new Map(stagedRows.filter((row) => row.paymentAccountId === id).map((row) =>
        [operationKey(row.sourceId, row.amount), row]));
      const stagedSourceIds = new Set(stagedRows.filter((row) => row.paymentAccountId === id).map((row) => row.sourceId));
      const recent = new Map<string, (typeof review.rows)[number]>();
      for (const row of review.rows) {
        if (row.date < from) continue;
        const key = operationKey(row.sourceId, row.amount);
        const previous = recent.get(key);
        if (!previous || row.imported || (!previous.imported && row.kind === "transfer" && previous.kind !== "transfer")) {
          recent.set(key, row);
        }
      }
      const pending = await Promise.all([...recent].filter(([key, row]) => !row.imported &&
        (staged.has(key) || !stagedSourceIds.has(row.sourceId))).map(async ([key, row]) => {
        const existing = staged.get(key);
        const previousReport = existing?.report;
        const latestWithdrawal = withdrawalsByKey.get(key);
        const detail = reportDetail.parse({
          detail: row.detail ?? previousReport?.detail ?? existing?.detail,
          reference: row.reference ?? previousReport?.reference,
          channel: row.channel ?? previousReport?.channel,
          withdrawal: latestWithdrawal ?? previousReport?.withdrawal
        });
        const hasDetail = Boolean(detail.detail || detail.reference || detail.channel || detail.withdrawal);
        const operation: MercadoPagoInboxRecord = {
          id: existing?.id ?? await inboxEventId("operation", JSON.stringify([id, key])), eventType: "operation",
          paymentAccountId: id, operationId: row.id, date: row.date, amount: row.amount, title: row.title,
          payload: JSON.stringify({
            financialId: row.id, sourceId: row.sourceId, kind: row.kind, detail: row.detail, fileName: row.fileName,
            report: hasDetail ? detail : undefined
          })
        };
        return {
          operation: existing ? undefined : operation,
          detail: existing && hasDetail && comparableReportDetail(previousReport) !== comparableReportDetail(detail)
            ? await inboxDetailEvent(operation, "report-detail", detail) : undefined
        };
      }));
      let nuevas = 0;
      let detallesNuevos = 0;
      for (let index = 0; index < pending.length; index += 50) {
        const batch = pending.slice(index, index + 50);
        nuevas += (await importMercadoPagoInbox(env, batch.flatMap(({ operation }) => operation ? [operation] : []))).imported;
        detallesNuevos += (await importMercadoPagoInbox(env, batch.flatMap(({ detail }) => detail ? [detail] : []))).imported;
      }
      return {
        cuentaId: id, titular: holder, conectada: review.connected, nuevas, detallesNuevos, desde: from,
        reportes: review.reports.length, reportesNoLeidos: review.unreadableReports,
        retiros: { enPreparacion: withdrawals.pending, reportesNoLeidos: withdrawals.unreadable, error: withdrawals.requestError }
      };
    } catch (error) {
      return {
        cuentaId: id, titular: holder,
        error: error instanceof AppError ? error.message : "No se pudo sincronizar esta cuenta de Mercado Pago."
      };
    }
  }));
  return { cuentas: results };
}

async function inboxState(env: Env) {
  const rows = await readMercadoPagoInbox(env);
  const decisions = new Map(rows.filter((row) => row.eventType === "decision")
    .map((row) => [row.operationId, storedPayload(row.payload, savedDecision)]));
  const reports = new Map<string, z.infer<typeof reportDetail>>();
  const receipts = new Map<string, z.infer<typeof receiptDetail>>();
  const statements = new Map<string, z.infer<typeof statementDetail>>();
  for (const row of rows) {
    if (row.eventType === "report-detail") {
      const detail = storedPayload(row.payload, reportDetail);
      reports.set(row.operationId, { ...reports.get(row.operationId), ...detail });
    } else if (row.eventType === "receipt-detail") {
      receipts.set(row.operationId, storedPayload(row.payload, receiptDetail));
    } else if (row.eventType === "statement-detail") {
      statements.set(row.operationId, storedPayload(row.payload, statementDetail));
    }
  }
  return rows.flatMap((row) => {
    if (row.eventType !== "operation" || !isPaymentAccountId(row.paymentAccountId)) return [];
    const amount = Number(row.amount);
    if (!row.id || !Number.isFinite(amount) || amount <= 0) return [];
    const operation = storedPayload(row.payload, savedOperation);
    const report = reports.get(row.id) ?? operation.report;
    const receipt = receipts.get(row.id);
    const statement = statements.get(row.id) ?? operation.statement;
    const kind = report?.withdrawal || receipt?.tipo === "transferencia" || statement?.kind === "transfer" ? "transfer" : operation.kind;
    return [{
      ...operation, detail: report?.detail ?? operation.detail, kind, report, receipt, statement,
      id: row.id, paymentAccountId: row.paymentAccountId, date: row.date,
      amount, title: row.title, decision: decisions.get(row.id)
    }];
  });
}

export async function importMercadoPagoAccountStatement(env: Env, accountId: PaymentAccountId, csv: string) {
  const { rows, otrosEgresos } = parseMercadoPagoAccountStatement(csv);
  const [inbox, movements, transfers] = await Promise.all([
    inboxState(env), listTransactions(env), listMercadoPagoTransfers(env)
  ]);
  const recordsById = new Map<string, typeof inbox>();
  for (const row of inbox) {
    const records = recordsById.get(row.sourceId) ?? [];
    records.push(row);
    recordsById.set(row.sourceId, records);
  }
  const counts = new Map<string, number>();
  for (const row of rows) counts.set(row.sourceId, (counts.get(row.sourceId) ?? 0) + 1);
  const posted = new Set([...movements, ...transfers].map(({ id }) => id));
  const pending: MercadoPagoInboxRecord[] = [];
  const details: MercadoPagoInboxRecord[] = [];
  const conflicts: string[] = [];
  let guardados = 0;
  let yaConDetalle = 0;
  for (const row of rows) {
    const existing = recordsById.get(row.sourceId) ?? [];
    const matches = existing.filter((item) => item.paymentAccountId === accountId &&
      operationKey(item.sourceId, item.amount) === operationKey(row.sourceId, row.amount));
    if (counts.get(row.sourceId) !== 1 || (existing.length && (matches.length !== 1 || existing.length !== 1))) {
      if (!conflicts.includes(row.sourceId)) conflicts.push(row.sourceId);
      continue;
    }
    const [known] = matches;
    const detail = statementDetail.parse({ description: row.description, kind: row.kind });
    if (known) {
      if (JSON.stringify(known.statement) === JSON.stringify(detail)) yaConDetalle++;
      else details.push(await inboxDetailEvent(known, "statement-detail", detail));
      continue;
    }
    const paymentId = await mercadoPagoOutgoingId(accountId, row.sourceId, "payment");
    const transferId = await mercadoPagoOutgoingId(accountId, row.sourceId, "transfer");
    if (posted.has(paymentId) || posted.has(transferId)) {
      guardados++;
      continue;
    }
    const financialId = row.kind === "transfer" ? transferId : paymentId;
    const id = await inboxEventId("operation", JSON.stringify([accountId, operationKey(row.sourceId, row.amount)]));
    pending.push({
      id, eventType: "operation", paymentAccountId: accountId, operationId: financialId,
      date: row.date, amount: row.amount, title: row.kind === "transfer" ? "Transferencia saliente" : "Pago Mercado Pago",
      payload: JSON.stringify({ financialId, sourceId: row.sourceId, kind: row.kind, fileName: "Resumen de cuenta", statement: detail })
    });
  }
  let nuevas = 0;
  let actualizadas = 0;
  for (let i = 0; i < pending.length; i += 50) nuevas += (await importMercadoPagoInbox(env, pending.slice(i, i + 50))).imported;
  for (let i = 0; i < details.length; i += 50) actualizadas += (await importMercadoPagoInbox(env, details.slice(i, i + 50))).imported;
  return { cuentaId: accountId, nuevas, actualizadas, yaConDetalle, guardados, otrosEgresos, conflictos: conflicts.slice(0, 50), totalConflictos: conflicts.length };
}

export async function saveMercadoPagoReceipts(env: Env, receipts: z.infer<typeof mercadoPagoReceipts>) {
  const inbox = await inboxState(env);
  const records: MercadoPagoInboxRecord[] = [];
  const unresolved: { cuentaId: PaymentAccountId; operacionId: string }[] = [];
  const seen = new Set<string>();
  for (const { cuentaId, operacionId, monto, ...detail } of receipts) {
    const matches = inbox.filter((row) => row.paymentAccountId === cuentaId && row.sourceId === operacionId &&
      Math.round(row.amount * 100) === Math.round(monto * 100));
    if (matches.length !== 1) {
      unresolved.push({ cuentaId, operacionId });
      continue;
    }
    const [operation] = matches;
    if (seen.has(operation.id)) throw new AppError("validate", "Enviá un solo comprobante por operación.", undefined, 400);
    seen.add(operation.id);
    records.push(await inboxDetailEvent(operation, "receipt-detail", detail));
  }
  const { imported, skipped } = await importMercadoPagoInbox(env, records);
  return { comprobantesVinculados: imported, yaVinculados: skipped, sinCoincidenciaUnica: unresolved };
}

export async function listMercadoPagoInbox(env: Env, accountId?: PaymentAccountId, state = "pendiente") {
  return (await inboxState(env))
    .filter((row) => (!accountId || row.paymentAccountId === accountId) &&
      (state === "todos" || state === (row.decision?.clasificacion ?? "pendiente")))
    .sort((a, b) => a.date.localeCompare(b.date) || a.id.localeCompare(b.id));
}

export function presentMercadoPagoInbox(row: Awaited<ReturnType<typeof listMercadoPagoInbox>>[number]) {
  return {
    id: row.id, cuentaId: row.paymentAccountId, titular: paymentAccounts.find((account) => account.id === row.paymentAccountId)?.holder,
    fecha: row.date, monto: row.amount, titulo: row.receipt?.destinatario ?? row.statement?.description ?? row.title,
    comprobante: row.receipt, detalleResumen: row.statement?.description, detalleReporte: row.detail,
    referencia: row.report?.reference, canal: row.report?.channel,
    titularDestinoEnmascarado: row.report?.withdrawal?.destination, bancoDestino: row.report?.withdrawal?.bank,
    ultimosCuatroDestino: row.report?.withdrawal?.lastFour, motivoRetiro: row.report?.withdrawal?.reason,
    enlaceActividad: row.report?.withdrawal?.activityUrl,
    tipo: row.kind === "transfer" ? "transferencia" : "pago",
    operacionId: row.sourceId, decision: row.decision
  };
}

export async function mercadoPagoPreviewWithInbox<T extends { sourceId: string; amount: number; detail?: string }>(env: Env, accountId: PaymentAccountId, preview: T[]) {
  const inbox = await listMercadoPagoInbox(env, accountId, "todos");
  const byKey = new Map<string, string | undefined>();
  for (const row of inbox) {
    const key = operationKey(row.sourceId, row.amount);
    if (byKey.has(key)) byKey.set(key, undefined);
    else byKey.set(key, row.receipt?.destinatario || row.statement?.description || row.detail);
  }
  return preview.map((row) => ({ ...row, detail: byKey.get(operationKey(row.sourceId, row.amount)) || row.detail }));
}

export async function classifyMercadoPagoInbox(env: Env, selection: z.infer<typeof mercadoPagoInboxSelection>) {
  if (new Set(selection.map(({ id }) => id)).size !== selection.length) {
    throw new AppError("validate", "Cada operación debe aparecer una sola vez.", undefined, 400);
  }

  for (let attempt = 0; attempt < 2; attempt += 1) {
    const [inbox, expenses] = await Promise.all([inboxState(env), listTransactions(env)]);
    const byId = new Map(inbox.map((row) => [row.id, row]));
    const existingExpenses = new Set(expenses.map(({ id }) => id));
    const decisions: MercadoPagoInboxRecord[] = [];
    const payments: (CreateTransactionInput & { id: string })[] = [];
    const transfers: Omit<MercadoPagoTransfer, "createdAt">[] = [];
    let yaClasificadas = 0;

    for (const { id, confirmarDistinto, ...choice } of selection) {
      const row = byId.get(id);
      if (!row) throw new AppError("validate", "No encontré una de las operaciones en la bandeja.", undefined, 404);
      const internal = choice.clasificacion === "transferencia_interna";
      if (internal && (row.kind !== "transfer" || !choice.destinoInterno)) {
        throw new AppError("validate", "Elegí una transferencia con destino a efectivo o a una cuenta propia confirmada.", undefined, 400);
      }
      if (internal && choice.destinoInterno?.tipo === "cuenta_propia" &&
          choice.destinoInterno.cuenta.toLowerCase() === row.paymentAccountId) {
        throw new AppError("validate", "La cuenta de destino debe ser distinta de la de origen.", undefined, 400);
      }
      if (internal && existingExpenses.has(row.financialId)) {
        throw new AppError("validate", "Esta operación ya figura como egreso. Revisá ese movimiento antes de clasificarla como interna.", undefined, 409);
      }
      if (row.kind === "payment" && choice.registrarComo === "transferencia") {
        throw new AppError("validate", "Este registro figura como pago. Elegí si corresponde a hogar, aparte o descartar.", undefined, 400);
      }
      const decision = savedDecision.parse({
        ...choice,
        registrarComo: internal ? "transferencia" : choice.clasificacion === "hogar"
          ? choice.registrarComo ?? (row.kind === "transfer" ? "transferencia" : "gasto")
          : undefined
      });
      if (row.decision) {
        if (JSON.stringify(row.decision) !== JSON.stringify(decision)) {
          throw new AppError("validate", "Una de las operaciones ya tiene otra clasificación.", undefined, 409);
        }
        yaClasificadas++;
        continue;
      }

      const destination = decision.destinoInterno;
      const internalTitle = destination?.tipo === "efectivo" ? "Retiro a efectivo"
        : destination ? `Transferencia a ${destination.cuenta}` : "";
      const title = decision.concepto || internalTitle || row.receipt?.concepto || row.receipt?.destinatario || row.statement?.description || row.detail || row.title;
      const isExpense = decision.clasificacion === "hogar" && decision.registrarComo === "gasto";
      if (isExpense && !existingExpenses.has(row.financialId)) {
        const key = comparableMercadoPagoKey({ date: row.date, amount: row.amount, type: "expense" });
        const similar = expenses.some((movement) => !movement.id.startsWith("mp-") &&
          (!movement.paymentAccountId || movement.paymentAccountId === row.paymentAccountId) &&
          comparableMercadoPagoKey(movement) === key);
        if (similar && !confirmarDistinto) {
          throw new AppError("validate", `Hay un egreso que podría coincidir con la operación ${row.sourceId}. Confirmá si es un gasto distinto.`, undefined, 409);
        }
        payments.push({
          id: row.financialId, type: "expense", amount: row.amount, date: row.date, dueDate: "",
          category: decision.categoria || "Otro gasto", title: title.slice(0, 60),
          description: `${title} · Mercado Pago · Operación ${row.sourceId}`,
          paymentMethod: "mercado_pago", paymentAccountId: row.paymentAccountId
        });
        existingExpenses.add(row.financialId);
      }
      if (internal || decision.clasificacion === "hogar" && decision.registrarComo === "transferencia") {
        transfers.push({
          id: row.financialId, paymentAccountId: row.paymentAccountId, sourceId: row.sourceId,
          date: row.date, amount: row.amount, title
        });
      }
      decisions.push({
        id: await inboxEventId("decision", row.id), eventType: "decision", operationId: row.id,
        paymentAccountId: row.paymentAccountId, date: row.date, amount: row.amount, title,
        payload: JSON.stringify(decision)
      });
    }
    try {
      const written = await writeMercadoPagoDecisions(env, decisions, payments, transfers);
      return { clasificadas: decisions.length, yaClasificadas, gastosRegistrados: written.expenses, transferenciasRegistradas: written.transfers };
    } catch (error) {
      if (attempt) throw error;
      // Re-read the same operation IDs after a concurrent write or a lost response.
    }
  }
  throw new AppError("sheet-write", "No se pudo clasificar la bandeja de Mercado Pago.");
}
