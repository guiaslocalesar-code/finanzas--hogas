import { z } from "zod";
import { comparableMercadoPagoKey, reviewMercadoPagoOutgoing } from "./mercado-pago";
import { isPaymentAccountId, paymentAccounts, type PaymentAccountId } from "./payment-accounts";
import {
  importMercadoPagoInbox, listTransactions, readMercadoPagoInbox, writeMercadoPagoDecisions,
  type MercadoPagoInboxRecord, type MercadoPagoTransfer
} from "./sheets";
import { AppError, type CreateTransactionInput, type Env } from "./types";

const mpId = z.string().regex(/^mp-[a-f0-9]{64}$/);
export const mercadoPagoClassification = z.enum(["hogar", "aparte", "descartar"]);
const decisionFields = {
  clasificacion: mercadoPagoClassification,
  concepto: z.string().trim().min(1).max(160).optional(),
  categoria: z.string().trim().min(1).max(70).optional(),
  registrarComo: z.enum(["gasto", "transferencia"]).optional()
};
export const mercadoPagoInboxSelection = z.array(z.object({
  id: mpId,
  ...decisionFields,
  confirmarDistinto: z.boolean().optional()
})).min(1).max(50);

const savedDecision = z.object(decisionFields);
const savedOperation = z.object({
  financialId: mpId,
  sourceId: z.string().min(1),
  kind: z.enum(["payment", "transfer"]),
  detail: z.string().max(200).optional(),
  fileName: z.string().min(1)
});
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

export async function syncMercadoPagoInbox(env: Env, accountId?: PaymentAccountId, at = new Date()) {
  const from = argentinaDate.format(new Date(at.getTime() - (lookbackDays - 1) * 86_400_000));
  const accounts = paymentAccounts.filter(({ id }) => !accountId || id === accountId);
  const results = await Promise.all(accounts.map(async ({ id, holder }) => {
    try {
      const review = await reviewMercadoPagoOutgoing(env, id, undefined, lookbackDays);
      const pending = await Promise.all(review.rows.filter((row) => row.date >= from && !row.imported).map(async (row) => ({
        id: await inboxEventId("operation", `${id}:${row.id}`), eventType: "operation" as const,
        paymentAccountId: id, operationId: row.id, date: row.date, amount: row.amount, title: row.title,
        payload: JSON.stringify({
          financialId: row.id, sourceId: row.sourceId, kind: row.kind, detail: row.detail, fileName: row.fileName
        })
      })));
      let nuevas = 0;
      for (let index = 0; index < pending.length; index += 100) {
        nuevas += (await importMercadoPagoInbox(env, pending.slice(index, index + 100))).imported;
      }
      return {
        cuentaId: id, titular: holder, conectada: review.connected, nuevas, desde: from,
        reportes: review.reports.length, reportesNoLeidos: review.unreadableReports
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
  return rows.flatMap((row) => {
    if (row.eventType !== "operation" || !isPaymentAccountId(row.paymentAccountId)) return [];
    const amount = Number(row.amount);
    if (!row.id || !Number.isFinite(amount) || amount <= 0) return [];
    return [{
      ...storedPayload(row.payload, savedOperation),
      id: row.id, paymentAccountId: row.paymentAccountId, date: row.date,
      amount, title: row.title, decision: decisions.get(row.id)
    }];
  });
}

export async function listMercadoPagoInbox(env: Env, accountId?: PaymentAccountId, state = "pendiente") {
  return (await inboxState(env))
    .filter((row) => (!accountId || row.paymentAccountId === accountId) &&
      (state === "todos" || state === (row.decision?.clasificacion ?? "pendiente")))
    .sort((a, b) => a.date.localeCompare(b.date) || a.id.localeCompare(b.id));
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
      if (row.kind === "payment" && choice.registrarComo === "transferencia") {
        throw new AppError("validate", "Este registro figura como pago. Elegí si corresponde a hogar, aparte o descartar.", undefined, 400);
      }
      const decision = savedDecision.parse({
        ...choice,
        registrarComo: choice.clasificacion === "hogar"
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

      const title = decision.concepto || row.detail || row.title;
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
      if (decision.clasificacion === "hogar" && decision.registrarComo === "transferencia") {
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
