import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import { getCardBankPeriods, confirmCardPayment } from "./card-ledger";
import { catalogKey } from "./categories";
import { listAccountsPayable } from "./finance-modules";
import { mercadoPagoWriteResult, payableWriter } from "./mercado-pago-writes";
import { argentinaDay } from "./notification-sources";
import { listTransactions, updateAgentTransactionAudited } from "./sheets";
import type { AccountPayableRecord, Env } from "./types";

const month = z.string().regex(/^\d{4}-(0[1-9]|1[0-2])$/);
const label = z.string().trim().min(1).max(160);
const id = z.string().trim().min(1).max(140);
const requestId = z.uuid().describe("Identificador estable. Usá el mismo UUID al reintentar.");
const amount = z.number().finite().min(0.01).max(1e12).refine(value => Math.abs(Math.round(value * 100) - value * 100) < 0.005);
const currency = z.enum(["ARS", "USD"]);
const owner = z.enum(["Hogar", "Leandro", "Johana", "Negocio"]);
const state = z.enum(["pendiente", "parcial", "pagado", "atrasado"]);
const source = z.enum(["cuenta", "tarjeta", "movimiento"]);
const safeWrite = { readOnlyHint: false, destructiveHint: false, idempotentHint: true, openWorldHint: false };

function output(value: Record<string, unknown>) {
  return { structuredContent: value, content: [{ type: "text" as const, text: JSON.stringify(value) }] };
}
function showPayable(item: AccountPayableRecord, today: string) {
  const saldo = item.status === "PAID" ? 0 : Math.max(0, Math.round((item.amount - item.paidAmount) * 100) / 100);
  return {
    id: item.id, origen: "cuenta", concepto: item.description, cuenta: item.account || item.ownerType, titular: item.ownerType,
    fechaLimite: item.dueDate, importe: item.amount, pagado: item.paidAmount, saldo, moneda: item.currency,
    estado: item.status === "PAID" || saldo === 0 ? "pagado" : item.status === "PARTIAL" ? "parcial" : "pendiente",
    atrasado: saldo > 0 && item.dueDate < today
  };
}

export function registerPayableTools(server: McpServer, env: Env) {
  server.registerTool("consultar_vencimientos", {
    description: "Consulta el calendario por mes de vencimiento. Incluye cuentas por pagar, resúmenes y movimientos con vencimiento. Devuelve el ID exacto de cada fuente, saldo y moneda.",
    inputSchema: {
      mes: month.optional(), concepto: label.optional(), cuenta: label.optional(), estado: state.optional(), origen: source.optional(),
      pagina: z.number().int().min(1).max(1000).default(1), limite: z.number().int().min(1).max(100).default(25)
    },
    annotations: { readOnlyHint: true, openWorldHint: false }
  }, async ({ mes, concepto, cuenta, estado, origen, pagina, limite }) => {
    const today = argentinaDay(new Date());
    const period = mes ?? today.slice(0, 7);
    const [bills, bank, movements] = await Promise.all([
      !origen || origen === "cuenta" ? listAccountsPayable(env) : [],
      !origen || origen === "tarjeta" ? getCardBankPeriods(env, period) : null,
      !origen || origen === "movimiento" ? listTransactions(env) : []
    ]);
    const rows = [
      ...bills.map(item => showPayable(item, today)),
      ...bank?.periods.flatMap(item => item.balances.map(balance => ({
        id: item.id, origen: "tarjeta", concepto: item.label, cuenta: item.cardId, cuentaNombre: item.label,
        fechaLimite: item.dueDate, importe: balance.total, pagado: balance.confirmed, saldo: balance.remaining, moneda: balance.currency,
        estado: balance.paidInFull ? "pagado" : balance.confirmed > 0 ? "parcial" : "pendiente",
        atrasado: !balance.paidInFull && item.dueDate < today
      }))) ?? [],
      ...movements.filter(item => item.type === "expense" && item.dueDate && item.amount > 0).map(item => ({
        id: item.id, origen: "movimiento", concepto: item.title || item.description || item.category,
        cuenta: item.paymentAccountId || item.paymentCardId || item.paymentMethod,
        fechaLimite: item.dueDate, importe: item.amount, pagado: 0, saldo: item.amount, moneda: "ARS",
        estado: "pendiente", atrasado: item.dueDate < today
      }))
    ].filter(row => row.fechaLimite.startsWith(period + "-") &&
      (!concepto || catalogKey(row.concepto).includes(catalogKey(concepto))) &&
      (!cuenta || catalogKey([row.cuenta, "cuentaNombre" in row ? row.cuentaNombre : "", "titular" in row ? row.titular : ""].join(" "))
        .includes(catalogKey(cuenta))) &&
      (!estado || (estado === "atrasado" ? row.atrasado : row.estado === estado)))
      .sort((a, b) => a.fechaLimite.localeCompare(b.fechaLimite) || a.id.localeCompare(b.id));
    const start = (pagina - 1) * limite;
    return output({ mes: period, cantidad: rows.length, pagina, hayMas: start + limite < rows.length, vencimientos: rows.slice(start, start + limite) });
  });

  server.registerTool("crear_vencimiento", {
    description: "Agrega una cuenta por pagar para el hogar. Registrá el concepto, fecha, importe y cuenta o titular confirmados. Reutilizá solicitudId ante un reintento.",
    inputSchema: { solicitudId: requestId, concepto: label, fechaLimite: z.iso.date(), importe: amount,
      moneda: currency.default("ARS"), cuenta: label.optional(), titular: owner.default("Hogar") },
    annotations: safeWrite
  }, async ({ solicitudId, concepto, fechaLimite, importe, moneda, cuenta, titular }) => {
    const item = await mercadoPagoWriteResult(payableWriter(env).createPayable({
      requestId: solicitudId, description: concepto, dueDate: fechaLimite, amount: importe,
      currency: moneda, account: cuenta, ownerType: titular, createdBy: "mcp"
    }));
    return output({ vencimiento: showPayable(item, argentinaDay(new Date())) });
  });

  server.registerTool("actualizar_vencimiento", {
    description: "Edita una cuenta por pagar existente sin cambiar los pagos. Usá actualizar_resumen_tarjeta para datos de un resumen y actualizar_movimiento para la fecha de un movimiento.",
    inputSchema: { vencimientoId: id, concepto: label.optional(), fechaLimite: z.iso.date().optional(),
      importe: amount.optional(), moneda: currency.optional(), cuenta: z.string().trim().max(160).optional(), titular: owner.optional() },
    annotations: safeWrite
  }, async ({ vencimientoId, concepto, fechaLimite, importe, moneda, cuenta, titular }) => {
    const fields = { description: concepto, dueDate: fechaLimite, amount: importe, currency: moneda, account: cuenta, ownerType: titular };
    const patch = Object.fromEntries(Object.entries(fields).filter(([, value]) => value !== undefined));
    if (!Object.keys(patch).length) throw new Error("Indicá qué dato querés corregir.");
    const item = await mercadoPagoWriteResult(payableWriter(env).updatePayable(vencimientoId, patch));
    if (!item) throw new Error("No encontré esa cuenta por pagar. Consultá el ID y el origen del vencimiento.");
    return output({ vencimiento: showPayable(item, argentinaDay(new Date())) });
  });

  server.registerTool("registrar_pago_vencimiento", {
    description: "Registra un pago ya confirmado, sobre el ID devuelto por consultar_vencimientos. Cuenta admite parcial o saldo completo si omitís importe. Tarjeta requiere importe, fecha y moneda. Movimiento permite confirmar el pago completo del gasto existente. Reutilizá solicitudId en reintentos. No inicia pagos.",
    inputSchema: {
      solicitudId: requestId, vencimientoId: id, origen: source.default("cuenta"),
      importe: amount.optional(), moneda: currency.optional(), fecha: z.iso.date().optional()
    },
    annotations: safeWrite
  }, async ({ solicitudId, vencimientoId, origen, importe, moneda, fecha }) => {
    if (origen === "tarjeta") {
      if (importe === undefined || !fecha || !moneda) throw new Error("Indicá el importe, moneda y fecha del pago de tarjeta.");
      return output(await confirmCardPayment(env, { requestId: solicitudId, id: vencimientoId, currency: moneda, amount: importe, date: fecha }));
    }
    if (origen === "movimiento") {
      if (!fecha || (moneda && moneda !== "ARS")) throw new Error("Indicá la fecha del pago en pesos.");
      const item = (await listTransactions(env)).find(row => row.id === vencimientoId);
      if (!item || item.type !== "expense" || importe !== undefined && Math.round(importe * 100) !== Math.round(item.amount * 100)) {
        throw new Error("Usá un gasto existente y su importe completo. Las cuentas por pagar admiten pagos parciales.");
      }
      if (!item.dueDate) return output({ vencimientoId, aplicado: false });
      const saved = await updateAgentTransactionAudited(env, { id: vencimientoId, date: fecha, dueDate: "" }, solicitudId);
      if (!saved) throw new Error("No encontré el movimiento.");
      return output({ vencimientoId, aplicado: saved.applied, estado: "pagado" });
    }
    const saved = await mercadoPagoWriteResult(payableWriter(env).payPayable({
      id: vencimientoId, amount: importe, currency: moneda, date: fecha, requestId: solicitudId
    }));
    if (!saved) throw new Error("No encontré esa cuenta por pagar.");
    return output({ vencimiento: showPayable(saved.item, argentinaDay(new Date())), aplicado: saved.applied });
  });
}
