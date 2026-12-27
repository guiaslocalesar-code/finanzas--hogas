import type { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { z } from "zod";
import {
  cardClassification, cardClassificationInput, cardImportInput, cardLineInput, cardMonth, cardPaymentInput, cardRef,
  cardRequestId, cardStatementFields, cardUpdateInput, classifyCardLine, confirmCardPayment, getCardWorkspace, importCardLedger,
  matchCardLine, parseCardInput, updateCardLedger
} from "./card-ledger";
import { createCard, listCards } from "./finance-modules";
import type { Env } from "./types";

const cardIds = z.array(cardRef).max(100).optional();
const filters = { cardIds, holder: z.string().trim().min(1).max(120).optional(),
  classification: cardClassification.optional(), company: z.string().trim().min(1).max(160).optional() };
const pagination = { page: z.number().int().min(1).max(1000).default(1), limit: z.number().int().min(1).max(100).default(30) };
const readOnly = { readOnlyHint: true };
const safeWrite = { readOnlyHint: false, destructiveHint: false, idempotentHint: true };

function result(data: Record<string, unknown>) {
  return { content: [{ type: "text" as const, text: JSON.stringify(data) }], structuredContent: data };
}

type Filters = z.output<z.ZodObject<typeof filters>>;
type Workspace = Awaited<ReturnType<typeof getCardWorkspace>>;
type Breakdown = Workspace["purchases"][number]["breakdown"];

async function filteredWorkspace(env: Env, filter: Filters, anchor?: string) {
  const normalizedHolder = filter.holder?.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase();
  const ids = normalizedHolder ? (await listCards(env)).filter((card) =>
    card.holder.normalize("NFD").replace(/\p{Diacritic}/gu, "").toLowerCase().includes(normalizedHolder) &&
    (!filter.cardIds || filter.cardIds.includes(card.cardId))).map((card) => card.cardId) : filter.cardIds;
  return getCardWorkspace(env, { cardIds: ids, anchor });
}

function selectedShare(value: Breakdown, filter: Filters): number {
  const company = filter.company?.toLowerCase();
  if (company) return Object.entries(value.companies).filter(([name]) => name.toLowerCase() === company)
    .reduce((total, [,amount]) => total + amount, 0);
  if (filter.classification === "home") return value.home;
  if (filter.classification === "guias") return value.companies["Guías Locales"] || 0;
  if (filter.classification === "business") return value.company - (value.companies["Guías Locales"] || 0);
  if (filter.classification === "pending") return value.pending;
  return value.home + value.company + value.pending;
}

function shareByCurrency(totals: Record<string, Breakdown>, filter: Filters) {
  return Object.fromEntries(Object.entries(totals).map(([currency, breakdown]) => [currency, selectedShare(breakdown,filter)]));
}

export function registerCardTools(server: McpServer, env: Env): void {
  server.registerTool("listar_tarjetas", {
    description: "Consulta tarjetas, titulares y entidades. Usá los cardId para importar y consultar resúmenes.",
    annotations: readOnly
  }, async () => result({ tarjetas: await listCards(env) }));

  server.registerTool("crear_tarjeta", {
    description: "Crea una tarjeta. Usá el mismo requestId en reintentos. Solo se aceptan los últimos cuatro dígitos.",
    inputSchema: {
      requestId: cardRequestId, alias: z.string().trim().min(1).max(120),
      holder: z.string().trim().min(1).max(120), bank: z.string().trim().max(120).optional(),
      brand: z.string().trim().max(80).optional(), last4: z.string().regex(/^\d{4}$/).optional(),
      cardType: z.enum(["credit", "debit", "prepaid"]).default("credit"),
      closeDay: z.number().int().min(1).max(31).optional(), dueDay: z.number().int().min(1).max(31).optional(),
      creditLimit: z.number().finite().min(0).max(1e12).optional()
    },
    annotations: safeWrite
  }, async ({ requestId, alias, ...fields }) => {
    const existing = (await listCards(env)).find((card) => card.active && card.last4 === (fields.last4 ?? "") &&
      card.issuer.toLowerCase() === alias.toLowerCase() && card.holder.toLowerCase() === fields.holder.toLowerCase() &&
      (!fields.bank || card.bank.toLowerCase() === fields.bank.toLowerCase()) &&
      (!fields.brand || card.brand.toLowerCase() === fields.brand.toLowerCase()));
    return result({ tarjeta: existing ?? await createCard(env, { ...fields, issuer: alias }, requestId) });
  });

  server.registerTool("consultar_resumenes", {
    description: "Consulta resúmenes y consumos de un mes de vencimiento. Los totales bancarios y los cargos clasificados son campos independientes.",
    inputSchema: { period: cardMonth, cardIds, ...pagination },
    annotations: readOnly
  }, async ({ period, cardIds, page, limit }) => {
    const workspace = await getCardWorkspace(env, { cardIds, anchor: period });
    const month = workspace.months.find((row) => row.period === period);
    const offset = (page - 1) * limit;
    return result({ period, resumenes: month?.statements ?? [], desglose: month?.breakdown ?? {},
      cantidad: month?.lines.length ?? 0, pagina: page, consumos: month?.lines.slice(offset, offset + limit) ?? [] });
  });

  server.registerTool("registrar_resumen", {
    description: "Registra los datos bancarios de un resumen para su mes de vencimiento. En balances cargá una fila por moneda con total, mínimo, saldo anterior, interés e impuestos. Usá partial para indicar un detalle parcial.",
    inputSchema: { requestId: cardRequestId, cardId: cardRef, period: cardMonth, fields: cardStatementFields },
    annotations: safeWrite
  }, async (input) => result(await importCardLedger(env, { ...input, previewOnly: false })));

  server.registerTool("importar_resumen_tarjeta", {
    description: "Importa PDF (pdfBase64), CSV (csv) o filas estructuradas (entries). Usá previewOnly primero para revisar extracción, fechas y totales. Elegí la tarjeta y el mes de vencimiento. Reutilizá requestId ante un reintento y reference para el mismo cargo.",
    inputSchema: cardImportInput,
    annotations: safeWrite
  }, async (input) => result(await importCardLedger(env, input)));

  server.registerTool("actualizar_resumen_tarjeta", {
    description: "Corrige cierre, vencimiento, totales por moneda, mínimo o marca de resumen parcial. No registra pagos.",
    inputSchema: cardUpdateInput.shape,
    annotations: safeWrite
  }, async (input) => result(await updateCardLedger(env, input)));

  server.registerTool("registrar_consumos_resumen", {
    description: "Carga un lote de consumos, devoluciones, cargos o cuotas en el resumen, sin crear movimientos. Usá reference estable por operación y planReference común entre cuotas de la misma compra.",
    inputSchema: { requestId: cardRequestId, cardId: cardRef, period: cardMonth, entries: z.array(cardLineInput).min(1).max(700) },
    annotations: safeWrite
  }, async (input) => result(await importCardLedger(env, { ...input, previewOnly: false })));

  server.registerTool("actualizar_consumo", {
    description: "Distribuye un consumo entre hogar, Guías Locales, otras empresas o pendientes. Los porcentajes suman 100. También acepta el vínculo a un movimiento existente. Marcá pagado solo con confirmación.",
    inputSchema: cardClassificationInput.shape,
    annotations: safeWrite
  }, async (input) => result(await classifyCardLine(env, input)));

  server.registerTool("proyectar_tarjetas", {
    description: "Consulta cuotas contratadas por mes y moneda, saldos pendientes, fechas de última cuota y cuánto se libera al terminar cada compra. Intereses, préstamos y refinanciaciones se devuelven aparte.",
    inputSchema: { desde: cardMonth.optional(), meses: z.number().int().min(1).max(360).default(12), ...filters },
    annotations: readOnly
  }, async ({ desde, meses, ...filter }) => {
    const workspace = await filteredWorkspace(env, filter, desde);
    const proyeccion = workspace.months.filter((row) => row.period >= (desde || workspace.current)).slice(0, meses)
      .map(({ period, contracted, unpaid, otherCommitments, released, ending }) => ({
        period, cuotasPorMoneda: shareByCurrency(contracted,filter), porPagarPorMoneda: shareByCurrency(unpaid,filter),
        otrosCompromisosPorMoneda: shareByCurrency(otherCommitments,filter), liberadoPorMoneda: shareByCurrency(released,filter),
        desglose: { contracted, unpaid, otherCommitments, released },
        comprasQueTerminan: workspace.purchases.filter((row) => ending.includes(row.id) && selectedShare(row.breakdown,filter) !== 0)
          .map(({ title, merchant, lastDueDate, currency, breakdown }) => ({ title, merchant, lastDueDate, currency, amount: selectedShare(breakdown,filter) }))
      }));
    const active = workspace.purchases.filter((row) => row.kind === "purchase" && row.remaining > 0 && selectedShare(row.breakdownPending,filter) !== 0);
    return result({ saldoPorMoneda: shareByCurrency(workspace.pending,filter), desgloseSaldo: workspace.pending,
      lastInstallment: active.map((row) => row.lastDueDate).sort().at(-1) || "",
      unconfirmedPast: workspace.unconfirmedPast, proyeccion });
  });

  server.registerTool("consultar_cuotas", {
    description: "Lista compras activas o historial, con saldo por compra, cuota actual y fecha de finalización. Los importes en distintas monedas se mantienen separados.",
    inputSchema: { ...filters, period: cardMonth.optional(), history: z.boolean().default(false), ...pagination },
    annotations: readOnly
  }, async ({ period, history, page, limit, ...filter }) => {
    const workspace = await filteredWorkspace(env, filter, period);
    const found = workspace.purchases.filter((row) => (history ? row.remaining === 0 : row.remaining > 0) &&
      (!period || row.firstPeriod <= period && period <= row.lastPeriod) &&
      (!(filter.classification || filter.company) || selectedShare(row.breakdown,filter) !== 0));
    const start = (page - 1) * limit;
    return result({ total: found.length, compras: found.slice(start, start + limit).map((row) => ({ ...row,
      importeFiltrado: selectedShare(row.breakdown,filter), saldoFiltrado: selectedShare(row.breakdownPending,filter) })) });
  });

  server.registerTool("buscar_movimientos_para_conciliar", {
    description: "Lista movimientos existentes compatibles por importe, moneda y tipo. Verificá el comercio y la fecha antes de vincular.",
    inputSchema: { id: cardRef },
    annotations: readOnly
  }, async ({ id }) => result(await matchCardLine(env, id)));

  server.registerTool("registrar_pago_resumen", {
    description: "Registra un pago total o parcial confirmado con ID del resumen, moneda, fecha e importe. Para una devolución ya registrada por el banco usá tipo refund y el concepto. No crea egresos en Movimientos.",
    inputSchema: { ...cardPaymentInput.shape, kind: z.enum(["payment", "refund"]).default("payment"), concept: z.string().trim().max(160).optional() },
    annotations: safeWrite
  }, async ({ kind, concept, ...input }) => {
    if (kind === "payment") return result(await confirmCardPayment(env, input));
    const separator = input.id.lastIndexOf(":");
    if (separator < 0) throw new Error("Consultá el ID actual del resumen con consultar_resumenes.");
    const period = parseCardInput(cardMonth,input.id.slice(separator+1));
    const cardId = input.id.slice(0,separator);
    const workspace = await getCardWorkspace(env,{ cardIds:[cardId],anchor:period });
    if (!workspace.months.find((month)=>month.period===period)?.statements.some((row)=>row.id===input.id)) throw new Error("No encontré el resumen indicado.");
    return result(await importCardLedger(env,{requestId:input.requestId,cardId,period,previewOnly:false,
      entries:[{reference:input.requestId,merchant:concept||"Devolución",date:input.date,amount:input.amount,currency:input.currency,
        kind:"refund",number:1,total:1}]}));
  });
}
