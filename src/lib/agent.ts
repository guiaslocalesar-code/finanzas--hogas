import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { WebStandardStreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/webStandardStreamableHttp.js";
import { z } from "zod";
import { getAppUserById, listActiveAssignees } from "./finance-modules";
import { createAgentTransaction, listTransactions, updateAgentTransactionAudited, updateTransaction } from "./sheets";
import { PAYMENT_METHODS, type Env } from "./types";
import { registerCardTools } from "./card-agent";
import { validateMovementPayment } from "./card-ledger";

const paymentFields = {
  medioPago: z.enum(["", ...PAYMENT_METHODS]).optional().describe("Completalo si está confirmado. Una compra con tarjeta no confirma el pago del resumen."),
  tarjetaId: z.string().trim().max(128).optional().describe("ID de listar_tarjetas, si se conoce la tarjeta exacta.")
};

function result(data: Record<string, unknown>) {
  return {
    content: [{ type: "text" as const, text: JSON.stringify(data) }],
    structuredContent: data
  };
}

async function validateAssignee(env: Env, id: string): Promise<void> {
  if (id && !(await getAppUserById(env, id))?.active) {
    throw new Error("La persona asignada no está activa. Consultá listar_personas.");
  }
}

export async function handleAgentRequest(request: Request, env: Env): Promise<Response> {
  const server = new McpServer({ name: "finanzas-hogas", version: "1.0.0" });
  registerCardTools(server, { ...env, cardAuditActor: "mcp:dot" });

  server.registerTool("listar_personas", {
    description: "Lista las personas activas y sus IDs para asignar movimientos del hogar.",
    annotations: { readOnlyHint: true }
  }, async () => result({ personas: await listActiveAssignees(env) }));

  server.registerTool("consultar_movimientos", {
    description: "Consulta ingresos y gastos en pesos de un mes, con filtros y paginación.",
    inputSchema: {
      mes: z.string().regex(/^\d{4}-(0[1-9]|1[0-2])$/).describe("Mes en formato AAAA-MM."),
      tipo: z.enum(["income", "expense"]).optional(),
      personaId: z.string().trim().max(128).optional().describe("ID de listar_personas. Usá cadena vacía para filtrar sin asignar."),
      pagina: z.number().int().min(1).max(1000).default(1),
      limite: z.number().int().min(1).max(100).default(25)
    },
    annotations: { readOnlyHint: true }
  }, async ({ mes, tipo, personaId, pagina, limite }) => {
    const transactions = (await listTransactions(env))
      .filter((item) => item.date.startsWith(`${mes}-`) && (!tipo || item.type === tipo) &&
        (personaId === undefined || item.assignedUserId === personaId))
      .sort((left, right) => right.date.localeCompare(left.date) || right.createdAt.localeCompare(left.createdAt));
    const start = (pagina - 1) * limite;
    const movimientos = transactions.slice(start, start + limite).map((item) => ({
      id: item.id, tipo: item.type, monto: item.amount, categoria: item.category,
      titulo: item.title, descripcion: item.description, fecha: item.date, vencimiento: item.dueDate, personaId: item.assignedUserId,
      medioPago: item.paymentMethod, tarjetaId: item.paymentCardId
    }));

    return result({ mes, cantidad: transactions.length, pagina, hayMas: start + limite < transactions.length, movimientos });
  });

  server.registerTool("registrar_movimiento", {
    description: "Registra un ingreso o gasto en pesos. Confirmá monto, fecha y persona con el usuario cuando falte información. Usá un ID nuevo para cada movimiento y reutilizalo si reintentás la misma operación.",
    inputSchema: {
      solicitudId: z.string().trim().min(8).max(128).describe("Identificador estable del movimiento solicitado. Nunca regenerarlo en un reintento."),
      tipo: z.enum(["income", "expense"]),
      monto: z.number().finite().positive(),
      categoria: z.string().trim().min(1).max(100),
      titulo: z.string().trim().max(60).optional().describe("Título breve para Actividad, por ejemplo Uber o PedidosYa Market."),
      descripcion: z.string().trim().max(500).default(""),
      fecha: z.iso.date(),
      vencimiento: z.iso.date().optional(),
      personaId: z.string().trim().min(1).max(128).optional(),
      ...paymentFields
    },
    annotations: { destructiveHint: false, idempotentHint: true }
  }, async ({ solicitudId, tipo, monto, categoria, titulo, descripcion, fecha, vencimiento, personaId, medioPago, tarjetaId }) => {
    await validateAssignee(env, personaId ?? "");
    const movement = await createAgentTransaction(env, {
      type: tipo, amount: monto, category: categoria, title: titulo, description: descripcion,
      date: fecha, dueDate: vencimiento ?? "", assignedUserId: personaId,
      ...await validateMovementPayment(env,medioPago,tarjetaId)
    }, solicitudId);
    return result({ id: movement.id, tipo: movement.type, monto: movement.amount, fecha: movement.date, personaId: movement.assignedUserId,
      medioPago: movement.paymentMethod, tarjetaId: movement.paymentCardId });
  });

  server.registerTool("asignar_movimiento", {
    description: "Asigna un movimiento existente a una persona. Usá el ID devuelto por consultar_movimientos.",
    inputSchema: {
      movimientoId: z.string().trim().min(1).max(128),
      personaId: z.string().trim().max(128).describe("ID de listar_personas. Cadena vacía quita la asignación.")
    },
    annotations: { destructiveHint: false, idempotentHint: true }
  }, async ({ movimientoId, personaId }) => {
    await validateAssignee(env, personaId);
    const movement = await updateTransaction(env, { id: movimientoId, assignedUserId: personaId });
    if (!movement) throw new Error("No encontré ese movimiento.");
    return result({ id: movement.id, personaId: movement.assignedUserId });
  });

  server.registerTool("actualizar_movimiento", {
    description: "Corrige importe, fecha, categoría o medio de pago de un movimiento existente con auditoría. Verificá el ID con consultar_movimientos y reutilizá solicitudId en reintentos.",
    inputSchema: {
      solicitudId: z.string().trim().min(8).max(128), movimientoId: z.string().trim().min(1).max(128),
      monto: z.number().finite().min(0.01).max(1e12).optional(),
      fecha: z.iso.date().optional(), categoria: z.string().trim().min(1).max(100).optional(),
      ...paymentFields
    }, annotations: { destructiveHint: false, idempotentHint: true }
  }, async ({ solicitudId, movimientoId, monto, fecha, categoria, medioPago, tarjetaId }) => {
    const patch = { id: movimientoId, ...(monto !== undefined ? { amount: Math.round(monto * 100) / 100 } : {}),
      ...(fecha !== undefined ? { date: fecha } : {}), ...(categoria !== undefined ? { category: categoria } : {}),
      ...await validateMovementPayment(env,medioPago,tarjetaId) };
    if (Object.keys(patch).length === 1) throw new Error("Ingresá el importe, la fecha, la categoría o el medio de pago que querés corregir.");
    const updated = await updateAgentTransactionAudited(env, patch, solicitudId);
    if (!updated) throw new Error("No encontré ese movimiento.");
    const { movement, auditId, applied } = updated;
    return result({ id: movement.id, monto: movement.amount, fecha: movement.date, categoria: movement.category,
      medioPago: movement.paymentMethod, tarjetaId: movement.paymentCardId, auditId, aplicado: applied });
  });

  const transport = new WebStandardStreamableHTTPServerTransport({
    sessionIdGenerator: undefined,
    enableJsonResponse: true
  });
  await server.connect(transport);
  try {
    return await transport.handleRequest(request);
  } finally {
    await server.close();
  }
}
