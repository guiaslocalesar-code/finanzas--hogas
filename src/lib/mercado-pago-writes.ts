import { DurableObject } from "cloudflare:workers";
import { commitMercadoPagoImport } from "./mercado-pago";
import { classifyMercadoPagoInbox, importMercadoPagoAccountStatement, saveMercadoPagoReceipts, syncMercadoPagoInbox } from "./mercado-pago-inbox";
import { createAccountPayable, createPersonalTask, payAccountPayable, updateAccountPayable, updatePersonalTask } from "./finance-modules";
import type { PaymentAccountId } from "./payment-accounts";
import { AppError, type AppErrorStep, type Env, type PersonalTaskInput, type PersonalTaskUpdate } from "./types";

type WriteResult<T> = { ok: true; data: T } | { ok: false; step: AppErrorStep; message: string; status: number; details?: string };

export class MercadoPagoWriteCoordinator extends DurableObject<Env> {
  // Each named instance serializes its spreadsheet writes and the reads used to prevent duplicate writes.
  private tail: Promise<void> = Promise.resolve();

  private serialize<T>(write: () => Promise<T>): Promise<WriteResult<T>> {
    const result = this.tail.then(async (): Promise<WriteResult<T>> => {
      try {
        return { ok: true, data: await write() };
      } catch (error) {
        if (error instanceof AppError) {
          return { ok: false, step: error.step, message: error.message, status: error.status, details: error.details };
        }
        console.error("[sheets] Escritura interrumpida", error);
        return { ok: false, step: "sheet-write", message: "No se pudo guardar el cambio.", status: 500 };
      }
    });
    this.tail = result.then(() => undefined, () => undefined);
    return result;
  }

  commit(input: Parameters<typeof commitMercadoPagoImport>[1], outgoingOnly = false) {
    return this.serialize(() => commitMercadoPagoImport(this.env, input, outgoingOnly));
  }

  importStatement(accountId: PaymentAccountId, csv: string) {
    return this.serialize(() => importMercadoPagoAccountStatement(this.env, accountId, csv));
  }

  saveReceipts(receipts: Parameters<typeof saveMercadoPagoReceipts>[1]) {
    return this.serialize(() => saveMercadoPagoReceipts(this.env, receipts));
  }

  classify(selection: Parameters<typeof classifyMercadoPagoInbox>[1]) {
    return this.serialize(() => classifyMercadoPagoInbox(this.env, selection));
  }

  sync(accountId?: PaymentAccountId, at?: number) {
    return this.serialize(() => syncMercadoPagoInbox(this.env, accountId, at === undefined ? undefined : new Date(at)));
  }

  createTask(ownerId: string, id: string, input: PersonalTaskInput) {
    return this.serialize(() => createPersonalTask(this.env, ownerId, id, input));
  }

  updateTask(ownerId: string, id: string, patch: PersonalTaskUpdate) {
    return this.serialize(() => updatePersonalTask(this.env, ownerId, id, patch));
  }

  createPayable(input: Parameters<typeof createAccountPayable>[1]) {
    return this.serialize(() => createAccountPayable(this.env, input));
  }

  updatePayable(id: string, input: Parameters<typeof updateAccountPayable>[2]) {
    return this.serialize(() => updateAccountPayable(this.env, id, input));
  }

  payPayable(input: Parameters<typeof payAccountPayable>[1]) {
    return this.serialize(() => payAccountPayable(this.env, input));
  }
}

export function payableWriter(env: Env) {
  return env.MERCADO_PAGO_WRITES.getByName(`payables:${env.SPREADSHEET_ID}`);
}

export function mercadoPagoWriter(env: Env) {
  return env.MERCADO_PAGO_WRITES.getByName(env.SPREADSHEET_ID);
}

export async function mercadoPagoWriteResult<T>(request: Promise<WriteResult<T>>): Promise<T> {
  const result = await request;
  if (!result.ok) throw new AppError(result.step, result.message, result.details, result.status);
  return result.data;
}
