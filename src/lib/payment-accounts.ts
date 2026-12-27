import { AppError, type Env } from "./types";

export const paymentAccounts = [
  { id: "mp-leandro", holder: "Leandro Mercado", provider: "Mercado Pago" },
  { id: "mp-johana", holder: "Johana Zamudio", provider: "Mercado Pago" }
] as const;

export type PaymentAccountId = typeof paymentAccounts[number]["id"];

export function isPaymentAccountId(value: unknown): value is PaymentAccountId {
  return paymentAccounts.some((account) => account.id === value);
}

export function mercadoPagoAccountCredentials(env: Env, accountId: PaymentAccountId) {
  return accountId === "mp-leandro"
    ? { token: env.MERCADO_PAGO_LEANDRO_TOKEN?.trim(), userId: env.MERCADO_PAGO_LEANDRO_USER_ID?.trim() }
    : { token: env.MERCADO_PAGO_JOHANA_TOKEN?.trim(), userId: env.MERCADO_PAGO_JOHANA_USER_ID?.trim() };
}

export function validatePaymentAccount(account: unknown, method: unknown) {
  if (account === undefined) {
    return method !== undefined && method !== "mercado_pago" ? { paymentAccountId: "" } : {};
  }
  if (account === "") return { paymentAccountId: "" };
  if (!isPaymentAccountId(account) || (method !== undefined && method !== "mercado_pago")) {
    throw new AppError("validate", "Elegí una cuenta de Mercado Pago válida.", undefined, 400);
  }
  return { paymentAccountId: account };
}
