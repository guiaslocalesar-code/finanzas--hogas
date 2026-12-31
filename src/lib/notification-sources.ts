import { z } from "zod";
import {
  listAccountsPayable, listCardSummaries, listInstallmentDetails, listPersonalGoals, listPersonalTasks, summarizeBudgets
} from "./finance-modules";
import { listMercadoPagoInbox } from "./mercado-pago-inbox";
import { paymentAccounts, type PaymentAccountId } from "./payment-accounts";
import { listTransactions, prefetchSheets } from "./sheets";
import { reminderAt, taskZone } from "./task-schedule";
import {
  ACCOUNTS_PAYABLE_SHEET_NAME, BUDGET_SHEET_NAME, CARD_SUMMARY_SHEET_NAME, INSTALLMENT_DETAIL_SHEET_NAME,
  PERSONAL_GOAL_SHEET_NAME, PERSONAL_TASK_SHEET_NAME, SHEET_NAME, type Env, type OwnerType, type SessionUser
} from "./types";

export const notificationGroups = ["vencimientos", "presupuesto", "tareas", "movimientos", "objetivos", "resumen"] as const;
export type NotificationGroup = typeof notificationGroups[number];
export const notificationPrefs = z.strictObject({
  groups: z.array(z.enum(notificationGroups).exclude(["resumen"])).max(5),
  budgetPercent: z.number().int().min(50).max(99),
  dueDays: z.number().int().min(0).max(14),
  digest: z.boolean(),
  digestTime: z.iso.time({ precision: -1 })
});
export type NotificationPrefs = z.infer<typeof notificationPrefs>;
export const defaultNotificationPrefs: NotificationPrefs = {
  groups: ["vencimientos", "presupuesto", "tareas", "movimientos", "objetivos"],
  budgetPercent: 80, dueDays: 3, digest: true, digestTime: "08:00"
};

export type Notice = {
  id: string;
  group: NotificationGroup;
  title: string;
  detail: string;
  at: string;
  dueDate?: string;
  taskId?: string;
  taskTime?: string;
  taskDelivered?: boolean;
  accountId?: PaymentAccountId;
  panel?: string;
};
export type ReportAvailable = { accountId: PaymentAccountId; day: string };

const dateFmt = new Intl.DateTimeFormat("en-CA", { timeZone: taskZone, year: "numeric", month: "2-digit", day: "2-digit" });
export function argentinaDay(at: Date) {
  const components = Object.fromEntries(dateFmt.formatToParts(at).map(part => [part.type, part.value]));
  return `${components.year}-${components.month}-${components.day}`;
}
export function localUtc(day: string, time = "08:00") { return new Date(`${day}T${time}:00-03:00`).toISOString(); }
function shiftDay(day: string, days: number) { return new Date(Date.parse(day) + days * 86400000).toISOString().slice(0, 10); }
function normalize(value: string) { return value.normalize("NFD").replace(/\p{M}/gu, "").toLowerCase().trim(); }
const money = (value: number, currency = "ARS") => new Intl.NumberFormat("es-AR", {
  style: "currency", currency, currencyDisplay: "code", maximumFractionDigits: 2
}).format(value);
const noticeId = (kind: string, ...parts: string[]) => JSON.stringify([kind, ...parts]);
export const taskNoticeId = (taskId: string, at: string) => noticeId("tarea", taskId, at);

function visibleOwner(owner: OwnerType, user: SessionUser) {
  if (owner === "Hogar" || owner === "personal") return true;
  return normalize(user.displayName).split(/\s+/).includes(normalize(owner)) ||
    normalize(user.username) === normalize(owner);
}

function dueType(title: string) {
  const key = normalize(title);
  if (/\balquiler\b/.test(key)) return "Alquiler";
  if (/\bexpensas?\b/.test(key)) return "Expensas";
  if (/\b(prestamos?|creditos?)\b/.test(key)) return "Préstamo";
  if (/\bcuotas?\b/.test(key)) return "Cuota";
  if (/\b(luz|gas|agua|internet|celular|telefono|servicios?)\b/.test(key)) return "Servicio";
  return "Vencimiento";
}

export async function collectNotices(env: Env, user: SessionUser, prefs: NotificationPrefs, reports: ReportAvailable[], now: Date) {
  const day = argentinaDay(now);
  const month = day.slice(0, 7);
  const enabled = (group: NotificationPrefs["groups"][number]) => prefs.groups.includes(group);
  const sources = await prefetchSheets(env, [
    ...(enabled("vencimientos") ? [ACCOUNTS_PAYABLE_SHEET_NAME, CARD_SUMMARY_SHEET_NAME, INSTALLMENT_DETAIL_SHEET_NAME] : []),
    ...(enabled("presupuesto") ? [BUDGET_SHEET_NAME] : []),
    ...(enabled("presupuesto") || enabled("movimientos") || enabled("vencimientos") ? [SHEET_NAME] : []),
    ...(enabled("tareas") ? [PERSONAL_TASK_SHEET_NAME] : []),
    ...(enabled("objetivos") ? [PERSONAL_GOAL_SHEET_NAME] : [])
  ]);
  const results = await Promise.allSettled([
    enabled("vencimientos") ? dueNotices(sources, user, day, prefs.dueDays) : [],
    enabled("presupuesto") ? budgetNotices(sources, user, month, prefs.budgetPercent) : [],
    enabled("tareas") ? taskNotices(sources, user.userId) : [],
    enabled("movimientos") ? movementNotices(sources, user, reports, day) : [],
    enabled("objetivos") ? goalNotices(sources, user.userId, day) : []
  ]);
  const groups = notificationGroups.slice(0, 5);
  return {
    items: results.flatMap(result => result.status === "fulfilled" ? result.value : []),
    unavailable: groups.filter((_, index) => results[index].status === "rejected")
  };
}

async function dueNotices(env: Env, user: SessionUser, day: string, days: number): Promise<Notice[]> {
  const [bills, statements, installments, transactions] = await Promise.all([
    listAccountsPayable(env), listCardSummaries(env), listInstallmentDetails(env), listTransactions(env)
  ]);
  const validDate = (date: string) => z.iso.date().safeParse(date).success;
  const due: Notice[] = [];
  const add = (kind: string, id: string, date: string, title: string, detail: string, panel = "duePanel") => {
    if (!id || !validDate(date) || date > shiftDay(day, 31)) return;
    due.push({ id: noticeId(kind, id, date), group: "vencimientos", title, detail, dueDate: date,
      at: localUtc(shiftDay(date, -days)), panel });
  };
  for (const bill of bills) {
    if (bill.status === "PAID" || bill.amount - bill.paidAmount <= 0 || !visibleOwner(bill.ownerType, user)) continue;
    add("pago", bill.id, bill.dueDate, bill.description,
      `${dueType(bill.description)} · Saldo ${money(bill.amount - bill.paidAmount, bill.currency)}`);
  }
  for (const row of transactions) {
    if (row.type !== "expense" || row.amount <= 0 || (row.assignedUserId && row.assignedUserId !== user.userId)) continue;
    const title = row.title || row.description || row.category;
    add("vencimiento-movimiento", row.id, row.dueDate, title, `${dueType(title + " " + row.category)} · ${money(row.amount)}`);
  }
  for (const summary of statements) {
    if (summary.status === "PAID" || (summary.totalAmount <= summary.paidAmount && !summary.totalAmountUSD)) continue;
    const ars = summary.totalAmountARS || (summary.currency === "USD" ? 0 : summary.totalAmount);
    const usd = summary.totalAmountUSD || (summary.currency === "USD" ? summary.totalAmount : 0);
    const balance = [
      ars > summary.paidAmount ? money(ars - summary.paidAmount) : "",
      usd > 0 ? money(usd, "USD") : ""
    ].filter(Boolean).join(" + ");
    add("tarjeta", summary.summaryId, summary.dueDate, [summary.issuer || "Tarjeta", summary.bank].filter(Boolean).join(" · "),
      balance ? `Resumen · Saldo ${balance}` : "Resumen por revisar");
  }
  for (const installment of installments) {
    if (!visibleOwner(installment.ownerType, user) || !validDate(installment.dueDate) ||
        installment.dueDate < day || installment.summaryId ||
        statements.some(summary => summary.cardId === installment.cardId && summary.dueDate === installment.dueDate)) continue;
    add("cuota", installment.installmentId, installment.dueDate, installment.merchant || "Compra en cuotas",
      `Cuota prevista ${installment.installmentNumber}/${installment.installmentTotal} · ${money(installment.personalAmount, installment.currency)}`,
      "cardsPanel");
  }
  return due;
}

async function budgetNotices(env: Env, user: SessionUser, month: string, threshold: number): Promise<Notice[]> {
  const transactions = await listTransactions(env);
  const [household, personal] = await Promise.all([
    summarizeBudgets(env, transactions, month),
    summarizeBudgets(env, transactions.filter(row => row.assignedUserId === user.userId), month)
  ]);
  const categories = [...household.items.filter(item => item.budget.ownerType === "Hogar" || item.budget.ownerType === "personal"),
    ...personal.items.filter(item => item.budget.ownerType !== "Hogar" && item.budget.ownerType !== "personal")];
  return categories.flatMap(({ budget, available, percentUsed }) => {
    if (!visibleOwner(budget.ownerType, user) || percentUsed < threshold || budget.monthlyLimit <= 0) return [];
    const reached = available <= 0;
    return [{ id: noticeId("presupuesto", month, budget.id, reached ? "limite" : "cerca"), group: "presupuesto",
      title: budget.category,
      detail: available < 0 ? `Límite superado · Saldo restante ${money(available)}` :
        available === 0 ? "Límite alcanzado · Saldo restante ARS 0" : `${percentUsed}% utilizado · Quedan ${money(available)}`,
      at: localUtc(month + "-01", "00:00"), panel: "budgetsPanel" }];
  });
}

async function taskNotices(env: Env, userId: string): Promise<Notice[]> {
  return (await listPersonalTasks(env, userId)).flatMap(task => {
    const at = reminderAt(task);
    if (!at || task.completedAt) return [];
    return [{ id: taskNoticeId(task.id, at), group: "tareas", title: task.title,
      detail: `Tarea personal · ${task.dueTime} (Argentina)`, at, dueDate: task.dueDate, taskId: task.id,
      taskTime: task.dueTime, taskDelivered: Boolean(task.notifiedAt), panel: "tasksPanel" }];
  });
}

async function movementNotices(env: Env, user: SessionUser, reports: ReportAvailable[], day: string): Promise<Notice[]> {
  const [inbox, transactions] = await Promise.all([
    user.role === "superadmin" ? listMercadoPagoInbox(env) : [], listTransactions(env)
  ]);
  const items: Notice[] = [];
  if (user.role === "superadmin") for (const account of paymentAccounts) {
    const pending = inbox.filter(item => item.paymentAccountId === account.id);
    const report = reports.find(item => item.accountId === account.id);
    if (report) items.push({ id: noticeId("reporte-mp", account.id, report.day), group: "movimientos",
      title: `Reporte disponible · ${account.holder}`, detail: "Mercado Pago · Revisá el reporte desde la app.",
      at: localUtc(report.day, "00:00"), accountId: account.id, panel: "settingsPanel" });
    if (pending.length) {
      const latest = pending.at(-1)!.date;
      items.push({ id: noticeId("bandeja-mp", account.id, latest), group: "movimientos",
        title: `Por clasificar · ${account.holder}`, detail: `Mercado Pago · ${pending.length} operaciones pendientes`,
        at: localUtc(latest, "00:00"), accountId: account.id, panel: "settingsPanel" });
    }
  }
  const pending = transactions.filter(row =>
    !row.paymentAccountId && (row.assignedUserId === user.userId || !row.assignedUserId) &&
    (!row.category.trim() || normalize(row.category) === "sin clasificar") && row.date <= day);
  const groups = new Map<string, typeof pending>();
  for (const row of pending) {
    const method = row.paymentMethod || "sin cuenta";
    const group = groups.get(method) ?? [];
    group.push(row);
    groups.set(method, group);
  }
  for (const [method, group] of groups) {
    const latest = group.map(row => row.date).sort().at(-1)!;
    if (!z.iso.date().safeParse(latest).success) continue;
    items.push({ id: noticeId("movimientos", method, latest), group: "movimientos", title: "Movimientos sin clasificar",
      detail: `${group.length} pendientes · ${method.replaceAll("_", " ")}`,
      at: localUtc(latest, "00:00"), panel: "activityPanel" });
  }
  return items;
}

async function goalNotices(env: Env, userId: string, day: string): Promise<Notice[]> {
  return (await listPersonalGoals(env, userId)).flatMap(goal => {
    if (goal.kind === "spending" && goal.targetAmount > 0 && goal.spentAmount >= goal.targetAmount * 0.8 && !goal.completed) {
      const room = goal.targetAmount - goal.spentAmount;
      return [{ id: noticeId("objetivo-gasto", goal.id, room <= 0 ? "limite" : "cerca"), group: "objetivos",
        title: goal.name, detail: room <= 0 ? "Meta de gasto alcanzada o superada" : `Margen de gasto ${money(room, goal.currency || "ARS")}`,
        at: localUtc(day, "00:00"), panel: "goalsPanel" }];
    }
    if (goal.completed || goal.kind === "saving" && goal.savedAmount >= goal.targetAmount ||
        goal.kind === "personal" && goal.progressPercent >= 100 ||
        !z.iso.date().safeParse(goal.targetDate).success || goal.targetDate > shiftDay(day, 7)) return [];
    return [{ id: noticeId("objetivo", goal.id, goal.targetDate), group: "objetivos", title: goal.name,
      detail: "Meta próxima o vencida · Revisá tu avance", at: localUtc(shiftDay(goal.targetDate, -7)),
      dueDate: goal.targetDate, panel: "goalsPanel" }];
  });
}
