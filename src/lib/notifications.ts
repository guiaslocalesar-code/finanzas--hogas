import { DurableObject } from "cloudflare:workers";
import type { VapidKeys } from "web-push";
import { z } from "zod";
import { listAppUsers } from "./finance-modules";
import { listMercadoPagoReports } from "./mercado-pago";
import { paymentAccounts } from "./payment-accounts";
import { generatePushKeys, pushSubscription, sendPrivatePush } from "./notification-push";
import { prefetchSheets } from "./sheets";
import { taskZone } from "./task-schedule";
import { APP_USER_SHEET_NAME, AppError, type Env, type SessionUser } from "./types";
import {
  argentinaDay, collectNotices, defaultNotificationPrefs, localUtc, notificationGroups,
  type Notice, type NotificationGroup, type NotificationPrefs, type ReportAvailable
} from "./notification-sources";

export const noticeKey = z.string().min(1).max(1000);
export const noticeAction = z.enum(["leer", "no_leido", "postergar", "reactivar", "archivar"]);
export const noticeEdit = z.strictObject({
  avisoId: noticeKey, accion: noticeAction, hastaUTC: z.iso.datetime().optional()
});
type NoticeEdit = z.infer<typeof noticeEdit>;
type StoredNotice = Notice & { firstSeen: string; goneAt?: string; readAt?: string; archivedAt?: string;
  snoozedUntil?: string; agentSentAt?: string; pushedAt?: string; pushingUntil?: string; lease?: { id: string; until: string } };
type Device = { id: string; subscription: z.infer<typeof pushSubscription>; enabledAt: string };
const maxLeaseMs = 10 * 60_000;

export class HouseholdNotifications extends DurableObject<Env> {
  private sql = this.ctx.storage.sql;
  constructor(ctx: DurableObjectState, env: Env) {
    super(ctx, env);
    this.sql.exec("CREATE TABLE IF NOT EXISTS preferences (name TEXT PRIMARY KEY, data TEXT NOT NULL)");
    this.sql.exec("CREATE TABLE IF NOT EXISTS notices (id TEXT PRIMARY KEY, data TEXT NOT NULL)");
    this.sql.exec("CREATE TABLE IF NOT EXISTS devices (id TEXT PRIMARY KEY, data TEXT NOT NULL)");
    this.sql.exec("CREATE TABLE IF NOT EXISTS push_receipts (device TEXT NOT NULL, notice TEXT NOT NULL, PRIMARY KEY(device, notice))");
  }

  private read<T>(key: string): T | undefined {
    const row = this.sql.exec<{ data: string }>("SELECT data FROM preferences WHERE name = ?", key).toArray()[0];
    return row ? JSON.parse(row.data) as T : undefined;
  }
  private write(key: string, value: unknown) {
    this.sql.exec("INSERT OR REPLACE INTO preferences VALUES (?, ?)", key, JSON.stringify(value));
  }
  private rows(): StoredNotice[] {
    return this.sql.exec<{ data: string }>("SELECT data FROM notices").toArray().map(row => JSON.parse(row.data));
  }
  private save(item: StoredNotice) {
    this.sql.exec("INSERT OR REPLACE INTO notices VALUES (?, ?)", item.id, JSON.stringify(item));
  }
  private get(id: string): StoredNotice | undefined {
    const row = this.sql.exec<{ data: string }>("SELECT data FROM notices WHERE id = ?", id).toArray()[0];
    return row ? JSON.parse(row.data) as StoredNotice : undefined;
  }
  preferences() { return this.read<NotificationPrefs>("preferences") ?? defaultNotificationPrefs; }
  setPreferences(prefs: NotificationPrefs) { this.write("preferences", prefs); }
  reports() { return this.read<ReportAvailable[]>("reports") ?? []; }
  setReports(reports: ReportAvailable[]) { this.write("reports", reports); }
  private pushKeys() {
    const existing = this.read<VapidKeys>("vapid");
    if (existing) return existing;
    const keys = generatePushKeys();
    this.write("vapid", keys);
    return keys;
  }
  pushKey() { return this.pushKeys().publicKey; }
  hasDevices() { return this.sql.exec("SELECT id FROM devices LIMIT 1").toArray().length > 0; }
  setDevice(id: string, subscription: Device["subscription"] | null) {
    if (!subscription) {
      this.sql.exec("DELETE FROM devices WHERE id = ?", id);
      this.sql.exec("DELETE FROM push_receipts WHERE device = ?", id);
      return;
    }
    // One browser subscription can only have one delivery queue within this account.
    const devices = this.devices();
    const previous = devices.find(device => device.subscription.endpoint === subscription.endpoint);
    if (previous?.id === id) {
      this.sql.exec("UPDATE devices SET data = ? WHERE id = ?", JSON.stringify({ ...previous, subscription }), id);
      return;
    }
    if (previous) this.setDevice(previous.id, null);
    if (devices.length >= 8 && !previous && !devices.some(device => device.id === id)) return false;
    const device = { id, subscription, enabledAt: new Date().toISOString() };
    this.sql.exec("DELETE FROM push_receipts WHERE device = ?", id);
    this.sql.exec("INSERT OR REPLACE INTO devices VALUES (?, ?)", id, JSON.stringify(device));
    return true;
  }
  private devices(): Device[] {
    return this.sql.exec<{ data: string }>("SELECT data FROM devices").toArray().map(row => JSON.parse(row.data));
  }

  reconcile(items: Notice[], unavailable: NotificationGroup[], started: number, now: string) {
    if (started < (this.read<number>("sourceTime") ?? 0)) return false;
    this.ctx.storage.transactionSync(() => {
      this.write("sourceTime", started);
      const fresh = new Set(items.map(item => item.id));
      const prefs = this.preferences();
      for (const item of items) {
        const previous = this.get(item.id);
        if (!previous && item.at > now) continue;
        this.save({ ...previous, ...item, firstSeen: previous?.firstSeen ?? now, goneAt: undefined });
      }
      for (const item of this.rows()) {
        if (!fresh.has(item.id) && !unavailable.includes(item.group) && item.group !== "resumen" &&
            prefs.groups.includes(item.group) && !item.goneAt) {
          this.save({ ...item, goneAt: now, snoozedUntil: undefined, lease: undefined });
        }
      }
      const day = argentinaDay(new Date(now));
      const at = localUtc(day, prefs.digestTime);
      const digestId = `resumen:${day}`;
      const pending = this.rows().filter(item => item.group !== "resumen" && prefs.groups.includes(item.group) && isPending(item, now));
      if (prefs.digest && at <= now && pending.length) {
        const previous = this.get(digestId);
        const count = new Set(pending.map(item => item.group)).size;
        this.save({ ...previous, id: digestId, group: "resumen", title: "Resumen diario",
          detail: `${pending.length} avisos pendientes en ${count} secciones`, at, firstSeen: previous?.firstSeen ?? now, goneAt: undefined });
      }
      for (const item of this.rows()) {
        if (item.group === "resumen" && !item.goneAt &&
            (item.id !== digestId || (!pending.length && !unavailable.length))) {
          this.save({ ...item, goneAt: now, snoozedUntil: undefined, lease: undefined });
        }
      }
      // A dated daily summary cannot return after its retention window.
      const cutoff = new Date(Date.parse(now) - 45 * 86400000).toISOString();
      this.sql.exec(`DELETE FROM notices WHERE json_extract(data, '$.group') = 'resumen' AND json_extract(data, '$.at') < ?`, cutoff);
      this.sql.exec("DELETE FROM push_receipts WHERE notice NOT IN (SELECT id FROM notices)");
    });
    return true;
  }

  list(now: string, includeWallets: boolean) {
    const prefs = this.preferences();
    return this.rows().filter(item => item.group === "resumen" ? prefs.digest : prefs.groups.includes(item.group))
      .filter(item => includeWallets || !item.accountId)
      .filter(item => item.at <= now || item.goneAt || item.archivedAt)
      .sort((a, b) => b.firstSeen.localeCompare(a.firstSeen) || b.at.localeCompare(a.at))
      .map(item => publicNotice(item, now));
  }
  edit({ avisoId, accion, hastaUTC }: NoticeEdit, now: string) {
    const item = this.get(avisoId);
    if (!item || item.goneAt || item.at > now) return null;
    if (accion === "postergar" && (!hastaUTC || hastaUTC <= now || Date.parse(hastaUTC) > Date.parse(now) + 30 * 86400000)) return null;
    if (accion === "leer") item.readAt ??= now;
    if (accion === "no_leido") delete item.readAt;
    if (accion === "postergar") {
      if (item.archivedAt) return null;
      if (item.snoozedUntil !== hastaUTC) {
        item.snoozedUntil = hastaUTC;
        delete item.agentSentAt;
        delete item.pushedAt;
        delete item.pushingUntil;
        delete item.lease;
        this.sql.exec("DELETE FROM push_receipts WHERE notice = ?", item.id);
      }
    }
    if (accion === "archivar") { item.archivedAt ??= now; delete item.lease; }
    if (accion === "reactivar") { delete item.snoozedUntil; delete item.archivedAt; }
    this.save(item);
    return publicNotice(item, now);
  }

  ready(now: string, deliveryId?: string, unavailable: NotificationGroup[] = [], tasksOnly = false) {
    const prefs = this.preferences();
    const ready = this.rows().filter(item => isPending(item, now) && !item.agentSentAt && !item.pushedAt &&
      (!item.pushingUntil || item.pushingUntil <= now) && (!item.taskDelivered || item.snoozedUntil) &&
      !unavailable.includes(item.group) && (!tasksOnly || item.group === "tareas") &&
      (item.group === "resumen" ? prefs.digest : prefs.groups.includes(item.group)) &&
      (!item.lease || item.lease.until <= now || item.lease.id === deliveryId))
      .sort((a, b) => a.at.localeCompare(b.at)).slice(0, 50);
    if (deliveryId) {
      const until = new Date(Date.parse(now) + maxLeaseMs).toISOString();
      for (const item of ready) this.save({ ...item, lease: { id: deliveryId, until } });
    }
    return ready.map(item => publicNotice(item, now));
  }
  confirm(id: string, now: string, deliveryId?: string) {
    const item = this.get(id);
    if (!item) return null;
    if (item.agentSentAt || item.taskDelivered && !item.snoozedUntil) return true;
    if (item.pushedAt || item.pushingUntil && item.pushingUntil > now ||
      !isPending(item, now) || (deliveryId ? item.lease?.id !== deliveryId :
      item.group !== "tareas" || Boolean(item.lease && item.lease.until > now))) return null;
    this.save({ ...item, agentSentAt: now, lease: undefined });
    return true;
  }

  async push(now: string, unavailable: NotificationGroup[]) {
    const lock = this.read<string>("pushUntil");
    if (lock && lock > now) return;
    const pushUntil = new Date(Date.parse(now) + 30_000).toISOString();
    this.write("pushUntil", pushUntil);
    const prefs = this.preferences();
    const items = this.rows().filter(item => isPending(item, now) && !item.agentSentAt && (!item.taskDelivered || item.snoozedUntil) &&
      (!item.lease || item.lease.until <= now) && !unavailable.includes(item.group) &&
      (item.group === "resumen" ? prefs.digest : prefs.groups.includes(item.group)));
    const reserved = new Set<string>();
    try {
      await Promise.all(this.devices().map(async device => {
      const sent = new Set(this.sql.exec<{ notice: string }>("SELECT notice FROM push_receipts WHERE device = ?", device.id)
        .toArray().map(row => row.notice));
      const undelivered = items.filter(item => !sent.has(item.id) && visibleSince(item) >= device.enabledAt);
      if (!undelivered.length) return;
      for (const item of undelivered) {
        reserved.add(item.id);
        this.save({ ...item, pushingUntil: pushUntil });
      }
      try {
        const sent = await sendPrivatePush(device.subscription, this.pushKeys());
        if (sent.expired) this.setDevice(device.id, null);
        if (sent.accepted) this.ctx.storage.transactionSync(() => {
          for (const item of undelivered) {
            const current = this.get(item.id);
            if (!current || current.snoozedUntil !== item.snoozedUntil || current.pushingUntil !== pushUntil) continue;
            this.sql.exec("INSERT OR IGNORE INTO push_receipts VALUES (?, ?)", device.id, item.id);
            this.save({ ...current, pushedAt: now });
          }
        });
      } catch {
        // Leave deliveries pending. The next scheduled run retries them.
        console.warn("[notificaciones] No se pudo entregar un aviso push.");
      }
      }));
    } finally {
      for (const id of reserved) {
        const item = this.get(id);
        if (item?.pushingUntil === pushUntil) this.save({ ...item, pushingUntil: undefined });
      }
      if (this.read("pushUntil") === pushUntil) this.sql.exec("DELETE FROM preferences WHERE name = 'pushUntil'");
    }
  }
}

function isPending(item: StoredNotice, now: string) {
  return item.at <= now && !item.goneAt && !item.archivedAt && (!item.snoozedUntil || item.snoozedUntil <= now);
}
function visibleSince(item: StoredNotice) { return item.snoozedUntil || item.firstSeen; }

function publicNotice(item: StoredNotice, now: string) {
  const { goneAt, archivedAt, readAt, snoozedUntil, agentSentAt, pushedAt, pushingUntil: _pushing,
    lease: _lease, taskDelivered, ...notice } = item;
  return { ...notice, readAt: readAt ?? "", resolvedAt: goneAt ?? "",
    archivedAt: archivedAt ?? "", snoozedUntil: snoozedUntil && snoozedUntil > now ? snoozedUntil : "",
    deliveryKey: snoozedUntil ? JSON.stringify([item.id, snoozedUntil]) : item.id,
    confirmed: Boolean(agentSentAt || pushedAt || taskDelivered && !snoozedUntil) };
}

export function notificationHome(env: Env, userId: string) {
  return env.HOUSEHOLD_NOTIFICATIONS.getByName(JSON.stringify([env.SPREADSHEET_ID, "hogar", userId]));
}
const reportsHome = (env: Env) => env.HOUSEHOLD_NOTIFICATIONS.getByName(JSON.stringify([env.SPREADSHEET_ID, "reportes-hogar"]));

export async function refreshNotices(env: Env, user: SessionUser, now = new Date()) {
  const home = notificationHome(env, user.userId);
  const [prefs, reports] = await Promise.all([home.preferences(), user.role === "superadmin" ? reportsHome(env).reports() : []]);
  const collection = await collectNotices(env, user, prefs, reports, now);
  await home.reconcile(collection.items, collection.unavailable, now.getTime(), now.toISOString());
  return { home, prefs, ...collection, now: now.toISOString() };
}

export async function updateNotice(env: Env, user: SessionUser, edit: NoticeEdit) {
  const { home, now, unavailable } = await refreshNotices(env, user);
  const current = (await home.list(now, user.role === "superadmin")).find(item => item.id === edit.avisoId);
  if (!current || unavailable.includes(current.group)) throw new AppError("validate", "Ese aviso no está disponible.", undefined, 409);
  const item = await home.edit(edit, now);
  if (!item) throw new AppError("validate", "El aviso cambió o la acción no está disponible.", undefined, 409);
  return item;
}

export async function updateAvailableReports(env: Env, at: Date) {
  const home = reportsHome(env);
  const reports = await home.reports();
  for (const account of paymentAccounts) {
    try {
      const { reports: [latest] } = await listMercadoPagoReports(env, account.id);
      const date = latest?.endDate ?? "";
      const day = !date || z.iso.date().safeParse(date).success ? date : argentinaDay(new Date(date));
      const index = reports.findIndex(report => report.accountId === account.id);
      if (index >= 0) reports.splice(index, 1);
      if (day && day <= argentinaDay(at)) reports.push({ accountId: account.id, day });
    } catch {
      console.warn("[notificaciones] No se pudo revisar la disponibilidad de reportes.");
    }
  }
  await home.setReports(reports);
}

export async function deliverHouseholdPush(env: Env) {
  const sources = await prefetchSheets(env, [APP_USER_SHEET_NAME]);
  for (const user of (await listAppUsers(sources)).filter(user => user.active)) {
    try {
      if (!await notificationHome(env, user.userId).hasDevices()) continue;
      const { home, now, unavailable } = await refreshNotices(env, user);
      await home.push(now, unavailable);
    } catch {
      console.warn("[notificaciones] Se reintentará la revisión programada de avisos.");
    }
  }
}

export const validNoticeGroups = notificationGroups;
export const noticeZone = taskZone;
