import { Hono } from "hono";
import { bodyLimit } from "hono/body-limit";
import { z } from "zod";
import { noticeEdit, noticeZone, notificationHome, refreshNotices, updateNotice } from "./notifications";
import { notificationPrefs } from "./notification-sources";
import { pushDeviceId, pushSubscription } from "./notification-push";
import type { Env, SessionUser } from "./types";

export const notificationApi = new Hono<{ Bindings: Env; Variables: { sessionUser: SessionUser } }>();
const deviceInput = z.strictObject({ deviceId: pushDeviceId, subscription: pushSubscription.nullable() });

notificationApi.use("*", bodyLimit({ maxSize: 8192 }), async (c, next) => {
  if (!c.get("sessionUser")) return c.json({ error: "Necesitás iniciar sesión." }, 401);
  const origin = c.req.header("Origin");
  if (origin && origin !== new URL(c.req.url).origin) return c.json({ error: "Origen no permitido." }, 403);
  c.header("Cache-Control", "private, no-store");
  await next();
});

notificationApi.get("/", async (c) => {
  const user = c.get("sessionUser");
  const { home, prefs, now, unavailable } = await refreshNotices(c.env, user);
  const items = await home.list(now, user.role === "superadmin");
  const cutoff = new Date(Date.parse(now) - 30 * 86400000).toISOString();
  return c.json({ items: items.filter(item => !item.resolvedAt || item.resolvedAt >= cutoff).slice(0, 400), preferences: prefs,
    unavailable, zone: noticeZone, now });
});

notificationApi.patch("/", async (c) => {
  const edit = noticeEdit.safeParse(await c.req.json().catch(() => null));
  if (!edit.success) return c.json({ error: "Revisá la acción del aviso." }, 400);
  return c.json(await updateNotice(c.env, c.get("sessionUser"), edit.data));
});

notificationApi.put("/preferences", async (c) => {
  const parsed = notificationPrefs.safeParse(await c.req.json().catch(() => null));
  if (!parsed.success) return c.json({ error: "Revisá las preferencias." }, 400);
  const preferences = { ...parsed.data, groups: [...new Set(parsed.data.groups)] };
  await notificationHome(c.env, c.get("sessionUser").userId).setPreferences(preferences);
  return c.json(preferences);
});

notificationApi.get("/push", async (c) => {
  const home = notificationHome(c.env, c.get("sessionUser").userId);
  return c.json({ publicKey: await home.pushKey() });
});

notificationApi.put("/push", async (c) => {
  const input = deviceInput.safeParse(await c.req.json().catch(() => null));
  if (!input.success) return c.json({ error: "El navegador no devolvió una suscripción válida." }, 400);
  const user = c.get("sessionUser");
  const { deviceId, subscription } = input.data;
  const home = notificationHome(c.env, user.userId);
  if (subscription) await refreshNotices(c.env, user);
  const stored = await home.setDevice(deviceId, subscription);
  if (stored === false) return c.json({ error: "Ya hay ocho dispositivos habilitados para esta cuenta." }, 409);
  return c.json({ enabled: Boolean(subscription) });
});
