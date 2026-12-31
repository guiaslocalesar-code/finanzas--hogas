import webpush, { type PushSubscription, type VapidKeys } from "web-push";
import { z } from "zod";

const pushHosts = new Set(["fcm.googleapis.com", "updates.push.services.mozilla.com", "web.push.apple.com"]);
const allowedEndpoint = (value: string) => {
  try {
    const url = new URL(value);
    return url.protocol === "https:" && !url.username && !url.password && !url.port && !url.hash &&
      (pushHosts.has(url.hostname) || url.hostname.endsWith(".push.apple.com") || url.hostname.endsWith(".notify.windows.com"));
  } catch {
    return false;
  }
};

export const pushSubscription = z.strictObject({
  endpoint: z.string().max(1500).refine(allowedEndpoint),
  expirationTime: z.number().nullable().optional(),
  keys: z.strictObject({ p256dh: z.base64url().length(87), auth: z.base64url().length(22) })
});
export const pushDeviceId = z.uuid();
export const generatePushKeys = () => webpush.generateVAPIDKeys();

export async function sendPrivatePush(subscription: PushSubscription, keys: VapidKeys) {
  const request = webpush.generateRequestDetails(subscription, JSON.stringify({ version: 1 }), {
    TTL: 15 * 60, urgency: "normal", topic: "finanzas-hogar",
    vapidDetails: { subject: "https://afinanzas-hogar-worker.guiaslocalesar.workers.dev/", ...keys }
  });
  const response = await fetch(request.endpoint, {
    method: request.method, headers: new Headers(Object.entries(request.headers).map(([key, value]): [string, string] => [key, String(value)])),
    body: Uint8Array.from(request.body ?? []), redirect: "manual", signal: AbortSignal.timeout(12000)
  });
  await response.body?.cancel();
  return { accepted: response.ok, expired: response.status === 404 || response.status === 410 };
}
