import { DurableObject } from "cloudflare:workers";
import { Hono } from "hono";
import { bodyLimit } from "hono/body-limit";
import { z } from "zod";
import type { Env, SessionUser } from "./types";

const envelopeSchema = z.strictObject({
  version: z.literal(1),
  salt: z.base64url().length(22),
  iv: z.base64url().length(16),
  ciphertext: z.base64url().min(22).max(180000)
});
const saveSchema = z.strictObject({
  owner: z.string().min(1).max(200),
  revision: z.number().int().min(0).lt(Number.MAX_SAFE_INTEGER),
  sealed: envelopeSchema
});
type Envelope = z.infer<typeof envelopeSchema>;
type VaultState = { revision: number; sealed: Envelope | null };

export class HouseholdVault extends DurableObject<Env> {
  async read(): Promise<VaultState> {
    return await this.ctx.storage.get<VaultState>("vault") ?? { revision: 0, sealed: null };
  }

  async save(revision: number, sealed: Envelope) {
    return this.ctx.storage.transaction(async transaction => {
      const current = await transaction.get<VaultState>("vault") ?? { revision: 0, sealed: null };
      if (revision !== current.revision) {
        const record = current.sealed;
        return record && current.revision === revision + 1 &&
          record.version === sealed.version && record.salt === sealed.salt &&
          record.iv === sealed.iv && record.ciphertext === sealed.ciphertext ? current.revision : null;
      }
      if (current.sealed && current.sealed.salt !== sealed.salt) return null;
      const next = revision + 1;
      await transaction.put("vault", { revision: next, sealed });
      return next;
    });
  }
}

export const vaultApi = new Hono<{ Bindings: Env; Variables: { sessionUser: SessionUser } }>();

vaultApi.use("*", async (c, next) => {
  c.header("Cache-Control", "private, no-store");
  c.header("X-Content-Type-Options", "nosniff");
  if (!c.get("sessionUser")) return c.json({ error: "Necesitás iniciar sesión." }, 401);
  await next();
});

vaultApi.get("/", async (c) => {
  const owner = c.get("sessionUser").userId;
  const vault = c.env.HOUSEHOLD_VAULT.getByName(JSON.stringify([c.env.SPREADSHEET_ID, owner]));
  return c.json({ owner, ...await vault.read() });
});

vaultApi.put("/", bodyLimit({ maxSize: 182000 }), async (c) => {
  if (c.req.header("Origin") !== new URL(c.req.url).origin) return c.json({ error: "Origen inválido." }, 403);
  if (c.req.header("Content-Type")?.split(";", 1)[0].trim().toLowerCase() !== "application/json") {
    return c.json({ error: "La caja requiere JSON." }, 415);
  }
  const parsed = saveSchema.safeParse(await c.req.json().catch(() => null));
  const owner = c.get("sessionUser").userId;
  if (!parsed.success) return c.json({ error: "El contenido cifrado no es válido o supera el límite de la caja." }, 400);
  if (parsed.data.owner !== owner) return c.json({ error: "La sesión cambió. Volvé a abrir la caja." }, 403);
  const vault = c.env.HOUSEHOLD_VAULT.getByName(JSON.stringify([c.env.SPREADSHEET_ID, owner]));
  const revision = await vault.save(parsed.data.revision, parsed.data.sealed);
  if (revision === null) return c.json({ error: "La caja cambió en otro dispositivo. Volvé a desbloquearla antes de guardar." }, 409);
  return c.json({ revision });
});
