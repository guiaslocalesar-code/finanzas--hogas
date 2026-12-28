import { AuthorizationError, OAuthAuthorizationServer, OAuthResourceServer, insufficientScope } from "@cloudflare/workers-oauth-provider";
import { html } from "hono/html";
import { handleAgentRequest } from "./agent";
import { getAppUserById } from "./finance-modules";
import type { Env, SessionUser } from "./types";

const issuer = "https://afinanzas-hogar-worker.guiaslocalesar.workers.dev";
const resource = issuer + "/mcp/cabeza";
const authorizeEndpoint = issuer + "/oauth/authorize";
const scope = "finanzas:gestionar";
const authorization = new OAuthAuthorizationServer<Env>({
  issuer,
  authorizeEndpoint,
  resources: [resource],
  scopesSupported: [scope],
  clientRegistrationEndpoint: issuer + "/oauth/register",
  refreshTokenTTL: 60 * 60 * 24 * 30,
  clientRegistrationCallback({ clientMetadata }) {
    const redirects = clientMetadata.redirect_uris;
    if (!Array.isArray(redirects) || !redirects.length || !redirects.every(isChatGptCallback)) {
      return { code: "invalid_redirect_uri", description: "La conexión requiere una URL de retorno de ChatGPT." };
    }
  }
});

function isChatGptCallback(value: unknown): boolean {
  if (typeof value !== "string") return false;
  try {
    const url = new URL(value);
    return url.origin === "https://chatgpt.com" && !url.username && !url.password && !url.search && !url.hash &&
      (url.pathname === "/connector_platform_oauth_redirect" || /^\/connector\/oauth\/[a-z0-9_-]+$/i.test(url.pathname));
  } catch {
    return false;
  }
}

const protectedMcp = new OAuthResourceServer<Env, { userId: string }>({
  resourceMetadata: { resource, authorization_servers: [issuer] },
  requiredScopes: [scope],
  validateToken: (env) => (audience, token) => authorization.validateToken(audience, token, env),
  handler: {
    async fetch(request, env, ctx) {
      if (new URL(request.url).pathname !== "/mcp/cabeza") return new Response(null, { status: 404 });
      if (!ctx.auth.scope?.includes(scope)) return insufficientScope(ctx.auth, [scope]);
      const origin = request.headers.get("Origin");
      if (origin && origin !== issuer && origin !== "https://chatgpt.com") return new Response(null, { status: 403 });
      if (request.method !== "POST") return new Response(null, { status: 405, headers: { Allow: "POST" } });
      const member = await getAppUserById(env, ctx.props.userId);
      if (!member?.active || member.role !== "superadmin") return new Response(null, { status: 403 });
      const response = await handleAgentRequest(request, env, member.userId);
      response.headers.set("Cache-Control", "private, no-store");
      return response;
    }
  }
});

export function handleFinanzasOAuth(request: Request, env: Env, ctx: ExecutionContext) {
  if (!env.OAUTH_KV) return Promise.resolve(new Response(null, { status: 503 }));
  const path = new URL(request.url).pathname;
  if (path === "/mcp/cabeza" || path === "/.well-known/oauth-protected-resource/mcp/cabeza" ||
      path === "/.well-known/oauth-protected-resource") {
    return protectedMcp.fetch(request, env, ctx);
  }
  return authorization.fetch(request, env, ctx);
}

async function page(content: ReturnType<typeof html>, headers?: Headers, status = 200) {
  const output = new Headers(headers);
  output.set("Content-Type", "text/html; charset=utf-8");
  output.set("Cache-Control", "no-store");
  output.set("Referrer-Policy", "no-referrer");
  output.set("X-Frame-Options", "DENY");
  if (!output.has("Content-Security-Policy")) {
    output.set("Content-Security-Policy", "default-src 'none'; frame-ancestors 'none'; form-action 'self'");
  }
  return new Response(String(await html`<!doctype html><html lang="es-AR"><head><meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1"><title>Finanzas Hogar</title>
    </head><body><main>${await content}</main></body></html>`), { status, headers: output });
}

export async function authorizeCabeza(request: Request, env: Env, user: SessionUser | null) {
  if (!env.OAUTH_KV) return page(html`<h1>Conexión no disponible</h1>`, undefined, 503);
  if (user?.role !== "superadmin") {
    return page(html`<h1>Conectá Cabeza a Finanzas Hogar</h1>
      <p><a href="/" target="_blank" rel="noopener noreferrer">Abrí Finanzas Hogar e ingresá como administrador</a>.</p>
      <p>Volvé a esta pestaña y recargala para autorizar la conexión.</p>`, undefined, 403);
  }
  const oauth = authorization.getOAuthApi(env);
  try {
    if (request.method === "GET") {
      const authRequest = await oauth.parseAuthRequest(request);
      if (!isChatGptCallback(authRequest.redirectUri) || authRequest.codeChallengeMethod !== "S256" || !authRequest.codeChallenge) {
        return page(html`<h1>Solicitud de conexión inválida</h1>`, undefined, 400);
      }
      const details = await oauth.describeConsent(authRequest);
      const consent = await oauth.beginConsent(authRequest);
      return page(html`<h1>Autorizá la conexión con Cabeza</h1>
        <p><strong>${details.clientName}</strong> podrá consultar y guardar movimientos, clasificaciones, tarjetas, presupuestos y tus tareas personales (incluye eliminar tareas y consultar avisos) en Finanzas Hogar.</p>
        <p>La autorización se enviará a <strong>${details.redirectHost}</strong>.</p>
        <form method="post" action="/oauth/authorize">
          <input type="hidden" name="handle" value="${consent.handle}">
          <button name="decision" value="approve">Autorizar lectura y escritura</button>
          <button name="decision" value="deny">Cancelar</button>
        </form>`, consent.headers);
    }
    if (request.headers.get("Origin") !== issuer) return new Response(null, { status: 403 });
    const form = await request.formData();
    const handle = String(form.get("handle") ?? "");
    if (form.get("decision") !== "approve") {
      const denied = await oauth.denyConsent(request, handle);
      return new Response(null, { status: 303, headers: denied.headers });
    }
    const approved = await oauth.approveConsent(request, handle, { scope: [scope] });
    const { redirectTo } = await oauth.completeAuthorization({
      request: approved.request, userId: user.userId, metadata: {},
      scope: [scope], props: { userId: user.userId }
    });
    approved.headers.set("Location", redirectTo);
    return new Response(null, { status: 303, headers: approved.headers });
  } catch (error) {
    if (error instanceof AuthorizationError) {
      return page(html`<h1>No se pudo autorizar la conexión</h1><p>Volvé a iniciar la conexión desde Complementos.</p>`, undefined, 400);
    }
    throw error;
  }
}
