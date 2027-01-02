import { Hono, type Context } from "hono";
import { bearerAuth } from "hono/bearer-auth";
import { bodyLimit } from "hono/body-limit";
import { deleteCookie, getCookie, setCookie } from "hono/cookie";
import { HTTPException } from "hono/http-exception";
import { z } from "zod";
import { createSessionToken, SESSION_COOKIE_NAME, sessionMaxAgeSeconds, verifySessionToken } from "./lib/auth";
import { runParserSmokeTests } from "./lib/pdf-statements";
import { paymentAccounts, validatePaymentAccount } from "./lib/payment-accounts";
import {
  listMercadoPagoReports, maxMercadoPagoRequestBytes, mercadoPagoAccountInput,
  mercadoPagoCommitInput, mercadoPagoCsvInput, mercadoPagoPreviewInput, previewMercadoPagoImport
} from "./lib/mercado-pago";
import {
  listMercadoPagoInbox, mercadoPagoPreviewWithInbox, presentMercadoPagoInbox
} from "./lib/mercado-pago-inbox";
import { mercadoPagoWriter, mercadoPagoWriteResult, payableWriter } from "./lib/mercado-pago-writes";
import { transactionCategories } from "./lib/categories";
import { patchTask, saveTask, taskCreate, taskId, taskPatch } from "./lib/tasks";
import { notificationApi } from "./lib/notification-api";
import { vaultApi } from "./lib/vault";
import { deliverHouseholdPush, updateAvailableReports } from "./lib/notifications";
export { MercadoPagoWriteCoordinator } from "./lib/mercado-pago-writes";
export { HouseholdNotifications } from "./lib/notifications";
export { HouseholdVault } from "./lib/vault";
import {
  cardClassificationInput, cardImportInput, cardLinkInput, cardMonth, cardPaymentInput,
  cardRef, cardRequestId, cardUpdateInput, classifyCardLine, confirmCardPayment, getCardWorkspace, getLedgerDashboard,
  importCardLedger, matchCardLine, parseCardInput, reconcileCardLine, updateCardLedger, validateMovementPayment
} from "./lib/card-ledger";
import {
  bootstrapDefaultUsers,
  createAppUser,
  createBusinessReimbursement,
  createCard,
  createCardSummary,
  createBudget,
  createManualInstallment,
  createPersonalGoal,
  debugCardStatement,
  debugUploadCardStatementPdf,
  deleteCard,
  duplicateBudgetsFromMonth,
  getCardStatement,
  getCardStatementDetail,
  getBrandingSettings,
  getAppUserById,
  getInstallmentForecast,
  initializeFinanceModuleSheets,
  listAppUsers,
  listActiveAssignees,
  listAccountsPayable,
  listBusinessReimbursements,
  listBudgets,
  listCardSummaries,
  listCards,
  listInstallmentProjections,
  listInstallments,
  listPersonalGoals,
  listPersonalTasks,
  registerReimbursementPayment,
  summarizeBudgets,
  uploadCardStatementPdf,
  updateAppUser,
  updateBrandingSettings,
  updateBudget,
  updateBusinessReimbursement,
  updateCard,
  updateCardStatement,
  updateInstallmentDetail,
  updatePersonalGoal,
  verifyAppUserCredentials
} from "./lib/finance-modules";
import {
  createTransaction,
  debugSheets,
  deleteTransaction,
  listTransactions,
  prefetchSheets,
  updateTransaction
} from "./lib/sheets";
import type {
  AppErrorStep,
  AppUserRole,
  InstallmentFilters,
  OwnerType,
  ReimbursementStatus,
  CreateTransactionInput,
  Env,
  SessionUser,
  TransactionType,
  UpdateTransactionInput
} from "./lib/types";
import {
  APP_SETTINGS_SHEET_NAME,
  APP_USER_SHEET_NAME,
  ACCOUNTS_PAYABLE_SHEET_NAME,
  AppError,
  BUDGET_SHEET_NAME,
  BUSINESS_REIMBURSEMENT_SHEET_NAME,
  CARD_SHEET_NAME,
  CARD_SUMMARY_SHEET_NAME,
  DEFAULT_HEADERS,
  INSTALLMENT_DETAIL_SHEET_NAME,
  PERSONAL_GOAL_KINDS,
  SHEET_NAME
} from "./lib/types";

const app = new Hono<{ Bindings: Env; Variables: { sessionUser: SessionUser } }>();

function cardWriteEnv(c: Context<{ Bindings: Env; Variables: { sessionUser: SessionUser } }>): Env {
  return { ...c.env, cardAuditActor: "app:" + c.get("sessionUser").userId };
}

app.get("/", async (c) => {
  return c.env.ASSETS.fetch(new URL("/index.html", c.req.url));
});

app.get("/contrasenas", async (c) => {
  const html = await c.env.ASSETS.fetch(new URL("/contrasenas", c.req.url));
  const response = new Response(html.body, html);
  response.headers.set("Cache-Control", "private, no-store");
  response.headers.set("Content-Security-Policy",
    "default-src 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; base-uri 'none'; frame-ancestors 'none'; form-action 'none'; require-trusted-types-for 'script'");
  response.headers.set("Referrer-Policy", "no-referrer");
  response.headers.set("X-Content-Type-Options", "nosniff");
  return response;
});
app.get("/contrasenas.html", (c) => c.redirect("/contrasenas", 308));

app.on("GET", [
  "/finanzas.css", "/finanzas.js", "/mercado-pago.js", "/tarjetas.js", "/tarjetas.css", "/tareas.js",
  "/avisos.js", "/avisos.css", "/notificaciones-sw.js", "/contrasenas.js", "/contrasenas.css", "/brand-pedidosya.jpg", "/brand-uber.jpg",
  "/card-logos/bna.png", "/card-logos/santander.jpg", "/card-logos/naranja-x.png", "/card-logos/mercado-pago.jpg", "/card-logos/visa.png"
], (c) => c.env.ASSETS.fetch(c.req.raw));

app.get("/health", (c) => {
  return c.json({ ok: true });
});

app.on(["GET", "POST"], "/oauth/authorize", bodyLimit({ maxSize: 8192 }), async (c) => {
  const { authorizeCabeza } = await import("./lib/finanzas-oauth");
  return authorizeCabeza(c.req.raw, c.env, await readSessionUser(c));
});

app.all("/oauth/*", async (c) => {
  const { handleFinanzasOAuth } = await import("./lib/finanzas-oauth");
  return handleFinanzasOAuth(c.req.raw, c.env, c.executionCtx);
});

app.on(["GET", "POST", "DELETE", "OPTIONS"], [
  "/mcp/cabeza",
  "/.well-known/oauth-protected-resource",
  "/.well-known/oauth-protected-resource/mcp/cabeza",
  "/.well-known/oauth-authorization-server"
], async (c) => {
  const { handleFinanzasOAuth } = await import("./lib/finanzas-oauth");
  return handleFinanzasOAuth(c.req.raw, c.env, c.executionCtx);
});

app.use("/mcp", async (c, next) => {
  const token = c.env.DOT_API_TOKEN?.trim();
  if (!token) return c.notFound();

  const origin = c.req.header("Origin");
  if (origin && origin !== new URL(c.req.url).origin) {
    return c.json({ error: "Origin not allowed." }, 403);
  }

  c.header("Cache-Control", "no-store");
  return bearerAuth({ token })(c, next);
});

app.post("/mcp", async (c) => {
  const { handleAgentRequest } = await import("./lib/agent");
  const owner = c.env.DOT_TASK_USER_ID?.trim();
  const member = owner ? await getAppUserById(c.env, owner) : null;
  return handleAgentRequest(c.req.raw, c.env, member?.active && member.role === "superadmin" ? member : undefined);
});

app.on(["GET", "DELETE"], "/mcp", (c) => {
  c.header("Allow", "POST");
  return c.body(null, 405);
});

app.get("/api/auth/session", async (c) => {
  const env = await prefetchSheets(c.env, [APP_USER_SHEET_NAME, APP_SETTINGS_SHEET_NAME]);
  const [users, branding, sessionUser] = await Promise.all([
    listAppUsers(env),
    getBrandingSettings(env),
    readSessionUser(c, env)
  ]);

  return c.json({
    ok: true,
    authenticated: Boolean(sessionUser),
    needsBootstrap: users.length === 0,
    user: sessionUser,
    branding
  });
});

app.post("/api/auth/bootstrap", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const leandroPassword = stringField(payload.leandroPassword);
  const johanaPassword = stringField(payload.johanaPassword);

  if (!leandroPassword || !johanaPassword) {
    return c.json({ error: 'Fields "leandroPassword" and "johanaPassword" are required.' }, 400);
  }

  try {
    const createdUsers = await bootstrapDefaultUsers(c.env, {
      leandroPassword,
      johanaPassword,
      leandroDisplayName: stringField(payload.leandroDisplayName) || "Leandro",
      johanaDisplayName: stringField(payload.johanaDisplayName) || "Johana"
    });
    const superadmin = createdUsers.find((user) => user.role === "superadmin");

    if (!superadmin) {
      throw new Error("Bootstrap did not create a superadmin user.");
    }

    await writeSessionCookie(c, {
      userId: superadmin.userId,
      username: superadmin.username,
      displayName: superadmin.displayName,
      role: superadmin.role
    });

    return c.json({
      ok: true,
      user: {
        userId: superadmin.userId,
        username: superadmin.username,
        displayName: superadmin.displayName,
        role: superadmin.role
      },
      users: createdUsers.map(toPublicUser),
      branding: await getBrandingSettings(c.env)
    });
  } catch (error) {
    const appError = toAppError(error, "validate");
    return c.json({ ok: false, error: appError.message }, appError.status === 409 ? 409 : 400);
  }
});

app.post("/api/auth/login", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const username = stringField(payload.username);
  const password = stringField(payload.password);

  if (!username || !password) {
    return c.json({ error: 'Fields "username" and "password" are required.' }, 400);
  }

  const user = await verifyAppUserCredentials(c.env, username, password);
  if (!user) {
    return c.json({ error: "Invalid credentials." }, 401);
  }

  await writeSessionCookie(c, user);

  return c.json({
    ok: true,
    user,
    branding: await getBrandingSettings(c.env)
  });
});

app.post("/api/auth/logout", async (c) => {
  deleteCookie(c, SESSION_COOKIE_NAME, { path: "/" });
  return c.json({ ok: true });
});

app.use("/api/*", async (c, next) => {
  if (
    c.req.path === "/api/auth/session" ||
    c.req.path === "/api/auth/login" ||
    c.req.path === "/api/auth/logout" ||
    c.req.path === "/api/auth/bootstrap"
  ) {
    await next();
    return;
  }

  const sessionUser = await readSessionUser(c);
  if (!sessionUser) {
    return c.json({ ok: false, error: "AUTH_REQUIRED", message: "Necesitás iniciar sesión." }, 401);
  }

  c.set("sessionUser", sessionUser);
  await next();
});

app.route("/api/notifications", notificationApi);
app.route("/api/vault", vaultApi);

app.use("/debug/*", async (c, next) => {
  const sessionUser = await readSessionUser(c);
  if (!sessionUser) {
    return c.json({ ok: false, error: "AUTH_REQUIRED", message: "Necesitás iniciar sesión." }, 401);
  }

  c.set("sessionUser", sessionUser);
  await next();
});

app.get("/api/overview", async (c) => {
  const month = normalizeYearMonthQuery(c.req.query("yearMonth")) ?? new Date().toISOString().slice(0, 7);
  const env = await prefetchSheets(c.env, [
    SHEET_NAME,
    CARD_SHEET_NAME,
    CARD_SUMMARY_SHEET_NAME,
    INSTALLMENT_DETAIL_SHEET_NAME,
    BUSINESS_REIMBURSEMENT_SHEET_NAME,
    ACCOUNTS_PAYABLE_SHEET_NAME,
    BUDGET_SHEET_NAME,
    APP_USER_SHEET_NAME
  ]);
  const transactions = listTransactions(env);
  const [movements, dashboard, assignees, accountsPayable, budgetSummary] = await Promise.all([
    transactions,
    getLedgerDashboard(env, month),
    listActiveAssignees(env),
    listAccountsPayable(env),
    transactions.then((items) => summarizeBudgets(env, items, month))
  ]);
  c.header("Cache-Control", "private, no-store");
  return c.json({ transactions: movements, categories: transactionCategories(movements),
    dashboard, assignees, accountsPayable, budgetSummary, paymentAccounts });
});

app.get("/api/transactions", async (c) => {
  try {
    const transactions = await listTransactions(c.env);
    return c.json(transactions);
  } catch (error) {
    const appError = toAppError(error, "sheet-read");
    return c.json(
      {
        ok: false,
        step: appError.step,
        error: appError.message,
        details: appError.details ?? null
      },
      { status: appError.status as 400 | 404 | 429 | 500 }
    );
  }
});

app.post("/api/transactions", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const input = validateCreateInput(payload);

  if (!input.ok) {
    return c.json({ error: input.error }, 400);
  }

  if (input.value.assignedUserId && !(await getAppUserById(c.env, input.value.assignedUserId))?.active) {
    return c.json({ error: "La persona asignada no está activa." }, 400);
  }

  const paymentAccount = validatePaymentAccount(payload.paymentAccountId, payload.paymentMethod);
  const transaction = await createTransaction(c.env, {
    ...input.value,
    ...await validateMovementPayment(c.env, paymentAccount.paymentAccountId ? "mercado_pago" : payload.paymentMethod, payload.paymentCardId),
    ...paymentAccount,
    id: Date.now().toString(),
    createdAt: new Date().toISOString()
  });

  return c.json(transaction, 201);
});

app.patch("/api/transactions", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const input = validateUpdateInput(payload);

  if (!input.ok) {
    return c.json({ error: input.error }, 400);
  }

  if (input.value.assignedUserId && !(await getAppUserById(c.env, input.value.assignedUserId))?.active) {
    return c.json({ error: "La persona asignada no está activa." }, 400);
  }

  const paymentAccount = validatePaymentAccount(payload.paymentAccountId, payload.paymentMethod);
  const transaction = await updateTransaction(c.env, {
    ...input.value,
    ...await validateMovementPayment(c.env, paymentAccount.paymentAccountId ? "mercado_pago" : payload.paymentMethod, payload.paymentCardId),
    ...paymentAccount
  });

  if (!transaction) {
    return c.json({ error: "Transaction not found." }, 404);
  }

  return c.json(transaction);
});

app.delete("/api/transactions/:id", async (c) => {
  const id = c.req.param("id").trim();

  if (!id) {
    return c.json({ error: "Transaction id is required." }, 400);
  }

  const deleted = await deleteTransaction(c.env, id);

  if (!deleted) {
    return c.json({ error: "Transaction not found." }, 404);
  }

  return c.json({ ok: true, id });
});

app.get("/debug/sheets", async (c) => {
  try {
    const result = await debugSheets(c.env);
    return c.json({
      ok: true,
      ...result
    });
  } catch (error) {
    const appError = toAppError(error, "sheet-read");
    return c.json(
      {
        ok: false,
        spreadsheetId: c.env.SPREADSHEET_ID ?? "",
        sheetName: SHEET_NAME,
        expectedHeaders: DEFAULT_HEADERS,
        detectedHeaders: [],
        rowCount: 0,
        firstRecord: null,
        step: appError.step,
        error: appError.message,
        details: appError.details ?? null
      },
      { status: appError.status as 400 | 404 | 429 | 500 }
    );
  }
});

app.post("/api/setup/modules", async (c) => {
  const result = await initializeFinanceModuleSheets(c.env);
  return c.json(result);
});

app.get("/api/cards", async (c) => {
  const cards = await listCards(c.env);
  return c.json(cards);
});

app.get("/api/cards/workspace", async (c) => {
  const { period, cards } = parseCardInput(z.object({ period: cardMonth.optional(), cards: z.array(cardRef).max(100).optional() }),
    { period: c.req.query("period"), cards: c.req.queries("card") });
  c.header("Cache-Control", "private, no-store");
  return c.json(await getCardWorkspace(c.env, { cardIds: cards, anchor: period }));
});

app.post("/api/cards/workspace/import", async (c) => c.json(await importCardLedger(cardWriteEnv(c),
  parseCardInput(z.object(cardImportInput), await safeJson(c)))));

app.patch("/api/cards/workspace/statement", async (c) => c.json(await updateCardLedger(cardWriteEnv(c),
  parseCardInput(cardUpdateInput, await safeJson(c)))));

app.patch("/api/cards/workspace/entry", async (c) => c.json(await classifyCardLine(cardWriteEnv(c),
  parseCardInput(cardClassificationInput, await safeJson(c)))));

app.get("/api/cards/workspace/matches/:id", async (c) => c.json(await matchCardLine(c.env,
  parseCardInput(cardRef, c.req.param("id")))));

app.post("/api/cards/workspace/reconcile", async (c) => c.json(await reconcileCardLine(cardWriteEnv(c),
  parseCardInput(cardLinkInput, await safeJson(c)))));

app.post("/api/cards/workspace/payment", async (c) => c.json(await confirmCardPayment(cardWriteEnv(c),
  parseCardInput(cardPaymentInput, await safeJson(c)))));

app.post("/api/cards", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const cardInput = validateCardPayload(payload, false);
  if (!cardInput.ok) {
    return c.json({ error: cardInput.error }, 400);
  }

  const requestId = parseCardInput(cardRequestId.optional(), payload.requestId);
  const card = await createCard(c.env, cardInput.value, requestId);
  return c.json(card, 201);
});

app.patch("/api/cards/:id", async (c) => {
  const payload = await safeJson(c);
  const cardId = c.req.param("id").trim();

  if (!payload || !cardId) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const cardInput = validateCardPayload(payload, true);
  if (!cardInput.ok) {
    return c.json({ error: cardInput.error }, 400);
  }

  const card = await updateCard(c.env, { ...cardInput.value, cardId });

  if (!card) {
    return c.json({ error: "Card not found." }, 404);
  }

  return c.json(card);
});

app.delete("/api/cards/:id", async (c) => {
  const cardId = c.req.param("id").trim();

  if (!cardId) {
    return c.json({ error: "Card id is required." }, 400);
  }

  const deleted = await deleteCard(c.env, cardId);

  if (!deleted) {
    return c.json({ error: "Card not found." }, 404);
  }

  return c.json({ ok: true, cardId });
});

app.get("/api/card-statements", async (c) => {
  const summaries = await listCardSummaries(c.env);
  return c.json(summaries);
});

app.get("/api/card-statements/summary/:id", async (c) => {
  const summaryId = c.req.param("id").trim();
  console.log("[card-statements/summary]", JSON.stringify({ stage: "request", summaryId }));
  const detail = await getCardStatementDetail(c.env, summaryId);

  if (!detail) {
    console.log("[card-statements/summary]", JSON.stringify({ stage: "not-found", summaryId }));
    return c.json(
      {
        ok: false,
        error: "STATEMENT_NOT_FOUND",
        message: "No se encontró el detalle del resumen",
        summaryId
      },
      404
    );
  }

  console.log(
    "[card-statements/summary]",
    JSON.stringify({
      stage: "response",
      summaryId,
      projections: detail.projections.length,
      installmentsDetail: detail.installmentsDetail.length,
      warnings: detail.warnings.length
    })
  );
  return c.json(detail);
});

app.get("/api/card-statements/:id", async (c) => {
  const summaryId = c.req.param("id").trim();
  const summary = await getCardStatement(c.env, summaryId);

  if (!summary) {
    return c.json({ error: "Statement not found." }, 404);
  }

  return c.json(summary);
});

app.post("/api/card-statements/manual", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const statementInput = validateCardStatementPayload(payload, false);
  if (!statementInput.ok) {
    return c.json({ error: statementInput.error }, 400);
  }

  const summary = await createCardSummary(c.env, statementInput.value);
  return c.json(summary, 201);
});

app.post("/api/card-statements/upload", async (c) => {
  console.log("[card-statements/upload]", JSON.stringify({ stage: "endpoint-enter" }));

  try {
    const uploadInput = await parseCardStatementUploadRequest(c);
    console.log(
      "[card-statements/upload]",
      JSON.stringify({
        stage: "request-validated",
        fileName: uploadInput.fileName,
        mimeType: uploadInput.mimeType,
        size: uploadInput.pdfBytes.byteLength,
        cardId: uploadInput.cardId,
        previewOnly: uploadInput.previewOnly
      })
    );

    const result = await uploadCardStatementPdf(c.env, uploadInput);
    return c.json(result, result.summary ? 201 : 200);
  } catch (error) {
    return c.json(buildUploadErrorResponse(error, "parse-pdf"), getErrorStatus(error));
  }
});

app.post("/api/card-statements/pay", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const id = stringField(payload.summaryId);
  const paymentDate = dateField(payload.paymentDate) || new Date().toISOString().slice(0, 10);
  const amount = parseAmount(payload.amount);
  const currency = stringField(payload.currency) || "ARS";
  const requestId = payload.requestId ?? `legacy-payment:${id}:${paymentDate}:${currency}:${amount}`.slice(0, 128);
  return c.json(await confirmCardPayment(cardWriteEnv(c), parseCardInput(cardPaymentInput, {
    id, requestId, amount, date: paymentDate, currency
  })));
});

app.post("/debug/card-statements/upload-test", async (c) => {
  console.log("[card-statements/upload-test]", JSON.stringify({ stage: "endpoint-enter" }));

  try {
    const uploadInput = await parseCardStatementUploadRequest(c);
    const result = await debugUploadCardStatementPdf(c.env, uploadInput);
    return c.json(result);
  } catch (error) {
    return c.json(buildUploadErrorResponse(error, "parse-pdf"), getErrorStatus(error));
  }
});

app.patch("/api/card-statements/:id", async (c) => {
  const payload = await safeJson(c);
  const summaryId = c.req.param("id").trim();

  if (!payload || !summaryId) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const statementInput = validateCardStatementPayload(payload, true);
  if (!statementInput.ok) {
    return c.json({ error: statementInput.error }, 400);
  }

  const summary = await updateCardStatement(c.env, summaryId, statementInput.value);

  if (!summary) {
    return c.json({ error: "Statement not found." }, 404);
  }

  return c.json(summary);
});

app.get("/debug/card-statement/:id", async (c) => {
  const summaryId = c.req.param("id").trim();

  if (!summaryId) {
    return c.json({ error: "Statement id is required." }, 400);
  }

  const result = await debugCardStatement(c.env, summaryId);

  if (!result) {
    return c.json({ error: "Statement not found." }, 404);
  }

  return c.json(result);
});

app.get("/debug/cards", async (c) => {
  const cards = await listCards(c.env);
  return c.json({
    ok: true,
    count: cards.length,
    active: cards.filter((card) => card.active).length,
    cards
  });
});

app.get("/debug/statements", async (c) => {
  const statements = await listCardSummaries(c.env);
  const parserSmoke = runParserSmokeTests({
    visaSantander:
      "SANTANDER RIO VISA RESUMEN DE CUENTA TITULAR DE CUENTA: JUAN PEREZ CIERRE ACTUAL: 12 mar. 26 VENCIMIENTO ACTUAL: 25 mar. 26 SALDO ACTUAL: $ 515.721,14 PAGO MINIMO: $ 60.096,00 Cuotas a vencer Abril/26 123.456,78 Mayo/26 22.000,00",
    visaBna:
      "VISA PLATINUM BANCO NACION TITULAR DE CUENTA: MERCADO LEANDRO EZEQUIEL CIERRE ACTUAL: 12 mar. 26 VENCIMIENTO ACTUAL: 25 mar. 26 SALDO ACTUAL: $ 515.721,14 PAGO MINIMO: $ 60.096,00 Cuotas a vencer Abril/26 54.000,00 Mayo/26 43.210,00",
    mastercardBna:
      "MASTERCARD PLATINUM BANCO NACION Estado de cuenta al: 12-Mar-26 Vencimiento actual: 25-Mar-26 Saldo actual: $ 975.446,16 Pago Minimo: $ 112.510,00 Cuotas a vencer Abril-26 33.000,00 Mayo-26 22.000,00",
    naranjaX:
      "NARANJA X JOHANA LUCIANA ZAMUDIO Tu total a pagar es $608.101,95 y vence el 10/04/26. LA MENOR ENTREGA $351.900,00 El resumen actual cerro el 27/03. El proximo resumen cierra el 27/04, y vence el 10/05. Cuotas futuras Mayo/26 $187.257,30 Junio/26 $56.670,00"
  });
  return c.json({
    ok: true,
    count: statements.length,
    parsedWithWarnings: statements.filter((statement) => statement.parseStatus === "parsed-with-warnings").length,
    parserSmoke,
    statements
  });
});

app.get("/debug/installments", async (c) => {
  const filters = getInstallmentFilters(c);
  const installments = await listInstallments(c.env, filters);
  const projections = await listInstallmentProjections(c.env);
  const forecast = await getInstallmentForecast(c.env, filters);
  return c.json({
    ok: true,
    filters,
    installmentCount: installments.length,
    projectionCount: projections.length,
    forecast,
    installments,
    projections
  });
});

app.get("/debug/reimbursements", async (c) => {
  const reimbursements = await listBusinessReimbursements(c.env);
  return c.json({
    ok: true,
    count: reimbursements.length,
    pending: reimbursements.filter((item) => item.reimbursementStatus === "pending").length,
    partial: reimbursements.filter((item) => item.reimbursementStatus === "partial").length,
    paid: reimbursements.filter((item) => item.reimbursementStatus === "paid").length,
    reimbursements
  });
});

app.get("/api/installments/forecast", async (c) => {
  const forecast = await getInstallmentForecast(c.env, getInstallmentFilters(c));
  return c.json(forecast);
});

app.get("/api/installments", async (c) => {
  const details = await listInstallments(c.env, getInstallmentFilters(c));
  return c.json(details);
});

app.post("/api/installments/manual", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const installmentInput = validateInstallmentPayload(payload, false);
  if (!installmentInput.ok) {
    return c.json({ error: installmentInput.error }, 400);
  }

  const detail = await createManualInstallment(c.env, installmentInput.value);
  return c.json(detail, 201);
});

app.patch("/api/installments/:id", async (c) => {
  const payload = await safeJson(c);
  const installmentId = c.req.param("id").trim();

  if (!payload || !installmentId) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const installmentInput = validateInstallmentPayload(payload, true);
  if (!installmentInput.ok) {
    return c.json({ error: installmentInput.error }, 400);
  }

  const detail = await updateInstallmentDetail(c.env, { ...installmentInput.value, installmentId });

  if (!detail) {
    return c.json({ error: "Installment not found." }, 404);
  }

  return c.json(detail);
});

app.get("/api/reimbursements", async (c) => {
  const reimbursements = await listBusinessReimbursements(c.env);
  return c.json(reimbursements);
});

app.post("/api/reimbursements", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const reimbursementInput = validateReimbursementPayload(payload, false);
  if (!reimbursementInput.ok) {
    return c.json({ error: reimbursementInput.error }, 400);
  }

  const reimbursement = await createBusinessReimbursement(c.env, reimbursementInput.value);
  return c.json(reimbursement, 201);
});

app.patch("/api/reimbursements/:id", async (c) => {
  const payload = await safeJson(c);
  const reimbursementId = c.req.param("id").trim();

  if (!payload || !reimbursementId) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const reimbursementInput = validateReimbursementPayload(payload, true);
  if (!reimbursementInput.ok) {
    return c.json({ error: reimbursementInput.error }, 400);
  }

  const reimbursement = await updateBusinessReimbursement(c.env, {
    ...reimbursementInput.value,
    reimbursementId
  });

  if (!reimbursement) {
    return c.json({ error: "Reimbursement not found." }, 404);
  }

  return c.json(reimbursement);
});

app.post("/api/reimbursements/register-payment", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const reimbursementId = stringField(payload.reimbursementId);
  const paymentAmount = parseAmount(payload.paymentAmount);

  if (!reimbursementId) {
    return c.json({ error: 'Field "reimbursementId" is required.' }, 400);
  }

  if (paymentAmount === null || paymentAmount <= 0) {
    return c.json({ error: 'Field "paymentAmount" must be a valid number greater than zero.' }, 400);
  }

  const reimbursement = await registerReimbursementPayment(c.env, {
    reimbursementId,
    paymentAmount,
    reimbursedDate: dateField(payload.reimbursedDate)
  });

  if (!reimbursement) {
    return c.json({ error: "Reimbursement not found." }, 404);
  }

  return c.json(reimbursement);
});

app.get("/api/cards/dashboard", async (c) => {
  const dashboard = await getLedgerDashboard(c.env, normalizeYearMonthQuery(c.req.query("yearMonth")));
  return c.json(dashboard);
});

app.get("/api/accounts-payable", async (c) => {
  const items = await listAccountsPayable(c.env);
  return c.json(items);
});

app.post("/api/accounts-payable", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  if (!stringField(payload.description) || !dateField(payload.dueDate)) {
    return c.json({ error: 'Fields "description" and "dueDate" are required.' }, 400);
  }

  const amount = parseAmount(payload.amount);
  if (amount === null || amount <= 0) {
    return c.json({ error: 'Field "amount" must be a valid number greater than zero.' }, 400);
  }

  const item = await mercadoPagoWriteResult(payableWriter(c.env).createPayable({ ...payload, amount }));
  return c.json(item, 201);
});

app.patch("/api/accounts-payable/:id", async (c) => {
  const payload = await safeJson(c);
  const id = c.req.param("id").trim();

  if (!payload || !id) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const item = await mercadoPagoWriteResult(payableWriter(c.env).updatePayable(id, payload));

  if (!item) {
    return c.json({ error: "Account payable not found." }, 404);
  }

  return c.json(item);
});

app.post("/api/accounts-payable/pay", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const id = stringField(payload.id);
  const amount = parseAmount(payload.amount);

  if (!id || amount === null || amount <= 0) {
    return c.json({ error: 'Fields "id" and positive "amount" are required.' }, 400);
  }

  const requestId = z.uuid().optional().safeParse(payload.requestId);
  if (!requestId.success) return c.json({ error: "El identificador de pago no es válido." }, 400);
  const payment = await mercadoPagoWriteResult(payableWriter(c.env).payPayable({ id, amount, requestId: requestId.data }));

  if (!payment) {
    return c.json({ error: "Account payable not found." }, 404);
  }

  return c.json({ ok: true, ...payment });
});

app.get("/api/budgets/summary", async (c) => {
  const monthYear =
    normalizeYearMonthQuery(c.req.query("monthYear") ?? c.req.query("yearMonth")) ??
    new Date().toISOString().slice(0, 7);
  const transactions = await listTransactions(c.env);
  const summary = await summarizeBudgets(c.env, transactions, monthYear);
  return c.json(summary);
});

app.get("/api/budgets", async (c) => {
  const monthYear = normalizeYearMonthQuery(c.req.query("monthYear") ?? c.req.query("yearMonth"));
  const budgets = await listBudgets(c.env, monthYear ?? undefined);
  return c.json(budgets);
});

app.post("/api/budgets", async (c) => {
  const payload = await safeJson(c);

  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const monthYear = normalizeYearMonthQuery(stringField(payload.monthYear));
  const monthlyLimit = parseAmount(payload.monthlyLimit);

  if (!stringField(payload.category) || !monthYear || monthlyLimit === null || monthlyLimit < 0) {
    return c.json({ error: 'Fields "category", "monthYear" and "monthlyLimit" are required.' }, 400);
  }

  const budget = await createBudget(c.env, { ...payload, monthYear, monthlyLimit });
  return c.json(budget, 201);
});

app.patch("/api/budgets/:id", async (c) => {
  const payload = await safeJson(c);
  const id = c.req.param("id").trim();

  if (!payload || !id) {
    return c.json({ error: "Invalid request." }, 400);
  }

  const normalizedPayload = {
    ...payload,
    monthYear: "monthYear" in payload ? normalizeYearMonthQuery(stringField(payload.monthYear)) : undefined,
    monthlyLimit: "monthlyLimit" in payload ? parseAmount(payload.monthlyLimit) : undefined
  };
  const budget = await updateBudget(c.env, id, normalizedPayload);

  if (!budget) {
    return c.json({ error: "Budget not found." }, 404);
  }

  return c.json(budget);
});

app.post("/api/budgets/duplicate-previous-month", async (c) => {
  const payload = await safeJson(c);
  const targetMonthYear =
    normalizeYearMonthQuery(payload ? stringField(payload.targetMonthYear ?? payload.monthYear) : "") ??
    new Date().toISOString().slice(0, 7);
  const sourceMonthYear =
    normalizeYearMonthQuery(payload ? stringField(payload.sourceMonthYear) : "") ??
    addMonthsToYearMonth(targetMonthYear, -1);
  const result = await duplicateBudgetsFromMonth(c.env, { sourceMonthYear, targetMonthYear });
  return c.json({ ok: true, ...result });
});

const moneyInput = z.number().min(0).max(1_000_000_000_000).refine(
  (value) => Math.round(value * 100) / 100 === value,
  "Usá hasta dos decimales para los montos."
);
const goalFields = z.object({
  name: z.string().trim().min(1).max(100),
  targetAmount: moneyInput,
  savedAmount: moneyInput,
  spentAmount: moneyInput,
  progressPercent: z.number().int().min(0).max(100),
  completed: z.boolean(),
  targetDate: z.union([z.literal(""), z.iso.date()])
});
const goalCreate = goalFields.extend({
  id: z.uuid(),
  kind: z.enum(PERSONAL_GOAL_KINDS).default("saving"),
  currency: z.enum(["", "ARS", "USD"]).default(""),
  targetAmount: moneyInput.default(0),
  savedAmount: moneyInput.default(0),
  spentAmount: moneyInput.default(0),
  progressPercent: goalFields.shape.progressPercent.default(0),
  completed: z.boolean().default(false),
  targetDate: goalFields.shape.targetDate.default("")
}).strict();
const goalPatch = goalFields.partial().strict().refine((value) => Object.keys(value).length > 0);

app.get("/api/goals", async (c) => {
  c.header("Cache-Control", "private, no-store");
  return c.json(await listPersonalGoals(c.env, c.get("sessionUser").userId));
});

app.post("/api/goals", async (c) => {
  const parsed = goalCreate.safeParse(await safeJson(c));
  if (!parsed.success) return c.json({ error: "Revisá el nombre, los montos y la fecha del objetivo." }, 400);

  const { id, ...values } = parsed.data;
  const { goal, created } = await createPersonalGoal(c.env, c.get("sessionUser").userId, id, values);
  c.header("Cache-Control", "private, no-store");
  return c.json(goal, created ? 201 : 200);
});

app.patch("/api/goals/:id", async (c) => {
  const id = z.uuid().safeParse(c.req.param("id"));
  const parsed = goalPatch.safeParse(await safeJson(c));
  if (!id.success || !parsed.success) return c.json({ error: "Revisá los datos del objetivo." }, 400);

  const goal = await updatePersonalGoal(c.env, c.get("sessionUser").userId, id.data, parsed.data);
  if (!goal) return c.json({ error: "No se encontró el objetivo." }, 404);
  c.header("Cache-Control", "private, no-store");
  return c.json(goal);
});

app.use("/api/tasks", async (c, next) => {
  c.header("Cache-Control", "private, no-store");
  await next();
});

app.get("/api/tasks", async (c) => c.json(await listPersonalTasks(c.env, c.get("sessionUser").userId)));

app.post("/api/tasks", bodyLimit({ maxSize: 8192 }), async (c) => {
  const parsed = taskCreate.safeParse(await safeJson(c));
  if (!parsed.success) return c.json({ error: "Revisá el título, las notas y la fecha de la tarea." }, 400);
  const { id, ...input } = parsed.data;
  const { task, created } = await saveTask(c.env, c.get("sessionUser").userId, id, input);
  return c.json(task, created ? 201 : 200);
});

app.patch("/api/tasks/:id", bodyLimit({ maxSize: 8192 }), async (c) => {
  c.header("Cache-Control", "private, no-store");
  const id = taskId.safeParse(c.req.param("id"));
  const parsed = taskPatch.safeParse(await safeJson(c));
  if (!id.success || !parsed.success) return c.json({ error: "Revisá los datos de la tarea." }, 400);
  const task = await patchTask(c.env, c.get("sessionUser").userId, id.data, parsed.data);
  return task ? c.json(task) : c.json({ error: "No encontré esa tarea." }, 404);
});

app.delete("/api/tasks/:id", async (c) => {
  const id = taskId.safeParse(c.req.param("id"));
  if (!id.success) return c.json({ error: "Identificador inválido." }, 400);
  await patchTask(c.env, c.get("sessionUser").userId, id.data, { deleted: true });
  return c.json({ ok: true });
});

app.get("/api/users", async (c) => {
  const guard = requireSuperadmin(c);
  if (guard) {
    return guard;
  }

  const users = await listAppUsers(c.env);
  return c.json(users.map(toPublicUser));
});

app.post("/api/users", async (c) => {
  const guard = requireSuperadmin(c);
  if (guard) {
    return guard;
  }

  const payload = await safeJson(c);
  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const username = stringField(payload.username);
  const displayName = stringField(payload.displayName);
  const password = stringField(payload.password);
  const role = parseUserRole(payload.role);

  if (!username || !displayName || !password) {
    return c.json({ error: 'Fields "username", "displayName" and "password" are required.' }, 400);
  }

  const user = await createAppUser(c.env, {
    username,
    displayName,
    password,
    role: role ?? "user",
    active: payload.active !== false
  });

  return c.json(toPublicUser(user), 201);
});

app.patch("/api/users/:id", async (c) => {
  const guard = requireSuperadmin(c);
  if (guard) {
    return guard;
  }

  const payload = await safeJson(c);
  const userId = c.req.param("id").trim();

  if (!payload || !userId) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const role = "role" in payload ? parseUserRole(payload.role) : undefined;
  const user = await updateAppUser(c.env, userId, {
    username: "username" in payload ? stringField(payload.username) : undefined,
    displayName: "displayName" in payload ? stringField(payload.displayName) : undefined,
    password: "password" in payload ? stringField(payload.password) : undefined,
    role: role ?? undefined,
    active: "active" in payload ? Boolean(payload.active) : undefined
  });

  if (!user) {
    return c.json({ error: "User not found." }, 404);
  }

  return c.json(toPublicUser(user));
});

app.use("/api/mercado-pago/*", async (c, next) => {
  const guard = requireSuperadmin(c);
  if (guard) return guard;
  const origin = c.req.header("Origin");
  if (origin && origin !== new URL(c.req.url).origin) return c.json({ error: "Origen no permitido." }, 403);
  c.header("Cache-Control", "private, no-store");
  await next();
});

app.get("/api/mercado-pago/reports", async (c) => {
  const account = mercadoPagoAccountInput.safeParse(c.req.query("accountId"));
  if (!account.success) return c.json({ error: "Elegí una cuenta de Mercado Pago." }, 400);
  return c.json(await listMercadoPagoReports(c.env, account.data));
});

app.get("/api/mercado-pago/inbox", async (c) => {
  const filters = z.object({
    accountId: mercadoPagoAccountInput.optional(), page: z.coerce.number().int().min(1).max(1000).default(1)
  }).safeParse(c.req.query());
  if (!filters.success) return c.json({ error: "Revisá la cuenta y la página que elegiste." }, 400);
  const { accountId, page } = filters.data;
  const rows = (await listMercadoPagoInbox(c.env, accountId)).reverse();
  const start = (page - 1) * 30;
  return c.json({ items: rows.slice(start, start + 30).map(presentMercadoPagoInbox), total: rows.length, page, pageSize: 30 });
});

app.use("/api/mercado-pago/import/*", bodyLimit({
  maxSize: maxMercadoPagoRequestBytes,
  onError: (c) => c.json({ error: "El reporte es demasiado grande. Generá un CSV para un período más corto." }, 413)
}));

app.post("/api/mercado-pago/import/account-statement", async (c) => {
  const input = z.object({ accountId: mercadoPagoAccountInput, csv: mercadoPagoCsvInput }).safeParse(await safeJson(c));
  if (!input.success) return c.json({ error: "Elegí el titular y un resumen de cuenta en CSV." }, 400);
  return c.json(await mercadoPagoWriteResult(mercadoPagoWriter(c.env).importStatement(input.data.accountId, input.data.csv)));
});

app.post("/api/mercado-pago/import/preview", async (c) => {
  const input = mercadoPagoPreviewInput.safeParse(await safeJson(c));
  if (!input.success) return c.json({ error: "Elegí una cuenta y un reporte CSV válido." }, 400);
  const preview = await previewMercadoPagoImport(c.env, input.data);
  return c.json({ ...preview, rows: await mercadoPagoPreviewWithInbox(c.env, input.data.accountId, preview.rows) });
});

app.post("/api/mercado-pago/import/commit", async (c) => {
  const input = mercadoPagoCommitInput.safeParse(await safeJson(c));
  if (!input.success) return c.json({ error: "Seleccioná de 1 a 100 movimientos válidos para importar." }, 400);
  return c.json(await mercadoPagoWriteResult(mercadoPagoWriter(c.env).commit(input.data)));
});

app.get("/api/settings", async (c) => {
  const sessionUser = c.get("sessionUser");
  return c.json({
    ok: true,
    user: sessionUser,
    branding: await getBrandingSettings(c.env)
  });
});

app.post("/api/settings/dot-token", (c) => {
  c.header("Cache-Control", "private, no-store");
  const guard = requireSuperadmin(c);
  if (guard) {
    return guard;
  }

  const token = c.env.DOT_API_TOKEN?.trim();
  if (!token) {
    return c.json({ ok: false, error: "La conexión de DOT todavía no está activada." }, 404);
  }

  return c.json({ token });
});

app.get("/api/settings/mcp-status", async (c) => {
  c.header("Cache-Control", "private, no-store");
  const guard = requireSuperadmin(c);
  if (guard) return guard;
  const { checkAgentModules } = await import("./lib/agent");
  return c.json(await checkAgentModules(c.req.url, c.env, c.get("sessionUser")));
});

app.patch("/api/settings/branding", async (c) => {
  const guard = requireSuperadmin(c);
  if (guard) {
    return guard;
  }

  const payload = await safeJson(c);
  if (!payload) {
    return c.json({ error: "Invalid JSON body." }, 400);
  }

  const appName = "appName" in payload ? stringField(payload.appName) : undefined;
  const logoUrl = "logoUrl" in payload ? stringField(payload.logoUrl) : undefined;

  if (logoUrl && logoUrl.length > 45000) {
    return c.json(
      {
        ok: false,
        error: "LOGO_TOO_LARGE",
        message: "El logo es demasiado grande para guardarlo en Google Sheets. Proba con una imagen mas chica."
      },
      400
    );
  }

  const branding = await updateBrandingSettings(c.env, {
    appName,
    logoUrl
  });

  return c.json({ ok: true, branding });
});

app.notFound(async (c) => {
  if (c.req.method === "GET" && !c.req.path.startsWith("/api/")) {
    return c.env.ASSETS.fetch(new URL("/index.html", c.req.url));
  }

  return c.json({ error: "Not found." }, 404);
});

app.onError((error, c) => {
  if (error instanceof HTTPException) return error.getResponse();
  console.error(error);
  const appError = toAppError(error, "parse");
  return c.json(
    {
      ok: false,
      step: appError.step,
      error: appError.message,
      details: appError.details ?? null
    },
    { status: appError.status as 400 | 404 | 409 | 429 | 500 }
  );
});

export { app };
export default {
  fetch: app.fetch,
  async scheduled(controller: ScheduledController, env: Env) {
    if (controller.cron === "*/5 * * * *") {
      await deliverHouseholdPush(env);
      return;
    }
    await updateAvailableReports(env, new Date(controller.scheduledTime));
    const { cuentas } = await mercadoPagoWriteResult(mercadoPagoWriter(env).sync(undefined, controller.scheduledTime));
    for (const account of cuentas) {
      if (account.error || account.reportesNoLeidos?.length || account.retiros?.error || account.retiros?.reportesNoLeidos) {
        console.warn("[mercado-pago] La sincronización diaria requiere revisión", {
          accountId: account.cuentaId, error: account.error, unreadableReports: account.reportesNoLeidos?.length,
          withdrawalsError: account.retiros?.error, unreadableWithdrawalReports: account.retiros?.reportesNoLeidos
        });
      }
    }
    if (cuentas.some((account) => account.error)) throw new Error("Falló la sincronización de una cuenta de Mercado Pago.");
  }
};

async function safeJson(c: { req: { json: () => Promise<unknown> } }): Promise<Record<string, unknown> | null> {
  try {
    const payload = await c.req.json();
    return typeof payload === "object" && payload !== null ? (payload as Record<string, unknown>) : null;
  } catch {
    return null;
  }
}

function validateCreateInput(
  payload: Record<string, unknown>
): { ok: true; value: CreateTransactionInput } | { ok: false; error: string } {
  const type = parseTransactionType(payload.type);
  const amount = parseAmount(payload.amount);

  if (!type) {
    return { ok: false, error: 'Field "type" must be "income" or "expense".' };
  }

  if (amount === null) {
    return { ok: false, error: 'Field "amount" must be a valid number.' };
  }

  return {
    ok: true,
    value: {
      type,
      amount,
      category: stringField(payload.category),
      title: stringField(payload.title).slice(0, 60),
      description: stringField(payload.description),
      date: dateField(payload.date),
      dueDate: dateField(payload.dueDate),
      assignedUserId: stringField(payload.assignedUserId)
    }
  };
}

function validateUpdateInput(
  payload: Record<string, unknown>
): { ok: true; value: UpdateTransactionInput } | { ok: false; error: string } {
  const id = stringField(payload.id);

  if (!id) {
    return { ok: false, error: 'Field "id" is required.' };
  }

  const value: UpdateTransactionInput = { id };

  if ("type" in payload) {
    const type = parseTransactionType(payload.type);
    if (!type) {
      return { ok: false, error: 'Field "type" must be "income" or "expense".' };
    }
    value.type = type;
  }

  if ("amount" in payload) {
    const amount = parseAmount(payload.amount);
    if (amount === null) {
      return { ok: false, error: 'Field "amount" must be a valid number.' };
    }
    value.amount = amount;
  }

  if ("category" in payload) {
    value.category = stringField(payload.category);
  }

  if ("description" in payload) {
    value.description = stringField(payload.description);
  }

  if ("title" in payload) value.title = stringField(payload.title).slice(0, 60);

  if ("date" in payload) {
    value.date = dateField(payload.date);
  }

  if ("dueDate" in payload) {
    value.dueDate = dateField(payload.dueDate);
  }

  if ("assignedUserId" in payload) {
    value.assignedUserId = stringField(payload.assignedUserId);
  }

  return { ok: true, value };
}

function validateCardPayload(
  payload: Record<string, unknown>,
  partial: boolean
): { ok: true; value: Record<string, unknown> } | { ok: false; error: string } {
  if (!partial && !stringField(payload.issuer)) {
    return { ok: false, error: 'Field "issuer" is required.' };
  }

  if (!partial && !stringField(payload.holder)) {
    return { ok: false, error: 'Field "holder" is required.' };
  }
  const last4 = stringField(payload.last4);
  if (last4 && !/^\d{4}$/.test(last4)) return { ok: false, error: "Ingresá únicamente los últimos cuatro dígitos." };

  const value: Record<string, unknown> = {};
  setIfPresent(value, payload, "issuer", stringField);
  setIfPresent(value, payload, "brand", stringField);
  setIfPresent(value, payload, "bank", stringField);
  setIfPresent(value, payload, "holder", stringField);
  const cardType = stringField(payload.cardType);
  if (cardType && !["credit", "debit", "prepaid"].includes(cardType)) return { ok: false, error: "El tipo de tarjeta debe ser crédito, débito o prepaga." };
  if ("cardType" in payload) value.cardType = cardType;
  setIfPresent(value, payload, "last4", stringField);
  setIfPresent(value, payload, "closeDay", numericField);
  setIfPresent(value, payload, "dueDay", numericField);
  setIfPresent(value, payload, "active", booleanField);
  if ("creditLimit" in payload) {
    const limit = moneyInput.safeParse(payload.creditLimit);
    if (!limit.success) return { ok: false, error: "Ingresá un límite de crédito válido." };
    value.creditLimit = limit.data;
  }

  return { ok: true, value };
}

function validateCardStatementPayload(
  payload: Record<string, unknown>,
  partial: boolean
): { ok: true; value: Record<string, unknown> } | { ok: false; error: string } {
  if (!partial && !stringField(payload.cardId)) {
    return { ok: false, error: 'Field "cardId" is required.' };
  }

  if (!partial && !dateField(payload.dueDate) && !dateField(payload.closingDate)) {
    return { ok: false, error: 'Field "dueDate" or "closingDate" is required.' };
  }

  const value: Record<string, unknown> = {};
  setIfPresent(value, payload, "cardId", stringField);
  setIfPresent(value, payload, "issuer", stringField);
  setIfPresent(value, payload, "brand", stringField);
  setIfPresent(value, payload, "bank", stringField);
  setIfPresent(value, payload, "holder", stringField);
  setIfPresent(value, payload, "fileName", stringField);
  setIfPresent(value, payload, "sourceType", stringField);
  setIfPresent(value, payload, "statementDate", dateField);
  setIfPresent(value, payload, "closingDate", dateField);
  setIfPresent(value, payload, "dueDate", dateField);
  setIfPresent(value, payload, "nextDueDate", dateField);
  setIfPresent(value, payload, "totalAmount", numericField);
  setIfPresent(value, payload, "minimumPayment", numericField);
  setIfPresent(value, payload, "currency", stringField);
  setIfPresent(value, payload, "rawText", stringField);
  setIfPresent(value, payload, "rawDetectedData", rawJsonField);
  setIfPresent(value, payload, "warnings", rawJsonField);
  if ("parseStatus" in payload) {
    value.parseStatus = stringField(payload.parseStatus) || "manual";
  } else if (!partial) {
    value.parseStatus = "manual";
  }

  return { ok: true, value };
}

function validateInstallmentPayload(
  payload: Record<string, unknown>,
  partial: boolean
): { ok: true; value: Record<string, unknown> } | { ok: false; error: string } {
  const amount = numericField(payload.amount);
  const ownerType = parseOwnerType(payload.ownerType);
  const reimbursementStatus = parseReimbursementStatus(payload.reimbursementStatus);

  if (!partial && !stringField(payload.merchant)) {
    return { ok: false, error: 'Field "merchant" is required.' };
  }

  if (!partial && (!amount || amount <= 0)) {
    return { ok: false, error: 'Field "amount" must be a valid number greater than zero.' };
  }

  if (!partial && !dateField(payload.dueDate)) {
    return { ok: false, error: 'Field "dueDate" is required.' };
  }

  if ("ownerType" in payload && !ownerType) {
    return {
      ok: false,
      error: 'Field "ownerType" must be "Leandro", "Johana", "Hogar", "Negocio" or a legacy value.'
    };
  }

  if ("reimbursementStatus" in payload && !reimbursementStatus) {
    return { ok: false, error: 'Field "reimbursementStatus" must be "pending", "partial" or "paid".' };
  }

  const value: Record<string, unknown> = {};
  setIfPresent(value, payload, "summaryId", stringField);
  setIfPresent(value, payload, "cardId", stringField);
  setIfPresent(value, payload, "purchaseDate", dateField);
  setIfPresent(value, payload, "merchant", stringField);
  setIfPresent(value, payload, "installmentNumber", numericField);
  setIfPresent(value, payload, "installmentTotal", numericField);
  if ("amount" in payload) {
    value.amount = amount;
  }
  setIfPresent(value, payload, "dueMonth", stringField);
  setIfPresent(value, payload, "dueDate", dateField);
  if ("ownerType" in payload) {
    value.ownerType = ownerType ?? undefined;
  }
  setIfPresent(value, payload, "businessPercent", numericField);
  setIfPresent(value, payload, "businessAmount", numericField);
  setIfPresent(value, payload, "personalAmount", numericField);
  if ("reimbursementStatus" in payload) {
    value.reimbursementStatus = reimbursementStatus ?? undefined;
  }
  setIfPresent(value, payload, "notes", stringField);

  return { ok: true, value };
}

function validateReimbursementPayload(
  payload: Record<string, unknown>,
  partial: boolean
): { ok: true; value: Record<string, unknown> } | { ok: false; error: string } {
  const reimbursementStatus = parseReimbursementStatus(payload.reimbursementStatus);

  if (!partial && !stringField(payload.concept)) {
    return { ok: false, error: 'Field "concept" is required.' };
  }

  if ("reimbursementStatus" in payload && !reimbursementStatus) {
    return { ok: false, error: 'Field "reimbursementStatus" must be "pending", "partial" or "paid".' };
  }

  const value: Record<string, unknown> = {};
  setIfPresent(value, payload, "sourceType", stringField);
  setIfPresent(value, payload, "sourceId", stringField);
  setIfPresent(value, payload, "cardId", stringField);
  setIfPresent(value, payload, "concept", stringField);
  setIfPresent(value, payload, "totalPaid", numericField);
  setIfPresent(value, payload, "businessAmount", numericField);
  setIfPresent(value, payload, "personalAmount", numericField);
  if ("reimbursementStatus" in payload) {
    value.reimbursementStatus = reimbursementStatus ?? undefined;
  }
  setIfPresent(value, payload, "reimbursementDueDate", dateField);
  setIfPresent(value, payload, "reimbursedAmount", numericField);
  setIfPresent(value, payload, "reimbursedDate", dateField);
  setIfPresent(value, payload, "notes", stringField);

  return { ok: true, value };
}

function getInstallmentFilters(c: {
  req: { query: (name: string) => string | undefined };
}): InstallmentFilters {
  const ownerType = parseOwnerType(c.req.query("ownerType"));
  const reimbursementStatus = parseReimbursementStatus(c.req.query("reimbursementStatus"));

  return {
    cardId: stringField(c.req.query("cardId")),
    ownerType: ownerType ?? undefined,
    reimbursementStatus: reimbursementStatus ?? undefined
  };
}

function parseTransactionType(value: unknown): TransactionType | null {
  return value === "income" || value === "expense" ? value : null;
}

function parseAmount(value: unknown): number | null {
  if (value === null || value === undefined) {
    return null;
  }

  if (typeof value === "string" && value.trim() === "") {
    return null;
  }

  const amount = typeof value === "number" ? value : Number(String(value ?? "").trim());
  return Number.isFinite(amount) ? amount : null;
}

function stringField(value: unknown): string {
  return typeof value === "string" ? value.trim() : "";
}

function dateField(value: unknown): string {
  if (typeof value !== "string") {
    return "";
  }

  const trimmed = value.trim();
  return /^\d{4}-\d{2}-\d{2}$/.test(trimmed) ? trimmed : "";
}

function rawJsonField(value: unknown): unknown {
  return value;
}

function normalizeYearMonthQuery(value: unknown): string | undefined {
  const raw = stringField(value);
  return /^\d{4}-\d{2}$/.test(raw) ? raw : undefined;
}

function addMonthsToYearMonth(value: string, delta: number): string {
  const [year, month] = value.split("-").map((item) => Number(item));
  const date = new Date(year, (month || 1) - 1 + delta, 1);
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`;
}

function numericField(value: unknown): number | undefined {
  const parsed = parseAmount(value);
  return parsed === null ? undefined : parsed;
}

function setIfPresent<T>(
  target: Record<string, unknown>,
  source: Record<string, unknown>,
  key: string,
  parser: (value: unknown) => T
): void {
  if (key in source) {
    target[key] = parser(source[key]);
  }
}

function booleanField(value: unknown): boolean | undefined {
  if (typeof value === "boolean") {
    return value;
  }

  if (typeof value === "string") {
    if (value.trim().toLowerCase() === "true") {
      return true;
    }

    if (value.trim().toLowerCase() === "false") {
      return false;
    }
  }

  return undefined;
}

function formDataString(value: FormDataEntryValue | null): string {
  return typeof value === "string" ? value.trim() : "";
}

function parseBooleanFlag(value: FormDataEntryValue | null): boolean {
  if (typeof value !== "string") {
    return false;
  }

  const normalized = value.trim().toLowerCase();
  return normalized === "true" || normalized === "1" || normalized === "yes";
}

async function parseCardStatementUploadRequest(c: {
  req: { formData: () => Promise<FormData> };
}): Promise<{
  fileName: string;
  mimeType: string;
  pdfBytes: ArrayBuffer;
  cardId: string;
  previewOnly: boolean;
}> {
  let formData: FormData;

  try {
    formData = await c.req.formData();
    console.log("[card-statements/upload]", JSON.stringify({ stage: "form-data-read" }));
  } catch (error) {
    throw new AppError("form-data", "No se pudo leer multipart/form-data.", String(error), 400);
  }

  const fileEntry = formData.get("file") ?? formData.get("pdf");
  const cardId = formDataString(formData.get("cardId"));
  const previewOnly = parseBooleanFlag(formData.get("previewOnly"));

  console.log(
    "[card-statements/upload]",
    JSON.stringify({
      stage: "form-data-fields",
      fileFieldFound: Boolean(fileEntry),
      cardId,
      previewOnly
    })
  );

  if (!(fileEntry instanceof File)) {
    throw new AppError("validate", 'Field "file" is required and must be a PDF file.', undefined, 400);
  }

  const fileName = fileEntry.name.trim();
  const mimeType = fileEntry.type.trim().toLowerCase();

  if (!fileName) {
    throw new AppError("validate", "The uploaded file must include a file name.", undefined, 400);
  }

  if (!fileName.toLowerCase().endsWith(".pdf") && mimeType !== "application/pdf") {
    throw new AppError("validate", "Only PDF uploads are supported.", JSON.stringify({ fileName, mimeType }), 400);
  }

  if (fileEntry.size <= 0) {
    throw new AppError("validate", "The uploaded PDF is empty.", JSON.stringify({ fileName, mimeType }), 400);
  }

  let pdfBytes: ArrayBuffer;
  try {
    pdfBytes = await fileEntry.arrayBuffer();
    console.log(
      "[card-statements/upload]",
      JSON.stringify({
        stage: "file-bytes-read",
        fileName,
        mimeType,
        size: pdfBytes.byteLength
      })
    );
  } catch (error) {
    throw new AppError("parse-pdf", "No se pudieron leer los bytes del PDF.", String(error), 400);
  }

  if (pdfBytes.byteLength === 0) {
    throw new AppError("validate", "The uploaded PDF is empty.", JSON.stringify({ fileName, mimeType }), 400);
  }

  return {
    fileName,
    mimeType,
    pdfBytes,
    cardId,
    previewOnly
  };
}

function buildUploadErrorResponse(error: unknown, fallbackStage: AppErrorStep) {
  const appError = toAppError(error, fallbackStage);
  let details: unknown = appError.details ?? null;

  if (typeof details === "string") {
    try {
      details = JSON.parse(details);
    } catch {
      details = details || null;
    }
  }

  return {
    ok: false,
    stage: appError.step,
    error: errorCodeForStage(appError.step),
    message: appError.message,
    details
  };
}

function getErrorStatus(error: unknown): 400 | 404 | 429 | 500 {
  if (error instanceof AppError) {
    if (error.status === 404) {
      return 404;
    }

    if (error.status === 400) {
      return 400;
    }

    if (error.status === 429) {
      return 429;
    }

    return 500;
  }

  return 500;
}

function errorCodeForStage(stage: string): string {
  switch (stage) {
    case "form-data":
      return "FORM_DATA_INVALID";
    case "validate":
      return "UPLOAD_VALIDATION_FAILED";
    case "parse-pdf":
      return "PDF_PARSE_FAILED";
    case "detect-issuer":
      return "PDF_ISSUER_NOT_DETECTED";
    case "sheet-write":
      return "SHEET_SAVE_FAILED";
    case "setup":
      return "SHEET_SETUP_FAILED";
    default:
      return "UPLOAD_FAILED";
  }
}

function parseOwnerType(value: unknown): OwnerType | null {
  const raw = stringField(value);
  const normalized = raw.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  const aliases: Record<string, OwnerType> = {
    personal: "personal",
    business: "business",
    mixed: "mixed",
    leandro: "Leandro",
    johana: "Johana",
    hogar: "Hogar",
    negocio: "Negocio"
  };

  return aliases[normalized] ?? null;
}

function parseReimbursementStatus(value: unknown): ReimbursementStatus | null {
  return value === "pending" || value === "partial" || value === "paid" ? value : null;
}

function parseUserRole(value: unknown): AppUserRole | null {
  return value === "superadmin" || value === "user" ? value : null;
}

function toPublicUser(user: {
  userId: string;
  username: string;
  displayName: string;
  role: AppUserRole;
  active: boolean;
  createdAt?: string;
  updatedAt?: string;
}) {
  return {
    userId: user.userId,
    username: user.username,
    displayName: user.displayName,
    role: user.role,
    active: user.active,
    createdAt: user.createdAt ?? "",
    updatedAt: user.updatedAt ?? ""
  };
}

async function readSessionUser(
  c: Context<{ Bindings: Env; Variables: { sessionUser: SessionUser } }>,
  env = c.env
): Promise<SessionUser | null> {
  const token = getCookie(c, SESSION_COOKIE_NAME);
  if (!token) {
    return null;
  }

  const sessionUser = await verifySessionToken(c.env, token);
  if (!sessionUser) {
    return null;
  }

  const persistedUser = await getAppUserById(env, sessionUser.userId);
  if (!persistedUser || !persistedUser.active) {
    return null;
  }

  return {
    userId: persistedUser.userId,
    username: persistedUser.username,
    displayName: persistedUser.displayName,
    role: persistedUser.role
  };
}

async function writeSessionCookie(
  c: Context<{ Bindings: Env; Variables: { sessionUser: SessionUser } }>,
  user: SessionUser
): Promise<void> {
  const token = await createSessionToken(c.env, user);
  setCookie(c, SESSION_COOKIE_NAME, token, {
    httpOnly: true,
    secure: true,
    sameSite: "Lax",
    path: "/",
    maxAge: sessionMaxAgeSeconds()
  });
}

function requireSuperadmin(c: {
  get: (key: "sessionUser") => SessionUser | undefined;
  json: (body: unknown, status?: number) => Response;
}): Response | null {
  const sessionUser = c.get("sessionUser");

  if (!sessionUser) {
    return c.json({ ok: false, error: "AUTH_REQUIRED", message: "Necesitás iniciar sesión." }, 401);
  }

  if (sessionUser.role !== "superadmin") {
    return c.json({ ok: false, error: "FORBIDDEN", message: "Solo Leandro o un superadmin puede hacer esto." }, 403);
  }

  return null;
}

function toAppError(error: unknown, fallbackStep: AppErrorStep): AppError {
  if (error instanceof AppError) {
    return error;
  }

  return new AppError(
    fallbackStep,
    error instanceof Error ? error.message : "Internal server error.",
    error instanceof Error ? error.stack : String(error)
  );
}
