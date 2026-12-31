"use strict";

let mercadoPagoAccounts = [];
let mercadoPagoImport = null;
let mercadoPagoInboxRequest = 0;
const mercadoPagoPageSize = 30;
const mercadoPagoBatchSize = 100;

function setMercadoPagoAccounts(accounts) {
  if (!Array.isArray(accounts)) return;
  mercadoPagoAccounts = accounts;
  for (const [id, placeholder] of [
    ["transactionPaymentAccountFilter", "Todas las cuentas"],
    ["movementPaymentAccount", "Sin indicar titular"]
  ]) {
    const select = byId(id);
    const existing = select.value;
    select.replaceChildren(new Option(placeholder, ""), ...accounts.map((account) =>
      new Option(`${account.provider} · ${account.holder}`, account.id)));
    if (accounts.some((account) => account.id === existing)) select.value = existing;
  }
  renderMercadoPagoAccounts();
}

function renderMercadoPagoAccounts() {
  const card = byId("mercadoPagoSettingsCard");
  card.hidden = currentUser?.role !== "superadmin" || !mercadoPagoAccounts.length;
  const rows = mercadoPagoAccounts.map((account) => {
    const row = document.createElement("div");
    row.className = "settings-line";
    const holder = document.createElement("strong");
    holder.textContent = account.holder;
    const button = document.createElement("button");
    button.type = "button";
    button.className = "mini-btn primary";
    button.textContent = "Importar movimientos";
    button.setAttribute("aria-label", `Importar movimientos de ${account.holder}`);
    button.addEventListener("click", () => openMercadoPagoImport(account));
    row.append(holder, button);
    return row;
  });
  byId("mercadoPagoAccounts").replaceChildren(...rows);
}

async function openMercadoPagoImport(account) {
  const state = { account, source: null, preview: null, selection: new Map(), page: 0, busy: false };
  mercadoPagoImport = state;
  setVal("mercadoPagoFile", "");
  const reports = byId("mercadoPagoReport");
  reports.replaceChildren(new Option("Elegí un reporte", ""));
  byId("mercadoPagoRemoteGroup").hidden = true;
  textAt("mercadoPagoTitle", `Mercado Pago · ${account.holder}`);
  textAt("mercadoPagoConnection", "Consultando reportes disponibles…");
  mercadoPagoStatus("");
  renderMercadoPagoReview();
  byId("mercadoPagoDrawer").showModal();
  try {
    const result = await requestJson("/api/mercado-pago/reports?accountId=" + encodeURIComponent(account.id));
    if (mercadoPagoImport !== state) return;
    if (!result.connected || !result.reports.length) {
      textAt("mercadoPagoConnection", result.connected
        ? "Todavía no hay reportes CSV listos en esta cuenta."
        : "La consulta directa todavía no está conectada para esta cuenta. Podés subir el CSV.");
      return;
    }
    for (const report of result.reports) {
      const period = [report.beginDate, report.endDate].filter(Boolean).map((date) => displayDate(date.slice(0, 10))).join(" a ");
      reports.add(new Option(period ? `${period} · ${report.fileName}` : report.fileName, report.fileName));
    }
    textAt("mercadoPagoConnection", "");
    byId("mercadoPagoRemoteGroup").hidden = false;
  } catch (error) {
    if (mercadoPagoImport === state) textAt("mercadoPagoConnection", error.message);
  }
}

function openMercadoPagoInbox(accountId) {
  const options = (placeholder) => [new Option(placeholder, ""), ...mercadoPagoAccounts.map(({ id, holder }) => new Option(holder, id))];
  byId("mercadoPagoInboxAccount").replaceChildren(...options("Ambas cuentas"));
  if (mercadoPagoAccounts.some(account => account.id === accountId)) setVal("mercadoPagoInboxAccount", accountId);
  byId("mercadoPagoStatementAccount").replaceChildren(...options("Elegí una cuenta"));
  byId("mercadoPagoStatementHelp").open = false;
  setVal("mercadoPagoStatementFile", "");
  byId("mercadoPagoStatementStatus").hidden = true;
  byId("mercadoPagoDrawer").close();
  byId("mercadoPagoInboxDrawer").showModal();
  loadMercadoPagoInbox();
}

async function loadMercadoPagoInbox(page = 1) {
  const request = ++mercadoPagoInboxRequest;
  const account = byId("mercadoPagoInboxAccount").value;
  const query = new URLSearchParams({ page: String(page) });
  if (account) query.set("accountId", account);
  const rows = byId("mercadoPagoInboxRows");
  const pagination = byId("mercadoPagoInboxPages");
  rows.replaceChildren();
  pagination.hidden = true;
  textAt("mercadoPagoInboxStatus", "Cargando pendientes…");
  try {
    const result = await requestJson(`/api/mercado-pago/inbox?${query}`);
    if (request !== mercadoPagoInboxRequest || !byId("mercadoPagoInboxDrawer").open) return;
    textAt("mercadoPagoInboxStatus", result.total ? `${result.total} pendientes para revisar con Cabeza.` : "No hay movimientos pendientes para esta selección.");
    rows.innerHTML = result.items.map((row) => {
      const detail = row.comprobante?.concepto || row.detalleResumen || row.detalleReporte ||
        [row.titularDestinoEnmascarado, row.bancoDestino, row.motivoRetiro].filter(Boolean).join(" · ");
      return `<article class="mp-import-row"><div class="settings-line"><div><strong>${esc(detail && !row.detalleResumen ? row.comprobante?.destinatario || detail : row.titulo)}</strong>
        <p class="hint">${esc([row.titular, displayDate(row.fecha), row.tipo === "transferencia" ? "Transferencia" : "Pago", `N.º ${row.operacionId}`].filter(Boolean).join(" · "))}</p></div>
        <strong class="money-out">−${esc(displayMoney(row.monto))}</strong></div>
        ${detail ? "" : '<p class="hint">Pendiente de identificar el destinatario o comercio.</p>'}</article>`;
    }).join("");
    const pages = Math.ceil(result.total / result.pageSize);
    pagination.hidden = pages <= 1;
    textAt("mercadoPagoInboxPage", `Página ${page} de ${pages}`);
    const previous = byId("mercadoPagoInboxPrev");
    const next = byId("mercadoPagoInboxNext");
    previous.disabled = page <= 1;
    previous.onclick = () => loadMercadoPagoInbox(page - 1);
    next.disabled = page >= pages;
    next.onclick = () => loadMercadoPagoInbox(page + 1);
  } catch (error) {
    if (request === mercadoPagoInboxRequest) textAt("mercadoPagoInboxStatus", error.message);
  }
}

async function uploadMercadoPagoAccountStatement(event) {
  event.preventDefault();
  const accountId = byId("mercadoPagoStatementAccount").value;
  const file = byId("mercadoPagoStatementFile").files[0];
  const button = byId("mercadoPagoStatementSubmit");
  const status = byId("mercadoPagoStatementStatus");
  if (!accountId || !file || button.disabled) return;
  status.hidden = false;
  if (file.size > 2 * 1024 * 1024) {
    status.className = "inline-status error";
    status.textContent = "El resumen supera 2 MB. Exportá un período más corto.";
    return;
  }
  button.disabled = true;
  status.className = "inline-status";
  status.textContent = "Vinculando el resumen con la bandeja…";
  try {
    const result = await requestJson("/api/mercado-pago/import/account-statement", {
      method: "POST", body: JSON.stringify({ accountId, csv: await file.text() })
    });
    status.className = "inline-status ok";
    status.textContent = [
      `${result.nuevas} pendientes nuevas`, `${result.actualizadas} con detalle agregado`,
      ...(result.yaConDetalle ? [`${result.yaConDetalle} ya tenían detalle`] : []),
      ...(result.guardados ? [`${result.guardados} ya registradas`] : []),
      ...(result.otrosEgresos ? [`${result.otrosEgresos} egresos de otro tipo`] : []),
      ...(result.totalConflictos ? [`${result.totalConflictos} operaciones con coincidencias para revisar`] : [])
    ].join(" · ");
    setVal("mercadoPagoStatementFile", "");
    await loadMercadoPagoInbox();
  } catch (error) {
    status.className = "inline-status error";
    status.textContent = error.message;
  } finally {
    button.disabled = false;
  }
}

function resetMercadoPagoImport() {
  if (!byId("mercadoPagoDrawer").open) {
    mercadoPagoImport = null;
    setVal("mercadoPagoFile", "");
    byId("mercadoPagoRows").replaceChildren();
  }
}

function mercadoPagoStatus(message, tone = "") {
  const box = byId("mercadoPagoStatus");
  box.className = `inline-status ${tone}`.trim();
  box.textContent = message;
  box.hidden = !message;
}

function replaceMercadoPagoSource(source) {
  const state = mercadoPagoImport;
  if (!state) return;
  state.source = source;
  state.preview = null;
  state.page = 0;
  state.selection.clear();
  mercadoPagoStatus("");
  renderMercadoPagoReview();
}

async function selectMercadoPagoFile(file) {
  const state = mercadoPagoImport;
  if (!state || state.busy) return;
  setVal("mercadoPagoReport", "");
  replaceMercadoPagoSource(null);
  if (!file) return;
  if (!/\.csv$/i.test(file.name) || file.size > 2 * 1024 * 1024) {
    mercadoPagoStatus("Elegí un archivo CSV de hasta 2 MB.", "error");
    return;
  }
  try {
    const csv = await file.text();
    if (mercadoPagoImport === state && byId("mercadoPagoFile").files[0] === file) {
      replaceMercadoPagoSource({ kind: "csv", csv });
    }
  } catch {
    if (mercadoPagoImport === state) mercadoPagoStatus("No se pudo leer el archivo.", "error");
  }
}

function selectMercadoPagoReport(fileName) {
  setVal("mercadoPagoFile", "");
  replaceMercadoPagoSource(fileName ? { kind: "report", fileName } : null);
}

async function loadMercadoPagoPreview() {
  const state = mercadoPagoImport;
  if (!state?.source || state.busy) return;
  state.busy = true;
  state.preview = null;
  state.page = 0;
  state.selection.clear();
  mercadoPagoStatus("Preparando la vista previa…");
  renderMercadoPagoReview();
  try {
    const result = await requestJson("/api/mercado-pago/import/preview", {
      method: "POST", body: JSON.stringify({ source: state.source, accountId: state.account.id })
    });
    if (mercadoPagoImport !== state) return;
    state.preview = result;
    mercadoPagoStatus(result.rows.length ? "Revisá y seleccioná los movimientos que querés agregar." : "El reporte no contiene movimientos importables.");
  } catch (error) {
    if (mercadoPagoImport === state) mercadoPagoStatus(error.message, "error");
  } finally {
    state.busy = false;
    if (mercadoPagoImport === state) renderMercadoPagoReview();
  }
}

function currentMercadoPagoRows(state) {
  return state.preview?.rows.slice(state.page * mercadoPagoPageSize, (state.page + 1) * mercadoPagoPageSize) || [];
}

function renderMercadoPagoReview() {
  const state = mercadoPagoImport;
  byId("mercadoPagoPreviewBtn").disabled = !state?.source || state.busy;
  byId("mercadoPagoFile").disabled = !!state?.busy;
  byId("mercadoPagoReport").disabled = !!state?.busy;
  const panel = byId("mercadoPagoReview");
  panel.hidden = !state?.preview;
  if (panel.hidden) return;

  const all = state.preview.rows;
  const hiddenRows = state.preview.excluded;
  const summary = [
    [all.filter((row) => row.imported).length, "ya importados"],
    [hiddenRows.transfers, "transferencias o movimientos de fondos excluidos"],
    [hiddenRows.card, "movimientos de tarjeta excluidos"],
    [hiddenRows.currency, "fuera de ARS"],
    [hiddenRows.unsupported, "de otros tipos"],
    [hiddenRows.invalid, "sin datos válidos"],
    [hiddenRows.duplicateRows, "filas repetidas"]
  ].filter(([count]) => count > 0).map(([count, label]) => `${count} ${label}`);
  textAt("mercadoPagoExcluded", summary.join(" · "));
  byId("mercadoPagoRows").innerHTML = currentMercadoPagoRows(state).map((row) => {
    const selected = state.selection.get(row.id);
    const description = row.detail || row.title;
    const title = `${description} · ${displayMoney(row.amount)}`;
    const categories = [...new Set([...(CATS[row.type] || []), row.category])];
    const notes = row.imported ? "Ya importado" : row.similar ? "Posible duplicado · ya hay un movimiento del mismo monto, fecha y tipo" : "";
    return `<article class="mp-import-row" data-mp-id="${esc(row.id)}">
      <label class="mp-import-checkbox">
        <input type="checkbox" aria-label="${esc(title)}" ${row.imported || state.busy ? "disabled" : ""} ${selected ? "checked" : ""}>
        <span><strong>${esc(description)}</strong><small>${esc([displayDate(row.date), row.channel, row.reference, `N.º ${row.sourceId}`].filter(Boolean).join(" · "))}</small></span>
        <strong class="${row.type === "income" ? "money-in" : "money-out"}">${row.type === "expense" ? "−" : "+"}${esc(displayMoney(row.amount))}</strong>
      </label>
      ${notes ? `<p class="hint mp-import-note">${esc(notes)}</p>` : ""}
      ${row.imported ? "" : `<select class="fsel mp-import-category" aria-label="Categoría de ${esc(row.sourceId)}" ${state.busy ? "disabled" : ""}>
        ${categories.map(category => `<option ${category === (selected?.category || row.category) ? "selected" : ""}>${esc(category)}</option>`).join("")}
      </select>`}
    </article>`;
  }).join("");
  const pages = Math.ceil(all.length / mercadoPagoPageSize);
  byId("mercadoPagoPagination").hidden = pages <= 1;
  byId("mercadoPagoPrev").disabled = state.busy || state.page === 0;
  byId("mercadoPagoNext").disabled = state.busy || state.page + 1 >= pages;
  textAt("mercadoPagoPageLabel", `Página ${state.page + 1} de ${pages}`);
  byId("mercadoPagoSelectPage").disabled = state.busy || !currentMercadoPagoRows(state).some((row) => !row.imported && !row.similar);
  updateMercadoPagoCommit();
}

function updateMercadoPagoCommit() {
  const state = mercadoPagoImport;
  const count = state?.selection.size || 0;
  const submit = byId("mercadoPagoCommitBtn");
  submit.disabled = !count || state.busy;
  submit.textContent = count ? `Importar ${count} ${count === 1 ? "movimiento" : "movimientos"}` : "Importar seleccionados";
}

function changeMercadoPagoRow(event) {
  const state = mercadoPagoImport;
  if (!state || state.busy) return;
  const article = event.target.closest("[data-mp-id]");
  const row = currentMercadoPagoRows(state).find((item) => item.id === article?.dataset.mpId);
  const check = article?.querySelector("input");
  if (!row || row.imported || !check) return;
  if (!check.checked) state.selection.delete(row.id);
  else if (!state.selection.has(row.id) && state.selection.size >= mercadoPagoBatchSize) {
    check.checked = false;
    mercadoPagoStatus("Podés importar hasta 100 movimientos en cada operación.", "warn");
  } else {
    state.selection.set(row.id, { id: row.id, category: article.querySelector("select").value, confirmSimilar: row.similar });
  }
  updateMercadoPagoCommit();
}

function selectMercadoPagoPage() {
  const state = mercadoPagoImport;
  if (!state || state.busy) return;
  for (const row of currentMercadoPagoRows(state)) {
    if (state.selection.size >= mercadoPagoBatchSize) break;
    if (row.imported || row.similar || state.selection.has(row.id)) continue;
    const category = byId("mercadoPagoRows").querySelector(`[data-mp-id="${row.id}"] select`)?.value || row.category;
    state.selection.set(row.id, { id: row.id, category });
  }
  renderMercadoPagoReview();
}

function changeMercadoPagoPage(delta) {
  if (!mercadoPagoImport || mercadoPagoImport.busy) return;
  mercadoPagoImport.page += delta;
  renderMercadoPagoReview();
}

function clearMercadoPagoSelection() {
  if (!mercadoPagoImport || mercadoPagoImport.busy) return;
  mercadoPagoImport.selection.clear();
  renderMercadoPagoReview();
}

async function saveMercadoPagoImport() {
  const state = mercadoPagoImport;
  if (!state?.selection.size || state.busy) return;
  state.busy = true;
  mercadoPagoStatus("Guardando movimientos…");
  renderMercadoPagoReview();
  try {
    const result = await requestJson("/api/mercado-pago/import/commit", {
      method: "POST",
      body: JSON.stringify({ source: state.source, accountId: state.account.id, selection: [...state.selection.values()] })
    });
    if (mercadoPagoImport === state) {
      for (const row of state.preview.rows) if (state.selection.has(row.id)) row.imported = true;
      state.selection.clear();
      mercadoPagoStatus(`Guardados: ${result.imported}. Ya registrados: ${result.alreadyImported}.`, "ok");
    }
    if (currentUser) {
      await loadOverview().catch(() => toast("Importación guardada. Actualizá Movimientos para ver los cambios."));
    }
  } catch (error) {
    if (mercadoPagoImport === state) mercadoPagoStatus(error.message, "error");
  } finally {
    state.busy = false;
    if (mercadoPagoImport === state) renderMercadoPagoReview();
  }
}
