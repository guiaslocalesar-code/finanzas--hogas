"use strict";

(() => {
  const endpoint = "/api/notifications";
  const groups = {
    resumen: ["Resumen diario", "bell"], vencimientos: ["Vencimientos", "calendar"],
    presupuesto: ["Presupuesto mensual", "budget"], tareas: ["Tareas personales", "checklist"],
    movimientos: ["Mercado Pago y movimientos", "activity"], objetivos: ["Objetivos", "goal"]
  };
  const argentinaTime = new Intl.DateTimeFormat("es-AR", {
    timeZone: "America/Argentina/Buenos_Aires", dateStyle: "short", timeStyle: "short"
  });
  const drawer = byId("noticesDrawer");
  const prefsForm = byId("noticePreferences");
  const pushButton = byId("noticePushToggle");
  let data = null;
  let owner = "";
  let generation = 0;
  let pendingLoad;
  let preferenceInput;

  const available = () => Boolean(currentUser && !quickUnlockState.pending && !byId("appShell").hidden);
  const buttons = [...document.querySelectorAll("[data-open-notices]")];
  const pushSupported = () => "serviceWorker" in navigator && "PushManager" in window && "Notification" in window;
  const storageKey = () => "fh_notice_device";
  const storedDevice = () => {
    try { return JSON.parse(localStorage.getItem(storageKey()) || "null"); } catch { return null; }
  };
  const browserTime = value => argentinaTime.format(new Date(value));
  const isPending = item => !item.snoozedUntil && !item.resolvedAt && !item.archivedAt;
  const setStatus = (message) => textAt("noticeStatus", message);
  const setPushLabel = () => {
    const active = storedDevice()?.owner === owner;
    pushButton.disabled = !pushSupported();
    pushButton.textContent = !pushSupported() ? "Push no disponible en este navegador" : active ? "Desactivar push" : "Activar push";
  };

  byId("noticeGroup").insertAdjacentHTML("beforeend", Object.entries(groups)
    .map(([key, [label]]) => `<option value="${key}">${label}</option>`).join(""));
  byId("noticeGroupPrefs").innerHTML = Object.entries(groups).filter(([key]) => key !== "resumen")
    .map(([key, [label]]) => `<label class="notice-check"><input type="checkbox" name="groups" value="${key}"> ${label}</label>`).join("");

  function reset() {
    data = null;
    owner = "";
    generation++;
    pendingLoad = null;
    preferenceInput = null;
    byId("noticeItems").replaceChildren();
    textAt("noticesSummary", "Tus avisos de Finanzas Hogar");
    setBadge(0);
    if (drawer.open) drawer.close();
  }

  function setBadge(count) {
    for (const button of buttons) {
      button.setAttribute("aria-label", count ? `Notificaciones, ${count} sin leer` : "Notificaciones");
      const badge = button.querySelector(".notice-badge");
      badge.hidden = !count;
      badge.textContent = count > 99 ? "99+" : String(count);
    }
  }

  function renderPreferences() {
    const prefs = data.preferences;
    if (preferenceInput === prefs) return;
    preferenceInput = prefs;
    for (const box of prefsForm.querySelectorAll('[name="groups"]')) box.checked = prefs.groups.includes(box.value);
    prefsForm.elements.budgetPercent.value = prefs.budgetPercent;
    prefsForm.elements.dueDays.value = prefs.dueDays;
    prefsForm.elements.digest.checked = prefs.digest;
    prefsForm.elements.digestTime.value = prefs.digestTime;
    setPushLabel();
  }

  function render() {
    if (!data || !available()) return;
    const pending = data.items.filter(isPending);
    const unread = pending.filter(item => !item.readAt).length;
    setBadge(unread);
    if (!drawer.open) return;
    renderPreferences();
    textAt("noticesSummary", `${pending.length} pendientes · ${unread} sin leer`);
    const state = byId("noticeState").value;
    const group = byId("noticeGroup").value;
    const items = data.items.filter(item => {
      if (group && group !== item.group) return false;
      switch (state) {
        case "pending": return isPending(item);
        case "unread": return isPending(item) && !item.readAt;
        case "snoozed": return !item.resolvedAt && !item.archivedAt && item.snoozedUntil;
        case "resolved": return Boolean(item.resolvedAt);
        case "archived": return !item.resolvedAt && Boolean(item.archivedAt);
        default: return true;
      }
    });
    byId("noticeItems").innerHTML = items.length ? Object.entries(groups).map(([key, [label, icon]]) => {
      const section = items.filter(item => item.group === key);
      return section.length ? `<section class="notice-group"><h3>${label}</h3>${section.map(item => renderItem(item, icon)).join("")}</section>` : "";
    }).join("") : '<p class="notice-empty">No hay avisos con estos filtros.</p>';
  }

  function renderItem(item, icon) {
    const date = item.dueDate ? `Fecha ${esc(item.dueDate.split("-").reverse().join("/"))}` : browserTime(item.firstSeen);
    const state = item.resolvedAt ? "Resuelto en la app" : item.archivedAt ? "Archivado" :
      item.snoozedUntil ? `Postergado hasta ${browserTime(item.snoozedUntil)}` : item.readAt ? "Leído" : "Sin leer";
    const actions = item.resolvedAt ? "" : item.archivedAt || item.snoozedUntil ?
      '<button type="button" class="mini-btn" data-action="reactivar">Reactivar</button>' : `
        <button type="button" class="mini-btn" data-action="${item.readAt ? "no_leido" : "leer"}">${item.readAt ? "Marcar sin leer" : "Marcar leído"}</button>
        <button type="button" class="mini-btn" data-action="postergar">Postergar</button>
        <button type="button" class="mini-btn" data-action="archivar">Archivar</button>`;
    return `<article class="notice-row ${isPending(item) && !item.readAt ? "unread" : ""}" data-notice="${esc(item.id)}">
      <span class="row-icon">${uiIcon(icon)}</span><div>
        <strong>${esc(item.title)}</strong><p>${esc(item.detail)}</p><small>${esc(date)} · ${esc(state)}</small>
        <div class="notice-actions">${item.panel && !item.resolvedAt ? '<button type="button" class="mini-btn primary" data-action="ver">Ver detalle</button>' : ""}${actions}</div>
        <div class="notice-postpone" hidden>
          <form><label>Hasta (hora argentina)<input class="finput" type="datetime-local" name="until" required></label>
            <button type="submit" class="mini-btn primary">Guardar</button>
          </form>
        </div>
      </div></article>`;
  }

  async function load(force = false) {
    if (!available()) return;
    if (owner !== currentUser.userId) {
      reset();
      owner = currentUser.userId;
    }
    if (pendingLoad && !force) return pendingLoad;
    const version = ++generation;
    if (!data && drawer.open) setStatus("Cargando avisos…");
    const operation = (async () => {
      try {
        const next = await requestJson(endpoint, { cache: "no-store" });
        if (version !== generation || !available() || owner !== currentUser.userId) return;
        if (data && JSON.stringify(data.preferences) === JSON.stringify(next.preferences)) next.preferences = data.preferences;
        data = next;
        setStatus(next.unavailable.length ? "Algunas secciones no están disponibles. Volvé a intentarlo en unos minutos." : "");
        render();
      } catch {
        if (version === generation && drawer.open) setStatus("No se pudieron cargar los avisos. Volvé a abrir la campana para reintentar.");
      }
    })();
    pendingLoad = operation;
    await operation;
    if (pendingLoad === operation) pendingLoad = null;
  }

  function open() {
    if (!available()) return;
    if (owner !== currentUser.userId) {
      reset();
      owner = currentUser.userId;
    }
    if (!drawer.open) drawer.showModal();
    render();
    void load();
  }

  async function edit(id, action, until) {
    const user = owner;
    try {
      const updated = await requestJson(endpoint, { method: "PATCH", body: JSON.stringify({
        avisoId: id, accion: action, hastaUTC: until
      }) });
      if (owner !== user || !available() || !data) return false;
      data.items = data.items.map(item => item.id === id ? updated : item);
      setStatus("");
      render();
      return true;
    } catch (error) {
      setStatus(error.message);
      return false;
    }
  }

  async function changePush() {
    if (!available() || !pushSupported()) return;
    pushButton.disabled = true;
    const user = owner;
    const previous = storedDevice();
    try {
      if (previous?.owner === user) {
        await disablePush();
        setStatus("Push desactivado para este dispositivo.");
        return;
      }
      const allowed = await Notification.requestPermission();
      if (allowed !== "granted") throw new Error("Habilitá las notificaciones de esta app en los ajustes del dispositivo.");
      const registration = await navigator.serviceWorker.register("/notificaciones-sw.js");
      if (!registration.active) await navigator.serviceWorker.ready;
      const { publicKey } = await requestJson(endpoint + "/push");
      await (await registration.pushManager.getSubscription())?.unsubscribe();
      const bytes = Uint8Array.from(atob(publicKey.replaceAll("-", "+").replaceAll("_", "/")), character => character.charCodeAt(0));
      const subscription = await registration.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: bytes });
      try {
        if (!available() || currentUser.userId !== user) throw new Error("La sesión cambió. Volvé a activar push.");
        const deviceId = crypto.randomUUID();
        await requestJson(endpoint + "/push", { method: "PUT", body: JSON.stringify({ deviceId, subscription: subscription.toJSON() }) });
        localStorage.setItem(storageKey(), JSON.stringify({ owner: user, deviceId }));
      } catch (error) {
        await subscription.unsubscribe();
        throw error;
      }
      setStatus("Push habilitado en este dispositivo.");
    } catch (error) {
      setStatus(error.message);
    } finally {
      setPushLabel();
    }
  }

  async function disablePush() {
    const saved = storedDevice();
    if (!saved || saved.owner !== currentUser?.userId) return;
    const registration = await navigator.serviceWorker.getRegistration("/");
    await (await registration?.pushManager.getSubscription())?.unsubscribe();
    localStorage.removeItem(storageKey());
    await requestJson(endpoint + "/push", { method: "PUT", body: JSON.stringify({ deviceId: saved.deviceId, subscription: null }) });
  }

  buttons.forEach(button => button.addEventListener("click", open));
  byId("closeNotices").addEventListener("click", () => drawer.close());
  drawer.addEventListener("click", event => { if (event.target === drawer) drawer.close(); });
  byId("noticeState").addEventListener("change", render);
  byId("noticeGroup").addEventListener("change", render);
  pushButton.addEventListener("click", changePush);
  byId("noticeItems").addEventListener("click", async event => {
    const button = event.target.closest("button[data-action]");
    if (!button || !data) return;
    const row = button.closest("[data-notice]");
    const item = data.items.find(value => value.id === row.dataset.notice);
    if (!item) return;
    const action = button.dataset.action;
    if (action === "postergar") {
      const form = row.querySelector(".notice-postpone");
      form.hidden = !form.hidden;
      if (!form.hidden) form.querySelector("input").focus();
      return;
    }
    button.disabled = true;
    if (action === "ver") {
      if (!item.readAt) await edit(item.id, "leer");
      if (!available()) return;
      drawer.close();
      openPanel(item.panel);
      if (item.accountId) {
        const account = mercadoPagoAccounts.find(value => value.id === item.accountId);
        if (item.id.startsWith('["bandeja-mp"')) openMercadoPagoInbox(item.accountId);
        else if (account) void openMercadoPagoImport(account);
      }
    } else await edit(item.id, action);
    button.disabled = false;
  });
  byId("noticeItems").addEventListener("submit", async event => {
    event.preventDefault();
    const button = event.target.querySelector("button");
    const value = event.target.elements.until.value;
    const until = new Date(value + ":00-03:00");
    if (Number.isNaN(until.getTime())) return;
    button.disabled = true;
    await edit(event.target.closest("[data-notice]").dataset.notice, "postergar", until.toISOString());
    button.disabled = false;
  });
  prefsForm.addEventListener("submit", async event => {
    event.preventDefault();
    const user = owner;
    const form = new FormData(prefsForm);
    const button = prefsForm.querySelector("button");
    button.disabled = true;
    try {
      await requestJson(endpoint + "/preferences", { method: "PUT", body: JSON.stringify({
        groups: form.getAll("groups"), budgetPercent: Number(form.get("budgetPercent")), dueDays: Number(form.get("dueDays")),
        digest: form.has("digest"), digestTime: form.get("digestTime")
      }) });
      if (owner !== user) return;
      await load(true);
      if (!data?.unavailable.length) setStatus("Preferencias guardadas.");
    } catch (error) {
      setStatus(error.message);
    } finally { button.disabled = false; }
  });

  function sessionChanged() {
    if (!available()) { reset(); return; }
    if (new URLSearchParams(location.search).has("avisos")) {
      const url = new URL(location.href);
      url.searchParams.delete("avisos");
      history.replaceState(null, "", url);
      open();
    } else void load();
  }
  document.addEventListener("visibilitychange", () => { if (!document.hidden) void load(); });
  window.addEventListener("focus", () => { if (drawer.open) void load(); });
  navigator.serviceWorker?.addEventListener("message", event => { if (event.data === "abrir-avisos-hogar") open(); });
  setInterval(() => { if (!document.hidden) void load(); }, 120000);
  window.householdNotices = { sessionChanged, disablePush };
})();
