"use strict";

(() => {
  const api = "/api/vault";
  const idleMs = 3 * 60 * 1000;
  const byId = id => document.getElementById(id);
  const gate = byId("gate");
  const unlock = byId("unlock");
  const passphrase = byId("passphrase");
  const confirmation = byId("passphrase-confirm");
  const vault = byId("vault");
  const status = byId("status");
  const editor = byId("editor");
  const form = byId("entry-form");
  const password = byId("entry-password");
  const fields = { name: byId("entry-name"), user: byId("entry-user"), password,
    reference: byId("entry-reference"), notes: byId("entry-notes") };
  const encoder = new TextEncoder();
  const decoder = new TextDecoder("utf-8", { fatal: true });
  let lockedRecord;
  let session;
  let editing;
  let timer;
  let generation = 0;
  let saving = false;

  function base64(bytes) {
    let binary = "";
    for (let index = 0; index < bytes.length; index += 8192) {
      binary += String.fromCharCode(...bytes.subarray(index, index + 8192));
    }
    return btoa(binary).replaceAll("+", "-").replaceAll("/", "_").replace(/=+$/, "");
  }

  function unbase64(value) {
    return Uint8Array.from(atob(value.replaceAll("-", "+").replaceAll("_", "/")), char => char.charCodeAt(0));
  }

  const context = owner => encoder.encode(JSON.stringify(["finanzas-hogar-vault", 1, owner]));
  async function deriveKey(secret, salt) {
    const input = encoder.encode(secret);
    try {
      const material = await crypto.subtle.importKey("raw", input, "PBKDF2", false, ["deriveKey"]);
      return await crypto.subtle.deriveKey({ name: "PBKDF2", salt: unbase64(salt), iterations: 600000, hash: "SHA-256" },
        material, { name: "AES-GCM", length: 256 }, false, ["encrypt", "decrypt"]);
    } finally { input.fill(0); }
  }

  async function seal(key, owner, salt, entries) {
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const plaintext = encoder.encode(JSON.stringify(entries));
    try {
      const ciphertext = await crypto.subtle.encrypt({ name: "AES-GCM", iv, additionalData: context(owner) }, key, plaintext);
      return { version: 1, salt, iv: base64(iv), ciphertext: base64(new Uint8Array(ciphertext)) };
    } finally { plaintext.fill(0); }
  }

  async function unseal(key, owner, sealed) {
    if (sealed.version !== 1) throw new Error("Formato de caja desconocido.");
    const plaintext = new Uint8Array(await crypto.subtle.decrypt({
      name: "AES-GCM", iv: unbase64(sealed.iv), additionalData: context(owner)
    }, key, unbase64(sealed.ciphertext)));
    try {
      const result = JSON.parse(decoder.decode(plaintext));
      if (!Array.isArray(result) || !result.every(entry => entry && typeof entry.id === "string" &&
        Object.keys(fields).every(field => typeof entry[field] === "string"))) throw new Error("Caja inválida.");
      return result;
    } finally { plaintext.fill(0); }
  }

  async function request(options = {}) {
    const response = await fetch(api, { cache: "no-store", credentials: "same-origin", ...options });
    const value = await response.json().catch(() => ({}));
    if (!response.ok) throw Object.assign(new Error(value.error || "No se pudo contactar a Finanzas Hogar."), { status: response.status });
    return value;
  }

  function write(owner, revision, sealed) {
    if (sealed.ciphertext.length > 180000) throw new Error("La caja está llena. Reducí el contenido antes de agregar más accesos.");
    return request({ method: "PUT", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ owner, revision, sealed }) });
  }

  function clearEditor() {
    form.reset();
    password.type = "password";
    byId("show-secret").textContent = "Mostrar";
    byId("show-secret").setAttribute("aria-pressed", "false");
    byId("editor-status").textContent = "";
    setEditorBusy(false);
    editing = undefined;
  }

  function lock() {
    generation++;
    session = undefined;
    lockedRecord = undefined;
    saving = false;
    clearTimeout(timer);
    unlock.reset();
    unlock.hidden = true;
    passphrase.disabled = false;
    confirmation.disabled = false;
    byId("unlock-button").disabled = false;
    if (editor.open) editor.close();
    clearEditor();
    byId("entries").replaceChildren();
    byId("filter").value = "";
    byId("empty").textContent = "";
    byId("count").textContent = "";
    byId("lock-vault").hidden = true;
    byId("return-to-app").hidden = true;
    byId("retry").hidden = true;
    vault.hidden = true;
    gate.hidden = false;
    status.textContent = "";
    byId("gate-title").textContent = "Caja bloqueada";
    byId("gate-description").textContent = "Cargando la caja de tu cuenta…";
  }

  async function prepare(focus = false) {
    lock();
    const loaded = generation;
    if (!globalThis.isSecureContext || !globalThis.crypto?.subtle) {
      byId("gate-description").textContent = "Abrí Finanzas Hogar en un navegador compatible para usar la caja.";
      return;
    }
    try {
      const record = await request();
      if (generation !== loaded || document.hidden) return;
      lockedRecord = record;
      const create = !record.sealed;
      byId("gate-title").textContent = create ? "Creá tu caja privada" : "Desbloqueá tu caja";
      byId("gate-description").textContent = create
        ? "Elegí una frase de 16 caracteres o más, distinta de tu clave de ingreso. Guardala en un lugar seguro. Sin ella no se puede recuperar la caja."
        : "Ingresá la clave maestra para ver tus accesos.";
      byId("confirm-group").hidden = !create;
      confirmation.required = create;
      passphrase.minLength = create ? 16 : 0;
      passphrase.autocomplete = create ? "new-password" : "current-password";
      byId("unlock-button").textContent = create ? "Crear caja" : "Desbloquear";
      unlock.hidden = false;
      if (focus) passphrase.focus();
    } catch (error) {
      if (generation !== loaded || document.hidden) return;
      if (error.status === 401) {
        byId("gate-description").textContent = "Ingresá a Finanzas Hogar para abrir tu caja.";
        byId("return-to-app").hidden = false;
      } else {
        byId("gate-description").textContent = error.message;
        byId("retry").hidden = false;
      }
    }
  }

  unlock.addEventListener("submit", async event => {
    event.preventDefault();
    if (!lockedRecord || byId("unlock-button").disabled) return;
    const secret = passphrase.value;
    const create = !lockedRecord.sealed;
    if (create && (secret.trim().length < 16 || secret !== confirmation.value)) {
      status.textContent = "Usá al menos 16 caracteres y repetí la misma frase.";
      return;
    }
    const operation = generation;
    const { owner, sealed, revision } = lockedRecord;
    const salt = sealed?.salt ?? base64(crypto.getRandomValues(new Uint8Array(16)));
    passphrase.value = "";
    confirmation.value = "";
    byId("unlock-button").disabled = passphrase.disabled = confirmation.disabled = true;
    status.textContent = create ? "Creando tu caja…" : "Desbloqueando…";
    try {
      const key = await deriveKey(secret, salt);
      let entries = [];
      let latest = revision;
      if (generation !== operation || document.hidden) return;
      if (create) {
        const initial = await seal(key, owner, salt, entries);
        if (generation !== operation || document.hidden) return;
        latest = (await write(owner, revision, initial)).revision;
      } else entries = await unseal(key, owner, sealed);
      if (generation !== operation || document.hidden) return;
      session = { owner, key, salt, entries, revision: latest };
      lockedRecord = undefined;
      gate.hidden = true;
      vault.hidden = false;
      byId("lock-vault").hidden = false;
      status.textContent = "";
      renderEntries();
      renewLock();
      if (entries.length) byId("filter").focus();
      else byId("add").focus();
    } catch (error) {
      if (generation !== operation) return;
      if (error.status === 401 || error.status === 403 || error.status === 409) {
        await prepare(true);
        status.textContent = error.message;
      } else {
        status.textContent = error.name === "OperationError" ? "La clave maestra no abrió la caja." : error.message;
      }
    } finally {
      if (generation === operation) byId("unlock-button").disabled = passphrase.disabled = confirmation.disabled = false;
    }
  });

  function renewLock() {
    if (!session) return;
    clearTimeout(timer);
    timer = setTimeout(() => {
      void prepare();
    }, idleMs);
  }

  function renderEntries() {
    if (!session) return;
    const filter = byId("filter").value.trim().toLocaleLowerCase("es-AR");
    const entries = session.entries.filter(item =>
      [item.name, item.user, item.reference].some(value => value.toLocaleLowerCase("es-AR").includes(filter)));
    byId("count").textContent = `${session.entries.length} ${session.entries.length === 1 ? "acceso" : "accesos"}`;
    const list = byId("entries");
    list.replaceChildren();
    for (const item of entries.sort((a, b) => a.name.localeCompare(b.name, "es-AR"))) {
      const row = document.createElement("li");
      const detail = document.createElement("div");
      const name = document.createElement("strong");
      name.textContent = item.name;
      detail.append(name);
      if (item.user || item.reference) {
        const description = document.createElement("small");
        description.textContent = [item.user, item.reference].filter(Boolean).join(" · ");
        detail.append(description);
      }
      const button = document.createElement("button");
      button.type = "button";
      button.textContent = "Abrir";
      button.setAttribute("aria-label", `Abrir ${item.name}`);
      button.addEventListener("click", () => openEditor(item));
      row.append(detail, button);
      list.append(row);
    }
    const empty = byId("empty");
    empty.hidden = entries.length > 0;
    empty.textContent = session.entries.length ? "No hay accesos que coincidan con la búsqueda." : "Todavía no guardaste ningún acceso.";
  }

  function openEditor(item) {
    if (!session || saving) return;
    clearEditor();
    editing = item?.id;
    byId("editor-title").textContent = item ? "Editar acceso" : "Nuevo acceso";
    for (const [name, input] of Object.entries(fields)) input.value = item?.[name] ?? "";
    byId("copy-secret").hidden = byId("delete-entry").hidden = !item;
    editor.showModal();
    fields.name.focus();
  }

  function setEditorBusy(busy) {
    for (const control of form.elements) control.disabled = busy;
    byId("close-editor").disabled = busy;
  }

  async function saveEntries(entries, success) {
    const opened = session;
    if (!opened || saving) return;
    saving = true;
    setEditorBusy(true);
    byId("editor-status").textContent = "Guardando…";
    try {
      const sealed = await seal(opened.key, opened.owner, opened.salt, entries);
      if (session !== opened || document.hidden) return;
      const { revision } = await write(opened.owner, opened.revision, sealed);
      if (session !== opened) return;
      session = { ...opened, entries, revision };
      editor.close();
      renderEntries();
      status.textContent = success;
      renewLock();
    } catch (error) {
      if (session !== opened) return;
      if (error.status === 401 || error.status === 403) {
        await prepare();
        status.textContent = "La sesión cambió. Volvé a ingresar a Finanzas Hogar.";
      } else byId("editor-status").textContent = error.message;
    } finally {
      if (session === opened || session?.owner === opened.owner) {
        saving = false;
        setEditorBusy(false);
      }
    }
  }

  form.addEventListener("submit", event => {
    event.preventDefault();
    if (!session || saving) return;
    const entry = {
      id: editing ?? crypto.randomUUID(),
      ...Object.fromEntries(Object.entries(fields).map(([name, input]) => [name, name === "password" ? input.value : input.value.trim()]))
    };
    if (!entry.name) { byId("editor-status").textContent = "Ingresá un nombre para el acceso."; return; }
    const next = editing ? session.entries.map(value => value.id === editing ? entry : value) : [...session.entries, entry];
    void saveEntries(next, "Acceso guardado.");
  });

  byId("delete-entry").addEventListener("click", () => {
    if (!session || !editing || saving) return;
    if (confirm("¿Eliminar este acceso de tu caja?")) {
      void saveEntries(session.entries.filter(entry => entry.id !== editing), "Acceso eliminado.");
    }
  });
  byId("show-secret").addEventListener("click", event => {
    const revealed = password.type === "password";
    password.type = revealed ? "text" : "password";
    event.currentTarget.textContent = revealed ? "Ocultar" : "Mostrar";
    event.currentTarget.setAttribute("aria-pressed", String(revealed));
  });
  byId("copy-secret").addEventListener("click", async () => {
    if (!session || !password.value) return;
    try {
      await navigator.clipboard.writeText(password.value);
      if (session && editor.open) byId("editor-status").textContent = "Contraseña copiada.";
    } catch {
      if (session && editor.open) byId("editor-status").textContent = "Usá Mostrar y copiá la contraseña desde el campo.";
    }
  });
  byId("add").addEventListener("click", () => openEditor());
  byId("close-editor").addEventListener("click", () => editor.close());
  editor.addEventListener("cancel", event => { if (saving) event.preventDefault(); });
  editor.addEventListener("close", clearEditor);
  byId("filter").addEventListener("input", renderEntries);
  byId("lock-vault").addEventListener("click", () => void prepare(true));
  byId("retry").addEventListener("click", () => void prepare());
  document.addEventListener("pointerdown", renewLock);
  document.addEventListener("keydown", renewLock);
  document.addEventListener("visibilitychange", () => { if (document.hidden) lock(); else void prepare(); });
  window.addEventListener("pagehide", lock);
  window.addEventListener("pageshow", event => { if (event.persisted) void prepare(); });
  void prepare();
})();
