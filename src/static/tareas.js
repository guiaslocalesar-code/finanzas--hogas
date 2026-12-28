"use strict";

window.taskList = (() => {
  let tasks = [];
  let loaded = false;
  let showCompleted = false;
  let draft = null;
  let saving = false;
  let loadVersion = 0;
  let sessionVersion = 0;
  const toggling = new Set();
  const drawer = byId("taskDrawer");
  const rows = byId("taskRows");
  const dateFormat = new Intl.DateTimeFormat("es-AR", { day: "numeric", month: "short", year: "numeric" });

  function render() {
    const pending = tasks.filter(task => !task.completedAt);
    const completed = tasks.filter(task => task.completedAt);
    textAt("taskPendingFilter", loaded ? `Pendientes (${pending.length})` : "Pendientes");
    textAt("taskDoneFilter", loaded ? `Completadas (${completed.length})` : "Completadas");
    byId("taskPendingFilter").setAttribute("aria-pressed", String(!showCompleted));
    byId("taskDoneFilter").setAttribute("aria-pressed", String(showCompleted));

    const shown = showCompleted ? completed.sort((a, b) => b.completedAt.localeCompare(a.completedAt)) :
      pending.sort((a, b) => (a.dueDate || "9999-12-31").localeCompare(b.dueDate || "9999-12-31") || b.createdAt.localeCompare(a.createdAt));
    const now = localDateKey();
    rows.innerHTML = shown.map(task => {
      const due = task.dueDate && displayDate(task.dueDate, dateFormat);
      const overdue = due && !task.completedAt && task.dueDate < now;
      const dateLabel = task.completedAt ? `Completada el ${dateFormat.format(new Date(task.completedAt))}` :
        due ? (overdue ? `Vencida el ${due}` : task.dueDate === now ? "Vence hoy" : `Vence el ${due}`) : "";
      return `<li class="task-row" data-task-id="${esc(task.id)}">
        <label class="task-check"><input type="checkbox" ${task.completedAt ? "checked" : ""} ${toggling.has(task.id) ? "disabled" : ""}
          aria-label="${task.completedAt ? "Reabrir" : "Completar"} ${esc(task.title)}"></label>
        <div class="task-content"><strong>${esc(task.title)}</strong>
          ${dateLabel ? `<small class="${overdue ? "task-overdue" : ""}">${esc(dateLabel)}</small>` : ""}
          ${task.notes ? `<p>${esc(task.notes)}</p>` : ""}
        </div>
        <button type="button" class="mini-btn task-edit" aria-label="Editar ${esc(task.title)}">Editar</button>
      </li>`;
    }).join("");
    byId("taskEmpty").hidden = !loaded || shown.length > 0;
    textAt("taskEmptyTitle", showCompleted ? "Todavía no hay tareas completadas" : "No tenés tareas pendientes");
    textAt("taskEmptyText", showCompleted ? "Las tareas aparecen acá cuando las marcás con un check." : "Agregá una tarea para hacerle seguimiento.");
  }

  async function load() {
    const version = ++loadVersion;
    const data = await requestJson("/api/tasks", { cache: "no-store" });
    if (version !== loadVersion || !currentUser) return;
    tasks = data;
    loaded = true;
    render();
  }

  function setSaving(value) {
    saving = value;
    byId("taskFields").disabled = value;
    for (const id of ["taskClose", "taskCancel", "taskSave"]) byId(id).disabled = value;
    textAt("taskSave", value ? "Guardando…" : "Guardar tarea");
  }

  function reset() {
    sessionVersion++;
    loadVersion++;
    tasks = [];
    toggling.clear();
    loaded = false;
    showCompleted = false;
    draft = null;
    if (drawer.open) drawer.close();
    setSaving(false);
    render();
  }

  function edit(task) {
    if (drawer.open) return;
    draft = { id: task?.id || crypto.randomUUID(), existing: Boolean(task) };
    textAt("taskDrawerTitle", task ? "Editar tarea" : "Nueva tarea");
    setVal("taskTitle", task?.title || "");
    setVal("taskDueDate", task?.dueDate || "");
    setVal("taskNotes", task?.notes || "");
    textAt("taskFormStatus", "");
    drawer.showModal();
  }

  function close() {
    if (!saving) drawer.close();
  }

  function applyTask(task) {
    loadVersion++;
    tasks = [...tasks.filter(previous => previous.id !== task.id), task];
    render();
  }

  async function save(event) {
    event.preventDefault();
    if (saving || !draft) return;
    const input = { title: byId("taskTitle").value.trim(), dueDate: byId("taskDueDate").value, notes: byId("taskNotes").value.trim() };
    if (!input.title) {
      textAt("taskFormStatus", "Ingresá un título.");
      focusById("taskTitle");
      return;
    }
    const { id, existing } = draft;
    const session = sessionVersion;
    setSaving(true);
    textAt("taskFormStatus", "");
    try {
      const task = await requestJson(existing ? `/api/tasks/${encodeURIComponent(id)}` : "/api/tasks", {
        method: existing ? "PATCH" : "POST", body: JSON.stringify(existing ? input : { ...input, id })
      });
      if (session !== sessionVersion || !currentUser) return;
      if (!existing) showCompleted = false;
      applyTask(task);
      drawer.close();
      toast(existing ? "Cambios guardados" : "Tarea creada");
      if (!loaded) load().catch(() => toast("No se pudo actualizar la lista."));
    } catch (error) {
      if (session === sessionVersion) textAt("taskFormStatus", error.message || "No se pudo guardar la tarea.");
    } finally {
      if (session === sessionVersion) setSaving(false);
    }
  }

  async function toggle(event) {
    const input = event.target.closest(".task-check input");
    if (!input) return;
    const { taskId } = input.closest(".task-row").dataset;
    const session = sessionVersion;
    toggling.add(taskId);
    input.disabled = true;
    try {
      const task = await requestJson(`/api/tasks/${encodeURIComponent(taskId)}`, {
        method: "PATCH", body: JSON.stringify({ completed: input.checked })
      });
      if (session !== sessionVersion || !currentUser) return;
      applyTask(task);
      textAt("taskAnnouncement", task.completedAt ? "Tarea completada." : "Tarea reabierta.");
      if (currentPanel === "tasksPanel" && (document.activeElement === input || document.activeElement === document.body)) {
        focusById(showCompleted ? "taskDoneFilter" : "taskPendingFilter");
      }
    } catch (error) {
      if (session !== sessionVersion) return;
      render();
      toast(error.message || "No se pudo actualizar la tarea.");
    } finally {
      if (session === sessionVersion) {
        toggling.delete(taskId);
        const current = rows.querySelector(`[data-task-id="${CSS.escape(taskId)}"] input`);
        if (current) current.disabled = false;
      }
    }
  }

  for (const [id, completed] of [["taskPendingFilter", false], ["taskDoneFilter", true]]) {
    byId(id).addEventListener("click", () => { showCompleted = completed; render(); });
  }
  byId("taskRefresh").addEventListener("click", () => loadVisiblePanel(true));
  byId("taskForm").addEventListener("submit", save);
  byId("taskClose").addEventListener("click", close);
  byId("taskCancel").addEventListener("click", close);
  drawer.addEventListener("click", event => { if (event.target === drawer) close(); });
  drawer.addEventListener("cancel", event => { if (saving) event.preventDefault(); });
  rows.addEventListener("change", toggle);
  rows.addEventListener("click", event => {
    const button = event.target.closest(".task-edit");
    if (button) edit(tasks.find(task => task.id === button.closest(".task-row").dataset.taskId));
  });

  return { load, edit, reset };
})();
