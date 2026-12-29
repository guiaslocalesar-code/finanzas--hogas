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

  let selectedDay = "";
  const zone = "America/Argentina/Buenos_Aires";
  const argentina = options => new Intl.DateTimeFormat("es-AR", { ...options, timeZone: zone });
  const calendarTitle = new Intl.DateTimeFormat("es-AR", { month: "long", year: "numeric" });
  const longDay = new Intl.DateTimeFormat("es-AR", { weekday: "long", day: "numeric", month: "long" });
  const dayKey = new Intl.DateTimeFormat("sv-SE", { timeZone: zone });
  const clock = argentina({ hour: "2-digit", minute: "2-digit", hourCycle: "h23" });
  let month = dayKey.format(new Date()).slice(0, 7);
  const capitalize = value => value.charAt(0).toUpperCase() + value.slice(1);
  const atMonth = offset => {
    const [year, number] = month.split("-").map(Number);
    return new Date(year, number - 1 + offset, 1);
  };

  function calendar(pending, now) {
    const first = atMonth(0);
    const end = atMonth(1);
    const dates = new Set(pending.map(task => task.dueDate));
    textAt("taskMonth", capitalize(calendarTitle.format(first)));
    const cells = ["Lu","Ma","Mi","Ju","Vi","Sá","Do"].map(day => `<span>${day}</span>`);
    for (let date = first; date < end; date.setDate(date.getDate()+1)) {
      const key = localDateKey(date);
      const style = date.getDate() === 1 ? `style="grid-column:${(date.getDay()+6)%7+1}"` : "";
      cells.push(`<button type="button" data-day="${key}" ${style} class="${dates.has(key) ? "has-task" : ""}"
        aria-label="${esc(dateFormat.format(date))}${dates.has(key) ? ", con pendientes" : ""}"
        ${key === now ? 'aria-current="date"' : ""} aria-pressed="${key === selectedDay}">${date.getDate()}</button>`);
    }
    byId("taskDays").innerHTML = cells.join("");
  }

  function alertList(pending) {
    const alerts = pending.filter(task => task.dueDate && task.dueTime && task.reminderMinutes && !task.notifiedAt)
      .map(task => ({ task, at: new Date(Date.parse(task.dueDate + "T" + task.dueTime + ":00-03:00") - Number(task.reminderMinutes) * 60000) }))
      .sort((a,b) => a.at - b.at);
    byId("taskAlerts").innerHTML = alerts.length ? alerts.map(({task, at}) =>
      `<button type="button" data-alert="${esc(task.id)}"><small>${esc(argentina({day:"numeric",month:"short"}).format(at))} · ${clock.format(at)} hs</small>
       <strong>${esc(task.title)}</strong></button>`).join("") : "<p>Cuando elijas un aviso para una tarea, vas a ver acá el día y la hora.</p>";
  }

  function render() {
    const now = dayKey.format(new Date());
    const pending = tasks.filter(task => !task.completedAt);
    const completed = tasks.filter(task => task.completedAt);
    const overdue = task => task.dueDate && (task.dueDate < now || (task.dueDate === now && task.dueTime && task.dueTime < clock.format(new Date())));
    const late = pending.filter(overdue).length;
    const todayCount = pending.filter(task => task.dueDate === now && !overdue(task)).length;
    textAt("taskToday", capitalize(displayDate(now, longDay)));
    textAt("taskHeadline", !loaded ? "Mi agenda" : pending.length ? `Tenés ${pending.length} ${pending.length === 1 ? "tarea pendiente" : "tareas pendientes"}` : "Estás al día");
    byId("taskStats").innerHTML = loaded ? `<span><strong>${todayCount}</strong> para hoy</span><span><strong>${late}</strong> vencidas</span><span><strong>${completed.length}</strong> completadas</span>` : "";
    for (const [id, count, label, active] of [["taskPendingFilter", pending.length, "Pendientes", !showCompleted], ["taskDoneFilter", completed.length, "Completadas", showCompleted]]) {
      byId(id).innerHTML = label + (loaded ? `<span>${count}</span>` : "");
      byId(id).setAttribute("aria-pressed", String(active));
    }
    byId("taskDaybar").hidden = !selectedDay;
    textAt("taskDayLabel", selectedDay ? capitalize(displayDate(selectedDay, longDay)) : "");
    calendar(pending, now);
    alertList(pending);
    const shown = (showCompleted ? completed : pending).filter(task => !selectedDay || task.dueDate === selectedDay);
    if (showCompleted) shown.sort((a,b) => b.completedAt.localeCompare(a.completedAt));
    else shown.sort((a,b) => (a.dueDate || "9999-12-31").localeCompare(b.dueDate || "9999-12-31") ||
      (a.dueTime || "24:00").localeCompare(b.dueTime || "24:00") || b.createdAt.localeCompare(a.createdAt));
    rows.innerHTML = shown.map(task => {
      const due = task.dueDate === now ? "Hoy" : displayDate(task.dueDate, dateFormat);
      const label = task.completedAt ? "Completada el " + argentina({dateStyle:"medium"}).format(new Date(task.completedAt)) :
        (overdue(task) ? "Vencida · " : "") + due + (task.dueTime ? " · " + task.dueTime + " hs" : "");
      const tone = task.completedAt ? "" : overdue(task) ? "task-overdue" : task.dueDate === now ? "task-due-today" : "";
      return `<li class="task-row" data-task-id="${esc(task.id)}">
        <button class="task-name" type="button"><strong>${esc(task.title)}</strong>
          <small class="${tone}">${esc(label)}${task.reminderMinutes && !task.completedAt ? uiIcon("bell") + (task.notifiedAt ? "Avisado" : "Aviso") : ""}</small>
          ${task.notes ? `<p>${esc(task.notes)}</p>` : ""}
        </button>
        <div class="task-row-actions">
          <button type="button" class="mini-btn task-edit" aria-label="Editar ${esc(task.title)}">Editar</button>
          <button type="button" class="mini-btn task-toggle" data-complete="${!task.completedAt}" ${toggling.has(task.id) ? "disabled" : ""}
            aria-label="${task.completedAt ? "Reabrir" : "Completar"} ${esc(task.title)}">
            ${uiIcon(task.completedAt ? "refresh" : "checklist")}${task.completedAt ? "Reabrir" : "Completar"}
          </button>
        </div>
      </li>`;
    }).join("");
    byId("taskEmpty").hidden = !loaded || shown.length > 0;
    textAt("taskEmptyTitle", selectedDay ? "Sin tareas para esta fecha" : showCompleted ? "Todavía no hay tareas completadas" : pending.length ? "Sin tareas para hoy" : "Tu lista está libre");
    textAt("taskEmptyText", showCompleted ? "Acá podés revisar y reabrir las tareas que marcaste." : "¿Qué querés tener presente?");
  }

  function selectDay(value) {
    selectedDay = value;
    if (value) {
      month = value.slice(0, 7);
      showCompleted = false;
    }
    render();
    if (value) rows.closest(".task-board").scrollIntoView({block:"nearest"});
  }

  function scheduleOptions() {
    const time = byId("taskTime");
    const date = byId("taskDueDate");
    const reminder = byId("taskReminder");
    if (!date.value && document.activeElement === date) time.value = "";
    date.required = Boolean(time.value);
    reminder.disabled = !(date.value && time.value);
    if (reminder.disabled) reminder.value = "";
    textAt("taskReminderHint", reminder.disabled ? "Elegí fecha y hora para habilitar el aviso." :
      reminder.value ? "Cabeza puede leer este aviso por MCP. Para recibirlo, conectá el complemento y programá la revisión en Cabeza." :
      "Podés elegir con cuánta anticipación querés el aviso.");
  }

  async function remove() {
    if (saving || !draft?.existing) return;
    const button = byId("taskDelete");
    if (button.dataset.confirm !== "yes") {
      button.dataset.confirm = "yes";
      button.textContent = "Sí, eliminar";
      textAt("taskFormStatus", "¿Eliminar esta tarea y su aviso? Esta acción es permanente.");
      return;
    }
    const { id } = draft;
    const session = sessionVersion;
    setSaving(true);
    textAt("taskFormStatus", "");
    try {
      await requestJson("/api/tasks/" + encodeURIComponent(id), { method: "DELETE" });
      if (session !== sessionVersion || !currentUser) return;
      loadVersion++;
      tasks = tasks.filter(task => task.id !== id);
      render();
      drawer.close();
      toast("Tarea eliminada");
    } catch (error) {
      if (session === sessionVersion) textAt("taskFormStatus", error.message || "No se pudo eliminar.");
    } finally {
      if (session === sessionVersion) setSaving(false);
    }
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
    for (const id of ["taskClose", "taskCancel", "taskSave", "taskDelete"]) byId(id).disabled = value;
    textAt("taskSave", value ? "Guardando…" : "Guardar tarea");
  }

  function reset() {
    sessionVersion++;
    loadVersion++;
    tasks = [];
    toggling.clear();
    loaded = false;
    showCompleted = false;
    selectedDay = "";
    month = dayKey.format(new Date()).slice(0,7);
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
    setVal("taskDueDate", task ? task.dueDate : selectedDay);
    setVal("taskTime", task?.dueTime || "");
    setVal("taskReminder", task?.reminderMinutes || "");
    byId("taskDelete").hidden = !task;
    byId("taskDelete").dataset.confirm = "";
    textAt("taskDelete", "Eliminar");
    scheduleOptions();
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
    const input = { dueTime: byId("taskTime").value, reminderMinutes: byId("taskReminder").value,
      title: byId("taskTitle").value.trim(), dueDate: byId("taskDueDate").value, notes: byId("taskNotes").value.trim() };
    if (!input.dueDate) input.dueTime = "";
    if (!input.dueTime) input.reminderMinutes = "";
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
      if (selectedDay && selectedDay !== task.dueDate) selectedDay = "";
      if (task.dueDate) month = task.dueDate.slice(0,7);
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

  async function toggle(button) {
    const { taskId } = button.closest(".task-row").dataset;
    if (toggling.has(taskId)) return;
    const session = sessionVersion;
    toggling.add(taskId);
    button.disabled = true;
    try {
      const task = await requestJson(`/api/tasks/${encodeURIComponent(taskId)}`, {
        method: "PATCH", body: JSON.stringify({ completed: button.dataset.complete === "true" })
      });
      if (session !== sessionVersion || !currentUser) return;
      applyTask(task);
      textAt("taskAnnouncement", task.completedAt ? "Tarea completada." : "Tarea reabierta.");
      if (currentPanel === "tasksPanel" && (document.activeElement === button || document.activeElement === document.body)) {
        focusById(showCompleted ? "taskDoneFilter" : "taskPendingFilter");
      }
    } catch (error) {
      if (session !== sessionVersion) return;
      render();
      toast(error.message || "No se pudo actualizar la tarea.");
    } finally {
      if (session === sessionVersion) {
        toggling.delete(taskId);
        const current = rows.querySelector(`[data-task-id="${CSS.escape(taskId)}"] .task-toggle`);
        if (current) current.disabled = false;
      }
    }
  }

  for (const [id, completed] of [["taskPendingFilter", false], ["taskDoneFilter", true]]) {
    byId(id).addEventListener("click", () => { showCompleted = completed; render(); });
  }
  for (const [id, offset] of [["taskPrev",-1],["taskNext",1]]) {
    byId(id).addEventListener("click", () => {
      month = localDateKey(atMonth(offset)).slice(0,7);
      selectDay("");
    });
  }
  byId("taskDays").addEventListener("click", event => {
    const button = event.target.closest("[data-day]");
    if (button) selectDay(selectedDay === button.dataset.day ? "" : button.dataset.day);
  });
  byId("taskAlerts").addEventListener("click", event => {
    const button = event.target.closest("[data-alert]");
    if (button) edit(tasks.find(task => task.id === button.dataset.alert));
  });
  byId("taskCopy").addEventListener("click", async () => {
    try {
      await navigator.clipboard.writeText(byId("taskPrompt").textContent);
      toast("Pedido copiado para Cabeza");
    } catch {
      toast("Seleccioná el texto y copialo.");
    }
  });
  byId("taskClear").addEventListener("click", () => selectDay(""));
  byId("taskTodayButton").addEventListener("click", () => selectDay(dayKey.format(new Date())));
  byId("taskDelete").addEventListener("click", remove);
  byId("taskForm").addEventListener("input", () => {
    byId("taskDelete").dataset.confirm = "";
    textAt("taskDelete", "Eliminar");
    textAt("taskFormStatus", "");
  });
  for (const id of ["taskDueDate","taskTime","taskReminder"]) byId(id).addEventListener("input", scheduleOptions);
  byId("taskRefresh").addEventListener("click", () => loadVisiblePanel(true));
  byId("taskForm").addEventListener("submit", save);
  byId("taskClose").addEventListener("click", close);
  byId("taskCancel").addEventListener("click", close);
  drawer.addEventListener("click", event => { if (event.target === drawer) close(); });
  drawer.addEventListener("cancel", event => { if (saving) event.preventDefault(); });
  rows.addEventListener("click", event => {
    const toggleButton = event.target.closest(".task-toggle");
    if (toggleButton) return toggle(toggleButton);
    const button = event.target.closest(".task-edit, .task-name");
    if (button) edit(tasks.find(task => task.id === button.closest(".task-row").dataset.taskId));
  });

  document.addEventListener("visibilitychange", () => {
    if (!document.hidden && currentUser && currentPanel === "tasksPanel" && !drawer.open &&
        !quickUnlockState.pending && Date.now() - lastOverviewAt < 30000) {
      loadVisiblePanel(true);
    }
  });
  return { load, edit, reset };
})();
