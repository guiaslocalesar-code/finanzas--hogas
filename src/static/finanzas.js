"use strict";

const panelDetails = {
  summaryPanel: { title: "Inicio", month: true, action: "Nuevo movimiento", mainTab: "summaryPanel" },
  activityPanel: { title: "Movimientos", month: true, action: "Nuevo movimiento", mainTab: "activityPanel" },
  cardsPanel: { title: "Tarjetas", action: "Agregar", mainTab: "cardsPanel" },
  duePanel: { title: "Vencimientos", subtitle: "Calendario y estado de tus pagos", month: true, action: "Nuevo vencimiento" },
  budgetsPanel: { title: "Presupuestos", month: true, action: "Nuevo presupuesto" },
  reportsPanel: { title: "Reportes", subtitle: "Análisis de los movimientos del hogar", month: true },
  goalsPanel: { title: "Objetivos", action: "Nuevo objetivo" },
  tasksPanel: { title: "Tareas", action: "Nueva tarea" },
  settingsPanel: { title: "Configuración", action: "Nuevo usuario", adminOnly: true },
  statementsPanel: { title: "Resúmenes", month: true, mainTab: "cardsPanel" },
  installmentsPanel: { title: "Cuotas", action: "Nueva cuota", mainTab: "cardsPanel" },
  reimbursementsPanel: { title: "Reintegros", action: "Nuevo reintegro" }
};

const amountFormats = {
  ARS: new Intl.NumberFormat("es-AR", { style: "currency", currency: "ARS", minimumFractionDigits: 0, maximumFractionDigits: 2 }),
  USD: new Intl.NumberFormat("es-AR", { style: "currency", currency: "USD", currencyDisplay: "code", minimumFractionDigits: 0, maximumFractionDigits: 2 })
};
const shortDate = new Intl.DateTimeFormat("es-AR", { day: "numeric", month: "short" });
const longDate = new Intl.DateTimeFormat("es-AR", { weekday: "long", day: "numeric", month: "long" });
const chartNumber = new Intl.NumberFormat("es-AR", { notation: "compact", maximumFractionDigits: 1 });
const percentage = new Intl.NumberFormat("es-AR", { style: "percent", maximumFractionDigits: 1 });
const reportColors = ["var(--chart-a)", "var(--report-mint)", "var(--report-blue)", "var(--report-sage)", "var(--report-teal)", "var(--report-slate)"];

function renderDonutArcs(slices) {
  const visible = slices.filter(({ amount }) => amount > 0);
  const total = visible.reduce((sum, { amount }) => sum + amount, 0);
  const ring = 'cx="60" cy="60" r="48" pathLength="100" transform="rotate(-90 60 60)"';
  const strokeWidth = 13;
  const circumference = 2 * Math.PI * 48;
  const gap = 2;
  const drawable = 100 - visible.length * gap;
  let start = gap / 2;
  const arcs = visible.map(({ amount, color }) => {
    if (visible.length === 1) return `<circle ${ring} stroke="${color}" stroke-width="${strokeWidth}"/>`;
    const length = amount / total * drawable;
    // Keep a rounded cap inside its slice even when the category represents a fraction of a percent.
    const width = Math.min(strokeWidth, length * circumference / 100 * 0.98);
    const cap = width * 100 / circumference;
    const arc = `<circle ${ring} stroke="${color}" stroke-width="${width}" stroke-dasharray="${length - cap} 100"
      stroke-dashoffset="${-(start + cap / 2)}"/>`;
    start += length + gap;
    return arc;
  });
  return `<svg class="donut-arcs" viewBox="0 0 120 120" aria-hidden="true">${arcs.join("")}</svg>`;
}

let selectedDueDate = "";
let selectedDueGroup = "all";

function resetFinanceView() {
  window.cardWorkspace?.reset();
  window.taskList?.reset();
  selectedDueDate = "";
  selectedDueGroup = "all";
  txs = [];
  cards = [];
  statements = [];
  installments = [];
  accountsPayable = [];
  budgets = [];
  budgetSummary = null;
  dashboardData = null;
  setVal("transactionSearch", "");
  setVal("transactionCategoryFilter", "");
  setVal("transactionRange", "month");
  setVal("transactionPersonFilter", "");
  setVal("transactionTypeFilter", "");
  setVal("transactionPaymentAccountFilter", "");
}

function uiIcon(name) {
  return `<svg class="ui-icon" aria-hidden="true"><use href="#fh-${name}"></use></svg>`;
}

function displayMoney(value, currency = "ARS") {
  return (amountFormats[currency] || amountFormats.ARS).format(Number(value) || 0);
}

function displayDate(value, formatter = shortDate) {
  if (!value) return "Sin fecha";
  const date = new Date(`${value}T00:00:00`);
  return Number.isNaN(date.getTime()) ? value : formatter.format(date);
}

function localDateKey(date = new Date()) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

function textAt(id, value) {
  byId(id).textContent = value;
}

function activateFinancePanel(panelId) {
  const page = panelDetails[panelId];
  if (!page) return;
  byId("appShell").dataset.panel = panelId;
  textAt("pageTitle", page.title);
  textAt("pageSubtitle", page.subtitle || "");
  byId("pageSubtitle").hidden = !page.subtitle;
  byId("periodControl").parentElement.hidden = !page.month;
  renderCreateDock(panelId);
  qsa(".bottom-nav > .nav-tab").forEach(button => {
    const active = button.dataset.panel === page.mainTab;
    button.classList.toggle("on", active);
    if (active) button.setAttribute("aria-current", "page");
    else button.removeAttribute("aria-current");
  });
  byId("moreNavButton").classList.toggle("on", !page.mainTab);
  if (panelId === "activityPanel") renderList();
  if (panelId === "reportsPanel") renderReports();
  if (panelId === "cardsPanel") renderCards();
  if (panelId === "duePanel") renderAccountsPayable();
}

const movementChoices = [["income", "Registrar ingreso", "arrowUp"], ["expense", "Registrar gasto", "arrowDown"]];
const createChoices = {
  summaryPanel: movementChoices,
  activityPanel: movementChoices,
  cardsPanel: [["card", "Agregar tarjeta", "card"], ["record", "Registrar consumo", "activity"], ["import", "Importar resumen", "calendar"]]
};

function closeCreateChoices(restoreFocus = false) {
  const choices = byId("createChoices");
  if (choices.hidden) return;
  choices.hidden = true;
  const fab = byId("globalFab");
  fab.setAttribute("aria-expanded", "false");
  if (restoreFocus) fab.focus({ preventScroll: true });
}

function renderCreateDock(panelId) {
  closeCreateChoices();
  const page = panelDetails[panelId];
  const available = page.action && (!page.adminOnly || currentUser?.role === "superadmin");
  byId("createDock").hidden = !available;
  if (!available) return;

  const fab = byId("globalFab");
  const options = createChoices[panelId];
  textAt("globalFabLabel", page.action);
  fab.setAttribute("aria-label", options && panelId === "cardsPanel" ? "Agregar en Tarjetas" : page.action);
  if (options) {
    fab.setAttribute("aria-expanded", "false");
    fab.setAttribute("aria-controls", "createChoices");
  } else {
    fab.removeAttribute("aria-expanded");
    fab.removeAttribute("aria-controls");
  }
  byId("createChoices").innerHTML = (options || []).map(([value, label, icon]) =>
    '<button type="button" data-create="' + value + '">' + uiIcon(icon) + '<span>' + label + '</span></button>').join("");
}

function bindCreateDock() {
  const dock = byId("createDock");
  const fab = byId("globalFab");
  const choices = byId("createChoices");
  fab.addEventListener("click", () => {
    if (!createChoices[currentPanel]) {
      handleFab();
      return;
    }
    if (!choices.hidden) {
      closeCreateChoices();
      return;
    }
    choices.hidden = false;
    fab.setAttribute("aria-expanded", "true");
    choices.querySelector("button")?.focus();
  });
  choices.addEventListener("click", (event) => {
    const button = event.target.closest("button[data-create]");
    if (!button) return;
    closeCreateChoices(true);
    handleFab(button.dataset.create);
  });
  document.addEventListener("pointerdown", (event) => {
    if (!dock.contains(event.target)) closeCreateChoices();
  });
  dock.addEventListener("focusout", (event) => {
    if (event.relatedTarget && !dock.contains(event.relatedTarget)) closeCreateChoices();
  });
  dock.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && !choices.hidden) {
      event.preventDefault();
      closeCreateChoices(true);
    }
  });
}

function initTheme() {
  let choice;
  try { choice = localStorage.getItem("fh_theme"); } catch {}
  setAppTheme(choice === "dark" || choice === "light" ? choice : (matchMedia("(prefers-color-scheme:dark)").matches ? "dark" : "light"));
  byId("themeTgl").addEventListener("click", () => {
    setAppTheme(document.documentElement.dataset.theme === "dark" ? "light" : "dark");
  });
  byId("budgetCategory").innerHTML = CATS.expense.map(name => `<option>${esc(name)}</option>`).join("");
}

function setAppTheme(theme) {
  document.documentElement.dataset.theme = theme;
  setThemeIcon(theme);
  byId("themeLight").setAttribute("aria-pressed", String(theme === "light"));
  byId("themeDark").setAttribute("aria-pressed", String(theme === "dark"));
  try { localStorage.setItem("fh_theme", theme); } catch {}
}

function categoryIcon(category, type = "expense") {
  if (type === "income") return "bag";
  if (/mercado|comida|restaurante|aliment/i.test(category)) return "cart";
  if (/alquiler|hogar|vivienda/i.test(category)) return "home";
  if (/servicios|luz|internet/i.test(category)) return "spark";
  if (/tarjeta/i.test(category)) return "card";
  return "activity";
}

function summaryForMonth(yearMonth) {
  let income = 0, expense = 0;
  for (const movement of txs) {
    if (!movement.date.startsWith(yearMonth + "-")) continue;
    if (movement.type === "income") income += movement.amount;
    else if (movement.type === "expense") expense += movement.amount;
  }
  return { income, expense, balance: income - expense };
}

function recentMonths() {
  return Array.from({ length: 6 }, (_, index) => {
    const date = new Date(curDate.getFullYear(), curDate.getMonth() - 5 + index, 1);
    const key = localDateKey(date).slice(0, 7);
    return { ...summaryForMonth(key), label: MNS_S[date.getMonth()] };
  });
}

function render() {
  const month = summaryForMonth(activeYearMonth());
  const balance = month.balance;
  textAt("kBal", displayMoney(balance));
  textAt("kInc", displayMoney(month.income));
  textAt("kExp", displayMoney(month.expense));
  textAt("kBalSub", balance < 0 ? "Déficit" : "");
  textAt("kIncSub", "");
  textAt("kExpSub", "");
  textAt("sidebarUserName", currentUser?.displayName || currentUser?.username || "Mi hogar");
  renderFlowChart("homeFlowChart", recentMonths());
  renderRecentMovements();
  renderList();
  renderDuePayments();
  renderAccountsPayable();
  renderBudgets();
  renderCards();
  if (currentPanel === "reportsPanel") renderReports();
}

function renderFlowChart(id, months) {
  const peak = Math.max(1, ...months.flatMap(month => [month.income, month.expense]));
  const interval = 10 ** Math.floor(Math.log10(peak));
  const max = Math.ceil(peak / interval) * interval;
  const ticks = [max, max * .75, max * .5, max * .25, 0];
  byId(id).innerHTML = `<div class="flow-chart"><div class="chart-axis" aria-hidden="true">${ticks.map(value => `<span>${chartNumber.format(value)}</span>`).join("")}</div>
    <div class="chart-columns" role="img" aria-label="${esc(months.map(m => `${m.label}, ingresos ${displayMoney(m.income)}, gastos ${displayMoney(m.expense)}`).join(". "))}">
      ${months.map(m => `<div class="chart-column"><div class="chart-bars" title="${esc(`${m.label}: ${displayMoney(m.income)} de ingresos, ${displayMoney(m.expense)} de gastos`)}">
        <span style="height:${Math.max(0, m.income / max * 100)}%"></span><span style="height:${Math.max(0, m.expense / max * 100)}%"></span>
      </div><span class="chart-month">${m.label}</span></div>`).join("")}
    </div></div>`;
}

function movementIdentity(movement) {
  const description = String(movement.description || "").trim();
  const explicit = String(movement.title || "").trim();
  const text = `${explicit} ${description} ${movement.category}`;
  const pedidos = text.match(/\bpedidos\s*ya(?:\s+market)?\b/i);
  const uber = text.match(/\buber(?:\s+(?:eats|moto|flash|one))?\b/i);
  const brandMatch = [pedidos, uber].filter(Boolean).sort((a,b) => a.index - b.index)[0];
  const brand = brandMatch === pedidos && pedidos ? "pedidosya" : brandMatch ? "uber" : "";
  const fallback = description.split(/\s+[—–|]\s+|[.!?](?:\s|$)|\r?\n|,\s+cuota\b|\s+cuota\s+\d+\//i)[0].trim();
  const short = brandMatch && (brandMatch.index <= explicit.length + 3 || !explicit)
    ? brandMatch[0].replace(/^pedidos\s*ya/i,"PedidosYa").replace(/^uber/i,"Uber")
    : fallback;
  const label = explicit || short || movement.category || "Movimiento";
  const chars = Array.from(label);
  return { label: chars.length > 60 ? `${chars.slice(0,59).join("").trimEnd()}…` : label, brand };
}

function movementIcon(movement, brand) {
  return brand
    ? `<span class="row-icon merchant-icon"><img src="/brand-${brand}.jpg" width="34" height="34" alt="${brand === "uber" ? "Uber" : "PedidosYa"}"></span>`
    : `<span class="row-icon">${uiIcon(categoryIcon(movement.category, movement.type))}</span>`;
}

const movementPaymentLabels = {
  cash:"Efectivo", transfer:"Transferencia", mercado_pago:"Mercado Pago",
  credit_card:"Tarjeta de crédito", debit_card:"Tarjeta de débito", prepaid_card:"Tarjeta prepaga", other:"Otro medio"
};
const movementSummaryLabels = {
  paid:"Resumen pagado", partial:"Resumen con pago parcial", pending:"Resumen por pagar", unknown:"Pago del resumen sin confirmar"
};

function paymentHint(movement) {
  const description = String(movement.description || "").toLowerCase().normalize("NFD").replace(/\p{Diacritic}/gu, "");
  if (/\b(?:pago (?:del resumen|de tarjeta)|pago tarjeta)\b/.test(description)) return "";
  if (/\b(?:tarjeta de credito|consumo de credito|compra en credito)\b/.test(description)) return "credit_card";
  if (/\btarjeta de debito\b/.test(description)) return "debit_card";
  if (/\b(?:medio de pago:\s*|(?:pago |pagado |abono )?(?:por|via|con) )mercado\s*pago\b/.test(description)) return "mercado_pago";
  if (/\b(?:en efectivo|medio de pago:\s*efectivo)\b/.test(description)) return "cash";
  if (/\b(?:por transferencia|via transferencia|medio de pago:\s*transferencia)\b/.test(description)) return "transfer";
  return /\b(?:visa|mastercard|american express|cabal)\b/.test(description) ? "card" : "";
}

function movementPayment(movement) {
  const links = dashboardData?.movementPayments;
  const link = links && Object.hasOwn(links, movement.id) ? links[movement.id] : null;
  const cardId = link?.cardId || movement.paymentCardId;
  const card = dashboardData?.paymentCards?.find((item) => item.cardId === cardId);
  const linkedType = card?.cardType ? `${card.cardType}_card` : "";
  const method = link ? linkedType || (movement.paymentMethod?.endsWith("_card") ? movement.paymentMethod : "card")
    : movement.paymentMethod || paymentHint(movement);
  const account = method === "mercado_pago" ? mercadoPagoAccounts.find((item) => item.id === movement.paymentAccountId) : null;
  const label = card?.label || (account ? `${account.provider} · ${account.holder}`
    : method === "card" ? "Tarjeta" : movementPaymentLabels[method]);
  const isCredit = method === "credit_card" || method === "card";
  const summary = link && isCredit ? movementSummaryLabels[link.summary] : isCredit ? "Resumen sin vincular" : "";
  return { label: label || (movement.type === "expense" ? "Medio de pago sin indicar" : ""), summary };
}

function movementMeta(movement, showDate = false) {
  const { label, summary } = movementPayment(movement);
  const parts = [showDate ? displayDate(movement.date) : "", label, summary].filter(Boolean);
  return parts.length ? `<small class="movement-payment-meta">${parts.map((part) => `<span>${esc(part)}</span>`).join("")}</small>` : "";
}

function setMovementPaymentCards(cardId = "") {
  const method = byId("movementPaymentMethod").value;
  const cardSelect = byId("movementPaymentCard");
  const isCard = ["credit_card", "debit_card", "prepaid_card"].includes(method);
  byId("movementPaymentCardGroup").hidden = !isCard;
  const cards = (dashboardData?.paymentCards || []).filter((card) => !card.cardType || `${card.cardType}_card` === method);
  cardSelect.replaceChildren(new Option("Sin elegir tarjeta", ""), ...cards.map((card) => new Option(card.label, card.cardId)));
  if (isCard && cardId && !cards.some((card) => card.cardId === cardId)) cardSelect.add(new Option("Tarjeta guardada", cardId));
  cardSelect.value = isCard ? cardId : "";
  const accountGroup = byId("movementPaymentAccountGroup");
  accountGroup.hidden = method !== "mercado_pago" || !mercadoPagoAccounts.length;
  if (accountGroup.hidden) setVal("movementPaymentAccount", "");
}

function setMovementPaymentForm(movement) {
  const methodSelect = byId("movementPaymentMethod");
  methodSelect.replaceChildren(new Option("Sin indicar", ""), ...Object.entries(movementPaymentLabels).map(([key,label]) => new Option(label,key)));
  methodSelect.value = movement?.paymentMethod || "";
  setMovementPaymentCards(movement?.paymentCardId);
  setVal("movementPaymentAccount", movement?.paymentAccountId || "");
  const payment = movement && movementPayment(movement);
  byId("movementPaymentStatus").textContent = payment?.summary || "";
}

function renderRecentMovements() {
  const movements = getMonthTxs().sort((a, b) => b.date.localeCompare(a.date)).slice(0, 5);
  byId("recentMovements").innerHTML = movements.length ? movements.map(movement => {
    const { label, brand } = movementIdentity(movement);
    return `
    <button class="mini-row recent-row" type="button" data-ui-action="edit-movement" data-value="${esc(movement.id)}">
      ${movementIcon(movement,brand)}
      <span class="row-main"><strong title="${esc(label)}">${esc(label)}</strong>${movementMeta(movement,true)}</span>
      <strong class="${movement.type === "income" ? "money-in" : ""}">${movement.type === "income" ? "+" : "−"}${esc(displayMoney(movement.amount))}</strong>
    </button>`;
  }).join("") : '<div class="empty-card"><p>Sin movimientos en el período.</p></div>';
}

function renderList() {
  const categorySelect = byId("transactionCategoryFilter");
  const category = categorySelect.value;
  const categories = Array.from(new Set(txs.map(movement => movement.category).filter(Boolean))).sort((a, b) => a.localeCompare(b, "es"));
  categorySelect.innerHTML = '<option value="">Todas las categorías</option>' + categories.map(value => `<option>${esc(value)}</option>`).join("");
  categorySelect.value = categories.includes(category) ? category : "";
  const search = byId("transactionSearch").value.trim().toLocaleLowerCase("es");
  const personFilter = byId("transactionPersonFilter").value;
  const typeFilter = byId("transactionTypeFilter").value;
  const paymentAccountFilter = byId("transactionPaymentAccountFilter").value;
  const range = byId("transactionRange").value;
  const today = new Date();
  const now = localDateKey(today);
  const since = range === "30" || range === "90" ? localDateKey(new Date(today.getFullYear(), today.getMonth(), today.getDate() - Number(range) + 1)) : "";
  const people = new Map(assignees.map(person => [person.userId, person.displayName]));
  const rows = txs.filter(movement =>
    (!categorySelect.value || movement.category === categorySelect.value) &&
    (!typeFilter || movement.type === typeFilter) &&
    (!paymentAccountFilter || movement.paymentAccountId === paymentAccountFilter) &&
    (!personFilter || (personFilter === "unassigned" ? !movement.assignedUserId : movement.assignedUserId === personFilter)) &&
    (range !== "month" || movement.date.startsWith(activeYearMonth() + "-")) &&
    (!since || (movement.date >= since && movement.date <= now)) &&
    (!search || `${movementIdentity(movement).label} ${movement.description} ${movement.category} ${movementPayment(movement).label} ${people.get(movement.assignedUserId) || ""}`.toLocaleLowerCase("es").includes(search))
  ).sort((a,b) => b.date.localeCompare(a.date));
  const list = byId("txList");
  if (!rows.length) {
    list.innerHTML = '<div class="empty-card"><p>No hay movimientos para estos filtros.</p></div>';
    return;
  }
  let previousDate = "";
  list.innerHTML = rows.map(movement => {
    const dayHeading = previousDate === movement.date ? "" : `<div class="activity-date-group">${esc(displayDate(movement.date, longDate))}</div>`;
    previousDate = movement.date;
    const person = people.get(movement.assignedUserId) || (movement.assignedUserId ? "Persona inactiva" : "Sin asignar");
    const { label, brand } = movementIdentity(movement);
    const income = movement.type === "income";
    return `${dayHeading}<article class="activity-row" data-transaction-id="${esc(movement.id)}">
      <span class="activity-date">${esc(displayDate(movement.date))}</span>
      <button class="activity-entry" type="button" data-tx-action="edit" aria-label="Editar ${esc(label)}">${movementIcon(movement,brand)}<span><strong>${esc(label)}</strong><small>${esc(person)} · ${esc(movement.category)}</small>${movementMeta(movement)}</span></button>
      <span class="activity-person">${esc(person)}</span><span class="activity-category">${esc(movement.category)}</span>
      <span class="activity-amount ${income ? "money-in" : "money-out"}">${income ? "+" : "−"}${esc(displayMoney(movement.amount))}</span>
    </article>`;
  }).join("");
}

function renderReports() {
  const months = recentMonths();
  const selected = months[5], previous = months[4];
  const concepts = [
    { key: "income", label: "Ingresos", icon: "arrowUp", tone: "income" },
    { key: "expense", label: "Gastos", icon: "arrowDown", tone: "expense" },
    { key: "balance", label: "Balance", icon: "activity", tone: "" }
  ];
  function variation(concept) {
    const before = previous[concept.key];
    if (!before) return '<span class="sheet-sub">—</span>';
    const change = (selected[concept.key] - before) / Math.abs(before);
    const favorable = concept.key === "expense" ? change < 0 : change > 0;
    const tone = change ? (favorable ? "money-in" : "money-out") : "";
    return `<span class="${tone}">${change > 0 ? "+" : ""}${percentage.format(change)}</span>`;
  }
  byId("reportKpis").innerHTML = concepts.map(concept => `<div class="kpi-card kpi-icon-card"><span class="metric-icon ${concept.tone}">${uiIcon(concept.icon)}</span><div><div class="kpi-label">${concept.label}</div><div class="kpi-val">${esc(displayMoney(selected[concept.key]))}</div><div class="kpi-sub">${variation(concept)} vs. ${previous.label}</div></div></div>`).join("");
  renderFlowChart("reportFlowChart", months);
  renderBalanceChart(months);
  renderReportCategories(selected.expense);
  byId("reportComparison").innerHTML = `<table class="comparison-table"><thead><tr><th scope="col">Concepto</th><th scope="col">${selected.label}</th><th scope="col">${previous.label}</th><th scope="col">Var.</th></tr></thead><tbody>${concepts.map(concept => `<tr><th scope="row">${concept.label}</th><td>${esc(displayMoney(selected[concept.key]))}</td><td>${esc(displayMoney(previous[concept.key]))}</td><td>${variation(concept)}</td></tr>`).join("")}</tbody></table>`;
}

function renderBalanceChart(months) {
  const balances = months.map(month => month.balance);
  const top = Math.max(1, ...balances);
  const bottom = Math.min(0, ...balances);
  const points = balances.map((amount, index) => [50 + index * 55, 12 + (top - amount) / (top - bottom) * 125]);
  const line = points.map(point => point.join(",")).join(" ");
  const baseline = 12 + top / (top - bottom) * 125;
  const label = months.map(month => `${month.label}: ${displayMoney(month.balance)}`).join(". ");
  byId("reportBalanceChart").innerHTML = `<svg class="balance-plot" viewBox="0 0 355 168" role="img" aria-label="${esc(label)}">
    ${[0,1,2,3,4].map(index => {
      const y = 12 + index * 31.25;
      const value = top - (top - bottom) * index / 4;
      return `<line class="chart-grid-line" x1="50" x2="325" y1="${y}" y2="${y}"></line><text class="balance-label" x="43" y="${y+3}" text-anchor="end">${chartNumber.format(value)}</text>`;
    }).join("")}
    <polygon class="balance-area" points="50,${baseline} ${line} 325,${baseline}"></polygon><polyline class="balance-line" points="${line}"></polyline>
    ${points.map(([x,y], i) => `<circle class="balance-point" cx="${x}" cy="${y}" r="3"><title>${esc(`${months[i].label}: ${displayMoney(balances[i])}`)}</title></circle><text class="balance-label" x="${x}" y="158" text-anchor="middle">${months[i].label}</text>`).join("")}
  </svg><p class="chart-current">Balance del mes: <strong>${esc(displayMoney(balances[5]))}</strong></p>`;
}

function renderReportCategories(total) {
  const categories = new Map();
  for (const movement of getMonthTxs()) {
    if (movement.type !== "expense") continue;
    categories.set(movement.category, (categories.get(movement.category) || 0) + movement.amount);
  }
  const sorted = [...categories.entries()].filter(([, amount]) => amount > 0).sort((a,b) => b[1] - a[1]);
  if (!total || !sorted.length) {
    byId("reportCategories").innerHTML = '<div class="empty-card"><p>Sin gastos en el período.</p></div>';
    return;
  }
  const groups = sorted.slice(0, 5);
  if (sorted.length > 5) {
    const label = groups.some(([name]) => name === "Otros") ? "Otras categorías" : "Otros";
    groups.push([label, sorted.slice(5).reduce((sum, [, amount]) => sum + amount, 0)]);
  }
  const slices = groups.map(([name, amount], index) => ({ name, amount, color: reportColors[index] }));
  const formattedTotal = displayMoney(total);
  byId("reportCategories").innerHTML = `
    <div class="category-layout">
      <div class="report-donut">
        ${renderDonutArcs(slices)}
        <div class="report-donut-label"><small>Gastos</small><strong style="--total-length:${formattedTotal.length}">${esc(formattedTotal)}</strong></div>
      </div>
      <div class="category-breakdown">
        <ul class="category-legend" aria-label="Desglose de gastos por categoría">
          ${slices.map(({ name, amount, color }) => `<li>
            <span class="legend-dot" style="--dot:${color}" aria-hidden="true"></span>
            <span class="category-name">${esc(name)}</span>
            <span class="category-share">${percentage.format(amount / total)}</span>
            <strong class="category-amount">${esc(displayMoney(amount))}</strong>
          </li>`).join("")}
        </ul>
        <div class="category-total"><span>Total</span><strong>${esc(formattedTotal)}</strong></div>
      </div>
    </div>`;
}

function renderCards() {
  if (currentPanel === "cardsPanel") window.cardWorkspace?.render();
}

function dueEntries() {
  const today = localDateKey();
  const classify = (dueDate, paid) => paid ? "paid" : (dueDate && dueDate < today ? "late" : "upcoming");
  const cardsDue = (dashboardData?.statementPayments || []).map(normalizedPaymentItem).map(item => {
    const paid = item.status === "PAID";
    return { id:item.summaryId, category:"Tarjeta", title:item.cardLabel || item.issuer, date:item.dueDate, amount:paid ? item.totalAmount : item.remainingAmount, currency:"ARS", group:classify(item.dueDate,paid), action:"pay-statement" };
  });
  const bills = accountsPayable.map(item => {
    const paid = item.status === "PAID";
    return { id:item.id, category:"Cuenta", title:item.description, date:item.dueDate, amount:paid ? item.amount : Math.max(0,item.amount-item.paidAmount), currency:item.currency || "ARS", group:classify(item.dueDate,paid), action:"pay-account" };
  });
  const movements = txs.filter(item => item.type === "expense" && item.dueDate).map(item => ({
    id:item.id, category:item.category, title:item.description || item.category, date:item.dueDate, amount:item.amount, currency:"ARS", group:classify(item.dueDate,false), action:"pay-movement"
  }));
  return [...cardsDue,...bills,...movements].filter(item => item.amount > 0).sort((a,b) => (a.date || "9999").localeCompare(b.date || "9999"));
}

function renderDuePayments() {
  const items = dueEntries().filter(item => item.group !== "paid").slice(0, 5);
  textAt("homeDueHeading", items.some(item => item.group === "late") ? "Vencimientos pendientes" : "Próximos vencimientos");
  byId("duePaymentsList").innerHTML = items.length ? items.map(item => `<div class="mini-row due-mini-row"><span class="row-icon">${uiIcon(item.category === "Tarjeta" ? "card" : categoryIcon(item.category))}</span><span class="row-main"><strong>${esc(item.title)}</strong><small>${item.group === "late" ? "Venció" : "Vence"} ${esc(displayDate(item.date))}</small></span><strong class="${item.group === "late" ? "money-out" : ""}">${esc(displayMoney(item.amount,item.currency))}</strong></div>`).join("") : '<div class="empty-card"><p>No hay pagos pendientes.</p></div>';
}

function chooseDueDate(value) {
  selectedDueDate = selectedDueDate === value ? "" : value;
  renderAccountsPayable();
}

function renderAccountsPayable() {
  const month = activeYearMonth();
  if (selectedDueDate && !selectedDueDate.startsWith(month)) selectedDueDate = "";
  const inMonth = dueEntries().filter(item => item.date?.startsWith(month) || (month === localDateKey().slice(0,7) && item.group === "late"));
  const groups = [{key:"late",label:"Atrasados"}, {key:"upcoming",label:"Próximos"}, {key:"paid",label:"Pagados"}];
  const visible = selectedDueDate ? inMonth.filter(item => item.date === selectedDueDate) : inMonth;
  byId("dueFilters").innerHTML = [{key:"all",label:"Todos"},...groups].map(({key,label}) => {
    const count = key === "all" ? visible.length : visible.filter(item => item.group === key).length;
    return `<button type="button" class="${selectedDueGroup === key ? "on" : ""}" aria-pressed="${selectedDueGroup === key}" data-ui-action="due-filter" data-value="${key}">${label} (${count})</button>`;
  }).join("");
  const sections = groups.filter(group => selectedDueGroup === "all" || group.key === selectedDueGroup).map(({key,label}) => {
    const items = visible.filter(item => item.group === key);
    if (!items.length) return "";
    return `<section class="due-group ${key}"><h2>${label} <span>${items.length}</span></h2><div>${items.map(item => `<div class="mini-row due-row"><span class="row-icon">${uiIcon(item.category === "Tarjeta" ? "card" : categoryIcon(item.title))}</span><span class="row-main"><strong>${esc(item.title)}</strong><small>${key === "paid" ? "Vencía" : key === "late" ? "Venció" : "Vence"} ${esc(displayDate(item.date))}</small></span><span class="due-row-side"><strong>${esc(displayMoney(item.amount,item.currency))}</strong>${key === "paid" ? '<span class="paid-label">Pagado</span>' : `<button class="mini-btn" type="button" data-ui-action="${item.action}" data-value="${esc(item.id)}">Registrar pago</button>`}</span></div>`).join("")}</div></section>`;
  }).filter(Boolean);
  byId("accountsPayableList").innerHTML = sections.join("") || '<div class="empty-card"><p>No hay vencimientos para esta selección.</p></div>';

  const year = curDate.getFullYear(), monthIndex = curDate.getMonth();
  const first = (new Date(year,monthIndex,1).getDay()+6)%7;
  const days = new Date(year,monthIndex+1,0).getDate();
  const now = localDateKey();
  textAt("dueCalendarTitle", `${MNS[monthIndex]} ${year}`);
  byId("clearCalendarFilter").hidden = !selectedDueDate;
  byId("dueCalendar").innerHTML = `<div class="calendar-grid">${["Lun","Mar","Mié","Jue","Vie","Sáb","Dom"].map(name=>`<span class="calendar-day-name">${name}</span>`).join("")}${"<span></span>".repeat(first)}${Array.from({length:days},(_,index)=>{
    const day=index+1,date=month+"-"+String(day).padStart(2,"0");
    const onDay = inMonth.filter(item=>item.date===date);
    const tone = onDay.find(item=>item.group==="late")?.group || onDay[0]?.group || "";
    return `<button type="button" class="calendar-day ${date===now?"today":""} ${tone}" aria-pressed="${date===selectedDueDate}" aria-label="${esc(`${displayDate(date,longDate)}, ${onDay.length} vencimientos`)}" data-ui-action="due-date" data-value="${date}">${day}</button>`;
  }).join("")}</div>`;
  byId("dueTotals").innerHTML = groups.map(({key,label}) => {
    const entries=inMonth.filter(item=>item.group===key);
    const totals=new Map();
    entries.forEach(item=>totals.set(item.currency,(totals.get(item.currency)||0)+item.amount));
    return `<div class="settings-line due-total ${key}"><span>${label} <strong>${entries.length}</strong></span><strong>${[...totals].map(([currency,amount])=>esc(displayMoney(amount,currency))).join(" · ")||"—"}</strong></div>`;
  }).join("");
}

function renderBudgetSummary() {
  renderBudgets();
}

function renderBudgets() {
  const month = activeYearMonth();
  const summary = budgetSummary?.monthYear === month ? budgetSummary.items : [];
  const byIdSummary = new Map(summary.map(item=>[item.budget.id,item]));
  const monthlyBudgets = budgets.filter(budget=>budget.monthYear === month);
  const list = summary.length ? summary.map(item=>item.budget) : monthlyBudgets;
  const totals = list.reduce((result,budget)=>{
    result.limit+=budget.monthlyLimit;
    result.spent+=byIdSummary.get(budget.id)?.spent || 0;
    return result;
  },{limit:0,spent:0});
  const ratio = totals.limit ? totals.spent/totals.limit : 0;
  textAt("budgetLimit",displayMoney(totals.limit));
  textAt("budgetSpent",displayMoney(totals.spent));
  textAt("budgetAvailable",displayMoney(totals.limit-totals.spent));
  byId("budgetAvailable").classList.toggle("money-out",totals.spent>totals.limit);
  textAt("budgetPercent",percentage.format(ratio));
  byId("budgetTotalProgress").value=Math.max(0,Math.min(100,ratio*100));
  byId("budgetsList").innerHTML = list.length ? list.map(budget=>{
    const spent=byIdSummary.get(budget.id)?.spent || 0;
    const used=budget.monthlyLimit ? spent/budget.monthlyLimit : 0;
    return `<div class="budget-category"><span class="row-icon">${uiIcon(categoryIcon(budget.category))}</span><div class="row-main"><strong>${esc(budget.category)}</strong><small>${esc(formatOwnerType(budget.ownerType))}</small></div><div class="budget-category-progress"><small>${esc(displayMoney(spent))} de ${esc(displayMoney(budget.monthlyLimit))}</small><div><progress class="goal-progress ${used>1?"over":""}" max="100" value="${Math.min(100,used*100)}" aria-label="Avance del presupuesto"></progress><span>${percentage.format(used)}</span></div></div><button class="mini-btn" type="button" data-ui-action="edit-budget" data-value="${esc(budget.id)}">Editar</button></div>`;
  }).join("") : '<div class="empty-card"><p>Todavía no hay metas de presupuesto para este mes.</p></div>';
}

function handleDashboardClick(event) {
  const button = event.target.closest("[data-ui-action]");
  if (!button) return;
  const {uiAction:action,value}=button.dataset;
  switch(action) {
    case "edit-movement": openEditModal(value); break;
    case "due-filter": selectedDueGroup=value; renderAccountsPayable(); break;
    case "due-date": chooseDueDate(value); break;
    case "pay-statement": openStatementPayment(value); break;
    case "pay-account": payAccountPayable(value); break;
    case "pay-movement": payDueTransaction(value); break;
    case "edit-budget": editBudget(value); showEditor("budgetEditor","budgetMonthlyLimit"); break;
  }
}

function showEditor(id, field) {
  byId(id).hidden=false;
  scrollIntoViewById(id);
  focusById(field);
}
