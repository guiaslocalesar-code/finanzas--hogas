"use strict";

const panelDetails = {
  summaryPanel: { title: "Inicio", month: true, mainTab: "summaryPanel" },
  activityPanel: { title: "Movimientos", month: true, action: "Registrar", mainTab: "activityPanel" },
  cardsPanel: { title: "Tarjetas", month: true, action: "Agregar tarjeta", mainTab: "cardsPanel" },
  duePanel: { title: "Vencimientos", subtitle: "Calendario y estado de tus pagos", month: true, action: "Nuevo vencimiento" },
  budgetsPanel: { title: "Presupuestos", month: true, action: "Editar metas" },
  reportsPanel: { title: "Reportes", subtitle: "Análisis de los movimientos del hogar", month: true },
  goalsPanel: { title: "Objetivos", action: "Nuevo objetivo" },
  settingsPanel: { title: "Configuración" },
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
const reportColors = ["var(--chart-a)", "var(--chart-b)", "#48a7bd", "#7291ca", "#a184cb", "var(--text-f)"];

let selectedCardId = "";
let selectedDueDate = "";
let selectedDueGroup = "all";

function resetFinanceView() {
  selectedCardId = "";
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
  byId("periodControl").hidden = !page.month;
  const action = byId("pageAction");
  action.hidden = !page.action;
  action.innerHTML = page.action ? uiIcon("plus") + `<span>${esc(page.action)}</span>` : "";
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
  const unpaidCards = Number(dashboardData?.statementsRemainingForMonth || 0);
  const householdExpenses = month.expense + unpaidCards;
  const balance = month.income - householdExpenses;
  textAt("kBal", displayMoney(balance));
  textAt("kInc", displayMoney(month.income));
  textAt("kExp", displayMoney(householdExpenses));
  textAt("kBalSub", balance < 0 ? "Déficit" : "");
  textAt("kIncSub", "");
  textAt("kExpSub", unpaidCards ? "Incluye tarjetas pendientes" : "");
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

function renderRecentMovements() {
  const movements = getMonthTxs().sort((a, b) => b.date.localeCompare(a.date)).slice(0, 5);
  byId("recentMovements").innerHTML = movements.length ? movements.map(movement => {
    const { label, brand } = movementIdentity(movement);
    return `
    <button class="mini-row recent-row" type="button" data-ui-action="edit-movement" data-value="${esc(movement.id)}">
      ${movementIcon(movement,brand)}
      <span class="row-main"><strong title="${esc(label)}">${esc(label)}</strong><small>${esc(displayDate(movement.date))}</small></span>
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
  const range = byId("transactionRange").value;
  const today = new Date();
  const now = localDateKey(today);
  const since = range === "30" || range === "90" ? localDateKey(new Date(today.getFullYear(), today.getMonth(), today.getDate() - Number(range) + 1)) : "";
  const people = new Map(assignees.map(person => [person.userId, person.displayName]));
  const rows = txs.filter(movement =>
    (!categorySelect.value || movement.category === categorySelect.value) &&
    (!typeFilter || movement.type === typeFilter) &&
    (!personFilter || (personFilter === "unassigned" ? !movement.assignedUserId : movement.assignedUserId === personFilter)) &&
    (range !== "month" || movement.date.startsWith(activeYearMonth() + "-")) &&
    (!since || (movement.date >= since && movement.date <= now)) &&
    (!search || `${movementIdentity(movement).label} ${movement.description} ${movement.category} ${people.get(movement.assignedUserId) || ""}`.toLocaleLowerCase("es").includes(search))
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
      <button class="activity-entry" type="button" data-tx-action="edit" aria-label="Editar ${esc(label)}">${movementIcon(movement,brand)}<span><strong>${esc(label)}</strong><small>${esc(person)} · ${esc(movement.category)}</small></span></button>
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
  const sorted = [...categories.entries()].sort((a,b) => b[1] - a[1]);
  if (!total || !sorted.length) {
    byId("reportCategories").innerHTML = '<div class="empty-card"><p>Sin gastos en el período.</p></div>';
    return;
  }
  const groups = sorted.slice(0, 5);
  if (sorted.length > 5) groups.push(["Otros", sorted.slice(5).reduce((sum, [,amount]) => sum + amount, 0)]);
  let start = 0;
  const slices = groups.map(([,amount], index) => {
    const stop = start + amount / total * 100;
    const slice = `${reportColors[index]} ${start}% ${stop}%`;
    start = stop;
    return slice;
  });
  byId("reportCategories").innerHTML = `<div class="category-layout"><div class="report-donut" style="background:conic-gradient(${slices.join(",")})"><div><strong>${esc(displayMoney(total))}</strong><small>Gastos</small></div></div><ul class="category-legend">${groups.map(([name,amount], index) => `<li><span class="legend-dot" style="--dot:${reportColors[index]}"></span><span>${esc(name)}</span><strong>${percentage.format(amount / total)}</strong></li>`).join("")}</ul></div>`;
}

function renderCards() {
  if (cards.length && !cards.some(card => card.cardId === selectedCardId)) selectedCardId = cards.find(card => card.active)?.cardId || cards[0].cardId;
  const current = cards.find(card => card.cardId === selectedCardId);
  byId("cardsList").innerHTML = cards.length ? cards.map(card => `
    <button type="button" class="bank-card ${card.cardId === selectedCardId ? "selected" : ""}" aria-pressed="${card.cardId === selectedCardId}" data-ui-action="select-card" data-value="${esc(card.cardId)}">
      <span>${esc(card.issuer || card.bank || "Tarjeta")}</span><strong>${esc(card.brand || "Tarjeta")}</strong><span>•••• ${esc(card.last4 || "—")}</span>
    </button>`).join("") : '<div class="empty-card"><p>Agregá una tarjeta para consultar sus resúmenes y cuotas.</p></div>';
  byId("cardConsumption").hidden = !current;
  if (!current) {
    byId("cardSelected").innerHTML = "";
    return;
  }
  const statements = (dashboardData?.statementPayments || []).filter(item => item.cardId === current.cardId).map(normalizedPaymentItem);
  const total = statements.reduce((sum,item) => sum+item.totalAmount, 0);
  const paid = statements.reduce((sum,item) => sum+item.paidAmount, 0);
  const remaining = statements.reduce((sum,item) => sum+item.remainingAmount, 0);
  const recent = statements.sort((a,b) => String(b.closingDate || b.dueDate).localeCompare(String(a.closingDate || a.dueDate)))[0];
  const limit = Number(current.creditLimit) || 0;
  const installmentsForCard = installments.filter(item => item.cardId === current.cardId);
  const monthlyInstallments = installmentsForCard.filter(item => item.dueMonth === activeYearMonth()).sort((a,b) => String(b.purchaseDate).localeCompare(String(a.purchaseDate)));
  const openCount = installmentsForCard.filter(item => item.dueMonth >= activeYearMonth()).length;
  const ratio = limit ? total / limit : total ? paid / total : 0;
  byId("cardSelected").innerHTML = `<section class="sheet-card selected-card-detail"><div class="sheet-hdr"><h2 class="sheet-title">${esc(current.issuer || current.brand || "Tarjeta")} <span>•••• ${esc(current.last4 || "—")}</span></h2><button class="mini-btn" type="button" data-ui-action="edit-card" data-value="${esc(current.cardId)}">Editar</button></div>
      <div class="card-detail-grid">
        <div><div class="kpi-label">Consumo del resumen</div><div class="kpi-val">${esc(displayMoney(total))}</div>
        ${statements.length || limit ? `<progress class="goal-progress" value="${Math.min(100, Math.max(0, ratio * 100))}" max="100" aria-label="${limit ? "Uso del límite" : "Pagado del resumen"}"></progress><div class="sheet-sub">${limit ? `${percentage.format(ratio)} del límite de ${esc(displayMoney(limit))}` : `${percentage.format(ratio)} pagado`}</div>` : '<div class="sheet-sub">Sin resumen para este período.</div>'}</div>
        <div><div class="kpi-label">${limit ? "Disponible según resumen" : "Pendiente de pago"}</div><strong>${esc(displayMoney(limit ? Math.max(0, limit - total) : remaining))}</strong></div>
        <div>${uiIcon("calendar")}<div class="kpi-label">Fecha de cierre</div><strong>${esc(recent?.closingDate ? displayDate(recent.closingDate) : `Día ${current.closeDay}`)}</strong></div>
        <div>${uiIcon("calendar")}<div class="kpi-label">Vencimiento</div><strong>${esc(recent?.dueDate ? displayDate(recent.dueDate) : `Día ${current.dueDay}`)}</strong></div>
      </div>
      <button class="card-installments-link" type="button" data-ui-action="view-card-installments" data-value="${esc(current.cardId)}">${uiIcon("budget")}<span>Cuotas desde este mes</span><strong>${openCount}</strong>${uiIcon("right")}</button></section>`;
  byId("cardConsumptionList").innerHTML = monthlyInstallments.length ? monthlyInstallments.map(item => `<div class="mini-row">${uiIcon("cart")}<span class="row-main"><strong>${esc(item.merchant)}</strong><small>${esc(displayDate(item.purchaseDate))} · Cuota ${item.installmentNumber} de ${item.installmentTotal}</small></span><strong>${esc(displayMoney(item.amount,item.currency))}</strong></div>`).join("") : '<div class="empty-card"><p>No hay cuotas registradas en este período.</p></div>';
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
    case "select-card":
      selectedCardId=value;
      renderCards();
      Array.from(byId("cardsList").children).find(card=>card.dataset.value===value)?.focus();
      break;
    case "edit-card": showEditor("cardEditor","cardIssuer"); editCard(value); break;
    case "view-card-installments":
      openPanel("installmentsPanel");
      setVal("installmentCardFilter",value);
      renderInstallments();
      break;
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
