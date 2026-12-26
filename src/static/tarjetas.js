(() => {
  const root = byId("cardWorkspace");
  const endpoint = "/api/cards/workspace";
  const monthLabel = new Intl.DateTimeFormat("es-AR", { month:"long", year:"numeric" });
  const monthShort = new Intl.DateTimeFormat("es-AR", { month:"short", year:"2-digit" });
  const paymentLabels = { paid: "Pago confirmado", unpaid: "Pendiente en el resumen", unconfirmed: "Pago del resumen sin confirmar" };
  const types = { purchase:"Consumo", interest:"Intereses", loan:"Préstamo", refinancing:"Refinanciación",
    recurring:"Recurrente", refund:"Devolución", payment:"Pago", transfer:"Transferencia", balance:"Saldo anterior", fee:"Comisiones e impuestos" };
  const roles = { home:"Hogar", guias:"Guías Locales", business:"Otra empresa", pending:"Pendiente de clasificar" };
  const issuers = [
    { key:"bna", name:"Banco Nación", file:"bna.png", match:/\b(?:bna|banco (?:de la )?nacion)\b/ },
    { key:"santander", name:"Santander", file:"santander.jpg", match:/\bsantander\b/ },
    { key:"naranja-x", name:"Naranja X", file:"naranja-x.png", match:/\bnaranja\b/ },
    { key:"mercado-pago", name:"Mercado Pago", file:"mercado-pago.jpg", match:/\bmercado\s*pago\b/ }
  ];
  const cardTypes = { credit:"Crédito", debit:"Débito", prepaid:"Prepaga" };
  const initial = () => ({ data:null, owner:"", pending:null, view:"summary", month:"", selection:null, company:false, currency:"ARS",
    list:"home", history:false, sort:"lastDueDate", sequence:0, scroll:0, cardScroll:0 });
  let state = initial();
  const drawer = document.createElement("dialog");
  drawer.className = "finance-drawer";
  drawer.setAttribute("aria-labelledby","cardsDrawerTitle");
  document.body.append(drawer);
  drawer.addEventListener("click", (event) => { if (event.target === drawer && !drawer.querySelector("[aria-busy=true]")) drawer.close(); });
  drawer.addEventListener("cancel", (event) => { if (drawer.querySelector("[aria-busy=true]")) event.preventDefault(); });
  const bankPopup = document.createElement("div");
  bankPopup.id = "cardBankPopup";
  bankPopup.className = "card-bank-popup";
  bankPopup.setAttribute("popover", "auto");
  bankPopup.setAttribute("role", "dialog");
  bankPopup.setAttribute("aria-labelledby", "cardBankTitle");
  let bankTrigger = null;
  bankPopup.addEventListener("beforetoggle", (event) => {
    if (event.newState === "closed") {
      bankTrigger?.setAttribute("aria-expanded", "false");
      bankTrigger = null;
    }
  });

  function reset() {
    closeBankPopup();
    state = initial();
    drawer.close();
    root.replaceChildren();
  }

  async function load(force = false) {
    const owner = currentUser?.userId;
    if (!owner) return;
    if (state.owner !== owner) {
      reset();
      state.owner = owner;
    }
    if (state.data && !force) { render(); return; }
    if (state.pending) return state.pending;
    const working = state;
    const seq = ++working.sequence;
    const anchor = state.month || activeYearMonth();
    working.pending = requestJson(endpoint + "?period=" + encodeURIComponent(anchor)).then((data) => {
      if (state !== working || seq !== working.sequence || currentUser?.userId !== owner) return;
      working.data = data;
      working.month ||= data.current;
      cards = data.cards;
      fillCardSelects();
      render(true);
    }).catch((error) => {
      if (state === working && currentUser?.userId === owner) {
        closeBankPopup();
        root.innerHTML = `<div class="empty-card"><p>${esc(error.message)}</p><button class="mini-btn" data-card-action="refresh">Volver a cargar</button></div>`;
      }
      throw error;
    }).finally(() => { working.pending = null; });
    return working.pending;
  }

  function selected(cardId) { return state.selection === null || state.selection.has(cardId); }
  function fold(value = "") {
    return String(value || "").trim().normalize("NFD").replace(/\p{Diacritic}/gu, "").toLocaleLowerCase("es").replace(/\s+/g, " ");
  }
  function cardIssuer(card) {
    if (!card) return null;
    return issuers.find(({match}) => match.test(fold([card.bank,card.issuer].filter(Boolean).join(" ")))) || null;
  }
  function cardAlias(card) {
    if (!card) return "Tarjeta";
    if (fold(card.issuer) === "bna") return "Banco Nación";
    return card.issuer || cardIssuer(card)?.name || [card.brand,card.bank].filter(Boolean).join(" ") || "Tarjeta";
  }
  function cardName(card) {
    return cardAlias(card) + (card?.last4 ? " •••• " + card.last4 : "");
  }
  function isVisa(card) {
    const brand = fold(card?.brand);
    const network = /\b(?:visa|mastercard|maestro|amex|american express|cabal)\b/;
    return /\bvisa\b/.test(network.test(brand) ? brand : fold(card?.issuer));
  }
  function cardLogo(card) {
    const issuer = cardIssuer(card);
    if (!issuer && isVisa(card)) return '<span class="card-brand-logo card-visa"><img src="/card-logos/visa.png" alt="Visa" width="30" height="10"></span>';
    return `<span class="card-brand-logo">${issuer
      ? `<img src="/card-logos/${issuer.file}" alt="${esc(issuer.name)}" width="36" height="36">`
      : uiIcon("card")}</span>`;
  }
  function cardTileIdentity(card) {
    const alias = cardAlias(card);
    const issuer = cardIssuer(card)?.name || card.bank || "";
    const holder = card.holder?.trim() || "Sin titular";
    const detail = [issuer && fold(alias) !== fold(issuer) ? issuer : "", card.brand && !fold(alias).includes(fold(card.brand)) ? card.brand : "", cardTypes[card.cardType]].filter(Boolean).join(" · ");
    return `<span class="card-tile-top">${cardLogo(card)}<span class="card-tile-name"><strong>${esc(alias)}</strong>${detail ? `<small>${esc(detail)}</small>` : ""}</span></span>
      <span class="card-tile-holder">${esc(holder)}</span>
      <span class="card-tile-bottom">${card.last4 ? `<span class="card-digits">•••• ${esc(card.last4)}</span>` : ""}${card.active === false ? '<small>Inactiva</small>' : ""}
      ${cardIssuer(card) && isVisa(card) ? '<span class="card-network-mark card-visa"><img src="/card-logos/visa.png" alt="Visa" width="22" height="7"></span>' : ""}</span>`;
  }
  const findCard = (id) => state.data?.cards.find((card) => card.cardId === id);
  const dateFor = (month) => new Date(month + "-01T12:00:00");
  function prettyMonth(month, short = false) {
    return (short ? monthShort : monthLabel).format(dateFor(month)).replace(/^./, (letter) => letter.toUpperCase());
  }
  function dateText(value) { return value ? new Intl.DateTimeFormat("es-AR",{dateStyle:"medium"}).format(new Date(value + "T12:00:00")) : "Sin confirmar"; }
  function moneyText(value, currency = state.currency) {
    if (value == null) return "Sin informar";
    return new Intl.NumberFormat("es-AR",{style:"currency",currency,currencyDisplay:currency==="ARS"?"symbol":"code",minimumFractionDigits:0,maximumFractionDigits:2}).format(value);
  }
  function shareValues(lines) {
    return lines.reduce((sum,line) => {
      if (line.currency !== state.currency) return sum;
      for (const key of ["home","company","pending"]) sum[key] += line.breakdown[key];
      for (const [name,value] of Object.entries(line.breakdown.companies)) sum.companies[name] = (sum.companies[name] || 0) + value;
      return sum;
    }, { home:0, company:0, pending:0, companies:Object.create(null) });
  }

  function button(value, text, active, action) {
    return `<button type="button" class="cards-chip${active?" is-active":""}" aria-pressed="${active}" data-card-action="${action}" data-value="${esc(value)}">${text}</button>`;
  }

  function bankButton(card) {
    return `<button type="button" class="card-bank-trigger" data-card-action="bank-summary" data-value="${esc(card.cardId)}" aria-label="Resumen bancario de ${esc(cardName(card))}" aria-controls="cardBankPopup" aria-haspopup="dialog" aria-expanded="false">${uiIcon("reports")} Resumen</button>`;
  }

  function selector(month) {
    if (!state.data.cards.length) return "";
    const holders = new Map();
    for (const card of state.data.cards) {
      const holder = card.holder?.trim() || "Sin titular";
      const key = fold(holder);
      if (!holders.has(key)) holders.set(key, { holder, cards:[] });
      holders.get(key).cards.push(card);
    }
    const count = state.data.cards.filter((card) => selected(card.cardId)).length;
    const total = state.data.cards.length;
    const balances = month.statements.filter((row) => selected(row.cardId)).flatMap((row) => row.balances)
      .filter((balance) => balance.currency === state.currency && balance.total != null);
    return `<section class="card-deck" aria-labelledby="cardDeckTitle">
      <div class="card-deck-head"><div><h2 id="cardDeckTitle">Tarjetas incluidas</h2><span class="card-deck-count" aria-live="polite">${count} de ${total}</span>
        ${state.view === "summary" && balances.length ? `<span class="card-deck-bank-total">Total bancario <strong>${esc(moneyText(balances.reduce((sum, balance) => sum + balance.total, 0)))}</strong></span>` : ""}</div>
        <div class="card-deck-actions"><button type="button" class="mini-btn" data-card-action="choose-all" ${count===total?"disabled":""}>Todas</button><button type="button" class="mini-btn" data-card-action="choose-none" ${!count?"disabled":""}>Ninguna</button></div>
      </div>
      ${total > 1 ? '<p class="card-deck-hint">Tocá una tarjeta para verla sola. Usá las casillas para combinar varias.</p>' : ""}
      <div class="card-deck-scroll">
        ${[...holders.values()].map(({holder,cards:list}) => `<div class="card-owner-tiles" role="group" aria-label="${esc(holder)}">
          ${list.sort((a,b) => (cardIssuer(a)?.name || a.bank || "").localeCompare(cardIssuer(b)?.name || b.bank || "", "es")).map((card) => `<div class="card-choice-slot">${bankButton(card)}<div class="card-tile card-tile-choice${selected(card.cardId)?" is-selected":""}" data-issuer="${cardIssuer(card)?.key || "generic"}">
            <button type="button" class="card-tile-select" data-card-action="choose-one" data-value="${esc(card.cardId)}" aria-label="Ver solo ${esc(cardName(card))}" aria-pressed="${count===1 && selected(card.cardId)}">${cardTileIdentity(card)}</button>
            <label class="card-tile-toggle"><input type="checkbox" aria-label="Incluir ${esc(cardName(card))}" data-card-choice="${esc(card.cardId)}" ${selected(card.cardId)?"checked":""}></label>
          </div></div>`).join("")}
        </div>`).join("")}
      </div>
    </section>`;
  }

  function currencyOptions() {
    const codes = new Set(["ARS"]);
    for (const month of state.data.months) {
      for (const line of month.lines) if (selected(line.cardId)) codes.add(line.currency);
      for (const statement of month.statements) if (selected(statement.cardId)) {
        for (const row of statement.balances) codes.add(row.currency);
      }
    }
    if (!codes.has(state.currency)) state.currency = "ARS";
    return [...codes].sort().map((code) => `<option ${state.currency===code?"selected":""}>${esc(code)}</option>`).join("");
  }

  function monthChart(months, currentIndex) {
    const amounts = months.map((month) => shareValues([...month.lines,...month.projected]
      .filter((line) => selected(line.cardId) && line.kind==="purchase" && line.total>1)));
    const maximum = Math.max(0,...amounts.map((amt)=>Math.max(0,amt.home)+(state.company?Math.max(0,amt.company)+Math.max(0,amt.pending):0)));
    const cellHeight = (amount) => Math.max(0,amount) / maximum * 76;
    return `<section class="sheet-card card-month-chart${maximum ? "" : " card-month-empty"}">
      <div class="sheet-hdr"><div><h2 class="sheet-title">Cuotas por mes</h2>${maximum ? '<p class="sheet-sub">Compras ya contratadas</p>' : ""}</div>
        <div class="card-month-controls"><button class="mini-btn" type="button" data-card-action="previous" aria-label="Mes anterior" ${currentIndex===0?"disabled":""}>‹</button>
        <strong>${esc(prettyMonth(months[currentIndex].period))}</strong>
        <button class="mini-btn" type="button" data-card-action="next" aria-label="Mes siguiente" ${currentIndex===months.length-1?"disabled":""}>›</button></div></div>
      ${maximum ? "" : '<p class="card-empty-note">'+uiIcon("reports")+' No hay cuotas para esta selección.</p>'}
      <div class="card-chart-scroll" tabindex="0" aria-label="Meses de cuotas">
        ${months.map((month,index) => {
          const amt=amounts[index];
          const caption=prettyMonth(month.period) + (maximum ? " · Hogar " + moneyText(amt.home) +
            (state.company?" · Empresas "+moneyText(amt.company)+" · Pendiente "+moneyText(amt.pending):"") : "");
          const selectedClosed = month.statements.some((entry) => entry.closed && selected(entry.cardId));
          return `<button type="button" class="card-chart-month ${selectedClosed?"":"forecast"}" data-card-action="month" data-value="${month.period}" aria-pressed="${currentIndex===index}" title="${esc(caption)}" aria-label="${esc(caption)}">
            ${maximum ? `<span class="card-chart-stack"><i style="block-size:${cellHeight(amt.home)}px"></i>
            ${state.company?`<i style="block-size:${cellHeight(amt.company)}px"></i><i style="block-size:${cellHeight(amt.pending)}px"></i>`:""}</span>` : ""}
            <span>${esc(prettyMonth(month.period,true))}</span></button>`;
        }).join("")}
      </div>
      ${maximum ? `<div class="card-chart-legend"><span><i></i>Hogar</span>${state.company?"<span><i></i>Empresas</span><span><i></i>Sin clasificar</span>":""}<span class="chart-forecast-label">Barra tramada · sin cierre confirmado</span></div>` : ""}
    </section>`;
  }

  function render(alignMonth = false) {
    if (!state.data) return;
    const months = state.data.months;
    const index = Math.max(0,months.findIndex((month)=>month.period===state.month));
    const month = months[index];
    if (!month) return;
    state.month = month.period;
    closeBankPopup();
    const currencies = currencyOptions();
    root.innerHTML = `<div class="cards-controls">
      <div class="section-tabs" aria-label="Vistas de tarjetas">
        ${[["summary","Resúmenes"],["purchases","Compras en cuotas"],["wallet","Mis tarjetas"]].map(([id,label])=>button(id,label,state.view===id,"view")).join("")}
      </div>
      ${state.view!=="wallet" ? `${selector(month)}
        <div class="card-view-toolbar"><div class="cards-filters">
          <label class="cards-company card-company-filter"><input type="checkbox" data-card-filter="company" ${state.company?"checked":""} role="switch"> Mostrar gastos de empresa</label>
          <label class="card-currency">Moneda <select class="fsel" data-card-filter="currency">${currencies}</select></label>
        </div>${state.view==="summary" ? `<div class="cards-action-row">
          <button class="mini-btn" data-card-action="record" type="button">${uiIcon("plus")} Registrar consumo</button>
          <button class="page-action" data-card-action="import" type="button">${uiIcon("plus")} Importar resumen</button>
        </div>` : ""}</div>` : ""}
    </div>
    ${state.view==="wallet"?wallet():state.view==="purchases"?purchaseView():summaryView(month,months,index)}`;
    root.append(bankPopup);
    const cardRail = root.querySelector(".card-deck-scroll");
    if (cardRail) cardRail.scrollLeft = state.cardScroll;
    const scroll = root.querySelector(".card-chart-scroll");
    if (scroll) {
      scroll.scrollLeft = state.scroll;
      if (alignMonth) {
        const active = scroll.querySelector("[aria-pressed=true]");
        if (active) scroll.scrollLeft = active.offsetLeft - (scroll.clientWidth - active.clientWidth) / 2;
      }
    }
  }

  function show(view) {
    state.view = view;
    render(view==="summary");
  }

  function summaryView(month, months, index) {
    const planned = state.data.purchases.filter((row) => selected(row.cardId) && row.currency===state.currency && row.kind==="purchase");
    const lines = month.lines.filter((line) => selected(line.cardId) && line.currency===state.currency);
    const estimates = month.projected.filter((line) => selected(line.cardId) && line.currency===state.currency);
    const household = shareValues([...lines,...estimates.filter((row)=>row.kind==="purchase")]);
    const bankBreakdown = shareValues(lines);
    const installmentBalance = planned.reduce((sum,row)=>sum+row.breakdownPending.home+
      (state.company?row.breakdownPending.company+row.breakdownPending.pending:0),0);
    const last = planned.filter((row)=>row.remaining && (row.breakdownPending.home || state.company && (row.breakdownPending.company || row.breakdownPending.pending)))
      .sort((a,b)=>a.lastDueDate.localeCompare(b.lastDueDate)).at(-1);
    const released = planned.filter((row)=>row.lastPeriod===month.period && row.remaining &&
      (row.breakdown.home || state.company && (row.breakdown.company || row.breakdown.pending)));
    const release = shareValues(released);
    const pendingCount = lines.filter((line)=>line.breakdown.pending).length;
    const filtered = lines.filter((line)=>state.list==="review"?line.breakdown.pending:
      state.list==="bank"?["payment","transfer","balance"].includes(line.kind):line.breakdown.home || state.company && (line.breakdown.company || line.breakdown.pending));
    const hasOperations = lines.length || estimates.some((row)=>row.kind==="purchase");
    return `<div class="card-main-metrics">
      <section class="card-home-metric"><div><span>Hogar · ${esc(prettyMonth(month.period))}</span><strong>${hasOperations ? esc(moneyText(household.home)) : "—"}</strong><small>${estimates.some((row)=>row.kind==="purchase" && row.breakdown.home)?"Incluye cuotas estimadas":hasOperations?"Parte de hogar identificada":"Sin consumos cargados"}</small></div><span class="card-metric-icon">${uiIcon("home")}</span></section>
      <section class="sheet-card card-small-metric"><div><span>A cargo de empresas</span><strong>${hasOperations ? esc(moneyText(household.company)) : "—"}</strong><small>${Object.keys(bankBreakdown.companies).length?esc(Object.keys(bankBreakdown.companies).join(" · ")):hasOperations?"En el mes seleccionado":"Sin consumos cargados"}</small></div><span class="card-metric-icon">${uiIcon("bag")}</span></section>
      <section class="sheet-card card-small-metric"><div><span>${state.company?"Saldo en cuotas":"Saldo en cuotas del hogar"}</span><strong>${planned.length ? esc(moneyText(installmentBalance)) : "—"}</strong><small>${last?esc((last.estimated?"Última estimada · ":"Última cuota · ")+dateText(last.lastDueDate)):"Sin cuotas pendientes"}</small></div><span class="card-metric-icon">${uiIcon("calendar")}</span></section>
    </div>
    ${monthChart(months,index)}
    <section class="sheet-card cards-entries">
      <div class="sheet-hdr"><h2 class="sheet-title">Detalle del mes</h2></div>
      <div class="cards-chips">${button("home",state.company?"Consumos":"Hogar",state.list==="home","list")}${button("review",pendingCount?`Sin clasificar (${pendingCount})`:"Sin clasificar",state.list==="review","list")}${button("bank","Pagos y saldos",state.list==="bank","list")}</div>
      ${filtered.length?filtered.slice().sort((a,b)=>(b.date||"").localeCompare(a.date||"")).map((line)=>entryRow(line)).join(""):'<p class="cards-empty">No hay operaciones para esta selección.</p>'}
      ${state.list==="home" && estimates.some((line)=>line.breakdown.home || state.company && (line.breakdown.company || line.breakdown.pending))
        ?`<h3>Cuotas estimadas</h3>${estimates.filter((line)=>line.breakdown.home || state.company && (line.breakdown.company || line.breakdown.pending)).map((line)=>entryRow(line,true)).join("")}`:""}
      ${state.company && Object.keys(bankBreakdown.companies).length ? `<details class="cards-company-breakdown"><summary>Desglose por empresa</summary><ul class="card-company-list">${Object.entries(bankBreakdown.companies).map(([name,value])=>`<li><span>${esc(name)}</span><strong>${esc(moneyText(value))}</strong></li>`).join("")}</ul></details>` : ""}
    </section>
    ${released.length ? `<section class="sheet-card cards-release"><div class="sheet-hdr"><h2 class="sheet-title">Cuotas que terminan este mes</h2></div>
      <div class="card-release-total"><strong>${esc(moneyText(release.home+(state.company?release.company+release.pending:0)))}</strong><span>menos por mes después de estas cuotas</span></div>
      <ul class="card-company-list">${released.map((item)=>`<li><span>${esc(item.title||item.merchant)}</span><strong>${esc(moneyText(item.breakdown.home+(state.company?item.breakdown.company+item.breakdown.pending:0)))}</strong></li>`).join("")}</ul>
    </section>` : ""}`;
  }

  function closeBankPopup(restoreFocus = false) {
    const trigger = bankTrigger;
    if (bankTrigger) bankPopup.hidePopover();
    if (restoreFocus) trigger?.focus({preventScroll:true});
  }

  function positionBankPopup() {
    if (!bankTrigger) return;
    const anchor = bankTrigger.getBoundingClientRect();
    const width = document.documentElement.clientWidth;
    const height = document.documentElement.clientHeight;
    if (anchor.bottom < 0 || anchor.top > height) { closeBankPopup(); return; }
    const rail = bankTrigger.closest(".card-deck-scroll")?.getBoundingClientRect();
    if (rail && (anchor.right <= rail.left || anchor.left >= rail.right)) { closeBankPopup(); return; }
    const margin = 8;
    const above = anchor.top - bankPopup.offsetHeight - margin;
    const left = anchor.left + (anchor.width - bankPopup.offsetWidth) / 2;
    bankPopup.style.left = `${Math.max(margin, Math.min(left, width - bankPopup.offsetWidth - margin))}px`;
    bankPopup.style.top = `${Math.max(margin, Math.min(above >= margin ? above : anchor.bottom + margin, height - bankPopup.offsetHeight - margin))}px`;
    bankPopup.dataset.placement = above >= margin ? "above" : "below";
  }

  function showBankPopup(trigger, currency = state.currency) {
    const card = findCard(trigger.dataset.value);
    if (!card) return;
    const statement = state.data.months.find((month) => month.period===state.month)?.statements.find((row) => row.cardId===card.cardId);
    const balance = statement?.balances.find((item) => item.currency===currency) ?? statement?.balances[0];
    const code = balance?.currency ?? currency;
    const id = esc(statement?.id);
    bankPopup.innerHTML = `<div class="card-bank-popup-head"><div><h2 id="cardBankTitle">Resumen bancario</h2>
        <p>${esc(cardName(card))} · ${esc(prettyMonth(state.month))}</p></div>
        <button class="btn-icon" type="button" data-card-action="close-bank" aria-label="Cerrar resumen">×</button></div>
      ${statement ? `
      <div class="card-bank-popup-total"><strong>${esc(moneyText(balance?.total,code))}</strong><span>${statement.closed?"Cerrado":"Cierre sin confirmar"}${statement.partial?" · Detalle parcial":""}</span></div>
      ${statement.balances.length > 1 ? `<div class="card-bank-currencies" aria-label="Monedas del resumen">${statement.balances.map((item) => button(item.currency,esc(item.currency),code===item.currency,"bank-currency")).join("")}</div>` : ""}
      <dl class="bank-facts"><div><dt>Mínimo</dt><dd>${esc(moneyText(balance?.minimum,code))}</dd></div>
        <div><dt>Cierre</dt><dd>${esc(dateText(statement.closingDate))}</dd></div>
        <div><dt>Vencimiento</dt><dd>${esc(dateText(statement.dueDate))}</dd></div>
        <div><dt>Saldo por pagar</dt><dd>${esc(moneyText(balance?.remaining,code))}</dd></div></dl>
      ${balance?.difference?`<p class="sheet-sub">Diferencia sin conciliar · ${esc(moneyText(balance.difference,code))}</p>`:""}
      <div class="bank-buttons"><button class="mini-btn" type="button" data-card-action="edit-statement" data-value="${id}" data-currency="${esc(code)}">Editar resumen</button>
      ${balance?.remaining>0?`<button class="mini-btn primary" type="button" data-card-action="payment" data-value="${id}" data-currency="${esc(code)}">Registrar pago</button>`:""}</div>` : `
      <p class="card-empty-note">Todavía no hay un resumen para este mes.</p>
      <button class="mini-btn" type="button" data-card-action="import" data-value="${esc(card.cardId)}">Importar resumen</button>`}`;
    if (!bankTrigger) {
      bankTrigger = trigger;
      trigger.setAttribute("aria-expanded", "true");
      bankPopup.showPopover({source:trigger});
      bankPopup.querySelector('[data-card-action="close-bank"]').focus({preventScroll:true});
    } else {
      bankPopup.querySelector('[data-card-action="bank-currency"][aria-pressed=true]')?.focus({preventScroll:true});
    }
    positionBankPopup();
  }

  function entryRow(line, estimated = false) {
    const card = findCard(line.cardId);
    const visibleAmount = state.list==="bank"?line.amount:state.list==="review"?line.breakdown.pending:
      line.breakdown.home+(state.company?line.breakdown.company+line.breakdown.pending:0);
    const details = [cardName(card), card?.holder, line.total>1?"Cuota "+line.number+"/"+line.total:types[line.kind],
      estimated?"Estimada":paymentLabels[line.payment]].filter(Boolean).join(" · ");
    const inner = `${cardLogo(card)}<span class="row-main"><strong>${esc(line.title||line.merchant)}</strong>
      <small>${esc(details)}</small></span><strong>${esc(moneyText(visibleAmount,line.currency))}</strong>`;
    return estimated?`<div class="card-entry-row">${inner}</div>`:
      `<button class="card-entry-row" type="button" data-card-action="entry" data-value="${esc(line.id)}">${inner}</button>`;
  }

  function purchaseView() {
    const visible = (row) => row.breakdown.home || state.company && (row.breakdown.company || row.breakdown.pending);
    const data = state.data.purchases.filter((row)=>selected(row.cardId) && row.currency===state.currency &&
      (state.history?row.remaining===0:row.remaining>0) && visible(row));
    const sorted = data.slice().sort((a,b)=>state.sort==="lastDueDate"?a.lastDueDate.localeCompare(b.lastDueDate):b[state.sort]-a[state.sort]);
    const purchaseRow = (item) => {
      const current = findCard(item.cardId);
      const visibleBalance = item.breakdownPending.home + (state.company?item.breakdownPending.company+item.breakdownPending.pending:0);
      const visibleAmount = item.breakdown.home + (state.company?item.breakdown.company+item.breakdown.pending:0);
      return `<button type="button" class="financed-row" data-card-action="entry" data-value="${esc(item.entryId)}">
        <span class="financed-identity">${cardLogo(current)}<span class="row-main"><strong>${esc(item.title||item.merchant)}</strong><small>${esc(cardName(current))} · Cuota ${item.number}/${item.total}${item.kind==="purchase"?"":" · "+esc(types[item.kind])}</small></span></span>
        <span><strong>${esc(moneyText(visibleAmount))}</strong><small>al mes</small></span>
        <span><strong>${esc(moneyText(visibleBalance))}</strong><small>${item.remaining} sin confirmar o pendientes</small></span>
        <span><strong>${esc(dateText(item.lastDueDate))}</strong><small>${item.estimated?"Última estimada":"Última registrada"}</small></span>
      </button>`;
    };
    return `<section class="sheet-card card-financed">
      <div class="sheet-hdr"><h2 class="sheet-title">Compras financiadas</h2><button class="mini-btn" type="button" data-card-action="record">${uiIcon("plus")} Cargar compra</button></div>
      <div class="cards-purchase-controls"><div class="cards-chips">${button("active","Activas",!state.history,"history")}${button("past","Historial",state.history,"history")}</div>
        <label>Ordenar <select class="fsel" data-card-filter="sort">${[["lastDueDate","Finalización"],["pending","Saldo pendiente"],["amount","Importe mensual"]].map(([key,label])=>`<option value="${key}" ${state.sort===key?"selected":""}>${label}</option>`).join("")}</select></label></div>
      ${sorted.filter((row)=>row.kind==="purchase").map(purchaseRow).join("") || '<p class="cards-empty">No hay compras financiadas para esta selección.</p>'}
      ${sorted.some((row)=>row.kind!=="purchase")?`<h3>Otros compromisos</h3>${sorted.filter((row)=>row.kind!=="purchase").map(purchaseRow).join("")}`:""}
    </section>`;
  }

  function wallet() {
    if (!state.data.cards.length) return `<section class="sheet-card"><p class="card-empty-note">${uiIcon("card")} Todavía no tenés tarjetas cargadas.</p></section>`;
    return `<section class="card-wallet" aria-label="Mis tarjetas">
      ${state.data.cards.map((card)=>`<div class="card-wallet-slot">${bankButton(card)}<article class="card-tile card-wallet-tile" data-issuer="${cardIssuer(card)?.key || "generic"}">
        ${cardTileIdentity(card)}
        <footer><button class="mini-btn" type="button" data-card-action="edit-card" data-value="${esc(card.cardId)}" aria-label="Editar ${esc(cardName(card))}">Editar</button></footer>
      </article></div>`).join("")}
    </section>`;
  }

  function field(label,name,type,value="",attributes="") {
    return `<label class="fgrp"><span class="flbl">${label}</span><input class="finput" name="${name}" type="${type}" value="${esc(String(value??""))}" ${attributes}></label>`;
  }
  function select(label,name,options,selectedValue) {
    return `<label class="fgrp"><span class="flbl">${label}</span><select class="fsel" name="${name}">${options.map(([value,text])=>`<option value="${esc(value)}" ${selectedValue===value?"selected":""}>${esc(text)}</option>`).join("")}</select></label>`;
  }
  const availableCards = () => state.data.cards.map((card)=>[card.cardId,cardName(card)+(card.holder?" · "+card.holder:"")]);
  const currencyField = (value) => field("Moneda","currency","text",value,'required maxlength="3" pattern="[a-zA-Z]{3}"');
  const defaultCard = () => state.data.cards.find((card)=>selected(card.cardId))?.cardId || state.data.cards[0]?.cardId;
  const amountAttrs = 'inputmode="decimal" step="0.01"';

  function openDrawer(title, action, content, submitLabel="Guardar") {
    closeBankPopup();
    if (drawer.open) drawer.close();
    drawer.innerHTML = `<form data-drawer-form="${action}" class="drawer-content">
      <header class="drawer-head"><h2 id="cardsDrawerTitle">${esc(title)}</h2><button type="button" class="btn-icon" aria-label="Cerrar panel" data-drawer-action="close">×</button></header>
      <div class="drawer-body">${content}<p class="drawer-status" role="status"></p></div>
      <footer class="drawer-footer"><button type="button" class="mini-btn" data-drawer-action="close">Cancelar</button>
        <button type="submit" class="page-action">${submitLabel}</button></footer>
    </form>`;
    drawer.showModal();
  }
  function post(suffix,data,method="POST") { return requestJson(endpoint+suffix,{method,body:JSON.stringify(data)}); }
  function draft(form,data) {
    const serialized = JSON.stringify(data);
    if (form.operation?.serialized !== serialized) form.operation={ serialized, id:crypto.randomUUID() };
    return { ...data, requestId:form.operation.id };
  }
  function notify(form,message) { form.querySelector(".drawer-status").textContent=message; }
  function selectedStatement(id) { return state.data.months.flatMap((row)=>row.statements).find((row)=>row.id===id); }
  function selectedLine(id) { return state.data.months.flatMap((row)=>row.lines).find((row)=>row.id===id); }

  function importDrawer(cardId = defaultCard()) {
    if (!cardId) return editCardDrawer();
    openDrawer("Importar resumen","import",`
      ${select("Tarjeta","cardId",availableCards(),cardId)}
      ${field("Mes de vencimiento","period","month",state.month,"required")}
      <label class="fgrp"><span class="flbl">Archivo PDF, CSV o JSON</span><input class="finput" name="file" type="file" accept=".pdf,.csv,.json,application/pdf,text/csv,application/json" required></label>
      <button class="mini-btn" type="button" data-drawer-action="manual-statement">Cargar los totales a mano</button>
      <details class="import-guide"><summary>Formato del CSV y carga de totales</summary>
        <p>El CSV admite <code>fecha;comercio;importe;moneda;tipo;cuota;cuotas;referencia</code>. Las columnas obligatorias son comercio e importe.</p>
        <p>También podés indicar los totales por moneda después de importar. Revisá las advertencias antes de guardar.</p>
      </details>
      <div data-import-preview></div>`,"Revisar archivo");
  }
  function manualStatementDrawer(cardId) {
    openDrawer("Cargar resumen manual","manual-statement",`
      ${select("Tarjeta","cardId",availableCards(),cardId)}
      ${field("Mes de vencimiento","period","month",state.month,"required")}
      <div class="field-grid">${field("Cierre","closingDate","date")}${field("Vencimiento","dueDate","date","","required")}</div>
      <div class="field-grid">${field("Total a pagar","total","number","",amountAttrs+" required")}${currencyField(state.currency)}</div>
      ${field("Pago mínimo","minimum","number","",amountAttrs+' min="0"')}
      <p class="sheet-sub">El resumen queda parcial hasta que cargues y concilies sus operaciones.</p>`);
  }
  function recordDrawer() {
    if (!defaultCard()) return editCardDrawer();
    openDrawer("Registrar consumo","record",`
      ${select("Tarjeta","cardId",availableCards(),defaultCard())}
      <div class="field-grid">${field("Mes de vencimiento","period","month",state.month,"required")}${field("Fecha de compra","date","date")}</div>
      ${field("Producto o título corto","title","text","",'maxlength="160"')}
      ${field("Comercio o concepto","merchant","text","",'required maxlength="160"')}
      <div class="field-grid">${field("Importe por cuota","amount","number","",amountAttrs+" required")}${currencyField(state.currency)}</div>
      <div class="field-grid">${field("Cuota actual","number","number",1,'min="1" max="360" required')}${field("Total de cuotas","total","number",1,'min="1" max="360" required')}</div>
      ${select("Tipo","kind",Object.entries(types),"purchase")}
      ${select("Clasificación","role",Object.entries(roles).filter(([key])=>key!=="business"),"pending")}
      <details><summary>Referencia de la compra</summary><p class="sheet-sub">Para cargar una cuota de una compra ya registrada, usá la misma referencia de compra.</p>
      ${field("Referencia de compra","planReference","text","",'maxlength="128"')}</details>`);
  }
  function statementDrawer(statement, currency = state.currency) {
    const balance = statement.balances.find((row)=>row.currency===currency);
    openDrawer("Editar resumen","statement",`
      <input type="hidden" name="id" value="${esc(statement.id)}">
      <input type="hidden" name="currency" value="${esc(currency)}">
      <p class="sheet-sub">${esc(cardName(findCard(statement.cardId)))} · ${esc(prettyMonth(statement.period))}</p>
      <div class="field-grid">${field("Cierre","closingDate","date",statement.closingDate)}${field("Vencimiento","dueDate","date",statement.dueDate)}</div>
      <div class="field-grid">${field("Total a pagar · "+currency,"total","number",balance?.total,amountAttrs)}
      ${field("Pago mínimo · "+currency,"minimum","number",balance?.minimum,amountAttrs+' min="0"')}</div>
      <label class="cards-company"><input name="partial" type="checkbox" ${statement.partial?"checked":""}> Carga parcial</label>
      ${statement.warnings.length?`<details><summary>Notas de importación</summary><ul>${statement.warnings.map((warning)=>`<li>${esc(warning)}</li>`).join("")}</ul></details>`:""}`);
  }
  function paymentDrawer(statement, currency = state.currency) {
    const balance = statement.balances.find((row)=>row.currency===currency);
    openDrawer("Registrar pago confirmado","payment",`
      <input type="hidden" name="id" value="${esc(statement.id)}"><input type="hidden" name="currency" value="${esc(currency)}">
      <p class="sheet-sub">${esc(cardName(findCard(statement.cardId)))} · ${esc(prettyMonth(statement.period))}</p>
      ${field("Importe pagado","amount","number",balance?.remaining,amountAttrs+' min="0.01" required')}
      ${field("Fecha del pago","date","date",localDateKey(),"required")}
      <p class="sheet-sub">El pago reduce el saldo de este resumen.</p>`,"Confirmar pago");
  }
  function allocationRow(allocation) {
    return `<div class="card-allocation">
      ${select("Parte","role",Object.entries(roles),allocation.role)}
      ${field("Porcentaje","percent","number",allocation.percent,'min="0.01" max="100" step="0.01" required')}
      <button type="button" class="btn-icon" aria-label="Quitar parte" data-drawer-action="remove-part">×</button>
      <div class="allocation-company" ${allocation.role==="business"?"":"hidden"}>${field("Nombre de la empresa","company","text",allocation.company,'maxlength="160"')}</div>
    </div>`;
  }
  function entryDrawer(line) {
    const card = findCard(line.cardId);
    const plan = state.data.purchases.find((row)=>row.entryId===line.id);
    const classify = !["payment","transfer","balance"].includes(line.kind);
    openDrawer(line.title||line.merchant,"entry",`
      <input type="hidden" name="id" value="${esc(line.id)}">
      <p class="sheet-sub">${esc([line.merchant,cardName(card),card?.holder].filter(Boolean).join(" · "))}</p>
      <dl class="drawer-facts"><div><dt>Importe ${line.total>1?"por cuota":""}</dt><dd>${esc(moneyText(line.amount,line.currency))}</dd></div>
      <div><dt>Fecha de compra</dt><dd>${esc(dateText(line.date))}</dd></div>
      <div><dt>Período</dt><dd>${esc(prettyMonth(line.period))}</dd></div>
      <div><dt>Origen</dt><dd>${esc(line.source)}</dd></div>
      ${line.total>1?`<div><dt>Cuota actual</dt><dd>${line.number}/${line.total}</dd></div>`:""}
      ${plan?`<div><dt>Cuotas sin confirmar o pendientes</dt><dd>${plan.remaining}</dd></div>
      <div><dt>Saldo sin confirmar o pendiente</dt><dd>${esc(moneyText(plan.pending,line.currency))}</dd></div>
      <div><dt>Última cuota ${plan.estimated?"estimada":""}</dt><dd>${esc(dateText(plan.lastDueDate))}</dd></div>`:""}</dl>
      ${select("Estado de pago","payment",Object.entries(paymentLabels),line.payment)}
      ${classify?`<div class="drawer-subhead"><h3>Distribución</h3><button type="button" class="mini-btn" data-drawer-action="add-part">Agregar parte</button></div>
        <div data-allocations>${(line.allocations||[{role:"pending",percent:100}]).map(allocationRow).join("")}</div>`:""}
      <div class="drawer-subhead"><h3>Conciliación</h3></div><div data-card-matches>
        ${line.movementId?`<p class="sheet-sub">Vinculado a un movimiento existente.</p><button type="button" class="mini-btn" data-drawer-action="unlink" data-value="${esc(line.movementId)}">Quitar vínculo</button>`:
          '<button type="button" class="mini-btn" data-drawer-action="matches">Buscar movimiento existente</button>'}</div>`);
    drawer.querySelector("#cardsDrawerTitle").textContent = line.title || line.merchant;
  }

  function editCardDrawer(card) {
    openDrawer(card?"Editar tarjeta":"Agregar tarjeta","card",`
      <input type="hidden" name="id" value="${esc(card?.cardId)}">
      ${field("Nombre de la tarjeta","issuer","text",card?.issuer,'required maxlength="120"')}
      ${field("Titular","holder","text",card?.holder,'required maxlength="120"')}
      <div class="field-grid">${field("Entidad","bank","text",card?.bank,'maxlength="120"')}${field("Marca","brand","text",card?.brand,'maxlength="80"')}</div>
      ${select("Tipo","cardType",[["credit","Crédito"],["debit","Débito"],["prepaid","Prepaga"]],card?.cardType||"credit")}
      ${field("Últimos cuatro dígitos","last4","text",card?.last4,'inputmode="numeric" pattern="[0-9]{4}" maxlength="4"')}
      <div class="field-grid">${field("Día de cierre","closeDay","number",card?.closeDay||"",'min="1" max="31"')}
      ${field("Día de vencimiento","dueDay","number",card?.dueDay||"",'min="1" max="31"')}</div>
      ${field("Límite en pesos","creditLimit","number",card?.creditLimit||"",amountAttrs+' min="0"')}
      <label class="cards-company"><input name="active" type="checkbox" ${!card||card.active?"checked":""}> Activa</label>`);
  }

  async function uploadInput(file) {
    const name=file.name.toLowerCase();
    if (name.endsWith(".csv")) {
      if (file.size>500000) throw Error("El CSV supera 500 KB.");
      return { csv:await file.text(), fileName:file.name };
    }
    if (name.endsWith(".json")) {
      if (file.size>750000) throw Error("El JSON supera 750 KB.");
      let data;
      try { data=JSON.parse(await file.text()); } catch { throw Error("El archivo JSON no tiene un formato válido."); }
      return Array.isArray(data)?{entries:data,fileName:file.name}:{fields:data.fields,entries:data.entries,fileName:file.name};
    }
    if (!name.endsWith(".pdf")||file.size>4000000) throw Error("Elegí un PDF de hasta 4 MB, un CSV o un JSON.");
    const pdfBase64 = await new Promise((resolve,reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result).split(",")[1]);
      reader.onerror = () => reject(Error("No se pudo leer el PDF."));
      reader.readAsDataURL(file);
    });
    return {fileName:file.name,pdfBase64};
  }
  function previewHtml(result) {
    const balances=result.fields.balances||[];
    return `<section class="import-preview"><h3>${result.entries.length} operaciones detectadas</h3>
      ${balances.map((row)=>`<p>${esc(row.currency)} · Total ${esc(moneyText(row.total,row.currency))}</p>`).join("")}
      ${result.fields.partial?'<p>La carga se guardará como parcial.</p>':""}
      ${result.warnings.length?`<ul>${result.warnings.map((warning)=>`<li>${esc(warning)}</li>`).join("")}</ul>`:""}
      <ul class="card-company-list">${result.entries.slice(0,10).map((line)=>`<li><span>${esc(line.title||line.merchant)}</span><strong>${esc(moneyText(line.amount,line.currency))}</strong></li>`).join("")}</ul>
      ${result.entries.length>10?`<small>Primeras 10 de ${result.entries.length} operaciones.</small>`:""}</section>`;
  }

  async function submit(form) {
    const fields = new FormData(form);
    const get = (key) => String(fields.get(key)||"").trim();
    const num = (key) => get(key)===""?null:Number(get(key));
    const id = get("id");
    const period = get("period");
    switch (form.dataset.drawerForm) {
      case "import": {
        const key = get("cardId")+"|"+period;
        const file = form.elements.file.files[0];
        if (!form.preview || form.preview.key!==key || form.preview.file!==file) {
          const data = { ...(await uploadInput(file)), cardId:get("cardId"), period };
          const request = draft(form,data);
          const preview = await post("/import",{...request,previewOnly:true});
          form.preview={key,file,request};
          form.querySelector("[data-import-preview]").innerHTML=previewHtml(preview);
          form.querySelector("button[type=submit]").textContent="Guardar resumen";
          return false;
        }
        await post("/import",form.preview.request);
        state.month=period;
        state.view="summary";
        break;
      }
      case "record": {
        const merchant=get("merchant");
        const kind=get("kind");
        const entry={
          merchant, title:get("title")||undefined, date:get("date")||undefined,
          amount:num("amount"), currency:get("currency"), number:num("number"), total:num("total"), kind,
          planReference:get("planReference")||undefined,
          allocations:["payment","transfer","balance"].includes(kind)?undefined:[{role:get("role"),percent:100}]
        };
        const data={ cardId:get("cardId"),period,entries:[entry] };
        if (!form.manualReference) form.manualReference=crypto.randomUUID();
        await post("/import",{...draft(form,data),entries:[{...entry,reference:form.manualReference}]});
        state.month=period;
        state.view="summary";
        state.list=entry.allocations?.[0].role==="pending"?"review":["payment","transfer","balance"].includes(kind)?"bank":"home";
        break;
      }
      case "manual-statement": {
        await post("/import",draft(form,{cardId:get("cardId"),period,fields:{
          dueDate:get("dueDate"),closingDate:get("closingDate")||undefined,partial:true,
          balances:[{currency:get("currency"),total:num("total"),minimum:num("minimum")}]
        }}));
        state.month=period;
        state.view="summary";
        break;
      }
      case "statement": {
        const row=selectedStatement(id);
        await post("/statement",draft(form,{ cardId:row.cardId, period:row.period, fields:{
          closingDate:get("closingDate")||null,dueDate:get("dueDate")||undefined,partial:fields.has("partial"),
          balances:[{currency:get("currency"),total:num("total"),minimum:num("minimum")}]
        }}),"PATCH");
        break;
      }
      case "payment":
        await post("/payment",draft(form,{id,currency:get("currency"),amount:num("amount"),date:get("date")}));
        break;
      case "entry": {
        const area=form.querySelector("[data-allocations]");
        const allocations=area?Array.from(area.children,(row)=>({role:row.querySelector("[name=role]").value,
          percent:Number(row.querySelector("[name=percent]").value),company:row.querySelector("[name=company]").value.trim()||undefined})):undefined;
        const selected = selectedLine(id);
        const payment=get("payment")===selected?.payment?undefined:get("payment");
        if (!allocations && !payment) return true;
        await post("/entry",draft(form,{id,allocations,payment}),"PATCH");
        break;
      }
      case "card": {
        const data={issuer:get("issuer"), holder:get("holder"),bank:get("bank"),brand:get("brand"),last4:get("last4"),cardType:get("cardType"),
          closeDay:num("closeDay")||0,dueDay:num("dueDay")||0,active:fields.has("active"),creditLimit:num("creditLimit")||0};
        await requestJson("/api/cards"+(id?"/"+encodeURIComponent(id):""),{method:id?"PATCH":"POST",body:JSON.stringify(id?data:draft(form,data))});
        break;
      }
    }
    return true;
  }
  drawer.addEventListener("submit",async (event)=>{
    event.preventDefault();
    const form=event.target;
    if (form.getAttribute("aria-busy")==="true") return;
    const button=form.querySelector("button[type=submit]");
    button.disabled=true;
    form.setAttribute("aria-busy","true");
    notify(form,"");
    try {
      if (!await submit(form)) return;
      drawer.close();
      toast("Guardado");
      try { await load(true); }
      catch { toast("Guardado. Actualizá Tarjetas para ver los cambios."); }
      if (form.dataset.drawerForm==="payment") void loadDashboard().catch(()=>{});
    } catch (error) { notify(form,error.message); }
    finally { button.disabled=false; form.removeAttribute("aria-busy"); }
  });
  drawer.addEventListener("change",(event)=>{
    const form=event.target.form;
    if (event.target.name==="role"&&event.target.closest(".card-allocation")) {
      event.target.closest(".card-allocation").querySelector(".allocation-company").hidden=event.target.value!=="business";
    }
    if (form?.preview&&["file","cardId","period"].includes(event.target.name)) {
      form.preview=null;
      form.querySelector("[data-import-preview]").replaceChildren();
      form.querySelector("button[type=submit]").textContent="Revisar archivo";
    }
  });
  drawer.addEventListener("click",async (event)=>{
    const button=event.target.closest("[data-drawer-action]");
    if (!button) return;
    const form=button.closest("form");
    if (form.getAttribute("aria-busy")==="true") return;
    const action=button.dataset.drawerAction;
    if (action==="close") { drawer.close(); return; }
    if (action==="manual-statement") { manualStatementDrawer(form.elements.cardId.value); return; }
    if (action==="add-part") {
      const area=form.querySelector("[data-allocations]");
      if (area.children.length<20) area.insertAdjacentHTML("beforeend",allocationRow({role:"business",percent:""}));
      return;
    }
    if (action==="remove-part") {
      const area=form.querySelector("[data-allocations]");
      if (area.children.length>1) button.closest(".card-allocation").remove();
      return;
    }
    const id=form.elements.id.value;
    const region=form.querySelector("[data-card-matches]");
    button.disabled=true;
    form.setAttribute("aria-busy","true");
    notify(form,"");
    try {
      if (action==="matches") {
        const matches=await requestJson(endpoint+"/matches/"+encodeURIComponent(id));
        if (!matches.candidates.length) {
          region.innerHTML='<p class="sheet-sub">No encontré movimientos con el mismo importe, moneda y tipo.</p>';
          return;
        }
        region.innerHTML=select("Movimiento","movementId",matches.candidates.map((movement)=>[movement.id,
          [movement.title||movement.description||"Movimiento",dateText(movement.date)].join(" · ")]),matches.candidates[0].id)+
          '<button type="button" class="mini-btn" data-drawer-action="link">Vincular movimiento</button>';
        return;
      }
      const movementId=action==="unlink"?button.dataset.value:form.elements.movementId.value;
      await post("/reconcile",draft(form,{id,movementId,remove:action==="unlink"}));
      drawer.close();
      toast(action==="unlink"?"Vínculo retirado":"Movimiento conciliado");
      await load(true);
    } catch(error) { notify(form,error.message); }
    finally { button.disabled=false; form.removeAttribute("aria-busy"); }
  });

  root.addEventListener("scroll",(event)=>{
    if (event.target.matches?.(".card-chart-scroll")) state.scroll=event.target.scrollLeft;
    if (event.target.matches?.(".card-deck-scroll")) {
      state.cardScroll=event.target.scrollLeft;
      positionBankPopup();
    }
  },true);
  window.addEventListener("scroll", positionBankPopup, {passive:true});
  window.addEventListener("resize", positionBankPopup);
  root.addEventListener("click", (event) => {
    const button=event.target.closest("[data-card-action]");
    if (!button) return;
    const {cardAction,value}=button.dataset;
    switch (cardAction) {
      case "view": show(value); break;
      case "month": state.month=value; render(true); break;
      case "previous":
      case "next": {
        const months=state.data.months;
        const current=months.findIndex((row)=>row.period===state.month);
        const target=months[current+(cardAction==="previous"?-1:1)];
        if (target) { state.month=target.period; render(true); }
        break;
      }
      case "choose-all":
      case "choose-none":
        state.selection=cardAction==="choose-all"?null:new Set();
        render();
        root.querySelector(".card-deck-actions button:not(:disabled)")?.focus({preventScroll:true});
        break;
      case "choose-one":
        state.selection=new Set([value]);
        render();
        root.querySelector("[data-card-action='choose-one'][data-value='"+CSS.escape(value)+"']")?.focus({preventScroll:true});
        break;
      case "list": state.list=value; render(); if(value==="review")root.querySelector(".cards-entries")?.scrollIntoView({block:"nearest"}); break;
      case "history": state.history=value==="past"; render(); break;
      case "refresh": void load(true).catch(()=>{}); break;
      case "bank-summary":
        if (bankTrigger === button) closeBankPopup(true);
        else { closeBankPopup(); showBankPopup(button); }
        break;
      case "bank-currency": if (bankTrigger) showBankPopup(bankTrigger,value); break;
      case "close-bank": closeBankPopup(true); break;
      case "import": importDrawer(value || undefined); break;
      case "record": recordDrawer(); break;
      case "entry": entryDrawer(selectedLine(value)); break;
      case "edit-statement": statementDrawer(selectedStatement(value),button.dataset.currency); break;
      case "payment": paymentDrawer(selectedStatement(value),button.dataset.currency); break;
      case "edit-card": editCardDrawer(findCard(value)); break;
    }
  });
  root.addEventListener("change",(event)=>{
    const input=event.target;
    if (input.dataset.cardChoice) {
      const id=input.dataset.cardChoice;
      if (state.selection===null) state.selection=new Set(state.data.cards.map((card)=>card.cardId));
      if (input.checked) state.selection.add(id);
      else state.selection.delete(id);
      if (state.selection.size===state.data.cards.length) state.selection=null;
      render();
      root.querySelector("[data-card-choice='"+CSS.escape(id)+"']")?.focus({preventScroll:true});
      return;
    }
    if (input.dataset.cardFilter==="currency") state.currency=input.value;
    if (input.dataset.cardFilter==="company") state.company=input.checked;
    if (input.dataset.cardFilter==="sort") state.sort=input.value;
    if (input.dataset.cardFilter) {
      render();
      root.querySelector("[data-card-filter='"+input.dataset.cardFilter+"']")?.focus({preventScroll:true});
    }
  });
  window.cardWorkspace={ load, reset, render, show, closeBankPopup, addCard:editCardDrawer };
})();
