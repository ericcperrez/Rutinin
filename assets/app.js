/* Mi limonero de tareas — organizador visual que lee data/tareas.xlsx
 * Lectura/escritura de Excel con ExcelJS. El progreso se guarda en este navegador
 * (localStorage) y se vuelca al Excel con «Exportar Excel».
 */
(() => {
  "use strict";

  const DATA_URL = "data/tareas.xlsx.enc";   // Excel cifrado con la contraseña
  const SESSION_KEY = "limonero:sesion:" + location.pathname;
  const STORE_KEY = "limonero:v1:" + location.pathname;
  const SEASONS = { Invierno: [12, 1, 2], Primavera: [3, 4, 5], Verano: [6, 7, 8], "Otoño": [9, 10, 11] };
  const DAY = 86400000;

  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const esc = (s) => String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const reduceMotion = matchMedia("(prefers-reduced-motion: reduce)").matches;

  // ---------- Fechas (siempre como 'YYYY-MM-DD' en hora local) ----------
  const pad = (n) => String(n).padStart(2, "0");
  const ymd = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const parseYmd = (s) => { const [y, m, d] = s.split("-").map(Number); return new Date(y, m - 1, d); };
  const addDays = (s, n) => { const d = parseYmd(s); d.setDate(d.getDate() + n); return ymd(d); };
  const diffDays = (a, b) => Math.round((parseYmd(a) - parseYmd(b)) / DAY);
  const todayStr = () => ymd(new Date());
  const weekStart = (s) => { const d = parseYmd(s); const wd = (d.getDay() + 6) % 7; d.setDate(d.getDate() - wd); return ymd(d); };
  const monthKey = (s) => s.slice(0, 7);
  const fmtShort = (s) => parseYmd(s).toLocaleDateString("es-ES", { day: "numeric", month: "short" });

  // ---------- Estado ----------
  let wb = null;           // ExcelJS workbook original (para exportar)
  let data = null;         // datos normalizados del Excel
  let local = loadLocal(); // { log: [], redeems: [] }
  let filterCat = "Todas";
  let query = "";
  let showAllOk = false;
  let prevLeaves = null;
  let session = null;      // { user, key: CryptoKey, salt: Uint8Array }

  function loadLocal() {
    try { return Object.assign({ log: [], redeems: [] }, JSON.parse(localStorage.getItem(STORE_KEY)) || {}); }
    catch { return { log: [], redeems: [] }; }
  }
  function saveLocal() {
    try { localStorage.setItem(STORE_KEY, JSON.stringify(local)); } catch { /* almacenamiento no disponible */ }
  }
  const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);

  // ---------- Lectura del Excel ----------
  function cellVal(cell) {
    let v = cell.value;
    if (v && typeof v === "object") {
      if (v instanceof Date) return v;
      if ("result" in v) v = v.result;
      else if (v.richText) v = v.richText.map((t) => t.text).join("");
      else if (v.text) v = v.text;
      else if ("formula" in v) v = null;
    }
    if (v && typeof v === "object" && v.error) return null;
    return v;
  }
  function toYmd(v) {
    if (!v) return null;
    if (v instanceof Date) return `${v.getUTCFullYear()}-${pad(v.getUTCMonth() + 1)}-${pad(v.getUTCDate())}`;
    if (typeof v === "number") { const d = new Date(Math.round((v - 25569) * DAY)); return toYmd(d); }
    const m = String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    if (m) return `${m[3]}-${pad(m[2])}-${pad(m[1])}`;
    if (/^\d{4}-\d{2}-\d{2}/.test(v)) return String(v).slice(0, 10);
    return null;
  }
  function readSheet(name) {
    const ws = wb.getWorksheet(name);
    if (!ws) return [];
    const headers = [];
    ws.getRow(1).eachCell({ includeEmpty: true }, (c, i) => { headers[i] = String(cellVal(c) ?? "").trim(); });
    const rows = [];
    ws.eachRow((row, r) => {
      if (r === 1) return;
      const o = { _row: r };
      let any = false;
      headers.forEach((h, i) => { if (!h) return; const v = cellVal(row.getCell(i)); o[h] = v; if (v !== null && v !== undefined && v !== "") any = true; });
      if (any) rows.push(o);
    });
    return rows;
  }
  const num = (v, d = 0) => (v === null || v === undefined || v === "" || isNaN(+v) ? d : +v);
  const yes = (v) => !/^no$/i.test(String(v ?? "Sí").trim());

  function normalize() {
    const freq = {};
    readSheet("Frecuencias").forEach((r) => { freq[String(r["Frecuencia"]).trim()] = num(r["Días"]); });
    const cats = {};
    readSheet("Categorias").forEach((r) => {
      cats[r["Categoría"]] = { name: r["Categoría"], icon: r["Icono"] || "•", color: r["Color"] || "#2E7D5B", weekly: num(r["Objetivo semanal (pts)"]) };
    });
    const tasks = readSheet("Tareas").filter((r) => r["ID"] && r["Tarea"]).map((r) => {
      const dif = num(r["Dificultad (1-3)"], 1), mins = num(r["Duración (min)"], 10);
      const prio = r["Prioridad"] || "Media";
      const calcPts = dif * 10 + Math.round(mins / 15) * 5 + (prio === "Alta" ? 5 : 0);
      const fName = String(r["Frecuencia"] || "Semanal").trim();
      return {
        id: String(r["ID"]).trim(), name: r["Tarea"], desc: r["Descripción"] || "", cat: r["Categoría"] || "Sin categoría",
        area: r["Área / Ubicación"] || "", type: r["Tipo"] || "", freqName: fName,
        every: freq[fName] ?? num(r["Días entre repeticiones"], 7), day: r["Día preferido"] || "",
        season: r["Temporada"] || "Todo el año", prio, mins, dif, pts: num(r["Puntos"], calcPts) || calcPts,
        owner: r["Responsable"] || "", lastXl: toYmd(r["Última vez"]), icon: r["Icono"] || (cats[r["Categoría"]]?.icon ?? "✔️"),
        active: yes(r["Activa"]), notes: r["Notas"] || "", _row: r._row,
      };
    });
    const goals = readSheet("Objetivos").filter((r) => r["ID"] && yes(r["Activo"])).map((r) => ({
      id: r["ID"], name: r["Objetivo"], type: r["Tipo"], cat: r["Categoría"] || "Todas", target: num(r["Meta"]),
      period: r["Periodo"] || "Semana", bonus: num(r["Bonus (pts)"]), icon: r["Icono"] || "🎯", desc: r["Descripción"] || "",
    }));
    const rewards = readSheet("Premios").filter((r) => r["ID"] && yes(r["Disponible"])).map((r) => ({
      id: r["ID"], name: r["Premio"], icon: r["Icono"] || "🎁", cost: num(r["Coste (pts)"]), minLevel: num(r["Nivel mínimo"], 1),
      size: r["Tamaño"] || "", desc: r["Descripción"] || "",
    }));
    const levels = readSheet("Niveles").map((r) => ({ n: num(r["Nivel"]), name: r["Nombre"], min: num(r["Puntos mínimos"]), badge: r["Insignia"] || "" }))
      .sort((a, b) => a.min - b.min);
    const xlLog = readSheet("Registro").filter((r) => r["Fecha"]).map((r) => ({
      uid: r["UID"] || `xl-row-${r._row}`, date: toYmd(r["Fecha"]), time: r["Hora"] || "", id: r["ID"] || "", label: r["Concepto"] || "", user: r["Responsable"] || "",
      cat: r["Categoría"] || "", pts: num(r["Puntos"]), kind: r["Tipo"] || "Tarea", notes: r["Notas"] || "", fromXl: true,
    }));
    const xlRedeems = readSheet("Canjes").filter((r) => r["Fecha"]).map((r) => ({
      uid: r["UID"] || `xl-canje-${r._row}`, date: toYmd(r["Fecha"]), id: r["ID premio"], label: r["Premio"], cost: num(r["Coste (pts)"]), fromXl: true,
    }));
    data = { freq, cats, tasks, goals, rewards, levels: levels.length ? levels : [{ n: 1, name: "Semilla", min: 0, badge: "🌰" }], xlLog, xlRedeems };
    // Las entradas locales que ya están en el Excel (tras exportar y subir) se descartan
    const xlUids = new Set(xlLog.map((e) => e.uid));
    const xlR = new Set(xlRedeems.map((e) => e.uid));
    local.log = local.log.filter((e) => !xlUids.has(e.uid));
    local.redeems = local.redeems.filter((e) => !xlR.has(e.uid));
    saveLocal();
  }

  // ---------- Cálculos ----------
  const allLog = () => [...data.xlLog, ...local.log].sort((a, b) => (a.date + a.time).localeCompare(b.date + b.time));
  const allRedeems = () => [...data.xlRedeems, ...local.redeems].sort((a, b) => a.date.localeCompare(b.date));
  const taskLog = () => allLog().filter((e) => e.kind !== "Bonus");

  function lastDone(task, log) {
    let last = task.lastXl;
    for (const e of log) if (e.id === task.id && (!last || e.date > last)) last = e.date;
    return last;
  }
  function inSeason(task, today) {
    const months = SEASONS[task.season];
    return !months || months.includes(parseYmd(today).getMonth() + 1);
  }
  function classify(today) {
    const log = taskLog();
    return data.tasks.filter((t) => t.active).map((t) => {
      const last = lastDone(t, log);
      let status, next = null, left = null;
      if (t.every === 0) status = last ? "doneOnce" : "today";
      else if (!last) status = "today";
      else {
        next = addDays(last, t.every); left = diffDays(next, today);
        status = left < 0 ? "overdue" : left === 0 ? "today" : left <= 7 ? "week" : "ok";
      }
      const off = !inSeason(t, today);
      if (off && (status === "overdue" || status === "today" || status === "week")) status = "ok";
      return { ...t, last, next, left, status, off };
    });
  }
  function totals(today) {
    const log = allLog();
    const earned = log.reduce((s, e) => s + e.pts, 0);
    const spent = allRedeems().reduce((s, e) => s + e.cost, 0);
    const ws = weekStart(today);
    const week = log.filter((e) => e.date >= ws && e.kind !== "Bonus").reduce((s, e) => s + e.pts, 0);
    return { earned, spent, wallet: earned - spent, week };
  }
  function levelInfo(earned) {
    const L = data.levels;
    let i = 0; while (i + 1 < L.length && earned >= L[i + 1].min) i++;
    const cur = L[i], nxt = L[i + 1];
    const progress = nxt ? (earned - cur.min) / (nxt.min - cur.min) : 1;
    return { idx: i, cur, nxt, progress };
  }
  function streakInfo(today) {
    const days = new Set(taskLog().map((e) => e.date));
    let d = days.has(today) ? today : addDays(today, -1);
    let n = 0; while (days.has(d)) { n++; d = addDays(d, -1); }
    return { n, start: n ? addDays(d, 1) : null };
  }
  function goalProgress(g, today, classified, streak) {
    const log = taskLog();
    const from = g.period === "Semana" ? weekStart(today) : g.period === "Mes" ? monthKey(today) + "-01" : "0000-00-00";
    const inCat = (e) => g.cat === "Todas" || e.cat === g.cat;
    let value = 0, target = g.target, key;
    switch (g.type) {
      case "Puntos": value = log.filter((e) => e.date >= from && inCat(e)).reduce((s, e) => s + e.pts, 0); break;
      case "Tareas": value = log.filter((e) => e.date >= from && inCat(e)).length; break;
      case "Racha": value = streak.n; break;
      case "Sin vencidas": {
        const over = classified.filter((t) => t.status === "overdue" && (g.cat === "Todas" || t.cat === g.cat)).length;
        return { value: over, target: 0, pct: over === 0 ? 1 : 0, done: over === 0, key: `${g.id}|${today}`, label: over === 0 ? "Ninguna vencida" : `${over} vencidas` };
      }
    }
    if (g.period === "Semana") key = `${g.id}|${weekStart(today)}`;
    else if (g.period === "Mes") key = `${g.id}|${monthKey(today)}`;
    else key = g.type === "Racha" ? `${g.id}|${streak.start}` : `${g.id}|total`;
    const pct = target > 0 ? Math.min(1, value / target) : 0;
    return { value, target, pct, done: target > 0 && value >= target, key, label: `${value} / ${target}` };
  }
  function awardGoals(today, classified) {
    const streak = streakInfo(today);
    const have = new Set(allLog().filter((e) => e.kind === "Bonus").map((e) => e.notes));
    const won = [];
    for (const g of data.goals) {
      const p = goalProgress(g, today, classified, streak);
      if (p.done && g.bonus > 0 && !have.has(p.key)) {
        local.log.push({ uid: uid(), date: today, time: new Date().toTimeString().slice(0, 5), id: g.id, label: `Objetivo: ${g.name}`, cat: "", pts: g.bonus, kind: "Bonus", notes: p.key });
        won.push(g);
      }
    }
    if (won.length) saveLocal();
    return won;
  }

  // ---------- Render ----------
  function render(opts = {}) {
    const today = todayStr();
    let classified = classify(today);
    const won = awardGoals(today, classified);
    const t = totals(today);
    const lv = levelInfo(t.earned);
    const streak = streakInfo(today);

    $("#todayLabel").textContent = parseYmd(today).toLocaleDateString("es-ES", { weekday: "long", day: "numeric", month: "long" });
    $("#levelBadge").textContent = `Nivel ${lv.cur.n}`;
    $("#levelName").textContent = `${lv.cur.badge} ${lv.cur.name}`;
    $("#xpFill").style.width = Math.round(lv.progress * 100) + "%";
    $("#xpBar").setAttribute("aria-valuenow", Math.round(lv.progress * 100));
    $("#xpText").textContent = lv.nxt ? `${t.earned.toLocaleString("es-ES")} pts · faltan ${(lv.nxt.min - t.earned).toLocaleString("es-ES")} para ${lv.nxt.name}` : `${t.earned.toLocaleString("es-ES")} pts · nivel máximo`;
    $("#streak").textContent = streak.n;
    $("#wallet").textContent = t.wallet.toLocaleString("es-ES");
    $("#weekPts").textContent = t.week.toLocaleString("es-ES");
    $("#overdueCount").textContent = classified.filter((x) => x.status === "overdue").length;
    const pending = local.log.length + local.redeems.length;
    $("#syncNote").textContent = pending ? `${pending} ${pending === 1 ? "cambio guardado" : "cambios guardados"} solo en este navegador. Pulsa «Guardar para GitHub» para no perderlos.` : "Todo está guardado en el Excel.";

    const goalsWonThisWeek = data.goals.filter((g) => goalProgress(g, today, classified, streak).done).length;
    drawTree(lv, goalsWonThisWeek);
    renderChips(classified);
    renderBoard(classified);
    renderGoals(today, classified, streak);
    renderRewards(t, lv);
    renderHistory(today);

    won.forEach((g, i) => setTimeout(() => toast(`${g.icon} Objetivo cumplido: ${g.name} · +${g.bonus} pts`, { gold: true }), 400 + i * 700));
    if (won.length && !opts.silent) render({ silent: true });
  }

  function renderChips(classified) {
    const counts = {};
    classified.forEach((t) => { if (t.status !== "ok" && t.status !== "doneOnce") counts[t.cat] = (counts[t.cat] || 0) + 1; });
    const names = ["Todas", ...Object.keys(data.cats)];
    $("#catChips").innerHTML = names.map((n) => {
      const c = data.cats[n];
      const label = n === "Todas" ? "Todas" : `${c.icon} ${n}`;
      const cnt = n === "Todas" ? "" : counts[n] ? ` (${counts[n]})` : "";
      return `<button class="chip" type="button" data-cat="${esc(n)}" aria-pressed="${n === filterCat}">${esc(label)}${cnt}</button>`;
    }).join("");
  }

  const COLS = [
    { key: "overdue", title: "Vencidas", empty: "Nada vencido. Bien hecho." },
    { key: "today", title: "Hoy", empty: "No hay nada para hoy." },
    { key: "week", title: "Próximos 7 días", empty: "Semana despejada." },
    { key: "ok", title: "Al día", empty: "Aquí aparecen las tareas al día." },
  ];
  function dueText(t) {
    if (t.status === "doneOnce") return "Completada";
    if (t.off) return `Temporada: ${t.season}`;
    if (!t.last) return t.every === 0 ? "Tarea única" : "Sin fecha previa";
    if (t.left < 0) return `Vencida hace ${-t.left} ${-t.left === 1 ? "día" : "días"}`;
    if (t.left === 0) return "Toca hoy";
    if (t.left === 1) return "Mañana";
    return `En ${t.left} días · ${fmtShort(t.next)}`;
  }
  function renderBoard(classified) {
    const q = query.trim().toLowerCase();
    const list = classified.filter((t) => t.status !== "doneOnce")
      .filter((t) => filterCat === "Todas" || t.cat === filterCat)
      .filter((t) => !q || (t.name + " " + t.desc + " " + t.area).toLowerCase().includes(q));
    const prioW = { Alta: 0, Media: 1, Baja: 2 };
    $("#board").innerHTML = COLS.map((col) => {
      let items = list.filter((t) => t.status === col.key)
        .sort((a, b) => (a.left ?? -999) - (b.left ?? -999) || prioW[a.prio] - prioW[b.prio]);
      const total = items.length;
      const limit = col.key === "ok" && !showAllOk && !q ? 6 : Infinity;
      const shown = items.slice(0, limit);
      return `<section class="col" data-col="${col.key}" aria-label="${col.title}">
        <header class="col-head"><h2>${col.title}</h2><span class="count">${total}</span></header>
        <div class="col-body">
          ${shown.length ? shown.map(cardHtml).join("") : `<p class="empty">${col.empty}</p>`}
          ${total > shown.length ? `<button class="more" type="button" data-more>Ver ${total - shown.length} más</button>` : ""}
          ${col.key === "ok" && showAllOk && total > 6 ? `<button class="more" type="button" data-less>Ver menos</button>` : ""}
        </div></section>`;
    }).join("");
  }
  function cardHtml(t) {
    const color = data.cats[t.cat]?.color || "#2E7D5B";
    const tags = [t.prio === "Alta" ? `<span class="tag">Prioridad alta</span>` : "", ""].join("");
    return `<article class="card ${t.off ? "offseason" : ""}" style="--cat:${esc(color)}" data-id="${esc(t.id)}" title="${esc(t.desc || t.name)}">
      <div class="ico" aria-hidden="true">${esc(t.icon)}</div>
      <div>
        <h3>${esc(t.name)}</h3>
        <p class="meta"><span class="due">${dueText(t)}</span><span>${esc(t.freqName)}</span><span>${t.mins} min</span><span class="pts">+${t.pts}</span>${tags}</p>
      </div>
      <button class="check" type="button" data-done="${esc(t.id)}" aria-label="Marcar «${esc(t.name)}» como hecha">
        <svg viewBox="0 0 24 24" aria-hidden="true"><path d="M5 12.5l4.5 4.5L19 7.5" stroke-linecap="round" stroke-linejoin="round"/></svg>
      </button>
    </article>`;
  }

  function ringSvg(pct, text) {
    const r = 26, c = 2 * Math.PI * r;
    return `<svg class="ring" viewBox="0 0 64 64" aria-hidden="true"><circle class="bg" cx="32" cy="32" r="${r}"/>
      <circle class="fg" cx="32" cy="32" r="${r}" stroke-dasharray="${c}" stroke-dashoffset="${c * (1 - pct)}"/>
      <text x="32" y="33">${text}</text></svg>`;
  }
  function renderGoals(today, classified, streak) {
    const awarded = new Set(allLog().filter((e) => e.kind === "Bonus").map((e) => e.notes));
    $("#goals").innerHTML = data.goals.map((g) => {
      const p = goalProgress(g, today, classified, streak);
      const per = g.period === "Semana" ? "esta semana" : g.period === "Mes" ? "este mes" : "";
      return `<article class="goal ${p.done ? "achieved" : ""}">
        ${ringSvg(p.pct, p.done ? "✓" : g.icon)}
        <div><h3>${esc(g.name)}</h3><p>${esc(g.desc)}</p>
          <p><strong>${esc(p.label)}</strong> ${per}</p>
          <span class="bonus">${p.done && awarded.has(p.key) ? `Bonus cobrado: +${g.bonus} pts` : `Bonus: +${g.bonus} pts`}</span></div>
      </article>`;
    }).join("") || `<p class="empty">Añade objetivos en la hoja «Objetivos» del Excel.</p>`;
  }

  function renderRewards(t, lv) {
    $("#rewards").innerHTML = data.rewards.map((r) => {
      const locked = lv.cur.n < r.minLevel;
      const can = !locked && t.wallet >= r.cost;
      const why = locked ? `Se desbloquea en nivel ${r.minLevel}` : can ? "" : `Te faltan ${r.cost - t.wallet} pts`;
      return `<article class="reward ${locked ? "locked" : ""}">
        <div class="big" aria-hidden="true">${esc(r.icon)}</div>
        <h3>${esc(r.name)}</h3><p>${esc(r.desc)}</p>
        <div class="cost">${r.cost.toLocaleString("es-ES")} pts</div>
        ${why ? `<div class="lock">${why}</div>` : ""}
        <button class="btn btn-primary" type="button" data-redeem="${esc(r.id)}" ${can ? "" : "disabled"}>Canjear</button>
      </article>`;
    }).join("");
    const reds = allRedeems().slice().reverse();
    $("#redeemList").innerHTML = reds.length ? reds.map((e) => `<li><span class="when">${fmtShort(e.date)}</span><span class="what">${esc(e.label)}</span><span class="p">−${e.cost}</span>
      ${e.fromXl ? "" : `<button class="undo" type="button" data-unredeem="${e.uid}">Deshacer</button>`}</li>`).join("") : `<li>Aún no has canjeado nada.</li>`;
  }

  function renderHistory(today) {
    const byDay = {};
    taskLog().forEach((e) => { byDay[e.date] = (byDay[e.date] || 0) + e.pts; });
    const weeks = 20;
    const start = addDays(weekStart(today), -7 * (weeks - 1));
    const cells = [];
    for (let i = 0; i < weeks * 7; i++) {
      const d = addDays(start, i);
      if (d > today) { cells.push(`<span style="visibility:hidden"></span>`); continue; }
      const v = byDay[d] || 0;
      const l = v === 0 ? 0 : v < 30 ? 1 : v < 70 ? 2 : v < 130 ? 3 : 4;
      cells.push(`<span data-l="${l}" class="${d === today ? "today" : ""}" title="${fmtShort(d)}: ${v} pts"></span>`);
    }
    $("#heatmap").innerHTML = cells.join("");

    const from = addDays(today, -29);
    const perCat = {};
    taskLog().filter((e) => e.date >= from).forEach((e) => { perCat[e.cat] = (perCat[e.cat] || 0) + e.pts; });
    const max = Math.max(1, ...Object.values(perCat));
    $("#catBars").innerHTML = Object.values(data.cats).map((c) => {
      const v = perCat[c.name] || 0;
      return `<div class="catbar"><span class="cn">${esc(c.icon)} ${esc(c.name)}</span>
        <div class="track" role="img" aria-label="${esc(c.name)}: ${v} puntos"><span style="width:${(v / max) * 100}%;background:${esc(c.color)}"></span></div>
        <span class="n">${v}</span></div>`;
    }).join("");

    const last = allLog().slice(-25).reverse();
    $("#logList").innerHTML = last.length ? last.map((e) => `<li class="${e.kind === "Bonus" ? "bonus" : ""}"><span class="when">${fmtShort(e.date)} ${esc(e.time)}</span>
      <span class="what">${esc(e.label)}${e.user ? ` <small>(${esc(e.user)})</small>` : ""}</span><span class="p">+${e.pts}</span>
      ${e.fromXl || e.kind === "Bonus" ? "" : `<button class="undo" type="button" data-undo="${e.uid}">Deshacer</button>`}</li>`).join("") : `<li>Todavía no hay nada completado.</li>`;
  }

  // ---------- Árbol ----------
  function rng(seed) { return () => { seed |= 0; seed = (seed + 0x6D2B79F5) | 0; let t = Math.imul(seed ^ (seed >>> 15), 1 | seed); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; }; }
  function drawTree(lv, fruits) {
    const level = lv.idx + 1;
    const leaves = Math.min(160, 8 + lv.idx * 16 + Math.floor(lv.progress * 16));
    const canopyR = 34 + Math.min(level, 8) * 9;
    const cx = 150, cy = 200 - canopyR * 0.8;
    const trunkW = 6 + level * 1.6;
    const rand = rng(42);
    const greens = ["#7FC48E", "#5DAE74", "#3F9468", "#A8D98F", "#2E7D5B"];
    let s = `<defs><clipPath id="potClip"><rect x="95" y="238" width="110" height="52" rx="6"/></clipPath></defs>`;
    s += `<ellipse cx="150" cy="292" rx="96" ry="6" fill="rgba(0,0,0,.18)"/>`;
    // tronco y ramas
    s += `<path d="M${150 - trunkW / 2} 244 C ${150 - trunkW / 2} 220, ${148 - trunkW / 3} ${cy + 30}, 148 ${cy + 10} L 152 ${cy + 10} C ${152 + trunkW / 3} ${cy + 30}, ${150 + trunkW / 2} 220, ${150 + trunkW / 2} 244 Z" fill="#8B6A4A"/>`;
    if (level >= 2) {
      s += `<path d="M149 ${cy + 40} Q 128 ${cy + 20} ${cx - canopyR * 0.55} ${cy}" stroke="#8B6A4A" stroke-width="${trunkW / 2.4}" fill="none" stroke-linecap="round"/>`;
      s += `<path d="M151 ${cy + 30} Q 172 ${cy + 14} ${cx + canopyR * 0.5} ${cy - 6}" stroke="#8B6A4A" stroke-width="${trunkW / 2.6}" fill="none" stroke-linecap="round"/>`;
    }
    // hojas
    const from = prevLeaves === null ? leaves : prevLeaves;
    for (let i = 0; i < leaves; i++) {
      const a = rand() * Math.PI * 2, d = Math.sqrt(rand()) * canopyR;
      const x = cx + Math.cos(a) * d * 1.15, y = cy + Math.sin(a) * d * 0.85;
      const rot = Math.round(rand() * 180), size = 6 + rand() * 5;
      const fill = greens[Math.floor(rand() * greens.length)];
      s += `<g class="leaf ${i >= from && !reduceMotion ? "new" : ""}" style="animation-delay:${((i - from) * 40)}ms"><ellipse cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" rx="${size.toFixed(1)}" ry="${(size * 0.55).toFixed(1)}" transform="rotate(${rot} ${x.toFixed(1)} ${y.toFixed(1)})" fill="${fill}"/></g>`;
    }
    // limones: objetivos cumplidos + extra a partir del nivel 6
    const nFruit = Math.min(14, fruits + Math.max(0, level - 5) * 2);
    const fr = rng(7);
    for (let i = 0; i < nFruit; i++) {
      const a = fr() * Math.PI * 2, d = (0.35 + fr() * 0.6) * canopyR;
      const x = cx + Math.cos(a) * d, y = cy + Math.sin(a) * d * 0.8 + 6;
      s += `<g class="fruit" style="animation-delay:${-i * 0.6}s"><line x1="${x}" y1="${y - 8}" x2="${x}" y2="${y - 3}" stroke="#3F6B4A" stroke-width="1.5"/><ellipse cx="${x}" cy="${y + 3}" rx="7" ry="8.5" fill="#F5C518" stroke="#D9A400" stroke-width="1"/></g>`;
    }
    // maceta
    s += `<path d="M92 236 H208 L198 290 H102 Z" fill="#3B7EA1"/><rect x="88" y="230" width="124" height="14" rx="5" fill="#2F6A88"/>`;
    s += `<text x="150" y="270" text-anchor="middle" font-family="Bricolage Grotesque, sans-serif" font-weight="800" font-size="18" fill="#DCEFF5">${lv.cur.n}</text>`;
    const svg = $("#tree");
    svg.innerHTML = `<title id="treeTitle">Árbol de nivel ${lv.cur.n} (${esc(lv.cur.name)}) con ${leaves} hojas y ${nFruit} limones</title>` + s;
    prevLeaves = leaves;
  }

  // ---------- Interacciones ----------
  function completeTask(id, btn) {
    const t = data.tasks.find((x) => x.id === id);
    if (!t) return;
    const now = new Date();
    const entry = { uid: uid(), date: ymd(now), time: now.toTimeString().slice(0, 5), id: t.id, label: t.name, cat: t.cat, pts: t.pts, kind: "Tarea", notes: "", user: session?.user || "" };
    local.log.push(entry); saveLocal();
    const card = btn.closest(".card");
    btn.classList.add("on");
    const rect = btn.getBoundingClientRect();
    floatPts(rect, t.pts); burst(rect.left + rect.width / 2, rect.top + rect.height / 2);
    setTimeout(() => card?.classList.add("done"), 250);
    setTimeout(() => render(), reduceMotion ? 0 : 650);
    toast(`${t.icon} ${t.name} · +${t.pts} pts`, { undo: () => { local.log = local.log.filter((e) => e.uid !== entry.uid); saveLocal(); render(); } });
  }
  function floatPts(rect, pts) {
    if (reduceMotion) return;
    const el = document.createElement("div");
    el.className = "float-pts"; el.textContent = `+${pts}`;
    el.style.left = rect.left - 10 + "px"; el.style.top = rect.top - 10 + "px";
    document.body.appendChild(el); setTimeout(() => el.remove(), 1200);
  }
  function burst(x, y) {
    if (reduceMotion) return;
    const cv = $("#burst"), ctx = cv.getContext("2d");
    cv.width = innerWidth * devicePixelRatio; cv.height = innerHeight * devicePixelRatio;
    ctx.setTransform(devicePixelRatio, 0, 0, devicePixelRatio, 0, 0);
    const cols = ["#F5C518", "#2E7D5B", "#7FC48E", "#3B7EA1", "#E2553F"];
    const ps = Array.from({ length: 44 }, () => {
      const a = Math.random() * Math.PI * 2, v = 3 + Math.random() * 5;
      return { x, y, vx: Math.cos(a) * v, vy: Math.sin(a) * v - 3, r: Math.random() * Math.PI, s: 4 + Math.random() * 5, c: cols[Math.floor(Math.random() * cols.length)] };
    });
    const t0 = performance.now();
    (function frame(t) {
      const k = (t - t0) / 900;
      ctx.clearRect(0, 0, innerWidth, innerHeight);
      if (k >= 1) return;
      ps.forEach((p) => {
        p.x += p.vx; p.y += p.vy; p.vy += 0.25; p.r += 0.15;
        ctx.save(); ctx.globalAlpha = 1 - k; ctx.translate(p.x, p.y); ctx.rotate(p.r);
        ctx.fillStyle = p.c; ctx.beginPath(); ctx.ellipse(0, 0, p.s, p.s * 0.55, 0, 0, Math.PI * 2); ctx.fill(); ctx.restore();
      });
      requestAnimationFrame(frame);
    })(t0);
  }
  function toast(msg, { undo, gold } = {}) {
    const el = document.createElement("div");
    el.className = "toast" + (gold ? " gold" : "");
    el.innerHTML = `<span>${esc(msg)}</span>${undo ? `<button type="button">Deshacer</button>` : ""}`;
    if (undo) el.querySelector("button").onclick = () => { undo(); el.remove(); };
    $("#toasts").appendChild(el);
    setTimeout(() => el.remove(), undo ? 6000 : 4000);
  }
  function confirmModal(title, body) {
    return new Promise((res) => {
      const m = $("#modal");
      $("#modalTitle").textContent = title; $("#modalBody").textContent = body;
      m.hidden = false; $("#modalOk").focus();
      const done = (v) => { m.hidden = true; $("#modalOk").onclick = $("#modalCancel").onclick = null; res(v); };
      $("#modalOk").onclick = () => done(true);
      $("#modalCancel").onclick = () => done(false);
      m.onkeydown = (e) => { if (e.key === "Escape") done(false); };
    });
  }
  async function redeem(id) {
    const r = data.rewards.find((x) => x.id === id);
    if (!r) return;
    const ok = await confirmModal(`Canjear ${r.icon} ${r.name}`, `Se descontarán ${r.cost} pts de tu saldo.`);
    if (!ok) return;
    local.redeems.push({ uid: uid(), date: todayStr(), id: r.id, label: r.name, cost: r.cost, user: session?.user || "" });
    saveLocal(); render();
    burst(innerWidth / 2, innerHeight / 2);
    toast(`${r.icon} ¡Disfruta tu premio: ${r.name}!`, { gold: true });
  }

  // ---------- Exportar ----------
  function ymdToExcelDate(s) { const [y, m, d] = s.split("-").map(Number); return new Date(Date.UTC(y, m - 1, d)); }
  function copyStyle(fromRow, toRow, n) {
    for (let c = 1; c <= n; c++) toRow.getCell(c).style = JSON.parse(JSON.stringify(fromRow.getCell(c).style || {}));
  }
  function headerMap(ws) {
    const m = {}; ws.getRow(1).eachCell((c, i) => { m[String(cellVal(c)).trim()] = i; }); return m;
  }
  async function buildXlsx() {
    const out = new ExcelJS.Workbook();
    await out.xlsx.load(await wb.xlsx.writeBuffer());
    const log = taskLog();
    // Última vez en Tareas
    const wsT = out.getWorksheet("Tareas"); const hT = headerMap(wsT);
    data.tasks.forEach((t) => {
      const last = lastDone(t, log);
      if (last && last !== t.lastXl && hT["Última vez"]) {
        const c = wsT.getRow(t._row).getCell(hT["Última vez"]); c.value = ymdToExcelDate(last); c.numFmt = "dd/mm/yyyy";
      }
    });
    // Registro
    const wsR = out.getWorksheet("Registro"); const hR = headerMap(wsR);
    const tmpl = wsR.getRow(Math.max(2, wsR.actualRowCount));
    local.log.forEach((e) => {
      const row = wsR.getRow(wsR.actualRowCount + 1); copyStyle(tmpl, row, 10);
      const set = (k, v) => { if (hR[k]) row.getCell(hR[k]).value = v; };
      set("Fecha", ymdToExcelDate(e.date)); set("Hora", e.time); set("ID", e.id); set("Concepto", e.label);
      set("Categoría", e.cat); set("Puntos", e.pts); set("Tipo", e.kind); set("Responsable", e.user || data.tasks.find((t) => t.id === e.id)?.owner || "");
      set("Notas", e.notes); set("UID", e.uid);
      if (hR["Fecha"]) row.getCell(hR["Fecha"]).numFmt = "dd/mm/yyyy";
      row.commit();
    });
    // Canjes
    const wsK = out.getWorksheet("Canjes");
    if (wsK) {
      const hK = headerMap(wsK); const tk = wsK.getRow(Math.max(2, wsK.actualRowCount));
      local.redeems.forEach((e) => {
        const row = wsK.getRow(wsK.actualRowCount + 1); copyStyle(tk, row, 6);
        const set = (k, v) => { if (hK[k]) row.getCell(hK[k]).value = v; };
        set("Fecha", ymdToExcelDate(e.date)); set("ID premio", e.id); set("Premio", e.label); set("Coste (pts)", e.cost); set("UID", e.uid);
        set("Notas", e.user ? `Canjeado por ${e.user}` : "");
        if (hK["Fecha"]) row.getCell(hK["Fecha"]).numFmt = "dd/mm/yyyy";
        row.commit();
      });
    }
    out.calcProperties = { fullCalcOnLoad: true };
    return new Uint8Array(await out.xlsx.writeBuffer());
  }
  function download(bytes, name, type) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(new Blob([bytes], { type }));
    a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }
  async function exportEncrypted() {
    const btn = $("#exportBtn"); btn.disabled = true; btn.textContent = "Cifrando…";
    try {
      const enc = await encryptBytes(await buildXlsx(), session.key, session.salt);
      download(enc, "tareas.xlsx.enc", "application/octet-stream");
      toast("Descargado tareas.xlsx.enc. Súbelo a la carpeta data/ de GitHub, sustituyendo el anterior.");
    } catch (err) { console.error(err); toast("No se pudo generar el archivo: " + err.message); }
    finally { btn.disabled = false; btn.textContent = "Guardar para GitHub"; }
  }
  async function exportPlain() {
    try {
      download(await buildXlsx(), "tareas.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      toast("Excel sin cifrar descargado. Edítalo en tu ordenador, pero no lo subas a GitHub.");
    } catch (err) { console.error(err); toast("No se pudo exportar el Excel: " + err.message); }
  }

  // ---------- Cifrado (AES-GCM 256 + PBKDF2-SHA256) ----------
  // Formato del .enc: "LMN1" (4 bytes) + sal (16) + iv (12) + datos cifrados con etiqueta GCM
  const MAGIC = [76, 77, 78, 49];
  const ITER = 250000;
  const te = new TextEncoder();
  const b64 = (u8) => btoa(String.fromCharCode(...u8));
  const unb64 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
  async function deriveKey(pass, salt) {
    const base = await crypto.subtle.importKey("raw", te.encode(pass), "PBKDF2", false, ["deriveKey"]);
    return crypto.subtle.deriveKey({ name: "PBKDF2", salt, iterations: ITER, hash: "SHA-256" }, base, { name: "AES-GCM", length: 256 }, true, ["encrypt", "decrypt"]);
  }
  function parseEnc(buf) {
    const u8 = new Uint8Array(buf);
    if (u8.length < 33 || MAGIC.some((b, i) => u8[i] !== b)) throw new Error("El archivo no es un Excel cifrado de esta app.");
    return { salt: u8.slice(4, 20), iv: u8.slice(20, 32), data: u8.slice(32) };
  }
  async function decryptWith(key, parts) {
    try { return await crypto.subtle.decrypt({ name: "AES-GCM", iv: parts.iv }, key, parts.data); }
    catch { const e = new Error("Contraseña incorrecta."); e.badPass = true; throw e; }
  }
  async function encryptBytes(plain, key, salt) {
    const iv = crypto.getRandomValues(new Uint8Array(12));
    const ct = new Uint8Array(await crypto.subtle.encrypt({ name: "AES-GCM", iv }, key, plain));
    const out = new Uint8Array(32 + ct.length);
    out.set(MAGIC, 0); out.set(salt, 4); out.set(iv, 20); out.set(ct, 32);
    return out;
  }
  async function saveSession(remember) {
    const raw = new Uint8Array(await crypto.subtle.exportKey("raw", session.key));
    const val = JSON.stringify({ user: session.user, salt: b64(session.salt), key: b64(raw) });
    try {
      sessionStorage.setItem(SESSION_KEY, val);
      if (remember) localStorage.setItem(SESSION_KEY, val); else localStorage.removeItem(SESSION_KEY);
    } catch { /* sin almacenamiento */ }
  }
  async function restoreSession() {
    let val = null;
    try { val = sessionStorage.getItem(SESSION_KEY) || localStorage.getItem(SESSION_KEY); } catch { return null; }
    if (!val) return null;
    try {
      const o = JSON.parse(val);
      const key = await crypto.subtle.importKey("raw", unb64(o.key), { name: "AES-GCM" }, true, ["encrypt", "decrypt"]);
      return { user: o.user, key, salt: unb64(o.salt) };
    } catch { return null; }
  }
  function logout() {
    try { sessionStorage.removeItem(SESSION_KEY); localStorage.removeItem(SESSION_KEY); } catch { /* nada */ }
    location.reload();
  }

  // ---------- Carga ----------
  async function loadBuffer(buf) {
    wb = new ExcelJS.Workbook();
    await wb.xlsx.load(buf);
    if (!wb.getWorksheet("Tareas")) throw new Error("El archivo no tiene una hoja llamada «Tareas».");
    normalize(); prevLeaves = null; render();
    $("#whoName").textContent = `Hola, ${session.user}`;
    $("#login").hidden = true;
  }
  async function fetchEncrypted() {
    const res = await fetch(DATA_URL, { cache: "no-store" });
    if (!res.ok) throw new Error(`No se encontró ${DATA_URL} (HTTP ${res.status}).`);
    return parseEnc(await res.arrayBuffer());
  }
  function loginError(msg) {
    const e = $("#loginErr"); e.textContent = msg; e.hidden = false;
    const l = $("#login"); l.classList.remove("shake"); void l.offsetWidth; l.classList.add("shake");
  }
  async function onLogin(ev) {
    ev.preventDefault();
    const user = $("#loginUser").value.trim(), pass = $("#loginPass").value;
    if (!user || !pass) return;
    const btn = $("#loginBtn"); btn.disabled = true; btn.textContent = "Comprobando…"; $("#loginErr").hidden = true;
    try {
      if (!crypto?.subtle) throw new Error("Este navegador no permite descifrar aquí. Abre la web con https.");
      const parts = await fetchEncrypted();
      const key = await deriveKey(pass, parts.salt);
      const plain = await decryptWith(key, parts);
      session = { user, key, salt: parts.salt };
      await saveSession($("#loginRemember").checked);
      $("#loginPass").value = "";
      await loadBuffer(plain);
    } catch (err) {
      console.warn(err);
      loginError(err.badPass ? "Contraseña incorrecta." : location.protocol === "file:" ? "Abre la web desde GitHub Pages o un servidor local; con doble clic el navegador no deja leer los datos." : err.message);
    } finally { btn.disabled = false; btn.textContent = "Entrar"; }
  }
  async function init() {
    bind();
    const saved = await restoreSession();
    if (saved) {
      try {
        const parts = await fetchEncrypted();
        if (b64(parts.salt) !== b64(saved.salt)) throw new Error("El archivo se cifró de nuevo");
        const plain = await decryptWith(saved.key, parts);
        session = saved;
        await loadBuffer(plain);
        return;
      } catch (err) { console.warn("Sesión no válida:", err.message); }
    }
    $("#login").hidden = false;
    $("#loginUser").value = saved?.user || "";
    (saved?.user ? $("#loginPass") : $("#loginUser")).focus();
  }
  function bind() {
    document.addEventListener("click", (e) => {
      const el = e.target.closest("button");
      if (!el) return;
      if (el.dataset.done) completeTask(el.dataset.done, el);
      else if (el.dataset.cat) { filterCat = el.dataset.cat; render(); }
      else if ("more" in el.dataset) { showAllOk = true; render(); }
      else if ("less" in el.dataset) { showAllOk = false; render(); }
      else if (el.dataset.redeem) redeem(el.dataset.redeem);
      else if (el.dataset.undo) { local.log = local.log.filter((x) => x.uid !== el.dataset.undo); saveLocal(); render(); }
      else if (el.dataset.unredeem) { local.redeems = local.redeems.filter((x) => x.uid !== el.dataset.unredeem); saveLocal(); render(); }
      else if (el.dataset.view) {
        $$(".tabs button").forEach((b) => b.setAttribute("aria-selected", b === el));
        $$(".view").forEach((v) => { v.hidden = v.id !== "view-" + el.dataset.view; });
      }
    });
    $(".tabs").addEventListener("keydown", (e) => {
      if (!["ArrowLeft", "ArrowRight"].includes(e.key)) return;
      const tabs = $$(".tabs button"); const i = tabs.indexOf(document.activeElement);
      const n = tabs[(i + (e.key === "ArrowRight" ? 1 : -1) + tabs.length) % tabs.length]; n.focus(); n.click();
    });
    $("#search").addEventListener("input", (e) => { query = e.target.value; render(); });
    $("#exportBtn").addEventListener("click", exportEncrypted);
    $("#exportPlainBtn").addEventListener("click", exportPlain);
    $("#logoutBtn").addEventListener("click", logout);
    $("#loginForm").addEventListener("submit", onLogin);
    $("#fileInput").addEventListener("change", async (e) => {
      const f = e.target.files[0]; if (!f) return;
      try {
        let buf = await f.arrayBuffer();
        if (/\.enc$/i.test(f.name)) {
          const parts = parseEnc(buf);
          const key = b64(parts.salt) === b64(session.salt) ? session.key : null;
          if (!key) throw new Error("ese archivo está cifrado con otra contraseña o sal; súbelo a GitHub y vuelve a entrar.");
          buf = await decryptWith(key, parts);
        }
        await loadBuffer(buf);
        toast(`Cargado ${f.name}. Pulsa «Guardar para GitHub» para publicarlo cifrado.`);
      } catch (err) { toast("No se pudo leer el archivo: " + err.message); }
      e.target.value = "";
    });
    // refresca al cambiar de día con la pestaña abierta
    let day = todayStr();
    setInterval(() => { if (data && todayStr() !== day) { day = todayStr(); render(); } }, 60000);
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", init); else init();
})();
