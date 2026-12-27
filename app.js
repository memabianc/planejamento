"use strict";
// Os dados ficam numa planilha do Google Drive da própria usuária.
// Permissão pedida: drive.file, ou seja, só os arquivos que este app criar.
const SCOPE = "https://www.googleapis.com/auth/drive.file";
const FILE = "Planejamento (app)";
const TABS = {
  semanas: ["id", "periodo", "fim", "luas", "rodape"],
  dias: ["data", "semana", "nome", "tag", "lua"],
  itens: ["id", "semana", "data", "tipo", "cat", "hora", "titulo", "sub", "mesa", "alerta", "feito", "ordem", "apagado"]
};
const COL_FEITO = "K", COL_APAGADO = "M";
const CATS = ["est", "tre", "ali", "cas", "com"];

const $ = id => document.getElementById(id);
const el = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const iso = d => d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
const yes = v => v === true || v === 1 || v === "1";
const store = {
  get(k) { try { return JSON.parse(localStorage.getItem(k)); } catch { return null; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} }
};

let data = store.get("data") || { semanas: [], dias: [], itens: [] };
let token = store.get("token");
let sheetId = store.get("sheetId");
let client = null, waiting = null;
let view = "mes", sel = iso(new Date()), full = false; // full: mês recolhido, dia inteiro na tela
let wx = store.get("wx"); // clima: {lat, lon, at, days}

// ---------- login ----------
const tokenOk = () => token && token.exp > Date.now() + 60000;
function login() {
  // precisa ser chamado direto de um toque, senão o navegador bloqueia a janela
  return new Promise((resolve, reject) => {
    if (!window.google?.accounts) return reject(new Error("Sem internet ou o Google ainda está carregando. Tente de novo."));
    waiting = { resolve, reject };
    client = client || google.accounts.oauth2.initTokenClient({
      client_id: window.CLIENT_ID, scope: SCOPE,
      callback: r => {
        if (r.error || !google.accounts.oauth2.hasGrantedAllScopes(r, SCOPE)) return waiting.reject(new Error("O Google não liberou o acesso ao arquivo. Tente entrar de novo e marque a permissão."));
        token = { value: r.access_token, exp: Date.now() + r.expires_in * 1000 };
        store.set("token", token);
        waiting.resolve();
      },
      error_callback: () => waiting.reject(new Error("A janela de entrada do Google foi fechada ou bloqueada."))
    });
    client.requestAccessToken({ prompt: "" });
  });
}
const ensure = () => tokenOk() ? Promise.resolve() : login();

async function api(url, method = "GET", body) {
  const r = await fetch(url, { method, headers: { Authorization: "Bearer " + token.value, "Content-Type": "application/json" }, body: body && JSON.stringify(body) });
  if (r.status === 401) { token = null; store.set("token", null); throw new Error("Sua entrada venceu. Toque em Entrar de novo."); }
  if (!r.ok) { const e = new Error("O Google recusou o pedido (erro " + r.status + ")."); e.status = r.status; throw e; }
  return r.json();
}
const SHEETS = "https://sheets.googleapis.com/v4/spreadsheets";

async function findOrCreate() {
  const q = encodeURIComponent(`name='${FILE}' and mimeType='application/vnd.google-apps.spreadsheet' and trashed=false`);
  const found = await api(`https://www.googleapis.com/drive/v3/files?q=${q}&orderBy=createdTime&fields=files(id)`);
  if (found.files.length) return found.files[0].id;
  const made = await api(SHEETS, "POST", {
    properties: { title: FILE },
    sheets: Object.entries(TABS).map(([title, head]) => ({
      properties: { title },
      data: [{ rowData: [{ values: head.map(v => ({ userEnteredValue: { stringValue: v } })) }] }]
    }))
  });
  return made.spreadsheetId;
}

async function load() {
  if (!sheetId) { sheetId = await findOrCreate(); store.set("sheetId", sheetId); }
  const ranges = Object.keys(TABS).map(t => "ranges=" + t).join("&");
  let res;
  try { res = await api(`${SHEETS}/${sheetId}/values:batchGet?${ranges}&valueRenderOption=FORMATTED_VALUE`); }
  catch (e) { if (e.status === 404) { sheetId = null; store.set("sheetId", null); return load(); } throw e; }
  Object.keys(TABS).forEach((t, i) => {
    const [head = [], ...rows] = res.valueRanges[i].values || [];
    data[t] = rows.filter(r => r[0]).map(r => Object.fromEntries(head.map((h, j) => [h, r[j] ?? ""])));
  });
  store.set("data", data);
}

async function setCell(id, col, value) {
  const ids = await api(`${SHEETS}/${sheetId}/values/itens!A:A`);
  const row = (ids.values || []).findIndex(r => r[0] === id) + 1;
  if (!row) throw new Error("Este item mudou. Toque em atualizar.");
  await api(`${SHEETS}/${sheetId}/values/itens!${col}${row}?valueInputOption=RAW`, "PUT", { values: [[value]] });
}

// ---------- ações ----------
let queue = Promise.resolve();
function run(action) {
  const auth = ensure(); // dentro do toque
  auth.catch(() => {});
  queue = queue.then(async () => {
    try { await auth; $("msg").textContent = ""; if (!sheetId) await load(); await action(); store.set("data", data); }
    catch (e) { $("msg").textContent = e.message || "Não consegui salvar."; }
    render();
  });
  return queue;
}
const refresh = () => run(load);
function toggle(item) {
  run(async () => {
    const v = yes(item.feito) ? "" : "1";
    await setCell(item.id, COL_FEITO, v);
    const now = data.itens.find(x => x.id === item.id); if (now) now.feito = v;
  });
}

// ---------- datas ----------
const MONTHS = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro", "outubro", "novembro", "dezembro"];
const SHORT = ["jan", "fev", "mar", "abr", "mai", "jun", "jul", "ago", "set", "out", "nov", "dez"];
const WEEKDAYS = ["Domingo", "Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado"];
const pad = n => String(n).padStart(2, "0");
const at = s => new Date(s + "T12:00:00");
const addDays = (s, n) => { const d = at(s); d.setDate(d.getDate() + n); return iso(d); };
const mondayOf = s => addDays(s, -((at(s).getDay() + 6) % 7));
const br = s => s.slice(8) + "/" + s.slice(5, 7);
const short = s => +s.slice(8) + " de " + SHORT[+s.slice(5, 7) - 1];
const cap = t => t[0].toUpperCase() + t.slice(1);
const today = () => iso(new Date());
const desktop = () => matchMedia("(min-width: 1000px)").matches;

// ---------- itens ----------
function parseHora(h) {
  const m = String(h).match(/^(\d{1,2})h(\d{2})?(?:\s*às\s*(\d{1,2})h(\d{2})?)?$/);
  if (!m) return { label: h ? cap(String(h).toLowerCase()) : "", range: "", start: h === "MANHÃ" ? 360 : 1290, mins: 0 };
  const t = (a, b) => pad(a) + ":" + (b || "00");
  const start = +m[1] * 60 + +(m[2] || 0);
  return { label: t(m[1], m[2]), range: m[3] ? t(m[1], m[2]) + " - " + t(m[3], m[4]) : "", start, mins: m[3] ? +m[3] * 60 + +(m[4] || 0) - start : 0 };
}
const fmt = n => Math.floor(n / 60) + "h" + (n % 60 ? pad(n % 60) : "");
const deskMins = list => list.filter(c => c.tipo === "card" && c.cat === "est" && c.mesa !== "0").reduce((t, c) => t + parseHora(c.hora).mins, 0);
const infoOf = date => data.dias.find(d => d.data === date) || {};
const colorOf = x => x.tipo !== "card" || x.cat === "com" || !CATS.includes(x.cat) ? "com" : x.cat;
// Ordem da tela e das barrinhas: tarefas de dia inteiro primeiro, depois por horário.
function byDate() {
  const m = {};
  for (const x of data.itens) if (!yes(x.apagado)) (m[x.data] ||= []).push(x);
  const key = x => x.tipo === "card" ? parseHora(x.hora).start : -1;
  for (const k in m) m[k].sort((a, b) => key(a) - key(b) || (+a.ordem || 0) - (+b.ordem || 0));
  return m;
}

const svg = (d, cls) => {
  const s = document.createElementNS("http://www.w3.org/2000/svg", "svg"), p = document.createElementNS("http://www.w3.org/2000/svg", "path");
  s.setAttribute("viewBox", "0 0 24 24"); s.setAttribute("class", cls); s.setAttribute("aria-hidden", "true"); p.setAttribute("d", d); s.append(p); return s;
};
const ICON_CAL = "M7 2h2v2h6V2h2v2h1a3 3 0 0 1 3 3v12a3 3 0 0 1-3 3H6a3 3 0 0 1-3-3V7a3 3 0 0 1 3-3h1zm0 9v2h10v-2zm0 5v2h6v-2z";

// ---------- clima (Open-Meteo), só depois que ela liberar a localização ----------
function wxIcon(code) {
  if (code <= 1) return el("span", "wxi sun");
  return el("span", "wxi", code <= 3 ? "⛅" : code <= 48 ? "🌫️" : code >= 95 ? "⛈️" : code >= 71 && code <= 77 ? "🌨️" : "🌧️");
}
async function loadWeather(force) {
  if (!wx?.lat || (!force && wx.at && Date.now() - wx.at < 3 * 36e5)) return;
  try {
    const r = await fetch(`https://api.open-meteo.com/v1/forecast?latitude=${wx.lat}&longitude=${wx.lon}&daily=weather_code,temperature_2m_max,temperature_2m_min&timezone=auto&forecast_days=7`);
    if (!r.ok) return;
    const d = (await r.json()).daily;
    wx.days = Object.fromEntries(d.time.map((t, i) => [t, { code: d.weather_code[i], max: Math.round(d.temperature_2m_max[i]), min: Math.round(d.temperature_2m_min[i]) }]));
    wx.at = Date.now(); store.set("wx", wx); render();
  } catch {} // sem internet: fica a última previsão guardada
}
function enableWeather() {
  if (!navigator.geolocation) return toast("Este aparelho não informa a localização.");
  navigator.geolocation.getCurrentPosition(p => {
    // arredondado (cerca de 10 km) antes de guardar ou enviar
    wx = { lat: p.coords.latitude.toFixed(1), lon: p.coords.longitude.toFixed(1) };
    store.set("wx", wx); loadWeather(true); render();
  }, () => toast("Sem a permissão de localização não dá para mostrar o clima."));
}

// ---------- tela ----------
function removeExtra(item) {
  run(async () => { await setCell(item.id, COL_APAGADO, "1"); const n = data.itens.find(x => x.id === item.id); if (n) n.apagado = "1"; });
}

function taskCard(c) {
  const on = yes(c.feito), row = el("div", "task" + (on ? " done" : ""));
  const b = el("button", "tbtn"); b.type = "button"; b.setAttribute("aria-pressed", on);
  const t = el("span", "tx"); t.append(el("b", null, (on ? "☑ " : "☐ ") + c.titulo), el("small", null, "Todo o dia"));
  b.append(svg(ICON_CAL, "cal-ic"), t); b.onclick = () => toggle(c); row.append(b);
  if (c.tipo === "extra") {
    const del = el("button", "del", "✕"); del.type = "button"; del.setAttribute("aria-label", "Apagar item");
    del.onclick = () => { if (!del.dataset.sure) { del.dataset.sure = 1; del.textContent = "Apagar?"; return; } removeExtra(c); };
    row.append(del);
  }
  return row;
}

function eventRow(c) {
  const on = yes(c.feito), h = parseHora(c.hora);
  const b = el("button", "ev " + colorOf(c) + (on ? " done" : "")); b.type = "button"; b.setAttribute("aria-pressed", on);
  const t = el("span", "tx"); t.append(el("b", null, (on ? "✓ " : "") + c.titulo));
  const sub = [h.range, c.sub].filter(Boolean).join(" · "); if (sub) t.append(el("small", null, sub));
  b.append(el("time", null, h.label), el("i"), t); b.onclick = () => toggle(c);
  return b;
}

function eventsOf(list) {
  const box = el("div");
  for (const c of list) box.append(c.tipo === "card" ? eventRow(c) : taskCard(c));
  if (!list.length) box.append(el("p", "empty", "Sem eventos"));
  return box;
}

function dayPanel(date, list) {
  const panel = el("section"), d = at(date), info = infoOf(date), moon = moonOf(date);
  panel.id = "day"; panel.dataset.date = date;
  const head = el("button", "dhead" + (d.getDay() === 0 ? " sunday" : "")); head.type = "button";
  head.append(el("span", "n", String(d.getDate())), el("span", "w", WEEKDAYS[d.getDay()].slice(0, 3).toUpperCase() + "."));
  if (info.tag) head.append(el("span", "tag", info.tag));
  head.onclick = () => setFull(!full);
  const line = el("div", "wx"), f = wx?.days?.[date];
  if (f) line.append(wxIcon(f.code), el("span", null, f.max + "°/" + f.min + "°C"));
  if (!wx?.lat) { const b = el("button", "link", "Mostrar o clima"); b.type = "button"; b.onclick = enableWeather; line.append(el("span", "wxi sun"), b); }
  if (moon) line.append(el("span", null, moon.icon + " " + moon.name));
  if (deskMins(list)) line.append(el("span", "mesa", "Mesa " + fmt(deskMins(list))));
  panel.append(head, line, eventsOf(list));
  return panel;
}

function renderMonth(root) {
  const y = at(sel).getFullYear(), m = at(sel).getMonth(), items = byDate(), now = today();
  $("title").textContent = MONTHS[m] + (y === at(now).getFullYear() ? "" : " " + y);
  const cal = el("div", "cal"), wd = el("div", "wdays");
  for (const w of "DSTQQSS") wd.append(el("span", null, w));
  cal.append(wd);
  const off = new Date(y, m, 1, 12).getDay(), start = addDays(`${y}-${pad(m + 1)}-01`, -off);
  const weeks = Math.ceil((off + new Date(y, m + 1, 0).getDate()) / 7);
  for (let w = 0; w < weeks; w++) {
    const row = el("div", "wk");
    for (let i = 0; i < 7; i++) {
      const day = addDays(start, w * 7 + i), list = items[day] || [], moon = moonOf(day), f = wx?.days?.[day];
      const cell = el("button", "cell" + (list.length ? " " + colorOf(list[0]) : "") + (at(day).getMonth() !== m ? " out" : "") +
        (i === 0 ? " sunday" : "") + (day === now ? " today" : "") + (day === sel ? " sel" : ""));
      cell.type = "button"; cell.dataset.date = day;
      cell.setAttribute("aria-label", [br(day), moon?.name, ...list.map(x => x.titulo)].filter(Boolean).join(", "));
      if (moon) cell.append(el("span", "moon", moon.icon));
      const num = el("span", "num"); num.append(el("b", null, String(+day.slice(8))));
      if (f) num.append(wxIcon(f.code));
      const bars = el("span", "bars");
      for (const x of list.slice(0, 4)) bars.append(el("i", colorOf(x) + (yes(x.feito) ? " done" : "")));
      cell.append(num, bars);
      cell.onclick = () => { sel = day; render(); };
      row.append(cell);
      if (day === sel) row.classList.add("cur");
    }
    cal.append(row);
  }
  root.append(cal, dayPanel(sel, items[sel] || []));
}

function renderWeek(root) {
  const mon = mondayOf(sel), dates = [0, 1, 2, 3, 4, 5, 6].map(i => addDays(mon, i)), items = byDate(), now = today();
  $("title").textContent = br(mon) + " a " + br(dates[6]);
  const moons = el("div", "sub", dates.filter(moonOf).map(d => `${moonOf(d).icon} ${moonOf(d).name}: ${WEEKDAYS[at(d).getDay()].toLowerCase()} ${br(d)}`).join(" · "));
  const all = dates.flatMap(d => items[d] || []);
  const total = deskMins(all), done = deskMins(all.filter(c => yes(c.feito)));
  const hours = el("div", "sub", "Horas de mesa: " + fmt(done) + " feitas de " + fmt(total)); hours.id = "hours";
  const prog = el("div", "prog"), bar = el("i"); bar.style.width = (total ? 100 * done / total : 0) + "%"; prog.append(bar);
  const tabs = el("div"), week = el("div"); tabs.id = "tabs"; week.id = "week";
  for (const d of dates) {
    const cls = (d === sel ? " sel" : "") + (d === now ? " today" : "");
    const tab = el("button", cls); tab.type = "button";
    tab.append(el("div", null, WEEKDAYS[at(d).getDay()].slice(0, 3)), el("div", null, d.slice(8)));
    tab.onclick = () => { sel = d; render(); };
    tabs.append(tab);
    const col = el("section", "col" + cls);
    col.append(el("h3", null, WEEKDAYS[at(d).getDay()] + " " + br(d)), eventsOf(items[d] || []));
    week.append(col);
  }
  root.append(moons, hours, prog, tabs, week, el("footer", null, data.semanas.find(s => s.id === mon)?.rodape || ""));
}

function renderYear(root) {
  const y = at(sel).getFullYear(), items = byDate(), now = today();
  $("title").textContent = String(y);
  for (let m = 0; m < 12; m++) {
    const b = el("button", "mini"); b.type = "button"; b.dataset.month = m + 1;
    b.setAttribute("aria-label", MONTHS[m] + " de " + y);
    const g = el("span", "mg");
    for (const w of "DSTQQSS") g.append(el("span", "w", w));
    for (let i = new Date(y, m, 1, 12).getDay(); i > 0; i--) g.append(el("span"));
    for (let k = 1, n = new Date(y, m + 1, 0).getDate(); k <= n; k++) {
      const day = `${y}-${pad(m + 1)}-${pad(k)}`;
      g.append(el("span", (day === now ? "today " : "") + (items[day] ? "has" : ""), String(k)));
    }
    b.append(el("strong", null, cap(MONTHS[m])), g);
    b.onclick = () => { view = "mes"; full = false; sel = monthDay(y, m); render(); };
    root.append(b);
  }
}

function render() {
  const root = $("view"), old = $("day"), keep = old && { date: old.dataset.date, top: old.scrollTop }, rootTop = root.scrollTop, was = root.dataset.view;
  $("login").hidden = !window.CLIENT_ID || tokenOk();
  $("login").textContent = data.itens.length ? "Entrar para atualizar" : "Entrar com o Google";
  root.textContent = ""; root.dataset.view = view; root.className = view + (full && view === "mes" ? " dia" : "");
  ({ mes: renderMonth, semana: renderWeek, ano: renderYear })[view](root);
  if (keep && $("day")?.dataset.date === keep.date) $("day").scrollTop = keep.top;
  root.scrollTop = was === view ? rootTop : 0;
  $("now").firstElementChild.textContent = String(at(today()).getDate());
  $("add").hidden = view === "ano";
  $("new").placeholder = "Adic. em " + short(sel) + ".";
  for (const b of $("drawer").querySelectorAll("[data-v]")) b.setAttribute("aria-current", b.dataset.v === view);
  $("wx-on").textContent = wx?.lat ? "Atualizar o clima" : "Mostrar o clima";
}

// ---------- navegação ----------
// Dia escolhido ao abrir um mês: hoje, se for o mês atual; senão, o dia 1.
function monthDay(y, m) {
  const first = iso(new Date(y, m, 1, 12));
  return first.slice(0, 7) === today().slice(0, 7) ? today() : first;
}
function step(n) {
  const d = at(sel);
  if (view === "semana" || (view === "mes" && full && !desktop())) sel = addDays(sel, 7 * n);
  else if (view === "mes") sel = monthDay(d.getFullYear(), d.getMonth() + n);
  else sel = monthDay(d.getFullYear() + n, d.getMonth());
  render();
}
// Recolhe o mês para a semana do dia escolhido (ou abre o mês de novo).
function setFull(v) {
  if (desktop()) return;
  full = v;
  $("view").classList.toggle("dia", v);
  if (!v && $("day")) $("day").scrollTop = 0;
}

$("login").onclick = refresh;
$("now").onclick = () => { view = "mes"; full = false; sel = today(); render(); };
$("title").onclick = () => { view = "ano"; full = false; render(); };

$("menu").onclick = () => { $("drawer").hidden = false; };
$("drawer").onclick = e => {
  const b = e.target.closest("button");
  if (b?.dataset.v) { view = b.dataset.v; full = false; render(); }
  if (b?.id === "reload") { refresh(); loadWeather(true); }
  if (b?.id === "wx-on") wx?.lat ? loadWeather(true) : enableWeather();
  if (b || e.target === $("drawer")) $("drawer").hidden = true;
};

// busca
const norm = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
function search() {
  const q = norm($("q").value.trim()), out = $("results");
  out.textContent = "";
  if (!q) return;
  const found = data.itens.filter(x => !yes(x.apagado) && norm(x.titulo + " " + x.sub).includes(q))
    .sort((a, b) => a.data.localeCompare(b.data) || parseHora(a.hora).start - parseHora(b.hora).start);
  for (const x of found.slice(0, 100)) {
    const b = el("button", "hit " + colorOf(x)); b.type = "button";
    b.append(el("small", null, short(x.data) + " " + x.data.slice(0, 4) + (x.hora ? " · " + parseHora(x.hora).label : "")), el("b", null, x.titulo));
    b.onclick = () => { $("find").hidden = true; view = "mes"; sel = x.data; full = !desktop(); render(); };
    out.append(b);
  }
  if (!found.length) out.append(el("p", "empty", "Nada encontrado"));
}
$("search").onclick = () => { $("find").hidden = false; $("q").value = ""; search(); $("q").focus(); };
$("q").oninput = search;
$("close").onclick = () => { $("find").hidden = true; };

// barra "Adic. em ..."
$("add").onsubmit = e => {
  e.preventDefault();
  const titulo = $("new").value.trim();
  if (!titulo) return $("new").focus();
  const date = sel, item = { id: "x" + Date.now().toString(36), semana: mondayOf(date), data: date, tipo: "extra", titulo, ordem: String(Date.now()) };
  run(async () => {
    await api(`${SHEETS}/${sheetId}/values/itens:append?valueInputOption=RAW`, "POST", { values: [TABS.itens.map(k => item[k] ?? "")] });
    data.itens.push(item);
    if ($("new").value.trim() === titulo) { $("new").value = ""; $("new").blur(); }
  });
};

// ---------- gestos ----------
// Arrastar para cima ou para baixo no mês abre o dia inteiro; no dia aberto, arrastar para baixo (no topo) volta.
// Para os lados: no calendário troca de mês/semana; na lista troca de dia.
let touch = null;
$("view").addEventListener("touchstart", e => {
  const panel = e.target.closest("#day");
  touch = e.touches.length > 1 || e.target.closest("#tabs") ? null
    : { x: e.touches[0].clientX, y: e.touches[0].clientY, panel: !!panel, top: panel ? panel.scrollTop : 0 };
}, { passive: true });
$("view").addEventListener("touchend", e => {
  if (!touch) return;
  const t = touch, dx = e.changedTouches[0].clientX - t.x, dy = e.changedTouches[0].clientY - t.y;
  touch = null;
  if (Math.abs(dx) > 60 && Math.abs(dx) > 1.5 * Math.abs(dy)) {
    if (view === "mes" && t.panel) { sel = addDays(sel, dx < 0 ? 1 : -1); render(); } else step(dx < 0 ? 1 : -1);
  } else if (view === "mes" && Math.abs(dy) > 45 && Math.abs(dy) > Math.abs(dx)) {
    if (!full) setFull(true);
    else if (dy > 0 && (!t.panel || t.top <= 0)) setFull(false);
  }
}, { passive: true });

// ---------- botão voltar do celular ----------
// Um toque na tela arma a proteção: o "voltar" fecha o que está aberto, volta para hoje e só então avisa.
let toastTimer;
function toast(t) { $("toast").textContent = t; clearTimeout(toastTimer); toastTimer = setTimeout(() => $("toast").textContent = "", 2800); }
addEventListener("pointerdown", () => { if (!history.state?.guard) history.pushState({ guard: 1 }, ""); }, true);
function back() {
  if (!$("find").hidden) $("find").hidden = true;
  else if (!$("drawer").hidden) $("drawer").hidden = true;
  else if (full) setFull(false);
  else if (view !== "mes" || sel !== today()) { view = "mes"; sel = today(); render(); }
  else return false;
  return true;
}
addEventListener("popstate", e => {
  if (e.state?.guard) return;
  if (back()) history.pushState({ guard: 1 }, "");
  else toast("Toque em voltar de novo para sair");
});

addEventListener("visibilitychange", () => {
  if (document.visibilityState !== "visible") return;
  if (tokenOk()) refresh(); else render();
  loadWeather();
});
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
render();
if (tokenOk() && window.CLIENT_ID) refresh();
loadWeather();
