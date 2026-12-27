"use strict";
// Marcas e itens novos ficam numa planilha do Google Drive da própria usuária; os eventos vêm do Google Agenda dela.
// Permissões pedidas: drive.file (só os arquivos que este app criar) e calendar.readonly (ler a agenda).
// calendar.events (criar e apagar eventos) só é pedida quando a primeira coisa é salva na Agenda.
const SCOPE = "https://www.googleapis.com/auth/drive.file";
const CAL_SCOPE = "https://www.googleapis.com/auth/calendar.readonly";
const CAL_WRITE = "https://www.googleapis.com/auth/calendar.events";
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
const clients = {};
let waiting = null;
let view = "mes", sel = iso(new Date()), full = false; // full: mês recolhido, dia inteiro na tela
let wx = store.get("wx"); // clima: {lat, lon, at, days}

// ---------- login ----------
const tokenOk = () => token && token.exp > Date.now() + 60000;
function login(write) {
  // precisa ser chamado direto de um toque, senão o navegador bloqueia a janela
  return new Promise((resolve, reject) => {
    if (!window.google?.accounts) return reject(new Error("Sem internet ou o Google ainda está carregando. Tente de novo."));
    waiting = { resolve, reject };
    const scope = [SCOPE, CAL_SCOPE, ...(write ? [CAL_WRITE] : [])].join(" ");
    const client = clients[scope] ||= google.accounts.oauth2.initTokenClient({
      client_id: window.CLIENT_ID, scope,
      callback: r => {
        const has = s => google.accounts.oauth2.hasGrantedAllScopes(r, s);
        if (r.error || !has(SCOPE)) return waiting.reject(new Error("O Google não liberou o acesso ao arquivo. Tente entrar de novo e marque a permissão."));
        token = { value: r.access_token, exp: Date.now() + r.expires_in * 1000, cal: has(CAL_SCOPE), write: has(CAL_WRITE) };
        store.set("token", token);
        waiting.resolve();
      },
      error_callback: () => waiting.reject(new Error("A janela de entrada do Google foi fechada ou bloqueada."))
    });
    client.requestAccessToken({ prompt: "" });
  });
}
const canWrite = () => tokenOk() && !!token.write;
const ensure = () => tokenOk() ? Promise.resolve() : login();

async function api(url, method = "GET", body) {
  const r = await fetch(url, { method, headers: { Authorization: "Bearer " + token.value, "Content-Type": "application/json" }, body: body && JSON.stringify(body) });
  if (r.status === 401) { token = null; store.set("token", null); throw new Error("Sua entrada venceu. Toque em Entrar de novo."); }
  if (!r.ok) { const e = new Error("O Google recusou o pedido (erro " + r.status + ")."); e.status = r.status; e.body = await r.text().catch(() => ""); throw e; }
  return r.status === 204 ? null : r.json();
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
function run(action, auth = ensure()) { // o login precisa começar dentro do toque
  auth.catch(() => {});
  queue = queue.then(async () => {
    try { await auth; $("msg").textContent = ""; if (!sheetId) await load(); await action(); store.set("data", data); }
    catch (e) { $("msg").textContent = e.message || "Não consegui salvar."; }
    render();
  });
  return queue;
}
const refresh = auth => run(load, auth).then(() => loadCalendar(wantedYears()));
const append = item => api(`${SHEETS}/${sheetId}/values/itens:append?valueInputOption=RAW`, "POST", { values: [TABS.itens.map(k => item[k] ?? "")] });
function toggle(item) {
  run(async () => {
    const v = yes(item.feito) ? "" : "1";
    let row = data.itens.find(x => x.id === item.id);
    // evento da Agenda ainda sem marca: a marca vira uma linha na planilha (a Agenda não é alterada)
    if (!row && item.tipo === "g") {
      row = { id: item.id, semana: mondayOf(item.data), data: item.data, tipo: "marca", feito: v };
      await append(row);
      data.itens.push(row);
    } else {
      await setCell(item.id, COL_FEITO, v);
      if (row) row.feito = v;
    }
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
  return { label: t(m[1], m[2]), range: m[3] ? t(m[1], m[2]) + " - " + t(m[3], m[4]) : "", start, mins: m[3] ? (+m[3] * 60 + +(m[4] || 0) - start + 1440) % 1440 : 0 };
}
const fmt = n => Math.floor(n / 60) + "h" + (n % 60 ? pad(n % 60) : "");
const deskMins = list => list.filter(c => c.tipo === "g" ? c.mesa === true : c.tipo === "card" && c.cat === "est" && c.mesa !== "0").reduce((t, c) => t + parseHora(c.hora).mins, 0);
const infoOf = date => data.dias.find(d => d.data === date) || {};
const colorOf = x => CATS.includes(x.cat) ? x.cat : "com";
function paint(node, x) {
  if (!x?.color) return;
  node.style.setProperty("--bar", x.color);
  node.style.setProperty("--tint", `color-mix(in srgb, ${x.color} 22%, #000)`);
}
const norm = s => String(s || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
// quem tem horário vira linha na lista; o resto é cartão de "todo o dia"
const timed = x => x.tipo === "card" || (!!x.hora && x.tipo !== "check");
const startOf = x => timed(x) ? parseHora(x.hora).start : -1;

// Junta a planilha com o Google Agenda, sem repetir o que está nos dois.
// Ordem da tela e das barrinhas: dia inteiro primeiro, depois por horário.
function byDate() {
  const m = {}, cal = {}, marks = {}, seen = new Set(), inherited = new Set();
  for (const [year, list] of Object.entries(gcal)) for (const g of list) {
    const own = g.data.slice(0, 4);
    if (own !== year && gcal[own]) continue; // cada ano guardado manda nos seus próprios dias
    const key = g.id + "|" + g.data;
    if (seen.has(key)) continue;
    seen.add(key);
    // a fase da lua já aparece calculada: não repetir o evento "🌗 Lua minguante"
    if (!g.hora && /^[\u{1F311}-\u{1F318}]/u.test(g.titulo) && moonOf(g.data)) continue;
    (cal[g.data] ||= []).push(g);
  }
  for (const x of data.itens) {
    if (x.tipo === "marca") { marks[x.id] ??= x.feito; continue; }
    if (yes(x.apagado)) continue;
    const g = cal[x.data];
    if (g && (x.tipo === "card" || x.tipo === "check")) {
      const twin = g.find(e => norm(e.titulo) === norm(x.titulo) && (x.tipo === "check" || startOf(e) === startOf(x)));
      if (twin && yes(x.feito)) inherited.add(twin.id);
      // dia que já tem horários na Agenda: vale a Agenda, e a cópia da planilha sai da tela
      if (twin || g.some(e => e.hora && !e.holiday)) continue;
    }
    (m[x.data] ||= []).push(x);
  }
  for (const d in cal) for (const g of cal[d]) (m[d] ||= []).push({ ...g, feito: marks[g.id] ?? (g.done || inherited.has(g.id) ? "1" : "") });
  for (const k in m) m[k].sort((a, b) => startOf(a) - startOf(b) || (+a.ordem || 0) - (+b.ordem || 0));
  return m;
}

// ---------- Google Agenda (só leitura) ----------
const CAL = "https://www.googleapis.com/calendar/v3";
// Cor pela agenda, igual à legenda do menu; agenda com outro nome usa a cor dela no Google.
const CAL_CATS = [[/estud/i, "est"], [/treino|lazer/i, "tre"], [/aliment/i, "ali"], [/planejamento|casa/i, "cas"]];
const EVENT_COLORS = ["", "#7986cb", "#33b679", "#8e24aa", "#e67c73", "#f6bf26", "#f4511e", "#039be5", "#616161", "#3f51b5", "#0b8043", "#d50000"];
let gcal = store.get("gcal") || {}; // {ano: [eventos]}, guardado no aparelho
let cals = store.get("cals") || []; // as agendas, para saber onde salvar cada categoria
const calAsked = new Set(); // anos já pedidos nesta abertura
let calQueue = Promise.resolve(), calErr = "";

const hm = d => d.getHours() + "h" + (d.getMinutes() ? pad(d.getMinutes()) : "");
function fromEvent(e, c) {
  if (!e.start || e.status === "cancelled" || e.eventType === "workingLocation" || e.attendees?.some(a => a.self && a.responseStatus === "declined")) return [];
  const holiday = /#holiday@/.test(c.id);
  const cat = c.primary || holiday ? "com" : CAL_CATS.find(([re]) => re.test(c.summaryOverride || c.summary || ""))?.[1] || "";
  const color = EVENT_COLORS[+e.colorId] || (!cat && /^#[0-9a-f]{6}$/i.test(c.backgroundColor) ? c.backgroundColor : "");
  const title = (e.summary || "(sem título)").trim();
  const allDay = !!e.start.date;
  const from = allDay ? at(e.start.date) : new Date(e.start.dateTime), to = allDay ? at(e.end.date) : new Date(e.end.dateTime);
  // o fim não conta: o que acaba à meia-noite não entra no dia seguinte
  const first = iso(from);
  let last = iso(new Date(to - (allDay ? 864e5 : 1)));
  if (last < first) last = first;
  let note = String(e.description || "");
  if (!e.extendedProperties?.private?.meuPlanejamento && /<[a-z\/][^>]*>|&#?\w+;/i.test(note)) // o Google guarda em HTML; o que foi escrito aqui fica como está
    note = new DOMParser().parseFromString(note.replace(/<br\s*\/?>|<\/(p|li|div)>/gi, "\n"), "text/html").body.textContent;
  note = note.trim().slice(0, 600);
  const out = [];
  for (let d = first, i = 0; d <= last && i < 62; d = addDays(d, 1), i++) {
    let hora = "";
    if (!allDay && (d === first || d === last)) {
      const start = d === first ? hm(from) : "0h";
      const end = d !== last ? "" : iso(to) === d ? hm(to) : "24h";
      hora = end ? start + " às " + end : start;
    }
    out.push({
      id: "g:" + e.id + (first === last ? "" : "@" + d), data: d, tipo: "g", cat: cat || "com", color, hora, holiday,
      titulo: title.replace(/^[☐☑✅]\s*/, ""), task: /^[☐☑✅]/.test(title), done: /^[☑✅]/.test(title),
      sub: note, place: e.location || "",
      mine: e.extendedProperties?.private?.meuPlanejamento === "1", cal: c.id, eid: e.id,
      mesa: cat === "est" && !!hora && /revis/i.test(title) && !/legale|orat/i.test(title)
    });
  }
  return out;
}

async function fetchYear(year) {
  const list = (await api(`${CAL}/users/me/calendarList?maxResults=250&fields=items(id,summary,summaryOverride,backgroundColor,primary,accessRole)`)).items || [];
  cals = list; store.set("cals", cals);
  const range = `timeMin=${new Date(year - 1, 11, 24).toISOString()}&timeMax=${new Date(year + 1, 0, 8).toISOString()}`;
  const fields = "nextPageToken,items(id,status,summary,description,location,start,end,colorId,eventType,attendees(self,responseStatus),extendedProperties)";
  const all = await Promise.all(list.map(async c => {
    const out = [];
    let page = "";
    do {
      let r;
      try { r = await api(`${CAL}/calendars/${encodeURIComponent(c.id)}/events?singleEvents=true&maxResults=2500&${range}&fields=${fields}${page && "&pageToken=" + encodeURIComponent(page)}`); }
      catch (e) { if (e.status === 404) return out; throw e; } // uma agenda que sumiu não derruba as outras
      for (const e of r.items || []) out.push(...fromEvent(e, c));
      page = r.nextPageToken || "";
    } while (page);
    return out;
  }));
  gcal[year] = all.flat();
}
function wantedYears() {
  const now = new Date(), y = now.getFullYear();
  return [...new Set([y, at(sel).getFullYear(), ...(now.getMonth() >= 10 ? [y + 1] : [])])];
}
function loadCalendar(years) {
  if (!tokenOk() || !token.cal) return calQueue;
  for (const y of years) calAsked.add(y);
  return calQueue = calQueue.then(async () => {
    try {
      for (const y of years) await fetchYear(y);
      calErr = "";
      store.set("gcal", gcal);
    } catch (e) {
      const why = e.body || "";
      if (/accessNotConfigured|SERVICE_DISABLED/.test(why)) calErr = "api";
      else if (/insufficientPermissions|SCOPE_INSUFFICIENT/.test(why)) { if (token) { token.cal = false; store.set("token", token); } calErr = ""; }
      else calErr = "Não consegui ler o Google Agenda agora.";
    }
    render();
  });
}
const calFor = date => { const y = at(date).getFullYear(); if (calAsked.size && !calAsked.has(y)) loadCalendar([y]); };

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
    const r = await fetch(`https://api.open-meteo.com/v1/forecast?latitude=${wx.lat}&longitude=${wx.lon}&daily=weather_code,temperature_2m_max,temperature_2m_min&timezone=auto&forecast_days=16`);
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
function removeItem(item) {
  if (item.tipo !== "g") return run(async () => { await setCell(item.id, COL_APAGADO, "1"); const n = data.itens.find(x => x.id === item.id); if (n) n.apagado = "1"; });
  run(async () => {
    if (!token.write) throw new Error("Falta a permissão para apagar eventos da Agenda.");
    try { await api(`${CAL}/calendars/${encodeURIComponent(item.cal)}/events/${encodeURIComponent(item.eid)}`, "DELETE"); }
    catch (e) { if (e.status !== 404 && e.status !== 410) throw e; }
    await calQueue;
    for (const y in gcal) gcal[y] = gcal[y].filter(g => g.eid !== item.eid || g.cal !== item.cal);
    store.set("gcal", gcal);
  }, canWrite() ? Promise.resolve() : login(true));
}
// só o que foi criado no app ganha o ✕; o segundo toque confirma
const removable = c => c.tipo === "extra" || c.tipo === "evento" || (c.tipo === "g" && c.mine);
function delButton(c) {
  const del = el("button", "del", "✕"); del.type = "button"; del.setAttribute("aria-label", "Apagar " + c.titulo);
  del.onclick = () => { if (!del.dataset.sure) { del.dataset.sure = 1; del.textContent = "Apagar?"; return; } removeItem(c); };
  return del;
}

function taskCard(c) {
  const box = c.tipo === "g" ? c.task : c.tipo !== "evento", on = box && yes(c.feito), row = el("div", "task " + colorOf(c) + (on ? " done" : ""));
  const b = el(box ? "button" : "div", "tbtn");
  if (box) { b.type = "button"; b.setAttribute("aria-pressed", on); b.onclick = () => toggle(c); }
  const t = el("span", "tx"); t.append(el("b", null, (box ? (on ? "☑ " : "☐ ") : "") + c.titulo), el("small", null, ["Todo o dia", c.place].filter(Boolean).join(" · ")));
  if (c.sub) t.append(el("small", "obs", c.sub));
  b.append(svg(ICON_CAL, "cal-ic"), t); row.append(b); paint(row, c);
  if (removable(c)) row.append(delButton(c));
  return row;
}

function eventRow(c) {
  const on = yes(c.feito), h = parseHora(c.hora);
  const b = el("button", "ev " + colorOf(c) + (on ? " done" : "")); b.type = "button"; b.setAttribute("aria-pressed", on);
  const t = el("span", "tx"); t.append(el("b", null, (on ? "✓ " : "") + c.titulo));
  const line = [h.range, c.place].filter(Boolean).join(" · "); if (line) t.append(el("small", null, line));
  if (c.sub) t.append(el("small", "obs", c.sub));
  b.append(el("time", null, h.label), el("i"), t); b.onclick = () => toggle(c); paint(b, c);
  if (!removable(c)) return b;
  const row = el("div", "evrow"); row.append(b, delButton(c));
  return row;
}

function eventsOf(list) {
  const box = el("div");
  for (const c of list) box.append(timed(c) ? eventRow(c) : taskCard(c));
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
  const line = el("div", "wx"), w = el("span", "wxday"), f = wx?.days?.[date]; // clima só aparece com o dia aberto
  if (f) w.append(wxIcon(f.code), el("span", null, f.max + "°/" + f.min + "°C"));
  else if (wx?.days) w.append(el("span", null, "Sem previsão para este dia"));
  if (!wx?.lat) { const b = el("button", "link", "Mostrar o clima"); b.type = "button"; b.onclick = enableWeather; w.append(el("span", "wxi sun"), b); }
  line.append(w);
  if (moon) line.append(el("span", null, moon.icon + " " + moon.name));
  if (deskMins(list)) line.append(el("span", "mesa", "Mesa " + fmt(deskMins(list))));
  panel.append(head, line, eventsOf(list));
  return panel;
}

const monthTitle = date => MONTHS[at(date).getMonth()] + (date.slice(0, 4) === today().slice(0, 4) ? "" : " " + date.slice(0, 4));

// Grade do mês de "date", com esse dia escolhido.
function monthGrid(date, items) {
  const y = at(date).getFullYear(), m = at(date).getMonth(), now = today(), grid = el("div", "grid");
  const off = new Date(y, m, 1, 12).getDay(), start = addDays(`${y}-${pad(m + 1)}-01`, -off);
  const weeks = Math.ceil((off + new Date(y, m + 1, 0).getDate()) / 7);
  for (let w = 0; w < weeks; w++) {
    const row = el("div", "wk");
    for (let i = 0; i < 7; i++) {
      const day = addDays(start, w * 7 + i), list = items[day] || [], moon = moonOf(day);
      const cell = el("button", "cell" + (list.length ? " " + colorOf(list[0]) : "") + (at(day).getMonth() !== m ? " out" : "") +
        (i === 0 ? " sunday" : "") + (day === now ? " today" : "") + (day === date ? " sel" : ""));
      cell.type = "button"; cell.dataset.date = day; paint(cell, list[0]);
      cell.setAttribute("aria-label", [br(day), moon?.name, ...list.map(x => x.titulo)].filter(Boolean).join(", "));
      if (moon) cell.append(el("span", "moon", moon.icon));
      const num = el("span", "num"); num.append(el("b", null, String(+day.slice(8))));
      const bars = el("span", "bars");
      for (const x of list.slice(0, 4)) { const i = el("i", colorOf(x) + (yes(x.feito) ? " done" : "")); paint(i, x); bars.append(i); }
      cell.append(num, bars);
      cell.onclick = () => { sel = day; render(); };
      row.append(cell);
      if (day === date) row.classList.add("cur");
    }
    grid.append(row);
  }
  return grid;
}

function renderMonth(root) {
  const items = byDate();
  $("title").textContent = monthTitle(sel);
  const cal = el("div", "cal"), wd = el("div", "wdays"), clip = el("div", "clip");
  for (const w of "DSTQQSS") wd.append(el("span", null, w));
  clip.append(monthGrid(sel, items));
  cal.append(wd, clip);
  root.append(cal, dayPanel(sel, items[sel] || []));
}

// ---------- aba Agenda: lista corrida ----------
let span = null, jump = false; // span: trecho de dias montado na lista
function agendaDay(day, list) {
  const s = el("section", "aday"); s.dataset.date = day;
  const d = at(day), h = el("h3", d.getDay() === 0 ? "sunday" : ""), f = wx?.days?.[day], moon = moonOf(day);
  h.append(el("span", null, WEEKDAYS[d.getDay()].slice(0, 3).toLowerCase() + "., " + d.getDate() + " " + SHORT[d.getMonth()] + "." + (day.slice(0, 4) === today().slice(0, 4) ? "" : " " + day.slice(0, 4))));
  if (f) h.append(wxIcon(f.code));
  if (moon) h.append(el("span", "amoon", moon.icon));
  s.append(h);
  if (list.length || !moon) s.append(eventsOf(list));
  return s;
}
function agendaDays(from, to, items) {
  const out = document.createDocumentFragment();
  for (let d = from; d <= to; d = addDays(d, 1)) if (items[d] || d === sel || d === today() || moonOf(d)) out.append(agendaDay(d, items[d] || []));
  return out;
}
function renderAgenda(root) {
  if (!span || sel < span.from || sel > span.to) span = { from: addDays(sel, -30), to: addDays(sel, 60) };
  root.append(agendaDays(span.from, span.to, byDate()));
}
// primeiro dia visível no alto da lista
const topDay = () => { const top = $("view").getBoundingClientRect().top; return [...$("view").querySelectorAll(".aday")].find(s => s.getBoundingClientRect().bottom > top + 40); };
const offsetIn = node => node.getBoundingClientRect().top - $("view").getBoundingClientRect().top;
function placeAgenda(keep) {
  const list = [...$("view").querySelectorAll(".aday")];
  let s = keep && list.find(x => x.dataset.date === keep.date);
  const y = s ? keep.y : 0;
  s ||= list.find(x => x.dataset.date >= sel) || list[list.length - 1];
  if (s) $("view").scrollTop += offsetIn(s) - y;
}
function extendAgenda(days) {
  calFor(days > 0 ? span.to : span.from);
  const items = byDate(), dates = Object.keys(items).sort();
  if (days > 0) {
    if (span.to >= (dates[dates.length - 1] || today())) return;
    const from = addDays(span.to, 1); span.to = addDays(span.to, days);
    $("view").append(agendaDays(from, span.to, items));
  } else {
    if (span.from <= (dates[0] || today())) return;
    const to = addDays(span.from, -1); span.from = addDays(span.from, days);
    const mark = $("view").querySelector(".aday"), y = mark && offsetIn(mark);
    $("view").prepend(agendaDays(span.from, to, items));
    if (mark) $("view").scrollTop += offsetIn(mark) - y;
  }
}
$("view").addEventListener("scroll", () => {
  const root = $("view");
  if (view !== "agenda" || root.dataset.view !== "agenda") return;
  const top = topDay();
  if (top) { sel = top.dataset.date; $("new").placeholder = "Adic. em " + short(sel) + "."; }
  if (root.scrollTop + root.clientHeight > root.scrollHeight - 900) extendAgenda(60);
  else if (root.scrollTop < 500) extendAgenda(-30);
}, { passive: true });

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
      const mark = items[day]?.some(x => x.tipo === "g" ? x.cat === "com" || x.task : x.tipo !== "card" || x.cat === "com");
      g.append(el("span", (day === now ? "today " : "") + (mark ? "has" : ""), String(k)));
    }
    b.append(el("strong", null, cap(MONTHS[m])), g);
    b.onclick = () => { view = "mes"; full = false; sel = monthDay(y, m); render(); };
    root.append(b);
  }
}

function render() {
  if (touch || sliding) { dirty = true; return; } // não remonta a tela no meio de um arrasto
  dirty = false;
  const root = $("view"), old = $("day"), keep = old && { date: old.dataset.date, top: old.scrollTop }, rootTop = root.scrollTop, was = root.dataset.view;
  const mark = was === "agenda" && view === "agenda" && !jump && topDay();
  const keepList = mark && { date: mark.dataset.date, y: offsetIn(mark) };
  jump = false;
  $("login").hidden = !window.CLIENT_ID || (tokenOk() && !!token.cal);
  $("login").textContent = tokenOk() ? "Ligar o Google Agenda" : data.itens.length ? "Entrar para atualizar" : "Entrar com o Google";
  const note = $("calmsg"); note.textContent = calErr === "api" ? "Falta ativar a API do Google Agenda no seu projeto. " : calErr;
  if (calErr === "api") {
    const a = el("a", null, "Ativar agora"); a.href = "https://console.developers.google.com/apis/api/calendar-json.googleapis.com/overview?project=" + String(window.CLIENT_ID).split("-")[0]; a.target = "_blank"; a.rel = "noopener";
    note.append(a);
  }
  root.textContent = ""; root.style.transform = ""; root.dataset.view = view; document.body.dataset.view = view;
  root.className = view + (full && view === "mes" ? " dia" : "");
  ({ mes: renderMonth, semana: renderWeek, agenda: renderAgenda, ano: renderYear })[view](root);
  if (keep && $("day")?.dataset.date === keep.date) $("day").scrollTop = keep.top;
  if (view === "agenda") placeAgenda(keepList); else root.scrollTop = was === view ? rootTop : 0;
  $("now").firstElementChild.textContent = String(at(today()).getDate());
  $("add").hidden = view === "ano";
  $("new").placeholder = "Adic. em " + short(sel) + ".";
  for (const b of $("drawer").querySelectorAll("[data-v]")) b.setAttribute("aria-current", b.dataset.v === view);
  $("wx-on").textContent = wx?.lat ? "Atualizar o clima" : "Mostrar o clima";
  calFor(sel);
}

// ---------- navegação ----------
// Dia escolhido ao abrir um mês: hoje, se for o mês atual; senão, o dia 1.
function monthDay(y, m) {
  const first = iso(new Date(y, m, 1, 12));
  return first.slice(0, 7) === today().slice(0, 7) ? today() : first;
}
function nextSel(n) {
  const d = at(sel);
  if (view === "semana" || (view === "mes" && full && !desktop())) return addDays(sel, 7 * n);
  if (view === "mes") return monthDay(d.getFullYear(), d.getMonth() + n);
  return monthDay(d.getFullYear() + n, d.getMonth());
}
// Recolhe o mês para a semana do dia escolhido (ou abre o mês de novo).
function setFull(v) {
  if (desktop()) return;
  full = v;
  $("view").classList.toggle("dia", v);
  if (!v && $("day")) $("day").scrollTop = 0;
  // na primeira vez que ela abre um dia, pede a localização para o clima
  if (v && !wx?.lat && !store.get("wxAsked")) { store.set("wxAsked", 1); enableWeather(); }
}

$("login").onclick = () => {
  if (!tokenOk() || token.cal) return refresh();
  refresh(login()).then(() => { if (tokenOk() && !token.cal) $("msg").textContent = "Para ver sua agenda, marque a caixa do Google Agenda na tela do Google."; });
};
$("now").onclick = () => { if (view !== "agenda") view = "mes"; full = false; sel = today(); jump = true; render(); };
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
function search() {
  const q = norm($("q").value.trim()), out = $("results");
  out.textContent = "";
  if (!q) return;
  // o que vem pela frente primeiro; depois o passado, do mais recente para trás
  const now = today();
  const found = Object.values(byDate()).flat().filter(x => norm(x.titulo + " " + (x.sub || "")).includes(q))
    .sort((a, b) => (a.data < now) - (b.data < now) || (a.data < now ? -1 : 1) * a.data.localeCompare(b.data) || startOf(a) - startOf(b));
  for (const x of found.slice(0, 100)) {
    const b = el("button", "hit " + colorOf(x)); b.type = "button";
    b.append(el("small", null, short(x.data) + " " + x.data.slice(0, 4) + (x.hora ? " · " + parseHora(x.hora).label : "")), el("b", null, x.titulo));
    b.onclick = () => { $("find").hidden = true; view = "mes"; sel = x.data; full = !desktop(); render(); };
    paint(b, x);
    out.append(b);
  }
  if (!found.length) out.append(el("p", "empty", "Nada encontrado"));
}
$("search").onclick = () => { $("find").hidden = false; $("q").value = ""; search(); $("q").focus(); };
$("q").oninput = search;
$("close").onclick = () => { $("find").hidden = true; };

// ---------- ficha de novo evento ----------
const CAT_NAMES = { est: "Estudo", tre: "Treino e lazer", ali: "Alimentação", cas: "Casa e preparo", com: "Compromissos" };
for (const [k, name] of Object.entries(CAT_NAMES)) {
  const label = el("label", "chip " + k), input = el("input");
  input.type = "radio"; input.name = "cat"; input.value = k;
  label.append(input, el("span", null, name)); $("ev-cats").append(label);
}
const clock = n => pad(Math.floor(n / 60) % 24) + ":" + pad(n % 60);
const minutes = t => +t.slice(0, 2) * 60 + +t.slice(3, 5);
let duration = 60, saving = false;
function formState() {
  const allDay = $("ev-allday").checked;
  $("ev-times").hidden = allDay;
  $("ev-taskline").hidden = !allDay;
  $("ev-next").hidden = !($("ev-start").value && $("ev-end").value && $("ev-end").value < $("ev-start").value);
}
function openForm(title) {
  const now = new Date(), start = sel === today() ? Math.min(now.getHours() + 1, 22) * 60 : 9 * 60;
  $("ev-form").reset();
  $("ev-title").value = title; $("ev-date").value = sel;
  $("ev-start").value = clock(start); $("ev-end").value = clock(start + 60); duration = 60;
  $("ev-cats").querySelector('[value="com"]').checked = true;
  $("ev-error").textContent = ""; $("ev-local").hidden = true;
  formState();
  $("new-ev").hidden = false; $("new-ev").scrollTop = 0;
  $("new").blur();
  if (!title) $("ev-title").focus();
}
const closeForm = () => { $("new-ev").hidden = true; $("ev-title").blur(); };
$("add").onsubmit = e => { e.preventDefault(); openForm($("new").value.trim()); };
$("ev-cancel").onclick = closeForm;
$("ev-allday").onchange = formState;
$("ev-start").oninput = () => { if ($("ev-start").value) $("ev-end").value = clock((minutes($("ev-start").value) + duration) % 1440); formState(); };
$("ev-end").oninput = () => {
  if ($("ev-start").value && $("ev-end").value) duration = (minutes($("ev-end").value) - minutes($("ev-start").value) + 1440) % 1440;
  formState();
};

function readForm() {
  const ev = {
    title: $("ev-title").value.trim(), date: $("ev-date").value, allDay: $("ev-allday").checked,
    start: $("ev-start").value, end: $("ev-end").value, notes: $("ev-notes").value.trim(),
    cat: $("ev-cats").querySelector(":checked").value
  };
  ev.task = ev.allDay && $("ev-task").checked;
  const missing = !ev.title ? "Escreva um título." : !ev.date ? "Escolha a data."
    : !ev.allDay && (!ev.start || !ev.end) ? "Escolha o começo e o fim, ou marque dia inteiro."
    : !ev.allDay && ev.start === ev.end ? "O fim precisa ser diferente do começo." : "";
  $("ev-error").textContent = missing;
  return missing ? null : ev;
}
// a agenda de cada categoria; sem uma com esse nome, vai para a principal
function calendarFor(cat) {
  const re = CAL_CATS.find(c => c[1] === cat)?.[0], own = x => x.accessRole === "owner" || x.accessRole === "writer";
  return (re && cals.find(x => !x.primary && own(x) && re.test(x.summaryOverride || x.summary || ""))) || cals.find(x => x.primary);
}
async function addToAgenda(ev, cal) {
  const zone = Intl.DateTimeFormat().resolvedOptions().timeZone;
  const when = (date, time) => ({ dateTime: date + "T" + time + ":00", timeZone: zone });
  const body = { summary: (ev.task ? "☐ " : "") + ev.title, extendedProperties: { private: { meuPlanejamento: "1" } } };
  if (ev.notes) body.description = ev.notes;
  if (ev.allDay) Object.assign(body, { start: { date: ev.date }, end: { date: addDays(ev.date, 1) }, transparency: "transparent" });
  else Object.assign(body, { start: when(ev.date, ev.start), end: when(ev.end < ev.start ? addDays(ev.date, 1) : ev.date, ev.end) });
  const made = await api(`${CAL}/calendars/${encodeURIComponent(cal.id)}/events`, "POST", body);
  await calQueue; // uma busca em andamento não pode apagar o que acabou de ser criado
  const items = fromEvent(made, cal);
  for (const y of new Set(items.map(i => i.data.slice(0, 4)))) {
    if (gcal[y]) gcal[y].push(...items.filter(i => i.data.startsWith(y)));
    else loadCalendar([+y]);
  }
  store.set("gcal", gcal);
}
async function addToSheet(ev) {
  const short = t => +t.slice(0, 2) + "h" + (t.slice(3) === "00" ? "" : t.slice(3));
  const item = {
    id: "x" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), semana: mondayOf(ev.date), data: ev.date, tipo: ev.allDay && !ev.task ? "evento" : "extra",
    cat: ev.cat, hora: ev.allDay ? "" : short(ev.start) + " às " + short(ev.end), titulo: ev.title, sub: ev.notes, ordem: String(Date.now())
  };
  await append(item);
  data.itens.push(item);
}
function saveEvent(appOnly) {
  const ev = readForm();
  if (!ev || saving) return;
  const cal = !appOnly && calendarFor(ev.cat);
  const auth = cal && !canWrite() ? login(true) : ensure(); // dentro do toque
  auth.catch(() => {});
  saving = true; $("ev-save").disabled = $("ev-local").disabled = true;
  queue = queue.then(async () => {
    try {
      await auth;
      if (!sheetId) await load();
      if (cal && token.write) await addToAgenda(ev, cal);
      else {
        await addToSheet(ev);
        if (cal) toast("Salvei só no app: falta a permissão para criar eventos na Agenda.");
      }
      store.set("data", data);
      closeForm(); $("new").value = "";
      sel = ev.date; jump = true; if (view === "ano") view = "mes";
    } catch (e) {
      $("ev-error").textContent = e.message || "Não consegui salvar.";
      $("ev-local").hidden = !cal;
    }
    saving = false; $("ev-save").disabled = $("ev-local").disabled = false;
    render();
  });
}
$("ev-form").onsubmit = e => { e.preventDefault(); saveEvent(false); };
$("ev-local").onclick = () => saveEvent(true);

// ---------- gestos ----------
// Arrastar para cima ou para baixo no mês abre o dia inteiro; no dia aberto, arrastar para baixo (no topo) volta.
// Para os lados, a tela acompanha o dedo: no calendário troca de mês/semana; na lista do dia troca de dia.
let touch = null, sliding = null, dirty = false;

function makeSlider(onPanel) {
  const calendar = view === "mes" && !onPanel;
  const node = calendar ? $("view").querySelector(".grid") : onPanel ? $("day") : $("view");
  const target = n => onPanel ? addDays(sel, n) : nextSel(n);
  if (calendar) {
    const items = byDate();
    for (const [n, side] of [[-1, "prev"], [1, "next"]]) { const g = monthGrid(target(n), items); g.classList.add("peek", side); node.append(g); }
    node.parentElement.style.height = node.offsetHeight + "px";
  }
  node.style.transition = "none";
  return { node, calendar, onPanel, target, width: node.offsetWidth };
}
function animate(node, x, done) {
  node.style.transition = "transform .22s ease-out";
  node.style.transform = x ? `translateX(${x}px)` : "";
  let timer = 0;
  const finish = () => { clearTimeout(timer); sliding = null; node.style.transition = ""; done(); if (dirty) render(); };
  sliding = { finish };
  timer = setTimeout(finish, 230);
}
// n: 1 avança, -1 volta, 0 fica onde está
function release(s, n) {
  if (!n) return animate(s.node, 0, () => { if (s.calendar) dirty = true; });
  const next = s.target(n);
  if (s.calendar) {
    const clip = s.node.parentElement, peek = s.node.querySelector(n < 0 ? ".prev" : ".next");
    clip.style.transition = "height .22s ease-out"; clip.style.height = peek.offsetHeight + "px";
    $("title").textContent = monthTitle(next);
    return animate(s.node, -n * s.width, () => { sel = next; render(); });
  }
  animate(s.node, -n * s.width, () => {
    sel = next; render();
    const fresh = s.onPanel ? $("day") : $("view");
    fresh.style.transition = "none"; fresh.style.transform = `translateX(${n * s.width}px)`; fresh.offsetWidth; // entra pelo outro lado
    animate(fresh, 0, () => {});
  });
}

$("view").addEventListener("touchstart", e => {
  if (touch?.slider) release(touch.slider, 0); // entrou um segundo dedo: desfaz o arrasto
  const panel = e.target.closest("#day");
  touch = view === "agenda" || e.touches.length > 1 || e.target.closest("#tabs") ? null
    : { x: e.touches[0].clientX, y: e.touches[0].clientY, panel: !!panel, top: panel ? panel.scrollTop : 0, axis: "", dx: 0, v: 0, t: e.timeStamp };
}, { passive: true });
$("view").addEventListener("touchmove", e => {
  if (!touch || e.touches.length > 1) return;
  const dx = e.touches[0].clientX - touch.x, dy = e.touches[0].clientY - touch.y;
  if (!touch.axis) {
    if (Math.hypot(dx, dy) < 10) return;
    touch.axis = Math.abs(dx) > Math.abs(dy) ? "x" : "y";
    if (touch.axis === "x") touch.slider = makeSlider(view === "mes" && touch.panel);
  }
  if (touch.axis !== "x") return;
  touch.v = (dx - touch.dx) / Math.max(1, e.timeStamp - touch.t);
  touch.dx = dx; touch.t = e.timeStamp;
  touch.slider.node.style.transform = `translateX(${dx}px)`;
}, { passive: true });
$("view").addEventListener("touchend", e => {
  const t = touch;
  touch = null;
  if (!t) return;
  const dx = e.changedTouches[0].clientX - t.x, dy = e.changedTouches[0].clientY - t.y;
  if (t.axis === "x") {
    const flick = Math.abs(t.v) > .35 && e.timeStamp - t.t < 90 && Math.sign(t.v) === Math.sign(dx) && Math.abs(dx) > 30;
    return release(t.slider, flick || Math.abs(dx) > t.slider.width / 4 ? (dx < 0 ? 1 : -1) : 0);
  }
  if (view === "mes" && Math.abs(dy) > 45 && Math.abs(dy) > Math.abs(dx)) {
    if (!full) setFull(true);
    else if (dy > 0 && (!t.panel || t.top <= 0)) setFull(false);
  }
  if (dirty) render();
}, { passive: true });
$("view").addEventListener("touchcancel", () => {
  const t = touch;
  touch = null;
  if (t?.slider) release(t.slider, 0); else if (dirty) render();
}, { passive: true });
// um toque novo durante a animação termina a anterior na hora
addEventListener("pointerdown", () => { while (sliding) sliding.finish(); }, true);

// ---------- botão voltar do celular ----------
// Um toque na tela arma a proteção: o "voltar" fecha o que está aberto, volta para hoje e só então avisa.
let toastTimer;
function toast(t) { $("toast").textContent = t; clearTimeout(toastTimer); toastTimer = setTimeout(() => $("toast").textContent = "", 2800); }
addEventListener("pointerdown", () => { if (!history.state?.guard) history.pushState({ guard: 1 }, ""); }, true);
function back() {
  if (!$("new-ev").hidden) closeForm();
  else if (!$("find").hidden) $("find").hidden = true;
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
