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
  itens: ["id", "semana", "data", "tipo", "cat", "hora", "titulo", "sub", "mesa", "alerta", "feito", "ordem", "apagado"],
  rotina: ["id", "nome", "cat", "dias", "hora", "itens", "pausada", "ordem", "apagado", "desde", "lembrete", "habito"],
  feitos: ["id", "data", "rotina", "marcados", "mostrar"]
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

let data = { semanas: [], dias: [], itens: [], rotina: [], feitos: [], ...store.get("data") };
let token = store.get("token");
let sheetId = store.get("sheetId");
const clients = {};
let waiting = null;
let view = "mes", sel = iso(new Date()), full = false; // full: mês recolhido, dia inteiro na tela
let wx = store.get("wx"); // clima: {lat, lon, at, days}

// ---------- login ----------
const tokenOk = () => token && token.exp > Date.now() + 60000;
let pending = null, autoOff = false; // pedido em andamento; autoOff: a janela foi fechada, não insistir
function login(write) {
  if (pending && (pending.write || !write)) return pending.promise;
  // precisa vir de um toque, senão o navegador bloqueia a janela
  const promise = new Promise((resolve, reject) => {
    if (!window.google?.accounts) return reject(new Error("Sem internet ou o Google ainda está carregando. Tente de novo."));
    const before = pending && waiting; // um pedido maior substitui o anterior, que termina junto
    waiting = { resolve: () => { before?.resolve(); resolve(); }, reject: e => { before?.reject(e); reject(e); } };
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
    // com a conta já indicada, o Google pula a escolha de conta
    const me = (store.get("cals") || []).find(c => c.primary)?.id;
    client.requestAccessToken({ prompt: "", ...(me && { login_hint: me }) });
  });
  const mine = pending = { promise, write };
  promise.then(() => { autoOff = false; }, () => { autoOff = true; }).finally(() => { if (pending === mine) pending = null; });
  return promise;
}
// A entrada vale uma hora: renova no primeiro toque depois de vencer, sem precisar achar o botão.
addEventListener("click", () => {
  // espera o toque fazer o que tinha que fazer (marcar, salvar), que já pede a entrada se precisar
  setTimeout(() => {
    if (autoOff || pending || tokenOk() || !sheetId || !window.CLIENT_ID || !window.google?.accounts || navigator.onLine === false) return;
    refresh(login());
  });
}, true);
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

async function ensureTabs() {
  const meta = await api(`${SHEETS}/${sheetId}?fields=sheets.properties.title`);
  const have = meta.sheets.map(x => x.properties.title), missing = Object.keys(TABS).filter(t => !have.includes(t));
  if (!missing.length) return false;
  await api(`${SHEETS}/${sheetId}:batchUpdate`, "POST", { requests: missing.map(title => ({ addSheet: { properties: { title } } })) });
  for (const t of missing) await api(`${SHEETS}/${sheetId}/values/${t}!A1?valueInputOption=RAW`, "PUT", { values: [TABS[t]] });
  return true;
}

async function load() {
  if (!sheetId) { sheetId = await findOrCreate(); store.set("sheetId", sheetId); }
  const ranges = Object.keys(TABS).map(t => "ranges=" + t).join("&");
  let res;
  try { res = await api(`${SHEETS}/${sheetId}/values:batchGet?${ranges}&valueRenderOption=FORMATTED_VALUE`); }
  catch (e) {
    if (e.status === 404) { sheetId = null; store.set("sheetId", null); return load(); }
    if (e.status === 400 && await ensureTabs()) return load();
    throw e;
  }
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
  const routines = routinesFor(date);
  if (routines.length) {
    const b = el("button", "link", "Rotina " + routines.filter(r => progress(r, date).all).length + "/" + routines.length + " ›"); b.type = "button";
    b.onclick = () => { view = "rotina"; full = false; sel = date; render(); };
    line.append(b);
  }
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

// ---------- aba Rotina: hábitos e listas do dia ----------
const itemsOf = r => String(r.itens || "").split("\n").map(x => x.trim()).filter(Boolean);
const feitoOf = (rid, date) => data.feitos.find(f => f.id === rid + "@" + date);
const marksOf = f => new Set(String(f?.marcados || "").split("\n").filter(Boolean));
const activeRoutines = () => data.rotina.filter(r => !yes(r.apagado)).sort((a, b) => (+a.ordem || 0) - (+b.ordem || 0));
function onDay(r, date) {
  const [kind, list = ""] = String(r.dias || "todos").split(":"), d = at(date);
  if (kind === "todos") return true;
  if (kind === "sem") return list.split(",").includes(String(d.getDay()));
  if (kind === "mes") return list.split(",").map(Number).includes(d.getDate());
  return false; // manual: só nos dias em que for colocada
}
function routinesFor(date) {
  return activeRoutines().filter(r => {
    const show = feitoOf(r.id, date)?.mostrar;
    return show === "1" || (show !== "0" && !yes(r.pausada) && onDay(r, date));
  });
}
// um hábito sem itens conta como um item só
function progress(r, date) {
  const items = itemsOf(r), marked = marksOf(feitoOf(r.id, date));
  const total = items.length || 1, done = items.length ? items.filter(i => marked.has(i)).length : Math.min(marked.size, 1);
  return { items, marked, total, done, all: done === total };
}
const DAY_LETTERS = ["dom", "seg", "ter", "qua", "qui", "sex", "sáb"];
function daysText(r) {
  const [kind, list = ""] = String(r.dias || "todos").split(":");
  const text = kind === "sem" ? list.split(",").map(n => DAY_LETTERS[+n]).join(", ") : kind === "mes" ? "dia " + list.split(",").join(" e ") : kind === "manual" ? "só quando eu escolher" : "todos os dias";
  return text + (yes(r.pausada) ? " · pausada" : "");
}

async function putRow(tab, row) {
  const ids = await api(`${SHEETS}/${sheetId}/values/${tab}!A:A`);
  const n = (ids.values || []).findIndex(r => r[0] === row.id) + 1;
  const values = [TABS[tab].map(k => row[k] ?? "")];
  if (n) await api(`${SHEETS}/${sheetId}/values/${tab}!A${n}?valueInputOption=RAW`, "PUT", { values });
  else await api(`${SHEETS}/${sheetId}/values/${tab}:append?valueInputOption=RAW`, "POST", { values });
}
function upsert(tab, row) {
  const i = data[tab].findIndex(x => x.id === row.id);
  if (i < 0) data[tab].push(row); else data[tab][i] = row;
}
// marca na tela na hora e grava em seguida
const latest = {};
function saveRow(tab, row) {
  upsert(tab, row); latest[tab + row.id] = row;
  store.set("data", data); render();
  run(async () => {
    await putRow(tab, row);
    if (latest[tab + row.id] === row) upsert(tab, row); // uma atualização no meio não desfaz a marca
  });
}
function setDay(r, date, patch) {
  saveRow("feitos", { id: r.id + "@" + date, data: date, rotina: r.id, marcados: "", mostrar: "", ...feitoOf(r.id, date), ...patch });
}
function mark(r, date, item) {
  const marked = marksOf(feitoOf(r.id, date));
  if (!marked.delete(item)) marked.add(item);
  setDay(r, date, { marcados: [...marked].join("\n") });
}

const opened = new Set(); // listas abertas na tela
function routineCard(r, date) {
  const p = progress(r, date), open = opened.has(r.id), card = el("div", "rcard " + colorOf(r) + (p.all ? " done" : ""));
  const head = el("div", "rhead"), main = el("button", "rmain"), more = el("button", "rmore", "⋯"), check = el("button", "rcheck", p.all ? "✓" : "");
  main.type = more.type = check.type = "button";
  const t = el("span", "tx"), sub = [p.items.length ? p.done + "/" + p.total : "", yes(r.lembrete) ? "lembrete" : "", r.hora].filter(Boolean).join(" · ");
  t.append(el("b", null, r.nome)); if (sub) t.append(el("small", null, sub));
  main.append(el("span", "ricon", yes(r.lembrete) ? "🔔" : [...r.nome][0].toUpperCase()), t);
  const flip = () => { opened.has(r.id) ? opened.delete(r.id) : opened.add(r.id); render(); };
  const all = () => setDay(r, date, { marcados: p.all ? "" : (p.items.length ? p.items : ["✓"]).join("\n") });
  main.onclick = p.items.length ? flip : all;
  main.setAttribute("aria-expanded", open);
  more.setAttribute("aria-label", "Opções de " + r.nome); more.onclick = flip;
  check.setAttribute("aria-label", (p.all ? "Desmarcar " : "Marcar tudo em ") + r.nome); check.setAttribute("aria-pressed", p.all); check.onclick = all;
  head.append(main, more, check); card.append(head);
  if (!open) return card;
  for (const item of p.items) {
    const on = p.marked.has(item), b = el("button", "sub-item" + (on ? " on" : "")); b.type = "button"; b.setAttribute("aria-pressed", on);
    b.append(el("i", null, on ? "✓" : ""), el("span", null, item)); b.onclick = () => mark(r, date, item);
    card.append(b);
  }
  const foot = el("div", "rfoot"), edit = el("button", "link", "Editar"), hide = el("button", "link", "Tirar deste dia");
  edit.type = hide.type = "button";
  edit.onclick = () => openRoutine(r);
  hide.onclick = () => setDay(r, date, { mostrar: "0" });
  foot.append(edit, hide); card.append(foot);
  return card;
}
function renderRoutine(root) {
  const date = sel, list = routinesFor(date);
  $("title").textContent = date === today() ? "Hoje" : cap(DAY_LETTERS[at(date).getDay()]) + ", " + short(date);
  const strip = el("div", "rdays");
  for (let i = -3; i <= 3; i++) {
    const d = addDays(date, i), b = el("button", (i === 0 ? "sel" : "") + (d === today() ? " today" : "")); b.type = "button"; b.dataset.date = d;
    b.append(el("small", null, cap(DAY_LETTERS[at(d).getDay()])), el("b", null, String(at(d).getDate())));
    b.onclick = () => { sel = d; render(); };
    strip.append(b);
  }
  const link = el("button", "statlink", "📊 Ver estatísticas ›"); link.type = "button";
  link.onclick = () => { view = "estat"; render(); };
  root.append(strip, link);
  const habits = list.filter(r => yes(r.habito)), rest = list.filter(r => !yes(r.habito));
  for (const [head, group] of [["Hábitos", habits], ["Rotina", rest]]) {
    if (group.length && habits.length) root.append(el("h4", null, head));
    for (const r of group) root.append(routineCard(r, date));
  }
  if (!list.length) root.append(el("p", "empty", activeRoutines().length ? "Nada na rotina deste dia" : "Sua rotina ainda está vazia. Toque em + para criar."));
  const others = activeRoutines().filter(r => !list.includes(r));
  if (!others.length) return;
  root.append(el("h4", null, "Colocar neste dia"));
  for (const r of others) {
    const row = el("div", "other " + colorOf(r)), add = el("button", "oadd"), edit = el("button", "link", "Editar");
    add.type = edit.type = "button";
    const t = el("span", "tx"); t.append(el("b", null, r.nome), el("small", null, daysText(r)));
    add.append(el("span", "ricon", "+"), t); add.setAttribute("aria-label", "Colocar " + r.nome + " neste dia");
    add.onclick = () => { opened.add(r.id); setDay(r, date, { mostrar: "1" }); };
    edit.onclick = () => openRoutine(r);
    row.append(add, edit); root.append(row);
  }
}

// ---------- aba Estatísticas: o que foi cumprido por semana, mês e ano ----------
let period = store.get("period") || "mes";
const statsOff = new Set(store.get("statsOff") || []); // listas que foram tiradas das contas
// as estatísticas são só dos hábitos; listas e remédios ficam de fora
const counted = () => activeRoutines().filter(r => yes(r.habito));

function statsData(list, now) {
  const feitos = new Map(data.feitos.map(f => [f.id, f]));
  // um dia só conta como falta a partir de quando o item existe (desde); o que foi marcado conta sempre
  const state = (r, date) => {
    const f = feitos.get(r.id + "@" + date), items = itemsOf(r), marked = marksOf(f);
    const total = items.length || 1, done = items.length ? items.filter(i => marked.has(i)).length : Math.min(marked.size, 1);
    let k;
    if (f?.mostrar === "0") k = "off";
    else if (done) k = done === total ? "full" : "part";
    else {
      const planned = f?.mostrar === "1" || (!yes(r.pausada) && onDay(r, date) && date >= (r.desde || now));
      k = !planned || date > now ? "off" : date === now ? "wait" : "miss";
    }
    return { k, items, marked, value: done / total };
  };
  const day = date => {
    const t = { due: 0, score: 0, full: 0, wait: 0 };
    for (const r of list) {
      const s = state(r, date);
      if (s.k === "wait") t.wait++;
      if (s.k === "full") t.full++;
      if (s.k === "full" || s.k === "part" || s.k === "miss") { t.due++; t.score += s.value; }
    }
    return t;
  };
  // sequência: dias seguidos com pelo menos uma coisa completa (dia sem nada previsto não quebra)
  const ids = new Set(list.map(r => r.id));
  let first = now;
  for (const f of data.feitos) if (ids.has(f.rotina) && f.data < first) first = f.data;
  for (const r of list) if (r.desde && r.desde < first) first = r.desde;
  let run = 0, best = 0;
  for (let d = first; d <= now; d = addDays(d, 1)) {
    const t = day(d);
    if (t.full) best = Math.max(best, ++run);
    else if (d !== now && (t.due || t.wait)) run = 0;
  }
  return { state, day, run, best };
}

function periodDates() {
  const d = at(sel), y = d.getFullYear(), m = d.getMonth();
  const from = period === "sem" ? addDays(sel, -d.getDay()) : iso(new Date(y, period === "mes" ? m : 0, 1, 12));
  const to = period === "sem" ? addDays(from, 6) : iso(new Date(y, period === "mes" ? m + 1 : 12, 0, 12));
  const out = [];
  for (let x = from; x <= to; x = addDays(x, 1)) out.push(x);
  return out;
}
function periodName(dates) {
  const a = dates[0], z = dates[dates.length - 1];
  if (period === "ano") return a.slice(0, 4);
  if (period === "mes") return cap(MONTHS[+a.slice(5, 7) - 1]) + " " + a.slice(0, 4);
  return +a.slice(8) + " " + SHORT[+a.slice(5, 7) - 1] + " a " + +z.slice(8) + " " + SHORT[+z.slice(5, 7) - 1] + " " + z.slice(0, 4);
}
const level = t => !t.due ? (t.wait ? "wait" : "none") : !t.score ? "l0" : t.score >= t.due ? "l3" : t.score / t.due >= .5 ? "l2" : "l1";

function weekGrid(list, dates, s) {
  const g = el("div", "wgrid");
  g.append(el("span"));
  for (const d of dates) { const h = el("span", "h", DAY_LETTERS[at(d).getDay()][0].toUpperCase()); h.append(el("br"), String(at(d).getDate())); g.append(h); }
  const names = { full: "feito", part: "em parte", miss: "não feito", wait: "a fazer", off: "sem nada" };
  for (const r of list) {
    g.append(el("span", "n", r.nome));
    for (const d of dates) {
      const x = s.state(r, d), dot = el("span", "dot " + x.k, x.k === "full" ? "✓" : "");
      if (x.k === "part") dot.style.setProperty("--v", Math.round(100 * x.value));
      dot.setAttribute("aria-label", r.nome + " " + short(d) + ": " + names[x.k]);
      g.append(dot);
    }
  }
  return g;
}
function monthHeat(dates, s) {
  const g = el("div", "mgrid");
  for (const l of "DSTQQSS") g.append(el("small", null, l));
  for (let i = 0; i < at(dates[0]).getDay(); i++) g.append(el("span"));
  for (const d of dates) g.append(el("i", level(s.day(d)), String(at(d).getDate())));
  return g;
}
function yearHeat(dates, s) {
  const g = el("div", "ygrid");
  for (let m = 0; m < 12; m++) {
    const box = el("div"), grid = el("div", "sq");
    const mine = dates.filter(d => +d.slice(5, 7) === m + 1);
    box.append(el("h5", null, SHORT[m]), grid);
    for (let i = 0; i < at(mine[0]).getDay(); i++) grid.append(el("span"));
    for (const d of mine) grid.append(el("i", level(s.day(d))));
    g.append(box);
  }
  return g;
}

function renderStats(root) {
  const now = today(), all = counted(), list = all.filter(r => !statsOff.has(r.id)), dates = periodDates(), s = statsData(list, now);
  $("title").textContent = "Estatísticas";

  const seg = el("div", "seg");
  for (const [k, text] of [["sem", "Semana"], ["mes", "Mês"], ["ano", "Ano"]]) {
    const b = el("button", null, text); b.type = "button"; b.setAttribute("aria-pressed", period === k);
    b.onclick = () => { period = k; store.set("period", k); render(); };
    seg.append(b);
  }
  const nav = el("div", "pnav");
  for (const [n, text, name] of [[-1, "‹", "Período anterior"], [1, "›", "Próximo período"]]) {
    const b = el("button", null, text); b.type = "button"; b.setAttribute("aria-label", name);
    b.onclick = () => { sel = nextSel(n); render(); };
    nav.append(b);
  }
  nav.firstChild.after(el("b", null, periodName(dates)));
  const pick = el("div", "pick");
  for (const r of all) {
    const b = el("button", colorOf(r), r.nome); b.type = "button"; b.setAttribute("aria-pressed", !statsOff.has(r.id));
    b.onclick = () => { statsOff.delete(r.id) || statsOff.add(r.id); store.set("statsOff", [...statsOff]); render(); };
    pick.append(b);
  }
  root.append(seg, nav, pick);
  if (!list.length) { root.append(el("p", "empty", all.length ? "Escolha pelo menos um hábito acima" : "Crie um hábito na Rotina, no botão +, para ver as estatísticas")); return; }

  // cartão para o print
  let score = 0, due = 0, full = 0, perfect = 0;
  const week = Array.from({ length: 7 }, () => ({ score: 0, due: 0 })), missed = new Map();
  const rows = list.map(r => ({ r, full: 0, due: 0, score: 0 }));
  for (const d of dates) {
    if (d > now) break;
    const t = s.day(d);
    score += t.score; due += t.due; full += t.full;
    if (t.due && !t.wait && t.full === t.due) perfect++;
    const w = week[at(d).getDay()]; w.score += t.score; w.due += t.due;
    for (const row of rows) {
      const x = s.state(row.r, d);
      if (x.k !== "full" && x.k !== "part" && x.k !== "miss") continue;
      row.due++; row.score += x.value; if (x.k === "full") row.full++;
      if (d < now && x.k !== "full") for (const item of x.items.length ? x.items.filter(i => !x.marked.has(i)) : [row.r.nome]) missed.set(item, (missed.get(item) || 0) + 1);
    }
  }
  const pct = due ? Math.round(100 * score / due) : 0;
  const shown = rows.filter(x => dates.some(d => s.state(x.r, d).k !== "off")); // só entra no cartão o que teve algo no período
  const phrase = !due ? "Começando agora ✨" : pct >= 90 ? "Mandando muito bem 🏆" : pct >= 70 ? "Ótimo ritmo 🚀" : pct >= 40 ? "Seguindo firme 💪" : "Um dia de cada vez 🌱";

  const card = el("section", "card");
  card.append(el("small", "when", periodName(dates)), el("h2", null, "Meus hábitos"), el("p", "phrase", phrase));
  const hero = el("div", "hero"), ring = el("div", "ring"), inner = el("span", null, due ? pct + "%" : "–"), nums = el("div", "nums");
  ring.style.setProperty("--v", pct); inner.append(el("small", null, "cumprido")); ring.append(inner);
  for (const [name, value] of [["🔥 Sequência", s.run + (s.run === 1 ? " dia" : " dias")], ["🏅 Recorde", s.best + (s.best === 1 ? " dia" : " dias")], ["✅ Concluídos", String(full)], ["⭐ Dias perfeitos", String(perfect)]]) {
    const line = el("div", null, name); line.append(el("b", null, value)); nums.append(line);
  }
  hero.append(ring, nums);
  card.append(hero, period === "sem" ? weekGrid(shown.map(x => x.r), dates, s) : period === "mes" ? monthHeat(dates, s) : yearHeat(dates, s));
  if (period !== "sem") {
    const box = el("div", "rrows");
    for (const x of shown) {
      const row = el("div", "rrow " + colorOf(x.r)), track = el("div", "track"), bar = el("i");
      bar.style.width = (x.due ? Math.round(100 * x.score / x.due) : 0) + "%"; track.append(bar);
      row.append(el("span", null, x.r.nome), el("b", null, x.due ? x.full + " de " + x.due + (x.due === 1 ? " dia" : " dias") : "a fazer"), track);
      box.append(row);
    }
    card.append(box);
  }
  root.append(card);

  // só para você: fica fora do print
  const notes = [];
  const best = week.map((w, i) => ({ i, v: w.due ? w.score / w.due : -1 })).filter(w => w.v >= 0);
  if (best.length > 1 && best.some(w => w.v > 0)) {
    const top = best.reduce((a, b) => b.v > a.v ? b : a);
    notes.push(["Seu melhor dia", WEEKDAYS[top.i].toLowerCase() + " (" + Math.round(100 * top.v) + "%)"]);
  }
  const worst = [...missed].sort((a, b) => b[1] - a[1]).slice(0, 3);
  if (worst.length) notes.push(["O que mais fica para trás", worst.map(([name, n]) => name + " (" + n + "x)").join(", ")]);
  for (const [head, text] of notes) { const box = el("div", "insight"); box.append(el("small", null, head), el("div", null, text)); root.append(box); }
}

// modo print: só o cartão na tela
function openShot() {
  const card = $("view").querySelector(".card");
  if (!card) return;
  const box = $("shot-view");
  box.textContent = ""; box.append(card.cloneNode(true)); box.hidden = false;
  const fit = Math.min(1, (box.clientHeight - 24) / box.firstChild.offsetHeight);
  box.firstChild.style.transform = fit < 1 ? `scale(${fit})` : "";
  toast("Tire o print. Toque na tela para fechar.");
}
$("shot").onclick = openShot;
const closeShot = () => { $("shot-view").hidden = true; $("shot-view").textContent = ""; $("toast").textContent = ""; };
$("shot-view").onclick = closeShot;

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
  ({ mes: renderMonth, semana: renderWeek, agenda: renderAgenda, rotina: renderRoutine, estat: renderStats, ano: renderYear })[view](root);
  if (keep && $("day")?.dataset.date === keep.date) $("day").scrollTop = keep.top;
  if (view === "agenda") placeAgenda(keepList); else root.scrollTop = was === view ? rootTop : 0;
  $("now").firstElementChild.textContent = String(at(today()).getDate());
  $("add").hidden = view === "ano" || view === "estat";
  $("shot").hidden = view !== "estat";
  $("tocal").hidden = view === "mes";
  $("add").classList.toggle("side", view !== "mes");
  $("new").placeholder = view === "rotina" ? "Novo hábito" : view === "mes" ? "Adic. em " + short(sel) + "." : "Novo evento";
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
  if (view === "rotina" || (view === "estat" && period === "sem")) return addDays(sel, view === "rotina" ? n : 7 * n);
  if (view === "estat" && period === "mes") return monthDay(d.getFullYear(), d.getMonth() + n);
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
$("now").onclick = () => { if (!["agenda", "rotina", "estat"].includes(view)) view = "mes"; full = false; sel = today(); jump = true; render(); };
$("title").onclick = () => { if (view === "estat") return; view = "ano"; full = false; render(); };

$("tocal").onclick = () => { view = "mes"; full = false; render(); };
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
$("add").onsubmit = e => { e.preventDefault(); view === "rotina" ? openRoutine(null, $("new").value.trim()) : openForm($("new").value.trim()); };

// ---------- ficha de hábito ou lista ----------
const WHEN = { todos: "Todos os dias", sem: "Dias da semana", mes: "Dias do mês", manual: "Só quando eu escolher" };
function chip(box, type, name, value, text, cls) {
  const label = el("label", "chip " + (cls || "plain")), input = el("input");
  input.type = type; input.name = name; input.value = value;
  label.append(input, el("span", null, text)); $(box).append(label);
}
for (const [k, text] of Object.entries(WHEN)) chip("rot-when", "radio", "when", k, text);
DAY_LETTERS.forEach((text, n) => chip("rot-week", "checkbox", "wd", n, cap(text)));
for (const [k, text] of Object.entries(CAT_NAMES)) chip("rot-cats", "radio", "rcat", k, text, k);
let editing = null;
function whenState() {
  const kind = $("rot-when").querySelector(":checked").value;
  $("rot-week").hidden = kind !== "sem"; $("rot-month").hidden = kind !== "mes";
}
$("rot-when").onchange = whenState;
// item novo com lista não é hábito, a não ser que ela ligue a chave
let habitTouched = false;
$("rot-habit").onchange = () => { habitTouched = true; };
$("rot-items").oninput = () => { if (!habitTouched) $("rot-habit").checked = !$("rot-items").value.trim(); };
function openRoutine(r, name) {
  editing = r;
  $("rot-form").reset();
  const [kind, list = ""] = String(r?.dias || "todos").split(":");
  $("rot-head").textContent = r ? "Editar" : "Novo hábito ou lista";
  $("rot-name").value = r ? r.nome : name || "";
  $("rot-items").value = r ? itemsOf(r).join("\n") : "";
  $("rot-when").querySelector(`[value="${kind in WHEN ? kind : "todos"}"]`).checked = true;
  if (kind === "sem") for (const n of list.split(",")) { const c = $("rot-week").querySelector(`[value="${n}"]`); if (c) c.checked = true; }
  $("rot-month").value = kind === "mes" ? list : "";
  $("rot-time").value = r?.hora || "";
  $("rot-cats").querySelector(`[value="${r ? colorOf(r) : "com"}"]`).checked = true;
  $("rot-pause").checked = yes(r?.pausada);
  $("rot-habit").checked = r ? yes(r.habito) : true;
  habitTouched = !!r;
  $("rot-del").hidden = !r; $("rot-del").textContent = "Apagar"; delete $("rot-del").dataset.sure;
  $("rot-error").textContent = "";
  whenState();
  $("rot").hidden = false; $("rot").scrollTop = 0; $("new").blur();
  if (!r && !name) $("rot-name").focus();
}
const closeRoutine = () => { $("rot").hidden = true; $("rot-name").blur(); $("rot-items").blur(); };
$("rot-cancel").onclick = closeRoutine;
$("rot-form").onsubmit = e => {
  e.preventDefault();
  const nome = $("rot-name").value.trim(), kind = $("rot-when").querySelector(":checked").value;
  const week = [...$("rot-week").querySelectorAll(":checked")].map(c => c.value);
  const month = [...new Set(($("rot-month").value.match(/\d+/g) || []).map(Number).filter(n => n >= 1 && n <= 31))];
  const missing = !nome ? "Escreva um nome." : kind === "sem" && !week.length ? "Escolha os dias da semana." : kind === "mes" && !month.length ? "Escreva os dias do mês, como 1, 15." : "";
  $("rot-error").textContent = missing;
  if (missing) return;
  const items = [...new Set($("rot-items").value.split("\n").map(x => x.trim()).filter(Boolean))];
  saveRow("rotina", {
    id: editing?.id || "r" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5), nome,
    cat: $("rot-cats").querySelector(":checked").value,
    dias: kind === "sem" ? "sem:" + week.join(",") : kind === "mes" ? "mes:" + month.join(",") : kind,
    hora: $("rot-time").value.trim(), itens: items.join("\n"), pausada: $("rot-pause").checked ? "1" : "",
    ordem: editing?.ordem || String(Date.now()), apagado: "",
    // ao tirar a pausa, as faltas voltam a contar só de hoje em diante
    desde: editing && !(yes(editing.pausada) && !$("rot-pause").checked) && editing.desde || today(),
    lembrete: editing?.lembrete || "", habito: $("rot-habit").checked ? "1" : ""
  });
  $("new").value = "";
  closeRoutine();
};
$("rot-del").onclick = () => {
  const b = $("rot-del");
  if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = "Apagar mesmo?"; return; }
  saveRow("rotina", { ...editing, apagado: "1" });
  closeRoutine();
};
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
  touch = view === "agenda" || e.target.closest(".pick, .seg, .pnav") || e.touches.length > 1 || e.target.closest("#tabs") ? null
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
  if (!$("shot-view").hidden) closeShot();
  else if (!$("rot").hidden) closeRoutine();
  else if (!$("new-ev").hidden) closeForm();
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
