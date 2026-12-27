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
let view = "mes", sel = iso(new Date());
const drafts = {};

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
const MONTHS = ["Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho", "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"];
const WEEKDAYS = ["Domingo", "Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado"];
const pad = n => String(n).padStart(2, "0");
const at = s => new Date(s + "T12:00:00");
const addDays = (s, n) => { const d = at(s); d.setDate(d.getDate() + n); return iso(d); };
const mondayOf = s => addDays(s, -((at(s).getDay() + 6) % 7));
const br = s => s.slice(8) + "/" + s.slice(5, 7);
const today = () => iso(new Date());

// ---------- tela ----------
function mins(h) { const m = String(h).match(/^(\d+)h(\d*)\s*às\s*(\d+)h(\d*)/); return m ? (+m[3] * 60 + +(m[4] || 0)) - (+m[1] * 60 + +(m[2] || 0)) : 0; }
const fmt = n => Math.floor(n / 60) + "h" + (n % 60 ? pad(n % 60) : "");
const isDesk = c => c.cat === "est" && c.mesa !== "0";
const deskMins = list => list.filter(c => c.tipo === "card" && isDesk(c)).reduce((t, c) => t + mins(c.hora), 0);
const infoOf = date => data.dias.find(d => d.data === date) || {};
function byDate() {
  const m = {};
  for (const x of data.itens) if (!yes(x.apagado)) (m[x.data] ||= []).push(x);
  for (const k in m) m[k].sort((a, b) => (+a.ordem || 0) - (+b.ordem || 0));
  return m;
}
// O que aparece escrito no quadradinho do dia: compromissos e itens do checklist, não a rotina.
function highlights(date, list) {
  const main = list.filter(x => x.tipo === "card" && x.cat === "com").map(x => ({ t: x.titulo, c: "com", done: yes(x.feito) }));
  const tag = infoOf(date).tag;
  if (!main.length && tag) main.push({ t: tag, c: "com" });
  const rest = list.filter(x => x.tipo !== "card").sort((a, b) => yes(b.alerta) - yes(a.alerta))
    .map(x => ({ t: x.titulo, c: yes(x.alerta) ? "com" : "own", done: yes(x.feito) }));
  return main.concat(rest);
}

function check(cls, item, content) {
  const on = yes(item.feito);
  const b = el("button", cls + (on ? " on" : "")); b.type = "button"; b.setAttribute("aria-pressed", on);
  b.append(el("span", "box", on ? "✓" : ""), content); b.onclick = () => toggle(item); return b;
}

function dayCard(date, list, cls) {
  const info = infoOf(date), moon = moonOf(date), name = WEEKDAYS[at(date).getDay()];
  const col = el("section", "day" + cls), head = el("div", "dh"), body = el("div", "body");
  head.append(el("b", null, name + " " + br(date)), el("small", null, [moon && moon.icon + " " + moon.name, info.tag].filter(Boolean).join(" · ")));
  col.append(head, body);
  if (deskMins(list)) body.append(el("div", "mesa est", "Mesa: " + fmt(deskMins(list))));
  for (const c of list.filter(x => x.tipo === "card")) {
    const t = el("span", "tx"); t.append(el("em", null, c.hora), el("b", null, c.titulo)); if (c.sub) t.append(el("small", null, c.sub));
    body.append(check("item " + (CATS.includes(c.cat) ? c.cat : "cas"), c, t));
  }
  body.append(el("h3", null, "CHECKLIST"));
  for (const c of list.filter(x => x.tipo !== "card")) {
    const b = check("chk" + (yes(c.alerta) ? " al" : ""), c, el("span", "tx", c.titulo));
    if (c.tipo !== "extra") { body.append(b); continue; }
    const row = el("div", "row"), del = el("button", "del", "✕");
    del.type = "button"; del.setAttribute("aria-label", "Apagar item");
    del.onclick = () => {
      if (!del.dataset.sure) { del.dataset.sure = 1; del.textContent = "Apagar?"; return; }
      run(async () => { await setCell(c.id, COL_APAGADO, "1"); const n = data.itens.find(x => x.id === c.id); if (n) n.apagado = "1"; });
    };
    row.append(b, del); body.append(row);
  }
  const f = el("form"), inp = el("input"), add = el("button", null, "+");
  inp.placeholder = "Novo item"; inp.setAttribute("aria-label", "Novo item em " + br(date)); inp.dataset.day = date; inp.maxLength = 300;
  inp.value = drafts[date] || ""; inp.oninput = () => drafts[date] = inp.value;
  add.setAttribute("aria-label", "Adicionar");
  f.append(inp, add);
  f.onsubmit = e => {
    e.preventDefault();
    const titulo = inp.value.trim(); if (!titulo) return;
    const item = { id: "x" + Date.now().toString(36), semana: mondayOf(date), data: date, tipo: "extra", titulo, ordem: String(Date.now()) };
    run(async () => {
      await api(`${SHEETS}/${sheetId}/values/itens:append?valueInputOption=RAW`, "POST", { values: [TABS.itens.map(k => item[k] ?? "")] });
      data.itens.push(item); drafts[date] = "";
    });
  };
  body.append(f);
  return col;
}

function renderMonth(root) {
  const y = at(sel).getFullYear(), m = at(sel).getMonth(), items = byDate(), now = today();
  $("title").textContent = MONTHS[m] + " " + y;
  const grid = el("div", "grid");
  for (const w of "DSTQQSS") grid.append(el("div", "wd", w));
  const off = new Date(y, m, 1, 12).getDay(), start = addDays(`${y}-${pad(m + 1)}-01`, -off);
  const cells = Math.ceil((off + new Date(y, m + 1, 0).getDate()) / 7) * 7;
  for (let i = 0; i < cells; i++) {
    const day = addDays(start, i), list = items[day] || [], moon = moonOf(day), h = highlights(day, list);
    const cell = el("button", "cell" + (at(day).getMonth() !== m ? " out" : "") + (day === now ? " today" : "") + (day === sel ? " sel" : ""));
    cell.type = "button"; cell.dataset.date = day;
    cell.setAttribute("aria-label", [br(day), moon?.name, ...h.map(x => x.t)].filter(Boolean).join(", "));
    const num = el("span", "num"); num.append(el("b", null, String(+day.slice(8))));
    if (moon) num.append(el("i", null, moon.icon));
    cell.append(num);
    for (const x of h.slice(0, 3)) cell.append(el("span", "chip " + x.c + (x.done ? " done" : ""), x.t));
    if (h.length > 3) cell.append(el("span", "more", "+" + (h.length - 3)));
    if (deskMins(list)) cell.append(el("span", "mh", fmt(deskMins(list))));
    cell.onclick = () => { sel = day; render(); };
    grid.append(cell);
  }
  root.append(grid, dayCard(sel, items[sel] || [], ""));
}

function renderWeek(root) {
  const mon = mondayOf(sel), dates = [0, 1, 2, 3, 4, 5, 6].map(i => addDays(mon, i)), items = byDate(), now = today();
  $("title").textContent = br(mon) + " a " + br(dates[6]);
  const moons = el("div", "sub", dates.filter(moonOf).map(d => `${moonOf(d).icon} ${moonOf(d).name}: ${WEEKDAYS[at(d).getDay()].toLowerCase()} ${br(d)}`).join(" · "));
  const all = dates.flatMap(d => items[d] || []);
  const total = deskMins(all), done = deskMins(all.filter(c => yes(c.feito)));
  const hours = el("div", "sub", "Horas de mesa: " + fmt(done) + " feitas de " + fmt(total));
  hours.id = "hours";
  const prog = el("div", "prog"), bar = el("i"); bar.style.width = (total ? 100 * done / total : 0) + "%"; prog.append(bar);
  const tabs = el("div"), week = el("div"); tabs.id = "tabs"; week.id = "week";
  for (const d of dates) {
    const cls = (d === sel ? " sel" : "") + (d === now ? " today" : "");
    const tab = el("button", cls); tab.type = "button";
    tab.append(el("div", null, WEEKDAYS[at(d).getDay()].slice(0, 3)), el("div", null, d.slice(8)));
    tab.onclick = () => { sel = d; render(); };
    tabs.append(tab);
    week.append(dayCard(d, items[d] || [], cls));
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
    for (const w of "DSTQQSS") g.append(el("span", "wd", w));
    for (let i = new Date(y, m, 1, 12).getDay(); i > 0; i--) g.append(el("span"));
    for (let k = 1, n = new Date(y, m + 1, 0).getDate(); k <= n; k++) {
      const day = `${y}-${pad(m + 1)}-${pad(k)}`;
      g.append(el("span", (day === now ? "today " : "") + (highlights(day, items[day] || []).length ? "has" : ""), String(k)));
    }
    b.append(el("strong", null, MONTHS[m]), g);
    b.onclick = () => { view = "mes"; sel = monthDay(y, m); render(); scrollTo(0, 0); };
    root.append(b);
  }
}

function render() {
  $("login").hidden = !window.CLIENT_ID || tokenOk();
  $("login").textContent = data.itens.length ? "Entrar para atualizar" : "Entrar com o Google";
  const focusDay = document.activeElement?.dataset?.day;
  const root = $("view"); root.textContent = ""; root.className = view;
  for (const b of $("views").children) b.setAttribute("aria-pressed", b.dataset.v === view);
  ({ mes: renderMonth, semana: renderWeek, ano: renderYear })[view](root);
  if (focusDay) root.querySelector(`input[data-day="${focusDay}"]`)?.focus();
}

// ---------- navegação ----------
// Dia escolhido ao abrir um mês: hoje, se for o mês atual; senão, o dia 1.
function monthDay(y, m) {
  const first = iso(new Date(y, m, 1, 12));
  return first.slice(0, 7) === today().slice(0, 7) ? today() : first;
}
function step(n) {
  const d = at(sel);
  if (view === "semana") sel = addDays(sel, 7 * n);
  else if (view === "mes") sel = monthDay(d.getFullYear(), d.getMonth() + n);
  else sel = monthDay(d.getFullYear() + n, d.getMonth());
  render();
}
$("login").onclick = refresh;
$("reload").onclick = refresh;
$("prev").onclick = () => step(-1);
$("next").onclick = () => step(1);
$("now").onclick = () => { sel = today(); render(); };
$("title").onclick = () => { view = "ano"; render(); };
for (const b of $("views").children) b.onclick = () => { view = b.dataset.v; render(); };

// deslizar o dedo para os lados troca de mês, semana ou ano
let touch = null;
$("view").addEventListener("touchstart", e => { touch = e.target.closest("input, #tabs") || e.touches.length > 1 ? null : e.touches[0]; }, { passive: true });
$("view").addEventListener("touchend", e => {
  if (!touch) return;
  const dx = e.changedTouches[0].clientX - touch.clientX, dy = e.changedTouches[0].clientY - touch.clientY;
  touch = null;
  if (Math.abs(dx) > 70 && Math.abs(dx) > 2 * Math.abs(dy)) step(dx < 0 ? 1 : -1);
}, { passive: true });

// ---------- botão voltar do celular ----------
// Um toque na tela arma a proteção: o primeiro "voltar" volta para hoje (ou avisa) em vez de sair.
let toastTimer;
function toast(t) { $("toast").textContent = t; clearTimeout(toastTimer); toastTimer = setTimeout(() => $("toast").textContent = "", 2500); }
addEventListener("pointerdown", () => { if (!history.state?.guard) history.pushState({ guard: 1 }, ""); }, true);
addEventListener("popstate", e => {
  if (e.state?.guard) return;
  if (view !== "mes" || sel !== today()) { view = "mes"; sel = today(); render(); history.pushState({ guard: 1 }, ""); }
  else toast("Toque em voltar de novo para sair");
});

addEventListener("visibilitychange", () => { if (document.visibilityState !== "visible") return; if (tokenOk()) refresh(); else render(); });
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
render();
if (tokenOk() && window.CLIENT_ID) refresh();
