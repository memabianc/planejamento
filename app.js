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
let cur = null, sel = null, client = null, waiting = null;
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
  queue = queue.then(async () => {
    try { await auth; $("msg").textContent = ""; await action(); store.set("data", data); }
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

// ---------- tela ----------
function mins(h) { const m = String(h).match(/^(\d+)h(\d*)\s*às\s*(\d+)h(\d*)/); return m ? (+m[3] * 60 + +(m[4] || 0)) - (+m[1] * 60 + +(m[2] || 0)) : 0; }
const fmt = n => Math.floor(n / 60) + "h" + (n % 60 ? String(n % 60).padStart(2, "0") : "");
const weeks = () => [...data.semanas].sort((a, b) => a.id.localeCompare(b.id));
const currentWeek = () => { const w = weeks(), t = iso(new Date()); return (w.find(x => x.fim >= t) || w[w.length - 1])?.id; };
const homeDay = days => { const t = iso(new Date()); return days.some(d => d.data === t) ? t : days[0]?.data; };
const daysOf = id => data.dias.filter(d => d.semana === id).sort((a, b) => a.data.localeCompare(b.data));

function check(cls, item, content) {
  const on = yes(item.feito);
  const b = el("button", cls + (on ? " on" : "")); b.type = "button"; b.setAttribute("aria-pressed", on);
  b.append(el("span", "box", on ? "✓" : ""), content); b.onclick = () => toggle(item); return b;
}

function render() {
  const configured = !!window.CLIENT_ID;
  const w = weeks();
  if (!w.some(x => x.id === cur)) { cur = currentWeek(); sel = null; }
  const i = w.findIndex(x => x.id === cur), week = w[i];
  $("login").hidden = !configured || tokenOk();
  $("login").textContent = week ? "Entrar para atualizar" : "Entrar com o Google";
  $("nav").hidden = !week; $("main").hidden = !week;
  $("help").hidden = !!week;
  $("help").textContent = !configured ? "Falta o último passo da configuração: o ID do cliente do Google."
    : tokenOk() ? "Tudo conectado. A planilha “" + FILE + "” está no seu Drive, ainda vazia. Avise o Claude para ele gravar a semana."
    : "Entre com a sua conta para ver o planejamento.";
  $("period").textContent = week ? "Semana de " + week.periodo : "";
  if (!week) return;
  $("prev").disabled = i <= 0; $("next").disabled = i >= w.length - 1;
  $("moons").textContent = week.luas; $("foot").textContent = week.rodape;

  const days = daysOf(cur), today = iso(new Date());
  if (!days.some(d => d.data === sel)) sel = homeDay(days);
  const focusDay = document.activeElement?.dataset?.day;
  let total = 0, done = 0;
  $("week").textContent = ""; $("tabs").textContent = "";
  for (const d of days) {
    const cls = (d.data === sel ? " sel" : "") + (d.data === today ? " today" : "");
    const tab = el("button", cls); tab.type = "button";
    tab.append(el("div", null, d.nome.slice(0, 3)), el("div", null, d.data.slice(8)));
    tab.onclick = () => { sel = d.data; render(); };
    $("tabs").append(tab);

    const col = el("section", "day" + cls), head = el("div", "dh"), body = el("div", "body");
    head.append(el("b", null, d.nome + " " + d.data.slice(8) + "/" + d.data.slice(5, 7)), el("small", null, [d.lua, d.tag].filter(Boolean).join(" · ")));
    col.append(head, body);
    const items = data.itens.filter(x => x.data === d.data && !yes(x.apagado)).sort((a, b) => (+a.ordem || 0) - (+b.ordem || 0));
    let dayMin = 0;
    for (const c of items.filter(x => x.tipo === "card")) {
      if (c.cat === "est" && c.mesa !== "0") { const m = mins(c.hora); dayMin += m; total += m; if (yes(c.feito)) done += m; }
      const t = el("span", "tx"); t.append(el("em", null, c.hora), el("b", null, c.titulo)); if (c.sub) t.append(el("small", null, c.sub));
      body.append(check("item " + (CATS.includes(c.cat) ? c.cat : "cas"), c, t));
    }
    if (dayMin) body.prepend(el("div", "mesa est", "Mesa: " + fmt(dayMin)));
    body.append(el("h3", null, "CHECKLIST"));
    for (const c of items.filter(x => x.tipo !== "card")) {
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
    inp.placeholder = "Novo item"; inp.setAttribute("aria-label", "Novo item em " + d.nome); inp.dataset.day = d.data; inp.maxLength = 300;
    inp.value = drafts[d.data] || ""; inp.oninput = () => drafts[d.data] = inp.value;
    add.setAttribute("aria-label", "Adicionar");
    f.append(inp, add);
    f.onsubmit = e => {
      e.preventDefault();
      const titulo = inp.value.trim(); if (!titulo) return;
      const item = { id: "x" + Date.now().toString(36), semana: cur, data: d.data, tipo: "extra", titulo, ordem: String(Date.now()) };
      run(async () => {
        await api(`${SHEETS}/${sheetId}/values/itens:append?valueInputOption=RAW`, "POST", { values: [TABS.itens.map(k => item[k] ?? "")] });
        data.itens.push(item); drafts[d.data] = "";
      });
    };
    body.append(f); $("week").append(col);
  }
  $("hours").textContent = "Horas de mesa: " + fmt(done) + " feitas de " + fmt(total);
  $("bar").style.width = (total ? 100 * done / total : 0) + "%";
  if (focusDay) document.querySelector(`input[data-day="${focusDay}"]`)?.focus();
}

$("login").onclick = refresh;
$("reload").onclick = refresh;
$("prev").onclick = () => { const w = weeks(); cur = w[w.findIndex(x => x.id === cur) - 1].id; sel = null; render(); };
$("next").onclick = () => { const w = weeks(); cur = w[w.findIndex(x => x.id === cur) + 1].id; sel = null; render(); };
$("now").onclick = () => { cur = currentWeek(); sel = null; render(); };

// ---------- botão voltar do celular ----------
// Um toque na tela arma a proteção: o primeiro "voltar" volta para hoje (ou avisa) em vez de sair.
let toastTimer;
function toast(t) { $("toast").textContent = t; clearTimeout(toastTimer); toastTimer = setTimeout(() => $("toast").textContent = "", 2500); }
addEventListener("pointerdown", () => { if (!history.state?.guard) history.pushState({ guard: 1 }, ""); }, true);
addEventListener("popstate", e => {
  if (e.state?.guard || !cur) return;
  const home = currentWeek(), day = homeDay(daysOf(home));
  if (cur !== home || sel !== day) { cur = home; sel = day; render(); history.pushState({ guard: 1 }, ""); }
  else toast("Toque em voltar de novo para sair");
});

addEventListener("visibilitychange", () => { if (document.visibilityState === "visible" && tokenOk()) refresh(); });
if ("serviceWorker" in navigator) navigator.serviceWorker.register("sw.js");
render();
if (tokenOk() && window.CLIENT_ID) refresh();
