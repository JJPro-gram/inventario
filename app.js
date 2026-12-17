/* Inventario — app web instalable (PWA) para Android.
   Datos guardados en el teléfono (IndexedDB). Excel con SheetJS, códigos con BarcodeDetector/ZXing,
   voz con Web Speech API, envío con el menú Compartir de Android. */
{
'use strict';
const $ = s => document.querySelector(s);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const sleep = ms => new Promise(r => setTimeout(r, ms));
const pad = n => String(n).padStart(2, '0');
const today = () => { const d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); };
const nf2 = new Intl.NumberFormat('es-MX', {minimumFractionDigits: 2, maximumFractionDigits: 2});
const nfq = new Intl.NumberFormat('es-MX', {maximumFractionDigits: 3});
const money = v => (v < 0 ? '-$' : '$') + nf2.format(Math.abs(v || 0));
const fq = v => v == null ? '—' : nfq.format(v);
const r3 = x => Math.round(x * 1000) / 1000;
const num = v => {
  if (v == null || v === '') return null;
  if (typeof v === 'number') return isFinite(v) ? v : null;
  let s = String(v).replace(/[$\s]/g, '');
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s) || /^-?\d+,\d{1,2}$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  else s = s.replace(/,/g, '');
  const n = parseFloat(s); return isNaN(n) ? null : n;
};
const norm = s => String(s ?? '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9.ñ\s]/g, ' ').replace(/\s+/g, ' ').trim();
const TYPES = {counts: 'Conteo', ins: 'Entrada', outs: 'Salida'};

/* ---------- almacenamiento ---------- */
const idb = {
  p: null,
  open() { return this.p ??= new Promise((res, rej) => { const r = indexedDB.open('inventario', 1); r.onupgradeneeded = () => r.result.createObjectStore('kv'); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); },
  async get(k) { const db = await this.open(); return new Promise((res, rej) => { const r = db.transaction('kv').objectStore('kv').get(k); r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error); }); },
  async set(k, v) { const db = await this.open(); return new Promise((res, rej) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = () => res(); t.onerror = () => rej(t.error); }); },
};
const DEF = {products: [], inventories: [], curInv: null, base: null, device: uid(),
  settings: {step: 1, askQty: false, lang: 'es-MX', beep: true, autoExport: true, omit: 'cero'}};
let S = structuredClone(DEF);
let baseBuf = null; // bytes del archivo base de Excel
let saveT;
const save = () => { clearTimeout(saveT); saveT = setTimeout(() => idb.set('state', S).catch(e => toast('No se pudo guardar: ' + e.message)), 200); };
const saveBase = () => idb.set('baseBuf', baseBuf).catch(() => {});

/* ---------- utilidades de modelo ---------- */
const P = id => S.products.find(p => p.id === id);
const live = () => S.products.filter(p => !p.del);
const byCode = c => {
  c = String(c ?? '').trim(); if (!c) return null;
  const z = c.replace(/^0+/, '');
  return live().find(p => p.code != null && String(p.code).trim() === c) || live().find(p => p.code != null && String(p.code).trim().replace(/^0+/, '') === z) || null;
};
const inv = () => S.inventories.find(i => i.id === S.curInv) || null;
const invById = id => S.inventories.find(i => i.id === id) || null;
function newInv({name, date, prevId, omit} = {}) {
  const i = {id: uid(), name: name || ('Inventario ' + today()), date: date || today(), prevId: prevId || null,
    counts: {}, ins: {}, outs: {}, costs: {}, omit: omit || S.settings.omit, log: [], closed: false, created: Date.now()};
  S.inventories.unshift(i); S.curInv = i.id; save(); return i;
}

let memo = new Map();
function iniOf(i, p, depth = 0) {
  const pr = i.prevId && depth < 200 ? invById(i.prevId) : null;
  if (pr) { const r = calc(pr, p, depth + 1); return r.cnt ?? r.teo; }
  return num(p.stock0) || 0;
}
function calc(i, p, depth = 0) {
  const k = i.id + '|' + p.id; if (memo.has(k)) return memo.get(k);
  const ini = iniOf(i, p, depth), ent = i.ins[p.id] || 0, sal = i.outs[p.id] || 0, teo = r3(ini + ent - sal);
  const cnt = i.counts[p.id] ?? null;
  const cost = i.costs[p.id] ?? num(p.cost) ?? 0;
  const eff = cnt != null ? cnt : i.omit === 'cero' ? 0 : i.omit === 'teorico' ? teo : null;
  const dif = eff == null ? null : r3(eff - teo);
  const r = {p, ini, ent, sal, teo, cnt, eff, cost, dif, val: dif == null ? null : dif * cost, cons: eff == null ? null : r3(ini + ent - eff), omitted: cnt == null};
  memo.set(k, r); return r;
}
const rowsOf = i => { memo = new Map(); return S.products.filter(p => !p.del || i.counts[p.id] != null || i.ins[p.id] || i.outs[p.id]).map(p => calc(i, p)); };
function totals(rows) {
  const t = {falt: 0, sobr: 0, neto: 0, n: rows.length, counted: 0, omitted: 0, omitTeoVal: 0, omitTeo: 0, valor: 0, ent: 0, sal: 0, entVal: 0, salVal: 0};
  for (const r of rows) {
    if (r.val != null) { if (r.val < 0) t.falt += r.val; else t.sobr += r.val; }
    if (r.omitted) { t.omitted++; t.omitTeoVal += r.teo * r.cost; t.omitTeo += r.teo; } else t.counted++;
    if (r.eff != null) t.valor += r.eff * r.cost;
    t.entVal += r.ent * r.cost; t.salVal += r.sal * r.cost;
  }
  t.neto = t.falt + t.sobr; return t;
}

/* ---------- interfaz general ---------- */
const dlg = $('#dlg');
function openDlg(html) {
  dlg.innerHTML = html; dlg.returnValue = '';
  dlg.showModal();
  const f = dlg.querySelector('[autofocus]'); if (f) setTimeout(() => { f.focus(); f.select?.(); }, 50);
  return new Promise(res => { dlg.onclose = () => res(dlg.returnValue); });
}
const form = () => dlg.querySelector('form');
const fv = n => { const e = form().elements[n]; return e ? (e.type === 'checkbox' ? e.checked : e.value.trim()) : ''; };
async function confirmDlg(msg, ok = 'Aceptar', cls = '') {
  return (await openDlg(`<form method="dialog"><h3>${esc(msg)}</h3><menu><button value="no" class="ghost">Cancelar</button><button value="ok" class="${cls}">${esc(ok)}</button></menu></form>`)) === 'ok';
}
let toastT, undoFn;
function toast(msg, undo) {
  $('#toastT').textContent = msg; undoFn = undo; $('#toastU').hidden = !undo; $('#toast').hidden = false;
  clearTimeout(toastT); toastT = setTimeout(() => $('#toast').hidden = true, undo ? 5000 : 3500);
}
$('#toastU').onclick = () => { $('#toast').hidden = true; undoFn?.(); undoFn = null; };
let actx;
function feedback(ok = true) {
  navigator.vibrate?.(ok ? 50 : [40, 60, 40]);
  if (!S.settings.beep) return;
  try { actx ??= new AudioContext(); const o = actx.createOscillator(), g = actx.createGain(); o.frequency.value = ok ? 1250 : 330; g.gain.value = .08; o.connect(g).connect(actx.destination); o.start(); o.stop(actx.currentTime + (ok ? .08 : .25)); } catch {}
}

/* ---------- vistas ---------- */
let view = 'contar', openInv = null, invFilter = 'todos', invSearch = '', cmpId = '';
function route() {
  const h = location.hash.slice(1);
  view = ['contar', 'inventarios', 'productos', 'datos'].includes(h) ? h : 'contar';
  for (const s of document.querySelectorAll('.view')) s.hidden = s.id !== 'v-' + view;
  for (const a of document.querySelectorAll('.tabs a')) a.classList.toggle('on', a.dataset.v === view);
  render();
}
function render() {
  const i = inv(); $('#invPick').textContent = i ? i.name + (i.closed ? ' (cerrado)' : '') : 'Crear inventario';
  ({contar: renderContar, inventarios: renderInv, productos: renderProducts, datos: renderDatos})[view]();
}
addEventListener('hashchange', route);

/* ----- Contar ----- */
let mode = 'counts';
$('#mode').onclick = e => { const b = e.target.closest('button'); if (!b) return; mode = b.dataset.m; renderMode(); };
function renderMode() { for (const b of $('#mode').children) b.classList.toggle('on', b.dataset.m === mode); $('#mode').dataset.m = mode; }
function renderContar() {
  const i = inv();
  if (!i) {
    $('#stats').innerHTML = `<div class="card" style="grid-column:1/-1"><p><b>No hay un inventario abierto.</b></p><p class="muted">Crea uno para empezar a contar. Si tienes tu archivo base de Excel, impórtalo primero en «Excel y envío».</p><div class="btns"><button type="button" id="cNew">Crear inventario</button><a href="#datos" class="ghost" style="display:inline-flex;align-items:center;padding:0 16px;border-radius:12px;border:1px solid var(--line);color:inherit;text-decoration:none">Importar Excel</a></div></div>`;
    $('#cNew').onclick = newInvDlg; $('#log').innerHTML = ''; return;
  }
  const rows = rowsOf(i), t = totals(rows);
  $('#stats').innerHTML = `
    <div class="stat"><b>${t.counted}<small style="font-size:15px;color:var(--muted)"> / ${t.n}</small></b><span>productos contados</span></div>
    <div class="stat"><b>${t.omitted}</b><span>sin contar · teórico ${money(t.omitTeoVal)}</span></div>
    <div class="stat neg"><b>${money(t.falt)}</b><span>faltante</span></div>
    <div class="stat pos"><b>${money(t.sobr)}</b><span>sobrante</span></div>`;
  $('#log').innerHTML = i.log.slice(0, 40).map((e, k) => {
    const p = P(e.pid), d = new Date(e.t);
    return `<li><span class="t">${pad(d.getHours())}:${pad(d.getMinutes())}</span><span class="n"><span class="tag ${e.type}">${TYPES[e.type]}</span>${esc(p?.name || '¿?')}<br><small class="muted">${esc(e.src || '')}${p?.code ? ' · ' + esc(p.code) : ''}</small></span><span class="q">${e.qty > 0 ? '+' : ''}${fq(e.qty)}</span><button class="x" type="button" data-k="${k}" aria-label="Quitar registro">✕</button></li>`;
  }).join('') || '<li class="empty">Aún no hay registros. Escanea, habla o escribe un código.</li>';
}
$('#log').onclick = e => {
  const b = e.target.closest('[data-k]'); if (!b) return; const i = inv(); if (!i || i.closed) return;
  const ent = i.log[+b.dataset.k]; if (!ent) return;
  const v = r3((i[ent.type][ent.pid] || 0) - ent.qty);
  if (v === 0 && ent.type === 'counts' && !i.log.some(x => x !== ent && x.pid === ent.pid && x.type === 'counts')) delete i.counts[ent.pid]; else i[ent.type][ent.pid] = v;
  if (ent.type !== 'counts' && v === 0) delete i[ent.type][ent.pid];
  i.log.splice(+b.dataset.k, 1); save(); renderContar(); toast('Registro quitado');
};

function register(pid, qty, type = mode, src = 'manual') {
  let i = inv(); if (!i) i = newInv();
  if (i.closed) { toast('El inventario está cerrado. Reábrelo en «Inventarios» para editarlo.'); feedback(false); return false; }
  const p = P(pid); if (!p || !isFinite(qty)) return false;
  const before = i[type][pid];
  i[type][pid] = r3((before || 0) + qty);
  const ent = {t: Date.now(), pid, qty, type, src};
  i.log.unshift(ent); if (i.log.length > 1000) i.log.length = 1000;
  save(); feedback(true); if (view === 'contar') renderContar(); render();
  toast(`${TYPES[type]} · ${p.name}: ${fq(i[type][pid])} ${p.unit || ''}`, () => {
    if (before == null) delete i[type][pid]; else i[type][pid] = before;
    const k = i.log.indexOf(ent); if (k >= 0) i.log.splice(k, 1); save(); render();
  });
  return true;
}

async function askQty(p, def) {
  const r = await openDlg(`<form method="dialog"><h3>${esc(p.name)}</h3><p class="muted">${TYPES[mode]} · ${esc(p.code || '')} · costo ${money(num(p.cost))}</p>
    <label>Cantidad (${esc(p.unit || 'pza')})<input name="q" type="number" inputmode="decimal" step="any" value="${def}" autofocus required></label>
    <menu><button value="cancel" formnovalidate class="ghost">Cancelar</button><button value="ok">Agregar</button></menu></form>`);
  return r === 'ok' ? num(fv('q')) : null;
}

async function handleCode(code, src) {
  code = String(code).trim(); if (!code) return;
  let p = byCode(code);
  if (!p) {
    feedback(false);
    p = await productDlg({code}, `Código nuevo: ${code}`);
    if (!p) return;
  }
  const q = S.settings.askQty ? await askQty(p, S.settings.step) : S.settings.step;
  if (q != null) register(p.id, q, mode, src);
}

/* entrada por teclado o lector Bluetooth (funciona como teclado) */
$('#fCode').onsubmit = async e => {
  e.preventDefault();
  const v = $('#code').value.trim(); if (!v) return;
  const q = num($('#qty').value) ?? 1;
  let p = byCode(v);
  if (!p) { const m = match(norm(v)); if (m.length === 1 || (m[0] && m[0].sc >= .9 && (!m[1] || m[1].sc < m[0].sc - .15))) p = m[0].p; else if (m.length) { p = await chooseDlg(m, v); if (p === 'new') p = await productDlg({name: v}); } }
  if (!p) { p = await productDlg(/^[\w-]+$/.test(v) && /\d/.test(v) ? {code: v} : {name: v}, 'Producto no encontrado'); }
  if (p) { register(p.id, q, mode, 'teclado'); $('#code').value = ''; $('#qty').value = 1; $('#sugg').innerHTML = ''; }
  $('#code').focus();
};
$('#code').oninput = () => {
  const v = norm($('#code').value);
  if (v.length < 2) { $('#sugg').innerHTML = ''; return; }
  const m = match(v).slice(0, 6);
  $('#sugg').innerHTML = m.map(x => `<button type="button" data-id="${x.p.id}">${esc(x.p.name)}</button>`).join('');
};
$('#sugg').onclick = e => {
  const b = e.target.closest('[data-id]'); if (!b) return;
  register(b.dataset.id, num($('#qty').value) ?? 1, mode, 'teclado');
  $('#code').value = ''; $('#qty').value = 1; $('#sugg').innerHTML = '';
};

/* búsqueda difusa por nombre */
const STOP = new Set(['de', 'del', 'la', 'el', 'los', 'las', 'un', 'una', 'piezas', 'pieza', 'pzas', 'pza', 'unidades', 'unidad', 'por', 'favor', 'con', 'agrega', 'agregar', 'pon', 'poner', 'anota', 'registra', 'y']);
function lev(a, b) {
  if (Math.abs(a.length - b.length) > 2) return 9;
  const d = Array.from({length: b.length + 1}, (_, k) => k);
  for (let x = 1; x <= a.length; x++) { let prev = d[0]; d[0] = x; for (let y = 1; y <= b.length; y++) { const t = d[y]; d[y] = Math.min(d[y] + 1, d[y - 1] + 1, prev + (a[x - 1] === b[y - 1] ? 0 : 1)); prev = t; } }
  return d[b.length];
}
function match(text) {
  const qt = text.split(' ').filter(w => w && !STOP.has(w)); if (!qt.length) return [];
  return live().map(p => {
    const pt = norm(p.name + ' ' + (p.code ?? '') + ' ' + (p.cat ?? '')).split(' ');
    let sc = 0;
    for (const w of qt) {
      if (pt.includes(w)) sc += 1;
      else if (pt.some(x => (x.startsWith(w) && w.length > 1) || (w.startsWith(x) && x.length > 2))) sc += .75;
      else if (w.length > 3 && pt.some(x => lev(x, w) <= (w.length > 6 ? 2 : 1))) sc += .6;
    }
    sc = sc / qt.length - Math.max(0, pt.length - qt.length) * .01;
    return {p, sc};
  }).filter(x => x.sc >= .5).sort((a, b) => b.sc - a.sc);
}
async function chooseDlg(m, heard) {
  const r = await openDlg(`<form method="dialog"><h3>¿Cuál producto?</h3><p class="muted">Entendí: «${esc(heard)}»</p>
    ${m.slice(0, 6).map(x => `<button class="choice" value="${x.p.id}">${esc(x.p.name)}<br><small class="muted">${esc(x.p.code || '')}</small></button>`).join('')}
    <menu><button value="cancel" class="ghost">Cancelar</button><button value="new" class="ghost">Crear nuevo</button></menu></form>`);
  return r === 'new' ? 'new' : (r && r !== 'cancel' ? P(r) : null);
}

/* ---------- escáner con cámara ---------- */
let stream = null, scanning = false, paused = false, zx = null, lastCode = '', lastT = 0, track = null, torchOn = false;
$('#bScan').onclick = startScan;
$('#sClose').onclick = stopScan;
$('#sTorch').onclick = async () => { torchOn = !torchOn; try { await track.applyConstraints({advanced: [{torch: torchOn}]}); } catch {} };
async function startScan() {
  if (!navigator.mediaDevices?.getUserMedia) { toast('Este navegador no permite usar la cámara. Usa voz o escribe el código.'); return; }
  $('#scanner').hidden = false; $('#sLast').textContent = 'Apunta al código de barras o QR';
  try { stream = await navigator.mediaDevices.getUserMedia({video: {facingMode: {ideal: 'environment'}, width: {ideal: 1280}, height: {ideal: 720}}, audio: false}); }
  catch (e) { stopScan(); toast('No se pudo abrir la cámara (' + e.name + '). Puedes usar el botón Hablar o escribir el código.'); return; }
  const v = $('#video'); v.srcObject = stream; try { await v.play(); } catch {}
  track = stream.getVideoTracks()[0]; $('#sTorch').hidden = !track.getCapabilities?.().torch;
  scanning = true; paused = false;
  let det = null;
  if ('BarcodeDetector' in window) { try { const f = await BarcodeDetector.getSupportedFormats(); if (f.length) det = new BarcodeDetector({formats: f}); } catch {} }
  if (det) {
    (async () => { while (scanning) { if (!paused && v.readyState >= 2) { try { const c = await det.detect(v); if (c[0]) onScan(c[0].rawValue); } catch {} } await sleep(120); } })();
  } else if (window.ZXing) {
    zx = new ZXing.BrowserMultiFormatReader();
    zx.decodeFromStream(stream, v, res => { if (res && !paused && scanning) onScan(res.getText()); }).catch(() => {});
  } else { toast('No hay lector de códigos disponible en este navegador.'); }
}
function stopScan() {
  scanning = false; try { zx?.reset(); } catch {} zx = null;
  stream?.getTracks().forEach(t => t.stop()); stream = null; torchOn = false;
  $('#scanner').hidden = true;
}
async function onScan(code) {
  const now = Date.now();
  if (code === lastCode && now - lastT < 1800) return;
  lastCode = code; lastT = now; paused = true;
  $('.frame').classList.add('hit'); setTimeout(() => $('.frame').classList.remove('hit'), 400);
  const p = byCode(code);
  $('#sLast').textContent = p ? `${p.name} (${code})` : `Nuevo: ${code}`;
  await handleCode(code, 'cámara');
  lastT = Date.now(); paused = false;
}

/* ---------- voz ---------- */
const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
let rec = null, wantVoice = false;
$('#bVoice').onclick = () => {
  if (!SR) { toast('Este navegador no tiene reconocimiento de voz. Usa Google Chrome en Android.'); return; }
  wantVoice ? stopVoice() : startVoice();
};
function startVoice() {
  wantVoice = true; $('#voiceBox').hidden = false; $('#vText').textContent = 'Escuchando…';
  $('#bVoice').classList.add('rec'); $('#bVoiceT').textContent = 'Detener';
  rec = new SR(); rec.lang = S.settings.lang; rec.interimResults = true; rec.continuous = true; rec.maxAlternatives = 1;
  rec.onresult = e => {
    for (let k = e.resultIndex; k < e.results.length; k++) {
      const r = e.results[k], t = r[0].transcript;
      $('#vText').textContent = t;
      if (r.isFinal) speechQueue = speechQueue.then(() => handleSpeech(t));
    }
  };
  rec.onerror = e => { if (e.error === 'not-allowed' || e.error === 'service-not-allowed') { toast('Permiso de micrófono denegado. Actívalo en los ajustes del navegador.'); stopVoice(); } };
  rec.onend = () => { if (wantVoice) { try { rec.start(); } catch { stopVoice(); } } };
  try { rec.start(); } catch (e) { toast('No se pudo iniciar el micrófono: ' + e.message); stopVoice(); }
}
function stopVoice() {
  wantVoice = false; try { rec?.stop(); } catch {}
  $('#voiceBox').hidden = true; $('#bVoice').classList.remove('rec'); $('#bVoiceT').textContent = 'Hablar';
}
let speechQueue = Promise.resolve();

const NUMW = {cero: 0, un: 1, uno: 1, una: 1, dos: 2, tres: 3, cuatro: 4, cinco: 5, seis: 6, siete: 7, ocho: 8, nueve: 9, diez: 10, once: 11, doce: 12, trece: 13, catorce: 14, quince: 15,
  dieciseis: 16, diecisiete: 17, dieciocho: 18, diecinueve: 19, veinte: 20, veintiun: 21, veintiuno: 21, veintiuna: 21, veintidos: 22, veintitres: 23, veinticuatro: 24, veinticinco: 25,
  veintiseis: 26, veintisiete: 27, veintiocho: 28, veintinueve: 29, treinta: 30, cuarenta: 40, cincuenta: 50, sesenta: 60, setenta: 70, ochenta: 80, noventa: 90, cien: 100, ciento: 100,
  doscientos: 200, doscientas: 200, trescientos: 300, trescientas: 300, cuatrocientos: 400, cuatrocientas: 400, quinientos: 500, quinientas: 500, seiscientos: 600, seiscientas: 600,
  setecientos: 700, setecientas: 700, ochocientos: 800, ochocientas: 800, novecientos: 900, novecientas: 900};
const isNum = t => t != null && /^\d+(\.\d+)?$/.test(t);
/* convierte «treinta y cinco» → «35», «mil doscientos» → «1200», «dos y medio» → «2.5»; deja dígitos sueltos separados (para códigos) */
function wordsToNums(toks) {
  const out = []; let i = 0;
  while (i < toks.length) {
    const t = toks[i];
    if (t in NUMW || t === 'mil') {
      let total = 0, cur = 0, j = i, any = false;
      while (j < toks.length) {
        const w = toks[j];
        if (w === 'mil') { cur = (cur || 1) * 1000; total += cur; cur = 0; any = true; j++; continue; }
        if (w in NUMW) {
          const v = NUMW[w];
          const ok = !any || (v !== 0 && ((cur % 100 === 0 && v < 100 && (cur > 0 || total > 0)) || (cur === 0 && total > 0)));
          if (!ok) break;
          cur += v; any = true; j++;
          if (v === 0) break;
          continue;
        }
        if (w === 'y' && any && cur >= 30 && cur % 10 === 0 && cur < 100 && NUMW[toks[j + 1]] > 0 && NUMW[toks[j + 1]] < 10) { cur += NUMW[toks[j + 1]]; j += 2; continue; }
        break;
      }
      let n = total + cur;
      if (toks[j] === 'y' && (toks[j + 1] === 'medio' || toks[j + 1] === 'media')) { n += .5; j += 2; }
      out.push(String(n)); i = j;
    } else if ((t === 'medio' || t === 'media') && (i === toks.length - 1 || ['kilo', 'kg', 'litro', 'caja'].includes(toks[i + 1]))) { out.push('0.5'); i++; }
    else if (/^\d+,\d+$/.test(t)) { out.push(t.replace(',', '.')); i++; }
    else { out.push(t); i++; }
  }
  return out;
}
function parseSeg(raw, type0) {
  let s = norm(raw.replace(/(\d),(\d)/g, '$1.$2'));
  let type = type0;
  const m = s.match(/^(conteo|contar|cuenta|entradas?|ingresos?|compras?|salidas?|ventas?|merma)\b( de)?\s*/);
  if (m) { type = /^(entrada|ingreso|compra)/.test(m[1]) ? 'ins' : /^(salida|venta|merma)/.test(m[1]) ? 'outs' : 'counts'; s = s.slice(m[0].length); }
  let toks = wordsToNums(s.split(' ').filter(Boolean));
  let qty = null, code = null;
  const qi = toks.findIndex(t => /^(cantidad|son|total|hay|tengo|cuento)$/.test(t));
  if (qi >= 0 && isNum(toks[qi + 1])) { qty = +toks[qi + 1]; toks.splice(qi, 2); }
  const ci = toks.findIndex(t => /^(codigo|clave|sku|barras)$/.test(t));
  if (ci >= 0) {
    let j = ci + 1, c = '';
    while (j < toks.length && /^\d+$/.test(toks[j])) { c += toks[j]; j++; }
    if (c) {
      if (qty == null && !byCode(c) && j - ci > 2) { const last = toks[j - 1]; const c2 = c.slice(0, c.length - last.length); if (byCode(c2)) { qty = +last; c = c2; } }
      code = c; toks.splice(ci, j - ci);
    }
  }
  if (qty == null) {
    for (let k = toks.length - 1; k >= 0; k--) if (isNum(toks[k])) { qty = +toks[k]; toks.splice(k, 1); break; }
  }
  return {type, code, qty, name: toks.filter(w => !/^(codigo|cantidad|de)$/.test(w)).join(' ')};
}
async function handleSpeech(text) {
  text = text.trim(); if (!text) return;
  const nt = norm(text);
  if (/^(modo )?(conteo|entradas?|salidas?)$/.test(nt)) { mode = nt.includes('entrada') ? 'ins' : nt.includes('salida') ? 'outs' : 'counts'; renderMode(); toast('Modo: ' + TYPES[mode]); return; }
  if (/^(deshacer|borrar ultimo|quitar ultimo)$/.test(nt)) { $('#toastU').hidden ? toast('Nada que deshacer') : $('#toastU').click(); return; }
  if (/^(detener|parar|terminar|alto)$/.test(nt)) { stopVoice(); return; }
  const segs = text.split(/[,;]| siguiente | luego | despues /i).map(x => x.trim()).filter(Boolean);
  let type = mode;
  for (const seg of segs) {
    const c = parseSeg(seg, type); type = c.type;
    let p = c.code ? byCode(c.code) : null;
    if (!p && c.name) {
      const m = match(c.name);
      if (m[0] && m[0].sc >= .75 && (!m[1] || m[1].sc < m[0].sc - .15)) p = m[0].p;
      else if (m.length) { p = await chooseDlg(m, seg); if (p === 'new') p = await productDlg({name: c.name}); }
    }
    if (!p) { feedback(false); p = await productDlg(c.code ? {code: c.code} : {name: c.name}, `No encontré «${seg}». ¿Lo creo?`); }
    if (!p) continue;
    const q = c.qty ?? (S.settings.askQty ? await askQty(p, S.settings.step) : S.settings.step);
    if (q != null) register(p.id, q, c.type, 'voz: «' + seg + '»');
  }
}

/* ---------- productos ---------- */
async function productDlg(p = {}, title) {
  const isNew = !p.id;
  const r = await openDlg(`<form method="dialog"><h3>${esc(title || (isNew ? 'Nuevo producto' : 'Editar producto'))}</h3>
    <label>Código de barras / clave<input name="code" value="${esc(p.code ?? '')}"></label>
    <label>Nombre o descripción<input name="name" required value="${esc(p.name ?? '')}" ${p.code && !p.name ? 'autofocus' : ''}></label>
    <div class="row2"><label>Costo unitario<input name="cost" type="number" inputmode="decimal" step="any" value="${p.cost ?? ''}"></label>
    <label>Unidad<input name="unit" value="${esc(p.unit ?? 'pza')}"></label></div>
    <div class="row2"><label>Categoría<input name="cat" value="${esc(p.cat ?? '')}"></label>
    <label>Existencia inicial<input name="stock0" type="number" inputmode="decimal" step="any" value="${p.stock0 ?? ''}"></label></div>
    <menu>${!isNew ? '<button value="del" formnovalidate class="ghost" style="margin-inline-end:auto">Eliminar</button>' : ''}<button value="cancel" formnovalidate class="ghost">Cancelar</button><button value="ok">Guardar</button></menu></form>`);
  if (r === 'del') { if (await confirmDlg(`¿Eliminar «${p.name}»? Se conserva en inventarios anteriores donde ya tenga datos.`, 'Eliminar', 'warn')) { p.del = true; save(); render(); toast('Producto eliminado', () => { p.del = false; save(); render(); }); } return null; }
  if (r !== 'ok') return null;
  const code = fv('code');
  const dup = code && live().find(x => x.id !== p.id && String(x.code ?? '').trim() === code);
  if (dup) { toast('Ese código ya pertenece a: ' + dup.name); return null; }
  Object.assign(p, {code, name: fv('name'), cost: num(fv('cost')), unit: fv('unit'), cat: fv('cat'), stock0: num(fv('stock0'))});
  if (isNew) { p.id = uid(); S.products.push(p); }
  save(); render(); return p;
}
$('#pAdd').onclick = () => productDlg();
$('#pSearch').oninput = renderProducts;
function renderProducts() {
  const s = norm($('#pSearch').value);
  let list = live();
  if (s) { const m = match(s); const ids = new Set(m.map(x => x.p.id)); list = list.filter(p => ids.has(p.id) || String(p.code ?? '').includes(s)); }
  list.sort((a, b) => String(a.name).localeCompare(String(b.name), 'es'));
  $('#pCount').textContent = `${live().length} productos en el catálogo${s ? ` · ${list.length} coinciden` : ''}. Toca un producto para editarlo; el costo se cambia aquí mismo.`;
  const shown = list.slice(0, 300);
  $('#pList').innerHTML = shown.map(p => `<li><div class="info" data-id="${p.id}" role="button" tabindex="0"><b>${esc(p.name)}</b><small>${esc(p.code || 'sin código')} · ${esc(p.unit || '')}${p.cat ? ' · ' + esc(p.cat) : ''}</small></div>
    <input type="number" inputmode="decimal" step="any" data-cost="${p.id}" value="${p.cost ?? ''}" aria-label="Costo de ${esc(p.name)}" placeholder="Costo"></li>`).join('')
    + (list.length > 300 ? `<li class="empty">Mostrando 300 de ${list.length}. Usa la búsqueda.</li>` : '')
    || '<li class="empty">No hay productos. Importa tu Excel base o agrega uno.</li>';
}
$('#pList').onclick = e => { const d = e.target.closest('[data-id]'); if (d) productDlg(P(d.dataset.id)); };
$('#pList').onchange = e => { const c = e.target.dataset.cost; if (!c) return; const p = P(c); p.cost = num(e.target.value); save(); toast(`Costo de ${p.name}: ${money(p.cost)}`); };

/* ---------- inventarios ---------- */
$('#invPick').onclick = async () => {
  if (!S.inventories.length) return newInvDlg();
  const r = await openDlg(`<form method="dialog"><h3>Inventario para contar</h3>
    ${S.inventories.map(i => `<button class="choice" value="${i.id}">${esc(i.name)} ${i.id === S.curInv ? '✓' : ''}<br><small class="muted">${esc(i.date)}${i.closed ? ' · cerrado' : ''}</small></button>`).join('')}
    <menu><button value="cancel" class="ghost">Cancelar</button><button value="new">Nuevo inventario</button></menu></form>`);
  if (r === 'new') return newInvDlg();
  if (r && r !== 'cancel') { S.curInv = r; save(); render(); }
};
async function newInvDlg() {
  const last = S.inventories[0];
  const r = await openDlg(`<form method="dialog"><h3>Nuevo inventario</h3>
    <label>Nombre<input name="name" value="Inventario ${today()}" required></label>
    <label>Fecha<input name="date" type="date" value="${today()}" required></label>
    <label>Existencia inicial tomada de
      <select name="prev"><option value="">Existencia inicial del catálogo / Excel</option>
      ${S.inventories.map(i => `<option value="${i.id}" ${i === last ? 'selected' : ''}>Conteo de «${esc(i.name)}» (${esc(i.date)})</option>`).join('')}</select></label>
    <label>Productos que no se cuenten
      <select name="omit">${omitOpts(S.settings.omit)}</select></label>
    <menu><button value="cancel" formnovalidate class="ghost">Cancelar</button><button value="ok">Crear y empezar</button></menu></form>`);
  if (r !== 'ok') return;
  newInv({name: fv('name'), date: fv('date'), prevId: fv('prev'), omit: fv('omit')});
  location.hash = '#contar'; render(); toast('Inventario creado. ¡A contar!');
}
const omitOpts = v => [['cero', 'Contar como 0 (todo su teórico es faltante)'], ['teorico', 'Suponer que coinciden con el teórico (sin diferencia)'], ['excluir', 'Excluir del cálculo de faltante/sobrante']]
  .map(([k, t]) => `<option value="${k}" ${k === v ? 'selected' : ''}>${t}</option>`).join('');

function renderInv() {
  const w = $('#invWrap');
  const i = openInv && invById(openInv);
  if (!i) {
    openInv = null;
    w.innerHTML = `<div class="bar"><h2 style="margin:8px auto 8px 0">Inventarios</h2><button type="button" id="iNew">+ Nuevo inventario</button></div>
      <ul class="ilist">${S.inventories.map(i => { const rows = rowsOf(i), t = totals(rows); return `<li data-open="${i.id}"><div class="info"><b>${esc(i.name)}</b>${i.id === S.curInv ? ' <span class="tag">en uso</span>' : ''}${i.closed ? ' <span class="tag off">cerrado</span>' : ''}<small>${esc(i.date)} · ${t.counted}/${t.n} contados · ${t.omitted} sin contar</small></div><div style="text-align:end"><b class="${t.neto < 0 ? 'neg' : ''}" style="color:${t.neto < 0 ? 'var(--bad)' : 'var(--good)'}">${money(t.neto)}</b><small class="muted" style="display:block">diferencia neta</small></div></li>`; }).join('') || '<li class="empty">Todavía no hay inventarios.</li>'}</ul>`;
    $('#iNew').onclick = newInvDlg;
    w.querySelector('.ilist').onclick = e => { const li = e.target.closest('[data-open]'); if (li) { openInv = li.dataset.open; invFilter = 'todos'; cmpId = ''; renderInv(); scrollTo(0, 0); } };
    return;
  }
  const rows = rowsOf(i), t = totals(rows), prev = i.prevId && invById(i.prevId);
  const s = norm(invSearch);
  const F = {todos: () => true, contados: r => !r.omitted, nocontados: r => r.omitted, diferencias: r => r.dif, faltantes: r => r.dif < 0, sobrantes: r => r.dif > 0, movimientos: r => r.ent || r.sal};
  const list = rows.filter(F[invFilter]).filter(r => !s || norm(r.p.name + ' ' + (r.p.code ?? '')).includes(s)).sort((a, b) => String(a.p.name).localeCompare(String(b.p.name), 'es'));
  const cmp = cmpId && invById(cmpId);
  w.innerHTML = `<div class="btns" style="margin-top:0"><button type="button" class="ghost" id="iBack">← Inventarios</button></div>
    <h2 style="margin-top:4px">${esc(i.name)}</h2>
    <p class="muted">${esc(i.date)} · inicial: ${prev ? 'conteo de «' + esc(prev.name) + '»' : 'existencia del catálogo/Excel'}${i.closed ? ' · <b>cerrado</b>' : ''}</p>
    <div class="stats">
      <div class="stat neg"><b>${money(t.falt)}</b><span>faltante</span></div>
      <div class="stat pos"><b>${money(t.sobr)}</b><span>sobrante</span></div>
      <div class="stat ${t.neto < 0 ? 'neg' : 'pos'}"><b>${money(t.neto)}</b><span>diferencia neta</span></div>
      <div class="stat"><b>${money(t.valor)}</b><span>valor del inventario</span></div>
      <div class="stat"><b>${money(t.entVal)}</b><span>entradas</span></div>
      <div class="stat"><b>${money(t.salVal)}</b><span>salidas registradas</span></div>
    </div>
    <div class="card"><p><b>${t.omitted} producto(s) sin contar</b> · existencia teórica ${fq(t.omitTeo)} unidades, ${money(t.omitTeoVal)}.</p>
      <p class="muted">${i.omit === 'cero' ? 'Ya están incluidos en el faltante como si no existieran.' : `Si de verdad no están, el faltante aumentaría ${money(-t.omitTeoVal)}.`} Elige cómo tratarlos:</p>
      <select id="iOmit" aria-label="Tratamiento de no contados" style="width:100%">${omitOpts(i.omit)}</select></div>
    <div class="btns">
      <button type="button" id="iUse">${i.id === S.curInv ? 'Seguir contando' : 'Usar para contar'}</button>
      <button type="button" id="iExp">Actualizar Excel base</button>
      <button type="button" class="ghost" id="iClose">${i.closed ? 'Reabrir' : 'Cerrar inventario'}</button>
      <button type="button" class="ghost" id="iRen">Renombrar</button>
      <button type="button" class="ghost" id="iDel">Eliminar</button>
    </div>
    <div class="bar"><input id="iSearch" type="search" placeholder="Buscar en este inventario" value="${esc(invSearch)}" aria-label="Buscar en el inventario">
      <select id="iCmp" aria-label="Comparar con otro inventario"><option value="">Comparar con…</option>${S.inventories.filter(x => x !== i).map(x => `<option value="${x.id}" ${x.id === cmpId ? 'selected' : ''}>${esc(x.name)}</option>`).join('')}</select></div>
    <div class="filters" id="iFil">${Object.keys(F).map(k => `<button type="button" data-f="${k}" class="${k === invFilter ? 'on' : ''}">${{todos: 'Todos', contados: 'Contados', nocontados: 'No contados', diferencias: 'Con diferencia', faltantes: 'Faltantes', sobrantes: 'Sobrantes', movimientos: 'Con movimientos'}[k]}</button>`).join('')}</div>
    <p class="muted">${list.length} productos · toca una fila para editar conteo, entradas, salidas o costo.</p>
    <div class="scroll"><table><thead><tr><th>Producto</th>${cmp ? `<th>${esc(cmp.name)}</th><th>Este</th><th>Cambio</th><th>Valor cambio</th>` : '<th>Inicial</th><th>Entradas</th><th>Salidas</th><th>Teórico</th><th>Conteo</th><th>Diferencia</th><th>Costo</th><th>Valor dif.</th><th>Consumo real</th>'}</tr></thead>
    <tbody>${list.slice(0, 500).map(r => {
      if (cmp) { memo = new Map(); const a = calc(cmp, r.p); memo = new Map(); const b = calc(i, r.p); const va = a.cnt ?? a.teo, vb = b.cnt ?? b.teo, d = r3(vb - va); return `<tr data-p="${r.p.id}"><td>${esc(r.p.name)}</td><td>${fq(va)}</td><td>${fq(vb)}</td><td class="${d < 0 ? 'neg' : d > 0 ? 'pos' : ''}">${fq(d)}</td><td class="${d < 0 ? 'neg' : d > 0 ? 'pos' : ''}">${money(d * b.cost)}</td></tr>`; }
      const c = r.dif < 0 ? 'neg' : r.dif > 0 ? 'pos' : '';
      return `<tr data-p="${r.p.id}"><td>${esc(r.p.name)}${r.p.del ? ' <span class="tag off">eliminado</span>' : ''}</td><td>${fq(r.ini)}</td><td>${fq(r.ent)}</td><td>${fq(r.sal)}</td><td>${fq(r.teo)}</td><td class="${r.omitted ? 'om' : ''}">${r.omitted ? 'sin contar' : fq(r.cnt)}</td><td class="${c}">${fq(r.dif)}</td><td>${money(r.cost)}</td><td class="${c}">${r.val == null ? '—' : money(r.val)}</td><td>${fq(r.cons)}</td></tr>`;
    }).join('')}</tbody></table></div>
    ${list.length > 500 ? `<p class="muted">Mostrando 500 de ${list.length}; usa la búsqueda o los filtros.</p>` : ''}`;
  if (cmp) memo = new Map();
  $('#iBack').onclick = () => { openInv = null; renderInv(); };
  $('#iOmit').onchange = e => { i.omit = e.target.value; save(); renderInv(); };
  $('#iUse').onclick = () => { S.curInv = i.id; save(); location.hash = '#contar'; };
  $('#iExp').onclick = () => exportBase(i);
  $('#iClose').onclick = async () => {
    i.closed = !i.closed; save(); renderInv(); render();
    if (i.closed) { toast('Inventario cerrado.'); if (S.settings.autoExport) exportBase(i); }
  };
  $('#iRen').onclick = async () => {
    const r = await openDlg(`<form method="dialog"><h3>Renombrar</h3><label>Nombre<input name="n" value="${esc(i.name)}" required autofocus></label><label>Fecha<input name="d" type="date" value="${esc(i.date)}"></label><menu><button value="cancel" formnovalidate class="ghost">Cancelar</button><button value="ok">Guardar</button></menu></form>`);
    if (r === 'ok') { i.name = fv('n'); i.date = fv('d') || i.date; save(); renderInv(); render(); }
  };
  $('#iDel').onclick = async () => {
    if (!await confirmDlg(`¿Eliminar «${i.name}» y todos sus conteos?`, 'Eliminar', 'warn')) return;
    for (const x of S.inventories) if (x.prevId === i.id) x.prevId = i.prevId;
    S.inventories = S.inventories.filter(x => x !== i); if (S.curInv === i.id) S.curInv = S.inventories[0]?.id || null;
    openInv = null; save(); render();
  };
  $('#iSearch').oninput = e => { invSearch = e.target.value; const pos = e.target.selectionStart; renderInv(); const n = $('#iSearch'); n.focus(); n.setSelectionRange(pos, pos); };
  $('#iCmp').onchange = e => { cmpId = e.target.value; renderInv(); };
  $('#iFil').onclick = e => { const b = e.target.closest('[data-f]'); if (b) { invFilter = b.dataset.f; renderInv(); } };
  w.querySelector('tbody').onclick = e => { const tr = e.target.closest('[data-p]'); if (tr) editRow(i, P(tr.dataset.p)); };
}
async function editRow(i, p) {
  memo = new Map(); const r = calc(i, p);
  const res = await openDlg(`<form method="dialog"><h3>${esc(p.name)}</h3><p class="muted">${esc(p.code || '')} · inicial ${fq(r.ini)} · teórico ${fq(r.teo)}</p>
    <div class="row2"><label>Conteo físico<input name="cnt" type="number" inputmode="decimal" step="any" value="${r.cnt ?? ''}" placeholder="sin contar" ${i.closed ? 'disabled' : ''}></label>
    <label>Costo en este inventario<input name="cost" type="number" inputmode="decimal" step="any" value="${r.cost}"></label></div>
    <div class="row2"><label>Entradas<input name="ins" type="number" inputmode="decimal" step="any" value="${r.ent || ''}" ${i.closed ? 'disabled' : ''}></label>
    <label>Salidas<input name="outs" type="number" inputmode="decimal" step="any" value="${r.sal || ''}" ${i.closed ? 'disabled' : ''}></label></div>
    <label class="radio"><input type="checkbox" name="all"> Guardar también el costo en el catálogo (para siguientes inventarios)</label>
    <p class="muted">Deja el conteo vacío para marcarlo como «sin contar».</p>
    <menu><button value="cancel" formnovalidate class="ghost">Cancelar</button><button value="ok">Guardar</button></menu></form>`);
  if (res !== 'ok') return;
  if (!i.closed) {
    const c = num(fv('cnt')), a = num(fv('ins')), b = num(fv('outs'));
    if (c == null) delete i.counts[p.id]; else i.counts[p.id] = c;
    if (a) i.ins[p.id] = a; else delete i.ins[p.id];
    if (b) i.outs[p.id] = b; else delete i.outs[p.id];
    i.log.unshift({t: Date.now(), pid: p.id, qty: 0, type: 'counts', src: 'edición manual'});
  }
  const cost = num(fv('cost'));
  if (cost != null) { if (cost !== (num(p.cost) ?? 0)) i.costs[p.id] = cost; else delete i.costs[p.id]; if (fv('all')) { p.cost = cost; delete i.costs[p.id]; } }
  save(); renderInv();
}

/* ---------- Excel ---------- */
const HEAD = {
  code: /^(codigo|cod|clave|sku|ean|upc|barcode|codigo de barras|cb|id|art|no\.? ?art)/,
  name: /(descripcion|producto|nombre|articulo|concepto|item|material)/,
  cost: /(costo|cost|p\.? ?u\.?$|unitario|precio)/,
  unit: /^(unidad|um|u\.? ?m\.?|medida|presentacion|uni)/,
  cat: /(categoria|familia|linea|grupo|departamento|depto|seccion)/,
  stock: /(existencia|stock|inventario|cantidad|inicial|saldo|conteo|cant)/,
};
const FIELD = {code: 'Código', name: 'Descripción', cost: 'Costo', unit: 'Unidad', cat: 'Categoría', stock: 'Existencia inicial'};
const colL = c => XLSX.utils.encode_col(c);
function guessMap(hdr) {
  const map = {}; const used = new Set();
  for (const f of ['name', 'code', 'cost', 'unit', 'cat', 'stock']) {
    let best = -1;
    hdr.forEach((h, c) => { if (best < 0 && !used.has(c) && HEAD[f].test(norm(h))) best = c; });
    if (f === 'cost') { const k = hdr.findIndex((h, c) => !used.has(c) && /costo/.test(norm(h))); if (k >= 0) best = k; }
    map[f] = best; if (best >= 0) used.add(best);
  }
  return map;
}
async function importExcel(file, buf) {
  if (!window.XLSX) { toast('La librería de Excel aún no carga. Intenta de nuevo.'); return; }
  buf ??= await file.arrayBuffer();
  let wb; try { wb = XLSX.read(buf, {type: 'array', cellFormula: true, cellStyles: true, cellDates: true}); } catch (e) { toast('No pude leer el archivo: ' + e.message); return; }
  let sheet = wb.SheetNames[0];
  if (wb.SheetNames.length > 1) {
    const r = await openDlg(`<form method="dialog"><h3>¿Qué hoja tiene el catálogo?</h3>${wb.SheetNames.map(n => `<button class="choice" value="${esc(n)}">${esc(n)}</button>`).join('')}<menu><button value="" class="ghost">Cancelar</button></menu></form>`);
    if (!r) return; sheet = r;
  }
  const ws = wb.Sheets[sheet]; if (!ws || !ws['!ref']) { toast('La hoja está vacía.'); return; }
  const ref = XLSX.utils.decode_range(ws['!ref']);
  const aoa = XLSX.utils.sheet_to_json(ws, {header: 1, defval: null, blankrows: true, raw: true});
  let hr = 0, best = -1;
  for (let r = 0; r < Math.min(20, aoa.length); r++) {
    const sc = (aoa[r] || []).filter(h => h != null && Object.values(HEAD).some(re => re.test(norm(h)))).length;
    if (sc > best) { best = sc; hr = r; }
  }
  const hdr = (aoa[hr] || []).map(h => h == null ? '' : String(h));
  const ncol = Math.max(hdr.length, ...aoa.slice(hr, hr + 30).map(r => r?.length || 0));
  const map = guessMap(hdr);
  const opts = sel => `<option value="-1">— no usar —</option>` + Array.from({length: ncol}, (_, c) => `<option value="${c}" ${c === sel ? 'selected' : ''}>${colL(ref.s.c + c)}: ${esc(hdr[c] || '(sin título)')}</option>`).join('');
  const nrows = aoa.slice(hr + 1).filter(r => r && r.some(v => v != null && v !== '')).length;
  const r = await openDlg(`<form method="dialog"><h3>Columnas de «${esc(sheet)}»</h3><p class="muted">Encabezados en la fila ${ref.s.r + hr + 1} · ${nrows} filas con datos. Revisa que cada dato apunte a su columna.</p>
    ${Object.keys(FIELD).map(f => `<label>${FIELD[f]}<select name="${f}">${opts(map[f])}</select></label>`).join('')}
    ${S.products.length ? `<label class="radio"><input type="radio" name="mode" value="merge" checked> Combinar con mi catálogo (actualiza por código, agrega nuevos)</label><label class="radio"><input type="radio" name="mode" value="replace"> Reemplazar todo el catálogo</label>` : '<input type="hidden" name="mode" value="merge">'}
    <menu><button value="cancel" formnovalidate class="ghost">Cancelar</button><button value="ok">Importar</button></menu></form>`);
  if (r !== 'ok') return;
  const M = {}; for (const f of Object.keys(FIELD)) M[f] = +fv(f);
  if (M.name < 0 && M.code < 0) { toast('Elige al menos la columna de código o de descripción.'); return; }
  const replace = form().elements.mode.value === 'replace';
  if (replace) for (const p of S.products) p.del = true;
  let add = 0, upd = 0;
  const cell = (row, c) => c >= 0 ? row[c] : null;
  for (let k = hr + 1; k < aoa.length; k++) {
    const row = aoa[k]; if (!row) continue;
    const code = cell(row, M.code) == null ? '' : String(cell(row, M.code)).trim();
    const name = cell(row, M.name) == null ? '' : String(cell(row, M.name)).trim();
    if (!code && !name) continue;
    let p = (code && S.products.find(x => String(x.code ?? '').trim() === code)) || (!code && S.products.find(x => norm(x.name) === norm(name))) || null;
    const data = {code, name: name || code};
    if (M.cost >= 0) data.cost = num(cell(row, M.cost));
    if (M.unit >= 0) data.unit = cell(row, M.unit) == null ? '' : String(cell(row, M.unit));
    if (M.cat >= 0) data.cat = cell(row, M.cat) == null ? '' : String(cell(row, M.cat));
    if (M.stock >= 0) data.stock0 = num(cell(row, M.stock));
    if (p) { Object.assign(p, data, {del: false}); upd++; } else { S.products.push({id: uid(), unit: 'pza', ...data}); add++; }
  }
  const absMap = {}; for (const f in M) absMap[f] = M[f] < 0 ? -1 : ref.s.c + M[f];
  baseBuf = new Uint8Array(buf); saveBase();
  S.base = {file: file?.name || S.base?.file || 'inventario.xlsx', sheet, hr: ref.s.r + hr, map: absMap, at: Date.now()};
  save(); render();
  toast(`Excel importado: ${add} nuevos, ${upd} actualizados.`);
}

function setCell(ws, r, c, v) {
  const a = XLSX.utils.encode_cell({r, c});
  const old = ws[a] || {};
  if (v == null || v === '') { if (ws[a]) { delete old.v; delete old.w; delete old.f; old.t = 'z'; } return; }
  const n = {...old}; delete n.w; delete n.f; delete n.r; delete n.h;
  if (typeof v === 'number') { n.t = 'n'; n.v = v; } else { n.t = 's'; n.v = String(v); }
  ws[a] = n;
}
const safeSheet = (wb, name) => String(name).replace(/[\[\]:*?\/\\]/g, '-').slice(0, 31);
function detailAoa(i) {
  const rows = rowsOf(i).sort((a, b) => String(a.p.name).localeCompare(String(b.p.name), 'es')), t = totals(rows), prev = i.prevId && invById(i.prevId);
  const om = {cero: 'contados como 0', teorico: 'iguales al teórico', excluir: 'excluidos'}[i.omit];
  const aoa = [
    ['Inventario', i.name], ['Fecha', i.date], ['Existencia inicial', prev ? 'Conteo de ' + prev.name : 'Catálogo / Excel base'], ['No contados', om], [],
    ['Código', 'Producto', 'Unidad', 'Categoría', 'Costo', 'Inicial', 'Entradas', 'Salidas', 'Teórico', 'Conteo', 'Diferencia', 'Valor diferencia', 'Consumo real', 'Valor inventario', 'Estado']];
  for (const r of rows) aoa.push([r.p.code || '', r.p.name, r.p.unit || '', r.p.cat || '', r.cost, r.ini, r.ent, r.sal, r.teo, r.cnt, r.dif, r.val == null ? null : Math.round(r.val * 100) / 100, r.cons, r.eff == null ? null : Math.round(r.eff * r.cost * 100) / 100,
    r.omitted ? 'No contado' : r.dif < 0 ? 'Faltante' : r.dif > 0 ? 'Sobrante' : 'Correcto']);
  aoa.push([], ['Resumen'], ['Faltante', t.falt], ['Sobrante', t.sobr], ['Diferencia neta', t.neto], ['Valor del inventario', t.valor], ['Valor de entradas', t.entVal], ['Valor de salidas', t.salVal],
    ['Productos contados', t.counted], ['Productos sin contar', t.omitted], ['Valor teórico sin contar', t.omitTeoVal], ['Faltante si los no contados no existen', t.falt - (i.omit === 'cero' ? 0 : t.omitTeoVal)]);
  return aoa;
}
function buildWorkbook(i) {
  let wb, ws, B = S.base;
  if (baseBuf && B) { try { wb = XLSX.read(baseBuf, {type: 'array', cellFormula: true, cellStyles: true, cellDates: true}); ws = wb.Sheets[B.sheet]; } catch {} }
  if (!ws) {
    wb = XLSX.utils.book_new();
    ws = XLSX.utils.aoa_to_sheet([['Código', 'Descripción', 'Unidad', 'Categoría', 'Costo', 'Existencia inicial']]);
    XLSX.utils.book_append_sheet(wb, ws, 'Catálogo');
    B = {file: (B?.file) || 'Inventario base.xlsx', sheet: 'Catálogo', hr: 0, map: {code: 0, name: 1, unit: 2, cat: 3, cost: 4, stock: 5}, at: Date.now()};
  }
  const M = B.map, ref = XLSX.utils.decode_range(ws['!ref'] || 'A1');
  const val = (r, c) => c >= 0 ? ws[XLSX.utils.encode_cell({r, c})]?.v : undefined;
  const rowBy = new Map(); let lastRow = B.hr;
  for (let r = B.hr + 1; r <= ref.e.r; r++) {
    const c = val(r, M.code), n = val(r, M.name);
    if (c != null && c !== '') rowBy.set('c:' + String(c).trim(), r);
    if (n != null && n !== '') rowBy.set('n:' + norm(n), r);
    if ((c != null && c !== '') || (n != null && n !== '')) lastRow = r;
  }
  let maxC = ref.e.c;
  const colFor = title => {
    for (let c = ref.s.c; c <= maxC; c++) if (String(val(B.hr, c) ?? '') === title) return c;
    maxC++; setCell(ws, B.hr, maxC, title); return maxC;
  };
  const cC = colFor(`${i.name} · Conteo`), cD = colFor(`${i.name} · Diferencia`), cV = colFor(`${i.name} · Valor dif.`);
  const rows = rowsOf(i);
  for (const r of rows) {
    const p = r.p;
    let row = (p.code && rowBy.get('c:' + String(p.code).trim())) ?? rowBy.get('n:' + norm(p.name));
    if (row == null) {
      if (p.del) continue;
      row = ++lastRow;
      setCell(ws, row, M.code, p.code || null); setCell(ws, row, M.name, p.name);
      if (M.unit >= 0) setCell(ws, row, M.unit, p.unit || null);
      if (M.cat >= 0) setCell(ws, row, M.cat, p.cat || null);
      if (M.stock >= 0) setCell(ws, row, M.stock, num(p.stock0));
    }
    if (M.cost >= 0 && num(p.cost) != null) setCell(ws, row, M.cost, num(p.cost));
    setCell(ws, row, cC, r.cnt); setCell(ws, row, cD, r.dif); setCell(ws, row, cV, r.val == null ? null : Math.round(r.val * 100) / 100);
  }
  ws['!ref'] = XLSX.utils.encode_range({s: ref.s, e: {r: Math.max(ref.e.r, lastRow), c: Math.max(ref.e.c, maxC)}});
  // hoja de detalle del inventario (se reemplaza si ya existía)
  const sn = safeSheet(wb, i.name);
  if (wb.Sheets[sn] && sn !== B.sheet) { delete wb.Sheets[sn]; wb.SheetNames = wb.SheetNames.filter(n => n !== sn); }
  if (sn !== B.sheet) {
    const d = XLSX.utils.aoa_to_sheet(detailAoa(i)); d['!cols'] = [{wch: 16}, {wch: 34}, ...Array(13).fill({wch: 12})];
    XLSX.utils.book_append_sheet(wb, d, sn);
  }
  return {wb, B};
}
async function exportBase(i) {
  if (!window.XLSX) { toast('La librería de Excel aún no carga.'); return; }
  i ??= inv(); if (!i) { toast('No hay inventario para exportar.'); return; }
  const {wb, B} = buildWorkbook(i);
  const out = XLSX.write(wb, {bookType: 'xlsx', type: 'array', cellStyles: true});
  baseBuf = new Uint8Array(out); saveBase(); S.base = B; save();
  const name = B.file.replace(/\.(xls|xlsm|csv|ods)$/i, '.xlsx').replace(/(\.xlsx)?$/i, '.xlsx');
  await shareFile(new Blob([out], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}), name, 'Inventario actualizado: ' + i.name);
  if (view === 'datos') renderDatos();
}

/* ---------- transferir ---------- */
function download(blob, name) {
  const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.append(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 5000);
}
async function shareFile(blob, name, title, forceDownload = false) {
  const f = new File([blob], name, {type: blob.type});
  if (!forceDownload && navigator.canShare?.({files: [f]})) {
    try { await navigator.share({files: [f], title}); toast('Enviado al menú Compartir.'); return; } catch (e) { if (e.name === 'AbortError') return; }
  }
  download(blob, name);
  toast(`Guardado en Descargas: ${name}. Para enviarlo por Bluetooth o Quick Share ábrelo en Archivos › Compartir.`);
}
const b64 = u8 => { let s = ''; for (let k = 0; k < u8.length; k += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(k, k + 0x8000)); return btoa(s); };
const unb64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
function backupBlob() {
  const data = {app: 'inventario-pwa', v: 1, device: S.device, at: new Date().toISOString(), state: S, baseBuf: baseBuf ? b64(baseBuf) : null};
  return new Blob([JSON.stringify(data)], {type: 'application/json'});
}
function csvBlob(i) {
  const aoa = detailAoa(i);
  const s = aoa.map(r => r.map(v => v == null ? '' : /[",;\n]/.test(String(v)) ? '"' + String(v).replace(/"/g, '""') + '"' : String(v)).join(',')).join('\r\n');
  return new Blob(['\ufeff' + s], {type: 'text/csv'});
}
async function importBackup(text) {
  let d; try { d = JSON.parse(text); } catch { toast('El archivo no es un respaldo válido.'); return; }
  if (d.app !== 'inventario-pwa' || !d.state) { toast('El archivo no es un respaldo de esta app.'); return; }
  const o = d.state;
  const r = await openDlg(`<form method="dialog"><h3>Recibir datos</h3><p class="muted">Respaldo del ${esc(new Date(d.at).toLocaleString('es-MX'))}: ${o.products?.filter(p => !p.del).length || 0} productos, ${o.inventories?.length || 0} inventarios.</p>
    <label class="radio"><input type="radio" name="m" value="merge" checked> Combinar: agrega productos e inventarios que no tengo y actualiza costos</label>
    <label class="radio"><input type="radio" name="m" value="sum"> Combinar y <b>sumar conteos</b> de inventarios iguales (cada teléfono contó zonas distintas)</label>
    <label class="radio"><input type="radio" name="m" value="replace"> Reemplazar todos mis datos por los recibidos</label>
    <menu><button value="cancel" class="ghost">Cancelar</button><button value="ok">Aplicar</button></menu></form>`);
  if (r !== 'ok') return;
  const m = form().elements.m.value;
  if (m === 'replace') {
    const dev = S.device; S = {...structuredClone(DEF), ...o, settings: {...DEF.settings, ...o.settings}, device: dev};
    baseBuf = d.baseBuf ? unb64(d.baseBuf) : null; saveBase(); save(); render(); toast('Datos reemplazados.'); return;
  }
  const idMap = {};
  for (const p of o.products || []) {
    const mine = S.products.find(x => x.id === p.id) || (p.code && S.products.find(x => String(x.code ?? '').trim() === String(p.code).trim())) || (!p.code && S.products.find(x => norm(x.name) === norm(p.name)));
    if (mine) { idMap[p.id] = mine.id; if (p.cost != null) mine.cost = p.cost; if (!p.del) mine.del = false; }
    else { S.products.push({...p}); idMap[p.id] = p.id; }
  }
  const mapObj = obj => Object.fromEntries(Object.entries(obj || {}).map(([k, v]) => [idMap[k] || k, v]));
  S.mergedFrom ??= {};
  let addI = 0, sumI = 0;
  for (const oi of o.inventories || []) {
    const mine = invById(oi.id);
    if (!mine) { S.inventories.push({...oi, counts: mapObj(oi.counts), ins: mapObj(oi.ins), outs: mapObj(oi.outs), costs: mapObj(oi.costs), log: (oi.log || []).map(e => ({...e, pid: idMap[e.pid] || e.pid}))}); addI++; continue; }
    if (m === 'sum') {
      const key = d.device + '|' + oi.id;
      if (S.mergedFrom[key]) { if (!await confirmDlg(`Ya sumaste antes datos de ese teléfono en «${mine.name}». ¿Sumar otra vez? (podría duplicar)`, 'Sumar de nuevo')) continue; }
      for (const t of ['counts', 'ins', 'outs']) for (const [k, v] of Object.entries(mapObj(oi[t]))) mine[t][k] = r3((mine[t][k] || 0) + v);
      mine.log.push(...(oi.log || []).map(e => ({...e, pid: idMap[e.pid] || e.pid, src: (e.src || '') + ' (otro equipo)'})));
      mine.log.sort((a, b) => b.t - a.t);
      S.mergedFrom[key] = d.at; sumI++;
    } else {
      for (const t of ['counts', 'ins', 'outs']) for (const [k, v] of Object.entries(mapObj(oi[t]))) if (mine[t][k] == null) mine[t][k] = v;
    }
  }
  S.inventories.sort((a, b) => (b.date || '').localeCompare(a.date || '') || (b.created || 0) - (a.created || 0));
  if (!baseBuf && d.baseBuf) { baseBuf = unb64(d.baseBuf); saveBase(); S.base ??= o.base; }
  save(); render(); toast(`Datos combinados: ${addI} inventarios nuevos${sumI ? `, ${sumI} sumados` : ''}.`);
}
async function receiveFile(file) {
  const n = file.name.toLowerCase();
  if (n.endsWith('.json') || file.type === 'application/json') return importBackup(await file.text());
  if (/\.(xlsx|xlsm|xls|csv|ods)$/.test(n) || /sheet|excel|csv/.test(file.type)) return importExcel(file);
  const txt = await file.text().catch(() => '');
  if (txt.startsWith('{')) return importBackup(txt);
  return importExcel(file);
}

function renderDatos() {
  const i = inv(), B = S.base;
  $('#datosWrap').innerHTML = `
    <h2>Archivo base de Excel</h2>
    <div class="card">
      ${B ? `<p><b>${esc(B.file)}</b> · hoja «${esc(B.sheet)}»</p><p class="muted">Columnas: ${Object.entries(B.map).filter(([, c]) => c >= 0).map(([f, c]) => FIELD[f] + ' = ' + colL(c)).join(' · ')}</p>`
        : '<p>Aún no hay archivo base. Importa tu Excel con el catálogo (código, descripción, costo…). Si no tienes uno, la app crea uno nuevo al exportar.</p>'}
      <p class="muted">Cada escaneo o dictado se guarda al instante en el teléfono. Al tocar «Actualizar Excel base» (o al cerrar un inventario) se genera tu mismo archivo con los costos al día, tres columnas nuevas por inventario (Conteo, Diferencia, Valor dif.), los productos nuevos al final y una hoja con el detalle completo.</p>
      <div class="btns">
        <label class="btnlike"><input type="file" id="fXls" accept=".xlsx,.xls,.xlsm,.csv,.ods" hidden><span role="button" tabindex="0" class="fakebtn">${B ? 'Cambiar Excel base' : 'Importar Excel base'}</span></label>
        <button type="button" id="dExp" ${i ? '' : 'disabled'}>Actualizar Excel base${i ? ' con «' + esc(i.name) + '»' : ''}</button>
      </div>
    </div>

    <h2>Enviar y recibir</h2>
    <div class="card">
      <p>«Compartir» abre el menú de Android: <b>Bluetooth, Quick Share / Nearby Share (Wi‑Fi directo), Wi‑Fi Direct, WhatsApp, Gmail, Drive, USB</b> y cualquier app instalada.</p>
      <div class="btns">
        <button type="button" id="dShX" ${i ? '' : 'disabled'}>Compartir Excel</button>
        <button type="button" id="dShC" ${i ? '' : 'disabled'} class="ghost">Compartir CSV</button>
        <button type="button" id="dShB">Compartir respaldo completo</button>
        <button type="button" id="dDlB" class="ghost">Guardar respaldo en el teléfono</button>
      </div>
      <p class="muted">Para pasar datos a otro teléfono con esta app: comparte el <b>respaldo completo</b>; en el otro equipo ábrelo con «Recibir archivo» o, si la app está instalada, compártelo directo a «Inventario». Puedes sumar los conteos de varios teléfonos que contaron zonas distintas.</p>
      <div class="btns"><label class="btnlike"><input type="file" id="fRcv" accept=".json,.xlsx,.xls,.csv,application/json" hidden><span role="button" tabindex="0" class="fakebtn">Recibir archivo</span></label></div>
    </div>

    <h2>Ajustes</h2>
    <div class="card">
      <label class="lbl">Cantidad por cada escaneo<input id="sStep" type="number" inputmode="decimal" step="any" value="${S.settings.step}"></label>
      <label class="radio"><input id="sAsk" type="checkbox" ${S.settings.askQty ? 'checked' : ''}> Preguntar la cantidad después de cada escaneo</label>
      <label class="radio"><input id="sBeep" type="checkbox" ${S.settings.beep ? 'checked' : ''}> Sonido y vibración al registrar</label>
      <label class="radio"><input id="sAuto" type="checkbox" ${S.settings.autoExport ? 'checked' : ''}> Generar el Excel base automáticamente al cerrar un inventario</label>
      <label class="lbl">Idioma del reconocimiento de voz<select id="sLang">${['es-MX', 'es-US', 'es-ES', 'es-CO', 'es-AR', 'es-CL', 'es-PE', 'es-VE', 'es-GT', 'es-EC'].map(l => `<option ${l === S.settings.lang ? 'selected' : ''}>${l}</option>`).join('')}</select></label>
      <label class="lbl">Productos sin contar (para inventarios nuevos)<select id="sOmit">${omitOpts(S.settings.omit)}</select></label>
      <p class="muted">Lectores de código Bluetooth: emparéjalos con el teléfono (modo teclado/HID), toca la caja de código en «Contar» y escanea; cada lectura se agrega sola.</p>
      <div class="btns"><button type="button" class="warn" id="dWipe">Borrar todos los datos</button></div>
    </div>
    <p class="muted">Datos guardados solo en este teléfono. Haz respaldos de vez en cuando.</p>`;
  const w = $('#datosWrap');
  w.querySelectorAll('.fakebtn').forEach(s => { s.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); s.previousElementSibling.click(); } }; });
  $('#fXls').onchange = e => { const f = e.target.files[0]; if (f) importExcel(f); e.target.value = ''; };
  $('#fRcv').onchange = e => { const f = e.target.files[0]; if (f) receiveFile(f); e.target.value = ''; };
  $('#dExp').onclick = () => exportBase(i);
  $('#dShX').onclick = () => exportBase(i);
  $('#dShC').onclick = () => shareFile(csvBlob(i), safeSheet(null, i.name) + '.csv', i.name);
  $('#dShB').onclick = () => shareFile(backupBlob(), `respaldo-inventario-${today()}.json`, 'Respaldo de inventario');
  $('#dDlB').onclick = () => shareFile(backupBlob(), `respaldo-inventario-${today()}.json`, '', true);
  $('#sStep').onchange = e => { S.settings.step = num(e.target.value) || 1; save(); };
  $('#sAsk').onchange = e => { S.settings.askQty = e.target.checked; save(); };
  $('#sBeep').onchange = e => { S.settings.beep = e.target.checked; save(); };
  $('#sAuto').onchange = e => { S.settings.autoExport = e.target.checked; save(); };
  $('#sLang').onchange = e => { S.settings.lang = e.target.value; save(); };
  $('#sOmit').onchange = e => { S.settings.omit = e.target.value; save(); };
  $('#dWipe').onclick = async () => {
    if (!await confirmDlg('¿Borrar catálogo, inventarios y Excel base de este teléfono? No se puede deshacer.', 'Borrar todo', 'warn')) return;
    S = structuredClone(DEF); baseBuf = null; saveBase(); save(); render(); toast('Datos borrados.');
  };
}

/* ---------- instalación y archivos compartidos hacia la app ---------- */
let installEvt = null;
addEventListener('beforeinstallprompt', e => { e.preventDefault(); installEvt = e; $('#installBtn').hidden = false; });
$('#installBtn').onclick = async () => { if (!installEvt) return; installEvt.prompt(); await installEvt.userChoice; installEvt = null; $('#installBtn').hidden = true; };
async function checkShared() {
  if (!new URLSearchParams(location.search).has('recibido') || !('caches' in window)) return;
  history.replaceState(null, '', location.pathname + location.hash);
  const c = await caches.open('recibidos'); const keys = await c.keys();
  for (const k of keys) {
    const res = await c.match(k); await c.delete(k);
    const blob = await res.blob(); const name = decodeURIComponent(res.headers.get('x-name') || 'archivo');
    await receiveFile(new File([blob], name, {type: blob.type}));
  }
}

/* ---------- arranque ---------- */
async function boot() {
  try {
    const st = await idb.get('state');
    if (st) S = {...structuredClone(DEF), ...st, settings: {...DEF.settings, ...st.settings}};
    const bb = await idb.get('baseBuf'); if (bb) baseBuf = new Uint8Array(bb);
  } catch (e) { toast('No se pudo abrir el almacenamiento del navegador: ' + e.message); }
  navigator.storage?.persist?.().catch(() => {});
  renderMode(); route();
  if ('serviceWorker' in navigator && location.protocol !== 'file:') navigator.serviceWorker.register('sw.js').catch(() => {});
  checkShared().catch(() => {});
}
boot();
window.__inv = {S: () => S, handleSpeech, parseSeg, wordsToNums, exportBase, buildWorkbook, importExcel, register, rowsOf, totals};
}
