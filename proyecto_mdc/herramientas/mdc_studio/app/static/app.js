/* MdC Studio · interfaz tipo Excel para editar varios MdC a la vez */
'use strict';
const $ = s => document.querySelector(s);
const el = (tag, attrs = {}, html = '') => { const e = document.createElement(tag); Object.assign(e, attrs); if (html) e.innerHTML = html; return e; };
const esc = s => String(s ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const NF0 = new Intl.NumberFormat('es-CL', { maximumFractionDigits: 0 });
const NF2 = new Intl.NumberFormat('es-CL', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const NF4 = new Intl.NumberFormat('es-CL', { maximumFractionDigits: 4 });
const PCT = new Intl.NumberFormat('es-CL', { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 2 });

const ROWH = 22, BR = 60, BC = 30, HDRW = 52, HDRH = 24;
const S = {
  mdcs: [], codes: [], active: null, scope: new Set(), sheets: [], sheet: null, info: null,
  rowMap: [], rowIndex: new Map(), colX: [0], colW: [], blocks: new Map(), inflight: new Set(),
  sel: { vr: 0, c: 1 }, anchor: null, diffOnly: false, formulas: false, tabsDiffOnly: false,
  view: 'hoja', estado: null, diffCells: [], diffSet: new Set(), editSet: new Set(), lastDetail: null,
  fmt: { excel: {}, comentarios: {}, notas: {} }, verColores: (() => { try { return localStorage.getItem('mdc_colores') !== '0'; } catch (e) { return true; } })(),
};
/* Colores y comentarios de Excel + notas de la app (color y comentario por celda) */
async function loadFmt() {
  const sheet = S.sheet, code = S.active;
  if (!sheet || !code) return;
  try {
    const f = await api(`/api/formato?sheet=${encodeURIComponent(sheet)}&code=${encodeURIComponent(code)}`);
    if (sheet === S.sheet && code === S.active) { S.fmt = f; renderGrid(); }
  } catch (e) { S.fmt = { excel: {}, comentarios: {}, notas: {} }; }
}
function estiloCelda(a, sel) {
  const ex = S.fmt.excel[a], nt = S.fmt.notas[a];
  let sty = '';
  if (S.verColores || (nt && nt.color)) {
    const bg = (nt && nt.color) || (S.verColores && ex && ex[0] ? '#' + ex[0] : null);
    if (bg && !sel) sty += `background:${bg};`;
    if (S.verColores && ex && ex[1]) sty += `color:#${ex[1]};`;
    else if (bg && !sel) sty += 'color:#111827;';        // sobre un relleno, letra negra legible
    if (S.verColores && ex && ex[2]) sty += 'font-weight:700;';
  }
  return sty;
}
function tituloCelda(a) {
  const cm = S.fmt.comentarios[a], nt = S.fmt.notas[a];
  const t = [];
  if (cm) t.push(`Comentario de Excel${cm.autor ? ' (' + cm.autor + ')' : ''}:\n${cm.texto}`);
  if (nt && nt.nota) t.push(`Nota: ${nt.nota}`);
  return t.join('\n\n');
}

/* ---------------------------------------------------------------- utilidades */
async function api(path, opts = {}) {
  const r = await fetch(path, { headers: { 'Content-Type': 'application/json' }, ...opts });
  if (!r.ok) {
    let msg = r.statusText;
    try { msg = (await r.json()).detail || msg; } catch (e) { }
    throw new Error(msg);
  }
  return r.json();
}
function toast(msg, bad = false) {
  const t = $('#toast'); t.textContent = msg; t.className = 'show' + (bad ? ' bad' : '');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.className = '', bad ? 6000 : 2600);
}
function colName(n) { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function colNum(s) { let n = 0; for (const ch of s) n = n * 26 + ch.charCodeAt(0) - 64; return n; }
function splitAddr(a) { const m = /^([A-Z]+)(\d+)$/.exec(a); return [colNum(m[1]), +m[2]]; }
function fmt(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'boolean') return v ? 'VERDADERO' : 'FALSO';
  if (typeof v === 'number') {
    if (!isFinite(v)) return String(v);
    if (Number.isInteger(v)) return NF0.format(v);
    const a = Math.abs(v);
    if (a >= 1) return NF2.format(v);
    return NF4.format(v);
  }
  return String(v);
}
function fmtInd(v, kind) {
  if (typeof v !== 'number') return v == null ? '—' : esc(v);
  if (kind === 'pct') return PCT.format(v);
  return Math.abs(v) >= 100 ? NF0.format(v) : NF2.format(v);
}
function color(code) { return (S.mdcs.find(m => m.code === code) || {}).color || '#888'; }
const idxOf = code => S.codes.indexOf(code);
/* Nombre corto del servicio de cada MdC (el código interno no cambia: lo usan las herramientas y el registro). */
const ALIAS = { IND: 'Indep', BLQ: 'Bloques', B12: 'EU+Can', B13: 'EU+Inf', B23: 'Can+Inf', T123: 'Integral', IND_1: 'Indep 1.0' };
const AL = c => ALIAS[c] || c;
const ALS = cs => [...cs].map(AL).join(', ');

/* ---------------------------------------------------------------- estado general */
async function loadEstado() {
  const e = await api('/api/estado');
  if (S.estado && S.estado.workspace && e.workspace !== S.estado.workspace) {   // se abrió otro proyecto (p. ej. en otra pestaña)
    try { sessionStorage.setItem('mdc_ln_force', '1'); } catch (err) { }
    location.reload(); return e;
  }
  S.estado = e;
  if (!S.mdcs.length) {
    S.mdcs = e.mdcs; S.codes = e.mdcs.map(m => m.code);
    S.active = S.codes[0]; S.scope = new Set(S.codes);
    renderChips();
  }
  $('#nCambios').textContent = e.cambios;
  const jobs = [];
  if (e.indexado.running) jobs.push(`⟳ ${e.indexado.msg}`);
  if (e.recalculo.error && !e.recalculo.running) jobs.push(`⚠ Recalculo: ${e.recalculo.error}`);
  $('#jobs').textContent = jobs.join(' · ');
  $('#jobs').title = jobs.join('\n');
  barraRecalculo(e);
  $('#btnRecalc').disabled = !e.libreoffice || !e.versiones.length || e.recalculo.running;
  $('#btnRecalc').title = e.libreoffice ? 'Recalcula la última versión guardada con LibreOffice' : 'LibreOffice no está instalado: abra la versión en Excel para recalcular';
  return e;
}

/* Barra de recálculo (arriba): porcentaje, MdC listos/total, tiempo restante y estado de cada MdC.
   El porcentaje se estima con lo que tardó cada MdC la última vez (la app lo aprende). */
const durTxt = s => s == null ? '' : s < 60 ? `${s} s` : `${Math.floor(s / 60)} min${s % 60 ? ' ' + (s % 60) + ' s' : ''}`;
function barraRecalculo(e) {
  const box = $('#rcBar'), r = e.recalculo;
  if (!box) return;
  if (!r.running && e.auto_en == null) { box.hidden = true; return; }
  box.hidden = false;
  if (!r.running) {                                    // esperando por si sigue editando
    box.className = 'rcbar espera'; box.dataset.modo = 'espera';
    box.innerHTML = `<span class="rc-t">⏱ Recalcula en ${e.auto_en} s</span><span class="rc-s">(espera por si sigue editando)</span>`;
    return;
  }
  if (box.dataset.modo !== 'corre') {                  // se arma una vez; luego solo cambian los números
    box.className = 'rcbar'; box.dataset.modo = 'corre';
    box.innerHTML = `<div class="rc-top"><span class="rc-t"></span><b class="rc-pct"></b><span class="rc-n"></span><span class="rc-s"></span>
        <button class="rc-x" title="Cancelar el recálculo (las ediciones se mantienen; vuelve a recalcular al editar o con «Recalcular»)">✕ Cancelar</button></div>
      <div class="rc-track"><div class="rc-fill"></div></div><div class="rc-items"></div>`;
    box.querySelector('.rc-x').onclick = async ev => {
      ev.stopPropagation();
      if (!confirm('¿Cancelar el recálculo? Las ediciones se mantienen; los valores quedan sin recalcular (⟳).')) return;
      try { await api('/api/recalcular/cancelar', { method: 'POST' }); toast('Cancelando el recálculo…'); } catch (err) { toast(err.message, true); }
    };
  }
  const est = { espera: '·', calculando: '⟳', leyendo: '⇣', listo: '✓', error: '✕' };
  const nom = { espera: 'en cola', calculando: 'calculando', leyendo: 'leyendo valores', listo: 'listo', error: 'error' };
  box.querySelector('.rc-t').textContent = '⟳ ' + (r.fase === 'comparando' ? 'Comparando antes y después' : `Recalculando con ${r.motor}`);
  box.querySelector('.rc-pct').textContent = Math.round(r.pct) + '%';
  box.querySelector('.rc-n').textContent = `${r.done}/${r.total} MdC listos`;
  box.querySelector('.rc-s').textContent = (r.eta != null ? `· faltan ~${durTxt(r.eta)}` : '') + (r.transcurrido != null ? ` · lleva ${durTxt(r.transcurrido)}` : '') + (r.workers > 1 ? ` · ${r.workers} a la vez` : '');
  box.querySelector('.rc-fill').style.width = r.pct + '%';
  box.querySelector('.rc-items').innerHTML = r.items.map(it => `<span class="rc-i ${it.estado}" title="${AL(it.code)}: ${nom[it.estado]}${it.seg ? ' · ' + durTxt(it.seg) : ''}${it.esperado ? ' (suele tardar ' + durTxt(it.esperado) + ')' : ''}">${est[it.estado]} ${AL(it.code)}${it.seg != null && it.estado !== 'espera' ? ' ' + durTxt(it.seg) : ''}</span>`).join('');
}

async function boot() {
  let e = await loadEstado();
  while (!e.ready) {
    $('#loadMsg').textContent = e.indexado.error ? '⚠ ' + e.indexado.error : (e.indexado.msg || 'Indexando…');
    $('#loadBar').style.width = (e.indexado.total ? 100 * e.indexado.done / e.indexado.total : 5) + '%';
    if (!e.mdcs.length && !e.indexado.running) {   // espacio vacío: ir directo a subir archivos
      $('#loading').style.display = 'none';
      document.querySelectorAll('.views button').forEach(b => b.disabled = b.dataset.view !== 'archivos');
      setView('archivos');
      const espera = setInterval(async () => {            // si llegan MdC (subidos aquí, en otra pestaña o a mano)
        try { const x = await api('/api/estado'); if (x.mdcs.length) { clearInterval(espera); location.reload(); } } catch (err) { }
      }, 3000);
      return;
    }
    await new Promise(r => setTimeout(r, 900));
    e = await loadEstado();
  }
  $('#loading').style.display = 'none';
  S.sheets = e.hojas;
  renderTabs();
  const first = S.sheets.find(s => s.sheet === 'Dimensionamiento') || S.sheets[0];
  await openSheet(first.sheet);
  (function ciclo() { pollJobs().catch(() => { }).finally(() => setTimeout(ciclo, S.estado && (S.estado.recalculo.running || S.estado.auto_en != null) ? 1000 : 2500)); })();
}
async function pollJobs() {
  if (S.cambiandoProyecto) return;
  const wasRunning = S.estado && S.estado.recalculo.running;
  const e = await loadEstado();
  if (wasRunning && !e.recalculo.running) {
    if (e.recalculo.cancelado) { toast(e.auto_en != null || e.recalculo.running ? 'Hubo más ediciones: se recalcula todo junto.' : 'Recálculo cancelado: los valores con ⟳ quedan sin recalcular.'); return; }
    if (e.recalculo.error) toast('Recalculo con error: ' + e.recalculo.error, true);
    else toast(`Recalculo terminado${e.recalculo.items && e.recalculo.items.length ? ' (' + e.recalculo.items.map(i => AL(i.code) + (i.seg ? ' ' + durTxt(i.seg) : '')).join(', ') + ')' : ''}: los valores ya reflejan los cambios.`);
    S.pend = null; S.pendOrigen = null;
    await refreshAll();
    if (!e.recalculo.error) mostrarImpacto();
    if (typeof P2 !== 'undefined' && P2.on && P2.tipo === 'lib') { P2.blocks.clear(); p2Render(); }
  }
}
async function refreshAll() {
  const e = await loadEstado();
  S.sheets = e.hojas; renderTabs();
  if (S.view === 'hoja') await openSheet(S.sheet, true);
  else renderView(S.view);
}

/* ---------------------------------------------------------------- chips de MdC */
function renderChips() {
  const ver = $('#verChips'), sc = $('#scopeChips');
  ver.innerHTML = ''; sc.innerHTML = '';
  for (const m of S.mdcs) {
    const on = m.code === S.active;
    const c = el('span', { className: 'chip' + (on ? ' on' : ''), title: `${m.name}\n${m.file}` },
      `<span class="dot" style="background:${on ? '#fff' : m.color}"></span>${esc(AL(m.code))}`);
    if (on) c.style.background = m.color, c.style.borderColor = m.color;
    c.onclick = () => setActive(m.code);
    ver.appendChild(c);
    const s = S.scope.has(m.code);
    const k = el('span', { className: 'chip scope' + (s ? ' on' : ''), title: 'Incluir/excluir de las ediciones' },
      `<span class="box" style="${s ? `background:${m.color};border-color:${m.color}` : ''}">${s ? '✓' : ''}</span>${esc(AL(m.code))}`);
    k.onclick = () => { s ? S.scope.delete(m.code) : S.scope.add(m.code); renderChips(); };
    sc.appendChild(k);
  }
  const n = S.scope.size;
  $('#scopeHint').innerHTML = n === S.codes.length ? 'Aplica a <b>todos</b>' : n === 0 ? '<b style="color:#b91c1c">Sin MdC para editar</b>' : `Aplica a <b>${ALS(S.scope)}</b>`;
}
function setActive(code) {
  S.active = code; renderChips(); loadFmt();
  S.blocks.clear();
  if (S.view === 'sim') paintSim(); else if (S.view !== 'hoja') renderView(S.view); else { renderGrid(); selectCell(S.sel.vr, S.sel.c, false); }
}
$('#scopeAll').onclick = () => { S.scope = new Set(S.codes); renderChips(); };
$('#scopeActive').onclick = () => { S.scope = new Set([S.active]); renderChips(); };

/* ---------------------------------------------------------------- pestañas */
function renderTabs() {
  const box = $('#tabs'); box.innerHTML = '';
  const f = $('#tabFilter').value.trim().toLowerCase();
  for (const s of S.sheets) {
    if (f && !s.sheet.toLowerCase().includes(f)) continue;
    if (S.tabsDiffOnly && !s.n_diff && !s.n_edit) continue;
    const t = el('div', { className: 'tab' + (s.sheet === S.sheet ? ' on' : '') + (s.state !== 'visible' ? ' hidden' : '') });
    let h = esc(s.sheet);
    if (s.n_diff) h += `<span class="bd d" title="celdas que difieren entre MdC">${s.n_diff}</span>`;
    if (s.n_edit) h += `<span class="bd e" title="celdas editadas">✎${s.n_edit}</span>`;
    if (s.present.length < S.codes.length) h += `<span class="bd p" title="solo existe en: ${s.present.join(', ')}">${s.present.length}/${S.codes.length}</span>`;
    t.innerHTML = h;
    t.title = s.state !== 'visible' ? 'Hoja oculta en Excel' : '';
    t.onclick = () => { if (S.view !== 'hoja') setView('hoja'); openSheet(s.sheet); };
    box.appendChild(t);
    if (s.sheet === S.sheet) setTimeout(() => t.scrollIntoView({ block: 'nearest', inline: 'nearest' }), 0);
  }
}
$('#tabFilter').oninput = renderTabs;
$('#optColores').checked = S.verColores;
$('#optColores').onchange = e => { S.verColores = e.target.checked; try { localStorage.setItem('mdc_colores', S.verColores ? '1' : '0'); } catch (err) { } renderGrid(); if (typeof p2Render === 'function') p2Render(); };
$('#optTabsDiff').onchange = e => { S.tabsDiffOnly = e.target.checked; renderTabs(); };

/* ---------------------------------------------------------------- hoja / grilla */
async function openSheet(name, keepPos = false) {
  const prev = { sheet: S.sheet, vr: S.sel.vr, c: S.sel.c, st: $('#body').scrollTop, sl: $('#body').scrollLeft };
  const info = await api('/api/hoja?sheet=' + encodeURIComponent(name));
  S.sheet = name; S.info = info; S.blocks.clear(); S.inflight.clear();
  S.diffCells = info.diff_cells; S.diffSet = new Set(info.diff_cells); S.editSet = new Set(info.edit_cells);
  S.diffRows = new Set(info.diff_rows); S.editRows = new Set(info.edit_rows);
  // columnas
  const n = Math.max(info.max_col + 3, 26);
  S.colW = [0]; S.colX = [0];
  for (let c = 1; c <= n; c++) {
    const w = info.widths[c] ?? info.widths[String(c)];
    const px = w === undefined ? 80 : (w === 0 ? 0 : Math.max(18, Math.round(w * 7 + 5)));
    S.colW.push(px); S.colX.push(S.colX[c - 1] + px);
  }
  Anchos.aplicar('mdc:' + name, S.colW, S.colX);
  buildRowMap();
  const same = keepPos && prev.sheet === name;
  if (!same) { S.sel = { vr: 0, c: 1 }; S.anchor = null; }
  renderTabs();
  const body = $('#body');
  if (same) { body.scrollTop = prev.st; body.scrollLeft = prev.sl; } else { body.scrollTop = 0; body.scrollLeft = 0; }
  S.fmt = { excel: {}, comentarios: {}, notas: {} };
  S.pend = null;
  renderGrid();
  selectCell(Math.min(S.sel.vr, S.rowMap.length - 1), S.sel.c, false);
  loadFmt();
  if (S.pendOrigen) marcarDependientes(S.pendOrigen.code, S.pendOrigen.sheet, S.pendOrigen.celdas, true);
}
function buildRowMap() {
  const info = S.info;
  if (S.diffOnly) {
    const rows = new Set([...info.diff_rows, ...info.edit_rows]);
    for (let r = 1; r <= Math.min(3, info.max_row); r++) rows.add(r); // encabezados
    S.rowMap = [...rows].sort((a, b) => a - b);
  } else {
    S.rowMap = Array.from({ length: info.max_row + 20 }, (_, i) => i + 1);
  }
  S.rowIndex = new Map(S.rowMap.map((r, i) => [r, i]));
  $('#spacer').style.width = S.colX[S.colX.length - 1] + 'px';
  $('#spacer').style.height = (S.rowMap.length * ROWH) + 'px';
}
$('#optDiff').onchange = e => {
  S.diffOnly = e.target.checked;
  const real = S.rowMap[S.sel.vr];
  buildRowMap();
  const vr = S.rowIndex.has(real) ? S.rowIndex.get(real) : 0;
  renderGrid(); selectCell(vr, S.sel.c, true);
};
$('#optFormulas').onchange = e => { S.formulas = e.target.checked; renderGrid(); };

/* Ancho de columnas como en Excel: arrastrar el borde derecho del encabezado; doble clic = autoajustar al
   contenido visible; doble clic en la esquina = volver a los anchos del archivo. Se recuerda por hoja en este
   navegador (no cambia el xlsx). */
const Anchos = {
  leer(k) { try { return JSON.parse(localStorage.getItem('anchos:' + k) || '{}'); } catch (e) { return {}; } },
  guardar(k, o) { try { if (Object.keys(o).length) localStorage.setItem('anchos:' + k, JSON.stringify(o)); else localStorage.removeItem('anchos:' + k); } catch (e) { } },
  aplicar(k, colW, colX) {
    for (const [c, w] of Object.entries(Anchos.leer(k))) if (+c > 0 && +c < colW.length) colW[+c] = w;
    for (let c = 1; c < colW.length; c++) colX[c] = colX[c - 1] + colW[c];
  },
};
let _medidor;
function anchoTexto(t) {
  _medidor = _medidor || document.createElement('canvas').getContext('2d');
  _medidor.font = '12px "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif';
  return _medidor.measureText(t).width;
}
/* hdr: elemento del encabezado de columnas; o: {grid(): {colW, colX, clave}, scroll(): scrollLeft, textos(c): [..],
   redibujar(), esquina: elemento} */
function redimensionable(hdr, o) {
  const BORDE = 5;
  const colEn = ev => {
    const g = o.grid(); if (!g) return 0;
    const x = ev.clientX - hdr.getBoundingClientRect().left + o.scroll();
    for (let c = 1; c < g.colX.length; c++) {
      if (g.colW[c] && Math.abs(g.colX[c] - x) <= BORDE) return c;
      if (g.colX[c] > x + BORDE) break;
    }
    return 0;
  };
  const fijar = (g, c, w) => {
    g.colW[c] = Math.round(Math.max(14, Math.min(900, w)));
    for (let k = c; k < g.colW.length; k++) g.colX[k] = g.colX[k - 1] + g.colW[k];
  };
  const guardar = (g, c) => { const m = Anchos.leer(g.clave); m[c] = g.colW[c]; Anchos.guardar(g.clave, m); };
  hdr.addEventListener('mousemove', ev => { if (!hdr._drag) hdr.style.cursor = colEn(ev) ? 'col-resize' : ''; });
  hdr.addEventListener('mousedown', ev => {
    const c = colEn(ev); if (!c || ev.button !== 0) return;
    ev.preventDefault(); ev.stopPropagation();
    const ahora = Date.now();                          // doble clic a mano: el encabezado se redibuja entre clics
    if (hdr._ult && hdr._ult.c === c && ahora - hdr._ult.t < 450) { hdr._ult = null; return autoajustar(c); }
    hdr._ult = { c, t: ahora };
    const g = o.grid(), x0 = ev.clientX, w0 = g.colW[c];
    let raf = 0;
    hdr._drag = true; document.body.classList.add('redim');
    const mover = e => { fijar(g, c, w0 + e.clientX - x0); if (!raf) raf = requestAnimationFrame(() => { raf = 0; o.redibujar(); }); };
    const soltar = () => {
      document.removeEventListener('mousemove', mover); document.removeEventListener('mouseup', soltar);
      hdr._drag = false; document.body.classList.remove('redim');
      guardar(g, c); o.redibujar();
    };
    document.addEventListener('mousemove', mover); document.addEventListener('mouseup', soltar);
  });
  const autoajustar = c => {
    const g = o.grid(), ts = o.textos(c);
    fijar(g, c, Math.max(40, ...ts.map(t => anchoTexto(String(t)) + 14))); guardar(g, c); o.redibujar();
  };
  if (o.esquina) {
    o.esquina.title = 'Doble clic: volver a los anchos de columna del archivo';
    o.esquina.addEventListener('dblclick', () => { const g = o.grid(); if (!g) return; Anchos.guardar(g.clave, {}); o.reiniciar(); });
  }
}

function colAt(x) { // binary search
  let lo = 1, hi = S.colX.length - 1;
  while (lo < hi) { const mid = (lo + hi) >> 1; if (S.colX[mid] <= x) lo = mid + 1; else hi = mid; }
  return Math.min(lo, S.colX.length - 1);
}
function cellData(r, c) {
  const b = S.blocks.get(`${Math.floor((r - 1) / BR)}:${Math.floor((c - 1) / BC)}`);
  if (!b) return undefined;
  return b.get(r * 100000 + c) || null;
}
function ensureBlocks(rows, c0, c1) {
  const need = new Set();
  for (const r of rows) for (let bc = Math.floor((c0 - 1) / BC); bc <= Math.floor((c1 - 1) / BC); bc++) need.add(`${Math.floor((r - 1) / BR)}:${bc}`);
  for (const k of need) {
    if (S.blocks.has(k) || S.inflight.has(k)) continue;
    S.inflight.add(k);
    const [br, bc] = k.split(':').map(Number);
    const sheet = S.sheet, active = S.active;
    api(`/api/bloque?sheet=${encodeURIComponent(sheet)}&r0=${br * BR + 1}&r1=${br * BR + BR}&c0=${bc * BC + 1}&c1=${bc * BC + BC}&activo=${active}`)
      .then(d => {
        S.inflight.delete(k);
        if (sheet !== S.sheet || active !== S.active) return;
        const m = new Map();
        for (const [r, c, vals, content, flags] of d.cells) m.set(r * 100000 + c, { vals, content, flags });
        S.blocks.set(k, m);
        scheduleRender();
      }).catch(() => S.inflight.delete(k));
  }
}
let rafPending = false;
function scheduleRender() { if (!rafPending) { rafPending = true; requestAnimationFrame(() => { rafPending = false; renderGrid(); }); } }
$('#body').addEventListener('scroll', scheduleRender);
window.addEventListener('resize', scheduleRender);

function renderGrid() {
  if (!S.info) return;
  const body = $('#body');
  const st = body.scrollTop, sl = body.scrollLeft, vh = body.clientHeight, vw = body.clientWidth;
  const vr0 = Math.max(0, Math.floor(st / ROWH) - 2), vr1 = Math.min(S.rowMap.length - 1, Math.ceil((st + vh) / ROWH) + 2);
  const c0 = Math.max(1, colAt(sl) - 1), c1 = Math.min(S.colX.length - 1, colAt(sl + vw) + 1);
  const realRows = []; for (let v = vr0; v <= vr1; v++) realRows.push(S.rowMap[v]);
  ensureBlocks(realRows, c0, c1);
  const ai = idxOf(S.active);
  const selR = S.rowMap[S.sel.vr];
  const [ra, rb, ca, cb] = selRange();
  let h = '';
  for (let v = vr0; v <= vr1; v++) {
    const r = S.rowMap[v];
    for (let c = c0; c <= c1; c++) {
      const w = S.colW[c]; if (!w) continue;
      const d = cellData(r, c);
      let txt = '', cls = 'c';
      if (d) {
        const val = d.vals[ai];
        if (S.formulas || (val === null && d.content !== null && typeof d.content === 'string' && !d.content.startsWith('='))) txt = d.content ?? '';
        else if (val === null && d.content && String(d.content).startsWith('=')) { txt = (d.flags & 4) ? '⟳ ' + d.content : ''; }
        else txt = fmt(val);
        if (typeof val === 'number' && !S.formulas) cls += ' num';
        cls += (d.flags & 8) ? ' f' : ' k';
        if (d.flags & 1) cls += ' d';
        if (d.flags & 2) cls += ' e';
        if (d.flags & 4) cls += ' s';
        if (d.flags & 16) cls += ' ro';
        if (d.flags & 32) cls += ' sim';
        if (typeof val === 'string' && val.startsWith('#')) cls += ' err';
      } else if (d === undefined) cls += ' dim';
      const insel = v >= ra && v <= rb && c >= ca && c <= cb;
      if (insel) cls += ' insel';
      if (S.clip && S.clip.sheet === S.sheet && r >= S.clip.filas[0] && r <= S.clip.filas[1] && c >= S.clip.cols[0] && c <= S.clip.cols[1]) cls += S.clip.cortar ? ' clipx' : ' clipc';
      if (v === S.sel.vr && c === S.sel.c) cls += ' cur';
      const a = colName(c) + r, sty = estiloCelda(a, insel && !(v === S.sel.vr && c === S.sel.c && ra === rb && ca === cb));
      if (S.fmt.comentarios[a]) cls += ' cm';
      if (S.pend && S.pend.has(a)) cls += ' pend';
      if (S.fmt.notas[a] && S.fmt.notas[a].nota) cls += ' nt';
      const tit = (S.fmt.comentarios[a] || (S.fmt.notas[a] && S.fmt.notas[a].nota)) ? ` title="${esc(tituloCelda(a))}"`
        : (d && d.flags & 32) ? ' title="≈ Precio simulado al instante por el cambio de margen (exacto). Se confirma al recalcular."'
        : (S.pend && S.pend.has(a)) ? ' title="⟳ Depende de una celda editada: se actualiza al terminar el recálculo"' : '';
      h += `<div class="${cls}" data-r="${v}" data-c="${c}"${tit} style="left:${S.colX[c - 1]}px;top:${v * ROWH}px;width:${w}px;${sty}">${esc(txt)}</div>`;
    }
  }
  $('#layer').innerHTML = h;
  // encabezados
  const diffCols = new Set(); for (const a of S.diffCells) diffCols.add(splitAddr(a)[0]);
  let ch = '';
  for (let c = c0; c <= c1; c++) {
    const w = S.colW[c]; if (!w) continue;
    ch += `<div class="ch${c >= ca && c <= cb ? ' sel' : ''}${diffCols.has(c) ? ' hasdiff' : ''}" style="left:${S.colX[c - 1]}px;width:${w}px">${colName(c)}</div>`;
  }
  $('#colhdrIn').innerHTML = ch; $('#colhdrIn').style.transform = `translateX(${-sl}px)`;
  let rh = '';
  for (let v = vr0; v <= vr1; v++) {
    const r = S.rowMap[v];
    rh += `<div class="rh${v >= ra && v <= rb ? ' sel' : ''}${S.editRows.has(r) ? ' hasedit' : S.diffRows.has(r) ? ' hasdiff' : ''}" style="top:${v * ROWH}px">${r}</div>`;
  }
  $('#rowhdrIn').innerHTML = rh; $('#rowhdrIn').style.transform = `translateY(${-st}px)`;
}
function selRange() {
  const a = S.anchor || S.sel;
  return [Math.min(a.vr, S.sel.vr), Math.max(a.vr, S.sel.vr), Math.min(a.c, S.sel.c), Math.max(a.c, S.sel.c)];
}
function addrOf(vr, c) { return colName(c) + S.rowMap[vr]; }

/* ---------------------------------------------------------------- selección / navegación */
function selectCell(vr, c, scroll = true, extend = false) {
  vr = Math.max(0, Math.min(S.rowMap.length - 1, vr)); c = Math.max(1, Math.min(S.colX.length - 1, c));
  if (extend) { if (!S.anchor) S.anchor = { ...S.sel }; } else S.anchor = null;
  S.sel = { vr, c };
  const addr = addrOf(vr, c);
  $('#addr').textContent = addr;
  const d = cellData(S.rowMap[vr], c);
  if (document.activeElement !== $('#fx')) $('#fx').value = d && d.content != null ? String(d.content) : '';
  if (scroll) {
    const body = $('#body');
    const top = vr * ROWH, left = S.colX[c - 1], right = S.colX[c];
    if (top < body.scrollTop) body.scrollTop = top;
    else if (top + ROWH > body.scrollTop + body.clientHeight) body.scrollTop = top + ROWH - body.clientHeight;
    if (left < body.scrollLeft) body.scrollLeft = left;
    else if (right > body.scrollLeft + body.clientWidth) body.scrollLeft = right - body.clientWidth;
  }
  const i = S.diffCells.indexOf(addr);
  $('#diffPos').textContent = S.diffCells.length ? (i >= 0 ? `${i + 1} / ${S.diffCells.length}` : `${S.diffCells.length} dif.`) : 'sin dif.';
  renderGrid();
  loadInspector();
}
let inspTimer = null, inspSeq = 0;
function loadInspector() {
  clearTimeout(inspTimer);
  inspTimer = setTimeout(async () => {
    const seq = ++inspSeq, addr = addrOf(S.sel.vr, S.sel.c), sheet = S.sheet;
    const d = await api(`/api/celda?sheet=${encodeURIComponent(sheet)}&addr=${addr}&activo=${S.active}`);
    if (seq !== inspSeq) return;
    S.lastDetail = d;
    renderInspector(d);
    pintarNotaInsp(addr);
    const me = d.per.find(p => p.code === S.active);
    if (document.activeElement !== $('#fx')) $('#fx').value = me && me.content != null ? String(me.content) : '';
    $('#ctx').textContent = [d.row_label, d.col_label].filter(Boolean).join('  ▸  ');
    $('#ctx').title = $('#ctx').textContent;
  }, 90);
}
function renderInspector(d) {
  const box = $('#insp');
  const variants = d.groups.length;
  let h = `<div class="ih"><h3>${d.addr}</h3><span class="sh">${esc(d.sheet)}</span></div>
    <div class="labels">${d.row_label ? `<div><b>Fila</b>${esc(d.row_label)}</div>` : ''}${d.col_label ? `<div><b>Columna</b>${esc(d.col_label)}</div>` : ''}</div>`;
  h += variants > 1
    ? `<div class="status diff">≠ Distinta entre MdC: <b>${variants} variantes</b></div>`
    : `<div class="status same">= Igual en los ${d.per.length} MdC</div>`;
  if (variants > 1) {
    h += '<div class="groups">';
    for (const g of d.groups) {
      const p = d.per.find(x => x.code === g[0]);
      h += `<div class="g"><div class="who">${g.map(c => `<span class="tag" style="background:${color(c)}">${AL(c)}</span>`).join('')}</div>
        <code>${esc(p.content ?? '(vacía)')}</code>${p.content != null && String(p.content).startsWith('=') ? `<div class="val">= ${esc(fmt(p.value))}</div>` : ''}</div>`;
    }
    h += '</div>';
  }
  h += '<table class="per">';
  for (const p of d.per) {
    const badges = (p.edited ? '<span class="badge ed">editada</span>' : '') + (p.stale ? '<span class="badge st" title="Valor sin recalcular: guarde una versión y recalcule">⟳</span>' : '');
    h += `<tr class="${p.edited ? 'edited' : ''}${p.present ? '' : ' absent'}" data-code="${p.code}">
      <td class="code"><i style="background:${p.color}"></i>${esc(AL(p.code))}${badges}</td>
      <td class="v" title="${esc(fmt(p.value))}">${esc(fmt(p.value))}</td>
      <td><input value="${esc(p.content ?? '')}" ${p.array || !p.present ? 'disabled' : ''} title="${p.array ? 'Fórmula matricial: editar en Excel' : 'Enter: aplicar solo a ' + AL(p.code)}"></td>
      <td class="acts"><button data-act="all" title="Copiar este contenido a todos los MdC del ámbito">⇉</button>${p.edited ? `<button data-act="orig" title="Restaurar el original de ${AL(p.code)}">↺</button>` : ''}</td></tr>`;
  }
  h += '</table>';
  h += `<div class="insp-foot"><button id="igualar" class="mini">Igualar ámbito al que veo (${AL(S.active)})</button></div>
    <p class="hint">Enter en una fila edita solo ese MdC. La barra ƒx aplica a los MdC marcados en «Editar en».</p>`;
  box.innerHTML = h;
  box.querySelectorAll('tr[data-code]').forEach(tr => {
    const code = tr.dataset.code, inp = tr.querySelector('input');
    inp.addEventListener('keydown', ev => {
      if (ev.key === 'Enter') { ev.preventDefault(); commit([{ addr: d.addr, texto: inp.value, ambito: [code] }], `Edición ${code} ${d.addr}`); }
      if (ev.key === 'Escape') { inp.blur(); $('#grid').focus(); }
    });
    tr.querySelectorAll('button').forEach(b => b.onclick = () => {
      const p = d.per.find(x => x.code === code);
      if (b.dataset.act === 'all') commit([{ addr: d.addr, texto: p.content == null ? '' : String(p.content), ambito: [...S.scope] }], `Copiar ${code} → ámbito ${d.addr}`);
      if (b.dataset.act === 'orig') commit([{ addr: d.addr, texto: p.original == null ? '' : String(p.original), ambito: [code] }], `Restaurar original ${code} ${d.addr}`);
    });
  });
  $('#igualar').onclick = () => {
    const p = d.per.find(x => x.code === S.active);
    commit([{ addr: d.addr, texto: p.content == null ? '' : String(p.content), ambito: [...S.scope] }], `Igualar a ${S.active} ${d.addr}`);
  };
}

/* ---------------------------------------------------------------- edición */
async function commit(cambios, label = '') {
  if (!cambios.length) return;
  if (cambios.some(c => !c.ambito.length)) { toast('Marque al menos un MdC en «Editar en».', true); return; }
  try {
    const r = await api('/api/editar', { method: 'POST', body: JSON.stringify({ sheet: S.sheet, label, cambios }) });
    if (!r.entrada) { toast('Sin cambios (el contenido ya era ese).'); return; }
    S.deshacer.push(r.entrada); if (S.deshacer.length > 100) S.deshacer.shift();
    S.rehacer = [];                                   // como Excel: una edición nueva borra lo que se podía rehacer
    const n = r.entrada.cells.length;
    toast(`✎ ${n} celda${n > 1 ? 's' : ''} actualizada${n > 1 ? 's' : ''} en ${ALS(new Set(r.entrada.cells.map(c => c.code)))}`);
    await afterEdit();
    if (r.sincronia && r.sincronia.length) mostrarSincronia(S.sheet, r.sincronia);
    if (r.anexo && r.anexo.hechos && r.anexo.hechos.length) toast(`Anexo del proyecto al día: ${r.anexo.hechos.map(x => `${AL(x.code)} (${x.lineas} líneas)`).join(', ')}`);
    marcarDependientes(S.active, S.sheet, [...new Set(r.entrada.cells.filter(c => c.code === S.active).map(c => c.addr))]);
  } catch (e) { toast(e.message, true); }
}
async function afterEdit() {
  const e = await loadEstado(); S.sheets = e.hojas;
  await openSheet(S.sheet, true);
}
$('#fx').addEventListener('keydown', ev => {
  if (ev.key === 'Enter') {
    ev.preventDefault();
    const [ra, rb, ca, cb] = selRange();
    const cambios = [];
    for (let v = ra; v <= rb; v++) for (let c = ca; c <= cb; c++) cambios.push({ addr: addrOf(v, c), texto: $('#fx').value, ambito: [...S.scope] });
    commit(cambios, `${$('#fx').value.slice(0, 40)} → ${addrOf(ra, ca)}${cambios.length > 1 ? ':' + addrOf(rb, cb) : ''}`);
    $('#grid').focus();
    selectCell(S.sel.vr + 1, S.sel.c);
  } else if (ev.key === 'Escape') {
    ev.preventDefault(); selectCell(S.sel.vr, S.sel.c, false); $('#grid').focus();
  }
});

/* ---------------------------------------------------------------- mouse y teclado en la grilla */
let dragging = false;
$('#layer').addEventListener('mousedown', ev => {
  const t = ev.target.closest('.c'); if (!t) return;
  $('#grid').focus();
  selectCell(+t.dataset.r, +t.dataset.c, false, ev.shiftKey);
  dragging = true; ev.preventDefault();
});
$('#layer').addEventListener('mousemove', ev => {
  const t = ev.target.closest('.c');
  if (dragging && t) { if (!S.anchor) S.anchor = { ...S.sel }; S.sel = { vr: +t.dataset.r, c: +t.dataset.c }; renderGrid(); }
  showTip(ev, t);
});
document.addEventListener('mouseup', () => { if (dragging) { dragging = false; loadInspector(); } });
$('#layer').addEventListener('mouseleave', () => { $('#tip').style.display = 'none'; });
$('#layer').addEventListener('dblclick', () => { $('#fx').focus(); });

function showTip(ev, t) {
  const tip = $('#tip');
  if (!t) { tip.style.display = 'none'; return; }
  const v = +t.dataset.r, c = +t.dataset.c, d = cellData(S.rowMap[v], c);
  if (!d || !(d.flags & 1)) { tip.style.display = 'none'; return; }
  let h = `<b>${addrOf(v, c)}</b> · distinta entre MdC<table>`;
  S.codes.forEach((code, i) => { h += `<tr><td><span class="sw" style="background:${color(code)}"></span>${code}</td><td style="text-align:right">${esc(fmt(d.vals[i]))}</td></tr>`; });
  tip.innerHTML = h + '</table>';
  const g = $('#grid').getBoundingClientRect();
  tip.style.display = 'block';
  tip.style.left = Math.min(ev.clientX - g.left + 14, g.width - tip.offsetWidth - 8) + 'px';
  tip.style.top = Math.min(ev.clientY - g.top + 16, g.height - tip.offsetHeight - 8) + 'px';
}

$('#grid').addEventListener('keydown', ev => {
  if (S.view !== 'hoja') return;
  const k = ev.key, sh = ev.shiftKey, ctrl = ev.ctrlKey || ev.metaKey;
  const page = Math.floor($('#body').clientHeight / ROWH) - 1;
  const mv = (dv, dc) => { ev.preventDefault(); selectCell(S.sel.vr + dv, S.sel.c + dc, true, sh); };
  if (k === 'ArrowDown') return mv(ctrl ? S.rowMap.length : 1, 0);
  if (k === 'ArrowUp') return mv(ctrl ? -S.rowMap.length : -1, 0);
  if (k === 'ArrowRight') return mv(0, 1);
  if (k === 'ArrowLeft') return mv(0, -1);
  if (k === 'PageDown') return mv(page, 0);
  if (k === 'PageUp') return mv(-page, 0);
  if (k === 'Tab') { ev.preventDefault(); return selectCell(S.sel.vr, S.sel.c + (sh ? -1 : 1)); }
  if (k === 'Enter') { ev.preventDefault(); return selectCell(S.sel.vr + (sh ? -1 : 1), S.sel.c); }
  if (k === 'Home') { ev.preventDefault(); return selectCell(ctrl ? 0 : S.sel.vr, 1); }
  if (k === 'F2') { ev.preventDefault(); const f = $('#fx'); f.focus(); f.setSelectionRange(f.value.length, f.value.length); return; }
  if (k === 'F8') { ev.preventDefault(); return jumpDiff(sh ? -1 : 1); }
  if (k === 'Delete' || k === 'Backspace') {
    ev.preventDefault();
    const [ra, rb, ca, cb] = selRange(); const n = (rb - ra + 1) * (cb - ca + 1);
    if (n > 30 && !confirm(`¿Vaciar ${n} celdas en ${[...S.scope].join(', ')}?`)) return;
    const cambios = [];
    for (let v = ra; v <= rb; v++) for (let c = ca; c <= cb; c++) cambios.push({ addr: addrOf(v, c), texto: '', ambito: [...S.scope] });
    return commit(cambios, `Vaciar ${addrOf(ra, ca)}${n > 1 ? ':' + addrOf(rb, cb) : ''}`);
  }
  if (ctrl && ev.altKey && (k === 'v' || k === 'V')) { ev.preventDefault(); return dialogoPegadoEspecial(); }
  if (ctrl && sh && (k === 'v' || k === 'V')) { S.pegarEspecial = true; return; }   // el evento «paste» abre el diálogo
  if (ctrl && (k === 'x' || k === 'X')) { ev.preventDefault(); return copySel(true); }
  if (ctrl && (k === 'c' || k === 'C')) { ev.preventDefault(); return copySel(); }
  if (k === 'Escape' && S.clip) { S.clip = null; renderGrid(); return; }
  if (ctrl && (k === 'y' || k === 'Y' || (sh && (k === 'z' || k === 'Z')))) { ev.preventDefault(); return rehacerUltimo(); }
  if (ctrl && (k === 'z' || k === 'Z')) { ev.preventDefault(); return deshacerUltimo(); }
  if (ctrl && k === '`') { ev.preventDefault(); $('#optFormulas').click(); return; }
  if (!ctrl && !ev.altKey && k.length === 1) { const f = $('#fx'); f.value = ''; f.focus(); }
});
/* Copiar, cortar y pegar como en Excel:
   - Ctrl+C copia el rango (contenido del MdC que se ve); pegado dentro de la app, las fórmulas ajustan sus
     referencias relativas a la celda destino (como Excel).
   - Ctrl+X corta: al pegar, el contenido se mueve (fórmulas sin ajustar, como Excel) y el origen queda vacío.
     OJO: en este modelo las hojas se leen por posición (LS ← Dimensionamiento); las fórmulas que leían el origen
     NO se redirigen al destino (se avisa antes de mover si hay alguna).
   - Pegar desde Excel u otra app: valores en formato español (1.234,56 · 25% · S/ 1.234) y celdas entre comillas.
   - Si se seleccionó un rango mayor, el bloque copiado se repite para llenarlo (1 celda → todo el rango).
   - Pegado especial (Ctrl+Alt+V o clic derecho): solo valores, transponer, saltar blancos y operaciones
     (sumar, restar, multiplicar, dividir) sobre lo que ya hay en el destino.
   - Ctrl+Z deshace la última edición hecha en esta sesión. */
S.clip = null; S.deshacer = []; S.rehacer = [];
function copySel(cortar = false) {
  const [ra, rb, ca, cb] = selRange(); const lines = [], celdas = [];
  const ia = idxOf(S.active);
  for (let v = ra; v <= rb; v++) {
    const row = [], rowC = [];
    for (let c = ca; c <= cb; c++) {
      const d = cellData(S.rowMap[v], c);
      const t = d && d.content != null ? String(d.content) : '';
      const val = d && d.vals ? d.vals[ia] : null;
      row.push(/[\t\n"]/.test(t) ? '"' + t.replace(/"/g, '""') + '"' : t);
      rowC.push({ texto: t, valor: val ?? (t.startsWith('=') ? null : (d ? d.content : null)), origen: colName(c) + S.rowMap[v] });
    }
    lines.push(row.join('\t')); celdas.push(rowC);
  }
  const text = lines.join('\n');
  S.clip = { text, celdas, sheet: S.sheet, code: S.active, cortar, filas: [S.rowMap[ra], S.rowMap[rb]], cols: [ca, cb],
    rango: `${addrOf(ra, ca)}:${addrOf(rb, cb)}` };
  const n = (rb - ra + 1) * (cb - ca + 1);
  const fin = () => toast(`${cortar ? 'Cortadas' : 'Copiadas'} ${n} celdas de ${AL(S.active)} (${S.clip.rango}). Ctrl+V para pegar${cortar ? ' (se moverán)' : ''}.`);
  renderGrid();
  try { navigator.clipboard.writeText(text).then(fin, fin); } catch (e) { fin(); }
}
function leerTSV(text) {
  // TSV de Excel: celdas con tabulador/salto/comillas van entre comillas dobles
  const rows = [[]]; let cur = '', q = false;
  text = text.replace(/\r\n?/g, '\n');
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; }
      else cur += ch;
    } else if (ch === '"' && cur === '') q = true;
    else if (ch === '\t') { rows[rows.length - 1].push(cur); cur = ''; }
    else if (ch === '\n') { rows[rows.length - 1].push(cur); cur = ''; rows.push([]); }
    else cur += ch;
  }
  rows[rows.length - 1].push(cur);
  if (rows.length > 1 && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === '') rows.pop();
  return rows;
}
function limpiarPegado(t) {
  // montos de Excel con moneda o contables: «S/ 1.234,56», «$ 1,234.56», «(1.234)»
  let x = t.trim();
  const m = x.match(/^\(?\s*(?:S\/|US\$|\$|€|PEN|USD|EUR)?\s*(-?[\d.,]+\s*%?)\s*\)?$/);
  if (m && /\d/.test(m[1]) && x !== m[1]) return (/^\(.*\)$/.test(x) ? '-' : '') + m[1].trim();
  return t;
}
function numPegado(t) {
  // número de un texto pegado (para operaciones): «1.234,56», «5%», «1,05»
  if (typeof t === 'number') return t;
  let x = limpiarPegado(String(t ?? '')).replace(/\s/g, ''); const pct = x.endsWith('%'); if (pct) x = x.slice(0, -1);
  if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(x)) x = x.replace(/\./g, '').replace(',', '.');
  else if (/^-?\d+,\d+$/.test(x)) x = x.replace(',', '.');
  else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(x)) x = x.replace(/,/g, '');
  const n = Number(x); return x !== '' && isFinite(n) ? (pct ? n / 100 : n) : null;
}
function bloqueDe(text) {
  const interno = !!(S.clip && S.clip.text === text.replace(/\r\n?/g, '\n').replace(/\n$/, ''));
  return { interno, bloque: interno ? S.clip.celdas : leerTSV(text).map(r => r.map(t => ({ texto: limpiarPegado(t), valor: limpiarPegado(t) }))) };
}
async function pegar(text, op = {}) {
  // op: { valores, transponer, saltarBlancos, operacion: 'sumar'|'restar'|'multiplicar'|'dividir' }
  let { interno, bloque } = bloqueDe(text);
  const cortar = interno && S.clip.cortar;
  if (op.transponer) bloque = bloque[0].map((_, j) => bloque.map(r => r[j]));
  const h = bloque.length, w = Math.max(...bloque.map(r => r.length));
  const [ra, rb, ca, cb] = selRange();
  const selH = rb - ra + 1, selW = cb - ca + 1;
  // como Excel: si la selección es múltiplo del bloque, se repite; si no, se pega una vez desde la celda activa
  const repH = !cortar && selH > 1 && selH % h === 0 ? selH / h : 1, repW = !cortar && selW > 1 && selW % w === 0 ? selW / w : 1;
  const r0 = S.rowMap[ra], cambios = [], destino = new Set();
  for (let ti = 0; ti < repH; ti++) for (let tj = 0; tj < repW; tj++)
    bloque.forEach((row, i) => row.forEach((cel, j) => {
      if (!cel) return;
      const addr = colName(ca + tj * w + j) + (r0 + ti * h + i);
      const vacio = cel.texto === '' || cel.texto == null;
      if (op.saltarBlancos && vacio) return;
      const ch = { addr, ambito: [...S.scope], hoja: S.sheet };
      if (op.operacion) {
        const x = numPegado(cel.valor ?? cel.texto);
        if (x == null) return;                                         // texto o vacío: no opera (como Excel)
        Object.assign(ch, { operacion: op.operacion, operando: x });
      } else if (op.valores) {
        if (interno) ch.contenido = cel.valor ?? null; else ch.texto = cel.texto;
      } else {
        ch.texto = cel.texto;
        if (!cortar && cel.origen && String(cel.texto).startsWith('=')) ch.origen = cel.origen;   // ajustar referencias
      }
      destino.add(S.sheet + '!' + addr);
      cambios.push(ch);
    }));
  if (!cambios.length) return toast('Nada que pegar con esas opciones.');
  if (cortar) {                                    // mover: vaciar el origen (lo que no quedó bajo el destino)
    const [f0, f1] = S.clip.filas, [c0, c1] = S.clip.cols;
    const orig = [];
    for (let r = f0; r <= f1; r++) for (let c = c0; c <= c1; c++) {
      const a = colName(c) + r;
      if (!destino.has(S.clip.sheet + '!' + a)) orig.push(a);
    }
    try {
      const dep = await api('/api/dependencias', { method: 'POST', body: JSON.stringify({ code: S.clip.code, sheet: S.clip.sheet, celdas: orig.slice(0, 200) }) });
      if (dep.total && !confirm(`Hay ${dep.total} fórmula(s) que leen las celdas que se mueven (p. ej. ${dep.por_hoja.slice(0, 3).map(x => x[0]).join(', ')}).\n\nEn este modelo las hojas se leen por posición: esas fórmulas seguirán leyendo ${S.clip.sheet}!${S.clip.rango}, que quedará vacío (no se redirigen como en Excel).\n\n¿Mover igual?`)) return;
    } catch (e) { /* sin grafo: se mueve igual */ }
    for (const a of orig) cambios.push({ addr: a, texto: '', ambito: [...S.scope], hoja: S.clip.sheet });
  }
  if (cambios.length > 500 && !confirm(`¿Pegar ${cambios.length} celdas en ${ALS(S.scope)}?`)) return;
  const tipo = op.operacion ? `${op.operacion} ` : op.valores ? 'valores ' : '';
  await commit(cambios, `${cortar ? 'Mover' : 'Pegar ' + tipo}${h}×${w}${repH * repW > 1 ? ` ×${repH * repW}` : ''}${op.transponer ? ' transpuesto' : ''} → ${colName(ca)}${r0}${interno ? ` (desde ${S.clip.sheet === S.sheet ? '' : S.clip.sheet + '!'}${S.clip.rango})` : ''}`);
  if (cortar) { S.clip = null; renderGrid(); }
}
document.addEventListener('paste', ev => {
  if (S.view !== 'hoja' || document.activeElement !== $('#grid')) return;
  const text = (ev.clipboardData || window.clipboardData).getData('text');
  if (!text) return;
  ev.preventDefault();
  if (S.pegarEspecial) { S.pegarEspecial = false; return dialogoPegadoEspecial(text); }
  pegar(text);
});
async function textoPortapapeles() {
  try { const t = await navigator.clipboard.readText(); if (t) return t; } catch (e) { }
  return S.clip ? S.clip.text : '';
}
async function dialogoPegadoEspecial(text) {
  text = text ?? await textoPortapapeles();
  if (!text) return toast('El portapapeles está vacío (copie algo con Ctrl+C).', true);
  const { interno, bloque } = bloqueDe(text);
  const box = $('#pegarBox');
  box.innerHTML = `<h2>Pegado especial <span class="sub">${bloque.length}×${Math.max(...bloque.map(r => r.length))} ${interno ? `desde ${S.clip.sheet}!${S.clip.rango}` : 'desde otra app'} → ${colName(selRange()[2])}${S.rowMap[selRange()[0]]} en ${ALS(S.scope)}</span></h2>
    <div class="pe-grid">
      <fieldset><legend>Pegar</legend>
        <label><input type="radio" name="peQue" value="todo" checked> Todo (fórmulas, ajustadas a la celda destino)</label>
        <label><input type="radio" name="peQue" value="valores"> Solo valores${interno ? ` (los que muestra ${AL(S.clip.code)})` : ''}</label>
      </fieldset>
      <fieldset><legend>Operación con lo que ya hay en el destino</legend>
        <label><input type="radio" name="peOp" value="" checked> Ninguna</label>
        <label><input type="radio" name="peOp" value="sumar"> Sumar</label>
        <label><input type="radio" name="peOp" value="restar"> Restar</label>
        <label><input type="radio" name="peOp" value="multiplicar"> Multiplicar <span class="hint">(p. ej. copiar 1,05 y multiplicar sueldos)</span></label>
        <label><input type="radio" name="peOp" value="dividir"> Dividir</label>
      </fieldset>
    </div>
    <label class="tog"><input type="checkbox" id="peBlancos"> Saltar celdas en blanco (no pisa el destino)</label>
    <label class="tog"><input type="checkbox" id="peTransp"> Transponer (filas ↔ columnas)</label>
    <p class="hint">Con operación: en un número se aplica directo; en una fórmula queda =(fórmula)×valor; el texto no cambia; una celda vacía cuenta como 0.</p>
    <div class="acc"><button class="primary" id="peOk">Pegar</button><button id="peNo">Cancelar</button></div>`;
  $('#pegarModal').hidden = false;
  const cerrar = () => { $('#pegarModal').hidden = true; $('#grid').focus(); };
  $('#peNo').onclick = cerrar;
  $('#pegarModal').onclick = e => { if (e.target.id === 'pegarModal') cerrar(); };
  $('#peOk').onclick = () => {
    const op = { valores: box.querySelector('[name=peQue]:checked').value === 'valores', operacion: box.querySelector('[name=peOp]:checked').value || null,
      saltarBlancos: $('#peBlancos').checked, transponer: $('#peTransp').checked };
    cerrar(); pegar(text, op);
  };
  $('#peOk').focus();
}
/* menú con clic derecho en la grilla */
function menuGrilla(ev) {
  if (S.view !== 'hoja') return;
  ev.preventDefault();
  const m = $('#ctxMenu');
  m.innerHTML = `<button data-a="cortar">✂ Cortar <kbd>Ctrl+X</kbd></button><button data-a="copiar">⧉ Copiar <kbd>Ctrl+C</kbd></button>
    <button data-a="pegar">📋 Pegar <kbd>Ctrl+V</kbd></button><button data-a="especial">📋 Pegado especial… <kbd>Ctrl+Alt+V</kbd></button>
    <hr><button data-a="vaciar">Vaciar <kbd>Supr</kbd></button><button data-a="deshacer"${S.deshacer.length ? '' : ' disabled'}>↶ Deshacer <kbd>Ctrl+Z</kbd></button><button data-a="rehacer"${S.rehacer.length ? '' : ' disabled'}>↷ Rehacer <kbd>Ctrl+Y</kbd></button>`;
  m.style.left = Math.min(ev.clientX, innerWidth - 240) + 'px'; m.style.top = Math.min(ev.clientY, innerHeight - 230) + 'px';
  m.hidden = false;
  m.onclick = async e => {
    const a = e.target.closest('[data-a]')?.dataset.a; if (!a) return;
    m.hidden = true; $('#grid').focus();
    if (a === 'cortar') copySel(true); else if (a === 'copiar') copySel();
    else if (a === 'pegar') { const t = await textoPortapapeles(); if (t) pegar(t); else toast('El portapapeles está vacío.', true); }
    else if (a === 'especial') dialogoPegadoEspecial();
    else if (a === 'vaciar') $('#grid').dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', bubbles: true }));
    else if (a === 'deshacer') deshacerUltimo();
    else if (a === 'rehacer') rehacerUltimo();
  };
}
document.addEventListener('click', e => { if (!e.target.closest('#ctxMenu')) $('#ctxMenu').hidden = true; });
$('#grid').addEventListener('contextmenu', ev => {
  // clic derecho fuera de la selección: selecciona esa celda primero
  const t = ev.target.closest('[data-r]');
  if (t) { const [ra, rb, ca, cb] = selRange(), v = +t.dataset.r, c = +t.dataset.c; if (v < ra || v > rb || c < ca || c > cb) selectCell(v, c, false); }
  menuGrilla(ev);
});
async function deshacerUltimo() {
  const e = S.deshacer.pop();
  if (!e) return toast('No hay ediciones de esta sesión para deshacer (el Registro tiene todas).');
  try {
    await api(`/api/registro/${e.id}/revertir`, { method: 'POST' });
    S.rehacer.push(e);
    toast(`↶ Deshecho: ${e.label || e.id} (${e.cells.length} celda${e.cells.length > 1 ? 's' : ''}) · Ctrl+Y para rehacer`);
    await afterEdit();
  } catch (err) { S.deshacer.push(e); toast(err.message, true); }
}
async function rehacerUltimo() {
  const e = S.rehacer.pop();
  if (!e) return toast('No hay nada que rehacer.');
  try {
    const r = await api('/api/registro/rehacer', { method: 'POST', body: JSON.stringify({ entrada: e }) });
    S.deshacer.push(r.entrada);
    toast(`↷ Rehecho: ${e.label || e.id} (${e.cells.length} celda${e.cells.length > 1 ? 's' : ''})`);
    await afterEdit();
  } catch (err) { S.rehacer = []; toast(err.message, true); }
}
function jumpDiff(dir) {
  if (!S.diffCells.length) return toast('Esta hoja no tiene diferencias entre MdC.');
  const cur = [S.rowMap[S.sel.vr], S.sel.c];
  const key = a => { const [c, r] = splitAddr(a); return r * 100000 + c; };
  const ck = cur[0] * 100000 + cur[1];
  let target;
  if (dir > 0) target = S.diffCells.find(a => key(a) > ck) || S.diffCells[0];
  else target = [...S.diffCells].reverse().find(a => key(a) < ck) || S.diffCells[S.diffCells.length - 1];
  goTo(target);
}
function goTo(addr) {
  const [c, r] = splitAddr(addr);
  if (!S.rowIndex.has(r)) { S.diffOnly = false; $('#optDiff').checked = false; buildRowMap(); }
  selectCell(S.rowIndex.get(r), c, true);
  $('#grid').focus();
}
$('#nextDiff').onclick = () => jumpDiff(1);
$('#prevDiff').onclick = () => jumpDiff(-1);

/* ---------------------------------------------------------------- vistas */
document.querySelectorAll('.views button').forEach(b => b.onclick = () => setView(b.dataset.view));
function setView(v) {
  S.view = v;
  document.querySelectorAll('.views button').forEach(b => b.classList.toggle('on', b.dataset.view === v));
  for (const k of ['hoja', 'panel', 'sim', 'archivos', 'libro', 'anexo', 'traz', 'comparar']) $(`#${k}View`).hidden = v !== k;
  $('#hojaView').style.display = v === 'hoja' ? 'flex' : 'none';
  renderView(v);
}
function renderView(v) {
  if (v === 'panel') renderPanel(); else if (v === 'sim') renderSim(); else if (v === 'archivos') renderArchivos();
  else if (v === 'libro') renderLibro(); else if (v === 'anexo') renderAnexo(); else if (v === 'traz') renderTraz();
  else if (v === 'comparar') renderComparar();
  else { renderGrid(); }
}
$('#btnRegistro').onclick = async () => { setView('panel'); setTimeout(() => $('#registro')?.scrollIntoView({ behavior: 'smooth' }), 300); };
$('#btnGuardar').onclick = async () => {
  const pend = Object.values(S.estado.pendientes || {}).reduce((a, p) => a + p.sin_guardar, 0);
  if (!confirm(`Se escribirá una copia de cada MdC en workspace/salida con los cambios del registro${pend ? ` (${pend} celdas sin guardar)` : ''}. Los originales no se modifican. ¿Continuar?`)) return;
  try {
    $('#btnGuardar').disabled = true; toast('Guardando versión…');
    const r = await api('/api/guardar', { method: 'POST', body: JSON.stringify({}) });
    toast(`Versión ${r.version.id} guardada en ${r.version.dir}`);
    await refreshAll();
  } catch (e) { toast(e.message, true); } finally { $('#btnGuardar').disabled = false; }
};
$('#btnRecalc').onclick = async () => {
  if (!confirm('Recalcular la última versión guardada con LibreOffice (≈1-2 min por MdC). Puede seguir trabajando mientras tanto. ¿Continuar?')) return;
  try { await api('/api/recalcular', { method: 'POST', body: JSON.stringify({}) }); toast('Recalculo iniciado…'); loadEstado(); }
  catch (e) { toast(e.message, true); }
};

/* ---------------------------------------------------------------- panel de observabilidad */
async function renderPanel() {
  const box = $('#panelView');
  box.innerHTML = '<div class="empty">Cargando panel…</div>';
  const p = await api('/api/panel');
  const ai = idxOf(S.active);
  const hdr = S.codes.map(c => `<th class="${c === S.active ? 'act' : ''}"><span class="sw" style="background:${color(c)}"></span>${AL(c)}</th>`).join('');
  let h = '<div class="pgrid">';
  // tarjetas de MdC
  h += `<div class="card span12"><h2>MdC en el espacio de trabajo <span class="sub">clic = comparar contra ese MdC · celdas distintas = diferencias de contenido vs el MdC seleccionado</span></h2><div class="mcards">`;
  for (const m of S.mdcs) {
    const i = idxOf(m.code), pend = p.pendientes[m.code] || { celdas: 0, sin_guardar: 0 };
    const vr = p.versiones.length ? p.versiones[p.versiones.length - 1] : null;
    const estado = vr && vr.recalc && vr.recalc[m.code] ? `recalculado ${vr.id}` : vr ? `guardado ${vr.id}` : 'original';
    h += `<div class="mc${m.code === S.active ? ' on' : ''}" data-code="${m.code}" style="border-top-color:${m.color}">
      <div class="t" style="color:${m.color}">${esc(AL(m.code))}</div><div class="nm">${esc(m.name)}</div>
      <div class="kv"><span>Celdas distintas vs ${AL(S.active)}</span><span>${m.code === S.active ? '—' : NF0.format(p.matriz[ai][i])}</span></div>
      <div class="kv"><span>Celdas editadas</span><span>${pend.celdas}${pend.sin_guardar ? ` <small style="color:#b45309">(${pend.sin_guardar} sin guardar)</small>` : ''}</span></div>
      <div class="kv"><span>Valores</span><span>${estado}</span></div>
      <div class="file">${esc(m.file)}</div></div>`;
  }
  h += '</div></div>';
  // indicadores
  h += `<div class="card span7"><h2>Indicadores clave <span class="sub">Δ vs ${AL(S.active)} · ⟳ = sin recalcular · clic = ir a la celda</span></h2><div class="scroll"><table class="t"><tr><th>Indicador</th>${hdr}</tr>`;
  for (const it of p.indicadores) {
    const base = it.values[ai];
    h += `<tr><td class="lab">${esc(it.label)}<small>${esc(it.sheet)}!${it.cell}</small></td>`;
    it.values.forEach((v, i) => {
      let delta = '';
      if (i !== ai && typeof v === 'number' && typeof base === 'number' && base !== 0 && Math.abs(v / base - 1) > 1e-9) delta = `<small>${(v / base - 1 > 0 ? '+' : '')}${PCT.format(v / base - 1)}</small>`;
      h += `<td class="hot${i === ai ? ' act' : ''}" data-go="${esc(it.sheet)}|${it.cell}">${it.stale[i] ? '⟳ ' : ''}${fmtInd(v, it.fmt)}${delta}</td>`;
    });
    h += '</tr>';
  }
  h += '</table></div></div>';
  // hallazgos
  h += `<div class="card span5"><h2>Hallazgos <span class="sub">detectados al comparar</span></h2>`;
  if (!p.hallazgos.length) h += '<div class="empty">Sin hallazgos.</div>';
  for (const f of p.hallazgos) {
    h += `<div class="find ${f.nivel}"><div class="tt">${esc(f.titulo)}</div><div class="dd">${esc(f.detalle)}</div>`;
    if (f.accion || f.estado) {
      h += '<div class="aa">';
      if (f.accion && f.accion.tipo === 'realinear') h += `<button class="mini" data-fix="${f.accion.code}|${f.accion.ref}">${esc(f.accion.texto)}</button>`;
      if (f.accion && f.accion.tipo === 'ir') h += `<button class="mini" data-go="${esc(f.accion.sheet)}|${f.accion.addr}">${esc(f.accion.texto)}</button>`;
      if (f.estado) h += `<span class="est">${esc(f.estado)}</span>`;
      h += '</div>';
    }
    h += '</div>';
  }
  h += '</div>';
  // tarifas
  h += `<div class="card span12"><h2>${esc(p.tarifas.title)} <span class="sub">color = más caro (rojo) / más barato (verde) que ${AL(S.active)}</span></h2><div class="scroll"><table class="t"><tr><th>ID</th><th style="text-align:left">Perfil / concepto</th>${hdr}</tr>`;
  for (const r of p.tarifas.rows) {
    const base = r.values[ai];
    h += `<tr><td>${esc(r.id ?? '')}</td><td class="lab">${esc(r.label)}</td>`;
    r.values.forEach((v, i) => {
      let style = '', delta = '';
      if (i !== ai && typeof v === 'number' && typeof base === 'number' && base) {
        const d = v / base - 1;
        if (Math.abs(d) > 1e-6) {
          const a = Math.min(0.55, Math.abs(d) * 2.2 + 0.08);
          style = `background:${d > 0 ? `rgba(220,38,38,${a})` : `rgba(22,163,74,${a})`}`;
          delta = `<small>${d > 0 ? '+' : ''}${PCT.format(d)}</small>`;
        }
      }
      h += `<td class="hot${i === ai ? ' act' : ''}" style="${style}" data-go="${esc(p.tarifas.sheet)}|${p.tarifas.col}${r.row}">${r.stale[i] ? '⟳ ' : ''}${fmtInd(v)}${delta}</td>`;
    });
    h += '</tr>';
  }
  h += '</table></div></div>';
  // dónde difieren
  const hs = p.hojas.filter(s => s.n_diff || s.n_edit).sort((a, b) => b.n_diff - a.n_diff);
  const mx = Math.max(1, ...hs.map(s => s.n_diff));
  h += `<div class="card span6"><h2>Dónde difieren los MdC <span class="sub">celdas distintas por hoja · verde = editadas · clic = abrir solo diferencias</span></h2><div class="bars">`;
  if (!hs.length) h += '<div class="empty">Todos los MdC son idénticos.</div>';
  for (const s of hs) h += `<div class="b" data-sheet="${esc(s.sheet)}"><span class="lab2">${esc(s.sheet)}${s.present.length < S.codes.length ? ` <small style="color:#6366f1">(${s.present.join(', ')})</small>` : ''}</span>
    <div class="track"><div class="fill" style="width:${100 * s.n_diff / mx}%"></div><div class="fill e" style="width:${Math.min(100, 100 * s.n_edit / mx)}%"></div></div>
    <span class="num">${NF0.format(s.n_diff)}${s.n_edit ? ` · ✎${s.n_edit}` : ''}</span></div>`;
  h += '</div></div>';
  // matriz
  const mmax = Math.max(1, ...p.matriz.flat());
  h += `<div class="card span6"><h2>Matriz de similitud <span class="sub">n° de celdas con contenido distinto entre cada par (originales)</span></h2><table class="t mx"><tr><th></th>${hdr}</tr>`;
  p.matriz.forEach((row, i) => {
    h += `<tr><td><b style="color:${color(S.codes[i])}">${AL(S.codes[i])}</b></td>`;
    row.forEach((v, j) => { const a = i === j ? 0 : 0.08 + 0.6 * v / mmax; h += `<td style="background:rgba(245,158,11,${a})">${i === j ? '—' : NF0.format(v)}</td>`; });
    h += '</tr>';
  });
  h += '</table><p class="hint">Excluye diferencias de formato. El nº de vínculo externo ([22]/[23]) y «=1975.24» vs 1975.24 no cuentan como diferencia.</p></div>';
  // versiones + registro
  const reg = await api('/api/registro');
  h += `<div class="card span12" id="registro"><h2>Registro de cambios y versiones <span class="sub">${reg.total} cambios · los originales no se tocan; cada versión es una copia en workspace/salida</span>
    <a href="/api/registro.csv" style="margin-left:auto;font-size:12px">Exportar CSV</a></h2>`;
  if (p.versiones.length) {
    h += '<div style="margin-bottom:10px;font-size:12px">' + p.versiones.slice().reverse().map(v => `<div>💾 <b>${v.id}</b> · ${v.entries.length} cambios · ${v.recalc ? '✅ recalculado ' + (v.recalc_ts || '') : 'sin recalcular'} · <code>${esc(v.dir)}</code></div>`).join('') + '</div>';
  }
  if (!reg.entradas.length) h += '<div class="empty">Aún no hay cambios. Edite celdas en la vista Hojas.</div>';
  else {
    h += '<div class="scroll"><table class="t reg"><tr><th>Fecha</th><th style="text-align:left">Descripción</th><th style="text-align:left">Celdas</th><th style="text-align:left">MdC</th><th></th></tr>';
    for (const e of reg.entradas) {
      const codes = [...new Set(e.cells.map(c => c.code))];
      const cells = [...new Set(e.cells.map(c => `${c.sheet}!${c.addr}`))];
      const ex = e.cells[0];
      h += `<tr><td>${esc(e.ts.replace('T', ' '))}</td><td class="lab">${esc(e.label || '')}<small>${esc(String(ex.before ?? '∅'))} → ${esc(String(ex.after ?? '∅'))}</small></td>
        <td class="lab" style="text-align:left">${cells.length > 3 ? `${esc(cells[0])} … (${cells.length})` : cells.map(c => `<a href="#" data-go="${esc(c.replace('!', '|'))}">${esc(c)}</a>`).join(', ')}</td>
        <td style="text-align:left">${codes.map(c => `<span class="pill" style="background:${color(c)}">${AL(c)}</span>`).join('')}</td>
        <td><button class="mini" data-rev="${e.id}" title="Deshacer este cambio">Deshacer</button></td></tr>`;
    }
    h += '</table></div>';
  }
  h += '</div></div>';
  box.innerHTML = h;
  // eventos
  box.querySelectorAll('.mc').forEach(x => x.onclick = () => setActive(x.dataset.code));
  box.querySelectorAll('[data-go]').forEach(x => x.onclick = ev => { ev.preventDefault(); const [s, a] = x.dataset.go.split('|'); openAt(s, a); });
  box.querySelectorAll('.b[data-sheet]').forEach(x => x.onclick = async () => {
    setView('hoja'); S.diffOnly = true; $('#optDiff').checked = true; await openSheet(x.dataset.sheet);
    if (S.diffCells.length) goTo(S.diffCells[0]);
  });
  box.querySelectorAll('[data-rev]').forEach(x => x.onclick = async () => {
    await api(`/api/registro/${x.dataset.rev}/revertir`, { method: 'POST' }); toast('Cambio deshecho'); await refreshAll();
  });
  box.querySelectorAll('[data-fix]').forEach(x => x.onclick = async () => {
    const [code, ref] = x.dataset.fix.split('|');
    if (!confirm(`Se registrarán cambios en Dimensionamiento de ${code} para moverlo al layout estándar (etiquetas M:P tomadas de ${ref}). Podrá deshacerlos desde el registro. ¿Continuar?`)) return;
    const r = await api('/api/corregir/realinear', { method: 'POST', body: JSON.stringify({ code, ref }) });
    toast(`Registradas ${r.entrada ? r.entrada.cells.length : 0} celdas para ${AL(code)}`); await refreshAll();
  });
}
async function openAt(sheet, addr, code) {
  if (code && S.codes.includes(code) && code !== S.active) setActive(code);
  setView('hoja');
  if (S.sheet !== sheet) await openSheet(sheet);
  goTo(addr);
}

/* ---------------------------------------------------------------- inicio */
boot().catch(e => { $('#loadMsg').textContent = 'Error: ' + e.message; });

/* ---------------------------------------------------------------- color y comentario de la celda (inspector) */
const PALETA = ['#fff2cc', '#fce4d6', '#e2efda', '#ddebf7', '#ede7f6', '#f8cbad', '#ffc7ce', '#c6efce'];
function pintarNotaInsp(addr) {
  const box = $('#insp'); if (!box || !S.sheet) return;
  const cm = S.fmt.comentarios[addr], nt = S.fmt.notas[addr] || {}, ex = S.fmt.excel[addr];
  const [ra, rb, ca, cb] = selRange(), n = (rb - ra + 1) * (cb - ca + 1);
  const div = el('div', { className: 'notabox' });
  const dep = el('div', { className: 'notabox' });
  dep.innerHTML = `<h4>Lo ligado <span class="sub">${n > 1 ? n + ' celdas' : addr}</span></h4><button class="mini" id="btnDep">¿Qué depende de esta celda?</button><div id="depRes"></div>`;
  box.appendChild(dep);
  $('#btnDep').onclick = verDependientes;
  div.innerHTML = `<h4>Color y comentario <span class="sub">${n > 1 ? n + ' celdas seleccionadas' : addr}</span></h4>
    ${ex && ex[0] ? `<div class="hint">Color de Excel: <span class="sw2" style="background:#${ex[0]}"></span> #${ex[0]}${(S.fmt.por_regla || []).includes(addr) ? ' · <b>por formato condicional</b> (cambia con el valor)' : ''}</div>` : ''}
    ${cm ? `<div class="cmx"><b>Comentario de Excel${cm.autor ? ' · ' + esc(cm.autor) : ''}</b><div>${esc(cm.texto).replace(/\n/g, '<br>')}</div></div>` : ''}
    <div class="pal">${PALETA.map(c => `<button class="swb${nt.color === c ? ' on' : ''}" data-col="${c}" style="background:${c}" title="Pintar ${c}"></button>`).join('')}
      <input type="color" id="colLibre" value="${nt.color || '#ffff00'}" title="Otro color"><button class="mini" data-col="">Quitar color</button></div>
    <textarea id="notaTxt" rows="3" placeholder="Comentario propio (p. ej. «regla de BBVA: no tocar», «cambiado el 02-12»)">${esc(nt.nota || '')}</textarea>
    <div class="acc"><button class="mini primary" id="notaGuardar">Guardar comentario</button>
      <label class="tog"><input type="checkbox" id="notaAmbito"> en todo el ámbito «Editar en»</label>
      <a class="hint" href="/api/notas.csv">Exportar notas (CSV)</a></div>
    <p class="hint">Los colores y comentarios propios se guardan en el proyecto (no modifican los xlsx). ${S.verColores ? '' : 'Los colores de Excel están ocultos (casilla abajo).'}</p>`;
  box.appendChild(div);
  const celdas = () => { const out = []; for (let v = ra; v <= rb; v++) for (let c = ca; c <= cb; c++) out.push(addrOf(v, c)); return out; };
  const claves = () => $('#notaAmbito').checked ? [...S.scope] : [S.active];
  const enviar = async cuerpo => {
    try {
      await api('/api/notas', { method: 'POST', body: JSON.stringify({ claves: claves(), sheet: S.sheet, celdas: celdas(), ...cuerpo }) });
      await loadFmt(); loadInspector();
    } catch (e) { toast(e.message, true); }
  };
  div.querySelectorAll('[data-col]').forEach(b => b.onclick = () => enviar({ color: b.dataset.col }));
  $('#colLibre').onchange = e => enviar({ color: e.target.value });
  $('#notaGuardar').onclick = () => enviar({ nota: $('#notaTxt').value });
  $('#notaTxt').addEventListener('keydown', e => e.stopPropagation());
}

/* ---------------------------------------------------------------- lo ligado: dependencias e impacto */
async function marcarDependientes(code, sheet, celdas, silencioso = false) {
  if (!celdas || !celdas.length) return;
  try {
    const r = await api('/api/dependencias', { method: 'POST', body: JSON.stringify({ code, sheet, celdas: celdas.slice(0, 200), hoja_vista: S.sheet }) });
    if (code !== S.active) return;
    S.pendOrigen = { code, sheet, celdas };
    S.pend = new Set(r.en_hoja[S.sheet] || []);
    renderGrid();
    if (!silencioso && r.total) {
      const auto = S.estado && S.estado.libreoffice;
      toast(`${celdas.length > 1 ? celdas.length + ' celdas alimentan' : celdas[0] + ' alimenta'} ${NF0.format(r.total)}${r.cortado ? '+' : ''} celdas de ${AL(code)}`
        + (r.anexo.length ? ` · ${r.anexo.length} líneas del Anexo` : '') + (r.claves.includes('PRICING!H27') ? ' · el precio total' : '')
        + (auto ? ' · recalculando en segundo plano…' : ''));
    }
  } catch (e) { /* informativo */ }
}
async function verDependientes() {
  const [ra, rb, ca, cb] = selRange(), celdas = [];
  for (let v = ra; v <= rb; v++) for (let c = ca; c <= cb; c++) celdas.push(addrOf(v, c));
  const box = $('#depRes'); if (!box) return;
  box.innerHTML = '<div class="hint">Buscando… (la primera vez arma el mapa de fórmulas del MdC, ≈ 20 s)</div>';
  try {
    const r = await api('/api/dependencias', { method: 'POST', body: JSON.stringify({ code: S.active, sheet: S.sheet, celdas: celdas.slice(0, 200), hoja_vista: S.sheet }) });
    S.pend = new Set(r.en_hoja[S.sheet] || []); renderGrid();
    box.innerHTML = r.total ? `<div><b>${NF0.format(r.total)}${r.cortado ? '+' : ''}</b> celdas dependen de ${celdas.length > 1 ? 'la selección' : celdas[0]} en ${esc(AL(S.active))} (por fórmulas; puede incluir celdas que no cambien de valor).</div>
      ${r.claves.length ? `<div class="hint">Llega a: ${r.claves.map(esc).join(', ')}</div>` : ''}
      <table class="t"><tr><th>Hoja</th><th>Celdas</th></tr>${r.por_hoja.slice(0, 10).map(([h, n, ej]) => `<tr><td><a href="#" data-dep="${esc(h)}|${esc(ej[0])}">${esc(h)}</a></td><td>${NF0.format(n)}</td></tr>`).join('')}</table>
      ${r.anexo.length ? `<div class="hint" style="margin-top:6px"><b>Líneas del Anexo dentro del MdC (${r.anexo.length}):</b> ${r.anexo.slice(0, 14).map(a => `${esc(a[0].slice(0, 2))} ${esc(a[2])}`).join(' · ')}${r.anexo.length > 14 ? ' …' : ''}</div>` : '<div class="hint">No llega a las líneas del Anexo.</div>'}
      ${r.dinamicas ? '<div class="hint">El MdC tiene fórmulas con INDIRECT/OFFSET: esas dependencias no se siguen.</div>' : ''}
      <div class="hint">En la grilla quedan marcadas con borde violeta. Lo exacto (qué valores cambian) se ve al terminar el recálculo.</div>`
      : `<div class="hint">Ninguna fórmula de ${esc(AL(S.active))} usa ${celdas.length > 1 ? 'esta selección' : celdas[0]}.</div>`;
    box.querySelectorAll('[data-dep]').forEach(a => a.onclick = ev => { ev.preventDefault(); const [h, x] = a.dataset.dep.split('|'); S.pendOrigen = { code: S.active, sheet: S.sheet, celdas }; openAt(h, x); });
  } catch (e) { box.innerHTML = `<div class="warn">${esc(e.message)}</div>`; }
}
async function mostrarImpacto() {
  let d; try { d = await api('/api/impacto'); } catch (e) { return; }
  const imp = Object.entries(d.impacto || {}); if (!imp.length) return;
  const pct = v => v == null ? '—' : (v > 0 ? '+' : '') + PCT.format(v);
  let h = `<h2>Qué cambió al recalcular <span class="sub">versión ${esc(d.version)} · valores antes y después</span></h2>`;
  for (const [code, x] of imp) {
    h += `<h3>${esc(AL(code))} · ${NF0.format(x.celdas)} celdas con otro valor</h3>
      <div class="hint">${x.totales.map(([k, a, b]) => `${esc(k)}: ${fmt(a)} → <b>${fmt(b)}</b> (${typeof a === 'number' && a ? pct(b / a - 1) : '—'})`).join(' · ')}</div>
      <div class="hint">Por hoja: ${x.por_hoja.slice(0, 10).map(([s, n]) => `${esc(s)} ${NF0.format(n)}`).join(' · ')}</div>`;
    if (x.anexo.length) {
      h += `<div class="scroll" style="max-height:280px"><table class="t"><tr><th>Hoja</th><th>Fila</th><th>ID</th><th style="text-align:left">Perfil</th><th>Fee A1 antes</th><th>después</th><th>Δ</th></tr>`
        + x.anexo.map(a => `<tr><td>${esc(a[0])}</td><td>${a[1]}</td><td>${esc(a[2] ?? '')}</td><td class="lab" style="text-align:left">${esc(a[3] ?? '')}</td><td>${fmt(a[4])}</td><td><b>${fmt(a[5])}</b></td><td class="dif">${pct(a[6])}</td></tr>`).join('') + '</table></div>';
    } else h += '<div class="hint">Ninguna línea del Anexo cambió su Fee A1.</div>';
  }
  h += `<p class="hint">Para llevarlo al Anexo 7: vista Libro → «Actualizar todo» (reutiliza este recálculo).</p><div class="mfoot"><button class="primary" id="impOk">Entendido</button></div>`;
  $('#impBox').innerHTML = h; $('#impModal').hidden = false;
  $('#impOk').onclick = () => { $('#impModal').hidden = true; };
}
(async function autoRecalcUI() {
  const cb = $('#optAuto'); if (!cb) return;
  try { const a = await api('/api/auto-recalc'); cb.checked = a.activo; cb.disabled = !a.libreoffice; if (!a.libreoffice) cb.parentElement.title = 'Requiere LibreOffice instalado'; } catch (e) { }
  cb.onchange = async () => { try { const a = await api('/api/auto-recalc', { method: 'POST', body: JSON.stringify({ activo: cb.checked }) }); cb.checked = a.activo; toast(a.activo ? 'Recálculo al editar activado' : 'Recálculo al editar desactivado: use «Actualizar todo» o «Recalcular»'); } catch (e) { toast(e.message, true); } };
})();

redimensionable($('#colhdr'), {
  grid: () => S.colW && S.info ? { colW: S.colW, colX: S.colX, clave: 'mdc:' + S.sheet } : null,
  scroll: () => $('#body').scrollLeft,
  textos: c => [...document.querySelectorAll(`#layer .c[data-c="${c}"]`)].map(e => e.textContent),
  redibujar: () => { $('#spacer').style.width = S.colX[S.colX.length - 1] + 'px'; renderGrid(); },
  reiniciar: () => openSheet(S.sheet, true),
  esquina: $('#corner'),
});
