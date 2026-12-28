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
  sel: { vr: 0, c: 1 }, anchor: null, extra: [], diffOnly: false, formulas: false, tabsDiffOnly: false,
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
  if (r.status === 401 && path !== '/api/login') { location.href = '/login'; throw new Error('Inicie sesión.'); }
  if (!r.ok) {
    let msg = r.statusText;
    try { msg = (await r.json()).detail || msg; } catch (e) { }
    throw new Error(msg);
  }
  return r.json();
}
/* Borrar algo sin otra copia (un MdC o el Anexo del proyecto, o la última copia retirada): hay que escribir ELIMINAR.
   -> 'ELIMINAR' para mandar al servidor, o null si el usuario no confirmó. */
function confirmarEscribiendo(aviso) {
  const t = prompt(aviso + '\n\nPara confirmar, escriba ELIMINAR:');
  if (t == null) return null;
  if (t.trim().toUpperCase() !== 'ELIMINAR') { toast('No se eliminó: hay que escribir ELIMINAR.', true); return null; }
  return 'ELIMINAR';
}
/* Aviso con varias salidas (confirm solo tiene dos). opciones: [{valor, texto, clase?}]; Esc o clic fuera = null. */
function elegir(titulo, texto, opciones) {
  return new Promise(resolve => {
    const dlg = document.createElement('dialog');
    dlg.className = 'elegir';
    dlg.innerHTML = `<h3>${esc(titulo)}</h3><div class="txt">${esc(texto)}</div><div class="bts"></div>`;
    for (const o of opciones) {
      const b = document.createElement('button');
      b.textContent = o.texto; b.className = o.clase || '';
      b.onclick = () => { dlg.close(); resolve(o.valor); };
      dlg.querySelector('.bts').appendChild(b);
    }
    dlg.addEventListener('cancel', () => resolve(null));
    dlg.addEventListener('click', ev => { if (ev.target === dlg) { dlg.close(); resolve(null); } });
    dlg.addEventListener('close', () => dlg.remove());
    document.body.appendChild(dlg);
    dlg.showModal();
  });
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
/* Disco casi lleno: un recálculo o una descarga pueden fallar a medias (Excel necesita espacio para guardar). */
function avisoDisco(libre) {
  if (libre == null || libre >= 2e9 || avisoDisco.ya) return;
  avisoDisco.ya = true;
  const gb = (libre / 1e9).toFixed(1).replace('.', ',');
  setTimeout(() => toast(`⚠ Quedan ${gb} GB libres en el disco: recalcular o descargar puede fallar. Libere espacio (p. ej. «Vaciar retirados» en Archivos o borrar descargas viejas).`, true), 1500);
}
async function loadEstado() {
  const e = await api('/api/estado');
  if (S.estado && S.estado.workspace && e.workspace !== S.estado.workspace) {   // se abrió otro proyecto (p. ej. en otra pestaña)
    try { sessionStorage.setItem('mdc_ln_force', '1'); } catch (err) { }
    location.reload(); return e;
  }
  S.estado = e;
  avisoDisco(e.disco_libre);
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
  equipo(e);
  $('#btnRecalc').disabled = !e.libreoffice || !e.versiones.length || e.recalculo.running;
  $('#btnRecalc').title = e.libreoffice ? 'Recalcula la última versión guardada con LibreOffice' : 'LibreOffice no está instalado: abra la versión en Excel para recalcular';
  return e;
}

/* Modo equipo (iniciar_red.bat): quién está conectado, usuarios y cerrar sesión. */
function equipo(e) {
  const b = $('#btnEquipo'); if (!b) return;
  b.hidden = !e.red;
  if (!e.red) return;
  const n = (e.conectados || []).length;
  b.textContent = `👥 ${n}`;
  b.title = `Conectados: ${(e.conectados || []).join(', ') || '—'}\nUsted: ${e.yo || '—'}`;
}
async function abrirEquipo() {
  const box = $('#eqBox');
  let u; try { u = await api('/api/usuarios'); } catch (err) { return toast(err.message, true); }
  let h = `<h2>Equipo <span class="sub">MdC Studio en red · usted es <b>${esc(u.yo || '—')}</b></span></h2>
    <div class="eq-sec"><b>Conectados ahora</b><div>${u.conectados.map(c => `<span class="pill eq">${esc(c)}</span>`).join(' ') || '—'}</div></div>`;
  if (u.anfitrion) {
    h += `<div class="eq-sec"><b>Usuarios</b> <small>(solo usted, el anfitrión, puede crearlos o borrarlos)</small>
      <table class="t">${u.usuarios.map(n => `<tr><td style="text-align:left">${esc(n)}</td><td><button class="mini" data-del="${esc(n)}">Borrar</button></td></tr>`).join('') || '<tr><td>Aún no hay usuarios.</td></tr>'}</table>
      <div class="eq-new"><input id="eqNom" placeholder="Nombre (p. ej. Ana)" autocomplete="off"><input id="eqClave" type="password" placeholder="Contraseña (mín. 6)" autocomplete="new-password">
      <button class="primary" id="eqAdd">Crear / cambiar contraseña</button></div></div>
      <p class="hint">Desde otros equipos de la red o VPN entran con <b>http://IP-de-este-PC:${location.port || 80}/</b> (la ventana negra muestra la IP).</p>`;
  }
  h += `<div class="mfoot">${u.anfitrion ? '' : '<button class="ghost" id="eqSalir">Cerrar sesión</button>'}<span style="flex:1"></span><button class="ghost" id="eqCerrar">Cerrar</button></div>`;
  box.innerHTML = h; $('#eqModal').hidden = false;
  $('#eqCerrar').onclick = () => { $('#eqModal').hidden = true; };
  if ($('#eqSalir')) $('#eqSalir').onclick = async () => { await api('/api/logout', { method: 'POST' }); location.href = '/login'; };
  if ($('#eqAdd')) $('#eqAdd').onclick = async () => {
    try { const r = await api('/api/usuarios', { method: 'POST', body: JSON.stringify({ nombre: $('#eqNom').value, clave: $('#eqClave').value }) }); toast(`Usuario «${r.usuario}» guardado.`); abrirEquipo(); }
    catch (err) { toast(err.message, true); }
  };
  box.querySelectorAll('[data-del]').forEach(x => x.onclick = async () => {
    if (!confirm(`¿Borrar el usuario «${x.dataset.del}»? Ya no podrá entrar (su historial en el Registro se mantiene).`)) return;
    try { await api('/api/usuarios/' + encodeURIComponent(x.dataset.del), { method: 'DELETE' }); abrirEquipo(); } catch (err) { toast(err.message, true); }
  });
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
  const antes = S.estado && S.estado.ultimo;
  const e = await loadEstado();
  // modo equipo: otra persona editó → avisar y refrescar lo que se ve
  if (e.ultimo && antes !== undefined && (!antes || (antes.id !== e.ultimo.id && e.ultimo.ts > antes.ts)) && e.ultimo.usuario && e.ultimo.usuario !== e.yo
      && !S.deshacer.some(x => x.id === e.ultimo.id)) {
    toast(`👥 ${e.ultimo.usuario} editó: ${e.ultimo.label || e.ultimo.n + ' celda(s)'}`);
    await refreshAll();
  }
  if (wasRunning && !e.recalculo.running) {
    if (e.recalculo.cancelado) { toast(e.auto_en != null || e.recalculo.running ? 'Hubo más ediciones: se recalcula todo junto.' : 'Recálculo cancelado: los valores con ⟳ quedan sin recalcular.'); return; }
    if (e.recalculo.error) toast('Recalculo con error: ' + e.recalculo.error, true);
    else toast(`Recalculo terminado${e.recalculo.items && e.recalculo.items.length ? ' (' + e.recalculo.items.map(i => AL(i.code) + (i.seg ? ' ' + durTxt(i.seg) : '')).join(', ') + ')' : ''}: los valores ya reflejan los cambios.`);
    S.pend = null; S.pendOrigen = null;
    await refreshAll();
    if (!e.recalculo.error && S.view !== 'paquete' && !(typeof pqCorriendo === 'function' && pqCorriendo())) mostrarImpacto();   // los paquetes muestran su propio resultado
    if (typeof refrescarVisores === 'function') refrescarVisores();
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
  // «Anexo»: la misma edición pasa al Anexo del proyecto (solo celdas H:P del bloque de cada MdC)
  if (S.estado && S.estado.anexo) {
    const ap = anexoAplica(), on = S.scopeAnexo && ap;
    const k = el('span', { className: 'chip scope anexo' + (on ? ' on' : '') + (ap ? '' : ' off'),
      title: ap ? `Pasar también al Anexo del proyecto (${S.estado.anexo}): Fee, deflactores y fees (H:P) del bloque de cada MdC. Se puede deshacer con Ctrl+Z.`
                : 'Solo en las hojas que van al Anexo (02_Servicios, 03_Bloques, 04_Combinaciones, 05_Integral) y con su MdC marcado' },
      `<span class="box" style="${on ? 'background:#0f172a;border-color:#0f172a' : ''}">${on ? '✓' : ''}</span>Anexo 7`);
    k.onclick = () => {
      if (!ap) return toast('«Anexo» aplica en 02_Servicios (Indep), 03_Bloques, 04_Combinaciones (EU+Can, EU+Inf, Can+Inf) y 05_Integral, con ese MdC marcado.', true);
      S.scopeAnexo = !S.scopeAnexo;
      try { localStorage.setItem('mdc_scope_anexo2', S.scopeAnexo ? '1' : '0'); } catch (e) { }
      renderChips();
    };
    sc.appendChild(k);
  }
  const n = S.scope.size;
  $('#scopeHint').innerHTML = (n === S.codes.length ? 'Aplica a <b>todos</b>' : n === 0 ? '<b style="color:#b91c1c">Sin MdC para editar</b>' : `Aplica a <b>${ALS(S.scope)}</b>`)
    + (S.scopeAnexo && anexoAplica() ? ' <b>+ Anexo</b>' : '');
  const ea = $('#escAmbito'); if (ea) ea.textContent = ALS(S.scope);          // simulador: a qué MdC van las palancas
}
/* ¿La hoja abierta es la del bloque del Anexo de algún MdC marcado? */
function anexoAplica() {
  const h = (S.estado && S.estado.hojas_anexo) || {};
  return !!(S.estado && S.estado.anexo) && [...S.scope].some(c => h[c] && h[c][0] === S.sheet);
}
// «Anexo 7» marcado por defecto: lo editado en el bloque de un MdC (H:P) llega al Anexo al instante, sin pasos extra.
// Solo queda apagado si el usuario lo desmarca (se recuerda en este navegador).
try { S.scopeAnexo = localStorage.getItem('mdc_scope_anexo2') !== '0'; } catch (e) { S.scopeAnexo = true; }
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
$('#optColores').onchange = e => { S.verColores = e.target.checked; try { localStorage.setItem('mdc_colores', S.verColores ? '1' : '0'); } catch (err) { } renderGrid(); if (typeof refrescarVisores === 'function') refrescarVisores(); };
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
  const guardaSel = same ? { anchor: S.anchor, extra: S.extra } : null;     // tras editar, la selección sigue
  if (!same) { S.sel = { vr: 0, c: 1 }; S.anchor = null; S.extra = []; }
  renderTabs();
  if (prev.sheet !== name) renderChips();               // «Anexo» depende de la hoja
  const body = $('#body');
  if (same) { body.scrollTop = prev.st; body.scrollLeft = prev.sl; } else { body.scrollTop = 0; body.scrollLeft = 0; }
  S.fmt = { excel: {}, comentarios: {}, notas: {} };
  S.pend = null;
  renderGrid();
  selectCell(Math.min(S.sel.vr, S.rowMap.length - 1), S.sel.c, false);
  if (guardaSel && (guardaSel.anchor || guardaSel.extra.length)) {
    const tope = S.rowMap.length - 1, ok = r => r[0] <= tope;
    if (guardaSel.anchor && guardaSel.anchor.vr <= tope) S.anchor = guardaSel.anchor;
    S.extra = guardaSel.extra.filter(ok).map(r => [r[0], Math.min(r[1], tope), r[2], r[3]]);
    fijarZona(S.anchor, S.sel);
  }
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
  const rects = selRects(), [ra, rb, ca, cb] = selRange(), unica = rects.length === 1 && ra === rb && ca === cb, act = activa();
  statsSel(rects);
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
        if (d.flags & 1 && !(typeof ldOn === 'function' && ldOn())) cls += ' d';   // lado a lado: manda su marca
        if (d.flags & 2) cls += ' e';
        if (d.flags & 4) cls += ' s';
        if (d.flags & 16) cls += ' ro';
        if (d.flags & 32) cls += ' sim';
        if (typeof val === 'string' && val.startsWith('#')) cls += ' err';
      } else if (d === undefined) cls += ' dim';
      const insel = enSel(v, c, rects);
      if (insel) cls += ' insel';
      if (S.clip && S.clip.sheet === S.sheet && r >= S.clip.filas[0] && r <= S.clip.filas[1] && c >= S.clip.cols[0] && c <= S.clip.cols[1]) cls += S.clip.cortar ? ' clipx' : ' clipc';
      const esAct = v === act.vr && c === act.c;
      if (esAct) cls += ' cur';
      const a = colName(c) + r, sty = estiloCelda(a, insel && !(esAct && unica));
      if (typeof ldClase === 'function') cls += ldClase(a);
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
    ch += `<div class="ch${rects.some(q => c >= q[2] && c <= q[3]) ? ' sel' : ''}${diffCols.has(c) ? ' hasdiff' : ''}" style="left:${S.colX[c - 1]}px;width:${w}px">${colName(c)}</div>`;
  }
  $('#colhdrIn').innerHTML = ch; $('#colhdrIn').style.transform = `translateX(${-sl}px)`;
  let rh = '';
  for (let v = vr0; v <= vr1; v++) {
    const r = S.rowMap[v];
    rh += `<div class="rh${rects.some(q => v >= q[0] && v <= q[1]) ? ' sel' : ''}${S.editRows.has(r) ? ' hasedit' : S.diffRows.has(r) ? ' hasdiff' : ''}" style="top:${v * ROWH}px">${r}</div>`;
  }
  $('#rowhdrIn').innerHTML = rh; $('#rowhdrIn').style.transform = `translateY(${-st}px)`;
}
function selRange() {
  const a = S.anchor || S.sel;
  return [Math.min(a.vr, S.sel.vr), Math.max(a.vr, S.sel.vr), Math.min(a.c, S.sel.c), Math.max(a.c, S.sel.c)];
}
function addrOf(vr, c) { return colName(c) + S.rowMap[vr]; }
/* Celda activa, como en Excel: donde empezó la selección (S.anchor); S.sel es el extremo que se mueve al arrastrar o
   con Shift+flechas. Es la que muestran la dirección, ƒx y el inspector, y desde la que se ajusta una fórmula escrita
   en toda la selección. */
function activa() { return S.anchor || S.sel; }
/* Selección múltiple como en Excel: S.extra = zonas agregadas con Ctrl+clic ([ra, rb, ca, cb], filas visibles);
   la zona activa es la de S.anchor/S.sel. */
function selRects() { return [...S.extra, selRange()]; }
function enSel(v, c, rects = selRects()) { return rects.some(q => v >= q[0] && v <= q[1] && c >= q[2] && c <= q[3]); }
function nSel(rects = selRects()) { return rects.length === 1 ? (rects[0][1] - rects[0][0] + 1) * (rects[0][3] - rects[0][2] + 1) : celdasSel(rects).length; }
function celdasSel(rects = selRects()) {         // direcciones sin repetir (las zonas pueden pisarse)
  const vistos = new Set(), out = [];
  for (const [ra, rb, ca, cb] of rects) for (let v = ra; v <= rb; v++) for (let c = ca; c <= cb; c++) {
    const k = v * 100000 + c; if (vistos.has(k)) continue; vistos.add(k); out.push(addrOf(v, c));
  }
  return out;
}
function rangoTexto(rects = selRects()) {
  const t = rects.map(([ra, rb, ca, cb]) => addrOf(ra, ca) + (ra === rb && ca === cb ? '' : ':' + addrOf(rb, cb)));
  return t.length > 3 ? t.slice(0, 3).join(',') + ` … (${t.length} zonas)` : t.join(',');
}
/* Recuento, suma y promedio de la selección en el MdC que se ve (como la barra de estado de Excel) */
function statsSel(rects) {
  const key = `${S.sheet}|${S.active}|${JSON.stringify(rects)}|${S.blocks.size}`;
  if (key === S._statKey) return; S._statKey = key;
  const box = $('#selInfo'); if (!box) return;
  const n = rects.length === 1 ? (rects[0][1] - rects[0][0] + 1) * (rects[0][3] - rects[0][2] + 1) : null;
  if (n === 1) { box.innerHTML = ''; return; }
  const ai = idxOf(S.active), vistos = rects.length > 1 ? new Set() : null;
  let total = 0, llenas = 0, nums = 0, suma = 0, faltan = false;
  if ((n ?? 0) <= 5000) for (const [ra, rb, ca, cb] of rects) { const filas = []; for (let v = ra; v <= rb; v++) filas.push(S.rowMap[v]); ensureBlocks(filas, ca, cb); }
  fuera: for (const [ra, rb, ca, cb] of rects) for (let v = ra; v <= rb; v++) for (let c = ca; c <= cb; c++) {
    if (vistos) { const k = v * 100000 + c; if (vistos.has(k)) continue; vistos.add(k); }
    if (++total > 200000) { faltan = true; break fuera; }
    const d = cellData(S.rowMap[v], c);
    if (d === undefined) { faltan = true; continue; }
    const val = d && d.vals[ai];
    if (val != null && val !== '') llenas++;
    if (typeof val === 'number') { nums++; suma += val; }
  }
  const t = [`<b>${NF0.format(n ?? total)}</b> celdas${rects.length > 1 ? ` en ${rects.length} zonas` : ''}`];
  if (llenas) t.push(`Recuento ${NF0.format(llenas)}`);
  if (nums) t.push(`Suma <b>${esc(fmt(suma))}</b>`, `Promedio ${esc(fmt(suma / nums))}`);
  box.innerHTML = t.join(' · ') + (faltan && nums ? ' <span title="Parte de la selección aún no está cargada">(≈)</span>' : '');
}

/* ---------------------------------------------------------------- selección / navegación */
function selectCell(vr, c, scroll = true, extend = false, agregar = false) {
  vr = Math.max(0, Math.min(S.rowMap.length - 1, vr)); c = Math.max(1, Math.min(S.colX.length - 1, c));
  if (agregar) { S.extra.push(selRange()); S.anchor = null; }   // Ctrl+clic: la zona actual queda y empieza otra
  else if (extend) { if (!S.anchor) S.anchor = { ...S.sel }; }
  else { S.anchor = null; S.extra = []; }
  S.sel = { vr, c };
  const A = activa(), addr = addrOf(A.vr, A.c);           // al extender, la activa sigue siendo donde empezó
  $('#addr').textContent = addr;
  const d = cellData(S.rowMap[A.vr], A.c);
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
    const A = activa(), seq = ++inspSeq, addr = addrOf(A.vr, A.c), sheet = S.sheet;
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
      if (ev.key === 'Enter') { ev.preventDefault(); commit([{ addr: d.addr, texto: inp.value, ambito: [code] }], `Edición ${code} ${d.addr}`, code); }
      if (ev.key === 'Escape') { inp.blur(); $('#grid').focus(); }
    });
    tr.querySelectorAll('button').forEach(b => b.onclick = () => {
      const p = d.per.find(x => x.code === code);
      if (b.dataset.act === 'all') commit([{ addr: d.addr, texto: p.content == null ? '' : String(p.content), ambito: [...S.scope] }], `Copiar ${code} → ámbito ${d.addr}`, code);
      if (b.dataset.act === 'orig') commit([{ addr: d.addr, texto: p.original == null ? '' : String(p.original), ambito: [code] }], `Restaurar original ${code} ${d.addr}`, code);
    });
  });
  $('#igualar').onclick = () => {
    const p = d.per.find(x => x.code === S.active);
    commit([{ addr: d.addr, texto: p.content == null ? '' : String(p.content), ambito: [...S.scope] }], `Igualar a ${S.active} ${d.addr}`);
  };
}

/* ---------------------------------------------------------------- edición */
async function commit(cambios, label = '', origen = S.active) {
  if (!cambios.length) return;
  if (cambios.some(c => !c.ambito.length)) { toast('Marque al menos un MdC en «Editar en».', true); return; }
  try {
    const anexo = S.scopeAnexo && anexoAplica();
    const r = await api('/api/editar', { method: 'POST', body: JSON.stringify({ sheet: S.sheet, label, cambios, anexo, code_origen: origen }) });
    if (r.sin_adaptar && r.sin_adaptar.length) {             // fórmulas con vínculos que ese MdC no puede leer
      const f = r.sin_adaptar;
      setTimeout(() => toast(`⚠ ${f.length} fórmula${f.length > 1 ? 's' : ''} con vínculo sin pasar: ${AL(f[0][0])} ${f[0][1]}, ${f[0][2]}`, true), 2800);
    }
    if (!r.entrada) {
      toast('Sin cambios en el MdC (el contenido ya era ese).');
      if (r.anexo_directo) avisoAnexo(r.anexo_directo);  // con «Anexo» igual se pasa al Anexo
      return;
    }
    S.deshacer.push(r.entrada); if (S.deshacer.length > 100) S.deshacer.shift();
    S.rehacer = [];                                   // como Excel: una edición nueva borra lo que se podía rehacer
    const n = r.entrada.cells.length;
    toast(`✎ ${n} celda${n > 1 ? 's' : ''} actualizada${n > 1 ? 's' : ''} en ${ALS(new Set(r.entrada.cells.map(c => c.code)))}`);
    await afterEdit();
    if (r.sincronia && r.sincronia.length) mostrarSincronia(S.sheet, r.sincronia);
    if (r.anexo && r.anexo.hechos && r.anexo.hechos.length) toast(`Anexo del proyecto al día: ${r.anexo.hechos.map(x => `${AL(x.code)} (${x.lineas} líneas)`).join(', ')}`);
    if (r.anexo_directo) avisoAnexo(r.anexo_directo);
    if (r.formulas_pisadas && r.formulas_pisadas.length) {      // tenían fórmula y quedaron con un número fijo
      const f = r.formulas_pisadas, ej = f.slice(0, 3).map(x => `${AL(x[0])} ${x[1]}!${x[2]}`).join(', ');
      setTimeout(() => toast(`⚠ ${f.length} celda${f.length > 1 ? 's tenían' : ' tenía'} fórmula y ahora ${f.length > 1 ? 'quedan' : 'queda'} con un valor fijo (${ej}${f.length > 3 ? '…' : ''}): ya no se actualiza${f.length > 1 ? 'n' : ''} sola${f.length > 1 ? 's' : ''}. Ctrl+Z para deshacer.`, true), r.anexo_directo ? 5600 : 2800);
    }
    marcarDependientes(S.active, S.sheet, [...new Set(r.entrada.cells.filter(c => c.code === S.active).map(c => c.addr))]);
  } catch (e) { toast(e.message, true); }
}
/* Resultado de pasar una edición al Anexo («Editar en: Anexo»). Si el panel derecho muestra el Anexo, se recarga. */
function avisoAnexo(a) {
  if (a.error) return toast('Anexo: ' + a.error, true);
  const partes = [];
  if (a.celdas) partes.push(`Anexo 7: ${a.celdas} celda${a.celdas > 1 ? 's' : ''} en ${a.lineas.length} línea${a.lineas.length > 1 ? 's' : ''} (${a.lineas.map(l => l[2] || l[0] + ' fila ' + l[1]).slice(0, 3).join(', ')}${a.lineas.length > 3 ? '…' : ''})`);
  if (a.al_recalcular && a.al_recalcular.length) partes.push(`las fórmulas pasan al Anexo al recalcular ${ALS(a.al_recalcular)}`);
  const otras = (a.omitidas || []).filter(o => !/fórmula: pasa/.test(o[2]));
  if (otras.length) partes.push(`${otras.length} sin pasar (${otras[0][1]}: ${otras[0][2]})`);
  if (!partes.length) partes.push('Anexo 7: sin cambios (ya tenía esos valores o las celdas no son del bloque H:P)');
  setTimeout(() => toast(partes.join(' · '), !a.celdas && otras.length > 0), 2700);   // después del aviso de la edición
  if (a.celdas) recargarPanelAnexo();
}
function recargarPanelAnexo() {                          // el panel derecho con un libro (p. ej. el Anexo) vuelve a leerlo
  if (typeof refrescarVisores === 'function') refrescarVisores();
}
function avisoAnexoDeshacer(a, rehacer) {
  if (!a) return;
  if (a.error || a.aviso) return setTimeout(() => toast('Anexo: ' + (a.error || a.aviso), true), 2700);
  if (a.celdas) {
    recargarPanelAnexo();
    setTimeout(() => toast(`Anexo 7: ${a.celdas} celda${a.celdas > 1 ? 's' : ''} ${rehacer ? 'rehechas' : 'vueltas a como estaban'}`
      + (a.tocadas_despues && a.tocadas_despues.length ? ` · ${a.tocadas_despues.length} no se tocaron porque cambiaron después` : '')), 2700);
  }
}
async function afterEdit() {
  const e = await loadEstado(); S.sheets = e.hojas;
  await openSheet(S.sheet, true);
}
$('#fx').addEventListener('keydown', ev => {
  if (ev.key === 'Enter') {
    // toda la selección (también varias zonas); una fórmula se ajusta a cada celda como Ctrl+Enter de Excel
    ev.preventDefault();
    const celdas = celdasSel(), txt = $('#fx').value, act = addrOf(activa().vr, activa().c);
    if (celdas.length > 3000 && !confirm(`¿Escribir en ${NF0.format(celdas.length)} celdas de ${ALS(S.scope)}?`)) return;
    commit(celdas.map(addr => ({ addr, texto: txt, ambito: [...S.scope], origen: act })), `${txt.slice(0, 40)} → ${rangoTexto()}`);
    $('#grid').focus();
    if (celdas.length === 1 && !(ev.ctrlKey || ev.metaKey)) selectCell(S.sel.vr + (ev.shiftKey ? -1 : 1), S.sel.c);
  } else if (ev.key === 'Escape') {
    ev.preventDefault(); selectCell(S.sel.vr, S.sel.c, false); $('#grid').focus();
  }
});

/* ---------------------------------------------------------------- mouse y teclado en la grilla */
let dragging = false;
$('#layer').addEventListener('mousedown', ev => {
  const t = ev.target.closest('.c'); if (!t) return;
  $('#grid').focus();
  selectCell(+t.dataset.r, +t.dataset.c, false, ev.shiftKey, (ev.ctrlKey || ev.metaKey) && !ev.shiftKey);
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
  const mv = (dv, dc) => { ev.preventDefault(); const b = sh ? S.sel : activa(); selectCell(b.vr + dv, b.c + dc, true, sh); };
  if (k === 'ArrowDown') return mv(ctrl ? S.rowMap.length : 1, 0);
  if (k === 'ArrowUp') return mv(ctrl ? -S.rowMap.length : -1, 0);
  if (k === 'ArrowRight') return mv(0, 1);
  if (k === 'ArrowLeft') return mv(0, -1);
  if (k === 'PageDown') return mv(page, 0);
  if (k === 'PageUp') return mv(-page, 0);
  if (k === 'Tab') { ev.preventDefault(); return selectCell(activa().vr, activa().c + (sh ? -1 : 1)); }
  if (k === 'Enter') { ev.preventDefault(); return selectCell(activa().vr + (sh ? -1 : 1), activa().c); }
  if (k === 'Home') { ev.preventDefault(); return selectCell(ctrl ? 0 : activa().vr, 1); }
  if (k === 'F2') { ev.preventDefault(); const f = $('#fx'); f.focus(); f.setSelectionRange(f.value.length, f.value.length); return; }
  if (k === 'F8') { ev.preventDefault(); return jumpDiff(sh ? -1 : 1); }
  if (k === 'Delete' || k === 'Backspace') {
    ev.preventDefault();
    const celdas = celdasSel(), n = celdas.length;
    if (n > 30 && !confirm(`¿Vaciar ${NF0.format(n)} celdas en ${ALS(S.scope)}?`)) return;
    return commit(celdas.map(addr => ({ addr, texto: '', ambito: [...S.scope] })), `Vaciar ${rangoTexto()}`);
  }
  if (ctrl && !sh && (k === 'a' || k === 'A')) { ev.preventDefault(); return seleccionarTodo(); }
  if (ctrl && !sh && (k === 'd' || k === 'D')) { ev.preventDefault(); return rellenar('abajo'); }
  if (ctrl && !sh && (k === 'r' || k === 'R')) { ev.preventDefault(); return rellenar('derecha'); }
  if (ctrl && k === 'Enter') { ev.preventDefault(); const f = $('#fx'); f.focus(); return; }
  if (ctrl && ev.altKey && (k === 'v' || k === 'V')) { ev.preventDefault(); return dialogoPegadoEspecial(); }
  if (ctrl && sh && (k === 'v' || k === 'V')) { S.pegarEspecial = true; return; }   // el evento «paste» abre el diálogo
  if (ctrl && (k === 'x' || k === 'X')) { ev.preventDefault(); return copySel(true); }
  if (ctrl && (k === 'c' || k === 'C')) { ev.preventDefault(); return copySel(); }
  if (k === 'Escape' && S.clip) { S.clip = null; renderGrid(); return; }
  if (k === 'Escape' && (S.anchor || S.extra.length)) { return selectCell(activa().vr, activa().c, false); }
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
  if (S.extra.length) return toast(`Para ${cortar ? 'cortar' : 'copiar'} seleccione una sola zona (como Excel). Con varias zonas puede escribir, vaciar, rellenar, operar o pegar una celda copiada.`, true);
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
  if (!op.directo && !op.valores && !op.operacion && !op.transponer && typeof TR !== 'undefined' && await TR.alPegar(text, op)) return;   // eran valores de fórmulas de un MdC
  // op: { valores, transponer, saltarBlancos, operacion: 'sumar'|'restar'|'multiplicar'|'dividir' }
  let { interno, bloque } = bloqueDe(text);
  const cortar = interno && S.clip.cortar;
  if (op.transponer) bloque = bloque[0].map((_, j) => bloque.map(r => r[j]));
  const h = bloque.length, w = Math.max(...bloque.map(r => r.length));
  const zonas = selRects();
  if (cortar && zonas.length > 1) return toast('Para mover (Ctrl+X → Ctrl+V) seleccione una sola zona de destino.', true);
  const cambios = [], destino = new Set();
  let repH = 1, repW = 1, ca = zonas[zonas.length - 1][2], r0 = S.rowMap[zonas[zonas.length - 1][0]];
  for (const [ra, rb, ca_, cb] of zonas) {                  // varias zonas (Ctrl+clic): se pega en cada una
    ca = ca_;
    const selH = rb - ra + 1, selW = cb - ca + 1;
    // como Excel: si la selección es múltiplo del bloque, se repite; si no, se pega una vez desde la celda activa
    repH = !cortar && selH > 1 && selH % h === 0 ? selH / h : 1; repW = !cortar && selW > 1 && selW % w === 0 ? selW / w : 1;
    r0 = S.rowMap[ra];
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
        if (destino.has(S.sheet + '!' + addr)) return;        // zonas que se pisan: una vez
        destino.add(S.sheet + '!' + addr);
        cambios.push(ch);
      }));
  }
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
  await commit(cambios, `${cortar ? 'Mover' : 'Pegar ' + tipo}${h}×${w}${repH * repW > 1 ? ` ×${repH * repW}` : ''}${op.transponer ? ' transpuesto' : ''} → ${zonas.length > 1 ? rangoTexto(zonas) : colName(ca) + r0}${interno ? ` (desde ${S.clip.sheet === S.sheet ? '' : S.clip.sheet + '!'}${S.clip.rango})` : ''}`, interno ? S.clip.code : S.active);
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
    <button data-a="traer">ƒ Traer fórmulas de otro MdC…</button>
    <hr><button data-a="operar">± Operar sobre la selección…</button><button data-a="abajo">⤓ Rellenar hacia abajo <kbd>Ctrl+D</kbd></button><button data-a="derecha">⇥ Rellenar a la derecha <kbd>Ctrl+R</kbd></button>
    <button data-a="todo">▦ Seleccionar todo <kbd>Ctrl+A</kbd></button>
    <hr><button data-a="vaciar">Vaciar <kbd>Supr</kbd></button><button data-a="deshacer"${S.deshacer.length ? '' : ' disabled'}>↶ Deshacer <kbd>Ctrl+Z</kbd></button><button data-a="rehacer"${S.rehacer.length ? '' : ' disabled'}>↷ Rehacer <kbd>Ctrl+Y</kbd></button>`;
  m.style.left = Math.min(ev.clientX, innerWidth - 270) + 'px'; m.style.top = Math.min(ev.clientY, innerHeight - 410) + 'px';
  m.hidden = false;
  m.onclick = async e => {
    const a = e.target.closest('[data-a]')?.dataset.a; if (!a) return;
    m.hidden = true; $('#grid').focus();
    if (a === 'cortar') copySel(true); else if (a === 'copiar') copySel();
    else if (a === 'pegar') { const t = await textoPortapapeles(); if (t) pegar(t); else toast('El portapapeles está vacío.', true); }
    else if (a === 'especial') dialogoPegadoEspecial();
    else if (a === 'traer') TR.desdeSeleccion();
    else if (a === 'operar') dialogoOperar();
    else if (a === 'abajo') rellenar('abajo');
    else if (a === 'derecha') rellenar('derecha');
    else if (a === 'todo') seleccionarTodo();
    else if (a === 'vaciar') $('#grid').dispatchEvent(new KeyboardEvent('keydown', { key: 'Delete', bubbles: true }));
    else if (a === 'deshacer') deshacerUltimo();
    else if (a === 'rehacer') rehacerUltimo();
  };
}
document.addEventListener('click', e => { if (!e.target.closest('#ctxMenu')) $('#ctxMenu').hidden = true; });
$('#grid').addEventListener('contextmenu', ev => {
  // clic derecho fuera de la selección: selecciona esa celda primero
  const t = ev.target.closest('[data-r]');
  if (t) { const v = +t.dataset.r, c = +t.dataset.c; if (!enSel(v, c)) selectCell(v, c, false); }
  menuGrilla(ev);
});
async function deshacerUltimo() {
  const e = S.deshacer.pop();
  if (!e) return toast('No hay ediciones de esta sesión para deshacer (el Registro tiene todas).');
  try {
    const r = await api(`/api/registro/${e.id}/revertir`, { method: 'POST' });
    S.rehacer.push(e);
    toast(`↶ Deshecho: ${e.label || e.id} (${e.cells.length} celda${e.cells.length > 1 ? 's' : ''}) · Ctrl+Y para rehacer`);
    avisoAnexoDeshacer(r.anexo, false);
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
    avisoAnexoDeshacer(r.anexo, true);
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
/* «← Volver»: cada cambio de vista guarda desde dónde se salió (vista, MdC, hoja y celda) */
const Atras = [];
const lugar = () => ({ v: S.view, code: S.active, sheet: S.sheet, vr: S.sel.vr, c: S.sel.c, r: (S.rowMap || [])[S.sel.vr] });
function pintarVolver() {
  const b = $('#btnVolver'), u = Atras[Atras.length - 1];
  b.disabled = !u;
  const nom = u && document.querySelector(`.views button[data-view="${u.v}"]`).textContent;
  b.title = u ? `Volver a ${nom}${u.v === 'hoja' && u.sheet ? ' · ' + u.sheet : ''} (Alt + ←)` : 'Volver a la vista anterior (Alt + ←)';
}
async function volver() {
  const u = Atras.pop();
  if (!u) return;
  if (u.code !== S.active && S.codes.includes(u.code)) setActive(u.code);
  setView(u.v, null);
  if (u.v !== 'hoja' || !u.sheet) return;
  if (S.sheet !== u.sheet) await openSheet(u.sheet);
  if (S.rowIndex.has(u.r)) selectCell(S.rowIndex.get(u.r), u.c, true);
}
$('#btnVolver').onclick = volver;
document.addEventListener('keydown', ev => {         // sin esto, Alt + ← saca de la app en el navegador
  if (ev.altKey && !ev.ctrlKey && !ev.shiftKey && ev.key === 'ArrowLeft') { ev.preventDefault(); ev.stopPropagation(); volver(); }
}, true);
/* desde: lugar al que volverá el botón (por defecto, donde se está); null = no guardarlo */
function setView(v, desde = lugar()) {
  if (desde && desde.v !== v && S.codes.length) { Atras.push(desde); if (Atras.length > 30) Atras.shift(); }
  S.view = v;
  pintarVolver();
  document.querySelectorAll('.views button').forEach(b => b.classList.toggle('on', b.dataset.view === v));
  for (const k of ['hoja', 'sim', 'paquete', 'archivos', 'libro', 'anexo', 'comparar', 'rondas']) $(`#${k}View`).hidden = v !== k;
  $('#hojaView').style.display = v === 'hoja' ? 'flex' : 'none';
  renderView(v);
}
function renderView(v) {
  if (v === 'sim') renderSim(); else if (v === 'archivos') renderArchivos();
  else if (v === 'libro') renderLibro(); else if (v === 'anexo') renderAnexo();
  else if (v === 'comparar') renderComparar();
  else if (v === 'rondas') renderRondas();
  else if (v === 'paquete') renderPaquete();
  else { renderGrid(); }
}
$('#btnRegistro').onclick = () => abrirRegistro();
$('#btnEquipo').onclick = () => abrirEquipo();
/* Nombres de los archivos de salida («Guardar versión» y «Descargar»): se pueden cambiar y se recuerdan por archivo
   original en este navegador. El servidor quita lo que Windows no acepta y conserva la extensión; si cambia el nombre
   de un MdC, los vínculos de los otros archivos de la misma salida que lo leían apuntan al nombre nuevo. */
const NombresSalida = {
  leer(f) { try { return localStorage.getItem('nombreSalida:' + f) || f; } catch (e) { return f; } },
  recordar(f, n) { try { if (n && n.trim() && n.trim() !== f) localStorage.setItem('nombreSalida:' + f, n.trim()); else localStorage.removeItem('nombreSalida:' + f); } catch (e) { } },
  campo: (id, f) => `<input class="nomsal" data-id="${esc(id)}" data-orig="${esc(f)}" value="${esc(NombresSalida.leer(f))}" spellcheck="false" autocomplete="off" title="Nombre del archivo descargado (el original del proyecto no cambia). Vacío = ${esc(f)}">`,
  /* {id: nombre} de los campos de `box` (y los recuerda) */
  tomar(box, soloIds) {
    const out = {};
    box.querySelectorAll('input.nomsal').forEach(i => {
      if (soloIds && !soloIds.includes(i.dataset.id)) return;
      NombresSalida.recordar(i.dataset.orig, i.value);
      if (i.value.trim() && i.value.trim() !== i.dataset.orig) out[i.dataset.id] = i.value.trim();
    });
    return out;
  },
  originales(box) { box.querySelectorAll('input.nomsal').forEach(i => { i.value = i.dataset.orig; }); },
};
$('#btnGuardar').onclick = () => {
  const pend = Object.values(S.estado.pendientes || {}).reduce((a, p) => a + p.sin_guardar, 0);
  let bajar = true; try { bajar = localStorage.getItem('guardar_bajar') !== '0'; } catch (e) { }
  const box = $('#guardarBox');
  box.innerHTML = `<h2>Guardar versión <span class="sub">una copia de cada MdC con los cambios del registro${pend ? ` · ${pend} celdas sin guardar` : ''}</span></h2>
    <p class="hint">Queda en <b>workspace/salida/AAAAMMDD_hhmmss</b> y, si quiere, se baja por el navegador en un .zip. Los originales no se modifican.
      Los MdC van sin recalcular (Excel lo hace al abrirlos); para archivos ya recalculados use <b>⬇ Descargar</b>.</p>
    <label class="tog"><input type="checkbox" id="gvBajar" ${bajar ? 'checked' : ''}> Bajarla por el navegador</label>
    <div id="gvNombres" ${bajar ? '' : 'hidden'}>
      <div class="nomlist">${S.mdcs.map(m => `<div class="nomrow"><b>${esc(AL(m.code))}</b>${NombresSalida.campo(m.code, m.file)}</div>`).join('')}
        <div class="nomrow"><b>Nombre del .zip</b><input id="gvZip" class="nomzip" spellcheck="false" autocomplete="off" placeholder="MdC_version_AAAAMMDD_hhmmss"></div></div>
      <p class="hint">Si cambia el nombre de un MdC, los vínculos de los otros MdC que lo leen (p. ej. al Indep) apuntan al nombre nuevo.</p>
    </div>
    <div class="mfoot"><button class="mini" id="gvOrig" title="Volver a los nombres del proyecto">↺ Nombres originales</button><span style="flex:1"></span>
      <button class="ghost" id="gvNo">Cancelar</button><button class="primary" id="gvOk">Guardar</button></div>`;
  $('#guardarModal').hidden = false;
  const cerrar = () => { $('#guardarModal').hidden = true; };
  $('#gvBajar').onchange = e => { $('#gvNombres').hidden = !e.target.checked; };
  $('#gvOrig').onclick = () => { NombresSalida.originales(box); $('#gvZip').value = ''; };
  $('#gvNo').onclick = cerrar;
  box.querySelectorAll('input.nomsal, #gvZip').forEach(i => i.addEventListener('keydown', e => { if (e.key === 'Enter') $('#gvOk').click(); }));
  $('#gvOk').onclick = async () => {
    const quiere = $('#gvBajar').checked, nombres = NombresSalida.tomar(box), zip = $('#gvZip').value.trim();
    try { localStorage.setItem('guardar_bajar', quiere ? '1' : '0'); } catch (e) { }
    cerrar();
    try {
      $('#btnGuardar').disabled = true; toast('Guardando versión…');
      const r = await api('/api/guardar', { method: 'POST', body: JSON.stringify({}) });
      if (quiere && r.descarga) {
        const url = r.descarga + (Object.keys(nombres).length ? '&nombres=' + encodeURIComponent(JSON.stringify(nombres)) : '') + (zip ? '&zip=' + encodeURIComponent(zip) : '');
        const a = el('a', { href: url, download: '' }); document.body.appendChild(a); a.click(); a.remove();
        toast(`⬇ Versión ${r.version.id}: se está descargando (también queda en ${r.version.dir})`);
      } else toast(`Versión ${r.version.id} guardada en ${r.version.dir}`);
      await refreshAll();
    } catch (e) { toast(e.message, true); } finally { $('#btnGuardar').disabled = false; }
  };
  $('#gvOk').focus();
};
/* Descargar: los MdC y el Anexo con las ediciones, ya recalculados con Excel (elegir cuáles; varios → .zip) */
$('#btnDescargar').onclick = async () => {
  let d;
  try { d = await api('/api/descargas'); } catch (e) { return toast(e.message, true); }
  const items = d.items, box = $('#descBox');
  const nombre = it => it.tipo === 'anexo' ? 'Anexo 7' : AL(it.code);
  const detalle = it => {
    if (it.tipo === 'anexo') return it.cambios ? `${NF0.format(it.cambios)} celdas escritas por la app${d.excel ? ' · se recalcula con Excel' : ''}` : 'sin cambios de la app (igual al original)';
    if (!it.cambios) return 'sin ediciones (igual al original)';
    const n = `${NF0.format(it.cambios)} celda${it.cambios > 1 ? 's' : ''} editada${it.cambios > 1 ? 's' : ''}`;
    if (!d.excel) return n + ' · sin Excel: se recalcula al abrir';
    return n + (it.por_recalcular ? ' · <b>se recalcula ahora con Excel</b>' : ' · ya recalculado');
  };
  const nRec = items.filter(it => it.cambios && it.por_recalcular).length;
  const unico = items.filter(it => it.tipo === 'mdc').length === 6;
  box.innerHTML = `<h2>Descargar archivos <span class="sub">con las ediciones, listos para entregar</span></h2>
    <div id="descCtl" class="ctl"></div>
    ${unico ? `<div class="desc-como"><label class="tog"><input type="radio" name="descComo" value="sep" checked> <b>Cada MdC por separado</b></label>
      <label class="tog"><input type="radio" name="descComo" value="uno"> <b>Los seis en un solo libro</b></label></div>
      <p class="hint" id="descUno" hidden>Un Excel con las pestañas de los seis escenarios y un índice. Tarda 1-2 min y no hay que recalcular antes: ${nRec ? 'Excel calcula las ediciones pendientes al abrirlo' : 'lleva los valores ya calculados'}. El Anexo no va en este libro.</p>` : ''}
    <div id="descSep"><p class="hint">Cada archivo es el mismo libro que se subió, guardado por Excel: mismo nombre y formato (hojas, gráficos, vínculos, macros), con las ediciones escritas y <b>todos los valores ya recalculados</b>. Si elige varios, van juntos en un .zip.</p>
    <div class="desclist">${items.map(it => `<div class="descit"><label class="tog"><input type="checkbox" value="${esc(it.id)}" checked>
      <b>${esc(nombre(it))}</b><span class="sub">${detalle(it)}</span></label>${NombresSalida.campo(it.id, it.file)}</div>`).join('')}</div>
    <div class="nomrow"><b>Nombre del .zip</b><input id="descZip" class="nomzip" spellcheck="false" autocomplete="off" placeholder="MdC_editados_AAAAMMDD_hhmmss" title="Solo si se descarga más de un archivo"></div>
    <p class="hint">Puede cambiar el nombre de cada archivo (se recuerda en este navegador). Si cambia el de un MdC, los vínculos de los otros archivos descargados que lo leen apuntan al nombre nuevo.</p>
    ${nRec ? `<p class="hint">Hay ${nRec} MdC con ediciones sin recalcular: Excel tarda ≈ 1-4 min por MdC (dos a la vez). Puede cerrar este cuadro y seguir trabajando; la descarga se baja sola al terminar.</p>` : ''}</div>
    <div id="descProg" class="hint" hidden></div>
    <div class="mfoot"><button class="mini" id="descTodos">Todos</button><button class="mini" id="descCambios">Solo con cambios</button>
      <button class="mini" id="descOrig" title="Volver a los nombres del proyecto">↺ Nombres originales</button>
      <span style="flex:1"></span><button class="ghost" id="descCancelar">Cerrar</button><button class="primary" id="descOk">Descargar</button></div>`;
  $('#descModal').hidden = false;
  ctlMostrar($('#descCtl'));                         // control de salida del estado de ahora (no frena el cuadro)
  const esUno = () => !!box.querySelector('input[name=descComo][value=uno]:checked');
  box.querySelectorAll('input[name=descComo]').forEach(x => x.onchange = () => {
    $('#descUno').hidden = !esUno(); $('#descSep').hidden = esUno();
    for (const b of ['descTodos', 'descCambios', 'descOrig']) $('#' + b).hidden = esUno();
  });
  const marcar = f => box.querySelectorAll('input[type=checkbox]').forEach((c, i) => c.checked = f(items[i]));
  $('#descOrig').onclick = () => { NombresSalida.originales(box); $('#descZip').value = ''; };
  $('#descTodos').onclick = () => marcar(() => true);
  $('#descCambios').onclick = () => marcar(it => it.cambios > 0);
  $('#descCancelar').onclick = () => { $('#descModal').hidden = true; };
  $('#descOk').onclick = async () => {
    if (esUno()) { $('#descModal').hidden = true; await CO.abrir(); return CO.exportar(false, true); }
    const ids = [...box.querySelectorAll('input[type=checkbox]:checked')].map(c => c.value);
    if (!ids.length) return toast('Elija al menos un archivo.', true);
    const nombres = NombresSalida.tomar(box, ids), zip = $('#descZip').value.trim();
    try { await api('/api/descargar/preparar', { method: 'POST', body: JSON.stringify({ ids, nombres, zip }) }); }
    catch (e) { return toast(e.message, true); }
    $('#descOk').disabled = true; $('#descOk').textContent = 'Preparando…';
    seguirDescarga();
  };
  if (d.preparando && d.preparando.running) { $('#descOk').disabled = true; $('#descOk').textContent = 'Preparando…'; seguirDescarga(); }
};
/* Sigue la preparación (aunque se cierre el cuadro) y baja el archivo al terminar */
async function seguirDescarga() {
  if (seguirDescarga.activo) return;
  seguirDescarga.activo = true;
  try {
    for (;;) {
      const e = await api('/api/descargar/estado');
      const prog = $('#descProg');
      if (prog) {
        prog.hidden = false;
        const items = (e.items || []).map(it => `${AL(it.code)}: ${it.estado}${it.seg ? ` ${it.seg}s` : ''}`).join(' · ');
        prog.innerHTML = `⏳ ${esc(e.msg || '')}${e.pct != null ? ` · ${Math.round(e.pct)}%` : ''}${e.eta ? ` · faltan ≈ ${Math.ceil(e.eta / 60)} min` : ''}${items ? `<br>${esc(items)}` : ''}`;
      }
      if (!e.running) {
        if (e.error) { toast('Descarga: ' + e.error, true); if (prog) prog.innerHTML = `<span class="warn">${esc(e.error)}</span>`; break; }
        const r = await fetch('/api/descargar/archivo?lote=' + encodeURIComponent(e.lote));
        if (!r.ok) { let m = r.statusText; try { m = (await r.json()).detail || m; } catch (x) { } throw new Error(m); }
        const url = URL.createObjectURL(await r.blob());
        const a = el('a', { href: url, download: e.archivo }); document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 60000);
        if (e.reporte_archivo) {                        // un solo archivo y el control no salió validado: su reporte, aparte
          const rr = await fetch('/api/descargar/archivo?reporte=1&lote=' + encodeURIComponent(e.lote));
          if (rr.ok) {
            const u2 = URL.createObjectURL(await rr.blob());
            const a2 = el('a', { href: u2, download: e.reporte_archivo }); document.body.appendChild(a2); a2.click(); a2.remove();
            setTimeout(() => URL.revokeObjectURL(u2), 60000);
          }
        }
        const ctl = $('#descCtl');
        if (e.control && e.control.estado !== 'validado' && ctl && !$('#descModal').hidden) {
          ctlMostrar(ctl, e.control, true);           // queda a la vista lo que hay que revisar
          ctl.scrollIntoView({ block: 'nearest' });
        } else $('#descModal').hidden = true;
        toast(`⬇ ${e.archivo}${(e.avisos || []).length ? ' · ' + e.avisos.join(' ') : ''}`);
        loadEstado();                                   // el recálculo también puso al día los valores de la app
        break;
      }
      await new Promise(res => setTimeout(res, 1500));
    }
  } catch (err) { toast(err.message, true); }
  finally {
    seguirDescarga.activo = false;
    const b = $('#descOk'); if (b) { b.disabled = false; b.textContent = 'Descargar'; }
  }
}
$('#btnRecalc').onclick = async () => {
  if (!confirm('Recalcular la última versión guardada con LibreOffice (≈1-2 min por MdC). Puede seguir trabajando mientras tanto. ¿Continuar?')) return;
  try { await api('/api/recalcular', { method: 'POST', body: JSON.stringify({}) }); toast('Recalculo iniciado…'); loadEstado(); }
  catch (e) { toast(e.message, true); }
};

/* ---------------------------------------------------------------- registro de cambios (botón «Registro») */
async function abrirRegistro() {
  const box = $('#regBox');
  let reg;
  try { reg = await api('/api/registro'); } catch (e) { return toast(e.message, true); }
  let h = `<h2>Registro de cambios <span class="sub">${reg.total} cambio${reg.total === 1 ? '' : 's'} · los originales no se tocan</span>
    <a href="/api/registro.csv" style="margin-left:auto;font-size:12px">Exportar CSV</a></h2>`;
  if (!reg.entradas.length) h += '<div class="empty">Aún no hay cambios. Edite celdas en la vista MdC.</div>';
  else {
    h += '<div class="scroll tall"><table class="t reg"><tr><th>Fecha</th><th style="text-align:left">Quién</th><th style="text-align:left">Descripción</th><th style="text-align:left">Celdas</th><th style="text-align:left">MdC</th><th></th></tr>';
    for (const e of reg.entradas) {
      const codes = [...new Set(e.cells.map(c => c.code))];
      const cells = [...new Set(e.cells.map(c => `${c.sheet}!${c.addr}`))];
      const ex = e.cells[0];
      h += `<tr><td>${esc(e.ts.replace('T', ' '))}</td><td style="text-align:left">${esc((e.usuario || '').replace(' (anfitrión)', ''))}</td><td class="lab">${esc(e.label || '')}<small>${esc(String(ex.before ?? '∅'))} → ${esc(String(ex.after ?? '∅'))}</small></td>
        <td class="lab" style="text-align:left">${cells.length > 3 ? `${esc(cells[0])} … (${cells.length})` : cells.map(c => `<a href="#" data-go="${esc(c.replace('!', '|'))}|${esc(codes[0])}">${esc(c)}</a>`).join(', ')}</td>
        <td style="text-align:left">${codes.map(c => `<span class="pill" style="background:${color(c)}">${AL(c)}</span>`).join('')}</td>
        <td><button class="mini" data-rev="${e.id}" title="Deshacer este cambio">Deshacer</button></td></tr>`;
    }
    h += '</table></div>';
  }
  h += '<div class="mfoot"><span style="flex:1"></span><button class="ghost" id="regCerrar">Cerrar</button></div>';
  box.innerHTML = h;
  $('#regModal').hidden = false;
  $('#regCerrar').onclick = () => { $('#regModal').hidden = true; };
  box.querySelectorAll('[data-go]').forEach(x => x.onclick = ev => { ev.preventDefault(); const [s_, a, c] = x.dataset.go.split('|'); $('#regModal').hidden = true; openAt(s_, a, c); });
  box.querySelectorAll('[data-rev]').forEach(x => x.onclick = async () => {
    try { await api(`/api/registro/${x.dataset.rev}/revertir`, { method: 'POST' }); toast('Cambio deshecho'); await refreshAll(); abrirRegistro(); }
    catch (e) { toast(e.message, true); }
  });
}
async function openAt(sheet, addr, code) {
  const desde = lugar();
  if (code && S.codes.includes(code) && code !== S.active) setActive(code);
  setView('hoja', desde);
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
  const n = nSel();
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
  const celdas = () => celdasSel();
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
  const celdas = celdasSel();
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

/* ---------------------------------------------------------------- selección y edición de muchas celdas a la vez
   - Ctrl+clic (o Ctrl+arrastrar) agrega otra zona; Shift+clic extiende la zona activa.
   - Clic en la letra de una columna o el número de una fila la selecciona entera (arrastrar = varias; Ctrl/Shift igual).
   - Ctrl+A o clic en la esquina: toda la hoja.
   - Escribir y Enter (o Ctrl+Enter): el mismo valor en toda la selección; una fórmula se ajusta a cada celda.
   - Ctrl+D / Ctrl+R: rellenar hacia abajo / a la derecha desde la primera fila / columna de cada zona (si la zona es de
     una fila, desde la fila de arriba). Cada MdC del ámbito se rellena desde SU propia celda.
   - Clic derecho → «Operar sobre la selección»: sumar, restar, multiplicar, dividir, subir/bajar % o poner un valor. */
function fijarZona(anchor, sel) {                       // la zona activa, sin mover la vista
  S.anchor = anchor; S.sel = sel;
  const A = activa();
  $('#addr').textContent = addrOf(A.vr, A.c);
  const d = cellData(S.rowMap[A.vr], A.c);
  if (document.activeElement !== $('#fx')) $('#fx').value = d && d.content != null ? String(d.content) : '';
  renderGrid();
}
function seleccionarTodo() {
  if (S.view !== 'hoja' || !S.info) return;
  S.extra = [];
  fijarZona({ vr: 0, c: 1 }, { vr: S.rowMap.length - 1, c: S.colX.length - 1 });
  loadInspector(); $('#grid').focus();
}
function rellenar(dir) {
  const cambios = [], vistos = new Set();
  for (const [ra, rb, ca, cb] of selRects()) {
    if (dir === 'abajo') {
      const src = ra === rb ? ra - 1 : ra, desde = ra === rb ? ra : ra + 1;
      if (src < 0) continue;
      for (let c = ca; c <= cb; c++) for (let v = desde; v <= rb; v++) {
        const addr = addrOf(v, c); if (vistos.has(addr)) continue; vistos.add(addr);
        cambios.push({ addr, copiar_de: addrOf(src, c), ambito: [...S.scope] });
      }
    } else {
      const src = ca === cb ? ca - 1 : ca, desde = ca === cb ? ca : ca + 1;
      if (src < 1) continue;
      for (let v = ra; v <= rb; v++) for (let c = desde; c <= cb; c++) {
        const addr = addrOf(v, c); if (vistos.has(addr)) continue; vistos.add(addr);
        cambios.push({ addr, copiar_de: addrOf(v, src), ambito: [...S.scope] });
      }
    }
  }
  if (!cambios.length) return toast(dir === 'abajo' ? 'No hay una fila de arriba desde donde rellenar.' : 'No hay una columna a la izquierda desde donde rellenar.', true);
  if (cambios.length > 3000 && !confirm(`¿Rellenar ${NF0.format(cambios.length)} celdas en ${ALS(S.scope)}?`)) return;
  commit(cambios, `Rellenar ${dir === 'abajo' ? 'hacia abajo' : 'a la derecha'} ${rangoTexto()}`);
}
function dialogoOperar() {
  if (S.view !== 'hoja') return;
  const n = nSel(), box = $('#operarBox');
  let ult = {}; try { ult = JSON.parse(localStorage.getItem('operar_ult') || '{}'); } catch (e) { }
  const OPS = [['porcentaje', 'Subir / bajar %'], ['multiplicar', 'Multiplicar ×'], ['dividir', 'Dividir ÷'],
    ['sumar', 'Sumar +'], ['restar', 'Restar −'], ['poner', 'Poner este valor']];
  const op0 = OPS.some(o => o[0] === ult.op) ? ult.op : 'porcentaje';
  box.innerHTML = `<h2>Operar sobre la selección <span class="sub">${NF0.format(n)} celda${n > 1 ? 's' : ''} (${esc(rangoTexto())}) en ${esc(ALS(S.scope))}</span></h2>
    <div class="opgrid">${OPS.map(([k, t]) => `<label><input type="radio" name="opK" value="${k}" ${k === op0 ? 'checked' : ''}> ${t}</label>`).join('')}</div>
    <label>Valor <input type="text" id="opVal" value="${esc(ult.valor ?? '')}" placeholder="p. ej. 5 · -3,5 · 1,05" spellcheck="false" autocomplete="off"></label>
    <span id="opEj" class="hint"></span>
    <label class="tog" style="margin-top:8px"><input type="checkbox" id="opVacias" ${ult.vacias === false ? '' : 'checked'}> Saltar celdas vacías (no las llena)</label>
    <p class="hint">En un número se calcula directo. En una fórmula queda <code>=(fórmula)×valor</code> y sigue viva. El texto no cambia.
      «Poner este valor» escribe lo mismo en todas (una fórmula se ajusta a cada celda). Ctrl+Z deshace todo junto.</p>
    <div class="mfoot"><span style="flex:1"></span><button class="ghost" id="opNo">Cancelar</button><button class="primary" id="opOk">Aplicar</button></div>`;
  $('#operarModal').hidden = false;
  const cerrar = () => { $('#operarModal').hidden = true; $('#grid').focus(); };
  const ej = () => {
    const k = box.querySelector('[name=opK]:checked').value, t = $('#opVal').value, x = numPegado(t.replace('%', ''));
    $('#opVacias').parentElement.style.visibility = k === 'poner' ? 'hidden' : '';
    $('#opEj').textContent = k === 'poner' || x == null ? '' : k === 'porcentaje' ? `100 → ${fmt(100 * (1 + x / 100))}` : `100 → ${fmt({ multiplicar: 100 * x, dividir: x ? 100 / x : NaN, sumar: 100 + x, restar: 100 - x }[k])}`;
  };
  box.querySelectorAll('[name=opK]').forEach(r => r.onchange = ej); $('#opVal').oninput = ej; ej();
  $('#opNo').onclick = cerrar;
  $('#operarModal').onclick = e => { if (e.target.id === 'operarModal') cerrar(); };
  $('#opVal').addEventListener('keydown', e => { e.stopPropagation(); if (e.key === 'Enter') $('#opOk').click(); if (e.key === 'Escape') cerrar(); });
  $('#opOk').onclick = () => {
    const k = box.querySelector('[name=opK]:checked').value, t = $('#opVal').value.trim(), vacias = $('#opVacias').checked;
    const celdas = celdasSel(), amb = [...S.scope];
    let cambios, etiqueta;
    if (k === 'poner') {
      const act = addrOf(activa().vr, activa().c);
      cambios = celdas.map(addr => ({ addr, texto: t, ambito: amb, origen: act }));
      etiqueta = `${t.slice(0, 40)} → ${rangoTexto()}`;
    } else {
      let x = numPegado(k === 'porcentaje' ? t.replace('%', '') : t);
      if (x == null) return toast('Escriba un número (p. ej. 5 o 1,05).', true);
      if (k === 'dividir' && x === 0) return toast('No se puede dividir por 0.', true);
      etiqueta = `${k === 'porcentaje' ? (x >= 0 ? '+' : '') + fmt(x) + ' %' : k + ' ' + fmt(x)} → ${rangoTexto()}`;
      const operacion = k === 'porcentaje' ? 'multiplicar' : k, operando = k === 'porcentaje' ? 1 + x / 100 : x;
      cambios = celdas.map(addr => ({ addr, ambito: amb, operacion, operando, saltar_vacias: vacias }));
    }
    try { localStorage.setItem('operar_ult', JSON.stringify({ op: k, valor: t, vacias })); } catch (e) { }
    cerrar();
    commit(cambios, etiqueta);
  };
  $('#opVal').focus(); $('#opVal').select();
}
/* Encabezados: clic = columna/fila entera; arrastrar = varias; Ctrl agrega, Shift extiende. Se registra después de
   redimensionable(): si el clic cae en el borde (cambiar ancho), ese ya hizo preventDefault y aquí no se selecciona. */
(function seleccionPorEncabezado() {
  let arr = null;
  const colDe = ev => colAt(ev.clientX - $('#colhdr').getBoundingClientRect().left + $('#body').scrollLeft);
  const filaDe = ev => Math.max(0, Math.min(S.rowMap.length - 1, Math.floor((ev.clientY - $('#rowhdr').getBoundingClientRect().top + $('#body').scrollTop) / ROWH)));
  const zona = (tipo, a, b) => tipo === 'col'                // activa: arriba de la primera columna elegida
    ? fijarZona({ vr: 0, c: a }, { vr: S.rowMap.length - 1, c: b })
    : fijarZona({ vr: a, c: 1 }, { vr: b, c: S.colX.length - 1 });
  const empezar = (tipo, ev) => {
    if (ev.button !== 0 || ev.defaultPrevented || S.view !== 'hoja' || !S.info) return;
    ev.preventDefault(); $('#grid').focus();
    const i = tipo === 'col' ? colDe(ev) : filaDe(ev);
    let desde = i;
    if (ev.shiftKey) { const ref = S.anchor || S.sel; desde = tipo === 'col' ? ref.c : ref.vr; }
    else if (ev.ctrlKey || ev.metaKey) S.extra.push(selRange());
    else S.extra = [];
    arr = { tipo, desde };
    zona(tipo, desde, i);
  };
  $('#colhdr').addEventListener('mousedown', ev => empezar('col', ev));
  $('#rowhdr').addEventListener('mousedown', ev => empezar('fila', ev));
  document.addEventListener('mousemove', ev => {
    if (!arr) return;
    const i = arr.tipo === 'col' ? colDe(ev) : filaDe(ev);
    const ya = arr.tipo === 'col' ? S.sel.c : S.sel.vr;     // el extremo que se mueve
    if (i !== ya) zona(arr.tipo, arr.desde, i);
  });
  document.addEventListener('mouseup', () => { if (arr) { arr = null; loadInspector(); } });
  $('#corner').addEventListener('click', seleccionarTodo);
})();
