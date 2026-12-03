/* MdC Studio · panel derecho de la vista MdC: otro libro al lado.
   - Otro MdC del proyecto (solo lectura; puede seguir la hoja y el desplazamiento de la izquierda), o
   - el Anexo 7 (se edita aquí: Enter guarda la celda en el registro del Anexo; «Guardar» escribe una copia), o
   - el Dimensionado / un archivo «para comparar» (solo lectura).
   «Abrir en Excel» abre el archivo en el Excel del equipo donde corre la app. */
'use strict';
const P2 = { fmt: { excel: {}, comentarios: {}, notas: {} }, on: false, libro: null, tipo: null, code: null, sheet: null, hojas: [], info: null, blocks: new Map(),
  colX: [0], colW: [0], maxR: 1, maxC: 1, sel: null, sync: true, formulas: false, libros: [] };
const P2R = 22, P2BR = 60, P2BC = 26;

function p2Toggle(on) {
  P2.on = on ?? !P2.on;
  if (!P2.on && P2.ancho) { P2.ancho = false; $('#grid').hidden = false; }
  $('#pane2').hidden = !P2.on;
  $('#insp').hidden = P2.on;
  $('#btnPane2').classList.toggle('on', P2.on);
  $('#btnPane2').textContent = P2.on ? '◫ Cerrar el panel derecho' : '◫ Ver otro al lado';
  if (P2.on) p2Init(); else renderGrid();
  setTimeout(() => { renderGrid(); if (P2.on) p2Render(); }, 30);
}

async function p2Init(hoja) {
  try { P2.libros = (await api('/api/visor/libros')).libros; } catch (e) { P2.libros = []; }
  const otros = S.codes.filter(c => c !== S.active);
  if (!P2.libro) P2.libro = otros.length ? 'code:' + otros[0] : (P2.libros[0] ? 'lib:' + P2.libros[0].id : null);
  p2Head();
  if (P2.libro) await p2Abrir(P2.libro, hoja || (P2.sync && P2.libro.startsWith('code:') ? S.sheet : null));
}

function p2Head() {
  const box = $('#p2head');
  const opMdc = S.codes.map(c => `<option value="code:${c}" ${P2.libro === 'code:' + c ? 'selected' : ''}>${esc(AL(c))}${c === S.active ? ' (el de la izquierda)' : ''}</option>`).join('');
  const opLib = P2.libros.map(l => `<option value="lib:${esc(l.id)}" ${P2.libro === 'lib:' + l.id ? 'selected' : ''}>${esc({ anexo: 'Anexo 7', dimensionado: 'Dimensionado', mdc: 'Para comparar', otro: 'Apoyo' }[l.tipo] || l.tipo)} · ${esc(l.file)}</option>`).join('');
  const lib = p2LibroActual();
  box.innerHTML = `<select id="p2libro" class="sel" title="Libro que se ve a la derecha"><optgroup label="MdC del proyecto">${opMdc}</optgroup>${opLib ? `<optgroup label="Otros libros">${opLib}</optgroup>` : ''}</select>
    <select id="p2hoja" class="sel" title="Hoja">${P2.hojas.map(h => `<option ${h.sheet === P2.sheet ? 'selected' : ''}>${esc(h.sheet)}</option>`).join('')}</select>
    ${P2.tipo === 'code' ? `<label class="tog" title="Abre la misma hoja y se desplaza junto con la izquierda"><input type="checkbox" id="p2sync" ${P2.sync ? 'checked' : ''}> Seguir a la izquierda</label>` : ''}
    <label class="tog"><input type="checkbox" id="p2form" ${P2.formulas ? 'checked' : ''}> Fórmulas</label>
    <span class="ln-sp"></span>
    ${lib && lib.editable ? `<span class="hint" id="p2ned" title="Escriba sobre una celda (o Enter / F2), Enter confirma, Supr borra. Si cambia el Fee A1 o un deflactor (H, I, K, M, O) se rehacen los fees siguientes.">${lib.ediciones ? `✎ ${lib.ediciones} celda(s) sin guardar` : '✎ Editable como en Excel'}</span>
      <button class="mini primary" id="p2base" ${lib.ediciones ? '' : 'disabled'} title="Escribe las ediciones en el Anexo del proyecto (el anterior queda en _retirados). Las celdas quedan fijadas a mano: la actualización por bloque no las pisa.">Guardar en el Anexo del proyecto</button>
      <button class="mini" id="p2guardar" ${lib.ediciones ? '' : 'disabled'} title="Escribe una copia aparte (salida/anexo_editado_…) sin tocar el Anexo del proyecto">Guardar como copia</button>
      <button class="mini" id="p2desc" ${lib.ediciones ? '' : 'disabled'}>Descartar</button>` : ''}
    <button class="mini${P2.ancho ? ' on' : ''}" id="p2ancho" title="Usa todo el ancho para este libro (oculta la grilla de la izquierda)">${P2.ancho ? '⤡ Reducir' : '⤢ Ampliar'}</button>
    <button class="mini" id="p2excel" title="Abre el archivo en el Excel de este equipo">Abrir en Excel</button>
    <button class="mini" id="p2dl">⬇</button>`;
  $('#p2libro').onchange = e => p2Abrir(e.target.value, null);
  $('#p2hoja').onchange = e => p2Hoja(e.target.value);
  if ($('#p2sync')) $('#p2sync').onchange = e => { P2.sync = e.target.checked; if (P2.sync) p2Seguir(); };
  $('#p2form').onchange = e => { P2.formulas = e.target.checked; p2Render(); };
  $('#p2ancho').onclick = () => p2Ancho(!P2.ancho);
  $('#p2excel').onclick = async () => {
    try { const r = await api('/api/abrir-excel', { method: 'POST', body: JSON.stringify({ id: p2Id() }) }); toast(r.mensaje + '. Al guardar en Excel, use «Releer archivos» en Archivos.'); }
    catch (e) { toast(e.message, true); }
  };
  $('#p2dl').onclick = () => { const id = p2Id(); const [t, f] = [id.split(':')[0], id.slice(4)]; download('/api/archivos/descargar?file=' + encodeURIComponent(f) + (t === 'cmp' ? '&comparar=1' : '')); };
  if ($('#p2guardar')) {
    const guardar = async reemplazar => {
      if (reemplazar && !confirm('Se escriben las ediciones en el Anexo del proyecto. La versión anterior queda en originales/_retirados (no se borra) y estas celdas quedan fijadas a mano: la actualización por bloque no las pisa (se pueden «Liberar» en la vista Anexo 7). ¿Continuar?')) return;
      try {
        const r = await api('/api/visor/guardar', { method: 'POST', body: JSON.stringify({ id: p2Id(), reemplazar }) });
        toast(r.reemplazado ? `Anexo del proyecto guardado: ${r.celdas} celda(s), fijadas a mano` : `Copia guardada (${r.celdas} celdas): ${r.salida.split(/[\\/]/).slice(-2).join('/')}`);
        await p2Init(P2.sheet);
      } catch (e) { toast(e.message, true); }
    };
    $('#p2guardar').onclick = () => guardar(false);
    $('#p2base').onclick = () => guardar(true);
    $('#p2desc').onclick = async () => { if (!confirm('Descartar todas las ediciones del Anexo hechas aquí?')) return; await api('/api/visor/descartar', { method: 'POST', body: JSON.stringify({ id: p2Id() }) }); await p2Init(P2.sheet); };
  }
}
async function p2Editar(texto) {
  const r = await api('/api/visor/editar', { method: 'POST', body: JSON.stringify({ id: P2.libro.slice(4), sheet: P2.sheet, addr: P2.sel, texto }) });
  const lib = p2LibroActual(); if (lib) lib.ediciones = r.ediciones;
  P2.blocks.clear(); p2Head(); p2Render();
  if (r.cadena && r.cadena.length) toast(`Fees rehechos con el deflactor: ${r.cadena.join(', ')}`);
  return r;
}
function p2Visible() {
  const b = $('#p2body'), [c, r] = splitAddr(P2.sel), y = (r - 1) * P2R, x0 = P2.colX[c - 1] || 0, x1 = P2.colX[c] || x0;
  if (y < b.scrollTop) b.scrollTop = y; else if (y + P2R > b.scrollTop + b.clientHeight) b.scrollTop = y + P2R - b.clientHeight;
  if (x0 < b.scrollLeft) b.scrollLeft = x0; else if (x1 > b.scrollLeft + b.clientWidth) b.scrollLeft = x1 - b.clientWidth;
}
function p2Ancho(on) {
  P2.ancho = on;
  $('#grid').hidden = on;
  p2Head(); setTimeout(() => { if (!on) renderGrid(); p2Render(); }, 30);
}
const p2LibroActual = () => P2.tipo === 'lib' ? P2.libros.find(l => 'lib:' + l.id === P2.libro) : null;
const p2Id = () => P2.tipo === 'code' ? 'mdc:' + (S.mdcs.find(m => m.code === P2.code) || {}).file : P2.libro.slice(4);

async function p2Abrir(libro, hoja) {
  P2.libro = libro; P2.tipo = libro.split(':')[0]; P2.blocks.clear();
  if (P2.tipo === 'code') {
    P2.code = libro.slice(5);
    P2.hojas = S.sheets.filter(s => (s.present || []).includes(P2.code)).map(s => ({ sheet: s.sheet }));
  } else {
    P2.code = null;
    try { P2.hojas = (await api('/api/visor/hojas?id=' + encodeURIComponent(libro.slice(4)))).hojas; }
    catch (e) { toast(e.message, true); P2.hojas = []; }
  }
  if (!hoja && P2.tipo === 'code' && P2.sync) hoja = S.sheet;          // seguir a la izquierda
  const visibles = P2.hojas.filter(h => h.state !== 'hidden');
  await p2Hoja(hoja && P2.hojas.some(h => h.sheet === hoja) ? hoja : (visibles[0] || P2.hojas[0] || {}).sheet);
}

async function p2Hoja(sheet) {
  if (!sheet) { p2Head(); $('#p2layer').innerHTML = ''; return; }
  P2.sheet = sheet; P2.blocks.clear(); P2.sel = null;
  let widths = {};
  if (P2.tipo === 'code') {
    const info = await api('/api/hoja?sheet=' + encodeURIComponent(sheet));
    P2.maxR = info.max_row; P2.maxC = info.max_col; widths = info.widths || {};
  } else {
    const h = P2.hojas.find(x => x.sheet === sheet); P2.maxR = h.max_row; P2.maxC = h.max_col;
  }
  const n = Math.max(P2.maxC + 2, 12);
  P2.colW = [0]; P2.colX = [0];
  for (let c = 1; c <= n; c++) {
    const w = widths[c] ?? widths[String(c)];
    const px = w === undefined ? 84 : (w === 0 ? 0 : Math.max(18, Math.round(w * 7 + 5)));
    P2.colW.push(px); P2.colX.push(P2.colX[c - 1] + px);
  }
  Anchos.aplicar('p2:' + p2Clave() + ':' + sheet, P2.colW, P2.colX);
  $('#p2spacer').style.width = P2.colX[n] + 'px';
  $('#p2spacer').style.height = (P2.maxR + 3) * P2R + 'px';
  const seguir = P2.sync && P2.tipo === 'code' && sheet === S.sheet && !S.diffOnly;
  $('#p2body').scrollTop = seguir ? $('#body').scrollTop : 0; $('#p2body').scrollLeft = seguir ? $('#body').scrollLeft : 0;
  P2.fmt = { excel: {}, comentarios: {}, notas: {} };
  p2Head(); p2Fx(); p2Render(); p2Formato();
}
async function p2Formato() {
  const sheet = P2.sheet;
  try {
    const url = P2.tipo === 'code' ? `/api/formato?sheet=${encodeURIComponent(sheet)}&code=${encodeURIComponent(P2.code)}`
      : `/api/visor/formato?id=${encodeURIComponent(P2.libro.slice(4))}&sheet=${encodeURIComponent(sheet)}`;
    const f = await api(url);
    if (sheet === P2.sheet) { P2.fmt = f; p2Render(); p2Fx(); }
  } catch (e) { }
}
const p2Clave = () => P2.tipo === 'code' ? P2.code : 'archivo:' + P2.libro.slice(4).split(':').pop().split('/').pop();

function p2Render() {
  if (!P2.on || !P2.sheet) return;
  const body = $('#p2body'), H = body.clientHeight, W = body.clientWidth, st = body.scrollTop, sl = body.scrollLeft;
  const r0 = Math.max(1, Math.floor(st / P2R) + 1), r1 = Math.min(P2.maxR + 2, r0 + Math.ceil(H / P2R) + 1);
  let c0 = 1; while (c0 < P2.colX.length - 1 && P2.colX[c0] < sl) c0++;
  c0 = Math.max(1, c0 - 1);
  let c1 = c0; while (c1 < P2.colX.length - 1 && P2.colX[c1 - 1] < sl + W) c1++;
  // encabezados
  let ch = '', rh = '';
  for (let c = c0; c <= c1; c++) ch += `<div class="ch" style="left:${P2.colX[c - 1] - sl}px;width:${P2.colW[c]}px">${colName(c)}</div>`;
  for (let r = r0; r <= r1; r++) rh += `<div class="rh" style="top:${(r - 1) * P2R - st}px">${r}</div>`;
  $('#p2colhdr').innerHTML = ch; $('#p2rowhdr').innerHTML = rh;
  // celdas
  const need = new Set();
  for (let br = Math.floor((r0 - 1) / P2BR); br <= Math.floor((r1 - 1) / P2BR); br++)
    for (let bc = Math.floor((c0 - 1) / P2BC); bc <= Math.floor((c1 - 1) / P2BC); bc++) need.add(br + ':' + bc);
  let h = '';
  for (const k of need) {
    const blk = P2.blocks.get(k);
    if (!blk) { p2Cargar(k); continue; }
    for (const x of blk) {
      const [r, c] = x;
      if (r < r0 || r > r1 || c < c0 || c > c1 || !P2.colW[c]) continue;
      let txt, cls = 'c';
      if (P2.tipo === 'code') {
        const val = x[2][S.codes.indexOf(P2.code)], shown = x[3], fl = x[4];
        txt = P2.formulas && fl & 8 ? shown : (val ?? (fl & 8 ? '' : shown));
        if (fl & 1) cls += ' d';
        if (fl & 8) cls += ' f';
      } else {
        const shown = x[2], val = x[3], fl = x[4];
        txt = P2.formulas && fl & 2 ? shown : (fl & 4 ? '⟳ ' + shown : (val ?? (fl & 2 ? '' : shown)));
        if (fl & 1) cls += ' e';
        if (fl & 8) cls += ' man';
      }
      if (typeof txt === 'number') cls += ' n';
      const addr = colName(c) + r;
      if (addr === P2.sel) cls += ' cur';
      const ex = P2.fmt.excel[addr], nt = P2.fmt.notas[addr], cm = P2.fmt.comentarios[addr];
      let sty = '';
      const bg = (nt && nt.color) || (S.verColores && ex && ex[0] ? '#' + ex[0] : null);
      if (bg) sty += `background:${bg};`;
      if (S.verColores && ex && ex[1]) sty += `color:#${ex[1]};`;
      else if (bg) sty += 'color:#111827;';
      if (S.verColores && ex && ex[2]) sty += 'font-weight:700;';
      if (cm) cls += ' cm';
      if (nt && nt.nota) cls += ' nt';
      const tit = cm || (nt && nt.nota) ? ` title="${esc((cm ? 'Comentario de Excel' + (cm.autor ? ' (' + cm.autor + ')' : '') + ':\n' + cm.texto : '') + (nt && nt.nota ? (cm ? '\n\n' : '') + 'Nota: ' + nt.nota : ''))}"` : '';
      h += `<div class="${cls}" data-a="${addr}"${tit} style="top:${(r - 1) * P2R}px;left:${P2.colX[c - 1]}px;width:${P2.colW[c]}px;${sty}">${esc(fmt(txt))}</div>`;
    }
  }
  $('#p2layer').innerHTML = h;
}

async function p2Cargar(k) {
  if (P2.blocks.has(k) || P2['_l' + k]) return;
  P2['_l' + k] = true;
  const [br, bc] = k.split(':').map(Number);
  const r0 = br * P2BR + 1, r1 = r0 + P2BR - 1, c0 = bc * P2BC + 1, c1 = c0 + P2BC - 1, sheet = P2.sheet;
  try {
    const url = P2.tipo === 'code'
      ? `/api/bloque?sheet=${encodeURIComponent(sheet)}&r0=${r0}&r1=${r1}&c0=${c0}&c1=${c1}&activo=${P2.code}`
      : `/api/visor/bloque?id=${encodeURIComponent(P2.libro.slice(4))}&sheet=${encodeURIComponent(sheet)}&r0=${r0}&r1=${r1}&c0=${c0}&c1=${c1}`;
    const d = await api(url);
    if (sheet === P2.sheet) { P2.blocks.set(k, d.cells); p2Render(); }
  } catch (e) { toast(e.message, true); }
  finally { delete P2['_l' + k]; }
}

function p2Celda(addr) {
  const [c, r] = splitAddr(addr);
  for (const blk of P2.blocks.values()) for (const x of blk) if (x[0] === r && x[1] === c) return x;
  return null;
}
function p2Fx() {
  const lib = p2LibroActual(), x = P2.sel ? p2Celda(P2.sel) : null;
  const content = x ? (P2.tipo === 'code' ? x[3] : x[2]) : '';
  $('#p2addr').textContent = P2.sel || '';
  const cm = P2.sel && P2.fmt.comentarios[P2.sel], nt = P2.sel && P2.fmt.notas[P2.sel];
  $('#p2nota').innerHTML = P2.sel ? `${cm ? `<span class="p2cm" title="${esc(cm.texto)}">💬 ${esc(cm.texto.slice(0, 90))}${cm.texto.length > 90 ? '…' : ''}</span>` : ''}
    ${nt && nt.nota ? `<span class="p2nt" title="${esc(nt.nota)}">✎ ${esc(nt.nota.slice(0, 60))}</span>` : ''}
    ${PALETA.slice(0, 5).map(c => `<button class="swb" data-p2col="${c}" style="background:${c}" title="Pintar"></button>`).join('')}
    <button class="mini" data-p2col="" title="Quitar color">✕</button><button class="mini" id="p2comentar" title="Comentario propio">💬 Comentar</button>` : '';
  $('#p2nota').querySelectorAll('[data-p2col]').forEach(b => b.onclick = () => p2Anotar({ color: b.dataset.p2col }));
  if ($('#p2comentar')) $('#p2comentar').onclick = () => {
    const t = prompt(`Comentario para ${P2.sel} (vacío = quitar):`, (nt && nt.nota) || '');
    if (t !== null) p2Anotar({ nota: t });
  };
  const fx = $('#p2fx');
  fx.value = content ?? '';
  fx.readOnly = !(lib && lib.editable);
  fx.placeholder = lib && lib.editable ? 'Elija una celda del Anexo y escriba; Enter guarda (fórmulas en inglés: =SUM(A1:A3))' : 'Solo lectura';
}

async function p2Anotar(cuerpo) {
  try {
    await api('/api/notas', { method: 'POST', body: JSON.stringify({ claves: [p2Clave()], sheet: P2.sheet, celdas: [P2.sel], ...cuerpo }) });
    await p2Formato();
    if (P2.tipo === 'code' && P2.code === S.active && P2.sheet === S.sheet) loadFmt();
  } catch (e) { toast(e.message, true); }
}
(function p2Wire() {
  const body = $('#p2body');
  body.addEventListener('scroll', () => p2Render());
  window.addEventListener('resize', () => p2Render());
  $('#p2layer').addEventListener('click', ev => {
    const el = ev.target.closest('[data-a]'); if (!el) return;
    P2.sel = el.dataset.a; p2Fx(); p2Render();
  });
  body.addEventListener('click', ev => {
    if (ev.target.closest('[data-a]')) return;
    const rect = $('#p2layer').getBoundingClientRect();
    const y = ev.clientY - rect.top, x = ev.clientX - rect.left;
    const r = Math.floor(y / P2R) + 1; let c = 1; while (c < P2.colX.length - 1 && P2.colX[c] <= x) c++;
    if (r >= 1) { P2.sel = colName(c) + r; p2Fx(); p2Render(); }
  });
  $('#p2fx').addEventListener('keydown', async ev => {
    ev.stopPropagation();
    if (ev.key !== 'Enter' || $('#p2fx').readOnly || !P2.sel) return;
    ev.preventDefault();
    try {
      await p2Editar($('#p2fx').value);
      const [c, rr] = splitAddr(P2.sel); P2.sel = colName(c) + (rr + 1); setTimeout(p2Fx, 300);
      $('#p2body').focus();
    } catch (e) { toast(e.message, true); }
  });
  // teclado como en Excel sobre la grilla de la derecha
  body.tabIndex = 0;
  body.addEventListener('mousedown', () => setTimeout(() => body.focus({ preventScroll: true }), 0));
  body.addEventListener('keydown', async ev => {
    if (!P2.sel || ev.ctrlKey || ev.metaKey || ev.altKey) return;
    const mv = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0], Tab: [ev.shiftKey ? -1 : 1, 0] }[ev.key];
    const fx = $('#p2fx');
    if (mv) {
      ev.preventDefault(); ev.stopPropagation();
      const [c, r] = splitAddr(P2.sel);
      P2.sel = colName(Math.max(1, c + mv[0])) + Math.max(1, r + mv[1]);
      p2Fx(); p2Render(); p2Visible();
    } else if ((ev.key === 'Enter' || ev.key === 'F2') && !fx.readOnly) {
      ev.preventDefault(); ev.stopPropagation(); fx.focus(); fx.setSelectionRange(fx.value.length, fx.value.length);
    } else if ((ev.key === 'Delete' || ev.key === 'Backspace') && !fx.readOnly) {
      ev.preventDefault(); ev.stopPropagation();
      try { await p2Editar(''); p2Fx(); } catch (e) { toast(e.message, true); }
    } else if (ev.key.length === 1 && !fx.readOnly) {
      ev.preventDefault(); ev.stopPropagation(); fx.value = ev.key; fx.focus();
    }
  });
  $('#btnPane2').onclick = () => p2Toggle();
  // seguir a la izquierda: misma hoja y mismo desplazamiento
  $('#body').addEventListener('scroll', () => {
    if (!P2.on || !P2.sync || P2.tipo !== 'code' || P2.sheet !== S.sheet || S.diffOnly) return;
    $('#p2body').scrollTop = $('#body').scrollTop; $('#p2body').scrollLeft = $('#body').scrollLeft;
  });
})();
function p2Seguir() {
  if (!P2.on || !P2.sync || P2.tipo !== 'code') return;
  if (P2.sheet !== S.sheet) p2Hoja(S.sheet);
  else if (!S.diffOnly) { $('#p2body').scrollTop = $('#body').scrollTop; $('#p2body').scrollLeft = $('#body').scrollLeft; }
}
const _openSheetIzq = openSheet;
openSheet = async function (...a) { await _openSheetIzq(...a); p2Seguir(); };   // eslint-disable-line no-global-assign
const _setActiveIzq = setActive;
setActive = function (code) { _setActiveIzq(code); if (P2.on) p2Head(); };       // eslint-disable-line no-global-assign

redimensionable($('#p2colhdr'), {
  grid: () => P2.on && P2.colW ? { colW: P2.colW, colX: P2.colX, clave: 'p2:' + p2Clave() + ':' + P2.sheet } : null,
  scroll: () => $('#p2body').scrollLeft,
  textos: c => { const re = new RegExp('^' + colName(c) + '\\d+$'); return [...document.querySelectorAll('#p2layer .c[data-a]')].filter(e => re.test(e.dataset.a)).map(e => e.textContent); },
  redibujar: () => { $('#p2spacer').style.width = P2.colX[P2.colX.length - 1] + 'px'; p2Render(); },
  reiniciar: () => p2Hoja(P2.sheet),
  esquina: $('#p2corner'),
});
