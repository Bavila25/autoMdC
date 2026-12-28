/* MdC Studio · Comparar lado a lado (vista MdC con el panel derecho abierto).
   Izquierda: el MdC del proyecto, editable y con sus ediciones. Derecha: otro MdC del proyecto o un libro «para comparar».
   Las celdas distintas de la hoja se marcan en los dos lados y se recalculan al editar (app/lado.py):
     f fórmula o dato distinto · v mismo contenido, otro valor · a solo a la izquierda · b solo a la derecha
   Mientras compara, las dos grillas quedan a la par: misma altura, mismos anchos de columna y desplazamiento conjunto
   (en los dos sentidos), así la fila N de un lado está junto a la fila N del otro. ◀ ▶ y F8 de arriba recorren estas
   diferencias; la barra muestra la celda del otro lado y «⇐ Traer» copia lo seleccionado (con vista previa). */
const LD = { on: true, filtro: null, mapa: new Map(), lista: [], n: {}, i: -1, seq: 0, timer: null, estado: '', clave: '', mov: null, movT: null };
try { LD.on = localStorage.getItem('mdc_lado') !== '0'; } catch (e) { }
const LD_TIPO = { f: ['Fórmula o dato distinto', 'ld-f'], v: ['Mismo contenido, otro valor', 'ld-v'], a: ['Solo a la izquierda', 'ld-a'], b: ['Solo a la derecha', 'ld-b'] };
const LD_CORTO = { f: 'fórmula/dato', v: 'valor', a: 'solo izq.', b: 'solo der.' };

/* El libro de la derecha, si se puede comparar con el de la izquierda: 'code:B12' o el id del archivo («cmp:…»). */
function ldFuente() {
  if (!P2.on || !P2.libro || !S.active) return null;
  if (P2.tipo === 'code') return P2.code && P2.code !== S.active ? 'code:' + P2.code : null;
  const l = P2.libroActual(), id = P2.libro.slice(4);
  return (l && l.tipo === 'mdc') || /^(cmp|ret):/.test(id) ? id : null;
}
function ldOn() { return LD.on && !!ldFuente() && P2.sheet === S.sheet; }
function ldClase(a) {
  if (!LD.mapa.size || !ldOn()) return '';
  const t = LD.mapa.get(a);
  return t ? ' ' + LD_TIPO[t][1] + (LD.lista[LD.i] === a ? ' ld-cur' : '') : '';
}
/* Id del libro de la derecha para «Traer fórmulas» (Fuente de app/traer.py). */
function ldOrigen() {
  if (P2.tipo === 'code') { const m = S.mdcs.find(x => x.code === P2.code); return m ? 'mdc:' + m.file : null; }
  return P2.libro.slice(4);
}
const ldNombreDer = () => P2.tipo === 'code' ? AL(P2.code) : lnCortoNombre((P2.libro || '').split('/').pop().replace(/^lib:(cmp|ret|mdc):/, ''));
const ldAddr = () => addrOf(activa().vr, activa().c);
/* Nombre corto para la barra: el MdC, o «Indep · archivo» si es un archivo para comparar (el nombre completo, al pasar el mouse). */
function ldCorto() {
  if (P2.tipo === 'code') return AL(P2.code);
  const l = P2.libroActual();
  return (l && l.escenario ? AL(l.escenario) + ' · ' : '') + 'archivo';
}
/* Las diferencias que recorren ◀ ▶: todas, o solo las del tipo elegido en la barra. */
const ldRecorre = () => LD.filtro ? LD.lista.filter(a => LD.mapa.get(a) === LD.filtro) : LD.lista;

/* ---------------------------------------------------------------- diferencias de la hoja */
function ldRefrescar(espera = 120) {
  clearTimeout(LD.timer);
  LD.timer = setTimeout(ldCargar, espera);
}
async function ldCargar() {
  const src = ldFuente();
  if (!LD.on || !src || P2.sheet !== S.sheet) { ldLimpiar(); ldBarra(); return; }
  const clave = `${S.active}|${src}|${S.sheet}`, seq = ++LD.seq;
  if (clave !== LD.clave) { LD.i = -1; LD.clave = clave; }
  LD.estado = 'cargando'; ldBarra();
  let d;
  try { d = await api(`/api/lado/diferencias?code=${encodeURIComponent(S.active)}&otro=${encodeURIComponent(src)}&sheet=${encodeURIComponent(S.sheet)}`); }
  catch (e) { if (seq === LD.seq) { LD.estado = 'error:' + e.message; ldLimpiar(); ldBarra(); } return; }
  if (seq !== LD.seq) return;
  LD.lista = d.celdas.map(x => x[0]);
  LD.mapa = new Map(d.celdas);
  LD.n = d.n;
  if (LD.filtro && !LD.n[LD.filtro]) LD.filtro = null;
  LD.estado = d.hoja_en_otro ? '' : 'sin-hoja';
  LD.i = LD.lista.indexOf(ldAddr());
  ldBarra(); renderGrid(); P2.render();
}
function ldLimpiar() { LD.mapa = new Map(); LD.lista = []; LD.n = {}; }

/* ---------------------------------------------------------------- las dos grillas a la par */
/* Clase «lado» en #main: encabezado igual de alto sobre cada grilla (sin la barra ƒx ni las notas del panel), y la
   derecha con los anchos de columna de la izquierda. Al salir, la derecha vuelve a sus anchos. */
function ldDiseno() {
  const on = ldOn(), main = $('#main'), antes = main.classList.contains('lado');
  main.classList.toggle('lado', on);
  if (on) {
    $('#ldIzq').innerHTML = `<span class="pill" style="background:${color(S.active)}">${esc(AL(S.active))}</span>
      <span class="ld-rol">se edita aquí</span><span class="ld-hoja">${esc(S.sheet)}</span>`;
    ldColumnas();
    if (P2.formulas !== S.formulas) { P2.formulas = S.formulas; P2.head(); }
  } else if (P2.anchosLado) {
    P2.anchosLado = false;
    if (P2.on && P2.sheet) P2.hoja(P2.sheet);
  }
  if (on !== antes) { setTimeout(() => { renderGrid(); P2.render(); ldSinc('izq', true); }, 0); }
  ldPos();
}
function ldColumnas() {
  if (!ldOn() || !S.colW || S.colW.length < 2) return;
  const n = Math.max(S.colW.length - 1, P2.maxC + 2);
  const w = [0], x = [0];
  for (let c = 1; c <= n; c++) { w.push(S.colW[c] ?? 84); x.push(x[c - 1] + w[c]); }
  if (P2.anchosLado && P2.colX[n] === x[n] && P2.colW.length === w.length) return;
  P2.colW = w; P2.colX = x; P2.anchosLado = true;
  $('#p2spacer').style.width = x[n] + 'px';
  P2.render();
}
/* Desplazar uno mueve el otro. «de» manda hasta que deja de moverse: si un lado es más corto, no frena al otro. */
function ldSinc(de, forzar = false) {
  if (!ldOn() || S.diffOnly || P2.ancho) return;
  if (!forzar && LD.mov && LD.mov !== de) return;
  LD.mov = de; clearTimeout(LD.movT); LD.movT = setTimeout(() => { LD.mov = null; }, 120);
  const [a, b] = de === 'izq' ? [$('#body'), $('#p2body')] : [$('#p2body'), $('#body')];
  if (b.scrollTop !== a.scrollTop) b.scrollTop = a.scrollTop;
  if (b.scrollLeft !== a.scrollLeft) b.scrollLeft = a.scrollLeft;
}
$('#body').addEventListener('scroll', () => ldSinc('izq'));
$('#p2body').addEventListener('scroll', () => ldSinc('der'));

/* ---------------------------------------------------------------- barra de la comparación (a todo el ancho) */
function ldBarra() {
  const box = $('#ldBar'); if (!box) return;
  const src = ldFuente();
  box.hidden = !src;
  ldDiseno();
  if (!src) return;
  const total = LD.lista.length;
  let h = `<label class="tog" title="Marca en los dos lados las celdas de esta hoja que no son iguales y deja las dos grillas a la par"><input type="checkbox" id="ldOn" ${LD.on ? 'checked' : ''}> ≠ Comparar</label>`;
  if (LD.on) {
    if (P2.sheet !== S.sheet) h += `<span class="hint">La derecha muestra otra hoja: <button class="mini" id="ldMisma">Ir a ${esc(S.sheet)}</button></span>`;
    else if (LD.estado === 'cargando' && !total) h += '<span class="hint">Comparando…</span>';
    else if (LD.estado === 'sin-hoja') h += `<span class="hint">${esc(ldNombreDer())} no tiene la hoja ${esc(S.sheet)}.</span>`;
    else if (LD.estado.startsWith('error:')) h += `<span class="warn">${esc(LD.estado.slice(6))}</span>`;
    else if (!total) h += `<span class="ld-ok">✓ ${esc(S.sheet)} igual en ${esc(AL(S.active))} y ${esc(ldNombreDer())}</span>`;
    else {
      h += `<span class="ld-tot"><b>${NF0.format(total)}</b> distinta${total > 1 ? 's' : ''}</span>`;
      for (const t of 'fvab') if (LD.n[t]) h += `<button class="ld-chip ${LD_TIPO[t][1]}${LD.filtro === t ? ' on' : ''}" data-ldf="${t}" title="${LD_TIPO[t][0]}. Clic: ◀ ▶ recorren solo estas (otro clic, todas)">${NF0.format(LD.n[t])} ${LD_CORTO[t]}</button>`;
    }
    h += '<span id="ldCelda" class="ld-celda"></span>';
    if (total) h += `<button class="mini primary" id="ldTraer" title="Copia a ${esc(AL(S.active))} lo seleccionado tal como está en ${esc(ldNombreDer())} (a la derecha). Abre una vista previa: no cambia nada hasta confirmar.">⇐ Traer a ${esc(AL(S.active))}</button>`;
  }
  box.innerHTML = h;
  box.querySelector('#ldOn').onchange = e => {
    LD.on = e.target.checked;
    try { localStorage.setItem('mdc_lado', LD.on ? '1' : '0'); } catch (err) { }
    if (LD.on) ldRefrescar(0); else { ldLimpiar(); ldBarra(); renderGrid(); P2.render(); }
  };
  const on = (id, f) => { const el = box.querySelector('#' + id); if (el) el.onclick = f; };
  on('ldMisma', () => P2.hoja(S.sheet));
  on('ldTraer', ldTraer);
  box.querySelectorAll('[data-ldf]').forEach(b => b.onclick = () => {
    LD.filtro = LD.filtro === b.dataset.ldf ? null : b.dataset.ldf;
    ldBarra();
    if (LD.filtro && !ldRecorre().includes(ldAddr())) ldIr(1);
  });
  ldDetalle();
}
/* La celda elegida, del otro lado: qué tiene y qué vale (la de la izquierda se ve en la barra ƒx de arriba). */
function ldDetalle() {
  const box = $('#ldCelda'); if (!box) return;
  if (!ldOn()) { box.innerHTML = ''; box.dataset.firma = ''; return; }
  const a = ldAddr(), t = LD.mapa.get(a), x = P2.celda(a);
  let cont = null, val = null;
  if (x) {
    if (P2.tipo === 'code') { cont = x[3]; val = x[2][S.codes.indexOf(P2.code)]; }
    else { cont = x[2]; val = x[3]; }
  }
  const firma = [a, t, cont, val, P2.libro].join('|');
  if (box.dataset.firma === firma) return;
  box.dataset.firma = firma;
  const esF = typeof cont === 'string' && cont.startsWith('=');
  const txt = x ? (esF ? `<code>${esc(cont)}</code>${val != null ? ` = <b>${esc(fmt(val))}</b>` : ''}` : `<b>${esc(fmt(val ?? cont))}</b>`) : '<span class="hint">vacía</span>';
  box.innerHTML = `${t ? `<span class="ld-chip ${LD_TIPO[t][1]}">${LD_CORTO[t]}</span>` : ''}<span class="ld-quien">${esc(ldCorto())} ${esc(a)}:</span> ${txt}`;
  box.title = `${ldNombreDer()} ${a}: ${x ? (cont ?? '') + (esF && val != null ? ' = ' + fmt(val) : '') : 'vacía'}`;
}
/* Arriba, junto a ◀ ▶: la posición entre las diferencias de la comparación (sin comparar, la de la app). */
function ldPos() {
  const el = $('#diffPos'); if (!el || !S.sel) return;
  if (ldOn()) {
    const L = ldRecorre(), n = L.length, i = L.indexOf(ldAddr());
    el.textContent = n ? (i >= 0 ? `${NF0.format(i + 1)} / ${NF0.format(n)} ≠` : `${NF0.format(n)} ≠`) : '≠ 0';
    el.title = 'Diferencias con el libro de la derecha (F8 / Mayús+F8)';
  } else if (el.textContent.endsWith('≠') || el.textContent === '≠ 0') {
    const i = S.diffCells.indexOf(ldAddr());
    el.textContent = S.diffCells.length ? (i >= 0 ? `${i + 1} / ${S.diffCells.length}` : `${S.diffCells.length} dif.`) : 'sin dif.';
    el.title = '';
  }
}

/* ---------------------------------------------------------------- navegar y traer */
function ldIr(k) {
  const L = ldRecorre(), n = L.length; if (!n) return;
  const aqui = L.indexOf(ldAddr());
  let i;
  if (aqui >= 0) i = (aqui + k + n) % n;
  else {                                                  // desde la celda en la que está
    const [c0, r0] = splitAddr(ldAddr());
    const j = L.findIndex(a => { const [c, r] = splitAddr(a); return r > r0 || (r === r0 && c > c0); });
    i = k > 0 ? (j < 0 ? 0 : j) : (j <= 0 ? n - 1 : j - 1);
  }
  LD.i = LD.lista.indexOf(L[i]);
  goTo(L[i]);
}
function ldTraer() {
  const origen = ldOrigen();
  if (!origen) return toast('No se sabe de qué libro traer.', true);
  TR.abrir({ origen, hoja: S.sheet, rango: rangoTexto(), destinos: [S.active], despues: () => ldRefrescar(0) });
}

/* La celda elegida a la izquierda también se marca a la derecha. */
function ldSeguirCelda() {
  if (!ldOn()) return;
  const a = ldAddr();
  LD.i = LD.lista.indexOf(a);
  if (P2.sel !== a || P2.fin) { P2.sel = a; P2.fin = null; P2.render(); }
  ldDetalle(); ldPos();
}

/* ---------------------------------------------------------------- abrir desde Comparar */
/* a, b: ids de Comparar («mdc:…», «cmp:…», «ret:…»). El que está en el proyecto va a la izquierda (si los dos, A). */
async function ldAbrir(a, b, hoja, addr) {
  const proy = id => { const f = (CP.fuentes || []).find(x => x.id === id && x.grupo === 'En el proyecto'); return f ? f.code : null; };
  let izq = proy(a), der = b;
  if (!izq) { izq = proy(b); der = a; }
  if (!izq) return toast('Para comparar lado a lado, uno de los dos tiene que ser un MdC del proyecto (es el que se edita).', true);
  const dc = proy(der);
  LD.on = true;
  try { localStorage.setItem('mdc_lado', '1'); } catch (e) { }
  if (P2.ancho) p2Ancho(false);
  await openAt(hoja || S.sheet || 'PRICING', addr || 'A1', izq);
  const libro = dc ? 'code:' + dc : 'lib:' + der;
  if (!dc && !P2.libros.some(l => 'lib:' + l.id === libro)) P2.libros.push({ id: der, file: der.split('/').pop().slice(4), tipo: 'mdc', editable: false });
  P2.sync = true;
  if (P2.on) await P2.abrir(libro, S.sheet);
  else {                                                  // el libro y su tipo antes de abrir: init abre ese y esa hoja
    P2.libro = libro; P2.tipo = libro.split(':')[0]; P2.code = dc || null; P2.sheet = S.sheet; P2.blocks.clear();
    await p2Toggle(true);
  }
  ldRefrescar(0);
}

/* ---------------------------------------------------------------- en vivo: tras editar, cambiar de hoja, MdC o libro */
{
  const _afterEdit = afterEdit;
  afterEdit = async function (...x) { await _afterEdit(...x); ldRefrescar(); };               // eslint-disable-line no-global-assign
  const _refreshAll = refreshAll;
  refreshAll = async function (...x) { await _refreshAll(...x); ldRefrescar(); };             // eslint-disable-line no-global-assign
  const _setActive = setActive;
  setActive = function (code) { _setActive(code); ldRefrescar(); };                          // eslint-disable-line no-global-assign
  const _openSheet = openSheet;
  openSheet = async function (...x) {                                                        // eslint-disable-line no-global-assign
    await _openSheet(...x);
    if (LD.on && P2.on && P2.tipo !== 'code' && ldFuente() && P2.sheet !== S.sheet && P2.hojas.some(h => h.sheet === S.sheet)) await P2.hoja(S.sheet);
    ldRefrescar();
  };
  const _selectCell = selectCell;
  selectCell = function (...x) { const r = _selectCell(...x); ldSeguirCelda(); return r; };   // eslint-disable-line no-global-assign
  const _jumpDiff = jumpDiff;                     // ◀ ▶ y F8 de arriba: mientras compara, recorren estas diferencias
  jumpDiff = function (dir) { return ldOn() && LD.lista.length ? ldIr(dir) : _jumpDiff(dir); };   // eslint-disable-line no-global-assign
  const _abrir = P2.abrir, _hoja = P2.hoja, _render = P2.render;
  P2.abrir = async (...x) => { await _abrir(...x); ldRefrescar(); };
  P2.hoja = async (...x) => { P2.anchosLado = false; await _hoja(...x); ldDiseno(); ldSinc('izq', true); ldRefrescar(); };
  P2.render = () => { _render(); if (ldOn()) ldDetalle(); };          // cuando llega el bloque de la celda elegida
  const _p2Toggle = p2Toggle;
  p2Toggle = function (...x) { const r = _p2Toggle(...x); if (!P2.on) { ldLimpiar(); ldBarra(); } else ldRefrescar(400); return r; };   // eslint-disable-line no-global-assign
  $('#optFormulas').addEventListener('change', () => { if (ldOn()) { P2.formulas = S.formulas; P2.head(); P2.render(); } });
  $('#optDiff').addEventListener('change', () => setTimeout(() => ldSinc('izq', true), 50));
}
