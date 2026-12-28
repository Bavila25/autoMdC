/* MdC Studio · vista Comparar.
   1) Un MdC contra otra versión (subida «para comparar», retirada o del proyecto): contenido y precios.
   2) El Dimensionado de Mesa (.xlsm) contra las filas de Mesa del Dimensionamiento de un MdC, por año. */
'use strict';
const CP = { fuentes: [], dim: null, filtroTema: '' };

function cpOpts(tipo, sel) {
  const grupos = {};
  for (const f of CP.fuentes.filter(x => x.tipo === tipo)) (grupos[f.grupo] = grupos[f.grupo] || []).push(f);
  return Object.entries(grupos).map(([g, fs]) => `<optgroup label="${esc(g)}">${fs.map(f =>
    `<option value="${esc(f.id)}" ${f.id === sel ? 'selected' : ''}>${f.code ? esc(AL(f.code)) + ' · ' : ''}${esc(lnCortoNombre(f.file))}</option>`).join('')}</optgroup>`).join('');
}
const lnCortoNombre = f => String(f || '').replace(/^MdC_DesarrolloServicios_2026_v4\.0-2_BBVA_(\d+)_(Ver\d\.\d)_/, '$2 $1 · ');
const cpPct = v => v == null ? '—' : (v > 0 ? '+' : '') + PCT.format(v);

async function renderComparar() {
  const box = $('#compararView');
  if (!box.innerHTML) box.innerHTML = '<div class="empty">Cargando…</div>';
  let r, arch;
  try { [CP.fuentes, r, arch] = await Promise.all([api('/api/comparar/fuentes').then(x => x.fuentes), resultado('comparar'), api('/api/archivos'), libroEstado()]); }
  catch (e) { box.innerHTML = `<div class="empty">${esc(e.message)}</div>`; return; }
  const mdcs = CP.fuentes.filter(f => f.tipo === 'mdc'), dims = CP.fuentes.filter(f => f.tipo === 'dimensionado');
  const ind = mdcs.find(f => f.code === 'IND' && f.grupo === 'En el proyecto') || mdcs[0];
  const otra = mdcs.find(f => f.grupo !== 'En el proyecto' && (!ind || f.code === ind.code)) || mdcs.find(f => f !== ind);
  const nuevo = CP.nuevoB && mdcs.find(f => f.id === CP.nuevoB);         // recién añadido: queda elegido como B
  CP.nuevoB = null;
  const a0 = (r && r.a_id) || (ind && ind.id), b0 = (nuevo && nuevo.id) || (r && r.b_id) || (otra && otra.id);
  let h = '<div class="pgrid">';
  h += `<div class="card span12" id="cpCard"><h2>Comparar dos versiones de un MdC <span class="sub">p. ej. el Indep actual contra uno anterior. Añádalo abajo, en «Archivos para comparar»: no reemplaza al actual ni entra al libro.</span></h2>
    <div class="form"><label>A (referencia) <select id="cpA" class="sel">${cpOpts('mdc', a0)}</select></label>
      <label>B (comparado) <select id="cpB" class="sel">${cpOpts('mdc', b0)}</select></label>
      <button id="cpGo" class="primary" ${ocupado() || mdcs.length < 2 ? 'disabled' : ''}>Comparar</button>
      <button id="cpLado" ${mdcs.length < 2 ? 'disabled' : ''} title="Abre las dos hojas una al lado de la otra: a la izquierda el MdC del proyecto (se edita ahí mismo), a la derecha el otro. Las celdas distintas se marcan en los dos lados y se actualizan al editar.">◫ Ver lado a lado</button></div>
    ${mdcs.length < 2 ? '<p class="hint">Necesita al menos dos MdC: añada otra versión en «Archivos para comparar».</p>' : ''}
    ${cpArchivos(arch.comparar || [])}
    <div class="tareaslot">${tareaHtml(['comparar'])}</div>`;
  if (r) h += cpResultado(r);
  h += '</div>';
  h += `<div class="card span12"><h2>Dimensionado de Mesa contra el MdC <span class="sub">FTE por año: la calculadora Service Desk frente a las filas de Mesa de Ayuda y Mesa Móvil del Dimensionamiento</span></h2>`;
  if (!dims.length) h += '<p class="hint">Suba el Dimensionado (.xlsm) en Archivos: se reconoce solo y aparece aquí.</p>';
  else h += `<div class="form"><label>Dimensionado <select id="dmD" class="sel">${cpOpts('dimensionado', CP.dim && CP.dim.dimId)}</select></label>
      <label>MdC <select id="dmM" class="sel">${cpOpts('mdc', (CP.dim && CP.dim.mdcId) || (ind && ind.id))}</select></label>
      <button id="dmGo" class="primary">Comparar</button></div><div id="dmRes">${CP.dim ? cpDim(CP.dim) : ''}</div>`;
  h += '</div></div>';
  box.innerHTML = h;
  const go = $('#cpGo'); if (go) go.onclick = () => {
    if ($('#cpA').value === $('#cpB').value) { toast('Elija dos archivos distintos.', true); return; }
    lanzar('/api/comparar/mdc', { a: $('#cpA').value, b: $('#cpB').value }, 'comparar');
  };
  const ld = $('#cpLado'); if (ld) ld.onclick = () => {
    if ($('#cpA').value === $('#cpB').value) { toast('Elija dos archivos distintos.', true); return; }
    ldAbrir($('#cpA').value, $('#cpB').value);
  };
  cpEnlazarArchivos();
  const ft = $('#cpTema'); if (ft) ft.onchange = () => { CP.filtroTema = ft.value; cpRefrescarDetalle(); };
  const sv = $('#cpSoloValor'); if (sv) sv.onchange = () => { CP.soloValor = sv.checked; cpRefrescarDetalle(); };
  const li = $('#cpLista'); if (li) li.onchange = () => { CP.lista = li.checked; cpRefrescarDetalle(); };
  cpEnlazarBloques();
  const dg = $('#dmGo'); if (dg) dg.onclick = async () => {
    dg.disabled = true; dg.textContent = 'Leyendo…';
    try {
      const d = await api('/api/comparar/dimensionado', { method: 'POST', body: JSON.stringify({ dim: $('#dmD').value, mdc: $('#dmM').value }) });
      CP.dim = { ...d, dimId: $('#dmD').value, mdcId: $('#dmM').value };
      $('#dmRes').innerHTML = cpDim(CP.dim);
    } catch (e) { toast(e.message, true); }
    finally { dg.disabled = false; dg.textContent = 'Comparar'; }
  };
}

/* «Archivos para comparar» (originales/_comparar): añadir, usar como B, quitar (a Retirados) o eliminar. */
function cpArchivos(lst) {
  let h = `<div class="cparch"><div class="cpahead"><h3>Archivos para comparar <span class="sub">${lst.length ? lst.length + ' · ' : ''}no entran al libro ni reemplazan a ningún MdC</span></h3>
    <button id="cpAdd">+ Añadir archivo</button></div>`;
  if (!lst.length) return h + '<p class="hint">Todavía no hay. Use «+ Añadir archivo» o arrastre aquí un .xlsx / .xlsm (otra versión de un MdC o el Dimensionado de Mesa).</p></div>';
  h += '<table class="t"><tr><th style="text-align:left">Archivo</th><th>Tipo</th><th>Tamaño</th><th>Fecha</th><th></th></tr>';
  for (const a of lst) {
    const usable = a.tipo === 'mdc';
    h += `<tr><td style="text-align:left;word-break:break-all">${esc(a.file)}</td>
      <td><span class="badge ${esc(a.tipo)}">${esc(TIPO[a.tipo] || a.tipo)}</span>${a.escenario ? ' ' + esc(AL(a.escenario)) : ''}</td>
      <td>${KB(a.bytes || 0)}</td><td>${fechaCorta(a.modificado)}</td>
      <td style="white-space:nowrap">${usable ? `<button class="mini" data-cpusar="${esc(a.file)}" title="Elegirlo como B (comparado)">Usar como B</button> ` : ''}
        <button class="mini" data-cpquitar="${esc(a.file)}" title="Pasa a Retirados: se puede recuperar">Quitar</button>
        <button class="mini peligro" data-cpdel="${esc(a.file)}" title="Lo borra para siempre del equipo">Eliminar</button></td></tr>`;
  }
  return h + '</table><p class="hint">También puede arrastrar archivos sobre esta tarjeta.</p></div>';
}

function cpEnlazarArchivos() {
  const card = $('#cpCard');
  if (!card) return;
  const add = $('#cpAdd'); if (add) add.onclick = () => lnElegir(cpSubir);
  card.querySelectorAll('[data-cpusar]').forEach(b => b.onclick = () => {
    const sel = $('#cpB'), id = 'cmp:' + b.dataset.cpusar;
    if (sel && [...sel.options].some(o => o.value === id)) { sel.value = id; toast('Elegido como B. Pulse «Comparar».'); }
  });
  card.querySelectorAll('[data-cpquitar]').forEach(b => b.onclick = async () => {
    if (!confirm(`¿Quitar «${b.dataset.cpquitar}» de los archivos para comparar?\nPasa a Retirados (se puede recuperar).`)) return;
    try { await api('/api/archivos/retirar', { method: 'POST', body: JSON.stringify({ file: b.dataset.cpquitar, comparar: true }) }); toast('Quitado: está en Retirados'); }
    catch (e) { toast(e.message, true); }
    renderComparar();
  });
  card.querySelectorAll('[data-cpdel]').forEach(b => b.onclick = async () => {
    if (!confirm(`¿Eliminar para siempre «${b.dataset.cpdel}»?\nNo pasa a Retirados: no se puede recuperar. Los MdC del libro no se tocan.`)) return;
    try { await api('/api/archivos/eliminar', { method: 'POST', body: JSON.stringify({ file: b.dataset.cpdel, donde: 'comparar' }) }); toast('Eliminado'); }
    catch (e) { toast(e.message, true); }
    renderComparar();
  });
  card.ondragover = ev => { ev.preventDefault(); card.classList.add('on'); };
  card.ondragleave = ev => { if (!card.contains(ev.relatedTarget)) card.classList.remove('on'); };
  card.ondrop = ev => { ev.preventDefault(); card.classList.remove('on'); cpSubir([...ev.dataTransfer.files]); };
}

async function cpSubir(files) {
  files = files.filter(f => /\.(xlsx|xlsm)$/i.test(f.name));
  if (!files.length) return toast('Solo se aceptan archivos .xlsx o .xlsm', true);
  const fd = new FormData();
  files.forEach(f => fd.append('files', f, f.name));
  fd.append('comparar', '1');                     // a originales/_comparar: no toca el libro
  toast('Subiendo…');
  try {
    const r = await fetch('/api/archivos/subir', { method: 'POST', body: fd });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(j.detail || r.statusText);
    const rep = j.recibidos.flatMap(x => x.reemplaza);
    toast(`Para comparar: ${j.recibidos.length} archivo(s)` + (rep.length ? ` · ${rep.length} con el mismo nombre pasó a Retirados` : ''));
    CP.nuevoB = j.recibidos[0] ? 'cmp:' + j.recibidos[0].file : null;
  } catch (e) { toast(e.message, true); }
  renderComparar();
}

/* ---------- detalle por bloques (resultado versión 2: con valores guardados) ----------
   fila: [hoja, celda, tema, contenido A, contenido B, valor A, valor B, bloque, ¿cambia el valor?, concepto] */
const CP_MAX_BLOQUES = 300, CP_MAX_LISTA = 1500;
const cpTxt = v => v == null ? '' : typeof v === 'number' ? fmt(v) : String(v);
const cpDelta = (a, b) => typeof a === 'number' && typeof b === 'number' && a ? b / a - 1 : null;

function cpFilasVisibles(r) {
  return r.filas.filter(f => (!CP.filtroTema || f[2] === CP.filtroTema) && (CP.soloValor === false || f[8]));
}

function cpDetalle(r) {
  const filas = cpFilasVisibles(r);
  if (!filas.length) return `<p class="hint">${r.filas.length ? 'Nada con estos filtros' + (CP.soloValor !== false ? ': desmarque «Solo cambios de valor» para ver las que solo cambian la fórmula.' : '.') : 'Sin diferencias.'}</p>`;
  const corte = r.filas.length < r.n_celdas ? `<p class="warn">Se muestran las primeras ${NF0.format(r.filas.length)} de ${NF0.format(r.n_celdas)} celdas distintas (los conteos de cada bloque sí son completos).</p>` : '';
  if (CP.lista) return corte + cpLista(filas);
  CP.porBloque = {};
  for (const f of filas) (CP.porBloque[f[7]] = CP.porBloque[f[7]] || []).push(f);
  const ids = Object.keys(CP.porBloque).map(Number).sort((a, b) => a - b);
  let h = corte;
  ids.slice(0, CP_MAX_BLOQUES).forEach((id, k) => {
    const b = r.bloques[id], n = CP.porBloque[id].length;
    const dm = b.dmax == null ? '' : `<span class="cpd ${b.dmax > 0 ? 'up' : 'down'}">${cpPct(b.dmax)}</span>`;
    h += `<details class="cpblq" data-b="${id}" ${k < 4 ? 'open' : ''}><summary><b>${esc(b.hoja)}</b> <span class="mono">${esc(b.rango)}</span>
      ${b.etiqueta ? `<span class="cpet">${esc(b.etiqueta)}</span>` : ''} <span class="badge">${esc(b.tema)}</span>
      <span class="sub">${NF0.format(n)} celda(s)${b.n_valor < b.n ? ` · ${NF0.format(b.n_valor)} con valor distinto` : ''}</span> ${dm ? 'Δ máx ' + dm : ''}</summary>
      ${cpDestino(r) ? `<div class="acc"><button class="mini" data-cplado="${id}" title="Abre esta zona con las dos hojas una al lado de la otra, para ver y editar celda por celda">◫ Ver lado a lado</button> <button class="mini" data-cptraer="${id}" title="Abre la vista previa: no cambia nada hasta confirmar">ƒ Traer las fórmulas de este bloque…</button></div>` : ''}
      <div class="cpslot">${k < 4 ? cpGrilla(id) : ''}</div></details>`;
  });
  if (ids.length > CP_MAX_BLOQUES) h += `<p class="hint">… ${NF0.format(ids.length - CP_MAX_BLOQUES)} bloques más: filtre por tema para verlos.</p>`;
  return h;
}

/* Un bloque como en Excel: filas × columnas con diferencias. Cada celda: A tachado, B y el Δ %. */
function cpGrilla(id) {
  const fs = CP.porBloque[id] || [];
  const cols = [...new Set(fs.map(f => splitAddr(f[1])[0]))].sort((a, b) => a - b);
  const filas = [...new Set(fs.map(f => splitAddr(f[1])[1]))].sort((a, b) => a - b);
  const m = {};
  for (const f of fs) m[f[1]] = f;
  let h = `<div class="scroll"><table class="t cpg"><tr><th>Fila</th><th style="text-align:left">Concepto</th>${cols.map(c => `<th>${colName(c)}</th>`).join('')}</tr>`;
  for (const r of filas) {
    const et = (fs.find(f => splitAddr(f[1])[1] === r) || [])[9] || '';
    h += `<tr><td>${r}</td><td class="lab" style="text-align:left">${esc(et)}</td>`;
    for (const c of cols) {
      const f = m[colName(c) + r];
      if (!f) { h += '<td class="cpv vacia"></td>'; continue; }
      const tip = `${f[0]}!${f[1]}\nA: ${cpTxt(f[3])}\nB: ${cpTxt(f[4])}`;
      if (!f[8]) { h += `<td class="cpv frm" title="${esc(tip)}">${esc(cpTxt(f[6]))}<i>ƒ</i></td>`; continue; }
      const d = cpDelta(f[5], f[6]);
      h += `<td class="cpv chg" title="${esc(tip)}"><s>${esc(cpTxt(f[5]))}</s><b>${esc(cpTxt(f[6]))}</b>${d == null ? '' : `<em class="${d > 0 ? 'up' : 'down'}">${cpPct(d)}</em>`}</td>`;
    }
    h += '</tr>';
  }
  return h + '</table></div>';
}

function cpLista(filas) {
  let h = `<div class="scroll tall"><table class="t"><tr><th>Hoja</th><th>Celda</th><th style="text-align:left">Concepto</th><th>Valor A</th><th>Valor B</th><th>Δ</th><th style="text-align:left">Fórmula / dato A</th><th style="text-align:left">Fórmula / dato B</th></tr>`;
  for (const f of filas.slice(0, CP_MAX_LISTA)) {
    const d = cpDelta(f[5], f[6]);
    h += `<tr class="${f[8] ? '' : 'cpsolof'}"><td>${esc(f[0])}</td><td class="mono">${esc(f[1])}</td><td class="lab" style="text-align:left">${esc(f[9] || '')}</td>
      <td>${esc(cpTxt(f[5]))}</td><td>${esc(cpTxt(f[6]))}</td><td class="${d ? 'dif' : ''}">${f[8] ? (d == null ? '≠' : cpPct(d)) : '='}</td>
      <td style="text-align:left" class="mono">${esc(cpTxt(f[3]))}</td><td style="text-align:left" class="mono">${esc(cpTxt(f[4]))}</td></tr>`;
  }
  if (filas.length > CP_MAX_LISTA) h += `<tr><td colspan="8" class="hint">… ${NF0.format(filas.length - CP_MAX_LISTA)} más: filtre por tema.</td></tr>`;
  return h + '</table></div>';
}

function cpRefrescarDetalle() {
  const det = $('#cpDet');
  if (!det || !CP.r) return renderComparar();     // resultado anterior (sin valores): se redibuja todo
  det.innerHTML = cpDetalle(CP.r);
  cpEnlazarBloques();
}

/* «Traer fórmulas»: el destino es el lado que está en el proyecto (si lo están los dos, B) y el origen, el otro. */
function cpDestino(r) {
  const enProy = id => (CP.fuentes.find(f => f.id === id && f.grupo === 'En el proyecto') || {}).code;
  if (enProy(r.b_id)) return { code: enProy(r.b_id), origen: r.a_id };
  return enProy(r.a_id) ? { code: enProy(r.a_id), origen: r.b_id } : null;
}
function cpEnlazarBloques() {
  document.querySelectorAll('#cpDet [data-cplado]').forEach(b => b.onclick = () => {
    const x = CP.r.bloques[+b.dataset.cplado];
    ldAbrir(CP.r.a_id, CP.r.b_id, x.hoja, String(x.rango).split(':')[0]);
  });
  document.querySelectorAll('#cpDet [data-cptraer]').forEach(b => b.onclick = () => {
    const x = CP.r.bloques[+b.dataset.cptraer], d = cpDestino(CP.r);
    TR.abrir({ origen: d.origen, hoja: x.hoja, rango: x.rango, destinos: [d.code], despues: () => toast('Vuelva a «Comparar» después de guardar una versión para ver el resultado.') });
  });
  document.querySelectorAll('#cpDet details.cpblq').forEach(d => d.ontoggle = () => {
    const slot = d.querySelector('.cpslot');
    if (d.open && !slot.innerHTML) slot.innerHTML = cpGrilla(+d.dataset.b);   // se arma al abrir
  });
}

function cpResultado(r) {
  CP.r = null;
  let h = `<h3>${esc(lnCortoNombre(r.a))} <span class="sub">frente a</span> ${esc(lnCortoNombre(r.b))} · ${fechaCorta(r.fecha)}</h3>`;
  h += `<div class="kpis">${r.version >= 2
    ? `<div class="kpi ${r.n_valor ? 'bad' : 'ok'}"><b>${NF0.format(r.n_valor)}</b> celdas con valor distinto</div>
       <div class="kpi"><b>${NF0.format(r.n_formula)}</b> con otra fórmula pero el mismo valor</div>`
    : `<div class="kpi ${r.n_celdas ? '' : 'ok'}"><b>${NF0.format(r.n_celdas)}</b> celdas con contenido distinto</div>`}
    <div class="kpi ${r.precios.length ? 'bad' : 'ok'}"><b>${r.precios.length}</b> líneas con Fee A1 distinto</div>
    ${r.solo_en.A.length || r.solo_en.B.length ? `<div class="kpi">Hojas solo en A: <b>${r.solo_en.A.length}</b> · solo en B: <b>${r.solo_en.B.length}</b></div>` : ''}</div>`;
  if (r.solo_en.B.length || r.solo_en.A.length) h += `<p class="hint">${r.solo_en.A.length ? `Solo en A: ${esc(r.solo_en.A.join(', '))}. ` : ''}${r.solo_en.B.length ? `Solo en B: ${esc(r.solo_en.B.join(', '))}.` : ''}</p>`;
  h += '<div class="cp2"><div><h3>Totales (valores guardados)</h3><table class="t"><tr><th>Celda</th><th>A</th><th>B</th><th>Δ</th></tr>';
  for (const [k, a, b] of r.totales) h += `<tr><td>${esc(k === 'PRICING!H27' ? 'Precio total contrato (PRICING!H27)' : k === 'DASHBOARD!D20' ? 'Ingresos (DASHBOARD!D20)' : k)}</td><td>${fmt(a)}</td><td>${fmt(b)}</td><td class="${a !== b ? 'dif' : ''}">${typeof a === 'number' && typeof b === 'number' && a ? cpPct(b / a - 1) : '—'}</td></tr>`;
  h += '</table><h3>Qué cambió, por tema</h3><table class="t"><tr><th>Tema</th><th>Celdas</th></tr>';
  for (const [t, n] of r.temas) h += `<tr><td>${esc(t)}</td><td>${NF0.format(n)}</td></tr>`;
  h += '</table></div><div><h3>Fee A1 por línea del Anexo</h3>';
  if (!r.precios.length) h += '<p class="hint">Mismos Fee A1 en las hojas de servicio.</p>';
  else {
    h += '<div class="scroll tall"><table class="t"><tr><th>Hoja</th><th>Fila</th><th>ID</th><th style="text-align:left">Perfil</th><th>A</th><th>B</th><th>Δ</th></tr>';
    for (const p of r.precios) h += `<tr><td>${esc(p[0])}</td><td>${p[1]}</td><td>${esc(p[3])}</td><td class="lab" style="text-align:left;white-space:normal">${esc(p[4] ?? '')}</td><td>${fmt(p[5])}</td><td>${fmt(p[6])}</td><td class="dif">${cpPct(p[7])}</td></tr>`;
    h += '</table></div>';
  }
  h += '</div></div>';
  if (r.version >= 2) {
    CP.r = r;
    const temas = r.temas.map(t => t[0]);
    h += `<details open><summary>Detalle por bloques (${NF0.format(r.bloques.length)} bloques · ${NF0.format(r.n_valor)} celdas con valor distinto)</summary>
      <div class="acc cpctl"><select id="cpTema" class="sel"><option value="">Todos los temas</option>${temas.map(t => `<option ${t === CP.filtroTema ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select>
        <label class="tog" title="Oculta las celdas que tienen otra fórmula pero dan la misma cifra"><input type="checkbox" id="cpSoloValor" ${CP.soloValor !== false ? 'checked' : ''}> Solo cambios de valor</label>
        <label class="tog"><input type="checkbox" id="cpLista" ${CP.lista ? 'checked' : ''}> Ver como lista con fórmulas</label></div>
      <div id="cpDet">${cpDetalle(r)}</div>
      <p class="hint">Valores guardados en cada archivo (lo que muestra Excel). Pase el mouse sobre una celda para ver la fórmula de A y de B. Un bloque son filas seguidas de una hoja con diferencias.
        Por hoja: ${r.por_hoja.map(([hh, n]) => `${esc(hh)} ${NF0.format(n)}`).join(' · ')}</p></details>`;
    return h;
  }
  const temas = r.temas.map(t => t[0]);
  const filas = r.filas.filter(f => !CP.filtroTema || f[2] === CP.filtroTema);
  h += `<details ${CP.filtroTema ? 'open' : ''}><summary>Detalle celda a celda (${NF0.format(r.n_celdas)}${r.filas.length < r.n_celdas ? `; se muestran ${NF0.format(r.filas.length)}` : ''})</summary>
    <div class="acc"><select id="cpTema" class="sel"><option value="">Todos los temas</option>${temas.map(t => `<option ${t === CP.filtroTema ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select></div>
    <div class="scroll tall"><table class="t"><tr><th>Hoja</th><th>Celda</th><th>Tema</th><th style="text-align:left">A</th><th style="text-align:left">B</th></tr>`;
  for (const f of filas.slice(0, 800)) h += `<tr><td>${esc(f[0])}</td><td class="mono">${esc(f[1])}</td><td>${esc(f[2])}</td><td style="text-align:left" class="mono">${esc(typeof f[3] === 'number' ? fmt(f[3]) : f[3] ?? '')}</td><td style="text-align:left" class="mono">${esc(typeof f[4] === 'number' ? fmt(f[4]) : f[4] ?? '')}</td></tr>`;
  if (filas.length > 800) h += `<tr><td colspan="5" class="hint">… ${NF0.format(filas.length - 800)} más</td></tr>`;
  h += `</table></div><p class="hint">La hoja por hoja completa: ${r.por_hoja.map(([hh, n]) => `${esc(hh)} ${NF0.format(n)}`).join(' · ')}</p></details>`;
  return h;
}

function cpDim(d) {
  const anios = [1, 2, 3, 4, 5];
  const series = [['Dimensionado (total)', d.tot_dim, 'var(--acc)'], ...Object.entries(d.tot_grupo).map(([g, v], i) => [`MdC · ${g}`, v, i ? '#9ca3af' : '#16a34a'])];
  const mx = Math.max(1, ...series.flatMap(s => s[1]));
  let h = `<h3>${esc(d.dimensionado)} <span class="sub">frente a</span> ${esc(d.code ? AL(d.code) : '')} · ${esc(lnCortoNombre(d.mdc))}</h3>`;
  if (d.aviso_t123) h += '<p class="warn">En el Integral, algunas filas de Mesa no calzan con las columnas del Indep (vea «Estructura del Integral» en Libro): la curva mensual de esas filas puede leerse corrida.</p>';
  h += '<div class="dmbars">' + anios.map((a, k) => `<div class="dmyr"><b>Año ${a}</b>${series.map(([n, v, c]) =>
    `<div class="dmrow"><span>${esc(n)}</span><i style="width:${(100 * v[k] / mx).toFixed(1)}%;background:${c}"></i><em>${NF2.format(v[k])}</em></div>`).join('')}</div>`).join('') + '</div>';
  if (d.tot_dim[4] === 0) h += '<p class="warn">El Dimensionado deja el año 5 en 0 FTE (dimensiona 4 años); el MdC sí tiene año 5. Compare los años 1 a 4.</p>';
  h += '<p class="hint">FTE promedio del año. En el MdC: promedio de los 12 meses de la curva (columnas V a CC de Dimensionamiento). En el Dimensionado: hoja «Calculo BAU».</p>';
  const eq = d.equivalencias[0];
  if (eq && eq.fte_dim) h += `<h3>Equivalencia sugerida: ${esc(eq.dim)} ↔ ${esc(eq.mdc)}</h3><table class="t"><tr><th></th>${anios.map(a => `<th>Año ${a}</th>`).join('')}</tr>
    <tr><td>Dimensionado</td>${eq.fte_dim.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr><tr><td>MdC</td>${eq.fte_mdc.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr>
    <tr><td>Diferencia (MdC − Dim.)</td>${eq.fte_mdc.map((v, k) => `<td class="${Math.abs(v - eq.fte_dim[k]) > .05 ? 'dif' : ''}">${NF2.format(v - eq.fte_dim[k])}</td>`).join('')}</tr></table>`;
  h += '<div class="cp2"><div><h3>Dimensionado · FTE por rol</h3><div class="scroll"><table class="t"><tr><th style="text-align:left">Rol</th>' + anios.map(a => `<th>A${a}</th>`).join('') + '</tr>';
  for (const r of d.roles) h += `<tr><td style="text-align:left">${esc(r.rol)}</td>${r.fte.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr>`;
  h += `<tr><td style="text-align:left"><b>Total</b></td>${d.tot_dim.map(v => `<td><b>${NF2.format(v)}</b></td>`).join('')}</tr></table></div>`;
  const res = Object.entries(d.resumen).filter(([k]) => /FTE|COSTES/i.test(k));
  if (res.length) h += `<h3>Resumen del Dimensionado</h3><div class="scroll"><table class="t"><tr><th style="text-align:left">Concepto</th>${anios.map(a => `<th>A${a}</th>`).join('')}<th>Total/prom.</th></tr>${res.map(([k, v]) => `<tr><td style="text-align:left">${esc(k)}</td>${v.map(x => `<td>${x == null ? '' : fmt(x)}</td>`).join('')}</tr>`).join('')}</table></div>`;
  h += '</div><div><h3>MdC · filas de Mesa (Dimensionamiento 3-24)</h3><div class="scroll"><table class="t"><tr><th>Fila</th><th style="text-align:left">Servicio</th><th style="text-align:left">Perfil</th><th>Tipo</th>' + anios.map(a => `<th>A${a}</th>`).join('') + '</tr>';
  for (const f of d.filas_mdc) if (f.anios.some(v => v)) h += `<tr><td>${irA(d.code || '', 'Dimensionamiento', 'F' + f.fila)}</td><td style="text-align:left">${esc(f.servicio ?? '')}</td><td style="text-align:left">${esc(f.perfil ?? '')}</td><td>${esc(f.tipo ?? '')}</td>${f.anios.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr>`;
  for (const [g, v] of Object.entries(d.tot_grupo)) h += `<tr><td></td><td colspan="3" style="text-align:left"><b>Total ${esc(g)}</b></td>${v.map(x => `<td><b>${NF2.format(x)}</b></td>`).join('')}</tr>`;
  h += '</table></div></div></div>';
  setTimeout(() => enlazarIr($('#dmRes') || document), 0);
  return h;
}
