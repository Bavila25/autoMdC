/* MdC Studio · el libro: revisión, vínculos entre MdC, propagación desde el Independiente (IND),
   Anexo 7 y trazabilidad. La lógica vive en herramientas/*.py; aquí solo se muestra y se decide. */
'use strict';

const L = { estado: null, poll: null, origen: 'IND', forzar: new Set(), filtroProp: 'se propaga', filtroImp: true, traz: null, trazSel: null, trazFiltro: { mdc: '', q: '' } };

/* ---------------------------------------------------------------- utilidades comunes */
async function libroEstado() { L.estado = await api('/api/libro/estado'); return L.estado; }
async function resultado(nombre) { return (await api(`/api/libro/resultado/${nombre}`)).resultado; }
const fechaCorta = s => s ? String(s).replace('T', ' ').slice(0, 16) : '—';
const badge = (txt, tipo) => `<span class="badge ${tipo || ''}">${esc(txt)}</span>`;
const desc = ruta => ruta ? `<a class="dl" href="/api/descargar?ruta=${encodeURIComponent(ruta)}">⤓ ${esc(ruta.split(/[\\/]/).pop())}</a>` : '';
function fuenteSelect(id) {
  const fs = (L.estado && L.estado.fuentes) || [];
  return `<select id="${id}" class="sel">${fs.map(f => `<option value="${esc(f.id)}" ${f.faltan.length ? 'disabled' : ''}>${esc(f.titulo)}${f.faltan.length ? ' — faltan ' + esc(f.faltan.join(', ')) : ''}</option>`).join('')}</select>`;
}
function tareaHtml(tipos) {
  const t = L.estado && L.estado.tarea;
  if (!t || !t.tipo || !tipos.includes(t.tipo)) return '';
  if (t.running) return `<div class="tarea run">⟳ <b>${esc(t.msg)}</b><pre>${esc(t.log.slice(-6).join('\n'))}</pre></div>`;
  if (t.error) return `<div class="tarea err">⚠ ${esc(t.error)}</div>`;
  return '';
}
function ocupado() { return !!(L.estado && L.estado.tarea.running); }
async function lanzar(url, body, vista) {
  try { await api(url, { method: 'POST', body: JSON.stringify(body || {}) }); }
  catch (e) { toast(e.message, true); return; }
  await libroEstado(); renderView(vista); seguirTarea(vista);
}
function seguirTarea(vista) {
  clearInterval(L.poll);
  L.poll = setInterval(async () => {
    const e = await libroEstado();
    if (S.view === vista) {
      const box = document.querySelector(`#${vista}View .tareaslot`);
      if (box) box.innerHTML = tareaHtml([e.tarea.tipo]);
    }
    if (!e.tarea.running) {
      clearInterval(L.poll);
      if (e.tarea.error) toast(e.tarea.error, true); else toast('Listo: ' + e.tarea.msg);
      if (S.view === vista) renderView(vista);
      loadEstado();
    }
  }, 1500);
}
function irA(code, sheet, addr) { return `<a href="#" class="go" data-ir="${esc(code)}|${esc(sheet)}|${esc(addr)}" title="Ver ${esc(code)} ${esc(sheet)}!${esc(addr)} en la grilla">${esc(addr)}</a>`; }
function enlazarIr(box) {
  box.querySelectorAll('[data-ir]').forEach(a => a.onclick = ev => { ev.preventDefault(); const [c, s, x] = a.dataset.ir.split('|'); openAt(s, x, c); });
}

/* ================================================================ vista Libro */
async function renderLibro() {
  const box = $('#libroView');
  if (!box.innerHTML) box.innerHTML = '<div class="empty">Cargando…</div>';
  const [e, rev, prop, flujo] = await Promise.all([libroEstado(), resultado('revision'), resultado('propagacion'), resultado('flujo')]);
  let h = '<div class="pgrid">';
  h += flujoHtml(e, flujo);
  h += `<div class="card span12 intro"><h2>El libro: 6 MdC con el Independiente (Indep) como maestro</h2>
    <p>Edite el IND en Excel y súbalo en <b>Archivos</b> (el anterior queda como línea base), o edítelo aquí en la grilla.
    Esta vista le dice qué otros MdC se mueven solos por vínculo, cuáles hay que actualizar y le propone los cambios.
    Nada se escribe en los xlsx hasta «Guardar versión».</p><div class="tareaslot">${tareaHtml(['revision', 'linea_base', 'propagacion', 'flujo'])}</div></div>`;

  /* ---- 1. revisión */
  h += `<div class="card span12"><h2>1 · ¿Está consistente el libro? <span class="sub">${rev ? `revisado ${fechaCorta(rev.fecha)} · fuente: ${esc(rev.fuente)}` : 'aún no revisado'}</span></h2>
    <div class="acc">Fuente ${fuenteSelect('revFuente')} <button id="btnRevisar" class="primary" ${ocupado() ? 'disabled' : ''}>Revisar libro</button>
    <span class="hint">≈ 1 min. Compara los 6 MdC celda a celda y resuelve sus vínculos externos.</span> ${rev ? desc(rev.reporte) : ''}</div>`;
  if (rev) h += revisionHtml(rev);
  h += '</div>';

  /* ---- 2. vínculos */
  if (rev) h += grafoHtml(rev.grafo);

  /* ---- 3. propagación */
  h += propagacionHtml(e, prop);
  box.innerHTML = h + '</div>';

  enlazarIr(box);
  enlazarFlujo(e);
  $('#pOrigen').onchange = ev => { L.origen = ev.target.value; L.forzar.clear(); renderLibro(); };
  box.querySelectorAll('[data-forzar]').forEach(cb => cb.onchange = () => {
    cb.checked ? L.forzar.add(cb.dataset.forzar) : L.forzar.delete(cb.dataset.forzar);
    const b = $('#btnPropReg'); if (b) b.textContent = textoRegistrar(prop);
  });
  const fa = $('#forzarTodos'); if (fa) fa.onchange = () => {
    box.querySelectorAll('[data-forzar]').forEach(cb => { cb.checked = fa.checked; fa.checked ? L.forzar.add(cb.dataset.forzar) : L.forzar.delete(cb.dataset.forzar); });
    const b = $('#btnPropReg'); if (b) b.textContent = textoRegistrar(prop);
  };
  $('#btnRevisar').onclick = () => lanzar('/api/libro/revisar', { fuente: $('#revFuente').value }, 'libro');
  const imp = $('#soloImpacto'); if (imp) imp.onchange = () => { L.filtroImp = imp.checked; renderLibro(); };
  const bb = $('#btnBase'); if (bb) bb.onclick = () => {
    const ruta = $('#baseSel').value;
    if (!confirm(`Fijar como línea base de ${AL(L.origen)}:\n` + $('#baseSel').selectedOptions[0].textContent + '\n\nLos cambios se miden contra este archivo.')) return;
    lanzar('/api/libro/base', { ruta, origen: L.origen }, 'libro');
  };
  const bp = $('#btnPropRev'); if (bp) bp.onclick = () => { L.forzar.clear(); lanzar('/api/libro/propagar/revisar',
    { origen: L.origen, hojas: $('#pHojas').value, excluir_hojas: $('#pExcl').value, destinos: $('#pDest').value }, 'libro'); };
  const fp = $('#filtroProp'); if (fp) fp.onchange = () => { L.filtroProp = fp.value; renderLibro(); };
  const br = $('#btnPropReg'); if (br) br.onclick = async () => {
    const n = Object.values(prop.propagables).reduce((a, b) => a + b, 0);
    const forzar = [...L.forzar].map(x => x.split('|'));
    if (!confirm(`Se registrarán ${n} celdas que se propagan` + (forzar.length ? ` y ${forzar.length} conflictos marcados (se sobrescriben con el valor de ${prop.origen || 'IND'})` : '')
      + ` en el registro de cambios (una entrada por MdC y hoja).\nNo se escribe ningún xlsx: después «Actualizar todo» (o Guardar versión y Recalcular).\nCada entrada se puede deshacer. ¿Continuar?`)) return;
    try {
      const r = await api('/api/libro/propagar/registrar', { method: 'POST', body: JSON.stringify({ forzar }) });
      L.forzar.clear();
      toast(`Registradas ${r.entradas.reduce((a, x) => a + x.celdas, 0)} celdas en ${r.entradas.length} entradas` + (r.omitidas.length ? ` · ${r.omitidas.length} omitidas (matriciales)` : '') + (r.no_forzables.length ? ` · ${r.no_forzables.length} no se pudieron forzar` : ''));
      await loadEstado(); renderLibro();
    } catch (err) { toast(err.message, true); }
  };
}

function revisionHtml(rev) {
  const P = rev.parametros, ind = P.find(p => p.mdc === 'IND') || P[0];
  const cols = [['margen', 'Margen'], ['horas', 'Horas AE15'], ['ipc_L', 'IPC L'], ['ipc_M', 'IPC M'], ['ipc_N', 'IPC N'], ['ipc_O', 'IPC O'], ['ipc_P', 'IPC P'], ['ipc_Q', 'IPC Q'], ['ia', 'IA'], ['ipc_vinculado', 'IPC vinculado a otro libro']];
  let h = `<h3>Parámetros comunes <span class="sub">en ámbar, distinto al IND</span></h3><div class="scroll"><table class="t"><tr><th>MdC</th>${cols.map(c => `<th>${c[1]}</th>`).join('')}</tr>`;
  for (const p of P) {
    h += `<tr><td><b>${esc(AL(p.mdc))}</b></td>` + cols.map(([k]) => {
      const v = p[k], dif = p.mdc !== 'IND' && String(v) !== String(ind[k]) && k !== 'ipc_vinculado';
      const warn = k === 'ipc_vinculado' && v && v !== '-';
      return `<td class="${dif ? 'dif' : ''}${warn ? ' warn' : ''}">${typeof v === 'number' ? (k.startsWith('ipc') ? PCT.format(v) : fmt(v)) : esc(v)}</td>`;
    }).join('') + '</tr>';
  }
  h += '</table></div>';
  const va = rev.vinculos_alerta;
  h += `<div class="kpis"><div class="kpi"><b>${rev.escenario.length}</b> filas de escenario donde 1 MdC se aparta de los otros 5</div>
    <div class="kpi"><b>${rev.atipicos.length}</b> celdas atípicas en el motor</div>
    <div class="kpi ${va.length ? 'bad' : ''}"><b>${va.length}</b> vínculos en uso a archivos rotos o de otra versión</div></div>`;
  if (va.length) {
    h += '<h3>Vínculos rotos o a otra versión</h3><div class="scroll"><table class="t"><tr><th>MdC</th><th style="text-align:left">Archivo destino</th><th>Clasificación</th><th>Celdas</th><th style="text-align:left">Ejemplos</th></tr>';
    for (const x of va) h += `<tr><td>${esc(AL(x[0]))}</td><td style="text-align:left">${esc(x[2])}</td><td>${badge(x[3], x[3].startsWith('ROTO') ? 'rojo' : 'ambar')}</td><td>${x[4]}</td><td style="text-align:left" class="mono">${esc(x[5])}</td></tr>`;
    h += '</table></div>';
  }
  h += `<details><summary>Filas de escenario (1 MdC distinto a los otros 5): ${rev.escenario.length}</summary>${filasRevision(rev.escenario)}</details>`;
  h += `<details><summary>Atípicos del motor: ${rev.atipicos.length} · ${rev.resumen_atipicos.slice(0, 4).map(r => `${r[0]} ${r[1]} ${r[2]} (${r[3]})`).join(' · ')}…</summary>${filasRevision(rev.atipicos, 400)}</details>`;
  return h;
}
function filasRevision(filas, max = 600) {
  let h = '<div class="scroll tall"><table class="t"><tr><th>Hoja</th><th>Celda</th><th>MdC</th><th>Tipo</th><th style="text-align:left">En este MdC</th><th style="text-align:left">En la mayoría</th></tr>';
  for (const x of filas.slice(0, max)) h += `<tr><td>${esc(x[0])}</td><td>${irA(x[3], x[0], x[2])}</td><td>${esc(AL(x[3]))}</td><td>${esc(x[4])}</td><td style="text-align:left" class="mono">${esc(x[5])}</td><td style="text-align:left" class="mono">${esc(x[6])}</td></tr>`;
  if (filas.length > max) h += `<tr><td colspan="6" class="hint">… ${filas.length - max} más en el reporte xlsx</td></tr>`;
  return h + '</table></div>';
}

function grafoHtml(g) {
  const ar = g.aristas.filter(e => !L.filtroImp || e.impacto !== 'no');
  const alMaestro = g.aristas.filter(e => e.hacia === g.maestro);
  let h = `<div class="card span12"><h2>2 · ¿Qué se mueve si edito el Indep? <span class="sub">vínculos externos en uso, resueltos por nombre de archivo</span></h2>`;
  h += '<div class="flujo">';
  for (const c of ['BLQ', 'B12', 'B13', 'B23', 'T123']) {
    const es = alMaestro.filter(e => e.desde === c);
    const mueve = es.filter(e => e.impacto !== 'no');
    const cls = mueve.length ? (mueve.some(e => e.impacto === 'sí') ? 'si' : 'rev') : 'no';
    h += `<div class="nodo ${cls}"><b>${AL(c)}</b><span>${mueve.length ? mueve.map(e => `${esc(e.hoja)}!${esc(e.rango)}`).join('<br>') : es.length ? 'solo «Tasa actual» (no mueve precios)' : 'sin vínculo al IND'}</span>
      <em>${cls === 'no' ? 'hay que propagar' : cls === 'rev' ? 'vínculo por revisar' : 'se actualiza por vínculo'}</em></div>`;
  }
  h += `</div><p class="hint">Por vínculo siguen al Indep (efecto «sí» o «por revisar»): <b>${g.siguen_por_vinculo.length ? esc(ALS(g.siguen_por_vinculo)) : 'ninguno'}</b>.
    Sin vínculo que mueva precios (los cambios del Indep hay que propagarlos, sección 3): <b>${esc(ALS(g.sin_vinculo))}</b>.
    Un vínculo a un archivo roto o de otra versión <u>no</u> trae los cambios del Indep.</p>`;
  h += `<label class="tog"><input type="checkbox" id="soloImpacto" ${L.filtroImp ? 'checked' : ''}> Ocultar vínculos que no mueven precios</label>`;
  h += '<div class="scroll"><table class="t"><tr><th>Desde</th><th style="text-align:left">Lee de</th><th>Clase</th><th>Hoja</th><th style="text-align:left">Celdas</th><th>¿Mueve precios?</th><th style="text-align:left">Por qué</th></tr>';
  for (const e of ar) {
    const cl = e.clase.startsWith('ROTO') ? 'rojo' : e.clase.includes('OTRA') ? 'ambar' : e.clase.includes('maestro') ? 'azul' : '';
    h += `<tr><td><b>${esc(AL(e.desde))}</b></td><td style="text-align:left">${e.hacia ? `<b>${esc(AL(e.hacia))}</b>` : esc(e.archivo)}</td><td>${badge(e.clase.split(' (')[0], cl)}</td>
      <td>${esc(e.hoja)}</td><td style="text-align:left">${e.n <= 3 ? e.celdas.map(c => irA(e.desde, e.hoja, c)).join(', ') : esc(e.rango)}</td>
      <td>${badge(e.impacto, e.impacto === 'sí' ? 'rojo' : e.impacto === 'no' ? 'verde' : 'ambar')}</td><td style="text-align:left" class="hint">${esc(e.motivo)}</td></tr>`;
  }
  if (!ar.length) h += '<tr><td colspan="7" class="hint">Ningún vínculo en uso mueve precios.</td></tr>';
  return h + '</table></div></div>';
}

function textoRegistrar(prop) {
  const total = Object.values(prop.propagables).reduce((a, x) => a + x, 0);
  return `Registrar ${NF0.format(total)} celdas` + (L.forzar.size ? ` + ${L.forzar.size} conflictos marcados` : '') + ' en el registro';
}

function propagacionHtml(e, prop) {
  const O = L.origen, b = e.bases[O], cands = e.candidatos_base[O] || [];
  const dest = ALS(e.codigos.filter(c => c !== O));
  let h = `<div class="card span12"><h2>3 · Propagar cambios de un MdC a los otros 5 <span class="sub">solo donde el destino estaba igual al origen; lo propio de cada escenario queda como conflicto</span></h2>`;
  h += `<div class="acc"><b>Origen</b> <select id="pOrigen" class="sel">${e.codigos.map(c => `<option value="${c}" ${c === O ? 'selected' : ''}>${AL(c)}${c === e.maestro ? ' · maestro' : ''}</option>`).join('')}</select>
    <span class="hint">${O === e.maestro ? 'El Independiente es el maestro.' : `Cambio hecho primero en ${AL(O)}: se lleva a ${dest} (incluido el Indep).`}
    ${O === 'T123' ? ' Desde Integral se propagan sueldos y FTE (hasta la columna L) pero no las columnas corridas de Dimensionamiento.' : ''}</span></div>`;
  h += `<div class="pasos"><div class="paso"><span class="n">a</span><div><b>Línea base de ${AL(O)}</b> (cómo estaba antes de editar)<br>
    ${b ? `<span class="hint">${esc(b.archivo)} · fijada ${fechaCorta(b.fecha)} · ${NF0.format(b.celdas)} celdas</span>` : '<span class="hint" style="color:var(--err)">Sin línea base.</span>'}
    <div class="acc"><select id="baseSel" class="sel">${cands.map(c => `<option value="${esc(c.ruta)}">${esc(c.titulo)}</option>`).join('')}</select>
    <button id="btnBase" ${ocupado() || !cands.length ? 'disabled' : ''}>Fijar línea base</button></div>
    <span class="hint">Al subir un ${AL(O)} nuevo en Archivos, el anterior queda en <i>retirados</i>: elíjalo aquí como base.</span></div></div>`;
  h += `<div class="paso"><span class="n">b</span><div><b>Revisar qué se propagaría</b> (no escribe nada)
    <div class="acc"><input id="pHojas" class="inp" placeholder="Solo hojas (coma)"><input id="pExcl" class="inp" placeholder="Excluir hojas (coma)"><input id="pDest" class="inp" placeholder="Solo destinos (Bloques, EU+Can…)">
    <button id="btnPropRev" class="primary" ${!b || ocupado() ? 'disabled' : ''}>Revisar</button></div>
    <span class="hint">Ej. solo sueldos: «Dimensionamiento». Solo el interruptor de IA: «Costos Relacionados,ITO Palancas,CANALES Palancas». No se propagan hojas del Anexo ni Hoja1..3.</span></div></div>`;
  h += `<div class="paso"><span class="n">c</span><div><b>Registrar</b>: las celdas «se propaga» (y los conflictos que marque) pasan al Registro, reversibles. Luego <b>Actualizar todo</b> (arriba) recalcula los MdC y rehace el Anexo 7.</div></div></div>`;
  if (!prop) return h + '</div>';
  const po = prop.origen || 'IND';
  const estados = ['se propaga', 'ya estaba igual', 'conflicto: valor propio del escenario', 'conflicto: falta vínculo en destino', 'fila corrida T123 (manual)'];
  h += `<h3>Resultado ${fechaCorta(prop.fecha)} · origen <b>${esc(AL(po))}</b> · ${NF0.format(prop.n_cambios)} celdas cambiaron <span class="sub">base ${esc(prop.base ? prop.base.archivo : '')}</span></h3>`;
  if (prop.n_cambios) {
    h += `<p class="hint">Por hoja: ${prop.por_hoja.map(([hh, n]) => `${esc(hh)} (${n})`).join(' · ')}</p>`;
    h += `<div class="scroll"><table class="t"><tr><th>Destino</th>${estados.map(x => `<th>${esc(x)}</th>`).join('')}</tr>`;
    for (const [d, c] of Object.entries(prop.conteo)) h += `<tr><td><b>${esc(AL(d))}</b></td>${estados.map(x => `<td class="${c[x] && x.startsWith('conflicto') ? 'warn' : c[x] && x === 'se propaga' ? 'okc' : ''}">${c[x] || ''}</td>`).join('')}</tr>`;
    h += '</table></div>';
    const nconf = prop.filas.filter(f => f[3] === 'conflicto: valor propio del escenario').length;
    h += `<div class="acc">${prop.registrado ? `<span class="badge verde">Registrado ${fechaCorta(prop.registrado.fecha)}: ${prop.registrado.entradas.length} entradas</span> <button onclick="setView('panel');setTimeout(()=>$('#registro')?.scrollIntoView(),300)">Ver registro</button>`
      : `<button id="btnPropReg" class="primary">${textoRegistrar(prop)}</button>`}
      <span class="hint">Ver filas:</span> <select id="filtroProp" class="sel">${['todas', ...estados].map(x => `<option ${x === L.filtroProp ? 'selected' : ''}>${esc(x)}</option>`).join('')}</select>
      ${nconf && !prop.registrado ? `<span class="hint">Hay ${nconf} conflictos: elija «conflicto: valor propio del escenario» para revisarlos y marcar los que deben tomar el valor de ${esc(po)}.</span>` : ''}</div>`;
    const filas = prop.filas.filter(f => L.filtroProp === 'todas' || f[3] === L.filtroProp);
    const marcable = f => !prop.registrado && f[3] === 'conflicto: valor propio del escenario';
    const hayMarc = filas.some(marcable);
    h += `<div class="scroll tall"><table class="t"><tr>${hayMarc ? '<th title="Sobrescribir con el valor del origen"><input type="checkbox" id="forzarTodos"></th>' : ''}<th>Destino</th><th>Hoja</th><th>Celda</th><th>Estado</th><th style="text-align:left">${esc(po)} antes</th><th style="text-align:left">${esc(po)} ahora</th><th style="text-align:left">Destino actual</th></tr>`;
    for (const f of filas.slice(0, 800)) {
      const k = `${f[0]}|${f[1]}|${f[2]}`;
      h += `<tr>${hayMarc ? `<td>${marcable(f) ? `<input type="checkbox" data-forzar="${esc(k)}" ${L.forzar.has(k) ? 'checked' : ''}>` : ''}</td>` : ''}<td>${esc(AL(f[0]))}</td><td>${esc(f[1])}</td><td>${irA(f[0], f[1], f[2])}</td><td>${esc(f[3])}</td>${[4, 5, 6].map(i => `<td style="text-align:left" class="mono">${esc(typeof f[i] === 'number' ? fmt(f[i]) : f[i] ?? '')}</td>`).join('')}</tr>`;
    }
    if (filas.length > 800) h += `<tr><td colspan="8" class="hint">… ${filas.length - 800} filas más</td></tr>`;
    h += '</table></div>';
  }
  return h + '</div>';
}

/* ---------------------------------------------------------------- «Actualizar todo» */
function flujoHtml(e, f) {
  const pend = Object.entries(e.pendientes || {});
  const corriendo = e.tarea.running && e.tarea.tipo === 'flujo';
  let h = `<div class="card span12 flujocard"><h2>Actualizar todo: MdC → servicios → Anexo 7
    <span class="sub">guarda el registro como versión, recalcula los 6 MdC (cada uno rehace su hoja de servicio) y arma el Anexo: 02 ← Indep · 03 ← Bloques · 04 ← EU+Can + EU+Inf + Can+Inf · 05 ← Integral</span></h2>
    <div class="acc"><span>${pend.length ? `Cambios en el registro: ${pend.map(([c, n]) => `<b>${esc(AL(c))}</b> ${n}`).join(' · ')}` : 'Sin cambios en el registro (se usan los archivos subidos tal cual).'}</span></div>
    <div class="acc"><label class="hint">Anexo base <select id="flAnexo" class="sel">${e.anexos.map(a => `<option>${esc(a)}</option>`).join('') || '<option value="">— suba el Anexo en Archivos —</option>'}</select></label>
      <label class="hint">Deflactores negativos <select id="flDefl" class="sel"><option value="informar">Informar</option><option value="cero">Llevar a 0% (decisión comercial)</option></select></label>
      <button id="btnFlujo" class="primary big" ${ocupado() || !e.anexos.length ? 'disabled' : ''}>${corriendo ? '⟳ Actualizando…' : '▶ Actualizar todo'}</button>
      <span class="hint">${pend.length ? (e.libreoffice ? '≈ 5 min (recalcula con LibreOffice).' : 'Sin LibreOffice no se puede recalcular aquí.') : '≈ 30 s.'}</span></div>`;
  if (f) {
    h += `<h3>Última actualización ${fechaCorta(f.fecha)} · fuente ${esc(f.fuente)}</h3><ol class="pasosok">${f.pasos.map(p => `<li><b>${esc(p.paso)}</b> · ${esc(p.detalle)}</li>`).join('')}</ol>
      <div class="acc">${desc(f.anexo_salida)} ${desc(f.registro)} <button onclick="setView('anexo')">Ver detalle en Anexo 7</button></div>`;
    h += '<div class="scroll"><table class="t"><tr><th>Bloque</th><th>Hoja del Anexo</th><th>Filas</th><th>Celdas actualizadas</th><th>Líneas con Fee A1 distinto</th><th>Variación Fee A1</th><th style="text-align:left">Mayores variaciones</th></tr>';
    for (const b of f.bloques) {
      const top = [...b.lineas].sort((x, y) => Math.abs(y.var || 0) - Math.abs(x.var || 0)).slice(0, 3);
      const rango = b.var_min == null ? '—' : b.var_min === b.var_max ? varPct(b.var_min) : `${varPct(b.var_min)} a ${varPct(b.var_max)}`;
      h += `<tr><td><b>${esc(AL(b.mdc))}</b></td><td>${esc(b.hoja)}</td><td>${esc(b.filas)}</td><td>${b.celdas || '—'}</td><td>${b.lineas.length || '—'}</td><td>${rango}</td>
        <td style="text-align:left">${top.map(x => `${esc(x.id)} ${fmt(x.antes)} → ${fmt(x.despues)} (${varPct(x.var)})`).join(' · ')}</td></tr>`;
    }
    h += '</table></div><p class="hint">Variación respecto del Anexo base que subió. Si un bloque no cambia, su MdC no se movió con el cambio.</p>';
  }
  return h + '</div>';
}
const varPct = v => v == null ? '—' : (v > 0 ? '+' : '') + PCT.format(v);
function enlazarFlujo(e) {
  const b = $('#btnFlujo'); if (!b) return;
  b.onclick = () => {
    const pend = Object.entries(e.pendientes || {});
    const defl = $('#flDefl').value;
    if (defl === 'cero' && !confirm('Llevar a 0% los deflactores negativos baja el precio de los años siguientes respecto del MdC. ¿Continuar?')) return;
    if (!confirm((pend.length ? `Se guardará una versión con los cambios del registro (${pend.map(([c, n]) => c + ' ' + n).join(', ')}), se recalcularán los 6 MdC` : 'No hay cambios en el registro: se usan los archivos subidos')
      + ` y se generará el Anexo 7 desde «${$('#flAnexo').value}» (el base no se modifica). ¿Continuar?`)) return;
    lanzar('/api/libro/actualizar-todo', { anexo: $('#flAnexo').value, deflactor: defl }, 'libro');
  };
}

/* ================================================================ vista Anexo 7 */
async function renderAnexo() {
  const box = $('#anexoView');
  if (!box.innerHTML) box.innerHTML = '<div class="empty">Cargando…</div>';
  const [e, r, av] = await Promise.all([libroEstado(), resultado('anexo'), api('/api/anexo-vivo').catch(err => ({ error: err.message }))]);
  const lo = S.estado && S.estado.recalculador === 'LibreOffice';
  let h = '<div class="pgrid">';
  h += anexoVivoHtml(av);
  h += `<div class="card span12"><h2>Generar una copia del Anexo 7 <span class="sub">archivo nuevo en salida/ (el del proyecto no se toca), con verificación opcional</span></h2>
    <div class="form">
      <label>Anexo base <select id="axBase" class="sel">${e.anexos.map(a => `<option>${esc(a)}</option>`).join('') || '<option value="">— suba el Anexo en Archivos —</option>'}</select></label>
      <label>Fuente de los MdC ${fuenteSelect('axFuente')}</label>
      <label>Deflactores negativos <select id="axDefl" class="sel"><option value="informar">Informar (no tocar)</option><option value="cero">Llevar a 0% y rehacer J/L/N/P (decisión comercial)</option></select></label>
      <label class="tog"><input type="checkbox" id="axVerif" ${lo ? 'checked' : 'disabled'}> Verificar con LibreOffice ${lo ? '(≈ 1 min)' : '(no instalado)'}</label>
    </div>
    <div class="acc"><button id="axRevisar" ${ocupado() || !e.anexos.length ? 'disabled' : ''}>Revisar (sin escribir)</button>
      <button id="axGenerar" class="primary" ${ocupado() || !e.anexos.length ? 'disabled' : ''}>Generar Anexo 7</button>
      <span class="hint">El Anexo base no se modifica: se escribe una copia en salida/anexo_&lt;fecha&gt;/.</span></div>
    <div class="tareaslot">${tareaHtml(['anexo'])}</div></div>`;
  if (r) h += anexoResultadoHtml(r);
  box.innerHTML = h + '</div>';
  const go = solo => {
    const deflactor = $('#axDefl').value;
    if (deflactor === 'cero' && !confirm('Llevar a 0% los deflactores negativos baja el precio de los años siguientes respecto del MdC. Es una decisión comercial. ¿Continuar?')) return;
    lanzar('/api/libro/anexo', { anexo: $('#axBase').value, fuente: $('#axFuente').value, deflactor, verificar: !solo && $('#axVerif').checked, solo_revisar: solo }, 'anexo');
  };
  enlazarAnexoVivo(av);
  $('#axRevisar').onclick = () => go(true);
  $('#axGenerar').onclick = () => go(false);
}

function anexoResultadoHtml(r) {
  let h = `<div class="card span12"><h2>${r.solo_revisar ? 'Revisión' : 'Anexo generado'} · ${fechaCorta(r.fecha)} <span class="sub">base ${esc(r.anexo_base)} · fuente ${esc(r.fuente)} · deflactores: ${esc(r.deflactor)}</span></h2>`;
  if (r.salida) h += `<div class="acc">${desc(r.salida)} ${desc(r.registro)}</div>`;
  // chequeos
  const ref = r.chequeos[0];
  h += '<h3>Chequeos del libro</h3><div class="scroll"><table class="t"><tr><th>MdC</th><th>Margen C9:C18</th><th>Horas AE15</th><th>IPC L:N</th><th>IA</th><th>IPC vinculado</th></tr>';
  for (const q of r.chequeos) {
    const d = k => q.mdc !== ref.mdc && JSON.stringify(q[k]) !== JSON.stringify(ref[k]) ? 'dif' : '';
    const iaD = q.mdc !== ref.mdc && ((q.ia === 'Sin IA') !== (ref.ia === 'Sin IA')) ? 'dif' : '';
    h += `<tr><td><b>${esc(AL(q.mdc))}</b></td><td class="${d('margen')}">${q.margen.map(x => PCT.format(x)).join(', ')}</td><td class="${d('horas')}">${fmt(q.horas)}</td>
      <td class="${d('ipc')}">${q.ipc.map(x => typeof x === 'number' ? PCT.format(x) : esc(x)).join(' / ')}</td><td class="${iaD}">${esc(q.ia)}</td><td class="${q.ipc_vinculado.length ? 'warn' : ''}">${esc(q.ipc_vinculado.join(', '))}</td></tr>`;
  }
  h += '</table></div>';
  // cambios
  const grupos = {};
  for (const c of r.cambios) { const k = `${c[0]}|${c[6]}`; grupos[k] = (grupos[k] || 0) + 1; }
  h += `<h3>Cambios ${r.solo_revisar ? 'propuestos' : 'aplicados'}: ${r.cambios.length}</h3>`;
  if (r.cambios.length) {
    h += `<p class="hint">${Object.entries(grupos).map(([k, n]) => `${esc(k.replace('|', ' · '))}: <b>${n}</b>`).join(' &nbsp; ')}</p>`;
    h += '<details><summary>Detalle celda a celda</summary><div class="scroll tall"><table class="t"><tr><th>Hoja</th><th>MdC</th><th>Celda</th><th>ID</th><th style="text-align:left">Antes</th><th style="text-align:left">Después</th><th>Motivo</th></tr>';
    for (const c of r.cambios) h += `<tr><td>${esc(c[0])}</td><td>${esc(AL(c[1]))}</td><td>${esc(c[2])}</td><td>${esc(c[3])}</td><td style="text-align:left" class="mono">${esc(typeof c[4] === 'number' ? fmt(c[4]) : c[4] ?? '')}</td><td style="text-align:left" class="mono">${esc(typeof c[5] === 'number' ? fmt(c[5]) : c[5] ?? '')}</td><td>${esc(c[6])}</td></tr>`;
    h += '</table></div></details>';
  } else h += '<p class="hint">El Anexo base ya coincide con los MdC.</p>';
  // guardia de deflactores
  const bloq = r.negativos.filter(x => x[5]);
  h += `<h3>Guardia de deflactores <span class="sub">esto no es un error de la app: es la decisión pendiente §5.2</span></h3>
    <p class="hint">Un <b>deflactor</b> es el % en que baja el fee de un año al siguiente: A2 = año 2 vs año 1 (columna <b>I</b> del Anexo), A3 (<b>K</b>), A4 (<b>M</b>), A5 (<b>O</b>).
    Un deflactor <b>negativo</b> significa que el fee <b>sube</b> ese año. La plantilla exige que A2, A3 y A4 estén entre 0 % y 100 %; si no, la columna R no da «OK» y 01_Cobertura queda «Pendiente de tarifas».
    A5 no se valida, pero la instrucción del Anexo dice «0 % si no hay reducción».</p>`;
  if (!r.negativos.length) h += '<p class="badge verde">Sin deflactores negativos</p>';
  else {
    h += `<div class="kpis"><div class="kpi ${bloq.length ? 'bad' : ''}"><b>${bloq.length}</b> filas bloquean «Completo» (A2–A4 negativo)</div><div class="kpi"><b>${r.negativos.length - bloq.length}</b> filas con solo A5 negativo</div>
      ${r.deflactor === 'cero' ? '<div class="kpi ok">Aplicado: negativos llevados a 0% con la cadena de fees rehecha</div>' : ''}</div>`;
    const vals = r.negativos_valores || [];
    const celda = (v, col) => typeof v === 'number' ? `<td class="${v < 0 ? 'neg' : ''}" title="columna ${col}">${PCT.format(v)}</td>` : '<td></td>';
    h += '<div class="scroll"><table class="t"><tr><th>Hoja</th><th>MdC</th><th>Fila</th><th>ID</th><th style="text-align:left">Perfil</th><th>Fee A1 (H)</th><th>A2 (I)</th><th>A3 (K)</th><th>A4 (M)</th><th>A5 (O)</th><th>Efecto</th></tr>';
    const filas = vals.length ? vals : r.negativos.map(x => ({ hoja: x[0], mdc: x[1], fila: x[2], id: x[3], bloquea: x[5] }));
    for (const x of filas) h += `<tr class="${x.bloquea ? 'rowbad' : ''}"><td>${esc(x.hoja)}</td><td>${esc(AL(x.mdc))}</td><td>${x.fila}</td><td>${esc(x.id)}</td><td class="lab" style="text-align:left">${esc(x.perfil ?? '')}</td>
      <td>${typeof x.H === 'number' ? fmt(x.H) : ''}</td>${celda(x.I, 'I')}${celda(x.K, 'K')}${celda(x.M, 'M')}${celda(x.O, 'O')}
      <td>${x.bloquea ? badge('el fee sube en A2–A4 · bloquea «Completo»', 'rojo') : badge('el fee sube en A5', 'ambar')}</td></tr>`;
    h += '</table></div><p class="hint">Opciones (las decide usted): llevarlos a 0% al generar (cambia el precio de los años siguientes), corregirlos en el MdC (curvas de FTE o sueldos que suben) o subir el Fee A1.</p>';
  }
  // verificación
  const v = r.verificacion;
  if (v) {
    h += '<h3>Verificación (Anexo recalculado con LibreOffice)</h3>';
    if (!v.disponible) h += '<p class="hint">LibreOffice no disponible: abra el Anexo en Excel para revisarlo.</p>';
    else {
      const ok = v.estados.length - v.pendientes.length;
      h += `<div class="kpis"><div class="kpi ${v.errores.length ? 'bad' : 'ok'}"><b>${v.errores.length}</b> errores (#…)</div>
        <div class="kpi ${v.g_mal.length ? 'bad' : 'ok'}"><b>${v.g_mal.length}</b> celdas G distintas de 08_Dotacion!H</div>
        <div class="kpi ${v.pendientes.length ? 'bad' : 'ok'}"><b>${ok} de ${v.estados.length}</b> alcances «Completo» en 01_Cobertura</div></div>`;
      if (v.pendientes.length) h += `<p class="hint">Pendientes: ${v.pendientes.map(p => `<b>${esc(p[0])}</b> ${p[1]}/${p[2]} líneas OK`).join(' · ')}</p>`;
      if (v.errores.length) h += `<p class="hint">Errores: ${v.errores.slice(0, 10).map(x => esc(x.join(' '))).join(' · ')}</p>`;
    }
  }
  if (r.avisos.length) h += `<h3>Avisos</h3><ul class="avisos">${r.avisos.map(a => `<li>${esc(a)}</li>`).join('')}</ul>`;
  return h + '</div>';
}

/* ================================================================ vista Trazabilidad */
async function renderTraz() {
  const box = $('#trazView');
  if (!box.innerHTML) box.innerHTML = '<div class="empty">Cargando…</div>';
  const [e, r] = await Promise.all([libroEstado(), resultado('trazabilidad')]);
  L.traz = r;
  let h = `<div class="trazwrap"><div class="trazmain"><div class="card"><h2>Trazabilidad · de cada precio del Anexo hasta Dimensionamiento
    <span class="sub">${r ? `trazado ${fechaCorta(r.fecha)} · fuente ${esc(r.fuente)}` : 'aún no trazado'}</span></h2>
    <div class="acc">Fuente ${fuenteSelect('tzFuente')} <button id="tzGo" class="primary" ${ocupado() ? 'disabled' : ''}>Trazar los 6 MdC</button> ${r ? desc(r.reporte) : ''}
    <span class="hint">≈ 10 s. Control: Fee A1 del bloque = PRICING.</span></div><div class="tareaslot">${tareaHtml(['trazabilidad'])}</div>`;
  if (r) {
    const malos = r.resumen.filter(x => x[14] !== 'OK').length;
    h += `<div class="acc"><select id="tzMdc" class="sel"><option value="">Todos los MdC</option>${['IND', 'BLQ', 'B12', 'B13', 'B23', 'T123'].map(c => `<option value="${c}" ${c === L.trazFiltro.mdc ? 'selected' : ''}>${AL(c)}</option>`).join('')}</select>
      <input id="tzQ" class="inp" placeholder="Buscar ID o perfil…" value="${esc(L.trazFiltro.q)}">
      <span class="badge ${malos ? 'rojo' : 'verde'}">${r.resumen.length - malos}/${r.resumen.length} controles OK</span></div>
      <div class="scroll tall"><table class="t sel" id="tzTabla"><tr><th>MdC</th><th>Hoja</th><th>Fila</th><th>Alcance</th><th>ID</th><th style="text-align:left">Perfil / concepto</th><th>Fee A1</th><th>Control</th></tr>`;
    r.resumen.forEach((x, i) => {
      if (L.trazFiltro.mdc && x[0] !== L.trazFiltro.mdc) return;
      const q = L.trazFiltro.q.toLowerCase();
      if (q && !(`${x[4]} ${x[5]}`.toLowerCase().includes(q))) return;
      h += `<tr data-i="${i}" class="${i === L.trazSel ? 'on' : ''}"><td><b>${esc(AL(x[0]))}</b></td><td>${esc(x[1])}</td><td>${x[2]}</td><td>${esc(x[3])}</td><td>${esc(x[4])}</td><td style="text-align:left">${esc(x[5])}</td><td>${fmt(x[7])}</td><td>${x[14] === 'OK' ? '✓' : badge('REVISAR', 'rojo')}</td></tr>`;
    });
    h += '</table></div>';
  }
  h += `</div></div><aside class="trazdet card" id="tzDet">${r && L.trazSel != null ? trazDetalle(r, L.trazSel) : '<div class="empty">Elija una línea del Anexo para ver de dónde sale su precio.</div>'}</aside></div>`;
  box.innerHTML = h;
  $('#tzGo').onclick = () => lanzar('/api/libro/trazabilidad', { fuente: $('#tzFuente').value }, 'traz');
  if (!r) return;
  $('#tzMdc').onchange = ev => { L.trazFiltro.mdc = ev.target.value; renderTraz(); };
  $('#tzQ').onchange = ev => { L.trazFiltro.q = ev.target.value; renderTraz(); };
  box.querySelectorAll('#tzTabla tr[data-i]').forEach(tr => tr.onclick = () => {
    L.trazSel = +tr.dataset.i;
    box.querySelectorAll('#tzTabla tr.on').forEach(x => x.classList.remove('on')); tr.classList.add('on');
    $('#tzDet').innerHTML = trazDetalle(r, L.trazSel); enlazarIr($('#tzDet'));
  });
  enlazarIr($('#tzDet'));
}

function trazDetalle(r, i) {
  const x = r.resumen[i], [cod, hoja, fila, alc, id, perfil, serv, fee, pr, uds, dir, dist, mens, xv, ctrl] = x;
  const det = r.detalle.filter(d => d[0] === cod && d[1] === hoja && d[2] === fila);
  const esMesa = pr >= 93 && pr <= 98;
  let h = `<h2>${esc(id)} · ${esc(perfil)}</h2><p class="hint">${esc(cod)} · ${esc(hoja)} fila ${fila} · alcance ${esc(alc)} · servicio ${esc(serv)}</p>`;
  h += '<ol class="cadena">';
  h += `<li><b>Anexo ${esc(hoja)}!H${fila}</b> Fee A1 = <b>${fmt(fee)}</b> <span class="hint">(valor pegado desde el MdC ${esc(AL(cod))}, ${irA(cod, hoja, 'H' + fila)})</span></li>`;
  h += esMesa
    ? `<li><b>PRICING!G${pr}</b> (bloque de Mesa) = ${fmt(xv)} ${ctrl === 'OK' ? '✓' : badge('≠ Anexo', 'rojo')} · ${irA(cod, 'PRICING', 'G' + pr)}${uds != null ? ` · unidades ${fmt(uds)}` : ''}</li>`
    : `<li><b>PRICING fila ${pr}</b>: año 1 por unidad X = ${fmt(xv)} ${ctrl === 'OK' ? '✓' : badge('≠ Anexo', 'rojo')} · ${irA(cod, 'PRICING', 'X' + pr)}
       <br><span class="hint">unidades W = ${fmt(uds)} · precio mensual F = ${fmt(mens)} = directo D ${fmt(dir)} + distribuido E ${fmt(dist)}</span></li>`;
  h += `<li><b>${det.length} filas de detalle</b> que alimentan ese precio (PRICING → LS → Dimensionamiento):</li></ol>`;
  h += '<div class="scroll"><table class="t"><tr><th>Aporte</th><th>PRICING</th><th>LS</th><th>Dim.</th><th style="text-align:left">Perfil (Dim E)</th><th>FTE</th><th>Tipo</th><th>Salario</th><th>Precio mensual</th></tr>';
  for (const d of det) {
    h += `<tr><td>${esc(d[5])}</td><td>${irA(cod, 'PRICING', 'B' + d[6])}</td><td>${d[7] && d[8] ? irA(cod, d[7], 'C' + d[8]) : '—'}</td>
      <td>${d[9] ? irA(cod, 'Dimensionamiento', 'F' + d[9]) : '—'}</td><td style="text-align:left">${esc(d[11] ?? '')}</td><td>${fmt(d[12])}</td><td>${esc(d[13] ?? '')}</td><td>${fmt(d[14])}</td><td>${fmt(d[17])}</td></tr>`;
  }
  h += '</table></div><p class="hint">Los enlaces abren la celda en la grilla con ese MdC activo.</p>';
  return h;
}

/* ================================================================ aviso de sincronía al editar el IND */
function mostrarSincronia(sheet, items) {
  const bar = $('#syncbar');
  const codes = [...new Set(items.flatMap(x => x.codes))];
  const origen = [...new Set(items.flatMap(x => x.origen || []))];
  bar.innerHTML = `<div><b>Editó ${esc(ALS(origen))}.</b> ${items.length === 1 ? `La celda ${esc(sheet)}!${esc(items[0].addr)} estaba` : `${items.length} celdas estaban`} igual en
    <b>${esc(ALS(codes))}</b>. ${origen.includes('IND') ? 'Si es un cambio del maestro, conviene llevarlo también a ellos.' : 'Si el cambio vale para todos, llévelo también a ellos' + (codes.includes('IND') ? ' (incluido el IND, el maestro).' : '.')}
    <span class="hint">${items.slice(0, 4).map(x => `${esc(x.addr)} → ${esc(ALS(x.codes))}`).join(' · ')}${items.length > 4 ? ' …' : ''}</span></div>
    <button id="syncSi" class="primary">Propagar a ${esc(ALS(codes))}</button><button id="syncNo">Solo ${esc(ALS(origen))}</button>`;
  bar.hidden = false;
  $('#syncNo').onclick = () => { bar.hidden = true; };
  $('#syncSi').onclick = async () => {
    bar.hidden = true;
    const cambios = items.map(x => ({ addr: x.addr, contenido: x.contenido, ambito: x.codes }));
    try {
      const r = await api('/api/editar', { method: 'POST', body: JSON.stringify({ sheet, label: `Sincronía ${ALS(origen)} → ${ALS(codes)}`, cambios }) });
      toast(`Propagado a ${ALS(codes)}: ${r.entrada ? r.entrada.cells.length : 0} celdas`);
      await afterEdit();
    } catch (e) { toast(e.message, true); }
  };
}

/* ---------------------------------------------------------------- Anexo del proyecto, vivo por bloque */
function anexoVivoHtml(av) {
  if (av.error) return `<div class="card span12"><h2>Anexo del proyecto</h2><p class="warn">${esc(av.error)}</p></div>`;
  const sit = b => b.error ? badge(b.error, 'rojo')
    : b.situacion === 'pendiente' ? badge(`${b.pendientes} cambio(s) sin recalcular`, 'ambar')
    : b.celdas ? badge(`${b.celdas} celdas por actualizar`, 'azul') + (b.situacion === 'simulado' ? ' ' + badge('margen: precio exacto', 'verde') : '')
    : badge('al día', 'verde');
  const man = b => b.manuales ? ' ' + badge(`✋ ${b.manuales} fijada(s) a mano`, 'ambar') + ` <button class="mini" data-avlib="${b.code}" title="Esas celdas vuelven a salir del MdC en la próxima actualización">Liberar</button>` : '';
  const porAct = av.bloques.filter(b => b.celdas && !b.error && b.situacion !== 'pendiente');
  const pend = av.bloques.filter(b => b.situacion === 'pendiente');
  let h = `<div class="card span12 flujocard"><h2>Anexo del proyecto <span class="sub">${esc(av.anexo)} · modificado ${fechaCorta(av.fecha)} · cada bloque sale de su MdC</span></h2>
    <div class="acc"><button class="primary" id="avAct" ${porAct.length ? '' : 'disabled'}>Actualizar ${porAct.length ? porAct.map(b => esc(b.alias)).join(', ') : 'bloques cambiados'}</button>
      <label class="tog" title="Al cambiar un MdC, su bloque se actualiza solo en el Anexo del proyecto (al instante si es el margen; si no, al terminar el recálculo)"><input type="checkbox" id="avAuto" ${av.auto ? 'checked' : ''}> Mantener el Anexo al día solo</label>
      <button id="avEdit" title="Abre el Anexo del proyecto a todo el ancho para editarlo como en Excel">✎ Editar el Anexo</button>
      <button class="mini" id="avVer">Ver el Anexo al lado</button><button class="mini" id="avExcel">Abrir en Excel</button></div>
    ${pend.length ? `<p class="hint">⚠ ${pend.map(b => esc(b.alias)).join(', ')}: tiene cambios que todavía no se recalculan. ${av.recalculador ? `Se recalcula con ${esc(av.recalculador)} (casilla «Recalcular al editar» o botón Recalcular) y después se actualiza su bloque.` : 'No hay LibreOffice ni Excel con pywin32 para recalcular aquí: abra el MdC en Excel, guárdelo y use «Releer archivos».'}</p>` : ''}
    <div class="scroll"><table class="t"><tr><th>Bloque</th><th>Hoja del Anexo</th><th>Filas</th><th>Estado</th><th style="text-align:left">Líneas que cambian (Fee A1)</th><th></th></tr>`;
  for (const b of av.bloques) {
    const top = b.lineas.slice(0, 3).map(l => `${esc(l[1])} ${fmt(l[2])} → <b>${fmt(l[3])}</b>${l[4] != null ? ` (${(l[4] > 0 ? '+' : '') + PCT.format(l[4])})` : ''}`).join(' · ');
    h += `<tr><td><b>${esc(b.alias)}</b></td><td>${esc(b.hoja)}</td><td>${esc(b.filas)}</td><td>${sit(b)}${man(b)}</td>
      <td class="lab" style="text-align:left">${top}${b.lineas.length > 3 ? ` · y ${b.lineas.length - 3} más` : ''}</td>
      <td>${b.celdas && !b.error && b.situacion !== 'pendiente' ? `<button class="mini" data-avb="${b.code}">Actualizar</button>` : ''}</td></tr>`;
  }
  h += '</table></div>';
  if (av.historial && av.historial.length) h += `<p class="hint">Últimas actualizaciones: ${av.historial.slice(0, 5).map(x => `${esc(x.fecha)} · ${esc(x.bloques.map(c => AL(c)).join(', '))} (${x.celdas} celdas)`).join(' · ')}. El Anexo anterior queda en originales/_retirados/.</p>`;
  h += '<p class="hint">Lo que edite a mano en el Anexo y guarde «en el Anexo del proyecto» queda fijado (borde morado): la actualización por bloque no lo pisa hasta que lo libere.</p>';
  h += '<p class="hint">Las fórmulas del Anexo (validación, 01_Cobertura) se recalculan al abrirlo en Excel.</p></div>';
  return h;
}
function enlazarAnexoVivo(av) {
  if (av.error) return;
  const act = async codes => {
    try {
      const r = await api('/api/anexo-vivo/actualizar', { method: 'POST', body: JSON.stringify({ codes }) });
      toast(r.hechos.length ? `Anexo actualizado: ${r.hechos.map(x => `${AL(x.code)} (${x.lineas} líneas)`).join(', ')}` : (r.mensaje || 'Nada que actualizar'));
      renderAnexo();
    } catch (e) { toast(e.message, true); }
  };
  $('#avAct').onclick = () => act(null);
  document.querySelectorAll('[data-avb]').forEach(b => b.onclick = () => act([b.dataset.avb]));
  $('#avAuto').onchange = async ev => { await api('/api/anexo-vivo/auto', { method: 'POST', body: JSON.stringify({ activo: ev.target.checked }) }); toast(ev.target.checked ? 'El Anexo se mantendrá al día con cada cambio de MdC' : 'Actualización automática del Anexo desactivada'); };
  $('#avExcel').onclick = async () => { try { const r = await api('/api/abrir-excel', { method: 'POST', body: JSON.stringify({ id: 'mdc:' + av.anexo }) }); toast(r.mensaje); } catch (e) { toast(e.message, true); } };
  const verAnexo = async ancho => { setView('hoja'); if (!P2.on) p2Toggle(true); await new Promise(r => setTimeout(r, 600)); const l = P2.libros.find(x => x.tipo === 'anexo'); if (l) await p2Abrir('lib:' + l.id, null); if (ancho !== !!P2.ancho) p2Ancho(ancho); };
  $('#avVer').onclick = () => verAnexo(false);
  $('#avEdit').onclick = () => verAnexo(true);
  document.querySelectorAll('[data-avlib]').forEach(b => b.onclick = async () => {
    if (!confirm(`Las celdas fijadas a mano del bloque ${AL(b.dataset.avlib)} volverán a salir de su MdC en la próxima actualización. ¿Liberar?`)) return;
    try { const r = await api('/api/anexo-vivo/liberar', { method: 'POST', body: JSON.stringify({ code: b.dataset.avlib }) }); toast(`${r.liberadas} celda(s) liberada(s)`); renderAnexo(); } catch (e) { toast(e.message, true); }
  });
}
