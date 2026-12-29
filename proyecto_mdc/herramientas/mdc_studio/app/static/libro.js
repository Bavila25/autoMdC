/* MdC Studio · el libro: revisión, vínculos entre MdC, propagación desde el Independiente (IND)
   y «Actualizar todo» (la vista Anexo 7 está en visor.js). La lógica vive en herramientas/*.py; aquí solo se muestra y se decide. */
'use strict';

const L = { estado: null, poll: null, origen: 'IND', forzar: new Set(), filtroProp: 'se propaga', filtroImp: true };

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
  if (rev.estructura_t123) h += `<p class="hint"><b>Estructura del Integral:</b> ${esc(rev.estructura_t123)} Las celdas del Integral que no calzan con el Indep no se comparan.</p>`;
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
    ${O === 'T123' ? ' Desde Integral se propaga todo lo que calza con el Indep; las celdas del Dimensionamiento que no calzan quedan para hacer a mano.' : ''}</span></div>`;
  const et = e.estructura_t123;
  if (et) h += `<p class="hint ${et.alineada ? '' : 'warn'}"><b>Estructura del Integral</b> (medida con los datos, contra el Indep): ${esc(et.texto)}${et.alineada ? '' : ' En esas celdas no se propaga, no se aplica la palanca FTE ni se traen fórmulas.'}</p>`;
  h += `<div class="pasos"><div class="paso"><span class="n">a</span><div><b>Línea base de ${AL(O)}</b> (cómo estaba antes de editar)<br>
    ${b ? `<span class="hint">${esc(b.archivo)} · fijada ${fechaCorta(b.fecha)} · ${NF0.format(b.celdas)} celdas</span>` : '<span class="hint" style="color:var(--err)">Sin línea base.</span>'}
    <div class="acc"><select id="baseSel" class="sel">${cands.map(c => `<option value="${esc(c.ruta)}">${esc(c.titulo)}</option>`).join('')}</select>
    <button id="btnBase" ${ocupado() || !cands.length ? 'disabled' : ''}>Fijar línea base</button></div>
    <span class="hint">Al subir un ${AL(O)} nuevo en Archivos, el anterior queda en <i>retirados</i>: elíjalo aquí como base.</span></div></div>`;
  h += `<div class="paso"><span class="n">b</span><div><b>Revisar qué se propagaría</b> (no escribe nada)
    <div class="acc"><input id="pHojas" class="inp" placeholder="Solo hojas (coma)"><input id="pExcl" class="inp" placeholder="Excluir hojas (coma)"><input id="pDest" class="inp" placeholder="Solo destinos (Bloques, EU+Can…)">
    <button id="btnPropRev" class="primary" ${!b || ocupado() ? 'disabled' : ''}>Revisar</button></div>
    <span class="hint">Ej. solo sueldos: «Dimensionamiento». Solo el interruptor de IA: «Costos Relacionados,ITO Palancas,CANALES Palancas». No se propagan hojas del Anexo ni Hoja1..3. Solo se escribe donde la fila y la columna son las mismas que en ${AL(O)} (textos y fórmulas iguales, medido contra la línea base); lo demás queda «sin calce» para revisar a mano.</span></div></div>`;
  h += `<div class="paso"><span class="n">c</span><div><b>Registrar</b>: las celdas «se propaga» (y los conflictos que marque) pasan al Registro, reversibles. Luego <b>Actualizar todo</b> (arriba) recalcula los MdC y rehace el Anexo 7.</div></div></div>`;
  if (!prop) return h + '</div>';
  const po = prop.origen || 'IND';
  const FUERA = 'Integral: columna sin calce con el Indep (manual)';
  const SIN_CALCE = 'sin calce: no es la misma fila o columna que en el origen (manual)';
  const estados = ['se propaga', 'ya estaba igual', 'conflicto: valor propio del escenario', 'conflicto: falta vínculo en destino', SIN_CALCE, FUERA, 'sin hoja en el destino'];
  for (const c of Object.values(prop.conteo || {})) if (c['fila corrida T123 (manual)']) c[FUERA] = (c[FUERA] || 0) + c['fila corrida T123 (manual)'];   // resultados de antes del 28-12
  h += `<h3>Resultado ${fechaCorta(prop.fecha)} · origen <b>${esc(AL(po))}</b> · ${NF0.format(prop.n_cambios)} celdas cambiaron <span class="sub">base ${esc(prop.base ? prop.base.archivo : '')}</span></h3>`;
  if (prop.n_cambios) {
    h += `<p class="hint">Por hoja: ${prop.por_hoja.map(([hh, n]) => `${esc(hh)} (${n})`).join(' · ')}</p>`;
    h += `<div class="scroll"><table class="t"><tr><th>Destino</th>${estados.map(x => `<th>${esc(x)}</th>`).join('')}</tr>`;
    for (const [d, c] of Object.entries(prop.conteo)) h += `<tr><td><b>${esc(AL(d))}</b></td>${estados.map(x => `<td class="${c[x] && x.startsWith('conflicto') ? 'warn' : c[x] && x === 'se propaga' ? 'okc' : ''}">${c[x] || ''}</td>`).join('')}</tr>`;
    h += '</table></div>';
    const nconf = prop.filas.filter(f => f[3] === 'conflicto: valor propio del escenario').length;
    h += `<div class="acc">${prop.registrado ? `<span class="badge verde">Registrado ${fechaCorta(prop.registrado.fecha)}: ${prop.registrado.entradas.length} entradas</span> <button onclick="abrirRegistro()">Ver registro</button>`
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
      <div class="acc">${desc(f.anexo_salida)} ${desc(f.registro)} <button onclick="setView('anexo')">Ver el Anexo</button></div>`;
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
