/* MdC Studio · vista Comparativa: una ronda de MdC contra otra (app/rondas.py).
   Arriba se eligen o suben las dos rondas y se les pone número; abajo, el informe: ✓ el cambio se entiende,
   ▲ algo no cuadra o no se ve el motivo. Que un valor cambie no es alarma. */
'use strict';
const RR = { datos: null, a: null, b: null, inf: null, filtro: 'todos', hoja: '', mdc: '', abierto: null, reloj: null, edFil: 'todos', edMdc: '', edAb: null, edTodo: {} };
const RR_USO = { si: 'Se compara', ref: 'Solo referencia', no: 'No se usa' };
const rrMonto = v => v == null ? '—' : Math.abs(v) >= 1e6 ? NF2.format(v / 1e6) + ' M' : NF0.format(v);
const rrVar = v => v == null ? '—' : (v > 0 ? '+' : '') + new Intl.NumberFormat('es-CL', { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 1 }).format(v);
const rrRonda = id => RR.datos.rondas.find(r => r.id === id) || null;
const rrMarca = e => e === 'ok' ? '<span class="rr-ok" title="Se entiende">✓</span>' : e === 'alerta' ? '<span class="rr-no" title="Por revisar">▲</span>' : '<span class="rr-nada">·</span>';
const rrNom = c => (RR.datos && RR.datos.codigos[c]) || c;
const rrTags = cs => (cs || []).map(c => `<span class="rr-tag">${esc(AL(c))}</span>`).join('');

function rrGuardarEleccion() { try { localStorage.setItem('rondas', JSON.stringify({ a: RR.a, b: RR.b })); } catch (e) { } }

async function renderRondas() {
  const box = $('#rondasView');
  if (!box.innerHTML) box.innerHTML = '<div class="empty">Cargando…</div>';
  try { RR.datos = await api('/api/rondas'); }
  catch (e) { box.innerHTML = `<div class="empty">${esc(e.message)}</div>`; return; }
  const hay = id => id && rrRonda(id);
  if (!hay(RR.a) && !hay(RR.b)) {
    let g = {}; try { g = JSON.parse(localStorage.getItem('rondas') || '{}'); } catch (e) { }
    const u = RR.datos.informes[0] || {};
    RR.a = hay(g.a) ? g.a : hay(u.a) ? u.a : null;
    RR.b = hay(g.b) ? g.b : hay(u.b) ? u.b : null;
  }
  if (!hay(RR.a)) RR.a = null;
  if (!hay(RR.b)) RR.b = null;
  await rrCargarInforme();
  rrPintar();
  if (RR.datos.tarea.corriendo) rrSeguir();
}

async function rrCargarInforme() {
  RR.inf = null;
  if (!RR.a || !RR.b || !RR.datos.informes.some(x => x.a === RR.a && x.b === RR.b)) return;
  try { RR.inf = (await api(`/api/rondas/informe?a=${RR.a}&b=${RR.b}`)).informe; } catch (e) { toast(e.message, true); }
}

function rrPintar() {
  const box = $('#rondasView'), top = box.scrollTop;
  box.innerHTML = `<div class="rr">${rrEleccion()}<div id="rrTarea"></div><div id="rrInforme">${RR.inf ? rrInforme(RR.inf) : rrVacio()}</div></div>`;
  box.scrollTop = top;
  rrEnlazar();
}

const rrVacio = () => RR.a && RR.b ? '' : `<div class="card"><p class="hint">Elija o suba las dos rondas, póngales su número y pulse «Comparar». Sirve un .zip tal como se descarga de OneDrive o la carpeta descomprimida, con los MdC y el Anexo.</p></div>`;

/* ---------- elegir las dos rondas ---------- */
function rrEleccion() {
  const a = rrRonda(RR.a), b = rrRonda(RR.b);
  const falta = !a || !b ? 'Falta elegir una ronda' : a.id === b.id ? 'Son la misma ronda' : !(a.numero || a.nombre) || !(b.numero || b.nombre) ? 'Ponga el número de cada ronda' : '';
  const trabaja = RR.datos.tarea.corriendo;
  return `<div class="card"><h2>Comparativa de rondas <span class="sub">qué cambió entre dos carpetas de MdC y por qué</span></h2>
    <div class="rr-par">${rrLado('a', 'Antes', a)}<div class="rr-flecha">→</div>${rrLado('b', 'Después', b)}</div>
    <div class="rr-acc"><button class="primary big" id="rrComparar" ${falta || trabaja ? 'disabled' : ''}>${RR.inf ? 'Volver a comparar' : 'Comparar'}</button>
      <button class="ghost" id="rrInvertir" ${a && b ? '' : 'disabled'} title="Cambia cuál es antes y cuál después">⇄ Invertir</button>
      <span class="hint">${falta ? esc(falta) : RR.inf ? 'Comparado el ' + fechaCorta(RR.inf.fecha) : 'La primera vez tarda cerca de un minuto y medio; después es inmediato.'}</span></div></div>`;
}

function rrLado(k, tit, r) {
  const ops = RR.datos.rondas.map(x => `<option value="${x.id}" ${r && x.id === r.id ? 'selected' : ''}>${esc(x.titulo)} · ${x.n_mdc} MdC · ${esc(x.origen.slice(0, 40))}</option>`).join('');
  let h = `<div class="rr-lado" data-lado="${k}"><div class="rr-ltit"><b>${tit}</b>
    <select data-rrsel="${k}" aria-label="Ronda ${tit.toLowerCase()}"><option value="">${RR.datos.rondas.length ? '— elegir una ronda guardada —' : '— todavía no hay rondas —'}</option>${ops}</select></div>
    <div class="rr-subir"><button data-rrzip="${k}">Subir .zip</button><button data-rrcar="${k}">Subir carpeta</button>
      <button data-rrproy="${k}" title="Toma los MdC y el Anexo del proyecto abierto, tal como se subieron (sin las ediciones aún no descargadas)">Usar los MdC del proyecto</button></div>`;
  if (!r) return h + '<p class="hint">También puede arrastrar aquí el .zip.</p></div>';
  const usados = r.archivos.filter(f => f.uso === 'si').length, anexo = r.archivos.some(f => f.uso === 'si' && f.code === 'ANEXO');
  const faltan = Object.keys(RR.datos.codigos).filter(c => c !== 'ANEXO' && !r.archivos.some(f => f.uso === 'si' && f.code === c));
  h += `<div class="rr-num"><label>Ronda <input data-rrnum="${r.id}" value="${esc(r.numero)}" placeholder="n.º" maxlength="12" ${r.numero ? '' : 'class="falta"'}></label>
    <label class="rr-nom">Nombre <input data-rrnom="${r.id}" value="${esc(r.nombre)}" placeholder="opcional" maxlength="80"></label></div>
    <details class="rr-arch" ${r.numero || r.nombre ? '' : 'open'}><summary>${usados} archivos se comparan${anexo ? ' (con Anexo)' : ' · sin Anexo'}${faltan.length ? ` · <b class="rr-falta">faltan ${faltan.map(c => esc(AL(c))).join(', ')}</b>` : ''}</summary>
    <table class="t"><tr><th style="text-align:left">MdC</th><th style="text-align:left">Archivo</th><th style="text-align:left">Uso</th></tr>${r.archivos.map(f => {
      const mdc = f.tipo === 'mdc', sel = mdc ? `<select data-rrcode="${r.id}" data-f="${f.archivo}" aria-label="MdC"><option value="">¿cuál es?</option>${Object.entries(RR.datos.codigos).filter(([c]) => c !== 'ANEXO').map(([c, n]) => `<option value="${c}" ${c === f.code ? 'selected' : ''}>${esc(n)}</option>`).join('')}</select>` : esc(f.tipo === 'anexo' ? 'Anexo 7' : 'Otro');
      const uso = mdc || f.tipo === 'anexo' ? `<select data-rruso="${r.id}" data-f="${f.archivo}" aria-label="Uso">${Object.entries(RR_USO).filter(([u]) => mdc || u !== 'ref').map(([u, n]) => `<option value="${u}" ${u === f.uso ? 'selected' : ''}>${n}</option>`).join('')}</select>` : '<span class="hint">No se usa</span>';
      return `<tr class="${f.uso === 'si' ? '' : 'rr-off'}"><td>${sel}</td><td class="lab" title="${esc(f.ruta)}">${esc(lnCortoNombre(f.nombre))}${f.motivo ? `<small>${esc(f.motivo)}</small>` : ''}</td><td style="text-align:left">${uso}</td></tr>`;
    }).join('')}</table>
    <p class="hint">Origen: ${esc(r.origen)} · ${fechaCorta(r.fecha)} · ${KB(r.bytes)} <button class="mini peligro" data-rrdel="${r.id}">Eliminar esta ronda</button></p></details></div>`;
  return h;
}

/* ---------- informe ---------- */
function rrInforme(r) {
  const [ra, rb] = r.rondas.map(esc), e = r.ediciones, k = (t, s) => `<div class="kpi"><b>${e[t].length}</b>${s}</div>`;
  let h = r.desactualizado ? '<p class="warn">Cambió qué archivo se usa en alguna ronda después de comparar. Pulse «Volver a comparar» para actualizar el informe.</p>' : '';
  h += `<div class="card"><div class="rr-cab"><h2>${ra} <span class="rr-flecha">→</span> ${rb}</h2><span class="ln-sp"></span>
      <a class="rr-xls" href="/api/rondas/excel?a=${r.a}&b=${r.b}" download>⬇ Descargar informe en Excel</a></div>
    <div class="kpis">${e ? k('servicio', 'servicios editados') + k('perfil', 'perfiles editados') + k('item', 'ítems de costo editados') : ''}
      <div class="kpi ok"><b>✓ ${r.n_ok}</b>partes de hoja que se entienden</div><div class="kpi ${r.n_alerta ? 'bad' : ''}"><b>▲ ${r.n_alerta}</b>partes de hoja por revisar</div></div>`;
  const aus = [...(r.solo_a.length ? [`${r.solo_a.join(', ')} solo está en ${r.rondas[0]}`] : []), ...(r.solo_b.length ? [`${r.solo_b.join(', ')} solo está en ${r.rondas[1]}`] : [])];
  if (aus.length) h += `<p class="hint">${esc(aus.join('; '))}: no se puede comparar.</p>`;
  h += `</div>${rrEdiciones(r)}<div class="card"><h2>Fórmulas y coherencia entre MdC <span class="sub">el resto de las hojas que trabaja el equipo</span></h2><div class="rr-dos">`;
  const frases = (xs, e) => `<ul class="rr-fr">${xs.map(x => `<li>${rrMarca(e)}<div><button class="rr-ir" data-rrir="${esc(x.id)}">${esc(x.hoja)} · ${esc(x.zona)}</button> ${rrTags(x.mdc && x.mdc.length < r.mdcs.length ? x.mdc : [])}<p>${esc(x.texto)}</p></div></li>`).join('')}</ul>`;
  h += `<div><h3>Lo que conviene revisar</h3>${r.titulares.revisar.length ? frases(r.titulares.revisar, 'alerta') : '<p class="hint">Nada: todos los cambios tienen explicación.</p>'}</div>
    <div><h3>Lo que cambió y se entiende</h3>${r.titulares.entendido.length ? frases(r.titulares.entendido, 'ok') : '<p class="hint">—</p>'}</div></div></div>`;
  h += rrTabla(r) + rrPrecios(r) + rrTarifas(r);
  if (r.notas_equipo.length) h += `<details class="card rr-det"><summary>Comentarios nuevos del equipo en los Excel <span class="sub">${r.n_notas}</span></summary>
    <table class="t"><tr><th>MdC</th><th style="text-align:left">Celda</th><th style="text-align:left">Comentario</th></tr>${r.notas_equipo.map(x => `<tr><td>${esc(AL(x.mdc))}</td><td style="text-align:left">${esc(x.hoja)}!${esc(x.celda)}</td><td class="rr-txt">${esc(x.texto)}</td></tr>`).join('')}</table></details>`;
  return h;
}

/* ---------- qué se editó: servicios, perfiles e ítems, uno por uno ---------- */
const RR_TIPO = { servicio: ['Servicios', 'hojas 02 a 05 y líneas de PRICING'], perfil: ['Perfiles', 'Dimensionamiento'], item: ['Ítems de costo', 'Costos Relacionados'] };
const RR_ACC = { agregado: ['Agregado', 'verde'], quitado: ['Quitado', 'rojo'], cambiado: ['Cambiado', 'azul'] };
const RR_PRIMERAS = 10;

function rrEdVisibles(e, t) {
  return e[t].filter(d => (RR.edFil === 'todos' || (RR.edFil === 'alerta') === (d.estado === 'alerta')) && (!RR.edMdc || d.por_mdc[RR.edMdc]));
}

function rrEdiciones(r) {
  const e = r.ediciones;
  if (!e) return '<div class="card" id="rrEd"><h2>Qué se editó</h2><p class="warn">Este informe es de una versión anterior de la app. Pulse «Volver a comparar» para ver los servicios, perfiles e ítems editados.</p></div>';
  const b = (k, t) => `<button class="mini ${RR.edFil === k ? 'sel' : ''}" data-rredfil="${k}" aria-pressed="${RR.edFil === k}">${t}</button>`;
  let h = `<div class="card" id="rrEd"><h2>Qué se editó <span class="sub">servicios, perfiles e ítems por su nombre, antes → después · clic en una fila para ver todo</span></h2>`;
  if (e.n) h += `<div class="rr-fil">${b('todos', `Todos ${e.n}`)}${b('alerta', `▲ Por revisar ${e.n_alerta}`)}${b('ok', `✓ Se entienden ${e.n - e.n_alerta}`)}
      <select id="rrEdMdc" aria-label="MdC"><option value="">Todos los MdC</option>${r.mdcs.map(m => `<option value="${m.code}" ${m.code === RR.edMdc ? 'selected' : ''}>${esc(m.name)}</option>`).join('')}</select></div>`;
  for (const t of Object.keys(RR_TIPO)) h += rrEdTipo(r, e, t);
  return h + '</div>';
}

function rrEdTipo(r, e, t) {
  const [tit, donde] = RR_TIPO[t], xs = rrEdVisibles(e, t), todos = RR.edTodo[t] || xs.length <= RR_PRIMERAS + 2;
  let h = `<section class="rr-ed"><h3>${tit} <span class="sub">${donde} · ${NF0.format(e.total[t])} en total</span></h3><p class="rr-efr">${esc(e.frases[t])}.</p>`;
  const gs = e.grupos[t].filter(g => (RR.edFil === 'todos' || (RR.edFil === 'alerta') === (g.estado === 'alerta')) && (!RR.edMdc || g.mdc.includes(RR.edMdc)));
  if (gs.length) h += `<ul class="rr-fr rr-gr">${gs.map(g => `<li>${rrMarca(g.estado)}<div><b>${NF0.format(g.n)} ${t === 'item' ? 'ítems' : t === 'perfil' ? 'perfiles' : 'servicios'}</b> ${rrTags(g.mdc.length < r.mdcs.length ? g.mdc : [])}
      ${g.estado === 'alerta' || g.nota ? `<button class="mini" data-rredg="${esc(g.id)}">${g.nota ? 'Ver nota' : 'Aclarar todos'}</button>` : ''}<p>${esc(g.texto)}${g.nota ? ` <span class="hint">· ${g.aclarado ? 'Aclarado: ' : 'Nota: '}${esc(g.nota.texto)}</span>` : ''}</p>${RR.edAb === g.id ? rrNota(g, 'ed') : ''}</div></li>`).join('')}</ul>`;
  if (!xs.length) return h + (e[t].length ? '<p class="hint">Ninguno con estos filtros.</p>' : '') + '</section>';
  h += `<div class="scroll rr-scroll"><table class="t rr-t"><tr><th></th><th style="text-align:left">${t === 'item' ? 'Ítem' : t === 'perfil' ? 'Perfil' : 'Servicio'}</th><th style="text-align:left">Qué cambió</th>${r.mdcs.map(m => `<th class="rr-c">${esc(AL(m.code))}</th>`).join('')}</tr>`;
  for (const d of todos ? xs : xs.slice(0, RR_PRIMERAS)) {
    const on = RR.edAb === d.id, acc = RR_ACC[d.accion];
    h += `<tr class="rr-e ${on ? 'on' : ''}" data-rred="${esc(d.id)}" tabindex="0" aria-expanded="${on}"><td class="rr-c">${rrMarca(d.estado)}</td><td class="lab"><b>${esc(d.nombre)}</b> ${acc ? `<span class="badge ${acc[1]}">${acc[0]}</span>` : ''}<small>${esc(d.donde)}${d.fila ? ` · fila ${d.fila}` : ''}</small></td>
      <td class="rr-txt rr-frase">${rrEdCambios(r, d, on ? 99 : 3)}</td>${r.mdcs.map(m => `<td class="rr-c">${rrMarca(d.aclarado && d.por_mdc[m.code] ? 'ok' : d.por_mdc[m.code])}</td>`).join('')}</tr>`;
    if (on) h += `<tr class="rr-d"><td colspan="${r.mdcs.length + 3}">${rrEdDetalle(r, d)}</td></tr>`;
  }
  return h + `</table></div>${todos ? '' : `<button class="mini rr-vermas" data-rredmas="${t}">Ver los ${NF0.format(xs.length)}</button>`}</section>`;
}

function rrEdCambios(r, d, tope) {
  const cs = d.cambios, mas = cs.length - tope;
  return cs.slice(0, tope).map(c => `<div class="rr-cam"><span class="rr-campo">${esc(c.campo)}</span> <span class="rr-antes">${esc(c.a)}</span> → <b>${esc(c.b)}</b> ${rrTags(c.mdc.length < r.mdcs.length ? c.mdc : [])}</div>`).join('') + (mas > 0 ? `<span class="hint">y ${mas} más</span>` : '');
}

function rrEdDetalle(r, d) {
  const li = (xs, e) => `<ul class="rr-fr">${xs.map(x => `<li>${rrMarca(e)}<div>${rrTags(x.mdc)}<p>${esc(x.texto)}</p></div></li>`).join('')}</ul>`;
  const an = Object.entries(d.anios || {});
  return `<div class="rr-caja"><div class="rr-dos">${d.alertas.length ? `<div><h3>Qué revisar</h3>${li(d.alertas, 'alerta')}</div>` : ''}${d.razones.length ? `<div><h3>Por qué cambió</h3>${li(d.razones, 'ok')}</div>` : ''}</div>
    ${an.length ? `<h3>Cantidad por año</h3><div class="scroll"><table class="t"><tr><th>MdC</th>${[1, 2, 3, 4, 5].map(i => `<th>Año ${i}</th>`).join('')}</tr>${an.map(([c, [a, b]]) => `<tr><td>${esc(rrNom(c))}</td>${a.map((v, i) => `<td>${Math.abs(v - b[i]) > 0.004 ? `<span class="rr-antes">${NF2.format(v)}</span> ` : ''}${NF2.format(b[i])}</td>`).join('')}</tr>`).join('')}</table></div>` : ''}
    ${d.ver && r.cambios.some(c => c.id === d.ver) ? `<p><button class="mini" data-rrir="${esc(d.ver)}">Ver sus celdas en la tabla de ✓ y ▲</button></p>` : ''}
    ${rrNota(d, 'ed')}</div>`;
}

function rrNota(c, p) {
  const n = c.nota || {}, al = c.estado === 'alerta' || c.aclarado;
  return `<h3>Nota</h3><div class="rr-nota"><textarea id="${p}Nota" rows="2" maxlength="1000" placeholder="Si conoce el motivo, escríbalo aquí: queda en el informe y en el Excel">${esc(n.texto || '')}</textarea>
      <div>${al ? `<label class="tog"><input type="checkbox" id="${p}Aclara" ${!n.texto || n.aclara ? 'checked' : ''}> Con esto queda aclarado (pasa a ✓)</label>` : ''}<button id="${p}Guardar">Guardar nota</button>
      ${n.texto ? `<span class="hint">${n.quien ? esc(n.quien) + ' · ' : ''}${fechaCorta(n.fecha)}</span>` : ''}</div></div>`;
}

async function rrGuardarNota(id, p) {
  const ac = $(`#${p}Aclara`);
  try {
    await api('/api/rondas/nota', { method: 'POST', body: JSON.stringify({ a: RR.a, b: RR.b, id, texto: $(`#${p}Nota`).value, aclara: !!(ac && ac.checked) }) });
    toast('Nota guardada');
    await rrCargarInforme(); rrPintar();
  } catch (e) { toast(e.message, true); }
}

function rrEnlazarEd() {
  const z = $('#rrEd');
  if (!z) return;
  const pinta = () => { z.outerHTML = rrEdiciones(RR.inf); rrEnlazarEd(); };
  z.querySelectorAll('[data-rredfil]').forEach(b => b.onclick = () => { RR.edFil = b.dataset.rredfil; pinta(); });
  z.querySelectorAll('[data-rredmas]').forEach(b => b.onclick = () => { RR.edTodo[b.dataset.rredmas] = true; pinta(); });
  z.querySelectorAll('[data-rredg]').forEach(b => b.onclick = () => { RR.edAb = RR.edAb === b.dataset.rredg ? null : b.dataset.rredg; pinta(); });
  z.querySelectorAll('[data-rrir]').forEach(b => b.onclick = () => rrAbrir(b.dataset.rrir, true));
  const m = $('#rrEdMdc'); if (m) m.onchange = () => { RR.edMdc = m.value; pinta(); };
  z.querySelectorAll('.rr-e').forEach(f => {
    const abrir = () => { RR.edAb = RR.edAb === f.dataset.rred ? null : f.dataset.rred; pinta(); };
    f.onclick = abrir;
    f.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); abrir(); } };
  });
  const g = $('#edGuardar'); if (g) g.onclick = () => rrGuardarNota(RR.edAb, 'ed');
}

function rrPrecios(r) {
  const par = (a, b, f) => Math.abs((a || 0) - (b || 0)) < 0.005 ? f(b) : `<span class="rr-antes">${f(a)}</span> ${f(b)}`;
  let h = `<details class="card rr-det"><summary>Precio y personas por MdC <span class="sub">precio a 5 años y porcentajes; en gris, el valor de ${esc(r.rondas[0])}</span></summary><div class="scroll"><table class="t">
    <tr><th>MdC</th><th>${esc(r.rondas[0])}</th><th>${esc(r.rondas[1])}</th><th>Cambio</th><th style="text-align:left">Por qué se mueve</th><th>Margen</th>${[1, 2, 3, 4, 5].map(i => `<th>FTE año ${i}</th>`).join('')}<th>Por revisar</th></tr>`;
  for (const m of r.mdcs) h += `<tr><td><b>${esc(m.name)}</b></td><td>${rrMonto(m.precio_a)}</td><td><b>${rrMonto(m.precio_b)}</b></td><td>${rrVar(m.d)}</td>
      <td class="rr-txt">${esc(m.porque || 'Casi no cambia')}</td><td>${par(m.margen_a, m.margen_b, v => v == null ? '—' : PCT.format(v))}</td>
      ${m.fte_b.map((v, i) => `<td>${par(m.fte_a[i], v, x => NF2.format(x))}</td>`).join('')}<td>${m.alertas ? `<span class="rr-no">▲ ${m.alertas}</span>` : rrMarca('ok')}</td></tr>`;
  h += `</table></div><details class="rr-mas"><summary>Detalle por línea de servicio</summary><div class="scroll"><table class="t"><tr><th>Línea</th>${r.mdcs.map(m => `<th>${esc(AL(m.code))}</th>`).join('')}</tr>`;
  const lineas = [...new Set(r.mdcs.flatMap(m => m.lineas.map(f => f.linea)))];
  for (const l of lineas) h += `<tr><td class="lab">${esc(l)}</td>${r.mdcs.map(m => {
    const f = m.lineas.find(x => x.linea === l); if (!f) return '<td class="na">—</td>';
    const por = f.partes ? Object.entries(f.partes).filter(([, v]) => Math.abs(v) >= 1000).map(([k, v]) => `${k} ${v > 0 ? '+' : '−'}${rrMonto(Math.abs(v))}`).join('\n') : '';
    return `<td title="${esc(`${rrMonto(f.a)} → ${rrMonto(f.b)}\n${por}`)}" class="${f.estado === 'alerta' ? 'rr-mal' : ''}">${rrVar(f.d)}</td>`;
  }).join('')}</tr>`;
  return h + '</table></div><p class="hint">Pase el cursor sobre un porcentaje para ver los montos y qué parte viene de FTE, tasas, costos o margen.</p></details></details>';
}

function rrVisibles(r) {
  return r.cambios.filter(c => (RR.filtro === 'todos' || (RR.filtro === 'alerta') === (c.estado === 'alerta')) && (!RR.hoja || c.hoja === RR.hoja) && (!RR.mdc || c.por_mdc[RR.mdc]));
}

function rrTabla(r) {
  const b = (k, t) => `<button class="mini ${RR.filtro === k ? 'sel' : ''}" data-rrfil="${k}" aria-pressed="${RR.filtro === k}">${t}</button>`;
  const hojas = [...new Set(r.cambios.map(c => c.hoja))];
  return `<div class="card" id="rrTabla"><h2>Tabla de cambios <span class="sub">✓ se entiende · ▲ por revisar · haga clic en una fila para ver el porqué y las celdas</span></h2>
    <div class="rr-fil">${b('todos', `Todos ${r.cambios.length}`)}${b('alerta', `▲ Por revisar ${r.n_alerta}`)}${b('ok', `✓ Se entienden ${r.n_ok}`)}
      <select id="rrHoja" aria-label="Hoja"><option value="">Todas las hojas</option>${hojas.map(h => `<option ${h === RR.hoja ? 'selected' : ''}>${esc(h)}</option>`).join('')}</select>
      <select id="rrMdc" aria-label="MdC"><option value="">Todos los MdC</option>${r.mdcs.map(m => `<option value="${m.code}" ${m.code === RR.mdc ? 'selected' : ''}>${esc(m.name)}</option>`).join('')}</select></div>
    <div id="rrFilas">${rrFilas(r)}</div></div>`;
}

function rrFilas(r) {
  const cs = rrVisibles(r);
  if (!cs.length) return '<p class="hint">Ningún cambio con estos filtros.</p>';
  let h = `<div class="scroll rr-scroll"><table class="t rr-t"><tr><th></th><th style="text-align:left">Hoja y parte</th>${r.mdcs.map(m => `<th class="rr-c">${esc(AL(m.code))}</th>`).join('')}<th style="text-align:left">En una frase</th></tr>`;
  for (const c of cs) {
    const al = c.alertas[0], fr = c.estado === 'alerta' && al ? al.texto : c.aclarado ? 'Aclarado: ' + c.nota.texto : (c.razones[0] || {}).texto || c.que;
    const on = RR.abierto === c.id;
    h += `<tr class="rr-f ${on ? 'on' : ''}" data-rrid="${esc(c.id)}" tabindex="0" aria-expanded="${on}"><td class="rr-c">${rrMarca(c.estado)}</td><td class="lab"><b>${esc(c.hoja)}</b><small>${esc(c.zona)}</small></td>
      ${r.mdcs.map(m => `<td class="rr-c">${rrMarca(c.aclarado && c.por_mdc[m.code] ? 'ok' : c.por_mdc[m.code])}</td>`).join('')}<td class="rr-txt rr-frase">${esc(fr)}${c.estado === 'alerta' && c.alertas.length > 1 ? ` <span class="hint">y ${c.alertas.length - 1} más</span>` : ''}</td></tr>`;
    if (on) h += `<tr class="rr-d"><td colspan="${r.mdcs.length + 3}">${rrDetalle(r, c)}</td></tr>`;
  }
  return h + '</table></div>';
}

function rrDetalle(r, c) {
  const al = c.alertas.length ? `<div><h3>Qué revisar</h3><ul class="rr-fr">${c.alertas.map(x => `<li>${rrMarca('alerta')}<div>${rrTags(x.mdc)} ${x.nivel === 'alta' ? '<span class="badge rojo">probable error</span>' : ''}<p>${esc(x.texto)}</p></div></li>`).join('')}</ul></div>` : '';
  const ok = c.razones.length ? `<div><h3>Por qué cambió</h3><ul class="rr-fr">${c.razones.map(x => `<li>${rrMarca('ok')}<div>${rrTags(x.mdc && x.mdc.length < r.mdcs.length ? x.mdc : [])} ${x.origen === 'equipo' ? '<span class="badge azul">lo escribió el equipo</span>' : ''}<p>${esc(x.texto)}</p></div></li>`).join('')}</ul></div>` : '';
  const cs = r.mdcs.filter(m => c.por_mdc[m.code] || c.celdas[m.code]);
  return `<div class="rr-caja"><p class="hint">${esc(c.que)}</p><div class="rr-dos">${al}${ok}</div>
    ${cs.length ? `<h3>Celdas</h3><div class="rr-fil">${cs.map(m => `<button class="mini" data-rrcel="${m.code}">${esc(AL(m.code))}${c.celdas[m.code] ? ' · ' + NF0.format(c.celdas[m.code]) : ''}</button>`).join('')}</div><div id="rrCeldas"></div>` : ''}
    ${rrNota(c, 'rr')}</div>`;
}

function rrTarifas(r) {
  const codes = r.mdcs.filter(m => (r.fees[m.code] || []).length);
  if (!codes.length) return '';
  const filas = new Map();
  for (const m of codes) for (const f of r.fees[m.code]) { const k = f.rfp + '|' + f.perfil; if (!filas.has(k)) filas.set(k, { f, d: {} }); filas.get(k).d[m.code] = f; }
  return `<details class="card rr-det"><summary>Tarifa del año 1 por servicio <span class="sub">cuánto cambia en cada MdC</span></summary><div class="scroll"><table class="t"><tr><th>RFP</th><th style="text-align:left">Perfil o servicio</th>${codes.map(m => `<th>${esc(AL(m.code))}</th>`).join('')}</tr>
    ${[...filas.values()].map(x => `<tr><td>${esc(x.f.rfp)}</td><td class="lab">${esc(x.f.perfil || x.f.servicio)}</td>${codes.map(m => { const f = x.d[m.code]; return f ? `<td class="${f.estado === 'alerta' ? 'rr-mal' : ''}" title="${esc(fmt(f.a) + ' → ' + fmt(f.b))}">${rrVar(f.d)}</td>` : '<td class="na">—</td>'; }).join('')}</tr>`).join('')}</table></div></details>`;
}

async function rrVerCeldas(c, code) {
  const box = $('#rrCeldas');
  document.querySelectorAll('[data-rrcel]').forEach(b => b.classList.toggle('sel', b.dataset.rrcel === code));
  box.innerHTML = '<p class="hint">Cargando…</p>';
  let d;
  try { d = await api(`/api/rondas/celdas?a=${RR.a}&b=${RR.b}&id=${encodeURIComponent(c.id)}&mdc=${code}`); } catch (e) { box.innerHTML = `<p class="warn">${esc(e.message)}</p>`; return; }
  if (!d.filas.length) { box.innerHTML = '<p class="hint">No hay celdas para mostrar en este MdC.</p>'; return; }
  const cel = (con, v) => { const f = typeof con === 'string' && con.startsWith('='); return `${v == null || v === '' ? '<span class="rr-nada">vacío</span>' : esc(fmt(v))}${f ? `<small>${esc(con.length > 90 ? con.slice(0, 90) + '…' : con)}</small>` : ''}`; };
  const tope = 300;
  box.innerHTML = `<div class="scroll rr-cel"><table class="t"><tr><th>Celda</th><th style="text-align:left">Concepto</th><th>${esc(RR.inf.rondas[0])}</th><th>${esc(RR.inf.rondas[1])}</th></tr>${d.filas.slice(0, tope).map(f =>
    `<tr class="${f[6] ? 'rr-malf' : ''}"><td>${f[6] ? rrMarca('alerta') + ' ' : ''}${esc(f[0])}</td><td class="lab">${esc(f[1])}</td><td class="rr-v">${cel(f[2], f[3])}</td><td class="rr-v">${cel(f[4], f[5])}</td></tr>`).join('')}</table></div>
    ${d.n > tope ? `<p class="hint">Se muestran ${NF0.format(Math.min(tope, d.filas.length))} de ${NF0.format(d.n)} celdas; primero las marcadas con ▲.</p>` : ''}`;
}

/* ---------- acciones ---------- */
function rrRefrescarTabla() {
  const r = RR.inf, t = $('#rrTabla');
  if (!r || !t) return;
  t.outerHTML = rrTabla(r);
  rrEnlazarTabla();
}

function rrAbrir(id, llevar) {
  RR.abierto = RR.abierto === id && !llevar ? null : id;
  if (llevar) { RR.filtro = 'todos'; RR.hoja = ''; RR.mdc = ''; }
  rrRefrescarTabla();
  const f = [...document.querySelectorAll('.rr-f')].find(x => x.dataset.rrid === id);
  if (f && llevar) f.scrollIntoView({ block: 'start', behavior: 'smooth' });
}

function rrEnlazarTabla() {
  const r = RR.inf;
  document.querySelectorAll('[data-rrfil]').forEach(b => b.onclick = () => { RR.filtro = b.dataset.rrfil; rrRefrescarTabla(); });
  const h = $('#rrHoja'), m = $('#rrMdc');
  if (h) h.onchange = () => { RR.hoja = h.value; rrRefrescarTabla(); };
  if (m) m.onchange = () => { RR.mdc = m.value; rrRefrescarTabla(); };
  document.querySelectorAll('.rr-f').forEach(f => {
    f.onclick = () => rrAbrir(f.dataset.rrid);
    f.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); rrAbrir(f.dataset.rrid); } };
  });
  const c = r && r.cambios.find(x => x.id === RR.abierto);
  if (!c) return;
  document.querySelectorAll('[data-rrcel]').forEach(b => b.onclick = () => rrVerCeldas(c, b.dataset.rrcel));
  const g = $('#rrGuardar');
  if (g) g.onclick = () => rrGuardarNota(c.id, 'rr');
}

function rrEnlazar() {
  const box = $('#rondasView');
  box.querySelectorAll('[data-rrsel]').forEach(s => s.onchange = () => rrElegir(s.dataset.rrsel, s.value || null));
  box.querySelectorAll('[data-rrzip]').forEach(b => b.onclick = () => rrPedir(b.dataset.rrzip, false));
  box.querySelectorAll('[data-rrcar]').forEach(b => b.onclick = () => rrPedir(b.dataset.rrcar, true));
  box.querySelectorAll('[data-rrproy]').forEach(b => b.onclick = async () => {
    b.disabled = true; toast('Copiando los MdC del proyecto…');
    try { const r = await api('/api/rondas/proyecto', { method: 'POST', body: '{}' }); await rrSubida(b.dataset.rrproy, r); }
    catch (e) { toast(e.message, true); b.disabled = false; }
  });
  box.querySelectorAll('[data-rrnum],[data-rrnom]').forEach(i => i.onchange = () => rrEditar(i.dataset.rrnum || i.dataset.rrnom, i.dataset.rrnum ? { numero: i.value } : { nombre: i.value }));
  box.querySelectorAll('[data-rrcode]').forEach(s => s.onchange = () => rrEditar(s.dataset.rrcode, { archivos: [{ archivo: s.dataset.f, code: s.value }] }));
  box.querySelectorAll('[data-rruso]').forEach(s => s.onchange = () => rrEditar(s.dataset.rruso, { archivos: [{ archivo: s.dataset.f, uso: s.value }] }));
  box.querySelectorAll('[data-rrdel]').forEach(b => b.onclick = async () => {
    const r = rrRonda(b.dataset.rrdel);
    if (!confirm(`¿Eliminar «${r.titulo}» de las rondas guardadas?\nSe borra la copia que guardó la app y sus informes; su .zip y los MdC del proyecto no se tocan.`)) return;
    try { await api('/api/rondas/eliminar/' + r.id, { method: 'POST', body: '{}' }); toast('Ronda eliminada'); } catch (e) { toast(e.message, true); }
    renderRondas();
  });
  box.querySelectorAll('.rr-lado').forEach(l => {
    l.ondragover = e => { e.preventDefault(); l.classList.add('on'); };
    l.ondragleave = e => { if (!l.contains(e.relatedTarget)) l.classList.remove('on'); };
    l.ondrop = e => { e.preventDefault(); l.classList.remove('on'); rrSubir(l.dataset.lado, [...e.dataTransfer.files]); };
  });
  const c = $('#rrComparar'), v = $('#rrInvertir');
  if (c) c.onclick = async () => {
    try { await api('/api/rondas/comparar', { method: 'POST', body: JSON.stringify({ a: RR.a, b: RR.b }) }); c.disabled = true; rrSeguir(); }
    catch (e) { toast(e.message, true); }
  };
  if (v) v.onclick = async () => { [RR.a, RR.b] = [RR.b, RR.a]; rrGuardarEleccion(); RR.abierto = RR.edAb = null; await rrCargarInforme(); rrPintar(); };
  box.querySelectorAll('[data-rrir]').forEach(b => b.onclick = () => rrAbrir(b.dataset.rrir, true));
  rrEnlazarEd();
  rrEnlazarTabla();
}

async function rrElegir(k, id) { RR[k] = id; RR.abierto = RR.edAb = null; rrGuardarEleccion(); await rrCargarInforme(); rrPintar(); }

async function rrEditar(id, b) {
  try { await api('/api/rondas/editar/' + id, { method: 'POST', body: JSON.stringify(b) }); }
  catch (e) { toast(e.message, true); }
  const ab = [...document.querySelectorAll('.rr-arch')].map(d => d.open);
  await renderRondas();
  document.querySelectorAll('.rr-arch').forEach((d, i) => { d.open = ab[i]; });
}

function rrPedir(k, carpeta) {
  const i = document.createElement('input');
  i.type = 'file';
  if (carpeta) i.webkitdirectory = true; else i.accept = '.zip';
  i.onchange = () => rrSubir(k, [...i.files]);
  i.click();
}

async function rrSubir(k, files) {
  const zips = files.filter(f => /\.zip$/i.test(f.name));
  const fs = zips.length ? zips.slice(0, 1) : files.filter(f => /\.(xlsx|xlsm)$/i.test(f.name) && !f.name.startsWith('~$'));
  if (!fs.length) return toast('Suba un .zip o una carpeta con los MdC (.xlsx)', true);
  const fd = new FormData();
  fs.forEach(f => fd.append('files', f, f.name));
  fd.append('rutas', JSON.stringify(fs.map(f => f.webkitRelativePath || f.name)));
  toast('Subiendo y reconociendo los MdC…');
  document.querySelectorAll('.rr-subir button').forEach(b => { b.disabled = true; });
  try {
    const r = await fetch('/api/rondas/subir', { method: 'POST', body: fd });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(j.detail || r.statusText);
    await rrSubida(k, j);
  } catch (e) { toast(e.message, true); document.querySelectorAll('.rr-subir button').forEach(b => { b.disabled = false; }); }
}

/* Propone el número si viene en el nombre («Ronda 3…»); el usuario lo confirma o lo corrige. */
async function rrSubida(k, r) {
  const m = /ronda[\s_-]*(\d{1,2})/i.exec([r.origen, ...r.archivos.map(f => f.ruta)].join(' | '));
  if (m && !r.numero) await api('/api/rondas/editar/' + r.id, { method: 'POST', body: JSON.stringify({ numero: m[1] }) }).catch(() => { });
  RR[k] = r.id; RR.abierto = RR.edAb = null; rrGuardarEleccion();
  await renderRondas();
  toast(m ? `Parece la Ronda ${m[1]}: corrija el número si no es` : 'Lista. Escriba el número de la ronda');
  const i = document.querySelector(`[data-rrnum="${r.id}"]`); if (i) { i.focus(); i.select(); }
}

function rrSeguir() {
  clearTimeout(RR.reloj);
  const paso = async () => {
    let t;
    try { t = await api('/api/rondas/tarea'); } catch (e) { RR.reloj = setTimeout(paso, 2000); return; }
    const z = $('#rrTarea');
    if (t.corriendo) {
      if (z) z.innerHTML = `<div class="card rr-bar"><div role="progressbar" aria-valuenow="${t.pct}" aria-valuemin="0" aria-valuemax="100"><i style="width:${t.pct}%"></i></div><span>${esc(t.msg)}</span></div>`;
      RR.reloj = setTimeout(paso, 700);
      return;
    }
    if (t.error) { toast(t.error, true); if (z) z.innerHTML = `<p class="warn">${esc(t.error)}</p>`; const c = $('#rrComparar'); if (c) c.disabled = false; return; }
    if (S.view === 'rondas') { RR.abierto = RR.edAb = null; await renderRondas(); toast('Comparación lista'); } else toast('La comparativa de rondas está lista');
  };
  paso();
}
