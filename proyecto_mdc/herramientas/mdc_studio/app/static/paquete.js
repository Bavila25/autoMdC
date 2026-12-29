/* MdC Studio · Cambios automáticos («paquetes»). Componente aparte: app/paquete.py + esta vista.
 * Una receta dice QUÉ cambiar (propagar desde el Indep, palancas, margen fijo o por precio objetivo); la app la aplica
 * sola: registra, recalcula solo lo necesario, calcula el margen exacto, actualiza el Anexo, confirma y deja el reporte.
 */
'use strict';
const PQ = { cat: null, r: null, prev: null, prevErr: null, tPrev: null, poll: null, res: null, idReceta: null, desc: null };
const PQ_ICONO = { espera: '·', corriendo: '⟳', listo: '✓', omitido: '–', error: '✗' };
const pqPct = v => v == null || isNaN(v) ? '—' : PCT.format(v);
const pqVar = v => v == null || isNaN(v) ? '—' : (v > 0 ? '+' : '') + PCT.format(v);
const pqMoney = v => v == null || isNaN(v) ? '—' : NF0.format(v);
const pqMargen = m => !m ? '—' : m.unico ? PCT.format(m.min) : `${PCT.format(m.min)}–${PCT.format(m.max)}`;
function pqNum(s) {                                   // «1.234,5», «23 %», «S/ 2.500» → número (o null)
  if (s == null) return null;
  let t = String(s).replace(/[%\sS\/]/g, '');
  if (!t) return null;
  if (t.includes(',')) t = t.replace(/\./g, '').replace(',', '.');
  const v = Number(t);
  return isFinite(v) ? v : null;
}
const pqNumTxt = (v, pct) => v == null ? '' : String(+(pct ? v * 100 : v).toFixed(pct ? 4 : 6)).replace('.', ',');
const pqCodes = () => PQ.cat.mdcs.map(m => m.code);

function pqRecetaVacia() {
  const codes = pqCodes();
  const ind = PQ.cat.mdcs.find(m => m.code === 'IND');
  return {
    nombre: '', propagar: { activo: false, destinos: codes.filter(c => c !== 'IND') }, palancas: [],
    margen: { modo: 'mantener', codes: [...codes], valor: ind && ind.margen ? ind.margen.min : 0.23, por_ls: {}, porLsOn: false,
              tipo: 'variacion', variacion: 0, precios: {}, redondear: false },
    anexo: true, confirmar: true,
  };
}
/* Plantillas para empezar (se ajustan antes de ejecutar) */
const PQ_PLANTILLAS = [
  { t: 'Subir sueldos y mantener el precio', d: 'Sueldos +5 % en todas las LS; el margen baja lo justo para que cada MdC quede con el mismo precio.',
    f: r => { r.nombre = 'Sueldos +5 %, mismo precio'; r.palancas = [{ id: 'sueldos', pct: 5, ls: [], codes: pqCodes() }]; Object.assign(r.margen, { modo: 'objetivo', tipo: 'variacion', variacion: 0 }); } },
  { t: 'Bajar el precio un %', d: 'Solo margen: cada MdC baja su precio total 3 % (exacto, sin esperar recálculos).',
    f: r => { r.nombre = 'Precio −3 %'; Object.assign(r.margen, { modo: 'objetivo', tipo: 'variacion', variacion: -0.03 }); } },
  { t: 'Un mismo margen en todos', d: 'Fija el margen (23 %) en los 6 MdC con la convención D6 → C9 → C10:C18.',
    f: r => { r.nombre = 'Margen 23 % en todos'; Object.assign(r.margen, { modo: 'fijar', valor: 0.23, por_ls: {}, porLsOn: false }); } },
  { t: 'Igualar el supuesto de horas', d: 'Horas para la tasa y horas/año del MdC a 1.975,24 en todos (el Indep usa otro supuesto).',
    f: r => { r.nombre = 'Horas 1.975,24 en todos'; r.palancas = ['horas_tasa', 'horas_mdc'].filter(pqPalancaExiste).map(id => ({ id, valor: 1975.24, codes: pqCodes() })); } },
  { t: 'Llevar lo editado en el Indep a los demás', d: 'Copia a los otros 5 MdC lo editado en el Indep, solo donde estaban iguales; los valores propios de cada escenario no se tocan.',
    f: r => { r.nombre = 'Propagar Indep'; r.propagar.activo = true; } },
];
const pqPalancaExiste = id => PQ.cat.palancas.some(p => p.id === id);
const pqPal = id => PQ.cat.palancas.find(p => p.id === id);

async function renderPaquete(reload = true) {
  const box = $('#paqueteView');
  if (reload || !PQ.cat) {
    if (!PQ.cat) box.innerHTML = '<div class="empty" style="padding:20px">Cargando…</div>';
    try { PQ.cat = await api('/api/paquete'); }
    catch (e) { box.innerHTML = `<div class="pview"><div class="card"><h2>Cambios automáticos</h2><p class="warn">${esc(e.message)}</p></div></div>`; return; }
    if (!PQ.r) PQ.r = pqRecetaVacia();
    const est = PQ.cat.estado;
    if (est && est.resultado && !PQ.res) PQ.res = est.resultado;
  }
  box.innerHTML = `<div class="pq">
    <div class="pq-izq">
      <div class="pq-titulo"><h1>⚡ Cambios automáticos</h1>
        <span class="hint">Arme la receta; la app la aplica en los MdC y el Anexo, recalcula solo lo necesario y deja el reporte.</span></div>
      <div class="card pq-recetas" id="pqRecetas"></div>
      <div class="card" id="pqPropagar"></div>
      <div class="card" id="pqPalancas"></div>
      <div class="card" id="pqMargen"></div>
      <div class="card" id="pqFinal"></div>
    </div>
    <div class="pq-der">
      <div class="card" id="pqHoy"></div>
      <div class="card pq-plan" id="pqPlan"></div>
      <div class="card" id="pqHist"></div>
    </div></div>`;
  pqPintarReceta();
  pqPintarHoy();
  pqPintarHist();
  if (PQ.cat.estado && PQ.cat.estado.running) { pqPintarCorrida(PQ.cat.estado); pqSeguir(); }
  else if (PQ.res && PQ.verRes) pqPintarResultado(PQ.res);
  else pqPrevisualizar(true);
}

/* ---------------------------------------------------------------- receta (columna izquierda) */
function pqChips(sel, attr, solo) {
  const set = new Set(sel);
  return `<span class="pq-chips">${PQ.cat.mdcs.filter(m => !solo || solo.includes(m.code)).map(m => `<button class="pq-chip${set.has(m.code) ? ' on' : ''}" ${attr} data-c="${m.code}" style="--c:${color(m.code)}" title="${esc(m.code)}">${esc(AL(m.code))}</button>`).join('')}</span>`;
}
function pqPintarReceta() {
  const r = PQ.r, cat = PQ.cat;
  const recetas = cat.recetas || [];
  $('#pqRecetas').innerHTML = `
    <div class="pq-fila">
      <label class="pq-nombre">Nombre <input id="pqNombre" placeholder="p. ej. Ajuste de cierre, sueldos 2027…" value="${esc(r.nombre)}"></label>
      <select id="pqCargar"><option value="">Recetas guardadas (${recetas.length})…</option>${recetas.map(x => `<option value="${esc(x.id)}" ${x.id === PQ.idReceta ? 'selected' : ''}>${esc(x.nombre)}</option>`).join('')}</select>
      <button class="mini" id="pqGuardar" title="Guardar esta receta en el proyecto para repetirla">💾 Guardar</button>
      ${PQ.idReceta ? '<button class="mini peligro" id="pqBorrar" title="Borrar la receta guardada">Borrar</button>' : ''}
      <button class="mini" id="pqNueva">Nueva</button>
    </div>
    <div class="pq-plantillas"><span class="hint">Empezar desde:</span>${PQ_PLANTILLAS.map((p, i) => `<button class="mini" data-plantilla="${i}" title="${esc(p.d)}">${esc(p.t)}</button>`).join('')}</div>`;

  const nEd = (cat.propagar || {}).IND || 0;
  $('#pqPropagar').innerHTML = `<h2><label class="tog"><input type="checkbox" id="pqPropOn" ${r.propagar.activo ? 'checked' : ''}> 1 · Propagar desde el Indep</label>
      <span class="sub">${nEd ? `el Indep tiene <b>${NF0.format(nEd)}</b> celdas editadas` : 'el Indep no tiene ediciones en el Registro'}</span></h2>
    <p class="hint">Copia lo editado en el Indep (maestro) a los MdC marcados, <b>solo donde la celda estaba igual al Indep</b>. Los valores propios de cada escenario no se tocan: salen como conflicto en la vista previa. No toca las hojas del Anexo dentro del MdC ni el Dimensionamiento corrido del Integral.</p>
    ${r.propagar.activo ? `<div class="pq-fila">A: ${pqChips(r.propagar.destinos, 'data-prop', pqCodes().filter(c => c !== 'IND'))}</div>` : ''}`;

  const disponibles = cat.palancas.filter(p => !r.palancas.some(x => x.id === p.id));
  $('#pqPalancas').innerHTML = `<h2>2 · Palancas <span class="sub">cambian costos: se recalcula solo lo necesario</span></h2>
    ${r.palancas.length ? `<div class="pq-pals">${r.palancas.map((x, k) => pqPalancaHtml(x, k)).join('')}</div>` : '<p class="hint">Sin palancas. Agregue una para cambiar sueldos, FTE, tasas, horas, IPC, tipo de cambio, IA…</p>'}
    ${disponibles.length ? `<div class="pq-fila"><select id="pqAgregar"><option value="">+ Agregar palanca…</option>${disponibles.map(p => `<option value="${esc(p.id)}">${esc(p.grupo)} · ${esc(p.label)}</option>`).join('')}</select></div>` : ''}`;

  const mg = r.margen;
  const modos = [['mantener', 'Mantener', 'No toca el margen'], ['fijar', 'Fijar', 'Un margen (global o por LS)'], ['objetivo', 'Precio objetivo', 'La app calcula el margen exacto']];
  let cuerpo = '';
  if (mg.modo === 'fijar') {
    cuerpo = `<div class="pq-fila"><label>Margen <input class="pq-in" id="pqMgValor" value="${pqNumTxt(mg.valor, true)}"> %</label>
      <label class="tog"><input type="checkbox" id="pqMgPorLs" ${mg.porLsOn ? 'checked' : ''}> distinto por línea de servicio</label></div>
      ${mg.porLsOn ? `<table class="lsm pq-ls">${cat.ls_nombres.map((n, i) => `<tr><td>LS${i + 1}</td><td class="hint">${esc(n)}</td><td><input data-mgls="${i + 1}" placeholder="${pqNumTxt(mg.valor, true)}" value="${mg.por_ls[i + 1] != null ? pqNumTxt(mg.por_ls[i + 1], true) : ''}"> %</td></tr>`).join('')}</table>` : ''}`;
  } else if (mg.modo === 'objetivo') {
    cuerpo = `<div class="pq-fila"><label class="tog"><input type="radio" name="pqObj" value="variacion" ${mg.tipo === 'variacion' ? 'checked' : ''}> Precio de hoy</label>
        <input class="pq-in" id="pqMgVar" value="${pqNumTxt(mg.variacion, true)}" ${mg.tipo !== 'variacion' ? 'disabled' : ''}> %
        <span class="hint">0 = mantener el precio de hoy; −3 = bajarlo 3 %</span></div>
      <div class="pq-fila"><label class="tog"><input type="radio" name="pqObj" value="precio" ${mg.tipo === 'precio' ? 'checked' : ''}> Precio total 5 años por MdC (PEN, LS que cotiza cada uno)</label></div>
      ${mg.tipo === 'precio' ? `<table class="t pq-precios"><tr><th>MdC</th><th>Precio de hoy</th><th>Objetivo</th></tr>${cat.mdcs.filter(m => mg.codes.includes(m.code)).map(m => `<tr><td>${esc(AL(m.code))}</td><td>${pqMoney(m.precio)}</td><td><input data-obj="${m.code}" placeholder="${pqMoney(m.precio)}" value="${mg.precios[m.code] != null ? NF2.format(mg.precios[m.code]) : ''}"></td></tr>`).join('')}</table>` : ''}
      <label class="tog"><input type="checkbox" id="pqMgRed" ${mg.redondear ? 'checked' : ''}> Redondear el margen a 0,01 % (el precio queda a pocos soles del objetivo)</label>
      <p class="hint">Exacto: precio = coste / (1 − margen − impuestos). Si hay palancas, el margen se calcula después de recalcular, sobre el coste nuevo. Si un MdC tiene márgenes propios por LS, se mueven todos lo mismo.</p>`;
  }
  $('#pqMargen').innerHTML = `<h2>3 · Margen</h2>
    <div class="pq-modos">${modos.map(([v, t, d]) => `<button class="pq-modo${mg.modo === v ? ' on' : ''}" data-modo="${v}"><b>${t}</b><small>${d}</small></button>`).join('')}</div>
    ${mg.modo !== 'mantener' ? `<div class="pq-fila">En: ${pqChips(mg.codes, 'data-mg')}</div>${cuerpo}` : ''}`;

  $('#pqFinal').innerHTML = `<h2>4 · Al terminar</h2>
    <label class="tog"><input type="checkbox" id="pqAnexo" ${r.anexo ? 'checked' : ''} ${cat.anexo ? '' : 'disabled'}> Actualizar el Anexo 7 (solo los bloques de los MdC tocados)${cat.anexo ? '' : ' · <span class="warn">el proyecto no tiene Anexo</span>'}</label>
    <label class="tog"><input type="checkbox" id="pqConfirmar" ${r.confirmar ? 'checked' : ''}> Confirmar con un recálculo final (recomendado: todo queda con valores reales y la descarga sale al instante)</label>
    <div class="pq-acciones"><button class="primary pq-go" id="pqEjecutar" disabled>▶ Ejecutar paquete</button><span class="hint" id="pqEta"></span></div>`;
  pqBindReceta();
}
function pqPalancaHtml(x, k) {
  const p = pqPal(x.id);
  if (!p) return '';
  let control = '';
  if (p.tipo === 'factor') {
    control = `<input class="pq-in" data-pk="${k}" data-campo="pct" value="${pqNumTxt(x.pct)}" placeholder="± %"> %`;
    if (p.por_ls) {
      const ls = new Set(x.ls || []);
      control += `<span class="lschips" title="Sin marcar = todas las LS">${PQ.cat.ls_nombres.map((n, i) => `<button class="mini${ls.has(i + 1) ? ' on' : ''}" data-pls="${k}" data-n="${i + 1}" title="${esc(n)}">LS${i + 1}</button>`).join('')}</span>`;
    }
  } else if (p.tipo === 'valores') {
    control = '<span class="ipcs">' + p.cells.map((c, j) => `<label title="${esc(p.sheet)}!${c}">A${j}<input data-pk="${k}" data-campo="valores" data-j="${j}" value="${x.valores && x.valores[j] != null ? pqNumTxt(x.valores[j], p.fmt === 'pct') : ''}" placeholder="·"></label>`).join('') + '</span>';
  } else if (p.tipo === 'opcion') {
    control = `<select data-pk="${k}" data-campo="valor"><option value="">elija…</option>${(p.opciones || []).map(o => `<option ${x.valor === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`;
  } else {
    control = `<input class="pq-in w" data-pk="${k}" data-campo="valor" value="${x.valor != null ? pqNumTxt(x.valor) : ''}" placeholder="nuevo valor">`;
  }
  return `<div class="pq-pal">
    <div class="pq-pal-cab"><b>${esc(p.label)}</b><button class="mini" data-quitar="${k}" title="Quitar">✕</button></div>
    <div class="hint">${esc(p.nota || '')}</div>
    <div class="hint pq-hoy">${pqValoresHoy(p)}</div>
    <div class="pq-fila">${control}</div>
    <div class="pq-fila">En: ${pqChips(x.codes, `data-palc="${k}"`, p.mdcs)}</div></div>`;
}
function pqValoresHoy(p) {
  if (p.tipo === 'factor') return 'Se aplica sobre el valor de cada celda (cada MdC conserva sus diferencias).';
  const f = v => v == null ? '—' : p.fmt === 'pct' && typeof v === 'number' ? PCT.format(v) : fmt(v);
  const txtDe = j => {
    const g = {};
    for (const code of p.mdcs) { const v = (p.valores[code] || [])[j]; (g[f(v)] = g[f(v)] || []).push(AL(code)); }
    const ks = Object.keys(g);
    return ks.length === 1 ? `todos ${esc(ks[0])}` : ks.map(v => `${esc(g[v].join(', '))} <b>${esc(v)}</b>`).join(' · ');
  };
  const n = (p.cells || []).length;
  if (n > 1 && new Set(p.cells.map((_, j) => txtDe(j))).size === 1) return `Hoy: A0–A${n - 1} ${txtDe(0)}`;
  const filas = (p.cells || []).map((c, j) => {
    const g = {};
    for (const code of p.mdcs) { const v = (p.valores[code] || [])[j]; (g[f(v)] = g[f(v)] || []).push(AL(code)); }
    const ks = Object.keys(g);
    const txt = ks.length === 1 ? `todos ${esc(ks[0])}` : ks.map(v => `${esc(g[v].join(', '))} <b>${esc(v)}</b>`).join(' · ');
    return (p.cells.length > 1 ? `A${j}: ` : 'Hoy: ') + txt;
  });
  return filas.join('<br>');
}
function pqBindReceta() {
  const r = PQ.r, re = () => { pqPintarReceta(); pqPrevisualizar(); };
  $('#pqNombre').oninput = e => { r.nombre = e.target.value; };
  $('#pqNombre').onchange = () => pqPrevisualizar();
  $('#pqNueva').onclick = () => { PQ.r = pqRecetaVacia(); PQ.idReceta = null; PQ.verRes = false; re(); };
  $('#pqCargar').onchange = e => {
    const x = (PQ.cat.recetas || []).find(y => y.id === e.target.value);
    if (!x) return;
    PQ.r = Object.assign(pqRecetaVacia(), JSON.parse(JSON.stringify(x.receta)));
    PQ.r.margen = Object.assign(pqRecetaVacia().margen, PQ.r.margen || {});
    PQ.r.margen.porLsOn = Object.keys(PQ.r.margen.por_ls || {}).length > 0;
    PQ.idReceta = x.id; PQ.verRes = false; re();
  };
  $('#pqGuardar').onclick = async () => {
    if (!r.nombre.trim()) { const n = prompt('Nombre de la receta:'); if (!n) return; r.nombre = n; }
    try {
      const out = await api('/api/paquete/receta', { method: 'POST', body: JSON.stringify({ receta: pqRecetaParaEnviar(), id: PQ.idReceta }) });
      PQ.idReceta = out.id; PQ.cat.recetas = out.recetas; toast('Receta guardada en el proyecto'); pqPintarReceta();
    } catch (e) { toast(e.message, true); }
  };
  if ($('#pqBorrar')) $('#pqBorrar').onclick = async () => {
    if (!confirm('¿Borrar la receta guardada?')) return;
    const out = await api('/api/paquete/receta/borrar', { method: 'POST', body: JSON.stringify({ id: PQ.idReceta }) });
    PQ.cat.recetas = out.recetas; PQ.idReceta = null; pqPintarReceta();
  };
  document.querySelectorAll('[data-plantilla]').forEach(b => b.onclick = () => {
    PQ.r = pqRecetaVacia(); PQ.idReceta = null; PQ.verRes = false;
    PQ_PLANTILLAS[+b.dataset.plantilla].f(PQ.r); re();
  });
  $('#pqPropOn').onchange = e => { r.propagar.activo = e.target.checked; re(); };
  const toggle = (arr, c) => { const i = arr.indexOf(c); if (i >= 0) arr.splice(i, 1); else arr.push(c); };
  document.querySelectorAll('[data-prop]').forEach(b => b.onclick = () => { toggle(r.propagar.destinos, b.dataset.c); re(); });
  if ($('#pqAgregar')) $('#pqAgregar').onchange = e => {
    const p = pqPal(e.target.value); if (!p) return;
    r.palancas.push({ id: p.id, codes: [...p.mdcs], ...(p.tipo === 'factor' ? { pct: null, ls: [] } : p.tipo === 'valores' ? { valores: p.cells.map(() => null) } : { valor: null }) });
    re();
  };
  document.querySelectorAll('[data-quitar]').forEach(b => b.onclick = () => { r.palancas.splice(+b.dataset.quitar, 1); re(); });
  document.querySelectorAll('[data-palc]').forEach(b => b.onclick = () => { toggle(r.palancas[+b.dataset.palc].codes, b.dataset.c); re(); });
  document.querySelectorAll('[data-pls]').forEach(b => b.onclick = () => {
    const x = r.palancas[+b.dataset.pls]; x.ls = x.ls || []; toggle(x.ls, +b.dataset.n); re();
  });
  document.querySelectorAll('[data-pk]').forEach(inp => {
    const ev = inp.tagName === 'SELECT' ? 'onchange' : 'oninput';
    inp[ev] = () => {
      const x = r.palancas[+inp.dataset.pk], p = pqPal(x.id), campo = inp.dataset.campo;
      if (campo === 'pct') x.pct = pqNum(inp.value);
      else if (campo === 'valores') { const v = pqNum(inp.value); x.valores[+inp.dataset.j] = v == null ? null : (p.fmt === 'pct' ? v / 100 : v); }
      else if (p.tipo === 'opcion') x.valor = inp.value || null;
      else x.valor = pqNum(inp.value);
      pqPrevisualizar();
    };
  });
  const mg = r.margen;
  document.querySelectorAll('[data-modo]').forEach(b => b.onclick = () => { mg.modo = b.dataset.modo; PQ.verRes = false; re(); });
  document.querySelectorAll('[data-mg]').forEach(b => b.onclick = () => { toggle(mg.codes, b.dataset.c); re(); });
  if ($('#pqMgValor')) $('#pqMgValor').oninput = e => { const v = pqNum(e.target.value); mg.valor = v == null ? null : v / 100; pqPrevisualizar(); };
  if ($('#pqMgPorLs')) $('#pqMgPorLs').onchange = e => { mg.porLsOn = e.target.checked; if (!mg.porLsOn) mg.por_ls = {}; re(); };
  document.querySelectorAll('[data-mgls]').forEach(inp => inp.oninput = () => {
    const v = pqNum(inp.value); if (v == null) delete mg.por_ls[inp.dataset.mgls]; else mg.por_ls[inp.dataset.mgls] = v / 100; pqPrevisualizar();
  });
  document.querySelectorAll('input[name=pqObj]').forEach(x => x.onchange = () => { mg.tipo = x.value; re(); });
  if ($('#pqMgVar')) $('#pqMgVar').oninput = e => { const v = pqNum(e.target.value); mg.variacion = v == null ? 0 : v / 100; pqPrevisualizar(); };
  document.querySelectorAll('[data-obj]').forEach(inp => inp.oninput = () => {
    const v = pqNum(inp.value); if (v == null) delete mg.precios[inp.dataset.obj]; else mg.precios[inp.dataset.obj] = v; pqPrevisualizar();
  });
  if ($('#pqMgRed')) $('#pqMgRed').onchange = e => { mg.redondear = e.target.checked; pqPrevisualizar(); };
  $('#pqAnexo').onchange = e => { r.anexo = e.target.checked; pqPrevisualizar(); };
  $('#pqConfirmar').onchange = e => { r.confirmar = e.target.checked; pqPrevisualizar(); };
  $('#pqEjecutar').onclick = pqEjecutar;
  pqBotonEjecutar();
}
function pqRecetaParaEnviar() {
  const r = JSON.parse(JSON.stringify(PQ.r));
  if (r.margen.modo !== 'fijar' || !r.margen.porLsOn) r.margen.por_ls = {};
  delete r.margen.porLsOn;
  r.palancas = r.palancas.map(x => {
    const p = pqPal(x.id), o = { id: x.id, codes: x.codes };
    if (p.tipo === 'factor') { o.pct = x.pct; o.ls = x.ls || []; }
    else if (p.tipo === 'valores') o.valores = x.valores;
    else o.valor = x.valor;
    return o;
  });
  return r;
}

/* ---------------------------------------------------------------- situación de hoy */
function pqPintarHoy() {
  const c = PQ.cat;
  const pend = new Set(c.pendientes || []);
  $('#pqHoy').innerHTML = `<h2>Situación de hoy <span class="sub">precio total 5 años de las LS que cotiza cada MdC · motor: ${esc(c.recalculador || 'sin Excel ni LibreOffice')}</span></h2>
    <table class="t"><tr><th>MdC</th><th>LS</th><th>Margen</th><th>Precio 5 años (PEN)</th><th>Horas tasa / año</th></tr>
    ${c.mdcs.map(m => `<tr><td><span class="sw" style="background:${color(m.code)}"></span>${esc(AL(m.code))}${pend.has(m.code) ? ' <span class="hint" title="Tiene ediciones sin recalcular">⟳</span>' : ''}</td>
      <td class="hint">${m.alcance.length === 10 ? '1–10' : esc(pqRangos(m.alcance))}</td><td>${pqMargen(m.margen)}</td><td>${pqMoney(m.precio)}</td>
      <td class="hint">${m.horas_tasa != null ? fmt(m.horas_tasa) : '—'} / ${m.horas_mdc != null ? fmt(m.horas_mdc) : '—'}</td></tr>`).join('')}
    <tr class="tot"><td>Total</td><td></td><td></td><td>${pqMoney(c.mdcs.reduce((a, m) => a + (m.precio || 0), 0))}</td><td></td></tr></table>`;
}
function pqRangos(al) {
  const out = []; let i = 0;
  while (i < al.length) { let j = i; while (j + 1 < al.length && al[j + 1] === al[j] + 1) j++; out.push(j > i ? `${al[i]}–${al[j]}` : `${al[i]}`); i = j + 1; }
  return out.join(', ');
}

/* ---------------------------------------------------------------- vista previa */
function pqPrevisualizar(ya) {
  clearTimeout(PQ.tPrev);
  if (!PQ.verRes && $('#pqPlan') && !$('#pqPlan').innerHTML.trim()) $('#pqPlan').innerHTML = '<h2>Vista previa</h2><p class="hint">Calculando…</p>';
  PQ.tPrev = setTimeout(async () => {
    const seq = (PQ.seq = (PQ.seq || 0) + 1);
    try { PQ.prev = await api('/api/paquete/previsualizar', { method: 'POST', body: JSON.stringify(pqRecetaParaEnviar()) }); PQ.prevErr = null; }
    catch (e) { PQ.prev = null; PQ.prevErr = e.message; }
    if (seq < (PQ.pintado || 0) || S.view !== 'paquete' || pqCorriendo()) return;   // una respuesta vieja no pisa una nueva
    PQ.pintado = seq;
    if (!PQ.verRes) pqPintarPlan();
    pqBotonEjecutar();
  }, ya ? 0 : 350);
}
const pqCorriendo = () => PQ.cat && PQ.cat.estado && PQ.cat.estado.running;
function pqBotonEjecutar() {
  const b = $('#pqEjecutar'); if (!b) return;
  const ok = PQ.prev && !PQ.prev.bloqueos.length && !pqCorriendo();
  b.disabled = !ok;
  $('#pqEta').textContent = ok ? `≈ ${durTxt(PQ.prev.eta)} · ${PQ.prev.tocados.length} MdC` : '';
}
function pqPintarPlan() {
  const box = $('#pqPlan'); if (!box) return;
  if (PQ.prevErr) { box.innerHTML = `<h2>Vista previa</h2><div class="tarea err">⚠ ${esc(PQ.prevErr)}</div>`; return; }
  const p = PQ.prev; if (!p) { box.innerHTML = '<h2>Vista previa</h2><p class="hint">Calculando…</p>'; return; }
  const titulos = { propagar: 'Propagar desde el Indep', palancas: 'Palancas', margen_fijo: 'Margen fijo', recalculo: 'Recalcular', margen_objetivo: 'Margen por precio objetivo', anexo: 'Actualizar el Anexo 7', confirmar: 'Confirmar con recálculo final' };
  const pasos = p.pasos.map((x, i) => `<li><span class="pq-n">${i + 1}</span><div><b>${esc(titulos[x.id] || x.id)}</b>${x.eta ? ` <span class="hint">≈ ${durTxt(x.eta)}</span>` : ''}<br><span class="hint">${esc(x.detalle)}</span></div></li>`).join('');
  const mg = p.margen.length ? `<table class="t"><caption>Margen y precio · ${!p.margen.some(m => m.estimado) ? 'exacto' : PQ.r.margen.modo === 'objetivo' ? 'el precio nuevo es el objetivo; el margen se calcula exacto sobre el coste ya recalculado' : '≈ estimado con el coste de hoy (las palancas lo mueven)'}</caption>
      <tr><th>MdC</th><th>Margen hoy</th><th>Margen nuevo</th><th>Precio hoy</th><th>Precio nuevo</th><th>Var.</th></tr>
      ${p.margen.map(m => { const tras = m.estimado && PQ.r.margen.modo === 'objetivo', pn = tras ? m.objetivo : m.precio_despues;
        return `<tr><td>${esc(m.alias)}</td><td>${pqMargen(m.margen_antes)}</td><td><b>${m.error ? `<span class="warn" title="${esc(m.error)}">✗ ${esc(m.error)}</span>` : tras ? '<span class="hint">se calcula tras recalcular</span>' : (m.estimado ? '≈ ' : '') + pqMargen(m.margen_despues)}</b></td><td>${pqMoney(m.precio_antes)}</td><td>${m.error ? '—' : (m.estimado && !tras ? '≈ ' : '') + pqMoney(pn)}</td><td>${m.error ? '' : pqVar(m.precio_antes ? pn / m.precio_antes - 1 : null)}</td></tr>`; }).join('')}</table>` : '';
  const prop = p.propagacion ? `<details class="pq-det"><summary>Propagación: ${Object.entries(p.propagacion.conteo).map(([c, n]) => `${AL(c)} ${n.propaga}`).join(' · ')} celdas${p.propagacion.n_conflictos ? ` · <b>${p.propagacion.n_conflictos} conflictos</b> (valores propios, no se tocan)` : ''}</summary>
      <table class="t"><tr><th>MdC</th><th>Se propaga</th><th>Ya igual</th><th>Conflicto</th><th title="La fila o la columna del destino no es la misma que la del Indep (p. ej. una tabla corrida; medido con los textos y fórmulas de los originales), o el Dimensionamiento del Integral no calza: no se tocan">Sin calce</th></tr>${Object.entries(p.propagacion.conteo).map(([c, n]) => `<tr><td>${esc(AL(c))}</td><td>${n.propaga}</td><td>${n.igual}</td><td>${n.conflicto}</td><td>${(n.corrida || 0) + (n.sin_calce || 0)}</td></tr>`).join('')}</table>
      ${(p.propagacion.sin_calce || []).length ? `<table class="t"><caption>Sin calce: no se escriben (${p.propagacion.n_sin_calce}${p.propagacion.n_sin_calce > 60 ? ', primeros 60' : ''})</caption><tr><th>MdC</th><th style="text-align:left">Celda</th><th style="text-align:left">Por qué</th></tr>${p.propagacion.sin_calce.slice(0, 60).map(([c, h, a, m]) => `<tr><td>${esc(AL(c))}</td><td class="lab">${esc(h)}!${esc(a)}</td><td class="lab" style="max-width:none">${esc(m)}</td></tr>`).join('')}</table>` : ''}
      ${p.propagacion.conflictos.length ? `<table class="t"><caption>Conflictos (primeros ${p.propagacion.conflictos.length})</caption><tr><th>MdC</th><th>Celda</th><th>Indep</th><th>Propio del escenario</th></tr>${p.propagacion.conflictos.slice(0, 60).map(([c, h, a, v, act]) => `<tr><td>${esc(AL(c))}</td><td class="lab">${esc(h)}!${esc(a)}</td><td>${esc(fmt(v))}</td><td>${esc(fmt(act))}</td></tr>`).join('')}</table>` : ''}</details>` : '';
  const pals = (p.palancas || []).length ? `<div class="hint pq-celdas">${p.palancas.map(x => `${esc(x.descripcion)}: ${Object.entries(x.por_mdc).map(([c, n]) => `${esc(AL(c))} ${n}`).join(', ') || 'sin cambios'}`).join('<br>')}</div>` : '';
  box.innerHTML = `<h2>Vista previa <span class="sub">no cambia nada hasta «Ejecutar»</span></h2>
    ${p.bloqueos.map(b => `<div class="tarea err">⛔ ${esc(b)}</div>`).join('')}
    ${p.pasos.length ? `<ol class="pq-pasos">${pasos}</ol>` : ''}
    ${pals}${mg}${prop}
    ${p.avisos.length ? `<div class="pq-avisos">${p.avisos.map(a => `<div>⚠ ${esc(a)}</div>`).join('')}</div>` : ''}
    ${p.pasos.length && !p.bloqueos.length ? `<p class="hint">Todo queda en el Registro como «Paquete «${esc(p.receta.nombre)}»» y se puede deshacer completo, Anexo incluido. Antes de escribir el Anexo queda una copia en Retirados.</p>` : ''}`;
}

/* ---------------------------------------------------------------- ejecutar y seguir */
async function pqEjecutar() {
  const p = PQ.prev; if (!p) return;
  const nom = p.receta.nombre;
  if (!confirm(`Ejecutar «${nom}» en ${ALS(p.tocados)}?\n\n${p.pasos.length} pasos · ≈ ${durTxt(p.eta)}. Puede seguir usando la app; se puede deshacer completo.`)) return;
  try {
    const est = await api('/api/paquete/ejecutar', { method: 'POST', body: JSON.stringify(pqRecetaParaEnviar()) });
    PQ.cat.estado = est; PQ.verRes = true; PQ.res = null;
    pqPintarCorrida(est); pqBotonEjecutar(); pqSeguir();
  } catch (e) { toast(e.message, true); }
}
function pqSeguir() {
  clearInterval(PQ.poll);
  PQ.poll = setInterval(async () => {
    let e; try { e = await api('/api/paquete/estado'); } catch (err) { return; }
    PQ.cat.estado = e;
    if (S.view === 'paquete') pqPintarCorrida(e);
    if (!e.running) {
      clearInterval(PQ.poll);
      PQ.res = e.resultado; PQ.verRes = true;
      toast(e.error ? `Paquete: ${e.error}` : `✓ Paquete «${e.resultado.nombre}» listo en ${durTxt(e.resultado.seg)}`, !!e.error);
      if (typeof loadEstado === 'function') loadEstado();
      if (S.view === 'paquete') await renderPaquete(true);
    }
  }, 1500);
}
function pqPasosHtml(pasos) {
  return `<ol class="pq-pasos run">${pasos.map(x => `<li class="st-${x.estado}"><span class="pq-n">${PQ_ICONO[x.estado] || '·'}</span><div><b>${esc(x.titulo)}</b>${x.seg != null ? ` <span class="hint">${durTxt(x.seg)}</span>` : ''}<br><span class="hint">${esc(x.detalle || '')}</span></div></li>`).join('')}</ol>`;
}
function pqPintarCorrida(e) {
  const box = $('#pqPlan'); if (!box) return;
  const rc = e.recalculo;
  const items = rc ? rc.items.map(it => `${AL(it.code)} ${{ espera: '·', calculando: '⟳', leyendo: '⇣', listo: '✓', error: '✗' }[it.estado] || ''}`).join(' · ') : '';
  box.innerHTML = `<h2>Ejecutando «${esc(e.nombre || '')}» <span class="sub">${e.transcurrido != null ? durTxt(e.transcurrido) : ''}</span>
      <button class="mini peligro" id="pqCancelar" style="margin-left:auto">✕ Cancelar</button></h2>
    <div class="tarea run">⟳ <b>${esc(e.msg || '')}</b>${rc ? ` · ${Math.round(rc.pct)}%${rc.eta ? ` · faltan ≈ ${durTxt(rc.eta)}` : ''} · ${esc(rc.motor || '')}<br><span class="hint">${esc(items)}</span>` : ''}
      ${rc ? `<div class="bar"><div style="width:${Math.round(rc.pct)}%"></div></div>` : ''}</div>
    ${pqPasosHtml(e.pasos || [])}
    <p class="hint">Puede seguir usando la app. Lo hecho queda en el Registro; si cancela, se puede deshacer desde el historial.</p>`;
  $('#pqCancelar').onclick = async () => {
    if (!confirm('¿Cancelar el paquete? Lo ya hecho queda en el Registro (se puede deshacer).')) return;
    await api('/api/paquete/cancelar', { method: 'POST' });
  };
}

/* ---------------------------------------------------------------- resultado */
function pqPintarResultado(res) {
  const box = $('#pqPlan'); if (!box || !res) return;
  const tocados = new Set(res.tocados || []);
  const filas = (res.mdcs || []).filter(m => tocados.has(m.code));
  const tot = k => filas.reduce((a, m) => a + (m[k] || 0), 0);
  const bloques = (res.bloques || []).filter(b => tocados.has(b.code));
  // lo que ya venía en el archivo de entrada no es un problema de la salida: solo se alerta lo que dejó el paquete
  const nuevosNeg = b => b.negativos_nuevos || b.negativos, nuevosFuera = b => b.fuera_nuevos || b.fuera_rango;
  const alertas = bloques.flatMap(b => [...nuevosNeg(b).map(x => `${b.alias}: ${x} quedó con deflactor negativo`), ...nuevosFuera(b).filter(x => !nuevosNeg(b).includes(x)).map(x => `${b.alias}: ${x} quedó con deflactor fuera de 0..1`)]);
  const previos = bloques.reduce((a, b) => a + new Set([...b.negativos, ...b.fuera_rango]).size - new Set([...nuevosNeg(b), ...nuevosFuera(b)]).size, 0);
  const conErr = (res.mdcs || []).filter(m => m.errores);
  const errNuevos = conErr.filter(m => m.errores.nuevos > 0);
  const ax = res.anexo_errores;
  const errPrevios = conErr.reduce((a, m) => a + m.errores.entrada, 0);
  const control = errNuevos.length || (ax && ax.nuevos)
    ? `<div class="pq-avisos">${errNuevos.map(m => `<div>⚠ <b>${esc(m.alias)}</b>: ${NF0.format(m.errores.nuevos)} celdas con error que no venían en el archivo de entrada (${esc(Object.entries(m.errores.hojas).map(([h, n]) => `${h} ${NF0.format(n)}`).join(', '))}). Revise antes de entregar.</div>`).join('')}
        ${ax && ax.nuevos ? `<div>⚠ <b>Anexo 7</b>: ${NF0.format(ax.nuevos)} celdas con error que no venían (${esc(ax.celdas.slice(0, 5).join(', '))}${ax.nuevos > 5 ? '…' : ''}).</div>` : ''}</div>`
    : (conErr.length || ax) ? `<div class="pq-ok">✓ Control de salida: ${conErr.length} MdC recalculado${conErr.length === 1 ? '' : 's'}${ax ? ' y el Anexo 7' : ''} sin errores nuevos respecto de su archivo de entrada${errPrevios || (ax && ax.entrada) ? ` <span class="hint">(${NF0.format(errPrevios + (ax ? ax.entrada : 0))} celdas ya venían con error en la entrada: no son un problema de la salida)</span>` : ''}.</div>` : '';
  box.innerHTML = `<h2>${res.error ? '⚠' : '✓'} «${esc(res.nombre)}» <span class="sub">${esc((res.fecha || '').replace('T', ' '))} · ${durTxt(res.seg)} · ${res.confirmado ? 'valores reales (recalculados)' : 'margen exacto; resto según el último recálculo'}</span>
      <button class="mini" id="pqCerrarRes" style="margin-left:auto" title="Volver a la vista previa de la receta">Cerrar</button></h2>
    ${res.deshecho ? `<div class="tarea err">↺ Deshecho el ${esc(res.deshecho.replace('T', ' '))}</div>` : ''}
    ${res.error ? `<div class="tarea err">⚠ ${esc(res.error)}</div>` : ''}
    ${filas.length ? `<table class="t"><caption>Precio total 5 años (PEN) de las LS que cotiza cada MdC</caption>
      <tr><th>MdC</th><th>Margen antes</th><th>Margen ahora</th><th>Precio antes</th><th>Precio ahora</th><th>Var.</th><th>Objetivo</th></tr>
      ${filas.map(m => `<tr><td><span class="sw" style="background:${color(m.code)}"></span>${esc(m.alias)}</td><td>${pqMargen(m.margen_antes)}</td><td><b>${pqMargen(m.margen_despues)}</b></td>
        <td>${pqMoney(m.precio_antes)}</td><td><b>${pqMoney(m.precio_despues)}</b></td><td>${pqVar(m.var)}</td>
        <td>${m.objetivo != null ? `${pqMoney(m.objetivo)} <small>${Math.abs(m.dif_objetivo) < 0.5 ? '✓ exacto' : `dif. ${NF2.format(m.dif_objetivo)}`}</small>` : '—'}</td></tr>`).join('')}
      <tr class="tot"><td>Total</td><td></td><td></td><td>${pqMoney(tot('precio_antes'))}</td><td>${pqMoney(tot('precio_despues'))}</td><td>${pqVar(tot('precio_antes') ? tot('precio_despues') / tot('precio_antes') - 1 : null)}</td><td></td></tr></table>` : ''}
    ${bloques.length ? `<table class="t"><caption>Anexo 7 por bloque (Fee A1)</caption><tr><th>Bloque</th><th>Hoja · filas</th><th>Líneas</th><th>Σ Fee A1 antes</th><th>Σ Fee A1 ahora</th><th>Var.</th><th>Rango por línea</th></tr>
      ${bloques.map(b => `<tr><td>${esc(b.alias)}</td><td class="hint">${esc(b.hoja)} · ${esc(b.filas)}</td><td>${b.lineas}</td><td>${pqMoney(b.fee_antes)}</td><td>${pqMoney(b.fee_despues)}</td><td>${pqVar(b.var_total)}</td><td class="hint">${b.lineas ? `${pqVar(b.var_min)} … ${pqVar(b.var_max)}` : '—'}</td></tr>`).join('')}</table>` : ''}
    ${control}
    ${alertas.length ? `<div class="pq-avisos">${alertas.slice(0, 12).map(a => `<div>⚠ ${esc(a)} <span class="hint">(se informa, no se corrige: decisión comercial)</span></div>`).join('')}</div>` : ''}
    ${previos ? `<p class="hint">${previos} línea${previos === 1 ? '' : 's'} del Anexo ya venía${previos === 1 ? '' : 'n'} con deflactores negativos o fuera de 0..1 en el archivo de entrada y siguen igual: no es un problema de la salida.</p>` : ''}
    ${(res.avisos || []).length ? `<div class="pq-avisos">${res.avisos.map(a => `<div>⚠ ${esc(a)}</div>`).join('')}</div>` : ''}
    <details class="pq-det"><summary>Pasos (${(res.pasos || []).length})</summary>${pqPasosHtml(res.pasos || [])}</details>
    <div class="pq-acciones">
      ${!res.deshecho && (res.descargar || []).length ? `<button class="primary" id="pqDescargar" title="${esc(res.descargar.map(x => x === 'anexo' ? 'Anexo 7' : AL(x.slice(4))).join(', '))}">⬇ Descargar todo (${res.descargar.filter(x => x !== 'anexo').length} MdC${res.descargar.includes('anexo') ? ' + Anexo 7' : ''})</button>` : ''}
      <a class="mini" href="/api/paquete/reporte?id=${encodeURIComponent(res.id)}">📄 Reporte Excel</a>
      <button class="mini" id="pqVerReg">Ver en el Registro</button>
      ${!res.deshecho && (res.entradas || []).length ? '<button class="mini peligro" id="pqDeshacer">↺ Deshacer paquete</button>' : ''}
    </div>
    <div id="pqDescProg" class="hint"></div>`;
  $('#pqCerrarRes').onclick = () => { PQ.verRes = false; pqPintarPlan(); pqPrevisualizar(true); };
  if ($('#pqDescargar')) $('#pqDescargar').onclick = () => pqDescargar(res.descargar);
  $('#pqVerReg').onclick = () => abrirRegistro();
  if ($('#pqDeshacer')) $('#pqDeshacer').onclick = () => pqDeshacer(res);
}
async function pqDeshacer(res) {
  if (!confirm(`Deshacer «${res.nombre}»: se revierten sus ${(res.entradas || []).length} entradas del Registro y el Anexo vuelve a como estaba antes del paquete. ¿Continuar?`)) return;
  try {
    const r = await api('/api/paquete/deshacer', { method: 'POST', body: JSON.stringify({ id: res.id }) });
    toast(`↺ Paquete deshecho: ${r.revertidas} entradas · ${r.anexo}${(r.pendientes || []).length ? ` · ${ALS(r.pendientes)} se recalculan en segundo plano para volver a sus valores` : ''}`);
    PQ.res = null; PQ.verRes = false;
    if (typeof loadEstado === 'function') loadEstado();
    await renderPaquete(true);
  } catch (e) { toast(e.message, true); }
}
async function pqDescargar(ids) {
  const prog = $('#pqDescProg');
  try { await api('/api/descargar/preparar', { method: 'POST', body: JSON.stringify({ ids }) }); }
  catch (e) { return toast(e.message, true); }
  if ($('#pqDescargar')) $('#pqDescargar').disabled = true;
  try {
    for (;;) {
      const e = await api('/api/descargar/estado');
      if (prog) prog.innerHTML = `⏳ ${esc(e.msg || '')}${e.pct != null ? ` · ${Math.round(e.pct)}%` : ''}${e.eta ? ` · faltan ≈ ${durTxt(e.eta)}` : ''}`;
      if (!e.running) {
        if (e.error) throw new Error(e.error);
        const r = await fetch('/api/descargar/archivo?lote=' + encodeURIComponent(e.lote));
        if (!r.ok) throw new Error('La descarga no está disponible.');
        const url = URL.createObjectURL(await r.blob());
        const a = el('a', { href: url, download: e.archivo }); document.body.appendChild(a); a.click(); a.remove();
        setTimeout(() => URL.revokeObjectURL(url), 60000);
        if (prog) prog.innerHTML = `✓ ${esc(e.archivo)}${(e.avisos || []).length ? ' · ' + esc(e.avisos.join(' ')) : ''}`;
        break;
      }
      await new Promise(res => setTimeout(res, 1500));
    }
  } catch (err) { toast('Descarga: ' + err.message, true); if (prog) prog.innerHTML = `<span class="warn">${esc(err.message)}</span>`; }
  finally { if ($('#pqDescargar')) $('#pqDescargar').disabled = false; }
}

/* ---------------------------------------------------------------- historial */
function pqPintarHist() {
  const h = PQ.cat.historial || [];
  $('#pqHist').innerHTML = `<h2>Historial <span class="sub">paquetes ejecutados en este proyecto</span></h2>
    ${h.length ? `<table class="t"><tr><th>Fecha</th><th>Paquete</th><th>MdC</th><th>Estado</th><th></th></tr>
    ${h.map(x => `<tr><td class="hint">${esc((x.fecha || '').replace('T', ' ').slice(0, 16))}</td><td class="lab"><b>${esc(x.nombre)}</b></td>
      <td class="lab hint">${esc(ALS(x.tocados || []))}</td>
      <td>${x.deshecho ? '<span class="hint">↺ deshecho</span>' : x.error ? '<span class="warn">⚠ con avisos</span>' : x.confirmado ? '✓ real' : '✓ exacto'}</td>
      <td><button class="mini" data-ver="${esc(x.id)}">Ver</button> <a class="mini" href="/api/paquete/reporte?id=${encodeURIComponent(x.id)}" title="Reporte Excel">📄</a></td></tr>`).join('')}</table>`
    : '<p class="hint">Todavía no se ejecutó ningún paquete.</p>'}`;
  document.querySelectorAll('[data-ver]').forEach(b => b.onclick = async () => {
    try { PQ.res = await api('/api/paquete/historial/' + encodeURIComponent(b.dataset.ver)); PQ.verRes = true; pqPintarResultado(PQ.res); }
    catch (e) { toast(e.message, true); }
  });
}
